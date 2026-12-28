#!/usr/bin/env python3
"""Extract a CMS Transparency-in-Coverage in-network file (.zip or .json) into Excel.

Output: one workbook with a Providers sheet and Rates_1, Rates_2, ... sheets
(1,000,000 rows each). Sheets link on Provider Group ID.

Usage:
  python extract_magnacare.py MagnaCarePPO_In-Network.json -o magnacare_ppo.xlsx
Requires: pip install ijson xlsxwriter
"""
import argparse, zipfile
from contextlib import contextmanager
from itertools import chain, islice

import ijson
import xlsxwriter

PART_ROWS = 1_000_000  # Excel's sheet limit is 1,048,576 rows

PROVIDER_HEADERS = ["Provider Group ID", "Network Name", "Tax ID Type", "Tax ID (TIN)",
                    "Provider / Business Name", "NPI"]
RATE_HEADERS = [
    "Payer Name", "Payer Type", "File Last Updated Date", "Negotiation Arrangement",
    "Code Type", "Code Type Version", "Billing Code", "Service Name",
    "Service Description", "Rate Type", "Negotiated Rate", "Billing Class",
    "Care Setting", "Place of Service (POS) Code", "POS Description",
    "CPT/HCPCS Modifier", "Rate Expiration Date", "Additional Information",
    "Provider Group IDs", "Unmatched Provider Group IDs",
]

POS = {
    "01": "Pharmacy", "02": "Telehealth (patient not at home)",
    "10": "Telehealth (patient at home)", "11": "Physician's office",
    "12": "Patient's home", "19": "Off-campus outpatient hospital",
    "21": "Inpatient hospital", "22": "On-campus outpatient hospital",
    "23": "Emergency room - hospital", "24": "Ambulatory surgical center",
}


def pos_names(codes):
    return join(POS.get(c, f"{c} (not in mapping)") for c in codes or [])


@contextmanager
def open_mrf(path):
    if path.lower().endswith(".zip"):
        with zipfile.ZipFile(path) as z:
            name = next(n for n in z.namelist() if n.lower().endswith(".json"))
            with z.open(name) as f:
                yield f
    else:
        with open(path, "rb") as f:
            yield f


def items(path, prefix):
    with open_mrf(path) as f:
        yield from ijson.items(f, prefix, use_float=True)


def read_metadata(path):
    keys = ["reporting_entity_name", "reporting_entity_type", "last_updated_on"]
    meta = {}
    with open_mrf(path) as f:
        for prefix, _, value in ijson.parse(f):
            if prefix in keys:
                meta[prefix] = value
                if len(meta) == len(keys):
                    break
    return [meta.get(k) for k in keys]


def join(values):
    return "; ".join(str(v) for v in values or [])


def provider_rows(path):
    for ref in items(path, "provider_references.item"):
        for group in ref.get("provider_groups", []):
            tin = group.get("tin", {})
            for npi in group.get("npi") or [None]:
                yield [ref["provider_group_id"], join(ref.get("network_name")),
                       tin.get("type"), tin.get("value"), tin.get("business_name"),
                       None if npi is None else str(npi)]


def rate_rows(path):
    head = read_metadata(path)
    known = {r["provider_group_id"] for r in items(path, "provider_references.item")}
    for item in items(path, "in_network.item"):
        service = [item.get(k) for k in (
            "negotiation_arrangement", "billing_code_type", "billing_code_type_version",
            "billing_code", "name", "description")]
        for rate in item["negotiated_rates"]:
            ids = rate.get("provider_references", [])
            found = join(i for i in ids if i in known)
            missing = join(i for i in ids if i not in known)
            for p in rate["negotiated_prices"]:
                yield head + service + [
                    p.get("negotiated_type"), p.get("negotiated_rate"),
                    p.get("billing_class"), p.get("setting"),
                    join(p.get("service_code")), pos_names(p.get("service_code")),
                    join(p.get("billing_code_modifier")),
                    p.get("expiration_date"), p.get("additional_information"),
                    found, missing]


def add_sheet(wb, name, headers, rows):
    ws = wb.add_worksheet(name)
    ws.set_column(0, len(headers) - 1, 22)
    ws.freeze_panes(1, 0)
    ws.write_row(0, 0, headers, wb.add_format({"bold": True}))
    count = 0
    for count, row in enumerate(rows, 1):
        ws.write_row(count, 0, row)
    ws.autofilter(0, 0, count, len(headers) - 1)
    print(f"{name}: {count:,} rows", flush=True)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("input")
    ap.add_argument("-o", "--output", default="magnacare_ppo.xlsx")
    a = ap.parse_args()

    # Text stays text: no formula or hyperlink conversion of source values.
    wb = xlsxwriter.Workbook(a.output, {"constant_memory": True,
                                        "strings_to_formulas": False,
                                        "strings_to_urls": False})
    add_sheet(wb, "Providers", PROVIDER_HEADERS, provider_rows(a.input))
    rows = rate_rows(a.input)
    for number, first in enumerate(rows, 1):  # one pass, new sheet when full
        add_sheet(wb, f"Rates_{number}", RATE_HEADERS,
                  chain([first], islice(rows, PART_ROWS - 1)))
    print("Saving workbook, please wait...", flush=True)
    wb.close()
    print(f"Done: {a.output}")


if __name__ == "__main__":
    main()
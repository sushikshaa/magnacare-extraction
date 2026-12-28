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

# (column title, group, width, plain-English meaning); order = order in the sheet
RATE_COLUMNS = [
    ("Code Type", "Service", 18, "Coding system: CPT, HCPCS, ICD, Revenue Code, MS-DRG"),
    ("Billing Code", "Service", 14, "Code identifying the service or item"),
    ("Service Name", "Service", 38, "Name of the service"),
    ("Rate Type", "Price", 14, "How to read the rate: negotiated, per diem or percentage"),
    ("Negotiated Rate", "Price", 17, "Dollars, or percent of billed charges for percentage rows"),
    ("Billing Class", "Price", 15, "Professional (clinician) or Institutional (facility)"),
    ("Care Setting", "Price", 14, "Setting the rate applies to, e.g. outpatient"),
    ("POS Code", "Where", 14, "Place of Service code: where care is given"),
    ("POS Description", "Where", 34, "Meaning of the POS code"),
    ("CPT/HCPCS Modifier", "Where", 20, "Extra detail on how the service was performed"),
    ("Provider Group IDs", "Provider", 28, "Look these up in the Providers sheet"),
    ("Unmatched Provider Group IDs", "Provider", 30, "IDs with no provider details in the source file"),
    ("Rate Expiration Date", "Other", 20, "Last day the rate is valid"),
    ("Negotiation Arrangement", "Other", 24, "Payment arrangement, e.g. Fee-for-Service"),
    ("Code Type Version", "Other", 18, "Version of the coding system"),
    ("Service Description", "Other", 38, "Description of the service"),
    ("Additional Information", "Other", 30, "Extra notes from the source file"),
]
RATE_HEADERS = [c[0] for c in RATE_COLUMNS]
RATE_COLUMN = RATE_HEADERS.index("Negotiated Rate")

COLORS = {"Service": "#1F4E78", "Price": "#375623", "Where": "#7030A0",
          "Provider": "#833C0C", "Other": "#595959"}
CODE_TYPES = {"RC": "Revenue Code", "CSTM-ALL": "All codes (custom)"}
ARRANGEMENTS = {"ffs": "Fee-for-Service", "bundle": "Bundle", "capitation": "Capitation"}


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
    known = {r["provider_group_id"] for r in items(path, "provider_references.item")}
    for item in items(path, "in_network.item"):
        code_type = item.get("billing_code_type")
        arrangement = item.get("negotiation_arrangement")
        for rate in item["negotiated_rates"]:
            ids = rate.get("provider_references", [])
            found = join(i for i in ids if i in known)
            missing = join(i for i in ids if i not in known)
            for p in rate["negotiated_prices"]:
                yield [
                    CODE_TYPES.get(code_type, code_type), item.get("billing_code"),
                    item.get("name"), p.get("negotiated_type"), p.get("negotiated_rate"),
                    (p.get("billing_class") or "").title(),
                    (p.get("setting") or "").title(),
                    join(p.get("service_code")), pos_names(p.get("service_code")),
                    join(p.get("billing_code_modifier")), found, missing,
                    p.get("expiration_date"), ARRANGEMENTS.get(arrangement, arrangement),
                    item.get("billing_code_type_version"), item.get("description"),
                    p.get("additional_information")]


def add_sheet(wb, name, columns, rows, styles):
    ws = wb.add_worksheet(name)
    ws.freeze_panes(1, 0)
    ws.set_row(0, 32)
    for i, (title, group, width, _) in enumerate(columns):
        ws.set_column(i, i, width)
        ws.write(0, i, title, styles[group])
    priced = columns[0][0] == "Code Type"
    count = 0
    for count, row in enumerate(rows, 1):
        ws.write_row(count, 0, row)
        if priced and row[RATE_COLUMN] is not None:
            style = "percent" if row[RATE_COLUMN - 1] == "percentage" else "dollar"
            ws.write_number(count, RATE_COLUMN, row[RATE_COLUMN], styles[style])
    ws.autofilter(0, 0, count, len(columns) - 1)
    print(f"{name}: {count:,} rows", flush=True)
    return count


PROVIDER_COLUMNS = [(title, "Provider", width, meaning) for title, width, meaning in (
    ("Provider Group ID", 20, "Links to Provider Group IDs in the Rates sheets"),
    ("Network Name", 20, "Provider network"),
    ("Tax ID Type", 14, "ein (employer tax ID) or npi"),
    ("Tax ID (TIN)", 16, "Tax identification number of the billing entity"),
    ("Provider / Business Name", 44, "Name of the billing business"),
    ("NPI", 14, "National Provider Identifier (10 digits)"),
)]


def write_overview(ws, wb, path, sheets):
    bold = wb.add_format({"bold": True})
    title = wb.add_format({"bold": True, "font_size": 16})
    ws.set_column(0, 0, 32)
    ws.set_column(1, 1, 80)
    name, kind, updated = read_metadata(path)
    lines = [("MagnaCare In-Network Rates", None), ("", None),
             ("Payer Name", name), ("Payer Type", kind), ("File Last Updated", updated), ("", None),
             ("SHEET", "ROWS")] + [(n, f"{c:,}") for n, c in sheets] + [
             ("", None), ("HOW TO READ", None),
             ("Step 1", "In a Rates sheet, filter Billing Code to find a service"),
             ("Step 2", "Check Rate Type, Billing Class and POS before comparing rates"),
             ("Step 3", "Search the Provider Group ID in the Providers sheet"),
             ("", None), ("RATES COLUMNS", "MEANING")] + [(c[0], c[3]) for c in RATE_COLUMNS] + [
             ("", None), ("PROVIDERS COLUMNS", "MEANING")] + [(c[0], c[3]) for c in PROVIDER_COLUMNS]
    for r, (left, right) in enumerate(lines):
        style = title if r == 0 else bold if left.isupper() else None
        ws.write(r, 0, left, style)
        if right is not None:
            ws.write(r, 1, right, bold if left.isupper() else None)


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("input")
    ap.add_argument("-o", "--output", default="magnacare_ppo.xlsx")
    a = ap.parse_args()

    # Text stays text: no formula or hyperlink conversion of source values.
    wb = xlsxwriter.Workbook(a.output, {"constant_memory": True,
                                        "strings_to_formulas": False,
                                        "strings_to_urls": False})
    styles = {group: wb.add_format({"bold": True, "font_color": "white", "bg_color": color,
                                    "text_wrap": True, "valign": "vcenter"})
              for group, color in COLORS.items()}
    styles["dollar"] = wb.add_format({"num_format": "$#,##0.00"})
    styles["percent"] = wb.add_format({"num_format": '0.00"%"'})

    overview = wb.add_worksheet("Overview")  # filled last, once row counts are known
    sheets = []
    rows = rate_rows(a.input)
    for number, first in enumerate(rows, 1):  # one pass, new sheet when full
        name = f"Rates_{number}"
        sheets.append((name, add_sheet(wb, name, RATE_COLUMNS,
                                       chain([first], islice(rows, PART_ROWS - 1)), styles)))
    sheets.append(("Providers", add_sheet(wb, "Providers", PROVIDER_COLUMNS,
                                          provider_rows(a.input), styles)))
    write_overview(overview, wb, a.input, sheets)
    print("Saving workbook, please wait...", flush=True)
    wb.close()
    print(f"Done: {a.output}")


if __name__ == "__main__":
    main()
#!/usr/bin/env python3
"""Extract a CMS in-network file (.json or .zip) into the PR and NR layouts.

Writes one workbook with sheets PR, NR_1, NR_2, ...

PR: provider_group_id, npi, tinT, tin
NR: provider_group_id, bC, bCT, bCls, bCModifier, svcCode, negT, negR, negA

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

# Codes from the mapping rules
BILLING_CLASS = {"institutional": 1, "professional": 2}
ARRANGEMENT = {"ffs": 1, "bundle": 2, "capitation": 3}
NEGOTIATED_TYPE = {"negotiated": 1, "derived": 2, "fee schedule": 3,
                   "percentage": 4, "per diem": 5}
TIN_TYPE = {"ein": 1, "npi": 2}

PR_HEADERS = ["provider_group_id", "npi", "tinT", "tin"]
NR_HEADERS = ["provider_group_id", "bC", "bCT", "bCls", "bCModifier", "svcCode",
              "negT", "negR", "negA"]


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


def code(mapping, value):
    """Return the rule's number; stop if the file has a value the rules don't cover."""
    if value is None:
        return "null"
    key = value.strip().lower()
    if key not in mapping:
        raise ValueError(f"No mapping rule for value: {value!r}")
    return mapping[key]


def joined(values):
    return ",".join(str(v) for v in values) if values else "null"


def unique(rows):
    """Drop rows identical to one already produced."""
    seen = set()
    for row in rows:
        key = hash(row)
        if key not in seen:
            seen.add(key)
            yield row


def pr_rows(path):
    for ref in items(path, "provider_references.item"):
        for group in ref.get("provider_groups", []):
            tin = group.get("tin", {})
            for npi in group.get("npi") or ["null"]:
                yield (ref["provider_group_id"], str(npi),
                       code(TIN_TYPE, tin.get("type")), str(tin.get("value", "null")).replace("-", ""))


def nr_rows(path):
    for item in items(path, "in_network.item"):
        arrangement = code(ARRANGEMENT, item.get("negotiation_arrangement"))
        for rate in item["negotiated_rates"]:
            for p in rate["negotiated_prices"]:
                tail = (str(item.get("billing_code")), item.get("billing_code_type"),
                        code(BILLING_CLASS, p.get("billing_class")),
                        joined(p.get("billing_code_modifier")),
                        joined(p.get("service_code")),
                        code(NEGOTIATED_TYPE, p.get("negotiated_type")),
                        p.get("negotiated_rate"), arrangement)
                for group_id in rate.get("provider_references", []):
                    yield (group_id,) + tail


COLUMN_GUIDE = [
    ("provider_group_id", "PR, NR", "Group of providers; links PR and NR"),
    ("npi", "PR", "National Provider Identifier (10 digits)"),
    ("tinT", "PR", "TIN type code"),
    ("tin", "PR", "TIN value, without hyphens"),
    ("bC", "NR", "Billing code"),
    ("bCT", "NR", "Billing code type, e.g. CPT, HCPCS, RC, MS-DRG, ICD"),
    ("bCls", "NR", "Billing class code"),
    ("bCModifier", "NR", "Billing code modifier"),
    ("svcCode", "NR", "Service code (Place of Service)"),
    ("negT", "NR", "Negotiated type code"),
    ("negR", "NR", "Negotiated rate (a percentage when negT is 4)"),
    ("negA", "NR", "Negotiation arrangement code"),
]
CODE_GUIDE = [("bCls", BILLING_CLASS), ("negA", ARRANGEMENT),
              ("negT", NEGOTIATED_TYPE), ("tinT", TIN_TYPE)]


def write_overview(ws, bold, sheets):
    ws.set_column(0, 0, 22)
    ws.set_column(1, 1, 16)
    ws.set_column(2, 2, 60)
    lines = [["SHEET", "ROWS"]] + [[name, count] for name, count in sheets]
    lines += [[], ["COLUMN", "USED IN", "MEANING"]] + [list(c) for c in COLUMN_GUIDE]
    lines += [[], ["COLUMN", "CODE", "VALUE"]]
    lines += [[column, number, value] for column, mapping in CODE_GUIDE
              for value, number in mapping.items()]
    lines += [[], ["NOTES"], ["null means the source file has no value."],
              ["Some provider_group_id values in NR are not defined in the source, so are not in PR."],
              ["Several service codes or modifiers in one cell are separated by commas."]]
    headings = {"SHEET", "COLUMN", "NOTES"}
    for r, line in enumerate(lines):
        ws.write_row(r, 0, line, bold if line and line[0] in headings else None)


def add_sheet(wb, name, headers, rows, bold):
    ws = wb.add_worksheet(name)
    ws.freeze_panes(1, 0)
    ws.set_column(0, len(headers) - 1, 18)
    ws.write_row(0, 0, headers, bold)
    count = 0
    for count, row in enumerate(rows, 1):
        ws.write_row(count, 0, row)
    ws.autofilter(0, 0, count, len(headers) - 1)
    print(f"{name}: {count:,} rows", flush=True)
    return name, count


def main():
    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("input")
    ap.add_argument("-o", "--output", default="magnacare_ppo.xlsx")
    a = ap.parse_args()

    wb = xlsxwriter.Workbook(a.output, {"constant_memory": True,
                                        "strings_to_formulas": False,
                                        "strings_to_urls": False})
    wb.use_zip64()  # the sheets are large
    bold = wb.add_format({"bold": True})
    overview = wb.add_worksheet("Overview")  # filled last, once row counts are known
    sheets = [add_sheet(wb, "PR", PR_HEADERS, unique(pr_rows(a.input)), bold)]
    rows = unique(nr_rows(a.input))
    for number, first in enumerate(rows, 1):  # new sheet when the last one is full
        sheets.append(add_sheet(wb, f"NR_{number}", NR_HEADERS,
                                chain([first], islice(rows, PART_ROWS - 1)), bold))
    write_overview(overview, bold, sheets)
    print("Saving workbook, please wait...", flush=True)
    wb.close()
    print(f"Done: {a.output}")


if __name__ == "__main__":
    main()
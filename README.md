# MagnaCare In-Network Rates

Turns MagnaCare PPO's nested in-network JSON (473 MB, CMS Transparency in Coverage) into a clean PR and NR Excel workbook.

**[⬇ Download the workbook](https://github.com/sushikshaa/magnacare-extraction/releases/latest)**

## Summary

| Item | Value |
|---|---|
| Source file | `MagnaCarePPO_In-Network.json` |
| Source last updated | 2026-12-16 |
| Provider groups in source | 621 |
| Service entries | 35,194 |
| PR rows | 202,433 |
| NR rows | 5,909,607 |

## File structure

```text
magnacare-extraction/
├── data/                     # source file (not in Git)
├── output/                   # generated workbook (not in Git)
├── src/
│   └── extract_magnacare.py  # extraction script
├── .gitignore
├── README.md
└── requirements.txt
```

## Workbook

| Sheet | Contents |
|---|---|
| Overview | Row counts, column guide, code key |
| PR | `provider_group_id`, `npi`, `tinT`, `tin` |
| NR_1 to NR_6 | `provider_group_id`, `bC`, `bCT`, `bCls`, `bCModifier`, `svcCode`, `negT`, `negR`, `negA` |

PR and NR link on `provider_group_id`. NR is split because Excel limits rows per sheet.

## Codes

| Field | Meaning |
|---|---|
| `bCls` | 1 Institutional · 2 Professional |
| `negT` | 1 Negotiated · 2 Derived · 3 Fee schedule · 4 Percentage · 5 Per diem |
| `negA` | 1 Fee-for-service · 2 Bundle · 3 Capitation |
| `tinT` | 1 EIN · 2 NPI |

## Setup and run

Requires Python 3. Put the source file in `data/` and create an `output/` folder.

```bash
pip install -r requirements.txt
python src/extract_magnacare.py data/MagnaCarePPO_In-Network.json -o output/magnacare_ppo.xlsx
```

**Libraries:** `ijson` reads the large file record by record; `xlsxwriter` writes the workbook.

## How it works

1. Reads provider references and builds PR.
2. Reads services and builds one NR row per provider group per price.
3. Applies the code mappings and removes TIN hyphens and duplicate rows.
4. Writes the sheets and the Overview.

## Data notes

- `null` means the source file has no value
- When `negT` is 4, `negR` is a percentage, not dollars
- 26 group IDs used in NR are not defined in the source (301,983 NR rows)
- 8 duplicate provider rows were removed
- Several service codes or modifiers in one cell are comma-separated
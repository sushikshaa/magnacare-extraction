# MagnaCare In-Network Rate Extraction

A Python tool that converts the MagnaCare PPO in-network file (CMS Transparency in Coverage, JSON) into a structured, readable Excel workbook.

## Features

- Processes large files record by record using `ijson`
- Organises rates by service, price, place of service and provider
- Includes an **Overview** sheet with a column guide
- Splits rates across sheets to stay within Excel's row limit

## Results

| Metric | Value |
|---|---|
| Source file last updated | 2026-12-16 |
| Service entries | 35,194 |
| Provider groups | 621 |
| Rate rows | 1,887,431 |
| Provider rows | 202,441 |

## Release

The full Excel output is too large to store in the repository code, so it is published as a release asset.

**[Download the latest release](https://github.com/sushikshaa/magnacare-extraction/releases/latest)**

| Detail | Value |
|---|---|
| Version | v1.0 |
| File | `magnacare_ppo.xlsx` |
| Source file date | 2026-12-16 |

Download the file and open it in desktop Excel. It may take a while to load.

## Workbook structure

| Sheet | Description |
|---|---|
| Overview | File details and column definitions |
| Rates_1, Rates_2 | Negotiated rates by billing code |
| Providers | Tax ID, business name and NPI |

Rates and providers are linked by **Provider Group ID**.

## Getting started

**Requirements:** Python 3

```bash
pip install -r requirements.txt
python src/extract_magnacare.py data/MagnaCarePPO_In-Network.json -o output/magnacare_ppo.xlsx
```

Place the source file in `data/` and create an `output/` folder before running.

## Data notes

- All rates expire on **2026-12-31**
- `percentage` rates are a share of billed charges, not dollar amounts
- 26 Provider Group IDs have no details in the source file (196,828 rate rows affected)
- 4,424 cases have rows that differ only in price
- POS descriptions cover common codes only; others show as "not in mapping"

## Project structure

```text
magnacare-extraction/
├── src/extract_magnacare.py
├── requirements.txt
└── README.md
```
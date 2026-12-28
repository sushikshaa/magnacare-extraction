# MagnaCare In-Network Extraction

Extracts the MagnaCare PPO in-network file (last updated 2026-12-16) into one
Excel workbook with Providers and Rates sheets, linked by Provider Group ID.

## Run
pip install -r requirements.txt
python src/extract_magnacare.py data/MagnaCarePPO_In-Network.json -o output/magnacare_ppo.xlsx

## Notes
- All rates expire on 2026-12-31.
- 26 Provider Group IDs are not defined in the source file (196,828 rate rows affected).
- Negotiated Rate is a percentage, not dollars, when Rate Type is "percentage".
- Column names are mapped from CMS fields and healthcare terminology.

# SXM WIP Automation

A Streamlit app that converts a WIP Excel export into a current-station summary and audit workbook. It does not modify the uploaded file.

## Run locally

Python 3.10 or later:

```sh
python -m venv .venv
# Activate .venv (Windows: .venv\\Scripts\\activate; macOS/Linux: source .venv/bin/activate)
python -m pip install -r requirements.txt
python -m streamlit run app.py
```

Upload the WIP report, review the station counts and exceptions, then download the editable Excel workbook.

## Input schema

| WIP header | Purpose |
| --- | --- |
| Product SN | Serial number (duplicate audit) |
| Model | Filter supported Tesla SXM models |
| Workstation Name | Current station used for counts |

Previous Station is deliberately not used. The app matches headers case-insensitively and ignores punctuation/spaces. Other columns are ignored. Supported models are Tesla, Tesla SXM4, Tesla SXM5, Tesla SXM6 and SXM6 (case-insensitive).

## Counting rules

- Each eligible source row counts once if its station maps to the list; duplicate serial numbers are audited, not deleted.
- Named individual testing stations map to TEST; any station ending in _REPAIR maps to Repair.
- Main station Total excludes the separate Packing, PACK_OUT, Pre-Shipping, Post-Shipping, Repair, TPC and FA_HOLD categories.
- New names (including SCRAP, Warehouse and unapproved variants such as UPGRADE_NC) are not silently merged into existing categories. They appear in Unmapped Stations.
- Review includes source, filtered, mapped, unmapped, subtotal, duplicate and blank-SN counts. The two reconciliation identities are checked on each run.
- Output contains SXM Summary, Review, Unmapped Stations and Duplicate SNs, with plain headers and editable values.

## Tests

```sh
python -m unittest discover -s tests -v
```

Tests use synthetic data. No actual inventory or WIP reports are included in the repository. Keep real reports on authorized systems only. Run locally or use an employer-approved private deployment; public app hosting is not appropriate for sensitive uploads.

## PG / product family pivot

Expand any product family to view an independent two-column station count. Only stations with positive counts are shown, followed by a grand total. Empty families are hidden automatically. The progress bar reports workbook opening, reading, SXM counting, PG classification, Excel generation and completion. The pivot uses **Product PN**, not Outgoing PN, and includes all models (including non-Tesla product families). It keeps raw Workstation Name values, including individual test/repair stations and SCRAP. Counts are nonblank Product SN rows (not distinct SNs), matching Excel's Count of Product SN. Blank station values appear as (blank).

Family classification is case-insensitive:
- PG 506, 510, 520, 525, 530, 535, 540: matching the corresponding 2G series in the PN.
- PCIE: 900-210xx series.
- Red October: 920-23487 series.
- SKJ and Delta: exact approved PN lists in `report.py`.

The Excel download includes a separate worksheet for each product family with positive SN counts, with positive-count stations and a grand total, along with Unclassified PNs and PG Review. Unknown PNs are audited rather than assigned to a guessed family. The original SXM report and its row-count logic remain unchanged.

## Tokyo night frontend theme

The app uses a dark indigo Streamlit theme, soft rose and lavender accents, and an original hand-painted storybook Tokyo banner. The artwork is bundled locally, so the theme does not fetch images or send uploaded data to an external service. The reporting rules and Excel downloads are unchanged.

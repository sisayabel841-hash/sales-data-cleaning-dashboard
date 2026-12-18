# Sales Data Cleaning & Excel Dashboard

A small end-to-end sales analysis project using Excel and Python. The project demonstrates how messy transaction data can be reviewed, cleaned, summarized, and presented in an Excel dashboard.

## Project overview

- **Source:** `Raw_Data.xlsx` (the `Before` worksheet contains the original transaction records).
- **Cleaning:** `clean.py` creates a standardized 25-row dataset and exports a formatted Excel workbook.
- **Output:** `Portfolio_Clean_Data.xlsx`.
- **Dashboard:** `sales-dashboard.webp` previews the Excel KPI summary and charts.

## Tools

- Microsoft Excel — data review, KPI summary, and dashboard charts
- Python — data preparation and workbook generation
- pandas — tabular data handling
- openpyxl — Excel workbook creation and formatting

## Key results

| Metric | Result |
|---|---:|
| Total revenue | $9,108.50 |
| Total units sold | 95 |
| Average order value | $364.34 |
| Completed orders | 15 |

### Revenue by category

| Category | Revenue |
|---|---:|
| Electronics | $5,299.00 |
| Furniture | $2,410.00 |
| Office | $1,399.50 |

South is the highest-revenue region in this cleaned dataset, with $3,979.00 in sales.

## Data preparation

The final dataset contains 25 transactions. The Python script reads the `Before` worksheet and applies these documented preparation steps:

- Standardizing customer names, region labels, and order statuses.
- Removing repeated transaction records.
- Excluding cancelled transactions from the analysis.
- Filling selected missing region/category fields using explicit correction maps, and calculating missing sales values from units sold × unit price.
- Resolving a conflicting duplicate for transaction `TXN-125` by retaining the `Office` category record.

**Data-quality note:** The correction maps assign West to `TXN-104`, South to `TXN-118`, and Office to `TXN-105`, `TXN-110`, and `TXN-123`; they also standardize the malformed `TXN-104` customer name. These are manual assumptions, not values independently verified against another source. The duplicate `TXN-125` rows conflict on Category, so the first row (Office) is retained. Review these assumptions before using the data for real business decisions.

## How to run

Requirements: Python 3.9+.

```bash
pip install pandas openpyxl
python clean.py
```

The script writes `Portfolio_Clean_Data.xlsx` in the current working directory.

## Repository contents

```text
sales-data-cleaning-dashboard/
├── Raw_Data.xlsx
├── clean.py
├── Portfolio_Clean_Data.xlsx
├── raw-data-preview.webp
├── cleaned-data-preview.webp
├── sales-dashboard.webp
└── README.md
```

## Dashboard preview

![Sales dashboard](sales-dashboard.webp)

## Data previews

**Original data**

![Original data](raw-data-preview.webp)

**Cleaned data**

![Cleaned data](cleaned-data-preview.webp)

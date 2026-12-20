# Vehicle Receiving Automation Dashboard

An Excel and Power Query workflow that transforms raw vehicle-receiving CSV files into validated operational data, exception reports, and a refreshable dashboard.

![Dashboard preview](docs/dashboard_preview.png)

## Overview

Vehicle-receiving data often arrives with inconsistent supplier names, invalid VINs, duplicate records, missing fields, incorrect costs, and unmatched purchase orders.

This project automates the validation process and separates records into:

- `Cleaned_Data`: approved vehicle records
- `Exceptions`: records requiring review, with clear reasons
- `Dashboard`: operational KPIs, supplier-level reporting, exception trends, and reconciliation checks

## Key Features

- Imports raw CSV data through Power Query
- Standardizes text, supplier names, dates, purchase-order numbers, and currency values
- Validates VIN format, required fields, costs, dates, supplier names, and purchase orders
- Detects same-day duplicate VIN records and repeat vehicle receipts
- Matches supplier aliases and purchase-order reference data
- Classifies records as `Approved`, `Needs Review`, `Rejected`, or `Duplicate`
- Generates exception reasons for every invalid or incomplete record
- Refreshes the dashboard through **Data → Refresh All**

## Validation Rules

| Validation | Result |
|---|---|
| Missing or invalid VIN | Rejected |
| Invalid, zero, or negative cost | Rejected |
| Missing supplier, date, PO number, cost, or vehicle model | Needs Review |
| Unknown supplier or purchase order | Needs Review |
| Future receiving date | Needs Review |
| Supplier does not match the purchase order | Needs Review |
| Duplicate VIN on the same receiving date | Duplicate |
| Valid record with no issues | Approved |

## Technologies

- Microsoft Excel
- Power Query (M)
- Excel formulas and tables
- Conditional formatting and charts
- Optional Office Script for row-level pre-validation
- Python reference model for test-case verification

## Project Structure

```text
vehicle-receiving-automation-dashboard/
├── Vehicle_Receiving_Automation.xlsx
├── README.md
├── TEST_CASES.md
├── data/
│   ├── vehicle_receiving_raw.csv
│   ├── suppliers.csv
│   └── purchase_orders.csv
├── power-query/
├── office-scripts/
├── docs/
└── dev-tools/

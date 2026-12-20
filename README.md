# Vehicle Receiving Automation Dashboard

**Microsoft Excel + Power Query (+ optional Office Script)** – automates cleaning, validation, exception handling and reporting for daily vehicle-receiving records.

![Dashboard preview](docs/dashboard_preview.png)
*Dashboard built from the sample data (preview rendered with LibreOffice; Excel looks very similar).*

---

## 1. Project overview
Suppliers send vehicle-receiving records every day. This project turns the messy CSV into two trustworthy tables – **Cleaned_Data** (approved) and **Exceptions** (needs attention, with the reason) – and an operations **Dashboard**. Everything is built from Excel features a junior analyst can explain: Power Query, Excel tables, formulas, conditional formatting and charts. No paid services, no API keys, **no AI is used**.

## 2. Business problem
The raw data contains missing VINs, duplicates, invalid VINs, inconsistent supplier names, wrong dates, bad costs and unknown purchase orders. Staff currently fix these by hand, which is slow and inconsistent, and managers have no single view of what was received and what is blocked.

## 3. Solution architecture
```mermaid
flowchart LR
  A[vehicle_receiving_raw.csv] --> Q1[q_RawVehicleData]
  S[suppliers.csv] --> Q2[q_Suppliers] --> Q3[q_SupplierAliases]
  P[purchase_orders.csv] --> Q4[q_PurchaseOrders]
  Q1 --> C[q_CleanVehicleData<br/>clean + validate + Status]
  Q3 --> C
  Q4 --> C
  C --> AP[q_ApprovedVehicles] --> CD[(Cleaned_Data)]
  C --> EX[q_Exceptions] --> ED[(Exceptions)]
  CD --> D[Dashboard formulas + charts]
  ED --> D
```

## 4. Tools used
| Tool | Used for |
|---|---|
| **Excel tables & sheets** | Raw_Data, Cleaned_Data, Exceptions, Reference_Data with filters and formatting |
| **Power Query (M)** | Import, standardise, validate, match reference data, classify, split output |
| **Data validation** | Warning prompts on Raw_Data (VIN, PO, cost) for rows typed by hand |
| **Formulas** (`COUNTIFS`, `SUMIF`, `INDEX/MATCH`, `LARGE`) | Dashboard KPIs, supplier table, trends, top reasons |
| **Conditional formatting & charts** | Colour-coded issues; 4 charts |
| **Office Script (optional)** | Quick pre-check + "Updated At" timestamp for hand-typed rows |

## 5. Data flow
1. `q_RawVehicleData` reads the CSV with every column as text (dirty values must not break the import).
2. `q_CleanVehicleData` standardises headers, trims/cleans text, maps suppliers through `q_SupplierAliases`, joins purchase orders, converts dates/costs/years, detects duplicates, collects **every** problem into a list, and derives `Status` and `Exception_Reason`.
3. `q_ApprovedVehicles` → **Cleaned_Data**; `q_Exceptions` → **Exceptions** (sorted Rejected → Needs Review → Duplicate).
4. The **Dashboard** is plain formulas over those two sheets, so it updates by itself on refresh.

## 6. Validation rules
**Status priority:** Rejected → Duplicate → Needs Review → Approved. A record with several problems lists all of them in `Exception_Reason` (separated by `; `).

| Reason | Rule | Status |
|---|---|---|
| Missing VIN | VIN blank | Rejected |
| Invalid VIN format | Not exactly 17 chars of A–Z/0–9 **excluding I, O, Q** (after trim, upper-case, spaces removed) | Rejected |
| Invalid or negative cost | Not a number, zero or negative (`$`, `,`, `USD` are stripped first) | Rejected |
| Missing cost | Cost blank | Needs Review |
| Missing / Unrecognized supplier | Blank, or no match in supplier names/aliases | Needs Review |
| Missing / Invalid receiving date | Blank, or not a real date | Needs Review |
| Future receiving date | After `q_AsOfDate` (today by default) | Needs Review |
| Missing PO number / Invalid PO format | Blank, or not convertible to `PO-<digits>` (`po 10406` → `PO-10406`) | Needs Review |
| PO not found / PO cancelled | Not in `purchase_orders.csv`, or status Cancelled | Needs Review |
| Supplier does not match PO | PO belongs to a different supplier | Needs Review |
| Missing vehicle model | Model blank | Needs Review |
| VIN received on another date | Same valid VIN already received on an earlier date (e.g. re-receipt) | Needs Review |
| Duplicate VIN and date | Same VIN + same receiving date as an **earlier row** (first row stays) | Duplicate |

Duplicates are detected **after** cleaning, so `" 5nmh… "` and `5NMH…` count as the same VIN.

## 7. Folder structure
```
vehicle-receiving-dashboard/
├── Vehicle_Receiving_Automation.xlsx     # Instructions, Raw_Data, Cleaned_Data, Exceptions, Dashboard, Reference_Data
├── README.md   TEST_CASES.md
├── data/                                 # vehicle_receiving_raw.csv (60 rows), purchase_orders.csv, suppliers.csv
├── power-query/                          # 00_SETUP_INSTRUCTIONS.txt + 13 copy-paste .m files
├── office-scripts/                       # OPTIONAL ValidateNewRows.ts + README
├── docs/dashboard_preview.png
└── dev-tools/                            # Python scripts that generated the data/workbook/tests (not needed to use the project)
```

## 8. How to run / set up in Excel
> The workbook opens with a **snapshot** of the sample results so the Dashboard is populated. The live automation is the Power Query code, which has to be created once inside Excel (Excel query connections cannot be shipped by the tool that built this file).

1. Copy the project folder, e.g. to `C:\Projects\vehicle-receiving-dashboard`.
2. Follow **`power-query/00_SETUP_INSTRUCTIONS.txt`** (≈15 min): clear the snapshot tables, create parameter `p_DataFolder`, paste the 13 queries in order, load the five output queries to the named cells.
3. Confirm: Raw 60 / Cleaned 29 / Exceptions 31, Dashboard **RECONCILIATION = OK**.

## 9. Refreshing after replacing the raw CSV
1. Close the CSV, overwrite `data/vehicle_receiving_raw.csv` (same name and headers).
2. **Data → Refresh All.**
3. Check the Dashboard, then work the Exceptions sheet from the top. Fix issues **in the source file**, not in Excel (query tables are rewritten on refresh).

## 10. Dashboard contents
Total received, Approved, Needs Review, Rejected, Duplicate, approval rate, approved cost, cost pending review, open exceptions, raw-row reconciliation · vehicles by supplier and status · top 8 exception reasons · weekly (6 weeks) and daily (14 days) trends · **4 charts** · conditional formatting (amber/red/orange KPI alerts, approval-rate thresholds, reconciliation OK/MISMATCH, data bars, status-coloured rows on Exceptions).

## 11. Testing checklist
Full plan with 33 cases in **[TEST_CASES.md](TEST_CASES.md)**. Quick checklist after setup:
- [ ] Row counts 60 / 29 / 31 and Dashboard reconciliation OK
- [ ] Valid, alias-mapped and differently formatted records are Approved
- [ ] Each bad-VIN type is Rejected; negative/zero/text cost is Rejected
- [ ] Missing supplier/date/PO/model/cost, future date, bad/unknown/cancelled PO, supplier mismatch → Needs Review
- [ ] Same-day duplicates (including re-keyed lower-case VIN) → Duplicate; original stays Approved
- [ ] Append a valid row to the CSV → Refresh All → Approved +1

**What has and has not been verified.** The *expected* results were written from the rules; the *actual* results in TEST_CASES.md come from a Python **reference model** that mirrors the rules (all 33 matched). Dashboard formulas were recalculated with LibreOffice with 0 errors and totals reconcile. **The M code itself has not been run in Excel** – the Excel-result columns are blank for you to complete. The Office Script was tested against a mock workbook only.

## 12. Known limitations
- Query connections must be created once in Excel (Section 8); the file ships a results snapshot.
- Targeted at **Excel for Windows**; Mac menus differ; Excel for the web can refresh but not author queries.
- VIN **check digit** is not verified (format only, as specified).
- Slash dates are read as US `MM/DD/YYYY`; ISO `yyyy-mm-dd` is safest.
- First row in file order is treated as the original in a duplicate group.
- No outlier cost checks, no currency conversion (USD assumed).
- Dashboard names the first 5 suppliers; extras roll into an "Other" row. Formulas read rows 5–5000 of each data sheet; Raw rows are counted via the `Record ID` column.
- Excel query tables are overwritten on refresh – there is no in-workbook reviewer sign-off.
- The Office Script helper columns can misalign after a refresh (see its README).

## 13. Future improvements (not implemented)
- **Power Automate notifications:** when a new CSV lands in a SharePoint/OneDrive folder, run an Office Script that counts Rejected/Needs Review rows and posts a Teams message or e-mail to the receiving team.
- **AI-generated summaries of exception notes:** summarise the free-text `Notes` and reasons per supplier into a short daily brief (for example with Copilot in Excel or an LLM service). *This is a possible enhancement only – nothing in this project uses AI.*
- VIN check-digit validation; read files from a SharePoint folder; keep a reviewer/resolution log; supplier scorecards in Power BI; cost-outlier rules per model.

## 14. How I would explain this in an interview
"Operations got daily vehicle-receiving CSVs full of problems – missing or invalid VINs, duplicates, supplier names typed ten ways, bad dates and costs. I used Power Query to build a repeatable pipeline: import everything as text, clean it, map suppliers through an alias table, match purchase orders, and run a list of validation rules. Each record gets all of its reasons plus one Status: Rejected, Duplicate, Needs Review or Approved. Approved rows go to one table, everything else to an Exceptions table sorted by severity. The dashboard is just formulas over those two tables, so a refresh updates everything. I kept the rules in one place, wrote 33 test cases, and checked my expected results with a small Python model. I was careful to state the limits: I couldn't run the M code in Excel while building it, so the test sheet has a blank Excel-result column to fill in, and AI is only listed as a future idea."

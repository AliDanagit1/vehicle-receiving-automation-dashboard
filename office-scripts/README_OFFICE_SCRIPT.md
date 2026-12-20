# Optional Office Script – quick pre-check for rows typed by hand

> **Optional.** The workbook and the Power Query pipeline work completely without this script.

## What it does
`ValidateNewRows.ts` looks at the first table on the **Raw_Data** sheet and, for every row whose `Updated_At` cell is empty (a new row):

1. checks VIN (17 characters, A–Z/0-9 without I, O, Q), supplier, receiving date (real date, not in the future), PO number (`PO-<digits>`, case/space tolerant), vehicle model and cost (number > 0);
2. flags a VIN + receiving date that already occurs higher up in the table (duplicate);
3. writes `OK` or the list of issues into a **Quick_Check** column and a timestamp into **Updated_At** (both columns are created if missing), and tints the Quick_Check cell green/red.

It does **not** look up suppliers or purchase orders and does not decide a final Status – that is Power Query's job.

## Setup
1. Needs Excel with the **Automate** tab (Microsoft 365 business/education; the workbook must be saved in OneDrive or SharePoint).
2. Open `Vehicle_Receiving_Automation.xlsx` → **Automate → New Script**.
3. Delete the template code, paste the full contents of `ValidateNewRows.ts`, rename the script *Validate New Rows*, **Save**.
4. Type or paste new rows at the bottom of the Raw_Data table, then press **Run**.

Settings at the top of the file: `SHEET_NAME`, `CHECK_COLUMN`, `STAMP_COLUMN`, and `RECHECK_ALL` (set to `true` to re-validate every row).

## Important limitation
If Raw_Data is loaded by the Power Query query `q_RawVehicleData`, the next refresh rewrites that table. The helper columns are matched to rows by position, so after a refresh with different data they may no longer line up. Treat Quick_Check/Updated_At as a convenience for the current working session, not as a record.

## How it was tested
The TypeScript was compiled and run in Node.js against a mock workbook built from `data/vehicle_receiving_raw.csv`: for the 12 record-level rules the script's findings matched the reference model for all 60 rows, and a second run skipped the already-stamped rows (see `TEST_CASES.md`, section C). It has **not** been run inside Excel itself, so check it once on a copy of your workbook.

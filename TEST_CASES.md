# TEST_CASES.md

Test plan for the **Vehicle Receiving Automation Dashboard**. Every validation rule is covered by at least one test, using records that already exist in `data/vehicle_receiving_raw.csv`.

## How to read the result columns

| Column | Meaning |
|---|---|
| **Expected result** | What the rule should produce. Written by hand from the rule definition. |
| **Actual result (reference model)** | Real output of `dev-tools/reference_model.py` run on the sample CSVs. The reference model is a Python re-implementation of the same rules. `dev-tools/build_test_cases.py` stops with an error if any actual result differs from the expected one, so every row below matched when this file was generated. |
| **Excel result / Pass-Fail** | **Left blank on purpose.** The Power Query M code has not been executed in this environment (no Excel available). Run the tests in Excel after setup and record what you see. |

Reproduce the reference run with `AS_OF = 2026-12-20`: set `q_AsOfDate` to `#date(2026, 12, 20)` (see `power-query/02_q_AsOfDate.m`). Future-date test inputs use the years 2029/2030, so they stay in the future for years regardless.

## A. Validation rule tests (row level)

To check in Excel: open **Exceptions** (or **Cleaned_Data** for Approved) and filter the `Record_ID` column.

| ID | Rule tested | Test input (raw CSV values) | Expected result | Actual result (reference model) | Excel result | Pass / Fail |
|---|---|---|---|---|---|---|
| TC-01 | Valid record passes | VR-2026-0001: VIN=`1FTHX99G4RH998698`, Supplier Name=`Atlas Motors LLC`, Receiving Date=`2026-11-16`, PO Number=`PO-10401`, Unit Cost (USD)=`38450.00` | VR-0001: Approved | VR-0001: Approved | | ☐ |
| TC-02 | Supplier names are trimmed, case-folded and mapped to the supplier master | VR-2026-0004: Supplier Name=`pacific coast auto supply`<br>VR-2026-0005: Supplier Name=`  Pacific Coast Auto Supply Inc  `, Unit Cost (USD)=` 33150 `<br>VR-2026-0007: Supplier Name=`Summit  Fleet  Partners LLC`<br>VR-2026-0009: Supplier Name=`HARBOR CITY WHOLESALE INC` | VR-0004: Approved → Supplier=Pacific Coast Auto Supply<br>VR-0005: Approved → Supplier=Pacific Coast Auto Supply<br>VR-0007: Approved → Supplier=Summit Fleet Partners<br>VR-0009: Approved → Supplier=Harbor City Wholesale | VR-0004: Approved → Supplier=Pacific Coast Auto Supply<br>VR-0005: Approved → Supplier=Pacific Coast Auto Supply<br>VR-0007: Approved → Supplier=Summit Fleet Partners<br>VR-0009: Approved → Supplier=Harbor City Wholesale | | ☐ |
| TC-03 | Supplier alias + PO text variant + name capitalisation | VR-2026-0012: Supplier Name=`Atlas Mtrs`, PO Number=`PO 10406`, Received By=`J. alvarez` | VR-0012: Approved → Supplier=Atlas Motors LLC, PO_Number=PO-10406, Received_By=J. Alvarez | VR-0012: Approved → Supplier=Atlas Motors LLC, PO_Number=PO-10406, Received_By=J. Alvarez | | ☐ |
| TC-04 | Alternative date format, currency text and lower-case PO convert correctly | VR-2026-0013: Receiving Date=`11/20/2026`, Unit Cost (USD)=`$31,200.00`<br>VR-2026-0011: PO Number=`po-10405` | VR-0013: Approved → Receiving_Date=2026-11-20, Cost=31200.0<br>VR-0011: Approved → PO_Number=PO-10405 | VR-0013: Approved → Receiving_Date=2026-11-20, Cost=31200.0<br>VR-0011: Approved → PO_Number=PO-10405 | | ☐ |
| TC-05 | VIN with wrong length (16 and 18 characters) | VR-2026-0021: VIN=`3TMJPJLM0SN46861`<br>VR-2026-0026: VIN=`4T1MG9XU0SV1452447` | VR-0021: Rejected: Invalid VIN format<br>VR-0026: Rejected: Invalid VIN format | VR-0021: Rejected: Invalid VIN format<br>VR-0026: Rejected: Invalid VIN format | | ☐ |
| TC-06 | VIN containing the forbidden letters O, I or Q | VR-2026-0022: VIN=`1C6WMOMT5RR764725`<br>VR-2026-0023: VIN=`1N475HUG5IG301756`<br>VR-2026-0024: VIN=`4S4MQZLZ7SU983194` | VR-0022: Rejected: Invalid VIN format<br>VR-0023: Rejected: Invalid VIN format<br>VR-0024: Rejected: Invalid VIN format | VR-0022: Rejected: Invalid VIN format<br>VR-0023: Rejected: Invalid VIN format<br>VR-0024: Rejected: Invalid VIN format | | ☐ |
| TC-07 | VIN containing a special character | VR-2026-0025: VIN=`1FMPVUJG-RJ162105` | VR-0025: Rejected: Invalid VIN format | VR-0025: Rejected: Invalid VIN format | | ☐ |
| TC-08 | Missing VIN | VR-2026-0020: VIN=`(blank)`, Supplier Name=`Atlas Motors LLC` | VR-0020: Rejected: Missing VIN | VR-0020: Rejected: Missing VIN | | ☐ |
| TC-09 | Negative cost | VR-2026-0027: Unit Cost (USD)=`-1850.00` | VR-0027: Rejected: Invalid or negative cost | VR-0027: Rejected: Invalid or negative cost | | ☐ |
| TC-10 | Non-numeric cost and zero cost | VR-2026-0028: Unit Cost (USD)=`TBD`<br>VR-2026-0029: Unit Cost (USD)=`0` | VR-0028: Rejected: Invalid or negative cost<br>VR-0029: Rejected: Invalid or negative cost | VR-0028: Rejected: Invalid or negative cost<br>VR-0029: Rejected: Invalid or negative cost | | ☐ |
| TC-11 | Missing cost (required field) | VR-2026-0030: Unit Cost (USD)=`(blank)` | VR-0030: Needs Review: Missing cost | VR-0030: Needs Review: Missing cost | | ☐ |
| TC-12 | Missing supplier | VR-2026-0031: Supplier Name=`(blank)` | VR-0031: Needs Review: Missing supplier | VR-0031: Needs Review: Missing supplier | | ☐ |
| TC-13 | Supplier not in the supplier master | VR-2026-0032: Supplier Name=`Metro Auto Brokers` | VR-0032: Needs Review: Unrecognized supplier | VR-0032: Needs Review: Unrecognized supplier | | ☐ |
| TC-14 | Missing receiving date | VR-2026-0033: Receiving Date=`(blank)` | VR-0033: Needs Review: Missing receiving date | VR-0033: Needs Review: Missing receiving date | | ☐ |
| TC-15 | Impossible receiving date (month 13) | VR-2026-0034: Receiving Date=`2026-13-05` | VR-0034: Needs Review: Invalid receiving date | VR-0034: Needs Review: Invalid receiving date | | ☐ |
| TC-16 | Future receiving date (as-of date 2026-12-20) | VR-2026-0035: Receiving Date=`2029-12-03`<br>VR-2026-0036: Receiving Date=`2030-01-09` | VR-0035: Needs Review: Future receiving date<br>VR-0036: Needs Review: Future receiving date | VR-0035: Needs Review: Future receiving date<br>VR-0036: Needs Review: Future receiving date | | ☐ |
| TC-17 | Missing purchase-order number | VR-2026-0037: PO Number=`(blank)` | VR-0037: Needs Review: Missing PO number | VR-0037: Needs Review: Missing PO number | | ☐ |
| TC-18 | Invalid purchase-order format (text, or digits without PO- prefix) | VR-2026-0038: PO Number=`TBD`<br>VR-2026-0039: PO Number=`10406` | VR-0038: Needs Review: Invalid PO format<br>VR-0039: Needs Review: Invalid PO format | VR-0038: Needs Review: Invalid PO format<br>VR-0039: Needs Review: Invalid PO format | | ☐ |
| TC-19 | Purchase order not found in purchase_orders.csv | VR-2026-0040: PO Number=`PO-99999` | VR-0040: Needs Review: PO not found | VR-0040: Needs Review: PO not found | | ☐ |
| TC-20 | Purchase order is Cancelled | VR-2026-0041: PO Number=`PO-10409` | VR-0041: Needs Review: PO cancelled | VR-0041: Needs Review: PO cancelled | | ☐ |
| TC-21 | Supplier differs from the supplier on the purchase order | VR-2026-0042: Supplier Name=`Redwood Vehicle Group`, PO Number=`PO-10404` | VR-0042: Needs Review: Supplier does not match PO | VR-0042: Needs Review: Supplier does not match PO | | ☐ |
| TC-22 | Missing vehicle model | VR-2026-0043: Vehicle Model=`(blank)` | VR-0043: Needs Review: Missing vehicle model | VR-0043: Needs Review: Missing vehicle model | | ☐ |
| TC-23 | Exact duplicate on the same day (same VIN + date) | VR-2026-0001: VIN=`1FTHX99G4RH998698`, Receiving Date=`2026-11-16`<br>VR-2026-0014: VIN=`1FTHX99G4RH998698`, Receiving Date=`2026-11-16` | VR-0001: Approved<br>VR-0014: Duplicate: Duplicate VIN and date | VR-0001: Approved<br>VR-0014: Duplicate: Duplicate VIN and date | | ☐ |
| TC-24 | Duplicate found only AFTER cleaning (lower-case VIN with spaces) | VR-2026-0044: VIN=`5NMHSZ6Z4SC117443`, Receiving Date=`2026-12-07`<br>VR-2026-0045: VIN=` 5nmhsz6z4sc117443 `, Receiving Date=`2026-12-07` | VR-0044: Approved<br>VR-0045: Duplicate: Duplicate VIN and date | VR-0044: Approved<br>VR-0045: Duplicate: Duplicate VIN and date | | ☐ |
| TC-25 | Same record entered three times | VR-2026-0052: VIN=`1C4BP69U9SW518380`, Receiving Date=`2026-12-11`<br>VR-2026-0053: VIN=`1C4BP69U9SW518380`, Receiving Date=`2026-12-11`<br>VR-2026-0054: VIN=`1C4BP69U9SW518380`, Receiving Date=`2026-12-11` | VR-0052: Approved<br>VR-0053: Duplicate: Duplicate VIN and date<br>VR-0054: Duplicate: Duplicate VIN and date | VR-0052: Approved<br>VR-0053: Duplicate: Duplicate VIN and date<br>VR-0054: Duplicate: Duplicate VIN and date | | ☐ |
| TC-26 | Same VIN received on a DIFFERENT date (re-receipt) | VR-2026-0005: VIN=`2T38H4985SN846978`, Receiving Date=`2026-11-17`<br>VR-2026-0018: VIN=`2T38H4985SN846978`, Receiving Date=`2026-11-25`<br>VR-2026-0055: VIN=`1FT85SAF2RD417075`, Receiving Date=`2026-12-14` | VR-0005: Approved<br>VR-0018: Needs Review: VIN received on another date<br>VR-0055: Needs Review: VIN received on another date | VR-0005: Approved<br>VR-0018: Needs Review: VIN received on another date<br>VR-0055: Needs Review: VIN received on another date | | ☐ |
| TC-27 | Several problems on one record: Rejected wins, all reasons listed | VR-2026-0051: Supplier Name=`(blank)`, PO Number=`TBD`, Unit Cost (USD)=`-500` | VR-0051: Rejected: Invalid or negative cost; Missing supplier; Invalid PO format | VR-0051: Rejected: Invalid or negative cost; Missing supplier; Invalid PO format | | ☐ |

## B. Output and Dashboard tests

| ID | Rule tested | Test input | Expected result | Actual result (reference model) | Excel result | Pass / Fail |
|---|---|---|---|---|---|---|
| TC-28 | Output split: Cleaned_Data + Exceptions = Raw_Data (reconciliation) | Sample CSV with 60 data rows. | Approved 29 + Exceptions 31 = 60. Dashboard RECONCILIATION shows OK. | Approved 29 + Exceptions 31 = 60 | | ☐ |
| TC-29 | Status counts on the Dashboard | Sample CSV, as-of date 2026-12-20. | Approved 29, Needs Review 16, Rejected 11, Duplicate 4. | Approved 29, Needs Review 16, Rejected 11, Duplicate 4 | | ☐ |
| TC-30 | Cost KPIs on the Dashboard | Sum of Cost on approved records; sum of positive costs on exception records. | Total vehicle cost (approved) = $1,028,925.00; cost pending review = $956,775.00 (positive costs on the 31 exception records). | Approved cost $1,028,925.00; pending $956,775.00 | | ☐ |
| TC-31 | Refresh after replacing the raw CSV | Append one valid row (`VR-2026-0061`, new unique VIN, date 2026-12-18, PO-10401, Atlas Motors LLC, cost 39100.00) to a copy of the CSV, then Data > Refresh All | Approved becomes 30, Total 61, Reconciliation stays OK. | Approved 30, Total 61 (reference model) | | ☐ |
| TC-32 | Raw file with a blank line at the end / extra spaces in headers | Add an empty last line to the CSV; add a trailing space to the `VIN` header | Query still loads; blank line ignored; column `VIN` still recognised. Row count unchanged. | Not simulated by the reference model (M-specific behaviour) | | ☐ |
| TC-33 | Dashboard conditional formatting | Sample data loaded | Needs Review = amber, Rejected = red, Duplicate = orange, Approval rate < 70% = red, RECONCILIATION OK = green. | Visual check only | | ☐ |

## C. Optional Office Script tests

The script (`office-scripts/ValidateNewRows.ts`) is optional. Its logic was exercised by transpiling the TypeScript and running it against a mock workbook built from `vehicle_receiving_raw.csv` (not inside Excel). Results of that run:

| ID | Test | Expected | Actual (mock-workbook run) | Excel result | Pass / Fail |
|---|---|---|---|---|---|
| OS-01 | Row-level checks equal the Power Query reasons for the 12 record-level rules (missing/invalid VIN, supplier, date, PO, model, cost, duplicates) | 0 differences over 60 rows | 60 rows compared, 0 differences | | ☐ |
| OS-02 | New rows are stamped and flagged | 60 rows checked, 25 flagged, `Updated_At` filled | 60 checked, 25 flagged | | ☐ |
| OS-03 | Second run skips rows that already have `Updated_At` | 0 rows checked, nothing changed | 0 checked, table unchanged | | ☐ |

Not covered by the script by design: supplier-master lookup, PO lookup / cancelled / supplier-mismatch, and 'VIN received on another date' (these need reference tables and are done in Power Query).

## D. Sign-off

| Tester | Date | Excel version | Overall result |
|---|---|---|---|
| | | | |

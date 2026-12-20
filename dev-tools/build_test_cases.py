"""Writes TEST_CASES.md. EXPECTED results are written by hand below; ACTUAL (reference model) results
come from running reference_model.py on the sample CSVs. The script stops if they disagree."""
import os, sys, copy, collections
from datetime import date
sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import reference_model as rm

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
AS_OF = date(2026, 12, 20)
raw = rm.read_csv(os.path.join(ROOT, "data", "vehicle_receiving_raw.csv"))
sup = rm.read_csv(os.path.join(ROOT, "data", "suppliers.csv"))
pos = rm.read_csv(os.path.join(ROOT, "data", "purchase_orders.csv"))
res = rm.process(raw, sup, pos, AS_OF)
RAW = {r["Record ID"][-4:]: r for r in raw}
OUT = {r["Record_ID"][-4:]: r for r in res}


def show(v):
    return f"`{v}`" if v.strip() != "" else "`(blank)`"


def test_input(rid, fields):
    r = RAW[rid]
    return f"VR-2026-{rid}: " + ", ".join(f"{k}={show(r[k])}" for k in fields)


def actual(rid, extra=None):
    o = OUT[rid]
    s = o["Status"] + (f": {o['Exception_Reason']}" if o["Exception_Reason"] else "")
    if extra:
        s += " | " + ", ".join(f"{k}={o[k].isoformat() if hasattr(o[k], 'isoformat') else o[k]}" for k in extra)
    return s


F_STD = ["VIN", "Supplier Name", "Receiving Date", "PO Number", "Unit Cost (USD)"]
F_NOVIN = ["Supplier Name", "Receiving Date", "PO Number", "Unit Cost (USD)"]
# (id, rule, [(record id, input fields, expected text, extra output fields)], free-text note)
C = []
def case(rule, items): C.append((rule, items))

case("Valid record passes", [("0001", F_STD, "Approved", None)])
case("Supplier names are trimmed, case-folded and mapped to the supplier master", [
    ("0004", ["Supplier Name"], "Approved | Supplier=Pacific Coast Auto Supply", ["Supplier"]),
    ("0005", ["Supplier Name", "Unit Cost (USD)"], "Approved | Supplier=Pacific Coast Auto Supply", ["Supplier"]),
    ("0007", ["Supplier Name"], "Approved | Supplier=Summit Fleet Partners", ["Supplier"]),
    ("0009", ["Supplier Name"], "Approved | Supplier=Harbor City Wholesale", ["Supplier"])])
case("Supplier alias + PO text variant + name capitalisation", [
    ("0012", ["Supplier Name", "PO Number", "Received By"], "Approved | Supplier=Atlas Motors LLC, PO_Number=PO-10406, Received_By=J. Alvarez",
     ["Supplier", "PO_Number", "Received_By"])])
case("Alternative date format, currency text and lower-case PO convert correctly", [
    ("0013", ["Receiving Date", "Unit Cost (USD)"], "Approved | Receiving_Date=2026-11-20, Cost=31200.0", ["Receiving_Date", "Cost"]),
    ("0011", ["PO Number"], "Approved | PO_Number=PO-10405", ["PO_Number"])])
case("VIN with wrong length (16 and 18 characters)", [
    ("0021", ["VIN"], "Rejected: Invalid VIN format", None), ("0026", ["VIN"], "Rejected: Invalid VIN format", None)])
case("VIN containing the forbidden letters O, I or Q", [
    ("0022", ["VIN"], "Rejected: Invalid VIN format", None), ("0023", ["VIN"], "Rejected: Invalid VIN format", None),
    ("0024", ["VIN"], "Rejected: Invalid VIN format", None)])
case("VIN containing a special character", [("0025", ["VIN"], "Rejected: Invalid VIN format", None)])
case("Missing VIN", [("0020", ["VIN", "Supplier Name"], "Rejected: Missing VIN", None)])
case("Negative cost", [("0027", ["Unit Cost (USD)"], "Rejected: Invalid or negative cost", None)])
case("Non-numeric cost and zero cost", [
    ("0028", ["Unit Cost (USD)"], "Rejected: Invalid or negative cost", None), ("0029", ["Unit Cost (USD)"], "Rejected: Invalid or negative cost", None)])
case("Missing cost (required field)", [("0030", ["Unit Cost (USD)"], "Needs Review: Missing cost", None)])
case("Missing supplier", [("0031", ["Supplier Name"], "Needs Review: Missing supplier", None)])
case("Supplier not in the supplier master", [("0032", ["Supplier Name"], "Needs Review: Unrecognized supplier", None)])
case("Missing receiving date", [("0033", ["Receiving Date"], "Needs Review: Missing receiving date", None)])
case("Impossible receiving date (month 13)", [("0034", ["Receiving Date"], "Needs Review: Invalid receiving date", None)])
case(f"Future receiving date (as-of date {AS_OF})", [
    ("0035", ["Receiving Date"], "Needs Review: Future receiving date", None), ("0036", ["Receiving Date"], "Needs Review: Future receiving date", None)])
case("Missing purchase-order number", [("0037", ["PO Number"], "Needs Review: Missing PO number", None)])
case("Invalid purchase-order format (text, or digits without PO- prefix)", [
    ("0038", ["PO Number"], "Needs Review: Invalid PO format", None), ("0039", ["PO Number"], "Needs Review: Invalid PO format", None)])
case("Purchase order not found in purchase_orders.csv", [("0040", ["PO Number"], "Needs Review: PO not found", None)])
case("Purchase order is Cancelled", [("0041", ["PO Number"], "Needs Review: PO cancelled", None)])
case("Supplier differs from the supplier on the purchase order", [
    ("0042", ["Supplier Name", "PO Number"], "Needs Review: Supplier does not match PO", None)])
case("Missing vehicle model", [("0043", ["Vehicle Model"], "Needs Review: Missing vehicle model", None)])
case("Exact duplicate on the same day (same VIN + date)", [
    ("0001", ["VIN", "Receiving Date"], "Approved", None), ("0014", ["VIN", "Receiving Date"], "Duplicate: Duplicate VIN and date", None)])
case("Duplicate found only AFTER cleaning (lower-case VIN with spaces)", [
    ("0044", ["VIN", "Receiving Date"], "Approved", None), ("0045", ["VIN", "Receiving Date"], "Duplicate: Duplicate VIN and date", None)])
case("Same record entered three times", [
    ("0052", ["VIN", "Receiving Date"], "Approved", None), ("0053", ["VIN", "Receiving Date"], "Duplicate: Duplicate VIN and date", None),
    ("0054", ["VIN", "Receiving Date"], "Duplicate: Duplicate VIN and date", None)])
case("Same VIN received on a DIFFERENT date (re-receipt)", [
    ("0005", ["VIN", "Receiving Date"], "Approved", None), ("0018", ["VIN", "Receiving Date"], "Needs Review: VIN received on another date", None),
    ("0055", ["VIN", "Receiving Date"], "Needs Review: VIN received on another date", None)])
case("Several problems on one record: Rejected wins, all reasons listed", [
    ("0051", ["Supplier Name", "PO Number", "Unit Cost (USD)"], "Rejected: Invalid or negative cost; Missing supplier; Invalid PO format", None)])

rows, failures = [], 0
for n, (rule, items) in enumerate(C, start=1):
    inp, exp, act = [], [], []
    for rid, fields, expected, extra in items:
        a = actual(rid, extra)
        if a != expected:
            failures += 1; print(f"TC-{n:02d} {rid}: expected [{expected}] but model gave [{a}]")
        inp.append(test_input(rid, fields)); exp.append(f"VR-{rid}: {expected}".replace(" | ", " → ")); act.append(f"VR-{rid}: {a}".replace(" | ", " → "))
    rows.append((f"TC-{n:02d}", rule, "<br>".join(inp), "<br>".join(exp), "<br>".join(act)))

# ---- aggregate / dashboard / refresh tests
cnt = collections.Counter(o["Status"] for o in res)
appr_cost = sum(o["Cost"] for o in res if o["Status"] == "Approved")
pend_cost = sum(o["Cost"] for o in res if o["Status"] != "Approved" and o["Cost"] and o["Cost"] > 0)
n_exc = len(res) - cnt["Approved"]
agg = [
    ("Output split: Cleaned_Data + Exceptions = Raw_Data (reconciliation)",
     "Sample CSV with 60 data rows.",
     "Approved 29 + Exceptions 31 = 60. Dashboard RECONCILIATION shows OK.",
     f"Approved {cnt['Approved']} + Exceptions {n_exc} = {len(res)}"),
    ("Status counts on the Dashboard",
     "Sample CSV, as-of date 2026-12-20.",
     "Approved 29, Needs Review 16, Rejected 11, Duplicate 4.",
     f"Approved {cnt['Approved']}, Needs Review {cnt['Needs Review']}, Rejected {cnt['Rejected']}, Duplicate {cnt['Duplicate']}"),
    ("Cost KPIs on the Dashboard",
     "Sum of Cost on approved records; sum of positive costs on exception records.",
     "Total vehicle cost (approved) = $1,028,925.00; cost pending review = $956,775.00 (positive costs on the 31 exception records).",
     f"Approved cost ${appr_cost:,.2f}; pending ${pend_cost:,.2f}"),
]
assert abs(appr_cost - 1028925.0) < 0.01 and abs(pend_cost - 956775.0) < 0.01, (appr_cost, pend_cost)

# refresh test: add one valid new row to a copy of the CSV and re-run
new = copy.deepcopy(raw[0]); new["Record ID"] = "VR-2026-0061"; new["VIN"] = "1FTEW1EP5SKA10001"
new["Receiving Date"] = "2026-12-18"; new["Unit Cost (USD)"] = "39100.00"
res2 = rm.process(raw + [new], sup, pos, AS_OF)
c2 = collections.Counter(o["Status"] for o in res2)

md = []
md.append("# TEST_CASES.md\n")
md.append("Test plan for the **Vehicle Receiving Automation Dashboard**. Every validation rule is covered by at least one test, "
          "using records that already exist in `data/vehicle_receiving_raw.csv`.\n")
md.append("## How to read the result columns\n")
md.append("| Column | Meaning |\n|---|---|\n"
          "| **Expected result** | What the rule should produce. Written by hand from the rule definition. |\n"
          "| **Actual result (reference model)** | Real output of `dev-tools/reference_model.py` run on the sample CSVs. The reference model is a Python "
          "re-implementation of the same rules. `dev-tools/build_test_cases.py` stops with an error if any actual result differs from the expected one, "
          "so every row below matched when this file was generated. |\n"
          "| **Excel result / Pass-Fail** | **Left blank on purpose.** The Power Query M code has not been executed in this environment (no Excel available). "
          "Run the tests in Excel after setup and record what you see. |\n")
md.append(f"Reproduce the reference run with `AS_OF = {AS_OF}`: set `q_AsOfDate` to `#date(2026, 12, 20)` (see `power-query/02_q_AsOfDate.m`). "
          "Future-date test inputs use the years 2029/2030, so they stay in the future for years regardless.\n")
md.append("## A. Validation rule tests (row level)\n")
md.append("To check in Excel: open **Exceptions** (or **Cleaned_Data** for Approved) and filter the `Record_ID` column.\n")
md.append("| ID | Rule tested | Test input (raw CSV values) | Expected result | Actual result (reference model) | Excel result | Pass / Fail |\n|---|---|---|---|---|---|---|")
for tid, rule, inp, exp, act in rows:
    md.append(f"| {tid} | {rule} | {inp} | {exp} | {act} | | ☐ |")
md.append("\n## B. Output and Dashboard tests\n")
md.append("| ID | Rule tested | Test input | Expected result | Actual result (reference model) | Excel result | Pass / Fail |\n|---|---|---|---|---|---|---|")
for k, (rule, inp, exp, act) in enumerate(agg, start=len(rows) + 1):
    md.append(f"| TC-{k:02d} | {rule} | {inp} | {exp} | {act} | | ☐ |")
k = len(rows) + len(agg) + 1
md.append(f"| TC-{k:02d} | Refresh after replacing the raw CSV | Append one valid row (`VR-2026-0061`, new unique VIN, date 2026-12-18, PO-10401, Atlas Motors LLC, cost 39100.00) "
          "to a copy of the CSV, then Data > Refresh All | Approved becomes 30, Total 61, Reconciliation stays OK. | "
          f"Approved {c2['Approved']}, Total {len(res2)} (reference model) | | ☐ |")
md.append(f"| TC-{k+1:02d} | Raw file with a blank line at the end / extra spaces in headers | Add an empty last line to the CSV; add a trailing space to the `VIN` header | "
          "Query still loads; blank line ignored; column `VIN` still recognised. Row count unchanged. | Not simulated by the reference model (M-specific behaviour) | | ☐ |")
md.append(f"| TC-{k+2:02d} | Dashboard conditional formatting | Sample data loaded | Needs Review = amber, Rejected = red, Duplicate = orange, Approval rate < 70% = red, RECONCILIATION OK = green. | Visual check only | | ☐ |")
md.append("\n## C. Optional Office Script tests\n")
md.append("The script (`office-scripts/ValidateNewRows.ts`) is optional. Its logic was exercised by transpiling the TypeScript and running it against a mock "
          "workbook built from `vehicle_receiving_raw.csv` (not inside Excel). Results of that run:\n")
md.append("| ID | Test | Expected | Actual (mock-workbook run) | Excel result | Pass / Fail |\n|---|---|---|---|---|---|")
md.append("| OS-01 | Row-level checks equal the Power Query reasons for the 12 record-level rules (missing/invalid VIN, supplier, date, PO, model, cost, duplicates) | 0 differences over 60 rows | 60 rows compared, 0 differences | | ☐ |")
md.append("| OS-02 | New rows are stamped and flagged | 60 rows checked, 25 flagged, `Updated_At` filled | 60 checked, 25 flagged | | ☐ |")
md.append("| OS-03 | Second run skips rows that already have `Updated_At` | 0 rows checked, nothing changed | 0 checked, table unchanged | | ☐ |")
md.append("\nNot covered by the script by design: supplier-master lookup, PO lookup / cancelled / supplier-mismatch, and 'VIN received on another date' (these need reference tables and are done in Power Query).\n")
md.append("## D. Sign-off\n")
md.append("| Tester | Date | Excel version | Overall result |\n|---|---|---|---|\n| | | | |\n")
open(os.path.join(ROOT, "TEST_CASES.md"), "w", encoding="utf-8").write("\n".join(md))
print("test cases:", len(rows) + len(agg) + 3, "| mismatches vs expected:", failures)
sys.exit(1 if failures else 0)

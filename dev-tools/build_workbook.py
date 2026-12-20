"""
Builds Vehicle_Receiving_Automation.xlsx (run from the project root after generate_data.py).

The workbook ships with a SNAPSHOT of the pipeline output (computed by reference_model.py, which
mirrors the Power Query rules) so that the Dashboard is populated on first open. Once the Power
Query queries are loaded (see power-query/00_SETUP_INSTRUCTIONS.txt) the snapshot is replaced by
the live query results. All Dashboard cells are ordinary Excel formulas.
"""
import os, sys
from datetime import date, datetime
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.formatting.rule import CellIsRule, FormulaRule, DataBarRule
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.utils import get_column_letter as L

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
import reference_model as rm

ROOT = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..")
AS_OF = date(2026, 12, 20)
LAST = 5000     # formulas look at rows 5..5000 of each data sheet

raw = rm.read_csv(os.path.join(ROOT, "data", "vehicle_receiving_raw.csv"))
sup = rm.read_csv(os.path.join(ROOT, "data", "suppliers.csv"))
pos = rm.read_csv(os.path.join(ROOT, "data", "purchase_orders.csv"))
res = rm.process(raw, sup, pos, AS_OF)
approved = [r for r in res if r["Status"] == "Approved"]
order = {"Rejected": 1, "Needs Review": 2, "Duplicate": 3}
exceptions = sorted([r for r in res if r["Status"] != "Approved"], key=lambda r: (order[r["Status"]], r["Source_Row"]))

# ---------------------------------------------------------------- styles
FONT = "Arial"
NAVY, TEAL, LIGHT, GREY = "1F3A5F", "2A7F9E", "EAF1F8", "6B7280"
f = lambda **k: Font(name=FONT, size=k.pop("size", 10), **k)
fill = lambda c: PatternFill("solid", start_color=c, end_color=c)
thin = Side(style="thin", color="D0D7DE")
box = Border(left=thin, right=thin, top=thin, bottom=thin)
CURRENCY = '$#,##0.00;[Red]($#,##0.00);"-"'
CURRENCY0 = '$#,##0;[Red]($#,##0);"-"'

wb = Workbook()
ws_ins = wb.active; ws_ins.title = "Instructions"
ws_raw = wb.create_sheet("Raw_Data")
ws_cln = wb.create_sheet("Cleaned_Data")
ws_exc = wb.create_sheet("Exceptions")
ws_dash = wb.create_sheet("Dashboard")
ws_ref = wb.create_sheet("Reference_Data")
for w, c in [(ws_ins, "7F8C8D"), (ws_raw, "7F8C8D"), (ws_cln, "2E7D32"), (ws_exc, "C62828"),
             (ws_dash, NAVY), (ws_ref, "7F8C8D")]:
    w.sheet_properties.tabColor = c


def title(ws, text, sub):
    ws["A1"] = text; ws["A1"].font = f(size=16, bold=True, color=NAVY)
    ws["A2"] = sub; ws["A2"].font = f(size=9, italic=True, color=GREY)
    ws.row_dimensions[1].height = 24


def add_table(ws, name, ref, style="TableStyleMedium2", stripes=True):
    t = Table(displayName=name, ref=ref)
    t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=stripes, showColumnStripes=False)
    ws.add_table(t)


def header_row(ws, row, headers, col0=1):
    for i, h in enumerate(headers):
        c = ws.cell(row=row, column=col0 + i, value=h)
        c.font = f(bold=True, color="FFFFFF"); c.fill = fill(NAVY)
        c.alignment = Alignment(vertical="center", wrap_text=True)
    ws.row_dimensions[row].height = 22


def body_font(ws, r1, r2, c1, c2):
    for r in range(r1, r2 + 1):
        for c in range(c1, c2 + 1):
            ws.cell(row=r, column=c).font = f()


def widths(ws, spec):
    for col, w in spec.items():
        ws.column_dimensions[col].width = w

# ================================================================ Raw_Data
title(ws_raw, "Raw Vehicle Receiving Data",
      "Exactly as received from suppliers (all values are text). Loaded by query q_RawVehicleData - do not clean or edit here.")
raw_headers = list(raw[0].keys())
header_row(ws_raw, 4, raw_headers)
for i, r in enumerate(raw, start=5):
    for j, h in enumerate(raw_headers, start=1):
        v = r[h]
        c = ws_raw.cell(row=i, column=j, value=v if v != "" else None)
        c.font = f(); c.number_format = "@"
rl = 4 + len(raw)
add_table(ws_raw, "tblRawData", f"A4:{L(len(raw_headers))}{rl}")
widths(ws_raw, {"A": 15, "B": 22, "C": 30, "D": 15, "E": 12, "F": 12, "G": 16, "H": 11, "I": 15, "J": 13, "K": 40})
ws_raw.freeze_panes = "B5"
# visual cues only (the authoritative rules live in Power Query)
cue = fill("FDE2E2")
for col in "BCDEGI":
    ws_raw.conditional_formatting.add(f"{col}5:{col}2000",
        FormulaRule(formula=[f'AND($A5<>"",LEN(TRIM({col}5))=0)'], fill=cue))
ws_raw.conditional_formatting.add("B5:B2000",
    FormulaRule(formula=['AND(LEN(TRIM(B5))>0,LEN(TRIM(B5))<>17)'], fill=cue))
# data validation for rows typed by hand (warning only - the import itself is never blocked)
dv_vin = DataValidation(type="custom", allow_blank=True, showErrorMessage=True, errorStyle="warning",
    formula1='AND(LEN(TRIM(B5))=17,ISERROR(SEARCH("I",B5)),ISERROR(SEARCH("O",B5)),ISERROR(SEARCH("Q",B5)))',
    errorTitle="Check VIN", error="A VIN must be exactly 17 characters and cannot contain the letters I, O or Q.")
dv_po = DataValidation(type="custom", allow_blank=True, showErrorMessage=True, errorStyle="warning",
    formula1='LEFT(UPPER(TRIM(E5)),3)="PO-"', errorTitle="Check PO number", error="PO numbers look like PO-10401.")
dv_cost = DataValidation(type="custom", allow_blank=True, showErrorMessage=True, errorStyle="warning",
    formula1='IFERROR(VALUE(SUBSTITUTE(SUBSTITUTE(I5,"$",""),",",""))>0,FALSE)',
    errorTitle="Check cost", error="Cost must be a number greater than zero.")
for dv, rng in [(dv_vin, "B5:B2000"), (dv_po, "E5:E2000"), (dv_cost, "I5:I2000")]:
    ws_raw.add_data_validation(dv); dv.add(rng)

# ================================================================ Cleaned_Data / Exceptions
out_cols = ["Source_Row", "Record_ID", "VIN", "Supplier", "Receiving_Date", "PO_Number", "Make", "Model",
            "Model_Year", "Cost", "Received_By", "Notes", "Status", "Exception_Reason"]
fmt = {"Receiving_Date": "yyyy-mm-dd", "Cost": CURRENCY, "Model_Year": "0", "Source_Row": "0"}
colw = {"A": 11, "B": 15, "C": 21, "D": 27, "E": 15, "F": 12, "G": 12, "H": 16, "I": 12, "J": 14, "K": 13,
        "L": 38, "M": 14, "N": 52}


def fill_sheet(ws, rows, cols, tname, style, stripes=True):
    header_row(ws, 4, cols)
    for i, r in enumerate(rows, start=5):
        for j, h in enumerate(cols, start=1):
            c = ws.cell(row=i, column=j, value=r[h]); c.font = f()
            if h in fmt: c.number_format = fmt[h]
    add_table(ws, tname, f"A4:{L(len(cols))}{4 + len(rows)}", style, stripes)
    ws.freeze_panes = "C5"


title(ws_cln, "Cleaned Data - Approved Vehicles",
      "Output of query q_ApprovedVehicles: records that passed every validation rule (Status = Approved).")
fill_sheet(ws_cln, approved, out_cols[:-1], "tblCleaned", "TableStyleMedium7")
widths(ws_cln, colw)
ws_cln.conditional_formatting.add("M5:M2000", CellIsRule(operator="equal", formula=['"Approved"'],
    font=Font(name=FONT, bold=True, color="1B5E20"), fill=fill("DCEFDC")))

title(ws_exc, "Exceptions - Records Requiring Attention",
      "Output of query q_Exceptions: Rejected, Needs Review and Duplicate records with the reason(s). Sorted by severity.")
fill_sheet(ws_exc, exceptions, out_cols, "tblExceptions", "TableStyleLight1", stripes=False)
widths(ws_exc, colw)
for status, row_c, cell_c, fc in [("Rejected", "FDE7E7", "C62828", "FFFFFF"),
                                   ("Needs Review", "FFF4D6", "F9A825", "000000"),
                                   ("Duplicate", "E8ECF1", "607D8B", "FFFFFF")]:
    ws_exc.conditional_formatting.add("M5:M2000", CellIsRule(operator="equal", formula=[f'"{status}"'],
        font=Font(name=FONT, bold=True, color=fc), fill=fill(cell_c)))
    ws_exc.conditional_formatting.add("A5:L2000", FormulaRule(formula=[f'$M5="{status}"'], fill=fill(row_c)))
    ws_exc.conditional_formatting.add("N5:N2000", FormulaRule(formula=[f'$M5="{status}"'], fill=fill(row_c)))

# ================================================================ Reference_Data
title(ws_ref, "Reference Data",
      "Lookup tables used by the queries and the Dashboard. Suppliers and Purchase Orders are loaded by q_Suppliers and q_PurchaseOrders.")
sec = lambda ws, cell, text: (ws.__setitem__(cell, text), setattr(ws[cell], "font", f(bold=True, color=TEAL, size=11)))
sec(ws_ref, "A4", "Supplier master (q_Suppliers)")
header_row(ws_ref, 5, ["Supplier_ID", "Supplier_Name", "Region", "Aliases"], 1)
for i, s in enumerate(sup, start=6):
    for j, h in enumerate(["Supplier_ID", "Supplier_Name", "Region", "Aliases"], start=1):
        ws_ref.cell(row=i, column=j, value=s[h]).font = f()
add_table(ws_ref, "tblSuppliers", f"A5:D{5 + len(sup)}")

sec(ws_ref, "F4", "Purchase orders (q_PurchaseOrders)")
po_h = ["PO_Number", "Supplier_Name", "PO_Date", "Units_Ordered", "PO_Status"]
header_row(ws_ref, 5, po_h, 6)
for i, p in enumerate(pos, start=6):
    vals = [p["PO_Number"], p["Supplier_Name"], datetime.strptime(p["PO_Date"], "%Y-%m-%d").date(),
            int(p["Units_Ordered"]), p["PO_Status"]]
    for j, v in enumerate(vals, start=6):
        c = ws_ref.cell(row=i, column=j, value=v); c.font = f()
        if j == 8: c.number_format = "yyyy-mm-dd"
add_table(ws_ref, "tblPurchaseOrders", f"F5:J{5 + len(pos)}")

sec(ws_ref, "L4", "Status definitions")
header_row(ws_ref, 5, ["Status", "Meaning", "Typical next step"], 12)
status_defs = [
    ("Approved", "Passed every rule. Loaded to Cleaned_Data.", "None - ready for downstream use."),
    ("Needs Review", "Fixable by a person: missing/odd supplier, date, PO, model, cost or a re-received VIN.", "Look up the correct value, fix it in the source CSV, refresh."),
    ("Duplicate", "Same VIN and receiving date as an earlier record.", "Confirm it is a double entry and delete it from the source CSV."),
    ("Rejected", "Critical data is unusable: VIN missing/invalid or cost invalid/negative/zero.", "Return to supplier / receiving dock for correct information."),
]
for i, row in enumerate(status_defs, start=6):
    for j, v in enumerate(row, start=12):
        c = ws_ref.cell(row=i, column=j, value=v); c.font = f(); c.alignment = Alignment(wrap_text=True, vertical="top")
add_table(ws_ref, "tblStatus", f"L5:N{5 + len(status_defs)}")

sec(ws_ref, "P4", "Exception reason catalogue (drives the Dashboard 'Top exception reasons')")
header_row(ws_ref, 5, ["Reason", "Resulting_Status", "Rule", "Records", "Rank_Key"], 16)
reasons = [
    ("Missing VIN", "Rejected", "VIN is blank."),
    ("Invalid VIN format", "Rejected", "VIN is not exactly 17 characters of A-Z/0-9 excluding I, O, Q."),
    ("Invalid or negative cost", "Rejected", "Cost is not a number, is zero or is negative."),
    ("Missing cost", "Needs Review", "Cost is blank."),
    ("Missing supplier", "Needs Review", "Supplier is blank."),
    ("Unrecognized supplier", "Needs Review", "Supplier text matches no name/alias in suppliers.csv."),
    ("Missing receiving date", "Needs Review", "Receiving date is blank."),
    ("Invalid receiving date", "Needs Review", "Receiving date cannot be read as a date."),
    ("Future receiving date", "Needs Review", "Receiving date is later than the as-of date (today by default)."),
    ("Missing PO number", "Needs Review", "PO number is blank."),
    ("Invalid PO format", "Needs Review", "PO number cannot be read as PO-<digits>."),
    ("PO not found", "Needs Review", "PO number is not in purchase_orders.csv."),
    ("PO cancelled", "Needs Review", "The matching PO has status Cancelled."),
    ("Supplier does not match PO", "Needs Review", "The PO belongs to a different supplier."),
    ("Missing vehicle model", "Needs Review", "Vehicle model is blank."),
    ("VIN received on another date", "Needs Review", "The same VIN was already received on an earlier date."),
    ("Duplicate VIN and date", "Duplicate", "Same VIN + same receiving date as an earlier record."),
]
r0, rN = 6, 5 + len(reasons)
for i, (a, b, c_) in enumerate(reasons, start=6):
    ws_ref.cell(row=i, column=16, value=a); ws_ref.cell(row=i, column=17, value=b); ws_ref.cell(row=i, column=18, value=c_)
    ws_ref.cell(row=i, column=19, value=f'=COUNTIF(Exceptions!$N$5:$N${LAST},"*"&P{i}&"*")')
    ws_ref.cell(row=i, column=20, value=f"=S{i}+(100-ROW())/1000")
    for j in range(16, 21): ws_ref.cell(row=i, column=j).font = f()
    ws_ref.cell(row=i, column=19).number_format = "0"; ws_ref.cell(row=i, column=20).number_format = "0.000"
add_table(ws_ref, "tblReasons", f"P5:T{rN}")

sec(ws_ref, "V4", "Dashboard helper cells")
header_row(ws_ref, 5, ["Setting", "Value", "Note"], 22)
helpers = [
    ("Latest approved receiving date", f"=MAX(Cleaned_Data!$E$5:$E${LAST})", "yyyy-mm-dd", "End point of the trend tables."),
    ("Start of latest week (Monday)", "=W6-WEEKDAY(W6,2)+1", "yyyy-mm-dd", "Weeks run Monday-Sunday."),
    ("As-of date used for the shipped snapshot", AS_OF, "yyyy-mm-dd", "Documentation only. Power Query uses q_AsOfDate."),
]
for i, (a, b, nf, n) in enumerate(helpers, start=6):
    ws_ref.cell(row=i, column=22, value=a).font = f()
    c = ws_ref.cell(row=i, column=23, value=b); c.font = f(); c.number_format = nf
    ws_ref.cell(row=i, column=24, value=n).font = f(italic=True, color=GREY)
widths(ws_ref, {"A": 12, "B": 27, "C": 12, "D": 56, "E": 3, "F": 12, "G": 27, "H": 12, "I": 14, "J": 12, "K": 3,
                "L": 14, "M": 52, "N": 48, "O": 3, "P": 30, "Q": 16, "R": 64, "S": 10, "T": 10, "U": 3,
                "V": 40, "W": 14, "X": 48})
ws_ref.row_dimensions[5].height = 22

# ================================================================ Dashboard
d = ws_dash
d.sheet_view.showGridLines = False
widths(d, {"A": 2, "B": 34, "C": 16, "D": 16, "E": 16, "F": 16, "G": 16, "H": 3})
d["B1"] = "Vehicle Receiving Automation Dashboard"; d["B1"].font = f(size=20, bold=True, color=NAVY)
d.row_dimensions[1].height = 30
d["B2"] = (f'="Data through "&TEXT(Reference_Data!$W$6,"dd mmm yyyy")&" (latest approved receiving date)   |   '
           f'Figures are formulas over the Cleaned_Data and Exceptions sheets"')
d["B2"].font = f(size=9, italic=True, color=GREY)

CL = f"Cleaned_Data!$%s$5:$%s${LAST}"
EX = f"Exceptions!$%s$5:$%s${LAST}"
cl = lambda c: CL % (c, c)
ex = lambda c: EX % (c, c)

kpis = [  # (cell col, row-label, formula, number format)
    ("B", 4, "TOTAL RECEIVED VEHICLES", f"=COUNT({cl('A')})+COUNT({ex('A')})", "#,##0"),
    ("C", 4, "APPROVED", f'=COUNTIF({cl("M")},"Approved")', "#,##0"),
    ("D", 4, "NEEDS REVIEW", f'=COUNTIF({ex("M")},"Needs Review")', "#,##0"),
    ("E", 4, "REJECTED", f'=COUNTIF({ex("M")},"Rejected")', "#,##0"),
    ("F", 4, "DUPLICATE", f'=COUNTIF({ex("M")},"Duplicate")', "#,##0"),
    ("G", 4, "APPROVAL RATE", "=IF(B5=0,0,C5/B5)", "0.0%"),
    ("B", 7, "TOTAL VEHICLE COST (APPROVED)", f"=SUM({cl('J')})", CURRENCY0),
    ("C", 7, "COST PENDING REVIEW", f'=SUMIF({ex("J")},">0")', CURRENCY0),
    ("D", 7, "OPEN EXCEPTIONS", "=D5+E5+F5", "#,##0"),
    ("E", 7, "RAW ROWS LOADED", "=COUNTA(Raw_Data!$A$5:$A$%d)" % LAST, "#,##0"),
    ("F", 7, "RECONCILIATION", '=IF(E8=B5,"OK","MISMATCH")', "@"),
    ("G", 7, "EXCEPTION RATE", "=IF(B5=0,0,D8/B5)", "0.0%"),
]
for col, row, label, formula, nf in kpis:
    lc = d[f"{col}{row}"]; lc.value = label
    lc.font = f(size=8, bold=True, color=GREY); lc.fill = fill(LIGHT)
    lc.alignment = Alignment(horizontal="center", vertical="center", wrap_text=True)
    vc = d[f"{col}{row+1}"]; vc.value = formula; vc.number_format = nf
    vc.font = f(size=18, bold=True, color=NAVY); vc.fill = fill(LIGHT)
    vc.alignment = Alignment(horizontal="center", vertical="center")
    for c in (lc, vc): c.border = box
for r in (4, 7): d.row_dimensions[r].height = 26
for r in (5, 8): d.row_dimensions[r].height = 34
d["B9"] = ("Total Vehicle Cost = sum of Cost on approved records.  Cost Pending Review = positive costs on records still in Exceptions.  "
           "RECONCILIATION checks that Raw rows = Approved + Exceptions.")
d["B9"].font = f(size=8, italic=True, color=GREY)

# KPI conditional formatting
red, amber, green, orange = fill("C62828"), fill("FFE082"), fill("C8E6C9"), fill("FFCC80")
d.conditional_formatting.add("D5", CellIsRule(operator="greaterThan", formula=["0"], fill=amber, font=Font(name=FONT, bold=True, size=18, color="7A5200")))
d.conditional_formatting.add("E5", CellIsRule(operator="greaterThan", formula=["0"], fill=red, font=Font(name=FONT, bold=True, size=18, color="FFFFFF")))
d.conditional_formatting.add("F5", CellIsRule(operator="greaterThan", formula=["0"], fill=orange, font=Font(name=FONT, bold=True, size=18, color="7A3E00")))
d.conditional_formatting.add("D8", CellIsRule(operator="greaterThan", formula=["0"], font=Font(name=FONT, bold=True, size=18, color="C62828")))
d.conditional_formatting.add("G5", CellIsRule(operator="lessThan", formula=["0.7"], fill=red, font=Font(name=FONT, bold=True, size=18, color="FFFFFF")))
d.conditional_formatting.add("G5", CellIsRule(operator="lessThan", formula=["0.9"], fill=amber))
d.conditional_formatting.add("G5", CellIsRule(operator="greaterThanOrEqual", formula=["0.9"], fill=green))
d.conditional_formatting.add("F8", CellIsRule(operator="equal", formula=['"OK"'], fill=green, font=Font(name=FONT, bold=True, size=18, color="1B5E20")))
d.conditional_formatting.add("F8", CellIsRule(operator="notEqual", formula=['"OK"'], fill=red, font=Font(name=FONT, bold=True, size=18, color="FFFFFF")))


def band(row, text):
    for col in "BCDEFG":
        d[f"{col}{row}"].fill = fill(NAVY)
    d[f"B{row}"] = text; d[f"B{row}"].font = f(bold=True, color="FFFFFF", size=11)
    d.row_dimensions[row].height = 20


def colhead(row, labels):
    for col, t in zip("BCDEFG", labels):
        if t == "": continue
        c = d[f"{col}{row}"]; c.value = t
        c.font = f(bold=True, color=NAVY); c.fill = fill("D6E4F0"); c.border = box
        c.alignment = Alignment(horizontal="left" if col == "B" else "center", wrap_text=True)


def cellfmt(ref, nf=None, bold=False, align=None):
    c = d[ref]; c.font = f(bold=bold); c.border = box
    if nf: c.number_format = nf
    if align: c.alignment = Alignment(horizontal=align)

# ---- Section 1: by supplier
band(10, "VEHICLES RECEIVED BY SUPPLIER")
colhead(11, ["Supplier", "Approved", "Needs Review", "Duplicate", "Rejected", "Total"])
SREF = "Reference_Data!$B$6:$B$205"
for r in range(12, 17):
    d[f"B{r}"] = f'=IF(INDEX({SREF},ROWS(B$12:B{r}))="","",INDEX({SREF},ROWS(B$12:B{r})))'
    d[f"C{r}"] = f'=IF($B{r}="","",COUNTIF({cl("D")},$B{r}))'
    d[f"D{r}"] = f'=IF($B{r}="","",COUNTIFS({ex("D")},$B{r},{ex("M")},"Needs Review"))'
    d[f"E{r}"] = f'=IF($B{r}="","",COUNTIFS({ex("D")},$B{r},{ex("M")},"Duplicate"))'
    d[f"F{r}"] = f'=IF($B{r}="","",COUNTIFS({ex("D")},$B{r},{ex("M")},"Rejected"))'
    d[f"G{r}"] = f'=IF($B{r}="","",SUM(C{r}:F{r}))'
d["B17"] = "Other / unrecognized / missing supplier"
d["C17"] = "=$C$5-SUM(C12:C16)"; d["D17"] = "=$D$5-SUM(D12:D16)"
d["E17"] = "=$F$5-SUM(E12:E16)"; d["F17"] = "=$E$5-SUM(F12:F16)"; d["G17"] = "=SUM(C17:F17)"
d["B18"] = "Total"
for col in "CDEFG": d[f"{col}18"] = f"=SUM({col}12:{col}17)"
for r in range(12, 19):
    for col in "BCDEFG":
        cellfmt(f"{col}{r}", "#,##0" if col != "B" else None, bold=(r == 18), align=None if col == "B" else "center")
for col in "BCDEFG": d[f"{col}18"].fill = fill(LIGHT)
d.conditional_formatting.add("D12:D17", CellIsRule(operator="greaterThan", formula=["0"], fill=amber))
d.conditional_formatting.add("E12:E17", CellIsRule(operator="greaterThan", formula=["0"], fill=orange))
d.conditional_formatting.add("F12:F17", CellIsRule(operator="greaterThan", formula=["0"], fill=fill("F8BBBB"), font=Font(name=FONT, bold=True, color="8E0000")))
d["B19"] = "Shows the first 5 suppliers of Reference_Data; any further supplier is included in the 'Other' row."
d["B19"].font = f(size=8, italic=True, color=GREY)

# ---- Section 2: top exception reasons
band(26, "TOP EXCEPTION REASONS")
colhead(27, ["Reason", "Records", "% of open exceptions", "Resulting status", "", ""])
RT = "Reference_Data!$T$6:$T$%d" % rN
for r in range(28, 36):
    n = f"ROWS(B$28:B{r})"
    d[f"C{r}"] = f"=INDEX(Reference_Data!$S$6:$S${rN},MATCH(LARGE({RT},{n}),{RT},0))"
    d[f"B{r}"] = f'=IF(C{r}=0,"",INDEX(Reference_Data!$P$6:$P${rN},MATCH(LARGE({RT},{n}),{RT},0)))'
    d[f"D{r}"] = f'=IF(C{r}=0,"",C{r}/$D$8)'
    d[f"E{r}"] = f'=IF(C{r}=0,"",INDEX(Reference_Data!$Q$6:$Q${rN},MATCH(LARGE({RT},{n}),{RT},0)))'
    for col in "BCDE":
        cellfmt(f"{col}{r}", {"C": "0;-0;;@", "D": "0%"}.get(col), align=None if col == "B" else "center")
d.conditional_formatting.add("C28:C35", DataBarRule(start_type="num", start_value=0, end_type="max", color="E57373"))
d["B36"] = "A record with several problems is counted once under each of its reasons."
d["B36"].font = f(size=8, italic=True, color=GREY)

# ---- Section 3: weekly trend
band(42, "WEEKLY RECEIVING TREND (last 6 weeks, Monday start)")
colhead(43, ["Week starting", "Approved", "Needs attention", "Total", "", ""])
for r in range(44, 50):
    d[f"B{r}"] = f"=Reference_Data!$W$7-7*(6-ROWS(B$44:B{r}))"
    d[f"C{r}"] = f'=COUNTIFS({cl("E")},">="&$B{r},{cl("E")},"<"&$B{r}+7)'
    d[f"D{r}"] = f'=COUNTIFS({ex("E")},">="&$B{r},{ex("E")},"<"&$B{r}+7)'
    d[f"E{r}"] = f"=C{r}+D{r}"
    for col in "BCDE":
        cellfmt(f"{col}{r}", {"B": "dd mmm yyyy"}.get(col, "#,##0"), align="left" if col == "B" else "center")
d.conditional_formatting.add("D44:D49", DataBarRule(start_type="num", start_value=0, end_type="max", color="FFB74D"))
d["B50"] = "Needs attention = Rejected + Needs Review + Duplicate. Records with a missing, invalid or future date cannot be placed on a timeline."
d["B50"].font = f(size=8, italic=True, color=GREY)

# ---- Section 4: daily trend
band(58, "DAILY RECEIVING TREND (last 14 days)")
colhead(59, ["Date", "Approved", "Needs attention", "Total", "", ""])
for r in range(60, 74):
    d[f"B{r}"] = f"=Reference_Data!$W$6-14+ROWS(B$60:B{r})"
    d[f"C{r}"] = f'=COUNTIFS({cl("E")},">="&$B{r},{cl("E")},"<"&$B{r}+1)'
    d[f"D{r}"] = f'=COUNTIFS({ex("E")},">="&$B{r},{ex("E")},"<"&$B{r}+1)'
    d[f"E{r}"] = f"=C{r}+D{r}"
    for col in "BCDE":
        cellfmt(f"{col}{r}", {"B": "ddd dd mmm"}.get(col, "#,##0"), align="left" if col == "B" else "center")
d.conditional_formatting.add("D60:D73", CellIsRule(operator="greaterThan", formula=["0"], fill=amber))

# ---- Charts
def style_chart(ch, ttl, w=17, h=7.8):
    ch.title = ttl; ch.title.overlay = False
    ch.roundedCorners = False; ch.width = w; ch.height = h
    if ch.legend is not None: ch.legend.overlay = False; ch.legend.position = "b"
    ch.x_axis.delete = False; ch.y_axis.delete = False


c1 = BarChart(); c1.type = "bar"; c1.grouping = "stacked"; c1.overlap = 100
c1.add_data(Reference(d, min_col=3, max_col=6, min_row=11, max_row=17), titles_from_data=True)
c1.set_categories(Reference(d, min_col=2, min_row=12, max_row=17))
for s, colr in zip(c1.series, ["2E7D32", "F9A825", "78909C", "C62828"]):
    s.graphicalProperties.solidFill = colr; s.graphicalProperties.line.solidFill = colr
style_chart(c1, "Vehicles received by supplier and status"); c1.x_axis.scaling.orientation = "maxMin"
d.add_chart(c1, "I10")

c2 = BarChart(); c2.type = "bar"
c2.add_data(Reference(d, min_col=3, min_row=27, max_row=35), titles_from_data=True)
c2.set_categories(Reference(d, min_col=2, min_row=28, max_row=35))
c2.series[0].graphicalProperties.solidFill = "C62828"; c2.legend = None
style_chart(c2, "Top exception reasons (records)"); c2.x_axis.scaling.orientation = "maxMin"
d.add_chart(c2, "I26")

c3 = BarChart(); c3.type = "col"; c3.grouping = "stacked"; c3.overlap = 100
c3.add_data(Reference(d, min_col=3, max_col=4, min_row=43, max_row=49), titles_from_data=True)
c3.set_categories(Reference(d, min_col=2, min_row=44, max_row=49))
for s, colr in zip(c3.series, ["2E7D32", "F9A825"]):
    s.graphicalProperties.solidFill = colr
style_chart(c3, "Weekly receiving trend"); c3.x_axis.number_format = "dd mmm"
d.add_chart(c3, "I42")

c4 = LineChart()
c4.add_data(Reference(d, min_col=3, max_col=4, min_row=59, max_row=73), titles_from_data=True)
c4.set_categories(Reference(d, min_col=2, min_row=60, max_row=73))
for s, colr in zip(c4.series, ["2E7D32", "C62828"]):
    s.graphicalProperties.line.solidFill = colr; s.graphicalProperties.line.width = 22000; s.smooth = False
style_chart(c4, "Daily receiving trend"); c4.x_axis.number_format = "dd mmm"
d.add_chart(c4, "I58")

d.page_setup.orientation = "landscape"; d.page_setup.fitToWidth = 1; d.page_setup.fitToHeight = int(os.environ.get("FIT_H", 0))
d.sheet_properties.pageSetUpPr.fitToPage = True

# ================================================================ Instructions
ins = ws_ins
ins.sheet_view.showGridLines = False
widths(ins, {"A": 2, "B": 24, "C": 62, "D": 46})
ins["B1"] = "Vehicle Receiving Automation Dashboard"; ins["B1"].font = f(size=20, bold=True, color=NAVY)
ins["B2"] = "Excel + Power Query workbook that cleans, validates and reports daily vehicle-receiving data."
ins["B2"].font = f(size=10, italic=True, color=GREY)
row = 4


def h(text):
    global row
    for col in "BCD": ins[f"{col}{row}"].fill = fill(NAVY)
    ins[f"B{row}"] = text; ins[f"B{row}"].font = f(bold=True, color="FFFFFF", size=11); row += 1


def line(a, b="", c="", bold_a=True, fillc=None):
    global row
    for col, v in zip("BCD", (a, b, c)):
        cell = ins[f"{col}{row}"]; cell.value = v if v != "" else None
        cell.font = f(bold=(bold_a and col == "B")); cell.alignment = Alignment(wrap_text=True, vertical="top")
        if fillc: cell.fill = fill(fillc)
    row += 1

h("1. WHAT THIS WORKBOOK DOES")
line("Purpose", "Operations staff receive vehicle records from suppliers every day. This workbook replaces manual clean-up: "
     "Power Query validates every record, splits them into Approved and Exceptions, and the Dashboard summarises the result.")
row += 1
h("2. SHEETS")
header = row
for col, t in zip("BCD", ("Sheet", "What it contains", "Filled by")):
    c = ins[f"{col}{row}"]; c.value = t; c.font = f(bold=True, color=NAVY); c.fill = fill("D6E4F0")
row += 1
line("Instructions", "This page.", "-")
line("Raw_Data", "The raw CSV exactly as received (all text).", "Query q_RawVehicleData")
line("Cleaned_Data", "Approved records only: standardised, typed, validated.", "Query q_ApprovedVehicles")
line("Exceptions", "Rejected, Needs Review and Duplicate records with an Exception_Reason.", "Query q_Exceptions")
line("Dashboard", "KPIs, supplier table, top exception reasons, weekly and daily trends, 4 charts. All formulas.", "Formulas (no action needed)")
line("Reference_Data", "Supplier master, purchase orders, status definitions, exception-reason catalogue.", "Queries q_Suppliers, q_PurchaseOrders")
row += 1
h("3. DAILY ROUTINE")
line("Step 1", "Replace data/vehicle_receiving_raw.csv with the new file (same file name, same columns).")
line("Step 2", "In Excel: Data > Refresh All.")
line("Step 3", "Open Dashboard, then work through the Exceptions sheet (Rejected first). Fix the source, refresh again.")
line("Step 4", "Check that RECONCILIATION on the Dashboard shows OK.")
row += 1
h("4. FIRST-TIME SETUP (about 15 minutes)")
line("Important", "The workbook ships with a SNAPSHOT of the results for the sample data so the Dashboard works on first open. "
     "The live automation is the Power Query code in the power-query folder; follow power-query/00_SETUP_INSTRUCTIONS.txt "
     "to connect it. After that, Refresh All replaces the snapshot with live results.", fillc="FFF4D6")
line("Optional", "office-scripts/ValidateNewRows.ts is an OPTIONAL pre-check for rows typed by hand. Nothing in this workbook depends on it.")
row += 1
h("5. STATUS DEFINITIONS")
for st, meaning, _ in status_defs: line(st, meaning)
row += 1
h("6. COLOUR LEGEND")
for label, col in [("Approved", "DCEFDC"), ("Needs Review", "FFF4D6"), ("Duplicate", "E8ECF1"), ("Rejected", "FDE7E7")]:
    line(label, {"Approved": "Green - ready to use.", "Needs Review": "Amber - a person must check or complete it.",
                 "Duplicate": "Grey - repeat of an earlier record.", "Rejected": "Red - critical data unusable."}[label], fillc=col)
line("Pink cell on Raw_Data", "Visual cue only: blank required field or VIN that is not 17 characters long. The real rules run in Power Query.", fillc="FDE2E2")
row += 1
h("7. VALIDATION RULES (summary - full list in README.md)")
for a, b, c_ in reasons: line(a, c_, "-> " + b, bold_a=False)
ins.sheet_view.zoomScale = 100

# print/finish
for w in (ws_raw, ws_cln, ws_exc, ws_ref):
    w.sheet_view.zoomScale = 100
wb.active = 0
out = os.environ.get("OUT_PATH") or os.path.join(ROOT, "Vehicle_Receiving_Automation.xlsx")
wb.save(out)
print("saved", out, "| approved", len(approved), "exceptions", len(exceptions))

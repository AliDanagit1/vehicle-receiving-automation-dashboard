"""
Reference model: a plain-Python re-implementation of the Power Query validation rules.

Purpose
  * generate the pre-loaded snapshot shown in Vehicle_Receiving_Automation.xlsx
  * produce the "actual result (reference model)" column in TEST_CASES.md
It is NOT needed to use the project. The live pipeline is the M code in /power-query.
"""
import csv
import re
from datetime import date, datetime

REJECT_REASONS = {"Missing VIN", "Invalid VIN format", "Invalid or negative cost"}
VIN_RE = re.compile(r"^[A-HJ-NPR-Z0-9]{17}$")   # 17 chars, A-Z/0-9 without I, O, Q


def clean_text(s):
    if s is None:
        return None
    s = s.replace("\u00a0", " ").replace("\t", " ")
    s = "".join(ch for ch in s if ch >= " ")          # Text.Clean
    s = " ".join(p for p in s.strip().split(" ") if p)  # trim + collapse spaces
    return s or None


def supplier_key(s):
    c = clean_text(s)
    if c is None:
        return None
    u = c.upper()
    for ch in ".,'\"`":
        u = u.replace(ch, "")
    for ch in "-_/":
        u = u.replace(ch, " ")
    u = u.replace("&", " AND ")
    return clean_text(u)


def normalize_po(s):
    c = clean_text(s)
    if c is None:
        return None
    u = c
    for ch in " -#_.":
        u = u.replace(ch, "")
    u = u.upper()
    if u.startswith("PO") and len(u) > 2 and u[2:].isdigit():
        return "PO-" + u[2:]
    return u


def parse_date(s):
    if s is None:
        return None
    for fmt in ("%Y-%m-%d", "%m/%d/%Y"):
        try:
            return datetime.strptime(s, fmt).date()
        except ValueError:
            pass
    return None


def parse_cost(s):
    if s is None:
        return None
    t = s.upper().replace("USD", "")
    for ch in "$, ":
        t = t.replace(ch, "")
    try:
        return float(t)
    except ValueError:
        return None


def read_csv(path):
    with open(path, newline="", encoding="utf-8") as f:
        return list(csv.DictReader(f))


def process(raw_rows, suppliers, pos, as_of):
    # alias lookup (canonical name + pipe-delimited aliases)
    alias = {}
    for s in suppliers:
        name = clean_text(s["Supplier_Name"])
        for a in [name] + (clean_text(s.get("Aliases")) or "").split("|"):
            k = supplier_key(a)
            if k and k not in alias:
                alias[k] = name
    po_tbl = {}
    for p in pos:
        k = normalize_po(p["PO_Number"])
        if k and k not in po_tbl:
            sup = clean_text(p["Supplier_Name"])
            po_tbl[k] = {"supplier": alias.get(supplier_key(sup)),
                         "status": (clean_text(p["PO_Status"]) or "").title()}

    recs = []
    for i, r in enumerate(raw_rows, start=1):
        vin = clean_text(r.get("VIN"))
        vin = vin.replace(" ", "").upper() if vin else None
        sup_raw = clean_text(r.get("Supplier Name"))
        d_raw = clean_text(r.get("Receiving Date"))
        cost_raw = clean_text(r.get("Unit Cost (USD)"))
        yr = clean_text(r.get("Model Year"))
        by = clean_text(r.get("Received By"))
        recs.append(dict(
            Source_Row=i, Record_ID=clean_text(r.get("Record ID")), VIN=vin,
            sup_raw=sup_raw, canon=alias.get(supplier_key(sup_raw)) if sup_raw else None,
            d_raw=d_raw, Receiving_Date=parse_date(d_raw),
            PO_Number=normalize_po(r.get("PO Number")),
            Make=clean_text(r.get("Make")), Model=clean_text(r.get("Vehicle Model")),
            Model_Year=int(float(yr)) if yr and yr.replace(".", "").isdigit() else None,
            cost_raw=cost_raw, Cost=parse_cost(cost_raw),
            Received_By=by.title() if by else None, Notes=clean_text(r.get("Notes"))))

    for x in recs:
        x["vin_valid"] = bool(x["VIN"] and VIN_RE.match(x["VIN"]))
        x["dup_key"] = (f'{x["VIN"]}|{x["Receiving_Date"]}'
                        if x["vin_valid"] and x["Receiving_Date"] else None)
    seen = {}
    for x in recs:
        if x["dup_key"]:
            seen[x["dup_key"]] = seen.get(x["dup_key"], 0) + 1
            x["occ"] = seen[x["dup_key"]]
        else:
            x["occ"] = 1
    first = {}
    for x in recs:
        if x["vin_valid"] and x["Receiving_Date"]:
            first[x["VIN"]] = min(first.get(x["VIN"], x["Receiving_Date"]), x["Receiving_Date"])

    out = []
    for x in recs:
        po = po_tbl.get(x["PO_Number"]) if x["PO_Number"] else None
        R = []
        if x["VIN"] is None: R.append("Missing VIN")
        if x["VIN"] is not None and not x["vin_valid"]: R.append("Invalid VIN format")
        if x["cost_raw"] is None: R.append("Missing cost")
        if x["cost_raw"] is not None and (x["Cost"] is None or x["Cost"] <= 0):
            R.append("Invalid or negative cost")
        if x["sup_raw"] is None: R.append("Missing supplier")
        if x["sup_raw"] is not None and x["canon"] is None: R.append("Unrecognized supplier")
        if x["d_raw"] is None: R.append("Missing receiving date")
        if x["d_raw"] is not None and x["Receiving_Date"] is None: R.append("Invalid receiving date")
        if x["Receiving_Date"] and x["Receiving_Date"] > as_of: R.append("Future receiving date")
        if x["PO_Number"] is None: R.append("Missing PO number")
        if x["PO_Number"] and not x["PO_Number"].startswith("PO-"): R.append("Invalid PO format")
        if x["PO_Number"] and x["PO_Number"].startswith("PO-") and po is None: R.append("PO not found")
        if po and po["status"] == "Cancelled": R.append("PO cancelled")
        if po and x["canon"] and po["supplier"] and po["supplier"] != x["canon"]:
            R.append("Supplier does not match PO")
        if x["Model"] is None: R.append("Missing vehicle model")
        if x["vin_valid"] and x["Receiving_Date"] and x["Receiving_Date"] > first[x["VIN"]]:
            R.append("VIN received on another date")
        if x["dup_key"] and x["occ"] > 1: R.append("Duplicate VIN and date")

        if set(R) & REJECT_REASONS: status = "Rejected"
        elif "Duplicate VIN and date" in R: status = "Duplicate"
        elif R: status = "Needs Review"
        else: status = "Approved"
        out.append(dict(
            Source_Row=x["Source_Row"], Record_ID=x["Record_ID"], VIN=x["VIN"],
            Supplier=x["canon"] or x["sup_raw"], Receiving_Date=x["Receiving_Date"],
            PO_Number=x["PO_Number"], Make=x["Make"], Model=x["Model"],
            Model_Year=x["Model_Year"], Cost=x["Cost"], Received_By=x["Received_By"],
            Notes=x["Notes"], Status=status, Exception_Reason="; ".join(R) or None))
    return out

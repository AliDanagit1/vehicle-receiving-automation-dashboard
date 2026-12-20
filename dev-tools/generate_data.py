"""Generates data/*.csv (deterministic: fixed random seed). Run from the project root."""
import csv, random, os

rng = random.Random(2026)
ALLOWED = "ABCDEFGHJKLMNPRSTUVWXYZ0123456789"          # no I, O, Q
TRANS = dict(zip("ABCDEFGHJKLMNPRSTUVWXYZ", [1,2,3,4,5,6,7,8,1,2,3,4,5,7,9,2,3,4,5,6,7,8,9]))
WEIGHTS = [8,7,6,5,4,3,2,10,0,9,8,7,6,5,4,3,2]
WMI = {"F-150": "1FT", "Explorer": "1FM", "Silverado 1500": "1GC", "Express 2500": "1GC",
       "Camry": "4T1", "RAV4": "2T3", "Tacoma": "3TM", "CR-V": "7FA", "Ram 1500": "1C6",
       "Transit 250": "1FT", "Altima": "1N4", "Tucson": "5NM", "Sportage": "KNA",
       "Outback": "4S4", "CX-5": "JM3", "Wrangler": "1C4"}
YEARCHAR = {2024: "R", 2025: "S"}


def check_digit(v):
    total = sum((int(c) if c.isdigit() else TRANS[c]) * w for c, w in zip(v, WEIGHTS))
    r = total % 11
    return "X" if r == 10 else str(r)


def new_vin(model, year):
    body = (WMI[model] + "".join(rng.choice(ALLOWED) for _ in range(5)) + "0" +
            YEARCHAR[year] + rng.choice("ABCDEFGHJKLMNPRSTUVWXYZ") +
            "".join(rng.choice("0123456789") for _ in range(6)))
    return body[:8] + check_digit(body) + body[9:]


VINS = {}
def V(key, model, year):
    if key not in VINS:
        VINS[key] = new_vin(model, year)
    return VINS[key]


AT, PC, SF, HC, RV = ("Atlas Motors LLC", "Pacific Coast Auto Supply", "Summit Fleet Partners",
                      "Harbor City Wholesale", "Redwood Vehicle Group")
rows = []
def add(vin, sup, date, po, make, model, year, cost, by, notes=""):
    rows.append([f"VR-2026-{len(rows)+1:04d}", vin, sup, date, po, make, model, year, cost, by, notes])

# --- clean / valid-after-cleaning records ---------------------------------------------------------
add(V("a1","F-150",2024), AT, "2026-11-16", "PO-10401", "Ford", "F-150", 2024, "38450.00", "J. Alvarez")
add(V("a2","F-150",2024), "Atlas Motors", "2026-11-16", "PO-10401", "Ford", "F-150", 2024, "38,975.00", "J. Alvarez")
add(V("a3","Explorer",2024), "ATLAS MOTORS, LLC", "2026-11-16", "PO-10401", "Ford", "Explorer", 2024, "41200", "J. Alvarez", "Minor paint chip on rear bumper")
add(V("p1","Camry",2025), "pacific coast auto supply", "2026-11-17", "PO-10402", "Toyota", "Camry", 2025, "29800.00", "M. Chen")
add(V("p2","RAV4",2025), "  Pacific Coast Auto Supply Inc  ", "2026-11-17", "PO-10402", "Toyota", "RAV4", 2025, " 33150 ", "M. Chen")
add(V("s1","Ram 1500",2024), SF, "2026-11-17", "PO-10403", "Ram", "Ram 1500", 2024, "40100.00", "T. Okafor")
add(V("s2","Transit 250",2024), "Summit  Fleet  Partners LLC", "2026-11-18", "PO-10403", "Ford", "Transit 250", 2024, "44600.00", "T. Okafor")
add(V("h1","Altima",2025), HC, "2026-11-18", "PO-10404", "Nissan", "Altima", 2025, "25900.00", "S. Haddad")
add(V("h2","Tucson",2025), "HARBOR CITY WHOLESALE INC", "2026-11-18", "PO-10404", "Hyundai", "Tucson", 2025, "28750.00", "S. Haddad")
add(V("r1","Outback",2025), RV, "2026-11-19", "PO-10405", "Subaru", "Outback", 2025, "34200.00", "L. Petrov")
add(V("r2","CX-5",2025), "Redwood Vehicle Group Ltd", "2026-11-19", "po-10405", "Mazda", "CX-5", 2025, "32300.00", "L. Petrov")           # lowercase PO
add(V("a4","Silverado 1500",2024), "Atlas Mtrs", "2026-11-20", "PO 10406", "Chevrolet", "Silverado 1500", 2024, "39900.00", "J. alvarez")  # alias + PO with space
add(V("p3","CR-V",2025), "Pacific Coast Auto", "11/20/2026", "PO-10407", "Honda", "CR-V", 2025, "$31,200.00", "M. Chen")                      # US date + $ cost
# --- duplicate on same day (exact repeat of row 1) -------------------------------------------------
add(V("a1","F-150",2024), AT, "2026-11-16", "PO-10401", "Ford", "F-150", 2024, "38450.00", "J. Alvarez", "Entered twice by shift handover")
add(V("a5","F-150",2024), AT, "2026-11-23", "PO-10401", "Ford", "F-150", 2024, "38700.00", "J. Alvarez")
add(V("s3","Express 2500",2024), "Summit Fleet", "2026-11-23", "PO-10408", "Chevrolet", "Express 2500", 2024, "43250.00", "T. Okafor")
add(V("h3","Sportage",2025), HC, "2026-11-23", "PO-10404", "Kia", "Sportage", 2025, "27100.00", "S. Haddad")
# --- same VIN received again on a different date (return / re-receipt) -----------------------------
add(V("p2","RAV4",2025), PC, "2026-11-25", "PO-10402", "Toyota", "RAV4", 2025, "33150.00", "M. Chen", "Returned from dealer, re-received")
add(V("r3","Wrangler",2025), "Redwood Vehicle", "2026-11-24", "PO-10405", "Jeep", "Wrangler", 2025, "41800.00", "L. Petrov")
# --- VIN problems ---------------------------------------------------------------------------------
add("", AT, "2026-11-24", "PO-10401", "Ford", "F-150", 2024, "38500.00", "J. Alvarez", "VIN plate unreadable")                       # missing VIN
add(V("p4","Tacoma",2025)[:16], PC, "2026-11-24", "PO-10402", "Toyota", "Tacoma", 2025, "36400.00", "M. Chen")                       # 16 chars
v = V("s4","Ram 1500",2024); add(v[:5]+"O"+v[6:], SF, "2026-11-25", "PO-10403", "Ram", "Ram 1500", 2024, "40300.00", "T. Okafor")      # letter O
v = V("h4","Altima",2025);  add(v[:9]+"I"+v[10:], HC, "2026-11-25", "PO-10404", "Nissan", "Altima", 2025, "26050.00", "S. Haddad")    # letter I
v = V("r4","Outback",2025); add(v[:4]+"Q"+v[5:], RV, "2026-11-27", "PO-10405", "Subaru", "Outback", 2025, "34650.00", "L. Petrov")    # letter Q
v = V("a6","Explorer",2024); add(v[:8]+"-"+v[9:], AT, "2026-11-27", "PO-10406", "Ford", "Explorer", 2024, "41500.00", "J. Alvarez")   # hyphen
add(V("p5","Camry",2025)+"7", PC, "2026-11-30", "PO-10407", "Toyota", "Camry", 2025, "30100.00", "M. Chen")                            # 18 chars
# --- cost problems --------------------------------------------------------------------------------
add(V("a7","Explorer",2024), AT, "2026-12-01", "PO-10401", "Ford", "Explorer", 2024, "-1850.00", "J. Alvarez")                         # negative
add(V("p6","Camry",2025), PC, "2026-12-01", "PO-10407", "Toyota", "Camry", 2025, "TBD", "M. Chen")                                    # non-numeric
add(V("s5","Transit 250",2024), SF, "2026-12-01", "PO-10408", "Ford", "Transit 250", 2024, "0", "T. Okafor")                          # zero
add(V("h5","Altima",2025), HC, "2026-12-02", "PO-10404", "Nissan", "Altima", 2025, "", "S. Haddad", "Invoice pending")                # missing cost
# --- supplier problems ----------------------------------------------------------------------------
add(V("r5","Outback",2025), "", "2026-12-02", "PO-10405", "Subaru", "Outback", 2025, "34300.00", "L. Petrov")                         # missing supplier
add(V("a8","F-150",2024), "Metro Auto Brokers", "2026-12-02", "PO-10401", "Ford", "F-150", 2024, "37900.00", "J. Alvarez", "Supplier not on approved list")
# --- date problems --------------------------------------------------------------------------------
add(V("a9","F-150",2024), AT, "", "PO-10401", "Ford", "F-150", 2024, "38250.00", "J. Alvarez")                                         # missing date
add(V("p7","RAV4",2025), PC, "2026-13-05", "PO-10402", "Toyota", "RAV4", 2025, "33400.00", "M. Chen")                                 # invalid date
add(V("s6","Ram 1500",2024), SF, "2029-12-03", "PO-10403", "Ram", "Ram 1500", 2024, "40450.00", "T. Okafor", "Year typed as 2029")  # future
add(V("r6","CX-5",2025), RV, "2030-01-09", "PO-10405", "Mazda", "CX-5", 2025, "32500.00", "L. Petrov")                                # future
# --- purchase-order problems ----------------------------------------------------------------------
add(V("h6","Tucson",2025), HC, "2026-12-03", "", "Hyundai", "Tucson", 2025, "28900.00", "S. Haddad")                                   # missing PO
add(V("a10","Silverado 1500",2024), AT, "2026-12-03", "TBD", "Chevrolet", "Silverado 1500", 2024, "39600.00", "J. Alvarez")          # bad format
add(V("a11","Silverado 1500",2024), AT, "2026-12-03", "10406", "Chevrolet", "Silverado 1500", 2024, "39750.00", "J. Alvarez")        # no PO- prefix
add(V("p8","Tacoma",2025), PC, "2026-12-04", "PO-99999", "Toyota", "Tacoma", 2025, "36800.00", "M. Chen")                            # not found
add(V("s7","Express 2500",2024), SF, "2026-12-04", "PO-10409", "Chevrolet", "Express 2500", 2024, "43400.00", "T. Okafor")            # cancelled PO
add(V("r7","Wrangler",2025), RV, "2026-12-04", "PO-10404", "Jeep", "Wrangler", 2025, "42000.00", "L. Petrov", "PO belongs to Harbor City")  # supplier/PO mismatch
# --- missing model; same-day duplicate that only matches after cleaning ----------------------------
add(V("a12","F-150",2024), AT, "2026-12-07", "PO-10406", "Ford", "", 2024, "38800.00", "J. Alvarez")
add(V("h7","Tucson",2025), HC, "2026-12-07", "PO-10404", "Hyundai", "Tucson", 2025, "28750.00", "S. Haddad")
add(" " + V("h7","Tucson",2025).lower() + " ", "Harbor City Wholesale Inc", "2026-12-07", "PO-10404", "Hyundai", "Tucson", 2025, "28750.00", "S. Haddad", "Re-keyed from paper form")
# --- more valid records ---------------------------------------------------------------------------
add(V("p9","Tacoma",2025), PC, "2026-12-08", "PO-10407", "Toyota", "Tacoma", 2025, "36900.00", "M. Chen")
add(V("r8","Outback",2025), RV, "2026-12-08", "PO-10405", "Subaru", "Outback", 2025, "34500.00", "L. Petrov")
add(V("s8","Ram 1500",2024), SF, "2026-12-09", "PO-10408", "Ram", "Ram 1500", 2024, "40450.00", "T. Okafor")
add(V("a13","F-150",2024), AT, "2026-12-09", "PO-10406", "Ford", "F-150", 2024, "38600.00", "J. Alvarez")
add(V("h8","Altima",2025), HC, "2026-12-10", "PO-10404", "Nissan", "Altima", 2025, "25850.00", "S. Haddad")
# --- several problems at once ---------------------------------------------------------------------
add(V("x1","Camry",2025), "", "2026-12-10", "TBD", "Toyota", "Camry", 2025, "-500", "M. Chen", "Multiple data-entry errors")
# --- entered three times --------------------------------------------------------------------------
for _ in range(3):
    add(V("r9","Wrangler",2025), RV, "2026-12-11", "PO-10405", "Jeep", "Wrangler", 2025, "41950.00", "L. Petrov")
# --- Atlas VIN a2 received again on a later date --------------------------------------------------
add(V("a2","F-150",2024), AT, "2026-12-14", "PO-10401", "Ford", "F-150", 2024, "38975.00", "J. Alvarez", "Re-received after transport damage repair")
# --- final valid records --------------------------------------------------------------------------
add(V("p10","Camry",2025), PC, "2026-12-15", "PO-10402", "Toyota", "Camry", 2025, "29950.00", "M. Chen")
add(V("s9","Transit 250",2024), SF, "2026-12-16", "PO-10403", "Ford", "Transit 250", 2024, "44800.00", "T. Okafor")
add(V("r10","CX-5",2025), RV, "2026-12-17", "PO-10405", "Mazda", "CX-5", 2025, "32900.00", "L. Petrov")
add(V("h9","Altima",2025), HC, "2026-12-18", "PO-10404", "Nissan", "Altima", 2025, "25700.00", "S. Haddad")
add(V("a14","Silverado 1500",2024), AT, "2026-12-18", "PO-10406", "Chevrolet", "Silverado 1500", 2024, "39200.00", "J. Alvarez")

RAW_HEADER = ["Record ID", "VIN", "Supplier Name", "Receiving Date", "PO Number", "Make",
              "Vehicle Model", "Model Year", "Unit Cost (USD)", "Received By", "Notes"]

SUPPLIERS = [
    ["S001", "Atlas Motors LLC", "Texas", "Atlas Motors|Atlas Mtrs|Atlas Motors Inc"],
    ["S002", "Pacific Coast Auto Supply", "California", "Pacific Coast Auto|Pacific Coast Auto Supply Inc|PCAS"],
    ["S003", "Summit Fleet Partners", "Colorado", "Summit Fleet|Summit Fleet Partners LLC"],
    ["S004", "Harbor City Wholesale", "Maryland", "Harbor City Wholesale Inc|Harbor City Whsle|HCW"],
    ["S005", "Redwood Vehicle Group", "Oregon", "Redwood Vehicle|Redwood Vehicle Group Ltd|Redwood Veh Grp"],
]
POS = [
    ["PO-10401", AT, "2026-11-02", 12, "Open"], ["PO-10402", PC, "2026-11-03", 10, "Open"],
    ["PO-10403", SF, "2026-11-03", 8, "Open"], ["PO-10404", HC, "2026-11-04", 14, "Open"],
    ["PO-10405", RV, "2026-11-04", 12, "Open"], ["PO-10406", AT, "2026-11-20", 8, "Open"],
    ["PO-10407", PC, "2026-11-18", 6, "Open"], ["PO-10408", SF, "2026-11-18", 6, "Open"],
    ["PO-10409", SF, "2026-11-10", 4, "Cancelled"], ["PO-10410", HC, "2026-12-01", 6, "Open"],
    ["PO-10411", RV, "2026-10-15", 5, "Closed"], ["PO-10412", AT, "2026-12-05", 10, "Open"],
]

def write(path, header, data):
    with open(path, "w", newline="", encoding="utf-8") as f:
        w = csv.writer(f, quoting=csv.QUOTE_MINIMAL)
        w.writerow(header); w.writerows(data)

if __name__ == "__main__":
    root = os.path.join(os.path.dirname(os.path.abspath(__file__)), "..", "data")
    write(os.path.join(root, "vehicle_receiving_raw.csv"), RAW_HEADER, rows)
    write(os.path.join(root, "suppliers.csv"), ["Supplier_ID", "Supplier_Name", "Region", "Aliases"], SUPPLIERS)
    write(os.path.join(root, "purchase_orders.csv"),
          ["PO_Number", "Supplier_Name", "PO_Date", "Units_Ordered", "PO_Status"], POS)
    print(len(rows), "raw rows written")

#!/usr/bin/env python3
"""Food bills for a close month: classify vendor lines Coffee/Food, write the
breakdown and posting workbooks, and print the Food Bills tab column.

Usage: python3 _pipeline/monthly/scripts/food_bills.py <input_dir>
  input_dir holds: igf.xlsx, baldor_dt.xlsx, baldor_st.xlsx, baldor_comm.xlsx,
  baldor_1899.xlsx, baldor_nmwa.xlsx, keany.csv (as downloaded from the Drive
  month folder). Halperns and Fells Point amounts come from CONFIG (statements).

The item map is the prior month's breakdown files (Playbook Phase 4). Items not
seen before take the class in NEW_ITEMS below and are marked [NEW] in yellow.
Edit CONFIG and NEW_ITEMS each close.
"""
import csv, json, os, re, sys
import openpyxl
from openpyxl.styles import Font, PatternFill

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))

CONFIG = {
    "month_name": "November", "mon": "Nov", "yy": "26", "tag": "11.26",
    "prior_dir": "October Sales JEs", "prior_tag": "10.26",
    "out_dir": "November Sales JEs",
    "igf_header": "IGF Customer/Item Statistics, November 2026 (posting 11/01/26..11/30/26, run 11/30 3:26 PM)",
    "halperns": 979.64,   # statement 12/1/26: inv 12576066 547.90 (11/1), 12623820 369.34 (11/18), 12629586 62.40 (11/20)
    "fells_point": 531.99,  # statement 11/30/26: inv 3296266 (11/12)
    "prior_col": "October (AE)", "this_col": "November (AF)",
}

# First-seen items: class decided at this close. key = IGF description (stripped) or Baldor ID.
NEW_ITEMS = {
    # IGF
    "PAN COATING, VEGALENE CANOLA SPRAY ALLERGEN FREE": "Food",
    "GINGER, CRYSTALLIZED SLICED 5 LB": "Food",
    "PASTE, TAHINI/SESAME ORGANIC 32-OZ": "Food",
    "FLAVOR COMPOUND, BIRTHDAY CAKE 1-KG": "Coffee",
    "FLAVOR COMPOUND, BUTTER PECAN 1-KG": "Coffee",
    "FLAVOR COMPOUND, PISTACHIO GREEN 1-KG": "Coffee",
    "FLAVOR COMPOUND, CAKE BATTER 1-KG": "Coffee",
    "BUTTER, UNSALTED SOLIDS 80% - USDA AA (IGF)": "Food",
    "CHEESE, GOAT FRESH (CHEVRE) PILLOW PACK - 5LB IGF": "Food",
    "TOMATO, DICED IN JUICE #10 CAN": "Food",
    "KETCHUP, HEINZ #10 CAN": "Food",
    "CAPERS, NON-PAREILLE LILYPUT 32 OZ": "Food",
    "OLIVE OIL, E.V. IGF 2/5 LT CANS": "Food",
    "SUGAR, DARK BROWN 50-LB BAG": "Food",
    "BAKING SODA, 5-LB CLABBER GIRL": "Food",
    "CREAM, CREME FRAICHE 3 LB": "Food",
    "SPICE, PAPRIKA SPAIN -REAL(SWEET-SMOKED) 920-GR": "Food",
    "SPICE, CINNAMON STICKS 3\" 40 OZ": "Coffee",
    "MILK, CONDENSED SWEETENED CALIFORNIA #10": "Coffee",  # Ryan 12/1
    "VINEGAR, APPLE CIDER REAL 5-LT": "Food",
    # Baldor (by item ID)
    "bev18e": "Coffee", "bev18sb": "Coffee", "bev18i": "Coffee", "bev19j": "Coffee", "bev61": "Coffee",
    "ch1": "Food", "pp102501": "Coffee", "spd2s": "Coffee", "spdr1": "Food",
    "flour8c": "Food", "zra9tr": "Food", "be996": "Food", "car10": "Food", "ce01": "Food",
    "dacheese8d": "Food", "hummus10b": "Food", "molas": "Food", "on93a": "Food",
    "pp104608": "Food", "s1": "Food", "spdgvc": "Food", "spspice3": "Coffee", "spspice5b": "Coffee",
    "juice19": "Coffee", "payogurt1l": "Food", "payogurt1n": "Food", "spmisowea": "Coffee",
    "sugarr1": "Food",
}

YELLOW = PatternFill("solid", fgColor="FFFF00")
BOLD = Font(bold=True)


def norm(s):
    return re.sub(r"\s+", " ", str(s).replace("[NEW]", "")).strip()


def load_prior_maps():
    c = CONFIG
    igf, baldor = {}, {}
    wb = openpyxl.load_workbook(os.path.join(ROOT, c["prior_dir"], f"IGF Breakdown {c['prior_tag']}.xlsx"))
    for r in wb.active.iter_rows(min_row=4, values_only=True):
        if r[0] in ("Coffee", "Food"):
            igf[norm(r[1])] = r[0]
    wb = openpyxl.load_workbook(os.path.join(ROOT, c["prior_dir"], f"Baldor Breakdown {c['prior_tag']}.xlsx"))
    for ws in wb:
        if ws.title == "Summary":
            continue
        for r in ws.iter_rows(min_row=2, values_only=True):
            if r[0] in ("Coffee", "Food"):
                baldor.setdefault(r[1], r[0])
    return igf, baldor


def parse_igf(path):
    ws = openpyxl.load_workbook(path).active
    sections, cur = {}, None
    for r in ws.iter_rows(values_only=True):
        a, b, amt = r[0], r[1], r[6]
        if a in ("SLIP47", "SLIP60", "SLIP62") and b and "Customer Total" not in str(b):
            cur = a
            sections[cur] = {"lines": [], "total": None}
        elif a in ("SLIP47", "SLIP60", "SLIP62") and b == "Customer Total":
            sections[a]["total"] = float(amt or 0)
        elif cur and a and b and isinstance(amt, (int, float)) and a not in ("Salesperson Code", "Item No."):
            sections[cur]["lines"].append((norm(b), float(amt)))
    return sections


def parse_baldor(path):
    ws = openpyxl.load_workbook(path).active
    return [(r[0], r[1], r[2], r[3], float(r[4])) for r in ws.iter_rows(min_row=2, values_only=True) if r[0]]


def main(indir):
    c = CONFIG
    igf_map, baldor_map = load_prior_maps()
    out = os.path.join(ROOT, c["out_dir"])
    os.makedirs(out, exist_ok=True)
    new_flags, totals = [], {}

    # ---- IGF
    secs = parse_igf(os.path.join(indir, "igf.xlsx"))
    names = {"SLIP47": "SLIP47 Studio", "SLIP60": "SLIP60 Commissary", "SLIP62": "SLIP62 Downtown"}
    loc = {"SLIP47": "GHC5 - Studio", "SLIP60": "Commissary", "SLIP62": "GHC3 - Downtown"}
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = f"IGF {c['mon']} 20{c['yy']}"
    ws.append([c["igf_header"]]); ws.append(["Coffee/Food classification by Claude; NEW = first seen (yellow)"])
    ws.append(["Category", "Item", "Amount"])
    for cell in ws[3]: cell.font = BOLD
    grand = 0.0
    for code in ("SLIP47", "SLIP60", "SLIP62"):
        sec = secs.get(code, {"lines": [], "total": 0})
        ws.append([names[code]]); ws.cell(ws.max_row, 1).font = BOLD
        cof = food = 0.0
        for desc, amt in sec["lines"]:
            if amt == 0:
                continue
            cls = igf_map.get(desc); new = False
            if cls is None:
                cls = NEW_ITEMS.get(desc); new = True
                if cls is None:
                    raise SystemExit(f"UNMAPPED IGF item: {desc!r} ({amt})")
                new_flags.append(("IGF", loc[code], desc, amt, cls))
            ws.append([cls, desc + ("  [NEW]" if new else ""), amt])
            if new:
                for cell in ws[ws.max_row]: cell.fill = YELLOW
            if cls == "Coffee": cof += amt
            else: food += amt
        tot = round(cof + food, 2)
        assert abs(tot - (sec["total"] or 0)) < 0.005, (code, tot, sec["total"])
        ws.append([None, f"{names[code]} total", tot]); ws.cell(ws.max_row, 2).font = BOLD
        ws.append([None, "   Coffee", round(cof, 2)]); ws.append([None, "   Food", round(food, 2)])
        totals[("IGF", loc[code], "Food")] = round(food, 2)
        totals[("IGF", loc[code], "Coffee")] = round(cof, 2)
        grand += tot
    ws.append([None, "Report total", round(grand, 2)]); ws.cell(ws.max_row, 2).font = BOLD
    ws.column_dimensions["A"].width = 12; ws.column_dimensions["B"].width = 62; ws.column_dimensions["C"].width = 12
    for row in ws.iter_rows(min_row=4):
        row[2].number_format = "#,##0.00"
    wb.save(os.path.join(out, f"IGF Breakdown {c['tag']}.xlsx"))

    # ---- Baldor
    files = [("GHC3 - Downtown", "GHC3_Downtown", "baldor_dt.xlsx"), ("GHC5 - Studio", "GHC5_Studio", "baldor_st.xlsx"),
             ("Commissary", "Commissary", "baldor_comm.xlsx"), ("GHC6 - 1899", "GHC6_1899", "baldor_1899.xlsx"),
             ("NMWA", "NMWA", "baldor_nmwa.xlsx")]
    wb = openpyxl.Workbook(); summ = wb.active; summ.title = "Summary"
    summ.append([f"Baldor {c['month_name']} 20{c['yy']}, Coffee/Food split"]); summ.append(["Location", "Coffee", "Food", "Total"])
    for cell in summ[2]: cell.font = BOLD
    gc = gf = 0.0
    for location, sheet, fn in files:
        ws = wb.create_sheet(sheet); ws.append(["Category", "ID", "Name", "Quantity", "Size", "Paid Total"])
        for cell in ws[1]: cell.font = BOLD
        cof = food = 0.0
        for iid, name, qty, size, amt in parse_baldor(os.path.join(indir, fn)):
            cls = baldor_map.get(iid); new = False
            if cls is None:
                cls = NEW_ITEMS.get(iid); new = True
                if cls is None:
                    raise SystemExit(f"UNMAPPED Baldor item: {iid} {name!r} ({amt}) at {location}")
                new_flags.append(("Baldor", location, f"{name} ({iid}, {size})", amt, cls))
            ws.append([cls, iid, name + (" [NEW]" if new else ""), qty, size, amt])
            if new:
                for cell in ws[ws.max_row]: cell.fill = YELLOW
            if cls == "Coffee": cof += amt
            else: food += amt
        ws.column_dimensions["C"].width = 48
        cof, food = round(cof, 2), round(food, 2)
        summ.append([location, cof, food, round(cof + food, 2)])
        totals[("Baldor", location, "Food")] = food; totals[("Baldor", location, "Coffee")] = cof
        gc += cof; gf += food
    summ.append(["TOTAL", round(gc, 2), round(gf, 2), round(gc + gf, 2)])
    for cell in summ[summ.max_row]: cell.font = BOLD
    summ.column_dimensions["A"].width = 20
    wb.save(os.path.join(out, f"Baldor Breakdown {c['tag']}.xlsx"))

    # ---- Keany (juice = coffee, everything else incl. fuel surcharge = food; October convention)
    kf = kc = 0.0; kt = None
    with open(os.path.join(indir, "keany.csv"), newline="") as f:
        for r in csv.reader(f):
            if r and r[0].startswith("GRAND TOTAL"):
                kt = float(r[7])
            elif r and r[0].startswith('="'):
                amt = float(r[7])
                if r[3].upper().startswith("JUICE"): kc += amt
                else: kf += amt
    assert abs(kf + kc - kt) < 0.005, (kf, kc, kt)
    totals[("Keany Produce", "Commissary", "Food")] = round(kf, 2)
    totals[("Keany Produce", "Commissary", "Coffee")] = round(kc, 2)
    totals[("Halperns", "Commissary", "Food")] = c["halperns"]
    totals[("Fells Point Wholesale Meats", "Commissary", "Food")] = c["fells_point"]

    # ---- Food Bills tab rows 5-24 (fixed layout)
    rows = [(5, "IGF", "GHC3 - Downtown", "Food"), (6, "IGF", "GHC3 - Downtown", "Coffee"),
            (7, "IGF", "Commissary", "Food"), (8, "IGF", "Commissary", "Coffee"),
            (9, "IGF", "GHC5 - Studio", "Food"), (10, "IGF", "GHC5 - Studio", "Coffee"),
            (11, "Baldor", "GHC3 - Downtown", "Food"), (12, "Baldor", "GHC3 - Downtown", "Coffee"),
            (13, "Baldor", "GHC5 - Studio", "Food"), (14, "Baldor", "GHC5 - Studio", "Coffee"),
            (15, "Baldor", "Commissary", "Food"), (16, "Baldor", "Commissary", "Coffee"),
            (17, "Keany Produce", "Commissary", "Food"), (18, "Keany Produce", "Commissary", "Coffee"),
            (19, "Halperns", "Commissary", "Food"), (20, "Fells Point Wholesale Meats", "Commissary", "Food"),
            (21, "Baldor", "GHC6 - 1899", "Food"), (22, "Baldor", "GHC6 - 1899", "Coffee"),
            (23, "Baldor", "NMWA", "Food"), (24, "Baldor", "NMWA", "Coffee")]
    prior = {}
    pw = openpyxl.load_workbook(os.path.join(ROOT, c["prior_dir"], "October Food Bills Posting.xlsx")).active
    for r in pw.iter_rows(min_row=3, values_only=True):
        if isinstance(r[0], int): prior[r[0]] = r[5]
    wb = openpyxl.Workbook(); ws = wb.active; ws.title = f"{c['month_name']} Food Bills AF"
    ws.append([f"Slipstream {c['month_name']} 20{c['yy']} Food Bills posting (column AF of Month Close Sheet, Food Bills tab)"])
    ws.append(["Row", "Vendor", "Location", "Category", c["prior_col"], c["this_col"], "Change"])
    for cell in ws[2]: cell.font = BOLD
    col, tp, tn = [], 0.0, 0.0
    for n, v, l, k in rows:
        amt = totals.get((v, l, k), 0.0)
        cat = ("Commissary " if l == "Commissary" else "") + f"{k} Purchases"
        p = prior.get(n, 0) or 0
        ws.append([n, v, l, cat, p, amt, round(amt - p, 2)])
        col.append({"row": n, "vendor": v, "location": l, "category": cat, "amount": amt}); tp += p; tn += amt
    ws.append([None, None, None, "TOTAL", round(tp, 2), round(tn, 2), None])
    for cell in ws[ws.max_row]: cell.font = BOLD
    for w, L in zip((6, 28, 18, 28, 16, 16, 12), "ABCDEFG"): ws.column_dimensions[L].width = w
    wb.save(os.path.join(out, f"{c['month_name']} Food Bills Posting.xlsx"))
    json.dump({"rows": col, "new_items": new_flags, "total": round(tn, 2)},
              open(os.path.join(out, "food_bills_nov26.json"), "w"), indent=1)
    for r in col: print(r["row"], r["vendor"], r["location"], r["category"], r["amount"])
    print("TOTAL", round(tn, 2), "| prior", round(tp, 2))
    print("NEW ITEMS:")
    for n in new_flags: print("  ", n)


if __name__ == "__main__":
    main(sys.argv[1])

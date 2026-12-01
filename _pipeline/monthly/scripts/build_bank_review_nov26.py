#!/usr/bin/env python3
"""November 2026 bank feed review sheet for Ryan (Playbook Phase 10 step 4).
Reads the saved feed pulls for the Chase card and Mo's Amex; other rows are listed here.
Usage: python3 build_bank_review_nov26.py <dir with feed_34.json, feed_223.json>"""
import json, os, sys
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
d = sys.argv[1]
GREEN = Font(color="008000"); BLUE = Font(color="0000FF"); BOLD = Font(bold=True)
HDR = PatternFill("solid", fgColor="D9D9D9")
LOC = {"2": "Downtown", "3": "Studio", "4": "1899", "6": "Commissary", "7": "SRP", "8": "Central Admin", "1000000001": "NMWA", "": ""}
POSTED_34 = set("8859 8860 8861 8862 8863 8858 8898 9135 8864 8927 9090 9113 9020 9075 8943 8944 9085 9086 8899 8935 8936 8941 8942 8960 8961 9051 8854 8855 8993 8885".split())
POSTED_223 = set("8991 8880 8881 8919 8984 9121 9122".split())
NOTE_34 = {
 "8856": ("General Supplies / Downtown", "51 cent Home Depot credit. OK to post as shown?"),
 "8963": ("Catering and Event COGS / NMWA?", "Costco. QuickBooks guesses NMWA event. Which event or location?"),
 "8964": ("Catering and Event COGS / NMWA?", "Costco, same question"), "8965": ("Catering and Event COGS / NMWA?", "Costco, same question"),
 "8973": ("Catering and Event COGS / NMWA?", "Wegmans, same question"), "8974": ("Food Purchases / ?", "Aldi. Which location?"),
 "8975": ("Catering and Event COGS / ?", "Total Wine. Which event?"), "9007": ("Catering and Event COGS / NMWA?", "Costco, same question"),
 "9015": ("Travel / Central Admin?", "Amtrak $261. Business trip? Which location or Central?"),
 "9082": ("Travel / Central Admin?", "Amtrak upgrade, goes with the $261 ticket"),
 "9049": ("Commissary Food Purchases / Commissary", "Safeway. October Chase grocery runs went to Commissary food. Same here?"),
 "9073": ("Commissary Food Purchases / Commissary", "Safeway, same question"), "9074": ("Commissary Food Purchases / Commissary", "Safeway, same question"),
 "9087": ("Catering and Event COGS / NMWA?", "Costco, same question"), "9088": ("Catering and Event COGS / NMWA?", "Wegmans, same question"),
 "9133": ("Catering and Event COGS / NMWA?", "Costco $447 on 11/27. Which event?"), "9134": ("Catering and Event COGS / ?", "Total Wine $543 on 11/27. Which event?"),
}
OTHER = [
 ("GHC3 FNB Checking (3911)", "9022", "2026-11-16", -12500.00, "Check 1096", "", "What was check 1096 for $12,500?"),
 ("GHC3 FNB Checking (3911)", "9024", "2026-11-16", -1000.00, "Internet transfer to checking x2590", "", "Which account is x2590? It is not a QuickBooks bank account."),
 ("GHC3 FNB Checking (3911)", "9068", "2026-11-19", 3000.00, "Downtown Business Improvement ACH", "GHC3 Cash on hand / Downtown?", "Not in Downtown's Square tenders for November. Invoice payment, grant, or something else?"),
 ("GHC3 FNB Checking (3911)", "9093", "2026-11-23", -54.49, "lyonbakery.com", "Food Purchases / Downtown?", "Lyon paid from GHC3 checking. Downtown, or another cafe?"),
 ("GHC3 FNB Checking (3911)", "9094", "2026-11-23", -68.19, "lyonbakery.com", "Food Purchases / Downtown?", "Second Lyon order same day. Which cafe?"),
 ("GHC5 Amex x1001", "9083", "2026-11-20", -47.12, "TST* Union Square, New York NY", "", "Restaurant in New York. Business or personal?"),
 ("GHC5 Amex x1001", "9149", "2026-11-27", -125.00, "IAD Dulles daily parking", "", "Airport parking. Business or personal?"),
]
wb = openpyxl.Workbook(); ws = wb.active; ws.title = "Pending rows"
ws.append(["November 2026 bank feed: rows left for Ryan (64). Write your answer in the blue Comment column and send the file back."]); ws["A1"].font = BOLD
ws.append([]); ws.append(["Account", "Feed row", "Date", "Amount", "Description", "Proposed category / location", "Claude's question", "Comment (Ryan)"])
for c in ws[3]: c.font = BOLD; c.fill = HDR
def add(acct, fid, date, amt, desc, prop, q):
    ws.append([acct, fid, date, amt, desc, prop, q, None])
    r = ws.max_row
    for col in (1, 2, 3, 4, 5): ws.cell(r, col).font = GREEN
    ws.cell(r, 8).font = BLUE; ws.cell(r, 4).number_format = '#,##0.00;[Red]-#,##0.00'
for o in OTHER: add(*o)
for r in json.load(open(os.path.join(d, "feed_34.json"))):
    if r["id"] in POSTED_34: continue
    p, q = NOTE_34.get(r["id"], ("", "Category and location?"))
    add("GHC3 Chase (9876)", r["id"], r["txn_date"], float(r["amount"]), r.get("original_description", ""), p, q)
n_mo = 0
for r in json.load(open(os.path.join(d, "feed_223.json"))):
    if r["id"] in POSTED_223: continue
    s = r.get("suggestion", {}); cat = (s.get("category") or {}).get("name", "").split(":")[-1]
    desc = r.get("original_description", ""); up = desc.upper()
    if "CASH REBATE" in up: p, q = "General Supplies credit / ?", "Amex rebate. Which location?"
    elif "MYLK" in up: p, q = "Food Purchases / ?", "Mylk Labs oatmeal $220.80. Which cafe (NMWA counted 33 cups)?"
    elif "JOE TEA" in up: p, q = "Coffee Purchases / ?", "Tea order. Downtown (tea is kept there) or split?"
    elif "TRADER JOE" in up: p, q = "Commissary Food Purchases / Commissary?", "Commissary, or a cafe?"
    elif "CEREMONY" in up: p, q = "", "Small Ceremony Coffee cafe charge. Meal, market research, or personal?"
    elif any(k in up for k in ("POW POW", "ANDY'S", "BANGKOK")): p, q = "Employee Meals / ?", "Restaurant. Team meal, R&D, or personal?"
    else: p, q = (cat or "General Supplies") + " / split evenly across cafes?", "Mo's card. Split evenly like October, or one location?"
    add("Amex CC x2005 (Mo)", r["id"], r["txn_date"], float(r["amount"]), desc, p, q); n_mo += 1
for w, L in zip((26, 9, 12, 12, 44, 42, 62, 40), "ABCDEFGH"): ws.column_dimensions[L].width = w
ws.freeze_panes = "A4"
for row in ws.iter_rows(min_row=4):
    row[6].alignment = Alignment(wrap_text=True, vertical="top"); row[7].alignment = Alignment(wrap_text=True, vertical="top")
assert ws.max_row - 3 == 64, ws.max_row - 3

q = wb.create_sheet("Other questions")
q.append(["Other items from the November close to confirm. Answer in the blue column."]); q["A1"].font = BOLD
q.append([]); q.append(["Area", "Item", "What I did or assumed", "Comment (Ryan)"])
for c in q[3]: c.font = BOLD; c.fill = HDR
QS = [
 ("NMWA", "Museum paid $9,846.10 on 11/18 (800 + 800 + 8,246.10)", "Posted to GHC3 Cash on hand at NMWA (the clearing account). But NMWA's November Square report shows no check/ACH tender, so nothing in the November Sales JE clears it. Which invoices were these, and are they marked paid in Square?"),
 ("NMWA", "No $5,041 fee payment in November", "I will still recognize one month of fee (NMWA-MgmtFee-Nov26). Confirm the museum has been invoiced."),
 ("1899", "No $5,100 management fee payment through Downtown Square in November", "MgmtFee-Nov26 still recognizes $5,000. Confirm 1899 was invoiced."),
 ("Transfers", "Commissary invoices stop at 11/23 (1899 and NMWA stop at 11/19)", "Filled Transfers with what is in Square: food 9,723.29, coffee 529.38 (October was 10,184.55 and 1,323.36). Is anything missing for 11/23 (1899, NMWA) or 11/26? The 11/30 delivery is billed 12/1 per your rule."),
 ("Payroll", "12/4 check (11/15 to 11/28) is needed for the November accrual", "ADP preview is in: FOH gross 20,585.10, tips 4,938.13, ER taxes 1,749.77; Mgmt 5,153.85. I still need the 11/15 to 11/28 payroll workbook for the per-cafe split. Payroll Detail row for 12/4 is left blank until then."),
 ("Payroll", "1899 share of each payroll", "11/6: 4,223.84. 11/20: 4,098.51. Both transfers are in the bank feed and recorded. Total for your Penn 1899 clearing JE: 8,322.35."),
 ("SRP", "Green coffee implied cost 11,709.85 (July and August were about 3,000 to 5,000)", "Osito payment of 7,052.17 posted to Green Coffee Inventory and matches the sheet's purchases. Waiting on the Small Planes price to move that cost out of roasting COGS. Is the rest of the jump real usage?"),
 ("Food bills", "Fells Point shows $7.95 still open on each of the two October invoices", "October bills were booked from the usage report (1,382.46) but the invoices totaled 1,398.36. Likely a delivery fee. November bill uses the statement amount (531.99). Pay and book the 15.90?"),
 ("Food bills", "IGF Downtown ordered nothing in November", "No bill created. Correct?"),
 ("Food bills", "New IGF flavor compounds (birthday cake, pistachio, cake batter), $125.30, Commissary", "Classed as Coffee (beverage syrups). Change to Food if they are for baking."),
 ("Food bills", "IGF sweetened condensed milk $24.75, Commissary", "Classed as Food."),
 ("Food bills", "Baldor cocoa powder (Downtown $39.54) and pear puree (Downtown $14.31)", "Cocoa classed Food, pear puree classed Coffee."),
 ("Food bills", "Baldor drinkable yogurt (NMWA, $64.98)", "Classed as Coffee (retail beverage)."),
 ("Food bills", "October Baldor and IGF bills still show unpaid in QuickBooks", "Expected under the clearing-account setup, but A/P and the two clearing accounts never net unless something clears them. Want me to post a monthly entry that applies the clearing balance to the bills?"),
 ("Bank feed", "DC Health Link $1,134.86", "Posted to Health Insurance Expense at Downtown, same as the corrected October entry."),
 ("Bank feed", "Sales tax payments 11/24", "Posted each to Sales Tax Payable at the location whose bank account paid: Downtown 3,956.23, Studio 5,554.23, 1899 1,946.32, NMWA 377.45."),
 ("Bank feed", "Arnold Ventures wires 594.00 and 638.00", "Posted to Cash on hand at Downtown. They equal the 1,232.00 check tender on Downtown's November Square report."),
 ("Inventory", "1899 count still shows Submitted in the app", "Not valued yet. Other four locations are accepted."),
]
for a in QS:
    q.append(list(a) + [None]); q.cell(q.max_row, 4).font = BLUE
    for col in (2, 3, 4): q.cell(q.max_row, col).alignment = Alignment(wrap_text=True, vertical="top")
for w, L in zip((12, 48, 90, 40), "ABCD"): q.column_dimensions[L].width = w
out = os.path.join(ROOT, "November Sales JEs", "November Bank Feed Review for Ryan.xlsx")
wb.save(out); print(out, "pending rows:", ws.max_row - 3, "Mo rows:", n_mo, "questions:", len(QS))

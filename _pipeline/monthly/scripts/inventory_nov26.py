#!/usr/bin/env python3
"""November 2026 month-end inventory valuation (counts from the Slipstream inventory app, Supabase, all accepted 12/1).
Writes `November Sales JEs/November Inventory Counts v3.xlsx` and `inventory_nov26.json`.
Quantities are in the app's count unit, after Ryan's note fixes (12/1). Prices = last price paid, same basis as
October v12 (SRP and Commissary transfer prices, vendor bills, cost sheets). Opening = Inv-Baseline-Oct26 (QBO JE 10357).
Retail merchandise (mugs, hats, tumbler) is not in 12110/12150 and is left out, as in October.
Run: python3 _pipeline/monthly/scripts/inventory_nov26.py
"""
import json, os
import openpyxl
from openpyxl.styles import Font, PatternFill

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), "..", "..", ".."))
OUT = os.path.join(ROOT, "November Sales JEs")

# code: (name, count unit, bucket, cost per count unit, price source)
P = {
 "I0001": ("Cruise Control, bulk", "4 lb bag", "Coffee", 40.00, "SRP invoice $10/lb"),
 "I0002": ("Single origin, bulk", "4 lb bag", "Coffee", 44.00, "SRP invoice $11/lb"),
 "I0003": ("Decaf, bulk", "5 lb bag", "Coffee", 55.00, "SRP single-origin rate $11/lb"),
 "I0004": ("Cruise Control, retail (280 g)", "bag", "Coffee", 8.50, "SRP invoice"),
 "I0005": ("Seasonal / single origin, retail (280 g)", "bag", "Coffee", 9.00, "SRP invoice"),
 "I0006": ("Iced coffee", "keg", "Coffee", 85.00, "SRP invoice"),
 "I0007": ("Concentrate", "keg", "Coffee", 275.00, "SRP invoice"),
 "I0008": ("Matcha", "16 oz pack", "Coffee", 48.35, "Beverage Cost 2026 ($3.0219/oz)"),
 "I0009": ("Drinking chocolate", "3 kg bag", "Coffee", 98.99, "Baldor Nov ($197.98 / 2)"),
 "I0010": ("Coconut water", "500 ml bottle", "Coffee", 3.2492, "Beverage Cost 2026"),
 "I0011": ("Tonic water", "bottle", "Coffee", 1.94, "IGF Q tonic ($139.50 / 72)"),
 "I0012": ("Concentrate, bag", "1 gal bag", "Coffee", 78.57, "SRP keg $275 / 3.5 gal"),
 "I0013": ("Song Red", "16 oz bag", "Coffee", 110.10, "Beverage Cost 2026 ($0.2425/g)"),
 "I0014": ("Snow Jasmine", "16 oz bag", "Coffee", 160.13, "Beverage Cost 2026 ($0.3527/g)"),
 "I0015": ("Meadow", "8 oz bag", "Coffee", 33.03, "Beverage Cost 2026 ($0.1455/g)"),
 "I0016": ("Carrot Ginger", "16 oz bag", "Coffee", 34.05, "Beverage Cost 2026 ($0.075/g)"),
 "I0017": ("Whole milk", "gal", "Coffee", 5.18, "Food Cost 2026 (Baldor)"),
 "I0018": ("Oat milk", "carton", "Coffee", 2.30, "IGF ($23 / 10)"),
 "I0019": ("Skim milk", "1/2 gal", "Coffee", 2.59, "Half of Baldor whole gal"),
 "I0020": ("Half & half", "qt", "Coffee", 2.43, "Food Cost 2026 (Baldor)"),
 "I0021": ("Chai", "qt", "Coffee", 5.25, "Commissary invoice"),
 "I0022": ("Pumpkin spice syrup", "qt", "Coffee", 3.86, "Commissary invoice"),
 "I0024": ("Natalie's orange juice", "bottle", "Coffee", 2.75, "Estimate"),
 "I0025": ("Natalie's strawberry lemonade", "bottle", "Coffee", 2.75, "Estimate"),
 "I0026": ("Red Jacket Fuji apple juice", "bottle", "Coffee", 2.25, "Estimate"),
 "I0027": ("Red Jacket strawberry apple juice", "bottle", "Coffee", 2.25, "Estimate"),
 "I0028": ("Open Water", "bottle", "Coffee", 1.25, "Estimate"),
 "I0029": ("Saratoga", "bottle", "Coffee", 1.30, "Estimate"),
 "I0031": ("Spindrift", "can", "Coffee", 1.23, "IGF ($29.50 / 24)"),
 "I0032": ("Mexican Coke", "bottle", "Coffee", 1.83, "IGF ($44 / 24)"),
 "I0033": ("Coke", "slim can", "Coffee", 0.75, "Estimate"),
 "I0034": ("Diet Coke", "slim can", "Coffee", 0.75, "Estimate"),
 "I0035": ("Sprite / lemon-lime", "slim can", "Coffee", 0.75, "Estimate"),
 "I0037": ("Mylk Labs oatmeal", "cup", "Food", 2.30, "Mylk Labs order ($165.60 / 72)"),
 "I0038": ("Red Jacket apple cider", "bottle", "Coffee", 2.25, "Estimate"),
 "I0039": ("Sparkling water (Spindrift, mixed)", "can", "Coffee", 1.23, "IGF Spindrift rate"),
 "I0040": ("Galvanina organic soda", "bottle", "Coffee", 2.16, "IGF ($25.95 / 12)"),
 "I0041": ("Natalie's orange beet juice", "bottle", "Coffee", 2.75, "Estimate"),
 "I0042": ("Sparkling water, lemon", "can", "Coffee", 1.23, "IGF Spindrift rate"),
 "I0044": ("Club soda", "150 ml bottle", "Coffee", 0.60, "Estimate"),
 "I0045": ("Dark chocolate bar, nuts & sea salt", "bar", "Food", 3.00, "Estimate"),
 "I0046": ("Egg patties", "each", "Food", 1.25, "Commissary invoice"),
 "I0047": ("English muffins", "each", "Food", 0.58, "Commissary invoice"),
 "I0048": ("Sweet potato biscuits", "each", "Food", 0.88, "Commissary invoice"),
 "I0049": ("Pumpkin bread", "loaf", "Food", 15.87, "Commissary invoice"),
 "I0050": ("Banana bread", "loaf", "Food", 14.20, "Commissary invoice"),
 "I0051": ("Sweet potato tortilla", "tortilla", "Food", 13.28, "Commissary invoice"),
 "I0052": ("Chocolate chip cookies", "each", "Food", 1.14, "Commissary invoice ($27.25 / 24)"),
 "I0053": ("Orange poppy seed muffin batter", "qt", "Food", 6.23, "Estimate: apple cider batter rate"),
 "I0054": ("Apple cider muffin batter", "qt", "Food", 6.23, "Commissary invoice"),
 "I0055": ("GF blueberry muffin batter", "qt", "Food", 8.93, "Commissary invoice"),
 "I0056": ("Cajun chicken breasts", "each", "Food", 3.10, "Food Cost 2026"),
 "I0057": ("Chicken salad", "bag", "Food", 14.96, "Commissary invoice"),
 "I0058": ("Goat cheese mousse", "qt", "Food", 26.78, "Commissary invoice"),
 "I0059": ("Bacon jam", "qt", "Food", 9.79, "Commissary invoice"),
 "I0060": ("Habanero jam", "qt", "Food", 9.37, "Commissary invoice"),
 "I0061": ("Apple butter", "qt", "Food", 7.32, "Commissary invoice"),
 "I0062": ("Maple butter", "qt", "Food", 15.68, "Commissary invoice"),
 "I0063": ("Dill caper spread", "qt", "Food", 6.93, "Commissary invoice"),
 "I0064": ("Chickpea salad", "qt", "Food", 5.73, "Commissary invoice"),
 "I0065": ("Slipstream sauce", "qt", "Food", 7.25, "Commissary invoice"),
 "I0066": ("Granola", "qt", "Food", 10.26, "Commissary invoice"),
 "I0067": ("Sliced ham", "lb", "Food", 11.74, "Commissary invoice"),
 "I0068": ("Smoked salmon", "lb", "Food", 14.09, "Food Cost 2026 (Halperns)"),
 "I0069": ("Sliced turkey", "lb", "Food", 8.36, "Commissary invoice"),
 "I0070": ("Cooked bacon", "lb", "Food", 7.80, "Food Cost 2026"),
 "I0071": ("Pain levain", "loaf", "Food", 7.94, "Food Cost 2026 (Lyon)"),
 "I0072": ("Sourdough pullman", "loaf", "Food", 7.94, "Estimate: Lyon loaf rate"),
 "I0073": ("Brioche buns", "each", "Food", 0.79, "Food Cost 2026 (Lyon)"),
 "I0074": ("Banh mi subs", "each", "Food", 1.00, "Estimate"),
 "I0075": ("Avocados", "each", "Food", 1.48, "Food Cost 2026 (Baldor)"),
 "I0076": ("Greek yogurt", "11 lb tub", "Food", 38.50, "Food Cost 2026 ($3.50/lb)"),
 "I0077": ("Eggs", "each", "Food", 0.39, "Food Cost 2026 (Baldor)"),
 "I0078": ("Sushi rice, uncooked", "lb", "Food", 1.82, "IGF ($79.95 / 44 lb)"),
 "I0079": ("Sliced cheddar", "1.5 lb pack", "Food", 6.75, "Estimate ($4.50/lb)"),
 # Commissary
 "I0080": ("Egg patties", "each", "Food", 1.25, "Transfer price"),
 "I0081": ("English muffins", "each", "Food", 0.58, "Transfer price"),
 "I0082": ("Sweet potato biscuits", "each", "Food", 0.88, "Transfer price"),
 "I0083": ("Pumpkin bread", "loaf", "Food", 15.87, "Transfer price"),
 "I0084": ("Banana bread", "loaf", "Food", 14.20, "Transfer price"),
 "I0085": ("Sweet potato tortilla", "tortilla", "Food", 13.28, "Transfer price"),
 "I0086": ("Chocolate chip cookies", "each", "Food", 1.14, "Transfer price"),
 "I0087": ("Orange poppy seed muffin batter", "qt", "Food", 6.23, "Estimate: apple cider batter rate"),
 "I0088": ("Apple cider muffin batter", "qt", "Food", 6.23, "Transfer price"),
 "I0089": ("GF blueberry muffin batter", "qt", "Food", 8.93, "Transfer price"),
 "I0090": ("Cajun chicken breasts", "each", "Food", 3.10, "Food Cost 2026"),
 "I0091": ("Chicken salad", "bag", "Food", 14.96, "Transfer price"),
 "I0093": ("Bacon jam", "qt", "Food", 9.79, "Transfer price"),
 "I0094": ("Habanero jam", "qt", "Food", 9.37, "Transfer price"),
 "I0095": ("Apple butter", "qt", "Food", 7.32, "Transfer price"),
 "I0100": ("Granola", "qt", "Food", 10.26, "Transfer price"),
 "I0101": ("Chai", "qt", "Coffee", 5.25, "Transfer price"),
 "I0104": ("Sherry vinaigrette", "qt", "Food", 6.37, "Transfer price"),
 "I0105": ("Pickled shallots", "qt", "Food", 5.75, "Transfer price"),
 "I0106": ("Pickled cucumber", "qt", "Food", 7.64, "Food Cost 2026 batch cost"),
 "I0110": ("Ham, sliced", "lb", "Food", 12.98, "Fells Point $/lb"),
 "I0112": ("Turkey breast, whole (about 8 lb)", "piece", "Food", 70.24, "Fells Point $8.78/lb x 8"),
 "I0113": ("Turkey, sliced", "lb", "Food", 8.78, "Fells Point $/lb"),
 "I0114": ("Chicken breast (raw)", "lb", "Food", 4.49, "Fells Point $/lb"),
 "I0115": ("Bacon, sliced (raw)", "lb", "Food", 6.24, "Food Cost 2026"),
 "I0117": ("Eggs", "each", "Food", 0.39, "Food Cost 2026"),
 "I0118": ("Butter, unsalted", "lb", "Food", 4.53, "Food Cost 2026"),
 "I0120": ("Heavy cream", "qt", "Food", 5.22, "Food Cost 2026"),
 "I0121": ("Buttermilk", "qt", "Food", 3.31, "Food Cost 2026"),
 "I0122": ("Cream cheese", "lb", "Food", 3.83, "Food Cost 2026"),
 "I0124": ("Sour cream / crema", "lb", "Food", 2.24, "Food Cost 2026"),
 "I0126": ("AP flour", "lb", "Food", 0.46, "Food Cost 2026"),
 "I0127": ("Gluten free flour", "lb", "Food", 2.76, "Food Cost 2026"),
 "I0128": ("Granulated sugar", "lb", "Food", 1.00, "Food Cost 2026"),
 "I0129": ("Light brown sugar", "lb", "Food", 1.36, "Food Cost 2026"),
 "I0130": ("Powdered sugar", "lb", "Food", 1.95, "Food Cost 2026"),
 "I0131": ("Dark chocolate", "lb", "Food", 13.29, "Food Cost 2026"),
 "I0132": ("Milk chocolate", "lb", "Food", 16.07, "Food Cost 2026"),
 "I0133": ("Oats", "lb", "Food", 1.21, "Food Cost 2026"),
 "I0134": ("Pecans", "lb", "Food", 8.00, "Food Cost 2026"),
 "I0135": ("Almonds", "lb", "Food", 6.40, "Food Cost 2026"),
 "I0136": ("Coconut, shredded", "lb", "Food", 4.93, "IGF ($24.65 / 5 lb)"),
 "I0137": ("Cranberries, dried", "lb", "Food", 5.10, "Food Cost 2026"),
 "I0138": ("Chia seeds", "lb", "Food", 5.00, "Estimate"),
 "I0139": ("Pumpkin puree", "#10 can", "Food", 11.00, "Food Cost 2026"),
 "I0140": ("Canola oil", "gal", "Food", 9.00, "Food Cost 2026"),
 "I0141": ("Olive oil", "L", "Food", 11.00, "Food Cost 2026"),
 "I0142": ("Maple syrup", "gal", "Food", 70.00, "Food Cost 2026"),
 "I0143": ("Frozen blueberries", "lb", "Food", 2.28, "Food Cost 2026"),
 "I0144": ("Bananas", "lb", "Food", 0.70, "Food Cost 2026"),
 "I0146": ("Apples", "lb", "Food", 0.75, "Food Cost 2026"),
 "I0149": ("Onions", "lb", "Food", 1.44, "Baldor Nov ($14.42 / 10 lb)"),
 # NMWA merchandise fridge and snacks (new items)
 "I0159": ("Drinkable yogurt, blackberry", "bottle", "Food", 2.71, "Baldor Nov ($32.49 / 12)"),
 "I0160": ("Drinkable yogurt, strawberry", "bottle", "Food", 2.71, "Baldor Nov ($32.49 / 12)"),
 "I0161": ("S.Pellegrino", "bottle", "Coffee", 1.46, "Baldor Nov ($34.99 / 24)"),
 "I0162": ("Joe's chips", "bag", "Food", 1.00, "Estimate"),
 "I0163": ("Lay's", "bag", "Food", 0.75, "Estimate"),
 "I0164": ("PB&J protein balls", "each", "Food", 1.50, "Estimate"),
 # Retail tea boxes (added 12/8/26; missed in the 11/30 counts and never in the 10/31 baseline). Cost = 50% of Square retail until
 # Song Tea wholesale prices are known. I0165 to I0167 are in the count app; the R codes are Downtown items not in the app yet.
 "I0165": ("Snow Jasmine, retail box", "box", "Coffee", 19.00, "Estimate: 50% of $38 retail"),
 "I0166": ("Meadow, retail box", "box", "Coffee", 12.00, "Estimate: 50% of $24 retail"),
 "I0167": ("Song Red, retail box", "box", "Coffee", 12.00, "Estimate: 50% of $24 retail"),
 "R0001": ("Wild Tree Yunnan Red, retail box", "box", "Coffee", 14.00, "Estimate: 50% of $28 retail"),
 "R0002": ("Carrot Ginger, retail box", "box", "Coffee", 11.00, "Estimate: 50% of $22 retail"),
 "R0003": ("A Box of Botanical", "box", "Coffee", 20.00, "Estimate: 50% of $40 retail"),
}

# location: {code: qty or (qty, note, price override)}
RT_DT = "Retail tea: Ryan's 12/7 count; none sold 12/1 to 12/7. Added to the baseline (JE 10715), no effect on Nov COGS"
RT_ST = "Retail tea: Ryan's 12/8 count; none sold 12/1 to 12/7. Added to the baseline (JE 10718), no effect on Nov COGS"
C = {
 "Downtown": {"I0001":5.8953,"I0002":1.1488,"I0003":0.1323,"I0005":4,"I0006":4,"I0007":1,
   "I0008":(0.2511,"570 g counted with container; 114 g net is an estimate (Ryan OK 12/1)"),"I0009":1.27,"I0010":11,"I0011":87,
   "I0013":(8.4057,"8 bags + 540 g less 355.8 g container"),"I0014":(4.9344,"4 bags + 780 g less 355.8 g container"),
   "I0015":(11.4767,"11 bags + 464 g less 355.8 g container"),"I0016":(3.1150,"2 bags + 862 g less 355.8 g container"),
   "I0017":4,"I0018":61,"I0019":2,"I0020":4,"I0021":2,"I0022":3,"I0024":3,"I0026":3,"I0028":21,"I0031":10,"I0033":18,"I0034":9,"I0035":17,
   "I0037":25,"I0046":35,"I0047":18,"I0048":24,"I0049":3.1667,"I0050":3.3333,"I0051":0.3333,"I0052":24,"I0053":3,"I0054":8,"I0055":8,
   "I0056":40,"I0057":2,"I0058":3,"I0059":2,"I0060":2,"I0061":1,"I0062":1,"I0063":2,"I0064":2,"I0065":2,"I0066":1,"I0067":2,"I0068":2,
   "I0069":(5.9525,"30 portions x 90 g = 5.95 lb"),"I0071":0.9333,"I0072":1,"I0073":3,"I0074":1,"I0075":22,"I0076":0.0006,"I0077":72,"I0079":5,
   "R0001":(2,RT_DT),"R0002":(3,RT_DT),"I0166":(4,RT_DT),"R0003":(6,RT_DT)},
 "Studio": {"I0001":26,"I0003":1,"I0004":8,"I0005":26,"I0006":5.5,"I0007":0.75,"I0008":1.4119,"I0009":1.595,"I0010":2,"I0011":27,
   "I0013":7.3965,"I0014":7.6762,"I0015":(16.6211,"8 x 16 oz bags + 141 g = 3,773 g (app unit is 8 oz)"),
   "I0017":10,"I0018":34,"I0019":4,"I0020":4,"I0021":10,"I0022":6,"I0024":3,"I0026":1,"I0028":21,"I0029":64,"I0032":23,"I0038":7,"I0039":48,"I0040":24,
   "I0046":110,"I0047":84,"I0048":42,"I0049":1,"I0050":4,"I0051":0.5,"I0052":58,"I0053":2,"I0054":2,"I0055":5,"I0056":52,"I0058":3,"I0059":2,
   "I0060":2,"I0061":2,"I0063":2,"I0064":6,"I0065":3,"I0066":17,"I0067":3,"I0068":16.53,"I0069":(3,"Counted as 3 lb, not 3 portions"),
   "I0070":3,"I0071":4.7333,"I0072":2,"I0073":3,"I0075":42,"I0076":1.0016,"I0077":35,
   "I0078":(64,"One 50 lb bag + 8 qt (about 14 lb, estimate)"),"I0079":10,
   "I0165":(5,RT_ST),"I0166":(5,RT_ST),"I0167":(5,RT_ST)},
 "1899 Penn": {"I0001":7.0006,"I0002":1.5006,"I0003":0.5004,"I0005":23,"I0006":2,"I0007":1,"I0008":1.0044,"I0009":1.0003,"I0010":2,"I0011":20,
   "I0013":3.0022,"I0014":1.0022,"I0015":4.5044,"I0016":1,"I0017":7,"I0018":18,"I0020":2,"I0021":3.5,"I0022":2.5,"I0024":6,"I0028":24,"I0029":51,
   "I0031":32,"I0032":20,"I0037":1,"I0047":9,"I0048":15,"I0049":1.5,"I0052":13,"I0053":2,"I0054":3,"I0055":1,"I0060":1,"I0061":1,"I0062":1.5,
   "I0065":1,"I0066":1.5,"I0076":(0.9091,"5 piping bags; a tub fills 5.5 (Ryan 12/1)")},
 "NMWA": {"I0001":(2.1954,"Las Esmeraldas, single origin rate",44.00),"I0003":1,"I0004":(1,"Las Esmeraldas, single origin rate",9.00),"I0005":7,"I0007":1,
   "I0008":1,"I0009":1,"I0010":30,"I0011":70,"I0012":3,"I0013":4.5507,"I0014":1.4075,"I0015":1.4405,"I0016":1.4802,"I0017":5,"I0018":42,"I0019":4,
   "I0020":2,"I0021":5,"I0022":2,"I0024":4,"I0025":4,"I0026":1,"I0027":3,"I0028":30,"I0029":31,"I0033":21,"I0034":50,"I0035":22,"I0037":33,
   "I0041":4,"I0042":42,"I0044":70,"I0045":21,"I0047":20,"I0048":5,"I0049":1.5,"I0050":1.4167,"I0052":24,
   "I0053":(0.5,"Note: 1/2 quart"),"I0054":1,"I0055":(1.5,"Note: 1 1/2 quarts"),"I0061":1,"I0062":2,"I0066":2,"I0076":1,
   "I0159":11,"I0160":10,"I0161":24,"I0162":40,"I0163":10,"I0164":25},
 "Commissary": {"I0080":172,"I0081":108,"I0082":35,"I0083":7,"I0084":6,"I0085":(2.5,"15 slices = 2.5 tortillas"),"I0086":144,"I0087":9,"I0088":12,
   "I0089":19,"I0090":8,"I0091":5,"I0093":2,"I0094":7,"I0095":2,"I0100":8,"I0101":26,"I0104":7,"I0105":9,"I0106":8,"I0110":9,"I0112":1,"I0113":6,
   "I0114":40,"I0115":15,"I0117":192,"I0118":29,"I0120":13,"I0121":12,"I0122":3,"I0124":4,"I0126":55,"I0127":12,"I0128":42,"I0129":92,"I0130":22,
   "I0131":2,"I0132":3,"I0133":10,"I0134":4,"I0135":2,"I0136":1,"I0137":5,"I0138":10,"I0139":1,"I0140":1,"I0141":10,"I0142":0.5,"I0143":6,
   "I0144":20,"I0146":5,"I0149":5},
}
# Opening = Inv-Baseline-Oct26 plus the retail tea baseline additions of 12/7 and 12/8 (Downtown +229.00, JE 10715; Studio +215.00, JE 10718)
OPEN = {"Downtown":(4296.58+229.00,989.11),"NMWA":(1789.24,220.81),"Commissary":(16.28,2151.27),"Studio":(1570.41+215.00,1196.02),"1899 Penn":(2230.24,306.71)}

# Tea held at the Oct 31 count (Ryan review 12/1): the app's tea unit ("16 oz bag" / "8 oz bag") gives about $3,000 more tea
# across Studio, NMWA and Downtown than October with no tea purchase in QuickBooks. Until the real bag size is confirmed,
# tea carries its October quantity so it does not move COGS. Set HOLD_TEA = False to use the app counts.
HOLD_TEA = True
if HOLD_TEA:
    _o = openpyxl.load_workbook(os.path.join(ROOT, "October Sales JEs", "October Inventory Counts v12.xlsx"))
    for loc in ("Downtown", "Studio", "1899 Penn", "NMWA"):
        ov = {r[1]: (r[3], r[5]) for r in _o[loc].iter_rows(min_row=5, values_only=True) if r[1]}
        for code, nm in (("I0013", "Song Red"), ("I0014", "Snow Jasmine"), ("I0015", "Meadow"), ("I0016", "Carrot Ginger")):
            app = C[loc].get(code); app = app[0] if isinstance(app, tuple) else app
            q, c = ov.get(nm, (0, 0)); q = q or 0
            if not q and app is None: continue
            C[loc][code] = (q, f"Held at Oct 31 count ({q:g} g). App count: {app if app is not None else 0:g} bags; bag size to confirm", c, "g")

BLUE = Font(color="0000FF"); BOLD = Font(bold=True); YEL = PatternFill("solid", fgColor="FFF2CC")
wb = openpyxl.Workbook(); wb.remove(wb.active); res = {}
for loc, items in C.items():
    ws = wb.create_sheet(loc)
    ws.append([f"{loc} Month-End Count, November 2026"]); ws["A1"].font = BOLD
    ws.append(["Source: inventory app count (accepted 12/1/26), with Ryan's unit fixes. Blue = input. Yellow = estimate or adjusted."])
    ws.append([]); ws.append(["Code", "Item", "Unit", "Count", "COGS bucket", "Unit cost", "Value", "Note", "Price source"])
    for c in ws[4]: c.font = BOLD
    tot = {"Coffee": 0.0, "Food": 0.0}
    for code, v in items.items():
        name, unit, bucket, cost, src = P[code]
        note = ""
        if isinstance(v, tuple):
            qty, note = v[0], v[1]
            if len(v) > 2: cost = v[2]
            if len(v) > 3: unit = v[3]
        else: qty = v
        r = ws.max_row + 1
        ws.append([code, name, unit, qty, bucket, cost, f"=ROUND(D{r}*F{r},2)", note, src])
        ws.cell(r, 4).font = BLUE; ws.cell(r, 6).font = BLUE
        if note or src.startswith("Estimate"):
            for c in ws[r]: c.fill = YEL
        tot[bucket] += round(qty * cost, 2)
    last = ws.max_row; ws.append([])
    oc, of = OPEN[loc]
    for lab, bkt, op in (("Coffee", "Coffee", oc), ("Food", "Food", of)):
        r = ws.max_row + 1
        ws.append([None, f"{lab} inventory, Nov 30", None, None, None, None, f'=SUMIF(E5:E{last},"{bkt}",G5:G{last})'])
        ws.append([None, f"{lab} inventory, Oct 31 (opening)", None, None, None, None, op]); ws.cell(r + 1, 7).font = BLUE
        ws.append([None, f"{lab} change (to COGS: increase lowers COGS)", None, None, None, None, f"=G{r}-G{r+1}"])
        for i in range(3): ws.cell(r + i, 2).font = BOLD
    for col, w in zip("ABCDEFGHI", (8, 40, 14, 10, 12, 10, 12, 52, 34)): ws.column_dimensions[col].width = w
    res[loc] = {"coffee_close": round(tot["Coffee"], 2), "food_close": round(tot["Food"], 2), "coffee_open": round(oc, 2), "food_open": of,
                "coffee_chg": round(tot["Coffee"] - oc, 2), "food_chg": round(tot["Food"] - of, 2)}
ws = wb.create_sheet("Summary", 0)
ws.append(["November 2026 inventory change by location"]); ws["A1"].font = BOLD; ws.append([])
ws.append(["Location", "Coffee Oct 31", "Coffee Nov 30", "Coffee change", "Food Oct 31", "Food Nov 30", "Food change", "Total change"])
for c in ws[3]: c.font = BOLD
for loc, r in res.items():
    ws.append([loc, r["coffee_open"], r["coffee_close"], r["coffee_chg"], r["food_open"], r["food_close"], r["food_chg"], round(r["coffee_chg"] + r["food_chg"], 2)])
n = ws.max_row
ws.append(["Total"] + [f"=SUM({c}4:{c}{n})" for c in "BCDEFGH"])
for c in ws[n + 1]: c.font = BOLD
ws.column_dimensions["A"].width = 14
for c in "BCDEFGH": ws.column_dimensions[c].width = 15
wb.save(os.path.join(OUT, "November Inventory Counts v3.xlsx"))
json.dump(res, open(os.path.join(OUT, "inventory_nov26.json"), "w"), indent=1)
for k, v in res.items(): print(k, v)

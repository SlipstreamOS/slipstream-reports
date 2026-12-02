#!/usr/bin/env python3
"""Slipstream Monthly Business Review: v2 template (data-driven).

Reads two JSONs produced upstream and renders the full report:
  data/fin_2026_v<N>.json    : financials Jan..<month> from the recalculated
                                 Consolidated Model (see extract in the Aug session)
  data/<yymm>_patterns.json  : transaction-level sales patterns
                                 (analyze_patterns.py)

Everything numeric in the tables comes from those files; the narrative blocks
(exec summary, insights, actions) are written per month at the top of this file
in NARRATIVE so the analysis is reviewable in one place.

Usage:  python3 build_monthly_report_v2.py
"""
import os, sys, json
from docx import Document
from docx.shared import Pt, Inches, RGBColor

HERE = os.path.dirname(os.path.abspath(__file__))
sys.path.insert(0, HERE)
from report_style import (add_heading, add_para, add_bullet, add_caveat, add_callout,
                          build_investor_table, _ensure_zoom_percent, COLOR_MUTED, COLOR_ACCENT,
                          FONT_NAME, _set_run_font, _set_para_spacing)

PIPELINE_DIR = os.path.dirname(HERE)
WORKSPACE = os.path.dirname(os.path.dirname(PIPELINE_DIR))
DATA_DIR = os.path.join(PIPELINE_DIR, "data")

# ------------------------------------------------------------------ config
MONTH = "Nov"
MONTH_LABEL = "November 2026"
VERSION = "v1.2"
PREPARED = "December 1, 2026"
MODEL_VER = "v21"
FIN_JSON = os.path.join(DATA_DIR, "fin_2026_v21.json")
PAT_JSON = os.path.join(DATA_DIR, "2611_patterns.json")
LOY_JSON = os.path.join(DATA_DIR, "2611_loyalty.json")
LOY_PRIOR_JSON = os.path.join(DATA_DIR, "2610_loyalty.json")
DD_JSON = os.path.join(DATA_DIR, "labor_deep_dive_2026-09.json")
OUT = os.path.join(WORKSPACE, f"Slipstream Monthly Report - {MONTH_LABEL} {VERSION}.docx")

MONTHS = ["Jan", "Feb", "Mar", "Apr", "May", "Jun", "Jul", "Aug", "Sep", "Oct", "Nov"]
_FULL = {"Jan": "January", "Feb": "February", "Mar": "March", "Apr": "April", "May": "May", "Jun": "June", "Jul": "July",
         "Aug": "August", "Sep": "September", "Oct": "October", "Nov": "November", "Dec": "December"}
PM = MONTHS[MONTHS.index(MONTH) - 1]                    # prior month key
MONTH_NAME, PM_NAME = _FULL[MONTH], _FULL[PM]
NEXT_NAME = list(_FULL.values())[(list(_FULL).index(MONTH) + 1) % 12]
RANGE = f"Jan → {MONTH} 2026"
CAFES = ["Downtown", "Studio", "1899", "NMWA"]
CAFE_LABEL = {"Downtown": "Downtown", "Studio": "Studio", "1899": "1899 Penn", "NMWA": "NMWA"}
OPEN3 = ["Downtown", "Studio", "1899"]
DAYPARTS = ["Early (6-8a)", "Rush (8-10a)", "Mid-morning (10-12p)", "Lunch (12-2p)", "Afternoon (2-5p)", "Late (5p+)"]
DOW = ["Mon", "Tue", "Wed", "Thu", "Fri", "Sat", "Sun"]

# Typical ranges for independent specialty coffee in high-cost US metros.
# Directional benchmarks (operator experience + trade-association norms), not audited citations.
BENCH = {
    "prime_pct":        ("55–60%",   "Slipstream target; 60–65% warning, >65% problem"),
    "labor_pct":        ("28–33%",   "high-wage metro specialty; <28% is excellent"),
    "coffee_cogs_pct":  ("22–27%",   "beans + dairy + syrups, vertically-integrated roaster at low end"),
    "food_cogs_pct":    ("28–35%",   "wholesale-sourced pastry / prepared food"),
    "splh":             ("$60–80",   "sales per CORE labor hour; <$50 signals over-staffing or under-traffic"),
    "cost_hr":          ("$17–20",   "loaded wage + payroll tax + benefits per hour; role mix drives it"),
    "tplh":             ("9–13",     "transactions per labor hour; rush-hour peaks 15+"),
    "avg_ticket":       ("$9–12",    "with food attach; coffee-only sits $6–7"),
    "attach":           ("35–45%",   "share of tickets with a second item; 50%+ is strong"),
    "morning_share":    ("45–60%",   "office-district cafes, 7–10a; neighborhood cafes 35–45%"),
    "tip_rate":         ("10–15%",   "counter-service card tips"),
    "pickup_share":     ("35–55%",   "urban; higher in office districts"),
}


# ------------------------------------------------------------------ helpers
def fmt_money(v, paren=True):
    if v is None:
        return "–"
    if v < 0 and paren:
        return f"(${abs(v):,.0f})"
    return f"${v:,.0f}"


def fmt_pct(n, d, dp=1):
    if not d:
        return "–"
    v = n / d * 100
    return f"({abs(v):.{dp}f}%)" if v < 0 else f"{v:.{dp}f}%"


def pct_str(v, dp=1):
    if v is None:
        return "–"
    return f"({abs(v):.{dp}f}%)" if v < 0 else f"{v:.{dp}f}%"


def delta_pct(cur, prev):
    if not prev:
        return "–"
    v = (cur - prev) / abs(prev) * 100
    return f"({abs(v):.1f}%)" if v < 0 else f"+{v:.1f}%"


def blend(fin, m, cafes=OPEN3):
    keys = ["core", "coffee", "food", "cbev", "cret", "disc_ref", "ccogs", "fcogs", "merch", "cogs", "gp", "labor", "prime", "pm", "cat", "ni"]
    return {k: sum(fin["cafes"][c][m][k] for c in cafes) for k in keys}


# ------------------------------------------------------------------ narrative (edit per month)
NARRATIVE = dict(
    masthead=(
        f"Prepared {PREPARED}  |  {VERSION}: November results from Consolidated Model {MODEL_VER}. Changes this issue: "
        "(1) inventory counts now feed COGS: each cafe's and the Commissary's November COGS includes the change in its "
        "month-end count (tea is held at the October quantity until bag sizes are fixed in the count app); (2) the payroll "
        "accrual is booked by work date from timecards, so November labor carries no accrual swing; (3) event revenue is "
        "recognized in the month of the event (Macy's, 11/21, $3,000 at Downtown); (4) October is restated slightly "
        "(total net income $21,429 to $21,252) for late entries; (5) loyalty (Section 6) now covers the full month. "
        "v1.1 (December 2, 2026): adds November 15 to 30 to the loyalty ledger, which v1.0 held only through November 14; Section 6 and its caveat are rewritten on the full month. v1.2 (December 2, 2026): $367 of grab and go food "
        "moved from Downtown to NMWA (Square invoices issued from the 1899 location by mistake); Downtown and NMWA COGS and net income updated."
    ),
    exec_para=(
        "November was a shorter, slower month that still made more money than October. Total net income across all "
        "entities was $24,659 (October restated $21,252), bringing 2026 to $157.4K. Open-cafe core sales fell 15.1% "
        "to $95.6K: Thanksgiving week took three days out of Downtown and 1899, and Studio came off its October high. "
        "Costs came down faster than sales. Prime cost improved from 63.7% to 61.0% blended, with labor 32.5% to "
        "31.1% and COGS 31.2% to 29.9%. Downtown did most of the repair (prime 72.9% to 64.7%), now just inside "
        "the 65% line. The support entities improved by $6.4K between them: the Commissary loss narrowed to "
        "$2.5K, SRP made $2.8K and Central cost $2.1K less. NMWA made $13.0K, again on events and fees, and its "
        "walk-in business grew for the third month."
    ),
    exec_bullets=[
        ("Sales: down 15% on fewer days.",
         "Open-cafe core $112.7K → $95.6K. Downtown $32.4K (−12.9%) and 1899 $16.4K (−16.0%) were closed Thursday to "
         "Saturday of Thanksgiving week; Studio $46.8K (−16.3%) gave back October's gain. Against projection: Downtown "
         "+4.2%, 1899 +12.7%, Studio −1.2%."),
        ("Labor is back near target on a clean accrual.",
         "Blended labor 32.5% → 31.1%. Downtown 33.1% (target 32), Studio 28.0% (target 30), 1899 36.1% (target 35). "
         "This is the first month without the accrual catch-up that inflated October."),
        ("Downtown: better, not yet healthy.",
         "Prime 72.9% → 64.7%. Coffee COGS fell back to 27.6% (32.6%) and food COGS held at 35.5% (35.0%) once $367 "
         "of grab and go food sent to NMWA was moved to NMWA's books. Net income $8.2K ($6.2K)."),
        ("Studio held its margins on lower sales.",
         "Prime 56.4% (56.9%), coffee COGS 23.0%, labor 28.0%. Net income fell to $9.8K ($13.5K) on $9.1K less core "
         "sales plus $1.0K of chemicals and $0.9K of repairs. Sales per core labor hour rose to $64."),
        ("1899: steady result on lower sales.",
         "Operating result $3,433 on $16.7K of sales ($2,396 on $19.9K in October). Prime 66.8% (66.0%); food COGS "
         "60.5% is still far above its band. Incentive fee $836; owner share $2,597."),
        ("NMWA: walk-in keeps growing.",
         "Walk-in core $3.8K → $4.9K (+29%), 39% over projection, with weekday transactions 30 → 36 a day and ticket "
         "$8.18 → $9.25. Events $8.5K and $6.6K of management and closure fees made $13.0K net income."),
        ("Support entities improved.",
         "Commissary ($4.6K) → ($2.5K) as labor fell $2.1K. SRP ($0.6K) → $2.8K on $12.8K of sales. Central "
         "($14.7K) → ($12.5K). Cafe Management $5.8K."),
    ],
    cav_1a=("1899 Net Income is a pass-through (owner profit share) and shows $0 at the entity level; its operating result "
            "is in Prime Margin. NMWA ratios sit on a $4.9K walk-in base next to $8.5K of events; see 1f."),
    callout_1a=("Both halves of prime cost improved: labor 31.1% of core (32.5%) and COGS 29.9% (31.2%). November COGS is "
                "the first to include the change in inventory counts, which lowered cost by about $2.7K across the cafes "
                "and Commissary."),
    cav_1b=("November catering was $12,924 company-wide: NMWA $8,524 (museum events), Downtown $3,982 (including the "
            "$3,000 Macy's event on 11/21), 1899 $324 and Studio $94. Catering is excluded from every core ratio above."),
    cav_1c=("Labor % fell 32.5% → 31.1% blended and COGS % 31.2% → 29.9%. Prime cost 61.0% is still in the warning "
            "band; Studio (56.4%) is healthy, Downtown is at 64.7% and 1899 (66.8%) is above 65%."),
    cav_1d=("All three open cafes fell 13% to 16% on October. Thanksgiving week explains most of Downtown and 1899 "
            "(three closed days each); Studio's weekday traffic dropped from 159 to 134 transactions a day."),
    src_1e=("Source: 2026 Projections (Drive copy downloaded at this close), sales projection column. November and "
            "December were raised in early November with holiday days set individually. Labor target compliance is in "
            "Section 1a."),
    cav_1e=("Downtown +$1.3K (+4.2%) and 1899 +$1.8K (+12.7%) beat projection; Studio was $0.6K under (−1.2%). NMWA "
            "walk-in was $4.9K against a $3.5K projection (+39%)."),
    cav_1f=("NMWA made $13.0K: $8.5K of events and $6.6K of management and closure fees (booked at NMWA by convention), "
            "with the cafe itself growing: walk-in core $3,777 → $4,874 and weekday transactions 30 → 36 a day. Event "
            "costs booked to NMWA catering COGS ($1,724, including alcohol bought ahead for NMWA Nights) are the full "
            "event cost; no percentage is added on top."),
    cav_2a=("Ticket rose at all three open cafes: Downtown $8.81 → $8.92, Studio $9.50 → $9.55 and 1899 $7.34 → $7.73, "
            "its highest since April. NMWA reached $9.25."),
    cav_2c=("Weekday traffic: Downtown 202 → 199, Studio 159 → 134, 1899 129 → 119, NMWA 30 → 36. Studio weekend "
            "275 → 248 transactions a day."),
    src_3_coverage=("Timecards are matched through November 28 (Downtown 19 days, Studio 26 of 30, 1899 18 of 19, NMWA 15 "
                    "of 17). November 29 and 30 are in the next weekly labor pull, so these ratios are on matched days."),
    cav_3a=("Share of the month's walk-in net sales by daypart. Downtown's 8 to 10a rush fell to 31.1% (35.6%) while its "
            "afternoon rose to 17.2% (14.0%); Studio's peak is 10a to 12p (33.8%); 1899 is even across rush, mid-morning "
            "and lunch (26.1% / 25.3% / 26.4%)."),
    insights_3a=(
        "The shapes held for a fourth month. Downtown is still a morning cafe but less so: the rush gave up 4.5 points "
        "to mid-morning and the afternoon. Studio peaks mid-morning (34%) and carries lunch (25%). 1899 is the flattest "
        "of the three, with 19% of sales after 2p. NMWA does 83% of its sales between 10a and 2p."
    ),
    insights_3b=(
        "Downtown's week moved the right way: Wednesday is now 3.4 points short (7.2 in October) and Tuesday 3.8 short, "
        "while Friday ($933 a day, the weakest day) is still 5.3 points heavy. Studio's weekend gap widened again: "
        "Saturday −4.3 and Sunday −5.1 on its two $2,350 to $2,560 days, with Monday and Thursday each +3.5. 1899 is "
        "heavy on Friday (+5.3, $608 a day) and short on Tuesday (−3.6). Sales per core hour: Studio $64, Downtown "
        "$59, 1899 $56."
    ),
    insights_3c=(
        "Baskets held: attach proxy 40.5% blended (40.4%), with Downtown up to 41.9% and Studio and 1899 slightly "
        "lower. 1899's ticket gain ($0.39) came with more pickup orders (42% → 46% of tickets). The $5 to $8 "
        "single-coffee band is still 41% of all tickets, so the 10a to 2p attach prompt remains the cheapest sales "
        "lever."
    ),
    cav_4=("Send the November Square Item Sales CSVs (Downtown / Studio / 1899 / NMWA) and this section gains the full "
           "top/bottom-10 by category, pastry detail and the Filter Coffee view."),
    loyalty_bullets=[
        ("Visits down 12%, a little less than traffic.",
         "4,191 loyalty visits (October 4,758) from 1,697 members (1,816), while walk-in tickets fell 14%. Downtown "
         "1,448 visits (1,642), Studio 1,908 (2,164), 1899 835 (952). Downtown and 1899 each had 19 days with loyalty "
         "activity, against 22 and 21 in October."),
        ("Frequency eased again.",
         "2.47 visits per member (2.62). The 5+ visit core is 225 members (13%), down from 256 (14%), and the 8+ "
         "group is 101 (124). Fewer trading days leave regulars fewer chances to visit."),
        ("New members: 510.",
         "Downtown 179, Studio 256, 1899 81, down from 663 as the ledger's history builds (members first seen in "
         "August to October now count as repeat). Repeat members rose to 1,187 (1,153)."),
        ("About 38% of walk-in tickets carry loyalty.",
         "38.5% at the open cafes (October 37.6%): Downtown 39.3%, Studio 38.5%, 1899 37.3%, each up on October "
         "(39.1%, 37.1%, 36.2%)."),
    ],
    cav_6b=("Spend per visit ($8.47 / $8.83 / $7.43; October $8.16 / $8.78 / $6.81) again sits at or just below each cafe's "
            "walk-in ticket, so members do not out-spend other guests per visit; their value is frequency (2.3 to 2.5 "
            "visits a month)."),
    cav_6c=("Measured directly from the ledger (members who visited in the month), now on the full month. 5-yr = "
            "annualized × 5, no retention decay. A member at today's 2.5 visits a month is worth about $1,250 over "
            "five years (October about $1,280)."),
    cav_6d=("Same buckets every month. The 5+ visit regulars are 13% of members (225; October 256, 14%): 1899 keeps "
            "15% of members in that group, Studio 13% and Downtown 11%, down from 15% in October."),
    cav_7a=("Studio rose to $64 sales per core hour at $20.75 loaded cost per hour. Downtown recovered to $59 at $21.74 "
            "and 1899 is $56 at $22.03, the highest cost per hour of the three. Average ticket sits below the $9 to $12 "
            "range at Downtown ($8.92) and 1899 ($7.73), and transactions per labor hour trail the range at all three."),
    actions=[
        ("Record every Downtown to NMWA transfer.",
         "$335 of November grab and go food for NMWA was invoiced from the 1899 location by mistake and missed at close "
         "(now booked: Downtown food COGS 35.5%, NMWA 37.7%). Invoice every transfer in Square from Downtown.",
         "accuracy; about $500 to $1,000 / mo of Downtown food cost"),
        ("Take Friday hours out of Downtown and 1899.",
         "Friday is the weakest day at both ($933 and $608 a day) and +5.3 points heavy on labor at both. Tuesday is "
         "short at both. Moving one Friday shift to Tuesday at each cafe is labor-neutral.",
         "labor-neutral; $300 to $500 / mo if trimmed instead"),
        ("Staff Studio's weekend to its sales.",
         "Saturday −4.3 and Sunday −5.1 for the third month, with Monday and Thursday +3.5 each. Move 6 to 8 hours a "
         "week from Monday and Thursday to the weekend.",
         "labor-neutral; throughput on the best days"),
        ("Bring 1899 food COGS into range.",
         "60.5% of food sales against a 28 to 35% band, for the third month above 58%. Check what is billed to 1899 "
         "from the Commissary and Downtown against what it sells, and its food waste.",
         "$400 to $500 / mo"),
        ("Fix the inventory count units before December 31.",
         "Tea bag sizes, retail bag weights and yogurt units in the count app produced about a dozen estimated prices "
         "this month, and the October Downtown retail bag count had to be corrected. Year-end counts set the 2026 "
         "books.",
         "accuracy"),
        ("Keep the Commissary on November's labor.",
         "Labor fell from $6.9K to $4.8K on $10.3K of sales (47%). The loss is now $2.5K; hold hours at this level "
         "through December.",
         "$1,000 to $2,000 / mo vs October"),
    ],
    data_caveats=[
        f"Financials from Consolidated Model {MODEL_VER}, recalculated before reading; every location's November net "
        "income ties to QuickBooks to the cent. Two Amtrak charges ($321, Central) were recategorized to Travel & "
        "Entertainment after the Coefficient refresh; that one line was corrected in the model by hand to match "
        "QuickBooks and the next refresh will carry the same value. Two #N/A cells in the Pro-forma tabs are not used here.",
        "Inventory: November COGS includes the change in counts (Downtown −$521 coffee after the retail bag "
        "correction and −$27 food, Studio +$1,665 and +$452, 1899 −$63 and −$109, NMWA +$134 and +$268, Commissary "
        "+$120 and +$822; a positive change lowers COGS). Studio's build is large for one month and about a dozen "
        "prices are estimates.",
        "Payroll accrual: November 15 to 28 comes from the 12/4 payroll preview and November 29 to 30 from timecards "
        "by work date. Only 8 timecards were in Square for November 30 when the accrual was built.",
        "Section 3 labor % (timecard cost / walk-in sales: Downtown 37%, Studio 32%, 1899 40%) is higher than the P&L "
        "because timecards are gross wages, while P&L labor nets out card tips paid through payroll and adds employer taxes. "
        "Use the P&L for the target test and Section 3 for the shape of the week.",
        "Transactions store vs QuickBooks core sales: the store reads higher this month (Downtown +1.4%, Studio +1.1%, "
        "1899 +5.4%, NMWA +6.8%). The store counts gift card sales as net sales (a $100 eGift card on a closed Sunday "
        "at Downtown was removed from the weekend metrics) and is before some discounts; flagged for the weekly assembler.",
        "Loyalty covers the full month (4,530 events; November 15 to 30 were backfilled on December 2). Square exports since July truncate multi-item descriptions to "
        "the first item: attach is a calibrated proxy (3c) and Section 4 counts lead items, not units. Section 5 "
        "(Discounts) on hold.",
    ],
    watch=[
        ("Downtown food COGS.", "35.5% in November after the NMWA transfers were booked. Watch that December transfers are invoiced from Downtown."),
        ("Year-end inventory counts.", "December 31 counts close the 2026 books; unit sizes in the count app need fixing first."),
        ("December sales.", "Holiday weeks are set day by day in the projections; Downtown and 1899 lose the last two weeks of office traffic."),
        ("1899 food COGS.", "Three months above 58%; Action 4."),
        ("Commissary.", "Loss narrowed to $2.5K on lower labor; watch that December holds it."),
        ("NMWA cafe ramp.", "36 weekday transactions a day in November, up from 30 and 18."),
    ],
    cav_A1=("Commissary ($4.6K) → ($2.5K): sales −11% but labor −$2.1K and COGS −$1.2K. Central ($14.7K) → ($12.5K): "
            "payroll −$1.9K and no one-time items. SRP ($0.6K) → $2.8K on $12.8K of sales, with green coffee cost net of "
            "the $2,686 transferred to Small Planes. Cafe Management $5.8K."),
    cav_B=("Total net income $24,659, up $3.4K from a restated October ($21,252). Cafes contributed $31,011, of which "
           "NMWA $13,025; support entities ($6,353). Jan to Nov total: $157,351."),
)


# ------------------------------------------------------------------ build
def build():
    fin = json.load(open(FIN_JSON))
    pat = json.load(open(PAT_JSON))
    loy = json.load(open(LOY_JSON))
    loyp = json.load(open(LOY_PRIOR_JSON))
    doc = Document()
    sec = doc.sections[0]
    sec.left_margin = sec.right_margin = Inches(0.9)
    sec.top_margin = sec.bottom_margin = Inches(0.85)
    doc.styles["Normal"].font.name = FONT_NAME
    doc.styles["Normal"].font.size = Pt(10)

    # masthead
    for txt, size, bold, color, after in [("SLIPSTREAM COFFEE", 11, True, COLOR_MUTED, 0),
                                          ("Monthly Business Review", 22, True, COLOR_ACCENT, 0),
                                          (MONTH_LABEL, 14, True, None, 2)]:
        p = doc.add_paragraph(); r = p.add_run(txt)
        _set_run_font(r, size=size, bold=bold, color=color); _set_para_spacing(p, before=0, after=after)
    add_para(doc, NARRATIVE["masthead"], italic=True, size=9, color=COLOR_MUTED, after=12)

    # ---------------- Executive summary
    add_heading(doc, "Executive Summary", level=1)
    add_callout(doc, "The Formula",
                "Control COGS  +  Protect Labor Hours  +  Grow Sales  =  Better Business + Better Pay. "
                "Every headline below maps back to one of these three levers.", body_size=10, title_size=11)
    add_para(doc, NARRATIVE["exec_para"], after=8)
    for lead, body in NARRATIVE["exec_bullets"]:
        add_bullet(doc, body, bold_lead=lead)

    # ---------------- 1. Financials
    m, pm = MONTH, MONTHS[MONTHS.index(MONTH) - 1]
    add_heading(doc, f"1. Cafe Financials: {MONTH_LABEL}", level=1)
    add_para(doc, f"Source: Consolidated Model {MODEL_VER}. Core = cafe operations net of catering. Prime Cost = "
                  "COGS + Labor; Prime Margin = Sales − Prime Cost. 'Open Cafes' = Downtown + Studio + 1899. "
                  "NMWA is shown in its own column and in 1f but excluded from blended ratios while in ramp.",
             italic=True, size=9, color=COLOR_MUTED, after=10)

    add_heading(doc, f"1a. Core Cafe P&L: {MONTH_LABEL}", level=2)
    F = {c: fin["cafes"][c][m] for c in CAFES}; O = blend(fin, m)
    def row(label, key, money=True, denom=None):
        cells = [label]
        for c in CAFES + ["O"]:
            d = O if c == "O" else F[c]
            if money:
                cells.append(fmt_money(d[key]))
            else:
                den = (d["coffee"] + d["food"]) if denom == "gross" else d[denom]   # mix rows: share of gross (pre-discount) sales
                cells.append(fmt_pct(d[key], den))
        return cells
    rows_1a = [
        ["Sales", "", "", "", "", ""],
        row("  Coffee: Beverage", "cbev"), row("  Coffee: Retail (bean)", "cret"), row("  Food", "food"),
        row("  Less: Discounts / Voids / Refunds", "disc_ref"),
        row("Total Core Sales (Revenue)", "core"),
        row("  Coffee % of Gross Sales", "coffee", False, "gross"), row("  Food % of Gross Sales", "food", False, "gross"),
        ["Cost of Goods Sold", "", "", "", "", ""],
        row("  Coffee COGS", "ccogs"), row("  Coffee COGS % of Coffee", "ccogs", False, "coffee"),
        row("  Food COGS", "fcogs"), row("  Food COGS % of Food", "fcogs", False, "food"),
        row("  Merchandise / Retail Purchases", "merch"),
        row("Total Core COGS", "cogs"), row("  COGS % of Core Sales", "cogs", False, "core"),
        row("Gross Profit (Revenue − COGS)", "gp"), row("  Gross Profit % of Core Sales", "gp", False, "core"),
        ["Labor", "", "", "", "", ""],
        row("  Total Labor", "labor"), row("  Labor % of Core Sales", "labor", False, "core"),
        row("Core Prime Cost", "prime"), row("  Prime Cost % of Core Sales", "prime", False, "core"),
        row("Core Prime Margin", "pm"), row("  Prime Margin % of Core Sales", "pm", False, "core"),
    ]
    build_investor_table(doc, ["Metric (Core, ex-catering)"] + [CAFE_LABEL[c] for c in CAFES] + ["Open Cafes"], rows_1a,
                         col_widths=[Inches(2.55), Inches(1.0), Inches(1.0), Inches(1.0), Inches(0.85), Inches(1.1)],
                         key_rows=[0, 8, 17, 18], total_rows=[5, 14, 16, 21, 23])
    add_caveat(doc, NARRATIVE["cav_1a"])
    def band(v, lo, hi):
        return "in band" if v <= hi else ("above" if v <= hi + 8 else "well above")
    def pband(v):
        return "healthy" if v <= 60 else ("warning" if v <= 65 else "problem")
    def pv(c, n, d):
        return F[c][n] / F[c][d] * 100 if F[c][d] else 0
    add_callout(doc, "How to read this against the Cafe Finance 101 targets",
                "Coffee COGS target 22–27% → " + ", ".join(f"{CAFE_LABEL[c]} {pv(c, 'ccogs', 'coffee'):.1f}% ({band(pv(c, 'ccogs', 'coffee'), 22, 27)})" for c in OPEN3) + ". "
                "Food COGS target 28–35% → " + ", ".join(f"{CAFE_LABEL[c]} {pv(c, 'fcogs', 'food'):.1f}% ({band(pv(c, 'fcogs', 'food'), 28, 35)})" for c in OPEN3) + ". "
                "Prime Cost 55–60% healthy / 60–65% warning / >65% problem → " + ", ".join(f"{CAFE_LABEL[c]} {pv(c, 'prime', 'core'):.1f}% ({pband(pv(c, 'prime', 'core'))})" for c in OPEN3) + ". "
                f"Blended {fmt_pct(O['prime'], O['core'])}. " + NARRATIVE["callout_1a"], body_size=9, title_size=10)

    # 1b catering
    add_heading(doc, f"1b. Catering Sales: {RANGE}", level=2)
    rows = [[f"{mm} 2026"] + [fmt_money(fin["cafes"][c][mm]["cat"]) for c in CAFES] + [fmt_money(sum(fin["cafes"][c][mm]["cat"] for c in CAFES))] for mm in MONTHS]
    build_investor_table(doc, ["Period"] + [CAFE_LABEL[c] for c in CAFES] + ["All Cafes"], rows, col_widths=[Inches(1.1)] + [Inches(1.2)] * 5, total_rows=[len(rows) - 1])
    add_caveat(doc, NARRATIVE["cav_1b"])

    # 1c trends
    add_heading(doc, f"1c. Prime Cost & Component Trends: {RANGE} (ex-catering)", level=2)
    add_para(doc, "Prime Cost = COGS + Labor, as % of Core Sales. Splitting the components shows which lever is moving.", italic=True, size=9, color=COLOR_MUTED, after=6)
    for title, num, den in [("Prime Cost % of Core Sales", "prime", "core"), ("COGS % of Core Sales", "cogs", "core"), ("Labor % of Core Sales", "labor", "core")]:
        add_heading(doc, title, level=3)
        rows = []
        for mm in MONTHS:
            b = blend(fin, mm)
            rows.append([f"{mm} 2026"] + [fmt_pct(fin["cafes"][c][mm][num], fin["cafes"][c][mm][den]) for c in OPEN3] + [fmt_pct(b[num], b[den])])
        build_investor_table(doc, ["Period", "Downtown", "Studio", "1899 Penn", "Open Cafes Blended"], rows, col_widths=[Inches(1.15)] + [Inches(1.3)] * 3 + [Inches(1.7)], total_rows=[len(rows) - 1])
    add_caveat(doc, NARRATIVE["cav_1c"])

    # 1d core sales trend
    add_heading(doc, f"1d. Core Sales Trend: {RANGE} (ex-catering)", level=2)
    rows = [[f"{mm} 2026"] + [fmt_money(fin["cafes"][c][mm]["core"]) for c in CAFES] + [fmt_money(blend(fin, mm)["core"])] for mm in MONTHS]
    build_investor_table(doc, ["Period"] + [CAFE_LABEL[c] for c in CAFES] + ["Open Cafes"], rows, col_widths=[Inches(1.35)] + [Inches(1.15)] * 5, total_rows=[len(rows) - 1])
    oa, oj = blend(fin, m)["core"], blend(fin, pm)["core"]
    add_caveat(doc, f"Open Cafes {fmt_money(oa)} in {MONTH_NAME}, {delta_pct(oa, oj)} vs {PM_NAME} and {delta_pct(oa, blend(fin, 'Apr')['core'])} vs the April peak. "
                    f"Downtown {delta_pct(F['Downtown']['core'], fin['cafes']['Downtown'][pm]['core'])}, Studio {delta_pct(F['Studio']['core'], fin['cafes']['Studio'][pm]['core'])}, "
                    f"1899 {delta_pct(F['1899']['core'], fin['cafes']['1899'][pm]['core'])}. " + NARRATIVE["cav_1d"])

    # 1e actual vs projected
    add_heading(doc, f"1e. Actual vs. Projected: {MONTH_LABEL}", level=2)
    add_para(doc, NARRATIVE["src_1e"], italic=True, size=9, color=COLOR_MUTED, after=6)
    rows = []
    tot_a = tot_p = 0
    for c in CAFES:
        a, p_ = F[c]["core"], fin["proj_sales"][c][m]
        rows.append([CAFE_LABEL[c], fmt_money(a), fmt_money(p_), fmt_money(a - p_) if a - p_ >= 0 else f"({fmt_money(p_ - a, False)})", delta_pct(a, p_) if p_ else "–"])
        if c in OPEN3:
            tot_a += a; tot_p += p_
    rows.append(["Open Cafes", fmt_money(tot_a), fmt_money(tot_p), f"({fmt_money(tot_p - tot_a, False)})" if tot_a < tot_p else fmt_money(tot_a - tot_p), delta_pct(tot_a, tot_p)])
    build_investor_table(doc, ["Cafe", "Sales Actual", "Sales Proj", "Δ ($)", "Δ (%)"], rows, col_aligns=["left"] + ["right"] * 4, col_widths=[Inches(1.6), Inches(1.3), Inches(1.3), Inches(1.3), Inches(1.1)], total_rows=[4])
    add_caveat(doc, NARRATIVE["cav_1e"])

    # 1f NMWA ramp
    add_heading(doc, "1f. NMWA: Opening Ramp", level=2)
    rows = [["Core Sales (ex-catering)"] + [fmt_money(fin["cafes"]["NMWA"][mm]["core"]) for mm in MONTHS[-4:]],
            ["Catering & Events"] + [fmt_money(fin["cafes"]["NMWA"][mm]["cat"]) for mm in MONTHS[-4:]],
            ["Weekday avg transactions/day"] + [f"{fin['cafes']['NMWA'][mm]['wd_txn']:.1f}" for mm in MONTHS[-4:]],
            ["Weekend avg transactions/day"] + [f"{fin['cafes']['NMWA'][mm]['we_txn']:.1f}" for mm in MONTHS[-4:]],
            ["Weekday avg ticket"] + [f"${fin['cafes']['NMWA'][mm]['wd_tkt']:.2f}" for mm in MONTHS[-4:]],
            ["Total Labor"] + [fmt_money(fin["cafes"]["NMWA"][mm]["labor"]) for mm in MONTHS[-4:]],
            ["Net Operating Income"] + [fmt_money(fin["cafes"]["NMWA"][mm]["noi"]) for mm in MONTHS[-4:]],
            ["Net Income (incl. mgmt fee)"] + [fmt_money(fin["cafes"]["NMWA"][mm]["ni"]) for mm in MONTHS[-4:]]]
    build_investor_table(doc, ["Metric"] + [f"{mm} 2026" for mm in MONTHS[-4:]], rows, col_aligns=["left"] + ["right"] * 4, col_widths=[Inches(2.5)] + [Inches(1.2)] * 4, key_rows=[2, 3], total_rows=[7])
    add_caveat(doc, NARRATIVE["cav_1f"])

    # ---------------- 2. Operating indicators
    add_heading(doc, "2. Operating Indicators", level=1)
    add_para(doc, f"Source: Consolidated Model {MODEL_VER} 'Ops Metrics'. Weekday / weekend split. Downtown and 1899 are weekday-only.", italic=True, size=9, color=COLOR_MUTED, after=6)
    add_heading(doc, f"2a. Average Ticket ($, walk-in): {RANGE}", level=2)
    add_para(doc, "Ticket is the per-transaction walk-in average from the Square transactions store (invoice / catering excluded), not the model's Ops Metrics ticket.", italic=True, size=9, color=COLOR_MUTED, after=4)
    wt = pat.get("walkin_ticket_by_month", {})
    rows = [[f"{mm} 2026"] + [(f"${wt[c][mm]:.2f}" if wt.get(c, {}).get(mm) else "–") for c in CAFES] for mm in MONTHS]
    build_investor_table(doc, ["Period"] + [CAFE_LABEL[c] for c in CAFES], rows, col_widths=[Inches(1.2)] + [Inches(1.4)] * 4, total_rows=[len(rows) - 1])
    add_caveat(doc, NARRATIVE["cav_2a"])
    add_heading(doc, f"2b. Weekday Average Daily Transactions: {RANGE}", level=2)
    rows = [[f"{mm} 2026"] + [(f"{fin['cafes'][c][mm]['wd_txn']:.0f}" if fin['cafes'][c][mm]['wd_txn'] else "–") for c in CAFES] + [f"{sum(fin['cafes'][c][mm]['wd_txn'] for c in CAFES):.0f}"] for mm in MONTHS]
    build_investor_table(doc, ["Period"] + [CAFE_LABEL[c] for c in CAFES] + ["Total/Day"], rows, col_widths=[Inches(1.15)] + [Inches(1.2)] * 5, total_rows=[len(rows) - 1])
    add_heading(doc, "2c. Weekend Metrics: Studio & NMWA", level=2)
    rows = [[f"{mm} 2026", f"{fin['cafes']['Studio'][mm]['we_txn']:.0f}", f"${fin['cafes']['Studio'][mm]['we_tkt']:.2f}",
             (f"{fin['cafes']['NMWA'][mm]['we_txn']:.0f}" if fin['cafes']['NMWA'][mm]['we_txn'] else "–"),
             (f"${fin['cafes']['NMWA'][mm]['we_tkt']:.2f}" if fin['cafes']['NMWA'][mm]['we_tkt'] else "–")] for mm in MONTHS]
    build_investor_table(doc, ["Period", "Studio: Txns/Day", "Studio: Avg Ticket", "NMWA: Txns/Day", "NMWA: Avg Ticket"], rows, col_widths=[Inches(1.1), Inches(1.4), Inches(1.4), Inches(1.35), Inches(1.35)], total_rows=[len(rows) - 1])
    add_caveat(doc, NARRATIVE["cav_2c"])

    # ---------------- 3. Sales patterns (NEW)
    add_heading(doc, "3. Sales Patterns & Staffing Alignment", level=1)
    cal = pat["attach_calibration"]
    add_para(doc, "Source: payment-level Square transactions (walk-in only: invoices and $0 test transactions excluded) joined to daily FOH labor hours "
                  "from the weekly pipeline. This section answers three questions the P&L cannot: when in the day and week the revenue lands, whether labor hours "
                  "are placed where the revenue is, and what the basket looks like. CORE labor hours only (admin + training excluded). " + NARRATIVE["src_3_coverage"],
             italic=True, size=9, color=COLOR_MUTED, after=6)

    # 3a daypart
    add_heading(doc, "3a. Daypart Curve: Where the Day's Revenue Lands", level=2)
    add_para(doc, NARRATIVE["insights_3a"], after=6)
    hdr = ["Daypart"] + [CAFE_LABEL[c] for c in CAFES] + ["Open Cafes"]
    rows = []
    for dp in DAYPARTS:
        r = [dp]
        for c in CAFES + ["open3"]:
            b = pat["open3"] if c == "open3" else pat["cafes"][c]
            r.append(pct_str(b["daypart"][dp]["share"]))
        rows.append(r)
    build_investor_table(doc, hdr, rows, col_widths=[Inches(1.8)] + [Inches(1.05)] * 5, key_rows=[1, 2])
    add_caveat(doc, NARRATIVE["cav_3a"])
    # avg ticket + attach by daypart, Open3
    add_heading(doc, "Avg ticket, attach and tip rate by daypart: Open Cafes", level=3)
    o3 = pat["open3"]
    rows = [[dp, f"${o3['daypart'][dp]['avg_ticket']:.2f}" if o3['daypart'][dp]['avg_ticket'] else "–",
             pct_str(o3["attach_by_daypart"][dp]), pct_str(o3["daypart"][dp]["tip_rate"]),
             pct_str(o3["daypart"][dp]["share"]), pct_str(o3["daypart"][dp]["share_prior"])] for dp in DAYPARTS]
    build_investor_table(doc, ["Daypart", "Avg Ticket", "Attach (proxy)", "Tip Rate", f"Share {MONTH}", f"Share {PM}"], rows,
                         col_widths=[Inches(1.8), Inches(1.0), Inches(1.15), Inches(1.0), Inches(1.0), Inches(1.0)], key_rows=[2, 3])
    add_caveat(doc, "Attach and ticket both peak mid-morning and lunch and trough in the 8–10a rush: the rush guest buys one coffee and goes. "
                    "That is normal and not a problem to solve; the opportunity is the 10a–2p window where the guest is already inclined to add food.")

    # 3b DOW + labor
    add_heading(doc, "3b. Day of Week: Revenue vs Labor Hours", level=2)
    add_para(doc, NARRATIVE["insights_3b"], after=6)
    for c in CAFES:
        b = pat["cafes"][c]
        add_heading(doc, f"{CAFE_LABEL[c]}", level=3)
        rows = []
        for d in DOW:
            if d not in b["dow"]:
                continue
            r = b["dow"][d]
            if r["days"] < 2 or r["txns"] < 10:      # skip stray single-day / test-transaction rows
                continue
            rows.append([d, fmt_money(r["net_per_day"]), f"{r['txns_per_day']:.0f}", f"${r['avg_ticket']:.2f}",
                         f"{r['labor_hours_per_day']:.1f}" if r.get("labor_hours_per_day") else "–",
                         f"${r['sales_per_labor_hour']:.0f}" if r.get("sales_per_labor_hour") else "–",
                         f"${r['cost_per_hour']:.0f}" if r.get("cost_per_hour") else "–",
                         pct_str(r["share"]), pct_str(r.get("labor_share")),
                         (f"+{r['alignment_gap']:.1f}" if (r.get("alignment_gap") or 0) > 0 else f"{r.get('alignment_gap', 0):.1f}") if r.get("alignment_gap") is not None else "–"])
        build_investor_table(doc, ["Day", "Sales/Day", "Txns/Day", "Avg Tkt", "Core Hrs/Day", "Sales / Hr", "$ / Hr", "Sales Share", "Labor Share", "Gap"], rows,
                             col_aligns=["left"] + ["right"] * 9,
                             col_widths=[Inches(0.5), Inches(0.8), Inches(0.65), Inches(0.65), Inches(0.8), Inches(0.75), Inches(0.6), Inches(0.75), Inches(0.75), Inches(0.55)])
    add_caveat(doc, "Gap = labor share of the week's hours minus sales share of the week's revenue. Positive = more labor than revenue would justify on that day; "
                    "negative = under-staffed relative to demand. A well-aligned schedule keeps every day within ±2 points. Sales / Labor Hr uses FOH hours from "
                    "Square timecards; the $60–80 range is where a 28–33% labor target lands at DC wage levels.")

    # 3c basket
    add_heading(doc, "3c. Basket: Ticket Size, Attach and Dining Mix", level=2)
    add_para(doc, NARRATIVE["insights_3c"], after=6)
    hdr = ["Metric"] + [CAFE_LABEL[c] for c in CAFES] + ["Open Cafes"]
    def prow(label, fn):
        return [label] + [fn(pat["cafes"][c]) for c in CAFES] + [fn(pat["open3"])]
    rows = [
        prow("Avg ticket (walk-in)", lambda b: f"${b['avg_ticket']:.2f}"),
        prow("Median ticket", lambda b: f"${b['median_ticket']:.2f}"),
        prow(f"Attach proxy (tickets ≥ ${cal['threshold']:.2f})", lambda b: pct_str(b["attach_proxy"])),
        prow("  prior month", lambda b: pct_str(b["attach_proxy_prior"])),
        prow("Tip rate", lambda b: pct_str(b["tip_rate"])),
        prow("Pickup share", lambda b: pct_str(b["dining"].get("PICKUP", {}).get("share"))),
        prow("  Pickup avg ticket", lambda b: f"${b['dining']['PICKUP']['avg_ticket']:.2f}" if "PICKUP" in b["dining"] else "–"),
        prow("  In-store avg ticket", lambda b: f"${b['dining']['IN_STORE']['avg_ticket']:.2f}" if "IN_STORE" in b["dining"] else "–"),
    ]
    build_investor_table(doc, hdr, rows, col_widths=[Inches(2.2)] + [Inches(0.95)] * 5, key_rows=[2, 5])
    add_heading(doc, "Ticket-size distribution: Open Cafes", level=3)
    rows = [[k, f"{v['txns']:,}", pct_str(v["share"])] for k, v in pat["open3"]["ticket_dist"].items()]
    build_investor_table(doc, ["Ticket", "Transactions", "Share"], rows, col_aligns=["left", "right", "right"], col_widths=[Inches(1.5), Inches(1.5), Inches(1.2)], key_rows=[1])
    add_caveat(doc, f"Attach proxy calibration: in April (the last export with full multi-item descriptions) {cal['april_multi_item_rate']}% of tickets had 2+ items; "
                    f"tickets ≥ ${cal['threshold']:.2f} matched that at {cal['april_rate_at_threshold']}%. The proxy is applied from July on, where descriptions are truncated to the first item. "
                    "The $5–8 band is the single-coffee ticket and is 45–50% of all transactions: the size of the attach opportunity.")

    # ---------------- 4. Items (from transactions)
    add_heading(doc, f"4. Item-Level Insights: {MONTH_LABEL}", level=1)
    add_para(doc, "Source: transaction lead item (first item on the ticket). Square exports since July truncate multi-item descriptions, so unit counts here "
                  "UNDER-count items in 2+ item baskets; the Square Item Sales CSV remains the source of truth for units. What this view adds that the CSV cannot: "
                  "which item anchors the purchase in each daypart.",
             italic=True, size=9, color=COLOR_MUTED, after=6)
    add_heading(doc, "4a. Lead item by daypart: Open Cafes", level=2)
    rows = []
    for dp in DAYPARTS[:5]:
        items = pat["open3"]["lead_item_by_daypart"].get(dp, [])
        rows.append([dp] + [f"{it['item']} ({it['txns']:,})" if i < len(items) else "" for i, it in enumerate(items[:4])] if items else [dp, "", "", "", ""])
    build_investor_table(doc, ["Daypart", "#1", "#2", "#3", "#4"], rows, col_aligns=["left"] * 5, col_widths=[Inches(1.6)] + [Inches(1.4)] * 4)
    add_heading(doc, "4b. Lead-item category share by daypart: Open Cafes", level=2)
    cats = ["coffee_bev", "food", "retail_coffee", "other"]
    rows = [[dp] + [pct_str(pat["open3"]["lead_category_by_daypart"].get(dp, {}).get(c)) for c in cats] for dp in DAYPARTS[:5]]
    build_investor_table(doc, ["Daypart", "Coffee / Bev", "Food", "Retail Bean", "Other"], rows, col_widths=[Inches(1.8)] + [Inches(1.2)] * 4, key_rows=[1])
    add_caveat(doc, "Food as the LEAD item is highest at lunch and mid-morning. Because only the first item is visible, a coffee-led ticket that also has a pastry shows as "
                    "'coffee' here: read this as 'what the guest came for', not a unit count.")
    add_heading(doc, "4c. Top 15 lead items: Open Cafes", level=2)
    rows = [[i + 1, it["item"], f"{it['txns']:,}"] for i, it in enumerate(pat["open3"]["top_lead_items"])]
    build_investor_table(doc, ["#", "Item", "Tickets led"], rows, col_aligns=["right", "left", "right"], col_widths=[Inches(0.45), Inches(3.8), Inches(1.4)])
    add_caveat(doc, NARRATIVE["cav_4"])

    # ---------------- 5. Discounts (hold)
    add_heading(doc, f"5. Discount Report: {MONTH_LABEL}", level=1)
    add_para(doc, "On hold per Ryan. Discounts as booked: " + ", ".join(f"{CAFE_LABEL[c]} {fmt_money(-F[c]['disc_ref'], False)}" for c in OPEN3) +
                  f"; open cafes {fmt_money(-O['disc_ref'], False)} / {fmt_pct(-O['disc_ref'], O['core'])} of open-cafe core sales. The transaction export does not carry discount names, so a by-type view still needs a Square Orders export.",
             italic=True, size=9, color=COLOR_MUTED, after=12)

    # ---------------- 6. Loyalty (from Square Loyalty API ledger: NEW source)
    add_heading(doc, f"6. Loyalty Report: {MONTH_LABEL}", level=1)
    add_para(doc, "NEW SOURCE. Built from the Square Loyalty API event ledger (every points-earning visit and reward redemption, "
                  "with account, cafe and timestamp), pulled by the Sunday data job. Replaces the dashboard screenshots. "
                  "Visit-frequency buckets are now fixed at 1 / 2 / 3–4 / 5–7 / 8+ every month. A 'visit' = one "
                  "ACCUMULATE_POINTS event; loyalty spend = points ÷ 7 (pre-tax). 'First-time' = account with no prior "
                  "event in the store (store starts Aug 1). NMWA is not "
                  "enrolled in the program.", italic=True, size=9, color=COLOR_MUTED, after=6)
    L, LP = loy["cafes"], loyp["cafes"]
    L3, LP3 = loy["open3"], loyp["open3"]
    add_heading(doc, "6a. Headline Insights", level=2)
    for lead, body in NARRATIVE["loyalty_bullets"]:
        add_bullet(doc, body, bold_lead=lead)

    add_heading(doc, f"6b. Loyalty Activity by Cafe: {MONTH_NAME} vs {PM_NAME}", level=2)
    def lrow(label, fn, fmt=lambda v: f"{v:,}" if isinstance(v, int) else (f"{v:.2f}" if isinstance(v, float) else "–")):
        cells = [label]
        for c in OPEN3:
            cells.append(f"{fmt(fn(L[c]))}  ({fmt(fn(LP[c]))})")
        cells.append(f"{fmt(fn(L3))}  ({fmt(fn(LP3))})")
        return cells
    money = lambda v: f"${v:,.0f}"
    rows = [
        lrow("Loyalty visits", lambda b: b["visits"]),
        lrow("Unique members visiting", lambda b: b["members"]),
        lrow("Avg visits / member", lambda b: b["avg_visits_per_member"]),
        lrow("First-time members (no prior event in ledger)", lambda b: b["first_time_members"]),
        lrow("Repeat members", lambda b: b["repeat_members"]),
        lrow("Loyalty share of walk-in tickets", lambda b: b["loyalty_share_of_tickets"], lambda v: pct_str(v)),
        lrow("Loyalty spend (pre-tax)", lambda b: b["loyalty_spend_pretax"], money),
        lrow("Avg spend / visit", lambda b: b["avg_spend_per_visit"], lambda v: f"${v:.2f}"),
        lrow("Avg spend / member / month", lambda b: b["avg_spend_per_member"], lambda v: f"${v:.2f}"),
        lrow("Rewards redeemed", lambda b: b["redemptions"]),
    ]
    build_investor_table(doc, [f"Metric  ({MONTH}  ({PM}))", "Downtown", "Studio", "1899 Penn", "Open Cafes"], rows,
                         col_widths=[Inches(2.3)] + [Inches(1.15)] * 4, key_rows=[0, 5])
    add_caveat(doc, NARRATIVE["cav_6b"])

    add_heading(doc, "6c. Loyalty Member Value: In Dollars", level=2)
    rows = []
    for c in OPEN3 + ["open3"]:
        bb = L3 if c == "open3" else L[c]
        mo = bb["avg_spend_per_member"] or 0
        rows.append([("Open Cafes" if c == "open3" else CAFE_LABEL[c]), f"{bb['avg_visits_per_member']:.2f}", f"${bb['avg_spend_per_visit']:.2f}",
                     f"${mo:.2f}", f"${mo * 12:,.0f}", f"${mo * 60:,.0f}"])
    build_investor_table(doc, ["Cafe", "Visits / mo", "$ / visit", "$ / member / mo", "Annualized", "5-yr value"], rows,
                         col_aligns=["left"] + ["right"] * 5, col_widths=[Inches(1.5), Inches(1.0), Inches(1.0), Inches(1.3), Inches(1.1), Inches(1.1)], total_rows=[3])
    add_caveat(doc, NARRATIVE["cav_6c"])

    add_heading(doc, f"6d. Visit-Frequency Distribution: {MONTH_NAME} (members by visits in month)", level=2)
    BK = ["1 visit", "2 visits", "3–4 visits", "5–7 visits", "8+ visits"]
    rows = []
    for k in BK:
        r = [k]
        for c in OPEN3 + ["open3"]:
            bb = L3 if c == "open3" else L[c]
            n = bb["buckets"][k]; r.append(f"{n:,}  ({pct_str(n / bb['members'] * 100, 0)})")
        rows.append(r)
    build_investor_table(doc, ["Bucket  (members  (share))", "Downtown", "Studio", "1899 Penn", "Open Cafes"], rows,
                         col_widths=[Inches(2.0)] + [Inches(1.2)] * 4, key_rows=[3, 4])
    add_caveat(doc, NARRATIVE["cav_6d"])

    # ---------------- 7. Benchmarks + actions (NEW)
    add_heading(doc, "7. Benchmarks & Prioritized Actions", level=1)
    add_para(doc, "NEW. Each cafe against typical ranges for independent specialty coffee in high-cost US metros. The ranges are directional operator "
                  "benchmarks, not audited statistics: they are useful for knowing which number to work on first, not for judging a single month.",
             italic=True, size=9, color=COLOR_MUTED, after=6)
    add_heading(doc, f"7a. Scorecard: {MONTH_LABEL}", level=2)
    def sc(label, key, fn, note):
        return [label, BENCH[key][0]] + [fn(c) for c in OPEN3] + [fn("open3")]
    def fin_pct(c, num, den):
        d = O if c == "open3" else F[c]
        return fmt_pct(d[num], d[den])
    def pat_v(c, fn):
        b = pat["open3"] if c == "open3" else pat["cafes"][c]
        return fn(b)
    rows = [
        sc("Prime cost % of core", "prime_pct", lambda c: fin_pct(c, "prime", "core"), ""),
        sc("Labor % of core", "labor_pct", lambda c: fin_pct(c, "labor", "core"), ""),
        sc("Coffee COGS % of coffee", "coffee_cogs_pct", lambda c: fin_pct(c, "ccogs", "coffee"), ""),
        sc("Food COGS % of food", "food_cogs_pct", lambda c: fin_pct(c, "fcogs", "food"), ""),
        sc("Sales per CORE labor hour (matched days)", "splh", lambda c: pat_v(c, lambda b: f"${b['labor']['sales_per_labor_hour']:.0f}" if b['labor']['sales_per_labor_hour'] else "–"), ""),
        sc("Loaded cost per core labor hour", "cost_hr", lambda c: pat_v(c, lambda b: f"${b['labor']['cost_per_hour']:.2f}" if b['labor'].get('cost_per_hour') else "–"), ""),
        sc("Transactions per labor hour", "tplh", lambda c: pat_v(c, lambda b: f"{b['labor']['txns_per_labor_hour']:.1f}" if b['labor']['txns_per_labor_hour'] else "–"), ""),
        sc("Avg ticket (walk-in)", "avg_ticket", lambda c: pat_v(c, lambda b: f"${b['avg_ticket']:.2f}"), ""),
        sc("Attach rate (proxy)", "attach", lambda c: pat_v(c, lambda b: pct_str(b["attach_proxy"])), ""),
        sc("7–10a share of sales", "morning_share", lambda c: pat_v(c, lambda b: pct_str(round((b['daypart']['Early (6-8a)']['share'] or 0) + (b['daypart']['Rush (8-10a)']['share'] or 0), 1))), ""),
        sc("Tip rate", "tip_rate", lambda c: pat_v(c, lambda b: pct_str(b["tip_rate"])), ""),
        sc("Pickup share", "pickup_share", lambda c: pat_v(c, lambda b: pct_str(b["dining"].get("PICKUP", {}).get("share"))), ""),
    ]
    build_investor_table(doc, ["Metric", "Typical range", "Downtown", "Studio", "1899 Penn", "Open Cafes"], rows,
                         col_aligns=["left", "left", "right", "right", "right", "right"],
                         col_widths=[Inches(1.9), Inches(1.0), Inches(0.95), Inches(0.95), Inches(0.95), Inches(0.95)], key_rows=[0, 1, 4])
    add_caveat(doc, NARRATIVE["cav_7a"] + " " + "Benchmark notes: " + "; ".join(f"{k.replace('_', ' ')}: {v[1]}" for k, v in list(BENCH.items())[:7]) + ".")

    add_heading(doc, "7b. Prioritized actions", level=2)
    add_para(doc, "Ranked by estimated impact against effort. Each is specific enough to be assigned and checked in the next weekly report.", italic=True, size=9, color=COLOR_MUTED, after=6)
    for i, (title, body, impact) in enumerate(NARRATIVE["actions"], 1):
        add_bullet(doc, f"{body}  [Est. impact: {impact}]", bold_lead=f"{i}. {title}")

    # ---------------- 8. Notes
    add_heading(doc, "8. Notes & Watch Items", level=1)
    add_heading(doc, "Data caveats", level=3)
    for b in NARRATIVE["data_caveats"]:
        add_bullet(doc, b)
    add_heading(doc, f"Watch items going into {NEXT_NAME}", level=3)
    for lead, body in NARRATIVE["watch"]:
        add_bullet(doc, body, bold_lead=lead)

    # ---------------- Appendices
    doc.add_paragraph().add_run().add_break()
    p = doc.add_paragraph(); r = p.add_run("LEADERSHIP TEAM ONLY: APPENDICES"); _set_run_font(r, size=12, bold=True, color=COLOR_MUTED); _set_para_spacing(p, before=10, after=6)
    S = fin["support"]
    add_heading(doc, f"A. Support Entities: {MONTH_LABEL}", level=2)
    rows = [["Revenue", fmt_money(S["Commissary"][m]["rev"]), "$0", fmt_money(S["Cafe Mgmt"][m]["rev"]), fmt_money(S["SRP"][m]["rev"]), fmt_money(S["Commissary"][m]["rev"] + S["Cafe Mgmt"][m]["rev"] + S["SRP"][m]["rev"])],
            ["COGS", fmt_money(S["Commissary"][m]["cogs"]), "$0", "$0", fmt_money(S["SRP"][m]["cogs"]), fmt_money(S["Commissary"][m]["cogs"] + S["SRP"][m]["cogs"])],
            ["Total Labor", fmt_money(S["Commissary"][m]["labor"]), fmt_money(S["Central"][m]["labor"]), "$0", fmt_money(S["SRP"][m]["labor"]), fmt_money(S["Commissary"][m]["labor"] + S["Central"][m]["labor"] + S["SRP"][m]["labor"])],
            ["Expenses", fmt_money(S["Commissary"][m]["opex"]), fmt_money(S["Central"][m]["opex"]), "$0", fmt_money(S["SRP"][m]["opex"]), fmt_money(S["Commissary"][m]["opex"] + S["Central"][m]["opex"] + S["SRP"][m]["opex"])],
            ["Net Income", fmt_money(S["Commissary"][m]["ni"]), fmt_money(S["Central"][m]["ni"]), fmt_money(S["Cafe Mgmt"][m]["ni"]), fmt_money(S["SRP"][m]["ni"]), fmt_money(sum(S[e][m]["ni"] for e in S))]]
    build_investor_table(doc, ["Metric", "Commissary", "Central Admin", "Cafe Mgmt", "SRP (Roasting)", "Support Total"], rows, col_widths=[Inches(1.5), Inches(1.15), Inches(1.2), Inches(1.05), Inches(1.25), Inches(1.15)], total_rows=[4])
    add_heading(doc, "A1. Support Entities: Net Income Trend", level=3)
    tm = MONTHS[-6:]
    rows = [[e] + [fmt_money(S[e][mm]["ni"]) for mm in tm] + [fmt_money(S[e][m]["ni"] - S[e][pm]["ni"])] for e in ["Commissary", "Central", "Cafe Mgmt", "SRP"]]
    build_investor_table(doc, ["Entity"] + tm + ["MoM Δ"], rows, col_widths=[Inches(1.35)] + [Inches(0.9)] * 7)
    add_caveat(doc, NARRATIVE["cav_A1"])

    add_heading(doc, f"B. Consolidated P&L: {MONTH_LABEL}", level=2)
    C = fin["consolidated"]
    tm = MONTHS[-6:]
    def crow(label, key):
        return [label] + [fmt_money(C[mm][key]) for mm in tm] + [delta_pct(C[m][key], C[pm][key])]
    rows = [crow("Total Core Location Sales", "tcls"), crow("Total COGS", "tcogs"), crow("Gross Profit", "gp"), crow("Total Labor", "labor"),
            crow("Total Expenses", "texp"), crow("Net Operating Income", "noi"), crow("Cafes: Net Income", "cafes_ni"), crow("TOTAL NET INCOME (all entities)", "total_ni")]
    build_investor_table(doc, ["Metric"] + tm + ["MoM Δ"], rows, col_widths=[Inches(2.1)] + [Inches(0.85)] * 6 + [Inches(0.8)], key_rows=[5, 6], total_rows=[7])
    add_caveat(doc, NARRATIVE["cav_B"])

    add_heading(doc, "C. Methodology & Data Sources", level=2)
    add_bullet(doc, f"Financials: Consolidated Model {MODEL_VER} → {os.path.basename(FIN_JSON)} (extract_fin.py: Jan–{MONTH} per-entity IS tabs, Consolidated, Projections).")
    add_bullet(doc, f"Sales patterns: _pipeline/shared/transactions (Square Transactions export, {MONTH_NAME} rows from the month file plus spillover in the neighbouring files) + weekly labor JSONs → analyze_patterns.py → {os.path.basename(PAT_JSON)}.")
    add_bullet(doc, "Report: build_monthly_report_v2.py reads both JSONs; narrative blocks live in NARRATIVE at the top of that file.")
    add_bullet(doc, "Definitions: Core Sales = Total Core Location Sales − Catering. Core COGS = Total COGS − Catering COGS. Prime = Core COGS + Total Labor. Open Cafes = Downtown + Studio + 1899.")
    add_bullet(doc, "Daypart boundaries: Early 6–8a, Rush 8–10a, Mid-morning 10a–12p, Lunch 12–2p, Afternoon 2–5p, Late 5p+. Alignment gap = labor-hour share − sales share by day of week.")

    _ensure_zoom_percent(doc)
    doc.save(OUT)
    print("Saved →", OUT)


if __name__ == "__main__":
    build()

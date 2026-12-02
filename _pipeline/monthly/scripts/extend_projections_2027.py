"""Extend "2026 Projections.xlsx" through 2027 (v1.13).

1. Fills 2026 Sales Actual (col J) on each cafe's 2026 tab from the sales store
   (walk-in net, invoices excluded) for days that are still blank, through the
   last full month in the store.
2. Adds a "<Cafe> 2027" tab per cafe with the same column layout as the 2026 tab:
   2026 base (actual, else projection) -> 2027 projection by day, labor projection,
   monthly summary and weekly performance blocks.

usage: python3 extend_projections_2027.py <workbook.xlsx> <actuals_through YYYY-MM-DD>
Re-running replaces the 2027 tabs. Inputs stay blue; pulls green; formulas black.
"""
import sys, os, csv, datetime, collections
from copy import copy
import openpyxl
from openpyxl.utils import get_column_letter as L

HERE = os.path.dirname(os.path.abspath(__file__))
TX = os.path.join(HERE, '..', '..', 'shared', 'transactions')
D = datetime.date
CAFES = ['Studio', 'Downtown', '1899', 'NMWA']
LAST26 = 370  # last data row on the 2026 tabs (Dec 31 2026)

# 2027 date -> 2026 base date, where the default (date - 364 days, same weekday) lands on the wrong kind of day
OVERRIDES = {
    D(2027, 1, 1): (D(2026, 1, 1), "New Year's Day (base: New Year's Day 2026)"),
    D(2027, 5, 24): (D(2026, 5, 18), "Base moved a week earlier (default base was Memorial Day 2026)"),
    D(2027, 5, 31): (D(2026, 5, 25), "Memorial Day (base: Memorial Day 2026)"),
    D(2027, 7, 2): (D(2026, 6, 26), "Base moved a week earlier (default base was the July 4 holiday 2026)"),
    D(2027, 7, 5): (D(2026, 7, 3), "July 4 observed (base: July 3 2026, holiday observed)"),
    D(2027, 11, 10): (D(2026, 11, 4), "Base moved a week earlier (default base was Veterans Day 2026)"),
    D(2027, 11, 11): (D(2026, 11, 11), "Veterans Day (base: Veterans Day 2026)"),
    D(2027, 12, 23): (D(2026, 12, 23), "Base: Dec 23 2026 (default base was Christmas Eve)"),
    D(2027, 12, 24): (D(2026, 12, 24), "Christmas Eve (base: Christmas Eve 2026)"),
    D(2027, 12, 25): (D(2026, 12, 25), "Christmas Day (base: Christmas Day 2026)"),
    D(2027, 12, 31): (D(2026, 12, 31), "New Year's Eve (base: New Year's Eve 2026)"),
}
HOLIDAY_NOTES = {
    D(2027, 1, 18): "MLK Day", D(2027, 2, 15): "Presidents Day", D(2027, 6, 18): "Juneteenth observed",
    D(2027, 6, 19): "Juneteenth", D(2027, 7, 4): "Independence Day", D(2027, 9, 6): "Labor Day",
    D(2027, 10, 11): "Indigenous Peoples Day", D(2027, 11, 25): "Thanksgiving", D(2027, 11, 26): "Day after Thanksgiving",
}
NMWA_CLOSED = {D(2027, 1, 1): "Closed, New Year's Day", D(2027, 11, 25): "Closed, Thanksgiving", D(2027, 12, 25): "Closed, Christmas Day"}


def store_actuals():
    act = collections.defaultdict(float); seen = set()
    for f in sorted(os.listdir(TX)):
        if not f.startswith('2026'): continue
        for r in csv.DictReader(open(os.path.join(TX, f), newline='', encoding='utf-8-sig')):
            if r['Event Type'] != 'Payment' or 'Invoice' in (r['Source'] or ''): continue
            k = (r.get('Transaction ID'), r.get('Payment ID'))
            if k in seen: continue
            seen.add(k)
            cafe = next((c for c in CAFES if c.lower() in r['Location'].lower()), None)
            if cafe: act[(cafe, r['Date'])] += float(str(r['Net Sales']).replace('$', '').replace(',', '') or 0)
    return act


def community_days(year):
    out = set()
    for m in range(1, 13):
        d = D(year, m, 1)
        suns = [d + datetime.timedelta(i) for i in range(31) if (d + datetime.timedelta(i)).month == m and (d + datetime.timedelta(i)).weekday() == 6]
        weds = [d + datetime.timedelta(i) for i in range(31) if (d + datetime.timedelta(i)).month == m and (d + datetime.timedelta(i)).weekday() == 2]
        out.add(suns[0]); out.add(weds[1])
    return out


def main(path, through):
    through = D.fromisoformat(through)
    wb = openpyxl.load_workbook(path)
    act = store_actuals()
    ref = wb['Studio 2026']
    st = lambda a: copy(ref[a]._style)
    S = dict(title=st('B1'), label=st('B2'), inp_pct=st('C2'), hdr=st('B5'), date=st('F6'), proj=st('G6'), pull=st('D6'),
             pct=st('K6'), note=st('I6'), sec=st('O5'), plain=st('P7'), money=st('Q7'), wk=st('N40'), txt=st('D2'))
    inp_money = copy(ref['C2']._style)

    # 1. fill 2026 actuals from the store
    filled = {}
    for cafe in CAFES:
        ws = wb[f'{cafe} 2026']; n = 0
        for r in range(6, LAST26 + 1):
            d = ws.cell(r, 6).value.date()
            if d > through or ws.cell(r, 10).value not in (None, ''): continue
            v = act.get((cafe, d.isoformat()))
            if v is None or (cafe in ('Downtown', '1899') and d.weekday() >= 5 and v < 150):
                continue  # closed-day noise such as an online gift card sale
            c = ws.cell(r, 10); c.value = round(v, 2); c._style = copy(ws['J6']._style) if ws['J6'].value is not None else S['pull']; n += 1
        filled[cafe] = n

    ratio_num = sum(v for (c, d), v in act.items() if c == '1899' and '2026-09-01' <= d <= '2026-11-30')
    ratio_den = sum(v for (c, d), v in act.items() if c == 'Downtown' and '2026-09-01' <= d <= '2026-11-30')
    ratio = round(ratio_num / ratio_den, 4)
    comm = community_days(2027)

    for cafe in CAFES:
        name = f'{cafe} 2027'
        if name in wb.sheetnames: del wb[name]
        src = wb[f'{cafe} 2026']
        ws = wb.create_sheet(name, index=wb.sheetnames.index(f'{cafe} 2026') + 1)
        for col, dim in src.column_dimensions.items():
            ws.column_dimensions[col].width = dim.width
        ws.column_dimensions['D'].width = 15; ws.column_dimensions['I'].width = 30; ws.column_dimensions['B'].width = 22
        ws.sheet_view.showGridLines = src.sheet_view.showGridLines
        q = f"'{cafe} 2026'"

        def put(a, v, style, fmt=None):
            c = ws[a]; c.value = v; c._style = copy(style)
            if fmt: c.number_format = fmt
            return c
        put('B1', f'{cafe}: 2027 Projections', S['title'])
        put('B3', 'Labor Target %:', S['label']); put('C3', src['C3'].value, S['inp_pct'])
        put('D3', '← target labor as % of projected sales', S['txt'])
        if cafe in ('Studio', 'Downtown'):
            put('B2', 'YoY Growth %:', S['label']); put('C2', 0.0 if cafe == 'Studio' else 0.05, S['inp_pct'])
            put('D2', '← growth on the 2026 base (2026 actual where closed, else 2026 projection); override any day in blue', S['txt'])
        elif cafe == '1899':
            put('B2', '1899 as % of Downtown:', S['label']); put('C2', ratio, S['inp_pct'])
            put('D2', "← each day = Downtown 2027 projection x this ratio (Sep to Nov 2026 actual); column D shows 1899's own 2026 for reference", S['txt'])
        else:
            put('B2', 'Regular day $:', S['label']); put('C2', 225, inp_money, '$#,##0')
            put('E2', 'Community Sun $:', S['label']); put('G2', 670, inp_money, '$#,##0')
            put('I2', 'Community Wed $:', S['label']); put('K2', 525, inp_money, '$#,##0')
            put('D3', '← labor target. Regular day = Oct to Nov 2026 average; community days = Aug to Nov 2026 averages (Sundays run higher than Wednesdays). '
                      'Open Thu to Sun plus community days (first Sunday, second Wednesday); closed Jan 1, Thanksgiving, Christmas', S['txt'])
        put('B4', 'Color protocol: BLUE = inputs and manual overrides, GREEN = pulled from the 2026 tab, BLACK = formulas. v1.14 (Dec 2 2026): 2027 added. '
                  'Base date is the same weekday 364 days earlier, moved for holidays (see notes).', S['txt'])
        heads = ['2026 Notes', '2026 Base Date', '2026 Net Sales', 'Wk', '2027 Date', '2027 Sales Proj', '2027 Labor Proj', '2027 Notes',
                 '2027 Sales Actual', '%', '2027 Labor Actual', '%']
        for i, h in enumerate(heads): put(f'{L(2 + i)}5', h, S['hdr'])
        notes26 = {src.cell(r, 6).value.date(): src.cell(r, 9).value for r in range(6, LAST26 + 1)}
        first_sun = D(2026, 12, 27)
        for i in range(365):
            d = D(2027, 1, 1) + datetime.timedelta(i); r = 6 + i
            base, why = OVERRIDES.get(d, (None, None))
            if base:
                c = put(f'C{r}', datetime.datetime(base.year, base.month, base.day), S['date']); c.font = copy(ref['C2'].font)
            else:
                put(f'C{r}', f'=F{r}-364', S['date']); base = d - datetime.timedelta(364)
            n26 = notes26.get(base)
            if n26: put(f'B{r}', str(n26)[:120], S['note'])
            m = f"MATCH(C{r},{q}!$F$6:$F${LAST26},0)"
            put(f'D{r}', f'=IFERROR(IF(INDEX({q}!$J$6:$J${LAST26},{m})="",INDEX({q}!$G$6:$G${LAST26},{m}),INDEX({q}!$J$6:$J${LAST26},{m})),"")', S['pull'])
            put(f'E{r}', (d - first_sun).days // 7 + 1, S['wk'])
            put(f'F{r}', datetime.datetime(d.year, d.month, d.day), S['date'])
            note = why or HOLIDAY_NOTES.get(d)
            if cafe in ('Studio', 'Downtown'):
                g = f'=IF(N(D{r})=0,"",D{r}*(1+$C$2))'
            elif cafe == '1899':
                g = f"=IF(N('Downtown 2027'!G{r})=0,\"\",'Downtown 2027'!G{r}*$C$2)"
            else:
                if d in NMWA_CLOSED: g = None; note = NMWA_CLOSED[d]
                elif d in comm: g = '=$G$2' if d.weekday() == 6 else '=$K$2'; note = 'Community day' + (f'. {note}' if note else '')
                elif d.weekday() in (3, 4, 5, 6): g = '=$C$2'
                else: g = None
            put(f'G{r}', g, S['proj'])
            put(f'H{r}', f'=IF(N(G{r})=0,"",G{r}*$C$3)', S['proj']); ws[f'H{r}'].font = copy(ref['K6'].font)
            if cafe != 'NMWA' or g and g.startswith('=$'):
                ws[f'G{r}'].font = copy(ref['K6'].font)  # formula, black
            if note: put(f'I{r}', note, S['note'])
            put(f'J{r}', None, S['pull']); put(f'L{r}', None, S['pull'])
            put(f'K{r}', f'=IFERROR(J{r}/G{r}-1,"--")', S['pct']); put(f'M{r}', f'=IFERROR(L{r}/H{r}-1,"--")', S['pct'])
        last = 370
        # monthly summary
        put('O5', f'Monthly Summary: {cafe}', S['sec'])
        for a in ('P5', 'Q5', 'R5', 'S5', 'T5'): put(a, None, S['sec'])
        for a, h in zip(('O6', 'P6', 'Q6', 'R6', 'S6', 'T6'), ('#', 'Month', '2026 Total', '2027 Proj', '% chg', 'Labor Proj')): put(a, h, S['hdr'])
        for mth in range(1, 13):
            r = 6 + mth
            lo26, hi26 = f'DATE(2026,{mth},1)', f'DATE(2026,{mth + 1},1)'; lo, hi = f'DATE(2027,{mth},1)', f'DATE(2027,{mth + 1},1)'
            put(f'O{r}', mth, S['plain']); put(f'P{r}', datetime.date(2027, mth, 1).strftime('%B'), S['plain'])
            put(f'Q{r}', f'=SUMIFS({q}!$J$6:$J${LAST26},{q}!$F$6:$F${LAST26},">="&{lo26},{q}!$F$6:$F${LAST26},"<"&{hi26})'
                         f'+SUMIFS({q}!$G$6:$G${LAST26},{q}!$F$6:$F${LAST26},">="&{lo26},{q}!$F$6:$F${LAST26},"<"&{hi26},{q}!$J$6:$J${LAST26},"=")', S['money'])
            put(f'R{r}', f'=SUMIFS($G$6:$G${last},$F$6:$F${last},">="&{lo},$F$6:$F${last},"<"&{hi})', S['money'])
            put(f'S{r}', f'=IFERROR(R{r}/Q{r}-1,"--")', S['pct'])
            put(f'T{r}', f'=SUMIFS($H$6:$H${last},$F$6:$F${last},">="&{lo},$F$6:$F${last},"<"&{hi})', S['money'])
        put('P19', 'TOTAL', S['label']); put('Q19', '=SUM(Q7:Q18)', S['money']); put('R19', '=SUM(R7:R18)', S['money'])
        put('S19', '=IFERROR(R19/Q19-1,"--")', S['pct']); put('T19', '=SUM(T7:T18)', S['money'])
        for a in ('Q19', 'R19', 'T19'): ws[a].font = copy(ref['B2'].font)
        # weekly performance
        put('O21', f'Weekly Performance: {cafe}', S['sec'])
        for a in ('P21', 'Q21', 'R21', 'S21', 'T21'): put(a, None, S['sec'])
        for a, h in zip(('N22', 'O22', 'P22', 'Q22', 'R22', 'T22'), ('Wk #', 'Week of', '2027 Proj', '2027 Actual', 'Var %', 'Labor Proj')): put(a, h, S['hdr'])
        for w in range(53):
            r = 23 + w; ds = first_sun + datetime.timedelta(7 * w)
            put(f'N{r}', w + 1, S['wk']); put(f'O{r}', datetime.datetime(ds.year, ds.month, ds.day), S['date'])
            rng = lambda col: f'=SUMIFS(${col}$6:${col}${last},$F$6:$F${last},">="&$O{r},$F$6:$F${last},"<"&$O{r}+7)'
            put(f'P{r}', rng('G'), S['money']); put(f'Q{r}', rng('J'), S['money'])
            put(f'R{r}', f'=IFERROR(Q{r}/P{r}-1,"--")', S['pct']); put(f'T{r}', rng('H'), S['money'])
        ws.freeze_panes = 'G6'
    wb.save(path)
    print('filled 2026 actuals:', filled, '| 1899/Downtown ratio', ratio)


if __name__ == '__main__':
    main(sys.argv[1], sys.argv[2])

#!/usr/bin/env python3
"""Projections v1.18 (Ryan 12/16/2026): planned 2027 closures with known dates.
usage: python3 projections_closures_2027.py <workbook.xlsx>
Sets 2027 Sales Proj (col G) to a blue 0 with a note on each listed day. Add a line to CLOSED when Ryan gives a date.
Closures without dates (other Studio event days, the upgrade week in Jan or Feb 2027) are not planned, on Ryan's instruction.
Safe to rerun."""
import sys,datetime,openpyxl
from openpyxl.styles import Font
D=datetime.date; BLUE=Font(color='0000FF'); TAG='v1.18'
CLOSED={'Studio':{D(2027,4,17):'closed for an event (Ryan 12/16/2026)'}}
def main(path):
    wb=openpyxl.load_workbook(path)
    for cafe,days in CLOSED.items():
        ws=wb[f'{cafe} 2027']; done=set()
        for r in range(6,371):
            d=ws.cell(r,6).value
            if not isinstance(d,datetime.datetime) or d.date() not in days: continue
            g=ws.cell(r,7); g.value=0; g.font=BLUE; note=str(ws.cell(r,9).value or '')
            if TAG not in note: ws.cell(r,9).value=(note+'. ' if note else '')+f'{TAG}: {days[d.date()]}'
            done.add(d.date()); print(cafe,d.date(),d.strftime('%a'),'row',r)
        assert done==set(days),(cafe,set(days)-done)
    wb.save(path)
if __name__=='__main__': main(sys.argv[1])

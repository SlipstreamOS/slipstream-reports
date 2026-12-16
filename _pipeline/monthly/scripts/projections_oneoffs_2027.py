#!/usr/bin/env python3
"""Projections v1.17 (Ryan 12/16/2026): take 2026 one-off days and holiday shifts out of the 2027 base.
usage: python3 projections_oneoffs_2027.py <workbook.xlsx> <recalculated copy of the same workbook.xlsx>
On 'Studio 2027' and 'Downtown 2027' (1899 follows Downtown) the 2026 Base Date (col C) is moved, as a blue manual date with a note, when:
  1. the default base day in 2026 was a one-off low: under 60% of the median of the same weekday in the three weeks either side,
     on a day that is not a holiday in either year (storm closures, the Studio closure in November, short days).
     December, Thanksgiving week and Downtown weekends are left alone;
  2. a holiday falls on a different weekday in 2027 (July 4 week, New Year's Eve week): explicit list below.
The replacement is the nearest same weekday in 2026 that is itself normal (75% to 135% of the median) and not a holiday.
Prints every change. Safe to rerun: rows already carrying a v1.17 note are skipped."""
import sys,datetime,statistics as st
import openpyxl
from openpyxl.styles import Font
D=datetime.date; BLUE=Font(color='0000FF'); TAG='v1.17'
EXPLICIT={   # 2027 date -> (2026 base date, reason)
 'Studio':{D(2027,7,3):(D(2026,6,27),'Saturday before July 4: normal Saturday (default base was July 4 2026)'),
           D(2027,7,4):(D(2026,7,4),'Independence Day (base: July 4 2026)'),
           D(2027,12,30):(D(2026,12,30),"Base Dec 30 2026 (default base was New Year's Eve)")},
 'Downtown':{D(2027,7,1):(D(2026,6,25),'Normal Thursday (default base was the day before the 2026 holiday)'),
             D(2027,7,2):(D(2026,7,2),'Day before the July 4 weekend (base: Thursday July 2 2026)'),
             D(2027,5,30):(D(2026,5,24),'Closed Sunday (default base was a one-off open Sunday in 2026)'),
             D(2027,12,30):(D(2026,12,30),"Base Dec 30 2026 (default base was New Year's Eve)")},
}
def main(path,recalc):
    wb=openpyxl.load_workbook(path); rv=openpyxl.load_workbook(recalc,data_only=True); log=[]
    for cafe in ('Studio','Downtown'):
        w6=rv[f'{cafe} 2026']; A={}; HOL=set()
        for r in range(6,371):
            d=w6.cell(r,6).value
            if not isinstance(d,datetime.datetime): continue
            a=w6.cell(r,10).value; p=w6.cell(r,7).value
            A[d.date()]=a if isinstance(a,(int,float)) else (p if isinstance(p,(int,float)) else None)
            if w6.cell(r,9).value and not str(w6.cell(r,9).value).startswith('v1.'): HOL.add(d.date())
        def med(b):
            nb=[A.get(b+datetime.timedelta(7*k)) for k in (-3,-2,-1,1,2,3)]; nb=[x for x in nb if x and x>0 and (b not in HOL)]
            nb=[A.get(b+datetime.timedelta(7*k)) for k in (-3,-2,-1,1,2,3) if (b+datetime.timedelta(7*k)) not in HOL]; nb=[x for x in nb if x and x>0]
            return st.median(nb) if nb else 0
        ws=wb[f'{cafe} 2027']; wr=rv[f'{cafe} 2027']
        for r in range(6,371):
            d7=ws.cell(r,6).value.date(); note7=str(ws.cell(r,9).value or '')
            if TAG in note7: continue
            new=None
            if d7 in EXPLICIT[cafe]: new,why=EXPLICIT[cafe][d7]
            else:
                b=wr.cell(r,3).value; base=b.date() if isinstance(b,datetime.datetime) else None
                if base is None or base in HOL or note7: continue
                if base.month==12 or D(2026,11,22)<=base<=D(2026,11,29): continue     # December is still a projection; Thanksgiving week is a real pattern
                if cafe=='Downtown' and base.weekday()>=5: continue                    # Downtown is closed on weekends
                m=med(base); bv=A.get(base) or 0
                if m>=300 and bv/m<0.6:
                    for k in (-1,1,-2,2,-3,3):
                        c=base+datetime.timedelta(7*k); cv=A.get(c) or 0
                        if c not in HOL and c.year==2026 and 0.75<=cv/m<=1.35: new=c; why=f'one-off low day in 2026 (${bv:,.0f} against a normal ${m:,.0f})'; break
            if new is None: continue
            old=wr.cell(r,4).value or 0; nv=A.get(new) or 0
            c=ws.cell(r,3); c.value=datetime.datetime(new.year,new.month,new.day); c.font=BLUE; c.number_format='m/d/yyyy'
            ws.cell(r,9).value=(note7+'. ' if note7 else '')+f'{TAG}: base {new.strftime("%b %-d %Y")}, {why}'
            log.append((cafe,str(d7),d7.strftime('%a'),str(new),round(old),round(nv),why))
    wb.save(path)
    for l in log: print(l)
    for cafe in ('Studio','Downtown'): print(cafe,'net base change',sum(l[5]-l[4] for l in log if l[0]==cafe))
if __name__=='__main__': main(sys.argv[1],sys.argv[2])

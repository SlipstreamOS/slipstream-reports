#!/usr/bin/env python3
"""Projections v1.15 (Ryan 12/15/2026): NMWA 2027 walk-in projection driven by museum visitor counts.
usage: python3 nmwa_visitor_projection.py <workbook.xlsx> <museum attendance.xlsx>
- Adds or replaces the tab "NMWA Visitors" (daily attendance since reopening, from the museum's file).
- On "NMWA 2027": columns V:Y (visitor base date, 2026 visitors on that date, 2027 visitor projection, $ per visitor)
  and an input table in AA:AC ($ per visitor by day type, from August to November 2026 actuals; visitor growth).
  2027 Sales Proj (col G) on open days becomes visitors x $ per visitor, falling back to the old flat day value when there is no visitor base.
Base year is 2026 (same weekday, 364 days earlier; community days map to the 2026 community day of the same month),
because 2025 was distorted by the government shutdown. Days after the last attendance date use 2025 until 2026 is in.
Inputs blue, pulls green, formulas black. Re-running replaces everything it wrote."""
import sys, datetime, collections
from copy import copy
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
D=datetime.date
BLUE=Font(color='0000FF'); GREEN=Font(color='008000'); BOLD=Font(bold=True)
def main(path,att):
    wb=openpyxl.load_workbook(path)
    src=openpyxl.load_workbook(att,data_only=True)['Daily Total Attendance']
    V=collections.OrderedDict()
    for d,n,note in src.iter_rows(min_row=2,values_only=True):
        if isinstance(d,datetime.datetime): V[d.date()]=(int(n or 0),note)
    last=max(V)
    if 'NMWA Visitors' in wb.sheetnames: del wb['NMWA Visitors']
    vs=wb.create_sheet('NMWA Visitors')
    vs['A1']='NMWA daily visitors since reopening (museum attendance file, through %s)'%last.strftime('%m/%d/%Y'); vs['A1'].font=BOLD
    vs['A2']='Source: Visitor Total Attendance Data Since Reopening.xlsx from the museum. Replace this tab by rerunning nmwa_visitor_projection.py with a newer file.'
    for c,h in zip('ABC',('Date','Visitors','Notes')): vs[f'{c}3']=h; vs[f'{c}3'].font=BOLD
    for i,(d,(n,note)) in enumerate(sorted(V.items()),start=4):
        vs.cell(i,1,datetime.datetime(d.year,d.month,d.day)).number_format='m/d/yyyy'; vs.cell(i,2,n); vs.cell(i,3,note)
        for c in (1,2,3): vs.cell(i,c).font=GREEN
    vs.column_dimensions['A'].width=12; vs.column_dimensions['B'].width=10; vs.column_dimensions['C'].width=28; vs.freeze_panes='A4'
    nrows=3+len(V); RNG=f"'NMWA Visitors'!$A$4:$B${nrows}"
    # $ per visitor by day type, August to November 2026 (cafe actuals / museum visitors on the same day)
    w6=wb['NMWA 2026']; S={}
    for r in range(6,371):
        d=w6.cell(r,6).value; a=w6.cell(r,10).value
        if isinstance(d,datetime.datetime) and isinstance(a,(int,float)) and a>=40: S[d.date()]=a
    agg=collections.defaultdict(lambda:[0,0.0,0])
    for d,a in S.items():
        if d not in V or V[d][0]<=0 or d<D(2026,8,1): continue
        kind=('Community Sunday' if d.weekday()==6 else 'Community Wednesday') if V[d][1] else {3:'Thursday',4:'Friday',5:'Saturday',6:'Sunday'}.get(d.weekday())
        if d<D(2026,7,1) or kind is None: continue
        agg[kind][0]+=V[d][0]; agg[kind][1]+=a; agg[kind][2]+=1
    com=collections.defaultdict(dict)   # 2026 community days by (month, weekday)
    for d,(n,note) in V.items():
        if d.year==2026 and note and 'ommunity' in str(note): com[d.month][d.weekday()]=d
    ws=wb['NMWA 2027']
    for rng in list(ws.merged_cells.ranges):
        if rng.min_col>=22: ws.unmerge_cells(str(rng))
    for row in ws.iter_rows(min_row=1,max_row=371,min_col=22,max_col=30):
        for c in row: c.value=None
    hdr=ws['G5']
    def H(ref,text):
        c=ws[ref]; c.value=text; c.font=copy(hdr.font); c.fill=copy(hdr.fill); c.alignment=copy(hdr.alignment); c.border=copy(hdr.border)
    ws['V1']='Visitor-based projection (v1.15, 12/15/2026)'; ws['V1'].font=BOLD
    ws['V2']='2027 Sales Proj = 2027 visitors x $ per visitor for the day type. Base year 2026 (2025 was distorted by the government shutdown).'
    ws['V3']='Visitor growth vs 2026:'; ws['Y3']=0.0; ws['Y3'].font=BLUE; ws['Y3'].number_format='0.0%'
    for ref,t in (('V5','Visitor Base Date'),('W5','Base Visitors'),('X5','2027 Visitor Proj'),('Y5','$ per Visitor'),('AA5','Day type'),('AB5','$ per visitor'),('AC5','Basis: Aug to Nov 2026')): H(ref,t)
    kinds=['Thursday','Friday','Saturday','Sunday','Community Sunday','Community Wednesday']
    for i,kd in enumerate(kinds,start=6):
        v,a,n=agg[kd]; ws[f'AA{i}']=kd; ws[f'AB{i}']=round(a/v,2) if v else None; ws[f'AB{i}'].font=BLUE; ws[f'AB{i}'].number_format='$0.00'
        ws[f'AC{i}']=f'{n} days, {v:,} visitors, ${a:,.0f} sales'
    ws['AA13']='2027 visitors on cafe days'; ws['AB13']='=SUMPRODUCT((N(+G6:G370)>0)*1,N(+X6:X370))'
    ws['AA13'].font=BOLD
    n_formula=0
    for r in range(6,371):
        f=ws.cell(r,6).value; d=f.date() if isinstance(f,datetime.datetime) else None
        g=ws.cell(r,7).value
        if d is None: continue
        note=str(ws.cell(r,9).value or '')
        base=None; bnote=None
        if 'ommunity' in note and d.weekday() in com.get(d.month,{}): base=com[d.month][d.weekday()]; bnote='2026 community day, same month'
        default=d-datetime.timedelta(364)
        if base is None and 'ommunity' not in note and default in V and V[default][1] and 'ommunity' in str(V[default][1]):
            base=default-datetime.timedelta(7); bnote='Base moved a week earlier (default base was a 2026 community day)'
        cbase=ws.cell(r,3).value
        if base is None and isinstance(cbase,datetime.datetime) and 'ommunity' not in note and V.get(cbase.date(),(0,None))[1]:
            base=cbase.date()-datetime.timedelta(7); bnote='Base moved a week earlier (holiday base was a 2026 community day)'
        if base is None and default>last: base=default-datetime.timedelta(364); bnote='2025 base: 2026 not in the attendance file yet'
        cV=ws.cell(r,22)
        if base is not None: cV.value=datetime.datetime(base.year,base.month,base.day); cV.font=BLUE; ws.cell(r,26).value=bnote
        else: cV.value=f'=C{r}'
        cV.number_format='m/d/yyyy'
        cW=ws.cell(r,23); cW.value=f'=IFERROR(VLOOKUP(V{r},{RNG},2,FALSE),"")'; cW.font=GREEN
        ws.cell(r,24).value=f'=IF(N(W{r})>0,W{r}*(1+$Y$3),"")'; ws.cell(r,24).number_format='0'
        if 'ommunity' in note: yf=f'=IF(WEEKDAY(F{r})=1,$AB$10,$AB$11)'
        else: yf=f'=CHOOSE(WEEKDAY(F{r}),$AB$9,$AB$6,$AB$6,$AB$6,$AB$6,$AB$7,$AB$8)'
        ws.cell(r,25).value=yf; ws.cell(r,25).number_format='$0.00'
        if g not in (None,''):
            old=str(g)[1:] if str(g).startswith('=') else str(g)
            if 'N(X' in old: old=old.split(',')[-1].rstrip(')')          # rerun: keep the original fallback
            ws.cell(r,7).value=f'=IF(N(X{r})>0,X{r}*Y{r},{old})'; n_formula+=1
    for col,wd in (('V',13),('W',11),('X',12),('Y',11),('Z',34),('AA',22),('AB',12),('AC',38)): ws.column_dimensions[col].width=wd
    ws['Z5']='Visitor base note'; ws['Z5'].font=BOLD
    wb.save(path); print('visitors',len(V),'through',last,'| sales formulas',n_formula,'|',{k:(round(a/v,2) if v else None,n) for k,(v,a,n) in agg.items()})
if __name__=='__main__': main(sys.argv[1],sys.argv[2])

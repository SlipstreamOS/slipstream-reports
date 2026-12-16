#!/usr/bin/env python3
"""Projections v1.16 (Ryan 12/15/2026): NMWA 2027 walk-in projection = museum visitors x conversion x average ticket + staff purchases.
usage: python3 nmwa_visitor_projection.py <workbook.xlsx> <museum attendance.xlsx>
- Adds or replaces the tab "NMWA Visitors" (daily attendance since reopening, from the museum's file).
- On "NMWA 2027": columns V:Y (visitor base date, 2026 visitors on that date, 2027 visitor projection, $ per visitor)
  and an input table in AA:AC ($ per visitor by day type, from August to November 2026 actuals; visitor growth).
  2027 Sales Proj (col G) on open days becomes visitors x $ per visitor, falling back to the old flat day value when there is no visitor base.
Base year is 2026 (same weekday, 364 days earlier; community days map to the 2026 community day of the same month),
because 2025 was distorted by the government shutdown. Days after the last attendance date use 2025 until 2026 is in.
Inputs blue, pulls green, formulas black. Re-running replaces everything it wrote."""
import sys, os, csv, json, datetime, collections, statistics
from copy import copy
import openpyxl
from openpyxl.styles import Font, PatternFill, Alignment
D=datetime.date
STORM=[(D(2026,1,22),D(2026,2,1)),(D(2026,2,22),D(2026,2,23))]   # 2026 winter storm days: visitor counts not representative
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
    # Conversion (the monthly report KPI): cafe transactions excluding NMWA staff, divided by museum guests on open days.
    # Basis: September to November 2026 (the months with staff purchase counts from Square discount names).
    TX=os.path.join(os.path.dirname(os.path.abspath(__file__)),'..','..','shared','transactions')
    day=collections.defaultdict(lambda:[set(),0.0])
    for f in sorted(os.listdir(TX)):
        if not f.startswith('2026'): continue
        for r in csv.DictReader(open(os.path.join(TX,f),newline='',encoding='utf-8-sig')):
            if r['Event Type']!='Payment' or 'Invoice' in (r['Source'] or '') or 'nmwa' not in r['Location'].lower(): continue
            d=datetime.date.fromisoformat(r['Date']); day[d][0].add(r.get('Transaction ID') or r.get('Payment ID')); day[d][1]+=float(str(r['Net Sales']).replace('$','').replace(',','') or 0)
    notes=json.load(open(os.path.join(os.path.dirname(os.path.abspath(__file__)),'..','..','..','NMWA Report','notes_2026-11.json')))['segments']
    staff_day={}   # staff transactions and sales per open day, by month
    for m in (9,10,11):
        od=[d for d in day if d.month==m and d in V and V[d][0]>0 and day[d][1]>=40]; sg=notes[f'2026-{m:02d}']
        staff_day[m]=(sg['staff_tx']/len(od),sg['staff_net']/len(od))
    agg=collections.defaultdict(lambda:[0,0.0,0.0,0])   # visitors, guest tx, guest sales, days
    for d,(txs,net) in day.items():
        if d.month not in staff_day or d not in V or V[d][0]<=0 or net<40: continue
        kind=('Community Sunday' if d.weekday()==6 else 'Community Wednesday') if V[d][1] else {3:'Thursday',4:'Friday',5:'Saturday',6:'Sunday'}.get(d.weekday())
        if kind is None: continue
        stx,snet=staff_day[d.month]; a=agg[kind]; a[0]+=V[d][0]; a[1]+=max(len(txs)-stx,0); a[2]+=max(net-snet,0); a[3]+=1
    staff_net_day=sum(notes[f'2026-{m:02d}']['staff_net'] for m in (9,10,11))/sum(a[3] for a in agg.values())
    com=collections.defaultdict(dict)   # 2026 community days by (month, weekday)
    for d,(n,note) in V.items():
        if d.year==2026 and note and 'ommunity' in str(note): com[d.month][d.weekday()]=d
    ws=wb['NMWA 2027']
    for row in ws.iter_rows(min_row=1,max_row=371,min_col=22,max_col=36):
        for c in row: c.value=None
    hdr=ws['G5']
    def H(ref,text):
        c=ws[ref]; c.value=text; c.font=copy(hdr.font); c.fill=copy(hdr.fill); c.alignment=copy(hdr.alignment); c.border=copy(hdr.border)
    ws['V1']='Visitor-based projection (v1.16, 12/15/2026)'; ws['V1'].font=BOLD
    ws['V2']='2027 Sales Proj = 2027 visitors x conversion x average ticket, plus NMWA staff purchases. Conversion is the monthly report KPI: cafe transactions excluding NMWA staff, divided by museum guests. Base year 2026 (2025 was distorted by the government shutdown).'
    ws['V3']='Visitor growth vs 2026:'; ws['Y3']=0.0; ws['Y3'].font=BLUE; ws['Y3'].number_format='0.0%'
    for ref,t in (('V5','Visitor Base Date'),('W5','Base Visitors'),('X5','2027 Visitor Proj'),('Y5','Conversion'),('Z5','Guest Transactions'),('AA5','Avg Ticket'),('AB5','Visitor base note'),
                  ('AD5','Day type'),('AE5','Conversion'),('AF5','Avg ticket'),('AG5','Basis: Sep to Nov 2026, NMWA staff excluded')): H(ref,t)
    kinds=['Thursday','Friday','Saturday','Sunday','Community Sunday','Community Wednesday']
    for i,kd in enumerate(kinds,start=6):
        v,t,a,n=agg[kd]; ws[f'AD{i}']=kd
        ws[f'AE{i}']=round(t/v,4) if v else None; ws[f'AE{i}'].font=BLUE; ws[f'AE{i}'].number_format='0.0%'
        ws[f'AF{i}']=round(a/t,2) if t else None; ws[f'AF{i}'].font=BLUE; ws[f'AF{i}'].number_format='$0.00'
        ws[f'AG{i}']=f'{n} days, {v:,} visitors, {t:,.0f} guest transactions, ${a:,.0f} guest sales'
    ws['AD13']='NMWA staff purchases per open day'; ws['AF13']=round(staff_net_day,0); ws['AF13'].font=BLUE; ws['AF13'].number_format='$0'
    ws['AG13']='Sep to Nov 2026: staff sales by Square discount name / open days. Staff are not in the visitor counts.'
    ws['AD15']='2027 visitors on cafe days'; ws['AE15']='=SUMPRODUCT((N(+G6:G370)>0)*1,N(+X6:X370))'; ws['AE15'].number_format='#,##0'
    ws['AD16']='2027 guest transactions'; ws['AE16']='=SUMPRODUCT((N(+G6:G370)>0)*1,N(+Z6:Z370))'; ws['AE16'].number_format='#,##0'
    ws['AD17']='2027 conversion'; ws['AE17']='=IFERROR(AE16/AE15,"")'; ws['AE17'].number_format='0.0%'
    for r_ in (13,15,16,17): ws[f'AD{r_}'].font=BOLD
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
        if base is None and default>last:
            if isinstance(cbase,datetime.datetime) and (cbase.month,cbase.day)==(d.month,d.day): base=D(2025,d.month,d.day); bnote='2025 base, same holiday date: 2026 not in the attendance file yet'
            else: base=default-datetime.timedelta(364); bnote='2025 base: 2026 not in the attendance file yet'
        storm_val=None
        eff=base or (cbase.date() if isinstance(cbase,datetime.datetime) else default)
        if 'ommunity' not in note and any(a_<=eff<=b_ for a_,b_ in STORM):
            nb=[V[eff+datetime.timedelta(7*k)][0] for k in (-4,-3,-2,-1,1,2,3,4) if (eff+datetime.timedelta(7*k)) in V and not V[eff+datetime.timedelta(7*k)][1]
                and V[eff+datetime.timedelta(7*k)][0]>0 and not any(a_<=eff+datetime.timedelta(7*k)<=b_ for a_,b_ in STORM)]
            if nb: storm_val=round(statistics.median(nb)); bnote=f'Storm period in 2026 ({V.get(eff,(0,))[0]} visitors on {eff.strftime("%b %-d")}): median of the same weekday in the weeks around it'
        cV=ws.cell(r,22)
        if base is not None: cV.value=datetime.datetime(base.year,base.month,base.day); cV.font=BLUE; ws.cell(r,28).value=bnote
        else: cV.value=f'=C{r}'; cV.font=Font(color='000000')
        cV.number_format='m/d/yyyy'
        cW=ws.cell(r,23); cW.value=f'=IFERROR(VLOOKUP(V{r},{RNG},2,FALSE),"")'; cW.font=GREEN
        if storm_val is not None: cW.value=storm_val; cW.font=BLUE; ws.cell(r,28).value=bnote
        ws.cell(r,24).value=f'=IF(N(W{r})>0,W{r}*(1+$Y$3),"")'; ws.cell(r,24).number_format='0'
        if 'ommunity' in note: yf,tf=f'=IF(WEEKDAY(F{r})=1,$AE$10,$AE$11)',f'=IF(WEEKDAY(F{r})=1,$AF$10,$AF$11)'
        else: yf,tf=f'=CHOOSE(WEEKDAY(F{r}),$AE$9,$AE$6,$AE$6,$AE$6,$AE$6,$AE$7,$AE$8)',f'=CHOOSE(WEEKDAY(F{r}),$AF$9,$AF$6,$AF$6,$AF$6,$AF$6,$AF$7,$AF$8)'
        ws.cell(r,25).value=yf; ws.cell(r,25).number_format='0.0%'
        ws.cell(r,26).value=f'=IF(N(X{r})>0,X{r}*Y{r},"")'; ws.cell(r,26).number_format='0'
        ws.cell(r,27).value=tf; ws.cell(r,27).number_format='$0.00'
        if g not in (None,''):
            old=str(g)[1:] if str(g).startswith('=') else str(g)
            if 'N(X' in old: old=old.split(',')[-1].rstrip(')')          # rerun: keep the original flat-day fallback
            ws.cell(r,7).value=f'=IF(N(X{r})>0,Z{r}*AA{r}+$AF$13,{old})'; n_formula+=1
    for col,wd in (('V',13),('W',11),('X',12),('Y',11),('Z',12),('AA',10),('AB',34),('AC',3),('AD',32),('AE',12),('AF',11),('AG',60)): ws.column_dimensions[col].width=wd
    wb.save(path); print('visitors',len(V),'through',last,'| sales formulas',n_formula,'| staff $/open day',round(staff_net_day,1))
    for k in kinds: v,t,a,n=agg[k]; print('  ',k,n,'days conv',round(100*t/v,1),'% ticket',round(a/t,2))
if __name__=='__main__': main(sys.argv[1],sys.argv[2])

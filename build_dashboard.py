import pandas as pd, sys
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.worksheet.properties import PageSetupProperties
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
h=pd.read_csv('OP_by_hospital_2026.csv',thousands=',',encoding='utf-8-sig'); s=pd.read_csv('OP_by_speciality_2026.csv',thousands=',',encoding='utf-8-sig')
for d in (h,s):
    d['dt']=pd.to_datetime(d.ArchiveDate,format='%d/%m/%Y'); d['key']=d.dt.dt.strftime('%Y-%m')
    assert not d.iloc[:,2].str.contains(r'[*?~]').any()
months=sorted(h.key.unique()); hosp=sorted(h.HospitalName.unique()); spec=sorted(s.Speciality.unique())
NAVY='1F4E78'; LIGHT='EAF1F8'; wb=Workbook()
D=wb.active; D.title='Dashboard'
def dump(name,df,col):
    ws=wb.create_sheet(name); ws.append(['Month','Snapshot date','Population',col,'0-6 mo','6-12 mo','12-18 mo','18 mo +','Total'])
    for c in ws[1]: c.font=Font(bold=True,color='FFFFFF'); c.fill=PatternFill('solid',fgColor=NAVY)
    df=df.sort_values(['dt','Adult_Child',col])
    for r in df.itertuples(index=False):
        ws.append([r.key,r.dt.date(),r.Adult_Child,getattr(r,col),r[3],r[4],r[5],r[6],r[7]])
    for row in ws.iter_rows(min_row=2):
        row[1].number_format='dd mmm yyyy'
        for c in row[4:]: c.number_format='#,##0'
    for c,w in zip('ABCDEFGHI',[10,13,11,44,10,10,10,10,10]): ws.column_dimensions[c].width=w
    ws.freeze_panes='A2'; return len(df)+1
nh=dump('Data_Hospital',h.rename(columns={'HospitalName':'Hospital'}),'Hospital')
ns=dump('Data_Specialty',s.rename(columns={'Speciality':'Specialty'}),'Specialty')
L=wb.create_sheet('Lists')
L['A1']='Months'; L['B1']='Hospitals'; L['C1']='Specialties'; L['D1']='Population'
for i,m in enumerate(months): L.cell(2+i,1,m)
L['B2']='All hospitals'; L['C2']='All specialties'
for i,x in enumerate(hosp): L.cell(3+i,2,x)
for i,x in enumerate(spec): L.cell(3+i,3,x)
L['D2']='Adult'; L['D3']='Child'
L.sheet_state='visible'
for c,w in zip('ABCD',[10,44,34,12]): L.column_dimensions[c].width=w
# Calc
C=wb.create_sheet('Calc')
C.append(['Month','Hospital total','Hospital 12+','Hospital share','Specialty total','Specialty 12+','Specialty share'])
for c in C[1]: c.font=Font(bold=True)
H=lambda col,r: f"SUMIFS(Data_Hospital!${col}$2:${col}${nh},Data_Hospital!$A$2:$A${nh},$A{r},Data_Hospital!$C$2:$C${nh},Dashboard!$C$6,Data_Hospital!$D$2:$D${nh},Dashboard!$K$7)"
S=lambda col,r: f"SUMIFS(Data_Specialty!${col}$2:${col}${ns},Data_Specialty!$A$2:$A${ns},$A{r},Data_Specialty!$C$2:$C${ns},Dashboard!$C$6,Data_Specialty!$D$2:$D${ns},Dashboard!$K$8)"
for i,m in enumerate(months):
    r=2+i; C.cell(r,1,m)
    C.cell(r,2,'='+H('I',r)); C.cell(r,3,'='+H('G',r)+'+'+H('H',r)); C.cell(r,4,f'=IF(B{r}=0,NA(),C{r}/B{r})')
    C.cell(r,5,'='+S('I',r)); C.cell(r,6,'='+S('G',r)+'+'+S('H',r)); C.cell(r,7,f'=IF(E{r}=0,NA(),F{r}/E{r})')
    for c in (4,7): C.cell(r,c).number_format='0.0%'
    for c in (2,3,5,6): C.cell(r,c).number_format='#,##0'
for c in 'ABCDEFG': C.column_dimensions[c].width=15
# Dashboard
D.sheet_view.showGridLines=False; D.sheet_properties.pageSetUpPr=PageSetupProperties(fitToPage=True)
for c,w in zip('ABCDEFGHIJ',[2,24,22,3,22,22,3,22,22,3]): D.column_dimensions[c].width=w
D.column_dimensions['K'].width=16; D.column_dimensions['K'].hidden=True
D.merge_cells('B1:I1'); D['B1']='Ireland outpatient waiting lists, 2026'; D['B1'].font=Font(bold=True,size=20,color=NAVY)
D.merge_cells('B2:I2'); D['B2']='Independent portfolio exercise on public NTPF Open Data (month-end snapshots, Jan to Oct 2026). Pick values in the yellow cells.'; D['B2'].font=Font(italic=True,color='555555')
inp=PatternFill('solid',fgColor='FFF2CC'); thin=Side(style='thin',color='999999'); box=Border(left=thin,right=thin,top=thin,bottom=thin)
labels=[(4,'Month'),(5,'(blank)'),(6,'Population'),(7,'Hospital'),(8,'Specialty')]
for r,t in [(4,'Month'),(6,'Population'),(7,'Hospital'),(8,'Specialty')]:
    D.cell(r,2,t).font=Font(bold=True)
D['C4']=months[-1]; D['C6']='Adult'; D['C7']='All hospitals'; D['C8']='All specialties'
# keep input in C; Month in C4, but formulas reference C6 for population -> reorder: month C4, population C6
for r in (4,6,7,8):
    D.merge_cells(start_row=r,start_column=3,end_row=r,end_column=5)
    for c in (3,4,5): D.cell(r,c).fill=inp; D.cell(r,c).border=box
D['K7']='=IF(C7="All hospitals","*",C7)'; D['K8']='=IF(C8="All specialties","*",C8)'
D['K6']='helper (criteria)'; D['K6'].font=Font(color='999999',size=8); D['K7'].font=Font(color='999999',size=8); D['K8'].font=Font(color='999999',size=8)
v1=DataValidation(type='list',formula1=f'=Lists!$A$2:$A${1+len(months)}',allow_blank=False); v2=DataValidation(type='list',formula1='=Lists!$D$2:$D$3',allow_blank=False)
v3=DataValidation(type='list',formula1=f'=Lists!$B$2:$B${2+len(hosp)}',allow_blank=False); v4=DataValidation(type='list',formula1=f'=Lists!$C$2:$C${2+len(spec)}',allow_blank=False)
for v,cell in ((v1,'C4'),(v2,'C6'),(v3,'C7'),(v4,'C8')): D.add_data_validation(v); v.add(cell)
def card(col,row,title,formula,fmt,note=None):
    D.merge_cells(start_row=row,start_column=col,end_row=row,end_column=col+1)
    D.merge_cells(start_row=row+1,start_column=col,end_row=row+1,end_column=col+1)
    t=D.cell(row,col,title); t.font=Font(size=9,color='FFFFFF',bold=True)
    for c in (col,col+1): D.cell(row,c).fill=PatternFill('solid',fgColor=NAVY); D.cell(row+1,c).fill=PatternFill('solid',fgColor=LIGHT)
    v=D.cell(row+1,col,formula); v.number_format=fmt; v.font=Font(size=18,bold=True,color=NAVY); v.alignment=Alignment(horizontal='left')
    D.row_dimensions[row+1].height=30
# panel headings
D['B10']='=C7'; D['B10'].font=Font(bold=True,size=13,color=NAVY); D['B10']='="Hospital view: "&C7&" ("&C6&")"'
D['B15']='="Specialty view: "&C8&" ("&C6&")"'; D['B15'].font=Font(bold=True,size=13,color=NAVY)
m='MATCH($C$4,Calc!$A$2:$A$11,0)'
def kp(row,tot,twelve,shr,tail):
    card(2,row,'People waiting',f'=INDEX(Calc!${tot}$2:${tot}$11,{m})','#,##0')
    card(5,row,'Waiting 12+ months',f'=INDEX(Calc!${twelve}$2:${twelve}$11,{m})','#,##0')
    card(8,row,'Share waiting 12+ months',f'=IFERROR(INDEX(Calc!${shr}$2:${shr}$11,{m}),"no data")','0.0%')
kp(11,'B','C','D',0); kp(16,'E','F','G',0)
# change vs previous month
D['B13']=f'=IF({m}=1,"Change vs previous month: n/a (first month)","Change in share vs previous month: "&TEXT((INDEX(Calc!$D$2:$D$11,{m})-INDEX(Calc!$D$2:$D$11,{m}-1))*100,"+0.0;-0.0")&" points")'
D['B18']=f'=IF({m}=1,"Change vs previous month: n/a (first month)","Change in share vs previous month: "&TEXT((INDEX(Calc!$G$2:$G$11,{m})-INDEX(Calc!$G$2:$G$11,{m}-1))*100,"+0.0;-0.0")&" points")'
for c in ('B13','B18'): D[c].font=Font(italic=True,color='444444')
# errors if NA -> wrap
D['B13']='=IFERROR('+D['B13'].value[1:]+',"Change vs previous month: n/a")'; D['B18']='=IFERROR('+D['B18'].value[1:]+',"Change vs previous month: n/a")'
# charts
ch=LineChart(); ch.title='Share waiting 12+ months, by month'; ch.height=7.5; ch.width=13
ch.add_data(Reference(C,min_col=4,min_row=1,max_row=11),titles_from_data=True); ch.add_data(Reference(C,min_col=7,min_row=1,max_row=11),titles_from_data=True)
ch.set_categories(Reference(C,min_col=1,min_row=2,max_row=11)); ch.y_axis.number_format='0%'; ch.y_axis.scaling.min=0; ch.x_axis.delete=False; ch.y_axis.delete=False
ch.series[0].tx=None
from openpyxl.chart.series import SeriesLabel
ch.series[0].tx=SeriesLabel(v='Selected hospital'); ch.series[1].tx=SeriesLabel(v='Selected specialty'); ch.legend.position='b'
ch.series[0].graphicalProperties.line.solidFill='1F4E78'; ch.series[0].graphicalProperties.line.width=28000
ch.series[1].graphicalProperties.line.solidFill='E07B00'; ch.series[1].graphicalProperties.line.dashStyle='dash'; ch.series[1].graphicalProperties.line.width=28000
for _s in ch.series: _s.smooth=False
D.add_chart(ch,'B21')
# band bar for selected month
B=wb['Calc']; B['I1']='Band'; B['J1']='Hospital'; B['K1']='Specialty'
bands=[('0-6 mo','E'),('6-12 mo','F'),('12-18 mo','G'),('18 mo +','H')]
for i,(nm,col) in enumerate(bands):
    r=2+i; B.cell(r,9,nm)
    B.cell(r,10,f"=SUMIFS(Data_Hospital!${col}$2:${col}${nh},Data_Hospital!$A$2:$A${nh},Dashboard!$C$4,Data_Hospital!$C$2:$C${nh},Dashboard!$C$6,Data_Hospital!$D$2:$D${nh},Dashboard!$K$7)")
    B.cell(r,11,f"=SUMIFS(Data_Specialty!${col}$2:${col}${ns},Data_Specialty!$A$2:$A${ns},Dashboard!$C$4,Data_Specialty!$C$2:$C${ns},Dashboard!$C$6,Data_Specialty!$D$2:$D${ns},Dashboard!$K$8)")
bc=BarChart(); bc.type='col'; bc.title='People by waiting band, selected month'; bc.height=7.5; bc.width=13
bc.add_data(Reference(B,min_col=10,min_row=1,max_row=5),titles_from_data=True); bc.add_data(Reference(B,min_col=11,min_row=1,max_row=5),titles_from_data=True)
bc.set_categories(Reference(B,min_col=9,min_row=2,max_row=5)); bc.series[0].tx=SeriesLabel(v='Selected hospital'); bc.series[1].tx=SeriesLabel(v='Selected specialty'); bc.legend.position='b'
bc.x_axis.delete=False; bc.y_axis.delete=False; bc.y_axis.number_format='#,##0'
bc.series[0].graphicalProperties.solidFill='1F4E78'; bc.series[1].graphicalProperties.solidFill='8FB4D9'
D.add_chart(bc,'F21')
D['B37']='Notes'; D['B37'].font=Font(bold=True)
notes=['Source: NTPF Open Data, OP Waiting List by Hospital 2026 and by Speciality 2026 (https://www.ntpf.ie/waiting-list-data/open-data/). Numbers unchanged from the CSVs.',
'The hospital and specialty files are separate tables: the data has no hospital-by-specialty breakdown, so the two views are independent. There is no hospital-group field in the data.',
'NTPF groups lists under 20 people as "Small Volume Specialties" and these stay rolled up. Counts are people on lists, not treated or removed, so the data cannot explain why a share changes.',
'Shares on small lists swing widely; read small hospitals with care. A blank or zero total shows as "no data".',
'Works with formulas and drop-downs only (SUMIFS, INDEX, MATCH). No macros.']
for i,t in enumerate(notes):
    D.merge_cells(start_row=38+i,start_column=2,end_row=38+i,end_column=9); D.cell(38+i,2,t).alignment=Alignment(wrap_text=True,vertical='top'); D.row_dimensions[38+i].height=30
# checklist
K=wb.create_sheet('Checklist',1)
rows=[('Walkthrough and data-quality checklist',''),('1','Source CSVs downloaded from the NTPF Open Data page; thousands separators ("28,044") removed, numbers read as integers.'),
('2','Dashboard formulas read Data_Hospital and Data_Specialty with SUMIFS on month, population and name. "All" uses a wildcard criterion.'),
('3','Share 12+ months = (12-18 months + 18 months+) / total waiting.'),
('4','Bands add up to Total within 1 person on every adult row; one child row (Tipperary University Hospital, May) is off by 2.'),
('5','No duplicate (month, population, hospital) rows. The January specialty file repeats 28 specialty names (cause not stated); sums still reconcile to the hospital file.'),
('6','Hospital and specialty file totals agree within 4 people per month (adults).'),
('7','Small Volume Specialties stay rolled up as published.'),
('8','Counts are lists, not activity. No cause or trend beyond the numbers is claimed.')]
for r in rows: K.append(list(r))
K['A1'].font=Font(bold=True,size=14); K.column_dimensions['A'].width=6; K.column_dimensions['B'].width=130
for row in K.iter_rows():
    for x in row: x.alignment=Alignment(wrap_text=True,vertical='top')
D.page_setup.orientation='portrait'; D.page_setup.fitToWidth=1; D.page_setup.fitToHeight=1; D.sheet_properties.pageSetUpPr.fitToPage=True
out=sys.argv[1] if len(sys.argv)>1 else 'NTPF_Interactive_Dashboard.xlsx'
if len(sys.argv)>2:
    D['C4'],D['C6'],D['C7'],D['C8']=sys.argv[2:6]
wb.save(out)

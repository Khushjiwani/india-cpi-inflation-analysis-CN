import pandas as pd, numpy as np, datetime as dt
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter as L
from openpyxl.chart import LineChart, BarChart, Reference
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.comments import Comment

import os
ROOT=os.path.dirname(os.path.dirname(os.path.abspath(__file__)))
SRC=os.path.join(ROOT,'data','raw','All_India_CPI_Index_Jan2013_May2023.csv')
d=pd.read_csv(SRC,dtype=str,keep_default_na=False)
cats=list(d.columns[3:]); NC=len(cats)   # 27
MONTHS=['January','February','March','April','May','June','July','August','September','October','November','December']
N0=len(d)
recs=[]
for i in range(N0):
    m=d.iloc[i,2].strip(); m='March' if m=='Marcrh' else m
    recs.append(dict(src=i,sector=d.iloc[i,0],year=int(d.iloc[i,1]),month=m))
    if i+1<N0 and d.iloc[i,0]=='Rural+Urban' and int(d.iloc[i,1])==2019 and m=='March':
        for sc in ['Rural','Urban','Rural+Urban']:
            recs.append(dict(src=None,sector=sc,year=2019,month='April'))
N=len(recs); LAST=N+1

F='Arial'
f_norm=Font(name=F,size=10); f_b=Font(name=F,size=10,bold=True)
f_h=Font(name=F,size=10,bold=True,color='FFFFFF'); f_t=Font(name=F,size=16,bold=True,color='1F3864')
f_in=Font(name=F,size=10,color='0000FF'); f_link=Font(name=F,size=10,color='008000')
fill_h=PatternFill('solid',fgColor='1F3864'); fill_y=PatternFill('solid',fgColor='FFFF00')
fill_g=PatternFill('solid',fgColor='E2EFDA'); fill_b=PatternFill('solid',fgColor='DDEBF7'); fill_o=PatternFill('solid',fgColor='FCE4D6')
thin=Side(style='thin',color='BFBFBF'); box=Border(left=thin,right=thin,top=thin,bottom=thin)
PCT='0.00%'; IDX='0.0'; DATEF='mmm-yy'

wb=Workbook()
def sheet(name,tab=None):
    ws=wb.create_sheet(name); 
    if tab: ws.sheet_properties.tabColor=tab
    ws.sheet_view.showGridLines=False
    return ws
def hdr(ws,row,col,vals,fill=fill_h,font=f_h,wrap=True):
    for i,v in enumerate(vals):
        c=ws.cell(row,col+i,v); c.font=font; c.fill=fill; c.border=box
        c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=wrap)
def put(ws,ref,v,font=f_norm,fmt=None,fill=None,border=True,bold=False,align=None):
    c=ws[ref]; c.value=v; c.font=f_b if bold else font
    if fmt: c.number_format=fmt
    if fill: c.fill=fill
    if border: c.border=box
    if align: c.alignment=Alignment(horizontal=align,vertical='center',wrap_text=True)
    return c
def title(ws,text,sub=None):
    ws['A1']=text; ws['A1'].font=f_t
    if sub: ws['A2']=sub; ws['A2'].font=Font(name=F,size=10,italic=True,color='595959')

wb.remove(wb.active)
S=sheet('Summary','1F3864')

# ---------------- Raw Data ----------------
R=sheet('Raw Data','7F7F7F'); R.sheet_view.showGridLines=True
hdr(R,1,1,list(d.columns))
for i,row in d.iterrows():
    for j,v in enumerate(row):
        c=R.cell(i+2,j+1)
        if j in (0,2): c.value=v
        elif j==1: c.value=int(v)
        else:
            try: c.value=float(v)
            except: c.value=v   # 'NA' or '-' kept as-is
        c.font=f_norm
R.freeze_panes='D2'; R.column_dimensions['A'].width=13
for j in range(2,NC+4): R.column_dimensions[L(j)].width=14
R.row_dimensions[1].height=55

# ---------------- Clean Data ----------------
C=sheet('Clean Data','548235'); C.sheet_view.showGridLines=True
hdr(C,1,1,['Sector','Year','Month','Date','Key']+cats)
CF=6   # first category column (F)
CL=CF+NC-1  # last cat col
sect=[x['sector'] for x in recs]
def rawnum(i,j):
    if recs[i]['src'] is None: return None
    try: return float(d.iloc[recs[i]['src'],3+j])
    except: return None
imputed=[]; blank_rural_housing=0; missing_rows=0
hidx=cats.index('Housing')
for i in range(N):
    r=i+2; rc=recs[i]; sr=None if rc['src'] is None else rc['src']+2
    if sr is None:
        missing_rows+=1
        for col,val in ((1,rc['sector']),(2,rc['year']),(3,rc['month'])):
            c=C.cell(r,col,val); c.fill=fill_y
    else:
        C.cell(r,1,f"='Raw Data'!A{sr}"); C.cell(r,2,f"='Raw Data'!B{sr}")
        C.cell(r,3,f"=IF(TRIM('Raw Data'!C{sr})=\"Marcrh\",\"March\",TRIM('Raw Data'!C{sr}))")
    C.cell(r,4,f'=DATE(B{r},MATCH(C{r},{{"January","February","March","April","May","June","July","August","September","October","November","December"}},0),1)').number_format=DATEF
    C.cell(r,5,f'=A{r}&"|"&D{r}')
    for j in range(NC):
        col=CF+j; v=rawnum(i,j); cell=C.cell(r,col)
        if sect[i]=='Rural' and j==hidx:
            blank_rural_housing+=1; continue
        if v is not None:
            cell.value=f"='Raw Data'!{L(4+j)}{sr}"
        else:
            p=i-3
            while p>=0 and rawnum(p,j) is None: p-=3
            n=i+3
            while n<N and rawnum(n,j) is None: n+=3
            k=(i-p)//3; g=(n-p)//3
            cell.value=f"={L(col)}{p+2}+({L(col)}{n+2}-{L(col)}{p+2})*{k}/{g}"
            cell.fill=fill_y; imputed.append((i,j))
    for col in range(1,CF+NC):
        C.cell(r,col).font=f_norm
        if col>=CF: C.cell(r,col).number_format=IDX
C.freeze_panes='F2'; C.row_dimensions[1].height=55
for j in range(1,CL+1): C.column_dimensions[L(j)].width=13
C.column_dimensions['E'].width=18
# range helpers
def crng(colL): return f"'Clean Data'!${colL}$2:${colL}${LAST}"
SECT=crng('A'); DATE=crng('D'); KEY=crng('E')
def catcol(name): return L(CF+cats.index(name))
def idx_rng(name): return crng(catcol(name))
def sumifs_idx(name,sec_ref,date_ref): return f"SUMIFS({idx_rng(name)},{SECT},{sec_ref},{DATE},{date_ref})"

# ---------------- Category Map ----------------
M=sheet('Category Map','BF8F00')
title(M,'Category → Broader Bucket Mapping','Blue cells are inputs. Change a bucket name here and every analysis sheet updates. Aggregate rows are excluded from contribution to avoid double counting.')
hdr(M,4,1,['CPI Category (as in dataset)','Level','Broader Bucket'])
bucket={'Cereals and products':'Food','Meat and fish':'Food','Egg':'Food','Milk and products':'Food','Oils and fats':'Food','Fruits':'Food','Vegetables':'Food','Pulses and products':'Food','Sugar and Confectionery':'Food','Spices':'Food','Non-alcoholic beverages':'Food','Prepared meals, snacks, sweets etc.':'Food',
 'Pan, tobacco and intoxicants':'Recreation, Personal Care & Intoxicants','Recreation and amusement':'Recreation, Personal Care & Intoxicants','Personal care and effects':'Recreation, Personal Care & Intoxicants',
 'Clothing':'Clothing & Footwear','Footwear':'Clothing & Footwear','Housing':'Housing & Household','Household goods and services':'Housing & Household',
 'Fuel and light':'Fuel & Energy','Health':'Health','Transport and communication':'Transport & Communication','Education':'Education','Miscellaneous':'Miscellaneous'}
aggs={'Food and beverages','Clothing and footwear','General index'}
for k,cname in enumerate(cats):
    r=5+k
    put(M,f'A{r}',cname)
    if cname in aggs: put(M,f'B{r}','Aggregate (excluded)'); put(M,f'C{r}','—',align='center')
    else:
        put(M,f'B{r}','Leaf'); put(M,f'C{r}',bucket[cname],font=f_in)
M.column_dimensions['A'].width=38; M.column_dimensions['B'].width=22; M.column_dimensions['C'].width=42
MAPA=f"'Category Map'!$A$5:$A${4+NC}"; MAPC=f"'Category Map'!$C$5:$C${4+NC}"
buckets=['Food','Fuel & Energy','Housing & Household','Transport & Communication','Health','Education','Clothing & Footwear','Recreation, Personal Care & Intoxicants','Miscellaneous']
leaf=[c for c in cats if c not in aggs]

# ---------------- Q1 ----------------
Q1=sheet('Q1 Contribution','C00000')
title(Q1,'Q1 – Contribution of Broader Categories to the CPI Basket (Latest Month)','Contribution % = bucket’s sum of underlying index values ÷ sum of all 24 leaf-category index values (as defined in the case). Aggregates excluded.')
put(Q1,'A4','Sector',bold=True); put(Q1,'B4','Rural+Urban',font=f_in,fill=fill_y)
dv=DataValidation(type='list',formula1='"Rural,Urban,Rural+Urban"',allow_blank=False); Q1.add_data_validation(dv); dv.add('B4')
put(Q1,'A5','Month (1st of month)',bold=True); put(Q1,'B5',f"=MAX({DATE})",fmt=DATEF,fill=fill_y)
put(Q1,'C5','← defaults to latest month in data; overwrite with any date (e.g. 1-Jan-2020) to explore',border=False)
put(Q1,'A6','Lookup key',bold=True); put(Q1,'B6','=B4&"|"&B5')
put(Q1,'A7','Data row # in Clean Data',bold=True); put(Q1,'B7',f"=MATCH(B6,{KEY},0)")
hdr(Q1,9,1,['Category','Bucket','Index value','Share of total'])
for k,cn in enumerate(leaf):
    r=10+k
    put(Q1,f'A{r}',cn)
    put(Q1,f'B{r}',f"=INDEX({MAPC},MATCH(A{r},{MAPA},0))")
    put(Q1,f'C{r}',f"=INDEX('Clean Data'!${L(CF)}$2:${L(CL)}${LAST},$B$7,MATCH(A{r},'Clean Data'!${L(CF)}$1:${L(CL)}$1,0))",fmt=IDX,font=f_link)
    put(Q1,f'D{r}',f"=C{r}/$C${10+len(leaf)}",fmt=PCT)
tr=10+len(leaf)
put(Q1,f'A{tr}','Total (sum of 24 leaf indices)',bold=True); put(Q1,f'B{tr}',''); put(Q1,f'C{tr}',f"=SUM(C10:C{tr-1})",fmt=IDX,bold=True); put(Q1,f'D{tr}',f"=SUM(D10:D{tr-1})",fmt=PCT,bold=True)
# bucket summary
hdr(Q1,9,6,['Broader Bucket','# Items','Sum of index','Contribution %','Rank'])
for k,b in enumerate(buckets):
    r=10+k
    put(Q1,f'F{r}',b)
    put(Q1,f'G{r}',f"=COUNTIFS($B$10:$B${tr-1},F{r},$C$10:$C${tr-1},\">0\")")
    put(Q1,f'H{r}',f"=SUMIFS($C$10:$C${tr-1},$B$10:$B${tr-1},F{r})",fmt=IDX)
    put(Q1,f'I{r}',f"=H{r}/$H${10+len(buckets)}",fmt=PCT)
    put(Q1,f'J{r}',f"=RANK(I{r},$I$10:$I${9+len(buckets)})")
br=10+len(buckets)
put(Q1,f'F{br}','Total',bold=True); put(Q1,f'G{br}',f"=SUM(G10:G{br-1})",bold=True); put(Q1,f'H{br}',f"=SUM(H10:H{br-1})",fmt=IDX,bold=True); put(Q1,f'I{br}',f"=SUM(I10:I{br-1})",fmt=PCT,bold=True)
put(Q1,f'F{br+1}','Check: total = 100%?',border=False); put(Q1,f'I{br+1}',f'=IF(ROUND(I{br},6)=1,"OK","ERROR")',border=False)
put(Q1,f'F{br+3}','Highest-contributing bucket',bold=True,fill=fill_g); put(Q1,f'G{br+3}',f"=INDEX(F10:F{br-1},MATCH(MAX(I10:I{br-1}),I10:I{br-1},0))",fill=fill_g,bold=True)
Q1.merge_cells(f'G{br+3}:H{br+3}')
put(Q1,f'F{br+4}','Its contribution',bold=True,fill=fill_g); put(Q1,f'G{br+4}',f"=MAX(I10:I{br-1})",fmt=PCT,fill=fill_g,bold=True)
put(Q1,f'A{tr+2}','Notes',bold=True,border=False)
notes=['• Rural: the “Housing” index is not published for the Rural sector, so Rural has 23 leaf items and Housing & Household contains only Household goods.',
 '• Contribution by index-sum treats each sub-category equally; because Food has 12 of the 24 leaf items it naturally ranks first. Official CPI weights (Food & beverages ≈ 46%) lead to the same conclusion.',
 '• Colour code: blue = input, green = pulls from another sheet, black = formula, yellow = imputed / key assumption.']
for k,t in enumerate(notes): Q1[f'A{tr+3+k}']=t; Q1[f'A{tr+3+k}'].font=f_norm
ch=BarChart(); ch.type='bar'; ch.style=10; ch.title='Contribution to CPI basket by bucket'; ch.roundedCorners=False
ch.add_data(Reference(Q1,min_col=9,min_row=9,max_row=br-1),titles_from_data=True); ch.set_categories(Reference(Q1,min_col=6,min_row=10,max_row=br-1))
ch.legend=None; ch.y_axis.number_format='0%'; ch.x_axis.delete=False; ch.y_axis.delete=False; ch.height=9; ch.width=18
Q1.add_chart(ch,f'F{br+6}')
for col,w in zip('ABCDEFGHIJ',[36,38,14,14,3,40,10,14,16,8]): Q1.column_dimensions[col].width=w

# ---------------- Q2 ----------------
Q2=sheet('Q2 YoY Inflation','ED7D31')
title(Q2,'Q2 – Year-on-Year Inflation of the Entire Basket (General Index), 2017 onwards','YoY % = General index(t) ÷ General index(t–12 months) – 1. Rural, Urban and Rural+Urban.')
hdr(Q2,4,1,['Month','Rural','Urban','Rural+Urban','YoY % Rural','YoY % Urban','YoY % Rural+Urban','Year'])
months=pd.date_range('2017-01-01','2023-05-01',freq='MS'); n2=len(months); r0=5
for k,m in enumerate(months):
    r=r0+k
    put(Q2,f'A{r}',m.to_pydatetime().date(),fmt=DATEF,font=f_in)
    for jj,(col,sec) in enumerate(zip('BCD',['Rural','Urban','Rural+Urban'])):
        put(Q2,f'{col}{r}',f'={sumifs_idx("General index",f"{col}$4",f"$A{r}")}',fmt=IDX,font=f_link)
        yc='EFG'[jj]
        put(Q2,f'{yc}{r}',f'={col}{r}/{sumifs_idx("General index",f"{col}$4",f"EDATE($A{r},-12)")}-1',fmt=PCT)
    put(Q2,f'H{r}',f'=YEAR(A{r})',fmt='0')
rl=r0+n2-1
# annual table
put(Q2,'J3','Annual inflation summary',bold=True,border=False)
hdr(Q2,4,10,['Year','Avg YoY – Rural','Avg YoY – Urban','Avg YoY – Rural+Urban','Dec-to-Dec – Rural+Urban','Months in avg'])
for k,y in enumerate(range(2017,2024)):
    r=5+k
    put(Q2,f'J{r}',y,fmt='0',font=f_in)
    for col,yc in zip('KLM','EFG'):
        put(Q2,f'{col}{r}',f'=AVERAGEIFS(${yc}${r0}:${yc}${rl},$H${r0}:$H${rl},$J{r})',fmt=PCT)
    if y<2023:
        put(Q2,f'N{r}',f'={sumifs_idx("General index",chr(34)+"Rural+Urban"+chr(34),f"DATE(J{r},12,1)")}/{sumifs_idx("General index",chr(34)+"Rural+Urban"+chr(34),f"DATE(J{r}-1,12,1)")}-1',fmt=PCT)
    else: put(Q2,f'N{r}','n/a (partial yr)',align='center')
    put(Q2,f'O{r}',f'=COUNTIFS($H${r0}:$H${rl},$J{r})',fmt='0')
put(Q2,'J13','Highest-inflation full year (avg YoY, Rural+Urban)',bold=True,fill=fill_g,border=True); Q2.merge_cells('J13:L13')
put(Q2,'M13','=INDEX(J5:J10,MATCH(MAX(M5:M10),M5:M10,0))',fmt='0',fill=fill_g,bold=True)
put(Q2,'J14','Avg YoY inflation that year',bold=True,fill=fill_g); Q2.merge_cells('J14:L14'); put(Q2,'M14','=MAX(M5:M10)',fmt=PCT,fill=fill_g,bold=True)
put(Q2,'J15','Highest year on Dec-to-Dec basis',bold=True,fill=fill_o); Q2.merge_cells('J15:L15'); put(Q2,'M15','=INDEX(J5:J10,MATCH(MAX(N5:N10),N5:N10,0))',fmt='0',fill=fill_o,bold=True)
put(Q2,'J16','Dec-to-Dec inflation that year',bold=True,fill=fill_o); Q2.merge_cells('J16:L16'); put(Q2,'M16','=MAX(N5:N10)',fmt=PCT,fill=fill_o,bold=True)
Q2['J17']='2023 covers Jan–May only (partial year), so it is excluded from the “highest year” test.'; Q2['J17'].font=Font(name=F,size=9,italic=True)
# drivers
put(Q2,'J19','What drove that year? Category inflation = avg index (year) ÷ avg index (prior year) – 1  (Rural+Urban)',bold=True,border=False)
put(Q2,'J20','Year analysed',bold=True); put(Q2,'K20','=M13',fmt='0',fill=fill_y)
put(Q2,'L20','← overwrite with any year 2017-2022 to see its drivers',border=False)
hdr(Q2,21,10,['Category','Avg index – year','Avg index – prior yr','Inflation','Rank'])
drv=['Food and beverages','Pan, tobacco and intoxicants','Clothing and footwear','Housing','Fuel and light','Household goods and services','Health','Transport and communication','Recreation and amusement','Education','Personal care and effects','Miscellaneous','General index']
Q2.cell(36,10)  # spacer
YR=crng('B')
for k,cn in enumerate(drv):
    r=22+k
    put(Q2,f'J{r}',cn,bold=(cn=='General index'))
    put(Q2,f'K{r}',f'=AVERAGEIFS({idx_rng(cn)},{SECT},"Rural+Urban",{YR},$K$20)',fmt=IDX,font=f_link)
    put(Q2,f'L{r}',f'=AVERAGEIFS({idx_rng(cn)},{SECT},"Rural+Urban",{YR},$K$20-1)',fmt=IDX,font=f_link)
    put(Q2,f'M{r}',f'=K{r}/L{r}-1',fmt=PCT)
    put(Q2,f'N{r}',f'=RANK(M{r},$M$22:$M$33)' if cn!='General index' else '—',align='center')
# charts
lc=LineChart(); lc.title='YoY CPI inflation – General Index'; lc.roundedCorners=False; lc.height=9; lc.width=24
for col in (5,6,7): lc.add_data(Reference(Q2,min_col=col,min_row=4,max_row=rl),titles_from_data=True)
lc.set_categories(Reference(Q2,min_col=1,min_row=r0,max_row=rl)); lc.y_axis.number_format='0%'; lc.x_axis.number_format='mmm-yy'
lc.x_axis.delete=False; lc.y_axis.delete=False; lc.legend.position='b'; lc.legend.overlay=False
Q2.add_chart(lc,'P3')
bc=BarChart(); bc.type='col'; bc.title='Average YoY inflation by year (Rural+Urban)'; bc.roundedCorners=False; bc.height=8; bc.width=16
bc.add_data(Reference(Q2,min_col=13,min_row=4,max_row=11),titles_from_data=True); bc.set_categories(Reference(Q2,min_col=10,min_row=5,max_row=11))
bc.legend=None; bc.y_axis.number_format='0%'; bc.x_axis.delete=False; bc.y_axis.delete=False
Q2.add_chart(bc,'P22')
for col,w in zip('ABCDEFGHIJKLMNO',[10,9,9,12,11,11,13,7,3,32,16,16,18,18,10]): Q2.column_dimensions[col].width=w
Q2.row_dimensions[4].height=42; Q2.row_dimensions[21].height=30

# ---------------- Q3 ----------------
Q3=sheet('Q3 Food Trend','70AD47')
title(Q3,'Q3 – Food Prices: 12 Months Ending May 2023 (Rural+Urban)','Month-on-month (MoM) % change in each food item and the Food bucket. Data in the file ends May 2023, so the analysis window is Jun-2022 → May-2023 (base month May-2022).')
food=[c for c in leaf if bucket[c]=='Food']
cols3=food+['Food and beverages']
put(Q3,'A4','Sector',bold=True); put(Q3,'B4','Rural+Urban',fill=fill_y,font=f_in); Q3.add_data_validation(dv); dv.add('B4')
put(Q3,'A5','Base month',bold=True); put(Q3,'B5',dt.date(2022,5,1),fmt=DATEF,font=f_in)
put(Q3,'A7','A. Index levels',bold=True,border=False)
hdr(Q3,8,1,['Month']+cols3)
mons=pd.date_range('2022-05-01','2023-05-01',freq='MS')
for k,m in enumerate(mons):
    r=9+k; put(Q3,f'A{r}',f'=EDATE($B$5,{k})',fmt=DATEF)
    for j,cn in enumerate(cols3):
        put(Q3,f'{L(2+j)}{r}',f'={sumifs_idx(cn,"$B$4",f"$A{r}")}',fmt=IDX,font=f_link)
ilast=9+len(mons)-1  # 21
put(Q3,'A24','B. Month-on-month inflation (%)',bold=True,border=False)
hdr(Q3,25,1,['Month']+cols3)
for k in range(1,len(mons)):
    r=25+k; put(Q3,f'A{r}',f'=A{9+k}',fmt=DATEF)
    for j in range(len(cols3)):
        c=L(2+j); put(Q3,f'{c}{r}',f'={c}{9+k}/{c}{8+k}-1',fmt=PCT)
mlast=25+len(mons)-1  # 37
fc=L(1+len(cols3))  # Food & bev column
rows=[('Highest MoM month',f'=INDEX($A$26:$A${mlast},MATCH(MAX({{c}}$26:{{c}}${mlast}),{{c}}$26:{{c}}${mlast},0))',DATEF),
      ('Highest MoM value',f'=MAX({{c}}$26:{{c}}${mlast})',PCT),
      ('Lowest MoM month',f'=INDEX($A$26:$A${mlast},MATCH(MIN({{c}}$26:{{c}}${mlast}),{{c}}$26:{{c}}${mlast},0))',DATEF),
      ('Lowest MoM value',f'=MIN({{c}}$26:{{c}}${mlast})',PCT)]
for k,(lab,fm,nf) in enumerate(rows):
    r=mlast+1+k; put(Q3,f'A{r}',lab,bold=True,fill=fill_g)
    for j in range(len(cols3)):
        c=L(2+j); put(Q3,f'{c}{r}',fm.format(c=c),fmt=nf,fill=fill_g)
# C. 12-month change
c0=mlast+7
put(Q3,f'A{c0-1}','C. 12-month change May-22 → May-23 and contribution to Food-bucket inflation',bold=True,border=False)
hdr(Q3,c0,1,['Food item','Index May-22','Index May-23','Abs. change (pts)','12-m inflation %','Contribution to food inflation (pp)','Share of food inflation','Rank (pts)'])
for k,cn in enumerate(food):
    r=c0+1+k; col=L(2+k)
    put(Q3,f'A{r}',cn); put(Q3,f'B{r}',f'={col}9',fmt=IDX); put(Q3,f'C{r}',f'={col}{ilast}',fmt=IDX)
    put(Q3,f'D{r}',f'=C{r}-B{r}',fmt='0.0'); put(Q3,f'E{r}',f'=C{r}/B{r}-1',fmt=PCT)
    put(Q3,f'F{r}',f'=D{r}/$B${c0+1+len(food)}*1',fmt=PCT)   # delta / sum of base indices
    put(Q3,f'G{r}',f'=D{r}/$D${c0+1+len(food)}',fmt='0.0%'); put(Q3,f'H{r}',f'=RANK(D{r},$D${c0+1}:$D${c0+len(food)})',fmt='0')
tr3=c0+1+len(food)
put(Q3,f'A{tr3}','Sum of 12 food items',bold=True); put(Q3,f'B{tr3}',f'=SUM(B{c0+1}:B{tr3-1})',fmt=IDX,bold=True); put(Q3,f'C{tr3}',f'=SUM(C{c0+1}:C{tr3-1})',fmt=IDX,bold=True)
put(Q3,f'D{tr3}',f'=SUM(D{c0+1}:D{tr3-1})',fmt='0.0',bold=True); put(Q3,f'E{tr3}',f'=C{tr3}/B{tr3}-1',fmt=PCT,bold=True)
put(Q3,f'F{tr3}',f'=SUM(F{c0+1}:F{tr3-1})',fmt=PCT,bold=True); put(Q3,f'G{tr3}',f'=SUM(G{c0+1}:G{tr3-1})',fmt='0.0%',bold=True); put(Q3,f'H{tr3}','')
# fix F formula to reference B total row
for k in range(len(food)):
    r=c0+1+k; Q3[f'F{r}']=f'=D{r}/$B${tr3}'
put(Q3,f'A{tr3+1}','Food & beverages (official aggregate)',bold=True); put(Q3,f'B{tr3+1}',f'={fc}9',fmt=IDX); put(Q3,f'C{tr3+1}',f'={fc}{ilast}',fmt=IDX); put(Q3,f'D{tr3+1}',f'=C{tr3+1}-B{tr3+1}',fmt='0.0'); put(Q3,f'E{tr3+1}',f'=C{tr3+1}/B{tr3+1}-1',fmt=PCT)
put(Q3,f'A{tr3+3}','Biggest contributor to food inflation (abs. index points)',bold=True,fill=fill_g); Q3.merge_cells(f'A{tr3+3}:C{tr3+3}')
put(Q3,f'D{tr3+3}',f'=INDEX(A{c0+1}:A{tr3-1},MATCH(MAX(D{c0+1}:D{tr3-1}),D{c0+1}:D{tr3-1},0))',fill=fill_g,bold=True); Q3.merge_cells(f'D{tr3+3}:F{tr3+3}')
put(Q3,f'A{tr3+4}','Item with the sharpest fall',bold=True,fill=fill_o); Q3.merge_cells(f'A{tr3+4}:C{tr3+4}')
put(Q3,f'D{tr3+4}',f'=INDEX(A{c0+1}:A{tr3-1},MATCH(MIN(D{c0+1}:D{tr3-1}),D{c0+1}:D{tr3-1},0))',fill=fill_o,bold=True); Q3.merge_cells(f'D{tr3+4}:F{tr3+4}')
put(Q3,f'A{tr3+6}','Contribution (pp) = item’s index-point change ÷ sum of the 12 items’ May-22 indices; the 12 contributions add up to the 12-month inflation of the food index-sum (consistent with the Q1 definition).',border=False)
Q3[f'A{tr3+6}'].font=Font(name=F,size=9,italic=True)
lc=LineChart(); lc.title='Food bucket – MoM inflation'; lc.roundedCorners=False; lc.height=8; lc.width=18
lc.add_data(Reference(Q3,min_col=1+len(cols3),min_row=25,max_row=mlast),titles_from_data=True); lc.set_categories(Reference(Q3,min_col=1,min_row=26,max_row=mlast))
lc.y_axis.number_format='0%'; lc.x_axis.number_format='mmm-yy'; lc.x_axis.delete=False; lc.y_axis.delete=False; lc.legend=None
Q3.add_chart(lc,'O7')
bc=BarChart(); bc.type='bar'; bc.title='Contribution to food inflation (pp), May-22→May-23'; bc.roundedCorners=False; bc.height=9; bc.width=18
bc.add_data(Reference(Q3,min_col=6,min_row=c0,max_row=tr3-1),titles_from_data=True); bc.set_categories(Reference(Q3,min_col=1,min_row=c0+1,max_row=tr3-1))
bc.legend=None; bc.y_axis.number_format='0.0%'; bc.x_axis.delete=False; bc.y_axis.delete=False
Q3.add_chart(bc,'O24')
Q3.column_dimensions['A'].width=34
for j in range(2,len(cols3)+2): Q3.column_dimensions[L(j)].width=13
Q3.row_dimensions[8].height=55; Q3.row_dimensions[25].height=55; Q3.row_dimensions[c0].height=42

# ---------------- Q4 ----------------
Q4=sheet('Q4 COVID Impact','7030A0')
title(Q4,'Q4 – Impact of COVID-19 on Inflation (onset: March 2020)','Monthly YoY inflation, Rural+Urban. Pre-COVID = Apr-19→Mar-20 | COVID year = Apr-20→Mar-21 | Post = Apr-21→Mar-22. Apr/May-2020 values are imputed (lockdown – data not collected).')
q4c=['Food and beverages','Health','Household goods and services','Fuel and light','Transport and communication','Education','Housing','General index']
hdr(Q4,4,1,['Month']+q4c+['Event'])
m4=pd.date_range('2019-01-01','2023-05-01',freq='MS'); q0=5
events={'2020-03-01':'COVID declared pandemic; national lockdown from 25-Mar','2020-04-01':'Lockdown 1.0 – supply chain disruption','2020-06-01':'Unlock begins','2021-04-01':'Second (Delta) wave','2022-01-01':'Third (Omicron) wave','2022-02-01':'Russia–Ukraine war begins (24-Feb)'}
for k,m in enumerate(m4):
    r=q0+k; put(Q4,f'A{r}',m.to_pydatetime().date(),fmt=DATEF,font=f_in)
    for j,cn in enumerate(q4c):
        c=L(2+j)
        if cn=='Housing': # Rural+Urban housing = urban housing
            pass
        put(Q4,f'{c}{r}',f'={sumifs_idx(cn,chr(34)+"Rural+Urban"+chr(34),f"$A{r}")}/{sumifs_idx(cn,chr(34)+"Rural+Urban"+chr(34),f"EDATE($A{r},-12)")}-1',fmt=PCT)
    put(Q4,f'J{r}',events.get(m.strftime('%Y-%m-%d'),''),align=None)
ql=q0+len(m4)-1
# phase comparison
p0=ql+3
put(Q4,f'A{p0-1}','Pre vs during vs post COVID – average monthly YoY inflation',bold=True,border=False)
hdr(Q4,p0,1,['Phase','Start','End']+q4c)
phases=[('Pre-COVID (12m to Mar-20)',dt.date(2019,4,1),dt.date(2020,3,1)),('COVID year (Apr-20→Mar-21)',dt.date(2020,4,1),dt.date(2021,3,1)),('Post (Apr-21→Mar-22)',dt.date(2021,4,1),dt.date(2022,3,1))]
for k,(nm,s,e) in enumerate(phases):
    r=p0+1+k; put(Q4,f'A{r}',nm,bold=True); put(Q4,f'B{r}',s,fmt=DATEF,font=f_in); put(Q4,f'C{r}',e,fmt=DATEF,font=f_in)
    for j in range(len(q4c)):
        c=L(4+j); src=L(2+j)
        put(Q4,f'{c}{r}',f'=AVERAGEIFS({src}${q0}:{src}${ql},$A${q0}:$A${ql},">="&$B{r},$A${q0}:$A${ql},"<="&$C{r})',fmt=PCT)
r=p0+4; put(Q4,f'A{r}','Change: COVID yr – Pre (pp)',bold=True,fill=fill_g); put(Q4,f'B{r}','',fill=fill_g); put(Q4,f'C{r}','',fill=fill_g)
r2=p0+5; put(Q4,f'A{r2}','Change: Post – Pre (pp)',bold=True,fill=fill_g); put(Q4,f'B{r2}','',fill=fill_g); put(Q4,f'C{r2}','',fill=fill_g)
for j in range(len(q4c)):
    c=L(4+j)
    put(Q4,f'{c}{r}',f'=({c}{p0+2}-{c}{p0+1})*100',fmt='0.00',fill=fill_g); put(Q4,f'{c}{r2}',f'=({c}{p0+3}-{c}{p0+1})*100',fmt='0.00',fill=fill_g)
put(Q4,f'A{p0+7}','Category with the largest rise in inflation after COVID onset (COVID yr – Pre)',bold=True,fill=fill_g); Q4.merge_cells(f'A{p0+7}:C{p0+7}')
put(Q4,f'D{p0+7}',f'=INDEX(D{p0}:{L(3+len(q4c))}{p0},MATCH(MAX(D{r}:{L(2+len(q4c))}{r}),D{r}:{L(2+len(q4c))}{r},0))',fill=fill_g,bold=True); Q4.merge_cells(f'D{p0+7}:F{p0+7}')
put(Q4,f'A{p0+8}','Peak monthly YoY – Health since Mar-20 (month, value)',bold=True,fill=fill_g); Q4.merge_cells(f'A{p0+8}:C{p0+8}')
k14=q0+14
put(Q4,f'D{p0+8}',f'=INDEX(A{k14}:A{ql},MATCH(MAX(C{k14}:C{ql}),C{k14}:C{ql},0))',fmt=DATEF,fill=fill_g,bold=True); put(Q4,f'E{p0+8}',f'=MAX(C{k14}:C{ql})',fmt=PCT,fill=fill_g,bold=True)
put(Q4,f'A{p0+9}','Peak monthly YoY – Food & beverages since Mar-20 (month, value)',bold=True,fill=fill_g); Q4.merge_cells(f'A{p0+9}:C{p0+9}')
put(Q4,f'D{p0+9}',f'=INDEX(A{k14}:A{ql},MATCH(MAX(B{k14}:B{ql}),B{k14}:B{ql},0))',fmt=DATEF,fill=fill_g,bold=True); put(Q4,f'E{p0+9}',f'=MAX(B{k14}:B{ql})',fmt=PCT,fill=fill_g,bold=True)
put(Q4,f'A{p0+10}','Peak monthly YoY – General index since Mar-20 (month, value)',bold=True,fill=fill_g); Q4.merge_cells(f'A{p0+10}:C{p0+10}')
gcol=L(1+len(q4c))
put(Q4,f'D{p0+10}',f'=INDEX(A{k14}:A{ql},MATCH(MAX({gcol}{k14}:{gcol}{ql}),{gcol}{k14}:{gcol}{ql},0))',fmt=DATEF,fill=fill_g,bold=True); put(Q4,f'E{p0+10}',f'=MAX({gcol}{k14}:{gcol}{ql})',fmt=PCT,fill=fill_g,bold=True)
put(Q4,f'A{p0+12}','Note: the combined (Rural+Urban) Housing index equals the Urban Housing index – housing is not measured for Rural India.',border=False); Q4[f'A{p0+12}'].font=Font(name=F,size=9,italic=True)
lc=LineChart(); lc.title='YoY inflation – Health, Food, Household goods vs General index'; lc.roundedCorners=False; lc.height=9; lc.width=24
for ci in (2,3,4,2+len(q4c)-1): lc.add_data(Reference(Q4,min_col=ci,min_row=4,max_row=ql),titles_from_data=True)
lc.set_categories(Reference(Q4,min_col=1,min_row=q0,max_row=ql)); lc.y_axis.number_format='0%'; lc.x_axis.number_format='mmm-yy'
lc.x_axis.delete=False; lc.y_axis.delete=False; lc.legend.position='b'; lc.legend.overlay=False
Q4.add_chart(lc,'L4')
Q4.column_dimensions['A'].width=30
for j in range(2,10): Q4.column_dimensions[L(j)].width=14
Q4.column_dimensions['J'].width=46; Q4.row_dimensions[4].height=45; Q4.row_dimensions[p0].height=45

# ---------------- Oil Data ----------------
O=sheet('Oil Data','808080')
title(O,'Imported Crude Oil Price – Indian Basket (US$/bbl), monthly average','Source: PPAC (Ministry of Petroleum & Natural Gas) Monthly Snapshots / Rajya Sabha replies. Blue = hard-coded inputs.')
oil={'2021-02-01':61.22,'2021-03-01':64.73,'2021-04-01':63.40,'2021-05-01':66.95,'2021-06-01':71.98,'2021-07-01':73.54,'2021-08-01':69.80,'2021-09-01':73.13,'2021-10-01':82.04,'2021-11-01':80.64,'2021-12-01':73.30,
'2022-01-01':84.67,'2022-02-01':94.07,'2022-03-01':112.87,'2022-04-01':102.97,'2022-05-01':109.51,'2022-06-01':116.01,'2022-07-01':105.49,'2022-08-01':97.40,'2022-09-01':90.71,'2022-10-01':91.70,'2022-11-01':87.55,'2022-12-01':78.10,
'2023-01-01':80.92,'2023-02-01':82.28,'2023-03-01':78.54,'2023-04-01':83.76,'2023-05-01':74.98}
hdr(O,4,1,['Month','Indian basket (US$/bbl)','MoM %','Source / note'])
for k,(m,v) in enumerate(oil.items()):
    r=5+k; put(O,f'A{r}',dt.date.fromisoformat(m),fmt=DATEF)
    put(O,f'B{r}',v,font=f_in,fmt='0.00')
    put(O,f'C{r}',f'=B{r}/B{r-1}-1' if k>0 else '',fmt=PCT)
    note='PPAC monthly snapshot'
    if m=='2021-10-01': note='Derived: PPAC/FIPI report Oct-22 = $91.72, up 11.8% YoY ⇒ ≈$82.04 (approx.)'; O[f'B{r}'].fill=fill_y
    put(O,f'D{r}',note)
olast=5+len(oil)-1
O['A35']='Note: Jan-2021 average was not retrieved, so the series (and MoM changes) start Feb/Mar-2021. Please verify against PPAC (ppac.gov.in) before external use.'; O['A35'].font=Font(name=F,size=9,italic=True)
O.column_dimensions['A'].width=12; O.column_dimensions['B'].width=22; O.column_dimensions['C'].width=10; O.column_dimensions['D'].width=70

# ---------------- Q5 ----------------
Q5=sheet('Q5 Oil Link','2E75B6')
title(Q5,'Q5 – Which CPI Categories Move with Imported Oil Prices? (Mar-2021 → May-2023, Rural+Urban)','Correlation (CORREL) of each category’s MoM % change with MoM % change in the Indian crude basket price. Lag-1 = CPI reacts one month after oil.')
hdr(Q5,4,1,['Month','Oil MoM %']+cats)
mo=list(oil.keys())[1:]  # Mar21..May23 (28)
q5=5
for k,m in enumerate(mo):
    r=q5+k; put(Q5,f'A{r}',dt.date.fromisoformat(m),fmt=DATEF)
    put(Q5,f'B{r}',f"=INDEX('Oil Data'!$C$5:$C${olast},MATCH($A{r},'Oil Data'!$A$5:$A${olast},0))",fmt=PCT,font=f_link)
    for j,cn in enumerate(cats):
        c=L(3+j)
        put(Q5,f'{c}{r}',f'={sumifs_idx(cn,chr(34)+"Rural+Urban"+chr(34),f"$A{r}")}/{sumifs_idx(cn,chr(34)+"Rural+Urban"+chr(34),f"EDATE($A{r},-1)")}-1',fmt=PCT)
q5l=q5+len(mo)-1
# summary table placed below
s0=q5l+4
put(Q5,f'A{s0-1}','Correlation summary (sorted in Python by |lag-0 correlation| at build time; values are live formulas)',bold=True,border=False)
hdr(Q5,s0,1,['Category','Correl (same month)','Correl (oil leads CPI by 1 month)','Strength (same month)','Max |corr| used'])
# compute order at build time with pandas for nice ordering
dd=pd.read_csv(SRC,na_values=['NA','-']); dd['Month']=dd.Month.str.strip().replace({'Marcrh':'March'}); dd['Date']=pd.to_datetime(dict(year=dd.Year,month=dd.Month.map({m:i+1 for i,m in enumerate(MONTHS)}),day=1))
ru=dd[dd.Sector=='Rural+Urban'].set_index('Date')[cats].astype(float).sort_index().asfreq('MS').interpolate()
cm=ru.pct_change().loc['2021-03-01':'2023-05-01']
ov=pd.Series(oil); ov.index=pd.to_datetime(ov.index); om=ov.pct_change().loc['2021-03-01':'2023-05-01']
corr0={c:cm[c].corr(om) for c in cats}
order=sorted(cats,key=lambda c:-abs(corr0[c]))
BR=f"$B${q5}:$B${q5l}"
for k,cn in enumerate(order):
    r=s0+1+k; j=cats.index(cn); c=L(3+j)
    put(Q5,f'A{r}',cn)
    put(Q5,f'B{r}',f'=CORREL({BR},{c}${q5}:{c}${q5l})',fmt='0.00')
    put(Q5,f'C{r}',f'=CORREL($B${q5}:$B${q5l-1},{c}${q5+1}:{c}${q5l})',fmt='0.00')
    put(Q5,f'D{r}',f'=IF(MAX(ABS(B{r}),ABS(C{r}))>=0.5,"Strong",IF(MAX(ABS(B{r}),ABS(C{r}))>=0.3,"Moderate","Weak"))',align='center')
    put(Q5,f'E{r}',f'=MAX(ABS(B{r}),ABS(C{r}))',fmt='0.00')
sl=s0+len(cats)
put(Q5,f'G{s0}','Thresholds',bold=True); put(Q5,f'G{s0+1}','Strong ≥ 0.50'); put(Q5,f'G{s0+2}','Moderate 0.30–0.49'); put(Q5,f'G{s0+3}','Weak < 0.30')
put(Q5,f'G{s0+5}','Most oil-sensitive category',bold=True,fill=fill_g); put(Q5,f'H{s0+5}',f'=INDEX(A{s0+1}:A{sl},MATCH(MAX(E{s0+1}:E{sl}),E{s0+1}:E{sl},0))',fill=fill_g,bold=True); Q5.merge_cells(f'H{s0+5}:J{s0+5}')
put(Q5,f'G{s0+6}','# categories rated Strong',bold=True,fill=fill_g); put(Q5,f'H{s0+6}',f'=COUNTIF(D{s0+1}:D{sl},"Strong")',fill=fill_g,bold=True)
put(Q5,f'G{s0+7}','# categories rated Moderate',bold=True,fill=fill_g); put(Q5,f'H{s0+7}',f'=COUNTIF(D{s0+1}:D{sl},"Moderate")',fill=fill_g,bold=True)
Q5[f'A{sl+2}']='Caution: correlation ≠ causation. Retail petrol/diesel prices were largely frozen Apr–Nov 2022 and excise duty was cut (Nov-21, May-22), muting the pass-through of crude to CPI; n = 27 monthly pairs.'; Q5[f'A{sl+2}'].font=Font(name=F,size=9,italic=True)
bc=BarChart(); bc.type='bar'; bc.title='Correlation with oil MoM % (same month)'; bc.roundedCorners=False; bc.height=14; bc.width=18
bc.add_data(Reference(Q5,min_col=2,min_row=s0,max_row=sl),titles_from_data=True); bc.set_categories(Reference(Q5,min_col=1,min_row=s0+1,max_row=sl))
bc.legend=None; bc.x_axis.delete=False; bc.y_axis.delete=False; bc.x_axis.tickLblPos='low'
Q5.add_chart(bc,f'G{s0+10}')
Q5.column_dimensions['A'].width=34; Q5.row_dimensions[4].height=55; Q5.row_dimensions[s0].height=42
for j in range(2,3+NC): Q5.column_dimensions[L(j)].width=13
Q5.column_dimensions['G'].width=26


# ---------------- Summary ----------------
title(S,'India CPI Inflation – Case Study (National Statistical Office)','Dataset: All-India CPI index, Rural / Urban / Rural+Urban, Jan-2013 → May-2023 (MoSPI). Every number below is a live formula linked to the analysis sheets.')
hdr(S,4,1,['Question','Headline answer','Value','Where to look'])
Q1n="'Q1 Contribution'"; Q2n="'Q2 YoY Inflation'"; Q3n="'Q3 Food Trend'"; Q4n="'Q4 COVID Impact'"; Q5n="'Q5 Oil Link'"
rows=[
 ('Q1  Broader category with highest CPI contribution (latest month)',f"={Q1n}!G{br+3}",f"={Q1n}!G{br+4}",'PCT','Q1 Contribution'),
 ('Q1  Month analysed',f"=TEXT({Q1n}!B5,\"mmm-yyyy\")",f"={Q1n}!B4",None,'Q1 Contribution'),
 ('Q2  Year with highest average YoY inflation (full years since 2017)',f"={Q2n}!M13",f"={Q2n}!M14",'PCT','Q2 YoY Inflation'),
 ('Q2  Year with highest Dec-to-Dec inflation (alternative basis)',f"={Q2n}!M15",f"={Q2n}!M16",'PCT','Q2 YoY Inflation'),
 ('Q3  Food bucket – month with highest MoM inflation (Jun-22→May-23)',f"=TEXT({Q3n}!N38,\"mmm-yyyy\")",f"={Q3n}!N39",'PCT','Q3 Food Trend'),
 ('Q3  Food bucket – month with lowest MoM inflation',f"=TEXT({Q3n}!N40,\"mmm-yyyy\")",f"={Q3n}!N41",'PCT','Q3 Food Trend'),
 ('Q3  Food & beverages 12-month inflation (May-22→May-23)',"Food & beverages index",f"={Q3n}!E{tr3+1}",'PCT','Q3 Food Trend'),
 ('Q3  Largest contributor to food inflation (index points)',f"={Q3n}!D{tr3+3}",f"=INDEX({Q3n}!D{c0+1}:D{tr3-1},MATCH({Q3n}!D{tr3+3},{Q3n}!A{c0+1}:A{tr3-1},0))",'PTS','Q3 Food Trend'),
 ('Q4  Category with biggest jump in inflation after COVID onset',f"={Q4n}!D{p0+7}",f"=INDEX({Q4n}!D{p0+4}:K{p0+4},MATCH({Q4n}!D{p0+7},{Q4n}!D{p0}:K{p0},0))",'PP','Q4 COVID Impact'),
 ('Q4  General-index YoY inflation: pre-COVID → COVID year',"Avg monthly YoY, Rural+Urban",f"=TEXT({Q4n}!K{p0+1},\"0.0%\")&\" → \"&TEXT({Q4n}!K{p0+2},\"0.0%\")",None,'Q4 COVID Impact'),
 ('Q5  Category most correlated with oil-price changes',f"={Q5n}!H{s0+5}",f"=INDEX({Q5n}!E{s0+1}:E{sl},MATCH({Q5n}!H{s0+5},{Q5n}!A{s0+1}:A{sl},0))",'CORR','Q5 Oil Link'),
]
for k,(q,a,v,kind,loc) in enumerate(rows):
    r=5+k
    put(S,f'A{r}',q,align='left'); put(S,f'B{r}',a,bold=True,font=f_link,align='left'); c=put(S,f'C{r}',v,font=f_link,align='center')
    if kind=='PCT': c.number_format='0.00%'
    if kind=='PTS': c.number_format='0.0" pts"'
    if kind=='PP': c.number_format='0.0" pp"'
    if kind=='CORR': c.number_format='0.00'
    put(S,f'D{r}',loc,align='left')
    S.cell(r,2).font=f_b
    S.row_dimensions[r].height=30
r=5+len(rows)+1
def block(r,head,lines,fill=fill_b):
    c=S.cell(r,1,head); c.font=f_h; c.fill=fill_h
    S.merge_cells(start_row=r,start_column=1,end_row=r,end_column=4)
    for t in lines:
        r+=1; c=S.cell(r,1,t); c.font=f_norm; c.alignment=Alignment(wrap_text=True,vertical='top')
        S.merge_cells(start_row=r,start_column=1,end_row=r,end_column=4)
        S.row_dimensions[r].height=15*max(1,-(-len(t)//150))+3
    return r+2
r=block(r,'KEY INSIGHTS (figures as at build; the sheets update automatically)',[
 '1. Basket composition (May-2023, Rural+Urban): Food is the dominant bucket at ~49.6% of the index-sum (12 of 24 leaf categories). Next: Recreation/Personal care/Intoxicants ~13.0%, Clothing & Footwear ~8.6%, Housing & Household ~8.2%.',
 '2. Year-on-year: inflation ran ~3–4% in 2017-19, jumped to ~6.2% in 2020 (COVID supply disruption, food), eased to ~5.6% in 2021 and peaked in 2022 at ~6.6% (Rural 6.85%, Urban 6.34%); Jan–May 2023 averages ~5.6%. Monthly YoY peaked at 7.8% in Apr-22.',
 '3. WHY 2022 was highest (research): the Russia–Ukraine war (Feb-22) pushed up crude, edible oil, fertiliser and wheat prices; a March-22 heatwave cut wheat output and India restricted wheat exports in May-22 (cereals +12.7% May-22→May-23); crude averaged $116/bbl in Jun-22 and cost pressure fed into Fuel & light (+10.1% yr-avg), Clothing & footwear (+9.6%), Household goods (+7.4%) and Transport (+7.0%). RBI began raising the repo rate in May-22 in response. Note: on a Dec-to-Dec basis 2019 (7.35%) looks higher – driven by the Nov–Dec-2019 onion/vegetable price spike.',
 '4. Food, Jun-22→May-23: Food MoM inflation was highest in Oct-22 (+1.01%) and lowest in Dec-22 (−1.35%, seasonal winter-vegetable arrivals: vegetables −12.7%). Over 12 months Food & beverages rose ~3.4%; Spices (+33 pts, +17.9%) and Cereals (+19.6 pts, +12.7%) added most, while Oils & fats (−16%, global edible-oil prices easing) and Vegetables (−8%) pulled inflation down.',
 '5. COVID-19: General-index YoY averaged 4.8% before (Apr-19→Mar-20), 5.8% in the COVID year and 5.9% after. Transport & communication jumped from 2.5% to 9.3%, Fuel & light rose from 1.3% to 11.9% in the post year, Food accelerated in the COVID year (6.1%→7.0%) then cooled (4.6%); Health inflation dipped to 4.8% during the lockdown year but surged to 7.9% in the year after (medical-care and essentials). Education slowed (5.4%→2.3%) as schools shut.',
 '6. Oil link: the Indian crude basket swung from $61 (Feb-21) to $116 (Jun-22) and back to $75 (May-23). No CPI category shows a “strong” (≥0.5) correlation with oil MoM changes. Same-month: Meat & fish (0.49, likely incidental). With a 1-month lag: Fruits 0.43, Fuel & light 0.41, Cereals −0.40, General index 0.32, Transport & comm. 0.31 – consistent with administered pump prices and excise-duty cuts muting pass-through.'])
r=block(r,'DATA QUALITY LOG & ASSUMPTIONS',[
 '• Month typos in source: “November ” (Rural, 2013) and “Marcrh” (Rural+Urban, 2014) are standardised by formula in Clean Data.',
 '• April-2019 rows (all 3 sectors) are missing from the source file; 3 rows were inserted in Clean Data and linearly interpolated between Mar-19 and May-19 (yellow cells).',
 '• Apr-20 / May-20 (COVID lockdown): index values marked NA were imputed by linear interpolation between Mar-20 and Jun-20 (a moving-average-style fill suited to a 2-month gap). 199 cells in total are imputed (yellow). Real values in Apr-20 were kept.',
 '• Rural “Housing” is not published (NA / “-”) – left blank. Rural bucket totals therefore exclude Housing; Rural+Urban Housing equals Urban Housing.',
 '• Observations left as-is: Jun-20 and Jul-20 indices are identical for almost every category, and Mar-23 equals Feb-23 for most food items (0% MoM) – looks like carried-forward values in the source.',
 '• The file name says “Upto April 23” but the data runs to May-2023, so “latest month” = May-2023 and the Q3 window is Jun-22→May-23 (base May-22), as the task states.',
 '• The prompt’s Nov-2023 reference (5.55%) is outside this dataset’s range and was not analysed.',
 '• Contribution (Q1) = bucket’s sum of index values ÷ sum of all 24 leaf indices, as defined in the case; aggregates (Food & beverages, Clothing & footwear, General index) are excluded to avoid double counting. CPI indices are never summed across months.',
 '• Oil prices (Q5) are Indian-basket monthly averages from PPAC (see Oil Data sheet). Oct-2021 is derived from a reported YoY change; Jan-2021 was not retrieved, so oil MoM starts Mar-2021. Please verify against ppac.gov.in before external use.'])
r=block(r,'SHEET GUIDE',[
 'Raw Data – original CSV, untouched | Clean Data – fixed months, imputed values (yellow), date & lookup key | Category Map – bucket mapping (editable, blue) | Q1…Q5 – the five analyses with charts | Oil Data – crude-price input series.',
 'Colour code: blue text = hard-coded input · green text = pulled from another sheet · black = formula · yellow fill = imputed value or user-adjustable assumption. Q1 has a Sector drop-down and month override; Q2 has a driver-year selector.'])
S.column_dimensions['A'].width=62; S.column_dimensions['B'].width=34; S.column_dimensions['C'].width=22; S.column_dimensions['D'].width=24


wb._sheets=[wb[n] for n in ['Summary','Raw Data','Clean Data','Category Map','Q1 Contribution','Q2 YoY Inflation','Q3 Food Trend','Q4 COVID Impact','Q5 Oil Link','Oil Data']]
OUT=os.path.join(ROOT,'workbook','CPI_Inflation_Case_Study_Complete.xlsx')
wb.save(OUT)
print('ok',len(imputed),blank_rural_housing)

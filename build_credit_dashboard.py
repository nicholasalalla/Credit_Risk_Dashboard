"""
build_credit_dashboard.py
Builds Credit_Risk_Dashboard.xlsx -- a corporate credit-risk analysis tool.

Demonstrates financial-statement analysis: ratio computation, covenant testing,
and a weighted credit scorecard. All ratios, sub-scores, the composite score,
the rating, and the covenant test are live EXCEL FORMULAS referencing input
cells, so the model recalculates when any financial input is changed.

Synthetic borrower data spanning the credit-quality spectrum.
"""
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.chart import BarChart, PieChart, Reference
from openpyxl.formatting.rule import CellIsRule, ColorScaleRule

rng = np.random.default_rng(7)
NAVY="1F3864"; BLUE="2E5496"; LIGHT="D9E1F2"; GREY="F2F2F2"; WHITE="FFFFFF"
RED="C00000"; AMBER="BF8F00"; GREEN="548235"; FONT="Arial"
BLUE_TXT="0000FF"  # inputs
thin=Side(style="thin",color="BFBFBF"); border=Border(left=thin,right=thin,top=thin,bottom=thin)

# ---------------------------------------------------------------- borrowers
sectors=["Technology","Industrials","Consumer","Healthcare","Energy","Real Estate"]
names=["Apex Dynamics","BrightPath Foods","Cobalt Mining","Delta Health Sys","Everline Logistics",
       "Forge Industrial","Granite Realty","Helix Biotech","Ironwood Energy","Juniper Retail",
       "Kestrel Software","Lumen Devices","Marlin Shipping","Northwind Power","Orion Components",
       "Pinnacle Stores"]
borrowers=[]
# craft a spectrum: strong, mid, weak, distressed
profiles=[("strong",5),("mid",6),("weak",3),("distressed",2)]
idx=0
for prof,count in profiles:
    for _ in range(count):
        nm=names[idx]; sec=sectors[idx%len(sectors)]; idx+=1
        rev=float(rng.integers(80,600))
        if prof=="strong":
            margin=rng.uniform(0.22,0.34); dte=rng.uniform(0.3,0.9); icr=rng.uniform(6,12); cr=rng.uniform(1.8,2.8)
        elif prof=="mid":
            margin=rng.uniform(0.14,0.22); dte=rng.uniform(0.9,1.8); icr=rng.uniform(3.2,6); cr=rng.uniform(1.2,1.9)
        elif prof=="weak":
            margin=rng.uniform(0.08,0.14); dte=rng.uniform(1.8,3.0); icr=rng.uniform(2.0,3.2); cr=rng.uniform(0.9,1.3)
        else:
            margin=rng.uniform(0.03,0.09); dte=rng.uniform(3.0,5.5); icr=rng.uniform(0.8,2.0); cr=rng.uniform(0.5,1.0)
        ebitda=rev*margin
        equity=float(rng.integers(40,300))
        debt=equity*dte
        interest=ebitda/icr
        cl=float(rng.integers(20,120))
        ca=cl*cr
        borrowers.append([nm,sec,round(rev,1),round(ebitda,1),round(debt,1),
                          round(interest,1),round(ca,1),round(cl,1),round(equity,1)])

wb=Workbook()

# ============================================================ ASSUMPTIONS
wa=wb.create_sheet("Scorecard Inputs")
wa.sheet_view.showGridLines=False
wa.merge_cells("A1:E1")
wa["A1"]="Credit Scorecard \u2014 Assumptions & Weights"
wa["A1"].font=Font(name=FONT,bold=True,size=13,color=WHITE)
wa["A1"].fill=PatternFill("solid",fgColor=NAVY); wa.row_dimensions[1].height=24
wa["A1"].alignment=Alignment(vertical="center",indent=1)
wa["A3"]="Metric weights (must sum to 100%)"; wa["A3"].font=Font(name=FONT,bold=True,color=NAVY)
weights=[("Interest Coverage (EBITDA/Interest)","B4",0.25),
         ("Leverage (Debt/EBITDA)","B5",0.25),
         ("Profitability (EBITDA Margin)","B6",0.20),
         ("Liquidity (Current Ratio)","B7",0.15),
         ("Solvency (Debt/Equity)","B8",0.15)]
for i,(lbl,cell,val) in enumerate(weights):
    r=4+i
    wa.cell(row=r,column=1,value=lbl).font=Font(name=FONT,size=10)
    c=wa.cell(row=r,column=2,value=val); c.font=Font(name=FONT,size=10,color=BLUE_TXT,bold=True)
    c.number_format="0%"; c.fill=PatternFill("solid",fgColor="FFF2CC"); c.alignment=Alignment(horizontal="center")
wa.cell(row=9,column=1,value="Total").font=Font(name=FONT,bold=True)
tc=wa.cell(row=9,column=2,value="=SUM(B4:B8)"); tc.number_format="0%"; tc.font=Font(name=FONT,bold=True); tc.alignment=Alignment(horizontal="center")
wa["A11"]="Covenant: minimum interest-coverage ratio"; wa["A11"].font=Font(name=FONT,bold=True,color=NAVY)
cv=wa.cell(row=11,column=2,value=3.0); cv.font=Font(name=FONT,bold=True,color=BLUE_TXT); cv.fill=PatternFill("solid",fgColor="FFF2CC"); cv.number_format='0.0"x"'; cv.alignment=Alignment(horizontal="center")
wa["A13"]="Inputs are shown in blue. Adjust weights, the covenant threshold, or any borrower financial to recalculate the model."
wa["A13"].font=Font(name=FONT,italic=True,size=9,color="595959")
wa.column_dimensions["A"].width=40; wa.column_dimensions["B"].width=12

# ============================================================ DATA + ANALYSIS
ws=wb.create_sheet("Credit Analysis")
ws.sheet_view.showGridLines=False
ws.merge_cells("A1:R1")
ws["A1"]="Corporate Credit Risk Analysis  (all figures $mm unless noted)"
ws["A1"].font=Font(name=FONT,bold=True,size=13,color=WHITE); ws["A1"].fill=PatternFill("solid",fgColor=NAVY)
ws["A1"].alignment=Alignment(vertical="center",indent=1); ws.row_dimensions[1].height=24

hdr=["Borrower","Sector","Revenue","EBITDA","Total Debt","Interest Exp","Curr Assets",
     "Curr Liab","Equity","EBITDA Margin","Debt/EBITDA","Int Coverage","Current Ratio",
     "Debt/Equity","Credit Score","Rating","Covenant",
     "s:Cov","s:Lev","s:Margin","s:Liq","s:Solv"]
for c,h in enumerate(hdr,1):
    cell=ws.cell(row=2,column=c,value=h)
    cell.font=Font(name=FONT,bold=True,color=WHITE,size=9)
    cell.fill=PatternFill("solid",fgColor=BLUE)
    cell.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True); cell.border=border
ws.row_dimensions[2].height=30

start=3
for i,b in enumerate(borrowers):
    r=start+i
    # inputs A-I (blue)
    for c,val in enumerate(b,1):
        cell=ws.cell(row=r,column=c,value=val); cell.border=border; cell.font=Font(name=FONT,size=9)
        if c>=3:
            cell.number_format='#,##0.0'; cell.alignment=Alignment(horizontal="right")
            cell.font=Font(name=FONT,size=9,color=BLUE_TXT)
        else:
            cell.alignment=Alignment(horizontal="left")
    # formulas (black)
    ws.cell(row=r,column=10,value=f"=D{r}/C{r}").number_format="0.0%"
    ws.cell(row=r,column=11,value=f"=E{r}/D{r}").number_format='0.0"x"'
    ws.cell(row=r,column=12,value=f"=D{r}/F{r}").number_format='0.0"x"'
    ws.cell(row=r,column=13,value=f"=G{r}/H{r}").number_format='0.0"x"'
    ws.cell(row=r,column=14,value=f"=E{r}/I{r}").number_format='0.0"x"'
    # sub-scores 1-5 in dedicated columns S-W (18-22), each a single nested IF
    ws.cell(row=r,column=18,value=f'=IF(L{r}>=6,5,IF(L{r}>=4,4,IF(L{r}>=3,3,IF(L{r}>=2,2,1))))')
    ws.cell(row=r,column=19,value=f'=IF(K{r}<=1,5,IF(K{r}<=2,4,IF(K{r}<=3,3,IF(K{r}<=4,2,1))))')
    ws.cell(row=r,column=20,value=f'=IF(J{r}>=0.25,5,IF(J{r}>=0.18,4,IF(J{r}>=0.12,3,IF(J{r}>=0.07,2,1))))')
    ws.cell(row=r,column=21,value=f'=IF(M{r}>=2,5,IF(M{r}>=1.5,4,IF(M{r}>=1.1,3,IF(M{r}>=0.9,2,1))))')
    ws.cell(row=r,column=22,value=f'=IF(N{r}<=0.5,5,IF(N{r}<=1,4,IF(N{r}<=2,3,IF(N{r}<=3.5,2,1))))')
    for c in range(18,23):
        sc=ws.cell(row=r,column=c); sc.number_format="0"; sc.font=Font(name=FONT,size=9,color="808080")
        sc.alignment=Alignment(horizontal="center"); sc.border=border
    # composite weighted score (references the sub-score cells -> recalcs cleanly)
    comp=(f"=(R{r}*'Scorecard Inputs'!$B$4+S{r}*'Scorecard Inputs'!$B$5+"
          f"T{r}*'Scorecard Inputs'!$B$6+U{r}*'Scorecard Inputs'!$B$7+"
          f"V{r}*'Scorecard Inputs'!$B$8)/5*100")
    ws.cell(row=r,column=15,value=comp).number_format="0"
    ws.cell(row=r,column=16,value=(f'=IF(O{r}>=80,"Inv Grade (Strong)",'
                                   f'IF(O{r}>=65,"Investment Grade",'
                                   f'IF(O{r}>=50,"Speculative (Watch)","High Risk")))'))
    ws.cell(row=r,column=17,value=f'=IF(L{r}>=\'Scorecard Inputs\'!$B$11,"Pass","BREACH")')
    for c in range(10,18):
        cell=ws.cell(row=r,column=c); cell.border=border
        cell.font=Font(name=FONT,size=9); cell.alignment=Alignment(horizontal="center")
    if i%2:
        for c in range(1,18):
            cur=ws.cell(row=r,column=c)
            if cur.font.color and cur.font.color.rgb==f"00{BLUE_TXT}":
                cur.fill=PatternFill("solid",fgColor=GREY)
            elif cur.font.color is None or (cur.font.color.rgb not in (f"00{BLUE_TXT}",)):
                cur.fill=PatternFill("solid",fgColor=GREY)

last=start+len(borrowers)-1
# conditional formatting
ws.conditional_formatting.add(f"O{start}:O{last}",
    ColorScaleRule(start_type="num",start_value=40,start_color="F4CCCC",
                   mid_type="num",mid_value=65,mid_color="FFEB9C",
                   end_type="num",end_value=90,end_color="C6EFCE"))
ws.conditional_formatting.add(f"Q{start}:Q{last}",
    CellIsRule(operator="equal",formula=['"BREACH"'],fill=PatternFill("solid",fgColor="F4CCCC"),font=Font(color=RED,bold=True)))
ws.conditional_formatting.add(f"P{start}:P{last}",
    CellIsRule(operator="equal",formula=['"High Risk"'],fill=PatternFill("solid",fgColor="F4CCCC"),font=Font(color=RED,bold=True)))
ws.conditional_formatting.add(f"L{start}:L{last}",
    CellIsRule(operator="lessThan",formula=["3"],fill=PatternFill("solid",fgColor="FCE5CD")))
ws.auto_filter.ref=f"A2:Q{last}"; ws.freeze_panes="C3"
widths=[18,13,9,9,10,11,11,9,9,12,11,11,11,11,11,17,10,7,7,8,7,7]
for i,w in enumerate(widths,1): ws.column_dimensions[get_column_letter(i)].width=w
# group sub-score audit columns (collapsible)
ws.column_dimensions.group("R","V",outline_level=1,hidden=False)
for c in range(18,23):
    ws.cell(row=2,column=c).fill=PatternFill("solid",fgColor="808080")

# ============================================================ DASHBOARD
wd=wb.create_sheet("Dashboard"); wb.move_sheet("Dashboard",-(len(wb.sheetnames)-1))
wd.sheet_view.showGridLines=False
wd.merge_cells("A1:H1")
wd["A1"]="Credit Risk Dashboard  |  Loan Portfolio Review"
wd["A1"].font=Font(name=FONT,bold=True,size=16,color=WHITE); wd["A1"].fill=PatternFill("solid",fgColor=NAVY)
wd["A1"].alignment=Alignment(vertical="center",indent=1); wd.row_dimensions[1].height=30
wd.merge_cells("A2:H2")
wd["A2"]="Synthetic portfolio of 16 corporate borrowers  |  Prepared by Nicholas Lalla"
wd["A2"].font=Font(name=FONT,italic=True,size=9,color="595959")

CA="'Credit Analysis'"
kpis=[("Borrowers Reviewed",f"=COUNTA({CA}!A{start}:A{last})","0",BLUE),
      ("Total Debt Outstanding ($mm)",f"=SUM({CA}!E{start}:E{last})","#,##0.0",BLUE),
      ("Avg Credit Score",f"=AVERAGE({CA}!O{start}:O{last})","0.0",AMBER),
      ("Avg Interest Coverage",f"=AVERAGE({CA}!L{start}:L{last})",'0.0"x"',AMBER),
      ("Covenant Breaches",f'=COUNTIF({CA}!Q{start}:Q{last},"BREACH")',"0",RED),
      ("High-Risk Borrowers",f'=COUNTIF({CA}!P{start}:P{last},"High Risk")',"0",RED)]
r=4
for i,(lbl,formula,fmt,color) in enumerate(kpis):
    col=1+(i%3)*3
    if i%3==0 and i>0: r+=4
    wd.merge_cells(start_row=r,start_column=col,end_row=r,end_column=col+1)
    wd.merge_cells(start_row=r+1,start_column=col,end_row=r+2,end_column=col+1)
    lc=wd.cell(row=r,column=col,value=lbl); lc.font=Font(name=FONT,bold=True,size=9,color=WHITE)
    lc.fill=PatternFill("solid",fgColor=color); lc.alignment=Alignment(horizontal="center",vertical="center",wrap_text=True)
    vc=wd.cell(row=r+1,column=col,value=formula); vc.font=Font(name=FONT,bold=True,size=18,color=color)
    vc.fill=PatternFill("solid",fgColor=GREY); vc.alignment=Alignment(horizontal="center",vertical="center"); vc.number_format=fmt

# rating distribution helper table (drives pie)
rr=13
wd.cell(row=rr,column=1,value="Rating Distribution").font=Font(name=FONT,bold=True,size=11,color=NAVY)
bands=["Inv Grade (Strong)","Investment Grade","Speculative (Watch)","High Risk"]
wd.cell(row=rr+1,column=1,value="Rating"); wd.cell(row=rr+1,column=2,value="Count")
for c in (1,2):
    cell=wd.cell(row=rr+1,column=c); cell.font=Font(name=FONT,bold=True,color=WHITE); cell.fill=PatternFill("solid",fgColor=BLUE)
    cell.alignment=Alignment(horizontal="center"); cell.border=border
for j,band in enumerate(bands):
    wd.cell(row=rr+2+j,column=1,value=band).border=border
    cc=wd.cell(row=rr+2+j,column=2,value=f'=COUNTIF({CA}!P{start}:P{last},A{rr+2+j})')
    cc.border=border; cc.alignment=Alignment(horizontal="center")
    wd.cell(row=rr+2+j,column=1).font=Font(name=FONT,size=9)

pie=PieChart(); pie.title="Portfolio by Rating"; pie.height=6.5; pie.width=9
pdata=Reference(wd,min_col=2,min_row=rr+1,max_row=rr+1+len(bands))
pcats=Reference(wd,min_col=1,min_row=rr+2,max_row=rr+1+len(bands))
pie.add_data(pdata,titles_from_data=True); pie.set_categories(pcats)
wd.add_chart(pie,"D13")

# watchlist note
wn=rr+7
wd.cell(row=wn,column=1,value="Watchlist (covenant breaches & high-risk names appear in red on the Credit Analysis tab).")
wd.cell(row=wn,column=1).font=Font(name=FONT,italic=True,size=9,color="595959")
for col,w in {"A":24,"B":12,"C":4,"D":18,"E":4,"F":4,"G":18,"H":4}.items():
    wd.column_dimensions[col].width=w

# order: Dashboard, Credit Analysis, Scorecard Inputs
wb._sheets=[wb["Dashboard"],wb["Credit Analysis"],wb["Scorecard Inputs"]]
wb.save("Credit_Risk_Dashboard.xlsx")
print("Saved Credit_Risk_Dashboard.xlsx")

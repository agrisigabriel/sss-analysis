"""
Build a visual dashboard-ready Excel file for the SSS analysis.
Output is structured so it can be plugged into Lovable to create a dashboard.

Channel mapping source: Sheet1 of 'Raw data 2025 2026 reservations.xlsx'
(row-level authoritative mapping from Status -> Source).
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import pandas as pd
import numpy as np
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.chart import BarChart, Reference, PieChart
from openpyxl.chart.label import DataLabelList
import warnings
warnings.filterwarnings('ignore')

# ============================================================
# DATA PREPARATION
# ============================================================

# Main reservations data (Sheet: excel_reservation_find (1))
df = pd.read_excel('Raw data 2025 2026 reservations.xlsx', sheet_name='excel_reservation_find (1)')
# Authoritative channel mapping (one row per reservation, aligned by row order)
mapping = pd.read_excel('Raw data 2025 2026 reservations.xlsx', sheet_name='Sheet1')
sss_list = pd.read_excel('SAME_STORE_SALES_LIST.xlsx')

# --- Join by unique Status value (simpler and robust) ---
status_to_source = (
    mapping[['Status', 'Source']]
    .drop_duplicates()
    .set_index('Status')['Source']
    .to_dict()
)
df['channel'] = df['Status'].map(status_to_source)

# Records mapped to '-' are non-revenue (Owner stays, maintenance, NPG, OFF, PGO, BOOST blocks)
# Records still NaN (unmapped) are flagged for audit

# --- Parse dates ---
df['creation_date'] = pd.to_datetime(df['Created'], format='mixed', dayfirst=False)
df['creation_year'] = df['creation_date'].dt.year

# --- Clean revenue ---
df['revenue'] = (
    df['Total'].astype(str)
    .str.replace('$', '', regex=False).str.replace(',', '', regex=False)
    .str.replace('\xa0', '', regex=False).str.strip()
)
df['revenue'] = pd.to_numeric(df['revenue'], errors='coerce').fillna(0)

# --- Extract booking status suffix (CO, BKD, CXL, MOD, BLK, CI, MDCI, NonBLK) ---
STATUS_SUFFIXES = ['CO','BKD','CXL','MOD','BLK','CI','MDCI','NonBLK']
def suffix(s):
    for sf in STATUS_SUFFIXES:
        if s.endswith(f'-{sf}'):
            return sf
    return 'OTHER'
df['booking_status'] = df['Status'].apply(suffix)

# --- Filter: keep only revenue-generating bookings ---
# - Drop '-' channel (owner/maintenance/internal)
# - Drop unmapped records
# - Drop blocked dates (BLK / NonBLK)
# - Drop zero-revenue cancellations (keep cancellation fees if revenue > 0)
df_clean = df[
    df['channel'].notna() &
    (df['channel'] != '-') &
    (~df['booking_status'].isin(['BLK','NonBLK'])) &
    ~((df['booking_status']=='CXL') & (df['revenue']<=0))
].drop_duplicates(subset=['Res #']).copy()

print(f"Rows after cleaning: {len(df_clean)}")
print(f"Channel distribution:\n{df_clean['channel'].value_counts()}")

# --- Split combined/double listings ---
COMBINED = {
    'Dragonfly and Flamingo':['Dragonfly','Flamingo'],
    'Fandango and Wayward Sun':['Fandango','Wayward Sun'],
    'Mimosa Beach and Jolly Roger':['Mimosa Beach','Jolly Roger'],
    'Sangria Sunset, Jolly Roger':['Sangria Sunset','Jolly Roger'],
    'Sangria Sunset, Jolly Roger, and Mimosa Beach':['Sangria Sunset','Jolly Roger','Mimosa Beach'],
}
rows = []
for _, r in df_clean.iterrows():
    if r['Room'] in COMBINED:
        comps = COMBINED[r['Room']]
        for c in comps:
            n = r.copy(); n['Room']=c; n['revenue']=r['revenue']/len(comps)
            n['is_combined']=True; rows.append(n)
    else:
        n = r.copy(); n['is_combined']=False; rows.append(n)
df_exp = pd.DataFrame(rows)

# --- Same-store set ---
sss_units = sss_list['Unit'].tolist()
segments = dict(zip(sss_list['Unit'], sss_list['Segment']))
individual = [u for u in sss_units if u not in COMBINED]
rooms_25 = set(df_exp[df_exp['creation_year']==2025]['Room'])
rooms_26 = set(df_exp[df_exp['creation_year']==2026]['Room'])
sss_props = [u for u in individual if u in rooms_25 and u in rooms_26]
df_sss = df_exp[df_exp['Room'].isin(sss_props)].copy()

# --- YTD cutoff ---
latest_26 = df_sss[df_sss['creation_year']==2026]['creation_date'].max()
cutoff_25 = pd.Timestamp(year=2025, month=latest_26.month, day=latest_26.day, hour=23, minute=59, second=59)
df_25 = df_sss[(df_sss['creation_year']==2025) & (df_sss['creation_date']<=cutoff_25)].copy()
df_26 = df_sss[df_sss['creation_year']==2026].copy()

# ============================================================
# AGGREGATE
# ============================================================
channels = ['Airbnb','Booking.com','VRBO','Direct Booking','Others']
prop_ch_25 = df_25.groupby(['Room','channel'])['revenue'].sum().unstack(fill_value=0)
prop_ch_26 = df_26.groupby(['Room','channel'])['revenue'].sum().unstack(fill_value=0)
for ch in channels:
    if ch not in prop_ch_25.columns: prop_ch_25[ch]=0
    if ch not in prop_ch_26.columns: prop_ch_26[ch]=0
prop_ch_25 = prop_ch_25[channels].reindex(sss_props, fill_value=0)
prop_ch_26 = prop_ch_26[channels].reindex(sss_props, fill_value=0)

# ============================================================
# BUILD THE WORKBOOK
# ============================================================
wb = Workbook()

FONT='Arial'
COLOR_HEADER_BG='1F3A5F'; COLOR_HEADER_FG='FFFFFF'
COLOR_ACCENT='2E86AB'
COLOR_BORDER='D0D7DE'
thin = Side(border_style='thin', color=COLOR_BORDER)
box = Border(left=thin, right=thin, top=thin, bottom=thin)

def h(cell):
    cell.font = Font(name=FONT, bold=True, color=COLOR_HEADER_FG, size=11)
    cell.fill = PatternFill('solid', start_color=COLOR_HEADER_BG)
    cell.alignment = Alignment(horizontal='center', vertical='center')
    cell.border = box
def title(cell, size=16):
    cell.font = Font(name=FONT, bold=True, color=COLOR_HEADER_BG, size=size)
    cell.alignment = Alignment(horizontal='left', vertical='center')
def lab(cell):
    cell.font = Font(name=FONT, bold=True, color='555555', size=10)
    cell.alignment = Alignment(horizontal='left', vertical='center')
def big(cell):
    cell.font = Font(name=FONT, bold=True, color=COLOR_HEADER_BG, size=20)
    cell.alignment = Alignment(horizontal='left', vertical='center')
def body(cell):
    cell.font = Font(name=FONT, size=10)
    cell.border = box
    cell.alignment = Alignment(horizontal='left', vertical='center')

# ------------------------------------------------------------
# SHEET 1: OVERVIEW
# ------------------------------------------------------------
ws = wb.active
ws.title = 'Overview'
ws.sheet_view.showGridLines = False

ws['A1']='Same Store Sales — YoY Performance Dashboard'
ws.merge_cells('A1:G1'); title(ws['A1'], size=18)
ws.row_dimensions[1].height = 30

ws['A2']=f"Comparable YTD window: Jan 1 – {latest_26.strftime('%b %d')}  |  2025 vs 2026  |  {len(sss_props)} same-store properties"
ws.merge_cells('A2:G2')
ws['A2'].font = Font(name=FONT, italic=True, color='666666', size=10)

ws['A4']='PORTFOLIO HEADLINE'; ws.merge_cells('A4:G4')
ws['A4'].font = Font(name=FONT, bold=True, color=COLOR_ACCENT, size=12)

for cell,text in [('A6','Revenue YTD 2025'),('C6','Revenue YTD 2026'),('E6','YoY Absolute'),('G6','YoY % Change')]:
    ws[cell]=text; lab(ws[cell])

ws['A7']="=SUM('Property Ranking'!C4:C1000)"
ws['C7']="=SUM('Property Ranking'!D4:D1000)"
ws['E7']="=C7-A7"
ws['G7']="=IFERROR((C7-A7)/A7,0)"
ws['A7'].number_format='"$"#,##0'
ws['C7'].number_format='"$"#,##0'
ws['E7'].number_format='"$"#,##0;[Red]("$"#,##0)'
ws['G7'].number_format='0.0%;[Red]-0.0%'
for c in ['A7','C7','E7','G7']: big(ws[c])

ws['A10']='BY SEGMENT'; ws.merge_cells('A10:G10')
ws['A10'].font = Font(name=FONT, bold=True, color=COLOR_ACCENT, size=12)

seg_headers = ['Segment','Properties','Revenue 2025','Revenue 2026','Abs. Change','% Change','# Pacing Behind']
for i,hh in enumerate(seg_headers):
    c=ws.cell(row=12,column=i+1,value=hh); h(c)

segs = sorted(set(segments[p] for p in sss_props))
for r_idx, seg in enumerate(segs, start=13):
    ws.cell(row=r_idx,column=1,value=seg)
    ws.cell(row=r_idx,column=2,value=f"=COUNTIF('Property Ranking'!B4:B1000,A{r_idx})")
    ws.cell(row=r_idx,column=3,value=f"=SUMIF('Property Ranking'!B4:B1000,A{r_idx},'Property Ranking'!C4:C1000)")
    ws.cell(row=r_idx,column=4,value=f"=SUMIF('Property Ranking'!B4:B1000,A{r_idx},'Property Ranking'!D4:D1000)")
    ws.cell(row=r_idx,column=5,value=f"=D{r_idx}-C{r_idx}")
    ws.cell(row=r_idx,column=6,value=f"=IFERROR((D{r_idx}-C{r_idx})/C{r_idx},0)")
    ws.cell(row=r_idx,column=7,value=f'=COUNTIFS(\'Property Ranking\'!B4:B1000,A{r_idx},\'Property Ranking\'!F4:F1000,"<0")')
    for col in range(1,8): body(ws.cell(row=r_idx,column=col))
    ws.cell(row=r_idx,column=3).number_format='"$"#,##0'
    ws.cell(row=r_idx,column=4).number_format='"$"#,##0'
    ws.cell(row=r_idx,column=5).number_format='"$"#,##0;[Red]("$"#,##0)'
    ws.cell(row=r_idx,column=6).number_format='0.0%;[Red]-0.0%'

total_row = 13 + len(segs)
ws.cell(row=total_row,column=1,value='TOTAL')
ws.cell(row=total_row,column=2,value=f"=SUM(B13:B{total_row-1})")
ws.cell(row=total_row,column=3,value=f"=SUM(C13:C{total_row-1})")
ws.cell(row=total_row,column=4,value=f"=SUM(D13:D{total_row-1})")
ws.cell(row=total_row,column=5,value=f"=D{total_row}-C{total_row}")
ws.cell(row=total_row,column=6,value=f"=IFERROR((D{total_row}-C{total_row})/C{total_row},0)")
ws.cell(row=total_row,column=7,value=f"=SUM(G13:G{total_row-1})")
for col in range(1,8):
    c=ws.cell(row=total_row,column=col)
    c.font=Font(name=FONT,bold=True,color='FFFFFF',size=10)
    c.fill=PatternFill('solid',start_color=COLOR_HEADER_BG)
    c.border=box
    c.alignment=Alignment(horizontal='left' if col==1 else 'right', vertical='center')
ws.cell(row=total_row,column=3).number_format='"$"#,##0'
ws.cell(row=total_row,column=4).number_format='"$"#,##0'
ws.cell(row=total_row,column=5).number_format='"$"#,##0;[Red]("$"#,##0)'
ws.cell(row=total_row,column=6).number_format='0.0%;[Red]-0.0%'

for col,w in {'A':24,'B':14,'C':18,'D':18,'E':16,'F':14,'G':18}.items():
    ws.column_dimensions[col].width=w

# ------------------------------------------------------------
# SHEET 2: YOY BY CHANNEL
# ------------------------------------------------------------
ws2 = wb.create_sheet('YoY by Channel')
ws2.sheet_view.showGridLines=False

ws2['A1']='YoY Performance by Channel'; ws2.merge_cells('A1:F1'); title(ws2['A1'],size=16)
ws2.row_dimensions[1].height=28
ws2['A2']='Revenue comparison for the YTD window, broken down by booking channel.'
ws2.merge_cells('A2:F2')
ws2['A2'].font=Font(name=FONT,italic=True,color='666666',size=10)

for i,hh in enumerate(['Channel','Revenue 2025','Revenue 2026','Abs. Change','% Change','Share 2026']):
    c=ws2.cell(row=4,column=i+1,value=hh); h(c)

ch_totals = pd.DataFrame({
    '2025': prop_ch_25.sum(),
    '2026': prop_ch_26.sum(),
}).reindex(channels).sort_values('2026', ascending=False)

for r_idx, ch in enumerate(ch_totals.index, start=5):
    ws2.cell(row=r_idx,column=1,value=ch)
    ws2.cell(row=r_idx,column=2,value=float(ch_totals.loc[ch,'2025']))
    ws2.cell(row=r_idx,column=3,value=float(ch_totals.loc[ch,'2026']))
    ws2.cell(row=r_idx,column=4,value=f"=C{r_idx}-B{r_idx}")
    ws2.cell(row=r_idx,column=5,value=f"=IFERROR((C{r_idx}-B{r_idx})/B{r_idx},0)")
    last_row=5+len(ch_totals)-1
    ws2.cell(row=r_idx,column=6,value=f"=IFERROR(C{r_idx}/SUM(C$5:C${last_row}),0)")
    for col in range(1,7): body(ws2.cell(row=r_idx,column=col))
    ws2.cell(row=r_idx,column=2).number_format='"$"#,##0'
    ws2.cell(row=r_idx,column=3).number_format='"$"#,##0'
    ws2.cell(row=r_idx,column=4).number_format='"$"#,##0;[Red]("$"#,##0)'
    ws2.cell(row=r_idx,column=5).number_format='0.0%;[Red]-0.0%'
    ws2.cell(row=r_idx,column=6).number_format='0.0%'

ch_total_row=5+len(ch_totals)
ws2.cell(row=ch_total_row,column=1,value='TOTAL')
ws2.cell(row=ch_total_row,column=2,value=f"=SUM(B5:B{ch_total_row-1})")
ws2.cell(row=ch_total_row,column=3,value=f"=SUM(C5:C{ch_total_row-1})")
ws2.cell(row=ch_total_row,column=4,value=f"=C{ch_total_row}-B{ch_total_row}")
ws2.cell(row=ch_total_row,column=5,value=f"=IFERROR((C{ch_total_row}-B{ch_total_row})/B{ch_total_row},0)")
ws2.cell(row=ch_total_row,column=6,value=f"=SUM(F5:F{ch_total_row-1})")
for col in range(1,7):
    c=ws2.cell(row=ch_total_row,column=col)
    c.font=Font(name=FONT,bold=True,color='FFFFFF',size=10)
    c.fill=PatternFill('solid',start_color=COLOR_HEADER_BG)
    c.border=box
    c.alignment=Alignment(horizontal='left' if col==1 else 'right', vertical='center')
ws2.cell(row=ch_total_row,column=2).number_format='"$"#,##0'
ws2.cell(row=ch_total_row,column=3).number_format='"$"#,##0'
ws2.cell(row=ch_total_row,column=4).number_format='"$"#,##0;[Red]("$"#,##0)'
ws2.cell(row=ch_total_row,column=5).number_format='0.0%;[Red]-0.0%'
ws2.cell(row=ch_total_row,column=6).number_format='0.0%'

chart = BarChart(); chart.type='bar'; chart.style=11
chart.title='Revenue by Channel — 2025 vs 2026'
chart.y_axis.title='Channel'; chart.x_axis.title='Revenue ($)'
data=Reference(ws2,min_col=2,max_col=3,min_row=4,max_row=4+len(ch_totals))
cats=Reference(ws2,min_col=1,min_row=5,max_row=4+len(ch_totals))
chart.add_data(data,titles_from_data=True); chart.set_categories(cats)
chart.height=10; chart.width=18
ws2.add_chart(chart,'H4')

pie = PieChart(); pie.title='2026 Revenue Share by Channel'
pie_data=Reference(ws2,min_col=3,min_row=4,max_row=4+len(ch_totals))
pie_cats=Reference(ws2,min_col=1,min_row=5,max_row=4+len(ch_totals))
pie.add_data(pie_data,titles_from_data=True); pie.set_categories(pie_cats)
pie.height=9; pie.width=12
pie.dataLabels=DataLabelList(showPercent=True)
ws2.add_chart(pie,'H22')

for col,w in {'A':22,'B':16,'C':16,'D':16,'E':14,'F':14}.items():
    ws2.column_dimensions[col].width=w

ws2.conditional_formatting.add(
    f'E5:E{4+len(ch_totals)}',
    ColorScaleRule(start_type='min',start_color='E74C3C',
                   mid_type='num',mid_value=0,mid_color='FFFFFF',
                   end_type='max',end_color='2ECC71')
)

# ------------------------------------------------------------
# SHEET 3: PROPERTY RANKING
# ------------------------------------------------------------
ws3 = wb.create_sheet('Property Ranking')
ws3.sheet_view.showGridLines=False

ws3['A1']='Property Ranking — Worst to Best YoY'; ws3.merge_cells('A1:H1'); title(ws3['A1'],size=16)
ws3.row_dimensions[1].height=28
ws3['A2']='Same-store properties ranked by % change. Red = pacing behind, Green = pacing ahead.'
ws3.merge_cells('A2:H2')
ws3['A2'].font=Font(name=FONT,italic=True,color='666666',size=10)

for i,hh in enumerate(['Property','Segment','Revenue 2025','Revenue 2026','Abs. Change','% Change','Pacing Status','Dominant Channel']):
    c=ws3.cell(row=3,column=i+1,value=hh); h(c)

sss_df = pd.DataFrame({
    'Segment':[segments[p] for p in sss_props],
    'Rev_2025':[prop_ch_25.loc[p].sum() for p in sss_props],
    'Rev_2026':[prop_ch_26.loc[p].sum() for p in sss_props],
}, index=sss_props)
sss_df['Abs']=sss_df['Rev_2026']-sss_df['Rev_2025']
sss_df['Pct']=np.where(sss_df['Rev_2025']>0, sss_df['Abs']/sss_df['Rev_2025'], np.inf)
sss_df=sss_df.sort_values('Pct', ascending=True)
def dom(p):
    row=prop_ch_26.loc[p]
    return 'N/A' if row.sum()==0 else row.idxmax()
sss_df['Dominant']=sss_df.index.map(dom)

for r_idx,(prop,row) in enumerate(sss_df.iterrows(), start=4):
    ws3.cell(row=r_idx,column=1,value=prop)
    ws3.cell(row=r_idx,column=2,value=row['Segment'])
    ws3.cell(row=r_idx,column=3,value=float(row['Rev_2025']))
    ws3.cell(row=r_idx,column=4,value=float(row['Rev_2026']))
    ws3.cell(row=r_idx,column=5,value=f"=D{r_idx}-C{r_idx}")
    ws3.cell(row=r_idx,column=6,value=f'=IF(C{r_idx}=0,"new",IFERROR((D{r_idx}-C{r_idx})/C{r_idx},0))')
    ws3.cell(row=r_idx,column=7,value=(f'=IF(C{r_idx}=0,"New in 2026",'
                                       f'IF(F{r_idx}>0.1,"Ahead (>10%)",'
                                       f'IF(F{r_idx}>0,"Ahead (0-10%)",'
                                       f'IF(F{r_idx}>-0.1,"Behind (0-10%)","Behind (>10%)"))))'))
    ws3.cell(row=r_idx,column=8,value=row['Dominant'])
    for col in range(1,9): body(ws3.cell(row=r_idx,column=col))
    ws3.cell(row=r_idx,column=3).number_format='"$"#,##0'
    ws3.cell(row=r_idx,column=4).number_format='"$"#,##0'
    ws3.cell(row=r_idx,column=5).number_format='"$"#,##0;[Red]("$"#,##0)'
    ws3.cell(row=r_idx,column=6).number_format='0.0%;[Red]-0.0%'

last_row3 = 4+len(sss_df)-1
tr=last_row3+1
ws3.cell(row=tr,column=1,value='TOTAL'); ws3.cell(row=tr,column=2,value='')
ws3.cell(row=tr,column=3,value=f"=SUM(C4:C{last_row3})")
ws3.cell(row=tr,column=4,value=f"=SUM(D4:D{last_row3})")
ws3.cell(row=tr,column=5,value=f"=D{tr}-C{tr}")
ws3.cell(row=tr,column=6,value=f"=IFERROR((D{tr}-C{tr})/C{tr},0)")
ws3.cell(row=tr,column=7,value=''); ws3.cell(row=tr,column=8,value='')
for col in range(1,9):
    c=ws3.cell(row=tr,column=col)
    c.font=Font(name=FONT,bold=True,color='FFFFFF',size=10)
    c.fill=PatternFill('solid',start_color=COLOR_HEADER_BG)
    c.border=box
    c.alignment=Alignment(horizontal='left' if col in (1,2,7,8) else 'right', vertical='center')
ws3.cell(row=tr,column=3).number_format='"$"#,##0'
ws3.cell(row=tr,column=4).number_format='"$"#,##0'
ws3.cell(row=tr,column=5).number_format='"$"#,##0;[Red]("$"#,##0)'
ws3.cell(row=tr,column=6).number_format='0.0%;[Red]-0.0%'

ws3.conditional_formatting.add(f'E4:E{last_row3}',
    DataBarRule(start_type='min',end_type='max',color='2E86AB'))
ws3.conditional_formatting.add(f'F4:F{last_row3}',
    ColorScaleRule(start_type='min',start_color='E74C3C',
                   mid_type='num',mid_value=0,mid_color='FFFFFF',
                   end_type='max',end_color='2ECC71'))

for col,w in {'A':28,'B':20,'C':16,'D':16,'E':16,'F':14,'G':20,'H':20}.items():
    ws3.column_dimensions[col].width=w
ws3.freeze_panes='A4'

# ------------------------------------------------------------
# SHEET 4: DETAIL (property x channel, flat)
# ------------------------------------------------------------
ws4 = wb.create_sheet('Detail')
ws4.sheet_view.showGridLines=False

ws4['A1']='Property × Channel Detail (2025 and 2026)'
ws4.merge_cells('A1:G1'); title(ws4['A1'],size=14)
ws4.row_dimensions[1].height=24
ws4['A2']='Flat dataset ready to be consumed by Lovable / BI tools.'
ws4.merge_cells('A2:G2')
ws4['A2'].font=Font(name=FONT,italic=True,color='666666',size=10)

for i,hh in enumerate(['Property','Segment','Channel','Revenue 2025','Revenue 2026','Abs. Change','% Change']):
    c=ws4.cell(row=4,column=i+1,value=hh); h(c)

dr=5
for prop in sss_df.index:
    for ch in channels:
        v25=float(prop_ch_25.loc[prop,ch])
        v26=float(prop_ch_26.loc[prop,ch])
        ws4.cell(row=dr,column=1,value=prop)
        ws4.cell(row=dr,column=2,value=segments[prop])
        ws4.cell(row=dr,column=3,value=ch)
        ws4.cell(row=dr,column=4,value=v25)
        ws4.cell(row=dr,column=5,value=v26)
        ws4.cell(row=dr,column=6,value=f"=E{dr}-D{dr}")
        ws4.cell(row=dr,column=7,value=f"=IFERROR((E{dr}-D{dr})/D{dr},0)")
        for col in range(1,8): body(ws4.cell(row=dr,column=col))
        ws4.cell(row=dr,column=4).number_format='"$"#,##0'
        ws4.cell(row=dr,column=5).number_format='"$"#,##0'
        ws4.cell(row=dr,column=6).number_format='"$"#,##0;[Red]("$"#,##0)'
        ws4.cell(row=dr,column=7).number_format='0.0%;[Red]-0.0%'
        dr+=1

for col,w in {'A':28,'B':20,'C':18,'D':14,'E':14,'F':14,'G':12}.items():
    ws4.column_dimensions[col].width=w
ws4.freeze_panes='A5'

# ============================================================
OUTPUT='SSS_Dashboard.xlsx'
wb.save(OUTPUT)
print(f'Saved: {OUTPUT}')

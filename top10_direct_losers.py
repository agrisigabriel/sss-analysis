"""
Top 10 SSS units with the biggest decline in Direct Booking (website) activity.

Scope:
  - Same-store set only (41 properties with activity in both 2025 and 2026)
  - Direct Booking channel only
  - Comparable YTD window (Jan 1 - Apr 13 both years)

Metrics per unit:
  - # Reservations (bookings) 2025 vs 2026
  - Booked nights 2025 vs 2026
  - Revenue 2025 vs 2026

Output: adds 'Top 10 Website Losses' sheet to SSS_Dashboard.xlsx
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.chart import BarChart, Reference
import warnings
warnings.filterwarnings('ignore')

# ============================================================
# LOAD & CLEAN (same pipeline)
# ============================================================
df = pd.read_excel('Raw data 2025 2026 reservations.xlsx', sheet_name='excel_reservation_find (1)')
mapping = pd.read_excel('Raw data 2025 2026 reservations.xlsx', sheet_name='Sheet1')
sss_list = pd.read_excel('SAME_STORE_SALES_LIST.xlsx')

status_to_source = mapping[['Status','Source']].drop_duplicates().set_index('Status')['Source'].to_dict()
df['channel'] = df['Status'].map(status_to_source)
df['creation_date'] = pd.to_datetime(df['Created'], format='mixed', dayfirst=False)
df['creation_year'] = df['creation_date'].dt.year
df['creation_doy']  = df['creation_date'].dt.dayofyear
df['revenue'] = (df['Total'].astype(str)
    .str.replace('$','',regex=False).str.replace(',','',regex=False)
    .str.replace('\xa0','',regex=False).str.strip())
df['revenue'] = pd.to_numeric(df['revenue'], errors='coerce').fillna(0)
df['nights']  = pd.to_numeric(df['Nts'], errors='coerce').fillna(0).astype(int)

STATUS_SUFFIXES=['CO','BKD','CXL','MOD','BLK','CI','MDCI','NonBLK']
def suffix(s):
    for sf in STATUS_SUFFIXES:
        if s.endswith(f'-{sf}'): return sf
    return 'OTHER'
df['booking_status'] = df['Status'].apply(suffix)

df_clean = df[
    df['channel'].notna() & (df['channel']!='-') &
    (~df['booking_status'].isin(['BLK','NonBLK'])) &
    ~((df['booking_status']=='CXL') & (df['revenue']<=0))
].drop_duplicates(subset=['Res #']).copy()

# --- Split combined listings (so metrics align with SSS definition) ---
COMBINED = {
    'Dragonfly and Flamingo':['Dragonfly','Flamingo'],
    'Fandango and Wayward Sun':['Fandango','Wayward Sun'],
    'Mimosa Beach and Jolly Roger':['Mimosa Beach','Jolly Roger'],
    'Sangria Sunset, Jolly Roger':['Sangria Sunset','Jolly Roger'],
    'Sangria Sunset, Jolly Roger, and Mimosa Beach':['Sangria Sunset','Jolly Roger','Mimosa Beach'],
}
rows=[]
for _, r in df_clean.iterrows():
    if r['Room'] in COMBINED:
        comps = COMBINED[r['Room']]
        for c in comps:
            n = r.copy(); n['Room']=c
            n['revenue']=r['revenue']/len(comps)
            n['nights']=r['nights']/len(comps)  # split nights too
            # For reservation count: split bookings equally (0.5 each for a pair)
            n['res_fraction'] = 1.0/len(comps)
            rows.append(n)
    else:
        n = r.copy(); n['res_fraction']=1.0; rows.append(n)
df_exp = pd.DataFrame(rows)

# --- Same-store set ---
sss_units = sss_list['Unit'].tolist()
segments = dict(zip(sss_list['Unit'], sss_list['Segment']))
individual = [u for u in sss_units if u not in COMBINED]
rooms_25 = set(df_exp[df_exp['creation_year']==2025]['Room'])
rooms_26 = set(df_exp[df_exp['creation_year']==2026]['Room'])
sss_props = [u for u in individual if u in rooms_25 and u in rooms_26]

# --- YTD cutoff ---
latest_26 = df_exp[df_exp['creation_year']==2026]['creation_date'].max()
cutoff_doy = latest_26.timetuple().tm_yday

# --- Filter to SSS + Direct Booking + YTD ---
db_sss = df_exp[
    (df_exp['Room'].isin(sss_props)) &
    (df_exp['channel']=='Direct Booking') &
    (
        ((df_exp['creation_year']==2025) & (df_exp['creation_doy']<=cutoff_doy)) |
        (df_exp['creation_year']==2026)
    )
].copy()

print(f"YTD window: Jan 1 - {latest_26.strftime('%b %d')}")
print(f"SSS Direct Booking records: 2025={len(db_sss[db_sss['creation_year']==2025])}, "
      f"2026={len(db_sss[db_sss['creation_year']==2026])}")

# --- Aggregate per unit per year ---
def agg(year):
    d = db_sss[db_sss['creation_year']==year]
    return d.groupby('Room').agg(
        reservations=('res_fraction','sum'),  # fractional for combined bookings
        nights=('nights','sum'),
        revenue=('revenue','sum'),
    )

a25 = agg(2025); a26 = agg(2026)

# Union all SSS props (fill 0 for no-activity)
all_sss = sorted(sss_props)
a25 = a25.reindex(all_sss, fill_value=0)
a26 = a26.reindex(all_sss, fill_value=0)

# --- Build comparison frame ---
cmp_df = pd.DataFrame(index=all_sss)
cmp_df['Segment']          = [segments[p] for p in all_sss]
cmp_df['Reservations_25']  = a25['reservations']
cmp_df['Reservations_26']  = a26['reservations']
cmp_df['Reservations_Δ']   = cmp_df['Reservations_26'] - cmp_df['Reservations_25']
cmp_df['Nights_25']        = a25['nights']
cmp_df['Nights_26']        = a26['nights']
cmp_df['Nights_Δ']         = cmp_df['Nights_26'] - cmp_df['Nights_25']
cmp_df['Revenue_25']       = a25['revenue']
cmp_df['Revenue_26']       = a26['revenue']
cmp_df['Revenue_Δ']        = cmp_df['Revenue_26'] - cmp_df['Revenue_25']
cmp_df['Revenue_Pct']      = np.where(cmp_df['Revenue_25']>0,
                                       cmp_df['Revenue_Δ']/cmp_df['Revenue_25'], 0)

# Top 10 by biggest drop in reservations (primary metric per user's wording: "bookings")
top10 = cmp_df.sort_values('Reservations_Δ', ascending=True).head(10)

print()
print("Top 10 SSS units with biggest drop in Direct Booking reservations:")
print(top10[['Reservations_25','Reservations_26','Reservations_Δ',
             'Nights_Δ','Revenue_Δ','Revenue_Pct']].to_string())

# ============================================================
# WRITE TO WORKBOOK
# ============================================================
wb = load_workbook('SSS_Dashboard.xlsx')
if 'Top 10 Website Losses' in wb.sheetnames:
    del wb['Top 10 Website Losses']

# Style helpers
FONT='Arial'
COLOR_HEADER_BG='1F3A5F'; COLOR_HEADER_FG='FFFFFF'; COLOR_ACCENT='2E86AB'
COLOR_BORDER='D0D7DE'
thin = Side(border_style='thin', color=COLOR_BORDER)
box = Border(left=thin, right=thin, top=thin, bottom=thin)

def h(c):
    c.font=Font(name=FONT,bold=True,color=COLOR_HEADER_FG,size=11)
    c.fill=PatternFill('solid',start_color=COLOR_HEADER_BG)
    c.alignment=Alignment(horizontal='center',vertical='center',wrap_text=True); c.border=box
def title(c,size=16):
    c.font=Font(name=FONT,bold=True,color=COLOR_HEADER_BG,size=size)
    c.alignment=Alignment(horizontal='left',vertical='center')
def body(c):
    c.font=Font(name=FONT,size=10); c.border=box
    c.alignment=Alignment(horizontal='left',vertical='center')
def total_fmt(c, align='right'):
    c.font=Font(name=FONT,bold=True,color='FFFFFF',size=10)
    c.fill=PatternFill('solid',start_color=COLOR_HEADER_BG); c.border=box
    c.alignment=Alignment(horizontal=align,vertical='center')

ws = wb.create_sheet('Top 10 Website Losses', 3)
ws.sheet_view.showGridLines=False

ws['A1']='Top 10 SSS Units — Biggest Direct Booking (Website) Decline'
ws.merge_cells('A1:K1'); title(ws['A1'],size=16); ws.row_dimensions[1].height=30

ws['A2']=(f'Same-store set (41 properties). Direct Booking channel only. '
          f'Comparable YTD: Jan 1 – {latest_26.strftime("%b %d")}. '
          f'Ranked by drop in number of reservations.')
ws.merge_cells('A2:K2')
ws['A2'].font=Font(name=FONT,italic=True,color='666666',size=10)

# ----- TOP 10 TABLE -----
hdrs = ['Rank','Property','Segment',
        'Bookings 2025','Bookings 2026','Δ Bookings',
        'Nights 2025','Nights 2026','Δ Nights',
        'Revenue 2025','Revenue 2026','Δ Revenue','Δ % Rev']
# Adjust column count
for i,hh in enumerate(hdrs):
    c=ws.cell(row=4,column=i+1,value=hh); h(c)

for r_idx,(prop,row) in enumerate(top10.iterrows(), start=5):
    rank = r_idx - 4
    ws.cell(row=r_idx,column=1,value=rank)
    ws.cell(row=r_idx,column=2,value=prop)
    ws.cell(row=r_idx,column=3,value=row['Segment'])
    # Bookings (reservations) - may be fractional for combined listings, show as 0.5 etc
    ws.cell(row=r_idx,column=4,value=float(row['Reservations_25']))
    ws.cell(row=r_idx,column=5,value=float(row['Reservations_26']))
    ws.cell(row=r_idx,column=6,value=f"=E{r_idx}-D{r_idx}")
    ws.cell(row=r_idx,column=7,value=float(row['Nights_25']))
    ws.cell(row=r_idx,column=8,value=float(row['Nights_26']))
    ws.cell(row=r_idx,column=9,value=f"=H{r_idx}-G{r_idx}")
    ws.cell(row=r_idx,column=10,value=float(row['Revenue_25']))
    ws.cell(row=r_idx,column=11,value=float(row['Revenue_26']))
    ws.cell(row=r_idx,column=12,value=f"=K{r_idx}-J{r_idx}")
    ws.cell(row=r_idx,column=13,value=f"=IFERROR((K{r_idx}-J{r_idx})/J{r_idx},0)")

    for col in range(1,14): body(ws.cell(row=r_idx,column=col))
    for col in [4,5]: ws.cell(row=r_idx,column=col).number_format='0.0'
    ws.cell(row=r_idx,column=6).number_format='0.0;[Red]-0.0'
    for col in [7,8]: ws.cell(row=r_idx,column=col).number_format='0.0'
    ws.cell(row=r_idx,column=9).number_format='0.0;[Red]-0.0'
    for col in [10,11]: ws.cell(row=r_idx,column=col).number_format='"$"#,##0'
    ws.cell(row=r_idx,column=12).number_format='"$"#,##0;[Red]("$"#,##0)'
    ws.cell(row=r_idx,column=13).number_format='0.0%;[Red]-0.0%'

# Totals row
tr=15
ws.cell(row=tr,column=1,value='TOP 10 TOTAL'); ws.merge_cells(start_row=tr,start_column=1,end_row=tr,end_column=3)
ws.cell(row=tr,column=4,value=f"=SUM(D5:D14)")
ws.cell(row=tr,column=5,value=f"=SUM(E5:E14)")
ws.cell(row=tr,column=6,value=f"=E{tr}-D{tr}")
ws.cell(row=tr,column=7,value=f"=SUM(G5:G14)")
ws.cell(row=tr,column=8,value=f"=SUM(H5:H14)")
ws.cell(row=tr,column=9,value=f"=H{tr}-G{tr}")
ws.cell(row=tr,column=10,value=f"=SUM(J5:J14)")
ws.cell(row=tr,column=11,value=f"=SUM(K5:K14)")
ws.cell(row=tr,column=12,value=f"=K{tr}-J{tr}")
ws.cell(row=tr,column=13,value=f"=IFERROR((K{tr}-J{tr})/J{tr},0)")
for col in range(1,14): total_fmt(ws.cell(row=tr,column=col),'left' if col==1 else 'right')
for col in [4,5,7,8]: ws.cell(row=tr,column=col).number_format='0.0'
ws.cell(row=tr,column=6).number_format='0.0;[Red]-0.0'
ws.cell(row=tr,column=9).number_format='0.0;[Red]-0.0'
for col in [10,11]: ws.cell(row=tr,column=col).number_format='"$"#,##0'
ws.cell(row=tr,column=12).number_format='"$"#,##0;[Red]("$"#,##0)'
ws.cell(row=tr,column=13).number_format='0.0%;[Red]-0.0%'

# Data bars on Δ Bookings column
ws.conditional_formatting.add('F5:F14',
    DataBarRule(start_type='min',end_type='max',color='E74C3C'))

# ----- COMPARISON BLOCK: Top 10 vs Total Portfolio Direct drop -----
c_row = tr + 3
ws.cell(row=c_row,column=1,value='CONTEXT: Where this loss fits in the full SSS portfolio')
ws.merge_cells(start_row=c_row,start_column=1,end_row=c_row,end_column=13)
ws.cell(row=c_row,column=1).font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)

total_res_25 = cmp_df['Reservations_25'].sum()
total_res_26 = cmp_df['Reservations_26'].sum()
total_rev_25 = cmp_df['Revenue_25'].sum()
total_rev_26 = cmp_df['Revenue_26'].sum()

top10_res_25 = top10['Reservations_25'].sum()
top10_res_26 = top10['Reservations_26'].sum()
top10_rev_25 = top10['Revenue_25'].sum()
top10_rev_26 = top10['Revenue_26'].sum()

ctx_hdrs = ['Scope','Bookings 2025','Bookings 2026','Δ Bookings','Revenue 2025','Revenue 2026','Δ Revenue','Δ %']
for i,hh in enumerate(ctx_hdrs):
    c=ws.cell(row=c_row+2,column=i+1,value=hh); h(c)

# Top 10 row
r=c_row+3
ws.cell(row=r,column=1,value='Top 10 losing units')
ws.cell(row=r,column=2,value=float(top10_res_25))
ws.cell(row=r,column=3,value=float(top10_res_26))
ws.cell(row=r,column=4,value=f"=C{r}-B{r}")
ws.cell(row=r,column=5,value=float(top10_rev_25))
ws.cell(row=r,column=6,value=float(top10_rev_26))
ws.cell(row=r,column=7,value=f"=F{r}-E{r}")
ws.cell(row=r,column=8,value=f"=IFERROR((F{r}-E{r})/E{r},0)")

# SSS total row
r2=r+1
ws.cell(row=r2,column=1,value='All 41 SSS units')
ws.cell(row=r2,column=2,value=float(total_res_25))
ws.cell(row=r2,column=3,value=float(total_res_26))
ws.cell(row=r2,column=4,value=f"=C{r2}-B{r2}")
ws.cell(row=r2,column=5,value=float(total_rev_25))
ws.cell(row=r2,column=6,value=float(total_rev_26))
ws.cell(row=r2,column=7,value=f"=F{r2}-E{r2}")
ws.cell(row=r2,column=8,value=f"=IFERROR((F{r2}-E{r2})/E{r2},0)")

# Top 10 share of SSS drop
r3=r2+1
ws.cell(row=r3,column=1,value='Top 10 share of total drop')
ws.cell(row=r3,column=2,value='')
ws.cell(row=r3,column=3,value='')
ws.cell(row=r3,column=4,value=f"=IFERROR(D{r}/D{r2},0)")
ws.cell(row=r3,column=5,value='')
ws.cell(row=r3,column=6,value='')
ws.cell(row=r3,column=7,value=f"=IFERROR(G{r}/G{r2},0)")
ws.cell(row=r3,column=8,value='')

for rr in [r,r2,r3]:
    for col in range(1,9): body(ws.cell(row=rr,column=col))
    for col in [2,3]: ws.cell(row=rr,column=col).number_format='0.0'
    ws.cell(row=rr,column=4).number_format='0.0;[Red]-0.0' if rr!=r3 else '0.0%;[Red]-0.0%'
    for col in [5,6]: ws.cell(row=rr,column=col).number_format='"$"#,##0'
    ws.cell(row=rr,column=7).number_format='"$"#,##0;[Red]("$"#,##0)' if rr!=r3 else '0.0%;[Red]-0.0%'
    ws.cell(row=rr,column=8).number_format='0.0%;[Red]-0.0%'

# Column widths
widths = {'A':8,'B':30,'C':18,'D':14,'E':14,'F':13,'G':13,'H':13,'I':12,
          'J':14,'K':14,'L':14,'M':12}
for col,w in widths.items():
    ws.column_dimensions[col].width=w

# Chart: bar chart of top 10 decline in bookings
chart = BarChart(); chart.type='bar'; chart.style=11
chart.title='Top 10 Decline in Direct Bookings (count)'
chart.y_axis.title='Property'
chart.x_axis.title='Δ Bookings (2026 - 2025)'
data = Reference(ws, min_col=6, max_col=6, min_row=4, max_row=14)
cats = Reference(ws, min_col=2, min_row=5, max_row=14)
chart.add_data(data, titles_from_data=True)
chart.set_categories(cats)
chart.height=12; chart.width=18
ws.add_chart(chart, f'A{c_row+8}')

wb.save('SSS_Dashboard.xlsx')
print('Saved: SSS_Dashboard.xlsx')
print('Sheets:', wb.sheetnames)

"""
Direct Booking deep-dive — ALL units (not just SSS set), same YTD window.

Metrics:
  - Total revenue
  - # reservations
  - Total booked nights
  - Revenue / reservation (avg booking value, ABV)
  - Revenue / night (ADR proxy)

Comparison: YTD 2025 vs YTD 2026 (same cutoff date).
Output: adds two sheets to SSS_Dashboard.xlsx
  - 'Direct Booking Summary'  -> portfolio headline
  - 'Direct Booking by Unit'  -> per-property breakdown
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
# LOAD & CLEAN (same logic as dashboard, but keep all units)
# ============================================================
df = pd.read_excel('Raw data 2025 2026 reservations.xlsx', sheet_name='excel_reservation_find (1)')
mapping = pd.read_excel('Raw data 2025 2026 reservations.xlsx', sheet_name='Sheet1')
status_to_source = mapping[['Status','Source']].drop_duplicates().set_index('Status')['Source'].to_dict()
df['channel'] = df['Status'].map(status_to_source)

df['creation_date'] = pd.to_datetime(df['Created'], format='mixed', dayfirst=False)
df['creation_year'] = df['creation_date'].dt.year
df['revenue'] = (df['Total'].astype(str)
    .str.replace('$','',regex=False).str.replace(',','',regex=False)
    .str.replace('\xa0','',regex=False).str.strip())
df['revenue'] = pd.to_numeric(df['revenue'], errors='coerce').fillna(0)
df['nights'] = pd.to_numeric(df['Nts'], errors='coerce').fillna(0).astype(int)

STATUS_SUFFIXES=['CO','BKD','CXL','MOD','BLK','CI','MDCI','NonBLK']
def suffix(s):
    for sf in STATUS_SUFFIXES:
        if s.endswith(f'-{sf}'): return sf
    return 'OTHER'
df['booking_status'] = df['Status'].apply(suffix)

# Filter
df_clean = df[
    df['channel'].notna() & (df['channel']!='-') &
    (~df['booking_status'].isin(['BLK','NonBLK'])) &
    ~((df['booking_status']=='CXL') & (df['revenue']<=0))
].drop_duplicates(subset=['Res #']).copy()

# ============================================================
# FOCUS: Direct Booking only, same YTD cutoff as dashboard
# ============================================================
db = df_clean[df_clean['channel']=='Direct Booking'].copy()

# Use latest 2026 date across the ENTIRE clean dataset as the cutoff
# (so the window matches the rest of the dashboard, not just DB activity)
latest_26 = df_clean[df_clean['creation_year']==2026]['creation_date'].max()
cutoff_25 = pd.Timestamp(year=2025, month=latest_26.month, day=latest_26.day,
                          hour=23, minute=59, second=59)

db_25 = db[(db['creation_year']==2025) & (db['creation_date']<=cutoff_25)].copy()
db_26 = db[db['creation_year']==2026].copy()

print(f"YTD window: Jan 1 -> {latest_26.strftime('%b %d')}")
print(f"Direct Booking reservations 2025: {len(db_25)}")
print(f"Direct Booking reservations 2026: {len(db_26)}")
print()

# ============================================================
# PORTFOLIO-LEVEL METRICS
# ============================================================
def agg(d):
    return {
        'revenue': d['revenue'].sum(),
        'reservations': len(d),
        'nights': d['nights'].sum(),
        'units': d['Room'].nunique(),
    }
m25 = agg(db_25); m26 = agg(db_26)
print(f"2025: {m25}")
print(f"2026: {m26}")
print()

# ============================================================
# PER-UNIT METRICS
# ============================================================
def per_unit(d):
    return d.groupby('Room').agg(
        revenue=('revenue','sum'),
        reservations=('revenue','count'),
        nights=('nights','sum'),
    )

u25 = per_unit(db_25); u26 = per_unit(db_26)

# All units that had DB activity in either year
all_units = sorted(set(u25.index) | set(u26.index))
u25 = u25.reindex(all_units, fill_value=0)
u26 = u26.reindex(all_units, fill_value=0)

unit_df = pd.DataFrame(index=all_units)
unit_df['Revenue_2025']       = u25['revenue']
unit_df['Revenue_2026']       = u26['revenue']
unit_df['Reservations_2025']  = u25['reservations']
unit_df['Reservations_2026']  = u26['reservations']
unit_df['Nights_2025']        = u25['nights']
unit_df['Nights_2026']        = u26['nights']

# ============================================================
# WRITE TO WORKBOOK (append to existing SSS_Dashboard.xlsx)
# ============================================================
wb = load_workbook('SSS_Dashboard.xlsx')

# Drop existing sheets if they exist (so re-runs overwrite)
for sn in ['Direct Booking Summary','Direct Booking by Unit']:
    if sn in wb.sheetnames: del wb[sn]

# Style helpers
FONT='Arial'
COLOR_HEADER_BG='1F3A5F'; COLOR_HEADER_FG='FFFFFF'
COLOR_ACCENT='2E86AB'; COLOR_BORDER='D0D7DE'
thin = Side(border_style='thin', color=COLOR_BORDER)
box = Border(left=thin, right=thin, top=thin, bottom=thin)

def h(c):
    c.font=Font(name=FONT,bold=True,color=COLOR_HEADER_FG,size=11)
    c.fill=PatternFill('solid',start_color=COLOR_HEADER_BG)
    c.alignment=Alignment(horizontal='center',vertical='center'); c.border=box
def title(c,size=16):
    c.font=Font(name=FONT,bold=True,color=COLOR_HEADER_BG,size=size)
    c.alignment=Alignment(horizontal='left',vertical='center')
def lab(c):
    c.font=Font(name=FONT,bold=True,color='555555',size=10)
    c.alignment=Alignment(horizontal='left',vertical='center')
def big(c):
    c.font=Font(name=FONT,bold=True,color=COLOR_HEADER_BG,size=18)
    c.alignment=Alignment(horizontal='left',vertical='center')
def body(c):
    c.font=Font(name=FONT,size=10); c.border=box
    c.alignment=Alignment(horizontal='left',vertical='center')

# ------------------------------------------------------------
# SHEET: DIRECT BOOKING SUMMARY
# ------------------------------------------------------------
ws = wb.create_sheet('Direct Booking Summary', 1)  # insert after Overview
ws.sheet_view.showGridLines=False

ws['A1']='Direct Booking — Portfolio-Wide Performance'
ws.merge_cells('A1:F1'); title(ws['A1'],size=18); ws.row_dimensions[1].height=30

ws['A2']=(f"All units (not just SSS). Comparable YTD: Jan 1 – {latest_26.strftime('%b %d')}  |  "
          f"Channel: Direct Booking (STA) only")
ws.merge_cells('A2:F2')
ws['A2'].font=Font(name=FONT,italic=True,color='666666',size=10)

# KPI headline
ws['A4']='HEADLINE METRICS'; ws.merge_cells('A4:F4')
ws['A4'].font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)

# Table layout
#       B=2025   C=2026   D=Δ Abs   E=Δ %
headers = ['Metric','2025','2026','Abs. Change','% Change']
for i,hh in enumerate(headers):
    c=ws.cell(row=6,column=i+1,value=hh); h(c)

rows = [
    ('Total Revenue',            m25['revenue'],        m26['revenue'],        'currency'),
    ('# Reservations',           m25['reservations'],   m26['reservations'],   'int'),
    ('Total Booked Nights',      m25['nights'],         m26['nights'],         'int'),
    ('# Units with DB Activity', m25['units'],          m26['units'],          'int'),
    ('Revenue / Reservation (avg booking value)', None, None, 'currency_formula'),
    ('Revenue / Night (ADR proxy)',               None, None, 'currency_formula'),
    ('Nights / Reservation (avg length of stay)', None, None, 'decimal_formula'),
]

for r_idx,(label,v25,v26,kind) in enumerate(rows, start=7):
    ws.cell(row=r_idx,column=1,value=label)
    if kind == 'currency':
        ws.cell(row=r_idx,column=2,value=float(v25))
        ws.cell(row=r_idx,column=3,value=float(v26))
        ws.cell(row=r_idx,column=2).number_format='"$"#,##0'
        ws.cell(row=r_idx,column=3).number_format='"$"#,##0'
    elif kind == 'int':
        ws.cell(row=r_idx,column=2,value=int(v25))
        ws.cell(row=r_idx,column=3,value=int(v26))
        ws.cell(row=r_idx,column=2).number_format='#,##0'
        ws.cell(row=r_idx,column=3).number_format='#,##0'
    elif kind == 'currency_formula':
        if 'Reservation' in label and 'Night' not in label:
            # Revenue / Reservations  -> row 7 / row 8
            ws.cell(row=r_idx,column=2,value=f"=IFERROR(B7/B8,0)")
            ws.cell(row=r_idx,column=3,value=f"=IFERROR(C7/C8,0)")
        else:
            # Revenue / Nights -> row 7 / row 9
            ws.cell(row=r_idx,column=2,value=f"=IFERROR(B7/B9,0)")
            ws.cell(row=r_idx,column=3,value=f"=IFERROR(C7/C9,0)")
        ws.cell(row=r_idx,column=2).number_format='"$"#,##0.00'
        ws.cell(row=r_idx,column=3).number_format='"$"#,##0.00'
    elif kind == 'decimal_formula':
        # Nights / Reservations -> row 9 / row 8
        ws.cell(row=r_idx,column=2,value=f"=IFERROR(B9/B8,0)")
        ws.cell(row=r_idx,column=3,value=f"=IFERROR(C9/C8,0)")
        ws.cell(row=r_idx,column=2).number_format='0.00'
        ws.cell(row=r_idx,column=3).number_format='0.00'

    # Delta formulas
    ws.cell(row=r_idx,column=4,value=f"=C{r_idx}-B{r_idx}")
    ws.cell(row=r_idx,column=5,value=f"=IFERROR((C{r_idx}-B{r_idx})/B{r_idx},0)")

    # Format delta columns
    if kind in ('currency','currency_formula'):
        ws.cell(row=r_idx,column=4).number_format='"$"#,##0;[Red]("$"#,##0)'
    elif kind == 'decimal_formula':
        ws.cell(row=r_idx,column=4).number_format='0.00;[Red]-0.00'
    else:
        ws.cell(row=r_idx,column=4).number_format='#,##0;[Red]-#,##0'
    ws.cell(row=r_idx,column=5).number_format='0.0%;[Red]-0.0%'

    for col in range(1,6): body(ws.cell(row=r_idx,column=col))

# Big KPI cards at the top
ws['A16']='KEY TAKEAWAYS'
ws.merge_cells('A16:F16')
ws['A16'].font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)

for col,w in {'A':42,'B':16,'C':16,'D':16,'E':14}.items():
    ws.column_dimensions[col].width=w

# ------------------------------------------------------------
# SHEET: DIRECT BOOKING BY UNIT
# ------------------------------------------------------------
ws2 = wb.create_sheet('Direct Booking by Unit', 2)
ws2.sheet_view.showGridLines=False

ws2['A1']='Direct Booking — Performance by Unit'
ws2.merge_cells('A1:L1'); title(ws2['A1'],size=16); ws2.row_dimensions[1].height=28
ws2['A2']=('All units that had any Direct Booking activity in 2025 or 2026. '
           'Sorted by 2026 revenue (descending).')
ws2.merge_cells('A2:L2')
ws2['A2'].font=Font(name=FONT,italic=True,color='666666',size=10)

# Columns layout:
# A Property | B Rev25 | C Rev26 | D Δ% Rev |
# E Res25 | F Res26 | G Nts25 | H Nts26 |
# I Rev/Res 25 | J Rev/Res 26 | K Rev/Night 25 | L Rev/Night 26
col_headers = [
    'Property',
    'Revenue 2025','Revenue 2026','Δ % Revenue',
    'Reservations 2025','Reservations 2026',
    'Nights 2025','Nights 2026',
    'Rev/Reservation 2025','Rev/Reservation 2026',
    'Rev/Night 2025','Rev/Night 2026',
]
for i,hh in enumerate(col_headers):
    c=ws2.cell(row=4,column=i+1,value=hh); h(c)

# Sort by 2026 revenue desc
unit_df_sorted = unit_df.sort_values('Revenue_2026', ascending=False)

for r_idx,(prop,row) in enumerate(unit_df_sorted.iterrows(), start=5):
    ws2.cell(row=r_idx,column=1,value=prop)
    ws2.cell(row=r_idx,column=2,value=float(row['Revenue_2025']))
    ws2.cell(row=r_idx,column=3,value=float(row['Revenue_2026']))
    ws2.cell(row=r_idx,column=4,value=f"=IFERROR((C{r_idx}-B{r_idx})/B{r_idx},0)")
    ws2.cell(row=r_idx,column=5,value=int(row['Reservations_2025']))
    ws2.cell(row=r_idx,column=6,value=int(row['Reservations_2026']))
    ws2.cell(row=r_idx,column=7,value=int(row['Nights_2025']))
    ws2.cell(row=r_idx,column=8,value=int(row['Nights_2026']))
    ws2.cell(row=r_idx,column=9,value=f"=IFERROR(B{r_idx}/E{r_idx},0)")
    ws2.cell(row=r_idx,column=10,value=f"=IFERROR(C{r_idx}/F{r_idx},0)")
    ws2.cell(row=r_idx,column=11,value=f"=IFERROR(B{r_idx}/G{r_idx},0)")
    ws2.cell(row=r_idx,column=12,value=f"=IFERROR(C{r_idx}/H{r_idx},0)")

    for col in range(1,13): body(ws2.cell(row=r_idx,column=col))
    # Currency cols
    for col in [2,3,9,10,11,12]:
        ws2.cell(row=r_idx,column=col).number_format='"$"#,##0'
    # Integer cols
    for col in [5,6,7,8]:
        ws2.cell(row=r_idx,column=col).number_format='#,##0'
    # Pct
    ws2.cell(row=r_idx,column=4).number_format='0.0%;[Red]-0.0%'

last_row = 4+len(unit_df_sorted)

# TOTAL row
tr=last_row+1
ws2.cell(row=tr,column=1,value='TOTAL')
ws2.cell(row=tr,column=2,value=f"=SUM(B5:B{last_row})")
ws2.cell(row=tr,column=3,value=f"=SUM(C5:C{last_row})")
ws2.cell(row=tr,column=4,value=f"=IFERROR((C{tr}-B{tr})/B{tr},0)")
ws2.cell(row=tr,column=5,value=f"=SUM(E5:E{last_row})")
ws2.cell(row=tr,column=6,value=f"=SUM(F5:F{last_row})")
ws2.cell(row=tr,column=7,value=f"=SUM(G5:G{last_row})")
ws2.cell(row=tr,column=8,value=f"=SUM(H5:H{last_row})")
ws2.cell(row=tr,column=9,value=f"=IFERROR(B{tr}/E{tr},0)")
ws2.cell(row=tr,column=10,value=f"=IFERROR(C{tr}/F{tr},0)")
ws2.cell(row=tr,column=11,value=f"=IFERROR(B{tr}/G{tr},0)")
ws2.cell(row=tr,column=12,value=f"=IFERROR(C{tr}/H{tr},0)")

for col in range(1,13):
    c=ws2.cell(row=tr,column=col)
    c.font=Font(name=FONT,bold=True,color='FFFFFF',size=10)
    c.fill=PatternFill('solid',start_color=COLOR_HEADER_BG)
    c.border=box
    c.alignment=Alignment(horizontal='left' if col==1 else 'right', vertical='center')
for col in [2,3,9,10,11,12]:
    ws2.cell(row=tr,column=col).number_format='"$"#,##0'
for col in [5,6,7,8]:
    ws2.cell(row=tr,column=col).number_format='#,##0'
ws2.cell(row=tr,column=4).number_format='0.0%;[Red]-0.0%'

# Conditional formatting
ws2.conditional_formatting.add(f'D5:D{last_row}',
    ColorScaleRule(start_type='min',start_color='E74C3C',
                   mid_type='num',mid_value=0,mid_color='FFFFFF',
                   end_type='max',end_color='2ECC71'))
ws2.conditional_formatting.add(f'C5:C{last_row}',
    DataBarRule(start_type='min',end_type='max',color='2E86AB'))

# Column widths
widths={'A':32,'B':14,'C':14,'D':12,'E':14,'F':14,'G':12,'H':12,'I':18,'J':18,'K':16,'L':16}
for col,w in widths.items():
    ws2.column_dimensions[col].width=w
ws2.freeze_panes='A5'

# Save
OUTPUT='SSS_Dashboard.xlsx'
wb.save(OUTPUT)
print(f'Saved: {OUTPUT}')
print(f'Sheets: {wb.sheetnames}')

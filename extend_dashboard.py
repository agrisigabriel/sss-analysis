"""
Adds three analytical layers to SSS_Dashboard.xlsx:

  1. Channel Cannibalization
     Did Airbnb/VRBO growth displace Direct bookings? Answered at portfolio
     and unit level by comparing total booked nights & revenue across channels.

  2. Price Tier Analysis
     Are Direct customers concentrated in cheaper units? Units are bucketed
     into Luxury / Mid / Budget tiers based on their 2025 ADR, and channel mix
     is computed per tier.

  3. Monthly YoY
     Jan / Feb / Mar / Apr (1-13) 2025 vs 2026, total and by channel.
"""
import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

import pandas as pd
import numpy as np
from openpyxl import load_workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.chart import BarChart, LineChart, Reference
from openpyxl.chart.label import DataLabelList
import warnings
warnings.filterwarnings('ignore')

# ============================================================
# LOAD & CLEAN DATA (same pipeline as the main dashboard)
# ============================================================
df = pd.read_excel('Raw data 2025 2026 reservations.xlsx', sheet_name='excel_reservation_find (1)')
mapping = pd.read_excel('Raw data 2025 2026 reservations.xlsx', sheet_name='Sheet1')
status_to_source = mapping[['Status','Source']].drop_duplicates().set_index('Status')['Source'].to_dict()
df['channel'] = df['Status'].map(status_to_source)

df['creation_date'] = pd.to_datetime(df['Created'], format='mixed', dayfirst=False)
df['creation_year']  = df['creation_date'].dt.year
df['creation_month'] = df['creation_date'].dt.month
df['creation_doy']   = df['creation_date'].dt.dayofyear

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

# YTD cutoff (Jan 1 -> latest 2026 creation date)
latest_26 = df_clean[df_clean['creation_year']==2026]['creation_date'].max()
cutoff_doy = latest_26.timetuple().tm_yday

# Both years truncated to same day-of-year
df_ytd = df_clean[
    ((df_clean['creation_year']==2025) & (df_clean['creation_doy']<=cutoff_doy)) |
    (df_clean['creation_year']==2026)
].copy()

print(f"YTD window: Jan 1 - {latest_26.strftime('%b %d')}")
print(f"Records in window: {len(df_ytd)} ({(df_ytd['creation_year']==2025).sum()} in 2025, {(df_ytd['creation_year']==2026).sum()} in 2026)")

CHANNELS = ['Airbnb','Booking.com','VRBO','Direct Booking','Others']

# ============================================================
# STYLE HELPERS
# ============================================================
FONT='Arial'
COLOR_HEADER_BG='1F3A5F'; COLOR_HEADER_FG='FFFFFF'
COLOR_ACCENT='2E86AB'; COLOR_BORDER='D0D7DE'
thin = Side(border_style='thin', color=COLOR_BORDER)
box  = Border(left=thin, right=thin, top=thin, bottom=thin)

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

# Load the existing workbook
wb = load_workbook('SSS_Dashboard.xlsx')
# Drop sheets if present so we can rerun cleanly
for sn in ['Cannibalization','Price Tier','Monthly YoY']:
    if sn in wb.sheetnames: del wb[sn]

# ============================================================
# SHEET 1: CANNIBALIZATION
# ============================================================
# Build portfolio channel totals (nights & revenue)
port = df_ytd.groupby(['creation_year','channel']).agg(
    revenue=('revenue','sum'),
    reservations=('revenue','count'),
    nights=('nights','sum'),
    units=('Room','nunique'),
).reset_index()

def pivot(col):
    p = port.pivot(index='channel', columns='creation_year', values=col)
    for y in [2025,2026]:
        if y not in p.columns: p[y]=0
    return p[[2025,2026]].reindex(CHANNELS, fill_value=0)

rev_pv = pivot('revenue')
nts_pv = pivot('nights')
res_pv = pivot('reservations')

ws = wb.create_sheet('Cannibalization', 3)
ws.sheet_view.showGridLines=False

ws['A1']='Cannibalization Check — Did OTAs displace Direct Bookings?'
ws.merge_cells('A1:H1'); title(ws['A1'],size=16); ws.row_dimensions[1].height=30

ws['A2']=(f"Portfolio-wide (ALL units), YTD Jan 1 – {latest_26.strftime('%b %d')}. "
          f"If OTA nights gain ≈ Direct nights lost, bookings were displaced. "
          f"If totals shrank overall, it's a real demand drop.")
ws.merge_cells('A2:H2')
ws['A2'].font=Font(name=FONT,italic=True,color='666666',size=10)

# --- Block 1: Portfolio totals (nights & revenue side by side) ---
ws['A4']='PORTFOLIO TOTALS BY CHANNEL'; ws.merge_cells('A4:H4')
ws['A4'].font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)

hdrs=['Channel','Nights 2025','Nights 2026','Δ Nights','Revenue 2025','Revenue 2026','Δ Revenue','Δ % Rev']
for i,hh in enumerate(hdrs):
    c=ws.cell(row=6,column=i+1,value=hh); h(c)

for r_idx, ch in enumerate(CHANNELS, start=7):
    ws.cell(row=r_idx,column=1,value=ch)
    ws.cell(row=r_idx,column=2,value=int(nts_pv.loc[ch,2025]))
    ws.cell(row=r_idx,column=3,value=int(nts_pv.loc[ch,2026]))
    ws.cell(row=r_idx,column=4,value=f"=C{r_idx}-B{r_idx}")
    ws.cell(row=r_idx,column=5,value=float(rev_pv.loc[ch,2025]))
    ws.cell(row=r_idx,column=6,value=float(rev_pv.loc[ch,2026]))
    ws.cell(row=r_idx,column=7,value=f"=F{r_idx}-E{r_idx}")
    ws.cell(row=r_idx,column=8,value=f"=IFERROR((F{r_idx}-E{r_idx})/E{r_idx},0)")
    for col in range(1,9): body(ws.cell(row=r_idx,column=col))
    for col in [2,3]: ws.cell(row=r_idx,column=col).number_format='#,##0'
    ws.cell(row=r_idx,column=4).number_format='#,##0;[Red]-#,##0'
    for col in [5,6]: ws.cell(row=r_idx,column=col).number_format='"$"#,##0'
    ws.cell(row=r_idx,column=7).number_format='"$"#,##0;[Red]("$"#,##0)'
    ws.cell(row=r_idx,column=8).number_format='0.0%;[Red]-0.0%'

tr=7+len(CHANNELS)
ws.cell(row=tr,column=1,value='TOTAL')
ws.cell(row=tr,column=2,value=f"=SUM(B7:B{tr-1})")
ws.cell(row=tr,column=3,value=f"=SUM(C7:C{tr-1})")
ws.cell(row=tr,column=4,value=f"=C{tr}-B{tr}")
ws.cell(row=tr,column=5,value=f"=SUM(E7:E{tr-1})")
ws.cell(row=tr,column=6,value=f"=SUM(F7:F{tr-1})")
ws.cell(row=tr,column=7,value=f"=F{tr}-E{tr}")
ws.cell(row=tr,column=8,value=f"=IFERROR((F{tr}-E{tr})/E{tr},0)")
for col in range(1,9): total_fmt(ws.cell(row=tr,column=col), 'left' if col==1 else 'right')
for col in [2,3]: ws.cell(row=tr,column=col).number_format='#,##0'
ws.cell(row=tr,column=4).number_format='#,##0;[Red]-#,##0'
for col in [5,6]: ws.cell(row=tr,column=col).number_format='"$"#,##0'
ws.cell(row=tr,column=7).number_format='"$"#,##0;[Red]("$"#,##0)'
ws.cell(row=tr,column=8).number_format='0.0%;[Red]-0.0%'

# --- Block 2: The cannibalization verdict ---
v_row = tr + 2
ws.cell(row=v_row,column=1,value='VERDICT')
ws.merge_cells(start_row=v_row,start_column=1,end_row=v_row,end_column=8)
ws.cell(row=v_row,column=1).font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)

# Compute the math
direct_nights_delta = int(nts_pv.loc['Direct Booking',2026] - nts_pv.loc['Direct Booking',2025])
ota_nights_delta    = int((nts_pv.loc['Airbnb',2026]+nts_pv.loc['VRBO',2026]+nts_pv.loc['Booking.com',2026]) -
                          (nts_pv.loc['Airbnb',2025]+nts_pv.loc['VRBO',2025]+nts_pv.loc['Booking.com',2025]))
total_nights_delta  = int(nts_pv.sum().loc[2026] - nts_pv.sum().loc[2025])

lines = [
    (f"Direct Booking nights change:", f"{direct_nights_delta:+,} nights"),
    (f"OTA (Airbnb + VRBO + Booking.com) nights change:", f"{ota_nights_delta:+,} nights"),
    (f"Total portfolio nights change:", f"{total_nights_delta:+,} nights"),
    ('', ''),
]
# Build verdict text
if total_nights_delta > 0 and direct_nights_delta < 0 and ota_nights_delta > abs(direct_nights_delta):
    verdict = ("✅ LIKELY CANNIBALIZATION — Total portfolio nights grew, but Direct lost "
               "nights while OTAs gained more than enough to cover the loss. OTAs are selling "
               "inventory that would previously have booked direct.")
elif total_nights_delta < 0 and direct_nights_delta < 0:
    verdict = ("⚠️ MIXED — Total portfolio nights shrank. Direct is down, but so is overall "
               "demand. Part of the Direct drop is real demand loss, not pure cannibalization.")
elif direct_nights_delta < 0 and ota_nights_delta > 0 and total_nights_delta >= 0:
    verdict = ("✅ LIKELY CANNIBALIZATION — Direct lost nights while OTAs gained, with total "
               "holding steady or growing. The mix shifted toward OTAs.")
else:
    verdict = ("No clear cannibalization signal — channel changes are independent.")

for i,(lbl,val) in enumerate(lines):
    r = v_row+1+i
    ws.cell(row=r,column=1,value=lbl)
    ws.cell(row=r,column=2,value=val)
    ws.cell(row=r,column=1).font=Font(name=FONT,size=10)
    ws.cell(row=r,column=2).font=Font(name=FONT,bold=True,size=10,color=COLOR_HEADER_BG)
    ws.merge_cells(start_row=r,start_column=2,end_row=r,end_column=4)

vr_row = v_row+1+len(lines)
ws.cell(row=vr_row,column=1,value=verdict)
ws.merge_cells(start_row=vr_row,start_column=1,end_row=vr_row,end_column=8)
ws.cell(row=vr_row,column=1).font=Font(name=FONT,bold=True,size=11,color='2ECC71' if 'CANNIBAL' in verdict else 'E67E22')
ws.cell(row=vr_row,column=1).alignment=Alignment(wrap_text=True,vertical='top')
ws.row_dimensions[vr_row].height=40

# --- Block 3: Unit-level cross-channel view ---
# For units where Direct went DOWN AND an OTA went UP
unit_ch = df_ytd.groupby(['Room','creation_year','channel'])['revenue'].sum().unstack(fill_value=0)

# Flatten into 2025 / 2026 tables keyed by Room
def flatten_year(year):
    t = df_ytd[df_ytd['creation_year']==year].groupby(['Room','channel'])['revenue'].sum().unstack(fill_value=0)
    for ch in CHANNELS:
        if ch not in t.columns: t[ch]=0
    return t[CHANNELS]

t25 = flatten_year(2025); t26 = flatten_year(2026)
all_rooms = sorted(set(t25.index) | set(t26.index))
t25 = t25.reindex(all_rooms, fill_value=0)
t26 = t26.reindex(all_rooms, fill_value=0)

udf = pd.DataFrame(index=all_rooms)
for ch in CHANNELS:
    udf[f'{ch} 25'] = t25[ch]
    udf[f'{ch} 26'] = t26[ch]
    udf[f'{ch} Δ']  = t26[ch] - t25[ch]
udf['OTA Δ'] = udf['Airbnb Δ'] + udf['VRBO Δ'] + udf['Booking.com Δ']
udf['Signal'] = np.where(
    (udf['Direct Booking Δ'] < 0) & (udf['OTA Δ'] > -udf['Direct Booking Δ']),
    'Cannibalized',
    np.where(
        (udf['Direct Booking Δ'] < 0) & (udf['OTA Δ'] > 0),
        'Partial shift',
        np.where(
            udf['Direct Booking Δ'] < 0, 'Direct decline', 'Direct stable/up'
        )
    )
)

# Write a compact unit view: only rooms where Direct went down
u_header_row = vr_row + 3
ws.cell(row=u_header_row,column=1,value='UNIT-LEVEL: Units where Direct revenue DROPPED in 2026')
ws.merge_cells(start_row=u_header_row,start_column=1,end_row=u_header_row,end_column=8)
ws.cell(row=u_header_row,column=1).font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)

uhdrs=['Property','Direct 2025','Direct 2026','Direct Δ','OTA Δ','Net Shift','Signal']
for i,hh in enumerate(uhdrs):
    c=ws.cell(row=u_header_row+2,column=i+1,value=hh); h(c)

dropped = udf[udf['Direct Booking Δ']<0].sort_values('Direct Booking Δ')
for r_idx,(prop,row) in enumerate(dropped.iterrows(), start=u_header_row+3):
    ws.cell(row=r_idx,column=1,value=prop)
    ws.cell(row=r_idx,column=2,value=float(row['Direct Booking 25']))
    ws.cell(row=r_idx,column=3,value=float(row['Direct Booking 26']))
    ws.cell(row=r_idx,column=4,value=f"=C{r_idx}-B{r_idx}")
    ws.cell(row=r_idx,column=5,value=float(row['OTA Δ']))
    ws.cell(row=r_idx,column=6,value=f"=E{r_idx}+D{r_idx}")
    ws.cell(row=r_idx,column=7,value=row['Signal'])
    for col in range(1,8): body(ws.cell(row=r_idx,column=col))
    for col in [2,3,5]: ws.cell(row=r_idx,column=col).number_format='"$"#,##0'
    ws.cell(row=r_idx,column=4).number_format='"$"#,##0;[Red]("$"#,##0)'
    ws.cell(row=r_idx,column=6).number_format='"$"#,##0;[Red]("$"#,##0)'

# Column widths for Cannibalization sheet
for col,w in {'A':38,'B':14,'C':14,'D':13,'E':14,'F':14,'G':14,'H':13}.items():
    ws.column_dimensions[col].width=w

# Chart: OTA vs Direct nights (clustered)
chart=BarChart(); chart.type='col'; chart.style=11
chart.title='Nights by Channel — 2025 vs 2026'
chart.y_axis.title='Nights'; chart.x_axis.title='Channel'
data=Reference(ws,min_col=2,max_col=3,min_row=6,max_row=6+len(CHANNELS))
cats=Reference(ws,min_col=1,min_row=7,max_row=6+len(CHANNELS))
chart.add_data(data,titles_from_data=True); chart.set_categories(cats)
chart.height=9; chart.width=16
ws.add_chart(chart,'J6')

# ============================================================
# SHEET 2: PRICE TIER ANALYSIS
# ============================================================
# Compute ADR (Revenue / Nights) per unit using 2025 data (baseline)
# If unit has no 2025 activity, use 2026
# Then segment into Luxury (top 33%), Mid (middle 33%), Budget (bottom 33%)

unit_totals_25 = df_ytd[df_ytd['creation_year']==2025].groupby('Room').agg(
    rev=('revenue','sum'), nts=('nights','sum')
)
unit_totals_25['adr'] = np.where(unit_totals_25['nts']>0,
                                  unit_totals_25['rev']/unit_totals_25['nts'], 0)

unit_totals_26 = df_ytd[df_ytd['creation_year']==2026].groupby('Room').agg(
    rev=('revenue','sum'), nts=('nights','sum')
)
unit_totals_26['adr'] = np.where(unit_totals_26['nts']>0,
                                  unit_totals_26['rev']/unit_totals_26['nts'], 0)

# Baseline ADR = 2025 ADR, fallback to 2026
baseline = unit_totals_25['adr'].copy()
for room in unit_totals_26.index:
    if room not in baseline.index or baseline.loc[room] == 0:
        baseline.loc[room] = unit_totals_26.loc[room,'adr']
baseline = baseline[baseline > 0]

# Tercile thresholds
q_lo = baseline.quantile(1/3)
q_hi = baseline.quantile(2/3)
def tier(adr):
    if adr == 0: return 'Unknown'
    if adr <= q_lo: return 'Budget'
    if adr <= q_hi: return 'Mid'
    return 'Luxury'

unit_tier = baseline.apply(tier)
# Ensure every unit has a tier
for room in all_rooms:
    if room not in unit_tier.index:
        unit_tier.loc[room] = 'Unknown'

# Build: tier × channel × year table
dfx = df_ytd.copy()
dfx['tier'] = dfx['Room'].map(unit_tier).fillna('Unknown')

tier_ch = dfx.groupby(['tier','creation_year','channel']).agg(
    revenue=('revenue','sum'),
    nights=('nights','sum'),
    reservations=('revenue','count'),
).reset_index()

ws2 = wb.create_sheet('Price Tier', 4)
ws2.sheet_view.showGridLines=False

ws2['A1']='Price Tier Analysis — Is Direct concentrated in cheaper units?'
ws2.merge_cells('A1:H1'); title(ws2['A1'],size=16); ws2.row_dimensions[1].height=30

ws2['A2']=(f'Units are segmented by 2025 ADR (Revenue/Night) into three tiers. '
           f'Thresholds: Budget ≤ ${q_lo:,.0f}  |  Mid ${q_lo:,.0f}–${q_hi:,.0f}  |  '
           f'Luxury > ${q_hi:,.0f}')
ws2.merge_cells('A2:H2')
ws2['A2'].font=Font(name=FONT,italic=True,color='666666',size=10)

# Block 1: Tier composition
ws2['A4']='TIER DEFINITIONS'; ws2.merge_cells('A4:H4')
ws2['A4'].font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)

for i,hh in enumerate(['Tier','# Units','ADR Range','Median ADR']):
    c=ws2.cell(row=6,column=i+1,value=hh); h(c)

tiers_order = ['Luxury','Mid','Budget','Unknown']
for r_idx, t in enumerate(tiers_order, start=7):
    units_in = unit_tier[unit_tier==t].index.tolist()
    baseline_in = baseline[baseline.index.isin(units_in)]
    ws2.cell(row=r_idx,column=1,value=t)
    ws2.cell(row=r_idx,column=2,value=len(units_in))
    if len(baseline_in)>0 and t!='Unknown':
        rng = f"${baseline_in.min():,.0f} – ${baseline_in.max():,.0f}"
        med = float(baseline_in.median())
    else:
        rng = 'n/a'; med = 0
    ws2.cell(row=r_idx,column=3,value=rng)
    ws2.cell(row=r_idx,column=4,value=med)
    ws2.cell(row=r_idx,column=4).number_format='"$"#,##0'
    for col in range(1,5): body(ws2.cell(row=r_idx,column=col))

# Block 2: Channel mix by tier (2025 vs 2026)
start_row = 13
ws2.cell(row=start_row,column=1,value='CHANNEL REVENUE SHARE BY TIER')
ws2.merge_cells(start_row=start_row,start_column=1,end_row=start_row,end_column=8)
ws2.cell(row=start_row,column=1).font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)

hdrs = ['Tier','Year','Airbnb','Booking.com','VRBO','Direct Booking','Others','TOTAL']
for i,hh in enumerate(hdrs):
    c=ws2.cell(row=start_row+2,column=i+1,value=hh); h(c)

# Build pivot: tier x year x channel revenue
pv = tier_ch.pivot_table(index=['tier','creation_year'], columns='channel',
                          values='revenue', fill_value=0, aggfunc='sum')
for ch in CHANNELS:
    if ch not in pv.columns: pv[ch]=0
pv = pv[CHANNELS]

r = start_row+3
for t in ['Luxury','Mid','Budget']:
    for y in [2025,2026]:
        try:
            row_data = pv.loc[(t,y)]
        except KeyError:
            continue
        ws2.cell(row=r,column=1,value=t)
        ws2.cell(row=r,column=2,value=int(y))
        for i,ch in enumerate(CHANNELS):
            ws2.cell(row=r,column=3+i,value=float(row_data[ch]))
            ws2.cell(row=r,column=3+i).number_format='"$"#,##0'
        ws2.cell(row=r,column=8,value=f"=SUM(C{r}:G{r})")
        ws2.cell(row=r,column=8).number_format='"$"#,##0'
        for col in range(1,9): body(ws2.cell(row=r,column=col))
        r += 1

# Block 3: Direct Booking share per tier
r += 1
ws2.cell(row=r,column=1,value='DIRECT BOOKING SHARE BY TIER')
ws2.merge_cells(start_row=r,start_column=1,end_row=r,end_column=8)
ws2.cell(row=r,column=1).font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)
r += 2

hdrs2 = ['Tier','DB Rev 2025','DB Rev 2026','Total Rev 2025','Total Rev 2026',
         'DB Share 2025','DB Share 2026','Δ Share']
for i,hh in enumerate(hdrs2):
    c=ws2.cell(row=r,column=i+1,value=hh); h(c)
r += 1

for t in ['Luxury','Mid','Budget']:
    try:
        db25 = pv.loc[(t,2025),'Direct Booking']
        db26 = pv.loc[(t,2026),'Direct Booking']
        tot25= pv.loc[(t,2025)].sum()
        tot26= pv.loc[(t,2026)].sum()
    except KeyError:
        db25=db26=tot25=tot26=0
    ws2.cell(row=r,column=1,value=t)
    ws2.cell(row=r,column=2,value=float(db25))
    ws2.cell(row=r,column=3,value=float(db26))
    ws2.cell(row=r,column=4,value=float(tot25))
    ws2.cell(row=r,column=5,value=float(tot26))
    ws2.cell(row=r,column=6,value=f"=IFERROR(B{r}/D{r},0)")
    ws2.cell(row=r,column=7,value=f"=IFERROR(C{r}/E{r},0)")
    ws2.cell(row=r,column=8,value=f"=G{r}-F{r}")
    for col in range(1,9): body(ws2.cell(row=r,column=col))
    for col in [2,3,4,5]: ws2.cell(row=r,column=col).number_format='"$"#,##0'
    for col in [6,7]: ws2.cell(row=r,column=col).number_format='0.0%'
    ws2.cell(row=r,column=8).number_format='0.0%;[Red]-0.0%'
    r += 1

# Block 4: ADR per channel per tier (answers "cheaper ticket" hypothesis)
r += 1
ws2.cell(row=r,column=1,value='ADR BY TIER × CHANNEL (2026) — Are Direct customers spending less per night?')
ws2.merge_cells(start_row=r,start_column=1,end_row=r,end_column=8)
ws2.cell(row=r,column=1).font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)
r += 2

adr_hdrs = ['Tier','Airbnb ADR','Booking.com ADR','VRBO ADR','Direct Booking ADR','Others ADR','All-Channel ADR','Direct vs All-Channel']
for i,hh in enumerate(adr_hdrs):
    c=ws2.cell(row=r,column=i+1,value=hh); h(c)
r += 1

# Compute ADR = revenue / nights per tier × channel for 2026
rev26 = tier_ch[tier_ch['creation_year']==2026].pivot_table(
    index='tier', columns='channel', values='revenue', fill_value=0, aggfunc='sum')
nts26 = tier_ch[tier_ch['creation_year']==2026].pivot_table(
    index='tier', columns='channel', values='nights', fill_value=0, aggfunc='sum')
for ch in CHANNELS:
    if ch not in rev26.columns: rev26[ch]=0
    if ch not in nts26.columns: nts26[ch]=0
rev26=rev26[CHANNELS]; nts26=nts26[CHANNELS]

for t in ['Luxury','Mid','Budget']:
    if t not in rev26.index: continue
    ws2.cell(row=r,column=1,value=t)
    tier_total_rev = 0; tier_total_nts = 0
    for i,ch in enumerate(CHANNELS):
        rev = rev26.loc[t,ch]; nts = nts26.loc[t,ch]
        adr = rev/nts if nts>0 else 0
        ws2.cell(row=r,column=2+i,value=float(adr))
        ws2.cell(row=r,column=2+i).number_format='"$"#,##0'
        tier_total_rev += rev; tier_total_nts += nts
    overall_adr = tier_total_rev/tier_total_nts if tier_total_nts>0 else 0
    ws2.cell(row=r,column=7,value=float(overall_adr))
    ws2.cell(row=r,column=7).number_format='"$"#,##0'
    # Direct vs All-Channel ratio
    ws2.cell(row=r,column=8,value=f"=IFERROR(E{r}/G{r}-1,0)")
    ws2.cell(row=r,column=8).number_format='0.0%;[Red]-0.0%'
    for col in range(1,9): body(ws2.cell(row=r,column=col))
    r += 1

# Column widths
for col,w in {'A':18,'B':18,'C':20,'D':16,'E':18,'F':18,'G':18,'H':18}.items():
    ws2.column_dimensions[col].width=w

# Unit-to-tier reference (helpful for Lovable)
ref_start = r + 2
ws2.cell(row=ref_start,column=1,value='UNIT-TO-TIER REFERENCE')
ws2.merge_cells(start_row=ref_start,start_column=1,end_row=ref_start,end_column=8)
ws2.cell(row=ref_start,column=1).font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)

for i,hh in enumerate(['Property','Baseline ADR','Tier']):
    c=ws2.cell(row=ref_start+2,column=i+1,value=hh); h(c)

unit_ref = pd.DataFrame({'ADR': baseline, 'Tier': baseline.apply(tier)}).sort_values('ADR', ascending=False)
for r_idx,(prop,rowv) in enumerate(unit_ref.iterrows(), start=ref_start+3):
    ws2.cell(row=r_idx,column=1,value=prop)
    ws2.cell(row=r_idx,column=2,value=float(rowv['ADR']))
    ws2.cell(row=r_idx,column=3,value=rowv['Tier'])
    for col in range(1,4): body(ws2.cell(row=r_idx,column=col))
    ws2.cell(row=r_idx,column=2).number_format='"$"#,##0'

# ============================================================
# SHEET 3: MONTHLY YOY
# ============================================================
ws3 = wb.create_sheet('Monthly YoY', 5)
ws3.sheet_view.showGridLines=False

ws3['A1']='Monthly YoY — 2025 vs 2026 (by creation date)'
ws3.merge_cells('A1:H1'); title(ws3['A1'],size=16); ws3.row_dimensions[1].height=30

cutoff_day = latest_26.day
cutoff_month_name = latest_26.strftime('%B')
ws3['A2']=(f'All units. Creation-date based. Jan/Feb/Mar are full months in both years. '
           f'April is partial: compares Apr 1–{cutoff_day} only.')
ws3.merge_cells('A2:H2')
ws3['A2'].font=Font(name=FONT,italic=True,color='666666',size=10)

# Build per-month totals & per-month × channel
# For fair comparison: if month > cutoff month, skip; if month == cutoff month, truncate 2025 at cutoff day.
months = [(1,'January',31),(2,'February',28),(3,'March',31),(4,'April',cutoff_day)]

def month_agg(year, month, day_limit):
    d = df_ytd[(df_ytd['creation_year']==year) &
               (df_ytd['creation_month']==month) &
               (df_ytd['creation_date'].dt.day<=day_limit)]
    return d

rows_out = []
for m_num, m_name, m_days in months:
    d25 = month_agg(2025, m_num, m_days)
    d26 = month_agg(2026, m_num, m_days)
    for y_label,d in [(2025,d25),(2026,d26)]:
        rev_by_ch = d.groupby('channel')['revenue'].sum()
        row = {'Month': m_name, 'Year': y_label, 'Total': d['revenue'].sum(),
               'Reservations': len(d), 'Nights': d['nights'].sum()}
        for ch in CHANNELS:
            row[ch] = float(rev_by_ch.get(ch, 0))
        rows_out.append(row)
monthly_df = pd.DataFrame(rows_out)

# Block 1: Monthly totals table
ws3['A4']='TOTAL REVENUE BY MONTH'; ws3.merge_cells('A4:H4')
ws3['A4'].font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)

hdrs = ['Month','Revenue 2025','Revenue 2026','Δ Abs','Δ %','Res 2025','Res 2026','Δ Res']
for i,hh in enumerate(hdrs):
    c=ws3.cell(row=6,column=i+1,value=hh); h(c)

r = 7
for m_num, m_name, m_days in months:
    d25 = month_agg(2025, m_num, m_days)
    d26 = month_agg(2026, m_num, m_days)
    label = m_name + (f' (1-{m_days})' if m_num==4 else '')
    ws3.cell(row=r,column=1,value=label)
    ws3.cell(row=r,column=2,value=float(d25['revenue'].sum()))
    ws3.cell(row=r,column=3,value=float(d26['revenue'].sum()))
    ws3.cell(row=r,column=4,value=f"=C{r}-B{r}")
    ws3.cell(row=r,column=5,value=f"=IFERROR((C{r}-B{r})/B{r},0)")
    ws3.cell(row=r,column=6,value=int(len(d25)))
    ws3.cell(row=r,column=7,value=int(len(d26)))
    ws3.cell(row=r,column=8,value=f"=G{r}-F{r}")
    for col in range(1,9): body(ws3.cell(row=r,column=col))
    for col in [2,3]: ws3.cell(row=r,column=col).number_format='"$"#,##0'
    ws3.cell(row=r,column=4).number_format='"$"#,##0;[Red]("$"#,##0)'
    ws3.cell(row=r,column=5).number_format='0.0%;[Red]-0.0%'
    for col in [6,7]: ws3.cell(row=r,column=col).number_format='#,##0'
    ws3.cell(row=r,column=8).number_format='#,##0;[Red]-#,##0'
    r += 1

# TOTAL
ws3.cell(row=r,column=1,value='TOTAL')
ws3.cell(row=r,column=2,value=f"=SUM(B7:B{r-1})")
ws3.cell(row=r,column=3,value=f"=SUM(C7:C{r-1})")
ws3.cell(row=r,column=4,value=f"=C{r}-B{r}")
ws3.cell(row=r,column=5,value=f"=IFERROR((C{r}-B{r})/B{r},0)")
ws3.cell(row=r,column=6,value=f"=SUM(F7:F{r-1})")
ws3.cell(row=r,column=7,value=f"=SUM(G7:G{r-1})")
ws3.cell(row=r,column=8,value=f"=G{r}-F{r}")
for col in range(1,9): total_fmt(ws3.cell(row=r,column=col),'left' if col==1 else 'right')
for col in [2,3]: ws3.cell(row=r,column=col).number_format='"$"#,##0'
ws3.cell(row=r,column=4).number_format='"$"#,##0;[Red]("$"#,##0)'
ws3.cell(row=r,column=5).number_format='0.0%;[Red]-0.0%'
for col in [6,7]: ws3.cell(row=r,column=col).number_format='#,##0'
ws3.cell(row=r,column=8).number_format='#,##0;[Red]-#,##0'

# Chart: monthly revenue comparison
chart=BarChart(); chart.type='col'; chart.style=11
chart.title='Revenue by Month — 2025 vs 2026'
chart.y_axis.title='Revenue ($)'; chart.x_axis.title='Month'
data=Reference(ws3,min_col=2,max_col=3,min_row=6,max_row=6+len(months))
cats=Reference(ws3,min_col=1,min_row=7,max_row=6+len(months))
chart.add_data(data,titles_from_data=True); chart.set_categories(cats)
chart.height=9; chart.width=16
ws3.add_chart(chart,'J6')

# Block 2: Monthly × Channel breakdown
block2_start = r + 2
ws3.cell(row=block2_start,column=1,value='MONTHLY REVENUE BY CHANNEL')
ws3.merge_cells(start_row=block2_start,start_column=1,end_row=block2_start,end_column=8)
ws3.cell(row=block2_start,column=1).font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)

hdrs2 = ['Month','Year','Airbnb','Booking.com','VRBO','Direct Booking','Others','TOTAL']
for i,hh in enumerate(hdrs2):
    c=ws3.cell(row=block2_start+2,column=i+1,value=hh); h(c)

r = block2_start + 3
for m_num, m_name, m_days in months:
    label = m_name + (f' (1-{m_days})' if m_num==4 else '')
    for yr in [2025, 2026]:
        d = month_agg(yr, m_num, m_days)
        rev_by_ch = d.groupby('channel')['revenue'].sum()
        ws3.cell(row=r,column=1,value=label)
        ws3.cell(row=r,column=2,value=int(yr))
        for i,ch in enumerate(CHANNELS):
            val = float(rev_by_ch.get(ch, 0))
            ws3.cell(row=r,column=3+i,value=val)
            ws3.cell(row=r,column=3+i).number_format='"$"#,##0'
        ws3.cell(row=r,column=8,value=f"=SUM(C{r}:G{r})")
        ws3.cell(row=r,column=8).number_format='"$"#,##0'
        for col in range(1,9): body(ws3.cell(row=r,column=col))
        r += 1

# Block 3: Monthly YoY % change per channel (cleaner pivot)
block3_start = r + 2
ws3.cell(row=block3_start,column=1,value='YoY % CHANGE BY CHANNEL × MONTH')
ws3.merge_cells(start_row=block3_start,start_column=1,end_row=block3_start,end_column=8)
ws3.cell(row=block3_start,column=1).font=Font(name=FONT,bold=True,color=COLOR_ACCENT,size=12)

hdrs3 = ['Month'] + CHANNELS + ['Overall']
for i,hh in enumerate(hdrs3):
    c=ws3.cell(row=block3_start+2,column=i+1,value=hh); h(c)

r = block3_start + 3
for m_num, m_name, m_days in months:
    d25 = month_agg(2025, m_num, m_days)
    d26 = month_agg(2026, m_num, m_days)
    rev25 = d25.groupby('channel')['revenue'].sum()
    rev26 = d26.groupby('channel')['revenue'].sum()
    label = m_name + (f' (1-{m_days})' if m_num==4 else '')
    ws3.cell(row=r,column=1,value=label)
    for i,ch in enumerate(CHANNELS):
        a = rev25.get(ch,0); b = rev26.get(ch,0)
        pct = (b-a)/a if a>0 else (0 if b==0 else np.inf)
        val = pct if pct != np.inf else 'new'
        ws3.cell(row=r,column=2+i,value=val)
        if isinstance(val,(int,float)):
            ws3.cell(row=r,column=2+i).number_format='0.0%;[Red]-0.0%'
            ws3.cell(row=r,column=2+i).alignment=Alignment(horizontal='right',vertical='center')
    # Overall
    a = d25['revenue'].sum(); b = d26['revenue'].sum()
    pct = (b-a)/a if a>0 else 0
    ws3.cell(row=r,column=2+len(CHANNELS),value=pct)
    ws3.cell(row=r,column=2+len(CHANNELS)).number_format='0.0%;[Red]-0.0%'
    for col in range(1,3+len(CHANNELS)): body(ws3.cell(row=r,column=col))
    r += 1

# Conditional formatting on the % change block
ws3.conditional_formatting.add(
    f'B{block3_start+3}:G{r-1}',
    ColorScaleRule(start_type='min',start_color='E74C3C',
                   mid_type='num',mid_value=0,mid_color='FFFFFF',
                   end_type='max',end_color='2ECC71'))

# Column widths
for col,w in {'A':18,'B':16,'C':16,'D':18,'E':14,'F':18,'G':14,'H':14}.items():
    ws3.column_dimensions[col].width=w

# ============================================================
# SAVE
# ============================================================
wb.save('SSS_Dashboard.xlsx')
print('Saved: SSS_Dashboard.xlsx')
print('Sheets:', wb.sheetnames)

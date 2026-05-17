"""
Same Store Sales (SSS) & Pacing Analysis
=========================================
Compares property-level booking revenue YTD 2026 vs YTD 2025,
using booking creation date (not stay date).

Handles combined/double listings by splitting revenue proportionally.
"""

import pandas as pd
import numpy as np
import warnings
warnings.filterwarnings('ignore')

# ============================================================
# STEP 0 — LOAD DATA
# ============================================================

RAW_FILE = 'Raw data 2025 2026 reservations.xlsx'
SSS_FILE = 'SAME_STORE_SALES_LIST.xlsx'

df = pd.read_excel(RAW_FILE)
sss_list = pd.read_excel(SSS_FILE)

print(f"Raw data loaded: {df.shape[0]} rows")
print(f"SSS list loaded: {sss_list.shape[0]} properties")

# ============================================================
# STEP 1 — DATA CLEANING
# ============================================================

# 1a. Parse creation date
df['creation_date'] = pd.to_datetime(df['Created'], format='mixed', dayfirst=False)
df['creation_year'] = df['creation_date'].dt.year

# 1b. Clean revenue — remove $, commas, non-breaking spaces, convert to float
df['revenue'] = (
    df['Total']
    .astype(str)
    .str.replace('$', '', regex=False)
    .str.replace(',', '', regex=False)
    .str.replace('\xa0', '', regex=False)
    .str.replace(' ', '', regex=False)
    .str.strip()
)
df['revenue'] = pd.to_numeric(df['revenue'], errors='coerce').fillna(0)

# 1c. Extract booking status suffix and channel prefix from Status column
# Status format: "CHANNEL_PREFIX-SUFFIX" where suffix = CO, BKD, CXL, MOD, BLK, CI, MDCI, NonBLK
STATUS_SUFFIXES = ['CO', 'BKD', 'CXL', 'MOD', 'BLK', 'CI', 'MDCI', 'NonBLK']

def extract_booking_status(status):
    """Extract the booking status suffix (CO, BKD, CXL, etc.)"""
    for suffix in STATUS_SUFFIXES:
        if status.endswith(f'-{suffix}'):
            return suffix
    return 'OTHER'

def extract_channel_prefix(status):
    """Extract channel prefix by removing the booking status suffix."""
    for suffix in STATUS_SUFFIXES:
        if status.endswith(f'-{suffix}'):
            return status[:-(len(suffix) + 1)]
    return status

df['booking_status'] = df['Status'].apply(extract_booking_status)
df['channel_raw'] = df['Status'].apply(extract_channel_prefix)

# 1d. Standardize channel names into 5 categories:
#   Airbnb, VRBO, Booking.com, Direct, Others
CHANNEL_MAP = {
    'SC-ABnB':           'Airbnb',
    'Airbnb-NI':         'Airbnb',
    'VRBO - NI':         'VRBO',
    'SC-Booking.com':    'Booking.com',
    'Booking - NI':      'Booking.com',
    'Booking.com NI':    'Booking.com',
    'HAFamOLB':          'Direct',       # HostAway direct bookings
    'HAFamL':            'Direct',
    'STA':               'Direct',       # Short-term accommodation direct
    'OWN':               'Owner',        # Owner stays (separate category)
    'OWN-SC':            'Owner',
    'MaintenanceBlock':  'Maintenance',  # Not real bookings
}

def map_channel(raw):
    if raw in CHANNEL_MAP:
        return CHANNEL_MAP[raw]
    return 'Others'

df['channel'] = df['channel_raw'].apply(map_channel)

# 1e. Filter out non-revenue records:
#   - Exclude MaintenanceBlock (not real bookings)
#   - Exclude Owner stays (not rental revenue)
#   - Exclude Cancelled bookings (CXL) — unless they have cancellation fee revenue
#   - Exclude Blocked dates (BLK, NonBLK)
EXCLUDE_CHANNELS = ['Maintenance', 'Owner']
EXCLUDE_STATUSES = ['BLK', 'NonBLK']

mask_channel = ~df['channel'].isin(EXCLUDE_CHANNELS)
mask_status = ~df['booking_status'].isin(EXCLUDE_STATUSES)
# For CXL: keep only if revenue > 0 (cancellation fees)
mask_cxl = ~((df['booking_status'] == 'CXL') & (df['revenue'] <= 0))

df_clean = df[mask_channel & mask_status & mask_cxl].copy()

excluded_count = len(df) - len(df_clean)
print(f"\nAfter cleaning: {df_clean.shape[0]} rows retained ({excluded_count} excluded)")
print(f"  - Excluded channels (Owner/Maintenance): {(~mask_channel).sum()}")
print(f"  - Excluded statuses (BLK/NonBLK): {(mask_channel & ~mask_status).sum()}")
print(f"  - Excluded zero-revenue cancellations: {(mask_channel & mask_status & ~mask_cxl).sum()}")

# 1f. Remove duplicates by Res #
dupes = df_clean.duplicated(subset=['Res #'], keep='first')
if dupes.sum() > 0:
    print(f"  - Removed {dupes.sum()} duplicate reservation(s)")
    df_clean = df_clean[~dupes]

print(f"\nFinal clean dataset: {df_clean.shape[0]} rows")
print(f"  2025 bookings: {(df_clean['creation_year'] == 2025).sum()}")
print(f"  2026 bookings: {(df_clean['creation_year'] == 2026).sum()}")

# ============================================================
# STEP 2 — DEFINE SAME STORE SET
# ============================================================

# The SSS list defines which properties to track. It includes both
# individual units AND combined listing names.
sss_units = sss_list['Unit'].tolist()
sss_segments = dict(zip(sss_list['Unit'], sss_list['Segment']))

# Identify individual properties from the SSS list (excluding combined listings)
COMBINED_LISTINGS = {
    'Dragonfly and Flamingo':                     ['Dragonfly', 'Flamingo'],
    'Fandango and Wayward Sun':                   ['Fandango', 'Wayward Sun'],
    'Mimosa Beach and Jolly Roger':               ['Mimosa Beach', 'Jolly Roger'],
    'Sangria Sunset, Jolly Roger':                ['Sangria Sunset', 'Jolly Roger'],
    'Sangria Sunset, Jolly Roger, and Mimosa Beach': ['Sangria Sunset', 'Jolly Roger', 'Mimosa Beach'],
}

# Individual SSS properties (the base units that actually exist as rentable units)
individual_sss = [u for u in sss_units if u not in COMBINED_LISTINGS]

# Verify all individual SSS properties exist in the data
rooms_in_data = df_clean['Room'].unique()
missing_in_data = [u for u in individual_sss if u not in rooms_in_data]
if missing_in_data:
    print(f"\nWARNING: SSS properties not found in raw data: {missing_in_data}")

# Verify same-store criteria: properties must have bookings in BOTH 2025 and 2026
rooms_2025 = set(df_clean[df_clean['creation_year'] == 2025]['Room'].unique())
rooms_2026 = set(df_clean[df_clean['creation_year'] == 2026]['Room'].unique())

sss_individual_set = [u for u in individual_sss if u in rooms_2025 and u in rooms_2026]
print(f"\nSame-store set: {len(sss_individual_set)} individual properties with data in both years")

not_both_years = [u for u in individual_sss if u not in sss_individual_set]
if not_both_years:
    print(f"  Properties missing from one year: {not_both_years}")

# ============================================================
# STEP 3 — HANDLE COMBINED/DOUBLE LISTINGS
# ============================================================

# When multiple properties are booked together, revenue is recorded under the
# combined listing name. We split this revenue equally across the component units.

def split_combined_bookings(df_in):
    """
    Detects combined listing bookings and splits their revenue
    equally across component properties. Returns expanded DataFrame.
    """
    rows_normal = []
    rows_split = []

    for _, row in df_in.iterrows():
        room = row['Room']
        matched_combined = None

        # Check if this room matches any combined listing
        for combined_name, components in COMBINED_LISTINGS.items():
            if room == combined_name:
                matched_combined = (combined_name, components)
                break

        if matched_combined:
            combined_name, components = matched_combined
            n = len(components)
            for comp in components:
                new_row = row.copy()
                new_row['Room'] = comp
                new_row['revenue'] = row['revenue'] / n
                new_row['is_combined_listing'] = True
                new_row['combined_listing_source'] = combined_name
                new_row['original_revenue'] = row['revenue']
                rows_split.append(new_row)
        else:
            row_copy = row.copy()
            row_copy['is_combined_listing'] = False
            row_copy['combined_listing_source'] = None
            row_copy['original_revenue'] = row['revenue']
            rows_normal.append(row_copy)

    result = pd.DataFrame(rows_normal + rows_split)
    return result

print("\nProcessing combined listings...")
df_expanded = split_combined_bookings(df_clean)

combined_count = df_expanded['is_combined_listing'].sum()
combined_revenue = df_clean[df_clean['Room'].isin(COMBINED_LISTINGS.keys())]['revenue'].sum()
print(f"  Combined booking records detected: {df_clean['Room'].isin(COMBINED_LISTINGS.keys()).sum()}")
print(f"  After splitting: {combined_count} split records created")
print(f"  Combined listing revenue redistributed: ${combined_revenue:,.2f}")

# Filter to SSS properties only
df_sss = df_expanded[df_expanded['Room'].isin(sss_individual_set)].copy()
print(f"\nSSS dataset: {df_sss.shape[0]} records across {df_sss['Room'].nunique()} properties")

# ============================================================
# STEP 4 — DEFINE COMPARABLE YTD PERIOD
# ============================================================

# Latest creation date in 2026
latest_2026 = df_sss[df_sss['creation_year'] == 2026]['creation_date'].max()
cutoff_doy = latest_2026.timetuple().tm_yday  # day of year

# Build comparable cutoff for 2025 (same day-of-year)
cutoff_2025 = pd.Timestamp(year=2025, month=latest_2026.month, day=latest_2026.day,
                           hour=23, minute=59, second=59)

print(f"\nComparable YTD period:")
print(f"  2026: Jan 1 -> {latest_2026.strftime('%b %d, %Y')} (day {cutoff_doy})")
print(f"  2025: Jan 1 -> {cutoff_2025.strftime('%b %d, %Y')} (day {cutoff_doy})")

# Apply YTD filters
df_2025 = df_sss[
    (df_sss['creation_year'] == 2025) &
    (df_sss['creation_date'] <= cutoff_2025)
].copy()

df_2026 = df_sss[
    (df_sss['creation_year'] == 2026)
].copy()

print(f"\n  2025 YTD records: {len(df_2025)}")
print(f"  2026 YTD records: {len(df_2026)}")

# ============================================================
# STEP 5 — CALCULATE SSS METRICS (Property Level)
# ============================================================

rev_2025 = df_2025.groupby('Room')['revenue'].sum().rename('Revenue_YTD_2025')
rev_2026 = df_2026.groupby('Room')['revenue'].sum().rename('Revenue_YTD_2026')

sss_table = pd.DataFrame({
    'Revenue_YTD_2025': rev_2025,
    'Revenue_YTD_2026': rev_2026,
}).fillna(0)

sss_table['Absolute_Change'] = sss_table['Revenue_YTD_2026'] - sss_table['Revenue_YTD_2025']
sss_table['Pct_Change'] = np.where(
    sss_table['Revenue_YTD_2025'] > 0,
    (sss_table['Revenue_YTD_2026'] - sss_table['Revenue_YTD_2025']) / sss_table['Revenue_YTD_2025'],
    np.where(sss_table['Revenue_YTD_2026'] > 0, np.inf, 0)
)

# Add segment info
sss_table['Segment'] = sss_table.index.map(lambda x: sss_segments.get(x, 'Unknown'))

sss_table = sss_table.sort_values('Pct_Change', ascending=True)

# ============================================================
# STEP 6 — CHANNEL ANALYSIS
# ============================================================

# Revenue by property + channel for each year
channel_2025 = df_2025.groupby(['Room', 'channel'])['revenue'].sum().unstack(fill_value=0)
channel_2026 = df_2026.groupby(['Room', 'channel'])['revenue'].sum().unstack(fill_value=0)

# Ensure same columns in both
all_channels = sorted(set(channel_2025.columns) | set(channel_2026.columns))
for ch in all_channels:
    if ch not in channel_2025.columns:
        channel_2025[ch] = 0
    if ch not in channel_2026.columns:
        channel_2026[ch] = 0

channel_2025 = channel_2025[all_channels]
channel_2026 = channel_2026[all_channels]

# Channel share per property (2026)
channel_share_2026 = channel_2026.div(channel_2026.sum(axis=1), axis=0).fillna(0)

# YoY change by channel
channel_yoy = (channel_2026 - channel_2025)

# Channel-level summary across all properties
channel_summary = pd.DataFrame({
    'Revenue_2025': channel_2025.sum(),
    'Revenue_2026': channel_2026.sum(),
})
channel_summary['Change'] = channel_summary['Revenue_2026'] - channel_summary['Revenue_2025']
channel_summary['Pct_Change'] = np.where(
    channel_summary['Revenue_2025'] > 0,
    channel_summary['Change'] / channel_summary['Revenue_2025'],
    0
)
channel_summary['Share_2026'] = channel_summary['Revenue_2026'] / channel_summary['Revenue_2026'].sum()

# ============================================================
# STEP 7 — PACING STATUS
# ============================================================

def classify_pacing(pct):
    if pct == np.inf:
        return 'New in 2026'
    elif pct > 0.10:
        return 'Pacing Ahead (>10%)'
    elif pct > 0:
        return 'Pacing Ahead (0-10%)'
    elif pct > -0.10:
        return 'Pacing Behind (0-10%)'
    else:
        return 'Pacing Behind (>10%)'

sss_table['Pacing_Status'] = sss_table['Pct_Change'].apply(classify_pacing)

# ============================================================
# STEP 9 — ADVANCED INSIGHT FLAGS
# ============================================================

# Dominant channel per property (2026)
dominant_channel = channel_share_2026.idxmax(axis=1).rename('Dominant_Channel')
dominant_share = channel_share_2026.max(axis=1).rename('Dominant_Channel_Share')

sss_table = sss_table.join(dominant_channel).join(dominant_share)

# Combined listing revenue impact per property
combined_rev_2025 = df_2025[df_2025['is_combined_listing']].groupby('Room')['revenue'].sum()
combined_rev_2026 = df_2026[df_2026['is_combined_listing']].groupby('Room')['revenue'].sum()
combined_total = (combined_rev_2025.add(combined_rev_2026, fill_value=0)).rename('Combined_Listing_Revenue')
total_rev = (rev_2025.add(rev_2026, fill_value=0))
combined_pct = (combined_total / total_rev).fillna(0).rename('Combined_Listing_Pct')

sss_table = sss_table.join(combined_total).join(combined_pct)
sss_table['Combined_Listing_Revenue'] = sss_table['Combined_Listing_Revenue'].fillna(0)
sss_table['Combined_Listing_Pct'] = sss_table['Combined_Listing_Pct'].fillna(0)

# ============================================================
# STEP 8 — OUTPUT RESULTS
# ============================================================

import sys, io
sys.stdout = io.TextIOWrapper(sys.stdout.buffer, encoding='utf-8')

print("\n" + "=" * 80)
print("SSS ANALYSIS RESULTS")
print("=" * 80)

# --- Table 1: Property-Level SSS Performance ---
print("\n--- TABLE 1: Property-Level SSS Performance ---")
display_cols = [
    'Segment', 'Revenue_YTD_2025', 'Revenue_YTD_2026',
    'Absolute_Change', 'Pct_Change', 'Pacing_Status',
    'Dominant_Channel', 'Dominant_Channel_Share',
    'Combined_Listing_Revenue', 'Combined_Listing_Pct'
]
sss_display = sss_table[display_cols].copy()
sss_display['Revenue_YTD_2025'] = sss_display['Revenue_YTD_2025'].map('${:,.2f}'.format)
sss_display['Revenue_YTD_2026'] = sss_display['Revenue_YTD_2026'].map('${:,.2f}'.format)
sss_display['Absolute_Change'] = sss_display['Absolute_Change'].map('${:,.2f}'.format)
sss_display['Pct_Change'] = sss_display['Pct_Change'].map(
    lambda x: 'N/A (new)' if x == np.inf else f'{x:.1%}'
)
sss_display['Dominant_Channel_Share'] = sss_display['Dominant_Channel_Share'].map('{:.0%}'.format)
sss_display['Combined_Listing_Revenue'] = sss_display['Combined_Listing_Revenue'].map('${:,.2f}'.format)
sss_display['Combined_Listing_Pct'] = sss_display['Combined_Listing_Pct'].map('{:.1%}'.format)

pd.set_option('display.max_rows', None)
pd.set_option('display.max_columns', None)
pd.set_option('display.width', 200)
pd.set_option('display.max_colwidth', 30)
print(sss_display.to_string())

# --- Table 2: Channel Breakdown ---
print("\n\n--- TABLE 2: Channel Revenue Summary (All Properties) ---")
ch_display = channel_summary.copy()
ch_display['Revenue_2025'] = ch_display['Revenue_2025'].map('${:,.2f}'.format)
ch_display['Revenue_2026'] = ch_display['Revenue_2026'].map('${:,.2f}'.format)
ch_display['Change'] = ch_display['Change'].map('${:,.2f}'.format)
ch_display['Pct_Change'] = ch_display['Pct_Change'].map('{:.1%}'.format)
ch_display['Share_2026'] = ch_display['Share_2026'].map('{:.1%}'.format)
print(ch_display.to_string())

# --- Table 3: Properties Pacing Behind ---
print("\n\n--- TABLE 3: Properties Pacing Behind ---")
behind = sss_table[sss_table['Pct_Change'] < 0].sort_values('Pct_Change')
behind_display = behind[['Segment', 'Revenue_YTD_2025', 'Revenue_YTD_2026', 'Absolute_Change', 'Pct_Change', 'Dominant_Channel']].copy()
behind_display['Revenue_YTD_2025'] = behind_display['Revenue_YTD_2025'].map('${:,.2f}'.format)
behind_display['Revenue_YTD_2026'] = behind_display['Revenue_YTD_2026'].map('${:,.2f}'.format)
behind_display['Absolute_Change'] = behind_display['Absolute_Change'].map('${:,.2f}'.format)
behind_display['Pct_Change'] = behind_display['Pct_Change'].map('{:.1%}'.format)
print(behind_display.to_string())

# --- Summary Metrics ---
print("\n\n--- SUMMARY METRICS ---")
total_2025 = sss_table['Revenue_YTD_2025'].sum()
total_2026 = sss_table['Revenue_YTD_2026'].sum()
total_change = total_2026 - total_2025
total_pct = total_change / total_2025 if total_2025 > 0 else 0

n_behind = (sss_table['Pct_Change'] < 0).sum()
n_ahead = (sss_table['Pct_Change'] > 0).sum()
n_total = len(sss_table)

print(f"  Total Revenue YTD 2025:      ${total_2025:>12,.2f}")
print(f"  Total Revenue YTD 2026:      ${total_2026:>12,.2f}")
print(f"  Total YoY Change:            ${total_change:>12,.2f}  ({total_pct:.1%})")
print(f"")
print(f"  Properties analyzed:          {n_total}")
print(f"  Pacing Ahead:                 {n_ahead}  ({n_ahead/n_total:.0%})")
print(f"  Pacing Behind:                {n_behind}  ({n_behind/n_total:.0%})")
print(f"")

# Segment-level summary
print("  --- By Segment ---")
seg_summary = sss_table.groupby('Segment').agg(
    Properties=('Revenue_YTD_2025', 'count'),
    Rev_2025=('Revenue_YTD_2025', 'sum'),
    Rev_2026=('Revenue_YTD_2026', 'sum'),
    Behind=('Pct_Change', lambda x: (x < 0).sum()),
).reset_index()
seg_summary['Change'] = seg_summary['Rev_2026'] - seg_summary['Rev_2025']
seg_summary['Pct'] = seg_summary['Change'] / seg_summary['Rev_2025']
for _, row in seg_summary.iterrows():
    print(f"    {row['Segment']}: {row['Properties']} props | "
          f"${row['Rev_2025']:,.0f} -> ${row['Rev_2026']:,.0f} ({row['Pct']:.1%}) | "
          f"{row['Behind']} behind")

# ============================================================
# EXPORT TO EXCEL
# ============================================================

OUTPUT_FILE = 'SSS_Analysis_Results.xlsx'

with pd.ExcelWriter(OUTPUT_FILE, engine='openpyxl') as writer:
    # Sheet 1: Property-level SSS
    sss_export = sss_table.copy()
    sss_export.index.name = 'Property'
    sss_export.to_excel(writer, sheet_name='SSS Performance')

    # Sheet 2: Channel breakdown per property (2026)
    channel_2026_export = channel_2026.copy()
    channel_2026_export.index.name = 'Property'
    channel_2026_export.to_excel(writer, sheet_name='Channel Breakdown 2026')

    # Sheet 3: Channel breakdown per property (2025)
    channel_2025_export = channel_2025.copy()
    channel_2025_export.index.name = 'Property'
    channel_2025_export.to_excel(writer, sheet_name='Channel Breakdown 2025')

    # Sheet 4: Channel summary
    channel_summary.index.name = 'Channel'
    channel_summary.to_excel(writer, sheet_name='Channel Summary')

    # Sheet 5: Properties pacing behind
    behind_export = sss_table[sss_table['Pct_Change'] < 0].copy()
    behind_export.index.name = 'Property'
    behind_export.to_excel(writer, sheet_name='Pacing Behind')

    # Sheet 6: Detailed combined listing impact
    combined_detail = df_expanded[df_expanded['is_combined_listing']].copy()
    if len(combined_detail) > 0:
        combined_detail_export = combined_detail[
            ['creation_date', 'Room', 'combined_listing_source', 'revenue', 'original_revenue', 'channel', 'booking_status']
        ].sort_values('creation_date')
        combined_detail_export.to_excel(writer, sheet_name='Combined Listing Detail', index=False)

print(f"\n\nResults exported to: {OUTPUT_FILE}")
print("Done.")

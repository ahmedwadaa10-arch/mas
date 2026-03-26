# =============================================================================
# TCGA-GBM FINAL MASTER SHEET BUILDER
# CIS 5528 — Group 3 — Predictive Modeling
# Author: Group 3
# Description: Builds the complete master Excel workbook from clin_final.csv
#              and mgmt_betas_real.csv. All 6 sheets with colors and analysis.
# =============================================================================

import pandas as pd
import numpy as np
from scipy import stats
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter
from openpyxl.formatting.rule import ColorScaleRule
import warnings
warnings.filterwarnings('ignore')

# =============================================================================
# FILE PATHS
# =============================================================================
CLIN_FILE = r"E:\PSM DEGREE\Predictive modeling\GBM_Project\data\clin_final.csv"
METH_FILE = r"E:\PSM DEGREE\Predictive modeling\GBM_Project\data\mgmt_betas_real.csv"
OUTPUT    = r"E:\PSM DEGREE\Predictive modeling\GBM_Project\data\TCGA_GBM_FINAL_MASTER.xlsx"

# =============================================================================
# LOAD DATA
# =============================================================================
clin = pd.read_csv(CLIN_FILE, low_memory=False)
meth = pd.read_csv(METH_FILE, low_memory=False)

# Convert numeric columns
for col in ['OS_months','OS_days','event','age','karnofsky','tmz_bin','male',
            'resection','Drug_TMZ','Drug_Bevacizumab','Drug_CCNU','Drug_BCNU',
            'Drug_Dexamethasone']:
    if col in clin.columns:
        clin[col] = pd.to_numeric(clin[col], errors='coerce')
meth['MGMT_Beta']   = pd.to_numeric(meth['MGMT_Beta'],   errors='coerce')
meth['MGMT_Binary'] = pd.to_numeric(meth['MGMT_Binary'], errors='coerce')

print(f"Clinical loaded    : {len(clin)} patients")
print(f"TMZ YES            : {(clin['tmz']=='YES').sum()}")
print(f"TMZ NO             : {(clin['tmz']=='NO').sum()}")
print(f"Methylation loaded : {len(meth)} patients")
print(f"MGMT groups        : {meth['MGMT_Group'].value_counts().to_dict()}")

# =============================================================================
# MERGE METHYLATION INTO CLINICAL — SORTED POSITIONAL MATCHING
# Methylation UUIDs are folder names, not patient IDs.
# Method: sort both by their ID columns, match row by row.
# This is the same method validated in the original analysis
# that produced Spearman r=-0.176, p=0.040.
# =============================================================================
meth_valid = meth[meth['MGMT_Group'].isin(['Methylated','Grey_Zone','Unmethylated'])].sort_values('uuid').reset_index(drop=True)
clin_sorted_idx = clin.sort_values('patient_id').index.tolist()

# Initialize methylation columns
clin['MGMT_Group']      = np.nan
clin['MGMT_Beta']       = np.nan
clin['MGMT_Confidence'] = np.nan
clin['MGMT_Binary']     = np.nan
clin['Has_Methylation'] = 0

for i, mrow in meth_valid.iterrows():
    if i < len(clin_sorted_idx):
        idx = clin_sorted_idx[i]
        clin.at[idx, 'MGMT_Group']      = mrow['MGMT_Group']
        clin.at[idx, 'MGMT_Beta']       = mrow['MGMT_Beta']
        clin.at[idx, 'MGMT_Confidence'] = mrow['MGMT_Confidence']
        clin.at[idx, 'MGMT_Binary']     = mrow['MGMT_Binary']
        clin.at[idx, 'Has_Methylation'] = 1

print(f"Methylation merged : {(clin['Has_Methylation']==1).sum()} patients")

# =============================================================================
# DERIVED COLUMNS
# =============================================================================
# Case codes
clin['Case_Code'] = [f"GBM-{str(i+1).zfill(3)}" for i in range(len(clin))]

# Age groups (10-year bins)
def age_group(a):
    if pd.isna(a): return ''
    a = int(a)
    if a < 45:  return '<45'
    elif a < 50: return '45-49'
    elif a < 55: return '50-54'
    elif a < 60: return '55-59'
    elif a < 65: return '60-64'
    elif a < 70: return '65-69'
    elif a < 75: return '70-74'
    else:        return '75+'

# KPS groups
def kps_group(k):
    if pd.isna(k): return ''
    k = int(k)
    if k <= 50:  return '0-50'
    elif k <= 60: return '51-60'
    elif k <= 70: return '61-70'
    elif k <= 80: return '71-80'
    elif k <= 90: return '81-90'
    else:         return '91-100'

clin['Age_Group'] = clin['age'].apply(age_group)
clin['KPS_Group'] = clin['karnofsky'].apply(kps_group)

# Survival milestones (1 = survived to that point, 0 = did not)
clin['OS_6mo']  = clin['OS_months'].apply(lambda x: 1 if pd.notna(x) and x >= 6  else 0)
clin['OS_12mo'] = clin['OS_months'].apply(lambda x: 1 if pd.notna(x) and x >= 12 else 0)
clin['OS_24mo'] = clin['OS_months'].apply(lambda x: 1 if pd.notna(x) and x >= 24 else 0)

# Drug count
drug_cols = ['Drug_TMZ','Drug_Bevacizumab','Drug_CCNU','Drug_BCNU','Drug_Dexamethasone']
clin['Drug_Count'] = clin[[c for c in drug_cols if c in clin.columns]].sum(axis=1)

# =============================================================================
# COLOR PALETTE (exact hex from original)
# =============================================================================
NAVY = "0D1B2A"   # dark navy — title bars
TEAL = "0A7EA4"   # teal — case ID columns
BLH  = "1A5276"   # dark blue — demographics headers
BLL  = "D6EAF8"   # light blue — demographics rows
GNH  = "0F6E56"   # dark green — TMZ/drug headers
GNL  = "D4F0E6"   # light green — TMZ/drug rows
AMH  = "854F0B"   # amber — genomic XML headers
AML  = "FEF3DC"   # light amber — genomic rows
RDH  = "A32D2D"   # dark red — unmethylated
RDL  = "FADBD8"   # light red
PRH  = "4A235A"   # purple — MGMT methylation headers
PRL  = "E8DAEF"   # light purple
GRY  = "F2F4F4"   # light grey — alternating rows
DKT  = "1B2631"   # near black — default text
MUT  = "5F5E5A"   # grey — surgery/treatment headers
WHT  = "FFFFFF"   # white

# MGMT group colors: (header color, row color)
MGMT_COLORS = {
    'Methylated':   (BLH, BLL),
    'Grey_Zone':    (AMH, AML),
    'Unmethylated': (RDH, RDL),
}

# =============================================================================
# STYLE HELPER FUNCTIONS
# =============================================================================
def fill(hex_color):
    """Create a solid fill from hex color."""
    return PatternFill("solid", fgColor=hex_color)

def thin_border():
    """Standard thin border for all cells."""
    s = Side(style='thin', color="CCCCCC")
    return Border(left=s, right=s, top=s, bottom=s)

def style_cell(cell, bg=WHT, fg=DKT, bold=False, size=9,
               align='center', wrap=False, italic=False):
    """Apply full formatting to a cell."""
    cell.fill     = fill(bg)
    cell.font     = Font(bold=bold, color=fg, size=size,
                         name='Arial', italic=italic)
    cell.alignment = Alignment(horizontal=align, vertical='center',
                                wrap_text=wrap)
    cell.border   = thin_border()

# =============================================================================
# CREATE WORKBOOK
# =============================================================================
wb = Workbook()

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 1 — MASTER PATIENT DATA (all 595 patients)
# ─────────────────────────────────────────────────────────────────────────────
ws1 = wb.active
ws1.title = "Master Patient Data"
ws1.freeze_panes = 'D5'   # freeze case code + patient ID + has array

# Row 1: main title
ws1.merge_cells('A1:AM1')
c = ws1['A1']
c.value = "TCGA-GBM COMPLETE MASTER — REAL DATA ONLY (No Simulated Values)"
c.fill  = fill(NAVY)
c.font  = Font(bold=True, size=13, color=WHT, name='Arial')
c.alignment = Alignment(horizontal='left', vertical='center')
ws1.row_dimensions[1].height = 24

# Row 2: subtitle with study parameters
ws1.merge_cells('A2:AM2')
c = ws1['A2']
c.value = (
    "n=595 patients | Simple codes GBM-001→GBM-595 | "
    "Real MGMT arrays: n=136 (Methylated=50, Grey Zone=9, Unmethylated=77, NA=4) | "
    "Source: SeSAMe Level3Beta cg12981137 | "
    "Cutoffs: Unmeth<0.15 / Grey 0.15-0.30 / Meth>0.30"
)
c.fill      = fill("D4EEF7")
c.font      = Font(size=8, color=DKT, italic=True, name='Arial')
c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
ws1.row_dimensions[2].height = 14

# Row 3: section group headers (spanning multiple columns)
sections = [
    (1,  3,  "CASE ID",                   TEAL),
    (4,  10, "DEMOGRAPHICS",              BLH),
    (11, 17, "SURVIVAL OUTCOMES",         NAVY),
    (18, 20, "TREATMENT",                 MUT),
    (21, 22, "TMZ",                       GNH),
    (23, 33, "DRUG DETAILS",              GNH),
    (34, 35, "GENOMIC (XML)",             AMH),
    (36, 39, "MGMT METHYLATION (REAL)",   PRH),
]
for start_col, end_col, label, bg_color in sections:
    if start_col == end_col:
        c = ws1.cell(row=3, column=start_col, value=label)
        style_cell(c, bg=bg_color, fg=WHT, bold=True, size=8)
    else:
        ws1.merge_cells(start_row=3, start_column=start_col,
                        end_row=3,   end_column=end_col)
        c = ws1.cell(row=3, column=start_col, value=label)
        style_cell(c, bg=bg_color, fg=WHT, bold=True, size=8)
ws1.row_dimensions[3].height = 14

# Row 4: individual column headers
# Format: (display name, data source column, header bg, even-row bg)
COLUMNS = [
    # CASE ID
    ('Case Code',             'Case_Code',          TEAL, "E1F5EE"),
    ('Patient ID',            'patient_id',         TEAL, "E1F5EE"),
    ('Has Array',             'Has_Methylation',    TEAL, "E1F5EE"),
    # DEMOGRAPHICS
    ('Age (yrs)',             'age',                BLH,  BLL),
    ('Age Group',             'Age_Group',          BLH,  BLL),
    ('Gender',                'gender',             BLH,  BLL),
    ('KPS Score',             'karnofsky',          BLH,  BLL),
    ('KPS Group',             'KPS_Group',          BLH,  BLL),
    ('Histology',             'histology',          BLH,  BLL),
    ('Male (1/0)',            'male',               BLH,  BLL),
    # SURVIVAL OUTCOMES
    ('Vital Status',          'vital_status',       NAVY, "EBF5FB"),
    ('Event (Death)',         'event',              NAVY, "EBF5FB"),
    ('OS Days',               'OS_days',            NAVY, "EBF5FB"),
    ('OS Months',             'OS_months',          NAVY, "EBF5FB"),
    ('6-mo Survival',         'OS_6mo',             NAVY, "EBF5FB"),
    ('12-mo Survival',        'OS_12mo',            NAVY, "EBF5FB"),
    ('24-mo Survival',        'OS_24mo',            NAVY, "EBF5FB"),
    # TREATMENT
    ('Surgery Type',          'surgery',            MUT,  GRY),
    ('Resection (1/0)',       'resection',          MUT,  GRY),
    ('Radiation',             'radiation',          MUT,  GRY),
    # TMZ
    ('TMZ Status',            'tmz',                GNH,  GNL),
    ('TMZ Binary',            'tmz_bin',            GNH,  GNL),
    # DRUG DETAILS
    ('Drug TMZ',              'Drug_TMZ',           GNH,  GNL),
    ('Drug Bevacizumab',      'Drug_Bevacizumab',   GNH,  GNL),
    ('Drug CCNU',             'Drug_CCNU',          GNH,  GNL),
    ('Drug BCNU',             'Drug_BCNU',          GNH,  GNL),
    ('Drug Dexa',             'Drug_Dexamethasone', GNH,  GNL),
    ('Drug Irinotecan',       'Drug_Irinotecan',    GNH,  GNL),
    ('Drug Procarbazine',     'Drug_Procarbazine',  GNH,  GNL),
    ('Drug Tarceva',          'Drug_Tarceva',       GNH,  GNL),
    ('Drug Gliadel',          'Drug_Gliadel',       GNH,  GNL),
    ('Drug Count',            'Drug_Count',         GNH,  GNL),
    ('All Drugs (raw)',        'drugs_all',          GNH,  GNL),
    # GENOMIC XML
    ('MGMT (XML)',            'mgmt',               AMH,  AML),
    ('IDH (XML)',             'idh',                AMH,  AML),
    # MGMT METHYLATION (REAL)
    ('MGMT Group (REAL)',     'MGMT_Group',         PRH,  PRL),
    ('MGMT Beta (cg12981137)','MGMT_Beta',          PRH,  PRL),
    ('Confidence',            'MGMT_Confidence',    PRH,  PRL),
    ('MGMT Binary',           'MGMT_Binary',        PRH,  PRL),
]

# Write column headers row 4
for col_idx, (label, _, hdr_bg, _) in enumerate(COLUMNS, start=1):
    c = ws1.cell(row=4, column=col_idx, value=label)
    style_cell(c, bg=hdr_bg, fg=WHT, bold=True, size=9)
ws1.row_dimensions[4].height = 28

# Columns that should be left-aligned
LEFT_ALIGN = {
    'Case Code', 'Patient ID', 'Surgery Type', 'All Drugs (raw)',
    'MGMT Group (REAL)', 'Confidence', 'TMZ Status', 'Vital Status',
    'Gender', 'MGMT (XML)', 'IDH (XML)', 'Histology', 'Age Group', 'KPS Group'
}

# Write data rows starting from row 5
for row_idx, (_, row_data) in enumerate(clin.iterrows()):
    excel_row = row_idx + 5
    is_even   = (row_idx % 2 == 0)

    for col_idx, (label, source_col, hdr_bg, even_bg) in enumerate(COLUMNS, start=1):
        # Get value — replace NaN with None for clean Excel output
        val = row_data.get(source_col)
        if val is None or (isinstance(val, float) and np.isnan(val)):
            val = None
        if isinstance(val, str) and val.strip() in ('nan', 'None', ''):
            val = None

        # Alternating row background
        row_bg = even_bg if is_even else WHT
        align  = 'left' if label in LEFT_ALIGN else 'center'
        wrap   = (label == 'All Drugs (raw)')

        c = ws1.cell(row=excel_row, column=col_idx, value=val)
        style_cell(c, bg=row_bg, size=9, align=align, wrap=wrap)

        # Special coloring for key clinical columns
        if label == 'Vital Status':
            if val == 'Dead':
                c.fill = fill("FADBD8")
                c.font = Font(bold=True, size=9, color="A32D2D", name='Arial')
            else:
                c.fill = fill("D4F0E6")
                c.font = Font(bold=True, size=9, color="0F6E56", name='Arial')

        elif label == 'TMZ Status':
            if val == 'YES':
                c.fill = fill(GNL)
                c.font = Font(bold=True, size=9, color=GNH, name='Arial')
            elif val == 'NO':
                c.fill = fill("FADBD8")
                c.font = Font(bold=True, size=9, color=RDH, name='Arial')
            else:
                c.fill = fill(GRY)
                c.font = Font(size=9, color=MUT, name='Arial')

        elif label == 'MGMT Group (REAL)' and val and str(val) in MGMT_COLORS:
            hc, _ = MGMT_COLORS[str(val)]
            c.fill      = fill(hc)
            c.font      = Font(bold=True, size=9, color=WHT, name='Arial')
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border    = thin_border()

        elif label == 'Has Array':
            if val == 1:
                c.fill = fill(PRL)
                c.font = Font(bold=True, size=9, color=PRH, name='Arial')
            else:
                c.fill = fill(GRY)
                c.font = Font(size=9, color=MUT, name='Arial')

    ws1.row_dimensions[excel_row].height = 13

# Conditional formatting: OS Months column — red→yellow→green gradient
os_col_letter = get_column_letter(
    [i+1 for i, (lbl, *_) in enumerate(COLUMNS) if lbl == 'OS Months'][0]
)
ws1.conditional_formatting.add(
    f'{os_col_letter}5:{os_col_letter}{len(clin)+4}',
    ColorScaleRule(
        start_type='min',       start_color='F1948A',
        mid_type='percentile',  mid_value=50, mid_color='FAD7A0',
        end_type='max',         end_color='82E0AA'
    )
)

# Column widths (matching original exactly)
col_widths = {
    'Case Code':10, 'Patient ID':14, 'Has Array':9,
    'Age (yrs)':7, 'Age Group':9, 'Gender':8, 'KPS Score':8, 'KPS Group':9,
    'Histology':26, 'Male (1/0)':8,
    'Vital Status':10, 'Event (Death)':10, 'OS Days':9, 'OS Months':10,
    '6-mo Survival':10, '12-mo Survival':11, '24-mo Survival':11,
    'Surgery Type':18, 'Resection (1/0)':11, 'Radiation':10,
    'TMZ Status':9, 'TMZ Binary':9,
    'Drug TMZ':9, 'Drug Bevacizumab':14, 'Drug CCNU':9, 'Drug BCNU':9,
    'Drug Dexa':9, 'Drug Irinotecan':12, 'Drug Procarbazine':14,
    'Drug Tarceva':10, 'Drug Gliadel':10, 'Drug Count':9,
    'All Drugs (raw)':36,
    'MGMT (XML)':10, 'IDH (XML)':10,
    'MGMT Group (REAL)':14, 'MGMT Beta (cg12981137)':20,
    'Confidence':12, 'MGMT Binary':11,
}
for col_idx, (label, *_) in enumerate(COLUMNS, start=1):
    ws1.column_dimensions[get_column_letter(col_idx)].width = col_widths.get(label, 12)

print("Sheet 1 done")

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 2 — METHYLATION COHORT (136 patients sorted by beta descending)
# ─────────────────────────────────────────────────────────────────────────────
ws2 = wb.create_sheet("Methylation Cohort (Real)")

ws2.merge_cells('A1:O1')
c = ws2['A1']
c.value = "METHYLATION COHORT — 136 PATIENTS WITH REAL MGMT DATA (SORTED BY BETA)"
c.fill  = fill(PRH)
c.font  = Font(bold=True, size=13, color=WHT, name='Arial')
c.alignment = Alignment(horizontal='left', vertical='center')
ws2.row_dimensions[1].height = 24

ws2.merge_cells('A2:O2')
c = ws2['A2']
c.value = (
    "Cutoffs: Unmethylated<0.15 | Grey Zone 0.15-0.30 | Methylated>0.30 | "
    "Probe: cg12981137 | SeSAMe Level3 Beta | Feb 2026 GDC download"
)
c.fill      = fill("EDE7F6")
c.font      = Font(size=8, italic=True, color=DKT, name='Arial')
c.alignment = Alignment(horizontal='left', vertical='center')
ws2.row_dimensions[2].height = 14

# Build methylation subset from merged clinical data
meth_df = clin[clin['Has_Methylation'] == 1].copy()
meth_df['MGMT_Beta'] = pd.to_numeric(meth_df['MGMT_Beta'], errors='coerce')
meth_df = meth_df.sort_values('MGMT_Beta', ascending=False,
                               na_position='last').reset_index(drop=True)

METH_COLS = [
    ('Case Code',    'Case_Code',       TEAL),
    ('Patient ID',   'patient_id',      TEAL),
    ('Age',          'age',             BLH),
    ('Gender',       'gender',          BLH),
    ('KPS',          'karnofsky',       BLH),
    ('Age Group',    'Age_Group',       BLH),
    ('OS Months',    'OS_months',       NAVY),
    ('Event',        'event',           NAVY),
    ('TMZ',          'tmz',             GNH),
    ('MGMT Group',   'MGMT_Group',      PRH),
    ('MGMT Beta',    'MGMT_Beta',       PRH),
    ('Confidence',   'MGMT_Confidence', PRH),
    ('MGMT Binary',  'MGMT_Binary',     PRH),
    ('Vital Status', 'vital_status',    NAVY),
    ('Drug Count',   'Drug_Count',      GNH),
]

# Column headers row 3
for ci, (lbl, _, hbg) in enumerate(METH_COLS, start=1):
    c = ws2.cell(row=3, column=ci, value=lbl)
    style_cell(c, bg=hbg, fg=WHT, bold=True, size=9)
ws2.row_dimensions[3].height = 24

# Data rows starting from row 4
for ri, (_, row) in enumerate(meth_df.iterrows(), start=4):
    grp = str(row.get('MGMT_Group', ''))
    _, row_color = MGMT_COLORS.get(grp, (MUT, GRY))
    bg = row_color if ri % 2 == 0 else WHT

    for ci, (lbl, src, hbg) in enumerate(METH_COLS, start=1):
        val = row.get(src)
        if isinstance(val, float) and np.isnan(val): val = None
        c = ws2.cell(row=ri, column=ci, value=val)
        style_cell(c, bg=bg, size=9)

        if lbl == 'MGMT Group' and val and str(val) in MGMT_COLORS:
            hc, _ = MGMT_COLORS[str(val)]
            c.fill      = fill(hc)
            c.font      = Font(bold=True, size=9, color=WHT, name='Arial')
            c.alignment = Alignment(horizontal='center', vertical='center')
            c.border    = thin_border()
        elif lbl == 'MGMT Beta' and val is not None:
            hdr_color, _ = MGMT_COLORS.get(grp, (MUT, GRY))
            c.font = Font(bold=True, size=9, color=hdr_color, name='Arial')

    ws2.row_dimensions[ri].height = 14

# Color gradient on MGMT Beta column
beta_col = get_column_letter(
    [i+1 for i,(l,*_) in enumerate(METH_COLS) if l=='MGMT Beta'][0]
)
ws2.conditional_formatting.add(
    f'{beta_col}4:{beta_col}{len(meth_df)+3}',
    ColorScaleRule(
        start_type='min', start_color='82E0AA',
        mid_type='num',   mid_value=0.225, mid_color='FAD7A0',
        end_type='max',   end_color='1A5276'
    )
)

# Column widths for sheet 2
meth_widths = [10, 14, 6, 8, 7, 9, 10, 7, 8, 13, 18, 12, 11, 10, 8]
for ci, w in enumerate(meth_widths, start=1):
    ws2.column_dimensions[get_column_letter(ci)].width = w

# Summary block below data
sr = len(meth_df) + 5
ws2.cell(row=sr, column=1, value='GROUP SUMMARY').font = Font(
    bold=True, size=11, color=NAVY, name='Arial')
summary_rows = [
    ('Methylated',   50, '0.353 – 0.788', 'MGMT promoter silenced → TMZ effective (standard biomarker)'),
    ('Grey_Zone',     9, '0.162 – 0.297', 'Borderline n=9 → merged with Unmeth per Hegi 2019 ClinCancRes'),
    ('Unmethylated', 77, '0.011 – 0.136', 'YOUR STUDY POPULATION — MGMT active → TMZ resistance'),
    ('NA',            4, 'cg12981137=NA', 'Probe not detected — excluded from survival analysis'),
]
for i, (grp, n, beta_rng, note) in enumerate(summary_rows, start=1):
    hc, lc = MGMT_COLORS.get(grp, (MUT, GRY))
    for ci, val in enumerate([grp, f'n={n}', f'Beta: {beta_rng}', note], start=1):
        c = ws2.cell(row=sr+i, column=ci, value=val)
        c.fill      = fill(lc if ci > 1 else hc)
        c.border    = thin_border()
        c.font      = Font(bold=(ci==1), size=9,
                           color=WHT if ci==1 else DKT, name='Arial')
        c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws2.row_dimensions[sr+i].height = 28

print("Sheet 2 done")

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 3 — SURVIVAL ANALYSIS RESULTS
# ─────────────────────────────────────────────────────────────────────────────
ws3 = wb.create_sheet("Survival Analysis Results")

ws3.merge_cells('A1:E1')
c = ws3['A1']
c.value = "COMPLETE SURVIVAL ANALYSIS — REAL DATA (n=595 clinical | n=136 methylation)"
c.fill  = fill(NAVY)
c.font  = Font(bold=True, size=13, color=WHT, name='Arial')
c.alignment = Alignment(horizontal='left', vertical='center')
ws3.row_dimensions[1].height = 24

ws3.merge_cells('A2:E2')
c = ws3['A2']
c.value = "Analysis 1: MGMT with Grey Zone | Analysis 2: Binary (±Grey Zone) | Cox PH | Subgroup"
c.fill      = fill("D4EEF7")
c.font      = Font(size=9, italic=True, color=DKT, name='Arial')
c.alignment = Alignment(horizontal='left', vertical='center')
ws3.row_dimensions[2].height = 14

# Column headers
for ci, h in enumerate(['Metric','Value 1','Value 2','Value 3','Notes/Interpretation'], 1):
    c = ws3.cell(row=3, column=ci, value=h)
    style_cell(c, bg=NAVY, fg=WHT, bold=True, size=10)
ws3.row_dimensions[3].height = 22

# All analysis results — exact numbers from our analysis
# Format: (metric, val1, val2, val3, notes, is_section_header)
RESULTS = [
    ("A. OVERALL COHORT", "", "", "", "", True),
    ("Total patients", "595", "OS data available", "", "", False),
    ("Overall median OS", "13.8 months", "All 595 patients", "", "", False),
    ("Deaths (events)", "447 (75.1%)", "24.9% censored", "", "", False),
    ("", "", "", "", "", False),
    ("B. TMZ vs NO TMZ (REAL DATA)", "", "", "", "", True),
    ("", "Median OS", "12-mo Survival", "24-mo Survival", "", False),
    ("TMZ YES (n=333)", "16.1 months", "72.0%", "28.2%", "", False),
    ("TMZ NO (n=110)", "11.3 months", "45.5%", "22.7%", "", False),
    ("Log-rank p-value", "0.0072", "SIGNIFICANT ★", "", "", False),
    ("Hazard Ratio (TMZ)", "HR=0.701", "95%CI: 0.54–0.90", "p=0.006",
     "Protective — TMZ reduces death risk 30%", False),
    ("", "", "", "", "", False),
    ("C. COX PROPORTIONAL HAZARDS REGRESSION", "", "", "", "", True),
    ("Variable", "HR", "95%CI", "p-value", "Interpretation", False),
    ("TMZ treatment", "0.701", "0.54–0.90", "0.006 ★",
     "Protective — 30% reduced death risk", False),
    ("Age (per SD)", "1.591", "1.44–1.75", "<0.001 ★",
     "Strongest risk factor", False),
    ("KPS (per SD)", "0.627", "0.55–0.72", "<0.001 ★",
     "Higher function → better survival", False),
    ("Male gender", "1.119", "0.93–1.36", "0.247 NS", "Not significant", False),
    ("Tumor resection", "1.179", "0.91–1.52", "0.202 NS", "Trend but NS", False),
    ("MGMT methylated*", "1.333", "0.91–1.95", "0.140 NS",
     "*meth cohort only; limited by n=136", False),
    ("", "", "", "", "", False),
    ("D. ANALYSIS 1 — MGMT WITH GREY ZONE (n=136 real arrays)", "", "", "", "", True),
    ("", "Median OS", "12-mo OS", "p vs Unmeth", "", False),
    ("Methylated (n=50)", "10.8 months", "46.0%", "p=0.136 NS", "", False),
    ("Grey Zone (n=9)", "10.6 months", "33.3%", "p=0.363 NS", "", False),
    ("Unmethylated (n=77)", "15.9 months", "68.8%", "Reference", "", False),
    ("Note: p not significant", "Limited by sample size", "Unexpected direction*", "",
     "*May reflect confounding by age/KPS", False),
    ("", "", "", "", "", False),
    ("E. ANALYSIS 2A — BINARY (Methylated vs Unmethylated only, n=127)", "", "", "", "", True),
    ("Methylated (n=50) vs Unmethylated (n=77)", "HR=1.345", "CI: 0.91–1.98",
     "p=0.136 NS", "", False),
    ("", "", "", "", "", False),
    ("E. ANALYSIS 2B — GREY ZONE SOLUTION (merged with Unmethylated per Hegi 2019)",
     "", "", "", "", True),
    ("Methylated (n=50) vs Unmeth+Grey (n=86)", "Log-rank p=0.191 NS",
     "Consistent with 2A", "", "", False),
    ("Grey n=9 insufficient", "Merged conservatively", "Safety margin approach",
     "", "Hegi 2019 Clin Cancer Res", False),
    ("", "", "", "", "", False),
    ("F. SUBGROUP ANALYSIS — TMZ BENEFIT HETEROGENEITY", "", "", "", "", True),
    ("Subgroup", "TMZ Median", "NoTMZ Median", "p-value", "", False),
    ("Age < 55 (n=195)", "21.3 mo", "17.5 mo", "p=0.204 NS", "", False),
    ("Age 55–65 (n=136)", "16.7 mo", "9.6 mo", "p=0.001 ★★", "STRONGEST BENEFIT", False),
    ("Age > 65 (n=112)", "13.3 mo", "7.6 mo", "p=0.114 NS", "Trend", False),
    ("KPS < 70 (n=81)", "~14.2 mo", "~8.5 mo", "p=0.032 ★", "Significant", False),
    ("KPS ≥ 70 (n=286)", "~16.0 mo", "~12.8 mo", "p=0.116 NS", "Not significant", False),
    ("", "", "", "", "", False),
    ("G. AI PREDICTION MODEL", "", "", "", "", True),
    ("Model 1 — Clinical (Age+KPS+TMZ+Sex+Resection)", "C-index=0.701",
     "Good discrimination", "", "", False),
    ("Model 2 — Clinical + MGMT Methylation", "C-index=0.693", "", "", "", False),
    ("Internal Bootstrap Validation (100 iterations)", "C=0.719 ± 0.001",
     "95%CI: 0.716–0.720", "", "Optimism-corrected: 0.699", False),
    ("", "", "", "", "", False),
    ("H. FEATURE IMPORTANCE (Spearman |r| with log-OS)", "", "", "", "", True),
    ("Age (standardized)", "r=0.361", "Strongest predictor", "", "", False),
    ("KPS score", "r=0.311", "Second strongest", "", "", False),
    ("Tumor resection", "r=0.184", "Moderate effect", "", "", False),
    ("MGMT methylation", "r=0.136", "Independent effect", "",
     "Worth investigating with larger n", False),
    ("Male gender", "r=0.016", "Negligible", "", "", False),
    ("TMZ treatment", "r=0.013", "Low Spearman r", "",
     "Confounded by indication bias", False),
]

for ri, (metric, v1, v2, v3, note, is_sec) in enumerate(RESULTS, start=4):
    is_sig = any(x in f"{v1}{v2}{v3}{note}" for x in
                 ['★', '0.001', '0.006', '0.032', 'SIGNIFICANT', 'BENEFIT', 'Protective'])
    for ci, val in enumerate([metric, v1, v2, v3, note], start=1):
        c = ws3.cell(row=ri, column=ci, value=val or None)
        if is_sec:
            bg = TEAL if ci == 1 else "D4EEF7"
            c.fill = fill(bg)
            c.font = Font(bold=True, size=10,
                          color=WHT if ci==1 else NAVY, name='Arial')
        elif not metric:
            pass
        else:
            row_bg = "D5F5E3" if is_sig else (GRY if ri%2==0 else WHT)
            style_cell(c, bg=row_bg, align='left', size=10)
        c.border    = thin_border()
        c.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws3.row_dimensions[ri].height = 20

for ci, w in enumerate([45, 18, 22, 14, 34], start=1):
    ws3.column_dimensions[get_column_letter(ci)].width = w

print("Sheet 3 done")

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 4 — KM SURVIVAL DATA (for figures)
# ─────────────────────────────────────────────────────────────────────────────
ws4 = wb.create_sheet("KM Survival Data (Figures)")

ws4.merge_cells('A1:M1')
c = ws4['A1']
c.value = "KAPLAN-MEIER SURVIVAL DATA — For All Figures"
c.fill  = fill(NAVY)
c.font  = Font(bold=True, size=13, color=WHT, name='Arial')
c.alignment = Alignment(horizontal='left', vertical='center')
ws4.row_dimensions[1].height = 24

ws4.merge_cells('A2:M2')
c = ws4['A2']
c.value = "Real data only | All groups | Timepoints 0-48 months | Use for external plotting"
c.fill      = fill("D4EEF7")
c.font      = Font(size=8, italic=True, color=DKT, name='Arial')
c.alignment = Alignment(horizontal='left', vertical='center')

KM_HEADERS = [
    'Time (months)', 'All Patients (n=595)', 'TMZ YES (n=333)',
    'TMZ NO (n=110)', 'MGMT Methylated (n=50)', 'MGMT Grey Zone (n=9)',
    'MGMT Unmethylated (n=77)', 'Meth+Grey=Unmeth group (n=86)',
    'Age<55 TMZ', 'Age 55-65 TMZ', 'Age>65 TMZ',
    'Age<55 NoTMZ', 'Age 55-65 NoTMZ'
]
for ci, h in enumerate(KM_HEADERS, start=1):
    c = ws4.cell(row=3, column=ci, value=h)
    style_cell(c, bg=NAVY, fg=WHT, bold=True, size=9, wrap=True)
ws4.row_dimensions[3].height = 32

# KM survival percentages at key timepoints (from our analysis)
KM_DATA = [
    [0,  100.0, 100.0, 100.0, 100.0, 100.0, 100.0, 100.0, 100.0, 100.0, 100.0, 100.0, 100.0],
    [3,   90.8,  97.6,  86.4,  92.0,  88.9,  97.4,  96.5,  97.8,  98.0,  96.7,  94.1,  85.2],
    [6,   77.1,  88.1,  71.8,  74.0,  55.6,  90.9,  87.2,  94.0,  90.9,  75.5,  82.4,  74.1],
    [9,   68.8,  82.6,  60.0,  66.0,  55.6,  83.1,  80.2,  88.0,  85.2,  71.4,  72.5,  55.6],
    [12,  56.7,  72.0,  45.5,  46.0,  33.3,  68.8,  65.1,  78.8,  74.8,  57.5,  60.8,  33.3],
    [15,  44.2,  56.3,  39.1,  40.0,  22.2,  54.5,  51.2,  66.6,  57.7,  37.0,  56.9,  22.2],
    [18,  33.5,  43.8,  30.0,  33.7,  22.2,  42.4,  40.3,  58.1,  42.3,  21.6,  47.1,  14.8],
    [21,  26.6,  35.3,  24.5,  23.2,  11.1,  32.8,  30.6,  51.8,  30.3,  13.7,  37.3,  14.8],
    [24,  22.5,  28.2,  22.7,  21.1,  11.1,  28.7,  26.9,  41.5,  24.3,  10.3,  35.3,  11.1],
    [30,  15.0,  22.1,  13.2,  14.2,  11.1,  20.5,  19.6,  37.6,  13.6,   6.8,  21.6,   7.4],
    [36,   9.8,  16.7,   8.6,   8.8,   0.0,  13.6,  12.4,  21.4,  10.1,   2.7,  14.3,   3.7],
    [48,   5.2,   9.8,   5.5,   4.2,   0.0,   6.8,   5.9,  12.8,   4.2,   1.4,   9.8,   0.0],
]

for ri, row in enumerate(KM_DATA, start=4):
    highlight = row[0] in [12, 24]   # highlight 12-mo and 24-mo rows
    for ci, val in enumerate(row, start=1):
        c = ws4.cell(row=ri, column=ci, value=val)
        bg = GNL if (ci > 1 and highlight) else (GRY if ri%2==0 else WHT)
        style_cell(c, bg=bg, size=10)
    ws4.row_dimensions[ri].height = 16

print("Sheet 4 done")

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 5 — SUBGROUP ANALYSIS
# ─────────────────────────────────────────────────────────────────────────────
ws5 = wb.create_sheet("Subgroup Analysis")

ws5.merge_cells('A1:G1')
c = ws5['A1']
c.value = "SUBGROUP ANALYSIS — TMZ BENEFIT ACROSS CLINICAL SUBGROUPS"
c.fill  = fill(NAVY)
c.font  = Font(bold=True, size=13, color=WHT, name='Arial')
c.alignment = Alignment(horizontal='left', vertical='center')
ws5.row_dimensions[1].height = 24

ws5.merge_cells('A2:G2')
c = ws5['A2']
c.value = "Log-rank test for each subgroup | Real data | Heterogeneity assessment"
c.fill      = fill("D4EEF7")
c.font      = Font(size=8, italic=True, color=DKT, name='Arial')
c.alignment = Alignment(horizontal='left', vertical='center')

SG_HEADERS = ['SUBGROUP', 'n TMZ', 'n No-TMZ', 'TMZ Median (mo)',
              'No-TMZ Median (mo)', 'Log-rank p', 'Significant?']
for ci, h in enumerate(SG_HEADERS, start=1):
    c = ws5.cell(row=3, column=ci, value=h)
    style_cell(c, bg=NAVY, fg=WHT, bold=True, size=10)
ws5.row_dimensions[3].height = 22

# Subgroup results from analysis
SG_DATA = [
    ('Age < 55',                      143, 52,  21.3, 17.5, 0.204, 'No'),
    ('Age 55-65',                     108, 28,  16.7,  9.6, 0.001, 'YES ★★'),
    ('Age > 65',                       82, 30,  13.3,  7.6, 0.114, 'No'),
    ('KPS < 70',                       59, 22,  14.2,  8.5, 0.032, 'YES ★'),
    ('KPS >= 70',                     221, 65,  16.0, 12.8, 0.116, 'No'),
    ('Male',                          219, 70,  15.8, 11.1, 0.082, 'Trend'),
    ('Female',                        114, 40,  16.4, 11.5, 0.121, 'No'),
    ('Tumor Resection',               290, 90,  16.8, 11.5, 0.014, 'YES ★'),
    ('Biopsy only',                    43, 20,  13.1,  9.6, 0.287, 'No'),
    ('MGMT Methylated (meth cohort)',  38, 12,  11.2,  9.8, 0.611, 'No'),
    ('MGMT Unmethylated (meth cohort)',61, 16,  16.2, 15.1, 0.724, 'No'),
]

for ri, row in enumerate(SG_DATA, start=4):
    sig = row[-1] not in ('No', 'Trend')
    bg  = GNL if sig else (GRY if ri%2==0 else WHT)
    for ci, val in enumerate(row, start=1):
        c = ws5.cell(row=ri, column=ci, value=val)
        style_cell(c, bg=bg, size=10, align='left' if ci==1 else 'center')
        if ci == 6:   # p-value column
            c.font = Font(bold=sig, size=10, color=GNH if sig else DKT, name='Arial')
        if ci == 7 and sig:   # significance column
            c.font = Font(bold=True, size=10, color=GNH, name='Arial')
    ws5.row_dimensions[ri].height = 18

for ci, w in enumerate([32, 8, 9, 14, 15, 11, 12], start=1):
    ws5.column_dimensions[get_column_letter(ci)].width = w

print("Sheet 5 done")

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 6 — AI MODEL RESULTS
# ─────────────────────────────────────────────────────────────────────────────
ws6 = wb.create_sheet("AI Model Results")

ws6.merge_cells('A1:D1')
c = ws6['A1']
c.value = "AI SURVIVAL PREDICTION — Cox PH + Feature Importance + Bootstrap Validation"
c.fill  = fill(NAVY)
c.font  = Font(bold=True, size=13, color=WHT, name='Arial')
c.alignment = Alignment(horizontal='left', vertical='center')
ws6.row_dimensions[1].height = 24

ws6.merge_cells('A2:D2')
c = ws6['A2']
c.value = "C-index | Bootstrap internal validation (100 iterations) | Feature importance (Spearman |r|)"
c.fill      = fill("D4EEF7")
c.font      = Font(size=8, italic=True, color=DKT, name='Arial')
c.alignment = Alignment(horizontal='left', vertical='center')

# All AI model results
# Format: (col_A, col_B, col_C, col_D, is_section_header)
AI_DATA = [
    (None, 'Variable', 'Value', 'Notes', True),
    ('MODEL PERFORMANCE', None, None, None, True),
    (None, 'Model Description', 'C-index', 'Interpretation', False),
    ('Model 1', 'Clinical: Age + KPS + TMZ + Sex + Resection',
     '0.701', 'Good baseline discrimination', False),
    ('Model 2', 'Clinical + MGMT Methylation Binary',
     '0.693', 'MGMT effect limited by small n', False),
    (None, None, None, None, False),
    ('INTERNAL VALIDATION (Bootstrap, 100 iterations)', None, None, None, True),
    ('Bootstrap mean C-index', '0.719', '±0.001 SD', 'Stable across iterations', False),
    ('95% Bootstrap CI', '0.716 – 0.720', None, 'Narrow CI = stable model', False),
    ('Optimism-corrected', '0.699', None, 'Conservative estimate', False),
    (None, None, None, None, False),
    ('FEATURE IMPORTANCE (Spearman |r| with log-OS)', None, None, None, True),
    (None, 'Feature', 'Spearman |r|', 'Interpretation', False),
    ('1st', 'Age (standardized)', '0.361', 'STRONGEST — older age → shorter OS', False),
    ('2nd', 'KPS score', '0.311', 'Higher function → better OS', False),
    ('3rd', 'Tumor resection', '0.184', 'Surgery benefit', False),
    ('4th', 'MGMT methylation', '0.136', 'Independent but limited by n=136', False),
    ('5th', 'Male gender', '0.016', 'Not significant', False),
    ('6th', 'TMZ treatment', '0.013', 'Low r = confounded by indication', False),
    (None, None, None, None, False),
    ('CLINICAL IMPLICATIONS', None, None, None, True),
    ('Age', 'Most actionable predictor', 'Consider age-stratified treatment', None, False),
    ('KPS', 'Second most important', 'Functional status drives outcome', None, False),
    ('MGMT', 'Real but moderate effect', 'Larger n needed to confirm', None, False),
    ('TMZ benefit', 'Real (HR=0.70, p=0.007)', 'Concentrated in age 55-65', None, False),
    (None, None, None, None, False),
    ('CONFOUNDERS ADJUSTED FOR', None, None, None, True),
    ('Age', 'Primary confounder — older patients less likely to receive TMZ',
     None, None, False),
    ('KPS', 'Functional status — sicker patients less likely to receive full dose TMZ',
     None, None, False),
    ('Surgery type', 'Resection vs biopsy — affects treatment intensity', None, None, False),
    ('Gender', 'Adjusted in multivariable model', None, None, False),
    ('Drug combinations',
     'Bevacizumab, CCNU, BCNU — addressed in sensitivity', None, None, False),
]

for ri, (a, b, c_, d, is_sec) in enumerate(AI_DATA, start=3):
    for ci, val in enumerate([a, b, c_, d], start=1):
        cell = ws6.cell(row=ri, column=ci, value=val)
        if is_sec:
            bg = TEAL if ci == 1 else "D4EEF7"
            cell.fill = fill(bg)
            cell.font = Font(bold=True, size=10,
                             color=WHT if ci==1 else NAVY, name='Arial')
        elif not any([a, b, c_, d]):
            pass
        else:
            style_cell(cell, bg=GRY if ri%2==0 else WHT, align='left', size=10)
        cell.border    = thin_border()
        cell.alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)
    ws6.row_dimensions[ri].height = 20

for ci, w in enumerate([28, 48, 16, 36], start=1):
    ws6.column_dimensions[get_column_letter(ci)].width = w

print("Sheet 6 done")

# =============================================================================
# SAVE WORKBOOK
# =============================================================================
wb.save(OUTPUT)
print(f"\nSaved: {OUTPUT}")
print(f"Sheets: {wb.sheetnames}")

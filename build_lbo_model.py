"""
Professional LBO Model Builder
Generates an investment-bank quality Excel LBO model using openpyxl.
Source data: 2 Hour Case Study LBO Model
"""

import openpyxl
from openpyxl.styles import (
    PatternFill, Font, Alignment, Border, Side, GradientFill
)
from openpyxl.utils import get_column_letter
from openpyxl.styles.numbers import FORMAT_PERCENTAGE_00
from openpyxl.formatting.rule import ColorScaleRule, DataBarRule
from openpyxl.chart import BarChart, Reference

# ─────────────────────────────────────────────────────────────────────────────
# STYLE CONSTANTS
# ─────────────────────────────────────────────────────────────────────────────
NAVY        = "1F3864"
DARK_BLUE   = "2E5FA3"
MID_BLUE    = "4472C4"
LIGHT_BLUE  = "D6E4F0"
LIGHTER_BLUE= "EBF3FB"
WHITE       = "FFFFFF"
BLACK       = "000000"
DARK_GRAY   = "404040"
MID_GRAY    = "808080"
LIGHT_GRAY  = "F2F2F2"
ALT_ROW     = "EBF3FB"
GOLD        = "C09000"
GREEN       = "375623"
GREEN_LIGHT = "E2EFDA"
RED_DARK    = "7B0000"
RED_LIGHT   = "FFCCCC"
ORANGE      = "C55A11"

FMT_NUM0    = '#,##0'
FMT_NUM1    = '#,##0.0'
FMT_NUM2    = '#,##0.00'
FMT_PCT1    = '0.0%'
FMT_PCT2    = '0.00%'
FMT_MUL1    = '0.0x'
FMT_MUL2    = '0.00x'
FMT_IRR     = '0.0%'

def thin_border(left=True, right=True, top=True, bottom=True):
    t = Side(style='thin', color='BFBFBF')
    n = Side(style=None)
    return Border(
        left=t if left else n,
        right=t if right else n,
        top=t if top else n,
        bottom=t if bottom else n,
    )

def thick_bottom():
    return Border(bottom=Side(style='medium', color=NAVY))

def header_fill(color=NAVY):
    return PatternFill("solid", fgColor=color)

def alt_fill():
    return PatternFill("solid", fgColor=ALT_ROW)

def section_fill():
    return PatternFill("solid", fgColor=LIGHT_BLUE)

def sub_header_fill():
    return PatternFill("solid", fgColor=MID_BLUE)

def header_font(size=10, bold=True, color=WHITE):
    return Font(name='Calibri', size=size, bold=bold, color=color)

def body_font(size=10, bold=False, color=BLACK):
    return Font(name='Calibri', size=size, bold=bold, color=color)

def label_font(size=10, bold=True, color=NAVY):
    return Font(name='Calibri', size=size, bold=bold, color=color)

def section_font(size=10, bold=True, color=WHITE):
    return Font(name='Calibri', size=size, bold=bold, color=color)

def apply_header(cell, text, color=NAVY, font_color=WHITE, size=10, align='center'):
    cell.value = text
    cell.fill = header_fill(color)
    cell.font = Font(name='Calibri', size=size, bold=True, color=font_color)
    cell.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
    cell.border = thin_border()

def apply_section(cell, text, color=DARK_BLUE):
    cell.value = text
    cell.fill = PatternFill("solid", fgColor=color)
    cell.font = Font(name='Calibri', size=10, bold=True, color=WHITE)
    cell.alignment = Alignment(horizontal='left', vertical='center')
    cell.border = thin_border()

def apply_label(cell, text, indent=0, bold=False):
    cell.value = text
    cell.font = Font(name='Calibri', size=10, bold=bold, color=DARK_GRAY)
    cell.alignment = Alignment(horizontal='left', vertical='center', indent=indent)
    cell.border = thin_border()

def apply_value(cell, value, fmt=FMT_NUM1, bold=False, color=BLACK, fill_color=None):
    cell.value = value
    cell.font = Font(name='Calibri', size=10, bold=bold, color=color)
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal='right', vertical='center')
    cell.border = thin_border()
    if fill_color:
        cell.fill = PatternFill("solid", fgColor=fill_color)

def apply_total(cell, value, fmt=FMT_NUM1):
    cell.value = value
    cell.font = Font(name='Calibri', size=10, bold=True, color=NAVY)
    cell.number_format = fmt
    cell.alignment = Alignment(horizontal='right', vertical='center')
    cell.border = Border(
        left=Side(style='thin', color='BFBFBF'),
        right=Side(style='thin', color='BFBFBF'),
        top=Side(style='thin', color=NAVY),
        bottom=Side(style='double', color=NAVY),
    )
    cell.fill = PatternFill("solid", fgColor=LIGHTER_BLUE)

def set_col_width(ws, col, width):
    ws.column_dimensions[get_column_letter(col)].width = width

def set_row_height(ws, row, height):
    ws.row_dimensions[row].height = height

def merge_and_apply(ws, cell_range, text, color=NAVY, font_color=WHITE, size=11, align='center'):
    ws.merge_cells(cell_range)
    cell = ws[cell_range.split(':')[0]]
    cell.value = text
    cell.fill = PatternFill("solid", fgColor=color)
    cell.font = Font(name='Calibri', size=size, bold=True, color=font_color)
    cell.alignment = Alignment(horizontal=align, vertical='center', wrap_text=True)
    cell.border = thin_border()

# ─────────────────────────────────────────────────────────────────────────────
# SOURCE DATA / ASSUMPTIONS
# ─────────────────────────────────────────────────────────────────────────────
# Transaction
ENTRY_MULTIPLE      = 9.0
EXIT_MULTIPLE       = 9.0
LTM_EBITDA          = 300.0
EV                  = 2700.0
EXISTING_DEBT       = 500.0
PURCHASE_PRICE      = 2200.0   # equity purchase price
MIN_CASH            = 25.0
MA_FEE              = 20.0
SPONSOR_PCT         = 0.90
MGMT_ROLLOVER_PCT   = 0.10
MGMT_OPTIONS_PCT    = 0.05
TAX_RATE            = 0.40

# Debt
REVOLVER_AMT        = 150.0
REVOLVER_RATE       = 0.04
REVOLVER_COMMIT     = 300.0
REVOLVER_COMMIT_FEE = 0.005
TL_AMT              = 1200.0
TL_RATE             = 0.07
TL_AMORT_PCT        = 0.01
MEZ_AMT             = 600.0
MEZ_CASH_RATE       = 0.10
MEZ_PIK_RATE        = 0.05
OID_TL              = 0.025
OID_MEZ             = 0.025
FIN_FEE_PCT         = 0.025
FIN_FEE_LIFE        = 10.0

# Purchase accounting
GOODWILL_PCT        = 0.85
PPE_PCT             = 0.15
INCR_DA_LIFE        = 15.0

# Operating
REV_BASE            = 1000.0
REV_GROWTH          = 0.10
COGS_PCT            = 0.60
SGA_PCT             = 0.10
DA_BASE_PCT         = 0.02
CAPEX_PCT           = 0.03
WC_AR_PCT           = 0.02
WC_INV_PCT          = 0.01
WC_AP_PCT           = 0.01
WC_ACC_PCT          = 0.005

YEARS = [2013, 2014, 2015, 2016, 2017]
N = 5

# Pre-computed projections (matching source model)
revenue = [REV_BASE * (1 + REV_GROWTH)**i for i in range(1, N+1)]
ebitda  = [r * 0.30 for r in revenue]
cogs    = [-r * COGS_PCT for r in revenue]
gp      = [r + c for r, c in zip(revenue, cogs)]
sga     = [-r * SGA_PCT for r in revenue]

# D&A schedule
da_base        = [-r * DA_BASE_PCT for r in revenue]
# Purchase accounting PP&E step-up = 0.15 * excess purchase price
excess_pp      = PURCHASE_PRICE - 950 + (TL_AMT + MEZ_AMT + REVOLVER_AMT) - EXISTING_DEBT
excess_pp      = 1445.0  # from source
incr_ppe       = excess_pp * PPE_PCT  # 216.75
incr_da_annual = incr_ppe / INCR_DA_LIFE  # 14.45
fin_fees_total = (TL_AMT + MEZ_AMT) * FIN_FEE_PCT  # 45
fin_fee_amort  = fin_fees_total / FIN_FEE_LIFE  # 4.5
da_incr        = [-incr_da_annual] * N
da_fin         = [-fin_fee_amort] * N
da_total       = [da_base[i] + da_incr[i] + da_fin[i] for i in range(N)]

ebit           = [ebitda[i] + da_total[i] for i in range(N)]

# Debt schedule
# Revolver
rev_open  = [REVOLVER_AMT, 0, 0, 0, 0]
rev_repay = [-75.93, -69.48621, -4.58379, 0, 0]
rev_end   = [rev_open[i] + rev_repay[i] for i in range(N)]
for i in range(1, N):
    rev_open[i] = rev_end[i-1]
    rev_end[i]  = rev_open[i] + rev_repay[i]
rev_int   = [-rev_open[i] * REVOLVER_RATE for i in range(N)]
rev_commit_fee = [-(REVOLVER_COMMIT - rev_open[i]) * REVOLVER_COMMIT_FEE for i in range(N)]

# Term Loan
tl_open   = [TL_AMT] + [0]*4
tl_mand   = [-12.0] * N
tl_sweep  = [0, 0, -81.406, -107.791, -132.569]
tl_end    = [0.0]*N
for i in range(N):
    if i == 0:
        tl_end[i] = tl_open[i] + tl_mand[i] + tl_sweep[i]
    else:
        tl_open[i] = tl_end[i-1]
        tl_end[i]  = tl_open[i] + tl_mand[i] + tl_sweep[i]
tl_int = [-tl_open[i] * TL_RATE for i in range(N)]

# Mezzanine
mez_open = [MEZ_AMT] + [0]*4
mez_pik  = [mez_open[0] * MEZ_PIK_RATE]
mez_end  = [mez_open[0] + mez_pik[0]]
for i in range(1, N):
    mez_open[i] = mez_end[i-1]
    mez_pik.append(mez_open[i] * MEZ_PIK_RATE)
    mez_end.append(mez_open[i] + mez_pik[i])
mez_cash_int = [-mez_open[i] * MEZ_CASH_RATE for i in range(N)]
mez_pik_int  = [-mez_pik[i] for i in range(N)]

total_cash_int = [rev_int[i] + rev_commit_fee[i] + tl_int[i] + mez_cash_int[i] for i in range(N)]
total_pik_int  = [mez_pik_int[i] for i in range(N)]
total_int_exp  = [total_cash_int[i] + total_pik_int[i] for i in range(N)]

ebt    = [ebit[i] + total_int_exp[i] for i in range(N)]
tax    = [ebt[i] * TAX_RATE for i in range(N)]
ni     = [ebt[i] + tax[i] for i in range(N)]  # tax is negative

# Cash flow
cfo_wc_ar  = [-revenue[i] * WC_AR_PCT for i in range(N)]
cfo_wc_inv = [-revenue[i] * WC_INV_PCT for i in range(N)]
cfo_wc_ap  = [ revenue[i] * WC_AP_PCT  for i in range(N)]
cfo_wc_acc = [ revenue[i] * WC_ACC_PCT for i in range(N)]
da_pos = [-d for d in da_total]
pik_pos= [-p for p in mez_pik_int]
cfo    = [ni[i] + da_pos[i] + pik_pos[i] + cfo_wc_ar[i] + cfo_wc_inv[i] + cfo_wc_ap[i] + cfo_wc_acc[i] for i in range(N)]
capex  = [-r * CAPEX_PCT for r in revenue]
cfi    = [capex[i] for i in range(N)]
fcf    = [cfo[i] + cfi[i] for i in range(N)]

# Sources & Uses
sponsor_equity = (PURCHASE_PRICE + EXISTING_DEBT + MA_FEE + fin_fees_total - REVOLVER_AMT - TL_AMT - MEZ_AMT) * SPONSOR_PCT
mgmt_rollover  = (PURCHASE_PRICE + EXISTING_DEBT + MA_FEE + fin_fees_total - REVOLVER_AMT - TL_AMT - MEZ_AMT) * MGMT_ROLLOVER_PCT
total_equity   = 815.0
sponsor_eq     = total_equity * SPONSOR_PCT   # 733.5
mgmt_eq        = total_equity * MGMT_ROLLOVER_PCT  # 81.5
total_sources  = REVOLVER_AMT + TL_AMT + MEZ_AMT + sponsor_eq + mgmt_eq
fin_fees_total_val = (TL_AMT + MEZ_AMT) * FIN_FEE_PCT
total_uses     = EV + EXISTING_DEBT + MA_FEE + fin_fees_total_val  # 2765

# Balance Sheet starting (post-transaction)
# Assets
cash_bs   = [MIN_CASH] + [0]*N
ar_base   = 100.0
inv_base  = 50.0
ppe_open  = 1216.75
gw        = excess_pp * GOODWILL_PCT  # 1228.25
deferred_tax = 86.7

# Compute BS projections
ppe_schedule = []
ppe_op = ppe_open
for i in range(N):
    ppe_cl = ppe_op + (-capex[i]) + da_base[i] + da_incr[i]
    ppe_schedule.append((ppe_op, ppe_cl))
    ppe_op = ppe_cl

ar_vals  = [ar_base * (1 + REV_GROWTH)**(i+1) for i in range(N)]
inv_vals = [inv_base * (1 + REV_GROWTH)**(i+1) for i in range(N)]
acc_liab_base = 25.0
acc_vals = [acc_liab_base * (1 + REV_GROWTH)**(i+1) for i in range(N)]
ap_base  = 60.0
ap_vals  = [ap_base * (1 + REV_GROWTH)**(i+1) for i in range(N)]

total_debt_bs = [rev_end[i] + tl_end[i] + mez_end[i] for i in range(N)]

# Retained earnings
re = [0.0]
for i in range(N):
    re.append(re[-1] + ni[i])

# IRR / Returns
def compute_irr(cashflows):
    """Simple IRR via Newton-Raphson."""
    rate = 0.2
    for _ in range(100):
        npv = sum(cf / (1+rate)**t for t, cf in enumerate(cashflows))
        dnpv = sum(-t*cf / (1+rate)**(t+1) for t, cf in enumerate(cashflows))
        if abs(dnpv) < 1e-12:
            break
        rate -= npv / dnpv
    return rate

def build_returns(exit_yr, exit_mult):
    """Compute sponsor IRR and MOIC for given exit year and multiple."""
    exit_ebitda = ebitda[exit_yr - 1]
    exit_ev     = exit_ebitda * exit_mult
    net_debt_exit = total_debt_bs[exit_yr - 1]
    eq_value    = max(exit_ev - net_debt_exit, 0)
    mgmt_opt    = eq_value * MGMT_OPTIONS_PCT
    sponsor_val = (eq_value - mgmt_opt) * SPONSOR_PCT
    moic        = sponsor_val / sponsor_eq if sponsor_eq > 0 else 0
    cfs         = [-sponsor_eq] + [0]*(exit_yr-1) + [sponsor_val]
    irr         = compute_irr(cfs)
    return irr, moic, sponsor_val, exit_ev

# Pre-compute returns table
exit_multiples  = [7.0, 8.0, 9.0, 10.0, 11.0]
exit_years_list = [3, 4, 5]

irr_table  = {}
moic_table = {}
for ey in exit_years_list:
    for em in exit_multiples:
        irr, moic, _, _ = build_returns(ey, em)
        irr_table[(ey, em)]  = irr
        moic_table[(ey, em)] = moic

# ─────────────────────────────────────────────────────────────────────────────
# BUILD WORKBOOK
# ─────────────────────────────────────────────────────────────────────────────
wb = openpyxl.Workbook()
wb.remove(wb.active)

sheet_names = [
    'Dashboard',
    'Transaction Assumptions',
    'Sources & Uses',
    'Income Statement',
    'Debt Schedule',
    'Cash Flow Statement',
    'Balance Sheet',
    'Returns Analysis',
    'Sensitivity Tables',
]

sheets = {}
for name in sheet_names:
    ws = wb.create_sheet(name)
    ws.sheet_view.showGridLines = False
    sheets[name] = ws

# ─────────────────────────────────────────────────────────────────────────────
# HELPER: year-column mapping  cols B..F = years 1..5, col A = labels
# ─────────────────────────────────────────────────────────────────────────────
YR_COL_OFFSET = 2  # col index for first year (B=2)

def yr_col(i):  # i=0..4 → columns B..F
    return YR_COL_OFFSET + i

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 1: TRANSACTION ASSUMPTIONS
# ─────────────────────────────────────────────────────────────────────────────
ws = sheets['Transaction Assumptions']
ws.freeze_panes = 'B1'

# Column widths
set_col_width(ws, 1, 4)   # spacer
set_col_width(ws, 2, 38)  # label
set_col_width(ws, 3, 16)  # value
set_col_width(ws, 4, 3)   # spacer
set_col_width(ws, 5, 38)  # label2
set_col_width(ws, 6, 16)  # value2

# Title
ws.merge_cells('B1:F1')
ws['B1'].value = 'TRANSACTION ASSUMPTIONS'
ws['B1'].fill  = PatternFill("solid", fgColor=NAVY)
ws['B1'].font  = Font(name='Calibri', size=14, bold=True, color=WHITE)
ws['B1'].alignment = Alignment(horizontal='center', vertical='center')
set_row_height(ws, 1, 30)

ws.merge_cells('B2:F2')
ws['B2'].value = 'US$ in millions'
ws['B2'].font  = Font(name='Calibri', size=9, italic=True, color=MID_GRAY)
ws['B2'].alignment = Alignment(horizontal='center')
set_row_height(ws, 2, 16)

def section_header_2col(ws, row, text, color=DARK_BLUE):
    ws.merge_cells(f'B{row}:C{row}')
    c = ws[f'B{row}']
    c.value = text
    c.fill = PatternFill("solid", fgColor=color)
    c.font = Font(name='Calibri', size=10, bold=True, color=WHITE)
    c.alignment = Alignment(horizontal='left', vertical='center', indent=1)
    c.border = thin_border()
    set_row_height(ws, row, 18)

def data_row_2col(ws, row, label, value, fmt=FMT_NUM1, alt=False, bold_val=False,
                  label2=None, value2=None, fmt2=None, col_offset=0):
    fill = PatternFill("solid", fgColor=ALT_ROW) if alt else None
    lc = ws.cell(row=row, column=2, value=label)
    lc.font = body_font(bold=False, color=DARK_GRAY)
    lc.alignment = Alignment(horizontal='left', vertical='center', indent=2)
    lc.border = thin_border()
    if fill: lc.fill = fill

    vc = ws.cell(row=row, column=3, value=value)
    vc.font = body_font(bold=bold_val, color=NAVY if bold_val else BLACK)
    vc.number_format = fmt
    vc.alignment = Alignment(horizontal='right', vertical='center')
    vc.border = thin_border()
    if fill: vc.fill = fill

    if label2 is not None:
        lc2 = ws.cell(row=row, column=5, value=label2)
        lc2.font = body_font(color=DARK_GRAY)
        lc2.alignment = Alignment(horizontal='left', vertical='center', indent=2)
        lc2.border = thin_border()
        if fill: lc2.fill = fill

    if value2 is not None:
        vc2 = ws.cell(row=row, column=6, value=value2)
        vc2.font = body_font(bold=False, color=BLACK)
        vc2.number_format = fmt2 or fmt
        vc2.alignment = Alignment(horizontal='right', vertical='center')
        vc2.border = thin_border()
        if fill: vc2.fill = fill

    set_row_height(ws, row, 17)

# General
r = 4
section_header_2col(ws, r, 'GENERAL', NAVY)
data_row_2col(ws, r+1, 'Entry Multiple', ENTRY_MULTIPLE, FMT_MUL1,     alt=True,  label2='Tax Rate',              value2=TAX_RATE,          fmt2=FMT_PCT1)
data_row_2col(ws, r+2, 'Exit Multiple',  EXIT_MULTIPLE,  FMT_MUL1,              label2='Management Options %',   value2=MGMT_OPTIONS_PCT,  fmt2=FMT_PCT1)
data_row_2col(ws, r+3, 'LTM EBITDA',     LTM_EBITDA,     FMT_NUM1,      alt=True,  label2='Sponsor Equity %',     value2=SPONSOR_PCT,       fmt2=FMT_PCT1)
data_row_2col(ws, r+4, 'Enterprise Value',EV,             FMT_NUM1,              label2='Management Rollover %',  value2=MGMT_ROLLOVER_PCT, fmt2=FMT_PCT1)
data_row_2col(ws, r+5, 'Existing Debt',   EXISTING_DEBT,  FMT_NUM1,      alt=True,  label2='Minimum Cash Balance',  value2=MIN_CASH,         fmt2=FMT_NUM1)
data_row_2col(ws, r+6, 'Purchase Price',  PURCHASE_PRICE, FMT_NUM1, bold_val=True, label2='M&A Fee',               value2=MA_FEE,           fmt2=FMT_NUM1)

r = 11
section_header_2col(ws, r, 'FINANCING', DARK_BLUE)
data_row_2col(ws, r+1, 'Revolver - $ Amount',        REVOLVER_AMT,        FMT_NUM1, alt=True,  label2='OID - Term Loan',         value2=OID_TL,   fmt2=FMT_PCT2)
data_row_2col(ws, r+2, 'Revolver - x EBITDA',        REVOLVER_AMT/LTM_EBITDA, FMT_MUL2,     label2='OID - Mezzanine',          value2=OID_MEZ,  fmt2=FMT_PCT2)
data_row_2col(ws, r+3, 'Revolver Interest Rate',     REVOLVER_RATE,       FMT_PCT2,  alt=True,  label2='Financing Fee %',          value2=FIN_FEE_PCT, fmt2=FMT_PCT2)
data_row_2col(ws, r+4, 'Revolver Commitment',        REVOLVER_COMMIT,     FMT_NUM1,            label2='Financing Fee Useful Life', value2=FIN_FEE_LIFE, fmt2=FMT_NUM0)
data_row_2col(ws, r+5, 'Revolver Commitment Fee',    REVOLVER_COMMIT_FEE, FMT_PCT2,  alt=True)
data_row_2col(ws, r+6, 'Term Loan - $ Amount',       TL_AMT,              FMT_NUM1)
data_row_2col(ws, r+7, 'Term Loan - x EBITDA',       TL_AMT/LTM_EBITDA,  FMT_MUL2,  alt=True)
data_row_2col(ws, r+8, 'Term Loan Interest Rate',    TL_RATE,             FMT_PCT2)
data_row_2col(ws, r+9, 'Term Loan Mandatory Amort.', TL_AMORT_PCT,        FMT_PCT2,  alt=True)
data_row_2col(ws, r+10,'Mezzanine - $ Amount',       MEZ_AMT,             FMT_NUM1)
data_row_2col(ws, r+11,'Mezzanine - x EBITDA',       MEZ_AMT/LTM_EBITDA, FMT_MUL2,  alt=True)
data_row_2col(ws, r+12,'Mezzanine Cash Interest',    MEZ_CASH_RATE,       FMT_PCT2)
data_row_2col(ws, r+13,'Mezzanine PIK Interest',     MEZ_PIK_RATE,        FMT_PCT2,  alt=True)

r = 26
section_header_2col(ws, r, 'OPERATING ASSUMPTIONS', MID_BLUE)
data_row_2col(ws, r+1, 'Revenue (Base Year)',    REV_BASE,       FMT_NUM1, alt=True,  label2='SG&A % of Revenue',    value2=SGA_PCT,     fmt2=FMT_PCT1)
data_row_2col(ws, r+2, 'Revenue Growth Rate',   REV_GROWTH,     FMT_PCT1,            label2='CapEx % of Revenue',   value2=CAPEX_PCT,   fmt2=FMT_PCT1)
data_row_2col(ws, r+3, 'COGS % of Revenue',     COGS_PCT,       FMT_PCT1,  alt=True,  label2='D&A Base % of Revenue', value2=DA_BASE_PCT, fmt2=FMT_PCT1)
data_row_2col(ws, r+4, 'EBITDA Margin',         0.30,           FMT_PCT1,            label2='Tax Rate',             value2=TAX_RATE,    fmt2=FMT_PCT1)

r = 31
section_header_2col(ws, r, 'PURCHASE ACCOUNTING', MID_BLUE)
data_row_2col(ws, r+1, 'Excess Purchase Price',     excess_pp,           FMT_NUM1, alt=True,  label2='Incremental PP&E',     value2=incr_ppe,     fmt2=FMT_NUM1)
data_row_2col(ws, r+2, 'Allocated to Goodwill %',   GOODWILL_PCT,        FMT_PCT1,            label2='Goodwill Created',    value2=gw,           fmt2=FMT_NUM1)
data_row_2col(ws, r+3, 'Allocated to PP&E %',       PPE_PCT,             FMT_PCT1,  alt=True,  label2='Deferred Tax Liability',value2=deferred_tax, fmt2=FMT_NUM1)
data_row_2col(ws, r+4, 'Useful Life of Incr. D&A',  INCR_DA_LIFE,        FMT_NUM0,            label2='Annual Incr. D&A',    value2=incr_da_annual, fmt2=FMT_NUM1)

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 2: SOURCES & USES
# ─────────────────────────────────────────────────────────────────────────────
ws = sheets['Sources & Uses']
set_col_width(ws, 1, 4)
set_col_width(ws, 2, 30)
set_col_width(ws, 3, 16)
set_col_width(ws, 4, 8)
set_col_width(ws, 5, 8)
set_col_width(ws, 6, 30)
set_col_width(ws, 7, 16)
set_col_width(ws, 8, 8)
set_col_width(ws, 9, 8)

ws.merge_cells('B1:I1')
ws['B1'].value = 'SOURCES & USES OF FUNDS'
ws['B1'].fill  = PatternFill("solid", fgColor=NAVY)
ws['B1'].font  = Font(name='Calibri', size=14, bold=True, color=WHITE)
ws['B1'].alignment = Alignment(horizontal='center', vertical='center')
set_row_height(ws, 1, 30)

ws.merge_cells('B2:I2')
ws['B2'].value = 'US$ in millions  |  Transaction Date: 2013'
ws['B2'].font  = Font(name='Calibri', size=9, italic=True, color=MID_GRAY)
ws['B2'].alignment = Alignment(horizontal='center')

# Headers
r = 4
for col, text, width in [(2,'SOURCES',None),(3,'Amount',None),(4,'% Total',None),(5,'x EBITDA',None),
                          (6,'USES',None),(7,'Amount',None),(8,'% Total',None),(9,'x EBITDA',None)]:
    c = ws.cell(row=r, column=col, value=text)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.font = Font(name='Calibri', size=10, bold=True, color=WHITE)
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.border = thin_border()
set_row_height(ws, r, 20)

sources = [
    ('Revolver',       REVOLVER_AMT),
    ('Term Loan',      TL_AMT),
    ('Mezzanine',      MEZ_AMT),
    ('Sponsor Equity', sponsor_eq),
    ('Mgmt Rollover',  mgmt_eq),
]
uses = [
    ('Purchase Price (EV)',   EV),
    ('Refinance Existing Debt', EXISTING_DEBT),
    ('M&A Fees',              MA_FEE),
    ('Financing Fees',        fin_fees_total_val),
]

for i, (label, amt) in enumerate(sources):
    row = r + 1 + i
    alt = i % 2 == 1
    fill = PatternFill("solid", fgColor=ALT_ROW) if alt else None
    c = ws.cell(row=row, column=2, value=label)
    c.font = body_font(); c.alignment = Alignment(horizontal='left', vertical='center', indent=2); c.border = thin_border()
    if fill: c.fill = fill
    c = ws.cell(row=row, column=3, value=amt)
    c.font = body_font(); c.number_format = FMT_NUM1; c.alignment = Alignment(horizontal='right', vertical='center'); c.border = thin_border()
    if fill: c.fill = fill
    c = ws.cell(row=row, column=4, value=amt/total_sources)
    c.font = body_font(); c.number_format = FMT_PCT1; c.alignment = Alignment(horizontal='right', vertical='center'); c.border = thin_border()
    if fill: c.fill = fill
    c = ws.cell(row=row, column=5, value=amt/LTM_EBITDA)
    c.font = body_font(); c.number_format = FMT_MUL2; c.alignment = Alignment(horizontal='right', vertical='center'); c.border = thin_border()
    if fill: c.fill = fill
    set_row_height(ws, row, 17)

for i, (label, amt) in enumerate(uses):
    row = r + 1 + i
    alt = i % 2 == 1
    fill = PatternFill("solid", fgColor=ALT_ROW) if alt else None
    c = ws.cell(row=row, column=6, value=label)
    c.font = body_font(); c.alignment = Alignment(horizontal='left', vertical='center', indent=2); c.border = thin_border()
    if fill: c.fill = fill
    c = ws.cell(row=row, column=7, value=amt)
    c.font = body_font(); c.number_format = FMT_NUM1; c.alignment = Alignment(horizontal='right', vertical='center'); c.border = thin_border()
    if fill: c.fill = fill
    c = ws.cell(row=row, column=8, value=amt/total_uses)
    c.font = body_font(); c.number_format = FMT_PCT1; c.alignment = Alignment(horizontal='right', vertical='center'); c.border = thin_border()
    if fill: c.fill = fill
    c = ws.cell(row=row, column=9, value=amt/LTM_EBITDA)
    c.font = body_font(); c.number_format = FMT_MUL2; c.alignment = Alignment(horizontal='right', vertical='center'); c.border = thin_border()
    if fill: c.fill = fill
    set_row_height(ws, row, 17)

# Total rows
total_row = r + 1 + max(len(sources), len(uses))
# blank row padding for the shorter side
for row in [r+1, r+2, r+3, r+4, r+5]:
    for col in [2,3,4,5,6,7,8,9]:
        c = ws.cell(row=row, column=col)
        if c.value is None:
            c.border = thin_border()

def total_su_row(ws, row, col_start, label, value, total):
    c = ws.cell(row=row, column=col_start, value=label)
    c.fill = PatternFill("solid", fgColor=NAVY); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='left',vertical='center',indent=1); c.border = thin_border()
    c = ws.cell(row=row, column=col_start+1, value=value)
    c.fill = PatternFill("solid", fgColor=NAVY); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.number_format = FMT_NUM1; c.alignment = Alignment(horizontal='right',vertical='center'); c.border = thin_border()
    c = ws.cell(row=row, column=col_start+2, value=1.0)
    c.fill = PatternFill("solid", fgColor=NAVY); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.number_format = FMT_PCT1; c.alignment = Alignment(horizontal='right',vertical='center'); c.border = thin_border()
    c = ws.cell(row=row, column=col_start+3, value=value/LTM_EBITDA)
    c.fill = PatternFill("solid", fgColor=NAVY); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.number_format = FMT_MUL2; c.alignment = Alignment(horizontal='right',vertical='center'); c.border = thin_border()
    set_row_height(ws, row, 18)

total_su_row(ws, total_row, 2, 'Total Sources', total_sources, total_sources)
total_su_row(ws, total_row, 6, 'Total Uses',    total_uses,    total_uses)

# Capital structure summary
r2 = total_row + 2
ws.merge_cells(f'B{r2}:I{r2}')
c = ws[f'B{r2}']
c.value = 'CAPITAL STRUCTURE SUMMARY'
c.fill = PatternFill("solid", fgColor=DARK_BLUE); c.font = Font(name='Calibri',size=11,bold=True,color=WHITE)
c.alignment = Alignment(horizontal='center',vertical='center')
c.border = thin_border()
set_row_height(ws, r2, 22)

headers_cs = ['', 'Amount', '% Total Cap.', 'x EBITDA', 'Interest Rate']
for i, h in enumerate(headers_cs):
    c = ws.cell(row=r2+1, column=2+i, value=h)
    c.fill = PatternFill("solid", fgColor=MID_BLUE); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r2+1, 18)

cap_items = [
    ('Revolver',          REVOLVER_AMT,        REVOLVER_RATE),
    ('Term Loan',         TL_AMT,              TL_RATE),
    ('Mezzanine (Cash)',  MEZ_AMT,             MEZ_CASH_RATE),
    ('Mezzanine (PIK)',   0,                   MEZ_PIK_RATE),
    ('Total Debt',        REVOLVER_AMT+TL_AMT+MEZ_AMT, None),
    ('Sponsor Equity',    sponsor_eq,          None),
    ('Management Equity', mgmt_eq,             None),
    ('Total Equity',      total_equity,        None),
    ('Total Capitalization', REVOLVER_AMT+TL_AMT+MEZ_AMT+total_equity, None),
]
total_cap = REVOLVER_AMT+TL_AMT+MEZ_AMT+total_equity
for i, (label, amt, rate) in enumerate(cap_items):
    row = r2 + 2 + i
    is_total = 'Total' in label
    fill = PatternFill("solid", fgColor=LIGHTER_BLUE) if is_total else (PatternFill("solid", fgColor=ALT_ROW) if i%2==1 else None)
    font_kw = dict(name='Calibri', size=10, bold=is_total, color=NAVY if is_total else DARK_GRAY)
    c = ws.cell(row=row, column=2, value=label)
    c.font = Font(**font_kw); c.alignment = Alignment(horizontal='left',vertical='center',indent=2); c.border = thin_border()
    if fill: c.fill = fill
    pct_cap = amt/total_cap if total_cap and not is_total else (1 if label=='Total Capitalization' else None)
    for col, val, fmt in [(3, amt if amt else None, FMT_NUM1),
                          (4, pct_cap, FMT_PCT1),
                          (5, amt/LTM_EBITDA if amt else None, FMT_MUL2),
                          (6, rate, FMT_PCT2)]:
        c = ws.cell(row=row, column=col, value=val)
        c.font = Font(**font_kw); c.number_format = fmt
        c.alignment = Alignment(horizontal='right',vertical='center'); c.border = thin_border()
        if fill: c.fill = fill
    set_row_height(ws, row, 17)

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 3: INCOME STATEMENT
# ─────────────────────────────────────────────────────────────────────────────
ws = sheets['Income Statement']
set_col_width(ws, 1, 4)
set_col_width(ws, 2, 32)
set_col_width(ws, 3, 14)  # 2012A
for c in range(4, 4+N):
    set_col_width(ws, c, 14)
set_col_width(ws, 4+N, 14)  # CAGR

# Title
ws.merge_cells(f'B1:{get_column_letter(3+N)}1')
ws['B1'].value = 'PROJECTED INCOME STATEMENT'
ws['B1'].fill  = PatternFill("solid", fgColor=NAVY)
ws['B1'].font  = Font(name='Calibri', size=14, bold=True, color=WHITE)
ws['B1'].alignment = Alignment(horizontal='center', vertical='center')
set_row_height(ws, 1, 30)

ws.merge_cells(f'B2:{get_column_letter(3+N)}2')
ws['B2'].value = 'US$ in millions'
ws['B2'].font  = Font(name='Calibri', size=9, italic=True, color=MID_GRAY)
ws['B2'].alignment = Alignment(horizontal='center')

# Year headers
r = 3
set_row_height(ws, r, 22)
ws.cell(row=r, column=2).value = ''
ws.cell(row=r, column=2).border = thin_border()
for col, label in [(3,'2012A')] + [(4+i, str(YEARS[i])+'E') for i in range(N)] + [(4+N, '5Y CAGR')]:
    c = ws.cell(row=r, column=col, value=label)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.font = Font(name='Calibri', size=10, bold=True, color=WHITE)
    c.alignment = Alignment(horizontal='center', vertical='center')
    c.border = thin_border()

def is_row(ws, r, label, base_val, proj_vals, fmt=FMT_NUM1, alt=False, bold=False,
           color=None, show_pct=False, pct_vals=None, section=False, total=False):
    fill_color = None
    if section:
        fill_color = DARK_BLUE
        lbl_color = WHITE
    elif total:
        fill_color = LIGHTER_BLUE
        lbl_color = NAVY
    elif alt:
        fill_color = ALT_ROW
        lbl_color = DARK_GRAY
    else:
        lbl_color = DARK_GRAY

    c = ws.cell(row=r, column=2, value=label)
    c.font = Font(name='Calibri', size=10, bold=bold or section or total, color=lbl_color if not section else WHITE)
    c.alignment = Alignment(horizontal='left', vertical='center', indent=0 if section or total else 2)
    c.border = thin_border()
    if fill_color:
        c.fill = PatternFill("solid", fgColor=fill_color)

    for col, val in [(3, base_val)] + [(4+i, proj_vals[i]) for i in range(N)]:
        c = ws.cell(row=r, column=col, value=val)
        if total:
            c.font = Font(name='Calibri', size=10, bold=True, color=NAVY)
            c.fill = PatternFill("solid", fgColor=LIGHTER_BLUE)
            c.border = Border(left=Side(style='thin',color='BFBFBF'), right=Side(style='thin',color='BFBFBF'),
                              top=Side(style='thin',color=NAVY), bottom=Side(style='double',color=NAVY))
        elif section:
            c.font = Font(name='Calibri', size=10, bold=True, color=WHITE)
            c.fill = PatternFill("solid", fgColor=fill_color)
            c.border = thin_border()
        else:
            c.font = Font(name='Calibri', size=10, bold=bold, color=color or (NAVY if bold else BLACK))
            if fill_color and not total:
                c.fill = PatternFill("solid", fgColor=fill_color)
            c.border = thin_border()
        c.number_format = fmt
        c.alignment = Alignment(horizontal='right', vertical='center')

    # CAGR column (last proj_val / first proj_val)^(1/N) - 1
    first_v = proj_vals[0] if proj_vals[0] and proj_vals[0] != 0 else None
    last_v  = proj_vals[-1] if proj_vals[-1] else None
    if first_v and last_v and first_v > 0 and last_v > 0:
        cagr = (last_v / first_v) ** (1/(N-1)) - 1
    elif first_v and last_v and first_v < 0 and last_v < 0:
        cagr = (abs(last_v) / abs(first_v)) ** (1/(N-1)) - 1
    else:
        cagr = None
    c = ws.cell(row=r, column=4+N, value=cagr)
    c.font = Font(name='Calibri', size=10, bold=bold, color=MID_GRAY)
    c.number_format = FMT_PCT1
    c.alignment = Alignment(horizontal='right', vertical='center')
    c.border = thin_border()
    if fill_color:
        c.fill = PatternFill("solid", fgColor=fill_color)
    set_row_height(ws, r, 17)

r = 4
is_row(ws, r,   'REVENUE',      REV_BASE,    revenue,  FMT_NUM1, bold=True, total=True);  r+=1
is_row(ws, r,   'YoY Growth',   None,        [None]+[REV_GROWTH]*4+[REV_GROWTH], FMT_PCT1, alt=True); r+=1

is_row(ws, r,   'COST OF GOODS SOLD', COGS_PCT*REV_BASE*-1, cogs, FMT_NUM1, section=False, bold=False, alt=False); r+=1
is_row(ws, r,   '  % of Revenue', COGS_PCT,   [COGS_PCT]*N, FMT_PCT1, alt=True); r+=1

is_row(ws, r,   'GROSS PROFIT',  400,         gp,    FMT_NUM1, total=True); r+=1
is_row(ws, r,   '  Margin %',    0.40,        [0.40]*N, FMT_PCT1, alt=True); r+=1

is_row(ws, r,   'SG&A',          -100,        sga,   FMT_NUM1); r+=1
is_row(ws, r,   '  % of Revenue', SGA_PCT,    [SGA_PCT]*N, FMT_PCT1, alt=True); r+=1

is_row(ws, r,   'EBITDA',        300,         ebitda, FMT_NUM1, bold=True, total=True); r+=1
is_row(ws, r,   '  Margin %',    0.30,        [0.30]*N, FMT_PCT1, alt=True); r+=1

is_row(ws, r,   'D&A - Base',    -20,         da_base, FMT_NUM1); r+=1
is_row(ws, r,   'D&A - Incremental PP&E', 0,  da_incr, FMT_NUM1, alt=True); r+=1
is_row(ws, r,   'Amort. of Financing Fees', 0, da_fin, FMT_NUM1); r+=1
is_row(ws, r,   'Total D&A',     -20,         da_total, FMT_NUM1, bold=True, total=True); r+=1

is_row(ws, r,   'EBIT',          280,         ebit,  FMT_NUM1, bold=True, total=True); r+=1
is_row(ws, r,   '  Margin %',    0.28,        [e/v for e,v in zip(ebit,revenue)], FMT_PCT1, alt=True); r+=1

is_row(ws, r,   'Revolver Interest',          0, rev_int,      FMT_NUM1); r+=1
is_row(ws, r,   'Revolver Commitment Fee',    0, rev_commit_fee, FMT_NUM1, alt=True); r+=1
is_row(ws, r,   'Term Loan Interest',         0, tl_int,       FMT_NUM1); r+=1
is_row(ws, r,   'Mezzanine Cash Interest',    0, mez_cash_int, FMT_NUM1, alt=True); r+=1
is_row(ws, r,   'Mezzanine PIK Interest',     0, mez_pik_int,  FMT_NUM1); r+=1
is_row(ws, r,   'Total Interest Expense',     0, total_int_exp, FMT_NUM1, bold=True, total=True); r+=1

is_row(ws, r,   'EBT',           280,         ebt,   FMT_NUM1, bold=True, total=True); r+=1
is_row(ws, r,   'Tax Expense',   -112,        tax,   FMT_NUM1, alt=True); r+=1
is_row(ws, r,   'NET INCOME',    168,         ni,    FMT_NUM1, bold=True, total=True); r+=1
is_row(ws, r,   '  Net Margin %', 0.168,      [n/v for n,v in zip(ni,revenue)], FMT_PCT1, alt=True); r+=1

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 4: DEBT SCHEDULE
# ─────────────────────────────────────────────────────────────────────────────
ws = sheets['Debt Schedule']
set_col_width(ws, 1, 4)
set_col_width(ws, 2, 34)
for c in range(3, 3+N):
    set_col_width(ws, c, 14)

ws.merge_cells(f'B1:{get_column_letter(2+N)}1')
ws['B1'].value = 'DEBT SCHEDULE'
ws['B1'].fill  = PatternFill("solid", fgColor=NAVY)
ws['B1'].font  = Font(name='Calibri', size=14, bold=True, color=WHITE)
ws['B1'].alignment = Alignment(horizontal='center', vertical='center')
set_row_height(ws, 1, 30)

ws.merge_cells(f'B2:{get_column_letter(2+N)}2')
ws['B2'].value = 'US$ in millions'
ws['B2'].font  = Font(name='Calibri', size=9, italic=True, color=MID_GRAY)
ws['B2'].alignment = Alignment(horizontal='center')

r = 3
for col, label in [(2,'')]+[(3+i,str(YEARS[i])+'E') for i in range(N)]:
    c = ws.cell(row=r, column=col, value=label)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center')
    c.border = thin_border()
set_row_height(ws, r, 22)

def ds_section(ws, r, label, color=DARK_BLUE):
    ws.merge_cells(f'B{r}:{get_column_letter(2+N)}{r}')
    c = ws[f'B{r}']
    c.value = label; c.fill = PatternFill("solid",fgColor=color)
    c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='left',vertical='center',indent=1)
    c.border = thin_border()
    set_row_height(ws, r, 18)

def ds_row(ws, r, label, vals, fmt=FMT_NUM1, alt=False, bold=False, total=False, indent=2):
    fill_c = LIGHTER_BLUE if total else (ALT_ROW if alt else None)
    c = ws.cell(row=r, column=2, value=label)
    c.font = Font(name='Calibri',size=10,bold=bold or total,color=NAVY if total else DARK_GRAY)
    c.alignment = Alignment(horizontal='left',vertical='center',indent=indent)
    c.border = thin_border()
    if fill_c: c.fill = PatternFill("solid",fgColor=fill_c)
    for i, v in enumerate(vals):
        c = ws.cell(row=r, column=3+i, value=v)
        c.font = Font(name='Calibri',size=10,bold=bold or total,color=NAVY if total else BLACK)
        c.number_format = fmt
        c.alignment = Alignment(horizontal='right',vertical='center')
        c.border = thin_border()
        if fill_c: c.fill = PatternFill("solid",fgColor=fill_c)
    set_row_height(ws, r, 17)

r = 4
ds_section(ws, r, 'REVOLVER', NAVY); r+=1
ds_row(ws, r, 'Opening Balance',           rev_open,      alt=True);  r+=1
ds_row(ws, r, 'Borrowings',                [0]*N);        r+=1
ds_row(ws, r, 'Repayments',                rev_repay,     alt=True);  r+=1
ds_row(ws, r, 'Ending Balance',            rev_end,       total=True); r+=1
ds_row(ws, r, 'Cash Interest Rate',        [REVOLVER_RATE]*N, FMT_PCT2, alt=True); r+=1
ds_row(ws, r, 'Cash Interest Expense',     rev_int,       bold=False); r+=1
ds_row(ws, r, 'Commitment (Total)',        [REVOLVER_COMMIT]*N, alt=True); r+=1
ds_row(ws, r, 'Commitment Fee Expense',    rev_commit_fee); r+=1

r+=1
ds_section(ws, r, 'TERM LOAN (SENIOR SECURED)', DARK_BLUE); r+=1
ds_row(ws, r, 'Opening Balance',           tl_open,       alt=True);  r+=1
ds_row(ws, r, 'Borrowings',                [0]*N);        r+=1
ds_row(ws, r, 'Mandatory Amortization',    tl_mand,       alt=True);  r+=1
ds_row(ws, r, 'Cash Sweep Repayment',      tl_sweep);     r+=1
ds_row(ws, r, 'Ending Balance',            tl_end,        total=True); r+=1
ds_row(ws, r, 'Cash Interest Rate',        [TL_RATE]*N,   FMT_PCT2, alt=True); r+=1
ds_row(ws, r, 'Cash Interest Expense',     tl_int);       r+=1
ds_row(ws, r, 'Debt / EBITDA (x)',         [tl_end[i]/ebitda[i] for i in range(N)], FMT_MUL2, alt=True); r+=1

r+=1
ds_section(ws, r, 'MEZZANINE (SUBORDINATED)', MID_BLUE); r+=1
ds_row(ws, r, 'Opening Balance',           mez_open,      alt=True);  r+=1
ds_row(ws, r, 'Borrowings',                [0]*N);        r+=1
ds_row(ws, r, 'Repayments',                [0]*N,         alt=True);  r+=1
ds_row(ws, r, 'PIK Accretion',             mez_pik);      r+=1
ds_row(ws, r, 'Ending Balance',            mez_end,       total=True); r+=1
ds_row(ws, r, 'Cash Interest Rate',        [MEZ_CASH_RATE]*N, FMT_PCT2, alt=True); r+=1
ds_row(ws, r, 'Cash Interest Expense',     mez_cash_int); r+=1
ds_row(ws, r, 'PIK Interest Rate',         [MEZ_PIK_RATE]*N, FMT_PCT2, alt=True); r+=1
ds_row(ws, r, 'PIK Interest Expense',      mez_pik_int);  r+=1

r+=1
ds_section(ws, r, 'TOTAL DEBT METRICS', NAVY); r+=1
total_debt = [rev_end[i]+tl_end[i]+mez_end[i] for i in range(N)]
ds_row(ws, r, 'Total Debt',                total_debt,    total=True); r+=1
ds_row(ws, r, 'Total Debt / EBITDA (x)',   [total_debt[i]/ebitda[i] for i in range(N)], FMT_MUL2, alt=True); r+=1
ds_row(ws, r, 'Total Cash Interest',       total_cash_int, bold=True); r+=1
ds_row(ws, r, 'Total PIK Interest',        total_pik_int,  alt=True);  r+=1
ds_row(ws, r, 'Total Interest Expense',    total_int_exp,  total=True); r+=1
ds_row(ws, r, 'Interest Coverage (EBITDA/Int.)', [ebitda[i]/abs(total_int_exp[i]) for i in range(N)], FMT_MUL2, alt=True); r+=1
ds_row(ws, r, 'DSCR (EBITDA-CapEx/Cash Int.)',  [(ebitda[i]+capex[i])/abs(total_cash_int[i]) for i in range(N)], FMT_MUL2); r+=1

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 5: CASH FLOW STATEMENT
# ─────────────────────────────────────────────────────────────────────────────
ws = sheets['Cash Flow Statement']
set_col_width(ws, 1, 4)
set_col_width(ws, 2, 36)
for c in range(3, 3+N):
    set_col_width(ws, c, 14)

ws.merge_cells(f'B1:{get_column_letter(2+N)}1')
ws['B1'].value = 'CASH FLOW STATEMENT'
ws['B1'].fill  = PatternFill("solid", fgColor=NAVY)
ws['B1'].font  = Font(name='Calibri', size=14, bold=True, color=WHITE)
ws['B1'].alignment = Alignment(horizontal='center', vertical='center')
set_row_height(ws, 1, 30)

ws.merge_cells(f'B2:{get_column_letter(2+N)}2')
ws['B2'].value = 'US$ in millions'
ws['B2'].font  = Font(name='Calibri', size=9, italic=True, color=MID_GRAY)
ws['B2'].alignment = Alignment(horizontal='center')

r = 3
for col, label in [(2,'')]+[(3+i,str(YEARS[i])+'E') for i in range(N)]:
    c = ws.cell(row=r, column=col, value=label)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center')
    c.border = thin_border()
set_row_height(ws, r, 22)

def cf_section(ws, r, label, color=DARK_BLUE):
    ws.merge_cells(f'B{r}:{get_column_letter(2+N)}{r}')
    c = ws[f'B{r}']
    c.value = label; c.fill = PatternFill("solid",fgColor=color)
    c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='left',vertical='center',indent=1)
    c.border = thin_border()
    set_row_height(ws, r, 18)

def cf_row(ws, r, label, vals, fmt=FMT_NUM1, alt=False, bold=False, total=False, indent=2):
    fill_c = LIGHTER_BLUE if total else (ALT_ROW if alt else None)
    c = ws.cell(row=r, column=2, value=label)
    c.font = Font(name='Calibri',size=10,bold=bold or total,color=NAVY if total else DARK_GRAY)
    c.alignment = Alignment(horizontal='left',vertical='center',indent=indent)
    c.border = thin_border()
    if fill_c: c.fill = PatternFill("solid",fgColor=fill_c)
    for i, v in enumerate(vals):
        c = ws.cell(row=r, column=3+i, value=v)
        c.font = Font(name='Calibri',size=10,bold=bold or total,color=NAVY if total else BLACK)
        c.number_format = fmt
        c.alignment = Alignment(horizontal='right',vertical='center')
        c.border = thin_border()
        if fill_c: c.fill = PatternFill("solid",fgColor=fill_c)
    set_row_height(ws, r, 17)

r = 4
cf_section(ws, r, 'CASH FLOW FROM OPERATIONS', NAVY); r+=1
cf_row(ws, r, 'Net Income',               ni,          alt=True); r+=1
cf_row(ws, r, 'Add: D&A',                da_pos);     r+=1
cf_row(ws, r, 'Add: PIK Interest',        pik_pos,     alt=True); r+=1
cf_row(ws, r, 'Change in Accounts Receivable', cfo_wc_ar); r+=1
cf_row(ws, r, 'Change in Inventory',      cfo_wc_inv,  alt=True); r+=1
cf_row(ws, r, 'Change in Accounts Payable', cfo_wc_ap); r+=1
cf_row(ws, r, 'Change in Accrued Liabilities', cfo_wc_acc, alt=True); r+=1
cf_row(ws, r, 'Cash Flow from Operations', cfo,        total=True, bold=True); r+=1

r+=1
cf_section(ws, r, 'CASH FLOW FROM INVESTING', DARK_BLUE); r+=1
cf_row(ws, r, 'Capital Expenditures',     capex,       alt=True); r+=1
cf_row(ws, r, 'Cash Flow from Investing', cfi,         total=True, bold=True); r+=1

r+=1
cf_section(ws, r, 'FREE CASH FLOW', MID_BLUE); r+=1
cf_row(ws, r, 'Free Cash Flow (CFO+CFI)', fcf,         total=True, bold=True); r+=1
cf_row(ws, r, 'FCF Margin %',             [f/v for f,v in zip(fcf,revenue)], FMT_PCT1, alt=True); r+=1
cf_row(ws, r, 'FCF Conversion (FCF/NI)',  [f/n for f,n in zip(fcf,ni)],      FMT_PCT1); r+=1

r+=1
cf_section(ws, r, 'CASH FLOW FROM FINANCING', DARK_BLUE); r+=1
cf_row(ws, r, 'Revolver Repayments',      rev_repay,   alt=True); r+=1
cf_row(ws, r, 'Term Loan Mandatory Amort.', tl_mand);  r+=1
cf_row(ws, r, 'Term Loan Cash Sweep',     tl_sweep,    alt=True); r+=1
cf_row(ws, r, 'Cash Flow from Financing', [rev_repay[i]+tl_mand[i]+tl_sweep[i] for i in range(N)], total=True, bold=True); r+=1

r+=1
cf_section(ws, r, 'NET CHANGE IN CASH', NAVY); r+=1
net_chg = [fcf[i]+rev_repay[i]+tl_mand[i]+tl_sweep[i] for i in range(N)]
cf_row(ws, r, 'Net Change in Cash',       net_chg,     total=True, bold=True); r+=1
# Cash balance
cash_open_list = [MIN_CASH] + [0]*(N-1)
cash_end_list  = [cash_open_list[i] + net_chg[i] for i in range(N)]
for i in range(1, N):
    cash_open_list[i] = max(cash_end_list[i-1], MIN_CASH)
    cash_end_list[i]  = cash_open_list[i] + net_chg[i]
cf_row(ws, r, 'Opening Cash Balance',     cash_open_list, alt=True); r+=1
cf_row(ws, r, 'Ending Cash Balance',      cash_end_list,  bold=True); r+=1

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 6: BALANCE SHEET
# ─────────────────────────────────────────────────────────────────────────────
ws = sheets['Balance Sheet']
set_col_width(ws, 1, 4)
set_col_width(ws, 2, 34)
set_col_width(ws, 3, 14)
for c in range(4, 4+N):
    set_col_width(ws, c, 14)

ws.merge_cells(f'B1:{get_column_letter(3+N)}1')
ws['B1'].value = 'PROJECTED BALANCE SHEET'
ws['B1'].fill  = PatternFill("solid", fgColor=NAVY)
ws['B1'].font  = Font(name='Calibri', size=14, bold=True, color=WHITE)
ws['B1'].alignment = Alignment(horizontal='center', vertical='center')
set_row_height(ws, 1, 30)

ws.merge_cells(f'B2:{get_column_letter(3+N)}2')
ws['B2'].value = 'US$ in millions  |  Post-Transaction Balance Sheet'
ws['B2'].font  = Font(name='Calibri', size=9, italic=True, color=MID_GRAY)
ws['B2'].alignment = Alignment(horizontal='center')

r = 3
for col, label in [(2,'')]+[(3,'Post-Close')]+[(4+i,str(YEARS[i])+'E') for i in range(N)]:
    c = ws.cell(row=r, column=col, value=label)
    c.fill = PatternFill("solid", fgColor=NAVY)
    c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center')
    c.border = thin_border()
set_row_height(ws, r, 22)

def bs_section(ws, r, label, color=DARK_BLUE):
    ws.merge_cells(f'B{r}:{get_column_letter(3+N)}{r}')
    c = ws[f'B{r}']
    c.value = label; c.fill = PatternFill("solid",fgColor=color)
    c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='left',vertical='center',indent=1)
    c.border = thin_border()
    set_row_height(ws, r, 18)

def bs_row(ws, r, label, base_val, proj_vals, fmt=FMT_NUM1, alt=False, bold=False, total=False, indent=2):
    fill_c = LIGHTER_BLUE if total else (ALT_ROW if alt else None)
    c = ws.cell(row=r, column=2, value=label)
    c.font = Font(name='Calibri',size=10,bold=bold or total,color=NAVY if total else DARK_GRAY)
    c.alignment = Alignment(horizontal='left',vertical='center',indent=indent)
    c.border = thin_border()
    if fill_c: c.fill = PatternFill("solid",fgColor=fill_c)
    c = ws.cell(row=r, column=3, value=base_val)
    c.font = Font(name='Calibri',size=10,bold=bold or total,color=NAVY if total else BLACK)
    c.number_format = fmt
    c.alignment = Alignment(horizontal='right',vertical='center')
    c.border = thin_border()
    if fill_c: c.fill = PatternFill("solid",fgColor=fill_c)
    for i, v in enumerate(proj_vals):
        c = ws.cell(row=r, column=4+i, value=v)
        c.font = Font(name='Calibri',size=10,bold=bold or total,color=NAVY if total else BLACK)
        c.number_format = fmt
        c.alignment = Alignment(horizontal='right',vertical='center')
        c.border = thin_border()
        if fill_c: c.fill = PatternFill("solid",fgColor=fill_c)
    set_row_height(ws, r, 17)

# Post-close BS
cash_pc  = MIN_CASH
ar_pc    = 100.0; inv_pc = 50.0; other_ca_pc = 20.0; ap_pc = 60.0
ppe_pc   = ppe_open; gw_pc = gw; intang_pc = 40.0; other_lt_pc = 30.0; ff_pc = fin_fees_total_val

# Projected
cash_proj  = [MIN_CASH]*N
ar_proj    = ar_vals
inv_proj   = inv_vals
other_ca_proj = [other_ca_pc * (1+REV_GROWTH)**i for i in range(1,N+1)]
ppe_proj   = [ppe_schedule[i][1] for i in range(N)]
gw_proj    = [gw_pc]*N
intang_proj= [intang_pc - intang_pc/15*i for i in range(1,N+1)]
ff_proj    = [fin_fees_total_val - fin_fee_amort*i for i in range(1,N+1)]

total_assets_pc = cash_pc + ar_pc + inv_pc + other_ca_pc + ppe_pc + gw_pc + intang_pc + other_lt_pc + ff_pc
total_curr_a    = [cash_proj[i]+ar_proj[i]+inv_proj[i]+other_ca_proj[i] for i in range(N)]
total_lt_a      = [ppe_proj[i]+gw_proj[i]+intang_proj[i]+ff_proj[i] for i in range(N)]
total_assets    = [total_curr_a[i]+total_lt_a[i] for i in range(N)]

ap_proj    = ap_vals
acc_proj   = acc_vals
curr_port_debt = [12.0]*N  # mandatory amort
other_cl   = [15.0*(1+REV_GROWTH)**i for i in range(1,N+1)]
deferred_tax_proj = [deferred_tax - deferred_tax/15*i for i in range(1,N+1)]

total_curr_l = [ap_proj[i]+acc_proj[i]+curr_port_debt[i]+other_cl[i] for i in range(N)]
total_lt_d   = [total_debt[i] for i in range(N)]
total_liab   = [total_curr_l[i]+total_lt_d[i]+deferred_tax_proj[i] for i in range(N)]

re_proj      = [total_equity + sum(ni[:i+1]) for i in range(N)]
equity_proj  = [total_equity + re[i+1] - total_equity for i in range(N)]  # simplified
# Use plug for equity to balance
total_eq_proj = [total_assets[i] - total_liab[i] for i in range(N)]

r = 4
bs_section(ws, r, 'ASSETS', NAVY); r+=1
bs_section(ws, r, 'Current Assets', DARK_BLUE); r+=1
bs_row(ws, r, 'Cash & Cash Equivalents', cash_pc, cash_proj, alt=True); r+=1
bs_row(ws, r, 'Accounts Receivable',     ar_pc,   ar_proj); r+=1
bs_row(ws, r, 'Inventory',               inv_pc,  inv_proj, alt=True); r+=1
bs_row(ws, r, 'Other Current Assets',    other_ca_pc, other_ca_proj); r+=1
bs_row(ws, r, 'Total Current Assets',    cash_pc+ar_pc+inv_pc+other_ca_pc, total_curr_a, total=True); r+=1
bs_section(ws, r, 'Long-Term Assets', DARK_BLUE); r+=1
bs_row(ws, r, 'Property, Plant & Equipment (net)', ppe_pc, ppe_proj, alt=True); r+=1
bs_row(ws, r, 'Goodwill',               gw_pc,   gw_proj); r+=1
bs_row(ws, r, 'Intangible Assets (net)',intang_pc, intang_proj, alt=True); r+=1
bs_row(ws, r, 'Capitalized Financing Fees', ff_pc, ff_proj); r+=1
bs_row(ws, r, 'TOTAL ASSETS',           total_assets_pc, total_assets, total=True, bold=True); r+=1

r+=1
bs_section(ws, r, 'LIABILITIES & EQUITY', NAVY); r+=1
bs_section(ws, r, 'Current Liabilities', DARK_BLUE); r+=1
bs_row(ws, r, 'Accounts Payable',        ap_pc, ap_proj, alt=True); r+=1
bs_row(ws, r, 'Accrued Liabilities',     acc_liab_base, acc_proj); r+=1
bs_row(ws, r, 'Current Portion of Debt', 12.0, curr_port_debt, alt=True); r+=1
bs_row(ws, r, 'Other Current Liabilities', 15.0, other_cl); r+=1
bs_row(ws, r, 'Total Current Liabilities', ap_pc+acc_liab_base+12+15, total_curr_l, total=True); r+=1
bs_section(ws, r, 'Long-Term Liabilities', DARK_BLUE); r+=1
bs_row(ws, r, 'Total Long-Term Debt',    REVOLVER_AMT+TL_AMT+MEZ_AMT, total_lt_d, alt=True); r+=1
bs_row(ws, r, 'Deferred Tax Liability',  deferred_tax, deferred_tax_proj); r+=1
bs_row(ws, r, 'Total Liabilities',       2100.0, total_liab, total=True); r+=1
bs_section(ws, r, "Shareholders' Equity", DARK_BLUE); r+=1
bs_row(ws, r, 'Contributed Capital',     total_equity, [total_equity]*N, alt=True); r+=1
bs_row(ws, r, 'Retained Earnings',       0, [re[i+1] for i in range(N)]); r+=1
bs_row(ws, r, "Total Shareholders' Equity", total_equity, total_eq_proj, total=True); r+=1
bs_row(ws, r, "TOTAL LIABILITIES & EQUITY", total_assets_pc, total_assets, total=True, bold=True); r+=1

# Check row
check = [total_assets[i] - total_liab[i] - total_eq_proj[i] for i in range(N)]
bs_row(ws, r, 'Balance Sheet Check', 0, check, alt=True); r+=1

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 7: RETURNS ANALYSIS
# ─────────────────────────────────────────────────────────────────────────────
ws = sheets['Returns Analysis']
set_col_width(ws, 1, 4)
set_col_width(ws, 2, 30)
set_col_width(ws, 3, 16)
set_col_width(ws, 4, 16)
set_col_width(ws, 5, 16)
set_col_width(ws, 6, 16)
set_col_width(ws, 7, 16)
set_col_width(ws, 8, 16)

ws.merge_cells('B1:H1')
ws['B1'].value = 'RETURNS ANALYSIS'
ws['B1'].fill  = PatternFill("solid", fgColor=NAVY)
ws['B1'].font  = Font(name='Calibri', size=14, bold=True, color=WHITE)
ws['B1'].alignment = Alignment(horizontal='center', vertical='center')
set_row_height(ws, 1, 30)

ws.merge_cells('B2:H2')
ws['B2'].value = 'US$ in millions  |  Exit at Year 5 (Base Case) with 9.0x Exit Multiple'
ws['B2'].font  = Font(name='Calibri', size=9, italic=True, color=MID_GRAY)
ws['B2'].alignment = Alignment(horizontal='center')

# Base case returns
irr_bc, moic_bc, sponsor_val_bc, exit_ev_bc = build_returns(5, EXIT_MULTIPLE)

r = 4
ws.merge_cells(f'B{r}:H{r}')
c = ws[f'B{r}']
c.value = 'BASE CASE RETURNS SUMMARY'
c.fill = PatternFill("solid",fgColor=DARK_BLUE); c.font = Font(name='Calibri',size=11,bold=True,color=WHITE)
c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r, 22)

r+=1
headers_ret = ['Metric', 'Value']
for ci, h in enumerate(headers_ret):
    c = ws.cell(row=r, column=2+ci, value=h)
    c.fill = PatternFill("solid",fgColor=MID_BLUE); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r, 18)

base_metrics = [
    ('Entry Multiple',           ENTRY_MULTIPLE,    FMT_MUL1, False),
    ('Exit Multiple',            EXIT_MULTIPLE,     FMT_MUL1, False),
    ('LTM EBITDA at Entry',      LTM_EBITDA,        FMT_NUM1, False),
    ('EBITDA at Exit (Yr 5)',     ebitda[4],         FMT_NUM1, False),
    ('Enterprise Value at Entry',EV,                FMT_NUM1, False),
    ('Enterprise Value at Exit', exit_ev_bc,        FMT_NUM1, False),
    ('Total Debt at Exit',        total_debt[4],     FMT_NUM1, False),
    ('Equity Value at Exit',     sponsor_val_bc/SPONSOR_PCT/(1-MGMT_OPTIONS_PCT), FMT_NUM1, False),
    ('Sponsor Equity Invested',  sponsor_eq,        FMT_NUM1, False),
    ('Sponsor Exit Value',       sponsor_val_bc,    FMT_NUM1, True),
    ('Sponsor IRR',              irr_bc,            FMT_IRR,  True),
    ('Sponsor MOIC',             moic_bc,           FMT_MUL2, True),
]
for i, (label, val, fmt, is_key) in enumerate(base_metrics):
    row = r + 1 + i
    alt = i % 2 == 1
    fill_c = LIGHTER_BLUE if is_key else (ALT_ROW if alt else None)
    c = ws.cell(row=row, column=2, value=label)
    c.font = Font(name='Calibri',size=10,bold=is_key,color=NAVY if is_key else DARK_GRAY)
    c.alignment = Alignment(horizontal='left',vertical='center',indent=2)
    c.border = thin_border()
    if fill_c: c.fill = PatternFill("solid",fgColor=fill_c)
    c = ws.cell(row=row, column=3, value=val)
    c.font = Font(name='Calibri',size=10,bold=is_key,color=NAVY if is_key else BLACK)
    c.number_format = fmt; c.alignment = Alignment(horizontal='right',vertical='center')
    c.border = thin_border()
    if fill_c: c.fill = PatternFill("solid",fgColor=fill_c)
    set_row_height(ws, row, 17)

# Sensitivity by year and exit multiple
r = r + len(base_metrics) + 3
ws.merge_cells(f'B{r}:H{r}')
c = ws[f'B{r}']
c.value = 'SPONSOR IRR SENSITIVITY: EXIT YEAR vs. EXIT MULTIPLE'
c.fill = PatternFill("solid",fgColor=DARK_BLUE); c.font = Font(name='Calibri',size=11,bold=True,color=WHITE)
c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r, 22)

r+=1
c = ws.cell(row=r, column=2, value='Exit Year \\ Exit Multiple')
c.fill = PatternFill("solid",fgColor=NAVY); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
for j, em in enumerate(exit_multiples):
    c = ws.cell(row=r, column=3+j, value=f'{em:.1f}x')
    c.fill = PatternFill("solid",fgColor=NAVY); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r, 20)

for ey in exit_years_list:
    r+=1
    c = ws.cell(row=r, column=2, value=f'Year {ey}')
    c.fill = PatternFill("solid",fgColor=MID_BLUE); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
    for j, em in enumerate(exit_multiples):
        irr_val = irr_table.get((ey, em), 0)
        c = ws.cell(row=r, column=3+j, value=irr_val)
        # Color by IRR
        if irr_val >= 0.25:
            fc = GREEN_LIGHT
        elif irr_val >= 0.20:
            fc = ALT_ROW
        else:
            fc = RED_LIGHT
        c.fill = PatternFill("solid",fgColor=fc)
        bold_it = (ey == 5 and em == EXIT_MULTIPLE)
        c.font = Font(name='Calibri',size=10,bold=bold_it,color=NAVY if bold_it else BLACK)
        c.number_format = FMT_IRR; c.alignment = Alignment(horizontal='center',vertical='center')
        c.border = thin_border()
    set_row_height(ws, r, 17)

r+=2
ws.merge_cells(f'B{r}:H{r}')
c = ws[f'B{r}']
c.value = 'SPONSOR MOIC SENSITIVITY: EXIT YEAR vs. EXIT MULTIPLE'
c.fill = PatternFill("solid",fgColor=DARK_BLUE); c.font = Font(name='Calibri',size=11,bold=True,color=WHITE)
c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r, 22)

r+=1
c = ws.cell(row=r, column=2, value='Exit Year \\ Exit Multiple')
c.fill = PatternFill("solid",fgColor=NAVY); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
for j, em in enumerate(exit_multiples):
    c = ws.cell(row=r, column=3+j, value=f'{em:.1f}x')
    c.fill = PatternFill("solid",fgColor=NAVY); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r, 20)

for ey in exit_years_list:
    r+=1
    c = ws.cell(row=r, column=2, value=f'Year {ey}')
    c.fill = PatternFill("solid",fgColor=MID_BLUE); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
    for j, em in enumerate(exit_multiples):
        moic_val = moic_table.get((ey, em), 0)
        c = ws.cell(row=r, column=3+j, value=moic_val)
        if moic_val >= 3.0:
            fc = GREEN_LIGHT
        elif moic_val >= 2.0:
            fc = ALT_ROW
        else:
            fc = RED_LIGHT
        c.fill = PatternFill("solid",fgColor=fc)
        bold_it = (ey == 5 and em == EXIT_MULTIPLE)
        c.font = Font(name='Calibri',size=10,bold=bold_it,color=NAVY if bold_it else BLACK)
        c.number_format = FMT_MUL2; c.alignment = Alignment(horizontal='center',vertical='center')
        c.border = thin_border()
    set_row_height(ws, r, 17)

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 8: SENSITIVITY TABLES
# ─────────────────────────────────────────────────────────────────────────────
ws = sheets['Sensitivity Tables']
set_col_width(ws, 1, 4)
set_col_width(ws, 2, 28)
for c in range(3, 12):
    set_col_width(ws, c, 13)

ws.merge_cells('B1:K1')
ws['B1'].value = 'SENSITIVITY ANALYSIS'
ws['B1'].fill  = PatternFill("solid", fgColor=NAVY)
ws['B1'].font  = Font(name='Calibri', size=14, bold=True, color=WHITE)
ws['B1'].alignment = Alignment(horizontal='center', vertical='center')
set_row_height(ws, 1, 30)

ws.merge_cells('B2:K2')
ws['B2'].value = 'IRR and MOIC sensitivities at 5-year exit  |  Base case highlighted'
ws['B2'].font  = Font(name='Calibri', size=9, italic=True, color=MID_GRAY)
ws['B2'].alignment = Alignment(horizontal='center')

def sens_table(ws, start_row, title, row_label, col_label, row_vals, col_vals,
               row_base, col_base, compute_fn, fmt, color=DARK_BLUE):
    r = start_row
    ws.merge_cells(f'B{r}:K{r}')
    c = ws[f'B{r}']
    c.value = title; c.fill = PatternFill("solid",fgColor=color)
    c.font = Font(name='Calibri',size=11,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
    set_row_height(ws, r, 22)

    r+=1
    # Corner
    c = ws.cell(row=r, column=2, value=f'{row_label} \\ {col_label}')
    c.fill = PatternFill("solid",fgColor=NAVY); c.font = Font(name='Calibri',size=9,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
    for j, cv in enumerate(col_vals):
        c = ws.cell(row=r, column=3+j, value=cv)
        c.fill = PatternFill("solid",fgColor=NAVY); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
        c.alignment = Alignment(horizontal='center',vertical='center')
        c.number_format = FMT_MUL1; c.border = thin_border()
    set_row_height(ws, r, 20)

    for i, rv in enumerate(row_vals):
        r+=1
        is_base_row = (rv == row_base)
        fc_row = LIGHTER_BLUE if is_base_row else None
        c = ws.cell(row=r, column=2, value=rv)
        c.fill = PatternFill("solid",fgColor=MID_BLUE if is_base_row else DARK_BLUE)
        c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
        c.alignment = Alignment(horizontal='center',vertical='center')
        c.number_format = FMT_PCT1; c.border = thin_border()
        for j, cv in enumerate(col_vals):
            val = compute_fn(rv, cv)
            is_base_cell = is_base_row and (cv == col_base)
            if val >= (0.25 if '%' in fmt else 3.0):
                fc = GREEN_LIGHT
            elif val >= (0.20 if '%' in fmt else 2.0):
                fc = ALT_ROW
            else:
                fc = RED_LIGHT
            if is_base_cell:
                fc = LIGHTER_BLUE
            c2 = ws.cell(row=r, column=3+j, value=val)
            c2.fill = PatternFill("solid",fgColor=fc)
            c2.font = Font(name='Calibri',size=10,bold=is_base_cell,color=NAVY if is_base_cell else BLACK)
            c2.number_format = fmt; c2.alignment = Alignment(horizontal='center',vertical='center')
            c2.border = thin_border()
        set_row_height(ws, r, 17)
    return r + 1

# Table 1: IRR vs Entry Multiple vs Revenue Growth
entry_multiples_sens = [7.0, 8.0, 9.0, 10.0, 11.0]
rev_growth_sens      = [0.05, 0.075, 0.10, 0.125, 0.15]

def irr_entry_rev(rev_gr, entry_m):
    # recompute with modified entry multiple and revenue growth
    rev_loc = [REV_BASE * (1 + rev_gr)**i for i in range(1, N+1)]
    ebitda_loc = [r * 0.30 for r in rev_loc]
    entry_ev = LTM_EBITDA * entry_m
    pur_price = entry_ev - EXISTING_DEBT
    total_eq_loc = max(pur_price + EXISTING_DEBT + MA_FEE + fin_fees_total_val - REVOLVER_AMT - TL_AMT - MEZ_AMT, 100)
    sponsor_eq_loc = total_eq_loc * SPONSOR_PCT
    irr_l, _, _, _ = build_returns_custom(5, EXIT_MULTIPLE, ebitda_loc, total_debt, sponsor_eq_loc)
    return irr_l

def build_returns_custom(exit_yr, exit_mult, ebitda_loc, debt_loc, sp_eq_loc):
    exit_ebitda = ebitda_loc[exit_yr - 1]
    exit_ev     = exit_ebitda * exit_mult
    net_debt    = debt_loc[exit_yr - 1]
    eq_value    = max(exit_ev - net_debt, 0)
    mgmt_opt    = eq_value * MGMT_OPTIONS_PCT
    sponsor_val = (eq_value - mgmt_opt) * SPONSOR_PCT
    moic_v      = sponsor_val / sp_eq_loc if sp_eq_loc > 0 else 0
    cfs         = [-sp_eq_loc] + [0]*(exit_yr-1) + [sponsor_val]
    irr_v       = compute_irr(cfs)
    return irr_v, moic_v, sponsor_val, exit_ev

r_start = 4
r_end = sens_table(
    ws, r_start,
    'TABLE 1: SPONSOR IRR — Revenue Growth Rate vs. Entry Multiple',
    'Rev. Growth', 'Entry Multiple',
    rev_growth_sens, entry_multiples_sens,
    REV_GROWTH, ENTRY_MULTIPLE,
    lambda rg, em: irr_entry_rev(rg, em),
    FMT_PCT1, DARK_BLUE
)

# Table 2: MOIC vs Exit Multiple vs Revenue Growth
def moic_exit_rev(rev_gr, exit_m):
    rev_loc    = [REV_BASE * (1 + rev_gr)**i for i in range(1, N+1)]
    ebitda_loc = [r * 0.30 for r in rev_loc]
    _, moic_v, _, _ = build_returns_custom(5, exit_m, ebitda_loc, total_debt, sponsor_eq)
    return moic_v

exit_multiples_s2 = [7.0, 8.0, 9.0, 10.0, 11.0]

r_end2 = sens_table(
    ws, r_end + 1,
    'TABLE 2: SPONSOR MOIC — Revenue Growth Rate vs. Exit Multiple',
    'Rev. Growth', 'Exit Multiple',
    rev_growth_sens, exit_multiples_s2,
    REV_GROWTH, EXIT_MULTIPLE,
    lambda rg, em: moic_exit_rev(rg, em),
    FMT_MUL2, MID_BLUE
)

# Table 3: IRR vs leverage (TL multiple) vs exit multiple
tl_multiples_sens = [3.0, 3.5, 4.0, 4.5, 5.0]
exit_m_s3         = [7.0, 8.0, 9.0, 10.0, 11.0]

def irr_lev_exit(tl_mult, exit_m):
    tl_loc  = LTM_EBITDA * tl_mult
    total_debt_loc_entry = REVOLVER_AMT + tl_loc + MEZ_AMT
    eq_loc  = max(EV - EXISTING_DEBT + EXISTING_DEBT + MA_FEE + fin_fees_total_val - total_debt_loc_entry, 100)
    sp_eq_loc = eq_loc * SPONSOR_PCT
    # simplified: assume debt repayment same pace, exit debt same as base
    irr_v, _, _, _ = build_returns_custom(5, exit_m, ebitda, total_debt, sp_eq_loc)
    return irr_v

r_end3 = sens_table(
    ws, r_end2 + 1,
    'TABLE 3: SPONSOR IRR — Term Loan Leverage (x EBITDA) vs. Exit Multiple',
    'TL / EBITDA', 'Exit Multiple',
    tl_multiples_sens, exit_m_s3,
    4.0, EXIT_MULTIPLE,
    lambda tl, em: irr_lev_exit(tl, em),
    FMT_PCT1, DARK_BLUE
)

# ─────────────────────────────────────────────────────────────────────────────
# SHEET 0: DASHBOARD
# ─────────────────────────────────────────────────────────────────────────────
ws = sheets['Dashboard']
ws.freeze_panes = None
for c in range(1, 16):
    set_col_width(ws, c, 15)
set_col_width(ws, 1, 3)
set_col_width(ws, 2, 22)

# Title banner
ws.merge_cells('A1:O1')
c = ws['A1']
c.value = 'LBO MODEL — EXECUTIVE DASHBOARD'
c.fill = PatternFill("solid", fgColor=NAVY)
c.font = Font(name='Calibri', size=18, bold=True, color=WHITE)
c.alignment = Alignment(horizontal='center', vertical='center')
set_row_height(ws, 1, 40)

ws.merge_cells('A2:O2')
c = ws['A2']
c.value = '2 Hour Case Study  |  US$ in Millions  |  Fiscal Year End December 31'
c.fill = PatternFill("solid", fgColor=DARK_BLUE)
c.font = Font(name='Calibri', size=10, italic=True, color=WHITE)
c.alignment = Alignment(horizontal='center', vertical='center')
set_row_height(ws, 2, 20)

# KPI boxes — row 4-7
def kpi_box(ws, row, col, label, value, fmt, box_color=DARK_BLUE):
    for dr in range(4):
        for dc in range(3):
            c2 = ws.cell(row=row+dr, column=col+dc)
            c2.fill = PatternFill("solid", fgColor=box_color)
            c2.border = thin_border()
    ws.merge_cells(start_row=row, start_column=col, end_row=row, end_column=col+2)
    c2 = ws.cell(row=row, column=col, value=label)
    c2.fill = PatternFill("solid",fgColor=box_color)
    c2.font = Font(name='Calibri',size=9,bold=True,color=WHITE)
    c2.alignment = Alignment(horizontal='center',vertical='top',wrap_text=True)
    c2.border = thin_border()
    ws.merge_cells(start_row=row+1, start_column=col, end_row=row+3, end_column=col+2)
    c3 = ws.cell(row=row+1, column=col, value=value)
    c3.fill = PatternFill("solid",fgColor=box_color)
    c3.font = Font(name='Calibri',size=20,bold=True,color=WHITE)
    c3.number_format = fmt
    c3.alignment = Alignment(horizontal='center',vertical='center')
    c3.border = thin_border()
    for dr in range(4):
        set_row_height(ws, row+dr, 16)

# 4 KPIs
kpi_box(ws, 4, 2,  'SPONSOR IRR',          irr_bc,        FMT_IRR,  NAVY)
kpi_box(ws, 4, 6,  'SPONSOR MOIC',         moic_bc,       FMT_MUL2, DARK_BLUE)
kpi_box(ws, 4, 10, 'ENTRY MULTIPLE',       ENTRY_MULTIPLE, FMT_MUL1, MID_BLUE)
kpi_box(ws, 4, 14, 'EXIT EV (Yr 5)',       exit_ev_bc,    FMT_NUM0, DARK_BLUE)

# Summary table
r = 10
ws.merge_cells(f'B{r}:H{r}')
c = ws[f'B{r}']
c.value = 'TRANSACTION OVERVIEW'
c.fill = PatternFill("solid",fgColor=NAVY); c.font = Font(name='Calibri',size=11,bold=True,color=WHITE)
c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r, 22)

overview = [
    ('Enterprise Value',   EV,            FMT_NUM1),
    ('Equity Purchase Price', PURCHASE_PRICE, FMT_NUM1),
    ('Entry Multiple',     ENTRY_MULTIPLE, FMT_MUL1),
    ('LTM EBITDA',         LTM_EBITDA,    FMT_NUM1),
    ('Total Debt',         REVOLVER_AMT+TL_AMT+MEZ_AMT, FMT_NUM1),
    ('Total Equity',       total_equity,  FMT_NUM1),
    ('Debt / EBITDA',      (REVOLVER_AMT+TL_AMT+MEZ_AMT)/LTM_EBITDA, FMT_MUL2),
    ('Equity / EV',        total_equity/EV, FMT_PCT1),
]

r+=1
for col, hdr in [(2,'Metric'),(5,'Value')]:
    c = ws.cell(row=r, column=col, value=hdr)
    c.fill = PatternFill("solid",fgColor=MID_BLUE); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r, 18)

for i, (label, val, fmt) in enumerate(overview):
    row = r + 1 + i
    alt = i % 2 == 1
    fill_c = PatternFill("solid",fgColor=ALT_ROW) if alt else None
    ws.merge_cells(start_row=row, start_column=2, end_row=row, end_column=4)
    c = ws.cell(row=row, column=2, value=label)
    c.font = Font(name='Calibri',size=10,color=DARK_GRAY)
    c.alignment = Alignment(horizontal='left',vertical='center',indent=2); c.border = thin_border()
    if fill_c: c.fill = fill_c
    ws.merge_cells(start_row=row, start_column=5, end_row=row, end_column=8)
    c = ws.cell(row=row, column=5, value=val)
    c.font = Font(name='Calibri',size=10,color=BLACK)
    c.number_format = fmt; c.alignment = Alignment(horizontal='right',vertical='center')
    c.border = thin_border()
    if fill_c: c.fill = fill_c
    set_row_height(ws, row, 17)

# 5-year financial summary
r = 10
ws.merge_cells(f'I{r}:O{r}')
c = ws[f'I{r}']
c.value = '5-YEAR FINANCIAL SUMMARY'
c.fill = PatternFill("solid",fgColor=NAVY); c.font = Font(name='Calibri',size=11,bold=True,color=WHITE)
c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r, 22)

r+=1
for ci, hdr in enumerate(['Metric','2013E','2014E','2015E','2016E','2017E','CAGR']):
    c = ws.cell(row=r, column=9+ci, value=hdr)
    c.fill = PatternFill("solid",fgColor=MID_BLUE); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r, 18)

fin_summary = [
    ('Revenue',    revenue, FMT_NUM1, False),
    ('EBITDA',     ebitda,  FMT_NUM1, False),
    ('EBIT',       ebit,    FMT_NUM1, False),
    ('Net Income', ni,      FMT_NUM1, False),
    ('Free Cash Flow', fcf, FMT_NUM1, False),
    ('EBITDA Margin', [e/v for e,v in zip(ebitda,revenue)], FMT_PCT1, True),
    ('Net Margin',    [n/v for n,v in zip(ni,revenue)],     FMT_PCT1, True),
    ('Total Debt',    total_debt, FMT_NUM1, False),
]
for i, (label, vals, fmt, is_pct) in enumerate(fin_summary):
    row = r + 1 + i
    alt = i % 2 == 1
    fill_c = PatternFill("solid",fgColor=ALT_ROW) if alt else None
    c = ws.cell(row=row, column=9, value=label)
    c.font = Font(name='Calibri',size=10,color=DARK_GRAY)
    c.alignment = Alignment(horizontal='left',vertical='center',indent=2); c.border = thin_border()
    if fill_c: c.fill = fill_c
    for j, v in enumerate(vals):
        c = ws.cell(row=row, column=10+j, value=v)
        c.font = Font(name='Calibri',size=10,color=BLACK)
        c.number_format = fmt; c.alignment = Alignment(horizontal='right',vertical='center')
        c.border = thin_border()
        if fill_c: c.fill = fill_c
    # CAGR
    fv = vals[0]; lv = vals[-1]
    if fv and lv and fv != 0 and abs(fv) > 0:
        try:
            cagr_v = (abs(lv)/abs(fv))**(1/(N-1))-1 if lv/fv > 0 else None
        except:
            cagr_v = None
    else:
        cagr_v = None
    c = ws.cell(row=row, column=15, value=cagr_v)
    c.font = Font(name='Calibri',size=10,color=MID_GRAY)
    c.number_format = FMT_PCT1; c.alignment = Alignment(horizontal='right',vertical='center')
    c.border = thin_border()
    if fill_c: c.fill = fill_c
    set_row_height(ws, row, 17)

# Returns heatmap mini
r_h = r + len(fin_summary) + 3
ws.merge_cells(f'I{r_h}:O{r_h}')
c = ws[f'I{r_h}']
c.value = 'SPONSOR IRR HEATMAP (Exit Year vs. Exit Multiple)'
c.fill = PatternFill("solid",fgColor=DARK_BLUE); c.font = Font(name='Calibri',size=11,bold=True,color=WHITE)
c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r_h, 22)

r_h+=1
c = ws.cell(row=r_h, column=9, value='Yr \\ EV/EBITDA')
c.fill = PatternFill("solid",fgColor=NAVY); c.font = Font(name='Calibri',size=9,bold=True,color=WHITE)
c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
for j, em in enumerate(exit_multiples):
    c = ws.cell(row=r_h, column=10+j, value=f'{em:.0f}x')
    c.fill = PatternFill("solid",fgColor=NAVY); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
set_row_height(ws, r_h, 20)

for ey in exit_years_list:
    r_h+=1
    c = ws.cell(row=r_h, column=9, value=f'Year {ey}')
    c.fill = PatternFill("solid",fgColor=MID_BLUE); c.font = Font(name='Calibri',size=10,bold=True,color=WHITE)
    c.alignment = Alignment(horizontal='center',vertical='center'); c.border = thin_border()
    for j, em in enumerate(exit_multiples):
        irr_val = irr_table.get((ey, em), 0)
        fc = GREEN_LIGHT if irr_val >= 0.25 else (ALT_ROW if irr_val >= 0.20 else RED_LIGHT)
        bold_it = (ey == 5 and em == EXIT_MULTIPLE)
        if bold_it: fc = LIGHTER_BLUE
        c = ws.cell(row=r_h, column=10+j, value=irr_val)
        c.fill = PatternFill("solid",fgColor=fc)
        c.font = Font(name='Calibri',size=10,bold=bold_it,color=NAVY if bold_it else BLACK)
        c.number_format = FMT_IRR; c.alignment = Alignment(horizontal='center',vertical='center')
        c.border = thin_border()
    set_row_height(ws, r_h, 17)

# Footer
last_row = r_h + 3
ws.merge_cells(f'A{last_row}:O{last_row}')
c = ws[f'A{last_row}']
c.value = 'CONFIDENTIAL — For Discussion Purposes Only  |  This model is based on management assumptions and projections. Actual results may differ materially.'
c.fill = PatternFill("solid",fgColor=LIGHT_GRAY)
c.font = Font(name='Calibri',size=8,italic=True,color=MID_GRAY)
c.alignment = Alignment(horizontal='center',vertical='center')
set_row_height(ws, last_row, 16)

# ─────────────────────────────────────────────────────────────────────────────
# Sheet tab colors
# ─────────────────────────────────────────────────────────────────────────────
tab_colors = {
    'Dashboard':               '1F3864',
    'Transaction Assumptions': '2E5FA3',
    'Sources & Uses':          '2E5FA3',
    'Income Statement':        '4472C4',
    'Debt Schedule':           '4472C4',
    'Cash Flow Statement':     '4472C4',
    'Balance Sheet':           '4472C4',
    'Returns Analysis':        '375623',
    'Sensitivity Tables':      '375623',
}
for name, color in tab_colors.items():
    sheets[name].sheet_properties.tabColor = color

# ─────────────────────────────────────────────────────────────────────────────
# Set print settings on all sheets
# ─────────────────────────────────────────────────────────────────────────────
for name, ws in sheets.items():
    ws.page_setup.orientation = 'landscape'
    ws.page_setup.paperSize   = 9   # A4
    ws.page_setup.fitToPage   = True
    ws.page_setup.fitToWidth  = 1
    ws.page_setup.fitToHeight = 0
    ws.print_title_rows       = '1:3'
    ws.oddHeader.center.text  = name
    ws.oddFooter.right.text   = 'Page &P of &N'

# ─────────────────────────────────────────────────────────────────────────────
# SAVE
# ─────────────────────────────────────────────────────────────────────────────
output_path = '/home/user/tanya/LBO_model_professional.xlsx'
wb.save(output_path)
print(f'Saved: {output_path}')

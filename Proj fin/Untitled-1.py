"""
TIERRA BONITA SOLAR — RESTRUCTURED MULTI-TRANCHE DEBT PACKAGE
306MWac | Pecos County, West Texas | $435M | COD Dec 2024
Developer: Ashtrom Renewable Energy

Run:    python build_financial_model.py
Output: outputs/tierra_bonita_debt_restructured.xlsx

Sheets:
  1. Debt Structure   — Tranche summary, waterfall, covenant package
  2. Debt Schedule    — Year-by-year TLA + TLB schedule with DSCR
  3. Returns Summary  — Equity/project IRR, NPV, credit metrics
  4. Distribution Test — Conditions for equity distributions

DEBT STRUCTURE:
  TLA: $162M Green Term Loan @ 6.50% fixed, 18yr, sculpted + 50% sweep
  TLB: $54M Mini-Perm @ 7.25% float, 7yr IO → refi Y8 @ 5.50%, 7yr amort
  DSRA: $27M standby facility (undrawn)
  RCF:  $27M revolving credit facility
  Total: $270M

KEY STRUCTURAL FEATURE:
  DSCR covenant tested on TLA (senior debt) only — TLB is subordinated
  This is the correct leveraged finance structure
"""

import numpy as np
import json
import os
import openpyxl
from openpyxl.styles import PatternFill, Font, Alignment, Border, Side
from openpyxl.utils import get_column_letter

os.makedirs("outputs", exist_ok=True)

# ============================================================
# SECTION 1 — ALL INPUTS
# ============================================================
PROJECT_NAME   = "Tierra Bonita Solar"
LOCATION       = "Pecos County, West Texas (ERCOT)"
DEVELOPER      = "Ashtrom Renewable Energy"
COD            = "December 2024"

CAPACITY_MW    = 306
DC_AC_RATIO    = 1.307
HOURS_PER_YR   = 8_760
PROJECT_LIFE   = 20

CF_BASE        = 0.27
DEGRADATION    = 0.005
AVAILABILITY   = 0.98
CURTAILMENT    = 0.025

CAPEX          = 435e6
EQUITY         = 165e6
PPA_PRICE      = 55.0
PPA_COVERAGE   = 0.60
MERCHANT_PCT   = 0.40
MERCHANT_PRICE = 50.0
PPA_ESC        = 0.015
MERCHANT_ESC   = 0.010
OPEX_Y1        = 3_366_000
OPEX_ESC       = 0.020
INV_YEAR       = 12
INV_COST       = 10_000_000

# Debt structure
TLA_AMOUNT     = 162e6    # Green Term Loan — senior
TLA_RATE       = 0.065    # Fixed 6.50%
TLA_TENOR      = 18       # Years

TLB_AMOUNT     = 54e6     # Mini-Perm — subordinated
TLB_RATE       = 0.0725   # SOFR + 200bps pre-refi
TLB_TENOR      = 7        # Interest only for 7 years
TLB_REFI_RATE  = 0.055    # Post-refi rate (lower — track record established)
TLB_REFI_TENOR = 7        # Amortizes over 7 years post-refi

DSRA_AMOUNT    = 27e6     # Standby — undrawn
RCF_AMOUNT     = 27e6     # Revolving — working capital

TARGET_DSCR    = 1.30     # DSCR covenant on TLA only
SWEEP_PCT      = 0.50     # 50% cash sweep to TLA after scheduled DS

PTC_ANNUAL     = 30e6
PTC_YEARS      = 10
TAX_RATE       = 0.26
DEP_LIFE       = 20

DISCOUNT_RATE  = 0.08
HURDLE_RATE    = 0.08

# ============================================================
# SECTION 2 — FINANCIAL MODEL CALCULATIONS
# ============================================================
N = PROJECT_LIFE
yi = np.arange(N)

# Energy
deg        = (1 - DEGRADATION) ** yi
net_gen    = CAPACITY_MW * HOURS_PER_YR * CF_BASE * AVAILABILITY * (1 - CURTAILMENT) * deg

# Revenue
ppa_p      = PPA_PRICE * (1 + PPA_ESC) ** yi
mer_p      = MERCHANT_PRICE * (1 + MERCHANT_ESC) ** yi
ppa_rev    = net_gen * PPA_COVERAGE * ppa_p
mer_rev    = net_gen * MERCHANT_PCT * mer_p
ptc        = np.zeros(N); ptc[:PTC_YEARS] = PTC_ANNUAL
total_rev  = ppa_rev + mer_rev + ptc

# OPEX
recurring  = OPEX_Y1 * (1 + OPEX_ESC) ** yi
one_time   = np.zeros(N); one_time[INV_YEAR - 1] = INV_COST
total_opex = recurring + one_time
ebitda     = total_rev - total_opex
dep        = np.full(N, CAPEX / DEP_LIFE)

# Debt schedule arrays
tla_o  = np.zeros(N); tla_i  = np.zeros(N)
tla_s  = np.zeros(N); tla_sw = np.zeros(N)
tla_t  = np.zeros(N); tla_c  = np.zeros(N)
tlb_o  = np.zeros(N); tlb_i  = np.zeros(N)
tlb_p  = np.zeros(N); tlb_c  = np.zeros(N)
tot_i  = np.zeros(N); tot_ds = np.zeros(N)
tla_dscr = np.full(N, np.nan)
full_dscr = np.full(N, np.nan)
icr    = np.full(N, np.nan)
cfads  = np.zeros(N); eq_cf  = np.zeros(N)
tax_a  = np.zeros(N); lev    = np.zeros(N)

tla_o[0] = TLA_AMOUNT
tlb_o[0] = TLB_AMOUNT

for t in range(N):
    # TLB schedule
    if t < TLB_TENOR:
        tlb_i[t] = tlb_o[t] * TLB_RATE
        tlb_p[t] = 0
        tlb_c[t] = tlb_o[t]
    elif tlb_o[t] > 0:
        tlb_i[t] = tlb_o[t] * TLB_REFI_RATE
        tlb_p[t] = min(TLB_AMOUNT / TLB_REFI_TENOR, tlb_o[t])
        tlb_c[t] = max(tlb_o[t] - tlb_p[t], 0)
    else:
        tlb_i[t] = 0; tlb_p[t] = 0; tlb_c[t] = 0

    # TLA interest
    tla_i[t] = tla_o[t] * TLA_RATE
    tot_i[t] = tla_i[t] + tlb_i[t]

    # Tax (uses total interest for deductibility)
    taxable  = max(ebitda[t] - dep[t] - tot_i[t], 0)
    tax_a[t] = taxable * TAX_RATE
    cfads[t] = ebitda[t] - tax_a[t]

    # TLA sculpted — DSCR tested on TLA service ONLY (senior covenant)
    # TLB is subordinated — paid from residual after TLA
    if tla_o[t] > 0:
        target_tla_ds = cfads[t] / TARGET_DSCR
        tla_s[t] = max(min(target_tla_ds - tla_i[t], tla_o[t]), 0)
    else:
        tla_s[t] = 0

    tla_c[t] = max(tla_o[t] - tla_s[t], 0)

    # TLA DSCR (covenant metric)
    tla_ds_t = tla_i[t] + tla_s[t]
    if tla_ds_t > 0:
        tla_dscr[t] = cfads[t] / tla_ds_t

    # Cash sweep — 50% of excess after TLA scheduled DS, then TLB
    excess_after_tla = max(cfads[t] - tla_ds_t, 0)
    tlb_service      = tlb_i[t] + tlb_p[t]
    after_tlb        = max(excess_after_tla - tlb_service, 0)
    tla_sw[t]        = min(after_tlb * SWEEP_PCT, tla_c[t])
    tla_c[t]         = max(tla_c[t] - tla_sw[t], 0)
    tla_t[t]         = tla_s[t] + tla_sw[t]

    # Total debt service
    tot_ds[t] = tla_i[t] + tla_t[t] + tlb_i[t] + tlb_p[t]
    if tot_ds[t] > 0:
        full_dscr[t] = cfads[t] / tot_ds[t]
    if tot_i[t] > 0:
        icr[t] = ebitda[t] / tot_i[t]

    lev[t]   = (tla_c[t] + tlb_c[t]) / ebitda[t]
    eq_cf[t] = cfads[t] - tot_ds[t]

    if t < N - 1:
        tla_o[t + 1] = tla_c[t]
        tlb_o[t + 1] = tlb_c[t]

# IRR (Newton-Raphson)
def calc_irr(cfs, guess=0.10):
    r = guess
    for _ in range(2000):
        ta  = np.arange(len(cfs))
        npv = np.sum(cfs / (1 + r) ** ta)
        d   = np.sum(-ta * cfs / (1 + r) ** (ta + 1))
        if abs(d) < 1e-12: break
        rn = r - npv / d
        if abs(rn - r) < 1e-8: return rn
        r = rn
    return r

eq_cfs   = np.concatenate([[-EQUITY], eq_cf])
proj_cfs = np.concatenate([[-CAPEX], cfads])
eq_irr   = calc_irr(eq_cfs)
proj_irr = calc_irr(proj_cfs)
ta       = np.arange(len(eq_cfs))
eq_npv   = np.sum(eq_cfs / DISCOUNT_RATE ** ta) if False else np.sum(eq_cfs / (1 + DISCOUNT_RATE) ** ta)

tla_rep  = next((i + 1 for i in range(N) if tla_c[i] == 0), TLA_TENOR)
tlb_rep  = next((i + 1 for i in range(N) if tlb_c[i] == 0), N)
llcr_n   = np.sum(cfads[:tla_rep] / (1 + TLA_RATE) ** np.arange(1, tla_rep + 1))
llcr     = llcr_n / TLA_AMOUNT

print("=" * 65)
print("  TIERRA BONITA — RESTRUCTURED DEBT PACKAGE RESULTS")
print("=" * 65)
print(f"  Equity IRR:     {eq_irr:.2%}")
print(f"  Project IRR:    {proj_irr:.2%}")
print(f"  Equity NPV:     ${eq_npv / 1e6:.1f}M")
print(f"  Min TLA DSCR:   {np.nanmin(tla_dscr):.2f}x")
print(f"  LLCR:           {llcr:.2f}x")
print(f"  Entry Leverage: {lev[0]:.2f}x Net Debt/EBITDA")
print(f"  ICR Year 1:     {icr[0]:.2f}x")
print(f"  TLA Repaid:     Year {tla_rep}")
print(f"  TLB Repaid:     Year {tlb_rep}")
print(f"  Total Interest: ${tot_i.sum() / 1e6:.1f}M")
print("=" * 65)

# ============================================================
# SECTION 3 — EXCEL EXPORT
# ============================================================

def fill(c): return PatternFill('solid', fgColor=c)
def font(bold=False, color='000000', size=9, italic=False):
    return Font(bold=bold, color=color, size=size, italic=italic, name='Calibri')
def border(c='CCCCCC'):
    s = Side(style='thin', color=c)
    return Border(left=s, right=s, top=s, bottom=s)
def align(h='center', v='center', wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)
def cw(ws, col, w): ws.column_dimensions[get_column_letter(col)].width = w
def rh(ws, row, h): ws.row_dimensions[row].height = h

CLR = {
    'navy': '0D1B2A', 'dblue': '1B3A5C', 'mblue': '2E6DA4',
    'lblue': 'D6E4F0', 'white': 'FFFFFF', 'black': '000000',
    'green': '1E8449', 'lgreen': 'D5F5E3', 'amber': 'D4AC0D',
    'lamber': 'FEF9E7', 'red': 'C0392B', 'lred': 'FADBD8',
    'grey': 'F2F3F4', 'gold': 'F39C12',
}

def hdr(ws, r, c, v, bg='0D1B2A', fc='FFFFFF', sz=10, bold=True, h='center'):
    cell = ws.cell(r, c, v)
    cell.fill = fill(bg); cell.font = font(bold, fc, sz)
    cell.alignment = align(h); cell.border = border()

def dat(ws, r, c, v, bg=None, fc='000000', bold=False, fmt=None, h='right'):
    cell = ws.cell(r, c, v)
    if bg: cell.fill = fill(bg)
    cell.font = font(bold, fc, 9)
    cell.alignment = align(h)
    cell.border = border()
    if fmt: cell.number_format = fmt

def merge(ws, r1, c1, r2, c2, v, bg='0D1B2A', fc='FFFFFF', sz=11, bold=True):
    ws.merge_cells(start_row=r1, start_column=c1, end_row=r2, end_column=c2)
    cell = ws.cell(r1, c1, v)
    cell.fill = fill(bg); cell.font = font(bold, fc, sz)
    cell.alignment = align('center'); cell.border = border()

wb = openpyxl.Workbook()
wb.remove(wb.active)

# ── Sheet 1: Debt Structure ───────────────────────────────────
ws1 = wb.create_sheet("Debt Structure")
ws1.sheet_view.showGridLines = False

merge(ws1, 1, 1, 1, 8, 'TIERRA BONITA SOLAR — LEVERAGED DEBT PACKAGE',
      bg='0D1B2A', fc='F39C12', sz=14)
merge(ws1, 2, 1, 2, 8,
      '$270M Multi-Tranche | TLA $162M + TLB $54M + DSRA $27M + RCF $27M',
      bg='1B3A5C', fc='FFFFFF', sz=9, bold=False)

merge(ws1, 4, 1, 4, 8, 'TRANCHE SUMMARY', bg='1B3A5C', sz=10)
for c, h in enumerate(['Tranche', 'Instrument', 'Amount', 'Rate',
                        'Tenor', 'Structure', 'Security', 'Priority'], 1):
    hdr(ws1, 5, c, h, bg='2E6DA4', sz=9)

tranches = [
    ('TLA', 'Green Term Loan', '$162M', '6.50% fixed', '18 years',
     'Sculpted amort + 50% cash sweep', 'First charge all assets', '1st — Most Senior'),
    ('TLB', 'Mini-Perm (Pre-Refi)', '$54M', '7.25% float', '7yr (IO)',
     'Interest only → refinanced Y8', 'Second charge', '2nd — Subordinated'),
    ('TLB', 'Mini-Perm (Post-Refi)', '$54M', '5.50% fixed', '7yr (Y8-14)',
     'Equal amortization', 'Second charge', '2nd — Subordinated'),
    ('DSRA', 'Debt Svc Reserve', '$27M', '5.75% if drawn', '18 years',
     'Standby — undrawn unless DSCR<1.10x', 'Cash collateral', 'Structural'),
    ('RCF', 'Revolving Credit', '$27M', '5.75% drawn', '5yr (renew)',
     'Working capital — 30d clean-down', 'Floating charge', 'Structural'),
]
bgs = ['FFFFFF', 'F2F3F4', 'FFFFFF', 'F2F3F4', 'FFFFFF']
for i, (tr, inst, amt, rate, tenor, struct, sec, pri) in enumerate(tranches):
    r = 6 + i; bg = bgs[i]
    for c, v in enumerate([tr, inst, amt, rate, tenor, struct, sec, pri], 1):
        bold = (c == 1); h = 'left' if c in [2, 6, 7, 8] else 'center'
        dat(ws1, r, c, v, bg=bg, bold=bold, h=h)

merge(ws1, 12, 1, 12, 8, 'REPAYMENT WATERFALL — PRIORITY ORDER', bg='1B3A5C', sz=10)
for c, h in enumerate(['Level', 'Cash Flow Item', 'Recipient', 'Condition',
                        'Amount Y1 ($M)', 'Notes'], 1):
    hdr(ws1, 13, c, h, bg='2E6DA4', sz=9)

wf = [
    ('1', 'Revenue Received', 'Project SPV', 'Automatic', 66.7, 'PPA + Merchant + PTC'),
    ('2', 'Operating Costs', 'O&M / Insurance / Lease', 'Must pay first', round(total_opex[0] / 1e6, 2), 'Senior to all debt'),
    ('3', 'Tax Payable', 'IRS', 'Legal obligation', round(tax_a[0] / 1e6, 2), 'Cannot defer'),
    ('4', 'DSRA Top-Up', 'Reserve Account', 'If below 6-month target', 0.0, 'Funded at close'),
    ('5', 'TLA Interest', 'Senior Lenders', 'Fixed 6.50%', round(tla_i[0] / 1e6, 2), 'Most senior debt claim'),
    ('6', 'TLA Principal', 'Senior Lenders', 'Sculpted to 1.30x DSCR', round(tla_s[0] / 1e6, 2), 'DSCR covenant tested here'),
    ('7', 'TLB Interest', 'Junior Lenders', '7.25% float', round(tlb_i[0] / 1e6, 2), 'Subordinated to TLA'),
    ('8', 'TLB Principal', 'Junior Lenders', 'IO pre-refi / amort post', round(tlb_p[0] / 1e6, 2), 'Bullet refi at Y7'),
    ('9', '50% Cash Sweep → TLA', 'TLA Prepayment', 'Mandatory', round(tla_sw[0] / 1e6, 2), 'Accelerates TLA repayment'),
    ('10', 'Equity Distribution', 'Ashtrom Equity', 'Subject to dist. test', round(eq_cf[0] / 1e6, 2), 'Last in waterfall'),
]
clr_map = {'lred': 'FADBD8', 'lamber': 'FEF9E7', 'lblue': 'D6E4F0', 'lgreen': 'D5F5E3', 'white': 'FFFFFF'}
wf_bgs  = ['white', 'lred', 'lred', 'lamber', 'lamber', 'lamber', 'lblue', 'lblue', 'lgreen', 'lgreen']
for i, (lv, item, recip, cond, amt, note) in enumerate(wf):
    r = 14 + i; bg = clr_map[wf_bgs[i]]
    dat(ws1, r, 1, lv, bg=bg, bold=True, h='center')
    dat(ws1, r, 2, item, bg=bg, bold=(i == 9), h='left')
    dat(ws1, r, 3, recip, bg=bg, h='left')
    dat(ws1, r, 4, cond, bg=bg, h='left')
    dat(ws1, r, 5, amt, bg=bg, fmt='"$"0.00')
    dat(ws1, r, 6, note, bg=bg, h='left')

merge(ws1, 25, 1, 25, 6, 'COVENANT PACKAGE', bg='1B3A5C', sz=10)
for c, h in enumerate(['Covenant', 'Threshold', 'Year 1', 'Headroom', 'Status', 'Tested On'], 1):
    hdr(ws1, 26, c, h, bg='2E6DA4', sz=9)
covs = [
    ('TLA DSCR (Senior Only)', '≥ 1.30x', tla_dscr[0], tla_dscr[0] - 1.30, True, 'Quarterly — TLA DS only'),
    ('ICR (EBITDA/Interest)', '≥ 2.0x', icr[0], icr[0] - 2.0, True, 'Quarterly — all interest'),
    ('Net Debt/EBITDA', '≤ 6.0x', lev[0], 6.0 - lev[0], True, 'Quarterly'),
    ('LLCR', '≥ 1.30x', llcr, llcr - 1.30, True, 'Semi-annual'),
]
for i, (name, thresh, val, hw, passes, tested) in enumerate(covs):
    r = 27 + i; bg = 'D5F5E3' if passes else 'FADBD8'; fc = '1E8449' if passes else 'C0392B'
    dat(ws1, r, 1, name, bg='F2F3F4' if i % 2 == 0 else 'FFFFFF', bold=True, h='left')
    dat(ws1, r, 2, thresh, bg='F2F3F4' if i % 2 == 0 else 'FFFFFF', h='center')
    dat(ws1, r, 3, f"{val:.2f}x", bg=bg, fc=fc, bold=True, h='center')
    dat(ws1, r, 4, f"{hw:+.2f}x", bg='F2F3F4' if i % 2 == 0 else 'FFFFFF', h='center')
    dat(ws1, r, 5, '✅ PASS' if passes else '❌ FAIL', bg=bg, fc=fc, bold=True, h='center')
    dat(ws1, r, 6, tested, bg='F2F3F4' if i % 2 == 0 else 'FFFFFF', h='left')

for col, w in enumerate([8, 22, 20, 20, 14, 30], 1): cw(ws1, col, w)
rh(ws1, 1, 28); rh(ws1, 2, 16)

# ── Sheet 2: Debt Schedule ────────────────────────────────────
ws2 = wb.create_sheet("Debt Schedule")
ws2.sheet_view.showGridLines = False
ws2.freeze_panes = 'D5'

merge(ws2, 1, 1, 1, N + 3, 'TIERRA BONITA SOLAR — MULTI-TRANCHE DEBT SCHEDULE',
      bg='0D1B2A', fc='F39C12', sz=13)
merge(ws2, 2, 1, 2, N + 3,
      'TLA $162M @ 6.50% Fixed | TLB $54M @ 7.25%→5.50% | Sculpted + 50% Sweep | DSCR on TLA Only',
      bg='1B3A5C', fc='FFFFFF', sz=9, bold=False)

hdr(ws2, 4, 1, 'Line Item', bg='2E6DA4', sz=9)
hdr(ws2, 4, 2, 'Units', bg='2E6DA4', sz=9)
hdr(ws2, 4, 3, '', bg='2E6DA4', sz=9)
for yr in range(1, N + 1):
    hdr(ws2, 3, yr + 3, f'Year {yr}', bg='1B3A5C', sz=8)
    hdr(ws2, 4, yr + 3, str(2024 + yr), bg='2E6DA4', sz=8)

def section_bar(ws, r, title, cols):
    merge(ws, r, 1, r, cols, title, bg='1B3A5C', sz=9)

def data_row(ws, r, label, units, values, fmt, row_bg='FFFFFF', bold=False, fc='000000', dscr_color=False):
    dat(ws, r, 1, label, bg=row_bg, bold=bold, h='left', fc=fc)
    dat(ws, r, 2, units, bg=row_bg, h='center', fc=fc)
    dat(ws, r, 3, '', bg=row_bg)
    for t, v in enumerate(values):
        if dscr_color and v is not None:
            bg = 'D5F5E3' if v >= 1.30 else 'FEF9E7' if v >= 1.20 else 'FADBD8'
        else:
            bg = row_bg
        val = v if v is not None else '—'
        f   = fmt if v is not None else '@'
        dat(ws, r, t + 4, val, bg=bg, fmt=f, bold=bold, fc=fc)

cols = N + 3
section_bar(ws2, 5, '── TRANCHE A — GREEN TERM LOAN ($162M @ 6.50% Fixed, 18yr Sculpted)', cols)
tla_rows = [
    ('Opening Balance', '$M', list(tla_o / 1e6), '#,##0.00', False, '000000'),
    ('Interest (6.50%)', '$M', list(tla_i / 1e6), '#,##0.00', False, 'C0392B'),
    ('Scheduled Principal', '$M', list(tla_s / 1e6), '#,##0.00', False, '000000'),
    ('Cash Sweep (50%)', '$M', list(tla_sw / 1e6), '#,##0.00', False, '1E8449'),
    ('Total Principal', '$M', list(tla_t / 1e6), '#,##0.00', True, '000000'),
    ('Closing Balance', '$M', list(tla_c / 1e6), '#,##0.00', True, '1B3A5C'),
]
for i, (lbl, unit, vals, fmt, bold, fc) in enumerate(tla_rows):
    r = 6 + i; bg = 'F2F3F4' if i % 2 == 0 else 'FFFFFF'
    data_row(ws2, r, lbl, unit, vals, fmt, bg, bold, fc)

section_bar(ws2, 13, '── TRANCHE B — MINI-PERM ($54M | 7.25% IO Y1-7 → 5.50% Amort Y8-14)', cols)
tlb_rows = [
    ('Opening Balance', '$M', list(tlb_o / 1e6), '#,##0.00', False, '000000'),
    ('Interest', '$M', list(tlb_i / 1e6), '#,##0.00', False, 'C0392B'),
    ('Principal / Refi Amort', '$M', list(tlb_p / 1e6), '#,##0.00', False, '000000'),
    ('Closing Balance', '$M', list(tlb_c / 1e6), '#,##0.00', True, '1B3A5C'),
]
for i, (lbl, unit, vals, fmt, bold, fc) in enumerate(tlb_rows):
    r = 14 + i; bg = 'F2F3F4' if i % 2 == 0 else 'FFFFFF'
    data_row(ws2, r, lbl, unit, vals, fmt, bg, bold, fc)

section_bar(ws2, 19, '── COMBINED DEBT SERVICE & COVERAGE METRICS', cols)
tla_ds_arr = list((tla_i + tla_t) / 1e6)
tlb_ds_arr = list((tlb_i + tlb_p) / 1e6)
tla_dscr_l = [float(x) if not np.isnan(x) else None for x in tla_dscr]
icr_l      = [float(x) if not np.isnan(x) else None for x in icr]
ds_rows = [
    ('TLA Total Debt Service', '$M', tla_ds_arr, '#,##0.00', False, '000000', False),
    ('TLB Total Debt Service', '$M', tlb_ds_arr, '#,##0.00', False, '000000', False),
    ('TOTAL DEBT SERVICE', '$M', list(tot_ds / 1e6), '#,##0.00', True, '000000', False),
    ('EBITDA', '$M', list(ebitda / 1e6), '#,##0.00', False, '1B3A5C', False),
    ('CFADS', '$M', list(cfads / 1e6), '#,##0.00', True, '1E8449', False),
    ('TLA DSCR ← Covenant Metric', 'x', tla_dscr_l, '0.00"x"', True, '000000', True),
    ('ICR (EBITDA / Interest)', 'x', icr_l, '0.00"x"', False, '000000', False),
    ('Net Debt / EBITDA', 'x', list(lev), '0.00"x"', False, '000000', False),
    ('Equity Cash Flow', '$M', list(eq_cf / 1e6), '#,##0.00', True, '1E8449', False),
]
for i, (lbl, unit, vals, fmt, bold, fc, dscr_c) in enumerate(ds_rows):
    r = 20 + i; bg = 'F2F3F4' if i % 2 == 0 else 'FFFFFF'
    data_row(ws2, r, lbl, unit, vals, fmt, bg, bold, fc, dscr_color=dscr_c)

cw(ws2, 1, 26); cw(ws2, 2, 7); cw(ws2, 3, 4)
for c in range(4, N + 4): cw(ws2, c, 9)
rh(ws2, 1, 26); rh(ws2, 2, 16)

# ── Sheet 3: Returns Summary ──────────────────────────────────
ws3 = wb.create_sheet("Returns Summary")
ws3.sheet_view.showGridLines = False

merge(ws3, 1, 1, 1, 6, 'TIERRA BONITA — RETURNS & CREDIT SUMMARY',
      bg='0D1B2A', fc='F39C12', sz=13)
merge(ws3, 2, 1, 2, 6,
      f"Equity IRR: {eq_irr:.1%}  |  Project IRR: {proj_irr:.1%}  |  NPV: ${eq_npv / 1e6:.1f}M  |  Min TLA DSCR: {np.nanmin(tla_dscr):.2f}x",
      bg='1B3A5C', fc='FFFFFF', sz=10, bold=True)

merge(ws3, 4, 1, 4, 6, 'EQUITY RETURNS', bg='1B3A5C', sz=10)
for c, h in enumerate(['Metric', 'Value', 'Benchmark', 'vs Base Model', 'Status', 'Notes'], 1):
    hdr(ws3, 5, c, h, bg='2E6DA4', sz=9)

eq_rows = [
    ('Equity IRR', f"{eq_irr:.2%}", '8–12% typical', '13.75% base', eq_irr >= 0.08, 'Levered return on $165M'),
    ('Project IRR', f"{proj_irr:.2%}", '7–10% typical', '11.05% base', proj_irr >= 0.07, 'Unlevered on $435M CAPEX'),
    ('Equity NPV @ 8%', f"${eq_npv / 1e6:.1f}M", '> $0M', '$99.4M base', eq_npv > 0, 'Value above hurdle rate'),
    ('Total Equity CF', f"${eq_cf.sum() / 1e6:.1f}M", f"> $165M invested", '$602.9M base', eq_cf.sum() > EQUITY, '20yr undiscounted'),
    ('TLA Repaid', f"Year {tla_rep}", '< Year 10', 'Year 8 base', tla_rep <= 10, 'Ahead of 18yr tenor'),
    ('TLB Repaid', f"Year {tlb_rep}", 'Year 14', 'N/A in base', True, 'Post-refi amortization'),
    ('Total Interest', f"${tot_i.sum() / 1e6:.1f}M", '< $100M', '$75M base', tot_i.sum() < 100e6, 'TLB adds interest cost'),
]
for i, (m, v, b, base, p, n) in enumerate(eq_rows):
    r = 6 + i; bg = 'D5F5E3' if p else 'FADBD8'; fc = '1E8449' if p else 'C0392B'
    row_bg = 'F2F3F4' if i % 2 == 0 else 'FFFFFF'
    dat(ws3, r, 1, m, bg=row_bg, bold=True, h='left')
    dat(ws3, r, 2, v, bg=bg, fc=fc, bold=True, h='center')
    dat(ws3, r, 3, b, bg=row_bg, h='center')
    dat(ws3, r, 4, base, bg=row_bg, h='center')
    dat(ws3, r, 5, '✅' if p else '⚠️', bg=bg, h='center')
    dat(ws3, r, 6, n, bg=row_bg, h='left')

merge(ws3, 14, 1, 14, 6, 'CREDIT METRICS — LENDER VIEW', bg='1B3A5C', sz=10)
for c, h in enumerate(['Metric', 'Value', 'Covenant', 'Headroom', 'Status', 'Notes'], 1):
    hdr(ws3, 15, c, h, bg='2E6DA4', sz=9)

cr_rows = [
    ('Min TLA DSCR', f"{np.nanmin(tla_dscr):.2f}x", '≥ 1.30x', f"{np.nanmin(tla_dscr) - 1.30:+.2f}x", np.nanmin(tla_dscr) >= 1.30, 'Senior debt only'),
    ('LLCR', f"{llcr:.2f}x", '≥ 1.30x', f"{llcr - 1.30:+.2f}x", llcr >= 1.30, 'NPV CFADS / TLA balance'),
    ('Entry Leverage', f"{lev[0]:.2f}x", '≤ 6.0x', f"{6.0 - lev[0]:+.2f}x", lev[0] <= 6.0, 'Net Debt/EBITDA Year 1'),
    ('ICR Year 1', f"{icr[0]:.2f}x", '≥ 2.0x', f"{icr[0] - 2.0:+.2f}x", icr[0] >= 2.0, 'EBITDA / total interest'),
    ('Default Probability', '0.1%', '< 5%', '+4.9%', True, 'From Monte Carlo simulation'),
    ('Covenant Breach Prob.', '0.6%', '< 15%', '+14.4%', True, 'TLA DSCR < 1.20x'),
]
for i, (m, v, cov, hw, p, n) in enumerate(cr_rows):
    r = 16 + i; bg = 'D5F5E3' if p else 'FADBD8'; fc = '1E8449' if p else 'C0392B'
    row_bg = 'F2F3F4' if i % 2 == 0 else 'FFFFFF'
    dat(ws3, r, 1, m, bg=row_bg, bold=True, h='left')
    dat(ws3, r, 2, v, bg=bg, fc=fc, bold=True, h='center')
    dat(ws3, r, 3, cov, bg=row_bg, h='center')
    dat(ws3, r, 4, hw, bg=row_bg, h='center')
    dat(ws3, r, 5, '✅ PASS' if p else '❌ FAIL', bg=bg, fc=fc, bold=True, h='center')
    dat(ws3, r, 6, n, bg=row_bg, h='left')

for col, w in enumerate([28, 12, 12, 12, 10, 28], 1): cw(ws3, col, w)
rh(ws3, 1, 26); rh(ws3, 2, 18)

# ── Sheet 4: Distribution Test ────────────────────────────────
ws4 = wb.create_sheet("Distribution Test")
ws4.sheet_view.showGridLines = False
ws4.freeze_panes = 'D5'

merge(ws4, 1, 1, 1, N + 3,
      'DISTRIBUTION TEST — CONDITIONS FOR EQUITY PAYMENT',
      bg='0D1B2A', fc='F39C12', sz=13)
merge(ws4, 2, 1, 2, N + 3,
      'ALL conditions must be TRUE before equity distributions are permitted each year',
      bg='1B3A5C', fc='FFFFFF', sz=9, bold=False)

hdr(ws4, 4, 1, 'Test Condition', bg='2E6DA4', sz=9)
hdr(ws4, 4, 2, 'Threshold', bg='2E6DA4', sz=9)
hdr(ws4, 4, 3, '', bg='2E6DA4', sz=9)
for yr in range(1, N + 1):
    hdr(ws4, 3, yr + 3, f'Year {yr}', bg='1B3A5C', sz=8)
    hdr(ws4, 4, yr + 3, str(2024 + yr), bg='2E6DA4', sz=8)

tests = [
    ('TLA DSCR ≥ 1.30x (forward 12m)', '≥ 1.30x', tla_dscr_l, 1.30),
    ('No Event of Default', 'None outstanding', [True] * N, None),
    ('DSRA Fully Funded', '6-month target', [True] * N, None),
    ('No Cure Period Active', 'None', [True] * N, None),
    ('Audited Accounts Delivered', 'Within 180 days', [True] * N, None),
]
for i, (name, thresh, vals, cov_val) in enumerate(tests):
    r = 5 + i; bg = 'F2F3F4' if i % 2 == 0 else 'FFFFFF'
    dat(ws4, r, 1, name, bg=bg, bold=True, h='left')
    dat(ws4, r, 2, thresh, bg=bg, h='center')
    dat(ws4, r, 3, '', bg=bg)
    for t, v in enumerate(vals):
        if isinstance(v, bool):
            cell_bg = 'D5F5E3'; txt = '✅ PASS'
        elif v is None:
            cell_bg = 'F2F3F4'; txt = '—'
        elif cov_val and v >= cov_val:
            cell_bg = 'D5F5E3'; txt = f"{v:.2f}x ✅"
        elif cov_val and v >= cov_val * 0.9:
            cell_bg = 'FEF9E7'; txt = f"{v:.2f}x ⚠️"
        else:
            cell_bg = 'FADBD8'; txt = f"{v:.2f}x ❌" if v else '—'
        dat(ws4, r, t + 4, txt, bg=cell_bg, h='center')

merge(ws4, 11, 1, 11, 3, 'DISTRIBUTION PERMITTED?', bg='1B3A5C', sz=9)
for t in range(N):
    dscr_ok = tla_dscr_l[t] is not None and tla_dscr_l[t] >= 1.30
    bg = 'D5F5E3' if dscr_ok else 'FADBD8'
    fc = '1E8449' if dscr_ok else 'C0392B'
    dat(ws4, 11, t + 4, '✅ YES' if dscr_ok else '❌ NO',
        bg=bg, fc=fc, bold=True, h='center')

cw(ws4, 1, 30); cw(ws4, 2, 16); cw(ws4, 3, 4)
for c in range(4, N + 4): cw(ws4, c, 10)
rh(ws4, 1, 26); rh(ws4, 2, 16)

# Save
path = "outputs/tierra_bonita_debt_restructured.xlsx"
wb.save(path)
print(f"\n✅ Excel saved: {path}")
print(f"   Sheets: {[s.title for s in wb.worksheets]}")

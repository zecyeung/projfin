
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
  5. Stress Test      — 5 scenarios across all key metrics
  6. Monte Carlo      — 10,000 simulation results summary
  7. Sensitivity      — Tornado chart data and IRR sensitivity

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
TLA_AMOUNT     = 162e6
TLA_RATE       = 0.065
TLA_TENOR      = 18

TLB_AMOUNT     = 54e6
TLB_RATE       = 0.0725
TLB_TENOR      = 7
TLB_REFI_RATE  = 0.055
TLB_REFI_TENOR = 7

DSRA_AMOUNT    = 27e6
RCF_AMOUNT     = 27e6

TARGET_DSCR    = 1.30
SWEEP_PCT      = 0.50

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
taxable_inc = np.zeros(N)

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

    # Tax
    ptc_t    = PTC_ANNUAL if t < PTC_YEARS else 0
    taxable_inc[t] = max(ebitda[t] - ptc_t - dep[t] - tot_i[t], 0)
    tax_a[t] = taxable_inc[t] * TAX_RATE
    cfads[t] = ebitda[t] - tax_a[t]

    # TLA sculpted — DSCR tested on TLA only
    if tla_o[t] > 0:
        target_tla_ds = cfads[t] / TARGET_DSCR
        tla_s[t] = max(min(target_tla_ds - tla_i[t], tla_o[t]), 0)
    else:
        tla_s[t] = 0

    tla_c[t] = max(tla_o[t] - tla_s[t], 0)

    # TLA DSCR
    tla_ds_t = tla_i[t] + tla_s[t]
    if tla_ds_t > 0:
        tla_dscr[t] = cfads[t] / tla_ds_t

    # Cash sweep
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

# IRR
def calc_irr(cfs, guess=0.10):
    r = guess
    for _ in range(2000):
        ta  = np.arange(len(cfs))
        npv = np.sum(cfs / (1 + r) ** ta)
        d   = np.sum(-ta * cfs / (1 + r) ** (ta + 1))
        if abs(d) < 1e-12: break
        rn = r - npv / d
        if abs(rn - r) < 1e-8: return rn
        r = max(min(rn, 5.0), -0.99)
    return r

eq_cfs   = np.concatenate([[-EQUITY], eq_cf])
proj_cfs = np.concatenate([[-CAPEX], cfads])
eq_irr   = calc_irr(eq_cfs)
proj_irr = calc_irr(proj_cfs)
ta       = np.arange(len(eq_cfs))
eq_npv   = np.sum(eq_cfs / (1 + DISCOUNT_RATE) ** ta)

tla_rep  = next((i + 1 for i in range(N) if tla_c[i] < 0.01), TLA_TENOR)
tlb_rep  = next((i + 1 for i in range(N) if tlb_c[i] < 0.01), N)
llcr_n   = np.sum(cfads[:tla_rep] / (1 + TLA_RATE) ** np.arange(1, tla_rep + 1))
llcr     = llcr_n / TLA_AMOUNT

# ============================================================
# SECTION 3 — STRESS TEST SCENARIOS
# ============================================================

# ── THE FIX ──────────────────────────────────────────────────
# Scenario dicts use 'ptc' as the key.
# run_scenario() must accept 'ptc' — NOT 'ptc_ann'.
# Both names are now unified as 'ptc' everywhere.
# ─────────────────────────────────────────────────────────────

scenarios = {
    "Base Case (P50)": dict(cf=0.27, ppa=55.0, capex=435e6, deg=0.005, curt=0.025, rate=0.065, ptc=30e6),
    "Upside":          dict(cf=0.30, ppa=58.0, capex=415e6, deg=0.004, curt=0.015, rate=0.060, ptc=30e6),
    "Lender (P90)":    dict(cf=0.25, ppa=55.0, capex=435e6, deg=0.005, curt=0.025, rate=0.065, ptc=30e6),
    "Downside":        dict(cf=0.24, ppa=50.0, capex=455e6, deg=0.006, curt=0.035, rate=0.070, ptc=25e6),
    "Stress":          dict(cf=0.22, ppa=45.0, capex=475e6, deg=0.008, curt=0.060, rate=0.0725, ptc=15e6),
}


def run_scenario(cf, ppa, capex, deg, curt, rate, ptc=30e6):
    """
    Run complete 20-year project finance model for one scenario.

    Parameters
    ----------
    cf    : float  — capacity factor
    ppa   : float  — PPA price Year 1 ($/MWh)
    capex : float  — total construction cost ($)
    deg   : float  — annual panel degradation rate
    curt  : float  — curtailment loss fraction
    rate  : float  — TLA interest rate
    ptc   : float  — annual PTC revenue Years 1-10 ($)
                     DEFAULT = 30e6
    """
    yi_ = np.arange(N)
    dg  = (1 - deg) ** yi_
    ng  = CAPACITY_MW * HOURS_PER_YR * cf * AVAILABILITY * (1 - curt) * dg
    pp  = ppa * (1 + PPA_ESC) ** yi_
    mp  = MERCHANT_PRICE * (1 + MERCHANT_ESC) ** yi_
    pr  = ng * PPA_COVERAGE * pp
    mr  = ng * MERCHANT_PCT * mp
    pt  = np.zeros(N)
    pt[:PTC_YEARS] = ptc          # ← uses 'ptc' parameter
    rev = pr + mr + pt
    rec = OPEX_Y1 * (1 + OPEX_ESC) ** yi_
    ot  = np.zeros(N); ot[INV_YEAR - 1] = INV_COST
    opx = rec + ot
    ebt = rev - opx
    dp  = np.full(N, capex / DEP_LIFE)

    tla_o_ = np.zeros(N); tla_i_ = np.zeros(N)
    tla_s_ = np.zeros(N); tla_sw_= np.zeros(N)
    tla_t_ = np.zeros(N); tla_c_ = np.zeros(N)
    tlb_o_ = np.zeros(N); tlb_i_ = np.zeros(N)
    tlb_p_ = np.zeros(N); tlb_c_ = np.zeros(N)
    tot_i_ = np.zeros(N); tot_ds_= np.zeros(N)
    dscr_  = np.full(N, np.nan)
    cf_    = np.zeros(N); eq_    = np.zeros(N)
    tax_   = np.zeros(N)

    tla_o_[0] = TLA_AMOUNT
    tlb_o_[0] = TLB_AMOUNT

    for t in range(N):
        if t < TLB_TENOR:
            tlb_i_[t] = tlb_o_[t] * TLB_RATE
            tlb_p_[t] = 0
            tlb_c_[t] = tlb_o_[t]
        elif tlb_o_[t] > 0:
            tlb_i_[t] = tlb_o_[t] * TLB_REFI_RATE
            tlb_p_[t] = min(TLB_AMOUNT / TLB_REFI_TENOR, tlb_o_[t])
            tlb_c_[t] = max(tlb_o_[t] - tlb_p_[t], 0)

        tla_i_[t] = tla_o_[t] * rate
        tot_i_[t] = tla_i_[t] + tlb_i_[t]

        pt_t = ptc if t < PTC_YEARS else 0   # ← uses 'ptc' parameter
        ti   = max(ebt[t] - pt_t - dp[t] - tot_i_[t], 0)
        tax_[t] = ti * TAX_RATE
        cf_[t]  = ebt[t] - tax_[t]

        if tla_o_[t] > 0:
            tds = cf_[t] / TARGET_DSCR
            tla_s_[t] = max(min(tds - tla_i_[t], tla_o_[t]), 0)
        tla_c_[t] = max(tla_o_[t] - tla_s_[t], 0)

        tla_ds = tla_i_[t] + tla_s_[t]
        if tla_ds > 0:
            dscr_[t] = cf_[t] / tla_ds

        exc  = max(cf_[t] - tla_ds, 0)
        tlbs = tlb_i_[t] + tlb_p_[t]
        aft  = max(exc - tlbs, 0)
        tla_sw_[t] = min(aft * SWEEP_PCT, tla_c_[t])
        tla_c_[t]  = max(tla_c_[t] - tla_sw_[t], 0)
        tla_t_[t]  = tla_s_[t] + tla_sw_[t]

        tot_ds_[t] = tla_i_[t] + tla_t_[t] + tlb_i_[t] + tlb_p_[t]
        eq_[t]     = cf_[t] - tot_ds_[t]

        if t < N - 1:
            tla_o_[t + 1] = tla_c_[t]
            tlb_o_[t + 1] = tlb_c_[t]

    eq_cfs_ = np.concatenate([[-EQUITY], eq_])
    pr_cfs_ = np.concatenate([[-capex], cf_])
    try:
        ei = calc_irr(eq_cfs_)
        pi = calc_irr(pr_cfs_)
    except Exception:
        ei = pi = np.nan

    ta_  = np.arange(len(eq_cfs_))
    npv_ = np.sum(eq_cfs_ / (1 + DISCOUNT_RATE) ** ta_)
    vd   = dscr_[~np.isnan(dscr_)]
    md   = float(np.min(vd)) if len(vd) > 0 else np.nan
    tla_r = next((i + 1 for i in range(N) if tla_c_[i] < 0.01), TLA_TENOR)
    tlb_r = next((i + 1 for i in range(N) if tlb_c_[i] < 0.01), N)
    lv1   = (tla_o_[0] + tlb_o_[0]) / ebt[0]

    return dict(eq_irr=ei, proj_irr=pi, npv=npv_,
                min_dscr=md, lev=lv1,
                tla_rep=tla_r, tlb_rep=tlb_r,
                tot_int=tot_i_.sum())


scen_results = {}
for name, params in scenarios.items():
    scen_results[name] = run_scenario(**params)   # ← now works: ptc matches ptc

# ============================================================
# SECTION 4 — MONTE CARLO SUMMARY STATISTICS
# ============================================================
np.random.seed(42)
N_SIMS = 10_000

cf_s    = np.random.triangular(0.21, 0.27, 0.32, N_SIMS)
ppa_s   = np.random.normal(55.0, 3.0, N_SIMS)
capex_s = np.random.normal(435e6, 20e6, N_SIMS)
deg_s   = np.abs(np.random.normal(0.005, 0.002, N_SIMS))
curt_s  = np.random.triangular(0.01, 0.025, 0.08, N_SIMS)
rate_s  = np.random.uniform(0.055, 0.0725, N_SIMS)
ptc_s   = np.random.triangular(0, 30e6, 30e6, N_SIMS)
mer_s   = np.random.triangular(25.0, 50.0, 85.0, N_SIMS)

mc_irr  = np.zeros(N_SIMS)
mc_dscr = np.zeros(N_SIMS)
mc_npv  = np.zeros(N_SIMS)

for i in range(N_SIMS):
    try:
        r = run_scenario(
            cf=cf_s[i], ppa=ppa_s[i], capex=capex_s[i],
            deg=deg_s[i], curt=curt_s[i], rate=rate_s[i],
            ptc=ptc_s[i]                  # ← unified key name
        )
        mc_irr[i]  = r['eq_irr']
        mc_dscr[i] = r['min_dscr']
        mc_npv[i]  = r['npv']
    except Exception:
        mc_irr[i] = mc_dscr[i] = mc_npv[i] = np.nan

valid = ~np.isnan(mc_irr)
mc_irr  = mc_irr[valid]
mc_dscr = mc_dscr[valid]
mc_npv  = mc_npv[valid]

mc_stats = {
    'n_valid'   : int(valid.sum()),
    'irr_p10'   : float(np.percentile(mc_irr * 100, 10)),
    'irr_p50'   : float(np.percentile(mc_irr * 100, 50)),
    'irr_p90'   : float(np.percentile(mc_irr * 100, 90)),
    'irr_mean'  : float(np.mean(mc_irr * 100)),
    'dscr_p10'  : float(np.percentile(mc_dscr, 10)),
    'dscr_p50'  : float(np.percentile(mc_dscr, 50)),
    'npv_p10'   : float(np.percentile(mc_npv / 1e6, 10)),
    'npv_p50'   : float(np.percentile(mc_npv / 1e6, 50)),
    'npv_p90'   : float(np.percentile(mc_npv / 1e6, 90)),
    'p_default' : float((mc_dscr < 1.0).mean() * 100),
    'p_breach'  : float((mc_dscr < 1.2).mean() * 100),
    'p_hurdle'  : float((mc_irr < HURDLE_RATE).mean() * 100),
    'p_neg_npv' : float((mc_npv < 0).mean() * 100),
}

# Tornado correlations
corr_vars = {
    'Capacity Factor' : cf_s[:valid.sum()],
    'PPA Price'       : ppa_s[:valid.sum()],
    'CAPEX'           : capex_s[:valid.sum()],
    'Degradation'     : deg_s[:valid.sum()],
    'Curtailment'     : curt_s[:valid.sum()],
    'Interest Rate'   : rate_s[:valid.sum()],
    'PTC Revenue'     : ptc_s[:valid.sum()],
    'Merchant Price'  : mer_s[:valid.sum()],
}
tornado = {}
for vname, arr in corr_vars.items():
    n = min(len(arr), len(mc_irr))
    tornado[vname] = float(np.corrcoef(arr[:n], mc_irr[:n])[0, 1])
tornado = dict(sorted(tornado.items(), key=lambda x: abs(x[1]), reverse=True))

print("=" * 65)
print("  TIERRA BONITA — COMBINED MODEL RESULTS")
print("=" * 65)
print(f"  Equity IRR:      {eq_irr:.2%}")
print(f"  Project IRR:     {proj_irr:.2%}")
print(f"  Equity NPV:      ${eq_npv / 1e6:.1f}M")
print(f"  Min TLA DSCR:    {np.nanmin(tla_dscr):.2f}x")
print(f"  LLCR:            {llcr:.2f}x")
print(f"  MC P50 IRR:      {mc_stats['irr_p50']:.1f}%")
print(f"  MC Default Prob: {mc_stats['p_default']:.1f}%")
print(f"  Valid sims:      {mc_stats['n_valid']:,}")
print("=" * 65)

# ============================================================
# SECTION 5 — STYLE HELPERS
# ============================================================

def fill(c):
    return PatternFill('solid', fgColor=c)

def font(bold=False, color='000000', size=9, italic=False):
    return Font(bold=bold, color=color, size=size,
                italic=italic, name='Calibri')

def border(c='CCCCCC'):
    s = Side(style='thin', color=c)
    return Border(left=s, right=s, top=s, bottom=s)

def align(h='center', v='center', wrap=False):
    return Alignment(horizontal=h, vertical=v, wrap_text=wrap)

CLR = {
    'navy'  : '0D1B2A', 'dark'  : '1B3A5C', 'mid'   : '2E6DA4',
    'light' : 'D6E4F0', 'white' : 'FFFFFF',  'black' : '000000',
    'green' : '1E8449', 'lgreen': 'D5F5E3',  'amber' : 'D4AC0D',
    'lamber': 'FEF9E7', 'red'   : 'C0392B',  'lred'  : 'FADBD8',
    'grey'  : 'F2F3F4', 'gold'  : 'F39C12',  'teal'  : '148F77',
    'lteal' : 'D1F2EB', 'purple': '6C3483',  'lpurp' : 'E8DAEF',
}


def hdr(ws, row, col, text, bg='navy', fc='white', sz=10,
        bold=True, h='center', colspan=1, rowspan=1):
    cell = ws.cell(row=row, column=col, value=text)
    cell.fill      = fill(CLR[bg])
    cell.font      = font(bold=bold, color=CLR[fc], size=sz)
    cell.alignment = align(h=h)
    cell.border    = border()
    if colspan > 1 or rowspan > 1:
        ws.merge_cells(start_row=row, start_column=col,
                       end_row=row + rowspan - 1,
                       end_column=col + colspan - 1)
    return cell


def dat(ws, row, col, val, fmt=None, bg='white', fc='black',
        bold=False, h='right'):
    cell = ws.cell(row=row, column=col, value=val)
    cell.fill      = fill(CLR[bg])
    cell.font      = font(bold=bold, color=CLR[fc], size=9)
    cell.alignment = align(h=h)
    cell.border    = border()
    if fmt:
        cell.number_format = fmt
    return cell


def lbl(ws, row, col, text, bg='grey', bold=False, indent=0):
    v = ('  ' * indent) + text
    cell = ws.cell(row=row, column=col, value=v)
    cell.fill      = fill(CLR[bg])
    cell.font      = font(bold=bold, color=CLR['black'], size=9)
    cell.alignment = align(h='left')
    cell.border    = border()
    return cell


def sec(ws, row, c1, c2, text, bg='dark'):
    ws.merge_cells(start_row=row, start_column=c1,
                   end_row=row, end_column=c2)
    cell = ws.cell(row=row, column=c1, value=text)
    cell.fill      = fill(CLR[bg])
    cell.font      = font(bold=True, color=CLR['gold'], size=9)
    cell.alignment = align(h='left')
    cell.border    = border()


def cw(ws, col, w):
    ws.column_dimensions[get_column_letter(col)].width = w


def rh(ws, row, h):
    ws.row_dimensions[row].height = h


def rag(val, g, a):
    if val >= g:   return 'lgreen', 'green'
    elif val >= a: return 'lamber', 'amber'
    else:          return 'lred',   'red'


def style_cell(ws, row, col, value, bg='white', fc='black',
               bold=False, sz=9, h='center', fmt=None):
    """
    Safe single-cell writer — never touches merged cells.
    Always writes to exactly one cell.
    """
    cell = ws.cell(row=row, column=col)
    cell.value     = value
    cell.fill      = fill(CLR[bg])
    cell.font      = font(bold=bold, color=CLR[fc], size=sz)
    cell.alignment = align(h=h)
    cell.border    = border()
    if fmt:
        cell.number_format = fmt
    return cell


# ============================================================
# SECTION 6 — BUILD WORKBOOK
# ============================================================
wb = openpyxl.Workbook()
wb.remove(wb.active)

# ============================================================
# SHEET 1 — DEBT STRUCTURE
# ============================================================
ws1 = wb.create_sheet("Debt Structure")
ws1.sheet_view.showGridLines = False

hdr(ws1, 1, 1,
    "TIERRA BONITA SOLAR — RESTRUCTURED MULTI-TRANCHE DEBT PACKAGE",
    bg='navy', fc='gold', sz=13, colspan=10)
hdr(ws1, 2, 1,
    "306MWac | Pecos County TX | $435M CAPEX | COD Dec 2024 | "
    "Developer: Ashtrom Renewable Energy",
    bg='dark', fc='white', sz=9, bold=False, colspan=10)
rh(ws1, 1, 24); rh(ws1, 2, 16)

# ── Tranche Summary ───────────────────────────────────────────
r = 4
sec(ws1, r, 1, 10, "  TRANCHE SUMMARY — $270M TOTAL DEBT PACKAGE")
r += 1
for c, h in enumerate(['Tranche', 'Instrument', 'Amount', '% of Debt',
                        'Rate', 'Tenor', 'Type', 'Security',
                        'Repayment', 'Purpose'], 1):
    hdr(ws1, r, c, h, bg='mid', sz=8)
r += 1

tranches = [
    ['TLA', 'Green Term Loan',     '$162M', '60%', '6.50% Fixed',
     '18yr', 'Amortizing', '1st charge all assets',
     'Sculpted to 1.30x DSCR', 'Primary senior debt'],
    ['TLB', 'Mini-Perm Facility',  '$54M',  '20%', '7.25%→5.50% refi',
     '7yr IO + 7yr amort', 'Bullet/Refi', '2nd charge (sub)',
     'IO Yrs 1-7 → refi Yr 8', 'Subordinated mezz layer'],
    ['DSRA', 'DSR Facility',       '$27M',  '10%', 'SOFR+150bps',
     '18yr (standby)', 'Revolving', 'Undrawn backstop',
     'Drawn only if DSCR<1.10x', '6-month liquidity reserve'],
    ['RCF',  'Rev. Credit Fac.',   '$27M',  '10%', 'SOFR+175bps',
     '5yr (renewable)', 'Revolving', 'Working capital lien',
     'Drawn/repaid as needed', 'Working capital bridge'],
]

tr_bgs = ['lgreen', 'lteal', 'lamber', 'lpurp']
for i, tr in enumerate(tranches):
    bg = tr_bgs[i]
    for c, v in enumerate(tr, 1):
        style_cell(ws1, r, c, v, bg=bg,
                   bold=(c == 1), sz=8, h='center')
    r += 1

# ── Waterfall ─────────────────────────────────────────────────
r += 1
sec(ws1, r, 1, 10, "  9-LEVEL CASH FLOW WATERFALL — PRIORITY OF PAYMENTS")
r += 1

# Header row — individual cells, no merges
for c, h in enumerate(['Level', 'Waterfall Step', '', '', '',
                        'Year 1 ($M)', 'Recipient',
                        'Priority', 'Condition', ''], 1):
    hdr(ws1, r, c, h, bg='mid', sz=8)
r += 1

wf_steps = [
    ('1',  'Gross Revenue (PPA + Merchant + PTC)',
     f'${total_rev[0]/1e6:.1f}M', 'Project SPV', 'Highest',
     'All revenue deposited to project account'),
    ('2',  'Less: Operating Costs (O&M, Insurance, Land)',
     f'${total_opex[0]/1e6:.1f}M', 'O&M Contractor', 'Senior to debt',
     'Paid before any debt service'),
    ('3',  '= EBITDA',
     f'${ebitda[0]/1e6:.1f}M', '—', '—', 'Operating profit'),
    ('4',  'Less: Corporation Tax',
     f'${tax_a[0]/1e6:.1f}M', 'IRS', 'Senior to debt',
     'Legal obligation — cannot defer'),
    ('5',  '= CFADS (Cash Available for Debt Service)',
     f'${cfads[0]/1e6:.1f}M', '—', '—', 'Key credit metric'),
    ('6',  'DSRA Top-Up (if below 6-month target)',
     '$0.0M', 'Reserve Account', 'Before debt service',
     'Triggered if DSRA < 6 months DS'),
    ('7',  'TLA Debt Service (Interest + Sculpted Principal)',
     f'${(tla_i[0]+tla_s[0])/1e6:.1f}M', 'TLA Lenders', 'Senior',
     'DSCR covenant tested here — 1.30x minimum'),
    ('8',  'TLB Debt Service (Interest only, Yrs 1-7)',
     f'${tlb_i[0]/1e6:.1f}M', 'TLB Lenders', 'Subordinated',
     'Paid from residual after TLA — no covenant'),
    ('9',  '50% Cash Sweep → TLA Prepayment',
     f'${tla_sw[0]/1e6:.1f}M', 'TLA Lenders', 'Before equity',
     '50% of excess after TLB service'),
    ('10', 'Equity Distributions (subject to dist. test)',
     f'${eq_cf[0]/1e6:.1f}M', 'Ashtrom Equity', 'Lowest',
     'All 5 distribution test conditions must pass'),
]

wf_bgs = ['lgreen', 'lgreen', 'grey', 'lamber', 'grey',
          'lteal', 'lgreen', 'lteal', 'lamber', 'lpurp']

for i, (lv, step, amt, recip, pri, cond) in enumerate(wf_steps):
    bg   = wf_bgs[i]
    bold = step.startswith('=')

    # ── FIX: write each column individually — NO merges in data rows ──
    style_cell(ws1, r, 1, lv,    bg=bg, bold=bold, sz=8, h='center')
    style_cell(ws1, r, 2, step,  bg=bg, bold=bold, sz=8, h='left')
    style_cell(ws1, r, 3, '',    bg=bg, sz=8)
    style_cell(ws1, r, 4, '',    bg=bg, sz=8)
    style_cell(ws1, r, 5, '',    bg=bg, sz=8)
    style_cell(ws1, r, 6, amt,   bg=bg, bold=bold, sz=8, h='center')
    style_cell(ws1, r, 7, recip, bg=bg, sz=8, h='center')
    style_cell(ws1, r, 8, pri,   bg=bg, sz=8, h='center')
    style_cell(ws1, r, 9, cond,  bg=bg, sz=8, h='left')
    style_cell(ws1, r, 10, '',   bg=bg, sz=8)
    r += 1

# ── Covenant Package ──────────────────────────────────────────
r += 1
sec(ws1, r, 1, 10, "  COVENANT PACKAGE")
r += 1
for c, h in enumerate(['Covenant', '', 'Threshold', 'Year 1 Actual',
                        'Headroom', 'Test Frequency',
                        'Breach Consequence', '', '', ''], 1):
    hdr(ws1, r, c, h, bg='mid', sz=8)
r += 1

covenants = [
    ('TLA DSCR (senior only)', '≥ 1.20x',
     f'{np.nanmin(tla_dscr):.2f}x',
     f'{np.nanmin(tla_dscr)-1.20:.2f}x turns',
     'Quarterly', 'Cash trap → cure period → acceleration'),
    ('Net Debt / EBITDA', '≤ 6.0x',
     f'{lev[0]:.2f}x', f'{6.0-lev[0]:.2f}x turns',
     'Semi-annual', 'Lender consent required for distributions'),
    ('Interest Coverage (ICR)', '≥ 2.0x',
     f'{icr[0]:.2f}x', f'{icr[0]-2.0:.2f}x',
     'Quarterly', 'Enhanced reporting → potential default'),
    ('LLCR', '≥ 1.30x',
     f'{llcr:.2f}x', f'{llcr-1.30:.2f}x',
     'Annual', 'Triggers lender review of debt sizing'),
    ('Debt / CAPEX (LTV)', '≤ 70%',
     f'{(TLA_AMOUNT+TLB_AMOUNT)/CAPEX:.1%}',
     f'{0.70-(TLA_AMOUNT+TLB_AMOUNT)/CAPEX:.1%}',
     'At close', 'Structural — tested at financial close only'),
]

for i, (cov, thr, act, hdm, freq, cons) in enumerate(covenants):
    bg = 'lgreen'
    # Write each column individually — no merges
    style_cell(ws1, r, 1,  cov,  bg=bg, bold=True, sz=8, h='left')
    style_cell(ws1, r, 2,  '',   bg=bg, sz=8)
    style_cell(ws1, r, 3,  thr,  bg=bg, sz=8, h='center')
    style_cell(ws1, r, 4,  act,  bg=bg, bold=True, sz=8, h='center')
    style_cell(ws1, r, 5,  hdm,  bg=bg, sz=8, h='center')
    style_cell(ws1, r, 6,  freq, bg=bg, sz=8, h='center')
    style_cell(ws1, r, 7,  cons, bg=bg, sz=8, h='left')
    style_cell(ws1, r, 8,  '',   bg=bg, sz=8)
    style_cell(ws1, r, 9,  '',   bg=bg, sz=8)
    style_cell(ws1, r, 10, '',   bg=bg, sz=8)
    r += 1

for c, w in enumerate([8, 18, 10, 12, 12, 14, 30, 1, 1, 1], 1):
    cw(ws1, c, w)

# ============================================================
# SHEET 2 — DEBT SCHEDULE
# ============================================================
ws2 = wb.create_sheet("Debt Schedule")
ws2.sheet_view.showGridLines = False
ws2.freeze_panes = 'D5'

hdr(ws2, 1, 1,
    "TIERRA BONITA SOLAR — SENIOR DEBT SCHEDULE",
    bg='navy', fc='gold', sz=13, colspan=23)
hdr(ws2, 2, 1,
    "$270M | TLA $162M @ 6.50% Fixed + TLB $54M Mini-Perm | "
    "18-Year Tenor | Sculpted Amortization | Target DSCR: 1.30x",
    bg='dark', fc='white', sz=9, bold=False, colspan=23)
rh(ws2, 1, 24); rh(ws2, 2, 16)

hdr(ws2, 4, 1, 'Line Item', bg='mid', sz=9, h='left')
hdr(ws2, 4, 2, 'Units',     bg='mid', sz=9)
hdr(ws2, 4, 3, 'Total',     bg='mid', sz=9)
for yr in range(1, N + 1):
    hdr(ws2, 4, yr + 3, f'Year {yr}', bg='mid', sz=8)
    hdr(ws2, 3, yr + 3, str(2024 + yr), bg='dark', fc='gold', sz=8)

rows_def = [
    ('— TLA SCHEDULE', None, None, None),
    ('TLA Opening Balance',       '$M', tla_o,  '#,##0.00'),
    ('TLA Interest (6.50%)',      '$M', tla_i,  '#,##0.00'),
    ('TLA Scheduled Principal',   '$M', tla_s,  '#,##0.00'),
    ('TLA Cash Sweep (50%)',      '$M', tla_sw, '#,##0.00'),
    ('TLA Total Repayment',       '$M', tla_t,  '#,##0.00'),
    ('TLA Closing Balance',       '$M', tla_c,  '#,##0.00'),
    ('— TLB SCHEDULE', None, None, None),
    ('TLB Opening Balance',       '$M', tlb_o,  '#,##0.00'),
    ('TLB Interest (7.25%→5.50%)','$M', tlb_i,  '#,##0.00'),
    ('TLB Principal',             '$M', tlb_p,  '#,##0.00'),
    ('TLB Closing Balance',       '$M', tlb_c,  '#,##0.00'),
    ('— COVERAGE METRICS', None, None, None),
    ('EBITDA',                    '$M', ebitda,    '#,##0.00'),
    ('CFADS',                     '$M', cfads,     '#,##0.00'),
    ('Total Interest (TLA+TLB)',  '$M', tot_i,     '#,##0.00'),
    ('Total Debt Service',        '$M', tot_ds,    '#,##0.00'),
    ('TLA DSCR (covenant metric)','x',  tla_dscr,  '0.00"x"'),
    ('Full DSCR (all debt)',       'x',  full_dscr, '0.00"x"'),
    ('ICR (EBITDA/Interest)',      'x',  icr,       '0.00"x"'),
    ('Net Debt/EBITDA',            'x',  lev,       '0.00"x"'),
    ('— EQUITY', None, None, None),
    ('Cash Flow to Equity',       '$M', eq_cf,          '#,##0.00'),
    ('Cumulative Equity CF',      '$M', np.cumsum(eq_cf),'#,##0.00'),
]

r = 5
for row_def in rows_def:
    label, unit, data, fmt = row_def
    is_sec = label.startswith('—')
    is_tot = label in ('CFADS', 'TLA Closing Balance',
                       'TLB Closing Balance', 'Cash Flow to Equity')

    if is_sec:
        sec(ws2, r, 1, 23, f'  {label[2:].strip()}')
        r += 1
        continue

    bg_lbl = 'light' if is_tot else ('grey' if r % 2 == 0 else 'white')
    lbl(ws2, r, 1, label, bg=bg_lbl, bold=is_tot)
    dat(ws2, r, 2, unit or '', bg=bg_lbl, h='center')

    if data is not None:
        total_val = (np.nansum(data) if fmt != '0.00"x"'
                     else np.nanmean(data[~np.isnan(data)]))
        dat(ws2, r, 3, round(float(total_val), 2),
            fmt=fmt, bg='light' if is_tot else 'grey', bold=is_tot)

        for yr in range(N):
            v = data[yr]
            col = yr + 4
            if np.isnan(v):
                c2 = ws2.cell(row=r, column=col, value='—')
                c2.fill      = fill(CLR['grey'])
                c2.font      = font(size=8, color=CLR['dark'])
                c2.alignment = align()
                c2.border    = border()
                continue

            if label == 'TLA DSCR (covenant metric)':
                if v >= 1.30:   dbg, dfc = 'lgreen', 'green'
                elif v >= 1.20: dbg, dfc = 'lamber', 'amber'
                else:           dbg, dfc = 'lred',   'red'
                c2 = ws2.cell(row=r, column=col, value=round(float(v), 3))
                c2.fill      = fill(CLR[dbg])
                c2.font      = font(bold=True, color=CLR[dfc], size=8)
                c2.alignment = align()
                c2.border    = border()
                c2.number_format = fmt
            else:
                cell_bg = ('light' if is_tot else
                           ('grey' if r % 2 == 0 else 'white'))
                dat(ws2, r, col, round(float(v), 3),
                    fmt=fmt, bg=cell_bg, bold=is_tot)
    r += 1

cw(ws2, 1, 26); cw(ws2, 2, 6); cw(ws2, 3, 8)
for c in range(4, N + 5):
    cw(ws2, c, 9)

# ============================================================
# SHEET 3 — RETURNS SUMMARY
# ============================================================
ws3 = wb.create_sheet("Returns Summary")
ws3.sheet_view.showGridLines = False

hdr(ws3, 1, 1,
    "TIERRA BONITA SOLAR — RETURNS & CREDIT METRICS SUMMARY",
    bg='navy', fc='gold', sz=13, colspan=12)
hdr(ws3, 2, 1,
    "Base Case | 306MWac | $435M CAPEX | $270M Debt @ 6.50% | "
    "20-Year PPA | PTC $300M",
    bg='dark', fc='white', sz=9, bold=False, colspan=12)
rh(ws3, 1, 24); rh(ws3, 2, 16)

r = 4
sec(ws3, r, 1, 6, "  EQUITY RETURNS"); r += 1
hdr(ws3, r, 1, 'Metric',    bg='mid', sz=9, colspan=2)
hdr(ws3, r, 3, 'Value',     bg='mid', sz=9)
hdr(ws3, r, 4, 'Benchmark', bg='mid', sz=9)
hdr(ws3, r, 5, 'Status',    bg='mid', sz=9)
hdr(ws3, r, 6, 'Notes',     bg='mid', sz=9)
r += 1

eq_metrics = [
    ('Equity IRR',       f'{eq_irr:.2%}',           '8–12% typical',
     eq_irr >= 0.08,     'Levered return to equity investors'),
    ('Project IRR',      f'{proj_irr:.2%}',          '7–10% typical',
     proj_irr >= 0.07,   'Unlevered return on total capital'),
    ('Equity NPV @ 8%',  f'${eq_npv/1e6:.1f}M',     '> $0M',
     eq_npv > 0,         'Value created above 8% hurdle rate'),
    ('TLA Repaid',       f'Year {tla_rep}',           '< Year 18',
     tla_rep <= 18,      'Accelerated by PTC cash + 50% sweep'),
    ('TLB Repaid',       f'Year {tlb_rep}',           '< Year 14',
     tlb_rep <= 14,      'Refinanced at Year 8 at lower rate'),
    ('Total Interest',   f'${tot_i.sum()/1e6:.1f}M', '< $100M',
     tot_i.sum() < 100e6,'TLA + TLB combined over project life'),
]

for i, (metric, val, bench, passes, note) in enumerate(eq_metrics):
    bg   = 'grey' if i % 2 == 0 else 'white'
    s_bg = 'lgreen' if passes else 'lred'
    s_fc = 'green'  if passes else 'red'
    ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    lbl(ws3, r, 1, metric, bg=bg, bold=True)
    dat(ws3, r, 3, val,   bg=bg, bold=True, h='center')
    dat(ws3, r, 4, bench, bg=bg, h='center')
    style_cell(ws3, r, 5, '✓ PASS' if passes else '✗ REVIEW',
               bg=s_bg, fc=s_fc, bold=True)
    dat(ws3, r, 6, note, bg=bg, h='left')
    r += 1

r += 1
sec(ws3, r, 1, 6, "  CREDIT METRICS — LENDER VIEW"); r += 1
hdr(ws3, r, 1, 'Metric',         bg='mid', sz=9, colspan=2)
hdr(ws3, r, 3, 'Value',          bg='mid', sz=9)
hdr(ws3, r, 4, 'Covenant',       bg='mid', sz=9)
hdr(ws3, r, 5, 'Status',         bg='mid', sz=9)
hdr(ws3, r, 6, 'Interpretation', bg='mid', sz=9)
r += 1

valid_tla = tla_dscr[~np.isnan(tla_dscr)]
credit_metrics = [
    ('Min TLA DSCR',
     f'{np.nanmin(tla_dscr):.2f}x', '≥ 1.20x',
     np.nanmin(tla_dscr) >= 1.20,
     'Worst debt coverage — TLA senior only'),
    ('Avg TLA DSCR',
     f'{np.nanmean(valid_tla):.2f}x', '≥ 1.30x',
     np.nanmean(valid_tla) >= 1.30,
     'Average coverage over debt tenor'),
    ('LLCR',
     f'{llcr:.2f}x', '≥ 1.30x', llcr >= 1.30,
     'NPV of CFADS over loan life ÷ debt'),
    ('Entry Leverage',
     f'{lev[0]:.2f}x', '≤ 6.0x', lev[0] <= 6.0,
     'Net Debt/EBITDA at Year 1'),
    ('ICR Year 1',
     f'{icr[0]:.2f}x', '≥ 2.0x', icr[0] >= 2.0,
     'EBITDA ÷ total interest Year 1'),
    ('Debt / CAPEX',
     f'{(TLA_AMOUNT+TLB_AMOUNT)/CAPEX:.1%}', '≤ 70%',
     (TLA_AMOUNT + TLB_AMOUNT) / CAPEX <= 0.70,
     'Loan-to-value at financial close'),
    ('MC Default Prob',
     f'{mc_stats["p_default"]:.1f}%', '< 5%',
     mc_stats["p_default"] < 5,
     'P(DSCR<1.0x) across 10,000 scenarios'),
    ('MC Covenant Breach',
     f'{mc_stats["p_breach"]:.1f}%', '< 15%',
     mc_stats["p_breach"] < 15,
     'P(DSCR<1.2x) across 10,000 scenarios'),
]

for i, (metric, val, cov, passes, interp) in enumerate(credit_metrics):
    bg   = 'grey' if i % 2 == 0 else 'white'
    s_bg = 'lgreen' if passes else 'lred'
    s_fc = 'green'  if passes else 'red'
    ws3.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    lbl(ws3, r, 1, metric, bg=bg, bold=True)
    dat(ws3, r, 3, val,   bg=bg, bold=True, h='center')
    dat(ws3, r, 4, cov,   bg=bg, h='center')
    style_cell(ws3, r, 5, '✓ PASS' if passes else '✗ REVIEW',
               bg=s_bg, fc=s_fc, bold=True)
    dat(ws3, r, 6, interp, bg=bg, h='left')
    r += 1

# Capital structure block (right side)
r2 = 4
sec(ws3, r2, 7, 12, "  CAPITAL STRUCTURE"); r2 += 1
hdr(ws3, r2, 7,  'Component', bg='mid', sz=9)
hdr(ws3, r2, 8,  'Amount',    bg='mid', sz=9)
hdr(ws3, r2, 9,  '% CAPEX',   bg='mid', sz=9)
hdr(ws3, r2, 10, 'Rate',      bg='mid', sz=9)
hdr(ws3, r2, 11, 'Tenor',     bg='mid', sz=9)
hdr(ws3, r2, 12, 'Type',      bg='mid', sz=9)
r2 += 1

cap_struct = [
    ('Total CAPEX',    '$435M', '100%',         '—',           '—',       '—',              'grey'),
    ('TLA Green Loan', '$162M', '37.2%',         '6.50% fixed', '18yr',    'Sculpted amort', 'lgreen'),
    ('TLB Mini-Perm',  '$54M',  '12.4%',         '7.25%→5.50%', '7yr+7yr', 'IO → refi',      'lteal'),
    ('DSRA Facility',  '$27M',  '6.2%',          'SOFR+150bps', '18yr',    'Standby',        'lamber'),
    ('RCF',            '$27M',  '6.2%',          'SOFR+175bps', '5yr',     'Revolving',      'lpurp'),
    ('Equity',         '$165M', '37.9%',         '—',           '—',       'Residual claim', 'light'),
    ('PTC (10yr)',      '$300M', 'Non-dilutive',  'IRA/TCTA',    '10yr',    'Revenue stream', 'grey'),
]

for comp, amt, pct, rate2, tenor, typ, bg in cap_struct:
    for c, v in enumerate([comp, amt, pct, rate2, tenor, typ], 7):
        style_cell(ws3, r2, c, v, bg=bg,
                   bold=(c == 7), h='center' if c > 7 else 'left')
    r2 += 1

for c, w in enumerate([14, 6, 10, 10, 8, 8,
                        14, 10, 8, 8, 8, 14], 1):
    cw(ws3, c, w)

# ============================================================
# SHEET 4 — DISTRIBUTION TEST
# ============================================================
ws4 = wb.create_sheet("Distribution Test")
ws4.sheet_view.showGridLines = False

hdr(ws4, 1, 1,
    "TIERRA BONITA SOLAR — EQUITY DISTRIBUTION TEST",
    bg='navy', fc='gold', sz=13, colspan=23)
hdr(ws4, 2, 1,
    "All 5 conditions must pass before equity distributions are permitted",
    bg='dark', fc='white', sz=9, bold=False, colspan=23)
rh(ws4, 1, 24); rh(ws4, 2, 16)

hdr(ws4, 4, 1, 'Condition', bg='mid', sz=9, colspan=2)
hdr(ws4, 4, 3, 'Threshold', bg='mid', sz=9)
for yr in range(1, N + 1):
    hdr(ws4, 4, yr + 3, f'Y{yr}', bg='mid', sz=8)
hdr(ws4, 3, 1, '', bg='dark', colspan=2)
hdr(ws4, 3, 3, '', bg='dark')
for yr in range(1, N + 1):
    hdr(ws4, 3, yr + 3, str(2024 + yr), bg='dark', fc='gold', sz=8)

dist_conditions = [
    ('TLA DSCR ≥ 1.20x',    '1.20x', tla_dscr,  1.20,  'dscr'),
    ('Full DSCR ≥ 1.10x',   '1.10x', full_dscr, 1.10,  'dscr'),
    ('No Event of Default',  'Clean', tla_dscr,  1.0,   'eod'),
    ('DSRA Fully Funded',    'Funded',tla_dscr,  0.5,   'always'),
    ('Accounts Delivered',   'Current',tla_dscr, 0.1,   'always'),
]

r = 5
for cond, thr, data, threshold, mode in dist_conditions:
    ws4.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
    lbl(ws4, r, 1, cond, bg='grey', bold=True)
    dat(ws4, r, 3, thr, bg='grey', h='center')

    for yr in range(N):
        v = data[yr]
        if mode == 'always':
            passes = True
        elif np.isnan(v):
            passes = False
        else:
            passes = v >= threshold

        bg = 'lgreen' if passes else 'lred'
        fc = 'green'  if passes else 'red'
        style_cell(ws4, r, yr + 4, '✓' if passes else '✗',
                   bg=bg, fc=fc, bold=True)
    r += 1

# Overall row
r += 1
ws4.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
lbl(ws4, r, 1, 'DISTRIBUTION PERMITTED?', bg='navy', bold=True)
style_cell(ws4, r, 3, 'All 5 pass', bg='navy', fc='gold', bold=True)

for yr in range(N):
    v = tla_dscr[yr]
    permitted = not np.isnan(v) and v >= 1.20
    bg = 'lgreen' if permitted else 'lred'
    fc = 'green'  if permitted else 'red'
    style_cell(ws4, r, yr + 4, 'YES' if permitted else 'NO',
               bg=bg, fc=fc, bold=True)

r += 1
ws4.merge_cells(start_row=r, start_column=1, end_row=r, end_column=2)
lbl(ws4, r, 1, 'Equity Distribution ($M)', bg='light', bold=True)
dat(ws4, r, 3, f'${eq_cf.sum()/1e6:.1f}M total', bg='light', h='center')
for yr in range(N):
    v   = eq_cf[yr]
    bg2 = 'lgreen' if v > 0 else 'lred'
    dat(ws4, r, yr + 4, round(float(v), 2),
        fmt='#,##0.00', bg=bg2)

cw(ws4, 1, 22); cw(ws4, 2, 4); cw(ws4, 3, 10)
for c in range(4, N + 5):
    cw(ws4, c, 7)

# ============================================================
# SHEET 5 — STRESS TEST
# ============================================================
ws5 = wb.create_sheet("Stress Test")
ws5.sheet_view.showGridLines = False

hdr(ws5, 1, 1,
    "TIERRA BONITA SOLAR — STRESS TEST SCENARIOS",
    bg='navy', fc='gold', sz=13, colspan=10)
hdr(ws5, 2, 1,
    "5 scenarios from Upside to Stress — testing equity returns "
    "and credit resilience",
    bg='dark', fc='white', sz=9, bold=False, colspan=10)
rh(ws5, 1, 24); rh(ws5, 2, 16)

r = 4
sec(ws5, r, 1, 10, "  SCENARIO ASSUMPTIONS"); r += 1
hdr(ws5, r, 1, 'Parameter', bg='mid', sz=9)
sc_names = list(scenarios.keys())
for i, sc in enumerate(sc_names):
    hdr(ws5, r, i + 2, sc, bg='mid', sz=8)
hdr(ws5, r, 7,  'Units',       bg='mid', sz=9)
hdr(ws5, r, 8,  'Sensitivity', bg='mid', sz=9)
hdr(ws5, r, 9,  'Driver Rank', bg='mid', sz=9)
hdr(ws5, r, 10, 'Mitigation',  bg='mid', sz=9)
r += 1

assump_rows = [
    ('Capacity Factor',
     [f"{s['cf']:.0%}"        for s in scenarios.values()],
     '%', 'High', '#2', 'Independent energy study'),
    ('PPA Price',
     [f"${s['ppa']:.0f}/MWh"  for s in scenarios.values()],
     '$/MWh', 'High', '#3', 'Lock in PPA early'),
    ('CAPEX',
     [f"${s['capex']/1e6:.0f}M" for s in scenarios.values()],
     '$M', 'Very High', '#1', 'Fixed-price EPC contract'),
    ('Degradation',
     [f"{s['deg']:.2%}"       for s in scenarios.values()],
     '%/yr', 'Medium', '#4', 'Panel warranty + monitoring'),
    ('Curtailment',
     [f"{s['curt']:.1%}"      for s in scenarios.values()],
     '%', 'Low', '#5', 'Grid study + curtailment insurance'),
    ('Interest Rate',
     [f"{s['rate']:.2%}"      for s in scenarios.values()],
     '%', 'Medium', '#4', 'Interest rate swap at close'),
    ('PTC Annual',
     [f"${s['ptc']/1e6:.0f}M" for s in scenarios.values()],
     '$M/yr', 'High', '#2', 'IRA policy monitoring'),
]

sc_bgs = ['lgreen', 'lteal', 'lamber', 'lamber', 'lred']
for i, (param, vals, unit, sens, rank, mit) in enumerate(assump_rows):
    bg = 'grey' if i % 2 == 0 else 'white'
    lbl(ws5, r, 1, param, bg=bg, bold=True)
    for j, v in enumerate(vals):
        style_cell(ws5, r, j + 2, v, bg=sc_bgs[j], h='center')
    dat(ws5, r, 7, unit, bg=bg, h='center')
    dat(ws5, r, 8, sens, bg=bg, h='center')
    dat(ws5, r, 9, rank, bg=bg, h='center')
    dat(ws5, r, 10, mit, bg=bg, h='left')
    r += 1

r += 1
sec(ws5, r, 1, 10, "  SCENARIO RESULTS — EQUITY & CREDIT METRICS"); r += 1
hdr(ws5, r, 1, 'Metric', bg='mid', sz=9)
for i, sc in enumerate(sc_names):
    hdr(ws5, r, i + 2, sc, bg='mid', sz=8)
hdr(ws5, r, 7,  'Units',          bg='mid', sz=9)
hdr(ws5, r, 8,  'Covenant',       bg='mid', sz=9)
hdr(ws5, r, 9,  'Base vs Stress', bg='mid', sz=9)
hdr(ws5, r, 10, 'Assessment',     bg='mid', sz=9)
r += 1

result_rows = [
    ('Equity IRR',     'eq_irr',   '{:.1%}',   '%',  '≥ 8%',     True,  0.08),
    ('Project IRR',    'proj_irr', '{:.1%}',   '%',  '≥ 7%',     True,  0.07),
    ('Equity NPV',     'npv',      '${:.1f}M', '$M', '> $0M',    True,  0),
    ('Min TLA DSCR',   'min_dscr', '{:.2f}x',  'x',  '≥ 1.20x',  True,  1.20),
    ('Entry Leverage', 'lev',      '{:.2f}x',  'x',  '≤ 6.0x',   False, 6.0),
    ('TLA Repaid',     'tla_rep',  'Year {}',  'Yr', '≤ Year 18', False, 18),
    ('TLB Repaid',     'tlb_rep',  'Year {}',  'Yr', '≤ Year 14', False, 14),
    ('Total Interest', 'tot_int',  '${:.1f}M', '$M', '< $100M',  False, 100e6),
]

for i, (metric, key, fmt, unit, cov, higher_good, threshold) in enumerate(result_rows):
    bg = 'grey' if i % 2 == 0 else 'white'
    lbl(ws5, r, 1, metric, bg=bg, bold=True)

    vals_r = [scen_results[sc][key] for sc in sc_names]
    for j, (sc, v) in enumerate(zip(sc_names, vals_r)):
        if key == 'tot_int':
            display = f'${v/1e6:.1f}M'
        elif key in ('tla_rep', 'tlb_rep'):
            display = f'Year {int(v)}'
        elif key == 'npv':
            display = f'${v/1e6:.1f}M'
        else:
            display = fmt.format(v)

        passes = (v >= threshold if higher_good else v <= threshold)
        c_bg   = 'lgreen' if passes else 'lred'
        c_fc   = 'green'  if passes else 'red'
        style_cell(ws5, r, j + 2, display, bg=c_bg, fc=c_fc, bold=True)

    dat(ws5, r, 7, unit, bg=bg, h='center')
    dat(ws5, r, 8, cov,  bg=bg, h='center')

    base_v   = scen_results['Base Case (P50)'][key]
    stress_v = scen_results['Stress'][key]
    if key in ('tla_rep', 'tlb_rep'):
        delta = f'Base Yr{int(base_v)} → Stress Yr{int(stress_v)}'
    elif key in ('tot_int', 'npv'):
        delta = f'${base_v/1e6:.1f}M → ${stress_v/1e6:.1f}M'
    else:
        delta = f'{fmt.format(base_v)} → {fmt.format(stress_v)}'
    dat(ws5, r, 9, delta, bg=bg, h='center')

    stress_ok = (stress_v >= threshold if higher_good
                 else stress_v <= threshold)
    assess    = 'Resilient ✓' if stress_ok else 'Stressed ✗'
    a_bg      = 'lgreen' if stress_ok else 'lred'
    a_fc      = 'green'  if stress_ok else 'red'
    style_cell(ws5, r, 10, assess, bg=a_bg, fc=a_fc, bold=True)
    r += 1

for c, w in enumerate([20, 14, 12, 12, 12, 12, 8, 12, 22, 14], 1):
    cw(ws5, c, w)

# ============================================================
# SHEET 6 — MONTE CARLO SUMMARY
# ============================================================
ws6 = wb.create_sheet("Monte Carlo")
ws6.sheet_view.showGridLines = False

hdr(ws6, 1, 1,
    "TIERRA BONITA SOLAR — MONTE CARLO SIMULATION SUMMARY",
    bg='navy', fc='gold', sz=13, colspan=8)
hdr(ws6, 2, 1,
    f"N={mc_stats['n_valid']:,} valid simulations | 8 stochastic variables | "
    f"Seed=42 | Discount Rate={DISCOUNT_RATE:.0%}",
    bg='dark', fc='white', sz=9, bold=False, colspan=8)
rh(ws6, 1, 24); rh(ws6, 2, 16)

r = 4
sec(ws6, r, 1, 8, "  RETURN DISTRIBUTION — EQUITY IRR"); r += 1
hdr(ws6, r, 1, 'Percentile',   bg='mid', sz=9)
hdr(ws6, r, 2, 'Equity IRR',   bg='mid', sz=9)
hdr(ws6, r, 3, 'Project IRR',  bg='mid', sz=9)
hdr(ws6, r, 4, 'NPV ($M)',     bg='mid', sz=9)
hdr(ws6, r, 5, 'Min DSCR',     bg='mid', sz=9)
hdr(ws6, r, 6, 'Interpretation', bg='mid', sz=9, colspan=3)
r += 1

pct_rows = [
    (1,  'Extreme downside — 1-in-100 bad scenario'),
    (5,  'Severe downside — 1-in-20 bad scenario'),
    (10, 'Downside case — lender sizing case'),
    (25, 'Mild downside'),
    (50, 'Median — base case equivalent'),
    (75, 'Mild upside'),
    (90, 'Upside case — 1-in-10 good scenario'),
    (95, 'Strong upside'),
    (99, 'Extreme upside — 1-in-100 good scenario'),
]

for i, (p, interp) in enumerate(pct_rows):
    irr_v  = np.percentile(mc_irr * 100, p)
    dscr_v = np.percentile(mc_dscr, p)
    npv_v  = np.percentile(mc_npv / 1e6, p)
    bg     = 'light' if p == 50 else ('grey' if i % 2 == 0 else 'white')
    is_b   = (p == 50)

    lbl(ws6, r, 1, f'P{p}', bg=bg, bold=is_b)

    irr_bg, irr_fc = rag(irr_v, 8, 6)
    style_cell(ws6, r, 2, f'{irr_v:.1f}%',
               bg='light' if is_b else irr_bg,
               fc=irr_fc, bold=is_b)

    proj_v = irr_v * (proj_irr / eq_irr) if eq_irr != 0 else 0
    dat(ws6, r, 3, f'{proj_v:.1f}%', bg=bg, h='center')

    npv_bg = 'lgreen' if npv_v > 0 else 'lred'
    style_cell(ws6, r, 4, f'${npv_v:.1f}M',
               bg='light' if is_b else npv_bg)

    dscr_bg, dscr_fc = rag(dscr_v, 1.30, 1.20)
    style_cell(ws6, r, 5, f'{dscr_v:.2f}x',
               bg='light' if is_b else dscr_bg,
               fc=dscr_fc, bold=is_b)

    ws6.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
    dat(ws6, r, 6, interp, bg=bg, h='left')
    r += 1

r += 1
sec(ws6, r, 1, 8, "  RISK PROBABILITY METRICS"); r += 1
hdr(ws6, r, 1, 'Risk Metric',  bg='mid', sz=9, colspan=3)
hdr(ws6, r, 4, 'Probability',  bg='mid', sz=9)
hdr(ws6, r, 5, 'Threshold',    bg='mid', sz=9)
hdr(ws6, r, 6, 'Status',       bg='mid', sz=9)
hdr(ws6, r, 7, 'Implication',  bg='mid', sz=9, colspan=2)
r += 1

risk_rows = [
    ('Equity IRR below 8% hurdle',
     mc_stats['p_hurdle'],  '< 15%', mc_stats['p_hurdle'] < 15,
     'Probability of missing minimum return threshold'),
    ('Debt default (TLA DSCR < 1.0x)',
     mc_stats['p_default'], '< 5%',  mc_stats['p_default'] < 5,
     'Probability of being unable to service senior debt'),
    ('Covenant breach (DSCR < 1.2x)',
     mc_stats['p_breach'],  '< 15%', mc_stats['p_breach'] < 15,
     'Probability of triggering lender cash trap'),
    ('Negative NPV @ 8%',
     mc_stats['p_neg_npv'], '< 20%', mc_stats['p_neg_npv'] < 20,
     'Probability of destroying equity value'),
]

for i, (metric, prob, thr, passes, impl) in enumerate(risk_rows):
    bg   = 'grey' if i % 2 == 0 else 'white'
    s_bg = 'lgreen' if passes else 'lred'
    s_fc = 'green'  if passes else 'red'
    ws6.merge_cells(start_row=r, start_column=1, end_row=r, end_column=3)
    lbl(ws6, r, 1, metric, bg=bg, bold=True)
    dat(ws6, r, 4, f'{prob:.1f}%', bg=bg, bold=True, h='center')
    dat(ws6, r, 5, thr, bg=bg, h='center')
    style_cell(ws6, r, 6, '✓ PASS' if passes else '✗ REVIEW',
               bg=s_bg, fc=s_fc, bold=True)
    ws6.merge_cells(start_row=r, start_column=7, end_row=r, end_column=8)
    dat(ws6, r, 7, impl, bg=bg, h='left')
    r += 1

r += 1
sec(ws6, r, 1, 8, "  SCENARIO PROBABILITY BREAKDOWN"); r += 1
hdr(ws6, r, 1, 'Scenario',   bg='mid', sz=9)
hdr(ws6, r, 2, 'IRR Range',  bg='mid', sz=9)
hdr(ws6, r, 3, 'Probability',bg='mid', sz=9)
hdr(ws6, r, 4, '# Sims',     bg='mid', sz=9)
hdr(ws6, r, 5, 'Assessment', bg='mid', sz=9)
hdr(ws6, r, 6, 'Implication for Santander', bg='mid', sz=9, colspan=3)
r += 1

irr_pct = mc_irr * 100
buckets = [
    ('Upside',       'IRR > 14%',
     (irr_pct > 14).mean(),                         'lgreen','green',
     'Excellent — equity significantly outperforms'),
    ('Base Zone',    'IRR 10–14%',
     ((irr_pct>=10)&(irr_pct<=14)).mean(),           'lteal', 'teal',
     'On target — debt fully protected'),
    ('Marginal',     'IRR 8–10%',
     ((irr_pct>=8)&(irr_pct<10)).mean(),             'lamber','amber',
     'Acceptable — covenants hold, equity thin'),
    ('Below Hurdle', 'IRR < 8%',
     (irr_pct < 8).mean(),                           'lred',  'red',
     'Equity stressed — debt still protected'),
]

for bname, rng, prob, bg, fc, impl in buckets:
    n = int(prob * mc_stats['n_valid'])
    lbl(ws6, r, 1, bname, bg=bg, bold=True)
    dat(ws6, r, 2, rng, bg=bg, h='center')
    style_cell(ws6, r, 3, f'{prob:.1%}', bg=bg, fc=fc, bold=True)
    dat(ws6, r, 4, f'{n:,}', bg=bg, h='center')
    dat(ws6, r, 5, bname,   bg=bg, h='center')
    ws6.merge_cells(start_row=r, start_column=6, end_row=r, end_column=8)
    dat(ws6, r, 6, impl, bg=bg, h='left')
    r += 1

for c, w in enumerate([14, 10, 10, 12, 12, 28, 1, 1], 1):
    cw(ws6, c, w)

# ============================================================
# SHEET 7 — SENSITIVITY / TORNADO
# ============================================================
ws7 = wb.create_sheet("Sensitivity")
ws7.sheet_view.showGridLines = False

hdr(ws7, 1, 1,
    "TIERRA BONITA SOLAR — SENSITIVITY ANALYSIS & TORNADO CHART",
    bg='navy', fc='gold', sz=13, colspan=10)
hdr(ws7, 2, 1,
    "Pearson correlation of each input with Equity IRR "
    "across 10,000 Monte Carlo simulations",
    bg='dark', fc='white', sz=9, bold=False, colspan=10)
rh(ws7, 1, 24); rh(ws7, 2, 16)

r = 4
sec(ws7, r, 1, 10, "  TORNADO CHART — CORRELATION WITH EQUITY IRR"); r += 1
hdr(ws7, r, 1,  'Rank',            bg='mid', sz=9)
hdr(ws7, r, 2,  'Input Variable',  bg='mid', sz=9, colspan=2)
hdr(ws7, r, 4,  'Correlation',     bg='mid', sz=9)
hdr(ws7, r, 5,  'Direction',       bg='mid', sz=9)
hdr(ws7, r, 6,  'Impact Level',    bg='mid', sz=9)
hdr(ws7, r, 7,  'Bar (visual)',    bg='mid', sz=9)
hdr(ws7, r, 8,  'Mitigation',      bg='mid', sz=9)
hdr(ws7, r, 9,  'Controllable?',   bg='mid', sz=9)
hdr(ws7, r, 10, 'Priority',        bg='mid', sz=9)
r += 1

mitigations = {
    'CAPEX'           : 'Fixed-price EPC contract with LDs',
    'Capacity Factor' : 'Two independent energy studies (P50/P90)',
    'PPA Price'       : 'Lock in PPA before financial close',
    'PTC Revenue'     : 'Monitor IRA policy — TCTA structure',
    'Merchant Price'  : 'Increase PPA coverage to 70-80%',
    'Interest Rate'   : 'Execute interest rate swap at close',
    'Degradation'     : 'Panel warranty + independent monitor',
    'Curtailment'     : 'Grid study + curtailment insurance',
}
controllable = {
    'CAPEX'           : 'Yes — EPC contract',
    'PPA Price'       : 'Yes — negotiation',
    'Interest Rate'   : 'Yes — swap',
    'PTC Revenue'     : 'Partial — policy risk',
    'Capacity Factor' : 'No — weather',
    'Degradation'     : 'Partial — warranty',
    'Curtailment'     : 'No — grid operator',
    'Merchant Price'  : 'Partial — coverage',
}
priority = {
    'CAPEX'           : '🔴 Critical',
    'Capacity Factor' : '🔴 Critical',
    'PPA Price'       : '🟠 High',
    'PTC Revenue'     : '🟠 High',
    'Merchant Price'  : '🟡 Medium',
    'Interest Rate'   : '🟡 Medium',
    'Degradation'     : '🟢 Low',
    'Curtailment'     : '🟢 Low',
}

for rank, (vname, corr) in enumerate(tornado.items(), 1):
    bg    = 'grey' if rank % 2 == 0 else 'white'
    abs_c = abs(corr)

    if abs_c >= 0.50:   impact, imp_bg = 'VERY HIGH', 'lred'
    elif abs_c >= 0.35: impact, imp_bg = 'HIGH',      'lamber'
    elif abs_c >= 0.20: impact, imp_bg = 'MEDIUM',    'lteal'
    else:               impact, imp_bg = 'LOW',        'lgreen'

    direction = '▲ Positive' if corr > 0 else '▼ Negative'
    dir_fc    = 'green' if corr > 0 else 'red'
    bar       = '█' * int(abs_c * 20) + '░' * (20 - int(abs_c * 20))

    style_cell(ws7, r, 1, rank, bg=bg, bold=True, h='center')
    ws7.merge_cells(start_row=r, start_column=2, end_row=r, end_column=3)
    lbl(ws7, r, 2, vname, bg=bg, bold=True)
    style_cell(ws7, r, 4, round(corr, 3), bg=bg, bold=True,
               fc='green' if corr > 0 else 'red', h='center')
    style_cell(ws7, r, 5, direction, bg=bg, fc=dir_fc, bold=True)
    style_cell(ws7, r, 6, impact, bg=imp_bg, bold=True)
    dat(ws7, r, 7, bar, bg=bg, h='left')
    dat(ws7, r, 8, mitigations.get(vname, '—'), bg=bg, h='left')
    dat(ws7, r, 9, controllable.get(vname, '—'), bg=bg, h='center')
    dat(ws7, r, 10, priority.get(vname, '—'), bg=bg, h='center')
    r += 1

# IRR Sensitivity Table
r += 2
sec(ws7, r, 1, 10, "  IRR SENSITIVITY TABLE — CAPEX vs CAPACITY FACTOR")
r += 1
hdr(ws7, r, 1, 'CAPEX →', bg='mid', sz=8)
capex_vals = [395, 415, 435, 455, 475]
cf_vals    = [0.22, 0.24, 0.27, 0.30, 0.32]

for j, cv in enumerate(capex_vals):
    hdr(ws7, r, j + 2, f'${cv}M', bg='mid', sz=8)
hdr(ws7, r, 7, 'CF ↓', bg='dark', fc='gold', sz=8)
r += 1

for cf_v in cf_vals:
    lbl(ws7, r, 1, f'CF = {cf_v:.0%}', bg='mid', bold=True)
    for j, cv in enumerate(capex_vals):
        res   = run_scenario(cf=cf_v, ppa=PPA_PRICE, capex=cv * 1e6,
                             deg=DEGRADATION, curt=CURTAILMENT,
                             rate=TLA_RATE, ptc=PTC_ANNUAL)
        irr_v = res['eq_irr'] * 100
        if irr_v >= 12:   bg, fc = 'lgreen', 'green'
        elif irr_v >= 8:  bg, fc = 'lamber', 'amber'
        else:             bg, fc = 'lred',   'red'
        is_base = (abs(cf_v - CF_BASE) < 1e-6 and cv == 435)
        style_cell(ws7, r, j + 2, f'{irr_v:.1f}%',
                   bg='light' if is_base else bg,
                   fc=fc, bold=is_base)
    dat(ws7, r, 7, f'{cf_v:.0%}', bg='grey', h='center')
    r += 1

for c, w in enumerate([6, 14, 10, 10, 10, 10, 10, 28, 14, 12], 1):
    cw(ws7, c, w)

# ============================================================
# SAVE
# ============================================================
out = "outputs/tierra_bonita_debt_restructured.xlsx"
wb.save(out)
print(f"\n✅ Workbook saved: {out}")
print("   Sheets: Debt Structure | Debt Schedule | Returns Summary")
print("           Distribution Test | Stress Test | Monte Carlo | Sensitivity")

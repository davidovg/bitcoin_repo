"""
Master computation for Bitcoin diversification paper.
Computes all tables and figures referenced in the LaTeX.
No external packages beyond numpy, scipy, pandas, matplotlib, openpyxl.
"""

import pandas as pd
import numpy as np
from scipy import stats
from scipy.optimize import minimize
import matplotlib
matplotlib.use('Agg')
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from pathlib import Path
import json
import warnings
warnings.filterwarnings('ignore')

OUT = Path('output')
OUT.mkdir(exist_ok=True)
FIG = OUT / 'figures'
FIG.mkdir(exist_ok=True)
TAB = OUT / 'tables'
TAB.mkdir(exist_ok=True)

# =============================================================================
# 1. LOAD AND PARSE DATA
# =============================================================================
print("=" * 60)
print("LOADING DATA")
print("=" * 60)

wb = 'bitcoin_risk_attribution_master.xlsx'

def parse_dual(sheet, cols_l, cols_r):
    raw = pd.read_excel(wb, sheet_name=sheet, header=None, engine='openpyxl')
    data = raw.iloc[3:].copy().reset_index(drop=True)
    left = data.iloc[:, [0] + list(range(1, 1+len(cols_l)))].copy()
    left.columns = ['Date'] + cols_l
    rs = 1 + len(cols_l)
    right = data.iloc[:, [0] + list(range(rs, rs+len(cols_r)))].copy()
    right.columns = ['Date'] + cols_r
    for df in [left, right]:
        df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
        df.dropna(subset=['Date'], inplace=True)
        for c in df.columns[1:]:
            df[c] = pd.to_numeric(df[c], errors='coerce')
        df.reset_index(drop=True, inplace=True)
    return left, right

def parse_3col(sheet):
    raw = pd.read_excel(wb, sheet_name=sheet, header=None, engine='openpyxl')
    df = raw.iloc[3:, :3].copy()
    df.columns = ['asset', 'with_gold', 'without_gold']
    df = df.dropna(subset=['asset']).reset_index(drop=True)
    for c in ['with_gold', 'without_gold']:
        df[c] = pd.to_numeric(df[c], errors='coerce')
    return df

# Monthly returns
ret_raw = pd.read_excel(wb, sheet_name='monthly_returns', header=None, engine='openpyxl')
# Parse both portfolios
assets_wg = ['Equities', 'Bonds', 'Gold', 'Bitcoin']
assets_ng = ['Equities', 'Bonds', 'Bitcoin']

ret_data = ret_raw.iloc[3:].copy().reset_index(drop=True)
ret_wg = ret_data.iloc[:, [0,1,2,3,4]].copy()
ret_wg.columns = ['Date'] + assets_wg
ret_ng = ret_data.iloc[:, [0,5,6,7]].copy()
ret_ng.columns = ['Date'] + assets_ng

for df in [ret_wg, ret_ng]:
    df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
    df.dropna(subset=['Date'], inplace=True)
    for c in df.columns[1:]:
        df[c] = pd.to_numeric(df[c], errors='coerce')
    df.reset_index(drop=True, inplace=True)

print(f"Monthly returns: {ret_wg['Date'].min()} to {ret_wg['Date'].max()}, n={len(ret_wg)}")

# Rolling risk contrib
rrc_wg, rrc_ng = parse_dual('rolling_risk_contrib',
                             ['Equities','Bonds','Gold','Bitcoin'],
                             ['Equities','Bonds','Bitcoin'])

# Rolling correlations
rawcorr = pd.read_excel(wb, sheet_name='rolling_correlations', header=None, engine='openpyxl')
corr_df = rawcorr.iloc[3:, :7].copy()
corr_df.columns = ['Date','btc_eq_60','btc_fi_60','btc_gold_60','btc_eq_24','btc_fi_24','btc_gold_24']
corr_df['Date'] = pd.to_datetime(corr_df['Date'], errors='coerce')
corr_df = corr_df.dropna(subset=['Date']).reset_index(drop=True)
for c in corr_df.columns[1:]:
    corr_df[c] = pd.to_numeric(corr_df[c], errors='coerce')

# Static metrics
latest_rc = parse_3col('latest_risk_contrib')
vtw = parse_3col('latest_var_to_weight')
ann_std = parse_3col('annualized_std')

mapn = {'equtiy_acwi':'Equities','fixed_income':'Bonds','gold':'Gold','bitcoin':'Bitcoin'}
for df in [latest_rc, vtw, ann_std]:
    df['asset'] = df['asset'].replace(mapn)

meta_raw = pd.read_excel(wb, sheet_name='meta_info', engine='openpyxl')
meta = dict(zip(meta_raw['Parameter'], meta_raw['Value']))

print(f"Sample: {meta.get('actual_start','?')} to {meta.get('actual_end','?')}")
print(f"Bitcoin starts: {meta.get('bitcoin_start_date','?')}")

# =============================================================================
# 2. FULL-SAMPLE STATISTICS (TABLE 1)
# =============================================================================
print("\n" + "=" * 60)
print("TABLE 1: FULL-SAMPLE DESCRIPTIVE STATISTICS")
print("=" * 60)

# Use with-gold returns for main analysis
ret = ret_wg.set_index('Date')[assets_wg].dropna()

desc = pd.DataFrame(index=assets_wg)
desc['Ann. Mean (%)'] = (ret.mean() * 12 * 100).round(2)
desc['Ann. Std (%)'] = (ret.std() * np.sqrt(12) * 100).round(2)
desc['Sharpe'] = ((ret.mean() * 12) / (ret.std() * np.sqrt(12))).round(3)
desc['Skewness'] = ret.skew().round(3)
desc['Kurtosis'] = ret.kurtosis().round(3)
desc['Min (%)'] = (ret.min() * 100).round(2)
desc['Max (%)'] = (ret.max() * 100).round(2)

# CVaR 95%
for a in assets_wg:
    var_5 = ret[a].quantile(0.05)
    cvar = ret[a][ret[a] <= var_5].mean()
    desc.loc[a, 'CVaR 95% (%)'] = round(cvar * 100, 2)

# Max drawdown
for a in assets_wg:
    cum = (1 + ret[a]).cumprod()
    dd = cum / cum.cummax() - 1
    desc.loc[a, 'Max DD (%)'] = round(dd.min() * 100, 2)

print(desc.to_string())
desc.to_csv(TAB / 'table1_descriptive_stats.csv')

# =============================================================================
# 3. CORRELATION MATRIX (TABLE 2)
# =============================================================================
print("\n" + "=" * 60)
print("TABLE 2: FULL-SAMPLE CORRELATION MATRIX")
print("=" * 60)

corr_matrix = ret.corr().round(4)
print(corr_matrix.to_string())
corr_matrix.to_csv(TAB / 'table2_correlation_matrix.csv')

# =============================================================================
# 4. RISK ATTRIBUTION (TABLE 3) - From existing data
# =============================================================================
print("\n" + "=" * 60)
print("TABLE 3: RISK ATTRIBUTION")
print("=" * 60)

w_wg = np.array([0.60, 0.35, 0.04, 0.01])
w_ng = np.array([0.60, 0.39, 0.01])

# Compute covariance matrix from returns
cov = ret.cov().values * 12  # annualize

# Risk contributions
sigma_p = np.sqrt(w_wg @ cov @ w_wg)
mcr = cov @ w_wg / sigma_p
rc = w_wg * mcr
rc_pct = rc / rc.sum()

risk_attr = pd.DataFrame({
    'Asset': assets_wg,
    'Weight (%)': w_wg * 100,
    'Risk Contrib (%)': rc_pct * 100,
    'Var-to-Weight': rc_pct / w_wg,
    'Marginal RC': mcr,
    'Ann. Vol (%)': np.sqrt(np.diag(cov)) * 100
}).round(4)

print(risk_attr.to_string(index=False))
risk_attr.to_csv(TAB / 'table3_risk_attribution.csv', index=False)

# =============================================================================
# 5. ROLLING CORRELATION ANALYSIS (H2 - Correlation Instability)
# =============================================================================
print("\n" + "=" * 60)
print("ROLLING CORRELATION ANALYSIS (H2)")
print("=" * 60)

# Compute rolling correlations from raw returns (24-month and 60-month)
for window in [24, 60]:
    for pair_name, pair_cols in [('BTC-Eq', ('Bitcoin','Equities')),
                                  ('BTC-Bond', ('Bitcoin','Bonds')),
                                  ('BTC-Gold', ('Bitcoin','Gold'))]:
        s = ret[[pair_cols[0], pair_cols[1]]].dropna()
        rc = s[pair_cols[0]].rolling(window).corr(s[pair_cols[1]])
        vals = rc.dropna()
        print(f"  {pair_name} ({window}M): min={vals.min():.3f}, max={vals.max():.3f}, "
              f"mean={vals.mean():.3f}, std={vals.std():.3f}, last={vals.iloc[-1]:.3f}")

# =============================================================================
# 6. REGIME ANALYSIS (H2 + H4)
# =============================================================================
print("\n" + "=" * 60)
print("REGIME ANALYSIS")
print("=" * 60)

# Define crisis windows
crisis_windows = {
    'Crypto Winter 2018': ('2018-01-01', '2018-12-31'),
    'COVID Crash': ('2020-02-01', '2020-04-30'),
    'China Ban / May 2021': ('2021-05-01', '2021-07-31'),
    'LUNA/UST Collapse': ('2022-04-01', '2022-06-30'),
    'FTX Collapse': ('2022-10-01', '2022-12-31'),
}

# Simple regime: stress = months where equity return < -2 std or BTC < -2 std
eq_mean = ret['Equities'].mean()
eq_std = ret['Equities'].std()
stress_mask = ret['Equities'] < (eq_mean - 1.5 * eq_std)

print(f"\nStress months (equity < mean - 1.5*std): {stress_mask.sum()} of {len(ret)}")
print(f"Calm months: {(~stress_mask).sum()}")

# Correlations by regime
ret_indexed = ret.copy()
ret_indexed.index = ret_wg.set_index('Date').index[:len(ret)]

calm_ret = ret_indexed[~stress_mask.values]
stress_ret = ret_indexed[stress_mask.values]

print("\nFull-sample correlations (BTC vs.):")
print(f"  Equities: {ret['Bitcoin'].corr(ret['Equities']):.4f}")
print(f"  Bonds:    {ret['Bitcoin'].corr(ret['Bonds']):.4f}")
print(f"  Gold:     {ret['Bitcoin'].corr(ret['Gold']):.4f}")

print("\nCalm-regime correlations (BTC vs.):")
print(f"  Equities: {calm_ret['Bitcoin'].corr(calm_ret['Equities']):.4f}")
print(f"  Bonds:    {calm_ret['Bitcoin'].corr(calm_ret['Bonds']):.4f}")
print(f"  Gold:     {calm_ret['Bitcoin'].corr(calm_ret['Gold']):.4f}")

if len(stress_ret) > 3:
    print("\nStress-regime correlations (BTC vs.):")
    print(f"  Equities: {stress_ret['Bitcoin'].corr(stress_ret['Equities']):.4f}")
    print(f"  Bonds:    {stress_ret['Bitcoin'].corr(stress_ret['Bonds']):.4f}")
    print(f"  Gold:     {stress_ret['Bitcoin'].corr(stress_ret['Gold']):.4f}")

# Crisis window analysis
print("\n--- Crisis Window Returns ---")
crisis_results = []
for name, (start, end) in crisis_windows.items():
    mask = (ret_wg['Date'] >= start) & (ret_wg['Date'] <= end)
    window_ret = ret_wg.loc[mask, assets_wg]
    if len(window_ret) > 0:
        cum = (1 + window_ret).prod() - 1
        cr = {'Crisis': name, 'Months': len(window_ret)}
        for a in assets_wg:
            cr[f'{a} (%)'] = round(cum[a] * 100, 2)
        
        # Correlation BTC-Equities in window
        if len(window_ret) > 2:
            cr['BTC-Eq Corr'] = round(window_ret['Bitcoin'].corr(window_ret['Equities']), 3)
        else:
            cr['BTC-Eq Corr'] = np.nan
        
        # Marginal risk contribution of BTC in window
        w = w_wg
        cov_w = window_ret.cov().values * 12
        if not np.any(np.isnan(cov_w)):
            sig_p = np.sqrt(w @ cov_w @ w)
            if sig_p > 0:
                mcr_w = cov_w @ w / sig_p
                rc_w = w * mcr_w
                rc_pct_w = rc_w / rc_w.sum()
                cr['BTC Risk Contrib (%)'] = round(rc_pct_w[3] * 100, 2)
            else:
                cr['BTC Risk Contrib (%)'] = np.nan
        else:
            cr['BTC Risk Contrib (%)'] = np.nan
        
        crisis_results.append(cr)
        print(f"  {name}: BTC={cr['Bitcoin (%)']:.1f}%, Eq={cr['Equities (%)']:.1f}%, "
              f"BTC RC={cr.get('BTC Risk Contrib (%)', 'N/A')}")

crisis_df = pd.DataFrame(crisis_results)
crisis_df.to_csv(TAB / 'table4_crisis_windows.csv', index=False)

# =============================================================================
# 7. PORTFOLIO COMPARISON (H5 - Standalone Dominance)
# =============================================================================
print("\n" + "=" * 60)
print("PORTFOLIO COMPARISON (H5)")
print("=" * 60)

# Portfolio A: Traditional only (60/35/5 eq/bond/gold, no BTC)
w_a = np.array([0.60, 0.35, 0.05])  # normalize without BTC
w_a = w_a / w_a.sum()
ret_trad = ret[['Equities','Bonds','Gold']].dropna()
port_a = (ret_trad * w_a).sum(axis=1)

# Portfolio B: Multi-asset with BTC (60/35/4/1)
port_b = (ret[assets_wg] * w_wg).sum(axis=1)

# Portfolio C1: Standalone BTC buy-and-hold, scaled to match B's vol contribution
# BTC's risk contrib in B is ~4% of portfolio risk
# Scale standalone BTC to have same vol as B's BTC risk
btc_ret = ret['Bitcoin'].dropna()
btc_vol = btc_ret.std() * np.sqrt(12)
port_b_vol = port_b.std() * np.sqrt(12)
# Match total vol of portfolio B
btc_scale = port_b_vol / btc_vol
port_c1 = btc_ret * btc_scale  # scaled BTC + rest in cash (0 return)
# Actually: btc_scale portion in BTC, rest in risk-free (assume 0)
# More realistic: same total vol, allocate btc_scale to BTC + (1-btc_scale) to bonds
port_c1_mix = btc_ret * btc_scale + ret['Bonds'] * (1 - btc_scale)

# Portfolio C2: Trend-filtered BTC (10-month SMA)
cum_btc = (1 + btc_ret).cumprod()
sma10 = cum_btc.rolling(10).mean()
trend_signal = (cum_btc > sma10).astype(float).shift(1).fillna(0)
port_c2_btc = btc_ret * trend_signal * btc_scale
port_c2 = port_c2_btc + ret['Bonds'] * (1 - btc_scale * trend_signal)

# Portfolio C3: Vol-managed BTC (target vol = portfolio B vol)
target_vol_monthly = port_b_vol / np.sqrt(12)
rolling_vol = btc_ret.rolling(6).std()
vol_scale = (target_vol_monthly / rolling_vol).clip(0, 1).shift(1).fillna(0)
port_c3_btc = btc_ret * vol_scale
port_c3 = port_c3_btc + ret['Bonds'] * (1 - vol_scale)

def compute_metrics(r, name):
    r = r.dropna()
    ann_ret = r.mean() * 12
    ann_vol = r.std() * np.sqrt(12)
    sharpe = ann_ret / ann_vol if ann_vol > 0 else 0
    
    # Sortino
    downside = r[r < 0].std() * np.sqrt(12)
    sortino = ann_ret / downside if downside > 0 else 0
    
    # CVaR
    var5 = r.quantile(0.05)
    cvar = r[r <= var5].mean()
    
    # Max DD
    cum = (1 + r).cumprod()
    dd = cum / cum.cummax() - 1
    max_dd = dd.min()
    
    # Calmar
    calmar = ann_ret / abs(max_dd) if max_dd != 0 else 0
    
    # Omega ratio (threshold = 0)
    gains = r[r > 0].sum()
    losses = abs(r[r < 0].sum())
    omega = gains / losses if losses > 0 else np.inf
    
    return {
        'Portfolio': name,
        'Ann. Return (%)': round(ann_ret * 100, 2),
        'Ann. Vol (%)': round(ann_vol * 100, 2),
        'Sharpe': round(sharpe, 3),
        'Sortino': round(sortino, 3),
        'CVaR 95% (%)': round(cvar * 100, 2),
        'Max DD (%)': round(max_dd * 100, 2),
        'Calmar': round(calmar, 3),
        'Omega': round(omega, 3),
    }

portfolios = {
    'A: Trad (60/35/5)': port_a,
    'B: Multi-Asset +BTC': port_b,
    'C1: Scaled BTC+Bonds': port_c1_mix,
    'C2: Trend BTC+Bonds': port_c2,
    'C3: VolMgd BTC+Bonds': port_c3,
}

perf_rows = []
for name, r in portfolios.items():
    m = compute_metrics(r, name)
    perf_rows.append(m)
    print(f"  {name}: Sharpe={m['Sharpe']:.3f}, Sortino={m['Sortino']:.3f}, "
          f"MaxDD={m['Max DD (%)']:.1f}%, CVaR={m['CVaR 95% (%)']:.2f}%")

perf_df = pd.DataFrame(perf_rows)
print("\n" + perf_df.to_string(index=False))
perf_df.to_csv(TAB / 'table5_portfolio_comparison.csv', index=False)

# =============================================================================
# 8. REGIME-CONDITIONAL PERFORMANCE (TABLE 6)
# =============================================================================
print("\n" + "=" * 60)
print("TABLE 6: REGIME-CONDITIONAL PERFORMANCE")
print("=" * 60)

for regime_name, mask_vals in [('Calm', ~stress_mask.values), ('Stress', stress_mask.values)]:
    print(f"\n--- {regime_name} Regime ---")
    for pname, r in portfolios.items():
        r_regime = r.iloc[:len(mask_vals)][mask_vals]
        if len(r_regime) > 3:
            m = compute_metrics(r_regime, f"{pname} [{regime_name}]")
            print(f"  {pname}: Ret={m['Ann. Return (%)']:.1f}%, Vol={m['Ann. Vol (%)']:.1f}%, "
                  f"Sharpe={m['Sharpe']:.3f}")

# =============================================================================
# 9. MEAN-VARIANCE SPANNING TEST (H1)
# =============================================================================
print("\n" + "=" * 60)
print("SPANNING TEST (Huberman-Kandel)")
print("=" * 60)

# Test: does adding BTC to {Eq, Bond, Gold} improve the efficient frontier?
# H0: BTC is spanned by {Eq, Bond, Gold}
# Regression: r_BTC = alpha + beta1*r_Eq + beta2*r_Bond + beta3*r_Gold + eps
# Test: alpha=0 AND sum(betas)=1

Y = ret['Bitcoin'].values
X = ret[['Equities', 'Bonds', 'Gold']].values
X_const = np.column_stack([np.ones(len(X)), X])

# OLS
beta_hat = np.linalg.lstsq(X_const, Y, rcond=None)[0]
resid = Y - X_const @ beta_hat
n, k = X_const.shape
sigma2 = np.sum(resid**2) / (n - k)
cov_beta = sigma2 * np.linalg.inv(X_const.T @ X_const)

alpha = beta_hat[0]
betas = beta_hat[1:]
alpha_se = np.sqrt(cov_beta[0, 0])
t_alpha = alpha / alpha_se
p_alpha = 2 * (1 - stats.t.cdf(abs(t_alpha), n - k))

# R-squared
ss_res = np.sum(resid**2)
ss_tot = np.sum((Y - Y.mean())**2)
r_squared = 1 - ss_res / ss_tot

# Joint test: alpha=0 AND sum(betas)=1
# Constraint matrix: R*beta = r
# R = [[1, 0, 0, 0],   r = [0,
#      [0, 1, 1, 1]]        1]
R = np.array([[1, 0, 0, 0],
              [0, 1, 1, 1]])
r_vec = np.array([0, 1])
Rb_r = R @ beta_hat - r_vec
F_stat = (Rb_r @ np.linalg.inv(R @ cov_beta @ R.T) @ Rb_r) / 2
p_spanning = 1 - stats.f.cdf(F_stat, 2, n - k)

print(f"  Alpha (monthly): {alpha:.6f} (t={t_alpha:.3f}, p={p_alpha:.4f})")
print(f"  Betas: Eq={betas[0]:.4f}, Bond={betas[1]:.4f}, Gold={betas[2]:.4f}")
print(f"  Sum of betas: {betas.sum():.4f}")
print(f"  R-squared: {r_squared:.4f}")
print(f"  Spanning F-test: F={F_stat:.3f}, p={p_spanning:.4f}")
if p_spanning < 0.05:
    print("  => REJECT spanning at 5% (BTC adds to frontier)")
else:
    print("  => FAIL TO REJECT spanning (BTC does NOT significantly improve frontier)")

spanning_results = {
    'alpha': alpha, 't_alpha': t_alpha, 'p_alpha': p_alpha,
    'beta_eq': betas[0], 'beta_bond': betas[1], 'beta_gold': betas[2],
    'sum_betas': betas.sum(), 'R2': r_squared,
    'F_spanning': F_stat, 'p_spanning': p_spanning
}

# =============================================================================
# 10. ENTROPY SENSITIVITY ANALYSIS (H3)
# =============================================================================
print("\n" + "=" * 60)
print("ENTROPY SENSITIVITY (H3)")
print("=" * 60)

# Mean-Variance-Entropy: max w'mu - (lambda/2)*w'Sigma*w + gamma * H(w)
# H(w) = -sum(w * log(w))  (Shannon entropy)
# Vary gamma from 0 to gamma_max

mu = ret.mean().values * 12
Sigma = ret.cov().values * 12

def mv_entropy_portfolio(mu, Sigma, gamma, n_assets):
    """Optimize: max w'mu - 0.5*w'Sigma*w + gamma*H(w), s.t. sum(w)=1, w>=0"""
    def neg_obj(w):
        mv = w @ mu - 0.5 * w @ Sigma @ w
        # Entropy (avoid log(0))
        w_safe = np.maximum(w, 1e-12)
        entropy = -np.sum(w_safe * np.log(w_safe))
        return -(mv + gamma * entropy)
    
    w0 = np.ones(n_assets) / n_assets
    bounds = [(0.001, 1.0)] * n_assets
    cons = {'type': 'eq', 'fun': lambda w: np.sum(w) - 1}
    
    result = minimize(neg_obj, w0, method='SLSQP', bounds=bounds, constraints=cons,
                      options={'maxiter': 1000, 'ftol': 1e-12})
    return result.x if result.success else w0

def diversification_ratio(w, Sigma):
    """Choueifaty-Coignard diversification ratio"""
    port_vol = np.sqrt(w @ Sigma @ w)
    weighted_vols = np.sum(w * np.sqrt(np.diag(Sigma)))
    return weighted_vols / port_vol if port_vol > 0 else 1.0

def shannon_entropy(w):
    w_safe = np.maximum(w, 1e-12)
    return -np.sum(w_safe * np.log(w_safe))

n_assets = len(assets_wg)
gammas = np.linspace(0, 0.05, 20)
entropy_results = []

for g in gammas:
    w_opt = mv_entropy_portfolio(mu, Sigma, g, n_assets)
    port_ret = w_opt @ mu
    port_vol = np.sqrt(w_opt @ Sigma @ w_opt)
    sharpe = port_ret / port_vol if port_vol > 0 else 0
    div_ratio = diversification_ratio(w_opt, Sigma)
    ent = shannon_entropy(w_opt)
    
    entropy_results.append({
        'gamma': g,
        'Sharpe': sharpe,
        'Div Ratio': div_ratio,
        'Entropy': ent,
        'w_Eq': w_opt[0], 'w_Bond': w_opt[1], 'w_Gold': w_opt[2], 'w_BTC': w_opt[3],
        'Port Vol (%)': port_vol * 100,
    })

ent_df = pd.DataFrame(entropy_results)
print(ent_df[['gamma','Sharpe','Div Ratio','Entropy','w_BTC','w_Eq']].to_string(index=False))
ent_df.to_csv(TAB / 'table7_entropy_sensitivity.csv', index=False)

# =============================================================================
# 11. DCC-GARCH-STYLE DYNAMIC CORRELATIONS (simplified)
# =============================================================================
print("\n" + "=" * 60)
print("EWMA DYNAMIC CORRELATIONS (DCC proxy)")
print("=" * 60)

# Use EWMA with lambda=0.94 as DCC proxy (standard RiskMetrics)
lam = 0.94
pairs = [('Bitcoin','Equities'), ('Bitcoin','Bonds'), ('Bitcoin','Gold')]
dcc_results = {}

for a1, a2 in pairs:
    r1 = ret[a1].values
    r2 = ret[a2].values
    n = len(r1)
    
    # EWMA variance and covariance
    var1 = np.zeros(n)
    var2 = np.zeros(n)
    cov12 = np.zeros(n)
    var1[0] = r1[0]**2
    var2[0] = r2[0]**2
    cov12[0] = r1[0] * r2[0]
    
    for t in range(1, n):
        var1[t] = lam * var1[t-1] + (1-lam) * r1[t]**2
        var2[t] = lam * var2[t-1] + (1-lam) * r2[t]**2
        cov12[t] = lam * cov12[t-1] + (1-lam) * r1[t] * r2[t]
    
    dyn_corr = cov12 / (np.sqrt(var1) * np.sqrt(var2) + 1e-12)
    dcc_results[f'{a1}-{a2}'] = dyn_corr
    
    # Stats
    dc = pd.Series(dyn_corr)
    print(f"  {a1}-{a2}: min={dc.min():.3f}, max={dc.max():.3f}, "
          f"mean={dc.mean():.3f}, last={dc.iloc[-1]:.3f}")

# =============================================================================
# 12. BOOTSTRAP SHARPE RATIO DIFFERENCE TEST
# =============================================================================
print("\n" + "=" * 60)
print("BOOTSTRAP SHARPE DIFFERENCE (Ledoit-Wolf style)")
print("=" * 60)

def bootstrap_sharpe_diff(r1, r2, n_boot=10000):
    """Test H0: Sharpe(r1) = Sharpe(r2) via circular block bootstrap"""
    n = len(r1)
    block_size = max(1, int(np.sqrt(n)))
    
    sr1 = r1.mean() / r1.std() * np.sqrt(12)
    sr2 = r2.mean() / r2.std() * np.sqrt(12)
    obs_diff = sr1 - sr2
    
    diffs = np.zeros(n_boot)
    for b in range(n_boot):
        # Block bootstrap
        indices = []
        while len(indices) < n:
            start = np.random.randint(0, n)
            indices.extend(range(start, min(start + block_size, n)))
        indices = np.array(indices[:n])
        
        b_r1 = r1.iloc[indices].values
        b_r2 = r2.iloc[indices].values
        
        bs1 = b_r1.mean() / b_r1.std() * np.sqrt(12)
        bs2 = b_r2.mean() / b_r2.std() * np.sqrt(12)
        diffs[b] = bs1 - bs2
    
    # Center the distribution
    diffs_centered = diffs - diffs.mean() + obs_diff
    p_value = np.mean(np.abs(diffs_centered - obs_diff) >= np.abs(obs_diff))
    
    return obs_diff, p_value, diffs

np.random.seed(42)

# Test: Portfolio A vs Portfolio B
diff_ab, p_ab, _ = bootstrap_sharpe_diff(port_a, port_b, 5000)
print(f"  A vs B: Sharpe diff = {diff_ab:.4f}, p = {p_ab:.4f}")

# Test: Portfolio C2 vs Portfolio B
diff_cb, p_cb, _ = bootstrap_sharpe_diff(port_c2, port_b, 5000)
print(f"  C2 (Trend) vs B: Sharpe diff = {diff_cb:.4f}, p = {p_cb:.4f}")

# =============================================================================
# 13. FIGURES
# =============================================================================
print("\n" + "=" * 60)
print("GENERATING FIGURES")
print("=" * 60)

plt.rcParams.update({
    'font.size': 10,
    'axes.titlesize': 12,
    'axes.labelsize': 10,
    'figure.facecolor': 'white',
    'axes.facecolor': 'white',
    'axes.grid': True,
    'grid.alpha': 0.3,
})

colors = {'dark': '#003B4D', 'mid': '#4F6D7A', 'gold': '#C7B08A', 'light': '#9AA5B1', 'red': '#A0522D'}

# ── Figure 1: Rolling correlations (60M) ────────────────────────────────────
fig, ax = plt.subplots(figsize=(10, 5))
dates = corr_df['Date']
ax.plot(dates, corr_df['btc_eq_60'], label='BTC vs Equities', color=colors['dark'], lw=2)
ax.plot(dates, corr_df['btc_fi_60'], label='BTC vs Bonds', color=colors['mid'], lw=2)
ax.plot(dates, corr_df['btc_gold_60'], label='BTC vs Gold', color=colors['gold'], lw=2)
ax.axhline(0, color='grey', lw=0.8, ls='--')
ax.set_ylabel('Correlation')
ax.set_title('Rolling 60-Month Correlations of Bitcoin with Traditional Assets')
ax.legend(frameon=False, ncol=3)
ax.xaxis.set_major_locator(mdates.YearLocator(1))
ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y'))
plt.tight_layout()
plt.savefig(FIG / 'fig1_rolling_correlations.pdf', dpi=300, bbox_inches='tight')
plt.savefig(FIG / 'fig1_rolling_correlations.png', dpi=300, bbox_inches='tight')
plt.close()

# ── Figure 2: EWMA dynamic correlations ─────────────────────────────────────
fig, ax = plt.subplots(figsize=(10, 5))
dates_ret = ret_wg.set_index('Date').index[:len(ret)]
for (a1, a2), col in zip(pairs, [colors['dark'], colors['mid'], colors['gold']]):
    label = f'BTC vs {a2}'
    ax.plot(dates_ret, dcc_results[f'{a1}-{a2}'], label=label, color=col, lw=1.5, alpha=0.85)
ax.axhline(0, color='grey', lw=0.8, ls='--')

# Shade crisis windows
for name, (s, e) in crisis_windows.items():
    ax.axvspan(pd.Timestamp(s), pd.Timestamp(e), alpha=0.15, color='red')

ax.set_ylabel('EWMA Correlation (λ=0.94)')
ax.set_title('Dynamic Conditional Correlations with Crisis Windows')
ax.legend(frameon=False, ncol=3, fontsize=9)
ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y'))
plt.tight_layout()
plt.savefig(FIG / 'fig2_ewma_correlations.pdf', dpi=300, bbox_inches='tight')
plt.savefig(FIG / 'fig2_ewma_correlations.png', dpi=300, bbox_inches='tight')
plt.close()

# ── Figure 3: Risk attribution bar chart ─────────────────────────────────────
fig, ax = plt.subplots(figsize=(8, 4.5))
x = np.arange(len(assets_wg))
width = 0.35
ax.bar(x - width/2, w_wg * 100, width, label='Portfolio Weight', color=colors['gold'])
ax.bar(x + width/2, rc_pct * 100, width, label='Risk Contribution', color=colors['dark'])
ax.set_xticks(x)
ax.set_xticklabels(assets_wg)
ax.set_ylabel('Percent (%)')
ax.set_title('Weight vs Risk Contribution (60/35/4/1 Portfolio)')
ax.legend(frameon=False)
plt.tight_layout()
plt.savefig(FIG / 'fig3_risk_attribution.pdf', dpi=300, bbox_inches='tight')
plt.savefig(FIG / 'fig3_risk_attribution.png', dpi=300, bbox_inches='tight')
plt.close()

# ── Figure 4: Var-to-Weight Multiple ─────────────────────────────────────────
vtw_vals = rc_pct / w_wg
fig, ax = plt.subplots(figsize=(8, 4.5))
bar_colors = [colors['mid'], colors['light'], colors['gold'], colors['dark']]
ax.bar(assets_wg, vtw_vals, color=bar_colors)
ax.axhline(1.0, color='red', ls='--', lw=1.2, label='Neutral (1.0x)')
ax.set_ylabel('Var-to-Weight Multiple')
ax.set_title('Risk Budget Efficiency — Var-to-Weight Ratio')
ax.legend(frameon=False)
plt.tight_layout()
plt.savefig(FIG / 'fig4_var_to_weight.pdf', dpi=300, bbox_inches='tight')
plt.savefig(FIG / 'fig4_var_to_weight.png', dpi=300, bbox_inches='tight')
plt.close()

# ── Figure 5: Rolling risk contributions ─────────────────────────────────────
fig, ax = plt.subplots(figsize=(10, 5))
rrc = rrc_wg.dropna(subset=['Bitcoin'])
ax.plot(rrc['Date'], rrc['Bitcoin'] * 100, label='Bitcoin', color=colors['dark'], lw=2)
ax.plot(rrc['Date'], rrc['Gold'] * 100, label='Gold', color=colors['gold'], lw=2)
ax.set_ylabel('Risk Contribution (%)')
ax.set_title('Rolling 60-Month Risk Contributions — Bitcoin vs Gold')
ax.legend(frameon=False)
ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y'))
plt.tight_layout()
plt.savefig(FIG / 'fig5_rolling_risk_contrib.pdf', dpi=300, bbox_inches='tight')
plt.savefig(FIG / 'fig5_rolling_risk_contrib.png', dpi=300, bbox_inches='tight')
plt.close()

# ── Figure 6: Annualized volatilities comparison ────────────────────────────
fig, ax = plt.subplots(figsize=(8, 4.5))
vols = np.sqrt(np.diag(Sigma)) * 100
ax.bar(assets_wg, vols, color=bar_colors)
ax.set_ylabel('Annualized Volatility (%)')
ax.set_title('Annualized Volatilities — Asset Comparison')
plt.tight_layout()
plt.savefig(FIG / 'fig6_volatilities.pdf', dpi=300, bbox_inches='tight')
plt.savefig(FIG / 'fig6_volatilities.png', dpi=300, bbox_inches='tight')
plt.close()

# ── Figure 7: Entropy sensitivity (Sharpe vs Div Ratio) ─────────────────────
fig, ax1 = plt.subplots(figsize=(10, 5))
ax2 = ax1.twinx()
ax1.plot(ent_df['gamma'], ent_df['Sharpe'], color=colors['dark'], lw=2, label='Sharpe Ratio')
ax2.plot(ent_df['gamma'], ent_df['Div Ratio'], color=colors['gold'], lw=2, ls='--', label='Diversification Ratio')
ax1.set_xlabel('Entropy Penalty (γ)')
ax1.set_ylabel('Sharpe Ratio', color=colors['dark'])
ax2.set_ylabel('Diversification Ratio', color=colors['gold'])
ax1.set_title('Entropy Penalty Sensitivity — Sharpe vs Diversification')
lines1, labels1 = ax1.get_legend_handles_labels()
lines2, labels2 = ax2.get_legend_handles_labels()
ax1.legend(lines1 + lines2, labels1 + labels2, frameon=False)
plt.tight_layout()
plt.savefig(FIG / 'fig7_entropy_sensitivity.pdf', dpi=300, bbox_inches='tight')
plt.savefig(FIG / 'fig7_entropy_sensitivity.png', dpi=300, bbox_inches='tight')
plt.close()

# ── Figure 8: Cumulative wealth paths ────────────────────────────────────────
fig, ax = plt.subplots(figsize=(10, 5))
for pname, r, col, ls in [
    ('A: Traditional', port_a, colors['light'], '-'),
    ('B: Multi-Asset +BTC', port_b, colors['dark'], '-'),
    ('C2: Trend BTC', port_c2, colors['gold'], '--'),
]:
    cum = (1 + r).cumprod()
    ax.plot(dates_ret[:len(cum)], cum.values, label=pname, color=col, ls=ls, lw=2)

# Shade crisis windows
for name, (s, e) in crisis_windows.items():
    ax.axvspan(pd.Timestamp(s), pd.Timestamp(e), alpha=0.1, color='red')

ax.set_ylabel('Cumulative Wealth (starting = 1)')
ax.set_title('Cumulative Performance — Traditional vs Multi-Asset vs Standalone BTC')
ax.legend(frameon=False)
ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y'))
plt.tight_layout()
plt.savefig(FIG / 'fig8_cumulative_wealth.pdf', dpi=300, bbox_inches='tight')
plt.savefig(FIG / 'fig8_cumulative_wealth.png', dpi=300, bbox_inches='tight')
plt.close()

# ── Figure 9: BTC weight in entropy-optimal portfolio vs gamma ───────────────
fig, ax = plt.subplots(figsize=(10, 5))
ax.plot(ent_df['gamma'], ent_df['w_BTC'] * 100, color=colors['dark'], lw=2, label='Bitcoin')
ax.plot(ent_df['gamma'], ent_df['w_Eq'] * 100, color=colors['mid'], lw=2, label='Equities')
ax.plot(ent_df['gamma'], ent_df['w_Bond'] * 100, color=colors['light'], lw=2, label='Bonds')
ax.plot(ent_df['gamma'], ent_df['w_Gold'] * 100, color=colors['gold'], lw=2, label='Gold')
ax.set_xlabel('Entropy Penalty (γ)')
ax.set_ylabel('Optimal Weight (%)')
ax.set_title('Entropy Penalty Effect on Optimal Weights')
ax.legend(frameon=False)
plt.tight_layout()
plt.savefig(FIG / 'fig9_entropy_weights.pdf', dpi=300, bbox_inches='tight')
plt.savefig(FIG / 'fig9_entropy_weights.png', dpi=300, bbox_inches='tight')
plt.close()

print(f"\nAll figures saved to {FIG}/")
print(f"All tables saved to {TAB}/")

# =============================================================================
# 14. COLLECT ALL RESULTS FOR LATEX
# =============================================================================
results_summary = {
    'sample_start': str(meta.get('actual_start', '')),
    'sample_end': str(meta.get('actual_end', '')),
    'btc_start': str(meta.get('bitcoin_start_date', '')),
    'n_months': len(ret),
    'btc_ann_vol': round(np.sqrt(Sigma[3,3]) * 100, 1),
    'eq_ann_vol': round(np.sqrt(Sigma[0,0]) * 100, 1),
    'bond_ann_vol': round(np.sqrt(Sigma[1,1]) * 100, 1),
    'gold_ann_vol': round(np.sqrt(Sigma[2,2]) * 100, 1),
    'btc_weight_pct': 1.0,
    'btc_risk_contrib_pct': round(rc_pct[3] * 100, 1),
    'btc_vtw': round(vtw_vals[3], 2),
    'gold_vtw': round(vtw_vals[2], 2),
    'corr_btc_eq_full': round(ret['Bitcoin'].corr(ret['Equities']), 3),
    'corr_btc_bond_full': round(ret['Bitcoin'].corr(ret['Bonds']), 3),
    'corr_btc_gold_full': round(ret['Bitcoin'].corr(ret['Gold']), 3),
    'spanning_F': round(F_stat, 3),
    'spanning_p': round(p_spanning, 4),
    'spanning_alpha': round(alpha * 12 * 100, 2),  # annualized alpha in %
    'spanning_R2': round(r_squared, 4),
    'sharpe_A': round(compute_metrics(port_a, 'A')['Sharpe'], 3),
    'sharpe_B': round(compute_metrics(port_b, 'B')['Sharpe'], 3),
    'sharpe_C2': round(compute_metrics(port_c2, 'C2')['Sharpe'], 3),
    'bootstrap_AB_p': round(p_ab, 4),
    'bootstrap_CB_p': round(p_cb, 4),
    'entropy_sharpe_gamma0': round(ent_df.iloc[0]['Sharpe'], 3),
    'entropy_sharpe_gammamax': round(ent_df.iloc[-1]['Sharpe'], 3),
    'entropy_div_gamma0': round(ent_df.iloc[0]['Div Ratio'], 3),
    'entropy_div_gammamax': round(ent_df.iloc[-1]['Div Ratio'], 3),
}

with open(OUT / 'results_summary.json', 'w') as f:
    json.dump(results_summary, f, indent=2, default=str)

print("\n" + "=" * 60)
print("RESULTS SUMMARY")
print("=" * 60)
for k, v in results_summary.items():
    print(f"  {k}: {v}")

print("\n[OK] ALL COMPUTATIONS COMPLETE")

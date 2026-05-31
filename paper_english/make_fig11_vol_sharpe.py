"""
fig11: Volatility vs same-window Sharpe — BTC vs ACWI.
Reproduces (and stress-tests) the relationship in the uploaded scatter (Image 2).

WHY THE CAVEATS MATTER (read before putting this in the paper):
  1. CONTEMPORANEOUS, NOT PREDICTIVE. A positive vol -> same-window-Sharpe slope
     for BTC is a *description* of realized history (high-vol windows were the
     2017 and 2020-21 bull runs), NOT a tradable signal. The lottery/skewness
     literature predicts the OPPOSITE for FORWARD returns (the MAX effect /
     overpricing). Panel (c) below computes the forward-Sharpe version so you
     can show the sign weakens or flips, and say so openly.
  2. OVERLAPPING WINDOWS. 60-month windows over ~109 months give < 2 independent
     observations; consecutive points are nearly identical. Treat the scatter as
     illustrative only. Panel (b) repeats with NON-overlapping windows so the
     reader can see how little independent information there is.

INPUT: a monthly *simple* returns DataFrame indexed by month-end date, with
columns at least {'bitcoin', 'equity_acwi'}. Point load_returns() at whichever
workbook holds the raw monthly returns (bbg-data.xlsx / the master file).
"""
import numpy as np
import pandas as pd
import matplotlib.pyplot as plt
import matplotlib.dates as mdates

NAVY = '#001F3F'
WINDOW = 60          # months, to match the uploaded chart
RF = 0.0             # Sharpe computed with rf = 0 (return p.a. / vol p.a.)

# --------------------------------------------------------------------------- #
def load_returns(path='bbg-data.xlsx'):
    """
    TODO: adapt to the actual sheet/columns of your raw-returns workbook.
    Must return a DataFrame indexed by month-end Timestamp with monthly simple
    returns in columns 'bitcoin' and 'equity_acwi' (add others if wanted).
    Example skeleton:
        raw = pd.read_excel(path, sheet_name='returns', engine='openpyxl')
        raw['Date'] = pd.to_datetime(raw['Date'])
        return raw.set_index('Date')[['bitcoin', 'equity_acwi']].astype(float)
    """
    raise NotImplementedError("Point load_returns() at the raw monthly returns.")

# --------------------------------------------------------------------------- #
def rolling_vol_sharpe(r, window, overlapping=True, forward=False):
    """Annualized vol and same-window (or forward) Sharpe for one return series."""
    r = r.dropna()
    rows = []
    idx = range(len(r) - window + 1) if overlapping else range(0, len(r) - window + 1, window)
    for s in idx:
        win = r.iloc[s:s + window]
        vol = win.std(ddof=1) * np.sqrt(12)
        if forward:
            f = r.iloc[s + window: s + 2 * window]
            if len(f) < window:        # not enough forward data
                continue
            mean_a = f.mean() * 12
            vol_f = f.std(ddof=1) * np.sqrt(12)
            sharpe = (mean_a - RF) / vol_f if vol_f > 0 else np.nan
        else:
            mean_a = win.mean() * 12
            sharpe = (mean_a - RF) / vol if vol > 0 else np.nan
        rows.append((win.index[-1], vol, sharpe))
    return pd.DataFrame(rows, columns=['date', 'vol', 'sharpe']).dropna()

def _scatter(ax, df, title):
    if len(df) == 0:
        ax.text(0.5, 0.5, 'insufficient data', ha='center', va='center'); return
    c = mdates.date2num(df['date'])
    sc = ax.scatter(df['vol'] * 100, df['sharpe'], c=c, cmap='viridis', s=42,
                    edgecolor='white', linewidth=0.4)
    if len(df) >= 3:                                  # OLS guide line
        b, a = np.polyfit(df['vol'] * 100, df['sharpe'], 1)
        xs = np.linspace((df['vol'] * 100).min(), (df['vol'] * 100).max(), 50)
        ax.plot(xs, a + b * xs, color=NAVY, lw=2, ls='--')
        rho = df['vol'].corr(df['sharpe'])
        ax.text(0.04, 0.93, f"slope={b:+.2f}   $\\rho$={rho:+.2f}   n={len(df)}",
                transform=ax.transAxes, fontsize=9, color=NAVY, va='top')
    ax.set_title(title, color=NAVY, fontsize=11)
    ax.set_xlabel(f'{WINDOW}M annualized volatility (%)', color=NAVY)
    ax.set_ylabel(f'same-window Sharpe (rf=0)', color=NAVY)
    for sp in ['top', 'right']:
        ax.spines[sp].set_visible(False)
    return sc

# --------------------------------------------------------------------------- #
def main():
    ret = load_returns()
    for asset, label in [('bitcoin', 'Bitcoin'), ('equity_acwi', 'MSCI ACWI')]:
        fig, axes = plt.subplots(1, 3, figsize=(15, 4.6))
        a = rolling_vol_sharpe(ret[asset], WINDOW, overlapping=True,  forward=False)
        b = rolling_vol_sharpe(ret[asset], WINDOW, overlapping=False, forward=False)
        c = rolling_vol_sharpe(ret[asset], WINDOW, overlapping=True,  forward=True)
        _scatter(axes[0], a, f'{label}: vol vs same-window Sharpe (overlapping)')
        _scatter(axes[1], b, f'{label}: NON-overlapping windows (independent obs)')
        _scatter(axes[2], c, f'{label}: vol vs FORWARD-window Sharpe')
        fig.suptitle(f'{label} — realized {WINDOW}M volatility and Sharpe',
                     color=NAVY, fontweight='bold', y=1.02)
        plt.tight_layout()
        out = f'figures/fig11_vol_sharpe_{asset}.png'
        plt.savefig(out, dpi=200, bbox_inches='tight'); plt.close()
        print('wrote', out, '| overlapping rho =',
              round(a['vol'].corr(a['sharpe']), 3) if len(a) else 'na',
              '| forward rho =',
              round(c['vol'].corr(c['sharpe']), 3) if len(c) else 'na')

if __name__ == '__main__':
    main()

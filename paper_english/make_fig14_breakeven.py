"""Forward-looking break-even Bitcoin return under Smith (2019) Sharpe Ratio Ratio.
Reproduces fig14 from the paper. Inputs match the Mai 2026 Commerzbank white paper
so the two documents are numerically consistent."""
import numpy as np, matplotlib.pyplot as plt
NAVY='#001F3F'; ACCENT='#C7A24A'
rf, sig_btc, sig_pf, sr_pf, rho_hist = 0.0215, 0.55, 0.0851, 0.74, 0.31
def be_marginal(rho): return rf + sr_pf*sig_btc*rho
def be_for_w(rho, w=0.01):
    k = (w/(1-w))*(sig_btc/sig_pf); srr = (rho+k)/(1+k*rho)
    return rf + srr*sr_pf*sig_btc
rho = np.linspace(0,1,200)
m, w = be_marginal(rho)*100, np.array([be_for_w(r) for r in rho])*100
fig, ax = plt.subplots(figsize=(8.0, 5.0))
ax.plot(rho, w, color=NAVY, lw=2.6, label=r'required return at $w_{BTC}=1\%$')
ax.plot(rho, m, color=ACCENT, lw=2.2, ls='--', label='marginal break-even ($w \\to 0$)')
mh = be_for_w(rho_hist)*100
ax.scatter([rho_hist],[mh], s=80, color=NAVY, zorder=5, edgecolor='white', linewidth=1.2)
ax.annotate(f"historical $\\rho$ = 0.31\n→ {mh:.1f}% required",
            xy=(rho_hist, mh), xytext=(0.46, 12),
            fontsize=10.5, color=NAVY, ha='left',
            arrowprops=dict(arrowstyle='->', color=NAVY, lw=1.3))
ax.set_xlabel(r'assumed correlation $\rho$(BTC, portfolio)', color=NAVY)
ax.set_ylabel('required Bitcoin return, % p.a.', color=NAVY)
ax.set_title('Forward-Looking Break-Even: Required BTC Return by Correlation',
             color=NAVY, fontweight='bold')
ax.set_xlim(0,1); ax.set_ylim(0,45)
for s in ['top','right']: ax.spines[s].set_visible(False)
ax.legend(frameon=False, loc='upper left')
fig.tight_layout(); fig.savefig('figures/fig14_breakeven.png', dpi=200, bbox_inches='tight')

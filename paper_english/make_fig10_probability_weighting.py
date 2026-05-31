import numpy as np
import matplotlib.pyplot as plt
from matplotlib import font_manager

NAVY = '#001F3F'
GOLD = '#C7A24A'
GREY = '#9AA5B1'

# Tversky-Kahneman (1992) cumulative prospect theory weighting function for gains
def w(p, g):
    return p**g / ((p**g + (1-p)**g)**(1.0/g))

p = np.linspace(1e-4, 1-1e-4, 1000)
gamma = 0.61  # TK1992 gains estimate
wp = w(p, gamma)

fig, ax = plt.subplots(figsize=(7.2, 5.6))

# 45-degree reference (objective probability)
ax.plot([0,1],[0,1], color=GREY, lw=1.6, ls='--', label='Objective probability (45°)')

# weighting function
ax.plot(p, wp, color=NAVY, lw=3.0, label=r'Decision weight $w(p)$, $\gamma=0.61$')

# shade region where small probabilities are OVERWEIGHTED (w(p) > p)
cross = p[np.argmin(np.abs(wp - p))]
mask = (p <= cross)
ax.fill_between(p[mask], p[mask], wp[mask], color=GOLD, alpha=0.30, lw=0)

# marker for Bitcoin's salient right-tail gain (small objective prob, large overweight)
p_btc = 0.05
ax.scatter([p_btc],[w(p_btc, gamma)], s=90, color=NAVY, zorder=5, edgecolor='white', linewidth=1.2)
ax.annotate("Salient large-gain event\n(e.g. Bitcoin right tail):\nsmall $p$, overweighted",
            xy=(p_btc, w(p_btc, gamma)), xytext=(0.22, 0.50),
            fontsize=10.5, color=NAVY, ha='left', va='center',
            arrowprops=dict(arrowstyle='->', color=NAVY, lw=1.4))

ax.text(0.085, 0.205, "Overweighting\nof small probabilities", fontsize=9.5,
        color='#7a6320', ha='left', va='center', style='italic')

ax.set_xlim(0,1); ax.set_ylim(0,1)
ax.set_xlabel('Objective probability  $p$', fontsize=12, color=NAVY)
ax.set_ylabel('Decision weight  $w(p)$', fontsize=12, color=NAVY)
ax.set_title('Cumulative Prospect-Theory Probability Weighting', fontsize=13, color=NAVY, fontweight='bold', pad=12)
ax.set_xticks(np.arange(0,1.01,0.2)); ax.set_yticks(np.arange(0,1.01,0.2))
ax.tick_params(colors=NAVY, labelsize=10)
for s in ['top','right']:
    ax.spines[s].set_visible(False)
for s in ['left','bottom']:
    ax.spines[s].set_color(NAVY)
ax.legend(frameon=False, fontsize=10, loc='lower right')
ax.set_aspect('equal', adjustable='box')
plt.tight_layout()
plt.savefig('figures/fig10_probability_weighting.png', dpi=220, bbox_inches='tight')
print("crossing point p* =", round(float(cross),3), "  w(0.05) =", round(float(w(0.05,gamma)),3))
print("saved figures/fig10_probability_weighting.png")

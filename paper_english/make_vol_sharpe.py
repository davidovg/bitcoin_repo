import pandas as pd, numpy as np
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from matplotlib.lines import Line2D

NAVY='#001F3F'; ACCENT='#C7A24A'
plt.rcParams.update({'font.size':11,'axes.edgecolor':NAVY,'axes.labelcolor':NAVY,
                     'xtick.color':NAVY,'ytick.color':NAVY,'text.color':NAVY})

WB='bitcoin_risk_attribution__1_.xlsx'  # workbook holding the monthly_returns sheet
ASSETS={'bitcoin':'Bitcoin','equity':'MSCI ACWI (equities)','gold':'Gold','bonds':'Bonds'}
COLS=['equity','bonds','gold','bitcoin']

raw=pd.read_excel(WB,'monthly_returns',header=None,engine='openpyxl')
d=raw.iloc[3:].copy(); d.columns=['Date']+COLS+['eq2','fi2','btc2'][:d.shape[1]-5]
d['Date']=pd.to_datetime(d['Date'],errors='coerce'); d=d.dropna(subset=['Date'])
for c in COLS: d[c]=pd.to_numeric(d[c],errors='coerce')
d=d.set_index('Date')[COLS].astype(float)

def rolling(series,win):
    rows=[]
    for i in range(len(series)-win+1):
        w=series.iloc[i:i+win]
        vol=w.std(ddof=1)*np.sqrt(12)
        sharpe=(w.mean()*12)/vol if vol>0 else np.nan
        rows.append((w.index[-1],vol,sharpe))
    return pd.DataFrame(rows,columns=['date','vol','sharpe']).set_index('date')

def slope_rho(df):
    x,y=df['vol'].values,df['sharpe'].values
    b=np.polyfit(x,y,1)[0]; r=np.corrcoef(x,y)[0,1]
    return b,r

def scatter(ax,df,title,annotate=True):
    c=mdates.date2num(df.index.to_pydatetime())
    sc=ax.scatter(df['vol']*100,df['sharpe'],c=c,cmap='Greens',s=46,
                  edgecolor=NAVY,linewidth=0.5,vmin=c.min(),vmax=c.max())
    b,r=slope_rho(df)
    xs=np.linspace(df['vol'].min()*100,df['vol'].max()*100,50)
    a=np.polyfit(df['vol']*100,df['sharpe'],1)
    ax.plot(xs,np.polyval(a,xs),color=NAVY,lw=2,ls='--')
    if annotate:
        ax.text(0.04,0.95,f"slope {b:+.2f}\n$\\rho$ {r:+.2f}",transform=ax.transAxes,
                va='top',ha='left',fontsize=10,
                bbox=dict(boxstyle='round',fc='white',ec=NAVY,alpha=0.85))
    ax.set_title(title,fontsize=12,fontweight='bold',color=NAVY)
    ax.set_xlabel('60M annualized volatility (%)')
    ax.set_ylabel('same-window 60M Sharpe (rf=0)')
    for s in ['top','right']: ax.spines[s].set_visible(False)
    return sc

# ===== fig11: headline reproduction BTC + ACWI =====
fig,axes=plt.subplots(1,2,figsize=(13,5.2))
for ax,a in zip(axes,['bitcoin','equity']):
    df=rolling(d[a],60); sc=scatter(ax,df,ASSETS[a])
cb=fig.colorbar(sc,ax=axes,fraction=0.046,pad=0.02)
cb.set_label('Window-end date'); 
loc=mdates.YearLocator(); cb.ax.yaxis.set_major_locator(loc); cb.ax.yaxis.set_major_formatter(mdates.DateFormatter('%Y'))
fig.suptitle('Realized 60-Month Volatility vs. Same-Window Sharpe',fontsize=14,fontweight='bold',color=NAVY,y=1.02)
fig.savefig('figures/fig11_vol_sharpe_btc_acwi.png',dpi=200,bbox_inches='tight'); plt.close()

# ===== fig12: all four assets 2x2 =====
fig,axes=plt.subplots(2,2,figsize=(13,10))
for ax,a in zip(axes.ravel(),COLS):  # equity,bonds,gold,bitcoin
    df=rolling(d[a],60); sc=scatter(ax,df,ASSETS[a])
fig.suptitle('Volatility vs. Same-Window 60M Sharpe — All Four Assets',fontsize=14,fontweight='bold',y=0.995)
fig.tight_layout(rect=[0,0,1,0.98])
fig.savefig('figures/fig12_vol_sharpe_allassets.png',dpi=200,bbox_inches='tight'); plt.close()

# ===== fig13: cross-asset slope summary, 60M vs 24M =====
res={}
for win in (60,24):
    res[win]={a:slope_rho(rolling(d[a],win)) for a in COLS}
fig,ax=plt.subplots(figsize=(9,5.2))
order=['bitcoin','gold','equity','bonds']
labels=[ASSETS[a].split(' ')[0] for a in order]
x=np.arange(len(order)); w=0.38
s60=[res[60][a][0] for a in order]; s24=[res[24][a][0] for a in order]
ax.bar(x-w/2,s60,w,label='60M windows',color=NAVY)
ax.bar(x+w/2,s24,w,label='24M windows',color=ACCENT)
ax.axhline(0,color=NAVY,lw=1)
for i,(v60,v24) in enumerate(zip(s60,s24)):
    ax.text(i-w/2,v60+(0.06 if v60>=0 else -0.06),f'{v60:+.1f}',ha='center',va='bottom' if v60>=0 else 'top',fontsize=9,color=NAVY)
    ax.text(i+w/2,v24+(0.06 if v24>=0 else -0.06),f'{v24:+.1f}',ha='center',va='bottom' if v24>=0 else 'top',fontsize=9,color='#6b5618')
ax.set_xticks(x); ax.set_xticklabels(labels)
ax.set_ylabel('OLS slope: Sharpe on volatility')
ax.set_title('Sign of the Volatility–Sharpe Relationship by Asset',fontsize=13,fontweight='bold')
ax.legend(frameon=False)
for s in ['top','right']: ax.spines[s].set_visible(False)
fig.tight_layout(); fig.savefig('figures/fig13_slope_summary.png',dpi=200,bbox_inches='tight'); plt.close()

# ===== numbers for paper / response =====
print("=== 60M overlapping windows: slope (Sharpe on vol) and rho ===")
for a in COLS:
    df=rolling(d[a],60); b,r=slope_rho(df)
    print(f"  {ASSETS[a]:24s} slope={b:+6.2f}  rho={r:+5.2f}  n={len(df)}  "
          f"vol[{df['vol'].min()*100:.0f}-{df['vol'].max()*100:.0f}%]  sharpe[{df['sharpe'].min():.2f}-{df['sharpe'].max():.2f}]")
print("\n=== 24M overlapping windows ===")
for a in COLS:
    df=rolling(d[a],24); b,r=slope_rho(df)
    print(f"  {ASSETS[a]:24s} slope={b:+6.2f}  rho={r:+5.2f}  n={len(df)}")
# effective independent windows
print(f"\nSample: {d.index.min().date()} to {d.index.max().date()}, {len(d)} months")
print(f"60M overlapping windows: {len(d)-60+1}; non-overlapping 60M windows: {len(d)//60}")

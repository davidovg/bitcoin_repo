import pandas as pd
import numpy as np

wb = 'bitcoin_risk_attribution.xlsx'

def parse_dual_portfolio_sheet(sheet, cols_left, cols_right):
    raw = pd.read_excel(wb, sheet_name=sheet, header=None, engine='openpyxl')
    data = raw.iloc[3:].copy().reset_index(drop=True)
    left = data.iloc[:, [0] + list(range(1, 1+len(cols_left)))].copy()
    left.columns = ['Date'] + cols_left
    right_start = 1 + len(cols_left)
    right = data.iloc[:, [0] + list(range(right_start, right_start+len(cols_right)))].copy()
    right.columns = ['Date'] + cols_right
    for df in [left, right]:
        df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
        df.dropna(subset=['Date'], inplace=True)
        for c in df.columns[1:]:
            df[c] = pd.to_numeric(df[c], errors='coerce')
        df.reset_index(drop=True, inplace=True)
    return left, right

def parse_simple_3col(sheet):
    raw = pd.read_excel(wb, sheet_name=sheet, header=None, engine='openpyxl')
    df = raw.iloc[3:, :3].copy()
    df.columns = ['asset', 'with_gold', 'without_gold']
    df = df.dropna(subset=['asset']).reset_index(drop=True)
    for c in ['with_gold', 'without_gold']:
        df[c] = pd.to_numeric(df[c], errors='coerce')
    return df

rrc_wg, rrc_ng = parse_dual_portfolio_sheet(
    'rolling_risk_contrib',
    ['Aktien', 'Anleihen', 'Gold', 'Bitcoin'],
    ['Aktien', 'Anleihen', 'Bitcoin']
)

rawcorr = pd.read_excel(wb, sheet_name='rolling_correlations', header=None, engine='openpyxl')
corr = rawcorr.iloc[3:, :7].copy()
corr.columns = ['Date','btc_eq_60','btc_fi_60','btc_gold_60','btc_eq_24','btc_fi_24','btc_gold_24']
corr['Date'] = pd.to_datetime(corr['Date'], errors='coerce')
corr = corr.dropna(subset=['Date']).reset_index(drop=True)
for c in corr.columns[1:]:
    corr[c] = pd.to_numeric(corr[c], errors='coerce')

latest = parse_simple_3col('latest_risk_contrib')
vtw = parse_simple_3col('var_to_weight')
ann = parse_simple_3col('annualized_std')

mapn = {'equtiy_acwi':'Aktien','fixed_income':'Anleihen','gold':'Gold','bitcoin':'Bitcoin'}
for df in [latest, vtw, ann]:
    df['asset'] = df['asset'].replace(mapn)

btc_wg = rrc_wg.dropna(subset=['Bitcoin'])[['Date','Bitcoin']]
btc_ng = rrc_ng.dropna(subset=['Bitcoin'])[['Date','Bitcoin']]
gold = rrc_wg.dropna(subset=['Gold'])[['Date','Gold']]

print('BTC wg start/end', btc_wg['Date'].min(), btc_wg['Date'].max(), 'n', len(btc_wg))
print('BTC wg min/max/mean/median', btc_wg['Bitcoin'].min(), btc_wg['Bitcoin'].max(), btc_wg['Bitcoin'].mean(), btc_wg['Bitcoin'].median())
print('BTC ng min/max/mean/median', btc_ng['Bitcoin'].min(), btc_ng['Bitcoin'].max(), btc_ng['Bitcoin'].mean(), btc_ng['Bitcoin'].median())
print('Gold min/max/mean/median', gold['Gold'].min(), gold['Gold'].max(), gold['Gold'].mean(), gold['Gold'].median())

for c in ['btc_eq_60','btc_fi_60','btc_gold_60']:
    s = corr[c].dropna()
    print(c, 'min', s.min(), 'max', s.max(), 'mean', s.mean(), 'last', s.iloc[-1], 'n', len(s))

print('\nlatest risk')
print(latest)
print('\nvtw')
print(vtw)
print('\nann')
print(ann)

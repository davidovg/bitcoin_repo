# Python-Codes aus der Unterhaltung

## 00_read_workbook_structure.py

```python
import pandas as pd
from pathlib import Path

# Workbook inspection used at the beginning
files = list(Path('.').glob('*.xlsx'))
print(files)
wb = files[0]
xl = pd.ExcelFile(wb, engine='openpyxl')
print(xl.sheet_names)
for s in xl.sheet_names:
    df = pd.read_excel(wb, sheet_name=s, engine='openpyxl')
    print('\nSHEET', s)
    print(df.head())
    print(df.columns)

```

## 01_compute_summaries.py

```python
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

```

## 02_generate_short_doc_with_charts.py

```python
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH
from pathlib import Path

wb = 'bitcoin_risk_attribution.xlsx'
template = 'Vorlage_DE_Paper.docx'

# ---------- Helpers ----------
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

def savefig(path):
    plt.tight_layout()
    plt.savefig(path, dpi=180, bbox_inches='tight')
    plt.close()

def pct(x, decimals=1):
    if pd.isna(x):
        return '–'
    return f"{x*100:.{decimals}f}%".replace('.', ',')

# ---------- Load data ----------
perf_wg, perf_ng = parse_dual_portfolio_sheet('indexed_performance', ['Aktien', 'Anleihen', 'Gold', 'Bitcoin'], ['Aktien', 'Anleihen', 'Bitcoin'])
rrc_wg, rrc_ng = parse_dual_portfolio_sheet('rolling_risk_contrib', ['Aktien', 'Anleihen', 'Gold', 'Bitcoin'], ['Aktien', 'Anleihen', 'Bitcoin'])
rawcorr = pd.read_excel(wb, sheet_name='rolling_correlations', header=None, engine='openpyxl')
corr = rawcorr.iloc[3:, :7].copy()
corr.columns = ['Date','btc_eq_60','btc_fi_60','btc_gold_60','btc_eq_24','btc_fi_24','btc_gold_24']
corr['Date'] = pd.to_datetime(corr['Date'], errors='coerce')
corr = corr.dropna(subset=['Date']).reset_index(drop=True)
for c in corr.columns[1:]:
    corr[c] = pd.to_numeric(corr[c], errors='coerce')
ann = parse_simple_3col('annualized_std')
latest = parse_simple_3col('latest_risk_contrib')
vtw = parse_simple_3col('var_to_weight')
raw_meta = pd.read_excel(wb, sheet_name='meta_info', engine='openpyxl')
meta = dict(zip(raw_meta['Parameter'], raw_meta['Value']))

mapping = {'equtiy_acwi':'Aktien', 'fixed_income':'Anleihen', 'gold':'Gold', 'bitcoin':'Bitcoin'}
for df in [ann, latest, vtw]:
    df['asset'] = df['asset'].replace(mapping)

# ---------- Charts ----------
chart_dir = Path('charts_btc')
chart_dir.mkdir(exist_ok=True)

weights_with = {'Bitcoin':0.01, 'Aktien':0.60, 'Anleihen':0.35, 'Gold':0.04}
assets1 = ['Aktien','Anleihen','Gold','Bitcoin']
wg_vals = [weights_with[a] for a in assets1]
wg_rc = [float(latest.loc[latest.asset==a,'with_gold'].iloc[0]) if len(latest.loc[latest.asset==a,'with_gold']) else np.nan for a in assets1]
fig, ax = plt.subplots(figsize=(8.2,4.5))
x = np.arange(len(assets1))
width = 0.36
ax.bar(x-width/2, np.array(wg_vals)*100, width, label='Gewicht', color='#C7B08A')
ax.bar(x+width/2, np.array(wg_rc)*100, width, label='Risikobeitrag', color='#003B4D')
ax.set_xticks(x)
ax.set_xticklabels(assets1)
ax.set_ylabel('in %')
ax.set_title('Portfolio mit Gold: Gewicht und Risikobeitrag')
ax.legend(frameon=False)
savefig(chart_dir/'chart1_gewicht_risiko.png')

ann_plot = ann.copy()
ann_plot['vol'] = ann_plot['with_gold'].fillna(ann_plot['without_gold'])
ann_plot = ann_plot[['asset','vol']].dropna()
order = ['Anleihen','Gold','Aktien','Bitcoin']
ann_plot['asset'] = pd.Categorical(ann_plot['asset'], categories=order, ordered=True)
ann_plot = ann_plot.sort_values('asset')
fig, ax = plt.subplots(figsize=(8.2,4.5))
ax.bar(ann_plot['asset'].astype(str), ann_plot['vol']*100, color=['#9AA5B1','#C7B08A','#4F6D7A','#003B4D'])
ax.set_ylabel('annualisierte Volatilität in %')
ax.set_title('Annualisierte Volatilitäten im Vergleich')
savefig(chart_dir/'chart2_vola.png')

rrc = rrc_wg[['Date','Bitcoin','Gold']].dropna(subset=['Bitcoin']).copy()
fig, ax = plt.subplots(figsize=(8.2,4.5))
ax.plot(rrc['Date'], rrc['Bitcoin']*100, label='Bitcoin', color='#003B4D', linewidth=2)
ax.plot(rrc['Date'], rrc['Gold']*100, label='Gold', color='#C7B08A', linewidth=2)
ax.set_ylabel('Risikobeitrag in %')
ax.set_title('Rollierende Risikobeiträge (60 Monate)')
ax.legend(frameon=False)
ax.xaxis.set_major_locator(mdates.YearLocator(1))
ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y'))
savefig(chart_dir/'chart3_roll_rc.png')

corr_plot = corr[['Date','btc_eq_60','btc_fi_60','btc_gold_60']].dropna(how='all', subset=['btc_eq_60','btc_fi_60','btc_gold_60']).copy()
fig, ax = plt.subplots(figsize=(8.2,4.5))
ax.plot(corr_plot['Date'], corr_plot['btc_eq_60'], label='Bitcoin vs. Aktien', color='#003B4D', linewidth=2)
ax.plot(corr_plot['Date'], corr_plot['btc_fi_60'], label='Bitcoin vs. Anleihen', color='#4F6D7A', linewidth=2)
ax.plot(corr_plot['Date'], corr_plot['btc_gold_60'], label='Bitcoin vs. Gold', color='#C7B08A', linewidth=2)
ax.axhline(0, color='grey', linewidth=0.8)
ax.set_ylabel('Korrelation')
ax.set_title('Rollierende Korrelationen (60 Monate)')
ax.legend(frameon=False, ncol=3, fontsize=9)
ax.xaxis.set_major_locator(mdates.YearLocator(1))
ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y'))
savefig(chart_dir/'chart4_roll_corr.png')

# ---------- Metrics for text ----------
latest_dict = {row['asset']:{'with':row['with_gold'],'without':row['without_gold']} for _,row in latest.iterrows()}
vtw_dict = {row['asset']:{'with':row['with_gold'],'without':row['without_gold']} for _,row in vtw.iterrows()}
ann_dict = {row['asset']: (row['with_gold'] if not pd.isna(row['with_gold']) else row['without_gold']) for _,row in ann.iterrows()}

# ---------- Revised shortened text ----------
title = 'Bitcoin im Portfolio-Kontext'
lead1 = ('Die Frage nach dem strategischen Nutzen von Bitcoin ist im Multi-Asset-Kontext vor allem eine Frage der Portfoliokonstruktion. Entscheidend ist nicht, ob ein Baustein nur klein gewichtet ist, sondern wie stark er das Gesamtrisiko des Portfolios prägt.')
lead2 = ('Die vorliegende Analyse basiert auf monatlichen Daten per Monatsultimo. Der betrachtete Zeitraum reicht vom 31. Dezember 2016 bis zum 31. Dezember 2025; Bitcoin wird ab dem 31. Januar 2017 berücksichtigt. Neben einer statischen Betrachtung liegen rollierende 60-Monats-Schätzungen vor. Die Leitfrage lautet daher: Liefert Bitcoin im ausgewogenen Multi-Asset-Portfolio einen überzeugenden risikoadjustierten Mehrwert?')
sec1_h = 'Gewicht und Risiko sind nicht dasselbe'
sec1_p1 = ('Die Datei stellt zwei Referenzportfolios gegenüber: ein Portfolio mit Gold und ein Portfolio ohne Gold. In beiden Fällen beträgt das Bitcoin-Gewicht 1,0 %, während Aktien mit 60,0 % und Anleihen mit 35,0 % beziehungsweise 39,0 % den Kern der Allokation bilden. Im Portfolio mit Gold kommt zusätzlich eine Goldquote von 4,0 % hinzu.')
sec1_p2 = (f'Der aktuelle Risiko-Beitrag von Bitcoin liegt dennoch in beiden Portfolios bei rund {pct(latest_dict["Bitcoin"]["with"])} beziehungsweise {pct(latest_dict["Bitcoin"]["without"])}. Damit beansprucht Bitcoin etwa den vierfachen Anteil am Gesamtrisiko, den sein Kapitalgewicht vermuten lässt. Aus Portfoliosicht ist eine 1-%-Beimischung damit keineswegs unbedeutend.')
sec2_h = 'Risiko-Budget-Effizienz'
sec2_p1 = (f'Dieser Befund wird durch die Kennzahl „Var-to-Weight-Multiple“ bestätigt. Für Bitcoin liegt sie zuletzt bei rund {vtw_dict["Bitcoin"]["with"]:.2f}x im Portfolio mit Gold und {vtw_dict["Bitcoin"]["without"]:.2f}x im Portfolio ohne Gold. Ein Baustein mit einem solchen Profil bindet deutlich mehr Risikobudget, als sein Portfolioanteil erwarten lässt.')
sec2_p2 = ('Für eine ausgewogene strategische Allokation ist das relevant. Ein Asset mit kleinem Gewicht kann nur dann effizient sein, wenn seine Diversifikationseigenschaften die hohe Eigenvolatilität zuverlässig kompensieren. Genau dieser robuste Entlastungseffekt ist in den vorliegenden Daten nicht erkennbar.')
sec3_h = 'Bitcoin und Gold im Vergleich'
sec3_p1 = (f'Besonders deutlich wird das im Vergleich mit Gold. Im Portfolio mit Gold beträgt dessen Gewicht 4,0 %, der aktuelle Risiko-Beitrag liegt jedoch nur bei rund {pct(latest_dict["Gold"]["with"])}. Das zugehörige Var-to-Weight-Multiple beläuft sich auf lediglich {vtw_dict["Gold"]["with"]:.2f}x.')
sec3_p2 = ('Der Vergleich ist damit klar: Gold belastet das Risikobudget im vorliegenden Datensatz nur minimal, während Bitcoin trotz deutlich kleinerer Gewichtung spürbar ins Risiko fällt. Daraus folgt kein generelles Werturteil über beide Anlagen. Für die konkrete Portfoliokonstruktion zeigt sich jedoch kein überzeugender Vorteil von Bitcoin gegenüber Gold.')
sec4_h = 'Volatilität und rollierende Stabilität'
sec4_p1 = (f'Ein wesentlicher Treiber ist die Volatilität. Bitcoin weist in der Datei eine annualisierte Volatilität von rund {pct(ann_dict["Bitcoin"],1)} auf. Dem stehen etwa {pct(ann_dict["Aktien"],1)} bei Aktien, {pct(ann_dict["Gold"],1)} bei Gold und {pct(ann_dict["Anleihen"],1)} bei Anleihen gegenüber. Schon kleine Bitcoin-Gewichte können deshalb das ex-ante Risikobudget spürbar beeinflussen.')
sec4_p2 = ('Hinzu kommt, dass der Befund kein reiner Randzeitpunkt ist. Die rollierenden 60-Monats-Schätzungen zeigen, dass der Risiko-Beitrag von Bitcoin über die Zeit hinweg auffällig hoch bleibt. Gold verharrt in derselben Betrachtung dagegen auf einem deutlich niedrigeren Niveau.')
sec5_h = 'Korrelationen: kein robuster Diversifikationsvorteil'
sec5_p1 = ('Auch die rollierenden Korrelationen sprechen nicht für einen stabilen strategischen Diversifikationsnutzen. Die Zusammenhänge von Bitcoin mit Aktien, Anleihen und Gold schwanken im Zeitverlauf deutlich und liefern kein verlässliches Muster, das die hohe Eigenvolatilität dauerhaft ausgleichen würde.')
sec5_p2 = ('Niedrige oder zeitweise moderate Korrelation allein reicht für einen Portfolio-Nutzen nicht aus. Entscheidend ist das Zusammenspiel aus Korrelation, Volatilität und Risiko-Beitrag. Im vorliegenden Datensatz bleibt Bitcoin unter diesem Gesichtspunkt ein risikointensiver Baustein ohne überzeugenden stabilen Diversifikationsvorteil.')
sec6_h = 'Fazit'
sec6_p1 = ('Die vorliegenden Ergebnisse sprechen gegen einen überzeugenden strategischen Nutzen von Bitcoin in einem ausgewogenen Multi-Asset-Portfolio. Bitcoin ist nominell klein gewichtet, aus Risiko-Sicht aber keineswegs klein. Der beobachtete Risiko-Konsum steht in keinem günstigen Verhältnis zum Portfolioanteil.')
sec6_p2 = ('Im Vergleich zu Gold zeigt sich im vorliegenden Datensatz kein überzeugender Vorteil. In Summe sprechen die hohe Volatilität, die überproportionalen Risiko-Beiträge und die fehlende Stabilität der Diversifikationseigenschaften gegen einen überzeugenden risikoadjustierten Mehrwert von Bitcoin im strategischen Portfolio-Kontext.')
method_h = 'Methodischer Hinweis'
method_p = ('Die Risiko-Zerlegung folgt der in der Excel-Datei ausgewiesenen Formel RC_i = w_i · (Σw)_i / (w^T Σw). Damit wird der Anteil eines Assets am gesamten Portfoliorisiko gemessen. Die Analyse basiert sowohl auf einer statischen Gesamtkovarianz als auch auf rollierenden 60-Monats-Schätzungen.')

# ---------- Create doc ----------
doc = Document(template)
p = doc.add_paragraph()
p.add_run().add_break()

p = doc.add_paragraph()
p.alignment = WD_ALIGN_PARAGRAPH.LEFT
r = p.add_run(title)
r.bold = True
r.font.size = Pt(18)
r.font.color.rgb = RGBColor(0x00,0x3B,0x4D)

p = doc.add_paragraph()
r = p.add_run('Welche Rolle spielt Bitcoin in einem ausgewogenen Multi-Asset-Portfolio?')
r.bold = True
r.font.color.rgb = RGBColor(0xAF,0x96,0x73)
r.font.size = Pt(11)

for para in [lead1, lead2]:
    p = doc.add_paragraph(para)
    p.paragraph_format.space_after = Pt(6)

sections = [
    (sec1_h, [sec1_p1, sec1_p2], [('chart1_gewicht_risiko.png','Abbildung 1: Portfolio mit Gold – Gewicht und Risikobeitrag. Quelle: eigene Berechnung auf Basis der vorliegenden Excel-Datei.')]),
    (sec2_h, [sec2_p1, sec2_p2], []),
    (sec3_h, [sec3_p1, sec3_p2], []),
    (sec4_h, [sec4_p1, sec4_p2], [('chart2_vola.png','Abbildung 2: Annualisierte Volatilitäten im Vergleich. Quelle: eigene Berechnung auf Basis der vorliegenden Excel-Datei.'),('chart3_roll_rc.png','Abbildung 3: Rollierende Risikobeiträge (60 Monate) von Bitcoin und Gold. Quelle: eigene Berechnung auf Basis der vorliegenden Excel-Datei.')]),
    (sec5_h, [sec5_p1, sec5_p2], [('chart4_roll_corr.png','Abbildung 4: Rollierende Korrelationen (60 Monate) von Bitcoin mit Aktien, Anleihen und Gold. Quelle: eigene Berechnung auf Basis der vorliegenden Excel-Datei.')]),
    (sec6_h, [sec6_p1, sec6_p2], []),
    (method_h, [method_p], []),
]

for heading, paras, charts in sections:
    p = doc.add_paragraph()
    r = p.add_run(heading)
    r.bold = True
    r.font.size = Pt(13)
    r.font.color.rgb = RGBColor(0x00,0x3B,0x4D)
    for para in paras:
        p = doc.add_paragraph(para)
        p.paragraph_format.space_after = Pt(4)
    for chart_name, caption in charts:
        doc.add_picture(str(chart_dir/chart_name), width=Inches(6.5))
        p = doc.add_paragraph()
        p.alignment = WD_ALIGN_PARAGRAPH.CENTER
        r = p.add_run(caption)
        r.italic = True
        r.font.size = Pt(8)

out = 'Bitcoin_im_Portfolio-Kontext_gekürzt_mit_Charts.docx'
doc.save(out)
print({'docx': out, 'charts': [str(p) for p in sorted(chart_dir.glob('*.png'))]})

```

## 03_generate_extended_doc_with_charts.py

```python
import pandas as pd
import numpy as np
import matplotlib.pyplot as plt
import matplotlib.dates as mdates
from pathlib import Path
from docx import Document
from docx.shared import Inches, Pt, RGBColor
from docx.enum.text import WD_ALIGN_PARAGRAPH

wb='bitcoin_risk_attribution.xlsx'
template='Vorlage_DE_Paper.docx'

# ---------- data helpers ----------
def parse_dual_portfolio_sheet(sheet, cols_left, cols_right):
    raw = pd.read_excel(wb, sheet_name=sheet, header=None, engine='openpyxl')
    data = raw.iloc[3:].copy().reset_index(drop=True)
    left = data.iloc[:, [0] + list(range(1, 1+len(cols_left)))].copy(); left.columns=['Date']+cols_left
    right_start = 1+len(cols_left)
    right = data.iloc[:, [0] + list(range(right_start, right_start+len(cols_right)))].copy(); right.columns=['Date']+cols_right
    for df in [left,right]:
        df['Date'] = pd.to_datetime(df['Date'], errors='coerce')
        df.dropna(subset=['Date'], inplace=True)
        for c in df.columns[1:]:
            df[c] = pd.to_numeric(df[c], errors='coerce')
        df.reset_index(drop=True, inplace=True)
    return left, right

def parse_simple_3col(sheet):
    raw = pd.read_excel(wb, sheet_name=sheet, header=None, engine='openpyxl')
    df = raw.iloc[3:, :3].copy(); df.columns=['asset','with_gold','without_gold']
    df = df.dropna(subset=['asset']).reset_index(drop=True)
    for c in ['with_gold','without_gold']:
        df[c] = pd.to_numeric(df[c], errors='coerce')
    return df

def pct(x, decimals=1):
    return f"{x*100:.{decimals}f}%".replace('.', ',')

def num(x, decimals=2):
    return f"{x:.{decimals}f}".replace('.', ',')

def savefig(path):
    plt.tight_layout()
    plt.savefig(path, dpi=180, bbox_inches='tight')
    plt.close()

# ---------- load ----------
rrc_wg, rrc_ng = parse_dual_portfolio_sheet('rolling_risk_contrib',['Aktien','Anleihen','Gold','Bitcoin'],['Aktien','Anleihen','Bitcoin'])
rawcorr = pd.read_excel(wb, sheet_name='rolling_correlations', header=None, engine='openpyxl')
corr = rawcorr.iloc[3:, :7].copy(); corr.columns=['Date','btc_eq_60','btc_fi_60','btc_gold_60','btc_eq_24','btc_fi_24','btc_gold_24']
corr['Date']=pd.to_datetime(corr['Date'], errors='coerce'); corr=corr.dropna(subset=['Date']).reset_index(drop=True)
for c in corr.columns[1:]: corr[c]=pd.to_numeric(corr[c], errors='coerce')
latest = parse_simple_3col('latest_risk_contrib')
vtw = parse_simple_3col('var_to_weight')
ann = parse_simple_3col('annualized_std')
meta_raw = pd.read_excel(wb, sheet_name='meta_info', engine='openpyxl')
meta = dict(zip(meta_raw['Parameter'], meta_raw['Value']))
mapn={'equtiy_acwi':'Aktien', 'fixed_income':'Anleihen', 'gold':'Gold', 'bitcoin':'Bitcoin'}
for df in [latest, vtw, ann]:
    df['asset'] = df['asset'].replace(mapn)
latest_dict = {r['asset']:{'with':r['with_gold'], 'without':r['without_gold']} for _,r in latest.iterrows()}
ratio_dict = {r['asset']:{'with':r['with_gold'], 'without':r['without_gold']} for _,r in vtw.iterrows()}
ann_dict = {r['asset']:(r['with_gold'] if not pd.isna(r['with_gold']) else r['without_gold']) for _,r in ann.iterrows()}

btc_wg = rrc_wg.dropna(subset=['Bitcoin'])[['Date','Bitcoin']]
btc_ng = rrc_ng.dropna(subset=['Bitcoin'])[['Date','Bitcoin']]
gold = rrc_wg.dropna(subset=['Gold'])[['Date','Gold']]

summary = {
    'btc_wg_min': btc_wg['Bitcoin'].min(), 'btc_wg_max': btc_wg['Bitcoin'].max(), 'btc_wg_mean': btc_wg['Bitcoin'].mean(),
    'btc_ng_min': btc_ng['Bitcoin'].min(), 'btc_ng_max': btc_ng['Bitcoin'].max(), 'btc_ng_mean': btc_ng['Bitcoin'].mean(),
    'gold_min': gold['Gold'].min(), 'gold_max': gold['Gold'].max(), 'gold_mean': gold['Gold'].mean(),
    'corr_eq_min': corr['btc_eq_60'].dropna().min(), 'corr_eq_max': corr['btc_eq_60'].dropna().max(), 'corr_eq_last': corr['btc_eq_60'].dropna().iloc[-1],
    'corr_fi_min': corr['btc_fi_60'].dropna().min(), 'corr_fi_max': corr['btc_fi_60'].dropna().max(), 'corr_fi_last': corr['btc_fi_60'].dropna().iloc[-1],
    'corr_gold_min': corr['btc_gold_60'].dropna().min(), 'corr_gold_max': corr['btc_gold_60'].dropna().max(), 'corr_gold_last': corr['btc_gold_60'].dropna().iloc[-1],
}

# ---------- charts ----------
chart_dir = Path('charts_btc_v2')
chart_dir.mkdir(exist_ok=True)

weights_with = {'Aktien':0.60,'Anleihen':0.35,'Gold':0.04,'Bitcoin':0.01}
assets = ['Aktien','Anleihen','Gold','Bitcoin']
fig, ax = plt.subplots(figsize=(8.2,4.5))
x=np.arange(len(assets)); width=0.36
ax.bar(x-width/2, [weights_with[a]*100 for a in assets], width, label='Gewicht', color='#C7B08A')
ax.bar(x+width/2, [latest_dict[a]['with']*100 for a in assets], width, label='Risikobeitrag', color='#003B4D')
ax.set_xticks(x); ax.set_xticklabels(assets); ax.set_ylabel('in %'); ax.set_title('Portfolio mit Gold: Gewicht und Risikobeitrag')
ax.legend(frameon=False); savefig(chart_dir/'chart1_gewicht_risiko.png')

fig, ax = plt.subplots(figsize=(8.2,4.5))
ratio_assets = ['Aktien','Anleihen','Gold','Bitcoin']
ax.bar(ratio_assets, [ratio_dict[a]['with'] for a in ratio_assets], color=['#4F6D7A','#9AA5B1','#C7B08A','#003B4D'])
ax.axhline(1.0, color='grey', linewidth=1, linestyle='--')
ax.set_ylabel('Verhältnis')
ax.set_title('Risiko-zu-Gewicht-Verhältnis')
savefig(chart_dir/'chart2_ratio.png')

fig, ax = plt.subplots(figsize=(8.2,4.5))
order=['Anleihen','Gold','Aktien','Bitcoin']
vals=[ann_dict[a]*100 for a in order]
ax.bar(order, vals, color=['#9AA5B1','#C7B08A','#4F6D7A','#003B4D'])
ax.set_ylabel('annualisierte Volatilität in %')
ax.set_title('Annualisierte Volatilitäten im Vergleich')
savefig(chart_dir/'chart3_vola.png')

fig, ax = plt.subplots(figsize=(8.2,4.5))
ax.plot(btc_wg['Date'], btc_wg['Bitcoin']*100, label='Bitcoin', color='#003B4D', linewidth=2)
ax.plot(gold['Date'], gold['Gold']*100, label='Gold', color='#C7B08A', linewidth=2)
ax.set_ylabel('Risikobeitrag in %'); ax.set_title('Rollierende Risikobeiträge (60 Monate)')
ax.legend(frameon=False)
ax.xaxis.set_major_locator(mdates.YearLocator(1)); ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y'))
savefig(chart_dir/'chart4_roll_rc.png')

corr_plot=corr[['Date','btc_eq_60','btc_fi_60','btc_gold_60']].dropna(how='all')
fig, ax = plt.subplots(figsize=(8.2,4.5))
ax.plot(corr_plot['Date'], corr_plot['btc_eq_60'], label='Bitcoin vs. Aktien', color='#003B4D', linewidth=2)
ax.plot(corr_plot['Date'], corr_plot['btc_fi_60'], label='Bitcoin vs. Anleihen', color='#4F6D7A', linewidth=2)
ax.plot(corr_plot['Date'], corr_plot['btc_gold_60'], label='Bitcoin vs. Gold', color='#C7B08A', linewidth=2)
ax.axhline(0, color='grey', linewidth=0.8)
ax.set_ylabel('Korrelation'); ax.set_title('Rollierende Korrelationen (60 Monate)')
ax.legend(frameon=False, ncol=3, fontsize=9)
ax.xaxis.set_major_locator(mdates.YearLocator(1)); ax.xaxis.set_major_formatter(mdates.DateFormatter('%Y'))
savefig(chart_dir/'chart5_roll_corr.png')

# ---------- create document ----------
doc = Document(template)
p = doc.add_paragraph(); p.add_run().add_break()

blue = RGBColor(0x00,0x3B,0x4D)
gold_c = RGBColor(0xAF,0x96,0x73)

def add_heading(text, level='main', gold=False):
    p = doc.add_paragraph()
    r = p.add_run(text)
    r.bold = True
    if level=='title':
        r.font.size = Pt(18)
    elif level=='main':
        r.font.size = Pt(12)
    else:
        r.font.size = Pt(11)
    r.font.color.rgb = gold_c if gold else blue
    return p

def add_para(text):
    p = doc.add_paragraph(text)
    p.paragraph_format.space_after = Pt(4)
    return p

def add_caption(text):
    p = doc.add_paragraph()
    p.alignment = WD_ALIGN_PARAGRAPH.CENTER
    r = p.add_run(text)
    r.italic = True
    r.font.size = Pt(8)

add_heading('Bitcoin im Portfolio-Kontext', level='title')
p = doc.add_paragraph()
r = p.add_run('Welche Rolle spielt Bitcoin in einem ausgewogenen Multi-Asset-Portfolio?')
r.bold = True; r.font.color.rgb = gold_c; r.font.size = Pt(11)

paras = [
    'Ob ein Baustein im Portfolio sinnvoll ist, entscheidet sich nicht allein an seinem Gewicht. Maßgeblich ist vielmehr, wie stark er das Gesamtrisiko prägt und ob dieser Risikoeinsatz durch robuste Diversifikationseffekte gerechtfertigt wird.',
    f'Die vorliegende Analyse betrachtet monatliche Daten per Monatsultimo. Der untersuchte Zeitraum reicht vom {meta["actual_start"]} bis zum {meta["actual_end"]}; Bitcoin wird ab {meta["bitcoin_start_date"]} berücksichtigt. Ergänzend zur statischen Betrachtung werden rollierende 60-Monats-Schätzungen ausgewertet. Dadurch lässt sich nicht nur der aktuelle Rand, sondern auch die Stabilität der Befunde beurteilen.',
]
for t in paras: add_para(t)

add_heading('Kleine Gewichtung, spürbare Wirkung', gold=True)
add_para('Untersucht werden zwei ausgewogene Referenzportfolios: ein Portfolio mit Gold und ein Portfolio ohne Gold. In beiden Fällen beträgt das Bitcoin-Gewicht 1,0 %. Aktien sind mit 60,0 % der größte Baustein; Anleihen liegen bei 35,0 % beziehungsweise 39,0 %. Im Portfolio mit Gold kommt zusätzlich eine Goldquote von 4,0 % hinzu.')
add_para(f'Trotz dieses kleinen Gewichts liegt der aktuelle Risiko-Beitrag von Bitcoin bei rund {pct(latest_dict["Bitcoin"]["with"])} im Portfolio mit Gold und {pct(latest_dict["Bitcoin"]["without"])} im Portfolio ohne Gold. Bitcoin beansprucht damit ungefähr den vierfachen Anteil am Gesamtrisiko, den sein Kapitalgewicht zunächst vermuten lässt. Für die Portfoliokonstruktion ist das ein wesentlicher Punkt: Eine kleine Beimischung ist nicht automatisch eine kleine Risikoposition.')
doc.add_picture(str(chart_dir/'chart1_gewicht_risiko.png'), width=Inches(6.5))
add_caption('Abbildung 1: Portfolio mit Gold – Gewicht und Risikobeitrag. Quelle: Eigene Analyse.')

add_heading('Das Risiko-zu-Gewicht-Verhältnis', gold=True)
add_para('Um diesen Zusammenhang greifbarer zu machen, wird das Risiko-zu-Gewicht-Verhältnis herangezogen. Es setzt den Risiko-Beitrag eines Bausteins ins Verhältnis zu seinem Portfolio-Gewicht. Ein Wert von 1,0 bedeutet, dass Risiko- und Kapitalanteil übereinstimmen. Werte über 1,0 zeigen an, dass ein Baustein überproportional viel Risiko bindet; Werte unter 1,0 sprechen für einen unterproportionalen Risikoeinsatz.')
add_para(f'Für Bitcoin liegt dieses Verhältnis zuletzt bei {num(ratio_dict["Bitcoin"]["with"],2)} im Portfolio mit Gold und {num(ratio_dict["Bitcoin"]["without"],2)} im Portfolio ohne Gold. Damit ist der Befund nicht nur qualitativ, sondern auch quantitativ eindeutig: Bitcoin bindet deutlich mehr Risikobudget, als sein Gewicht erwarten lässt. Aktien liegen im Portfolio mit Gold bei {num(ratio_dict["Aktien"]["with"],2)}, Anleihen bei {num(ratio_dict["Anleihen"]["with"],2)}. Schon daran wird sichtbar, dass die Bitcoin-Beimischung aus Risikosicht deutlich auffälliger ist als der Rest der Allokation.')
doc.add_picture(str(chart_dir/'chart2_ratio.png'), width=Inches(6.5))
add_caption('Abbildung 2: Risiko-zu-Gewicht-Verhältnis im Portfolio mit Gold. Die gestrichelte Linie markiert den neutralen Wert 1,0. Quelle: Eigene Analyse.')

add_heading('Bitcoin und Gold: zwei alternative Bausteine mit sehr unterschiedlichem Risikoprofil', gold=True)
add_para(f'Der Vergleich mit Gold ist besonders aufschlussreich, weil beide Anlagen im Portfolio häufig um einen ähnlichen alternativen Platz konkurrieren. Im Portfolio mit Gold beträgt dessen Gewicht 4,0 %, der aktuelle Risiko-Beitrag liegt jedoch nur bei rund {pct(latest_dict["Gold"]["with"])}. Das Risiko-zu-Gewicht-Verhältnis von Gold beläuft sich damit auf lediglich {num(ratio_dict["Gold"]["with"],2)}.')
add_para('Die Aussage ist klar: Gold belegt in dieser Analyse zwar einen deutlich größeren Kapitalanteil, beansprucht im Risikobudget aber nur einen minimalen Platz. Bitcoin zeigt das spiegelbildliche Muster. Daraus folgt kein generelles Urteil über die Attraktivität beider Anlagen. Für die konkrete Aufgabe der Risikosteuerung ist der Unterschied jedoch erheblich: Bitcoin ist in dieser Betrachtung Gold nicht überlegen, sondern deutlich risikointensiver.')
add_para(f'Diese Differenz zeigt sich nicht nur am aktuellen Rand. In den ausgewiesenen 60-Monats-Fenstern liegt der Risiko-Beitrag von Bitcoin im Portfolio mit Gold zwischen {pct(summary["btc_wg_min"])} und {pct(summary["btc_wg_max"])}; der Durchschnitt beträgt {pct(summary["btc_wg_mean"])}. Im Portfolio ohne Gold bewegt sich die Spanne zwischen {pct(summary["btc_ng_min"])} und {pct(summary["btc_ng_max"])} bei einem Durchschnitt von {pct(summary["btc_ng_mean"])}. Gold bleibt dagegen im Mittel nur bei rund {pct(summary["gold_mean"])} und bewegt sich nahe der Nulllinie; zeitweise ist der Beitrag sogar leicht negativ. Das unterstreicht, wie unterschiedlich beide Bausteine das Risikobudget prägen.')

add_heading('Volatilität als zentraler Treiber', gold=True)
add_para(f'Ein wesentlicher Grund für diese Unterschiede liegt in der Volatilitätsstruktur. Bitcoin weist in der Analyse eine annualisierte Volatilität von rund {pct(ann_dict["Bitcoin"],1)} auf. Dem stehen rund {pct(ann_dict["Aktien"],1)} bei Aktien, {pct(ann_dict["Gold"],1)} bei Gold und {pct(ann_dict["Anleihen"],1)} bei Anleihen gegenüber.')
add_para('Für die Einordnung ist wichtig: Niedrige Gewichte neutralisieren hohe Schwankungen nicht automatisch. Wenn die Eigenvolatilität außergewöhnlich hoch ist, können bereits kleine Allokationen das ex-ante Risikobudget spürbar verschieben. Genau das ist hier zu beobachten. Die Risiko-Wirkung von Bitcoin ist keine rechnerische Feinheit, sondern eine direkte Folge seiner im Vergleich zu klassischen Portfolio-Bausteinen sehr hohen Schwankungsintensität.')
doc.add_picture(str(chart_dir/'chart3_vola.png'), width=Inches(6.5))
add_caption('Abbildung 3: Annualisierte Volatilitäten im Vergleich. Quelle: Eigene Analyse.')

add_heading('Rollierende Betrachtung: kein Zufallsbefund am aktuellen Rand', gold=True)
add_para('Die Ergebnisse beruhen nicht nur auf einer statischen Kovarianzschätzung. Ergänzend werden rollierende 60-Monats-Fenster ausgewertet. Dadurch lässt sich prüfen, ob der Befund lediglich ein Produkt des aktuellen Marktumfelds ist oder ob er sich über die Zeit hinweg bestätigt.')
add_para('Gerade dieser Stabilitätstest fällt für Bitcoin kritisch aus. Der rollierende Risiko-Beitrag bleibt über die verfügbaren Schätzfenster hinweg auffällig hoch und verläuft auf einem deutlich höheren Niveau als der von Gold. Der Befund ist damit kein einmaliger Ausschlag am aktuellen Rand, sondern ein wiederkehrendes Muster. Für strategische Allokationsfragen ist das besonders relevant, weil robuste Aussagen nicht von einem einzelnen Stichtag abhängen sollten.')
doc.add_picture(str(chart_dir/'chart4_roll_rc.png'), width=Inches(6.5))
add_caption('Abbildung 4: Rollierende Risikobeiträge (60 Monate) von Bitcoin und Gold. Quelle: Eigene Analyse.')

add_heading('Korrelationen: Diversifikation nur begrenzt belastbar', gold=True)
add_para('Oft wird der mögliche Portfolio-Nutzen alternativer Anlagen mit Diversifikation begründet. Entscheidend ist dabei aber nicht, ob Korrelationen zeitweise niedrig erscheinen, sondern ob sie stabil genug sind, um die hohe Eigenvolatilität eines Bausteins zuverlässig auszugleichen.')
add_para(f'Die 60-Monats-Korrelationen von Bitcoin zu Aktien liegen in den ausgewiesenen Fenstern zwischen {num(summary["corr_eq_min"],2)} und {num(summary["corr_eq_max"],2)}; zuletzt liegen sie bei {num(summary["corr_eq_last"],2)}. Gegenüber Anleihen reicht die Spanne von {num(summary["corr_fi_min"],2)} bis {num(summary["corr_fi_max"],2)}, zuletzt {num(summary["corr_fi_last"],2)}. Gegenüber Gold bewegen sich die Werte zwischen {num(summary["corr_gold_min"],2)} und {num(summary["corr_gold_max"],2)}; zuletzt sind sie mit {num(summary["corr_gold_last"],2)} leicht negativ.')
add_para('Diese Muster sprechen nicht für einen stabilen, verlässlichen Diversifikationsvorteil. Bitcoin ist gegenüber Aktien und Anleihen nicht konstant schwach korreliert; gegenüber Gold schwankt die Beziehung sogar um die Nulllinie. Damit bleibt das Zusammenspiel aus Korrelation, Volatilität und Risiko-Beitrag aus strategischer Sicht ungünstig: Die beobachteten Korrelationen reichen nicht aus, um den hohen Risikoeinsatz überzeugend zu rechtfertigen.')
doc.add_picture(str(chart_dir/'chart5_roll_corr.png'), width=Inches(6.5))
add_caption('Abbildung 5: Rollierende Korrelationen (60 Monate) von Bitcoin mit Aktien, Anleihen und Gold. Quelle: Eigene Analyse.')

add_heading('Fazit', gold=True)
add_para('Die Analyse spricht gegen einen überzeugenden strategischen Nutzen von Bitcoin in einem ausgewogenen Multi-Asset-Portfolio. Bitcoin ist nominell klein gewichtet, risikoseitig aber keineswegs klein. Der aktuelle Risiko-Beitrag liegt in beiden Referenzportfolios bei rund 4 %, obwohl das Gewicht nur 1 % beträgt. Das Risiko-zu-Gewicht-Verhältnis liegt damit klar über 1,0 und signalisiert einen überproportionalen Verbrauch von Risikobudget.')
add_para('Im Vergleich dazu zeigt Gold, dass ein alternativer Baustein bei höherem Gewicht einen sehr kleinen Risiko-Beitrag aufweisen kann. Zusammen mit der deutlich höheren Volatilität von Bitcoin und den nicht hinreichend stabilen Diversifikationseigenschaften ergibt sich damit kein überzeugender risikoadjustierter Mehrwert. Für eine strategische, ausgewogene Multi-Asset-Allokation bleibt Bitcoin in dieser Analyse daher ein risikointensiver Baustein ohne überzeugenden Vorteil im Verhältnis zum gebundenen Risikobudget.')

add_heading('Methodischer Hinweis', gold=True)
add_para('Die Risiko-Zerlegung folgt der Formel RC_i = w_i · (Σw)_i / (w^T Σw). Dabei steht w_i für das Portfolio-Gewicht des jeweiligen Assets, Σ für die Kovarianzmatrix und RC_i für den Anteil des Assets am gesamten Portfoliorisiko. Neben einer Betrachtung auf Basis der Gesamtkovarianz werden rollierende 60-Monats-Schätzungen verwendet, um die zeitliche Stabilität der Ergebnisse zu beurteilen.')

out='Bitcoin_im_Portfolio-Kontext_erweitert_mit_Charts.docx'
doc.save(out)
print({'output': out, 'charts': [p.name for p in chart_dir.glob('*.png')]})

```


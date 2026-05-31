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

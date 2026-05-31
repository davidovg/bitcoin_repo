# bitcoin_repo — crypto research

Replication code and manuscript for **"Bitcoin as Return Sleeve, Not
Diversifier: A Risk-Attribution Analysis of Cryptocurrency Diversification
Benefits."** Monthly EUR returns for equities (MSCI ACWI), Euro government
bonds, gold, and Bitcoin, December 2016 – March 2026 (n = 112).

## Layout

```
bitcoin_repo/
├── paper_english/        JPM submission draft (v3) — the live paper
│   ├── compute_all.py                 master pipeline → fig1–9, tables, results_summary.json
│   ├── make_fig10_probability_weighting.py
│   ├── make_fig11_vol_sharpe.py
│   ├── make_vol_sharpe.py             → fig11–13
│   ├── make_fig14_breakeven.py
│   ├── bitcoin_diversification_paper_v3.tex
│   ├── bitcoin_diversification_paper_v3.pdf
│   ├── bitcoin_risk_attribution_master.xlsx   monthly returns + precomputed sheets
│   ├── figures/                       all 14 final PNGs
│   └── build.sh                       regenerate fig1–9, then compile
└── word_doc_german/      legacy German Word-doc pipeline (data-stale, see its README)
```

## Build the paper

```bash
cd paper_english
bash build.sh
```

`build.sh` runs `compute_all.py` (regenerating `fig1`–`fig9` from the workbook),
then compiles with the multiple `latexmk` passes the manual `thebibliography` +
cross-references require — a single `pdflatex` pass is what leaves citations as
`?`. Output: `bitcoin_diversification_paper_v3.pdf` (39 pp).

Requirements: a TeX distribution (`latexmk` / `pdflatex`) and the Python
packages in `requirements.txt` (`pip install -r requirements.txt`).

## Changes in this revision

- **`compute_all.py`** — removed the `Figure N:` prefix from all nine
  `set_title(...)` calls (the LaTeX `\caption` already numbers the figures).
- **`fig1`–`fig9`** regenerated from the current workbook, refreshing three that
  had been rendered from an earlier run and disagreed with the finalized tables:
  fig4 var-to-weight **3.60 → 3.44**; fig7 entropy Sharpe **0.979 → 1.007** and
  diversification **1.000 → 1.025**; fig9 Bitcoin weight ends at **85.2%**
  (gold **11.1%**).
- **`bitcoin_diversification_paper_v3.tex`** — §2.1 bootstrap p `0.200 → 0.240`;
  sample start `January 2017 → December 2016` in the abstract and the Table 1 /
  Table 6 captions (the series is 112 months from December 2016).

## Notes

- The A-vs-B Sharpe bootstrap in `results_summary.json` is **p = 0.228**
  (seed 42); the paper states 0.240. Both are far from significance.
- `make_vol_sharpe.py` writes `fig13_slope_summary.png`; the paper uses
  `fig13_corr_summary.png` (the correct PNG is in `figures/`). `build.sh`
  therefore keeps fig10–14 pre-built and regenerates only fig1–9.
- `word_doc_german/` is the older Word-doc pipeline (uses a different,
  Dec-2025-vintage workbook); kept for reference, not part of the paper build.

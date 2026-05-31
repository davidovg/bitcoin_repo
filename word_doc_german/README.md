# Python-Codes aus der Bitcoin-Portfolio-Analyse

Dieses ZIP enthält die Python-Skripte, die ich in dieser Unterhaltung verwendet bzw. daraus konsolidiert habe.

## Inhalt
- `00_read_workbook_structure.py` – erste Strukturprüfung der Excel-Datei
- `01_compute_summaries.py` – Auslesen und Zusammenfassen der Kernkennzahlen
- `02_generate_short_doc_with_charts.py` – kürzere Word-Fassung mit Charts
- `03_generate_extended_doc_with_charts.py` – längere Word-Fassung mit Charts
- `ALL_CODES.md` – alle Codes in einer großen Markdown-Datei

## Voraussetzungen
Die Skripte erwarten im selben Ordner folgende Dateien:
- `bitcoin_risk_attribution.xlsx`
- `Vorlage_DE_Paper.docx`

## Benötigte Pakete
- pandas
- numpy
- matplotlib
- python-docx
- openpyxl

## Hinweis
Die Skripte sind so rekonstruiert, dass sie den in der Unterhaltung verwendeten Code möglichst nah abbilden.

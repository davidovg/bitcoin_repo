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

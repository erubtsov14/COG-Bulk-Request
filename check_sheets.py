import pandas as pd

xl = pd.ExcelFile('2025_UTEN_Bulk-Qualification-Form_E-W  - Completed.xlsx')
print('Sheet order:')
for i, name in enumerate(xl.sheet_names):
    print(f'{i+1}. {name}')

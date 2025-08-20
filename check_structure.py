import pandas as pd

# Read the Excel file and check structure
xl = pd.ExcelFile('2025_UTEN_Bulk-Qualification-Form_E-W  - Completed.xlsx')
print('Sheet names:', xl.sheet_names)

# Check the Non Complex Bulk Intake sheet
df = pd.read_excel('2025_UTEN_Bulk-Qualification-Form_E-W  - Completed.xlsx', 
                   sheet_name='Non Complex Bulk Intake', header=None)
print(f'\nNon Complex Bulk Intake shape: {df.shape}')

print('\nRow 7 (likely headers):')
if len(df) > 6:
    headers = df.iloc[6].tolist()
    for i, header in enumerate(headers[:15]):
        print(f'Column {chr(65+i)} ({i}): {header}')

print('\nSample data rows:')
for row_idx in range(7, min(12, len(df))):
    row_data = df.iloc[row_idx].tolist()
    print(f'Row {row_idx+1}:')
    for i, value in enumerate(row_data[:12]):
        if pd.notna(value) and str(value).strip():
            print(f'  Column {chr(65+i)}: {value}')
    print()

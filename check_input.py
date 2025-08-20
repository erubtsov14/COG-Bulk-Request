import pandas as pd

# Check input file structure
print("=== INPUT FILE STRUCTURE ===")
df = pd.read_excel('RFP 669 - Submittal Form C.xlsx', sheet_name=1, header=2)
print(f'Shape: {df.shape}')
print('Columns:')
for i, col in enumerate(df.columns):
    print(f'{i}: {col}')

print('\nSample data - Address (column C=2) and Column J (9):')
for i in range(min(10, len(df))):
    addr = df.iloc[i, 2] if pd.notna(df.iloc[i, 2]) else 'Empty'
    col_j = df.iloc[i, 9] if len(df.columns) > 9 and pd.notna(df.iloc[i, 9]) else 'Empty'
    print(f'Row {i+1}: Address="{addr}" | Column J="{col_j}"')

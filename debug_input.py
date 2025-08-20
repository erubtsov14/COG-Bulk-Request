import pandas as pd

# Read the Excel file to check the data
df = pd.read_excel('RFP 669 - Submittal Form C.xlsx', sheet_name=1, header=2)
print(f'Total rows in dataframe: {len(df)}')
print(f'Total columns: {len(df.columns)}')

print('\nFirst 10 addresses with column J values:')
for i in range(min(10, len(df))):
    address = df.iloc[i, 2] if pd.notna(df.iloc[i, 2]) else 'Empty'
    col_j = df.iloc[i, 9] if len(df.columns) > 9 and pd.notna(df.iloc[i, 9]) else 'Empty'
    print(f'Row {i+1}: Address="{address}" | Column J="{col_j}"')

print('\nChecking for non-empty addresses:')
non_empty_count = 0
for i in range(len(df)):
    address = df.iloc[i, 2]
    if pd.notna(address) and str(address).strip() and len(str(address).strip()) > 10:
        non_empty_count += 1

print(f'Total non-empty addresses (>10 chars): {non_empty_count}')

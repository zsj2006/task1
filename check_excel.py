import pandas as pd
import os

os.chdir('批量发票')
df = pd.read_excel('新.xlsx', header=None)

print('总行数:', len(df))
print('\n前10行内容:')
for i in range(min(10, len(df))):
    row_data = []
    for j in range(min(8, len(df.columns))):
        val = df.iloc[i, j]
        if pd.notna(val):
            row_data.append(str(val)[:20])
    print(f'行{i}: {row_data}')

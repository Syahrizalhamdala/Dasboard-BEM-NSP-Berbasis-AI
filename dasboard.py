
import pandas as pd
df = pd.read_excel('kabinet.xlsx', sheet_name='Struktur Kabinet', header=None)
print(df.to_string())

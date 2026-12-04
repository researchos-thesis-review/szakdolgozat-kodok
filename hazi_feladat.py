# Szkript nyelvek – 1. házi feladat: az adatbázis lekérdezései (Google Colab)
# Az adatfájl (1_Végleges adatbázis_Bückő Anita.xlsx) a San Francisco-i rendőrségi
# eseményadatok 2025. évi, magyarosított kivonata (lásd a README-t).
import pandas as pd

file_path = "1_Végleges adatbázis_Bückő Anita.xlsx"
df = pd.read_excel(file_path)
print(df.columns)

# 1. Szerdai napokon elkövetett lopások száma
szurt_df = df[
    (df['Esemény napja a héten'].str.lower() == 'szerda') &
    (df['Esemény kategóriája'].str.contains('Lopás', case=False, na=False))
]
print(f"Szerdai napokon elkövetett lopások száma: {len(szurt_df)}")

# 2. A Vízparti körzetben hétfői események száma
szurt_df = df[
    (df['Rendőrségi körzet'].str.lower() == 'vízparti') &
    (df['Esemény napja a héten'].str.lower() == 'hétfő')
]
print(f"A Vízparti körzetben hétfői események száma: {len(szurt_df)}")

# 3. Az eseménykategóriák és a hét napjai közötti összefüggés
df_sub = df[['Esemény kategóriája', 'Esemény napja a héten']].dropna()
df_encoded = pd.get_dummies(df_sub, columns=['Esemény kategóriája', 'Esemény napja a héten'])
print(df_encoded.corr())

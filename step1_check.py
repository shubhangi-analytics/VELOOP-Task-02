import pandas as pd

PATH = "Task02_Data.xlsx"

sheets = pd.read_excel(PATH, sheet_name=None)

print("Sheets found:", len(sheets))
print("-" * 52)

for name, df in sheets.items():
    print(f"{name:30s} {df.shape[0]:>6} rows  {df.shape[1]:>2} cols")

print("-" * 52)

users = sheets["01_Users_1000"]
print("Users columns:")
for c in users.columns:
    print("  ", c)


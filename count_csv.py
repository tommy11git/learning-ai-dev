import pandas as pd

# CSV読込
df = pd.read_csv("sample.csv")

# 総件数
print(f"CSV件数: {len(df)}件")

# 部門別件数
department_counts = df["部門"].value_counts()

print("\n【部門ごとの件数】")

for department, count in department_counts.items():
    print(f"{department}: {count}件")
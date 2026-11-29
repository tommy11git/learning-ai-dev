# ============================================
# count_csv.py
# sample.csv を読み込んで、
#   ・CSVの総件数
#   ・部門ごとの件数
# を画面に表示し、Excelファイル（result.xlsx）にも出力するプログラム
# ============================================

# pandas（パンダス）：CSVの読み込みや集計に使うライブラリです
import pandas as pd

# openpyxl（オープンパイエクセル）：Excelファイルを作るためのライブラリです
# Workbook は「新しいExcelファイル（ブック）」を作るための部品です
from openpyxl import Workbook

# Font は文字の太さなど、見た目を変えるための部品です
from openpyxl.styles import Font

# --------------------------------------------
# 設定（必要に応じて書き換えてください）
# --------------------------------------------
input_file = "sample.csv"      # 読み込むCSVファイルの名前
output_file = "result.xlsx"    # 出力するExcelファイルの名前
sheet_name = "集計結果"         # Excelのシート名
department_column = "部門"     # 部門が書かれている列の名前（CSVの見出し）

# --------------------------------------------
# ① CSVファイルを読み込む
# --------------------------------------------
# read_csv() でCSVファイルを読み込みます
# 読み込んだデータは「DataFrame（データフレーム）」という表の形で df に入ります
# ※1行目は見出し（列名）として扱われるため、件数には含まれません
df = pd.read_csv(input_file)

# --------------------------------------------
# ② 件数を数える
# --------------------------------------------
# len() でデータフレームの行数（＝総件数）を数えます
total_count = len(df)

# df["部門"] で「部門」列だけを取り出し、
# value_counts() で同じ値がいくつあるかを数えます（件数の多い順に並びます）
department_counts = df[department_column].value_counts()

# --------------------------------------------
# ③ 結果を画面に表示する
# --------------------------------------------
# f文字列（f"..."）を使うと、{ } の中に変数の値を埋め込めます
print(f"CSV件数: {total_count}件")
print()  # 空行を入れて見やすくします

print("【部門ごとの件数】")
# items() を使うと「部門名」と「件数」を1組ずつ取り出せます
for department, count in department_counts.items():
    print(f"{department}: {count}件")

# --------------------------------------------
# ④ 結果をExcelファイルに出力する
# --------------------------------------------
# 新しいExcelブックを作ります（最初からシートが1枚入っています）
wb = Workbook()

# 最初から入っているシートを取り出します
ws = wb.active

# シートの名前を「集計結果」に変更します
ws.title = sheet_name

# 太字のフォントを用意しておきます（見出しに使います）
bold_font = Font(bold=True)

# --- 総件数を書き込む ---
# ws["A1"] のように「列の英字＋行番号」でセルを指定できます
ws["A1"] = "CSV件数"
ws["B1"] = total_count
ws["A1"].font = bold_font

# --- 部門ごとの件数を書き込む ---
# 3行目に表の見出しを書きます（2行目は空けて見やすくします）
ws["A3"] = "部門"
ws["B3"] = "件数"
ws["A3"].font = bold_font
ws["B3"].font = bold_font

# 4行目から下に、部門名と件数を1行ずつ書いていきます
row = 4  # 書き込みを始める行番号
for department, count in department_counts.items():
    # cell(row=行番号, column=列番号) でもセルを指定できます
    # column=1 はA列、column=2 はB列です
    ws.cell(row=row, column=1, value=department)
    ws.cell(row=row, column=2, value=count)
    row = row + 1  # 次の行へ進みます

# A列の幅を少し広げて、部門名が読みやすいようにします
ws.column_dimensions["A"].width = 20

# Excelファイルとして保存します
# ※同じ名前のファイルがある場合は上書きされます
# ※result.xlsx をExcelで開いたままだと保存できないので、閉じてから実行してください
wb.save(output_file)

print()
print(f"{output_file} に結果を出力しました。")
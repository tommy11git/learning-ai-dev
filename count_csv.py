# ============================================
# count_csv.py（CSV集計ツール 画面版）
#
# Tkinter（ティーキンター）で画面を作り、
#   ① ボタンからCSVファイルを選ぶ
#   ② CSVの総件数と部門ごとの件数を画面に表示する
#   ③ 結果を result.xlsx（シート名：集計結果）に出力する
#   ④ 完了メッセージを表示する
# という流れで動くプログラムです。
# ============================================

# os（オーエス）：ファイルの場所（フォルダ）を扱うための標準ライブラリです
import os

# tkinter：Pythonに最初から入っている、画面（ウィンドウ）を作るライブラリです
import tkinter as tk

# filedialog：「ファイルを開く」画面を出すための部品です
# messagebox：メッセージ（お知らせ・エラー）の小さな画面を出すための部品です
from tkinter import filedialog, messagebox

# pandas（パンダス）：CSVの読み込みや集計に使うライブラリです
import pandas as pd

# openpyxl（オープンパイエクセル）：Excelファイルを作るためのライブラリです
from openpyxl import Workbook
from openpyxl.styles import Font

# --------------------------------------------
# 設定（必要に応じて書き換えてください）
# --------------------------------------------
OUTPUT_FILE_NAME = "result.xlsx"   # 出力するExcelファイルの名前
SHEET_NAME = "集計結果"             # Excelのシート名
DEPARTMENT_COLUMN = "部門"          # 部門が書かれている列の名前（CSVの見出し）


# ============================================
# 関数（ひとまとまりの処理に名前を付けたもの）
# ============================================

def select_file():
    """「CSVファイルを選択」ボタンが押されたときに動く処理"""

    # ファイル選択の画面を表示します
    # filetypes で、CSVファイルだけが表示されるように絞り込んでいます
    file_path = filedialog.askopenfilename(
        title="CSVファイルを選択してください",
        filetypes=[("CSVファイル", "*.csv"), ("すべてのファイル", "*.*")]
    )

    # 何も選ばずに「キャンセル」した場合は、空の文字 "" が返ってきます
    # その場合は何もせずに処理を終わります
    if file_path == "":
        return

    # 選んだファイルの場所を、画面のラベルに表示します
    file_label.config(text=file_path)

    # 集計処理を呼び出します
    count_csv(file_path)


def count_csv(file_path):
    """CSVを読み込んで集計し、画面表示とExcel出力を行う処理"""

    # try ～ except は「エラーが起きても止まらないようにする」書き方です
    # try の中でエラーが起きると、except の中の処理が実行されます
    try:
        # ----------------------------------------
        # ① CSVファイルを読み込む
        # ----------------------------------------
        # ※1行目は見出し（列名）として扱われるため、件数には含まれません
        # ※日本語で文字化けやエラーが出る場合は encoding="cp932" を追加してください
        df = pd.read_csv(file_path)

        # 「部門」列が無いCSVの場合は、エラーメッセージを出して終わります
        if DEPARTMENT_COLUMN not in df.columns:
            messagebox.showerror(
                "エラー",
                f"CSVに「{DEPARTMENT_COLUMN}」列が見つかりません。\n"
                f"見つかった列: {', '.join(df.columns)}"
            )
            return

        # ----------------------------------------
        # ② 件数を数える
        # ----------------------------------------
        # len() で行数（＝総件数）を数えます
        total_count = len(df)

        # value_counts() で部門ごとの件数を数えます（件数の多い順に並びます）
        department_counts = df[DEPARTMENT_COLUMN].value_counts()

        # ----------------------------------------
        # ③ 結果を画面に表示する
        # ----------------------------------------
        # まず、前回の表示内容を消します（"1.0" は1行目の0文字目＝先頭、tk.END は最後）
        result_text.config(state="normal")      # 書き込みできる状態にする
        result_text.delete("1.0", tk.END)

        # insert() で文字を追加していきます（"\n" は改行です）
        result_text.insert(tk.END, f"CSV件数: {total_count}件\n\n")
        result_text.insert(tk.END, "【部門ごとの件数】\n")
        for department, count in department_counts.items():
            result_text.insert(tk.END, f"{department}: {count}件\n")

        result_text.config(state="disabled")    # 誤って書き換えないよう読み取り専用にする

        # ----------------------------------------
        # ④ 結果をExcelファイルに出力する
        # ----------------------------------------
        # 出力先は「選んだCSVと同じフォルダ」にします
        # os.path.dirname() でファイルのあるフォルダを取り出し、
        # os.path.join() でフォルダ名とファイル名をつなげます
        output_path = os.path.join(os.path.dirname(file_path), OUTPUT_FILE_NAME)

        save_excel(output_path, total_count, department_counts)

        # ----------------------------------------
        # ⑤ 完了メッセージを表示する
        # ----------------------------------------
        messagebox.showinfo(
            "完了",
            f"集計が完了しました。\n\n出力先:\n{output_path}"
        )

    except PermissionError:
        # result.xlsx をExcelで開いたままだと、このエラーになります
        messagebox.showerror(
            "エラー",
            f"{OUTPUT_FILE_NAME} に保存できませんでした。\n"
            "Excelで開いている場合は閉じてから、もう一度実行してください。"
        )
    except Exception as e:
        # それ以外の予想していないエラーは、内容をそのまま表示します
        messagebox.showerror("エラー", f"処理中にエラーが発生しました。\n\n{e}")


def save_excel(output_path, total_count, department_counts):
    """集計結果をExcelファイルに書き込んで保存する処理"""

    # 新しいExcelブックを作り、最初から入っているシートを取り出します
    wb = Workbook()
    ws = wb.active

    # シートの名前を「集計結果」に変更します
    ws.title = SHEET_NAME

    # 見出し用の太字フォントを用意します
    bold_font = Font(bold=True)

    # 総件数を書き込みます（"A1" はA列の1行目のセル）
    ws["A1"] = "CSV件数"
    ws["B1"] = total_count
    ws["A1"].font = bold_font

    # 3行目に表の見出しを書きます（2行目は空けて見やすくします）
    ws["A3"] = "部門"
    ws["B3"] = "件数"
    ws["A3"].font = bold_font
    ws["B3"].font = bold_font

    # 4行目から下に、部門名と件数を1行ずつ書いていきます
    row = 4
    for department, count in department_counts.items():
        ws.cell(row=row, column=1, value=department)  # A列：部門名
        ws.cell(row=row, column=2, value=count)       # B列：件数
        row = row + 1                                 # 次の行へ

    # A列の幅を広げて読みやすくします
    ws.column_dimensions["A"].width = 20

    # 保存します（同じ名前のファイルがある場合は上書きされます）
    wb.save(output_path)


# ============================================
# 画面（ウィンドウ）を作る
# ============================================

# メインのウィンドウを作ります
root = tk.Tk()
root.title("CSV集計ツール")   # ウィンドウの上に表示されるタイトル
root.geometry("500x400")      # ウィンドウの大きさ（横x縦、単位はピクセル）

# --- ファイル選択ボタン ---
# command= に関数名を書くと、ボタンが押されたときにその関数が動きます
# （関数名の後ろに () は付けないのがポイントです）
select_button = tk.Button(root, text="CSVファイルを選択", command=select_file)
select_button.pack(pady=10)   # pack() で画面に配置します（pady は上下の余白）

# --- 選んだファイルの場所を表示するラベル ---
file_label = tk.Label(root, text="ファイルが選択されていません", fg="gray")
file_label.pack()

# --- 結果を表示する欄 ---
result_label = tk.Label(root, text="集計結果")
result_label.pack(pady=(15, 0))

# Text は複数行の文字を表示できる部品です
result_text = tk.Text(root, height=15, width=60, state="disabled")
result_text.pack(padx=10, pady=5)

# mainloop() で画面を表示し、ボタン操作などを待ち続けます
# （ウィンドウを閉じるまで、ここでプログラムが動き続けます）
root.mainloop()
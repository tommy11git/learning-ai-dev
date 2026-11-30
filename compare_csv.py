# ============================================
# compare_csv.py（CSV差分比較ツール）
#
# 2つのCSVファイル（旧CSV と 新CSV）を「社員ID」で比べて、
#   ・追加データ：新CSVにだけある社員
#   ・削除データ：旧CSVにだけある社員
# を取り出し、compare_result.xlsx に出力するプログラムです。
#
# 動作環境：Python 3.13
# 必要なライブラリ：pandas, openpyxl
#   （インストール方法： pip install pandas openpyxl ）
# ============================================

# os（オーエス）：ファイルの場所（フォルダ）を扱うための標準ライブラリです
import os

# tkinter：Pythonに最初から入っている、画面（ウィンドウ）を作るライブラリです
import tkinter as tk

# filedialog：「ファイルを開く」画面を出すための部品です
# messagebox：メッセージ（お知らせ・エラー）の小さな画面を出すための部品です
from tkinter import filedialog, messagebox

# pandas（パンダス）：CSVの読み込みや比較に使うライブラリです
import pandas as pd

# --------------------------------------------
# 設定（必要に応じて書き換えてください）
# --------------------------------------------
KEY_COLUMN = "社員ID"                     # 比較に使うキー項目（列の名前）
OUTPUT_FILE_NAME = "compare_result.xlsx"  # 出力するExcelファイルの名前


# ============================================
# 関数（ひとまとまりの処理に名前を付けたもの）
# ============================================

def read_csv_file(file_path):
    """CSVファイルを読み込む処理（文字コードを自動で切り替えます）"""

    # dtype=str は「すべての列を文字として読み込む」という指定です
    # こうすると、社員ID「00123」の先頭の 0 が消えて「123」になるのを防げます
    #
    # 日本語のCSVは、作ったソフトによって文字コードが違うことがあります
    #   utf-8-sig：最近のソフトやExcelの「CSV UTF-8」で保存したもの
    #   cp932    ：昔からのExcelで保存したもの（Shift_JIS）
    # まず utf-8-sig で読み、ダメなら cp932 で読み直します
    try:
        return pd.read_csv(file_path, dtype=str, encoding="utf-8-sig")
    except UnicodeDecodeError:
        return pd.read_csv(file_path, dtype=str, encoding="cp932")


def select_old_file():
    """「旧CSVを選択」ボタンが押されたときに動く処理"""

    # ファイル選択の画面を表示します（CSVファイルだけが表示されるように絞り込み）
    file_path = filedialog.askopenfilename(
        title="旧CSV（比較元）を選択してください",
        filetypes=[("CSVファイル", "*.csv"), ("すべてのファイル", "*.*")]
    )

    # キャンセルした場合は空の文字 "" が返ってくるので、何もせず終わります
    if file_path == "":
        return

    # 選んだファイルの場所を、入力欄に表示します
    # StringVar（ストリングバー）は、画面の文字と変数をつなぐ入れ物です
    # set() で値を入れると、画面の表示も自動で変わります
    old_path_var.set(file_path)


def select_new_file():
    """「新CSVを選択」ボタンが押されたときに動く処理"""

    file_path = filedialog.askopenfilename(
        title="新CSV（比較先）を選択してください",
        filetypes=[("CSVファイル", "*.csv"), ("すべてのファイル", "*.*")]
    )

    if file_path == "":
        return

    new_path_var.set(file_path)


def compare_csv():
    """「比較を実行」ボタンが押されたときに動く処理"""

    # get() で、入力欄に入っているファイルの場所を取り出します
    old_path = old_path_var.get()
    new_path = new_path_var.get()

    # どちらかのファイルが選ばれていなければ、注意メッセージを出して終わります
    if old_path == "" or new_path == "":
        messagebox.showwarning("注意", "旧CSVと新CSVの両方を選択してください。")
        return

    # try ～ except は「エラーが起きても止まらないようにする」書き方です
    try:
        # ----------------------------------------
        # ① 2つのCSVファイルを読み込む
        # ----------------------------------------
        old_df = read_csv_file(old_path)
        new_df = read_csv_file(new_path)

        # 「社員ID」列が無いCSVの場合は、エラーメッセージを出して終わります
        # zip() を使うと、2つのリストから1つずつ組にして取り出せます
        for name, df in zip(["旧CSV", "新CSV"], [old_df, new_df]):
            if KEY_COLUMN not in df.columns:
                messagebox.showerror(
                    "エラー",
                    f"{name}に「{KEY_COLUMN}」列が見つかりません。\n"
                    f"見つかった列: {', '.join(df.columns)}"
                )
                return

        # ----------------------------------------
        # ② 追加データ・削除データを取り出す
        # ----------------------------------------
        # isin() は「その値が、もう一方のリストに含まれているか」を
        # True（含まれる）/ False（含まれない）で調べてくれます
        # 先頭の ~（チルダ）は「反対にする」という意味です
        #   → ~isin() で「含まれていないもの」を取り出せます

        # 追加データ：新CSVにあって、旧CSVに無い社員ID
        added_df = new_df[~new_df[KEY_COLUMN].isin(old_df[KEY_COLUMN])]

        # 削除データ：旧CSVにあって、新CSVに無い社員ID
        deleted_df = old_df[~old_df[KEY_COLUMN].isin(new_df[KEY_COLUMN])]

        # ----------------------------------------
        # ③ 結果を画面に表示する
        # ----------------------------------------
        result_text.config(state="normal")    # 書き込みできる状態にする
        result_text.delete("1.0", tk.END)     # 前回の表示を消す（先頭から最後まで）

        result_text.insert(tk.END, f"旧CSV件数: {len(old_df)}件\n")
        result_text.insert(tk.END, f"新CSV件数: {len(new_df)}件\n\n")
        result_text.insert(tk.END, f"追加データ: {len(added_df)}件\n")
        result_text.insert(tk.END, f"削除データ: {len(deleted_df)}件\n")

        # 社員IDの一覧も表示します（tolist() でリストに変換しています）
        if len(added_df) > 0:
            result_text.insert(tk.END, f"\n【追加された社員ID】\n")
            result_text.insert(tk.END, ", ".join(added_df[KEY_COLUMN].tolist()) + "\n")
        if len(deleted_df) > 0:
            result_text.insert(tk.END, f"\n【削除された社員ID】\n")
            result_text.insert(tk.END, ", ".join(deleted_df[KEY_COLUMN].tolist()) + "\n")

        result_text.config(state="disabled")  # 誤って書き換えないよう読み取り専用にする

        # ----------------------------------------
        # ④ 結果をExcelファイルに出力する
        # ----------------------------------------
        # 出力先は「新CSVと同じフォルダ」にします
        output_path = os.path.join(os.path.dirname(new_path), OUTPUT_FILE_NAME)

        save_excel(output_path, old_df, new_df, added_df, deleted_df)

        # ----------------------------------------
        # ⑤ 完了メッセージを表示する
        # ----------------------------------------
        messagebox.showinfo(
            "完了",
            f"比較が完了しました。\n\n"
            f"追加データ: {len(added_df)}件\n"
            f"削除データ: {len(deleted_df)}件\n\n"
            f"出力先:\n{output_path}"
        )

    except PermissionError:
        # compare_result.xlsx をExcelで開いたままだと、このエラーになります
        messagebox.showerror(
            "エラー",
            f"{OUTPUT_FILE_NAME} に保存できませんでした。\n"
            "Excelで開いている場合は閉じてから、もう一度実行してください。"
        )
    except Exception as e:
        # それ以外の予想していないエラーは、内容をそのまま表示します
        messagebox.showerror("エラー", f"処理中にエラーが発生しました。\n\n{e}")


def save_excel(output_path, old_df, new_df, added_df, deleted_df):
    """比較結果をExcelファイルに出力する処理"""

    # 「概要」シートに載せる表を作ります
    # 辞書（{ "列名": [値のリスト] }）から DataFrame（表）を作れます
    summary_df = pd.DataFrame({
        "項目": ["旧CSV件数", "新CSV件数", "追加データ件数", "削除データ件数"],
        "件数": [len(old_df), len(new_df), len(added_df), len(deleted_df)],
    })

    # ExcelWriter を使うと、1つのExcelファイルに複数のシートを書き込めます
    # engine="openpyxl" で、openpyxl を使ってExcelを作るように指定しています
    # with を使うと、書き終わったときに自動でファイルを保存して閉じてくれます
    with pd.ExcelWriter(output_path, engine="openpyxl") as writer:
        # to_excel() で表をシートに書き込みます
        # index=False は「左端の行番号（0, 1, 2...）は書かない」という指定です
        summary_df.to_excel(writer, sheet_name="概要", index=False)
        added_df.to_excel(writer, sheet_name="追加データ", index=False)
        deleted_df.to_excel(writer, sheet_name="削除データ", index=False)

        # 見やすくするため、各シートの列幅を少し広げます
        # writer.sheets で、シート名とシートの組を取り出せます
        for sheet in writer.sheets.values():
            for column_cells in sheet.columns:
                # column_letter は列の英字（A, B, C...）です
                column_letter = column_cells[0].column_letter
                sheet.column_dimensions[column_letter].width = 18


# ============================================
# 画面（ウィンドウ）を作る
# ============================================

# メインのウィンドウを作ります
root = tk.Tk()
root.title("CSV差分比較ツール")   # ウィンドウの上に表示されるタイトル
root.geometry("600x480")          # ウィンドウの大きさ（横x縦、単位はピクセル）

# 選んだファイルの場所を入れておく変数（StringVar）を用意します
old_path_var = tk.StringVar()
new_path_var = tk.StringVar()

# --- ファイル選択エリア ---
# Frame（フレーム）は、部品をまとめて並べるための入れ物です
file_frame = tk.Frame(root)
file_frame.pack(padx=10, pady=10, fill="x")

# grid() は、部品を「表のマス目」のように並べる方法です
# row=行番号、column=列番号（どちらも0から数えます）
# sticky="w" は「左寄せ」、padx/pady は余白です

# 1行目：旧CSV
tk.Label(file_frame, text="旧CSV（比較元）").grid(row=0, column=0, sticky="w", pady=5)
tk.Entry(file_frame, textvariable=old_path_var, width=50).grid(row=0, column=1, padx=5)
tk.Button(file_frame, text="選択", command=select_old_file).grid(row=0, column=2)

# 2行目：新CSV
tk.Label(file_frame, text="新CSV（比較先）").grid(row=1, column=0, sticky="w", pady=5)
tk.Entry(file_frame, textvariable=new_path_var, width=50).grid(row=1, column=1, padx=5)
tk.Button(file_frame, text="選択", command=select_new_file).grid(row=1, column=2)

# --- 比較実行ボタン ---
# command= に関数名を書くと、ボタンが押されたときにその関数が動きます
# （関数名の後ろに () は付けないのがポイントです）
compare_button = tk.Button(root, text="比較を実行", command=compare_csv, width=20)
compare_button.pack(pady=5)

# --- 結果を表示する欄 ---
tk.Label(root, text=f"比較結果（キー項目：{KEY_COLUMN}）").pack(pady=(10, 0))

# Text は複数行の文字を表示できる部品です
result_text = tk.Text(root, height=16, width=75, state="disabled")
result_text.pack(padx=10, pady=5)

# mainloop() で画面を表示し、ボタン操作などを待ち続けます
# （ウィンドウを閉じるまで、ここでプログラムが動き続けます）
root.mainloop()
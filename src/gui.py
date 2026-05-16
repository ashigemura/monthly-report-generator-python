import json
import tkinter as tk
import os
import sys

from tkinter import filedialog
from tkinter import messagebox
from report import create_report


# =========================
# ファイルパス
# =========================

sales_file_path = ''
product_file_path = ''
staff_file_path = ''

if getattr(sys, 'frozen', False):
    # Exe化されている場合（Exeがある場所を起点にする）
    BASE_DIR = os.path.dirname(sys.executable)
else:
    # 通常のPython実行（srcフォルダの1つ上を起点にする）
    BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

# =========================
# 商品CSV選択
# =========================

def select_product_file():

    global product_file_path

    product_selected_file = filedialog.askopenfilename(
        title='商品CSVを選択',
        filetypes=[('CSVファイル', '*.csv')]
    )

    # キャンセル時
    if not product_selected_file:
        return

    product_file_path = product_selected_file

    product_label.config(
        text=f'【 商品CSV 】\n{product_file_path}'
    )

# =========================
# 担当者CSV選択
# =========================

def select_staff_file():

    global staff_file_path

    staff_selected_file = filedialog.askopenfilename(
        title='担当者CSVを選択',
        filetypes=[('CSVファイル', '*.csv')]
    )

    # キャンセル時
    if not staff_selected_file:
        return

    staff_file_path = staff_selected_file

    staff_label.config(
        text=f'【 担当者CSV 】\n{staff_file_path}'
    )

# =========================
# 売上CSV選択
# =========================

def select_sales_file():

    global sales_file_path

    sales_selected_file = filedialog.askopenfilename(
        title='売上CSVを選択',
        filetypes=[('CSVファイル', '*.csv')]
    )

    # キャンセル時
    if not sales_selected_file:
        return

    sales_file_path = sales_selected_file

    sales_label.config(
        text=f'【 売上CSV 】\n{sales_file_path}'
    )

# =========================
# ログ表示
# =========================

def write_log(message):

    # ログ欄入力可
    log_text.config(state='normal')

    log_text.insert(
        tk.END,
        message + '\n'
    )
    log_text.see(tk.END)

    # ログ欄入力不可
    log_text.config(state='disabled')

    # GUI即時実行
    root.update_idletasks()

# =========================
# config保存
# =========================

# GUIで選択した設定値を、
# report.py から参照できるよう config.json に保存

def save_config(output_type):

    config = {
        "paths": {
            "sales_path": sales_file_path,
            "product_path": product_file_path,
            "staff_path": staff_file_path,
            "output_dir": os.path.join(BASE_DIR, "output")
        },

        "report": {
            "top_n": 10,
            "prev_ratio_min": 0.8,
            "prev_ratio_max": 1.1,
            "output_type": output_type
        },

        "output": {
            "graph_file": "sales_graph.png",
            "excel_prefix": "monthly_report"
        }
    }

    config_path = os.path.join(
        BASE_DIR,
        'config',
        'config.json'
    )

    with open(
        config_path,
        "w",
        encoding="utf-8"
    ) as f:
        json.dump(
            config,
            f,
            ensure_ascii=False,
            indent=4
        )

# =========================
# レポート生成
# =========================

def generate_report():

    # outputフォルダが無ければ作成
    os.makedirs(
        os.path.join(BASE_DIR, 'output'),
        exist_ok=True
    )

    # 過去ログのクリア
    log_text.config(state='normal')
    log_text.delete('1.0', tk.END)
    log_text.config(state='disabled')

    if not sales_file_path:
        messagebox.showerror(
            'エラー',
            '売上CSVが未選択です'
        )
        return

    if not product_file_path:
        messagebox.showerror(
            'エラー',
            '商品CSVが未選択です'
        )
        return

    if not staff_file_path:
        messagebox.showerror(
            'エラー',
            '担当者CSVが未選択です'
        )
        return

    try:

        # 実行ボタンをOFFにする
        generate_button.config(
            text='生成中...',
            state='disabled'
        )

        # 即時実行
        root.update_idletasks()

        # config保存
        os.makedirs(
            os.path.join(BASE_DIR, 'config'),
            exist_ok=True
        )
        save_config(output_type.get())

        # report.pyのcreate_report呼び出し
        result_path = create_report(write_log)
        csv_path = result_path["csv"]
        excel_path = result_path["excel"]

        # 実行ボタンをONにする
        generate_button.config(
            text='レポート生成',
            state='normal'
        )

        # パスからフォルダ名とファイル名を分解（完了メッセージ用）
        folder = ""
        if excel_path:
            folder = os.path.dirname(excel_path)
        elif csv_path:
            folder = os.path.dirname(csv_path)

        # 完了メッセージ作成
        msg = f'レポート生成完了\n\n【保存場所】\n{folder}\n\n'

        if excel_path:
            excel_filename = os.path.basename(excel_path) # ファイル名部分を取得
            msg += f'【Excelファイル名】\n{excel_filename}\n\n'
            
        if csv_path:
            csv_filename = os.path.basename(csv_path) # ファイル名部分を取得
            msg += f'【CSVファイル名】\n{csv_filename}'

        # 完了メッセージ表示
        messagebox.showinfo('完了', msg)

        # 作成したExcelを開く
        if excel_path:
            os.startfile(excel_path)

    except Exception as e:
        # 実行ボタンをONに戻す
        generate_button.config(
            text='レポート生成',
            state='normal'
        )

        messagebox.showerror('エラー', str(e))
        write_log(f'[ERROR] {e}')


# * * ウィンドウ作成 * * * * * * * * 
# =========================
# 説明文
# =========================

root = tk.Tk()

root.title('月次レポート生成ツール')
root.geometry('1000x810')

# 背景色
root.configure(bg='#f3f4f6')

# =========================
# 画面分割設定 上エリア
# =========================

top_frame = tk.Frame(
    root,
    bg='#f3f4f6'
)

top_frame.pack(
    pady=10
)

# =========================
# 画面分割設定 メインエリア
# =========================

main_frame = tk.Frame(
    root,
    bg='#f3f4f6'
)

main_frame.pack()

# =========================
# 画面分割設定 左エリア
# =========================

left_frame = tk.Frame(
     main_frame,
    bg='#f3f4f6'
)

left_frame.pack(
    side='left',
    padx=(50, 50),
    pady=20,
    anchor='n'
)

# =========================
# 画面分割設定 右エリア
# =========================

right_frame = tk.Frame(
     main_frame,
    bg='#f3f4f6'
)

right_frame.pack(
    side='right',
    padx=(0, 50),
    pady=20,
    anchor='n'
)

# =========================
# 画面分割設定 上エリア
# =========================
app_title = tk.Label(
    top_frame,
    text='月次レポート生成ツール',
    font=('Meiryo', 18, 'bold'),
    bg='#f3f4f6',
    fg='#1e293b'
)
app_title.pack(
    pady=(20, 10)
)

# 説明文1
title_label = tk.Label(
    top_frame,
    text='ボタンからCSVファイルを選択してください',
    font=('Meiryo', 12, 'bold'),
    bg='#f3f4f6'
)
title_label.pack(pady=(20, 15))

# 説明文2
description_label = tk.Label(
    top_frame,
    text='売上データ・商品マスタ・担当者マスタを読み込み、月次レポートを自動生成します。',
    font=('Meiryo', 10),
    bg='#f3f4f6',
    justify='left'
)
description_label.pack(pady=(0, 30))

# =========================
# 商品CSV選択
# =========================

product_label = tk.Label(
    left_frame,
    text='【 商品CSV 】未選択',
    wraplength=500,
    justify='left',
    anchor='w',
    font=('Meiryo', 10),
    bg='#f3f4f6'
)

product_label.pack(pady=10)

tk.Button(
    left_frame,
    text='商品CSV選択',
    command=select_product_file,
    width=20,
    font=('Meiryo', 11)
).pack(
    pady=(5, 30)
)

# =========================
# 担当者CSV選択
# =========================

staff_label = tk.Label(
    left_frame,
    text='【 担当者CSV 】未選択',
    wraplength=500,
    justify='left',
    anchor='w',
    font=('Meiryo', 10),
    bg='#f3f4f6'
)

staff_label.pack(pady=10)

tk.Button(
    left_frame,
    text='担当者CSV選択',
    command=select_staff_file,
    width=20,
    font=('Meiryo', 11)
).pack(
    pady=(5, 30)
)

# =========================
# 売上CSV選択
# =========================

sales_label = tk.Label(
    left_frame,
    text='【 売上CSV 】未選択',
    wraplength=500,
    justify='left',
    anchor='w',
    font=('Meiryo', 10),
    bg='#f3f4f6'
)

sales_label.pack(pady=10)

tk.Button(
    left_frame,
    text='売上CSV選択',
    command=select_sales_file,
    width=20,
    font=('Meiryo', 11)
).pack(
    pady=(5, 30)
)



# =========================
# 実行ボタン
# =========================

tk.Label(root, text='').pack(pady=10)

generate_button = tk.Button(
    left_frame,
    text='レポート生成',
    command=generate_report,
    width=20,
    bg='#2563eb',
    fg='white',
    font=('Meiryo', 11, 'bold')
)

generate_button.pack()

# =========================
# ログ欄（right_frame）
# =========================

log_label = tk.Label(
    right_frame,
    text='実行ログ',
    font=('Meiryo', 11, 'bold'),
    bg='#f3f4f6'
)

log_label.pack()

log_text = tk.Text(
    right_frame,
    height=12,
    width=25,
    font=('Meiryo', 10)
)

log_text.pack()

# =========================
# 出力形式
# =========================

output_type = tk.StringVar(value='excel')

# 出力形式選択
output_label = tk.Label(
    right_frame,
    text='出力形式',
    font=('Meiryo', 11, 'bold'),
    bg='#f3f4f6'
)

output_label.pack(pady=(20, 5))

# Excel
tk.Radiobutton(
    right_frame,
    text='Excel',
    variable=output_type,
    value='excel',
    bg='#f3f4f6',
    font=('Meiryo', 10)
).pack(anchor='w')

# CSV
tk.Radiobutton(
    right_frame,
    text='CSV',
    variable=output_type,
    value='csv',
    bg='#f3f4f6',
    font=('Meiryo', 10)
).pack(anchor='w')

# 両方
tk.Radiobutton(
    right_frame,
    text='両方',
    variable=output_type,
    value='both',
    bg='#f3f4f6',
    font=('Meiryo', 10)
).pack(anchor='w')

# =========================
# 画面表示
# =========================

root.mainloop()

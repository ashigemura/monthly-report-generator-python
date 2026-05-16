import json
import logging
import os
import random
import sys

from datetime import datetime

import matplotlib
matplotlib.use('Agg') #画像保存専用backend。
import matplotlib.pyplot as plt
import matplotlib.ticker as ticker
import pandas as pd

from openpyxl import load_workbook
from openpyxl.drawing.image import Image
from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


# =========================
# config読み込み
# =========================

if getattr(sys, 'frozen', False):
    # Exe化されている場合、Exe本体があるディレクトリ
    BASE_DIR = os.path.dirname(sys.executable)
else:
    # スクリプト実行時、srcフォルダの1つ上（プロジェクトルート）
    BASE_DIR = os.path.dirname(os.path.dirname(os.path.abspath(__file__)))

def load_config():

    config_path = os.path.join(
        BASE_DIR,
        'config',
        'config.json'
    )

    try:
        with open(config_path, "r", encoding="utf-8") as f:
            return json.load(f)

    except FileNotFoundError:
        raise FileNotFoundError('config.json が見つかりません')

    except json.JSONDecodeError:
        raise ValueError('config.json の形式が不正です')

# =========================
# ログ出力用関数
# =========================

def output_info_log(write_log, message):

    write_log(f'[INFO] {message}')
    logging.info(message)

# =========================
# CSV出力用関数
# =========================

def export_csv(summary_df, paths):

    today = datetime.now().strftime('%Y%m%d')

    csv_path = os.path.join(
        paths["output_dir"],
        f'report_{today}.csv'
    )

    summary_df.to_csv(
        csv_path,
        index=False,
        encoding='utf-8-sig'
    )

    return csv_path



# =========================
# 作成開始
# =========================

def create_report(write_log):

    # config設定読み込み
    config = load_config()

    paths = config["paths"]
    report_cfg = config["report"]
    output_cfg = config["output"]

    # 出力形式取得（Excel or CSV）
    output_type = report_cfg["output_type"]

    # パスを保持する変数を初期化
    csv_path = None
    excel_path = None

    # ログを書き込む前にoutputフォルダの存在を確認する
    os.makedirs(
        paths["output_dir"],
        exist_ok=True
    )

    # ログ設定
    logging.basicConfig(
        filename=os.path.join(paths["output_dir"], 'app.log'),
        filemode='w',  # 上書きモード
        level=logging.INFO,
        format='%(asctime)s [%(levelname)s] %(message)s',
        encoding='utf-8',
        force=True
    )

    try:

        # ① CSV読込 =========================

        sales_df = pd.read_csv(paths["sales_path"])
        product_df = pd.read_csv(paths["product_path"])
        staff_df = pd.read_csv(paths["staff_path"])

        message = 'CSV読込完了'
        output_info_log(write_log, message)

        # ② データ結合 =========================

        merged_df = sales_df.merge(product_df, on='商品ID')
        merged_df = merged_df.merge(staff_df, on='担当者ID')

        message = 'データ結合完了'
        output_info_log(write_log, message)

        # ③ 売上集計 =========================

        # 担当者名列をKeyとして、売上金額を集計
        summary_df = (
            merged_df
            .groupby('担当者名')['売上金額']
            .sum()
            .sort_values(ascending=False)
            .reset_index()
        )

        message = '売上集計完了'
        output_info_log(write_log, message)

        # ④ 順位列作成 =========================

        summary_df['順位'] = range(1, len(summary_df) + 1)

        # 列順指定
        summary_df = summary_df[[
            '順位',
            '担当者名',
            '売上金額'
        ]]

        message = 'ランキング作成完了'
        output_info_log(write_log, message)

        # ⑤ 前月比較（ダミー） =========================

        # 存在確認
        if summary_df.empty:
            msg = '集計対象のデータが0件です。'
            logging.error(f'{msg}')
            raise ValueError(msg)


        # ダミーデータ列作成（売上金額 * ランダムな数値）
        summary_df['前月売上'] = summary_df['売上金額'].apply(
            lambda x: int(
                x * random.uniform(
                    report_cfg["prev_ratio_min"],
                    report_cfg["prev_ratio_max"]
                )
            )
        )

        # 比率列作成
        # 前月売上が0の場合の0除算回避
        summary_df['前月比'] = (
            summary_df['売上金額']
            / summary_df['前月売上'].replace(0, 1)
            * 100
        ).round(1)

        message = '前月比較完了'
        output_info_log(write_log, message)

        # =========================
        # CSV出力
        # =========================

        if output_type in ['csv', 'both']:

            csv_path = export_csv(summary_df, paths)
            csv_path = os.path.abspath(csv_path) # 絶対パス化

            message = 'CSV出力完了'
            output_info_log(write_log, message)


        # CSVのみでなければExcel生成
        if output_type in ['excel', 'both']:

            # ⑥ グラフ生成 =========================

            # グラフの日本語文字化け回避
            plt.rcParams['font.family'] = 'Meiryo'
            plt.rcParams['axes.unicode_minus'] = False

            # 売上TOP10の担当者を抽出
            top10_df = summary_df.head(report_cfg["top_n"])

            fig, ax1 = plt.subplots(figsize=(8, 5))

            # 売上（棒グラフ）
            ax1.bar(
                top10_df['担当者名'],
                top10_df['売上金額'],
                color='skyblue',
                label='売上'
            )
            ax1.set_ylabel('売上金額')

            ax1.yaxis.set_major_formatter(
                ticker.StrMethodFormatter('{x:,.0f}')
            )

            # 前月比（折れ線・第2軸）
            ax2 = ax1.twinx()
            ax2.plot(
                top10_df['担当者名'],
                top10_df['前月比'],
                color='red',
                marker='o',
                label='前月比'
            )

            ax2.set_ylabel('前月比 (%)')

            # 100%基準線
            ax2.axhline(
                y=100,
                color='gray',
                linestyle='--',
                linewidth=1,
                label='前月比 (%)'
            )

            # 共通設定 =========================

            plt.title('売上 Top10 ＋ 前月比')

            # X軸ラベルを20度回転
            ax1.tick_params(axis='x', rotation=20)

            # タイトル、軸ラベル、目盛りが重ならないように、自動的に余白や位置を調整
            plt.tight_layout()

            # グラフ画像パス
            graph_path = os.path.join(
                paths["output_dir"],
                output_cfg["graph_file"]
            )

            # 凡例を表示（ax1とax2の両方）
            lines1, labels1 = ax1.get_legend_handles_labels()
            lines2, labels2 = ax2.get_legend_handles_labels()
            ax1.legend(lines1 + lines2, labels1 + labels2, loc='upper right')

            # グラフ保存
            plt.savefig(graph_path)
            plt.close(fig)

            message = 'グラフ生成完了'
            output_info_log(write_log, message)


            # =========================
            # Excel出力
            # =========================

            # ⑦ Excel作成 =========================

            # ブック名作成
            today = datetime.now().strftime('%Y%m%d')

            # Excel作成
            excel_path = os.path.join(
                paths["output_dir"],
                f'{output_cfg["excel_prefix"]}_{today}.xlsx'
            )
            excel_path = os.path.abspath(excel_path) # 絶対パス化

            with pd.ExcelWriter(excel_path, engine='openpyxl') as writer:
                summary_df.to_excel(
                    writer,
                    sheet_name='月次レポート',
                    index=False
                )

            message = 'Excel出力完了'
            output_info_log(write_log, message)


            # ⑧ Excel内容作成 =========================

            wb = load_workbook(excel_path)
            ws = wb['月次レポート']

            # フォント指定
            meiryo_font = Font(name='Meiryo')
            header_font = Font(name='Meiryo', bold=True)

            # 各種書式設定
            for row_idx, row in enumerate(ws.iter_rows(), start=1):

                for col_idx, cell in enumerate(row):

                    # フォント設定
                    # 1行目とそれ以外
                    if row_idx == 1:
                        cell.font = header_font
                    else:
                        cell.font = meiryo_font

                    # 数値フォーマット（データ行のみ）
                    if row_idx >= 2:
                        # C列（売上金額）
                        if col_idx == 2:
                            cell.number_format = '#,##0'
                        # D列（前月売上）
                        elif col_idx == 3:
                            cell.number_format = '#,##0'
                        # E列（前月比）
                        elif col_idx == 4:
                            cell.number_format = '0.0'

            # 図を貼り付け
            img = Image(graph_path)
            img.width = 800
            img.height = 500
            ws.add_image(img, 'G2')

            # ヘッダー固定
            ws.freeze_panes = 'A2'

            # フィルタ追加
            ws.auto_filter.ref = ws.dimensions

            # 列幅自動調整
            for col in ws.columns:
                max_length = 0
                column = col[0].column

                for cell in col:
                    try:
                        if len(str(cell.value)) > max_length:
                            max_length = len(str(cell.value))
                    except Exception:
                        pass

                adjusted_width = max_length + 5

                ws.column_dimensions[
                    get_column_letter(column)
                ].width = adjusted_width

            wb.save(excel_path)

            message = 'Excel内容作成完了'
            output_info_log(write_log, message)

        # 保存先をログに記入
        if csv_path:
            logging.info(f"CSV保存先: {csv_path}")

        if excel_path:
            logging.info(f"Excel保存先: {excel_path}")

        write_log('\n【 月次レポート生成完了 】')

        # 戻り値
        return {"csv": csv_path, "excel": excel_path}


# =========================
# Exception処理
# =========================

    except FileNotFoundError as e:
        write_log(f'[ERROR] {e}')
        logging.error(f'ファイルが見つかりません: {e}')
        raise

    except Exception as e:
        write_log(f'[ERROR] {str(e)}')
        logging.error(f'予期せぬエラーが発生しました: {str(e)}')
        raise
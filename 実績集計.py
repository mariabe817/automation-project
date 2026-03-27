import os
import glob
import pandas as pd
import xlwings as xw
from datetime import datetime 


result_dir = r"\\f-hikari02\管理本部\予算管理部\39期\ネットワーク\03.固定回線事業\02.指標管理"
write_dir = os.path.join(result_dir, "書出")

files = glob.glob(os.path.join(result_dir, "実績集計*.xlsx"))
if not files:
    raise FileNotFoundError("実績集計ファイルが見つかりません")
latest_file = max(files, key=os.path.getctime)
print("対象Excelファイル→", latest_file)

csv_files = glob.glob(os.path.join(write_dir, "*.csv"))

# xlwingsでExcelを開く
app = xw.App(visible=False)
wb = app.books.open(latest_file, update_links=True)

# 全シートのフィルターをリセット
for ws in wb.sheets:
    try:
        if ws.api.AutoFilterMode:
            ws.api.AutoFilter.ShowAllData()
            print(f"  [{ws.name}] フィルターをリセットしました")
    except Exception:
        pass

for csv_path in csv_files:
    basename = os.path.basename(csv_path)
    sheet_name = basename.split("_")[0]

    # シート名存在確認
    sheetnames = [sheet.name for sheet in wb.sheets]
    if sheet_name not in sheetnames:
        print(f"シート {sheet_name} はありません。スキップ")
        continue

    print(f"--- {sheet_name} ← {basename} 貼り付け ---")
    ws = wb.sheets[sheet_name]

    start_row = 12  # 貼り付け開始行
    start_col = 1   # 貼り付け開始列（=1列目: A列）

    # CSV読込（UTF-8優先、ダメならcp932）
    try:
        df = pd.read_csv(csv_path, encoding='utf-8-sig')
    except UnicodeDecodeError:
        df = pd.read_csv(csv_path, encoding='cp932')

    # ▼「iPad獲得」だけ絞り込み処理 ▼
    if sheet_name == "iPad獲得":
        df["課金開始日"] = pd.to_datetime(df["課金開始日"], errors="coerce")
        cutoff = pd.to_datetime("2024-12-01")
        before_rows = len(df)
        df = df[df["課金開始日"] >= cutoff].copy()
        after_rows = len(df)
        print(
            f"iPad獲得: 課金開始日で {cutoff.date()} 以降に絞り込み "
            f"({before_rows} 行 → {after_rows} 行)"
        )
    # ▲ ここまでがiPad獲得だけの絞り込み処理 ▲

    # CSV側に1行も残っていない場合
    if df.empty:
        print(f"{sheet_name}: 条件に合うデータがないため、貼り付けは行いません（既存データのみクリアの対象にも含めません）。")
        num_rows, num_cols = 0, 0
    else:
        num_rows, num_cols = df.shape

    # そのシートで、start_row 行目以降の「最終行」を取得
    used_last_row = ws.used_range.last_cell.row
    if used_last_row < start_row:
        used_last_row = start_row

    if num_cols > 0:
        # 元データ部分だけクリア
        # 行: start_row 〜 used_last_row
        # 列: start_col 〜 start_col + num_cols - 1（= CSVの列数ぶんだけ）
        clear_last_col = start_col + num_cols - 1
        formula_col = start_col + num_cols  # CSVの最終列の右隣り

        # 計算式列の最終行を列専用で取得してテンプレートを取得
        sheet_last_row = ws.cells.last_cell.row
        formula_last_row = ws.range((sheet_last_row, formula_col)).end('up').row
        if formula_last_row >= start_row:
            template_formula = ws.range((formula_last_row, formula_col)).formula
        else:
            template_formula = ""

        ws.range((start_row, start_col), (used_last_row, clear_last_col)).value = None

        # CSVデータを貼り付け（A12から、CSVの行×列ぶん）
        ws.range((start_row, start_col)).value = df.values.tolist()

        # 計算式を新しい最終行まで伸ばす
        if template_formula:
            new_last_row = start_row + num_rows - 1
            ws.range((start_row, formula_col)).formula = template_formula
            if new_last_row > start_row:
                ws.range((start_row, formula_col), (new_last_row, formula_col)).api.FillDown()
            print(f"  計算式を{new_last_row}行まで伸ばしました（{formula_col}列）")
        else:
            print(f"  計算式テンプレートが見つかりませんでした（{formula_col}列 {used_last_row}行）")

        print(f"→ {sheet_name} 貼り付け完了（{num_rows} 行, {num_cols} 列）")
    else:
        print(f"{sheet_name}: 貼り付け対象となる列がありません（スキップ）。")

# 保存時の処理
today = datetime.now().strftime('%Y%m%d')
base_name = f"実績集計{today}.xlsx"
save_path = os.path.join(result_dir, base_name)

suffix = 1
while os.path.exists(save_path):
    save_name = f"実績集計{today}_{suffix:02d}.xlsx"
    save_path = os.path.join(result_dir, save_name)
    suffix += 1

wb.save(save_path)
print(f"書き出し完了: {save_path}")
wb.close()

app.quit()

input("処理が完了しました。Enterキーを押して終了します...")

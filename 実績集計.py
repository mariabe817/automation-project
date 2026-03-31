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

        # 計算式が入っている列の範囲を特定（formula_col から右に連続している列まで）
        formula_col_end = formula_col
        while ws.range((start_row, formula_col_end)).formula:
            formula_col_end += 1
        formula_col_end -= 1  # 最後に計算式があった列

        ws.range((start_row, start_col), (used_last_row, clear_last_col)).value = None

        # CSVデータを貼り付け（A12から、CSVの行×列ぶん）
        ws.range((start_row, start_col)).value = df.values.tolist()

        # 計算式を新しい最終行まで伸ばす
        if formula_col_end >= formula_col:
            new_last_row = start_row + num_rows - 1
            if new_last_row > start_row:
                ws.range((start_row, formula_col), (new_last_row, formula_col_end)).api.FillDown()
            print(f"  計算式を{new_last_row}行まで伸ばしました（{formula_col}列〜{formula_col_end}列）")
        else:
            print(f"  計算式テンプレートが見つかりませんでした（{formula_col}列 {used_last_row}行）")

        print(f"→ {sheet_name} 貼り付け完了（{num_rows} 行, {num_cols} 列）")
    else:
        print(f"{sheet_name}: 貼り付け対象となる列がありません（スキップ）。")

# ── BiZiMoでんき：別Excelからデータ取得 ──────────────────────────
biz_src_dir = r"\\F-hikari02\法人事業本部\法人パートナー本部\NW営業部\フォーマット\BiZiMoでんきハイホーエネルギーロードマップロードマップ進捗"
biz_src_files = glob.glob(os.path.join(biz_src_dir, "【RM】BiZiMoでんき1*.xlsm"))
if not biz_src_files:
    print("BiZiMoでんき元ファイルが見つかりませんでした。スキップします。")
else:
    biz_src_file = max(biz_src_files, key=os.path.getctime)
    print(f"BiZiMoでんき元ファイル→ {biz_src_file}")

    df_biz = pd.read_excel(biz_src_file, sheet_name='Sheet2', header=6, usecols='R:AZ', engine='openpyxl')

    # 契約確認コールＯＫ日でフィルタ
    date_col = "契約確認コールＯＫ日"
    df_biz[date_col] = pd.to_datetime(df_biz[date_col], errors='coerce')
    cutoff = pd.to_datetime("2025-04-01")
    before_rows = len(df_biz)
    df_biz = df_biz[df_biz[date_col] >= cutoff].copy()
    print(f"  フィルタ後: {before_rows} 行 → {len(df_biz)} 行")

    biz_sheet_name = "BiZiMoでんき"
    if biz_sheet_name not in [s.name for s in wb.sheets]:
        print(f"シート {biz_sheet_name} が見つかりません。スキップします。")
    elif df_biz.empty:
        print(f"{biz_sheet_name}: 条件に合うデータがないため貼り付けをスキップします。")
    else:
        ws = wb.sheets[biz_sheet_name]
        start_row = 14   # データ開始行
        start_col = 21   # U列
        num_rows, num_cols = df_biz.shape

        used_last_row = ws.used_range.last_cell.row
        if used_last_row < start_row:
            used_last_row = start_row

        # 計算式列の範囲を特定（start_col の左側を連続してチェック）
        formula_col_right = start_col - 1  # T列
        formula_col_left = formula_col_right
        while formula_col_left > 0 and ws.range((start_row, formula_col_left)).formula:
            formula_col_left -= 1
        formula_col_left += 1  # 最初に計算式があった列

        # 元データクリア
        clear_last_col = start_col + num_cols - 1
        ws.range((start_row, start_col), (used_last_row, clear_last_col)).value = None

        # データ貼り付け
        ws.range((start_row, start_col)).value = df_biz.values.tolist()

        # 計算式を新しい最終行まで伸ばす（左側）
        new_last_row = start_row + num_rows - 1
        if formula_col_left <= formula_col_right and new_last_row > start_row:
            ws.range((start_row, formula_col_left), (new_last_row, formula_col_right)).api.FillDown()
            print(f"  計算式を{new_last_row}行まで伸ばしました（{formula_col_left}列〜{formula_col_right}列）")

        print(f"→ {biz_sheet_name} 貼り付け完了（{num_rows} 行, {num_cols} 列）")

# ── iPadレ点：別Excelからデータ取得 ──────────────────────────
ipad_src_dir = r"\\f-hikari02\管理本部\予算管理部\39期\キャリア\02.法人モバイル\02.件数"
ipad_src_files = glob.glob(os.path.join(ipad_src_dir, "モバイルレ点*.xlsx"))
if not ipad_src_files:
    print("モバイルレ点元ファイルが見つかりませんでした。スキップします。")
else:
    ipad_src_file = max(ipad_src_files, key=os.path.getctime)
    print(f"モバイルレ点元ファイル→ {ipad_src_file}")

    df_ipad = pd.read_excel(ipad_src_file, sheet_name='まるトクレ点実績', header=4, usecols='A:AZ', engine='openpyxl')

    # 販路が法人回線のもので絞り込み
    filter_col = "販路"
    before_rows = len(df_ipad)
    df_ipad = df_ipad[df_ipad[filter_col] == "法人回線"].copy()
    print(f"  フィルタ後: {before_rows} 行 → {len(df_ipad)} 行")

    ipad_sheet_name = "iPadレ点"
    if ipad_sheet_name not in [s.name for s in wb.sheets]:
        print(f"シート {ipad_sheet_name} が見つかりません。スキップします。")
    elif df_ipad.empty:
        print(f"{ipad_sheet_name}: 条件に合うデータがないため貼り付けをスキップします。")
    else:
        ws = wb.sheets[ipad_sheet_name]
        start_row = 8    # データ開始行（8行目）
        start_col = 13   # M列
        num_rows, num_cols = df_ipad.shape

        used_last_row = ws.used_range.last_cell.row
        if used_last_row < start_row:
            used_last_row = start_row

        # 計算式列の範囲を特定（start_col の左側：A列〜L列）
        formula_col_right = start_col - 1  # L列
        formula_col_left = formula_col_right
        while formula_col_left > 0 and ws.range((start_row, formula_col_left)).formula:
            formula_col_left -= 1
        formula_col_left += 1  # 最初に計算式があった列

        # 元データクリア
        clear_last_col = start_col + num_cols - 1
        ws.range((start_row, start_col), (used_last_row, clear_last_col)).value = None

        # データ貼り付け
        ws.range((start_row, start_col)).value = df_ipad.values.tolist()

        # 計算式を新しい最終行まで伸ばす（左側：A〜L列）
        new_last_row = start_row + num_rows - 1
        if formula_col_left <= formula_col_right and new_last_row > start_row:
            ws.range((start_row, formula_col_left), (new_last_row, formula_col_right)).api.FillDown()
            print(f"  計算式を{new_last_row}行まで伸ばしました（{formula_col_left}列〜{formula_col_right}列）")

        print(f"→ {ipad_sheet_name} 貼り付け完了（{num_rows} 行, {num_cols} 列）")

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

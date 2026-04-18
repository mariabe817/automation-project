import win32com.client
import os
import glob
from datetime import datetime

# 設定
FOLDER = r"\\f-hikari02\管理本部\予算管理部\39期\ネットワーク\03.固定回線事業\04.解約保有"
FILE_PREFIX = "自社コラボ保有計算_"
FILE_EXT = ".xlsb"
MASTER_SHEET = "単価マスタ"
MASTER_D_COL = 4  # D列
MASTER_E_COL = 5  # E列

# シートごとの設定
SHEET_CONFIGS = [
    {
        "sheet_name": "コラボ保有ODBC",
        "formula_start_col": 12,  # L列
        "formula_end_col": 26,    # Z列
        "data_start_row": 6,
        "error_col": 25,          # Y列
        "extract_col": 24,        # X列
    },
    {
        "sheet_name": "電話保有ODBC",
        "formula_start_col": 16,  # P列
        "formula_end_col": 27,    # AA列
        "data_start_row": 5,
        "error_col": 26,          # Z列
        "extract_col": 25,        # Y列
    },
]

XL_ERR_NA = 2042
XL_UP = -4162
XL_PASTE_VALUES = -4163
XL_PASTE_FORMULAS = -4122


def find_latest_file(folder, prefix, ext):
    pattern = os.path.join(folder, f"{prefix}*{ext}")
    files = glob.glob(pattern)
    if not files:
        raise FileNotFoundError(f"対象ファイルが見つかりません: {pattern}")
    files.sort(key=lambda f: os.path.basename(f), reverse=True)
    return files[0]


def get_save_path(folder, prefix, ext):
    today = datetime.now().strftime("%Y%m%d")
    base_path = os.path.join(folder, f"{prefix}{today}{ext}")
    if not os.path.exists(base_path):
        return base_path
    i = 1
    while True:
        numbered_path = os.path.join(folder, f"{prefix}{today}_{i:02d}{ext}")
        if not os.path.exists(numbered_path):
            return numbered_path
        i += 1


def get_last_row(sheet, ref_col):
    return sheet.Cells(sheet.Rows.Count, ref_col).End(XL_UP).Row


def refresh_sheet_connections(workbook, sheet_name):
    sheet = workbook.Sheets(sheet_name)
    refreshed = False
    for qt in sheet.QueryTables:
        qt.Refresh(BackgroundQuery=False)
        refreshed = True
    for lo in sheet.ListObjects:
        if lo.QueryTable is not None:
            lo.QueryTable.Refresh(BackgroundQuery=False)
            refreshed = True
    if not refreshed:
        print(f"  警告: {sheet_name} に更新対象の接続が見つかりませんでした")


def apply_formulas(sheet, config, last_data_row, excel):
    """1行目の計算式テンプレートをデータ行に貼り付け"""
    start_col = config["formula_start_col"]
    end_col = config["formula_end_col"]
    data_start_row = config["data_start_row"]

    sheet.AutoFilterMode = False  # フィルター有効時に中間行がスキップされる問題を防ぐ

    for col in range(start_col, end_col + 1):
        formula = sheet.Cells(1, col).FormulaR1C1
        if formula and str(formula).startswith("="):
            dest_range = sheet.Range(
                sheet.Cells(data_start_row, col),
                sheet.Cells(last_data_row, col)
            )
            dest_range.FormulaR1C1 = formula


def convert_to_values(sheet, config, last_data_row):
    """計算式列を値に変換"""
    start_col = config["formula_start_col"]
    end_col = config["formula_end_col"]
    data_start_row = config["data_start_row"]

    target_range = sheet.Range(
        sheet.Cells(data_start_row, start_col),
        sheet.Cells(last_data_row, end_col)
    )
    target_range.Copy()
    target_range.PasteSpecial(Paste=XL_PASTE_VALUES)


def extract_na_values(sheet, config, last_data_row):
    """エラー列が#N/Aの行から抽出列の値を重複なしで取得（SpecialCellsで高速検索）"""
    data_start_row = config["data_start_row"]
    error_col = config["error_col"]
    extract_col = config["extract_col"]

    XL_CELL_TYPE_FORMULAS = -4123
    XL_ERRORS = 16

    error_range = sheet.Range(
        sheet.Cells(data_start_row, error_col),
        sheet.Cells(last_data_row, error_col)
    )

    seen = set()
    unique_values = []

    try:
        na_cells = error_range.SpecialCells(XL_CELL_TYPE_FORMULAS, XL_ERRORS)
        for cell in na_cells:
            val = sheet.Cells(cell.Row, extract_col).Value
            if val is not None and val not in seen:
                seen.add(val)
                unique_values.append(val)
    except Exception:
        pass  # エラーセルが存在しない場合

    return unique_values


def append_to_master(workbook, values):
    """単価マスタのD列最下行に追加し、E列の計算式を伸ばす"""
    if not values:
        print("  追加するデータがありません")
        return

    master = workbook.Sheets(MASTER_SHEET)
    last_row = get_last_row(master, MASTER_D_COL)

    # E列の計算式を取得
    e_formula = master.Cells(last_row, MASTER_E_COL).Formula

    # D列にデータを追加
    for i, val in enumerate(values):
        master.Cells(last_row + 1 + i, MASTER_D_COL).Value = val

    # E列の計算式を伸ばす
    if e_formula:
        src_cell = master.Cells(last_row, MASTER_E_COL)
        dst_range = master.Range(
            master.Cells(last_row + 1, MASTER_E_COL),
            master.Cells(last_row + len(values), MASTER_E_COL)
        )
        src_cell.Copy()
        dst_range.PasteSpecial(Paste=XL_PASTE_FORMULAS)

    print(f"  {len(values)}件を単価マスタに追加しました")


def main():
    print("処理を開始します...")

    print("最新ファイルを検索中...")
    source_file = find_latest_file(FOLDER, FILE_PREFIX, FILE_EXT)
    print(f"対象ファイル: {source_file}")

    save_path = get_save_path(FOLDER, FILE_PREFIX, FILE_EXT)
    print(f"保存先: {save_path}")

    print("Excelを起動中...")
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False

    try:
        print("ファイルを開いています...")
        excel.AskToUpdateLinks = False
        workbook = excel.Workbooks.Open(source_file, UpdateLinks=3)

        # コラボシートを前回シートに値貼り付け
        print("「コラボ」→「前回」シートへ値貼り付け中...")
        sheet_collab = workbook.Sheets("コラボ")
        sheet_collab.AutoFilterMode = False  # フィルター有効時に列コピーが正しく動かない問題を防ぐ
        sheet_collab.Cells.Copy()
        sheet_zenkai = workbook.Sheets("前回")
        sheet_zenkai.Cells.PasteSpecial(Paste=XL_PASTE_VALUES)
        excel.CutCopyMode = False
        print("値貼り付け完了")

        # コラボシートのB2（yyyymm形式）を翌月に更新し、列の数式を入れ替え
        print("コラボシートの更新月処理中...")
        current_ym = int(sheet_collab.Range("B2").Value)

        # B2を翌月に更新
        year = current_ym // 100
        month = current_ym % 100
        next_ym = (year + 1) * 100 + 1 if month == 12 else current_ym + 1
        sheet_collab.Range("B2").Value = next_ym
        print(f"  B2: {current_ym} → {next_ym}")

        # 4行目で更新後月（next_ym）の列を検索
        target_col = None
        for col in range(1, 200):
            val = sheet_collab.Cells(4, col).Value
            if val is None:
                continue
            try:
                if int(val) == next_ym:
                    target_col = col
                    break
            except (ValueError, TypeError):
                pass

        if target_col is not None:
            left_col = target_col - 1
            print(f"  4行目で{next_ym}を{target_col}列目に発見（左隣は{left_col}列目）")
            last_row = get_last_row(sheet_collab, target_col)
            # 退避: 更新後月列（next_ym）の式を翌々月列に退避
            for row in range(1, last_row + 1):
                formula = sheet_collab.Cells(row, target_col).FormulaR1C1
                if formula and str(formula).startswith("="):
                    sheet_collab.Cells(row, target_col + 1).FormulaR1C1 = formula
            # 置き換え: 左隣列の式と書式（塗りつぶし）を更新後月列にコピー
            for row in range(1, last_row + 1):
                src = sheet_collab.Cells(row, left_col)
                dst = sheet_collab.Cells(row, target_col)
                formula = src.FormulaR1C1
                if formula and str(formula).startswith("="):
                    dst.FormulaR1C1 = formula
                dst.Interior.Pattern = src.Interior.Pattern
                dst.Interior.Color = src.Interior.Color
            print(f"  列の数式入れ替え完了")
        else:
            print(f"  警告: 4行目に{next_ym}が見つかりませんでした")

        # 全シートのODBC更新
        for config in SHEET_CONFIGS:
            sheet_name = config["sheet_name"]
            try:
                print(f"[{sheet_name}] ODBC接続を更新中...")
                refresh_sheet_connections(workbook, sheet_name)
                print(f"[{sheet_name}] 更新完了")
            except Exception as e:
                print(f"エラー ({sheet_name}): {e}")

        # 全シートの計算式貼り付け・再計算・値変換・エラー抽出
        for config in SHEET_CONFIGS:
            sheet_name = config["sheet_name"]
            print(f"[{sheet_name}] 処理開始...")

            sheet = workbook.Sheets(sheet_name)
            last_data_row = get_last_row(sheet, config["formula_start_col"] - 1)
            print(f"  データ最終行: {last_data_row}行")

            print(f"  計算式を貼り付け中...")
            apply_formulas(sheet, config, last_data_row, excel)

            print(f"  再計算中...")
            excel.CalculateFull()

            print(f"  #N/Aエラーを抽出中...")
            na_values = extract_na_values(sheet, config, last_data_row)
            print(f"  {len(na_values)}件のエラーを検出")

            print(f"  単価マスタに追加中...")
            append_to_master(workbook, na_values)

            print(f"  値に変換中...")
            convert_to_values(sheet, config, last_data_row)

        print("ファイルを保存中...")
        workbook.SaveAs(save_path, FileFormat=50)  # 50 = xlExcelBinary (.xlsb)
        print(f"保存完了: {save_path}")
        print("全ての処理が完了しました。")

    finally:
        try:
            workbook.Close(SaveChanges=False)
        except Exception:
            pass
        excel.Quit()


if __name__ == "__main__":
    main()

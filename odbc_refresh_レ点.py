import win32com.client
import os
import glob
from datetime import datetime

# 設定
FOLDER = r"\\f-hikari02\管理本部\予算管理部\39期\ネットワーク\03.固定回線事業\04.解約保有"
FILE_PREFIX = "レ点保有計算_"
FILE_EXT = ".xlsb"
SHEET_NAME = "odbc"

FORMULA_START_COL = 16  # P列
FORMULA_END_COL = 25    # Y列
DATA_START_ROW = 7      # データ開始行
ERROR_COL = 21          # U列
EXTRACT_COL = 13        # M列
OUTPUT_COL = 27         # AA列（抽出結果の出力先）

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


def refresh_sheet_connections(sheet):
    refreshed = False
    for qt in sheet.QueryTables:
        qt.Refresh(BackgroundQuery=False)
        refreshed = True
    for lo in sheet.ListObjects:
        if lo.QueryTable is not None:
            lo.QueryTable.Refresh(BackgroundQuery=False)
            refreshed = True
    if not refreshed:
        print(f"  警告: {SHEET_NAME} に更新対象の接続が見つかりませんでした")


def apply_formulas(sheet, last_data_row):
    """P2~Y2の計算式テンプレートをデータ行に貼り付け"""
    template_range = sheet.Range(
        sheet.Cells(2, FORMULA_START_COL),
        sheet.Cells(2, FORMULA_END_COL)
    )
    template_range.Copy()
    sheet.Cells(DATA_START_ROW, FORMULA_START_COL).PasteSpecial(Paste=XL_PASTE_FORMULAS)

    if last_data_row > DATA_START_ROW:
        fill_range = sheet.Range(
            sheet.Cells(DATA_START_ROW, FORMULA_START_COL),
            sheet.Cells(last_data_row, FORMULA_END_COL)
        )
        fill_range.FillDown()


def convert_to_values(sheet, last_data_row):
    """計算式列を値に変換"""
    target_range = sheet.Range(
        sheet.Cells(DATA_START_ROW, FORMULA_START_COL),
        sheet.Cells(last_data_row, FORMULA_END_COL)
    )
    target_range.Copy()
    target_range.PasteSpecial(Paste=XL_PASTE_VALUES)


def extract_na_values(sheet, last_data_row):
    """U列が#N/AのM列値を重複なしで抽出（SpecialCells + 文字列フォールバック）"""
    XL_CELL_TYPE_FORMULAS = -4123
    XL_ERRORS = 16

    error_range = sheet.Range(
        sheet.Cells(DATA_START_ROW, ERROR_COL),
        sheet.Cells(last_data_row, ERROR_COL)
    )

    seen = set()
    unique_values = []

    try:
        na_cells = error_range.SpecialCells(XL_CELL_TYPE_FORMULAS, XL_ERRORS)
        for cell in na_cells:
            val = sheet.Cells(cell.Row, EXTRACT_COL).Value
            if val is not None and val not in seen:
                seen.add(val)
                unique_values.append(val)
    except Exception:
        pass  # エラーセルが存在しない場合

    return unique_values


def append_to_output_col(sheet, values):
    """同シートのAA列最下行にデータを追加（AB列は空欄のまま）"""
    if not values:
        print("  追加するデータがありません")
        return

    last_row = get_last_row(sheet, OUTPUT_COL)
    for i, val in enumerate(values):
        sheet.Cells(last_row + 1 + i, OUTPUT_COL).Value = val

    print(f"  {len(values)}件をAA列に追加しました")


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
        sheet = workbook.Sheets(SHEET_NAME)

        # サマリシートをサマリ値シートに値貼り付け
        print("「サマリ」→「サマリ値」シートへ値貼り付け中...")
        sheet_summary = workbook.Sheets("サマリ")
        sheet_summary.Cells.Copy()
        sheet_summary_val = workbook.Sheets("サマリ値")
        sheet_summary_val.Cells.PasteSpecial(Paste=XL_PASTE_VALUES)
        excel.CutCopyMode = False
        print("値貼り付け完了")

        # パラメーターシートのB2（yyyymm形式）を翌月に更新
        print("パラメーターシートの更新月を翌月に更新中...")
        sheet_param = workbook.Sheets("パラメーター")
        current_ym = int(sheet_param.Range("B2").Value)
        year = current_ym // 100
        month = current_ym % 100
        if month == 12:
            next_ym = (year + 1) * 100 + 1
        else:
            next_ym = current_ym + 1
        sheet_param.Range("B2").Value = next_ym
        print(f"  {current_ym} → {next_ym}")

        print(f"[{SHEET_NAME}] ODBC接続を更新中...")
        refresh_sheet_connections(sheet)
        print(f"[{SHEET_NAME}] 更新完了")

        last_data_row = get_last_row(sheet, 1)
        print(f"データ最終行: {last_data_row}行")

        print("計算式を貼り付け中...")
        apply_formulas(sheet, last_data_row)

        print("再計算中...")
        excel.Calculate()

        print("#N/Aエラーを抽出中...")
        na_values = extract_na_values(sheet, last_data_row)

        print("値に変換中...")
        convert_to_values(sheet, last_data_row)
        print(f"  {len(na_values)}件のエラーを検出")

        print("AA列に追加中...")
        append_to_output_col(sheet, na_values)

        print("ファイルを保存中...")
        workbook.SaveAs(save_path)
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

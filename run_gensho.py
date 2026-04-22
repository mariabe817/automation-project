import os
import re
from datetime import datetime, date
import pythoncom
import win32com.client as win32

# ====== 設定（必要ならここだけ変更） ======
TARGET_MONTH = "2026/4/1"   # 更新月（A列に入る日付・列検索キーのベース）

# --- 操作ファイル（DST） ---
DST_FOLDER = r"\\f-hikari02\管理本部\予算管理部\39期\ネットワーク\03.固定回線事業\04.解約保有\DB登録"
DST_PREFIX = "39期減少指標_ネットワーク_"
DST_EXT    = ".xlsx"
DST_SHEET  = "減少指標"

# --- コピー元1：自社コラボ保有計算 ---
SRC1_FOLDER     = r"\\f-hikari02\管理本部\予算管理部\39期\ネットワーク\03.固定回線事業\04.解約保有"
SRC1_PREFIX     = "自社コラボ保有計算_"
SRC1_EXT        = ".xlsb"
SRC1_SHEET      = "コラボ"
SRC1_HEADER_ROW = 4
SRC1_DATA_ROWS  = (29, 33)    # 件数行範囲（H列用）
SRC1_PRICE_ROWS = (140, 144)  # 単価行範囲（J列用）
SRC1_LABEL_COL  = 4           # F列用の固定列（D列）

# --- コピー元3：レ点保有計算 ---
SRC3_FOLDER      = SRC1_FOLDER  # 同フォルダ
SRC3_PREFIX      = "レ点保有計算_"
SRC3_EXT         = ".xlsb"
SRC3_SHEET_MAIN  = "サマリ"
SRC3_SHEET_PARAM = "パラメーター"
SRC3_HEADER_ROW  = 8
SRC3_DATA_ROWS   = [186, 189, 191, 192, 195, 196, 197, 201, 202, 203, 204, 205]  # 非連続12行
SRC3_PARAM_ROWS  = (9, 20)   # B9:B20（F列用）/ M9:M20（J列用）
SRC3_LABEL_COL   = 2         # F列用：B列（パラメーター）
SRC3_PARAM_COL   = 13        # J列用：M列（パラメーター）

# --- コピー元4：iPad電気保有計算 ---
SRC4_FOLDER = SRC1_FOLDER
SRC4_PREFIX = "iPad電気保有計算_"
SRC4_EXT    = ".xlsb"

SRC4_SHEETS = [
    {
        "name":       "iPadサマリ",
        "header_row": 4,
        "h_rows":     [16, 18, 21],
        "j_rows":     [53, 55, 58],
        "f_fixed":    ["iPad", "iPadレ点おまかせ安心", "iPadレ点クラウドバックアップ"],
        "f_col":      None,
        "f_rows":     None,
        "b_val":      "その他",
        "d_val":      "その他",
        "e_val":      "iPad",
    },
    {
        "name":       "自社ISPサマリ",
        "header_row": 4,
        "h_rows":     list(range(40, 43)),
        "j_rows":     list(range(33, 36)),
        "f_fixed":    None,
        "f_col":      4,
        "f_rows":     list(range(40, 43)),
        "b_val":      "自社ISP",
        "d_val":      "自社ISP",
        "e_val":      "自社ISP",
    },
    {
        "name":       "でんきサマリ",
        "header_row": 4,
        "h_rows":     list(range(12, 14)),
        "j_rows":     list(range(33, 35)),
        "f_fixed":    None,
        "f_col":      4,
        "f_rows":     list(range(12, 14)),
        "b_val":      "その他",
        "d_val":      "その他",
        "e_val":      "BiZiMoでんき",
    },
]

# --- コピー元2：ビジネスWi-Fi保有計算 ---
SRC2_FOLDER      = SRC1_FOLDER  # 同フォルダ
SRC2_PREFIX      = "ビジネスWi-Fi保有計算_"
SRC2_EXT         = ".xlsb"
SRC2_SHEET_MAIN  = "samari"
SRC2_SHEET_PARAM = "パラメーター"
SRC2_HEADER_ROW  = 8
SRC2_FIXED_COL   = 8   # F列用：H列（samari固定列）
SRC2_PARAM_COL   = 13  # J列用：M列（パラメーターシート固定列）

SRC2_GROUPS = [
    {
        "rows": (234, 237),
        "b_val": "自社レ点",
        "d_val": "自社レ点",
        "e_val": "サポートパック",
        "param_rows": (9, 12),
    },
    {
        "rows": (249, 265),
        "b_val": "ビジネスWiFi",
        "d_val": "ビジネスWiFi",
        "e_val": "ビジネスWiFi",
        "param_rows": (13, 29),
    },
]

# 貼付列番号（A=1）
COL_A, COL_B, COL_C, COL_D, COL_E = 1, 2, 3, 4, 5
COL_F, COL_G, COL_H, COL_I, COL_J, COL_K = 6, 7, 8, 9, 10, 11
WRITE_WIDTH = 11  # A〜K

# K列：直前行から数式コピー
FILL_FORMULA_COL_RANGES = [(COL_K, COL_K)]

xlUp = -4162
# ==========================================


def parse_date_suffix(filename: str, ext: str = ".xlsx"):
    pattern = r"(\d{8})(?:_(\d{2}))?" + re.escape(ext) + "$"
    m = re.search(pattern, filename, re.IGNORECASE)
    if not m:
        return None
    yyyymmdd = int(m.group(1))
    suffix = int(m.group(2)) if m.group(2) else 0
    return yyyymmdd, suffix


def pick_latest_file(folder: str, prefix: str, ext: str = ".xlsx"):
    files = [f for f in os.listdir(folder)
             if f.startswith(prefix) and f.lower().endswith(ext.lower())]
    candidates = []
    for f in files:
        ds = parse_date_suffix(f, ext)
        if ds:
            candidates.append((ds[0], ds[1], f))
    if not candidates:
        raise FileNotFoundError(f"該当ファイルが見つかりません: {folder}\\{prefix}*{ext}")
    candidates.sort()
    return os.path.join(folder, candidates[-1][2])


def decide_save_name(folder: str, prefix: str, opened_filename: str, today_yyyymmdd: str):
    opened_base = os.path.basename(opened_filename)
    opened_parsed = parse_date_suffix(opened_base, DST_EXT)
    opened_date = str(opened_parsed[0]) if opened_parsed else None
    opened_suffix = opened_parsed[1] if opened_parsed else 0

    today_suffixes = []
    for f in os.listdir(folder):
        if not (f.startswith(prefix) and f.lower().endswith(DST_EXT.lower())):
            continue
        ds = parse_date_suffix(f, DST_EXT)
        if ds and str(ds[0]) == today_yyyymmdd:
            today_suffixes.append(ds[1])

    max_today_suffix = max(today_suffixes) if today_suffixes else None

    if opened_date == today_yyyymmdd:
        next_suffix = opened_suffix + 1 if opened_suffix > 0 else 1
    else:
        next_suffix = 0 if max_today_suffix is None else max_today_suffix + 1

    if next_suffix == 0:
        new_name = f"{prefix}{today_yyyymmdd}{DST_EXT}"
    else:
        new_name = f"{prefix}{today_yyyymmdd}_{next_suffix:02d}{DST_EXT}"
    return os.path.join(folder, new_name)


def to_excel_date(v):
    if isinstance(v, datetime):
        v = v.date()
    if isinstance(v, date):
        return (v - date(1899, 12, 30)).days
    return v


def parse_target_month(s: str) -> date:
    m = re.search(r"(\d{4})\D(\d{1,2})\D(\d{1,2})", s)
    if m:
        return date(int(m.group(1)), int(m.group(2)), int(m.group(3)))
    raise ValueError(f"TARGET_MONTHを解析できません: {s}")


def find_column_by_yyyymm(ws, header_row: int, yyyymm: str) -> int:
    used = ws.UsedRange
    last_col = used.Column + used.Columns.Count - 1
    for c in range(1, last_col + 1):
        v = ws.Cells(header_row, c).Value
        if v is None:
            continue
        if isinstance(v, float) and v == int(v):
            cell_str = str(int(v))
        else:
            cell_str = re.sub(r"\s+", "", str(v))
        if cell_str == yyyymm:
            return c
    raise KeyError(f"ヘッダー行{header_row}に '{yyyymm}' が見つかりません")


def get_col_values(ws, row_start: int, row_end: int, col: int) -> list:
    return [ws.Cells(r, col).Value for r in range(row_start, row_end + 1)]


def fill_formulas_from_previous_row(ws, template_row, start_row, end_row, col_ranges):
    if template_row < 1 or start_row > end_row:
        return
    for c1, c2 in col_ranges:
        for c in range(c1, c2 + 1):
            try:
                tmpl = ws.Cells(template_row, c).FormulaR1C1
            except Exception:
                tmpl = None
            if not tmpl or str(tmpl).strip() == "":
                try:
                    tmpl = ws.Cells(template_row, c).Value
                except Exception:
                    tmpl = None
            if not tmpl or str(tmpl).strip() == "":
                continue
            try:
                ws.Range(ws.Cells(start_row, c), ws.Cells(end_row, c)).FormulaR1C1 = tmpl
            except Exception:
                try:
                    ws.Range(ws.Cells(start_row, c), ws.Cells(end_row, c)).Value = tmpl
                except Exception:
                    pass


def paste_to_dst(ws_dst, arr, label):
    last_row  = ws_dst.Cells(ws_dst.Rows.Count, 1).End(xlUp).Row
    start_row = last_row + 1
    end_row   = start_row + len(arr) - 1
    print(f"\n=== {label}: 貼付 {start_row}〜{end_row} 行 ===")
    ws_dst.Range(
        ws_dst.Cells(start_row, 1),
        ws_dst.Cells(end_row, WRITE_WIDTH)
    ).Value = arr
    fill_formulas_from_previous_row(ws_dst, last_row, start_row, end_row, FILL_FORMULA_COL_RANGES)


def main():
    today = datetime.now().strftime("%Y%m%d")
    target_date = parse_target_month(TARGET_MONTH)
    yyyymm = target_date.strftime("%Y%m")
    target_excel_date = to_excel_date(target_date)

    print("=== 最新ファイル選択 ===")
    dst_path  = pick_latest_file(DST_FOLDER,  DST_PREFIX,  DST_EXT)
    src1_path = pick_latest_file(SRC1_FOLDER, SRC1_PREFIX, SRC1_EXT)
    src2_path = pick_latest_file(SRC2_FOLDER, SRC2_PREFIX, SRC2_EXT)
    src3_path = pick_latest_file(SRC3_FOLDER, SRC3_PREFIX, SRC3_EXT)
    src4_path = pick_latest_file(SRC4_FOLDER, SRC4_PREFIX, SRC4_EXT)
    print(f"[DST]  {dst_path}")
    print(f"[SRC1] {src1_path}")
    print(f"[SRC2] {src2_path}")
    print(f"[SRC3] {src3_path}")
    print(f"[SRC4] {src4_path}")
    print(f"[更新月] {target_date}  yyyymm={yyyymm}")

    pythoncom.CoInitialize()
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.AskToUpdateLinks = False
    excel.ScreenUpdating = False
    excel.EnableEvents = False

    try:
        try:
            excel.Calculation = -4135  # xlCalculationManual
        except Exception:
            pass

        wb_dst  = excel.Workbooks.Open(dst_path,  UpdateLinks=0)
        wb_src1 = excel.Workbooks.Open(src1_path, UpdateLinks=0, ReadOnly=True)
        wb_src2 = excel.Workbooks.Open(src2_path, UpdateLinks=0, ReadOnly=True)
        wb_src3 = excel.Workbooks.Open(src3_path, UpdateLinks=0, ReadOnly=True)
        wb_src4 = excel.Workbooks.Open(src4_path, UpdateLinks=0, ReadOnly=True)

        ws_dst        = wb_dst.Worksheets(DST_SHEET)
        ws_src1       = wb_src1.Worksheets(SRC1_SHEET)
        ws_src2_main  = wb_src2.Worksheets(SRC2_SHEET_MAIN)
        ws_src2_param = wb_src2.Worksheets(SRC2_SHEET_PARAM)
        ws_src3_main  = wb_src3.Worksheets(SRC3_SHEET_MAIN)
        ws_src3_param = wb_src3.Worksheets(SRC3_SHEET_PARAM)

        try:
            ws_dst.Columns(COL_A).NumberFormat = "yyyy/mm/dd"
        except Exception:
            pass

        # ====== SRC1：自社コラボ保有計算 ======
        print(f"\n=== SRC1: ヘッダー行{SRC1_HEADER_ROW}で '{yyyymm}' を検索 ===")
        src1_col = find_column_by_yyyymm(ws_src1, SRC1_HEADER_ROW, yyyymm)
        print(f"対象列: {src1_col}")

        n1 = SRC1_DATA_ROWS[1] - SRC1_DATA_ROWS[0] + 1
        f1 = get_col_values(ws_src1, SRC1_DATA_ROWS[0],  SRC1_DATA_ROWS[1],  SRC1_LABEL_COL)
        h1 = get_col_values(ws_src1, SRC1_DATA_ROWS[0],  SRC1_DATA_ROWS[1],  src1_col)
        j1 = get_col_values(ws_src1, SRC1_PRICE_ROWS[0], SRC1_PRICE_ROWS[1], src1_col)

        arr1 = []
        for i in range(n1):
            row = [""] * WRITE_WIDTH
            row[COL_A - 1] = target_excel_date
            row[COL_B - 1] = "自社コラボ(法人)"
            row[COL_D - 1] = "自社コラボ(法人)"
            row[COL_E - 1] = "自社コラボ(法人)"
            row[COL_F - 1] = f1[i]
            row[COL_G - 1] = "法人向け回線"
            row[COL_H - 1] = h1[i]
            row[COL_I - 1] = 1.0
            row[COL_J - 1] = j1[i]
            arr1.append(row)

        paste_to_dst(ws_dst, arr1, "SRC1")

        # ====== SRC2：ビジネスWi-Fi保有計算 ======
        print(f"\n=== SRC2: ヘッダー行{SRC2_HEADER_ROW}で '{yyyymm}' を検索 ===")
        src2_col = find_column_by_yyyymm(ws_src2_main, SRC2_HEADER_ROW, yyyymm)
        print(f"対象列: {src2_col}")

        for group in SRC2_GROUPS:
            row_start, row_end = group["rows"]
            param_start, param_end = group["param_rows"]
            n = row_end - row_start + 1

            f2 = get_col_values(ws_src2_main,  row_start,   row_end,   SRC2_FIXED_COL)
            h2 = get_col_values(ws_src2_main,  row_start,   row_end,   src2_col)
            j2 = get_col_values(ws_src2_param, param_start, param_end, SRC2_PARAM_COL)

            arr2 = []
            for i in range(n):
                row = [""] * WRITE_WIDTH
                row[COL_A - 1] = target_excel_date
                row[COL_B - 1] = group["b_val"]
                row[COL_D - 1] = group["d_val"]
                row[COL_E - 1] = group["e_val"]
                row[COL_F - 1] = f2[i]
                row[COL_G - 1] = "法人向け回線"
                row[COL_H - 1] = h2[i]
                row[COL_I - 1] = 1.0
                row[COL_J - 1] = j2[i]
                arr2.append(row)

            paste_to_dst(ws_dst, arr2, f"SRC2 [{group['b_val']} 行{row_start}〜{row_end}]")

        # ====== SRC3：レ点保有計算 ======
        print(f"\n=== SRC3: ヘッダー行{SRC3_HEADER_ROW}で '{yyyymm}' を検索 ===")
        src3_col = find_column_by_yyyymm(ws_src3_main, SRC3_HEADER_ROW, yyyymm)
        print(f"対象列: {src3_col}")

        h3 = [ws_src3_main.Cells(r, src3_col).Value for r in SRC3_DATA_ROWS]
        f3 = get_col_values(ws_src3_param, SRC3_PARAM_ROWS[0], SRC3_PARAM_ROWS[1], SRC3_LABEL_COL)
        j3 = get_col_values(ws_src3_param, SRC3_PARAM_ROWS[0], SRC3_PARAM_ROWS[1], SRC3_PARAM_COL)

        arr3 = []
        for i in range(len(SRC3_DATA_ROWS)):
            row = [""] * WRITE_WIDTH
            row[COL_A - 1] = target_excel_date
            row[COL_B - 1] = "自社レ点"
            row[COL_D - 1] = "自社レ点"
            row[COL_E - 1] = "自社コラボレ点"
            row[COL_F - 1] = f3[i]
            row[COL_G - 1] = "法人向け回線"
            row[COL_H - 1] = h3[i]
            row[COL_I - 1] = 1.0
            row[COL_J - 1] = j3[i]
            arr3.append(row)

        paste_to_dst(ws_dst, arr3, "SRC3")

        # ====== SRC4：iPad電気保有計算 ======
        for sheet_cfg in SRC4_SHEETS:
            sheet_name = sheet_cfg["name"]
            header_row = sheet_cfg["header_row"]
            print(f"\n=== SRC4 [{sheet_name}]: ヘッダー行{header_row}で '{yyyymm}' を検索 ===")
            ws = wb_src4.Worksheets(sheet_name)
            src4_col = find_column_by_yyyymm(ws, header_row, yyyymm)
            print(f"対象列: {src4_col}")

            h_rows = sheet_cfg["h_rows"]
            j_rows = sheet_cfg["j_rows"]
            n = len(h_rows)

            h_vals = [ws.Cells(r, src4_col).Value for r in h_rows]
            j_vals = [ws.Cells(r, src4_col).Value for r in j_rows]

            if sheet_cfg["f_fixed"] is not None:
                f_vals = sheet_cfg["f_fixed"]
            else:
                f_vals = [ws.Cells(r, sheet_cfg["f_col"]).Value for r in sheet_cfg["f_rows"]]

            arr4 = []
            for i in range(n):
                row = [""] * WRITE_WIDTH
                row[COL_A - 1] = target_excel_date
                row[COL_B - 1] = sheet_cfg["b_val"]
                row[COL_D - 1] = sheet_cfg["d_val"]
                row[COL_E - 1] = sheet_cfg["e_val"]
                row[COL_F - 1] = f_vals[i]
                row[COL_G - 1] = "法人向け回線"
                row[COL_H - 1] = h_vals[i]
                row[COL_I - 1] = 1.0
                row[COL_J - 1] = j_vals[i]
                arr4.append(row)

            paste_to_dst(ws_dst, arr4, f"SRC4 [{sheet_name}]")

        # ====== 保存 ======
        print("\n=== 別名保存 ===")
        save_path = decide_save_name(DST_FOLDER, DST_PREFIX, dst_path, today)
        wb_dst.SaveAs(save_path)
        print(f"保存完了: {save_path}")

        wb_src1.Close(SaveChanges=False)
        wb_src2.Close(SaveChanges=False)
        wb_src3.Close(SaveChanges=False)
        wb_src4.Close(SaveChanges=False)
        wb_dst.Close(SaveChanges=False)

    finally:
        try:
            excel.Calculation = -4105  # xlCalculationAutomatic
        except Exception:
            pass
        excel.ScreenUpdating = True
        excel.EnableEvents = True
        excel.DisplayAlerts = True
        excel.Quit()
        pythoncom.CoUninitialize()

    print("✅ 完了しました")


if __name__ == "__main__":
    main()

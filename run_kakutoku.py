import os
import re
from datetime import datetime, date
import pythoncom
import win32com.client as win32

# ====== 設定（必要ならここだけ変更） ======
DB_FOLDER = r"\\f-hikari02\管理本部\予算管理部\39期\ネットワーク\03.固定回線事業\02.指標管理\DB登録"
DB_PREFIX = "39期獲得指標_ネットワーク_"

SRC_FOLDER = r"\\f-hikari02\管理本部\予算管理部\39期\ネットワーク\03.固定回線事業\02.指標管理"
SRC_PREFIX = "実績集計"

DST_SHEET_NAME = "獲得指標"

# 共通フィルタ（使うジョブのみ適用）
EXCLUDE_FIELD = "除外FLG"
EXCLUDE_VALUE = "対象"

# ★対象月フィルタ（A列に入る対象月）：
TARGET_MONTHS = ["2026/3/1"]  # 複数OK / 全件なら []
MONTH_KEY = "月_共通"

# ★前回更新データ（直前行）から数式を埋める列範囲
# C=3, I=9 / N=14 / Q=17, V=22
FILL_FORMULA_COL_RANGES = [(3, 9), (14, 14), (17, 22)]

# 貼付先：共通キー → Excel列番号（A=1, B=2, ...）
DEST_COL_MAP_COMMON = {
    "月_共通": 1,        # A
    "プラン_共通": 2,    # B
    "法人番号": 10,      # J
    "代理店_共通": 11,   # K
    "区分_共通": 12,     # L
    "合計_件数": 15,     # O
    "完了率": 16,        # P
}

# 書き込み幅：Q〜Vまで扱うので A〜V（22列）
WRITE_WIDTH = 22

# Excel 定数（必要最低限）
xlUp = -4162
xlTabularRow = 1
xlRowField = 1
# ==========================================


# ====== ジョブ定義 ======
JOBS = [
    {
        "sheet_name": "コラボ獲得㎴",
        "filters": [
            {"field": EXCLUDE_FIELD, "mode": "include", "value": EXCLUDE_VALUE},
            {"field": "区分", "mode": "include_each", "values": ["自社コラボ", "自社ISP"]},
        ],
        "row_fields": [
            "対象月(yyyy/mm/dd)", "指標DBプランコード", "法人番号", "代理店名寄せ", "区分", "完了率"
        ],
        "value_field_candidates": ["合計/件数", "合計 / 件数", "件数"],
        "normalize_keys": {
            "対象月(yyyy/mm/dd)": "月_共通",
            "指標DBプランコード": "プラン_共通",
            "代理店名寄せ": "代理店_共通",
            "区分": "区分_共通",
        },
        "value_key_name": "合計_件数",
    },
    {
        "sheet_name": "レ点獲得㎴",
        "filters": [
            {"field": EXCLUDE_FIELD, "mode": "include", "value": EXCLUDE_VALUE},
            {"field": "商品区分", "mode": "include_each",
             "values": ["自社コラボ", "自社コラボ電話", "自社コラボレ点"]},
        ],
        "row_fields": [
            "対象月(yyyy/mm/dd)", "指標DBプランコード", "法人番号", "代理店名寄せ", "商品区分", "完了率"
        ],
        "value_field_candidates": ["合計 / sum(件数)", "合計/sum(件数)", "sum(件数)", "件数"],
        "normalize_keys": {
            "対象月(yyyy/mm/dd)": "月_共通",
            "指標DBプランコード": "プラン_共通",
            "代理店名寄せ": "代理店_共通",
            "商品区分": "区分_共通",
        },
        "value_key_name": "合計_件数",
    },
    {
        "sheet_name": "サポパ獲得㎴",
        "filters": [],
        "row_fields": [
            "対象月(yyyy/mm/dd)", "指標DBプランコード", "法人番号", "代理店名寄せ", "完了率"
        ],
        "value_field_candidates": ["合計 / sum(件数)", "合計/sum(件数)", "sum(件数)", "件数"],
        "normalize_keys": {
            "対象月(yyyy/mm/dd)": "月_共通",
            "指標DBプランコード": "プラン_共通",
            "代理店名寄せ": "代理店_共通",
        },
        "constant_fields": {"区分_共通": "サポートパック"},
        "value_key_name": "合計_件数",
    },
    {
        "sheet_name": "Wi-Fi獲得㎴",
        "filters": [{"field": EXCLUDE_FIELD, "mode": "include", "value": EXCLUDE_VALUE}],
        "row_fields": [
            "対象月(yyyy/mm/dd)", "指標DBプランコード", "法人番号", "代理店名寄せ", "完了率"
        ],
        "value_field_candidates": ["合計 / sum(件数)", "合計/sum(件数)", "sum(件数)", "件数"],
        "normalize_keys": {
            "対象月(yyyy/mm/dd)": "月_共通",
            "指標DBプランコード": "プラン_共通",
            "代理店名寄せ": "代理店_共通",
        },
        "constant_fields": {"区分_共通": "ビジネスWi-Fi"},
        "value_key_name": "合計_件数",
    },
    {
        "sheet_name": "iPadpv",
        "filters": [{"field": "指標DBプランコード", "mode": "exclude", "value": "除外"}],
        "row_fields": [
            "獲得月（着荷）", "指標DBプランコード", "法人番号", "代理店名", "商材区分", "完了率"
        ],
        "value_field_candidates": ["合計 / 件数", "合計/件数", "件数"],
        "normalize_keys": {
            "獲得月（着荷）": "月_共通",
            "指標DBプランコード": "プラン_共通",
            "代理店名": "代理店_共通",
            "商材区分": "区分_共通",
        },
        "value_key_name": "合計_件数",
    },
    {
        "sheet_name": "iPadレ点pv",
        "filters": [],
        "row_fields": [
            "対象月(yyyy/mm/dd)", "指標DBプランコード", "法人番号", "代理店名寄せ", "商材区分", "予定完了率"
        ],
        "value_field_candidates": [
            "合計 / 【BizHoﾌﾟﾚﾐｱﾑ】お申込数",
            "合計/【BizHoﾌﾟﾚﾐｱﾑ】お申込数",
            "【BizHoﾌﾟﾚﾐｱﾑ】お申込数",
        ],
        "normalize_keys": {
            "対象月(yyyy/mm/dd)": "月_共通",
            "指標DBプランコード": "プラン_共通",
            "代理店名寄せ": "代理店_共通",
            "商材区分": "区分_共通",
            "予定完了率": "完了率",
        },
        "value_key_name": "合計_件数",
    },
    {
        "sheet_name": "BiZiMo電気㎴",
        "filters": [],
        "row_fields": [
            "対象月(yyyy/mm/dd)", "指標DBプランコード", "法人番号", "代理店名寄せ", "商材区分", "完了率"
        ],
        "value_field_candidates": ["合計 / 獲得数", "合計/獲得数", "獲得数"],
        "normalize_keys": {
            "対象月(yyyy/mm/dd)": "月_共通",
            "指標DBプランコード": "プラン_共通",
            "代理店名寄せ": "代理店_共通",
            "商材区分": "区分_共通",
        },
        "value_key_name": "合計_件数",
    },
]
# ==========================================


def is_blank(v):
    return v is None or str(v).strip() == ""


def norm(s):
    return re.sub(r"\s+", "", str(s or "")).strip()


def parse_date_suffix(filename: str):
    m = re.search(r"(\d{8})(?:_(\d{2}))?\.xlsx$", filename)
    if not m:
        return None
    yyyymmdd = int(m.group(1))
    suffix = int(m.group(2)) if m.group(2) else 0
    return yyyymmdd, suffix


def pick_latest_file(folder: str, prefix: str):
    files = [f for f in os.listdir(folder) if f.startswith(prefix) and f.lower().endswith(".xlsx")]
    candidates = []
    for f in files:
        ds = parse_date_suffix(f)
        if ds:
            candidates.append((ds[0], ds[1], f))
    if not candidates:
        raise FileNotFoundError(f"該当ファイルが見つかりません: {folder}\\{prefix}*.xlsx")
    candidates.sort()
    return os.path.join(folder, candidates[-1][2])


def decide_save_name(folder: str, prefix: str, opened_filename: str, today_yyyymmdd: str):
    opened_base = os.path.basename(opened_filename)
    opened_parsed = parse_date_suffix(opened_base)
    opened_date = str(opened_parsed[0]) if opened_parsed else None
    opened_suffix = opened_parsed[1] if opened_parsed else 0

    today_suffixes = []
    for f in os.listdir(folder):
        if not (f.startswith(prefix) and f.lower().endswith(".xlsx")):
            continue
        ds = parse_date_suffix(f)
        if ds and str(ds[0]) == today_yyyymmdd:
            today_suffixes.append(ds[1])

    max_today_suffix = max(today_suffixes) if today_suffixes else None

    if opened_date == today_yyyymmdd:
        next_suffix = opened_suffix + 1 if opened_suffix > 0 else 1
    else:
        next_suffix = 0 if max_today_suffix is None else max_today_suffix + 1

    if next_suffix == 0:
        new_name = f"{prefix}{today_yyyymmdd}.xlsx"
    else:
        new_name = f"{prefix}{today_yyyymmdd}_{next_suffix:02d}.xlsx"
    return os.path.join(folder, new_name)


def safe_get_sheet(wb, name_exact: str, name_startswith: str = None):
    for ws in wb.Worksheets:
        if ws.Name == name_exact:
            return ws
    if name_startswith:
        for ws in wb.Worksheets:
            if ws.Name.startswith(name_startswith):
                return ws
    raise KeyError(f"シートが見つかりません: {name_exact}")


# ---- 対象月フィルタ用：日付正規化（date型） ----
def normalize_to_date(v):
    """
    Excel/COMが返す日付値（datetime/date/文字列）を date(YYYY,MM,DD) に正規化する
    """
    if v is None:
        return None

    # datetime/date
    try:
        if hasattr(v, "year") and hasattr(v, "month") and hasattr(v, "day"):
            return date(int(v.year), int(v.month), int(v.day))
    except Exception:
        pass

    s = str(v).strip()

    # 例: 2026-03-01 00:00:00+00:00 / 2026/3/1 / 2026.03.01
    m = re.search(r"(\d{4})\D(\d{1,2})\D(\d{1,2})", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return date(y, mo, d)

    # 例: 20260301
    m = re.search(r"(\d{4})(\d{2})(\d{2})", s)
    if m:
        y, mo, d = int(m.group(1)), int(m.group(2)), int(m.group(3))
        return date(y, mo, d)

    return None


def build_target_month_set(target_months):
    out = set()
    for x in target_months or []:
        d = normalize_to_date(x)
        if d:
            out.add(d)
    return out


TARGET_MONTH_SET = build_target_month_set(TARGET_MONTHS)


# ---- Excel書込用：date -> datetime 変換（COMが受け取れる型） ----
def to_excel_datetime(v):
    """
    win32comでRange.Valueへ渡すための型変換：
    - naive datetimeはUTC+9環境で9時間ズレるため、Excelシリアル値（整数）で渡す
    """
    if isinstance(v, datetime):
        v = v.date()
    if isinstance(v, date):
        return (v - date(1899, 12, 30)).days
    return v


def refresh_and_filter_pivot(ws, filters):
    """
    ピボット更新 → filtersを適用（PageField/RowField両対応）
    filters:
      - {"field": name, "mode": "include", "value": v}
      - {"field": name, "mode": "exclude", "value": v}
    """
    if ws.PivotTables().Count == 0:
        raise RuntimeError(f"ピボットテーブルが見つかりません: {ws.Name}")

    pt = ws.PivotTables(1)

    try:
        pt.ManualUpdate = True
    except Exception:
        pass

    pt.PivotCache().Refresh()
    try:
        pt.RefreshTable()
    except Exception:
        pass

    def apply_filter_rule(field_name, mode, value):
        pf = pt.PivotFields(field_name)

        try:
            pf.ClearAllFilters()
        except Exception:
            pass

        # PageFieldならCurrentPageで対応できる場合がある
        try:
            if int(pf.Orientation) == 3:  # xlPageField
                if mode == "include":
                    pf.CurrentPage = value
                    return
        except Exception:
            pass

        # Row/Columnは Visible をいじる
        for it in pf.PivotItems():
            try:
                it.Visible = True
            except Exception:
                pass

        if mode == "include":
            try:
                pf.PivotItems(value)
            except Exception:
                raise KeyError(f"ピボットの '{field_name}' に値 '{value}' が見つかりません（表記ゆれの可能性）")

            for it in pf.PivotItems():
                try:
                    if str(it.Name) != str(value):
                        it.Visible = False
                except Exception:
                    pass

        elif mode == "exclude":
            try:
                ex_it = pf.PivotItems(value)
                try:
                    ex_it.Visible = False
                except Exception:
                    pass
            except Exception:
                pass
        else:
            raise ValueError(f"Unknown filter mode: {mode}")

    for rule in filters or []:
        apply_filter_rule(rule["field"], rule["mode"], rule["value"])

    # 表形式 + ラベル繰り返し
    try:
        pt.RowAxisLayout(xlTabularRow)
    except Exception:
        pass
    try:
        pt.RepeatAllLabels(True)
    except Exception:
        pass

    try:
        for i in range(1, pt.PivotFields().Count + 1):
            pfi = pt.PivotFields(i)
            try:
                if int(pfi.Orientation) == xlRowField:
                    pfi.RepeatLabels = True
            except Exception:
                pass
    except Exception:
        pass

    try:
        pt.ManualUpdate = False
    except Exception:
        pass

    ws.Application.Calculate()


def find_header_and_columns(table_values, need_headers_norm):
    max_scan_rows = min(15, len(table_values))
    for r in range(max_scan_rows):
        row = table_values[r]
        seen = {}
        for c, v in enumerate(row):
            nv = norm(v)
            if nv:
                seen[nv] = c
        if need_headers_norm.issubset(set(seen.keys())):
            return r, seen

    preview = []
    for r in range(min(5, len(table_values))):
        preview.append([str(x) for x in table_values[r]])
    raise KeyError(
        "ピボットのヘッダー行を特定できませんでした。\n"
        f"先頭5行プレビュー: {preview}"
    )


def extract_rows_from_pivot_table(ws, row_fields, value_field_candidates, normalize_keys=None,
                                 constant_fields=None, value_key_name="合計_件数"):
    """
    TableRange2 から row_fields + 値フィールドを抜く（forward fillあり）
    """
    pt = ws.PivotTables(1)
    rng = pt.TableRange2
    values = rng.Value
    if values is None:
        raise RuntimeError("ピボット範囲の値が取得できません（空の可能性）")

    if not isinstance(values, (list, tuple)):
        values = [[values]]
    else:
        values = [list(row) if isinstance(row, (list, tuple)) else [row] for row in values]

    need = set(norm(h) for h in row_fields)
    header_r, seen = find_header_and_columns(values, need)

    value_col = None
    for cand in [norm(x) for x in value_field_candidates]:
        if cand in seen:
            value_col = seen[cand]
            break
    if value_col is None:
        raise KeyError(f"値フィールドが見つかりません。候補={value_field_candidates}, seen={list(seen.keys())}")

    col_pos = {h: seen[norm(h)] for h in row_fields}
    last_seen = {h: None for h in row_fields}

    out = []
    for r in range(header_r + 1, len(values)):
        row = values[r]
        first_label = row[col_pos[row_fields[0]]] if row_fields else None
        vcount = row[value_col] if value_col < len(row) else None

        if is_blank(first_label) and is_blank(vcount):
            break

        if str(first_label).strip() in ("総計", "Grand Total"):
            continue

        record = {}
        for h in row_fields:
            v = row[col_pos[h]] if col_pos[h] < len(row) else None
            if is_blank(v) and last_seen[h] is not None:
                v = last_seen[h]
            else:
                if not is_blank(v):
                    last_seen[h] = v
            record[h] = v

        record[value_key_name] = vcount
        if is_blank(record[value_key_name]):
            continue

        if normalize_keys:
            for src_key, dst_key in normalize_keys.items():
                if src_key in record:
                    record[dst_key] = record[src_key]

        if constant_fields:
            for k, v in constant_fields.items():
                record[k] = v

        out.append(record)

    return out


def filter_records_by_target_month(records, month_key, target_month_set):
    """
    month_key を date に正規化してフィルタ。
    Excel書込は append側で datetime に変換する。
    """
    if not target_month_set:
        return records

    kept = []
    for rec in records:
        d = normalize_to_date(rec.get(month_key))
        if d in target_month_set:
            rec[month_key] = d  # dateで保持（比較に強い）
            kept.append(rec)
    return kept


def fill_formulas_from_previous_row(ws, template_row, start_row, end_row, col_ranges):
    if template_row < 1 or start_row > end_row:
        return

    for c1, c2 in col_ranges:
        for c in range(c1, c2 + 1):
            try:
                tmpl = ws.Cells(template_row, c).FormulaR1C1
            except Exception:
                tmpl = None

            if tmpl is None or str(tmpl).strip() == "":
                try:
                    tmpl = ws.Cells(template_row, c).Value
                except Exception:
                    tmpl = None

            if tmpl is None or str(tmpl).strip() == "":
                continue

            try:
                ws.Range(ws.Cells(start_row, c), ws.Cells(end_row, c)).FormulaR1C1 = tmpl
            except Exception:
                try:
                    ws.Range(ws.Cells(start_row, c), ws.Cells(end_row, c)).Value = tmpl
                except Exception:
                    pass


def append_records_to_dst(ws, records, dest_col_map):
    """
    A列最下行+1から、A〜V(WRITE_WIDTH)に書込 → 計算式埋め
    ★ここで date を datetime に変換してCOMエラーを防ぐ
    """
    if not records:
        return None, None

    last = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    start_row = last + 1
    end_row = start_row + len(records) - 1

    arr = []
    for rec in records:
        row = [""] * WRITE_WIDTH
        for key, dest_col in dest_col_map.items():
            if 1 <= dest_col <= WRITE_WIDTH:
                val = rec.get(key, "")
                # ★A列（月）だけは COM が受け取れる datetime に変換（dateは不可）
                if key == MONTH_KEY:
                    val = to_excel_datetime(val)
                row[dest_col - 1] = val
        arr.append(row)

    ws.Range(ws.Cells(start_row, 1), ws.Cells(end_row, WRITE_WIDTH)).Value = arr

    # 計算式埋め：直前行から
    template_row = start_row - 1
    fill_formulas_from_previous_row(ws, template_row, start_row, end_row, FILL_FORMULA_COL_RANGES)

    return start_row, end_row


def main():
    today = datetime.now().strftime("%Y%m%d")

    print("=== 最新ファイル選択 ===")
    db_path = pick_latest_file(DB_FOLDER, DB_PREFIX)
    src_path = pick_latest_file(SRC_FOLDER, SRC_PREFIX)

    print(f"[DB]  選択: {db_path}")
    print(f"[SRC] 選択: {src_path}")
    print(f"[TODAY] {today}")
    print(f"[TARGET_MONTHS] {TARGET_MONTHS}")

    pythoncom.CoInitialize()
    excel = win32.DispatchEx("Excel.Application")
    excel.Visible = False
    excel.DisplayAlerts = False
    excel.ScreenUpdating = False
    excel.EnableEvents = False

    try:
        try:
            excel.Calculation = -4135  # xlCalculationManual
        except Exception:
            pass

        print("=== ファイルを開く ===")
        wb_src = excel.Workbooks.Open(src_path, UpdateLinks=0, ReadOnly=True)
        wb_db = excel.Workbooks.Open(db_path, UpdateLinks=0)

        ws_db = safe_get_sheet(wb_db, DST_SHEET_NAME, name_startswith="獲得指標")

        # A列の表示は統一（値はdatetimeで入るので書式依存なし）
        try:
            ws_db.Columns(1).NumberFormat = "yyyy/mm/dd"
        except Exception:
            pass

        # 法人番号は文字列推奨
        try:
            ws_db.Columns(10).NumberFormat = "@"
        except Exception:
            pass

        # ====== 本体：JOBSを順番に処理 ======
        for job in JOBS:
            ws_src = safe_get_sheet(wb_src, job["sheet_name"], name_startswith=job["sheet_name"][:3])

            each_rules = [r for r in (job.get("filters") or []) if r.get("mode") == "include_each"]
            base_rules = [r for r in (job.get("filters") or []) if r.get("mode") != "include_each"]

            def run_once(rules, label=""):
                if label:
                    print(f"\n=== [{job['sheet_name']}] 更新＆絞込 {label} ===")
                else:
                    print(f"\n=== [{job['sheet_name']}] 更新＆絞込 ===")

                refresh_and_filter_pivot(ws_src, rules)

                records = extract_rows_from_pivot_table(
                    ws_src,
                    row_fields=job["row_fields"],
                    value_field_candidates=job["value_field_candidates"],
                    normalize_keys=job.get("normalize_keys"),
                    constant_fields=job.get("constant_fields"),
                    value_key_name=job.get("value_key_name", "合計_件数"),
                )

                records = filter_records_by_target_month(records, MONTH_KEY, TARGET_MONTH_SET)

                print(f"抽出件数（対象月フィルタ後）: {len(records)}")
                if records:
                    start_row, end_row = append_records_to_dst(ws_db, records, DEST_COL_MAP_COMMON)
                    print(f"貼付: {start_row}〜{end_row} 行")
                else:
                    print("貼付: 0件（対象月に一致なし）")

            if not each_rules:
                run_once(base_rules)
            else:
                rule = each_rules[0]
                field = rule["field"]
                for val in rule["values"]:
                    rules = base_rules + [{"field": field, "mode": "include", "value": val}]
                    run_once(rules, label=f": {field}={val}")

        print("\n=== 今日の日付で別名保存（採番含む） ===")
        save_path = decide_save_name(DB_FOLDER, DB_PREFIX, db_path, today)
        wb_db.SaveAs(save_path)
        print(f"保存完了: {save_path}")

        wb_src.Close(SaveChanges=False)
        wb_db.Close(SaveChanges=False)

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

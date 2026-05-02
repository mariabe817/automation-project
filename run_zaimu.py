#!/usr/bin/env python3
# coding: utf-8
"""
run_zaimu.py ── 仕訳CSV → 財務三表（損益計算書・貸借対照表・CF計算書）自動生成
"""

import csv
import os
from collections import defaultdict

import tkinter as tk
from tkinter import filedialog, messagebox

import openpyxl
from openpyxl.styles import Font, Alignment, PatternFill
from openpyxl.utils import get_column_letter

BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SETTING_FILE = os.path.join(BASE_DIR, "財務諸表設定.xlsx")

FISCAL_MONTH_END = 3  # 決算月（3=3月末決算、12=12月末決算）

# ── デフォルト設定 ─────────────────────────────────────────────────────────
PL_DEFAULTS = [
    ["01売上",   "売上高",               10, True],
    ["02原価",   "売上原価",             20, False],
    ["03販管費", "販売費及び一般管理費", 30, False],
    ["04手数料", "営業外",               40, False],
    ["04営業外", "営業外",               45, False],
]

BS_DEFAULTS = [
    [1000, 1499, "資産",   "流動資産", 10, True],
    [1500, 1999, "資産",   "固定資産", 20, True],
    [2000, 2499, "負債",   "流動負債", 30, False],
    [2500, 2999, "負債",   "固定負債", 40, False],
    [3000, 3999, "純資産", "純資産",   50, False],
]

CF_DEFAULTS = [
    [1005, 1059, "SKIP",   "現金及び預金",                0],
    [1060, 1299, "営業CF", "売上債権等の増減額",           5],
    [1300, 1499, "営業CF", "その他流動資産の増減額",       6],
    [1500, 1999, "投資CF", "固定資産の取得・処分",        10],
    [2000, 2299, "営業CF", "仕入債務等の増減額",           7],
    [2300, 2499, "営業CF", "その他流動負債の増減額",       8],
    [2500, 2999, "財務CF", "長期借入金の増減額",          15],
    [3000, 3999, "財務CF", "資本等の増減額",              20],
]

# 小計定義: (名称, [含む大分類], トリガー大分類)
PL_SUBTOTALS = [
    ("売上総利益",         ["売上高", "売上原価"],                                        "売上原価"),
    ("営業利益",           ["売上高", "売上原価", "販売費及び一般管理費"],                 "販売費及び一般管理費"),
    ("経常利益",           ["売上高", "売上原価", "販売費及び一般管理費", "営業外"],       "営業外"),
    ("当期純利益（損失）", ["売上高", "売上原価", "販売費及び一般管理費", "営業外"],       "__END__"),
]

# ── スタイル ──────────────────────────────────────────────────────────────
FONT_TITLE    = Font(bold=True, size=13)
FONT_HEADER   = Font(bold=True, color="FFFFFF", size=10)
FONT_MAJOR    = Font(bold=True, size=10)
FONT_NORMAL   = Font(size=10)
FONT_SUBTOTAL = Font(bold=True, size=10)

FILL_HEADER   = PatternFill(fill_type="solid", fgColor="17375E")
FILL_MAJOR    = PatternFill(fill_type="solid", fgColor="D6E4F0")
FILL_SUBTOTAL = PatternFill(fill_type="solid", fgColor="FFF2CC")
FILL_PROFIT   = PatternFill(fill_type="solid", fgColor="E2EFDA")
FILL_TOTAL    = PatternFill(fill_type="solid", fgColor="F2F2F2")
FILL_CF_CAT   = PatternFill(fill_type="solid", fgColor="DAE8FC")

ALIGN_C = Alignment(horizontal='center', vertical='center')
ALIGN_R = Alignment(horizontal='right',  vertical='center')
ALIGN_L = Alignment(horizontal='left',   vertical='center')
NUM_FMT = '#,##0;[Red]-#,##0'


# ── 年度ヘルパー ──────────────────────────────────────────────────────────
def get_fiscal_year(month_str, fiscal_month_end=FISCAL_MONTH_END):
    """
    月文字列（例: '202304'）から年度を返す
    3月末決算なら4月始まり → 202304〜202403 が同一年度
    """
    y = int(month_str[:4])
    m = int(month_str[4:])
    if fiscal_month_end < 12:
        if m <= fiscal_month_end:
            return y - 1
        else:
            return y
    else:
        return y


def get_fiscal_years_sorted(months, fiscal_month_end=FISCAL_MONTH_END):
    """月リストから年度リストを昇順で返す"""
    return sorted(set(get_fiscal_year(m, fiscal_month_end) for m in months))


def get_months_in_year(months, year, fiscal_month_end=FISCAL_MONTH_END):
    """指定年度に属する月リストを返す"""
    return [m for m in months if get_fiscal_year(m, fiscal_month_end) == year]


def get_period_end_month(months, year, fiscal_month_end=FISCAL_MONTH_END):
    """指定年度の決算月（期末月）を返す。なければ最終月"""
    end_year = year + 1 if fiscal_month_end < 12 else year
    target = f"{end_year}{fiscal_month_end:02d}"
    if target in months:
        return target
    ym = get_months_in_year(months, year, fiscal_month_end)
    return ym[-1] if ym else None


# ── 設定ファイル ──────────────────────────────────────────────────────────
def create_setting_template():
    if os.path.exists(SETTING_FILE):
        return
    wb = openpyxl.Workbook()

    ws = wb.active
    ws.title = "PL設定"
    ws.append(["損益区分", "大分類", "表示順", "貸方プラス(TRUE=収益/FALSE=費用)"])
    ws.append(["※CSVの損益区分の値と財務諸表の大分類を対応させます"])
    for row in PL_DEFAULTS:
        ws.append(row)

    ws = wb.create_sheet("BS設定")
    ws.append(["科目コード下限", "科目コード上限", "大分類", "中分類", "表示順", "借方プラス(TRUE=資産/FALSE=負債・純資産)"])
    ws.append(["※勘定科目コードの範囲でBS分類を決定します"])
    for row in BS_DEFAULTS:
        ws.append(row)

    ws = wb.create_sheet("CF設定")
    ws.append(["科目コード下限", "科目コード上限", "CF区分(SKIP/営業CF/投資CF/財務CF)", "表示名", "表示順"])
    ws.append(["※BSの勘定科目コードをCF区分に対応させます。現金科目はSKIPにしてください"])
    for row in CF_DEFAULTS:
        ws.append(row)

    wb.save(SETTING_FILE)


def load_settings():
    wb = openpyxl.load_workbook(SETTING_FILE)

    pl_config = {}
    for row in wb["PL設定"].iter_rows(min_row=3, values_only=True):
        if not row[0] or str(row[0]).startswith("※"):
            continue
        try:
            pl_config[str(row[0])] = {
                'major': str(row[1]),
                'order': int(row[2]) if row[2] else 99,
                'credit_positive': bool(row[3]),
            }
        except Exception:
            pass

    bs_ranges = []
    for row in wb["BS設定"].iter_rows(min_row=3, values_only=True):
        if row[0] is None or str(row[0]).startswith("※"):
            continue
        try:
            bs_ranges.append({
                'from': int(row[0]), 'to': int(row[1]),
                'major': str(row[2]), 'minor': str(row[3]),
                'order': int(row[4]) if row[4] else 99,
                'debit_positive': bool(row[5]),
            })
        except Exception:
            pass

    cf_ranges = []
    for row in wb["CF設定"].iter_rows(min_row=3, values_only=True):
        if row[0] is None or str(row[0]).startswith("※"):
            continue
        try:
            cf_ranges.append({
                'from': int(row[0]), 'to': int(row[1]),
                'cf_cat': str(row[2]),
                'label': str(row[3]),
                'order': int(row[4]) if row[4] else 99,
            })
        except Exception:
            pass

    return pl_config, bs_ranges, cf_ranges


# ── データ読み込み・集計 ──────────────────────────────────────────────────
def load_csv(path):
    for enc in ('utf-8-sig', 'cp932', 'utf-8'):
        try:
            with open(path, encoding=enc, newline='') as f:
                rows = list(csv.DictReader(f))
            return [{k.lstrip('\ufeff'): v for k, v in r.items()} for r in rows]
        except UnicodeDecodeError:
            continue
    raise ValueError("CSVを読み込めませんでした")


def get_num(val):
    try:
        return float(str(val).replace(',', '').strip() or 0)
    except Exception:
        return 0.0


def classify_range(code, ranges):
    for r in ranges:
        if r['from'] <= code <= r['to']:
            return r
    return None


def aggregate(rows, pl_config, bs_ranges, cf_ranges):
    months_set = set()
    pl = defaultdict(lambda: defaultdict(lambda: defaultdict(lambda: {'display': 0.0, 'profit': 0.0})))
    bs_monthly = defaultdict(lambda: defaultdict(lambda: defaultdict(float)))
    cf_raw = defaultdict(lambda: defaultdict(float))
    unmapped = {}

    for row in rows:
        month = str(row.get('伝票月', '')).strip()
        if not month or not month.isdigit():
            continue
        months_set.add(month)

        code_str = str(row.get('勘定科目コード', '')).strip()
        if not code_str.isdigit():
            continue
        code = int(code_str)
        name = str(row.get('勘定科目略称', '')).strip()
        kubun = str(row.get('損益区分', '')).strip()
        debit  = get_num(row.get('借方金額', 0))
        credit = get_num(row.get('貸方金額', 0))
        acct_key = f"{code:05d}_{name}"

        if kubun == 'BS':
            bs_cfg = classify_range(code, bs_ranges)
            if bs_cfg:
                cat_key = f"{bs_cfg['order']:03d}_{bs_cfg['major']}_{bs_cfg['minor']}"
                net = (debit - credit) if bs_cfg['debit_positive'] else (credit - debit)
                bs_monthly[month][cat_key][acct_key] += net

                cf_cfg = classify_range(code, cf_ranges)
                if cf_cfg and cf_cfg['cf_cat'] != 'SKIP':
                    key = (cf_cfg['order'], cf_cfg['cf_cat'], cf_cfg['label'])
                    cf_raw[month][key] += (credit - debit)
            else:
                unmapped[code] = f"[BS] {name}"
        else:
            pl_cfg = pl_config.get(kubun)
            if pl_cfg:
                display = (credit - debit) if pl_cfg['credit_positive'] else (debit - credit)
                pl[month][pl_cfg['major']][acct_key]['display'] += display
                pl[month][pl_cfg['major']][acct_key]['profit']  += (credit - debit)
            else:
                unmapped[code] = f"[{kubun}] {name}"

    months = sorted(months_set)

    bs = defaultdict(lambda: defaultdict(lambda: defaultdict(float)))
    cumul_bs = defaultdict(lambda: defaultdict(float))
    for m in months:
        for cat, accounts in bs_monthly[m].items():
            for acct, amt in accounts.items():
                cumul_bs[cat][acct] += amt
        for cat, accounts in cumul_bs.items():
            for acct, bal in accounts.items():
                bs[m][cat][acct] = bal

    cf_monthly = cf_raw
    cf_cumul = defaultdict(lambda: defaultdict(float))
    cumul_cf = defaultdict(float)
    for m in months:
        for key, amt in cf_monthly[m].items():
            cumul_cf[key] += amt
        for key, amt in cumul_cf.items():
            cf_cumul[m][key] = amt

    return months, pl, bs, cf_monthly, cf_cumul, unmapped


# ── Excelシート書き込み ───────────────────────────────────────────────────
def set_header_row(ws, row_num, labels, fills=None):
    for c, label in enumerate(labels, 1):
        cell = ws.cell(row_num, c)
        cell.value = label
        cell.font = FONT_HEADER
        cell.fill = fills[c-1] if fills else FILL_HEADER
        cell.alignment = ALIGN_C


def write_amount_row(ws, row_num, label_col, label, amounts, months, month_cols, cum_col,
                     font=None, fill=None, indent=0):
    ws.cell(row_num, label_col).value = ("　" * indent) + label
    ws.cell(row_num, label_col).font = font or FONT_NORMAL
    ws.cell(row_num, label_col).alignment = ALIGN_L
    if fill:
        for c in range(1, cum_col + 1):
            ws.cell(row_num, c).fill = fill

    cumulative = 0.0
    for m in months:
        val = amounts.get(m, 0.0)
        cell = ws.cell(row_num, month_cols[m])
        cell.value = val if val != 0 else None
        cell.number_format = NUM_FMT
        cell.alignment = ALIGN_R
        cell.font = font or FONT_NORMAL
        if fill:
            cell.fill = fill
        cumulative += val

    cell = ws.cell(row_num, cum_col)
    cell.value = cumulative if cumulative != 0 else None
    cell.number_format = NUM_FMT
    cell.alignment = ALIGN_R
    cell.font = font or FONT_NORMAL
    if fill:
        cell.fill = fill


def setup_month_header(ws, months, start_row, label1="大分類", label2="科目"):
    ws.cell(start_row, 1).value = label1
    ws.cell(start_row, 2).value = label2
    ws.cell(start_row, 1).font = FONT_HEADER
    ws.cell(start_row, 1).fill = FILL_HEADER
    ws.cell(start_row, 1).alignment = ALIGN_C
    ws.cell(start_row, 2).font = FONT_HEADER
    ws.cell(start_row, 2).fill = FILL_HEADER
    ws.cell(start_row, 2).alignment = ALIGN_C

    month_cols = {}
    col = 3
    for m in months:
        label = f"{m[:4]}年{int(m[4:]):02d}月"
        cell = ws.cell(start_row, col)
        cell.value = label
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_C
        month_cols[m] = col
        col += 1

    cum_col = col
    cell = ws.cell(start_row, cum_col)
    cell.value = "累計"
    cell.font = FONT_HEADER
    cell.fill = FILL_HEADER
    cell.alignment = ALIGN_C

    ws.column_dimensions['A'].width = 24
    ws.column_dimensions['B'].width = 28
    for i in range(3, cum_col + 1):
        ws.column_dimensions[get_column_letter(i)].width = 14

    return month_cols, cum_col


def write_pl(ws, months, pl, pl_config):
    ws['A1'] = "損益計算書"
    ws['A1'].font = FONT_TITLE
    ws.row_dimensions[1].height = 22

    month_cols, cum_col = setup_month_header(ws, months, 3)
    row = 4

    major_order = {}
    for cfg in pl_config.values():
        if cfg['major'] not in major_order:
            major_order[cfg['major']] = cfg['order']
    sorted_majors = sorted(major_order, key=lambda m: major_order[m])

    major_profit_totals = defaultdict(lambda: defaultdict(float))

    written_subtotals = set()

    for major in sorted_majors:
        for c in range(1, cum_col + 1):
            ws.cell(row, c).fill = FILL_MAJOR
        ws.cell(row, 1).value = major
        ws.cell(row, 1).font = FONT_MAJOR
        ws.cell(row, 1).alignment = ALIGN_L
        row += 1

        all_accounts = set()
        for m in months:
            all_accounts.update(pl[m][major].keys())

        major_display_totals = defaultdict(float)

        for acct in sorted(all_accounts):
            name_disp = acct.split('_', 1)[1] if '_' in acct else acct
            amounts = {m: pl[m][major][acct]['display'] for m in months}
            write_amount_row(ws, row, 2, name_disp, amounts, months, month_cols, cum_col, indent=1)
            row += 1
            for m in months:
                major_display_totals[m] += pl[m][major][acct]['display']
                major_profit_totals[major][m] += pl[m][major][acct]['profit']

        ws.cell(row, 1).value = f"  {major} 計"
        ws.cell(row, 1).font = FONT_MAJOR
        ws.cell(row, 1).alignment = ALIGN_L
        for c in range(1, cum_col + 1):
            ws.cell(row, c).fill = FILL_TOTAL
        cumtot = 0.0
        for m in months:
            v = major_display_totals[m]
            cell = ws.cell(row, month_cols[m])
            cell.value = v if v != 0 else None
            cell.number_format = NUM_FMT
            cell.font = FONT_MAJOR
            cell.alignment = ALIGN_R
            cell.fill = FILL_TOTAL
            cumtot += v
        cell = ws.cell(row, cum_col)
        cell.value = cumtot if cumtot != 0 else None
        cell.number_format = NUM_FMT
        cell.font = FONT_MAJOR
        cell.alignment = ALIGN_R
        cell.fill = FILL_TOTAL
        row += 1

        for sub_name, sub_majors, trigger in PL_SUBTOTALS:
            if sub_name in written_subtotals:
                continue
            if trigger == major:
                _write_subtotal_row(ws, row, sub_name, sub_majors, major_profit_totals,
                                    months, month_cols, cum_col)
                written_subtotals.add(sub_name)
                row += 1

    for sub_name, sub_majors, trigger in PL_SUBTOTALS:
        if sub_name in written_subtotals:
            continue
        if trigger == "__END__":
            _write_subtotal_row(ws, row, sub_name, sub_majors, major_profit_totals,
                                months, month_cols, cum_col)
            written_subtotals.add(sub_name)
            row += 1


def _write_subtotal_row(ws, row, name, majors, major_profit_totals, months, month_cols, cum_col):
    for c in range(1, cum_col + 1):
        ws.cell(row, c).fill = FILL_SUBTOTAL
    ws.cell(row, 1).value = name
    ws.cell(row, 1).font = FONT_SUBTOTAL
    ws.cell(row, 1).alignment = ALIGN_L
    cumtot = 0.0
    for m in months:
        val = sum(major_profit_totals[maj][m] for maj in majors)
        cell = ws.cell(row, month_cols[m])
        cell.value = val if val != 0 else None
        cell.number_format = NUM_FMT
        cell.font = FONT_SUBTOTAL
        cell.alignment = ALIGN_R
        cell.fill = FILL_SUBTOTAL
        cumtot += val
    cell = ws.cell(row, cum_col)
    cell.value = cumtot if cumtot != 0 else None
    cell.number_format = NUM_FMT
    cell.font = FONT_SUBTOTAL
    cell.alignment = ALIGN_R
    cell.fill = FILL_SUBTOTAL


def write_bs(ws, months, bs):
    ws['A1'] = "貸借対照表（当期増減累計）"
    ws['A1'].font = FONT_TITLE
    ws.row_dimensions[1].height = 22

    month_cols, cum_col = setup_month_header(ws, months, 3, label2="科目")
    ws.cell(3, cum_col).value = "（参考）期中合計"

    row = 4

    all_cats = set()
    for m in months:
        all_cats.update(bs[m].keys())
    sorted_cats = sorted(all_cats)

    cat_major = {}
    cat_minor = {}
    for ck in sorted_cats:
        parts = ck.split('_', 2)
        if len(parts) == 3:
            cat_major[ck] = parts[1]
            cat_minor[ck] = parts[2]

    prev_major = None
    major_totals = defaultdict(lambda: defaultdict(float))
    minor_totals = defaultdict(lambda: defaultdict(float))
    all_accts_by_cat = defaultdict(set)

    for m in months:
        for ck, accounts in bs[m].items():
            for acct, bal in accounts.items():
                all_accts_by_cat[ck].add(acct)
                minor_key = (cat_major.get(ck, ''), cat_minor.get(ck, ''))
                minor_totals[minor_key][m] += bal
                major_totals[cat_major.get(ck, '')][m] += bal

    for ck in sorted_cats:
        major = cat_major.get(ck, '')
        minor = cat_minor.get(ck, '')

        if major != prev_major:
            for c in range(1, cum_col + 1):
                ws.cell(row, c).fill = FILL_HEADER
            ws.cell(row, 1).value = major
            ws.cell(row, 1).font = FONT_HEADER
            ws.cell(row, 1).alignment = ALIGN_L
            row += 1
            prev_major = major

        for c in range(1, cum_col + 1):
            ws.cell(row, c).fill = FILL_MAJOR
        ws.cell(row, 1).value = f"  {minor}"
        ws.cell(row, 1).font = FONT_MAJOR
        ws.cell(row, 1).alignment = ALIGN_L
        row += 1

        for acct in sorted(all_accts_by_cat[ck]):
            name_disp = acct.split('_', 1)[1] if '_' in acct else acct
            amounts = {}
            cumtot = 0.0
            for m in months:
                v = bs[m][ck].get(acct, 0.0)
                amounts[m] = v
                cumtot += v
            write_amount_row(ws, row, 2, name_disp, amounts, months, month_cols, cum_col, indent=1)
            row += 1

        for c in range(1, cum_col + 1):
            ws.cell(row, c).fill = FILL_TOTAL
        ws.cell(row, 1).value = f"    {minor} 計"
        ws.cell(row, 1).font = FONT_MAJOR
        ws.cell(row, 1).alignment = ALIGN_L
        minor_key = (major, minor)
        cumtot = 0.0
        for m in months:
            v = minor_totals[minor_key][m]
            cell = ws.cell(row, month_cols[m])
            cell.value = v if v != 0 else None
            cell.number_format = NUM_FMT
            cell.font = FONT_MAJOR
            cell.alignment = ALIGN_R
            cell.fill = FILL_TOTAL
            cumtot += v
        cell = ws.cell(row, cum_col)
        cell.value = cumtot if cumtot != 0 else None
        cell.number_format = NUM_FMT
        cell.font = FONT_MAJOR
        cell.alignment = ALIGN_R
        cell.fill = FILL_TOTAL
        row += 1

    row += 1
    for maj in ['資産', '負債', '純資産']:
        if not any(cat_major.get(ck) == maj for ck in sorted_cats):
            continue
        for c in range(1, cum_col + 1):
            ws.cell(row, c).fill = FILL_SUBTOTAL
        ws.cell(row, 1).value = f"{maj} 合計"
        ws.cell(row, 1).font = FONT_SUBTOTAL
        ws.cell(row, 1).alignment = ALIGN_L
        cumtot = 0.0
        for m in months:
            v = major_totals[maj][m]
            cell = ws.cell(row, month_cols[m])
            cell.value = v if v != 0 else None
            cell.number_format = NUM_FMT
            cell.font = FONT_SUBTOTAL
            cell.alignment = ALIGN_R
            cell.fill = FILL_SUBTOTAL
            cumtot += v
        cell = ws.cell(row, cum_col)
        cell.value = cumtot if cumtot != 0 else None
        cell.number_format = NUM_FMT
        cell.font = FONT_SUBTOTAL
        cell.alignment = ALIGN_R
        cell.fill = FILL_SUBTOTAL
        row += 1


def write_cf(ws, months, cf_monthly, cf_cumul, pl, pl_config):
    ws['A1'] = "キャッシュフロー計算書（間接法）"
    ws['A1'].font = FONT_TITLE
    ws.row_dimensions[1].height = 22

    month_cols, cum_col = setup_month_header(ws, months, 3, label1="区分", label2="項目")
    row = 4

    net_profit = defaultdict(float)
    for m in months:
        for major, accounts in pl[m].items():
            for acct, data in accounts.items():
                net_profit[m] += data['profit']

    for c in range(1, cum_col + 1):
        ws.cell(row, c).fill = FILL_CF_CAT
    ws.cell(row, 1).value = "営業活動によるキャッシュフロー"
    ws.cell(row, 1).font = FONT_MAJOR
    ws.cell(row, 1).alignment = ALIGN_L
    row += 1

    write_amount_row(ws, row, 2, "当期純利益（損失）",
                     {m: net_profit[m] for m in months},
                     months, month_cols, cum_col, font=FONT_NORMAL, indent=1)
    row += 1

    cf_keys_by_cat = _collect_cf_keys(cf_monthly, cf_cumul, months, "営業CF")
    for key in cf_keys_by_cat:
        _, _, label = key
        amounts = {m: cf_monthly[m].get(key, 0.0) for m in months}
        write_amount_row(ws, row, 2, label, amounts, months, month_cols, cum_col, indent=1)
        row += 1

    row = _write_cf_total(ws, row, "営業活動によるCF 合計",
                          months, month_cols, cum_col, net_profit, cf_monthly, cf_cumul, ["営業CF"])

    row += 1
    for c in range(1, cum_col + 1):
        ws.cell(row, c).fill = FILL_CF_CAT
    ws.cell(row, 1).value = "投資活動によるキャッシュフロー"
    ws.cell(row, 1).font = FONT_MAJOR
    ws.cell(row, 1).alignment = ALIGN_L
    row += 1

    cf_keys_inv = _collect_cf_keys(cf_monthly, cf_cumul, months, "投資CF")
    for key in cf_keys_inv:
        _, _, label = key
        amounts = {m: cf_monthly[m].get(key, 0.0) for m in months}
        write_amount_row(ws, row, 2, label, amounts, months, month_cols, cum_col, indent=1)
        row += 1

    row = _write_cf_total(ws, row, "投資活動によるCF 合計",
                          months, month_cols, cum_col, {}, cf_monthly, cf_cumul, ["投資CF"])

    row += 1
    for c in range(1, cum_col + 1):
        ws.cell(row, c).fill = FILL_CF_CAT
    ws.cell(row, 1).value = "財務活動によるキャッシュフロー"
    ws.cell(row, 1).font = FONT_MAJOR
    ws.cell(row, 1).alignment = ALIGN_L
    row += 1

    cf_keys_fin = _collect_cf_keys(cf_monthly, cf_cumul, months, "財務CF")
    for key in cf_keys_fin:
        _, _, label = key
        amounts = {m: cf_monthly[m].get(key, 0.0) for m in months}
        write_amount_row(ws, row, 2, label, amounts, months, month_cols, cum_col, indent=1)
        row += 1

    row = _write_cf_total(ws, row, "財務活動によるCF 合計",
                          months, month_cols, cum_col, {}, cf_monthly, cf_cumul, ["財務CF"])

    row += 1
    for c in range(1, cum_col + 1):
        ws.cell(row, c).fill = FILL_SUBTOTAL
    ws.cell(row, 1).value = "現金及び現金同等物の増減額"
    ws.cell(row, 1).font = FONT_SUBTOTAL
    ws.cell(row, 1).alignment = ALIGN_L
    cumtot = 0.0
    for m in months:
        val = (net_profit[m]
               + sum(cf_monthly[m].get(k, 0) for k in _collect_cf_keys(cf_monthly, cf_cumul, months, "営業CF"))
               + sum(cf_monthly[m].get(k, 0) for k in _collect_cf_keys(cf_monthly, cf_cumul, months, "投資CF"))
               + sum(cf_monthly[m].get(k, 0) for k in _collect_cf_keys(cf_monthly, cf_cumul, months, "財務CF")))
        cell = ws.cell(row, month_cols[m])
        cell.value = val if val != 0 else None
        cell.number_format = NUM_FMT
        cell.font = FONT_SUBTOTAL
        cell.alignment = ALIGN_R
        cell.fill = FILL_SUBTOTAL
        cumtot += val
    cell = ws.cell(row, cum_col)
    cell.value = cumtot if cumtot != 0 else None
    cell.number_format = NUM_FMT
    cell.font = FONT_SUBTOTAL
    cell.alignment = ALIGN_R
    cell.fill = FILL_SUBTOTAL
    row += 2

    ws.cell(row, 1).value = "期首現金残高（手入力）"
    ws.cell(row, 1).font = FONT_NORMAL
    ws.cell(row, 1).alignment = ALIGN_L
    row += 1
    ws.cell(row, 1).value = "期末現金残高（期首＋増減）"
    ws.cell(row, 1).font = FONT_NORMAL
    ws.cell(row, 1).alignment = ALIGN_L


def _collect_cf_keys(cf_monthly, cf_cumul, months, cf_cat):
    keys = set()
    for m in months:
        for k in cf_monthly[m]:
            if k[1] == cf_cat:
                keys.add(k)
    return sorted(keys, key=lambda k: k[0])


def _write_cf_total(ws, row, label, months, month_cols, cum_col,
                    base_amounts, cf_monthly, cf_cumul, cats):
    for c in range(1, cum_col + 1):
        ws.cell(row, c).fill = FILL_TOTAL
    ws.cell(row, 1).value = label
    ws.cell(row, 1).font = FONT_SUBTOTAL
    ws.cell(row, 1).alignment = ALIGN_L

    all_keys = set()
    for m in months:
        for k in cf_monthly[m]:
            if k[1] in cats:
                all_keys.add(k)

    cumtot = 0.0
    for m in months:
        val = base_amounts.get(m, 0.0) + sum(cf_monthly[m].get(k, 0) for k in all_keys)
        cell = ws.cell(row, month_cols[m])
        cell.value = val if val != 0 else None
        cell.number_format = NUM_FMT
        cell.font = FONT_SUBTOTAL
        cell.alignment = ALIGN_R
        cell.fill = FILL_TOTAL
        cumtot += val
    cell = ws.cell(row, cum_col)
    cell.value = cumtot if cumtot != 0 else None
    cell.number_format = NUM_FMT
    cell.font = FONT_SUBTOTAL
    cell.alignment = ALIGN_R
    cell.fill = FILL_TOTAL
    return row + 1


# ── サマリ（決算比較形式）────────────────────────────────────────────────
def write_summary(ws, months, pl, bs, cf_monthly, cf_cumul, pl_config,
                  fiscal_month_end=FISCAL_MONTH_END):
    ws['A1'] = "財務サマリ（決算比較）"
    ws['A1'].font = FONT_TITLE
    ws.row_dimensions[1].height = 22

    # 年度リスト（最新2期分）
    all_years = get_fiscal_years_sorted(months, fiscal_month_end)
    years = all_years[-2:] if len(all_years) >= 2 else all_years

    # 列設定
    ws.column_dimensions['A'].width = 24
    ws.column_dimensions['B'].width = 32

    col_map = {}
    for i, yr in enumerate(years):
        col = i + 3
        col_map[yr] = col
        end_m = get_period_end_month(months, yr, fiscal_month_end)
        if end_m:
            label = f"{yr}年度\n（{end_m[:4]}/{int(end_m[4:]):02d}末）"
        else:
            label = f"{yr}年度"
        cell = ws.cell(3, col)
        cell.value = label
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[get_column_letter(col)].width = 18
    ws.row_dimensions[3].height = 36

    # 増減列
    diff_col = None
    if len(years) == 2:
        diff_col = len(years) + 3
        cell = ws.cell(3, diff_col)
        cell.value = "増減\n（当期－前期）"
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        ws.column_dimensions[get_column_letter(diff_col)].width = 18

    max_col = (diff_col or (len(years) + 2)) + 1

    # ヘッダー左側
    for c, v in [(1, "区分"), (2, "項目")]:
        cell = ws.cell(3, c)
        cell.value = v
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_C

    row = 4

    def write_row(label, values_by_year, font=None, fill=None, indent=0, use_col1=False):
        nonlocal row
        target_col = 1 if use_col1 else 2
        ws.cell(row, target_col).value = ("　" * indent) + label
        ws.cell(row, target_col).font = font or FONT_NORMAL
        ws.cell(row, target_col).alignment = ALIGN_L
        if fill:
            for c in range(1, max_col):
                ws.cell(row, c).fill = fill

        vals = []
        for yr in years:
            v = values_by_year.get(yr, 0.0)
            vals.append(v)
            cell = ws.cell(row, col_map[yr])
            cell.value = v if v != 0 else None
            cell.number_format = NUM_FMT
            cell.alignment = ALIGN_R
            cell.font = font or FONT_NORMAL
            if fill:
                cell.fill = fill

        if diff_col and len(vals) == 2:
            diff = vals[1] - vals[0]
            cell = ws.cell(row, diff_col)
            cell.value = diff if diff != 0 else None
            cell.number_format = NUM_FMT
            cell.alignment = ALIGN_R
            cell.font = font or FONT_NORMAL
            if fill:
                cell.fill = fill

        row += 1

    def section_header(title):
        nonlocal row
        for c in range(1, max_col):
            ws.cell(row, c).fill = FILL_CF_CAT
        ws.cell(row, 1).value = title
        ws.cell(row, 1).font = FONT_MAJOR
        ws.cell(row, 1).alignment = ALIGN_L
        row += 1

    # ── PLセクション（期間合計）
    section_header("損益計算書（期間合計）")

    major_order = {}
    for cfg in pl_config.values():
        if cfg['major'] not in major_order:
            major_order[cfg['major']] = cfg['order']
    sorted_majors = sorted(major_order, key=lambda m: major_order[m])

    major_display = defaultdict(lambda: defaultdict(float))
    major_profit  = defaultdict(lambda: defaultdict(float))

    for major in sorted_majors:
        for m in months:
            yr = get_fiscal_year(m, fiscal_month_end)
            for acct, data in pl[m][major].items():
                major_display[major][yr] += data['display']
                major_profit[major][yr]  += data['profit']

    for major in sorted_majors:
        write_row(major, {yr: major_display[major][yr] for yr in years}, indent=1)

    written = set()
    for sub_name, sub_majors, _ in PL_SUBTOTALS:
        if sub_name in written:
            continue
        vals = {yr: sum(major_profit[maj][yr] for maj in sub_majors) for yr in years}
        write_row(sub_name, vals, font=FONT_SUBTOTAL, fill=FILL_SUBTOTAL)
        written.add(sub_name)

    # ── BSセクション（期末残高）
    row += 1
    section_header("貸借対照表（期末残高）")

    bs_major_by_year = defaultdict(lambda: defaultdict(float))
    for yr in years:
        end_m = get_period_end_month(months, yr, fiscal_month_end)
        if not end_m:
            continue
        for ck, accounts in bs[end_m].items():
            parts = ck.split('_', 2)
            if len(parts) == 3:
                for acct, bal in accounts.items():
                    bs_major_by_year[parts[1]][yr] += bal

    for maj in ['資産', '負債', '純資産']:
        if not any(bs_major_by_year[maj].values()):
            continue
        font = FONT_SUBTOTAL if maj == '純資産' else FONT_NORMAL
        fill = FILL_SUBTOTAL if maj == '純資産' else None
        write_row(f"{maj}合計",
                  {yr: bs_major_by_year[maj][yr] for yr in years},
                  font=font, fill=fill, indent=1)

    # ── CFセクション（期間合計）
    row += 1
    section_header("CF計算書（期間合計）")

    net_profit_by_year = defaultdict(float)
    for m in months:
        yr = get_fiscal_year(m, fiscal_month_end)
        for major, accounts in pl[m].items():
            for acct, data in accounts.items():
                net_profit_by_year[yr] += data['profit']

    write_row("当期純利益",
              {yr: net_profit_by_year[yr] for yr in years}, indent=1)

    for cf_cat, label in [("営業CF", "営業CF合計"),
                           ("投資CF", "投資CF合計"),
                           ("財務CF", "財務CF合計")]:
        cf_by_year = {}
        for yr in years:
            yr_months = get_months_in_year(months, yr, fiscal_month_end)
            keys_all = set()
            for m in yr_months:
                keys_all.update(k for k in cf_monthly[m] if k[1] == cf_cat)
            total = sum(cf_monthly[m].get(k, 0) for m in yr_months for k in keys_all)
            if cf_cat == "営業CF":
                total += net_profit_by_year[yr]
            cf_by_year[yr] = total

        write_row(label, cf_by_year, font=FONT_SUBTOTAL, fill=FILL_TOTAL, indent=1)


DETAIL_COLS = ['伝票月', '伝票日付', '部門名称', '勘定科目コード', '勘定科目略称',
               '損益区分', '借方金額', '貸方金額', '摘要']
DETAIL_WIDTHS = [10, 14, 28, 16, 22, 12, 14, 14, 42]


def write_detail(ws, rows):
    ws['A1'] = "仕訳明細（元データ）"
    ws['A1'].font = Font(bold=True, size=12, color="808080")
    ws.row_dimensions[1].height = 20

    for c, col in enumerate(DETAIL_COLS, 1):
        cell = ws.cell(2, c)
        cell.value = col
        cell.font = FONT_HEADER
        cell.fill = FILL_HEADER
        cell.alignment = ALIGN_C

    for r_idx, row in enumerate(rows, 3):
        for c, col in enumerate(DETAIL_COLS, 1):
            val = row.get(col, '')
            cell = ws.cell(r_idx, c)
            if col in ('借方金額', '貸方金額'):
                try:
                    v = float(str(val).replace(',', '').strip() or 0)
                    cell.value = v if v != 0 else None
                    cell.number_format = NUM_FMT
                    cell.alignment = ALIGN_R
                except Exception:
                    cell.value = val
                    cell.alignment = ALIGN_R
            else:
                cell.value = val
                cell.alignment = ALIGN_L
            cell.font = FONT_NORMAL

    for i, w in enumerate(DETAIL_WIDTHS, 1):
        ws.column_dimensions[get_column_letter(i)].width = w


def write_unmapped(ws, unmapped):
    ws['A1'] = "未対応科目（財務諸表設定.xlsxに追加してください）"
    ws['A1'].font = Font(bold=True, color="FF0000")
    ws.append([])
    ws.append(["勘定科目コード", "科目名称（損益区分）"])
    ws.column_dimensions['A'].width = 20
    ws.column_dimensions['B'].width = 40
    for code, name in sorted(unmapped.items()):
        ws.append([code, name])


# ── メイン ────────────────────────────────────────────────────────────────
def main():
    create_setting_template()

    root = tk.Tk()
    root.withdraw()

    path = filedialog.askopenfilename(
        title="仕訳CSVを選択してください",
        filetypes=[("CSV files", "*.csv"), ("All files", "*.*")],
        initialdir=BASE_DIR,
    )
    if not path:
        return

    win = tk.Toplevel(root)
    win.title("処理中")
    win.geometry("320x90")
    win.resizable(False, False)
    win.attributes('-topmost', True)
    win.update_idletasks()
    sx = (win.winfo_screenwidth()  // 2) - 160
    sy = (win.winfo_screenheight() // 2) - 45
    win.geometry(f"320x90+{sx}+{sy}")
    lbl = tk.Label(win, text="", font=("", 11), padx=20, pady=24)
    lbl.pack()

    def status(msg):
        lbl.config(text=msg)
        win.update()

    try:
        status("設定読み込み中...")
        pl_config, bs_ranges, cf_ranges = load_settings()

        status("CSV読み込み中...")
        rows = load_csv(path)

        status("集計中...")
        months, pl, bs, cf_monthly, cf_cumul, unmapped = aggregate(
            rows, pl_config, bs_ranges, cf_ranges
        )

        if not months:
            win.destroy()
            messagebox.showerror("エラー", "有効な仕訳データが見つかりませんでした。")
            return

        status("サマリ作成中...")
        wb = openpyxl.Workbook()
        wb.active.title = "サマリ"
        write_summary(wb.active, months, pl, bs, cf_monthly, cf_cumul, pl_config,
                      fiscal_month_end=FISCAL_MONTH_END)

        status("損益計算書作成中...")
        ws_pl = wb.create_sheet("損益計算書")
        write_pl(ws_pl, months, pl, pl_config)

        status("貸借対照表作成中...")
        ws_bs = wb.create_sheet("貸借対照表")
        write_bs(ws_bs, months, bs)

        status("CF計算書作成中...")
        ws_cf = wb.create_sheet("CF計算書（間接法）")
        write_cf(ws_cf, months, cf_monthly, cf_cumul, pl, pl_config)

        status("仕訳明細シート作成中...")
        ws_dt = wb.create_sheet("仕訳明細")
        write_detail(ws_dt, rows)

        if unmapped:
            ws_um = wb.create_sheet("未対応科目")
            write_unmapped(ws_um, unmapped)

        status("ファイル保存中...")
        last_month = months[-1]
        out_name = f"財務諸表_{last_month}.xlsx"
        out_path = os.path.join(BASE_DIR, out_name)
        wb.save(out_path)

        win.destroy()
        msg = f"出力完了: {out_name}"
        if unmapped:
            msg += f"\n\n⚠ 未対応科目が {len(unmapped)} 件あります。\n「未対応科目」シートを確認して財務諸表設定.xlsxに追加してください。"
        messagebox.showinfo("完了", msg)

    except Exception as e:
        win.destroy()
        messagebox.showerror("エラー", str(e))
        raise


if __name__ == "__main__":
    main()

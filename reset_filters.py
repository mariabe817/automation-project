"""
指定フォルダ内の最新Excelファイルの全シートのフィルターをリセットして全行を表示するスクリプト。

使い方:
    Ctrl+B で実行（フォルダパスはコード内の FOLDER に設定）
"""

import sys
import win32com.client
from pathlib import Path

# ★ここを自分のフォルダパスに設定
FOLDER = r"\\f-hikari02\管理本部\予算管理部\39期\ネットワーク\03.固定回線事業\02.指標管理"


def reset_all_filters(filepath: str) -> None:
    path = Path(filepath)
    if not path.exists():
        print(f"エラー: ファイルが見つかりません -> {filepath}")
        sys.exit(1)

    print(f"読み込み中: {path.name}")
    excel = win32com.client.DispatchEx("Excel.Application")
    excel.Visible = True
    excel.DisplayAlerts = False

    try:
        wb = excel.Workbooks.Open(str(path), UpdateLinks=1)

        for ws in wb.Worksheets:
            try:
                if ws.AutoFilterMode:
                    ws.AutoFilter.ShowAllData()
                    print(f"  [{ws.Name}] フィルターをリセットしました")
                else:
                    print(f"  [{ws.Name}] フィルターなし（スキップ）")
            except Exception:
                print(f"  [{ws.Name}] スキップ")

        wb.Save()
        wb.Close()
        print(f"\n保存完了: {path.name}")
    finally:
        excel.Quit()


if __name__ == "__main__":
    # フォルダ内の最新 .xlsx ファイルを自動選択
    files = [f for f in Path(FOLDER).glob("*.xlsx") if not f.name.startswith("~$")]
    if not files:
        print(f"エラー: フォルダ内に .xlsx ファイルが見つかりません -> {FOLDER}")
        sys.exit(1)

    latest = max(files, key=lambda f: f.stat().st_mtime)
    print(f"対象ファイル: {latest.name}")
    reset_all_filters(str(latest))

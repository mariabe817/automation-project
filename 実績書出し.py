from datetime import datetime
import os
import shutil
from pathlib import Path
import pandas as pd
from sqlalchemy import create_engine

user = '1096157'
username = '1096157'
with open(r'//L24030090/python/' + username + '.txt') as f:
    password = f.read().strip()

with open(r'//L24030090/python/AWS_host.txt') as f:
    AWS_host = f.read().strip()
    schema = 'salesforce'

engine = create_engine(
    'mysql+pymysql://%s:%s@%s/%s?charset=utf8' % (user, password, AWS_host, schema),
    encoding="utf-8", echo=False)

df_cond = pd.read_excel(r'\\f-hikari02\管理本部\予算管理部\39期\ネットワーク\03.固定回線事業\02.指標管理\書出\実績集計.xlsx', sheet_name='書出')
today_str = datetime.now().strftime('%Y%m%d')

output_dir = r'\\f-hikari02\管理本部\予算管理部\39期\ネットワーク\03.固定回線事業\02.指標管理\書出'

for idx, row in df_cond.iterrows():
    sql = row['SQL条件・抽出定義']
    output_file = row['出力ファイル名']

    # splitextで拡張子確認・補完する
    name, ext = os.path.splitext(output_file)
    if ext == '':
        ext = '.csv'
    output_file_with_date = f'{name}_{today_str}{ext}'

    # フルパス作成
    full_output_path = os.path.join(output_dir, output_file_with_date)

    print(f'No.{row["No"]}: 実行中 …')
    try:
        df = pd.read_sql(sql, engine)
        df.to_csv(full_output_path, index=False, encoding='utf-8-sig')
        print(f'  → {full_output_path} にCSVで出力完了')
    except Exception as e:
        print(f'  × エラー: {e}')


# -------------------------------------------------------
# CSVの移動・リネーム処理
# -------------------------------------------------------
DEST_DIR   = r"\\f-hikari02\管理本部\予算管理部\39期\ネットワーク\03.固定回線事業\02.指標管理\書出"
BACKUP_DIR = r"\\f-hikari02\管理本部\予算管理部\39期\ネットワーク\03.固定回線事業\02.指標管理\書出\old"


def backup_and_copy(src: Path, dest: Path) -> None:
    """既存ファイルがあればoldフォルダにバックアップしてから上書きコピー"""
    if dest.exists():
        Path(BACKUP_DIR).mkdir(exist_ok=True)
        timestamp = datetime.fromtimestamp(dest.stat().st_mtime).strftime("%Y%m%d_%H%M%S")
        backup = Path(BACKUP_DIR) / f"{dest.stem}_bak{timestamp}{dest.suffix}"
        shutil.move(str(dest), str(backup))
        print(f"バックアップ: old/{backup.name}")
    shutil.copy2(str(src), str(dest))
    print(f"移動完了: {dest}")


# 【処理1】moto → iPad獲得2_YYYYMMDD.csv
SOURCE_ROOT = r"\\f-hikari02\管理本部\予算管理部\39期\キャリア\02.法人モバイル\02.件数\moto"
folders = [f for f in Path(SOURCE_ROOT).iterdir() if f.is_dir() and f.name.isdigit()]
if not folders:
    raise FileNotFoundError(f"番号フォルダが見つかりません -> {SOURCE_ROOT}")
latest_folder = max(folders, key=lambda f: int(f.name))
print(f"\n対象フォルダ: {latest_folder.name}")
report_csvs = [f for f in latest_folder.glob("report*.csv")]
if not report_csvs:
    raise FileNotFoundError(f"reportから始まるCSVが見つかりません -> {latest_folder}")
target = min(report_csvs, key=lambda f: f.stat().st_size)
print(f"対象ファイル: {target.name} ({target.stat().st_size:,} bytes)")
backup_and_copy(target, Path(DEST_DIR) / f"iPad獲得2_{today_str}.csv")

# 【処理2】BiZiMo → iPad獲得_YYYYMMDD.csv
SOURCE_BIZIMO = r"\\f-kanri\データ戦略部\91.事業部共有\キャリア\SIM\元データ\BiZiMo"
bizimo_csvs = [f for f in Path(SOURCE_BIZIMO).glob("report*.csv")]
if not bizimo_csvs:
    raise FileNotFoundError(f"reportから始まるCSVが見つかりません -> {SOURCE_BIZIMO}")
target2 = max(bizimo_csvs, key=lambda f: f.stat().st_mtime)
print(f"対象ファイル: {target2.name} (更新日: {datetime.fromtimestamp(target2.stat().st_mtime).strftime('%Y/%m/%d %H:%M')})")
backup_and_copy(target2, Path(DEST_DIR) / f"iPad獲得_{today_str}.csv")
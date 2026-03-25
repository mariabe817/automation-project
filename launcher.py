import tkinter as tk
from tkinter import scrolledtext
import threading
import subprocess
import sys
import os

# スクリプトのパス（このファイルと同じフォルダ）
BASE_DIR = os.path.dirname(os.path.abspath(__file__))
SCRIPT_COLABO = os.path.join(BASE_DIR, "odbc_refresh.py")
SCRIPT_RETEN = os.path.join(BASE_DIR, "odbc_refresh_レ点.py")


def run_script(script_path):
    """スクリプトを実行してログに出力"""
    process = subprocess.Popen(
        [sys.executable, "-u", script_path],
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8"
    )
    for line in process.stdout:
        log_area.insert(tk.END, line)
        log_area.see(tk.END)
        root.update_idletasks()
    process.wait()
    return process.returncode


def run_in_thread(scripts):
    """ボタンをグレーアウトしてスクリプトを実行"""
    set_buttons_state(tk.DISABLED)
    log_area.insert(tk.END, "\n" + "="*40 + "\n")

    for script in scripts:
        returncode = run_script(script)
        if returncode != 0:
            log_area.insert(tk.END, f"\n[エラーが発生しました（終了コード: {returncode}）]\n")
            log_area.see(tk.END)
            break

    set_buttons_state(tk.NORMAL)


def set_buttons_state(state):
    btn_colabo.config(state=state)
    btn_reten.config(state=state)
    btn_both.config(state=state)


def on_click_colabo():
    threading.Thread(target=run_in_thread, args=([SCRIPT_COLABO],), daemon=True).start()


def on_click_reten():
    threading.Thread(target=run_in_thread, args=([SCRIPT_RETEN],), daemon=True).start()


def on_click_both():
    threading.Thread(target=run_in_thread, args=([SCRIPT_COLABO, SCRIPT_RETEN],), daemon=True).start()


# ウィンドウ作成
root = tk.Tk()
root.title("保有計算 自動処理ツール")
root.geometry("600x480")
root.resizable(False, False)

# ボタンエリア
frame_buttons = tk.Frame(root, pady=16)
frame_buttons.pack()

btn_colabo = tk.Button(
    frame_buttons, text="自社コラボ保有計算を実行",
    width=28, height=2, font=("メイリオ", 11),
    bg="#4A90D9", fg="white", relief="flat",
    command=on_click_colabo
)
btn_colabo.grid(row=0, column=0, padx=8, pady=4)

btn_reten = tk.Button(
    frame_buttons, text="レ点保有計算を実行",
    width=28, height=2, font=("メイリオ", 11),
    bg="#4A90D9", fg="white", relief="flat",
    command=on_click_reten
)
btn_reten.grid(row=1, column=0, padx=8, pady=4)

btn_both = tk.Button(
    frame_buttons, text="両方まとめて実行",
    width=28, height=2, font=("メイリオ", 11),
    bg="#27AE60", fg="white", relief="flat",
    command=on_click_both
)
btn_both.grid(row=2, column=0, padx=8, pady=4)

# ログエリア
tk.Label(root, text="ログ:", anchor="w", font=("メイリオ", 10)).pack(fill=tk.X, padx=16)
log_area = scrolledtext.ScrolledText(root, font=("Consolas", 9), state=tk.NORMAL, wrap=tk.WORD)
log_area.pack(fill=tk.BOTH, expand=True, padx=16, pady=(0, 16))

root.mainloop()

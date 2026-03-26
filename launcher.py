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
SCRIPT_WIFI = os.path.join(BASE_DIR, "odbc_refresh_wifi.py")

current_process = None


def run_script(script_path):
    """スクリプトを実行してログに出力"""
    global current_process
    current_process = subprocess.Popen(
        [sys.executable, "-u", script_path],
        stdout=subprocess.PIPE,
        stderr=subprocess.STDOUT,
        text=True,
        encoding="utf-8"
    )
    for line in current_process.stdout:
        log_area.insert(tk.END, line)
        log_area.see(tk.END)
        root.update_idletasks()
    current_process.wait()
    return current_process.returncode


def run_in_thread(scripts):
    """ボタンをグレーアウトしてスクリプトを実行"""
    set_buttons_state(tk.DISABLED)
    btn_stop.config(state=tk.NORMAL)
    log_area.insert(tk.END, "\n" + "="*40 + "\n")

    for script in scripts:
        returncode = run_script(script)
        if returncode != 0:
            if returncode == -1 or returncode is None:
                log_area.insert(tk.END, "\n[処理を中断しました]\n")
            else:
                log_area.insert(tk.END, f"\n[エラーが発生しました（終了コード: {returncode}）]\n")
            log_area.see(tk.END)
            break

    btn_stop.config(state=tk.DISABLED)
    set_buttons_state(tk.NORMAL)


def set_buttons_state(state):
    btn_colabo.config(state=state)
    btn_reten.config(state=state)
    btn_wifi.config(state=state)
    btn_both.config(state=state)


def on_click_stop():
    global current_process
    if current_process and current_process.poll() is None:
        current_process.terminate()
        log_area.insert(tk.END, "\n[停止ボタンが押されました。処理を中断しています...]\n")
        log_area.see(tk.END)


def on_click_colabo():
    threading.Thread(target=run_in_thread, args=([SCRIPT_COLABO],), daemon=True).start()


def on_click_reten():
    threading.Thread(target=run_in_thread, args=([SCRIPT_RETEN],), daemon=True).start()


def on_click_wifi():
    threading.Thread(target=run_in_thread, args=([SCRIPT_WIFI],), daemon=True).start()


def on_click_both():
    threading.Thread(target=run_in_thread, args=([SCRIPT_COLABO, SCRIPT_RETEN, SCRIPT_WIFI],), daemon=True).start()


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

btn_wifi = tk.Button(
    frame_buttons, text="ビジネスWi-Fi保有計算を実行",
    width=28, height=2, font=("メイリオ", 11),
    bg="#4A90D9", fg="white", relief="flat",
    command=on_click_wifi
)
btn_wifi.grid(row=2, column=0, padx=8, pady=4)

btn_both = tk.Button(
    frame_buttons, text="全部まとめて実行",
    width=28, height=2, font=("メイリオ", 11),
    bg="#27AE60", fg="white", relief="flat",
    command=on_click_both
)
btn_both.grid(row=3, column=0, padx=8, pady=4)

btn_stop = tk.Button(
    frame_buttons, text="■ 停止",
    width=28, height=2, font=("メイリオ", 11),
    bg="#E74C3C", fg="white", relief="flat",
    command=on_click_stop, state=tk.DISABLED
)
btn_stop.grid(row=4, column=0, padx=8, pady=4)

# ログエリア
tk.Label(root, text="ログ:", anchor="w", font=("メイリオ", 10)).pack(fill=tk.X, padx=16)
log_area = scrolledtext.ScrolledText(root, font=("Consolas", 9), state=tk.NORMAL, wrap=tk.WORD)
log_area.pack(fill=tk.BOTH, expand=True, padx=16, pady=(0, 16))

root.mainloop()

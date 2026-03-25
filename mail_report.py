import tkinter as tk
from tkinter import ttk, messagebox, scrolledtext
import json
import os
import uuid
from datetime import date

# ===== 設定 =====
TO_ADDRESS = "recipient@example.com"  # ← 宛先メールアドレスをここに設定してください
SUBJECT_MORNING = "【業務報告】本日の業務予定"
SUBJECT_EVENING = "【業務報告】本日の業務結果"
DATA_FILE = os.path.join(os.path.dirname(os.path.abspath(__file__)), "tasks.json")

CATEGORIES = ["今日", "今週", "今月", "スポット", "将収算出系", "人事", "その他"]
STATUSES = ["未着手", "対応中", "完了", "持越し", "相手ボール"]


# ===== データ管理 =====
def load_tasks():
    if os.path.exists(DATA_FILE):
        with open(DATA_FILE, encoding="utf-8") as f:
            return json.load(f)
    return {"tasks": [], "morning_sent_date": ""}


def save_tasks(data):
    with open(DATA_FILE, "w", encoding="utf-8") as f:
        json.dump(data, f, ensure_ascii=False, indent=2)


# ===== メール本文生成 =====
def build_morning_body(tasks):
    lines = ["お疲れ様です。本日の業務予定をご報告します。\n"]
    for cat in CATEGORIES:
        cat_tasks = [t for t in tasks if t["category"] == cat]
        if not cat_tasks:
            continue
        lines.append(f"【{cat}】")
        for t in cat_tasks:
            lines.append(f"  ・{t['text']}　[{t['status']}]")
        lines.append("")
    lines.append("以上、よろしくお願いいたします。")
    return "\n".join(lines)


def build_evening_body(tasks):
    today = str(date.today())
    changed = []
    new_tasks = []
    for t in tasks:
        if t.get("added_after_morning") and t.get("added_date") == today:
            new_tasks.append(t)
        elif t.get("status_at_morning") is not None and t["status"] != t["status_at_morning"]:
            changed.append(t)

    if not changed and not new_tasks:
        return None  # 変化なし

    lines = ["お疲れ様です。本日の業務結果をご報告します。\n"]
    if changed:
        lines.append("【ステータス更新】")
        for t in changed:
            lines.append(f"  ・{t['text']}　{t['status_at_morning']} → {t['status']}")
        lines.append("")
    if new_tasks:
        lines.append("【新規追加タスク】")
        for t in new_tasks:
            lines.append(f"  ・[{t['category']}] {t['text']}　[{t['status']}]")
        lines.append("")
    lines.append("以上、よろしくお願いいたします。")
    return "\n".join(lines)


# ===== Outlook送信 =====
def send_outlook(to_address, subject, body):
    import win32com.client
    outlook = win32com.client.Dispatch("Outlook.Application")
    mail = outlook.CreateItem(0)
    mail.To = to_address
    mail.Subject = subject
    mail.Body = body
    mail.Send()


# ===== メインアプリ =====
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title("業務報告メールツール")
        self.geometry("900x560")
        self.resizable(True, True)
        self.data = load_tasks()
        self._build_ui()
        self._refresh_tree()

    def _build_ui(self):
        # ツールバー
        toolbar = tk.Frame(self, pady=4)
        toolbar.pack(side=tk.TOP, fill=tk.X, padx=8)
        tk.Button(toolbar, text="追加", width=8, command=self._add_task).pack(side=tk.LEFT, padx=2)
        tk.Button(toolbar, text="編集", width=8, command=self._edit_task).pack(side=tk.LEFT, padx=2)
        tk.Button(toolbar, text="削除", width=8, command=self._delete_task).pack(side=tk.LEFT, padx=2)
        tk.Frame(toolbar, width=20).pack(side=tk.LEFT)
        tk.Button(
            toolbar, text="朝メール送信", width=14,
            bg="#4a90d9", fg="white", activebackground="#357abd",
            command=self._send_morning
        ).pack(side=tk.LEFT, padx=2)
        tk.Button(
            toolbar, text="夕メール送信", width=14,
            bg="#e67e22", fg="white", activebackground="#ca6f1e",
            command=self._send_evening
        ).pack(side=tk.LEFT, padx=2)

        # Treeview
        frame = tk.Frame(self)
        frame.pack(fill=tk.BOTH, expand=True, padx=8, pady=4)

        cols = ("category", "text", "status")
        self.tree = ttk.Treeview(frame, columns=cols, show="headings", selectmode="browse")
        self.tree.heading("category", text="カテゴリ")
        self.tree.heading("text", text="タスク内容")
        self.tree.heading("status", text="ステータス")
        self.tree.column("category", width=110, minwidth=80)
        self.tree.column("text", width=620, minwidth=200)
        self.tree.column("status", width=110, minwidth=80)

        vsb = ttk.Scrollbar(frame, orient="vertical", command=self.tree.yview)
        self.tree.configure(yscrollcommand=vsb.set)
        self.tree.pack(side=tk.LEFT, fill=tk.BOTH, expand=True)
        vsb.pack(side=tk.RIGHT, fill=tk.Y)

        self.tree.bind("<Double-1>", lambda e: self._edit_task())

        # ステータスバー
        self.status_var = tk.StringVar(value="準備完了")
        tk.Label(self, textvariable=self.status_var, anchor="w", relief=tk.SUNKEN, padx=4).pack(
            side=tk.BOTTOM, fill=tk.X
        )

    def _refresh_tree(self):
        self.tree.delete(*self.tree.get_children())
        for cat in CATEGORIES:
            tasks = [t for t in self.data["tasks"] if t["category"] == cat]
            for t in tasks:
                self.tree.insert("", "end", iid=t["id"], values=(t["category"], t["text"], t["status"]))

    def _selected_task(self):
        sel = self.tree.selection()
        if not sel:
            return None
        tid = sel[0]
        return next((t for t in self.data["tasks"] if t["id"] == tid), None)

    # ---- 追加 ----
    def _add_task(self):
        TaskDialog(self, title="タスク追加", on_save=self._on_add_save)

    def _on_add_save(self, category, text, status):
        today = str(date.today())
        morning_already_sent = self.data.get("morning_sent_date") == today
        task = {
            "id": str(uuid.uuid4()),
            "category": category,
            "text": text,
            "status": status,
            "added_date": today,
            "added_after_morning": morning_already_sent,
            "status_at_morning": None,
        }
        self.data["tasks"].append(task)
        save_tasks(self.data)
        self._refresh_tree()

    # ---- 編集 ----
    def _edit_task(self):
        t = self._selected_task()
        if not t:
            messagebox.showinfo("選択なし", "編集するタスクを選択してください。")
            return
        TaskDialog(
            self, title="タスク編集", task=t,
            on_save=lambda cat, txt, st: self._on_edit_save(t["id"], cat, txt, st)
        )

    def _on_edit_save(self, tid, category, text, status):
        for t in self.data["tasks"]:
            if t["id"] == tid:
                t["category"] = category
                t["text"] = text
                t["status"] = status
                break
        save_tasks(self.data)
        self._refresh_tree()

    # ---- 削除 ----
    def _delete_task(self):
        t = self._selected_task()
        if not t:
            messagebox.showinfo("選択なし", "削除するタスクを選択してください。")
            return
        if messagebox.askyesno("削除確認", f"「{t['text']}」を削除しますか？"):
            self.data["tasks"] = [x for x in self.data["tasks"] if x["id"] != t["id"]]
            save_tasks(self.data)
            self._refresh_tree()

    # ---- 朝メール ----
    def _send_morning(self):
        if not self.data["tasks"]:
            messagebox.showinfo("タスクなし", "タスクがありません。先にタスクを追加してください。")
            return
        body = build_morning_body(self.data["tasks"])
        PreviewDialog(self, subject=SUBJECT_MORNING, body=body, on_send=self._do_send_morning)

    def _do_send_morning(self):
        # 送信前にスナップショット保存
        today = str(date.today())
        for t in self.data["tasks"]:
            t["status_at_morning"] = t["status"]
            t["added_after_morning"] = False
        self.data["morning_sent_date"] = today
        save_tasks(self.data)

        body = build_morning_body(self.data["tasks"])
        try:
            send_outlook(TO_ADDRESS, SUBJECT_MORNING, body)
            self.status_var.set(f"朝メール送信済み ({today})")
            messagebox.showinfo("送信完了", "朝メールを送信しました。")
        except Exception as e:
            messagebox.showerror("送信エラー", str(e))

    # ---- 夕メール ----
    def _send_evening(self):
        today = str(date.today())
        if self.data.get("morning_sent_date") != today:
            if not messagebox.askyesno(
                "確認",
                "本日の朝メールがまだ送信されていません。\nそのまま夕メールを送信しますか？"
            ):
                return
        body = build_evening_body(self.data["tasks"])
        if body is None:
            messagebox.showinfo(
                "変化なし",
                "ステータスの変更・新規タスクがないため、\n送信する内容がありません。"
            )
            return
        PreviewDialog(self, subject=SUBJECT_EVENING, body=body, on_send=self._do_send_evening)

    def _do_send_evening(self):
        today = str(date.today())
        body = build_evening_body(self.data["tasks"])
        if body is None:
            return
        try:
            send_outlook(TO_ADDRESS, SUBJECT_EVENING, body)
            self.status_var.set(f"夕メール送信済み ({today})")
            messagebox.showinfo("送信完了", "夕メールを送信しました。")
        except Exception as e:
            messagebox.showerror("送信エラー", str(e))


# ===== タスク追加/編集ダイアログ =====
class TaskDialog(tk.Toplevel):
    def __init__(self, parent, title, on_save, task=None):
        super().__init__(parent)
        self.title(title)
        self.resizable(False, False)
        self.grab_set()
        self.on_save = on_save

        tk.Label(self, text="カテゴリ:").grid(row=0, column=0, sticky="e", padx=10, pady=8)
        self.cat_var = tk.StringVar(value=task["category"] if task else CATEGORIES[0])
        ttk.Combobox(
            self, textvariable=self.cat_var, values=CATEGORIES,
            state="readonly", width=16
        ).grid(row=0, column=1, sticky="w", padx=10, pady=8)

        tk.Label(self, text="タスク内容:").grid(row=1, column=0, sticky="ne", padx=10, pady=8)
        self.text_box = tk.Text(self, width=42, height=4, wrap=tk.WORD)
        self.text_box.grid(row=1, column=1, padx=10, pady=8)
        if task:
            self.text_box.insert("1.0", task["text"])

        tk.Label(self, text="ステータス:").grid(row=2, column=0, sticky="e", padx=10, pady=8)
        self.st_var = tk.StringVar(value=task["status"] if task else STATUSES[0])
        ttk.Combobox(
            self, textvariable=self.st_var, values=STATUSES,
            state="readonly", width=16
        ).grid(row=2, column=1, sticky="w", padx=10, pady=8)

        btn_frame = tk.Frame(self)
        btn_frame.grid(row=3, column=0, columnspan=2, pady=10)
        tk.Button(btn_frame, text="保存", width=10, command=self._save).pack(side=tk.LEFT, padx=6)
        tk.Button(btn_frame, text="キャンセル", width=10, command=self.destroy).pack(side=tk.LEFT, padx=6)

        self.transient(parent)
        self.wait_window()

    def _save(self):
        text = self.text_box.get("1.0", "end-1c").strip()
        if not text:
            messagebox.showwarning("入力エラー", "タスク内容を入力してください。", parent=self)
            return
        self.on_save(self.cat_var.get(), text, self.st_var.get())
        self.destroy()


# ===== プレビューダイアログ =====
class PreviewDialog(tk.Toplevel):
    def __init__(self, parent, subject, body, on_send):
        super().__init__(parent)
        self.title("送信プレビュー")
        self.geometry("620x460")
        self.grab_set()
        self.on_send = on_send

        tk.Label(
            self, text=f"件名: {subject}", anchor="w",
            font=("", 10, "bold")
        ).pack(fill=tk.X, padx=10, pady=(10, 2))
        tk.Label(self, text=f"宛先: {TO_ADDRESS}", anchor="w").pack(fill=tk.X, padx=10)

        txt = scrolledtext.ScrolledText(self, wrap=tk.WORD)
        txt.pack(fill=tk.BOTH, expand=True, padx=10, pady=8)
        txt.insert("1.0", body)
        txt.config(state=tk.DISABLED)

        btn_frame = tk.Frame(self)
        btn_frame.pack(pady=8)
        tk.Button(
            btn_frame, text="送信する", width=12,
            bg="#4a90d9", fg="white", activebackground="#357abd",
            command=self._send
        ).pack(side=tk.LEFT, padx=6)
        tk.Button(btn_frame, text="キャンセル", width=12, command=self.destroy).pack(side=tk.LEFT, padx=6)

        self.transient(parent)
        self.wait_window()

    def _send(self):
        self.destroy()
        self.on_send()


if __name__ == "__main__":
    app = App()
    app.mainloop()

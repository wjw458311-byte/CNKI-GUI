# -*- coding: utf-8 -*-
"""
CNKI 期刊题录 · 图形界面（tkinter）
===============================
用法：双击 打开界面.bat  或  python CNKI_GUI.py

窗口里填刊名 → 点「开始导出」。下方实时显示进度日志。
遇到验证会暂停，手动处理后自动继续。
"""
import queue
import sys
import threading
import time
import tkinter as tk
from tkinter import scrolledtext, messagebox

import cnki_all as A


class App:
    def __init__(self, root):
        self.root = root
        root.title("CNKI 期刊题录 · 一键导出")
        root.geometry("920x620")
        root.minsize(760, 460)

        top = tk.Frame(root)
        top.pack(fill="x", padx=12, pady=10)
        tk.Label(top, text="文献来源（刊名）：").pack(side="left")
        self.entry = tk.Entry(top, width=30)
        self.entry.pack(side="left", padx=6)
        self.entry.focus_set()
        self.entry.bind("<Return>", lambda e: self.start())

        self.btn = tk.Button(top, text="开始导出", width=12, command=self.start)
        self.btn.pack(side="left", padx=4)
        self.stop_btn = tk.Button(top, text="停止", width=8, state="disabled", command=self.stop)
        self.stop_btn.pack(side="left", padx=4)
        tk.Button(top, text="清缓存", width=8, command=self.clean).pack(side="left", padx=4)
        self.batch_btn = tk.Button(top, text="批量跑清单…", width=12, command=self.pick_list)
        self.batch_btn.pack(side="left", padx=4)

        tip = tk.Label(root, text=f"出现验证请在浏览器中手动完成，脚本会自动继续。总表目录  {A.DST}",
                        anchor="w", fg="#555")
        tip.pack(fill="x", padx=12)

        self.status = tk.Label(root, text="就绪", anchor="w", fg="#1a6dd0")
        self.status.pack(fill="x", padx=12, pady=(6, 0))

        self.txt = scrolledtext.ScrolledText(root, wrap="word", font=("Consolas", 10))
        self.txt.pack(fill="both", expand=True, padx=12, pady=6)
        self.txt.configure(state="disabled")

        self.q = queue.Queue()
        A.LOG = self.q.put
        self.running = self.closing = False
        self.notice = self.popup = None
        root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ---------------- 日志输出
    def append(self, s):
        self.txt.configure(state="normal")
        self.txt.insert("end", s if s.endswith("\n") else s + "\n")
        self.txt.see("end")
        self.txt.configure(state="disabled")

    def update_notice(self, notice):
        if notice is not self.notice:
            self.notice = notice
            if self.popup:
                self.popup.destroy()
                self.popup = None
            if not notice:
                if not A.STOP:
                    self.status.configure(text="正在运行", fg="#1a6dd0")
                return
            # 独立于主窗口，最小化期间也能显示，不阻塞浏览器或队列。
            popup = self.popup = tk.Toplevel(self.root, bg="#183758", padx=16, pady=12)
            popup.withdraw()
            popup.overrideredirect(True)
            popup.attributes("-topmost", True)
            tk.Label(popup, text="知网导出已暂停", font=("Microsoft YaHei UI", 11, "bold"),
                     bg="#183758", fg="white").pack(anchor="w")
            tk.Label(popup, text=notice.message, wraplength=340, justify="left",
                     bg="#183758", fg="white").pack(anchor="w", pady=6)
            tk.Button(popup, text="显示浏览器", command=notice.focus.set).pack(side="left")
            tk.Button(popup, text="收起提醒", command=popup.withdraw).pack(side="right")
            popup.update_idletasks()
            popup.geometry("-20-65")
            popup.deiconify()
        if notice:
            seconds = max(0, int(notice.deadline - time.monotonic() + 0.99))
            self.status.configure(text=f"{notice.message}，剩余 {seconds//60:02}:{seconds%60:02}",
                                  fg="#b44d00")

    def pump(self):
        try:
            while True:
                it = self.q.get_nowait()
                if it is None:
                    self.finish()
                    return
                self.append(str(it))
        except queue.Empty:
            pass
        if self.running:
            self.update_notice(None if A.STOP else A.VERIFYING)
            self.root.after(120, self.pump)

    # ---------------- 按钮
    def start(self):
        j = self.entry.get().strip()
        if not j:
            messagebox.showinfo("提示", "请先填刊名（文献来源），例如：国际新闻界")
            return
        self.start_batch([j])

    # ---------------- 批量：导入 txt 清单，一本本自动跑
    def pick_list(self):
        if self.running:
            return
        from tkinter import filedialog
        p = filedialog.askopenfilename(title="选刊名清单 txt（一行一本）", filetypes=[("txt 文本", "*.txt"), ("所有文件", "*.*")])
        if not p:
            return
        try:
            names = A.read_journal_list(p)
        except Exception as e:
            messagebox.showerror("读不了", str(e)); return
        if not names:
            messagebox.showinfo("提示", "这份清单里没读到刊名"); return
        self.start_batch(names)

    def start_batch(self, names):
        if self.running:
            return
        self.running = True
        self.btn.configure(state="disabled"); self.batch_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.status.configure(text=f"正在导出，共 {len(names)} 本", fg="#1a6dd0")
        A.STOP = False
        threading.Thread(target=self.worker_batch, args=(names,), daemon=True).start()
        self.root.after(120, self.pump)

    def worker_batch(self, names):
        try:
            _, fail = A.run_queue(names)
            self.result = "有未完成的期刊，请查看日志" if fail else "已完成"
        except A.Stopped:
            self.result = "已停止，重新运行可续跑"
        except Exception as exc:
            self.result = "运行出错"
            self.q.put(str(exc)[:300])
        finally:
            self.q.put(None)

    def stop(self):
        A.STOP = True
        self.status.configure(text="正在停…")
        self.append("→ 点了停止，等当前这步结束就停。")

    def clean(self):
        if self.running:
            messagebox.showinfo("提示", "正在跑的时候先别清缓存。")
            return
        try:
            A.clear_cache()
            self.pump()
        except OSError as exc:
            messagebox.showerror("清理失败", str(exc))

    def finish(self):
        self.update_notice(None)
        self.running = False
        self.btn.configure(state="normal")
        self.batch_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled")
        self.status.configure(text=self.result, fg="#1a6dd0")
        if self.closing:
            self.root.destroy()

    def on_close(self):
        if self.running:
            if not messagebox.askyesno("退出", "还在跑，确定要停掉并关闭吗？"):
                return
            self.closing = True
            self.stop()
            return
        self.root.destroy()


def main():
    root = tk.Tk()
    app = App(root)
    # 命令行： python CNKI_GUI.py --list 清单.txt  → 打开界面后自动按清单开跑
    if len(sys.argv) >= 3 and sys.argv[1] == "--list":
        try:
            names = A.read_journal_list(sys.argv[2])
            if names:
                root.after(600, lambda: app.start_batch(names))
        except OSError as exc:
            messagebox.showerror("清单读取失败", str(exc))
    root.mainloop()


if __name__ == "__main__":
    main()

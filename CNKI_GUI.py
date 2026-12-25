# -*- coding: utf-8 -*-
"""
CNKI 期刊题录 · 图形界面（tkinter）
===============================
用法：双击 打开界面.bat  或  python CNKI_GUI.py

窗口里填刊名 → 点「开始导出」。下方实时显示进度日志。
遇到知网图片验证/滑块：会自动清掉 Edge 缓存、重开浏览器、接着跑。
"""
import queue, re, sys, threading, traceback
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

        tip = tk.Label(root, text="遇到知网图片验证/滑块 → 自动清 Edge 缓存并重开浏览器（保留登录态）。跑完总表在  D:\\浏览器下载\\期刊下载\\CNKI_<刊名>.xls",
                        anchor="w", fg="#555")
        tip.pack(fill="x", padx=12)

        self.status = tk.Label(root, text="就绪", anchor="w", fg="#1a6dd0")
        self.status.pack(fill="x", padx=12, pady=(6, 0))

        self.txt = scrolledtext.ScrolledText(root, wrap="word", font=("Consolas", 10))
        self.txt.pack(fill="both", expand=True, padx=12, pady=6)
        self.txt.configure(state="disabled")

        self.q = queue.Queue()
        A.LOG = self.q.put
        self.running = False
        root.protocol("WM_DELETE_WINDOW", self.on_close)

    # ---------------- 日志输出
    def append(self, s):
        self.txt.configure(state="normal")
        self.txt.insert("end", s if s.endswith("\n") else s + "\n")
        self.txt.see("end")
        self.txt.configure(state="disabled")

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
            self.root.after(120, self.pump)

    # ---------------- 按钮
    def start(self):
        j = self.entry.get().strip()
        if not j:
            messagebox.showinfo("提示", "请先填刊名（文献来源），例如：国际新闻界")
            return
        if self.running:
            return
        self.running = True
        self.btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.status.configure(text="正在运行：%s" % j)
        self.append("==== 开始：%s ====" % j)
        A.STOP = False
        threading.Thread(target=self.worker, args=(j,), daemon=True).start()
        self.root.after(120, self.pump)

    def worker(self, j):
        try:
            A.run(j)
            self.q.put("")
        except A.Stopped:
            self.q.put("已停止（点「开始导出」可重新来）。")
        except Exception:
            self.q.put("出错了：\n" + traceback.format_exc())
        finally:
            self.q.put(None)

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
        self.status.configure(text="批量：共 %d 本" % len(names))
        self.append("==== 批量开始：共 %d 本 ====" % len(names))
        A.STOP = False
        threading.Thread(target=self.worker_batch, args=(names,), daemon=True).start()
        self.root.after(120, self.pump)

    def worker_batch(self, names):
        try:
            A.run_queue(names)
        except A.Stopped:
            self.q.put("已停止。")
        except Exception:
            self.q.put("出错了：\n" + traceback.format_exc())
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
        A.clear_cache("手动清理")
        self.append("已手动清理 Edge 缓存。")

    def finish(self):
        self.running = False
        self.btn.configure(state="normal")
        if hasattr(self, "batch_btn"):
            self.batch_btn.configure(state="normal")
        self.stop_btn.configure(state="disabled")
        self.status.configure(text="就绪（可以再跑下一本）")

    def on_close(self):
        if self.running:
            if not messagebox.askyesno("退出", "还在跑，确定要停掉并关闭吗？"):
                return
            A.STOP = True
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
        except Exception:
            pass
    root.mainloop()


if __name__ == "__main__":
    main()

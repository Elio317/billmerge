# -*- coding: utf-8 -*-
"""账单合并工具 — 图形界面（tkinter，离线运行）"""

from __future__ import annotations

import json
import os
import queue
import sys
import threading
import time
import traceback
import tkinter as tk
from tkinter import filedialog, messagebox, ttk

import billmerge

APP_TITLE = f"账单合并工具 v{billmerge.VERSION}"
BG = "#f4f6f9"
CARD = "#ffffff"
ACCENT = "#2563eb"
TEXT = "#1f2937"
MUTED = "#6b7280"
BORDER = "#e5e7eb"

LOG_COLORS = {
    "info": "#374151",
    "ok": "#15803d",
    "warn": "#b45309",
    "err": "#b91c1c",
    "head": "#1d4ed8",
}


HERE = os.path.dirname(os.path.abspath(__file__))


def _config_path() -> str:
    """配置放在工具目录里，便携、可随文件夹一起拷走；不碰系统目录。"""
    return os.path.join(HERE, "config.json")


def load_config() -> dict:
    try:
        with open(_config_path(), encoding="utf-8") as fp:
            return json.load(fp)
    except Exception:
        return {}


def save_config(cfg: dict) -> None:
    try:
        with open(_config_path(), "w", encoding="utf-8") as fp:
            json.dump(cfg, fp, ensure_ascii=False, indent=2)
    except Exception:
        pass


class App:
    def __init__(self, root: tk.Tk) -> None:
        self.root = root
        self.q: queue.Queue = queue.Queue()
        self.running = False
        self.t0 = 0.0
        self.result = None
        self._last_default_out = ""

        cfg = load_config()
        saved_src = cfg.get("src", "")
        default_src = saved_src if saved_src and os.path.isdir(saved_src) else ""
        # 只有源目录仍是上次那个时，才沿用上次的输出目录
        saved_out = cfg.get("out", "") if default_src and default_src == saved_src else ""

        self.src_var = tk.StringVar(value=default_src)
        self.out_var = tk.StringVar(value=saved_out)
        self.pwd_var = tk.StringVar(value=cfg.get("password", ""))
        self.open_after = tk.BooleanVar(value=cfg.get("open_after", True))

        root.title(APP_TITLE)
        root.configure(bg=BG)
        root.minsize(720, 600)
        self._center(820, 700)

        self._setup_style()
        self._build_ui()
        if default_src:
            self._last_default_out = os.path.join(default_src, "合并结果")
            if not self.out_var.get().strip():
                self._sync_out_dir(force=True)
        self.src_var.trace_add("write", lambda *_: self._sync_out_dir())

    # ---------------- 布局 ----------------
    def _center(self, w: int, h: int) -> None:
        sw, sh = self.root.winfo_screenwidth(), self.root.winfo_screenheight()
        x, y = max(0, (sw - w) // 2), max(0, (sh - h) // 2 - 20)
        self.root.geometry(f"{w}x{h}+{x}+{y}")

    def _setup_style(self) -> None:
        style = ttk.Style()
        try:
            style.theme_use("clam")
        except tk.TclError:
            pass
        style.configure("TFrame", background=BG)
        style.configure("Card.TFrame", background=CARD)
        style.configure("TLabel", background=BG, foreground=TEXT, font=("Microsoft YaHei UI", 10))
        style.configure("Card.TLabel", background=CARD, foreground=TEXT, font=("Microsoft YaHei UI", 10))
        style.configure("Muted.TLabel", background=CARD, foreground=MUTED, font=("Microsoft YaHei UI", 9))
        style.configure("Title.TLabel", background=BG, foreground=TEXT, font=("Microsoft YaHei UI", 16, "bold"))
        style.configure("Sub.TLabel", background=BG, foreground=MUTED, font=("Microsoft YaHei UI", 9))
        style.configure("Link.TLabel", background=BG, foreground=ACCENT, font=("Microsoft YaHei UI", 9))
        style.configure("TButton", font=("Microsoft YaHei UI", 10), padding=(12, 6))
        style.configure("Accent.TButton", font=("Microsoft YaHei UI", 11, "bold"), padding=(18, 6),
                        background=ACCENT, foreground="white", borderwidth=0)
        style.map("Accent.TButton",
                  background=[("active", "#1d4ed8"), ("disabled", "#93c5fd")],
                  foreground=[("disabled", "#eff6ff")])
        style.configure("TEntry", fieldbackground="white", padding=4)
        style.configure("Horizontal.TProgressbar", background=ACCENT, troughcolor="#e5e7eb", borderwidth=0)

    def _card(self, parent) -> ttk.Frame:
        outer = tk.Frame(parent, bg=BORDER, bd=0, highlightthickness=0)
        inner = ttk.Frame(outer, style="Card.TFrame", padding=16)
        inner.pack(fill="both", expand=True, padx=1, pady=1)
        return outer, inner

    def _build_ui(self) -> None:
        root = self.root

        head = ttk.Frame(root)
        head.pack(fill="x", padx=20, pady=(18, 8))
        ttk.Label(head, text="账单合并工具", style="Title.TLabel").pack(anchor="w")
        ttk.Label(head, text="离线本地运行 · 合并微信 / 支付宝 / 银行账单 · 自动按月拆分 · 不改动原始文件",
                  style="Sub.TLabel").pack(anchor="w", pady=(2, 0))

        # 路径卡片
        outer, card = self._card(root)
        outer.pack(fill="x", padx=20, pady=8)

        row1 = ttk.Frame(card, style="Card.TFrame")
        row1.pack(fill="x")
        ttk.Label(row1, text="账单文件夹", style="Card.TLabel", width=11).pack(side="left")
        self.src_entry = ttk.Entry(row1, textvariable=self.src_var)
        self.src_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        ttk.Button(row1, text="浏览…", command=self.pick_src).pack(side="left")

        ttk.Label(card, text="把微信、支付宝、银行账单放进去即可，支持子文件夹；扫描版 PDF 不支持。",
                  style="Muted.TLabel").pack(anchor="w", padx=(88, 0), pady=(4, 10))

        row2 = ttk.Frame(card, style="Card.TFrame")
        row2.pack(fill="x")
        ttk.Label(row2, text="输出到", style="Card.TLabel", width=11).pack(side="left")
        self.out_entry = ttk.Entry(row2, textvariable=self.out_var)
        self.out_entry.pack(side="left", fill="x", expand=True, padx=(0, 8))
        ttk.Button(row2, text="浏览…", command=self.pick_out).pack(side="left")

        row3 = ttk.Frame(card, style="Card.TFrame")
        row3.pack(fill="x", pady=(10, 0))
        ttk.Label(row3, text="PDF 密码", style="Card.TLabel", width=11).pack(side="left")
        ttk.Entry(row3, textvariable=self.pwd_var, width=24).pack(side="left")
        ttk.Label(row3, text="选填，多个用空格分隔", style="Muted.TLabel").pack(side="left", padx=(8, 0))

        # 操作区
        bar = ttk.Frame(root)
        bar.pack(fill="x", padx=20, pady=(6, 4))
        self.btn_run = ttk.Button(bar, text="开始合并", style="Accent.TButton", command=self.start)
        self.btn_run.pack(side="left")
        ttk.Button(bar, text="打开输出目录", command=self.open_out).pack(side="left", padx=(10, 0))
        ttk.Button(bar, text="使用说明", command=self.show_help).pack(side="left", padx=(10, 0))
        tk.Checkbutton(bar, text="完成后打开文件夹", variable=self.open_after,
                       bg=BG, fg=TEXT, activebackground=BG, activeforeground=TEXT,
                       selectcolor="white", bd=0, highlightthickness=0,
                       font=("Microsoft YaHei UI", 10)).pack(side="right")

        # 进度
        prog = ttk.Frame(root)
        prog.pack(fill="x", padx=20, pady=(4, 6))
        self.pb = ttk.Progressbar(prog, mode="indeterminate", style="Horizontal.TProgressbar")
        self.pb.pack(fill="x")
        self.status = ttk.Label(prog, text="就绪", style="Sub.TLabel")
        self.status.pack(anchor="w", pady=(4, 0))

        # 日志
        outer2, card2 = self._card(root)
        outer2.pack(fill="both", expand=True, padx=20, pady=(4, 8))
        top = ttk.Frame(card2, style="Card.TFrame")
        top.pack(fill="x")
        ttk.Label(top, text="运行日志", style="Card.TLabel",
                  font=("Microsoft YaHei UI", 10, "bold")).pack(side="left")
        ttk.Button(top, text="清空", command=self.clear_log).pack(side="right")

        wrap = tk.Frame(card2, bg=CARD)
        wrap.pack(fill="both", expand=True, pady=(8, 0))
        self.log = tk.Text(wrap, wrap="word", relief="flat", bg="#fbfcfe", fg=TEXT,
                           font=("Consolas", 10), padx=10, pady=8, state="disabled",
                           height=6,
                           highlightthickness=1, highlightbackground="#e5e7eb")
        sb = ttk.Scrollbar(wrap, orient="vertical", command=self.log.yview)
        self.log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.log.pack(side="left", fill="both", expand=True)
        for lv, color in LOG_COLORS.items():
            self.log.tag_configure(lv, foreground=color)
        self.log.tag_configure("head", font=("Consolas", 10, "bold"))

        # 底部
        foot = ttk.Frame(root)
        foot.pack(fill="x", padx=20, pady=(0, 12))
        self.author = ttk.Label(foot, text=f"v{billmerge.VERSION} · 作者 Elio_317 · GitHub",
                                style="Link.TLabel", cursor="hand2")
        self.author.pack(side="left")
        self.author.bind("<Button-1>", lambda _e: self.open_github())
        ttk.Label(foot, text="不联网 · 不上传", style="Sub.TLabel").pack(side="left", padx=(8, 0))
        self.summary = ttk.Label(foot, text="", style="Sub.TLabel")
        self.summary.pack(side="right")

        self.log_write(f"欢迎使用 {APP_TITLE}。选择账单文件夹后点“开始合并”。", "head")
        self.log_write("支持：微信 xlsx、支付宝 csv、建行 xls/pdf、中行 pdf、招行 pdf、建行信用卡 pdf。", "info")

    # ---------------- 日志 ----------------
    def log_write(self, msg: str, level: str = "info") -> None:
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n", level if level in LOG_COLORS else "info")
        self.log.see("end")
        self.log.configure(state="disabled")

    def clear_log(self) -> None:
        self.log.configure(state="normal")
        self.log.delete("1.0", "end")
        self.log.configure(state="disabled")

    # ---------------- 路径 ----------------
    def pick_src(self) -> None:
        d = filedialog.askdirectory(title="选择账单所在文件夹", initialdir=self.src_var.get() or None)
        if d:
            self.src_var.set(os.path.normpath(d))

    def pick_out(self) -> None:
        d = filedialog.askdirectory(title="选择输出文件夹", initialdir=self.out_var.get() or None)
        if d:
            self.out_var.set(os.path.normpath(d))

    def _sync_out_dir(self, force: bool = False) -> None:
        src = self.src_var.get().strip()
        cur = self.out_var.get().strip()
        if not src:
            return
        default_out = os.path.join(src, "合并结果")
        if force or not cur or cur == self._last_default_out:
            self.out_var.set(default_out)
            self._last_default_out = default_out

    def open_out(self) -> None:
        out = self.out_var.get().strip()
        if out and os.path.isdir(out):
            os.startfile(out)
        else:
            messagebox.showinfo("提示", "输出目录还不存在，先运行一次合并。")

    def open_github(self) -> None:
        import webbrowser
        webbrowser.open(billmerge.__github__)

    # ---------------- 运行 ----------------
    def start(self) -> None:
        if self.running:
            return
        src = self.src_var.get().strip()
        out = self.out_var.get().strip()
        if not src or not os.path.isdir(src):
            messagebox.showerror("路径不对", "请选择存在的账单文件夹。")
            return
        if not out:
            out = os.path.join(src, "合并结果")
            self.out_var.set(out)
        try:
            os.makedirs(out, exist_ok=True)
        except Exception as exc:
            messagebox.showerror("输出目录不可用", str(exc))
            return

        existing = [n for n in (billmerge.OUT_WX, billmerge.OUT_ZFB, billmerge.OUT_BIG,
                                billmerge.OUT_ALL, billmerge.OUT_REPORT)
                    if os.path.exists(os.path.join(out, n))]
        if existing and not messagebox.askyesno(
                "输出目录已有结果",
                f"输出目录里已有 {len(existing)} 个上次的合并结果，继续会覆盖它们。\n\n"
                "想保留旧结果的话，请先点“否”，换一个输出目录。\n\n是否继续？",
                default=messagebox.NO):
            self.status.configure(text="已取消")
            return

        pwds = [p for p in self.pwd_var.get().replace(",", " ").split() if p]
        cfg = {"src": src, "out": out, "password": self.pwd_var.get(), "open_after": self.open_after.get()}
        save_config(cfg)

        self.running = True
        self.result = None
        self.btn_run.configure(state="disabled", text="正在合并…")
        self.pb.start(12)
        self.status.configure(text="正在读取账单…")
        self.summary.configure(text="")
        self.clear_log()
        self.t0 = time.time()

        def work() -> None:
            try:
                billmerge.EXTRA_PASSWORDS = pwds
                res = billmerge.build(src, out, log=lambda m, lv: self.q.put(("log", m, lv)))
                self.q.put(("done", res))
            except Exception as exc:
                self.q.put(("fatal", f"{exc}\n{traceback.format_exc()}"))

        threading.Thread(target=work, daemon=True).start()
        self.root.after(60, self._poll)

    def _poll(self) -> None:
        try:
            while True:
                item = self.q.get_nowait()
                if item[0] == "log":
                    self.log_write(item[1], item[2])
                elif item[0] == "done":
                    self._finish(item[1])
                    return
                elif item[0] == "fatal":
                    self._failed(item[1])
                    return
        except queue.Empty:
            pass
        self.root.after(60, self._poll)

    def _reset_buttons(self) -> None:
        self.running = False
        self.pb.stop()
        self.btn_run.configure(state="normal", text="开始合并")

    def _failed(self, err: str) -> None:
        self._reset_buttons()
        self.status.configure(text="运行失败")
        self.log_write("运行失败：" + err.splitlines()[0], "err")
        messagebox.showerror("运行失败", err.splitlines()[0])

    def _finish(self, res) -> None:
        self._reset_buttons()
        self.result = res
        elapsed = time.time() - self.t0
        counts = res.counts
        text = (f"微信 {counts.get('微信', 0)} 笔 · 支付宝 {counts.get('支付宝', 0)} 笔 · "
                f"银行 {counts.get('银行', 0)} 笔 · 合计 {counts.get('合计', 0)} 笔 · "
                f"{counts.get('按月', 0)} 个月")
        self.summary.configure(text=text)
        self.status.configure(text=f"完成，用时 {elapsed:.1f} 秒")

        if res.errors:
            self.log_write(f"有 {len(res.errors)} 个错误，详见上方日志与合并报告。", "err")
            messagebox.showwarning("合并完成，但有错误",
                                   text + f"\n\n错误 {len(res.errors)} 个，警告 {len(res.warnings)} 个。\n"
                                          "请查看日志和“合并报告.txt”。")
        elif res.warnings:
            messagebox.showwarning("合并完成，有警告",
                                   text + f"\n\n警告 {len(res.warnings)} 条：\n"
                                          + "\n".join(res.warnings[:5])
                                          + ("\n…" if len(res.warnings) > 5 else ""))
        else:
            messagebox.showinfo("合并完成", text + f"\n\n输出目录：\n{res.out_dir}")

        if self.open_after.get():
            try:
                os.startfile(res.out_dir)
            except Exception:
                pass

    # ---------------- 帮助 ----------------
    def show_help(self) -> None:
        win = tk.Toplevel(self.root)
        win.title("使用说明")
        win.configure(bg="white")
        win.geometry("640x560")
        win.transient(self.root)

        text = tk.Text(win, wrap="word", relief="flat", padx=18, pady=14,
                       font=("Microsoft YaHei UI", 10), bg="white", fg=TEXT)
        sb = ttk.Scrollbar(win, orient="vertical", command=text.yview)
        text.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        text.pack(fill="both", expand=True)

        content = """【它能做什么】
把同一文件夹（含子文件夹）里的微信、支付宝、银行账单合并成一套统一表格，并按月拆分。
全程在本机运行，不联网、不上传，原始账单文件只读不写。

【支持的账单】
· 微信支付账单       导出 xlsx
· 支付宝交易明细     导出 csv
· 建设银行数字人民币  xls 或 pdf
· 建设银行活期账户    xls 或 pdf
· 建设银行信用卡      pdf
· 中国银行借记卡      pdf（加密/未加密都行）
· 招商银行交易流水    pdf

【怎么用】
1. 点“浏览…”选择账单文件夹（新账单直接放进去即可，文件名不用改）。
2. 输出目录默认是“账单文件夹\\合并结果”。
3. 点“开始合并”，完成后打开输出目录。

【输出什么】
· 微信支付账单流水文件(全部时间合并).xlsx
· 支付宝交易明细(全部时间合并).csv
· 微信支付宝合并账单(全部时间).xlsx
· 微信支付宝银行合并账单(全部时间).xlsx
· 按月账单\\YYYY-MM.xlsx（每月一个文件）
· 合并报告.txt（笔数、校验结果、警告）

【自动校验】
· 微信/支付宝：笔数、收支分类合计
· 建行：解析合计与账单表头“总支出/总收入”比对
· 中行：逐页核对借方/贷方发生数
· 汇总：三平台合计、按月合计、字段完整性
任何一项对不上都会在日志和报告里标出警告。

【做不到的（明确边界）】
· 扫描件/图片型 PDF：没有文字层，无法解析，需要 OCR，本工具不支持。
· 银行新增的、没见过的排版：会提示“无法识别/解析出 0 条”，不会瞎猜。
· 加密 PDF 且不知道密码：在“PDF 密码”里填，或把文件改名成 密码XXXXXX.pdf，
  或在账单目录放一个 密码.txt（每行一个密码）。
· 同一笔钱在支付宝和银行卡各记一次，是两本账各自的真实记录，工具不会跨平台去重。
  算“消费总额”时建议只用微信+支付宝的支出；银行流水用来核对资金进出。

【注意】
· 微信/支付宝的导出文件请保持官方原样，不要用 Excel 另存（会破坏格式）。
· 银行账单请确认是“交易明细”，不是对账单/汇总单。

【关于】
作者 Elio_317 · https://github.com/Elio_317
开发辅助 DeepSeek（大肥鱼flash）
如果这个工具帮到了你，欢迎去 GitHub 点个 Star。
"""
        text.insert("1.0", content)
        text.configure(state="disabled")
        ttk.Button(win, text="知道了", command=win.destroy).pack(pady=10)


def main() -> int:
    try:
        from ctypes import windll
        windll.shcore.SetProcessDpiAwareness(1)
    except Exception:
        pass
    root = tk.Tk()
    App(root)
    root.mainloop()
    return 0


if __name__ == "__main__":
    sys.exit(main())

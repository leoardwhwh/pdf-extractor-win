#!/usr/bin/env python3
# -*- coding: utf-8 -*-
"""工伤认定卷宗提取工具 - GUI 入口（Windows 拖拽 zip -> 并发提取 -> Excel）。

用法:
    双击 exe / python app.py          打开窗口，把 zip 拖进去
    python app.py xxx.zip             打开窗口并自动开始处理
    python app.py --cli xxx.zip       无界面模式（调试 / CI 冒烟）
"""
import argparse
import importlib
import multiprocessing
import os
import queue
import subprocess
import sys
import threading
from pathlib import Path

import extract
import pipeline

IS_WIN = sys.platform == "win32"

# windnd 只在 Windows 可用；其他平台降级为"选择文件"按钮，方便 Mac 上做界面冒烟
windnd = None
if IS_WIN:
    try:
        import windnd
    except ImportError:
        pass

import tkinter as tk
from tkinter import filedialog, messagebox, ttk

APP_TITLE = "工伤认定卷宗提取工具"


def open_path(path):
    """用系统默认方式打开文件 / 文件夹。"""
    path = str(path)
    if IS_WIN:
        os.startfile(path)  # noqa: S606
    elif sys.platform == "darwin":
        subprocess.Popen(["open", path])
    else:
        subprocess.Popen(["xdg-open", path])


def decode_drop(b):
    """windnd 回调给的是按系统 ANSI 编码的 bytes，中文 Windows 是 gbk。"""
    if not isinstance(b, bytes):
        return str(b)
    for enc in ("utf-8", "mbcs", "gbk"):
        try:
            return b.decode(enc)
        except (UnicodeDecodeError, LookupError):
            continue
    return b.decode("utf-8", "replace")


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(APP_TITLE)
        self.geometry("800x620")
        self.minsize(720, 560)

        self.q = queue.Queue()
        self.running = False
        self.result = None
        self.input_path = None
        self.partial = {}      # 文件名 -> 完成度 0~1（页级进展合成）
        self.total_files = 0

        self._build_ui()
        self._refresh_vl_label()
        self.after(100, self._poll)
        self.protocol("WM_DELETE_WINDOW", self._on_close)

    # ---------------- 界面 ----------------
    def _build_ui(self):
        pad = {"padx": 10, "pady": 4}

        # 拖拽区
        drop = tk.LabelFrame(self, text="输入")
        drop.pack(fill="x", **pad)
        self.drop_label = tk.Label(
            drop, height=4, relief="groove", bg="#EAF3FB", fg="#1F4E79",
            font=("Microsoft YaHei UI", 12),
            text="把 zip 压缩包 / PDF / 文件夹拖到这里\n（也可拖到本程序图标上）")
        self.drop_label.pack(fill="x", padx=8, pady=8)
        bar = tk.Frame(drop)
        bar.pack(fill="x", padx=8, pady=(0, 8))
        ttk.Button(bar, text="选择文件…", command=self._choose_file).pack(side="left")
        self.input_label = ttk.Label(bar, text="未选择输入", foreground="#666")
        self.input_label.pack(side="left", padx=10)
        if windnd:
            windnd.hook_dropfiles(self.drop_label, func=self._on_drop)
            windnd.hook_dropfiles(self, func=self._on_drop)
        else:
            self.drop_label.config(text="当前平台不支持拖拽，请点下方“选择文件…”\n（Windows 版支持直接拖入 zip）")

        # 参数区
        opt = tk.LabelFrame(self, text="参数")
        opt.pack(fill="x", **pad)
        row1 = tk.Frame(opt)
        row1.pack(fill="x", padx=8, pady=4)
        ttk.Label(row1, text="并发数").pack(side="left")
        self.workers_var = tk.IntVar(value=min(8, os.cpu_count() or 4))
        ttk.Spinbox(row1, from_=1, to=32, width=4, textvariable=self.workers_var).pack(side="left", padx=(4, 16))
        ttk.Label(row1, text="每份最多 OCR 页数").pack(side="left")
        self.pages_var = tk.IntVar(value=10)
        ttk.Spinbox(row1, from_=1, to=50, width=4, textvariable=self.pages_var).pack(side="left", padx=(4, 16))
        ttk.Label(row1, text="DPI").pack(side="left")
        self.dpi_var = tk.IntVar(value=200)
        ttk.Spinbox(row1, from_=100, to=400, increment=50, width=5, textvariable=self.dpi_var).pack(side="left", padx=4)
        ttk.Button(row1, text="模型设置…", command=self._settings).pack(side="right")
        row2 = tk.Frame(opt)
        row2.pack(fill="x", padx=8, pady=(0, 6))
        ttk.Label(row2, text="输出目录").pack(side="left")
        self.out_var = tk.StringVar(value="（默认：压缩包所在目录）")
        ttk.Entry(row2, textvariable=self.out_var).pack(side="left", fill="x", expand=True, padx=6)
        ttk.Button(row2, text="浏览…", command=self._choose_out).pack(side="left")
        self.vl_label = ttk.Label(opt, text="", foreground="#666")
        self.vl_label.pack(anchor="w", padx=8, pady=(0, 6))

        # 进度区
        prog = tk.LabelFrame(self, text="进度")
        prog.pack(fill="x", **pad)
        self.bar = ttk.Progressbar(prog, maximum=100)
        self.bar.pack(fill="x", padx=8, pady=(8, 2))
        self.status = ttk.Label(prog, text="就绪")
        self.status.pack(anchor="w", padx=8, pady=(0, 8))

        # 日志区
        logf = tk.LabelFrame(self, text="日志")
        logf.pack(fill="both", expand=True, **pad)
        self.log = tk.Text(logf, height=10, state="disabled", wrap="word",
                           font=("Consolas", 9))
        sb = ttk.Scrollbar(logf, command=self.log.yview)
        self.log.configure(yscrollcommand=sb.set)
        sb.pack(side="right", fill="y")
        self.log.pack(fill="both", expand=True, padx=(8, 0), pady=8)

        # 底部按钮
        btn = tk.Frame(self)
        btn.pack(fill="x", **pad)
        self.start_btn = ttk.Button(btn, text="开始处理", command=self._start_clicked)
        self.start_btn.pack(side="left")
        self.excel_btn = ttk.Button(btn, text="打开 Excel", state="disabled",
                                    command=lambda: self.result and open_path(self.result["excel"]))
        self.excel_btn.pack(side="left", padx=8)
        self.dir_btn = ttk.Button(btn, text="打开输出目录", state="disabled",
                                  command=lambda: self.result and open_path(self.result["out_dir"]))
        self.dir_btn.pack(side="left")

    def _log(self, msg):
        self.log.configure(state="normal")
        self.log.insert("end", str(msg) + "\n")
        self.log.see("end")
        self.log.configure(state="disabled")

    def _refresh_vl_label(self):
        if extract.VL_KEY:
            self.vl_label.config(text="手写电话模型精读：已配置 key（%s），本地认不全时自动精读" % extract.VL_MODEL)
        else:
            self.vl_label.config(text="手写电话模型精读：未配置 key（点“模型设置…”填写，可选）")

    # ---------------- 输入 ----------------
    def _on_drop(self, files):
        paths = [decode_drop(f) for f in files]
        pick = None
        for p in paths:
            q = Path(p)
            if q.suffix.lower() in (".zip", ".pdf") or q.is_dir():
                pick = q
                break
        if pick is None:
            messagebox.showwarning(APP_TITLE, "拖入的内容里没有 zip / PDF / 文件夹")
            return
        if len(paths) > 1:
            self._log("拖入了 %d 项，只处理第一个有效输入：%s" % (len(paths), pick))
        self.start(str(pick))

    def _choose_file(self):
        p = filedialog.askopenfilename(
            title="选择压缩包或 PDF",
            filetypes=[("压缩包 / PDF", "*.zip *.pdf"), ("所有文件", "*.*")])
        if not p:
            d = filedialog.askdirectory(title="或选择包含 PDF 的文件夹（取消则不处理）")
            p = d or ""
        if p:
            self.start(p)

    def _choose_out(self):
        d = filedialog.askdirectory(title="选择输出目录")
        if d:
            self.out_var.set(d)

    def _start_clicked(self):
        if self.input_path:
            self.start(self.input_path)
        else:
            self._choose_file()

    # ---------------- 运行 ----------------
    def start(self, input_path):
        if self.running:
            messagebox.showinfo(APP_TITLE, "正在处理中，请等当前任务完成")
            return
        p = Path(input_path)
        if not p.exists():
            messagebox.showerror(APP_TITLE, "输入不存在：%s" % p)
            return
        self.input_path = str(p)
        self.input_label.config(text=str(p))
        out = self.out_var.get().strip()
        out_dir = None if out.startswith("（默认") or not out else out
        try:
            workers, pages, dpi = self.workers_var.get(), self.pages_var.get(), self.dpi_var.get()
        except tk.TclError:
            messagebox.showerror(APP_TITLE, "并发数 / 页数 / DPI 必须是整数")
            return

        self.running = True
        self.result = None
        self.partial = {}
        self.total_files = 0
        # 总数未知前先跑马灯，收到 total 事件后切回确定性进度
        self.bar.config(mode="indeterminate", value=0)
        self.bar.start(12)
        self.status.config(text="准备中…")
        self.excel_btn.config(state="disabled")
        self.dir_btn.config(state="disabled")
        self.start_btn.config(state="disabled")
        self._log("=" * 50)
        self._log("输入: %s" % p)
        threading.Thread(target=self._work,
                         args=(str(p), out_dir, workers, pages, dpi), daemon=True).start()

    def _work(self, path, out_dir, workers, pages, dpi):
        try:
            res = pipeline.run(
                path, out_dir, workers, pages, dpi, vl="auto",
                progress=lambda d, t, r: self.q.put(("progress", d, t, r)),
                log=lambda s: self.q.put(("log", s)),
                detail=lambda name, stage, d, t: self.q.put(("detail", name, stage, d, t)))
            self.q.put(("done", res))
        except Exception as exc:
            self.q.put(("error", "%s: %s" % (type(exc).__name__, exc)))

    # 各阶段占整份文件的权重：渲染 8% + OCR 87% + 解析/精读 5%
    _STAGE_W = {"render": (0.0, 0.08), "ocr": (0.08, 0.87), "parse": (0.95, 0.0)}
    _STAGE_CN = {"render": "渲染页面", "ocr": "OCR 识别", "parse": "解析/模型精读"}

    def _update_bar(self):
        if self.total_files:
            self.bar.config(value=sum(self.partial.values()))

    def _handle_detail(self, name, stage, d, t):
        if stage == "total":
            self.total_files = t
            self.bar.stop()
            self.bar.config(mode="determinate", maximum=t, value=0)
            return
        base, span = self._STAGE_W.get(stage, (0.0, 0.0))
        frac = base + span * (d / max(t, 1))
        self.partial[name] = max(self.partial.get(name, 0.0), frac)
        self._update_bar()
        done = sum(1 for v in self.partial.values() if v >= 1.0)
        self.status.config(text="已完成 %d/%d ｜ %s：%s %d/%d"
                           % (done, self.total_files, name,
                              self._STAGE_CN.get(stage, stage), d, t))

    def _poll(self):
        try:
            while True:
                kind, *payload = self.q.get_nowait()
                if kind == "log":
                    self._log(payload[0])
                elif kind == "detail":
                    self._handle_detail(*payload)
                elif kind == "progress":
                    done, total, row = payload
                    self.total_files = total
                    self.partial[row.get("文件名", "")] = 1.0
                    self.bar.stop()
                    self.bar.config(mode="determinate", maximum=total)
                    self._update_bar()
                    self.status.config(text="已完成 %d / %d：%s（%s）"
                                       % (done, total, row.get("文件名", ""), row.get("质量", "")))
                    self._log("[%d/%d] %s | %s | %s"
                              % (done, total, row.get("姓名") or "-",
                                 row.get("质量", ""), row.get("文件名", "")))
                elif kind == "done":
                    self.result = payload[0]
                    self.running = False
                    self.start_btn.config(state="normal")
                    self.excel_btn.config(state="normal")
                    self.dir_btn.config(state="normal")
                    self.bar.stop()
                    self.bar.config(mode="determinate", maximum=self.result["total"],
                                    value=self.result["total"])
                    self.status.config(text="完成：共 %d 份，正常 %d，需人工复核 %d"
                                       % (self.result["total"], self.result["ok"], self.result["bad"]))
                    self._log("Excel -> %s" % self.result["excel"])
                    messagebox.showinfo(APP_TITLE, "处理完成！\n共 %d 份，正常 %d，需人工复核 %d\n\n%s"
                                        % (self.result["total"], self.result["ok"],
                                           self.result["bad"], self.result["excel"]))
                elif kind == "error":
                    self.running = False
                    self.start_btn.config(state="normal")
                    self.bar.stop()
                    self.bar.config(mode="determinate", value=0)
                    self.status.config(text="处理失败")
                    self._log("[错误] %s" % payload[0])
                    messagebox.showerror(APP_TITLE, "处理失败：\n%s" % payload[0])
        except queue.Empty:
            pass
        self.after(100, self._poll)

    # ---------------- 模型设置 ----------------
    def _settings(self):
        win = tk.Toplevel(self)
        win.title("模型设置（手写电话精读，可选）")
        win.geometry("560x230")
        win.transient(self)
        win.grab_set()
        conf = extract._read_vl_conf()
        vars_ = {}
        rows = [
            ("VL_KEY", "API Key", conf.get("VL_KEY", "")),
            ("VL_MODEL", "模型", conf.get("VL_MODEL", "") or extract.VL_MODEL),
            ("VL_URL", "接口地址", conf.get("VL_URL", "") or extract.VL_URL),
        ]
        for i, (key, label, val) in enumerate(rows):
            ttk.Label(win, text=label).grid(row=i, column=0, sticky="e", padx=8, pady=8)
            v = tk.StringVar(value=val)
            ttk.Entry(win, textvariable=v, width=60,
                      show="*" if key == "VL_KEY" else "").grid(row=i, column=1, padx=8, pady=8)
            vars_[key] = v
        ttk.Label(win, text="保存在程序目录 vl.env；留空 Key 即关闭模型精读。\nKey 只存在本机，不会上传。",
                  foreground="#666").grid(row=3, column=0, columnspan=2, sticky="w", padx=8)

        def save():
            lines = ["# 手写电话识别用的视觉模型配置（含 key，不要提交仓库）"]
            lines += ["%s=%s" % (k, v.get().strip()) for k, v in vars_.items()]
            try:
                (extract.APP_DIR / "vl.env").write_text("\n".join(lines) + "\n", encoding="utf-8")
            except OSError as exc:
                messagebox.showerror(APP_TITLE, "保存失败：%s" % exc, parent=win)
                return
            importlib.reload(extract)  # 让本进程立即读到新配置；子进程 spawn 时也会重读
            self._refresh_vl_label()
            self._log("模型设置已保存 -> %s" % (extract.APP_DIR / "vl.env"))
            win.destroy()

        ttk.Button(win, text="保存", command=save).grid(row=4, column=1, sticky="e", padx=8, pady=8)

    def _on_close(self):
        if self.running and not messagebox.askyesno(APP_TITLE, "正在处理中，确定退出吗？"):
            return
        self.destroy()


# ---------------- 无界面模式 ----------------
def cli_main(argv):
    ap = argparse.ArgumentParser(prog="app.py --cli")
    ap.add_argument("--cli", required=True, help="zip / pdf / 文件夹")
    ap.add_argument("-o", "--output", help="输出目录，默认输入所在目录")
    ap.add_argument("-w", "--workers", type=int)
    ap.add_argument("--pages", type=int, default=10)
    ap.add_argument("--dpi", type=int, default=200)
    ap.add_argument("--vl", choices=["auto", "on", "off"], default="auto")
    args = ap.parse_args(argv)

    def prog(d, t, r):
        print("[%d/%d] %s | %s | %s" % (d, t, r.get("姓名") or "-",
                                        r.get("质量", ""), r.get("文件名", "")), flush=True)

    res = pipeline.run(args.cli, args.output, args.workers, args.pages, args.dpi,
                       args.vl, progress=prog)
    print("完成 -> %s  正常 %d / %d" % (res["excel"], res["ok"], res["total"]))
    return 0


def main():
    if len(sys.argv) > 1 and sys.argv[1] == "--cli":
        sys.exit(cli_main(sys.argv[1:]))
    app = App()
    # 拖到 exe 图标上：资源管理器把文件路径作为命令行参数传进来
    if len(sys.argv) > 1:
        p = Path(sys.argv[1])
        if p.exists():
            app.after(300, lambda: app.start(str(p)))
    app.mainloop()


if __name__ == "__main__":
    # Windows spawn / PyInstaller 子进程会重新执行本入口，必须先拦截
    multiprocessing.freeze_support()
    main()
"""金蝶KIS凭证生成应用 —— 窗口程序入口。"""
import json
import os
import sys
import tkinter as tk
from datetime import datetime
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from common import ERROR, HINT, fmt_money
from dbf_writer import voucher_records, write_dbf
from invoice_loader import load_invoices
from report import export_issues
from setup_loader import load_setup
from voucher_builder import build_receivable

VERSION = "V1.3"
APP_NAME = "金蝶KIS凭证生成应用"
SETTINGS_FILE = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")),
                             "KisVoucher", "settings.json")
XLSX_TYPES = [("Excel 文件", "*.xlsx"), ("所有文件", "*.*")]

OK_COLOR, ERR_COLOR, HINT_COLOR, GREY = "#1a7f37", "#cf222e", "#9a6700", "#57606a"


def load_settings():
    try:
        with open(SETTINGS_FILE, encoding="utf-8") as f:
            return json.load(f)
    except (OSError, ValueError):
        return {}


def save_settings(s):
    try:
        os.makedirs(os.path.dirname(SETTINGS_FILE), exist_ok=True)
        with open(SETTINGS_FILE, "w", encoding="utf-8") as f:
            json.dump(s, f, ensure_ascii=False, indent=2)
    except OSError:
        pass  # 记不住路径不影响使用


def open_path(path):
    os.startfile(path)  # Windows：用默认程序（Excel / 资源管理器）打开


class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP_NAME}  {VERSION}")
        self.geometry("960x720")
        self.minsize(820, 600)
        self.option_add("*Font", ("Microsoft YaHei UI", 10))

        self.settings = load_settings()
        self.setup = None
        self.loaded = None
        self.vouchers = None
        self.exported = None
        self.issues = {1: [], 2: [], 3: [], 4: []}

        self.setup_var = tk.StringVar(value=self.settings.get("setup_path", ""))
        self.source_var = tk.StringVar()
        self.export_var = tk.StringVar(value=self.settings.get("export_dir", ""))
        self.start_var = tk.StringVar(value="1")
        self.start_var.trace_add("write", lambda *_: self._invalidate(3))

        self._build()
        self._refresh()
        self.log(f"{APP_NAME} {VERSION} 已启动。", GREY)
        if self.setup_var.get() and os.path.exists(self.setup_var.get()):
            self.after(200, self.test_setup)

    # ------------------------------------------------------------ 界面
    def _build(self):
        root = ttk.Frame(self, padding=12)
        root.pack(fill="both", expand=True)
        root.columnconfigure(0, weight=1)
        root.rowconfigure(5, weight=1)

        head = ttk.Frame(root)
        head.grid(row=0, column=0, sticky="ew", pady=(0, 8))
        ttk.Label(head, text=APP_NAME, font=("Microsoft YaHei UI", 14, "bold")).pack(side="left")
        ttk.Label(head, text=VERSION, foreground=GREY).pack(side="left", padx=12)

        # 1 基础设置
        f1 = self._step(root, 1, "1  基础设置")
        ttk.Label(f1, text="基础设置文件").grid(row=0, column=0, sticky="w")
        ttk.Entry(f1, textvariable=self.setup_var, state="readonly").grid(row=0, column=1, sticky="ew", padx=6)
        bf = ttk.Frame(f1)
        bf.grid(row=0, column=2, sticky="e")
        ttk.Button(bf, text="浏览", command=self.browse_setup).pack(side="left", padx=2)
        self.btn_edit = ttk.Button(bf, text="修改", command=self.edit_setup)
        self.btn_edit.pack(side="left", padx=2)
        self.btn_retest = ttk.Button(bf, text="重新测试", command=self.test_setup)
        self.btn_retest.pack(side="left", padx=2)
        self.st1 = ttk.Label(f1, text="未测试", foreground=GREY)
        self.st1.grid(row=1, column=1, columnspan=2, sticky="w", padx=6, pady=(4, 0))
        self.params_lbl = ttk.Label(f1, text="", foreground=GREY)
        self.params_lbl.grid(row=2, column=1, columnspan=2, sticky="w", padx=6)
        sf = ttk.Frame(f1)
        sf.grid(row=3, column=1, sticky="w", padx=6, pady=(4, 0))
        ttk.Label(sf, text="起始凭证号").pack(side="left")
        self.spin_start = ttk.Spinbox(sf, from_=1, to=99999, width=8, textvariable=self.start_var)
        self.spin_start.pack(side="left", padx=6)
        ttk.Label(sf, text="（金蝶本月已有凭证时，填已有最大号 + 1）", foreground=GREY).pack(side="left")

        # 2 源数据
        f2 = self._step(root, 2, "2  选择源数据（发票汇总）")
        ttk.Label(f2, text="发票汇总文件").grid(row=0, column=0, sticky="w")
        ttk.Entry(f2, textvariable=self.source_var, state="readonly").grid(row=0, column=1, sticky="ew", padx=6)
        bf = ttk.Frame(f2)
        bf.grid(row=0, column=2, sticky="e")
        self.btn_src = ttk.Button(bf, text="浏览", command=self.browse_source)
        self.btn_src.pack(side="left", padx=2)
        self.btn_reload = ttk.Button(bf, text="重新读取", command=self.load_source)
        self.btn_reload.pack(side="left", padx=2)
        self.st2 = ttk.Label(f2, text="请先通过第 1 步", foreground=GREY)
        self.st2.grid(row=1, column=1, columnspan=2, sticky="w", padx=6, pady=(4, 0))

        # 3 生成凭证
        f3 = self._step(root, 3, "3  生成凭证")
        self.st3 = ttk.Label(f3, text="", foreground=GREY)
        self.st3.grid(row=0, column=1, sticky="w", padx=6)
        self.btn_gen = ttk.Button(f3, text="生成凭证", command=self.generate)
        self.btn_gen.grid(row=0, column=2, sticky="e")

        # 4 导出
        f4 = self._step(root, 4, "4  导出凭证")
        ttk.Label(f4, text="导出文件夹").grid(row=0, column=0, sticky="w")
        ttk.Entry(f4, textvariable=self.export_var, state="readonly").grid(row=0, column=1, sticky="ew", padx=6)
        bf = ttk.Frame(f4)
        bf.grid(row=0, column=2, sticky="e")
        ttk.Button(bf, text="浏览", command=self.browse_export).pack(side="left", padx=2)
        self.btn_export = ttk.Button(bf, text="导出", command=self.export)
        self.btn_export.pack(side="left", padx=2)
        self.btn_open = ttk.Button(bf, text="打开文件夹", command=self.open_export_dir)
        self.btn_open.pack(side="left", padx=2)
        self.st4 = ttk.Label(f4, text="", foreground=GREY, wraplength=780)
        self.st4.grid(row=1, column=1, columnspan=2, sticky="w", padx=6, pady=(4, 0))

        # 信息区
        info = ttk.LabelFrame(root, text="信息", padding=6)
        info.grid(row=5, column=0, sticky="nsew", pady=(8, 0))
        info.columnconfigure(0, weight=1)
        info.rowconfigure(0, weight=1)
        self.text = ScrolledText(info, height=12, wrap="word", state="disabled",
                                 font=("Microsoft YaHei UI", 9))
        self.text.grid(row=0, column=0, columnspan=3, sticky="nsew")
        for tag, color in ((ERROR, ERR_COLOR), (HINT, HINT_COLOR), ("ok", OK_COLOR), ("grey", GREY)):
            self.text.tag_configure(tag, foreground=color)
        bf = ttk.Frame(info)
        bf.grid(row=1, column=0, columnspan=3, sticky="e", pady=(6, 0))
        self.btn_issues = ttk.Button(bf, text="导出错误清单", command=self.export_issue_list)
        self.btn_issues.pack(side="left", padx=2)
        ttk.Button(bf, text="清除（重新开始）", command=self.reset).pack(side="left", padx=2)

    def _step(self, root, n, title):
        f = ttk.LabelFrame(root, text=title, padding=8)
        f.grid(row=n, column=0, sticky="ew", pady=4)
        f.columnconfigure(1, weight=1)
        return f

    # ------------------------------------------------------------ 状态
    def _refresh(self):
        def en(btn, ok):
            btn.state(["!disabled"] if ok else ["disabled"])
        has_setup_file = bool(self.setup_var.get())
        en(self.btn_edit, has_setup_file)
        en(self.btn_retest, has_setup_file)
        en(self.btn_src, self.setup is not None)
        en(self.btn_reload, self.setup is not None and bool(self.source_var.get()))
        en(self.btn_gen, self.loaded is not None)
        en(self.btn_export, self.vouchers is not None)
        en(self.btn_open, bool(self.export_var.get()))
        en(self.btn_issues, any(self.issues.values()))

    def _status(self, lbl, text, color):
        lbl.configure(text=text, foreground=color)

    def _invalidate(self, from_step):
        """前面的步骤变了，后面的结果作废。"""
        if from_step <= 2:
            self.loaded = None
            self._status(self.st2, "请重新读取源数据" if self.source_var.get() else "", GREY)
        if from_step <= 3:
            if self.vouchers is not None:
                self.log("起始凭证号或数据有变化，请重新生成凭证。", HINT)
            self.vouchers = None
            self._status(self.st3, "", GREY)
        if from_step <= 4:
            self.exported = None
            self._status(self.st4, "", GREY)
        for s in range(max(from_step, 1), 5):
            self.issues[s] = []
        if hasattr(self, "btn_gen"):
            self._refresh()

    def log(self, msg, tag=None):
        self.text.configure(state="normal")
        self.text.insert("end", msg + "\n", tag or ())
        self.text.see("end")
        self.text.configure(state="disabled")

    def _log_issues(self, issues, limit=200):
        for i in issues[:limit]:
            self.log("  " + i.text(), i.level)
        if len(issues) > limit:
            self.log(f"  ……共 {len(issues)} 条，其余请点“导出错误清单”查看", GREY)

    def _section(self, title):
        self.log(f"\n—— {datetime.now():%H:%M:%S} {title} ——", "grey")

    def _busy(self, on):
        self.configure(cursor="watch" if on else "")
        self.update_idletasks()

    # ------------------------------------------------------------ 第 1 步
    def browse_setup(self):
        p = filedialog.askopenfilename(title="选择基础设置文件", filetypes=XLSX_TYPES,
                                       initialdir=os.path.dirname(self.setup_var.get()) or None)
        if p:
            self.setup_var.set(os.path.normpath(p))
            self.settings["setup_path"] = self.setup_var.get()
            save_settings(self.settings)
            self.test_setup()

    def edit_setup(self):
        try:
            open_path(self.setup_var.get())
        except OSError as e:
            messagebox.showerror(APP_NAME, f"无法打开文件：{e}")
            return
        self.log("已用 Excel 打开基础设置。修改后请【保存并关闭 Excel】，再点“重新测试”。", HINT)

    def test_setup(self):
        self._section("测试基础设置")
        self.setup = None
        self._invalidate(1)
        self._busy(True)
        try:
            setup, issues = load_setup(self.setup_var.get())
        finally:
            self._busy(False)
        self.issues[1] = issues
        self._log_issues(issues)
        if setup is None:
            n = sum(1 for i in issues if i.level == ERROR)
            self._status(self.st1, f"✘ 测试未通过：{n} 个错误（见下方信息区）", ERR_COLOR)
            self.params_lbl.configure(text="")
            self._status(self.st2, "请先通过第 1 步", GREY)
        else:
            self.setup = setup
            p = setup.params
            self._status(self.st1, f"✔ 测试通过（往来单位 {setup.customer_count} 条）", OK_COLOR)
            self.params_lbl.configure(text=(
                f"凭证字：{p['凭证字']}    制单人：{p['制单人']}    往来核算：{p['往来核算类别']}\n"
                f"应收：{setup.account_label('应收科目')}    收入：{setup.account_label('收入科目')}    "
                f"销项税：{setup.account_label('销项税科目')}"))
            self.log("✔ 基础设置测试通过。", "ok")
            if self.source_var.get():
                self.load_source()   # 设置变了，重新匹配客户
            else:
                self._status(self.st2, "请选择发票汇总文件", GREY)
        self._refresh()

    # ------------------------------------------------------------ 第 2 步
    def browse_source(self):
        p = filedialog.askopenfilename(title="选择发票汇总文件", filetypes=XLSX_TYPES,
                                       initialdir=self.settings.get("source_dir") or None)
        if p:
            self.source_var.set(os.path.normpath(p))
            self.settings["source_dir"] = os.path.dirname(self.source_var.get())
            save_settings(self.settings)
            self.load_source()

    def load_source(self):
        if self.setup is None:
            return
        self._section(f"读取源数据：{os.path.basename(self.source_var.get())}")
        self._invalidate(2)
        self._busy(True)
        try:
            res, issues = load_invoices(self.source_var.get(), self.setup)
        finally:
            self._busy(False)
        self.issues[2] = issues
        self._log_issues(issues)
        if res is None:
            n = sum(1 for i in issues if i.level == ERROR)
            self._status(self.st2, f"✘ 数据有 {n} 个错误，未能通过校验（见下方信息区）", ERR_COLOR)
        else:
            self.loaded = res
            _, _, total = res.sums()
            y, m = res.period
            text = (f"✔ 共 {res.total_rows} 行｜有效 {len(res.invoices)}｜跳过红冲 {len(res.skipped)}"
                    f"｜期间 {y}-{m:02d}｜价税合计 {fmt_money(total)}")
            self._status(self.st2, text, OK_COLOR)
            self.log(text, "ok")
            self._status(self.st3, "可以生成凭证", GREY)
        self._refresh()

    # ------------------------------------------------------------ 第 3 步
    def _start_no(self):
        try:
            n = int(self.start_var.get().strip())
            if n >= 1:
                return n
        except ValueError:
            pass
        return None

    def generate(self):
        start = self._start_no()
        if start is None:
            messagebox.showwarning(APP_NAME, "起始凭证号必须是大于 0 的整数。")
            return
        self._section("生成凭证")
        self.issues[3] = []
        vouchers, issues = build_receivable(self.loaded.invoices, self.setup, start)
        self.issues[3] = issues
        self._log_issues(issues)
        if vouchers is None:
            self._status(self.st3, "✘ 生成失败（见下方信息区）", ERR_COLOR)
            self.vouchers = None
        else:
            debit = sum(v.debit() for v in vouchers)
            credit = sum(v.credit() for v in vouchers)
            _, _, total = self.loaded.sums()
            lines = sum(len(v.entries) for v in vouchers)
            if debit == credit == total:
                self.vouchers = vouchers
                last = vouchers[-1].number if vouchers else start
                text = (f"✔ 共 {len(vouchers)} 张凭证（{start}～{last} 号，{lines} 条分录），"
                        f"借 = 贷 = 发票价税合计 = {fmt_money(total)}")
                self._status(self.st3, text, OK_COLOR)
                self.log(text, "ok")
            else:
                self.vouchers = None
                text = f"✘ 对账不符：借 {fmt_money(debit)}，贷 {fmt_money(credit)}，发票价税合计 {fmt_money(total)}"
                self._status(self.st3, text, ERR_COLOR)
                self.log(text, ERROR)
        self.exported = None
        self._status(self.st4, "", GREY)
        self._refresh()

    # ------------------------------------------------------------ 第 4 步
    def browse_export(self):
        p = filedialog.askdirectory(title="选择导出文件夹", initialdir=self.export_var.get() or None)
        if p:
            self.export_var.set(os.path.normpath(p))
            self.settings["export_dir"] = self.export_var.get()
            save_settings(self.settings)
            self._refresh()

    def export(self):
        folder = self.export_var.get()
        if not folder:
            self.browse_export()
            folder = self.export_var.get()
            if not folder:
                return
        if not os.path.isdir(folder):
            messagebox.showerror(APP_NAME, f"导出文件夹不存在：{folder}")
            return
        # 金蝶用 Jet 引擎读 DBF，文件名就是表名：最多 8 个字母/数字，不能有“-”等符号
        # （20261204-1231.dbf 会报“找不到对象”，2026-12-04 实测）
        path = os.path.join(folder, f"{datetime.now():%Y%m%d}.dbf")
        if os.path.exists(path) and not messagebox.askyesno(
                APP_NAME, f"今天已经导出过同名文件，是否覆盖？\n{path}\n\n"
                          "如需保留旧文件，请先把它改名或移走（新名字也只能用 8 个以内的字母或数字）。"):
            return
        self._section("导出凭证")
        try:
            n = write_dbf(path, voucher_records(self.vouchers, self.setup))
        except Exception as e:
            self._status(self.st4, "✘ 导出失败（见下方信息区）", ERR_COLOR)
            self.log(f"导出失败：{e}", ERROR)
            return
        self.exported = path
        text = f"✔ 已导出 {path}（{len(self.vouchers)} 张凭证，{n} 条分录）"
        self._status(self.st4, text, OK_COLOR)
        self.log(text, "ok")
        self._refresh()

    def open_export_dir(self):
        folder = self.export_var.get()
        if folder and os.path.isdir(folder):
            open_path(folder)

    # ------------------------------------------------------------ 其他
    def export_issue_list(self):
        allissues = [i for s in (1, 2, 3, 4) for i in self.issues[s]]
        if not allissues:
            return
        p = filedialog.asksaveasfilename(
            title="保存错误清单", defaultextension=".xlsx", filetypes=XLSX_TYPES,
            initialdir=self.settings.get("source_dir") or None,
            initialfile=f"错误清单_{datetime.now():%Y%m%d-%H%M}.xlsx")
        if not p:
            return
        try:
            export_issues(p, allissues)
        except PermissionError:
            messagebox.showerror(APP_NAME, "文件被占用，无法保存。请关闭已打开的同名文件后再试。")
            return
        self.log(f"错误清单已保存：{p}", "ok")
        if messagebox.askyesno(APP_NAME, "错误清单已保存，现在打开吗？"):
            open_path(p)

    def reset(self):
        self.source_var.set("")
        self.start_var.set("1")
        self.setup = None
        self._invalidate(1)
        self.text.configure(state="normal")
        self.text.delete("1.0", "end")
        self.text.configure(state="disabled")
        self._status(self.st1, "未测试", GREY)
        self.params_lbl.configure(text="")
        self._status(self.st2, "请先通过第 1 步", GREY)
        self._refresh()
        if self.setup_var.get() and os.path.exists(self.setup_var.get()):
            self.test_setup()


def main():
    if sys.platform == "win32":
        try:  # 高分屏下字体清晰
            import ctypes
            ctypes.windll.shcore.SetProcessDpiAwareness(1)
        except Exception:
            pass
    App().mainloop()


if __name__ == "__main__":
    main()

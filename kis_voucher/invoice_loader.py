"""读取并校验发票汇总文件（税局导出的“信息汇总表”）。"""
import re
from collections import Counter
from dataclasses import dataclass, field
from datetime import datetime
from decimal import Decimal

import openpyxl

from common import ERROR, HINT, Issue, can_gbk, clean_text, find_header, gbk_len, norm_name, to_datetime, to_money

STEP = "源数据"

REQUIRED_COLS = ["数电发票号码", "购买方名称", "开票日期", "金额", "税额", "价税合计",
                 "发票状态", "是否正数发票", "备注"]
STATUS_NORMAL = "正常"
STATUS_FULL_RED = "已红冲-全额"
RED_REF = re.compile(r"被红冲蓝字数电发票号码[:：]\s*(\d+)")
MAX_SUMMARY = 60  # FEXP 字段长度（字节）


@dataclass
class Invoice:
    row: int
    number: str
    buyer: str
    date: datetime
    amount: Decimal
    tax: Decimal
    total: Decimal
    positive: bool
    status: str
    remark: str
    cust_code: str = ""
    cust_short: str = ""
    summary: str = ""


@dataclass
class LoadResult:
    path: str
    invoices: list = field(default_factory=list)   # 需要生成凭证的发票
    skipped: list = field(default_factory=list)    # (Invoice, 原因)
    total_rows: int = 0
    period: tuple = None                           # (年, 月)

    def sums(self):
        return (sum((i.amount for i in self.invoices), Decimal("0")),
                sum((i.tax for i in self.invoices), Decimal("0")),
                sum((i.total for i in self.invoices), Decimal("0")))


def make_summary(template, inv):
    return (template.replace("{客户全称}", inv.buyer)
                    .replace("{客户简称}", inv.cust_short)
                    .replace("{发票号码}", inv.number))


def load_invoices(path, setup):
    """返回 (LoadResult 或 None, [Issue])。有任何“错误”时 LoadResult 为 None。"""
    issues = []

    def err(msg, row=None, ref=""):
        issues.append(Issue(ERROR, STEP, row, ref, msg))

    def hint(msg, row=None, ref=""):
        issues.append(Issue(HINT, STEP, row, ref, msg))

    try:
        wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
        try:
            rows = [tuple(r) for r in wb.worksheets[0].iter_rows(values_only=True)]
        finally:
            wb.close()
    except FileNotFoundError:
        err(f"找不到文件：{path}")
        return None, issues
    except PermissionError:
        err("文件被占用，无法读取。请在 Excel 中保存并关闭后再试。")
        return None, issues
    except Exception as e:
        err(f"无法打开文件（{type(e).__name__}：{e}）。请确认是 .xlsx 格式。")
        return None, issues

    h, cols = find_header(rows, REQUIRED_COLS)
    if h is None:
        err("第一个工作表找不到这些列：" + "、".join(cols) + "。请确认选的是发票汇总文件。")
        return None, issues

    def cell(row, name):
        j = cols.get(name)
        return row[j] if j is not None and j < len(row) else None

    # ---- 逐行读取与基本校验 ----
    all_inv = []
    total_rows = 0
    for r, row in enumerate(rows[h + 1:], start=h + 2):
        number = clean_text(cell(row, "数电发票号码")) or clean_text(cell(row, "发票号码"))
        buyer = clean_text(cell(row, "购买方名称"))
        if not number and not buyer:
            continue  # 空行
        total_rows += 1
        if isinstance(cell(row, "数电发票号码"), (int, float)):
            err("发票号码在 Excel 里是数字格式，20 位号码可能已经失真，请把该列设为文本后重新导出", r, number)
        ok = True
        if not number:
            err("缺少发票号码", r, buyer); ok = False
        if not buyer:
            err("缺少购买方名称", r, number); ok = False
        d = to_datetime(cell(row, "开票日期"))
        if d is None:
            err(f"开票日期无法识别：{cell(row, '开票日期')}", r, number); ok = False
        amount, tax, total = (to_money(cell(row, c)) for c in ("金额", "税额", "价税合计"))
        if amount is None or tax is None or total is None:
            err("金额/税额/价税合计有空值或不是数字", r, number); ok = False
        elif amount + tax != total:
            err(f"金额 {amount} + 税额 {tax} ≠ 价税合计 {total}", r, number); ok = False
        positive_txt = clean_text(cell(row, "是否正数发票"))
        if positive_txt not in ("是", "否"):
            err(f"“是否正数发票”应为 是/否，实际为：{positive_txt or '空'}", r, number); ok = False
        if ok:
            all_inv.append(Invoice(r, number, buyer, d, amount, tax, total,
                                   positive_txt == "是", clean_text(cell(row, "发票状态")),
                                   clean_text(cell(row, "备注"))))

    dup = [n for n, c in Counter(i.number for i in all_inv).items() if c > 1]
    for n in dup:
        err("发票号码重复出现：第" + "、".join(str(i.row) for i in all_inv if i.number == n) + "行", None, n)

    # ---- 红冲配对：蓝票（已红冲-全额）+ 红票（负数，备注写明被红冲蓝票号）同在本文件时一起跳过 ----
    by_num = {i.number: i for i in all_inv}
    skipped, skip_nums = [], set()
    for inv in all_inv:
        if inv.positive:
            continue
        m = RED_REF.search(inv.remark)
        blue = by_num.get(m.group(1)) if m else None
        if not m:
            err("负数（红字）发票的备注里找不到“被红冲蓝字数电发票号码”，无法配对，请人工处理", inv.row, inv.number)
        elif blue is None:
            err(f"红字发票冲的是蓝票 {m.group(1)}，但该蓝票不在本文件中（可能是以前月份的），请人工处理",
                inv.row, inv.number)
        elif blue.status != STATUS_FULL_RED or blue.total != -inv.total:
            err(f"红字发票与蓝票 {blue.number}（第{blue.row}行）金额或状态对不上，请人工处理", inv.row, inv.number)
        else:
            skipped.append((blue, f"已被红字发票 {inv.number} 全额红冲"))
            skipped.append((inv, f"红冲蓝票 {blue.number}"))
            skip_nums.update((blue.number, inv.number))

    invoices = []
    for inv in all_inv:
        if inv.number in skip_nums:
            continue
        if not inv.positive:
            continue  # 上面已报错
        if inv.status == STATUS_FULL_RED:
            err("蓝票状态为“已红冲-全额”，但本文件中找不到对应的红字发票，请人工处理", inv.row, inv.number)
            continue
        if inv.status != STATUS_NORMAL:
            err(f"发票状态为“{inv.status or '空'}”，程序只处理“正常”发票，请人工处理", inv.row, inv.number)
            continue
        if inv.total <= 0:
            err(f"价税合计 {inv.total} 不是正数", inv.row, inv.number)
            continue
        invoices.append(inv)

    # ---- 会计期间：必须全部在同一个月 ----
    months = Counter((i.date.year, i.date.month) for i in invoices)
    period = None
    if len(months) > 1:
        main = months.most_common(1)[0][0]
        err("发票不在同一个会计期间：" + "、".join(f"{y}年{m}月 {c}张" for (y, m), c in sorted(months.items()))
            + f"。一次只能生成一个月的凭证。")
        for inv in invoices:
            if (inv.date.year, inv.date.month) != main:
                err(f"开票日期 {inv.date:%Y-%m-%d} 不在 {main[0]}年{main[1]}月", inv.row, inv.number)
    elif months:
        period = next(iter(months))

    # ---- 匹配往来单位 ----
    p = setup.params
    for inv in invoices:
        cands = setup.by_name.get(norm_name(inv.buyer), [])
        if not cands:
            err(f"客户“{inv.buyer}”在往来单位表中找不到，请先在金蝶中建档并重新导出往来单位", inv.row, inv.number)
            continue
        if len(cands) > 1:
            err(f"客户“{inv.buyer}”在往来单位表中对应多个代码："
                + "、".join(f"{c.code}（第{c.row}行）" for c in cands) + "，请清理往来单位", inv.row, inv.number)
            continue
        c = cands[0]
        if len(setup.names_by_code.get(c.code, ())) > 1:
            err(f"客户“{inv.buyer}”的代码 {c.code} 在往来单位表中还对应着其他全称，请先确认并清理往来单位",
                inv.row, inv.number)
            continue
        if gbk_len(c.code) > 20 or not can_gbk(c.short) or gbk_len(c.short) > 40:
            err(f"客户代码“{c.code}”或简称“{c.short}”太长（代码最多20字节，简称最多40字节）", inv.row, inv.number)
            continue
        inv.cust_code, inv.cust_short = c.code, c.short
        inv.summary = make_summary(p["摘要模板"], inv)
        if not can_gbk(inv.summary):
            err(f"摘要中有金蝶无法保存的字符：{inv.summary}", inv.row, inv.number)
        elif gbk_len(inv.summary) > MAX_SUMMARY:
            err(f"摘要超过 {MAX_SUMMARY} 字节（约30个汉字）：{inv.summary}", inv.row, inv.number)

    if not all_inv and not any(i.level == ERROR for i in issues):
        err("文件中没有发票数据")

    for inv, why in skipped:
        hint(f"跳过：{why}（{inv.buyer} {fmt(inv.total)}）", inv.row, inv.number)

    if any(i.level == ERROR for i in issues):
        return None, issues
    return LoadResult(path, invoices, skipped, total_rows, period), issues


def fmt(d):
    return f"{d:,.2f}"

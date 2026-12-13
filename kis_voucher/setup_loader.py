"""读取并检查基础设置文件（Basic_Setup.xlsx）。

需要三个 sheet：
  参数     —— A 列项目、B 列值
  科目配置 —— 表头含“科目代码”“科目名称”
  往来单位 —— 表头含“核算代码”“核算单位”“单位全称”（金蝶导出原样）
"""
import warnings
from collections import defaultdict
from dataclasses import dataclass, field
from datetime import date, datetime

import openpyxl

from common import ERROR, HINT, Issue, can_gbk, clean_text, find_header, gbk_len, norm_name

STEP = "基础设置"

ACCOUNT_PARAMS = ("应收科目", "收入科目", "销项税科目")
TEXT_PARAMS = ("凭证字", "制单人", "往来核算类别", "摘要模板")
REQUIRED_PARAMS = ACCOUNT_PARAMS + TEXT_PARAMS
SUMMARY_FIELDS = ("{客户全称}", "{客户简称}", "{发票号码}")

# 与 DBF 字段长度对应（字节，GBK）
MAX_LEN = {"凭证字": 4, "制单人": 20, "往来核算类别": 20}


@dataclass
class Customer:
    code: str
    short: str
    full: str
    row: int


@dataclass
class Setup:
    path: str
    params: dict
    accounts: dict                                         # 科目代码 -> 科目名称
    by_name: dict = field(default_factory=dict)            # 规范化全称 -> [Customer]
    names_by_code: dict = field(default_factory=dict)      # 核算代码 -> {规范化全称}
    customer_count: int = 0

    def account_label(self, key):
        code = self.params[key]
        return f"{code} {self.accounts.get(code, '')}".strip()


def _sheet_rows(wb, name):
    if name not in wb.sheetnames:
        return None
    return [tuple(r) for r in wb[name].iter_rows(values_only=True)]


def load_setup(path):
    """返回 (Setup 或 None, [Issue])。有任何“错误”时 Setup 为 None。"""
    issues = []

    def err(msg, row=None, ref=""):
        issues.append(Issue(ERROR, STEP, row, ref, msg))

    def hint(msg, row=None, ref=""):
        issues.append(Issue(HINT, STEP, row, ref, msg))

    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")  # 日期格式异常时 openpyxl 会打警告，由下面的检查统一提示
            wb = openpyxl.load_workbook(path, read_only=True, data_only=True)
    except FileNotFoundError:
        err(f"找不到文件：{path}")
        return None, issues
    except PermissionError:
        err("文件被占用，无法读取。请在 Excel 中保存并关闭后再试。")
        return None, issues
    except Exception as e:  # 文件损坏、不是 xlsx 等
        err(f"无法打开文件（{type(e).__name__}：{e}）。请确认是 .xlsx 格式。")
        return None, issues

    try:
        with warnings.catch_warnings():
            warnings.simplefilter("ignore")
            sheets = {n: _sheet_rows(wb, n) for n in ("参数", "科目配置", "往来单位")}
    finally:
        wb.close()
    for n, rows in sheets.items():
        if rows is None:
            err(f"缺少名为“{n}”的工作表")
    if any(r is None for r in sheets.values()):
        return None, issues

    # ---- 参数 ----
    params = {}
    for i, row in enumerate(sheets["参数"], start=1):
        if not row:
            continue
        key = clean_text(row[0])
        if key in REQUIRED_PARAMS:
            params[key] = clean_text(row[1] if len(row) > 1 else None)
            params.setdefault("_row_" + key, i)
    for key in REQUIRED_PARAMS:
        if not params.get(key):
            err(f"参数“{key}”没有填写", params.get("_row_" + key), "参数")
    for key, limit in MAX_LEN.items():
        v = params.get(key)
        if v and (not can_gbk(v) or gbk_len(v) > limit):
            err(f"参数“{key}”={v} 太长（最多 {limit} 字节，约 {limit // 2} 个汉字）",
                params.get("_row_" + key), "参数")
    tpl = params.get("摘要模板", "")
    if tpl:
        leftover = tpl
        for f in SUMMARY_FIELDS:
            leftover = leftover.replace(f, "")
        if "{" in leftover or "}" in leftover:
            err("摘要模板里有无法识别的 {…}，只能用 " + "、".join(SUMMARY_FIELDS),
                params.get("_row_摘要模板"), "参数")

    # ---- 科目配置 ----
    rows = sheets["科目配置"]
    h, cols = find_header(rows, ["科目代码", "科目名称"])
    accounts = {}
    if h is None:
        err("“科目配置”表找不到表头列：" + "、".join(cols))
    else:
        for i, row in enumerate(rows[h + 1:], start=h + 2):
            raw = row[cols["科目代码"]] if cols["科目代码"] < len(row) else None
            if isinstance(raw, (datetime, date)) or (isinstance(raw, str) and raw.startswith("#")):
                err("科目代码被设成了日期/时间格式，读不出正确的代码。请选中“科目代码”列，"
                    "把单元格格式改为“常规”或“文本”，再重新输入代码", i, "科目配置")
                continue
            code = clean_text(raw)
            if code:
                accounts[code] = clean_text(row[cols["科目名称"]] if cols["科目名称"] < len(row) else None)
        for key in ACCOUNT_PARAMS:
            code = params.get(key)
            if not code:
                continue
            if code not in accounts:
                err(f"参数“{key}”={code} 在“科目配置”表中不存在", params.get("_row_" + key), "参数")
                continue
            children = [c for c in accounts if c != code and c.startswith(code)]
            if children:
                err(f"参数“{key}”={code} 不是末级科目（下级有 {', '.join(sorted(children)[:3])}…），"
                    "金蝶只接受末级科目", params.get("_row_" + key), "参数")

    # ---- 往来单位 ----
    rows = sheets["往来单位"]
    h, cols = find_header(rows, ["核算代码", "核算单位", "单位全称"])
    by_name = defaultdict(list)
    names_by_code = defaultdict(set)
    count = 0
    if h is None:
        err("“往来单位”表找不到表头列：" + "、".join(cols))
    else:
        def cell(row, name):
            j = cols[name]
            return row[j] if j < len(row) else None

        for i, row in enumerate(rows[h + 1:], start=h + 2):
            code = clean_text(cell(row, "核算代码"))
            full = clean_text(cell(row, "单位全称"))
            short = clean_text(cell(row, "核算单位"))
            if not code or not full:
                continue
            count += 1
            key = norm_name(full)
            c = Customer(code, short, full, i)
            if all(x.code != code for x in by_name[key]):
                by_name[key].append(c)
            names_by_code[code].add(key)
        if count == 0:
            err("“往来单位”表没有有效数据（需要同时有核算代码和单位全称）")
        else:
            multi_code = sum(1 for v in by_name.values() if len(v) > 1)
            shared = sum(1 for v in names_by_code.values() if len(v) > 1)
            if multi_code or shared:
                hint(f"往来单位中有 {multi_code} 个全称对应多个代码、{shared} 个代码对应多个全称。"
                     "发票用到这些单位时会报错，请先清理。", None, "往来单位")

    if any(x.level == ERROR for x in issues):
        return None, issues
    params = {k: v for k, v in params.items() if not k.startswith("_row_")}
    return Setup(path, params, accounts, dict(by_name), dict(names_by_code), count), issues

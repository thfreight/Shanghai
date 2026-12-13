"""公共工具：问题记录、名称规范化、金额/日期解析、Excel 表头查找。"""
import os
import re
import sys
import unicodedata
from dataclasses import dataclass
from datetime import datetime
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP

ERROR = "错误"
HINT = "提示"

CENT = Decimal("0.01")


@dataclass
class Issue:
    level: str          # 错误 / 提示
    step: str           # 基础设置 / 源数据 / 生成凭证 / 导出
    row: object         # Excel 行号，可为 None
    ref: str            # 发票号、科目、客户等
    message: str

    def text(self):
        parts = [f"[{self.level}]"]
        if self.row:
            parts.append(f"第{self.row}行")
        if self.ref:
            parts.append(str(self.ref))
        return " ".join(parts) + "：" + self.message


def resource_path(name):
    """打包成 exe 后，资源文件在 _MEIPASS 目录；开发时在本文件旁边。"""
    base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
    return os.path.join(base, name)


_NAME_STRIP = re.compile(r"[\s\"'“”‘’]")


def norm_name(s):
    """用于匹配的名称：全角转半角（含括号、空格），去掉所有空白和引号。"""
    if s is None:
        return ""
    return _NAME_STRIP.sub("", unicodedata.normalize("NFKC", str(s)))


def clean_text(v):
    """单元格文本：去首尾空白（含全角空格）和首尾引号；数字型代码转成不带 .0 的文本。"""
    if v is None:
        return ""
    if isinstance(v, float) and v.is_integer():
        v = int(v)
    return str(v).strip().strip("\"'“”‘’").strip()


def gbk_len(s):
    return len(s.encode("gbk"))


def can_gbk(s):
    try:
        s.encode("gbk")
        return True
    except UnicodeEncodeError:
        return False


def to_money(v):
    """转成两位小数的 Decimal；空值或无法识别返回 None。"""
    if v is None:
        return None
    if isinstance(v, str):
        v = v.replace(",", "").replace("，", "").strip()
        if v == "":
            return None
    try:
        return Decimal(str(v)).quantize(CENT, rounding=ROUND_HALF_UP)
    except (InvalidOperation, ValueError):
        return None


_DATE_FORMATS = ("%Y-%m-%d %H:%M:%S", "%Y-%m-%d %H:%M", "%Y-%m-%d",
                 "%Y/%m/%d %H:%M:%S", "%Y/%m/%d %H:%M", "%Y/%m/%d",
                 "%Y年%m月%d日")


def to_datetime(v):
    """开票日期：Excel 日期或文本都可以。不做任何时区换算。"""
    if isinstance(v, datetime):
        return v
    if v is None:
        return None
    s = str(v).strip()
    for f in _DATE_FORMATS:
        try:
            return datetime.strptime(s, f)
        except ValueError:
            pass
    return None


def fmt_money(d):
    return f"{d:,.2f}"


def find_header(rows, required, max_scan=20):
    """在前 max_scan 行里找包含全部 required 列名的表头行。
    返回 (表头行下标, {列名: 列下标})，找不到返回 (None, 缺少的列名列表)。"""
    best_missing = list(required)
    for i, row in enumerate(rows[:max_scan]):
        names = {clean_text(v): j for j, v in enumerate(row) if clean_text(v)}
        missing = [c for c in required if c not in names]
        if not missing:
            return i, names
        if len(missing) < len(best_missing):
            best_missing = missing
    return None, best_missing

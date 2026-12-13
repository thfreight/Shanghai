"""应收凭证规则：每张发票一张凭证。

  借：应收科目（挂往来单位核算）  价税合计
    贷：收入科目                    金额
    贷：销项税科目                  税额（免税/税额为 0 时不生成这一行）

以后增加应付、实收、实付时，在这里加对应的规则函数即可。
"""
from dataclasses import dataclass, field
from decimal import Decimal

from common import ERROR, Issue

STEP = "生成凭证"
ZERO = Decimal("0")


@dataclass
class Entry:
    account: str
    dc: str              # D 借 / C 贷
    amount: Decimal
    cls_name: str = ""   # 核算项目类别
    obj_id: str = ""
    obj_name: str = ""


@dataclass
class Voucher:
    number: int
    invoice: object
    entries: list = field(default_factory=list)

    def debit(self):
        return sum((e.amount for e in self.entries if e.dc == "D"), ZERO)

    def credit(self):
        return sum((e.amount for e in self.entries if e.dc == "C"), ZERO)


def build_receivable(invoices, setup, start_no):
    """返回 (凭证列表, [Issue])。凭证按开票时间从早到晚编号。"""
    p = setup.params
    issues = []
    vouchers = []
    ordered = sorted(invoices, key=lambda i: (i.date, i.number))
    for n, inv in enumerate(ordered, start=start_no):
        v = Voucher(n, inv)
        v.entries.append(Entry(p["应收科目"], "D", inv.total,
                               p["往来核算类别"], inv.cust_code, inv.cust_short))
        v.entries.append(Entry(p["收入科目"], "C", inv.amount))
        if inv.tax != ZERO:
            v.entries.append(Entry(p["销项税科目"], "C", inv.tax))
        if v.debit() != v.credit():
            issues.append(Issue(ERROR, STEP, inv.row, inv.number,
                                f"凭证 {n} 借贷不平衡：借 {v.debit()} / 贷 {v.credit()}"))
        if any(e.amount < ZERO for e in v.entries):
            issues.append(Issue(ERROR, STEP, inv.row, inv.number, f"凭证 {n} 出现负数金额"))
        vouchers.append(v)
    if any(i.level == ERROR for i in issues):
        return None, issues
    return vouchers, issues

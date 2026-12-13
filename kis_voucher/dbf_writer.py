"""按金蝶 KIS 导出的样板（template.dbf）结构写凭证引入 DBF。

文件头（字段名、类型、长度）原样取自样板，只改日期和记录数；中文用 GBK。
"""
import os
import struct
from datetime import date
from decimal import Decimal

from common import resource_path

TEMPLATE = resource_path("template.dbf")


def read_template(path=TEMPLATE):
    with open(path, "rb") as f:
        data = f.read()
    header_len, record_len = struct.unpack("<HH", data[8:12])
    header = bytearray(data[:header_len])
    fields, i = [], 32
    while header[i] != 0x0D:
        name = header[i:i + 11].split(b"\0")[0].decode("ascii")
        fields.append((name, chr(header[i + 11]), header[i + 16], header[i + 17]))
        i += 32
    if 1 + sum(f[2] for f in fields) != record_len:
        raise ValueError("样板 DBF 结构异常：字段长度合计与记录长度不符")
    return header, fields, record_len


def _fmt(name, ftype, length, dec, value):
    if ftype == "C":
        b = ("" if value is None else str(value)).encode("gbk")
        if len(b) > length:
            raise ValueError(f"字段 {name} 内容超长（{len(b)}>{length} 字节）：{value}")
        return b.ljust(length, b" ")
    if ftype == "N":
        if value is None:
            return b" " * length
        s = f"{Decimal(value):.{dec}f}"
        if len(s) > length:
            raise ValueError(f"字段 {name} 数值超长：{value}")
        return s.rjust(length).encode("ascii")
    if ftype == "D":
        return (value.strftime("%Y%m%d") if value else "").ljust(length).encode("ascii")
    if ftype == "L":
        return (b"T" if value else b"F") if value is not None else b"?"
    raise ValueError(f"不支持的字段类型 {ftype}（{name}）")


def voucher_records(vouchers, setup):
    """把凭证展开成 DBF 记录（每条分录一条记录）。"""
    p = setup.params
    for serial, v in enumerate(vouchers, start=1):
        inv = v.invoice
        for k, e in enumerate(v.entries):
            rec = {
                "FDATE": inv.date.date(),
                "FPERIOD": inv.date.month,
                "FGROUP": p["凭证字"],
                "FNUM": v.number,
                "FENTRYID": k,
                "FEXP": inv.summary,
                "FACCTID": e.account,
                "FCYID": "RMB",
                "FEXCHRATE": 1,
                "FDC": e.dc,
                "FFCYAMT": e.amount,
                "FDEBIT": e.amount if e.dc == "D" else 0,
                "FCREDIT": e.amount if e.dc == "C" else 0,
                "FPREPARE": p["制单人"],
                "FPOSTED": False,      # 一律未过账
                "FDELETED": False,
                # 金蝶靠 FSERIALNO 把分录归成一张凭证：同一凭证的分录必须相同，不能留空
                # （留空时 KIS 提示“源数据中没有符合条件的凭证”，2026-12-04 实测）
                "FSERIALNO": serial,
                "FCASHFLOW": None,
            }
            if e.obj_id:
                # 与金蝶导出的样板一致：核算项目写在第 1、2 组
                for g in ("1", "2"):
                    rec["FCLSNAME" + g] = e.cls_name
                    rec["FOBJID" + g] = e.obj_id
                    rec["FOBJNAME" + g] = e.obj_name
            yield rec


def write_dbf(path, records, template=TEMPLATE):
    header, fields, record_len = read_template(template)
    body = bytearray()
    count = 0
    for rec in records:
        row = bytearray(b" ")  # 删除标记：空格 = 有效
        for name, ftype, length, dec in fields:
            value = rec.get(name)
            if value is None and ftype == "N" and name not in rec:
                value = 0      # 样板中未用到的数字字段写 0.00000
            row += _fmt(name, ftype, length, dec, value)
        assert len(row) == record_len
        body += row
        count += 1
    today = date.today()
    header[1:4] = bytes((today.year - 1900, today.month, today.day))
    header[4:8] = struct.pack("<I", count)
    tmp = path + ".tmp"
    with open(tmp, "wb") as f:
        f.write(header)
        f.write(body)
        f.write(b"\x1a")
    os.replace(tmp, path)
    return count

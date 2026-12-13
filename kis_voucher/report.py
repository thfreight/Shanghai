"""把错误/提示导出成 Excel 错误清单。"""
import openpyxl
from openpyxl.styles import Font, PatternFill

RED = PatternFill("solid", fgColor="FFC7CE")
YELLOW = PatternFill("solid", fgColor="FFEB9C")


def export_issues(path, issues):
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "错误清单"
    ws.append(["级别", "步骤", "Excel行号", "发票号/对象", "说明"])
    for c in ws[1]:
        c.font = Font(bold=True)
    for i in issues:
        ws.append([i.level, i.step, i.row, i.ref, i.message])
        fill = RED if i.level == "错误" else YELLOW
        for c in ws[ws.max_row]:
            c.fill = fill
    for col, w in zip("ABCDE", (8, 10, 10, 24, 90)):
        ws.column_dimensions[col].width = w
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = f"A1:E{ws.max_row}"
    wb.save(path)

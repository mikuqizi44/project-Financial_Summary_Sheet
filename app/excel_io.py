"""Excel 读写工具：.xls 走 xlrd，.xlsx 走 openpyxl；导出统一用 openpyxl。"""
from pathlib import Path

import openpyxl
import xlrd
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter


def read_matrix(path, sheet_name=None):
    """返回二维列表；自动按后缀选择读取器。"""
    path = Path(path)
    suffix = path.suffix.lower()
    if suffix == ".xls":
        book = xlrd.open_workbook(str(path))
        sheet = book.sheet_by_name(sheet_name) if sheet_name else book.sheet_by_index(0)
        return [[sheet.cell_value(r, c) for c in range(sheet.ncols)] for r in range(sheet.nrows)]
    if suffix in (".xlsx", ".xlsm"):
        book = openpyxl.load_workbook(path, data_only=True, read_only=True)
        sheet = book[sheet_name] if sheet_name and sheet_name in book.sheetnames else book.worksheets[0]
        rows = [list(row) for row in sheet.iter_rows(values_only=True)]
        book.close()
        return rows
    raise ValueError(f"不支持的文件格式：{suffix}")


def sheet_names(path):
    path = Path(path)
    if path.suffix.lower() == ".xls":
        return xlrd.open_workbook(str(path)).sheet_names()
    book = openpyxl.load_workbook(path, read_only=True)
    names = list(book.sheetnames)
    book.close()
    return names


def write_table(path, headers, rows, money_cols=(), widths=None, total_row_index=None):
    """通用导出：写表头 + 数据，金额列统一两位小数。"""
    path = Path(path)
    path.parent.mkdir(parents=True, exist_ok=True)
    wb = openpyxl.Workbook()
    ws = wb.active
    ws.title = "Sheet1"
    ws.append(list(headers))
    for r in rows:
        ws.append(list(r))

    header_fill = PatternFill("solid", fgColor="DDEBF7")
    total_fill = PatternFill("solid", fgColor="FFF2CC")
    for c in range(1, len(headers) + 1):
        cell = ws.cell(1, c)
        cell.font = Font(bold=True)
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")

    for c in money_cols:
        for r in range(2, ws.max_row + 1):
            cell = ws.cell(r, c)
            if isinstance(cell.value, (int, float)):
                cell.number_format = "0.00"

    if total_row_index is not None:
        r = total_row_index + 2  # 第 1 行是表头，数据首行是第 2 行
        for c in range(1, len(headers) + 1):
            cell = ws.cell(r, c)
            cell.fill = total_fill
            cell.font = Font(bold=True)

    if widths:
        for c, width in enumerate(widths, start=1):
            ws.column_dimensions[get_column_letter(c)].width = width
    else:
        for c in range(1, len(headers) + 1):
            ws.column_dimensions[get_column_letter(c)].width = 18

    ws.freeze_panes = "A2"
    wb.save(path)
    return path

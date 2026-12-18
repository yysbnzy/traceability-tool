"""旧版 .xls 与 openpyxl 工作簿的统一读取接口。"""
from pathlib import Path

import xlrd
from openpyxl import load_workbook


def load_workbook_compat(filename, read_only=True, data_only=True, **kwargs):
    if Path(str(filename)).suffix.lower() == ".xls":
        return XlsWorkbook(filename)
    return load_workbook(filename, read_only=read_only, data_only=data_only, **kwargs)


class XlsWorkbook:
    def __init__(self, filename):
        self._book = xlrd.open_workbook(filename)
        self.sheetnames = self._book.sheet_names()
        self._sheets = {name: XlsWorksheet(self._book.sheet_by_name(name)) for name in self.sheetnames}

    @property
    def active(self):
        return self._sheets[self.sheetnames[0]] if self.sheetnames else None

    def __getitem__(self, name):
        return self._sheets[name]


class XlsWorksheet:
    def __init__(self, sheet):
        self._sheet = sheet

    def _value(self, row, col):
        if col >= self._sheet.ncols:
            return None
        cell = self._sheet.cell(row, col)
        value = cell.value
        if cell.ctype in (xlrd.XL_CELL_EMPTY, xlrd.XL_CELL_BLANK):
            return None
        if cell.ctype == xlrd.XL_CELL_BOOLEAN:
            return bool(value)
        if cell.ctype == xlrd.XL_CELL_DATE:
            return xlrd.xldate.xldate_as_datetime(value, self._sheet.book.datemode)
        if cell.ctype == xlrd.XL_CELL_NUMBER:
            return int(value) if float(value).is_integer() else value
        return value

    def iter_rows(self, min_row=1, max_col=None, values_only=True, **kwargs):
        last_col = self._sheet.ncols if max_col is None else max_col
        for row in range(max(0, min_row - 1), self._sheet.nrows):
            yield tuple(self._value(row, col) for col in range(last_col))

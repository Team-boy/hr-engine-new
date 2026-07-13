from pathlib import Path

from openpyxl import load_workbook


class XlsCell:
    def __init__(self, value, column):
        self.value = value
        self.column = column


class XlsWorksheet:
    def __init__(self, sheet):
        self._sheet = sheet
        self.title = sheet.name
        self.max_row = sheet.nrows

    def iter_rows(self, min_row=1, max_row=None, values_only=False):
        end_row = self.max_row if max_row is None else min(max_row, self.max_row)
        for row_idx in range(max(min_row, 1) - 1, end_row):
            values = [self._cell_value(row_idx, col_idx) for col_idx in range(self._sheet.ncols)]
            if values_only:
                yield tuple(values)
            else:
                yield tuple(XlsCell(value, col_idx + 1) for col_idx, value in enumerate(values))

    def _cell_value(self, row_idx, col_idx):
        cell = self._sheet.cell(row_idx, col_idx)
        if cell.ctype == 2 and isinstance(cell.value, float) and cell.value.is_integer():
            return int(cell.value)
        return cell.value


class XlsWorkbook:
    def __init__(self, book):
        self._book = book
        self.sheetnames = book.sheet_names()

    def __getitem__(self, name):
        return XlsWorksheet(self._book.sheet_by_name(name))

    def close(self):
        pass


def open_workbook(path: str, read_only=True, data_only=True):
    ext = Path(path).suffix.lower()
    if ext == ".xls":
        try:
            import xlrd
        except ImportError as exc:
            raise ImportError("读取 .xls 文件需要安装 xlrd，请先执行 pip install xlrd") from exc
        return XlsWorkbook(xlrd.open_workbook(path, formatting_info=False))
    return load_workbook(path, read_only=read_only, data_only=data_only)

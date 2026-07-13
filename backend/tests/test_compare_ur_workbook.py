from __future__ import annotations

import sys
from pathlib import Path

from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from tools.compare_ur_workbook import compare_workbooks, main  # noqa: E402


def _write_book(path: Path, *, formula: str = '=SUM(A1:A1)', font_color: str = 'FF000000') -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = '付款通知'
    ws['A1'] = '公司'
    ws['A1'].font = Font(color=font_color, bold=True)
    ws['B2'] = '金额'
    ws['C3'] = formula
    ws['D4'] = '样式'
    ws['D4'].fill = PatternFill('solid', fgColor='FFFFFF')
    ws.column_dimensions['B'].width = 18
    ws.row_dimensions[2].height = 24
    ws.merge_cells('E5:F5')
    ws['E5'] = '合并'

    detail = wb.create_sheet('工资总表')
    detail['A1'] = '姓名'
    detail['B1'] = '实发工资'
    detail['C1'] = '个税'
    detail['A2'] = '张三'
    detail['B2'] = 100
    detail['C2'] = 5
    wb.save(path)


def test_compare_identical_workbooks_has_no_differences(tmp_path: Path):
    expected = tmp_path / 'expected.xlsx'
    actual = tmp_path / 'actual.xlsx'
    _write_book(expected)
    _write_book(actual)

    diffs = compare_workbooks(expected, actual)

    assert diffs == []


def test_compare_reports_sheet_order_difference(tmp_path: Path):
    expected = tmp_path / 'expected.xlsx'
    actual = tmp_path / 'actual.xlsx'
    _write_book(expected)
    _write_book(actual)

    wb = Workbook()
    wb.active.title = '工资总表'
    wb.create_sheet('付款通知')
    wb.save(actual)

    diffs = compare_workbooks(expected, actual)

    assert any(diff.code == 'sheet_order_mismatch' for diff in diffs)


def test_compare_reports_key_cell_value_difference(tmp_path: Path):
    expected = tmp_path / 'expected.xlsx'
    actual = tmp_path / 'actual.xlsx'
    _write_book(expected)
    _write_book(actual)

    wb = Workbook()
    ws = wb.active
    ws.title = '付款通知'
    ws['A1'] = '另一家公司'
    wb.create_sheet('工资总表')
    wb.save(actual)

    diffs = compare_workbooks(expected, actual, cells=['付款通知!A1'])

    assert any(diff.code == 'cell_value_mismatch' and diff.location == '付款通知!A1' for diff in diffs)


def test_compare_reports_formula_difference(tmp_path: Path):
    expected = tmp_path / 'expected.xlsx'
    actual = tmp_path / 'actual.xlsx'
    _write_book(expected, formula='=SUM(A1:A1)')
    _write_book(actual, formula='=SUM(A1:A2)')

    diffs = compare_workbooks(expected, actual, cells=['付款通知!C3'])

    assert any(diff.code == 'formula_mismatch' and diff.location == '付款通知!C3' for diff in diffs)


def test_compare_ignores_font_color_difference(tmp_path: Path):
    expected = tmp_path / 'expected.xlsx'
    actual = tmp_path / 'actual.xlsx'
    _write_book(expected, font_color='FFFF0000')
    _write_book(actual, font_color='FF000000')

    diffs = compare_workbooks(expected, actual, cells=['付款通知!A1'])

    assert diffs == []


def test_compare_reports_non_font_style_difference(tmp_path: Path):
    expected = tmp_path / 'expected.xlsx'
    actual = tmp_path / 'actual.xlsx'
    _write_book(expected)
    _write_book(actual)

    from openpyxl import load_workbook

    wb = load_workbook(actual)
    wb['付款通知']['D4'].fill = PatternFill('solid', fgColor='FFFF00')
    wb.save(actual)

    diffs = compare_workbooks(expected, actual, cells=['付款通知!D4'])

    assert any(diff.code == 'cell_style_mismatch' and diff.location == '付款通知!D4' for diff in diffs)


def test_compare_cli_returns_non_zero_and_prints_differences(tmp_path: Path, capsys):
    expected = tmp_path / 'expected.xlsx'
    actual = tmp_path / 'actual.xlsx'
    _write_book(expected)
    _write_book(actual, formula='=SUM(A1:A2)')

    exit_code = main([str(expected), str(actual), '--cell', '付款通知!C3'])

    captured = capsys.readouterr()
    assert exit_code == 1
    assert 'formula_mismatch' in captured.out
    assert '付款通知!C3' in captured.out

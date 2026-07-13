#!/usr/bin/env python3
"""Compare UR generated workbooks by stable business-visible structure."""
from __future__ import annotations

import argparse
import sys
from dataclasses import dataclass
from pathlib import Path
from typing import Any, Iterable

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.utils.cell import range_boundaries


@dataclass(frozen=True)
class WorkbookDiff:
    code: str
    location: str
    message: str
    expected: Any = None
    actual: Any = None

    def format(self) -> str:
        return (
            f'{self.code} {self.location}: {self.message} '
            f'(expected={self.expected!r}, actual={self.actual!r})'
        )


def compare_workbooks(
    expected_path: str | Path,
    actual_path: str | Path,
    *,
    cells: Iterable[str] | None = None,
    regions: Iterable[str] | None = None,
) -> list[WorkbookDiff]:
    """Compare two xlsx files without relying on unstable workbook metadata.

    Font color is intentionally excluded from style comparison because UR output
    normalizes all visible font colors to black.
    """
    expected_path = Path(expected_path)
    actual_path = Path(actual_path)
    diffs: list[WorkbookDiff] = []

    expected_wb = load_workbook(expected_path, data_only=False)
    actual_wb = load_workbook(actual_path, data_only=False)
    try:
        if expected_wb.sheetnames != actual_wb.sheetnames:
            diffs.append(WorkbookDiff(
                'sheet_order_mismatch',
                'workbook',
                'sheet order or sheet names differ',
                expected_wb.sheetnames,
                actual_wb.sheetnames,
            ))

        requested_cells = list(cells or [])
        requested_regions = list(regions or [])

        if requested_cells or requested_regions:
            for ref in requested_cells:
                sheet_name, coord = _split_sheet_ref(ref)
                if _sheets_available(diffs, expected_wb, actual_wb, sheet_name):
                    _compare_cell(diffs, expected_wb[sheet_name], actual_wb[sheet_name], sheet_name, coord)
            for ref in requested_regions:
                sheet_name, region = _split_sheet_ref(ref)
                if _sheets_available(diffs, expected_wb, actual_wb, sheet_name):
                    _compare_region(diffs, expected_wb[sheet_name], actual_wb[sheet_name], sheet_name, region)
            return diffs

        for sheet_name in expected_wb.sheetnames:
            if not _sheets_available(diffs, expected_wb, actual_wb, sheet_name):
                continue
            expected_ws = expected_wb[sheet_name]
            actual_ws = actual_wb[sheet_name]
            max_row = max(expected_ws.max_row or 1, actual_ws.max_row or 1)
            max_col = max(expected_ws.max_column or 1, actual_ws.max_column or 1)
            region = f'A1:{get_column_letter(max_col)}{max_row}'
            _compare_region(diffs, expected_ws, actual_ws, sheet_name, region)
    finally:
        expected_wb.close()
        actual_wb.close()

    return diffs


def _sheets_available(diffs, expected_wb, actual_wb, sheet_name: str) -> bool:
    ok = True
    if sheet_name not in expected_wb.sheetnames:
        diffs.append(WorkbookDiff('expected_sheet_missing', sheet_name, 'sheet missing in expected workbook'))
        ok = False
    if sheet_name not in actual_wb.sheetnames:
        diffs.append(WorkbookDiff('actual_sheet_missing', sheet_name, 'sheet missing in actual workbook'))
        ok = False
    return ok


def _split_sheet_ref(ref: str) -> tuple[str, str]:
    if '!' not in ref:
        raise ValueError(f'引用必须使用 Sheet!A1 或 Sheet!A1:B2 格式：{ref}')
    sheet_name, coord = ref.rsplit('!', 1)
    sheet_name = sheet_name.strip().strip("'")
    coord = coord.strip()
    if not sheet_name or not coord:
        raise ValueError(f'引用必须使用 Sheet!A1 或 Sheet!A1:B2 格式：{ref}')
    return sheet_name, coord


def _compare_region(diffs: list[WorkbookDiff], expected_ws, actual_ws, sheet_name: str, region: str) -> None:
    min_col, min_row, max_col, max_row = range_boundaries(region)
    _compare_dimensions(diffs, expected_ws, actual_ws, sheet_name, min_col, min_row, max_col, max_row)
    _compare_merged_ranges(diffs, expected_ws, actual_ws, sheet_name, min_col, min_row, max_col, max_row)
    for row in range(min_row, max_row + 1):
        for col in range(min_col, max_col + 1):
            coord = f'{get_column_letter(col)}{row}'
            _compare_cell(diffs, expected_ws, actual_ws, sheet_name, coord)


def _compare_dimensions(
    diffs: list[WorkbookDiff],
    expected_ws,
    actual_ws,
    sheet_name: str,
    min_col: int,
    min_row: int,
    max_col: int,
    max_row: int,
) -> None:
    for col in range(min_col, max_col + 1):
        letter = get_column_letter(col)
        expected = expected_ws.column_dimensions[letter].width
        actual = actual_ws.column_dimensions[letter].width
        if expected != actual:
            diffs.append(WorkbookDiff(
                'column_width_mismatch',
                f'{sheet_name}!{letter}',
                'column width differs',
                expected,
                actual,
            ))
    for row in range(min_row, max_row + 1):
        expected = expected_ws.row_dimensions[row].height
        actual = actual_ws.row_dimensions[row].height
        if expected != actual:
            diffs.append(WorkbookDiff(
                'row_height_mismatch',
                f'{sheet_name}!{row}',
                'row height differs',
                expected,
                actual,
            ))


def _compare_merged_ranges(
    diffs: list[WorkbookDiff],
    expected_ws,
    actual_ws,
    sheet_name: str,
    min_col: int,
    min_row: int,
    max_col: int,
    max_row: int,
) -> None:
    expected = _merged_ranges_in_region(expected_ws, min_col, min_row, max_col, max_row)
    actual = _merged_ranges_in_region(actual_ws, min_col, min_row, max_col, max_row)
    if expected != actual:
        diffs.append(WorkbookDiff(
            'merged_range_mismatch',
            f'{sheet_name}!{get_column_letter(min_col)}{min_row}:{get_column_letter(max_col)}{max_row}',
            'merged ranges differ',
            expected,
            actual,
        ))


def _merged_ranges_in_region(ws, min_col: int, min_row: int, max_col: int, max_row: int) -> list[str]:
    out = []
    for merged in ws.merged_cells.ranges:
        if (
            merged.min_col >= min_col
            and merged.max_col <= max_col
            and merged.min_row >= min_row
            and merged.max_row <= max_row
        ):
            out.append(str(merged))
    return sorted(out)


def _compare_cell(diffs: list[WorkbookDiff], expected_ws, actual_ws, sheet_name: str, coord: str) -> None:
    expected_cell = expected_ws[coord]
    actual_cell = actual_ws[coord]
    expected_value = expected_cell.value
    actual_value = actual_cell.value
    if expected_value != actual_value:
        code = 'formula_mismatch' if _is_formula(expected_value) or _is_formula(actual_value) else 'cell_value_mismatch'
        diffs.append(WorkbookDiff(
            code,
            f'{sheet_name}!{coord}',
            'cell value or formula differs',
            expected_value,
            actual_value,
        ))

    expected_style = _cell_style_signature(expected_cell)
    actual_style = _cell_style_signature(actual_cell)
    if expected_style != actual_style:
        diffs.append(WorkbookDiff(
            'cell_style_mismatch',
            f'{sheet_name}!{coord}',
            'cell style differs, excluding font color',
            expected_style,
            actual_style,
        ))


def _is_formula(value: Any) -> bool:
    return isinstance(value, str) and value.startswith('=')


def _cell_style_signature(cell) -> dict[str, Any]:
    font = cell.font
    fill = cell.fill
    border = cell.border
    alignment = cell.alignment
    return {
        'font': {
            'name': font.name,
            'size': font.sz,
            'bold': font.b,
            'italic': font.i,
            'underline': font.u,
            'strike': font.strike,
        },
        'fill': {
            'patternType': fill.patternType,
            'fgColor': _color_signature(fill.fgColor),
            'bgColor': _color_signature(fill.bgColor),
        },
        'border': {
            'left': _side_signature(border.left),
            'right': _side_signature(border.right),
            'top': _side_signature(border.top),
            'bottom': _side_signature(border.bottom),
        },
        'alignment': {
            'horizontal': alignment.horizontal,
            'vertical': alignment.vertical,
            'wrapText': alignment.wrap_text,
            'textRotation': alignment.textRotation,
            'shrinkToFit': alignment.shrink_to_fit,
        },
        'number_format': cell.number_format,
    }


def _side_signature(side) -> dict[str, Any]:
    return {
        'style': side.style,
        'color': _color_signature(side.color),
    }


def _color_signature(color) -> dict[str, Any] | None:
    if color is None:
        return None
    return {
        'type': color.type,
        'rgb': color.rgb,
        'indexed': color.indexed,
        'theme': color.theme,
        'tint': color.tint,
    }


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description='Compare UR workbook outputs by stable workbook structure.')
    parser.add_argument('expected')
    parser.add_argument('actual')
    parser.add_argument('--cell', action='append', default=[], help='Cell reference like 付款通知!H23')
    parser.add_argument('--region', action='append', default=[], help='Region reference like 付款通知!B15:I30')
    args = parser.parse_args(argv)

    diffs = compare_workbooks(args.expected, args.actual, cells=args.cell, regions=args.region)
    if not diffs:
        print('No workbook differences.')
        return 0
    for diff in diffs:
        print(diff.format())
    return 1


if __name__ == '__main__':
    raise SystemExit(main(sys.argv[1:]))

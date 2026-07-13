#!/usr/bin/env python3
"""Print key UR workbook amount cells for manual and regression audits."""
from __future__ import annotations

import argparse
import json
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


REAL_PAY_HEADERS = {'实发合计', '实发工资', '实发1'}
TAX_HEADERS = {'个税'}


def audit_workbook(path: str | Path) -> dict[str, Any]:
    wb = load_workbook(path, data_only=False)
    try:
        result: dict[str, Any] = {
            'workbook': str(path),
            'payment_notice': _payment_notice(wb),
            'dispatch_requests': _dispatch_requests(wb),
            'total_payroll_detail': _total_payroll_detail(wb),
            'transfer_total_payments': _transfer_total_payments(wb),
        }
        return result
    finally:
        wb.close()


def _payment_notice(wb) -> dict[str, Any]:
    if '付款通知' not in wb.sheetnames:
        return {}
    ws = wb['付款通知']
    return {
        'salary_fee_H23': ws['H23'].value,
        'service_fee_H25': ws['H25'].value,
        'tax_fee_H26': ws['H26'].value,
    }


def _dispatch_requests(wb) -> list[dict[str, Any]]:
    out = []
    for sheet in wb.sheetnames:
        if not sheet.endswith('发放申请'):
            continue
        ws = wb[sheet]
        out.append({
            'sheet': sheet,
            'payment_amount_G16': ws['G16'].value,
            'tax_amount_H16': ws['H16'].value,
            'total_G21': ws['G21'].value,
        })
    return out


def _total_payroll_detail(wb) -> dict[str, Any]:
    if '合计发薪明细' not in wb.sheetnames:
        return {}
    ws = wb['合计发薪明细']
    headers = [cell.value for cell in ws[1]]
    real_col = _find_header_col(headers, REAL_PAY_HEADERS)
    tax_col = _find_header_col(headers, TAX_HEADERS)
    total_row = _find_total_row(ws)
    return {
        'sheet': '合计发薪明细',
        'total_row': total_row,
        'real_pay_cell': _cell_ref(real_col, total_row),
        'real_pay_total': ws.cell(total_row, real_col).value if real_col else None,
        'tax_cell': _cell_ref(tax_col, total_row),
        'tax_total': ws.cell(total_row, tax_col).value if tax_col else None,
        'salary_plus_tax_formula': _salary_plus_tax_formula(real_col, tax_col, total_row),
    }


def _transfer_total_payments(wb) -> list[dict[str, Any]]:
    out = []
    for sheet in wb.sheetnames:
        if not sheet.endswith('合计付款'):
            continue
        if '转顾问' not in sheet and '转易优聘' not in sheet and '顾问' not in sheet and '易优聘' not in sheet:
            continue
        ws = wb[sheet]
        out.append({
            'sheet': sheet,
            'salary_subtotal_H19': ws['H19'].value,
            'service_fee_H21': ws['H21'].value,
            'tax_fee_H22': ws['H22'].value,
            'grand_total_H25': ws['H25'].value,
        })
    return out


def _find_header_col(headers: list[Any], wanted: set[str]) -> int | None:
    for idx, value in enumerate(headers, start=1):
        if str(value or '').strip() in wanted:
            return idx
    return None


def _find_total_row(ws) -> int:
    for row in range(ws.max_row, 1, -1):
        values = [str(cell.value or '').strip() for cell in ws[row]]
        if '合计' in values:
            return row
    return ws.max_row


def _cell_ref(col: int | None, row: int) -> str | None:
    if not col:
        return None
    return f'{get_column_letter(col)}{row}'


def _salary_plus_tax_formula(real_col: int | None, tax_col: int | None, row: int) -> str | None:
    refs = [_cell_ref(col, row) for col in (real_col, tax_col) if col]
    if not refs:
        return None
    return '+'.join(refs)


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description='Audit key UR workbook amount cells.')
    parser.add_argument('workbook', help='Generated UR workbook path')
    args = parser.parse_args(argv)

    result = audit_workbook(args.workbook)
    print(json.dumps(result, ensure_ascii=False, indent=2))
    return 0


if __name__ == '__main__':
    raise SystemExit(main())

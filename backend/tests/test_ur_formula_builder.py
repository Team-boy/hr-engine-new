from __future__ import annotations

import os
import sys

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.ur_db import dumps  # noqa: E402
from core.ur_formula_builder import URFormulaBuilder  # noqa: E402


def _builder(layout: dict | None = None) -> URFormulaBuilder:
    default_layout = {
        'canonical_by_col': {
            0: '姓名',
            1: '身份证号',
            10: '个税',
            11: '实发工资',
            12: '服务费',
        },
    }
    return URFormulaBuilder(lambda _data: layout or default_layout)


def _data() -> dict:
    return {
        'plan_items': [
            {
                'document_type': 'payroll_detail_total',
                'sheet_name': '合计发薪明细',
                'source_row_ids': dumps([1, 2, 3, 4]),
            },
            {
                'document_type': 'payroll_detail_split',
                'sheet_name': "安徽'睿远-发薪明细",
                'group_key': '安徽睿远',
                'source_row_ids': dumps([1, 2]),
            },
            {
                'document_type': 'payroll_detail_split',
                'sheet_name': '成都-发薪明细',
                'group_key': '成都',
                'source_row_ids': dumps([3, 4]),
            },
            {
                'document_type': 'external_payment',
                'sheet_name': '对外付款-山水落地发薪',
                'source_row_ids': dumps([5]),
            },
            {
                'document_type': 'internal_payment_total',
                'sheet_name': '转顾问-合计付款',
                'source_row_ids': dumps([3, 4]),
            },
            {
                'document_type': 'internal_payment_split',
                'sheet_name': '成都-付款',
                'source_row_ids': dumps([3, 4]),
            },
            {
                'document_type': 'dispatch_request',
                'sheet_name': '安徽睿远-发放申请',
                'source_row_ids': dumps([1, 2]),
            },
        ],
    }


def test_payment_notice_salary_total_formula_uses_total_detail_real_pay_plus_tax():
    formula = _builder().payment_notice_salary_total_formula(_data())

    assert formula == "='合计发薪明细'!L6+'合计发薪明细'!K6"


def test_dispatch_request_real_pay_formula_uses_real_pay_only():
    item = {
        'document_type': 'dispatch_request',
        'sheet_name': '安徽睿远-发放申请',
        'source_row_ids': dumps([1, 2]),
    }

    formula = _builder().detail_sum_formula(item, _data(), ('实发合计', '实发工资', '实发1'))

    assert formula == "='安徽''睿远-发薪明细'!L4"


def test_payment_and_invoice_wage_formula_uses_real_pay_plus_tax():
    item = {
        'document_type': 'internal_payment_total',
        'sheet_name': '转顾问-合计付款',
        'source_row_ids': dumps([3, 4]),
    }

    formula = _builder().detail_wage_formula(item, _data())

    assert formula == "='成都-发薪明细'!L4+'成都-发薪明细'!K4"


def test_detail_count_formula_uses_name_column_and_detail_total_shape():
    item = {
        'document_type': 'internal_payment_total',
        'sheet_name': '转顾问-合计付款',
        'source_row_ids': dumps([3, 4]),
    }

    formula = _builder().detail_count_formula(item, _data())

    assert formula == "=MAX(COUNTA('成都-发薪明细'!A:A)-2,0)"


def test_sheet_names_with_single_quotes_are_quoted_correctly():
    assert _builder().quoted_sheet_name("安徽'睿远-发薪明细") == "'安徽''睿远-发薪明细'"


def test_column_lookup_uses_actual_input_layout_mapping():
    layout = {
        'canonical_by_col': {
            3: '姓名',
            14: '个税',
            15: '实发合计',
        },
    }

    builder = _builder(layout)

    assert builder.column_letter_for_canonical(layout, ('实发合计', '实发工资')) == 'P'
    assert builder.column_letter_for_canonical(layout, ('个税',)) == 'O'


def test_missing_fields_return_none_without_raising():
    layout = {'canonical_by_col': {0: '姓名'}}
    builder = _builder(layout)
    item = {
        'document_type': 'dispatch_request',
        'sheet_name': '安徽睿远-发放申请',
        'source_row_ids': dumps([1, 2]),
    }

    assert builder.detail_sum_formula(item, _data(), ('实发合计', '实发工资')) is None
    assert builder.payment_notice_salary_total_formula(_data()) is None

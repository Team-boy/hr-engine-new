from __future__ import annotations

import os
import sys

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.ur_amount_builder import URAmountBuilder  # noqa: E402


def _rows() -> list[dict]:
    return [
        {
            'id': 1,
            'real_pay': 990,
            'tax': 10,
            'service_fee': 5,
            'input_service_fee': 12,
            'input_service_fee_present': 1,
        },
        {
            'id': 2,
            'real_pay': 1980,
            'tax': 20,
            'service_fee': 7,
            'input_service_fee': 8,
            'input_service_fee_present': 1,
        },
    ]


def test_basic_salary_amount_sources_use_existing_real_tax_wage_policy():
    builder = URAmountBuilder()
    rows = _rows()

    assert builder.real_pay_total(rows) == 2970
    assert builder.tax_total(rows) == 30
    assert builder.salary_plus_tax_total(rows) == 3000
    assert builder.payment_notice_salary_total(rows) == 3000
    assert builder.dispatch_request_amount(rows) == 2970
    assert builder.payment_sheet_salary_subtotal(rows) == 3000
    assert builder.invoice_sheet_salary_subtotal(rows) == 3000


def test_payment_notice_service_fee_uses_input_service_only_when_present():
    builder = URAmountBuilder()

    assert builder.service_fee_total('payment_notice_home', 'all', _rows()) == 20
    assert builder.input_service_fee_present(_rows()) is True

    rows_without_input_service = [
        {
            'real_pay': 990,
            'tax': 10,
            'service_fee': 99,
            'input_service_fee': 0,
            'input_service_fee_present': 0,
        }
    ]

    assert builder.service_fee_total('payment_notice_home', 'all', rows_without_input_service) == 0
    assert builder.input_service_fee_present(rows_without_input_service) is False


def test_direct_consultant_location_keeps_regular_service_fee_source():
    builder = URAmountBuilder()
    snapshot = [{'pay_mode': '自发', 'location_short_name': '顾问'}]

    assert builder.service_fee_total('internal_payment_split', '顾问', _rows(), snapshot=snapshot) == 12
    assert builder.service_fee_total('dispatch_request', '顾问', _rows(), snapshot=snapshot) == 12


def test_transfer_total_uses_parent_fixed_fee_and_branch_split_has_no_service_fee():
    builder = URAmountBuilder()
    snapshot = [{'pay_mode': '转顾问', 'location_short_name': '成都'}]
    parent = {'service_fee_per_head': 15, 'tax_fee_rate': 0.1}

    assert builder.transfer_group_service_fee(_rows(), parent) == 30
    assert builder.service_fee_total(
        'internal_payment_total',
        '转顾问',
        _rows(),
        snapshot=snapshot,
        group_total_account=parent,
    ) == 30
    assert builder.service_fee_total(
        'invoice_total',
        '转顾问',
        _rows(),
        snapshot=snapshot,
        group_total_account=parent,
    ) == 30
    assert builder.service_fee_total('internal_payment_split', '成都', _rows(), snapshot=snapshot) == 0
    assert builder.service_fee_total('dispatch_request', '成都', _rows(), snapshot=snapshot) == 0


def test_transfer_total_tax_fee_includes_parent_service_fee_but_branch_split_is_zero():
    builder = URAmountBuilder()
    snapshot = [{'pay_mode': '转易优聘', 'location_short_name': '青岛'}]
    parent = {'service_fee_per_head': 15, 'tax_fee_rate': 0.1}

    assert builder.tax_fee_total(
        'internal_payment_total',
        _rows(),
        service_fee_total=30,
        tax_fee_rate=0.1,
    ) == 303
    assert builder.tax_fee_rate_for_item(
        'internal_payment_split',
        _rows(),
        snapshot=snapshot,
        group_total_account=parent,
    ) == 0
    assert builder.tax_fee_total(
        'internal_payment_split',
        _rows(),
        service_fee_total=0,
        tax_fee_rate=0,
    ) == 0


def test_existing_grand_total_policies_are_preserved():
    builder = URAmountBuilder()

    assert builder.grand_total_for_policy('payment_real_pay', 2970, 30, 3000, 20, 2) == 2970
    assert builder.grand_total_for_policy('detail_real_tax', 2970, 30, 3000, 20, 2) == 3000
    assert builder.grand_total_for_policy('dispatch_real_tax', 2970, 30, 3000, 20, 2) == 3000
    assert builder.grand_total_for_policy('invoice_real_tax_service_tax', 2970, 30, 3000, 20, 2) == 3022
    assert builder.grand_total_for_policy('external_real_tax_service', 2970, 30, 3000, 20, 2) == 3020

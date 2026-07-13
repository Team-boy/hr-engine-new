from __future__ import annotations

import os
import shutil
import sys
import tempfile

import pytest
from openpyxl import load_workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.ur_db import URDB  # noqa: E402
from core.ur_template_baseline import (  # noqa: E402
    DOCUMENT_TEMPLATE_SHEETS,
    EXPECTED_SHEET_ORDER,
    extract_template_baseline,
    validate_template_baseline,
)
from core.ur_template_versions import DEFAULT_TEMPLATE, URTemplateVersionService  # noqa: E402


def test_ur_template_baseline_matches_current_customer_template():
    assert DEFAULT_TEMPLATE.name == '公司账单使用模板-初版5.26.xlsx'

    issues = validate_template_baseline(DEFAULT_TEMPLATE)
    assert issues == []

    baseline = extract_template_baseline(DEFAULT_TEMPLATE)
    assert baseline['sheet_order'] == EXPECTED_SHEET_ORDER
    assert baseline['template_sheets']['payment_notice_home'] == '首页-付款通知模板'
    assert DOCUMENT_TEMPLATE_SHEETS['invoice_total'] == '转我司公司B-总开票模板'

    home = baseline['sheets']['首页-付款通知模板']
    assert home['header_cells'] == {
        'B15': '序号',
        'C15': '开票内容',
        'D15': '费用列项',
        'E15': '费用明细',
        'F15': '月份',
        'G15': '人次',
        'H15': '金额',
        'I15': '备注',
    }
    assert home['key_cells']['E23'] == '工资小计'
    assert home['formula_cells']['F8'] == '=H30'
    assert home['formula_cells']['H26'] == '=ROUND(SUM(H16:H25)*G26,2)'


def test_ur_template_version_registration_rejects_template_that_breaks_baseline():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
    ):
        broken_template = os.path.join(tmp_dir, '公司账单使用模板-初版5.26-broken.xlsx')
        shutil.copyfile(DEFAULT_TEMPLATE, broken_template)

        wb = load_workbook(broken_template)
        try:
            wb['首页-付款通知模板']['E23'] = '实发工资'
            wb.save(broken_template)
        finally:
            wb.close()

        service = URTemplateVersionService(URDB(tmp_db.name))
        with pytest.raises(ValueError, match='输出模板不符合当前基准'):
            service.register_template(broken_template, version_name='broken-template')


def test_ur_template_version_registration_returns_baseline_snapshot():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db:
        service = URTemplateVersionService(URDB(tmp_db.name))
        result = service.register_template(DEFAULT_TEMPLATE, version_name='baseline-template')

        assert result['baseline_issues'] == []
        assert result['baseline']['sheet_order'] == EXPECTED_SHEET_ORDER
        assert result['version']['sheet_names'] == EXPECTED_SHEET_ORDER

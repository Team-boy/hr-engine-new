from __future__ import annotations

import os
import sys
import tempfile

from openpyxl import Workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)
ROOT = os.path.dirname(BACKEND)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_db import URDB  # noqa: E402
from core.ur_document_planner import URDocumentPlanner  # noqa: E402
from core.ur_master_data import DEFAULT_INTERNAL_FILE, URMasterDataService  # noqa: E402


def test_import_master_data_from_latest_docs():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp:
        db = URDB(tmp.name)
        svc = URMasterDataService(db)

        result = svc.import_from_files(version_name='test-master')
        locations = svc.list_locations(result['version_id'])
        issues = svc.list_validation_issues(result['version_id'])

        assert result['location_count'] == 42
        assert DEFAULT_INTERNAL_FILE.name == '副本我司发薪地统计6.1.xlsx'
        assert result['validation_summary']['error_count'] == 0
        assert issues
        assert all(i['severity'] != 'error' for i in issues)
        assert any(l['location_short_name'] == '小友落地发薪' and l['external_payment_enabled'] for l in locations)
        assert any(l['pay_mode'] == '转易优聘' and l['payment_total_enabled'] for l in locations)


def test_master_data_versions_can_be_activated():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp:
        db = URDB(tmp.name)
        svc = URMasterDataService(db)

        v1 = svc.import_from_files(version_name='v1')
        v2 = svc.import_from_files(version_name='v2', activate=False)

        assert svc.active_version()['id'] == v1['version_id']

        activated = svc.activate_version(v2['version_id'])

        assert activated['version']['id'] == v2['version_id']
        assert activated['version']['status'] == 'active'
        assert svc.active_version()['id'] == v2['version_id']
        versions = svc.list_versions()
        assert next(v for v in versions if v['id'] == v1['version_id'])['status'] == 'inactive'


def _write_xlsx(path, headers, rows):
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def test_master_data_validation_detects_required_quality_issues():
    internal_headers = [
        '公司名称',
        '银行',
        '账号',
        '账户性质',
        '适用性',
        '发薪地全称',
        '发薪地简称',
        '发薪方式',
        '付款单1-合计',
        '开票单-合计',
        '付款单2-拆分',
        '发放申请单',
        '发薪明细',
        '人事管理费用-服务费/人',
        '人事管理费用-税费/人 (计算公式)',
        '人事管理费用-税费/人 (税率)',
    ]
    external_headers = [
        '公司名称',
        '银行',
        '账号',
        '账户性质',
        '适用性',
        '发薪地全称',
        '发薪地简称',
        '对外付款单',
        '发薪明细',
    ]

    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.TemporaryDirectory() as tmp_dir:
        internal_file = os.path.join(tmp_dir, 'internal.xlsx')
        external_file = os.path.join(tmp_dir, 'external.xlsx')
        _write_xlsx(internal_file, internal_headers, [
            ['测试公司A', '测试银行', '', '基本户', '适用', '测试发薪地', '测试简称', '转易优聘', '是', '否', '是', '否', '是', 10, '', 0.06],
            ['测试公司A', '测试银行', '123456', '基本户', '适用', '测试发薪地', '测试简称', '转易优聘', '否', '否', '是', '否', '是', 10, '', 0.06],
        ])
        _write_xlsx(external_file, external_headers, [
            ['外部公司', '外部银行', '999999', '基本户', '适用', '外部发薪地', '外部简称', '是', '是'],
        ])

        svc = URMasterDataService(URDB(tmp_db.name))
        result = svc.import_from_files(internal_file, external_file, version_name='bad-master')
        issues = svc.list_validation_issues(result['version_id'])
        codes = {issue['code'] for issue in issues}

        assert result['validation_summary']['error_count'] == 3
        assert 'missing_bank_account' in codes
        assert 'duplicate_location_full_name' not in codes
        assert 'duplicate_location_short_name' in codes


def test_batch_preview_and_document_plan_uses_master_service_fee():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp:
        db = URDB(tmp.name)
        master = URMasterDataService(db)
        version = master.import_from_files(version_name='test-master')

        processor = URBatchProcessor(db)
        source = os.path.join(ROOT, 'data', 'templates', '工资输入范本-6.5.xlsx')
        batch = processor.create_batch_from_file(
            source,
            '工资输入范本-6.5.xlsx',
            calculation_mode='passthrough',
            master_version_id=version['version_id'],
        )
        preview = processor.preview(batch['batch_id'])

        assert preview['summary']['row_count'] >= 900
        assert preview['summary']['error_count'] == 0
        assert preview['summary']['total_real_pay'] > 0

        plan = URDocumentPlanner(db).build_plan(batch['batch_id'])
        types = {item['document_type'] for item in plan['items']}

        assert 'salary_total' in types
        assert 'tax_cumulative_total' in types
        assert 'payroll_detail_total' in types
        assert 'payment_notice_home' in types
        assert 'external_payment' in types
        assert 'internal_payment_total' in types
        assert 'internal_payment_split' in types
        assert 'invoice_total' in types
        assert 'dispatch_request' in types
        invoice_items = [item for item in plan['items'] if item['document_type'] == 'invoice_total']
        assert invoice_items
        assert all(item['amount_policy'] == 'invoice_real_tax_service_tax' for item in invoice_items)

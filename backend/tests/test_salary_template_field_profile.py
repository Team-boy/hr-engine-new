from __future__ import annotations

import os
import sys
import tempfile

from openpyxl import Workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.adapters import salary_template_adapter as adapter  # noqa: E402
from core.salary_field_mapping import DEFAULT_MAPPING_FILE, SalaryFieldMappingService  # noqa: E402
from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_db import URDB  # noqa: E402
from core.ur_master_data import URMasterDataService  # noqa: E402


def _write_profiled_workbook(
    path: str,
    *,
    client_profile: str = '',
    include_taxable_profile_column: bool = True,
) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', '非规范客户'])
    ws.append(['客户全称', '非规范客户有限公司'])
    ws.append(['服务周期', '2026-05'])
    if client_profile:
        ws.append(['工资字段规范', client_profile])

    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行'])
    ws.append(['安徽睿远', '自发', '安徽睿远人力资源服务有限公司', '1', '银行'])

    ws = wb.create_sheet('工资总表')
    headers = ['姓名', '身份证号', '合计', '养老个人', '医疗个人', '失业个人']
    values = ['张三', 'ID001', 10000, 300, 80, 20]
    if include_taxable_profile_column:
        headers.append('报税工资')
        values.append(10000)
    headers.extend(['个税', '实发工资', '发薪地'])
    values.extend([100, 9500, '安徽睿远'])
    ws.append(headers)
    ws.append(values)
    wb.save(path)


def test_adapter_uses_frontend_field_profile_before_client_info_choice():
    with tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp:
        _write_profiled_workbook(tmp.name, client_profile='UR门店')

        data = adapter.read(
            tmp.name,
            field_profile='融通司机',
            field_mapping_service=SalaryFieldMappingService(mapping_file=DEFAULT_MAPPING_FILE),
        )
        salary = data['salaries'][0]

        assert data['field_profile']['selected'] == '融通司机'
        assert data['field_profile']['source'] == 'frontend'
        assert data['field_profile']['matched'] is True
        assert salary['姓名'] == '张三'
        assert salary['应发合计'] == 10000
        assert salary['养老_个人'] == 300
        assert salary['医疗_个人'] == 80
        assert salary['失业_个人'] == 20


def test_batch_upload_returns_frontend_field_profile_metadata():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _write_profiled_workbook(tmp_xlsx.name)
        db = URDB(tmp_db.name)
        master = URMasterDataService(db).import_from_files(version_name='field-profile-master')

        batch = URBatchProcessor(db).create_batch_from_file(
            tmp_xlsx.name,
            'field-profile.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
            field_profile='融通司机',
        )
        preview = URBatchProcessor(db).preview(batch['batch_id'])

        assert batch['field_profile']['selected'] == '融通司机'
        assert batch['field_profile']['source'] == 'frontend'
        assert batch['field_profile']['matched'] is True
        assert preview['summary']['field_profile_name'] == '融通司机'
        assert preview['summary']['field_profile_source'] == 'frontend'
        assert preview['rows_preview'][0]['name'] == '张三'
        assert preview['rows_preview'][0]['taxable_salary'] == 10000


def test_batch_upload_warns_when_profile_source_header_is_missing():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _write_profiled_workbook(tmp_xlsx.name, include_taxable_profile_column=False)
        db = URDB(tmp_db.name)
        master = URMasterDataService(db).import_from_files(version_name='field-profile-master')

        batch = URBatchProcessor(db).create_batch_from_file(
            tmp_xlsx.name,
            'field-profile.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
            field_profile='融通司机',
        )
        preview = URBatchProcessor(db).preview(batch['batch_id'])

        assert batch['field_profile']['selected'] == '融通司机'
        assert any(
            issue['code'] == 'adapter_warning'
            and '融通司机' in issue['message']
            and '报税工资' in issue['message']
            for issue in preview['issues']
        )

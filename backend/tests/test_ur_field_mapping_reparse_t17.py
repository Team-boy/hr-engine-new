from __future__ import annotations

import asyncio
import os
import sys
import tempfile

from openpyxl import Workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from api import ur_api  # noqa: E402
from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_db import URDB  # noqa: E402
from core.ur_field_mapping import URFieldMappingVersionService  # noqa: E402
from core.ur_master_data import URMasterDataService  # noqa: E402


def _write_mapping(path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(['范本', '姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    ws.append(['标准A', '姓名', '身份证号', '报税工资', '个税', '实发工资', '发薪地'])
    ws.append(['标准B', '姓名', '身份证号', '本月计税工资', '税额', '到账金额', '发薪地'])
    wb.save(path)


def _write_salary(path: str) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', 'T17客户'])
    ws.append(['客户全称', 'T17客户有限公司'])
    ws.append(['服务周期', '2026-05'])
    ws.append(['工资字段规范', '标准A'])

    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行'])
    ws.append(['安徽睿远', '自发', '安徽睿远人力资源服务有限公司', '1', '银行'])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '本月计税工资', '税额', '到账金额', '发薪地'])
    ws.append(['张三', 'ID001', 12000, 300, 11700, '安徽睿远'])
    wb.save(path)


def test_t17_reparse_batch_accepts_explicit_field_profile_and_keeps_original_batch():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as mapping_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        _write_mapping(mapping_file.name)
        _write_salary(salary_file.name)
        db = URDB(tmp_db.name)
        field_mapping = URFieldMappingVersionService(db).import_from_file(
            mapping_file.name,
            version_name='t17-field-map',
        )
        master = URMasterDataService(db).import_from_files(version_name='t17-master')
        processor = URBatchProcessor(db)

        old_batch = processor.create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        old_preview = processor.preview(old_batch['batch_id'])
        old_detail = {
            item['standard_field']: item
            for item in old_preview['field_mapping_details']
        }['本月计税工资']

        reparsed = processor.reparse_batch(old_batch['batch_id'], field_profile='标准B')
        new_preview = processor.preview(reparsed['batch_id'])
        new_detail = {
            item['standard_field']: item
            for item in new_preview['field_mapping_details']
        }['本月计税工资']

        assert reparsed['source_batch_id'] == old_batch['batch_id']
        assert reparsed['batch_id'] != old_batch['batch_id']
        assert reparsed['reparse_mode'] == 'manual_field_profile'
        assert old_preview['summary']['field_profile_name'] == '标准A'
        assert old_preview['summary']['field_profile_source'] == 'client_info'
        assert old_detail['status'] == 'fallback_alias'
        assert new_preview['batch']['source_batch_id'] == old_batch['batch_id']
        assert new_preview['batch']['reparse_mode'] == 'manual_field_profile'
        assert new_preview['summary']['field_mapping_version_id'] == field_mapping['version_id']
        assert new_preview['summary']['field_profile_name'] == '标准B'
        assert new_preview['summary']['field_profile_source'] == 'frontend'
        assert new_detail['status'] == 'matched'
        assert new_detail['resolution_source'] == 'profile'
        assert new_detail['configured_source_header'] == '本月计税工资'
        assert new_preview['salary_actual_fields'] == ['姓名', '身份证号', '本月计税工资', '税额', '到账金额', '发薪地']
        assert {'standard_field': '本月计税工资', 'source_field': '本月计税工资'} in new_preview['field_mapping_expected_fields']
        assert new_preview['summary']['generation_blocked'] is False


def test_t17_reparse_api_accepts_field_profile_form_value(monkeypatch):
    calls: list[tuple[int, str | None]] = []

    class FakeProcessor:
        def reparse_batch(self, batch_id: int, field_profile: str | None = None):
            calls.append((batch_id, field_profile))
            return {
                'batch_id': 22,
                'source_batch_id': batch_id,
                'reparse_mode': 'manual_field_profile',
                'error_count': 0,
                'warning_count': 0,
            }

    monkeypatch.setattr(ur_api, 'URBatchProcessor', lambda: FakeProcessor())

    result = asyncio.run(ur_api.reparse_batch(11, field_profile='标准B'))

    assert result['status'] == 'success'
    assert result['batch_id'] == 22
    assert calls == [(11, '标准B')]

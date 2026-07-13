from __future__ import annotations

import os
import sys
import tempfile
import asyncio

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


def _write_field_mapping(path: str, *, duplicate: bool = True) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(['范本', '姓名', '身份证号', '本月计税工资', '个税', '实发合计', '重大医疗个人', '公积金个人', '发薪地'])
    ws.append(['标准A', '姓名', '身份证号', '报税工资', '个人所得税', '实发工资', '公积金个人', '公积金个人', '发薪地'])
    if duplicate:
        ws.append(['标准A', '姓名', '身份证号', '报税工资', '个税', '实发合计', '重大医疗个人', '公积金个人', '发薪地'])
    else:
        ws.append(['标准B', '姓名', '身份证号', '本月计税工资', '个税', '实发合计', '重大医疗个人', '公积金个人', '发薪地'])
    wb.save(path)


def _write_profiled_salary(path: str) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', '字段规范客户'])
    ws.append(['客户全称', '字段规范客户有限公司'])
    ws.append(['服务周期', '2026-05'])
    ws.append(['工资字段规范', '标准A'])

    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行'])
    ws.append(['安徽睿远', '自发', '安徽睿远人力资源服务有限公司', '1', '银行'])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '报税工资', '个税', '实发工资', '发薪地'])
    ws.append(['张三', 'ID001', 12345, 100, 12245, '安徽睿远'])
    wb.save(path)


def _write_mapping_detail_salary(path: str) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', '字段规范客户'])
    ws.append(['客户全称', '字段规范客户有限公司'])
    ws.append(['服务周期', '2026-05'])
    ws.append(['工资字段规范', '标准A'])

    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行'])
    ws.append(['安徽睿远', '自发', '安徽睿远人力资源服务有限公司', '1', '银行'])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '本月计税工资', '个税', '实发工资', '发薪地'])
    ws.append(['张三', 'ID001', 12345, 100, 12245, '安徽睿远'])
    wb.save(path)


def _write_suspicious_mapping_hit_salary(path: str) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', '字段规范客户'])
    ws.append(['客户全称', '字段规范客户有限公司'])
    ws.append(['服务周期', '2026-05'])
    ws.append(['工资字段规范', '标准A'])

    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行'])
    ws.append(['安徽睿远', '自发', '安徽睿远人力资源服务有限公司', '1', '银行'])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '报税工资', '个人所得税', '实发工资', '公积金个人', '发薪地'])
    ws.append(['张三', 'ID001', 12345, 100, 12245, 88, '安徽睿远'])
    wb.save(path)


def _write_reparse_mapping(path: str, taxable_header: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(['范本', '姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    ws.append(['标准A', '姓名', '身份证号', taxable_header, '个税', '实发合计', '发薪地'])
    wb.save(path)


def test_field_mapping_import_persists_version_profiles_mappings_and_issues():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _write_field_mapping(tmp_xlsx.name)
        service = URFieldMappingVersionService(URDB(tmp_db.name))

        result = service.import_from_file(tmp_xlsx.name, version_name='field-map-v1')
        versions = service.list_versions()
        profiles = service.list_profiles(result['version_id'])
        mapping = service.get_mapping('标准A', result['version_id'])
        issues = service.list_validation_issues(result['version_id'])
        issue_codes = {issue['code'] for issue in issues}

        assert result['version_id']
        assert result['profile_count'] == 2
        assert result['mapping_count'] >= 10
        assert versions[0]['version_name'] == 'field-map-v1'
        assert versions[0]['profile_count'] == 2
        assert '标准A' in profiles
        assert mapping['本月计税工资'] == '报税工资'
        assert 'duplicate_profile_name' in issue_codes
        assert 'duplicate_source_field' in issue_codes
        assert 'suspicious_field_mapping' not in issue_codes


def test_field_mapping_api_import_lists_versions_and_issues(monkeypatch):
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _write_field_mapping(tmp_xlsx.name, duplicate=False)
        service = URFieldMappingVersionService(URDB(tmp_db.name), default_file=tmp_xlsx.name)
        monkeypatch.setattr(ur_api, 'URFieldMappingVersionService', lambda: service)

        imported = asyncio.run(ur_api.import_field_mapping(version_name='api-field-map'))
        version_id = imported['version_id']

        versions = asyncio.run(ur_api.list_field_mapping_versions())
        issues = asyncio.run(ur_api.list_field_mapping_version_issues(version_id))

        assert imported['status'] == 'success'
        assert versions['versions'][0]['version_name'] == 'api-field-map'
        assert versions['versions'][0]['status'] == 'active'
        assert not any(issue['code'] == 'suspicious_field_mapping' for issue in issues['issues'])


def test_batch_upload_uses_active_field_mapping_version_from_same_database():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as mapping_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        _write_field_mapping(mapping_file.name, duplicate=False)
        _write_profiled_salary(salary_file.name)
        db = URDB(tmp_db.name)
        field_mapping = URFieldMappingVersionService(db).import_from_file(
            mapping_file.name,
            version_name='active-field-map',
        )
        master = URMasterDataService(db).import_from_files(version_name='field-map-upload-master')

        batch = URBatchProcessor(db).create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        preview = URBatchProcessor(db).preview(batch['batch_id'])

        assert batch['field_profile']['selected'] == '标准A'
        assert batch['field_profile']['source'] == 'client_info'
        assert batch['field_profile']['version_id'] == field_mapping['version_id']
        assert preview['summary']['field_mapping_version_id'] == field_mapping['version_id']
        assert preview['rows_preview'][0]['taxable_salary'] == 12345


def test_preview_returns_salary_field_mapping_details_for_profile_alias_and_missing_fields():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as mapping_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        _write_field_mapping(mapping_file.name, duplicate=False)
        _write_mapping_detail_salary(salary_file.name)
        db = URDB(tmp_db.name)
        URFieldMappingVersionService(db).import_from_file(mapping_file.name, version_name='active-field-map')
        master = URMasterDataService(db).import_from_files(version_name='field-map-detail-master')

        batch = URBatchProcessor(db).create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        preview = URBatchProcessor(db).preview(batch['batch_id'])
        details = {item['standard_field']: item for item in preview['field_mapping_details']}

        assert details['姓名']['resolution_source'] == 'profile'
        assert details['姓名']['resolved_header'] == '姓名'
        assert details['本月计税工资']['configured_source_header'] == '报税工资'
        assert details['本月计税工资']['resolution_source'] == 'alias'
        assert details['本月计税工资']['status'] == 'fallback_alias'
        assert details['本月计税工资']['resolved_header'] == '本月计税工资'
        assert details['实发合计']['status'] == 'matched'
        assert details['实发合计']['resolution_source'] == 'profile'
        assert details['开户银行']['status'] == 'missing'
        assert preview['summary']['field_mapping_detail_count'] == len(preview['field_mapping_details'])
        assert preview['summary']['field_mapping_missing_count'] >= 1


def test_upload_warns_only_when_suspicious_field_mapping_hits_actual_salary_header():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as mapping_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        _write_field_mapping(mapping_file.name, duplicate=False)
        _write_suspicious_mapping_hit_salary(salary_file.name)
        db = URDB(tmp_db.name)
        URFieldMappingVersionService(db).import_from_file(mapping_file.name, version_name='active-field-map')
        master = URMasterDataService(db).import_from_files(version_name='field-map-hit-master')

        batch = URBatchProcessor(db).create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )

        with db.connect() as conn:
            issues = conn.execute("""
                SELECT code, message
                FROM ur_validation_issues
                WHERE batch_id = ? AND code = 'adapter_warning'
            """, (batch['batch_id'],)).fetchall()

        messages = [row['message'] for row in issues]
        assert any('当前上传实际命中可疑映射：重大医疗_个人->公积金个人' in msg for msg in messages)


def test_reparse_batch_uses_original_file_and_current_active_field_mapping_version():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as old_mapping_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as new_mapping_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        _write_reparse_mapping(old_mapping_file.name, taxable_header='报税工资')
        _write_reparse_mapping(new_mapping_file.name, taxable_header='本月计税工资')
        _write_mapping_detail_salary(salary_file.name)
        db = URDB(tmp_db.name)
        old_mapping = URFieldMappingVersionService(db).import_from_file(
            old_mapping_file.name,
            version_name='old-field-map',
        )
        master = URMasterDataService(db).import_from_files(version_name='reparse-master')
        processor = URBatchProcessor(db)

        old_batch = processor.create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        old_preview = processor.preview(old_batch['batch_id'])
        old_details = {item['standard_field']: item for item in old_preview['field_mapping_details']}
        assert old_preview['summary']['field_mapping_version_id'] == old_mapping['version_id']
        assert old_details['本月计税工资']['status'] == 'fallback_alias'

        new_mapping = URFieldMappingVersionService(db).import_from_file(
            new_mapping_file.name,
            version_name='new-field-map',
        )
        reparsed = processor.reparse_batch(old_batch['batch_id'])
        new_preview = processor.preview(reparsed['batch_id'])
        new_details = {item['standard_field']: item for item in new_preview['field_mapping_details']}

        assert reparsed['source_batch_id'] == old_batch['batch_id']
        assert reparsed['batch_id'] != old_batch['batch_id']
        assert new_preview['summary']['field_mapping_version_id'] == new_mapping['version_id']
        assert new_details['本月计税工资']['status'] == 'matched'
        assert new_details['本月计税工资']['resolution_source'] == 'profile'
        assert new_preview['rows_preview'][0]['taxable_salary'] == 12345

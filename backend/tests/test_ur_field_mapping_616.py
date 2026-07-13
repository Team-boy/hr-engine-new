from __future__ import annotations

import asyncio
import os
import sys
import tempfile
from pathlib import Path

from openpyxl import Workbook, load_workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)
ROOT = os.path.dirname(BACKEND)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from api import ur_api  # noqa: E402
from core.salary_field_mapping import DEFAULT_MAPPING_FILE, SalaryFieldMappingService  # noqa: E402
from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_db import URDB  # noqa: E402
from core.ur_field_mapping import URFieldMappingVersionService  # noqa: E402
from core.ur_master_data import URMasterDataService  # noqa: E402


MAPPING_616 = Path(ROOT) / 'docs' / '规范字段6.16.xlsx'
REQUIRED_NEW_PROFILES = {'融通司机', '融通劳务', 'UR兼职', '柴门'}


def _profile_names(path: Path = MAPPING_616) -> list[str]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        return [
            str(row[0]).strip()
            for row in ws.iter_rows(min_row=2, values_only=True)
            if row and row[0]
        ]
    finally:
        wb.close()


def _write_old_mapping(path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(['范本', '姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    ws.append(['旧规范', '姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    wb.save(path)


def _write_salary(path: str, *, profile: str) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', '字段616客户'])
    ws.append(['客户全称', '字段616客户有限公司'])
    ws.append(['服务周期', '2026-06'])
    ws.append(['工资字段规范', profile])

    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行'])
    ws.append(['安徽睿远', '自发', '安徽睿远人力资源服务有限公司', '1', '银行'])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '报税工资', '个税代扣公司承担', '实发工资', '发薪地', '开户行', '银行卡号'])
    ws.append(['张三', 'ID001', 12000, 300, 11700, '安徽睿远', '招商银行', '622200'])
    wb.save(path)


def test_616_default_mapping_file_points_to_latest_spec_and_lists_new_profiles():
    assert DEFAULT_MAPPING_FILE == MAPPING_616

    profiles = _profile_names()
    assert len(profiles) == 17
    assert REQUIRED_NEW_PROFILES.issubset(set(profiles))

    service = SalaryFieldMappingService(mapping_file=DEFAULT_MAPPING_FILE)
    assert REQUIRED_NEW_PROFILES.issubset(set(service.list_profiles()))
    mapping = service.get_mapping('融通司机')
    assert mapping['姓名'] == '姓名'
    assert mapping['身份证号'] == '身份证号'
    assert mapping['本月计税工资'] == '报税工资'
    assert mapping['个税'] == '个税代扣公司承担'
    assert mapping['实发合计'] == '实发工资'


def test_616_import_activate_api_profiles_upload_and_reparse_use_latest_mapping(monkeypatch):
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as old_mapping_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        _write_old_mapping(old_mapping_file.name)
        _write_salary(salary_file.name, profile='旧规范')
        db = URDB(tmp_db.name)
        old_mapping = URFieldMappingVersionService(db).import_from_file(
            old_mapping_file.name,
            version_name='field-mapping-old',
        )
        master = URMasterDataService(db).import_from_files(version_name='field-616-master')
        processor = URBatchProcessor(db)
        old_batch = processor.create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        old_preview = processor.preview(old_batch['batch_id'])

        service = URFieldMappingVersionService(db)
        imported = service.import_from_file(
            MAPPING_616,
            version_name='field-mapping-20260616',
            activate=True,
        )
        active = service.active_version()
        active_profiles = service.list_profiles(imported['version_id'])

        monkeypatch.setattr(ur_api, 'SalaryFieldMappingService', lambda: SalaryFieldMappingService(db=db))
        api_profiles = asyncio.run(ur_api.list_field_profiles())['profiles']

        new_batch = processor.create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
            field_profile='融通司机',
        )
        new_preview = processor.preview(new_batch['batch_id'])
        details = {item['standard_field']: item for item in new_preview['field_mapping_details']}

        reparsed = processor.reparse_batch(old_batch['batch_id'], field_profile='融通司机')
        reparsed_preview = processor.preview(reparsed['batch_id'])

        assert old_preview['summary']['field_mapping_version_id'] == old_mapping['version_id']
        assert old_preview['summary']['field_profile_name'] == '旧规范'
        assert active['id'] == imported['version_id']
        assert active['source_file'] == str(MAPPING_616)
        assert len(active_profiles) == len(_profile_names())
        assert REQUIRED_NEW_PROFILES.issubset(set(active_profiles))
        assert REQUIRED_NEW_PROFILES.issubset(set(api_profiles))

        assert new_preview['summary']['field_mapping_version_id'] == imported['version_id']
        assert new_preview['summary']['field_profile_name'] == '融通司机'
        assert new_preview['summary']['field_profile_source'] == 'frontend'
        assert details['本月计税工资']['configured_source_header'] == '报税工资'
        assert details['本月计税工资']['status'] == 'matched'
        assert new_preview['rows_preview'][0]['taxable_salary'] == 12000

        assert reparsed['source_batch_id'] == old_batch['batch_id']
        assert reparsed['batch_id'] != old_batch['batch_id']
        assert reparsed_preview['summary']['field_mapping_version_id'] == imported['version_id']
        assert reparsed_preview['summary']['field_profile_name'] == '融通司机'
        assert reparsed_preview['batch']['source_batch_id'] == old_batch['batch_id']
        assert processor.preview(old_batch['batch_id'])['summary']['field_mapping_version_id'] == old_mapping['version_id']

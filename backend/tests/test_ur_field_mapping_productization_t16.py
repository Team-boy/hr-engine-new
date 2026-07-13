from __future__ import annotations

import os
import sys
import tempfile

from openpyxl import Workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.ur_acceptance_runner import URAcceptanceRunner  # noqa: E402
from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_db import URDB  # noqa: E402
from core.ur_document_planner import URDocumentPlanner  # noqa: E402
from core.ur_field_mapping import URFieldMappingVersionService  # noqa: E402
from core.ur_master_data import URMasterDataService  # noqa: E402
from core.ur_template_renderer import URTemplateRenderer  # noqa: E402


def _write_mapping(path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(['范本', '姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地', '开户银行'])
    ws.append(['标准A', '姓名', '身份证号', '报税工资', '个税', '实发工资', '发薪地', '开户行'])
    ws.append(['字段客户', '员工姓名', '证件号', '计税工资', '税额', '到账金额', '发薪地', '开户行'])
    wb.save(path)


def _write_salary(
    path: str,
    headers: list[str],
    row: list,
    *,
    client_short: str = '字段客户',
    client_profile: str = '标准A',
) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'
    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', client_short])
    ws.append(['客户全称', f'{client_short}有限公司'])
    ws.append(['服务周期', '2026-05'])
    if client_profile:
        ws.append(['工资字段规范', client_profile])

    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行'])
    ws.append(['安徽睿远', '自发', '安徽睿远人力资源服务有限公司', '1', '银行'])

    ws = wb.create_sheet('工资总表')
    ws.append(headers)
    ws.append(row)
    wb.save(path)


def _bootstrap(db: URDB, tmp_dir: str, mapping_path: str) -> int:
    URFieldMappingVersionService(db).import_from_file(mapping_path, version_name='t16-field-map')
    return URMasterDataService(db).import_from_files(version_name='t16-master')['version_id']


def test_t16_preview_exposes_structured_field_mapping_issues_for_profile_fallback():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as mapping_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        _write_mapping(mapping_file.name)
        _write_salary(
            salary_file.name,
            ['姓名', '身份证号', '本月计税工资', '个税', '实发工资', '发薪地'],
            ['张三', 'ID001', 12000, 300, 11700, '安徽睿远'],
        )
        db = URDB(tmp_db.name)
        master_version_id = _bootstrap(db, tmp_dir, mapping_file.name)

        batch = URBatchProcessor(db).create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master_version_id,
        )
        preview = URBatchProcessor(db).preview(batch['batch_id'])
        issues = preview['field_mapping_issues']
        issue = next(item for item in issues if item['code'] == 'configured_source_field_missing')

        assert issue['severity'] == 'warning'
        assert issue['profile_name'] == '标准A'
        assert issue['standard_field'] == '本月计税工资'
        assert issue['source_field'] == '报税工资'
        assert issue['blocking'] is False
        assert issue['rule_source'] == 'field_mapping'
        assert preview['field_mapping_summary']['warning_count'] >= 1
        assert preview['summary']['issue_warning_count'] >= preview['field_mapping_summary']['warning_count']
        assert preview['summary']['generation_blocked'] is False


def test_t16_ambiguous_salary_header_blocks_generation_and_output_validation():
    generated_paths: list[str] = []
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as mapping_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        _write_mapping(mapping_file.name)
        _write_salary(
            salary_file.name,
            ['姓名', '身份证号', '报税工资', '报税工资', '个税', '实发工资', '发薪地'],
            ['张三', 'ID001', 12000, 13000, 300, 11700, '安徽睿远'],
        )
        db = URDB(tmp_db.name)
        master_version_id = _bootstrap(db, tmp_dir, mapping_file.name)

        batch = URBatchProcessor(db).create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master_version_id,
        )
        preview = URBatchProcessor(db).preview(batch['batch_id'])

        assert preview['summary']['generation_blocked'] is True
        assert 'ambiguous_source_field' in preview['summary']['blocking_issue_codes']
        ambiguous = next(item for item in preview['field_mapping_issues'] if item['code'] == 'ambiguous_source_field')
        assert ambiguous['severity'] == 'error'
        assert ambiguous['blocking'] is True
        assert ambiguous['standard_field'] == '本月计税工资'
        assert ambiguous['source_field'] == '报税工资'

        URBatchProcessor(db).calculate_batch(batch['batch_id'])
        URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
        output = URTemplateRenderer(db).render_batch(batch['batch_id'])
        generated_paths.append(output['output_path'])

        validation = URAcceptanceRunner(db).latest_validation(batch['batch_id'])
        assert validation['status'] == 'failed'
        assert any(
            issue['rule_source'] == 'field_mapping'
            and issue['code'] == 'ambiguous_source_field'
            and issue['blocking']
            for issue in validation['issues']
        )

    for path in generated_paths:
        if os.path.exists(path):
            os.remove(path)

from __future__ import annotations

import os
import sys
import tempfile

import pytest
from openpyxl import Workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_db import URDB  # noqa: E402
from core.ur_document_planner import URDocumentPlanner  # noqa: E402
from core.ur_master_data import URMasterDataService  # noqa: E402
from core.ur_template_renderer import URTemplateRenderer  # noqa: E402
from core.ur_template_versions import URTemplateVersionService  # noqa: E402


def _write_xlsx(path: str, headers: list[str], rows: list[list]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def _write_salary(path: str, row_count: int = 3) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'
    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', 'T8客户'])
    ws.append(['客户全称', 'T8客户有限公司'])
    ws.append(['服务周期', '2026-05'])

    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行', '打款截止', '月度服务费', '月度残保金', '备注'])
    ws.append(['青岛分', '转易优聘', '青岛分公司', '1001', '银行', '', 0, 0, ''])
    ws.append(['小友落地发薪', '外付款', '小友公司', '2001', '银行', '', 0, 0, ''])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    for idx in range(row_count):
        location = '青岛分' if idx % 2 == 0 else '小友落地发薪'
        taxable = 1000 + idx
        tax = 10
        ws.append([f'员工{idx + 1}', f'ID{idx + 1:04d}', taxable, tax, taxable - tax, location])
    wb.save(path)


def _master(db: URDB, tmp_dir: str) -> int:
    internal_headers = [
        '公司名称', '银行', '账号', '账户性质', '适用性', '发薪地全称',
        '发薪地简称', '发薪方式', '付款单1-合计', '开票单-合计',
        '付款单2-拆分', '发放申请单', '发薪明细',
        '人事管理费用-服务费/人', '人事管理费用-税费/人 (计算公式)',
        '人事管理费用-税费/人 (税率)',
    ]
    external_headers = [
        '公司名称', '银行', '账号', '账户性质', '适用性', '发薪地全称',
        '发薪地简称', '对外付款单', '发薪明细',
    ]
    internal_file = os.path.join(tmp_dir, 'internal.xlsx')
    external_file = os.path.join(tmp_dir, 'external.xlsx')
    _write_xlsx(internal_file, internal_headers, [
        ['青岛分公司', '银行', '1001', '基本户', '适用', '青岛分', '青岛分', '转易优聘', '是', '否', '是', '是', '是', 5, '', 0.06],
    ])
    _write_xlsx(external_file, external_headers, [
        ['小友公司', '银行', '2001', '基本户', '适用', '小友落地发薪', '小友落地发薪', '是', '是'],
    ])
    return URMasterDataService(db).import_from_files(
        internal_file,
        external_file,
        version_name='t8-master',
    )['version_id']


def test_t8_template_version_is_recorded_on_outputs():
    generated_paths: list[str] = []
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        db = URDB(tmp_db.name)
        version_id = _master(db, tmp_dir)
        _write_salary(salary_file.name)

        template_service = URTemplateVersionService(db)
        template = template_service.ensure_active_default()
        assert template['id']
        assert template['sheet_names']

        processor = URBatchProcessor(db)
        batch = processor.create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=version_id,
        )
        processor.calculate_batch(batch['batch_id'])
        URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)

        output = URTemplateRenderer(db).render_batch(batch['batch_id'])
        generated_paths.append(output['output_path'])
        outputs = URTemplateRenderer(db).list_outputs(batch['batch_id'])['outputs']
        versions = template_service.list_versions()

        assert output['template_version_id'] == template['id']
        assert outputs[0]['template_version_id'] == template['id']
        assert outputs[0]['template_version_name'] == template['version_name']
        assert versions[0]['output_count'] == 1

    for path in generated_paths:
        if os.path.exists(path):
            os.remove(path)


def test_t8_invalid_master_version_fails_before_batch_parse():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        db = URDB(tmp_db.name)
        _write_salary(salary_file.name, row_count=1)

        with pytest.raises(ValueError, match='主数据版本不存在'):
            URBatchProcessor(db).create_batch_from_file(
                salary_file.name,
                'salary.xlsx',
                calculation_mode='passthrough',
                master_version_id=999,
            )


def test_t8_acceptance_sample_covers_larger_payroll_flow():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        db = URDB(tmp_db.name)
        version_id = _master(db, tmp_dir)
        _write_salary(salary_file.name, row_count=200)

        processor = URBatchProcessor(db)
        batch = processor.create_batch_from_file(
            salary_file.name,
            'large-salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=version_id,
        )
        calc = processor.calculate_batch(batch['batch_id'])
        plan = URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)

        assert batch['row_count'] == 200
        assert calc['ok_count'] == 200
        assert calc['error_count'] == 0
        assert plan['summary']['total_employee_count'] == 200
        assert plan['item_count'] >= 8

from __future__ import annotations

import os
import sys
import tempfile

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


def _write_xlsx(path: str, headers: list[str], rows: list[list]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def _write_salary(path: str) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'
    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', 'T7客户'])
    ws.append(['客户全称', 'T7客户有限公司'])
    ws.append(['服务周期', '2026-05'])

    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行', '打款截止', '月度服务费', '月度残保金', '备注'])
    ws.append(['小友落地发薪', '外付款', '小友落地发薪', '2', '银行', '', 0, 0, ''])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    ws.append(['员工A', 'ID001', 1000, None, 990, '小友落地发薪'])
    wb.save(path)


def test_t7_end_to_end_frontend_flow_supports_history_and_regenerate():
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

    generated_paths: list[str] = []
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        internal_file = os.path.join(tmp_dir, 'internal.xlsx')
        external_file = os.path.join(tmp_dir, 'external.xlsx')
        _write_xlsx(internal_file, internal_headers, [])
        _write_xlsx(external_file, external_headers, [
            ['小友公司', '银行', '2001', '基本户', '适用', '小友落地发薪', '小友落地发薪', '是', '是'],
        ])
        _write_salary(salary_file.name)

        db = URDB(tmp_db.name)
        master = URMasterDataService(db)
        version = master.import_from_files(internal_file, external_file, version_name='t7-master')
        assert master.list_versions()[0]['status'] == 'active'

        processor = URBatchProcessor(db)
        batch = processor.create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=version['version_id'],
        )
        preview = processor.preview(batch['batch_id'])
        assert preview['summary']['row_count'] == 1
        assert preview['summary']['issue_warning_count'] == 1

        calc = processor.calculate_batch(batch['batch_id'])
        assert calc['status'] == 'calculated'
        assert calc['total_tax'] == 10
        assert calc['total_real_pay'] == 990

        plan = URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
        assert plan['item_count'] >= 6

        renderer = URTemplateRenderer(db)
        first_output = renderer.render_batch(batch['batch_id'])
        second_output = renderer.render_batch(batch['batch_id'])
        generated_paths.extend([first_output['output_path'], second_output['output_path']])

        outputs = renderer.list_outputs(batch['batch_id'])['outputs']
        assert len(outputs) == 2

        batches = processor.list_batches(limit=5)
        assert batches[0]['id'] == batch['batch_id']
        assert batches[0]['row_count'] == 1
        assert batches[0]['output_count'] == 2
        assert batches[0]['total_tax'] == 10
        assert batches[0]['total_real_pay'] == 990

    for path in generated_paths:
        if os.path.exists(path):
            os.remove(path)

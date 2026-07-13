from __future__ import annotations

import os
import sys
import tempfile

from openpyxl import load_workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_db import URDB  # noqa: E402
from core.ur_document_planner import URDocumentPlanner  # noqa: E402
from core.ur_master_data import URMasterDataService  # noqa: E402
from core.ur_template_baseline import validate_rendered_form_fidelity  # noqa: E402
from core.ur_template_renderer import URTemplateRenderer  # noqa: E402
from core.ur_template_versions import DEFAULT_TEMPLATE  # noqa: E402
from tests.test_ur_output_regression_t13 import (  # noqa: E402
    EXTERNAL_HEADERS,
    INTERNAL_HEADERS,
    SALARY_HEADERS,
    _write_salary_workbook,
    _write_xlsx,
)


def _font_rgb(cell) -> str | None:
    color = cell.font.color
    if not color:
        return None
    if color.type == 'rgb' and color.rgb:
        return str(color.rgb).upper()
    return f'{color.type}:{getattr(color, color.type, "")}'.upper()


def _render_t14_workbook() -> str:
    with (
        tempfile.NamedTemporaryFile(suffix='.db', delete=False) as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False) as salary_file,
    ):
        internal_file = os.path.join(tmp_dir, 'internal.xlsx')
        external_file = os.path.join(tmp_dir, 'external.xlsx')
        _write_xlsx(internal_file, INTERNAL_HEADERS, [
            [
                '安徽睿远人力资源服务有限公司', '安徽银行', '1000', '基本户', '适用',
                '安徽睿远人力资源服务有限公司', '安徽睿远', '自发',
                '否', '否', '否', '否', '否', 0, '', 0,
            ],
            [
                '睿远人力资源顾问（上海）有限公司', '顾问总行', '9001', '基本户', '适用',
                '睿远人力资源顾问（上海）有限公司', '顾问', '自发',
                '否', '否', '否', '否', '否', 5, '', 0,
            ],
            [
                '上海易优聘人力资源有限公司', '易优聘总行', '9002', '基本户', '适用',
                '上海易优聘人力资源有限公司', '易优聘', '自发',
                '否', '否', '否', '否', '否', 6, '', 0,
            ],
            [
                '顾问苏州分公司', '苏州银行', '2001', '一般户', '适用',
                '顾问苏州分公司', '苏州', '转顾问',
                '是', '是', '是', '是', '是', 0, '', 0,
            ],
            [
                '顾问西安分公司', '西安银行', '2002', '一般户', '适用',
                '顾问西安分公司', '西安', '转顾问',
                '是', '是', '是', '是', '是', 0, '', 0,
            ],
            [
                '易优聘青岛分公司', '青岛银行', '3001', '一般户', '适用',
                '易优聘青岛分公司', '青岛', '转易优聘',
                '是', '是', '是', '是', '是', 0, '', 0,
            ],
        ])
        _write_xlsx(external_file, EXTERNAL_HEADERS, [
            [
                '山水江河（北京）人力资源管理有限公司', '北京银行', '4001', '基本户',
                '适用', '山水落地发薪', '山水落地发薪', '是', '是',
            ],
        ])
        _write_salary_workbook(salary_file.name)

        db = URDB(tmp_db.name)
        version = URMasterDataService(db).import_from_files(
            internal_file,
            external_file,
            version_name='t14-master',
        )
        processor = URBatchProcessor(db)
        batch = processor.create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=version['version_id'],
        )
        processor.calculate_batch(batch['batch_id'])
        URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
        output = URTemplateRenderer(db).render_batch(batch['batch_id'])
        return output['output_path']


def test_t14_rendered_forms_preserve_customer_template_regions():
    output_path = _render_t14_workbook()
    try:
        wb = load_workbook(output_path, data_only=False)
        try:
            assert wb.sheetnames == [
                '付款通知',
                '工资总表',
                '累计个税总表',
                '合计发薪明细',
                '对外付款-山水落地发薪',
                '山水落地发薪-发薪明细',
                '转顾问-合计付款',
                '转顾问-合计开票',
                '苏州-付款',
                '苏州-发放申请',
                '苏州-发薪明细',
                '西安-付款',
                '西安-发放申请',
                '西安-发薪明细',
                '转易优聘-合计付款',
                '转易优聘-合计开票',
                '青岛-付款',
                '青岛-发放申请',
                '青岛-发薪明细',
            ]
            assert not any(name in wb.sheetnames for name in {
                '顾问-合计付款', '顾问-合计开票',
                '易优聘-合计付款', '易优聘-合计开票',
                '苏州-合计付款', '苏州-合计开票',
                '西安-合计付款', '西安-合计开票',
                '青岛-合计付款', '青岛-合计开票',
            })
        finally:
            wb.close()

        issues = validate_rendered_form_fidelity(
            output_path,
            DEFAULT_TEMPLATE,
            [
                {
                    'output_sheet': '付款通知',
                    'template_sheet': '首页-付款通知模板',
                    'region': 'B15:I30',
                    'editable_cells': [
                        'F23', 'G23', 'H23', 'F25', 'G25', 'H25',
                    ],
                },
                {
                    'output_sheet': '对外付款-山水落地发薪',
                    'template_sheet': '对外付款-付款模板',
                    'region': 'B15:I21',
                    'editable_cells': [
                        'C16', 'C17', 'C18', 'C19', 'C20',
                        'E16', 'E17', 'E18', 'E19', 'E20',
                        'H16', 'H17', 'H18', 'H19', 'H20',
                    ],
                },
                {
                    'output_sheet': '转顾问-合计付款',
                    'template_sheet': '转我司公司B-总付款模板',
                    'region': 'B15:I25',
                    'editable_cells': [
                        'G16', 'H16', 'G17', 'H17', 'G18', 'H18',
                        'G19', 'H19', 'G20', 'H20', 'G21', 'H21', 'G22',
                    ],
                },
                {
                    'output_sheet': '转顾问-合计开票',
                    'template_sheet': '转我司公司B-总开票模板',
                    'region': 'B15:I25',
                    'editable_cells': [
                        'G16', 'H16', 'G17', 'H17', 'G18', 'H18',
                        'G19', 'H19', 'G20', 'H20', 'G21', 'H21', 'G22',
                    ],
                },
                {
                    'output_sheet': '转易优聘-合计付款',
                    'template_sheet': '转我司公司B-总付款模板',
                    'region': 'B15:I25',
                    'editable_cells': [
                        'G16', 'H16', 'G17', 'H17', 'G18', 'H18',
                        'G19', 'H19', 'G20', 'H20', 'G21', 'H21', 'G22',
                    ],
                },
                {
                    'output_sheet': '转易优聘-合计开票',
                    'template_sheet': '转我司公司B-总开票模板',
                    'region': 'B15:I25',
                    'editable_cells': [
                        'G16', 'H16', 'G17', 'H17', 'G18', 'H18',
                        'G19', 'H19', 'G20', 'H20', 'G21', 'H21', 'G22',
                    ],
                },
                {
                    'output_sheet': '苏州-付款',
                    'template_sheet': '我司B转B1-付款模板',
                    'region': 'B15:I25',
                    'editable_cells': [
                        'G16', 'H16', 'G17', 'H17', 'G18', 'H18',
                        'G19', 'H19', 'G20', 'H20', 'G21', 'H21', 'G22',
                    ],
                },
                {
                    'output_sheet': '苏州-发放申请',
                    'template_sheet': '发放申请模板统一使用',
                    'region': 'B15:H21',
                    'editable_cells': [
                        'C16', 'C17', 'C18', 'C19', 'C20',
                        'E16', 'E17', 'E18', 'E19', 'E20',
                        'G16', 'G17', 'G18', 'G19', 'G20', 'H16',
                    ],
                },
            ],
        )

        assert issues == []

        wb = load_workbook(output_path, data_only=False)
        try:
            for sheet in ('工资总表', '合计发薪明细', '苏州-发薪明细', '青岛-发薪明细'):
                assert [cell.value for cell in wb[sheet][1]] == SALARY_HEADERS
        finally:
            wb.close()
    finally:
        if os.path.exists(output_path):
            os.remove(output_path)


def test_t14_rendered_workbook_uses_black_font_color_for_all_values():
    output_path = _render_t14_workbook()
    try:
        wb = load_workbook(output_path, data_only=False)
        try:
            non_black = []
            for ws in wb.worksheets:
                for row in ws.iter_rows():
                    for cell in row:
                        if cell.value in (None, ''):
                            continue
                        rgb = _font_rgb(cell)
                        if rgb not in {'FF000000', '000000'}:
                            non_black.append(f'{ws.title}!{cell.coordinate}={rgb}')
            assert non_black == []
        finally:
            wb.close()
    finally:
        if os.path.exists(output_path):
            os.remove(output_path)

from __future__ import annotations

import os
import sys
import tempfile

from openpyxl import Workbook, load_workbook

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


INTERNAL_HEADERS = [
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

EXTERNAL_HEADERS = [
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

SALARY_HEADERS = [
    '姓名',
    '身份证号',
    '养老公司',
    '医疗公司',
    '失业公司',
    '生育公司',
    '工伤公司',
    '重大医疗公司',
    '社保公司小计',
    '本月计税工资',
    '个税',
    '实发合计',
    '发薪地',
]


def _write_xlsx(path: str, headers: list[str], rows: list[list]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def _write_business_salary(path: str) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', 'T17回归客户'])
    ws.append(['客户全称', 'T17回归客户有限公司'])
    ws.append(['服务周期', '2026-05'])
    ws.append(['付款通知公司控制', '安徽睿远人力资源服务有限公司'])
    ws.append(['制表人', '制表A'])
    ws.append(['部门审核', '部门B'])
    ws.append(['财务审核', '财务C'])
    ws.append(['总经办', '总经D'])

    ws = wb.create_sheet('发薪渠道')
    ws.append([
        '发薪地', '发薪方式', '收款户名', '收款账号', '开户行',
        '打款截止', '月度服务费', '月度残保金', '备注',
    ])
    ws.append(['安徽睿远', '自发', '安徽睿远人力资源服务有限公司', '1000', '安徽银行', '', 0, 0, ''])
    ws.append(['顾问', '自发', '睿远人力资源顾问（上海）有限公司', '9001', '顾问总行', '', 0, 0, ''])
    ws.append(['苏州', '转顾问', '顾问苏州分公司', '2001', '苏州银行', '', 0, 0, ''])
    ws.append(['青岛', '转易优聘', '易优聘青岛分公司', '3001', '青岛银行', '', 0, 0, ''])
    ws.append(['山水落地发薪', '外付款', '山水江河（北京）人力资源管理有限公司', '4001', '北京银行', '', 0, 0, ''])

    ws = wb.create_sheet('工资总表')
    ws.append(SALARY_HEADERS)
    for row in [
        ['自发员工', 'ID000', 10, 20, 1, 2, 3, 4, 40, 800, 8, 792, '安徽睿远'],
        ['顾问员工', 'ID001', 10, 20, 1, 2, 3, 4, 40, 900, 9, 891, '顾问'],
        ['顾问苏州员工', 'ID002', 10, 20, 1, 2, 3, 4, 40, 1000, 10, 990, '苏州'],
        ['易优聘青岛员工', 'ID003', 12, 22, 3, 4, 5, 6, 52, 3000, 30, 2970, '青岛'],
        ['对外山水员工', 'ID004', 13, 23, 4, 5, 6, 7, 58, 4000, 40, 3960, '山水落地发薪'],
    ]:
        ws.append(row)
    wb.save(path)


def _write_field_mapping(path: str) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(['范本', '姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    ws.append(['标准A', '姓名', '身份证号', '报税工资', '个税', '实发工资', '发薪地'])
    ws.append(['标准B', '姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    wb.save(path)


def _write_mapping_salary(path: str, headers: list[str], row: list, profile: str = '标准A') -> None:
    wb = Workbook()
    wb.active.title = '使用说明'
    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', 'T17字段客户'])
    ws.append(['客户全称', 'T17字段客户有限公司'])
    ws.append(['服务周期', '2026-05'])
    ws.append(['工资字段规范', profile])
    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行'])
    ws.append(['安徽睿远', '自发', '安徽睿远人力资源服务有限公司', '1', '银行'])
    ws = wb.create_sheet('工资总表')
    ws.append(headers)
    ws.append(row)
    wb.save(path)


def test_t17_real_xlsx_regression_covers_core_document_rules():
    generated_paths: list[str] = []
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        internal_file = os.path.join(tmp_dir, 'internal.xlsx')
        external_file = os.path.join(tmp_dir, 'external.xlsx')
        _write_xlsx(internal_file, INTERNAL_HEADERS, [
            ['安徽睿远人力资源服务有限公司', '安徽银行', '1000', '基本户', '适用', '安徽睿远人力资源服务有限公司', '安徽睿远', '自发', '否', '否', '否', '是', '是', 0, '', 0],
            ['睿远人力资源顾问（上海）有限公司', '顾问总行', '9001', '基本户', '适用', '睿远人力资源顾问（上海）有限公司', '顾问', '自发', '否', '否', '否', '是', '是', 5, '', 0],
            ['上海易优聘人力资源有限公司', '易优聘总行', '9002', '基本户', '适用', '上海易优聘人力资源有限公司', '易优聘', '自发', '否', '否', '否', '否', '否', 6, '', 0],
            ['顾问苏州分公司', '苏州银行', '2001', '一般户', '适用', '顾问苏州分公司', '苏州', '转顾问', '是', '是', '是', '是', '是', 0, '', 0],
            ['易优聘青岛分公司', '青岛银行', '3001', '一般户', '适用', '易优聘青岛分公司', '青岛', '转易优聘', '是', '是', '是', '是', '是', 0, '', 0],
        ])
        _write_xlsx(external_file, EXTERNAL_HEADERS, [
            ['山水江河（北京）人力资源管理有限公司', '北京银行', '4001', '基本户', '适用', '山水落地发薪', '山水落地发薪', '是', '是'],
        ])
        _write_business_salary(salary_file.name)

        db = URDB(tmp_db.name)
        master = URMasterDataService(db).import_from_files(internal_file, external_file, version_name='t17-real-master')
        processor = URBatchProcessor(db)
        batch = processor.create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        preview = processor.preview(batch['batch_id'])
        assert preview['salary_actual_fields'] == SALARY_HEADERS
        assert preview['summary']['generation_blocked'] is False

        processor.calculate_batch(batch['batch_id'])
        plan = URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
        output = URTemplateRenderer(db).render_batch(batch['batch_id'])
        generated_paths.append(output['output_path'])
        validation = URAcceptanceRunner(db).latest_validation(batch['batch_id'])

        wb = load_workbook(output['output_path'], data_only=False)
        try:
            plan_sheet_names = [item['sheet_name'] for item in plan['items']]
            assert wb.sheetnames == plan_sheet_names
            assert validation['status'] == 'passed'

            for required in [
                '付款通知',
                '工资总表',
                '累计个税总表',
                '合计发薪明细',
                '安徽睿远-发放申请',
                '顾问-发放申请',
                '对外付款-山水落地发薪',
                '山水落地发薪-发薪明细',
                '转顾问-合计付款',
                '转顾问-合计开票',
                '苏州-付款',
                '苏州-发放申请',
                '苏州-发薪明细',
                '转易优聘-合计付款',
                '转易优聘-合计开票',
                '青岛-付款',
                '青岛-发放申请',
                '青岛-发薪明细',
            ]:
                assert required in wb.sheetnames

            assert wb['付款通知']['A1'].value == '安徽睿远人力资源服务有限公司'
            assert wb['付款通知']['A2'].value == 'T17回归客户202605 付款通知单'
            assert wb['工资总表'][1][:len(SALARY_HEADERS)]
            assert [cell.value for cell in wb['工资总表'][1][:len(SALARY_HEADERS)]] == SALARY_HEADERS
            assert [cell.value for cell in wb['苏州-发薪明细'][1][:len(SALARY_HEADERS)]] == SALARY_HEADERS
            assert wb['转顾问-合计付款']['A1'].value == '安徽睿远人力资源服务有限公司'
            assert wb['转顾问-合计付款']['K8'].value == '户名：睿远人力资源顾问（上海）有限公司'
            assert wb['转顾问-合计开票']['K9'].value == '银行账号：9001'
            assert wb['苏州-付款']['A1'].value == '睿远人力资源顾问（上海）有限公司'
            assert wb['苏州-付款']['A2'].value == '顾问苏州分公司  T17回归客户202605 （付款）'
            assert wb['苏州-付款']['K8'].value == '户名：顾问苏州分公司'
            assert wb['苏州-发放申请']['A1'].value == '顾问苏州分公司'
            assert wb['转易优聘-合计付款']['K8'].value == '户名：上海易优聘人力资源有限公司'
            assert wb['青岛-付款']['A1'].value == '上海易优聘人力资源有限公司'
            assert wb['青岛-发放申请']['A1'].value == '易优聘青岛分公司'
            assert wb['对外付款-山水落地发薪']['K8'].value == '账户：山水江河（北京）人力资源管理有限公司'
        finally:
            wb.close()

    for path in generated_paths:
        if os.path.exists(path):
            os.remove(path)


def test_t17_real_xlsx_field_mapping_warning_and_blocking_cases():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as mapping_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as fallback_salary_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as duplicate_salary_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as missing_salary_file,
    ):
        _write_field_mapping(mapping_file.name)
        _write_mapping_salary(
            fallback_salary_file.name,
            ['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'],
            ['张三', 'ID001', 12000, 300, 11700, '安徽睿远'],
            profile='标准A',
        )
        _write_mapping_salary(
            duplicate_salary_file.name,
            ['姓名', '身份证号', '报税工资', '报税工资', '个税', '实发合计', '发薪地'],
            ['李四', 'ID002', 12000, 13000, 300, 11700, '安徽睿远'],
            profile='标准A',
        )
        _write_mapping_salary(
            missing_salary_file.name,
            ['姓名', '身份证号', '个税', '实发合计', '发薪地'],
            ['王五', 'ID003', 300, 11700, '安徽睿远'],
            profile='标准B',
        )

        db = URDB(tmp_db.name)
        URFieldMappingVersionService(db).import_from_file(mapping_file.name, version_name='t17-real-field-map')
        master = URMasterDataService(db).import_from_files(version_name='t17-real-field-master')
        processor = URBatchProcessor(db)

        fallback = processor.create_batch_from_file(
            fallback_salary_file.name,
            'fallback.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        duplicate = processor.create_batch_from_file(
            duplicate_salary_file.name,
            'duplicate.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )
        missing = processor.create_batch_from_file(
            missing_salary_file.name,
            'missing.xlsx',
            calculation_mode='passthrough',
            master_version_id=master['version_id'],
        )

        fallback_preview = processor.preview(fallback['batch_id'])
        duplicate_preview = processor.preview(duplicate['batch_id'])
        missing_preview = processor.preview(missing['batch_id'])

        assert fallback_preview['summary']['generation_blocked'] is False
        assert any(issue['code'] == 'configured_source_field_missing' for issue in fallback_preview['field_mapping_issues'])
        assert duplicate_preview['summary']['generation_blocked'] is True
        assert 'ambiguous_source_field' in duplicate_preview['summary']['blocking_issue_codes']
        assert missing_preview['summary']['generation_blocked'] is True
        assert 'missing_required_field_mapping' in missing_preview['summary']['blocking_issue_codes']

from __future__ import annotations

import os
import sys
import tempfile

from openpyxl import Workbook, load_workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_db import URDB, dumps  # noqa: E402
from core.ur_document_planner import URDocumentPlanner  # noqa: E402
from core.ur_master_data import URMasterDataService  # noqa: E402
from core.ur_template_renderer import URTemplateRenderer, _billing_month, _client_billing_label  # noqa: E402
from core.ur_template_versions import DEFAULT_TEMPLATE  # noqa: E402

SALARY_HEADERS = [
    '姓名', '身份证号', '养老\n（公司）', '医疗\n（公司）',
    '失业\n（公司）', '生育\n（公司）', '工伤\n（公司）',
    '重大医疗\n（公司）', '社保公司小计',
    '本月计税工资', '个税', '实发合计', '发薪地',
]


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
    ws.append(['客户简称', 'T6客户'])
    ws.append(['客户全称', 'T6客户有限公司'])
    ws.append(['服务周期', '2026-05-16 00:00:00'])
    ws.append(['付款通知公司控制', '上海易优聘人力资源有限公司'])
    ws.append(['发薪日', '25日'])
    ws.append(['服务费税率', '5%'])
    ws.append(['制表人', '制表甲'])
    ws.append(['部门审核', '部门乙'])
    ws.append(['财务审核', '财务丙'])
    ws.append(['总经办', '总经丁'])

    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行', '打款截止', '月度服务费', '月度残保金', '备注'])
    ws.append(['青岛分', '转易优聘', '青岛分', '1', '银行', '', 0, 0, ''])
    ws.append(['小友落地发薪', '外付款', '小友落地发薪', '2', '银行', '', 0, 0, ''])

    ws = wb.create_sheet('工资总表')
    ws.append(SALARY_HEADERS)
    ws.append(['员工A', 'ID001', 10, 20, 1, 2, 3, 4, 40, 1000, 10, 990, '青岛分'])
    ws.append(['员工B', 'ID002', 11, 21, 2, 3, 4, 5, 46, 2000, None, 1980, '小友落地发薪'])
    wb.save(path)


def _write_payment_notice_service_salary(path: str, service_header: str | None = None) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'
    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', '服务费客户'])
    ws.append(['客户全称', '服务费客户有限公司'])
    ws.append(['服务周期', '2026-05'])
    ws.append(['服务费税率', '5%'])

    ws = wb.create_sheet('发薪渠道')
    ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行', '打款截止', '月度服务费', '月度残保金', '备注'])
    ws.append(['池州', '自发', '池州公司', '8888', '池州银行', '', 0, 0, ''])

    ws = wb.create_sheet('工资总表')
    headers = ['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地']
    rows = [
        ['员工A', 'ID001', 1000, 10, 990, '池州'],
        ['员工B', 'ID002', 2000, 20, 1980, '池州'],
    ]
    if service_header:
        headers.insert(5, service_header)
        rows[0].insert(5, 12)
        rows[1].insert(5, 8)
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def _render_payment_notice_service_case(service_header: str | None) -> tuple[dict, str]:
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

    tmp_db = tempfile.NamedTemporaryFile(suffix='.db', delete=False)
    tmp_db.close()
    tmp_dir = tempfile.TemporaryDirectory()
    salary_file = tempfile.NamedTemporaryFile(suffix='.xlsx', delete=False)
    salary_file.close()
    internal_file = os.path.join(tmp_dir.name, 'internal.xlsx')
    external_file = os.path.join(tmp_dir.name, 'external.xlsx')
    _write_xlsx(internal_file, internal_headers, [
        ['池州公司', '池州银行', '8888', '基本户', '适用', '池州', '池州', '自发', '否', '否', '否', '否', '否', 99, '', 0],
    ])
    _write_xlsx(external_file, external_headers, [])
    _write_payment_notice_service_salary(salary_file.name, service_header)

    db = URDB(tmp_db.name)
    version = URMasterDataService(db).import_from_files(internal_file, external_file, version_name='service-master')
    processor = URBatchProcessor(db)
    batch = processor.create_batch_from_file(
        salary_file.name,
        'salary.xlsx',
        calculation_mode='passthrough',
        master_version_id=version['version_id'],
    )
    processor.calculate_batch(batch['batch_id'])
    plan = URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
    output = URTemplateRenderer(db).render_batch(batch['batch_id'])
    return {
        'db_path': tmp_db.name,
        'tmp_dir': tmp_dir,
        'salary_path': salary_file.name,
        'plan': plan,
        'output': output,
    }, output['output_path']


def test_t6_payday_notice_text_prefers_payment_day_over_payday_company_name():
    wb = Workbook()
    ws = wb.active
    ws['B5'] = '根据贵公司与我公司所签订的服务协议，请贵公司在本月发薪日之前按照下列表格内容支付相关款项.'

    URTemplateRenderer()._fill_payday_notice_text(ws, {
        '发薪日': '池州创铭景宏服务外包有限公司',
        '付款日': 15,
    })

    assert ws['B5'].value == '根据贵公司与我公司所签订的服务协议，请贵公司在本月15日之前按照下列表格内容支付相关款项.'


def test_t6_detail_formulas_recognize_real_pay_header_named_real_salary():
    wb = Workbook()
    wb.active.title = '使用说明'
    wb.create_sheet('客户信息')
    wb.create_sheet('发薪渠道')
    ws = wb.create_sheet('工资总表')
    ws.append([
        '序号', '门店', '岗位', '姓名', '身份证号', '手机号', '开户行', '卡号',
        '应税工资', '养老个人', '医疗个人', '失业个人', '公积金个人',
        '应发工资', '个税', '实发工资', '服务费含税', '备注', '发薪地',
    ])
    ws.append([
        1, '门店A', '岗位A', '员工A', 'ID001', '13800000000', '银行', '卡号',
        1000, 0, 0, 0, 0, 1000, 10, 990, 148, '', '成都',
    ])

    with tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file:
        wb.save(salary_file.name)
        renderer = URTemplateRenderer(URDB(':memory:'))
        layout = renderer._read_input_salary_layout(salary_file.name)
        data = {
            'input_file': {'saved_path': salary_file.name},
            'plan_items': [
                {
                    'document_type': 'payroll_detail_split',
                    'sheet_name': '成都-发薪明细',
                    'source_row_ids': dumps([1]),
                },
            ],
        }
        item = {
            'document_type': 'dispatch_request',
            'sheet_name': '成都-发放申请',
            'source_row_ids': dumps([1]),
        }

        real_formula = renderer._detail_sum_formula(item, data, ('实发合计', '实发工资', '实发1'))
        wage_formula = renderer._detail_wage_formula(item, data)

    assert layout['canonical_by_col'][15] == '实发合计'
    assert real_formula == "='成都-发薪明细'!P3"
    assert wage_formula == "='成都-发薪明细'!P3+'成都-发薪明细'!O3"


def test_t6_detail_total_label_uses_actual_name_column_when_not_first_column():
    wb = Workbook()
    ws = wb.active
    renderer = URTemplateRenderer()
    layout = {
        'headers': [
            '序号', '门店', '岗位', '姓名', '身份证号', '应税工资',
            '个税', '实发工资', '服务费含税', '发薪地',
        ],
        'canonical_by_col': {
            3: '姓名',
            4: '身份证号',
            6: '个税',
            7: '实发合计',
            8: '服务费含税',
            9: '发薪地',
        },
    }
    ws.append(layout['headers'])
    ws.append([1, '门店A', '店员', '张三', 'ID001', 1000, 10, 990, 20, '成都'])

    renderer._append_salary_detail_total_row(ws, layout, 1)

    assert ws['D3'].value == '合计'
    assert ws['G3'].value == '=SUM(G2:G2)'
    assert ws['H3'].value == '=SUM(H2:H2)'
    assert ws['I3'].value == '=SUM(I2:I2)'


def test_t6_transfer_service_fee_uses_plan_fixed_fee_not_salary_detail_service_column():
    wb = Workbook()
    wb.active.title = '使用说明'
    wb.create_sheet('客户信息')
    wb.create_sheet('发薪渠道')
    salary_ws = wb.create_sheet('工资总表')
    salary_ws.append([
        '序号', '门店', '岗位', '姓名', '身份证号', '应税工资',
        '个税', '实发工资', '服务费含税', '发薪地',
    ])
    salary_ws.append([1, '门店A', '店员', '张三', 'ID001', 1000, 10, 990, 999, '成都'])

    with tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file:
        wb.save(salary_file.name)
        renderer = URTemplateRenderer(URDB(':memory:'))
        data = {
            'batch': {'client_short': 'T6客户', 'service_period': '2026-05'},
            'input_file': {'saved_path': salary_file.name},
            'client_info': {},
            'cooperation_mode': {},
            'payroll_by_id': {},
            'plan_items': [
                {
                    'document_type': 'payroll_detail_split',
                    'sheet_name': '成都-发薪明细',
                    'group_key': '成都',
                    'source_row_ids': dumps([1]),
                    'employee_count': 1,
                },
            ],
        }

        total_item = {
            'document_type': 'internal_payment_total',
            'sheet_name': '转顾问-合计付款',
            'group_key': '转顾问',
            'template_sheet': '转我司公司B-总付款模板',
            'employee_count': 1,
            'wage_total': 1000,
            'real_pay_total': 990,
            'tax_total': 10,
            'service_fee_total': 30,
            'tax_fee_total': 0,
            'source_row_ids': dumps([1]),
        }
        split_item = {
            'document_type': 'internal_payment_split',
            'sheet_name': '成都-付款',
            'group_key': '成都',
            'template_sheet': '我司B转B1-付款模板',
            'employee_count': 1,
            'wage_total': 1000,
            'real_pay_total': 990,
            'tax_total': 10,
            'service_fee_total': 0,
            'tax_fee_total': 0,
            'source_row_ids': dumps([1]),
        }

        template_wb = load_workbook(DEFAULT_TEMPLATE, data_only=False)
        try:
            renderer._render_form_sheet(template_wb, total_item, data, set(template_wb.sheetnames))
            renderer._render_form_sheet(template_wb, split_item, data, set(template_wb.sheetnames))

            total_ws = template_wb['转顾问-合计付款']
            assert total_ws['H19'].value == "='成都-发薪明细'!H3+'成都-发薪明细'!G3"
            assert total_ws['G21'].value == "=MAX(COUNTA('成都-发薪明细'!D:D)-2,0)"
            assert total_ws['H21'].value == 30

            split_ws = template_wb['成都-付款']
            assert split_ws['H19'].value == "='成都-发薪明细'!H3+'成都-发薪明细'!G3"
            assert split_ws['G21'].value in (None, '')
            assert split_ws['H21'].value in (None, '')
        finally:
            template_wb.close()


def test_t6_external_payment_service_fee_uses_plan_not_salary_detail_service_column():
    wb = Workbook()
    wb.active.title = '使用说明'
    wb.create_sheet('客户信息')
    wb.create_sheet('发薪渠道')
    salary_ws = wb.create_sheet('工资总表')
    salary_ws.append([
        '序号', '门店', '岗位', '姓名', '身份证号', '应税工资',
        '个税', '实发工资', '服务费含税', '发薪地',
    ])
    salary_ws.append([1, '门店A', '店员', '张三', 'ID001', 1000, 10, 990, 999, '山水'])

    with tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file:
        wb.save(salary_file.name)
        renderer = URTemplateRenderer(URDB(':memory:'))
        data = {
            'batch': {'client_short': 'T6客户', 'service_period': '2026-05'},
            'input_file': {'saved_path': salary_file.name},
            'client_info': {},
            'cooperation_mode': {},
            'payroll_by_id': {},
            'plan_items': [
                {
                    'document_type': 'payroll_detail_split',
                    'sheet_name': '山水-发薪明细',
                    'group_key': '山水',
                    'source_row_ids': dumps([1]),
                    'employee_count': 1,
                },
            ],
        }
        item = {
            'document_type': 'external_payment',
            'sheet_name': '对外付款-山水',
            'group_key': '山水',
            'template_sheet': '对外付款模板',
            'employee_count': 1,
            'wage_total': 1000,
            'real_pay_total': 990,
            'tax_total': 10,
            'service_fee_total': 0,
            'tax_fee_total': 0,
            'source_row_ids': dumps([1]),
        }

        template_wb = load_workbook(DEFAULT_TEMPLATE, data_only=False)
        try:
            renderer._render_form_sheet(template_wb, item, data, set(template_wb.sheetnames))

            ws = template_wb['对外付款-山水']
            assert ws['H18'].value == 0
        finally:
            template_wb.close()


def test_t6_payment_notice_uses_salary_service_fee_when_column_exists():
    ctx, output_path = _render_payment_notice_service_case('服务费')
    try:
        home = next(item for item in ctx['plan']['items'] if item['document_type'] == 'payment_notice_home')
        assert home['service_fee_total'] == 20
        assert home['input_service_fee_present'] == 1

        wb = load_workbook(output_path, data_only=False)
        try:
            ws = wb['付款通知']
            assert ws['G25'].value == 2
            assert ws['H25'].value == 20
        finally:
            wb.close()
    finally:
        ctx['tmp_dir'].cleanup()
        os.unlink(ctx['db_path'])
        os.unlink(ctx['salary_path'])


def test_t6_payment_notice_uses_salary_service_fee_including_tax_as_service_fee():
    ctx, output_path = _render_payment_notice_service_case('服务费含税')
    try:
        home = next(item for item in ctx['plan']['items'] if item['document_type'] == 'payment_notice_home')
        assert home['service_fee_total'] == 20
        assert home['input_service_fee_present'] == 1

        wb = load_workbook(output_path, data_only=False)
        try:
            assert wb['付款通知']['H25'].value == 20
        finally:
            wb.close()
    finally:
        ctx['tmp_dir'].cleanup()
        os.unlink(ctx['db_path'])
        os.unlink(ctx['salary_path'])


def test_t6_payment_notice_leaves_service_fee_blank_when_salary_has_no_service_fee_column():
    ctx, output_path = _render_payment_notice_service_case(None)
    try:
        home = next(item for item in ctx['plan']['items'] if item['document_type'] == 'payment_notice_home')
        assert home['service_fee_total'] == 0
        assert home['input_service_fee_present'] == 0

        wb = load_workbook(output_path, data_only=False)
        try:
            ws = wb['付款通知']
            assert ws['F25'].value in (None, '')
            assert ws['G25'].value in (None, '')
            assert ws['H25'].value in (None, '')
        finally:
            wb.close()
    finally:
        ctx['tmp_dir'].cleanup()
        os.unlink(ctx['db_path'])
        os.unlink(ctx['salary_path'])


def test_t6_renderer_generates_workbook_from_document_plan_and_records_output():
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

    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        internal_file = os.path.join(tmp_dir, 'internal.xlsx')
        external_file = os.path.join(tmp_dir, 'external.xlsx')
        _write_xlsx(internal_file, internal_headers, [
            ['池州创铭景宏服务外包有限公司', '池州银行', '8888', '基本户', '适用', '池州创铭景宏服务外包有限公司', '池州', '自发', '否', '否', '否', '否', '否', '', '', ''],
            ['易优聘总公司', '总行', '9999', '基本户', '适用', '上海易优聘人力资源有限公司', '易优聘', '自发', '否', '否', '否', '否', '否', 5, '', ''],
            ['青岛分公司', '银行', '1001', '基本户', '适用', '青岛分', '青岛分', '转易优聘', '是', '是', '是', '是', '是', '', '', 0],
        ])
        _write_xlsx(external_file, external_headers, [
            ['小友公司', '银行', '2001', '基本户', '适用', '小友落地发薪', '小友落地发薪', '是', '是'],
        ])
        _write_salary(salary_file.name)

        db = URDB(tmp_db.name)
        version = URMasterDataService(db).import_from_files(internal_file, external_file, version_name='t6-master')
        processor = URBatchProcessor(db)
        batch = processor.create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=version['version_id'],
        )
        processor.calculate_batch(batch['batch_id'])
        URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)

        renderer = URTemplateRenderer(db)
        output = renderer.render_batch(batch['batch_id'])
        try:
            assert os.path.exists(output['output_path'])
            assert output['sheet_count'] >= 8
            assert output['template_version_name']
            outputs = renderer.list_outputs(batch['batch_id'])['outputs']
            assert outputs[0]['filename'] == output['filename']

            wb = load_workbook(output['output_path'], data_only=False)
            template_wb = load_workbook(DEFAULT_TEMPLATE, data_only=False)
            try:
                assert DEFAULT_TEMPLATE.name == '公司账单使用模板-初版5.26.xlsx'
                assert '工资总表' in wb.sheetnames
                assert '累计个税总表' in wb.sheetnames
                assert '合计发薪明细' in wb.sheetnames
                assert any(name.startswith('对外付款-') for name in wb.sheetnames)
                assert not any(name.endswith('模板') for name in wb.sheetnames)
                assert wb.sheetnames == [
                    '付款通知',
                    '工资总表',
                    '累计个税总表',
                    '合计发薪明细',
                    '对外付款-小友落地发薪',
                    '小友落地发薪-发薪明细',
                    '转易优聘-合计付款',
                    '转易优聘-合计开票',
                    '青岛分-付款',
                    '青岛分-发放申请',
                    '青岛分-发薪明细',
                ]
                ws = wb['工资总表']
                assert [cell.value for cell in ws[1]] == SALARY_HEADERS
                assert ws['A2'].value == '员工A'
                headers = {cell.value: cell.column for cell in ws[1]}
                assert ws.cell(3, headers['养老\n（公司）']).value == 11
                assert ws.cell(3, headers['医疗\n（公司）']).value == 21
                assert ws.cell(3, headers['失业\n（公司）']).value == 2
                assert ws.cell(3, headers['生育\n（公司）']).value == 3
                assert ws.cell(3, headers['工伤\n（公司）']).value == 4
                assert ws.cell(3, headers['重大医疗\n（公司）']).value == 5
                assert ws.cell(3, headers['社保公司小计']).value == 46
                assert ws.cell(3, headers['个税']).value == 20
                assert ws.cell(3, headers['实发合计']).value == 1980
                assert '最终个税' not in headers

                detail_ws = wb['合计发薪明细']
                assert [cell.value for cell in detail_ws[1]] == SALARY_HEADERS
                detail_headers = {cell.value: cell.column for cell in detail_ws[1]}
                assert detail_ws.cell(3, detail_headers['个税']).value == 20
                assert detail_ws.cell(4, detail_headers['姓名']).value == '合计'
                assert detail_ws.cell(4, detail_headers['个税']).value == '=SUM(K2:K3)'
                assert detail_ws.cell(4, detail_headers['实发合计']).value == '=SUM(L2:L3)'
                qingdao_detail_ws = wb['青岛分-发薪明细']
                assert qingdao_detail_ws['A2'].value == '员工A'
                assert qingdao_detail_ws.cell(2, detail_headers['发薪地']).value == '青岛分'
                assert qingdao_detail_ws.max_row == 3
                assert qingdao_detail_ws.cell(3, detail_headers['姓名']).value == '合计'
                assert qingdao_detail_ws.cell(3, detail_headers['个税']).value == '=SUM(K2:K2)'
                assert qingdao_detail_ws.cell(3, detail_headers['实发合计']).value == '=SUM(L2:L2)'
                external_detail_ws = wb['小友落地发薪-发薪明细']
                assert external_detail_ws['A2'].value == '员工B'
                assert external_detail_ws.cell(2, detail_headers['发薪地']).value == '小友落地发薪'
                assert external_detail_ws.max_row == 3
                assert external_detail_ws.cell(3, detail_headers['姓名']).value == '合计'
                assert external_detail_ws.cell(3, detail_headers['个税']).value == '=SUM(K2:K2)'
                assert external_detail_ws.cell(3, detail_headers['实发合计']).value == '=SUM(L2:L2)'

                home_ws = wb['付款通知']
                assert home_ws['A1'].value == '上海易优聘人力资源有限公司'
                assert home_ws['A2'].value == 'T6客户202605 付款通知单'
                assert home_ws['B5'].value == '根据贵公司与我公司所签订的服务协议，请贵公司在本月25日之前按照下列表格内容支付相关款项.'
                assert home_ws['C35'].value == '制表甲'
                assert home_ws['F35'].value == '部门乙'
                assert home_ws['I35'].value == '财务丙'
                assert home_ws['L35'].value == '总经丁'
                assert home_ws['C16'].value == '增值税专票'
                assert home_ws['E16'].value == '社 保(企业小计)'
                assert home_ws['H16'].value in (None, '')
                assert home_ws['E23'].value == '工资小计'
                assert home_ws['F23'].value == '2026-05'
                assert home_ws['G23'].value == 2
                assert home_ws['H23'].value == "='合计发薪明细'!L4+'合计发薪明细'!K4"
                assert '合计发薪明细' in home_ws['H23'].value
                assert '青岛分-付款' not in home_ws['H23'].value
                assert '青岛分-发放申请' not in home_ws['H23'].value
                assert home_ws['F26'].value == '税费'
                assert home_ws['G26'].value == 0.05
                assert home_ws['F8'].value == '=H30'
                assert home_ws['H26'].value == '=ROUND(SUM(H16:H25)*G26,2)'
                assert not any('all实发' in str(home_ws[cell].value or '') for cell in ('C16', 'C23', 'E16', 'E23'))
                assert home_ws['E16'].value != '实发工资'

                split_payment_ws = wb['青岛分-付款']
                qingdao_count_formula = "=MAX(COUNTA('青岛分-发薪明细'!A:A)-2,0)"
                qingdao_real_formula = "='青岛分-发薪明细'!L3"
                qingdao_tax_formula = "='青岛分-发薪明细'!K3"
                qingdao_wage_formula = f'={qingdao_real_formula[1:]}+{qingdao_tax_formula[1:]}'
                assert split_payment_ws['A1'].value == '上海易优聘人力资源有限公司'
                assert split_payment_ws['A2'].value == '青岛分公司  T6客户202605 （付款）'
                assert split_payment_ws['B5'].value == '根据贵公司与我公司所签订的服务协议，请贵公司在本月25日之前按照下列表格内容支付相关款项.'
                assert split_payment_ws['C30'].value == '制表甲'
                assert split_payment_ws['F30'].value == '部门乙'
                assert split_payment_ws['I30'].value == '财务丙'
                assert split_payment_ws['L30'].value == '总经丁'
                assert split_payment_ws['C16'].value == '增值税专票'
                assert split_payment_ws['E19'].value == '工资小计'
                assert split_payment_ws['G19'].value == qingdao_count_formula
                assert split_payment_ws['H19'].value == qingdao_wage_formula
                assert split_payment_ws['E21'].value == '服务费'
                assert split_payment_ws['G21'].value in (None, '')
                assert split_payment_ws['H21'].value in (None, '')
                assert split_payment_ws['H16'].value in (None, '')
                assert split_payment_ws['H20'].value in (None, '')
                assert split_payment_ws['F8'].value == '=H25'
                assert split_payment_ws['F9'].value == '=F8'
                assert split_payment_ws['H22'].value == '=ROUND(SUM(H16:H21)*G22,2)'
                assert split_payment_ws['H23'].value == '=SUM(H16:H22)'
                assert split_payment_ws['H24'].value == '=H23'
                assert split_payment_ws['H25'].value == '=H24'
                assert not any(
                    '转我司公司B-总开票模板' in str(split_payment_ws[cell].value or '')
                    for cell in ('H16', 'H17', 'H18', 'H19', 'H20', 'H21')
                )

                total_payment_ws = wb['转易优聘-合计付款']
                assert total_payment_ws['A1'].value == '上海易优聘人力资源有限公司'
                assert total_payment_ws['A2'].value == '易优聘总公司   T6客户202605 付款'
                assert total_payment_ws['B5'].value == '根据贵公司与我公司所签订的服务协议，请贵公司在本月25日之前按照下列表格内容支付相关款项.'
                assert total_payment_ws['C30'].value == '制表甲'
                assert total_payment_ws['F30'].value == '部门乙'
                assert total_payment_ws['I30'].value == '财务丙'
                assert total_payment_ws['L30'].value == '总经丁'
                assert total_payment_ws['K8'].value == '户名：易优聘总公司'
                assert total_payment_ws['K9'].value == '银行账号：9999'
                assert total_payment_ws['K10'].value == '开户行：总行'
                assert total_payment_ws['C16'].value == '增值税专票'
                assert total_payment_ws['E19'].value == '工资小计'
                assert total_payment_ws['G19'].value == qingdao_count_formula
                assert total_payment_ws['H19'].value == qingdao_wage_formula
                assert total_payment_ws['E21'].value == '服务费'
                assert total_payment_ws['G21'].value == qingdao_count_formula
                assert total_payment_ws['H21'].value == 5
                assert total_payment_ws['H20'].value in (None, '')
                assert total_payment_ws['F8'].value == '=H25'
                assert total_payment_ws['F9'].value == '=F8'
                assert total_payment_ws['H22'].value == '=ROUND(SUM(H16:H21)*G22,2)'
                assert total_payment_ws['H23'].value == '=SUM(H16:H22)'
                assert total_payment_ws['H24'].value == '=H23'
                assert total_payment_ws['H25'].value == '=H24'
                assert not any(
                    '转我司公司B-总开票模板' in str(total_payment_ws[cell].value or '')
                    for cell in ('H19', 'H20', 'H21')
                )

                invoice_ws = wb['转易优聘-合计开票']
                assert invoice_ws['A1'].value == '上海易优聘人力资源有限公司'
                assert invoice_ws['A2'].value == '易优聘总公司   T6客户202605 开票'
                assert invoice_ws['B5'].value == '根据贵公司与我公司所签订的服务协议，请贵公司在本月25日之前按照下列表格内容支付相关款项.'
                assert invoice_ws['C30'].value == '制表甲'
                assert invoice_ws['F30'].value == '部门乙'
                assert invoice_ws['I30'].value == '财务丙'
                assert invoice_ws['L30'].value == '总经丁'
                assert invoice_ws['K8'].value == '户名：易优聘总公司'
                assert invoice_ws['K9'].value == '银行账号：9999'
                assert invoice_ws['K10'].value == '开户行：总行'
                assert invoice_ws['C16'].value == '增值税专票'
                assert invoice_ws['E19'].value == '工资小计'
                assert invoice_ws['I19'].value == '实发+个税'
                assert invoice_ws['G19'].value == qingdao_count_formula
                assert invoice_ws['H19'].value == qingdao_wage_formula
                assert invoice_ws['E21'].value == '服务费'
                assert invoice_ws['G21'].value == qingdao_count_formula
                assert invoice_ws['H21'].value == 5
                assert invoice_ws['G22'].value == 0
                assert invoice_ws['F8'].value == '=H25'
                assert invoice_ws['F9'].value == '=F8'
                assert invoice_ws['H22'].value == '=ROUND(SUM(H16:H21)*G22,2)'
                assert invoice_ws['H23'].value == '=SUM(H16:H22)'
                assert invoice_ws['H24'].value == '=H23'
                assert invoice_ws['H25'].value == '=H24'

                payment_ws = next(wb[name] for name in wb.sheetnames if name.startswith('对外付款-'))
                external_count_formula = "=MAX(COUNTA('小友落地发薪-发薪明细'!A:A)-2,0)"
                external_real_formula = "='小友落地发薪-发薪明细'!L3"
                external_tax_formula = "='小友落地发薪-发薪明细'!K3"
                assert payment_ws['A1'].value == '上海易优聘人力资源有限公司'
                assert payment_ws['A2'].value == 'T6客户202605-小友落地发薪发薪   付款单'
                assert payment_ws['B5'].value == '根据贵公司与我公司所签订的服务协议，请贵公司在本月25日之前按照下列表格内容支付相关款项.'
                assert payment_ws['C28'].value == '制表甲'
                assert payment_ws['F28'].value == '部门乙'
                assert payment_ws['I28'].value == '财务丙'
                assert payment_ws['L28'].value == '总经丁'
                assert payment_ws['K8'].value == '账户：小友公司'
                assert payment_ws['K9'].value == '银行账号：2001'
                assert payment_ws['K10'].value == '开户行：银行'
                assert payment_ws['C16'].value == 'T6客户202605-小友落地发薪实发'
                assert payment_ws['C17'].value == 'T6客户202605-小友落地发薪个税'
                assert payment_ws['C18'].value == 'T6客户202605-小友落地发薪服务费'
                assert payment_ws['E16'].value == external_count_formula
                assert payment_ws['E17'].value in (None, '')
                assert payment_ws['H16'].value == external_real_formula
                assert payment_ws['H17'].value == external_tax_formula
                assert payment_ws['H18'].value == 0
                assert payment_ws['D8'].value == '=H21'
                assert payment_ws['D9'].value == '=D8'
                assert payment_ws['E21'].value == '=SUM(E16:E17)'
                assert payment_ws['H21'].value == '=SUM(H16:H20)'
                assert not any(
                    '[1]小友发放明细' in str(payment_ws[cell].value or '')
                    for cell in ('H16', 'H17', 'H18', 'H19', 'H20', 'H21')
                )
                assert payment_ws.column_dimensions['B'].width == template_wb['对外付款-付款模板'].column_dimensions['B'].width

                request_ws = next(wb[name] for name in wb.sheetnames if name.endswith('发放申请'))
                assert request_ws['A1'].value == '青岛分公司'
                assert request_ws['B5'].value == '根据当地社保公积金/工资时间截点要求，请集团最晚在本月25日之前按照下列表格内容支付相关款项至当地签约银行账户/指定账户.'
                assert request_ws['C28'].value == '制表甲'
                assert request_ws['E28'].value == '部门乙'
                assert request_ws['H28'].value == '财务丙'
                assert request_ws['K28'].value == '总经丁'
                assert request_ws['J8'].value == '户名：青岛分公司'
                assert request_ws['J9'].value == '银行账号：1001'
                assert request_ws['J10'].value == '开户行：银行'
                assert request_ws['C16'].value == 'T6客户202605-青岛分实发'
                assert request_ws['C17'].value in (None, '')
                assert request_ws['E16'].value == qingdao_count_formula
                assert request_ws['E17'].value in (None, '')
                assert request_ws['G16'].value == qingdao_real_formula
                assert request_ws['G17'].value in (None, '')
                assert request_ws['H16'].value in (None, '')
                assert request_ws['D8'].value == '=G21'
                assert request_ws['D9'].value == '=D8'
                assert request_ws['E21'].value == '=SUM(E16:E17)'
                assert request_ws['G21'].value == '=SUM(G16:G17)'
            finally:
                wb.close()
                template_wb.close()
        finally:
            if os.path.exists(output['output_path']):
                os.remove(output['output_path'])


def test_payment_notice_remittance_uses_control_company_account():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        internal_file = os.path.join(tmp_dir, 'internal.xlsx')
        external_file = os.path.join(tmp_dir, 'external.xlsx')
        _write_xlsx(internal_file, [
            '公司名称', '银行', '账号', '账户性质', '适用性', '发薪地全称',
            '发薪地简称', '发薪方式', '付款单1-合计', '开票单-合计',
            '付款单2-拆分', '发放申请单', '发薪明细',
            '人事管理费用-服务费/人', '人事管理费用-税费/人 (计算公式)',
            '人事管理费用-税费/人 (税率)',
        ], [
            ['徐州创榕人力资源服务有限公司', '上海招行漕河泾支行', '121990259510001', '基本户', '适用', '徐州创榕人力资源服务有限公司', '徐州创榕', '自发', '否', '否', '否', '是', '是', 5, '', 0],
            ['睿远人力资源顾问（上海）有限公司', '招商银行股份有限公司上海长宁支行', '121938726710911', '基本户', '适用', '睿远人力资源顾问（上海）有限公司', '顾问', '自发', '否', '否', '否', '是', '是', 5, '', 0],
        ])
        _write_xlsx(external_file, [
            '公司名称', '银行', '账号', '账户性质', '适用性', '发薪地全称',
            '发薪地简称', '对外付款单', '发薪明细',
        ], [])

        wb = Workbook()
        wb.active.title = '使用说明'
        ws = wb.create_sheet('客户信息')
        ws.append(['字段', '值'])
        ws.append(['客户简称', '融通'])
        ws.append(['客户全称', '融通'])
        ws.append(['服务周期', '2026-04'])
        ws.append(['付款通知公司控制', '徐州创榕人力资源服务有限公司'])
        ws = wb.create_sheet('发薪渠道')
        ws.append(['发薪地', '发薪方式', '收款户名', '收款账号', '开户行'])
        ws.append(['顾问', '自发', '睿远人力资源顾问（上海）有限公司', '121938726710911', '招商银行股份有限公司上海长宁支行'])
        ws = wb.create_sheet('工资总表')
        ws.append(['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
        ws.append(['员工A', 'ID001', 1000, 10, 990, '顾问'])
        wb.save(salary_file.name)

        db = URDB(tmp_db.name)
        version = URMasterDataService(db).import_from_files(internal_file, external_file, version_name='control-remit-master')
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
        try:
            wb_out = load_workbook(output['output_path'], data_only=False)
            try:
                ws_home = wb_out['付款通知']
                assert ws_home['A1'].value == '徐州创榕人力资源服务有限公司'
                assert ws_home['K8'].value == '户名：徐州创榕人力资源服务有限公司'
                assert ws_home['K9'].value == '银行账号：121990259510001'
                assert ws_home['K10'].value == '开户行：上海招行漕河泾支行'
                payment_ws = wb_out['顾问-合计付款']
                assert payment_ws['A1'].value == '徐州创榕人力资源服务有限公司'
                assert payment_ws['A2'].value == '睿远人力资源顾问（上海）有限公司   融通202604 付款'
                assert payment_ws['K8'].value == '户名：睿远人力资源顾问（上海）有限公司'
                assert payment_ws['K9'].value == '银行账号：121938726710911'
                assert payment_ws['K10'].value == '开户行：招商银行股份有限公司上海长宁支行'
                invoice_ws = wb_out['顾问-合计开票']
                assert invoice_ws['A1'].value == '徐州创榕人力资源服务有限公司'
                assert invoice_ws['A2'].value == '睿远人力资源顾问（上海）有限公司   融通202604 开票'
                assert invoice_ws['K8'].value == '户名：睿远人力资源顾问（上海）有限公司'
                assert invoice_ws['K9'].value == '银行账号：121938726710911'
                assert invoice_ws['K10'].value == '开户行：招商银行股份有限公司上海长宁支行'
            finally:
                wb_out.close()
        finally:
            if os.path.exists(output['output_path']):
                os.remove(output['output_path'])


def test_t6_billing_month_normalizes_datetime_like_service_period():
    assert _billing_month('2026-02-16 00:00:00') == '2026-02'
    assert _billing_month('2026-2') == '2026-02'
    assert _billing_month('202602') == '2026-02'
    assert _client_billing_label('UR客户', '2026-02') == 'UR客户202602'
    renderer = URTemplateRenderer(URDB(':memory:'))
    assert renderer._service_fee_tax_rate({}) == 0.0672
    assert renderer._service_fee_tax_rate({'服务费税率': '6.72%'}) == 0.0672
    assert renderer._service_fee_tax_rate({'服务费税率': 0.05}) == 0.05


def test_t6_consultant_branch_forms_use_transfer_branch_headers():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db:
        db = URDB(tmp_db.name)
        renderer = URTemplateRenderer(db)
        wb = load_workbook(DEFAULT_TEMPLATE, data_only=False)
        try:
            payment_item = {
                'document_type': 'internal_payment_split',
                'sheet_name': '苏州-付款',
                'group_key': '苏州',
                'template_sheet': '我司B转B1-付款模板',
                'payee_name': '顾问苏州分公司',
                'payee_bank': '分公司银行',
                'payee_account': '1001',
                'employee_count': 1,
                'real_pay_total': 100,
                'tax_total': 10,
                'wage_total': 110,
                'service_fee_total': 0,
                'tax_fee_total': 0,
                'grand_total': 110,
                'account_snapshot_json': dumps([{
                    'pay_mode': '转顾问',
                    'company_name': '顾问苏州分公司',
                    'bank_name': '分公司银行',
                    'bank_account': '1001',
                    'location_full_name': '顾问苏州分公司',
                    'location_short_name': '苏州',
                }]),
            }
            request_item = {
                'document_type': 'dispatch_request',
                'sheet_name': '苏州-发放申请',
                'group_key': '苏州',
                'template_sheet': '发放申请模板统一使用',
                'payee_name': '顾问苏州分公司',
                'payee_bank': '分公司银行',
                'payee_account': '1001',
                'employee_count': 1,
                'real_pay_total': 100,
                'tax_total': 10,
                'service_fee_total': 0,
                'tax_fee_total': 0,
                'grand_total': 110,
                'account_snapshot_json': dumps([{
                    'pay_mode': '转顾问',
                    'company_name': '顾问苏州分公司',
                    'bank_name': '分公司银行',
                    'bank_account': '1001',
                    'location_full_name': '顾问苏州分公司',
                    'location_short_name': '苏州',
                }]),
            }
            data = {
                'batch': {'client_short': 'T6客户', 'service_period': '2026-05'},
                'payroll_by_id': {},
                'cooperation_mode': {'company_display_name': '池州创铭景宏服务外包有限公司'},
                'client_info': {'付款通知公司控制': '池州创铭景宏服务外包有限公司'},
            }
            renderer._render_form_sheet(
                wb,
                payment_item,
                data,
                set(wb.sheetnames),
            )
            renderer._render_form_sheet(
                wb,
                request_item,
                data,
                set(wb.sheetnames),
            )
            payment_ws = wb['苏州-付款']
            assert payment_ws['A1'].value == '睿远人力资源顾问（上海）有限公司'
            assert payment_ws['A2'].value == '顾问苏州分公司  T6客户202605 （付款）'
            assert payment_ws['K8'].value == '户名：顾问苏州分公司'
            assert payment_ws['K9'].value == '银行账号：1001'
            assert payment_ws['K10'].value == '开户行：分公司银行'
            ws = wb['苏州-发放申请']
            assert ws['A1'].value == '顾问苏州分公司'
            assert ws['J8'].value == '户名：顾问苏州分公司'
            assert ws['J9'].value == '银行账号：1001'
            assert ws['J10'].value == '开户行：分公司银行'
        finally:
            wb.close()

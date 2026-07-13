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
from core.ur_document_planner import URDocumentPlanner, sort_document_plan_items  # noqa: E402
from core.ur_master_data import URMasterDataService  # noqa: E402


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


def _write_simple_xlsx(path: str, headers: list[str], rows: list[list]) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = 'Sheet1'
    ws.append(headers)
    for row in rows:
        ws.append(row)
    wb.save(path)


def _write_salary_workbook(path: str) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', 'T5客户'])
    ws.append(['客户全称', 'T5客户有限公司'])
    ws.append(['服务周期', '2026-05'])

    ws = wb.create_sheet('发薪渠道')
    ws.append([
        '发薪地', '发薪方式', '收款户名', '收款账号', '开户行',
        '打款截止', '月度服务费', '月度残保金', '备注',
    ])
    ws.append(['青岛分', '转易优聘', '青岛分', '1', '银行', '', 0, 0, ''])
    ws.append(['徐州分', '转易优聘', '徐州分', '2', '银行', '', 0, 0, ''])
    ws.append(['小友落地发薪', '外付款', '小友落地发薪', '3', '银行', '', 0, 0, ''])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    ws.append(['员工A', 'ID001', 1000, 10, 990, '青岛分'])
    ws.append(['员工B', 'ID002', 2000, 20, 1980, '徐州分'])
    ws.append(['员工C', 'ID003', 3000, 30, 2970, '小友落地发薪'])

    wb.save(path)


def _write_control_company_salary_workbook(path: str, control_company: str) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', 'T5控制客户'])
    ws.append(['客户全称', 'T5控制客户有限公司'])
    ws.append(['服务周期', '2026-05'])
    ws.append(['付款通知公司控制', control_company])

    ws = wb.create_sheet('发薪渠道')
    ws.append([
        '发薪地', '发薪方式', '收款户名', '收款账号', '开户行',
        '打款截止', '月度服务费', '月度残保金', '备注',
    ])
    ws.append(['顾问', '自发', '睿远人力资源顾问（上海）有限公司', '121938726710911', '招商银行上海长宁支行', '', 0, 0, ''])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    ws.append(['员工A', 'ID001', 1000, 10, 990, '顾问'])
    ws.append(['员工B', 'ID002', 2000, 20, 1980, '顾问'])
    wb.save(path)


def test_document_plan_items_follow_customer_sheet_order():
    def item(document_type: str, sheet_name: str, pay_mode: str = '', group_key: str = '') -> dict:
        snapshot = [{'pay_mode': pay_mode}] if pay_mode else []
        return {
            'document_type': document_type,
            'sheet_name': sheet_name,
            'group_key': group_key,
            'account_snapshot': snapshot,
        }

    unordered = [
        item('payroll_detail_split', '易优聘分公司-发薪明细', '转易优聘'),
        item('internal_payment_split', '易优聘分公司-付款', '转易优聘'),
        item('payroll_detail_split', '自发-发薪明细', '自发'),
        item('external_payment', '对外付款'),
        item('invoice_total', '转其他-开票', '转其他公司'),
        item('salary_total', '工资总表'),
        item('dispatch_request', '自发-发放申请', '自发'),
        item('internal_payment_total', '转易优聘-合计付款', '转易优聘', '转易优聘'),
        item('payment_notice_home', '付款通知'),
        item('payroll_detail_split', '对外明细', '外付款'),
        item('tax_cumulative_total', '累计个税总表'),
        item('dispatch_request', '转其他-发放申请', '转其他公司'),
        item('internal_payment_total', '转其他-付款', '转其他公司'),
        item('invoice_total', '转易优聘-合计开票', '转易优聘', '转易优聘'),
        item('payroll_detail_split', '转其他-发薪明细', '转其他公司'),
        item('dispatch_request', '苏州-发放申请', '转顾问', '苏州'),
        item('internal_payment_total', '转顾问-合计付款', '转顾问', '转顾问'),
        item('invoice_total', '转顾问-合计开票', '转顾问', '转顾问'),
        item('payroll_detail_split', '西安-发薪明细', '转顾问', '西安'),
        item('payroll_detail_split', '苏州-发薪明细', '转顾问', '苏州'),
        item('dispatch_request', '西安-发放申请', '转顾问', '西安'),
        item('dispatch_request', '易优聘分公司-发放申请', '转易优聘'),
        item('payroll_detail_total', '合计发薪明细'),
    ]

    assert [i['sheet_name'] for i in sort_document_plan_items(unordered)] == [
        '付款通知',
        '工资总表',
        '累计个税总表',
        '合计发薪明细',
        '自发-发放申请',
        '自发-发薪明细',
        '对外付款',
        '对外明细',
        '转其他-付款',
        '转其他-开票',
        '转其他-发放申请',
        '转其他-发薪明细',
        '转顾问-合计付款',
        '转顾问-合计开票',
        '苏州-发放申请',
        '苏州-发薪明细',
        '西安-发放申请',
        '西安-发薪明细',
        '转易优聘-合计付款',
        '转易优聘-合计开票',
        '易优聘分公司-付款',
        '易优聘分公司-发放申请',
        '易优聘分公司-发薪明细',
    ]


def test_t5_document_plan_generates_all_required_documents_and_amount_policies():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        internal_file = os.path.join(tmp_dir, 'internal.xlsx')
        external_file = os.path.join(tmp_dir, 'external.xlsx')
        _write_simple_xlsx(internal_file, INTERNAL_HEADERS, [
            ['易优聘总公司', '总行', '9999', '基本户', '适用', '上海易优聘人力资源有限公司', '易优聘', '自发', '否', '否', '否', '否', '否', 5, '', ''],
            ['青岛分公司', '银行', '1001', '基本户', '适用', '青岛分', '青岛分', '转易优聘', '是', '是', '是', '是', '是', '', '', 0],
            ['徐州分公司', '银行', '1002', '基本户', '适用', '徐州分', '徐州分', '转易优聘', '是', '是', '是', '是', '是', '', '', 0],
        ])
        _write_simple_xlsx(external_file, EXTERNAL_HEADERS, [
            ['小友公司', '银行', '2001', '基本户', '适用', '小友落地发薪', '小友落地发薪', '是', '是'],
        ])
        _write_salary_workbook(salary_file.name)

        db = URDB(tmp_db.name)
        version = URMasterDataService(db).import_from_files(internal_file, external_file, version_name='t5-master')
        processor = URBatchProcessor(db)
        batch = processor.create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=version['version_id'],
        )
        processor.calculate_batch(batch['batch_id'])

        plan = URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
        persisted = URDocumentPlanner(db).get_plan(batch['batch_id'])
        items = plan['items']
        by_type = {}
        for item in items:
            by_type.setdefault(item['document_type'], []).append(item)

        assert [item['sheet_name'] for item in items] == [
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
            '徐州分-付款',
            '徐州分-发放申请',
            '徐州分-发薪明细',
        ]
        assert plan['validation']['error_count'] == 0
        assert persisted['summary']['status'] == 'planned'
        assert plan['summary']['total_employee_count'] == 3
        assert plan['summary']['total_real_pay'] == 5940
        assert plan['summary']['total_tax'] == 60
        assert plan['summary']['total_wage'] == 6000
        assert plan['summary']['total_service_fee'] == 10

        assert len(by_type['salary_total']) == 1
        assert len(by_type['tax_cumulative_total']) == 1
        assert len(by_type['payroll_detail_total']) == 1
        assert len(by_type['payment_notice_home']) == 1
        assert len(by_type['payroll_detail_split']) == 3
        assert len(by_type['external_payment']) == 1
        assert len(by_type['internal_payment_split']) == 2
        assert len(by_type['dispatch_request']) == 2
        assert len(by_type['internal_payment_total']) == 1
        assert len(by_type['invoice_total']) == 1

        payment_notice = by_type['payment_notice_home'][0]
        assert payment_notice['amount_policy'] == 'payment_real_pay'
        assert payment_notice['grand_total'] == 5940

        external = by_type['external_payment'][0]
        assert external['amount_policy'] == 'external_real_tax_service'
        assert external['wage_total'] == 3000
        assert external['service_fee_total'] == 0
        assert external['grand_total'] == 3000

        total_payment = by_type['internal_payment_total'][0]
        assert total_payment['group_key'] == '转易优聘'
        assert total_payment['payee_name'] == '易优聘总公司'
        assert total_payment['payee_account'] == '9999'
        assert total_payment['grand_total'] == 2970
        assert total_payment['service_fee_total'] == 10

        split_items = by_type['internal_payment_split']
        assert {item['service_fee_total'] for item in split_items} == {0.0}
        assert {item['tax_fee_total'] for item in split_items} == {0.0}
        split_detail_items = [
            item for item in by_type['payroll_detail_split']
            if item['group_key'] in {'青岛分', '徐州分'}
        ]
        assert {item['service_fee_total'] for item in split_detail_items} == {0.0}

        dispatch_items = by_type['dispatch_request']
        assert {item['amount_policy'] for item in dispatch_items} == {'dispatch_real_tax'}
        assert {item['grand_total'] for item in dispatch_items} == {1000, 2000}

        invoice = by_type['invoice_total'][0]
        assert invoice['amount_policy'] == 'invoice_real_tax_service_tax'
        assert invoice['payee_name'] == '易优聘总公司'
        assert invoice['payee_account'] == '9999'
        assert invoice['wage_total'] == 3000
        assert invoice['service_fee_total'] == 10
        assert invoice['tax_fee_total'] == 0
        assert invoice['grand_total'] == 3010


def test_payment_notice_control_company_adds_consultant_totals_only_when_company_differs():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as diff_salary_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as same_salary_file,
    ):
        internal_file = os.path.join(tmp_dir, 'internal.xlsx')
        external_file = os.path.join(tmp_dir, 'external.xlsx')
        _write_simple_xlsx(internal_file, INTERNAL_HEADERS, [
            [
                '睿远人力资源顾问（上海）有限公司',
                '招商银行上海长宁支行',
                '121938726710911',
                '基本户',
                '适用',
                '睿远人力资源顾问（上海）有限公司',
                '顾问',
                '自发',
                '否',
                '否',
                '否',
                '是',
                '是',
                5,
                '',
                0,
            ],
        ])
        _write_simple_xlsx(external_file, EXTERNAL_HEADERS, [])
        _write_control_company_salary_workbook(diff_salary_file.name, '安徽睿远人力资源服务有限公司')
        _write_control_company_salary_workbook(same_salary_file.name, '睿远人力资源顾问（上海）有限公司')

        db = URDB(tmp_db.name)
        version = URMasterDataService(db).import_from_files(
            internal_file,
            external_file,
            version_name='control-company-master',
        )
        processor = URBatchProcessor(db)

        diff_batch = processor.create_batch_from_file(
            diff_salary_file.name,
            'diff.xlsx',
            calculation_mode='passthrough',
            master_version_id=version['version_id'],
        )
        processor.calculate_batch(diff_batch['batch_id'])
        diff_plan = URDocumentPlanner(db).build_plan(diff_batch['batch_id'], persist=False)
        diff_sheet_names = {item['sheet_name'] for item in diff_plan['items']}

        same_batch = processor.create_batch_from_file(
            same_salary_file.name,
            'same.xlsx',
            calculation_mode='passthrough',
            master_version_id=version['version_id'],
        )
        processor.calculate_batch(same_batch['batch_id'])
        same_plan = URDocumentPlanner(db).build_plan(same_batch['batch_id'], persist=False)
        same_sheet_names = {item['sheet_name'] for item in same_plan['items']}

        assert '顾问-合计付款' in diff_sheet_names
        assert '顾问-合计开票' in diff_sheet_names
        assert '转顾问-合计付款' not in diff_sheet_names
        assert '转顾问-合计开票' not in diff_sheet_names
        assert '转顾问-合计付款' not in same_sheet_names
        assert '转顾问-合计开票' not in same_sheet_names


def test_payment_notice_control_company_forces_only_transfer_parent_totals():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        internal_file = os.path.join(tmp_dir, 'internal.xlsx')
        external_file = os.path.join(tmp_dir, 'external.xlsx')
        _write_simple_xlsx(internal_file, INTERNAL_HEADERS, [
            [
                '安徽睿远人力资源服务有限公司',
                '安徽银行',
                '1000',
                '基本户',
                '适用',
                '安徽睿远人力资源服务有限公司',
                '安徽睿远',
                '自发',
                '否',
                '否',
                '否',
                '否',
                '否',
                0,
                '',
                0,
            ],
            [
                '睿远人力资源顾问（上海）有限公司',
                '招商银行上海长宁支行',
                '121938726710911',
                '基本户',
                '适用',
                '睿远人力资源顾问（上海）有限公司',
                '顾问',
                '自发',
                '否',
                '否',
                '否',
                '否',
                '否',
                5,
                '',
                0,
            ],
            [
                '顾问苏州分公司',
                '苏州银行',
                '2001',
                '一般户',
                '适用',
                '顾问苏州分公司',
                '苏州',
                '转顾问',
                '是',
                '是',
                '是',
                '是',
                '是',
                0,
                '',
                0,
            ],
            [
                '顾问西安分公司',
                '西安银行',
                '2002',
                '一般户',
                '适用',
                '顾问西安分公司',
                '西安',
                '转顾问',
                '是',
                '是',
                '是',
                '是',
                '是',
                0,
                '',
                0,
            ],
        ])
        _write_simple_xlsx(external_file, EXTERNAL_HEADERS, [])

        wb = Workbook()
        wb.active.title = '使用说明'
        ws = wb.create_sheet('客户信息')
        ws.append(['字段', '值'])
        ws.append(['客户简称', 'T5门店'])
        ws.append(['客户全称', 'T5门店有限公司'])
        ws.append(['服务周期', '2026-05'])
        ws.append(['付款通知公司控制', '安徽睿远人力资源服务有限公司'])
        ws = wb.create_sheet('发薪渠道')
        ws.append([
            '发薪地', '发薪方式', '收款户名', '收款账号', '开户行',
            '打款截止', '月度服务费', '月度残保金', '备注',
        ])
        ws.append(['苏州', '转顾问', '顾问苏州分公司', '2001', '苏州银行', '', 0, 0, ''])
        ws.append(['西安', '转顾问', '顾问西安分公司', '2002', '西安银行', '', 0, 0, ''])
        ws = wb.create_sheet('工资总表')
        ws.append(['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
        ws.append(['员工A', 'ID001', 1000, 10, 990, '苏州'])
        ws.append(['员工B', 'ID002', 2000, 20, 1980, '西安'])
        wb.save(salary_file.name)

        db = URDB(tmp_db.name)
        version = URMasterDataService(db).import_from_files(
            internal_file,
            external_file,
            version_name='control-parent-total-master',
        )
        processor = URBatchProcessor(db)
        batch = processor.create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=version['version_id'],
        )
        processor.calculate_batch(batch['batch_id'])
        plan = URDocumentPlanner(db).build_plan(batch['batch_id'], persist=False)
        sheet_names = [item['sheet_name'] for item in plan['items']]

        assert '转顾问-合计付款' in sheet_names
        assert '转顾问-合计开票' in sheet_names
        assert '顾问-合计付款' not in sheet_names
        assert '顾问-合计开票' not in sheet_names
        assert '苏州-合计付款' not in sheet_names
        assert '苏州-合计开票' not in sheet_names
        assert '西安-合计付款' not in sheet_names
        assert '西安-合计开票' not in sheet_names
        assert sheet_names.index('转顾问-合计付款') + 1 == sheet_names.index('转顾问-合计开票')

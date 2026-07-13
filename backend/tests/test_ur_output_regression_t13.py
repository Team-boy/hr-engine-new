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
from core.ur_db import URDB  # noqa: E402
from core.ur_document_planner import URDocumentPlanner  # noqa: E402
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


def _write_salary_workbook(path: str) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', 'T13客户'])
    ws.append(['客户全称', 'T13客户有限公司'])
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
    ws.append(['苏州', '转顾问', '顾问苏州分公司', '2001', '苏州银行', '', 0, 0, ''])
    ws.append(['西安', '转顾问', '顾问西安分公司', '2002', '西安银行', '', 0, 0, ''])
    ws.append(['青岛', '转易优聘', '易优聘青岛分公司', '3001', '青岛银行', '', 0, 0, ''])
    ws.append(['山水落地发薪', '外付款', '山水江河（北京）人力资源管理有限公司', '4001', '北京银行', '', 0, 0, ''])

    ws = wb.create_sheet('工资总表')
    ws.append(SALARY_HEADERS)
    rows = [
        ['顾问苏州员工', 'ID001', 10, 20, 1, 2, 3, 4, 40, 1000, 10, 990, '苏州'],
        ['顾问西安员工', 'ID002', 11, 21, 2, 3, 4, 5, 46, 2000, 20, 1980, '西安'],
        ['易优聘青岛员工', 'ID003', 12, 22, 3, 4, 5, 6, 52, 3000, 30, 2970, '青岛'],
        ['对外山水员工', 'ID004', 13, 23, 4, 5, 6, 7, 58, 4000, 40, 3960, '山水落地发薪'],
    ]
    for row in rows:
        ws.append(row)
    wb.save(path)


def test_t13_output_workbook_follows_transfer_and_template_rules():
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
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
            version_name='t13-master',
        )
        processor = URBatchProcessor(db)
        batch = processor.create_batch_from_file(
            salary_file.name,
            'salary.xlsx',
            calculation_mode='passthrough',
            master_version_id=version['version_id'],
        )
        processor.calculate_batch(batch['batch_id'])
        plan = URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
        plan_sheet_names = [item['sheet_name'] for item in plan['items']]
        plan_by_name = {item['sheet_name']: item for item in plan['items']}

        assert plan_sheet_names == [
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
        assert not any(name in plan_sheet_names for name in {
            '苏州-合计付款', '苏州-合计开票',
            '西安-合计付款', '西安-合计开票',
            '青岛-合计付款', '青岛-合计开票',
            '顾问-合计付款', '顾问-合计开票',
            '易优聘-合计付款', '易优聘-合计开票',
        })
        assert plan_by_name['转顾问-合计付款']['group_key'] == '转顾问'
        assert plan_by_name['转顾问-合计开票']['group_key'] == '转顾问'
        assert plan_by_name['转易优聘-合计付款']['group_key'] == '转易优聘'
        assert plan_by_name['转易优聘-合计开票']['group_key'] == '转易优聘'

        output = URTemplateRenderer(db).render_batch(batch['batch_id'])
        try:
            wb = load_workbook(output['output_path'], data_only=False)
            try:
                assert wb.sheetnames == plan_sheet_names

                for sheet in ('工资总表', '合计发薪明细', '苏州-发薪明细', '青岛-发薪明细'):
                    assert [cell.value for cell in wb[sheet][1]] == SALARY_HEADERS
                assert wb['苏州-发薪明细']['A2'].value == '顾问苏州员工'
                assert wb['苏州-发薪明细'].max_row == 3
                assert wb['苏州-发薪明细']['A3'].value == '合计'
                assert wb['苏州-发薪明细']['K3'].value == '=SUM(K2:K2)'
                assert wb['苏州-发薪明细']['L3'].value == '=SUM(L2:L2)'
                assert wb['西安-发薪明细'].max_row == 3
                assert wb['西安-发薪明细']['A3'].value == '合计'
                assert wb['西安-发薪明细']['K3'].value == '=SUM(K2:K2)'
                assert wb['西安-发薪明细']['L3'].value == '=SUM(L2:L2)'
                assert wb['青岛-发薪明细']['A2'].value == '易优聘青岛员工'
                assert wb['青岛-发薪明细'].max_row == 3
                assert wb['青岛-发薪明细']['A3'].value == '合计'
                assert wb['青岛-发薪明细']['K3'].value == '=SUM(K2:K2)'
                assert wb['青岛-发薪明细']['L3'].value == '=SUM(L2:L2)'
                assert wb['山水落地发薪-发薪明细'].max_row == 3
                assert wb['山水落地发薪-发薪明细']['A3'].value == '合计'
                assert wb['山水落地发薪-发薪明细']['K3'].value == '=SUM(K2:K2)'
                assert wb['山水落地发薪-发薪明细']['L3'].value == '=SUM(L2:L2)'

                home = wb['付款通知']
                assert home['A1'].value == '安徽睿远人力资源服务有限公司'
                assert home['A2'].value == 'T13客户202605 付款通知单'
                assert home['K8'].value == '户名：安徽睿远人力资源服务有限公司'
                assert home['K9'].value == '银行账号：1000'
                assert home['K10'].value == '开户行：安徽银行'
                assert home['G23'].value == 4
                assert home['H23'].value == "='合计发薪明细'!L6+'合计发薪明细'!K6"
                assert '合计发薪明细' in home['H23'].value
                assert '苏州-付款' not in home['H23'].value
                assert '西安-付款' not in home['H23'].value
                assert '青岛-付款' not in home['H23'].value
                assert '苏州-发放申请' not in home['H23'].value
                assert '西安-发放申请' not in home['H23'].value
                assert '青岛-发放申请' not in home['H23'].value
                assert home['F8'].value == '=H30'
                assert home['H26'].value == '=ROUND(SUM(H16:H25)*G26,2)'
                assert home['C35'].value == '制表A'
                assert home['F35'].value == '部门B'
                assert home['I35'].value == '财务C'
                assert home['L35'].value == '总经D'

                external = wb['对外付款-山水落地发薪']
                assert external['A1'].value == '安徽睿远人力资源服务有限公司'
                assert external['A2'].value == 'T13客户202605-山水落地发薪发薪   付款单'
                assert external['K8'].value == '账户：山水江河（北京）人力资源管理有限公司'
                assert external['K9'].value == '银行账号：4001'
                assert external['K10'].value == '开户行：北京银行'
                assert external['D8'].value == '=H21'
                assert external['E16'].value == "=MAX(COUNTA('山水落地发薪-发薪明细'!A:A)-2,0)"
                assert external['H16'].value == "='山水落地发薪-发薪明细'!L3"
                assert external['H17'].value == "='山水落地发薪-发薪明细'!K3"
                assert external['H21'].value == '=SUM(H16:H20)'

                consultant_payment = wb['转顾问-合计付款']
                assert consultant_payment['A1'].value == '安徽睿远人力资源服务有限公司'
                assert consultant_payment['A2'].value == '睿远人力资源顾问（上海）有限公司   T13客户202605 付款'
                assert consultant_payment['K8'].value == '户名：睿远人力资源顾问（上海）有限公司'
                assert consultant_payment['K9'].value == '银行账号：9001'
                assert consultant_payment['K10'].value == '开户行：顾问总行'
                assert consultant_payment['F8'].value == '=H25'
                assert consultant_payment['G19'].value == (
                    "=MAX(COUNTA('苏州-发薪明细'!A:A)-2,0)"
                    "+MAX(COUNTA('西安-发薪明细'!A:A)-2,0)"
                )
                assert consultant_payment['H19'].value == (
                    "='苏州-发薪明细'!L3+'西安-发薪明细'!L3"
                    "+'苏州-发薪明细'!K3+'西安-发薪明细'!K3"
                )
                assert consultant_payment['G21'].value == (
                    "=MAX(COUNTA('苏州-发薪明细'!A:A)-2,0)"
                    "+MAX(COUNTA('西安-发薪明细'!A:A)-2,0)"
                )
                assert consultant_payment['H21'].value == 10
                assert consultant_payment['H22'].value == '=ROUND(SUM(H16:H21)*G22,2)'

                consultant_invoice = wb['转顾问-合计开票']
                assert consultant_invoice['A1'].value == '安徽睿远人力资源服务有限公司'
                assert consultant_invoice['A2'].value == '睿远人力资源顾问（上海）有限公司   T13客户202605 开票'
                assert consultant_invoice['K8'].value == '户名：睿远人力资源顾问（上海）有限公司'
                assert consultant_invoice['K9'].value == '银行账号：9001'
                assert consultant_invoice['K10'].value == '开户行：顾问总行'
                assert consultant_invoice['I19'].value == '实发+个税'
                assert consultant_invoice['G19'].value == (
                    "=MAX(COUNTA('苏州-发薪明细'!A:A)-2,0)"
                    "+MAX(COUNTA('西安-发薪明细'!A:A)-2,0)"
                )
                assert consultant_invoice['H19'].value == (
                    "='苏州-发薪明细'!L3+'西安-发薪明细'!L3"
                    "+'苏州-发薪明细'!K3+'西安-发薪明细'!K3"
                )
                assert consultant_invoice['G21'].value == (
                    "=MAX(COUNTA('苏州-发薪明细'!A:A)-2,0)"
                    "+MAX(COUNTA('西安-发薪明细'!A:A)-2,0)"
                )
                assert consultant_invoice['H21'].value == 10
                assert consultant_invoice['H23'].value == '=SUM(H16:H22)'

                suzhou_payment = wb['苏州-付款']
                assert suzhou_payment['A1'].value == '睿远人力资源顾问（上海）有限公司'
                assert suzhou_payment['A2'].value == '顾问苏州分公司  T13客户202605 （付款）'
                assert suzhou_payment['K8'].value == '户名：顾问苏州分公司'
                assert suzhou_payment['K9'].value == '银行账号：2001'
                assert suzhou_payment['K10'].value == '开户行：苏州银行'
                assert suzhou_payment['G19'].value == "=MAX(COUNTA('苏州-发薪明细'!A:A)-2,0)"
                assert suzhou_payment['H19'].value == "='苏州-发薪明细'!L3+'苏州-发薪明细'!K3"
                assert suzhou_payment['G21'].value in (None, '')
                assert suzhou_payment['H21'].value in (None, '')
                assert suzhou_payment['H22'].value == '=ROUND(SUM(H16:H21)*G22,2)'
                assert suzhou_payment['H23'].value == '=SUM(H16:H22)'

                suzhou_request = wb['苏州-发放申请']
                assert suzhou_request['A1'].value == '顾问苏州分公司'
                assert suzhou_request['J8'].value == '户名：顾问苏州分公司'
                assert suzhou_request['J9'].value == '银行账号：2001'
                assert suzhou_request['J10'].value == '开户行：苏州银行'
                assert suzhou_request['C17'].value in (None, '')
                assert suzhou_request['G17'].value in (None, '')
                assert suzhou_request['D8'].value == '=G21'
                assert suzhou_request['E16'].value == "=MAX(COUNTA('苏州-发薪明细'!A:A)-2,0)"
                assert suzhou_request['G16'].value == "='苏州-发薪明细'!L3"
                assert suzhou_request['H16'].value in (None, '')
                assert suzhou_request['G21'].value == '=SUM(G16:G17)'

                yiyoupin_payment = wb['转易优聘-合计付款']
                assert yiyoupin_payment['A1'].value == '安徽睿远人力资源服务有限公司'
                assert yiyoupin_payment['A2'].value == '上海易优聘人力资源有限公司   T13客户202605 付款'
                assert yiyoupin_payment['K8'].value == '户名：上海易优聘人力资源有限公司'
                assert yiyoupin_payment['K9'].value == '银行账号：9002'
                assert yiyoupin_payment['K10'].value == '开户行：易优聘总行'
                assert yiyoupin_payment['G19'].value == "=MAX(COUNTA('青岛-发薪明细'!A:A)-2,0)"
                assert yiyoupin_payment['H19'].value == "='青岛-发薪明细'!L3+'青岛-发薪明细'!K3"
                assert yiyoupin_payment['G21'].value == "=MAX(COUNTA('青岛-发薪明细'!A:A)-2,0)"
                assert yiyoupin_payment['H21'].value == 6

                qingdao_payment = wb['青岛-付款']
                assert qingdao_payment['A1'].value == '上海易优聘人力资源有限公司'
                assert qingdao_payment['A2'].value == '易优聘青岛分公司  T13客户202605 （付款）'
                assert qingdao_payment['K8'].value == '户名：易优聘青岛分公司'
                assert qingdao_payment['K9'].value == '银行账号：3001'
                assert qingdao_payment['K10'].value == '开户行：青岛银行'
                assert qingdao_payment['G19'].value == "=MAX(COUNTA('青岛-发薪明细'!A:A)-2,0)"
                assert qingdao_payment['H19'].value == "='青岛-发薪明细'!L3+'青岛-发薪明细'!K3"
                assert qingdao_payment['G21'].value in (None, '')
                assert qingdao_payment['H21'].value in (None, '')

                qingdao_request = wb['青岛-发放申请']
                assert qingdao_request['A1'].value == '易优聘青岛分公司'
                assert qingdao_request['J8'].value == '户名：易优聘青岛分公司'
                assert qingdao_request['J9'].value == '银行账号：3001'
                assert qingdao_request['J10'].value == '开户行：青岛银行'
                assert qingdao_request['E16'].value == "=MAX(COUNTA('青岛-发薪明细'!A:A)-2,0)"
                assert qingdao_request['G16'].value == "='青岛-发薪明细'!L3"
                assert qingdao_request['H16'].value in (None, '')
            finally:
                wb.close()
        finally:
            if os.path.exists(output['output_path']):
                os.remove(output['output_path'])

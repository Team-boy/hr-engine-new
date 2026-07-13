from __future__ import annotations

import argparse
import sys
from copy import copy
from dataclasses import dataclass, field
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[1]
BACKEND = ROOT / 'backend'
if str(BACKEND) not in sys.path:
    sys.path.insert(0, str(BACKEND))

from core import ur_template_renderer as renderer_module  # noqa: E402
from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_client_cooperation import DEFAULT_COOPERATION_FILE, URClientCooperationService  # noqa: E402
from core.ur_db import URDB  # noqa: E402
from core.ur_document_planner import URDocumentPlanner  # noqa: E402
from core.ur_master_data import DEFAULT_EXTERNAL_FILE, DEFAULT_INTERNAL_FILE, URMasterDataService  # noqa: E402
from core.ur_template_renderer import URTemplateRenderer  # noqa: E402
from core.ur_template_versions import DEFAULT_TEMPLATE, URTemplateVersionService  # noqa: E402

SOURCE_INPUT_TEMPLATE = ROOT / 'data' / 'templates' / '工资输入范本-6.5.xlsx'
DEFAULT_OUTPUT_DIR = ROOT / 'data' / 'acceptance'
DEFAULT_REPORT = ROOT / 'docs' / 'ur-acceptance-report.md'


def _text(value: Any) -> str:
    if value is None:
        return ''
    return str(value).replace('\u3000', ' ').strip()


def _norm_header(value: Any) -> str:
    text = _text(value)
    text = text.replace('（', '(').replace('）', ')')
    return ''.join(ch for ch in text if ch not in ' \n\r\t*()（）_-—/')


def _header_map(ws) -> dict[str, int]:
    out: dict[str, int] = {}
    for col in range(1, ws.max_column + 1):
        value = ws.cell(1, col).value
        if _text(value):
            out[_norm_header(value)] = col
    return out


def _find_header(headers: dict[str, int], *aliases: str) -> int | None:
    for alias in aliases:
        col = headers.get(_norm_header(alias))
        if col:
            return col
    return None


def _set_by_header(row: list[Any], headers: dict[str, int], value: Any, *aliases: str) -> None:
    col = _find_header(headers, *aliases)
    if not col:
        return
    row[col - 1] = value


def _row_for_headers(ws, values: dict[str, Any]) -> list[Any]:
    headers = _header_map(ws)
    row = [''] * ws.max_column
    for key, value in values.items():
        _set_by_header(row, headers, value, key)
    return row


def _copy_row_style(ws, source_row: int, target_row: int) -> None:
    for col in range(1, ws.max_column + 1):
        src = ws.cell(source_row, col)
        dst = ws.cell(target_row, col)
        if src.has_style:
            dst._style = copy(src._style)
        dst.number_format = src.number_format
        dst.alignment = copy(src.alignment)
        dst.font = copy(src.font)
        dst.fill = copy(src.fill)
        dst.border = copy(src.border)


def _clear_rows(ws, start_row: int = 2) -> None:
    if ws.max_row >= start_row:
        ws.delete_rows(start_row, ws.max_row - start_row + 1)


def _source_salary_headers() -> list[Any]:
    wb = load_workbook(SOURCE_INPUT_TEMPLATE, read_only=True, data_only=True)
    try:
        ws = wb['工资总表']
        last_col = 0
        for col in range(1, ws.max_column + 1):
            if _text(ws.cell(1, col).value):
                last_col = col
        return [ws.cell(1, col).value for col in range(1, last_col + 1)]
    finally:
        wb.close()


def _safe_filename(value: str) -> str:
    return ''.join(ch if ch.isalnum() else '_' for ch in value)[:60]


def _sheet_value(path: str | Path, sheet: str, coord: str) -> Any:
    wb = load_workbook(path, data_only=True)
    try:
        return wb[sheet][coord].value
    finally:
        wb.close()


@dataclass(frozen=True)
class AcceptanceCase:
    key: str
    title: str
    client_short: str
    pay_location: str | None
    calculation_mode: str = 'passthrough'
    taxable: float = 10000.0
    tax: float | None = 500.0
    real_pay: float | None = 9500.0
    expected_blocked: bool = False
    expected_account: str | None = None
    expected_bank: str | None = None
    expected_account_type_contains: str | None = None
    expected_applicability_contains: str | None = None
    expected_display_name: str | None = None
    expected_input_source: str = 'salary_row'
    expected_document_types: set[str] = field(default_factory=set)
    expected_issue_codes: set[str] = field(default_factory=set)
    expect_output: bool = True


CASES = [
    AcceptanceCase(
        key='ordinary_ur_store',
        title='普通客户 UR门店 + 池州，命中普通账户',
        client_short='UR门店',
        pay_location='池州',
        expected_account='12194678311010',
        expected_bank='招行上海控江路支行',
        expected_account_type_contains='一般户',
        expected_applicability_contains='全客户适用',
        expected_display_name='池州创铭景宏服务外包有限公司',
        expected_document_types={'dispatch_request', 'payroll_detail_split'},
    ),
    AcceptanceCase(
        key='external_xiaoyou_derived_tax',
        title='对外付款 小友落地发薪，缺个税由系统补算',
        client_short='UR门店',
        pay_location='小友落地发薪',
        taxable=8200.0,
        tax=None,
        real_pay=8000.0,
        expected_account='321010100100366887',
        expected_bank='兴业银行北京分行营业部',
        expected_applicability_contains='小友专用',
        expected_display_name='池州创铭景宏服务外包有限公司',
        expected_document_types={'external_payment', 'payroll_detail_split'},
        expected_issue_codes={'tax_derived'},
    ),
    AcceptanceCase(
        key='chaimen_dedicated',
        title='柴门 + 池州，命中柴门共管户',
        client_short='柴门',
        pay_location='池州',
        expected_account='121946783110002',
        expected_bank='招行上海漕河泾支行',
        expected_account_type_contains='柴门',
        expected_applicability_contains='柴门专用',
        expected_display_name='池州创铭景宏服务外包有限公司-柴门专用',
        expected_document_types={'dispatch_request', 'payroll_detail_split'},
    ),
    AcceptanceCase(
        key='chaimen_direct_short',
        title='柴门 + 池州-柴门专用，按 5.27 唯一简称直连专用账户',
        client_short='柴门',
        pay_location='池州-柴门专用',
        expected_account='121946783110002',
        expected_bank='招行上海漕河泾支行',
        expected_account_type_contains='柴门',
        expected_applicability_contains='柴门专用',
        expected_display_name='池州创铭景宏服务外包有限公司-柴门专用',
        expected_document_types={'dispatch_request', 'payroll_detail_split'},
    ),
    AcceptanceCase(
        key='jiwu_dedicated',
        title='极物 + 安徽睿远，命中极物共管户',
        client_short='极物',
        pay_location='安徽睿远',
        expected_account='121939092410001',
        expected_bank='深圳,招行珠海南屏支行, 人民币',
        expected_account_type_contains='极物',
        expected_applicability_contains='极物专用',
        expected_display_name='安徽睿远人力资源服务有限公司-极物安徽专用',
        expected_document_types={'dispatch_request', 'payroll_detail_split'},
    ),
    AcceptanceCase(
        key='chaimen_default_location',
        title='柴门工资行缺发薪地，由客户合作模式补齐',
        client_short='柴门',
        pay_location=None,
        expected_account='121946783110002',
        expected_bank='招行上海漕河泾支行',
        expected_account_type_contains='柴门',
        expected_applicability_contains='柴门专用',
        expected_display_name='池州创铭景宏服务外包有限公司-柴门专用',
        expected_input_source='client_cooperation',
        expected_document_types={'dispatch_request', 'payroll_detail_split'},
        expected_issue_codes={'pay_location_defaulted_from_cooperation'},
    ),
    AcceptanceCase(
        key='system_calculate',
        title='系统计算模式，工资表只给月计税工资',
        client_short='UR门店',
        pay_location='池州',
        calculation_mode='system_calculate',
        taxable=9000.0,
        tax=None,
        real_pay=None,
        expected_account='12194678311010',
        expected_bank='招行上海控江路支行',
        expected_account_type_contains='一般户',
        expected_applicability_contains='全客户适用',
        expected_display_name='池州创铭景宏服务外包有限公司',
        expected_document_types={'dispatch_request', 'payroll_detail_split'},
    ),
    AcceptanceCase(
        key='unknown_duplicate_blocked',
        title='未知客户 + 池州全称，多候选账户阻断正式输出',
        client_short='未知客户',
        pay_location='池州创铭景宏服务外包有限公司落地发薪',
        expected_blocked=True,
        expect_output=False,
        expected_document_types={'salary_total', 'payment_notice_home'},
        expected_issue_codes={'cooperation_mode_unmatched', 'ambiguous_pay_location'},
    ),
    AcceptanceCase(
        key='ordinary_special_short_blocked',
        title='普通客户误填池州-柴门专用，阻断正式输出',
        client_short='UR门店',
        pay_location='池州-柴门专用',
        expected_blocked=True,
        expect_output=False,
        expected_document_types={'salary_total', 'payment_notice_home'},
        expected_issue_codes={'dedicated_account_client_mismatch'},
    ),
]

TRANSFER_COMBO_CASE = AcceptanceCase(
    key='transfer_combo_output',
    title='组合输出 顾问/易优聘/对外付款 + 付款通知公司控制',
    client_short='T12组合',
    pay_location=None,
    expected_blocked=False,
    expected_document_types={
        'external_payment',
        'internal_payment_total',
        'invoice_total',
        'internal_payment_split',
        'dispatch_request',
        'payroll_detail_split',
    },
)

TRANSFER_COMBO_EXPECTED_SHEETS = [
    '付款通知',
    '工资总表',
    '累计个税总表',
    '合计发薪明细',
    '对外付款-山水落地发薪',
    '山水落地发薪-发薪明细',
    '顾问-合计付款',
    '顾问-合计开票',
    '苏州-付款',
    '苏州-发放申请',
    '苏州-发薪明细',
    '西安-付款',
    '西安-发放申请',
    '西安-发薪明细',
    '易优聘-合计付款',
    '易优聘-合计开票',
    '青岛分-付款',
    '青岛分-发放申请',
    '青岛分-发薪明细',
]


def _update_client_info(wb, case: AcceptanceCase) -> None:
    ws = wb['客户信息']
    values = {
        '客户简称': case.client_short,
        '客户简称 *': case.client_short,
        '客户全称': f'{case.client_short}验收客户有限公司',
        '服务周期': '2026-05',
        '服务周期 *': '2026-05',
        '默认发薪地': '',
        '默认劳务费': '',
        '服务费税率': '',
        '收款户名': '',
        '收款账号': '',
        '收款开户行': '',
    }
    for row in range(2, ws.max_row + 1):
        key = _text(ws.cell(row, 1).value).replace(' *', '')
        if key in values:
            ws.cell(row, 2).value = values[key]
        original_key = _text(ws.cell(row, 1).value)
        if original_key in values:
            ws.cell(row, 2).value = values[original_key]


def _update_channels(wb) -> None:
    ws = wb['发薪渠道']
    _clear_rows(ws)
    rows = [
        ['池州', '自发', '池州创铭景宏服务外包有限公司', '12194678311010', '招行上海控江路支行', '', 0, 0, '验收样例', '池州'],
        ['池州-柴门专用', '自发', '池州创铭景宏服务外包有限公司', '121946783110002', '招行上海漕河泾支行', '', 0, 0, '验收样例', '池州-柴门专用'],
        ['安徽睿远', '自发', '安徽睿远人力资源服务有限公司', '121939092410903', '招商银行长宁支行', '', 0, 0, '验收样例', '安徽睿远'],
        ['安徽睿远-极物专用', '自发', '安徽睿远人力资源服务有限公司', '121939092410001', '深圳,招行珠海南屏支行, 人民币', '', 0, 0, '验收样例', '安徽睿远-极物专用'],
        ['小友落地发薪', '外付款', '北京顺新小友网络科技有限公司', '321010100100366887', '兴业银行北京分行营业部', '', 0, 0, '验收样例', '小友落地发薪|北京顺新小友网络科技有限公司'],
    ]
    for row_idx, row in enumerate(rows, start=2):
        _copy_row_style(ws, 1, row_idx)
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row_idx, col_idx).value = value


def _salary_row(case: AcceptanceCase) -> list[Any]:
    wb = load_workbook(SOURCE_INPUT_TEMPLATE, read_only=True, data_only=True)
    try:
        ws = wb['工资总表']
        headers = _header_map(ws)
        row = [''] * ws.max_column
    finally:
        wb.close()

    real_for_bank = case.real_pay if case.real_pay is not None else ''
    _set_by_header(row, headers, 1, '序号')
    _set_by_header(row, headers, f'{case.key.upper()}001', '员工工号')
    _set_by_header(row, headers, f'{case.client_short}员工', '报税姓名', '姓名')
    _set_by_header(row, headers, '验收岗位', '职位')
    _set_by_header(row, headers, case.taxable, '应发合计')
    _set_by_header(row, headers, 612.96, '养老公司')
    _set_by_header(row, headers, 268.17, '医疗公司')
    _set_by_header(row, headers, 26.82, '失业公司')
    _set_by_header(row, headers, 38.31, '生育公司')
    _set_by_header(row, headers, 12.26, '工伤公司')
    _set_by_header(row, headers, 0, '重大医疗公司')
    _set_by_header(row, headers, 958.52, '社保公司小计')
    _set_by_header(row, headers, 306.48, '养老个人')
    _set_by_header(row, headers, 76.62, '医疗个人')
    _set_by_header(row, headers, 11.49, '失业个人')
    _set_by_header(row, headers, 0, '重大医疗个人')
    _set_by_header(row, headers, 394.59, '社保个人小计')
    _set_by_header(row, headers, 958.52, '社保合计公司')
    _set_by_header(row, headers, 394.59, '社保合计个人')
    _set_by_header(row, headers, 1353.11, '社保合计')
    _set_by_header(row, headers, 168, '公积金公司')
    _set_by_header(row, headers, 168, '公积金个人')
    _set_by_header(row, headers, 168, '公积金合计公司')
    _set_by_header(row, headers, 168, '公积金合计个人')
    _set_by_header(row, headers, 336, '公积金合计')
    _set_by_header(row, headers, case.taxable, '本月税前工资计算个税列', '本月计税工资')
    _set_by_header(row, headers, case.taxable, '本月工资税前', '本月工资税前池州计算')
    _set_by_header(row, headers, case.tax if case.tax is not None else '', '个税')
    _set_by_header(row, headers, case.real_pay if case.real_pay is not None else '', '实发合计')
    _set_by_header(row, headers, f'11010119900101{len(case.key):04d}', '报税身份证号', '身份证号')
    _set_by_header(row, headers, '招商银行', '实发1开户银行', '开户银行')
    _set_by_header(row, headers, '北京分行', '实发1开户支行信息', '开户支行')
    _set_by_header(row, headers, '6222000000000001', '实发1银行账号', '银行卡号')
    _set_by_header(row, headers, '13800000001', '报税手机号', '手机号')
    _set_by_header(row, headers, 0, '父母津贴基数')
    _set_by_header(row, headers, 0, '实发2父母实发津贴')
    _set_by_header(row, headers, real_for_bank, '实发1员工本人', '实发1')
    _set_by_header(row, headers, case.pay_location or '', '发薪地')
    _set_by_header(row, headers, case.title, '备注', '行备注')
    return row


def _update_salary(wb, case: AcceptanceCase) -> None:
    ws = wb['工资总表']
    original_headers = _source_salary_headers()
    _clear_rows(ws)
    _copy_row_style(ws, 1, 2)
    row = _salary_row(case)
    for col_idx, value in enumerate(row, start=1):
        ws.cell(2, col_idx).value = value
    last_col = 0
    for col in range(1, ws.max_column + 1):
        if _text(ws.cell(1, col).value):
            last_col = col
    current_headers = [ws.cell(1, col).value for col in range(1, last_col + 1)]
    if current_headers != original_headers:
        raise RuntimeError('生成验收样例时工资总表表头发生变化')


def _update_special(wb, case: AcceptanceCase) -> None:
    if '专项' not in wb.sheetnames:
        return
    ws = wb['专项']
    _clear_rows(ws)
    _copy_row_style(ws, 1, 2)
    name = f'{case.client_short}员工'
    id_number = f'11010119900101{len(case.key):04d}'
    row = [name, id_number, 1000, 0, 0, 0, 0, 0, 1000]
    for col_idx, value in enumerate(row, start=1):
        ws.cell(2, col_idx).value = value


def build_case_workbook(case: AcceptanceCase, path: Path) -> None:
    wb = load_workbook(SOURCE_INPUT_TEMPLATE)
    try:
        _update_client_info(wb, case)
        _update_channels(wb)
        _update_salary(wb, case)
        _update_special(wb, case)
        for ws in wb.worksheets:
            ws.sheet_view.showGridLines = False
        path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(path)
    finally:
        wb.close()


def _set_client_info_values(wb, values: dict[str, Any]) -> None:
    ws = wb['客户信息']
    for row in range(2, ws.max_row + 1):
        key = _text(ws.cell(row, 1).value).replace(' *', '')
        original_key = _text(ws.cell(row, 1).value)
        if key in values:
            ws.cell(row, 2).value = values[key]
        if original_key in values:
            ws.cell(row, 2).value = values[original_key]


def _replace_channels_with_rows(wb, rows: list[dict[str, Any]]) -> None:
    ws = wb['发薪渠道']
    _clear_rows(ws)
    for row_idx, values in enumerate(rows, start=2):
        _copy_row_style(ws, 1, row_idx)
        row = _row_for_headers(ws, values)
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row_idx, col_idx).value = value


def _replace_salary_with_cases(wb, cases: list[AcceptanceCase]) -> None:
    ws = wb['工资总表']
    original_headers = _source_salary_headers()
    _clear_rows(ws)
    for row_idx, case in enumerate(cases, start=2):
        _copy_row_style(ws, 1, row_idx)
        row = _salary_row(case)
        for col_idx, value in enumerate(row, start=1):
            ws.cell(row_idx, col_idx).value = value

    last_col = 0
    for col in range(1, ws.max_column + 1):
        if _text(ws.cell(1, col).value):
            last_col = col
    current_headers = [ws.cell(1, col).value for col in range(1, last_col + 1)]
    if current_headers != original_headers:
        raise RuntimeError('生成组合验收样例时工资总表表头发生变化')


def build_transfer_combo_workbook(path: Path) -> None:
    wb = load_workbook(SOURCE_INPUT_TEMPLATE)
    try:
        _set_client_info_values(wb, {
            '客户简称': TRANSFER_COMBO_CASE.client_short,
            '客户简称 *': TRANSFER_COMBO_CASE.client_short,
            '客户全称': f'{TRANSFER_COMBO_CASE.client_short}验收客户有限公司',
            '服务周期': '2026-05',
            '服务周期 *': '2026-05',
            '默认发薪地': '',
            '默认劳务费': '',
            '服务费税率': '',
            '收款户名': '',
            '收款账号': '',
            '收款开户行': '',
            '付款通知公司控制': '安徽睿远人力资源服务有限公司',
            '制表人': '验收制表',
            '部门审核': '验收部门',
            '财务审核': '验收财务',
            '总经办': '验收总经',
        })
        _replace_channels_with_rows(wb, [
            {
                '发薪地': '苏州',
                '发薪方式': '转顾问',
                '收款户名': '睿远人力资源顾问（上海）有限公司苏州姑苏区分公司',
                '收款账号': '121940209810901',
                '开户行': '招商银行大连路支行',
                '月度服务费': 0,
                '月度残保金': 0,
                '备注': '组合验收',
            },
            {
                '发薪地': '西安',
                '发薪方式': '转顾问',
                '收款户名': '睿远人力资源顾问（上海）有限公司西安分公司',
                '收款账号': '121943063310402',
                '开户行': '招商银行上海长宁支行',
                '月度服务费': 0,
                '月度残保金': 0,
                '备注': '组合验收',
            },
            {
                '发薪地': '青岛分',
                '发薪方式': '转易优聘',
                '收款户名': '上海易优聘人力资源有限公司青岛分公司',
                '收款账号': '121987792210000',
                '开户行': '上海, 招商银行上海控江路支行, 人民币',
                '月度服务费': 0,
                '月度残保金': 0,
                '备注': '组合验收',
            },
            {
                '发薪地': '山水落地发薪',
                '发薪方式': '外付款',
                '收款户名': '山水江河（北京）人力资源管理有限公司',
                '收款账号': '110948525310001',
                '开户行': '招商银行北京东四环支行',
                '月度服务费': 0,
                '月度残保金': 0,
                '备注': '组合验收',
            },
        ])
        _replace_salary_with_cases(wb, [
            AcceptanceCase('combo_suzhou', TRANSFER_COMBO_CASE.title, TRANSFER_COMBO_CASE.client_short, '苏州', taxable=1000, tax=10, real_pay=990),
            AcceptanceCase('combo_xian', TRANSFER_COMBO_CASE.title, TRANSFER_COMBO_CASE.client_short, '西安', taxable=2000, tax=20, real_pay=1980),
            AcceptanceCase('combo_qingdao', TRANSFER_COMBO_CASE.title, TRANSFER_COMBO_CASE.client_short, '青岛分', taxable=3000, tax=30, real_pay=2970),
            AcceptanceCase('combo_shanshui', TRANSFER_COMBO_CASE.title, TRANSFER_COMBO_CASE.client_short, '山水落地发薪', taxable=4000, tax=40, real_pay=3960),
        ])
        for ws in wb.worksheets:
            ws.sheet_view.showGridLines = False
        path.parent.mkdir(parents=True, exist_ok=True)
        wb.save(path)
    finally:
        wb.close()


def _assert_condition(errors: list[str], condition: bool, message: str) -> None:
    if not condition:
        errors.append(message)


def _document_types(plan: dict[str, Any]) -> set[str]:
    return {item.get('document_type') for item in plan.get('items') or []}


def _home_item(plan: dict[str, Any]) -> dict[str, Any]:
    return next((item for item in plan.get('items') or [] if item.get('document_type') == 'payment_notice_home'), {})


def _verify_output_workbook(case: AcceptanceCase, output: dict[str, Any], errors: list[str]) -> dict[str, Any]:
    checks: dict[str, Any] = {
        'output_path': output.get('output_path'),
        'sheets': output.get('sheets') or [],
    }
    path = Path(output['output_path'])
    expected_headers = _source_salary_headers()
    _assert_condition(errors, path.exists(), f"{case.key}: 输出文件不存在：{path}")
    if not path.exists():
        return checks

    wb = load_workbook(path, data_only=True)
    try:
        for sheet in ('工资总表', '合计发薪明细'):
            _assert_condition(errors, sheet in wb.sheetnames, f"{case.key}: 输出缺少 {sheet}")
            if sheet in wb.sheetnames:
                headers = [cell.value for cell in wb[sheet][1]]
                _assert_condition(errors, headers == expected_headers, f"{case.key}: {sheet} 表头未与输入工资总表保持一致")

        if '付款通知' in wb.sheetnames:
            ws = wb['付款通知']
            checks['payment_notice_a1'] = ws['A1'].value
            checks['payment_notice_k9'] = ws['K9'].value
            checks['payment_notice_k10'] = ws['K10'].value
            if case.expected_display_name:
                _assert_condition(
                    errors,
                    ws['A1'].value == case.expected_display_name,
                    f"{case.key}: 付款通知 A1 不符合客户合作模式显示名",
                )
            if case.expected_account:
                _assert_condition(
                    errors,
                    ws['K9'].value == f'银行账号：{case.expected_account}',
                    f"{case.key}: 付款通知 K9 汇款账号不正确",
                )
            if case.expected_bank:
                _assert_condition(
                    errors,
                    ws['K10'].value == f'开户行：{case.expected_bank}',
                    f"{case.key}: 付款通知 K10 开户行不正确",
                )
        else:
            errors.append(f"{case.key}: 输出缺少付款通知")
    finally:
        wb.close()
    return checks


def _verify_transfer_combo_output_workbook(plan: dict[str, Any], output: dict[str, Any], errors: list[str]) -> dict[str, Any]:
    checks: dict[str, Any] = {
        'output_path': output.get('output_path'),
        'sheets': output.get('sheets') or [],
    }
    path = Path(output['output_path'])
    expected_headers = _source_salary_headers()
    _assert_condition(errors, path.exists(), f"{TRANSFER_COMBO_CASE.key}: 输出文件不存在：{path}")
    if not path.exists():
        return checks

    plan_sheet_names = [item.get('sheet_name') for item in plan.get('items') or []]
    by_name = {item.get('sheet_name'): item for item in plan.get('items') or []}
    _assert_condition(
        errors,
        plan_sheet_names == TRANSFER_COMBO_EXPECTED_SHEETS,
        f"{TRANSFER_COMBO_CASE.key}: DocumentPlan sheet 顺序不正确，实际 {plan_sheet_names}",
    )
    for forbidden in (
        '苏州-合计付款', '苏州-合计开票',
        '西安-合计付款', '西安-合计开票',
        '青岛分-合计付款', '青岛分-合计开票',
        '转顾问-合计付款', '转顾问-合计开票',
        '转易优聘-合计付款', '转易优聘-合计开票',
    ):
        _assert_condition(errors, forbidden not in plan_sheet_names, f"{TRANSFER_COMBO_CASE.key}: 不应生成 {forbidden}")
    _assert_condition(errors, (by_name.get('顾问-合计付款') or {}).get('group_key') == '转顾问', f"{TRANSFER_COMBO_CASE.key}: 顾问合计付款内部 group_key 应为转顾问")
    _assert_condition(errors, (by_name.get('顾问-合计开票') or {}).get('group_key') == '转顾问', f"{TRANSFER_COMBO_CASE.key}: 顾问合计开票内部 group_key 应为转顾问")
    _assert_condition(errors, (by_name.get('易优聘-合计付款') or {}).get('group_key') == '转易优聘', f"{TRANSFER_COMBO_CASE.key}: 易优聘合计付款内部 group_key 应为转易优聘")
    _assert_condition(errors, (by_name.get('易优聘-合计开票') or {}).get('group_key') == '转易优聘', f"{TRANSFER_COMBO_CASE.key}: 易优聘合计开票内部 group_key 应为转易优聘")

    wb = load_workbook(path, data_only=False)
    try:
        _assert_condition(errors, wb.sheetnames == TRANSFER_COMBO_EXPECTED_SHEETS, f"{TRANSFER_COMBO_CASE.key}: 输出 sheet 顺序不正确，实际 {wb.sheetnames}")
        for sheet in ('工资总表', '合计发薪明细', '苏州-发薪明细', '青岛分-发薪明细'):
            _assert_condition(errors, sheet in wb.sheetnames, f"{TRANSFER_COMBO_CASE.key}: 输出缺少 {sheet}")
            if sheet in wb.sheetnames:
                headers = [cell.value for cell in wb[sheet][1]][:len(expected_headers)]
                _assert_condition(errors, headers == expected_headers, f"{TRANSFER_COMBO_CASE.key}: {sheet} 表头未与输入工资总表保持一致")

        def check(sheet: str, coord: str, expected: Any) -> None:
            if sheet not in wb.sheetnames:
                errors.append(f"{TRANSFER_COMBO_CASE.key}: 输出缺少 {sheet}")
                return
            actual = wb[sheet][coord].value
            _assert_condition(errors, actual == expected, f"{TRANSFER_COMBO_CASE.key}: {sheet}!{coord} 期望 {expected!r}，实际 {actual!r}")

        check('付款通知', 'A1', '安徽睿远人力资源服务有限公司')
        check('付款通知', 'A2', 'T12组合202605 付款通知单')
        check('付款通知', 'F8', '=H30')
        check('付款通知', 'H26', '=ROUND(SUM(H16:H25)*G26,2)')

        check('对外付款-山水落地发薪', 'A1', '安徽睿远人力资源服务有限公司')
        check('对外付款-山水落地发薪', 'A2', 'T12组合202605-山水落地发薪发薪   付款单')
        check('对外付款-山水落地发薪', 'K8', '账户：山水江河（北京）人力资源管理有限公司')
        check('对外付款-山水落地发薪', 'K9', '银行账号：110948525310001')
        check('对外付款-山水落地发薪', 'K10', '开户行：招商银行北京东四环支行')
        check('对外付款-山水落地发薪', 'D8', '=H21')
        check('对外付款-山水落地发薪', 'H21', '=SUM(H16:H20)')

        check('顾问-合计付款', 'A1', '安徽睿远人力资源服务有限公司')
        check('顾问-合计付款', 'A2', '睿远人力资源顾问（上海）有限公司   T12组合202605 付款')
        check('顾问-合计付款', 'K8', '户名：睿远人力资源顾问（上海）有限公司')
        check('顾问-合计付款', 'K9', '银行账号：121938726710911')
        check('顾问-合计付款', 'K10', '开户行：招商银行股份有限公司上海长宁支行')
        check('顾问-合计付款', 'H22', '=ROUND(SUM(H16:H21)*G22,2)')

        check('顾问-合计开票', 'A1', '安徽睿远人力资源服务有限公司')
        check('顾问-合计开票', 'A2', '睿远人力资源顾问（上海）有限公司   T12组合202605 开票')
        check('顾问-合计开票', 'I19', '实发+个税')
        check('顾问-合计开票', 'H23', '=SUM(H16:H22)')

        check('苏州-付款', 'A1', '睿远人力资源顾问（上海）有限公司')
        check('苏州-付款', 'A2', '睿远人力资源顾问（上海）有限公司苏州姑苏区分公司  T12组合202605 （付款）')
        check('苏州-付款', 'K8', '户名：睿远人力资源顾问（上海）有限公司苏州姑苏区分公司')
        check('苏州-付款', 'K9', '银行账号：121940209810901')
        check('苏州-付款', 'K10', '开户行：招商银行大连路支行')

        check('苏州-发放申请', 'A1', '睿远人力资源顾问（上海）有限公司苏州姑苏区分公司')
        check('苏州-发放申请', 'J8', '户名：睿远人力资源顾问（上海）有限公司苏州姑苏区分公司')
        check('苏州-发放申请', 'J9', '银行账号：121940209810901')
        check('苏州-发放申请', 'J10', '开户行：招商银行大连路支行')
        check('苏州-发放申请', 'D8', '=G21')
        check('苏州-发放申请', 'G21', '=SUM(G16:G17)')

        check('易优聘-合计付款', 'A1', '安徽睿远人力资源服务有限公司')
        check('易优聘-合计付款', 'A2', '上海易优聘人力资源有限公司   T12组合202605 付款')
        check('易优聘-合计付款', 'K8', '户名：上海易优聘人力资源有限公司')
        check('易优聘-合计付款', 'K9', '银行账号：121986746010000')

        check('青岛分-付款', 'A1', '上海易优聘人力资源有限公司')
        check('青岛分-付款', 'A2', '上海易优聘人力资源有限公司青岛分公司  T12组合202605 （付款）')
        check('青岛分-付款', 'K8', '户名：上海易优聘人力资源有限公司青岛分公司')
        check('青岛分-付款', 'K9', '银行账号：121987792210000')

        check('青岛分-发放申请', 'A1', '上海易优聘人力资源有限公司青岛分公司')
        check('青岛分-发放申请', 'J8', '户名：上海易优聘人力资源有限公司青岛分公司')
        check('青岛分-发放申请', 'J9', '银行账号：121987792210000')
    finally:
        wb.close()
    return checks


def _run_case(
    case: AcceptanceCase,
    db: URDB,
    master_version_id: int,
    input_dir: Path,
) -> dict[str, Any]:
    errors: list[str] = []
    input_path = input_dir / f'{_safe_filename(case.key)}.xlsx'
    build_case_workbook(case, input_path)

    processor = URBatchProcessor(db)
    batch = processor.create_batch_from_file(
        str(input_path),
        input_path.name,
        calculation_mode=case.calculation_mode,
        master_version_id=master_version_id,
    )
    preview_before = processor.preview(batch['batch_id'])
    calc = processor.calculate_batch(batch['batch_id'])
    preview = processor.preview(batch['batch_id'])
    plan = URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
    row = (preview.get('rows_preview') or [{}])[0]
    issue_codes = {issue.get('code') for issue in preview.get('issues') or []}
    docs = _document_types(plan)
    home = _home_item(plan)
    output: dict[str, Any] | None = None
    output_checks: dict[str, Any] = {}
    render_error = ''

    _assert_condition(
        errors,
        bool(preview['summary']['generation_blocked']) is case.expected_blocked,
        f"{case.key}: generation_blocked 期望 {case.expected_blocked}，实际 {preview['summary']['generation_blocked']}",
    )
    _assert_condition(errors, docs.issuperset({'salary_total', 'tax_cumulative_total', 'payroll_detail_total', 'payment_notice_home'}), f"{case.key}: 缺少基础单据类型")
    _assert_condition(errors, docs.issuperset(case.expected_document_types), f"{case.key}: DocumentPlan 缺少期望单据 {sorted(case.expected_document_types - docs)}")
    _assert_condition(errors, issue_codes.issuperset(case.expected_issue_codes), f"{case.key}: 缺少期望问题码 {sorted(case.expected_issue_codes - issue_codes)}")

    if not case.expected_blocked:
        _assert_condition(errors, calc['status'] == 'calculated', f"{case.key}: 批次计算状态不是 calculated")
        _assert_condition(errors, preview['summary']['issue_error_count'] == 0, f"{case.key}: 存在严重错误")
        _assert_condition(errors, row.get('pay_location_match_status') == 'matched', f"{case.key}: 发薪地未匹配成功")
        _assert_condition(errors, row.get('pay_location_input_source') == case.expected_input_source, f"{case.key}: 发薪地来源不符合预期")
        if case.expected_account:
            _assert_condition(errors, row.get('bank_account') == case.expected_account, f"{case.key}: 行级最终账号不正确")
            _assert_condition(errors, home.get('payee_account') == case.expected_account, f"{case.key}: DocumentPlan 首页账号不正确")
        if case.expected_account_type_contains:
            _assert_condition(errors, case.expected_account_type_contains in _text(row.get('account_type')), f"{case.key}: 账户性质不符合预期")
        if case.expected_applicability_contains:
            _assert_condition(errors, case.expected_applicability_contains in _text(row.get('applicability')), f"{case.key}: 适用性不符合预期")
        if case.expected_display_name:
            _assert_condition(errors, home.get('cooperation_display_name') == case.expected_display_name, f"{case.key}: DocumentPlan 合作模式显示名不正确")
        if case.calculation_mode == 'system_calculate':
            tax_rows = preview.get('tax_results_preview') or []
            _assert_condition(errors, bool(tax_rows), f"{case.key}: 系统计算没有税务结果")
            _assert_condition(errors, tax_rows[0].get('tax_source') == 'system_calculate', f"{case.key}: 税源未标记 system_calculate")
            _assert_condition(errors, row.get('tax') is not None and row.get('real_pay') is not None, f"{case.key}: 系统计算未回写个税和实发")

    if case.expect_output:
        try:
            output = URTemplateRenderer(db).render_batch(batch['batch_id'])
            output_checks = _verify_output_workbook(case, output, errors)
        except Exception as exc:  # noqa: BLE001
            render_error = str(exc)
            errors.append(f"{case.key}: 正式输出失败：{render_error}")
    else:
        try:
            URTemplateRenderer(db).render_batch(batch['batch_id'])
            errors.append(f"{case.key}: 阻断样例不应生成正式输出")
        except ValueError as exc:
            render_error = str(exc)
            _assert_condition(errors, '发薪地/账户匹配错误' in render_error, f"{case.key}: 阻断输出错误信息不符合预期")

    return {
        'case': case,
        'input_path': str(input_path),
        'batch': batch,
        'preview_before': preview_before,
        'preview': preview,
        'calc': calc,
        'plan': plan,
        'row': row,
        'issue_codes': sorted(issue_codes),
        'document_types': sorted(docs),
        'home_item': home,
        'output': output,
        'output_checks': output_checks,
        'render_error': render_error,
        'errors': errors,
        'passed': not errors,
    }


def _run_transfer_combo_case(
    db: URDB,
    master_version_id: int,
    input_dir: Path,
) -> dict[str, Any]:
    case = TRANSFER_COMBO_CASE
    errors: list[str] = []
    input_path = input_dir / f'{_safe_filename(case.key)}.xlsx'
    build_transfer_combo_workbook(input_path)

    processor = URBatchProcessor(db)
    batch = processor.create_batch_from_file(
        str(input_path),
        input_path.name,
        calculation_mode=case.calculation_mode,
        master_version_id=master_version_id,
    )
    preview_before = processor.preview(batch['batch_id'])
    calc = processor.calculate_batch(batch['batch_id'])
    preview = processor.preview(batch['batch_id'])
    plan = URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
    row = (preview.get('rows_preview') or [{}])[0]
    issue_codes = {issue.get('code') for issue in preview.get('issues') or []}
    docs = _document_types(plan)
    home = _home_item(plan)
    output: dict[str, Any] | None = None
    output_checks: dict[str, Any] = {}
    render_error = ''

    _assert_condition(errors, preview['summary']['generation_blocked'] is False, f"{case.key}: 不应阻断正式输出")
    _assert_condition(errors, calc['status'] == 'calculated', f"{case.key}: 批次计算状态不是 calculated")
    _assert_condition(errors, preview['summary']['issue_error_count'] == 0, f"{case.key}: 存在严重错误")
    _assert_condition(errors, docs.issuperset({'salary_total', 'tax_cumulative_total', 'payroll_detail_total', 'payment_notice_home'}), f"{case.key}: 缺少基础单据类型")
    _assert_condition(errors, docs.issuperset(case.expected_document_types), f"{case.key}: DocumentPlan 缺少期望单据 {sorted(case.expected_document_types - docs)}")

    try:
        output = URTemplateRenderer(db).render_batch(batch['batch_id'])
        output_checks = _verify_transfer_combo_output_workbook(plan, output, errors)
    except Exception as exc:  # noqa: BLE001
        render_error = str(exc)
        errors.append(f"{case.key}: 正式输出失败：{render_error}")

    return {
        'case': case,
        'input_path': str(input_path),
        'batch': batch,
        'preview_before': preview_before,
        'preview': preview,
        'calc': calc,
        'plan': plan,
        'row': row,
        'issue_codes': sorted(issue_codes),
        'document_types': sorted(docs),
        'home_item': home,
        'output': output,
        'output_checks': output_checks,
        'render_error': render_error,
        'errors': errors,
        'passed': not errors,
    }


def _report_line(value: Any) -> str:
    text = _text(value)
    return text.replace('|', '\\|').replace('\n', ' ')


def build_report(context: dict[str, Any], results: list[dict[str, Any]]) -> str:
    passed = sum(1 for item in results if item['passed'])
    failed = len(results) - passed
    lines = [
        '# UR T12 端到端验收报告',
        '',
        f"- 生成时间：{context['generated_at']}",
        f"- 运行目录：`{context['run_dir']}`",
        f"- 主数据源：`{DEFAULT_INTERNAL_FILE}`、`{DEFAULT_EXTERNAL_FILE}`",
        f"- 客户合作模式：`{DEFAULT_COOPERATION_FILE}`",
        f"- 输出模板：`{DEFAULT_TEMPLATE}`",
        f"- 主数据版本：{context['master']['version_id']}，错误 {context['master']['validation_summary']['error_count']}，警告 {context['master']['validation_summary']['warning_count']}",
        f"- 客户合作模式版本：{context['cooperation']['version_id']}，错误 {context['cooperation']['validation_summary']['error_count']}，警告 {context['cooperation']['validation_summary']['warning_count']}",
        f"- 模板版本：{context['template']['id']} `{context['template']['version_name']}`",
        f"- 验收结果：{passed}/{len(results)} 通过，{failed} 失败",
        '',
        '## 样例结果',
        '',
        '| 状态 | 样例 | 模式 | 批次 | 可输出 | 单据数 | 输出文件 |',
        '| --- | --- | --- | --- | --- | ---: | --- |',
    ]
    for result in results:
        case = result['case']
        output_path = (result.get('output') or {}).get('output_path') or result.get('render_error') or ''
        lines.append(
            '| {status} | {title} | {mode} | {batch_id} | {blocked} | {doc_count} | {output} |'.format(
                status='PASS' if result['passed'] else 'FAIL',
                title=_report_line(case.title),
                mode=case.calculation_mode,
                batch_id=result['batch']['batch_id'],
                blocked='否' if result['preview']['summary']['generation_blocked'] else '是',
                doc_count=result['plan']['item_count'],
                output=_report_line(output_path),
            )
        )

    lines.extend([
        '',
        '## 核心检查',
        '',
        '| 样例 | 发薪地来源 | 匹配状态 | 候选账户 | 最终账号 | 账户性质 | 适用性 | 问题码 |',
        '| --- | --- | --- | ---: | --- | --- | --- | --- |',
    ])
    for result in results:
        case = result['case']
        row = result.get('row') or {}
        lines.append(
            '| {case} | {source} | {match} | {candidates} | {account} | {account_type} | {applicability} | {issues} |'.format(
                case=_report_line(case.key),
                source=_report_line(row.get('pay_location_input_source')),
                match=_report_line(row.get('pay_location_match_status')),
                candidates=row.get('pay_location_candidate_count') or 0,
                account=_report_line(row.get('bank_account')),
                account_type=_report_line(row.get('account_type')),
                applicability=_report_line(row.get('applicability')),
                issues=_report_line(', '.join(result.get('issue_codes') or [])),
            )
        )

    lines.extend([
        '',
        '## 交付检查清单',
        '',
        f"- {'PASS' if context['master']['validation_summary']['error_count'] == 0 else 'FAIL'} 主数据真实文件可导入，且无错误级问题",
        f"- {'PASS' if context['cooperation']['validation_summary']['error_count'] == 0 else 'FAIL'} 客户合作模式真实文件可导入，且无错误级问题",
        f"- {'PASS' if all(r['passed'] for r in results if r['case'].expect_output) else 'FAIL'} 可输出样例均完成上传、计算、DocumentPlan 和正式 Excel 输出",
        f"- {'PASS' if any(r['case'].expected_blocked and r['passed'] for r in results) else 'FAIL'} 阻断样例禁止正式输出",
        f"- {'PASS' if all('工资总表' in ((r.get('output') or {}).get('sheets') or []) for r in results if r['case'].expect_output) else 'FAIL'} 输出文件包含工资总表",
        f"- {'PASS' if all('合计发薪明细' in ((r.get('output') or {}).get('sheets') or []) for r in results if r['case'].expect_output) else 'FAIL'} 输出文件包含合计发薪明细",
    ])

    failures = [result for result in results if result['errors']]
    if failures:
        lines.extend(['', '## 失败详情', ''])
        for result in failures:
            lines.append(f"### {result['case'].key}")
            for error in result['errors']:
                lines.append(f"- {error}")
            lines.append('')

    return '\n'.join(lines) + '\n'


def run_acceptance(output_dir: Path = DEFAULT_OUTPUT_DIR, report_path: Path = DEFAULT_REPORT) -> dict[str, Any]:
    generated_at = datetime.now().strftime('%Y-%m-%d %H:%M:%S')
    run_id = datetime.now().strftime('%Y%m%d%H%M%S')
    run_dir = output_dir / run_id
    input_dir = run_dir / 'inputs'
    rendered_dir = run_dir / 'outputs'
    run_dir.mkdir(parents=True, exist_ok=True)
    input_dir.mkdir(parents=True, exist_ok=True)
    rendered_dir.mkdir(parents=True, exist_ok=True)

    renderer_module.OUTPUT_DIR = rendered_dir

    db = URDB(run_dir / 'acceptance.db')
    master = URMasterDataService(db).import_from_files(version_name=f't12-master-{run_id}')
    cooperation = URClientCooperationService(db).import_from_file(
        version_name=f't12-cooperation-{run_id}',
        master_version_id=master['version_id'],
    )
    template = URTemplateVersionService(db).ensure_active_default()

    results = [_run_case(case, db, master['version_id'], input_dir) for case in CASES]
    results.append(_run_transfer_combo_case(db, master['version_id'], input_dir))
    context = {
        'generated_at': generated_at,
        'run_dir': str(run_dir),
        'master': master,
        'cooperation': cooperation,
        'template': template,
    }
    report = build_report(context, results)
    report_path.parent.mkdir(parents=True, exist_ok=True)
    report_path.write_text(report, encoding='utf-8')
    return {
        'context': context,
        'results': results,
        'report_path': str(report_path),
        'ok': all(result['passed'] for result in results)
            and master['validation_summary']['error_count'] == 0
            and cooperation['validation_summary']['error_count'] == 0,
    }


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    parser = argparse.ArgumentParser(description='Run UR T12 end-to-end acceptance checks.')
    parser.add_argument('--output-dir', default=str(DEFAULT_OUTPUT_DIR), help='验收运行目录，默认 data/acceptance')
    parser.add_argument('--report', default=str(DEFAULT_REPORT), help='Markdown 报告路径，默认 docs/ur-acceptance-report.md')
    return parser.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    result = run_acceptance(Path(args.output_dir), Path(args.report))
    passed = sum(1 for item in result['results'] if item['passed'])
    total = len(result['results'])
    print(f"UR T12 acceptance: {passed}/{total} passed")
    print(f"Report: {result['report_path']}")
    if not result['ok']:
        for item in result['results']:
            if item['errors']:
                print(f"- {item['case'].key}:")
                for error in item['errors']:
                    print(f"  - {error}")
        return 1
    return 0


if __name__ == '__main__':
    raise SystemExit(main())

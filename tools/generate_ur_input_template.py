from __future__ import annotations

from copy import copy
from pathlib import Path
import re

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill, Side, Border
from openpyxl.utils import get_column_letter
from openpyxl.worksheet.datavalidation import DataValidation


ROOT = Path(__file__).resolve().parents[1]
SOURCE_TEMPLATE = ROOT / 'data' / 'templates' / '工资输入范本-6.5.xlsx'
OUTPUT = ROOT / 'data' / 'templates' / 'UR工资结果表输入模板-2026-05.xlsx'

BLUE = '1F4E78'
BORDER = Border(
    left=Side(style='thin', color='D9D9D9'),
    right=Side(style='thin', color='D9D9D9'),
    top=Side(style='thin', color='D9D9D9'),
    bottom=Side(style='thin', color='D9D9D9'),
)


def latest_doc_file(pattern: str, fallback_name: str) -> Path:
    matches = sorted((ROOT / 'docs').glob(pattern), key=doc_file_sort_key)
    if matches:
        return matches[-1]
    return ROOT / 'docs' / fallback_name


def doc_file_sort_key(path: Path) -> tuple[tuple[int, ...], float, str]:
    numbers = re.findall(r'\d+(?:\.\d+)*', path.stem)
    version = tuple(int(part) for part in numbers[-1].split('.')) if numbers else ()
    try:
        mtime = path.stat().st_mtime
    except OSError:
        mtime = 0
    return version, mtime, path.name


INTERNAL_MASTER = latest_doc_file('*我司发薪地统计*.xlsx', '副本我司发薪地统计5.27.xlsx')
EXTERNAL_MASTER = latest_doc_file('对外发薪地统计*.xlsx', '对外发薪地统计5.25.xlsx')


def text(value) -> str:
    if value is None:
        return ''
    return str(value).replace('\u3000', ' ').strip()


def yes(value) -> str:
    return '是' if text(value) in {'是', 'Y', 'y', 'yes', 'YES', '1', 'true', 'True'} else '否'


def header_map(ws) -> dict[str, int]:
    return {
        text(ws.cell(1, c).value): c
        for c in range(1, ws.max_column + 1)
        if text(ws.cell(1, c).value)
    }


def cell(row, headers: dict[str, int], name: str):
    idx = headers.get(name)
    if not idx:
        return None
    return row[idx - 1] if len(row) >= idx else None


def read_locations() -> list[dict[str, str]]:
    out: list[dict[str, str]] = []
    for source, path in (('我司', INTERNAL_MASTER), ('对外', EXTERNAL_MASTER)):
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            ws = wb['Sheet1']
            headers = header_map(ws)
            for row in ws.iter_rows(min_row=2, values_only=True):
                full_name = text(cell(row, headers, '发薪地全称'))
                short_name = text(cell(row, headers, '发薪地简称'))
                company = text(cell(row, headers, '公司名称'))
                if not full_name and not short_name:
                    continue
                is_external = source == '对外'
                out.append({
                    'source': source,
                    'full_name': full_name,
                    'short_name': short_name,
                    'company': company,
                    'pay_mode': '外付款' if is_external else text(cell(row, headers, '发薪方式')),
                    'bank': text(cell(row, headers, '银行')),
                    'account': text(cell(row, headers, '账号')),
                    'account_type': text(cell(row, headers, '账户性质')),
                    'applicability': text(cell(row, headers, '适用性')),
                    'payment_total': '否' if is_external else yes(cell(row, headers, '付款单1-合计')),
                    'invoice_total': '否' if is_external else yes(cell(row, headers, '开票单-合计')),
                    'payment_split': '否' if is_external else yes(cell(row, headers, '付款单2-拆分')),
                    'dispatch_request': '否' if is_external else yes(cell(row, headers, '发放申请单')),
                    'payroll_detail': yes(cell(row, headers, '发薪明细')),
                    'external_payment': yes(cell(row, headers, '对外付款单')) if is_external else '否',
                    'service_fee': cell(row, headers, '人事管理费用-服务费/人') or 0,
                })
        finally:
            wb.close()
    return out


def copy_row_style(ws, source_row: int, target_row: int) -> None:
    for col in range(1, ws.max_column + 1):
        src = ws.cell(source_row, col)
        dst = ws.cell(target_row, col)
        if src.has_style:
            dst._style = copy(src._style)
        if src.number_format:
            dst.number_format = src.number_format
        if src.alignment:
            dst.alignment = copy(src.alignment)
        if src.font:
            dst.font = copy(src.font)
        if src.fill:
            dst.fill = copy(src.fill)
        if src.border:
            dst.border = copy(src.border)


def clear_rows(ws, start_row: int = 2) -> None:
    if ws.max_row >= start_row:
        ws.delete_rows(start_row, ws.max_row - start_row + 1)


def style_reference_sheet(ws) -> None:
    fill = PatternFill('solid', fgColor=BLUE)
    font = Font(color='FFFFFF', bold=True)
    for cell_obj in ws[1]:
        cell_obj.fill = fill
        cell_obj.font = font
        cell_obj.alignment = Alignment(horizontal='center', vertical='center', wrap_text=True)
        cell_obj.border = BORDER
    for row in ws.iter_rows(min_row=2):
        for cell_obj in row:
            cell_obj.border = BORDER
            cell_obj.alignment = Alignment(vertical='center', wrap_text=True)
    for col_cells in ws.columns:
        letter = get_column_letter(col_cells[0].column)
        width = 10
        for cell_obj in col_cells:
            if cell_obj.value is not None:
                width = max(width, min(len(str(cell_obj.value)) + 2, 36))
        ws.column_dimensions[letter].width = width


def update_client_info(wb) -> None:
    ws = wb['客户信息']
    values = {
        '客户简称 *': 'UR客户',
        '客户全称': 'UR客户有限公司',
        '服务周期 *': '2026-05',
        '发薪日': '',
        '默认劳务费': '',
        '默认发薪地': '',
        '服务费税率': '',
        '收款户名': '',
        '收款账号': '',
        '收款开户行': '',
        '转易优聘服务费单价': '',
        '转易优聘开票税率': '',
        '付款日': '',
        '付款通知公司控制': '',
        '制表人': '',
        '部门审核': '',
        '财务审核': '',
        '总经办': '',
    }
    for row in range(2, ws.max_row + 1):
        key = text(ws.cell(row, 1).value)
        if key in values:
            ws.cell(row, 2).value = values[key]


def channel_rows(locations: list[dict[str, str]]) -> list[list]:
    rows = []
    for loc in locations:
        name = loc['short_name'] or loc['full_name']
        rows.append([
            name,
            loc['pay_mode'],
            loc['company'],
            loc['account'],
            loc['bank'],
            '',
            loc['service_fee'] or 0,
            0,
            f"{loc['source']}发薪地主数据",
            loc['full_name'] if loc['full_name'] != name else '',
            loc['pay_mode'] if loc['pay_mode'] in ('转易优聘', '转顾问') else name,
            name,
            '',
            '是' if loc['payment_total'] == '是' or loc['payment_split'] == '是' or loc['external_payment'] == '是' else '否',
            loc['invoice_total'],
            loc['dispatch_request'],
            loc['payroll_detail'],
            '是',
            loc['external_payment'],
        ])
    return rows


def update_channels(wb, locations: list[dict[str, str]]) -> None:
    ws = wb['发薪渠道']
    clear_rows(ws)
    for idx, row in enumerate(channel_rows(locations), start=2):
        copy_row_style(ws, 1, idx)
        for col, value in enumerate(row, start=1):
            ws.cell(idx, col).value = value
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


def salary_col_map(ws) -> dict[str, int]:
    return {
        text(ws.cell(1, c).value): c
        for c in range(1, ws.max_column + 1)
        if text(ws.cell(1, c).value)
    }


def set_by_header(row: list, cols: dict[str, int], header: str, value) -> None:
    idx = cols.get(header)
    if idx:
        row[idx - 1] = value


def salary_sample_rows(ws, locations: list[dict[str, str]]) -> list[list]:
    cols = salary_col_map(ws)
    row_len = ws.max_column
    internal = next((loc for loc in locations if loc['source'] == '我司'), None)
    external = next((loc for loc in locations if loc['source'] == '对外'), internal)
    internal_name = (internal or {}).get('short_name') or (internal or {}).get('full_name') or '示例发薪地'
    external_name = (external or {}).get('short_name') or (external or {}).get('full_name') or internal_name
    chaimen_name = next((loc['short_name'] for loc in locations if '柴门' in (loc.get('short_name') or '')), internal_name)
    jiwu_name = next((loc['short_name'] for loc in locations if '安徽睿远' in (loc.get('short_name') or '') and '极物' in (loc.get('short_name') or '')), internal_name)

    samples = []
    base_data = [
        {
            'seq': 1,
            'code': 'UR0001',
            'name': '张三',
            'company_social': [612.96, 268.17, 26.82, 38.31, 12.26, 0],
            'personal_social': [306.48, 76.62, 11.49, 0],
            'housing_fund': [168, 168],
            'taxable': 10000,
            'tax': 500,
            'real': 9500,
            'id': '110101199001010011',
            'bank': '招商银行',
            'branch': '北京分行',
            'account': '6222000000000001',
            'phone': '13800000001',
            'location': internal_name,
            'remark': '透传模式：个税和实发均由客户提供',
        },
        {
            'seq': 2,
            'code': 'UR0002',
            'name': '李四',
            'company_social': [734.08, 346.39, 27.53, 0, 18.35, 34.41],
            'personal_social': [367.04, 91.76, 18.35, 0],
            'housing_fund': [117, 117],
            'taxable': 8000,
            'tax': '',
            'real': 7700,
            'id': '110101199002020022',
            'bank': '建设银行',
            'branch': '上海分行',
            'account': '6222000000000002',
            'phone': '13800000002',
            'location': external_name,
            'remark': '个税为空时系统按本月计税工资-实发合计补算',
        },
        {
            'seq': 3,
            'code': 'UR0003',
            'name': '王五',
            'company_social': [819.84, 512.4, 25.62, 25.62, 20.5, 0],
            'personal_social': [409.92, 102.48, 25.62, 22],
            'housing_fund': [162, 162],
            'taxable': 7000,
            'tax': 100,
            'real': '',
            'id': '110101199003030033',
            'bank': '工商银行',
            'branch': '广州分行',
            'account': '6222000000000003',
            'phone': '13800000003',
            'location': chaimen_name,
            'remark': '实发合计为空时系统按本月计税工资-个税补算',
        },
        {
            'seq': 4,
            'code': 'UR0004',
            'name': '赵六',
            'company_social': [612.96, 268.17, 26.82, 38.31, 12.26, 0],
            'personal_social': [306.48, 76.62, 11.49, 0],
            'housing_fund': [168, 168],
            'taxable': 9000,
            'tax': 300,
            'real': 8700,
            'id': '110101199004040044',
            'bank': '交通银行',
            'branch': '深圳分行',
            'account': '6222000000000004',
            'phone': '13800000004',
            'location': jiwu_name,
            'remark': '5.27主数据：发薪地简称可直接选择专用账户',
        },
    ]
    for item in base_data:
        row = [''] * row_len
        set_by_header(row, cols, '序号', item['seq'])
        set_by_header(row, cols, '员工工号', item['code'])
        set_by_header(row, cols, '报税姓名', item['name'])
        set_by_header(row, cols, '职位', '示例岗位')
        set_by_header(row, cols, '应发合计', item['taxable'])
        pension_co, medical_co, unemployment_co, maternity_co, injury_co, major_medical_co = item['company_social']
        pension_personal, medical_personal, unemployment_personal, major_medical_personal = item['personal_social']
        fund_co, fund_personal = item['housing_fund']
        company_social_total = round(sum(item['company_social']), 2)
        personal_social_total = round(sum(item['personal_social']), 2)
        social_total = round(company_social_total + personal_social_total, 2)
        fund_total = round(fund_co + fund_personal, 2)
        set_by_header(row, cols, '养老\n（公司）', pension_co)
        set_by_header(row, cols, '医疗\n（公司）', medical_co)
        set_by_header(row, cols, '失业\n（公司）', unemployment_co)
        set_by_header(row, cols, '生育\n（公司）', maternity_co)
        set_by_header(row, cols, '工伤\n（公司）', injury_co)
        set_by_header(row, cols, '重大医疗\n（公司）', major_medical_co)
        set_by_header(row, cols, '社保公司小计', company_social_total)
        set_by_header(row, cols, '养老\n（个人）', pension_personal)
        set_by_header(row, cols, '医疗\n（个人）', medical_personal)
        set_by_header(row, cols, '失业\n（个人）', unemployment_personal)
        set_by_header(row, cols, '重大医疗\n（个人）', major_medical_personal)
        set_by_header(row, cols, '社保个人小计', personal_social_total)
        set_by_header(row, cols, '社保合计\n（公司）', company_social_total)
        set_by_header(row, cols, '社保合计\n（个人）', personal_social_total)
        set_by_header(row, cols, '社保合计', social_total)
        set_by_header(row, cols, '公积金\n（公司）', fund_co)
        set_by_header(row, cols, '公积金\n（个人）', fund_personal)
        set_by_header(row, cols, '公积金合计\n（公司）', fund_co)
        set_by_header(row, cols, '公积金合计\n（个人）', fund_personal)
        set_by_header(row, cols, '公积金合计', fund_total)
        set_by_header(row, cols, '本月税前工资-计算个税列', item['taxable'])
        set_by_header(row, cols, '本月工资税前', item['taxable'])
        set_by_header(row, cols, '个税', item['tax'])
        set_by_header(row, cols, '实发合计', item['real'])
        set_by_header(row, cols, '报税身份证号', item['id'])
        set_by_header(row, cols, '实发1-开户银行', item['bank'])
        set_by_header(row, cols, '实发1-开户支行信息', item['branch'])
        set_by_header(row, cols, '实发1-银行账号', item['account'])
        set_by_header(row, cols, '报税手机号', item['phone'])
        set_by_header(row, cols, '父母津贴基数', 0)
        set_by_header(row, cols, '实发2-父母实发津贴', 0)
        set_by_header(row, cols, '实发1-员工本人', item['real'] if item['real'] != '' else '')
        set_by_header(row, cols, '发薪地', item['location'])
        set_by_header(row, cols, '备注', item['remark'])
        samples.append(row)
    return samples


def update_salary_sheet(wb, locations: list[dict[str, str]]) -> None:
    ws = wb['工资总表']
    original_headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    clear_rows(ws)
    for idx, row in enumerate(salary_sample_rows(ws, locations), start=2):
        copy_row_style(ws, 1, idx)
        for col, value in enumerate(row, start=1):
            ws.cell(idx, col).value = value
    current_headers = [ws.cell(1, c).value for c in range(1, ws.max_column + 1)]
    if current_headers != original_headers:
        raise RuntimeError('工资总表字段被改变，已停止生成')
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


def update_special_sheet(wb) -> None:
    ws = wb['专项']
    clear_rows(ws)
    rows = [
        ['张三', '110101199001010011', 1000, 2000, 0, 0, 0, 0, 3000],
        ['李四', '110101199002020022', 0, 0, 0, 1500, 0, 0, 1500],
    ]
    for idx, row in enumerate(rows, start=2):
        copy_row_style(ws, 1, idx)
        for col, value in enumerate(row, start=1):
            ws.cell(idx, col).value = value
    ws.freeze_panes = 'A2'


def update_reference_sheet(wb, locations: list[dict[str, str]]) -> None:
    if '发薪地参考' in wb.sheetnames:
        del wb['发薪地参考']
    ws = wb.create_sheet('发薪地参考')
    ws.append(['来源', '发薪地简称', '发薪地全称', '公司名称', '发薪方式', '账户性质', '适用性', '银行', '账号'])
    for loc in locations:
        ws.append([
            loc['source'], loc['short_name'], loc['full_name'],
            loc['company'], loc['pay_mode'], loc['account_type'],
            loc['applicability'], loc['bank'], loc['account'],
        ])
    style_reference_sheet(ws)
    ws.freeze_panes = 'A2'
    ws.auto_filter.ref = ws.dimensions


def add_location_validation(wb, locations: list[dict[str, str]]) -> None:
    if not locations:
        return
    ws = wb['工资总表']
    cols = salary_col_map(ws)
    loc_col = cols.get('发薪地')
    if not loc_col:
        return
    ref_count = len(locations) + 1
    dv = DataValidation(type='list', formula1=f"'发薪地参考'!$B$2:$B${ref_count}", allow_blank=False)
    ws.add_data_validation(dv)
    letter = get_column_letter(loc_col)
    dv.add(f'{letter}2:{letter}1000')


def build_template() -> Path:
    locations = read_locations()
    wb = load_workbook(SOURCE_TEMPLATE)
    update_client_info(wb)
    update_channels(wb, locations)
    update_salary_sheet(wb, locations)
    update_special_sheet(wb)
    update_reference_sheet(wb, locations)
    add_location_validation(wb, locations)
    for ws in wb.worksheets:
        ws.sheet_view.showGridLines = False
    OUTPUT.parent.mkdir(parents=True, exist_ok=True)
    wb.save(OUTPUT)
    return OUTPUT


if __name__ == '__main__':
    print(build_template())

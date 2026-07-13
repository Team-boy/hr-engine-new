"""Excel输出生成器 — 13个Sheet完整输出"""
from openpyxl import Workbook
from openpyxl.styles import Font, PatternFill, Alignment, Border, Side
from openpyxl.utils import get_column_letter

# Styles
BLUE = PatternFill('solid', fgColor='D6EAF8')
GREEN = PatternFill('solid', fgColor='D5F5E3')
YELLOW = PatternFill('solid', fgColor='FEF9E7')
ORANGE = PatternFill('solid', fgColor='FDEBD0')
RED_L = PatternFill('solid', fgColor='FADBD8')
GRAY_L = PatternFill('solid', fgColor='F2F3F4')
HDR_FILL = PatternFill('solid', fgColor='2C3E50')
HF = Font(name='Arial', bold=True, color='FFFFFF', size=10)
NF = Font(name='Arial', size=10)
BF = Font(name='Arial', bold=True, size=10)
TF = Font(name='Arial', bold=True, size=12)
MONEY = '#,##0.00'
BDR = Border(left=Side(style='thin', color='D5D8DC'), right=Side(style='thin', color='D5D8DC'),
             top=Side(style='thin', color='D5D8DC'), bottom=Side(style='thin', color='D5D8DC'))
CTR = Alignment(horizontal='center', vertical='center', wrap_text=True)

def _hdr(ws, row, n):
    for c in range(1, n+1):
        cl = ws.cell(row=row, column=c); cl.fill = HDR_FILL; cl.font = HF; cl.alignment = CTR; cl.border = BDR

def _srow(ws, row, n, fill=None):
    for c in range(1, n+1):
        cl = ws.cell(row=row, column=c); cl.font = NF; cl.border = BDR
        if fill: cl.fill = fill

def _mfmt(ws, row, cols):
    for c in cols: ws.cell(row=row, column=c).number_format = MONEY

def _wids(ws, w):
    for i, v in enumerate(w): ws.column_dimensions[get_column_letter(i+1)].width = v

def _rmb_upper(value):
    if not isinstance(value, (int, float)):
        return ''

    digits = '零壹贰叁肆伍陆柒捌玖'
    units = ['', '拾', '佰', '仟']
    big_units = ['', '万', '亿']

    amount = round(float(value) + 0.000001, 2)
    integer = int(amount)
    fraction = int(round((amount - integer) * 100))

    def section_to_cn(section):
        result = ''
        zero = False
        for i in range(4):
            number = section % 10
            if number == 0:
                zero = bool(result)
            else:
                if zero:
                    result = digits[0] + result
                    zero = False
                result = digits[number] + units[i] + result
            section //= 10
        return result

    if integer == 0:
        integer_text = digits[0]
    else:
        parts = []
        unit_index = 0
        need_zero = False
        while integer:
            section = integer % 10000
            if section:
                section_text = section_to_cn(section) + big_units[unit_index]
                if need_zero:
                    section_text = digits[0] + section_text
                parts.insert(0, section_text)
                need_zero = section < 1000
            else:
                need_zero = bool(parts)
            integer //= 10000
            unit_index += 1
        integer_text = ''.join(parts)

    jiao = fraction // 10
    fen = fraction % 10
    if fraction == 0:
        fraction_text = '整'
    elif jiao == 0:
        fraction_text = f'零{digits[fen]}分'
    elif fen == 0:
        fraction_text = f'{digits[jiao]}角整'
    else:
        fraction_text = f'{digits[jiao]}角{digits[fen]}分'

    return f'人民币（大写）：{integer_text}元{fraction_text}'

def _internal_form_meta(title, ym, client):
    if title.startswith('⑦'):
        return '内部付款单', f'PAY-{ym}', f'{client} -> 创城', '付款确认'
    if title.startswith('⑧'):
        return '内部开票单', f'INV-{ym}', f'创城 -> {client}', '开票确认'
    if title.startswith('⑨'):
        return '内部发放单', f'PAYROLL-{ym}', '创城 -> 员工', '发放确认'
    return title[1:] if title[:1] in '⑦⑧⑨' else title, f'DOC-{ym}', '', '待确认'

def _beautify_internal_form(ws, title, ym, tab_color='8E44AD', client='金榕汽车'):
    ws.sheet_properties.tabColor = tab_color
    ws.sheet_view.showGridLines = False
    ws.sheet_view.zoomScale = 105
    ws.freeze_panes = 'A9'

    raw_start = 10 if ws.cell(row=9, column=1).value == '项目' else 4
    raw_rows = []
    for row in ws.iter_rows(min_row=raw_start, max_row=ws.max_row, max_col=3, values_only=True):
        label, amount, note = row
        if label is None and amount is None and note is None:
            continue
        raw_rows.append([label, amount, note])

    if not raw_rows and ws.max_row >= 4:
        raw_rows.append([ws.cell(row=4, column=1).value, ws.cell(row=4, column=2).value, ws.cell(row=4, column=3).value])

    amount_row = next((r for r in raw_rows if isinstance(r[1], (int, float))), None)
    amount_label = amount_row[0] if amount_row else '金额'
    amount_value = amount_row[1] if amount_row else None
    amount_note = amount_row[2] if amount_row else ''

    doc_title, doc_no, flow, confirm_type = _internal_form_meta(title, ym, client)
    status = '待确认'

    for merged_range in list(ws.merged_cells.ranges):
        ws.unmerge_cells(str(merged_range))
    ws.delete_rows(1, ws.max_row)

    green = PatternFill('solid', fgColor='2E7D32')
    green_l = PatternFill('solid', fgColor='E2F0D9')
    blue_l = PatternFill('solid', fgColor='F4F7FA')
    note_fill = PatternFill('solid', fgColor='F7FAFC')
    line = Border(left=Side(style='thin', color='D8E2EE'), right=Side(style='thin', color='D8E2EE'),
                  top=Side(style='thin', color='D8E2EE'), bottom=Side(style='thin', color='D8E2EE'))
    strong_line = Border(left=Side(style='medium', color='A7B6C7'), right=Side(style='medium', color='A7B6C7'),
                         top=Side(style='medium', color='A7B6C7'), bottom=Side(style='medium', color='A7B6C7'))
    title_font = Font(name='Microsoft YaHei', bold=True, color='FFFFFF', size=20)
    label_font = Font(name='Microsoft YaHei', bold=True, color='2E7D32', size=10)
    text_font = Font(name='Microsoft YaHei', size=10, color='1F2937')
    sub_font = Font(name='Microsoft YaHei', size=10, color='48607A')
    amount_font = Font(name='Microsoft YaHei', bold=True, color='2E7D32', size=18)
    header_font = Font(name='Microsoft YaHei', bold=True, color='FFFFFF', size=10)

    _wids(ws, [12, 16, 18, 18, 16, 16, 16, 18])
    for row, height in {1: 8, 2: 34, 3: 24, 4: 12, 5: 26, 6: 30, 7: 24, 8: 14, 9: 28, 10: 24,
                        11: 24, 12: 24, 13: 24, 14: 18, 15: 22, 16: 24, 17: 30, 18: 30, 19: 30,
                        20: 30, 21: 14, 22: 20, 23: 26, 24: 26}.items():
        ws.row_dimensions[row].height = height

    ws.merge_cells('A2:H2')
    ws['A2'] = doc_title
    ws['A2'].fill = green
    ws['A2'].font = title_font
    ws['A2'].alignment = CTR

    ws.merge_cells('A3:H3')
    ws['A3'] = f'月份:{ym}    单据编号:{doc_no}    流向:{flow}'
    ws['A3'].fill = blue_l
    ws['A3'].font = sub_font
    ws['A3'].alignment = CTR

    meta = [('客户名称', client), ('业务月份', ym), ('单据类型', doc_title), ('状态', status)]
    col = 1
    for label, value in meta:
        ws.cell(row=5, column=col, value=label)
        ws.cell(row=5, column=col + 1, value=value)
        ws.cell(row=5, column=col).fill = green_l
        ws.cell(row=5, column=col).font = label_font
        ws.cell(row=5, column=col + 1).font = text_font
        ws.cell(row=5, column=col).alignment = CTR
        ws.cell(row=5, column=col + 1).alignment = CTR
        col += 2

    ws.merge_cells('A6:B7')
    ws['A6'] = f'本次{amount_label}'
    ws['A6'].fill = green_l
    ws['A6'].font = Font(name='Microsoft YaHei', bold=True, color='2E7D32', size=13)
    ws['A6'].alignment = CTR
    ws.merge_cells('C6:H6')
    ws['C6'] = amount_value
    ws['C6'].number_format = MONEY
    ws['C6'].fill = PatternFill('solid', fgColor='FFFFFF')
    ws['C6'].font = amount_font
    ws['C6'].alignment = CTR
    ws.merge_cells('C7:H7')
    ws['C7'] = _rmb_upper(amount_value)
    ws['C7'].fill = PatternFill('solid', fgColor='FFFFFF')
    ws['C7'].font = sub_font
    ws['C7'].alignment = CTR

    header_ranges = [('A9', '项目'), ('B9', '金额（元）'), ('C9:D9', '说明'), ('E9', '业务流向'), ('F9', '确认'), ('G9:H9', '备注')]
    for range_ref, value in header_ranges:
        ws.merge_cells(range_ref) if ':' in range_ref else None
        cell = ws[range_ref.split(':')[0]]
        cell.value = value
        cell.fill = green
        cell.font = header_font
        cell.alignment = CTR

    table_rows = raw_rows[:4]
    while len(table_rows) < 4:
        table_rows.append(['', '', ''])
    for offset, (label, value, note) in enumerate(table_rows, start=10):
        ws.cell(row=offset, column=1, value=label)
        ws.cell(row=offset, column=2, value=value if isinstance(value, (int, float)) else '')
        ws.merge_cells(start_row=offset, start_column=3, end_row=offset, end_column=4)
        ws.cell(row=offset, column=3, value=note if note not in (None, '') else (value if not isinstance(value, (int, float)) else ''))
        ws.cell(row=offset, column=5, value=flow if offset == 10 else confirm_type)
        ws.cell(row=offset, column=6, value='')
        ws.merge_cells(start_row=offset, start_column=7, end_row=offset, end_column=8)
        ws.cell(row=offset, column=2).number_format = MONEY

    ws.merge_cells('A16:H16')
    ws['A16'] = '审批签字'
    ws['A16'].fill = blue_l
    ws['A16'].font = Font(name='Microsoft YaHei', bold=True, color='24364B', size=11)
    ws['A16'].alignment = Alignment(horizontal='left', vertical='center')

    for range_ref, value in [('A17:B17', '制单人'), ('C17:D17', '复核人'), ('E17:F17', '审批人'), ('G17:H17', '日期')]:
        ws.merge_cells(range_ref)
        cell = ws[range_ref.split(':')[0]]
        cell.value = value
        cell.fill = green_l
        cell.font = label_font
        cell.alignment = CTR
    for range_ref in ['A18:B20', 'C18:D20', 'E18:F20', 'G18:H20']:
        ws.merge_cells(range_ref)

    ws.merge_cells('A22:H24')
    ws['A22'] = '备注：本单用于内部付款、开票或发放流转确认；金额以系统计算结果为准，签字后进入后续执行流程。'
    ws['A22'].fill = note_fill
    ws['A22'].font = sub_font
    ws['A22'].alignment = Alignment(horizontal='left', vertical='center', wrap_text=True)

    for row in ws.iter_rows(min_row=2, max_row=24, min_col=1, max_col=8):
        for cell in row:
            cell.border = line
    for row in range(6, 8):
        for col in range(1, 9):
            ws.cell(row=row, column=col).border = strong_line
    for row in range(18, 21):
        for col in range(1, 9):
            ws.cell(row=row, column=col).border = strong_line
            ws.cell(row=row, column=col).fill = PatternFill('solid', fgColor='FFFFFF')
    for row in range(10, 14):
        for col in range(1, 9):
            ws.cell(row=row, column=col).font = text_font
            ws.cell(row=row, column=col).alignment = CTR if col in [1, 2, 5, 6] else Alignment(horizontal='left', vertical='center', wrap_text=True)
            ws.cell(row=row, column=col).fill = PatternFill('solid', fgColor='FFFFFF' if row % 2 == 0 else 'F7FAFC')

    ws.print_area = 'A1:H24'
    ws.page_setup.orientation = 'portrait'
    ws.page_setup.fitToWidth = 1
    ws.page_setup.fitToHeight = 1
    ws.sheet_properties.pageSetUpPr.fitToPage = True
    ws.page_margins.left = 0.3
    ws.page_margins.right = 0.3
    ws.page_margins.top = 0.5
    ws.page_margins.bottom = 0.5

def _notice(wb, title, tc, items, recv, recv_acct, recv_bank, client, ym, note=''):
    ws = wb.create_sheet(title); ws.sheet_properties.tabColor = tc
    ws.column_dimensions['A'].width = 22; ws.column_dimensions['B'].width = 20; ws.column_dimensions['C'].width = 35
    ws.cell(row=1, column=1, value='付款通知书').font = TF
    ws.cell(row=2, column=1, value=f'客户: {client}')
    ws.cell(row=3, column=1, value=f'月份: {ym}')
    ws.append([]); ws.append(['项目', '金额（元）', '说明']); _hdr(ws, 5, 3)
    R = 6
    for k, v, d in items:
        ws.cell(row=R, column=1, value=k); ws.cell(row=R, column=2, value=v).number_format = MONEY
        ws.cell(row=R, column=3, value=d); _srow(ws, R, 3, YELLOW if '合计' in k else None)
        if '合计' in k: ws.cell(row=R, column=1).font = BF; ws.cell(row=R, column=2).font = BF
        R += 1
    R += 1; ws.cell(row=R, column=1, value='收款信息:').font = BF
    for label, val in [('户名', recv), ('账号', recv_acct), ('开户行', recv_bank)]:
        R += 1; ws.cell(row=R, column=1, value=label); ws.cell(row=R, column=2, value=val)
    if note: R += 2; ws.cell(row=R, column=1, value=note).font = Font(name='Arial', size=9, italic=True, color='7F8C8D')


def _tax_table_sheet(wb, tax_table: dict, year_month: str):
    ws = wb.create_sheet('个税表'); ws.sheet_properties.tabColor = 'C0392B'
    months = tax_table.get('months') or []
    rows = tax_table.get('rows') or {}
    order = tax_table.get('order') or []

    headers = ['序号', '姓名', '身份证']
    for mk in months:
        yy = mk[2:4]
        mm = mk[4:6]
        headers.extend([f'{yy}.{mm}应税', f'{yy}.{mm}个税'])
    headers.extend(['计数', '累计应纳税所得额（未扣除专项）', '累计已缴纳个税', '累计专项', '累计应纳税所得额', '累计应缴个税', '当月个税', '', ''])
    ws.append(headers)
    _hdr(ws, 1, len(headers))

    taxable_cols = [get_column_letter(4 + 2 * i) for i in range(len(months))]
    tax_cols = [get_column_letter(5 + 2 * i) for i in range(len(months))]
    calc_start_col = 4 + 2 * len(months)
    count_col = get_column_letter(calc_start_col)
    cum_income_before_col = get_column_letter(calc_start_col + 1)
    cum_paid_col = get_column_letter(calc_start_col + 2)
    cum_special_col = get_column_letter(calc_start_col + 3)
    cum_income_col = get_column_letter(calc_start_col + 4)
    cum_tax_due_col = get_column_letter(calc_start_col + 5)
    month_tax_col = get_column_letter(calc_start_col + 6)
    aux1_col = get_column_letter(calc_start_col + 7)
    aux2_col = get_column_letter(calc_start_col + 8)
    ym_tax_col = None
    if year_month in months:
        ym_tax_col = get_column_letter(5 + 2 * months.index(year_month))

    for idx, name in enumerate(order, start=1):
        row = rows.get(name) or {}
        id_number = row.get('id_number', '')
        taxable_map = row.get('taxable') or {}
        tax_map = row.get('tax') or {}
        cum_special = row.get('cum_special', 0) or 0

        values = [idx, name, id_number]
        for mk in months:
            values.append(taxable_map.get(mk))
            values.append(tax_map.get(mk))
        values.extend([None, None, None, cum_special, None, None, None, None, None])
        ws.append(values)

        R = ws.max_row
        cum_income_col_letter = cum_income_col
        ws[f'{count_col}{R}'].value = f"=COUNT({','.join([f'{c}{R}' for c in taxable_cols])})"
        ws[f'{cum_income_before_col}{R}'].value = f"={' + '.join([f'{c}{R}' for c in taxable_cols])}-{count_col}{R}*5000"
        ws[f'{cum_paid_col}{R}'].value = f"={' + '.join([f'{c}{R}' for c in tax_cols])}"
        ws[f'{cum_income_col}{R}'].value = f"={cum_income_before_col}{R}-{cum_special_col}{R}"
        ws[f'{cum_tax_due_col}{R}'].value = f"=ROUND(MAX({cum_income_col_letter}{R}*0.01*{{3,10,20,25,30,35,45}}-{{0,2520,16920,31920,52920,85920,181920}},0),2)"
        if ym_tax_col:
            ws[f'{month_tax_col}{R}'].value = f"={ym_tax_col}{R}"
        else:
            ws[f'{month_tax_col}{R}'].value = f"=ROUND({cum_tax_due_col}{R}-{cum_paid_col}{R},2)"
        ws[f'{aux1_col}{R}'].value = f"={' + '.join([f'{c}{R}' for c in taxable_cols])}"
        ws[f'{aux2_col}{R}'].value = f"={cum_paid_col}{R}-{cum_tax_due_col}{R}"

        _srow(ws, R, len(headers))
        _mfmt(ws, R, list(range(4, 4 + 2 * len(months))) + list(range(calc_start_col + 1, calc_start_col + 9)))

    widths = [5, 10, 22]
    for _ in months:
        widths.extend([10, 10])
    widths.extend([6, 22, 14, 10, 16, 14, 12, 8, 8])
    _wids(ws, widths)


def generate_output(data: dict, output_path: str):
    """从pipeline结果生成完整Excel"""
    results = data['results']; emps = data['employees']; cfg = data['config']
    fee = data['fee_data']; totals = data['totals']
    YM = data['year_month']; N = totals['employee_count']
    RECV = cfg.get('收款主体', ''); RECV_A = cfg.get('收款账号', ''); RECV_B = cfg.get('收款开户行', '')
    SEND = cfg.get('发放主体', ''); CLIENT = cfg.get('客户全称', '')
    n1 = fee['notices']['wage']; n2 = fee['notices']['social']; n3 = fee['notices']['wuxian']
    internal = fee['internal']

    wb = Workbook()
    tax_table = data.get('tax_table') or {}
    tt_months = tax_table.get('months') or []
    tt_idx = tt_months.index(YM) if YM in tt_months else None
    if tt_idx is not None:
        tt_taxable_col = get_column_letter(4 + 2 * tt_idx)
        tt_tax_col = get_column_letter(5 + 2 * tt_idx)
        tt_calc_start = 4 + 2 * len(tt_months)
        tt_count_col = get_column_letter(tt_calc_start)
        tt_cum_paid_col = get_column_letter(tt_calc_start + 2)
        tt_cum_special_col = get_column_letter(tt_calc_start + 3)
        tt_cum_income_col = get_column_letter(tt_calc_start + 4)
        tt_cum_tax_due_col = get_column_letter(tt_calc_start + 5)
        tt_month_tax_col = get_column_letter(tt_calc_start + 6)
        tt_aux_sum_taxable_col = get_column_letter(tt_calc_start + 7)
    else:
        tt_taxable_col = tt_tax_col = None
        tt_count_col = tt_cum_paid_col = None
        tt_cum_special_col = tt_cum_income_col = None
        tt_cum_tax_due_col = tt_month_tax_col = tt_aux_sum_taxable_col = None

    # ── 使用说明 ──
    ws = wb.active; ws.title = '使用说明'; ws.sheet_properties.tabColor = '95A5A6'
    for l in [('',''), ('', f'{CLIENT} {YM} 完整工资处理结果'), ('',''),
              ('', f'员工{N}人 | 应税¥{totals["total_taxable"]:,.2f} | 个税¥{totals["total_actual_tax"]:,.2f} | 通知合计¥{fee["grand_total"]:,.2f}'),
              ('', ''),
              ('', '说明：若仅因累计基础减除(5000/月)导致累计应缴小于累计已缴，当月个税按0处理，不做回退；仅专项扣除变化时允许负数回退。'),
              ('',''), ('', 'Sheet: ①②③付款通知 | ④社保明细 | ⑤个税明细 | 个税表 | ⑥工资明细 | ⑦⑧⑨三联单 | ⑩档案 | ⑪配置 | ⑫调整')]:
        ws.append(l)
    ws.column_dimensions['B'].width = 80

    # ── ① 工资付款通知 ──
    _notice(wb, '①工资付款通知', '2980B9', [
        ('工资', n1['salary'], f'{N}人应税工资合计'),
        ('管理费', n1['mgmt_fee'], f'五险{n1["mgmt_count"]}人×{n1["mgmt_unit"]}元'),
        ('税费(6%)', n1['tax_fee'], '(工资+管理费)×6%'),
        ('══ 合计 ══', n1['total'], ''),
    ], RECV, RECV_A, RECV_B, CLIENT, YM)

    # ── ② 社保付款通知 ──
    _notice(wb, '②社保付款通知', 'E67E22', [
        ('服务费-单工伤', n2['gongshang_fee'], f'{n2["gongshang_count"]}人×300元'),
        ('服务费-商保(退休)', n2['shangbao_fee'], f'{n2["shangbao_count"]}人×110元'),
        ('服务费-不缴纳', 0, f'{n2["zero_count"]}人×0元'),
        ('服务费小计', n2['service_fee'], ''),
        ('税费(6%)', n2['tax_fee'], '服务费×6%'),
        ('══ 合计 ══', n2['total'], ''),
    ], RECV, RECV_A, RECV_B, CLIENT, YM, note='注：如有15-25号增减员冲销，需手工调整')

    # ── ③ 五险付款通知 ──
    _notice(wb, '③五险付款通知', '27AE60', [
        ('五险服务费', n3['service_fee'], f'{n3["count"]}人×85元'),
        ('税费(6%)', n3['tax_fee'], '服务费×6%'),
        ('══ 合计 ══', n3['total'], ''),
    ], RECV, RECV_A, RECV_B, CLIENT, YM)

    # ── ④ 社保服务费明细 ──
    ws4 = wb.create_sheet('④社保服务费明细'); ws4.sheet_properties.tabColor = 'F39C12'
    ws4.append(['序号','姓名','身份证号码','性别','年龄','社保类型','分类','服务费(元/月)','退休']); _hdr(ws4, 1, 9)
    for i, sd in enumerate(fee['details']):
        R = ws4.max_row + 1
        ws4.append([i+1, sd['name'], next((r['id_number'] for r in results if r['name']==sd['name']), ''),
                     sd['gender'], sd['age'], sd['ss_type'], sd['category'], sd['fee'], '是' if sd['retired'] else '否'])
        fl = ORANGE if sd['category']=='商保' else (GRAY_L if sd['fee']==0 else None)
        _srow(ws4, R, 9, fl)
    _wids(ws4, [5,8,20,5,5,14,8,12,5])

    # ── ⑤ 个税计算明细 ──
    ws5 = wb.create_sheet('⑤个税计算明细'); ws5.sheet_properties.tabColor = 'E74C3C'
    ws5.append(['序号','姓名','身份证号码','当月应税\n工资(A)','计税\n月数','上月累计\n应税','累计应税\n工资(B)',
        '累计基本\n减除(C)','月专项\n扣除额','累计专项\n扣除(D)','累计应纳税\n所得额(E)','适用\n税率','速算\n扣除数',
        '累计应缴\n个税(F)','累计已缴\n个税(G)','当月个税\n=F-G','备注/调整原因']); _hdr(ws5, 1, 17)
    for r in results:
        R = ws5.max_row + 1
        ws5.append([r['seq'], r['name'], r['id_number'], r['taxable'], r['month_num'], r['prev_cum_taxable'],
            None, None, r['monthly_ded'], None, None, r['rate_str'], r['quick_ded'], None, r['cum_paid'], None,
            r.get('export_note', '')])
        if tt_idx is not None:
            ws5.cell(row=R, column=4).value = f"=个税表!{tt_taxable_col}{R}"
            ws5.cell(row=R, column=5).value = f"=个税表!{tt_count_col}{R}"
            ws5.cell(row=R, column=6).value = f"=个税表!{tt_aux_sum_taxable_col}{R}-个税表!{tt_taxable_col}{R}"
            ws5.cell(row=R, column=9).value = f"=IFERROR(VLOOKUP(B{R},'⑩员工档案'!B:K,10,FALSE),0)"
            ws5.cell(row=R, column=7).value = f"=个税表!{tt_aux_sum_taxable_col}{R}"
            ws5.cell(row=R, column=8).value = f"=5000*E{R}"
            ws5.cell(row=R, column=10).value = f"=个税表!{tt_cum_special_col}{R}"
            ws5.cell(row=R, column=11).value = f"=个税表!{tt_cum_income_col}{R}"
            ws5.cell(row=R, column=14).value = f"=个税表!{tt_cum_tax_due_col}{R}"
            ws5.cell(row=R, column=15).value = f"=个税表!{tt_cum_paid_col}{R}-个税表!{tt_tax_col}{R}"
            ws5.cell(row=R, column=16).value = f"=个税表!{tt_month_tax_col}{R}"
        else:
            ws5.cell(row=R, column=7).value = f'=F{R}+D{R}'
            ws5.cell(row=R, column=8).value = f'=5000*E{R}'
            ws5.cell(row=R, column=10).value = f'=I{R}*E{R}'
            ws5.cell(row=R, column=11).value = f'=MAX(G{R}-H{R}-J{R},0)'
        if tt_idx is None:
            ws5.cell(row=R, column=14).value = (
                f'=IF(K{R}<=0,0,IF(K{R}<=36000,K{R}*0.03,IF(K{R}<=144000,K{R}*0.1-2520,'
                f'IF(K{R}<=300000,K{R}*0.2-16920,IF(K{R}<=420000,K{R}*0.25-31920,'
                f'IF(K{R}<=660000,K{R}*0.3-52920,IF(K{R}<=960000,K{R}*0.35-85920,K{R}*0.45-181920)))))))')
        ws5.cell(row=R, column=14).fill = YELLOW
        if tt_idx is None:
            ws5.cell(row=R, column=16).value = f'=ROUND(N{R}-O{R},2)'
        ws5.cell(row=R, column=16).fill = YELLOW
        _srow(ws5, R, 17)
        ws5.cell(row=R, column=4).fill = BLUE; ws5.cell(row=R, column=6).fill = ORANGE
        ws5.cell(row=R, column=9).fill = GREEN; ws5.cell(row=R, column=15).fill = ORANGE
        if r.get('tax_treatment_note'):
            ws5.cell(row=R, column=16).fill = RED_L
            ws5.cell(row=R, column=17).fill = RED_L
        _mfmt(ws5, R, [4,6,7,8,9,10,11,13,14,15,16])
    TR = ws5.max_row+1; ws5.cell(row=TR, column=2, value='合计').font = BF
    ws5.cell(row=TR, column=4, value=f'=SUM(D2:D{TR-1})').number_format = MONEY; ws5.cell(row=TR, column=4).font = BF
    ws5.cell(row=TR, column=16, value=f'=SUM(P2:P{TR-1})').number_format = MONEY; ws5.cell(row=TR, column=16).font = BF
    _wids(ws5, [5,8,20,12,5,12,12,10,10,10,14,5,8,12,12,10,40])

    if tax_table:
        _tax_table_sheet(wb, tax_table, YM)

    # ── ⑥ 工资明细(输出) ──
    ws6 = wb.create_sheet('⑥工资明细(输出)'); ws6.sheet_properties.tabColor = 'F39C12'
    ws6.append(['序号','姓名','身份证号码','银行卡号','开户行','手机','应发工资','应税工资','个税','实发工资','备注/调整原因']); _hdr(ws6, 1, 11)
    for r in results:
        R = ws6.max_row + 1
        ws6.append([r['seq'], r['name'], r['id_number'], r['bank_card'], r['bank'], r['phone'],
                     r['pretax'], r['taxable'], r['actual_tax'], None, r.get('export_note', '')])
        if tt_idx is not None:
            ws6.cell(row=R, column=8).value = f"=个税表!{tt_taxable_col}{R}"
            ws6.cell(row=R, column=9).value = f"=个税表!{tt_month_tax_col}{R}"
        ws6.cell(row=R, column=10).value = f'=ROUND(H{R}-I{R},2)'; ws6.cell(row=R, column=10).fill = YELLOW
        _srow(ws6, R, 11)
        for c in [2,7,8]: ws6.cell(row=R, column=c).fill = BLUE
        for c in [3,4,5,6]: ws6.cell(row=R, column=c).fill = GREEN
        for c in [9,10]: ws6.cell(row=R, column=c).fill = YELLOW
        if r['has_adjustment'] or r.get('tax_treatment_note'):
            ws6.cell(row=R, column=9).fill = RED_L
            ws6.cell(row=R, column=11).fill = RED_L
        _mfmt(ws6, R, [7,8,9,10])
    TR = ws6.max_row+1; ws6.cell(row=TR, column=2, value='合计').font = BF
    for ci, cl in [(7,'G'),(8,'H'),(9,'I'),(10,'J')]:
        ws6.cell(row=TR, column=ci, value=f'=SUM({cl}2:{cl}{TR-1})'); ws6.cell(row=TR, column=ci).number_format = MONEY; ws6.cell(row=TR, column=ci).font = BF
    _wids(ws6, [5,8,20,22,10,14,12,12,10,12,40])

    # ── ⑦⑧⑨ 内部三联单 ──
    for title, tab_color, rows in [
        ('⑦内部付款单', '1F77B4', [('转账金额', internal['transfer'], '实发工资合计'), ('付款方', '', RECV), ('收款方', '', SEND)]),
        ('⑧内部开票单', 'ED7D31', [('开票金额', internal['invoice'], '实发×1.06'), ('开票方', '', SEND), ('收票方', '', RECV)]),
        ('⑨内部发放单', '70AD47', [('发放金额', internal['payout'], f'{N}人实发合计'), ('发放方', '', SEND)])]:
        ws = wb.create_sheet(title)
        ws.column_dimensions['A'].width = 15; ws.column_dimensions['B'].width = 20; ws.column_dimensions['C'].width = 45
        ws.cell(row=1, column=1, value=title[1:]).font = TF; ws.cell(row=2, column=1, value=f'月份: {YM}')
        for i, (k, v, d) in enumerate(rows):
            R = 4+i; ws.cell(row=R, column=1, value=k).font = BF
            if isinstance(v, (int, float)) and v: ws.cell(row=R, column=2, value=v).number_format = MONEY
            ws.cell(row=R, column=3, value=d)
        _beautify_internal_form(ws, title, YM, tab_color, CLIENT or '金榕汽车')

    # ── ⑩ 员工档案 ──
    ws10 = wb.create_sheet('⑩员工档案'); ws10.sheet_properties.tabColor = '27AE60'
    ws10.append(['序号','姓名','身份证号码','性别','年龄','手机','银行卡号','开户行','社保类型','状态','专项合计(月)']); _hdr(ws10, 1, 11)
    for e in emps:
        R = ws10.max_row+1
        ws10.append([e['seq'], e['name'], e['id_number'], e.get('gender',''), e.get('age',0),
                      e['phone'], e['bank_card'], e['bank'], e['ss_type'], e['status'], e['ded_total'] or 0])
        _srow(ws10, R, 11, GREEN)
    _wids(ws10, [5,8,20,4,4,14,22,10,14,6,10])

    # ── ⑪ 客户配置 ──
    ws11 = wb.create_sheet('⑪客户配置'); ws11.sheet_properties.tabColor = 'E67E22'
    ws11.append(['配置项','值']); _hdr(ws11, 1, 2)
    for k, v in cfg.items(): R = ws11.max_row+1; ws11.append([k, v]); _srow(ws11, R, 2, ORANGE)
    _wids(ws11, [20, 45])

    # ── ⑫ 调整记录 ──
    ws12 = wb.create_sheet('⑫调整记录'); ws12.sheet_properties.tabColor = 'C0392B'
    ws12.append(['月份','姓名','类型','系统个税','实际执行','差异','原因']); _hdr(ws12, 1, 7)
    for r in results:
        if not (r['has_adjustment'] or r.get('tax_treatment_note')):
            continue
        change_type = '手工调整' if r['has_adjustment'] else '规则处理'
        reason = r['adj_reason'] if r['has_adjustment'] else r.get('tax_treatment_note', '')
        R = ws12.max_row+1; ws12.append([YM, r['name'], change_type, r['system_tax'], r['actual_tax'], None, reason])
        ws12.cell(row=R, column=6).value = f'=E{R}-D{R}'; _srow(ws12, R, 7); _mfmt(ws12, R, [4,5,6])
        if change_type == '规则处理':
            ws12.cell(row=R, column=3).fill = YELLOW
            ws12.cell(row=R, column=7).fill = YELLOW
    _wids(ws12, [8,8,10,10,10,8,60])

    wb.save(output_path)
    return output_path

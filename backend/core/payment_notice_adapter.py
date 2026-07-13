"""
付款通知单Excel适配器
支持读取付款通知单格式的Excel文件，转换为程序可用的格式
"""
try:
    from .workbook_loader import open_workbook
except ImportError:
    from workbook_loader import open_workbook


def _norm(v) -> str:
    """规范化值"""
    if v is None:
        return ''
    return str(v).replace('\u3000', ' ').strip()


def read_payment_notice_excel(path: str) -> dict:
    """读取付款通知单格式的Excel文件
    
    Args:
        path: Excel文件路径
        
    Returns:
        结构化数据字典，与read_workbook()返回的格式兼容
    """
    wb = open_workbook(path, read_only=True, data_only=True)
    
    try:
        result = {
            'employees': [],
            'salaries': [],
            'config': {},
            'manual_taxes': {},
            'adjustments': {},
        }
        
        # 1. 同时兼容【原表】和【工资明细】。
        #    有些发薪文件同时包含两张表：原表是完整导入清单，工资明细只是付款单明细。
        salary_detail_emps, salary_detail_sals = [], []
        orig_sals = []
        if '工资明细' in wb.sheetnames:
            salary_detail_emps, salary_detail_sals = _read_salary_detail_sheet(wb['工资明细'])
        if '原表' in wb.sheetnames:
            orig_sals = _read_orig_sheet(wb['原表'])

        if orig_sals and len(orig_sals) > len(salary_detail_sals):
            result['salaries'] = orig_sals
            result['employees'] = []
        else:
            result['employees'] = salary_detail_emps
            result['salaries'] = salary_detail_sals or orig_sals
        
        # 2. 如果同一 Excel 里还带了【①员工档案】Sheet，把其中的专项扣除合并到员工列表，
        #    并打上 _from_profile 标签，便于调用方识别"档案来源"，允许 0 作为真实值覆盖 DB。
        if '①员工档案' in wb.sheetnames:
            _merge_profile_deductions(result['employees'], wb['①员工档案'])

        # 3. 从【累计个税】Sheet获取配置信息
        if '累计个税' in wb.sheetnames:
            result['config'] = _read_cum_tax_sheet(wb['累计个税'])
            
        return result
    finally:
        wb.close()


def _read_orig_sheet(ws) -> list:
    """读取【原表】Sheet，提取工资数据
    
    按表头动态识别列，优先读取“当月应发/应发工资”和“应税工资”。
    如果没有应发列，则用应税工资作为应发；如果没有应税列，则用应发作为应税。
    """
    sals = []

    header_row_idx = None
    col_map = {}
    exact_map = {
        '序号': 'seq',
        '姓名': 'name',
        '员工姓名': 'name',
        '员工姓名（必填）': 'name',
        '当月应发': 'pretax',
        '应发工资': 'pretax',
        '税前应发': 'pretax',
        '应税工资': 'taxable',
        '工资小计': 'taxable',
        '当月应税': 'taxable',
    }

    for idx, row in enumerate(ws.iter_rows(min_row=1, max_row=10), start=1):
        for cell in row:
            val = _norm(cell.value).replace(' ', '')
            if not val:
                continue
            if val in exact_map:
                col_map[exact_map[val]] = cell.column - 1
            elif '姓名' in val and 'name' not in col_map:
                col_map['name'] = cell.column - 1
            elif '当月应发' in val or ('应发' in val and 'pretax' not in col_map):
                col_map['pretax'] = cell.column - 1
            elif '应税' in val and 'taxable' not in col_map:
                col_map['taxable'] = cell.column - 1
        if 'name' in col_map and ('pretax' in col_map or 'taxable' in col_map):
            header_row_idx = idx
            break

    if header_row_idx is None:
        return sals

    for row in ws.iter_rows(min_row=header_row_idx + 1, values_only=True):
        name_idx = col_map.get('name', 1)
        name = _norm(row[name_idx]) if len(row) > name_idx else ''
        if not name:
            continue

        pretax = 0.0
        taxable = 0.0
        if 'pretax' in col_map and len(row) > col_map['pretax']:
            pretax = _safe_float(row[col_map['pretax']])
        if 'taxable' in col_map and len(row) > col_map['taxable']:
            taxable = _safe_float(row[col_map['taxable']])
        if pretax == 0 and taxable:
            pretax = taxable
        if taxable == 0 and pretax:
            taxable = pretax

        sals.append({
            'seq': row[col_map['seq']] if 'seq' in col_map and len(row) > col_map['seq'] else '',
            'name': name,
            'pretax': pretax,
            'taxable': taxable,
        })
    
    return sals


def _safe_float(val):
    """安全转换为浮点数"""
    if val is None:
        return 0.0
    try:
        return float(str(val).strip().replace(',', ''))
    except (ValueError, TypeError):
        return 0.0


def _read_salary_detail_sheet(ws) -> tuple:
    """读取【工资明细】Sheet，提取员工信息和工资数据
    
    支持多种格式：
    1. 旧格式：H列=应发工资, I列=应税工资, J列=个税, K列=实发工资
    2. 新格式：Y列=当月应发, X列=税前应发, Z列=个税, AA列=当月实发
    
    Returns:
        (employees, salaries) 元组
    """
    emps = []
    sals = []
    
    # 1. 动态检测列位置（精确匹配优先）
    col_map = {}
    exact_map = {
        '当月应发': 'pretax', '应发工资': 'pretax', '税前应发': 'pretax', '税前工资': 'pretax',
        '应税工资': 'taxable', '当月应税': 'taxable',
        '个税': 'tax', '当月个税': 'tax',
        '当月实发': 'real_pay', '实发工资': 'real_pay',
        '姓名': 'name', '员工姓名': 'name',
        '身份证号码': 'id_number', '身份证': 'id_number',
        '银行卡卡号': 'bank_card', '卡号': 'bank_card',
        '开户行': 'bank', '手机号': 'phone', '手机': 'phone',
        '序号': 'seq', '社保情况': 'ss_type',
    }

    header_row_idx = 1
    for row_idx, header_row in enumerate(ws.iter_rows(min_row=1, max_row=min(ws.max_row, 10)), start=1):
        current_map = {}
        for cell in header_row:
            if cell.value:
                val = str(cell.value).strip().replace(' ', '')
                if val in exact_map:
                    current_map[exact_map[val]] = cell.column - 1
                elif '姓名' in val and 'name' not in current_map:
                    current_map['name'] = cell.column - 1
                elif ('应发' in val or '税前工资' in val) and 'pretax' not in current_map:
                    current_map['pretax'] = cell.column - 1
                elif '应税' in val and 'taxable' not in current_map:
                    current_map['taxable'] = cell.column - 1
        if 'name' in current_map and ('pretax' in current_map or 'taxable' in current_map):
            col_map = current_map
            header_row_idx = row_idx
            break

    # 2. 确定数据起始行
    start_row = header_row_idx + 1
    
    # 3. 读取数据
    for row in ws.iter_rows(min_row=start_row, values_only=True):
        name_idx = col_map.get('name', 1)
        name = _norm(row[name_idx]) if len(row) > name_idx else ''
        if not name or len(name) < 2:  # 过滤空行或非人名的行（如合计行）
            continue
        
        seq = row[col_map['seq']] if 'seq' in col_map and len(row) > col_map['seq'] else ''
        id_number = str(row[col_map['id_number']]) if 'id_number' in col_map and len(row) > col_map['id_number'] and row[col_map['id_number']] else ''
        bank_card = str(row[col_map['bank_card']]) if 'bank_card' in col_map and len(row) > col_map['bank_card'] and row[col_map['bank_card']] else ''
        bank = row[col_map['bank']] if 'bank' in col_map and len(row) > col_map['bank'] else ''
        phone = str(row[col_map['phone']]) if 'phone' in col_map and len(row) > col_map['phone'] and row[col_map['phone']] else ''
        ss_type = row[col_map['ss_type']] if 'ss_type' in col_map and len(row) > col_map['ss_type'] else ''
        
        # 工资数据 - 使用动态检测的列，并用 safe_float 安全转换
        pretax = _safe_float(row[col_map['pretax']]) if 'pretax' in col_map and len(row) > col_map['pretax'] else 0
        taxable = _safe_float(row[col_map['taxable']]) if 'taxable' in col_map and len(row) > col_map['taxable'] else pretax
        
        emps.append({
            'seq': seq,
            'name': name,
            'id_number': id_number,
            'phone': phone,
            'bank_card': bank_card,
            'bank': bank,
            'ss_type': _norm(ss_type) if ss_type else '',
            'status': '在职',
            'ded_total': 0,
            'gender': '',
            'age': 0,
            'ded_note': '',
        })
        
        sals.append({
            'seq': seq,
            'name': name,
            'pretax': pretax,
            'taxable': taxable,
        })
    
    return emps, sals


def _merge_profile_deductions(employees: list, ws) -> None:
    """从 ①员工档案 Sheet 读取六项专项扣除并合并到 employees 列表

    ①员工档案 第 1 行是表头、第 2 行是副标题，从第 3 行开始是数据。
    列索引（从 0 开始）：
        1=姓名, 2=身份证, 11=子女, 12=赡养, 13=住房贷款,
        14=住房租金, 15=继续教育, 16=婴幼儿, 17=R列"专项合计/自动"

    匹配策略：优先按身份证号，其次按姓名。只在员工当前没有专项数据时补入，
    避免覆盖其它来源已经正确读入的值。每一条被命中的员工都会被打上
    `_from_profile=True`，让写库阶段知道这些专项值（含 0）是档案数据。
    """
    if ws is None:
        return

    def _num(v):
        return v if isinstance(v, (int, float)) else 0

    by_id = {}
    by_name = {}
    for emp in employees:
        idn = (emp.get('id_number') or '').strip()
        if idn:
            by_id[idn] = emp
        name = (emp.get('name') or '').strip()
        if name:
            by_name.setdefault(name, emp)

    rows = list(ws.iter_rows(values_only=True))
    for r in rows[2:]:
        if not r or len(r) < 12:
            continue
        name = _norm(r[1] if len(r) > 1 else None)
        if not name:
            continue
        first = str(r[0] or '').strip() if len(r) > 0 else ''
        if first and ('自动' in first or '客户' in first):
            continue
        idn = str(r[2] or '').strip()

        ded_children = _num(r[11]) if len(r) > 11 else 0
        ded_elderly = _num(r[12]) if len(r) > 12 else 0
        ded_loan = _num(r[13]) if len(r) > 13 else 0
        ded_rent = _num(r[14]) if len(r) > 14 else 0
        ded_edu = _num(r[15]) if len(r) > 15 else 0
        ded_baby = _num(r[16]) if len(r) > 16 else 0
        six_sum = ded_children + ded_elderly + ded_loan + ded_rent + ded_edu + ded_baby
        cached_total = _num(r[17]) if len(r) > 17 else 0
        ded_total = six_sum if six_sum else cached_total

        target = by_id.get(idn) if idn else None
        if target is None:
            target = by_name.get(name)

        if target is None:
            employees.append({
                'seq': r[0] if len(r) > 0 else '',
                'name': name,
                'id_number': idn,
                'phone': str(r[5] or '').strip() if len(r) > 5 else '',
                'bank_card': str(r[6] or '').strip() if len(r) > 6 else '',
                'bank': r[7] or '' if len(r) > 7 else '',
                'ss_type': r[8] or '' if len(r) > 8 else '',
                'status': (r[10] if len(r) > 10 and r[10] else '在职'),
                'ded_children': ded_children,
                'ded_elderly': ded_elderly,
                'ded_loan': ded_loan,
                'ded_rent': ded_rent,
                'ded_edu': ded_edu,
                'ded_baby': ded_baby,
                'ded_total': ded_total,
                'gender': '',
                'age': 0,
                'ded_note': f"专项合计={ded_total}/月" if ded_total else '',
                '_from_profile': True,
            })
            continue

        target['ded_children'] = ded_children
        target['ded_elderly'] = ded_elderly
        target['ded_loan'] = ded_loan
        target['ded_rent'] = ded_rent
        target['ded_edu'] = ded_edu
        target['ded_baby'] = ded_baby
        target['ded_total'] = ded_total
        if ded_total:
            target['ded_note'] = f"专项合计={ded_total}/月"
        target['_from_profile'] = True


def _read_cum_tax_sheet(ws) -> dict:
    """读取【累计个税】Sheet，提取配置信息
    
    从Sheet名称中提取年月信息
    """
    config = {}
    
    # 尝试从标题或内容中提取客户名称和年月
    for row in ws.iter_rows(min_row=1, max_row=5, values_only=True):
        for cell in row:
            if cell and '金榕' in str(cell):
                config['客户全称'] = '上海金榕汽车零部件股份有限公司'
                config['客户简称'] = '金榕汽车'
                break
    
    return config


# 测试
if __name__ == '__main__':
    import sys
    sys.stdout.reconfigure(line_buffering=True)
    
    FILE_PATH = r"c:\Users\zouxiumei\Desktop\hr-engine\上海金榕汽车零部件股份有限公司-2025年2月睿远（办公室+车间）3.18-付款通知单.xlsx"
    
    print("=" * 60)
    print("  测试付款通知单Excel适配器")
    print("=" * 60)
    
    data = read_payment_notice_excel(FILE_PATH)
    
    print(f"\n✅ 读取成功!")
    print(f"📊 员工数量: {len(data['employees'])}")
    print(f"💰 工资记录数: {len(data['salaries'])}")
    print(f"⚙️  配置项: {data['config']}")
    
    print("\n📋 前3条工资记录:")
    for sal in data['salaries'][:3]:
        print(f"  {sal['name']}: 应发={sal['pretax']:.2f}, 应税={sal['taxable']:.2f}")
    
    print("\n👤 前3个员工信息:")
    for emp in data['employees'][:3]:
        print(f"  {emp['name']}: 身份证={emp['id_number']}, 银行卡={emp['bank_card']}")

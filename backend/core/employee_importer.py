"""Excel导入引擎 - 从多Sheet合并人员信息并导入数据库"""
import sqlite3
from .employee_db import EmployeeDB
from .social_insurance import parse_id_info
from .workbook_loader import open_workbook


def _create_employee(conn, data: dict):
    """创建人员记录（直接SQL）"""
    conn.execute("""
        INSERT OR IGNORE INTO employees (
            name, id_number, gender, age, phone, bank_card, bank_name,
            ss_type, special_deduction,
            ded_children, ded_elderly, ded_loan, ded_rent, ded_edu, ded_baby,
            status
        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
    """, (
        data.get('name', '').strip(),
        str(data.get('id_number', '')).strip(),
        data.get('gender'),
        data.get('age'),
        str(data.get('phone', '')).strip(),
        str(data.get('bank_card', '')).strip(),
        data.get('bank'),
        data.get('ss_type'),
        data.get('ded_total', 0) or data.get('special_deduction', 0),
        data.get('ded_children', 0),
        data.get('ded_elderly', 0),
        data.get('ded_loan', 0),
        data.get('ded_rent', 0),
        data.get('ded_edu', 0),
        data.get('ded_baby', 0),
        '在职'
    ))
    conn.commit()


def _update_employee(conn, employee_id: int, data: dict):
    """更新人员信息（直接SQL）

    当 data['_from_profile'] 为 True 时，表示数据来自完整员工档案 Sheet
    （①员工档案 / ⑩员工档案），此时专项扣除的 0 视为真实值允许写入数据库；
    否则延续原有行为，0/None/空串都跳过更新，保护历史值。
    """
    updates = []
    params = []

    from_profile = bool(data.get('_from_profile'))
    ded_fields = {'special_deduction', 'ded_children', 'ded_elderly',
                  'ded_loan', 'ded_rent', 'ded_edu', 'ded_baby'}

    fields = {
        'gender': data.get('gender'),
        'age': data.get('age'),
        'phone': data.get('phone'),
        'bank_card': data.get('bank_card'),
        'bank_name': data.get('bank'),
        'ss_type': data.get('ss_type'),
        'special_deduction': data.get('ded_total') if from_profile else (
            data.get('ded_total') or data.get('special_deduction')
        ),
        'ded_children': data.get('ded_children'),
        'ded_elderly': data.get('ded_elderly'),
        'ded_loan': data.get('ded_loan'),
        'ded_rent': data.get('ded_rent'),
        'ded_edu': data.get('ded_edu'),
        'ded_baby': data.get('ded_baby'),
    }

    for field, value in fields.items():
        if value is None:
            continue
        if value == '':
            continue
        # 非档案来源：跳过专项扣除字段里的 0，避免付款通知单之类的来源把历史值刷没
        if not from_profile and field in ded_fields and (value == 0 or value == 0.0):
            continue
        updates.append(f"{field} = ?")
        params.append(value)

    if updates:
        updates.append("updated_at = CURRENT_TIMESTAMP")
        params.append(employee_id)
        sql = f"UPDATE employees SET {', '.join(updates)} WHERE id = ?"
        conn.execute(sql, params)
        conn.commit()


def _norm(v) -> str:
    """规范化字符串值"""
    if v is None:
        return ''
    return str(v).replace('\u3000', ' ').strip()


def merge_employees_from_excel(file_path: str, db: EmployeeDB, 
                                source_file: str = None) -> dict:
    """从Excel导入人员信息到数据库
    
    合并策略：
    1. ①员工档案 / ⑩员工档案（最完整档案信息）
    2. ③个税计算明细 / ⑤个税计算明细（包含所有计税人员）
    3. ②客户原表(输入) / ④工资明细(输出) / ⑥工资明细(输出)（包含所有发薪人员）
    4. 个税表（包含历史累计数据）
    
    参数:
        file_path: Excel文件路径
        db: EmployeeDB实例
        source_file: 来源文件名（用于日志记录）
    
    返回:
        {
            'created': 新增人数,
            'updated': 更新人数,
            'matched': 匹配到现有人员数,
            'total_processed': 总处理人数,
            'errors': 错误列表
        }
    """
    wb = open_workbook(file_path, read_only=True, data_only=True)
    
    result = {
        'created': 0,
        'updated': 0,
        'matched': 0,
        'total_processed': 0,
        'errors': []
    }
    
    # 存储所有人员数据，key为唯一标识
    employees = {}
    
    # 1. 读取员工档案（优先级最高，信息最完整）
    for sheet_name in ['①员工档案', '⑩员工档案', '员工档案', '@员工档案']:
        if sheet_name in wb.sheetnames:
            try:
                ws = wb[sheet_name]
                emps_from_sheet = _read_employee_profile_sheet(ws)
                _merge_employees(employees, emps_from_sheet, source='员工档案')
            except Exception as e:
                result['errors'].append({
                    'sheet': sheet_name,
                    'error': f"读取员工档案失败: {str(e)}"
                })
    
    # 2. 读取个税计算明细
    for sheet_name in ['③个税计算明细', '⑤个税计算明细']:
        if sheet_name in wb.sheetnames:
            try:
                ws = wb[sheet_name]
                emps_from_sheet = _read_tax_detail_sheet(ws)
                _merge_employees(employees, emps_from_sheet, source='个税明细')
            except Exception as e:
                result['errors'].append({
                    'sheet': sheet_name,
                    'error': f"读取个税明细失败: {str(e)}"
                })
    
    # 3. 读取工资明细
    for sheet_name in ['②客户原表(输入)', '④工资明细(输出)', '⑥工资明细(输出)']:
        if sheet_name in wb.sheetnames:
            try:
                ws = wb[sheet_name]
                emps_from_sheet = _read_salary_detail_sheet(ws)
                _merge_employees(employees, emps_from_sheet, source='工资明细')
            except Exception as e:
                result['errors'].append({
                    'sheet': sheet_name,
                    'error': f"读取工资明细失败: {str(e)}"
                })
    
    # 4. 导入到数据库（使用单一连接避免锁定）
    conn = None
    try:
        conn = sqlite3.connect(db.db_path, timeout=30)
        
        for emp_key, emp_data in employees.items():
            try:
                emp_data['source_file'] = source_file
                
                # 智能匹配：查找或创建
                existing = None
                if emp_data.get('id_number'):
                    existing = db.find_by_id_number(emp_data['id_number'])
                
                if existing:
                    # 使用直接SQL更新避免多次连接
                    _update_employee(conn, existing['id'], emp_data)
                    result['updated'] += 1
                    result['matched'] += 1
                else:
                    # 创建新记录
                    _create_employee(conn, emp_data)
                    result['created'] += 1
                
                result['total_processed'] += 1
                
            except Exception as e:
                result['errors'].append({
                    'employee': emp_data.get('name', '未知'),
                    'error': str(e)
                })
    finally:
        if conn:
            conn.close()
    
    wb.close()
    return result


def _read_employee_profile_sheet(ws) -> list:
    """读取员工档案Sheet
    
    支持两种格式：
    1. 旧格式：⑩员工档案（11列）
    2. 新格式：①员工档案（19列，含详细专项扣除）
    """
    employees = []
    
    # 读取表头判断格式
    header = list(ws.iter_rows(min_row=1, max_row=1, values_only=True))[0]
    header_str = ' '.join(str(h) for h in header if h)
    
    start_row = 2

    def _safe_int(v):
        try:
            return int(v)
        except (TypeError, ValueError):
            return None
    
    for r in list(ws.iter_rows(min_row=start_row, values_only=True)):
        first = str(r[0] or '').strip() if len(r) > 0 else ''
        if first and ('自动' in first or '客户' in first):
            continue

        name = _norm(r[1] if len(r) > 1 else None)
        if not name:
            continue
        
        id_number = str(r[2] or '').strip()
        gender, age = parse_id_info(id_number)
        
        # 判断格式
        if '专项合计' in header_str and len(r) > 17:
            # 新格式：包含详细专项扣除
            # 六项明细求和作为月专项合计，避免 R 列（"专项合计/自动"）
            # 是 Excel 公式但 data_only 读取时未缓存/为 #NAME? 导致总值被当成 0。
            def _num(v):
                return v if isinstance(v, (int, float)) else 0
            ded_children = _num(r[11]) if len(r) > 11 else 0
            ded_elderly = _num(r[12]) if len(r) > 12 else 0
            ded_loan = _num(r[13]) if len(r) > 13 else 0
            ded_rent = _num(r[14]) if len(r) > 14 else 0
            ded_edu = _num(r[15]) if len(r) > 15 else 0
            ded_baby = _num(r[16]) if len(r) > 16 else 0
            six_sum = ded_children + ded_elderly + ded_loan + ded_rent + ded_edu + ded_baby
            cached_total = _num(r[17]) if len(r) > 17 else 0
            total = six_sum if six_sum else cached_total

            emp = {
                'name': name,
                'id_number': id_number,
                'gender': gender or _norm(r[3]),
                'age': age or (_safe_int(r[4]) if len(r) > 4 and r[4] else None),
                'phone': str(r[5] or '').strip(),
                'bank_card': str(r[6] or '').strip(),
                'bank': r[7] or '',
                'ss_type': r[8] or '',
                'status': r[10] if len(r) > 10 else '在职',
                'ded_children': ded_children,
                'ded_elderly': ded_elderly,
                'ded_loan': ded_loan,
                'ded_rent': ded_rent,
                'ded_edu': ded_edu,
                'ded_baby': ded_baby,
                'ded_total': total,
                '_from_profile': True,
            }
        else:
            # 旧格式：简单专项扣除
            d = lambda i: r[i] if len(r) > i and r[i] else 0
            total = d(10) or (d(11) + d(12) + d(13) + d(14) + d(15) + d(16))
            
            emp = {
                'name': name,
                'id_number': id_number,
                'gender': gender,
                'age': age,
                'phone': str(r[5] or '').strip(),
                'bank_card': str(r[6] or '').strip(),
                'bank': r[7] or '',
                'ss_type': r[8] or '',
                'status': r[10] if len(r) > 10 else '在职',
                'ded_total': total,
                '_from_profile': True,
            }
        
        employees.append(emp)
    
    return employees


def _read_tax_detail_sheet(ws) -> list:
    """读取个税计算明细Sheet
    
    提取：姓名、身份证、专项扣除信息
    """
    employees = []
    
    for r in list(ws.iter_rows(min_row=3, values_only=True)):
        name = _norm(r[1] if len(r) > 1 else None)
        if not name:
            continue
        
        id_number = str(r[2] or '').strip() if len(r) > 2 else ''
        
        emp = {
            'name': name,
            'id_number': id_number,
        }
        
        # 如果有专项扣除列，提取
        if len(r) > 7 and r[7]:
            emp['ded_total'] = r[7]
        
        employees.append(emp)
    
    return employees


def _read_salary_detail_sheet(ws) -> list:
    """读取工资明细Sheet
    
    提取：姓名、身份证、银行卡等基本信息
    """
    employees = []
    
    for r in list(ws.iter_rows(min_row=3, values_only=True)):
        name = _norm(r[1] if len(r) > 1 else None)
        if not name:
            continue
        
        id_number = str(r[2] or '').strip() if len(r) > 2 else ''
        bank_card = str(r[3] or '').strip() if len(r) > 3 else ''
        bank = r[4] if len(r) > 4 else ''
        phone = str(r[5] or '').strip() if len(r) > 5 else ''
        
        emp = {
            'name': name,
            'id_number': id_number,
            'bank_card': bank_card,
            'bank': bank,
            'phone': phone,
        }
        
        employees.append(emp)
    
    return employees


def _merge_employees(target: dict, source_list: list, source: str):
    """合并人员数据到目标字典
    
    使用身份证号作为唯一标识
    如果没有身份证，使用姓名
    """
    for emp in source_list:
        # 生成唯一key
        if emp.get('id_number'):
            key = f"id:{emp['id_number']}"
        elif emp.get('name'):
            key = f"name:{emp['name']}"
        else:
            continue
        
        if key not in target:
            target[key] = {**emp, 'source': source}
        else:
            # 合并：源数据补充缺失字段
            existing = target[key]
            for field, value in emp.items():
                if field not in existing or not existing[field]:
                    existing[field] = value
            
            # 更新来源（保留最完整的来源信息）
            if source == '员工档案':
                existing['source'] = '员工档案'
                # 标记档案来源，让写库阶段知道 0 可作为真实值覆盖
                if emp.get('_from_profile'):
                    existing['_from_profile'] = True


def import_historical_files(db: EmployeeDB, file_list: list) -> dict:
    """批量导入历史Excel文件
    
    参数:
        db: EmployeeDB实例
        file_list: Excel文件路径列表
    
    返回:
        汇总统计结果
    """
    total_result = {
        'created': 0,
        'updated': 0,
        'matched': 0,
        'total_processed': 0,
        'errors': [],
        'files_processed': 0
    }
    
    for file_path in file_list:
        try:
            result = merge_employees_from_excel(
                file_path, 
                db, 
                source_file=file_path.split('/')[-1]
            )
            total_result['created'] += result['created']
            total_result['updated'] += result['updated']
            total_result['matched'] += result['matched']
            total_result['total_processed'] += result['total_processed']
            total_result['errors'].extend(result['errors'])
            total_result['files_processed'] += 1
        except Exception as e:
            total_result['errors'].append({
                'file': file_path,
                'error': str(e)
            })
    
    return total_result

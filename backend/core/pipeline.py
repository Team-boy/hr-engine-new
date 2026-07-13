"""主处理流水线 - 数据库模式月度计算。"""
from __future__ import annotations

from .tax import compute_monthly_tax
from .social_insurance import compute_service_fees
from .employee_db import EmployeeDB
from .tax_record_db import TaxRecordDB


def _join_notes(*parts: str) -> str:
    return ' | '.join(p for p in parts if p)


def process_month(
    current_file: str | None,
    prev_file: str | None,
    client: str,
    year_month: str,
    prev_year_month: str | None,
    new_emp_ss_type: str = '单工伤/睿远',
    extra_inherit_files: list[str] | None = None,
    use_employee_db: bool = True,
    use_db_mode: bool = True,  # 新增：是否使用纯数据库模式（不依赖Excel）
) -> dict:
    """完整的数据库模式月度处理流程，返回全部计算结果。

    Args:
        current_file: 兼容旧调用保留；数据库模式传 None。
        prev_file: 兼容旧调用保留；数据库模式传 None。
        client: 客户名称
        year_month: 年月（如202502）
        prev_year_month: 兼容旧调用保留；数据库模式自动推算上月。
        new_emp_ss_type: 新员工默认社保类型
        extra_inherit_files: 兼容旧调用保留。
        use_employee_db: 兼容旧调用保留。
        use_db_mode: 只支持 True；旧工作簿直算入口已移除。
    """
    if not use_db_mode:
        raise ValueError("旧工作簿直算模式已移除，请先导入工资数据后使用数据库模式计算")

    log = []
    db = EmployeeDB()
    tax_db = TaxRecordDB()

    log.append(f"【数据库模式】读取 {client} {year_month} 工资数据...")
    sals = _get_salaries_from_db(db, client, year_month)
    config = tax_db.get_client_config(client)
    manual = {}
    emps = _get_employees_from_db(db, sals)
    log.append(f"从数据库获取: {len(emps)}人, {len(sals)}条工资记录")

    log.append("从数据库获取上月个税状态...")
    prev_state = _build_state_from_db(tax_db, client, year_month, emps)
    prev_names = _get_prev_month_names_from_db(tax_db, client, year_month)

    if prev_names:
        log.append(f"从数据库获取上月人员: {len(prev_names)}人")

    # 4. 检测人员变动，为空白员工设置社保类型
    cur_names = set(e['name'] for e in emps)
    added = cur_names - prev_names
    removed = prev_names - cur_names

    ss_inherited = 0
    for e in emps:
        if not e.get('ss_type'):
            emp = db.find_active_by_name(e['name'])
            if emp:
                latest_ss = tax_db.get_latest_ss_type(emp['id'], year_month)
                if latest_ss:
                    e['ss_type'] = latest_ss
                    ss_inherited += 1
    if ss_inherited:
        log.append(f"从数据库继承社保类型: {ss_inherited}人")

    blank_filled = 0
    for e in emps:
        if not e.get('ss_type'):
            e['ss_type'] = new_emp_ss_type
            blank_filled += 1
    if blank_filled:
        log.append(f"默认社保类型({new_emp_ss_type}): {blank_filled}人")

    log.append(f"人员变动: 续存{len(cur_names & prev_names)} + 新增{len(added)} - 减员{len(removed)}")
    if added:
        log.append(f"新增人员: {', '.join(sorted(added)[:10])}" +
                  (f" 等{len(added)}人" if len(added) > 10 else ""))
    if removed:
        log.append(f"减员人员: {', '.join(sorted(removed)[:10])}" +
                  (f" 等{len(removed)}人" if len(removed) > 10 else ""))

    # 5. 计算个税
    log.append(f"运行累计预扣法（{len(sals)}人）...")
    emp_map = {e['name']: e for e in emps}
    prev_st = prev_state or {}
    results = []

    for sal in sals:
        name = sal['name']
        emp = emp_map.get(name, {})
        taxable = sal['taxable'] or 0
        is_new = name in added

        prev_d = prev_st.get(name, {}) if not is_new else {}
        month_num = 1 if is_new else (prev_d.get('month_num', 0) + 1 if prev_d else 1)
        prev_cum_paid = prev_d.get('cum_paid', prev_d.get('cum_tax_due', 0))

        tax_result = compute_monthly_tax(
            taxable=taxable,
            month_num=month_num,
            prev_cum_taxable=prev_d.get('cum_taxable', 0),
            prev_cum_paid=prev_cum_paid,
            monthly_special_ded=emp.get('ded_total', 0) or 0,
            prev_cum_special_ded=prev_d.get('cum_special_ded', 0),
            prev_monthly_special_ded=prev_d.get('monthly_ded', 0),
        )

        # 获取系统计算的个税（可能为负数，负数表示退税给员工）
        system_tax = tax_result['system_tax']
        negative_tax_reason = tax_result.get('negative_tax_reason', '')
        tax_treatment_note = ''
        if negative_tax_reason == 'basic_deduction_floor':
            tax_treatment_note = '累计基础减除导致倒挂，当月个税归零，不做回退'
        elif negative_tax_reason == 'special_deduction_adjustment':
            tax_treatment_note = '专项扣除变化触发累计回算，当月个税允许为负数回退'

        # 如果没有手工调整，使用系统计算值（包括负数）
        actual_tax = manual.get(name, system_tax)
        has_adj = name in manual and abs(manual[name] - system_tax) > 0.02
        manual_adj_note = (
            f'原始文件手填={manual[name]}，系统算={tax_result["system_tax"]}'
            if has_adj else ''
        )
        
        # 累计已缴个税 = 上月累计已缴 + 当月实际缴纳
        # 当月实际缴纳可能为负数（退税给员工）
        cum_paid_after = prev_cum_paid + actual_tax

        results.append({
            **tax_result,
            'seq': sal.get('seq', ''), 'name': name,
            'id_number': emp.get('id_number', ''),
            'phone': emp.get('phone', ''),
            'bank_card': emp.get('bank_card', ''),
            'bank': emp.get('bank', ''),
            'ss_type': emp.get('ss_type', ''),
            'gender': emp.get('gender', ''),
            'age': emp.get('age', 0),
            'pretax': sal.get('pretax', 0),
            'actual_tax': actual_tax,
            'cum_paid_after': cum_paid_after,
            'real_pay': round(taxable - actual_tax, 2),
            'ded_note': emp.get('ded_note', ''),
            'has_adjustment': has_adj,
            'adj_reason': manual_adj_note,
            'tax_treatment_note': tax_treatment_note,
            'export_note': _join_notes(
                emp.get('ded_note', ''),
                '[新增]' if is_new else '',
                tax_treatment_note,
                manual_adj_note,
            ),
            'is_new': is_new,
        })

    # 6. 社保服务费
    log.append("计算社保服务费...")
    fee_data = compute_service_fees(results, config)

    # 7. 保存状态到数据库
    log.append("保存状态到数据库...")
    tax_db.save_monthly_tax_records(client, year_month, results)
    
    # 保存社保类型历史
    for r in results:
        emp = db.find_active_by_name(r['name'])
        if emp:
            tax_db.save_ss_type_history(
                emp['id'], year_month, r['ss_type'],
                r.get('ss_category'), r.get('ss_fee'),
                source_file=f"计算:{client}_{year_month}"
            )
    
    # 保存客户配置
    if config:
        tax_db.save_client_config(client, config)
        
    # 保存月度汇总
    summary = _build_summary(results, fee_data, cur_names, prev_names, added, removed)
    tax_db.save_monthly_summary(client, year_month, summary)
    
    log.append(f"数据库状态已保存: {year_month}")

    # 8. 汇总
    totals = {
        'employee_count': len(results),
        'stayed': len(cur_names & prev_names),
        'added': len(added),
        'added_names': sorted(added),
        'removed': len(removed),
        'removed_names': sorted(removed),
        'total_pretax': sum(r['pretax'] for r in results),
        'total_taxable': sum(r['taxable'] for r in results),
        'total_system_tax': sum(r['system_tax'] for r in results),
        'total_actual_tax': sum(r['actual_tax'] for r in results),
        'total_real_pay': sum(r['real_pay'] for r in results),
        'adjustment_count': sum(1 for r in results if r['has_adjustment']),
    }

    log.append(f"完成！{totals['employee_count']}人处理完毕")

    # 9. 构建个税表
    tax_table = tax_db.get_tax_table_for_export(client, year_month)

    return {
        'year_month': year_month,
        'prev_year_month': prev_year_month,
        'client': client,
        'config': config,
        'results': results,
        'employees': emps,
        'salaries': sals,
        'fee_data': fee_data,
        'totals': totals,
        'tax_table': tax_table,
        'log': log,
    }


# ── 数据库模式辅助函数 ──

def _get_salaries_from_db(db: EmployeeDB, client: str, year_month: str, auto_merge: bool = True) -> list:
    """从数据库获取当月工资数据（支持多次发放合并）"""
    import sqlite3
    
    db_path = db.db_path
    
    # 如果开启自动合并，先执行合并
    if auto_merge:
        db.merge_monthly_salaries(year_month, client)
    
    with sqlite3.connect(db_path) as conn:
        conn.row_factory = sqlite3.Row
        # 查询合并后的工资记录（优先）
        # salary_records有18列: id, employee_id, year_month, pay_batch, pay_type, pretax_salary, taxable_salary, ...
        # JOIN后: sr.* (18列) + e.name, e.id_number, e.phone, e.bank_card, e.bank_name
        cursor = conn.execute("""
            SELECT
                sr.employee_id,
                sr.client,
                sr.year_month,
                sr.pretax_salary,
                sr.taxable_salary,
                sr.pay_type,
                e.name,
                e.id_number,
                e.phone,
                e.bank_card,
                e.bank_name as bank
            FROM salary_records sr
            JOIN employees e ON sr.employee_id = e.id
            WHERE sr.year_month = ? AND sr.client = ? AND sr.is_merged = 1
            ORDER BY e.id
        """, (year_month, client))
        
        rows = cursor.fetchall()
        
        if rows:
            # 合并记录: row[5]=pretax_salary, row[6]=taxable_salary, row[18]=name
            return [
                {
                    'seq': idx + 1,
                    'name': row['name'],
                    'pretax': float(row['pretax_salary'] or 0),
                    'taxable': float(row['taxable_salary'] or 0),
                    'pay_count': 1,
                    'pay_types': '合并工资',
                }
                for idx, row in enumerate(rows)
            ]
        
        # 如果没有合并记录，查询原始记录并动态合并
        cursor = conn.execute("""
            SELECT 
                sr.employee_id,
                e.name,
                e.id_number,
                e.phone,
                e.bank_card,
                e.bank_name as bank,
                SUM(sr.pretax_salary) as pretax_salary,
                SUM(sr.taxable_salary) as taxable_salary,
                COUNT(*) as pay_count,
                GROUP_CONCAT(DISTINCT sr.pay_type) as pay_types
            FROM salary_records sr
            JOIN employees e ON sr.employee_id = e.id
            WHERE sr.year_month = ? AND sr.client = ?
            GROUP BY sr.employee_id, e.name, e.id_number, e.phone, e.bank_card, e.bank_name
            ORDER BY sr.employee_id
        """, (year_month, client))
        
        rows = cursor.fetchall()
        
        if not rows:
            return []
        
        # 动态合并: row[1]=name, row[6]=pretax_salary, row[7]=taxable_salary, row[8]=pay_count, row[9]=pay_types
        return [
            {
                'seq': idx + 1,
                'name': row[1] if len(row) > 1 else '',
                'pretax': float(row[6] or 0) if len(row) > 6 else 0,
                'taxable': float(row[7] or 0) if len(row) > 7 else 0,
                'pay_count': row[8] if len(row) > 8 else 1,
                'pay_types': row[9] if len(row) > 9 else '正常工资',
            }
            for idx, row in enumerate(rows)
        ]


def _get_employees_from_db(db: EmployeeDB, sals: list) -> list:
    """从数据库获取员工档案（根据工资记录中的姓名）"""
    emps = []
    for sal in sals:
        emp = db.find_active_by_name(sal['name'])
        if emp:
            # 转换为dict（处理sqlite3.Row对象）
            emp_dict = dict(emp) if hasattr(emp, 'keys') else emp
            # 构建与原有格式兼容的字典
            emps.append({
                'seq': sal.get('seq', ''),
                'name': emp_dict.get('name', ''),
                'id_number': emp_dict.get('id_number', ''),
                'phone': emp_dict.get('phone', ''),
                'bank_card': emp_dict.get('bank_card', ''),
                'bank': emp_dict.get('bank_name', ''),
                'ss_type': emp_dict.get('ss_type', ''),
                'status': emp_dict.get('status', '在职'),
                'ded_total': emp_dict.get('special_deduction', 0) or 0,
                'gender': emp_dict.get('gender', ''),
                'age': emp_dict.get('age', 0),
                'ded_note': f"专项合计={(emp_dict.get('special_deduction', 0) or 0)}/月" if (emp_dict.get('special_deduction', 0) or 0) else '',
            })
    return emps


def _build_state_from_db(tax_db: TaxRecordDB, client: str, year_month: str, emps: list) -> dict:
    """从数据库构建上月个税状态"""
    from .employee_db import EmployeeDB
    
    db = EmployeeDB()
    state = {}
    
    for emp in emps:
        emp_db = db.find_active_by_name(emp['name'])
        if not emp_db:
            continue
            
        prev_state = tax_db.get_prev_month_state(emp_db['id'], client, year_month)
        if prev_state:
            state[emp['name']] = prev_state
            
    return state


def _get_prev_month_names_from_db(tax_db: TaxRecordDB, client: str, year_month: str) -> set:
    """从数据库获取上月人员名单"""
    import sqlite3
    
    # 计算上月年月
    y = int(year_month[:4])
    m = int(year_month[4:])
    if m == 1:
        prev_ym = f"{y-1:04d}12"
    else:
        prev_ym = f"{y:04d}{m-1:02d}"
    
    with sqlite3.connect(tax_db.db_path) as conn:
        conn.row_factory = sqlite3.Row
        cursor = conn.execute("""
            SELECT DISTINCT e.name
            FROM monthly_tax_records mtr
            JOIN employees e ON mtr.employee_id = e.id
            WHERE mtr.client = ? AND mtr.year_month = ?
        """, (client, prev_ym))
        
        return {row['name'] for row in cursor.fetchall()}


def _build_summary(results: list, fee_data: dict, cur_names: set, prev_names: set, added: set, removed: set) -> dict:
    """构建月度汇总统计"""
    return {
        'employee_count': len(results),
        'total_pretax': sum(r['pretax'] for r in results),
        'total_taxable': sum(r['taxable'] for r in results),
        'total_system_tax': sum(r['system_tax'] for r in results),
        'total_actual_tax': sum(r['actual_tax'] for r in results),
        'total_real_pay': sum(r['real_pay'] for r in results),
        'stayed_count': len(cur_names & prev_names),
        'added_count': len(added),
        'removed_count': len(removed),
        'ss_gongshang_count': fee_data['counts'].get('单工伤', 0),
        'ss_shangbao_count': fee_data['counts'].get('商保', 0),
        'ss_wuxian_count': fee_data['counts'].get('五险', 0),
        'ss_zero_count': fee_data['counts'].get('不缴纳', 0),
        'grand_total': fee_data['grand_total'],
    }

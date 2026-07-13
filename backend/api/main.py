"""薪税智算引擎 FastAPI 后端（数据库模式）"""
import os, uuid, shutil
import sqlite3
from fastapi import FastAPI, UploadFile, File, Form, HTTPException
from fastapi.middleware.cors import CORSMiddleware
from fastapi.responses import FileResponse
from fastapi.staticfiles import StaticFiles
from core.pipeline import process_month
from core.excel_writer import generate_output
from core.tax_record_db import TaxRecordDB
from core.employee_db import EmployeeDB
from api.employee_api import router as employee_router
from api.template_api import router as template_router
from api.ur_api import router as ur_router

app = FastAPI(title="薪税智算引擎", version="4.0")
app.add_middleware(CORSMiddleware, allow_origins=["*"], allow_methods=["*"], allow_headers=["*"])

# 集成人员管理路由
app.include_router(employee_router)
# 集成新客户范本直算路由（UR 版本，独立路径，不影响老逻辑）
app.include_router(template_router)
app.include_router(ur_router)

UPLOAD_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'uploads')
OUTPUT_DIR = os.path.join(os.path.dirname(os.path.dirname(__file__)), 'outputs')
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

# ── 数据库模式：预览当月数据 ──
@app.post("/api/preview_db")
async def preview_db_data(
    client: str = Form(...),
    year_month: str = Form(...),
):
    """从数据库预览当月工资数据（数据库模式）"""
    try:
        db = EmployeeDB()
        tax_db = TaxRecordDB()
        
        # 从数据库获取当月工资数据
        from core.pipeline import _get_salaries_from_db, _get_employees_from_db
        sals = _get_salaries_from_db(db, client, year_month)
        
        if not sals:
            raise HTTPException(status_code=404, detail=f"数据库中没有 {client} {year_month} 的工资数据，请先导入")
        
        emps = _get_employees_from_db(db, sals)
        config = tax_db.get_client_config(client)
        
        # 获取上月人员变动
        from core.pipeline import _get_prev_month_names_from_db
        prev_names = _get_prev_month_names_from_db(tax_db, client, year_month)
        cur_names = set(e['name'] for e in emps)
        added = cur_names - prev_names
        removed = prev_names - cur_names
        
        changes = {
            'stayed': len(cur_names & prev_names),
            'added': len(added),
            'removed': len(removed),
            'added_names': sorted(added),
            'removed_names': sorted(removed),
        }
        
        from core.social_insurance import classify_ss_type
        from collections import Counter
        ss_dist = Counter()
        for e in emps:
            cat, _ = classify_ss_type(e.get('ss_type', ''))
            ss_dist[cat] += 1
        
        ded_count = sum(1 for e in emps if (e.get('ded_total', 0) or 0) > 0)
        
        employees_preview = []
        emp_map = {e['name']: e for e in emps}
        for s in sals[:20]:
            e = emp_map.get(s['name'], {})
            cat, fee = classify_ss_type(e.get('ss_type', ''))
            employees_preview.append({
                'name': s['name'], 'ss_type': e.get('ss_type', ''), 'category': cat,
                'fee': fee, 'pretax': s['pretax'], 'taxable': s['taxable'],
                'is_new': s['name'] in changes.get('added_names', []),
            })
        
        return {
            'employee_count': len(emps),
            'salary_count': len(sals),
            'total_taxable': sum(s['taxable'] for s in sals),
            'total_pretax': sum(s['pretax'] for s in sals),
            'ss_distribution': dict(ss_dist),
            'special_deduction_count': ded_count,
            'changes': changes,
            'employees_preview': employees_preview,
            'config': config,
            'mode': 'database',
        }
    except HTTPException:
        raise
    except Exception as e:
        raise HTTPException(status_code=400, detail=str(e))

# ── 数据库模式：运行计算 ──
@app.post("/api/calculate_db")
async def calculate_db(
    client: str = Form(...),
    year_month: str = Form(...),
):
    """从数据库运行计算（数据库模式，不依赖Excel）"""
    try:
        data = process_month(
            current_file=None,  # 数据库模式不需要Excel
            prev_file=None,
            client=client,
            year_month=year_month,
            prev_year_month=None,
            use_db_mode=True,  # 数据库模式
        )

        output_name = f"{client}_{year_month}_完整版.xlsx"
        output_path = os.path.join(OUTPUT_DIR, output_name)
        generate_output(data, output_path)

        fee = data['fee_data']
        totals = data['totals']

        adjustments = [{'name': r['name'], 'system_tax': r['system_tax'],
                        'actual_tax': r['actual_tax'], 'reason': r['adj_reason']}
                       for r in data['results'] if r['has_adjustment']]

        return {
            'status': 'success',
            'log': data['log'],
            'totals': totals,
            'notices': fee['notices'],
            'internal': fee['internal'],
            'grand_total': fee['grand_total'],
            'ss_counts': fee['counts'],
            'ss_fees': fee['fees'],
            'adjustments': adjustments,
            'output_file': output_name,
            'output_path': output_path,
            'mode': 'database',
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

# ── Download output file ──
@app.get("/api/download/{filename}")
async def download(filename: str):
    filename = os.path.basename(filename)
    path = os.path.join(OUTPUT_DIR, filename)
    if not os.path.exists(path):
        raise HTTPException(status_code=404, detail="File not found")
    return FileResponse(path, filename=filename,
                        media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet')

# ── List available database states ──
@app.get("/api/states/{client}")
async def get_states(client: str):
    tax_db = TaxRecordDB()
    db_states = tax_db.list_available_months(client)
    
    return {
        'client': client,
        'db_states': db_states,
    }

# ── 导入工资数据到数据库 ──
@app.post("/api/import_salary")
async def import_salary(
    client: str = Form(...),
    year_month: str = Form(...),
    pay_batch: int = Form(1),
    pay_type: str = Form('正常工资'),
    pay_date: str = Form(None),
    file: UploadFile = File(...),
):
    """从Excel导入当月工资数据到数据库（支持多种格式）
    
    支持格式：
    1. 标准格式：金榕202501.xlsx（包含①员工档案、②客户原表等Sheet）
    2. 付款通知单格式：上海金榕2025年2月.xlsx（包含原表、工资明细、累计个税等Sheet）
    """
    from core.employee_db import EmployeeDB
    import sqlite3

    try:
        filename = file.filename or ""
        ext = os.path.splitext(filename)[1].lower()
        if ext not in ('.xlsx', '.xls'):
            raise HTTPException(status_code=400, detail="仅支持 .xlsx/.xls 格式文件")

        # 保存上传的文件
        file_id = str(uuid.uuid4())[:8]
        save_name = f"{file_id}{ext}"
        save_path = os.path.join(UPLOAD_DIR, save_name)
        with open(save_path, 'wb') as f:
            shutil.copyfileobj(file.file, f)

        # 自动检测Excel格式
        from core.workbook_loader import open_workbook
        wb = open_workbook(save_path, read_only=True)
        sheet_names = wb.sheetnames
        wb.close()
        
        # 判断格式并读取数据
        if '工资明细' in sheet_names:
            # 付款通知单格式（可能包含或不包含'原表'）
            from core.payment_notice_adapter import read_payment_notice_excel
            data = read_payment_notice_excel(save_path)
            format_type = 'payment_notice'
        elif '②客户原表(输入)' in sheet_names or '①员工档案' in sheet_names:
            # 标准格式
            from core.data_reader import read_workbook
            data = read_workbook(save_path)
            format_type = 'standard'
        else:
            # 默认尝试标准格式
            from core.data_reader import read_workbook
            data = read_workbook(save_path)
            format_type = 'standard'
        
        sals = data['salaries']
        emps = data['employees']
        config = data.get('config', {})

        if not sals:
            raise ValueError("Excel文件中未找到工资数据，请检查文件格式")

        # 使用事务批量导入
        db = EmployeeDB()
        from core.employee_importer import merge_employees_from_excel
        employee_sync = merge_employees_from_excel(
            save_path,
            db,
            source_file=filename,
        )
        emp_map = {e['name']: e for e in emps}
        imported_count = 0

        # 使用单一连接和事务
        with sqlite3.connect(db.db_path, timeout=30) as conn:
            conn.execute("PRAGMA journal_mode=WAL")
            conn.execute("PRAGMA synchronous=NORMAL")
            
            for sal in sals:
                name = sal['name']
                emp = emp_map.get(name, {})
                
                # 查找现有员工（按姓名）
                cursor = conn.execute(
                    "SELECT id, ss_type, special_deduction, id_number, ded_children, ded_elderly, ded_loan, ded_rent, ded_edu, ded_baby FROM employees WHERE name = ? AND status = '在职'",
                    (name,)
                )
                row = cursor.fetchone()
                
                id_number = emp.get('id_number', '') or ''
                
                if row:
                    emp_id = row[0]
                    existing_id = row[3] or ''
                    
                    # 更新员工信息
                    new_ss = emp.get('ss_type') or row[1]
                    excel_ded = emp.get('ded_total', 0) or 0
                    # 仅当当前 emp 来源是完整员工档案时，Excel 里的 0 才视为真实值覆盖 DB；
                    # 否则（如付款通知单明细里的记录）维持原行为，保留 DB 历史值。
                    from_profile = bool(emp.get('_from_profile'))
                    if from_profile:
                        new_ded = excel_ded
                        new_children = emp.get('ded_children', 0) or 0
                        new_elderly = emp.get('ded_elderly', 0) or 0
                        new_loan = emp.get('ded_loan', 0) or 0
                        new_rent = emp.get('ded_rent', 0) or 0
                        new_edu = emp.get('ded_edu', 0) or 0
                        new_baby = emp.get('ded_baby', 0) or 0
                    else:
                        new_ded = excel_ded or row[2] or 0
                        new_children = emp.get('ded_children', 0) or row[4] or 0
                        new_elderly = emp.get('ded_elderly', 0) or row[5] or 0
                        new_loan = emp.get('ded_loan', 0) or row[6] or 0
                        new_rent = emp.get('ded_rent', 0) or row[7] or 0
                        new_edu = emp.get('ded_edu', 0) or row[8] or 0
                        new_baby = emp.get('ded_baby', 0) or row[9] or 0

                    # 只在身份证号不同时才更新（避免UNIQUE冲突）
                    if id_number and id_number != existing_id:
                        conn.execute(
                            "UPDATE employees SET ss_type = ?, special_deduction = ?, ded_children = ?, ded_elderly = ?, ded_loan = ?, ded_rent = ?, ded_edu = ?, ded_baby = ?, id_number = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?",
                            (new_ss, new_ded, new_children, new_elderly, new_loan, new_rent, new_edu, new_baby, id_number, emp_id)
                        )
                    else:
                        conn.execute(
                            "UPDATE employees SET ss_type = ?, special_deduction = ?, ded_children = ?, ded_elderly = ?, ded_loan = ?, ded_rent = ?, ded_edu = ?, ded_baby = ?, updated_at = CURRENT_TIMESTAMP WHERE id = ?",
                            (new_ss, new_ded, new_children, new_elderly, new_loan, new_rent, new_edu, new_baby, emp_id)
                        )
                else:
                    # 创建新员工（使用INSERT OR IGNORE避免UNIQUE冲突）
                    try:
                        cursor = conn.execute("""
                            INSERT OR IGNORE INTO employees (name, id_number, phone, bank_card, bank_name, ss_type, special_deduction, ded_children, ded_elderly, ded_loan, ded_rent, ded_edu, ded_baby, status)
                            VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, '在职')
                        """, (
                            name,
                            id_number if id_number else None,  # avoid UNIQUE conflicts on empty IDs
                            emp.get('phone', ''),
                            emp.get('bank_card', ''),
                            emp.get('bank', ''),
                            emp.get('ss_type', ''),
                            emp.get('ded_total', 0),
                            emp.get('ded_children', 0),
                            emp.get('ded_elderly', 0),
                            emp.get('ded_loan', 0),
                            emp.get('ded_rent', 0),
                            emp.get('ded_edu', 0),
                            emp.get('ded_baby', 0)
                        ))
                        
                        if cursor.rowcount == 0:
                            # INSERT OR IGNORE没有插入，说明有重复，尝试查找现有记录
                            cursor = conn.execute(
                                "SELECT id FROM employees WHERE name = ? OR id_number = ?",
                                (name, id_number if id_number else None)
                            )
                            existing = cursor.fetchone()
                            if existing:
                                emp_id = existing[0]
                            else:
                                continue  # 跳过此记录
                        else:
                            emp_id = cursor.lastrowid
                    except Exception as e:
                        # 如果仍然失败，跳过此记录
                        print(f"跳过员工 {name}: {e}")
                        continue
                
                # 添加工资记录
                conn.execute("""
                    INSERT OR REPLACE INTO salary_records (
                        employee_id, client, year_month, pay_batch, pay_type,
                        pretax_salary, taxable_salary, pay_date, source
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    emp_id, client, year_month, pay_batch, pay_type,
                    sal.get('pretax', 0), sal.get('taxable', 0),
                    pay_date, f'导入:{filename}'
                ))
                imported_count += 1
            
            conn.commit()

        # 保存客户配置
        if config:
            tax_db = TaxRecordDB()
            tax_db.save_client_config(client, config)

        return {
            'status': 'success',
            'imported_count': imported_count,
            'employee_sync': employee_sync,
            'client': client,
            'year_month': year_month,
            'pay_batch': pay_batch,
            'pay_type': pay_type,
            'format_type': format_type,
        }
    except HTTPException:
        raise
    except Exception as e:
        import traceback
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=str(e))

# ── 合并当月工资数据 ──
@app.post("/api/merge_salary")
async def merge_salary(
    year_month: str = Form(...),
    client: str = Form(None),
):
    """合并指定月份的所有工资记录（多次发放→单次）"""
    try:
        db = EmployeeDB()
        result = db.merge_monthly_salaries(year_month, client)
        
        return {
            'status': 'success',
            'year_month': year_month,
            'client': client,
            'merged_count': result['merged_count'],
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

# ── 查询发放批次 ──
@app.get("/api/pay_batches/{year_month}")
async def get_pay_batches(year_month: str, client: str = None):
    """查询指定月份的所有发放批次"""
    try:
        db = EmployeeDB()
        batches = db.get_pay_batches(year_month, client)
        
        return {
            'year_month': year_month,
            'client': client,
            'batches': batches,
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

# ── 查询员工发放明细 ──
@app.get("/api/salary_details/{year_month}/{employee_id}")
async def get_salary_details(year_month: str, employee_id: int, client: str = None):
    """查询指定员工指定月份的所有发放明细"""
    try:
        db = EmployeeDB()
        details = db.get_monthly_salary_details(employee_id, year_month, client)
        
        return {
            'employee_id': employee_id,
            'year_month': year_month,
            'client': client,
            'details': details,
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

# ── 删除发放批次 ──
@app.delete("/api/delete_batch/{year_month}/{pay_batch}")
async def delete_batch(year_month: str, pay_batch: int, client: str = None):
    """删除指定月份的指定批次数据"""
    try:
        db = EmployeeDB()
        
        with sqlite3.connect(db.db_path) as conn:
            sql = """
                DELETE FROM salary_records
                WHERE year_month = ? AND pay_batch = ? AND is_merged = 0
            """
            params = [year_month, pay_batch]
            if client:
                sql += " AND client = ?"
                params.append(client)
            cursor = conn.execute(sql, params)
            deleted = cursor.rowcount
        
        return {
            'status': 'success',
            'year_month': year_month,
            'pay_batch': pay_batch,
            'client': client,
            'deleted_count': deleted,
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=str(e))

# ── Health check ──
@app.get("/api/health")
async def health():
    return {
        "status": "ok",
        "engine": "v4",
        "features": [
            "tax",
            "social_insurance",
            "notices",
            "triple_docs",
            "database_mode",  # 新增
        ],
    }

# ── Serve frontend (production) ──
# Search multiple possible locations for the built frontend
_candidates = [
    os.path.join(os.path.dirname(os.path.dirname(os.path.dirname(__file__))), 'frontend', 'dist'),  # repo root
    os.path.join(os.path.dirname(os.path.dirname(__file__)), 'frontend', 'dist'),  # backend sibling
    '/app/frontend/dist',  # Docker
]
for _d in _candidates:
    if os.path.exists(_d):
        app.mount("/", StaticFiles(directory=_d, html=True), name="frontend")
        break

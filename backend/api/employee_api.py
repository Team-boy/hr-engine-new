"""人员管理API端点"""
import os
import tempfile
from fastapi import APIRouter, UploadFile, File, HTTPException, Query
from core.employee_db import EmployeeDB
from core.employee_importer import merge_employees_from_excel

# 创建路由路由器
router = APIRouter()

# 全局数据库实例（延迟初始化）
_db_instance = None


def get_db() -> EmployeeDB:
    """获取数据库实例（单例模式）"""
    global _db_instance
    if _db_instance is None:
        _db_instance = EmployeeDB()
    return _db_instance


# ── 查询端点 ──

@router.get("/api/employees")
async def list_employees(
    status: str = Query(None, description="状态筛选：在职/离职"),
    ss_type: str = Query(None, description="社保类型筛选"),
    page: int = Query(1, ge=1, description="页码"),
    size: int = Query(50, ge=1, le=200, description="每页大小")
):
    """查询人员列表"""
    db = get_db()
    return db.list_all(status=status, ss_type=ss_type, page=page, size=size)


@router.get("/api/employees/search")
async def search_employees(
    keyword: str = Query(..., min_length=1, description="搜索关键词（姓名/身份证/手机）"),
    page: int = Query(1, ge=1),
    size: int = Query(50, ge=1, le=200)
):
    """搜索人员"""
    db = get_db()
    return db.search(keyword=keyword, page=page, size=size)


@router.get("/api/employees/{employee_id}")
async def get_employee(employee_id: int):
    """获取人员详情"""
    db = get_db()
    emp = db.get_by_id(employee_id)
    if not emp:
        raise HTTPException(status_code=404, detail="人员不存在")
    return emp


@router.get("/api/employees/{employee_id}/salary_history")
async def get_salary_history(employee_id: int):
    """获取人员工资历史"""
    db = get_db()
    emp = db.get_by_id(employee_id)
    if not emp:
        raise HTTPException(status_code=404, detail="人员不存在")
    return db.get_salary_history(employee_id)


@router.get("/api/employees/{employee_id}/change_history")
async def get_change_history(employee_id: int):
    """获取人员变更历史"""
    db = get_db()
    emp = db.get_by_id(employee_id)
    if not emp:
        raise HTTPException(status_code=404, detail="人员不存在")
    return db.get_change_history(employee_id)


# ── 操作端点 ──

@router.post("/api/employees/import")
async def import_employees(file: UploadFile = File(...)):
    """从Excel导入人员
    
    支持标准模板格式，自动从多个Sheet合并人员信息：
    - ①员工档案 / ⑩员工档案
    - ③个税计算明细 / ⑤个税计算明细
    - ②客户原表(输入) / ④工资明细(输出) / ⑥工资明细(输出)
    """
    filename = file.filename or ""
    ext = os.path.splitext(filename)[1].lower()
    if ext not in ('.xlsx', '.xls'):
        raise HTTPException(status_code=400, detail="仅支持 .xlsx/.xls 格式文件")
    
    # 保存临时文件
    with tempfile.NamedTemporaryFile(delete=False, suffix=ext) as tmp:
        content = await file.read()
        tmp.write(content)
        tmp_path = tmp.name
    
    try:
        db = get_db()
        result = merge_employees_from_excel(
            tmp_path, 
            db, 
            source_file=file.filename
        )
        return {
            'status': 'success',
            'message': f"导入完成：新增{result['created']}人，更新{result['updated']}人",
            'result': result
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"导入失败: {str(e)}")
    finally:
        # 清理临时文件
        try:
            os.unlink(tmp_path)
        except:
            pass


@router.put("/api/employees/{employee_id}")
async def update_employee(employee_id: int, data: dict):
    """更新人员信息
    
    只更新提供的字段，未提供的字段保持不变
    """
    db = get_db()
    emp = db.get_by_id(employee_id)
    if not emp:
        raise HTTPException(status_code=404, detail="人员不存在")
    
    try:
        updated = db.update(employee_id, data)
        return {
            'status': 'success',
            'message': '更新成功',
            'data': updated
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"更新失败: {str(e)}")


@router.post("/api/employees/{employee_id}/update_status")
async def update_employee_status(
    employee_id: int,
    status: str = Query(..., description="新状态：在职/离职"),
    leave_date: str = Query(None, description="离职日期（YYYY-MM-DD）")
):
    """更新人员状态（在职/离职）"""
    db = get_db()
    emp = db.get_by_id(employee_id)
    if not emp:
        raise HTTPException(status_code=404, detail="人员不存在")
    
    try:
        updated = db.update(employee_id, {
            'status': status,
            'leave_date': leave_date if status == '离职' else None
        })
        return {
            'status': 'success',
            'message': f"状态已更新为：{status}",
            'data': updated
        }
    except Exception as e:
        raise HTTPException(status_code=500, detail=f"更新失败: {str(e)}")


# ── 统计端点 ──

@router.get("/api/employees/statistics")
async def get_statistics(year_month: str = Query(None, description="统计月份")):
    """获取人员统计信息
    
    返回：
    - 状态分布（在职/离职人数）
    - 社保类型分布
    - 指定月份有工资记录的人数
    """
    db = get_db()
    return db.get_statistics(year_month=year_month)

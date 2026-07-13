"""新客户范本直算路由（UR 版本）

独立路由，完全不影响老的数据库模式：
  POST /api/import_template   上传填好的范本 xlsx，一次性跑完 adapter → pipeline → renderer，
                              返回汇总 + 输出文件名（用已有 /api/download/{filename} 下载）
  POST /api/preview_template  仅跑 adapter + pipeline，不生成 Excel，用于前端预览
  GET  /api/template_info     返回范本下载链接（可选，方便前端引导用户下载模板）

第一期约束：
  - 只算当月（month_num=1，prev_cum_*=0，不落库）
  - 不依赖 SQLite，不写任何数据库
  - 不与老的 /api/import_salary 共享路径
"""
from __future__ import annotations

import os
import shutil
import uuid
from typing import Any

from fastapi import APIRouter, File, HTTPException, UploadFile
from fastapi.responses import FileResponse

from core.adapters import salary_template_adapter as template_adapter
from core.renderers import multi_channel_renderer as template_renderer
from core import template_pipeline


router = APIRouter(prefix='/api', tags=['template'])

# 与 main.py 约定同一目录（UPLOAD_DIR / OUTPUT_DIR）
_BACKEND_DIR = os.path.dirname(os.path.dirname(__file__))
UPLOAD_DIR = os.path.join(_BACKEND_DIR, 'uploads')
OUTPUT_DIR = os.path.join(_BACKEND_DIR, 'outputs')
os.makedirs(UPLOAD_DIR, exist_ok=True)
os.makedirs(OUTPUT_DIR, exist_ok=True)

# 模板文件位置（供前端下载引导）
_REPO_ROOT = os.path.dirname(_BACKEND_DIR)
TEMPLATE_FILE = os.path.join(_REPO_ROOT, 'data', 'templates', '工资输入范本.xlsx')


# ── 工具 ─────────────────────────────────────────────
def _save_upload(upload: UploadFile) -> str:
    """把上传文件落到 uploads/，返回绝对路径。"""
    filename = upload.filename or ''
    ext = os.path.splitext(filename)[1].lower()
    if ext not in ('.xlsx', '.xls'):
        raise HTTPException(status_code=400, detail='仅支持 .xlsx/.xls 格式')
    file_id = uuid.uuid4().hex[:8]
    save_path = os.path.join(UPLOAD_DIR, f'tpl_{file_id}{ext}')
    with open(save_path, 'wb') as f:
        shutil.copyfileobj(upload.file, f)
    return save_path


def _safe_stem(s: str, fallback: str) -> str:
    """生成安全的文件名（去掉 Windows 不允许的字符）。"""
    if not s:
        return fallback
    bad = '\\/:*?"<>|'
    out = ''.join('_' if c in bad else c for c in str(s))
    out = out.strip() or fallback
    return out[:40]


def _build_summary(result: dict[str, Any]) -> dict[str, Any]:
    """把 pipeline 的产出整理成前端要的汇总视图（不含员工明细逐条）。"""
    s = result.get('summary') or {}
    ci = result.get('client_info') or {}
    grouped = result.get('grouped') or []
    channels_view = []
    for ch, emps in grouped:
        external_payment = ch.get('对外付款')
        if external_payment is None:
            external_payment = ch.get('发薪方式') == '外付款'
        channels_view.append({
            '发薪地': ch.get('发薪地', ''),
            '发薪方式': ch.get('发薪方式', ''),
            '对外付款': bool(external_payment),
            '员工数': len(emps),
            '本月计税': round(sum(float(e.get('本月计税工资') or 0) for e in emps), 2),
            '个税合计': round(sum(float(e.get('个税') or 0) for e in emps), 2),
            '实发合计': round(sum(float(e.get('实发合计') or 0) for e in emps), 2),
            '月度服务费': float(ch.get('月度服务费') or 0),
            '月度残保金': float(ch.get('月度残保金') or 0),
        })

    # 员工级抽样预览（最多 30 条）
    preview = []
    for r in (result.get('results') or [])[:30]:
        preview.append({
            '姓名': r.get('姓名') or '',
            '身份证号': r.get('身份证号') or '',
            '发薪地': r.get('发薪地') or '',
            '应发合计': r.get('应发合计'),
            '本月计税工资': r.get('本月计税工资'),
            '月专项合计': r.get('月专项合计'),
            '个税': r.get('个税'),
            '实发合计': r.get('实发合计'),
        })

    return {
        'client_info': {
            '客户简称': ci.get('客户简称', ''),
            '客户全称': ci.get('客户全称', ''),
            '服务周期': ci.get('服务周期', ''),
            '服务费税率': ci.get('服务费税率'),
            '默认发薪地': ci.get('默认发薪地', ''),
        },
        'summary': s,
        'channels': channels_view,
        'employees_preview': preview,
        'specials_count': len(result.get('specials') or []),
        'warnings': result.get('warnings') or [],
        'meta': result.get('meta') or {},
    }


# ── 预览（不写文件） ──────────────────────────────────
@router.post('/preview_template')
async def preview_template(file: UploadFile = File(...)):
    """跑 adapter + pipeline，不生成 Excel，返回汇总 + 警告。"""
    save_path = _save_upload(file)
    try:
        parsed = template_adapter.read(save_path)
        result = template_pipeline.process(parsed)
        return _build_summary(result)
    except HTTPException:
        raise
    except Exception as e:
        import traceback
        traceback.print_exc()
        raise HTTPException(status_code=400, detail=str(e))
    finally:
        # 预览不保留临时文件
        try:
            os.remove(save_path)
        except OSError:
            pass


# ── 导入并渲染（写文件） ──────────────────────────────
@router.post('/import_template')
async def import_template(file: UploadFile = File(...)):
    """跑完整的 adapter → pipeline → renderer，落盘到 outputs/，返回下载文件名。"""
    save_path = _save_upload(file)
    try:
        parsed = template_adapter.read(save_path)
        result = template_pipeline.process(parsed)

        ci = result.get('client_info') or {}
        client = _safe_stem(ci.get('客户简称') or ci.get('客户全称'), 'UR')
        period = _safe_stem(ci.get('服务周期'), 'YYYYMM')
        output_name = f'{client}_{period}_UR版.xlsx'
        output_path = os.path.join(OUTPUT_DIR, output_name)
        template_renderer.render(result, output_path)

        summary = _build_summary(result)
        summary.update({
            'status': 'success',
            'output_file': output_name,
            'mode': 'template',
        })
        return summary
    except HTTPException:
        raise
    except Exception as e:
        import traceback
        traceback.print_exc()
        raise HTTPException(status_code=500, detail=str(e))
    # 保留 uploads/ 里的副本用于事后排查；与老的 import_salary 一致


# ── 模板下载引导 ─────────────────────────────────────
@router.get('/template_file')
async def download_template():
    """下载空白范本，用于新客户/新月份填表。"""
    if not os.path.exists(TEMPLATE_FILE):
        raise HTTPException(status_code=404, detail='未找到空白范本文件，请联系管理员')
    return FileResponse(
        TEMPLATE_FILE,
        filename='工资输入范本.xlsx',
        media_type='application/vnd.openxmlformats-officedocument.spreadsheetml.sheet',
    )

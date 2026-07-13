"""Excel数据读取模块 — 支持标准模板格式"""
from __future__ import annotations

import re
from .workbook_loader import open_workbook
from .social_insurance import parse_id_info


def _norm_name(v) -> str:
    if v is None:
        return ''
    return str(v).replace('\u3000', ' ').strip()

def read_workbook(path: str) -> dict:
    """读取标准模板Excel，返回结构化数据"""
    wb = open_workbook(path, read_only=True, data_only=True)
    try:
        return {
            'employees': _read_employees(wb),
            'salaries': _read_salaries(wb),
            'config': _read_config(wb),
            'manual_taxes': _read_manual_taxes(wb),
            'adjustments': _read_adjustments(wb),
        }
    finally:
        wb.close()


def _try_sheet(wb, candidates: list[str]):
    for name in candidates:
        if name in wb.sheetnames:
            return wb[name]
    return None


def _require_sheet(wb, candidates: list[str]):
    ws = _try_sheet(wb, candidates)
    if ws is None:
        raise ValueError(f"Excel 文件缺少必要 Sheet（需要其一: {candidates}），实际: {wb.sheetnames}")
    return ws

def _read_employees(wb) -> list:
    ws = _require_sheet(wb, ['①员工档案', '⑩员工档案', '员工档案', '@员工档案'])
    emps = []

    if ws.title == '①员工档案':
        for r in list(ws.iter_rows(values_only=True))[2:]:
            name = _norm_name(r[1] if len(r) > 1 else None)
            if not name:
                continue
            d = lambda i: r[i] or 0
            total = d(11) + d(12) + d(13) + d(14) + d(15) + d(16)
            parts = [f"{label}{r[i]}" for i, label in [(11, '子女'), (12, '赡养'), (13, '房贷'), (14, '房租'), (15, '教育'), (16, '婴幼')] if r[i]]
            gender, age = parse_id_info(r[2])
            emps.append({
                'seq': r[0], 'name': name, 'id_number': str(r[2] or ''),
                'phone': str(r[5] or ''), 'bank_card': str(r[6] or ''),
                'bank': r[7] or '', 'ss_type': r[8] or '', 'status': r[10] or '在职',
                'ded_total': total, 'gender': gender, 'age': age,
                'ded_children': d(11), 'ded_elderly': d(12), 'ded_loan': d(13),
                'ded_rent': d(14), 'ded_edu': d(15), 'ded_baby': d(16),
                'ded_note': f"专项:{'+'.join(parts)}={total}/月" if parts else '',
                '_from_profile': True,
            })
        return emps

    if ws.title == '⑩员工档案' or (ws.title == '员工档案' and len(list(ws.iter_rows(values_only=True))[0]) <= 12):
        for r in list(ws.iter_rows(values_only=True))[2:]:
            name = _norm_name(r[1] if len(r) > 1 else None)
            if not name:
                continue
            gender, age = parse_id_info(str(r[2] or ''))
            ded_total = r[10] or 0 if len(r) > 10 else 0
            emps.append({
                'seq': r[0], 'name': name, 'id_number': str(r[2] or ''),
                'phone': str(r[5] or ''), 'bank_card': str(r[6] or ''),
                'bank': r[7] or '', 'ss_type': r[8] or '', 'status': r[9] or '在职',
                'ded_total': ded_total, 'gender': gender, 'age': age,
                'ded_children': 0, 'ded_elderly': 0, 'ded_loan': 0,
                'ded_rent': 0, 'ded_edu': 0, 'ded_baby': 0,
                'ded_note': f"专项合计={ded_total}/月" if ded_total else '',
                '_from_profile': True,
            })
        return emps

    for r in list(ws.iter_rows(values_only=True))[2:]:
        name = _norm_name(r[1] if len(r) > 1 else None)
        if not name:
            continue
        seq = r[0]
        id_number = str(r[2] or '')
        phone = str(r[5] or '')
        bank_card = str(r[6] or '')
        bank = r[7] or ''
        ss_type = r[8] or ''
        status = r[10] or '在职'
        ded_children = r[11] or 0 if len(r) > 11 else 0
        ded_elderly = r[12] or 0 if len(r) > 12 else 0
        ded_loan = r[13] or 0 if len(r) > 13 else 0
        ded_rent = r[14] or 0 if len(r) > 14 else 0
        ded_edu = r[15] or 0 if len(r) > 15 else 0
        ded_baby = r[16] or 0 if len(r) > 16 else 0
        ded_total = r[17] or 0 if len(r) > 17 else 0
        gender, age = parse_id_info(id_number)
        emps.append({
            'seq': seq, 'name': name, 'id_number': id_number,
            'phone': phone, 'bank_card': bank_card, 'bank': bank,
            'ss_type': ss_type, 'status': status,
            'ded_total': ded_total, 'gender': gender, 'age': age,
            'ded_children': ded_children, 'ded_elderly': ded_elderly,
            'ded_loan': ded_loan, 'ded_rent': ded_rent,
            'ded_edu': ded_edu, 'ded_baby': ded_baby,
            'ded_note': f"专项:子女{ded_children}+赡养{ded_elderly}+房贷{ded_loan}+房租{ded_rent}+教育{ded_edu}+婴幼{ded_baby}={ded_total}/月" if ded_total else '',
        })
    return emps

def _read_salaries(wb) -> list:
    ws = _require_sheet(wb, ['⑥工资明细(输出)', '工资明细', '②客户原表(输入)', '原表'])
    if ws.title in ['②客户原表(输入)', '原表']:
        return [
            {'seq': r[0], 'name': _norm_name(r[1]), 'pretax': r[18] or 0, 'taxable': r[19] or 0}
            for r in list(ws.iter_rows(values_only=True))[2:] if _norm_name(r[1])
        ]
    if ws.title == '工资明细':
        return [
            {'seq': r[0], 'name': _norm_name(r[1]), 'pretax': r[7] or 0, 'taxable': r[8] or 0}
            for r in list(ws.iter_rows(values_only=True))[2:] if _norm_name(r[1])
        ]
    return [
        {'seq': r[0], 'name': _norm_name(r[1]), 'pretax': r[6] or 0, 'taxable': r[7] or 0}
        for r in list(ws.iter_rows(values_only=True))[2:] if _norm_name(r[1])
    ]

def _read_config(wb) -> dict:
    ws = _try_sheet(wb, ['⑤客户配置', '⑪客户配置'])
    if ws is None:
        return {}
    return {r[0]: r[1] for r in list(ws.iter_rows(values_only=True))[1:] if r[0]}

def _read_manual_taxes(wb) -> dict:
    ws = _try_sheet(wb, ['④工资明细(输出)'])
    if ws is None:
        return {}
    manual = {}
    for r in list(ws.iter_rows(values_only=True))[2:]:
        name = _norm_name(r[1] if len(r) > 1 else None)
        if not name:
            continue
        tax = r[8] if len(r) > 8 else None
        if not isinstance(tax, (int, float)):
            continue
        if abs(float(tax)) <= 0.001:
            continue
        manual[name] = float(tax)
    return manual

def _read_adjustments(wb) -> dict:
    adjs = {}
    ws = _try_sheet(wb, ['⑥个税调整记录', '⑫调整记录'])
    if ws is None:
        return adjs
    if ws.title == '⑥个税调整记录':
        for r in list(ws.iter_rows(values_only=True))[2:]:
            name = _norm_name(r[1] if len(r) > 1 else None)
            if name:
                adjs[name] = {'system_tax': r[3], 'actual_tax': r[4], 'reason': r[6] or ''}
        return adjs
    for r in list(ws.iter_rows(values_only=True))[2:]:
        name = _norm_name(r[1] if len(r) > 1 else None)
        if name:
            adjs[name] = {'system_tax': r[2], 'actual_tax': r[3], 'reason': r[5] or ''}
    return adjs

def inherit_ss_types(current_emps: list, prev_emps: list) -> int:
    """从上月员工继承空白的社保类型，返回填充数量"""
    prev_map = {e['name']: e['ss_type'] for e in prev_emps if e['ss_type'] and e.get('name')}
    filled = 0
    for e in current_emps:
        if not e['ss_type'] and e['name'] in prev_map:
            e['ss_type'] = prev_map[e['name']]
            filled += 1
    return filled


def read_tax_table(path: str) -> dict | None:
    wb = open_workbook(path, read_only=True, data_only=True)
    try:
        if '个税表' in wb.sheetnames:
            ws = wb['个税表']
            parsed = _parse_tax_table_sheet(ws)
            return parsed
        for name in wb.sheetnames:
            ws = wb[name]
            parsed = _parse_tax_table_sheet(ws)
            if parsed:
                return parsed
        return None
    finally:
        wb.close()


def _parse_tax_table_sheet(ws) -> dict | None:
    header = [c for c in next(ws.iter_rows(min_row=1, max_row=1, values_only=True))]
    name_col = None
    id_col = None
    cum_special_col = None
    month_cols: dict[str, dict[str, int]] = {}
    month_order: list[str] = []

    for idx, v in enumerate(header, start=1):
        if v is None:
            continue
        s = str(v).strip()
        if s == '姓名':
            name_col = idx
            continue
        if s in ('身份证', '身份证号', '身份证号码'):
            id_col = idx
            continue
        if '累计专项' in s:
            cum_special_col = idx
            continue
        m = re.match(r'^(\d{2,4})\.(\d{2})(应税|个税)$', s)
        if not m:
            continue
        yy = int(m.group(1))
        mm = int(m.group(2))
        kind = m.group(3)
        year = yy if yy >= 1000 else 2000 + yy
        month_key = f"{year:04d}{mm:02d}"
        if month_key not in month_cols:
            month_cols[month_key] = {}
            month_order.append(month_key)
        month_cols[month_key]['taxable' if kind == '应税' else 'tax'] = idx

    month_order = [m for m in month_order if month_cols.get(m, {}).get('taxable') and month_cols.get(m, {}).get('tax')]
    if not month_order:
        return None

    if name_col is None:
        name_col = 2
    if id_col is None:
        id_col = 3

    rows = {}
    order = []
    for r in ws.iter_rows(min_row=2, values_only=True):
        name = r[name_col - 1] if len(r) >= name_col else None
        if not name:
            continue
        name = str(name).strip()
        if not name:
            continue
        id_number = ''
        if len(r) >= id_col and r[id_col - 1] is not None:
            id_number = str(r[id_col - 1])
        cum_special = 0
        if cum_special_col and len(r) >= cum_special_col and isinstance(r[cum_special_col - 1], (int, float)):
            cum_special = r[cum_special_col - 1]

        taxable_map = {}
        tax_map = {}
        for mk in month_order:
            cols = month_cols[mk]
            tcol = cols['taxable']
            taxcol = cols['tax']
            tv = r[tcol - 1] if len(r) >= tcol else None
            pv = r[taxcol - 1] if len(r) >= taxcol else None
            taxable_map[mk] = tv if isinstance(tv, (int, float)) else None
            tax_map[mk] = pv if isinstance(pv, (int, float)) else None

        rows[name] = {
            'name': name,
            'id_number': id_number,
            'cum_special': cum_special,
            'taxable': taxable_map,
            'tax': tax_map,
        }
        order.append(name)

    return {'sheet': ws.title, 'months': month_order, 'rows': rows, 'order': order}

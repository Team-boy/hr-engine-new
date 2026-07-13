"""轻量级 Excel 公式求值器：用于修补 openpyxl `data_only=True` 读不到缓存值的单元格。

背景
----
openpyxl 用 ``data_only=True`` 读取的是 Excel 上次保存时写入的**缓存值**。如果用户
通过程序生成 xlsx（例如 pandas / xlsxwriter）但从未在 Excel 里手动 Ctrl+S 重算保存，
公式单元格的缓存值会是 ``None`` 或 ``0``，导致 adapter 读到错误数据。

本模块的目标是覆盖业务上常见的 90%+ 公式场景，不依赖任何外部 Excel 引擎：
- 单格引用：``=A1`` / ``=Sheet1!B2``
- 算术运算：``=A1+B1`` / ``=A1-B1`` / ``=A1*0.6`` / ``=A1/12``
- 单层嵌套：``=ROUND(A1*B1,2)`` / ``=SUM(A1:A10)`` / ``=SUM(A1,B1,C1)``
- 常数：``=100`` / ``=0.06``
- 任意算式（受限于 Python ``eval`` 安全沙箱）

不支持的公式（VLOOKUP/INDIRECT/数组公式 等）会**保留 None**，由调用方决定如何处理
（一般打 warning 并兜底）。

公开 API
--------
- ``patch_formula_cache(wb_data_only, wb_with_formula)``: 修补 ``wb_data_only`` 中
  缓存空但有公式的单元格。
- ``open_workbook_with_patch(path)``: 一站式：打开 xlsx，自动修补，返回 data_only 版。

使用方式
--------
::

    from core.formula_evaluator import open_workbook_with_patch
    wb = open_workbook_with_patch(path, read_only=False, data_only=True)

不破坏老接口；老代码继续用 ``workbook_loader.open_workbook`` 即可。
"""
from __future__ import annotations

import re
from typing import Any

from openpyxl import load_workbook
from openpyxl.utils.cell import coordinate_from_string, column_index_from_string


# ── 内部：Excel 函数映射 ──────────────────────────────────
def _excel_sum(*args) -> float:
    """SUM(): 支持任意层嵌套列表（已被 _expand_args 展开）"""
    total = 0.0
    for v in args:
        if isinstance(v, list):
            for x in v:
                total += float(x or 0)
        elif v is not None and v != '':
            try:
                total += float(v)
            except (TypeError, ValueError):
                pass
    return total


def _excel_round(value, n=0) -> float:
    """ROUND(value, n): Python 的 round 在边界值处用 banker's rounding，
    Excel 用 half-away-from-zero。这里复刻 Excel 的行为。"""
    if value is None:
        return 0.0
    v = float(value)
    n = int(n or 0)
    multiplier = 10 ** n
    if v >= 0:
        return int(v * multiplier + 0.5) / multiplier
    return -int(-v * multiplier + 0.5) / multiplier


def _excel_if(cond, a, b=0):
    return a if cond else b


def _excel_max(*args):
    flat = []
    for v in args:
        if isinstance(v, list):
            flat.extend(float(x or 0) for x in v)
        elif v is not None:
            try:
                flat.append(float(v))
            except (TypeError, ValueError):
                pass
    return max(flat) if flat else 0


def _excel_min(*args):
    flat = []
    for v in args:
        if isinstance(v, list):
            flat.extend(float(x or 0) for x in v)
        elif v is not None:
            try:
                flat.append(float(v))
            except (TypeError, ValueError):
                pass
    return min(flat) if flat else 0


_EXCEL_FUNCS: dict[str, Any] = {
    'SUM': _excel_sum,
    'ROUND': _excel_round,
    'IF': _excel_if,
    'MAX': _excel_max,
    'MIN': _excel_min,
    'INT': lambda v: int(float(v or 0)),
    'ABS': lambda v: abs(float(v or 0)),
}


# ── 公式解析 ──────────────────────────────────────────────
_RANGE_RE = re.compile(r"(?P<sheet>'?[^!']+'?!)?\$?(?P<c1>[A-Z]+)\$?(?P<r1>\d+):\$?(?P<c2>[A-Z]+)\$?(?P<r2>\d+)")
_CELL_RE = re.compile(r"(?P<sheet>'?[^!']+'?!)?\$?(?P<col>[A-Z]+)\$?(?P<row>\d+)")


def _resolve_sheet(wb, sheet_ref: str | None, default_ws):
    if not sheet_ref:
        return default_ws
    name = sheet_ref.rstrip('!').strip("'")
    if name in wb.sheetnames:
        return wb[name]
    return default_ws


def _read_cell_value(ws, coord: str):
    """从 worksheet 读单元格的 *缓存值*（不能是公式字符串）。"""
    v = ws[coord].value
    # 如果引用的也是公式，无法递归求值（避免无限循环）→ 当 0 处理
    if isinstance(v, str) and v.startswith('='):
        return None
    return v


def _expand_range(wb, default_ws, sheet_ref: str | None, c1: str, r1: int, c2: str, r2: int) -> list:
    """展开 A1:B5 形式的范围为 list 值。"""
    ws = _resolve_sheet(wb, sheet_ref, default_ws)
    col1 = column_index_from_string(c1)
    col2 = column_index_from_string(c2)
    if col1 > col2:
        col1, col2 = col2, col1
    if r1 > r2:
        r1, r2 = r2, r1
    out = []
    for r in range(r1, r2 + 1):
        for c in range(col1, col2 + 1):
            v = ws.cell(r, c).value
            if isinstance(v, str) and v.startswith('='):
                v = None
            if v is not None:
                out.append(v)
    return out


def _substitute_refs(formula: str, wb, default_ws) -> str:
    """把公式里的范围/单元格引用替换成 Python 字面量。

    例如 ``=SUM(A1:A3)+B1`` → ``SUM([1,2,3])+10``。
    """
    body = formula.lstrip('=').strip()
    # 先处理范围（两段坐标），避免被 _CELL_RE 拆开
    def _range_sub(m):
        vals = _expand_range(
            wb, default_ws, m.group('sheet'),
            m.group('c1'), int(m.group('r1')),
            m.group('c2'), int(m.group('r2'))
        )
        # 转成 Python 列表字面量
        return repr(vals)
    body = _RANGE_RE.sub(_range_sub, body)

    # 再处理单格引用
    def _cell_sub(m):
        ws = _resolve_sheet(wb, m.group('sheet'), default_ws)
        coord = f"{m.group('col')}{m.group('row')}"
        v = _read_cell_value(ws, coord)
        if v is None:
            return '0'
        if isinstance(v, str):
            # 字符串值用引号包；多数业务情况下不会走到这里
            return repr(v)
        return repr(v)
    body = _CELL_RE.sub(_cell_sub, body)
    return body


def _safe_eval(expr: str) -> Any:
    """受限 eval：只允许已知的 Excel 函数和算术。"""
    try:
        return eval(expr, {'__builtins__': {}}, _EXCEL_FUNCS)  # noqa: S307
    except Exception:  # noqa: BLE001
        return None


def evaluate_formula(formula: str, wb, default_ws) -> Any:
    """把 ``=A1+B1`` 这类公式求值。失败返回 None。"""
    if not isinstance(formula, str) or not formula.startswith('='):
        return formula
    expr = _substitute_refs(formula, wb, default_ws)
    return _safe_eval(expr)


# ── 主入口 ──────────────────────────────────────────────
def patch_formula_cache(path: str, *, verbose: bool = False) -> tuple[Any, list[str]]:
    """加载 xlsx；对缓存为 None/0 但实际是公式的单元格用简化求值器补上。

    返回：``(data_only_workbook, warnings)``。
    """
    # 公式版（保留 ``=...`` 字符串）
    wb_f = load_workbook(path, data_only=False, read_only=False)
    # 缓存值版（``data_only=True`` 看到的是 Excel 上次保存的缓存）
    wb_c = load_workbook(path, data_only=True, read_only=False)
    warnings: list[str] = []

    for sn in wb_f.sheetnames:
        ws_f = wb_f[sn]
        ws_c = wb_c[sn]
        for row in ws_f.iter_rows():
            for cell_f in row:
                v = cell_f.value
                if not isinstance(v, str) or not v.startswith('='):
                    continue
                cell_c = ws_c.cell(cell_f.row, cell_f.column)
                cv = cell_c.value
                # 只在缓存为空时补；非零数值/有意义字符串不动
                if cv is not None and cv != 0 and not (isinstance(cv, str) and cv.startswith('#')):
                    continue
                try:
                    new_val = evaluate_formula(v, wb_c, ws_c)
                except Exception:  # noqa: BLE001
                    new_val = None
                if new_val is not None:
                    cell_c.value = new_val
                    if verbose:
                        print(f'  [patch] {sn}!{cell_c.coordinate}: {v!r} → {new_val}')
                else:
                    msg = f'公式无法求值（保留空值）：{sn}!{cell_c.coordinate} = {v!r}'
                    warnings.append(msg)
                    if verbose:
                        print(f'  [skip ] {msg}')

    wb_f.close()
    return wb_c, warnings


def open_workbook_with_patch(path: str, *, verbose: bool = False):
    """一站式：打开 xlsx 并修补缺失的公式缓存。返回 data_only workbook。

    用法等价于 ``load_workbook(path, data_only=True)``，但额外修复了缓存为空的公式。
    """
    wb, _ = patch_formula_cache(path, verbose=verbose)
    return wb


__all__ = [
    'patch_formula_cache',
    'open_workbook_with_patch',
    'evaluate_formula',
]

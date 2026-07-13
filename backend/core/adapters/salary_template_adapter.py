"""新版工资输入范本适配器（UR 版本 · 拆分模式）

对应模板文件：data/templates/工资输入范本.xlsx
Sheet 结构（4 张）：
  ① 使用说明  - 仅说明，不读取
  ② 客户信息  - key-value 配置
  ③ 发薪渠道  - 维表：自发 / 外付款 / 转易优聘（支持别名）
  ④ 工资总表  - 员工级明细（1 行表头，46 列）

需求变更（2026-05）：工资总表变成客户手工填好的"结果表"，不再由系统计算：
  · 本月计税工资、个税、实发合计、实发1、实发2 全部由 Excel 直接给定
  · 社保公司小计/个人小计、社保合计（公司/个人/总）、公积金合计（公司/个人/总）由 Excel 给定
  · 专项附加扣除已从模板中移除
  · 系统职责：读取 + 校验 + 按发薪渠道拆分输出

本模块只做"读取 + 清洗 + 结构化"，不做任何业务计算。
"""
from __future__ import annotations

import re
from typing import Any

from ..salary_field_mapping import SalaryFieldMappingService
from ..workbook_loader import open_workbook


TEMPLATE_SHEETS = {'使用说明', '客户信息', '发薪渠道', '工资总表'}
# 专项扣除表（可选）。老版本模板没有这个 Sheet，所以不放进 TEMPLATE_SHEETS 做必填校验。
SPECIAL_SHEET_NAME = '专项'

# 旧范本『工资总表』的列顺序（第 1 行表头，0-based index）。
# 保留它作为兜底；正常读取优先使用下面的表头关键字识别。
COL_INDEX = {
    '姓名': 0,
    '应发合计': 1,
    # 公司侧 6 项
    '养老_公司': 2, '医疗_公司': 3, '失业_公司': 4,
    '生育_公司': 5, '工伤_公司': 6, '重大医疗_公司': 7,
    '社保公司小计': 8,
    # 个人侧 4 项（新范本去掉了『补充医疗(个人)』）
    '养老_个人': 9, '医疗_个人': 10, '失业_个人': 11, '重大医疗_个人': 12,
    '社保个人小计': 13,
    '社保补缴_公司': 14, '社保补缴_个人': 15,
    '残保金_公司': 16, '其他社保': 17,
    '社保合计_公司': 18, '社保合计_个人': 19, '社保合计': 20,
    # 公积金
    '公积金_公司': 21, '公积金_个人': 22,
    '补缴公积金_公司': 23, '补缴公积金_个人': 24,
    '公积金合计_公司': 25, '公积金合计_个人': 26, '公积金合计': 27,
    # 劳务费 / 税
    '劳务费': 28,
    '本月计税工资': 29, '个税': 30, '实发合计': 31, '实发1': 32,
    # 报税人/卡信息
    '身份证号': 33, '开户银行': 34, '开户支行': 35, '银行卡号': 36, '手机号': 37,
    # 亲属代发（新范本没有『亲属开户银行』独立列，合并写在『亲属开户支行』里）
    '实发2金额': 38,
    '亲属姓名': 39, '亲属身份证': 40, '亲属手机': 41,
    '亲属银行卡': 42, '亲属开户支行': 43,
    # 发薪地 / 备注
    '发薪地': 44, '行备注': 45,
}

_TEXT_KEYS = {
    '姓名', '身份证号', '手机号', '银行卡号', '开户银行', '开户支行',
    '发薪地', '行备注',
    '亲属姓名', '亲属身份证', '亲属手机',
    '亲属银行卡', '亲属开户支行',
}

# 老字段兼容占位：下游（pipeline / renderer）仍可能引用以下键，
# adapter 统一返回 0 或空串，保持接口向后兼容。
_LEGACY_COMPAT_DEFAULTS_NUMBER = (
    '补充医疗_个人',
    '子女教育', '赡养老人', '住房贷款', '住房租金', '继续教育', '婴幼儿',
)
_LEGACY_COMPAT_DEFAULTS_TEXT = (
    '性别', '状态', '亲属开户银行',
)

_OPTIONAL_SALARY_NUMERIC_FIELDS = (
    '服务费',
    '服务费含税',
)

_SALARY_HEADER_ALIASES = {
    '姓名': ('姓名', '报税姓名'),
    '应发合计': ('应发合计',),
    '养老_公司': ('养老公司',),
    '医疗_公司': ('医疗公司',),
    '失业_公司': ('失业公司',),
    '生育_公司': ('生育公司',),
    '工伤_公司': ('工伤公司',),
    '重大医疗_公司': ('重大医疗公司',),
    '社保公司小计': ('社保公司小计',),
    '养老_个人': ('养老个人',),
    '医疗_个人': ('医疗个人',),
    '失业_个人': ('失业个人',),
    '重大医疗_个人': ('重大医疗个人',),
    '社保个人小计': ('社保个人小计',),
    '社保补缴_公司': ('社保补缴公司',),
    '社保补缴_个人': ('社保补缴个人',),
    '残保金_公司': ('残保金公司',),
    '其他社保': ('其他社保', '其他公司', '其他社保滞纳金等'),
    '社保合计_公司': ('社保合计公司',),
    '社保合计_个人': ('社保合计个人',),
    '社保合计': ('社保合计',),
    '公积金_公司': ('公积金公司',),
    '公积金_个人': ('公积金个人',),
    '补缴公积金_公司': ('补缴公积金公司',),
    '补缴公积金_个人': ('补缴公积金个人',),
    '公积金合计_公司': ('公积金合计公司',),
    '公积金合计_个人': ('公积金合计个人',),
    '公积金合计': ('公积金合计',),
    '劳务费': ('劳务费',),
    '本月计税工资': (
        '本月计税工资',
        '本月税前工资计算个税列',
        '本月税前工资-计算个税列',
        '本月工资税前',
        '本月工资税前池州计算',
        '本月工资税前-池州计算',
    ),
    '个税': ('个税',),
    '实发合计': ('实发合计', '实发工资'),
    '实发1': ('实发1', '实发1员工本人'),
    '身份证号': ('身份证号', '报税身份证号'),
    '开户银行': ('开户银行', '实发1开户银行'),
    '开户支行': ('开户支行', '实发1开户支行信息'),
    '银行卡号': ('银行卡号', '实发1银行账号'),
    '手机号': ('手机号', '报税手机号'),
    '实发2金额': ('实发2金额', '实发2父母实发津贴'),
    '亲属姓名': ('亲属姓名', '中文姓名父母或家属信息'),
    '亲属身份证': ('亲属身份证', '身份证号码父母或家属信息'),
    '亲属手机': ('亲属手机', '手机号码父母或家属信息'),
    '亲属银行卡': ('亲属银行卡', '银行卡号父母或家属信息'),
    '亲属开户支行': ('亲属开户支行', '开户支行父母或家属信息'),
    '发薪地': ('发薪地',),
    '行备注': ('行备注', '备注'),
    '服务费': ('服务费',),
    '服务费含税': ('服务费含税', '含税服务费'),
}


def match(sheet_names) -> bool:
    """检测是否为新范本（4 张 Sheet 全齐）。"""
    return TEMPLATE_SHEETS.issubset(set(sheet_names))


# ── 值清洗 ──────────────────────────────────────────────
def _clean_text(v) -> str:
    if v is None:
        return ''
    s = str(v).replace('\u3000', ' ').strip()
    if s.endswith('.0') and s[:-2].isdigit():
        s = s[:-2]
    return s


def _norm_header(v) -> str:
    """规范化表头，兼容换行、星号、括号、横线等写法差异。"""
    s = _clean_text(v)
    s = s.replace('３', '3')
    s = s.replace('（', '(').replace('）', ')')
    s = re.sub(r'[\s\u3000*()（）_\-—/]+', '', s)
    return s


def _build_salary_column_map(
    header_row,
    *,
    use_fallback: bool = True,
    field_mapping: dict[str, str] | None = None,
) -> dict[str, int]:
    return _analyze_salary_columns(header_row, use_fallback=use_fallback, field_mapping=field_mapping)[0]


def _analyze_salary_columns(
    header_row,
    *,
    use_fallback: bool = True,
    field_mapping: dict[str, str] | None = None,
) -> tuple[dict[str, int], list[dict[str, Any]]]:
    header_index: dict[str, int] = {}
    header_positions: dict[str, list[int]] = {}
    header_values: dict[int, str] = {}
    for idx, cell in enumerate(header_row or ()):
        header_values[idx] = _clean_text(cell)
        h = _norm_header(cell)
        if h:
            header_positions.setdefault(h, []).append(idx)
        if h and h not in header_index:
            header_index[h] = idx

    col_map: dict[str, int] = {}
    details: list[dict[str, Any]] = []
    all_keys = list(COL_INDEX.keys())
    for key in _SALARY_HEADER_ALIASES:
        if key not in all_keys:
            all_keys.append(key)

    detail_by_key: dict[str, dict[str, Any]] = {}
    for key, source_header in (field_mapping or {}).items():
        positions = header_positions.get(_norm_header(source_header), [])
        if len(positions) == 1:
            idx = positions[0]
            col_map[key] = idx
            detail_by_key[key] = {
                'standard_field': key,
                'configured_source_header': source_header,
                'resolved_header': header_values.get(idx) or source_header,
                'resolved_column': idx + 1,
                'resolution_source': 'profile',
                'status': 'matched',
                'message': '',
            }
        elif len(positions) > 1:
            detail_by_key[key] = {
                'standard_field': key,
                'configured_source_header': source_header,
                'resolved_header': source_header,
                'resolved_column': None,
                'resolution_source': 'profile',
                'status': 'ambiguous',
                'message': f"实际字段 '{source_header}' 在工资总表表头中出现 {len(positions)} 次",
            }

    for key, aliases in _SALARY_HEADER_ALIASES.items():
        if key in col_map:
            continue
        for alias in aliases:
            positions = header_positions.get(_norm_header(alias), [])
            if len(positions) == 1:
                idx = positions[0]
                col_map[key] = idx
                configured = (field_mapping or {}).get(key, '')
                detail_by_key[key] = {
                    'standard_field': key,
                    'configured_source_header': configured,
                    'resolved_header': header_values.get(idx) or alias,
                    'resolved_column': idx + 1,
                    'resolution_source': 'alias',
                    'status': 'fallback_alias' if configured else 'matched',
                    'message': '',
                }
                break
            if len(positions) > 1:
                configured = (field_mapping or {}).get(key, '')
                detail_by_key[key] = {
                    'standard_field': key,
                    'configured_source_header': configured,
                    'resolved_header': alias,
                    'resolved_column': None,
                    'resolution_source': 'alias',
                    'status': 'ambiguous',
                    'message': f"实际字段 '{alias}' 在工资总表表头中出现 {len(positions)} 次",
                }
                break

    for key in all_keys:
        if key in detail_by_key:
            details.append(detail_by_key[key])
            continue
        details.append({
            'standard_field': key,
            'configured_source_header': (field_mapping or {}).get(key, ''),
            'resolved_header': '',
            'resolved_column': None,
            'resolution_source': '',
            'status': 'missing',
            'message': '',
        })

    # 极少数老文件如果没有可识别表头，保留旧固定列号兜底。
    if not col_map and use_fallback:
        fallback_map = dict(COL_INDEX)
        fallback_details = []
        for key, idx in fallback_map.items():
            fallback_details.append({
                'standard_field': key,
                'configured_source_header': (field_mapping or {}).get(key, ''),
                'resolved_header': header_values.get(idx, ''),
                'resolved_column': idx + 1,
                'resolution_source': 'fixed_column',
                'status': 'fallback_fixed_column',
                'message': '',
            })
        return fallback_map, fallback_details
    return col_map, details


def _missing_field_mapping_headers(header_row, field_mapping: dict[str, str]) -> list[tuple[str, str]]:
    header_index: dict[str, int] = {}
    for idx, cell in enumerate(header_row or ()):
        h = _norm_header(cell)
        if h and h not in header_index:
            header_index[h] = idx

    missing: list[tuple[str, str]] = []
    for key, source_header in field_mapping.items():
        if _norm_header(source_header) not in header_index:
            missing.append((key, source_header))
    return missing


def _salary_header_score(col_map: dict[str, int]) -> int:
    important = (
        '姓名', '身份证号', '应发合计', '本月计税工资', '个税',
        '实发合计', '银行卡号', '发薪地',
    )
    return sum(1 for key in important if key in col_map)


def _cell(row, idx):
    if idx is None or idx < 0 or len(row) <= idx:
        return None
    return row[idx]


def _clean_number(v):
    """把各种表格里常见的数值写法规范化成 float；空值/非法值返回 None"""
    if v is None:
        return None
    if isinstance(v, bool):
        return None
    if isinstance(v, (int, float)):
        try:
            if v != v:  # NaN
                return None
        except Exception:
            pass
        return float(v)
    s = str(v).strip()
    if s == '' or s == '-' or s.lower() == 'nan':
        return None
    neg = False
    if s.startswith('(') and s.endswith(')'):
        neg = True
        s = s[1:-1]
    s = s.replace(',', '').replace('，', '').replace(' ', '')
    try:
        f = float(s)
    except ValueError:
        return None
    return -f if neg else f


def _num_or_zero(v) -> float:
    """专门用于金额求和：空值当 0 处理"""
    n = _clean_number(v)
    return n if n is not None else 0.0


# 解析"是/否"等布尔写法，留空返回 None（让上层用默认值），无法识别也返回 None
_BOOL_TRUE = {'是', 'y', 'yes', 'true', '1', '✓', '√', '勾选', 'on', '启用'}
_BOOL_FALSE = {'否', 'n', 'no', 'false', '0', '×', 'x', '关闭', 'off', '禁用', '不'}


def _parse_optional_bool(v) -> bool | None:
    """把 Excel 单元格值解析为布尔；留空 / 不识别 → None。"""
    if v is None:
        return None
    if isinstance(v, bool):
        return v
    if isinstance(v, (int, float)):
        return bool(v)
    s = _clean_text(v).lower()
    if not s:
        return None
    if s in _BOOL_TRUE:
        return True
    if s in _BOOL_FALSE:
        return False
    return None


# ── 各 Sheet 解析 ──────────────────────────────────────
def _read_client_info(ws) -> dict[str, Any]:
    """客户信息：第 1 行表头，第 2 行起 key-value"""
    info: dict[str, Any] = {}
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        if not row:
            continue
        key = _clean_text(row[0]) if len(row) > 0 else ''
        if not key:
            continue
        key = key.replace(' *', '').strip()
        val = row[1] if len(row) > 1 else None
        if val is None:
            continue
        if key == '服务费税率':
            if isinstance(val, str) and val.endswith('%'):
                try:
                    info[key] = float(val[:-1].strip()) / 100
                except ValueError:
                    info[key] = None
            else:
                info[key] = _clean_number(val)
        elif key == '转易优聘开票税率':
            if isinstance(val, str) and val.endswith('%'):
                try:
                    info[key] = float(val[:-1].strip()) / 100
                except ValueError:
                    info[key] = None
            else:
                info[key] = _clean_number(val)
        elif key == '默认劳务费':
            info[key] = _clean_number(val)
        elif key == '转易优聘服务费单价':
            info[key] = _clean_number(val)
        else:
            info[key] = _clean_text(val) if isinstance(val, str) else val
    return info


_ALIAS_SEP_CHARS = '|;；,，/\n'


def _split_aliases(raw) -> list[str]:
    """把『别名』单元格按 | ; ； , ， / 换行 切分，去空去重保序。"""
    if raw is None:
        return []
    s = str(raw).replace('\u3000', ' ').strip()
    if not s:
        return []
    buf = ''
    parts: list[str] = []
    for ch in s:
        if ch in _ALIAS_SEP_CHARS:
            if buf.strip():
                parts.append(buf.strip())
            buf = ''
        else:
            buf += ch
    if buf.strip():
        parts.append(buf.strip())
    seen: set[str] = set()
    out: list[str] = []
    for p in parts:
        if p not in seen:
            seen.add(p)
            out.append(p)
    return out


def _read_channels(ws) -> list[dict[str, Any]]:
    """发薪渠道维表：第 1 行列名。

    可选的『别名』列：按 | ; ； , ， / 换行 分隔，员工『发薪地』在主名或任一别名命中即算合法。
    可选的『合并组』『输出简称』：用户可手填；否则 adapter 自动推断。
    可选的『对外付款』列：控制输出 Sheet 名是否加『对外付款-』前缀。
    """
    columns = [
        ('发薪地', 0), ('发薪方式', 1), ('收款户名', 2),
        ('收款账号', 3), ('开户行', 4), ('打款截止', 5),
        ('月度服务费', 6), ('月度残保金', 7), ('备注', 8),
    ]

    alias_col_idx: int | None = None
    group_col_idx: int | None = None
    short_col_idx: int | None = None
    tmpl_col_idx: int | None = None
    pay_col_idx: int | None = None       # 生成付款单
    invoice_col_idx: int | None = None   # 生成开票单
    request_col_idx: int | None = None   # 生成发放申请
    detail_col_idx: int | None = None    # 生成明细
    tax_col_idx: int | None = None       # 包含个税（控制费用明细里是否单独列一行个税）
    external_col_idx: int | None = None  # 对外付款（控制输出 Sheet 命名前缀）
    header_iter = list(ws.iter_rows(min_row=1, max_row=1, values_only=True))
    if header_iter:
        for col_idx, cell in enumerate(header_iter[0]):
            h = _clean_text(cell)
            if '别名' in h:
                alias_col_idx = col_idx
            elif '合并组' in h:
                group_col_idx = col_idx
            elif '输出简称' in h or '简称' in h:
                short_col_idx = col_idx
            elif '付款单模板' in h or ('模板' in h and '付款' in h):
                tmpl_col_idx = col_idx
            elif '生成付款单' in h:
                pay_col_idx = col_idx
            elif '生成开票' in h or '生成开票单' in h:
                invoice_col_idx = col_idx
            elif '生成发放申请' in h or '生成申请' in h:
                request_col_idx = col_idx
            elif '生成明细' in h:
                detail_col_idx = col_idx
            elif '包含个税' in h or '含个税' in h or ('个税' in h and '行' not in h and '总表' not in h):
                tax_col_idx = col_idx
            elif '对外付款' in h:
                external_col_idx = col_idx

    result: list[dict[str, Any]] = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        if not row:
            continue
        name = _clean_text(row[0]) if len(row) > 0 else ''
        if not name:
            continue
        rec: dict[str, Any] = {}
        for key, idx in columns:
            raw = row[idx] if len(row) > idx else None
            if key in ('月度服务费', '月度残保金'):
                rec[key] = _num_or_zero(raw)
            else:
                rec[key] = _clean_text(raw)
        if alias_col_idx is not None and len(row) > alias_col_idx:
            rec['别名'] = _split_aliases(row[alias_col_idx])
        else:
            rec['别名'] = []
        if group_col_idx is not None and len(row) > group_col_idx:
            rec['合并组'] = _clean_text(row[group_col_idx])
        else:
            rec['合并组'] = ''
        if short_col_idx is not None and len(row) > short_col_idx:
            rec['输出简称'] = _clean_text(row[short_col_idx])
        else:
            rec['输出简称'] = ''
        if tmpl_col_idx is not None and len(row) > tmpl_col_idx:
            rec['付款单模板'] = _clean_text(row[tmpl_col_idx])
        else:
            rec['付款单模板'] = ''
        # 4 个输出 sheet 开关：True/False/None（None=留空，由 renderer 用默认值）
        rec['生成付款单'] = (
            _parse_optional_bool(row[pay_col_idx])
            if pay_col_idx is not None and len(row) > pay_col_idx
            else None
        )
        rec['生成开票单'] = (
            _parse_optional_bool(row[invoice_col_idx])
            if invoice_col_idx is not None and len(row) > invoice_col_idx
            else None
        )
        rec['生成发放申请'] = (
            _parse_optional_bool(row[request_col_idx])
            if request_col_idx is not None and len(row) > request_col_idx
            else None
        )
        rec['生成明细'] = (
            _parse_optional_bool(row[detail_col_idx])
            if detail_col_idx is not None and len(row) > detail_col_idx
            else None
        )
        rec['包含个税'] = (
            _parse_optional_bool(row[tax_col_idx])
            if tax_col_idx is not None and len(row) > tax_col_idx
            else None
        )
        rec['对外付款'] = (
            _parse_optional_bool(row[external_col_idx])
            if external_col_idx is not None and len(row) > external_col_idx
            else None
        )
        t = rec.get('发薪方式', '')
        if t not in ('自发', '外付款', '转易优聘', '转顾问'):
            rec['_warning'] = f"发薪方式取值异常: '{t}'，请检查"
        result.append(rec)
    return result


# ── 合并组 / 输出简称 自动推断 ──────────────────────
def _infer_channel_grouping(channels: list[dict[str, Any]]) -> None:
    """当用户没在 Excel 手填『合并组』『输出简称』时，按规则自动推断。

    规则：
    1. 发薪方式=自发：合并组='自发'，简称=去除公司后缀后的短名；
       若员工数 > 0 的那条 & 公司全称就是客户的，简称给一个通用『本公司』。
    2. 发薪方式=外付款：按主名里『-』前缀分组（『社保通-哈尔滨』 → 合并组=『社保通』）；
       若没破折号，自成一组（合并组=主名）。简称=主名去空白，便于 Sheet 展示。
    3. 发薪方式=转易优聘：所有条目强制并到『转易优聘』同一组（共享 1 个付款/开票）。
       发薪方式=转顾问：不自动补合并组；只有用户手填相同合并组才合并，否则按发薪地各自拆分。
       简称=去掉常见前缀后的城市名（没匹配到前缀就用主名）。
    """
    transfer_consultant_names = {
        (c.get('发薪地') or '').strip()
        for c in channels
        if (c.get('发薪方式') or '').strip() == '转顾问'
    }

    for c in channels:
        name = (c.get('发薪地') or '').strip()
        mode = (c.get('发薪方式') or '').strip()
        group = (c.get('合并组') or '').strip()
        short = (c.get('输出简称') or '').strip()

        if mode == '自发':
            if not group:
                c['合并组'] = '自发'
            if not short:
                # 把公司后缀去掉，并取容易识别的短名
                s = name
                for suf in ('服务外包有限公司', '人力资源有限公司', '有限公司', '分公司'):
                    if s.endswith(suf):
                        s = s[: -len(suf)]
                        break
                # 取前两个汉字作为短名（"池州创铭景宏" → "池州"）
                # 规则：取去掉公司字后的前 2 个中文字符，若过短再回退
                if len(s) >= 4:
                    s = s[:2]
                c['输出简称'] = s or name[:4]
        elif mode == '外付款':
            if not group:
                if '-' in name:
                    c['合并组'] = name.split('-', 1)[0]
                else:
                    # 无破折号：去掉『落地发薪』『发薪』后缀作为合并组
                    g = name
                    for suf in ('落地发薪', '发薪'):
                        if g.endswith(suf):
                            g = g[: -len(suf)]
                            break
                    c['合并组'] = g or name
            if not short:
                # 『小友落地发薪』 → 『小友』；『社保通-哈尔滨』 → 『社保通哈尔滨』
                s = name.replace(' ', '')
                if '落地发薪' in s:
                    s = s.replace('落地发薪', '')
                s = s.replace('-', '')
                c['输出简称'] = s or name
        elif mode in ('转易优聘', '转顾问'):
            if mode == '转易优聘' and not group:
                c['合并组'] = mode
            if (
                mode == '转顾问'
                and group
                and group != name
                and group in transfer_consultant_names
            ):
                c['合并组'] = ''
            if not short:
                s = name
                # 去掉常见前缀
                for pre in ('池州', '上海易优聘人力资源有限公司'):
                    if s.startswith(pre):
                        s = s[len(pre):]
                        break
                # 去『分公司』后缀
                if s.endswith('分公司'):
                    s = s[:-3]
                c['输出简称'] = s.strip() or name
        else:
            if not group:
                c['合并组'] = mode or '其他'
            if not short:
                c['输出简称'] = name


def _read_salaries_with_mapping_details(
    ws,
    field_mapping: dict[str, str] | None = None,
) -> tuple[list[dict[str, Any]], list[dict[str, Any]]]:
    """工资总表：自动识别列名行，列名下一行起是数据。

    读取时按表头关键字定位列，兼容 UR 46 列范本和紫朵 49 列范本。
    """
    result: list[dict[str, Any]] = []
    rows = list(ws.iter_rows(values_only=True))

    header_idx = None
    col_map: dict[str, int] = {}
    mapping_details: list[dict[str, Any]] = []
    best_score = -1
    # 范本可能有一行分组标题 + 一行真实字段标题；只扫描前几行，避免误把数据行当表头。
    for idx, row in enumerate(rows[:10]):
        candidate, candidate_details = _analyze_salary_columns(row, use_fallback=False, field_mapping=field_mapping)
        score = _salary_header_score(candidate)
        if score > best_score:
            best_score = score
            header_idx = idx
            col_map = candidate
            mapping_details = candidate_details

    if header_idx is None or ('姓名' not in col_map and '身份证号' not in col_map):
        header_idx = 0
        col_map, mapping_details = _analyze_salary_columns(rows[0] if rows else (), field_mapping=field_mapping)
        if '姓名' not in col_map and '身份证号' not in col_map:
            raise ValueError('工资总表列识别异常：未找到「姓名/报税姓名」或「身份证号/报税身份证号」列')

    for row in rows[header_idx + 1:]:
        if not row:
            continue
        # 识别空行：姓名和身份证号都为空视为结束
        name = _clean_text(_cell(row, col_map.get('姓名')))
        idn = _clean_text(_cell(row, col_map.get('身份证号')))
        if not name and not idn:
            continue
        # 兜底：合计行（『合计』/『汇总』开头）直接跳过
        if name and (name.startswith('合计') or name.startswith('汇总')):
            continue
        rec: dict[str, Any] = {}
        # 完全按表头识别到的列读；表头里没有的字段 → 留空 / 0，不再回退到固定列号
        # 这样新范本（多了「序号」「员工工号」前置列）和老范本都能正确读取
        for key in list(COL_INDEX) + list(_OPTIONAL_SALARY_NUMERIC_FIELDS):
            idx = col_map.get(key)
            raw = _cell(row, idx) if idx is not None else None
            if key in _TEXT_KEYS:
                rec[key] = _clean_text(raw)
            else:
                rec[key] = _clean_number(raw)
        service_column_present = '服务费' in col_map or '服务费含税' in col_map
        rec['_服务费字段存在'] = service_column_present
        if service_column_present:
            rec['_服务费字段名'] = '服务费' if '服务费' in col_map else '服务费含税'
            if rec.get('服务费') is None and rec.get('服务费含税') is not None:
                rec['服务费'] = rec.get('服务费含税')
        else:
            rec['_服务费字段名'] = ''
        # 老字段兼容占位（pipeline / renderer 里仍可能引用）
        for k in _LEGACY_COMPAT_DEFAULTS_NUMBER:
            rec.setdefault(k, 0.0)
        for k in _LEGACY_COMPAT_DEFAULTS_TEXT:
            rec.setdefault(k, '')
        result.append(rec)
    return result, mapping_details


def _read_salaries(ws, field_mapping: dict[str, str] | None = None) -> list[dict[str, Any]]:
    return _read_salaries_with_mapping_details(ws, field_mapping)[0]


def read_salary_headers(path: str) -> list[str]:
    """Return the actual header row from the uploaded salary workbook."""
    wb = open_workbook(path, read_only=True, data_only=True)
    try:
        sheet_name = '工资总表' if '工资总表' in wb.sheetnames else '工资总表原表'
        if sheet_name not in wb.sheetnames:
            return []
        ws = wb[sheet_name]
        rows = list(ws.iter_rows(values_only=True))
        if not rows:
            return []
        best_idx = 0
        best_score = -1
        for idx, row in enumerate(rows[:10]):
            candidate = _build_salary_column_map(row, use_fallback=False)
            score = _salary_header_score(candidate)
            if score > best_score:
                best_idx = idx
                best_score = score
        header_row = list(rows[best_idx])
        last_col = 0
        for idx, value in enumerate(header_row):
            if _clean_text(value):
                last_col = idx + 1
        return [_clean_text(value) for value in header_row[:last_col]]
    finally:
        wb.close()


def _field_profile_warnings(
    ws,
    field_mapping: dict[str, str],
    profile_name: str,
) -> list[str]:
    if not field_mapping or not profile_name:
        return []
    rows = list(ws.iter_rows(values_only=True))
    if not rows:
        return []

    header_idx = None
    header_row = None
    best_score = -1
    for idx, row in enumerate(rows[:10]):
        candidate = _build_salary_column_map(row, use_fallback=False, field_mapping=field_mapping)
        score = _salary_header_score(candidate)
        if score > best_score:
            best_score = score
            header_idx = idx
            header_row = row

    if header_idx is None or header_row is None:
        return []

    missing = _missing_field_mapping_headers(header_row, field_mapping)
    if not missing:
        return []

    required = {
        '姓名', '身份证号', '应发合计', '本月计税工资',
        '个税', '实发合计', '发薪地',
    }
    parts = [
        f'{canonical}->{source}'
        for canonical, source in missing
        if canonical in required
    ]
    if not parts:
        return []
    return [
        f"工资字段规范 [{profile_name}] 中以下映射字段未在工资总表表头找到：{', '.join(parts)}"
    ]


def _actual_suspicious_field_mapping_warnings(
    field_mapping_details: list[dict[str, Any]],
    profile_name: str,
) -> list[str]:
    if not field_mapping_details or not profile_name:
        return []
    warnings: list[str] = []
    for detail in field_mapping_details:
        status = _clean_text(detail.get('status'))
        if status == 'missing':
            continue
        standard = _clean_text(detail.get('standard_field'))
        resolved = _clean_text(detail.get('resolved_header'))
        if not standard or not resolved:
            continue
        if ('重大医疗' in standard and '公积金' in resolved) or ('公积金' in standard and '重大医疗' in resolved):
            warnings.append(f"工资字段规范 [{profile_name}] 当前上传实际命中可疑映射：{standard}->{resolved}")
    return warnings


# ── 专项扣除（可选 Sheet） ────────────────────────────
_SPECIAL_FIELDS = [
    ('姓名', 0),
    ('身份证', 1),
    ('子女教育', 2),
    ('赡养老人', 3),
    ('住房贷款利息', 4),
    ('住房租金', 5),
    ('继续教育', 6),
    ('婴幼儿', 7),        # 『3岁以下婴幼儿照护』→ 归一到『婴幼儿』方便老字段兼容
    ('累积扣除', 8),
]


def _read_specials(ws) -> list[dict[str, Any]]:
    """专项扣除表：第 1 行列名。空行/合计行跳过。"""
    result: list[dict[str, Any]] = []
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i == 0:
            continue
        if not row:
            continue
        name = _clean_text(row[0]) if len(row) > 0 else ''
        idn = _clean_text(row[1]) if len(row) > 1 else ''
        if not name and not idn:
            continue
        if name and (name.startswith('合计') or name.startswith('汇总')):
            continue
        rec: dict[str, Any] = {}
        for key, idx in _SPECIAL_FIELDS:
            raw = row[idx] if len(row) > idx else None
            if key in ('姓名', '身份证'):
                rec[key] = _clean_text(raw)
            else:
                rec[key] = _num_or_zero(raw)
        result.append(rec)
    return result


def _apply_specials_to_salaries(
    salaries: list[dict[str, Any]],
    specials: list[dict[str, Any]],
) -> list[str]:
    """把『专项』表按身份证优先、姓名兜底 匹配回填到员工记录里。

    - 命中：把 6 项专项 + 累积扣除 写到员工记录（老字段兼容键名：
      子女教育 / 赡养老人 / 住房贷款 / 住房租金 / 继续教育 / 婴幼儿 / 月专项合计）
    - 未命中：返回 warning 文案
    """
    warnings: list[str] = []
    if not specials:
        return warnings

    by_id: dict[str, dict[str, Any]] = {}
    by_name: dict[str, list[dict[str, Any]]] = {}
    for s in salaries:
        idn = (s.get('身份证号') or '').strip()
        name = (s.get('姓名') or '').strip()
        if idn:
            by_id[idn] = s
        if name:
            by_name.setdefault(name, []).append(s)

    for i, sp in enumerate(specials, start=1):
        idn = sp.get('身份证', '').strip()
        name = sp.get('姓名', '').strip()
        target: dict[str, Any] | None = None
        matched_by = ''
        if idn and idn in by_id:
            target = by_id[idn]
            matched_by = '身份证'
        elif name and name in by_name:
            candidates = by_name[name]
            if len(candidates) == 1:
                target = candidates[0]
                matched_by = '姓名'
            else:
                warnings.append(
                    f"专项第{i}行 [{name}/{idn}] 姓名在工资总表里有 {len(candidates)} 条重名，无法唯一匹配，请在专项表填身份证"
                )
                continue
        if target is None:
            warnings.append(
                f"专项第{i}行 [{name}/{idn}] 在工资总表中未找到对应员工"
            )
            continue

        target['子女教育'] = sp.get('子女教育', 0) or 0
        target['赡养老人'] = sp.get('赡养老人', 0) or 0
        target['住房贷款'] = sp.get('住房贷款利息', 0) or 0
        target['住房租金'] = sp.get('住房租金', 0) or 0
        target['继续教育'] = sp.get('继续教育', 0) or 0
        target['婴幼儿'] = sp.get('婴幼儿', 0) or 0
        # 『累积扣除』若缺失则自动求和 6 项
        cum = sp.get('累积扣除', 0) or 0
        if not cum:
            cum = (target['子女教育'] + target['赡养老人'] + target['住房贷款']
                   + target['住房租金'] + target['继续教育'] + target['婴幼儿'])
        target['月专项合计'] = cum
        target['_专项匹配'] = matched_by
    return warnings


# ── 对外接口 ──────────────────────────────────────────
def read(
    path: str,
    field_profile: str | None = None,
    cooperation_field_profile: str | None = None,
    field_mapping_service: SalaryFieldMappingService | None = None,
) -> dict[str, Any]:
    """解析范本 Excel，返回统一数据结构。

    返回::

        {
          'client_info': {...},
          'channels':    [...],
          'salaries':    [...],
          'warnings':    [...],
        }
    """
    wb = open_workbook(path, read_only=True, data_only=True)
    try:
        sheet_names = wb.sheetnames
        if not match(sheet_names):
            raise ValueError(f'不是新范本格式，缺少必需 Sheet：{TEMPLATE_SHEETS - set(sheet_names)}')

        client_info = _read_client_info(wb['客户信息'])
        field_mapping_service = field_mapping_service or SalaryFieldMappingService()
        field_profile_result = field_mapping_service.resolve_profile(
            client_info,
            field_profile,
            cooperation_field_profile,
        )
        field_mapping = (
            field_mapping_service.get_mapping(field_profile_result.selected)
            if field_profile_result.matched else {}
        )
        channels = _read_channels(wb['发薪渠道'])
        _infer_channel_grouping(channels)
        salary_sheet = wb['工资总表']
        salaries, field_mapping_details = _read_salaries_with_mapping_details(salary_sheet, field_mapping)
        if not salaries and '工资总表原表' in sheet_names:
            salary_sheet = wb['工资总表原表']
            salaries, field_mapping_details = _read_salaries_with_mapping_details(salary_sheet, field_mapping)
        specials = _read_specials(wb[SPECIAL_SHEET_NAME]) if SPECIAL_SHEET_NAME in sheet_names else []

        default_channel = client_info.get('默认发薪地', '')
        default_service_fee = client_info.get('默认劳务费')

        alias_to_primary: dict[str, str] = {}
        for c in channels:
            primary = c.get('发薪地', '')
            if not primary:
                continue
            alias_to_primary[primary] = primary
            payee = c.get('收款户名', '')
            if payee:
                alias_to_primary.setdefault(payee, primary)
            for a in c.get('别名', []) or []:
                alias_to_primary.setdefault(a, primary)

        warnings: list[str] = []
        if field_profile_result.requested and not field_profile_result.matched:
            warnings.append(f"工资字段规范 [{field_profile_result.requested}] 未在规范字段中找到，已使用系统字段别名兜底")
        warnings.extend(_field_profile_warnings(
            salary_sheet,
            field_mapping,
            field_profile_result.selected,
        ))
        warnings.extend(_actual_suspicious_field_mapping_warnings(
            field_mapping_details,
            field_profile_result.selected,
        ))

        # —— 公式缓存修补（可选，最小代价覆盖 90% 常见公式）
        # 当输入 xlsx 是程序生成的（pandas/xlsxwriter）或者用户从未在 Excel
        # 里 Ctrl+S 重算保存时，公式单元格的 *缓存值* 会是 None 或 0，
        # 上面用 ``data_only=True`` 读到的就是这些空值。
        # 这里检测「工资总表 / 专项」里有没有这种缺失公式，命中就用一个简化求
        # 值器修补，并把修补后的值合并回 ``salaries`` / ``specials``。
        try:
            patched_salaries, patched_specials, patch_warnings = _patch_formula_values(
                path, salaries, specials, sheet_names, field_mapping,
            )
            if patch_warnings:
                warnings.extend(patch_warnings)
            if patched_salaries is not None:
                salaries = patched_salaries
            if patched_specials is not None:
                specials = patched_specials
        except Exception as exc:  # noqa: BLE001
            # 修补失败不应阻塞主流程，记录 warning
            warnings.append(f'公式缓存自动修补失败（保持原值）：{exc}')

        for idx, s in enumerate(salaries, start=1):
            if not s.get('发薪地'):
                s['发薪地'] = default_channel
                if default_channel:
                    s['发薪地_来源'] = 'file_default'
            raw_channel = s.get('发薪地') or ''
            if raw_channel:
                primary = alias_to_primary.get(raw_channel)
                if primary is None:
                    warnings.append(
                        f"第{idx}行 [{s.get('姓名')}/{s.get('身份证号')}] 发薪地 '{raw_channel}' 未在发薪渠道中定义"
                    )
                else:
                    if raw_channel != primary:
                        s['发薪地_原值'] = raw_channel
                        s['发薪地'] = primary
            if s.get('劳务费') is None and default_service_fee is not None:
                s['劳务费'] = default_service_fee
            if (s.get('实发2金额') or 0) > 0 and not s.get('亲属身份证'):
                warnings.append(
                    f"第{idx}行 [{s.get('姓名')}] 填了实发2金额={s['实发2金额']} 但缺亲属身份证号"
                )

        # 把专项扣除回填到员工记录里（按身份证 > 姓名 匹配）
        warnings.extend(_apply_specials_to_salaries(salaries, specials))

        return {
            'client_info': client_info,
            'channels': channels,
            'salaries': salaries,
            'specials': specials,
            'field_profile': field_profile_result.as_dict(),
            'field_mapping_details': field_mapping_details,
            'warnings': warnings,
        }
    finally:
        wb.close()


def read_client_info(path: str) -> dict[str, Any]:
    wb = open_workbook(path, read_only=True, data_only=True)
    try:
        sheet_names = wb.sheetnames
        if '客户信息' not in sheet_names:
            raise ValueError('不是新范本格式，缺少必需 Sheet：客户信息')
        return _read_client_info(wb['客户信息'])
    finally:
        wb.close()


# ── 公式缓存修补 helper ─────────────────────────────────
def _patch_formula_values(
    path: str,
    salaries: list[dict[str, Any]],
    specials: list[dict[str, Any]],
    sheet_names: list[str],
    field_mapping: dict[str, str] | None = None,
) -> tuple[list[dict[str, Any]] | None, list[dict[str, Any]] | None, list[str]]:
    """检测并修补 ``data_only=True`` 读不到缓存值的公式单元格。

    实现策略
    --------
    1. 用 :mod:`core.formula_evaluator` 把 xlsx 里所有公式格的缺失缓存补上
    2. 用同样的 ``_read_salaries`` / ``_read_specials`` 重新解析一次
    3. 如果两次解析存在差异，返回新版数据；没有差异返回 None（让上层保持原值）

    返回
    ----
    ``(new_salaries_or_none, new_specials_or_none, warnings)``
    """
    # 延迟导入，避免无关路径触发依赖
    try:
        from ..formula_evaluator import patch_formula_cache
    except ImportError:
        return None, None, ['formula_evaluator 模块导入失败，跳过公式修补']

    wb_patched, eval_warnings = patch_formula_cache(path)
    eval_warnings = [
        w for w in (eval_warnings or [])
        if '：使用说明!' not in w and ':使用说明!' not in w
    ]
    try:
        new_salaries = _read_salaries(wb_patched['工资总表'], field_mapping)
        if not new_salaries and '工资总表原表' in sheet_names:
            new_salaries = _read_salaries(wb_patched['工资总表原表'], field_mapping)
        new_specials = (
            _read_specials(wb_patched[SPECIAL_SHEET_NAME])
            if SPECIAL_SHEET_NAME in sheet_names else []
        )
    finally:
        wb_patched.close()

    # 看哪些字段被修补了 → 用作 warning 信息
    diff_warnings: list[str] = []
    salaries_changed = False
    if len(new_salaries) == len(salaries):
        for i, (old, new) in enumerate(zip(salaries, new_salaries)):
            for k, nv in new.items():
                ov = old.get(k)
                if ov != nv and (ov is None or ov == 0) and nv is not None and nv != 0:
                    salaries_changed = True
                    if len(diff_warnings) < 10:
                        diff_warnings.append(
                            f"工资总表 row{i+1} 字段「{k}」缓存为空，已用公式自动补值={nv}"
                            f"（员工：{new.get('姓名') or '?'}）"
                        )
    else:
        # 行数不同的情况一般是分行差异，整体替换更稳
        salaries_changed = True

    specials_changed = False
    if len(new_specials) == len(specials):
        for i, (old, new) in enumerate(zip(specials, new_specials)):
            for k, nv in new.items():
                ov = old.get(k)
                if ov != nv and (ov is None or ov == 0) and nv is not None and nv != 0:
                    specials_changed = True
                    break
    else:
        specials_changed = True

    return (
        new_salaries if salaries_changed else None,
        new_specials if specials_changed else None,
        diff_warnings + (eval_warnings if eval_warnings else []),
    )

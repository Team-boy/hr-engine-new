"""UR 版本范本输出 Excel 渲染器（严格对齐 UR-202512 样本结构）。

输入：template_pipeline.process() 的结果
输出结构（18 Sheet，随渠道增减）：
  1.  汇总               - 全员汇总
  2.  付款通知           - 客户侧付款汇总
  3.  工资总表           - 员工级完整明细（应发/社保分项/公积金/专项/个税/实发）
  4.  专项               - 专项扣除明细（有则加）
  5.  个税总表           - 员工级应税/个税
  6.  对外付款-{合并组}          付款单
      对外付款-{合并组}发放明细    发放明细（同组多个渠道合并）
  7.  池州发放申请 / 池州发放明细（自发）
  8.  转易优聘/转顾问默认只出分公司发放申请、明细；显式勾选时才出付款/开票
  9.  {分公司}发放申请 / {分公司}发放明细；转顾问分公司表名前加“转”

严格遵守约束：
- 不使用 core/excel_writer.py（老客户 13 Sheet 输出原样保留）
- 不依赖数据库
- 不改 pipeline 的输出结构
"""
from __future__ import annotations

import datetime as _dt
import os
import re as _re
from copy import copy
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Alignment, Border, Font, PatternFill, Side
from openpyxl.utils import get_column_letter


# ── 样本表单模板 ─────────────────────────────────
# 『发放申请』『付款单』所有变体都共享这张表单布局（样式、合并单元格、列宽、
# 字体、边框、签字栏等）。程序只负责按坐标把数据填进去。
_SAMPLE_PATH = os.path.join(
    os.path.dirname(__file__), '..', '..', '..', 'data', 'templates',
    'ur_output_sample.xlsx',
)
_SAMPLE_PATH = os.path.abspath(_SAMPLE_PATH)
_FORM_SHEET_NAME = '示例表单'
_NOTICE_SHEET_NAME = '付款通知'
_YIYOUPIN_SHEET_NAME = '转易优聘开票模板'
_SHEBAOTONG_SHEET_NAME = '社保通模板'

# 用户可在『发薪渠道』的「付款单模板」列里指定的模板 sheet 名，全部都来自
# data/templates/ur_output_sample.xlsx。其它名字会被忽略（回退到示例表单）。
_AVAILABLE_PAYMENT_TEMPLATES = {
    _FORM_SHEET_NAME,            # 通用付款单/发放申请
    _SHEBAOTONG_SHEET_NAME,      # 社保通专用
    _YIYOUPIN_SHEET_NAME,        # 转易优聘开票专用
    _NOTICE_SHEET_NAME,          # 付款通知首页
}


def _resolve_group_template(group: dict, default: str = _FORM_SHEET_NAME,
                            warnings: list[str] | None = None) -> str:
    """从合并组的子渠道里读取『付款单模板』字段，返回最终使用的模板 sheet 名。

    规则（优先级从高到低）：
    1. 组内任何子渠道写了合法的模板名（在 _AVAILABLE_PAYMENT_TEMPLATES 中）→ 用它
    2. 写了但拼错了 → 打 warning 后回退 default
    3. 都为空 → 用 default
    """
    chosen = ''
    bad_value = ''
    for ch, _ in group.get('channels', []):
        v = (ch.get('付款单模板') or '').strip()
        if not v:
            continue
        if v in _AVAILABLE_PAYMENT_TEMPLATES:
            chosen = v
            break
        bad_value = v
    if chosen:
        return chosen
    if bad_value and warnings is not None:
        warnings.append(
            f"合并组『{group.get('key', '?')}』的「付款单模板」='{bad_value}' "
            f"不在可用模板列表 {sorted(_AVAILABLE_PAYMENT_TEMPLATES)} 中，已回退到『{default}』"
        )
    return default


# ── 4 类输出表的合并组级开关 ─────────────────────────
# 当用户在『发薪渠道』里没填这 4 列时，按发薪方式给一组合理默认值
_GROUP_FLAG_DEFAULTS = {
    # mode → (付款单, 开票单, 发放申请, 明细)
    '自发':       (False, False, True,  True),
    '外付款':     (True,  False, False, True),
    '转易优聘':   (False, False, True,  True),
    '转顾问':     (False, False, True,  True),
}
_DEFAULT_GROUP_FLAGS = (False, False, False, True)

_INTERNAL_TRANSFER_MODES = {'转易优聘', '转顾问'}
_DEFAULT_FORM_HEADER_COMPANY = '池州创铭景宏服务外包有限公司'
_RUIYUAN_FORM_HEADER_COMPANY = '睿远人力资源顾问（上海）有限公司'
_YIYOUPIN_LOCATION_PREFIX = '上海易优聘人力资源有限公司'
_YIYOUPIN_TITLE_COMPANY = '上海易优聘人力资源有限公司'


def _is_yiyoupin_group(group: dict | None) -> bool:
    if not group:
        return False
    values = [group.get('key'), group.get('mode')]
    values.extend((ch or {}).get('合并组') for ch, _ in group.get('channels', []))
    return any('易优聘' in str(v or '') for v in values)


def _form_header_company_for_channel(ch: dict | None) -> str:
    """按发薪地决定表单第一行公司名称。

    命名规则（与需求 R7 对齐）：
      规则一：发薪地形如 ``上海易优聘人力资源有限公司XXX分公司`` ⇒ A1 = 原值
      规则二：发薪地以 ``顾问`` 开头（如 ``顾问西安分``） ⇒ A1 = ``睿远人力资源顾问（上海）有限公司``
      规则三：其它（含自发/外付款/未匹配前两条） ⇒ A1 = ``池州创铭景宏服务外包有限公司``
    """
    location = str((ch or {}).get('发薪地') or '').strip()
    if location.startswith(_YIYOUPIN_LOCATION_PREFIX) and '分公司' in location:
        # 规则一：原样返回（含 "上海易优聘人力资源有限公司XXX分公司" 全称）
        return location
    if location.startswith('顾问'):
        # 规则二：固定为睿远总公司
        return _RUIYUAN_FORM_HEADER_COMPANY
    return _DEFAULT_FORM_HEADER_COMPANY


def _channel_title_alias(ch: dict | None) -> str:
    aliases = (ch or {}).get('别名')
    if isinstance(aliases, (list, tuple)):
        for alias in aliases:
            s = str(alias or '').strip()
            if s:
                return s
    elif aliases:
        s = str(aliases).strip()
        if s:
            return s
    return str((ch or {}).get('输出简称') or (ch or {}).get('发薪地') or '').strip()


def _form_kind_from_text(text: str) -> str:
    if '开票' in text:
        return '开票'
    if '付款' in text:
        return '付款'
    if '申请' in text:
        return '发放申请'
    return str(text or '').strip()


def _form_title_line2(ci: dict[str, Any], title_text: str) -> str:
    alias = str(ci.get('_标题别名') or '').strip()
    period = str(ci.get('服务周期', '')).strip()
    client_short = str(ci.get('客户简称', '')).strip()
    kind = _form_kind_from_text(title_text)
    if alias and kind:
        return f'{alias}{period}{client_short}工资-{kind}'
    return f'{period}{client_short}工资-{title_text}'


def _ci_with_form_header_company(
    ci: dict[str, Any],
    ch: dict | None,
    *,
    yiyoupin_group: bool = False,
    force_default_a1: bool = False,
) -> dict[str, Any]:
    """根据所属渠道生成『客户全称』(A1) 与『标题别名』(A2 用) 的覆盖版 ci。

    参数语义（互相独立）：
    - ``yiyoupin_group``：A2 别名是否固定使用 ``上海易优聘人力资源有限公司``。
      仅合并组级总单（``转易优聘-付款`` / ``转易优聘-开票``）传 True；
      分公司发放申请/明细传 False，让 A2 走渠道自身的别名 / 输出简称。
    - ``force_default_a1``：A1 是否固定为 ``池州创铭景宏服务外包有限公司``。
      仅合并组级总单传 True；分公司发放申请/明细传 False，让 A1 走 R7 规则一/二/三。
    """
    patched = dict(ci)
    if force_default_a1:
        patched['客户全称'] = _DEFAULT_FORM_HEADER_COMPANY
    else:
        patched['客户全称'] = _form_header_company_for_channel(ch)
    if yiyoupin_group:
        patched['_标题别名'] = _YIYOUPIN_TITLE_COMPANY
    else:
        patched['_标题别名'] = _channel_title_alias(ch)
    return patched


def _resolve_group_flags(group: dict) -> dict[str, bool]:
    """根据合并组里每个渠道的『生成XX』字段（OR 合并）+ 默认值，
    得到组级 4 个布尔开关：{付款单, 开票单, 发放申请, 明细}。

    单个渠道字段为 None 时使用默认值；显式 False 不会被同组其它 True 覆盖
    （True 优先：组内任一勾选即生效，符合用户用例）。
    """
    mode = group.get('mode', '') or ''
    defaults = _GROUP_FLAG_DEFAULTS.get(mode, _DEFAULT_GROUP_FLAGS)
    keys = ('生成付款单', '生成开票单', '生成发放申请', '生成明细')
    flags: list[bool] = list(defaults)
    for idx, key in enumerate(keys):
        any_explicit = False
        any_true = False
        for ch, _ in group.get('channels', []):
            v = ch.get(key)
            if v is None:
                continue
            any_explicit = True
            if v:
                any_true = True
                break
        if any_explicit:
            flags[idx] = any_true
    return {
        'pay':     flags[0],
        'invoice': flags[1],
        'request': flags[2],
        'detail':  flags[3],
    }


def _resolve_group_include_tax(group: dict, default: bool = True) -> bool:
    """合并组级『包含个税』开关。

    只控制发放申请的"费用明细"区里是否单独列一行『个税』。
    - True（默认）：保留原有"工资 + 个税"两行结构
    - False：不单独列"个税"行，工资行仍按实发金额

    规则：组内有显式 True → True；有显式值但全为 False → False；全空 → 默认 True。
    """
    saw_explicit = False
    saw_true = False
    for ch, _ in group.get('channels', []):
        v = ch.get('包含个税')
        if v is None:
            continue
        saw_explicit = True
        if v:
            saw_true = True
            break
    if not saw_explicit:
        return default
    return saw_true


def _channel_external_payment(ch: dict) -> bool:
    if (ch.get('发薪方式') or '') in _INTERNAL_TRANSFER_MODES:
        return False
    v = ch.get('对外付款')
    if v is not None:
        return bool(v)
    return (ch.get('发薪方式') or '') == '外付款'


def _resolve_group_external_payment(group: dict) -> bool:
    if (group.get('mode') or '') in _INTERNAL_TRANSFER_MODES:
        return False
    saw_explicit = False
    for ch, _ in group.get('channels', []):
        v = ch.get('对外付款')
        if v is None:
            continue
        saw_explicit = True
        if v:
            return True
    if saw_explicit:
        return False
    return (group.get('mode') or '') == '外付款'


def _external_sheet_name(base: str, is_external: bool) -> str:
    if is_external and not base.startswith('对外付款-'):
        return f'对外付款-{base}'
    return base


def _channel_form_sheet_name(
    ch: dict | None,
    fallback: str,
    form_name: str,
    is_external: bool,
) -> str:
    """按渠道输出简称和对外付款标记生成拆分页名称。

    仅用于渠道/分公司自己的表单；转易优聘、池州转顾问等合并总单仍使用
    原合并组名称，避免改变总付款/总开票的业务识别方式。
    """
    short = str((ch or {}).get('输出简称') or fallback or (ch or {}).get('发薪地') or '').strip()
    if not short:
        short = form_name
    name = f'{short}-{form_name}'
    return _external_sheet_name(name, is_external)


def _transfer_branch_label(ch: dict, short: str) -> str:
    if (ch.get('发薪方式') or '') == '转顾问' and short and not short.startswith('转'):
        return f'转{short}'
    return short


def _invoice_rows_for_wage(
    n: int,
    wage_amount: float,
    service_fee: float = 0.0,
    tax_fee: float = 0.0,
    disability: float = 0.0,
) -> list[tuple[str, str, str, str | int | None, float, str]]:
    return [
        ('增值税普票', '社保公积金费用', '社 保(企业小计)',   0, 0, ''),
        (None,          None,           '公积金(企业小计)',   0, 0, ''),
        (None,          None,           '社保（个人小计)',    0, 0, ''),
        (None,          None,           '公积金(个人小计)',    0, 0, ''),
        ('增值税专票', '商保费用',       '商保小计',            0, disability, ''),
        ('增值税普票', '工资费用',       '工资小计',            n, wage_amount, ''),
        ('增值税专票', '人事管理费用',   '服务费及税费',        n, service_fee, ''),
        (None,          None,           None,                  None, tax_fee, ''),
    ]


# ── 样式 ──────────────────────────────────────────────
MONEY = '#,##0.00'
THIN = Side(style='thin', color='BFBFBF')
BORDER = Border(left=THIN, right=THIN, top=THIN, bottom=THIN)
HEAD_FILL = PatternFill('solid', fgColor='1F4E78')
SUB_FILL = PatternFill('solid', fgColor='2E75B6')
TOTAL_FILL = PatternFill('solid', fgColor='FFF2CC')
F_HEAD = Font(name='Microsoft YaHei', bold=True, color='FFFFFF', size=10)
F_SUB = Font(name='Microsoft YaHei', bold=True, color='FFFFFF', size=10)
F_NORM = Font(name='Microsoft YaHei', size=10)
F_BOLD = Font(name='Microsoft YaHei', bold=True, size=10)
F_TITLE = Font(name='Microsoft YaHei', bold=True, size=14, color='1F4E78')
CTR = Alignment(horizontal='center', vertical='center', wrap_text=True)
LEFT = Alignment(horizontal='left', vertical='center', wrap_text=True)
RIGHT = Alignment(horizontal='right', vertical='center')


# ── 基础工具 ──────────────────────────────────────────
def _n(v) -> float:
    if v is None:
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _set_widths(ws, widths):
    for i, w in enumerate(widths, start=1):
        ws.column_dimensions[get_column_letter(i)].width = w


def _write_head_row(ws, row_idx, headers, fill=HEAD_FILL, font=F_HEAD):
    for c, h in enumerate(headers, start=1):
        cell = ws.cell(row=row_idx, column=c, value=h)
        cell.fill = fill
        cell.font = font
        cell.alignment = CTR
        cell.border = BORDER


def _write_body_row(ws, row_idx, values, money_cols=None):
    money_cols = money_cols or set()
    for c, v in enumerate(values, start=1):
        cell = ws.cell(row=row_idx, column=c, value=v)
        cell.font = F_NORM
        cell.border = BORDER
        if c in money_cols and isinstance(v, (int, float)):
            cell.number_format = MONEY
            cell.alignment = RIGHT
        else:
            cell.alignment = CTR if isinstance(v, (int, float)) else LEFT


def _write_total_row(ws, row_idx, values, money_cols=None):
    money_cols = money_cols or set()
    for c, v in enumerate(values, start=1):
        cell = ws.cell(row=row_idx, column=c, value=v)
        cell.fill = TOTAL_FILL
        cell.font = F_BOLD
        cell.border = BORDER
        if c in money_cols and isinstance(v, (int, float)):
            cell.number_format = MONEY
            cell.alignment = RIGHT
        else:
            cell.alignment = CTR


def _safe_name(raw: str, fallback: str = 'Sheet') -> str:
    s = (raw or '').strip() or fallback
    for ch in '/\\?*[]:':
        s = s.replace(ch, '·')
    return s[:28]


# 把 B5 文本里"本月X日"或"本月_日"统一根据客户信息.付款日替换；为空就保持"本月_日"
def _format_pay_day(ci: dict[str, Any]) -> str:
    """从 client_info 解析『付款日』；返回用于"本月X日"中 X 部分的字符串。

    支持值类型：
    - int / float（如 9 → '9'）
    - str  数字（如 '9' / '09' / '15日' → 抽数字部分）
    - 日期对象（取 day）
    - 空 / None / 0 → 返回 '_'
    """
    v = ci.get('付款日') if ci else None
    if v is None or v == '':
        return '_'
    # 数字
    if isinstance(v, (int, float)):
        d = int(v)
        return str(d) if d > 0 else '_'
    # 日期/datetime
    if hasattr(v, 'day'):
        try:
            return str(int(v.day))
        except Exception:
            pass
    # 字符串：抽出第一个整数
    s = str(v).strip()
    m = _re.search(r'\d+', s)
    if m:
        d = int(m.group())
        return str(d) if d > 0 else '_'
    return '_'


def _replace_pay_day_in_b5(ws, ci: dict[str, Any]) -> None:
    """把 ws['B5'] 文本里『本月X日』/『本月_日』/『本月 9 日』替换为客户信息.付款日。

    付款日为空时保留『本月_日』占位。该方法只改 B5 一格，不碰其他文本。
    """
    cell = ws['B5']
    if not isinstance(cell.value, str) or '本月' not in cell.value:
        return
    day_str = _format_pay_day(ci)
    # 同时匹配数字版『本月9日』和占位版『本月_日』
    cell.value = _re.sub(r'本月\s*[_\d]+\s*日', f'本月{day_str}日', cell.value)


# 签字栏 4 列对应位置：制表人=C / 部门审核=F / 财务审核=I / 总经办=L
# 留空字段不填；行号不同：示例表单=28，付款通知/开票模板=31
def _fill_signers(ws, ci: dict[str, Any], row: int) -> None:
    """按客户信息.制表人/部门审核/财务审核/总经办 填签字栏；为空则留空。

    label 列 (B/E/H/K) 由模板维护，不动。
    """
    field_to_col = (
        ('制表人',   'C'),
        ('部门审核', 'F'),
        ('财务审核', 'I'),
        ('总经办',   'L'),
    )
    for key, col in field_to_col:
        coord = f'{col}{row}'
        cell = ws[coord]
        if type(cell).__name__ == 'MergedCell':
            continue
        v = ci.get(key) if ci else None
        if v is None or (isinstance(v, str) and not v.strip()):
            cell.value = None
        else:
            cell.value = str(v).strip() if isinstance(v, str) else v


# ── 通用：发放明细表头（按样本 UR-202512 的『池州发放明细』字段对齐） ─────
# 第一列固定为『序号』，最后一列固定为『备注』（取自原始工资表的『行备注』）
_DETAIL_HEADERS = [
    '序号', '报税姓名', '应发合计',
    '养老\n（个人）', '医疗\n（个人）', '失业\n（个人）', '重大医疗\n（个人）',
    '社保个人小计',
    '公积金\n（个人）', '公积金合计\n（个人）',
    '劳务费',
    '本月税前工资-报税', '个税', '实发合计', '实发1-员工本人',
    '报税身份证号', '开户银行', '开户支行信息', '银行账号', '报税手机号',
    '实发2-父母实发津贴',
    '中文姓名\n-父母或家属信息',
    '身份证号码\n-父母或家属信息',
    '手机号码\n-父母或家属信息',
    '银行卡号\n-父母或家属信息',
    '开户支行\n-父母或家属信息',
    '发薪地', '备注',
]
# money_cols：在原 {2,3,4,5,6,7,8,9,10,11,12,13,14,20} 基础上各 +1（前面插入了「序号」列）
_DETAIL_MONEY_COLS = {3, 4, 5, 6, 7, 8, 9, 10, 11, 12, 13, 14, 15, 21}
_DETAIL_WIDTHS = [
    6, 10, 10,
    9, 9, 9, 11,
    11,
    10, 12,
    8,
    13, 9, 11, 13,
    20, 14, 22, 22, 14,
    14,
    14, 20, 14, 22, 22,
    24, 18,
]


def _emit_detail_row(ws, row_idx: int, seq: int, e: dict[str, Any], channel_name: str):
    """写 1 行发放明细。

    seq: 序号（从 1 开始）
    """
    vals = [
        seq,
        e.get('姓名') or '',
        e.get('应发合计'),
        _n((e.get('_raw') or {}).get('养老_个人')),
        _n((e.get('_raw') or {}).get('医疗_个人')),
        _n((e.get('_raw') or {}).get('失业_个人')),
        _n((e.get('_raw') or {}).get('重大医疗_个人')),
        e.get('社保个人合计'),
        _n((e.get('_raw') or {}).get('公积金_个人')),
        e.get('公积金个人合计'),
        e.get('劳务费'),
        e.get('本月计税工资'),
        e.get('个税'),
        e.get('实发合计'),
        e.get('实发1'),
        e.get('身份证号') or '',
        e.get('开户银行') or '',
        e.get('开户支行') or '',
        e.get('银行卡号') or '',
        e.get('手机号') or '',
        e.get('实发2金额'),
        e.get('亲属姓名') or '',
        e.get('亲属身份证') or '',
        e.get('亲属手机') or '',
        e.get('亲属银行卡') or '',
        e.get('亲属开户支行') or '',
        channel_name or e.get('发薪地') or '',
        e.get('行备注') or '',
    ]
    _write_body_row(ws, row_idx, vals, money_cols=_DETAIL_MONEY_COLS)


def _render_detail_sheet(ws, title_note: str, items: list[tuple[dict[str, Any], list[dict[str, Any]]]]):
    """items: [(channel, emps), ...]  — 多渠道可合并到一张明细表。"""
    ws.sheet_properties.tabColor = 'F39C12'
    _write_head_row(ws, 1, _DETAIL_HEADERS)
    ws.row_dimensions[1].height = 30
    _set_widths(ws, _DETAIL_WIDTHS)
    ws.freeze_panes = 'C2'

    idx = 0
    for ch, emps in items:
        short = ch.get('输出简称') or ch.get('发薪地') or ''
        for e in emps:
            idx += 1
            _emit_detail_row(ws, idx + 1, idx, e, short)

    # 合计行
    if idx:
        total_row = idx + 2
        # 第 1 列『序号』给空（合计行不计序号），第 2 列『合计』label，第 3 列起按 money_cols 求和
        vals = ['', '合计', f'{idx} 人']
        # 补齐到列尾
        vals.extend([''] * (len(_DETAIL_HEADERS) - 3))
        for col in _DETAIL_MONEY_COLS:
            L = get_column_letter(col)
            vals[col - 1] = f'=SUM({L}2:{L}{idx + 1})'
        _write_total_row(ws, total_row, vals, money_cols=_DETAIL_MONEY_COLS)


# ── 工资总表（全员） ──────────────────────────────────
# 第一列固定为『序号』，最后一列固定为『备注』（取自原始工资表的『行备注』）
_SALARY_HEADERS = [
    '序号', '报税姓名', '应发合计',
    '养老\n（公司）', '医疗\n（公司）', '失业\n（公司）', '生育\n（公司）',
    '工伤\n（公司）', '重大医疗\n（公司）',
    '社保公司小计',
    '养老\n（个人）', '医疗\n（个人）', '失业\n（个人）', '重大医疗\n（个人）',
    '社保个人小计',
    '社保补缴（公司）', '社保补缴\n（个人）',
    '残保金\n（公司）', '其他\n（公司）',
    '社保合计\n（公司）', '社保合计\n（个人）', '社保合计',
    '公积金\n（公司）', '公积金\n（个人）',
    '补缴公积金\n（公司）', '补缴公积金\n（个人）',
    '公积金合计\n（公司）', '公积金合计\n（个人）', '公积金合计',
    '劳务费',
    '本月税前工资-计算个税列', '个税', '实发合计', '实发1-员工本人',
    '报税身份证号', '实发1-开户银行', '实发1-开户支行信息', '实发1-银行账号',
    '报税手机号',
    '实发2-父母实发津贴',
    '中文姓名\n-父母或家属信息',
    '身份证号码\n-父母或家属信息',
    '手机号码\n-父母或家属信息',
    '银行卡号\n-父母或家属信息',
    '开户支行\n-父母或家属信息',
    '发薪地', '备注',
]
# 原 money_cols = {2} | range(3,29) | {29,30,31,32,33,39}；插入序号后整体 +1
_SALARY_MONEY_COLS = {3} | set(range(4, 30)) | {30, 31, 32, 33, 34, 40}


def _render_salary_total(ws, results, ci: dict[str, Any]):
    ws.sheet_properties.tabColor = '1F4E78'
    _write_head_row(ws, 1, _SALARY_HEADERS)
    ws.row_dimensions[1].height = 34
    widths = [6, 10, 10, 9, 9, 9, 9, 9, 11,
              11, 9, 9, 9, 11, 11,
              11, 11, 10, 10,
              11, 11, 10, 10, 10, 12, 12, 11, 11, 10,
              8, 13, 9, 11, 13,
              20, 14, 22, 22, 14,
              14, 14, 20, 14, 22, 22,
              24, 18]
    _set_widths(ws, widths)
    ws.freeze_panes = 'C2'

    for idx, r in enumerate(results, start=1):
        raw = r.get('_raw') or {}
        ss_co = r.get('社保公司合计', 0)
        ss_pe = r.get('社保个人合计', 0)
        hf_co = r.get('公积金公司合计', 0)
        hf_pe = r.get('公积金个人合计', 0)
        vals = [
            idx,
            r.get('姓名') or '',
            r.get('应发合计'),
            _n(raw.get('养老_公司')), _n(raw.get('医疗_公司')),
            _n(raw.get('失业_公司')), _n(raw.get('生育_公司')),
            _n(raw.get('工伤_公司')), _n(raw.get('重大医疗_公司')),
            _n(raw.get('社保公司小计')) or round(
                _n(raw.get('养老_公司')) + _n(raw.get('医疗_公司'))
                + _n(raw.get('失业_公司')) + _n(raw.get('生育_公司'))
                + _n(raw.get('工伤_公司')) + _n(raw.get('重大医疗_公司')), 2),
            _n(raw.get('养老_个人')), _n(raw.get('医疗_个人')),
            _n(raw.get('失业_个人')), _n(raw.get('重大医疗_个人')),
            _n(raw.get('社保个人小计')) or round(
                _n(raw.get('养老_个人')) + _n(raw.get('医疗_个人'))
                + _n(raw.get('失业_个人')) + _n(raw.get('重大医疗_个人')), 2),
            r.get('社保补缴_公司'), r.get('社保补缴_个人'),
            r.get('残保金_公司'), r.get('其他社保'),
            ss_co, ss_pe, round(ss_co + ss_pe, 2),
            _n(raw.get('公积金_公司')), _n(raw.get('公积金_个人')),
            _n(raw.get('补缴公积金_公司')), _n(raw.get('补缴公积金_个人')),
            hf_co, hf_pe, round(hf_co + hf_pe, 2),
            r.get('劳务费'),
            r.get('本月计税工资'), r.get('个税'), r.get('实发合计'), r.get('实发1'),
            r.get('身份证号') or '',
            r.get('开户银行') or '',
            r.get('开户支行') or '',
            r.get('银行卡号') or '',
            r.get('手机号') or '',
            r.get('实发2金额'),
            r.get('亲属姓名') or '', r.get('亲属身份证') or '',
            r.get('亲属手机') or '', r.get('亲属银行卡') or '',
            r.get('亲属开户支行') or '',
            r.get('发薪地') or '',
            r.get('行备注') or '',
        ]
        _write_body_row(ws, idx + 1, vals, money_cols=_SALARY_MONEY_COLS)

    n = len(results)
    if n:
        total_row = n + 2
        # 第 1 列『序号』给空（合计行不计序号），第 2 列『合计』label，第 3 列『N 人』
        vals = ['', '合计', f'{n} 人'] + [''] * (len(_SALARY_HEADERS) - 3)
        for col in sorted(_SALARY_MONEY_COLS):
            L = get_column_letter(col)
            vals[col - 1] = f'=SUM({L}2:{L}{n + 1})'
        _write_total_row(ws, total_row, vals, money_cols=_SALARY_MONEY_COLS)


# ── 个税总表 ────────────────────────────────────
_TAX_HEADERS = [
    '序号', '姓名', '身份证', '发薪地/公司名',
    '本月应税', '本月个税预扣',
    '子女教育', '赡养老人', '住房贷款利息', '住房租金', '继续教育', '3岁以下婴幼儿照护',
]
# 原 money_cols={4..11}；插入序号后整体 +1
_TAX_MONEY_COLS = {5, 6, 7, 8, 9, 10, 11, 12}


def _render_tax_summary(ws, results, ci):
    ws.sheet_properties.tabColor = 'C0392B'
    _write_head_row(ws, 1, _TAX_HEADERS)
    ws.row_dimensions[1].height = 28
    _set_widths(ws, [6, 10, 22, 20, 12, 12, 10, 10, 12, 10, 10, 14])
    ws.freeze_panes = 'C2'

    for idx, r in enumerate(results, start=1):
        vals = [
            idx,
            r.get('姓名') or '',
            r.get('身份证号') or '',
            r.get('发薪地') or '',
            r.get('本月计税工资'), r.get('个税'),
            _n(r.get('子女教育')), _n(r.get('赡养老人')),
            _n(r.get('住房贷款')), _n(r.get('住房租金')),
            _n(r.get('继续教育')), _n(r.get('婴幼儿')),
        ]
        _write_body_row(ws, idx + 1, vals, money_cols=_TAX_MONEY_COLS)

    n = len(results)
    if n:
        total_row = n + 2
        # 第 1 列序号空，第 2 列『合计』，第 3 列 N 人，第 4 列空
        vals = ['', '合计', f'{n} 人', '']
        for col in (5, 6, 7, 8, 9, 10, 11, 12):
            L = get_column_letter(col)
            vals.append(f'=SUM({L}2:{L}{n + 1})')
        _write_total_row(ws, total_row, vals, money_cols=_TAX_MONEY_COLS)


# ── 汇总 ────────────────────────────────────────
# 工资总表里各字段所在列（与 _SALARY_HEADERS 对齐；列号 → 字母）
# 注：第 1 列固定为『序号』，所以业务字段从第 2 列开始
_SAL_COL = {
    '应发合计': 'C',         # 第 3 列
    '社保公司合计': 'T',      # 第 20 列
    '社保个人合计': 'U',      # 第 21 列
    '残保金_公司': 'R',       # 第 18 列
    '其他社保': 'S',          # 第 19 列
    '公积金公司合计': 'AA',   # 第 27 列
    '公积金个人合计': 'AB',   # 第 28 列
    '劳务费': 'AD',           # 第 30 列
    '本月计税工资': 'AE',     # 第 31 列
    '个税': 'AF',             # 第 32 列
    '实发合计': 'AG',         # 第 33 列
    '实发1': 'AH',            # 第 34 列
    '实发2金额': 'AN',        # 第 40 列
}


def _render_overview(ws, data):
    ws.sheet_properties.tabColor = '27AE60'
    ws.sheet_view.showGridLines = False
    ci = data.get('client_info') or {}
    s = data.get('summary') or {}
    grouped = data.get('grouped') or []

    ws.column_dimensions['A'].width = 26
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 30
    ws.column_dimensions['D'].width = 22

    ws.cell(row=1, column=1, value=f"{ci.get('客户简称','')} {ci.get('服务周期','')} 月度结算汇总").font = F_TITLE
    ws.merge_cells('A1:D1')
    ws.cell(row=1, column=1).alignment = LEFT

    row = 3
    _write_head_row(ws, row, ['客户信息', '', '汇总金额', ''], fill=SUB_FILL, font=F_SUB)
    row += 1
    info_pairs = [
        ('客户简称', ci.get('客户简称', '')),
        ('客户全称', ci.get('客户全称', '')),
        ('服务周期', ci.get('服务周期', '')),
        ('发薪日', ci.get('发薪日', '')),
        ('服务费税率',
         f"{(ci.get('服务费税率') or 0) * 100:.2f}%" if ci.get('服务费税率') is not None else ''),
        ('收款户名', ci.get('收款户名', '')),
        ('收款账号', ci.get('收款账号', '')),
        ('收款开户行', ci.get('收款开户行', '')),
    ]
    # 『工资总表』合计行号 = 员工数 + 2（表头 1 行 + 数据 n 行 + 合计 1 行）
    n_emp = len(data.get('results') or [])
    sal_total_row = n_emp + 2 if n_emp else None

    def _sum_formula(col_letter: str, key: str) -> float | str:
        """优先返回引用『工资总表』合计行的公式；没有数据时退回 summary 里算好的数值。"""
        if sal_total_row:
            return f"='工资总表'!{col_letter}{sal_total_row}"
        return s.get(key, 0)

    total_pairs = [
        ('员工数', f"{s.get('employee_count', 0)} 人"),
        ('应发合计', _sum_formula(_SAL_COL['应发合计'], 'total_gross')),
        ('社保合计(公司)', _sum_formula(_SAL_COL['社保公司合计'], 'total_ss_company')),
        ('社保合计(个人)', _sum_formula(_SAL_COL['社保个人合计'], 'total_ss_person')),
        ('公积金合计(公司)', _sum_formula(_SAL_COL['公积金公司合计'], 'total_hf_company')),
        ('公积金合计(个人)', _sum_formula(_SAL_COL['公积金个人合计'], 'total_hf_person')),
        ('残保金合计', _sum_formula(_SAL_COL['残保金_公司'], 'total_disability_fund')),
        ('其他社保合计', _sum_formula(_SAL_COL['其他社保'], 'total_other_ss')),
        ('本月计税合计', _sum_formula(_SAL_COL['本月计税工资'], 'total_taxable')),
        ('个税合计', _sum_formula(_SAL_COL['个税'], 'total_tax')),
        ('实发合计', _sum_formula(_SAL_COL['实发合计'], 'total_real_pay')),
        ('实发1 合计', _sum_formula(_SAL_COL['实发1'], 'total_first_pay')),
        ('实发2 合计', _sum_formula(_SAL_COL['实发2金额'], 'total_second_pay')),
        ('劳务费合计', _sum_formula(_SAL_COL['劳务费'], 'total_service_fee')),
    ]
    for i in range(max(len(info_pairs), len(total_pairs))):
        if i < len(info_pairs):
            k, v = info_pairs[i]
            ws.cell(row=row + i, column=1, value=k).font = F_BOLD
            cb = ws.cell(row=row + i, column=2, value=v)
            cb.font = F_NORM
            ws.cell(row=row + i, column=1).border = BORDER
            cb.border = BORDER
            ws.cell(row=row + i, column=1).alignment = LEFT
            cb.alignment = LEFT
        if i < len(total_pairs):
            k, v = total_pairs[i]
            ws.cell(row=row + i, column=3, value=k).font = F_BOLD
            cv = ws.cell(row=row + i, column=4, value=v)
            cv.font = F_NORM
            cv.border = BORDER
            ws.cell(row=row + i, column=3).border = BORDER
            if isinstance(v, (int, float)) or (isinstance(v, str) and v.startswith('=')):
                cv.number_format = MONEY
                cv.alignment = RIGHT
            else:
                cv.alignment = LEFT
            ws.cell(row=row + i, column=3).alignment = LEFT

    # 渠道分组明细
    row = row + max(len(info_pairs), len(total_pairs)) + 2
    _write_head_row(
        ws, row,
        ['发薪渠道', '发薪方式', '人数', '本月计税', '个税', '实发合计', '月度服务费', '月度残保金'],
        fill=SUB_FILL, font=F_SUB,
    )
    row += 1
    for ch, emps in grouped:
        n = len(emps)
        total_taxable = sum(_n(e.get('本月计税工资')) for e in emps)
        total_tax = sum(_n(e.get('个税')) for e in emps)
        total_real = sum(_n(e.get('实发合计')) for e in emps)
        vals = [
            ch.get('发薪地', ''), ch.get('发薪方式', ''), n,
            round(total_taxable, 2), round(total_tax, 2), round(total_real, 2),
            _n(ch.get('月度服务费')), _n(ch.get('月度残保金')),
        ]
        _write_body_row(ws, row, vals, money_cols={4, 5, 6, 7, 8})
        row += 1


def _render_payment_notice_from_template(wb: Workbook, sheet_name: str, data: dict) -> None:
    """使用样本 xlsx 里的『付款通知』Sheet 作为模板渲染客户付款通知。

    模板结构（由用户在 data/templates/ur_output_sample.xlsx 里维护）：
      · A1 客户全称 / A2 标题
      · N4 服务周期
      · B5 说明文本
      · F8 小写合计（模板公式 =H26）/ F9 大写
      · K8~K11 汇款信息 4 行
      · 15 行表头（序号/开票内容/费用列项/费用明细/人次/金额/备注）
      · 16~22 行数据：社保/残保/商保/工资/工资续/服务费/税费
      · 23 行合计（=SUM(H16:H22)）
      · 25 行实付 / 26 行开票金额
      · 28 行业务说明 / 29 行客户特殊备注
      · 31 行签字栏 / 34 行核对区

    代码只填值不碰样式；样式和公式由模板维护。
    """
    # 跨 workbook 复制『付款通知』
    ws = _load_form_template_ws(wb, sheet_name, src_sheet=_NOTICE_SHEET_NAME)

    ci = data.get('client_info') or {}
    s = data.get('summary') or {}

    # —— 数值汇总（从 summary 里拿已经算好的总额）
    gross = _n(s.get('total_gross'))
    ss_company = _n(s.get('total_ss_company'))
    ss_person = _n(s.get('total_ss_person'))
    hf_company = _n(s.get('total_hf_company'))
    hf_person = _n(s.get('total_hf_person'))
    disability = _n(s.get('total_disability_fund'))
    total_tax = _n(s.get('total_tax'))
    real_pay = _n(s.get('total_real_pay'))
    service_fee = _n(s.get('total_service_fee'))
    employees = int(s.get('employee_count') or 0)
    tax_rate = float(ci.get('服务费税率') or 0)
    period = str(ci.get('服务周期', '')).strip()
    client_short = str(ci.get('客户简称', '')).strip()

    # 社保(企业+个人) 合计 = 社保公司合计 + 社保个人合计
    ss_total = round(ss_company + ss_person, 2)
    # 公积金(企业+个人) 合计
    hf_total = round(hf_company + hf_person, 2)
    # 工资 = 实发 + 个税（即报税金额）
    wage_total = round(real_pay + total_tax, 2)

    # —— 标题/客户信息
    ws['A1'] = ci.get('客户全称', '') or ws['A1'].value
    ws['A2'] = f'{client_short}{period}工资 付款通知单'
    ws['N4'] = period or ws['N4'].value

    # —— 正文说明：把"本月X日"/"本月_日" 统一替换为客户信息.付款日
    _replace_pay_day_in_b5(ws, ci)

    # —— 汇款信息（K8~K11）
    ws['K8'] = f"户名：{ci.get('收款户名', '')}"
    ws['K9'] = f"银行账号：{ci.get('收款账号', '')}"
    ws['K10'] = f"开户行：{ci.get('收款开户行', '')}"
    ws['K11'] = '账号币种：   人民币'

    # —— 清空 row 10/11 的预收款/保证金/自划金额字段（非通用业务，不强填数值）
    for coord in ('E11', 'F10', 'F11'):
        c = ws[coord]
        if type(c).__name__ != 'MergedCell':
            c.value = None

    # —— 数据行 16~22：按样本原顺序覆盖金额和人次
    # row 16: 社保(企业+个人) 合计
    # row 17: 残保（E17='残保'；H17 填残保金）
    # row 18: 商保小计（无数据 → 0 或 None）
    # row 19: 工资小计（实发+个税；G19=人次；F19=周期）
    # row 20: 工资费用 续行（可留空）
    # row 21: 服务费
    # row 22: 税费（保留模板 H22 的公式 =ROUND(SUM(H16:H21)*G22,2)+0.15；
    #         为避免 0.15 税差遗留，改成无税差版本 =ROUND(SUM(H16:H21)*G22,2)）

    # 安全写：跳过 MergedCell
    def _set(coord, value):
        c = ws[coord]
        if type(c).__name__ != 'MergedCell':
            c.value = value

    # 序号列 B16~B22 保持模板原值（1/5/6/7/8）不动
    # 行 16 社保(企业+个人)
    _set('H16', ss_total)
    # 行 17 残保（C17/D17 属于模板 C16:C17/D16:D17 合并区的从属格，跳过）
    _set('E17', '残保')
    _set('H17', disability)
    # 行 18 商保小计
    _set('H18', 0)
    # 行 19 工资小计
    _set('F19', period)
    _set('G19', employees)
    _set('H19', wage_total)
    _set('I19', '实发+个税')
    # 行 20 工资费用续行：没有更多工资项时清空金额
    _set('F20', None)
    _set('G20', None)
    _set('H20', None)
    _set('I20', None)
    # 行 21 服务费
    _set('F21', period)
    _set('H21', service_fee)
    # 行 22 税费
    _set('G22', tax_rate)
    # 覆盖掉带 +0.15 税差的公式，改成标准公式
    ws['H22'] = '=ROUND(SUM(H16:H21)*G22,2)'
    _set('I22', None)

    # —— 合计行 23：保留模板 =SUM(H16:H22) 和"应到款"label
    # —— 实付/开票金额（row 25/26）：清掉 536.75 税差遗留
    # B25 改成通用 label，H25 改为 =H23（不扣税差）
    _set('B25', '实付金额：')
    ws['H25'] = '=H23'
    _set('I25', '实际到款')
    # B26/H26 保留模板原值 ('开票金额:' / '=H25')
    _set('I26', None)

    # —— 底部说明：保留业务通用说明 B28，客户专属税差备注 B29 清空
    _set('B29', None)

    # —— 签字栏：用客户信息里的姓名填充（C31=制表人 / F31=部门审核 / I31=财务审核 / L31=总经办）
    _fill_signers(ws, ci, 31)

    # —— 工资核对区（B34~D34）：含 #REF! 跨表引用，直接清空
    for coord in ('B34', 'C34', 'D34'):
        c = ws[coord]
        if type(c).__name__ != 'MergedCell':
            c.value = None


# ── 付款通知（客户侧） ─────────────────────
def _render_payment_notice(ws, data):
    """旧版简单布局的付款通知（3 列 key-value 表）。保留作为回退，新流程不再使用。"""
    ws.sheet_properties.tabColor = '2980B9'
    ws.sheet_view.showGridLines = False
    ci = data.get('client_info') or {}
    s = data.get('summary') or {}
    tax_rate = ci.get('服务费税率') or 0

    ws.column_dimensions['A'].width = 24
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 40

    ws.cell(row=1, column=1, value=ci.get('客户全称', '')).font = F_TITLE
    ws.merge_cells('A1:C1')
    ws.cell(row=1, column=1).alignment = LEFT
    ws.cell(row=2, column=1,
            value=f"{ci.get('客户简称','')}{ci.get('服务周期','')}工资 付款通知单").font = F_TITLE
    ws.merge_cells('A2:C2')

    ss_company = s.get('total_ss_company', 0)
    hf_company = s.get('total_hf_company', 0)
    ss_person = s.get('total_ss_person', 0)
    hf_person = s.get('total_hf_person', 0)
    service_fee = s.get('total_service_fee', 0)
    gross = s.get('total_gross', 0)

    subtotal = gross + ss_company + hf_company + service_fee
    tax_fee = round(subtotal * tax_rate, 2)
    total = round(subtotal + tax_fee, 2)

    # 数据行从 row=4 开始；项目标题行 row=7；数据行：
    #   row 8 工资小计 / 9 社保公司合计 / 10 公积金公司合计
    #   row 11 社保个人合计(仅参考不入总) / 12 公积金个人合计(仅参考不入总)
    #   row 13 服务费 / 14 税费 / 15 合计
    FORMULA_TAX = (
        f'=ROUND((B8+B9+B10+B13)*{tax_rate},2)' if tax_rate else 0
    )
    FORMULA_TOTAL = '=B8+B9+B10+B13+B14'

    rows = [
        ('客户', ci.get('客户全称', ''), ''),
        ('月份', ci.get('服务周期', ''), ''),
        ('', '', ''),
        ('项目', '金额（元）', '说明'),
        ('工资小计', round(gross, 2), f"{s.get('employee_count', 0)} 人应发合计"),
        ('社保公司合计', round(ss_company, 2), ''),
        ('公积金公司合计', round(hf_company, 2), ''),
        ('社保个人合计', round(ss_person, 2), '仅供参考（已在工资里扣除）'),
        ('公积金个人合计', round(hf_person, 2), '仅供参考（已在工资里扣除）'),
        ('服务费', round(service_fee, 2), '劳务费合计'),
        ('税费', FORMULA_TAX, f'(工资+社保公司+公积金公司+服务费)×{tax_rate * 100:.2f}%'),
        ('═══ 合计 ═══', FORMULA_TOTAL, ''),
        ('', '', ''),
        ('收款户名', ci.get('收款户名', ''), ''),
        ('收款账号', ci.get('收款账号', ''), ''),
        ('收款开户行', ci.get('收款开户行', ''), ''),
    ]
    for r_idx, (a, b, c) in enumerate(rows, start=4):
        ca = ws.cell(row=r_idx, column=1, value=a)
        cb = ws.cell(row=r_idx, column=2, value=b)
        cc = ws.cell(row=r_idx, column=3, value=c)
        for cell in (ca, cb, cc):
            cell.border = BORDER
            cell.font = F_NORM
            cell.alignment = LEFT
        if a == '项目':
            for cell in (ca, cb, cc):
                cell.fill = SUB_FILL
                cell.font = F_SUB
                cell.alignment = CTR
        elif '合计' in str(a):
            for cell in (ca, cb, cc):
                cell.fill = TOTAL_FILL
                cell.font = F_BOLD
        if isinstance(b, (int, float)) or (isinstance(b, str) and b.startswith('=')):
            cb.number_format = MONEY
            cb.alignment = RIGHT


# ── 专项扣除 ─────────────────────────────
_SPECIAL_HEADERS = [
    '序号', '姓名', '身份证号',
    '子女教育', '赡养老人', '住房贷款利息', '住房租金', '继续教育', '3岁以下婴幼儿照护',
    '累积扣除',
]


def _render_specials(ws, specials):
    ws.sheet_properties.tabColor = '8E44AD'
    _write_head_row(ws, 1, _SPECIAL_HEADERS)
    ws.row_dimensions[1].height = 28
    _set_widths(ws, [5, 12, 22, 10, 10, 12, 10, 10, 14, 10])
    ws.freeze_panes = 'D2'

    money_cols = {4, 5, 6, 7, 8, 9, 10}
    for idx, sp in enumerate(specials, start=1):
        vals = [
            idx,
            sp.get('姓名') or '',
            sp.get('身份证') or '',
            _n(sp.get('子女教育')),
            _n(sp.get('赡养老人')),
            _n(sp.get('住房贷款利息')),
            _n(sp.get('住房租金')),
            _n(sp.get('继续教育')),
            _n(sp.get('婴幼儿')),
            _n(sp.get('累积扣除')),
        ]
        _write_body_row(ws, idx + 1, vals, money_cols=money_cols)

    n = len(specials)
    if n:
        total_row = n + 2
        vals = ['合计', f'{n} 人', '']
        for col in (4, 5, 6, 7, 8, 9, 10):
            L = get_column_letter(col)
            vals.append(f'=SUM({L}2:{L}{n + 1})')
        _write_total_row(ws, total_row, vals, money_cols=money_cols)


# ── 发放申请（自发/转易优聘分公司通用） ─────────────────
def _render_dispatch_request(ws, title, ci, emps, extra_items=None):
    """发放申请：实发+个税+服务费+残保金 汇总，最后列出银行信息。

    extra_items: 追加条目 [(label, amount), ...]
    """
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 28
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 40

    n = len(emps)
    real_pay = round(sum(_n(e.get('实发合计')) for e in emps), 2)
    tax_total = round(sum(_n(e.get('个税')) for e in emps), 2)

    ws.cell(row=1, column=1, value=title).font = F_TITLE
    ws.merge_cells('A1:C1')
    ws.cell(row=1, column=1).alignment = LEFT
    ws.cell(row=2, column=1,
            value=f"{ci.get('客户简称','')}{ci.get('服务周期','')}工资 发放申请单").font = F_TITLE
    ws.merge_cells('A2:C2')

    rows = [
        ('客户', ci.get('客户全称', ''), ''),
        ('月份', ci.get('服务周期', ''), ''),
        ('', '', ''),
        ('项目', '金额', '说明'),
        ('实发合计', real_pay, f'{n} 人'),
        ('个税合计', tax_total, ''),
    ]
    grand = real_pay + tax_total
    if extra_items:
        for label, amt in extra_items:
            amt = _n(amt)
            rows.append((label, round(amt, 2), ''))
            grand += amt
    rows.append(('═══ 合计 ═══', round(grand, 2), ''))
    rows.append(('', '', ''))

    for r_idx, (a, b, c) in enumerate(rows, start=4):
        ca = ws.cell(row=r_idx, column=1, value=a)
        cb = ws.cell(row=r_idx, column=2, value=b)
        cc = ws.cell(row=r_idx, column=3, value=c)
        for cell in (ca, cb, cc):
            cell.border = BORDER
            cell.font = F_NORM
            cell.alignment = LEFT
        if a == '项目':
            for cell in (ca, cb, cc):
                cell.fill = SUB_FILL
                cell.font = F_SUB
                cell.alignment = CTR
        elif '合计' in str(a):
            for cell in (ca, cb, cc):
                cell.fill = TOTAL_FILL
                cell.font = F_BOLD
        if isinstance(b, (int, float)):
            cb.number_format = MONEY
            cb.alignment = RIGHT


# ── 对外付款 付款单（支持合并组：多渠道共 1 张付款单） ─────────
def _render_external_payment(ws, group_info, ci):
    """group_info: pipeline._group_by_merge() 产出的一项 {key,mode,channels,all_emps}"""
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 28
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 40

    title_main = f"对外付款-{group_info['key']}"
    emps = group_info['all_emps']
    n = len(emps)
    real_pay = round(sum(_n(e.get('实发合计')) for e in emps), 2)
    tax_total = round(sum(_n(e.get('个税')) for e in emps), 2)

    service_fee = sum(_n(c.get('月度服务费')) for c, _ in group_info['channels'])
    disability = sum(_n(c.get('月度残保金')) for c, _ in group_info['channels'])

    ws.cell(row=1, column=1, value=ci.get('客户全称', '')).font = F_TITLE
    ws.merge_cells('A1:C1')
    ws.cell(row=1, column=1).alignment = LEFT
    ws.cell(row=2, column=1,
            value=f"{ci.get('客户简称','')}{ci.get('服务周期','')}工资-{group_info['key']}发薪 付款单").font = F_TITLE
    ws.merge_cells('A2:C2')

    # 取本合并组第 1 个渠道作为代表的收款信息（通常同组共账号）
    first_ch = group_info['channels'][0][0] if group_info['channels'] else {}

    rows = [
        ('项目', '金额', '备注'),
        (f'{ci.get("服务周期","")}{ci.get("客户简称","")}工资-{title_main}实发',
         real_pay, f'{n} 人'),
        (f'{ci.get("服务周期","")}{ci.get("客户简称","")}工资-{title_main}个税',
         tax_total, ''),
    ]
    if service_fee:
        rows.append(('服务费', round(service_fee, 2), ''))
    if disability:
        rows.append(('残保金', round(disability, 2), ''))
    grand = round(real_pay + tax_total + service_fee + disability, 2)
    rows.append(('═══ 付款合计 ═══', grand, ''))
    rows.append(('', '', ''))
    rows.append(('户名', first_ch.get('收款户名', ''), ''))
    rows.append(('账号', first_ch.get('收款账号', ''), ''))
    rows.append(('开户行', first_ch.get('开户行', ''), ''))
    rows.append(('打款截止', first_ch.get('打款截止', ''), ''))
    rows.append(('备注', first_ch.get('备注', ''), ''))

    for r_idx, (a, b, c) in enumerate(rows, start=4):
        ca = ws.cell(row=r_idx, column=1, value=a)
        cb = ws.cell(row=r_idx, column=2, value=b)
        cc = ws.cell(row=r_idx, column=3, value=c)
        for cell in (ca, cb, cc):
            cell.border = BORDER
            cell.font = F_NORM
            cell.alignment = LEFT
        if a == '项目':
            for cell in (ca, cb, cc):
                cell.fill = SUB_FILL
                cell.font = F_SUB
                cell.alignment = CTR
        elif '合计' in str(a):
            for cell in (ca, cb, cc):
                cell.fill = TOTAL_FILL
                cell.font = F_BOLD
        if isinstance(b, (int, float)):
            cb.number_format = MONEY
            cb.alignment = RIGHT


# ── 社保通付款单（合并多渠道，显示每个渠道明细行） ─────────
def _render_shebaotong_payment(ws, group_info, ci):
    """社保通这类把多个子渠道（哈尔滨/邯郸）并成一张，每个子渠道独立一行。"""
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 26
    ws.column_dimensions['B'].width = 12
    ws.column_dimensions['C'].width = 14
    ws.column_dimensions['D'].width = 14
    ws.column_dimensions['E'].width = 14
    ws.column_dimensions['F'].width = 16
    ws.column_dimensions['G'].width = 32

    ws.cell(row=1, column=1, value=ci.get('客户全称', '')).font = F_TITLE
    ws.merge_cells('A1:G1')
    ws.cell(row=2, column=1,
            value=f"{ci.get('客户简称','')}{ci.get('服务周期','')}工资-{group_info['key']}发薪 付款单").font = F_TITLE
    ws.merge_cells('A2:G2')

    head = ['子渠道', '人次', '工资', '个税', '残保金', '服务费', '备注']
    _write_head_row(ws, 4, head)

    total_wage = total_tax = total_disa = total_fee = 0.0
    total_n = 0
    r = 5
    first_ch = None
    for ch, emps in group_info['channels']:
        if first_ch is None:
            first_ch = ch
        n = len(emps)
        wage = round(sum(_n(e.get('实发合计')) for e in emps), 2)
        tax = round(sum(_n(e.get('个税')) for e in emps), 2)
        disa = _n(ch.get('月度残保金'))
        fee = _n(ch.get('月度服务费'))
        vals = [ch.get('输出简称') or ch.get('发薪地'), n, wage, tax, disa, fee, ch.get('备注', '')]
        _write_body_row(ws, r, vals, money_cols={3, 4, 5, 6})
        total_n += n
        total_wage += wage
        total_tax += tax
        total_disa += disa
        total_fee += fee
        r += 1
    _write_total_row(ws, r, ['合计', total_n, round(total_wage, 2), round(total_tax, 2),
                             round(total_disa, 2), round(total_fee, 2), ''],
                     money_cols={3, 4, 5, 6})
    r += 2
    grand = round(total_wage + total_tax + total_disa + total_fee, 2)
    ws.cell(row=r, column=1, value='付款合计').font = F_BOLD
    cb = ws.cell(row=r, column=2, value=grand)
    cb.font = F_BOLD
    cb.number_format = MONEY
    cb.alignment = RIGHT
    for cc in (ws.cell(row=r, column=1), cb):
        cc.fill = TOTAL_FILL
        cc.border = BORDER
    r += 2
    ws.cell(row=r, column=1, value='户名').font = F_BOLD
    ws.cell(row=r, column=2, value=(first_ch or {}).get('收款户名', ''))
    ws.cell(row=r + 1, column=1, value='账号').font = F_BOLD
    ws.cell(row=r + 1, column=2, value=(first_ch or {}).get('收款账号', ''))
    ws.cell(row=r + 2, column=1, value='开户行').font = F_BOLD
    ws.cell(row=r + 2, column=2, value=(first_ch or {}).get('开户行', ''))


# ── 转易优聘 付款 / 开票（客户 → 易优聘） ────────────────
def _render_yiyoupin_payment(ws, group_info, ci, mode='付款'):
    """转易优聘：所有分公司合并成一份付款/开票。"""
    ws.sheet_view.showGridLines = False
    ws.column_dimensions['A'].width = 26
    ws.column_dimensions['B'].width = 22
    ws.column_dimensions['C'].width = 40

    emps = group_info['all_emps']
    n = len(emps)
    wage = round(sum(_n(e.get('实发合计')) for e in emps) + sum(_n(e.get('个税')) for e in emps), 2)
    service_fee = round(sum(_n(c.get('月度服务费')) for c, _ in group_info['channels']), 2)
    tax_rate = ci.get('服务费税率') or 0
    tax_fee = round((wage + service_fee) * tax_rate, 2)
    total = round(wage + service_fee + tax_fee, 2)

    title2 = f"上海易优聘人力资源有限公司 UR工资  {'付款' if mode=='付款' else '开票'}"
    ws.cell(row=1, column=1, value=ci.get('客户全称', '')).font = F_TITLE
    ws.merge_cells('A1:C1')
    ws.cell(row=2, column=1, value=title2).font = F_TITLE
    ws.merge_cells('A2:C2')
    ws.cell(row=3, column=1, value=f"服务周期：{ci.get('服务周期','')}").font = F_BOLD
    ws.merge_cells('A3:C3')

    rows = [
        ('项目', '金额', '说明'),
        ('工资（含实发+个税）', wage, f'{n} 人'),
        ('服务费', service_fee, ''),
        ('税费', tax_fee, f'(工资+服务费)×{tax_rate * 100:.2f}%'),
        (f'═══ {mode}合计 ═══', total, ''),
        ('', '', ''),
    ]
    # 分公司明细
    rows.append(('分公司', '人次', '说明'))
    for ch, es in group_info['channels']:
        rows.append((ch.get('输出简称') or ch.get('发薪地'), len(es), ch.get('收款户名', '')))

    for r_idx, (a, b, c) in enumerate(rows, start=5):
        ca = ws.cell(row=r_idx, column=1, value=a)
        cb = ws.cell(row=r_idx, column=2, value=b)
        cc = ws.cell(row=r_idx, column=3, value=c)
        for cell in (ca, cb, cc):
            cell.border = BORDER
            cell.font = F_NORM
            cell.alignment = LEFT
        if a == '项目' or a == '分公司':
            for cell in (ca, cb, cc):
                cell.fill = SUB_FILL
                cell.font = F_SUB
                cell.alignment = CTR
        elif '合计' in str(a):
            for cell in (ca, cb, cc):
                cell.fill = TOTAL_FILL
                cell.font = F_BOLD
        if isinstance(b, (int, float)):
            cb.number_format = MONEY
            cb.alignment = RIGHT


# ── 基于样本表单的模板填充渲染 ─────────────────────
def _load_form_template_ws(dst_wb: Workbook, new_sheet_name: str,
                           src_sheet: str = _FORM_SHEET_NAME):
    """从样本 xlsx 加载指定 Sheet 到目标 workbook，命名为 new_sheet_name。

    默认拷贝『示例表单』（发放申请/付款单共用）；也可以传『付款通知』来拷贝
    7 列布局的增值税明细表（转易优聘-开票/付款用）。
    """
    src_wb = load_workbook(_SAMPLE_PATH)
    if src_sheet not in src_wb.sheetnames:
        raise RuntimeError(f'样本文件 {_SAMPLE_PATH} 缺少 Sheet『{src_sheet}』')
    src = src_wb[src_sheet]

    # 目标 Sheet
    dst = dst_wb.create_sheet(title=new_sheet_name)

    # 列宽
    for col, dim in src.column_dimensions.items():
        if dim.width:
            dst.column_dimensions[col].width = dim.width

    # 行高
    for row_idx, dim in src.row_dimensions.items():
        if dim.height:
            dst.row_dimensions[row_idx].height = dim.height

    # 复制每个单元格（值 + 样式）
    for row in src.iter_rows():
        for cell in row:
            new_cell = dst.cell(row=cell.row, column=cell.column, value=cell.value)
            if cell.has_style:
                new_cell.font = copy(cell.font)
                new_cell.fill = copy(cell.fill)
                new_cell.border = copy(cell.border)
                new_cell.alignment = copy(cell.alignment)
                new_cell.number_format = cell.number_format
                new_cell.protection = copy(cell.protection)

    # 合并单元格
    for mr in src.merged_cells.ranges:
        dst.merge_cells(str(mr))

    # 页面/打印设置（尽量保留）
    dst.page_setup = copy(src.page_setup)
    dst.print_options = copy(src.print_options)
    dst.page_margins = copy(src.page_margins)
    dst.sheet_properties.tabColor = src.sheet_properties.tabColor

    src_wb.close()
    return dst


# 表单区块：明细行起点 / 合计行 / 备注行
_FORM_DETAIL_ROWS = (16, 17, 18, 19, 20)   # 预留 5 行明细
_FORM_TOTAL_ROW = 21
_FORM_NOTE_ROW = 24


def _fill_form_header(ws, ci: dict[str, Any], title_suffix: str,
                      subtotal: float, recv_lines: list[str]) -> None:
    """填表单上半部分：标题、合计金额、右侧汇款信息框。

    ci:          客户信息
    title_suffix: 如 "小友发薪   付款单" / "小友 发放申请单"
    subtotal:    付款合计小写金额
    recv_lines:  右侧汇款信息 4 行文本（账户名 / 账号 / 开户行 / 币种）
    """
    # A1 客户全称（样本固定"池州创铭景宏服务外包有限公司"，我们用客户全称覆盖）
    ws['A1'] = ci.get('客户全称', '') or ws['A1'].value

    # A2 副标题：发薪渠道.别名 + 服务周期 + 客户简称 + 表格名称
    ws['A2'] = _form_title_line2(ci, title_suffix)

    # N4 申请日期（填实际日期替代 TODAY() 公式，避免公式在只读环境下不显示）
    today = _dt.date.today().strftime('%Y/%m/%d')
    ws['N4'] = today

    # B5 首段说明：把"本月X日"/"本月_日" 统一替换为客户信息.付款日
    _replace_pay_day_in_b5(ws, ci)

    # D8 / D9 合计金额
    # D8 保留样本里的 =H21 公式，合计会随明细行自动重算（满足"合计用公式"要求）
    ws['D8'] = '=H21'
    # D9 中文大写由代码按实发合计直接写入（Excel 无原生公式生成中文大写金额）
    ws['D9'] = _cn_capital(float(subtotal or 0))

    # 右侧汇款信息 4 行
    targets = ['K8', 'K9', 'K10', 'K11']
    for i, line in enumerate(recv_lines[:4]):
        ws[targets[i]] = line


def _fill_form_details(ws, items: list[tuple[str, int, float, str]]) -> None:
    """填明细行（费用明细 / 人次 / 支付金额 / 备注）。

    items: [(描述, 人次或None, 金额, 备注), ...]
    - 最多 5 行（表单预留 16~20 行）；超出的用户可扩模板或我们再插行处理。
    - 合计行 B21='付款合计'、E21=SUM、H21=SUM 已由样本公式覆盖，但 =SUM 公式
      指向 H16:H20，我们要确保公式引用范围正确。
    """
    # 清掉样本里 16~20 行遗留的示例数据（只写合并区主格，避免 MergedCell 异常）
    for row in _FORM_DETAIL_ROWS:
        for col in ('B', 'C', 'E', 'H', 'I'):
            coord = f'{col}{row}'
            cell = ws[coord]
            # 合并区内的从属格只读，只能通过主格清值
            if type(cell).__name__ == 'MergedCell':
                continue
            cell.value = None

    for idx, (desc, cnt, amt, remark) in enumerate(items[:5]):
        r = _FORM_DETAIL_ROWS[idx]
        ws[f'B{r}'] = idx + 1
        ws[f'C{r}'] = desc
        if cnt is not None:
            # E16 是 E16:E17 合并格的主格（只有奇数起点行是主格）
            cell = ws[f'E{r}']
            if type(cell).__name__ != 'MergedCell':
                cell.value = cnt
        ws[f'H{r}'] = round(float(amt or 0), 2)
        if remark:
            ws[f'I{r}'] = remark

    # 修正合计行公式：让 E21/H21 覆盖全部 5 个预留明细行，确保人次/金额都能被 SUM 正确累加
    # （样本默认 E21=SUM(E16:E17) 只加前 2 行，这里扩展到 E16:E20/H16:H20）
    e_cell = ws[f'E{_FORM_TOTAL_ROW}']
    if type(e_cell).__name__ != 'MergedCell':
        e_cell.value = f'=SUM(E{_FORM_DETAIL_ROWS[0]}:E{_FORM_DETAIL_ROWS[-1]})'
    h_cell = ws[f'H{_FORM_TOTAL_ROW}']
    if type(h_cell).__name__ != 'MergedCell':
        h_cell.value = f'=SUM(H{_FORM_DETAIL_ROWS[0]}:H{_FORM_DETAIL_ROWS[-1]})'


def _fill_form_note(ws, note: str, ci: dict[str, Any] | None = None) -> None:
    """填底部备注行（B24）和签字栏（B/E/H/K 28）。

    用户要求备注、制表人、部门审核名字默认留空。传入的 note 会覆盖 B24；
    如果 note 为空字符串，则强制清空样本里的占位值。

    签字栏姓名按客户信息.制表人/部门审核/财务审核/总经办 填充；为空就清空。
    """
    ws[f'B{_FORM_NOTE_ROW}'] = note or None

    # 签字栏：保留 label（制表人：/部门审核：/财务审核：/总经办：），用客户信息里的姓名填充
    # 样本坐标：B28='制表人：' C28=姓名
    #          E28='部门审核：' F28=姓名
    #          H28='财务审核：' I28=姓名
    #          K28='总经办：'  L28=姓名
    _fill_signers(ws, ci or {}, 28)


# 阿拉伯数字 → 中文大写金额
_CN_DIGITS = '零壹贰叁肆伍陆柒捌玖'
_CN_UNITS = ['', '拾', '佰', '仟']
_CN_SECTIONS = ['', '万', '亿', '万亿']


def _cn_int(n: int) -> str:
    if n == 0:
        return '零'
    out = []
    section_idx = 0
    while n > 0:
        sec = n % 10000
        s = _cn_section(sec)
        if s:
            out.append(s + _CN_SECTIONS[section_idx])
        elif out and not out[-1].startswith('零'):
            out.append('零')
        n //= 10000
        section_idx += 1
    return ''.join(reversed(out)).strip('零') or '零'


def _cn_section(n: int) -> str:
    out = []
    pos = 0
    while n > 0:
        d = n % 10
        if d != 0:
            out.append(_CN_DIGITS[d] + _CN_UNITS[pos])
        elif out and not out[-1].startswith('零'):
            out.append('零')
        n //= 10
        pos += 1
    s = ''.join(reversed(out)).strip('零')
    return s or ''


def _cn_capital(amount: float) -> str:
    """把金额转为中文大写，如『肆佰叁拾万捌仟贰佰玖拾陆元肆角贰分』"""
    if amount is None:
        return ''
    neg = amount < 0
    amount = abs(amount)
    yuan = int(amount)
    cents = int(round((amount - yuan) * 100))
    s = _cn_int(yuan) + '元'
    if cents == 0:
        s += '整'
    else:
        jiao = cents // 10
        fen = cents % 10
        if jiao:
            s += _CN_DIGITS[jiao] + '角'
        if fen:
            s += _CN_DIGITS[fen] + '分'
    return ('负' if neg else '') + s


# ── 基于表单模板的『发放申请』『付款单』渲染入口 ─────
def _render_form_dispatch(wb: Workbook, sheet_name: str, ci: dict[str, Any],
                          title_suffix: str, emps: list[dict[str, Any]],
                          extra_items: list[tuple[str, float]] | None = None,
                          note: str = '',
                          recv_lines: list[str] | None = None) -> None:
    """发放申请：实发 + 个税 + 额外项（服务费/残保金...）"""
    n = len(emps)
    real_pay = round(sum(_n(e.get('实发合计')) for e in emps), 2)
    tax_total = round(sum(_n(e.get('个税')) for e in emps), 2)
    period = str(ci.get('服务周期', '')).strip()
    client_short = str(ci.get('客户简称', '')).strip()

    items: list[tuple[str, int | None, float, str]] = [
        (f"{period}{client_short}工资-{title_suffix.split(' ')[0]} 实发", n, real_pay, ''),
        (f"{period}{client_short}工资-{title_suffix.split(' ')[0]} 个税", None, tax_total, ''),
    ]
    if extra_items:
        for label, amt in extra_items:
            if _n(amt) > 0:
                items.append((label, None, _n(amt), ''))

    subtotal = round(sum(amt for _, _, amt, _ in items), 2)
    if recv_lines is None:
        recv_lines = ['账户名称：', '账号：', '开户行：', '账号币种：   人民币']

    ws = _load_form_template_ws(wb, sheet_name)
    _fill_form_header(ws, ci, title_suffix, subtotal, recv_lines)
    _fill_form_details(ws, items)
    _fill_form_note(ws, note, ci)


def _render_form_payment(wb: Workbook, sheet_name: str, ci: dict[str, Any],
                         title_suffix: str, items: list[tuple[str, int | None, float, str]],
                         recv_lines: list[str], note: str = '') -> None:
    """付款单：按传入的 items 直接写（费用明细/人次/金额/备注）。"""
    subtotal = round(sum(_n(amt) for _, _, amt, _ in items), 2)
    ws = _load_form_template_ws(wb, sheet_name)
    _fill_form_header(ws, ci, title_suffix, subtotal, recv_lines)
    _fill_form_details(ws, items)
    _fill_form_note(ws, note, ci)


# ── 基于『社保通模板』的付款单（社保通组用） ──────────────
# 模板结构（用户在 ur_output_sample.xlsx 里维护）：
#   · A1 客户全称 / A2 标题
#   · N4 申请日期 / B5 说明
#   · D8 小写合计（=H22）/ D9 大写
#   · K8~K11 汇款信息 4 行
#   · 15 行表头
#   · 16~19 行数据（4 行固定项：工资/个税/残保/服务费）
#         C16:D19 / I16:I19 跨 4 行合并：C16='202512UR工资-社保通发薪'（主格在 row16）
#         E 列填项目名（每行独立）：工资/个税/残保/服务费
#         H 列填金额
#         I16='已提前垫付支付' 在 row16 主格
#   · 22 行合计 H22=SUM(H16:H21)
#   · 25-27 行业务备注
#   · 29 行签字栏（B/E/H/K 列 label，C/F/I/L 列填姓名）
_SBT_DATA_ROWS = (16, 17, 18, 19)   # 社保通：4 行固定项
_SBT_TOTAL_ROW = 22                  # 合计行
_SBT_NOTE_ROW = 25                   # 业务备注起始行
_SBT_SIGNER_ROW = 29                 # 签字行


def _render_shebaotong_payment(
    wb: Workbook, sheet_name: str, ci: dict[str, Any],
    title_suffix: str,
    real_pay: float, tax_total: float,
    disability: float, service_fee: float,
    recv_lines: list[str],
    include_tax: bool = True,
) -> None:
    """用『社保通模板』渲染社保通组的付款单（4 行固定项：工资/个税/残保/服务费）。

    social_保通和示例表单的差异：
    - 数据行只有 4 行（16~19），且 C16:D19 / I16:I19 跨 4 行合并
    - 每行只填 E（项目名）和 H（金额），其它格不动
    - 合计行在 row 22，签字行在 row 29

    real_pay/tax_total/disability/service_fee：组级别的合计值
    include_tax: True=工资/个税分两行；False=个税合并入工资行（个税行金额置 0）
    """
    ws = _load_form_template_ws(wb, sheet_name, src_sheet=_SHEBAOTONG_SHEET_NAME)

    client_short = str(ci.get('客户简称', '')).strip()

    # —— 标题
    ws['A1'] = ci.get('客户全称', '') or ws['A1'].value
    ws['A2'] = _form_title_line2(ci, title_suffix)

    # —— 申请日期 N4（保留模板里的 =TODAY() 公式）
    # —— B5 说明：把"本月X日"替换为客户信息.付款日
    _replace_pay_day_in_b5(ws, ci)

    # —— D8/D9 合计（D8 保留 =H22，大写自己写字符串）
    subtotal = round(real_pay + tax_total + disability + service_fee, 2)
    ws['D8'] = '=H22'
    ws['D9'] = _cn_capital(subtotal)

    # —— 汇款信息 K8~K11
    targets = ['K8', 'K9', 'K10', 'K11']
    for i, line in enumerate(recv_lines[:4]):
        ws[targets[i]] = line

    # —— 数据行：只写 E（项目名）和 H（金额）；C/D/I 列已合并到 row16 主格，模板原值保留
    # row 16 主格：C16='202512XX工资-社保通发薪'、I16='已提前垫付支付'
    # 我们只覆盖 C16 让它带客户简称和周期
    ws['C16'] = f'{str(ci.get("服务周期", "")).strip()}{client_short}工资-{title_suffix}'

    # 包含个税：工资=实发，个税=个税；不包含：工资=实发+个税，个税行金额=0
    if include_tax:
        wage_amount = real_pay
        tax_amount = tax_total
    else:
        wage_amount = round(real_pay + tax_total, 2)
        tax_amount = 0
    items = [
        # (label, amount, is_formula)
        # 当前阶段：金额一律按手动填写（直接填数值）
        # 后期扩展：如需让 Excel 自己算（例如服务费 = 人次×单价、残保金 = 工资×比例），
        # 把对应行的 amount 改成 '=G18*某单价' 这样的公式字符串即可，渲染逻辑无需改
        ('工资',   wage_amount,     False),
        ('个税',   tax_amount,      False),
        ('残保金', disability,      False),
        ('服务费', service_fee,     False),
    ]
    for idx, (label, amount, is_formula) in enumerate(items):
        r = _SBT_DATA_ROWS[idx]
        # E 列项目名
        e_cell = ws[f'E{r}']
        if type(e_cell).__name__ != 'MergedCell':
            e_cell.value = label
        # H 列金额：手动模式填 round(数值)，公式模式直接传 '=...' 字符串
        h_cell = ws[f'H{r}']
        if type(h_cell).__name__ != 'MergedCell':
            if is_formula and isinstance(amount, str) and amount.startswith('='):
                h_cell.value = amount
            else:
                h_cell.value = round(float(amount or 0), 2)

    # —— 合计行 H22：显式写 SUM 公式，避免依赖样本模板里继承的旧公式
    # 这样无论 H18/H19 是手动数值还是后期改成公式，合计都能自动加总
    ws['H22'] = f'=SUM(H{_SBT_DATA_ROWS[0]}:H{_SBT_DATA_ROWS[-1] + 2})'

    # —— 业务备注：清空 row 25/26/27 的客户专属说明（保留 label "注1：" 后面的内容清空）
    # 样本里 B25/B26/B27 是客户专属注释，新客户不一定适用 → 清空
    for coord in ('B25', 'B26', 'B27'):
        cell = ws[coord]
        if type(cell).__name__ != 'MergedCell':
            cell.value = None

    # —— 签字栏（row 29）：用客户信息里的姓名
    _fill_signers(ws, ci, _SBT_SIGNER_ROW)


# ── 基于『付款通知』模板的增值税明细付款单（转易优聘 开票/付款用） ─────
# 付款通知样本结构（7 列）：序号 / 开票内容 / 费用列项 / 费用明细 / 人次 / 金额 / 备注
#   B列=序号  C列=开票内容  D列=费用列项  E-F列=费用明细(合并)  G列=人次  H列=金额  I列=备注
# 数据行范围：16~22（预留 7 行）
# 合计行 B23:G23='合计:'（合并）  H23=SUM  I23='应到款'
# 底部：B25='实付金额...'  B28='开票金额:'
_NOTICE_DATA_ROWS = (16, 17, 18, 19, 20, 21, 22, 23)   # 转易优聘模板：8 行数据
_NOTICE_TOTAL_ROW = 24                                 # 合计行
_NOTICE_INVOICE_AMT_ROW = 25                           # 开票金额行
# 模板里 C16:C19 和 D16:D19 合并（社保公积金块），C22:C23 和 D22:D23 合并（服务费+税费块）。
# 填值时只写主格 row16 / row22 的 C/D；其他行的 C/D 是 MergedCell，跳过即可。


def _render_notice_invoice(
    wb: Workbook, sheet_name: str, ci: dict[str, Any],
    title_line2: str,
    rows: list[tuple[str, str, str, str | int | None, float, str]],
    recv_lines: list[str] | None = None,
    note_lines: list[str] | None = None,
) -> None:
    """用『转易优聘开票模板』渲染增值税明细单。

    模板结构（用户已在 ur_output_sample.xlsx 里维护好样式）：
      · 16~19 行：社保/公积金 4 项（C16:C19 + D16:D19 合并）
      · 20 行：商保
      · 21 行：工资小计
      · 22 行：服务费（G22=单价，H22=G21*G22 公式）
      · 23 行：税费
      · 24 行：合计（H24=SUM）
      · 25 行：开票金额
      · 31 行：签字栏
      · 27 行：『开票信息：』

    rows: 最多 8 条 (开票内容, 费用列项, 费用明细, 人次, 金额, 备注)
    - 只写合并块的主格（idx==0 的 C16/D16，idx==6 的 C22/D22）；
    - G22/H22 保留模板公式，pipeline 只填单价 G22 和人次 G21 即可自动算出金额；
    - G21/H21 模板里是跨表公式 `=[1]哈尔滨发放申请!H21`，渲染时会被我们覆盖为实数。
    """
    ws = _load_form_template_ws(wb, sheet_name, src_sheet=_YIYOUPIN_SHEET_NAME)

    # 标题
    ws['A1'] = ci.get('客户全称', '') or ws['A1'].value
    ws['A2'] = _form_title_line2(ci, title_line2)

    # 服务周期 N4
    ws['N4'] = ci.get('服务周期', '') or ws['N4'].value

    # B5 说明里的"本月X日"/"本月_日" 统一替换为客户信息.付款日
    _replace_pay_day_in_b5(ws, ci)

    # 右侧汇款信息（K8~K11）
    if recv_lines:
        for i, line in enumerate(recv_lines[:4]):
            ws[('K8', 'K9', 'K10', 'K11')[i]] = line

    # 清掉 16~23 行 B/E/F/G/H/I 列的占位数据（C/D 列有合并块，不能碰）
    for row in _NOTICE_DATA_ROWS:
        for col in ('B', 'E', 'F', 'G', 'H', 'I'):
            cell = ws[f'{col}{row}']
            if type(cell).__name__ == 'MergedCell':
                continue
            cell.value = None

    # 关键主格 C/D（仅主格可写，合并从属格跳过）
    # 写数据：约定 idx==0/6 处理 C/D 主格
    total = 0.0
    for idx, (kp, fl, fm, cnt, amt, remark) in enumerate(rows[:8]):
        r = _NOTICE_DATA_ROWS[idx]
        # 序号
        cb = ws[f'B{r}']
        if type(cb).__name__ != 'MergedCell':
            cb.value = idx + 1
        # C/D：只写合并块主格（idx 0/4/5/6 是主格；从属格不写）
        for col, v in (('C', kp), ('D', fl)):
            if v is None or v == '':
                continue
            cell = ws[f'{col}{r}']
            if type(cell).__name__ == 'MergedCell':
                continue
            cell.value = v
        # E 费用明细、F 子标签（如"服务费"/"税费"）、G 人次、H 金额、I 备注
        for col, v in (('E', fm), ('G', cnt), ('I', remark)):
            if v is None or v == '':
                continue
            cell = ws[f'{col}{r}']
            if type(cell).__name__ == 'MergedCell':
                continue
            cell.value = v
        # F 列保留模板里的 F22='服务费'、F23='税费' 子标签，不覆盖
        # 金额：服务费行（idx==6）保留 =G21*G22 公式，pipeline 只管填人次+单价
        h_cell = ws[f'H{r}']
        if type(h_cell).__name__ != 'MergedCell':
            if idx == 6 and isinstance(h_cell.value, str) and h_cell.value.startswith('='):
                # 服务费行保留公式，用传入 amt 占位求总
                pass
            else:
                h_cell.value = round(float(amt or 0), 2)
        total += float(amt or 0)

    # 合计（H24）使用公式，金额随明细行自动汇总
    ws[f'H{_NOTICE_TOTAL_ROW}'] = f'=SUM(H{_NOTICE_DATA_ROWS[0]}:H{_NOTICE_DATA_ROWS[-1]})'
    # 开票金额 H25 保留 =H24 公式（模板里已经是 =H24）

    # F8 小写保留 =H25 公式；F9 中文大写用代码写字符串（Excel 无原生公式生成中文大写）
    ws['F8'] = f'=H{_NOTICE_INVOICE_AMT_ROW}'
    ws['F9'] = _cn_capital(round(total, 2))

    # 签字栏：用客户信息里的姓名填充（C31=制表人 / F31=部门审核 / I31=财务审核 / L31=总经办）
    _fill_signers(ws, ci, 31)

    # 额外备注
    if note_lines:
        for i, line in enumerate(note_lines):
            ws.cell(row=28 + i, column=2, value=line)


# ── 拆分 sheet 重排：按前缀分组，组内 付款 → 开票 → 申请 → 明细 ─────────
# 顶部固定 sheet（按业务约定不动），其它一律视为"拆分 sheet"参与重排
_FIXED_TOP_SHEETS = ('汇总', '付款通知', '工资总表', '专项', '个税总表')

# 判定 bucket 时按 明细 > 申请 > 开票 > 付款 的优先级匹配，
# 用 rfind 取关键字最后一次出现的位置，避免 "对外付款-小友付款单" 这种
# 前缀本身含 "付款" 的名字，把前缀认成 "对外"。
# 返回 0=付款 / 1=开票 / 2=申请/发放 / 3=明细 / 4=其它（未归类）
_BUCKET_KEYWORD_TO_RANK = (
    ('明细', 3),
    ('申请', 2),
    ('发放', 2),
    ('开票', 1),
    ('付款', 0),
)

# 剥离前缀尾部常见的连接符 / 修饰字，让 "池州发放" / "转易优聘-" / "转顾问西安发放"
# 都规整为 "池州" / "转易优聘" / "转顾问西安"，便于按渠道分组。
_PREFIX_TRIM_SUFFIXES = ('发放', '-', '_')


def _split_sheet_prefix_and_rank(name: str) -> tuple[str, int]:
    """从 sheet 名抽取「渠道/合并组前缀」+「所属 bucket 排序号」。

    规则：
    - 用 rfind 找最右出现的关键字（明细/申请/开票/付款），匹配到的关键字之前的
      子串视为前缀，去掉尾部 '-'、'_'、'发放' 等附属字符。
    - 没有任一关键字命中时，把整体当成前缀，排序号设为 4（落到末尾）。
    """
    s = str(name or '')
    for kw, rank in _BUCKET_KEYWORD_TO_RANK:
        idx = s.rfind(kw)
        if idx >= 0:
            prefix = s[:idx]
            # 反复去尾，处理 "转顾问-" / "池州发放" 等组合
            changed = True
            while changed and prefix:
                changed = False
                for suffix in _PREFIX_TRIM_SUFFIXES:
                    if prefix.endswith(suffix):
                        prefix = prefix[:-len(suffix)]
                        changed = True
                        break
            return prefix, rank
    return s, 4


def _reorder_split_sheets(wb: Workbook) -> None:
    """把 wb 里的拆分 sheet 重新按"渠道前缀 → 付款/开票/申请/明细"重排。

    顶部固定 sheet（``_FIXED_TOP_SHEETS``）保留在最前且原顺序不动；
    其余 sheet 先按前缀首次出现顺序分组（保留各前缀首次创建的相对位置），
    每组内部按 ``_split_sheet_prefix_and_rank`` 给出的 0~4 排序号稳定排序。
    """
    fixed_set = set(_FIXED_TOP_SHEETS)
    fixed_in_wb = [n for n in wb.sheetnames if n in fixed_set]
    split_in_wb = [n for n in wb.sheetnames if n not in fixed_set]

    # 给每个前缀分配一个"首次出现"序号
    prefix_order: dict[str, int] = {}
    for name in split_in_wb:
        prefix, _ = _split_sheet_prefix_and_rank(name)
        prefix_order.setdefault(prefix, len(prefix_order))

    def _sort_key(item):
        original_idx, name = item
        prefix, rank = _split_sheet_prefix_and_rank(name)
        return (prefix_order[prefix], rank, original_idx)

    split_sorted = [
        name for _, name in sorted(enumerate(split_in_wb), key=_sort_key)
    ]
    wb._sheets = [wb[n] for n in fixed_in_wb + split_sorted]


# ── 对外入口 ─────────────────────────────────────────
def render(result: dict[str, Any], output_path: str) -> str:
    """将 template_pipeline 的计算结果写成 UR 样本结构的 Excel。"""
    wb = Workbook()
    ci = result.get('client_info') or {}
    grouped = result.get('grouped') or []
    merged = result.get('merged') or []
    specials = result.get('specials') or []
    results = result.get('results') or []
    # 渲染过程中的 warnings（如「付款单模板」名不合法）会追加到 result['warnings']
    render_warnings: list[str] = []

    # 1. 汇总
    ws0 = wb.active
    ws0.title = '汇总'
    _render_overview(ws0, result)

    # 2. 付款通知（采用样本模板）
    _render_payment_notice_from_template(wb, '付款通知', result)

    # 3. 工资总表
    ws_sal = wb.create_sheet('工资总表')
    _render_salary_total(ws_sal, results, ci)

    # 4. 专项（可选）
    if specials:
        ws_sp = wb.create_sheet('专项')
        _render_specials(ws_sp, specials)

    # 5. 个税总表
    ws_tax = wb.create_sheet('个税总表')
    _render_tax_summary(ws_tax, results, ci)

    # 6. 按合并组分发
    # 样本里的渠道组顺序：外付款（小友/社保通/…），自发（池州），转易优聘/转顾问（付款+开票，再各分公司发放）
    ext_groups = [g for g in merged if g['mode'] == '外付款']
    self_groups = [g for g in merged if g['mode'] == '自发']
    transfer_groups = [g for g in merged if g['mode'] in ('转易优聘', '转顾问')]
    other_groups = [g for g in merged
                    if g['mode'] not in ('外付款', '自发', '转易优聘', '转顾问')]

    # 外付款：默认 1 个付款单 + 1 个合并明细（受『发薪渠道.生成XX』开关控制）
    for g in ext_groups:
        key = g['key']
        emps = g['all_emps']
        n = len(emps)
        real_pay = round(sum(_n(e.get('实发合计')) for e in emps), 2)
        tax_total = round(sum(_n(e.get('个税')) for e in emps), 2)
        first_ch = g['channels'][0][0] if g['channels'] else {}
        period = str(ci.get('服务周期', '')).strip()
        client_short = str(ci.get('客户简称', '')).strip()
        flags = _resolve_group_flags(g)
        is_external_payment = _resolve_group_external_payment(g)
        form_ci = _ci_with_form_header_company(
            ci, first_ch, yiyoupin_group=_is_yiyoupin_group(g)
        )

        # 模板选择：先看用户在『发薪渠道.付款单模板』里指定的；没指定就按规则自动选
        # （合并组名含『社保通』→ 社保通模板；其它 → 示例表单）
        auto_default = (
            _SHEBAOTONG_SHEET_NAME if '社保通' in str(key) else _FORM_SHEET_NAME
        )
        chosen_tmpl = _resolve_group_template(g, default=auto_default,
                                              warnings=render_warnings)

        recv_lines = [
            f'账户名称：{first_ch.get("收款户名", "")}',
            f'账号：{first_ch.get("收款账号", "")}',
            f'开户行：{first_ch.get("开户行", "")}',
            '账号币种：   人民币',
        ]

        # 付款单
        if flags['pay']:
            if chosen_tmpl == _SHEBAOTONG_SHEET_NAME:
                # 社保通模板：4 行固定项（工资/个税/残保/服务费）
                disability_total = round(
                    sum(_n(c.get('月度残保金')) for c, _ in g['channels']), 2
                )
                service_fee_total = round(
                    sum(_n(c.get('月度服务费')) for c, _ in g['channels']), 2
                )
                _render_shebaotong_payment(
                    wb, _safe_name(
                        _channel_form_sheet_name(first_ch, key, '付款', is_external_payment),
                        f'{key}付款',
                    ),
                    form_ci, f'{key}发薪  付款单',
                    real_pay, tax_total, disability_total, service_fee_total,
                    recv_lines,
                )
            elif chosen_tmpl == _YIYOUPIN_SHEET_NAME:
                # 转易优聘开票模板：8 行增值税明细
                # 外付款组用此模板时：把"工资"放在 row21（工资小计），
                # 服务费/税费放在 row22~23（服务费及税费）
                disability_total = round(
                    sum(_n(c.get('月度残保金')) for c, _ in g['channels']), 2
                )
                service_fee_total = round(
                    sum(_n(c.get('月度服务费')) for c, _ in g['channels']), 2
                )
                # 税费（按客户服务费税率算）
                pay_tax_rate = float(ci.get('服务费税率') or 0)
                # 付款单工资小计固定为实发+个税；『包含个税』只影响发放申请。
                wage_amount = round(real_pay + tax_total, 2)
                tax_fee = round((wage_amount + service_fee_total) * pay_tax_rate, 2)

                rows_inv = [
                    ('增值税普票', '社保公积金费用', '社 保(企业小计)',   0, 0, ''),
                    (None,          None,           '公积金(企业小计)',   0, 0, ''),
                    (None,          None,           '社保（个人小计)',    0, 0, ''),
                    (None,          None,           '公积金(个人小计)',    0, 0, ''),
                    ('增值税专票', '商保费用',       '商保小计',            0, disability_total, ''),
                    ('增值税普票', '工资费用',       '工资小计',            n, wage_amount, ''),
                    ('增值税专票', '人事管理费用',   '服务费及税费',        n, service_fee_total, ''),
                    (None,          None,           None,                  None, tax_fee, ''),
                ]
                _render_notice_invoice(
                    wb, _safe_name(
                        _channel_form_sheet_name(first_ch, key, '付款', is_external_payment),
                        f'{key}付款',
                    ), form_ci,
                    f'{ci.get("客户全称","")} {client_short}{period}工资  付款',
                    rows_inv, recv_lines,
                )
            else:
                # 示例表单（默认）：实发 + 个税 + 子渠道残保/服务费分行
                title_suffix = f"{key}发薪   付款单"
                items = [
                    (f"{period}{client_short}工资-{key}发薪实发", n, real_pay, ''),
                    (f"{period}{client_short}工资-{key}发薪个税", None, tax_total, ''),
                ]
                for ch, es in g['channels']:
                    if _n(ch.get('月度残保金')) > 0:
                        items.append((f'{ch.get("输出简称") or ch.get("发薪地")} 残保金',
                                      None, _n(ch.get('月度残保金')), ''))
                    if _n(ch.get('月度服务费')) > 0:
                        items.append((f'{ch.get("输出简称") or ch.get("发薪地")} 服务费',
                                      None, _n(ch.get('月度服务费')), ''))
                _render_form_payment(
                    wb,
                    _safe_name(
                        _channel_form_sheet_name(first_ch, key, '付款', is_external_payment),
                        f'{key}付款',
                    ),
                    form_ci, title_suffix, items, recv_lines, '',
                )

        # 发放申请（外付款默认不出；用户勾选时用『示例表单』生成）
        if flags['request']:
            short = first_ch.get('输出简称') or key
            if _resolve_group_include_tax(g):
                req_items = [
                    (f"{period}{client_short}工资", n, real_pay, ''),
                    ('个税', None, tax_total, ''),
                ]
            else:
                req_items = [
                    (f"{period}{client_short}工资", n, real_pay, ''),
                ]
            _render_form_payment(
                wb,
                _safe_name(
                    _channel_form_sheet_name(first_ch, short, '发放', is_external_payment),
                    f'{key}申请',
                ),
                form_ci, f'{short} 发放申请单', req_items, recv_lines, '',
            )

        # 开票单（显式勾选时作为兜底输出）
        if flags['invoice']:
            service_fee_total = round(
                sum(_n(c.get('月度服务费')) for c, _ in g['channels']), 2
            )
            disability_total = round(
                sum(_n(c.get('月度残保金')) for c, _ in g['channels']), 2
            )
            tax_rate = float(ci.get('服务费税率') or 0)
            wage_amount = round(real_pay + tax_total, 2)
            tax_fee = round((wage_amount + service_fee_total) * tax_rate, 2)
            _render_notice_invoice(
                wb, _safe_name(
                    _channel_form_sheet_name(first_ch, key, '开票', is_external_payment),
                    f'{key}开票',
                ), form_ci,
                f'{ci.get("客户全称","")} {client_short}{period}工资  开票',
                _invoice_rows_for_wage(n, wage_amount, service_fee_total, tax_fee, disability_total),
                recv_lines,
            )

        # 明细
        if flags['detail']:
            ws2 = wb.create_sheet(_safe_name(
                _channel_form_sheet_name(first_ch, key, '明细', is_external_payment),
                '发放明细',
            ))
            _render_detail_sheet(ws2, key, g['channels'])

    # 自发：默认 1 发放申请 + 1 明细（受『生成XX』开关控制）
    for g in self_groups:
        short = g['channels'][0][0].get('输出简称') if g['channels'] else g['key']
        emps = g['all_emps']
        n = len(emps)
        real_pay = round(sum(_n(e.get('实发合计')) for e in emps), 2)
        tax_total = round(sum(_n(e.get('个税')) for e in emps), 2)
        period = str(ci.get('服务周期', '')).strip()
        client_short = str(ci.get('客户简称', '')).strip()
        flags = _resolve_group_flags(g)
        is_external_payment = _resolve_group_external_payment(g)

        first_ch = g['channels'][0][0] if g['channels'] else {}
        form_ci = _ci_with_form_header_company(
            ci, first_ch, yiyoupin_group=_is_yiyoupin_group(g)
        )
        recv_lines = [
            f'账户名称：{first_ch.get("收款户名", "") or ci.get("收款户名", "")}',
            f'账号：{first_ch.get("收款账号", "") or ci.get("收款账号", "")}',
            f'开户行：{first_ch.get("开户行", "") or ci.get("收款开户行", "")}',
            '账号币种：   人民币',
        ]

        # 发放申请（自发默认）
        if flags['request']:
            if _resolve_group_include_tax(g):
                items = [
                    (f"{period}{client_short}工资", n, real_pay, ''),
                    (f"{period}{client_short}工资-个税", None, tax_total, ''),
                ]
            else:
                items = [
                    (f"{period}{client_short}工资", n, real_pay, ''),
                ]
            _render_form_payment(
                wb,
                _safe_name(
                    _channel_form_sheet_name(first_ch, short, '发放', is_external_payment),
                    '自发申请',
                ),
                form_ci, f'{short} 发放申请单', items, recv_lines, '',
            )

        # 付款单（自发默认不出；勾选时按『付款单模板』选模板，默认用示例表单）
        if flags['pay']:
            chosen_tmpl = _resolve_group_template(g, default=_FORM_SHEET_NAME,
                                                  warnings=render_warnings)
            if chosen_tmpl == _SHEBAOTONG_SHEET_NAME:
                disability_total = round(
                    sum(_n(c.get('月度残保金')) for c, _ in g['channels']), 2
                )
                service_fee_total = round(
                    sum(_n(c.get('月度服务费')) for c, _ in g['channels']), 2
                )
                _render_shebaotong_payment(
                    wb, _safe_name(
                        _channel_form_sheet_name(first_ch, short, '付款', is_external_payment),
                        '自发付款单',
                    ),
                    form_ci, f'{short}  付款单',
                    real_pay, tax_total, disability_total, service_fee_total,
                    recv_lines,
                )
            else:
                pay_items = [
                    (f"{period}{client_short}工资", n, real_pay, ''),
                    (f"{period}{client_short}工资-个税", None, tax_total, ''),
                ]
                _render_form_payment(
                    wb,
                    _safe_name(
                        _channel_form_sheet_name(first_ch, short, '付款', is_external_payment),
                        '自发付款单',
                    ),
                    form_ci, f'{short}  付款单', pay_items, recv_lines, '',
                )

        # 开票单（显式勾选时作为兜底输出）
        if flags['invoice']:
            service_fee_total = round(
                sum(_n(c.get('月度服务费')) for c, _ in g['channels']), 2
            )
            disability_total = round(
                sum(_n(c.get('月度残保金')) for c, _ in g['channels']), 2
            )
            tax_rate = float(ci.get('服务费税率') or 0)
            wage_amount = round(real_pay + tax_total, 2)
            tax_fee = round((wage_amount + service_fee_total) * tax_rate, 2)
            _render_notice_invoice(
                wb, _safe_name(
                    _channel_form_sheet_name(first_ch, short, '开票', is_external_payment),
                    '自发开票',
                ), form_ci,
                f'{ci.get("客户全称","")} {client_short}{period}工资  开票',
                _invoice_rows_for_wage(n, wage_amount, service_fee_total, tax_fee, disability_total),
                recv_lines,
            )

        # 明细
        if flags['detail']:
            ws2 = wb.create_sheet(_safe_name(
                _channel_form_sheet_name(first_ch, short, '明细', is_external_payment),
                '自发明细',
            ))
            _render_detail_sheet(ws2, short, g['channels'])

    # 转易优聘/转顾问：默认只出每分公司发放申请 + 明细；总付款/总开票受显式开关控制
    for g in transfer_groups:
        transfer_mode = g.get('mode') or '转易优聘'
        transfer_label = '转易优聘' if transfer_mode == '转易优聘' else (g.get('key') or '转顾问')
        emps = g['all_emps']
        n_total = len(emps)
        real_pay_all = round(sum(_n(e.get('实发合计')) for e in emps), 2)
        tax_total_all = round(sum(_n(e.get('个税')) for e in emps), 2)
        wage_all = round(real_pay_all + tax_total_all, 2)    # 工资小计 = 实发 + 个税
        period = str(ci.get('服务周期', '')).strip()
        client_short = str(ci.get('客户简称', '')).strip()
        flags = _resolve_group_flags(g)
        is_external_payment = _resolve_group_external_payment(g)
        chosen_pay_tmpl = _resolve_group_template(
            g, default=_FORM_SHEET_NAME, warnings=render_warnings,
        )
        if transfer_mode == '转顾问' and len(g.get('channels', [])) > 1:
            # 转顾问合并组总付款固定使用通用付款表；各分公司付款单再按
            # 子渠道自己的「付款单模板」生成，避免把分公司模板误套到总单。
            chosen_pay_tmpl = _FORM_SHEET_NAME
        first_ch = g['channels'][0][0] if g['channels'] else {}
        yiyoupin_group = _is_yiyoupin_group(g)
        # 合并组级总单（转易优聘-付款 / 转易优聘-开票）：A1 固定为池州创铭景宏服务外包有限公司
        # 转顾问总单：A1 仍按 R7 规则二（睿远）
        form_ci = _ci_with_form_header_company(
            ci, first_ch,
            yiyoupin_group=yiyoupin_group,
            force_default_a1=yiyoupin_group,
        )
        if transfer_mode == '转顾问' and str(g.get('key') or '').strip() == '池州转顾问':
            form_ci['_标题别名'] = _RUIYUAN_FORM_HEADER_COMPANY
        if transfer_mode == '转易优聘':
            recv_lines_inv = [
                '户名：上海易优聘人力资源有限公司',
                '银行账号：',
                '开户行：',
                '账号币种：   人民币',
            ]
            recv_lines_pay = [
                '户名：上海易优聘人力资源有限公司',
                '银行账号：',
                '开户行：招商银行上海长宁支行',
                '账号币种：   人民币',
            ]
        else:
            recv_lines_inv = [
                f'账户名称：{first_ch.get("收款户名", "")}',
                f'账号：{first_ch.get("收款账号", "")}',
                f'开户行：{first_ch.get("开户行", "")}',
                '账号币种：   人民币',
            ]
            recv_lines_pay = list(recv_lines_inv)
            if str(g.get('key') or '').strip() == '池州转顾问':
                recv_lines_inv = [
                    '户名：睿远人力资源顾问（上海）有限公司',
                    '银行账号：121938726710911',
                    '开户行：招商银行上海长宁支行',
                    '账号币种：   人民币',
                ]
                recv_lines_pay = list(recv_lines_inv)

        # 服务费 = 人次 × 单价（从『客户信息』里读；没配就按渠道月度服务费合计兜底）
        fee_per_head = _n(ci.get('转易优聘服务费单价'))
        if fee_per_head > 0:
            service_fee_all = round(fee_per_head * n_total, 2)
        else:
            service_fee_all = round(
                sum(_n(c.get('月度服务费')) for c, _ in g['channels']), 2
            )
        # 开票税率（可单独配置，一般 0%）
        invoice_tax_rate = ci.get('转易优聘开票税率')
        if invoice_tax_rate is None:
            invoice_tax_rate = 0.0
        invoice_tax_fee = round((wage_all + service_fee_all) * float(invoice_tax_rate), 2)

        # 客户侧服务费税率；内部转账模式不生成税费
        pay_tax_rate = float(ci.get('服务费税率') or 0)
        pay_tax_fee = round((wage_all + service_fee_all) * pay_tax_rate, 2)
        if transfer_mode in _INTERNAL_TRANSFER_MODES:
            invoice_tax_fee = 0.0
            pay_tax_fee = 0.0

        # 『转易优聘-开票』按样本 8 行结构填
        # 模板 C16:C19+D16:D19 合并（社保公积金块），C22:C23+D22:D23 合并（服务费税费块）
        # 只有各合并块的主格需要填字符串，其他行传 None 跳过
        if flags['invoice']:
            rows_inv = _invoice_rows_for_wage(n_total, wage_all, service_fee_all, invoice_tax_fee)
            _render_notice_invoice(
                wb, _safe_name(
                    _external_sheet_name(f'{transfer_label}-开票', is_external_payment),
                    '开票',
                ), form_ci,
                f'{transfer_label} {client_short}工资  开票',
                rows_inv, recv_lines_inv,
            )

        # 『转易优聘-付款』用『示例表单』（跟对外付款-小友同款 5 列布局）
        # 项目：工资（实发+个税合计）、服务费，非内部转账时可带税费
        if flags['pay']:
            pay_sheet_name = _safe_name(
                _external_sheet_name(f'{transfer_label}-付款', is_external_payment),
                '转付款',
            )
            if chosen_pay_tmpl == _YIYOUPIN_SHEET_NAME:
                rows_pay = _invoice_rows_for_wage(
                    n_total, wage_all, service_fee_all, pay_tax_fee,
                )
                _render_notice_invoice(
                    wb, pay_sheet_name, form_ci,
                    f'{transfer_label} {client_short}工资  付款',
                    rows_pay, recv_lines_pay,
                )
            elif chosen_pay_tmpl == _SHEBAOTONG_SHEET_NAME:
                _render_shebaotong_payment(
                    wb, pay_sheet_name, form_ci,
                    f'{transfer_label}  付款单',
                    real_pay_all, tax_total_all, 0.0, service_fee_all,
                    recv_lines_pay,
                )
            else:
                items_pay: list[tuple[str, int | None, float, str]] = [
                    (f'{period}{client_short}工资', n_total, wage_all, ''),
                ]
                if service_fee_all > 0:
                    items_pay.append(('服务费', n_total, service_fee_all, ''))
                if pay_tax_fee > 0:
                    items_pay.append(('税费', None, pay_tax_fee, ''))
                _render_form_payment(
                    wb, pay_sheet_name, form_ci,
                    f'{transfer_label}  付款单',
                    items_pay, recv_lines_pay, '',
                )

        # 每分公司付款 / 发放申请 / 发放明细（用每个子渠道自己的开关）
        group_include_tax = _resolve_group_include_tax(g)
        for ch, emps_ch in g['channels']:
            short = ch.get('输出简称') or ch.get('发薪地')
            branch_label = _transfer_branch_label(ch, str(short))
            n = len(emps_ch)
            real_pay = round(sum(_n(e.get('实发合计')) for e in emps_ch), 2)
            tax_total = round(sum(_n(e.get('个税')) for e in emps_ch), 2)
            wage_amount = round(real_pay + tax_total, 2)
            service_fee = round(_n(ch.get('月度服务费')), 2)
            ch_request = ch.get('生成发放申请')
            ch_detail = ch.get('生成明细')
            ch_include_tax = ch.get('包含个税')
            ch_external_payment = _channel_external_payment(ch)
            recv_lines_ch = [
                f'账户名称：{ch.get("收款户名", "")}',
                f'账号：{ch.get("收款账号", "")}',
                f'开户行：{ch.get("开户行", "")}',
                '账号币种：   人民币',
            ]
            # 子渠道字段为 None → 沿用组级开关；转顾问合并组内的分公司付款
            # 只有显式勾选时才额外输出，避免改变转易优聘既有默认行为。
            do_pay = (
                transfer_mode == '转顾问'
                and len(g.get('channels', [])) > 1
                and ch.get('生成付款单') is True
            )
            do_request = ch_request if ch_request is not None else flags['request']
            do_detail = ch_detail if ch_detail is not None else flags['detail']
            include_tax = ch_include_tax if ch_include_tax is not None else group_include_tax

            if do_pay:
                ch_pay_tmpl = _resolve_group_template(
                    {'key': ch.get('发薪地') or short, 'channels': [(ch, emps_ch)]},
                    default=_FORM_SHEET_NAME,
                    warnings=render_warnings,
                )
                pay_sheet_name = _safe_name(
                    _channel_form_sheet_name(ch, str(short), '付款', ch_external_payment),
                    '转顾问付款',
                )
                ch_form_ci = _ci_with_form_header_company(ci, ch, yiyoupin_group=False)
                if ch_pay_tmpl == _YIYOUPIN_SHEET_NAME:
                    _render_notice_invoice(
                        wb,
                        pay_sheet_name,
                        ch_form_ci,
                        f'{short} {client_short}工资  付款',
                        _invoice_rows_for_wage(n, wage_amount, service_fee, 0.0),
                        recv_lines_ch,
                    )
                elif ch_pay_tmpl == _SHEBAOTONG_SHEET_NAME:
                    _render_shebaotong_payment(
                        wb,
                        pay_sheet_name,
                        ch_form_ci,
                        f'{short}  付款单',
                        real_pay,
                        tax_total,
                        0.0,
                        service_fee,
                        recv_lines_ch,
                    )
                else:
                    items_pay: list[tuple[str, int | None, float, str]] = [
                        (f'{period}{client_short}工资', n, wage_amount, ''),
                    ]
                    if service_fee > 0:
                        items_pay.append(('服务费', n, service_fee, ''))
                    _render_form_payment(
                        wb,
                        pay_sheet_name,
                        ch_form_ci,
                        f'{short}  付款单',
                        items_pay,
                        recv_lines_ch,
                        '',
                    )

            if do_request:
                if include_tax:
                    items_req = [
                        (f'{period}{client_short}工资', n, real_pay, ''),
                        ('个税', None, tax_total, ''),
                    ]
                else:
                    items_req = [
                        (f'{period}{client_short}工资', n, real_pay, ''),
                    ]
                _render_form_payment(
                    wb,
                    _safe_name(
                        _channel_form_sheet_name(ch, str(short), '发放', ch_external_payment),
                        '易优聘申请',
                    ),
                    # 分公司发放申请：A1 走 R7 规则一/二/三，A2 用渠道自身别名（不固定为"上海易优聘…"）
                    _ci_with_form_header_company(ci, ch, yiyoupin_group=False),
                    f'{branch_label} 发放申请单', items_req, recv_lines_ch, '',
                )

            if do_detail:
                ws_det = wb.create_sheet(_safe_name(
                    _channel_form_sheet_name(ch, str(short), '明细', ch_external_payment),
                    '易优聘明细',
                ))
                _render_detail_sheet(ws_det, branch_label, [(ch, emps_ch)])

    # 其它未归类：保底兜出一份明细
    for g in other_groups:
        key = g['key']
        ws = wb.create_sheet(_safe_name(f'{key}-明细', '未归类'))
        _render_detail_sheet(ws, key, g['channels'])

    # 拆分 sheet 重排：按 付款 → 开票 → 申请 → 明细 顺序集中排列。
    # 顶部固定 sheet（汇总/付款通知/工资总表/专项/个税总表）保留在最前，原顺序不动。
    _reorder_split_sheets(wb)

    wb.save(output_path)
    # 把渲染过程产生的 warnings 合并进 result['warnings']（不破坏老 caller）
    if render_warnings:
        existing = result.get('warnings')
        if isinstance(existing, list):
            existing.extend(render_warnings)
        else:
            result['warnings'] = list(render_warnings)
    return output_path

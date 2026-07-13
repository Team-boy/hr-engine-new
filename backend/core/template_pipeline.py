"""UR 范本直算管线（需求变更版：纯透传，不再计算）。

原始版本（v1）：根据应发合计/社保/公积金/专项自己跑 compute_monthly_tax 算税。
当前版本（v2）：客户在 Excel 里已经把『本月计税工资 / 个税 / 实发合计 / 实发1』
全部手工填好，系统不再做任何税务计算，职责变成：

  1. 透传：原封不动把 Excel 里的数字搬到结果结构里
  2. 分组：按发薪渠道（支持多别名）把员工拆到对应渠道桶里
  3. 汇总：给前端/预览/付款通知出一份全员合计
  4. 合并专项：adapter 已经把专项按身份证/姓名匹配回填到员工记录，pipeline 原样带出

约束（AGENTS.md）：
  - 不调用 core/tax.py，避免误算
  - 不写数据库，不依赖上月数据
  - 输出结构和老版本（v1）保持兼容：results / grouped / summary / warnings / meta
"""
from __future__ import annotations

from typing import Any


# ── 基础工具 ──────────────────────────────────────────
def _n(v) -> float:
    if v is None:
        return 0.0
    try:
        return float(v)
    except (TypeError, ValueError):
        return 0.0


def _round2(x: float) -> float:
    return round(x + 1e-9 if x >= 0 else x - 1e-9, 2)


# ── 单人透传 ──────────────────────────────────────────
def _passthrough_one(emp: dict[str, Any]) -> dict[str, Any]:
    """把 adapter 读到的单条员工记录原样整理成下游可用的结构。

    金额字段全部取自 Excel，不做任何再计算，只做 round(2)。
    """
    gross = _n(emp.get('应发合计'))

    # 社保公司合计 / 个人合计：优先取 Excel 里的『社保合计(公司)/(个人)』
    # 没填则按明细求和（向后兼容）。
    ss_company_total = _n(emp.get('社保合计_公司'))
    if ss_company_total == 0:
        ss_company_total = (
            _n(emp.get('养老_公司')) + _n(emp.get('医疗_公司')) + _n(emp.get('失业_公司'))
            + _n(emp.get('生育_公司')) + _n(emp.get('工伤_公司')) + _n(emp.get('重大医疗_公司'))
            + _n(emp.get('社保补缴_公司')) + _n(emp.get('残保金_公司')) + _n(emp.get('其他社保'))
        )
    ss_person_total = _n(emp.get('社保合计_个人'))
    if ss_person_total == 0:
        ss_person_total = (
            _n(emp.get('养老_个人')) + _n(emp.get('医疗_个人')) + _n(emp.get('失业_个人'))
            + _n(emp.get('重大医疗_个人')) + _n(emp.get('补充医疗_个人'))
            + _n(emp.get('社保补缴_个人'))
        )

    # 公积金：优先取 Excel 的公积金合计_公司/_个人
    hf_company = _n(emp.get('公积金合计_公司'))
    if hf_company == 0:
        hf_company = _n(emp.get('公积金_公司')) + _n(emp.get('补缴公积金_公司'))
    hf_person = _n(emp.get('公积金合计_个人'))
    if hf_person == 0:
        hf_person = _n(emp.get('公积金_个人')) + _n(emp.get('补缴公积金_个人'))

    # 税务字段：全部取 Excel。仅缺失(None)时做历史兼容兜底；数字 0 是模板明确值。
    taxable_salary = _n(emp.get('本月计税工资'))
    tax = _n(emp.get('个税'))
    raw_real_pay = emp.get('实发合计')
    second_pay = _n(emp.get('实发2金额'))
    if raw_real_pay is None:
        # Excel 未填时兜底：实发合计 = 本月计税 - 个税
        real_pay = _round2(taxable_salary - tax)
    else:
        real_pay = _n(raw_real_pay)
    first_pay = emp.get('实发1')
    if first_pay is None:
        # Excel 未填 实发1 时，按规则兜底：= 实发合计 - 实发2
        first_pay = real_pay - second_pay
    first_pay = _n(first_pay)

    # 专项：adapter 已经按身份证/姓名匹配回填，若无则 0
    monthly_special_ded = _n(emp.get('月专项合计'))
    if monthly_special_ded == 0:
        # 兼容：6 项相加也算一次
        monthly_special_ded = (
            _n(emp.get('子女教育')) + _n(emp.get('赡养老人')) + _n(emp.get('住房贷款'))
            + _n(emp.get('住房租金')) + _n(emp.get('继续教育')) + _n(emp.get('婴幼儿'))
        )

    service_fee = _n(emp.get('劳务费'))

    return {
        # 基础信息透传
        '姓名': emp.get('姓名'),
        '身份证号': emp.get('身份证号'),
        '手机号': emp.get('手机号'),
        '银行卡号': emp.get('银行卡号'),
        '开户银行': emp.get('开户银行'),
        '开户支行': emp.get('开户支行'),
        '发薪地': emp.get('发薪地'),
        '行备注': emp.get('行备注'),
        # 应发
        '应发合计': _round2(gross),
        # 社保
        '社保公司合计': _round2(ss_company_total),
        '社保个人合计': _round2(ss_person_total),
        '社保补缴_公司': _round2(_n(emp.get('社保补缴_公司'))),
        '社保补缴_个人': _round2(_n(emp.get('社保补缴_个人'))),
        '残保金_公司': _round2(_n(emp.get('残保金_公司'))),
        '其他社保': _round2(_n(emp.get('其他社保'))),
        # 公积金
        '公积金公司合计': _round2(hf_company),
        '公积金个人合计': _round2(hf_person),
        # 计税（全部取自 Excel，不再计算）
        '本月计税工资': _round2(taxable_salary),
        '月专项合计': _round2(monthly_special_ded),
        '个税': _round2(tax),
        # 实发
        '实发合计': _round2(real_pay),
        '实发1': _round2(first_pay),
        '实发2金额': _round2(second_pay),
        # 亲属代发透传
        '亲属姓名': emp.get('亲属姓名'),
        '亲属身份证': emp.get('亲属身份证'),
        '亲属手机': emp.get('亲属手机'),
        '亲属银行卡': emp.get('亲属银行卡'),
        '亲属开户银行': emp.get('亲属开户银行'),
        '亲属开户支行': emp.get('亲属开户支行'),
        # 服务费
        '劳务费': _round2(service_fee),
        # 透传原始员工记录（renderer 需要社保分项才能还原 UR 的工资总表）
        '_raw': emp,
    }


# ── 渠道分组 + 汇总 ───────────────────────────────────
def _group_by_channel(results: list[dict[str, Any]], channels: list[dict[str, Any]]):
    ch_by_name: dict[str, dict[str, Any]] = {c['发薪地']: c for c in channels}
    groups: dict[str, list[dict[str, Any]]] = {c['发薪地']: [] for c in channels}
    unknown: list[dict[str, Any]] = []
    for r in results:
        name = r.get('发薪地') or ''
        if name in groups:
            groups[name].append(r)
        else:
            unknown.append(r)
    ordered = [(ch_by_name[c['发薪地']], groups[c['发薪地']]) for c in channels]
    if unknown:
        ordered.append(({'发薪地': '_未归类', '发薪方式': '未归类',
                         '月度服务费': 0, '月度残保金': 0,
                         '收款户名': '', '收款账号': '', '开户行': '', '打款截止': '',
                         '备注': '', '别名': []}, unknown))
    return ordered


def _group_by_merge(grouped_by_channel):
    """把『按渠道』的分组再按『合并组』聚合一层，用于共享付款单/开票。

    返回列表：[{
      'key':        合并组名,
      'mode':       发薪方式,
      'channels':   [(channel_rec, [emp...]), ...],  # 原渠道子项
      'all_emps':   [emp, ...]                       # 合并组下全量员工（按渠道顺序拼接）
    }, ...]
    """
    order: list[str] = []
    bucket: dict[str, dict[str, Any]] = {}
    for ch, emps in grouped_by_channel:
        key = (ch.get('合并组') or '') or ch.get('发薪地', '')
        if key not in bucket:
            bucket[key] = {
                'key': key,
                'mode': ch.get('发薪方式', ''),
                'channels': [],
                'all_emps': [],
            }
            order.append(key)
        bucket[key]['channels'].append((ch, emps))
        bucket[key]['all_emps'].extend(emps)
    return [bucket[k] for k in order]


def _summarize(results: list[dict[str, Any]]) -> dict[str, Any]:
    total_gross = sum(_n(r['应发合计']) for r in results)
    total_taxable = sum(_n(r['本月计税工资']) for r in results)
    total_tax = sum(_n(r['个税']) for r in results)
    total_real = sum(_n(r['实发合计']) for r in results)
    total_first = sum(_n(r['实发1']) for r in results)
    total_second = sum(_n(r['实发2金额']) for r in results)
    total_ss_company = sum(_n(r['社保公司合计']) for r in results)
    total_ss_person = sum(_n(r['社保个人合计']) for r in results)
    total_hf_company = sum(_n(r['公积金公司合计']) for r in results)
    total_hf_person = sum(_n(r['公积金个人合计']) for r in results)
    total_service_fee = sum(_n(r['劳务费']) for r in results)
    total_disability = sum(_n(r['残保金_公司']) for r in results)
    total_other_ss = sum(_n(r['其他社保']) for r in results)
    return {
        'employee_count': len(results),
        'total_gross': _round2(total_gross),
        'total_taxable': _round2(total_taxable),
        'total_tax': _round2(total_tax),
        'total_real_pay': _round2(total_real),
        'total_first_pay': _round2(total_first),
        'total_second_pay': _round2(total_second),
        'total_ss_company': _round2(total_ss_company),
        'total_ss_person': _round2(total_ss_person),
        'total_hf_company': _round2(total_hf_company),
        'total_hf_person': _round2(total_hf_person),
        'total_service_fee': _round2(total_service_fee),
        'total_disability_fund': _round2(total_disability),
        'total_other_ss': _round2(total_other_ss),
    }


# ── 对外接口 ──────────────────────────────────────────
def process(parsed: dict[str, Any]) -> dict[str, Any]:
    """输入 adapter.read() 返回的结构，输出拆分/汇总结果。

    返回::

        {
          'client_info': {...},
          'channels':    [...],              # 原样透传
          'results':     [emp_result...],    # 员工级透传明细
          'grouped':     [(channel, [emp_result,...]), ...],
          'summary':     {...},               # 全员汇总
          'specials':    [...],               # 专项原始表（renderer 会原样写一份 Sheet）
          'warnings':    [...],
          'meta':        {'mode': 'template', 'passthrough': True},
        }
    """
    salaries = parsed.get('salaries') or []
    channels = parsed.get('channels') or []
    client_info = parsed.get('client_info') or {}
    specials = parsed.get('specials') or []

    results = [_passthrough_one(s) for s in salaries]
    grouped = _group_by_channel(results, channels)
    merged = _group_by_merge(grouped)
    summary = _summarize(results)

    return {
        'client_info': client_info,
        'channels': channels,
        'results': results,
        'grouped': grouped,
        'merged': merged,
        'summary': summary,
        'specials': specials,
        'warnings': list(parsed.get('warnings') or []),
        'meta': {'mode': 'template', 'passthrough': True},
    }

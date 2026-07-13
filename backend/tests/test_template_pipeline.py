"""template_pipeline 验证：拿 UR 原表的员工级计算结果做比对。

策略：
1) 用 adapter 解析填好的 工资输入范本.xlsx
2) 用 template_pipeline.process() 跑当月计算
3) 直接打开 data/samples/UR.xlsx 里的 『工资总表原表』，抽取若干员工的原始
   『本月税前工资』/『个税』/『实发合计』列，逐项与 pipeline 结果比对
4) 允许 0.02 元级别的四舍五入差

脚本入口：
    python backend/tests/test_template_pipeline.py
"""
from __future__ import annotations

import os
import sys

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)
ROOT = os.path.dirname(BACKEND)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.adapters import salary_template_adapter as adapter  # noqa: E402
from core import template_pipeline  # noqa: E402
from core.workbook_loader import open_workbook  # noqa: E402

TEMPLATE = os.path.join(ROOT, 'data', 'templates', '工资输入范本.xlsx')
SOURCE = os.path.join(ROOT, 'data', 'samples', 'UR.xlsx')

# 原表『工资总表原表』里各列的 0-based 索引（探查过）
SRC_COL = {
    'name': 0,
    '本月税前工资': 29,   # 本月税前工资-计算个税列
    '个税': 30,
    '实发合计': 31,
    '实发1': 32,
    '身份证号': 33,
    '实发2': 38,
}
SRC_HEADER_ROWS = 2  # 前两行是表头


def load_source_by_id():
    wb = open_workbook(SOURCE, read_only=True, data_only=True)
    ws = wb['工资总表原表']
    by_id = {}
    for i, row in enumerate(ws.iter_rows(values_only=True)):
        if i < SRC_HEADER_ROWS:
            continue
        if not row or row[SRC_COL['name']] in (None, ''):
            continue
        name = str(row[SRC_COL['name']]).strip()
        if name in ('合计', ''):
            continue
        idn = row[SRC_COL['身份证号']]
        if idn is None:
            continue
        idn = str(idn).strip()
        by_id[idn] = {
            'name': name,
            '本月税前工资': row[SRC_COL['本月税前工资']],
            '个税': row[SRC_COL['个税']],
            '实发合计': row[SRC_COL['实发合计']],
            '实发1': row[SRC_COL['实发1']],
            '实发2': row[SRC_COL['实发2']],
        }
    wb.close()
    return by_id


def _to_float(v):
    if v is None:
        return 0.0
    if isinstance(v, (int, float)):
        return float(v)
    s = str(v).strip().replace(',', '').replace(' ', '')
    if s == '' or s == '-':
        return 0.0
    if s.startswith('(') and s.endswith(')'):
        try:
            return -float(s[1:-1])
        except ValueError:
            return 0.0
    try:
        return float(s)
    except ValueError:
        return 0.0


def main():
    parsed = adapter.read(TEMPLATE)
    result = template_pipeline.process(parsed)

    our_by_id = {r['身份证号']: r for r in result['results']}
    src_by_id = load_source_by_id()

    print(f'模板员工数: {len(our_by_id)}  |  原表员工数: {len(src_by_id)}')

    samples = [
        ('411322199001165003', '黄月姣'),
        ('50023719920915176X', '王远琳'),
        ('511323199301106021', '蔡佳荔'),
        ('421087199006296516', '卢露'),
        ('37020319821102381X', '王晓伟'),
        ('500243198412206968', '陶川宁'),    # 应发为 0 的边界
        ('411502200202040048', '李嘉慧'),    # 社保/公积金为 0 的边界
        ('130425198909161629', '张红晓'),    # 走社保通
        ('230902199908180925', '姚宇欣'),    # 社保通-哈尔滨 分项有小数
        ('320823198108301622', '王增娟'),    # 普通中等档
    ]

    ok = 0
    bad = 0
    TOL = 0.02
    headers = ['姓名', '本月税前', '计算税前', '差', '个税', '计算个税', '差', '实发', '计算实发', '差']
    print('\n' + '  '.join(f'{h:>8s}' for h in headers))
    for idn, name in samples:
        src = src_by_id.get(idn)
        ours = our_by_id.get(idn)
        if src is None or ours is None:
            print(f'{name}  ❌ 数据源缺失  src={src is not None}  ours={ours is not None}')
            bad += 1
            continue
        a1, b1 = _to_float(src['本月税前工资']), ours['本月计税工资']
        a2, b2 = _to_float(src['个税']), ours['个税']
        a3, b3 = _to_float(src['实发合计']), ours['实发合计']
        d1, d2, d3 = abs(a1 - b1), abs(a2 - b2), abs(a3 - b3)
        flag = '✅' if max(d1, d2, d3) < TOL else '❌'
        print(f'{name:>8s}  {a1:>8.2f}  {b1:>8.2f}  {d1:>4.2f}  {a2:>8.2f}  {b2:>8.2f}  {d2:>4.2f}  {a3:>8.2f}  {b3:>8.2f}  {d3:>4.2f}  {flag}')
        if flag == '✅':
            ok += 1
        else:
            bad += 1

    # 整体汇总核对
    total_src_taxable = sum(_to_float(src_by_id[i]['本月税前工资']) for i in our_by_id if i in src_by_id)
    total_src_tax = sum(_to_float(src_by_id[i]['个税']) for i in our_by_id if i in src_by_id)
    total_src_real = sum(_to_float(src_by_id[i]['实发合计']) for i in our_by_id if i in src_by_id)
    s = result['summary']
    print('\n=== 整体汇总（与 UR 原表 本月税前/个税/实发）对比 ===')
    print(f'  本月计税: 原表 {total_src_taxable:.2f}   计算 {s["total_taxable"]:.2f}   差 {abs(total_src_taxable - s["total_taxable"]):.2f}')
    print(f'  个税合计: 原表 {total_src_tax:.2f}   计算 {s["total_tax"]:.2f}   差 {abs(total_src_tax - s["total_tax"]):.2f}')
    print(f'  实发合计: 原表 {total_src_real:.2f}   计算 {s["total_real_pay"]:.2f}   差 {abs(total_src_real - s["total_real_pay"]):.2f}')

    # 全员逐行比对，统计偏差
    diff_cnt = {'taxable': 0, 'tax': 0, 'real': 0}
    worst = {'taxable': ('', 0.0), 'tax': ('', 0.0), 'real': ('', 0.0)}
    for idn, ours in our_by_id.items():
        src = src_by_id.get(idn)
        if not src:
            continue
        d1 = abs(_to_float(src['本月税前工资']) - ours['本月计税工资'])
        d2 = abs(_to_float(src['个税']) - ours['个税'])
        d3 = abs(_to_float(src['实发合计']) - ours['实发合计'])
        if d1 > TOL:
            diff_cnt['taxable'] += 1
            if d1 > worst['taxable'][1]:
                worst['taxable'] = (ours['姓名'], d1)
        if d2 > TOL:
            diff_cnt['tax'] += 1
            if d2 > worst['tax'][1]:
                worst['tax'] = (ours['姓名'], d2)
        if d3 > TOL:
            diff_cnt['real'] += 1
            if d3 > worst['real'][1]:
                worst['real'] = (ours['姓名'], d3)
    print('\n=== 全员偏差统计（>0.02 元） ===')
    for k, v in diff_cnt.items():
        w = worst[k]
        print(f'  {k}: 偏差人数={v}  最大偏差={w[1]:.2f}  员工={w[0]}')

    print(f'\n抽样: {ok} 通过 / {bad} 失败')
    return bad == 0


if __name__ == '__main__':
    ok = main()
    raise SystemExit(0 if ok else 1)

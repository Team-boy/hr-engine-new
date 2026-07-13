"""salary_template_adapter 冒烟测试

用 data/samples/UR.xlsx 这份真实样本跑一遍，确认：
  - 4 个 Sheet 均被识别
  - 客户信息 key-value 解析
  - 发薪渠道条数与类型
  - 员工级条数 + 关键字段抽样
不依赖 pytest fixture，直接 python 运行也可以。
"""
from __future__ import annotations

import os
import sys

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)
ROOT = os.path.dirname(BACKEND)
SAMPLE = os.path.join(ROOT, 'data', 'samples', 'UR.xlsx')

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.adapters import salary_template_adapter as adapter  # noqa: E402


def test_match_true_for_ur_sample():
    from core.workbook_loader import open_workbook
    wb = open_workbook(SAMPLE, read_only=True, data_only=True)
    try:
        assert adapter.match(wb.sheetnames) is True
    finally:
        wb.close()


def test_read_ur_sample_counts_and_fields():
    data = adapter.read(SAMPLE)

    # 客户信息
    ci = data['client_info']
    assert ci.get('客户简称') == 'UR'
    assert ci.get('服务周期') == '202512'
    # 税率以小数存储（6.72% → 0.0672）
    rate = ci.get('服务费税率')
    assert rate is not None and abs(rate - 0.0672) < 1e-6
    # 默认劳务费为 17
    assert abs(ci.get('默认劳务费') - 17) < 1e-6

    # 发薪渠道：至少有自发 + 外付款 + 转易优聘 3 类
    channels = data['channels']
    types = {c['发薪方式'] for c in channels}
    assert '自发' in types
    assert '外付款' in types
    assert '转易优聘' in types
    # 社保通-哈尔滨 那条的月度服务费/残保金要对上
    ch_map = {c['发薪地']: c for c in channels}
    shb = ch_map.get('社保通-哈尔滨')
    assert shb is not None
    assert abs(shb['月度服务费'] - 42.26) < 1e-6
    assert abs(shb['月度残保金'] - 106.67) < 1e-6

    # 员工：实际从填好的范本里读出应 ≥ 1000 条
    salaries = data['salaries']
    assert len(salaries) >= 1000

    # 抽样校验
    by_name = {s['姓名']: s for s in salaries}
    assert '黄月姣' in by_name
    huang = by_name['黄月姣']
    assert huang['身份证号'] == '411322199001165003'
    assert abs(huang['应发合计'] - 6613.36) < 1e-6
    assert abs(huang['养老_公司'] - 1225.92) < 1e-6 or abs(huang['养老_公司'] - 1226) < 1  # 可能按 2 位存，也可能按 0 位
    assert abs(huang['劳务费'] - 17) < 1e-6

    cai = by_name['蔡佳荔']
    # 专项：子女 6000 + 继续教育 1200 + 婴幼 6000
    assert cai['子女教育'] == 6000
    assert cai['继续教育'] == 1200
    assert cai['婴幼儿'] == 6000
    # 亲属代发
    assert cai['实发2金额'] == 1000
    assert cai['亲属姓名'] == '汪术群'

    # 发薪地默认值回填：抽一条空发薪地的看默认值
    # （UR 范本里 默认发薪地 = 池州创铭景宏服务外包有限公司）
    default = ci.get('默认发薪地')
    assert default
    # 确保所有员工都被分派到某个发薪地
    for s in salaries:
        assert s['发薪地'], f"员工 {s['姓名']} 发薪地为空"

    # 发薪地合法性：所有员工的发薪地都应存在于 channels 中
    ch_names = {c['发薪地'] for c in channels}
    for s in salaries:
        assert s['发薪地'] in ch_names, f"发薪地 '{s['发薪地']}' 不在发薪渠道维表中"


def _print_summary(data):
    ci = data['client_info']
    channels = data['channels']
    salaries = data['salaries']

    print('=== 客户信息 ===')
    for k, v in ci.items():
        print(f'  {k}: {v}')

    print(f'\n=== 发薪渠道 ({len(channels)} 条) ===')
    for c in channels:
        print(f"  [{c['发薪方式']}] {c['发薪地']} | 月度服务费={c['月度服务费']} | 月度残保金={c['月度残保金']}")

    print(f'\n=== 员工级数据 ({len(salaries)} 条) ===')
    for key in ('黄月姣', '蔡佳荔', '王晓伟'):
        for s in salaries:
            if s['姓名'] == key:
                print(f"  {key}: 应发={s['应发合计']} 劳务费={s['劳务费']} 发薪地={s['发薪地']}")
                break

    print(f'\n=== 警告 ({len(data["warnings"])} 条) ===')
    for w in data['warnings'][:10]:
        print(f'  {w}')
    if len(data['warnings']) > 10:
        print(f'  ... 还有 {len(data["warnings"]) - 10} 条未列出')


if __name__ == '__main__':
    test_match_true_for_ur_sample()
    data = adapter.read(SAMPLE)
    _print_summary(data)
    test_read_ur_sample_counts_and_fields()
    print('\n✅ 所有断言通过')

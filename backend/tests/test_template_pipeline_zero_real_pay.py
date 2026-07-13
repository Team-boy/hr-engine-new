"""Regression test: explicit zero real pay must be passed through."""
from __future__ import annotations

import os
import sys

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core import template_pipeline  # noqa: E402


def test_explicit_zero_real_pay_is_not_recalculated():
    parsed = {
        'client_info': {},
        'channels': [
            {
                '发薪地': '池州创铭景宏服务外包有限公司',
                '别名': [],
            }
        ],
        'salaries': [
            {
                '姓名': '李冬梅',
                '身份证号': '500111202007022688',
                '应发合计': 0,
                '本月计税工资': 366.56,
                '个税': 0,
                '实发合计': 0,
                '实发1': 0,
                '实发2金额': 0,
                '发薪地': '池州创铭景宏服务外包有限公司',
            }
        ],
        'specials': [],
        'warnings': [],
    }

    result = template_pipeline.process(parsed)
    employee = result['results'][0]

    assert employee['实发合计'] == 0
    assert employee['实发1'] == 0
    assert result['summary']['total_real_pay'] == 0


if __name__ == '__main__':
    test_explicit_zero_real_pay_is_not_recalculated()
    print('ok')

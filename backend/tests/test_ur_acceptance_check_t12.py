from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parents[2]
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))

from tools.ur_acceptance_check import run_acceptance  # noqa: E402


def test_t12_acceptance_check_runs_with_real_templates(tmp_path):
    result = run_acceptance(
        output_dir=tmp_path / 'acceptance',
        report_path=tmp_path / 'ur-acceptance-report.md',
    )

    assert result['ok'] is True
    assert len(result['results']) == 10
    assert all(item['passed'] for item in result['results'])
    assert result['context']['master']['validation_summary']['error_count'] == 0
    assert result['context']['cooperation']['validation_summary']['error_count'] == 0

    report = Path(result['report_path'])
    assert report.exists()
    text = report.read_text(encoding='utf-8')
    assert '验收结果：10/10 通过' in text
    assert '组合输出 顾问/易优聘/对外付款 + 付款通知公司控制' in text
    assert '阻断样例禁止正式输出' in text

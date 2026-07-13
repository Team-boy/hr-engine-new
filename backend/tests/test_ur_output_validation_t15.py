from __future__ import annotations

import asyncio
import os
import sys
import tempfile
from pathlib import Path

import pytest
from openpyxl import load_workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from api import ur_api  # noqa: E402
from core.ur_acceptance_runner import URAcceptanceRunner  # noqa: E402
from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_db import URDB, loads  # noqa: E402
from core.ur_document_planner import URDocumentPlanner  # noqa: E402
from core.ur_master_data import URMasterDataService  # noqa: E402
from core.ur_template_renderer import URTemplateRenderer  # noqa: E402
from tests.test_ur_output_regression_t13 import (  # noqa: E402
    EXTERNAL_HEADERS,
    INTERNAL_HEADERS,
    _write_salary_workbook,
    _write_xlsx,
)


def _build_t15_batch(db: URDB, tmp_dir: str, salary_path: str) -> int:
    internal_file = os.path.join(tmp_dir, 'internal.xlsx')
    external_file = os.path.join(tmp_dir, 'external.xlsx')
    _write_xlsx(internal_file, INTERNAL_HEADERS, [
        [
            '安徽睿远人力资源服务有限公司', '安徽银行', '1000', '基本户', '适用',
            '安徽睿远人力资源服务有限公司', '安徽睿远', '自发',
            '否', '否', '否', '否', '否', 0, '', 0,
        ],
        [
            '睿远人力资源顾问（上海）有限公司', '顾问总行', '9001', '基本户', '适用',
            '睿远人力资源顾问（上海）有限公司', '顾问', '自发',
            '否', '否', '否', '否', '否', 5, '', 0,
        ],
        [
            '上海易优聘人力资源有限公司', '易优聘总行', '9002', '基本户', '适用',
            '上海易优聘人力资源有限公司', '易优聘', '自发',
            '否', '否', '否', '否', '否', 6, '', 0,
        ],
        [
            '顾问苏州分公司', '苏州银行', '2001', '一般户', '适用',
            '顾问苏州分公司', '苏州', '转顾问',
            '是', '是', '是', '是', '是', 0, '', 0,
        ],
        [
            '顾问西安分公司', '西安银行', '2002', '一般户', '适用',
            '顾问西安分公司', '西安', '转顾问',
            '是', '是', '是', '是', '是', 0, '', 0,
        ],
        [
            '易优聘青岛分公司', '青岛银行', '3001', '一般户', '适用',
            '易优聘青岛分公司', '青岛', '转易优聘',
            '是', '是', '是', '是', '是', 0, '', 0,
        ],
    ])
    _write_xlsx(external_file, EXTERNAL_HEADERS, [
        [
            '山水江河（北京）人力资源管理有限公司', '北京银行', '4001', '基本户',
            '适用', '山水落地发薪', '山水落地发薪', '是', '是',
        ],
    ])
    _write_salary_workbook(salary_path)

    version = URMasterDataService(db).import_from_files(
        internal_file,
        external_file,
        version_name='t15-master',
    )
    processor = URBatchProcessor(db)
    batch = processor.create_batch_from_file(
        salary_path,
        'salary.xlsx',
        calculation_mode='passthrough',
        master_version_id=version['version_id'],
    )
    processor.calculate_batch(batch['batch_id'])
    URDocumentPlanner(db).build_plan(batch['batch_id'], persist=True)
    return int(batch['batch_id'])


def test_t15_render_batch_runs_output_acceptance_and_persists_ready_result():
    generated_paths: list[str] = []
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        db = URDB(tmp_db.name)
        batch_id = _build_t15_batch(db, tmp_dir, salary_file.name)

        output = URTemplateRenderer(db).render_batch(batch_id)
        generated_paths.append(output['output_path'])

        assert output['validation']['status'] == 'passed'
        assert output['validation']['summary']['blocking_error_count'] == 0
        assert output['validation']['summary']['error_count'] == 0
        assert output['validation']['issues'] == []

        outputs = URTemplateRenderer(db).list_outputs(batch_id)['outputs']
        latest = outputs[0]
        assert latest['id'] == output['output_id']
        assert latest['status'] == 'ready'
        assert latest['validation_status'] == 'passed'
        assert latest['validation_error_count'] == 0
        assert latest['validation_warning_count'] == 0
        assert latest['validated_at']
        assert latest['master_version_id']
        assert latest['field_mapping_version_id'] is None

        persisted = loads(latest['validation_json'])
        assert persisted['status'] == 'passed'
        assert persisted['summary']['checked_sheet_count'] >= 8
        assert persisted['summary']['template_fidelity_issue_count'] == 0
        assert persisted['context']['batch_id'] == batch_id
        assert persisted['context']['output_id'] == output['output_id']

        api_result = URAcceptanceRunner(db).latest_validation(batch_id)
        assert api_result['output_id'] == output['output_id']
        assert api_result['status'] == 'passed'

    for path in generated_paths:
        if os.path.exists(path):
            os.remove(path)


def test_t15_validation_failure_is_persisted_and_blocks_formal_download(monkeypatch):
    generated_paths: list[str] = []
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        db = URDB(tmp_db.name)
        batch_id = _build_t15_batch(db, tmp_dir, salary_file.name)
        output = URTemplateRenderer(db).render_batch(batch_id)
        generated_paths.append(output['output_path'])

        missing_path = str(Path(tmp_dir) / 'missing-output.xlsx')
        with db.connect() as conn:
            conn.execute(
                "UPDATE ur_output_files SET output_path = ?, status = 'generated' WHERE id = ?",
                (missing_path, output['output_id']),
            )

        result = URAcceptanceRunner(db).validate_latest_output(batch_id)
        assert result['status'] == 'failed'
        assert result['summary']['blocking_error_count'] == 1
        assert result['issues'][0] == {
            'severity': 'error',
            'code': 'rendered_file_missing',
            'message': f'输出文件不存在：{missing_path}',
            'sheet_name': '',
            'cell': '',
            'expected': None,
            'actual': None,
            'blocking': True,
            'rule_source': 'template_fidelity',
        }

        outputs = URTemplateRenderer(db).list_outputs(batch_id)['outputs']
        latest = outputs[0]
        assert latest['status'] == 'validation_failed'
        assert latest['validation_status'] == 'failed'
        assert latest['validation_error_count'] == 1
        assert Path(output['output_path']).exists()

        monkeypatch.setattr(ur_api, 'URAcceptanceRunner', lambda: URAcceptanceRunner(db))
        with pytest.raises(ur_api.HTTPException) as exc:
            asyncio.run(ur_api.download_latest_output(batch_id))
        assert exc.value.status_code == 409
        assert '输出验收未通过' in exc.value.detail

    for path in generated_paths:
        if os.path.exists(path):
            os.remove(path)


def test_t15_failed_output_keeps_debug_download_available(monkeypatch):
    generated_paths: list[str] = []
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        db = URDB(tmp_db.name)
        batch_id = _build_t15_batch(db, tmp_dir, salary_file.name)
        output = URTemplateRenderer(db).render_batch(batch_id)
        generated_paths.append(output['output_path'])

        wb = load_workbook(output['output_path'])
        try:
            wb['付款通知']['F26'].value = None
            wb.save(output['output_path'])
        finally:
            wb.close()

        result = URAcceptanceRunner(db).validate_latest_output(batch_id)
        assert result['status'] == 'failed'
        assert Path(output['output_path']).exists()

        monkeypatch.setattr(ur_api, 'URAcceptanceRunner', lambda: URAcceptanceRunner(db))
        with pytest.raises(ur_api.HTTPException) as exc:
            asyncio.run(ur_api.download_latest_output(batch_id))
        assert exc.value.status_code == 409

        debug_response = asyncio.run(ur_api.download_latest_debug_output(batch_id))
        assert str(debug_response.path) == output['output_path']

    for path in generated_paths:
        if os.path.exists(path):
            os.remove(path)


def test_t15_output_validation_api_returns_latest_and_can_rerun(monkeypatch):
    generated_paths: list[str] = []
    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.TemporaryDirectory() as tmp_dir,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as salary_file,
    ):
        db = URDB(tmp_db.name)
        batch_id = _build_t15_batch(db, tmp_dir, salary_file.name)
        output = URTemplateRenderer(db).render_batch(batch_id)
        generated_paths.append(output['output_path'])

        monkeypatch.setattr(ur_api, 'URAcceptanceRunner', lambda: URAcceptanceRunner(db))
        current = asyncio.run(ur_api.get_output_validation(batch_id))
        rerun = asyncio.run(ur_api.validate_output(batch_id))

        assert current['output_id'] == output['output_id']
        assert current['status'] == 'passed'
        assert rerun['output_id'] == output['output_id']
        assert rerun['status'] == 'passed'
        assert rerun['summary']['blocking_error_count'] == 0

    for path in generated_paths:
        if os.path.exists(path):
            os.remove(path)

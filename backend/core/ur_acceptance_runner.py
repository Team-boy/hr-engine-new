"""UR output acceptance runner for generated workbooks."""
from __future__ import annotations

from collections import Counter
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .ur_db import URDB, dumps, row_to_dict, rows_to_dicts
from .ur_document_planner import sort_document_plan_items
from .ur_template_baseline import validate_rendered_form_fidelity
from .ur_batch_processor import build_field_mapping_issues
from .ur_template_renderer import URTemplateRenderer


FORM_FIDELITY_RULES = {
    'payment_notice_home': {
        'template_sheet': '首页-付款通知模板',
        'region': 'B15:I30',
        'editable_cells': ['F23', 'G23', 'H23', 'F25', 'G25', 'H25', 'G26'],
    },
    'external_payment': {
        'template_sheet': '对外付款-付款模板',
        'region': 'B15:I21',
        'editable_cells': [
            'C16', 'C17', 'C18', 'C19', 'C20',
            'E16', 'E17', 'E18', 'E19', 'E20',
            'H16', 'H17', 'H18', 'H19', 'H20',
        ],
    },
    'internal_payment_total': {
        'template_sheet': '转我司公司B-总付款模板',
        'region': 'B15:I25',
        'editable_cells': [
            'G16', 'H16', 'G17', 'H17', 'G18', 'H18',
            'G19', 'H19', 'G20', 'H20', 'G21', 'H21', 'G22',
        ],
    },
    'invoice_total': {
        'template_sheet': '转我司公司B-总开票模板',
        'region': 'B15:I25',
        'editable_cells': [
            'G16', 'H16', 'G17', 'H17', 'G18', 'H18',
            'G19', 'H19', 'G20', 'H20', 'G21', 'H21', 'G22',
        ],
    },
    'internal_payment_split': {
        'template_sheet': '我司B转B1-付款模板',
        'region': 'B15:I25',
        'editable_cells': [
            'G16', 'H16', 'G17', 'H17', 'G18', 'H18',
            'G19', 'H19', 'G20', 'H20', 'G21', 'H21', 'G22',
        ],
    },
    'dispatch_request': {
        'template_sheet': '发放申请模板统一使用',
        'region': 'B15:H21',
        'editable_cells': [
            'C16', 'C17', 'C18', 'C19', 'C20',
            'E16', 'E17', 'E18', 'E19', 'E20',
            'G16', 'G17', 'G18', 'G19', 'G20', 'H16',
        ],
    },
}


DATA_DETAIL_TYPES = {
    'salary_total',
    'payroll_detail_total',
    'payroll_detail_split',
}


class URAcceptanceRunner:
    def __init__(self, db: URDB | None = None):
        self.db = db or URDB()

    def latest_output(self, batch_id: int) -> dict[str, Any]:
        with self.db.connect() as conn:
            output = row_to_dict(conn.execute("""
                SELECT * FROM ur_output_files
                WHERE batch_id = ?
                ORDER BY id DESC
                LIMIT 1
            """, (batch_id,)).fetchone())
        if not output:
            raise ValueError('批次尚未生成输出文件')
        return output

    def latest_validation(self, batch_id: int) -> dict[str, Any]:
        output = self.latest_output(batch_id)
        if output.get('validation_json'):
            result = self._load_validation_json(output)
            result.setdefault('batch_id', batch_id)
            result.setdefault('output_id', output['id'])
            return result
        return self.validate_output(batch_id, output['id'])

    def validate_latest_output(self, batch_id: int) -> dict[str, Any]:
        output = self.latest_output(batch_id)
        return self.validate_output(batch_id, output['id'])

    def validate_output(self, batch_id: int, output_id: int) -> dict[str, Any]:
        context = self._context(batch_id, output_id)
        output = context['output']
        issues: list[dict[str, Any]] = []
        output_path = Path(output.get('output_path') or '')
        template_path = Path(output.get('template_path') or '')

        if not output_path.exists():
            issues.append(self._issue(
                severity='error',
                code='rendered_file_missing',
                message=f'输出文件不存在：{output_path}',
                rule_source='template_fidelity',
            ))
        else:
            issues.extend(self._business_workbook_issues(context, output_path))
            issues.extend(self._template_fidelity_issues(context, output_path, template_path))
        issues.extend(self._field_mapping_issues(context))

        result = self._result(context, issues)
        self._persist_result(result)
        return result

    def _context(self, batch_id: int, output_id: int) -> dict[str, Any]:
        with self.db.connect() as conn:
            batch = row_to_dict(conn.execute(
                "SELECT * FROM ur_batches WHERE id = ?",
                (batch_id,),
            ).fetchone())
            if not batch:
                raise ValueError('批次不存在')
            output = row_to_dict(conn.execute(
                "SELECT * FROM ur_output_files WHERE id = ? AND batch_id = ?",
                (output_id, batch_id),
            ).fetchone())
            if not output:
                raise ValueError('输出文件不存在')
            plan_items = rows_to_dicts(conn.execute("""
                SELECT * FROM ur_document_plan_items
                WHERE batch_id = ?
                ORDER BY id
            """, (batch_id,)).fetchall())
        return {
            'batch': batch,
            'output': output,
            'plan_items': sort_document_plan_items(plan_items),
        }

    def _business_workbook_issues(self, context: dict[str, Any], output_path: Path) -> list[dict[str, Any]]:
        issues: list[dict[str, Any]] = []
        expected_sheets = [item['sheet_name'] for item in context['plan_items']]
        wb = load_workbook(output_path, data_only=False)
        try:
            actual_sheets = list(wb.sheetnames)
            if expected_sheets and actual_sheets != expected_sheets:
                issues.append(self._issue(
                    severity='error',
                    code='sheet_order_mismatch',
                    message='输出 sheet 顺序或名称与 DocumentPlan 不一致',
                    expected=expected_sheets,
                    actual=actual_sheets,
                    rule_source='business_rule',
                ))

            expected_headers = self._expected_salary_headers(context)
            if expected_headers:
                for item in context['plan_items']:
                    if item.get('document_type') not in DATA_DETAIL_TYPES:
                        continue
                    sheet = item.get('sheet_name')
                    if sheet not in wb.sheetnames:
                        continue
                    actual_headers = [cell.value for cell in wb[sheet][1]][:len(expected_headers)]
                    if actual_headers != expected_headers:
                        issues.append(self._issue(
                            severity='error',
                            code='salary_header_mismatch',
                            message=f'{sheet} 明细表头与输入工资总表不一致',
                            sheet_name=sheet,
                            cell='1',
                            expected=expected_headers,
                            actual=actual_headers,
                            rule_source='business_rule',
                        ))

            for item in context['plan_items']:
                if item.get('document_type') in DATA_DETAIL_TYPES or item.get('document_type') == 'tax_cumulative_total':
                    continue
                sheet = item.get('sheet_name')
                if sheet not in wb.sheetnames:
                    continue
                ws = wb[sheet]
                if ws['A1'].value in (None, ''):
                    issues.append(self._issue(
                        severity='error',
                        code='h1_missing',
                        message=f'{sheet} 缺少第一行公司名',
                        sheet_name=sheet,
                        cell='A1',
                        rule_source='business_rule',
                    ))
                if ws['A2'].value in (None, ''):
                    issues.append(self._issue(
                        severity='error',
                        code='h2_missing',
                        message=f'{sheet} 缺少第二行客户账单月标题',
                        sheet_name=sheet,
                        cell='A2',
                        rule_source='business_rule',
                    ))
        finally:
            wb.close()
        return issues

    def _template_fidelity_issues(
        self,
        context: dict[str, Any],
        output_path: Path,
        template_path: Path,
    ) -> list[dict[str, Any]]:
        mappings = []
        for item in context['plan_items']:
            rule = FORM_FIDELITY_RULES.get(item.get('document_type'))
            if not rule:
                continue
            mappings.append({
                'output_sheet': item['sheet_name'],
                **rule,
            })
        raw_issues = validate_rendered_form_fidelity(output_path, template_path, mappings)
        return [
            self._issue(
                severity=issue.get('severity') or 'error',
                code=issue.get('code') or 'template_fidelity_error',
                message=issue.get('message') or '',
                sheet_name=issue.get('sheet') or issue.get('sheet_name') or '',
                cell=issue.get('cell') or '',
                expected=issue.get('expected'),
                actual=issue.get('actual'),
                rule_source='template_fidelity',
            )
            for issue in raw_issues
        ]

    def _expected_salary_headers(self, context: dict[str, Any]) -> list[Any]:
        renderer = URTemplateRenderer(self.db, context['output'].get('template_path'))
        data = renderer._load_data(context['batch']['id'])
        return list(renderer._input_salary_layout(data).get('headers') or [])

    def _field_mapping_issues(self, context: dict[str, Any]) -> list[dict[str, Any]]:
        from .ur_db import loads

        batch = context['batch']
        raw_details = loads(batch.get('field_mapping_detail_json'), []) or []
        profile_info = {
            'requested': batch.get('field_profile_name'),
            'selected': batch.get('field_profile_name'),
            'source': batch.get('field_profile_source'),
            'matched': bool(batch.get('field_profile_matched')),
            'version_id': batch.get('field_mapping_version_id'),
        }
        return [
            self._issue(
                severity=issue.get('severity') or 'warning',
                code=issue.get('code') or 'field_mapping_issue',
                message=issue.get('message') or '',
                expected=issue.get('source_field'),
                actual=issue.get('standard_field'),
                blocking=issue.get('blocking'),
                rule_source='field_mapping',
                profile_name=issue.get('profile_name') or '',
                standard_field=issue.get('standard_field') or '',
                source_field=issue.get('source_field') or '',
            )
            for issue in build_field_mapping_issues(profile_info, raw_details)
        ]

    def _result(self, context: dict[str, Any], issues: list[dict[str, Any]]) -> dict[str, Any]:
        counts = Counter(issue['severity'] for issue in issues)
        source_counts = Counter(issue['rule_source'] for issue in issues)
        blocking_error_count = sum(1 for issue in issues if issue['blocking'])
        status = 'failed' if blocking_error_count else 'passed'
        output = context['output']
        batch = context['batch']
        return {
            'batch_id': batch['id'],
            'output_id': output['id'],
            'status': status,
            'issues': issues,
            'summary': {
                'issue_count': len(issues),
                'error_count': counts.get('error', 0),
                'warning_count': counts.get('warning', 0),
                'info_count': counts.get('info', 0),
                'blocking_error_count': blocking_error_count,
                'checked_sheet_count': len(context['plan_items']),
                'business_rule_issue_count': source_counts.get('business_rule', 0),
                'template_fidelity_issue_count': source_counts.get('template_fidelity', 0),
                'field_mapping_issue_count': source_counts.get('field_mapping', 0),
                'master_data_issue_count': source_counts.get('master_data', 0),
            },
            'context': {
                'batch_id': batch['id'],
                'output_id': output['id'],
                'output_path': output.get('output_path'),
                'template_version_id': output.get('template_version_id'),
                'template_path': output.get('template_path'),
                'master_version_id': batch.get('master_version_id'),
                'field_mapping_version_id': batch.get('field_mapping_version_id'),
            },
        }

    def _persist_result(self, result: dict[str, Any]) -> None:
        summary = result['summary']
        file_status = 'validation_failed' if result['status'] == 'failed' else 'ready'
        with self.db.connect() as conn:
            conn.execute("""
                UPDATE ur_output_files
                SET status = ?,
                    validation_status = ?,
                    validation_json = ?,
                    validation_error_count = ?,
                    validation_warning_count = ?,
                    validation_info_count = ?,
                    validation_blocking_error_count = ?,
                    master_version_id = ?,
                    field_mapping_version_id = ?,
                    validated_at = CURRENT_TIMESTAMP
                WHERE id = ?
            """, (
                file_status,
                result['status'],
                dumps(result),
                summary['error_count'],
                summary['warning_count'],
                summary['info_count'],
                summary['blocking_error_count'],
                result['context'].get('master_version_id'),
                result['context'].get('field_mapping_version_id'),
                result['output_id'],
            ))

    def _load_validation_json(self, output: dict[str, Any]) -> dict[str, Any]:
        from .ur_db import loads

        result = loads(output.get('validation_json'), {}) or {}
        if result:
            return result
        return {
            'batch_id': output.get('batch_id'),
            'output_id': output.get('id'),
            'status': output.get('validation_status') or output.get('status') or 'unknown',
            'issues': [],
            'summary': {},
        }

    def _issue(
        self,
        *,
        severity: str,
        code: str,
        message: str,
        sheet_name: str = '',
        cell: str = '',
        expected: Any = None,
        actual: Any = None,
        blocking: bool | None = None,
        rule_source: str,
        **extra: Any,
    ) -> dict[str, Any]:
        is_blocking = severity == 'error' if blocking is None else bool(blocking)
        issue = {
            'severity': severity,
            'code': code,
            'message': message,
            'sheet_name': sheet_name,
            'cell': cell,
            'expected': expected,
            'actual': actual,
            'blocking': is_blocking,
            'rule_source': rule_source,
        }
        issue.update(extra)
        return issue

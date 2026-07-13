"""UR 新版客户模板渲染与导出。"""
from __future__ import annotations

import os
import re
import uuid
from copy import copy
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import Workbook, load_workbook
from openpyxl.utils import get_column_letter
from openpyxl.styles import Alignment, Font, PatternFill

from .adapters import salary_template_adapter
from .ur_db import URDB, dumps, loads, row_to_dict, rows_to_dicts
from .ur_document_planner import URDocumentPlanner, sort_document_plan_items
from .ur_formula_builder import URFormulaBuilder
from .ur_rules import (
    DEFAULT_PAYMENT_NOTICE_HEADER_COMPANY,
    DETAIL_TOTAL_SUM_FIELDS,
    TRANSFER_BRANCH_HEADER_COMPANIES,
)
from .ur_template_versions import default_template_path, URTemplateVersionService

ROOT = Path(__file__).resolve().parents[2]
OUTPUT_DIR = Path(__file__).resolve().parents[1] / 'outputs'
OUTPUT_DIR.mkdir(parents=True, exist_ok=True)


def _round2(v) -> float:
    return round(float(v or 0), 2)


def _billing_month(value: Any) -> str:
    if isinstance(value, datetime):
        return value.strftime('%Y-%m')
    if isinstance(value, date):
        return value.strftime('%Y-%m')

    text = str(value or '').replace('\u3000', ' ').strip()
    if not text:
        return ''

    match = re.search(r'(20\d{2})\D{0,3}([01]?\d)', text)
    if match:
        month = int(match.group(2))
        if 1 <= month <= 12:
            return f'{int(match.group(1)):04d}-{month:02d}'

    compact = re.sub(r'\D+', '', text)
    if len(compact) >= 6:
        year = int(compact[:4])
        month = int(compact[4:6])
        if 1 <= month <= 12:
            return f'{year:04d}-{month:02d}'

    return text


def _client_billing_label(client: str, period: str) -> str:
    compact_period = re.sub(r'\D+', '', str(period or ''))
    display_period = compact_period[:6] if len(compact_period) >= 6 else str(period or '')
    return f'{client}{display_period}'


def _safe_sheet(name: str, used: set[str]) -> str:
    bad = set('[]:*?/\\')
    base = ''.join('_' if ch in bad else ch for ch in str(name or 'Sheet').strip()) or 'Sheet'
    base = base[:31]
    candidate = base
    idx = 2
    while candidate in used:
        suffix = f'_{idx}'
        candidate = f'{base[:31 - len(suffix)]}{suffix}'
        idx += 1
    used.add(candidate)
    return candidate


def _style_header(ws, row: int = 1) -> None:
    fill = PatternFill('solid', fgColor='1F4E78')
    font = Font(color='FFFFFF', bold=True)
    for cell in ws[row]:
        cell.fill = fill
        cell.font = font
        cell.alignment = Alignment(horizontal='center')


def _font_with_black_color(font) -> Font:
    return Font(
        name=font.name,
        sz=font.sz,
        b=font.b,
        i=font.i,
        u=font.u,
        strike=font.strike,
        color='FF000000',
        vertAlign=font.vertAlign,
        charset=font.charset,
        outline=font.outline,
        shadow=font.shadow,
        condense=font.condense,
        extend=font.extend,
        family=font.family,
        scheme=font.scheme,
    )


class URTemplateRenderer:
    def __init__(self, db: URDB | None = None, template_path: str | Path | None = None):
        self.db = db or URDB()
        self.uses_default_template = template_path is None
        self.template_path = Path(template_path) if template_path else default_template_path()
        self.planner = URDocumentPlanner(self.db)
        self.template_versions = URTemplateVersionService(self.db)

    def render_batch(self, batch_id: int) -> dict[str, Any]:
        if self.uses_default_template:
            template_version = self.template_versions.ensure_active_default()
        else:
            template_version = self.template_versions.register_template(self.template_path, activate=True)['version']
        self.template_path = Path(template_version['template_path'])
        data = self._load_data(batch_id)
        self._ensure_can_render(data)
        if not data['plan_items']:
            plan = self.planner.build_plan(batch_id, persist=True)
            data = self._load_data(batch_id)
            data['plan'] = plan
            self._ensure_can_render(data)

        wb = load_workbook(self.template_path)
        template_sheet_names = list(wb.sheetnames)
        used_sheet_names = set(template_sheet_names)

        for item in sort_document_plan_items(data['plan_items']):
            if item['document_type'] in {
                'salary_total',
                'tax_cumulative_total',
                'payroll_detail_total',
                'payroll_detail_split',
            }:
                self._render_data_sheet(wb, item, data, used_sheet_names)
            else:
                self._render_form_sheet(wb, item, data, used_sheet_names)

        for name in template_sheet_names:
            if name in wb.sheetnames:
                del wb[name]

        if not wb.sheetnames:
            wb.create_sheet('输出')

        self._normalize_font_colors(wb)

        filename = self._filename(data['batch'])
        output_path = OUTPUT_DIR / filename
        wb.save(output_path)

        with self.db.connect() as conn:
            cursor = conn.execute("""
                INSERT INTO ur_output_files (
                    batch_id, template_version_id, master_version_id,
                    field_mapping_version_id, filename, output_path,
                    template_path, status
                ) VALUES (?, ?, ?, ?, ?, ?, ?, 'generated')
            """, (
                batch_id,
                template_version['id'],
                data['batch'].get('master_version_id'),
                data['batch'].get('field_mapping_version_id'),
                filename,
                str(output_path),
                str(self.template_path),
            ))
            output_id = cursor.lastrowid

        from .ur_acceptance_runner import URAcceptanceRunner

        validation = URAcceptanceRunner(self.db).validate_output(batch_id, output_id)

        return {
            'batch_id': batch_id,
            'output_id': output_id,
            'template_version_id': template_version['id'],
            'template_version_name': template_version['version_name'],
            'filename': filename,
            'output_path': str(output_path),
            'sheet_count': len(wb.sheetnames),
            'sheets': wb.sheetnames,
            'validation': validation,
            'status': 'validation_failed' if validation['status'] == 'failed' else 'ready',
        }

    def list_outputs(self, batch_id: int) -> dict[str, Any]:
        with self.db.connect() as conn:
            rows = rows_to_dicts(conn.execute("""
                SELECT f.*, tv.version_name AS template_version_name,
                       tv.template_sha256 AS template_sha256
                FROM ur_output_files f
                LEFT JOIN ur_template_versions tv ON tv.id = f.template_version_id
                WHERE f.batch_id = ?
                ORDER BY f.id DESC
            """, (batch_id,)).fetchall())
        return {'batch_id': batch_id, 'outputs': rows}

    def _filename(self, batch: dict[str, Any]) -> str:
        client = batch.get('client_short') or batch.get('client_name') or 'UR'
        period = _billing_month(batch.get('service_period')) or 'unknown'
        safe_client = ''.join(ch if ch.isalnum() else '_' for ch in str(client))[:24]
        safe_period = ''.join(ch if ch.isalnum() else '_' for ch in str(period))[:12]
        return f'ur_{safe_client}_{safe_period}_{uuid.uuid4().hex[:8]}.xlsx'

    def _normalize_font_colors(self, wb: Workbook) -> None:
        for ws in wb.worksheets:
            for row in ws.iter_rows():
                for cell in row:
                    cell.font = _font_with_black_color(cell.font)

    def _load_data(self, batch_id: int) -> dict[str, Any]:
        with self.db.connect() as conn:
            batch = row_to_dict(conn.execute(
                "SELECT * FROM ur_batches WHERE id = ?",
                (batch_id,),
            ).fetchone())
            if not batch:
                raise ValueError('批次不存在')
            plan_items = rows_to_dicts(conn.execute("""
                SELECT * FROM ur_document_plan_items
                WHERE batch_id = ?
                ORDER BY id
            """, (batch_id,)).fetchall())
            payroll_rows = rows_to_dicts(conn.execute("""
                SELECT r.*, l.location_short_name, l.location_full_name, l.pay_mode,
                       l.company_name, l.bank_name, l.bank_account,
                       l.account_type, l.applicability
                FROM ur_payroll_rows r
                LEFT JOIN ur_pay_locations l ON r.pay_location_id = l.id
                WHERE r.batch_id = ? AND r.row_status != 'error'
                ORDER BY r.row_index
            """, (batch_id,)).fetchall())
            cooperation_mode = row_to_dict(conn.execute("""
                SELECT * FROM ur_client_cooperation_modes
                WHERE id = ?
            """, (batch['cooperation_mode_id'],)).fetchone()) if batch.get('cooperation_mode_id') else None
            tax_results = rows_to_dicts(conn.execute("""
                SELECT tr.*, pr.name, pr.id_number, pr.pay_location_raw
                FROM ur_tax_results tr
                JOIN ur_payroll_rows pr ON tr.payroll_row_id = pr.id
                WHERE tr.batch_id = ?
                ORDER BY tr.row_index
            """, (batch_id,)).fetchall())
            validation_issues = rows_to_dicts(conn.execute("""
                SELECT * FROM ur_validation_issues
                WHERE batch_id = ?
                ORDER BY id
            """, (batch_id,)).fetchall())
            input_file = row_to_dict(conn.execute("""
                SELECT * FROM ur_batch_files
                WHERE batch_id = ? AND file_role = 'payroll_input'
                ORDER BY id
                LIMIT 1
            """, (batch_id,)).fetchone())
        payroll_by_id = {row['id']: row for row in payroll_rows}
        return {
            'batch': batch,
            'input_file': input_file,
            'plan_items': sort_document_plan_items(plan_items),
            'payroll_rows': payroll_rows,
            'payroll_by_id': payroll_by_id,
            'tax_results': tax_results,
            'tax_by_row_id': {row['payroll_row_id']: row for row in tax_results},
            'validation_issues': validation_issues,
            'cooperation_mode': cooperation_mode,
            'client_info': self._input_client_info(input_file, batch),
        }

    def _ensure_can_render(self, data: dict[str, Any]) -> None:
        blocking_codes = {
            'missing_pay_location',
            'unknown_pay_location',
            'ambiguous_pay_location',
            'dedicated_account_missing',
            'ambiguous_dedicated_account',
            'dedicated_account_client_mismatch',
        }
        blocking = [
            issue for issue in data.get('validation_issues') or []
            if issue.get('severity') == 'error' and issue.get('code') in blocking_codes
        ]
        if blocking:
            first = blocking[0]
            raise ValueError(
                f"批次存在发薪地/账户匹配错误，不能生成正式输出：{first.get('message') or first.get('code')}"
            )

    def _rows_for_item(self, item: dict[str, Any], data: dict[str, Any]) -> list[dict[str, Any]]:
        ids = loads(item.get('source_row_ids'), []) or []
        return [data['payroll_by_id'][row_id] for row_id in ids if row_id in data['payroll_by_id']]

    def _render_data_sheet(
        self,
        wb: Workbook,
        item: dict[str, Any],
        data: dict[str, Any],
        used: set[str],
    ) -> None:
        title = _safe_sheet(item['sheet_name'], used)
        ws = wb.create_sheet(title)
        rows = self._rows_for_item(item, data)
        doc_type = item['document_type']

        if doc_type == 'tax_cumulative_total':
            self._render_tax_cumulative_sheet(ws, rows, data)
        else:
            self._render_salary_detail_sheet(ws, rows, data)
        _style_header(ws)
        self._autosize(ws)

    def _render_tax_cumulative_sheet(self, ws, rows: list[dict[str, Any]], data: dict[str, Any]) -> None:
        headers = [
            '序号', '姓名', '身份证号', '月计税工资', '计税月数',
            '当月专项', '累计专项', '累计应纳税所得额', '税率',
            '累计应缴', '累计已缴', '当月个税', '实发工资', '历史状态',
        ]
        ws.append(headers)
        for idx, row in enumerate(rows, start=1):
            tax = data['tax_by_row_id'].get(row['id'], {})
            ws.append([
                idx, row.get('name'), row.get('id_number'), row.get('taxable_salary'),
                tax.get('month_num'), tax.get('monthly_special_ded'),
                tax.get('cum_special_ded'), tax.get('cum_taxable_income'),
                tax.get('applicable_rate'), tax.get('cum_tax_due'),
                tax.get('cum_paid_after'), row.get('tax'), row.get('real_pay'),
                tax.get('history_status'),
            ])

    def _render_salary_detail_sheet(
        self,
        ws,
        rows: list[dict[str, Any]],
        data: dict[str, Any],
    ) -> None:
        layout = self._input_salary_layout(data)
        headers = layout['headers']
        force_final_amounts = (data.get('batch') or {}).get('calculation_mode') == 'system_calculate'
        ws.append(headers)
        for idx, row in enumerate(rows, start=1):
            raw = loads(row.get('raw_json'), {}) or {}
            input_values = self._input_values_for_payroll_row(layout, row, idx)
            output_values = list(input_values[:len(headers)])
            if len(output_values) < len(headers):
                output_values.extend([''] * (len(headers) - len(output_values)))

            for col_idx, key in layout['canonical_by_col'].items():
                if col_idx >= len(output_values):
                    continue
                current = output_values[col_idx]
                if key == '个税':
                    output_values[col_idx] = self._final_or_raw(row, raw, 'tax', '个税', current, force_final_amounts)
                elif key in {'实发合计', '实发工资', '实发1'}:
                    output_values[col_idx] = self._final_or_raw(row, raw, 'real_pay', key, current, force_final_amounts)
                elif key == '发薪地' and current in (None, ''):
                    output_values[col_idx] = row.get('pay_location_raw') or raw.get(key)
                elif not input_values:
                    output_values[col_idx] = self._fallback_value_for_key(row, raw, key)
            ws.append(output_values)
        self._append_salary_detail_total_row(ws, layout, len(rows))

    def _append_salary_detail_total_row(self, ws, layout: dict[str, Any], data_row_count: int) -> None:
        if data_row_count <= 0:
            return
        headers = layout.get('headers') or []
        total_row = ws.max_row + 1
        name_col_idx = self._column_index_for_canonical(layout, ('姓名',))
        label_col = int(name_col_idx) + 1 if name_col_idx is not None else 1
        ws.cell(row=total_row, column=label_col).value = '合计'

        first_data_row = 2
        last_data_row = total_row - 1
        for col_idx, key in (layout.get('canonical_by_col') or {}).items():
            if key not in DETAIL_TOTAL_SUM_FIELDS:
                continue
            if col_idx >= len(headers):
                continue
            col_letter = get_column_letter(int(col_idx) + 1)
            ws.cell(row=total_row, column=int(col_idx) + 1).value = f'=SUM({col_letter}{first_data_row}:{col_letter}{last_data_row})'

        for cell in ws[total_row]:
            cell.font = copy(cell.font)
            cell.font = Font(
                name=cell.font.name,
                sz=cell.font.sz,
                b=True,
                i=cell.font.i,
                color=cell.font.color,
            )

    def _input_salary_layout(self, data: dict[str, Any]) -> dict[str, Any]:
        input_file = data.get('input_file') or {}
        saved_path = input_file.get('saved_path')
        if saved_path and Path(saved_path).exists():
            try:
                return self._read_input_salary_layout(Path(saved_path))
            except Exception:
                pass
        return self._fallback_salary_layout(data)

    def _input_client_info(
        self,
        input_file: dict[str, Any] | None,
        batch: dict[str, Any] | None,
    ) -> dict[str, Any]:
        info = {
            '客户简称': (batch or {}).get('client_short') or '',
            '客户全称': (batch or {}).get('client_name') or '',
            '服务周期': (batch or {}).get('service_period') or '',
        }
        saved_path = (input_file or {}).get('saved_path')
        if not saved_path or not Path(saved_path).exists():
            return info
        try:
            wb = load_workbook(saved_path, read_only=True, data_only=True)
            try:
                if '客户信息' in wb.sheetnames:
                    info.update(salary_template_adapter._read_client_info(wb['客户信息']))
            finally:
                wb.close()
        except Exception:
            return info
        return info

    def _read_input_salary_layout(self, path: Path) -> dict[str, Any]:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            sheet_name = '工资总表' if '工资总表' in wb.sheetnames else '工资总表原表'
            ws = wb[sheet_name]
            rows = list(ws.iter_rows(values_only=True))
            if not rows:
                raise ValueError('工资总表为空')

            header_idx = 0
            col_map: dict[str, int] = {}
            best_score = -1
            for idx, row in enumerate(rows[:10]):
                candidate = salary_template_adapter._build_salary_column_map(row, use_fallback=False)
                score = salary_template_adapter._salary_header_score(candidate)
                if score > best_score:
                    best_score = score
                    header_idx = idx
                    col_map = candidate

            if not col_map:
                col_map = salary_template_adapter._build_salary_column_map(rows[header_idx])

            header_row = list(rows[header_idx])
            last_col = 0
            for idx, value in enumerate(header_row):
                if salary_template_adapter._clean_text(value):
                    last_col = idx + 1
            if last_col == 0:
                raise ValueError('工资总表未识别到表头')

            headers = list(header_row[:last_col])
            canonical_by_col = {
                col_idx: key
                for key, col_idx in col_map.items()
                if col_idx < last_col
            }
            name_idx = col_map.get('姓名')
            id_idx = col_map.get('身份证号')
            input_rows = []
            for row in rows[header_idx + 1:]:
                values = list(row[:last_col])
                if len(values) < last_col:
                    values.extend([''] * (last_col - len(values)))
                name = salary_template_adapter._clean_text(values[name_idx]) if name_idx is not None and name_idx < len(values) else ''
                idn = salary_template_adapter._clean_text(values[id_idx]) if id_idx is not None and id_idx < len(values) else ''
                if not name and not idn:
                    continue
                if name and (name.startswith('合计') or name.startswith('汇总')):
                    continue
                input_rows.append(values)
            return {
                'headers': headers,
                'rows': input_rows,
                'canonical_by_col': canonical_by_col,
            }
        finally:
            wb.close()

    def _fallback_salary_layout(self, data: dict[str, Any]) -> dict[str, Any]:
        headers = ['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地']
        canonical_by_col = {
            0: '姓名',
            1: '身份证号',
            2: '本月计税工资',
            3: '个税',
            4: '实发合计',
            5: '发薪地',
        }
        rows = []
        for row in data.get('payroll_rows') or []:
            raw = loads(row.get('raw_json'), {}) or {}
            rows.append([
                raw.get('姓名') or row.get('name'),
                raw.get('身份证号') or row.get('id_number'),
                raw.get('本月计税工资') or row.get('taxable_salary'),
                raw.get('个税'),
                raw.get('实发合计'),
                raw.get('发薪地') or row.get('pay_location_raw'),
            ])
        return {'headers': headers, 'rows': rows, 'canonical_by_col': canonical_by_col}

    def _input_values_for_payroll_row(
        self,
        layout: dict[str, Any],
        row: dict[str, Any],
        fallback_idx: int,
    ) -> list[Any]:
        rows = layout.get('rows') or []
        row_index = row.get('row_index')
        try:
            original_idx = int(row_index) - 1
        except (TypeError, ValueError):
            original_idx = fallback_idx - 1
        if 0 <= original_idx < len(rows):
            return rows[original_idx]
        fallback = fallback_idx - 1
        if 0 <= fallback < len(rows):
            return rows[fallback]
        return []

    def _final_or_raw(
        self,
        row: dict[str, Any],
        raw: dict[str, Any],
        row_key: str,
        raw_key: str,
        current_value: Any = None,
        force_final: bool = False,
    ) -> Any:
        if force_final:
            return row.get(row_key)
        if current_value not in (None, ''):
            return current_value
        raw_value = raw.get(raw_key)
        if raw_value not in (None, ''):
            return raw_value
        return row.get(row_key)

    def _fallback_value_for_key(self, row: dict[str, Any], raw: dict[str, Any], key: str) -> Any:
        if key == '姓名':
            return row.get('name') or raw.get(key)
        if key == '身份证号':
            return row.get('id_number') or raw.get(key)
        if key == '本月计税工资':
            return row.get('taxable_salary')
        if key == '个税':
            return row.get('tax')
        if key in {'实发合计', '实发工资', '实发1'}:
            return row.get('real_pay')
        if key == '发薪地':
            return row.get('pay_location_raw') or raw.get(key)
        return raw.get(key)

    def _render_form_sheet(
        self,
        wb: Workbook,
        item: dict[str, Any],
        data: dict[str, Any],
        used: set[str],
    ) -> None:
        template = item.get('template_sheet')
        if template not in wb.sheetnames:
            ws = wb.create_sheet(_safe_sheet(item['sheet_name'], used))
        else:
            source = wb[template]
            ws = wb.copy_worksheet(source)
            ws.title = _safe_sheet(item['sheet_name'], used)

        batch = data['batch']
        client = batch.get('client_short') or batch.get('client_name') or '客户'
        period = _billing_month(batch.get('service_period'))
        account_info = self._account_for_item(item, data)
        if item['document_type'] in {'internal_payment_total', 'invoice_total'}:
            account_info = (
                self.planner.resolve_group_total_account(
                    batch,
                    item.get('group_key'),
                    item.get('account_snapshot_json') or item.get('account_snapshot'),
                )
                or account_info
            )
        payee = item.get('payee_name') or account_info.get('company_name') or ''
        bank = item.get('payee_bank') or account_info.get('bank_name') or ''
        account = item.get('payee_account') or account_info.get('bank_account') or ''
        if item['document_type'] in {'internal_payment_total', 'invoice_total'} and account_info:
            payee = account_info.get('company_name') or payee
            bank = account_info.get('bank_name') or bank
            account = account_info.get('bank_account') or account
        title_company = None
        cooperation_display_name = (
            item.get('cooperation_display_name')
            or (data.get('cooperation_mode') or {}).get('company_display_name')
        )
        display_company = cooperation_display_name or payee
        control_company = str((data.get('client_info') or {}).get('付款通知公司控制') or '').strip()
        branch_transfer_kind = self._branch_transfer_kind(item, account_info)
        if branch_transfer_kind and item['document_type'] in {'internal_payment_split', 'dispatch_request'}:
            display_company = payee
        if item['document_type'] == 'payment_notice_home' and not cooperation_display_name:
            display_company = control_company or DEFAULT_PAYMENT_NOTICE_HEADER_COMPANY
            control_account = self._payment_notice_control_account(batch, control_company)
            if control_account:
                payee = control_account.get('company_name') or payee
                bank = control_account.get('bank_name') or bank
                account = control_account.get('bank_account') or account
        if item['document_type'] in {'internal_payment_total', 'invoice_total'} and account_info:
            display_company = account_info.get('company_name') or display_company
            title_company = display_company
        if self._is_yiyoupin_total_item(item):
            display_company = self._yiyoupin_total_header_company(batch) or display_company
        header_company = self._branch_transfer_header_company(item, account_info)
        if branch_transfer_kind and item['document_type'] == 'dispatch_request':
            header_company = payee
        if control_company and item['document_type'] == 'external_payment':
            header_company = control_company
        if control_company and self._payment_notice_control_applies_to_item(item, account_info):
            header_company = control_company

        self._fill_form_header(
            ws, item, client, period, display_company, title_company,
            header_company_name=header_company,
        )
        client_info = data.get('client_info') or {}
        self._fill_payday_notice_text(ws, client_info)
        self._fill_remittance(ws, payee, bank, account)
        self._fill_form_amounts(ws, item, client, period, client_info, data)
        self._fill_signers(ws, client_info)

    def _line_label(self, item: dict[str, Any], client: str, period: str) -> str:
        client_period = _client_billing_label(client, period)
        if item['document_type'] == 'invoice_total':
            return f'{client_period}-{item.get("group_key") or ""}开票'
        if item['document_type'] == 'dispatch_request':
            return f'{client_period}-{item.get("group_key") or ""}发放申请'
        return f'{client_period}-{item.get("group_key") or ""}实发'

    def _account_for_item(self, item: dict[str, Any], data: dict[str, Any]) -> dict[str, Any]:
        snapshot = loads(item.get('account_snapshot_json'), []) or item.get('account_snapshot') or []
        if snapshot:
            return snapshot[0]
        rows = self._rows_for_item(item, data)
        for row in rows:
            if row.get('company_name') or row.get('bank_name') or row.get('bank_account'):
                return row
        return {}

    def _payment_notice_control_account(
        self,
        batch: dict[str, Any],
        control_company: str,
    ) -> dict[str, Any]:
        master_version_id = (batch or {}).get('master_version_id')
        company = str(control_company or '').strip()
        if not master_version_id or not company:
            return {}
        with self.db.connect() as conn:
            return row_to_dict(conn.execute("""
                SELECT company_name, bank_name, bank_account, account_type, applicability,
                       location_full_name, location_short_name, pay_mode
                FROM ur_pay_locations
                WHERE version_id = ?
                  AND (
                      company_name = ?
                      OR location_full_name = ?
                      OR location_short_name = ?
                  )
                ORDER BY
                    CASE
                        WHEN company_name = ? THEN 0
                        WHEN location_full_name = ? THEN 1
                        WHEN location_short_name = ? THEN 2
                        ELSE 9
                    END,
                    id
                LIMIT 1
            """, (
                master_version_id,
                company, company, company,
                company, company, company,
            )).fetchone()) or {}

    def _branch_transfer_header_company(
        self,
        item: dict[str, Any],
        account_info: dict[str, Any],
    ) -> str | None:
        kind = self._branch_transfer_kind(item, account_info)
        if kind:
            return TRANSFER_BRANCH_HEADER_COMPANIES[kind]
        return None

    def _branch_transfer_kind(
        self,
        item: dict[str, Any],
        account_info: dict[str, Any],
    ) -> str | None:
        if item.get('document_type') not in {'internal_payment_split', 'dispatch_request'}:
            return None
        snapshot = loads(item.get('account_snapshot_json'), []) or item.get('account_snapshot') or []
        modes = {
            str((entry or {}).get('pay_mode') or '').strip()
            for entry in snapshot
            if isinstance(entry, dict)
        }
        if account_info.get('pay_mode'):
            modes.add(str(account_info.get('pay_mode')).strip())
        text = ' '.join([
            str(item.get('sheet_name') or ''),
            str(item.get('group_key') or ''),
            str(account_info.get('company_name') or ''),
            str(account_info.get('location_full_name') or ''),
            str(account_info.get('location_short_name') or ''),
        ])
        if '转易优聘' in modes or '易优聘' in text:
            return '转易优聘'
        if '转顾问' in modes or '顾问' in text:
            return '转顾问'
        return None

    def _payment_notice_control_applies_to_item(
        self,
        item: dict[str, Any],
        account_info: dict[str, Any],
    ) -> bool:
        if item.get('document_type') not in {'internal_payment_total', 'invoice_total'}:
            return False
        snapshot = loads(item.get('account_snapshot_json'), []) or item.get('account_snapshot') or []
        modes = {
            str((entry or {}).get('pay_mode') or '').strip()
            for entry in snapshot
            if isinstance(entry, dict)
        }
        if account_info.get('pay_mode'):
            modes.add(str(account_info.get('pay_mode')).strip())
        text = ' '.join([
            str(item.get('sheet_name') or ''),
            str(item.get('group_key') or ''),
            str(item.get('payee_name') or ''),
            str(account_info.get('company_name') or ''),
            str(account_info.get('location_full_name') or ''),
            str(account_info.get('location_short_name') or ''),
        ])
        return bool(
            {'转易优聘', '转顾问'} & modes
            or '易优聘' in text
            or '顾问' in text
        )

    def _set_if_present(self, ws, coord: str, value: Any) -> None:
        ws[coord] = value

    def _find_remittance_col(self, ws) -> int:
        for row in range(1, min(ws.max_row, 20) + 1):
            for col in range(1, min(ws.max_column, 15) + 1):
                value = str(ws.cell(row=row, column=col).value or '')
                if '汇款信息' in value:
                    return col
        return 11

    def _fill_form_header(
        self,
        ws,
        item: dict[str, Any],
        client: str,
        period: str,
        company_name: str,
        title_company_name: str | None = None,
        header_company_name: str | None = None,
    ) -> None:
        doc_type = item['document_type']
        group = item.get('group_key') or ''
        company = company_name or item.get('payee_name') or item.get('payer_name') or '我司发薪公司'
        title_company = title_company_name or company
        header_company = header_company_name or company
        client_period = _client_billing_label(client, period)

        title_map = {
            'payment_notice_home': f'{client_period} 付款通知单',
            'external_payment': f'{client_period}-{group}发薪   付款单',
            'internal_payment_total': f'{title_company}   {client_period} 付款',
            'internal_payment_split': f'{company}  {client_period} （付款）',
            'invoice_total': f'{title_company}   {client_period} 开票',
            'dispatch_request': f'{client_period}   发放申请',
        }

        self._set_if_present(ws, 'A1', header_company)
        self._set_if_present(ws, 'A2', title_map.get(doc_type, f'{client_period}-{item["sheet_name"]}'))

        # Do not overwrite label cells such as M4='服务周期：' or L4='申请日期'.
        if doc_type in {'payment_notice_home', 'internal_payment_total', 'internal_payment_split', 'invoice_total'}:
            self._set_if_present(ws, 'N4', period)

    def _is_yiyoupin_total_item(self, item: dict[str, Any]) -> bool:
        if item.get('document_type') not in {'internal_payment_total', 'invoice_total'}:
            return False
        text = f'{item.get("group_key") or ""}{item.get("sheet_name") or ""}'
        return '转易优聘' in text or '易优聘' in text

    def _yiyoupin_total_header_company(self, batch: dict[str, Any]) -> str | None:
        master_version_id = (batch or {}).get('master_version_id')
        if not master_version_id:
            return None
        with self.db.connect() as conn:
            row = row_to_dict(conn.execute("""
                SELECT company_name
                FROM ur_pay_locations
                WHERE version_id = ?
                  AND (
                      company_name = '池州创铭景宏服务外包有限公司'
                      OR location_full_name = '池州创铭景宏服务外包有限公司'
                      OR location_short_name = '池州'
                  )
                ORDER BY
                    CASE
                        WHEN company_name = '池州创铭景宏服务外包有限公司' THEN 0
                        WHEN location_full_name = '池州创铭景宏服务外包有限公司' THEN 1
                        WHEN location_short_name = '池州' THEN 2
                        ELSE 9
                    END,
                    id
                LIMIT 1
            """, (master_version_id,)).fetchone())
        return (row or {}).get('company_name')

    def _fill_remittance(self, ws, payee: str, bank: str, account: str) -> None:
        col = self._find_remittance_col(ws)
        label = str(ws.cell(row=8, column=col).value or '')
        prefix = '账户' if label.startswith('账户') else '户名'
        ws.cell(row=8, column=col).value = f'{prefix}：{payee or "-"}'
        ws.cell(row=9, column=col).value = f'银行账号：{account or "-"}'
        ws.cell(row=10, column=col).value = f'开户行：{bank or "-"}'

    def _fill_form_amounts(
        self,
        ws,
        item: dict[str, Any],
        client: str,
        period: str,
        client_info: dict[str, Any] | None = None,
        data: dict[str, Any] | None = None,
    ) -> None:
        doc_type = item['document_type']
        count = item.get('employee_count') or 0
        real = item.get('real_pay_total') or 0
        wage = item.get('wage_total') or 0
        service = item.get('service_fee_total') or 0
        tax_fee = item.get('tax_fee_total') or 0
        grand = item.get('grand_total') or 0

        if doc_type == 'payment_notice_home':
            self._fill_payment_notice_home_amounts(
                ws,
                item,
                count,
                wage,
                service,
                period,
                client_info or {},
                data=data or {},
                input_service_fee_present=bool(item.get('input_service_fee_present')),
            )
            return

        if doc_type == 'external_payment':
            self._fill_external_payment_amounts(
                ws, item, client, period, count, real,
                tax=item.get('tax_total') or 0,
                service=service,
                data=data or {},
            )
            return

        if doc_type == 'dispatch_request':
            self._fill_dispatch_request_amounts(
                ws, item, client, period, count, real,
                data=data or {},
            )
            return

        if doc_type in {'internal_payment_total', 'internal_payment_split', 'invoice_total'}:
            self._fill_internal_payment_or_invoice_amounts(ws, item, count, wage, service, tax_fee, data or {})
            return

        label = self._line_label(item, client, period)

        self._set_if_present(ws, 'C16', label)
        self._set_if_present(ws, 'G16', count)
        self._set_if_present(ws, 'H16', grand)

    def _fill_payment_notice_home_amounts(
        self,
        ws,
        item: dict[str, Any],
        count: int,
        wage: float,
        service: float,
        period: str,
        client_info: dict[str, Any],
        data: dict[str, Any],
        input_service_fee_present: bool = True,
    ) -> None:
        salary_total_formula = self._payment_notice_salary_total_formula(data)
        payable_total_formula = self._payment_notice_payable_total_formula(data)
        self._set_if_present(ws, 'F23', period)
        self._set_if_present(ws, 'G23', count)
        self._set_if_present(ws, 'H23', salary_total_formula or payable_total_formula or wage)
        self._set_if_present(ws, 'F25', period if input_service_fee_present else None)
        self._set_if_present(ws, 'G25', count if input_service_fee_present else None)
        self._set_if_present(ws, 'H25', service if input_service_fee_present else None)
        self._set_if_present(ws, 'G26', self._service_fee_tax_rate(client_info))

    def _payment_notice_payable_total_formula(self, data: dict[str, Any]) -> str | None:
        return self._formula_builder().payment_notice_payable_total_formula(data)

    def _payment_notice_salary_total_formula(self, data: dict[str, Any]) -> str | None:
        return self._formula_builder().payment_notice_salary_total_formula(data)

    def _fill_payday_notice_text(self, ws, client_info: dict[str, Any]) -> None:
        payday = self._payment_notice_day_text(client_info)
        if not payday:
            return
        for col in range(1, min(ws.max_column, 15) + 1):
            cell = ws.cell(row=5, column=col)
            value = str(cell.value or '')
            if not value:
                continue
            replaced = re.sub(
                r'本月(?:xxxx|发薪日|\s*)之前',
                f'本月{payday}之前',
                value,
            )
            if replaced != value:
                cell.value = replaced

    def _payment_notice_day_text(self, client_info: dict[str, Any]) -> str:
        for key in ('付款日', '发薪日'):
            raw = (client_info or {}).get(key)
            text = str(raw or '').replace('\u3000', ' ').strip()
            if not text:
                continue
            if isinstance(raw, (int, float)) and not isinstance(raw, bool):
                day = int(raw)
                if 1 <= day <= 31:
                    return f'{day}日'
            if re.fullmatch(r'\d{1,2}(?:\.0)?', text):
                day = int(float(text))
                if 1 <= day <= 31:
                    return f'{day}日'
            if re.search(r'\d{1,2}\s*[日号]', text) or re.search(r'\d{4}[-/.年]\d{1,2}[-/.月]\d{1,2}', text):
                return text
        return ''

    def _service_fee_tax_rate(self, client_info: dict[str, Any]) -> float:
        raw = (client_info or {}).get('服务费税率')
        if raw in (None, ''):
            return 0.0672
        if isinstance(raw, str):
            text = raw.strip()
            if text.endswith('%'):
                try:
                    return round(float(text[:-1].strip()) / 100, 10)
                except ValueError:
                    return 0.0672
            try:
                return round(float(text), 10)
            except ValueError:
                return 0.0672
        try:
            return round(float(raw), 10)
        except (TypeError, ValueError):
            return 0.0672

    def _fill_external_payment_amounts(
        self,
        ws,
        item: dict[str, Any],
        client: str,
        period: str,
        count: int,
        real: float,
        tax: float,
        service: float,
        data: dict[str, Any],
    ) -> None:
        group = item.get('group_key') or ''
        prefix = f'{_client_billing_label(client, period)}-{group}'
        labels = {
            16: f'{prefix}实发',
            17: f'{prefix}个税',
            18: f'{prefix}服务费',
            19: f'{prefix}残保',
            20: f'{prefix}其他',
        }
        amounts = {
            16: self._detail_sum_formula(item, data, ('实发合计', '实发工资', '实发1')) or real,
            17: self._detail_sum_formula(item, data, ('个税',)) or tax,
            18: service,
            19: None,
            20: None,
        }
        count_formula = self._detail_count_formula(item, data) or count

        for row in range(16, 21):
            self._set_if_present(ws, f'C{row}', labels[row])
            self._set_if_present(ws, f'E{row}', count_formula if row == 16 else None)
            self._set_if_present(ws, f'H{row}', amounts[row])

        self._set_if_present(ws, 'D8', '=H21')
        self._set_if_present(ws, 'D9', '=D8')
        self._set_if_present(ws, 'E21', '=SUM(E16:E17)')
        self._set_if_present(ws, 'H21', '=SUM(H16:H20)')

    def _fill_dispatch_request_amounts(
        self,
        ws,
        item: dict[str, Any],
        client: str,
        period: str,
        count: int,
        real: float,
        data: dict[str, Any],
    ) -> None:
        group = item.get('group_key') or ''
        prefix = f'{_client_billing_label(client, period)}-{group}'
        labels = {
            16: f'{prefix}实发',
            17: '',
            18: '',
            19: '',
            20: '',
        }
        amounts = {
            16: self._detail_sum_formula(item, data, ('实发合计', '实发工资', '实发1')) or real,
            17: None,
            18: None,
            19: None,
            20: None,
        }
        count_formula = self._detail_count_formula(item, data) or count

        for row in range(16, 21):
            self._set_if_present(ws, f'C{row}', labels[row])
            self._set_if_present(ws, f'E{row}', count_formula if row == 16 else None)
            self._set_if_present(ws, f'G{row}', amounts[row])
            self._set_if_present(ws, f'H{row}', None)

        self._set_if_present(ws, 'D8', '=G21')
        self._set_if_present(ws, 'D9', '=D8')
        self._set_if_present(ws, 'E21', '=SUM(E16:E17)')
        self._set_if_present(ws, 'G21', '=SUM(G16:G17)')

    def _fill_internal_payment_or_invoice_amounts(
        self,
        ws,
        item: dict[str, Any],
        count: int,
        wage: float,
        service: float,
        tax_fee: float,
        data: dict[str, Any],
    ) -> None:
        wage_row = self._find_row_by_label(ws, '工资小计') or 19
        service_row = self._find_row_by_label(ws, '服务费') or 21
        tax_row = self._find_row_by_label(ws, '税费') or 22

        for row in range(16, tax_row):
            if row not in {wage_row, service_row}:
                ws.cell(row=row, column=7).value = None
                ws.cell(row=row, column=8).value = None

        count_formula = self._detail_count_formula(item, data) or count
        wage_formula = self._detail_wage_formula(item, data) or wage
        doc_type = item.get('document_type')
        service_amount = service if doc_type in {'internal_payment_total', 'invoice_total'} else None

        self._set_if_present(ws, f'G{wage_row}', count_formula)
        self._set_if_present(ws, f'H{wage_row}', wage_formula)
        self._set_if_present(ws, f'G{service_row}', count_formula if service_amount else None)
        self._set_if_present(ws, f'H{service_row}', service_amount if service_amount else None)

        tax_base = _round2(wage + service)
        tax_rate = round(float(tax_fee or 0) / tax_base, 10) if tax_base else 0
        self._set_if_present(ws, f'G{tax_row}', tax_rate)
        if not self._is_formula(ws.cell(row=tax_row, column=8).value):
            self._set_if_present(ws, f'H{tax_row}', tax_fee)

    def _detail_wage_formula(self, item: dict[str, Any], data: dict[str, Any]) -> str | None:
        return self._formula_builder().detail_wage_formula(item, data)

    def _detail_wage_terms(self, detail_items: list[dict[str, Any]], data: dict[str, Any]) -> list[str]:
        return self._formula_builder().detail_wage_terms(detail_items, data)

    def _detail_sum_formula(
        self,
        item: dict[str, Any],
        data: dict[str, Any],
        canonical_keys: tuple[str, ...],
    ) -> str | None:
        return self._formula_builder().detail_sum_formula(item, data, canonical_keys)

    def _detail_count_formula(self, item: dict[str, Any], data: dict[str, Any]) -> str | None:
        return self._formula_builder().detail_count_formula(item, data)

    def _detail_source_items(self, item: dict[str, Any], data: dict[str, Any]) -> list[dict[str, Any]]:
        return self._formula_builder().detail_source_items(item, data)

    def _column_letter_for_canonical(self, layout: dict[str, Any], canonical_keys: tuple[str, ...]) -> str | None:
        return self._formula_builder().column_letter_for_canonical(layout, canonical_keys)

    def _column_index_for_canonical(self, layout: dict[str, Any], canonical_keys: tuple[str, ...]) -> int | None:
        return self._formula_builder().column_index_for_canonical(layout, canonical_keys)

    def _detail_total_row(self, detail_item: dict[str, Any]) -> int:
        return self._formula_builder().detail_total_row(detail_item)

    def _quoted_sheet_name(self, sheet_name: str) -> str:
        return self._formula_builder().quoted_sheet_name(sheet_name)

    def _formula_builder(self) -> URFormulaBuilder:
        return URFormulaBuilder(self._input_salary_layout)

    def _clear_adjacent_tax_label_duplicate(self, ws, row: int) -> None:
        if (
            str(ws.cell(row=row, column=5).value or '').strip() == '税费'
            and str(ws.cell(row=row, column=6).value or '').strip() == '税费'
        ):
            ws.cell(row=row, column=6).value = None

    def _find_row_by_label(
        self,
        ws,
        label: str,
        *,
        start_row: int = 15,
        end_row: int = 30,
        columns: tuple[int, ...] = (5,),
    ) -> int | None:
        max_row = min(ws.max_row, end_row)
        for row in range(start_row, max_row + 1):
            for col in columns:
                if str(ws.cell(row=row, column=col).value or '').strip() == label:
                    return row
        return None

    def _is_formula(self, value: Any) -> bool:
        return isinstance(value, str) and value.startswith('=')

    def _fill_signers(self, ws, client_info: dict[str, Any]) -> None:
        signer_keys = {'制表人', '部门审核', '财务审核', '总经办'}
        max_row = min(ws.max_row or 1, 45)
        max_col = min(ws.max_column or 1, 15)
        for row in range(1, max_row + 1):
            for col in range(1, max_col + 1):
                label = str(ws.cell(row=row, column=col).value or '').strip()
                if not label:
                    continue
                key = label.replace('：', ':').rstrip(':').strip()
                if key not in signer_keys:
                    continue
                target = ws.cell(row=row, column=col + 1)
                if type(target).__name__ == 'MergedCell':
                    continue
                value = client_info.get(key)
                if value is None or (isinstance(value, str) and not value.strip()):
                    target.value = None
                else:
                    target.value = str(value).strip() if isinstance(value, str) else value

    def _autosize(self, ws) -> None:
        for col_cells in ws.columns:
            letter = col_cells[0].column_letter
            max_len = 8
            for cell in col_cells:
                value = cell.value
                if value is not None:
                    max_len = max(max_len, min(len(str(value)) + 2, 28))
            ws.column_dimensions[letter].width = max_len

"""UR DocumentPlan 生成。"""
from __future__ import annotations

from collections import defaultdict
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .adapters import salary_template_adapter
from .ur_db import URDB, dumps, loads, row_to_dict, rows_to_dicts
from .ur_amount_builder import URAmountBuilder
from .ur_rules import (
    DIRECT_TARGET_COMPANIES,
    EXTERNAL_PAY_MODES,
    SELF_PAY_MODES,
    TOTAL_TARGET_COMPANIES,
    TRANSFER_TARGET_COMPANIES,
    YIYOUPIN_CONSULTANT_TRANSFER_MODES,
)
from .ur_template_baseline import DOCUMENT_TEMPLATE_SHEETS


def _safe_sheet(name: str) -> str:
    bad = set('[]:*?/\\')
    out = ''.join('_' if ch in bad else ch for ch in str(name).strip())
    return (out or 'Sheet')[:31]


def _round2(v) -> float:
    return round(float(v or 0), 2)


PAYMENT_DOC_TYPES = {
    'payment_notice_home',
    'external_payment',
    'internal_payment_total',
    'internal_payment_split',
    'dispatch_request',
}

DETAIL_DOC_TYPES = {
    'salary_total',
    'tax_cumulative_total',
    'payroll_detail_total',
    'payroll_detail_split',
}

def sort_document_plan_items(items: list[dict[str, Any]]) -> list[dict[str, Any]]:
    """Sort output documents by the customer-facing workbook tab order."""
    indexed = list(enumerate(items))
    parent_order: dict[tuple[str, str], int] = {}
    company_order: dict[tuple[str, str, str], int] = {}

    for original_index, item in indexed:
        family = _document_family(item)
        parent = _parent_sort_key(item, family)
        parent_order.setdefault((family, parent), len(parent_order))
        if item.get('document_type') not in {'internal_payment_total', 'invoice_total'}:
            company = _company_sort_key(item)
            company_order.setdefault((family, parent, company), len(company_order))

    return [
        item
        for original_index, item in sorted(
            indexed,
            key=lambda pair: _document_plan_sort_key(
                pair[1],
                pair[0],
                parent_order,
                company_order,
            ),
        )
    ]


def _document_plan_sort_key(
    item: dict[str, Any],
    original_index: int,
    parent_order: dict[tuple[str, str], int],
    company_order: dict[tuple[str, str, str], int],
) -> tuple[int, int, int, int, int]:
    doc_type = item.get('document_type') or ''
    if doc_type == 'payment_notice_home':
        return (10, 0, 0, 0, original_index)
    if doc_type == 'salary_total':
        return (20, 0, 0, 0, original_index)
    if doc_type == 'tax_cumulative_total':
        return (30, 0, 0, 0, original_index)
    if doc_type == 'payroll_detail_total':
        return (35, 0, 0, 0, original_index)

    family = _document_family(item)
    parent = _parent_sort_key(item, family)
    parent_rank = parent_order.get((family, parent), original_index)
    family_rank = {
        'self': 40,
        'external': 60,
        'other_internal_transfer': 80,
        'transfer_consultant': 120,
        'transfer_yiyoupin': 130,
    }.get(family, 900)

    company = _company_sort_key(item)
    company_rank = _document_group_sort_rank(item, family, parent, company, company_order, original_index)
    document_order = {
        'internal_payment_total': 0,
        'invoice_total': 1,
        'external_payment': 2,
        'internal_payment_split': 2,
        'dispatch_request': 3,
        'payroll_detail_split': 4,
    }.get(doc_type, 9)
    return (family_rank, parent_rank, company_rank, document_order, original_index)


def _document_family(item: dict[str, Any]) -> str:
    doc_type = item.get('document_type') or ''
    group_key = str(item.get('group_key') or '')
    modes = _item_pay_modes(item)
    text = ''.join(sorted(modes)) + group_key + str(item.get('sheet_name') or '')

    if doc_type == 'external_payment' or modes & EXTERNAL_PAY_MODES:
        return 'external'
    if modes and modes <= SELF_PAY_MODES:
        return 'self'
    if '转顾问' in modes or '转顾问' in text:
        return 'transfer_consultant'
    if '转易优聘' in modes or '转易优聘' in text or '易优聘' in text:
        return 'transfer_yiyoupin'
    if modes:
        return 'other_internal_transfer'
    return 'unknown'


def _parent_sort_key(item: dict[str, Any], family: str) -> str:
    modes = sorted(_item_pay_modes(item))
    group_key = str(item.get('group_key') or '')
    if family == 'transfer_consultant':
        return '转顾问'
    if family == 'transfer_yiyoupin':
        return '转易优聘'
    if family == 'other_internal_transfer':
        return modes[0] if modes else group_key
    if family in {'self', 'external'}:
        return family
    return group_key or family


def _company_sort_key(item: dict[str, Any]) -> str:
    group_key = str(item.get('group_key') or '').strip()
    if group_key and group_key != 'all':
        return group_key
    snapshot = item.get('account_snapshot')
    if not snapshot:
        snapshot = loads(item.get('account_snapshot_json'), []) or []
    if isinstance(snapshot, str):
        snapshot = loads(snapshot, []) or []
    if isinstance(snapshot, list) and snapshot:
        row = snapshot[0] if isinstance(snapshot[0], dict) else {}
        return str(
            row.get('location_short_name')
            or row.get('location_full_name')
            or row.get('company_name')
            or ''
        )
    sheet_name = str(item.get('sheet_name') or '')
    for suffix in ('-合计付款', '-合计开票', '-付款', '-发放申请', '-发薪明细'):
        if sheet_name.endswith(suffix):
            return sheet_name[:-len(suffix)]
    if sheet_name.startswith('对外付款-'):
        return sheet_name[len('对外付款-'):]
    return sheet_name


def _document_group_sort_rank(
    item: dict[str, Any],
    family: str,
    parent: str,
    company: str,
    company_order: dict[tuple[str, str, str], int],
    original_index: int,
) -> int:
    if item.get('document_type') in {'internal_payment_total', 'invoice_total'}:
        return 0
    if company == parent:
        return 0
    return company_order.get((family, parent, company), original_index) + 1


def _item_pay_modes(item: dict[str, Any]) -> set[str]:
    snapshot = item.get('account_snapshot')
    if not snapshot:
        snapshot = loads(item.get('account_snapshot_json'), []) or []
    return _snapshot_pay_modes(snapshot)


def _snapshot_pay_modes(snapshot: list[dict[str, Any]] | str | None) -> set[str]:
    if isinstance(snapshot, str):
        snapshot = loads(snapshot, []) or []
    if not isinstance(snapshot, list):
        return set()
    return {
        str(row.get('pay_mode') or '').strip()
        for row in snapshot
        if isinstance(row, dict) and str(row.get('pay_mode') or '').strip()
    }


def _mode_bucket(modes: set[str], group_key: str, doc_type: str) -> str:
    text = ''.join(sorted(modes)) + group_key
    if doc_type == 'external_payment' or modes & EXTERNAL_PAY_MODES:
        return 'external'
    if modes and modes <= SELF_PAY_MODES:
        return 'self'
    if modes & YIYOUPIN_CONSULTANT_TRANSFER_MODES or '易优聘' in text or '顾问' in text:
        return 'yiyoupin_consultant'
    if modes:
        return 'other_internal_transfer'
    return 'unknown'


class URDocumentPlanner:
    def __init__(self, db: URDB | None = None):
        self.db = db or URDB()
        self._amounts = URAmountBuilder()

    def build_plan(self, batch_id: int, persist: bool = True) -> dict[str, Any]:
        with self.db.connect() as conn:
            batch = conn.execute("SELECT * FROM ur_batches WHERE id = ?", (batch_id,)).fetchone()
            if not batch:
                raise ValueError('批次不存在')
            rows = rows_to_dicts(conn.execute("""
                SELECT r.*, l.source_kind, l.company_name, l.bank_name, l.bank_account,
                       l.account_type, l.applicability,
                       l.location_full_name, l.location_short_name, l.pay_mode,
                       l.payment_total_enabled, l.invoice_total_enabled,
                       l.payment_split_enabled, l.external_payment_enabled,
                       l.dispatch_request_enabled, l.payroll_detail_enabled,
                       l.tax_fee_rate
                FROM ur_payroll_rows r
                LEFT JOIN ur_pay_locations l ON r.pay_location_id = l.id
                WHERE r.batch_id = ? AND r.row_status != 'error'
                  AND r.tax IS NOT NULL AND r.real_pay IS NOT NULL
                ORDER BY r.row_index
            """, (batch_id,)).fetchall())

        items = sort_document_plan_items(self._build_items(dict(batch), rows))
        validation = self._validate_items(rows, items)
        summary = self._summary(rows, items, validation)
        if persist:
            with self.db.connect() as conn:
                conn.execute("DELETE FROM ur_document_plans WHERE batch_id = ?", (batch_id,))
                conn.execute("DELETE FROM ur_document_plan_items WHERE batch_id = ?", (batch_id,))
                conn.execute("""
                    INSERT INTO ur_document_plans (
                        batch_id, status, item_count, total_employee_count,
                        total_real_pay, total_tax, total_wage,
                        total_service_fee, total_tax_fee, validation_json
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    batch_id,
                    'planned_with_warnings' if validation['warning_count'] else 'planned',
                    summary['item_count'],
                    summary['total_employee_count'],
                    summary['total_real_pay'],
                    summary['total_tax'],
                    summary['total_wage'],
                    summary['total_service_fee'],
                    summary['total_tax_fee'],
                    dumps(validation),
                ))
                for item in items:
                    conn.execute("""
                        INSERT INTO ur_document_plan_items (
                            batch_id, document_type, sheet_name, group_key,
                            pay_location_ids, employee_count, real_pay_total,
                            tax_total, wage_total, service_fee_total,
                            tax_fee_total, grand_total, payer_name, payee_name,
                            payee_bank, payee_account, payee_account_type,
                            payee_applicability, pay_location_input_sources,
                            pay_location_match_statuses, master_version_id,
                            cooperation_version_id, cooperation_mode_id,
                            cooperation_display_name, account_snapshot_json,
                            input_service_fee_present, template_sheet,
                            amount_policy, source_row_ids
                        ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                    """, (
                        batch_id, item['document_type'], item['sheet_name'], item.get('group_key'),
                        dumps(item.get('pay_location_ids') or []), item['employee_count'],
                        item['real_pay_total'], item['tax_total'], item['wage_total'],
                        item['service_fee_total'], item['tax_fee_total'], item['grand_total'],
                        item.get('payer_name'), item.get('payee_name'), item.get('payee_bank'),
                        item.get('payee_account'), item.get('payee_account_type'),
                        item.get('payee_applicability'),
                        dumps(item.get('pay_location_input_sources') or []),
                        dumps(item.get('pay_location_match_statuses') or []),
                        item.get('master_version_id'), item.get('cooperation_version_id'),
                        item.get('cooperation_mode_id'), item.get('cooperation_display_name'),
                        dumps(item.get('account_snapshot') or []),
                        item.get('input_service_fee_present') or 0,
                        item.get('template_sheet'),
                        item.get('amount_policy', 'real_tax_service_tax'),
                        dumps(item.get('source_row_ids') or []),
                    ))
        return {'batch_id': batch_id, 'summary': summary, 'validation': validation, 'items': items, 'item_count': len(items)}

    def get_plan(self, batch_id: int) -> dict[str, Any]:
        with self.db.connect() as conn:
            plan = row_to_dict(conn.execute("""
                SELECT * FROM ur_document_plans
                WHERE batch_id = ?
                ORDER BY id DESC
                LIMIT 1
            """, (batch_id,)).fetchone())
            rows = rows_to_dicts(conn.execute("""
                SELECT * FROM ur_document_plan_items
                WHERE batch_id = ?
                ORDER BY id
            """, (batch_id,)).fetchall())
        validation = loads((plan or {}).get('validation_json'), {'issues': [], 'error_count': 0, 'warning_count': 0})
        summary = {
            'item_count': len(rows),
            'total_employee_count': (plan or {}).get('total_employee_count') or 0,
            'total_real_pay': (plan or {}).get('total_real_pay') or 0,
            'total_tax': (plan or {}).get('total_tax') or 0,
            'total_wage': (plan or {}).get('total_wage') or 0,
            'total_service_fee': (plan or {}).get('total_service_fee') or 0,
            'total_tax_fee': (plan or {}).get('total_tax_fee') or 0,
            'status': (plan or {}).get('status') or 'not_built',
        }
        rows = sort_document_plan_items(rows)
        return {'batch_id': batch_id, 'summary': summary, 'validation': validation, 'items': rows, 'item_count': len(rows)}

    def _base_item(
        self,
        doc_type: str,
        sheet_name: str,
        group_key: str,
        rows: list[dict[str, Any]],
        loc: dict[str, Any] | None = None,
        template_sheet: str | None = None,
        amount_policy: str | None = None,
        batch: dict[str, Any] | None = None,
        cooperation_mode: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        real = self._amounts.real_pay_total(rows)
        tax = self._amounts.tax_total(rows)
        wage = self._amounts.salary_plus_tax_total(rows)
        snapshot = self._account_snapshot(rows)
        batch = batch or {}
        cooperation_mode = cooperation_mode or {}
        group_total_account = (
            self.resolve_group_total_account(batch, group_key, snapshot)
            if doc_type in {'internal_payment_total', 'invoice_total'}
            else {}
        )
        input_service_fee_present = self._input_service_fee_present(rows)
        service = self._service_fee_total_for_item(doc_type, group_key, rows, snapshot, group_total_account)
        tax_fee_rate = self._tax_fee_rate_for_item(doc_type, rows, snapshot, loc, group_total_account)
        tax_fee = self._amounts.tax_fee_total(
            doc_type,
            rows,
            service_fee_total=service,
            tax_fee_rate=tax_fee_rate,
        )
        policy = amount_policy or self._default_amount_policy(doc_type)
        grand = self._grand_total_for_policy(policy, real, tax, wage, service, tax_fee)
        primary_account = self._primary_account(snapshot, loc)
        input_sources = sorted({r.get('pay_location_input_source') or '' for r in rows if r.get('pay_location_input_source')})
        match_statuses = sorted({r.get('pay_location_match_status') or '' for r in rows if r.get('pay_location_match_status')})
        primary_account = (
            group_total_account
            if doc_type in {'internal_payment_total', 'invoice_total'}
            else primary_account
        ) or primary_account
        return {
            'document_type': doc_type,
            'sheet_name': _safe_sheet(sheet_name),
            'group_key': group_key,
            'pay_location_ids': sorted({r.get('pay_location_id') for r in rows if r.get('pay_location_id')}),
            'employee_count': len(rows),
            'real_pay_total': real,
            'tax_total': tax,
            'wage_total': wage,
            'service_fee_total': service,
            'input_service_fee_present': 1 if input_service_fee_present else 0,
            'tax_fee_total': tax_fee,
            'grand_total': grand,
            'payer_name': None,
            'payee_name': primary_account.get('company_name'),
            'payee_bank': primary_account.get('bank_name'),
            'payee_account': primary_account.get('bank_account'),
            'payee_account_type': primary_account.get('account_type'),
            'payee_applicability': primary_account.get('applicability'),
            'pay_location_input_sources': input_sources,
            'pay_location_match_statuses': match_statuses,
            'master_version_id': batch.get('master_version_id'),
            'cooperation_version_id': batch.get('cooperation_version_id'),
            'cooperation_mode_id': batch.get('cooperation_mode_id'),
            'cooperation_display_name': cooperation_mode.get('company_display_name'),
            'account_snapshot': snapshot,
            'template_sheet': template_sheet,
            'amount_policy': policy,
            'source_row_ids': [r['id'] for r in rows],
        }

    def _service_fee_total_for_item(
        self,
        doc_type: str,
        group_key: str,
        rows: list[dict[str, Any]],
        snapshot: list[dict[str, Any]],
        group_total_account: dict[str, Any],
    ) -> float:
        return self._amounts.service_fee_total(
            doc_type,
            group_key,
            rows,
            snapshot=snapshot,
            group_total_account=group_total_account,
        )

    def _input_service_fee_present(self, rows: list[dict[str, Any]]) -> bool:
        return self._amounts.input_service_fee_present(rows)

    def _input_service_fee_total(self, rows: list[dict[str, Any]]) -> float:
        return self._amounts.input_service_fee_total(rows)

    def _tax_fee_rate_for_item(
        self,
        doc_type: str,
        rows: list[dict[str, Any]],
        snapshot: list[dict[str, Any]],
        loc: dict[str, Any] | None,
        group_total_account: dict[str, Any],
    ) -> float:
        return self._amounts.tax_fee_rate_for_item(
            doc_type,
            rows,
            snapshot=snapshot,
            loc=loc,
            group_total_account=group_total_account,
        )

    def _service_fee_per_row_for_tax(self, doc_type: str, service: float, row_count: int) -> float:
        return self._amounts.service_fee_per_row_for_tax(doc_type, service, row_count)

    def _is_transfer_branch_split_doc(
        self,
        doc_type: str,
        group_key: str,
        snapshot: list[dict[str, Any]],
    ) -> bool:
        if doc_type not in {'internal_payment_split', 'dispatch_request', 'payroll_detail_split'}:
            return False
        return self._amounts.is_transfer_branch_split_doc(doc_type, group_key, snapshot)

    def _is_transfer_total_doc(
        self,
        doc_type: str,
        group_key: str,
        snapshot: list[dict[str, Any]],
    ) -> bool:
        if doc_type not in {'internal_payment_total', 'invoice_total'}:
            return False
        return self._amounts.is_transfer_total_doc(doc_type, group_key, snapshot)

    def _is_yiyoupin_or_consultant_transfer(
        self,
        group_key: str,
        snapshot: list[dict[str, Any]],
    ) -> bool:
        return self._amounts.is_yiyoupin_or_consultant_transfer(group_key, snapshot)

    def _account_snapshot(self, rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
        grouped: dict[int, dict[str, Any]] = {}
        for row in rows:
            loc_id = row.get('pay_location_id')
            if not loc_id:
                continue
            loc_id = int(loc_id)
            item = grouped.setdefault(loc_id, {
                'pay_location_id': loc_id,
                'source_kind': row.get('source_kind'),
                'company_name': row.get('company_name'),
                'bank_name': row.get('bank_name'),
                'bank_account': row.get('bank_account'),
                'account_type': row.get('account_type'),
                'applicability': row.get('applicability'),
                'location_full_name': row.get('location_full_name'),
                'location_short_name': row.get('location_short_name'),
                'pay_mode': row.get('pay_mode'),
                'employee_count': 0,
                'pay_location_input_sources': set(),
                'pay_location_match_statuses': set(),
            })
            item['employee_count'] += 1
            if row.get('pay_location_input_source'):
                item['pay_location_input_sources'].add(row['pay_location_input_source'])
            if row.get('pay_location_match_status'):
                item['pay_location_match_statuses'].add(row['pay_location_match_status'])

        snapshot = []
        for loc_id in sorted(grouped):
            item = dict(grouped[loc_id])
            item['pay_location_input_sources'] = sorted(item['pay_location_input_sources'])
            item['pay_location_match_statuses'] = sorted(item['pay_location_match_statuses'])
            snapshot.append(item)
        return snapshot

    def _primary_account(
        self,
        snapshot: list[dict[str, Any]],
        loc: dict[str, Any] | None = None,
    ) -> dict[str, Any]:
        if loc:
            return {
                'company_name': loc.get('company_name'),
                'bank_name': loc.get('bank_name'),
                'bank_account': loc.get('bank_account'),
                'account_type': loc.get('account_type'),
                'applicability': loc.get('applicability'),
            }
        if snapshot:
            return snapshot[0]
        return {}

    def resolve_group_total_account(
        self,
        batch: dict[str, Any],
        group_key: str | None,
        snapshot: list[dict[str, Any]] | str | None,
    ) -> dict[str, Any]:
        master_version_id = (batch or {}).get('master_version_id')
        if not master_version_id:
            return {}

        modes = _snapshot_pay_modes(snapshot)
        group = str(group_key or '').strip()
        labels = self._group_total_account_labels(group, modes)
        if not labels:
            return {}

        placeholders = ','.join('?' for _ in labels)
        with self.db.connect() as conn:
            row = row_to_dict(conn.execute(f"""
                SELECT company_name, bank_name, bank_account, account_type, applicability,
                       location_full_name, location_short_name, pay_mode,
                       service_fee_per_head, tax_fee_per_head, tax_fee_rate
                FROM ur_pay_locations
                WHERE version_id = ?
                  AND (
                      location_short_name IN ({placeholders})
                      OR location_full_name IN ({placeholders})
                      OR company_name IN ({placeholders})
                  )
                ORDER BY
                    CASE
                        WHEN location_short_name = ? THEN 0
                        WHEN location_full_name = ? THEN 1
                        WHEN company_name = ? THEN 2
                        ELSE 9
                    END,
                    id
                LIMIT 1
            """, (
                master_version_id,
                *labels,
                *labels,
                *labels,
                labels[0],
                labels[0],
                labels[0],
            )).fetchone())
        return row or {}

    def _group_total_account_labels(self, group: str, modes: set[str]) -> list[str]:
        text = group + ''.join(sorted(modes))
        if '转易优聘' in modes or group == '转易优聘' or '易优聘' in text:
            return ['易优聘', '上海易优聘人力资源有限公司']
        if '转顾问' in modes or group == '转顾问' or '顾问' in text:
            return [
                '顾问',
                '睿远人力资源顾问（上海）有限公司',
                '睿远人力资源顾问(上海)有限公司',
            ]
        target = group[1:] if group.startswith('转') else group
        return [target] if target else []

    def _default_amount_policy(self, doc_type: str) -> str:
        return self._amounts.default_amount_policy(doc_type)

    def _grand_total_for_policy(
        self,
        policy: str,
        real: float,
        tax: float,
        wage: float,
        service: float,
        tax_fee: float,
    ) -> float:
        return self._amounts.grand_total_for_policy(policy, real, tax, wage, service, tax_fee)

    def _build_items(self, batch: dict[str, Any], rows: list[dict[str, Any]]) -> list[dict[str, Any]]:
        client = batch.get('client_short') or batch.get('client_name') or '客户'
        cooperation_mode = self._cooperation_mode(batch)
        payment_notice_company = self._payment_notice_control_company(batch)
        items: list[dict[str, Any]] = []
        items.append(self._base_item('salary_total', '工资总表', 'all', rows, template_sheet='工资总表', batch=batch, cooperation_mode=cooperation_mode))
        items.append(self._base_item('tax_cumulative_total', '累计个税总表', 'all', rows, template_sheet='累计个税总表', batch=batch, cooperation_mode=cooperation_mode))
        items.append(self._base_item('payroll_detail_total', '合计发薪明细', 'all', rows, template_sheet='发薪明细', batch=batch, cooperation_mode=cooperation_mode))
        payment_notice_item = self._base_item(
            'payment_notice_home', '付款通知', 'all', rows,
            template_sheet=DOCUMENT_TEMPLATE_SHEETS['payment_notice_home'],
            batch=batch, cooperation_mode=cooperation_mode,
        )
        payment_notice_account = self._payment_notice_control_account(batch, payment_notice_company)
        if payment_notice_account:
            payment_notice_item.update({
                'payee_name': payment_notice_account.get('company_name'),
                'payee_bank': payment_notice_account.get('bank_name'),
                'payee_account': payment_notice_account.get('bank_account'),
                'payee_account_type': payment_notice_account.get('account_type'),
                'payee_applicability': payment_notice_account.get('applicability'),
                'account_snapshot': [payment_notice_account],
            })
        items.append(payment_notice_item)

        by_loc: dict[int, list[dict[str, Any]]] = defaultdict(list)
        loc_data: dict[int, dict[str, Any]] = {}
        for r in rows:
            loc_id = r.get('pay_location_id')
            if not loc_id:
                continue
            by_loc[int(loc_id)].append(r)
            loc_data[int(loc_id)] = r

        by_transfer_group: dict[tuple[str, str], list[dict[str, Any]]] = defaultdict(list)
        force_total_groups: set[tuple[str, str]] = set()
        for loc_id, loc_rows in by_loc.items():
            loc = loc_data[loc_id]
            short = loc.get('location_short_name') or loc.get('location_full_name') or loc.get('pay_location_raw')
            if int(loc.get('payroll_detail_enabled') or 0):
                items.append(self._base_item(
                    'payroll_detail_split', f'{short}-发薪明细', str(short), loc_rows, loc,
                    template_sheet='发薪明细', batch=batch, cooperation_mode=cooperation_mode,
                ))
            if int(loc.get('external_payment_enabled') or 0):
                items.append(self._base_item(
                    'external_payment', f'对外付款-{short}', str(short), loc_rows, loc,
                    template_sheet=DOCUMENT_TEMPLATE_SHEETS['external_payment'], batch=batch, cooperation_mode=cooperation_mode,
                ))
            if int(loc.get('payment_split_enabled') or 0):
                items.append(self._base_item(
                    'internal_payment_split', f'{short}-付款', str(short), loc_rows, loc,
                    template_sheet=DOCUMENT_TEMPLATE_SHEETS['internal_payment_split'], batch=batch, cooperation_mode=cooperation_mode,
                ))
            if int(loc.get('dispatch_request_enabled') or 0):
                items.append(self._base_item(
                    'dispatch_request', f'{short}-发放申请', str(short), loc_rows, loc,
                    template_sheet=DOCUMENT_TEMPLATE_SHEETS['dispatch_request'], batch=batch, cooperation_mode=cooperation_mode,
                ))
            mode = loc.get('pay_mode') or ''
            if mode in ('转易优聘', '转顾问'):
                by_transfer_group[(mode, mode)].extend(loc_rows)
            control_mode = self._payment_notice_control_transfer_mode(loc)
            if self._payment_notice_company_requires_transfer_total(payment_notice_company, control_mode):
                group_label = control_mode
                force_key = (control_mode, group_label)
                if (mode, mode) != force_key:
                    by_transfer_group[force_key].extend(loc_rows)
                force_total_groups.add(force_key)

        for (mode, group_label), mode_rows in by_transfer_group.items():
            mode_locs = [loc_data[int(r['pay_location_id'])] for r in mode_rows if r.get('pay_location_id')]
            sheet_label = self._transfer_total_sheet_label(mode, group_label)
            if (mode, group_label) in force_total_groups or any(int(loc.get('payment_total_enabled') or 0) for loc in mode_locs):
                items.append(self._base_item(
                    'internal_payment_total', f'{sheet_label}-合计付款', group_label, mode_rows, None,
                    template_sheet=DOCUMENT_TEMPLATE_SHEETS['internal_payment_total'], batch=batch, cooperation_mode=cooperation_mode,
                ))
            if (mode, group_label) in force_total_groups or any(int(loc.get('invoice_total_enabled') or 0) for loc in mode_locs):
                items.append(self._base_item(
                    'invoice_total', f'{sheet_label}-合计开票', group_label, mode_rows, None,
                    template_sheet=DOCUMENT_TEMPLATE_SHEETS['invoice_total'], batch=batch, cooperation_mode=cooperation_mode,
                ))

        for item in items:
            item['payer_name'] = client
        return items

    def _cooperation_mode(self, batch: dict[str, Any]) -> dict[str, Any]:
        mode_id = batch.get('cooperation_mode_id')
        if not mode_id:
            return {}
        with self.db.connect() as conn:
            return row_to_dict(conn.execute("""
                SELECT * FROM ur_client_cooperation_modes
                WHERE id = ?
            """, (mode_id,)).fetchone()) or {}

    def _payment_notice_control_company(self, batch: dict[str, Any]) -> str:
        batch_id = (batch or {}).get('id')
        if not batch_id:
            return ''
        with self.db.connect() as conn:
            source_file = row_to_dict(conn.execute("""
                SELECT saved_path
                FROM ur_batch_files
                WHERE batch_id = ? AND file_role = 'payroll_input'
                ORDER BY id
                LIMIT 1
            """, (batch_id,)).fetchone())
        saved_path = str((source_file or {}).get('saved_path') or '').strip()
        if not saved_path or not Path(saved_path).exists():
            return ''
        try:
            wb = load_workbook(saved_path, read_only=True, data_only=True)
            try:
                if '客户信息' not in wb.sheetnames:
                    return ''
                info = salary_template_adapter._read_client_info(wb['客户信息'])
            finally:
                wb.close()
        except Exception:
            return ''
        return str(info.get('付款通知公司控制') or '').strip()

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
                       location_full_name, location_short_name, pay_mode,
                       service_fee_per_head, tax_fee_per_head, tax_fee_rate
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

    def _payment_notice_control_transfer_mode(self, loc: dict[str, Any]) -> str:
        mode = str((loc or {}).get('pay_mode') or '').strip()
        if mode in TRANSFER_TARGET_COMPANIES:
            return mode
        short = str((loc or {}).get('location_short_name') or '').strip()
        full = str((loc or {}).get('location_full_name') or '').strip()
        company = str((loc or {}).get('company_name') or '').strip()
        for direct_mode, target_company in DIRECT_TARGET_COMPANIES.items():
            if short == direct_mode or full == target_company or company == target_company:
                return direct_mode
        text = ''.join(str((loc or {}).get(key) or '') for key in (
            'company_name',
            'location_full_name',
            'location_short_name',
        ))
        if '易优聘' in text:
            return '转易优聘'
        if '顾问' in text:
            return '转顾问'
        return ''

    def _transfer_total_sheet_label(self, transfer_mode: str, group_key: str) -> str:
        mode = str(transfer_mode or '').strip()
        group = str(group_key or '').strip()
        return group or mode

    def _payment_notice_company_requires_transfer_total(
        self,
        payment_notice_company: str,
        transfer_mode: str,
    ) -> bool:
        if transfer_mode not in TOTAL_TARGET_COMPANIES:
            return False
        control = str(payment_notice_company or '').strip()
        if not control:
            return False
        target = TOTAL_TARGET_COMPANIES[transfer_mode]
        return control != target

    def _summary(
        self,
        rows: list[dict[str, Any]],
        items: list[dict[str, Any]],
        validation: dict[str, Any],
    ) -> dict[str, Any]:
        return {
            'item_count': len(items),
            'total_employee_count': len(rows),
            'total_real_pay': _round2(sum(float(r.get('real_pay') or 0) for r in rows)),
            'total_tax': _round2(sum(float(r.get('tax') or 0) for r in rows)),
            'total_wage': _round2(sum(float(r.get('real_pay') or 0) + float(r.get('tax') or 0) for r in rows)),
            'total_service_fee': self._summary_service_fee(items),
            'total_tax_fee': _round2(sum(i['tax_fee_total'] for i in items if i['document_type'] == 'invoice_total')),
            'validation_error_count': validation['error_count'],
            'validation_warning_count': validation['warning_count'],
        }

    def _summary_service_fee(self, items: list[dict[str, Any]]) -> float:
        invoice_service = _round2(sum(
            float(i.get('service_fee_total') or 0)
            for i in items
            if i['document_type'] == 'invoice_total'
        ))
        if invoice_service:
            return invoice_service
        return _round2(sum(
            float(i.get('service_fee_total') or 0)
            for i in items
            if i['document_type'] == 'internal_payment_total'
        ))

    def _validate_items(self, rows: list[dict[str, Any]], items: list[dict[str, Any]]) -> dict[str, Any]:
        issues: list[dict[str, Any]] = []

        def add(severity: str, code: str, message: str, item: dict[str, Any] | None = None) -> None:
            issues.append({
                'severity': severity,
                'code': code,
                'message': message,
                'document_type': (item or {}).get('document_type'),
                'sheet_name': (item or {}).get('sheet_name'),
            })

        row_count = len(rows)
        for required in ('salary_total', 'tax_cumulative_total', 'payroll_detail_total', 'payment_notice_home'):
            if not any(item['document_type'] == required for item in items):
                add('error', 'missing_required_document', f'缺少必需单据计划：{required}')

        for item in items:
            expected = self._grand_total_for_policy(
                item['amount_policy'],
                item['real_pay_total'],
                item['tax_total'],
                item['wage_total'],
                item['service_fee_total'],
                item['tax_fee_total'],
            )
            if abs(expected - item['grand_total']) > 0.01:
                add('error', 'amount_policy_mismatch', f"金额口径与合计金额不一致，应为 {expected}", item)
            if item['employee_count'] == 0 and row_count > 0:
                add('warning', 'empty_document_item', '单据计划没有来源工资行', item)
            if (
                item['document_type'] in PAYMENT_DOC_TYPES
                and item['document_type'] not in {'external_payment', 'dispatch_request'}
                and item['grand_total'] != item['real_pay_total']
            ):
                add('warning', 'payment_amount_policy_check', '付款类单据当前按实发工资作为付款金额', item)
            if item['document_type'] == 'invoice_total':
                expected_invoice = _round2(item['wage_total'] + item['service_fee_total'] + item['tax_fee_total'])
                if abs(expected_invoice - item['grand_total']) > 0.01:
                    add('error', 'invoice_amount_mismatch', f'开票金额应为工资小计+服务费+税费={expected_invoice}', item)

        return {
            'issues': issues,
            'error_count': sum(1 for i in issues if i['severity'] == 'error'),
            'warning_count': sum(1 for i in issues if i['severity'] == 'warning'),
        }

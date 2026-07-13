"""UR amount source and policy helpers."""
from __future__ import annotations

from typing import Any

from .ur_rules import YIYOUPIN_CONSULTANT_TRANSFER_MODES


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


def _round2(value: Any) -> float:
    return round(float(value or 0), 2)


class URAmountBuilder:
    """Centralize UR amount policies without touching workbook rendering."""

    def real_pay_total(self, rows: list[dict[str, Any]]) -> float:
        return _round2(sum(float(row.get('real_pay') or 0) for row in rows))

    def tax_total(self, rows: list[dict[str, Any]]) -> float:
        return _round2(sum(float(row.get('tax') or 0) for row in rows))

    def salary_plus_tax_total(self, rows: list[dict[str, Any]]) -> float:
        return _round2(self.real_pay_total(rows) + self.tax_total(rows))

    def payment_notice_salary_total(self, rows: list[dict[str, Any]]) -> float:
        return self.salary_plus_tax_total(rows)

    def dispatch_request_amount(self, rows: list[dict[str, Any]]) -> float:
        return self.real_pay_total(rows)

    def payment_sheet_salary_subtotal(self, rows: list[dict[str, Any]]) -> float:
        return self.salary_plus_tax_total(rows)

    def invoice_sheet_salary_subtotal(self, rows: list[dict[str, Any]]) -> float:
        return self.salary_plus_tax_total(rows)

    def input_service_fee_present(self, rows: list[dict[str, Any]]) -> bool:
        return any(int(row.get('input_service_fee_present') or 0) for row in rows)

    def input_service_fee_total(self, rows: list[dict[str, Any]]) -> float:
        return _round2(sum(float(row.get('input_service_fee') or 0) for row in rows))

    def transfer_group_service_fee(
        self,
        rows: list[dict[str, Any]],
        group_total_account: dict[str, Any] | None = None,
    ) -> float:
        account = group_total_account or {}
        total_fee = account.get('service_fee_per_head')
        if total_fee is not None:
            return _round2(float(total_fee or 0) * len(rows))
        return _round2(sum(float(row.get('service_fee') or 0) for row in rows))

    def service_fee_total(
        self,
        doc_type: str,
        group_key: str,
        rows: list[dict[str, Any]],
        *,
        snapshot: list[dict[str, Any]] | None = None,
        group_total_account: dict[str, Any] | None = None,
    ) -> float:
        if doc_type == 'payment_notice_home':
            return self.input_service_fee_total(rows) if self.input_service_fee_present(rows) else 0.0
        snapshot = snapshot or []
        group_total_account = group_total_account or {}
        if self.is_transfer_branch_split_doc(doc_type, group_key, snapshot):
            return 0.0
        if self.is_transfer_total_doc(doc_type, group_key, snapshot):
            return self.transfer_group_service_fee(rows, group_total_account)
        return _round2(sum(float(row.get('service_fee') or 0) for row in rows))

    def tax_fee_rate_for_item(
        self,
        doc_type: str,
        rows: list[dict[str, Any]],
        *,
        snapshot: list[dict[str, Any]] | None = None,
        loc: dict[str, Any] | None = None,
        group_total_account: dict[str, Any] | None = None,
    ) -> float:
        snapshot = snapshot or []
        group_total_account = group_total_account or {}
        if self.is_transfer_branch_split_doc(doc_type, '', snapshot):
            return 0.0
        rate = group_total_account.get('tax_fee_rate')
        if rate is not None:
            return float(rate or 0)
        if loc and loc.get('tax_fee_rate') is not None:
            return float(loc.get('tax_fee_rate') or 0)
        for row in rows:
            if row.get('tax_fee_rate') is not None:
                return float(row.get('tax_fee_rate') or 0)
        return 0.0

    def tax_fee_total(
        self,
        doc_type: str,
        rows: list[dict[str, Any]],
        *,
        service_fee_total: float,
        tax_fee_rate: float,
    ) -> float:
        per_row_service = self.service_fee_per_row_for_tax(doc_type, service_fee_total, len(rows))
        return _round2(sum(
            (
                float(row.get('real_pay') or 0)
                + float(row.get('tax') or 0)
                + per_row_service
            ) * tax_fee_rate
            for row in rows
        ))

    def service_fee_per_row_for_tax(self, doc_type: str, service_fee_total: float, row_count: int) -> float:
        if doc_type in {'internal_payment_total', 'invoice_total'} and row_count:
            return float(service_fee_total or 0) / row_count
        return 0.0

    def default_amount_policy(self, doc_type: str) -> str:
        if doc_type == 'invoice_total':
            return 'invoice_real_tax_service_tax'
        if doc_type == 'external_payment':
            return 'external_real_tax_service'
        if doc_type == 'dispatch_request':
            return 'dispatch_real_tax'
        if doc_type in PAYMENT_DOC_TYPES:
            return 'payment_real_pay'
        if doc_type in DETAIL_DOC_TYPES:
            return 'detail_real_tax'
        return 'real_tax_service_tax'

    def grand_total_for_policy(
        self,
        policy: str,
        real: float,
        tax: float,
        wage: float,
        service: float,
        tax_fee: float,
    ) -> float:
        if policy == 'payment_real_pay':
            return _round2(real)
        if policy == 'detail_real_tax':
            return _round2(wage)
        if policy == 'invoice_real_tax_service_tax':
            return _round2(wage + service + tax_fee)
        if policy == 'external_real_tax_service':
            return _round2(wage + service)
        if policy == 'dispatch_real_tax':
            return _round2(wage)
        if policy == 'service_only':
            return _round2(service)
        if policy == 'service_tax':
            return _round2(service + tax_fee)
        return _round2(wage + service + tax_fee)

    def is_transfer_branch_split_doc(
        self,
        doc_type: str,
        group_key: str,
        snapshot: list[dict[str, Any]],
    ) -> bool:
        if doc_type not in {'internal_payment_split', 'dispatch_request', 'payroll_detail_split'}:
            return False
        return self.is_yiyoupin_or_consultant_transfer(group_key, snapshot)

    def is_transfer_total_doc(
        self,
        doc_type: str,
        group_key: str,
        snapshot: list[dict[str, Any]],
    ) -> bool:
        if doc_type not in {'internal_payment_total', 'invoice_total'}:
            return False
        return self.is_yiyoupin_or_consultant_transfer(group_key, snapshot)

    def is_yiyoupin_or_consultant_transfer(
        self,
        group_key: str,
        snapshot: list[dict[str, Any]],
    ) -> bool:
        modes = self.snapshot_pay_modes(snapshot)
        text = str(group_key or '') + ''.join(sorted(modes))
        return bool(modes & YIYOUPIN_CONSULTANT_TRANSFER_MODES or '转易优聘' in text or '转顾问' in text)

    def snapshot_pay_modes(self, snapshot: list[dict[str, Any]] | None) -> set[str]:
        if not isinstance(snapshot, list):
            return set()
        return {
            str(row.get('pay_mode') or '').strip()
            for row in snapshot
            if isinstance(row, dict) and str(row.get('pay_mode') or '').strip()
        }

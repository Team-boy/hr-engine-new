"""UR workbook formula generation helpers."""
from __future__ import annotations

from collections.abc import Callable
from typing import Any

from openpyxl.utils import get_column_letter

from .ur_db import loads


class URFormulaBuilder:
    """Build formulas for UR rendered workbook cells.

    The builder receives the salary layout resolver from the renderer so formula
    generation can stay independent from input workbook parsing.
    """

    def __init__(self, input_salary_layout: Callable[[dict[str, Any]], dict[str, Any]]):
        self._input_salary_layout = input_salary_layout

    def payment_notice_payable_total_formula(self, data: dict[str, Any]) -> str | None:
        items = data.get('plan_items') or []
        total_payment_items = [
            item for item in items
            if item.get('document_type') == 'internal_payment_total'
        ]
        covered_by_total: set[int] = set()
        for item in total_payment_items:
            covered_by_total.update(loads(item.get('source_row_ids'), []) or [])

        payment_doc_types = {'external_payment', 'internal_payment_total', 'internal_payment_split'}
        covered_by_payment: set[int] = set()
        for item in items:
            if item.get('document_type') in payment_doc_types:
                covered_by_payment.update(loads(item.get('source_row_ids'), []) or [])

        terms: list[str] = []
        for item in items:
            doc_type = item.get('document_type')
            source_ids = set(loads(item.get('source_row_ids'), []) or [])
            if doc_type == 'external_payment':
                terms.append(f'{self.quoted_sheet_name(item["sheet_name"])}!H21')
            elif doc_type == 'internal_payment_total':
                terms.append(f'{self.quoted_sheet_name(item["sheet_name"])}!H25')
            elif doc_type == 'internal_payment_split':
                if source_ids and source_ids <= covered_by_total:
                    continue
                terms.append(f'{self.quoted_sheet_name(item["sheet_name"])}!H25')
            elif doc_type == 'dispatch_request':
                if source_ids and source_ids <= covered_by_total:
                    continue
                if source_ids and source_ids <= covered_by_payment:
                    continue
                terms.append(f'{self.quoted_sheet_name(item["sheet_name"])}!G21')
        if not terms:
            return None
        return f'=SUM({",".join(terms)})'

    def payment_notice_salary_total_formula(self, data: dict[str, Any]) -> str | None:
        layout = self._input_salary_layout(data)
        real_col = self.column_letter_for_canonical(layout, ('实发合计', '实发工资', '实发1'))
        tax_col = self.column_letter_for_canonical(layout, ('个税',))
        cols = [col for col in (real_col, tax_col) if col]
        if not cols:
            return None

        total_detail = next(
            (
                item for item in data.get('plan_items') or []
                if item.get('document_type') == 'payroll_detail_total'
            ),
            None,
        )
        if not total_detail:
            return None

        sheet = self.quoted_sheet_name(total_detail['sheet_name'])
        total_row = self.detail_total_row(total_detail)
        return '=' + '+'.join(f'{sheet}!{col}{total_row}' for col in cols)

    def detail_wage_formula(self, item: dict[str, Any], data: dict[str, Any]) -> str | None:
        parts = self.detail_wage_terms(self.detail_source_items(item, data), data)
        if not parts:
            return None
        return '=' + '+'.join(parts)

    def detail_wage_terms(self, detail_items: list[dict[str, Any]], data: dict[str, Any]) -> list[str]:
        layout = self._input_salary_layout(data)
        real_col = self.column_letter_for_canonical(layout, ('实发合计', '实发工资', '实发1'))
        tax_col = self.column_letter_for_canonical(layout, ('个税',))
        cols = [col for col in (real_col, tax_col) if col]
        terms: list[str] = []
        for col in cols:
            for detail in detail_items:
                sheet = self.quoted_sheet_name(detail['sheet_name'])
                total_row = self.detail_total_row(detail)
                terms.append(f'{sheet}!{col}{total_row}')
        return terms

    def detail_sum_formula(
        self,
        item: dict[str, Any],
        data: dict[str, Any],
        canonical_keys: tuple[str, ...],
    ) -> str | None:
        layout = self._input_salary_layout(data)
        col_letter = self.column_letter_for_canonical(layout, canonical_keys)
        if not col_letter:
            return None
        terms = [
            f"{self.quoted_sheet_name(detail['sheet_name'])}!{col_letter}{self.detail_total_row(detail)}"
            for detail in self.detail_source_items(item, data)
        ]
        if not terms:
            return None
        return '=' + '+'.join(terms)

    def detail_count_formula(self, item: dict[str, Any], data: dict[str, Any]) -> str | None:
        layout = self._input_salary_layout(data)
        col_letter = self.column_letter_for_canonical(layout, ('姓名', '身份证号')) or 'A'
        terms = [
            f"MAX(COUNTA({self.quoted_sheet_name(detail['sheet_name'])}!{col_letter}:{col_letter})-2,0)"
            for detail in self.detail_source_items(item, data)
        ]
        if not terms:
            return None
        return '=' + '+'.join(terms)

    def detail_source_items(self, item: dict[str, Any], data: dict[str, Any]) -> list[dict[str, Any]]:
        item_ids = set(loads(item.get('source_row_ids'), []) or [])
        group = str(item.get('group_key') or '').strip()
        details: list[dict[str, Any]] = []
        for candidate in data.get('plan_items') or []:
            if candidate.get('document_type') != 'payroll_detail_split':
                continue
            candidate_ids = set(loads(candidate.get('source_row_ids'), []) or [])
            if item_ids and candidate_ids and item_ids & candidate_ids:
                details.append(candidate)
            elif not item_ids and group and str(candidate.get('group_key') or '').strip() == group:
                details.append(candidate)
        return details

    def column_letter_for_canonical(self, layout: dict[str, Any], canonical_keys: tuple[str, ...]) -> str | None:
        col_idx = self.column_index_for_canonical(layout, canonical_keys)
        if col_idx is None:
            return None
        return get_column_letter(int(col_idx) + 1)

    def column_index_for_canonical(self, layout: dict[str, Any], canonical_keys: tuple[str, ...]) -> int | None:
        wanted = set(canonical_keys)
        for col_idx, key in (layout.get('canonical_by_col') or {}).items():
            if key in wanted:
                return int(col_idx)
        return None

    def detail_total_row(self, detail_item: dict[str, Any]) -> int:
        source_row_ids = loads(detail_item.get('source_row_ids'), []) or []
        row_count = len(source_row_ids) or int(detail_item.get('employee_count') or 0)
        return row_count + 2

    def quoted_sheet_name(self, sheet_name: str) -> str:
        return f"'{str(sheet_name).replace(chr(39), chr(39) + chr(39))}'"

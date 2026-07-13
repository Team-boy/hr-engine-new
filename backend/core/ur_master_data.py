"""UR 发薪地主数据导入与查询。"""
from __future__ import annotations

import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .ur_db import URDB, dumps, row_to_dict, rows_to_dicts
from .ur_rules import DEDICATED_ACCOUNT_KEYWORDS

ROOT = Path(__file__).resolve().parents[2]


def _latest_doc_file(pattern: str, fallback_name: str) -> Path:
    docs_dir = ROOT / 'docs'
    matches = sorted(docs_dir.glob(pattern), key=_doc_file_sort_key)
    if matches:
        return matches[-1]
    return docs_dir / fallback_name


def _doc_file_sort_key(path: Path) -> tuple[tuple[int, ...], float, str]:
    numbers = re.findall(r'\d+(?:\.\d+)*', path.stem)
    if numbers:
        version = tuple(int(part) for part in numbers[-1].split('.'))
    else:
        version = ()
    try:
        mtime = path.stat().st_mtime
    except OSError:
        mtime = 0
    return version, mtime, path.name


DEFAULT_INTERNAL_FILE = _latest_doc_file('*我司发薪地统计*.xlsx', '副本我司发薪地统计5.27.xlsx')
DEFAULT_EXTERNAL_FILE = _latest_doc_file('对外发薪地统计*.xlsx', '对外发薪地统计5.25.xlsx')


def _text(v) -> str:
    if v is None:
        return ''
    return str(v).replace('\u3000', ' ').strip()


def _num(v):
    if v in (None, ''):
        return None
    try:
        return float(str(v).replace(',', '').strip())
    except (TypeError, ValueError):
        return None


def _yes(v) -> int:
    return 1 if _text(v) in {'是', 'Y', 'y', 'yes', 'YES', '1', 'true', 'True'} else 0


def _norm_key(v) -> str:
    return re.sub(r'\s+', '', _text(v)).lower()


def _location_haystack(loc: dict[str, Any]) -> str:
    return ' '.join([
        _text(loc.get('account_type')),
        _text(loc.get('applicability')),
        _text(loc.get('company_name')),
        _text(loc.get('location_full_name')),
        _text(loc.get('location_short_name')),
    ])


def _special_keyword_for_location(loc: dict[str, Any]) -> str:
    haystack = _location_haystack(loc)
    for keyword in DEDICATED_ACCOUNT_KEYWORDS:
        if keyword in haystack:
            return keyword
    return ''


def _is_dedicated_account(loc: dict[str, Any]) -> bool:
    haystack = _location_haystack(loc)
    return '共管户' in haystack or '专用' in haystack or bool(_special_keyword_for_location(loc))


def _header_map(ws) -> dict[str, int]:
    return {
        _text(ws.cell(1, c).value): c
        for c in range(1, ws.max_column + 1)
        if _text(ws.cell(1, c).value)
    }


def _cell(row, headers: dict[str, int], name: str):
    idx = headers.get(name)
    if not idx:
        return None
    return row[idx - 1] if len(row) >= idx else None


def _read_internal(path: Path) -> list[dict[str, Any]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb['Sheet1']
        headers = _header_map(ws)
        rows = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not _cell(row, headers, '公司名称') or not _cell(row, headers, '发薪地全称'):
                continue
            raw = {k: _cell(row, headers, k) for k in headers}
            rows.append({
                'source_kind': 'internal',
                'company_name': _text(raw.get('公司名称')),
                'bank_name': _text(raw.get('银行')),
                'bank_account': _text(raw.get('账号')),
                'account_type': _text(raw.get('账户性质')),
                'applicability': _text(raw.get('适用性')),
                'location_full_name': _text(raw.get('发薪地全称')),
                'location_short_name': _text(raw.get('发薪地简称')),
                'pay_mode': _text(raw.get('发薪方式')),
                'payment_total_enabled': _yes(raw.get('付款单1-合计')),
                'invoice_total_enabled': _yes(raw.get('开票单-合计')),
                'payment_split_enabled': _yes(raw.get('付款单2-拆分')),
                'external_payment_enabled': 0,
                'dispatch_request_enabled': _yes(raw.get('发放申请单')),
                'payroll_detail_enabled': _yes(raw.get('发薪明细')),
                'service_fee_per_head': _num(raw.get('人事管理费用-服务费/人')),
                'tax_fee_per_head': _num(raw.get('人事管理费用-税费/人 (计算公式)')),
                'tax_fee_rate': _num(raw.get('人事管理费用-税费/人 (税率)')),
                'raw': raw,
            })
        return rows
    finally:
        wb.close()


def _read_external(path: Path) -> list[dict[str, Any]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb['Sheet1']
        headers = _header_map(ws)
        rows = []
        for row in ws.iter_rows(min_row=2, values_only=True):
            if not _cell(row, headers, '公司名称') or not _cell(row, headers, '发薪地全称'):
                continue
            raw = {k: _cell(row, headers, k) for k in headers}
            rows.append({
                'source_kind': 'external',
                'company_name': _text(raw.get('公司名称')),
                'bank_name': _text(raw.get('银行')),
                'bank_account': _text(raw.get('账号')),
                'account_type': _text(raw.get('账户性质')),
                'applicability': _text(raw.get('适用性')),
                'location_full_name': _text(raw.get('发薪地全称')),
                'location_short_name': _text(raw.get('发薪地简称')),
                'pay_mode': '外付款',
                'payment_total_enabled': 0,
                'invoice_total_enabled': 0,
                'payment_split_enabled': 0,
                'external_payment_enabled': _yes(raw.get('对外付款单')),
                'dispatch_request_enabled': 0,
                'payroll_detail_enabled': _yes(raw.get('发薪明细')),
                'service_fee_per_head': None,
                'tax_fee_per_head': None,
                'tax_fee_rate': None,
                'raw': raw,
            })
        return rows
    finally:
        wb.close()


class URMasterDataService:
    def __init__(self, db: URDB | None = None):
        self.db = db or URDB()

    def import_from_files(
        self,
        internal_file: str | Path = DEFAULT_INTERNAL_FILE,
        external_file: str | Path = DEFAULT_EXTERNAL_FILE,
        version_name: str | None = None,
        activate: bool = True,
    ) -> dict[str, Any]:
        internal_file = Path(internal_file)
        external_file = Path(external_file)
        records = _read_internal(internal_file) + _read_external(external_file)
        if not version_name:
            version_name = f"ur-master-{datetime.now().strftime('%Y%m%d%H%M%S')}"
        with self.db.connect() as conn:
            if activate:
                conn.execute("UPDATE ur_master_data_versions SET status = 'inactive'")
            cur = conn.execute(
                "INSERT INTO ur_master_data_versions (version_name, source_files, status) VALUES (?, ?, ?)",
                (
                    version_name,
                    dumps({'internal': str(internal_file), 'external': str(external_file)}),
                    'active' if activate else 'inactive',
                ),
            )
            version_id = cur.lastrowid
            for r in records:
                conn.execute("""
                    INSERT INTO ur_pay_locations (
                        version_id, source_kind, company_name, bank_name, bank_account,
                        account_type, applicability, location_full_name,
                        location_short_name, pay_mode, payment_total_enabled,
                        invoice_total_enabled, payment_split_enabled,
                        external_payment_enabled, dispatch_request_enabled,
                        payroll_detail_enabled, service_fee_per_head,
                        tax_fee_per_head, tax_fee_rate, raw_json
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    version_id, r['source_kind'], r['company_name'], r['bank_name'],
                    r['bank_account'], r['account_type'], r['applicability'],
                    r['location_full_name'], r['location_short_name'], r['pay_mode'],
                    r['payment_total_enabled'], r['invoice_total_enabled'],
                    r['payment_split_enabled'], r['external_payment_enabled'],
                    r['dispatch_request_enabled'], r['payroll_detail_enabled'],
                    r['service_fee_per_head'], r['tax_fee_per_head'], r['tax_fee_rate'],
                    dumps(r['raw']),
                ))
        validation = self.validate_version(version_id, persist=True)
        return {
            'version_id': version_id,
            'version_name': version_name,
            'location_count': len(records),
            'validation_summary': validation['summary'],
        }

    def get_version(self, version_id: int) -> dict[str, Any] | None:
        with self.db.connect() as conn:
            return row_to_dict(conn.execute(
                "SELECT * FROM ur_master_data_versions WHERE id = ?",
                (version_id,),
            ).fetchone())

    def active_version(self) -> dict[str, Any] | None:
        with self.db.connect() as conn:
            row = conn.execute(
                "SELECT * FROM ur_master_data_versions WHERE status = 'active' ORDER BY id DESC LIMIT 1"
            ).fetchone()
            return row_to_dict(row)

    def list_versions(self) -> list[dict[str, Any]]:
        with self.db.connect() as conn:
            return rows_to_dicts(conn.execute("""
                SELECT v.*,
                       COUNT(i.id) AS issue_count,
                       COALESCE(SUM(CASE WHEN i.severity = 'error' THEN 1 ELSE 0 END), 0) AS error_count,
                       COALESCE(SUM(CASE WHEN i.severity = 'warning' THEN 1 ELSE 0 END), 0) AS warning_count
                FROM ur_master_data_versions v
                LEFT JOIN ur_master_data_issues i ON i.version_id = v.id
                GROUP BY v.id
                ORDER BY v.id DESC
            """).fetchall())

    def activate_version(self, version_id: int) -> dict[str, Any]:
        version = self.get_version(version_id)
        if not version:
            raise ValueError('主数据版本不存在')
        validation = self.validate_version(version_id, persist=True)
        with self.db.connect() as conn:
            conn.execute("UPDATE ur_master_data_versions SET status = 'inactive'")
            conn.execute(
                "UPDATE ur_master_data_versions SET status = 'active' WHERE id = ?",
                (version_id,),
            )
        version = self.get_version(version_id)
        return {
            'version': version,
            'validation_summary': validation['summary'],
        }

    def list_locations(self, version_id: int | None = None) -> list[dict[str, Any]]:
        if version_id is None:
            active = self.active_version()
            version_id = active['id'] if active else None
        if version_id is None:
            return []
        with self.db.connect() as conn:
            return rows_to_dicts(conn.execute(
                "SELECT * FROM ur_pay_locations WHERE version_id = ? ORDER BY source_kind, id",
                (version_id,),
            ).fetchall())

    def validate_version(self, version_id: int, persist: bool = True) -> dict[str, Any]:
        if not self.get_version(version_id):
            raise ValueError('主数据版本不存在')

        locations = self.list_locations(version_id)
        issues: list[dict[str, Any]] = []

        def add(
            severity: str,
            code: str,
            message: str,
            loc: dict[str, Any] | None = None,
            field_name: str | None = None,
        ) -> None:
            issues.append({
                'version_id': version_id,
                'pay_location_id': loc.get('id') if loc else None,
                'severity': severity,
                'code': code,
                'field_name': field_name,
                'message': message,
            })

        required_fields = {
            'source_kind': '来源',
            'company_name': '公司名称',
            'location_full_name': '发薪地全称',
            'location_short_name': '发薪地简称',
            'pay_mode': '发薪方式',
        }

        short_name_groups: dict[str, list[dict[str, Any]]] = defaultdict(list)
        account_groups: dict[str, list[dict[str, Any]]] = defaultdict(list)

        for loc in locations:
            for field_name, label in required_fields.items():
                if not _text(loc.get(field_name)):
                    add(
                        'error',
                        f'missing_{field_name}',
                        f"主数据第{loc['id']}条缺少{label}",
                        loc,
                        field_name,
                    )

            short_key = _norm_key(loc.get('location_short_name'))
            account_key = _norm_key(loc.get('bank_account'))
            if short_key:
                short_name_groups[short_key].append(loc)
            if account_key:
                account_groups[account_key].append(loc)

            payment_enabled = any(int(loc.get(flag) or 0) for flag in (
                'payment_total_enabled',
                'payment_split_enabled',
                'external_payment_enabled',
                'dispatch_request_enabled',
            ))
            document_enabled = payment_enabled or any(int(loc.get(flag) or 0) for flag in (
                'invoice_total_enabled',
                'payroll_detail_enabled',
            ))

            if payment_enabled and not _text(loc.get('bank_account')):
                add('error', 'missing_bank_account', '启用付款类单据但缺少银行账号', loc, 'bank_account')
            if payment_enabled and not _text(loc.get('bank_name')):
                add('warning', 'missing_bank_name', '启用付款类单据但缺少银行名称', loc, 'bank_name')

            bank_account = _text(loc.get('bank_account'))
            if bank_account and not re.fullmatch(r'[0-9A-Za-z\- ]+', bank_account):
                add('warning', 'invalid_bank_account_format', '银行账号包含非常规字符，请人工确认', loc, 'bank_account')

            if loc.get('source_kind') == 'external':
                if not int(loc.get('external_payment_enabled') or 0):
                    add('warning', 'external_payment_disabled', '对外发薪地主数据未启用对外付款单', loc, 'external_payment_enabled')
            elif not document_enabled:
                add('warning', 'no_document_enabled', '我司发薪地主数据未启用任何单据开关', loc)

            if loc.get('source_kind') == 'internal' and loc.get('service_fee_per_head') is None:
                add('warning', 'service_fee_missing_default_rule', '主数据未配置服务费单价，将使用系统默认规则', loc, 'service_fee_per_head')

            if _is_dedicated_account(loc):
                keyword = _special_keyword_for_location(loc)
                short_name = _text(loc.get('location_short_name'))
                if keyword and keyword not in short_name:
                    add(
                        'warning',
                        'dedicated_short_name_missing_keyword',
                        f"专用/共管账户简称未体现客户关键词 '{keyword}'",
                        loc,
                        'location_short_name',
                    )
                for item in DEDICATED_ACCOUNT_KEYWORDS:
                    if item in short_name and item not in _location_haystack({**loc, 'location_short_name': ''}):
                        add(
                            'warning',
                            'dedicated_short_name_keyword_mismatch',
                            f"发薪地简称包含 '{item}'，但账户性质/适用性未体现该关键词",
                            loc,
                            'location_short_name',
                        )

        for group in short_name_groups.values():
            if len(group) > 1:
                ids = ','.join(str(item['id']) for item in group)
                for loc in group:
                    add('error', 'duplicate_location_short_name', f"发薪地简称重复，涉及主数据ID：{ids}", loc, 'location_short_name')

        for group in account_groups.values():
            companies = {_norm_key(item.get('company_name')) for item in group}
            if len(group) > 1 and len(companies) > 1:
                ids = ','.join(str(item['id']) for item in group)
                for loc in group:
                    add('warning', 'bank_account_shared_by_companies', f"同一银行账号出现在多个公司，涉及主数据ID：{ids}", loc, 'bank_account')

        summary = {
            'location_count': len(locations),
            'issue_count': len(issues),
            'error_count': sum(1 for i in issues if i['severity'] == 'error'),
            'warning_count': sum(1 for i in issues if i['severity'] == 'warning'),
        }

        if persist:
            with self.db.connect() as conn:
                conn.execute(
                    "DELETE FROM ur_master_data_issues WHERE version_id = ?",
                    (version_id,),
                )
                for issue in issues:
                    conn.execute("""
                        INSERT INTO ur_master_data_issues (
                            version_id, pay_location_id, severity, code, field_name, message
                        ) VALUES (?, ?, ?, ?, ?, ?)
                    """, (
                        issue['version_id'],
                        issue['pay_location_id'],
                        issue['severity'],
                        issue['code'],
                        issue['field_name'],
                        issue['message'],
                    ))

        return {'version_id': version_id, 'summary': summary, 'issues': issues}

    def list_validation_issues(self, version_id: int | None = None) -> list[dict[str, Any]]:
        if version_id is None:
            active = self.active_version()
            version_id = active['id'] if active else None
        if version_id is None:
            return []
        with self.db.connect() as conn:
            return rows_to_dicts(conn.execute("""
                SELECT i.*, l.source_kind, l.company_name, l.location_full_name,
                       l.location_short_name, l.pay_mode
                FROM ur_master_data_issues i
                LEFT JOIN ur_pay_locations l ON i.pay_location_id = l.id
                WHERE i.version_id = ?
                ORDER BY
                    CASE i.severity WHEN 'error' THEN 0 ELSE 1 END,
                    i.id
            """, (version_id,)).fetchall())

"""UR 客户合作模式导入、校验与批次绑定。"""
from __future__ import annotations

import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .ur_db import URDB, dumps, loads, row_to_dict, rows_to_dicts
from .ur_field_mapping import URFieldMappingVersionService
from .ur_master_data import URMasterDataService
from .ur_rules import SPECIAL_ACCOUNT_KEYWORDS

ROOT = Path(__file__).resolve().parents[2]
DEFAULT_COOPERATION_FILE = ROOT / 'data' / 'templates' / '客户合作模式-吴(1).xlsx'


def _text(v) -> str:
    if v is None:
        return ''
    return str(v).replace('\u3000', ' ').strip()


def _norm_key(v) -> str:
    return re.sub(r'\s+', '', _text(v)).lower()


def _yes_option(options: list[str], keyword: str) -> int:
    return 1 if any(keyword in item for item in options) else 0


def _find_col(headers: dict[int, str], required_text: str) -> int | None:
    for col, header in headers.items():
        if required_text in header:
            return col
    return None


def _cell(row: tuple[Any, ...], col: int | None):
    if not col or len(row) < col:
        return None
    return row[col - 1]


def _location_variants(value) -> list[str]:
    text = _text(value)
    if not text:
        return []
    out = [text]
    no_month = re.sub(r'^\d{1,2}月', '', text).strip()
    if no_month and no_month != text:
        out.append(no_month)
    for item in list(out):
        if item.endswith('落地发薪'):
            out.append(item[:-4])
        else:
            out.append(f'{item}落地发薪')
    seen: set[str] = set()
    result = []
    for item in out:
        key = _norm_key(item)
        if key and key not in seen:
            seen.add(key)
            result.append(item)
    return result


def _base_short_name(value) -> str:
    text = _text(value)
    if '-' in text:
        return text.split('-', 1)[0].strip()
    return ''


def _read_cooperation_file(path: Path) -> list[dict[str, Any]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb['Sheet1'] if 'Sheet1' in wb.sheetnames else wb.worksheets[0]
        headers = {
            col: _text(ws.cell(1, col).value)
            for col in range(1, ws.max_column + 1)
        }
        client_col = _find_col(headers, '客户简称')
        company_col = _find_col(headers, '我司名称')
        pay_location_col = _find_col(headers, '发薪地')
        salary_field_profile_col = _find_col(headers, '工资字段规范')
        data_status_col = _find_col(headers, '数据情况')
        if not client_col:
            raise ValueError('客户合作模式缺少“客户简称”列')
        if not company_col:
            raise ValueError('客户合作模式缺少“我司名称”列')
        if not pay_location_col:
            raise ValueError('客户合作模式缺少“发薪地（现阶段）”列')

        known_cols = {
            c for c in (
                client_col,
                company_col,
                pay_location_col,
                salary_field_profile_col,
                data_status_col,
            ) if c
        }
        mode_end_col = data_status_col or (ws.max_column + 1)
        mode_cols = [
            col for col in range(pay_location_col + 1, mode_end_col)
            if col not in known_cols
        ]

        records = []
        for row_index, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
            if not any(_text(v) for v in row):
                continue
            client_short = _text(_cell(row, client_col))
            if not client_short:
                continue
            options = [_text(_cell(row, col)) for col in mode_cols]
            options = [item for item in options if item]
            raw = {
                headers.get(col) or f'扩展列{col}': _cell(row, col)
                for col in range(1, ws.max_column + 1)
                if _text(_cell(row, col))
            }
            records.append({
                'row_index': row_index,
                'client_short': client_short,
                'company_display_name': _text(_cell(row, company_col)),
                'default_pay_location': _text(_cell(row, pay_location_col)),
                'salary_field_profile': _text(_cell(row, salary_field_profile_col)),
                'mode_options': options,
                'external_payment_xiaoyou_enabled': _yes_option(options, '对外付款-小友'),
                'external_payment_shanshui_enabled': _yes_option(options, '对外付款-山水'),
                'external_payment_jiwu_enabled': _yes_option(options, '对外付款-极物'),
                'yiyoupin_branch_enabled': _yes_option(options, '易优聘分公司'),
                'consultant_branch_enabled': _yes_option(options, '顾问分公司'),
                'data_status': _text(_cell(row, data_status_col)),
                'raw': raw,
            })
        return records
    finally:
        wb.close()


class URClientCooperationService:
    def __init__(self, db: URDB | None = None):
        self.db = db or URDB()
        self.master = URMasterDataService(self.db)

    def import_from_file(
        self,
        source_file: str | Path = DEFAULT_COOPERATION_FILE,
        version_name: str | None = None,
        activate: bool = True,
        master_version_id: int | None = None,
    ) -> dict[str, Any]:
        source_file = Path(source_file)
        if not source_file.exists():
            raise ValueError(f'客户合作模式文件不存在：{source_file}')
        records = _read_cooperation_file(source_file)
        if not records:
            raise ValueError('客户合作模式没有可导入的客户行')
        if not version_name:
            version_name = f"ur-client-cooperation-{datetime.now().strftime('%Y%m%d%H%M%S')}"

        with self.db.connect() as conn:
            if activate:
                conn.execute("UPDATE ur_client_cooperation_versions SET status = 'inactive'")
            cur = conn.execute("""
                INSERT INTO ur_client_cooperation_versions (version_name, source_file, status)
                VALUES (?, ?, ?)
            """, (
                version_name,
                str(source_file),
                'active' if activate else 'inactive',
            ))
            version_id = cur.lastrowid
            for r in records:
                conn.execute("""
                    INSERT INTO ur_client_cooperation_modes (
                        version_id, row_index, client_short, company_display_name,
                        default_pay_location, salary_field_profile, mode_options,
                        external_payment_xiaoyou_enabled,
                        external_payment_shanshui_enabled,
                        external_payment_jiwu_enabled,
                        yiyoupin_branch_enabled, consultant_branch_enabled,
                        data_status, raw_json
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    version_id,
                    r['row_index'],
                    r['client_short'],
                    r['company_display_name'],
                    r['default_pay_location'],
                    r['salary_field_profile'],
                    dumps(r['mode_options']),
                    r['external_payment_xiaoyou_enabled'],
                    r['external_payment_shanshui_enabled'],
                    r['external_payment_jiwu_enabled'],
                    r['yiyoupin_branch_enabled'],
                    r['consultant_branch_enabled'],
                    r['data_status'],
                    dumps(r['raw']),
                ))

        validation = self.validate_version(version_id, persist=True, master_version_id=master_version_id)
        return {
            'version_id': version_id,
            'version_name': version_name,
            'mode_count': len(records),
            'validation_summary': validation['summary'],
        }

    def get_version(self, version_id: int) -> dict[str, Any] | None:
        with self.db.connect() as conn:
            return row_to_dict(conn.execute(
                "SELECT * FROM ur_client_cooperation_versions WHERE id = ?",
                (version_id,),
            ).fetchone())

    def active_version(self) -> dict[str, Any] | None:
        with self.db.connect() as conn:
            return row_to_dict(conn.execute("""
                SELECT * FROM ur_client_cooperation_versions
                WHERE status = 'active'
                ORDER BY id DESC
                LIMIT 1
            """).fetchone())

    def list_versions(self) -> list[dict[str, Any]]:
        with self.db.connect() as conn:
            return rows_to_dicts(conn.execute("""
                SELECT v.*,
                       COUNT(i.id) AS issue_count,
                       COALESCE(SUM(CASE WHEN i.severity = 'error' THEN 1 ELSE 0 END), 0) AS error_count,
                       COALESCE(SUM(CASE WHEN i.severity = 'warning' THEN 1 ELSE 0 END), 0) AS warning_count,
                       COALESCE(m.mode_count, 0) AS mode_count
                FROM ur_client_cooperation_versions v
                LEFT JOIN ur_client_cooperation_issues i ON i.version_id = v.id
                LEFT JOIN (
                    SELECT version_id, COUNT(*) AS mode_count
                    FROM ur_client_cooperation_modes
                    GROUP BY version_id
                ) m ON m.version_id = v.id
                GROUP BY v.id
                ORDER BY v.id DESC
            """).fetchall())

    def activate_version(self, version_id: int, master_version_id: int | None = None) -> dict[str, Any]:
        version = self.get_version(version_id)
        if not version:
            raise ValueError('客户合作模式版本不存在')
        validation = self.validate_version(version_id, persist=True, master_version_id=master_version_id)
        with self.db.connect() as conn:
            conn.execute("UPDATE ur_client_cooperation_versions SET status = 'inactive'")
            conn.execute(
                "UPDATE ur_client_cooperation_versions SET status = 'active' WHERE id = ?",
                (version_id,),
            )
        return {
            'version': self.get_version(version_id),
            'validation_summary': validation['summary'],
        }

    def list_modes(self, version_id: int | None = None) -> list[dict[str, Any]]:
        if version_id is None:
            active = self.active_version()
            version_id = active['id'] if active else None
        if version_id is None:
            return []
        with self.db.connect() as conn:
            modes = rows_to_dicts(conn.execute("""
                SELECT * FROM ur_client_cooperation_modes
                WHERE version_id = ?
                ORDER BY row_index, id
            """, (version_id,)).fetchall())
        for mode in modes:
            mode['mode_options_list'] = loads(mode.get('mode_options'), [])
        return modes

    def resolve_for_client(self, client_short: str, client_name: str = '') -> dict[str, Any]:
        active = self.active_version()
        if not active:
            return {
                'version': None,
                'mode': None,
                'match_status': 'no_active_version',
                'message': '没有生效客户合作模式版本',
            }
        modes = self.list_modes(int(active['id']))
        client_short_norm = _norm_key(client_short)
        client_name_text = _text(client_name)

        for mode in modes:
            if client_short_norm and _norm_key(mode.get('client_short')) == client_short_norm:
                return {
                    'version': active,
                    'mode': mode,
                    'match_status': 'matched_by_client_short',
                    'message': f"按客户简称命中客户合作模式：{mode.get('client_short')}",
                }

        for mode in modes:
            mode_client = _text(mode.get('client_short'))
            if mode_client and mode_client in client_name_text:
                return {
                    'version': active,
                    'mode': mode,
                    'match_status': 'matched_by_client_name',
                    'message': f"按客户全称命中客户合作模式：{mode_client}",
                }

        return {
            'version': active,
            'mode': None,
            'match_status': 'unmatched',
            'message': f"当前客户未命中客户合作模式：{_text(client_short) or _text(client_name) or '未提供客户'}",
        }

    def validate_version(
        self,
        version_id: int,
        persist: bool = True,
        master_version_id: int | None = None,
    ) -> dict[str, Any]:
        if not self.get_version(version_id):
            raise ValueError('客户合作模式版本不存在')

        modes = self.list_modes(version_id)
        issues: list[dict[str, Any]] = []

        def add(
            severity: str,
            code: str,
            message: str,
            mode: dict[str, Any] | None = None,
            field_name: str | None = None,
        ) -> None:
            issues.append({
                'version_id': version_id,
                'mode_id': mode.get('id') if mode else None,
                'severity': severity,
                'code': code,
                'field_name': field_name,
                'message': message,
            })

        for mode in modes:
            if not _text(mode.get('client_short')):
                add('error', 'missing_client_short', f"第{mode.get('row_index')}行缺少客户简称", mode, 'client_short')
            if not _text(mode.get('company_display_name')):
                add('error', 'missing_company_display_name', f"第{mode.get('row_index')}行缺少我司名称", mode, 'company_display_name')
            if not _text(mode.get('default_pay_location')):
                add('error', 'missing_default_pay_location', f"第{mode.get('row_index')}行缺少默认发薪地", mode, 'default_pay_location')

            for option in mode.get('mode_options_list') or []:
                if not (
                    option.startswith('对外付款-')
                    or option in {'易优聘分公司', '顾问分公司'}
                ):
                    add('warning', 'unknown_mode_option', f"客户 {mode.get('client_short')} 存在未识别合作模式：{option}", mode, 'mode_options')

        by_client: dict[str, list[dict[str, Any]]] = defaultdict(list)
        for mode in modes:
            key = _norm_key(mode.get('client_short'))
            if key:
                by_client[key].append(mode)
        for group in by_client.values():
            if len(group) <= 1:
                continue
            signatures = {
                (
                    _text(item.get('company_display_name')),
                    _text(item.get('default_pay_location')),
                    _text(item.get('salary_field_profile')),
                    tuple(loads(item.get('mode_options'), [])),
                    _text(item.get('data_status')),
                )
                for item in group
            }
            ids = ','.join(str(item['id']) for item in group)
            code = 'duplicate_client_short_conflict' if len(signatures) > 1 else 'duplicate_client_short'
            severity = 'error' if len(signatures) > 1 else 'warning'
            for mode in group:
                add(severity, code, f"客户简称重复，涉及客户合作模式ID：{ids}", mode, 'client_short')

        master_version = self.master.get_version(master_version_id) if master_version_id else self.master.active_version()
        locations = self.master.list_locations(int(master_version['id'])) if master_version else []
        field_mapping_service = URFieldMappingVersionService(self.db)
        active_field_mapping = field_mapping_service.active_version()
        field_profiles = set(field_mapping_service.list_profiles(int(active_field_mapping['id']))) if active_field_mapping else set()
        if not active_field_mapping:
            if any(_text(mode.get('salary_field_profile')) for mode in modes):
                add('warning', 'no_active_field_mapping_for_validation', '没有生效字段规范版本，暂无法校验客户合作模式绑定的工资字段规范')
        else:
            for mode in modes:
                salary_field_profile = _text(mode.get('salary_field_profile'))
                if salary_field_profile and salary_field_profile not in field_profiles:
                    add(
                        'warning',
                        'salary_field_profile_not_found',
                        f"客户 {mode.get('client_short')} 绑定的工资字段规范 '{salary_field_profile}' 未在当前字段规范版本中找到",
                        mode,
                        'salary_field_profile',
                    )
        if not master_version:
            add('warning', 'no_active_master_for_validation', '没有生效主数据版本，暂无法校验默认发薪地和专用账户')
        elif not locations:
            add('warning', 'empty_master_for_validation', '当前主数据版本没有发薪地记录，暂无法校验默认发薪地和专用账户')
        else:
            for mode in modes:
                default_pay_location = _text(mode.get('default_pay_location'))
                if not default_pay_location:
                    continue
                candidates = self._match_master_locations(locations, default_pay_location)
                if not candidates:
                    add(
                        'error',
                        'default_pay_location_not_in_master',
                        f"客户 {mode.get('client_short')} 默认发薪地 '{default_pay_location}' 未在当前主数据中找到",
                        mode,
                        'default_pay_location',
                    )
                    continue

                keyword = self._special_keyword_for_mode(mode)
                if keyword and not self._has_special_account(candidates, keyword):
                    add(
                        'error',
                        'dedicated_account_not_found',
                        f"客户 {mode.get('client_short')} 指向专用账户关键词 '{keyword}'，但默认发薪地 '{default_pay_location}' 下未找到对应账户",
                        mode,
                        'default_pay_location',
                    )

        summary = {
            'mode_count': len(modes),
            'issue_count': len(issues),
            'error_count': sum(1 for i in issues if i['severity'] == 'error'),
            'warning_count': sum(1 for i in issues if i['severity'] == 'warning'),
        }

        if persist:
            with self.db.connect() as conn:
                conn.execute(
                    "DELETE FROM ur_client_cooperation_issues WHERE version_id = ?",
                    (version_id,),
                )
                for issue in issues:
                    conn.execute("""
                        INSERT INTO ur_client_cooperation_issues (
                            version_id, mode_id, severity, code, field_name, message
                        ) VALUES (?, ?, ?, ?, ?, ?)
                    """, (
                        issue['version_id'],
                        issue['mode_id'],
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
                SELECT i.*, m.client_short, m.company_display_name, m.default_pay_location,
                       m.salary_field_profile
                FROM ur_client_cooperation_issues i
                LEFT JOIN ur_client_cooperation_modes m ON i.mode_id = m.id
                WHERE i.version_id = ?
                ORDER BY
                    CASE i.severity WHEN 'error' THEN 0 ELSE 1 END,
                    i.id
            """, (version_id,)).fetchall())

    def _match_master_locations(self, locations: list[dict[str, Any]], name: str) -> list[dict[str, Any]]:
        target_keys = {_norm_key(item) for item in _location_variants(name)}
        matches: dict[int, dict[str, Any]] = {}
        for loc in locations:
            aliases = [
                loc.get('location_full_name'),
                loc.get('location_short_name'),
                loc.get('company_name'),
            ]
            raw = loads(loc.get('raw_json'), {}) or {}
            short_base = _base_short_name(loc.get('location_short_name'))
            raw_short_base = _base_short_name(raw.get('发薪地简称'))
            aliases.extend([
                raw.get('发薪地全称'),
                raw.get('发薪地简称'),
                raw.get('公司名称'),
            ])
            if short_base:
                aliases.append(short_base)
            if raw_short_base:
                aliases.append(raw_short_base)
            for alias in aliases:
                if any(_norm_key(item) in target_keys for item in _location_variants(alias)):
                    matches[int(loc['id'])] = loc
                    break
        return list(matches.values())

    def _special_keyword_for_mode(self, mode: dict[str, Any]) -> str:
        haystack = f"{_text(mode.get('client_short'))} {_text(mode.get('company_display_name'))}"
        for keyword in SPECIAL_ACCOUNT_KEYWORDS:
            if keyword in haystack:
                return keyword
        return ''

    def _has_special_account(self, locations: list[dict[str, Any]], keyword: str) -> bool:
        for loc in locations:
            haystack = ' '.join([
                _text(loc.get('account_type')),
                _text(loc.get('applicability')),
                _text(loc.get('company_name')),
                _text(loc.get('location_full_name')),
                _text(loc.get('location_short_name')),
            ])
            if keyword in haystack:
                return True
        return False

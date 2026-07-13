"""UR 批次上传解析与入库。"""
from __future__ import annotations

import os
import re
import shutil
import uuid
from collections import defaultdict
from pathlib import Path
from typing import Any

from .adapters import salary_template_adapter
from .salary_field_mapping import SalaryFieldMappingService
from .tax import compute_monthly_tax
from .ur_client_cooperation import URClientCooperationService
from .ur_db import URDB, dumps, loads, row_to_dict, rows_to_dicts
from .ur_master_data import URMasterDataService
from .ur_rules import (
    FIELD_MAPPING_BLOCKING_ISSUE_CODES,
    FIELD_MAPPING_REQUIRED_FIELDS,
    OUTPUT_BLOCKING_ISSUE_CODES,
    SPECIAL_ACCOUNT_KEYWORDS,
)

UPLOAD_DIR = Path(__file__).parent.parent / 'uploads'
UPLOAD_DIR.mkdir(parents=True, exist_ok=True)
AMOUNT_TOLERANCE = 0.01


def _n(v) -> float | None:
    if v is None or v == '':
        return None
    try:
        return float(str(v).replace(',', '').strip())
    except (TypeError, ValueError):
        return None


def _text(v) -> str:
    if v is None:
        return ''
    return str(v).replace('\u3000', ' ').strip()


def _field_mapping_issue(
    *,
    severity: str,
    code: str,
    message: str,
    profile_name: str = '',
    row_index: int | None = None,
    standard_field: str = '',
    source_field: str = '',
) -> dict[str, Any]:
    return {
        'severity': severity,
        'code': code,
        'profile_name': profile_name,
        'row_index': row_index,
        'standard_field': standard_field,
        'source_field': source_field,
        'message': message,
        'blocking': severity == 'error' and code in FIELD_MAPPING_BLOCKING_ISSUE_CODES,
        'rule_source': 'field_mapping',
    }


def build_field_mapping_issues(
    field_profile_info: dict[str, Any] | None,
    field_mapping_details: list[dict[str, Any]] | None,
) -> list[dict[str, Any]]:
    info = field_profile_info or {}
    details = field_mapping_details or []
    profile_name = _text(info.get('selected')) or _text(info.get('requested'))
    issues: list[dict[str, Any]] = []

    if _text(info.get('requested')) and not info.get('matched') and _text(info.get('source')) != 'fallback':
        issues.append(_field_mapping_issue(
            severity='warning',
            code='field_profile_not_found',
            profile_name=_text(info.get('requested')),
            source_field=_text(info.get('requested')),
            message=f"工资字段规范 [{info.get('requested')}] 未在当前字段规范版本中找到，已使用系统字段别名兜底",
        ))

    for detail in details:
        standard = _text(detail.get('standard_field'))
        configured = _text(detail.get('configured_source_header'))
        resolved = _text(detail.get('resolved_header'))
        status = _text(detail.get('status'))
        message = _text(detail.get('message'))

        if status == 'ambiguous':
            issues.append(_field_mapping_issue(
                severity='error',
                code='ambiguous_source_field',
                profile_name=profile_name,
                standard_field=standard,
                source_field=configured or resolved,
                message=message or f"字段 {standard} 对应的实际字段 '{configured or resolved}' 在工资总表中存在多个候选列，无法唯一识别",
            ))
            continue

        if status == 'fallback_alias' and configured:
            issues.append(_field_mapping_issue(
                severity='warning',
                code='configured_source_field_missing',
                profile_name=profile_name,
                standard_field=standard,
                source_field=configured,
                message=f"字段规范 {profile_name} 配置的 {standard}->{configured} 未在工资总表表头找到，已用默认别名命中 {resolved or '-'}",
            ))

        if status == 'missing':
            if standard in FIELD_MAPPING_REQUIRED_FIELDS:
                issues.append(_field_mapping_issue(
                    severity='error',
                    code='missing_required_field_mapping',
                    profile_name=profile_name,
                    standard_field=standard,
                    source_field=configured,
                    message=f"工资总表缺少必填字段 {standard}，字段规范配置为 {configured or '-'}，且未能通过默认别名识别",
                ))
            elif configured:
                issues.append(_field_mapping_issue(
                    severity='warning',
                    code='configured_source_field_missing',
                    profile_name=profile_name,
                    standard_field=standard,
                    source_field=configured,
                    message=f"字段规范 {profile_name} 配置的 {standard}->{configured} 未在工资总表表头找到",
                ))

        if status not in {'missing', 'ambiguous'} and standard and resolved:
            if ('重大医疗' in standard and '公积金' in resolved) or ('公积金' in standard and '重大医疗' in resolved):
                detail['status'] = 'suspicious'
                detail['message'] = f"当前上传实际命中可疑映射：{standard}->{resolved}"
                issues.append(_field_mapping_issue(
                    severity='warning',
                    code='suspicious_field_mapping',
                    profile_name=profile_name,
                    standard_field=standard,
                    source_field=resolved,
                    message=f"工资字段规范 {profile_name} 当前上传实际命中可疑映射：{standard}->{resolved}",
                ))

    return issues


def _base_short_name(value: Any) -> str:
    text = _text(value)
    if '-' in text:
        return text.split('-', 1)[0].strip()
    return ''


def _build_location_index(locations: list[dict[str, Any]]) -> dict[str, list[dict[str, Any]]]:
    index: dict[str, list[dict[str, Any]]] = {}

    def variants(value) -> list[tuple[str, str]]:
        text = _text(value)
        if not text:
            return []
        out = [(text, 'exact_alias')]
        no_month = re.sub(r'^\d{1,2}月', '', text).strip()
        if no_month and no_month != text:
            out.append((no_month, 'month_prefix_stripped'))
        for item, _source in list(out):
            if item.endswith('落地发薪'):
                out.append((item[:-4], 'suffix_stripped'))
            else:
                out.append((f'{item}落地发薪', 'suffix_added'))
        seen: set[str] = set()
        deduped = []
        for key, source in out:
            if key and key not in seen:
                seen.add(key)
                deduped.append((key, source))
        return deduped

    for loc in locations:
        short_base = _base_short_name(loc.get('location_short_name'))
        aliases = [
            (loc.get('location_full_name'), 'location_full_name'),
            (loc.get('location_short_name'), 'location_short_name'),
            (loc.get('company_name'), 'company_name'),
        ]
        if short_base:
            aliases.append((short_base, 'location_short_base'))
        raw = loc.get('raw_json')
        if raw:
            try:
                import json
                raw_data = json.loads(raw)
                raw_short_base = _base_short_name(raw_data.get('发薪地简称'))
                aliases.extend([
                    (raw_data.get('发薪地全称'), 'raw_location_full_name'),
                    (raw_data.get('发薪地简称'), 'raw_location_short_name'),
                    (raw_data.get('公司名称'), 'raw_company_name'),
                ])
                if raw_short_base:
                    aliases.append((raw_short_base, 'raw_location_short_base'))
            except Exception:
                pass
        for alias, source in aliases:
            for key, variant_source in variants(alias):
                index.setdefault(key, []).append({
                    'location': loc,
                    'source': source if variant_source == 'exact_alias' else variant_source,
                    'value': key,
                })
    return index


def _lookup_location(
    index: dict[str, list[dict[str, Any]]],
    raw_name: str,
    cooperation_mode: dict[str, Any] | None = None,
    client_short: str = '',
    client_name: str = '',
    cooperation_match_status: str = '',
) -> dict[str, Any]:
    name = _text(raw_name)
    if not name:
        return {'status': 'missing', 'location': None, 'source': '', 'value': ''}
    candidates = [name]
    no_month = re.sub(r'^\d{1,2}月', '', name).strip()
    if no_month and no_month not in candidates:
        candidates.append(no_month)
    for item in list(candidates):
        if item.endswith('落地发薪'):
            candidates.append(item[:-4])
        else:
            candidates.append(f'{item}落地发薪')
    seen: set[str] = set()
    for key in candidates:
        if key in seen:
            continue
        seen.add(key)
        matches = index.get(key) or []
        if not matches:
            continue
        by_location: dict[int, dict[str, Any]] = {}
        for match in matches:
            loc = match['location']
            by_location.setdefault(int(loc['id']), match)
        deduped = list(by_location.values())
        exact_short_matches = [
            match for match in deduped
            if match.get('source') in {'location_short_name', 'raw_location_short_name'}
            and _text(match.get('value')) == key
        ]
        keyword = _special_keyword_for_context(client_short, client_name, cooperation_mode)
        if len(exact_short_matches) == 1:
            exact = exact_short_matches[0]
            exact_keyword = _special_keyword_for_location(exact['location'])
            dedicated_for_keyword = [
                match for match in deduped
                if keyword and _match_has_keyword(match, keyword)
            ]
            if not (
                keyword
                and not exact_keyword
                and dedicated_for_keyword
            ):
                return _select_location(
                    [exact],
                    default_source=exact['source'],
                    default_value=exact['value'],
                    cooperation_mode=cooperation_mode,
                    client_short=client_short,
                    client_name=client_name,
                    cooperation_match_status=cooperation_match_status,
                )
        return _select_location(
            deduped,
            default_source=deduped[0]['source'],
            default_value=deduped[0]['value'],
            cooperation_mode=cooperation_mode,
            client_short=client_short,
            client_name=client_name,
            cooperation_match_status=cooperation_match_status,
        )
    return {'status': 'unmatched', 'location': None, 'source': '', 'value': name}


def _location_haystack(loc: dict[str, Any]) -> str:
    return ' '.join([
        _text(loc.get('account_type')),
        _text(loc.get('applicability')),
        _text(loc.get('company_name')),
        _text(loc.get('location_full_name')),
        _text(loc.get('location_short_name')),
    ])


def _is_dedicated_account(loc: dict[str, Any]) -> bool:
    haystack = _location_haystack(loc)
    return (
        '共管户' in haystack
        or '专用' in haystack
        or any(keyword in haystack for keyword in SPECIAL_ACCOUNT_KEYWORDS)
    )


def _special_keyword_for_location(loc: dict[str, Any]) -> str:
    haystack = _location_haystack(loc)
    for keyword in SPECIAL_ACCOUNT_KEYWORDS:
        if keyword in haystack:
            return keyword
    return ''


def _is_general_account(loc: dict[str, Any]) -> bool:
    account_type = _text(loc.get('account_type'))
    applicability = _text(loc.get('applicability'))
    return (
        not _is_dedicated_account(loc)
        and ('全客户适用' in applicability or applicability in {'适用', ''})
        and (account_type in {'基本户', '一般户'} or account_type.startswith('基本户') or account_type.startswith('一般户'))
    )


def _special_keyword_for_context(
    client_short: str,
    client_name: str,
    cooperation_mode: dict[str, Any] | None,
) -> str:
    mode = cooperation_mode or {}
    haystack = ' '.join([
        _text(client_short),
        _text(client_name),
        _text(mode.get('client_short')),
        _text(mode.get('company_display_name')),
    ])
    for keyword in SPECIAL_ACCOUNT_KEYWORDS:
        if keyword in haystack:
            return keyword
    return ''


def _match_has_keyword(match: dict[str, Any], keyword: str) -> bool:
    return keyword in _location_haystack(match['location'])


def _selection_result(
    status: str,
    matches: list[dict[str, Any]],
    source: str,
    value: str,
    location: dict[str, Any] | None = None,
    selection_rule: str = '',
    message: str = '',
    candidate_count: int | None = None,
) -> dict[str, Any]:
    selected = location or (matches[0]['location'] if len(matches) == 1 else None)
    selected_match = next((m for m in matches if selected and int(m['location']['id']) == int(selected['id'])), None)
    return {
        'status': status,
        'location': selected,
        'source': (selected_match or {}).get('source') or source,
        'value': (selected_match or {}).get('value') or value,
        'candidate_count': candidate_count if candidate_count is not None else len(matches),
        'selection_rule': selection_rule,
        'message': message,
    }


def _select_location(
    matches: list[dict[str, Any]],
    default_source: str,
    default_value: str,
    cooperation_mode: dict[str, Any] | None = None,
    client_short: str = '',
    client_name: str = '',
    cooperation_match_status: str = '',
) -> dict[str, Any]:
    total_candidate_count = len(matches)
    keyword = _special_keyword_for_context(client_short, client_name, cooperation_mode)
    if len(matches) == 1:
        loc_keyword = _special_keyword_for_location(matches[0]['location'])
        if loc_keyword and loc_keyword != keyword:
            return _selection_result(
                'dedicated_account_client_mismatch',
                matches,
                default_source,
                default_value,
                selection_rule=f'special_account_mismatch:{loc_keyword}',
                message=f"发薪地指向 '{loc_keyword}' 专用账户，但当前客户未匹配该专用账户",
            )
        return _selection_result('matched', matches, default_source, default_value, selection_rule='unique')

    if cooperation_match_status == 'unmatched':
        return _selection_result(
            'ambiguous_pay_location',
            matches,
            default_source,
            default_value,
            selection_rule='requires_client_cooperation',
            message='发薪地存在多个账户，但当前客户未命中客户合作模式，不能自动选择账户',
        )

    if keyword:
        dedicated = [m for m in matches if _match_has_keyword(m, keyword)]
        if not dedicated:
            return _selection_result(
                'dedicated_account_missing',
                matches,
                default_source,
                default_value,
                selection_rule=f'special_account:{keyword}',
                message=f"客户指向专用账户关键词 '{keyword}'，但候选账户中没有对应账户",
            )
        if len(dedicated) == 1:
            source = dedicated[0].get('source') or default_source
            mapped = source in {'location_short_base', 'raw_location_short_base'}
            return _selection_result(
                'matched',
                dedicated,
                default_source,
                default_value,
                selection_rule=f'special_account:{keyword}',
                message=(
                    f"按客户合作模式专用账户映射 '{keyword}' 命中账户"
                    if mapped else f"按客户专用账户关键词 '{keyword}' 命中账户"
                ),
                candidate_count=total_candidate_count,
            )
        return _selection_result(
            'ambiguous_dedicated_account',
            dedicated,
            default_source,
            default_value,
            selection_rule=f'special_account:{keyword}',
            message=f"客户专用账户关键词 '{keyword}' 命中多个账户，需人工确认",
            candidate_count=total_candidate_count,
        )

    filtered = matches
    rule = ''
    for next_rule, predicate in (
        ('general_applicability', lambda loc: '全客户适用' in _text(loc.get('applicability'))),
        ('non_dedicated_account', lambda loc: not _is_dedicated_account(loc)),
        ('general_account', _is_general_account),
    ):
        next_filtered = [m for m in filtered if predicate(m['location'])]
        if next_filtered:
            filtered = next_filtered
            rule = next_rule
        if len(filtered) == 1:
            return _selection_result(
                'matched',
                filtered,
                default_source,
                default_value,
                selection_rule=rule,
                message='按普通账户优先规则命中账户',
                candidate_count=total_candidate_count,
            )

    return _selection_result(
        'ambiguous_pay_location',
        filtered,
        default_source,
        default_value,
        selection_rule=rule or 'unfiltered',
        message='发薪地存在多个账户，按账户性质和适用性仍无法唯一确定',
        candidate_count=total_candidate_count,
    )


def _service_fee_for(loc: dict[str, Any] | None, default_fee: float = 0.0) -> tuple[float, str]:
    if loc and loc.get('service_fee_per_head') is not None:
        return float(loc.get('service_fee_per_head') or 0), 'master_data'
    return default_fee, 'default_rule'


def _normalize_year_month(value: str) -> str:
    text = _text(value)
    match = re.search(r'(20\d{2})\D{0,3}([01]?\d)', text)
    if match:
        month = int(match.group(2))
        if 1 <= month <= 12:
            return f"{int(match.group(1)):04d}{month:02d}"
    compact = re.sub(r'\D+', '', text)
    if len(compact) >= 6:
        year = int(compact[:4])
        month = int(compact[4:6])
        if 1 <= month <= 12:
            return f"{year:04d}{month:02d}"
    raise ValueError('系统计算模式要求客户信息中提供可识别的服务周期，例如 202605 或 2026-05')


def _prev_year_month(year_month: str) -> str:
    year = int(year_month[:4])
    month = int(year_month[4:])
    if month == 1:
        return f"{year - 1:04d}12"
    return f"{year:04d}{month - 1:02d}"


def _client_key(batch) -> str:
    return _text(batch['client_name']) or _text(batch['client_short']) or 'UR'


class URBatchProcessor:
    def __init__(self, db: URDB | None = None):
        self.db = db or URDB()
        self.master = URMasterDataService(self.db)
        self.cooperation = URClientCooperationService(self.db)

    def save_upload(self, upload_file, original_filename: str) -> str:
        ext = os.path.splitext(original_filename or '')[1].lower()
        if ext not in ('.xlsx', '.xls'):
            raise ValueError('仅支持 .xlsx/.xls 格式')
        save_name = f"ur_{uuid.uuid4().hex[:8]}{ext}"
        save_path = UPLOAD_DIR / save_name
        with open(save_path, 'wb') as f:
            shutil.copyfileobj(upload_file, f)
        return str(save_path)

    def list_batches(self, limit: int = 20) -> list[dict[str, Any]]:
        with self.db.connect() as conn:
            return rows_to_dicts(conn.execute("""
                SELECT b.*,
                       COALESCE(rs.row_count, 0) AS row_count,
                       COALESCE(rs.error_count, 0) AS error_count,
                       COALESCE(rs.needs_calculation_count, 0) AS needs_calculation_count,
                       COALESCE(rs.total_tax, 0) AS total_tax,
                       COALESCE(rs.total_real_pay, 0) AS total_real_pay,
                       COALESCE(os.output_count, 0) AS output_count,
                       os.latest_output_filename
                FROM ur_batches b
                LEFT JOIN (
                    SELECT batch_id,
                           COUNT(*) AS row_count,
                           SUM(CASE WHEN row_status = 'error' THEN 1 ELSE 0 END) AS error_count,
                           SUM(CASE WHEN row_status = 'needs_calculation' THEN 1 ELSE 0 END) AS needs_calculation_count,
                           SUM(COALESCE(tax, 0)) AS total_tax,
                           SUM(COALESCE(real_pay, 0)) AS total_real_pay
                    FROM ur_payroll_rows
                    GROUP BY batch_id
                ) rs ON rs.batch_id = b.id
                LEFT JOIN (
                    SELECT batch_id,
                           COUNT(*) AS output_count,
                           MAX(filename) AS latest_output_filename
                    FROM ur_output_files
                    GROUP BY batch_id
                ) os ON os.batch_id = b.id
                ORDER BY b.id DESC
                LIMIT ?
            """, (limit,)).fetchall())

    def create_batch_from_file(
        self,
        file_path: str,
        original_filename: str,
        calculation_mode: str = 'passthrough',
        master_version_id: int | None = None,
        field_profile: str | None = None,
        source_batch_id: int | None = None,
        reparse_mode: str | None = None,
    ) -> dict[str, Any]:
        if calculation_mode not in ('passthrough', 'system_calculate'):
            raise ValueError('calculation_mode 仅支持 passthrough/system_calculate')

        if master_version_id is None:
            active = self.master.active_version()
            if not active:
                raise ValueError('没有可用的 UR 主数据版本，请先导入主数据')
            master_version_id = int(active['id'])
        elif not self.master.get_version(master_version_id):
            raise ValueError(f'主数据版本不存在：{master_version_id}')

        initial_client_info = salary_template_adapter.read_client_info(file_path)
        client_short = _text(initial_client_info.get('客户简称'))
        client_name = _text(initial_client_info.get('客户全称'))
        cooperation_match = self.cooperation.resolve_for_client(client_short, client_name)
        cooperation_version = cooperation_match.get('version') or {}
        cooperation_mode = cooperation_match.get('mode') or {}
        cooperation_version_id = cooperation_version.get('id')
        cooperation_mode_id = cooperation_mode.get('id')
        cooperation_match_status = cooperation_match.get('match_status') or ''
        cooperation_match_message = cooperation_match.get('message') or ''
        cooperation_field_profile = _text(cooperation_mode.get('salary_field_profile')) if cooperation_mode else ''

        parsed = salary_template_adapter.read(
            file_path,
            field_profile=field_profile,
            cooperation_field_profile=cooperation_field_profile,
            field_mapping_service=SalaryFieldMappingService(db=self.db),
        )
        ci = parsed.get('client_info') or {}
        salaries = parsed.get('salaries') or []
        specials = parsed.get('specials') or []
        field_profile_info = parsed.get('field_profile') or {}
        field_mapping_details = parsed.get('field_mapping_details') or []
        field_mapping_issues = build_field_mapping_issues(field_profile_info, field_mapping_details)
        adapter_warnings = parsed.get('warnings') or []
        locations = self.master.list_locations(master_version_id)
        loc_index = _build_location_index(locations)

        if not salaries:
            raise ValueError('工资总表没有可解析的有效工资行')

        client_short = _text(ci.get('客户简称')) or client_short
        client_name = _text(ci.get('客户全称')) or client_name

        with self.db.connect() as conn:
            cur = conn.execute("""
                INSERT INTO ur_batches (
                    client_short, client_name, service_period, calculation_mode,
                    master_version_id, cooperation_version_id, cooperation_mode_id,
                    cooperation_match_status, cooperation_match_message,
                    field_mapping_version_id, field_profile_name,
                    field_profile_source, field_profile_matched,
                    field_mapping_detail_json, source_batch_id, reparse_mode,
                    source_filename, status
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, 'parsed')
            """, (
                client_short,
                client_name,
                _text(ci.get('服务周期')),
                calculation_mode,
                master_version_id,
                cooperation_version_id,
                cooperation_mode_id,
                cooperation_match_status,
                cooperation_match_message,
                field_profile_info.get('version_id'),
                _text(field_profile_info.get('selected')),
                _text(field_profile_info.get('source')),
                1 if field_profile_info.get('matched') else 0,
                dumps(field_mapping_details),
                source_batch_id,
                _text(reparse_mode),
                original_filename,
            ))
            batch_id = cur.lastrowid
            conn.execute("""
                INSERT INTO ur_batch_files (batch_id, original_filename, saved_path)
                VALUES (?, ?, ?)
            """, (batch_id, original_filename, file_path))

            issue_count = 0
            error_count = 0
            warning_count = 0
            ok_count = 0
            calc_missing_count = 0
            needs_calculation_count = 0

            for issue in field_mapping_issues:
                issue_count += 1
                if issue['severity'] == 'error':
                    error_count += 1
                elif issue['severity'] == 'warning':
                    warning_count += 1
                conn.execute("""
                    INSERT INTO ur_validation_issues (batch_id, row_id, severity, code, message)
                    VALUES (?, NULL, ?, ?, ?)
                """, (
                    batch_id,
                    issue['severity'],
                    issue['code'],
                    issue['message'],
                ))

            if cooperation_match_status == 'unmatched':
                issue_count += 1
                warning_count += 1
                conn.execute("""
                    INSERT INTO ur_validation_issues (batch_id, row_id, severity, code, message)
                    VALUES (?, NULL, 'warning', 'cooperation_mode_unmatched', ?)
                """, (batch_id, cooperation_match_message))

            rows_by_id_number: dict[str, int] = {}
            rows_by_name: dict[str, list[int]] = defaultdict(list)
            for idx, sal in enumerate(salaries, start=1):
                name = _text(sal.get('姓名'))
                id_number = _text(sal.get('身份证号'))
                pay_location_raw = _text(sal.get('发薪地'))
                pay_location_input_source = _text(sal.get('发薪地_来源'))
                if pay_location_raw and not pay_location_input_source:
                    pay_location_input_source = 'salary_row'

                cooperation_default_location = _text(cooperation_mode.get('default_pay_location'))
                if cooperation_default_location and (not pay_location_raw or pay_location_input_source == 'file_default'):
                    pay_location_raw = cooperation_default_location
                    pay_location_input_source = 'client_cooperation'
                    sal = dict(sal)
                    sal['发薪地'] = pay_location_raw
                    sal['发薪地_来源'] = pay_location_input_source
                elif not pay_location_raw and _text(ci.get('默认发薪地')):
                    pay_location_raw = _text(ci.get('默认发薪地'))
                    pay_location_input_source = 'file_default'
                    sal = dict(sal)
                    sal['发薪地'] = pay_location_raw
                    sal['发薪地_来源'] = pay_location_input_source

                loc_match = _lookup_location(
                    loc_index,
                    pay_location_raw,
                    cooperation_mode=cooperation_mode,
                    client_short=client_short,
                    client_name=client_name,
                    cooperation_match_status=cooperation_match_status,
                )
                loc = loc_match['location']
                taxable = _n(sal.get('本月计税工资'))
                tax = _n(sal.get('个税'))
                real_pay = _n(sal.get('实发合计'))
                tax_source = 'excel' if tax is not None else ''
                real_source = 'excel' if real_pay is not None else ''
                status = 'ok'

                issues: list[tuple[str, str, str]] = []
                if not name:
                    issues.append(('error', 'missing_name', f'第{idx}行缺少姓名'))
                if not id_number:
                    issues.append(('error', 'missing_id_number', f'第{idx}行 [{name}] 缺少身份证号'))
                if taxable is None:
                    issues.append(('error', 'missing_taxable_salary', f'第{idx}行 [{name}] 缺少月计税工资'))
                if loc_match['status'] == 'missing':
                    issues.append(('error', 'missing_pay_location', f'第{idx}行 [{name}] 缺少发薪地'))
                elif loc_match['status'] == 'ambiguous_pay_location':
                    issues.append(('error', 'ambiguous_pay_location', f"第{idx}行 [{name}] 发薪地 '{pay_location_raw}' 存在多个候选账户，无法唯一确定"))
                elif loc_match['status'] == 'dedicated_account_missing':
                    issues.append(('error', 'dedicated_account_missing', f"第{idx}行 [{name}] 发薪地 '{pay_location_raw}' 未找到客户专用账户"))
                elif loc_match['status'] == 'ambiguous_dedicated_account':
                    issues.append(('error', 'ambiguous_dedicated_account', f"第{idx}行 [{name}] 发薪地 '{pay_location_raw}' 命中多个客户专用账户"))
                elif loc_match['status'] == 'dedicated_account_client_mismatch':
                    issues.append(('error', 'dedicated_account_client_mismatch', f"第{idx}行 [{name}] 发薪地 '{pay_location_raw}' 指向专用账户，但当前客户不匹配"))
                elif loc is None:
                    issues.append(('error', 'unknown_pay_location', f"第{idx}行 [{name}] 发薪地 '{pay_location_raw}' 未匹配主数据"))
                elif pay_location_input_source == 'client_cooperation':
                    issues.append(('warning', 'pay_location_defaulted_from_cooperation', f"第{idx}行 [{name}] 发薪地由客户合作模式补齐为 '{pay_location_raw}'"))
                elif pay_location_input_source == 'file_default':
                    issues.append(('warning', 'pay_location_defaulted_from_file', f"第{idx}行 [{name}] 发薪地由上传文件默认值补齐为 '{pay_location_raw}'"))

                if (
                    loc is not None
                    and int(loc_match.get('candidate_count') or 0) > 1
                    and loc_match.get('selection_rule') in {'general_applicability', 'non_dedicated_account', 'general_account'}
                ):
                    issues.append(('warning', 'pay_location_resolved_by_general_account', f"第{idx}行 [{name}] 发薪地 '{pay_location_raw}' 存在多个候选账户，已按普通账户优先规则选择"))

                if taxable is not None:
                    if tax is None and real_pay is not None:
                        tax = round(taxable - real_pay, 2)
                        tax_source = 'derived_from_real_pay'
                        calc_missing_count += 1
                        issues.append(('warning', 'tax_derived', f'第{idx}行 [{name}] 个税缺失，已按月计税工资-实发补算'))
                    elif real_pay is None and tax is not None:
                        real_pay = round(taxable - tax, 2)
                        real_source = 'derived_from_tax'
                        calc_missing_count += 1
                        issues.append(('warning', 'real_pay_derived', f'第{idx}行 [{name}] 实发缺失，已按月计税工资-个税补算'))
                    elif tax is None and real_pay is None:
                        if calculation_mode == 'passthrough':
                            status = 'needs_calculation'
                            issues.append(('warning', 'needs_system_calculation', f'第{idx}行 [{name}] 个税和实发均缺失，需要系统计算'))
                        else:
                            status = 'needs_calculation'

                if any(sev == 'error' for sev, _, _ in issues):
                    status = 'error'
                fee_per_head, fee_source = _service_fee_for(loc)
                input_service_fee_present = 1 if sal.get('_服务费字段存在') else 0
                input_service_fee = _n(sal.get('服务费')) if input_service_fee_present else None

                cur_row = conn.execute("""
                    INSERT INTO ur_payroll_rows (
                        batch_id, row_index, name, id_number, pay_location_raw,
                        pay_location_id, taxable_salary, tax, real_pay,
                        tax_source, real_pay_source, service_fee,
                        service_fee_source, input_service_fee,
                        input_service_fee_present, pay_location_match_status,
                        pay_location_match_source, pay_location_match_value,
                        pay_location_input_source, pay_location_match_message,
                        pay_location_candidate_count, row_status, raw_json
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    batch_id, idx, name, id_number, pay_location_raw,
                    loc.get('id') if loc else None,
                    taxable or 0, tax, real_pay,
                    tax_source, real_source,
                    fee_per_head, fee_source,
                    input_service_fee or 0,
                    input_service_fee_present,
                    loc_match['status'], loc_match.get('source') or '', loc_match.get('value') or '',
                    pay_location_input_source,
                    loc_match.get('message') or '',
                    int(loc_match.get('candidate_count') or 0),
                    status, dumps(sal),
                ))
                row_id = cur_row.lastrowid
                if id_number:
                    rows_by_id_number.setdefault(id_number, row_id)
                if name:
                    rows_by_name[name].append(row_id)
                if status == 'ok':
                    ok_count += 1
                elif status == 'needs_calculation':
                    needs_calculation_count += 1
                for severity, code, msg in issues:
                    issue_count += 1
                    if severity == 'error':
                        error_count += 1
                    else:
                        warning_count += 1
                    conn.execute("""
                        INSERT INTO ur_validation_issues (batch_id, row_id, severity, code, message)
                        VALUES (?, ?, ?, ?, ?)
                    """, (batch_id, row_id, severity, code, msg))

            for idx, sp in enumerate(specials, start=1):
                sp_name = _text(sp.get('姓名'))
                sp_id = _text(sp.get('身份证'))
                matched_row_id = None
                match_status = 'unmatched'
                child_education = _n(sp.get('子女教育')) or 0
                elder_support = _n(sp.get('赡养老人')) or 0
                housing_loan_interest = _n(sp.get('住房贷款利息')) or 0
                housing_rent = _n(sp.get('住房租金')) or 0
                continuing_education = _n(sp.get('继续教育')) or 0
                infant_care = _n(sp.get('婴幼儿')) or 0
                cumulative_deduction = _n(sp.get('累积扣除'))
                if cumulative_deduction is None or cumulative_deduction == 0:
                    cumulative_deduction = (
                        child_education + elder_support + housing_loan_interest
                        + housing_rent + continuing_education + infant_care
                    )
                if sp_id and sp_id in rows_by_id_number:
                    matched_row_id = rows_by_id_number[sp_id]
                    match_status = 'matched_by_id_number'
                elif sp_name and sp_name in rows_by_name:
                    candidates = rows_by_name[sp_name]
                    if len(candidates) == 1:
                        matched_row_id = candidates[0]
                        match_status = 'matched_by_name'
                    else:
                        match_status = 'ambiguous_name'
                conn.execute("""
                    INSERT INTO ur_special_deductions (
                        batch_id, row_index, name, id_number, child_education,
                        elder_support, housing_loan_interest, housing_rent,
                        continuing_education, infant_care, cumulative_deduction,
                        matched_row_id, match_status, raw_json
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    batch_id, idx, sp_name, sp_id,
                    child_education, elder_support, housing_loan_interest,
                    housing_rent, continuing_education, infant_care,
                    cumulative_deduction,
                    matched_row_id, match_status, dumps(sp),
                ))

            for warning in adapter_warnings:
                issue_count += 1
                warning_count += 1
                conn.execute("""
                    INSERT INTO ur_validation_issues (batch_id, row_id, severity, code, message)
                    VALUES (?, NULL, 'warning', 'adapter_warning', ?)
                """, (batch_id, str(warning)))

            batch_status = 'parsed'
            if error_count:
                batch_status = 'parsed_with_errors'
            elif needs_calculation_count:
                batch_status = 'needs_calculation'
            conn.execute(
                "UPDATE ur_batches SET status = ? WHERE id = ?",
                (batch_status, batch_id),
            )

            return {
                'batch_id': batch_id,
                'client_info': {
                    '客户简称': _text(ci.get('客户简称')),
                    '客户全称': _text(ci.get('客户全称')),
                    '服务周期': _text(ci.get('服务周期')),
                },
                'calculation_mode': calculation_mode,
                'master_version_id': master_version_id,
                'cooperation_version_id': cooperation_version_id,
                'cooperation_mode_id': cooperation_mode_id,
                'cooperation_match_status': cooperation_match_status,
                'cooperation_match_message': cooperation_match_message,
                'field_profile': field_profile_info,
                'row_count': len(salaries),
                'ok_count': ok_count,
                'error_count': error_count,
                'warning_count': warning_count,
                'issue_count': issue_count,
                'derived_count': calc_missing_count,
                'needs_calculation_count': needs_calculation_count,
                'special_count': len(specials),
                'adapter_warning_count': len(adapter_warnings),
                'field_mapping_issue_count': len(field_mapping_issues),
                'status': batch_status,
            }

    def reparse_batch(self, batch_id: int, field_profile: str | None = None) -> dict[str, Any]:
        with self.db.connect() as conn:
            batch = row_to_dict(conn.execute(
                "SELECT * FROM ur_batches WHERE id = ?",
                (batch_id,),
            ).fetchone())
            if not batch:
                raise ValueError('批次不存在')
            source_file = row_to_dict(conn.execute("""
                SELECT * FROM ur_batch_files
                WHERE batch_id = ? AND file_role = 'payroll_input'
                ORDER BY id
                LIMIT 1
            """, (batch_id,)).fetchone())
        if not source_file:
            raise ValueError('当前批次没有可重新解析的上传文件')
        saved_path = _text(source_file.get('saved_path'))
        if not saved_path or not Path(saved_path).exists():
            raise ValueError(f'原上传文件不存在，无法重新解析：{saved_path or "-"}')

        active_master = self.master.active_version()
        if not active_master:
            raise ValueError('没有可用的 UR 主数据版本，请先导入主数据')

        manual_profile = _text(field_profile)
        if not manual_profile and _text(batch.get('field_profile_source')) == 'frontend':
            manual_profile = _text(batch.get('field_profile_name'))
        reparse_mode = 'manual_field_profile' if manual_profile else 'current_active_rules'

        created = self.create_batch_from_file(
            saved_path,
            _text(source_file.get('original_filename')) or _text(batch.get('source_filename')) or Path(saved_path).name,
            calculation_mode=_text(batch.get('calculation_mode')) or 'passthrough',
            master_version_id=int(active_master['id']),
            field_profile=manual_profile or None,
            source_batch_id=batch_id,
            reparse_mode=reparse_mode,
        )
        created['source_batch_id'] = batch_id
        created['reparse_mode'] = reparse_mode
        return created

    def preview(self, batch_id: int) -> dict[str, Any]:
        with self.db.connect() as conn:
            batch = conn.execute("SELECT * FROM ur_batches WHERE id = ?", (batch_id,)).fetchone()
            if not batch:
                raise ValueError('批次不存在')
            files = rows_to_dicts(conn.execute("""
                SELECT * FROM ur_batch_files
                WHERE batch_id = ?
                ORDER BY id
            """, (batch_id,)).fetchall())
            rows = rows_to_dicts(conn.execute("""
                SELECT r.*, l.source_kind, l.company_name, l.bank_name, l.bank_account,
                       l.account_type, l.applicability,
                       l.location_short_name, l.location_full_name, l.pay_mode
                FROM ur_payroll_rows r
                LEFT JOIN ur_pay_locations l ON r.pay_location_id = l.id
                WHERE r.batch_id = ?
                ORDER BY r.row_index
            """, (batch_id,)).fetchall())
            issues = rows_to_dicts(conn.execute("""
                SELECT * FROM ur_validation_issues
                WHERE batch_id = ?
                ORDER BY id
            """, (batch_id,)).fetchall())
            specials = rows_to_dicts(conn.execute("""
                SELECT * FROM ur_special_deductions
                WHERE batch_id = ?
                ORDER BY row_index
            """, (batch_id,)).fetchall())
            cooperation_mode = row_to_dict(conn.execute("""
                SELECT * FROM ur_client_cooperation_modes
                WHERE id = ?
            """, (batch['cooperation_mode_id'],)).fetchone()) if batch['cooperation_mode_id'] else None
            tax_results = rows_to_dicts(conn.execute("""
                SELECT * FROM ur_tax_results
                WHERE batch_id = ?
                ORDER BY row_index
            """, (batch_id,)).fetchall())

        match_summary: dict[str, int] = {}
        input_source_summary: dict[str, int] = {}
        candidate_account_rows = 0
        for row in rows:
            key = row.get('pay_location_match_status') or 'unknown'
            match_summary[key] = match_summary.get(key, 0) + 1
            source_key = row.get('pay_location_input_source') or 'unknown'
            input_source_summary[source_key] = input_source_summary.get(source_key, 0) + 1
            if int(row.get('pay_location_candidate_count') or 0) > 1:
                candidate_account_rows += 1
        blocking_issues = [
            issue for issue in issues
            if issue['severity'] == 'error' and issue['code'] in OUTPUT_BLOCKING_ISSUE_CODES
        ]
        general_account_warning_count = sum(
            1 for issue in issues if issue['code'] == 'pay_location_resolved_by_general_account'
        )
        defaulted_from_cooperation_count = sum(
            1 for issue in issues if issue['code'] == 'pay_location_defaulted_from_cooperation'
        )
        defaulted_from_file_count = sum(
            1 for issue in issues if issue['code'] == 'pay_location_defaulted_from_file'
        )
        dedicated_account_rows = sum(
            1 for row in rows
            if any(keyword in ' '.join([
                _text(row.get('account_type')),
                _text(row.get('applicability')),
            ]) for keyword in ('柴门', '极物', '海世轩', '巴奴'))
        )
        issue_summary = {
            'error_count': sum(1 for i in issues if i['severity'] == 'error'),
            'warning_count': sum(1 for i in issues if i['severity'] == 'warning'),
        }
        special_summary: dict[str, int] = {}
        for item in specials:
            key = item.get('match_status') or 'unknown'
            special_summary[key] = special_summary.get(key, 0) + 1
        tax_result_summary: dict[str, int] = {}
        for item in tax_results:
            key = item.get('result_status') or 'unknown'
            tax_result_summary[key] = tax_result_summary.get(key, 0) + 1
        field_mapping_details = loads(batch['field_mapping_detail_json'], []) or []
        field_profile_info = {
            'requested': batch['field_profile_name'],
            'selected': batch['field_profile_name'],
            'source': batch['field_profile_source'],
            'matched': bool(batch['field_profile_matched']),
            'version_id': batch['field_mapping_version_id'],
        }
        field_mapping_issues = build_field_mapping_issues(field_profile_info, field_mapping_details)
        field_mapping_issue_summary = {
            'issue_count': len(field_mapping_issues),
            'error_count': sum(1 for i in field_mapping_issues if i['severity'] == 'error'),
            'warning_count': sum(1 for i in field_mapping_issues if i['severity'] == 'warning'),
            'info_count': sum(1 for i in field_mapping_issues if i['severity'] == 'info'),
            'blocking_error_count': sum(1 for i in field_mapping_issues if i.get('blocking')),
        }
        field_mapping_blocking_issues = [
            issue for issue in field_mapping_issues
            if issue.get('blocking')
        ]
        blocking_issue_keys = {
            (issue.get('code'), issue.get('message'))
            for issue in blocking_issues
        }
        for issue in field_mapping_blocking_issues:
            blocking_issue_keys.add((issue.get('code'), issue.get('message')))
        blocking_issue_codes = {code for code, _message in blocking_issue_keys if code}
        field_mapping_missing_count = sum(1 for item in field_mapping_details if item.get('status') == 'missing')
        field_mapping_alias_count = sum(1 for item in field_mapping_details if item.get('resolution_source') == 'alias')
        field_mapping_profile_count = sum(1 for item in field_mapping_details if item.get('resolution_source') == 'profile')
        salary_actual_fields: list[str] = []
        if files:
            saved_path = _text(files[0].get('saved_path'))
            if saved_path and Path(saved_path).exists():
                try:
                    salary_actual_fields = salary_template_adapter.read_salary_headers(saved_path)
                except Exception:
                    salary_actual_fields = []
        field_mapping_expected_fields = [
            {
                'standard_field': _text(item.get('standard_field')),
                'source_field': _text(item.get('configured_source_header')),
            }
            for item in field_mapping_details
            if _text(item.get('standard_field'))
        ]

        return {
            'batch': dict(batch),
            'cooperation_mode': cooperation_mode,
            'files': files,
            'summary': {
                'row_count': len(rows),
                'ok_count': sum(1 for r in rows if r['row_status'] == 'ok'),
                'error_count': sum(1 for r in rows if r['row_status'] == 'error'),
                'needs_calculation_count': sum(1 for r in rows if r['row_status'] == 'needs_calculation'),
                'issue_error_count': issue_summary['error_count'],
                'issue_warning_count': issue_summary['warning_count'],
                'special_count': len(specials),
                'total_taxable': round(sum(float(r['taxable_salary'] or 0) for r in rows), 2),
                'total_tax': round(sum(float(r['tax'] or 0) for r in rows), 2),
                'total_real_pay': round(sum(float(r['real_pay'] or 0) for r in rows), 2),
                'pay_location_match_summary': match_summary,
                'pay_location_input_source_summary': input_source_summary,
                'special_match_summary': special_summary,
                'tax_result_summary': tax_result_summary,
                'candidate_account_rows': candidate_account_rows,
                'general_account_resolution_count': general_account_warning_count,
                'defaulted_from_cooperation_count': defaulted_from_cooperation_count,
                'defaulted_from_file_count': defaulted_from_file_count,
                'dedicated_account_rows': dedicated_account_rows,
                'generation_blocked': bool(blocking_issues or field_mapping_blocking_issues),
                'blocking_issue_count': len(blocking_issue_keys),
                'blocking_issue_codes': sorted(blocking_issue_codes),
                'cooperation_match_status': batch['cooperation_match_status'],
                'cooperation_match_message': batch['cooperation_match_message'],
                'cooperation_version_id': batch['cooperation_version_id'],
                'cooperation_mode_id': batch['cooperation_mode_id'],
                'cooperation_client_short': cooperation_mode.get('client_short') if cooperation_mode else None,
                'cooperation_display_name': cooperation_mode.get('company_display_name') if cooperation_mode else None,
                'field_mapping_version_id': batch['field_mapping_version_id'],
                'field_profile_name': batch['field_profile_name'],
                'field_profile_source': batch['field_profile_source'],
                'field_profile_matched': bool(batch['field_profile_matched']),
                'field_mapping_detail_count': len(field_mapping_details),
                'field_mapping_missing_count': field_mapping_missing_count,
                'field_mapping_alias_count': field_mapping_alias_count,
                'field_mapping_profile_count': field_mapping_profile_count,
                'field_mapping_issue_count': field_mapping_issue_summary['issue_count'],
                'field_mapping_error_count': field_mapping_issue_summary['error_count'],
                'field_mapping_warning_count': field_mapping_issue_summary['warning_count'],
                'field_mapping_blocking_error_count': field_mapping_issue_summary['blocking_error_count'],
            },
            'rows_preview': rows[:50],
            'specials_preview': specials[:50],
            'tax_results_preview': tax_results[:50],
            'field_mapping_details': field_mapping_details,
            'field_mapping_issues': field_mapping_issues,
            'field_mapping_summary': field_mapping_issue_summary,
            'salary_actual_fields': salary_actual_fields,
            'field_mapping_expected_fields': field_mapping_expected_fields,
            'issues': issues,
        }

    def get_batch(self, batch_id: int) -> dict[str, Any]:
        return self.preview(batch_id)

    def calculate_batch(self, batch_id: int) -> dict[str, Any]:
        with self.db.connect() as conn:
            batch = conn.execute("SELECT * FROM ur_batches WHERE id = ?", (batch_id,)).fetchone()
            if not batch:
                raise ValueError('批次不存在')
            calculation_mode = batch['calculation_mode']
            year_month = _normalize_year_month(batch['service_period'])
            client_key = _client_key(batch)

            rows = rows_to_dicts(conn.execute("""
                SELECT * FROM ur_payroll_rows
                WHERE batch_id = ?
                ORDER BY row_index
            """, (batch_id,)).fetchall())
            specials = rows_to_dicts(conn.execute("""
                SELECT * FROM ur_special_deductions
                WHERE batch_id = ?
            """, (batch_id,)).fetchall())
            special_by_row_id = {
                item['matched_row_id']: float(item['cumulative_deduction'] or 0)
                for item in specials
                if item.get('matched_row_id')
            }
            conn.execute("DELETE FROM ur_tax_results WHERE batch_id = ?", (batch_id,))
            conn.execute("DELETE FROM ur_tax_cumulative_states WHERE batch_id = ?", (batch_id,))

            ok_count = 0
            error_count = 0
            warning_count = 0
            total_taxable = 0.0
            total_tax = 0.0
            total_real_pay = 0.0

            for row in rows:
                status = 'ok'
                issue_code = ''
                issue_message = ''
                taxable = float(row['taxable_salary'] or 0)
                tax = row['tax']
                real_pay = row['real_pay']
                expected_real = None
                expected_tax = None
                difference = 0.0
                month_num = None
                prev_cum_taxable = 0.0
                cum_taxable = 0.0
                cum_basic_ded = 0.0
                monthly_special_ded = special_by_row_id.get(row['id'], 0.0)
                prev_cum_special_ded = 0.0
                cum_special_ded = 0.0
                cum_taxable_income = 0.0
                applicable_rate = 0.0
                quick_deduction = 0.0
                cum_tax_due = 0.0
                prev_cum_paid = 0.0
                cum_paid_after = 0.0
                negative_tax_reason = ''
                history_status = ''

                if row['row_status'] == 'error':
                    status = 'error'
                    issue_code = 'row_validation_error'
                    issue_message = '工资行存在基础校验错误，不能进入透传计算结果'
                elif calculation_mode == 'passthrough':
                    if row['row_status'] == 'needs_calculation':
                        status = 'error'
                        issue_code = 'passthrough_requires_tax_or_real_pay'
                        issue_message = '透传模式要求个税或实发至少有一项可用于补算，不能混入系统计税'
                    elif tax is None or real_pay is None:
                        status = 'error'
                        issue_code = 'missing_passthrough_result'
                        issue_message = '透传模式缺少个税或实发结果'
                    else:
                        tax = float(tax)
                        real_pay = float(real_pay)
                        expected_real = round(taxable - tax, 2)
                        expected_tax = round(taxable - real_pay, 2)
                        difference = round(taxable - tax - real_pay, 2)
                elif calculation_mode == 'system_calculate':
                    if not _text(row.get('id_number')):
                        status = 'error'
                        issue_code = 'missing_history_key'
                        issue_message = '系统计算模式要求身份证号作为历史累计键'
                    else:
                        prev_state = conn.execute("""
                            SELECT * FROM ur_tax_cumulative_states
                            WHERE client_key = ? AND id_number = ? AND year_month = ?
                        """, (client_key, row['id_number'], _prev_year_month(year_month))).fetchone()
                        if prev_state:
                            prev_state = dict(prev_state)
                            month_num = int(prev_state['month_num'] or 0) + 1
                            prev_cum_taxable = float(prev_state['cum_taxable'] or 0)
                            prev_cum_paid = float(prev_state['cum_paid'] or 0)
                            prev_cum_special_ded = float(prev_state['cum_special_ded'] or 0)
                            prev_monthly_special_ded = float(prev_state['monthly_special_ded'] or 0)
                            history_status = 'continued'
                        else:
                            month_num = 1
                            prev_monthly_special_ded = 0.0
                            history_status = 'new_or_missing_history'

                        tax_calc = compute_monthly_tax(
                            taxable=taxable,
                            month_num=month_num,
                            prev_cum_taxable=prev_cum_taxable,
                            prev_cum_paid=prev_cum_paid,
                            monthly_special_ded=monthly_special_ded,
                            prev_cum_special_ded=prev_cum_special_ded,
                            prev_monthly_special_ded=prev_monthly_special_ded,
                        )
                        tax = float(tax_calc['system_tax'])
                        real_pay = round(taxable - tax, 2)
                        expected_real = real_pay
                        expected_tax = tax
                        difference = 0.0
                        tax_source = 'system_calculate'
                        real_pay_source = 'system_calculate'
                        cum_taxable = float(tax_calc['cum_taxable'])
                        cum_basic_ded = float(tax_calc['cum_basic_ded'])
                        cum_special_ded = float(tax_calc['cum_special_ded'])
                        cum_taxable_income = float(tax_calc['cum_taxable_income'])
                        applicable_rate = float(tax_calc['rate'])
                        quick_deduction = float(tax_calc['quick_ded'])
                        cum_tax_due = float(tax_calc['cum_tax_due'])
                        negative_tax_reason = tax_calc.get('negative_tax_reason') or ''
                        cum_paid_after = round(prev_cum_paid + tax, 2)
                        conn.execute("""
                            UPDATE ur_payroll_rows
                            SET tax = ?, real_pay = ?, tax_source = ?, real_pay_source = ?,
                                row_status = CASE WHEN row_status = 'needs_calculation' THEN 'ok' ELSE row_status END
                            WHERE id = ?
                        """, (tax, real_pay, tax_source, real_pay_source, row['id']))
                        row['tax_source'] = tax_source
                        row['real_pay_source'] = real_pay_source

                        conn.execute("""
                            INSERT OR REPLACE INTO ur_tax_cumulative_states (
                                batch_id, payroll_row_id, client_key, year_month, name, id_number,
                                taxable_salary, month_num, monthly_special_ded,
                                cum_taxable, cum_basic_ded, cum_special_ded,
                                cum_taxable_income, cum_tax_due, cum_paid,
                                system_tax, real_pay
                            ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                        """, (
                            batch_id, row['id'], client_key, year_month, row['name'], row['id_number'],
                            taxable, month_num, monthly_special_ded,
                            cum_taxable, cum_basic_ded, cum_special_ded,
                            cum_taxable_income, cum_tax_due, cum_paid_after,
                            tax, real_pay,
                        ))
                else:
                    status = 'error'
                    issue_code = 'unsupported_calculation_mode'
                    issue_message = f'不支持的批次模式：{calculation_mode}'

                if status == 'ok':
                    ok_count += 1
                    total_taxable += taxable
                    total_tax += float(tax or 0)
                    total_real_pay += float(real_pay or 0)
                elif status == 'warning':
                    warning_count += 1
                else:
                    error_count += 1

                conn.execute("""
                    INSERT INTO ur_tax_results (
                        batch_id, payroll_row_id, row_index, calculation_mode,
                        taxable_salary, tax, real_pay, tax_source, real_pay_source,
                        expected_real_pay, expected_tax, difference,
                        month_num, prev_cum_taxable, cum_taxable, cum_basic_ded,
                        monthly_special_ded, prev_cum_special_ded, cum_special_ded,
                        cum_taxable_income, applicable_rate, quick_deduction,
                        cum_tax_due, prev_cum_paid, cum_paid_after,
                        negative_tax_reason, history_status,
                        result_status, issue_code, issue_message
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    batch_id, row['id'], row['row_index'], calculation_mode,
                    taxable, tax, real_pay, row['tax_source'], row['real_pay_source'],
                    expected_real, expected_tax, difference,
                    month_num, prev_cum_taxable, cum_taxable, cum_basic_ded,
                    monthly_special_ded, prev_cum_special_ded, cum_special_ded,
                    cum_taxable_income, applicable_rate, quick_deduction,
                    cum_tax_due, prev_cum_paid, cum_paid_after,
                    negative_tax_reason, history_status,
                    status, issue_code, issue_message,
                ))

            batch_status = 'calculated' if error_count == 0 else 'calculated_with_errors'
            conn.execute(
                "UPDATE ur_batches SET status = ? WHERE id = ?",
                (batch_status, batch_id),
            )

        return {
            'batch_id': batch_id,
            'calculation_mode': calculation_mode,
            'status': batch_status,
            'row_count': len(rows),
            'ok_count': ok_count,
            'error_count': error_count,
            'warning_count': warning_count,
            'total_taxable': round(total_taxable, 2),
            'total_tax': round(total_tax, 2),
            'total_real_pay': round(total_real_pay, 2),
        }

    def tax_results(self, batch_id: int) -> dict[str, Any]:
        with self.db.connect() as conn:
            batch = conn.execute("SELECT * FROM ur_batches WHERE id = ?", (batch_id,)).fetchone()
            if not batch:
                raise ValueError('批次不存在')
            rows = rows_to_dicts(conn.execute("""
                SELECT tr.*, pr.name, pr.id_number, pr.pay_location_raw,
                       l.location_short_name, l.location_full_name, l.pay_mode
                FROM ur_tax_results tr
                JOIN ur_payroll_rows pr ON tr.payroll_row_id = pr.id
                LEFT JOIN ur_pay_locations l ON pr.pay_location_id = l.id
                WHERE tr.batch_id = ?
                ORDER BY tr.row_index
            """, (batch_id,)).fetchall())

        return {
            'batch': dict(batch),
            'summary': {
                'row_count': len(rows),
                'ok_count': sum(1 for r in rows if r['result_status'] == 'ok'),
                'error_count': sum(1 for r in rows if r['result_status'] == 'error'),
                'warning_count': sum(1 for r in rows if r['result_status'] == 'warning'),
                'total_taxable': round(sum(float(r['taxable_salary'] or 0) for r in rows if r['result_status'] == 'ok'), 2),
                'total_tax': round(sum(float(r['tax'] or 0) for r in rows if r['result_status'] == 'ok'), 2),
                'total_real_pay': round(sum(float(r['real_pay'] or 0) for r in rows if r['result_status'] == 'ok'), 2),
            },
            'results': rows,
        }

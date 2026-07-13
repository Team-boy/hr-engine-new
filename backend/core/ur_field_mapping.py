"""UR 工资字段规范版本导入、校验与查询。"""
from __future__ import annotations

import re
from collections import defaultdict
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .salary_field_mapping import DEFAULT_MAPPING_FILE, STANDARD_BY_NORMALIZED, _clean_text, norm_header
from .ur_db import URDB, dumps, loads, row_to_dict, rows_to_dicts


REQUIRED_MAPPING_FIELDS = ('姓名', '身份证号', '本月计税工资', '发薪地')


def _norm_key(value: Any) -> str:
    return re.sub(r'\s+', '', _clean_text(value)).lower()


def _read_field_mapping_file(path: Path) -> list[dict[str, Any]]:
    if not path.exists():
        raise ValueError(f'字段规范文件不存在：{path}')

    wb = load_workbook(path, read_only=True, data_only=True)
    try:
        ws = wb[wb.sheetnames[0]]
        rows = list(ws.iter_rows(values_only=True))
    finally:
        wb.close()

    if not rows:
        raise ValueError('字段规范文件为空')

    standard_headers = list(rows[0])
    records: list[dict[str, Any]] = []
    for row_index, row in enumerate(rows[1:], start=2):
        if not row or not any(_clean_text(value) for value in row):
            continue
        profile_name = _clean_text(row[0] if len(row) else '')
        if not profile_name:
            continue

        mappings: list[dict[str, Any]] = []
        raw = {
            _clean_text(standard_headers[idx]) or f'列{idx + 1}': row[idx]
            for idx in range(min(len(standard_headers), len(row)))
            if _clean_text(row[idx])
        }
        for idx in range(1, min(len(standard_headers), len(row))):
            standard_header = _clean_text(standard_headers[idx])
            source_header = _clean_text(row[idx])
            if not source_header:
                continue
            standard_field = STANDARD_BY_NORMALIZED.get(norm_header(standard_header))
            if not standard_field:
                continue
            mappings.append({
                'standard_field': standard_field,
                'standard_header': standard_header,
                'source_field': source_header,
                'source_header': source_header,
                'column_index': idx + 1,
            })
        records.append({
            'row_index': row_index,
            'profile_name': profile_name,
            'mappings': mappings,
            'raw': raw,
        })
    if not records:
        raise ValueError('字段规范文件没有可导入的范本行')
    return records


class URFieldMappingVersionService:
    def __init__(self, db: URDB | None = None, default_file: str | Path | None = None):
        self.db = db or URDB()
        self.default_file = Path(default_file) if default_file else DEFAULT_MAPPING_FILE

    def import_from_file(
        self,
        source_file: str | Path | None = None,
        version_name: str | None = None,
        activate: bool = True,
    ) -> dict[str, Any]:
        source_file = Path(source_file) if source_file else self.default_file
        records = _read_field_mapping_file(source_file)
        if not version_name:
            version_name = f"ur-field-mapping-{datetime.now().strftime('%Y%m%d%H%M%S')}"

        with self.db.connect() as conn:
            if activate:
                conn.execute("UPDATE ur_field_mapping_versions SET status = 'inactive'")
            cur = conn.execute("""
                INSERT INTO ur_field_mapping_versions (version_name, source_file, status)
                VALUES (?, ?, ?)
            """, (
                version_name,
                str(source_file),
                'active' if activate else 'inactive',
            ))
            version_id = cur.lastrowid
            mapping_count = 0
            for record in records:
                profile_cur = conn.execute("""
                    INSERT INTO ur_field_mapping_profiles (
                        version_id, row_index, profile_name, mapping_count, raw_json
                    ) VALUES (?, ?, ?, ?, ?)
                """, (
                    version_id,
                    record['row_index'],
                    record['profile_name'],
                    len(record['mappings']),
                    dumps(record['raw']),
                ))
                profile_id = profile_cur.lastrowid
                for mapping in record['mappings']:
                    mapping_count += 1
                    conn.execute("""
                        INSERT INTO ur_field_mappings (
                            version_id, profile_id, standard_field, standard_header,
                            source_field, source_header, column_index
                        ) VALUES (?, ?, ?, ?, ?, ?, ?)
                    """, (
                        version_id,
                        profile_id,
                        mapping['standard_field'],
                        mapping['standard_header'],
                        mapping['source_field'],
                        mapping['source_header'],
                        mapping['column_index'],
                    ))

        validation = self.validate_version(version_id, persist=True)
        return {
            'version_id': version_id,
            'version_name': version_name,
            'profile_count': len(records),
            'mapping_count': mapping_count,
            'validation_summary': validation['summary'],
        }

    def get_version(self, version_id: int) -> dict[str, Any] | None:
        with self.db.connect() as conn:
            return row_to_dict(conn.execute(
                "SELECT * FROM ur_field_mapping_versions WHERE id = ?",
                (version_id,),
            ).fetchone())

    def active_version(self) -> dict[str, Any] | None:
        with self.db.connect() as conn:
            return row_to_dict(conn.execute("""
                SELECT * FROM ur_field_mapping_versions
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
                       COALESCE(p.profile_count, 0) AS profile_count,
                       COALESCE(m.mapping_count, 0) AS mapping_count
                FROM ur_field_mapping_versions v
                LEFT JOIN ur_field_mapping_issues i ON i.version_id = v.id
                LEFT JOIN (
                    SELECT version_id, COUNT(*) AS profile_count
                    FROM ur_field_mapping_profiles
                    GROUP BY version_id
                ) p ON p.version_id = v.id
                LEFT JOIN (
                    SELECT version_id, COUNT(*) AS mapping_count
                    FROM ur_field_mappings
                    GROUP BY version_id
                ) m ON m.version_id = v.id
                GROUP BY v.id
                ORDER BY v.id DESC
            """).fetchall())

    def activate_version(self, version_id: int) -> dict[str, Any]:
        if not self.get_version(version_id):
            raise ValueError('字段规范版本不存在')
        validation = self.validate_version(version_id, persist=True)
        with self.db.connect() as conn:
            conn.execute("UPDATE ur_field_mapping_versions SET status = 'inactive'")
            conn.execute(
                "UPDATE ur_field_mapping_versions SET status = 'active' WHERE id = ?",
                (version_id,),
            )
        return {
            'version': self.get_version(version_id),
            'validation_summary': validation['summary'],
        }

    def list_profiles(self, version_id: int | None = None) -> list[str]:
        version_id = self._resolve_version_id(version_id)
        if version_id is None:
            return []
        with self.db.connect() as conn:
            rows = conn.execute("""
                SELECT profile_name
                FROM ur_field_mapping_profiles
                WHERE version_id = ?
                ORDER BY row_index, id
            """, (version_id,)).fetchall()
        seen: set[str] = set()
        profiles: list[str] = []
        for row in rows:
            profile = row['profile_name']
            if profile not in seen:
                seen.add(profile)
                profiles.append(profile)
        return profiles

    def get_mapping(self, profile_name: str, version_id: int | None = None) -> dict[str, str]:
        version_id = self._resolve_version_id(version_id)
        profile_name = _clean_text(profile_name)
        if version_id is None or not profile_name:
            return {}
        with self.db.connect() as conn:
            profile = row_to_dict(conn.execute("""
                SELECT * FROM ur_field_mapping_profiles
                WHERE version_id = ? AND profile_name = ?
                ORDER BY row_index, id
                LIMIT 1
            """, (version_id, profile_name)).fetchone())
            if not profile:
                return {}
            rows = rows_to_dicts(conn.execute("""
                SELECT standard_field, source_field
                FROM ur_field_mappings
                WHERE profile_id = ?
                ORDER BY column_index, id
            """, (profile['id'],)).fetchall())
        mapping: dict[str, str] = {}
        for row in rows:
            mapping[row['standard_field']] = row['source_field']
        return mapping

    def validate_version(self, version_id: int, persist: bool = True) -> dict[str, Any]:
        if not self.get_version(version_id):
            raise ValueError('字段规范版本不存在')
        profiles = self._list_profile_rows(version_id)
        issues: list[dict[str, Any]] = []

        def add(
            severity: str,
            code: str,
            message: str,
            profile: dict[str, Any] | None = None,
            field_name: str | None = None,
        ) -> None:
            issues.append({
                'version_id': version_id,
                'profile_id': profile.get('id') if profile else None,
                'severity': severity,
                'code': code,
                'field_name': field_name,
                'message': message,
            })

        by_profile: dict[str, list[dict[str, Any]]] = defaultdict(list)
        for profile in profiles:
            key = _norm_key(profile.get('profile_name'))
            if key:
                by_profile[key].append(profile)
        for group in by_profile.values():
            if len(group) <= 1:
                continue
            ids = ','.join(str(item['id']) for item in group)
            for profile in group:
                add(
                    'error',
                    'duplicate_profile_name',
                    f"字段规范范本名称重复，涉及 Profile ID：{ids}",
                    profile,
                    'profile_name',
                )

        for profile in profiles:
            mappings = self._list_mapping_rows(int(profile['id']))
            by_standard: dict[str, list[dict[str, Any]]] = defaultdict(list)
            by_source: dict[str, list[dict[str, Any]]] = defaultdict(list)
            for mapping in mappings:
                by_standard[mapping['standard_field']].append(mapping)
                by_source[norm_header(mapping['source_field'])].append(mapping)

            for standard, group in by_standard.items():
                if len(group) > 1:
                    add(
                        'warning',
                        'duplicate_standard_field',
                        f"字段规范 {profile['profile_name']} 标准字段重复映射：{standard}",
                        profile,
                        standard,
                    )
            for source_key, group in by_source.items():
                if source_key and len(group) > 1:
                    fields = '、'.join(item['standard_field'] for item in group)
                    add(
                        'warning',
                        'duplicate_source_field',
                        f"字段规范 {profile['profile_name']} 多个标准字段映射到同一实际字段：{fields}->{group[0]['source_field']}",
                        profile,
                        group[0]['source_field'],
                    )
            mapped_fields = {mapping['standard_field'] for mapping in mappings}
            for required in REQUIRED_MAPPING_FIELDS:
                if required not in mapped_fields:
                    add(
                        'warning',
                        'missing_required_mapping',
                        f"字段规范 {profile['profile_name']} 缺少关键标准字段映射：{required}",
                        profile,
                        required,
                    )

        summary = {
            'profile_count': len(profiles),
            'issue_count': len(issues),
            'error_count': sum(1 for item in issues if item['severity'] == 'error'),
            'warning_count': sum(1 for item in issues if item['severity'] == 'warning'),
        }

        if persist:
            with self.db.connect() as conn:
                conn.execute(
                    "DELETE FROM ur_field_mapping_issues WHERE version_id = ?",
                    (version_id,),
                )
                for issue in issues:
                    conn.execute("""
                        INSERT INTO ur_field_mapping_issues (
                            version_id, profile_id, severity, code, field_name, message
                        ) VALUES (?, ?, ?, ?, ?, ?)
                    """, (
                        issue['version_id'],
                        issue['profile_id'],
                        issue['severity'],
                        issue['code'],
                        issue['field_name'],
                        issue['message'],
                    ))

        return {'version_id': version_id, 'summary': summary, 'issues': issues}

    def list_validation_issues(self, version_id: int | None = None) -> list[dict[str, Any]]:
        version_id = self._resolve_version_id(version_id)
        if version_id is None:
            return []
        with self.db.connect() as conn:
            return rows_to_dicts(conn.execute("""
                SELECT i.*, p.profile_name, p.row_index
                FROM ur_field_mapping_issues i
                LEFT JOIN ur_field_mapping_profiles p ON i.profile_id = p.id
                WHERE i.version_id = ?
                ORDER BY
                    CASE i.severity WHEN 'error' THEN 0 ELSE 1 END,
                    i.id
            """, (version_id,)).fetchall())

    def profiles_as_mapping(self, version_id: int | None = None) -> dict[str, dict[str, str]]:
        version_id = self._resolve_version_id(version_id)
        if version_id is None:
            return {}
        profiles = self._list_profile_rows(version_id)
        result: dict[str, dict[str, str]] = {}
        for profile in profiles:
            name = _clean_text(profile.get('profile_name'))
            if not name or name in result:
                continue
            result[name] = self.get_mapping(name, version_id)
        return result

    def _resolve_version_id(self, version_id: int | None = None) -> int | None:
        if version_id is not None:
            return int(version_id)
        active = self.active_version()
        return int(active['id']) if active else None

    def _list_profile_rows(self, version_id: int) -> list[dict[str, Any]]:
        with self.db.connect() as conn:
            rows = rows_to_dicts(conn.execute("""
                SELECT *
                FROM ur_field_mapping_profiles
                WHERE version_id = ?
                ORDER BY row_index, id
            """, (version_id,)).fetchall())
        for row in rows:
            row['raw'] = loads(row.get('raw_json'), {})
        return rows

    def _list_mapping_rows(self, profile_id: int) -> list[dict[str, Any]]:
        with self.db.connect() as conn:
            return rows_to_dicts(conn.execute("""
                SELECT *
                FROM ur_field_mappings
                WHERE profile_id = ?
                ORDER BY column_index, id
            """, (profile_id,)).fetchall())

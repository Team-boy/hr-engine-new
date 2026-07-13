"""UR 输出模板版本登记与查询。"""
from __future__ import annotations

import hashlib
import re
from datetime import datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from .ur_template_baseline import extract_template_baseline, validate_template_baseline
from .ur_db import URDB, dumps, loads, row_to_dict, rows_to_dicts

ROOT = Path(__file__).resolve().parents[2]


def _template_file_sort_key(path: Path) -> tuple[tuple[int, ...], float, str]:
    numbers = re.findall(r'\d+(?:\.\d+)*', path.stem)
    version = tuple(int(part) for part in numbers[-1].split('.')) if numbers else ()
    try:
        mtime = path.stat().st_mtime
    except OSError:
        mtime = 0
    return version, mtime, path.name


def _latest_template_file(pattern: str, fallback_name: str) -> Path:
    matches = sorted((ROOT / 'docs').glob(pattern), key=_template_file_sort_key)
    if matches:
        return matches[-1]
    return ROOT / 'docs' / fallback_name


DEFAULT_TEMPLATE_PATTERN = '公司账单使用模板-初版*.xlsx'
DEFAULT_TEMPLATE_FALLBACK = '公司账单使用模板-初版5.26.xlsx'
DEFAULT_TEMPLATE = _latest_template_file(DEFAULT_TEMPLATE_PATTERN, DEFAULT_TEMPLATE_FALLBACK)


def default_template_path() -> Path:
    return _latest_template_file(DEFAULT_TEMPLATE_PATTERN, DEFAULT_TEMPLATE_FALLBACK)


class URTemplateVersionService:
    def __init__(self, db: URDB | None = None):
        self.db = db or URDB()

    def active_version(self) -> dict[str, Any] | None:
        with self.db.connect() as conn:
            row = conn.execute("""
                SELECT * FROM ur_template_versions
                WHERE status = 'active'
                ORDER BY id DESC
                LIMIT 1
            """).fetchone()
        return self._decode(row_to_dict(row))

    def get_version(self, version_id: int) -> dict[str, Any] | None:
        with self.db.connect() as conn:
            row = conn.execute(
                "SELECT * FROM ur_template_versions WHERE id = ?",
                (version_id,),
            ).fetchone()
        return self._decode(row_to_dict(row))

    def list_versions(self) -> list[dict[str, Any]]:
        with self.db.connect() as conn:
            rows = rows_to_dicts(conn.execute("""
                SELECT tv.*,
                       COUNT(of.id) AS output_count
                FROM ur_template_versions tv
                LEFT JOIN ur_output_files of ON of.template_version_id = tv.id
                GROUP BY tv.id
                ORDER BY tv.id DESC
            """).fetchall())
        return [self._decode(row) for row in rows]

    def register_template(
        self,
        template_path: str | Path | None = None,
        version_name: str | None = None,
        activate: bool = True,
    ) -> dict[str, Any]:
        template_path = Path(template_path) if template_path else default_template_path()
        if not template_path.exists():
            raise ValueError(f'模板文件不存在：{template_path}')
        baseline_issues = self._ensure_template_baseline(template_path)

        digest = self._sha256(template_path)
        sheet_names = self._sheet_names(template_path)
        file_size = template_path.stat().st_size
        if not version_name:
            version_name = f"ur-template-{datetime.now().strftime('%Y%m%d%H%M%S')}"

        with self.db.connect() as conn:
            existing = row_to_dict(conn.execute(
                "SELECT * FROM ur_template_versions WHERE template_sha256 = ?",
                (digest,),
            ).fetchone())
            if existing:
                version_id = existing['id']
                if activate:
                    conn.execute("UPDATE ur_template_versions SET status = 'inactive'")
                    conn.execute(
                        "UPDATE ur_template_versions SET status = 'active', template_path = ?, sheet_names = ?, file_size = ? WHERE id = ?",
                        (str(template_path), dumps(sheet_names), file_size, version_id),
                    )
                version = row_to_dict(conn.execute(
                    "SELECT * FROM ur_template_versions WHERE id = ?",
                    (version_id,),
                ).fetchone())
            else:
                if activate:
                    conn.execute("UPDATE ur_template_versions SET status = 'inactive'")
                cur = conn.execute("""
                    INSERT INTO ur_template_versions (
                        version_name, template_path, template_sha256,
                        file_size, sheet_names, status
                    ) VALUES (?, ?, ?, ?, ?, ?)
                """, (
                    version_name,
                    str(template_path),
                    digest,
                    file_size,
                    dumps(sheet_names),
                    'active' if activate else 'inactive',
                ))
                version_id = cur.lastrowid
                version = row_to_dict(conn.execute(
                    "SELECT * FROM ur_template_versions WHERE id = ?",
                    (version_id,),
                ).fetchone())

        return {
            'version': self._decode(version),
            'created': not bool(existing),
            'baseline': extract_template_baseline(template_path),
            'baseline_issues': baseline_issues,
        }

    def ensure_active_default(self) -> dict[str, Any]:
        current_template = default_template_path()
        self._ensure_template_baseline(current_template)
        active = self.active_version()
        current_hash = self._sha256(current_template)
        if active and active.get('template_sha256') == current_hash and Path(active['template_path']).exists():
            return active
        return self.register_template(current_template, activate=True)['version']

    def activate_version(self, version_id: int) -> dict[str, Any]:
        version = self.get_version(version_id)
        if not version:
            raise ValueError('模板版本不存在')
        if not Path(version['template_path']).exists():
            raise ValueError(f"模板文件不存在：{version['template_path']}")
        self._ensure_template_baseline(Path(version['template_path']))
        with self.db.connect() as conn:
            conn.execute("UPDATE ur_template_versions SET status = 'inactive'")
            conn.execute(
                "UPDATE ur_template_versions SET status = 'active' WHERE id = ?",
                (version_id,),
            )
        return self.get_version(version_id)

    def _sha256(self, path: Path) -> str:
        h = hashlib.sha256()
        with path.open('rb') as f:
            for chunk in iter(lambda: f.read(1024 * 1024), b''):
                h.update(chunk)
        return h.hexdigest()

    def _sheet_names(self, path: Path) -> list[str]:
        wb = load_workbook(path, read_only=True, data_only=True)
        try:
            return list(wb.sheetnames)
        finally:
            wb.close()

    def _ensure_template_baseline(self, template_path: Path) -> list[dict[str, Any]]:
        issues = validate_template_baseline(template_path)
        errors = [issue for issue in issues if issue.get('severity') == 'error']
        if errors:
            first = errors[0]
            where = ''
            if first.get('sheet') and first.get('cell'):
                where = f"（{first['sheet']}!{first['cell']}）"
            raise ValueError(f"输出模板不符合当前基准{where}：{first.get('message')}")
        return issues

    def _decode(self, row: dict[str, Any] | None) -> dict[str, Any] | None:
        if not row:
            return None
        row = dict(row)
        row['sheet_names'] = loads(row.get('sheet_names'), []) or []
        return row

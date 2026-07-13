"""Salary field profile mapping loaded from the latest docs/规范字段*.xlsx."""
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re
from typing import Any

from openpyxl import load_workbook

ROOT = Path(__file__).resolve().parents[2]
DEFAULT_MAPPING_FILE = ROOT / 'docs' / '规范字段6.16.xlsx'


def _clean_text(value: Any) -> str:
    if value is None:
        return ''
    text = str(value).replace('\u3000', ' ').strip()
    if text.endswith('.0') and text[:-2].isdigit():
        text = text[:-2]
    return text


def norm_header(value: Any) -> str:
    text = _clean_text(value)
    text = text.replace('（', '(').replace('）', ')')
    return re.sub(r'[\s\u3000*()（）_\-—/]+', '', text)


STANDARD_FIELD_ALIASES = {
    '姓名': ('姓名', '报税姓名', '员工姓名'),
    '身份证号': ('身份证号', '身份证号码', '报税身份证号'),
    '手机号': ('手机号', '报税手机号'),
    '应发合计': ('应发合计', '应发工资', '合计'),
    '养老_公司': ('养老公司', '养老（公司）'),
    '医疗_公司': ('医疗公司', '医疗（公司）'),
    '失业_公司': ('失业公司', '失业（公司）'),
    '生育_公司': ('生育公司', '生育（公司）'),
    '工伤_公司': ('工伤公司', '工伤（公司）'),
    '重大医疗_公司': ('重大医疗公司', '重大医疗（公司）'),
    '社保公司小计': ('社保公司小计',),
    '养老_个人': ('养老个人', '养老（个人）'),
    '医疗_个人': ('医疗个人', '医疗（个人）'),
    '失业_个人': ('失业个人', '失业（个人）'),
    '重大医疗_个人': ('重大医疗个人', '重大医疗（个人）'),
    '社保个人小计': ('社保个人小计',),
    '社保合计_公司': ('社保合计公司', '社保合计（公司）'),
    '社保合计_个人': ('社保合计个人', '社保合计（个人）'),
    '社保合计': ('社保合计',),
    '公积金_公司': ('公积金公司', '公积金（公司）'),
    '公积金_个人': ('公积金个人', '公积金（个人）'),
    '公积金合计_公司': ('公积金合计公司', '公积金合计（公司）'),
    '公积金合计_个人': ('公积金合计个人', '公积金合计（个人）'),
    '公积金合计': ('公积金合计',),
    '本月计税工资': (
        '本月计税工资',
        '本月工资税前',
        '本月税前工资-计算个税列',
        '本月税前工资计算个税列',
        '应发工资',
    ),
    '个税': ('个税', '个人所得税'),
    '实发合计': ('实发合计', '实发工资'),
    '实发1': ('实发1', '实发1员工本人', '实发工资'),
    '开户银行': ('开户银行', '实发1开户银行'),
    '开户支行': ('开户支行', '实发1开户支行信息'),
    '银行卡号': ('银行卡号', '实发1银行账号'),
    '发薪地': ('发薪地',),
    '行备注': ('行备注', '备注'),
}

STANDARD_BY_NORMALIZED: dict[str, str] = {}
for canonical, aliases in STANDARD_FIELD_ALIASES.items():
    for alias in aliases:
        STANDARD_BY_NORMALIZED.setdefault(norm_header(alias), canonical)


@dataclass(frozen=True)
class FieldProfileResolution:
    selected: str
    source: str
    matched: bool
    requested: str = ''
    version_id: int | None = None

    def as_dict(self) -> dict[str, Any]:
        return {
            'selected': self.selected,
            'source': self.source,
            'matched': self.matched,
            'requested': self.requested,
            'version_id': self.version_id,
        }


class SalaryFieldMappingService:
    def __init__(self, mapping_file: str | Path | None = None, db: Any | None = None):
        self.mapping_file = Path(mapping_file) if mapping_file else DEFAULT_MAPPING_FILE
        self.db = db
        self._prefer_db = mapping_file is None
        self._profiles: dict[str, dict[str, str]] | None = None
        self._version_id: int | None = None

    def list_profiles(self) -> list[str]:
        return list(self._load_profiles().keys())

    def get_mapping(self, profile_name: str) -> dict[str, str]:
        return dict(self._load_profiles().get(_clean_text(profile_name), {}))

    def resolve_profile(
        self,
        client_info: dict[str, Any] | None = None,
        frontend_profile: str | None = None,
        cooperation_profile: str | None = None,
    ) -> FieldProfileResolution:
        info = client_info or {}
        profiles = self._load_profiles()
        candidates = [
            (_clean_text(frontend_profile), 'frontend'),
            (_clean_text(info.get('工资字段规范')), 'client_info'),
            (_clean_text(cooperation_profile), 'client_cooperation'),
            (_clean_text(info.get('客户简称')), 'client_short'),
        ]
        for requested, source in candidates:
            if not requested or requested in {'自动识别', 'auto', 'AUTO'}:
                continue
            if requested in profiles:
                return FieldProfileResolution(requested, source, True, requested, self._version_id)
            if source in {'frontend', 'client_info', 'client_cooperation'}:
                return FieldProfileResolution(requested, source, False, requested, self._version_id)
        return FieldProfileResolution('', 'fallback', False, '', self._version_id)

    def _load_profiles(self) -> dict[str, dict[str, str]]:
        if self._profiles is not None:
            return self._profiles
        if self._prefer_db:
            db_profiles = self._load_db_profiles()
            if db_profiles:
                self._profiles = db_profiles
                return self._profiles
        if not self.mapping_file.exists():
            self._profiles = {}
            return self._profiles

        wb = load_workbook(self.mapping_file, read_only=True, data_only=True)
        try:
            ws = wb[wb.sheetnames[0]]
            rows = list(ws.iter_rows(values_only=True))
        finally:
            wb.close()
        if not rows:
            self._profiles = {}
            return self._profiles

        standard_headers = list(rows[0])
        profiles: dict[str, dict[str, str]] = {}
        for row in rows[1:]:
            if not row:
                continue
            profile = _clean_text(row[0] if len(row) else '')
            if not profile:
                continue
            mapping: dict[str, str] = {}
            for idx in range(1, min(len(standard_headers), len(row))):
                source_header = _clean_text(row[idx])
                if not source_header:
                    continue
                canonical = STANDARD_BY_NORMALIZED.get(norm_header(standard_headers[idx]))
                if canonical:
                    mapping[canonical] = source_header
            if '本月计税工资' not in mapping and '应发合计' in mapping:
                mapping['本月计税工资'] = mapping['应发合计']
            profiles[profile] = mapping
        self._profiles = profiles
        return self._profiles

    def _load_db_profiles(self) -> dict[str, dict[str, str]]:
        try:
            from .ur_field_mapping import URFieldMappingVersionService
        except ImportError:
            return {}
        service = URFieldMappingVersionService(self.db)
        active = service.active_version()
        if not active:
            return {}
        self._version_id = int(active['id'])
        return service.profiles_as_mapping(self._version_id)

from __future__ import annotations

import os
import sys

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.salary_field_mapping import DEFAULT_MAPPING_FILE, SalaryFieldMappingService  # noqa: E402


def test_salary_field_mapping_reads_profiles_from_spec_file():
    service = SalaryFieldMappingService(mapping_file=DEFAULT_MAPPING_FILE)

    profiles = service.list_profiles()
    mapping = service.get_mapping('融通司机')

    assert 'UR门店' in profiles
    assert '融通司机' in profiles
    assert '融通劳务' in profiles
    assert mapping['姓名'] == '姓名'
    assert mapping['应发合计'] == '合计'
    assert mapping['养老_个人'] == '养老个人'
    assert mapping['医疗_个人'] == '医疗个人'
    assert mapping['失业_个人'] == '失业个人'


def test_client_short_auto_match_falls_back_silently_when_profile_is_missing():
    service = SalaryFieldMappingService(mapping_file=DEFAULT_MAPPING_FILE)

    result = service.resolve_profile({'客户简称': '不存在的客户'})

    assert result.selected == ''
    assert result.source == 'fallback'
    assert result.matched is False
    assert result.requested == ''

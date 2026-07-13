"""Shared UR business rule constants.

This module intentionally contains constants only. Moving rules here must not
change existing behavior; it only centralizes names that were previously spread
across UR modules.
"""
from __future__ import annotations

TRANSFER_BRANCH_HEADER_COMPANIES = {
    '转易优聘': '上海易优聘人力资源有限公司',
    '转顾问': '睿远人力资源顾问（上海）有限公司',
}

DEFAULT_PAYMENT_NOTICE_HEADER_COMPANY = '安徽睿远人力资源服务有限公司'

DETAIL_TOTAL_SUM_FIELDS = {
    '个税',
    '实发合计',
    '实发工资',
    '实发1',
    '服务费',
    '服务费含税',
}

YIYOUPIN_CONSULTANT_TRANSFER_MODES = {'转易优聘', '转顾问'}
SELF_PAY_MODES = {'自发'}
EXTERNAL_PAY_MODES = {'外付款'}

TRANSFER_TARGET_COMPANIES = {
    '转易优聘': '上海易优聘人力资源有限公司',
    '转顾问': '睿远人力资源顾问（上海）有限公司',
}

DIRECT_TARGET_COMPANIES = {
    '易优聘': '上海易优聘人力资源有限公司',
    '顾问': '睿远人力资源顾问（上海）有限公司',
}

TOTAL_TARGET_COMPANIES = {
    **TRANSFER_TARGET_COMPANIES,
    **DIRECT_TARGET_COMPANIES,
}

OUTPUT_BLOCKING_ISSUE_CODES = {
    'missing_pay_location',
    'unknown_pay_location',
    'ambiguous_pay_location',
    'dedicated_account_missing',
    'ambiguous_dedicated_account',
    'dedicated_account_client_mismatch',
    'ambiguous_source_field',
    'missing_required_field_mapping',
}

FIELD_MAPPING_REQUIRED_FIELDS = {'姓名', '身份证号', '本月计税工资', '发薪地'}
FIELD_MAPPING_BLOCKING_ISSUE_CODES = {'ambiguous_source_field', 'missing_required_field_mapping'}

DEDICATED_ACCOUNT_KEYWORDS = ('柴门', '极物', '海世轩', '巴奴')
SPECIAL_ACCOUNT_KEYWORDS = DEDICATED_ACCOUNT_KEYWORDS

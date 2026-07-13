from __future__ import annotations

import os
import sys
import tempfile
from io import BytesIO

import pytest
from openpyxl import Workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_db import URDB  # noqa: E402
from core.ur_master_data import URMasterDataService  # noqa: E402


def _build_t2_workbook(path: str) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', 'T2客户'])
    ws.append(['客户全称', 'T2客户有限公司'])
    ws.append(['服务周期', '2026-05'])

    ws = wb.create_sheet('发薪渠道')
    ws.append([
        '发薪地', '发薪方式', '收款户名', '收款账号', '开户行',
        '打款截止', '月度服务费', '月度残保金', '备注', '别名',
    ])
    ws.append([
        '池州创铭景宏服务外包有限公司', '自发', '池州创铭景宏服务外包有限公司',
        '123456', '测试银行', '', 0, 0, '', '3月池州',
    ])
    ws.append([
        '小友落地发薪', '外付款', '北京顺新小友网络科技有限公司',
        '654321', '测试银行', '', 0, 0, '', '',
    ])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    ws.append(['张三', 'ID001', 10000, None, 9500, '3月池州'])
    ws.append(['李四', 'ID002', 8000, 200, None, '小友落地发薪'])
    ws.append(['王五', 'ID003', None, 10, 90, '小友落地发薪'])
    ws.append(['赵六', 'ID004', 5000, None, None, '小友落地发薪'])
    ws.append(['钱七', 'ID005', 7000, 100, 6900, '不存在发薪地'])

    ws = wb.create_sheet('专项')
    ws.append(['姓名', '身份证', '子女教育', '赡养老人', '住房贷款利息', '住房租金', '继续教育', '婴幼儿', '累积扣除'])
    ws.append(['张三', 'ID001', 1000, 2000, 0, 0, 400, 0, 3400])
    ws.append(['未匹配', 'ID999', 100, 0, 0, 0, 0, 0, 100])

    wb.save(path)


def test_t2_batch_parse_persists_file_rows_specials_and_match_diagnostics():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _build_t2_workbook(tmp_xlsx.name)

        db = URDB(tmp_db.name)
        version = URMasterDataService(db).import_from_files(version_name='t2-master')
        processor = URBatchProcessor(db)

        batch = processor.create_batch_from_file(
            tmp_xlsx.name,
            't2-input.xlsx',
            calculation_mode='passthrough',
            master_version_id=version['version_id'],
        )
        preview = processor.preview(batch['batch_id'])

        assert batch['status'] == 'parsed_with_errors'
        assert batch['row_count'] == 5
        assert batch['ok_count'] == 2
        assert batch['error_count'] == 2
        assert batch['needs_calculation_count'] == 1
        assert batch['derived_count'] == 2
        assert batch['special_count'] == 2
        assert batch['adapter_warning_count'] == 2

        assert preview['files'][0]['original_filename'] == 't2-input.xlsx'
        assert preview['summary']['row_count'] == 5
        assert preview['summary']['issue_error_count'] == 2
        assert preview['summary']['issue_warning_count'] >= 4
        assert preview['summary']['special_match_summary']['matched_by_id_number'] == 1
        assert preview['summary']['special_match_summary']['unmatched'] == 1
        assert preview['summary']['pay_location_match_summary']['unmatched'] == 1
        assert (
            preview['summary']['pay_location_match_summary'].get('matched', 0)
            + preview['summary']['pay_location_match_summary'].get('matched_duplicate_alias', 0)
        ) == 4

        rows_by_name = {row['name']: row for row in preview['rows_preview']}
        assert rows_by_name['张三']['tax'] == 500
        assert rows_by_name['张三']['tax_source'] == 'derived_from_real_pay'
        assert rows_by_name['李四']['real_pay'] == 7800
        assert rows_by_name['李四']['real_pay_source'] == 'derived_from_tax'
        assert rows_by_name['赵六']['row_status'] == 'needs_calculation'
        assert rows_by_name['钱七']['row_status'] == 'error'

        issue_codes = {issue['code'] for issue in preview['issues']}
        assert 'missing_taxable_salary' in issue_codes
        assert 'unknown_pay_location' in issue_codes
        assert 'adapter_warning' in issue_codes


def test_t2_rejects_invalid_calculation_mode():
    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _build_t2_workbook(tmp_xlsx.name)
        db = URDB(tmp_db.name)
        version = URMasterDataService(db).import_from_files(version_name='t2-master')

        with pytest.raises(ValueError, match='calculation_mode'):
            URBatchProcessor(db).create_batch_from_file(
                tmp_xlsx.name,
                't2-input.xlsx',
                calculation_mode='mixed',
                master_version_id=version['version_id'],
            )


def test_t2_save_upload_keeps_original_file_trace():
    with tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _build_t2_workbook(tmp_xlsx.name)
        with open(tmp_xlsx.name, 'rb') as f:
            payload = f.read()

    processor = URBatchProcessor(URDB(':memory:'))
    saved_path = processor.save_upload(BytesIO(payload), 'upload.xlsx')
    try:
        assert os.path.exists(saved_path)
        assert os.path.getsize(saved_path) == len(payload)
    finally:
        if os.path.exists(saved_path):
            os.remove(saved_path)

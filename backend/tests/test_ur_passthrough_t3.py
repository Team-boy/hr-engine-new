from __future__ import annotations

import os
import sys
import tempfile

from openpyxl import Workbook

THIS = os.path.dirname(os.path.abspath(__file__))
BACKEND = os.path.dirname(THIS)

if BACKEND not in sys.path:
    sys.path.insert(0, BACKEND)

from core.ur_batch_processor import URBatchProcessor  # noqa: E402
from core.ur_db import URDB  # noqa: E402
from core.ur_master_data import URMasterDataService  # noqa: E402


def _write_passthrough_workbook(path: str, salary_rows: list[list]) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', 'T3客户'])
    ws.append(['客户全称', 'T3客户有限公司'])
    ws.append(['服务周期', '2026-05'])

    ws = wb.create_sheet('发薪渠道')
    ws.append([
        '发薪地', '发薪方式', '收款户名', '收款账号', '开户行',
        '打款截止', '月度服务费', '月度残保金', '备注',
    ])
    ws.append([
        '池州创铭景宏服务外包有限公司', '自发', '池州创铭景宏服务外包有限公司',
        '123456', '测试银行', '', 0, 0, '',
    ])
    ws.append([
        '小友落地发薪', '外付款', '北京顺新小友网络科技有限公司',
        '654321', '测试银行', '', 0, 0, '',
    ])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    for row in salary_rows:
        ws.append(row)

    wb.save(path)


def _processor_with_master(db_path: str):
    db = URDB(db_path)
    version = URMasterDataService(db).import_from_files(version_name='t3-master')
    return URBatchProcessor(db), version['version_id']


def test_t3_passthrough_calculate_writes_tax_results_for_excel_and_derived_values():
    rows = [
        ['张三', 'ID001', 10000, 500, 9500, '池州创铭景宏服务外包有限公司'],
        ['李四', 'ID002', 8000, None, 7700, '小友落地发薪'],
        ['王五', 'ID003', 7000, 100, None, '小友落地发薪'],
    ]

    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _write_passthrough_workbook(tmp_xlsx.name, rows)
        processor, version_id = _processor_with_master(tmp_db.name)

        batch = processor.create_batch_from_file(
            tmp_xlsx.name,
            't3-pass.xlsx',
            calculation_mode='passthrough',
            master_version_id=version_id,
        )
        calc = processor.calculate_batch(batch['batch_id'])
        tax_results = processor.tax_results(batch['batch_id'])
        preview = processor.preview(batch['batch_id'])

        assert batch['derived_count'] == 2
        assert calc['status'] == 'calculated'
        assert calc['ok_count'] == 3
        assert calc['error_count'] == 0
        assert calc['total_taxable'] == 25000
        assert calc['total_tax'] == 900
        assert calc['total_real_pay'] == 24100
        assert tax_results['summary']['ok_count'] == 3
        assert preview['summary']['tax_result_summary']['ok'] == 3

        by_name = {row['name']: row for row in tax_results['results']}
        assert by_name['李四']['tax'] == 300
        assert by_name['李四']['tax_source'] == 'derived_from_real_pay'
        assert by_name['王五']['real_pay'] == 6900
        assert by_name['王五']['real_pay_source'] == 'derived_from_tax'


def test_t3_passthrough_calculate_uses_input_values_when_amounts_do_not_match():
    rows = [
        ['金额不平', 'ID101', 10000, 200, 9000, '小友落地发薪'],
        ['两项都缺', 'ID102', 5000, None, None, '小友落地发薪'],
    ]

    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as tmp_xlsx:
        _write_passthrough_workbook(tmp_xlsx.name, rows)
        processor, version_id = _processor_with_master(tmp_db.name)

        batch = processor.create_batch_from_file(
            tmp_xlsx.name,
            't3-bad.xlsx',
            calculation_mode='passthrough',
            master_version_id=version_id,
        )
        calc = processor.calculate_batch(batch['batch_id'])
        tax_results = processor.tax_results(batch['batch_id'])

        assert batch['status'] == 'needs_calculation'
        assert calc['status'] == 'calculated_with_errors'
        assert calc['ok_count'] == 1
        assert calc['error_count'] == 1
        assert calc['total_taxable'] == 10000
        assert calc['total_tax'] == 200
        assert calc['total_real_pay'] == 9000
        assert tax_results['summary']['ok_count'] == 1
        assert tax_results['summary']['error_count'] == 1

        by_name = {row['name']: row for row in tax_results['results']}
        assert by_name['金额不平']['result_status'] == 'ok'
        assert by_name['金额不平']['issue_code'] == ''
        assert by_name['金额不平']['tax'] == 200
        assert by_name['金额不平']['real_pay'] == 9000
        assert by_name['金额不平']['difference'] == 800
        assert by_name['两项都缺']['issue_code'] == 'passthrough_requires_tax_or_real_pay'

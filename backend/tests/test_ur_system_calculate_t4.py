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


def _write_system_workbook(path: str, service_period: str, salary_rows: list[list], special_rows: list[list] | None = None) -> None:
    wb = Workbook()
    wb.active.title = '使用说明'

    ws = wb.create_sheet('客户信息')
    ws.append(['字段', '值'])
    ws.append(['客户简称', 'T4客户'])
    ws.append(['客户全称', 'T4客户有限公司'])
    ws.append(['服务周期', service_period])

    ws = wb.create_sheet('发薪渠道')
    ws.append([
        '发薪地', '发薪方式', '收款户名', '收款账号', '开户行',
        '打款截止', '月度服务费', '月度残保金', '备注',
    ])
    ws.append([
        '小友落地发薪', '外付款', '北京顺新小友网络科技有限公司',
        '654321', '测试银行', '', 0, 0, '',
    ])

    ws = wb.create_sheet('工资总表')
    ws.append(['姓名', '身份证号', '本月计税工资', '个税', '实发合计', '发薪地'])
    for row in salary_rows:
        ws.append(row)

    if special_rows is not None:
        ws = wb.create_sheet('专项')
        ws.append(['姓名', '身份证', '子女教育', '赡养老人', '住房贷款利息', '住房租金', '继续教育', '婴幼儿', '累积扣除'])
        for row in special_rows:
            ws.append(row)

    wb.save(path)


def _processor_with_master(db_path: str):
    db = URDB(db_path)
    version = URMasterDataService(db).import_from_files(version_name='t4-master')
    return db, URBatchProcessor(db), version['version_id']


def test_t4_system_calculate_uses_previous_month_cumulative_state():
    jan_rows = [['张三', 'ID001', 10000, None, None, '小友落地发薪']]
    feb_rows = [['张三', 'ID001', 10000, None, None, '小友落地发薪']]
    feb_specials = [['张三', 'ID001', 1000, 0, 0, 0, 0, 0, 1000]]

    with (
        tempfile.NamedTemporaryFile(suffix='.db') as tmp_db,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as jan_file,
        tempfile.NamedTemporaryFile(suffix='.xlsx') as feb_file,
    ):
        _write_system_workbook(jan_file.name, '2026-01', jan_rows)
        _write_system_workbook(feb_file.name, '2026-02', feb_rows, feb_specials)
        db, processor, version_id = _processor_with_master(tmp_db.name)

        jan_batch = processor.create_batch_from_file(
            jan_file.name,
            'jan.xlsx',
            calculation_mode='system_calculate',
            master_version_id=version_id,
        )
        jan_calc = processor.calculate_batch(jan_batch['batch_id'])

        feb_batch = processor.create_batch_from_file(
            feb_file.name,
            'feb.xlsx',
            calculation_mode='system_calculate',
            master_version_id=version_id,
        )
        feb_calc = processor.calculate_batch(feb_batch['batch_id'])
        feb_results = processor.tax_results(feb_batch['batch_id'])
        feb_preview = processor.preview(feb_batch['batch_id'])

        assert jan_calc['status'] == 'calculated'
        assert jan_calc['total_tax'] == 150
        assert jan_calc['total_real_pay'] == 9850

        assert feb_calc['status'] == 'calculated'
        assert feb_calc['total_tax'] == 120
        assert feb_calc['total_real_pay'] == 9880

        result = feb_results['results'][0]
        assert result['month_num'] == 2
        assert result['prev_cum_taxable'] == 10000
        assert result['monthly_special_ded'] == 1000
        assert result['prev_cum_special_ded'] == 0
        assert result['cum_special_ded'] == 1000
        assert result['cum_paid_after'] == 270
        assert result['history_status'] == 'continued'
        assert result['tax_source'] == 'system_calculate'
        assert result['real_pay_source'] == 'system_calculate'
        assert feb_preview['rows_preview'][0]['tax'] == 120
        assert feb_preview['rows_preview'][0]['real_pay'] == 9880

        with db.connect() as conn:
            states = conn.execute("""
                SELECT year_month, month_num, cum_taxable, cum_paid
                FROM ur_tax_cumulative_states
                ORDER BY year_month
            """).fetchall()
            assert [row['year_month'] for row in states] == ['202601', '202602']
            assert states[1]['month_num'] == 2
            assert states[1]['cum_paid'] == 270


def test_t4_system_calculate_marks_missing_history_as_new_state():
    rows = [['新员工', 'ID009', 10000, None, None, '小友落地发薪']]

    with tempfile.NamedTemporaryFile(suffix='.db') as tmp_db, tempfile.NamedTemporaryFile(suffix='.xlsx') as file:
        _write_system_workbook(file.name, '2026-05', rows)
        _db, processor, version_id = _processor_with_master(tmp_db.name)

        batch = processor.create_batch_from_file(
            file.name,
            'may.xlsx',
            calculation_mode='system_calculate',
            master_version_id=version_id,
        )
        calc = processor.calculate_batch(batch['batch_id'])
        result = processor.tax_results(batch['batch_id'])['results'][0]

        assert calc['status'] == 'calculated'
        assert result['month_num'] == 1
        assert result['history_status'] == 'new_or_missing_history'
        assert result['tax'] == 150

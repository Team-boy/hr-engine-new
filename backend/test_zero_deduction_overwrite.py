"""方案1回归：档案格式的 0 覆盖 DB，非档案格式保留 DB 旧值。

覆盖以下场景：
1. 员工档案 Sheet 里六项全 0 时，数据库里的月专项应该被重置为 0。
2. 付款通知单格式导入已有员工时，数据库里的月专项保持原值。
3. _update_employee 单元测试：非档案数据不写入 0，档案数据写入 0。
"""
import sqlite3
from pathlib import Path

import pytest
from openpyxl import Workbook

from core.employee_db import EmployeeDB
from core.employee_importer import _update_employee, merge_employees_from_excel


def _configure_temp_db(monkeypatch, tmp_path: Path) -> Path:
    db_dir = tmp_path / "db"
    db_dir.mkdir()
    db_path = db_dir / "hr_engine.db"
    monkeypatch.setattr("core.employee_db.DB_DIR", db_dir)
    monkeypatch.setattr("core.employee_db.DB_PATH", db_path)
    monkeypatch.setattr("core.tax_record_db.DB_DIR", db_dir)
    monkeypatch.setattr("core.tax_record_db.DB_PATH", db_path)
    return db_path


def _write_profile_workbook(path: Path, sheet_name: str, rows: list[list]):
    """构造 ①员工档案 / ⑩员工档案 样式的 xlsx"""
    wb = Workbook()
    ws = wb.active
    ws.title = sheet_name
    ws.append([
        '序号', '姓名', '身份证号码', '性别', '年龄',
        '手机号', '银行卡号', '开户行', '社保类型',
        '入职日期', '在职状态',
        '子女教育(月)', '赡养老人(月)', '住房贷款(月)',
        '住房租金(月)', '继续教育(月)', '婴幼儿照护(月)',
        '专项合计(月)', '备注',
    ])
    # 跳过第 2 行（业务模板里的副标题行）
    ws.append([''] * 19)
    for row in rows:
        ws.append(row)
    wb.save(path)


def _seed_employee_with_deduction(db: EmployeeDB, name: str, id_number: str,
                                   special: float, detail: dict[str, float]):
    """预埋一条含月专项的员工记录（模拟上次导入留下的 DB 状态）"""
    with sqlite3.connect(db.db_path) as conn:
        conn.execute(
            """
            INSERT INTO employees (
                name, id_number, ss_type, status,
                special_deduction,
                ded_children, ded_elderly, ded_loan,
                ded_rent, ded_edu, ded_baby
            ) VALUES (?, ?, '五险', '在职', ?, ?, ?, ?, ?, ?, ?)
            """,
            (name, id_number, special,
             detail.get('children', 0), detail.get('elderly', 0),
             detail.get('loan', 0), detail.get('rent', 0),
             detail.get('edu', 0), detail.get('baby', 0)),
        )


def test_profile_sheet_zero_overrides_existing_deduction(monkeypatch, tmp_path):
    _configure_temp_db(monkeypatch, tmp_path)
    db = EmployeeDB()
    _seed_employee_with_deduction(
        db, '张三', '320121199001010011', special=3000,
        detail={'children': 1000, 'elderly': 2000},
    )

    xlsx = tmp_path / 'profile_all_zero.xlsx'
    _write_profile_workbook(xlsx, '①员工档案', [
        [1, '张三', '320121199001010011', '男', 35,
         '13800000001', '6222000000000001', '上海银行', '五险',
         '2020-01-01', '在职',
         0, 0, 0, 0, 0, 0, 0, ''],
    ])

    result = merge_employees_from_excel(str(xlsx), db, source_file=xlsx.name)
    assert result['errors'] == []

    with sqlite3.connect(db.db_path) as conn:
        row = conn.execute(
            "SELECT special_deduction, ded_children, ded_elderly, ded_loan, ded_rent, ded_edu, ded_baby"
            " FROM employees WHERE id_number = ?",
            ('320121199001010011',),
        ).fetchone()
    assert row == (0, 0, 0, 0, 0, 0, 0)


def test_profile_sheet_keeps_non_zero_values(monkeypatch, tmp_path):
    _configure_temp_db(monkeypatch, tmp_path)
    db = EmployeeDB()
    _seed_employee_with_deduction(
        db, '李四', '320121199001010022', special=1000,
        detail={'children': 1000},
    )

    xlsx = tmp_path / 'profile_new_values.xlsx'
    _write_profile_workbook(xlsx, '①员工档案', [
        [1, '李四', '320121199001010022', '男', 34,
         '13800000002', '6222000000000002', '上海银行', '五险',
         '2021-01-01', '在职',
         0, 2000, 0, 500, 0, 0, 2500, ''],
    ])

    merge_employees_from_excel(str(xlsx), db, source_file=xlsx.name)

    with sqlite3.connect(db.db_path) as conn:
        row = conn.execute(
            "SELECT special_deduction, ded_children, ded_elderly, ded_rent"
            " FROM employees WHERE id_number = ?",
            ('320121199001010022',),
        ).fetchone()
    assert row == (2500, 0, 2000, 500)


def test_non_profile_update_preserves_existing_deduction(monkeypatch, tmp_path):
    _configure_temp_db(monkeypatch, tmp_path)
    db = EmployeeDB()
    _seed_employee_with_deduction(
        db, '王五', '320121199001010033', special=4000,
        detail={'children': 1000, 'elderly': 3000},
    )

    existing = db.find_by_id_number('320121199001010033')
    assert existing is not None

    # 模拟付款通知单导入：没有 _from_profile 标签，专项全部为 0
    payment_notice_data = {
        'name': '王五',
        'id_number': '320121199001010033',
        'phone': '13800000003',
        'bank_card': '6222000000000003',
        'ded_total': 0,
        'ded_children': 0,
        'ded_elderly': 0,
    }

    with sqlite3.connect(db.db_path) as conn:
        _update_employee(conn, existing['id'], payment_notice_data)

    with sqlite3.connect(db.db_path) as conn:
        row = conn.execute(
            "SELECT special_deduction, ded_children, ded_elderly, phone"
            " FROM employees WHERE id_number = ?",
            ('320121199001010033',),
        ).fetchone()
    assert row == (4000, 1000, 3000, '13800000003')


def test_profile_flagged_update_writes_zero(monkeypatch, tmp_path):
    _configure_temp_db(monkeypatch, tmp_path)
    db = EmployeeDB()
    _seed_employee_with_deduction(
        db, '赵六', '320121199001010044', special=2000,
        detail={'children': 2000},
    )

    existing = db.find_by_id_number('320121199001010044')

    profile_data = {
        'name': '赵六',
        'id_number': '320121199001010044',
        'ded_total': 0,
        'ded_children': 0,
        'ded_elderly': 0,
        'ded_loan': 0,
        'ded_rent': 0,
        'ded_edu': 0,
        'ded_baby': 0,
        '_from_profile': True,
    }

    with sqlite3.connect(db.db_path) as conn:
        _update_employee(conn, existing['id'], profile_data)

    with sqlite3.connect(db.db_path) as conn:
        row = conn.execute(
            "SELECT special_deduction, ded_children"
            " FROM employees WHERE id_number = ?",
            ('320121199001010044',),
        ).fetchone()
    assert row == (0, 0)


def test_profile_uses_six_items_when_total_column_cached_as_none(monkeypatch, tmp_path):
    """当 R 列（专项合计/自动）是公式但 data_only 读取未缓存时，
    仍然要从 L-Q 六项求和得到月专项合计。"""
    _configure_temp_db(monkeypatch, tmp_path)
    db = EmployeeDB()

    xlsx = tmp_path / 'profile_formula_not_cached.xlsx'
    wb = Workbook()
    ws = wb.active
    ws.title = '①员工档案'
    ws.append([
        '序号', '姓名', '身份证号码', '性别', '年龄',
        '手机号', '银行卡号', '开户行', '社保类型',
        '入职日期', '在职状态',
        '子女教育(月)', '赡养老人(月)', '住房贷款(月)',
        '住房租金(月)', '继续教育(月)', '婴幼儿照护(月)',
        '专项合计(月)/自动', '备注',
    ])
    ws.append([''] * 19)
    # 六项有值；R 列故意写成公式字符串（data_only 打开 openpyxl 写的 xlsx 会读成公式字符串，
    # 但为了回避平台差异，这里直接把第 18 列写成 None 模拟未缓存场景）。
    ws.append([
        1, '孙七', '320121199001010055', '男', 35,
        '13800000005', '6222000000000005', '上海银行', '五险',
        '2020-01-01', '在职',
        1000, 2000, 0, 500, 0, 0, None, '',
    ])
    wb.save(xlsx)

    merge_employees_from_excel(str(xlsx), db, source_file=xlsx.name)

    with sqlite3.connect(db.db_path) as conn:
        row = conn.execute(
            "SELECT special_deduction, ded_children, ded_elderly, ded_rent"
            " FROM employees WHERE id_number = ?",
            ('320121199001010055',),
        ).fetchone()
    assert row == (3500, 1000, 2000, 500)



def test_payment_notice_with_profile_sheet_reads_six_items(tmp_path):
    """付款通知单格式 Excel 若同时含 ①员工档案，应把档案里的专项合并回 employees。"""
    from core.payment_notice_adapter import read_payment_notice_excel

    xlsx = tmp_path / 'payment_with_profile.xlsx'
    wb = Workbook()

    # 工资明细（付款通知单格式入口 Sheet）
    ws1 = wb.active
    ws1.title = '工资明细'
    ws1.append([
        '序号', '员工姓名（必填）', '身份证号码（必填）', '银行卡卡号', '开户行',
        '手机', '入职时间', '税前工资', '应税工资', '个税', '实发工资',
    ])
    # 第二行是副标题，从第三行开始是数据
    ws1.append([''] * 11)
    ws1.append([1, '邱传同', '321281198806101873', '6226223204219243', 'bank',
                '15152239086', '', 10556, 10043.70, 91.31, 9952.39])
    ws1.append([2, '冯艺文', '441827198308200010', '6226220328633812', 'bank',
                '18988834893', '', 14616, 14068.64, 77.06, 13991.58])

    # ①员工档案（与主文件同一份 xlsx）
    ws2 = wb.create_sheet('①员工档案')
    ws2.append([
        '序号', '姓名', '身份证号码', '性别', '出生年月',
        '手机号', '银行卡号', '开户行', '社保类型',
        '入职日期', '在职状态',
        '子女教育(月)', '赡养老人(月)', '住房贷款(月)',
        '住房租金(月)', '继续教育(月)', '婴幼儿照护(月)',
        '专项合计(月/自动)', '备注',
    ])
    ws2.append([''] * 19)
    ws2.append([1, '邱传同', '321281198806101873', '', '', '', '', '', '',
                '', '在职', 0, 0, 2000, 0, 0, 0, None, ''])
    ws2.append([2, '冯艺文', '441827198308200010', '', '', '', '', '', '',
                '', '在职', 0, 3000, 0, 3500, 0, 0, None, ''])

    wb.save(xlsx)

    data = read_payment_notice_excel(str(xlsx))
    by_name = {e['name']: e for e in data['employees']}

    assert by_name['邱传同']['ded_loan'] == 2000
    assert by_name['邱传同']['ded_total'] == 2000
    assert by_name['邱传同']['_from_profile'] is True

    assert by_name['冯艺文']['ded_elderly'] == 3000
    assert by_name['冯艺文']['ded_rent'] == 3500
    assert by_name['冯艺文']['ded_total'] == 6500
    assert by_name['冯艺文']['_from_profile'] is True

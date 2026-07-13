import sqlite3
from pathlib import Path

from core.employee_db import EmployeeDB
from core.pipeline import _get_salaries_from_db, process_month
from core.tax import compute_monthly_tax
from core.tax_record_db import TaxRecordDB


def _configure_temp_db(monkeypatch, tmp_path: Path):
    db_dir = tmp_path / "db"
    db_dir.mkdir()
    db_path = db_dir / "hr_engine.db"
    monkeypatch.setattr("core.employee_db.DB_DIR", db_dir)
    monkeypatch.setattr("core.employee_db.DB_PATH", db_path)
    monkeypatch.setattr("core.tax_record_db.DB_DIR", db_dir)
    monkeypatch.setattr("core.tax_record_db.DB_PATH", db_path)
    return db_path


def _seed_employee(db: EmployeeDB, name: str):
    db.create({
        "name": name,
        "id_number": f"ID-{name}",
        "ss_type": "五险",
        "status": "在职",
    })


def test_multi_batch_salary_is_merged_per_client(monkeypatch, tmp_path):
    _configure_temp_db(monkeypatch, tmp_path)
    db = EmployeeDB()
    _seed_employee(db, "Alice")
    _seed_employee(db, "Bob")
    alice = db.find_active_by_name("Alice")
    bob = db.find_active_by_name("Bob")

    db.add_salary_record(alice["id"], "202501", {
        "client": "ClientA",
        "pay_batch": 1,
        "pay_type": "正常工资",
        "pretax": 1000,
        "taxable": 1000,
    })
    db.add_salary_record(alice["id"], "202501", {
        "client": "ClientA",
        "pay_batch": 2,
        "pay_type": "奖金",
        "pretax": 500,
        "taxable": 500,
    })
    db.add_salary_record(bob["id"], "202501", {
        "client": "ClientB",
        "pay_batch": 1,
        "pay_type": "正常工资",
        "pretax": 800,
        "taxable": 800,
    })

    salaries = _get_salaries_from_db(db, "ClientA", "202501")

    assert len(salaries) == 1
    assert salaries[0]["name"] == "Alice"
    assert salaries[0]["pretax"] == 1500
    assert salaries[0]["taxable"] == 1500


def test_process_month_db_mode_keeps_raw_salary_batches(monkeypatch, tmp_path):
    db_path = _configure_temp_db(monkeypatch, tmp_path)
    db = EmployeeDB()
    TaxRecordDB()
    _seed_employee(db, "Alice")
    alice = db.find_active_by_name("Alice")

    db.add_salary_record(alice["id"], "202501", {
        "client": "ClientA",
        "pay_batch": 1,
        "pay_type": "正常工资",
        "pretax": 1000,
        "taxable": 1000,
    })
    db.add_salary_record(alice["id"], "202501", {
        "client": "ClientA",
        "pay_batch": 2,
        "pay_type": "奖金",
        "pretax": 500,
        "taxable": 500,
    })

    process_month(
        current_file=None,
        prev_file=None,
        client="ClientA",
        year_month="202501",
        prev_year_month=None,
        use_employee_db=True,
        use_db_mode=True,
    )

    with sqlite3.connect(db_path) as conn:
        raw_count = conn.execute(
            "SELECT COUNT(*) FROM salary_records WHERE client = ? AND year_month = ? AND is_merged = 0",
            ("ClientA", "202501"),
        ).fetchone()[0]
        merged_count = conn.execute(
            "SELECT COUNT(*) FROM salary_records WHERE client = ? AND year_month = ? AND is_merged = 1",
            ("ClientA", "202501"),
        ).fetchone()[0]

    assert raw_count == 2
    assert merged_count == 1


def test_db_mode_uses_latest_db_deductions(monkeypatch, tmp_path):
    _configure_temp_db(monkeypatch, tmp_path)
    db = EmployeeDB()
    TaxRecordDB()
    db.create({
        "name": "Alice",
        "id_number": "ID-Alice",
        "ss_type": "五险",
        "status": "在职",
        "ded_total": 1500,
        "ded_elderly": 1500,
    })
    employee = db.find_active_by_name("Alice")
    db.update(employee["id"], {
        "ded_total": 11000,
        "ded_children": 8000,
        "ded_elderly": 1500,
        "ded_rent": 1500,
    })
    db.add_salary_record(employee["id"], "202502", {
        "client": "ClientA",
        "pay_batch": 1,
        "pay_type": "正常工资",
        "pretax": 23000,
        "taxable": 22117.7,
    })

    data = process_month(
        current_file=None,
        prev_file=None,
        client="ClientA",
        year_month="202502",
        prev_year_month=None,
        use_employee_db=True,
        use_db_mode=True,
    )

    result = next(r for r in data["results"] if r["name"] == "Alice")
    assert result["monthly_ded"] == 11000
    assert result["cum_special_ded"] == 11000


def test_negative_tax_from_basic_deduction_is_clamped_to_zero():
    result = compute_monthly_tax(
        taxable=3000,
        month_num=3,
        prev_cum_taxable=14000,
        prev_cum_paid=60,
        monthly_special_ded=0,
        prev_cum_special_ded=0,
    )

    assert result["cum_tax_due"] == 60
    assert result["raw_system_tax"] == 0
    assert result["system_tax"] == 0
    assert result["negative_tax_reason"] == ""

    refund_case = compute_monthly_tax(
        taxable=1000,
        month_num=3,
        prev_cum_taxable=14000,
        prev_cum_paid=120,
        monthly_special_ded=0,
        prev_cum_special_ded=0,
    )

    assert refund_case["cum_tax_due"] == 0
    assert refund_case["raw_system_tax"] == -120
    assert refund_case["system_tax"] == 0
    assert refund_case["negative_tax_reason"] == "basic_deduction_floor"


def test_negative_tax_from_special_deduction_change_is_kept():
    result = compute_monthly_tax(
        taxable=1000,
        month_num=3,
        prev_cum_taxable=14000,
        prev_cum_paid=120,
        monthly_special_ded=2000,
        prev_cum_special_ded=0,
        prev_monthly_special_ded=0,
    )

    assert result["special_ded_changed"] is True
    assert result["raw_system_tax"] == -120
    assert result["system_tax"] == -120
    assert result["negative_tax_reason"] == "special_deduction_adjustment"


def test_cumulative_special_deduction_is_prev_plus_current_month():
    result = compute_monthly_tax(
        taxable=12000,
        month_num=3,
        prev_cum_taxable=20000,
        prev_cum_paid=150,
        monthly_special_ded=2000,
        prev_cum_special_ded=2500,
        prev_monthly_special_ded=1500,
    )

    assert result["monthly_ded"] == 2000
    assert result["prev_monthly_ded"] == 1500
    assert result["cum_special_ded"] == 4500
    assert result["special_ded_changed"] is True

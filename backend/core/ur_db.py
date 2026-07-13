"""UR 版本数据库访问层。"""
from __future__ import annotations

import json
import sqlite3
from pathlib import Path
from typing import Any

DB_DIR = Path(__file__).parent.parent / 'db'
DB_PATH = DB_DIR / 'hr_engine.db'


class URDB:
    def __init__(self, db_path: str | Path | None = None):
        self.db_path = str(db_path or DB_PATH)
        self._init_db()

    def _ensure_columns(self, conn: sqlite3.Connection, table: str, columns: dict[str, str]) -> None:
        existing = {
            row[1]
            for row in conn.execute(f"PRAGMA table_info({table})").fetchall()
        }
        for name, definition in columns.items():
            if name not in existing:
                conn.execute(f"ALTER TABLE {table} ADD COLUMN {name} {definition}")

    def _init_db(self) -> None:
        DB_DIR.mkdir(parents=True, exist_ok=True)
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("PRAGMA journal_mode=WAL")
            conn.executescript("""
                CREATE TABLE IF NOT EXISTS ur_master_data_versions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    version_name TEXT NOT NULL,
                    source_files TEXT,
                    status TEXT DEFAULT 'active',
                    imported_at TEXT DEFAULT CURRENT_TIMESTAMP
                );

                CREATE TABLE IF NOT EXISTS ur_pay_locations (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    version_id INTEGER NOT NULL,
                    source_kind TEXT NOT NULL,
                    company_name TEXT,
                    bank_name TEXT,
                    bank_account TEXT,
                    account_type TEXT,
                    applicability TEXT,
                    location_full_name TEXT,
                    location_short_name TEXT,
                    pay_mode TEXT,
                    payment_total_enabled INTEGER DEFAULT 0,
                    invoice_total_enabled INTEGER DEFAULT 0,
                    payment_split_enabled INTEGER DEFAULT 0,
                    external_payment_enabled INTEGER DEFAULT 0,
                    dispatch_request_enabled INTEGER DEFAULT 0,
                    payroll_detail_enabled INTEGER DEFAULT 0,
                    service_fee_per_head REAL,
                    tax_fee_per_head REAL,
                    tax_fee_rate REAL,
                    raw_json TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (version_id) REFERENCES ur_master_data_versions(id)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_pay_locations_version
                    ON ur_pay_locations(version_id);
                CREATE INDEX IF NOT EXISTS idx_ur_pay_locations_full
                    ON ur_pay_locations(location_full_name);
                CREATE INDEX IF NOT EXISTS idx_ur_pay_locations_short
                    ON ur_pay_locations(location_short_name);

                CREATE TABLE IF NOT EXISTS ur_master_data_issues (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    version_id INTEGER NOT NULL,
                    pay_location_id INTEGER,
                    severity TEXT NOT NULL,
                    code TEXT NOT NULL,
                    field_name TEXT,
                    message TEXT NOT NULL,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (version_id) REFERENCES ur_master_data_versions(id),
                    FOREIGN KEY (pay_location_id) REFERENCES ur_pay_locations(id)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_master_data_issues_version
                    ON ur_master_data_issues(version_id);

                CREATE TABLE IF NOT EXISTS ur_client_cooperation_versions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    version_name TEXT NOT NULL,
                    source_file TEXT,
                    status TEXT DEFAULT 'active',
                    imported_at TEXT DEFAULT CURRENT_TIMESTAMP
                );

                CREATE INDEX IF NOT EXISTS idx_ur_client_cooperation_versions_status
                    ON ur_client_cooperation_versions(status);

                CREATE TABLE IF NOT EXISTS ur_client_cooperation_modes (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    version_id INTEGER NOT NULL,
                    row_index INTEGER NOT NULL,
                    client_short TEXT NOT NULL,
                    company_display_name TEXT,
                    default_pay_location TEXT,
                    salary_field_profile TEXT,
                    mode_options TEXT,
                    external_payment_xiaoyou_enabled INTEGER DEFAULT 0,
                    external_payment_shanshui_enabled INTEGER DEFAULT 0,
                    external_payment_jiwu_enabled INTEGER DEFAULT 0,
                    yiyoupin_branch_enabled INTEGER DEFAULT 0,
                    consultant_branch_enabled INTEGER DEFAULT 0,
                    data_status TEXT,
                    raw_json TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (version_id) REFERENCES ur_client_cooperation_versions(id)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_client_cooperation_modes_version
                    ON ur_client_cooperation_modes(version_id);
                CREATE INDEX IF NOT EXISTS idx_ur_client_cooperation_modes_client
                    ON ur_client_cooperation_modes(client_short);

                CREATE TABLE IF NOT EXISTS ur_client_cooperation_issues (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    version_id INTEGER NOT NULL,
                    mode_id INTEGER,
                    severity TEXT NOT NULL,
                    code TEXT NOT NULL,
                    field_name TEXT,
                    message TEXT NOT NULL,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (version_id) REFERENCES ur_client_cooperation_versions(id),
                    FOREIGN KEY (mode_id) REFERENCES ur_client_cooperation_modes(id)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_client_cooperation_issues_version
                    ON ur_client_cooperation_issues(version_id);

                CREATE TABLE IF NOT EXISTS ur_field_mapping_versions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    version_name TEXT NOT NULL,
                    source_file TEXT,
                    status TEXT DEFAULT 'active',
                    imported_at TEXT DEFAULT CURRENT_TIMESTAMP
                );

                CREATE INDEX IF NOT EXISTS idx_ur_field_mapping_versions_status
                    ON ur_field_mapping_versions(status);

                CREATE TABLE IF NOT EXISTS ur_field_mapping_profiles (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    version_id INTEGER NOT NULL,
                    row_index INTEGER NOT NULL,
                    profile_name TEXT NOT NULL,
                    mapping_count INTEGER DEFAULT 0,
                    raw_json TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (version_id) REFERENCES ur_field_mapping_versions(id)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_field_mapping_profiles_version
                    ON ur_field_mapping_profiles(version_id);
                CREATE INDEX IF NOT EXISTS idx_ur_field_mapping_profiles_name
                    ON ur_field_mapping_profiles(profile_name);

                CREATE TABLE IF NOT EXISTS ur_field_mappings (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    version_id INTEGER NOT NULL,
                    profile_id INTEGER NOT NULL,
                    standard_field TEXT NOT NULL,
                    standard_header TEXT,
                    source_field TEXT NOT NULL,
                    source_header TEXT,
                    column_index INTEGER,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (version_id) REFERENCES ur_field_mapping_versions(id),
                    FOREIGN KEY (profile_id) REFERENCES ur_field_mapping_profiles(id)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_field_mappings_profile
                    ON ur_field_mappings(profile_id);
                CREATE INDEX IF NOT EXISTS idx_ur_field_mappings_version
                    ON ur_field_mappings(version_id);

                CREATE TABLE IF NOT EXISTS ur_field_mapping_issues (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    version_id INTEGER NOT NULL,
                    profile_id INTEGER,
                    severity TEXT NOT NULL,
                    code TEXT NOT NULL,
                    field_name TEXT,
                    message TEXT NOT NULL,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (version_id) REFERENCES ur_field_mapping_versions(id),
                    FOREIGN KEY (profile_id) REFERENCES ur_field_mapping_profiles(id)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_field_mapping_issues_version
                    ON ur_field_mapping_issues(version_id);

                CREATE TABLE IF NOT EXISTS ur_batches (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    client_short TEXT,
                    client_name TEXT,
                    service_period TEXT,
                    calculation_mode TEXT DEFAULT 'passthrough',
                    master_version_id INTEGER,
                    cooperation_version_id INTEGER,
                    cooperation_mode_id INTEGER,
                    cooperation_match_status TEXT,
                    cooperation_match_message TEXT,
                    field_mapping_version_id INTEGER,
                    field_profile_name TEXT,
                    field_profile_source TEXT,
                    field_profile_matched INTEGER DEFAULT 0,
                    field_mapping_detail_json TEXT,
                    source_batch_id INTEGER,
                    reparse_mode TEXT,
                    source_filename TEXT,
                    status TEXT DEFAULT 'parsed',
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (cooperation_version_id) REFERENCES ur_client_cooperation_versions(id),
                    FOREIGN KEY (cooperation_mode_id) REFERENCES ur_client_cooperation_modes(id)
                );

                CREATE TABLE IF NOT EXISTS ur_batch_files (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    batch_id INTEGER NOT NULL,
                    original_filename TEXT,
                    saved_path TEXT,
                    file_role TEXT DEFAULT 'payroll_input',
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (batch_id) REFERENCES ur_batches(id)
                );

                CREATE TABLE IF NOT EXISTS ur_payroll_rows (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    batch_id INTEGER NOT NULL,
                    row_index INTEGER NOT NULL,
                    name TEXT,
                    id_number TEXT,
                    pay_location_raw TEXT,
                    pay_location_id INTEGER,
                    taxable_salary REAL DEFAULT 0,
                    tax REAL,
                    real_pay REAL,
                    tax_source TEXT,
                    real_pay_source TEXT,
                    service_fee REAL DEFAULT 0,
                    service_fee_source TEXT,
                    input_service_fee REAL DEFAULT 0,
                    input_service_fee_present INTEGER DEFAULT 0,
                    pay_location_match_status TEXT,
                    pay_location_match_source TEXT,
                    pay_location_match_value TEXT,
                    row_status TEXT DEFAULT 'ok',
                    raw_json TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (batch_id) REFERENCES ur_batches(id),
                    FOREIGN KEY (pay_location_id) REFERENCES ur_pay_locations(id)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_rows_batch
                    ON ur_payroll_rows(batch_id);

                CREATE TABLE IF NOT EXISTS ur_special_deductions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    batch_id INTEGER NOT NULL,
                    row_index INTEGER NOT NULL,
                    name TEXT,
                    id_number TEXT,
                    child_education REAL DEFAULT 0,
                    elder_support REAL DEFAULT 0,
                    housing_loan_interest REAL DEFAULT 0,
                    housing_rent REAL DEFAULT 0,
                    continuing_education REAL DEFAULT 0,
                    infant_care REAL DEFAULT 0,
                    cumulative_deduction REAL DEFAULT 0,
                    matched_row_id INTEGER,
                    match_status TEXT,
                    raw_json TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (batch_id) REFERENCES ur_batches(id),
                    FOREIGN KEY (matched_row_id) REFERENCES ur_payroll_rows(id)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_special_deductions_batch
                    ON ur_special_deductions(batch_id);

                CREATE TABLE IF NOT EXISTS ur_tax_results (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    batch_id INTEGER NOT NULL,
                    payroll_row_id INTEGER NOT NULL,
                    row_index INTEGER NOT NULL,
                    calculation_mode TEXT NOT NULL,
                    taxable_salary REAL DEFAULT 0,
                    tax REAL,
                    real_pay REAL,
                    tax_source TEXT,
                    real_pay_source TEXT,
                    expected_real_pay REAL,
                    expected_tax REAL,
                    difference REAL DEFAULT 0,
                    month_num INTEGER,
                    prev_cum_taxable REAL DEFAULT 0,
                    cum_taxable REAL DEFAULT 0,
                    cum_basic_ded REAL DEFAULT 0,
                    monthly_special_ded REAL DEFAULT 0,
                    prev_cum_special_ded REAL DEFAULT 0,
                    cum_special_ded REAL DEFAULT 0,
                    cum_taxable_income REAL DEFAULT 0,
                    applicable_rate REAL DEFAULT 0,
                    quick_deduction REAL DEFAULT 0,
                    cum_tax_due REAL DEFAULT 0,
                    prev_cum_paid REAL DEFAULT 0,
                    cum_paid_after REAL DEFAULT 0,
                    negative_tax_reason TEXT,
                    history_status TEXT,
                    result_status TEXT DEFAULT 'ok',
                    issue_code TEXT,
                    issue_message TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (batch_id) REFERENCES ur_batches(id),
                    FOREIGN KEY (payroll_row_id) REFERENCES ur_payroll_rows(id)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_tax_results_batch
                    ON ur_tax_results(batch_id);

                CREATE TABLE IF NOT EXISTS ur_tax_cumulative_states (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    batch_id INTEGER NOT NULL,
                    payroll_row_id INTEGER NOT NULL,
                    client_key TEXT NOT NULL,
                    year_month TEXT NOT NULL,
                    name TEXT,
                    id_number TEXT NOT NULL,
                    taxable_salary REAL DEFAULT 0,
                    month_num INTEGER DEFAULT 1,
                    monthly_special_ded REAL DEFAULT 0,
                    cum_taxable REAL DEFAULT 0,
                    cum_basic_ded REAL DEFAULT 0,
                    cum_special_ded REAL DEFAULT 0,
                    cum_taxable_income REAL DEFAULT 0,
                    cum_tax_due REAL DEFAULT 0,
                    cum_paid REAL DEFAULT 0,
                    system_tax REAL DEFAULT 0,
                    real_pay REAL DEFAULT 0,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (batch_id) REFERENCES ur_batches(id),
                    FOREIGN KEY (payroll_row_id) REFERENCES ur_payroll_rows(id),
                    UNIQUE(client_key, id_number, year_month)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_tax_cumulative_lookup
                    ON ur_tax_cumulative_states(client_key, id_number, year_month);

                CREATE TABLE IF NOT EXISTS ur_document_plans (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    batch_id INTEGER NOT NULL,
                    status TEXT DEFAULT 'planned',
                    item_count INTEGER DEFAULT 0,
                    total_employee_count INTEGER DEFAULT 0,
                    total_real_pay REAL DEFAULT 0,
                    total_tax REAL DEFAULT 0,
                    total_wage REAL DEFAULT 0,
                    total_service_fee REAL DEFAULT 0,
                    total_tax_fee REAL DEFAULT 0,
                    validation_json TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (batch_id) REFERENCES ur_batches(id)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_document_plans_batch
                    ON ur_document_plans(batch_id);

                CREATE TABLE IF NOT EXISTS ur_output_files (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    batch_id INTEGER NOT NULL,
                    template_version_id INTEGER,
                    master_version_id INTEGER,
                    field_mapping_version_id INTEGER,
                    filename TEXT NOT NULL,
                    output_path TEXT NOT NULL,
                    template_path TEXT,
                    status TEXT DEFAULT 'generated',
                    validation_status TEXT,
                    validation_json TEXT,
                    validation_error_count INTEGER DEFAULT 0,
                    validation_warning_count INTEGER DEFAULT 0,
                    validation_info_count INTEGER DEFAULT 0,
                    validation_blocking_error_count INTEGER DEFAULT 0,
                    validated_at TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (batch_id) REFERENCES ur_batches(id),
                    FOREIGN KEY (template_version_id) REFERENCES ur_template_versions(id)
                );

                CREATE INDEX IF NOT EXISTS idx_ur_output_files_batch
                    ON ur_output_files(batch_id);

                CREATE TABLE IF NOT EXISTS ur_template_versions (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    version_name TEXT NOT NULL,
                    template_path TEXT NOT NULL,
                    template_sha256 TEXT NOT NULL,
                    file_size INTEGER DEFAULT 0,
                    sheet_names TEXT,
                    status TEXT DEFAULT 'active',
                    imported_at TEXT DEFAULT CURRENT_TIMESTAMP
                );

                CREATE INDEX IF NOT EXISTS idx_ur_template_versions_status
                    ON ur_template_versions(status);
                CREATE UNIQUE INDEX IF NOT EXISTS idx_ur_template_versions_sha
                    ON ur_template_versions(template_sha256);

                CREATE TABLE IF NOT EXISTS ur_validation_issues (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    batch_id INTEGER,
                    row_id INTEGER,
                    severity TEXT NOT NULL,
                    code TEXT NOT NULL,
                    message TEXT NOT NULL,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (batch_id) REFERENCES ur_batches(id),
                    FOREIGN KEY (row_id) REFERENCES ur_payroll_rows(id)
                );

                CREATE TABLE IF NOT EXISTS ur_document_plan_items (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    batch_id INTEGER NOT NULL,
                    document_type TEXT NOT NULL,
                    sheet_name TEXT NOT NULL,
                    group_key TEXT,
                    pay_location_ids TEXT,
                    employee_count INTEGER DEFAULT 0,
                    real_pay_total REAL DEFAULT 0,
                    tax_total REAL DEFAULT 0,
                    wage_total REAL DEFAULT 0,
                    service_fee_total REAL DEFAULT 0,
                    tax_fee_total REAL DEFAULT 0,
                    grand_total REAL DEFAULT 0,
                    payer_name TEXT,
                    payee_name TEXT,
                    payee_bank TEXT,
                    payee_account TEXT,
                    payee_account_type TEXT,
                    payee_applicability TEXT,
                    pay_location_input_sources TEXT,
                    pay_location_match_statuses TEXT,
                    master_version_id INTEGER,
                    cooperation_version_id INTEGER,
                    cooperation_mode_id INTEGER,
                    cooperation_display_name TEXT,
                    account_snapshot_json TEXT,
                    template_sheet TEXT,
                    amount_policy TEXT DEFAULT 'real_tax_service_tax',
                    source_row_ids TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    FOREIGN KEY (batch_id) REFERENCES ur_batches(id)
                );
            """)
            self._ensure_columns(conn, 'ur_payroll_rows', {
                'pay_location_match_status': 'TEXT',
                'pay_location_match_source': 'TEXT',
                'pay_location_match_value': 'TEXT',
                'pay_location_input_source': 'TEXT',
                'pay_location_match_message': 'TEXT',
                'pay_location_candidate_count': 'INTEGER DEFAULT 0',
                'input_service_fee': 'REAL DEFAULT 0',
                'input_service_fee_present': 'INTEGER DEFAULT 0',
            })
            self._ensure_columns(conn, 'ur_batches', {
                'cooperation_version_id': 'INTEGER',
                'cooperation_mode_id': 'INTEGER',
                'cooperation_match_status': 'TEXT',
                'cooperation_match_message': 'TEXT',
                'field_mapping_version_id': 'INTEGER',
                'field_profile_name': 'TEXT',
                'field_profile_source': 'TEXT',
                'field_profile_matched': 'INTEGER DEFAULT 0',
                'field_mapping_detail_json': 'TEXT',
                'source_batch_id': 'INTEGER',
                'reparse_mode': 'TEXT',
            })
            self._ensure_columns(conn, 'ur_client_cooperation_modes', {
                'salary_field_profile': 'TEXT',
            })
            self._ensure_columns(conn, 'ur_document_plan_items', {
                'payee_account_type': 'TEXT',
                'payee_applicability': 'TEXT',
                'pay_location_input_sources': 'TEXT',
                'pay_location_match_statuses': 'TEXT',
                'master_version_id': 'INTEGER',
                'cooperation_version_id': 'INTEGER',
                'cooperation_mode_id': 'INTEGER',
                'cooperation_display_name': 'TEXT',
                'account_snapshot_json': 'TEXT',
                'input_service_fee_present': 'INTEGER DEFAULT 0',
            })
            self._ensure_columns(conn, 'ur_output_files', {
                'template_version_id': 'INTEGER',
                'master_version_id': 'INTEGER',
                'field_mapping_version_id': 'INTEGER',
                'validation_status': 'TEXT',
                'validation_json': 'TEXT',
                'validation_error_count': 'INTEGER DEFAULT 0',
                'validation_warning_count': 'INTEGER DEFAULT 0',
                'validation_info_count': 'INTEGER DEFAULT 0',
                'validation_blocking_error_count': 'INTEGER DEFAULT 0',
                'validated_at': 'TEXT',
            })
            self._ensure_columns(conn, 'ur_tax_results', {
                'month_num': 'INTEGER',
                'prev_cum_taxable': 'REAL DEFAULT 0',
                'cum_taxable': 'REAL DEFAULT 0',
                'cum_basic_ded': 'REAL DEFAULT 0',
                'monthly_special_ded': 'REAL DEFAULT 0',
                'prev_cum_special_ded': 'REAL DEFAULT 0',
                'cum_special_ded': 'REAL DEFAULT 0',
                'cum_taxable_income': 'REAL DEFAULT 0',
                'applicable_rate': 'REAL DEFAULT 0',
                'quick_deduction': 'REAL DEFAULT 0',
                'cum_tax_due': 'REAL DEFAULT 0',
                'prev_cum_paid': 'REAL DEFAULT 0',
                'cum_paid_after': 'REAL DEFAULT 0',
                'negative_tax_reason': 'TEXT',
                'history_status': 'TEXT',
            })

    def connect(self):
        conn = sqlite3.connect(self.db_path)
        conn.row_factory = sqlite3.Row
        return conn


def row_to_dict(row) -> dict[str, Any] | None:
    return dict(row) if row is not None else None


def rows_to_dicts(rows) -> list[dict[str, Any]]:
    return [dict(row) for row in rows]


def dumps(data: Any) -> str:
    return json.dumps(data, ensure_ascii=False, default=str)


def loads(raw: str | None, fallback=None):
    if not raw:
        return fallback
    try:
        return json.loads(raw)
    except json.JSONDecodeError:
        return fallback

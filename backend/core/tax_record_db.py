"""个税表与月度状态管理 - 数据库持久化"""
import sqlite3
import json
from pathlib import Path
from typing import Optional
from datetime import datetime

DB_DIR = Path(__file__).parent.parent / 'db'
DB_PATH = DB_DIR / 'hr_engine.db'


class TaxRecordDB:
    """个税记录数据库管理类"""

    def __init__(self, db_path: str = None):
        self.db_path = db_path or DB_PATH
        self._init_db()

    def _init_db(self):
        """初始化个税相关表结构"""
        DB_DIR.mkdir(parents=True, exist_ok=True)

        with sqlite3.connect(self.db_path) as conn:
            conn.execute("PRAGMA journal_mode=WAL")
            conn.executescript("""
                -- 月度个税明细表（替代原JSON状态文件）
                CREATE TABLE IF NOT EXISTS monthly_tax_records (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    employee_id INTEGER,
                    year_month TEXT NOT NULL,
                    client TEXT NOT NULL,
                    
                    -- 当月数据
                    taxable_salary REAL DEFAULT 0,
                    month_num INTEGER DEFAULT 1,
                    monthly_special_ded REAL DEFAULT 0,
                    
                    -- 累计数据（月末结转）
                    cum_taxable REAL DEFAULT 0,
                    cum_basic_ded REAL DEFAULT 0,
                    cum_special_ded REAL DEFAULT 0,
                    cum_taxable_income REAL DEFAULT 0,
                    cum_tax_due REAL DEFAULT 0,
                    cum_paid REAL DEFAULT 0,
                    
                    -- 当月计算结果
                    applicable_rate REAL DEFAULT 0,
                    quick_deduction REAL DEFAULT 0,
                    system_tax REAL DEFAULT 0,
                    actual_tax REAL DEFAULT 0,
                    real_pay REAL DEFAULT 0,
                    
                    -- 标记信息
                    is_new_employee BOOLEAN DEFAULT 0,
                    has_adjustment BOOLEAN DEFAULT 0,
                    adjustment_reason TEXT,
                    
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    
                    FOREIGN KEY (employee_id) REFERENCES employees(id),
                    UNIQUE(employee_id, year_month, client)
                );
                
                -- 社保类型历史表（追踪变更）
                CREATE TABLE IF NOT EXISTS ss_type_history (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    employee_id INTEGER NOT NULL,
                    year_month TEXT NOT NULL,
                    ss_type TEXT NOT NULL,
                    ss_category TEXT,
                    ss_fee REAL,
                    change_reason TEXT,
                    source_file TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    
                    FOREIGN KEY (employee_id) REFERENCES employees(id),
                    UNIQUE(employee_id, year_month)
                );
                
                -- 客户配置表（替代Excel中的配置Sheet）
                CREATE TABLE IF NOT EXISTS client_configs (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    client TEXT NOT NULL,
                    config_key TEXT NOT NULL,
                    config_value TEXT,
                    updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    
                    UNIQUE(client, config_key)
                );
                
                -- 月度汇总统计表
                CREATE TABLE IF NOT EXISTS monthly_summaries (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    client TEXT NOT NULL,
                    year_month TEXT NOT NULL,
                    
                    employee_count INTEGER,
                    total_pretax REAL,
                    total_taxable REAL,
                    total_system_tax REAL,
                    total_actual_tax REAL,
                    total_real_pay REAL,
                    
                    stayed_count INTEGER,
                    added_count INTEGER,
                    removed_count INTEGER,
                    
                    ss_gongshang_count INTEGER,
                    ss_shangbao_count INTEGER,
                    ss_wuxian_count INTEGER,
                    ss_zero_count INTEGER,
                    
                    grand_total REAL,
                    
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    
                    UNIQUE(client, year_month)
                );
                
                -- 索引优化
                CREATE INDEX IF NOT EXISTS idx_tax_ym ON monthly_tax_records(year_month);
                CREATE INDEX IF NOT EXISTS idx_tax_emp ON monthly_tax_records(employee_id);
                CREATE INDEX IF NOT EXISTS idx_tax_client ON monthly_tax_records(client);
                CREATE INDEX IF NOT EXISTS idx_tax_emp_ym ON monthly_tax_records(employee_id, year_month);
                
                CREATE INDEX IF NOT EXISTS idx_ss_hist_emp ON ss_type_history(employee_id);
                CREATE INDEX IF NOT EXISTS idx_ss_hist_ym ON ss_type_history(year_month);
                
                CREATE INDEX IF NOT EXISTS idx_summary_client_ym ON monthly_summaries(client, year_month);
            """)
            self._migrate_monthly_tax_records_schema(conn)

    def _migrate_monthly_tax_records_schema(self, conn):
        columns = {
            row[1]
            for row in conn.execute("PRAGMA table_info(monthly_tax_records)").fetchall()
        }
        if 'monthly_special_ded' not in columns:
            conn.execute(
                "ALTER TABLE monthly_tax_records ADD COLUMN monthly_special_ded REAL DEFAULT 0"
            )

    def save_monthly_tax_records(self, client: str, year_month: str, results: list) -> int:
        """保存月度个税计算结果
        
        Args:
            client: 客户名称
            year_month: 年月（如202502）
            results: pipeline计算结果列表
            
        Returns:
            保存的记录数
        """
        from .employee_db import EmployeeDB
        
        emp_db = EmployeeDB(self.db_path)
        saved_count = 0
        
        with sqlite3.connect(self.db_path) as conn:
            for r in results:
                # 查找employee_id
                emp = emp_db.find_active_by_name(r['name'])
                if not emp:
                    continue
                    
                employee_id = emp['id']

                conn.execute("""
                    INSERT OR REPLACE INTO monthly_tax_records (
                        employee_id, year_month, client,
                        taxable_salary, month_num, monthly_special_ded,
                        cum_taxable, cum_basic_ded, cum_special_ded,
                        cum_taxable_income, cum_tax_due, cum_paid,
                        applicable_rate, quick_deduction,
                        system_tax, actual_tax, real_pay,
                        is_new_employee, has_adjustment, adjustment_reason
                    ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
                """, (
                    employee_id, year_month, client,
                    r.get('taxable', 0),
                    r.get('month_num', 1),
                    r.get('monthly_ded', 0),
                    r.get('cum_taxable', 0),
                    r.get('cum_basic_ded', 0),
                    r.get('cum_special_ded', 0),
                    r.get('cum_taxable_income', 0),
                    r.get('cum_tax_due', 0),
                    r['cum_paid_after'],  # 直接使用cum_paid_after，如果不存在会抛出异常
                    r.get('rate', 0),
                    r.get('quick_ded', 0),
                    r.get('system_tax', 0),
                    r.get('actual_tax', 0),
                    r.get('real_pay', 0),
                    r.get('is_new', False),
                    r.get('has_adjustment', False),
                    r.get('adj_reason', '')
                ))
                saved_count += 1
                
        return saved_count

    def get_prev_month_state(self, employee_id: int, client: str, year_month: str) -> Optional[dict]:
        """获取上月个税状态（用于累计预扣法）
        
        Args:
            employee_id: 员工ID
            client: 客户名称
            year_month: 当前年月
            
        Returns:
            上月累计状态字典，如果没有则返回None
        """
        # 计算上月年月
        y = int(year_month[:4])
        m = int(year_month[4:])
        if m == 1:
            prev_ym = f"{y-1:04d}12"
        else:
            prev_ym = f"{y:04d}{m-1:02d}"
        
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.execute("""
                SELECT * FROM monthly_tax_records 
                WHERE employee_id = ? AND client = ? AND year_month = ?
            """, (employee_id, client, prev_ym))
            
            row = cursor.fetchone()
            if not row:
                return None
                
            return {
                'cum_taxable': row['cum_taxable'],
                'cum_tax_due': row['cum_tax_due'],
                'cum_special_ded': row['cum_special_ded'],
                'cum_paid': row['cum_paid'],
                'monthly_ded': row['monthly_special_ded'],
                'month_num': row['month_num'],
                'system_tax': row['system_tax'],
            }

    def get_employee_tax_history(self, employee_id: int, client: str = None, limit: int = 12) -> list:
        """获取员工个税历史
        
        Args:
            employee_id: 员工ID
            client: 客户名称（可选）
            limit: 返回最近N个月
            
        Returns:
            个税历史记录列表
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            
            if client:
                cursor = conn.execute("""
                    SELECT * FROM monthly_tax_records 
                    WHERE employee_id = ? AND client = ?
                    ORDER BY year_month DESC LIMIT ?
                """, (employee_id, client, limit))
            else:
                cursor = conn.execute("""
                    SELECT * FROM monthly_tax_records 
                    WHERE employee_id = ?
                    ORDER BY year_month DESC LIMIT ?
                """, (employee_id, limit))
                
            return [dict(row) for row in cursor.fetchall()]

    def save_ss_type_history(self, employee_id: int, year_month: str, 
                              ss_type: str, ss_category: str = None, 
                              ss_fee: float = 0, reason: str = None,
                              source_file: str = None):
        """保存社保类型历史记录"""
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("""
                INSERT OR REPLACE INTO ss_type_history (
                    employee_id, year_month, ss_type, ss_category, 
                    ss_fee, change_reason, source_file
                ) VALUES (?, ?, ?, ?, ?, ?, ?)
            """, (
                employee_id, year_month, ss_type, ss_category,
                ss_fee, reason, source_file
            ))

    def get_latest_ss_type(self, employee_id: int, before_month: str = None) -> Optional[str]:
        """获取员工最新的社保类型
        
        Args:
            employee_id: 员工ID
            before_month: 在此年月之前（可选）
            
        Returns:
            社保类型字符串
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            
            if before_month:
                cursor = conn.execute("""
                    SELECT ss_type FROM ss_type_history
                    WHERE employee_id = ? AND year_month <= ?
                    ORDER BY year_month DESC LIMIT 1
                """, (employee_id, before_month))
            else:
                cursor = conn.execute("""
                    SELECT ss_type FROM ss_type_history
                    WHERE employee_id = ?
                    ORDER BY year_month DESC LIMIT 1
                """, (employee_id,))
                
            row = cursor.fetchone()
            return row['ss_type'] if row else None

    def save_client_config(self, client: str, config: dict):
        """保存客户配置
        
        Args:
            client: 客户名称
            config: 配置字典
        """
        with sqlite3.connect(self.db_path) as conn:
            for key, value in config.items():
                conn.execute("""
                    INSERT OR REPLACE INTO client_configs (
                        client, config_key, config_value
                    ) VALUES (?, ?, ?)
                """, (client, key, str(value)))

    def get_client_config(self, client: str) -> dict:
        """获取客户配置
        
        Args:
            client: 客户名称
            
        Returns:
            配置字典
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.execute("""
                SELECT config_key, config_value FROM client_configs
                WHERE client = ?
            """, (client,))
            
            return {row['config_key']: row['config_value'] for row in cursor.fetchall()}

    def save_monthly_summary(self, client: str, year_month: str, summary: dict):
        """保存月度汇总统计"""
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("""
                INSERT OR REPLACE INTO monthly_summaries (
                    client, year_month,
                    employee_count, total_pretax, total_taxable,
                    total_system_tax, total_actual_tax, total_real_pay,
                    stayed_count, added_count, removed_count,
                    ss_gongshang_count, ss_shangbao_count, ss_wuxian_count,
                    ss_zero_count, grand_total
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                client, year_month,
                summary.get('employee_count', 0),
                summary.get('total_pretax', 0),
                summary.get('total_taxable', 0),
                summary.get('total_system_tax', 0),
                summary.get('total_actual_tax', 0),
                summary.get('total_real_pay', 0),
                summary.get('stayed_count', 0),
                summary.get('added_count', 0),
                summary.get('removed_count', 0),
                summary.get('ss_gongshang_count', 0),
                summary.get('ss_shangbao_count', 0),
                summary.get('ss_wuxian_count', 0),
                summary.get('ss_zero_count', 0),
                summary.get('grand_total', 0)
            ))

    def list_available_months(self, client: str) -> list:
        """列出客户有数据的月份
        
        Args:
            client: 客户名称
            
        Returns:
            月份列表 [{'year_month': '202502', 'count': 155}, ...]
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.execute("""
                SELECT year_month, employee_count as count
                FROM monthly_summaries
                WHERE client = ?
                ORDER BY year_month DESC
            """, (client,))
            
            return [dict(row) for row in cursor.fetchall()]

    def get_tax_table_for_export(self, client: str, year_month: str) -> dict:
        """导出个税表数据（用于Excel输出）

        Args:
            client: 客户名称
            year_month: 当前年月

        Returns:
            个税表数据字典，格式与原tax_table兼容
        """
        from .employee_db import EmployeeDB

        emp_db = EmployeeDB(self.db_path)

        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row

            # 获取当月所有员工
            cursor = conn.execute("""
                SELECT mtr.*, e.name, e.id_number
                FROM monthly_tax_records mtr
                JOIN employees e ON mtr.employee_id = e.id
                WHERE mtr.client = ? AND mtr.year_month = ?
                ORDER BY e.id
            """, (client, year_month))

            rows = cursor.fetchall()
            if not rows:
                return {'months': [], 'rows': {}, 'order': []}

            # 获取该员工所有月份的记录（截至当前月份）
            all_months = set()
            tax_table_rows = {}
            order = []

            for row in rows:
                name = row['name']
                emp_id = row['employee_id']

                # 获取该员工截至当前月份的所有记录
                hist_cursor = conn.execute("""
                    SELECT year_month, taxable_salary, actual_tax, cum_special_ded
                    FROM monthly_tax_records
                    WHERE employee_id = ? AND client = ? AND year_month <= ?
                    ORDER BY year_month
                """, (emp_id, client, year_month))
                
                taxable_map = {}
                tax_map = {}
                cum_special = 0
                
                for h in hist_cursor:
                    all_months.add(h['year_month'])
                    taxable_map[h['year_month']] = h['taxable_salary']
                    tax_map[h['year_month']] = h['actual_tax']
                    cum_special = h['cum_special_ded'] or 0
                
                tax_table_rows[name] = {
                    'name': name,
                    'id_number': row['id_number'],
                    'cum_special': cum_special,
                    'taxable': taxable_map,
                    'tax': tax_map,
                }
                order.append(name)
            
            return {
                'months': sorted(all_months),
                'rows': tax_table_rows,
                'order': order,
            }

"""人员档案数据库 - 独立于Excel的人员信息管理系统"""
import sqlite3
import json
from datetime import datetime
from pathlib import Path
from typing import Optional

DB_DIR = Path(__file__).parent.parent / 'db'
DB_PATH = DB_DIR / 'hr_engine.db'


class EmployeeDB:
    """人员档案数据库管理类"""
    
    def __init__(self, db_path: str = None):
        self.db_path = db_path or DB_PATH
        self._init_db()
    
    def _init_db(self):
        """初始化数据库表结构"""
        DB_DIR.mkdir(parents=True, exist_ok=True)
        
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("PRAGMA journal_mode=WAL")
            conn.executescript("""
                -- 人员主表
                CREATE TABLE IF NOT EXISTS employees (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    name TEXT NOT NULL,
                    id_number TEXT UNIQUE,
                    gender TEXT,
                    age INTEGER,
                    phone TEXT,
                    bank_card TEXT,
                    bank_name TEXT,
                    
                    -- 社保信息
                    ss_type TEXT,
                    ss_category TEXT,
                    ss_fee REAL,
                    
                    -- 税务信息（专项附加扣除）
                    special_deduction REAL DEFAULT 0,
                    ded_children REAL DEFAULT 0,
                    ded_elderly REAL DEFAULT 0,
                    ded_loan REAL DEFAULT 0,
                    ded_rent REAL DEFAULT 0,
                    ded_edu REAL DEFAULT 0,
                    ded_baby REAL DEFAULT 0,
                    
                    -- 状态信息
                    status TEXT DEFAULT '在职',
                    hire_date TEXT,
                    leave_date TEXT,
                    
                    -- 时间戳
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    updated_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    
                    UNIQUE(name, id_number)
                );
                
                -- 月度工资记录表（支持多次发放）
                CREATE TABLE IF NOT EXISTS salary_records (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    employee_id INTEGER,
                    client TEXT DEFAULT '',
                    year_month TEXT NOT NULL,
                    pay_batch INTEGER DEFAULT 1,
                    pay_type TEXT DEFAULT '正常工资',
                    pretax_salary REAL,
                    taxable_salary REAL,
                    special_deduction REAL,
                    calculated_tax REAL,
                    actual_tax REAL,
                    real_pay REAL,
                    month_num INTEGER,
                    cum_taxable REAL,
                    cum_paid REAL,
                    source TEXT,
                    is_merged BOOLEAN DEFAULT 0,
                    pay_date TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,

                    FOREIGN KEY (employee_id) REFERENCES employees(id),
                    UNIQUE(employee_id, year_month, pay_batch, pay_type)
                );
                
                -- 人员变更日志表
                CREATE TABLE IF NOT EXISTS employee_changes (
                    id INTEGER PRIMARY KEY AUTOINCREMENT,
                    employee_id INTEGER,
                    change_type TEXT,
                    old_values TEXT,
                    new_values TEXT,
                    source_file TEXT,
                    created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                    
                    FOREIGN KEY (employee_id) REFERENCES employees(id)
                );
                
                -- 索引优化
                CREATE INDEX IF NOT EXISTS idx_emp_name ON employees(name);
                CREATE INDEX IF NOT EXISTS idx_emp_id_number ON employees(id_number);
                CREATE INDEX IF NOT EXISTS idx_emp_status ON employees(status);
                CREATE INDEX IF NOT EXISTS idx_emp_ss_type ON employees(ss_type);
                CREATE INDEX IF NOT EXISTS idx_salary_ym ON salary_records(year_month);
                CREATE INDEX IF NOT EXISTS idx_salary_emp ON salary_records(employee_id);
            """)
            self._migrate_salary_records_schema(conn)

    def _migrate_salary_records_schema(self, conn):
        columns = {
            row[1]
            for row in conn.execute("PRAGMA table_info(salary_records)").fetchall()
        }
        if 'client' not in columns:
            conn.execute("ALTER TABLE salary_records ADD COLUMN client TEXT DEFAULT ''")
        if self._salary_records_unique_needs_client(conn):
            self._rebuild_salary_records_table(conn)
        conn.execute(
            "CREATE INDEX IF NOT EXISTS idx_salary_client_ym ON salary_records(client, year_month)"
        )

    def _salary_records_unique_needs_client(self, conn) -> bool:
        for row in conn.execute("PRAGMA index_list(salary_records)").fetchall():
            if not row[2]:
                continue
            cols = [
                info[2]
                for info in conn.execute(f"PRAGMA index_info({row[1]})").fetchall()
            ]
            if cols == ['employee_id', 'client', 'year_month', 'pay_batch', 'pay_type']:
                return False
        return True

    def _rebuild_salary_records_table(self, conn):
        conn.executescript("""
            CREATE TABLE IF NOT EXISTS salary_records_new (
                id INTEGER PRIMARY KEY AUTOINCREMENT,
                employee_id INTEGER,
                client TEXT DEFAULT '',
                year_month TEXT NOT NULL,
                pay_batch INTEGER DEFAULT 1,
                pay_type TEXT DEFAULT '姝ｅ父宸ヨ祫',
                pretax_salary REAL,
                taxable_salary REAL,
                special_deduction REAL,
                calculated_tax REAL,
                actual_tax REAL,
                real_pay REAL,
                month_num INTEGER,
                cum_taxable REAL,
                cum_paid REAL,
                source TEXT,
                is_merged BOOLEAN DEFAULT 0,
                pay_date TEXT,
                created_at TEXT DEFAULT CURRENT_TIMESTAMP,
                FOREIGN KEY (employee_id) REFERENCES employees(id),
                UNIQUE(employee_id, client, year_month, pay_batch, pay_type)
            );

            INSERT OR REPLACE INTO salary_records_new (
                id, employee_id, client, year_month, pay_batch, pay_type,
                pretax_salary, taxable_salary, special_deduction, calculated_tax,
                actual_tax, real_pay, month_num, cum_taxable, cum_paid, source,
                is_merged, pay_date, created_at
            )
            SELECT
                id, employee_id, COALESCE(client, ''), year_month, pay_batch, pay_type,
                pretax_salary, taxable_salary, special_deduction, calculated_tax,
                actual_tax, real_pay, month_num, cum_taxable, cum_paid, source,
                is_merged, pay_date, created_at
            FROM salary_records;

            DROP TABLE salary_records;
            ALTER TABLE salary_records_new RENAME TO salary_records;
        """)
    
    def _row_to_dict(self, row) -> dict:
        """将sqlite Row转换为dict"""
        if row is None:
            return None
        if isinstance(row, sqlite3.Row):
            return dict(row)
        return row
    
    def find_by_id_number(self, id_number: str) -> Optional[dict]:
        """按身份证号查找人员"""
        if not id_number:
            return None
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.execute(
                "SELECT * FROM employees WHERE id_number = ?", 
                (str(id_number).strip(),)
            )
            return self._row_to_dict(cursor.fetchone())
    
    def find_by_name(self, name: str) -> list:
        """按姓名查找所有人员"""
        if not name:
            return []
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.execute(
                "SELECT * FROM employees WHERE name = ?", 
                (name.strip(),)
            )
            return [self._row_to_dict(row) for row in cursor.fetchall()]
    
    def find_active_by_name(self, name: str) -> Optional[dict]:
        """按姓名查找在职人员（优先匹配）"""
        if not name:
            return None
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.execute(
                "SELECT * FROM employees WHERE name = ? AND status = '在职' "
                "ORDER BY (id_number IS NOT NULL AND TRIM(id_number) <> '') DESC, updated_at DESC LIMIT 1",
                (name.strip(),)
            )
            return self._row_to_dict(cursor.fetchone())
    
    def get_by_id(self, employee_id: int) -> Optional[dict]:
        """按ID获取人员信息"""
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.execute(
                "SELECT * FROM employees WHERE id = ?", 
                (employee_id,)
            )
            return self._row_to_dict(cursor.fetchone())
    
    def create(self, data: dict) -> dict:
        """创建新人员记录"""
        with sqlite3.connect(self.db_path) as conn:
            cursor = conn.execute("""
                INSERT OR IGNORE INTO employees (
                    name, id_number, gender, age, phone, bank_card, bank_name,
                    ss_type, ss_category, ss_fee,
                    special_deduction, ded_children, ded_elderly, ded_loan,
                    ded_rent, ded_edu, ded_baby,
                    status, hire_date
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                data.get('name', '').strip(),
                str(data.get('id_number', '')).strip(),
                data.get('gender'),
                data.get('age'),
                str(data.get('phone', '')).strip(),
                str(data.get('bank_card', '')).strip(),
                data.get('bank') or data.get('bank_name'),
                data.get('ss_type'),
                data.get('ss_category'),
                data.get('ss_fee'),
                data.get('ded_total', 0) or data.get('special_deduction', 0),
                data.get('ded_children', 0),
                data.get('ded_elderly', 0),
                data.get('ded_loan', 0),
                data.get('ded_rent', 0),
                data.get('ded_edu', 0),
                data.get('ded_baby', 0),
                data.get('status', '在职'),
                data.get('hire_date')
            ))
            
            if cursor.rowcount > 0:
                emp_id = cursor.lastrowid
                self._log_change(emp_id, 'create', None, data, data.get('source_file'))
                return self.get_by_id(emp_id)
            else:
                # 已存在，返回现有记录
                return self.find_by_id_number(data.get('id_number')) or \
                       self.find_active_by_name(data.get('name'))
    
    def update(self, employee_id: int, data: dict) -> dict:
        """更新人员信息（只更新非空字段）"""
        with sqlite3.connect(self.db_path) as conn:
            # 获取旧值用于日志
            old = self.get_by_id(employee_id)
            if not old:
                raise ValueError(f"人员ID {employee_id} 不存在")
            
            # 只更新提供的非空字段
            updates = []
            params = []
            
            field_mapping = {
                'gender': data.get('gender'),
                'age': data.get('age'),
                'phone': data.get('phone'),
                'bank_card': data.get('bank_card'),
                'bank_name': data.get('bank') or data.get('bank_name'),
                'ss_type': data.get('ss_type'),
                'special_deduction': data.get('ded_total') or data.get('special_deduction'),
                'ded_children': data.get('ded_children'),
                'ded_elderly': data.get('ded_elderly'),
                'ded_loan': data.get('ded_loan'),
                'ded_rent': data.get('ded_rent'),
                'ded_edu': data.get('ded_edu'),
                'ded_baby': data.get('ded_baby'),
                'status': data.get('status'),
                'hire_date': data.get('hire_date'),
                'leave_date': data.get('leave_date'),
            }
            
            for field, value in field_mapping.items():
                if value is not None and value != '':
                    updates.append(f"{field} = ?")
                    params.append(value)
            
            if updates:
                updates.append("updated_at = CURRENT_TIMESTAMP")
                params.append(employee_id)
                
                sql = f"UPDATE employees SET {', '.join(updates)} WHERE id = ?"
                conn.execute(sql, params)
                
                # 记录变更
                self._log_change(employee_id, 'update', old, data, data.get('source_file'))
            
            return self.get_by_id(employee_id)
    
    def upsert(self, data: dict) -> dict:
        """智能插入或更新：先查找，存在则更新，不存在则创建"""
        # 策略1：按身份证查找
        if data.get('id_number'):
            existing = self.find_by_id_number(data['id_number'])
            if existing:
                return self.update(existing['id'], data)
        
        # 策略2：按姓名+手机查找
        if data.get('name') and data.get('phone'):
            candidates = self.find_by_name(data['name'])
            for c in candidates:
                if c.get('phone') == data['phone']:
                    return self.update(c['id'], data)
        
        # 策略3：按姓名+银行卡查找
        if data.get('name') and data.get('bank_card'):
            candidates = self.find_by_name(data['name'])
            for c in candidates:
                if c.get('bank_card') == data['bank_card']:
                    return self.update(c['id'], data)
        
        # 策略4：按姓名查找（可能有重名风险，但总比丢失数据好）
        if data.get('name'):
            existing = self.find_active_by_name(data['name'])
            if existing:
                return self.update(existing['id'], data)
        
        # 都不匹配，创建新记录
        return self.create(data)
    
    def list_all(self, status: str = None, ss_type: str = None, 
                 page: int = 1, size: int = 50) -> dict:
        """查询人员列表（分页）"""
        offset = (page - 1) * size
        conditions = []
        params = []
        
        if status:
            conditions.append("status = ?")
            params.append(status)
        if ss_type:
            conditions.append("ss_type LIKE ?")
            params.append(f"%{ss_type}%")
        
        where_sql = "WHERE " + " AND ".join(conditions) if conditions else ""
        
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            
            # 查询总数
            count_cursor = conn.execute(
                f"SELECT COUNT(*) FROM employees {where_sql}", params
            )
            total = count_cursor.fetchone()[0]
            
            # 查询数据
            cursor = conn.execute(
                f"SELECT * FROM employees {where_sql} ORDER BY id DESC LIMIT ? OFFSET ?",
                params + [size, offset]
            )
            rows = [self._row_to_dict(row) for row in cursor.fetchall()]
            
            return {
                'total': total,
                'page': page,
                'size': size,
                'data': rows
            }
    
    def search(self, keyword: str, page: int = 1, size: int = 50) -> dict:
        """搜索人员（姓名/身份证/手机号）"""
        offset = (page - 1) * size
        like = f"%{keyword}%"
        
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            
            # 总数
            count_cursor = conn.execute(
                """SELECT COUNT(*) FROM employees 
                   WHERE name LIKE ? OR id_number LIKE ? OR phone LIKE ?""",
                (like, like, like)
            )
            total = count_cursor.fetchone()[0]
            
            # 数据
            cursor = conn.execute(
                """SELECT * FROM employees 
                   WHERE name LIKE ? OR id_number LIKE ? OR phone LIKE ?
                   ORDER BY id DESC LIMIT ? OFFSET ?""",
                (like, like, like, size, offset)
            )
            rows = [self._row_to_dict(row) for row in cursor.fetchall()]
            
            return {
                'total': total,
                'page': page,
                'size': size,
                'data': rows
            }
    
    def add_salary_record(self, employee_id: int, year_month: str, data: dict):
        """添加月度工资记录（支持多次发放）
        
        Args:
            employee_id: 员工ID
            year_month: 年月（如202502）
            data: 工资数据字典
                - pay_batch: 发放批次（1, 2, 3...）
                - pay_type: 工资类型（正常工资/奖金/补贴/加班费等）
                - pretax_salary: 应发工资
                - taxable_salary: 应税工资
                - pay_date: 发放日期
                - source: 数据来源
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.execute("""
                INSERT OR REPLACE INTO salary_records (
                    employee_id, client, year_month, pay_batch, pay_type,
                    pretax_salary, taxable_salary,
                    special_deduction, calculated_tax, actual_tax, real_pay,
                    month_num, cum_taxable, cum_paid, source, pay_date
                ) VALUES (?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?, ?)
            """, (
                employee_id, data.get('client', ''), year_month,
                data.get('pay_batch', 1),
                data.get('pay_type', '正常工资'),
                data.get('pretax'), data.get('taxable'),
                data.get('special_deduction') or data.get('ded_total', 0),
                data.get('calculated_tax') or data.get('system_tax'),
                data.get('actual_tax'),
                data.get('real_pay'),
                data.get('month_num'),
                data.get('cum_taxable'),
                data.get('cum_paid'),
                data.get('source', '系统'),
                data.get('pay_date')
            ))

    def get_merged_salary(self, employee_id: int, year_month: str, client: str = None) -> Optional[dict]:
        """获取合并后的工资记录（多次发放汇总）
        
        Args:
            employee_id: 员工ID
            year_month: 年月
            
        Returns:
            合并后的工资数据字典
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            sql = """
                SELECT 
                    employee_id,
                    year_month,
                    SUM(pretax_salary) as pretax_salary,
                    SUM(taxable_salary) as taxable_salary,
                    COUNT(*) as pay_count,
                    GROUP_CONCAT(DISTINCT pay_type) as pay_types,
                    GROUP_CONCAT(pay_batch) as batches,
                    MAX(pay_date) as last_pay_date
                FROM salary_records
                WHERE employee_id = ? AND year_month = ?
            """
            params = [employee_id, year_month]
            if client:
                sql += " AND client = ?"
                params.append(client)
            sql += " GROUP BY employee_id, year_month"
            cursor = conn.execute(sql, params)
            
            row = cursor.fetchone()
            if not row:
                return None
                
            return {
                'employee_id': row['employee_id'],
                'year_month': row['year_month'],
                'pretax_salary': row['pretax_salary'] or 0,
                'taxable_salary': row['taxable_salary'] or 0,
                'pay_count': row['pay_count'],
                'pay_types': row['pay_types'],
                'batches': row['batches'],
                'last_pay_date': row['last_pay_date'],
            }

    def get_monthly_salary_details(self, employee_id: int, year_month: str, client: str = None) -> list:
        """获取某员工某月的所有发放明细
        
        Args:
            employee_id: 员工ID
            year_month: 年月
            
        Returns:
            发放明细列表
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            sql = """
                SELECT * FROM salary_records
                WHERE employee_id = ? AND year_month = ?
            """
            params = [employee_id, year_month]
            if client:
                sql += " AND client = ?"
                params.append(client)
            sql += " ORDER BY pay_batch, pay_type"
            cursor = conn.execute(sql, params)
            
            return [dict(row) for row in cursor.fetchall()]

    def merge_monthly_salaries(self, year_month: str, client: str = None) -> dict:
        """合并指定月份的所有工资记录
        
        为每个员工生成一条合并记录（is_merged=1）
        
        Returns:
            合并结果统计
        """
        with sqlite3.connect(self.db_path) as conn:
            # 先删除已有的合并记录
            delete_sql = """
                DELETE FROM salary_records 
                WHERE year_month = ? AND is_merged = 1
            """
            delete_params = [year_month]
            if client:
                delete_sql += " AND client = ?"
                delete_params.append(client)
            conn.execute(delete_sql, delete_params)
            
            # 插入合并记录
            insert_sql = """
                INSERT INTO salary_records (
                    employee_id, client, year_month, pay_batch, pay_type,
                    pretax_salary, taxable_salary,
                    is_merged, source
                )
                SELECT 
                    employee_id,
                    client,
                    year_month,
                    0 as pay_batch,
                    '合并工资' as pay_type,
                    SUM(pretax_salary),
                    SUM(taxable_salary),
                    1 as is_merged,
                    '系统合并' as source
                FROM salary_records
                WHERE year_month = ? AND is_merged = 0
                GROUP BY employee_id, client, year_month
            """
            insert_params = [year_month]
            if client:
                insert_sql = insert_sql.replace(
                    "WHERE year_month = ? AND is_merged = 0",
                    "WHERE year_month = ? AND is_merged = 0 AND client = ?"
                )
                insert_params.append(client)
            conn.execute(insert_sql, insert_params)
            
            return {'merged_count': conn.execute("SELECT changes()").fetchone()[0]}

    def get_all_merged_salaries(self, year_month: str, client: str = None) -> list:
        """获取指定月份所有员工的合并工资记录
        
        Args:
            year_month: 年月
            
        Returns:
            合并工资记录列表
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            sql = """
                SELECT sr.*, e.name, e.id_number, e.phone, e.bank_card, e.bank_name
                FROM salary_records sr
                JOIN employees e ON sr.employee_id = e.id
                WHERE sr.year_month = ? AND sr.is_merged = 1
            """
            params = [year_month]
            if client:
                sql += " AND sr.client = ?"
                params.append(client)
            sql += " ORDER BY e.id"
            cursor = conn.execute(sql, params)
            
            return [dict(row) for row in cursor.fetchall()]

    def get_pay_batches(self, year_month: str, client: str = None) -> list:
        """获取指定月份的所有发放批次信息
        
        Args:
            year_month: 年月
            
        Returns:
            批次列表 [{'batch': 1, 'pay_type': '正常工资', 'count': 150, 'total': 1000000}, ...]
        """
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            sql = """
                SELECT 
                    pay_batch as batch,
                    pay_type,
                    COUNT(DISTINCT employee_id) as count,
                    SUM(pretax_salary) as total_pretax,
                    SUM(taxable_salary) as total_taxable,
                    MIN(pay_date) as first_date,
                    MAX(pay_date) as last_date
                FROM salary_records
                WHERE year_month = ? AND is_merged = 0
            """
            params = [year_month]
            if client:
                sql += " AND client = ?"
                params.append(client)
            sql += """
                GROUP BY pay_batch, pay_type
                ORDER BY pay_batch, pay_type
            """
            cursor = conn.execute(sql, params)
            
            return [dict(row) for row in cursor.fetchall()]
    
    def get_salary_history(self, employee_id: int, client: str = None) -> list:
        """获取人员工资历史"""
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            sql = "SELECT * FROM salary_records WHERE employee_id = ?"
            params = [employee_id]
            if client:
                sql += " AND client = ?"
                params.append(client)
            sql += " ORDER BY year_month DESC"
            cursor = conn.execute(sql, params)
            return [self._row_to_dict(row) for row in cursor.fetchall()]
    
    def get_change_history(self, employee_id: int) -> list:
        """获取人员变更历史"""
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            cursor = conn.execute(
                "SELECT * FROM employee_changes WHERE employee_id = ? ORDER BY created_at DESC",
                (employee_id,)
            )
            return [self._row_to_dict(row) for row in cursor.fetchall()]
    
    def get_statistics(self, year_month: str = None) -> dict:
        """获取人员统计信息"""
        with sqlite3.connect(self.db_path) as conn:
            conn.row_factory = sqlite3.Row
            
            # 总人数（按状态）
            status_cursor = conn.execute(
                "SELECT status, COUNT(*) as count FROM employees GROUP BY status"
            )
            status_stats = {row['status']: row['count'] for row in status_cursor.fetchall()}
            
            # 社保类型分布
            ss_cursor = conn.execute(
                "SELECT ss_type, COUNT(*) as count FROM employees WHERE ss_type IS NOT NULL GROUP BY ss_type"
            )
            ss_stats = {row['ss_type']: row['count'] for row in ss_cursor.fetchall()}
            
            # 指定月份有工资记录的人数
            if year_month:
                ym_cursor = conn.execute(
                    "SELECT COUNT(DISTINCT employee_id) as count FROM salary_records WHERE year_month = ? AND is_merged = 0",
                    (year_month,)
                )
                ym_count = ym_cursor.fetchone()['count']
            else:
                ym_count = None
            
            return {
                'status': status_stats,
                'ss_type': ss_stats,
                'year_month_count': ym_count
            }
    
    def _log_change(self, employee_id: int, change_type: str, 
                    old_data: dict, new_data: dict, source_file: str = None):
        """记录变更日志"""
        try:
            # 使用独立连接避免锁定
            conn = sqlite3.connect(self.db_path, timeout=10)
            conn.execute("""
                INSERT INTO employee_changes (
                    employee_id, change_type, old_values, new_values, source_file
                ) VALUES (?, ?, ?, ?, ?)
            """, (
                employee_id,
                change_type,
                json.dumps(old_data, ensure_ascii=False, default=str) if old_data else None,
                json.dumps(new_data, ensure_ascii=False, default=str) if new_data else None,
                source_file
            ))
            conn.commit()
            conn.close()
        except Exception as e:
            # 日志记录失败不应影响主流程
            print(f"变更日志记录失败: {e}")

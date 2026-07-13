"""清空 hr_engine.db 的所有业务数据（保留表结构与索引）

用法：
  python clear_database.py                 # 交互确认后清空
  python clear_database.py --yes           # 跳过确认直接清空
  python clear_database.py --dry-run       # 只打印当前各表记录数
  python clear_database.py --db 其他路径.db # 指定数据库文件
  python clear_database.py --yes --vacuum  # 清空后执行 VACUUM 回收空间

注意：
  1. 只 DELETE 数据，不 DROP 表，不改动 schema，可安全回退（只要有备份）。
  2. 会同时重置 sqlite_sequence，让 AUTOINCREMENT 从 1 重新开始。
  3. 执行前会自动备份到 db/backup/hr_engine_YYYYmmdd_HHMMSS.db，除非 --no-backup。
"""
from __future__ import annotations

import argparse
import shutil
import sqlite3
import sys
from datetime import datetime
from pathlib import Path

# 与 core/employee_db.py、core/tax_record_db.py 保持一致
DEFAULT_DB_PATH = Path(__file__).parent / "db" / "hr_engine.db"

# 需要清空的业务表（按外键依赖顺序：子表在前，主表在后）
BUSINESS_TABLES = [
    # tax_record_db
    "monthly_tax_records",
    "ss_type_history",
    "client_configs",
    "monthly_summaries",
    # employee_db
    "employee_changes",
    "salary_records",
    "employees",
]


def get_existing_tables(conn: sqlite3.Connection) -> set[str]:
    cur = conn.execute(
        "SELECT name FROM sqlite_master WHERE type = 'table' AND name NOT LIKE 'sqlite_%'"
    )
    return {row[0] for row in cur.fetchall()}


def count_rows(conn: sqlite3.Connection, table: str) -> int:
    try:
        return conn.execute(f"SELECT COUNT(*) FROM {table}").fetchone()[0]
    except sqlite3.OperationalError:
        return -1


def show_current_counts(conn: sqlite3.Connection, tables: list[str]) -> None:
    print("当前各表记录数：")
    print("-" * 40)
    for t in tables:
        c = count_rows(conn, t)
        label = f"{c:>10}" if c >= 0 else "     (缺失)"
        print(f"  {t:<25} {label}")
    print("-" * 40)


def backup_database(db_path: Path) -> Path:
    backup_dir = db_path.parent / "backup"
    backup_dir.mkdir(parents=True, exist_ok=True)
    stamp = datetime.now().strftime("%Y%m%d_%H%M%S")
    dst = backup_dir / f"{db_path.stem}_{stamp}{db_path.suffix}"
    shutil.copy2(db_path, dst)
    # 顺带复制 WAL/SHM（若存在）保证备份点一致
    for suffix in ("-wal", "-shm"):
        side = db_path.with_name(db_path.name + suffix)
        if side.exists():
            shutil.copy2(side, dst.with_name(dst.name + suffix))
    return dst


def clear_database(
    db_path: Path,
    assume_yes: bool = False,
    dry_run: bool = False,
    do_vacuum: bool = False,
    do_backup: bool = True,
) -> int:
    if not db_path.exists():
        print(f"[错误] 数据库文件不存在：{db_path}")
        return 1

    print(f"目标数据库：{db_path}")
    conn = sqlite3.connect(str(db_path))
    try:
        existing = get_existing_tables(conn)
        targets = [t for t in BUSINESS_TABLES if t in existing]
        missing = [t for t in BUSINESS_TABLES if t not in existing]

        show_current_counts(conn, BUSINESS_TABLES)
        if missing:
            print(f"[提示] 以下表不存在，将跳过：{', '.join(missing)}")

        if dry_run:
            print("[dry-run] 未执行任何删除。")
            return 0

        total = sum(max(count_rows(conn, t), 0) for t in targets)
        if total == 0:
            print("所有业务表已为空，无需清空。")
            return 0

        if not assume_yes:
            print()
            print(f"即将清空 {len(targets)} 张业务表，共 {total} 条记录。")
            print("此操作不可逆（除非使用备份恢复）。")
            answer = input("确认清空？输入 'YES' 继续：").strip()
            if answer != "YES":
                print("已取消。")
                return 2

        if do_backup:
            backup_path = backup_database(db_path)
            print(f"已备份到：{backup_path}")

        with conn:  # 事务
            conn.execute("PRAGMA foreign_keys = OFF")
            for t in targets:
                conn.execute(f"DELETE FROM {t}")
                print(f"  已清空 {t}")
            # 重置 AUTOINCREMENT 计数
            if "sqlite_sequence" in get_existing_tables(conn):
                conn.execute(
                    "DELETE FROM sqlite_sequence WHERE name IN ("
                    + ",".join("?" * len(targets))
                    + ")",
                    targets,
                )
            conn.execute("PRAGMA foreign_keys = ON")

        if do_vacuum:
            print("执行 VACUUM 回收空间……")
            conn.execute("VACUUM")

        print()
        print("清空完成。清空后：")
        show_current_counts(conn, BUSINESS_TABLES)
        return 0
    finally:
        conn.close()


def parse_args(argv: list[str] | None = None) -> argparse.Namespace:
    p = argparse.ArgumentParser(description="清空 hr_engine.db 业务数据")
    p.add_argument("--db", type=Path, default=DEFAULT_DB_PATH, help="数据库文件路径")
    p.add_argument("-y", "--yes", action="store_true", help="跳过交互确认")
    p.add_argument("--dry-run", action="store_true", help="只显示记录数，不执行删除")
    p.add_argument("--vacuum", action="store_true", help="清空后执行 VACUUM")
    p.add_argument("--no-backup", action="store_true", help="不自动备份（默认会备份到 db/backup/）")
    return p.parse_args(argv)


def main(argv: list[str] | None = None) -> int:
    args = parse_args(argv)
    return clear_database(
        db_path=args.db,
        assume_yes=args.yes,
        dry_run=args.dry_run,
        do_vacuum=args.vacuum,
        do_backup=not args.no_backup,
    )


if __name__ == "__main__":
    sys.exit(main())

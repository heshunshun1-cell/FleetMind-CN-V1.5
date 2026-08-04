"""
FleetMind-CN V1 数据库初始化脚本

作用：
1. 找到 sql/schema.sql
2. 创建 data/database 文件夹
3. 创建 fleetmind_cn.db
4. 执行 schema.sql 中的建表语句
5. 检查数据库中是否成功创建表
"""

import sqlite3
from pathlib import Path


# ============================================================
# 1. 项目路径配置
# ============================================================

# 当前文件位置：
# FleetMind-CN-V1/app/db/init_db.py
CURRENT_FILE = Path(__file__).resolve()

# 项目根目录：
# FleetMind-CN-V1/
PROJECT_ROOT = CURRENT_FILE.parents[2]

# SQL 建表文件路径
SCHEMA_PATH = PROJECT_ROOT / "sql" / "schema.sql"

# 数据库保存目录
DATABASE_DIR = PROJECT_ROOT / "data" / "database"

# SQLite 数据库文件路径
DATABASE_PATH = DATABASE_DIR / "fleetmind_cn.db"


# ============================================================
# 2. 初始化数据库
# ============================================================

def init_database() -> None:
    """
    根据 schema.sql 创建 SQLite 数据库和数据表。
    """

    # 检查 schema.sql 是否存在
    if not SCHEMA_PATH.exists():
        raise FileNotFoundError(
            f"没有找到数据库结构文件：{SCHEMA_PATH}"
        )

    # 如果 data/database 文件夹不存在，就自动创建
    DATABASE_DIR.mkdir(parents=True, exist_ok=True)

    # 读取完整 SQL 建表代码
    schema_sql = SCHEMA_PATH.read_text(encoding="utf-8")

    # 连接 SQLite 数据库
    # 如果数据库不存在，SQLite 会自动创建
    connection = sqlite3.connect(DATABASE_PATH)

    try:
        # SQLite 默认不会自动开启外键约束
        connection.execute("PRAGMA foreign_keys = ON;")

        # 执行 schema.sql 中的所有 SQL 语句
        connection.executescript(schema_sql)

        # 提交数据库修改
        connection.commit()

        print("=" * 60)
        print("FleetMind-CN V1 数据库初始化成功")
        print(f"数据库位置：{DATABASE_PATH}")
        print("=" * 60)

        show_created_tables(connection)

    except sqlite3.Error as error:
        # 如果执行过程中发生错误，撤销本次修改
        connection.rollback()

        print("数据库初始化失败。")
        print(f"错误信息：{error}")

        raise

    finally:
        # 无论成功还是失败，都关闭数据库连接
        connection.close()


# ============================================================
# 3. 检查已经创建的数据表
# ============================================================

def show_created_tables(connection: sqlite3.Connection) -> None:
    """
    查询并显示当前数据库中的所有业务表。
    """

    query = """
    SELECT name
    FROM sqlite_master
    WHERE type = 'table'
      AND name NOT LIKE 'sqlite_%'
    ORDER BY name;
    """

    cursor = connection.execute(query)
    tables = cursor.fetchall()

    print("当前数据库中的数据表：")

    if not tables:
        print("- 暂时没有数据表")
        return

    for table in tables:
        print(f"- {table[0]}")


# ============================================================
# 4. 程序入口
# ============================================================

if __name__ == "__main__":
    init_database()
"""
FleetMind-CN V1 数据库连接模块

作用：
1. 统一管理 SQLite 数据库路径
2. 创建数据库连接
3. 开启外键约束
4. 让查询结果可以通过字段名读取
"""

import sqlite3
from pathlib import Path


# ============================================================
# 1. 项目路径
# ============================================================

# 当前文件：
# FleetMind-CN-V1/app/db/database.py
CURRENT_FILE = Path(__file__).resolve()

# 项目根目录：
# FleetMind-CN-V1/
PROJECT_ROOT = CURRENT_FILE.parents[2]

# SQLite 数据库路径
DATABASE_PATH = (
    PROJECT_ROOT
    / "data"
    / "database"
    / "fleetmind_cn.db"
)


# ============================================================
# 2. 创建数据库连接
# ============================================================

def get_connection() -> sqlite3.Connection:
    """
    创建并返回 SQLite 数据库连接。

    sqlite3.Row 的作用：
    查询结果既可以使用数字下标读取，
    也可以使用字段名读取。

    例如：
    row["vehicle_plate"]
    """

    if not DATABASE_PATH.exists():
        raise FileNotFoundError(
            f"没有找到数据库文件：{DATABASE_PATH}\n"
            "请先运行：python3 app/db/init_db.py"
        )

    connection = sqlite3.connect(DATABASE_PATH)

    # 允许通过字段名称读取查询结果
    connection.row_factory = sqlite3.Row

    # 每次连接数据库都开启外键约束
    connection.execute("PRAGMA foreign_keys = ON;")

    return connection


# ============================================================
# 3. 测试数据库连接
# ============================================================

def test_connection() -> None:
    """
    测试数据库是否能够正常连接，
    并显示当前数据库中的数据表。
    """

    connection = get_connection()

    try:
        query = """
        SELECT name
        FROM sqlite_master
        WHERE type = 'table'
          AND name NOT LIKE 'sqlite_%'
        ORDER BY name;
        """

        rows = connection.execute(query).fetchall()

        print("=" * 60)
        print("FleetMind-CN V1 数据库连接成功")
        print(f"数据库位置：{DATABASE_PATH}")
        print("=" * 60)

        print("当前数据表：")

        for row in rows:
            print(f"- {row['name']}")

    finally:
        connection.close()


# ============================================================
# 4. 程序入口
# ============================================================

if __name__ == "__main__":
    test_connection()
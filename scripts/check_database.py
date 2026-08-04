"""
FleetMind-CN V1 数据库验收脚本

作用：
1. 检查四张核心表的数据数量
2. 检查数据覆盖的年月范围
3. 检查每个月的经营记录数量
4. 检查是否存在孤立记录
5. 检查收入、支出、利润之间是否一致
6. 显示带质量标记的数据
"""

from database import get_connection


# ============================================================
# 1. 显示基础统计
# ============================================================

def show_basic_statistics(connection) -> None:
    """
    显示数据库中的基础数据数量。
    """

    print("\n一、基础数据统计")
    print("-" * 60)

    tables = {
        "车辆数量": "vehicles",
        "驾驶员数量": "drivers",
        "月度人车关系数量": "driver_vehicle_assignments",
        "月度经营记录数量": "monthly_operations",
    }

    for label, table_name in tables.items():
        row = connection.execute(
            f"""
            SELECT COUNT(*) AS count
            FROM {table_name};
            """
        ).fetchone()

        print(f"{label}：{row['count']}")


# ============================================================
# 2. 检查年月范围
# ============================================================

def show_date_range(connection) -> None:
    """
    显示数据覆盖的最早月份和最晚月份。
    """

    print("\n二、数据时间范围")
    print("-" * 60)

    row = connection.execute(
        """
        SELECT
            MIN(
                printf('%04d-%02d', year, month)
            ) AS earliest_month,

            MAX(
                printf('%04d-%02d', year, month)
            ) AS latest_month,

            COUNT(
                DISTINCT printf('%04d-%02d', year, month)
            ) AS month_count

        FROM driver_vehicle_assignments;
        """
    ).fetchone()

    print(f"最早月份：{row['earliest_month']}")
    print(f"最晚月份：{row['latest_month']}")
    print(f"月份总数：{row['month_count']}")


# ============================================================
# 3. 显示每个月的记录数量
# ============================================================

def show_monthly_record_counts(connection) -> None:
    """
    按年月显示月度经营记录数量。
    """

    print("\n三、各月份经营记录数量")
    print("-" * 60)

    rows = connection.execute(
        """
        SELECT
            a.year,
            a.month,
            COUNT(o.operation_id) AS record_count

        FROM driver_vehicle_assignments AS a

        LEFT JOIN monthly_operations AS o
            ON a.assignment_id = o.assignment_id

        GROUP BY
            a.year,
            a.month

        ORDER BY
            a.year,
            a.month;
        """
    ).fetchall()

    for row in rows:
        record_month = (
            f"{row['year']}-{row['month']:02d}"
        )

        print(
            f"{record_month}："
            f"{row['record_count']} 条"
        )


# ============================================================
# 4. 检查孤立数据
# ============================================================

def check_orphan_records(connection) -> None:
    """
    检查外键关系是否完整。

    孤立记录是指：
    经营记录找不到对应人车关系，
    或人车关系找不到对应车辆。
    """

    print("\n四、关联关系检查")
    print("-" * 60)

    orphan_operations = connection.execute(
        """
        SELECT COUNT(*) AS count

        FROM monthly_operations AS o

        LEFT JOIN driver_vehicle_assignments AS a
            ON o.assignment_id = a.assignment_id

        WHERE a.assignment_id IS NULL;
        """
    ).fetchone()["count"]

    orphan_vehicles = connection.execute(
        """
        SELECT COUNT(*) AS count

        FROM driver_vehicle_assignments AS a

        LEFT JOIN vehicles AS v
            ON a.vehicle_id = v.vehicle_id

        WHERE v.vehicle_id IS NULL;
        """
    ).fetchone()["count"]

    orphan_drivers = connection.execute(
        """
        SELECT COUNT(*) AS count

        FROM driver_vehicle_assignments AS a

        LEFT JOIN drivers AS d
            ON a.driver_id = d.driver_id

        WHERE a.driver_id IS NOT NULL
          AND d.driver_id IS NULL;
        """
    ).fetchone()["count"]

    print(f"无对应人车关系的经营记录：{orphan_operations}")
    print(f"无对应车辆的人车关系：{orphan_vehicles}")
    print(f"无对应驾驶员的人车关系：{orphan_drivers}")

    if (
        orphan_operations == 0
        and orphan_vehicles == 0
        and orphan_drivers == 0
    ):
        print("关联关系检查通过。")


# ============================================================
# 5. 检查每条人车关系是否有经营记录
# ============================================================

def check_missing_operations(connection) -> None:
    """
    检查是否存在只有人车关系，
    但没有月度经营数据的记录。
    """

    print("\n五、经营记录完整性检查")
    print("-" * 60)

    missing_count = connection.execute(
        """
        SELECT COUNT(*) AS count

        FROM driver_vehicle_assignments AS a

        LEFT JOIN monthly_operations AS o
            ON a.assignment_id = o.assignment_id

        WHERE o.operation_id IS NULL;
        """
    ).fetchone()["count"]

    print(f"缺少经营数据的人车关系：{missing_count}")

    if missing_count == 0:
        print("每条月度人车关系都有对应经营记录。")


# ============================================================
# 6. 检查利润计算
# ============================================================

def check_profit_consistency(connection) -> None:
    """
    检查利润是否等于：
    分析收入 - 分析支出。

    允许一分钱以内的误差。
    """

    print("\n六、利润一致性检查")
    print("-" * 60)

    rows = connection.execute(
        """
        SELECT
            a.year,
            a.month,
            v.vehicle_plate,

            o.income_total_for_analysis_cents,
            o.expense_total_for_analysis_cents,
            o.profit_calculated_cents,

            (
                o.income_total_for_analysis_cents
                - o.expense_total_for_analysis_cents
            ) AS expected_profit_cents

        FROM monthly_operations AS o

        JOIN driver_vehicle_assignments AS a
            ON o.assignment_id = a.assignment_id

        JOIN vehicles AS v
            ON a.vehicle_id = v.vehicle_id

        WHERE
            o.income_total_for_analysis_cents IS NOT NULL
            AND o.expense_total_for_analysis_cents IS NOT NULL
            AND o.profit_calculated_cents IS NOT NULL

            AND ABS(
                o.profit_calculated_cents
                - (
                    o.income_total_for_analysis_cents
                    - o.expense_total_for_analysis_cents
                )
            ) > 1

        ORDER BY
            a.year,
            a.month,
            v.vehicle_plate;
        """
    ).fetchall()

    print(f"利润计算不一致记录：{len(rows)}")

    if not rows:
        print("利润计算检查通过。")
        return

    for row in rows[:10]:
        print(
            f"- {row['year']}-{row['month']:02d} "
            f"{row['vehicle_plate']}："
            f"数据库利润 {row['profit_calculated_cents']} 分，"
            f"预期利润 {row['expected_profit_cents']} 分"
        )

    if len(rows) > 10:
        print(f"其余 {len(rows) - 10} 条暂未显示。")


# ============================================================
# 7. 检查重复月度车辆记录
# ============================================================

def check_duplicate_vehicle_months(connection) -> None:
    """
    检查同一辆车同一个月是否存在重复记录。
    """

    print("\n七、同月同车重复检查")
    print("-" * 60)

    rows = connection.execute(
        """
        SELECT
            vehicle_id,
            year,
            month,
            COUNT(*) AS record_count

        FROM driver_vehicle_assignments

        GROUP BY
            vehicle_id,
            year,
            month

        HAVING COUNT(*) > 1;
        """
    ).fetchall()

    print(f"重复组合数量：{len(rows)}")

    if not rows:
        print("同月同车无重复记录。")


# ============================================================
# 8. 显示驾驶员状态
# ============================================================

def show_driver_status_summary(connection) -> None:
    """
    按驾驶员状态统计月度记录数量。
    """

    print("\n八、驾驶员状态统计")
    print("-" * 60)

    rows = connection.execute(
        """
        SELECT
            driver_status,
            COUNT(*) AS record_count

        FROM driver_vehicle_assignments

        GROUP BY driver_status

        ORDER BY record_count DESC;
        """
    ).fetchall()

    for row in rows:
        print(
            f"{row['driver_status']}："
            f"{row['record_count']} 条"
        )


# ============================================================
# 9. 显示质量标记记录
# ============================================================

def show_quality_flags(connection) -> None:
    """
    显示带数据质量标记的月度记录。
    """

    print("\n九、数据质量标记记录")
    print("-" * 60)

    rows = connection.execute(
        """
        SELECT
            a.year,
            a.month,
            v.vehicle_plate,
            a.driver_name_raw,
            a.driver_status,
            o.data_quality_flags

        FROM monthly_operations AS o

        JOIN driver_vehicle_assignments AS a
            ON o.assignment_id = a.assignment_id

        JOIN vehicles AS v
            ON a.vehicle_id = v.vehicle_id

        WHERE
            o.data_quality_flags IS NOT NULL
            AND trim(o.data_quality_flags) <> ''

        ORDER BY
            a.year,
            a.month,
            v.vehicle_plate;
        """
    ).fetchall()

    print(f"带质量标记记录：{len(rows)}")

    for row in rows:
        print(
            f"- {row['year']}-{row['month']:02d} "
            f"{row['vehicle_plate']} | "
            f"{row['driver_name_raw']} | "
            f"{row['driver_status']} | "
            f"{row['data_quality_flags']}"
        )


# ============================================================
# 10. 验收主程序
# ============================================================

def check_database() -> None:
    """
    执行完整数据库验收。
    """

    connection = get_connection()

    try:
        print("=" * 60)
        print("FleetMind-CN V1 数据库验收")
        print("=" * 60)

        show_basic_statistics(connection)
        show_date_range(connection)
        show_monthly_record_counts(connection)
        check_orphan_records(connection)
        check_missing_operations(connection)
        check_profit_consistency(connection)
        check_duplicate_vehicle_months(connection)
        show_driver_status_summary(connection)
        show_quality_flags(connection)

        print("\n" + "=" * 60)
        print("数据库验收执行完成")
        print("=" * 60)

    finally:
        connection.close()


# ============================================================
# 11. 程序入口
# ============================================================

if __name__ == "__main__":
    check_database()
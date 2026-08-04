"""
FleetMind-CN V1 主程序

当前功能：
1. 查看车辆列表
2. 查询车辆月度经营数据
3. 查询车辆年度经营汇总
4. 查询车队年度经营汇总
"""

from db.database import get_connection


# ============================================================
# 1. 显示格式工具
# ============================================================

def format_money(cents: int | None) -> str:
    """
    将数据库中的“分”转换为“元”。
    """

    if cents is None:
        return "暂无数据"

    return f"{cents / 100:,.2f} 元"


def format_number(value) -> str:
    """
    格式化普通数值。
    """

    if value is None:
        return "暂无数据"

    return f"{value:,.2f}"


def format_margin(value) -> str:
    """
    格式化利润率。

    如果数据库中保存的是 0.15，
    显示为 15%。

    如果数据库中保存的是 15，
    也显示为 15%。
    """

    if value is None:
        return "暂无数据"

    if -1 <= value <= 1:
        value *= 100

    return f"{value:.2f}%"


# ============================================================
# 2. 查看车辆列表
# ============================================================

def show_vehicle_list() -> None:
    """
    显示数据库中的全部车辆。
    """

    connection = get_connection()

    try:
        rows = connection.execute(
            """
            SELECT
                v.vehicle_plate,
                v.energy_type,
                v.status,
                COUNT(a.assignment_id) AS record_count

            FROM vehicles AS v

            LEFT JOIN driver_vehicle_assignments AS a
                ON v.vehicle_id = a.vehicle_id

            GROUP BY
                v.vehicle_id,
                v.vehicle_plate,
                v.energy_type,
                v.status

            ORDER BY v.vehicle_plate;
            """
        ).fetchall()

        print("\n" + "=" * 60)
        print(f"车辆列表，共 {len(rows)} 辆")
        print("=" * 60)

        for index, row in enumerate(rows, start=1):
            energy_type = row["energy_type"] or "未填写"

            print(
                f"{index:>2}. "
                f"{row['vehicle_plate']} | "
                f"能源类型：{energy_type} | "
                f"月度记录：{row['record_count']} 条"
            )

    finally:
        connection.close()


# ============================================================
# 3. 查询车辆月度经营数据
# ============================================================

def show_vehicle_month() -> None:
    """
    根据车牌号、年份和月份查询月度经营数据。
    """

    vehicle_plate = input("请输入车牌号：").strip()

    try:
        year = int(input("请输入年份：").strip())
        month = int(input("请输入月份：").strip())
    except ValueError:
        print("年份和月份必须是整数。")
        return

    if not 1 <= month <= 12:
        print("月份必须在 1 到 12 之间。")
        return

    connection = get_connection()

    try:
        row = connection.execute(
            """
            SELECT
                v.vehicle_plate,

                a.year,
                a.month,
                a.driver_name_raw,
                a.driver_status,

                o.long_trip_count,
                o.short_trip_count,

                (
                    COALESCE(o.long_trip_count, 0)
                    + COALESCE(o.short_trip_count, 0)
                ) AS total_trip_count,

                o.total_mileage_km,

                o.income_total_for_analysis_cents,
                o.expense_total_for_analysis_cents,
                o.profit_calculated_cents,
                o.profit_margin_calculated,

                o.data_quality_flags

            FROM monthly_operations AS o

            JOIN driver_vehicle_assignments AS a
                ON o.assignment_id = a.assignment_id

            JOIN vehicles AS v
                ON a.vehicle_id = v.vehicle_id

            WHERE v.vehicle_plate = ?
              AND a.year = ?
              AND a.month = ?;
            """,
            (
                vehicle_plate,
                year,
                month,
            ),
        ).fetchone()

        if row is None:
            print(
                f"\n没有找到 {vehicle_plate} "
                f"{year}-{month:02d} 的经营记录。"
            )
            return

        print("\n" + "=" * 60)
        print(
            f"{row['vehicle_plate']} "
            f"{row['year']}-{row['month']:02d} 月度经营数据"
        )
        print("=" * 60)

        print(f"驾驶员：{row['driver_name_raw'] or '暂无数据'}")
        print(f"驾驶员状态：{row['driver_status']}")
        print(f"长途趟数：{row['long_trip_count'] or 0}")
        print(f"短途趟数：{row['short_trip_count'] or 0}")
        print(f"总趟数：{row['total_trip_count']}")
        print(f"总里程：{format_number(row['total_mileage_km'])} KM")
        print(
            "分析收入："
            f"{format_money(row['income_total_for_analysis_cents'])}"
        )
        print(
            "分析支出："
            f"{format_money(row['expense_total_for_analysis_cents'])}"
        )
        print(
            "计算利润："
            f"{format_money(row['profit_calculated_cents'])}"
        )
        print(
            "利润率："
            f"{format_margin(row['profit_margin_calculated'])}"
        )

        quality_flags = row["data_quality_flags"]

        if quality_flags:
            print(f"数据质量标记：{quality_flags}")
        else:
            print("数据质量标记：无")

    finally:
        connection.close()


# ============================================================
# 4. 查询车辆年度经营汇总
# ============================================================

def show_vehicle_year() -> None:
    """
    查询指定车辆某一年的经营汇总。
    """

    vehicle_plate = input("请输入车牌号：").strip()

    try:
        year = int(input("请输入年份：").strip())
    except ValueError:
        print("年份必须是整数。")
        return

    connection = get_connection()

    try:
        row = connection.execute(
            """
            SELECT
                v.vehicle_plate,
                a.year,

                COUNT(o.operation_id) AS month_count,

                SUM(
                    COALESCE(o.long_trip_count, 0)
                ) AS long_trip_count,

                SUM(
                    COALESCE(o.short_trip_count, 0)
                ) AS short_trip_count,

                SUM(
                    COALESCE(o.long_trip_count, 0)
                    + COALESCE(o.short_trip_count, 0)
                ) AS total_trip_count,

                SUM(
                    COALESCE(o.total_mileage_km, 0)
                ) AS total_mileage_km,

                SUM(
                    COALESCE(
                        o.income_total_for_analysis_cents,
                        0
                    )
                ) AS income_cents,

                SUM(
                    COALESCE(
                        o.expense_total_for_analysis_cents,
                        0
                    )
                ) AS expense_cents,

                SUM(
                    COALESCE(
                        o.profit_calculated_cents,
                        0
                    )
                ) AS profit_cents,

                CASE
                    WHEN SUM(
                        COALESCE(
                            o.income_total_for_analysis_cents,
                            0
                        )
                    ) > 0
                    THEN
                        SUM(
                            COALESCE(
                                o.profit_calculated_cents,
                                0
                            )
                        ) * 100.0
                        /
                        SUM(
                            COALESCE(
                                o.income_total_for_analysis_cents,
                                0
                            )
                        )
                    ELSE NULL
                END AS profit_margin_percent,

                SUM(
                    CASE
                        WHEN o.profit_calculated_cents < 0
                        THEN 1
                        ELSE 0
                    END
                ) AS loss_month_count

            FROM monthly_operations AS o

            JOIN driver_vehicle_assignments AS a
                ON o.assignment_id = a.assignment_id

            JOIN vehicles AS v
                ON a.vehicle_id = v.vehicle_id

            WHERE v.vehicle_plate = ?
              AND a.year = ?

            GROUP BY
                v.vehicle_id,
                v.vehicle_plate,
                a.year;
            """,
            (
                vehicle_plate,
                year,
            ),
        ).fetchone()

        if row is None:
            print(
                f"\n没有找到 {vehicle_plate} "
                f"{year} 年的经营记录。"
            )
            return

        print("\n" + "=" * 60)
        print(f"{vehicle_plate} {year} 年经营汇总")
        print("=" * 60)

        print(f"记录月份：{row['month_count']} 个月")
        print(f"长途趟数：{row['long_trip_count']}")
        print(f"短途趟数：{row['short_trip_count']}")
        print(f"总趟数：{row['total_trip_count']}")
        print(f"总里程：{format_number(row['total_mileage_km'])} KM")
        print(f"总收入：{format_money(row['income_cents'])}")
        print(f"总支出：{format_money(row['expense_cents'])}")
        print(f"总利润：{format_money(row['profit_cents'])}")
        print(
            "年度利润率："
            f"{format_margin(row['profit_margin_percent'])}"
        )
        print(f"亏损月份：{row['loss_month_count']} 个月")

    finally:
        connection.close()


# ============================================================
# 5. 查询车队年度经营汇总
# ============================================================

def show_fleet_year() -> None:
    """
    查询整个车队某一年的经营汇总。
    """

    try:
        year = int(input("请输入年份：").strip())
    except ValueError:
        print("年份必须是整数。")
        return

    connection = get_connection()

    try:
        row = connection.execute(
            """
            SELECT
                a.year,

                COUNT(
                    DISTINCT a.vehicle_id
                ) AS vehicle_count,

                COUNT(
                    o.operation_id
                ) AS record_count,

                SUM(
                    COALESCE(o.long_trip_count, 0)
                    + COALESCE(o.short_trip_count, 0)
                ) AS total_trip_count,

                SUM(
                    COALESCE(o.total_mileage_km, 0)
                ) AS total_mileage_km,

                SUM(
                    COALESCE(
                        o.income_total_for_analysis_cents,
                        0
                    )
                ) AS income_cents,

                SUM(
                    COALESCE(
                        o.expense_total_for_analysis_cents,
                        0
                    )
                ) AS expense_cents,

                SUM(
                    COALESCE(
                        o.profit_calculated_cents,
                        0
                    )
                ) AS profit_cents,

                CASE
                    WHEN SUM(
                        COALESCE(
                            o.income_total_for_analysis_cents,
                            0
                        )
                    ) > 0
                    THEN
                        SUM(
                            COALESCE(
                                o.profit_calculated_cents,
                                0
                            )
                        ) * 100.0
                        /
                        SUM(
                            COALESCE(
                                o.income_total_for_analysis_cents,
                                0
                            )
                        )
                    ELSE NULL
                END AS profit_margin_percent,

                SUM(
                    CASE
                        WHEN o.profit_calculated_cents < 0
                        THEN 1
                        ELSE 0
                    END
                ) AS loss_record_count

            FROM monthly_operations AS o

            JOIN driver_vehicle_assignments AS a
                ON o.assignment_id = a.assignment_id

            WHERE a.year = ?

            GROUP BY a.year;
            """,
            (year,),
        ).fetchone()

        if row is None:
            print(f"\n没有找到 {year} 年的车队经营记录。")
            return

        print("\n" + "=" * 60)
        print(f"FleetMind-CN {year} 年车队经营汇总")
        print("=" * 60)

        print(f"车辆数量：{row['vehicle_count']} 辆")
        print(f"月度记录：{row['record_count']} 条")
        print(f"总趟数：{row['total_trip_count']}")
        print(f"总里程：{format_number(row['total_mileage_km'])} KM")
        print(f"总收入：{format_money(row['income_cents'])}")
        print(f"总支出：{format_money(row['expense_cents'])}")
        print(f"总利润：{format_money(row['profit_cents'])}")
        print(
            "车队利润率："
            f"{format_margin(row['profit_margin_percent'])}"
        )
        print(f"亏损月度记录：{row['loss_record_count']} 条")

    finally:
        connection.close()


# ============================================================
# 6. 查询车队月度经营排名
# ============================================================

def show_fleet_month_ranking() -> None:
    """
    查询指定月份全部车辆的经营表现。

    按利润从高到低排序，并显示：
    1. 全部车辆排名
    2. 盈利 Top 3
    3. 利润 Bottom 3
    """

    try:
        year = int(input("请输入年份：").strip())
        month = int(input("请输入月份：").strip())
    except ValueError:
        print("年份和月份必须是整数。")
        return

    if not 1 <= month <= 12:
        print("月份必须在 1 到 12 之间。")
        return

    connection = get_connection()

    try:
        rows = connection.execute(
            """
            SELECT
                v.vehicle_plate,
                a.driver_name_raw,

                COALESCE(
                    o.long_trip_count,
                    0
                ) AS long_trip_count,

                COALESCE(
                    o.short_trip_count,
                    0
                ) AS short_trip_count,

                (
                    COALESCE(o.long_trip_count, 0)
                    + COALESCE(o.short_trip_count, 0)
                ) AS total_trip_count,

                o.total_mileage_km,

                o.income_total_for_analysis_cents
                    AS income_cents,

                o.expense_total_for_analysis_cents
                    AS expense_cents,

                o.profit_calculated_cents
                    AS profit_cents,

                CASE
                    WHEN o.income_total_for_analysis_cents > 0
                    THEN
                        o.profit_calculated_cents
                        * 100.0
                        /
                        o.income_total_for_analysis_cents
                    ELSE NULL
                END AS profit_margin_percent

            FROM monthly_operations AS o

            JOIN driver_vehicle_assignments AS a
                ON o.assignment_id = a.assignment_id

            JOIN vehicles AS v
                ON a.vehicle_id = v.vehicle_id

            WHERE a.year = ?
              AND a.month = ?

            ORDER BY
                o.profit_calculated_cents DESC,
                v.vehicle_plate;
            """,
            (
                year,
                month,
            ),
        ).fetchall()

        if not rows:
            print(
                f"\n没有找到 {year}-{month:02d} "
                "的车队经营记录。"
            )
            return

        print("\n" + "=" * 90)
        print(
            f"FleetMind-CN "
            f"{year}-{month:02d} 车队经营排名"
        )
        print("=" * 90)

        for index, row in enumerate(rows, start=1):
            print(
                f"{index:>2}. "
                f"{row['vehicle_plate']} | "
                f"司机：{row['driver_name_raw'] or '暂无'} | "
                f"趟数：{row['total_trip_count']} | "
                f"收入：{format_money(row['income_cents'])} | "
                f"支出：{format_money(row['expense_cents'])} | "
                f"利润：{format_money(row['profit_cents'])} | "
                f"利润率：{format_margin(row['profit_margin_percent'])}"
            )

        # 盈利车辆
        profitable_rows = [
            row
            for row in rows
            if row["profit_cents"] is not None
            and row["profit_cents"] > 0
        ]

        # 利润最低的车辆
        bottom_rows = sorted(
            rows,
            key=lambda row: (
                row["profit_cents"]
                if row["profit_cents"] is not None
                else 0
            ),
        )

        print("\n" + "-" * 90)
        print("盈利 Top 3")
        print("-" * 90)

        if profitable_rows:
            for index, row in enumerate(
                profitable_rows[:3],
                start=1,
            ):
                print(
                    f"{index}. "
                    f"{row['vehicle_plate']} | "
                    f"利润：{format_money(row['profit_cents'])} | "
                    f"利润率："
                    f"{format_margin(row['profit_margin_percent'])}"
                )
        else:
            print("本月没有盈利车辆。")

        print("\n" + "-" * 90)
        print("利润 Bottom 3")
        print("-" * 90)

        for index, row in enumerate(
            bottom_rows[:3],
            start=1,
        ):
            print(
                f"{index}. "
                f"{row['vehicle_plate']} | "
                f"利润：{format_money(row['profit_cents'])} | "
                f"利润率："
                f"{format_margin(row['profit_margin_percent'])}"
            )

    finally:
        connection.close()


# ============================================================
# 7. 主菜单
# ============================================================

def main() -> None:
    """
    FleetMind-CN V1 命令行主程序。
    """

    while True:
        print("\n" + "=" * 60)
        print("FleetMind-CN V1 物流经营分析系统")
        print("=" * 60)
        print("1. 查看车辆列表")
        print("2. 查询车辆月度数据")
        print("3. 查询车辆年度汇总")
        print("4. 查询车队年度汇总")
        print("5. 查询车队月度排名")
        print("0. 退出系统")

        choice = input("\n请选择功能：").strip()

        if choice == "1":
            show_vehicle_list()

        elif choice == "2":
            show_vehicle_month()

        elif choice == "3":
            show_vehicle_year()

        elif choice == "4":
            show_fleet_year()

        elif choice == "5":
            show_fleet_month_ranking()

        elif choice == "0":
            print("\n已退出 FleetMind-CN V1。")
            break

        else:
            print("\n输入无效，请输入 0 到 5。")


# ============================================================
# 7. 程序入口
# ============================================================

if __name__ == "__main__":
    main()
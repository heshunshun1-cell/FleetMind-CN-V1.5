"""
FleetMind-CN V1 CSV 数据导入脚本

作用：
1. 读取 V0 生成的标准 CSV
2. 导入车辆表 vehicles
3. 导入驾驶员表 drivers
4. 建立月度人车关系
5. 导入月度经营数据
6. 支持重复运行，不重复添加相同记录
"""

import csv
import sqlite3
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

from database import get_connection


# ============================================================
# 1. 文件路径
# ============================================================

CURRENT_FILE = Path(__file__).resolve()

PROJECT_ROOT = CURRENT_FILE.parents[2]

CSV_PATH = (
    PROJECT_ROOT
    / "data"
    / "processed"
    / "fleet_monthly_clean.csv"
)


# ============================================================
# 2. 字段配置
#
# 格式：
# 数据库字段名: (
#     数据类型,
#     CSV 中可能出现的字段名
# )
#
# 设置多个别名，是为了兼容 V0 和数据库中不同的命名方式。
# ============================================================

OPERATION_FIELD_SPECS = {
    # ------------------------------
    # 趟数和里程
    # ------------------------------
    "long_trip_count": (
        "integer",
        ("long_trip_count",),
    ),
    "short_trip_count": (
        "integer",
        ("short_trip_count",),
    ),
    "total_mileage_km": (
        "real",
        ("total_mileage_km", "mileage_total_km"),
    ),

    # ------------------------------
    # 收入明细
    # ------------------------------
    "freight_income_cents": (
        "money",
        ("freight_income", "income_freight"),
    ),
    "overweight_storage_income_cents": (
        "money",
        (
            "overweight_storage_income",
            "income_overweight_storage",
        ),
    ),
    "document_exchange_income_cents": (
        "money",
        (
            "document_exchange_income",
            "income_document_exchange",
        ),
    ),
    "loading_unloading_income_cents": (
        "money",
        (
            "loading_unloading_income",
            "income_loading_unloading",
        ),
    ),
    "unpacking_income_cents": (
        "money",
        ("unpacking_income", "income_unpacking"),
    ),
    "container_demurrage_income_cents": (
        "money",
        (
            "container_demurrage_income",
            "income_container_demurrage",
        ),
    ),
    "container_repair_income_cents": (
        "money",
        (
            "container_repair_income",
            "income_container_repair",
        ),
    ),
    "special_return_income_cents": (
        "money",
        (
            "special_return_income",
            "income_special_return",
        ),
    ),
    "container_washing_income_cents": (
        "money",
        (
            "container_washing_income",
            "income_container_washing",
        ),
    ),
    "weighing_income_cents": (
        "money",
        ("weighing_income", "income_weighing"),
    ),
    "other_income_cents": (
        "money",
        ("other_income", "income_other"),
    ),

    "income_total_source_cents": (
        "money",
        ("income_total_source",),
    ),
    "income_total_calculated_cents": (
        "money",
        ("income_total_calculated",),
    ),
    "income_total_for_analysis_cents": (
        "money",
        ("income_total_for_analysis",),
    ),

    # ------------------------------
    # 支出明细
    # ------------------------------
    "annual_inspection_cents": (
        "money",
        (
            "annual_inspection",
            "expense_annual_inspection",
            "annual_inspection_cost",
        ),
    ),
    "toll_cents": (
        "money",
        ("toll", "expense_toll", "toll_cost"),
    ),
    "reimbursement_cents": (
        "money",
        (
            "reimbursement",
            "expense_reimbursement",
            "reimbursement_cost",
        ),
    ),

    "actual_energy_liters": (
        "real",
        (
            "actual_energy_liters",
            "energy_actual_liters",
        ),
    ),
    "actual_energy_cost_cents": (
        "money",
        (
            "actual_energy_cost",
            "energy_actual_cost",
            "energy_actual_amount",
        ),
    ),
    "approved_energy_liters": (
        "real",
        (
            "approved_energy_liters",
            "energy_approved_liters",
        ),
    ),

    "repair_cents": (
        "money",
        (
            "repair",
            "repair_cost",
            "expense_repair",
        ),
    ),
    "tire_cents": (
        "money",
        (
            "tire",
            "tire_cost",
            "expense_tire",
        ),
    ),

    "insurance_package_cents": (
        "money",
        (
            "insurance_package",
            "insurance_package_cost",
            "expense_insurance_package",
        ),
    ),
    "parking_allocation_cents": (
        "money",
        (
            "parking_allocation",
            "parking_allocation_cost",
            "expense_parking_allocation",
        ),
    ),

    "wage_cents": (
        "money",
        (
            "wage",
            "wage_cost",
            "expense_wage",
        ),
    ),
    "social_security_cents": (
        "money",
        (
            "social_security",
            "social_security_cost",
            "expense_social_security",
        ),
    ),

    "expense_total_source_cents": (
        "money",
        ("expense_total_source",),
    ),
    "expense_total_calculated_cents": (
        "money",
        ("expense_total_calculated",),
    ),
    "expense_total_for_analysis_cents": (
        "money",
        (
            "expense_total_for_analysis",
            "expense_total_calculated",
        ),
    ),

    # ------------------------------
    # 利润与利润率
    # ------------------------------
    "profit_source_cents": (
        "money",
        ("profit_source",),
    ),
    "profit_calculated_cents": (
        "money",
        ("profit_calculated",),
    ),
    "profit_margin_source": (
        "real",
        ("profit_margin_source",),
    ),
    "profit_margin_calculated": (
        "real",
        ("profit_margin_calculated",),
    ),

    # ------------------------------
    # 来源与质量信息
    # ------------------------------
    "template_stage": (
        "text",
        ("template_stage",),
    ),
    "source_file": (
        "text",
        ("source_file",),
    ),
    "source_sheet": (
        "text",
        ("source_sheet",),
    ),
    "source_row": (
        "integer",
        ("source_row",),
    ),
    "data_quality_flags": (
        "text",
        ("data_quality_flags",),
    ),
}


# ============================================================
# 3. 基础数据处理函数
# ============================================================

def clean_text(value) -> str | None:
    """
    清理普通文本。

    空字符串返回 None，
    避免把空白字符保存到数据库。
    """

    if value is None:
        return None

    text = str(value).strip()

    if not text:
        return None

    return text


def get_first_value(
    row: dict,
    possible_fields: tuple[str, ...],
):
    """
    从多个可能的 CSV 字段名中，
    返回第一个存在且不为空的值。
    """

    for field_name in possible_fields:
        value = row.get(field_name)

        if clean_text(value) is not None:
            return value

    return None


def parse_integer(value) -> int | None:
    """
    把 CSV 数值转换为整数。

    支持：
    12
    12.0
    12.0000
    """

    text = clean_text(value)

    if text is None:
        return None

    text = text.replace(",", "")

    try:
        return int(Decimal(text))

    except (InvalidOperation, ValueError):
        raise ValueError(
            f"无法转换为整数：{value}"
        )


def parse_real(value) -> float | None:
    """
    把 CSV 数值转换为浮点数。
    """

    text = clean_text(value)

    if text is None:
        return None

    text = (
        text
        .replace(",", "")
        .replace("%", "")
    )

    try:
        return float(Decimal(text))

    except (InvalidOperation, ValueError):
        raise ValueError(
            f"无法转换为数值：{value}"
        )


def parse_money_to_cents(value) -> int | None:
    """
    把以“元”为单位的金额转换为“分”。

    例如：
    1234.56 元 → 123456 分

    使用 Decimal，
    避免直接使用浮点数产生精度误差。
    """

    text = clean_text(value)

    if text is None:
        return None

    text = (
        text
        .replace(",", "")
        .replace("¥", "")
        .replace("￥", "")
        .replace("元", "")
    )

    # 支持会计格式负数：
    # (123.45) 表示 -123.45
    if text.startswith("(") and text.endswith(")"):
        text = f"-{text[1:-1]}"

    try:
        amount = Decimal(text)

        amount = amount.quantize(
            Decimal("0.01"),
            rounding=ROUND_HALF_UP,
        )

        return int(amount * 100)

    except (InvalidOperation, ValueError):
        raise ValueError(
            f"无法转换为金额：{value}"
        )


def convert_value(value, value_type: str):
    """
    根据字段配置转换数据类型。
    """

    if value_type == "integer":
        return parse_integer(value)

    if value_type == "real":
        return parse_real(value)

    if value_type == "money":
        return parse_money_to_cents(value)

    if value_type == "text":
        return clean_text(value)

    raise ValueError(
        f"未知字段类型：{value_type}"
    )


# ============================================================
# 4. 年月处理
# ============================================================

def parse_record_month(record_month: str) -> tuple[int, int]:
    """
    把 record_month 拆分成年和月。

    支持：
    2024-01
    2024/01
    """

    text = clean_text(record_month)

    if text is None:
        raise ValueError("record_month 不能为空")

    text = text.replace("/", "-")

    parts = text.split("-")

    if len(parts) != 2:
        raise ValueError(
            f"无法识别月份格式：{record_month}"
        )

    try:
        year = int(parts[0])
        month = int(parts[1])

    except ValueError:
        raise ValueError(
            f"无法识别月份格式：{record_month}"
        )

    if not 2000 <= year <= 2100:
        raise ValueError(
            f"年份超出合理范围：{year}"
        )

    if not 1 <= month <= 12:
        raise ValueError(
            f"月份必须在 1 到 12 之间：{month}"
        )

    return year, month


# ============================================================
# 5. 驾驶员状态判断
# ============================================================

def determine_driver_status(
    driver_name_raw: str | None,
    data_quality_flags: str | None,
    explicit_status: str | None,
) -> str:
    """
    判断驾驶员记录属于单人、多人或疑似多人。

    优先使用 CSV 已有的 driver_status。
    如果没有，再根据质量标记和姓名分隔符判断。
    """

    allowed_statuses = {
        "single",
        "multiple",
        "suspected_multiple",
        "missing",
        "unknown",
    }

    explicit_status = clean_text(explicit_status)

    if explicit_status in allowed_statuses:
        return explicit_status

    driver_name = clean_text(driver_name_raw)

    if driver_name is None:
        return "missing"

    flags = (
        clean_text(data_quality_flags) or ""
    ).lower()

    if (
        "suspected_multiple" in flags
        or "suspected-multiple" in flags
    ):
        return "suspected_multiple"

    if "multiple" in flags:
        return "multiple"

    multiple_separators = (
        "/",
        "／",
        "、",
        "&",
        "＆",
        "，",
        ",",
        "+",
    )

    if any(
        separator in driver_name
        for separator in multiple_separators
    ):
        return "multiple"

    return "single"


# ============================================================
# 6. 能源类型处理
# ============================================================

def normalize_energy_type(value) -> str | None:
    """
    把可能出现的中英文能源类型，
    转换为数据库规定的标准值。
    """

    text = clean_text(value)

    if text is None:
        return None

    normalized = text.lower()

    mappings = {
        "柴油": "diesel",
        "diesel": "diesel",

        "lng": "lng",
        "天然气": "lng",
        "液化天然气": "lng",

        "电动": "electric",
        "纯电": "electric",
        "electric": "electric",

        "其他": "other",
        "other": "other",
    }

    return mappings.get(normalized, "other")


# ============================================================
# 7. 数据库写入函数
# ============================================================

def get_or_create_vehicle(
    connection: sqlite3.Connection,
    vehicle_plate: str,
    energy_type: str | None,
) -> int:
    """
    创建车辆，或获取已有车辆 ID。
    """

    connection.execute(
        """
        INSERT INTO vehicles (
            vehicle_plate,
            energy_type
        )
        VALUES (?, ?)
        ON CONFLICT(vehicle_plate)
        DO UPDATE SET
            energy_type = COALESCE(
                excluded.energy_type,
                vehicles.energy_type
            );
        """,
        (
            vehicle_plate,
            energy_type,
        ),
    )

    row = connection.execute(
        """
        SELECT vehicle_id
        FROM vehicles
        WHERE vehicle_plate = ?;
        """,
        (vehicle_plate,),
    ).fetchone()

    return row["vehicle_id"]


def get_or_create_driver(
    connection: sqlite3.Connection,
    driver_name: str,
) -> int:
    """
    创建单人驾驶员，或获取已有驾驶员 ID。
    """

    connection.execute(
        """
        INSERT INTO drivers (
            driver_name
        )
        VALUES (?)
        ON CONFLICT(driver_name)
        DO UPDATE SET
            status = 'active';
        """,
        (driver_name,),
    )

    row = connection.execute(
        """
        SELECT driver_id
        FROM drivers
        WHERE driver_name = ?;
        """,
        (driver_name,),
    ).fetchone()

    return row["driver_id"]


def get_or_create_assignment(
    connection: sqlite3.Connection,
    vehicle_id: int,
    driver_id: int | None,
    year: int,
    month: int,
    driver_name_raw: str | None,
    driver_status: str,
) -> int:
    """
    创建或更新某辆车某个月的人车关系。
    """

    connection.execute(
        """
        INSERT INTO driver_vehicle_assignments (
            vehicle_id,
            driver_id,
            year,
            month,
            driver_name_raw,
            driver_status
        )
        VALUES (?, ?, ?, ?, ?, ?)

        ON CONFLICT(vehicle_id, year, month)
        DO UPDATE SET
            driver_id = excluded.driver_id,
            driver_name_raw = excluded.driver_name_raw,
            driver_status = excluded.driver_status;
        """,
        (
            vehicle_id,
            driver_id,
            year,
            month,
            driver_name_raw,
            driver_status,
        ),
    )

    row = connection.execute(
        """
        SELECT assignment_id
        FROM driver_vehicle_assignments
        WHERE vehicle_id = ?
          AND year = ?
          AND month = ?;
        """,
        (
            vehicle_id,
            year,
            month,
        ),
    ).fetchone()

    return row["assignment_id"]


def insert_or_update_operation(
    connection: sqlite3.Connection,
    assignment_id: int,
    operation_data: dict,
) -> None:
    """
    创建或更新月度经营记录。
    """

    columns = [
        "assignment_id",
        *operation_data.keys(),
    ]

    values = [
        assignment_id,
        *operation_data.values(),
    ]

    placeholders = ", ".join(
        "?" for _ in columns
    )

    column_sql = ", ".join(columns)

    update_columns = [
        column
        for column in operation_data
    ]

    update_sql = ", ".join(
        f"{column} = excluded.{column}"
        for column in update_columns
    )

    sql = f"""
    INSERT INTO monthly_operations (
        {column_sql}
    )
    VALUES (
        {placeholders}
    )

    ON CONFLICT(assignment_id)
    DO UPDATE SET
        {update_sql};
    """

    connection.execute(sql, values)


# ============================================================
# 8. 单行 CSV 数据导入
# ============================================================

def import_one_row(
    connection: sqlite3.Connection,
    row: dict,
    csv_row_number: int,
) -> None:
    """
    导入一行车辆月度经营数据。
    """

    record_month = get_first_value(
        row,
        ("record_month",),
    )

    vehicle_plate = clean_text(
        get_first_value(
            row,
            (
                "vehicle_plate",
                "license_plate",
            ),
        )
    )

    driver_name_raw = clean_text(
        get_first_value(
            row,
            (
                "driver_name_raw",
                "driver_name",
            ),
        )
    )

    if record_month is None:
        raise ValueError(
            f"CSV 第 {csv_row_number} 行："
            "record_month 不能为空"
        )

    if vehicle_plate is None:
        raise ValueError(
            f"CSV 第 {csv_row_number} 行："
            "vehicle_plate 不能为空"
        )

    year, month = parse_record_month(
        record_month
    )

    data_quality_flags = clean_text(
        row.get("data_quality_flags")
    )

    driver_status = determine_driver_status(
        driver_name_raw=driver_name_raw,
        data_quality_flags=data_quality_flags,
        explicit_status=row.get("driver_status"),
    )

    energy_type = normalize_energy_type(
        get_first_value(
            row,
            (
                "energy_type",
                "vehicle_energy_type",
            ),
        )
    )

    # 创建或获取车辆
    vehicle_id = get_or_create_vehicle(
        connection=connection,
        vehicle_plate=vehicle_plate,
        energy_type=energy_type,
    )

    # 只有明确的单人驾驶员才进入 drivers 表
    driver_id = None

    if driver_status == "single":
        if driver_name_raw is None:
            raise ValueError(
                f"CSV 第 {csv_row_number} 行："
                "单人驾驶记录缺少驾驶员姓名"
            )

        driver_id = get_or_create_driver(
            connection=connection,
            driver_name=driver_name_raw,
        )

    # 建立月度人车关系
    assignment_id = get_or_create_assignment(
        connection=connection,
        vehicle_id=vehicle_id,
        driver_id=driver_id,
        year=year,
        month=month,
        driver_name_raw=driver_name_raw,
        driver_status=driver_status,
    )

    # 处理经营数据字段
    operation_data = {}

    for (
        database_column,
        field_spec,
    ) in OPERATION_FIELD_SPECS.items():
        value_type, possible_csv_fields = field_spec

        raw_value = get_first_value(
            row,
            possible_csv_fields,
        )

        operation_data[database_column] = (
            convert_value(
                raw_value,
                value_type,
            )
        )

    insert_or_update_operation(
        connection=connection,
        assignment_id=assignment_id,
        operation_data=operation_data,
    )


# ============================================================
# 9. 检查 CSV 必要字段
# ============================================================

def validate_csv_headers(
    fieldnames: list[str] | None,
) -> None:
    """
    检查 CSV 是否包含最基本的字段。
    """

    if not fieldnames:
        raise ValueError(
            "CSV 没有读取到表头"
        )

    headers = {
        header.strip()
        for header in fieldnames
        if header is not None
    }

    required_groups = {
        "月份": {
            "record_month",
        },
        "车牌号": {
            "vehicle_plate",
            "license_plate",
        },
        "驾驶员": {
            "driver_name_raw",
            "driver_name",
        },
    }

    missing_groups = []

    for group_name, possible_headers in required_groups.items():
        if not headers.intersection(possible_headers):
            missing_groups.append(group_name)

    if missing_groups:
        raise ValueError(
            "CSV 缺少必要字段："
            + "、".join(missing_groups)
        )


# ============================================================
# 10. 显示数据库统计结果
# ============================================================

def show_import_summary(
    connection: sqlite3.Connection,
    csv_record_count: int,
) -> None:
    """
    显示数据导入后的数据库统计信息。
    """

    vehicle_count = connection.execute(
        "SELECT COUNT(*) AS count FROM vehicles;"
    ).fetchone()["count"]

    driver_count = connection.execute(
        "SELECT COUNT(*) AS count FROM drivers;"
    ).fetchone()["count"]

    assignment_count = connection.execute(
        """
        SELECT COUNT(*) AS count
        FROM driver_vehicle_assignments;
        """
    ).fetchone()["count"]

    operation_count = connection.execute(
        """
        SELECT COUNT(*) AS count
        FROM monthly_operations;
        """
    ).fetchone()["count"]

    flagged_count = connection.execute(
        """
        SELECT COUNT(*) AS count
        FROM monthly_operations
        WHERE data_quality_flags IS NOT NULL
          AND trim(data_quality_flags) <> '';
        """
    ).fetchone()["count"]

    multiple_driver_count = connection.execute(
        """
        SELECT COUNT(*) AS count
        FROM driver_vehicle_assignments
        WHERE driver_status IN (
            'multiple',
            'suspected_multiple'
        );
        """
    ).fetchone()["count"]

    print("=" * 60)
    print("FleetMind-CN V1 CSV 数据导入成功")
    print(f"CSV 文件：{CSV_PATH}")
    print("=" * 60)
    print(f"本次读取 CSV 记录：{csv_record_count}")
    print(f"车辆数量：{vehicle_count}")
    print(f"单人驾驶员数量：{driver_count}")
    print(f"月度人车关系数量：{assignment_count}")
    print(f"月度经营记录数量：{operation_count}")
    print(f"带质量标记记录：{flagged_count}")
    print(f"多人或疑似多人记录：{multiple_driver_count}")
    print("=" * 60)


# ============================================================
# 11. 导入主程序
# ============================================================

def import_csv_to_database() -> None:
    """
    读取标准 CSV，并写入 SQLite 数据库。
    """

    if not CSV_PATH.exists():
        raise FileNotFoundError(
            f"没有找到标准 CSV：{CSV_PATH}"
        )

    connection = get_connection()

    csv_record_count = 0

    try:
        # utf-8-sig 可以自动处理 CSV 开头可能存在的 BOM
        with CSV_PATH.open(
            mode="r",
            encoding="utf-8-sig",
            newline="",
        ) as csv_file:

            reader = csv.DictReader(csv_file)

            validate_csv_headers(
                reader.fieldnames
            )

            for csv_row_number, row in enumerate(
                reader,
                start=2,
            ):
                # 跳过完全空白的数据行
                if not any(
                    clean_text(value)
                    for value in row.values()
                    if value is not None
                ):
                    continue

                import_one_row(
                    connection=connection,
                    row=row,
                    csv_row_number=csv_row_number,
                )

                csv_record_count += 1

        connection.commit()

        show_import_summary(
            connection=connection,
            csv_record_count=csv_record_count,
        )

    except Exception:
        connection.rollback()
        print("CSV 导入失败，已经撤销本次数据库修改。")
        raise

    finally:
        connection.close()


# ============================================================
# 12. 程序入口
# ============================================================

if __name__ == "__main__":
    import_csv_to_database()
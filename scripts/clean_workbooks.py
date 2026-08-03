"""
FleetMind-CN-V1 核心Excel清洗程序。

作用：
读取18张正式月表，把9种Excel模板统一为约346条车辆月度记录，
并输出标准CSV和数据质量报告。

安全原则：
1. 只读取原始Excel，不修改原始文件；
2. 有数据但未映射的字段会立即报错；
3. 同月同车重复会立即报错；
4. Excel原始值和Python计算值同时保留；
5. 发现异常时打上质量标记，不擅自修改业务数据。
"""

import argparse
import csv
import re
from collections import Counter
from decimal import Decimal, InvalidOperation, ROUND_HALF_UP
from pathlib import Path

from openpyxl import load_workbook

from field_mappings import (
    ALL_STANDARD_FIELDS,
    DETAILED_EXPENSE_COMPONENTS,
    DRIVER_EXPENSE_DETAIL_FIELDS,
    FIRST_OCCURRENCE_ONLY_FIELDS,
    IGNORED_HEADER_PATHS,
    INCOME_DETAIL_FIELDS,
    INTEGER_FIELDS,
    LEGACY_EXPENSE_COMPONENTS,
    MISC_EXPENSE_DETAIL_FIELDS,
    MONEY_FIELDS,
    QUANTITY_FIELDS,
    RATIO_FIELDS,
    RAW_STANDARD_FIELDS,
    get_business_stage,
    normalize_header_path,
    resolve_standard_field,
)

from inspect_full_headers import (
    get_column_header_path,
    get_header_end_row,
)

from inspect_headers import (
    SOURCE_RANGES,
    find_header_row,
    find_last_used_column,
    find_month_sheet,
    find_vehicle_rows,
    find_workbook,
)


# ============================================================
# 一、输入输出位置
# ============================================================

# 清洗后的标准车辆月度数据。
OUTPUT_PATH = Path(
    "data/processed/fleet_monthly_clean.csv"
)

# 数据质量检查报告。
REPORT_PATH = Path(
    "reports/data_quality_report.txt"
)

# 当前正式采用的数据范围：
# 2024年1月到2025年6月，共18张月表。
EXPECTED_SHEET_COUNT = 18

# 根据前面的检查结果，预计约有346条车辆月度记录。
#
# 工作表数量不是18张时，程序会停止；
# 记录数量不是346条时，只提醒，不直接停止。
#
# 原因是未来车辆数量可能真实发生变化，
# 不能仅因为记录数量变化就认定数据错误。
EXPECTED_RECORD_COUNT = 346


# ============================================================
# 二、数值精度和差异判断标准
# ============================================================

# 金额统一保留2位小数。
MONEY_QUANT = Decimal("0.01")

# 里程和油气耗数量最多保留4位小数。
QUANTITY_QUANT = Decimal("0.0001")

# 利润率统一保留6位小数。
RATIO_QUANT = Decimal("0.000001")

# Excel可能存在很小的浮点计算误差。
#
# Python计算结果和Excel结果相差不超过2分钱，
# 暂时视为一致。
MONEY_TOLERANCE = Decimal("0.02")

# 利润率相差不超过百万分之一，
# 暂时视为一致。
RATIO_TOLERANCE = Decimal("0.000001")


# ============================================================
# 三、CSV字段顺序
# ============================================================

# field_mappings.py中的字段集合没有固定顺序。
#
# 为了让最终CSV更容易阅读，
# 这里按照“基础信息 → 收入 → 支出 → 经营结果”
# 的顺序排列79个标准字段。
OUTPUT_FIELDS = (
    (
        # 基础运营信息
        "record_month",
        "vehicle_plate",
        "driver_name_raw",
        "driver_status",
        "long_trip_count",
        "short_trip_count",
        "total_trip_count",
        "total_mileage_km",
    )
    + INCOME_DETAIL_FIELDS
    + (
        # 收入合计及校验结果
        "income_total_source",
        "income_total_calculated",
        "income_total_difference",
        "income_total_for_analysis",
        "income_detail_available",

        # 基础支出
        "vehicle_inspection_cost",
        "toll_cost",
    )
    + DRIVER_EXPENSE_DETAIL_FIELDS
    + (
        # 驾驶员报账合计及校验
        "driver_expense_total_source",
        "driver_expense_total_calculated",
        "driver_expense_total_difference",

        # 油气耗
        "fuel_quantity_actual",
        "fuel_cost_actual",
        "fuel_quota_quantity",
    )
    + MISC_EXPENSE_DETAIL_FIELDS
    + (
        # 各项杂费合计及校验
        "misc_total_source",
        "misc_total_calculated",
        "misc_total_difference",

        # 修理、轮胎、保险及人工支出
        "repair_parts_cost",
        "repair_cost",
        "outsourced_repair_cost",
        "tire_cost",
        "vehicle_package_cost",
        "wage_cost",
        "social_insurance_cost",
        "legacy_parking_cost",
        "gps_cost",

        # 经营结果
        "expense_total_source",
        "expense_total_calculated",
        "expense_total_difference",
        "profit_source",
        "profit_calculated",
        "profit_difference",
        "profit_margin_source",
        "profit_margin_calculated",

        # 数据来源与质量追踪
        "source_workbook",
        "source_sheet",
        "source_row_number",
        "template_stage",
        "data_quality_flags",
    )
)


# 每张表都必须存在的核心字段。
#
# 如果其中任何字段没有映射成功，
# 说明表头结构识别有问题，程序必须停止。
REQUIRED_MAPPED_FIELDS = {
    "vehicle_plate",
    "driver_name_raw",
    "income_total_source",
    "long_trip_count",
    "short_trip_count",
    "total_mileage_km",
    "toll_cost",
    "driver_expense_total_source",
    "fuel_cost_actual",
    "expense_total_source",
    "profit_source",
    "profit_margin_source",
}


# ============================================================
# 四、基础清洗函数
# ============================================================

def is_blank(value):
    """判断Excel单元格是否为空。

    None和只包含空格的文本都算空。

    注意：
    数字0是有效数据，不能被当成空值。
    """

    return (
        value is None
        or (
            isinstance(value, str)
            and not value.strip()
        )
    )


def clean_vehicle_plate(value):
    """清洗车牌号。

    处理内容：
    1. 删除普通空格；
    2. 删除换行和制表符；
    3. 删除全角空格；
    4. 英文字母统一转成大写。
    """

    if is_blank(value):
        return None

    text = str(value).strip()
    text = text.replace("\u3000", "")
    text = re.sub(r"\s+", "", text)

    return text.upper() or None


def clean_driver_name(value):
    """清洗驾驶员原始姓名。

    这里只删除多余空格，不主动拆分驾驶员。

    例如：
    蒋忠明/张开福
    蔡连红张开福

    这些内容必须保留原始形式，
    后面只通过driver_status进行标记。
    """

    if is_blank(value):
        return None

    text = str(value).strip()
    text = text.replace("\u3000", "")
    text = re.sub(r"\s+", "", text)

    return text or None


def detect_driver_status(driver_name):
    """判断驾驶员字段的状态。

    返回值：
    single
        看起来只有一名驾驶员。

    multiple
        存在斜杠、顿号等明确分隔符，
        可能是多人或当月发生司机交接。

    suspected_multiple
        没有分隔符，但可能是两个中文姓名连写。

    missing
        没有驾驶员姓名。

    本函数只做标记，不自动拆分姓名。
    """

    if not driver_name:
        return "missing"

    # 蒋忠明/张开福、赵帮涛/姜均等，
    # 可以明确判断为多人或司机交接。
    if re.search(
        r"[/／、,，&＆+＋]",
        driver_name,
    ):
        return "multiple"

    # 常见中文姓名通常为2—4个汉字。
    #
    # 连续出现6个或更多汉字时，
    # 可能是“蔡连红张开福”这种姓名拼接。
    if re.fullmatch(
        r"[\u4e00-\u9fff]{6,}",
        driver_name,
    ):
        return "suspected_multiple"

    return "single"


def round_decimal(value, quant):
    """按照指定精度进行四舍五入。"""

    return value.quantize(
        quant,
        rounding=ROUND_HALF_UP,
    )


def parse_decimal(
    raw_value,
    field_name,
    flags,
):
    """将Excel数值安全转换为Decimal。

    为什么使用Decimal：

    普通float可能产生类似：

    0.1 + 0.2 != 0.3

    的浮点误差。

    金额、成本和利润属于经营数据，
    使用Decimal计算更加稳定。

    如果遇到：
    - #DIV/0!
    - #VALUE!
    - 无法识别的文本
    - 无穷大
    - 非法布尔值

    函数会返回None，并把问题加入flags，
    不会把错误值悄悄改成0。
    """

    if is_blank(raw_value):
        return None

    # Python中的True和False也属于整数类型，
    # 但这里不能把True误认为1元。
    if isinstance(raw_value, bool):
        flags.append(
            f"invalid_boolean:{field_name}"
        )
        return None

    text = str(raw_value).strip()

    # Excel公式错误通常以#开头。
    if text.startswith("#"):
        flags.append(
            f"excel_error:{field_name}:{text}"
        )
        return None

    # 横线通常代表没有填写，
    # 不能直接当成数字0。
    if text in {
        "-",
        "—",
        "–",
        "/",
        "无",
        "N/A",
        "n/a",
    }:
        return None

    # 清除金额中常见的符号。
    text = (
        text
        .replace(",", "")
        .replace("，", "")
        .replace("￥", "")
        .replace("¥", "")
        .replace("元", "")
        .replace(" ", "")
    )

    # 会计格式中：
    #
    # (120.50)
    #
    # 通常表示-120.50。
    if (
        text.startswith("(")
        and text.endswith(")")
    ):
        text = "-" + text[1:-1]

    # 支持“28%”这样的百分比文本。
    is_percent = text.endswith("%")

    if is_percent:
        text = text[:-1]

    try:
        value = Decimal(text)

    except (InvalidOperation, ValueError):
        flags.append(
            f"invalid_number:"
            f"{field_name}:{raw_value}"
        )
        return None

    # 排除NaN和无穷大。
    if not value.is_finite():
        flags.append(
            f"non_finite_number:{field_name}"
        )
        return None

    # 28%统一转换为0.28，
    # 与Excel百分比单元格的数值口径一致。
    if is_percent:
        value = value / Decimal("100")

    return value


def convert_value(
    field_name,
    raw_value,
    flags,
):
    """按照标准字段类型转换Excel原始值。"""

    if field_name == "vehicle_plate":
        return clean_vehicle_plate(
            raw_value
        )

    if field_name == "driver_name_raw":
        return clean_driver_name(
            raw_value
        )

    value = parse_decimal(
        raw_value,
        field_name,
        flags,
    )

    if value is None:
        return None

    # 趟数和行号必须是整数。
    #
    # 如果出现1.5趟，不能直接截断成1趟，
    # 应保留为数据质量问题。
    if field_name in INTEGER_FIELDS:
        if value != value.to_integral_value():
            flags.append(
                f"non_integer:"
                f"{field_name}:{raw_value}"
            )
            return None

        return int(value)

    if field_name in MONEY_FIELDS:
        return round_decimal(
            value,
            MONEY_QUANT,
        )

    if field_name in QUANTITY_FIELDS:
        return round_decimal(
            value,
            QUANTITY_QUANT,
        )

    if field_name in RATIO_FIELDS:
        return round_decimal(
            value,
            RATIO_QUANT,
        )

    return raw_value


def read_cell_value(
    value_sheet,
    formula_sheet,
    row_number,
    column_number,
    field_name,
    flags,
):
    """读取Excel单元格的实际计算结果。

    同一个Excel会打开两次：

    value_sheet：
        data_only=True，读取Excel公式计算结果。

    formula_sheet：
        data_only=False，保留原始Excel公式。

    如果value_sheet中没有结果，
    但formula_sheet中存在公式，
    说明该公式没有保存缓存结果。

    此时程序不会自己猜测Excel公式，
    而是返回None并记录：
    missing_formula_cache
    """

    value = value_sheet.cell(
        row=row_number,
        column=column_number,
    ).value

    formula = formula_sheet.cell(
        row=row_number,
        column=column_number,
    ).value

    if (
        value is None
        and isinstance(formula, str)
    ):
        if formula.startswith("="):
            flags.append(
                f"missing_formula_cache:"
                f"{field_name}"
            )
            return None

        # 如果不是公式，只是普通文本，
        # 可以安全使用formula工作簿中的值。
        return formula

    return value


# ============================================================
# 五、表头映射与结构检查
# ============================================================

def column_has_data(
    worksheet,
    vehicle_rows,
    column_number,
):
    """检查某一列是否存在实际车辆数据。"""

    return any(
        not is_blank(
            worksheet.cell(
                row=row_number,
                column=column_number,
            ).value
        )
        for row_number in vehicle_rows
    )


def build_column_mapping(
    formula_sheet,
    value_sheet,
    header_start_row,
    header_end_row,
    last_column,
    vehicle_rows,
):
    """建立当前工作表的字段映射。

    返回：

    field_to_column
        标准字段对应的Excel列号。

    ignored_columns
        被明确忽略的辅助列或重复列。

    unmapped_empty_columns
        没有映射，但整列为空的字段。

    errors
        会导致程序停止的结构问题。

    安全规则：

    1. 空白辅助列直接忽略；
    2. 重复车号和驾驶员只采用第一次出现；
    3. 有数据但未映射的列立即报错；
    4. 其他标准字段重复出现时立即报错。
    """

    field_to_column = {}
    ignored_columns = []
    unmapped_empty_columns = []
    errors = []

    ignored_headers = {
        normalize_header_path(header)
        for header in IGNORED_HEADER_PATHS
    }

    for column_number in range(
        1,
        last_column + 1,
    ):
        header_path = get_column_header_path(
            formula_sheet,
            header_start_row,
            header_end_row,
            column_number,
        )

        normalized_header = (
            normalize_header_path(
                header_path
            )
        )

        # “空白表头”通常是旧版Excel中的
        # 辅助计算列，不进入正式数据。
        if normalized_header in ignored_headers:
            ignored_columns.append(
                (
                    column_number,
                    header_path,
                    "空白或辅助计算列",
                )
            )
            continue

        standard_field = resolve_standard_field(
            header_path
        )

        # 没有找到对应标准字段。
        if standard_field is None:
            if column_has_data(
                value_sheet,
                vehicle_rows,
                column_number,
            ):
                # 有真实数据却没有映射，
                # 不能静默跳过。
                errors.append(
                    f"第{column_number}列"
                    f"“{header_path}”"
                    "有数据但未映射"
                )

            else:
                # 例如2024年1月M列只有“支出”，
                # 但整列没有数据。
                unmapped_empty_columns.append(
                    (
                        column_number,
                        header_path,
                    )
                )

            continue

        # 同一个标准字段出现第二次。
        if standard_field in field_to_column:
            if (
                standard_field
                in FIRST_OCCURRENCE_ONLY_FIELDS
            ):
                # 末尾重复车号和驾驶员，
                # 只采用第一次出现的正式列。
                ignored_columns.append(
                    (
                        column_number,
                        header_path,
                        "重复字段，仅采用首次出现",
                    )
                )

            else:
                errors.append(
                    f"标准字段"
                    f"{standard_field}"
                    "重复出现"
                )

            continue

        field_to_column[
            standard_field
        ] = column_number

    # 检查每张表都必须存在的核心字段。
    missing_fields = sorted(
        REQUIRED_MAPPED_FIELDS
        - set(field_to_column)
    )

    if missing_fields:
        errors.append(
            "缺少核心字段："
            + "、".join(missing_fields)
        )

    return {
        "field_to_column": field_to_column,
        "ignored_columns": ignored_columns,
        "unmapped_empty_columns": (
            unmapped_empty_columns
        ),
        "errors": errors,
    }


# ============================================================
# 六、计算收入、支出、利润和差异
# ============================================================

def sum_fields(
    record,
    field_names,
):
    """对指定金额字段求和。

    在已经确认存在的车辆月度记录中，
    明细空白通常表示当月没有该项费用。

    因此：
    - 计算合计时按0处理；
    - 原始字段本身仍然保持None。

    这样既能完成合计，
    又能区分“Excel原表空白”和“明确填写0”。
    """

    total = sum(
        (
            record[field_name]
            for field_name in field_names
            if record.get(field_name)
            is not None
        ),
        Decimal("0"),
    )

    return round_decimal(
        total,
        MONEY_QUANT,
    )


def set_money_difference(
    record,
    source_field,
    calculated_field,
    difference_field,
    mismatch_flag,
    flags,
):
    """计算并保存“Python计算值 - Excel原始值”。

    如果差异超过2分钱，
    则添加对应的数据质量标记。
    """

    source_value = record.get(
        source_field
    )

    calculated_value = record.get(
        calculated_field
    )

    if (
        source_value is None
        or calculated_value is None
    ):
        record[difference_field] = None
        return

    difference = round_decimal(
        calculated_value - source_value,
        MONEY_QUANT,
    )

    record[difference_field] = difference

    if abs(difference) > MONEY_TOLERANCE:
        flags.append(mismatch_flag)


def add_negative_value_flags(
    record,
    flags,
):
    """标记不应为负数的经营字段。

    利润和差异本来就可能为负数，
    所以不进行负数异常判断。
    """

    allowed_negative_fields = {
        "income_total_difference",
        "driver_expense_total_difference",
        "misc_total_difference",
        "expense_total_difference",
        "profit_source",
        "profit_calculated",
        "profit_difference",
        "profit_margin_source",
        "profit_margin_calculated",
    }

    fields_to_check = (
        MONEY_FIELDS
        | QUANTITY_FIELDS
        | {
            "long_trip_count",
            "short_trip_count",
            "total_trip_count",
        }
    ) - allowed_negative_fields

    for field_name in fields_to_check:
        value = record.get(field_name)

        if (
            value is not None
            and value < 0
        ):
            flags.append(
                f"negative_value:{field_name}"
            )


def calculate_derived_fields(
    record,
    flags,
):
    """计算收入、支出、利润及利润率。"""

    stage = record["template_stage"]

    # 长途或短途为空时，
    # 计算总趟数时按0处理。
    long_trips = (
        record.get("long_trip_count")
        or 0
    )

    short_trips = (
        record.get("short_trip_count")
        or 0
    )

    record["total_trip_count"] = (
        long_trips + short_trips
    )

    if stage == "legacy":
        # ----------------------------------------------------
        # 2024年1—10月旧模板
        # ----------------------------------------------------

        # 旧模板只有收入合计，
        # 没有可靠的收入子项。
        record[
            "income_detail_available"
        ] = False

        record[
            "income_total_calculated"
        ] = None

        record[
            "income_total_difference"
        ] = None

        # 旧模板经营分析只能采用Excel原始收入合计。
        record[
            "income_total_for_analysis"
        ] = record.get(
            "income_total_source"
        )

        # 旧模板只有驾驶员报账总额，
        # 没有驾驶员报账明细。
        record[
            "driver_expense_total_calculated"
        ] = None

        record[
            "driver_expense_total_difference"
        ] = None

        # 旧模板没有各项杂费明细。
        record[
            "misc_total_calculated"
        ] = None

        record[
            "misc_total_difference"
        ] = None

        expense_fields = (
            LEGACY_EXPENSE_COMPONENTS
        )

    else:
        # ----------------------------------------------------
        # 2024年11月以后的明细模板
        # ----------------------------------------------------

        record[
            "income_detail_available"
        ] = True

        # 根据13项收入明细重新计算收入。
        record[
            "income_total_calculated"
        ] = sum_fields(
            record,
            INCOME_DETAIL_FIELDS,
        )

        # 明细模板后续经营分析采用Python重算收入。
        record[
            "income_total_for_analysis"
        ] = record[
            "income_total_calculated"
        ]

        set_money_difference(
            record,
            "income_total_source",
            "income_total_calculated",
            "income_total_difference",
            "income_total_mismatch",
            flags,
        )

        # 根据报账明细重新计算报账小计。
        #
        # 报账明细和Excel报账小计分开保存，
        # 不能重复加入支出合计。
        record[
            "driver_expense_total_calculated"
        ] = sum_fields(
            record,
            DRIVER_EXPENSE_DETAIL_FIELDS,
        )

        set_money_difference(
            record,
            "driver_expense_total_source",
            "driver_expense_total_calculated",
            "driver_expense_total_difference",
            "driver_expense_total_mismatch",
            flags,
        )

        # 根据杂费明细重新计算杂费小计。
        record[
            "misc_total_calculated"
        ] = sum_fields(
            record,
            MISC_EXPENSE_DETAIL_FIELDS,
        )

        set_money_difference(
            record,
            "misc_total_source",
            "misc_total_calculated",
            "misc_total_difference",
            "misc_total_mismatch",
            flags,
        )

        expense_fields = (
            DETAILED_EXPENSE_COMPONENTS
        )

    # 重新计算支出合计。
    #
    # 这里只加入金额字段。
    #
    # fuel_quantity_actual：
    # 实际油气耗数量。
    #
    # fuel_quota_quantity：
    # 公司核定油气耗数量。
    #
    # 这两个字段都不能计入支出。
    record[
        "expense_total_calculated"
    ] = sum_fields(
        record,
        expense_fields,
    )

    set_money_difference(
        record,
        "expense_total_source",
        "expense_total_calculated",
        "expense_total_difference",
        "expense_total_mismatch",
        flags,
    )

    income_for_analysis = record.get(
        "income_total_for_analysis"
    )

    expense_calculated = record.get(
        "expense_total_calculated"
    )

    # Python利润 = 分析收入 - Python重算支出
    if (
        income_for_analysis is not None
        and expense_calculated is not None
    ):
        record[
            "profit_calculated"
        ] = round_decimal(
            (
                income_for_analysis
                - expense_calculated
            ),
            MONEY_QUANT,
        )

    else:
        record[
            "profit_calculated"
        ] = None

    set_money_difference(
        record,
        "profit_source",
        "profit_calculated",
        "profit_difference",
        "profit_mismatch",
        flags,
    )

    # 收入为0时，利润率没有有效含义。
    #
    # 此时保存为NULL，
    # 不能保存为0。
    if income_for_analysis in {
        None,
        Decimal("0.00"),
    }:
        record[
            "profit_margin_calculated"
        ] = None

        if (
            income_for_analysis
            == Decimal("0.00")
        ):
            flags.append("zero_income")

    else:
        record[
            "profit_margin_calculated"
        ] = round_decimal(
            (
                record["profit_calculated"]
                / income_for_analysis
            ),
            RATIO_QUANT,
        )

    # 比较Excel原始利润率与Python利润率。
    source_margin = record.get(
        "profit_margin_source"
    )

    calculated_margin = record.get(
        "profit_margin_calculated"
    )

    if (
        source_margin is not None
        and calculated_margin is not None
    ):
        margin_difference = abs(
            calculated_margin
            - source_margin
        )

        if (
            margin_difference
            > RATIO_TOLERANCE
        ):
            flags.append(
                "profit_margin_mismatch"
            )

    add_negative_value_flags(
        record,
        flags,
    )


# ============================================================
# 七、清洗单行车辆记录
# ============================================================

def clean_vehicle_row(
    formula_sheet,
    value_sheet,
    field_to_column,
    row_number,
    record_month,
    stage,
    file_path,
):
    """把Excel中的一行转换成标准月度记录。"""

    # 创建包含全部79个标准字段的空记录。
    record = {
        field_name: None
        for field_name
        in ALL_STANDARD_FIELDS
    }

    flags = []

    # 保存来源信息。
    #
    # 以后发现问题时，
    # 可以准确追溯到原Excel的具体工作表和行号。
    record.update(
        {
            "record_month": record_month,
            "source_workbook": (
                file_path.name
            ),
            "source_sheet": (
                formula_sheet.title
            ),
            "source_row_number": (
                row_number
            ),
            "template_stage": stage,
        }
    )

    # 按照当前表的列映射读取原始数据。
    for (
        field_name,
        column_number,
    ) in field_to_column.items():
        if (
            field_name
            not in RAW_STANDARD_FIELDS
        ):
            continue

        raw_value = read_cell_value(
            value_sheet,
            formula_sheet,
            row_number,
            column_number,
            field_name,
            flags,
        )

        record[field_name] = convert_value(
            field_name,
            raw_value,
            flags,
        )

    # 判断是否存在多人司机或疑似司机交接。
    record["driver_status"] = (
        detect_driver_status(
            record.get(
                "driver_name_raw"
            )
        )
    )

    if (
        record["driver_status"]
        != "single"
    ):
        flags.append(
            "driver_status:"
            f"{record['driver_status']}"
        )

    # 核心值为空时：
    #
    # 1. 不删除记录；
    # 2. 不擅自填0；
    # 3. 添加质量标记。
    required_values = (
        "vehicle_plate",
        "driver_name_raw",
        "income_total_source",
        "expense_total_source",
        "profit_source",
    )

    for field_name in required_values:
        if record.get(field_name) is None:
            flags.append(
                "missing_required_value:"
                f"{field_name}"
            )

    calculate_derived_fields(
        record,
        flags,
    )

    # 删除重复质量标记并排序。
    record["data_quality_flags"] = (
        "|".join(
            sorted(set(flags))
        )
    )

    return record


# ============================================================
# 八、读取18张正式工作表
# ============================================================

def collect_clean_records():
    """读取全部正式月表并执行清洗。"""

    records = []
    sheet_profiles = []
    workbook_cache = {}

    adopted_sheet_count = 0

    # 用于检查“同一个月同一辆车重复”。
    seen_month_vehicle = set()

    structural_errors = []

    try:
        for source in SOURCE_RANGES:
            file_path = find_workbook(
                source["file_keyword"]
            )

            # 同一个工作簿只打开两次：
            #
            # formula：
            # 保留Excel公式。
            #
            # value：
            # 读取Excel公式计算结果。
            if file_path not in workbook_cache:
                workbook_cache[file_path] = {
                    "formula": load_workbook(
                        file_path,
                        data_only=False,
                        read_only=False,
                    ),
                    "value": load_workbook(
                        file_path,
                        data_only=True,
                        read_only=False,
                    ),
                }

            formula_workbook = (
                workbook_cache[
                    file_path
                ]["formula"]
            )

            value_workbook = (
                workbook_cache[
                    file_path
                ]["value"]
            )

            for month in source["months"]:
                record_month = (
                    f"{source['year']}-"
                    f"{month:02d}"
                )

                stage = get_business_stage(
                    record_month
                )

                formula_sheet = (
                    find_month_sheet(
                        formula_workbook,
                        source["year"],
                        month,
                    )
                )

                value_sheet = (
                    value_workbook[
                        formula_sheet.title
                    ]
                )

                sheet_name = (
                    f"{file_path.name}/"
                    f"{formula_sheet.title}"
                )

                header_start_row = (
                    find_header_row(
                        formula_sheet
                    )
                )

                if header_start_row is None:
                    structural_errors.append(
                        f"{sheet_name}："
                        "没有找到表头起始行"
                    )
                    continue

                vehicle_rows = (
                    find_vehicle_rows(
                        value_sheet,
                        header_start_row,
                    )
                )

                if not vehicle_rows:
                    structural_errors.append(
                        f"{sheet_name}："
                        "没有找到车辆数据行"
                    )
                    continue

                header_end_row = (
                    get_header_end_row(
                        vehicle_rows
                    )
                )

                last_column = (
                    find_last_used_column(
                        formula_sheet,
                        header_start_row,
                        vehicle_rows,
                    )
                )

                mapping = build_column_mapping(
                    formula_sheet,
                    value_sheet,
                    header_start_row,
                    header_end_row,
                    last_column,
                    vehicle_rows,
                )

                for error in mapping["errors"]:
                    structural_errors.append(
                        f"{sheet_name}：{error}"
                    )

                # 保存当前工作表的结构信息，
                # 后面写入质量报告。
                sheet_profiles.append(
                    {
                        "record_month": (
                            record_month
                        ),
                        "sheet_name": (
                            sheet_name
                        ),
                        "stage": stage,
                        "vehicle_count": (
                            len(vehicle_rows)
                        ),
                        "mapped_count": (
                            len(
                                mapping[
                                    "field_to_column"
                                ]
                            )
                        ),
                        "ignored_columns": (
                            mapping[
                                "ignored_columns"
                            ]
                        ),
                        "unmapped_empty_columns": (
                            mapping[
                                "unmapped_empty_columns"
                            ]
                        ),
                    }
                )

                # 当前工作表存在结构错误时，
                # 不能继续清洗该表。
                if mapping["errors"]:
                    continue

                adopted_sheet_count += 1

                for row_number in vehicle_rows:
                    record = clean_vehicle_row(
                        formula_sheet,
                        value_sheet,
                        mapping[
                            "field_to_column"
                        ],
                        row_number,
                        record_month,
                        stage,
                        file_path,
                    )

                    unique_key = (
                        record_month,
                        record.get(
                            "vehicle_plate"
                        ),
                    )

                    # 一辆车同一个月只能有一条记录。
                    if (
                        unique_key
                        in seen_month_vehicle
                    ):
                        structural_errors.append(
                            f"{sheet_name}"
                            f"第{row_number}行："
                            "同月同车重复"
                            f"{unique_key}"
                        )
                        continue

                    seen_month_vehicle.add(
                        unique_key
                    )

                    records.append(record)

        # 正式工作表数量必须是18张。
        if (
            adopted_sheet_count
            != EXPECTED_SHEET_COUNT
        ):
            structural_errors.append(
                f"应读取"
                f"{EXPECTED_SHEET_COUNT}张"
                "正式月表，实际安全读取"
                f"{adopted_sheet_count}张"
            )

        # 结构错误属于高风险问题。
        #
        # 程序停止，不生成正式清洗CSV。
        if structural_errors:
            raise RuntimeError(
                "清洗前结构检查失败：\n- "
                + "\n- ".join(
                    structural_errors
                )
            )

        # 按月份和车号排序，
        # 保证每次运行输出顺序稳定。
        records.sort(
            key=lambda record: (
                record["record_month"],
                (
                    record.get(
                        "vehicle_plate"
                    )
                    or ""
                ),
            )
        )

        return (
            records,
            sheet_profiles,
            adopted_sheet_count,
        )

    finally:
        # 无论运行成功还是失败，
        # 都要关闭所有Excel工作簿。
        #
        # 否则Excel文件可能一直处于被占用状态。
        for workbooks in (
            workbook_cache.values()
        ):
            workbooks["formula"].close()
            workbooks["value"].close()


# ============================================================
# 九、生成标准CSV
# ============================================================

def format_csv_value(
    field_name,
    value,
):
    """把Python值转换成适合CSV保存的文本。"""

    if value is None:
        return ""

    # 金额固定保留2位小数。
    if (
        field_name in MONEY_FIELDS
        and isinstance(value, Decimal)
    ):
        return f"{value:.2f}"

    # 利润率固定保留6位小数。
    if (
        field_name in RATIO_FIELDS
        and isinstance(value, Decimal)
    ):
        return f"{value:.6f}"

    # 数量最多保留4位小数，
    # 同时删除没有意义的末尾0。
    if (
        field_name in QUANTITY_FIELDS
        and isinstance(value, Decimal)
    ):
        text = format(value, "f")
        text = text.rstrip("0")
        text = text.rstrip(".")

        return text or "0"

    # 布尔值保存为1和0，
    # 方便后续导入SQLite。
    if isinstance(value, bool):
        return "1" if value else "0"

    return str(value)


def write_clean_csv(records):
    """将标准记录写入CSV。

    使用utf-8-sig编码，
    这样使用Excel直接打开时中文不容易乱码。
    """

    OUTPUT_PATH.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    with OUTPUT_PATH.open(
        "w",
        encoding="utf-8-sig",
        newline="",
    ) as file:
        writer = csv.DictWriter(
            file,
            fieldnames=OUTPUT_FIELDS,
        )

        writer.writeheader()

        for record in records:
            writer.writerow(
                {
                    field_name: (
                        format_csv_value(
                            field_name,
                            record.get(
                                field_name
                            ),
                        )
                    )
                    for field_name
                    in OUTPUT_FIELDS
                }
            )


# ============================================================
# 十、生成数据质量报告
# ============================================================

def build_quality_report(
    records,
    sheet_profiles,
    sheet_count,
):
    """生成数据质量报告。"""

    month_counts = Counter(
        record["record_month"]
        for record in records
    )

    stage_counts = Counter(
        record["template_stage"]
        for record in records
    )

    issue_records = [
        record
        for record in records
        if record.get(
            "data_quality_flags"
        )
    ]

    flag_counts = Counter()

    for record in issue_records:
        flags = record[
            "data_quality_flags"
        ].split("|")

        flag_counts.update(flags)

    lines = [
        "FleetMind-CN-V1 数据清洗质量报告",
        "=" * 80,
        f"正式采用工作表：{sheet_count}张",
        f"标准月度记录：{len(records)}条",
        (
            f"预期月度记录："
            f"约{EXPECTED_RECORD_COUNT}条"
        ),
        (
            f"带质量标记记录："
            f"{len(issue_records)}条"
        ),
        "",
        (
            "差异计算口径："
            "Python计算值 - Excel原始值"
        ),
        (
            f"金额差异容忍范围："
            f"±{MONEY_TOLERANCE}元"
        ),
        (
            f"利润率差异容忍范围："
            f"±{RATIO_TOLERANCE}"
        ),
        "",
        "各月记录数量：",
    ]

    for month in sorted(month_counts):
        lines.append(
            f"  {month}："
            f"{month_counts[month]}条"
        )

    lines.extend(
        [
            "",
            "各模板阶段记录数量：",
        ]
    )

    for stage in (
        "legacy",
        "detail_v1",
        "detail_v2",
    ):
        lines.append(
            f"  {stage}："
            f"{stage_counts[stage]}条"
        )

    lines.extend(
        [
            "",
            "质量标记统计：",
        ]
    )

    if flag_counts:
        for (
            flag,
            count,
        ) in flag_counts.most_common():
            lines.append(
                f"  {flag}：{count}条"
            )

    else:
        lines.append("  无")

    lines.extend(
        [
            "",
            "工作表结构摘要：",
        ]
    )

    for profile in sheet_profiles:
        lines.append(
            f"  {profile['record_month']} | "
            f"{profile['sheet_name']} | "
            f"{profile['vehicle_count']}条记录 | "
            f"{profile['mapped_count']}个映射字段"
        )

        for (
            column_number,
            header_path,
            reason,
        ) in profile[
            "ignored_columns"
        ]:
            lines.append(
                f"    忽略第"
                f"{column_number}列："
                f"{header_path}"
                f"（{reason}）"
            )

        for (
            column_number,
            header_path,
        ) in profile[
            "unmapped_empty_columns"
        ]:
            lines.append(
                "    未映射但整列为空："
                f"第{column_number}列 "
                f"{header_path}"
            )

    lines.extend(
        [
            "",
            "带质量标记的记录明细：",
        ]
    )

    if issue_records:
        for record in issue_records:
            lines.append(
                f"  {record['record_month']} | "
                f"{record.get('vehicle_plate') or '无车号'} | "
                f"{record.get('driver_name_raw') or '无司机'} | "
                f"原表第"
                f"{record['source_row_number']}行 | "
                f"{record['data_quality_flags']}"
            )

    else:
        lines.append("  无")

    # 346条只是根据当前Excel统计出的预期数量。
    # 数量变化不直接判定为程序错误，
    # 但需要在报告中提醒人工检查。
    if len(records) != EXPECTED_RECORD_COUNT:
        lines.extend(
            [
                "",
                "记录数量提醒：",
                (
                    f"  实际记录不是"
                    f"{EXPECTED_RECORD_COUNT}条，"
                    "请结合各月车辆数量检查。"
                ),
            ]
        )

    return "\n".join(lines)


# ============================================================
# 十一、输出字段配置自检
# ============================================================

def validate_output_fields():
    """检查CSV是否完整覆盖79个标准字段。"""

    output_field_set = set(
        OUTPUT_FIELDS
    )

    errors = []

    # 元组长度和集合长度不同，
    # 说明CSV字段中存在重复项。
    if (
        len(OUTPUT_FIELDS)
        != len(output_field_set)
    ):
        errors.append(
            "OUTPUT_FIELDS中存在重复字段"
        )

    missing_fields = sorted(
        ALL_STANDARD_FIELDS
        - output_field_set
    )

    extra_fields = sorted(
        output_field_set
        - ALL_STANDARD_FIELDS
    )

    if missing_fields:
        errors.append(
            "CSV缺少字段："
            + "、".join(missing_fields)
        )

    if extra_fields:
        errors.append(
            "CSV存在未登记字段："
            + "、".join(extra_fields)
        )

    if errors:
        raise ValueError(
            "输出配置错误：\n- "
            + "\n- ".join(errors)
        )


# ============================================================
# 十二、程序入口
# ============================================================

def main():
    """程序入口。

    程序会先完成全部只读检查。

    只有在：
    - 表头结构正确；
    - 没有有数据但未映射的列；
    - 没有同月同车重复；
    - 18张月表全部安全读取；

    的情况下，才会生成正式CSV。
    """

    parser = argparse.ArgumentParser(
        description=(
            "清洗FleetMind正式采用的"
            "18张车辆月度表"
        )
    )

    parser.add_argument(
        "--check-only",
        action="store_true",
        help=(
            "只读试运行，"
            "不生成CSV和质量报告"
        ),
    )

    args = parser.parse_args()

    print("正在检查79个标准字段……")

    validate_output_fields()

    print("正在只读检查18张正式月表……")

    (
        records,
        sheet_profiles,
        sheet_count,
    ) = collect_clean_records()

    issue_count = sum(
        bool(
            record.get(
                "data_quality_flags"
            )
        )
        for record in records
    )

    print("\n结构检查通过")

    print(
        f"正式采用工作表："
        f"{sheet_count}张"
    )

    print(
        f"清洗得到月度记录："
        f"{len(records)}条"
    )

    print(
        f"带质量标记记录："
        f"{issue_count}条"
    )

    if len(records) != EXPECTED_RECORD_COUNT:
        print(
            f"提醒：记录数量与约"
            f"{EXPECTED_RECORD_COUNT}条"
            "的预期不一致。"
        )

    # 试运行模式到此结束。
    #
    # 不生成文件，也不会修改原始Excel。
    if args.check_only:
        print("\n当前为--check-only模式。")
        print(
            "没有生成文件，"
            "也没有修改原始Excel。"
        )
        return

    # 结构检查全部通过后，
    # 才生成正式标准CSV。
    write_clean_csv(records)

    report = build_quality_report(
        records,
        sheet_profiles,
        sheet_count,
    )

    REPORT_PATH.parent.mkdir(
        parents=True,
        exist_ok=True,
    )

    REPORT_PATH.write_text(
        report,
        encoding="utf-8",
    )

    print("\n清洗完成")
    print(f"标准数据：{OUTPUT_PATH}")
    print(f"质量报告：{REPORT_PATH}")
    print("原始Excel没有被修改。")


if __name__ == "__main__":
    main()
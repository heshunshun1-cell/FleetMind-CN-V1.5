"""
FleetMind Excel统一字段映射配置。

作用：
1. 将9种Excel模板的不同表头统一为标准字段；
2. 区分文本、次数、数量、金额和比例字段；
3. 固定收入、驾驶员报账、杂费及总支出的计算组成；
4. 标记重复列、辅助列和不导入列。

本文件只保存配置，不读取或修改Excel。
"""

import re


# ============================================================
# 一、表头标准化
# ============================================================

def normalize_header_path(header_path):
    """统一表头格式，避免空格和符号差异影响匹配。"""

    if header_path is None:
        return ""

    text = str(header_path)

    replacements = {
        "＞": ">",
        "（": "(",
        "）": ")",
        "／": "/",
        "公斤数": "公斤",
    }

    for old_text, new_text in replacements.items():
        text = text.replace(old_text, new_text)

    # 删除所有空格、换行和制表符
    text = re.sub(r"\s+", "", text)

    return text.strip(">")


# ============================================================
# 二、Excel表头 → FleetMind标准字段
# ============================================================

FIELD_ALIASES = {
    # --------------------------------------------------------
    # 基础字段
    # --------------------------------------------------------
    "vehicle_plate": (
        "车号",
        "车牌",
        "车牌号",
    ),
    "driver_name_raw": (
        "驾驶员>姓名",
        "驾驶员",
        "司机>姓名",
        "司机",
    ),
    "long_trip_count": (
        "总趟数>长途",
    ),
    "short_trip_count": (
        "总趟数>短途",
    ),
    "total_mileage_km": (
        "总里程>(KM)",
        "总里程>KM",
        "总里程",
    ),

    # --------------------------------------------------------
    # 收入字段
    # --------------------------------------------------------
    "income_freight": (
        "收入>运费",
    ),
    "income_overweight_storage": (
        "收入>超重堆存",
    ),
    "income_order_exchange": (
        "收入>换单",
    ),
    "income_loading_unloading": (
        "收入>卸货装货",
    ),
    "income_unpacking": (
        "收入>拆箱",
    ),
    "income_detention": (
        "收入>滞箱费",
    ),
    "income_container_repair": (
        "收入>修箱",
    ),
    "income_special_return": (
        "收入>特返",
    ),
    "income_crane": (
        "收入>吊车",
    ),
    "income_internal_transfer": (
        "收入>内转",
    ),
    "income_washing": (
        "收入>洗箱",
    ),
    "income_weighing": (
        "收入>过磅",
    ),
    "income_other": (
        "收入>其他",
    ),
    "income_total_source": (
        # 2024年1—10月旧模板
        "收入",

        # 2024年11月以后明细模板
        "收入>合计",
    ),

    # --------------------------------------------------------
    # 基础支出字段
    # --------------------------------------------------------
    "vehicle_inspection_cost": (
        "审车费",
        "支出>审车费",
    ),
    "toll_cost": (
        "支出>过路费",
    ),

    # --------------------------------------------------------
    # 驾驶员报账
    # --------------------------------------------------------
    "driver_expense_parking": (
        "支出>驾驶员报账>停车费",
    ),
    "driver_expense_loading_unloading": (
        "支出>驾驶员报账>卸货装货",
    ),
    "driver_expense_container_transfer": (
        "支出>驾驶员报账>调箱费",
    ),
    "driver_expense_special_return_unlock": (
        "支出>驾驶员报账>特返/解锁",
    ),
    "driver_expense_washing": (
        "支出>驾驶员报账>洗箱",
    ),
    "driver_expense_weighing": (
        "支出>驾驶员报账>过磅费",
    ),
    "driver_expense_printing": (
        "支出>驾驶员报账>打印费",
    ),
    "driver_expense_fine": (
        "支出>驾驶员报账>罚款",
    ),
    "driver_expense_other": (
        "支出>驾驶员报账>其他",
    ),
    "driver_expense_total_source": (
        # 旧模板只有报账总额
        "支出>报账",

        # 新模板提供报账明细及小计
        "支出>驾驶员报账>小计",
    ),

    # --------------------------------------------------------
    # 油气耗
    # --------------------------------------------------------
    "fuel_quantity_actual": (
        "支出>油耗>升(实际)",
        "支出>油气耗>升/公斤",
    ),
    "fuel_cost_actual": (
        "支出>油耗>金额(实际)",
        "支出>油气耗>金额",
    ),
    "fuel_quota_quantity": (
        "支出>油耗>公司核定/升",
    ),

    # --------------------------------------------------------
    # 各项杂费
    # --------------------------------------------------------
    "misc_overweight_storage": (
        "支出>各项杂费>超重堆存",
    ),
    "misc_order_exchange": (
        "支出>各项杂费>换单",
    ),
    "misc_loading_unloading": (
        "支出>各项杂费>卸货装货",
    ),
    "misc_unpacking": (
        "支出>各项杂费>拆箱",
    ),
    "misc_washing": (
        "支出>各项杂费>洗箱",
    ),
    "misc_container_repair": (
        "支出>各项杂费>修箱",
    ),
    "misc_detention": (
        "支出>各项杂费>滞箱费",
    ),
    "misc_crane": (
        "支出>各项杂费>吊车",
    ),
    "misc_internal_transfer": (
        "支出>各项杂费>内转",
    ),
    "misc_vehicle_vessel_tax": (
        "支出>各项杂费>车船税",
    ),
    "misc_other": (
        "支出>各项杂费>其他",
    ),
    "misc_total_source": (
        "支出>各项杂费>小计",
    ),

    # --------------------------------------------------------
    # 修理、轮胎、保险及人工
    # --------------------------------------------------------
    "repair_parts_cost": (
        "支出>修理>配件",
    ),
    "repair_cost": (
        "支出>修理>修理费",
        "支出>修理费轮胎>修理费",
    ),
    "outsourced_repair_cost": (
        "支出>修理>外修",
    ),
    "tire_cost": (
        "支出>修理>轮胎",
        "支出>修理费轮胎>轮胎",
    ),
    "vehicle_package_cost": (
        "支出>车辆保险/套餐>停车费分摊",
        "支出>车辆保险/套餐>分摊",
    ),
    "wage_cost": (
        "支出>工资",
    ),
    "social_insurance_cost": (
        "支出>社医保",
    ),

    # --------------------------------------------------------
    # 旧模板独有支出
    # --------------------------------------------------------
    "legacy_parking_cost": (
        "支出>停车费",
    ),
    "gps_cost": (
        "支出>GPS",
    ),

    # --------------------------------------------------------
    # Excel原始经营结果
    # --------------------------------------------------------
    "expense_total_source": (
        "支出合计",
    ),
    "profit_source": (
        "利润",
    ),
    "profit_margin_source": (
        "利润率",
    ),
}


def build_header_to_field():
    """把字段别名转换成便于查询的反向映射。"""

    header_to_field = {}

    for standard_field, aliases in FIELD_ALIASES.items():
        for alias in aliases:
            normalized_alias = normalize_header_path(alias)

            existing_field = header_to_field.get(
                normalized_alias
            )

            if (
                existing_field is not None
                and existing_field != standard_field
            ):
                raise ValueError(
                    f"表头别名冲突：{alias}同时映射到"
                    f"{existing_field}和{standard_field}"
                )

            header_to_field[normalized_alias] = (
                standard_field
            )

    return header_to_field


HEADER_TO_FIELD = build_header_to_field()


def resolve_standard_field(header_path):
    """根据Excel完整表头返回FleetMind标准字段。"""

    normalized_header = normalize_header_path(
        header_path
    )

    return HEADER_TO_FIELD.get(normalized_header)


# ============================================================
# 三、字段类型
# ============================================================

SOURCE_METADATA_FIELDS = {
    "record_month",
    "source_workbook",
    "source_sheet",
    "source_row_number",
    "template_stage",
}

TEXT_FIELDS = {
    "record_month",
    "vehicle_plate",
    "driver_name_raw",
    "driver_status",
    "source_workbook",
    "source_sheet",
    "template_stage",
    "data_quality_flags",
}

INTEGER_FIELDS = {
    "source_row_number",
    "long_trip_count",
    "short_trip_count",
    "total_trip_count",
}

QUANTITY_FIELDS = {
    "total_mileage_km",
    "fuel_quantity_actual",
    "fuel_quota_quantity",
}

MONEY_FIELDS = {
    # 收入
    "income_freight",
    "income_overweight_storage",
    "income_order_exchange",
    "income_loading_unloading",
    "income_unpacking",
    "income_detention",
    "income_container_repair",
    "income_special_return",
    "income_crane",
    "income_internal_transfer",
    "income_washing",
    "income_weighing",
    "income_other",
    "income_total_source",
    "income_total_calculated",
    "income_total_difference",
    "income_total_for_analysis",

    # 基础支出
    "vehicle_inspection_cost",
    "toll_cost",

    # 驾驶员报账
    "driver_expense_parking",
    "driver_expense_loading_unloading",
    "driver_expense_container_transfer",
    "driver_expense_special_return_unlock",
    "driver_expense_washing",
    "driver_expense_weighing",
    "driver_expense_printing",
    "driver_expense_fine",
    "driver_expense_other",
    "driver_expense_total_source",
    "driver_expense_total_calculated",
    "driver_expense_total_difference",

    # 油气耗
    "fuel_cost_actual",

    # 各项杂费
    "misc_overweight_storage",
    "misc_order_exchange",
    "misc_loading_unloading",
    "misc_unpacking",
    "misc_washing",
    "misc_container_repair",
    "misc_detention",
    "misc_crane",
    "misc_internal_transfer",
    "misc_vehicle_vessel_tax",
    "misc_other",
    "misc_total_source",
    "misc_total_calculated",
    "misc_total_difference",

    # 其他支出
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
}

RATIO_FIELDS = {
    "profit_margin_source",
    "profit_margin_calculated",
}

BOOLEAN_FIELDS = {
    "income_detail_available",
}


# ============================================================
# 四、计算字段组成
# ============================================================

INCOME_DETAIL_FIELDS = (
    "income_freight",
    "income_overweight_storage",
    "income_order_exchange",
    "income_loading_unloading",
    "income_unpacking",
    "income_detention",
    "income_container_repair",
    "income_special_return",
    "income_crane",
    "income_internal_transfer",
    "income_washing",
    "income_weighing",
    "income_other",
)

DRIVER_EXPENSE_DETAIL_FIELDS = (
    "driver_expense_parking",
    "driver_expense_loading_unloading",
    "driver_expense_container_transfer",
    "driver_expense_special_return_unlock",
    "driver_expense_washing",
    "driver_expense_weighing",
    "driver_expense_printing",
    "driver_expense_fine",
    "driver_expense_other",
)

MISC_EXPENSE_DETAIL_FIELDS = (
    "misc_overweight_storage",
    "misc_order_exchange",
    "misc_loading_unloading",
    "misc_unpacking",
    "misc_washing",
    "misc_container_repair",
    "misc_detention",
    "misc_crane",
    "misc_internal_transfer",
    "misc_vehicle_vessel_tax",
    "misc_other",
)


# 2024年1—10月旧模板的支出组成
LEGACY_EXPENSE_COMPONENTS = (
    "vehicle_inspection_cost",
    "toll_cost",
    "driver_expense_total_source",
    "fuel_cost_actual",
    "legacy_parking_cost",
    "gps_cost",
    "repair_parts_cost",
    "repair_cost",
    "outsourced_repair_cost",
    "tire_cost",
    "vehicle_package_cost",
    "wage_cost",
    "social_insurance_cost",
)


# 2024年11月以后明细模板的支出组成
#
# 注意：
# 这里使用重新计算的驾驶员报账和杂费小计，
# 不能再把各明细重复加入支出合计。
DETAILED_EXPENSE_COMPONENTS = (
    "vehicle_inspection_cost",
    "toll_cost",
    "driver_expense_total_calculated",
    "fuel_cost_actual",
    "misc_total_calculated",
    "repair_cost",
    "tire_cost",
    "vehicle_package_cost",
    "wage_cost",
    "social_insurance_cost",
)


# ============================================================
# 五、模板阶段
# ============================================================

BUSINESS_STAGES = {
    "legacy": {
        "start_month": "2024-01",
        "end_month": "2024-10",
        "description": "旧版汇总模板",
        "income_detail_available": False,
    },
    "detail_v1": {
        "start_month": "2024-11",
        "end_month": "2025-01",
        "description": "收入和支出明细模板V1",
        "income_detail_available": True,
    },
    "detail_v2": {
        "start_month": "2025-02",
        "end_month": "2025-06",
        "description": "收入和支出明细模板V2",
        "income_detail_available": True,
    },
}


def get_business_stage(record_month):
    """根据YYYY-MM格式的月份判断业务模板阶段。"""

    for stage_name, stage_config in (
        BUSINESS_STAGES.items()
    ):
        if (
            stage_config["start_month"]
            <= record_month
            <= stage_config["end_month"]
        ):
            return stage_name

    raise ValueError(
        f"月份不在V1正式数据范围内：{record_month}"
    )


# ============================================================
# 六、不导入和重复列规则
# ============================================================

# 完全没有业务含义的表头
IGNORED_HEADER_PATHS = {
    "空白表头",
}

# Excel末尾存在重复的车号和驾驶员。
# 清洗程序只能采用第一次出现的字段。
FIRST_OCCURRENCE_ONLY_FIELDS = {
    "vehicle_plate",
    "driver_name_raw",
}

# 这些字段只用于Excel校验，不直接作为正式数据来源：
#
# 1. 旧模板X/Y、AV/AW、AW/AX、BA/BB重复车号和司机；
# 2. 2024年1—3月Z、AA空白辅助列；
# 3. 2024年1月M列无字段名且无有效值；
# 4. Excel公式错误单元格。
#
# 后续clean_workbooks.py将通过“空白表头、重复字段、
# Excel错误类型”自动排除，不依赖固定列字母。


# ============================================================
# 七、完整标准字段
# ============================================================

DERIVED_FIELDS = {
    "driver_status",
    "total_trip_count",
    "income_detail_available",
    "income_total_calculated",
    "income_total_difference",
    "income_total_for_analysis",
    "driver_expense_total_calculated",
    "driver_expense_total_difference",
    "misc_total_calculated",
    "misc_total_difference",
    "expense_total_calculated",
    "expense_total_difference",
    "profit_calculated",
    "profit_difference",
    "profit_margin_calculated",
    "data_quality_flags",
}

RAW_STANDARD_FIELDS = set(FIELD_ALIASES)

ALL_STANDARD_FIELDS = (
    SOURCE_METADATA_FIELDS
    | RAW_STANDARD_FIELDS
    | DERIVED_FIELDS
)


# ============================================================
# 八、配置自检
# ============================================================

def validate_configuration():
    """检查映射和计算配置是否存在拼写或字段遗漏。"""

    errors = []

    calculation_groups = {
        "收入明细": INCOME_DETAIL_FIELDS,
        "驾驶员报账明细": (
            DRIVER_EXPENSE_DETAIL_FIELDS
        ),
        "各项杂费明细": (
            MISC_EXPENSE_DETAIL_FIELDS
        ),
        "旧模板支出": LEGACY_EXPENSE_COMPONENTS,
        "明细模板支出": (
            DETAILED_EXPENSE_COMPONENTS
        ),
    }

    for group_name, field_names in (
        calculation_groups.items()
    ):
        for field_name in field_names:
            if field_name not in ALL_STANDARD_FIELDS:
                errors.append(
                    f"{group_name}引用了不存在的字段："
                    f"{field_name}"
                )

    numeric_groups = {
        "整数": INTEGER_FIELDS,
        "数量": QUANTITY_FIELDS,
        "金额": MONEY_FIELDS,
        "比例": RATIO_FIELDS,
    }

    seen_fields = {}

    for group_name, field_names in numeric_groups.items():
        for field_name in field_names:
            previous_group = seen_fields.get(field_name)

            if previous_group is not None:
                errors.append(
                    f"{field_name}同时属于"
                    f"{previous_group}和{group_name}"
                )

            seen_fields[field_name] = group_name

            if field_name not in ALL_STANDARD_FIELDS:
                errors.append(
                    f"{group_name}字段未登记：{field_name}"
                )

    if errors:
        raise ValueError(
            "字段配置检查失败：\n- "
            + "\n- ".join(errors)
        )

    return {
        "standard_fields": len(ALL_STANDARD_FIELDS),
        "excel_aliases": len(HEADER_TO_FIELD),
        "income_components": len(
            INCOME_DETAIL_FIELDS
        ),
        "driver_expense_components": len(
            DRIVER_EXPENSE_DETAIL_FIELDS
        ),
        "misc_expense_components": len(
            MISC_EXPENSE_DETAIL_FIELDS
        ),
    }


def main():
    """单独运行本文件时执行配置自检。"""

    result = validate_configuration()

    print("FleetMind字段映射配置检查通过")
    print(
        f"标准字段数量："
        f"{result['standard_fields']}"
    )
    print(
        f"Excel表头别名数量："
        f"{result['excel_aliases']}"
    )
    print(
        f"收入明细字段："
        f"{result['income_components']}个"
    )
    print(
        "驾驶员报账明细字段："
        f"{result['driver_expense_components']}个"
    )
    print(
        f"杂费明细字段："
        f"{result['misc_expense_components']}个"
    )


if __name__ == "__main__":
    main()
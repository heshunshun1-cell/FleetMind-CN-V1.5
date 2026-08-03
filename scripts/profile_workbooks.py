from pathlib import Path
import re

from openpyxl import load_workbook


# 原始Excel文件夹
RAW_DIR = Path("data/raw")

# Excel常见错误值
EXCEL_ERRORS = {
    "#DIV/0!",
    "#VALUE!",
    "#REF!",
    "#NAME?",
    "#N/A",
    "#NUM!",
    "#NULL!",
}

# 中国大陆车牌的基础格式
PLATE_PATTERN = re.compile(
    r"^[京津沪渝冀豫云辽黑湘皖鲁新苏浙赣鄂桂甘晋蒙陕吉闽贵粤青藏川宁琼]"
    r"[A-Z][A-Z0-9]{5,6}$"
)

# 年月格式，例如2024年7月
PERIOD_PATTERN = re.compile(
    r"(20\d{2})\s*年\s*(1[0-2]|[1-9])\s*月"
)

# 多名驾驶员常见分隔符
DRIVER_SEPARATOR_PATTERN = re.compile(r"[/／、,，;&；]")


def clean_text(value):
    """清理文本中的空格和换行。"""

    if value is None:
        return ""

    return re.sub(r"\s+", "", str(value))


def is_plate_number(value):
    """判断单元格内容是否像车牌号。"""

    text = clean_text(value).upper()
    return bool(PLATE_PATTERN.fullmatch(text))


def read_top_text(worksheet, max_rows=10, max_columns=20):
    """读取工作表前几行，用于识别标题和年月。"""

    texts = []

    for row in worksheet.iter_rows(
        min_row=1,
        max_row=min(max_rows, worksheet.max_row),
        min_col=1,
        max_col=min(max_columns, worksheet.max_column),
        values_only=True,
    ):
        for value in row:
            if value is not None:
                texts.append(str(value))

    return " ".join(texts)


def extract_month(text):
    """从文本中提取单个月份。"""

    # 1-6月、1-12月属于月份范围，不作为单个月份
    if re.search(r"\d+\s*[-—至]\s*\d+\s*月", text):
        return None

    match = re.search(r"(?<!\d)(1[0-2]|[1-9])\s*月", text)

    if match:
        return int(match.group(1))

    return None


def detect_year_month(worksheet, file_name):
    """优先根据Excel内部标题识别真实年月。"""

    top_text = read_top_text(worksheet)

    # 优先识别Excel内部的完整年月
    match = PERIOD_PATTERN.search(top_text)

    if match:
        return int(match.group(1)), int(match.group(2)), "工作表内部标题"

    # 其次检查工作表名称
    match = PERIOD_PATTERN.search(worksheet.title)

    if match:
        return int(match.group(1)), int(match.group(2)), "工作表名称"

    # 最后使用文件名中的年份
    year_match = re.search(r"(20\d{2})", file_name)
    month = extract_month(worksheet.title)

    if year_match and month:
        return int(year_match.group(1)), month, "文件名和工作表名称"

    return None, None, "无法确认"


def find_header_row(worksheet):
    """查找车号字段所在的表头行。"""

    header_names = {"车号", "车牌", "车牌号"}

    # 空白工作表直接返回
    max_row = worksheet.max_row or 0
    max_column = worksheet.max_column or 0

    if max_row < 1 or max_column < 1:
        return None

    scan_rows = min(10, max_row)
    scan_columns = min(100, max_column)

    # 使用iter_rows，兼容只读模式和空白工作表
    for row_number, row in enumerate(
        worksheet.iter_rows(
            min_row=1,
            max_row=scan_rows,
            min_col=1,
            max_col=scan_columns,
            values_only=True,
        ),
        start=1,
    ):
        for value in row:
            if clean_text(value) in header_names:
                return row_number

    return None


def find_vehicle_records(worksheet):
    """提取工作表中的车辆记录。"""

    records = []

    for row in worksheet.iter_rows(
        min_row=1,
        max_row=worksheet.max_row,
        min_col=1,
        max_col=2,
    ):
        plate_value = row[0].value
        driver_value = row[1].value if len(row) > 1 else None

        if is_plate_number(plate_value):
            records.append(
                {
                    "row": row[0].row,
                    "plate_number": clean_text(plate_value).upper(),
                    "driver_name": clean_text(driver_value),
                }
            )

    return records


def count_used_columns(worksheet, vehicle_records):
    """统计表头和前几条数据实际使用的列数。"""

    if vehicle_records:
        last_row = min(vehicle_records[0]["row"] + 5, worksheet.max_row)
    else:
        last_row = min(10, worksheet.max_row)

    last_used_column = 0

    for row in worksheet.iter_rows(
        min_row=1,
        max_row=last_row,
        min_col=1,
        max_col=worksheet.max_column,
    ):
        for cell in row:
            if cell.value is not None:
                last_used_column = max(last_used_column, cell.column)

    return last_used_column


def find_driver_issues(vehicle_records):
    """查找可能存在驾驶员交接的记录。"""

    issues = []

    for record in vehicle_records:
        driver_name = record["driver_name"]

        if not driver_name:
            continue

        # 姓名中含有分隔符，可能是多人交接
        if DRIVER_SEPARATOR_PATTERN.search(driver_name):
            issues.append(
                {
                    **record,
                    "reason": "包含多名驾驶员分隔符",
                }
            )
            continue

        # 连续中文字符过长，可能是两个姓名连在一起
        if re.fullmatch(r"[\u4e00-\u9fff]{5,}", driver_name):
            issues.append(
                {
                    **record,
                    "reason": "姓名长度异常，可能存在多人交接",
                }
            )

    return issues


def count_formulas(worksheet):
    """统计工作表中的公式数量。"""

    formula_count = 0

    for row in worksheet.iter_rows():
        for cell in row:
            if cell.data_type == "f":
                formula_count += 1

    return formula_count


def find_formula_errors(worksheet):
    """查找Excel缓存结果中的公式错误。"""

    errors = []

    for row in worksheet.iter_rows():
        for cell in row:
            value = cell.value

            if cell.data_type == "e" or value in EXCEL_ERRORS:
                errors.append(
                    {
                        "cell": cell.coordinate,
                        "value": value,
                    }
                )

    return errors


def profile_sheet(formula_sheet, value_sheet, file_name):
    """汇总一张工作表的摸底结果。"""

    year, month, period_source = detect_year_month(
        value_sheet,
        file_name,
    )

    vehicle_records = find_vehicle_records(value_sheet)

    return {
        "sheet_name": value_sheet.title,
        "year": year,
        "month": month,
        "period_source": period_source,
        "header_row": find_header_row(value_sheet),
        "column_count": count_used_columns(
            value_sheet,
            vehicle_records,
        ),
        "vehicle_count": len(vehicle_records),
        "formula_count": count_formulas(formula_sheet),
        "formula_errors": find_formula_errors(value_sheet),
        "driver_issues": find_driver_issues(vehicle_records),
    }


def format_period(year, month):
    """把年月转换成便于阅读的格式。"""

    if year is None or month is None:
        return "待确认"

    return f"{year}-{month:02d}"


def print_sheet_result(result):
    """在终端显示一张工作表的结果。"""

    period = format_period(
        result["year"],
        result["month"],
    )

    print(f"\n工作表：{result['sheet_name']}")
    print(f"  推测年月：{period}")
    print(f"  年月来源：{result['period_source']}")

    if result["header_row"] is None:
        print("  表头位置：未识别")
    else:
        print(f"  表头位置：第{result['header_row']}行")
        
    print(f"  有效列数：{result['column_count']}")
    print(f"  车辆记录：{result['vehicle_count']}条")
    print(f"  公式数量：{result['formula_count']}个")
    print(f"  公式错误：{len(result['formula_errors'])}个")

    # 最多展示5个公式错误
    for error in result["formula_errors"][:5]:
        print(
            f"    - {error['cell']}：{error['value']}"
        )

    if len(result["formula_errors"]) > 5:
        remaining = len(result["formula_errors"]) - 5
        print(f"    - 另外还有{remaining}个错误")

    print(
        f"  驾驶员异常："
        f"{len(result['driver_issues'])}条"
    )

    for issue in result["driver_issues"]:
        print(
            f"    - 第{issue['row']}行 "
            f"{issue['plate_number']} "
            f"{issue['driver_name']}："
            f"{issue['reason']}"
        )


def profile_workbook(file_path):
    """扫描一个Excel工作簿。"""

    print("\n" + "=" * 60)
    print(f"工作簿：{file_path.name}")
    print("=" * 60)

    # 保留公式，用于统计公式数量
    formula_workbook = load_workbook(
        file_path,
        read_only=True,
        data_only=False,
    )

    # 读取公式缓存结果，用于检查错误
    value_workbook = load_workbook(
        file_path,
        read_only=True,
        data_only=True,
    )

    workbook_vehicle_count = 0
    workbook_error_count = 0

    for formula_sheet in formula_workbook.worksheets:
        value_sheet = value_workbook[formula_sheet.title]

        result = profile_sheet(
            formula_sheet,
            value_sheet,
            file_path.name,
        )

        workbook_vehicle_count += result["vehicle_count"]
        workbook_error_count += len(
            result["formula_errors"]
        )

        print_sheet_result(result)

    print("\n工作簿汇总")
    print(f"  原始车辆候选行：{workbook_vehicle_count}条")
    print(f"  公式错误总数：{workbook_error_count}个")

    # 关闭工作簿
    formula_workbook.close()
    value_workbook.close()


def main():
    """程序入口。"""

    if not RAW_DIR.exists():
        print(f"没有找到文件夹：{RAW_DIR}")
        print("请先创建data/raw并放入原始Excel。")
        return

    excel_files = sorted(
        file_path
        for file_path in RAW_DIR.glob("*.xlsx")
        if not file_path.name.startswith("~$")
    )

    if not excel_files:
        print(f"{RAW_DIR}中没有找到xlsx文件。")
        return

    print("FleetMind Excel数据摸底")
    print(f"发现{len(excel_files)}个Excel文件。")

    for file_path in excel_files:
        profile_workbook(file_path)

    print("\n" + "=" * 60)
    print("摸底完成")
    print("注意：原始候选行包含重复表和暂不采用的数据。")
    print("正式清洗后的目标记录约为346条。")
    print("=" * 60)


if __name__ == "__main__":
    main()
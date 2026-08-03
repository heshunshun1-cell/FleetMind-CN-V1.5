from collections import OrderedDict
from pathlib import Path
import re

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter


# 原始Excel文件夹
RAW_DIR = Path("data/raw")

# 表头报告保存位置
REPORT_PATH = Path("reports/header_profile.txt")

# 中国大陆车牌基础格式
PLATE_PATTERN = re.compile(
    r"^[京津沪渝冀豫云辽黑湘皖鲁新苏浙赣鄂桂甘晋蒙陕吉闽贵粤青藏川宁琼]"
    r"[A-Z][A-Z0-9]{5,6}$"
)

# V1正式采用的数据范围
SOURCE_RANGES = [
    {
        "label": "2024年1—6月",
        "file_keyword": "2024年单车状况表",
        "year": 2024,
        "months": range(1, 7),
    },
    {
        "label": "2024年7—12月",
        "file_keyword": "2025年单车状况表",
        "year": 2024,
        "months": range(7, 13),
    },
    {
        "label": "2025年1—6月",
        "file_keyword": "2025年单车状况表",
        "year": 2025,
        "months": range(1, 7),
    },
]


def clean_text(value):
    """清理文本中的空格、换行和制表符。"""

    if value is None:
        return ""

    return re.sub(r"\s+", "", str(value))


def display_value(value, max_length=50):
    """把单元格内容转换成适合报告展示的文本。"""

    if value is None:
        return ""

    text = str(value).replace("\n", " ").strip()

    if len(text) > max_length:
        return text[:max_length] + "..."

    return text


def is_plate_number(value):
    """判断内容是否像车牌号。"""

    text = clean_text(value).upper()
    return bool(PLATE_PATTERN.fullmatch(text))


def find_workbook(file_keyword):
    """根据文件名关键词查找Excel工作簿。"""

    matches = sorted(
        file_path
        for file_path in RAW_DIR.glob("*.xlsx")
        if file_keyword in file_path.name
        and not file_path.name.startswith("~$")
    )

    if not matches:
        raise FileNotFoundError(
            f"没有找到包含“{file_keyword}”的Excel文件。"
        )

    if len(matches) > 1:
        file_names = "、".join(
            file_path.name for file_path in matches
        )

        raise RuntimeError(
            f"找到多个包含“{file_keyword}”的文件：{file_names}"
        )

    return matches[0]


def find_month_sheet(workbook, year, month):
    """根据年月查找正式采用的工作表。"""

    possible_names = [
        f"{year}年{month}月",
        f"{month}月",
    ]

    for sheet_name in possible_names:
        if sheet_name in workbook.sheetnames:
            return workbook[sheet_name]

    raise KeyError(
        f"没有找到{year}年{month}月对应的工作表。"
    )


def find_header_row(worksheet):
    """查找车号字段所在的表头行。"""

    header_names = {"车号", "车牌", "车牌号"}

    max_row = worksheet.max_row or 0
    max_column = worksheet.max_column or 0

    if max_row < 1 or max_column < 1:
        return None

    scan_rows = min(10, max_row)
    scan_columns = min(100, max_column)

    for row_number in range(1, scan_rows + 1):
        for column_number in range(1, scan_columns + 1):
            value = worksheet.cell(
                row=row_number,
                column=column_number,
            ).value

            if clean_text(value) in header_names:
                return row_number

    return None


def find_vehicle_rows(worksheet, header_row):
    """查找车辆数据所在的行号。"""

    vehicle_rows = []

    for row_number in range(
        header_row + 1,
        worksheet.max_row + 1,
    ):
        plate_value = worksheet.cell(
            row=row_number,
            column=1,
        ).value

        if is_plate_number(plate_value):
            vehicle_rows.append(row_number)

    return vehicle_rows


def find_last_used_column(worksheet, header_row, vehicle_rows):
    """查找表头和车辆数据实际使用的最后一列。"""

    last_used_column = 0

    # 最多检查前200列，避免Excel异常格式导致列数过大
    max_column = min(worksheet.max_column or 0, 200)

    rows_to_check = [header_row] + vehicle_rows

    for row_number in rows_to_check:
        for column_number in range(1, max_column + 1):
            value = worksheet.cell(
                row=row_number,
                column=column_number,
            ).value

            if value is not None:
                last_used_column = max(
                    last_used_column,
                    column_number,
                )

    return last_used_column


def get_header_signature(
    worksheet,
    header_row,
    last_column,
):
    """生成表头结构特征，用于识别不同Excel模板。"""

    headers = []

    for column_number in range(1, last_column + 1):
        value = worksheet.cell(
            row=header_row,
            column=column_number,
        ).value

        headers.append(clean_text(value))

    return tuple(headers)


def get_title_text(worksheet, header_row, last_column):
    """读取表头上方的标题文字。"""

    title_values = []

    for row_number in range(1, header_row):
        for column_number in range(1, last_column + 1):
            value = worksheet.cell(
                row=row_number,
                column=column_number,
            ).value

            text = display_value(value)

            if text and text not in title_values:
                title_values.append(text)

    if not title_values:
        return "未识别"

    return " | ".join(title_values)


def get_merged_ranges(worksheet, header_row):
    """读取标题和表头区域中的合并单元格。"""

    merged_ranges = []

    for merged_range in worksheet.merged_cells.ranges:
        if merged_range.min_row <= header_row:
            merged_ranges.append(str(merged_range))

    return merged_ranges


def get_column_examples(
    value_sheet,
    formula_sheet,
    vehicle_rows,
    column_number,
    max_examples=3,
):
    """读取某一列的最多三个非空样例值。"""

    examples = []

    for row_number in vehicle_rows:
        value = value_sheet.cell(
            row=row_number,
            column=column_number,
        ).value

        text = display_value(value)

        # 如果公式缓存结果为空，就展示公式本身
        if not text:
            formula_cell = formula_sheet.cell(
                row=row_number,
                column=column_number,
            )

            if formula_cell.data_type == "f":
                text = f"公式：{formula_cell.value}"

        if text and text not in examples:
            examples.append(text)

        if len(examples) >= max_examples:
            break

    if not examples:
        return "无非空样例"

    return "；".join(examples)


def collect_templates():
    """读取正式采用的18张月表并识别不同模板。"""

    template_groups = OrderedDict()
    workbook_cache = {}
    adopted_sheet_count = 0

    try:
        for source in SOURCE_RANGES:
            file_path = find_workbook(
                source["file_keyword"]
            )

            if file_path not in workbook_cache:
                formula_workbook = load_workbook(
                    file_path,
                    data_only=False,
                    read_only=False,
                )

                value_workbook = load_workbook(
                    file_path,
                    data_only=True,
                    read_only=False,
                )

                workbook_cache[file_path] = {
                    "formula": formula_workbook,
                    "value": value_workbook,
                }

            formula_workbook = workbook_cache[
                file_path
            ]["formula"]

            value_workbook = workbook_cache[
                file_path
            ]["value"]

            for month in source["months"]:
                formula_sheet = find_month_sheet(
                    formula_workbook,
                    source["year"],
                    month,
                )

                value_sheet = value_workbook[
                    formula_sheet.title
                ]

                header_row = find_header_row(
                    formula_sheet
                )

                if header_row is None:
                    raise RuntimeError(
                        f"{file_path.name}的"
                        f"{formula_sheet.title}未识别到表头。"
                    )

                vehicle_rows = find_vehicle_rows(
                    value_sheet,
                    header_row,
                )

                last_column = find_last_used_column(
                    formula_sheet,
                    header_row,
                    vehicle_rows,
                )

                signature = get_header_signature(
                    formula_sheet,
                    header_row,
                    last_column,
                )

                adopted_sheet_count += 1

                sheet_description = (
                    f"{source['year']}年{month}月"
                    f"（工作表：{formula_sheet.title}）"
                )

                if signature not in template_groups:
                    template_groups[signature] = {
                        "file_path": file_path,
                        "formula_sheet": formula_sheet,
                        "value_sheet": value_sheet,
                        "header_row": header_row,
                        "last_column": last_column,
                        "vehicle_rows": vehicle_rows,
                        "sheets": [],
                    }

                template_groups[signature]["sheets"].append(
                    sheet_description
                )

        return template_groups, adopted_sheet_count

    except Exception:
        # 如果中途出现错误，也要关闭已经打开的工作簿
        for workbooks in workbook_cache.values():
            workbooks["formula"].close()
            workbooks["value"].close()

        raise


def build_report(template_groups, adopted_sheet_count):
    """生成完整的表头检查报告。"""

    report_lines = []

    report_lines.append("FleetMind Excel表头检查报告")
    report_lines.append("=" * 72)
    report_lines.append(
        f"正式采用工作表：{adopted_sheet_count}张"
    )
    report_lines.append(
        f"识别到不同表头模板：{len(template_groups)}种"
    )
    report_lines.append("")

    for template_number, template in enumerate(
        template_groups.values(),
        start=1,
    ):
        formula_sheet = template["formula_sheet"]
        value_sheet = template["value_sheet"]
        header_row = template["header_row"]
        last_column = template["last_column"]
        vehicle_rows = template["vehicle_rows"]

        report_lines.append("=" * 72)
        report_lines.append(f"模板{template_number}")
        report_lines.append("=" * 72)

        report_lines.append(
            f"代表工作簿：{template['file_path'].name}"
        )

        report_lines.append(
            f"代表工作表：{formula_sheet.title}"
        )

        report_lines.append(
            "适用月份："
            + "、".join(template["sheets"])
        )

        report_lines.append(
            "标题内容："
            + get_title_text(
                formula_sheet,
                header_row,
                last_column,
            )
        )

        report_lines.append(
            f"表头位置：第{header_row}行"
        )

        report_lines.append(
            f"字段数量：{last_column}列"
        )

        report_lines.append(
            f"代表表车辆数：{len(vehicle_rows)}条"
        )

        merged_ranges = get_merged_ranges(
            formula_sheet,
            header_row,
        )

        if merged_ranges:
            report_lines.append(
                "合并单元格："
                + "、".join(merged_ranges)
            )
        else:
            report_lines.append("合并单元格：无")

        report_lines.append("")
        report_lines.append("字段明细：")

        for column_number in range(
            1,
            last_column + 1,
        ):
            column_letter = get_column_letter(
                column_number
            )

            header_value = formula_sheet.cell(
                row=header_row,
                column=column_number,
            ).value

            header_text = clean_text(header_value)

            if not header_text:
                header_text = "空白表头"

            examples = get_column_examples(
                value_sheet,
                formula_sheet,
                vehicle_rows,
                column_number,
            )

            report_lines.append(
                f"  {column_number:02d}. "
                f"{column_letter:<3} | "
                f"{header_text} | "
                f"样例：{examples}"
            )

        report_lines.append("")

    return "\n".join(report_lines)


def close_template_workbooks(template_groups):
    """关闭报告中使用的工作簿。"""

    closed_workbooks = set()

    for template in template_groups.values():
        formula_workbook = (
            template["formula_sheet"].parent
        )

        value_workbook = (
            template["value_sheet"].parent
        )

        for workbook in [
            formula_workbook,
            value_workbook,
        ]:
            workbook_id = id(workbook)

            if workbook_id not in closed_workbooks:
                workbook.close()
                closed_workbooks.add(workbook_id)


def main():
    """程序入口。"""

    if not RAW_DIR.exists():
        print(f"没有找到原始数据文件夹：{RAW_DIR}")
        return

    print("正在检查正式采用工作表的字段结构……")

    template_groups = None

    try:
        template_groups, adopted_sheet_count = (
            collect_templates()
        )

        report = build_report(
            template_groups,
            adopted_sheet_count,
        )

        # 自动创建reports文件夹
        REPORT_PATH.parent.mkdir(
            parents=True,
            exist_ok=True,
        )

        REPORT_PATH.write_text(
            report,
            encoding="utf-8",
        )

        print("\n检查完成")
        print(
            f"正式采用工作表：{adopted_sheet_count}张"
        )
        print(
            f"识别到不同模板："
            f"{len(template_groups)}种"
        )
        print(f"报告已保存：{REPORT_PATH}")

    except Exception as error:
        print(f"\n检查失败：{error}")
        raise

    finally:
        if template_groups is not None:
            close_template_workbooks(
                template_groups
            )


if __name__ == "__main__":
    main()
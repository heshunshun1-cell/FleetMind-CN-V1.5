from collections import OrderedDict
from pathlib import Path

from openpyxl import load_workbook
from openpyxl.utils import get_column_letter

from inspect_headers import (
    SOURCE_RANGES,
    clean_text,
    display_value,
    find_workbook,
    find_month_sheet,
    find_header_row,
    find_vehicle_rows,
    find_last_used_column,
    get_column_examples,
)


REPORT_PATH = Path("reports/header_profile_full.txt")


def get_merged_value(worksheet, row_number, column_number):
    """读取单元格内容；如果属于合并区域，则返回左上角内容。"""

    value = worksheet.cell(
        row=row_number,
        column=column_number,
    ).value

    if value is not None:
        return value

    for merged_range in worksheet.merged_cells.ranges:
        if (
            merged_range.min_row <= row_number <= merged_range.max_row
            and merged_range.min_col
            <= column_number
            <= merged_range.max_col
        ):
            return worksheet.cell(
                row=merged_range.min_row,
                column=merged_range.min_col,
            ).value

    return None


def get_header_end_row(vehicle_rows):
    """车辆数据第一行的上一行，就是多层表头结束行。"""

    if not vehicle_rows:
        raise RuntimeError("没有找到车辆数据行。")

    return min(vehicle_rows) - 1


def get_column_header_path(
    worksheet,
    header_start_row,
    header_end_row,
    column_number,
):
    """将多层表头组合为完整字段路径。"""

    header_parts = []

    for row_number in range(
        header_start_row,
        header_end_row + 1,
    ):
        value = get_merged_value(
            worksheet,
            row_number,
            column_number,
        )

        text = clean_text(value)

        # 合并单元格会重复出现，只保留一次
        if text and (
            not header_parts
            or header_parts[-1] != text
        ):
            header_parts.append(text)

    if not header_parts:
        return "空白表头"

    return " > ".join(header_parts)


def get_full_header_signature(
    worksheet,
    header_start_row,
    header_end_row,
    last_column,
):
    """根据完整多层表头识别模板。"""

    return tuple(
        get_column_header_path(
            worksheet,
            header_start_row,
            header_end_row,
            column_number,
        )
        for column_number in range(1, last_column + 1)
    )


def get_header_merged_ranges(
    worksheet,
    header_start_row,
    header_end_row,
):
    """获取与完整表头区域重叠的合并单元格。"""

    merged_ranges = []

    for merged_range in worksheet.merged_cells.ranges:
        if (
            merged_range.max_row >= header_start_row
            and merged_range.min_row <= header_end_row
        ):
            merged_ranges.append(str(merged_range))

    return sorted(merged_ranges)


def collect_templates():
    """读取18张正式月表，并按完整多层表头分类。"""

    template_groups = OrderedDict()
    workbook_cache = {}
    adopted_sheet_count = 0

    try:
        for source in SOURCE_RANGES:
            file_path = find_workbook(
                source["file_keyword"]
            )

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

                header_start_row = find_header_row(
                    formula_sheet
                )

                if header_start_row is None:
                    raise RuntimeError(
                        f"{file_path.name}的"
                        f"{formula_sheet.title}"
                        "没有识别到表头。"
                    )

                vehicle_rows = find_vehicle_rows(
                    value_sheet,
                    header_start_row,
                )

                header_end_row = get_header_end_row(
                    vehicle_rows
                )

                last_column = find_last_used_column(
                    formula_sheet,
                    header_start_row,
                    vehicle_rows,
                )

                signature = get_full_header_signature(
                    formula_sheet,
                    header_start_row,
                    header_end_row,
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
                        "header_start_row": header_start_row,
                        "header_end_row": header_end_row,
                        "last_column": last_column,
                        "vehicle_rows": vehicle_rows,
                        "sheets": [],
                    }

                template_groups[signature]["sheets"].append(
                    sheet_description
                )

        return (
            template_groups,
            workbook_cache,
            adopted_sheet_count,
        )

    except Exception:
        for workbooks in workbook_cache.values():
            workbooks["formula"].close()
            workbooks["value"].close()

        raise


def build_report(template_groups, adopted_sheet_count):
    """生成完整多层表头报告。"""

    lines = [
        "FleetMind Excel完整多层表头报告",
        "=" * 80,
        f"正式采用工作表：{adopted_sheet_count}张",
        f"完整表头模板：{len(template_groups)}种",
        "",
    ]

    for template_number, template in enumerate(
        template_groups.values(),
        start=1,
    ):
        formula_sheet = template["formula_sheet"]
        value_sheet = template["value_sheet"]
        start_row = template["header_start_row"]
        end_row = template["header_end_row"]
        last_column = template["last_column"]
        vehicle_rows = template["vehicle_rows"]

        lines.extend(
            [
                "=" * 80,
                f"模板{template_number}",
                "=" * 80,
                f"代表工作簿：{template['file_path'].name}",
                f"代表工作表：{formula_sheet.title}",
                "适用月份：" + "、".join(template["sheets"]),
                f"表头范围：第{start_row}—{end_row}行",
                f"字段数量：{last_column}列",
                f"代表表车辆数：{len(vehicle_rows)}条",
            ]
        )

        merged_ranges = get_header_merged_ranges(
            formula_sheet,
            start_row,
            end_row,
        )

        lines.append(
            "表头合并单元格："
            + (
                "、".join(merged_ranges)
                if merged_ranges
                else "无"
            )
        )

        lines.append("")
        lines.append("完整字段明细：")

        for column_number in range(
            1,
            last_column + 1,
        ):
            column_letter = get_column_letter(
                column_number
            )

            header_path = get_column_header_path(
                formula_sheet,
                start_row,
                end_row,
                column_number,
            )

            examples = get_column_examples(
                value_sheet,
                formula_sheet,
                vehicle_rows,
                column_number,
            )

            lines.append(
                f"  {column_number:02d}. "
                f"{column_letter:<3} | "
                f"{header_path} | "
                f"样例：{examples}"
            )

        lines.append("")

    return "\n".join(lines)


def main():
    """程序入口。"""

    print("正在展开Excel多层表头……")

    workbook_cache = {}

    try:
        (
            template_groups,
            workbook_cache,
            adopted_sheet_count,
        ) = collect_templates()

        report = build_report(
            template_groups,
            adopted_sheet_count,
        )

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
            f"识别到完整表头模板："
            f"{len(template_groups)}种"
        )
        print(f"报告已保存：{REPORT_PATH}")

    finally:
        for workbooks in workbook_cache.values():
            workbooks["formula"].close()
            workbooks["value"].close()


if __name__ == "__main__":
    main()
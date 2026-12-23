#!/usr/bin/env python3
"""Extract red-filled reviewed backlink rows into an execution queue workbook."""

from __future__ import annotations

import argparse
from datetime import date
from pathlib import Path
from typing import Iterable

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


TRACKING_COLUMNS = [
    "来源文件",
    "来源工作表",
    "原始行号",
    "来源方式",
    "来源证据",
    "执行路径",
    "下一步动作",
    "联系/提交入口",
    "是否需要账号",
    "是否需要报价",
    "是否允许电商链接",
    "预期链接位置",
    "预期链接属性",
    "联系日期",
    "负责人",
    "回复状态",
    "报价金额",
    "是否接受",
    "实际发布URL",
    "实际目标URL",
    "实际锚文本",
    "实际链接属性",
    "发布日期",
    "是否已收录",
    "backlink checker结果",
    "复核URL",
    "放弃原因",
    "执行备注",
]


def color_to_rgb(color) -> tuple[int, int, int] | None:
    if color is None:
        return None
    if color.type == "rgb" and color.rgb:
        raw = str(color.rgb)
        if len(raw) == 8:
            raw = raw[2:]
        if len(raw) == 6:
            try:
                return int(raw[0:2], 16), int(raw[2:4], 16), int(raw[4:6], 16)
            except ValueError:
                return None
    if color.type == "indexed":
        indexed = {
            2: (255, 0, 0),
            10: (255, 0, 0),
            22: (255, 199, 206),
        }
        return indexed.get(color.indexed)
    return None


def is_red_fill(cell) -> bool:
    fill = cell.fill
    if fill is None or fill.fill_type is None:
        return False
    rgb = color_to_rgb(fill.fgColor) or color_to_rgb(fill.start_color)
    if rgb is None:
        return False
    r, g, b = rgb
    return r >= 180 and g <= 170 and b <= 170 and r >= g + 40 and r >= b + 40


def row_has_red_fill(row: Iterable) -> bool:
    return any(is_red_fill(cell) for cell in row)


def row_values(row: Iterable) -> list:
    return [cell.value for cell in row]


def normalize_headers(headers: list) -> list[str]:
    result: list[str] = []
    seen: dict[str, int] = {}
    for idx, value in enumerate(headers, start=1):
        base = str(value).strip() if value not in (None, "") else f"原始列{idx}"
        count = seen.get(base, 0) + 1
        seen[base] = count
        result.append(base if count == 1 else f"{base}_{count}")
    return result


def infer_source_method(filename: str) -> str:
    lower = filename.lower()
    if any(k in lower for k in ["semrush", "ahrefs", "competitor", "竞品"]):
        return "竞品反查"
    if any(k in lower for k in ["ai", "生成"]):
        return "AI发现"
    return "人工红色标记"


def autosize(ws) -> None:
    for column_cells in ws.columns:
        letter = get_column_letter(column_cells[0].column)
        max_len = 0
        for cell in column_cells:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 48)


def extract(workbooks: list[Path], output: Path, sheet_name: str | None) -> int:
    extracted: list[dict] = []
    source_headers: list[str] = []

    for workbook_path in workbooks:
        wb = load_workbook(workbook_path, data_only=False)
        sheets = [wb[sheet_name]] if sheet_name else list(wb.worksheets)
        for ws in sheets:
            rows = list(ws.iter_rows())
            if not rows:
                continue
            headers = normalize_headers(row_values(rows[0]))
            for header in headers:
                if header not in source_headers:
                    source_headers.append(header)
            for row_index, row in enumerate(rows[1:], start=2):
                values = row_values(row)
                if not any(value not in (None, "") for value in values):
                    continue
                if not row_has_red_fill(row):
                    continue
                extracted.append(
                    {
                        "来源文件": workbook_path.name,
                        "来源工作表": ws.title,
                        "原始行号": row_index,
                        "来源方式": infer_source_method(workbook_path.name),
                        "来源证据": f"{workbook_path.name} | {ws.title} | row {row_index}",
                        "_headers": headers,
                        "_values": values,
                    }
                )

    out_wb = Workbook()
    ws = out_wb.active
    ws.title = "红色可执行池"
    output_headers = TRACKING_COLUMNS + [h for h in source_headers if h not in TRACKING_COLUMNS]
    ws.append(output_headers)

    for item in extracted:
        source_map = dict(zip(item["_headers"], item["_values"]))
        row = []
        for header in output_headers:
            if header in item:
                row.append(item[header])
            elif header == "回复状态":
                row.append("未联系")
            elif header == "backlink checker结果":
                row.append("待复核")
            else:
                row.append(source_map.get(header))
        ws.append(row)

    header_fill = PatternFill("solid", fgColor="1E3A5F")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    autosize(ws)

    summary = out_wb.create_sheet("汇总")
    summary.append(["项目", "数值"])
    summary.append(["抽取日期", date.today().isoformat()])
    summary.append(["输入文件数", len(workbooks)])
    summary.append(["红色行数", len(extracted)])
    summary.append(["输出文件", str(output)])
    for cell in summary[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
    autosize(summary)

    output.parent.mkdir(parents=True, exist_ok=True)
    out_wb.save(output)
    return len(extracted)


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("workbooks", nargs="+", type=Path, help="Reviewed .xlsx workbooks")
    parser.add_argument("--output", "-o", type=Path, default=None, help="Output .xlsx path")
    parser.add_argument("--sheet", default=None, help="Only inspect this worksheet name")
    args = parser.parse_args()

    output = args.output or Path(f"待执行外链清单_{date.today().isoformat()}.xlsx")
    count = extract(args.workbooks, output, args.sheet)
    print(f"Extracted {count} red-filled rows -> {output}")


if __name__ == "__main__":
    main()

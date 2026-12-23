#!/usr/bin/env python3
"""Normalize mixed backlink candidate sheets into a canonical workbook."""

from __future__ import annotations

import argparse
import csv
from datetime import date
from pathlib import Path
from urllib.parse import urlparse

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter


OUTPUT_COLUMNS = [
    "来源方式",
    "来源证据",
    "目标站点",
    "优先级",
    "平台/站点",
    "来源域名",
    "入口URL",
    "联系邮箱",
    "国家/语言",
    "站点类型",
    "网站简介",
    "适合产品/主题",
    "合作切入点",
    "核验依据",
    "风险",
    "执行路径",
    "下一步动作",
    "是否需要账号",
    "是否需要报价",
    "是否允许电商链接",
    "预期链接位置",
    "预期链接属性",
    "回复状态",
    "实际发布URL",
    "实际链接属性",
    "是否已收录",
    "backlink checker结果",
    "放弃原因",
    "备注",
]


ALIASES = {
    "优先级": ["优先级", "priority"],
    "平台/站点": ["平台/站点", "网站域名", "站点", "site", "domain", "referring domain", "source domain"],
    "入口URL": ["入口URL", "外链页面 URL", "url", "source url", "source_url", "page url", "referring page"],
    "联系邮箱": ["联系邮箱", "邮箱", "email", "contact email"],
    "国家/语言": ["国家/语言", "市场/语言", "language", "country"],
    "站点类型": ["类型", "站点类型", "site type", "category"],
    "网站简介": ["网站简介", "站点介绍", "summary", "description"],
    "适合产品/主题": ["适合产品", "适合产品/主题", "topic", "product"],
    "合作切入点": ["合作切入点", "推荐内容/切入点", "angle", "pitch"],
    "核验依据": ["核验依据", "核验依据/备注", "邮箱/信息来源", "source evidence"],
    "风险": ["风险", "risk"],
    "备注": ["备注", "notes", "note"],
}


def normalize_header(value) -> str:
    return str(value or "").strip().lower()


def domain_from_url(url: str) -> str:
    if not url:
        return ""
    parsed = urlparse(url if "://" in url else f"https://{url}")
    return parsed.netloc.lower().removeprefix("www.")


def infer_execution_path(row: dict) -> str:
    text = " ".join(str(v or "").lower() for v in row.values())
    if any(k in text for k in ["google business", "bing places", "apple business", "foursquare", "linkedin"]):
        return "仅品牌资料/实体引用"
    if any(k in text for k in ["publicidad", "media kit", "patrocin", "sponsored", "pauta", "publirreportaje", "报价", "付费"]):
        return "付费/报价确认"
    if any(k in text for k in ["colabor", "contacto", "guest", "publica tu articulo", "escribe para", "autores", "投稿", "联系"]):
        return "人工联系投稿"
    if any(k in text for k in ["add business", "agregar", "registr", "submit", "create-business", "listing", "directorio", "目录", "注册"]):
        return "免费但需审核" if any(k in text for k in ["审核", "验证", "review", "approval"]) else "免费自助提交"
    return "待确认入口"


def next_action(path: str) -> str:
    return {
        "免费自助提交": "打开入口URL，确认账号/提交字段，提交品牌资料并记录公开URL。",
        "免费但需审核": "提交或认领资料，记录审核状态，公开页面出现后再复核。",
        "人工联系投稿": "先发合作询问，确认是否接受原创稿、品牌提及和电商链接。",
        "付费/报价确认": "询问价格、样例URL、发布域名、链接属性、永久性和赞助标注。",
        "仅品牌资料/实体引用": "补齐品牌/NAP/分类/官网入口，按实体引用复核公开页面。",
        "待确认入口": "验证是否存在提交、联系、投稿或广告入口；无入口则归档。",
    }.get(path, "确认下一步动作。")


def read_csv(path: Path) -> list[dict]:
    with path.open("r", encoding="utf-8-sig", newline="") as handle:
        return list(csv.DictReader(handle))


def read_xlsx(path: Path) -> list[dict]:
    wb = load_workbook(path, data_only=True)
    rows: list[dict] = []
    for ws in wb.worksheets:
        values = list(ws.iter_rows(values_only=True))
        if not values:
            continue
        headers = [str(v or "").strip() for v in values[0]]
        for row_index, row in enumerate(values[1:], start=2):
            if not any(v not in (None, "") for v in row):
                continue
            item = {headers[i] or f"原始列{i+1}": row[i] if i < len(row) else None for i in range(len(headers))}
            item["_source_sheet"] = ws.title
            item["_source_row"] = row_index
            rows.append(item)
    return rows


def get_by_alias(row: dict, field: str):
    lowered = {normalize_header(k): v for k, v in row.items()}
    for alias in ALIASES.get(field, [field]):
        if normalize_header(alias) in lowered:
            return lowered[normalize_header(alias)]
    return ""


def autosize(ws) -> None:
    for column_cells in ws.columns:
        letter = get_column_letter(column_cells[0].column)
        max_len = 0
        for cell in column_cells:
            if cell.value is not None:
                max_len = max(max_len, len(str(cell.value)))
        ws.column_dimensions[letter].width = min(max(max_len + 2, 12), 48)


def normalize(files: list[Path], output: Path, source_method: str, target_site: str) -> int:
    wb = Workbook()
    ws = wb.active
    ws.title = "标准化候选"
    ws.append(OUTPUT_COLUMNS)
    count = 0

    for path in files:
        source_rows = read_csv(path) if path.suffix.lower() == ".csv" else read_xlsx(path)
        for source in source_rows:
            url = str(get_by_alias(source, "入口URL") or "")
            platform = str(get_by_alias(source, "平台/站点") or "")
            canonical = {
                "来源方式": source_method,
                "来源证据": f"{path.name} | {source.get('_source_sheet', '')} | row {source.get('_source_row', '')}".strip(" |"),
                "目标站点": target_site,
                "优先级": get_by_alias(source, "优先级"),
                "平台/站点": platform,
                "来源域名": domain_from_url(url or platform),
                "入口URL": url,
                "联系邮箱": get_by_alias(source, "联系邮箱"),
                "国家/语言": get_by_alias(source, "国家/语言"),
                "站点类型": get_by_alias(source, "站点类型"),
                "网站简介": get_by_alias(source, "网站简介"),
                "适合产品/主题": get_by_alias(source, "适合产品/主题"),
                "合作切入点": get_by_alias(source, "合作切入点"),
                "核验依据": get_by_alias(source, "核验依据"),
                "风险": get_by_alias(source, "风险"),
                "回复状态": "未联系",
                "backlink checker结果": "待复核",
                "备注": get_by_alias(source, "备注"),
            }
            path_value = infer_execution_path(canonical | source)
            canonical["执行路径"] = path_value
            canonical["下一步动作"] = next_action(path_value)
            canonical["是否需要报价"] = "是" if path_value == "付费/报价确认" else "待确认"
            canonical["是否需要账号"] = "待确认"
            canonical["是否允许电商链接"] = "待确认"
            canonical["预期链接属性"] = "未知"
            ws.append([canonical.get(col, "") for col in OUTPUT_COLUMNS])
            count += 1

    header_fill = PatternFill("solid", fgColor="1E3A5F")
    for cell in ws[1]:
        cell.fill = header_fill
        cell.font = Font(color="FFFFFF", bold=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    autosize(ws)

    output.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output)
    return count


def main() -> None:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("files", nargs="+", type=Path, help=".xlsx or .csv candidate files")
    parser.add_argument("--output", "-o", type=Path, default=None)
    parser.add_argument("--source-method", default="历史候选表")
    parser.add_argument("--target-site", default="")
    args = parser.parse_args()

    output = args.output or Path(f"标准化外链候选_{date.today().isoformat()}.xlsx")
    count = normalize(args.files, output, args.source_method, args.target_site)
    print(f"Normalized {count} rows -> {output}")


if __name__ == "__main__":
    main()

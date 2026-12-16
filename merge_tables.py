#!/usr/bin/env python3
"""表格批量合并工具：把一个文件夹里的多个 Excel/CSV 合并成一张表。

适用场景：各部门/各门店分别交上来的报表、订单、名单，需要汇总成一份。
- 支持 .xlsx 和 .csv，可混排
- 各文件列名不完全一致时自动取并集，缺失的列留空
- 自动去掉单元格首尾空格、跳过空行
- 可选：按整行去重；给每行标注来源文件
- 输出一个 .xlsx，并打印合并报告（每个文件读了多少行、跳过多少）

用法：
    python merge_tables.py 输入文件夹 -o 合并结果.xlsx
    python merge_tables.py 输入文件夹 -o 结果.xlsx --dedupe --source-column
"""
from __future__ import annotations

import argparse
import csv
import sys
from pathlib import Path

from openpyxl import Workbook, load_workbook


def clean(value):
    """去掉字符串首尾空格；None 保持 None。"""
    if isinstance(value, str):
        value = value.strip()
        return value if value else None
    return value


def read_xlsx(path: Path) -> tuple[list[str], list[list]]:
    wb = load_workbook(path, read_only=True, data_only=True)
    ws = wb.active
    rows = list(ws.iter_rows(values_only=True))
    wb.close()
    if not rows:
        return [], []
    header = [str(clean(c)) if clean(c) is not None else f"列{i+1}"
              for i, c in enumerate(rows[0])]
    return header, [list(r) for r in rows[1:]]


def read_csv(path: Path) -> tuple[list[str], list[list]]:
    # utf-8-sig 兼容 Excel 导出的带 BOM 的 CSV；失败再退回 gbk（国内常见）
    for encoding in ("utf-8-sig", "gbk"):
        try:
            with path.open(newline="", encoding=encoding) as f:
                rows = list(csv.reader(f))
            break
        except UnicodeDecodeError:
            continue
    else:
        raise ValueError(f"无法识别编码：{path.name}")
    if not rows:
        return [], []
    header = [clean(c) or f"列{i+1}" for i, c in enumerate(rows[0])]
    return header, rows[1:]


READERS = {".xlsx": read_xlsx, ".csv": read_csv}


def merge(folder: Path, dedupe: bool = False,
          source_column: bool = False) -> tuple[list[str], list[list], list[dict]]:
    files = sorted(p for p in folder.iterdir()
                   if p.is_file() and p.suffix.lower() in READERS)
    if not files:
        raise SystemExit(f"文件夹里没有 .xlsx / .csv 文件：{folder}")

    all_columns: list[str] = []
    records: list[dict] = []
    report: list[dict] = []

    for path in files:
        header, rows = READERS[path.suffix.lower()](path)
        for col in header:
            if col not in all_columns:
                all_columns.append(col)
        kept = skipped = 0
        for row in rows:
            values = [clean(row[i]) if i < len(row) else None
                      for i in range(len(header))]
            if all(v is None for v in values):
                skipped += 1
                continue
            record = dict(zip(header, values))
            if source_column:
                record["来源文件"] = path.name
            records.append(record)
            kept += 1
        report.append({"file": path.name, "rows": kept, "skipped_empty": skipped})

    if source_column and "来源文件" not in all_columns:
        all_columns.append("来源文件")

    table = [[r.get(col) for col in all_columns] for r in records]

    if dedupe:
        seen: set[tuple] = set()
        unique = []
        for row in table:
            key = tuple("" if v is None else str(v) for v in row)
            if key not in seen:
                seen.add(key)
                unique.append(row)
        removed = len(table) - len(unique)
        if removed:
            report.append({"file": "(去重)", "rows": -removed, "skipped_empty": 0})
        table = unique

    return all_columns, table, report


def write_xlsx(columns: list[str], table: list[list], out: Path) -> None:
    wb = Workbook()
    ws = wb.active
    ws.title = "合并结果"
    ws.append(columns)
    for row in table:
        ws.append(row)
    ws.freeze_panes = "A2"  # 冻结表头，滚动时不丢列名
    for i, col in enumerate(columns, start=1):
        width = max(len(str(col)), *(len(str(r[i-1])) for r in table if r[i-1] is not None), 8)
        ws.column_dimensions[ws.cell(row=1, column=i).column_letter].width = min(width + 2, 40)
    wb.save(out)


def main(argv=None) -> int:
    parser = argparse.ArgumentParser(description="把文件夹里的多个 Excel/CSV 合并成一张表")
    parser.add_argument("folder", type=Path, help="放待合并文件的文件夹")
    parser.add_argument("-o", "--output", type=Path, default=Path("合并结果.xlsx"))
    parser.add_argument("--dedupe", action="store_true", help="按整行去重")
    parser.add_argument("--source-column", action="store_true",
                        help="加一列标注每行来自哪个文件")
    args = parser.parse_args(argv)

    if not args.folder.is_dir():
        print(f"找不到文件夹：{args.folder}", file=sys.stderr)
        return 1

    columns, table, report = merge(args.folder, args.dedupe, args.source_column)
    write_xlsx(columns, table, args.output)

    print("合并完成：")
    for item in report:
        extra = f"，跳过空行 {item['skipped_empty']}" if item["skipped_empty"] else ""
        print(f"  {item['file']}：{item['rows']} 行{extra}")
    print(f"共 {len(table)} 行 × {len(columns)} 列 -> {args.output}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

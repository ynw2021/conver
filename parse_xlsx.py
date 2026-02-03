#!/usr/bin/env python3
"""
Parse an XLSX file into a Python dict with required columns.

Example:
  python parse_xlsx.py path.xlsx --sheet-name Sheet1
"""
from __future__ import annotations

import argparse
import json
from datetime import date, datetime
from pprint import PrettyPrinter, pformat
from typing import Any, Dict, List, Optional

try:
    from openpyxl import load_workbook
except ImportError as exc:
    raise SystemExit(
        "Missing dependency: openpyxl. Install with: pip install openpyxl"
    ) from exc

TASK_NAME = "\u4efb\u52a1\u540d\u79f0"
ORDER = "\u987a\u5e8f"
DURATION = "\u5de5\u671f"
PRED_TASK_NAME = "\u5173\u8054\u4efb\u52a1\u540d\u79f0"
START_RULE = "\u8ba1\u5212\u5f00\u59cb\u65f6\u95f4"
OFFSET = "\u8c03\u6574\u503c"

REQUIRED_COLUMNS: List[str] = [
    TASK_NAME,
    ORDER,
    DURATION,
    PRED_TASK_NAME,
    START_RULE,
    OFFSET,
]

NUMERIC_COLUMNS = {ORDER, DURATION, OFFSET}


def normalize_text(value: Any) -> Optional[str]:
    if value is None:
        return None
    if isinstance(value, str):
        text = value.strip()
        return text or None
    if isinstance(value, (datetime, date)):
        return value.isoformat()
    text = str(value).strip()
    return text or None


def normalize_number(value: Any, field_name: str, row_idx: int) -> Optional[float]:
    if value is None:
        return None
    if isinstance(value, bool):
        return int(value)
    if isinstance(value, (int, float)):
        if isinstance(value, float) and value.is_integer():
            return int(value)
        return value
    if isinstance(value, str):
        text = value.strip()
        if not text:
            return None
        try:
            if "." in text:
                num = float(text)
                return int(num) if num.is_integer() else num
            return int(text)
        except ValueError as exc:
            raise ValueError(
                f"Invalid numeric value in row {row_idx} field {field_name}: {value!r}"
            ) from exc
    raise ValueError(
        f"Invalid numeric value in row {row_idx} field {field_name}: {value!r}"
    )


def parse_xlsx_to_dict(
    path: str,
    *,
    sheet_name: Optional[str] = None,
    sheet_index: Optional[int] = None,
    header_row: int = 1,
) -> Dict[str, List[Any]]:
    workbook = load_workbook(path, data_only=True)

    if sheet_name and sheet_index is not None:
        raise ValueError("Provide only one of sheet_name or sheet_index.")

    if sheet_name:
        if sheet_name not in workbook.sheetnames:
            raise ValueError(
                f"Sheet name {sheet_name!r} not found. Available: {workbook.sheetnames}"
            )
        sheet = workbook[sheet_name]
    elif sheet_index is not None:
        if sheet_index < 1 or sheet_index > len(workbook.worksheets):
            raise ValueError(
                f"sheet_index must be 1..{len(workbook.worksheets)}, got {sheet_index}"
            )
        sheet = workbook.worksheets[sheet_index - 1]
    else:
        sheet = workbook.active

    header_map: Dict[str, int] = {}
    for col_idx, cell in enumerate(sheet[header_row], start=1):
        header_value = normalize_text(cell.value)
        if header_value and header_value not in header_map:
            header_map[header_value] = col_idx

    missing = [name for name in REQUIRED_COLUMNS if name not in header_map]
    if missing:
        raise ValueError(f"Missing required columns: {missing}")

    data: Dict[str, List[Any]] = {key: [] for key in REQUIRED_COLUMNS}

    for row_idx in range(header_row + 1, sheet.max_row + 1):
        row_values = [
            sheet.cell(row=row_idx, column=header_map[col]).value
            for col in REQUIRED_COLUMNS
        ]
        if all(value in (None, "") for value in row_values):
            continue

        for col_name, raw_value in zip(REQUIRED_COLUMNS, row_values):
            if col_name in NUMERIC_COLUMNS:
                value = normalize_number(raw_value, col_name, row_idx)
            else:
                value = normalize_text(raw_value)
            data[col_name].append(value)

    return data


def format_python_assignment(data: Dict[str, List[Any]]) -> str:
    try:
        return "data = " + pformat(data, width=120, sort_dicts=False)
    except TypeError:
        printer = PrettyPrinter(width=120)
        return "data = " + printer.pformat(data)


def main() -> None:
    parser = argparse.ArgumentParser(description="Parse XLSX into a dict.")
    parser.add_argument("xlsx_path", help="Path to the .xlsx file")
    parser.add_argument("--sheet-name", help="Worksheet name")
    parser.add_argument("--sheet-index", type=int, help="Worksheet index (1-based)")
    parser.add_argument("--header-row", type=int, default=1, help="Header row index")
    parser.add_argument(
        "--json",
        action="store_true",
        help="Output JSON instead of Python assignment",
    )

    args = parser.parse_args()
    data = parse_xlsx_to_dict(
        args.xlsx_path,
        sheet_name=args.sheet_name,
        sheet_index=args.sheet_index,
        header_row=args.header_row,
    )

    if args.json:
        print(json.dumps(data, ensure_ascii=False, indent=2))
    else:
        print(format_python_assignment(data))


if __name__ == "__main__":
    main()

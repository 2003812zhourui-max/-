from __future__ import annotations

import argparse
from collections import OrderedDict
from datetime import date
from pathlib import Path
from typing import Any

from openpyxl import load_workbook

from kpi_common import (
    find_header,
    format_date,
    format_datetime,
    kpi_window,
    parse_datetime,
    parse_kpi_date,
    parse_number,
    pick_time_exclusion_window,
    picker_search_window,
    reset_sheet,
    resize_columns,
    style_header,
)
from omp_api import resolve_picker_names_parallel

MAIN_SHEET = "\u51fa\u5e93\u5355"
FILTERED_SHEET = "\u62e3\u8d27\u65f6\u95f4\u53bb\u9664"
SUMMARY_SHEET = "\u6ce2\u6b21\u53f7\u53bb\u91cd\u7edf\u8ba1"

PICK_TIME_HEADER = "Pick time/\u62e3\u8d27\u65f6\u95f4"
WAVE_NO_HEADER = "Wave No./\u5173\u8054\u6ce2\u6b21\u53f7"
TOTAL_QTY_HEADER = "Total Qty of SKU/\u603b\u6570\u91cf"

SUMMARY_HEADERS = [
    "\u65e5\u671f",
    "\u5468",
    "\u6708",
    "\u540d\u5b57",
    "\u6ce2\u6b21\u53f7",
    "\u603b\u6570\u91cf",
    "\u6b21\u53f7\u91cd\u590d\u6b21",
    "\u6700\u65e9\u62e3\u8d27\u65f6\u95f4",
    "\u6700\u665a\u62e3\u8d27\u65f6\u95f4",
]


def build_filtered_sheet(workbook: Any, kpi_day: date) -> tuple[int, int]:
    source = workbook[MAIN_SHEET]
    headers = [cell.value for cell in source[1]]
    pick_index = find_header(headers, PICK_TIME_HEADER)
    exclude_start, exclude_end = pick_time_exclusion_window(kpi_day)

    reset_sheet(workbook, FILTERED_SHEET)
    filtered = workbook.create_sheet(FILTERED_SHEET)
    filtered.append(headers)

    kept_rows = 0
    removed_rows = 0
    for row in source.iter_rows(min_row=2, values_only=True):
        pick_time = parse_datetime(row[pick_index])
        should_remove = pick_time is not None and exclude_start <= pick_time <= exclude_end
        if should_remove:
            removed_rows += 1
            continue
        filtered.append(list(row))
        kept_rows += 1

    style_header(filtered)
    resize_columns(filtered)
    return kept_rows, removed_rows


def collect_wave_groups(workbook: Any) -> OrderedDict[str, dict[str, Any]]:
    filtered = workbook[FILTERED_SHEET]
    headers = [cell.value for cell in filtered[1]]
    wave_index = find_header(headers, WAVE_NO_HEADER)
    pick_index = find_header(headers, PICK_TIME_HEADER)
    qty_index = find_header(headers, TOTAL_QTY_HEADER)

    groups: OrderedDict[str, dict[str, Any]] = OrderedDict()
    for row in filtered.iter_rows(min_row=2, values_only=True):
        wave_no = str(row[wave_index] or "").strip()
        if not wave_no:
            continue

        group = groups.setdefault(
            wave_no,
            {
                "count": 0,
                "qty": 0.0,
                "has_qty": False,
                "min_pick": None,
                "max_pick": None,
            },
        )
        group["count"] += 1

        qty = parse_number(row[qty_index])
        if qty is not None:
            group["qty"] += qty
            group["has_qty"] = True

        pick_time = parse_datetime(row[pick_index])
        if pick_time is not None:
            group["min_pick"] = pick_time if group["min_pick"] is None else min(group["min_pick"], pick_time)
            group["max_pick"] = pick_time if group["max_pick"] is None else max(group["max_pick"], pick_time)
    return groups


def build_summary_sheet(
    workbook: Any,
    kpi_day: date,
    fallback_name: str,
    picker_names: dict[str, str],
) -> int:
    groups = collect_wave_groups(workbook)

    reset_sheet(workbook, SUMMARY_SHEET)
    summary = workbook.create_sheet(SUMMARY_SHEET)
    summary.append(SUMMARY_HEADERS)

    iso_year, iso_week, _ = kpi_day.isocalendar()
    report_date = format_date(kpi_day)
    report_week = f"{iso_year}-W{iso_week:02d}"
    report_month = kpi_day.replace(day=1).strftime("%Y/%m/%d")

    for wave_no, group in groups.items():
        qty_value = ""
        if group["has_qty"]:
            qty_value = int(group["qty"]) if group["qty"].is_integer() else round(group["qty"], 2)

        summary.append(
            [
                report_date,
                report_week,
                report_month,
                picker_names.get(wave_no) or fallback_name,
                wave_no,
                qty_value,
                group["count"],
                format_datetime(group["min_pick"]),
                format_datetime(group["max_pick"]),
            ]
        )

    style_header(summary)
    resize_columns(summary)
    return len(groups)


def remove_unwanted_sheets(workbook: Any) -> None:
    if MAIN_SHEET not in workbook.sheetnames:
        raise RuntimeError(f"Excel cannot find main sheet: {MAIN_SHEET}")

    for sheet in list(workbook.worksheets):
        if sheet.title != MAIN_SHEET:
            workbook.remove(sheet)


def default_output_path(input_path: Path) -> Path:
    output_dir = input_path.parent / "output"
    if input_path.parent == Path.cwd():
        output_dir = Path.cwd() / "output"
    output_dir.mkdir(parents=True, exist_ok=True)
    return output_dir / f"{input_path.stem}_kpi_cleaned.xlsx"


def clean_workbook(input_path: Path, output_path: Path, kpi_day: date, args: argparse.Namespace) -> None:
    workbook = load_workbook(input_path)
    remove_unwanted_sheets(workbook)
    kept_rows, removed_rows = build_filtered_sheet(workbook, kpi_day)

    picker_names: dict[str, str] = {}
    if args.fetch_picker_names:
        groups = collect_wave_groups(workbook)
        default_start, default_end = picker_search_window(kpi_day)
        start_time = args.picker_start_time or default_start.strftime("%Y-%m-%d %H:%M:%S")
        end_time = args.picker_end_time or default_end.strftime("%Y-%m-%d %H:%M:%S")
        picker_names = resolve_picker_names_parallel(
            wave_nos=list(groups.keys()),
            storage_state=args.storage_state,
            start_time=start_time,
            end_time=end_time,
            page_size=args.picker_page_size,
            sample_limit=args.picker_sample_limit,
            wave_limit=args.picker_wave_limit,
            sleep_seconds=args.picker_sleep,
        )

    wave_count = build_summary_sheet(workbook, kpi_day, args.name, picker_names)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)

    start_at, end_at = kpi_window(kpi_day)
    exclude_start, exclude_end = pick_time_exclusion_window(kpi_day)
    print(f"KPI date: {kpi_day:%Y-%m-%d}")
    print(f"KPI export window: {start_at:%Y-%m-%d %H:%M:%S} ~ {end_at:%Y-%m-%d %H:%M:%S}")
    print(f"pick-time exclusion window: {exclude_start:%Y-%m-%d %H:%M:%S} ~ {exclude_end:%Y-%m-%d %H:%M:%S}")
    print(f"kept rows: {kept_rows}")
    print(f"removed rows: {removed_rows}")
    print(f"wave summary rows: {wave_count}")
    if args.fetch_picker_names:
        print(f"picker names found: {sum(1 for value in picker_names.values() if value)}")
    print(f"output file: {output_path.resolve()}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Clean OMP delivery export Excel and build KPI wave summary.")
    parser.add_argument("input", help="Raw exported Excel file path")
    parser.add_argument("--kpi-date", required=True, help="KPI date, YYYY-MM-DD, for example 2026-06-02")
    parser.add_argument("--name", default="", help="Fallback name when picker name cannot be fetched")
    parser.add_argument("--output", default="", help="Output Excel path, default writes to output directory")
    parser.add_argument("--fetch-picker-names", action="store_true", help="Fetch picker name from OMP progress logs")
    parser.add_argument("--storage-state", default="", help="Optional Playwright storage_state JSON")
    parser.add_argument("--picker-start-time", default="", help="Override wave search start time")
    parser.add_argument("--picker-end-time", default="", help="Override wave search end time")
    parser.add_argument("--picker-page-size", type=int, default=20)
    parser.add_argument("--picker-sample-limit", type=int, default=3)
    parser.add_argument("--picker-wave-limit", type=int, default=0, help="Only fetch the first N wave picker names; 0 means all")
    parser.add_argument("--picker-sleep", type=float, default=0.0)
    args = parser.parse_args()

    input_path = Path(args.input).resolve()
    output_path = Path(args.output).resolve() if args.output else default_output_path(input_path).resolve()
    clean_workbook(input_path, output_path, parse_kpi_date(args.kpi_date), args)


if __name__ == "__main__":
    main()

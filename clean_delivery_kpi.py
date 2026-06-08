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
    pick_time_window,
    picker_search_window,
    reset_sheet,
    resize_columns,
    style_header,
)
from omp_api import resolve_picker_names_parallel

MAIN_SHEET = "\u51fa\u5e93\u5355"
FILTERED_SHEET = "\u62e3\u8d27\u65f6\u95f4\u7a97\u53e3"
SUMMARY_SHEET = "\u6ce2\u6b21\u53f7\u53bb\u91cd\u7edf\u8ba1"
PICKER_SUMMARY_SHEET = "\u62e3\u8d27\u4eba\u6c47\u603b"
MISSING_PICKER_NAME = "OMS\u6ca1\u6709"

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

PICKER_SUMMARY_HEADERS = [
    "\u65e5\u671f",
    "\u5468",
    "\u6708",
    "\u540d\u5b57",
    "\u603b\u6570",
    "\u91cd\u590d\u6b21\u6570",
    "\u6700\u65e9\u62e3\u8d27\u65f6\u95f4",
    "\u6700\u665a\u62e3\u8d27\u65f6\u95f4",
    "\u6ce2\u6b21\u6570\u91cf",
    "\u5de5\u4f5c\u5c0f\u65f6\u6570",
    "\u5de5\u4f5c\u65f6\u95f4",
    "\u603b\u6570\u5360\u6bd4",
    "\u6ce2\u6b21\u5360\u6bd4",
    "\u4ef6/\u5c0f\u65f6",
    "\u6ce2\u6b21/\u5c0f\u65f6",
    "\u5e73\u5747\u6bcf\u6ce2\u603b\u6570",
    "\u5e73\u5747\u6bcf\u6ce2\u91cd\u590d\u6b21\u6570",
    "\u5e73\u5747\u6bcf\u6ce2\u5de5\u4f5c\u5206\u949f",
]


def build_filtered_sheet(workbook: Any, kpi_day: date) -> tuple[int, int]:
    """生成「拣货时间窗口」sheet，只保留窗口内的拣货数据。"""
    source = workbook[MAIN_SHEET]
    headers = [cell.value for cell in source[1]]
    pick_index = find_header(headers, PICK_TIME_HEADER)
    window_start, window_end = pick_time_window(kpi_day)

    reset_sheet(workbook, FILTERED_SHEET)
    filtered = workbook.create_sheet(FILTERED_SHEET)
    filtered.append(headers)

    kept_rows = 0
    removed_rows = 0
    for row in source.iter_rows(min_row=2, values_only=True):
        pick_time = parse_datetime(row[pick_index])
        if pick_time is not None and window_start <= pick_time <= window_end:
            filtered.append(list(row))
            kept_rows += 1
        else:
            removed_rows += 1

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
                picker_names.get(wave_no) or fallback_name or MISSING_PICKER_NAME,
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


def format_work_duration(hours: float) -> str:
    total_minutes = int(round(hours * 60))
    hour_value, minute_value = divmod(total_minutes, 60)
    return f"{hour_value}\u5c0f\u65f6{minute_value:02d}\u5206"


def build_picker_summary_sheet(workbook: Any) -> int:
    if SUMMARY_SHEET not in workbook.sheetnames:
        raise RuntimeError(f"Excel cannot find wave summary sheet: {SUMMARY_SHEET}")

    source = workbook[SUMMARY_SHEET]
    headers = [cell.value for cell in source[1]]
    date_index = find_header(headers, "\u65e5\u671f")
    week_index = find_header(headers, "\u5468")
    month_index = find_header(headers, "\u6708")
    name_index = find_header(headers, "\u540d\u5b57")
    qty_index = find_header(headers, "\u603b\u6570\u91cf")
    count_index = find_header(headers, "\u6b21\u53f7\u91cd\u590d\u6b21")
    min_pick_index = find_header(headers, "\u6700\u65e9\u62e3\u8d27\u65f6\u95f4")
    max_pick_index = find_header(headers, "\u6700\u665a\u62e3\u8d27\u65f6\u95f4")

    groups: OrderedDict[str, dict[str, Any]] = OrderedDict()
    for row in source.iter_rows(min_row=2, values_only=True):
        picker_name = str(row[name_index] or "").strip()
        if not picker_name:
            continue

        group = groups.setdefault(
            picker_name,
            {
                "date": row[date_index],
                "week": row[week_index],
                "month": row[month_index],
                "qty": 0.0,
                "count": 0.0,
                "waves": 0,
                "min_pick": None,
                "max_pick": None,
            },
        )

        qty = parse_number(row[qty_index])
        if qty is not None:
            group["qty"] += qty
        count = parse_number(row[count_index])
        if count is not None:
            group["count"] += count
        group["waves"] += 1

        min_pick = parse_datetime(row[min_pick_index])
        max_pick = parse_datetime(row[max_pick_index])
        if min_pick is not None:
            group["min_pick"] = min_pick if group["min_pick"] is None else min(group["min_pick"], min_pick)
        if max_pick is not None:
            group["max_pick"] = max_pick if group["max_pick"] is None else max(group["max_pick"], max_pick)

    reset_sheet(workbook, PICKER_SUMMARY_SHEET)
    summary = workbook.create_sheet(PICKER_SUMMARY_SHEET)
    summary.append(PICKER_SUMMARY_HEADERS)

    total_qty = sum(group["qty"] for group in groups.values())
    total_waves = sum(group["waves"] for group in groups.values())
    sorted_groups = sorted(groups.items(), key=lambda item: item[1]["qty"], reverse=True)
    for picker_name, group in sorted_groups:
        min_pick = group["min_pick"]
        max_pick = group["max_pick"]
        work_hours = 0.0
        if min_pick is not None and max_pick is not None and max_pick >= min_pick:
            work_hours = round((max_pick - min_pick).total_seconds() / 3600.0, 6)

        qty_value = int(group["qty"]) if group["qty"].is_integer() else round(group["qty"], 2)
        count_value = int(group["count"]) if group["count"].is_integer() else round(group["count"], 2)
        waves = group["waves"]
        qty_share = round(group["qty"] / total_qty, 6) if total_qty else 0
        wave_share = round(waves / total_waves, 6) if total_waves else 0
        qty_per_hour = round(group["qty"] / work_hours, 2) if work_hours > 0 else 0
        waves_per_hour = round(waves / work_hours, 2) if work_hours > 0 else 0
        avg_qty_per_wave = round(group["qty"] / waves, 2) if waves else 0
        avg_count_per_wave = round(group["count"] / waves, 2) if waves else 0
        avg_minutes_per_wave = round((work_hours * 60) / waves, 2) if waves else 0
        summary.append(
            [
                group["date"],
                group["week"],
                group["month"],
                picker_name,
                qty_value,
                count_value,
                format_datetime(min_pick),
                format_datetime(max_pick),
                waves,
                work_hours,
                format_work_duration(work_hours),
                qty_share,
                wave_share,
                qty_per_hour,
                waves_per_hour,
                avg_qty_per_wave,
                avg_count_per_wave,
                avg_minutes_per_wave,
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
            max_workers=getattr(args, "picker_max_workers", 4),
            max_pages=getattr(args, "picker_max_pages", 50),
            retry_rounds=getattr(args, "picker_retry_rounds", 5),
            require_all=False,
            cache_path=getattr(args, "picker_cache", ""),
        )

    wave_count = build_summary_sheet(workbook, kpi_day, args.name, picker_names)
    picker_count = build_picker_summary_sheet(workbook)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)

    start_at, end_at = kpi_window(kpi_day)
    window_start, window_end = pick_time_window(kpi_day)
    print(f"KPI date: {kpi_day:%Y-%m-%d}")
    print(f"KPI export window: {start_at:%Y-%m-%d %H:%M:%S} ~ {end_at:%Y-%m-%d %H:%M:%S}")
    print(f"pick-time window: {window_start:%Y-%m-%d %H:%M:%S} ~ {window_end:%Y-%m-%d %H:%M:%S}")
    print(f"kept rows: {kept_rows}")
    print(f"removed rows: {removed_rows}")
    print(f"wave summary rows: {wave_count}")
    print(f"picker summary rows: {picker_count}")
    if args.fetch_picker_names:
        missing_count = wave_count - sum(1 for value in picker_names.values() if value)
        print(f"picker names found: {sum(1 for value in picker_names.values() if value)}")
        print(f"picker names fallback OMS\u6ca1\u6709: {missing_count}")
    print(f"output file: {output_path.resolve()}")


def main() -> None:
    parser = argparse.ArgumentParser(description="Clean OMP delivery export Excel and build KPI wave summary.")
    parser.add_argument("input", help="Raw exported Excel file path")
    parser.add_argument("--kpi-date", required=True, help="KPI date, YYYY-MM-DD, for example 2026-06-02")
    parser.add_argument("--name", default=MISSING_PICKER_NAME, help="Fallback name when picker name cannot be fetched")
    parser.add_argument("--output", default="", help="Output Excel path, default writes to output directory")
    parser.add_argument("--fetch-picker-names", action="store_true", help="Fetch picker name from OMP progress logs")
    parser.add_argument("--storage-state", default="", help="Optional Playwright storage_state JSON")
    parser.add_argument("--picker-start-time", default="", help="Override wave search start time")
    parser.add_argument("--picker-end-time", default="", help="Override wave search end time")
    parser.add_argument("--picker-page-size", type=int, default=20)
    parser.add_argument("--picker-sample-limit", type=int, default=3)
    parser.add_argument("--picker-wave-limit", type=int, default=0, help="Only fetch the first N wave picker names; 0 means all")
    parser.add_argument("--picker-sleep", type=float, default=0.0)
    parser.add_argument("--picker-max-workers", type=int, default=4)
    parser.add_argument("--picker-max-pages", type=int, default=50)
    parser.add_argument("--picker-retry-rounds", type=int, default=5)
    parser.add_argument("--picker-cache", default="", help="JSON cache for wave picker names")
    parser.add_argument("--allow-missing-picker-names", action="store_true")
    args = parser.parse_args()

    input_path = Path(args.input).resolve()
    output_path = Path(args.output).resolve() if args.output else default_output_path(input_path).resolve()
    clean_workbook(input_path, output_path, parse_kpi_date(args.kpi_date), args)


if __name__ == "__main__":
    main()

from __future__ import annotations

import argparse
from pathlib import Path

from openpyxl import load_workbook

from clean_delivery_kpi import MISSING_PICKER_NAME, SUMMARY_SHEET, build_picker_summary_sheet
from kpi_common import find_header, parse_kpi_date, picker_search_window
from omp_api import resolve_picker_names_parallel


def parse_waves(value: str) -> list[str]:
    return [part.strip() for part in value.split(",") if part.strip()]


def collect_target_waves(sheet, explicit_waves: list[str]) -> tuple[list[str], int, int]:
    headers = [cell.value for cell in sheet[1]]
    name_index = find_header(headers, "名字")
    wave_index = find_header(headers, "波次号")

    if explicit_waves:
        return list(dict.fromkeys(explicit_waves)), name_index + 1, wave_index + 1

    waves: list[str] = []
    for row in sheet.iter_rows(min_row=2):
        name = str(row[name_index].value or "").strip()
        wave_no = str(row[wave_index].value or "").strip()
        if wave_no and not name:
            waves.append(wave_no)
    return list(dict.fromkeys(waves)), name_index + 1, wave_index + 1


def main() -> None:
    parser = argparse.ArgumentParser(description="Repair picker names in an existing KPI workbook.")
    parser.add_argument("input", help="KPI workbook containing 波次号去重统计")
    parser.add_argument("--kpi-date", required=True, help="KPI date, YYYY-MM-DD")
    parser.add_argument("--waves", default="", help="Comma-separated waves to repair. Empty means all blank names.")
    parser.add_argument("--output", default="", help="Output path. Defaults to overwrite input.")
    parser.add_argument("--storage-state", default="storage_state.json")
    parser.add_argument("--picker-start-time", default="")
    parser.add_argument("--picker-end-time", default="")
    parser.add_argument("--picker-page-size", type=int, default=50)
    parser.add_argument("--picker-sample-limit", type=int, default=2)
    parser.add_argument("--picker-max-workers", type=int, default=2)
    parser.add_argument("--picker-max-pages", type=int, default=80)
    parser.add_argument("--picker-retry-rounds", type=int, default=5)
    parser.add_argument("--picker-sleep", type=float, default=0.5)
    parser.add_argument("--picker-cache", default="", help="JSON cache for wave picker names")
    parser.add_argument("--allow-missing-picker-names", action="store_true")
    args = parser.parse_args()

    input_path = Path(args.input).resolve()
    output_path = Path(args.output).resolve() if args.output else input_path
    kpi_day = parse_kpi_date(args.kpi_date)

    workbook = load_workbook(input_path)
    if SUMMARY_SHEET not in workbook.sheetnames:
        raise RuntimeError(f"Excel cannot find sheet: {SUMMARY_SHEET}")

    summary = workbook[SUMMARY_SHEET]
    target_waves, name_column, wave_column = collect_target_waves(summary, parse_waves(args.waves))
    if not target_waves:
        print("No picker names need repair.")
        return

    default_start, default_end = picker_search_window(kpi_day)
    start_time = args.picker_start_time or default_start.strftime("%Y-%m-%d %H:%M:%S")
    end_time = args.picker_end_time or default_end.strftime("%Y-%m-%d %H:%M:%S")
    print(f"repair waves: {len(target_waves)}")
    print(f"lookup window: {start_time} ~ {end_time}")

    picker_names = resolve_picker_names_parallel(
        wave_nos=target_waves,
        storage_state=args.storage_state,
        start_time=start_time,
        end_time=end_time,
        page_size=args.picker_page_size,
        sample_limit=args.picker_sample_limit,
        max_workers=args.picker_max_workers,
        max_pages=args.picker_max_pages,
        retry_rounds=args.picker_retry_rounds,
        sleep_seconds=args.picker_sleep,
        require_all=False,
        cache_path=args.picker_cache,
    )

    repaired = 0
    target_wave_set = set(target_waves)
    for row in summary.iter_rows(min_row=2):
        wave_no = str(row[wave_column - 1].value or "").strip()
        picker_name = picker_names.get(wave_no) or MISSING_PICKER_NAME
        if wave_no in target_wave_set:
            row[name_column - 1].value = picker_name
            repaired += 1

    picker_count = build_picker_summary_sheet(workbook)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)
    print(f"repaired rows: {repaired}")
    print(f"picker summary rows: {picker_count}")
    print(f"output file: {output_path}")


if __name__ == "__main__":
    main()

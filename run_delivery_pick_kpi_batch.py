from __future__ import annotations

import argparse
from argparse import Namespace
from datetime import date, datetime, timedelta
from pathlib import Path

from clean_delivery_kpi import MISSING_PICKER_NAME
from run_delivery_kpi_once import run_delivery_kpi


def parse_date(value: str) -> date:
    return datetime.strptime(value, "%Y-%m-%d").date()


def iter_dates(start_date: date, end_date: date) -> list[date]:
    if end_date < start_date:
        raise ValueError("--end-date cannot be before --start-date")
    days: list[date] = []
    current = start_date
    while current <= end_date:
        days.append(current)
        current += timedelta(days=1)
    return days


def parse_dates_arg(value: str) -> list[date]:
    result: list[date] = []
    for part in value.split(","):
        text = part.strip()
        if text:
            result.append(parse_date(text))
    if not result:
        raise ValueError("--dates must contain at least one date")
    return result


def resolve_target_dates(args: argparse.Namespace) -> list[date]:
    if args.dates:
        return parse_dates_arg(args.dates)
    if not args.start_date or not args.end_date:
        raise ValueError("Pass either --dates or both --start-date and --end-date")
    return iter_dates(parse_date(args.start_date), parse_date(args.end_date))


def args_for_day(args: argparse.Namespace, kpi_day: date) -> Namespace:
    return Namespace(
        kpi_date=kpi_day.strftime("%Y-%m-%d"),
        storage_state=args.storage_state,
        wh_code=args.wh_code,
        status=args.status,
        output_dir=args.output_dir,
        attempts=args.attempts,
        interval=args.interval,
        name=args.name,
        fetch_picker_names=not args.no_fetch_picker_names,
        picker_start_time=args.picker_start_time,
        picker_end_time=args.picker_end_time,
        picker_page_size=args.picker_page_size,
        picker_sample_limit=args.picker_sample_limit,
        picker_wave_limit=args.picker_wave_limit,
        picker_sleep=args.picker_sleep,
        picker_max_workers=args.picker_max_workers,
        picker_max_pages=args.picker_max_pages,
        picker_retry_rounds=args.picker_retry_rounds,
        picker_cache=args.picker_cache,
        allow_missing_picker_names=args.allow_missing_picker_names,
    )


def main() -> None:
    parser = argparse.ArgumentParser(
        description="Batch export delivery Excel files and build picker KPI workbooks.",
    )
    parser.add_argument("--dates", default="", help="Comma-separated KPI dates, for example 2026-06-02,2026-06-03")
    parser.add_argument("--start-date", default="", help="First KPI date, YYYY-MM-DD")
    parser.add_argument("--end-date", default="", help="Last KPI date, YYYY-MM-DD")
    parser.add_argument("--storage-state", default="storage_state.json")
    parser.add_argument("--wh-code", default="US02")
    parser.add_argument("--status", default="100")
    parser.add_argument("--output-dir", default="output")
    parser.add_argument("--attempts", type=int, default=30)
    parser.add_argument("--interval", type=int, default=10)
    parser.add_argument("--name", default=MISSING_PICKER_NAME, help="Fallback picker name")
    parser.add_argument("--no-fetch-picker-names", action="store_true")
    parser.add_argument("--picker-start-time", default="", help="Override OMP wave search start time")
    parser.add_argument("--picker-end-time", default="", help="Override OMP wave search end time")
    parser.add_argument("--picker-page-size", type=int, default=50)
    parser.add_argument("--picker-sample-limit", type=int, default=2)
    parser.add_argument("--picker-wave-limit", type=int, default=0, help="Only fetch first N waves; 0 means all")
    parser.add_argument("--picker-sleep", type=float, default=0.0)
    parser.add_argument("--picker-max-workers", type=int, default=4)
    parser.add_argument("--picker-max-pages", type=int, default=50)
    parser.add_argument("--picker-retry-rounds", type=int, default=5)
    parser.add_argument("--picker-cache", default="", help="JSON cache for wave picker names")
    parser.add_argument("--allow-missing-picker-names", action="store_true")
    parser.add_argument("--continue-on-error", action="store_true")
    args = parser.parse_args()

    target_dates = resolve_target_dates(args)
    Path(args.output_dir).mkdir(parents=True, exist_ok=True)

    completed: list[tuple[date, Path, Path]] = []
    failed: list[tuple[date, str]] = []
    for index, kpi_day in enumerate(target_dates, start=1):
        print(f"\n{'=' * 72}", flush=True)
        print(f"Batch {index}/{len(target_dates)} KPI date: {kpi_day:%Y-%m-%d}", flush=True)
        print(f"{'=' * 72}", flush=True)
        try:
            raw_path, cleaned_path = run_delivery_kpi(args_for_day(args, kpi_day))
            completed.append((kpi_day, raw_path, cleaned_path))
        except Exception as exc:
            failed.append((kpi_day, str(exc)))
            print(f"FAILED {kpi_day:%Y-%m-%d}: {exc}", flush=True)
            if not args.continue_on_error:
                break

    print(f"\n{'=' * 72}", flush=True)
    print("BATCH SUMMARY", flush=True)
    print(f"{'=' * 72}", flush=True)
    for kpi_day, raw_path, cleaned_path in completed:
        print(f"OK {kpi_day:%Y-%m-%d}", flush=True)
        print(f"  raw:     {raw_path}", flush=True)
        print(f"  cleaned: {cleaned_path}", flush=True)
    for kpi_day, message in failed:
        print(f"FAILED {kpi_day:%Y-%m-%d}: {message}", flush=True)

    if failed:
        raise SystemExit(1)


if __name__ == "__main__":
    main()

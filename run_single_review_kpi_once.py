"""Standalone runner for KPI #2: 一单一件扫码 / 复核 KPI

Quick test:
  python run_single_review_kpi_once.py --kpi-date 2026-06-01 --output output/delivery_20260601_single_review.xlsx --fetch-reviewer-names --storage-state storage_state.json

Or use existing export:
  python run_single_review_kpi_once.py --kpi-date 2026-06-01 --input output/delivery_20260601.xlsx --fetch-reviewer-names --storage-state storage_state.json
"""
from __future__ import annotations

import argparse
import sys
from datetime import datetime
from pathlib import Path

PROJECT_DIR = Path(__file__).resolve().parent
if str(PROJECT_DIR) not in sys.path:
    sys.path.insert(0, str(PROJECT_DIR))

from clean_single_review_kpi import clean_single_review_kpi
from kpi_common import parse_kpi_date


def main() -> None:
    parser = argparse.ArgumentParser(description="一单一件扫码/复核 KPI (standalone)")
    parser.add_argument("--kpi-date", required=True, help="KPI date, YYYY-MM-DD")
    parser.add_argument("--input", default="", help="Input Excel path")
    parser.add_argument("--output", default="", help="Output Excel path")
    parser.add_argument("--fetch-reviewer-names", action="store_true",
                        help="Fetch reviewer names from OMP API")
    parser.add_argument("--storage-state", default="",
                        help="Playwright storage_state JSON path")
    parser.add_argument("--reviewer-start-time", default="")
    parser.add_argument("--reviewer-end-time", default="")
    parser.add_argument("--reviewer-page-size", type=int, default=20)
    parser.add_argument("--reviewer-sample-limit", type=int, default=3)
    parser.add_argument("--reviewer-wave-limit", type=int, default=0)
    parser.add_argument("--reviewer-max-workers", type=int, default=4)
    args = parser.parse_args()

    kpi_day = parse_kpi_date(args.kpi_date)

    # Determine input path
    if args.input:
        input_path = Path(args.input).resolve()
        if not input_path.exists():
            print(f"ERROR: Input file not found: {input_path}")
            sys.exit(1)
    else:
        # Look for latest delivery export
        output_dir = PROJECT_DIR / "output"
        candidates = sorted(output_dir.glob("delivery_*.xlsx"), reverse=True)
        # Filter out kpi/cleaned files
        candidates = [c for c in candidates if "kpi" not in c.stem.lower() and "picker" not in c.stem.lower()]
        if candidates:
            input_path = candidates[0]
            print(f"Auto-detected input: {input_path}")
        else:
            print("ERROR: No input file found. Use --input to specify one.")
            sys.exit(1)

    # Determine output path
    if args.output:
        output_path = Path(args.output).resolve()
    else:
        output_dir = PROJECT_DIR / "output"
        output_dir.mkdir(parents=True, exist_ok=True)
        output_path = output_dir / f"{input_path.stem}_single_review_kpi.xlsx"

    print(f"Input:  {input_path}")
    print(f"Output: {output_path}")
    print(f"KPI date: {kpi_day}")

    clean_single_review_kpi(input_path, output_path, kpi_day, args)


if __name__ == "__main__":
    main()

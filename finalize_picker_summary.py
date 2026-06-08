from __future__ import annotations

import argparse
from pathlib import Path

from openpyxl import load_workbook

from clean_delivery_kpi import build_picker_summary_sheet


def main() -> None:
    parser = argparse.ArgumentParser(description="Build picker summary from the wave summary sheet.")
    parser.add_argument("input", help="KPI workbook that already contains 波次号去重统计")
    parser.add_argument("--output", default="", help="Output workbook path. Defaults to overwrite input.")
    args = parser.parse_args()

    input_path = Path(args.input).resolve()
    output_path = Path(args.output).resolve() if args.output else input_path

    workbook = load_workbook(input_path)
    picker_count = build_picker_summary_sheet(workbook)
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)

    print(f"picker summary rows: {picker_count}")
    print(f"output file: {output_path}")


if __name__ == "__main__":
    main()

from __future__ import annotations

import argparse
import json
from pathlib import Path

from openpyxl import load_workbook

from kpi_common import find_header


SUMMARY_SHEET = "\u6ce2\u6b21\u53f7\u53bb\u91cd\u7edf\u8ba1"
NAME_HEADER = "\u540d\u5b57"
WAVE_HEADER = "\u6ce2\u6b21\u53f7"


def load_cache(path: Path) -> dict[str, str]:
    if not path.exists():
        return {}
    try:
        data = json.loads(path.read_text(encoding="utf-8"))
    except Exception:
        return {}
    if not isinstance(data, dict):
        return {}
    return {
        str(wave_no).strip(): str(name).strip()
        for wave_no, name in data.items()
        if str(wave_no).strip() and str(name).strip()
    }


def collect_names(workbook_path: Path) -> dict[str, str]:
    workbook = load_workbook(workbook_path, read_only=True, data_only=True)
    if SUMMARY_SHEET not in workbook.sheetnames:
        print(f"skip {workbook_path}: missing sheet {SUMMARY_SHEET}")
        return {}

    sheet = workbook[SUMMARY_SHEET]
    headers = [cell.value for cell in next(sheet.iter_rows(min_row=1, max_row=1))]
    name_index = find_header(headers, NAME_HEADER)
    wave_index = find_header(headers, WAVE_HEADER)

    result: dict[str, str] = {}
    for row in sheet.iter_rows(min_row=2, values_only=True):
        wave_no = str(row[wave_index] or "").strip()
        picker_name = str(row[name_index] or "").strip()
        if wave_no and picker_name:
            result[wave_no] = picker_name
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description="Seed wave picker-name cache from existing KPI workbooks.")
    parser.add_argument("workbooks", nargs="+", help="Existing KPI workbooks containing wave summary sheet")
    parser.add_argument("--cache", default="output/picker_names_cache.json", help="Picker-name JSON cache path")
    args = parser.parse_args()

    cache_path = Path(args.cache)
    cache = load_cache(cache_path)
    before = len(cache)

    for workbook_arg in args.workbooks:
        workbook_path = Path(workbook_arg)
        names = collect_names(workbook_path)
        cache.update(names)
        print(f"{workbook_path}: loaded {len(names)} names")

    cache_path.parent.mkdir(parents=True, exist_ok=True)
    cache_path.write_text(
        json.dumps(cache, ensure_ascii=False, indent=2, sort_keys=True),
        encoding="utf-8",
    )
    print(f"cache: {cache_path.resolve()}")
    print(f"cache names: {before} -> {len(cache)}")


if __name__ == "__main__":
    main()

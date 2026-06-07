from __future__ import annotations

from collections.abc import Sequence
from datetime import date, datetime, time, timedelta
from typing import Any

from openpyxl.styles import Font
from openpyxl.utils import get_column_letter


DATETIME_FORMATS = (
    "%Y-%m-%d %H:%M:%S",
    "%Y/%m/%d %H:%M:%S",
    "%Y-%m-%d %H:%M",
    "%Y/%m/%d %H:%M",
)


def parse_kpi_date(value: str) -> date:
    return datetime.strptime(value, "%Y-%m-%d").date()


def parse_datetime(value: Any) -> datetime | None:
    if value is None or value == "":
        return None
    if isinstance(value, datetime):
        return value.replace(tzinfo=None)
    if isinstance(value, date):
        return datetime.combine(value, time.min)

    text = str(value).strip()
    if not text:
        return None

    for fmt in DATETIME_FORMATS:
        try:
            return datetime.strptime(text, fmt)
        except ValueError:
            continue
    return None


def parse_number(value: Any) -> float | None:
    if value is None or value == "" or isinstance(value, bool):
        return None
    if isinstance(value, (int, float)):
        return float(value)
    try:
        return float(str(value).strip().replace(",", ""))
    except ValueError:
        return None


def compact_header(value: Any) -> str:
    return " ".join(str(value or "").replace("\n", " ").split())


def _header_candidates(candidates: str | Sequence[str]) -> list[str]:
    if isinstance(candidates, str):
        return [compact_header(candidates)]
    return [compact_header(candidate) for candidate in candidates]


def find_header(headers: list[Any], candidates: str | Sequence[str]) -> int:
    normalized_candidates = _header_candidates(candidates)
    for index, header in enumerate(headers):
        if compact_header(header) in normalized_candidates:
            return index
    if isinstance(candidates, str):
        raise RuntimeError(f"Excel missing required column: {candidates}")
    raise RuntimeError(f"Excel missing required column. Tried: {list(candidates)}")


def find_header_optional(headers: list[Any], candidates: str | Sequence[str]) -> int | None:
    try:
        return find_header(headers, candidates)
    except RuntimeError:
        return None


def kpi_window(kpi_day: date) -> tuple[datetime, datetime]:
    start_at = datetime.combine(kpi_day - timedelta(days=1), time(22, 30, 0))
    if kpi_day.weekday() == 4:
        end_at = datetime.combine(kpi_day, time(23, 59, 59))
    else:
        end_at = datetime.combine(kpi_day, time(22, 30, 0))
    return start_at, end_at


def picker_search_window(kpi_day: date) -> tuple[datetime, datetime]:
    return kpi_window(kpi_day)


def pick_time_exclusion_window(kpi_day: date) -> tuple[datetime, datetime]:
    start_at = datetime.combine(kpi_day - timedelta(days=1), time(22, 30, 0))
    end_at = datetime.combine(kpi_day, time(10, 30, 0))
    return start_at, end_at


def format_date(value: date) -> str:
    return value.strftime("%Y/%m/%d")


def format_datetime(value: datetime | None) -> str:
    return "" if value is None else value.strftime("%Y/%m/%d %H:%M:%S")


def round2(value: float) -> float:
    return round(value, 2)


def hours_between(start_dt: datetime, end_dt: datetime) -> float:
    return round2((end_dt - start_dt).total_seconds() / 3600.0)


def median(values: list[float]) -> float:
    if not values:
        return 0.0
    sorted_vals = sorted(values)
    midpoint = len(sorted_vals) // 2
    if len(sorted_vals) % 2 == 0:
        return round2((sorted_vals[midpoint - 1] + sorted_vals[midpoint]) / 2)
    return round2(sorted_vals[midpoint])


def reset_sheet(workbook: Any, title: str) -> None:
    if title in workbook.sheetnames:
        workbook.remove(workbook[title])


def style_header(sheet: Any) -> None:
    for cell in sheet[1]:
        cell.font = Font(bold=True)
    sheet.freeze_panes = "A2"
    sheet.auto_filter.ref = sheet.dimensions


def auto_width(sheet: Any, max_width: int = 36) -> None:
    for column_cells in sheet.columns:
        column_letter = get_column_letter(column_cells[0].column)
        width = 10
        for cell in column_cells:
            value = "" if cell.value is None else str(cell.value)
            width = max(width, min(len(value) + 2, max_width))
        sheet.column_dimensions[column_letter].width = width


resize_columns = auto_width

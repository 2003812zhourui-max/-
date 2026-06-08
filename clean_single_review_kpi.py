"""KPI #2: 一单一件扫码 / 复核 KPI

业务规则:
  总数量 = 1
  复核时间不为空
  → 使用复核时间统计复核人效

流程:
  1. 读取原始 Excel，找「出库单」sheet
  2. 识别字段：总数量、复核时间、波次号、出库单号
  3. 筛选总数量=1 且复核时间不为空的行
  4. 按复核时间套 KPI 时间窗口
  5. 通过 OMP API 查询复核人（按波次号 → delivery/page → log/progress）
  6. 生成明细、汇总、异常三个 sheet

用法:
  python clean_single_review_kpi.py delivery_20260601.xlsx --kpi-date 2026-06-01 --fetch-reviewer-names --storage-state storage_state.json
"""
from __future__ import annotations

import argparse
from collections import Counter, defaultdict
from datetime import date, datetime
from pathlib import Path
from typing import Any

from openpyxl import load_workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

from kpi_common import (
    compact_header,
    find_header,
    find_header_optional,
    format_date,
    format_datetime,
    kpi_window,
    parse_datetime,
    parse_kpi_date,
    parse_number,
    reset_sheet,
    resize_columns,
    round2,
    TOTAL_QTY_CANDIDATES,
    REVIEW_TIME_CANDIDATES,
    WAVE_NO_CANDIDATES_COMMON,
    DELIVERY_NO_CANDIDATES,
)

# ── Sheet 名称 ──────────────────────────────────────────────
MAIN_SHEET = "出库单"
DETAIL_SHEET = "一单一件复核明细"
SUMMARY_SHEET = "一单一件复核KPI汇总"
ANOMALY_SHEET = "一单一件复核异常"

KPI_TYPE = "一单一件复核"

# ── 明细表头 ────────────────────────────────────────────────
DETAIL_HEADERS = [
    "出库单号",
    "波次号",
    "总数量",
    "复核时间",
    "复核人账号",
    "复核人姓名",
    "KPI日期",
    "异常原因",
]

# ── 汇总表头 ────────────────────────────────────────────────
SUMMARY_HEADERS = [
    "KPI类型",
    "复核人账号",
    "复核人姓名",
    "单量",
    "件数",
    "波次数",
    "最早复核时间",
    "最晚复核时间",
    "工作时长",
    "单量人效",
    "件数人效",
    "异常数",
]

# ── 异常表头 ────────────────────────────────────────────────
ANOMALY_HEADERS = [
    "异常类型",
    "异常原因",
    "出库单号",
    "波次号",
    "总数量",
    "复核时间",
    "原始行号",
    "原始数据",
]

# ── 样式 ────────────────────────────────────────────────────
HEADER_FILL = PatternFill(start_color="4472C4", end_color="4472C4", fill_type="solid")
HEADER_FONT = Font(bold=True, color="FFFFFF", size=11)
ANOMALY_FILL = PatternFill(start_color="FF6B6B", end_color="FF6B6B", fill_type="solid")
ANOMALY_FONT = Font(bold=True, color="FFFFFF", size=11)


def style_sheet(ws: Any, header_fill=None, header_font=None) -> None:
    """统一设置 sheet 样式"""
    if header_fill is None:
        header_fill = HEADER_FILL
    if header_font is None:
        header_font = HEADER_FONT
    for cell in ws[1]:
        cell.font = header_font
        cell.fill = header_fill
        cell.alignment = Alignment(horizontal="center", vertical="center")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions


def _row_to_text(row: tuple, max_len: int = 200) -> str:
    """Row data to compact string for anomaly logging."""
    parts = [str(v) if v is not None else "" for v in row]
    text = " | ".join(parts)
    if len(text) > max_len:
        text = text[:max_len] + "..."
    return text


# ── 数据提取与异常收集 ─────────────────────────────────────
def extract_qualified_rows(
    workbook: Any,
    kpi_day: date,
) -> dict[str, Any]:
    """Extract rows matching the single-review KPI criteria.

    Returns a dict with:
      - qualified_rows: list of dicts (rows that pass all filters)
      - anomalies: list of anomaly dicts
      - wave_set: set of unique wave numbers (for reviewer resolution)
      - total_rows: total rows processed
      - skipped_out_of_window: rows outside KPI time window
    """
    if MAIN_SHEET not in workbook.sheetnames:
        raise RuntimeError(f"Excel missing main sheet: {MAIN_SHEET}")

    ws = workbook[MAIN_SHEET]
    headers = [cell.value for cell in ws[1]]

    # Find headers
    total_qty_idx = find_header(headers, TOTAL_QTY_CANDIDATES)
    review_time_idx = find_header(headers, REVIEW_TIME_CANDIDATES)
    wave_no_idx = find_header(headers, WAVE_NO_CANDIDATES_COMMON)
    delivery_no_idx = find_header(headers, DELIVERY_NO_CANDIDATES)

    kpi_start, kpi_end = kpi_window(kpi_day)

    qualified_rows: list[dict[str, Any]] = []
    anomalies: list[dict[str, Any]] = []
    wave_set: set[str] = set()
    skipped_out_of_window = 0
    total_processed = 0

    for row_idx, row in enumerate(ws.iter_rows(min_row=2, values_only=True), start=2):
        total_processed += 1
        raw_row_data = list(row)

        # Parse total qty
        total_qty_raw = row[total_qty_idx] if total_qty_idx < len(row) else None
        total_qty = parse_number(total_qty_raw)

        if total_qty is None:
            # Can't parse total qty — anomaly
            anomalies.append({
                "type": "总数量无法解析",
                "reason": f"总数量字段无法解析为数字: {total_qty_raw}",
                "delivery_no": str(row[delivery_no_idx] or "").strip() if delivery_no_idx < len(row) else "",
                "wave_no": str(row[wave_no_idx] or "").strip() if wave_no_idx < len(row) else "",
                "total_qty": str(total_qty_raw),
                "review_time": str(row[review_time_idx] or "") if review_time_idx < len(row) else "",
                "source_row": row_idx,
                "raw_data": _row_to_text(row),
            })
            continue

        if total_qty != 1.0:
            # Not applicable for this KPI — silently skip
            continue

        # total_qty == 1: candidate for single-review KPI
        delivery_no = str(row[delivery_no_idx] or "").strip() if delivery_no_idx < len(row) else ""
        wave_no = str(row[wave_no_idx] or "").strip() if wave_no_idx < len(row) else ""

        # Check review_time
        review_time_raw = row[review_time_idx] if review_time_idx < len(row) else None
        review_time = parse_datetime(review_time_raw)

        if review_time is None:
            # total_qty=1 but review_time is empty or unparseable
            if review_time_raw is None or str(review_time_raw).strip() == "":
                reason = "总数量=1，但复核时间为空"
                anom_type = "复核时间为空"
            else:
                reason = f"复核时间无法解析: {review_time_raw}"
                anom_type = "复核时间无法解析"
            anomalies.append({
                "type": anom_type,
                "reason": reason,
                "delivery_no": delivery_no,
                "wave_no": wave_no,
                "total_qty": str(int(total_qty)),
                "review_time": str(review_time_raw) if review_time_raw is not None else "",
                "source_row": row_idx,
                "raw_data": _row_to_text(row),
            })
            continue

        # Check wave_no empty
        if not wave_no:
            anomalies.append({
                "type": "波次号为空",
                "reason": "波次号为空，无法查询复核人",
                "delivery_no": delivery_no,
                "wave_no": "",
                "total_qty": str(int(total_qty)),
                "review_time": format_datetime(review_time),
                "source_row": row_idx,
                "raw_data": _row_to_text(row),
            })
            continue

        # Check delivery_no empty
        if not delivery_no:
            anomalies.append({
                "type": "出库单号为空",
                "reason": "出库单号为空",
                "delivery_no": "",
                "wave_no": wave_no,
                "total_qty": str(int(total_qty)),
                "review_time": format_datetime(review_time),
                "source_row": row_idx,
                "raw_data": _row_to_text(row),
            })
            continue

        # KPI time window check
        if review_time < kpi_start or review_time > kpi_end:
            skipped_out_of_window += 1
            continue

        # All checks passed → qualified row
        wave_set.add(wave_no)
        qualified_rows.append({
            "delivery_no": delivery_no,
            "wave_no": wave_no,
            "total_qty": int(total_qty),
            "review_time": review_time,
            "review_time_str": format_datetime(review_time),
            "source_row": row_idx,
            "reviewer_account": "",
            "reviewer_name": "",
            "anomaly_note": "",
        })

    print(f"Total rows processed: {total_processed}")
    print(f"Qualified rows (qty=1, review_time present, in KPI window): {len(qualified_rows)}")
    print(f"Skipped (outside KPI window): {skipped_out_of_window}")
    print(f"Anomalies: {len(anomalies)}")
    print(f"Unique waves to resolve: {len(wave_set)}")

    return {
        "qualified_rows": qualified_rows,
        "anomalies": anomalies,
        "wave_set": wave_set,
        "total_rows": total_processed,
        "skipped_out_of_window": skipped_out_of_window,
        "kpi_start": kpi_start,
        "kpi_end": kpi_end,
    }


# ── 复核人查询 ──────────────────────────────────────────────
def resolve_reviewers_for_rows(
    qualified_rows: list[dict[str, Any]],
    wave_set: set[str],
    anomalies: list[dict[str, Any]],
    storage_state: str,
    start_time: str,
    end_time: str,
    page_size: int = 20,
    sample_limit: int = 3,
    wave_limit: int = 0,
    max_workers: int = 4,
) -> dict[str, dict[str, str]]:
    """Resolve reviewer names for all waves, update qualified_rows in place.

    Rows that can't resolve a reviewer are moved to anomalies.
    Returns {wave_no: {"account": str, "name": str}} for successfully resolved waves.
    """
    if not wave_set:
        return {}

    from omp_api import resolve_reviewer_names_parallel

    wave_list = list(wave_set)
    reviewer_map = resolve_reviewer_names_parallel(
        wave_nos=wave_list,
        storage_state=storage_state,
        start_time=start_time,
        end_time=end_time,
        page_size=page_size,
        sample_limit=sample_limit,
        wave_limit=wave_limit,
        max_workers=max_workers,
    )

    # Update qualified rows with reviewer info
    unresolved_rows: list[dict[str, Any]] = []
    for row in qualified_rows:
        wno = row["wave_no"]
        info = reviewer_map.get(wno)
        if info and info.get("account"):
            row["reviewer_account"] = info["account"]
            row["reviewer_name"] = info.get("name", info["account"])
        else:
            # No reviewer found → move to anomalies
            unresolved_rows.append(row)

    # Move unresolved to anomalies
    for row in unresolved_rows:
        qualified_rows.remove(row)
        anomalies.append({
            "type": "查不到复核人",
            "reason": f"波次号 {row['wave_no']} 未能在log/progress中找到复核事件",
            "delivery_no": row["delivery_no"],
            "wave_no": row["wave_no"],
            "total_qty": str(row["total_qty"]),
            "review_time": row["review_time_str"],
            "source_row": row["source_row"],
            "raw_data": f"delivery={row['delivery_no']} wave={row['wave_no']}",
        })

    found = len(reviewer_map)
    unresolved = len(unresolved_rows)
    print(f"Reviewers resolved: {found}/{len(wave_set)} waves")
    print(f"Rows with unresolved reviewer (moved to anomalies): {unresolved}")
    print(f"Qualified rows after reviewer resolution: {len(qualified_rows)}")

    return reviewer_map


# ── 生成明细 sheet ──────────────────────────────────────────
def build_detail_sheet(
    workbook: Any,
    qualified_rows: list[dict[str, Any]],
    kpi_day: date,
) -> None:
    """Generate 一单一件复核明细 sheet."""
    reset_sheet(workbook, DETAIL_SHEET)
    ws = workbook.create_sheet(DETAIL_SHEET)
    ws.append(DETAIL_HEADERS)

    kpi_date_str = format_date(kpi_day)

    for row in qualified_rows:
        ws.append([
            row["delivery_no"],
            row["wave_no"],
            row["total_qty"],
            row["review_time_str"],
            row["reviewer_account"],
            row["reviewer_name"],
            kpi_date_str,
            row["anomaly_note"],
        ])

    style_sheet(ws)
    resize_columns(ws)


# ── 聚合统计 ────────────────────────────────────────────────
def aggregate_reviewer_stats(
    qualified_rows: list[dict[str, Any]],
    anomaly_count_by_reviewer: dict[str, int] | None = None,
) -> list[dict[str, Any]]:
    """Aggregate qualified rows by reviewer."""
    if anomaly_count_by_reviewer is None:
        anomaly_count_by_reviewer = {}

    reviewer_data: dict[str, dict[str, Any]] = {}

    for row in qualified_rows:
        account = row["reviewer_account"]
        name = row.get("reviewer_name", account)
        if not account:
            continue

        key = account
        if key not in reviewer_data:
            reviewer_data[key] = {
                "account": account,
                "name": name,
                "delivery_nos": set(),
                "wave_nos": set(),
                "total_qty_sum": 0,
                "min_review_time": None,
                "max_review_time": None,
            }

        stats = reviewer_data[key]
        if row["delivery_no"]:
            stats["delivery_nos"].add(row["delivery_no"])
        if row["wave_no"]:
            stats["wave_nos"].add(row["wave_no"])
        stats["total_qty_sum"] += row["total_qty"]

        rt = row["review_time"]
        if rt is not None:
            if stats["min_review_time"] is None or rt < stats["min_review_time"]:
                stats["min_review_time"] = rt
            if stats["max_review_time"] is None or rt > stats["max_review_time"]:
                stats["max_review_time"] = rt

    results = []
    for key, stats in reviewer_data.items():
        order_count = len(stats["delivery_nos"])
        wave_count = len(stats["wave_nos"])
        total_qty = stats["total_qty_sum"]

        min_rt = stats["min_review_time"]
        max_rt = stats["max_review_time"]

        work_hours = 0.0
        if min_rt is not None and max_rt is not None:
            diff_seconds = (max_rt - min_rt).total_seconds()
            work_hours = round2(diff_seconds / 3600.0)

        # Handle work_hours = 0 without division by zero
        orders_per_hour: float | str = 0.0
        qty_per_hour: float | str = 0.0
        if work_hours > 0:
            orders_per_hour = round2(order_count / work_hours)
            qty_per_hour = round2(total_qty / work_hours)
        else:
            orders_per_hour = ""
            qty_per_hour = ""

        anomaly_count = anomaly_count_by_reviewer.get(account, 0)

        results.append({
            "kpi_type": KPI_TYPE,
            "account": stats["account"],
            "name": stats["name"],
            "order_count": order_count,
            "total_qty": total_qty,
            "wave_count": wave_count,
            "min_review_time": format_datetime(min_rt),
            "max_review_time": format_datetime(max_rt),
            "work_hours": work_hours,
            "orders_per_hour": orders_per_hour,
            "qty_per_hour": qty_per_hour,
            "anomaly_count": anomaly_count,
            # Raw values for sorting
            "_total_qty_raw": total_qty,
            "_order_count_raw": order_count,
            "_wave_count_raw": wave_count,
        })

    # Sort by order count descending
    results.sort(key=lambda x: x["_order_count_raw"], reverse=True)
    return results


# ── 生成汇总 sheet ──────────────────────────────────────────
def build_summary_sheet(
    workbook: Any,
    stats: list[dict[str, Any]],
) -> None:
    """Generate 一单一件复核KPI汇总 sheet."""
    reset_sheet(workbook, SUMMARY_SHEET)
    ws = workbook.create_sheet(SUMMARY_SHEET)
    ws.append(SUMMARY_HEADERS)

    for s in stats:
        ws.append([
            s["kpi_type"],
            s["account"],
            s["name"],
            s["order_count"],
            s["total_qty"],
            s["wave_count"],
            s["min_review_time"],
            s["max_review_time"],
            s["work_hours"],
            s["orders_per_hour"],
            s["qty_per_hour"],
            s["anomaly_count"],
        ])

    style_sheet(ws)
    resize_columns(ws)


# ── 生成异常 sheet ──────────────────────────────────────────
def build_anomaly_sheet(
    workbook: Any,
    anomalies: list[dict[str, Any]],
) -> None:
    """Generate 一单一件复核异常 sheet."""
    reset_sheet(workbook, ANOMALY_SHEET)
    ws = workbook.create_sheet(ANOMALY_SHEET)
    ws.append(ANOMALY_HEADERS)

    for a in anomalies:
        ws.append([
            a["type"],
            a["reason"],
            a.get("delivery_no", ""),
            a.get("wave_no", ""),
            a.get("total_qty", ""),
            a.get("review_time", ""),
            a.get("source_row", ""),
            a.get("raw_data", ""),
        ])

    style_sheet(ws, header_fill=ANOMALY_FILL, header_font=ANOMALY_FONT)
    resize_columns(ws)


# ── 统计异常分布 ────────────────────────────────────────────
def count_anomalies_by_reviewer(
    anomalies: list[dict[str, Any]],
    qualified_rows: list[dict[str, Any]],
) -> dict[str, int]:
    """Count how many anomalies are associated with each reviewer's rows."""
    # For now, count rows that were moved from qualified to anomalies
    # (i.e., "查不到复核人" anomalies tied to specific waves)
    counts: dict[str, int] = {}
    # We track by wave_no, then map to known reviewers
    # This is approximate — exact tracking requires more metadata
    for a in anomalies:
        wno = a.get("wave_no", "")
        if wno and a["type"] == "查不到复核人":
            counts[wno] = counts.get(wno, 0) + 1
    return counts


# ── 主入口 ──────────────────────────────────────────────────
def clean_single_review_kpi(
    input_path: Path,
    output_path: Path,
    kpi_day: date,
    args: argparse.Namespace,
) -> None:
    """Main entry point for single-review KPI processing."""
    workbook = load_workbook(input_path)

    if MAIN_SHEET not in workbook.sheetnames:
        raise RuntimeError(f"Excel missing main sheet: {MAIN_SHEET}")

    # Step 1-3: Extract qualified rows + anomalies
    extraction = extract_qualified_rows(workbook, kpi_day)
    qualified_rows = extraction["qualified_rows"]
    anomalies = extraction["anomalies"]
    wave_set = extraction["wave_set"]

    kpi_start = extraction["kpi_start"]
    kpi_end = extraction["kpi_end"]
    print(f"\nKPI window (review_time): {kpi_start} ~ {kpi_end}")

    # Step 4-5: Resolve reviewers (if requested)
    if args.fetch_reviewer_names and wave_set:
        start_time = args.reviewer_start_time or kpi_start.strftime("%Y-%m-%d %H:%M:%S")
        end_time = args.reviewer_end_time or kpi_end.strftime("%Y-%m-%d %H:%M:%S")
        print(f"\nResolving reviewers: {start_time} ~ {end_time}")

        resolve_reviewers_for_rows(
            qualified_rows=qualified_rows,
            wave_set=wave_set,
            anomalies=anomalies,
            storage_state=args.storage_state,
            start_time=start_time,
            end_time=end_time,
            page_size=args.reviewer_page_size,
            sample_limit=args.reviewer_sample_limit,
            wave_limit=args.reviewer_wave_limit,
            max_workers=args.reviewer_max_workers,
        )

    # Step 6: Generate detail sheet
    build_detail_sheet(workbook, qualified_rows, kpi_day)

    # Step 7: Aggregate & build summary sheet
    anomaly_counts = count_anomalies_by_reviewer(anomalies, qualified_rows)
    stats = aggregate_reviewer_stats(qualified_rows, anomaly_counts)
    build_summary_sheet(workbook, stats)

    # Step 8: Generate anomaly sheet
    build_anomaly_sheet(workbook, anomalies)

    # Clean up: keep only relevant sheets
    keep_sheets = {MAIN_SHEET, DETAIL_SHEET, SUMMARY_SHEET, ANOMALY_SHEET}
    for sheet_name in list(workbook.sheetnames):
        if sheet_name not in keep_sheets:
            del workbook[sheet_name]

    # Save
    output_path.parent.mkdir(parents=True, exist_ok=True)
    workbook.save(output_path)

    # Print summary
    print(f"\n{'='*60}")
    print(f"KPI #2: 一单一件复核 KPI")
    print(f"KPI date: {kpi_day:%Y-%m-%d}")
    print(f"KPI window (review_time): {kpi_start} ~ {kpi_end}")
    print(f"Qualified rows: {len(qualified_rows)}")
    print(f"Anomalies: {len(anomalies)}")
    print(f"Reviewers: {len(stats)}")
    if stats:
        print(f"\nTop 5 reviewers by order count:")
        for i, s in enumerate(stats[:5], 1):
            eff_str = f"{s['orders_per_hour']}" if s['orders_per_hour'] != "" else "N/A"
            print(f"  {i}. {s['name'] or s['account']}: {s['order_count']} orders, "
                  f"{s['total_qty']} pcs, {s['wave_count']} waves, "
                  f"{eff_str} orders/hr, {s['work_hours']}h")
    print(f"\nOutput: {output_path.resolve()}")
    print(f"Sheets: {workbook.sheetnames}")
    print(f"{'='*60}")


# ── CLI ─────────────────────────────────────────────────────
def main() -> None:
    parser = argparse.ArgumentParser(description="一单一件扫码/复核 KPI 统计")
    parser.add_argument("input", help="Raw delivery export Excel path")
    parser.add_argument("--kpi-date", required=True, help="KPI date, YYYY-MM-DD")
    parser.add_argument("--output", default="", help="Output Excel path")
    parser.add_argument("--fetch-reviewer-names", action="store_true",
                        help="Fetch reviewer names from OMP API")
    parser.add_argument("--storage-state", default="",
                        help="Playwright storage_state JSON path")
    parser.add_argument("--reviewer-start-time", default="",
                        help="Override reviewer search start time")
    parser.add_argument("--reviewer-end-time", default="",
                        help="Override reviewer search end time")
    parser.add_argument("--reviewer-page-size", type=int, default=20)
    parser.add_argument("--reviewer-sample-limit", type=int, default=3)
    parser.add_argument("--reviewer-wave-limit", type=int, default=0,
                        help="0 means all")
    parser.add_argument("--reviewer-max-workers", type=int, default=4)
    args = parser.parse_args()

    input_path = Path(args.input).resolve()
    if args.output:
        output_path = Path(args.output).resolve()
    else:
        output_dir = input_path.parent
        output_path = output_dir / f"{input_path.stem}_single_review_kpi.xlsx"

    clean_single_review_kpi(input_path, output_path, parse_kpi_date(args.kpi_date), args)


if __name__ == "__main__":
    main()

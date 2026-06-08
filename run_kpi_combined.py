"""KPI 组合脚本 —— 一个 Excel 包含所有 KPI sheet

流程:
  1. 加载原始导出 Excel
  2. 运行出库波次 KPI     → 新增 sheet: 拣货时间窗口, 波次号去重统计
  3. 运行拣货人绩效 KPI   → 新增 sheet: 拣货人绩效汇总, 拣货人日报, 拣货人排名
  4. 运行出库时效 KPI     → 新增 sheet: 时效汇总, 按波次时效, 时效分布, SLA达成率
  5. 清理无关 sheet，保存一次

用法:
  python run_kpi_combined.py --kpi-date 2026-06-01 --storage-state storage_state.json --fetch-picker-names
  python run_kpi_combined.py --kpi-date 2026-06-01 --input delivery_20260601.xlsx --skip-export --fetch-picker-names
"""
from __future__ import annotations

import argparse
import os
import sys
from datetime import date, datetime
from pathlib import Path
from typing import Any

PROJECT_DIR = Path(__file__).resolve().parent
if str(PROJECT_DIR) not in sys.path:
    sys.path.insert(0, str(PROJECT_DIR))

from openpyxl import load_workbook


# ═══════════════════════════════════════════════════════════════
def main() -> None:
    parser = argparse.ArgumentParser(description="OMP 组合 KPI —— 单文件输出所有报表")
    parser.add_argument("--kpi-date", required=True, help="KPI date, YYYY-MM-DD")
    parser.add_argument("--input", default="", help="Skip export, use existing Excel file")
    parser.add_argument("--skip-export", action="store_true", help="Skip export step")
    parser.add_argument("--output", default="", help="Output Excel path")
    parser.add_argument("--name", default="", help="Fallback picker name")

    # 导出参数
    parser.add_argument("--storage-state", default="", help="Playwright storage_state JSON")
    parser.add_argument("--wh-code", default="US02")
    parser.add_argument("--status", default="100")
    parser.add_argument("--export-attempts", type=int, default=30)
    parser.add_argument("--export-interval", type=int, default=10)

    # 拣货人查询参数
    parser.add_argument("--fetch-picker-names", action="store_true")
    parser.add_argument("--picker-start-time", default="")
    parser.add_argument("--picker-end-time", default="")
    parser.add_argument("--picker-page-size", type=int, default=50)
    parser.add_argument("--picker-sample-limit", type=int, default=2)
    parser.add_argument("--picker-wave-limit", type=int, default=0)
    parser.add_argument("--picker-sleep", type=float, default=0.0)
    parser.add_argument("--picker-max-workers", type=int, default=4)
    parser.add_argument("--picker-max-pages", type=int, default=50)
    parser.add_argument("--picker-retry-rounds", type=int, default=3)
    parser.add_argument("--allow-missing-picker-names", action="store_true")

    # 跳过特定步骤
    parser.add_argument("--skip-delivery-kpi", action="store_true")
    parser.add_argument("--skip-picker-kpi", action="store_true")
    parser.add_argument("--skip-leadtime-kpi", action="store_true")
    parser.add_argument("--skip-single-review-kpi", action="store_true")

    # KPI 选择（逗号分隔: delivery,picker,leadtime,single_review）
    parser.add_argument("--kpis", default="",
                        help="Comma-separated KPI list: delivery,picker,leadtime,single_review")

    # 复核人查询参数（KPI #2: 一单一件复核）
    parser.add_argument("--fetch-reviewer-names", action="store_true",
                        help="Fetch reviewer names from OMP API for single-review KPI")
    parser.add_argument("--reviewer-start-time", default="")
    parser.add_argument("--reviewer-end-time", default="")
    parser.add_argument("--reviewer-page-size", type=int, default=20)
    parser.add_argument("--reviewer-sample-limit", type=int, default=3)
    parser.add_argument("--reviewer-wave-limit", type=int, default=0)
    parser.add_argument("--reviewer-max-workers", type=int, default=4)

    args = parser.parse_args()

    # 如果指定了 --kpis，则只运行指定的 KPI
    kpi_filter: set[str] | None = None
    if args.kpis:
        kpi_filter = {k.strip() for k in args.kpis.split(",") if k.strip()}
        print(f"KPI filter: {kpi_filter}")
    kpi_day = datetime.strptime(args.kpi_date, "%Y-%m-%d").date()

    # ── 步骤 1-2: 导出 ─────────────────────────────────────────
    if args.input:
        input_path = Path(args.input).resolve()
        if not input_path.exists():
            print(f"ERROR: Input file not found: {input_path}")
            sys.exit(1)
    elif args.skip_export:
        candidates = sorted(PROJECT_DIR.glob("output/delivery_*.xlsx"), reverse=True)
        if candidates:
            input_path = candidates[0]
        else:
            print("ERROR: No existing export found.")
            sys.exit(1)
    else:
        input_path = _do_export(args, kpi_day)
        if input_path is None:
            sys.exit(1)

    print(f"\nLoading: {input_path}")

    # ── 步骤 3: 输出路径 ───────────────────────────────────────
    if args.output:
        output_path = Path(args.output).resolve()
    else:
        output_dir = PROJECT_DIR / "output"
        output_dir.mkdir(parents=True, exist_ok=True)
        output_path = output_dir / f"delivery_{kpi_day:%Y%m%d}_kpi_combined.xlsx"

    # ═══════════════════════════════════════════════════════════
    # 加载一次 workbook，所有清洗往里面加 sheet
    # ═══════════════════════════════════════════════════════════
    wb = load_workbook(input_path)

    # 先删掉无关 sheet（只保留 出库单）
    _keep_only_main_sheet(wb)

    # 记录哪些 sheet 是新生成的（用于最后的清理）
    generated_sheets: list[str] = []

    # ── KPI #1: 出库波次 KPI ───────────────────────────────────
    run_delivery = (kpi_filter is None or "delivery" in kpi_filter) and not args.skip_delivery_kpi
    if run_delivery:
        print(f"\n{'='*60}")
        print("KPI #1: Delivery wave summary")
        print(f"{'='*60}")

        from clean_delivery_kpi import (
            build_filtered_sheet,
            build_summary_sheet,
            collect_wave_groups,
            picker_search_window,
            kpi_window,
            pick_time_window,
        )
        from omp_api import resolve_picker_names_parallel

        kept_rows, removed_rows = build_filtered_sheet(wb, kpi_day)

        picker_names: dict[str, str] = {}
        if args.fetch_picker_names:
            groups = collect_wave_groups(wb)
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
                max_workers=args.picker_max_workers,
                max_pages=args.picker_max_pages,
                retry_rounds=args.picker_retry_rounds,
                require_all=not args.allow_missing_picker_names,
            )

        wave_count = build_summary_sheet(wb, kpi_day, args.name, picker_names)
        generated_sheets.extend(["拣货时间窗口", "波次号去重统计"])

        start_at, end_at = kpi_window(kpi_day)
        pick_start, pick_end = pick_time_window(kpi_day)
        print(f"KPI window: {start_at} ~ {end_at}")
        print(f"Pick window: {pick_start} ~ {pick_end}")
        print(f"Kept: {kept_rows}, Removed: {removed_rows}, Waves: {wave_count}")
        if args.fetch_picker_names:
            found = sum(1 for v in picker_names.values() if v)
            print(f"Picker names: {found}/{len(picker_names)}")

    # ── KPI #2: 拣货人绩效 ─────────────────────────────────────
    run_picker = (kpi_filter is None or "picker" in kpi_filter) and not args.skip_picker_kpi
    if run_picker:
        print(f"\n{'='*60}")
        print("KPI #2: Picker performance")
        print(f"{'='*60}")

        from clean_picker_performance_kpi import (
            extract_rows_with_picker,
            aggregate_picker_stats,
            build_summary_sheet as build_picker_summary,
            build_ranking_sheet,
            build_daily_sheet,
            picker_search_window as pp_search_window,
        )
        from omp_api import resolve_picker_names_parallel

        # 收集波次号
        ws = wb["出库单"]
        from clean_picker_performance_kpi import find_header, WAVE_NO_CANDIDATES
        headers = [cell.value for cell in ws[1]]
        wave_idx = find_header(headers, WAVE_NO_CANDIDATES)
        wave_set: set[str] = set()
        for row in ws.iter_rows(min_row=2, values_only=True):
            wn = str(row[wave_idx] or "").strip()
            if wn:
                wave_set.add(wn)

        # 解析拣货人
        picker_names: dict[str, str] = {}
        if args.fetch_picker_names:
            default_start, default_end = pp_search_window(kpi_day)
            start_time = args.picker_start_time or default_start.strftime("%Y-%m-%d %H:%M:%S")
            end_time = args.picker_end_time or default_end.strftime("%Y-%m-%d %H:%M:%S")
            picker_names = resolve_picker_names_parallel(
                wave_nos=list(wave_set),
                storage_state=args.storage_state,
                start_time=start_time,
                end_time=end_time,
                page_size=args.picker_page_size,
                sample_limit=args.picker_sample_limit,
                wave_limit=args.picker_wave_limit,
                sleep_seconds=args.picker_sleep,
                max_workers=args.picker_max_workers,
                max_pages=args.picker_max_pages,
                retry_rounds=args.picker_retry_rounds,
                require_all=not args.allow_missing_picker_names,
            )

        rows = extract_rows_with_picker(wb, kpi_day, picker_names)
        stats = aggregate_picker_stats(rows, kpi_day)
        build_picker_summary(wb, stats)
        build_ranking_sheet(wb, stats, kpi_day)
        build_daily_sheet(wb, stats)
        generated_sheets.extend(["拣货人绩效汇总", "拣货人日报", "拣货人排名"])

        print(f"Rows processed: {len(rows)}, Pickers: {len(stats)}")
        if stats:
            print("Top 3:")
            for i, s in enumerate(stats[:3], 1):
                print(f"  {i}. {s['picker']}: {s['total_qty']} pcs, {s['efficiency_per_hour']} pcs/hr")

    # ── KPI #3: 出库时效 ───────────────────────────────────────
    run_leadtime = (kpi_filter is None or "leadtime" in kpi_filter) and not args.skip_leadtime_kpi
    if run_leadtime:
        print(f"\n{'='*60}")
        print("KPI #3: Delivery lead time")
        print(f"{'='*60}")

        from clean_delivery_leadtime_kpi import (
            extract_order_timeline,
            build_leadtime_summary as build_lt_summary,
            build_wave_leadtime,
            build_distribution,
            build_sla_sheet,
        )

        orders = extract_order_timeline(wb)
        summary = build_lt_summary(wb, orders, kpi_day)
        build_wave_leadtime(wb, orders)
        build_distribution(wb, orders)
        build_sla_sheet(wb, orders)
        generated_sheets.extend(["时效汇总", "按波次时效", "时效分布", "SLA达成率"])

        print(f"Orders: {summary['总订单数']}")
        print(f"Avg create→ship: {summary['平均下单→发货(小时)']}h")
        print(f"12h SLA: {summary['12h出库率']}%, 24h: {summary['24h出库率']}%, 48h: {summary['48h出库率']}%")

    # ── KPI #4: 一单一件复核 ───────────────────────────────────
    run_single_review = (kpi_filter is None or "single_review" in kpi_filter) and not args.skip_single_review_kpi
    if run_single_review:
        print(f"\n{'='*60}")
        print("KPI #4: 一单一件复核 (single-review)")
        print(f"{'='*60}")

        from clean_single_review_kpi import (
            extract_qualified_rows,
            resolve_reviewers_for_rows,
            build_detail_sheet as build_review_detail,
            build_summary_sheet as build_review_summary,
            build_anomaly_sheet as build_review_anomaly,
            aggregate_reviewer_stats,
            count_anomalies_by_reviewer,
        )
        from omp_api import resolve_reviewer_names_parallel
        from kpi_common import kpi_window as get_kpi_window

        # Extract qualified rows + anomalies
        extraction = extract_qualified_rows(wb, kpi_day)
        qualified_rows = extraction["qualified_rows"]
        anomalies = extraction["anomalies"]
        wave_set = extraction["wave_set"]

        kpi_start, kpi_end = extraction["kpi_start"], extraction["kpi_end"]
        print(f"KPI window (review_time): {kpi_start} ~ {kpi_end}")

        # Resolve reviewers
        if args.fetch_reviewer_names and wave_set:
            default_start, default_end = get_kpi_window(kpi_day)
            start_time = args.reviewer_start_time or default_start.strftime("%Y-%m-%d %H:%M:%S")
            end_time = args.reviewer_end_time or default_end.strftime("%Y-%m-%d %H:%M:%S")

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

        # Build sheets
        build_review_detail(wb, qualified_rows, kpi_day)
        anomaly_counts = count_anomalies_by_reviewer(anomalies, qualified_rows)
        stats = aggregate_reviewer_stats(qualified_rows, anomaly_counts)
        build_review_summary(wb, stats)
        build_review_anomaly(wb, anomalies)

        generated_sheets.extend(["一单一件复核明细", "一单一件复核KPI汇总", "一单一件复核异常"])

        print(f"Qualified rows: {len(qualified_rows)}, Reviewers: {len(stats)}, Anomalies: {len(anomalies)}")
        if stats:
            print("Top 3 reviewers:")
            for i, s in enumerate(stats[:3], 1):
                eff_str = f"{s['orders_per_hour']}" if s['orders_per_hour'] != "" else "N/A"
                print(f"  {i}. {s['name'] or s['account']}: {s['order_count']} orders, "
                      f"{s['total_qty']} pcs, {eff_str} orders/hr")

    # ── 清理 & 保存 ────────────────────────────────────────────
    # 删除不在保留名单中的 sheet
    keep_sheets = {"出库单", *generated_sheets}
    for name in list(wb.sheetnames):
        if name not in keep_sheets:
            del wb[name]

    output_path.parent.mkdir(parents=True, exist_ok=True)
    wb.save(output_path)

    print(f"\n{'='*60}")
    print(f"COMBINED KPI COMPLETE")
    print(f"KPI date: {kpi_day:%Y-%m-%d}")
    print(f"Sheets: {wb.sheetnames}")
    print(f"Output: {output_path.resolve()}")
    print(f"{'='*60}")


# ═══════════════════════════════════════════════════════════════
def _keep_only_main_sheet(wb: Any) -> None:
    """只保留「出库单」，删除其他 sheet"""
    main = "出库单"
    if main not in wb.sheetnames:
        # 找第一个 sheet 作为主表
        main = wb.sheetnames[0]
    for name in list(wb.sheetnames):
        if name != main:
            del wb[name]


def _do_export(args: argparse.Namespace, kpi_day: date) -> Path | None:
    """导出步骤"""
    from clean_delivery_kpi import kpi_window
    from export_delivery_once import (
        build_payload,
        create_export_task,
        download_when_ready,
        session_from_args,
    )

    start_at, end_at = kpi_window(kpi_day)
    start_time = start_at.strftime("%Y-%m-%d %H:%M:%S")
    end_time = end_at.strftime("%Y-%m-%d %H:%M:%S")

    print(f"\n{'='*60}")
    print("STEP 1: Export delivery orders")
    print(f"  Window: {start_time} ~ {end_time}")
    print(f"  WH: {args.wh_code}, Status: {args.status}")
    print(f"{'='*60}")

    export_args = argparse.Namespace(
        storage_state=args.storage_state,
        wh_code=args.wh_code,
        status=args.status or "",
    )
    session = session_from_args(export_args)
    payload = build_payload(start_time, end_time, args.wh_code or "", args.status or "")
    task_id = create_export_task(session, payload)
    print(f"  Export task: {task_id}")

    output_dir = PROJECT_DIR / "output"
    output_dir.mkdir(parents=True, exist_ok=True)
    output_path = output_dir / f"delivery_{kpi_day:%Y%m%d}.xlsx"
    downloaded = download_when_ready(session, task_id, output_path, args.export_attempts, args.export_interval)
    print(f"  Downloaded: {downloaded}")
    return downloaded


if __name__ == "__main__":
    main()

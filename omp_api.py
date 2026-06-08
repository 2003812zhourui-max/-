"""共享 OMP API 模块 —— 认证、导出、下载、拣货人查询"""
from __future__ import annotations

import json
import os
import time as time_module
from collections import Counter
from pathlib import Path
from typing import Any
from urllib.parse import urlencode

import requests

from track_key import track_key_for_text

API_ORIGIN = "https://omp.xlwms.com"


class PickerNamesMissingError(RuntimeError):
    def __init__(self, message: str, picker_names: dict[str, str], missing_waves: list[str]) -> None:
        super().__init__(message)
        self.picker_names = dict(picker_names)
        self.missing_waves = list(missing_waves)


def compact_json_text(value: Any) -> str:
    # NOTE: ensure_ascii=True is REQUIRED to match browser JSON.stringify behavior
    # for Track-Key signing. The browser's signer hashes the \uXXXX escaped form.
    return json.dumps(value, ensure_ascii=True, separators=(",", ":"))


def load_storage_state(path: str) -> dict[str, Any]:
    return json.loads(Path(path).read_text(encoding="utf-8"))


def local_storage_from_state(state: dict[str, Any], origin: str = API_ORIGIN) -> dict[str, str]:
    result: dict[str, str] = {}
    for origin_entry in state.get("origins", []):
        if origin_entry.get("origin") != origin:
            continue
        for entry in origin_entry.get("localStorage", []):
            result[str(entry.get("name"))] = str(entry.get("value"))
    return result


def create_omp_session(
    storage_state: str = "",
    *,
    referer: str = "",
) -> requests.Session:
    """创建带认证的 OMP requests.Session"""
    session = requests.Session()

    if storage_state:
        state = load_storage_state(storage_state)
        for cookie in state.get("cookies", []):
            session.cookies.set(
                cookie["name"],
                cookie["value"],
                domain=cookie.get("domain"),
                path=cookie.get("path", "/"),
            )
        local_storage = local_storage_from_state(state)
        token = local_storage.get("omp-token") or local_storage.get("wms-token") or ""
    else:
        token = ""

    env_token = os.environ.get("OMP_TOKEN", "").strip()
    token = env_token or token
    if token.lower().startswith("bearer "):
        token = token[7:].strip()
    if not token:
        raise RuntimeError("Set OMP_TOKEN or pass --storage-state before fetching picker names.")

    cookie = os.environ.get("OMP_COOKIE", "").strip()
    if cookie:
        session.headers["Cookie"] = cookie

    if not referer:
        referer = f"{API_ORIGIN}/globalOrder/parcel"

    session.headers.update({
        "Accept": "application/json, text/plain, */*",
        "Accept-Language": "zh-CN,zh;q=0.9,en;q=0.8",
        "Authorization": f"Bearer {token}",
        "Origin": API_ORIGIN,
        "Referer": referer,
        "User-Agent": (
            "Mozilla/5.0 (Windows NT 10.0; Win64; x64) "
            "AppleWebKit/537.36 (KHTML, like Gecko) Chrome/148.0.0.0 Safari/537.36"
        ),
        "lang": "zh",
        "version": "prod",
    })
    return session


def delivery_page_payload(
    wave_no: str,
    start_time: str,
    end_time: str,
    size: int,
    current: int = 1,
) -> dict[str, Any]:
    return {
        "appendixFlag": "",
        "categoryIdList": [],
        "countKind": "orderWeight",
        "current": current,
        "endTime": end_time,
        "expressFlag": "",
        "morePkgFlag": "",
        "noTypeNo": wave_no,
        "orderSourceList": [],
        "platformCode": 1,
        "relatedReturnOrder": "",
        "size": size,
        "startTime": start_time,
        "status": "",
        "storeName": "",
        "timeType": "createTime",
        "transitStatusList": [],
        "unitMark": 0,
        "waveNo": wave_no,
        "waveNoList": [wave_no],
        "whCode": "",
        "withVas": "",
    }


def fetch_delivery_records_by_wave(
    session: requests.Session,
    wave_no: str,
    start_time: str,
    end_time: str,
    page_size: int,
    max_pages: int = 50,
) -> list[dict[str, Any]]:
    """Fetch delivery records for one wave, paging through the result set."""
    all_records: list[dict[str, Any]] = []
    max_pages = max(1, max_pages)

    for current in range(1, max_pages + 1):
        payload = delivery_page_payload(wave_no, start_time, end_time, page_size, current=current)
        body = compact_json_text(payload)
        try:
            track_key = track_key_for_text(body)
        except Exception:
            track_key = os.environ.get("OMP_TRACK_KEY", "").strip()
        if not track_key:
            raise RuntimeError("Could not generate Track-Key for delivery page request.")

        response = session.post(
            f"{API_ORIGIN}/gateway/omp/order/delivery/page",
            data=body.encode("utf-8"),
            headers={
                "Content-Type": "application/json;charset=UTF-8",
                "Track-Key": track_key,
                "Referer": f"{API_ORIGIN}/globalOrder/parcel",
            },
            timeout=60,
        )
        response.raise_for_status()
        result = response.json()
        if result.get("code") != 200:
            raise RuntimeError(f"delivery page failed for {wave_no}: {result}")

        data = result.get("data") or {}
        records = data.get("records") or data.get("list") or []
        if not isinstance(records, list):
            records = []
        all_records.extend(records)

        pages = int(data.get("pages") or data.get("totalPage") or 0)
        total = int(data.get("total") or 0)
        if pages and current >= pages:
            break
        if total and len(all_records) >= total:
            break
        if len(records) < page_size:
            break

    return all_records

def fetch_pick_name_from_order(session: requests.Session, record: dict[str, Any]) -> str:
    """从订单日志中提取拣货人姓名"""
    delivery_no = str(record.get("deliveryNo") or "").strip()
    customer_code = str(record.get("customerCode") or "").strip()
    wh_code = str(record.get("whCode") or "").strip()
    source_no = str(record.get("sourceNo") or "").strip()
    if not delivery_no or not customer_code or not wh_code:
        return ""

    query = urlencode({
        "billType": "delivery_packet",
        "billNo": delivery_no,
        "customerCode": customer_code,
        "whCode": wh_code,
    })
    response = session.get(
        f"{API_ORIGIN}/gateway/omp/order/log/progress?{query}",
        headers={
            "Referer": f"{API_ORIGIN}/globalOrder/parcelDetail/{customer_code}/{wh_code}/{delivery_no}/{source_no}"
        },
        timeout=60,
    )
    response.raise_for_status()
    result = response.json()
    if result.get("code") != 200:
        return ""

    events = result.get("data") or []
    for event in events:
        if event.get("bizType") == "delivery_pick" or event.get("bizDesc") == "\u62e3\u8d27":
            return str(event.get("operateAccount") or event.get("operateName") or "").strip()
    return ""


# ═══════════════════════════════════════════════════════════════
#  Reviewer / operator resolution (KPI #2: 一单一件复核)
# ═══════════════════════════════════════════════════════════════

REVIEW_EVENT_BIZ_TYPES = [
    "delivery_review",
    "review",
    "check",
    "scan",
]

REVIEW_EVENT_KEYWORDS_CN = [
    "复核",
    "复合",       # voice-transcription error for 复核
    "扫码",
    "扫描",
]

REVIEW_EVENT_KEYWORDS_EN = [
    "review",
    "check",
    "scan",
]


def _match_review_event(event: dict[str, Any]) -> bool:
    """Check if an event from log/progress is a review/scan event.

    Priority:
      1. bizType exact match
      2. Chinese keyword match in known fields
      3. English keyword match in known fields
    """
    biz_type = str(event.get("bizType") or "").strip().lower()
    if biz_type in REVIEW_EVENT_BIZ_TYPES:
        return True

    search_fields = [
        "bizType",
        "bizName",
        "bizDesc",
        "operateType",
        "operationName",
        "content",
        "remark",
    ]

    # Chinese keyword match
    for field in search_fields:
        value = str(event.get(field) or "")
        for kw in REVIEW_EVENT_KEYWORDS_CN:
            if kw in value:
                return True

    # English keyword match
    for field in search_fields:
        value = str(event.get(field) or "").lower()
        for kw in REVIEW_EVENT_KEYWORDS_EN:
            if kw in value:
                return True

    return False


def fetch_review_name_from_order(
    session: requests.Session,
    record: dict[str, Any],
) -> dict[str, str]:
    """From order log/progress, extract reviewer (account + name).

    Returns a dict with 'account' and 'name' keys.
    Differs from fetch_pick_name_from_order: looks for review/scan events
    instead of delivery_pick events.
    """
    delivery_no = str(record.get("deliveryNo") or "").strip()
    customer_code = str(record.get("customerCode") or "").strip()
    wh_code = str(record.get("whCode") or "").strip()
    source_no = str(record.get("sourceNo") or "").strip()
    if not delivery_no or not customer_code or not wh_code:
        return {"account": "", "name": ""}

    query = urlencode({
        "billType": "delivery_packet",
        "billNo": delivery_no,
        "customerCode": customer_code,
        "whCode": wh_code,
    })
    response = session.get(
        f"{API_ORIGIN}/gateway/omp/order/log/progress?{query}",
        headers={
            "Referer": f"{API_ORIGIN}/globalOrder/parcelDetail/{customer_code}/{wh_code}/{delivery_no}/{source_no}"
        },
        timeout=60,
    )
    response.raise_for_status()
    result = response.json()
    if result.get("code") != 200:
        return {"account": "", "name": ""}

    events = result.get("data") or []
    for event in events:
        if _match_review_event(event):
            account = str(event.get("operateAccount") or "").strip()
            name = str(event.get("operateName") or "").strip()
            if account or name:
                return {"account": account, "name": name}

    return {"account": "", "name": ""}


def _resolve_one_wave_reviewer(
    wave_no: str,
    storage_state: str,
    start_time: str,
    end_time: str,
    page_size: int,
    sample_limit: int,
    max_retries: int = 3,
) -> dict[str, Any]:
    """Resolve reviewer for a single wave (concurrent-safe, with retry).

    Returns {"wave_no": str, "account": str, "name": str}.
    """
    import random as _random

    if not wave_no:
        return {"wave_no": wave_no, "account": "", "name": ""}

    session = create_omp_session(storage_state)
    for attempt in range(max_retries + 1):
        try:
            records = fetch_delivery_records_by_wave(
                session, wave_no, start_time, end_time, page_size,
            )
            accounts: list[str] = []
            names: list[str] = []
            for record in records:
                info = fetch_review_name_from_order(session, record)
                if info["account"]:
                    accounts.append(info["account"])
                    if info["name"]:
                        names.append(info["name"])
                    if len(accounts) >= sample_limit:
                        break

            if accounts:
                from collections import Counter
                account = Counter(accounts).most_common(1)[0][0]
                name = Counter([n for n in names if n]).most_common(1)[0][0] if names else account
                return {"wave_no": wave_no, "account": account, "name": name}
            return {"wave_no": wave_no, "account": "", "name": ""}
        except Exception as exc:
            msg = str(exc)
            if "Query in progress" in msg and attempt < max_retries:
                time_module.sleep(1.5 + _random.random() * 2)
                continue
            if attempt < max_retries:
                time_module.sleep(0.5)
    return {"wave_no": wave_no, "account": "", "name": ""}


def resolve_reviewer_names_parallel(
    wave_nos: list[str],
    storage_state: str,
    start_time: str,
    end_time: str,
    page_size: int = 20,
    sample_limit: int = 3,
    wave_limit: int = 0,
    max_workers: int = 4,
) -> dict[str, dict[str, str]]:
    """Batch resolve reviewer names by wave number (concurrent, with retry).

    Returns {wave_no: {"account": str, "name": str}}.
    """
    from concurrent.futures import ThreadPoolExecutor, as_completed

    target_wave_nos = wave_nos[:wave_limit] if wave_limit > 0 else wave_nos
    result: dict[str, dict[str, str]] = {}
    total = len(target_wave_nos)

    # First round: normal concurrency
    with ThreadPoolExecutor(max_workers=max_workers) as executor:
        futures = {}
        for i, wave_no in enumerate(target_wave_nos):
            if not wave_no:
                continue
            if i > 0:
                time_module.sleep(0.25)
            futures[executor.submit(
                _resolve_one_wave_reviewer,
                wave_no, storage_state,
                start_time, end_time, page_size, sample_limit,
            )] = wave_no

        done = 0
        for future in as_completed(futures):
            info = future.result()
            done += 1
            if info["account"]:
                result[info["wave_no"]] = {"account": info["account"], "name": info["name"]}
            label = info.get("account") or info.get("name") or "-"
            print(f"reviewer {done}/{total} {info['wave_no']}: {label}", flush=True)

    # Retry missed waves
    missed = [w for w in target_wave_nos if w and not result.get(w)]
    if missed:
        print(f"\nRetrying {len(missed)} missed waves for reviewer ...", flush=True)
        with ThreadPoolExecutor(max_workers=2) as executor:
            futures = {}
            for wave_no in missed:
                time_module.sleep(0.5)
                futures[executor.submit(
                    _resolve_one_wave_reviewer,
                    wave_no, storage_state,
                    start_time, end_time, page_size, sample_limit,
                    max_retries=6,
                )] = wave_no
            done = 0
            for future in as_completed(futures):
                info = future.result()
                done += 1
                if info["account"]:
                    result[info["wave_no"]] = {"account": info["account"], "name": info["name"]}
                label = info.get("account") or info.get("name") or "-"
                print(f"retry {done}/{len(missed)} {info['wave_no']}: {label}", flush=True)

    return result


# ═══════════════════════════════════════════════════════════════
#  Generalized operator resolution (unified picker + reviewer)
# ═══════════════════════════════════════════════════════════════

def resolve_operator_names_parallel(
    wave_nos: list[str],
    storage_state: str,
    start_time: str,
    end_time: str,
    operator_type: str = "reviewer",
    page_size: int = 20,
    sample_limit: int = 3,
    wave_limit: int = 0,
    max_workers: int = 4,
) -> dict[str, dict[str, str]]:
    """Generalized operator resolution — picker or reviewer.

    Args:
        operator_type: "picker" → uses existing picker resolution,
                       "reviewer" → uses new reviewer resolution.
    """
    if operator_type == "picker":
        # Use existing picker resolution, adapt return format
        raw = resolve_picker_names_parallel(
            wave_nos=wave_nos,
            storage_state=storage_state,
            start_time=start_time,
            end_time=end_time,
            page_size=page_size,
            sample_limit=sample_limit,
            wave_limit=wave_limit,
            max_workers=max_workers,
        )
        return {wn: {"account": name, "name": name} for wn, name in raw.items()}

    return resolve_reviewer_names_parallel(
        wave_nos=wave_nos,
        storage_state=storage_state,
        start_time=start_time,
        end_time=end_time,
        page_size=page_size,
        sample_limit=sample_limit,
        wave_limit=wave_limit,
        max_workers=max_workers,
    )


def _resolve_one_wave(
    wave_no: str,
    storage_state: str,
    start_time: str,
    end_time: str,
    page_size: int,
    sample_limit: int,
    max_retries: int = 3,
    max_pages: int = 50,
) -> tuple[str, str]:
    """Resolve the picker for one wave with retries and full-page scanning."""
    import random as _random

    if not wave_no:
        return (wave_no, "")

    for attempt in range(max_retries + 1):
        try:
            session = create_omp_session(storage_state)
            records = fetch_delivery_records_by_wave(
                session,
                wave_no,
                start_time,
                end_time,
                page_size,
                max_pages=max_pages,
            )
            names: list[str] = []
            for record in records:
                name = fetch_pick_name_from_order(session, record)
                if name:
                    names.append(name)
                    if len(names) >= sample_limit:
                        break
            picker = Counter(names).most_common(1)[0][0] if names else ""
            return (wave_no, picker)
        except Exception as exc:
            msg = str(exc)
            if attempt >= max_retries:
                break
            if "Query in progress" in msg:
                time_module.sleep(1.5 + _random.random() * 2)
            else:
                time_module.sleep(0.6 + _random.random())

    return (wave_no, "")

def _load_picker_cache(cache_path: str) -> dict[str, str]:
    if not cache_path:
        return {}
    path = Path(cache_path)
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


def _save_picker_cache(cache_path: str, values: dict[str, str]) -> None:
    if not cache_path or not values:
        return
    path = Path(cache_path)
    path.parent.mkdir(parents=True, exist_ok=True)
    current = _load_picker_cache(cache_path)
    current.update({wave_no: name for wave_no, name in values.items() if wave_no and name})
    tmp_path = path.with_name(f"{path.name}.{os.getpid()}.{int(time_module.time() * 1000)}.tmp")
    tmp_path.write_text(
        json.dumps(current, ensure_ascii=False, indent=2, sort_keys=True),
        encoding="utf-8",
    )
    tmp_path.replace(path)


def resolve_picker_names(
    wave_nos: list[str],
    storage_state: str,
    start_time: str,
    end_time: str,
    page_size: int = 20,
    sample_limit: int = 3,
    wave_limit: int = 0,
    sleep_seconds: float = 0.0,
    max_pages: int = 50,
    require_all: bool = True,
    cache_path: str = "",
) -> dict[str, str]:
    """Resolve picker names serially. Raises when require_all=True and any wave is missing."""
    target_wave_nos = list(dict.fromkeys(wave_nos[:wave_limit] if wave_limit > 0 else wave_nos))
    cache = _load_picker_cache(cache_path)
    result: dict[str, str] = {
        wave_no: cache[wave_no]
        for wave_no in target_wave_nos
        if wave_no and cache.get(wave_no)
    }
    if result:
        print(f"picker cache hit: {len(result)}/{len(target_wave_nos)}", flush=True)

    missing_targets = [wave_no for wave_no in target_wave_nos if wave_no and not result.get(wave_no)]
    for index, wave_no in enumerate(missing_targets, 1):
        if not wave_no:
            continue
        _, picker = _resolve_one_wave(
            wave_no,
            storage_state,
            start_time,
            end_time,
            page_size,
            sample_limit,
            max_retries=6,
            max_pages=max_pages,
        )
        if picker:
            result[wave_no] = picker
            _save_picker_cache(cache_path, {wave_no: picker})
        print(f"picker {index}/{len(missing_targets)} {wave_no}: {picker or '-'}", flush=True)
        if sleep_seconds > 0:
            time_module.sleep(sleep_seconds)

    missing = [wave_no for wave_no in target_wave_nos if wave_no and not result.get(wave_no)]
    if missing and require_all:
        raise PickerNamesMissingError(
            "Missing picker names for waves: " + ", ".join(missing),
            result,
            missing,
        )
    return result

def resolve_picker_names_parallel(
    wave_nos: list[str],
    storage_state: str,
    start_time: str,
    end_time: str,
    page_size: int = 20,
    sample_limit: int = 3,
    wave_limit: int = 0,
    max_workers: int = 4,
    sleep_seconds: float = 0.0,
    max_pages: int = 50,
    require_all: bool = True,
    retry_rounds: int = 5,
    cache_path: str = "",
) -> dict[str, str]:
    """Resolve picker names quickly, then retry missing waves until complete.

    First pass uses bounded concurrency. Missing waves are retried with lower
    concurrency and higher retry counts. When require_all=True, the function
    raises instead of returning a partial name map.
    """
    from concurrent.futures import ThreadPoolExecutor, as_completed

    target_wave_nos = list(dict.fromkeys(wave_nos[:wave_limit] if wave_limit > 0 else wave_nos))
    target_wave_nos = [wave_no for wave_no in target_wave_nos if wave_no]
    cache = _load_picker_cache(cache_path)
    result: dict[str, str] = {
        wave_no: cache[wave_no]
        for wave_no in target_wave_nos
        if cache.get(wave_no)
    }
    total = len(target_wave_nos)
    if result:
        print(f"picker cache hit: {len(result)}/{total}", flush=True)

    def run_batch(batch: list[str], workers: int, max_retries: int, label: str) -> None:
        if not batch:
            return
        with ThreadPoolExecutor(max_workers=max(1, workers)) as executor:
            futures = {}
            for index, wave_no in enumerate(batch):
                if index > 0:
                    time_module.sleep(sleep_seconds or 0.25)
                futures[executor.submit(
                    _resolve_one_wave,
                    wave_no,
                    storage_state,
                    start_time,
                    end_time,
                    page_size,
                    sample_limit,
                    max_retries=max_retries,
                    max_pages=max_pages,
                )] = wave_no

            done = 0
            for future in as_completed(futures):
                wave_no, picker = future.result()
                done += 1
                if picker:
                    result[wave_no] = picker
                    _save_picker_cache(cache_path, {wave_no: picker})
                print(f"{label} {done}/{len(batch)} {wave_no}: {picker or '-'}", flush=True)

    first_pass = [wave_no for wave_no in target_wave_nos if not result.get(wave_no)]
    run_batch(first_pass, max_workers, 3, "picker")

    for round_index in range(1, retry_rounds + 1):
        missed = [wave_no for wave_no in target_wave_nos if not result.get(wave_no)]
        if not missed:
            break
        workers = 2 if round_index < retry_rounds else 1
        max_retries = 5 + round_index * 2
        print(f"\nRetrying {len(missed)} missed picker waves, round {round_index}/{retry_rounds} ...", flush=True)
        run_batch(missed, workers, max_retries, f"retry{round_index}")

    missing = [wave_no for wave_no in target_wave_nos if not result.get(wave_no)]
    if missing and require_all:
        raise PickerNamesMissingError(
            "Missing picker names for waves after retries: " + ", ".join(missing),
            result,
            missing,
        )

    print(f"picker names resolved: {len(result)}/{total}", flush=True)
    return result

def create_export_task(
    session: requests.Session,
    payload: dict[str, Any],
) -> str:
    """创建 OMP 导出任务，返回 taskId"""
    body = compact_json_text(payload)
    track_key = os.environ.get("OMP_TRACK_KEY", "").strip() or track_key_for_text(body)
    response = session.post(
        f"{API_ORIGIN}/gateway/omp/order/delivery/export",
        data=body.encode("utf-8"),
        headers={
            "Content-Type": "application/json;charset=UTF-8",
            "Track-Key": track_key,
        },
        timeout=60,
    )
    if response.status_code >= 400:
        raise RuntimeError(f"create export HTTP {response.status_code}: {response.text[:500]}")
    result = response.json()
    if result.get("code") != 200 or not result.get("data"):
        raise RuntimeError(f"create export failed: {result}")
    return str(result["data"])


def download_when_ready(
    session: requests.Session,
    task_id: str,
    output_path: Path,
    attempts: int = 30,
    interval: int = 10,
) -> Path:
    """轮询下载导出任务结果"""
    url = f"{API_ORIGIN}/gateway/omp/system/taskCenter/task/export/download?taskId={task_id}"
    for attempt in range(1, attempts + 1):
        response = session.get(
            url,
            headers={"referer": f"{API_ORIGIN}/toolKit/taskCenter"},
            timeout=120,
        )
        response.raise_for_status()
        content_type = response.headers.get("content-type", "")
        content = response.content
        if content.startswith(b"PK") or "spreadsheetml.sheet" in content_type or "octet-stream" in content_type:
            output_path.write_bytes(content)
            return output_path

        if "application/json" in content_type:
            result = response.json()
            download_url = (result.get("data") or {}).get("downLoadUrl") or (result.get("data") or {}).get("downloadUrl")
            if download_url:
                file_response = session.get(download_url, timeout=120)
                file_response.raise_for_status()
                output_path.write_bytes(file_response.content)
                return output_path

        preview = response.text[:200].replace("\n", " ")
        print(f"download not ready ({attempt}/{attempts}): {preview}", flush=True)
        time_module.sleep(interval)
    raise TimeoutError(f"task {task_id} was not downloadable after {attempts} attempts")

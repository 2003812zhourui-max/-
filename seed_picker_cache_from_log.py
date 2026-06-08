from __future__ import annotations

import argparse
import json
import re
from pathlib import Path


PICKER_LINE_RE = re.compile(
    r"^(?:picker|retry\d+)\s+\d+/\d+\s+(?P<wave>\S+):\s+(?P<name>\S+)\s*$",
    re.IGNORECASE,
)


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


def parse_log(path: Path) -> dict[str, str]:
    result: dict[str, str] = {}
    for raw_line in path.read_text(encoding="utf-8", errors="ignore").splitlines():
        line = raw_line.strip()
        match = PICKER_LINE_RE.match(line)
        if not match:
            continue
        wave_no = match.group("wave").strip()
        picker_name = match.group("name").strip()
        if picker_name and picker_name != "-":
            result[wave_no] = picker_name
    return result


def main() -> None:
    parser = argparse.ArgumentParser(description="Seed picker cache from picker/retry console logs.")
    parser.add_argument("logs", nargs="+", help="Text files copied from command output")
    parser.add_argument("--cache", default="output/picker_names_cache.json", help="Picker-name JSON cache path")
    args = parser.parse_args()

    cache_path = Path(args.cache)
    cache = load_cache(cache_path)
    before = len(cache)

    for log_arg in args.logs:
        log_path = Path(log_arg)
        names = parse_log(log_path)
        cache.update(names)
        print(f"{log_path}: loaded {len(names)} names")

    cache_path.parent.mkdir(parents=True, exist_ok=True)
    cache_path.write_text(
        json.dumps(cache, ensure_ascii=False, indent=2, sort_keys=True),
        encoding="utf-8",
    )
    print(f"cache: {cache_path.resolve()}")
    print(f"cache names: {before} -> {len(cache)}")


if __name__ == "__main__":
    main()

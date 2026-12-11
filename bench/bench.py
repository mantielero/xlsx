#!/usr/bin/env python3
"""Prepare datasets and measure baseline XLSX readers and writers.

Example:

    ./bench/setup.sh
    python3 bench/bench.py prepare --levels 10k 100k
    python3 bench/bench.py run --levels 10k 100k
    python3 bench/bench.py run --levels 1m --datasets numbers
    python3 bench/bench.py report

Levels let the comparison grow from a small smoke test to the required
1,000,000 x 10 workload. Results are persisted after every command, so an
interrupted run keeps the measurements already taken.
"""

from __future__ import annotations

import argparse
import json
import platform
import subprocess
import sys
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parents[1]
BENCH = ROOT / "bench"
BUILD = BENCH / "build"
DATA = BENCH / "data"
OUTPUT = BUILD / "out"
RESULTS = BENCH / "RESULTS.md"
DATA_JSON = BENCH / "results.json"

LEVELS = {"10k": 10_000, "100k": 100_000, "1m": 1_000_000}
DEFAULT_LEVELS = ["10k", "100k"]
DATASETS = ("numbers", "strings", "dates")

READERS = {
    "xl": "read_xl",
    "xl_stream": "read_xl_stream",
    "calamine": "read_calamine",
    "xlsxio": "read_xlsxio",
    "OpenXLSX": "read_openxlsx",
    "opendocs": "read_opendocs",
}

WRITERS = {
    "xl": "write_xl",
    "rust_xlsxwriter": "write_rust_xlsxwriter",
    "libxlsxwriter": "write_libxlsxwriter",
    "xlsxio": "write_xlsxio",
    "OpenXLSX": "write_openxlsx",
    "opendocs": "write_opendocs",
}

# Optional: not built by setup.sh (needs external nimble deps); skipped when missing.
OPTIONAL = {"opendocs"}

VERSIONS = {
    "xl": "baseline fork, commit 3f4a3ee50eff48e03502a6d3a5dc335ff9ba00b6",
    "xl_stream": "streaming reader (openReader), same build as xl",
    "calamine": "0.38.0",
    "rust_xlsxwriter": "0.104.0",
    "libxlsxwriter": "1.2.5",
    "xlsxio": "0.2.37",
    "OpenXLSX": "0.5.1",
    "opendocs": "nimbase/opendocs (https://github.com/nimbase/opendocs)",
}


def require_binaries() -> None:
    missing = [
        name
        for name in list(READERS.values()) + list(WRITERS.values()) + ["generate"]
        if not (BUILD / name).is_file() and name not in {READERS.get(k) or WRITERS.get(k) for k in OPTIONAL}
    ]
    if missing:
        raise SystemExit(
            "missing benchmark binaries: "
            + ", ".join(missing)
            + "\nrun ./bench/setup.sh first"
        )


def prepare(levels: list[str]) -> None:
    require_binaries()
    DATA.mkdir(parents=True, exist_ok=True)
    for level in levels:
        subprocess.run(
            [
                str(BUILD / "generate"),
                str(DATA),
                level,
                str(LEVELS[level]),
            ],
            cwd=ROOT,
            check=True,
        )
        for dataset in DATASETS:
            path = DATA / f"{dataset}_{level}.xlsx"
            if not path.is_file():
                raise SystemExit(f"missing generated dataset: {path}")
            print(f"{path.relative_to(ROOT)}\t{path.stat().st_size} bytes")


def measure(command: list[str], timeout: float) -> dict[str, Any]:
    completed = subprocess.run(
        [
            sys.executable,
            str(BENCH / "time_one.py"),
            "--timeout",
            str(timeout),
            *command,
        ],
        cwd=ROOT,
        capture_output=True,
        text=True,
        check=True,
    )
    return json.loads(completed.stdout)


def checksum(stdout: str) -> str:
    for line in stdout.splitlines():
        if "count=" in line:
            return line.strip()
    return "n/a"


def run_command(
    name: str,
    kind: str,
    dataset: str,
    level: str,
    command: list[str],
    timeout: float,
    output_path: Path | None = None,
) -> dict[str, Any]:
    entry: dict[str, Any] = {
        "library": name,
        "operation": kind,
        "dataset": dataset,
        "level": level,
        "timeout_seconds": timeout,
    }
    if output_path is not None and output_path.exists():
        output_path.unlink()
    result = measure(command, timeout)
    entry.update(
        {
            "returncode": result["returncode"],
            "wall_seconds": round(result["wall_seconds"], 3),
            "peak_rss_mib": round(result["max_rss_kb"] / 1024.0, 1),
            "checksum": checksum(result["stdout"]),
            "stderr": result["stderr"].strip()[-2000:],
        }
    )
    if output_path is not None and output_path.exists():
        entry["output_bytes"] = output_path.stat().st_size
    print(
        f"{kind:6} {name:16} {dataset:7} {level:5} "
        f"{entry['wall_seconds']:8.3f}s {entry['peak_rss_mib']:8.1f}MiB "
        f"rc={entry['returncode']}",
        flush=True,
    )
    return entry


def ordered_entries(merged: dict[tuple[str, str, str, str], dict[str, Any]]) -> list[dict[str, Any]]:
    order = [
        (operation, name, dataset, level)
        for level in LEVELS
        for dataset in DATASETS
        for operation, names in (("read", READERS), ("write", WRITERS))
        for name in names
    ]
    return [merged[key] for key in order if key in merged]


def write_results(merged: dict[tuple[str, str, str, str], dict[str, Any]]) -> None:
    entries = ordered_entries(merged)
    DATA_JSON.write_text(
        json.dumps(
            {
                "generated_at": datetime.now(timezone.utc).isoformat(),
                "platform": platform.platform(),
                "levels": [level for level in LEVELS if any(e["level"] == level for e in entries)],
                "datasets": [
                    dataset
                    for dataset in DATASETS
                    if any(e["dataset"] == dataset for e in entries)
                ],
                "entries": entries,
            },
            indent=2,
            ensure_ascii=False,
        )
        + "\n",
        encoding="utf-8",
    )


def load_results() -> dict[tuple[str, str, str, str], dict[str, Any]]:
    if not DATA_JSON.is_file():
        return {}
    try:
        previous = json.loads(DATA_JSON.read_text(encoding="utf-8"))
        return {
            (item["operation"], item["library"], item["dataset"], item["level"]): item
            for item in previous.get("entries", [])
        }
    except (OSError, ValueError, AttributeError, KeyError):
        return {}


def run(
    levels: list[str],
    datasets: list[str],
    timeout: float,
    repeats: int,
    force: bool = False,
) -> None:
    require_binaries()
    merged = load_results()
    for level in levels:
        for dataset in datasets:
            path = DATA / f"{dataset}_{level}.xlsx"
            if not path.is_file():
                raise SystemExit(
                    f"missing dataset: {path}; run 'bench.py prepare --levels {level}'"
                )
            for name, binary in READERS.items():
                key = ("read", name, dataset, level)
                if key in merged and not force:
                    print(f"read   {name:16} {dataset:7} {level:5} cached", flush=True)
                    continue
                if not (BUILD / binary).is_file():
                    if name in OPTIONAL:
                        print(f"read   {name:16} {dataset:7} {level:5} skipped (missing binary)", flush=True)
                        continue
                    raise SystemExit(f"missing benchmark binary: {binary}\nrun ./bench/setup.sh first")
                samples = [
                    run_command(
                        name,
                        "read",
                        dataset,
                        level,
                        [str(BUILD / binary), str(path)],
                        timeout,
                    )
                    for _ in range(repeats)
                ]
                merged[key] = min(samples, key=lambda item: item["wall_seconds"])
                write_results(merged)

            OUTPUT.mkdir(parents=True, exist_ok=True)
            for name, binary in WRITERS.items():
                key = ("write", name, dataset, level)
                if key in merged and not force:
                    print(f"write  {name:16} {dataset:7} {level:5} cached", flush=True)
                    continue
                if not (BUILD / binary).is_file():
                    if name in OPTIONAL:
                        print(f"write  {name:16} {dataset:7} {level:5} skipped (missing binary)", flush=True)
                        continue
                    raise SystemExit(f"missing benchmark binary: {binary}\nrun ./bench/setup.sh first")
                out = OUTPUT / f"{name}_{dataset}_{level}.xlsx"
                samples = [
                    run_command(
                        name,
                        "write",
                        dataset,
                        level,
                        [str(BUILD / binary), dataset, str(out), str(LEVELS[level])],
                        timeout,
                        output_path=out,
                    )
                    for _ in range(repeats)
                ]
                merged[key] = min(samples, key=lambda item: item["wall_seconds"])
                write_results(merged)

    write_results(merged)
    print(f"wrote {DATA_JSON.relative_to(ROOT)}")


def human_mib(value: int) -> str:
    return f"{value / (1024 * 1024):.1f}"


def command_version(command: list[str]) -> str:
    try:
        return subprocess.run(
            command, capture_output=True, text=True, check=True
        ).stdout.splitlines()[0]
    except (OSError, subprocess.CalledProcessError, IndexError):
        return "unavailable"


def report() -> None:
    if not DATA_JSON.is_file():
        raise SystemExit("missing bench/results.json; run 'bench.py run'")
    data = json.loads(DATA_JSON.read_text(encoding="utf-8"))
    entries = data["entries"]
    lines: list[str] = [
        "# Baseline benchmarks (Phase 0, task 0.5)",
        "",
        "Measured on " + data["generated_at"] + ".",
        "",
        "```text",
        "platform: " + data["platform"],
        "cpu: "
        + command_version(
            ["bash", "-c", "grep -m1 'model name' /proc/cpuinfo | cut -d: -f2 | xargs"]
        ),
        "nim: " + command_version(["nim", "--version"]),
        "rustc: " + command_version(["rustc", "--version"]),
        "gcc: " + command_version(["gcc", "--version"]),
        "```",
        "",
        "Levels grow from 10,000 to 100,000 to 1,000,000 rows, always with 10",
        "columns. Datasets are generated by `rust_xlsxwriter` and stored in",
        "`bench/data/` (not committed). Each command runs in a fresh process;",
        "peak RSS is `ru_maxrss` for that one child. Times are wall-clock seconds",
        "and RSS is MiB. `results.json` keeps raw exit codes and stderr.",
        "",
        "| Library | Version / pin |",
        "| --- | --- |",
    ]
    for name, version in VERSIONS.items():
        lines.append(f"| {name} | {version} |")

    for operation, title in (("read", "Readers"), ("write", "Writers")):
        selected = [item for item in entries if item["operation"] == operation]
        lines.extend(
            [
                "",
                f"## {title}",
                "",
                "| Level | Library | Dataset | Time (s) | Peak RSS (MiB) | Output (MiB) | Checksum |",
                "| --- | --- | --- | ---: | ---: | ---: | --- |",
            ]
        )
        for item in selected:
            output = human_mib(item["output_bytes"]) if "output_bytes" in item else "-"
            note = "" if item["returncode"] == 0 else f" (rc={item['returncode']})"
            lines.append(
                f"| {item['level']} | {item['library']} | {item['dataset']} | "
                f"{item['wall_seconds']:.3f} | {item['peak_rss_mib']:.1f} | "
                f"{output} | `{item['checksum']}`{note} |"
            )

    lines.extend(
        [
            "",
            "## Interpretation",
            "",
            "- The reader checksums are not expected to be identical: each library",
            "  exposes different value types (dates, errors, strings). They confirm",
            "  that all cells were visited.",
            "- The writer output sizes differ because each library chooses its own",
            "  shared-string table, XML formatting and compression level.",
            "- A negative return code means the process was killed by a signal.",
            "  `xl` is expected to hit the memory limit at the 1M level: it",
            "  materialises the whole workbook on write and read. Streaming is the",
            "  goal of Phases 2 and 3.",
            "- Return code 124 marks a timeout. OpenXLSX string writing is slow",
            "  enough to hit the limit at 100k rows.",
            "- The 1M level currently covers the numeric dataset only; strings and",
            "  dates are measured at 10k and 100k. See `docs/DECISIONS.md`.",
            "- Benchmarks are reproducible with `./bench/setup.sh`,",
            "  `python3 bench/bench.py prepare`, `python3 bench/bench.py run` and",
            "  `python3 bench/bench.py report`.",
            "",
        ]
    )
    RESULTS.write_text("\n".join(lines), encoding="utf-8")
    print(f"wrote {RESULTS.relative_to(ROOT)}")


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    sub = parser.add_subparsers(dest="command", required=True)

    prepare_parser = sub.add_parser("prepare", help="generate benchmark datasets")
    prepare_parser.add_argument(
        "--levels", nargs="+", choices=LEVELS, default=DEFAULT_LEVELS
    )

    run_parser = sub.add_parser("run", help="run benchmarks and write results.json")
    run_parser.add_argument("--levels", nargs="+", choices=LEVELS, default=DEFAULT_LEVELS)
    run_parser.add_argument(
        "--datasets", nargs="+", choices=DATASETS, default=list(DATASETS)
    )
    run_parser.add_argument("--timeout", type=float, default=3600.0)
    run_parser.add_argument("--repeats", type=int, default=1)
    run_parser.add_argument(
        "--force", action="store_true", help="repeat measurements already cached"
    )

    sub.add_parser("report", help="render bench/RESULTS.md from results.json")

    args = parser.parse_args()
    if args.command == "prepare":
        prepare(args.levels)
    elif args.command == "run":
        run(args.levels, args.datasets, args.timeout, args.repeats, args.force)
    elif args.command == "report":
        report()
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

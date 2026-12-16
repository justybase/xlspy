"""Performance gate for the streaming, model, edit and CLI paths.

    python benchmarks/bench_gate.py [--rows 100000] [--cols 5] [--repeat 3]

Runs ``bench_io.py`` twice on the same machine, once with the native
accelerator and once with ``XLSPY_ACCEL=python``, and checks:

* the native extension is loaded and every required native entry point is
  active (a silently missing function is a failure, not a fallback);
* each native case is no slower than its pure-Python counterpart
  (``--max-ratio``, 10% by default);
* native and fallback cases stay below absolute time and memory ceilings, and
  fallback-rate cases keep their ElementTree share under ``--max-fallback-pct``;
* each backend stays within its own budget relative to a saved baseline
  (``--baseline``), with separate slowdown limits for native and pure Python.

Baselines are per runner class. Write one with ``--write-baseline`` on a
representative machine (for example in a nightly workflow) and pass the same
file on later runs; the runner, Python version, row/column shape and repeat
count are recorded and must match.

``--cases`` uses exact ``bench_io.py`` case names; the default covers writing,
reading, loading, saving loaded workbooks, updater replacement, DataFrame
export and pivot editing in both formats.
"""

from __future__ import annotations

import argparse
import json
import os
import platform
import subprocess
import sys
import tempfile

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
BENCH = os.path.join(ROOT, "benchmarks", "bench_io.py")

DEFAULT_CASES = [
    "write_xlsb",
    "write_xlsx",
    "write_xlsb_inline",
    "write_xlsx_autofit",
    "read_xlsb",
    "read_xlsx",
    "load_xlsb",
    "load_xlsx",
    "save_loaded_xlsx_styled",
    "save_loaded_xlsb_styled",
    "update_xlsx",
    "update_xlsb",
    "dataframe_xlsx",
    "pivot_edit_xlsx",
]

# Core native entry points every accelerated installation must provide. If one
# disappears, the relative native/pure ratio alone might still pass on a case
# whose bottleneck is elsewhere, hiding a silent fallback.
REQUIRED_NATIVE = (
    "encode_xlsb_row",
    "encode_xlsb_row_inline",
    "read_xlsb_worksheet",
    "read_xlsx_worksheet",
    "encode_xlsx_row",
    "read_xlsx_shared_strings",
    "xlsb_load_cells",
    "xlsx_edit_scan",
    "convert_frame_row",
    "encode_update_xlsx_row",
    "encode_update_xlsb_row",
)


def run_benchmark(args: argparse.Namespace, accel: str | None, out: str) -> dict:
    env = dict(os.environ)
    env.pop("XLSPY_ACCEL", None)
    if accel is not None:
        env["XLSPY_ACCEL"] = accel
    completed = subprocess.run(
        [
            sys.executable,
            BENCH,
            "--rows",
            str(args.rows),
            "--cols",
            str(args.cols),
            "--repeat",
            str(args.repeat),
            "--only",
            ",".join(args.cases),
            "--exact",
            "--out",
            out,
        ],
        capture_output=True,
        text=True,
        env=env,
    )
    if completed.returncode:
        sys.stderr.write(completed.stdout)
        sys.stderr.write(completed.stderr)
        raise SystemExit(f"bench_io.py failed with XLSPY_ACCEL={accel or 'native'}")
    with open(out, encoding="utf-8") as handle:
        return json.load(handle)


def runner_label() -> str:
    """Stable name for the machine class a baseline belongs to."""
    return os.environ.get("XLSPY_BENCH_RUNNER", f"{platform.system()}-{platform.machine()}")


def _case_entry(result: dict) -> dict:
    keep = ("seconds", "peak_rss_delta_mb", "size_mb", "fallback_pct")
    return {key: result[key] for key in keep if key in result}


def make_baseline_document(args: argparse.Namespace, native: dict, pure: dict) -> dict:
    return {
        "runner": runner_label(),
        "python": sys.version.split()[0],
        "platform": platform.platform(),
        "rows": args.rows,
        "cols": args.cols,
        "repeat": args.repeat,
        "native": {case: _case_entry(native["results"].get(case, {})) for case in args.cases},
        "pure": {case: _case_entry(pure["results"].get(case, {})) for case in args.cases},
    }


def load_baseline(path: str) -> dict:
    with open(path, encoding="utf-8") as handle:
        document = json.load(handle)
    if "native" not in document or "pure" not in document:
        raise SystemExit(f"{path} is not a bench_gate baseline (write one with --write-baseline)")
    return document


def _check_entry(
    case: str,
    result: dict,
    *,
    label: str,
    baseline: dict | None,
    max_seconds: float,
    max_slowdown: float,
    max_memory_mb: float | None,
    max_memory_slowdown: float,
) -> list[str]:
    problems: list[str] = []
    if "seconds" not in result:
        detail = result.get("error") or "missing timing"
        return [f"{case} ({label}): {detail}"]
    seconds = result["seconds"]
    if seconds > max_seconds:
        problems.append(f"{case} ({label}): {seconds:.3f}s over the {max_seconds:.0f}s ceiling")
    memory = result.get("peak_rss_delta_mb")
    if max_memory_mb is not None and memory is not None and memory > max_memory_mb:
        problems.append(f"{case} ({label}): {memory:.1f} MiB over the {max_memory_mb:.0f} MiB ceiling")
    before = (baseline or {}).get(case, {})
    if baseline is not None and before:
        if "seconds" in before and before["seconds"] > 0:
            slowdown = seconds / before["seconds"]
            if slowdown > max_slowdown:
                problems.append(f"{case} ({label}): {slowdown:.2f}x slower than baseline (limit {max_slowdown:.2f}x)")
        if (
            "peak_rss_delta_mb" in before
            and before["peak_rss_delta_mb"] >= 1.0
            and memory is not None
            and memory / before["peak_rss_delta_mb"] > max_memory_slowdown
        ):
            ratio = memory / before["peak_rss_delta_mb"]
            problems.append(f"{case} ({label}): memory {ratio:.2f}x baseline (limit {max_memory_slowdown:.2f}x)")
    return problems


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--rows", type=int, default=100_000)
    parser.add_argument("--cols", type=int, default=5)
    parser.add_argument("--repeat", type=int, default=3)
    parser.add_argument(
        "--cases",
        default=",".join(DEFAULT_CASES),
        help="comma-separated exact bench_io.py case names (default: the gate suite)",
    )
    parser.add_argument("--max-ratio", type=float, default=1.10, help="largest allowed native/pure ratio")
    parser.add_argument("--max-seconds", type=float, default=60.0, help="absolute ceiling for a native case")
    parser.add_argument("--max-pure-seconds", type=float, default=180.0, help="absolute ceiling for a pure-Python case")
    parser.add_argument("--max-rss-mb", type=float, default=2048.0, help="absolute peak RSS ceiling per child")
    parser.add_argument("--max-fallback-pct", type=float, default=5.0, help="largest allowed native fallback share")
    parser.add_argument("--baseline", help="baseline JSON written by --write-baseline")
    parser.add_argument("--write-baseline", help="write the measured gate JSON to this path")
    parser.add_argument("--max-slowdown", type=float, default=1.10, help="native slowdown limit vs baseline")
    parser.add_argument("--max-pure-slowdown", type=float, default=1.15, help="pure-Python slowdown limit vs baseline")
    parser.add_argument("--max-memory-slowdown", type=float, default=1.50, help="memory ratio limit vs baseline")
    args = parser.parse_args()
    args.cases = [case.strip() for case in args.cases.split(",") if case.strip()]
    if not args.cases:
        parser.error("--cases must name at least one case")

    with tempfile.TemporaryDirectory(prefix="xlspy-bench-gate-") as directory:
        native = run_benchmark(args, None, os.path.join(directory, "native.json"))
        pure = run_benchmark(args, "python", os.path.join(directory, "python.json"))

    failures: list[str] = []
    if not native["accel"]["have_native"]:
        failures.append("the native extension was not loaded in the native run")
    backends = native["accel"].get("backends", {})
    missing_native = [name for name in REQUIRED_NATIVE if backends.get(name) != "rust"]
    if missing_native:
        failures.append(f"native entry points missing from the backend: {missing_native}")
    wrong_backends = sorted(name for name, backend in backends.items() if backend != "rust")
    if wrong_backends:
        failures.append(f"native entries not provided by rust: {wrong_backends}")
    if pure["accel"]["have_native"] or pure["accel"].get("backends"):
        failures.append("XLSPY_ACCEL=python still loaded or registered the native extension")

    baseline_doc = load_baseline(args.baseline) if args.baseline else None
    if baseline_doc is not None:
        shape = (args.rows, args.cols, args.repeat)
        recorded = (baseline_doc.get("rows"), baseline_doc.get("cols"), baseline_doc.get("repeat"))
        if recorded != shape:
            failures.append(
                f"baseline shape rows/cols/repeat={recorded} does not match this run {shape}; "
                "use a baseline recorded with the same arguments"
            )
    native_baseline = baseline_doc["native"] if baseline_doc else None
    pure_baseline = baseline_doc["pure"] if baseline_doc else None

    print(f"{'case':29} {'native':>9} {'python':>9} {'ratio':>7} {'mem N':>8} {'mem P':>8}  result")
    for case in args.cases:
        native_case = native["results"].get(case, {})
        pure_case = pure["results"].get(case, {})
        problems: list[str] = []
        if "seconds" not in native_case:
            problems.append(f"{case} (native): {native_case.get('error') or 'missing timing'}")
        if "seconds" not in pure_case:
            problems.append(f"{case} (python): {pure_case.get('error') or 'missing timing'}")
        if problems:
            failures.extend(problems)
            print(f"{case:29} {'-':>9} {'-':>9} {'-':>7} {'-':>8} {'-':>8}  FAILED: {problems[0]}")
            continue
        seconds, pure_seconds = native_case["seconds"], pure_case["seconds"]
        ratio = seconds / pure_seconds if pure_seconds else float("inf")
        if ratio > args.max_ratio:
            problems.append(f"{case}: native is {ratio:.2f}x the fallback (limit {args.max_ratio:.2f}x)")
        fallback = native_case.get("fallback_pct")
        if fallback is not None and fallback > args.max_fallback_pct:
            problems.append(f"{case}: native fallback share {fallback:.1f}% over {args.max_fallback_pct:.1f}%")
        problems.extend(
            _check_entry(
                case,
                native_case,
                label="native",
                baseline=native_baseline,
                max_seconds=args.max_seconds,
                max_slowdown=args.max_slowdown,
                max_memory_mb=args.max_rss_mb,
                max_memory_slowdown=args.max_memory_slowdown,
            )
        )
        problems.extend(
            _check_entry(
                case,
                pure_case,
                label="python",
                baseline=pure_baseline,
                max_seconds=args.max_pure_seconds,
                max_slowdown=args.max_pure_slowdown,
                max_memory_mb=args.max_rss_mb,
                max_memory_slowdown=args.max_memory_slowdown,
            )
        )
        failures.extend(problems)
        memory_native = native_case.get("peak_rss_delta_mb", 0.0)
        memory_pure = pure_case.get("peak_rss_delta_mb", 0.0)
        result = "ok" if not problems else "FAILED: " + "; ".join(problems)
        print(
            f"{case:29} {seconds:9.3f} {pure_seconds:9.3f} {ratio:6.2f}x "
            f"{memory_native:8.1f} {memory_pure:8.1f}  {result}"
        )

    if args.write_baseline:
        document = make_baseline_document(args, native, pure)
        os.makedirs(os.path.dirname(os.path.abspath(args.write_baseline)), exist_ok=True)
        with open(args.write_baseline, "w", encoding="utf-8") as handle:
            json.dump(document, handle, indent=2)
        print(f"\nwrote baseline {args.write_baseline} ({document['runner']}, Python {document['python']})")

    if failures:
        print("\nperformance gate failed:", file=sys.stderr)
        for failure in failures:
            print(f"  - {failure}", file=sys.stderr)
        return 1
    print("\nperformance gate passed")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

"""Pandas integration benchmark: writers, engines and ``read_dataframe``.

Compares the xlspy DataFrame helpers and pandas engines with the standard
pandas Excel writers/readers on one mixed DataFrame:

* writers: ``to_xlsx``/``to_xlsb``, ``DataFrame.to_excel`` with
  ``engine="xlspy"``, ``engine="openpyxl"`` and ``engine="xlsxwriter"``;
* readers: ``read_dataframe``, ``pd.read_excel(..., engine="xlspy")`` and
  ``pd.read_excel(..., engine="openpyxl")``.

Usage (from the repository root):
    python benchmarks/bench_pandas.py [--rows 50000] [--cols 20] [--repeat 3]
        [--out benchmarks/results-pandas.json]

Times are medians of ``--repeat`` runs; the interquartile range shows the noise.
Each write case overwrites its output; read cases share xlspy-written inputs.
"""

from __future__ import annotations

import argparse
import datetime
import gc
import importlib.util
import json
import os
import platform
import statistics
import sys
import tempfile
import time

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(ROOT, "src"))


def make_frame(count: int, cols: int):
    """A mixed-type DataFrame like the one used by ``bench_io.py``."""
    import pandas as pd

    base = datetime.date(2023, 1, 1)
    header = [f"Header_{j}" for j in range(cols)]
    data = []
    for i in range(1, count):
        row = []
        for j in range(cols):
            kind = j % 5
            if kind == 0:
                row.append(f"String_{i % 5000}_{j}")
            elif kind == 1:
                row.append(i * j)
            elif kind == 2:
                row.append(i / (j + 1))
            elif kind == 3:
                row.append(base + datetime.timedelta(days=i % 3000))
            else:
                row.append((i + j) % 2 == 0)
        data.append(row)
    return pd.DataFrame(data, columns=header)


def writer_cases(frame):
    """Yield ``(label, callable(path))`` writer cases available here."""
    import xlspy

    xlspy.register_pandas()
    yield "xlspy to_xlsx (XLSX)", lambda path: xlspy.to_xlsx(frame, path)
    yield "xlspy to_xlsb (XLSB)", lambda path: xlspy.to_xlsb(frame, path)
    yield "pandas engine xlspy (XLSX)", lambda path: frame.to_excel(path, engine="xlspy", index=False)
    yield "pandas engine xlspy (XLSB)", lambda path: frame.to_excel(path, engine="xlspy", index=False)
    if importlib.util.find_spec("openpyxl") is not None:
        yield "pandas engine openpyxl (XLSX)", lambda path: frame.to_excel(path, engine="openpyxl", index=False)
    if importlib.util.find_spec("xlsxwriter") is not None:
        yield "pandas engine xlsxwriter (XLSX)", lambda path: frame.to_excel(path, engine="xlsxwriter", index=False)


def reader_cases(xlsx_path, xlsb_path):
    """Yield ``(label, callable())`` reader cases for the two input workbooks."""
    import pandas as pd

    import xlspy

    xlspy.register_pandas()
    yield "read_dataframe (XLSX)", lambda: xlspy.read_dataframe(xlsx_path)
    yield "read_dataframe (XLSB)", lambda: xlspy.read_dataframe(xlsb_path)
    yield "pd.read_excel engine=xlspy (XLSX)", lambda: pd.read_excel(xlsx_path, engine="xlspy")
    yield "pd.read_excel engine=xlspy (XLSB)", lambda: pd.read_excel(xlsb_path, engine="xlspy")
    if importlib.util.find_spec("openpyxl") is not None:
        yield "pd.read_excel engine=openpyxl (XLSX)", lambda: pd.read_excel(xlsx_path, engine="openpyxl")


def _timed(func, repeat: int):
    durations = []
    result = None
    for _ in range(repeat):
        gc.collect()
        start = time.perf_counter()
        result = func()
        durations.append(time.perf_counter() - start)
    ordered = sorted(durations)
    median = statistics.median(ordered)
    q1 = ordered[len(ordered) // 4]
    q3 = ordered[(3 * len(ordered)) // 4]
    return {"seconds": median, "iqr": q3 - q1, "runs": ordered}, result


def run(rows: int, cols: int, repeat: int):
    import pandas as pd

    import xlspy

    frame = make_frame(rows, cols)
    expected_shape = frame.shape
    results = {}

    with tempfile.TemporaryDirectory(prefix="xlspy-bench-pandas-") as directory:
        for index, (label, writer) in enumerate(writer_cases(frame)):
            suffix = ".xlsb" if "XLSB" in label else ".xlsx"
            path = os.path.join(directory, f"write-{index}{suffix}")
            timing, _ = _timed(lambda writer=writer, path=path: writer(path), repeat)
            results[label] = timing

        xlsx_path = os.path.join(directory, "input.xlsx")
        xlsb_path = os.path.join(directory, "input.xlsb")
        xlspy.to_xlsx(frame, xlsx_path)
        xlspy.to_xlsb(frame, xlsb_path)
        for label, reader in reader_cases(xlsx_path, xlsb_path):
            timing, result = _timed(reader, repeat)
            if tuple(result.shape) != tuple(expected_shape):
                raise SystemExit(f"{label}: read shape {result.shape}, expected {expected_shape}")
            results[label] = timing

    return {
        "rows": rows,
        "cols": cols,
        "repeat": repeat,
        "platform": platform.platform(),
        "python": sys.version.split()[0],
        "pandas": pd.__version__,
        "xlspy": xlspy.__version__,
        "results": results,
    }


def main() -> int:
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("--rows", type=int, default=50_000)
    parser.add_argument("--cols", type=int, default=20)
    parser.add_argument("--repeat", type=int, default=3)
    parser.add_argument("--out", help="write the JSON result document to this path")
    args = parser.parse_args()

    document = run(args.rows, args.cols, args.repeat)
    if args.out:
        with open(args.out, "w", encoding="utf-8") as handle:
            json.dump(document, handle, indent=2)
            handle.write("\n")
    print(f"{'case':42} {'seconds':>9} {'iqr':>8}")
    for label, timing in document["results"].items():
        print(f"{label:42} {timing['seconds']:9.3f} {timing['iqr']:8.3f}")
    return 0


if __name__ == "__main__":
    raise SystemExit(main())

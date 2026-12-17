"""Read/write benchmark for XLSX and XLSB, with JSON output.

Cases: streaming write, streaming read (``ExcelReader``), full-model
``load_workbook`` (plain and styled), peak RSS delta, XLSX reader and model
fallback rates (plain file and a file whose cells need XML decoding), a write
of Formula and Hyperlink cells, and a zlib-level sweep for XLSX writing.

Usage (from the repository root):
    py -3.14 benchmarks/bench_io.py [--rows 50000] [--cols 20] [--repeat 7]
        [--only read_xlsx,load_xlsx] [--out benchmarks/results.json]
        [--compare baseline.json --max-slowdown 1.5]

Each case runs in a fresh subprocess so peak memory and import state are isolated.
Timed cases report the median of ``--repeat`` runs and the interquartile range
(IQR) of those runs, so the noise of a run is visible next to its result.
"""

from __future__ import annotations

import argparse
import datetime
import json
import os
import platform
import statistics
import subprocess
import sys
import tempfile
import time
import zipfile

ROOT = os.path.abspath(os.path.join(os.path.dirname(__file__), ".."))
sys.path.insert(0, os.path.join(ROOT, "src"))

CASES = [
    "write_xlsx",
    "write_xlsb",
    "write_xlsx_inline",
    "write_xlsb_inline",
    "write_xlsx_autofit",
    "write_xlsb_autofit",
    "read_xlsx",
    "read_xlsb",
    "load_xlsx",
    "load_xlsb",
    "load_xlsx_styled",
    "load_xlsb_styled",
    "save_loaded_xlsx_styled",
    "save_loaded_xlsb_styled",
    "write_model_xlsx",
    "write_model_xlsb",
    "write_formula_hyperlink_xlsx",
    "update_xlsx",
    "update_xlsb",
    "dataframe_xlsx",
    "dataframe_xlsb",
    "pivot_edit_xlsx",
    "pivot_write_xlsx",
    "cli_extract_xlsx",
    "cli_convert_xlsx",
    "read_xlsx_entities",
    "load_xlsx_entities",
    "xlsx_fallback_rate",
    "xlsx_fallback_rate_model",
    "xlsx_entities_fallback_rate",
    "xlsx_entities_fallback_rate_model",
]
_DEFAULT = object()

MAIN_NS = "http://schemas.openxmlformats.org/spreadsheetml/2006/main"
SHEET_PART = "xl/worksheets/sheet1.xml"


def rows(count, cols):
    base = datetime.date(2023, 1, 1)
    yield [f"Header_{j}" for j in range(cols)]
    for i in range(1, count):
        out = []
        for j in range(cols):
            kind = j % 5
            if kind == 0:
                out.append(f"String_{i % 5000}_{j}")  # repeated strings -> shared table
            elif kind == 1:
                out.append(i * j)
            elif kind == 2:
                out.append(i / (j + 1))
            elif kind == 3:
                out.append(base + datetime.timedelta(days=i % 3000))
            else:
                out.append((i + j) % 2 == 0)
        yield out


def formula_hyperlink_rows(count, cols):
    """Every fourth cell is a Formula, every fourth a Hyperlink; the rest are numbers and text."""
    from xlspy import Formula, Hyperlink

    yield [f"Header_{j}" for j in range(cols)]
    for i in range(1, count):
        out = []
        for j in range(cols):
            kind = j % 4
            if kind == 0:
                out.append(Formula(f"{i}+{j}", value=i + j))
            elif kind == 1:
                out.append(Hyperlink(f"https://example.com/item/{i}/{j}", text=f"Item {i}"))
            elif kind == 2:
                out.append(i * j)
            else:
                out.append(f"String_{i % 5000}_{j}")
        yield out


def _entity_cell(ref, j, i):
    """One cell whose text needs XML decoding (entities, CR/LF, character references)."""
    kind = j % 5
    if kind == 0:
        return f'<c r="{ref}" t="inlineStr"><is><t>a &amp; b &lt; c {i}</t></is></c>'
    if kind == 1:
        return f'<c r="{ref}"><v>{i * j}</v></c>'
    if kind == 2:
        # A literal CR LF (normalized to LF by the XML parser) and a kept carriage return.
        return f'<c r="{ref}" t="inlineStr"><is><t>line {i}\r\nnext &#13;x</t></is></c>'
    if kind == 3:
        return f'<c r="{ref}" t="str"><v>x &lt; {i} &amp; y</v></c>'
    return f'<c r="{ref}" t="d"><v>2023-01-{i % 28 + 1:02d}T00:00:00</v></c>'


def write_entity_xlsx(path, count, cols):
    """An XLSX whose worksheet holds the cells of ``_entity_cell``.

    The package is a normal xlspy file with its worksheet part replaced, so the
    styles and the other parts are valid.
    """
    from xlspy import XlsxWriter
    from xlspy.refs import column_label

    template = path + ".template"
    with XlsxWriter(template) as writer:
        writer.add_sheet("S")
        writer.write_sheet([["x"]])
    labels = [column_label(j) for j in range(cols)]
    parts = [f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?><worksheet xmlns="{MAIN_NS}"><sheetData>']
    header = "".join(f'<c r="{labels[j]}1" t="inlineStr"><is><t>Header &amp; {j}</t></is></c>' for j in range(cols))
    parts.append(f'<row r="1">{header}</row>')
    for i in range(2, count + 1):
        cells = "".join(_entity_cell(f"{labels[j]}{i}", j, i) for j in range(cols))
        parts.append(f'<row r="{i}">{cells}</row>')
    parts.append("</sheetData></worksheet>")
    sheet = "".join(parts).encode("utf-8")
    with zipfile.ZipFile(template) as zin, zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for item in zin.infolist():
            data = sheet if item.filename == SHEET_PART else zin.read(item.filename)
            zout.writestr(item, data)
    os.remove(template)


def peak_rss_mb():
    """Peak resident set of this process in MiB, including native allocations."""
    import psutil

    info = psutil.Process().memory_info()
    peak = getattr(info, "peak_wset", None)
    if peak is not None:
        return peak / (1024 * 1024)
    try:
        import resource

        usage = resource.getrusage(resource.RUSAGE_SELF).ru_maxrss
        # Linux reports KiB; macOS reports bytes.
        return usage / (1024 * 1024) if sys.platform == "darwin" else usage / 1024
    except (ImportError, ValueError, OSError):
        return info.rss / (1024 * 1024)


def rss_mb():
    import psutil

    return psutil.Process().memory_info().rss / (1024 * 1024)


def accel_info():
    from xlspy import _accel

    return {
        "mode": _accel.ACCEL_MODE,
        "have_native": _accel.HAVE_NATIVE,
        "backends": dict(_accel.ACCEL_BACKEND),
    }


def _write_rows(path, kind, data, level=None, *, inline=False, autofit=_DEFAULT):
    from xlspy import XlsbWriter, XlsxWriter

    kwargs: dict = {}
    if kind == "xlsx" and level is not None:
        kwargs["compression_level"] = level
    if inline:
        kwargs["use_shared_strings"] = False
    sheet_kwargs = {} if autofit is _DEFAULT else {"autofit_rows": autofit}
    start = time.perf_counter()
    with (XlsxWriter if kind == "xlsx" else XlsbWriter)(path, **kwargs) as writer:
        writer.add_sheet("S")
        writer.write_sheet(data, **sheet_kwargs)
    return time.perf_counter() - start


def _write(path, kind, count, cols, level=None):
    return _write_rows(path, kind, rows(count, cols), level)


def _update(path, kind, count, cols):
    """Replace the sheet data through the updater (open + replace + atomic save)."""
    from xlspy import XlsbUpdater, XlsxUpdater

    template = path[:-5] + "-template" + path[-5:]
    _write(template, kind, count, cols)
    start = time.perf_counter()
    updater_type = XlsxUpdater if kind == "xlsx" else XlsbUpdater
    with updater_type(template) as updater:
        updater.replace_sheet_data("S", rows(count, cols))
        updater.save()
    return time.perf_counter() - start


def _dataframe_write(path, kind, count, cols):
    import pandas as pd

    from xlspy import to_xlsb, to_xlsx

    data = list(rows(count, cols))
    frame = pd.DataFrame(data[1:], columns=data[0])
    start = time.perf_counter()
    (to_xlsx if kind == "xlsx" else to_xlsb)(frame, path)
    return time.perf_counter() - start


def _pivot_rows(count):
    regions = ("North", "South", "East", "West")
    products = ("Coffee", "Tea", "Cocoa")
    quarters = ("Q1", "Q2", "Q3", "Q4")
    yield ["Region", "Product", "Quarter", "Sales", "Units"]
    for index in range(1, count):
        yield [
            regions[index % len(regions)],
            products[index % len(products)],
            quarters[index % len(quarters)],
            float(10 + index % 97),
            1 + index % 9,
        ]


def _pivot_template(path, count, *, kind="xlsx"):
    from xlspy import ExcelTable, PivotTable, PivotValue, XlsbWriter, XlsxWriter

    table = ExcelTable("SalesTable", f"A1:E{count}")
    pivot = PivotTable(
        source=table,
        rows="Region",
        columns="Quarter",
        values=[PivotValue("Sales", "sum", number_format="#,##0")],
        location="A3",
        sheet="Summary",
    )
    with (XlsxWriter if kind == "xlsx" else XlsbWriter)(path) as writer:
        writer.add_sheet("Data")
        writer.write_sheet(_pivot_rows(count), tables=[table], pivots=[pivot])
        writer.add_sheet("Summary")
        writer.write_sheet([])


def _model_write(path, count, cols):
    from xlspy import Workbook

    start = time.perf_counter()
    workbook = Workbook()
    sheet = workbook.active
    for row in rows(count, cols):
        sheet.append(row)
    workbook.save(path)
    return time.perf_counter() - start


def _styled(path, count, cols):
    from xlspy import Font, Workbook

    workbook = Workbook()
    sheet = workbook.active
    bold = Font(bold=True)
    for index, row in enumerate(rows(count, cols)):
        sheet.append(row)
        if index % 10 == 0:
            sheet.cell(row=index + 1, column=1).font = bold
    workbook.save(path)


def _fallback_rate(path, model):
    """Read ``path`` and count the rows the reader hands to ElementTree.

    ``model`` counts ``workbook._fast_sheet._load_row`` (``load_workbook``);
    otherwise ``_xlsx_read._row_from_element`` (``ExcelReader``). The counted
    function is looked up as a module global at call time, so patching the
    module attribute is enough.
    """
    from xlspy import ExcelReader, _xlsx_read, load_workbook
    from xlspy.workbook import _fast_sheet

    module, name = (_fast_sheet, "_load_row") if model else (_xlsx_read, "_row_from_element")
    original = getattr(module, name)
    calls = {"n": 0}

    def counting(*args, **kwargs):
        calls["n"] += 1
        return original(*args, **kwargs)

    setattr(module, name, counting)
    try:
        if model:
            workbook = load_workbook(path)
            try:
                total = workbook["S"].max_row
            finally:
                workbook.close()
        else:
            total = 0
            with ExcelReader(path) as reader:
                for _ in reader.get_rows("S"):
                    total += 1
    finally:
        setattr(module, name, original)
    return {"rows": total, "fallback_rows": calls["n"], "fallback_pct": 100.0 * calls["n"] / max(total, 1)}


def _timed_read(path, reader_kind):
    """Time a full pass over the rows; the cell count is taken in an untimed pass."""
    if reader_kind == "reader":
        from xlspy import ExcelReader

        opened = ExcelReader
    else:
        from xlspy import load_workbook

        opened = load_workbook
    start = time.perf_counter()
    total = 0
    if reader_kind == "reader":
        with opened(path) as reader:
            for row in reader.get_rows("S"):
                total += len(row)
    else:
        workbook = opened(path)
        try:
            for row in workbook["S"].iter_rows(values_only=True):
                total += len(row)
        finally:
            workbook.close()
    seconds = time.perf_counter() - start
    return {"seconds": seconds, "cells": total}


def _run_extended_case(case, path, count, cols):
    """Write/update/DataFrame/pivot/CLI cases; None when ``case`` is an older case."""
    result = {}
    if case in ("write_xlsx_inline", "write_xlsb_inline"):
        kind = "xlsx" if "_xlsx_" in case else "xlsb"
        result["seconds"] = _write_rows(path, kind, rows(count, cols), inline=True)
        result["size_mb"] = os.path.getsize(path) / 1048576
    elif case in ("write_xlsx_autofit", "write_xlsb_autofit"):
        kind = "xlsx" if "_xlsx_" in case else "xlsb"
        result["seconds"] = _write_rows(path, kind, rows(count, cols), autofit=None)
        result["size_mb"] = os.path.getsize(path) / 1048576
    elif case in ("update_xlsx", "update_xlsb"):
        kind = "xlsx" if "_xlsx" in case else "xlsb"
        seconds = _update(path, kind, count, cols)
        result["seconds"] = seconds
        result["size_mb"] = os.path.getsize(path[:-5] + "-template" + path[-5:]) / 1048576
    elif case in ("dataframe_xlsx", "dataframe_xlsb"):
        kind = "xlsx" if "_xlsx" in case else "xlsb"
        result["seconds"] = _dataframe_write(path, kind, count, cols)
        result["size_mb"] = os.path.getsize(path) / 1048576
    elif case == "pivot_edit_xlsx":
        from xlspy import load_workbook

        template = path[:-5] + "-template" + path[-5:]
        _pivot_template(template, count)
        workbook = load_workbook(template)
        try:
            pivot = workbook["Summary"].pivots[0]
            start = time.perf_counter()
            pivot.data_fields[0].function = "average"
            pivot.data_fields[0].name = "Average Sales"
            workbook.save(path)
            result["seconds"] = time.perf_counter() - start
            result["size_mb"] = os.path.getsize(path) / 1048576
        finally:
            workbook.close()
    elif case == "pivot_write_xlsx":
        start = time.perf_counter()
        _pivot_template(path, count)
        result["seconds"] = time.perf_counter() - start
        result["size_mb"] = os.path.getsize(path) / 1048576
    elif case in ("cli_extract_xlsx", "cli_convert_xlsx"):
        template = path[:-5] + "-template.xlsx"
        _write(template, "xlsx", count, cols)
        if case == "cli_extract_xlsx":
            output = path[:-5] + "-out.jsonl"
            command = [
                sys.executable,
                "-m",
                "xlspy",
                "extract",
                template,
                "--sheet",
                "S",
                "--format",
                "jsonl",
                "-o",
                output,
            ]
            result_path = output
        else:
            result_path = path[:-5] + "-out.xlsb"
            command = [sys.executable, "-m", "xlspy", "convert", template, result_path]
        start = time.perf_counter()
        subprocess.run(command, check=True, capture_output=True, env=dict(os.environ))
        result["seconds"] = time.perf_counter() - start
        result["size_mb"] = os.path.getsize(result_path) / 1048576
    else:
        return None
    return result


def run_case(case, path, count, cols):
    """Executed in the child process; returns a dict of metrics."""
    case_baseline = peak_rss_mb()
    result = _run_extended_case(case, path, count, cols)
    if result is not None:
        result["peak_rss_delta_mb"] = max(peak_rss_mb() - case_baseline, 0.0)
        return result
    result = {}
    if case in ("write_xlsx", "write_xlsb"):
        result["seconds"] = _write(path, case[6:], count, cols)
        result["size_mb"] = os.path.getsize(path) / 1048576
    elif case == "write_model_xlsx" or case == "write_model_xlsb":
        result["seconds"] = _model_write(path, count, cols)
        result["size_mb"] = os.path.getsize(path) / 1048576
    elif case == "write_formula_hyperlink_xlsx":
        result["seconds"] = _write_rows(path, "xlsx", formula_hyperlink_rows(count, cols))
        result["size_mb"] = os.path.getsize(path) / 1048576
    elif case in ("read_xlsx", "read_xlsb"):
        _write(path, case[5:], count, cols)
        result.update(_timed_read(path, "reader"))
    elif case == "read_xlsx_entities":
        write_entity_xlsx(path, count, cols)
        result.update(_timed_read(path, "reader"))
    elif case == "load_xlsx_entities":
        # Load only, as load_xlsx does, so the two cases are comparable.
        from xlspy import load_workbook

        write_entity_xlsx(path, count, cols)
        start = time.perf_counter()
        workbook = load_workbook(path)
        result["seconds"] = time.perf_counter() - start
        workbook.close()
    elif case in ("save_loaded_xlsx_styled", "save_loaded_xlsb_styled"):
        # Restyle every 50th row of a loaded styled workbook, then time the in-place save.
        from xlspy import Font, load_workbook

        _styled(path, count, cols)
        workbook = load_workbook(path)
        italic = Font(italic=True)
        sheet = workbook.active
        for row in range(2, count + 1, 50):
            sheet.cell(row=row, column=2).font = italic
            sheet.cell(row=row, column=2).value = -row
        start = time.perf_counter()
        output = path[:-5] + "-out" + path[-5:]
        workbook.save(output)
        result["seconds"] = time.perf_counter() - start
        result["size_mb"] = os.path.getsize(output) / 1048576
        workbook.close()
    elif case in ("load_xlsx", "load_xlsb", "load_xlsx_styled", "load_xlsb_styled"):
        from xlspy import load_workbook

        if case.endswith("_styled"):
            _styled(path, count, cols)
        else:
            _write(path, case[5:], count, cols)
        start = time.perf_counter()
        workbook = load_workbook(path)
        result["seconds"] = time.perf_counter() - start
        workbook.close()
    elif case in (
        "xlsx_fallback_rate",
        "xlsx_fallback_rate_model",
        "xlsx_entities_fallback_rate",
        "xlsx_entities_fallback_rate_model",
    ):
        if case.startswith("xlsx_entities"):
            write_entity_xlsx(path, count, cols)
        else:
            _write(path, "xlsx", count, cols)
        result.update(_fallback_rate(path, model=case.endswith("_model")))
    elif case.startswith("zlib"):
        level = int(case[4:])
        result["seconds"] = _write(path, "xlsx", count, cols, level)
        result["size_mb"] = os.path.getsize(path) / 1048576
    else:
        raise SystemExit(f"unknown case {case}")
    result["peak_rss_delta_mb"] = max(peak_rss_mb() - case_baseline, 0.0)
    return result


def child(args):
    print(json.dumps(run_case(args.case, args.path, args.rows, args.cols)))


def _iqr(values):
    if len(values) < 2:
        return 0.0
    q1, _, q3 = statistics.quantiles(values, n=4, method="inclusive")
    return q3 - q1


def parent(args):
    results = {}
    cases = list(CASES) + [f"zlib{level}" for level in (1, 3, 6, 9)]
    if args.only:
        wanted = [part.strip() for part in args.only.split(",") if part.strip()]
        if args.exact:
            cases = [case for case in cases if case in wanted]
        else:
            cases = [case for case in cases if any(part in case for part in wanted)]
    with tempfile.TemporaryDirectory(prefix="xlspy-bench-") as directory:
        for case in cases:
            runs = []
            is_rate = "fallback_rate" in case
            for _ in range(1 if is_rate else args.repeat):
                path = os.path.join(directory, case + (".xlsb" if "xlsb" in case else ".xlsx"))
                completed = subprocess.run(
                    [
                        sys.executable,
                        os.path.abspath(__file__),
                        "--child",
                        case,
                        "--path",
                        path,
                        "--rows",
                        str(args.rows),
                        "--cols",
                        str(args.cols),
                    ],
                    capture_output=True,
                    text=True,
                    env=dict(os.environ),
                )
                if completed.returncode:
                    runs.append({"error": completed.stderr.strip().splitlines()[-1:]})
                    break
                runs.append(json.loads(completed.stdout.strip().splitlines()[-1]))
            good = [r for r in runs if "error" not in r]
            if not good:
                results[case] = runs[0]
            else:
                merged = dict(good[0])
                if "seconds" in merged:
                    seconds = [r["seconds"] for r in good]
                    merged["seconds"] = statistics.median(seconds)
                    merged["iqr"] = _iqr(seconds)
                    merged["runs"] = [round(s, 3) for s in seconds]
                results[case] = merged
            print(f"{case:34s} {results[case]}", flush=True)
    document = {
        "python": sys.version.split()[0],
        "platform": platform.platform(),
        "rows": args.rows,
        "cols": args.cols,
        "repeat": args.repeat,
        "accel": accel_info(),
        "results": results,
    }
    if args.out:
        with open(args.out, "w", encoding="utf-8") as handle:
            json.dump(document, handle, indent=2)
    if args.compare:
        return compare(document, args.compare, args.max_slowdown)
    return 0


def compare(document, baseline_path, limit):
    with open(baseline_path, encoding="utf-8") as handle:
        baseline = json.load(handle)["results"]
    failed = False
    for case, now in document["results"].items():
        before = baseline.get(case, {})
        if "seconds" in now and "seconds" in before:
            ratio = now["seconds"] / before["seconds"]
            flag = "REGRESSION" if ratio > limit else "ok"
            failed |= ratio > limit
            print(f"{case:34s} {ratio:5.2f}x  {flag}")
    return 1 if failed else 0


def main():
    parser = argparse.ArgumentParser()
    parser.add_argument("--rows", type=int, default=50000)
    parser.add_argument("--cols", type=int, default=20)
    parser.add_argument("--repeat", type=int, default=7)
    parser.add_argument("--only", help="comma-separated substrings; run only matching cases")
    parser.add_argument("--exact", action="store_true", help="match --only names exactly instead of by substring")
    parser.add_argument("--out")
    parser.add_argument("--compare")
    parser.add_argument("--max-slowdown", type=float, default=1.5)
    parser.add_argument("--child")
    parser.add_argument("--path")
    args = parser.parse_args()
    if args.child:
        args.case = args.child
        child(args)
        return 0
    return parent(args)


if __name__ == "__main__":
    raise SystemExit(main())

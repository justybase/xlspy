"""The ``xlspy`` command line: inspect, validate, convert, extract and compare workbooks."""

from __future__ import annotations

import argparse
import csv
import datetime
import decimal
import itertools
import json
import math
import os
import sys
import tempfile
import zipfile
from collections.abc import Iterator, Sequence
from typing import Any, TextIO

from . import load_workbook
from .exceptions import XlspyError
from .reader import ExcelReader
from .refs import column_label

_EXTENSIONS = (".xlsx", ".xlsm", ".xltx", ".xltm", ".xlsb")
_FORMATS = ("csv", "jsonl", "json")


def _object_counts(sheet: Any) -> dict[str, int]:
    return {
        "tables": len(getattr(sheet, "tables", [])),
        "charts": len(getattr(sheet, "charts", [])),
        "images": len(getattr(sheet, "images", [])),
        "comments": len(getattr(sheet, "_comments", {})),
        "threaded_comments": len(getattr(sheet, "_threaded_comments", {})),
        "data_validations": len(getattr(sheet, "data_validations", [])),
        "conditional_formats": len(getattr(sheet, "conditional_formatting", [])),
        "merged_ranges": len(getattr(getattr(sheet, "merged_cells", None), "ranges", [])),
        "ignored_errors": len(getattr(sheet, "ignored_errors", [])),
    }


def _inspect(path: str) -> dict[str, Any]:
    workbook = load_workbook(path)
    try:
        sheets = []
        for sheet in workbook._sheets:
            sheets.append(
                {
                    "name": sheet.title,
                    "state": sheet.sheet_state,
                    "max_row": sheet.max_row,
                    "max_column": sheet.max_column,
                    **_object_counts(sheet),
                }
            )
        return {
            "path": os.fspath(path),
            "format": getattr(workbook, "_format", None) or _format_from_name(path),
            "sheets": sheets,
            "defined_names": len(workbook.defined_names),
        }
    finally:
        workbook.close()


def _format_from_name(path: str) -> str:
    return os.path.splitext(os.fspath(path))[1].lower().lstrip(".") or "unknown"


def _print_inspect(info: dict[str, Any]) -> None:
    print(f"Path: {info['path']}")
    print(f"Format: {info['format']}")
    print(f"Sheets: {len(info['sheets'])}")
    for sheet in info["sheets"]:
        objects = ", ".join(
            f"{name}={sheet[name]}"
            for name in (
                "tables",
                "charts",
                "images",
                "comments",
                "threaded_comments",
                "data_validations",
                "conditional_formats",
                "merged_ranges",
            )
            if sheet[name]
        )
        size = f"{sheet['max_row']}x{sheet['max_column']}"
        state = "" if sheet["state"] == "visible" else f", {sheet['state']}"
        print(f"  {sheet['name']} ({size}{state})" + (f": {objects}" if objects else ""))
    if info["defined_names"]:
        print(f"Defined names: {info['defined_names']}")


def _command_inspect(args: argparse.Namespace) -> int:
    info = _inspect(args.path)
    if args.json:
        print(json.dumps(info, indent=2))
    else:
        _print_inspect(info)
    return 0


def _command_sheets(args: argparse.Namespace) -> int:
    with ExcelReader(args.path) as reader:
        names = reader.get_sheet_names()
    if args.json:
        print(json.dumps(names, indent=2))
    else:
        print("\n".join(names))
    return 0


def _command_validate(args: argparse.Namespace) -> int:
    with ExcelReader(args.path) as reader:
        names = reader.get_sheet_names()
        if not args.quick:
            for name in names:
                for _row in reader.get_rows(name):
                    pass
    workbook = load_workbook(args.path)
    try:
        sheet_count = len(workbook._sheets)
    finally:
        workbook.close()
    print(f"OK: {args.path} ({sheet_count} sheets, {len(names)} readable)")
    return 0


def _command_convert(args: argparse.Namespace) -> int:
    destination = os.fspath(args.destination)
    extension = os.path.splitext(destination)[1].lower()
    if extension not in _EXTENSIONS:
        raise ValueError(f"unsupported destination extension {extension!r}; use one of {', '.join(_EXTENSIONS)}")
    if os.path.abspath(os.fspath(args.source)) == os.path.abspath(destination):
        raise ValueError("source and destination are the same file")
    workbook = load_workbook(args.source)
    try:
        workbook.save(destination)
    finally:
        workbook.close()
    print(f"Converted {args.source} -> {destination}")
    return 0


# ---------------------------------------------------------------------------
# extract
# ---------------------------------------------------------------------------


def _json_value(value: Any) -> Any:
    """One cell as a JSON-ready value (dates ISO, errors as their ``#…!`` text)."""
    if value is None or isinstance(value, (bool, int, float, str)):
        if isinstance(value, float) and not math.isfinite(value):
            return None if math.isnan(value) else ("Infinity" if value > 0 else "-Infinity")
        return value
    if isinstance(value, decimal.Decimal):
        # A float keeps the JSON numeric; an integral Decimal stays exact as int.
        return int(value) if value == value.to_integral_value() else float(value)
    if isinstance(value, (datetime.datetime, datetime.date, datetime.time)):
        return value.isoformat()
    if isinstance(value, (bytes, bytearray)):
        return bytes(value).decode("utf-8", errors="replace")
    return str(value)


def _csv_value(value: Any) -> Any:
    converted = _json_value(value)
    return "" if converted is None else converted


def _resolve_sheet(names: list[str], sheet: str | None, sheet_index: int | None) -> str:
    if sheet_index is not None:
        if not 0 <= sheet_index < len(names):
            raise ValueError(f"sheet index {sheet_index} is out of range; the workbook has {len(names)} sheets")
        return names[sheet_index]
    if sheet is not None:
        if sheet not in names:
            raise ValueError(f"sheet {sheet!r} not found; sheets: {', '.join(names) or '(none)'}")
        return sheet
    if len(names) == 1:
        return names[0]
    raise ValueError("the workbook has several sheets; name one with --sheet or --sheet-index")


def _header_keys(first_row: Sequence[Any]) -> list[str]:
    keys: list[str] = []
    seen: set[str] = set()
    for index, cell in enumerate(first_row):
        key = "" if cell is None else str(_json_value(cell))
        if not key:
            key = f"column_{index}"
        if key in seen:
            raise ValueError(f"duplicate or empty header {key!r} at column {index + 1}; use --no-header")
        seen.add(key)
        keys.append(key)
    return keys


def _as_object(keys: list[str], row: Sequence[Any]) -> dict[str, Any]:
    if len(row) > len(keys):
        # Past the header: name the extra columns rather than dropping cells.
        extra = [f"column_{index}" for index in range(len(keys), len(row))]
        all_keys = [*keys, *extra]
    else:
        all_keys = keys
    return {key: _json_value(row[index]) if index < len(row) else None for index, key in enumerate(all_keys)}


def _extract_rows(
    rows: Iterator[list[Any]],
    *,
    fmt: str,
    header: bool,
    limit: int | None,
    stream: TextIO,
) -> int:
    """Write ``rows`` to ``stream`` in ``fmt``; returns the number of data rows written."""
    written = 0

    if fmt == "csv":
        writer = csv.writer(stream)
        for index, row in enumerate(rows):
            if index == 0 and header:
                writer.writerow([_csv_value(cell) for cell in row])
                continue
            if limit is not None and written >= limit:
                break
            writer.writerow([_csv_value(cell) for cell in row])
            written += 1
        return written

    # jsonl / json share the row handling; json wraps them in one array.
    if fmt == "json":
        stream.write("[")
    first = True
    keys: list[str] | None = None
    iterator = iter(rows)
    if header:
        try:
            first_row = next(iterator)
        except StopIteration:
            first_row = None
        if first_row is not None:
            keys = _header_keys(first_row)
    for row in iterator:
        if limit is not None and written >= limit:
            break
        item: Any = _as_object(keys, row) if keys is not None else [_json_value(cell) for cell in row]
        if fmt == "jsonl":
            stream.write(json.dumps(item, ensure_ascii=False, separators=(",", ":")))
            stream.write("\n")
        else:
            stream.write("" if first else ",")
            stream.write(json.dumps(item, ensure_ascii=False, separators=(",", ":")))
            first = False
        written += 1
    if fmt == "json":
        stream.write("]\n")
    return written


def _command_extract(args: argparse.Namespace) -> int:
    if args.limit is not None and args.limit < 0:
        raise ValueError("--limit must be a non-negative integer")
    output = args.output
    if output and output != "-" and "://" not in output:
        if os.path.abspath(output) == os.path.abspath(os.fspath(args.path)):
            raise ValueError("output is the same file as the source")
    with ExcelReader(args.path, errors="openpyxl") as reader:
        sheet = _resolve_sheet(reader.get_sheet_names(), args.sheet, args.sheet_index)
        rows = reader.get_rows(sheet, data_only=not args.formulas, streaming=True)
        if not output or output == "-":
            written = _extract_rows(rows, fmt=args.format, header=args.header, limit=args.limit, stream=sys.stdout)
        else:
            directory = os.path.dirname(os.path.abspath(output))
            fd, temp_path = tempfile.mkstemp(dir=directory, prefix=".xlspy-", suffix=".tmp")
            try:
                with os.fdopen(fd, "w", encoding="utf-8", newline="") as stream:
                    written = _extract_rows(rows, fmt=args.format, header=args.header, limit=args.limit, stream=stream)
                os.replace(temp_path, output)
            except BaseException:
                try:
                    os.unlink(temp_path)
                except OSError:
                    pass
                raise
    print(f"Extracted {written} rows from {args.path} ({sheet})", file=sys.stderr)
    return 0


# ---------------------------------------------------------------------------
# diff
# ---------------------------------------------------------------------------


def _cells_equal(left: Any, right: Any) -> bool:
    if left is None or right is None:
        return left is None and right is None
    if isinstance(left, bool) or isinstance(right, bool):
        return bool(isinstance(left, bool) and isinstance(right, bool) and left == right)
    if isinstance(left, float) and math.isnan(left):
        return bool(isinstance(right, float) and math.isnan(right))
    if isinstance(right, float) and math.isnan(right):
        return False
    return bool(left == right)


def _diff_rows(
    left_rows: Iterator[list[Any]],
    right_rows: Iterator[list[Any]],
    sheet: str,
    *,
    max_diffs: int,
    store: list[dict[str, Any]],
) -> int:
    """Count differing cells between two row streams, keeping the first ``max_diffs``."""
    total = 0
    sentinel: Any = object()
    for row_index, pair in enumerate(itertools.zip_longest(left_rows, right_rows, fillvalue=sentinel)):
        left_row: list[Any] = [] if pair[0] is sentinel else pair[0]
        right_row: list[Any] = [] if pair[1] is sentinel else pair[1]
        width = max(len(left_row), len(right_row))
        for column in range(width):
            left = left_row[column] if column < len(left_row) else None
            right = right_row[column] if column < len(right_row) else None
            if _cells_equal(left, right):
                continue
            total += 1
            if len(store) < max_diffs:
                store.append(
                    {
                        "sheet": sheet,
                        "cell": f"{column_label(column)}{row_index + 1}",
                        "left": _json_value(left),
                        "right": _json_value(right),
                    }
                )
    return total


def _command_diff(args: argparse.Namespace) -> int:
    if args.max_diffs < 0:
        raise ValueError("--max-diffs must be a non-negative integer")
    shown: list[dict[str, Any]] = []
    total = 0
    with (
        ExcelReader(args.left, errors="openpyxl") as left_reader,
        ExcelReader(args.right, errors="openpyxl") as right_reader,
    ):
        left_names = left_reader.get_sheet_names()
        right_names = right_reader.get_sheet_names()
        if args.sheet is not None:
            sheets = [args.sheet]
        else:
            sheets = [*left_names, *[name for name in right_names if name not in left_names]]
        for sheet in sheets:
            in_left = sheet in left_names
            in_right = sheet in right_names
            if in_left != in_right:
                total += 1
                if len(shown) < args.max_diffs:
                    shown.append(
                        {
                            "sheet": sheet,
                            "cell": None,
                            "left": "present" if in_left else "missing",
                            "right": "present" if in_right else "missing",
                        }
                    )
                continue
            if not in_left:
                continue
            total += _diff_rows(
                left_reader.get_rows(sheet, data_only=True, streaming=True),
                right_reader.get_rows(sheet, data_only=True, streaming=True),
                sheet,
                max_diffs=args.max_diffs,
                store=shown,
            )
    if args.json:
        print(json.dumps({"differences": total, "shown": shown}, indent=2, ensure_ascii=False))
    else:
        for entry in shown:
            if entry["cell"] is None:
                print(f"{entry['sheet']}: sheet {entry['left']} in left, {entry['right']} in right")
            else:
                print(f"{entry['sheet']}!{entry['cell']}: {entry['left']!r} != {entry['right']!r}")
        if total > len(shown):
            print(f"... and {total - len(shown)} more differences")
        print(f"{total} difference(s) between {args.left} and {args.right}")
    return 1 if total else 0


def build_parser() -> argparse.ArgumentParser:
    parser = argparse.ArgumentParser(
        prog="xlspy",
        description="Inspect, validate, convert, extract and compare XLSX/XLSM/XLSB workbooks.",
    )
    commands = parser.add_subparsers(dest="command", required=True)

    inspect = commands.add_parser("inspect", help="show sheets, sizes and object counts")
    inspect.add_argument("path")
    inspect.add_argument("--json", action="store_true", help="print machine-readable JSON")
    inspect.set_defaults(handler=_command_inspect)

    sheets = commands.add_parser("sheets", help="list worksheet names")
    sheets.add_argument("path")
    sheets.add_argument("--json", action="store_true", help="print machine-readable JSON")
    sheets.set_defaults(handler=_command_sheets)

    validate = commands.add_parser("validate", help="parse every sheet and report errors")
    validate.add_argument("path")
    validate.add_argument("--quick", action="store_true", help="open the package without reading rows")
    validate.set_defaults(handler=_command_validate)

    convert = commands.add_parser("convert", help="rewrite a workbook as another format")
    convert.add_argument("source")
    convert.add_argument("destination")
    convert.set_defaults(handler=_command_convert)

    extract = commands.add_parser("extract", help="write one worksheet to CSV or JSON, streamed")
    extract.add_argument("path")
    sheet_group = extract.add_mutually_exclusive_group()
    sheet_group.add_argument("--sheet", help="worksheet name (required when the workbook has several)")
    sheet_group.add_argument("--sheet-index", type=int, help="zero-based worksheet index")
    extract.add_argument("--format", choices=_FORMATS, default="csv", help="output format (default: csv)")
    extract.add_argument("--output", "-o", help="output file (default: stdout); written atomically")
    extract.add_argument(
        "--header",
        action=argparse.BooleanOptionalAction,
        default=True,
        help="treat the first row as column names for JSON output (default: true)",
    )
    extract.add_argument("--formulas", action="store_true", help="write formula text instead of cached values")
    extract.add_argument("--limit", type=int, help="stop after this many data rows")
    extract.set_defaults(handler=_command_extract)

    diff = commands.add_parser("diff", help="compare two workbooks cell by cell (exit 1 when they differ)")
    diff.add_argument("left")
    diff.add_argument("right")
    diff.add_argument("--sheet", help="compare only this worksheet")
    diff.add_argument("--json", action="store_true", help="print machine-readable JSON")
    diff.add_argument("--max-diffs", type=int, default=100, help="differences to report (default: 100)")
    diff.set_defaults(handler=_command_diff)
    return parser


def main(argv: list[str] | None = None) -> int:
    """Run the command line; return the process exit code."""
    parser = build_parser()
    args = parser.parse_args(argv)
    try:
        return int(args.handler(args))
    except (OSError, ValueError, KeyError, TypeError, zipfile.BadZipFile, XlspyError) as error:
        print(f"xlspy: {error}", file=sys.stderr)
        return 1


if __name__ == "__main__":  # pragma: no cover
    raise SystemExit(main())

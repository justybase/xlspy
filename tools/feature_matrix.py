"""Render the guide's feature support tables from ``docs/feature-matrix.toml``.

Usage:
    python tools/feature_matrix.py          # rewrite the marked blocks
    python tools/feature_matrix.py --check  # fail when a block is stale
"""

from __future__ import annotations

import argparse
import pathlib
import sys
import tomllib

ROOT = pathlib.Path(__file__).resolve().parents[1]
DATA = ROOT / "docs" / "feature-matrix.toml"


def _table(headers: list[str], rows: list[list[str]]) -> str:
    lines = [
        "| " + " | ".join(headers) + " |",
        "|" + "|".join("---" for _ in headers) + "|",
    ]
    lines.extend("| " + " | ".join(cell.replace("|", "\\|") for cell in row) + " |" for row in rows)
    return "\n".join(lines) + "\n"


def render() -> dict[str, str]:
    data = tomllib.loads(DATA.read_text(encoding="utf-8"))
    objects = _table(
        ["Feature", "XLSX", "XLSB"],
        [[entry["feature"], entry["xlsx"], entry["xlsb"]] for entry in data["objects"]],
    )
    loaded = _table(
        ["Feature", "XLSX read", "XLSX save", "XLSB read", "XLSB save"],
        [
            [entry["feature"], entry["xlsx_read"], entry["xlsx_save"], entry["xlsb_read"], entry["xlsb_save"]]
            for entry in data["loaded"]
        ],
    )
    return {"objects": objects, "loaded": loaded}


def replace_block(text: str, key: str, block: str) -> str:
    begin = f"<!-- BEGIN:feature-matrix {key} -->\n"
    end = f"<!-- END:feature-matrix {key} -->\n"
    start = text.find(begin)
    stop = text.find(end)
    if start == -1 or stop == -1 or stop < start:
        raise SystemExit(f"feature matrix markers for {key!r} were not found")
    return text[: start + len(begin)] + block + text[stop:]


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--check", action="store_true", help="verify blocks without writing")
    args = parser.parse_args(argv)
    blocks = render()
    targets = {
        "objects": ROOT / "docs" / "guide" / "objects.md",
        "loaded": ROOT / "docs" / "guide" / "model.md",
    }
    stale = []
    for key, path in targets.items():
        before = path.read_text(encoding="utf-8")
        after = replace_block(before, key, blocks[key])
        if args.check:
            if after != before:
                stale.append(str(path.relative_to(ROOT)))
        elif after != before:
            path.write_text(after, encoding="utf-8", newline="\n")
            print(f"updated {path.relative_to(ROOT)}")
    if stale:
        print("stale feature matrix blocks (run python tools/feature_matrix.py): " + ", ".join(stale))
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())

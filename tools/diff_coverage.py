"""Check line coverage of executable Python lines changed against a git base.

Usage:
    python -m coverage json -o coverage.json
    python tools/diff_coverage.py --coverage coverage.json --min 90

With no ``--base`` the tool uses ``origin/$GITHUB_BASE_REF`` on pull requests
and ``HEAD^`` locally. Changed lines are the added lines in the git diff under
``src/xlspy/``; non-executable lines (comments, blank lines, docstrings not
reported by coverage.py) are ignored. Files with no measurable changed line do
not affect the percentage.
"""

from __future__ import annotations

import argparse
import json
import os
import pathlib
import re
import subprocess
import sys

ROOT = pathlib.Path(__file__).resolve().parents[1]
SOURCE_PREFIX = "src/xlspy/"
_HUNK = re.compile(r"^@@ -\d+(?:,\d+)? \+(\d+)(?:,(\d+))? @@")


def parse_diff(diff_text: str) -> dict[str, set[int]]:
    """Changed new-side line numbers per file from a unified=0 git diff."""
    changed: dict[str, set[int]] = {}
    current: str | None = None
    pending: set[int] = set()
    for line in diff_text.splitlines():
        if line.startswith("+++ "):
            target = line[4:].strip()
            if target == "/dev/null":
                current = None
                pending = set()
            else:
                current = target[2:] if target.startswith("b/") else target
                pending = set()
                if current.startswith(SOURCE_PREFIX) and current.endswith(".py"):
                    changed.setdefault(current, set())
            continue
        if line.startswith(("--- ", "diff --git ")):
            continue
        if line.startswith("@@ "):
            pending = set()
            match = _HUNK.match(line)
            if match is None or current is None or not current.startswith(SOURCE_PREFIX):
                continue
            start = int(match.group(1))
            count = int(match.group(2) or "1")
            pending = set(range(start, start + count))
            changed[current].update(pending)
    return {path: lines for path, lines in changed.items() if lines}


def _normalise_coverage_path(path: str) -> str:
    candidate = pathlib.PurePosixPath(path.replace("\\", "/"))
    text = candidate.as_posix()
    if text.startswith("./"):
        text = text[2:]
    if "src/xlspy/" in text:
        text = "src/xlspy/" + text.split("src/xlspy/", 1)[1]
    return text


def coverage_lines(document: dict) -> dict[str, tuple[set[int], set[int]]]:
    """Map source path -> (executable lines, covered lines) from coverage.py JSON."""
    result: dict[str, tuple[set[int], set[int]]] = {}
    for path, data in document.get("files", {}).items():
        normalized = _normalise_coverage_path(path)
        executed = set(data.get("executed_lines", ()))
        missing = set(data.get("missing_lines", ()))
        result[normalized] = (executed | missing, executed)
    return result


def evaluate(
    changed: dict[str, set[int]],
    coverage: dict[str, tuple[set[int], set[int]]],
) -> tuple[int, int, list[str]]:
    """Return (changed executable lines, covered lines, uncovered locations)."""
    total = covered = 0
    uncovered: list[str] = []
    for path in sorted(changed):
        executable, hit = coverage.get(path, (set(), set()))
        for line in sorted(changed[path] & executable):
            total += 1
            if line in hit:
                covered += 1
            else:
                uncovered.append(f"{path}:{line}")
    return total, covered, uncovered


def _resolve_base(explicit: str | None) -> str | None:
    if explicit:
        return explicit
    base_ref = os.environ.get("GITHUB_BASE_REF")
    if os.environ.get("GITHUB_EVENT_NAME") == "pull_request" and base_ref:
        return f"origin/{base_ref}"
    for candidate in ("HEAD^",):
        if subprocess.run(["git", "rev-parse", "--verify", "--quiet", candidate], cwd=ROOT).returncode == 0:
            return candidate
    return None


def _diff(base: str) -> str | None:
    completed = subprocess.run(
        ["git", "diff", "--unified=0", "--no-renames", f"{base}...HEAD", "--", "src/xlspy"],
        cwd=ROOT,
        capture_output=True,
        text=True,
    )
    if completed.returncode != 0:
        print(f"diff coverage skipped: git diff against {base} failed: {completed.stderr.strip()}", file=sys.stderr)
        return None
    return completed.stdout


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--coverage", default="coverage.json", help="coverage.py JSON report")
    parser.add_argument("--base", help="git base revision (default: PR base or HEAD^)")
    parser.add_argument("--min", type=float, default=90.0, help="minimum changed-line coverage percent")
    args = parser.parse_args(argv)
    base = _resolve_base(args.base)
    if base is None:
        print("diff coverage skipped: no git parent or PR base revision", file=sys.stderr)
        return 0
    diff = _diff(base)
    if diff is None:
        return 0
    changed = parse_diff(diff)
    if not changed:
        print(f"diff coverage: no changed executable source lines against {base} (100%)")
        return 0
    document = json.loads(pathlib.Path(args.coverage).read_text(encoding="utf-8"))
    total, covered, uncovered = evaluate(changed, coverage_lines(document))
    if total == 0:
        print(f"diff coverage: no changed executable source lines against {base} (100%)")
        return 0
    percent = 100.0 * covered / total
    print(f"diff coverage against {base}: {percent:.2f}% ({covered}/{total} changed executable lines)")
    if uncovered:
        print("uncovered changed lines: " + ", ".join(uncovered[:50]) + (" ..." if len(uncovered) > 50 else ""))
    if percent < args.min:
        print(f"diff coverage below the {args.min:.2f}% floor", file=sys.stderr)
        return 1
    return 0


if __name__ == "__main__":
    sys.exit(main())

"""Documentation stays current with the release and no longer repeats stale claims."""

from __future__ import annotations

import pathlib
import re
import tomllib

ROOT = pathlib.Path(__file__).resolve().parents[1]
VERSION = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))["project"]["version"]


def _read(relative: str) -> str:
    return (ROOT / relative).read_text(encoding="utf-8")


def test_readme_headline_names_the_current_version() -> None:
    assert f"xlspy {VERSION}" in _read("README.md")


def test_latest_benchmark_section_is_tagged_with_the_current_version() -> None:
    text = _read("docs/benchmarks.md")
    headings = re.findall(r"^## .+$", text, re.MULTILINE)
    current = [index for index, heading in enumerate(headings) if re.search(rf"xlspy {re.escape(VERSION)}\b", heading)]
    historical = [
        index
        for index, heading in enumerate(headings)
        if "Release candidate 0.14.0" in heading or "Rust benchmark baseline" in heading
    ]
    assert current, f"docs/benchmarks.md has no section for xlspy {VERSION}"
    assert historical and current[0] < historical[0], "the current benchmark section must precede historical sections"


def test_performance_and_parity_pages_name_the_current_version() -> None:
    assert f"xlspy {VERSION}" in _read("docs/performance.md")
    assert f"xlspy {VERSION}" in _read("docs/openpyxl-parity.md")


def test_stale_feature_claims_are_gone() -> None:
    pages = "\n".join(
        _read(path)
        for path in (
            "README.md",
            "skill/SKILL.md",
            "skill/reference.md",
            "docs/learn/next-steps.md",
            "docs/guide/model.md",
            "docs/openpyxl-parity.md",
            "docs/benchmarks.md",
        )
    )
    for stale in (
        "Not supported - start from a template",
        "Creating a new macro-enabled workbook from scratch is not supported",
        "A loaded chartsheet cannot be renamed",
        "| Create `.xlsm` / VBA project | no (`ValueError`) |",
    ):
        assert stale not in pages, f"stale documentation claim: {stale!r}"


def test_editability_help_is_documented_in_the_agent_guide() -> None:
    skill = _read("skill/SKILL.md")
    reference = _read("skill/reference.md")
    assert "editability_report()" in skill and "validate --strict" in skill
    assert "editability_report()" in reference

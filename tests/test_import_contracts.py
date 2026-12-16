"""Every XLSB/XLSX module is covered by the format-separation import contract."""

from __future__ import annotations

import pathlib
import tomllib

import xlspy

ROOT = pathlib.Path(xlspy.__file__).parents[1]
PROJECT = ROOT.parent / "pyproject.toml"


def _module_names() -> set[str]:
    names: set[str] = set()
    for path in (ROOT / "xlspy").rglob("*.py"):
        parts = list(path.relative_to(ROOT).with_suffix("").parts)
        if parts[-1] == "__init__":
            parts.pop()
        names.add(".".join(parts))
    return names


def _format_contract() -> tuple[set[str], set[str]]:
    data = tomllib.loads(PROJECT.read_text(encoding="utf-8"))
    contracts = data["tool"]["importlinter"]["contracts"]
    for contract in contracts:
        if contract["name"] == "XLSB modules do not depend on XLSX modules":
            return set(contract["source_modules"]), set(contract["forbidden_modules"])
    raise AssertionError("the XLSB/XLSX import contract is missing from pyproject.toml")


def _matches_prefix(module: str, prefix: str) -> bool:
    short = module.removeprefix("xlspy.")
    if short.startswith("workbook."):
        short = short.removeprefix("workbook.")
        return short.startswith(prefix)
    return short.startswith(prefix)


def test_format_contract_covers_every_xlsb_module() -> None:
    sources, _ = _format_contract()
    actual = {module for module in _module_names() if _matches_prefix(module, "_xlsb")}
    assert actual <= sources, f"add to the XLSB contract in pyproject.toml: {sorted(actual - sources)}"
    assert sources <= actual, f"stale entries in the XLSB contract: {sorted(sources - actual)}"


def test_format_contract_covers_every_xlsx_module() -> None:
    _, forbidden = _format_contract()
    actual = {module for module in _module_names() if _matches_prefix(module, "_xlsx")}
    actual |= {"xlspy.xlsx_writer", "xlspy.xlsx_updater"}
    assert actual <= forbidden, f"add to the XLSX forbidden list in pyproject.toml: {sorted(actual - forbidden)}"
    assert forbidden <= actual, f"stale entries in the XLSX forbidden list: {sorted(forbidden - actual)}"


def test_io_contract_lists_the_public_io_modules() -> None:
    data = tomllib.loads(PROJECT.read_text(encoding="utf-8"))
    contracts = data["tool"]["importlinter"]["contracts"]
    contract = next(
        c for c in contracts if c["name"] == "Readers, writers and updaters do not import the workbook model"
    )
    assert {
        "xlspy.reader",
        "xlspy.writer",
        "xlspy.xlsx_writer",
        "xlspy.xlsx_updater",
        "xlspy.xlsb_updater",
        "xlspy._xlsx_edit",
        "xlspy._xlsb_edit",
        "xlspy._xlsx_sheets",
        "xlspy._xlsb_sheets",
    } <= set(contract["source_modules"])

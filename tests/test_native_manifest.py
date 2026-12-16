"""The native API manifest stays complete across the stub, Python dispatch and Rust module."""

from __future__ import annotations

import ast
import pathlib

import pytest

import xlspy
from xlspy import _accel

PACKAGE = pathlib.Path(xlspy.__file__).parent
STUB = PACKAGE / "_rs_core.pyi"

# Names exported by the native module that are not dispatched through
# ``_NATIVE_NAMES`` (type registration, the base panic type and iterator
# classes returned by the reader functions).
DIRECT_EXPORTS = {
    "__doc__",
    "PanicException",
    "set_error_type",
    "set_style_type",
    "set_formula_type",
    "set_hyperlink_type",
    "set_invalid_file_type",
    "XlsbReader",
    "XlsxReader",
}


def _stub_all() -> set[str]:
    tree = ast.parse(STUB.read_text(encoding="utf-8"))
    for node in tree.body:
        if isinstance(node, ast.Assign) and getattr(node.targets[0], "id", "") == "__all__":
            return set(ast.literal_eval(node.value))
    raise AssertionError("_rs_core.pyi has no __all__")


def _impl_gets() -> set[str]:
    names: set[str] = set()
    tree = ast.parse((PACKAGE / "_accel.py").read_text(encoding="utf-8"))
    for node in ast.walk(tree):
        if (
            isinstance(node, ast.Call)
            and isinstance(node.func, ast.Attribute)
            and node.func.attr == "get"
            and isinstance(node.func.value, ast.Name)
            and node.func.value.id == "_impl"
            and node.args
            and isinstance(node.args[0], ast.Constant)
            and isinstance(node.args[0].value, str)
        ):
            names.add(node.args[0].value)
    return names


def test_stub_names_match_dispatch_manifest() -> None:
    stub = _stub_all()
    declared = set(_accel._NATIVE_NAMES) | DIRECT_EXPORTS
    assert stub == declared, (
        "update _NATIVE_NAMES / DIRECT_EXPORTS in _accel.py and the stub: "
        f"stub only={sorted(stub - declared)}, manifest only={sorted(declared - stub)}"
    )


def test_every_dispatched_name_has_a_direct_lookup() -> None:
    looked_up = _impl_gets()
    type_setters = {"set_error_type", "set_style_type"}
    missing = sorted(set(_accel._NATIVE_NAMES) - looked_up - type_setters)
    assert not missing, f"native names without an _impl.get() lookup: {missing}"
    assert looked_up <= set(_accel._NATIVE_NAMES), (
        f"_impl.get() names missing from _NATIVE_NAMES: {sorted(looked_up - set(_accel._NATIVE_NAMES))}"
    )


def test_built_module_matches_stub() -> None:
    native = pytest.importorskip("xlspy._rs_core")
    if not _accel.HAVE_NATIVE:
        pytest.skip("native module is disabled with XLSPY_ACCEL=python")
    exported = {name for name in dir(native) if not name.startswith("__")}
    expected = {name for name in _stub_all() if not name.startswith("__")}
    assert exported == expected, (
        f"built module differs from _rs_core.pyi: missing={sorted(expected - exported)}, "
        f"extra={sorted(exported - expected)}"
    )

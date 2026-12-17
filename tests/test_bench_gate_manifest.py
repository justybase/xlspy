"""The benchmark gate's default case list matches bench_io.py."""

from __future__ import annotations

import importlib.util
import pathlib

ROOT = pathlib.Path(__file__).resolve().parents[1]


def _load(name: str):
    path = ROOT / "benchmarks" / f"{name}.py"
    spec = importlib.util.spec_from_file_location(f"_bench_{name}", path)
    assert spec is not None and spec.loader is not None
    module = importlib.util.module_from_spec(spec)
    spec.loader.exec_module(module)
    return module


def test_gate_cases_exist_in_bench_io() -> None:
    bench_io = _load("bench_io")
    gate = _load("bench_gate")
    missing = [case for case in gate.DEFAULT_CASES if case not in bench_io.CASES]
    assert not missing, f"gate cases missing from bench_io.CASES: {missing}"
    assert len(gate.DEFAULT_CASES) >= 10


def test_legacy_cases_report_timing(tmp_path) -> None:
    bench_io = _load("bench_io")
    cases = (
        ("write_xlsx", ".xlsx"),
        ("write_xlsb", ".xlsb"),
        ("read_xlsx", ".xlsx"),
        ("load_xlsb", ".xlsb"),
        ("save_loaded_xlsx_styled", ".xlsx"),
    )
    for case, suffix in cases:
        result = bench_io.run_case(case, str(tmp_path / f"{case}{suffix}"), 20, 2)
        assert "seconds" in result, case
        assert "peak_rss_delta_mb" in result, case


def test_required_native_names_exist_in_stub() -> None:
    import ast

    gate = _load("bench_gate")
    stub = ROOT / "src" / "xlspy" / "_rs_core.pyi"
    tree = ast.parse(stub.read_text(encoding="utf-8"))
    exported = set()
    for node in tree.body:
        if isinstance(node, ast.Assign) and getattr(node.targets[0], "id", "") == "__all__":
            exported = set(ast.literal_eval(node.value))
    assert set(gate.REQUIRED_NATIVE) <= exported

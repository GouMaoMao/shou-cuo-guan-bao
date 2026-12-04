from __future__ import annotations

import ast
import importlib.util
import json
import runpy
import subprocess
import sys
import tomllib
from pathlib import Path
from types import ModuleType

import pytest

ROOT = Path(__file__).resolve().parents[2]
PACKAGE = ROOT / "src" / "shou_cuo_guan_bao"


@pytest.mark.parametrize(
    "module",
    [
        "shou_cuo_guan_bao.ui",
        "shou_cuo_guan_bao.update_checker",
        "shou_cuo_guan_bao.utils.io_github_release",
    ],
)
def test_import_does_not_load_frontend(module: str) -> None:
    script = (
        f"import sys; sys.path.insert(0, {str(ROOT / 'src')!r}); "
        f"import importlib, json; importlib.import_module({module!r}); "
        "print(json.dumps(sorted(sys.modules)))"
    )
    process = subprocess.run(
        [sys.executable, "-c", script],
        cwd=ROOT,
        capture_output=True,
        text=True,
        check=True,
        timeout=30,
    )
    modules = json.loads(process.stdout)
    assert module in modules
    assert not any(name == "textual" or name.startswith("textual.") for name in modules)
    assert not any(name.startswith("shou_cuo_guan_bao.ui.textual") for name in modules)
    if module != "shou_cuo_guan_bao.ui":
        assert not any(
            name == "shou_cuo_guan_bao.ui" or name.startswith("shou_cuo_guan_bao.ui.")
            for name in modules
        )


@pytest.mark.parametrize("relative", ["ui/__init__.py", "ui/textual/__init__.py"])
def test_frontend_packages_are_marker_only(relative: str) -> None:
    tree = ast.parse((PACKAGE / relative).read_text(encoding="utf-8"))
    assert all(
        isinstance(node, ast.Expr)
        and isinstance(node.value, ast.Constant)
        and isinstance(node.value.value, str)
        for node in tree.body
    )


def _imports(path: Path) -> set[str]:
    module = ".".join(path.relative_to(PACKAGE.parent).with_suffix("").parts)
    package = module.rpartition(".")[0]
    imports: set[str] = set()
    for node in ast.walk(ast.parse(path.read_text(encoding="utf-8"))):
        if isinstance(node, ast.Import):
            imports.update(alias.name for alias in node.names)
        elif isinstance(node, ast.ImportFrom):
            target = node.module or ""
            if node.level:
                target = importlib.util.resolve_name("." * node.level + target, package)
            imports.add(target)
            imports.update(f"{target}.{alias.name}" for alias in node.names)
    return imports


@pytest.mark.parametrize("layer", ["utils", "service"])
def test_lower_layers_do_not_import_application_or_ui(layer: str) -> None:
    forbidden = ["shou_cuo_guan_bao.ui", "shou_cuo_guan_bao.update_checker", "textual"]
    if layer == "utils":
        forbidden.append("shou_cuo_guan_bao.service")
    for path in (PACKAGE / layer).rglob("*.py"):
        for name in _imports(path):
            assert not any(
                name == prefix or name.startswith(prefix + ".") for prefix in forbidden
            ), (path, name)


def test_application_update_policy_does_not_import_ui_or_service() -> None:
    imports = _imports(PACKAGE / "update_checker.py")
    assert "shou_cuo_guan_bao.utils.io_github_release" in imports
    for name in imports:
        assert not any(
            name == prefix or name.startswith(prefix + ".")
            for prefix in ["shou_cuo_guan_bao.ui", "shou_cuo_guan_bao.service", "textual"]
        )


def test_textual_imports_application_policy_and_shared_dto() -> None:
    imports = _imports(PACKAGE / "ui" / "textual" / "textual_app.py")
    assert "shou_cuo_guan_bao.update_checker.check_latest_release" in imports
    assert "shou_cuo_guan_bao.update_checker.GITHUB_REPO" in imports
    assert "shou_cuo_guan_bao.utils.io_github_release.UpdateInfo" in imports


def test_explicit_textual_entrypoint_calls_main(monkeypatch: pytest.MonkeyPatch) -> None:
    calls: list[None] = []
    stub = ModuleType("shou_cuo_guan_bao.ui.textual.textual_app")
    monkeypatch.setattr(stub, "main", lambda: calls.append(None), raising=False)
    monkeypatch.setitem(sys.modules, stub.__name__, stub)
    runpy.run_module("shou_cuo_guan_bao.ui.textual", run_name="__main__")
    assert calls == [None]


def test_old_frontend_entrypoints_are_removed() -> None:
    assert not (PACKAGE / "ui" / "__main__.py").exists()
    assert not (PACKAGE / "ui" / "textual_app.py").exists()
    assert not (PACKAGE / "ui" / "update_checker.py").exists()


def test_packaging_uses_explicit_textual_entrypoint() -> None:
    config = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    assert config["project"]["scripts"]["fin-config-calc"] == (
        "shou_cuo_guan_bao.ui.textual.textual_app:main"
    )
    assert config["tool"]["hatch"]["build"]["targets"]["wheel"]["packages"] == [
        "src/shou_cuo_guan_bao"
    ]
    tree = ast.parse((ROOT / "fin-config-calc.spec").read_text(encoding="utf-8"))
    analysis = next(
        node
        for node in ast.walk(tree)
        if isinstance(node, ast.Call)
        and isinstance(node.func, ast.Name)
        and node.func.id == "Analysis"
    )
    assert ast.literal_eval(analysis.args[0]) == ["src/shou_cuo_guan_bao/ui/textual/__main__.py"]

import sys
from importlib.metadata import version
from pathlib import Path

from PyInstaller.utils.hooks import collect_data_files, collect_submodules, copy_metadata


# 版本来自已安装的包元数据，修改 pyproject.toml 后需重新 pip install -e .
app_version = version("fin-config-calc")
hidden_imports = collect_submodules("shou_cuo_guan_bao")
data_files = collect_data_files(
    "shou_cuo_guan_bao",
    includes=["ui/user_guide.html"],
) + copy_metadata("fin-config-calc")
conda_bin_dir = Path(sys.prefix) / "Library" / "bin"
required_dlls = [
    conda_bin_dir / "libexpat.dll",
    *sorted(conda_bin_dir.glob("libcrypto*.dll")),
    *sorted(conda_bin_dir.glob("libssl*.dll")),
]
binary_files = [(str(dll_path), ".") for dll_path in required_dlls]

analysis = Analysis(
    ["src/shou_cuo_guan_bao/ui/__main__.py"],
    pathex=["src"],
    binaries=binary_files,
    datas=data_files,
    hiddenimports=hidden_imports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "beartype",
        "certifi",
        "charset_normalizer",
        "cryptography",
        "duckdb",
        "fastparquet",
        "numpy",
        "oss2",
        "pandas",
        "pydantic",
        "pytest",
        "requests",
        "setuptools",
        "xlsxwriter",
    ],
    noarchive=False,
    optimize=0,
)
python_archive = PYZ(analysis.pure)

executable = EXE(
    python_archive,
    analysis.scripts,
    analysis.binaries,
    analysis.datas,
    [],
    name=f"shou-cuo-guan-bao-v{app_version}",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=True,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
)
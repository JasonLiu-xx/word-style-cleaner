# -*- mode: python ; coding: utf-8 -*-
import sys
from pathlib import Path

from PyInstaller.utils.hooks import collect_dynamic_libs


datas = [("templates", "templates"), ("static", "static")]
binaries = collect_dynamic_libs("lxml")

# Conda builds link Python and lxml extensions to DLLs in <prefix>/Library/bin.
# Resolve from the active interpreter instead of a developer-specific absolute path.
conda_bin = Path(sys.prefix) / "Library" / "bin"
runtime_dll_names = [
    "libxml2.dll",
    "libxslt.dll",
    "libexslt.dll",
    "zlib.dll",
    "zlib-ng2.dll",
    "libmpdec-4.dll",
    "libcrypto-3-x64.dll",
    "libssl-3-x64.dll",
    "libexpat.dll",
    "ffi.dll",
    "ffi-7.dll",
    "ffi-8.dll",
    "liblzma.dll",
    "libbz2.dll",
    "LIBBZ2.dll",
]
seen_binaries = {Path(source).name.casefold() for source, _target in binaries}
for dll_name in runtime_dll_names:
    dll_path = conda_bin / dll_name
    if dll_path.is_file() and dll_path.name.casefold() not in seen_binaries:
        binaries.append((str(dll_path), "."))
        seen_binaries.add(dll_path.name.casefold())

hiddenimports = [
    "flask",
    "flask.json",
    "jinja2",
    "jinja2.ext",
    "lxml.etree",
    "lxml._elementpath",
]

a = Analysis(
    ["app.py"],
    pathex=[],
    binaries=binaries,
    datas=datas,
    hiddenimports=hiddenimports,
    hookspath=[],
    hooksconfig={},
    runtime_hooks=[],
    excludes=[
        "tkinter",
        "matplotlib",
        "numpy",
        "pandas",
        "scipy",
        "PIL",
        "docx",
        "cryptography",
        "bcrypt",
        "paramiko",
        "PyQt5",
        "PyQt6",
        "IPython",
        "jupyter",
        "notebook",
        "sphinx",
        "black",
        "yapf",
        "pylint",
        "pytest",
        "zmq",
    ],
    noarchive=False,
    optimize=1,
)

pyz = PYZ(a.pure)

exe = EXE(
    pyz,
    a.scripts,
    a.binaries,
    a.datas,
    [],
    name="Word样式清理工具",
    debug=False,
    bootloader_ignore_signals=False,
    strip=False,
    upx=True,
    upx_exclude=[],
    runtime_tmpdir=None,
    console=False,
    disable_windowed_traceback=False,
    argv_emulation=False,
    target_arch=None,
    codesign_identity=None,
    entitlements_file=None,
    icon=None,
)

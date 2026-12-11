"""Build the Windows app folder with PyInstaller (onedir).

onedir (not onefile) keeps startup fast and avoids the "unpack to temp on every
launch" behaviour that trips antivirus heuristics. UPX is disabled for the same
reason. Icon + version resource are embedded from app.ico / version_info.txt.
"""
import sys
from pathlib import Path

import PyInstaller.__main__

HERE = Path(__file__).parent

# Drag & drop silently degrades to a plain window when tkinterdnd2 is missing
# from the build environment, so fail loudly instead of shipping a broken build.
try:
    import tkinterdnd2  # noqa: F401
except ImportError:
    raise SystemExit(
        "build env is missing tkinterdnd2; run: pip install tkinterdnd2 (否则拖拽会失效)"
    )
try:
    import openpyxl  # noqa: F401
except ImportError:
    raise SystemExit("build env is missing openpyxl; run: pip install openpyxl")

APP = str(HERE / "app.py")
ICON = str(HERE / "app.ico")
VERSION_FILE = str(HERE / "version_info.txt")

args = [
    APP,
    "--onedir",
    "--windowed",
    "--noupx",
    "--clean",
    "--noconfirm",
    "--name", "单元格字符检测工具",
    "--icon", ICON,
    "--version-file", VERSION_FILE,
    "--add-data", f"{ICON};.",   # so the window can use the same icon at runtime
    "--collect-all", "tkinterdnd2",  # bundles the tkdnd binaries/data used for drag & drop
    "--distpath", str(HERE / "dist"),
    "--workpath", str(HERE / "build"),
    "--specpath", str(HERE),
    "--exclude-module", "numpy",
    "--exclude-module", "pandas",
    "--exclude-module", "matplotlib",
    "--exclude-module", "PIL",
    "--exclude-module", "workbooklens",
    "--exclude-module", "typer",
    "--exclude-module", "rich",
]

if getattr(sys, "frozen", False):
    print("already frozen")
else:
    PyInstaller.__main__.run(args)

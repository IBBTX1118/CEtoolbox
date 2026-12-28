"""CE Design Review Checklist Workbench package."""

import sys
from pathlib import Path

_version_file = Path(__file__).with_name("VERSION")
if not _version_file.is_file() and getattr(sys, "frozen", False):
    _version_file = Path(getattr(sys, "_MEIPASS", Path(sys.executable).resolve().parent)) / "VERSION"
__version__ = _version_file.read_text(encoding="utf-8-sig").strip()

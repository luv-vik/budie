"""Budie no-console launcher.

Double-click this file (or associate ``.pyw`` with ``pythonw.exe``) to launch
the overlay without a console window. Ensures the workspace root is on
``sys.path`` and prompts for user consent before installing missing packages.
"""

from __future__ import annotations

import sys
from pathlib import Path

ROOT = Path(__file__).resolve().parent
SRC = ROOT / "src"
if str(ROOT) not in sys.path:
    sys.path.insert(0, str(ROOT))
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))


def main() -> int:
    from src.bootstrap import ensure_dependencies  # noqa: WPS433

    if not ensure_dependencies(root_dir=ROOT):
        return 1
    from src.main import main as _app_main  # noqa: WPS433

    return _app_main()


if __name__ == "__main__":
    sys.exit(main())

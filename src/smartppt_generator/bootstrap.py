from __future__ import annotations

import sys
from pathlib import Path


def bootstrap_vendor_path() -> None:
    """Adds a local vendor directory to sys.path when available."""
    project_root = Path(__file__).resolve().parents[2]
    vendor_dir = project_root / "vendor_lib"
    if vendor_dir.exists():
        vendor_path = str(vendor_dir)
        if vendor_path not in sys.path:
            sys.path.insert(0, vendor_path)

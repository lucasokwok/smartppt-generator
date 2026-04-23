from __future__ import annotations

from .gui import SmartPPTApp


def main() -> int:
    app = SmartPPTApp()
    return app.run()

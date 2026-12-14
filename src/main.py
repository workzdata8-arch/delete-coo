from __future__ import annotations

import os
import sys

if getattr(sys, "frozen", False):
    BASE_DIR = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
else:
    BASE_DIR = os.path.dirname(os.path.abspath(__file__))

if BASE_DIR not in sys.path:
    sys.path.insert(0, BASE_DIR)

from app_gui import DeleteCooApp


def main() -> None:
    app = DeleteCooApp()
    app.mainloop()


if __name__ == "__main__":
    main()

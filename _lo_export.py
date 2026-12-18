# -*- coding: utf-8 -*-
"""兼容旧入口：实际实现位于 src/northbound_xlsx2pdf/lo_export.py。"""

import sys
from pathlib import Path

_SRC = Path(__file__).resolve().parent / "src"
if str(_SRC) not in sys.path:
    sys.path.insert(0, str(_SRC))

from northbound_xlsx2pdf.lo_export import *  # noqa: F401,F403,E402
from northbound_xlsx2pdf.lo_export import main  # noqa: E402

if __name__ == "__main__":
    main()

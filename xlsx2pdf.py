#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""源码目录/发布压缩包入口（兼容旧用法）；实际实现位于 src/northbound_xlsx2pdf/（PyPI 包名 northbound-xlsx2pdf）。"""

import sys
from pathlib import Path

_SRC = Path(__file__).resolve().parent / "src"
if str(_SRC) not in sys.path:
    sys.path.insert(0, str(_SRC))

from northbound_xlsx2pdf.cli import main  # noqa: E402

if __name__ == "__main__":
    sys.exit(main())

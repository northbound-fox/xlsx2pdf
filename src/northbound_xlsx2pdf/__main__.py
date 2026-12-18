# -*- coding: utf-8 -*-
"""支持 ``python -m northbound_xlsx2pdf``。"""

import sys

from .cli import main

if __name__ == "__main__":
    sys.exit(main())

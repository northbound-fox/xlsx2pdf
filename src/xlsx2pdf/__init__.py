# -*- coding: utf-8 -*-
"""xlsx2pdf —— 把 Excel 工作簿按工作表拆分导出为 PDF 并合并。

命令行入口：``xlsx2pdf`` 或 ``python -m xlsx2pdf``。
Python API 示例::

    from xlsx2pdf import convert

    report = convert("报表.xlsx", output="报表.pdf", sheets=["1", "3-5"])
    print(report["merged"]["path"])
"""

__version__ = "1.1.1"

from .cli import Xlsx2PdfError, convert  # noqa: E402

__all__ = ["__version__", "convert", "Xlsx2PdfError"]

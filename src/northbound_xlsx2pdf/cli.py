#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""
xlsx2pdf.py —— 把 Excel 工作簿按工作表拆分导出为 PDF，再合并成一份完整 PDF。

引擎：LibreOffice（headless + UNO），不依赖 Microsoft Office。
合并：pypdf。

典型用法
--------
    # 最简：每个可见工作表一个 PDF，并合并为 <原名>_合并.pdf
    python xlsx2pdf.py 报表.xlsx

    # 指定输出、只导部分工作表、每表缩放到一页宽、横向
    python xlsx2pdf.py 报表.xlsx -o 输出.pdf --sheets "封面,明细,汇总" --fit width --landscape force

    # 只拆分不合并：在 ./拆分输出/ 下得到每表一个 PDF
    python xlsx2pdf.py 报表.xlsx --no-merge --outdir 拆分输出

    # 每张表缩放到一页纸内，2cm 页边距，页宽居中
    python xlsx2pdf.py 报表.xlsx --fit both --margin 2 --center

    # 一次转换多个文件（默认自动并发，最多 4 路）
    python xlsx2pdf.py 一月.xlsx 二月.xlsx 三月.xlsx

    # 固定两路并发（内存紧张时用），或强制逐个转换
    python xlsx2pdf.py *.xlsx --jobs 2
    python xlsx2pdf.py *.xlsx --jobs 1

    # 批量目录 + 按序号选表 + 页码/水印 + 导出报告（水印需 pip install pymupdf）
    python xlsx2pdf.py 计价表目录 --recursive --sheets 1,3-5 --skip-empty \
        --page-number --watermark "内部资料" --report 报告目录

    # 用配置文件保存常用参数与分表页面覆盖
    python xlsx2pdf.py 报表.xlsx --config 报表.json

依赖
----
    pip install pypdf openpyxl
    pip install pymupdf      # 可选：仅页眉/页脚/页码/水印需要
    本机需安装 LibreOffice（自动探测安装路径）
"""

import argparse
import datetime as _datetime
import io
import json
import os
import re
import shutil
import socket
import subprocess
import sys
import tempfile
import threading
import time
import zipfile
from pathlib import Path


def _configure_stdio_safely():
    """避免非中文 Windows（cp1252 等）直接调用 CLI/API 打印中文时抛 UnicodeEncodeError。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            if stream is not None and hasattr(stream, "reconfigure"):
                stream.reconfigure(errors="replace")
        except Exception:
            pass


_configure_stdio_safely()

try:
    from . import __version__, wps_fonts as _wps_fonts
except ImportError:  # 兼容直接按脚本路径运行
    import wps_fonts as _wps_fonts
    __version__ = "1.3.0"

PACKAGE_DIR = Path(__file__).resolve().parent
EXPORTER = PACKAGE_DIR / "lo_export.py"

SOFFICE_CANDIDATES = [
    r"C:\Program Files\LibreOffice\program\soffice.exe",
    r"C:\Program Files (x86)\LibreOffice\program\soffice.exe",
    r"C:\Program Files\LibreOffice 7\program\soffice.exe",
    "/Applications/LibreOffice.app/Contents/MacOS/soffice",
    "/opt/homebrew/bin/soffice",
    "/usr/local/bin/soffice",
    "/usr/bin/soffice",
    "/usr/lib/libreoffice/program/soffice",
    "/usr/lib64/libreoffice/program/soffice",
    "/snap/bin/libreoffice",
    "/snap/bin/soffice",
]


# --------------------------------------------------------------------------- #
# 环境探测
# --------------------------------------------------------------------------- #
def find_soffice():
    for path in SOFFICE_CANDIDATES:
        if os.path.isfile(path):
            return path
    found = shutil.which("soffice") or shutil.which("libreoffice")
    if found:
        return found
    raise SystemExit(
        "未找到 LibreOffice。请先安装：https://www.libreoffice.org/download/\n"
        "（安装后重新运行本脚本即可，无需额外配置）"
    )


def find_lo_python(soffice_path):
    """优先用 LibreOffice 自带的 python；Debian/Ubuntu 等改用系统 python3 + python3-uno。"""
    program_dir = Path(soffice_path).parent
    for name in ("python.exe", "python"):
        candidate = program_dir / name
        if candidate.is_file():
            return str(candidate)
    # Linux 发行版打包的 LibreOffice 通常不带内置 python，而是提供 python3-uno。
    # 即使 PATH 里优先是虚拟环境/setup-python，也继续探测系统自带的 python3。
    candidates = [shutil.which("python3"), shutil.which("python"),
                  "/usr/bin/python3", "/usr/local/bin/python3", "/usr/bin/python"]
    seen = set()
    for found in candidates:
        if not found or found in seen:
            continue
        seen.add(found)
        try:
            probe = subprocess.run(
                [found, "-c", "import uno"],
                stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, timeout=15,
            )
            if probe.returncode == 0:
                return found
        except Exception:
            continue
    raise SystemExit(
        "未找到带 uno 模块的 Python 解释器（%s）。\n"
        "Windows/macOS 官方 LibreOffice 自带 python；Debian/Ubuntu 请安装 python3-uno。"
        % program_dir
    )


def free_port():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def wait_port(port, timeout=60.0):
    deadline = time.time() + timeout
    while time.time() < deadline:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.settimeout(1.0)
            if s.connect_ex(("127.0.0.1", port)) == 0:
                return True
        time.sleep(0.3)
    return False


def upgrade_xls_to_xlsx(soffice, src, timeout=300):
    """用独立 LibreOffice 把老格式 .xls 临时另存为 .xlsx，返回 (xlsx 路径, 临时目录)。"""
    workdir = Path(tempfile.mkdtemp(prefix="xlsx2pdf_xls_"))
    profile = Path(tempfile.mkdtemp(prefix="lo_xls_profile_"))
    target = workdir / (src.stem + ".xlsx")
    cmd = [
        soffice, "--headless", "--invisible", "--nologo", "--nodefault",
        "--norestore", "--nofirststartwizard",
        "-env:UserInstallation=%s" % profile.as_uri(),
        "--convert-to", "xlsx", "--outdir", str(workdir), str(src),
    ]
    try:
        subprocess.run(
            cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
            timeout=max(30, min(int(timeout), 600)), check=False,
        )
    except subprocess.TimeoutExpired:
        shutil.rmtree(profile, ignore_errors=True)
        shutil.rmtree(workdir, ignore_errors=True)
        raise SystemExit("把 .xls 转为临时 .xlsx 超时：%s" % src)
    finally:
        shutil.rmtree(profile, ignore_errors=True)
    if not target.is_file():
        candidates = sorted(workdir.glob("*.xlsx"))
        if candidates:
            target = candidates[0]
    if not target.is_file():
        shutil.rmtree(workdir, ignore_errors=True)
        raise SystemExit(
            "无法将 .xls 另存为 .xlsx（文件可能已加密或损坏）：%s" % src
        )
    return target, workdir


def start_shared_soffice(soffice=None, timeout=90.0):
    """启动一个可跨多个工作簿复用的 LibreOffice 实例，返回 (proc, port, profile)。"""
    soffice = soffice or find_soffice()
    profile = Path(tempfile.mkdtemp(prefix="lo_shared_profile_"))
    port = free_port()
    cmd = [
        soffice, "--headless", "--invisible", "--nologo", "--nodefault",
        "--norestore", "--nofirststartwizard",
        "-env:UserInstallation=%s" % profile.as_uri(),
        "--accept=socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext" % port,
    ]
    proc = subprocess.Popen(
        cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, close_fds=True,
    )
    if not wait_port(port, timeout=timeout):
        stop_shared_soffice(proc, profile)
        raise SystemExit("共享 LibreOffice 启动超时（端口 %d 未就绪）。" % port)
    return proc, port, profile


def stop_shared_soffice(proc, profile=None):
    if proc is not None:
        try:
            proc.terminate()
            proc.wait(timeout=15)
        except Exception:
            try:
                proc.kill()
            except Exception:
                pass
    if profile:
        shutil.rmtree(profile, ignore_errors=True)


def parse_page_range(spec, total):
    """解析 1 起始的页码范围（如 "1-3,5"、"-2"、"3-"），返回 0 起始页索引列表。"""
    total = int(total)
    text = str(spec or "").strip()
    if not text:
        return list(range(total))
    if total <= 0:
        raise ValueError("PDF 没有页面")
    chosen = []
    seen = set()
    tokens = [t.strip() for t in re.split(r"[,，]", text) if t.strip()]
    if not tokens:
        raise ValueError("页码表达式为空")
    for tok in tokens:
        match = re.fullmatch(r"(\d*)\s*-\s*(\d*)", tok)
        if match:
            if not match.group(1) and not match.group(2):
                raise ValueError("无效页码范围：%s" % spec)
            a = int(match.group(1) or 1)
            b = int(match.group(2) or total)
            if a > b:
                a, b = b, a
            a = max(1, a)
            b = min(total, b)
            for p in range(a, b + 1):
                if p not in seen:
                    seen.add(p)
                    chosen.append(p - 1)
        elif tok.isdigit():
            p = int(tok)
            if 1 <= p <= total and p not in seen:
                seen.add(p)
                chosen.append(p - 1)
        else:
            raise ValueError("无效页码范围：%s" % spec)
    if not chosen:
        raise ValueError("页码范围 %r 超出 PDF 总页数 %d" % (spec, total))
    return chosen


def trim_pdf_pages(pdf_path, spec):
    """按页码范围裁剪单表 PDF（就地覆盖）；返回保留页数。"""
    from pypdf import PdfReader, PdfWriter

    reader = PdfReader(str(pdf_path))
    total = len(reader.pages)
    indices = parse_page_range(spec, total)
    if indices == list(range(total)):
        return total
    writer = PdfWriter()
    for i in indices:
        writer.add_page(reader.pages[i])
    try:
        if reader.metadata:
            writer.add_metadata({
                str(k): str(v) for k, v in reader.metadata.items() if v is not None
            })
    except Exception:
        pass
    tmp = str(pdf_path) + ".pages.tmp.pdf"
    with open(tmp, "wb") as fh:
        writer.write(fh)
    try:
        writer.close()
    except Exception:
        pass
    os.replace(tmp, str(pdf_path))
    return len(indices)


def apply_page_ranges(args, items):
    """对每个成功导出的分表 PDF 应用全局 / 分表覆盖的 page_range。"""
    overrides = getattr(args, "sheet_overrides", None) or {}
    default_spec = getattr(args, "page_range", None)
    for item in items:
        if not item.get("pdf") or not os.path.exists(item["pdf"]):
            continue
        patch = overrides.get(item["sheet"]) if isinstance(overrides, dict) else None
        spec = patch.get("page_range") if isinstance(patch, dict) else None
        if not spec:
            spec = default_spec
        if not spec:
            continue
        try:
            kept = trim_pdf_pages(item["pdf"], spec)
            item["bytes"] = os.path.getsize(item["pdf"])
            item["page_range"] = spec
            print("  [页码] %s 保留 %d 页（范围 %s）" % (item["sheet"], kept, spec))
        except Exception as exc:  # noqa: BLE001
            item["pdf"] = None
            item["error"] = "页码范围处理失败：%s" % exc


# --------------------------------------------------------------------------- #
# 源文件预读（只读，不修改源文件）
# --------------------------------------------------------------------------- #
ERROR_LITERALS = {
    "#NAME?", "#REF!", "#VALUE!", "#DIV/0!", "#N/A", "#NUM!", "#NULL!", "#SPILL!", "#CALC!",
}


def _formula_text(value):
    """从单元格值里取出公式文本；不是公式则返回 None。

    普通公式是 str；**数组公式**（`<f t="array">`）在 openpyxl 里是
    ArrayFormula 对象，公式文本在 `.text` 上。早期版本只认 str，
    导致数组公式的缓存值整批被漏掉——WPS 写的 `{=EVALUATE(D6)}` 正是数组公式，
    表现为"缓存值回填明明开着，PDF 里却还是满页 #NAME?"。
    """
    if isinstance(value, str):
        return value if value.startswith("=") else None
    text = getattr(value, "text", None)
    if isinstance(text, str) and text.startswith("="):
        return text
    return None


def _excel_serial(value):
    """把 openpyxl 读出的日期/时间缓存值换算为 Excel 序列数，保留单元格日期格式。"""
    if isinstance(value, _datetime.datetime):
        if value.tzinfo is not None:
            value = value.replace(tzinfo=None)
        delta = value - _datetime.datetime(1899, 12, 30)
        return delta.days + (delta.seconds + delta.microseconds / 1e6) / 86400.0
    if isinstance(value, _datetime.date):
        return float((value - _datetime.date(1899, 12, 30)).days)
    if isinstance(value, _datetime.time):
        if value.tzinfo is not None:
            value = value.replace(tzinfo=None)
        return (value.hour * 3600 + value.minute * 60 + value.second
                + value.microsecond / 1e6) / 86400.0
    if isinstance(value, _datetime.timedelta):
        return value.total_seconds() / 86400.0
    raise TypeError("不支持的时间类型：%r" % (type(value),))


def analyze_source(src):
    """一次打开源文件，同时拿到"打印标题行设置"和"公式缓存值"。

    原来这两个信息各开一次工作簿（共 3 次 load），这里合并成 2 次
    （公式视图 + 数值视图各一次），大文件能省下一半的预读时间。

    返回 (titles, cache, font_overrides)：
      titles = {工作表名: 是否设置了打印标题行}
      cache  = {工作表名: [[row0, col0, value, kind], ...]}，kind 为 n/s/b
      font_overrides = {"symbol": {...}, "asian": {...}}：
        symbol = 符号字体被误用于中文/符号的单元格（全槽位纠偏）
        asian  = 西文字体承载中文的单元格（只改亚洲字体槽位）
    无法读取时返回 ({}, {}, {"symbol": {}, "asian": {}})。
    """
    if src.suffix.lower() not in (".xlsx", ".xlsm"):
        return {}, {}, {"symbol": {}, "asian": {}}
    try:
        from openpyxl import load_workbook
    except ImportError:
        return {}, {}, {"symbol": {}, "asian": {}}

    try:
        wb_formula = load_workbook(src, data_only=False)
        wb_value = load_workbook(src, data_only=True)
    except Exception:
        return {}, {}, {"symbol": {}, "asian": {}}

    titles = {}
    cache = {}
    symbol_overrides = {}
    asian_overrides = {}
    try:
        for ws in wb_formula.worksheets:
            try:
                titles[ws.title] = bool(ws.print_title_rows)
            except Exception:
                titles[ws.title] = False

            if ws.title not in wb_value.sheetnames:
                continue
            ws_val = wb_value[ws.title]
            items = []
            for row in ws.iter_rows():
                for cell in row:
                    if _formula_text(cell.value) is None:
                        continue
                    cached = ws_val[cell.coordinate].value
                    if cached is None:
                        continue
                    if isinstance(cached, bool):
                        items.append([cell.row - 1, cell.column - 1, bool(cached), "b"])
                    elif isinstance(cached, (int, float)):
                        items.append([cell.row - 1, cell.column - 1, float(cached), "n"])
                    elif isinstance(cached, (
                        _datetime.datetime, _datetime.date, _datetime.time, _datetime.timedelta,
                    )):
                        items.append([cell.row - 1, cell.column - 1,
                                      float(_excel_serial(cached)), "n"])
                    elif isinstance(cached, str):
                        if cached.strip() in ERROR_LITERALS:
                            continue
                        items.append([cell.row - 1, cell.column - 1, cached, "s"])
            if items:
                cache[ws.title] = items
        # 符号字体误用 + 西文字体承载中文的单元格
        for ws in wb_formula.worksheets:
            sym_hits = []
            asian_hits = []
            for row in ws.iter_rows():
                for cell in row:
                    val = cell.value
                    if isinstance(val, str) and not val.startswith("="):
                        fname = cell.font.name if cell.font is not None else None
                        if _wps_fonts.needs_cjk_override(val, fname):
                            sym_hits.append([cell.row - 1, cell.column - 1])
                        elif _wps_fonts.needs_asian_override(val, fname):
                            asian_hits.append([cell.row - 1, cell.column - 1])
            if sym_hits:
                symbol_overrides[ws.title] = sym_hits
            if asian_hits:
                asian_overrides[ws.title] = asian_hits
    finally:
        for wb in (wb_formula, wb_value):
            try:
                wb.close()
            except Exception:
                pass
    return titles, cache, {"symbol": symbol_overrides, "asian": asian_overrides}


# --------------------------------------------------------------------------- #
# 导出后检查：Excel 错误值（#NAME? 等）
# --------------------------------------------------------------------------- #
ERROR_RE = re.compile(r"#(NAME\?|REF!|VALUE!|DIV/0!|N/A|NUM!|NULL!|SPILL!)")


def scan_pdf_errors(pdf_path):
    """返回 {页码: [错误值...]}，用于发现公式未被正确计算的单元格。"""
    try:
        from pypdf import PdfReader

        reader = PdfReader(str(pdf_path))
    except Exception:
        return {}
    found = {}
    for idx, page in enumerate(reader.pages, start=1):
        try:
            text = page.extract_text() or ""
        except Exception:
            continue
        errs = sorted(set(ERROR_RE.findall(text)))
        if errs:
            found[idx] = ["#" + e for e in errs]
    return found


def print_error_report(report):
    if not report:
        return
    print("\n注意：以下工作表的 PDF 中含有 Excel 错误值：")
    for sheet, pages in report.items():
        detail = "，".join(
            "第%d页 %s" % (p, " ".join(errs)) for p, errs in sorted(pages.items())
        )
        print("    - %-24s %s" % (sheet, detail))
    print("  常见原因：VBA 自定义函数、Excel 结构化引用（表[列]）、外部工作簿链接、")
    print("  加载项函数——这些 LibreOffice 无法计算。本工具默认保留 Excel 已算好的")
    print("  缓存结果；若这里仍报错，说明源文件公式本身在 Excel 中即为错误值。")


# --------------------------------------------------------------------------- #
# PDF 字体审计（Type3 / 未嵌入 / 缺 ToUnicode）
# --------------------------------------------------------------------------- #
def _font_descriptor(font_obj):
    try:
        desc = font_obj.get("/FontDescriptor")
        if desc is not None:
            return desc.get_object()
        if "/DescendantFonts" in font_obj:
            arr = font_obj["/DescendantFonts"].get_object()
            if arr and len(arr) > 0:
                child = arr[0].get_object()
                desc = child.get("/FontDescriptor")
                if desc is not None:
                    return desc.get_object()
    except Exception:
        return None
    return None


def _font_is_embedded(font_obj):
    desc = _font_descriptor(font_obj)
    if desc is None:
        return False
    return any(k in desc for k in ("/FontFile", "/FontFile2", "/FontFile3"))


def audit_pdf_fonts(pdf_path):
    """返回 {页码: {"type3": [...], "not_embedded": [...], "no_tounicode": [...]}}。"""
    try:
        from pypdf import PdfReader
    except Exception:
        return {}
    try:
        reader = PdfReader(str(pdf_path))
    except Exception:
        return {}
    result = {}
    for idx, page in enumerate(reader.pages, start=1):
        try:
            resources = page.get("/Resources")
            if resources is None:
                continue
            resources = resources.get_object()
            fonts = resources.get("/Font")
            if fonts is None:
                continue
            fonts = fonts.get_object()
        except Exception:
            continue
        type3, not_emb, no_uni = set(), set(), set()
        try:
            items = list(fonts.items())
        except Exception:
            continue
        for key, ref in items:
            try:
                fo = ref.get_object()
                subtype = str(fo.get("/Subtype", ""))
                base = fo.get("/BaseFont")
                label = str(base) if base else str(key)
                if "Type3" in subtype:
                    type3.add(label)
                    continue
                if not _font_is_embedded(fo):
                    not_emb.add(label)
                if "/ToUnicode" not in fo:
                    no_uni.add(label)
            except Exception:
                continue
        issues = {}
        if type3:
            issues["type3"] = sorted(type3)
        if not_emb:
            issues["not_embedded"] = sorted(not_emb)
        if no_uni:
            issues["no_tounicode"] = sorted(no_uni)
        if issues:
            result[idx] = issues
    return result


def print_font_report(report):
    if not report:
        return
    labels = {
        "type3": "Type3 字体",
        "not_embedded": "字体未嵌入",
        "no_tounicode": "缺 ToUnicode（复制文本可能乱码）",
    }
    print("\n注意：以下 PDF 存在字体嵌入风险：")
    for sheet, pages in report.items():
        detail = []
        for p, issue in sorted(pages.items()):
            for key in ("type3", "not_embedded", "no_tounicode"):
                if issue.get(key):
                    detail.append("第%d页 %s: %s" % (p, labels[key], " ".join(issue[key])))
        print("    - %-24s %s" % (sheet, "；".join(detail)))
    print("  常见原因：系统缺少源文件使用的中文字体，LibreOffice 只能用替代字体或 Type3 字形。")
    print("  可安装对应字体，或用 --font-map \"原字体=目标字体\" 指定替代后重新导出。")


# --------------------------------------------------------------------------- #
# PDF 叠印：页眉 / 页脚 / 页码 / 水印（可选依赖 pymupdf）
# --------------------------------------------------------------------------- #
def _load_pymupdf():
    try:
        import pymupdf
        return pymupdf
    except ImportError:
        try:
            import fitz
            return fitz
        except ImportError:
            return None


def has_stamp_options(args):
    return bool(
        getattr(args, "header", None)
        or getattr(args, "footer", None)
        or getattr(args, "page_number", False)
        or getattr(args, "watermark", None)
        or getattr(args, "watermark_image", None)
    )


def ensure_stamp_lib():
    mod = _load_pymupdf()
    if mod is None:
        raise SystemExit(
            "使用 --header / --footer / --page-number / --watermark / --watermark-image "
            "需要可选依赖 pymupdf：\n  pip install pymupdf"
        )
    return mod


def format_stamp_text(tpl, page, pages, file_label):
    return (
        str(tpl)
        .replace("{page}", str(page))
        .replace("{pages}", str(pages))
        .replace("{file}", str(file_label))
    )


def _faded_image_pixmap(fitz, image_path, opacity):
    """读取图片为 RGBA Pixmap 并按 opacity 统一衰减 alpha。"""
    try:
        pix = fitz.Pixmap(str(image_path))
        if pix.colorspace != fitz.csRGB:
            pix = fitz.Pixmap(fitz.csRGB, pix)
    except Exception as exc:  # noqa: BLE001
        raise SystemExit("无法读取水印图片：%s（%s）" % (image_path, exc))
    w, h = pix.width, pix.height
    alpha_max = max(0, min(255, int(round(255 * float(opacity)))))
    if pix.alpha:
        samples = bytearray(pix.samples)
        samples[3::4] = bytes(
            min(255, int(v * alpha_max / 255)) for v in pix.samples[3::4]
        )
        return fitz.Pixmap(fitz.csRGB, w, h, bytes(samples), True)
    data = pix.samples
    if pix.n != 3:
        raise SystemExit("水印图片颜色空间不受支持：%s" % image_path)
    out = bytearray(w * h * 4)
    out[0::4] = data[0::3]
    out[1::4] = data[1::3]
    out[2::4] = data[2::3]
    out[3::4] = bytes([alpha_max]) * (w * h)
    return fitz.Pixmap(fitz.csRGB, w, h, bytes(out), True)


def stamp_pdf(pdf_path, header=None, footer=None, page_number=False,
              watermark=None, opacity=0.12, angle=45, file_label="",
              watermark_image=None, image_opacity=0.15, image_scale=0.4):
    """在 PDF 每页叠加页眉、页脚、页码、斜向文字水印与居中图片水印（就地保存）。"""
    fitz = ensure_stamp_lib()
    image_path = None
    if watermark_image:
        image_path = Path(watermark_image).expanduser()
        if not image_path.is_file():
            raise SystemExit("找不到水印图片：%s" % image_path)
    image_pix = None
    if image_path is not None:
        image_pix = _faded_image_pixmap(fitz, image_path, image_opacity)
    pdf_path = str(pdf_path)
    doc = fitz.open(pdf_path)
    try:
        total = len(doc)
        font = fitz.Font("china-s")
        gray = (0.35, 0.35, 0.35)

        for idx, page in enumerate(doc, start=1):
            w, h = page.rect.width, page.rect.height
            if image_pix is not None:
                try:
                    scale = max(0.05, min(1.0, float(image_scale)))
                except Exception:
                    scale = 0.4
                rw = w * scale
                rh = rw * image_pix.height / float(image_pix.width or 1)
                if rh > h * 0.85:
                    rh = h * 0.85
                    rw = rh * image_pix.width / float(image_pix.height or 1)
                x0 = (w - rw) / 2.0
                y0 = (h - rh) / 2.0
                page.insert_image(
                    fitz.Rect(x0, y0, x0 + rw, y0 + rh),
                    pixmap=image_pix, overlay=True, keep_proportion=True,
                )
            if watermark:
                wm = format_stamp_text(watermark, idx, total, file_label)
                unit = font.text_length(wm, 1) or 1
                fs = min(68.0, (w * 0.72) / unit)
                fs = max(18.0, fs)
                tw = font.text_length(wm, fs)
                center = fitz.Point(w / 2.0, h / 2.0)
                writer = fitz.TextWriter(page.rect)
                writer.append(
                    (w / 2.0 - tw / 2.0, h / 2.0 + fs * 0.35), wm,
                    font=font, fontsize=fs,
                )
                writer.write_text(
                    page, color=(0.5, 0.5, 0.5), opacity=float(opacity),
                    morph=(center, fitz.Matrix(float(angle))),
                    overlay=True, render_mode=0,
                )
            marks = []
            if header:
                text = format_stamp_text(header, idx, total, file_label)
                tw = font.text_length(text, 9)
                marks.append((((w - tw) / 2.0, 26), text))
            if footer:
                text = format_stamp_text(footer, idx, total, file_label)
                tw = font.text_length(text, 9)
                x = 28 if page_number else (w - tw) / 2.0
                marks.append(((x, h - 24), text))
            if page_number:
                text = "第 %d 页 / 共 %d 页" % (idx, total)
                tw = font.text_length(text, 9)
                x = (w - 28 - tw) if footer else (w - tw) / 2.0
                marks.append(((x, h - 24), text))
            if marks:
                writer = fitz.TextWriter(page.rect)
                for pos, text in marks:
                    writer.append(pos, text, font=font, fontsize=9)
                writer.write_text(
                    page, color=gray, overlay=True, render_mode=0,
                )
        tmp = pdf_path + ".stamp.tmp.pdf"
        try:
            doc.subset_fonts(verbose=False)
        except Exception:
            pass
        doc.save(tmp, garbage=3, deflate=True)
    finally:
        doc.close()
    try:
        os.replace(tmp, pdf_path)
    except PermissionError:
        try:
            os.remove(tmp)
        except OSError:
            pass
        raise SystemExit(
            "页码/水印写入失败：目标 PDF 正被其他程序占用，请关闭后重试：\n  %s"
            % pdf_path
        )


def enhance_outputs(args, merged_path, items):
    """对合并文件与分表 PDF 分别叠加页眉页脚/页码/水印。"""
    if not has_stamp_options(args):
        return []
    ensure_stamp_lib()
    stamped = []
    label = getattr(args, "file_label", "") or ""
    opts = dict(
        header=getattr(args, "header", None),
        footer=getattr(args, "footer", None),
        page_number=bool(getattr(args, "page_number", False)),
        watermark=getattr(args, "watermark", None),
        opacity=getattr(args, "watermark_opacity", 0.12),
        angle=getattr(args, "watermark_angle", 45),
        file_label=label,
        watermark_image=getattr(args, "watermark_image", None),
        image_opacity=getattr(args, "watermark_image_opacity", 0.15),
        image_scale=getattr(args, "watermark_image_scale", 0.4),
    )
    if merged_path is not None and os.path.exists(str(merged_path)):
        stamp_pdf(str(merged_path), **opts)
        stamped.append(str(merged_path))
    if not getattr(args, "no_split", False):
        for item in items:
            pdf = item.get("pdf")
            if pdf and os.path.exists(pdf):
                stamp_pdf(pdf, **opts)
                stamped.append(pdf)
    return stamped


# --------------------------------------------------------------------------- #
# 批量目录展开 / 工作表列表 / 配置文件 / 导出报告
# --------------------------------------------------------------------------- #
EXCEL_EXTS = (".xlsx", ".xlsm", ".xls")

# 配置文件 options 中允许出现的键（与命令行 dest 一致，忽略连字符差异）
CONFIG_OPTION_KEYS = {
    "fit", "scale", "paper", "landscape", "margin", "center",
    "no_header_footer", "skip_hidden", "skip_empty", "no_merge",
    "no_bookmarks", "no_cache_fallback", "recalc", "open", "clean",
    "keep_temp", "jobs", "timeout", "sheets", "exclude_sheets",
    "font_map", "no_font_fix", "strict_fonts", "recursive",
    "header", "footer", "page_number", "watermark",
    "watermark_opacity", "watermark_angle", "watermark_image",
    "watermark_image_opacity", "watermark_image_scale",
    "no_split", "log_file", "page_range", "upgrade_xls",
    "reuse_soffice", "soffice_port",
}
SHEET_OVERRIDE_KEYS = (
    "fit", "scale", "paper", "landscape", "margin", "center",
    "no_header_footer", "page_range",
)


def load_config_file(path):
    """读取 JSON 配置，返回 (默认选项字典, 分表覆盖字典)。"""
    p = Path(path).expanduser()
    try:
        raw = json.loads(p.read_text(encoding="utf-8-sig"))
    except FileNotFoundError:
        raise SystemExit("找不到配置文件：%s" % p)
    except Exception as exc:  # noqa: BLE001
        raise SystemExit("配置文件读取失败：%s（%s）" % (p, exc))
    if not isinstance(raw, dict):
        raise SystemExit("配置文件顶层必须是 JSON 对象：%s" % p)

    opts = raw.get("options")
    if opts is None:
        opts = {k: v for k, v in raw.items() if k != "sheet_overrides"}
    if not isinstance(opts, dict):
        raise SystemExit("配置文件 options 必须是 JSON 对象：%s" % p)

    defaults = {}
    for raw_key, value in opts.items():
        key = str(raw_key).strip().replace("-", "_")
        if key not in CONFIG_OPTION_KEYS:
            print("  [提示] 配置文件忽略未知选项：%s" % raw_key)
            continue
        if key in ("sheets", "exclude_sheets") and isinstance(value, (list, tuple)):
            value = ",".join(str(x) for x in value)
        if key == "font_map":
            if isinstance(value, dict):
                value = ["%s=%s" % (a, b) for a, b in value.items()]
            elif isinstance(value, str):
                value = [value]
        defaults[key] = value

    so_raw = raw.get("sheet_overrides") or {}
    if not isinstance(so_raw, dict):
        raise SystemExit("配置文件 sheet_overrides 必须是 JSON 对象：%s" % p)
    sheet_overrides = {}
    for sheet, patch in so_raw.items():
        if not isinstance(patch, dict):
            raise SystemExit("sheet_overrides.%s 必须是 JSON 对象" % sheet)
        clean = {}
        for k, v in patch.items():
            key = str(k).strip().replace("-", "_")
            if key in SHEET_OVERRIDE_KEYS:
                clean[key] = v
            else:
                print("  [提示] 分表覆盖忽略未知选项：%s.%s" % (sheet, k))
        if clean:
            sheet_overrides[str(sheet)] = clean
    return defaults, sheet_overrides


def expand_inputs(items, recursive=False):
    """展开目录为 Excel 文件列表；自动跳过 ~$ 开头的 Office 临时/锁定文件。"""
    expanded = []
    seen = set()
    for raw in items:
        p = Path(raw).expanduser()
        if p.is_dir():
            pattern = "**/*" if recursive else "*"
            files = []
            for f in p.glob(pattern):
                if not f.is_file():
                    continue
                if f.suffix.lower() not in EXCEL_EXTS:
                    continue
                if f.name.startswith("~$"):
                    continue
                files.append(f)
            files.sort(key=lambda f: str(f).lower())
            if not files:
                print("  [提示] 目录里没有可转换的 Excel 文件：%s" % p)
            for f in files:
                resolved = str(f.resolve())
                if resolved not in seen:
                    seen.add(resolved)
                    expanded.append(resolved)
        else:
            key = str(p)
            if key not in seen:
                seen.add(key)
                expanded.append(raw)
    return expanded


def describe_sheets(src):
    """用 openpyxl 只读列出工作表信息（供 --list-sheets 使用）。"""
    p = Path(src).expanduser()
    if p.suffix.lower() not in (".xlsx", ".xlsm"):
        print("%s：仅支持 .xlsx/.xlsm 的工作表列表" % p.name)
        return False
    try:
        from openpyxl import load_workbook
    except ImportError:
        print("需要 openpyxl 才能列出工作表：pip install openpyxl")
        return False
    try:
        wb = load_workbook(p, read_only=True, data_only=True)
    except Exception as exc:  # noqa: BLE001
        print("无法读取 %s：%s" % (p, exc))
        return False
    try:
        print("\n工作表列表：%s" % p)
        print("  %-4s %-28s %-9s %-11s %s" % ("序号", "名称", "可见性", "尺寸(行×列)", "非空"))
        for idx, ws in enumerate(wb.worksheets, start=1):
            nonempty = False
            try:
                for row in ws.iter_rows(values_only=True):
                    if any(v is not None and str(v).strip() != "" for v in row):
                        nonempty = True
                        break
            except Exception:
                pass
            try:
                rows, cols = ws.max_row or 0, ws.max_column or 0
            except Exception:
                rows, cols = 0, 0
            print("  %-4d %-28s %-9s %-11s %s" % (
                idx, ws.title, ws.sheet_state, "%d×%d" % (rows, cols),
                "是" if nonempty else "否（空表）",
            ))
        return True
    finally:
        try:
            wb.close()
        except Exception:
            pass


def report_path_for(args, src, multiple):
    """计算每个文件对应的报告路径；多文件时自动加文件名避免互相覆盖。"""
    report = getattr(args, "report", None)
    if not report:
        return None
    p = Path(report).expanduser().resolve()
    if multiple:
        if p.is_dir() or p.suffix == "":
            return str(p / (Path(src).stem + "_report.json"))
        return str(p.with_name(Path(src).stem + "_" + p.name))
    if p.is_dir() or str(report).endswith(("/", "\\")):
        return str(p / (Path(src).stem + "_report.json"))
    return str(p)


def write_report(args, payload):
    """记住最近一次报告（供 Python API 返回），并按需写入 --report 文件。"""
    try:
        setattr(args, "_last_report", payload)
    except Exception:
        pass
    path = getattr(args, "report", None)
    if not path:
        return
    try:
        p = Path(path).expanduser().resolve()
        if p.is_dir():
            p = p / "xlsx2pdf_report.json"
        p.parent.mkdir(parents=True, exist_ok=True)
        p.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")
        print("导出报告：%s" % p)
    except Exception as exc:  # noqa: BLE001
        print("  [warn] 导出报告写入失败：%s" % exc)


# --------------------------------------------------------------------------- #
# 合并
# --------------------------------------------------------------------------- #
def merge_pdfs(items, out_path, bookmarks=True, title=None):
    from pypdf import PdfReader, PdfWriter

    writer = PdfWriter()
    total = 0
    for item in items:
        pdf = item.get("pdf")
        if not pdf or not os.path.exists(pdf):
            continue
        reader = PdfReader(pdf)
        if len(reader.pages) == 0:
            print("  [skip] 工作表「%s」导出为空，已跳过" % item["sheet"])
            continue
        if bookmarks:
            # import_outline=False：单表 PDF 自带同名书签，不导入才不会出现重复层级
            writer.append(reader, outline_item=item["sheet"], import_outline=False)
        else:
            writer.append(reader, import_outline=False)
        total += len(reader.pages)
        item["pages"] = len(reader.pages)

    if total == 0:
        raise SystemExit("没有可合并的页面，合并中止。")

    # 写入文档属性：阅读器标题栏/属性面板显示的是报表名，而不是空白的 Untitled
    try:
        writer.add_metadata({
            "/Title": title or out_path.stem,
            "/Creator": "xlsx2pdf",
            "/Producer": "xlsx2pdf (LibreOffice + pypdf)",
        })
    except Exception:
        pass

    # 先序列化到内存，再落盘：既避免重复序列化，也能在文件被占用时换名重试
    buf = io.BytesIO()
    writer.write(buf)
    payload = buf.getvalue()
    try:
        writer.close()
    except Exception:
        pass

    out_path.parent.mkdir(parents=True, exist_ok=True)
    target = out_path
    for attempt in range(6):
        try:
            with open(target, "wb") as fh:
                fh.write(payload)
            if target != out_path:
                print("  [提示] %s 正被其他程序占用，已改存为 %s"
                      % (out_path.name, target.name))
            return total, target
        except PermissionError:
            if attempt == 5:
                raise SystemExit(
                    "目标文件被占用，无法写入：\n  %s\n"
                    "请关闭正在打开该 PDF 的程序（PDF 阅读器 / 预览窗口）后重试，\n"
                    "或用 -o 指定另一个输出文件名。" % out_path
                )
            target = out_path.with_name(
                "%s_%d%s" % (out_path.stem, attempt + 2, out_path.suffix)
            )
    return total, target


# --------------------------------------------------------------------------- #
# 打开结果
# --------------------------------------------------------------------------- #
def open_path(path):
    """用系统默认程序打开文件或文件夹；失败不影响主流程。"""
    try:
        if sys.platform.startswith("win"):
            os.startfile(str(path))  # noqa: S606 - Windows 专用
        elif sys.platform == "darwin":
            subprocess.Popen(["open", str(path)])
        else:
            subprocess.Popen(["xdg-open", str(path)])
    except Exception as exc:  # noqa: BLE001
        print("  [提示] 无法自动打开：%s" % exc)


# --------------------------------------------------------------------------- #
# 主流程
# --------------------------------------------------------------------------- #
def build_parser():
    p = argparse.ArgumentParser(
        description="按工作表拆分导出 PDF，并合并为一份完整 PDF（LibreOffice 引擎）",
        formatter_class=argparse.RawDescriptionHelpFormatter,
        epilog=__doc__,
    )
    p.add_argument(
        "--version",
        action="version",
        version="xlsx2pdf %s" % __version__,
    )
    p.add_argument(
        "input",
        nargs="*",
        help="源 Excel 文件（.xlsx/.xlsm/.xls），可一次给多个",
    )
    p.add_argument("-o", "--output", help="合并后的 PDF 路径（默认放在分表文件夹内）")
    p.add_argument(
        "--outdir",
        help="分表 PDF 的存放文件夹（默认：源文件同目录下的 <原名>_PDF）",
    )
    p.add_argument("--no-split", action="store_true", help="不保存分表 PDF，只输出合并文件")
    p.add_argument("--sheets", default="", help="只导出这些工作表：名称/序号/区间，逗号分隔（如 封面,1,3-5）")
    p.add_argument("--exclude-sheets", default="", help="排除这些工作表，逗号分隔（支持名称/序号/区间）")
    p.add_argument("--skip-hidden", action="store_true", help="跳过隐藏工作表")
    p.add_argument("--skip-empty", action="store_true", help="跳过空白工作表")
    p.add_argument("--list-sheets", action="store_true", help="只列出各工作表信息（序号/名称/可见性/是否为空），不转换")
    p.add_argument("--recursive", action="store_true", help="传入目录时递归查找子目录里的 Excel 文件")
    p.add_argument(
        "--fit",
        default="auto",
        choices=["auto", "none", "width", "both", "scale"],
        help=(
            "缩放方式：auto 尊重源文件设置，仅当源表没设过缩放时补『所有列压到一页宽』"
            "（默认）/ none 完全不动 / width 强制一页宽 / both 整表压进一页 / scale 指定百分比"
        ),
    )
    p.add_argument("--scale", type=int, default=100, help="--fit scale 时的百分比（10-400）")
    p.add_argument(
        "--paper",
        default="auto",
        choices=["auto", "a4", "a3", "letter"],
        help="纸张：auto 沿用源文件设置（默认）/ a4 / a3 / letter",
    )
    p.add_argument(
        "--landscape",
        default="auto",
        choices=["auto", "force", "portrait"],
        help="纸张方向：auto 沿用原设置 / force 全部横向 / portrait 全部纵向",
    )
    p.add_argument("--margin", type=float, default=None, help="页边距，单位 cm（四边相同）")
    p.add_argument("--center", action="store_true", help="内容在页面上水平居中")
    p.add_argument(
        "--no-header-footer", action="store_true", help="不输出源文件的页眉页脚（默认沿用）"
    )
    p.add_argument("--no-merge", action="store_true", help="只拆分，不合并")
    p.add_argument("--no-bookmarks", action="store_true", help="合并不生成书签目录")
    p.add_argument("--font-map", action="append", default=None, metavar="原字体=目标字体",
                   help="自定义字体替换，可重复（如 --font-map \"仿宋_GB2312=仿宋\"）")
    p.add_argument("--no-font-fix", action="store_true",
                   help="关闭导出副本的字体规范化（默认开启）")
    p.add_argument("--strict-fonts", action="store_true",
                   help="PDF 字体审计发现风险时返回非零退出码")
    p.add_argument("--report", default=None,
                   help="写入 JSON 导出报告（字体/公式回填/错误值/页数）")
    p.add_argument("--header", default=None,
                   help="页眉文字，支持 {page} {pages} {file}")
    p.add_argument("--footer", default=None,
                   help="页脚文字，支持 {page} {pages} {file}")
    p.add_argument("--page-number", action="store_true",
                   help="添加页码「第 X 页 / 共 Y 页」")
    p.add_argument("--watermark", default=None,
                   help="斜向文字水印内容（可含 {file}）")
    p.add_argument("--watermark-opacity", type=float, default=0.12,
                   help="水印不透明度 0~1（默认 0.12）")
    p.add_argument("--watermark-angle", type=float, default=45.0,
                   help="水印旋转角度（默认 45）")
    p.add_argument("--watermark-image", default=None,
                   help="居中图片/Logo 水印路径（PNG/JPG，需 pymupdf）")
    p.add_argument("--watermark-image-opacity", type=float, default=0.15,
                   help="图片水印不透明度 0~1（默认 0.15）")
    p.add_argument("--watermark-image-scale", type=float, default=0.4,
                   help="图片水印宽度占页宽比例 0.05~1（默认 0.4）")
    p.add_argument("--page-range", default=None,
                   help="每个工作表导出后保留的页码范围，如 1-3,5 / -2 / 3-（可被分表覆盖）")
    p.add_argument("--upgrade-xls", action="store_true",
                   help="老格式 .xls 先自动另存为临时 .xlsx，再启用字体规范化与公式缓存回填")
    p.add_argument("--reuse-soffice", action="store_true",
                   help="多个文件时复用同一个 LibreOffice 实例（自动单路串行，减少重复启动开销）")
    p.add_argument("--soffice-port", type=int, default=None,
                   help="连接外部已启动的 LibreOffice 监听端口（不自动启动/关闭，单路串行）")
    p.add_argument("--config", default=None,
                   help="读取 JSON 配置文件（options 默认值 + sheet_overrides 分表页面覆盖）")
    p.add_argument(
        "--recalc",
        action="store_true",
        help="强制重算全部公式（默认不重算，保留 Excel 已算好的缓存结果）",
    )
    p.add_argument(
        "--no-cache-fallback",
        action="store_true",
        help="不用 Excel 缓存值回填 LibreOffice 算不了的公式（默认回填）",
    )
    p.add_argument(
        "--ask-file",
        action="store_true",
        help="交互模式：由本程序读取你拖入窗口的路径（绕开 cmd 对 & 等字符的解析）",
    )
    p.add_argument(
        "--log-file",
        default=None,
        help="把输出同时写入该日志文件（bat 使用）",
    )
    p.add_argument("--keep-temp", action="store_true", help="保留临时文件与中间产物")
    p.add_argument(
        "--open",
        action="store_true",
        help="转换完成后自动打开合并好的 PDF",
    )
    p.add_argument(
        "--clean",
        action="store_true",
        help="导出前清空输出目录里上次残留的分表 PDF（--outdir 指向共享目录时默认不清）",
    )
    p.add_argument("--timeout", type=int, default=1800, help="整体超时秒数（默认 1800）")
    p.add_argument(
        "--jobs",
        type=int,
        default=0,
        help=(
            "同时转换几个文件：0=自动（多文件时最多 4 个并发，单文件恒为 1）"
            "（默认）/ 1=逐个转换 / N=最多 N 个并发"
        ),
    )
    p.add_argument(
        "--internal-ns",
        default=None,
        help=argparse.SUPPRESS,  # 并行子进程内部使用，不对外暴露
    )
    return p


def run_one(args):
    """处理单个工作簿。args.input 为单个路径字符串。"""
    src = Path(args.input).expanduser().resolve()
    if not src.is_file():
        print("找不到输入文件：%s" % src)
        print()
        print("  如果这个文件确实存在，最常见的原因是路径里含有 & 字符")
        print("  （例如项目目录名「动力照明工程(医疗专项)&给排水工程(医疗专项)」）。")
        print("  cmd 会把 & 当成命令分隔符，导致路径在 & 处被截断。")
        print()
        print("  解决办法：双击「拖入Excel转PDF.bat」，把文件拖进黑色窗口后回车。")
        print("  这条路径不经过 cmd 解析，含 & 的路径也能正常处理。")
        return 1

    soffice = find_soffice()
    lo_python = find_lo_python(soffice)
    print("引擎: %s" % soffice)
    print("源文件: %s" % src)

    # 加密的 OOXML 工作簿是 OLE 复合文档而不是 zip，这里提前给出明确提示
    if src.suffix.lower() in (".xlsx", ".xlsm") and not zipfile.is_zipfile(src):
        print("无法读取：%s" % src)
        print("  该 .xlsx/.xlsm 不是标准 zip 压缩包，可能设置了打开密码（加密）或文件已损坏。")
        print("  当前不支持自动解密：请先用 WPS/Excel 打开并另存为无密码的 .xlsx 后再试。")
        print("  （如源文件其实是老格式 .xls 仅扩展名写错，可重命名为 .xls 并加 --upgrade-xls）")
        return 1

    export_src = src
    upgrade_dir = None
    if src.suffix.lower() == ".xls":
        if getattr(args, "upgrade_xls", False):
            print("检测到 .xls 老格式：先由 LibreOffice 另存为临时 .xlsx，以启用字体规范化与公式缓存回填…")
            export_src, upgrade_dir = upgrade_xls_to_xlsx(
                soffice, src, getattr(args, "timeout", 1800)
            )
            print("  临时 .xlsx：%s" % export_src)
        else:
            print("提示：源文件是老格式 .xls：可尝试转换，但无法自动规范化字体/回填公式缓存；")
            print("  建议加 --upgrade-xls 自动先转临时 .xlsx，或先在 WPS/Excel 中另存为 .xlsx。")

    # 一次读取：打印标题行设置 + Excel 已算好的公式缓存值 + 符号字体误用单元格
    header_info, cache_map, font_overrides = analyze_source(export_src)
    if args.no_cache_fallback:
        cache_map = {}

    header_label = src.stem
    args.file_label = header_label

    # 输出布局：
    #   默认  -> <源目录>/<原名>_PDF/  内含各分表 PDF + <原名>_合并.pdf
    #   --outdir DIR  -> 分表放到指定文件夹
    #   --no-split    -> 分表用临时目录，结束后清理，只留合并文件
    if args.outdir:
        workdir = Path(args.outdir).expanduser().resolve()
        auto_workdir = False
    elif args.no_split:
        workdir = Path(tempfile.mkdtemp(prefix="xlsx2pdf_"))
        auto_workdir = True
    else:
        workdir = src.parent / (src.stem + "_PDF")
        auto_workdir = False
    workdir.mkdir(parents=True, exist_ok=True)

    # 清掉上次导出残留的分表（只匹配 NN_xxx.pdf 这一专属命名）。
    # 默认的 <原名>_PDF 是本工具自己创建的，可以放心清理；
    # --outdir 指向的可能是用户自己的目录，除非显式 --clean，否则不动半个别的东西。
    if auto_workdir is False and (not args.outdir or args.clean):
        for stale in workdir.glob("[0-9][0-9]_*.pdf"):
            try:
                stale.unlink()
            except Exception:
                pass

    json_out = workdir / "_result.json"
    cache_path = workdir / "_cache.json"
    if cache_map:
        try:
            cache_path.write_text(
                json.dumps(cache_map, ensure_ascii=False), encoding="utf-8"
            )
        except Exception:
            cache_path = None

    font_overrides_path = None
    fo = font_overrides or {}
    if isinstance(fo, dict) and (fo.get("symbol") or fo.get("asian")):
        try:
            font_overrides_path = workdir / "_font_overrides.json"
            font_overrides_path.write_text(json.dumps({
                "font": _wps_fonts.default_cjk_name() or "SimSun",
                "symbol": fo.get("symbol") or {},
                "asian": fo.get("asian") or {},
            }, ensure_ascii=False), encoding="utf-8")
        except Exception:
            font_overrides_path = None

    sheet_overrides_path = None
    sheet_overrides_cfg = getattr(args, "sheet_overrides", None) or {}
    if isinstance(sheet_overrides_cfg, dict) and sheet_overrides_cfg:
        try:
            sheet_overrides_path = workdir / "_sheet_overrides.json"
            sheet_overrides_path.write_text(
                json.dumps(sheet_overrides_cfg, ensure_ascii=False),
                encoding="utf-8",
            )
        except Exception:
            sheet_overrides_path = None

    shared_port = getattr(args, "soffice_port", None)
    if shared_port:
        port = int(shared_port)
        profile = None
        proc = None
        if not wait_port(port, timeout=15.0):
            if upgrade_dir:
                shutil.rmtree(upgrade_dir, ignore_errors=True)
            print("无法连接共享 LibreOffice 端口 %d。请确认已启动：" % port)
            print("  soffice --headless --accept=\"socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext\"" % port)
            return 1
    else:
        profile = Path(tempfile.mkdtemp(prefix="lo_profile_"))
        port = free_port()
        cmd = [
            soffice,
            "--headless",
            "--invisible",
            "--nologo",
            "--nodefault",
            "--norestore",
            "--nofirststartwizard",
            "-env:UserInstallation=%s" % profile.as_uri(),
            "--accept=socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext" % port,
        ]
        proc = subprocess.Popen(
            cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, close_fds=True
        )

    try:
        if proc is not None and not wait_port(port):
            raise SystemExit("LibreOffice 启动超时（端口 %d 未就绪）。" % port)

        export_cmd = [
            lo_python,
            str(EXPORTER),
            "--port", str(port),
            "--input", str(export_src),
            "--outdir", str(workdir),
            "--sheets", args.sheets,
            "--fit", args.fit,
            "--scale", str(args.scale),
            "--paper", args.paper,
            "--landscape", args.landscape,
            "--json-out", str(json_out),
        ]
        if shared_port:
            export_cmd.append("--shared-server")
        if cache_path is not None:
            export_cmd += ["--cache-file", str(cache_path)]
        if font_overrides_path is not None:
            export_cmd += ["--font-overrides", str(font_overrides_path)]
        if sheet_overrides_path is not None:
            export_cmd += ["--sheet-overrides", str(sheet_overrides_path)]
        if args.skip_hidden:
            export_cmd.append("--skip-hidden")
        if getattr(args, "skip_empty", False):
            export_cmd.append("--skip-empty")
        if getattr(args, "exclude_sheets", ""):
            export_cmd += ["--exclude-sheets", args.exclude_sheets]
        if getattr(args, "no_font_fix", False):
            export_cmd.append("--no-font-fix")
        for item in (getattr(args, "font_map", None) or []):
            export_cmd += ["--font-map", str(item)]
        if args.margin is not None:
            export_cmd += ["--margin", str(args.margin)]
        if args.center:
            export_cmd.append("--center")
        if args.no_header_footer:
            export_cmd.append("--no-header-footer")
        if args.recalc:
            export_cmd.append("--recalc")

        print("正在按工作表导出…")
        try:
            rc = subprocess.call(export_cmd, timeout=args.timeout)
        except subprocess.TimeoutExpired:
            raise SystemExit(
                "导出超时（超过 %d 秒）。工作表很多或表格极复杂时可加大 --timeout，\n"
                "例如：--timeout 3600" % args.timeout
            )
        if not json_out.exists():
            raise SystemExit("导出失败（退出码 %s），请检查上面的错误信息。" % rc)

        data = json.loads(json_out.read_text(encoding="utf-8"))
        if data.get("error"):
            raise SystemExit(
                "导出中止：%s。\n  请检查 --sheets 里的工作表名是否与表格里完全一致"
                "（含空格、全半角括号）。" % data["error"]
            )
        if rc != 0:
            raise SystemExit("导出失败（退出码 %s），请检查上面的错误信息。" % rc)
        items = data.get("results", [])
        apply_page_ranges(args, items)
        ok = [i for i in items if i.get("pdf")]
        failed = [i for i in items if not i.get("pdf")]
        print("导出完成：成功 %d 张，失败 %d 张" % (len(ok), len(failed)))
        for f in failed:
            print("  失败: %s -> %s" % (f["sheet"], f.get("error")))

        # 字体兼容结果
        fonts = data.get("fonts") or {}
        if fonts.get("skipped"):
            if fonts.get("reason") and not getattr(args, "no_font_fix", False):
                print("\n字体兼容：%s" % fonts.get("reason"))
        else:
            replaced = fonts.get("replaced") or []
            if replaced:
                total_rep = sum(r.get("count", 0) for r in replaced)
                print("\n字体兼容：已把 %d 处字体名规范为系统已安装字体：" % total_rep)
                for r in replaced:
                    print("    - %-22s -> %-20s %d 处" % (
                        r.get("from"), r.get("to"), r.get("count", 0)))
            if fonts.get("missing"):
                print("\n警告：以下字体系统未安装，且无法自动替换（已交给 LibreOffice 兜底）：")
                print("    " + "、".join(fonts["missing"]))
                print("  可用 --font-map \"原字体=目标字体\" 指定替代，或安装对应字体。")

        total_font_fixed = sum(i.get("font_fixed", 0) for i in items)
        if total_font_fixed:
            print("\n字体纠偏：%d 个单元格的字体槽位已修正（符号字体误用 / 西文字体承载中文）："
                  % total_font_fixed)
            for i in items:
                if i.get("font_fixed"):
                    print("    - %-24s %d 个" % (i["sheet"], i["font_fixed"]))

        unknown = data.get("missing") or []
        if unknown:
            print("\n警告：--sheets 里这些名字在工作簿中不存在，已忽略：%s"
                  % "、".join(unknown))
        invalid = data.get("invalid") or []
        if invalid:
            print("\n警告：以下工作表序号/区间无效，已忽略：%s" % "、".join(invalid))

        # 检查是否有未正确计算的公式（#NAME? / #REF! 等）
        patched = [(i["sheet"], i.get("patched", 0)) for i in items if i.get("patched")]
        if patched:
            total = sum(n for _, n in patched)
            print("\n提示：有 %d 个单元格的公式 LibreOffice 无法计算，已用 Excel 保存的结果替代：" % total)
            for sheet, n in patched:
                print("    - %-24s %d 个" % (sheet, n))
            print("  常见于 EVALUATE 等 Excel 4.0 宏函数、VBA 自定义函数、结构化引用、外链。")
            print("  PDF 中这些单元格的数值与 Excel 显示一致，但公式本身不再参与计算。")

        # PDF 叠印：页眉/页脚/页码/水印
        need_stamp = has_stamp_options(args)
        if need_stamp:
            ensure_stamp_lib()

        error_report = {}
        for item in items:
            if item.get("pdf"):
                errs = scan_pdf_errors(item["pdf"])
                if errs:
                    error_report[item["sheet"]] = errs

        def collect_font_audit():
            audit = {}
            for item in items:
                if item.get("pdf") and os.path.exists(item["pdf"]):
                    issues = audit_pdf_fonts(item["pdf"])
                    if issues:
                        audit[item["sheet"]] = issues
            return audit

        def build_report(merged=None, stamped=None, audit=None):
            return {
                "tool": "xlsx2pdf",
                "time": time.strftime("%Y-%m-%d %H:%M:%S"),
                "source": str(src),
                "engine": soffice,
                "sheets": [
                    {
                        "name": i["sheet"], "pdf": i.get("pdf"),
                        "pages": i.get("pages"), "bytes": i.get("bytes"),
                        "patched": i.get("patched", 0),
                        "font_fixed": i.get("font_fixed", 0),
                        "error": i.get("error"),
                    }
                    for i in items
                ],
                "summary": {
                    "sheets": len(ok), "failed": len(failed),
                    "pages": merged[0] if merged else None,
                    "patched": sum(i.get("patched", 0) for i in items),
                    "font_fixed": total_font_fixed,
                },
                "fonts": fonts,
                "font_audit": audit or {},
                "formula_errors": error_report,
                "missing_sheets": unknown,
                "invalid_selectors": invalid,
                "merged": {
                    "path": str(merged[1]) if merged else None,
                    "pages": merged[0] if merged else None,
                },
                "stamped": stamped or [],
            }

        if args.no_merge:
            try:
                json_out.unlink()
            except Exception:
                pass
            stamped = enhance_outputs(args, None, items)
            font_audit = collect_font_audit()
            print("\n分表 PDF 目录：%s" % workdir)
            if stamped:
                print("已叠加页眉/页脚/页码/水印：%d 个 PDF" % len(stamped))
            print_error_report(error_report)
            print_font_report(font_audit)
            write_report(args, build_report(audit=font_audit, stamped=stamped))
            if args.open:
                open_path(workdir)
            return 1 if (args.strict_fonts and font_audit) else 0

        if args.output:
            out = Path(args.output).expanduser().resolve()
        elif args.no_split:
            out = src.with_name(src.stem + "_合并.pdf")
        else:
            out = workdir / (src.stem + "_合并.pdf")

        pages, out = merge_pdfs(
            items, out, bookmarks=not args.no_bookmarks, title=src.stem
        )
        size_mb = out.stat().st_size / 1024 / 1024

        stamped = []
        if need_stamp:
            # 合并文件按整份文档总页数编号；分表文件各自独立编号
            stamp_pdf(str(out), header=args.header, footer=args.footer,
                      page_number=bool(args.page_number), watermark=args.watermark,
                      opacity=args.watermark_opacity, angle=args.watermark_angle,
                      file_label=src.stem,
                      watermark_image=getattr(args, "watermark_image", None),
                      image_opacity=getattr(args, "watermark_image_opacity", 0.15),
                      image_scale=getattr(args, "watermark_image_scale", 0.4))
            stamped.append(str(out))
            if not args.no_split:
                for item in items:
                    if item.get("pdf") and os.path.exists(item["pdf"]):
                        stamp_pdf(item["pdf"], header=args.header, footer=args.footer,
                                  page_number=bool(args.page_number),
                                  watermark=args.watermark,
                                  opacity=args.watermark_opacity,
                                  angle=args.watermark_angle,
                                  file_label=src.stem,
                                  watermark_image=getattr(args, "watermark_image", None),
                                  image_opacity=getattr(args, "watermark_image_opacity", 0.15),
                                  image_scale=getattr(args, "watermark_image_scale", 0.4))
                        stamped.append(item["pdf"])
            size_mb = out.stat().st_size / 1024 / 1024

        font_audit = collect_font_audit()
        print("\n合并完成：%s" % out)
        print("  工作表 %d 个，共 %d 页，%.2f MB" % (len(ok), pages, size_mb))
        if stamped:
            print("  已叠加页眉/页脚/页码/水印：%s" % out.name)
        print("  各表页数：")
        for item in items:
            if item.get("pages"):
                print("    - %-28s %d 页" % (item["sheet"], item["pages"]))
        if not args.no_split:
            print("  分表 PDF：%s" % workdir)

        no_header = [
            i["sheet"]
            for i in items
            if i.get("pages", 0) > 1 and header_info.get(i["sheet"]) is False
        ]
        if no_header:
            print("\n提示：以下工作表跨页，但源文件未设置「打印标题行」，第 2 页起不会有表头：")
            for name in no_header:
                print("    - %s" % name)
            print("  如需每页重复表头：Excel 中【页面布局 → 打印标题 → 顶端标题行】填 $1:$1，")
            print("  保存后重新运行本脚本即可（导出会忠实沿用该设置）。")
        print_error_report(error_report)
        print_font_report(font_audit)
        write_report(args, build_report(merged=(pages, out), stamped=stamped, audit=font_audit))
        if args.open:
            open_path(out)
        return 1 if (args.strict_fonts and font_audit) else 0
    finally:
        if proc is not None:
            try:
                proc.terminate()
                proc.wait(timeout=15)
            except Exception:
                try:
                    proc.kill()
                except Exception:
                    pass
        if not args.keep_temp:
            if auto_workdir:
                # 纯临时目录：整体删除
                shutil.rmtree(workdir, ignore_errors=True)
            else:
                # 用户可见目录：只清理中间文件，分表 PDF 按需保留
                patterns = [
                    "_result.json", "_cache.json", "_source_copy.*",
                    "_font_overrides.json", "_sheet_overrides.json",
                ]
                if args.no_split:
                    patterns.append("[0-9][0-9]_*.pdf")
                for pattern in patterns:
                    for f in workdir.glob(pattern):
                        try:
                            f.unlink()
                        except Exception:
                            pass
        if profile:
            shutil.rmtree(profile, ignore_errors=True)
        if upgrade_dir:
            shutil.rmtree(upgrade_dir, ignore_errors=True)


def install_tee(log_path):
    """把 stdout/stderr 同时写到日志文件（GBK，与 cmd 控制台一致）。"""
    class Tee:
        def __init__(self, stream):
            self.stream = stream
            try:
                self.file = open(log_path, "a", encoding="gbk", errors="replace")
            except Exception:
                self.file = None

        def write(self, data):
            try:
                self.stream.write(data)
            except Exception:
                pass
            if self.file is not None:
                try:
                    self.file.write(data)
                    self.file.flush()
                except Exception:
                    pass

        def flush(self):
            try:
                self.stream.flush()
            except Exception:
                pass
            if self.file is not None:
                try:
                    self.file.flush()
                except Exception:
                    pass

        def isatty(self):
            try:
                return self.stream.isatty()
            except Exception:
                return False

    sys.stdout = Tee(sys.stdout)
    sys.stderr = Tee(sys.stderr)


def split_paths(raw):
    """把拖入窗口的一行文本拆成路径列表。

    Windows 拖放多个文件时会写成 "a b.xlsx" "c.xlsx"，因此优先按带引号的片段提取。
    """
    found = re.findall(r'"([^"]+)"', raw)
    if found:
        return [p.strip() for p in found if p.strip()]
    return [p for p in raw.split() if p.strip()]


def prompt_paths():
    """由 Python 读取路径：完全绕开 cmd 对 & | ( ) 等字符的解析。

    只读一行：Windows 拖放多个文件时会把它们放在同一行（空格分隔、各自带引号）。
    输入后回车立即开始转换，不再要求用户按第二次回车。
    """
    print("请把 Excel 文件拖进本窗口（或输入完整路径），然后按回车。")
    print("可一次拖入多个文件；回车后立即开始转换。")
    try:
        raw = input("> ").strip()
    except (EOFError, KeyboardInterrupt):
        return []
    if not raw:
        return []
    return split_paths(raw)


# --------------------------------------------------------------------------- #
# 多文件并行
# --------------------------------------------------------------------------- #
# 为什么用子进程而不是线程：
#   1. run_one() 直接改 args.input，线程之间共享同一个 Namespace 会互相覆盖；
#   2. install_tee() 替换的是全局 sys.stdout，多线程写同一份日志会串行错乱；
#   3. 每个文件本来就要拉起一个独立的 LibreOffice（独立 profile + 随机端口），
#      进程边界与资源边界天然对齐，隔离性最好。
# 代价只是每个文件多一次 Python 解释器启动（约 50ms），相对 LibreOffice 的
# 数秒级启动可以忽略。

# 正在运行的子进程，供 Ctrl+C 时统一回收
_RUNNING = []
_RUNNING_LOCK = threading.Lock()
_KILL_JOB = None
_KILL_JOB_TRIED = False


def _kill_job():
    """Windows 专用：一个"句柄一关就杀掉全部成员"的 Job 对象。

    为什么要它：并行时父进程下挂着 N 个 worker，worker 下再挂着一个 soffice。
    父进程被强杀（任务管理器结束进程、控制台中断导致进程直接终止）时，
    atexit / finally 都不会执行，于是 soffice 变成孤儿，一直占着几百 MB 内存。
    把 worker 放进这个 Job 后，父进程无论怎么死，内核都会顺手把整棵树收掉。
    非 Windows 或创建失败时返回 None，逻辑退回"尽力而为"的清理，
    不影响正常功能。
    """
    global _KILL_JOB, _KILL_JOB_TRIED
    if _KILL_JOB_TRIED:
        return _KILL_JOB
    _KILL_JOB_TRIED = True
    if os.name != "nt":
        return None
    try:
        import ctypes
        from ctypes import wintypes

        kernel32 = ctypes.WinDLL("kernel32", use_last_error=True)

        class IO_COUNTERS(ctypes.Structure):
            _fields_ = [
                ("ReadOperationCount", ctypes.c_ulonglong),
                ("WriteOperationCount", ctypes.c_ulonglong),
                ("OtherOperationCount", ctypes.c_ulonglong),
                ("ReadTransferCount", ctypes.c_ulonglong),
                ("WriteTransferCount", ctypes.c_ulonglong),
                ("OtherTransferCount", ctypes.c_ulonglong),
            ]

        class BASIC_LIMIT(ctypes.Structure):
            _fields_ = [
                ("PerProcessUserTimeLimit", ctypes.c_int64),
                ("PerJobUserTimeLimit", ctypes.c_int64),
                ("LimitFlags", wintypes.DWORD),
                ("MinimumWorkingSetSize", ctypes.c_size_t),
                ("MaximumWorkingSetSize", ctypes.c_size_t),
                ("ActiveProcessLimit", wintypes.DWORD),
                ("Affinity", ctypes.c_size_t),
                ("PriorityClass", wintypes.DWORD),
                ("SchedulingClass", wintypes.DWORD),
            ]

        class EXTENDED_LIMIT(ctypes.Structure):
            _fields_ = [
                ("BasicLimitInformation", BASIC_LIMIT),
                ("IoInfo", IO_COUNTERS),
                ("ProcessMemoryLimit", ctypes.c_size_t),
                ("JobMemoryLimit", ctypes.c_size_t),
                ("PeakProcessMemoryUsed", ctypes.c_size_t),
                ("PeakJobMemoryUsed", ctypes.c_size_t),
            ]

        job = kernel32.CreateJobObjectW(None, None)
        if not job:
            return None
        JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE = 0x2000
        JobObjectExtendedLimitInformation = 9
        info = EXTENDED_LIMIT()
        info.BasicLimitInformation.LimitFlags = JOB_OBJECT_LIMIT_KILL_ON_JOB_CLOSE
        ok = kernel32.SetInformationJobObject(
            job, JobObjectExtendedLimitInformation,
            ctypes.byref(info), ctypes.sizeof(info),
        )
        if not ok:
            kernel32.CloseHandle(job)
            return None
        _KILL_JOB = job
        return job
    except Exception:
        return None


def _join_kill_job(proc):
    job = _kill_job()
    if not job:
        return
    try:
        import ctypes

        ctypes.WinDLL("kernel32").AssignProcessToJobObject(job, int(proc._handle))
    except Exception:
        pass


def resolve_jobs(requested, n_files, has_output):
    """决定实际并发数。

    单文件恒为 1（并发没有意义）；显式 -o 时也强制串行——
    多个文件写同一个输出路径本来就会互相覆盖，并发只会把这个错误变成竞态。
    """
    if n_files <= 1:
        return 1
    if has_output:
        return 1
    if requested and requested > 0:
        return max(1, min(requested, n_files))
    cpu = os.cpu_count() or 2
    return max(1, min(4, cpu, n_files))


def _worker_cmd(ns_path, path):
    return [
        sys.executable,
        str(Path(__file__).resolve()),
        "--internal-ns", str(ns_path),
        path,
    ]


def run_worker(ns_path, path):
    """在一个独立进程里转换单个文件，返回 (退出码, 合并后的输出文本)。"""
    env = dict(os.environ)
    env["PYTHONIOENCODING"] = "utf-8"   # 固定编码，父进程才敢按 utf-8 解码
    # 关掉子进程的输出缓冲：否则重定向到管道时，子进程自己的 print 会攒到退出
    # 才吐出来，而 LibreOffice 导出器的输出先到，日志顺序就颠倒了
    env["PYTHONUNBUFFERED"] = "1"
    try:
        proc = subprocess.Popen(
            _worker_cmd(ns_path, path),
            stdout=subprocess.PIPE,
            stderr=subprocess.STDOUT,
            env=env,
            # POSIX 下建独立进程组，取消时能整组杀掉
            start_new_session=(os.name != "nt"),
        )
    except Exception as exc:  # noqa: BLE001
        return 1, "启动子进程失败：%s" % exc
    with _RUNNING_LOCK:
        _RUNNING.append(proc)
    _join_kill_job(proc)
    try:
        out, _ = proc.communicate()
    finally:
        with _RUNNING_LOCK:
            if proc in _RUNNING:
                _RUNNING.remove(proc)
    text = (out or b"").decode("utf-8", "replace")
    # 子进程走管道时输出的是 \r\n，父进程再交给 print/write 时 Windows 会把 \n
    # 又翻成 \r\n，结果每行后面多出一个空行；这里先统一成 \n
    text = text.replace("\r\n", "\n").replace("\r", "\n")
    return proc.returncode, text


def kill_running_workers():
    """取消时连同子进程拉起的 LibreOffice 一起回收。

    只 terminate 那个 python 子进程不够：它的 run_one() 里还有 finally 收尾，
    被直接杀掉时来不及执行，soffice 就会变成孤儿进程占着内存。
    所以 Windows 上按进程树 kill，POSIX 上按进程组 kill。
    """
    with _RUNNING_LOCK:
        procs = list(_RUNNING)
    for proc in procs:
        if proc.poll() is not None:
            continue
        try:
            if os.name == "nt":
                subprocess.run(
                    ["taskkill", "/F", "/T", "/PID", str(proc.pid)],
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                )
            else:
                os.killpg(os.getpgid(proc.pid), 15)
        except Exception:
            try:
                proc.kill()
            except Exception:
                pass


def per_file_outdir(args, path, multiple):
    """多文件共用 --outdir 时，改写到 <outdir>/<文件名> 子目录。

    分表 PDF 的名字是 NN_表名.pdf，两个文件写进同一个目录必然互相覆盖
    （串行时是"后者覆盖前者"，并行时是真竞态）。这里直接分目录，避免踩坑。
    """
    if not (multiple and args.outdir):
        return None
    return str(Path(args.outdir).expanduser().resolve() / Path(path).stem)


def run_parallel(args, files, jobs):
    """并发处理多个文件；每个文件的输出整块打印，避免互相穿插。"""
    from concurrent.futures import ThreadPoolExecutor, as_completed

    base_options = {
        key: value
        for key, value in vars(args).items()
        if key not in ("input", "internal_ns")
    }
    # 子进程不再自己写日志、不再自己读拖放路径，这两件事交给父进程统一处理，
    # 否则多进程会抢同一个日志文件。--open 保留在子进程里：每个文件转完各自开窗，
    # 与逐个转换的行为一致。
    base_options["log_file"] = None
    base_options["ask_file"] = False
    base_options["jobs"] = 1

    ns_dir = Path(tempfile.mkdtemp(prefix="xlsx2pdf_ns_"))
    ns_paths = {}
    multiple = len(files) > 1
    try:
        for idx, path in enumerate(files, start=1):
            options = dict(base_options)
            extra = per_file_outdir(args, path, multiple)
            if extra:
                options["outdir"] = extra
            extra_report = report_path_for(args, path, multiple)
            if extra_report:
                options["report"] = extra_report
            ns_file = ns_dir / ("options_%03d.json" % idx)
            ns_file.write_text(json.dumps(options, ensure_ascii=False),
                               encoding="utf-8")
            ns_paths[idx] = ns_file
    except Exception:
        shutil.rmtree(ns_dir, ignore_errors=True)
        raise

    started = time.time()
    total = len(files)
    print("并行转换 %d 个文件（同时最多 %d 个）…\n" % (total, jobs))

    results = {}
    rc = 0
    # 不用 with ThreadPoolExecutor：它的 __exit__ 是 shutdown(wait=True)，
    # 用户按 Ctrl+C 时会先等所有子进程跑完才轮到我们的取消逻辑，等于取消不了。
    pool = ThreadPoolExecutor(max_workers=jobs)
    try:
        future_map = {
            pool.submit(run_worker, ns_paths[idx], path): (idx, path)
            for idx, path in enumerate(files, start=1)
        }
        done = 0
        for future in as_completed(future_map):
            idx, path = future_map[future]
            try:
                code, text = future.result()
            except Exception as exc:  # noqa: BLE001
                code, text = 1, "处理失败：%s: %s" % (type(exc).__name__, exc)
            results[idx] = (code, text)
            done += 1
            if code:
                rc = 1
            print("  [%d/%d] %s 完成（第 %d 个，%s）"
                  % (done, total, Path(path).name, idx,
                     "成功" if code == 0 else "失败"))
            sys.stdout.flush()
    except KeyboardInterrupt:
        print("\n已取消，正在回收未完成的子进程…")
        kill_running_workers()
        try:
            pool.shutdown(wait=False, cancel_futures=True)
        except TypeError:  # Python 3.8 没有 cancel_futures
            pool.shutdown(wait=False)
        return 130
    else:
        pool.shutdown(wait=True)
    finally:
        shutil.rmtree(ns_dir, ignore_errors=True)

    # 按文件原顺序输出明细，日志读起来才和命令行顺序一致
    for idx in sorted(results):
        code, text = results[idx]
        print("\n========== 第 %d/%d 个文件 ==========" % (idx, total))
        sys.stdout.write(text if text.endswith("\n") else text + "\n")

    failed = [idx for idx in results if results[idx][0]]
    print("\n全部完成：%d 个文件，用时 %.1f 秒，%s"
          % (total, time.time() - started,
             "全部成功" if not failed else "失败 %d 个（第 %s 个）"
             % (len(failed), "、".join(str(i) for i in sorted(failed)))))
    return rc


def main(argv=None):
    raw_argv = list(sys.argv[1:] if argv is None else argv)

    # 先预扫描 --config：配置文件里的 options 作为默认值，命令行显式参数优先。
    pre = argparse.ArgumentParser(add_help=False)
    pre.add_argument("--config", default=None)
    try:
        known, _ = pre.parse_known_args(raw_argv)
    except SystemExit:
        known = argparse.Namespace(config=None)
    parser = build_parser()
    sheet_overrides_cfg = {}
    if known.config:
        config_defaults, sheet_overrides_cfg = load_config_file(known.config)
        if config_defaults:
            parser.set_defaults(**config_defaults)
    args = parser.parse_args(raw_argv)
    args.sheet_overrides = sheet_overrides_cfg

    # 输出被重定向到文件时默认是块缓冲，会把本脚本的打印拖到导出器输出之后，
    # 日志顺序看起来是反的；改成行缓冲即可（控制台下本来也是行缓冲，无副作用）
    try:
        sys.stdout.reconfigure(line_buffering=True)
    except Exception:
        pass

    # 并行子进程：用父进程传来的选项覆盖当前值，命令行只带一个文件路径
    if args.internal_ns:
        try:
            options = json.loads(Path(args.internal_ns).read_text(encoding="utf-8"))
        except Exception as exc:  # noqa: BLE001
            raise SystemExit("无法读取并行选项文件：%s" % exc)
        for key, value in options.items():
            setattr(args, key, value)

    if args.log_file:
        install_tee(args.log_file)

    files = list(args.input or [])
    if args.ask_file:
        files.extend(prompt_paths())
    files = expand_inputs(files, getattr(args, "recursive", False))

    if getattr(args, "list_sheets", False):
        if not files:
            print("没有指定 Excel 文件。用法见 --help。")
            return 1
        all_ok = True
        for path in files:
            if not Path(path).expanduser().is_file():
                print("找不到输入文件：%s" % path)
                all_ok = False
                continue
            if not describe_sheets(path):
                all_ok = False
        return 0 if all_ok else 1

    if not files:
        print("没有指定 Excel 文件。用法见 --help。")
        return 1
    if len(files) > 1 and args.output:
        print("提示：一次处理多个文件时，-o 会被每个文件依次覆盖，建议改用 --outdir；"
              "该组合已自动改为逐个转换。")
    if len(files) > 1 and args.outdir:
        print("提示：多个文件共用 --outdir 时，已按 <outdir>/<文件名>/ 分子目录存放，"
              "避免分表 PDF 互相覆盖。")

    if getattr(args, "reuse_soffice", False) or getattr(args, "soffice_port", None):
        if args.jobs and args.jobs > 1:
            print("提示：--reuse-soffice / --soffice-port 共用单个 LibreOffice 实例，已改为单路顺序转换。")
        args.jobs = 1

    jobs = resolve_jobs(args.jobs, len(files), bool(args.output))
    if jobs > 1:
        return run_parallel(args, files, jobs)

    # --reuse-soffice：多文件共用同一个常驻 LibreOffice，省去每个文件重复启动
    shared_proc = None
    shared_profile = None
    orig_port = getattr(args, "soffice_port", None)
    if len(files) > 1 and getattr(args, "reuse_soffice", False) and not orig_port:
        print("启动共享 LibreOffice 实例（--reuse-soffice）…")
        try:
            shared_proc, shared_port, shared_profile = start_shared_soffice()
            args.soffice_port = shared_port
        except SystemExit as exc:
            print(exc)
            return 1

    rc = 0
    started = time.time()
    try:
        for idx, path in enumerate(files, start=1):
            if len(files) > 1:
                print("\n========== 第 %d/%d 个文件 ==========" % (idx, len(files)))
            args.input = path
            saved_outdir = args.outdir
            saved_report = args.report
            extra_outdir = per_file_outdir(args, path, len(files) > 1)
            if extra_outdir:
                args.outdir = extra_outdir
            extra_report = report_path_for(args, path, len(files) > 1)
            if extra_report:
                args.report = extra_report
            try:
                result = run_one(args)
            except SystemExit as exc:
                print(exc)
                result = 1
            except KeyboardInterrupt:
                print("\n已取消。")
                return 130
            except Exception as exc:  # noqa: BLE001 - 单个文件出错不应中断整批
                print("处理失败：%s: %s" % (type(exc).__name__, exc))
                result = 1
            finally:
                args.outdir = saved_outdir
                args.report = saved_report
            if result:
                rc = result
        if len(files) > 1:
            print("\n全部完成：%d 个文件，用时 %.1f 秒，%s"
                  % (len(files), time.time() - started,
                     "全部成功" if rc == 0 else "有文件失败"))
        return rc
    finally:
        if shared_proc is not None or shared_profile is not None:
            stop_shared_soffice(shared_proc, shared_profile)
            args.soffice_port = orig_port


class Xlsx2PdfError(RuntimeError):
    """转换失败时由 convert() 抛出；report 属性保留已生成的诊断报告。"""

    def __init__(self, message, report=None, returncode=1):
        super().__init__(message)
        self.report = report
        self.returncode = returncode


def _options_to_argv(options):
    argv = []
    for raw_key, value in (options or {}).items():
        key = str(raw_key).strip().lstrip("-").replace("-", "_")
        if key in ("input", "output", "outdir", "internal_ns", "ask_file", "config"):
            raise ValueError(
                "convert() 不接受选项 %r；input/output/outdir 请用函数参数，config 请直接传配置项"
                % raw_key
            )
        if value is None or value is False:
            continue
        flag = "--" + key.replace("_", "-")
        if value is True:
            argv.append(flag)
        elif key in ("sheets", "exclude_sheets") and isinstance(value, (list, tuple)):
            argv += [flag, ",".join(str(x) for x in value)]
        elif key == "font_map":
            items = value.items() if isinstance(value, dict) else (
                value if isinstance(value, (list, tuple)) else [value]
            )
            for item in items:
                if isinstance(item, (list, tuple)) and len(item) == 2:
                    item = "%s=%s" % (item[0], item[1])
                argv += [flag, str(item)]
        elif isinstance(value, (list, tuple)):
            for item in value:
                argv += [flag, str(item)]
        else:
            argv += [flag, str(value)]
    return argv


def convert(input_path, output=None, outdir=None, **options):
    """Python API：把一个 Excel 工作簿（或目录）转换为 PDF，返回导出报告。

    参数与命令行选项同名（下划线/连字符均可），例如：
        convert("报表.xlsx", output="报表.pdf")
        convert("报表.xlsx", outdir="out", sheets=["1", "3-5"], no_merge=True)
        convert("报表.xlsx", page_number=True, watermark="内部资料")

    单文件返回报告字典；目录/多文件返回报告字典列表（需用 outdir 而非 output）。
    失败时抛出 Xlsx2PdfError（含 .report 与 .returncode）；转换过程中的提示仍打印到
    标准输出，便于在 Jupyter/脚本里看到进度与字体映射信息。
    """
    argv = [str(input_path)]
    if output is not None:
        argv += ["-o", str(output)]
    if outdir is not None:
        argv += ["--outdir", str(outdir)]
    argv += _options_to_argv(options)
    try:
        args = build_parser().parse_args(argv)
    except SystemExit as exc:
        raise ValueError("无效的 xlsx2pdf 参数：%s" % exc) from None

    files = expand_inputs([str(input_path)], getattr(args, "recursive", False))
    if not files:
        raise Xlsx2PdfError("没有找到可转换的 Excel 文件：%s" % input_path)
    if len(files) > 1 and output is not None:
        raise ValueError("批量/目录转换请使用 outdir，不要指定单个 output 文件")
    reports = []
    for path in files:
        args.input = path
        saved_outdir = args.outdir
        saved_report = args.report
        extra_outdir = per_file_outdir(args, path, len(files) > 1)
        if extra_outdir:
            args.outdir = extra_outdir
        extra_report = report_path_for(args, path, len(files) > 1)
        if extra_report:
            args.report = extra_report
        try:
            rc = run_one(args)
        except SystemExit as exc:
            raise Xlsx2PdfError(
                str(exc), report=getattr(args, "_last_report", None)
            ) from None
        finally:
            args.outdir = saved_outdir
            args.report = saved_report
        payload = getattr(args, "_last_report", None)
        if rc:
            raise Xlsx2PdfError(
                "xlsx2pdf 转换失败（退出码 %s）" % rc,
                report=payload, returncode=rc,
            )
        reports.append(payload or {})
    return reports[0] if len(reports) == 1 else reports


if __name__ == "__main__":
    sys.exit(main())

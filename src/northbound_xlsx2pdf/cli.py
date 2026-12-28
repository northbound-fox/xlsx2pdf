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
import functools
import itertools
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
import xml.etree.ElementTree as _ET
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

_QUIET = False
_VERBOSE = False


class _QuietStream:
    """--quiet 时替换 sys.stdout：吞掉进度与提示，错误仍写 stderr。"""

    def write(self, data):
        try:
            return len(data) if data is not None else 0
        except Exception:
            return 0

    def flush(self):
        pass

    def isatty(self):
        return False

    def reconfigure(self, **kwargs):
        pass

    def fileno(self):
        raise OSError("quiet stream has no fileno")


def _set_quiet(enabled):
    global _QUIET
    prev = (_QUIET, sys.stdout)
    if enabled:
        _QUIET = True
        sys.stdout = _QuietStream()
    return prev


def _restore_quiet(token):
    global _QUIET
    if token is None:
        return
    _QUIET, sys.stdout = token


def _configure_verbosity(args):
    global _VERBOSE
    _VERBOSE = bool(getattr(args, "verbose", False)) and not bool(getattr(args, "quiet", False))


def _echo_error(message):
    stream = sys.stderr if _QUIET else sys.stdout
    try:
        print(message, file=stream)
    except Exception:
        pass


def _vprint(message):
    if _VERBOSE and not _QUIET:
        try:
            print(message)
        except Exception:
            pass

try:
    from . import __version__, wps_fonts as _wps_fonts, lo_export as _lo_export
except ImportError:  # 兼容直接按脚本路径运行
    import wps_fonts as _wps_fonts
    import lo_export as _lo_export
    __version__ = "1.4.1"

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
@functools.lru_cache(maxsize=1)
def _detect_soffice():
    for path in SOFFICE_CANDIDATES:
        if os.path.isfile(path):
            return path
    return shutil.which("soffice") or shutil.which("libreoffice")


def find_soffice():
    found = _detect_soffice()
    if found:
        return found
    raise SystemExit(
        "未找到 LibreOffice。请先安装：https://www.libreoffice.org/download/\n"
        "（安装后重新运行本脚本即可，无需额外配置）"
    )


@functools.lru_cache(maxsize=8)
def _find_lo_python_cached(soffice_path):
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


def find_lo_python(soffice_path):
    return _find_lo_python_cached(soffice_path)


def free_port():
    with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
        s.bind(("127.0.0.1", 0))
        return s.getsockname()[1]


def wait_port(port, timeout=60.0):
    deadline = time.time() + timeout
    delay = 0.05
    while time.time() < deadline:
        with socket.socket(socket.AF_INET, socket.SOCK_STREAM) as s:
            s.settimeout(0.2)
            if s.connect_ex(("127.0.0.1", port)) == 0:
                return True
        time.sleep(delay)
        delay = min(0.2, delay * 1.5)
    return False


def soffice_listener_cmd(soffice, profile, port):
    """构造 headless LibreOffice 监听命令，供单次转换与共享实例复用。"""
    return [
        soffice, "--headless", "--invisible", "--nologo", "--nodefault",
        "--norestore", "--nofirststartwizard",
        "-env:UserInstallation=%s" % Path(profile).as_uri(),
        "--accept=socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext" % port,
    ]


def launch_soffice_listener(soffice, profile, port):
    return subprocess.Popen(
        soffice_listener_cmd(soffice, profile, port),
        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL, close_fds=True,
    )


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
    proc = launch_soffice_listener(soffice, profile, port)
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
    try:
        total = len(reader.pages)
        indices = parse_page_range(spec, total)
        if indices == list(range(total)):
            return total
        writer = PdfWriter()
        try:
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
        finally:
            try:
                writer.close()
            except Exception:
                pass
        os.replace(tmp, str(pdf_path))
        return len(indices)
    finally:
        try:
            reader.close()
        except Exception:
            pass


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


def _cache_entry(row, col, cached):
    """把 openpyxl 读出的缓存值转换为导出器使用的 [row0, col0, value, kind]。"""
    if isinstance(cached, bool):
        return [row - 1, col - 1, bool(cached), "b"]
    if isinstance(cached, (int, float)):
        return [row - 1, col - 1, float(cached), "n"]
    if isinstance(cached, (
        _datetime.datetime, _datetime.date, _datetime.time, _datetime.timedelta,
    )):
        return [row - 1, col - 1, float(_excel_serial(cached)), "n"]
    if isinstance(cached, str):
        if cached.strip() in ERROR_LITERALS:
            return None
        return [row - 1, col - 1, cached, "s"]
    return None


def _style_font_names(wb):
    """预构建 style_id -> 字体名 映射，避免只读模式下逐单元格构造 StyleProxy。"""
    try:
        fonts = wb._fonts
        styles = wb._cell_styles
        names = []
        for st in styles:
            font_id = getattr(st, "fontId", None)
            if font_id is None or font_id >= len(fonts):
                names.append(None)
            else:
                names.append(fonts[font_id].name)
        return names
    except Exception:
        return None


def _cell_font_name(cell, font_by_style):
    if font_by_style is not None:
        style_id = getattr(cell, "_style_id", None)
        if style_id is not None and 0 <= style_id < len(font_by_style):
            return font_by_style[style_id]
    try:
        font = cell.font
    except Exception:
        return None
    return font.name if font is not None else None


def _iter_readonly_rows(ws):
    try:
        ws.reset_dimensions()
    except Exception:
        pass
    return ws.iter_rows(values_only=False)


def _read_print_title_flags(src):
    """从 workbook.xml 解析设置了打印标题行（Print_Titles）的工作表名集合。

    openpyxl 只读模式不提供 worksheet.print_title_rows，因此直接读工作簿定义的
    definedName（_xlnm.Print_Titles / Print_Titles）。
    """
    try:
        with zipfile.ZipFile(str(src)) as zf:
            data = zf.read("xl/workbook.xml")
        root = _ET.fromstring(data)
    except Exception:
        return set()
    sheet_order = []
    defined = []
    for el in root.iter():
        tag = el.tag.rsplit("}", 1)[-1]
        if tag == "sheet":
            name = el.get("name")
            if name is not None:
                sheet_order.append(name)
        elif tag == "definedName":
            defined.append(el)
    flags = set()
    for el in defined:
        name = el.get("name") or ""
        if not name.endswith("Print_Titles"):
            continue
        if not (el.text or "").strip():
            continue
        local = el.get("localSheetId")
        if local is None:
            continue
        try:
            idx = int(local)
        except (TypeError, ValueError):
            continue
        if 0 <= idx < len(sheet_order):
            flags.add(sheet_order[idx])
    return flags


def analyze_source(src, need_cache=True, need_fonts=True, need_titles=True,
                   sheets_spec="", exclude_spec="", skip_hidden=False,
                   diagnostics=None):
    """一次打开源文件，同时拿到"打印标题行设置"和"公式缓存值"。

    使用 openpyxl 只读模式并成对迭代（公式视图 + 数值视图同一行号对齐），
    不再做随机坐标访问；峰值内存与耗时只随单行宽度增长。
    可按需关闭缓存/字体扫描，并按工作表选择器只扫描会被导出的表。

    返回 (titles, cache, font_overrides)：
      titles = {工作表名: 是否设置了打印标题行}
      cache  = {工作表名: [[row0, col0, value, kind], ...]}，kind 为 n/s/b
      font_overrides = {"symbol": {...}, "asian": {...}}：
        symbol = 符号字体被误用于中文/符号的单元格（全槽位纠偏）
        asian  = 西文字体承载中文的单元格（只改亚洲字体槽位）
    无法读取时返回 ({}, {}, {"symbol": {}, "asian": {}})，
    并在 diagnostics（若提供）中写入 error / warning 说明原因。
    """
    diag = diagnostics if isinstance(diagnostics, dict) else {}
    diag.setdefault("error", None)
    diag.setdefault("warning", None)
    empty = ({}, {}, {"symbol": {}, "asian": {}})
    if src.suffix.lower() not in (".xlsx", ".xlsm"):
        return empty
    if not (need_cache or need_fonts or need_titles):
        return empty
    try:
        from openpyxl import load_workbook
    except ImportError:
        diag["warning"] = "未安装 openpyxl，已跳过公式缓存回填与字体纠偏"
        return empty

    wb_formula = None
    wb_value = None
    try:
        load_kwargs = {"read_only": True}
        wb_formula = load_workbook(src, data_only=False, **load_kwargs)
        if need_cache:
            wb_value = load_workbook(src, data_only=True, **load_kwargs)

        titles = {}
        cache = {}
        symbol_overrides = {}
        asian_overrides = {}

        all_names = list(wb_formula.sheetnames)
        selected, _missing, excluded, _invalid = _wps_fonts.resolve_sheet_selectors(
            all_names, sheets_spec or "", exclude_spec or ""
        )
        font_by_style = _style_font_names(wb_formula) if need_fonts else None
        value_names = set(wb_value.sheetnames) if wb_value is not None else set()
        title_flags = _read_print_title_flags(src) if need_titles else set()

        for ws in wb_formula.worksheets:
            name = ws.title
            if selected is not None and name not in selected:
                continue
            if name in excluded:
                continue
            if skip_hidden and str(getattr(ws, "sheet_state", "visible")) != "visible":
                continue
            if need_titles:
                titles[name] = name in title_flags
            if not need_cache and not need_fonts:
                continue

            ws_val = None
            if need_cache and name in value_names:
                ws_val = wb_value[name]
            formula_rows = _iter_readonly_rows(ws)
            if ws_val is not None:
                try:
                    ws_val.reset_dimensions()
                except Exception:
                    pass
                value_rows = ws_val.iter_rows(values_only=True)
                paired = itertools.zip_longest(formula_rows, value_rows, fillvalue=())
            else:
                paired = ((row, ()) for row in formula_rows)

            items = []
            sym_hits = []
            asian_hits = []
            for r_idx, (row_f, row_v) in enumerate(paired, 1):
                if not row_f:
                    continue
                for c_idx, cell in enumerate(row_f, 1):
                    val = cell.value
                    if val is None:
                        continue
                    if isinstance(val, str) and not val.startswith("="):
                        if need_fonts:
                            fname = _cell_font_name(cell, font_by_style)
                            if _wps_fonts.needs_cjk_override(val, fname):
                                sym_hits.append([r_idx - 1, c_idx - 1])
                            elif _wps_fonts.needs_asian_override(val, fname):
                                asian_hits.append([r_idx - 1, c_idx - 1])
                        continue
                    if not need_cache or ws_val is None:
                        continue
                    if _formula_text(val) is None:
                        continue
                    if c_idx - 1 < len(row_v):
                        cached = row_v[c_idx - 1]
                    else:
                        cached = None
                    if cached is None:
                        continue
                    entry = _cache_entry(r_idx, c_idx, cached)
                    if entry is not None:
                        items.append(entry)
            if items:
                cache[name] = items
            if sym_hits:
                symbol_overrides[name] = sym_hits
            if asian_hits:
                asian_overrides[name] = asian_hits
        return titles, cache, {"symbol": symbol_overrides, "asian": asian_overrides}
    except Exception as exc:  # noqa: BLE001 - 预读失败不应中断转换
        diag["error"] = "%s: %s" % (type(exc).__name__, exc)
        return empty
    finally:
        for wb in (wb_formula, wb_value):
            if wb is not None:
                try:
                    wb.close()
                except Exception:
                    pass


# --------------------------------------------------------------------------- #
# 导出后检查：Excel 错误值（#NAME? 等）
# --------------------------------------------------------------------------- #
ERROR_RE = re.compile(r"#(NAME\?|REF!|VALUE!|DIV/0!|N/A|NUM!|NULL!|SPILL!|CALC!)")


def _page_resources(page):
    """取页面使用的资源字典；支持 /Resources 从页面树父节点继承的情况。"""
    node = page
    for _ in range(64):
        try:
            resources = node.get("/Resources")
            if resources is not None:
                return resources.get_object()
            parent = node.get("/Parent")
            if parent is None:
                return None
            node = parent.get_object()
        except Exception:
            return None
    return None


def _page_font_issues(page):
    """单页字体审计：返回 {"type3": [...], "not_embedded": [...], "no_tounicode": [...]} 或 {}。"""
    resources = _page_resources(page)
    if resources is None:
        return {}
    try:
        fonts = resources.get("/Font")
        if fonts is None:
            return {}
        fonts = fonts.get_object()
        items = list(fonts.items())
    except Exception:
        return {}
    type3, not_emb, no_uni = set(), set(), set()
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
    return issues


def inspect_pdf(pdf_path, check_errors=True, check_fonts=True):
    """一次打开 PDF，同时取得页数、Excel 错误值与字体审计结果。

    返回 {"pages": int, "errors": {页: [...]}, "fonts": {页: {...}}}。
    原 scan_pdf_errors / audit_pdf_fonts 各打开一次并逐页解析，现在合并为单次打开，
    且在不需要审计时可用 check_errors/check_fonts 只取页数。
    """
    info = {"pages": 0, "errors": {}, "fonts": {}}
    try:
        from pypdf import PdfReader
    except Exception:
        return info
    reader = None
    try:
        reader = PdfReader(str(pdf_path))
        pages = reader.pages
        info["pages"] = len(pages)
        for idx, page in enumerate(pages, start=1):
            if check_errors:
                try:
                    text = page.extract_text() or ""
                except Exception:
                    text = ""
                errs = sorted(set(ERROR_RE.findall(text)))
                if errs:
                    info["errors"][idx] = ["#" + e for e in errs]
            if check_fonts:
                issues = _page_font_issues(page)
                if issues:
                    info["fonts"][idx] = issues
    except Exception:
        pass
    finally:
        if reader is not None:
            try:
                reader.close()
            except Exception:
                pass
    return info


def scan_pdf_errors(pdf_path):
    """返回 {页码: [错误值...]}，用于发现公式未被正确计算的单元格。"""
    return inspect_pdf(pdf_path, check_errors=True, check_fonts=False)["errors"]


def audit_pdf_fonts(pdf_path):
    """返回 {页码: {"type3": [...], "not_embedded": [...], "no_tounicode": [...]}}。"""
    return inspect_pdf(pdf_path, check_errors=False, check_fonts=True)["fonts"]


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
    "font_map", "no_font_fix", "strict_fonts", "no_audit", "recursive",
    "header", "footer", "page_number", "watermark",
    "watermark_opacity", "watermark_angle", "watermark_image",
    "watermark_image_opacity", "watermark_image_scale",
    "no_split", "log_file", "page_range", "upgrade_xls",
    "reuse_soffice", "soffice_port", "repeat_header", "auto_layout",
    "min_scale", "auto_width", "quiet", "verbose",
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


def _inspect_workbook_sheets(p):
    """只读读取工作簿工作表信息；返回 (列表, 错误说明)。"""
    p = Path(p).expanduser()
    if p.suffix.lower() not in (".xlsx", ".xlsm"):
        return None, "%s：仅支持 .xlsx/.xlsm 的工作表列表" % p.name
    try:
        from openpyxl import load_workbook
    except ImportError:
        return None, "需要 openpyxl 才能列出工作表：pip install openpyxl"
    try:
        wb = load_workbook(p, read_only=True, data_only=True)
    except Exception as exc:  # noqa: BLE001
        return None, "无法读取 %s：%s" % (p, exc)
    try:
        info = []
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
            info.append({
                "index": idx, "name": ws.title, "state": ws.sheet_state,
                "rows": rows, "cols": cols, "nonempty": nonempty,
            })
        return info, None
    finally:
        try:
            wb.close()
        except Exception:
            pass


def list_sheets_info(src):
    """供 Python API 使用的结构化工作表列表；失败抛出 ValueError（由调用方包装）。"""
    info, reason = _inspect_workbook_sheets(src)
    if info is None:
        raise ValueError(reason or ("无法读取：%s" % src))
    return info


def describe_sheets(src):
    """用 openpyxl 只读列出工作表信息（供 --list-sheets 使用）。"""
    p = Path(src).expanduser()
    info, reason = _inspect_workbook_sheets(p)
    if info is None:
        print(reason)
        return False
    print("\n工作表列表：%s" % p)
    print("  %-4s %-28s %-9s %-11s %s" % ("序号", "名称", "可见性", "尺寸(行×列)", "非空"))
    for item in info:
        print("  %-4d %-28s %-9s %-11s %s" % (
            item["index"], item["name"], item["state"],
            "%d×%d" % (item["rows"], item["cols"]),
            "是" if item["nonempty"] else "否（空表）",
        ))
    return True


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
    readers = []
    total = 0
    try:
        for item in items:
            pdf = item.get("pdf")
            if not pdf or not os.path.exists(pdf):
                continue
            reader = PdfReader(pdf)
            readers.append(reader)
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

        # 直接流式写入目标文件，不再把整份合并 PDF 序列化进 BytesIO（峰值内存约减半）。
        # 目标被占用时（PDF 阅读器正打开）继续换名重试，保持原有体验。
        out_path.parent.mkdir(parents=True, exist_ok=True)
        target = None
        fh = None
        for attempt in range(6):
            candidate = out_path if attempt == 0 else out_path.with_name(
                "%s_%d%s" % (out_path.stem, attempt + 1, out_path.suffix)
            )
            try:
                fh = open(candidate, "wb")
                target = candidate
                break
            except PermissionError:
                continue
        if fh is None:
            raise SystemExit(
                "目标文件被占用，无法写入：\n  %s\n"
                "请关闭正在打开该 PDF 的程序（PDF 阅读器 / 预览窗口）后重试，\n"
                "或用 -o 指定另一个输出文件名。" % out_path
            )
        try:
            writer.write(fh)
            fh.flush()
        except Exception:
            try:
                fh.close()
            except Exception:
                pass
            try:
                os.remove(str(target))
            except Exception:
                pass
            raise
        finally:
            try:
                fh.close()
            except Exception:
                pass
        if target != out_path:
            print("  [提示] %s 正被其他程序占用，已改存为 %s"
                  % (out_path.name, target.name))
        return total, target
    finally:
        try:
            writer.close()
        except Exception:
            pass
        for reader in readers:
            try:
                reader.close()
            except Exception:
                pass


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
        choices=["auto", "a4", "a3", "a5", "b5", "letter", "legal"],
        help="纸张：auto 沿用源文件设置（默认）/ a4 / a3 / a5 / b5 / letter / legal",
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
    p.add_argument(
        "--repeat-header", nargs="?", const="1:1", default=None, metavar="ROWS",
        help=(
            "跨页时重复打印表头行，如 1:1、1:2 或 1（默认 1:1）；仅对未设置打印标题行的表生效，"
            "不写此参数则完全沿用源文件设置"
        ),
    )
    p.add_argument(
        "--auto-layout", action="store_true",
        help="按已用列宽自动选择横向/一页宽（默认关闭，完全沿用源文件页面设置）",
    )
    p.add_argument(
        "--min-scale", type=float, default=0.5,
        help="--auto-layout 预计缩放低于该比例（0~1）时给出可读性警告（默认 0.5）",
    )
    p.add_argument(
        "--auto-width", action="store_true",
        help="导出前按内容自动调整已用列宽（OptimalWidth，默认关闭，不改源文件）",
    )
    p.add_argument("--no-merge", action="store_true", help="只拆分，不合并")
    p.add_argument("--no-bookmarks", action="store_true", help="合并不生成书签目录")
    p.add_argument("--font-map", action="append", default=None, metavar="原字体=目标字体",
                   help="自定义字体替换，可重复（如 --font-map \"仿宋_GB2312=仿宋\"）")
    p.add_argument("--no-font-fix", action="store_true",
                   help="关闭导出副本的字体规范化（默认开启）")
    p.add_argument("--strict-fonts", action="store_true",
                   help="PDF 字体审计发现风险时返回非零退出码")
    p.add_argument("--no-audit", action="store_true",
                   help="跳过导出后的 PDF 错误值与字体审计扫描（默认执行）")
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
    p.add_argument("--quiet", action="store_true", help="只输出错误信息，抑制进度与提示")
    p.add_argument("--verbose", action="store_true", help="输出各阶段耗时与详细进度")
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
    p.add_argument("--timeout", type=int, default=1800,
                   help="单文件总超时预算秒数（默认 1800），覆盖导出与后处理阶段；预读阶段不中断")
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
    _configure_verbosity(args)
    t_start = time.perf_counter()
    timings = {}
    raw_budget = getattr(args, "timeout", 1800)
    budget = 1800.0 if raw_budget is None else float(raw_budget)
    deadline = time.time() + max(0.0, budget)

    def _ensure_budget(stage):
        if time.time() > deadline:
            raise SystemExit(
                "处理超时（超过 %d 秒，发生在%s阶段）。\n"
                "可加大 --timeout（例如 --timeout 3600）或拆分文件后重试。" % (budget, stage)
            )

    src = Path(args.input).expanduser().resolve()
    if not src.is_file():
        _echo_error("\n".join([
            "找不到输入文件：%s" % src,
            "",
            "  如果这个文件确实存在，最常见的原因是路径里含有 & 字符",
            "  （例如项目目录名「动力照明工程(医疗专项)&给排水工程(医疗专项)」）。",
            "  cmd 会把 & 当成命令分隔符，导致路径在 & 处被截断。",
            "",
            "  解决办法：双击「拖入Excel转PDF.bat」，把文件拖进黑色窗口后回车。",
            "  这条路径不经过 cmd 解析，含 & 的路径也能正常处理。",
        ]))
        return 1

    soffice = find_soffice()
    lo_python = find_lo_python(soffice)
    print("引擎: %s" % soffice)
    print("源文件: %s" % src)

    # 加密的 OOXML 工作簿是 OLE 复合文档而不是 zip，这里提前给出明确提示
    if src.suffix.lower() in (".xlsx", ".xlsm") and not zipfile.is_zipfile(src):
        _echo_error("\n".join([
            "无法读取：%s" % src,
            "  该 .xlsx/.xlsm 不是标准 zip 压缩包，可能设置了打开密码（加密）或文件已损坏。",
            "  当前不支持自动解密：请先用 WPS/Excel 打开并另存为无密码的 .xlsx 后再试。",
            "  （如源文件其实是老格式 .xls 仅扩展名写错，可重命名为 .xls 并加 --upgrade-xls）",
        ]))
        return 1

    raw_repeat = getattr(args, "repeat_header", None)
    if raw_repeat:
        try:
            _lo_export.parse_repeat_rows(raw_repeat)
        except ValueError as exc:
            _echo_error(str(exc))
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

    # 先拉起 LibreOffice，再做预读：启动与分析重叠，缩短单文件总耗时。
    workdir = None
    auto_workdir = False
    proc = None
    profile = None
    port = None
    shared_port = getattr(args, "soffice_port", None)
    if shared_port:
        port = int(shared_port)
    else:
        profile = Path(tempfile.mkdtemp(prefix="lo_profile_"))
        port = free_port()
        proc = launch_soffice_listener(soffice, profile, port)

    try:
        # 按需预读：关闭缓存回填时不再读取数值视图，关闭字体重写时不做字体判定；
        # 只扫描会被导出的工作表，避免为未选中的大表付出扫描成本。
        t_phase = time.perf_counter()
        pre_diag = {}
        header_info, cache_map, font_overrides = analyze_source(
            export_src,
            need_cache=not args.no_cache_fallback,
            need_fonts=not getattr(args, "no_font_fix", False),
            need_titles=not getattr(args, "no_merge", False),
            sheets_spec=getattr(args, "sheets", "") or "",
            exclude_spec=getattr(args, "exclude_sheets", "") or "",
            skip_hidden=bool(getattr(args, "skip_hidden", False)),
            diagnostics=pre_diag,
        )
        timings["analyze"] = round(time.perf_counter() - t_phase, 3)
        _vprint("  [verbose] 预读分析 %.2fs" % timings["analyze"])
        if pre_diag.get("error"):
            print("  [warn] 源文件预读失败：%s" % pre_diag["error"])
            print("  将跳过公式缓存回填与字体纠偏，直接由 LibreOffice 导出。")
        elif pre_diag.get("warning"):
            print("  [提示] %s" % pre_diag["warning"])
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
                    # 由导出器根据本次字体规范化结果选择默认中文字体，避免主进程二次枚举系统字体
                    "font": None,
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

        t_phase = time.perf_counter()
        wait_timeout = 15.0 if shared_port else 60.0
        if not wait_port(port, timeout=wait_timeout):
            if shared_port:
                raise SystemExit(
                    "无法连接共享 LibreOffice 端口 %d。请确认已启动：\n"
                    "  soffice --headless --accept=\"socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext\""
                    % (port, port)
                )
            raise SystemExit("LibreOffice 启动超时（端口 %d 未就绪）。" % port)
        timings["soffice"] = round(time.perf_counter() - t_phase, 3)
        _vprint("  [verbose] LibreOffice 就绪等待 %.2fs（与预读重叠）" % timings["soffice"])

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
        if getattr(args, "repeat_header", None):
            export_cmd += [
                "--repeat-header",
                "1:1" if args.repeat_header is True else str(args.repeat_header),
            ]
        if getattr(args, "auto_layout", False):
            export_cmd.append("--auto-layout")
            export_cmd += ["--min-scale", str(getattr(args, "min_scale", 0.5))]
        if getattr(args, "auto_width", False):
            export_cmd.append("--auto-width")

        _ensure_budget("导出准备")
        print("正在按工作表导出…")
        t_phase = time.perf_counter()
        remaining = max(1.0, deadline - time.time())
        try:
            export_stdout = subprocess.DEVNULL if _QUIET else None
            rc = subprocess.call(export_cmd, timeout=remaining, stdout=export_stdout)
        except subprocess.TimeoutExpired:
            raise SystemExit(
                "处理超时（超过 %d 秒）。工作表很多或表格极复杂时可加大 --timeout，\n"
                "例如：--timeout 3600" % budget
            )
        timings["export"] = round(time.perf_counter() - t_phase, 3)
        _vprint("  [verbose] LibreOffice 导出 %.2fs" % timings["export"])
        if not json_out.exists():
            raise SystemExit("导出失败（退出码 %s），请检查上面的错误信息。" % rc)

        data = json.loads(json_out.read_text(encoding="utf-8"))
        if data.get("error"):
            message = "导出中止：%s。" % data["error"]
            hint = data.get("hint") or (
                "请检查 --sheets / --exclude-sheets 里的工作表名是否与工作簿完全一致"
                "（含空格、全半角括号）。"
            )
            raise SystemExit(message + "\n  " + hint)
        if rc != 0:
            raise SystemExit("导出失败（退出码 %s），请检查上面的错误信息。" % rc)
        items = data.get("results", [])
        apply_page_ranges(args, items)
        ok = [i for i in items if i.get("pdf")]
        failed = [i for i in items if not i.get("pdf")]
        print("导出完成：成功 %d 张，失败 %d 张" % (len(ok), len(failed)))
        for f in failed:
            _echo_error("  失败: %s -> %s" % (f["sheet"], f.get("error")))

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

        # 每个分表 PDF 只打开一次：同时取页数、错误值与字体审计；
        # --no-audit 时跳过文本/字体扫描，只统计页数。
        audit_enabled = not getattr(args, "no_audit", False)
        error_report = {}
        font_audit = {}
        t_phase = time.perf_counter()
        for item in items:
            pdf = item.get("pdf")
            if not pdf or not os.path.exists(pdf):
                continue
            info = inspect_pdf(pdf, check_errors=audit_enabled, check_fonts=audit_enabled)
            if info.get("pages"):
                item["pages"] = info["pages"]
            if info["errors"]:
                error_report[item["sheet"]] = info["errors"]
            if info["fonts"]:
                font_audit[item["sheet"]] = info["fonts"]
        timings["audit"] = round(time.perf_counter() - t_phase, 3)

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
                        "repeat_header": i.get("repeat_header"),
                        "auto_width": i.get("auto_width"),
                        "auto_layout": i.get("auto_layout"),
                        "error": i.get("error"),
                    }
                    for i in items
                ],
                "summary": {
                    "sheets": len(ok), "failed": len(failed),
                    "pages": merged[0] if merged else (
                        sum(i.get("pages") or 0 for i in items) or None),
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
                "timings": dict(timings),
            }

        def _finish_timings():
            timings["total"] = round(time.perf_counter() - t_start, 3)
            try:
                setattr(args, "_last_timings", dict(timings))
            except Exception:
                pass
            if _VERBOSE and not _QUIET:
                parts = [
                    "%s=%.2fs" % (key, timings[key])
                    for key in ("analyze", "soffice", "export", "merge", "stamp", "audit", "total")
                    if key in timings
                ]
                _vprint("  [verbose] 耗时：" + "，".join(parts))

        if args.no_merge:
            try:
                json_out.unlink()
            except Exception:
                pass
            _ensure_budget("叠印")
            t_phase = time.perf_counter()
            stamped = enhance_outputs(args, None, items)
            timings["stamp"] = round(time.perf_counter() - t_phase, 3)
            _finish_timings()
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

        _ensure_budget("合并")
        t_phase = time.perf_counter()
        pages, out = merge_pdfs(
            items, out, bookmarks=not args.no_bookmarks, title=src.stem
        )
        timings["merge"] = round(time.perf_counter() - t_phase, 3)
        size_mb = out.stat().st_size / 1024 / 1024

        stamped = []
        if need_stamp:
            _ensure_budget("叠印")
            t_phase = time.perf_counter()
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
            timings["stamp"] = round(time.perf_counter() - t_phase, 3)
            size_mb = out.stat().st_size / 1024 / 1024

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
            and not i.get("repeat_header")
        ]
        if no_header:
            print("\n提示：以下工作表跨页，但源文件未设置「打印标题行」，第 2 页起不会有表头：")
            for name in no_header:
                print("    - %s" % name)
            print("  如需每页重复表头：可加 --repeat-header 1:1 自动重复首行，")
            print("  或在 Excel 中【页面布局 → 打印标题 → 顶端标题行】填 $1:$1 后重新运行。")
        print_error_report(error_report)
        print_font_report(font_audit)
        _finish_timings()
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
        if not args.keep_temp and workdir is not None:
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


class Tee:
    """把输出同时写到控制台流与日志文件；写日志失败不影响主流程。"""

    def __init__(self, stream, log_path):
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

    def close(self):
        if self.file is not None:
            try:
                self.file.close()
            except Exception:
                pass
            self.file = None


def install_tee(log_path):
    """把 stdout/stderr 同时写到日志文件（GBK，与 cmd 控制台一致）。

    返回可用于 restore_tee() 还原流的令牌。
    """
    old_out, old_err = sys.stdout, sys.stderr
    tee_out, tee_err = Tee(old_out, log_path), Tee(old_err, log_path)
    sys.stdout, sys.stderr = tee_out, tee_err
    return old_out, old_err, (tee_out, tee_err)


def restore_tee(saved):
    old_out, old_err, tees = saved
    for tee in tees:
        tee.close()
    sys.stdout, sys.stderr = old_out, old_err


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


def should_share_soffice(args, n_files, jobs):
    """多文件且实际单路转换时，复用同一个 LibreOffice 实例。"""
    if n_files <= 1 or jobs > 1:
        return False
    if getattr(args, "soffice_port", None):
        return False
    return True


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
    chunks = []
    reader = None
    if _VERBOSE and not _QUIET:
        # --verbose：逐行读取子进程输出并实时打印，长任务能看到工作表级进度；
        # 结束后仍保留完整文本用于内部记录（--verbose 下不再整块重复打印）。
        def _pump():
            try:
                for line in iter(proc.stdout.readline, b""):
                    chunks.append(line)
                    try:
                        preview = line.decode("utf-8", "replace").rstrip("\r\n")
                        print("  [%s] %s" % (Path(path).name, preview), flush=True)
                    except Exception:
                        pass
            except Exception:
                pass

        reader = threading.Thread(target=_pump, daemon=True)
        reader.start()
    try:
        if reader is not None:
            proc.wait()
            reader.join(timeout=5.0)
            out = b"".join(chunks)
            try:
                proc.stdout.close()
            except Exception:
                pass
        else:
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

    # 按文件原顺序输出明细，日志读起来才和命令行顺序一致。
    # --verbose 时明细已在运行中逐行输出；--quiet 时只把失败文件明细写到 stderr。
    for idx in sorted(results):
        code, text = results[idx]
        if _VERBOSE and not _QUIET:
            continue
        if _QUIET:
            if not code:
                continue
            stream = sys.stderr
        else:
            stream = sys.stdout
        try:
            print("\n========== 第 %d/%d 个文件 ==========" % (idx, total), file=stream)
            stream.write(text if text.endswith("\n") else text + "\n")
            stream.flush()
        except Exception:
            pass

    failed = [idx for idx in results if results[idx][0]]
    summary = ("\n全部完成：%d 个文件，用时 %.1f 秒，%s"
               % (total, time.time() - started,
                  "全部成功" if not failed else "失败 %d 个（第 %s 个）"
                  % (len(failed), "、".join(str(i) for i in sorted(failed)))))
    if failed:
        _echo_error(summary)
    elif not _QUIET:
        print(summary)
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

    _configure_verbosity(args)
    _set_quiet(bool(getattr(args, "quiet", False)))
    if args.log_file:
        install_tee(args.log_file)

    files = list(args.input or [])
    if args.ask_file:
        files.extend(prompt_paths())
    files = expand_inputs(files, getattr(args, "recursive", False))

    if getattr(args, "list_sheets", False):
        if not files:
            _echo_error("没有指定 Excel 文件。用法见 --help。")
            return 1
        all_ok = True
        for path in files:
            if not Path(path).expanduser().is_file():
                _echo_error("找不到输入文件：%s" % path)
                all_ok = False
                continue
            if not describe_sheets(path):
                all_ok = False
        return 0 if all_ok else 1

    if not files:
        _echo_error("没有指定 Excel 文件。用法见 --help。")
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

    # 多文件单路转换时复用同一个常驻 LibreOffice，省去每个文件重复启动
    shared_proc = None
    shared_profile = None
    orig_port = getattr(args, "soffice_port", None)
    if should_share_soffice(args, len(files), jobs):
        if getattr(args, "reuse_soffice", False):
            print("启动共享 LibreOffice 实例（--reuse-soffice）…")
        else:
            print("提示：顺序转换多个文件时已自动复用同一个 LibreOffice 实例。")
        try:
            shared_proc, shared_port, shared_profile = start_shared_soffice()
            args.soffice_port = shared_port
        except SystemExit as exc:
            _echo_error(exc)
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
                _echo_error(exc)
                result = 1
            except KeyboardInterrupt:
                print("\n已取消。")
                return 130
            except Exception as exc:  # noqa: BLE001 - 单个文件出错不应中断整批
                _echo_error("处理失败：%s: %s" % (type(exc).__name__, exc))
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


def _convert_parallel(args, files, jobs):
    """Python API 的并行转换：复用 run_parallel 子进程池，并从报告文件回收结果。"""
    report_dir = None
    saved_report = args.report
    try:
        if not saved_report:
            report_dir = tempfile.mkdtemp(prefix="xlsx2pdf_api_reports_")
            args.report = report_dir
        rc = run_parallel(args, files, jobs)
        reports = []
        for path in files:
            rp = report_path_for(args, path, True)
            payload = {}
            if rp and os.path.exists(rp):
                try:
                    payload = json.loads(Path(rp).read_text(encoding="utf-8"))
                except Exception:
                    payload = {}
            reports.append(payload)
        if rc:
            raise Xlsx2PdfError(
                "xlsx2pdf 并行转换存在失败文件（退出码 %s）" % rc,
                report=reports, returncode=rc,
            )
        return reports[0] if len(reports) == 1 else reports
    finally:
        args.report = saved_report
        if report_dir:
            shutil.rmtree(report_dir, ignore_errors=True)


def convert(input_path, output=None, outdir=None, **options):
    """Python API：把一个 Excel 工作簿（或目录）转换为 PDF，返回导出报告。

    参数与命令行选项同名（下划线/连字符均可），例如：
        convert("报表.xlsx", output="报表.pdf")
        convert("报表.xlsx", outdir="out", sheets=["1", "3-5"], no_merge=True)
        convert("报表.xlsx", page_number=True, watermark="内部资料")
        convert("报表.xlsx", log_file="run.log", jobs=2)
        convert("报表.xlsx", list_sheets=True)   # 只列工作表信息，不转换

    单文件返回报告字典；目录/多文件返回报告字典列表（需用 outdir 而非 output）。
    list_sheets=True 时返回 {"source": ..., "sheets": [...]}（单文件）或该结构的列表。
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

    prev_verbose = _VERBOSE
    _configure_verbosity(args)
    quiet_token = _set_quiet(bool(getattr(args, "quiet", False)))
    teed = None
    if args.log_file:
        teed = install_tee(args.log_file)

    try:
        files = expand_inputs([str(input_path)], getattr(args, "recursive", False))
        if not files:
            raise Xlsx2PdfError("没有找到可转换的 Excel 文件：%s" % input_path)
        if len(files) > 1 and output is not None:
            raise ValueError("批量/目录转换请使用 outdir，不要指定单个 output 文件")

        if getattr(args, "list_sheets", False):
            payloads = []
            for path in files:
                p = Path(path).expanduser()
                if not p.is_file():
                    raise Xlsx2PdfError("找不到输入文件：%s" % path)
                try:
                    info = list_sheets_info(p)
                except ValueError as exc:
                    raise Xlsx2PdfError(str(exc)) from None
                payloads.append({"source": str(p), "sheets": info})
            return payloads[0] if len(payloads) == 1 else payloads

        for path in files:
            if not Path(path).expanduser().is_file():
                raise Xlsx2PdfError("找不到输入文件：%s" % path)

        orig_port = getattr(args, "soffice_port", None)
        if getattr(args, "reuse_soffice", False) or orig_port:
            args.jobs = 1
        jobs = resolve_jobs(args.jobs, len(files), bool(args.output))
        if jobs > 1:
            return _convert_parallel(args, files, jobs)

        shared_proc = None
        shared_profile = None
        if should_share_soffice(args, len(files), jobs):
            try:
                shared_proc, shared_port, shared_profile = start_shared_soffice()
            except SystemExit as exc:
                raise Xlsx2PdfError(str(exc)) from None
            args.soffice_port = shared_port

        reports = []
        try:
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
                except KeyboardInterrupt:
                    raise
                except Exception as exc:  # noqa: BLE001 - API 统一包装为可捕获异常
                    raise Xlsx2PdfError(
                        "转换失败：%s: %s" % (type(exc).__name__, exc),
                        report=getattr(args, "_last_report", None),
                    ) from exc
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
        finally:
            if shared_proc is not None or shared_profile is not None:
                stop_shared_soffice(shared_proc, shared_profile)
                args.soffice_port = orig_port
        return reports[0] if len(reports) == 1 else reports
    finally:
        if teed is not None:
            restore_tee(teed)
        _restore_quiet(quiet_token)
        _configure_verbosity(argparse.Namespace(verbose=prev_verbose, quiet=False))


if __name__ == "__main__":
    sys.exit(main())

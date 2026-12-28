# -*- coding: utf-8 -*-
"""
_lo_export.py —— LibreOffice UNO 导出器（由 xlsx2pdf.py 通过 LibreOffice 自带 python 调用）

设计要点
--------
不使用 XSpreadsheets.importSheet()：实测它**不携带页面样式**，源表的方向、纸张、
页边距、缩放、页眉页脚、打印区域、手动分页符会全部丢失，退化为 A4 纵向的 Default
样式（这正是"导出后横纵向与表格里不一致"的根因）。

改为"整份副本 + 隐藏其他表"：
  1. 复制源文件为临时副本（只复制一次，副本本身不被改动）；
  2. **整个进程只加载一次副本**，之后所有工作表都在这一份文档上循环导出；
  3. 每个目标表导出前，把其余表设为隐藏 —— Calc 导出 PDF 时会跳过隐藏表；
     同时清空它们的打印区域（否则隐藏表的打印区域仍会被当成独立打印作业）；
  4. 导出该 PDF，随即把可见性、打印区域、页面样式逐项还原，再处理下一张表。
这样页面设置、打印区域、打印标题行、手动分页符、跨表公式引用全部天然保留，
且每份 PDF 只包含目标工作表（实测隐藏其他表后跨表 SUM 仍能正确算出值）。

为什么不再"每张表重新加载一次文档"
--------------------------------
重新加载最省心，但成本最高：一个 10 张表的工作簿要加载 11 次，加载是整条链路里
最慢的一步（实测 0.2MB 的文件，11 次加载占了约 2/3 的总耗时）。改为单次加载后，
必须自己负责"把改过的东西复原"，因此每个目标表导出前后会做一次快照/还原：
  - 工作表可见性（IsVisible）
  - 打印区域（PrintAreas）
  - 页面样式属性（方向/纸张/缩放/页边距/居中/页眉页脚）
页面样式是**文档级共享**的（多张表可能引用同一个 PageStyle），所以还原必须按
PageStyle 属性逐个回写，不能只还原"当前表"。

用法（不直接手动运行）：
    "<LibreOffice>/program/python.exe" _lo_export.py \
        --port 2002 --input book.xlsx --outdir <tmp> [--sheets A,B] \
        [--skip-hidden] [--fit width|both|scale|none] [--paper a4|a3|letter|auto] \
        --json-out result.json
"""

import argparse
import copy
import json
import os
import re
import shutil
import sys
import time

try:
    from . import wps_fonts as _wps_fonts
except ImportError:  # 由 LibreOffice python 直接执行本文件时
    sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))
    import wps_fonts as _wps_fonts

try:
    import uno
    from com.sun.star.beans import PropertyValue
except ImportError:
    uno = None
    PropertyValue = None

try:
    from com.sun.star.table import CellRangeAddress as _CellRangeAddress
except Exception:  # 非 LibreOffice python（单元测试导入本模块）
    _CellRangeAddress = None

try:
    from com.sun.star.sheet import CellFlags as _CellFlags
except Exception:
    _CellFlags = None

UNO_HINT = "此脚本必须使用 LibreOffice 自带的 python 运行（需要 uno 模块）。\n"


def _configure_stdio_safely():
    """LibreOffice 自带 python 在非中文 Windows 可能是 cp1252，中文日志不能把导出打断。"""
    for stream in (sys.stdout, sys.stderr):
        try:
            if stream is not None and hasattr(stream, "reconfigure"):
                stream.reconfigure(errors="replace")
        except Exception:
            pass


_configure_stdio_safely()


PAPERS = {
    "a4": (21000, 29700),      # 单位 1/100 mm，纵向
    "a3": (29700, 42000),
    "a5": (14800, 21000),
    "b5": (17600, 25000),
    "letter": (21590, 27940),
    "legal": (21590, 35580),
}

# apply_overrides 可能改到的全部页面样式属性，导出后按此清单原样回写
PAGE_STYLE_PROPS = (
    "IsLandscape",
    "Width",
    "Height",
    "ScaleToPages",
    "ScaleToPagesX",
    "ScaleToPagesY",
    "PageScale",
    "LeftMargin",
    "RightMargin",
    "TopMargin",
    "BottomMargin",
    "CenterHorizontally",
    "HeaderIsOn",
    "FooterIsOn",
)


# --------------------------------------------------------------------------- #
# UNO 辅助
# --------------------------------------------------------------------------- #
def make_prop(name, value):
    prop = PropertyValue()
    prop.Name = name
    prop.Value = value
    return prop


def connect(port, timeout=90.0):
    local_ctx = uno.getComponentContext()
    resolver = local_ctx.ServiceManager.createInstanceWithContext(
        "com.sun.star.bridge.UnoUrlResolver", local_ctx
    )
    url = "uno:socket,host=127.0.0.1,port=%d;urp;StarOffice.ComponentContext" % port
    deadline = time.time() + timeout
    last_err = None
    delay = 0.05
    while time.time() < deadline:
        try:
            return resolver.resolve(url)
        except Exception as exc:  # noqa: BLE001 - UNO 异常类型不稳定
            last_err = exc
            time.sleep(delay)
            delay = min(0.25, delay * 1.4)
    raise RuntimeError("无法连接 LibreOffice UNO 服务：%s" % last_err)


def to_url(path):
    return uno.systemPathToFileUrl(os.path.abspath(path))


def load(desktop, path):
    return desktop.loadComponentFromURL(
        to_url(path), "_blank", 0, (make_prop("Hidden", True),)
    )


def safe_name(name):
    """去掉表名首尾空白，再把文件名非法字符换成下划线。"""
    clean = "".join(
        c if c.isalnum() or c in "-_" else "_" for c in name.strip()
    ).strip("_")
    return clean or "sheet"


# --------------------------------------------------------------------------- #
# 页面样式 / 工作表状态 快照与还原
# --------------------------------------------------------------------------- #
def snapshot_style(style):
    vals = {}
    for key in PAGE_STYLE_PROPS:
        try:
            vals[key] = getattr(style, key)
        except Exception:
            pass
    return vals


def restore_style(style, vals):
    for key, value in vals.items():
        try:
            setattr(style, key, value)
        except Exception:
            pass


def snapshot_sheets(sheets):
    """记录每张表的可见性与打印区域，供导出后逐张还原。"""
    state = {}
    for i in range(sheets.Count):
        sh = sheets.getByIndex(i)
        try:
            areas = tuple(sh.PrintAreas)
        except Exception:
            areas = ()
        state[sh.Name] = (bool(sh.IsVisible), areas)
    return state


def all_page_styles(doc):
    """取出文档里全部页面样式的快照：[(style, 属性字典), ...]。

    为什么不只改 sheet.PageStyle：Calc 允许在**手动分页符**处切换页面样式，
    一张表可以有多套页面样式。只改第一套的话，`--landscape force` 会出现
    "前两页还是纵向、第三页才横向"的半吊子结果（实测可复现）。
    因此全局覆盖类参数一律作用到所有页面样式，导出后再整体还原。
    """
    snaps = []
    try:
        family = doc.StyleFamilies.getByName("PageStyles")
    except Exception:
        return snaps
    for i in range(family.Count):
        try:
            style = family.getByIndex(i)
        except Exception:
            continue
        snaps.append((style, snapshot_style(style)))
    return snaps


def restore_all_styles(snaps):
    for style, vals in snaps:
        restore_style(style, vals)


def restore_sheets(sheets, state):
    """还原可见性与打印区域；值与原来一致时不做无谓赋值。

    每次赋值都会让 Calc 重新计算打印范围，白白多一轮排版——
    对极窄的列表头，这种多余重排甚至会让中文换行位置抖动一个字。
    所以先比一次，只在真的变了才写。
    """
    for name, (visible, areas) in state.items():
        try:
            sh = sheets.getByName(name)
        except Exception:
            continue
        try:
            current = tuple(sh.PrintAreas)
        except Exception:
            current = None
        if current != areas:
            try:
                sh.PrintAreas = areas
            except Exception:
                pass
        try:
            if bool(sh.IsVisible) != visible:
                sh.IsVisible = visible
        except Exception:
            pass


# --------------------------------------------------------------------------- #
# 用 Excel 缓存值回填 LibreOffice 算不了的公式
# --------------------------------------------------------------------------- #
def apply_cached_values(sheet, name, cache_map):
    """把 LibreOffice 报错的公式单元格替换为 Excel 保存的缓存值。

    只处理当前确实处于错误状态的单元格（getError() != 0），
    能正常计算的单元格一律不动，避免把 LibreOffice 算对的值覆盖掉。
    """
    items = cache_map.get(name)
    if not items:
        return 0
    fixed = 0
    for row, col, val, kind in items:
        try:
            cell = sheet.getCellByPosition(col, row)
        except Exception:
            continue
        try:
            if cell.getError() == 0:
                continue
        except Exception:
            continue
        try:
            if kind == "n":
                cell.setValue(float(val))
            elif kind == "b":
                cell.setValue(1.0 if val else 0.0)
            else:
                cell.setString(str(val))
            fixed += 1
        except Exception:
            pass
    return fixed


# --------------------------------------------------------------------------- #
# 参数覆盖（只在用户显式指定时生效；默认完全沿用源文件排版）
# --------------------------------------------------------------------------- #
def apply_overrides(style, args):
    """把命令行覆盖项写进一个页面样式。"""
    if args.landscape == "force":
        # 实测 Calc 的 PDF 导出取 Width/Height 作为页面尺寸：仅改 IsLandscape 而不交换
        # 宽高时，paper=auto 下仍会导出纵向页面；这里显式同步宽高。
        was_landscape = bool(style.IsLandscape)
        style.IsLandscape = True
        if args.paper == "auto" and not was_landscape:
            w, h = style.Width, style.Height
            if w < h:
                style.Width, style.Height = h, w
    elif args.landscape == "portrait":
        was_landscape = bool(style.IsLandscape)
        style.IsLandscape = False
        if args.paper == "auto" and was_landscape:
            w, h = style.Width, style.Height
            if w > h:
                style.Width, style.Height = h, w

    if args.paper != "auto":
        short, long_ = PAPERS[args.paper]
        if style.IsLandscape:
            style.Width, style.Height = long_, short
        else:
            style.Width, style.Height = short, long_

    if args.fit == "width":
        style.ScaleToPages = 0
        style.ScaleToPagesX = 1
        style.ScaleToPagesY = 0
    elif args.fit == "both":
        style.ScaleToPages = 0
        style.ScaleToPagesX = 1
        style.ScaleToPagesY = 1
    elif args.fit == "scale":
        pct = max(10, min(400, args.scale))
        style.ScaleToPages = 0
        style.ScaleToPagesX = 0
        style.ScaleToPagesY = 0
        style.PageScale = pct
    elif args.fit == "auto":
        # 只在源表"完全没设过缩放"时才补一个"所有列压到一页宽"。
        # 源表若已设适应页数或百分比缩放，一律尊重原设置。
        try:
            sx = style.ScaleToPagesX
            sy = style.ScaleToPagesY
            pct = style.PageScale
        except Exception:
            sx, sy, pct = 0, 0, 100
        if sx == 0 and sy == 0 and pct >= 100:
            style.ScaleToPages = 0
            style.ScaleToPagesX = 1
            style.ScaleToPagesY = 0

    if args.margin is not None:
        m = int(round(args.margin * 100))  # cm -> 1/100 mm
        style.LeftMargin = m
        style.RightMargin = m
        style.TopMargin = m
        style.BottomMargin = m

    if args.center:
        style.CenterHorizontally = True

    if args.no_header_footer:
        style.HeaderIsOn = False
        style.FooterIsOn = False


SHEET_OVERRIDE_KEYS = (
    "fit", "scale", "paper", "landscape", "margin", "center",
    "no_header_footer",
)


def _used_bounds(sheet):
    """返回 (末行, 末列) 的 0 起始索引；失败返回 (0, 0)。"""
    try:
        cur = sheet.createCursor()
        cur.gotoEndOfUsedArea(False)
        addr = cur.getRangeAddress()
        return int(addr.EndRow), int(addr.EndColumn)
    except Exception:
        return 0, 0


def sheet_is_empty(sheet):
    """判断空表：忽略仅格式/边框，纯空白字符串视为空。

    优先用 UNO queryContentCells(VALUE|DATETIME|STRING|FORMULA) 只检查含内容的区域，
    避免原实现"已用区域超出 A1 即非空"把仅设置格式的表当作非空导出空白页。
    区域过大时保守认为非空，防止逐格 RPC 拖慢导出。
    """
    if _CellFlags is not None:
        try:
            flags = (_CellFlags.VALUE | _CellFlags.DATETIME
                     | _CellFlags.STRING | _CellFlags.FORMULA)
            ranges = sheet.queryContentCells(flags)
            addresses = ranges.getRangeAddresses()
            if not addresses:
                return True
            checked = 0
            for addr in addresses:
                rows = int(addr.EndRow) - int(addr.StartRow) + 1
                cols = int(addr.EndColumn) - int(addr.StartColumn) + 1
                if rows * cols > 5000 or checked + rows * cols > 20000:
                    return False
                checked += rows * cols
                for r in range(int(addr.StartRow), int(addr.EndRow) + 1):
                    for c in range(int(addr.StartColumn), int(addr.EndColumn) + 1):
                        try:
                            cell = sheet.getCellByPosition(c, r)
                            ctype_raw = cell.getType()
                            ctype = str(getattr(ctype_raw, "value", ctype_raw)).upper()
                            if ctype in ("VALUE", "FORMULA"):
                                # 数值（含 0）或公式均视为有内容
                                return False
                            if ctype == "TEXT":
                                text = cell.getString()
                                if text and text.strip():
                                    return False
                            elif ctype and ctype != "EMPTY":
                                return False
                        except Exception:
                            return False
            return True
        except Exception:
            pass
    # 兼容回退：旧判定逻辑（仅 A1 为空且范围停在 A1）
    try:
        cur = sheet.createCursor()
        cur.gotoEndOfUsedArea(False)
        addr = cur.getRangeAddress()
        if addr.EndColumn > 0 or addr.EndRow > 0:
            return False
        cell = sheet.getCellByPosition(0, 0)
        return (
            cell.getString() == ""
            and cell.getFormula() == ""
        )
    except Exception:
        return False


def parse_repeat_rows(spec):
    """解析跨页重复表头行范围（1 起始），返回 0 起始的 (start_row, end_row)。"""
    text = "1:1" if spec in (None, True) else str(spec).strip()
    if not text:
        text = "1:1"
    match = re.fullmatch(r"\$?(\d+)(?:\s*(?::|-|~|～)\s*\$?(\d+))?", text)
    if not match:
        raise ValueError(
            "无效的 --repeat-header 行范围：%r（示例：1:1、1:2、1）" % (spec,)
        )
    start = int(match.group(1))
    end = int(match.group(2) if match.group(2) is not None else start)
    if start < 1 or end < 1 or start > end:
        raise ValueError("无效的 --repeat-header 行范围：%r（行号从 1 开始且起始不大于结束）" % (spec,))
    return start - 1, end - 1


def decide_auto_layout(paper_w, paper_h, left_margin, right_margin,
                       is_landscape, content_width, fit_ratio=0.98):
    """根据纸张与内容总宽决定是否转横向、是否压到一页宽（纯函数，便于单测）。

    所有长度单位为 1/100 mm；返回 {"landscape": bool, "fit_width": bool, "est_scale": float}。
    仅当横向可用宽度更大时才建议转横向；内容超出可用宽度时建议 fit_width，
    est_scale 为预计缩放比例（<=1），供上层对超宽表给出可读性警告。
    """
    try:
        paper_w = float(paper_w)
        paper_h = float(paper_h)
        content_width = float(content_width)
        left_margin = float(left_margin or 0)
        right_margin = float(right_margin or 0)
    except (TypeError, ValueError):
        return {"landscape": False, "fit_width": False, "est_scale": 1.0}
    result = {"landscape": False, "fit_width": False, "est_scale": 1.0}
    if content_width <= 0 or paper_w <= 0 or paper_h <= 0:
        return result
    long_side, short_side = max(paper_w, paper_h), min(paper_w, paper_h)
    if is_landscape:
        current_width, alt_width = long_side, short_side
    else:
        current_width, alt_width = short_side, long_side
    usable_current = max(1.0, current_width - left_margin - right_margin)
    usable_alt = max(1.0, alt_width - left_margin - right_margin)
    if content_width <= usable_current * fit_ratio:
        return result
    # 横向更宽时优先转横向
    if alt_width > current_width and (content_width > usable_current * fit_ratio):
        result["landscape"] = True
        usable = usable_alt
    else:
        usable = usable_current
    if content_width > usable * fit_ratio:
        result["fit_width"] = True
        result["est_scale"] = max(0.01, min(1.0, usable / content_width))
    else:
        result["est_scale"] = 1.0
    return result


def apply_auto_width(sheet, end_col=None):
    """对已用列设置 OptimalWidth（按内容自动列宽）。返回处理的列数。"""
    if end_col is None:
        _row, end_col = _used_bounds(sheet)
    try:
        cols = sheet.Columns
    except Exception:
        return 0
    fixed = 0
    for idx in range(int(end_col) + 1):
        try:
            cols.getByIndex(idx).OptimalWidth = True
            fixed += 1
        except Exception:
            continue
    return fixed


def apply_repeat_header(sheet, start_row, end_row, end_col=None):
    """为未设置打印标题行的表设置顶端重复行；返回是否实际修改。"""
    if _CellRangeAddress is None:
        return False
    try:
        if bool(sheet.PrintTitleRows):
            return False
    except Exception:
        pass
    if end_col is None:
        _row, end_col = _used_bounds(sheet)
    try:
        sheet_index = int(sheet.getCellRangeByName("A1").getRangeAddress().Sheet)
        addr = _CellRangeAddress()
        addr.Sheet = sheet_index
        addr.StartColumn = 0
        addr.EndColumn = int(end_col)
        addr.StartRow = int(start_row)
        addr.EndRow = int(end_row)
        sheet.TitleRows = addr
        return True
    except Exception:
        return False


def _sheet_content_width(sheet, end_col):
    """累加已用列宽度（1/100 mm），跳过隐藏列。"""
    total = 0
    try:
        cols = sheet.Columns
    except Exception:
        return 0
    for idx in range(int(end_col) + 1):
        try:
            col = cols.getByIndex(idx)
            if bool(getattr(col, "IsVisible", True)):
                total += int(col.Width)
        except Exception:
            continue
    return total


def _current_page_style(doc, sheet, style_snapshot):
    try:
        style_name = sheet.PageStyle
        return doc.StyleFamilies.getByName("PageStyles").getByName(style_name)
    except Exception:
        if style_snapshot:
            return style_snapshot[0][0]
        return None


def plan_sheet_auto_layout(doc, sheet, args, style_snapshot, min_scale=0.5):
    """计算单表自动排版建议，返回 (info, patch_args_dict)。"""
    style = _current_page_style(doc, sheet, style_snapshot)
    if style is None:
        return None, {}
    _end_row, end_col = _used_bounds(sheet)
    content_width = _sheet_content_width(sheet, end_col)
    if content_width <= 0:
        return None, {}
    try:
        paper_w = float(style.Width)
        paper_h = float(style.Height)
        left = float(style.LeftMargin)
        right = float(style.RightMargin)
        is_landscape = bool(style.IsLandscape)
    except Exception:
        return None, {}
    decision = decide_auto_layout(paper_w, paper_h, left, right, is_landscape, content_width)
    patch = {}
    if decision["landscape"] and getattr(args, "landscape", "auto") == "auto":
        patch["landscape"] = "force"
    if decision["fit_width"] and getattr(args, "fit", "auto") not in ("width", "both", "scale"):
        patch["fit"] = "width"
    info = {
        "used_columns": end_col + 1,
        "content_width_mm": round(content_width / 100.0, 1),
        "landscape": decision["landscape"],
        "fit_width": decision["fit_width"],
        "est_scale": round(decision["est_scale"], 3),
        "min_scale": min_scale,
    }
    if decision["est_scale"] < min_scale:
        try:
            print("  [auto-layout] 工作表「%s」宽表预计缩放 %.0f%%（低于建议下限 %.0f%%），"
                  "可考虑 --paper a3 或调整列宽。"
                  % (sheet.Name, decision["est_scale"] * 100, min_scale * 100))
        except Exception:
            pass
    return info, patch


def apply_sheet_overrides(base_args, patch):
    """生成叠加了某张表专属页面设置的 args 副本。"""
    merged = copy.copy(base_args)
    for key, value in (patch or {}).items():
        if key in SHEET_OVERRIDE_KEYS:
            setattr(merged, key, value)
    return merged


def _apply_overrides_all(style_snapshot, override_args):
    for style, _vals in style_snapshot:
        try:
            apply_overrides(style, override_args)
        except Exception:
            pass


def _apply_font_to_target(target, font_name, all_slots):
    if all_slots:
        for prop in ("CharFontName", "CharFontNameComplex"):
            try:
                setattr(target, prop, font_name)
            except Exception:
                pass
    try:
        target.CharFontNameAsian = font_name
    except Exception:
        pass


def apply_font_overrides(sheet, coords, font_name, all_slots=True):
    """字体误用单元格纠偏。

    all_slots=True（符号字体误用）：Latin/Asian/Complex 三个槽位都改；
    all_slots=False（西文字体承载中文）：只改 Asian 槽位，保留原西文字体。
    """
    if not coords or not font_name:
        return 0
    fixed = 0
    for row, col in coords:
        try:
            cell = sheet.getCellByPosition(int(col), int(row))
        except Exception:
            continue
        _apply_font_to_target(cell, font_name, all_slots)
        fixed += 1
    return fixed


# --------------------------------------------------------------------------- #
# 主流程
# --------------------------------------------------------------------------- #
def main():
    if uno is None:
        sys.stderr.write(UNO_HINT)
        sys.exit(3)
    parser = argparse.ArgumentParser()
    parser.add_argument("--port", type=int, required=True)
    parser.add_argument("--input", required=True)
    parser.add_argument("--outdir", required=True)
    parser.add_argument("--sheets", default="", help="逗号分隔的工作表名/序号/区间，留空表示全部")
    parser.add_argument("--exclude-sheets", default="", help="排除的工作表名/序号/区间")
    parser.add_argument("--skip-hidden", action="store_true")
    parser.add_argument("--skip-empty", action="store_true", help="跳过空白工作表")
    parser.add_argument("--fit", default="auto",
                        choices=["auto", "none", "width", "both", "scale"])
    parser.add_argument("--scale", type=int, default=100)
    parser.add_argument("--paper", default="auto",
                        choices=["auto", "a4", "a3", "a5", "b5", "letter", "legal"])
    parser.add_argument("--landscape", default="auto",
                        choices=["auto", "force", "portrait"])
    parser.add_argument("--margin", type=float, default=None, help="页边距，单位 cm")
    parser.add_argument("--center", action="store_true")
    parser.add_argument("--no-header-footer", action="store_true")
    parser.add_argument("--repeat-header", nargs="?", const="1:1", default=None,
                        help="跨页重复表头行（如 1:1、1:2；仅对未设置打印标题的表生效）")
    parser.add_argument("--auto-layout", action="store_true",
                        help="按已用列宽自动选择横向/一页宽")
    parser.add_argument("--auto-width", action="store_true",
                        help="按内容自动调整列宽（OptimalWidth）")
    parser.add_argument("--min-scale", type=float, default=0.5,
                        help="自动排版预计缩放低于该比例时给出警告（0~1）")
    parser.add_argument("--recalc", action="store_true",
                        help="强制重算全部公式（默认不重算，保留 Excel 缓存结果）")
    parser.add_argument("--cache-file", default="",
                        help="Excel 缓存值映射 JSON，用于回填 LibreOffice 算不了的公式")
    parser.add_argument("--font-overrides", default="",
                        help="符号字体误用单元格 JSON")
    parser.add_argument("--sheet-overrides", default="",
                        help="按工作表覆盖页面设置的 JSON")
    parser.add_argument("--font-map", action="append", default=[],
                        help="字体映射 原字体=目标字体，可重复")
    parser.add_argument("--no-font-fix", action="store_true",
                        help="关闭副本字体规范化")
    parser.add_argument("--shared-server", action="store_true",
                        help="复用外部常驻 LibreOffice：导出后不终止 desktop 服务")
    parser.add_argument("--json-out", required=True)
    args = parser.parse_args()

    with open(args.json_out, "w", encoding="utf-8") as fh:
        json.dump({"results": [], "missing": [], "error": "导出未完成"}, fh,
                  ensure_ascii=False)

    repeat_rows = None
    repeat_spec = None
    if args.repeat_header is not None:
        try:
            repeat_rows = parse_repeat_rows(args.repeat_header)
        except ValueError as exc:
            with open(args.json_out, "w", encoding="utf-8") as fh:
                json.dump({
                    "results": [], "missing": [], "invalid": [],
                    "error": str(exc),
                    "hint": "请使用 --repeat-header 1:1 或 1:2 这样的行号/范围。",
                }, fh, ensure_ascii=False)
            sys.stderr.write("  [error] %s\n" % exc)
            sys.exit(2)
        repeat_spec = "1:1" if args.repeat_header is True else str(args.repeat_header)
    min_scale = max(0.05, min(1.0, float(args.min_scale or 0.5)))

    ctx = connect(args.port)
    desktop = ctx.ServiceManager.createInstanceWithContext(
        "com.sun.star.frame.Desktop", ctx
    )

    cache_map = {}
    if args.cache_file and os.path.exists(args.cache_file):
        try:
            with open(args.cache_file, encoding="utf-8") as fh:
                cache_map = json.load(fh)
        except Exception as exc:  # noqa: BLE001
            sys.stderr.write("  [warn] 缓存值文件读取失败: %s\n" % exc)

    font_symbol = {}
    font_asian = {}
    font_override_font = None
    if args.font_overrides and os.path.exists(args.font_overrides):
        try:
            with open(args.font_overrides, encoding="utf-8") as fh:
                payload = json.load(fh)
            font_symbol = payload.get("symbol", {}) or {}
            font_asian = payload.get("asian", {}) or {}
            font_override_font = payload.get("font")
        except Exception as exc:  # noqa: BLE001
            sys.stderr.write("  [warn] 符号字体覆盖文件读取失败: %s\n" % exc)

    sheet_overrides = {}
    if args.sheet_overrides and os.path.exists(args.sheet_overrides):
        try:
            with open(args.sheet_overrides, encoding="utf-8") as fh:
                sheet_overrides = json.load(fh) or {}
        except Exception as exc:  # noqa: BLE001
            sys.stderr.write("  [warn] 分表页面覆盖文件读取失败: %s\n" % exc)

    os.makedirs(args.outdir, exist_ok=True)

    # 只复制一次副本；整份文档也只加载一次
    ext = os.path.splitext(args.input)[1] or ".xlsx"
    copy_path = os.path.join(args.outdir, "_source_copy" + ext)
    shutil.copy2(args.input, copy_path)

    # WPS/Excel 字体规范化：只改副本，不动源文件
    font_info = {
        "skipped": True, "reason": "已关闭字体规范化（--no-font-fix）",
        "replaced": [], "missing": [], "theme_ea": None, "rewritten_entries": [],
    }
    if not args.no_font_fix:
        try:
            font_info = _wps_fonts.rewrite_xlsx_fonts(
                copy_path, _wps_fonts.parse_font_map(args.font_map)
            )
        except Exception as exc:  # noqa: BLE001
            font_info = {
                "skipped": True, "reason": "字体规范化失败：%s" % exc,
                "replaced": [], "missing": [], "theme_ea": None,
                "rewritten_entries": [],
            }
    if font_override_font is None:
        font_override_font = (
            (font_info or {}).get("theme_ea")
            or _wps_fonts.default_cjk_name()
            or "SimSun"
        )

    results = []
    missing = []
    invalid = []
    doc = None
    style_snapshot = []

    try:
        doc = load(desktop, copy_path)
        if doc is None:
            raise RuntimeError(
                "LibreOffice 无法打开：%s（可能设置了打开密码或文件已损坏；"
                "请先用 WPS/Excel 另存为无密码 .xlsx）" % args.input
            )
        sheets = doc.Sheets

        all_names = []
        for i in range(sheets.Count):
            all_names.append(sheets.getByIndex(i).Name)

        selected, missing, excluded, invalid = _wps_fonts.resolve_sheet_selectors(
            all_names, args.sheets, args.exclude_sheets
        )
        plan = []
        for name in all_names:
            if selected is not None and name not in selected:
                continue
            if name in excluded:
                continue
            if args.skip_hidden and not sheets.getByName(name).IsVisible:
                continue
            if args.skip_empty and sheet_is_empty(sheets.getByName(name)):
                continue
            plan.append(name)
        if not plan:
            # 用 JSON 回传错误而不是抛异常：异常会让上层打出一整段 Python traceback，
            # 对拖放使用的用户毫无意义
            if missing or invalid:
                hint = ("请检查 --sheets / --exclude-sheets 里的工作表名/序号是否与工作簿一致"
                        "（含空格、全半角括号）。")
            else:
                reasons = []
                if args.skip_hidden:
                    reasons.append("隐藏表")
                if args.skip_empty:
                    reasons.append("空表")
                if reasons:
                    hint = "工作簿中没有可导出的工作表：全部被跳过（%s）。" % "、".join(reasons)
                else:
                    hint = "工作簿中没有可导出的工作表。"
            with open(args.json_out, "w", encoding="utf-8") as fh:
                json.dump({"results": [], "missing": missing, "invalid": invalid,
                           "fonts": font_info,
                           "error": "没有匹配到可导出的工作表",
                           "hint": hint},
                          fh, ensure_ascii=False)
            sys.stderr.write("  [error] 没有匹配到可导出的工作表\n")
            sys.exit(2)

        # 默认绝不重算：Excel 已把公式结果缓存在文件里，
        # 一旦 forced recalculation，LibreOffice 不支持的函数
        # （VBA 自定义函数、结构化引用、加载项函数等）会变成 #NAME?，
        # 反而把正确的缓存值冲掉。只有显式要求时才重算。
        if args.recalc:
            doc.calculateAll()

        original = snapshot_sheets(sheets)

        # 全局覆盖项先统一写一次；有分表专属覆盖时，临时还原->写专属值->导出->还原回全局值
        style_snapshot = all_page_styles(doc)
        _apply_overrides_all(style_snapshot, args)

        for idx, name in enumerate(plan, start=1):
            safe = "%02d_%s" % (idx, safe_name(name))
            target = os.path.join(args.outdir, safe + ".pdf")
            patched = 0
            custom_applied = False
            try:
                sheet = sheets.getByName(name)

                patch = sheet_overrides.get(name) if isinstance(sheet_overrides, dict) else None
                has_patch = isinstance(patch, dict) and any(k in SHEET_OVERRIDE_KEYS for k in patch)
                sheet_args = apply_sheet_overrides(args, patch) if has_patch else args
                auto_layout_info = None
                if has_patch:
                    restore_all_styles(style_snapshot)
                    _apply_overrides_all(style_snapshot, sheet_args)
                    custom_applied = True
                if getattr(args, "auto_layout", False):
                    auto_layout_info, auto_patch = plan_sheet_auto_layout(
                        doc, sheet, sheet_args, style_snapshot, min_scale
                    )
                    if auto_layout_info is not None:
                        auto_layout_info["applied"] = dict(auto_patch)
                    if auto_patch:
                        sheet_args = apply_sheet_overrides(sheet_args, auto_patch)
                        restore_all_styles(style_snapshot)
                        _apply_overrides_all(style_snapshot, sheet_args)
                        custom_applied = True

                # 隐藏除目标表以外的全部工作表：Calc 导出 PDF 时跳过隐藏表，
                # 其他表仍在文档中，跨表公式引用不会失效。
                # 注意：隐藏表的"打印区域"(PrintAreas) 仍会被当成独立打印作业输出，
                # 导致每个 PDF 末尾混入一页别人的内容，必须一并清空。
                # Calc 不允许隐藏最后一张可见表，因此必须先保证目标表可见。
                if not sheet.IsVisible:
                    sheet.IsVisible = True
                for other_name in original:
                    if other_name == name:
                        continue
                    other = sheets.getByName(other_name)
                    if other.IsVisible:
                        other.IsVisible = False
                    try:
                        if other.PrintAreas:
                            other.PrintAreas = ()
                    except Exception:
                        pass

                try:
                    doc.getCurrentController().setActiveSheet(sheet)
                except Exception:
                    pass

                _row_end, col_end = _used_bounds(sheet)
                repeat_applied = False
                if repeat_rows is not None:
                    repeat_applied = apply_repeat_header(
                        sheet, repeat_rows[0], repeat_rows[1], col_end
                    )
                auto_width_cols = 0
                if getattr(args, "auto_width", False):
                    auto_width_cols = apply_auto_width(sheet, col_end)

                # 回填：LibreOffice 对 EVALUATE 这类 XLM 宏函数、
                # 以及不认识的函数会直接判错误并丢掉 Excel 缓存值，
                # 这里用源文件里保存的缓存值补回去。
                patched = apply_cached_values(sheet, name, cache_map)
                fixed_fonts = apply_font_overrides(
                    sheet, font_symbol.get(name), font_override_font, all_slots=True
                )
                fixed_fonts += apply_font_overrides(
                    sheet, font_asian.get(name), font_override_font, all_slots=False
                )

                doc.storeToURL(
                    to_url(target),
                    (
                        make_prop("FilterName", "calc_pdf_Export"),
                        make_prop(
                            "FilterData",
                            uno.Any(
                                "[]com.sun.star.beans.PropertyValue",
                                (
                                    make_prop("UseLosslessCompression", True),
                                    make_prop("ReduceImageResolution", False),
                                    make_prop("ExportBookmarks", True),
                                    make_prop("CenterWindow", True),
                                    make_prop("EmbedStandardFonts", True),
                                ),
                            ),
                        ),
                    ),
                )

                size = os.path.getsize(target) if os.path.exists(target) else 0
                entry = {"sheet": name, "pdf": target, "bytes": size,
                         "patched": patched, "font_fixed": fixed_fonts}
                if repeat_applied:
                    entry["repeat_header"] = repeat_spec
                if auto_width_cols:
                    entry["auto_width"] = auto_width_cols
                if auto_layout_info is not None:
                    entry["auto_layout"] = auto_layout_info
                results.append(entry)
                try:
                    print("  [%d/%d] %s -> %s" % (idx, len(plan), name,
                                                  os.path.basename(target)))
                except Exception:  # noqa: BLE001 - 日志输出失败不能推翻已成功的导出
                    pass
            except Exception as exc:  # noqa: BLE001
                results.append({"sheet": name, "pdf": None, "error": str(exc)})
                sys.stderr.write("  [error] 工作表「%s」导出失败: %s\n" % (name, exc))
            finally:
                # 复原可见性、打印区域与页面样式，保证下一张表面对的是原始/全局状态
                restore_sheets(sheets, original)
                if custom_applied:
                    restore_all_styles(style_snapshot)
                    _apply_overrides_all(style_snapshot, args)
    finally:
        try:
            restore_all_styles(style_snapshot)
        except Exception:
            pass
        if doc is not None:
            try:
                doc.close(True)
            except Exception:
                pass
        if not getattr(args, "shared_server", False):
            try:
                desktop.terminate()
            except Exception:
                pass
        try:
            os.remove(copy_path)
        except Exception:
            pass

    with open(args.json_out, "w", encoding="utf-8") as fh:
        json.dump({"results": results, "missing": missing, "invalid": invalid,
                   "fonts": font_info}, fh,
                  ensure_ascii=False, indent=2)


if __name__ == "__main__":
    main()

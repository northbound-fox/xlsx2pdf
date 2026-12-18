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
    "letter": (21590, 27940),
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
    while time.time() < deadline:
        try:
            return resolver.resolve(url)
        except Exception as exc:  # noqa: BLE001 - UNO 异常类型不稳定
            last_err = exc
            time.sleep(0.5)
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
        style.IsLandscape = True
    elif args.landscape == "portrait":
        style.IsLandscape = False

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


def sheet_is_empty(sheet):
    """用已用区域判断空表：仅 A1 为空且范围停在 A1 时视为空表。"""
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
        if all_slots:
            for prop in ("CharFontName", "CharFontNameComplex"):
                try:
                    setattr(cell, prop, font_name)
                except Exception:
                    pass
        try:
            cell.CharFontNameAsian = font_name
        except Exception:
            pass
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
                        choices=["auto", "a4", "a3", "letter"])
    parser.add_argument("--landscape", default="auto",
                        choices=["auto", "force", "portrait"])
    parser.add_argument("--margin", type=float, default=None, help="页边距，单位 cm")
    parser.add_argument("--center", action="store_true")
    parser.add_argument("--no-header-footer", action="store_true")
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
            with open(args.json_out, "w", encoding="utf-8") as fh:
                json.dump({"results": [], "missing": missing, "invalid": invalid,
                           "fonts": font_info,
                           "error": "没有匹配到可导出的工作表"},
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
                if isinstance(patch, dict) and any(k in SHEET_OVERRIDE_KEYS for k in patch):
                    target_args = apply_sheet_overrides(args, patch)
                    restore_all_styles(style_snapshot)
                    _apply_overrides_all(style_snapshot, target_args)
                    custom_applied = True

                # 隐藏除目标表以外的全部工作表：Calc 导出 PDF 时跳过隐藏表，
                # 其他表仍在文档中，跨表公式引用不会失效。
                # 注意：隐藏表的"打印区域"(PrintAreas) 仍会被当成独立打印作业输出，
                # 导致每个 PDF 末尾混入一页别人的内容，必须一并清空。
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

                # 目标表若本身隐藏，需临时打开才会被导出
                if not sheet.IsVisible:
                    sheet.IsVisible = True

                try:
                    doc.getCurrentController().setActiveSheet(sheet)
                except Exception:
                    pass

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
                results.append({"sheet": name, "pdf": target, "bytes": size,
                                "patched": patched, "font_fixed": fixed_fonts})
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

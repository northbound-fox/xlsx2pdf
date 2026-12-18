# -*- coding: utf-8 -*-
"""字体兼容与新增功能的自动化测试。

运行：
    python -m unittest discover -s tests -v

- 纯函数/XML 重写测试无需 LibreOffice，始终执行；
- 端到端测试在未安装 LibreOffice/openpyxl/pypdf 时自动跳过。
"""

import json
import os
import shutil
import subprocess
import sys
import tempfile
import unittest
import zipfile
from pathlib import Path
from unittest import mock

ROOT = Path(__file__).resolve().parent.parent
SRC = ROOT / "src"
if str(SRC) not in sys.path:
    sys.path.insert(0, str(SRC))

import northbound_xlsx2pdf as xlsx2pdf_pkg  # noqa: E402
from northbound_xlsx2pdf import cli as xlsx2pdf  # noqa: E402
from northbound_xlsx2pdf import wps_fonts as _wps_fonts  # noqa: E402


def _soffice_or_none():
    try:
        return xlsx2pdf.find_soffice()
    except SystemExit:
        return None


SOFFICE = _soffice_or_none()
try:
    import openpyxl  # noqa: F401
    import pypdf  # noqa: F401
    HAS_DEPS = True
except ImportError:
    HAS_DEPS = False

try:
    import pymupdf  # noqa: F401
    HAS_PYMUPDF = True
except ImportError:
    try:
        import fitz  # noqa: F401
        HAS_PYMUPDF = True
    except ImportError:
        HAS_PYMUPDF = False


def _make_test_workbook(path):
    """生成包含中文字体、西文字体承载中文、符号字体、隐藏表、空表的测试表。"""
    from openpyxl import Workbook
    from openpyxl.styles import Font

    wb = Workbook()
    ws = wb.active
    ws.title = "数据"
    ws.column_dimensions["A"].width = 40
    ws["A1"] = "验工计价汇总表"
    ws["A1"].font = Font(name="Calibri", size=14)
    ws["A2"] = "中文标题（宋体）"
    ws["A2"].font = Font(name="宋体", size=11)
    ws["A3"] = "第6期 中文与符号 ±×÷≤≥√①㎡℃"
    ws["A3"].font = Font(name="Wingdings", size=11)
    ws["A4"] = "缺失字体回退测试"
    ws["A4"].font = Font(name="仿宋_GB2312", size=11)
    ws["B1"] = "数值"
    ws["B2"] = 123.45

    wb.create_sheet("空表")
    hidden = wb.create_sheet("隐藏表")
    hidden["A1"] = "隐藏内容"
    hidden.sheet_state = "hidden"
    tail = wb.create_sheet("尾表")
    tail["A1"] = "尾页中文"
    tail["A1"].font = Font(name="黑体", size=11)
    wb.save(path)


class FontLogicTests(unittest.TestCase):
    def test_resolve_font_aliases_and_fallbacks(self):
        installed = {
            "simsun": "SimSun",
            "fangsong": "FangSong",
            "microsoft yahei": "Microsoft YaHei",
            "楷体_gb2312": "楷体_GB2312",
        }
        self.assertEqual(_wps_fonts.resolve_font("宋体", installed)[0], "SimSun")
        self.assertEqual(_wps_fonts.resolve_font("宋体", installed)[1], "aliased")
        self.assertEqual(_wps_fonts.resolve_font("@宋体", installed)[0], "SimSun")
        self.assertEqual(_wps_fonts.resolve_font("仿宋_GB2312", installed)[0], "FangSong")
        self.assertEqual(_wps_fonts.resolve_font("楷体_GB2312", installed)[0], "楷体_GB2312")
        self.assertEqual(_wps_fonts.resolve_font("楷体_GB2312", installed)[1], "kept")
        target, status = _wps_fonts.resolve_font("WPS华文彩云", installed)
        self.assertEqual(target, "SimSun")
        self.assertEqual(status, "fallback")
        target, status = _wps_fonts.resolve_font("Calibri", installed)
        self.assertEqual((target, status), ("Calibri", "latin_missing"))
        target, status = _wps_fonts.resolve_font(
            "仿宋_GB2312", installed, {"仿宋_GB2312": "FangSong"}
        )
        self.assertEqual((target, status), ("FangSong", "aliased"))

    def test_override_detection(self):
        self.assertTrue(_wps_fonts.needs_cjk_override("第6期中文", "Wingdings"))
        self.assertTrue(_wps_fonts.needs_cjk_override("±×÷≤≥", "Symbol"))
        self.assertFalse(_wps_fonts.needs_cjk_override("ü", "Wingdings"))
        self.assertFalse(_wps_fonts.needs_cjk_override("abc", "Calibri"))
        self.assertTrue(_wps_fonts.needs_asian_override("中文", "Calibri"))
        self.assertFalse(_wps_fonts.needs_asian_override("中文", "宋体"))
        self.assertFalse(_wps_fonts.needs_asian_override("中文", "Wingdings"))
        self.assertFalse(_wps_fonts.needs_asian_override("123", "Calibri"))

    def test_parse_font_map(self):
        self.assertEqual(
            _wps_fonts.parse_font_map(["仿宋_GB2312=仿宋", "bad", "A=B=C"]),
            {"仿宋_GB2312": "仿宋", "A": "B=C"},
        )

    def test_excel_serial_for_cached_dates(self):
        import datetime as dt

        self.assertEqual(xlsx2pdf._excel_serial(dt.date(1899, 12, 30)), 0.0)
        self.assertEqual(xlsx2pdf._excel_serial(dt.date(1900, 1, 1)), 2.0)
        self.assertEqual(xlsx2pdf._excel_serial(dt.time(12, 0)), 0.5)
        self.assertAlmostEqual(
            xlsx2pdf._excel_serial(dt.datetime(2026, 12, 18, 6, 0)), 46374.25, places=6
        )
        self.assertAlmostEqual(xlsx2pdf._excel_serial(dt.timedelta(hours=36)), 1.5)
        aware = dt.datetime(2026, 12, 18, 6, 0, tzinfo=dt.timezone.utc)
        self.assertAlmostEqual(xlsx2pdf._excel_serial(aware), 46374.25, places=6)


class RewriteFontsTests(unittest.TestCase):
    def _build_xlsx(self, path):
        styles = (
            '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
            '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<fonts count="4">'
            '<font><sz val="11"/><name val="&#x5B8B;&#x4F53;"/></font>'
            '<font><b val="1"/></font>'
            '<font><name val="仿宋_GB2312"/></font>'
            '<font><name val="Calibri"/></font>'
            '</fonts></styleSheet>'
        )
        theme = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<a:theme xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main">'
            '<a:themeElements><a:fontScheme name="Office">'
            '<a:majorFont><a:latin typeface="Cambria"/><a:ea typeface=""/>'
            '<a:font script="Hans" typeface="宋体"/></a:majorFont>'
            '<a:minorFont><a:latin typeface="Calibri"/><a:ea typeface=""/>'
            '<a:font script="Hans" typeface="宋体"/></a:minorFont>'
            '</a:fontScheme></a:themeElements></a:theme>'
        )
        shared = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<sst xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<si><r><rPr><rFont val="仿宋_GB2312"/></rPr><t>富文本</t></r></si>'
            '</sst>'
        )
        sheet = (
            '<?xml version="1.0" encoding="UTF-8"?>'
            '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
            '<sheetData><row r="1"><c r="A1" t="inlineStr"><is><r>'
            '<rPr><rFont val="@宋体"/></rPr><t>内联</t></r></is></c></row></sheetData>'
            '</worksheet>'
        )
        with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
            z.writestr("[Content_Types].xml", "<Types/>")
            z.writestr("xl/styles.xml", styles)
            z.writestr("xl/theme/theme1.xml", theme)
            z.writestr("xl/sharedStrings.xml", shared)
            z.writestr("xl/worksheets/sheet1.xml", sheet)
            z.writestr("xl/media/image1.bin", b"\x00\x01\x02binary")

    def test_rewrite_styles_theme_richtext_and_preserve_entries(self):
        tmp = tempfile.mkdtemp(prefix="xlsx2pdf_test_")
        try:
            path = os.path.join(tmp, "book.xlsx")
            self._build_xlsx(path)
            fake = {
                "simsun": "SimSun",
                "fangsong": "FangSong",
                "microsoft yahei": "Microsoft YaHei",
                "calibri": "Calibri",
            }
            with mock.patch.object(_wps_fonts, "get_installed_fonts", return_value=fake):
                info = _wps_fonts.rewrite_xlsx_fonts(path)
            self.assertFalse(info["skipped"])
            self.assertEqual(info["theme_ea"], "SimSun")
            mapping = {(r["from"], r["to"]) for r in info["replaced"]}
            self.assertIn(("宋体", "SimSun"), mapping)
            self.assertIn(("(未指定)", "SimSun"), mapping)
            self.assertIn(("仿宋_GB2312", "FangSong"), mapping)
            self.assertEqual(info["missing"], [])

            with zipfile.ZipFile(path) as z:
                self.assertEqual(
                    z.namelist(),
                    [
                        "[Content_Types].xml", "xl/styles.xml", "xl/theme/theme1.xml",
                        "xl/sharedStrings.xml", "xl/worksheets/sheet1.xml",
                        "xl/media/image1.bin",
                    ],
                )
                self.assertEqual(z.read("xl/media/image1.bin"), b"\x00\x01\x02binary")
                s = z.read("xl/styles.xml").decode("utf-8")
                self.assertIn('<name val="SimSun"/>', s)
                self.assertIn('<name val="FangSong"/>', s)
                self.assertIn('><name val="SimSun"/></font>', s)
                self.assertNotIn("&#x5B8B;", s)
                t = z.read("xl/theme/theme1.xml").decode("utf-8")
                self.assertEqual(t.count('<a:ea typeface="SimSun"/>'), 2)
                self.assertIn('<a:font script="Hans" typeface="SimSun"/>', t)
                ss = z.read("xl/sharedStrings.xml").decode("utf-8")
                self.assertIn('<rFont val="FangSong"/>', ss)
                sh = z.read("xl/worksheets/sheet1.xml").decode("utf-8")
                self.assertIn('<rFont val="SimSun"/>', sh)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_rewrite_skips_when_fonts_unknown(self):
        with mock.patch.object(_wps_fonts, "get_installed_fonts", return_value={}):
            info = _wps_fonts.rewrite_xlsx_fonts("not-used.xlsx")
        self.assertTrue(info["skipped"])


class SheetSelectorTests(unittest.TestCase):
    def test_selectors_names_indices_ranges_and_excludes(self):
        names = ["封面", "明细", "汇总", "草稿", "空表"]
        selected, missing, excluded, invalid = _wps_fonts.resolve_sheet_selectors(
            names, "1,3-4,不存在,9", "4,草稿"
        )
        self.assertEqual(selected, {"封面", "汇总"})
        self.assertEqual(missing, ["不存在"])
        self.assertEqual(invalid, ["9"])
        self.assertIn("草稿", excluded)

        selected, missing, excluded, invalid = _wps_fonts.resolve_sheet_selectors(
            names, "", "2-3"
        )
        self.assertIsNone(selected)
        self.assertEqual(missing, [])
        self.assertEqual(invalid, [])
        self.assertEqual(excluded, {"明细", "汇总"})

    def test_page_range_parsing_and_trim(self):
        self.assertEqual(xlsx2pdf.parse_page_range("1-3,5", 5), [0, 1, 2, 4])
        self.assertEqual(xlsx2pdf.parse_page_range("-2", 5), [0, 1])
        self.assertEqual(xlsx2pdf.parse_page_range("4-", 5), [3, 4])
        self.assertEqual(xlsx2pdf.parse_page_range("3-9,1", 4), [2, 3, 0])
        self.assertEqual(xlsx2pdf.parse_page_range("", 3), [0, 1, 2])
        with self.assertRaises(ValueError):
            xlsx2pdf.parse_page_range("9", 3)
        with self.assertRaises(ValueError):
            xlsx2pdf.parse_page_range("abc", 3)
        if HAS_DEPS:
            import tempfile
            from pypdf import PdfReader, PdfWriter

            tmp = Path(tempfile.mkdtemp(prefix="xlsx2pdf_pages_"))
            try:
                pdf = tmp / "sample.pdf"
                writer = PdfWriter()
                for _ in range(4):
                    writer.add_blank_page(width=200, height=200)
                with open(pdf, "wb") as fh:
                    writer.write(fh)
                self.assertEqual(xlsx2pdf.trim_pdf_pages(pdf, "2-3,4"), 3)
                self.assertEqual(len(PdfReader(str(pdf)).pages), 3)
            finally:
                shutil.rmtree(tmp, ignore_errors=True)

    def test_apply_sheet_overrides(self):
        import argparse
        from northbound_xlsx2pdf import lo_export as _lo_export

        base = argparse.Namespace(
            fit="auto", scale=100, paper="auto", landscape="auto",
            margin=None, center=False, no_header_footer=False, header="x",
        )
        merged = _lo_export.apply_sheet_overrides(
            base, {"paper": "a3", "landscape": "force", "unknown": 1}
        )
        self.assertEqual(merged.paper, "a3")
        self.assertEqual(merged.landscape, "force")
        self.assertEqual(merged.fit, "auto")
        self.assertEqual(merged.header, "x")
        self.assertFalse(hasattr(merged, "unknown"))
        self.assertEqual(base.paper, "auto")  # 原对象不被修改


class FeatureUnitTests(unittest.TestCase):
    def test_load_config_file(self):
        tmp = tempfile.mkdtemp(prefix="xlsx2pdf_cfg_")
        try:
            cfg = os.path.join(tmp, "cfg.json")
            with open(cfg, "w", encoding="utf-8") as fh:
                json.dump({
                    "options": {
                        "skip_hidden": True,
                        "font-map": {"宋体": "SimSun"},
                        "sheets": ["封面", 2],
                        "page_range": "1-2",
                        "upgrade_xls": True,
                        "next_tick": 1,
                    },
                    "sheet_overrides": {
                        "明细": {"paper": "a3", "landscape": "force", "page_range": "2-3", "bad": 1},
                        "无覆盖": {},
                    },
                }, fh, ensure_ascii=False)
            defaults, overrides = xlsx2pdf.load_config_file(cfg)
            self.assertTrue(defaults["skip_hidden"])
            self.assertEqual(defaults["font_map"], ["宋体=SimSun"])
            self.assertEqual(defaults["sheets"], "封面,2")
            self.assertEqual(defaults["page_range"], "1-2")
            self.assertTrue(defaults["upgrade_xls"])
            self.assertNotIn("next_tick", defaults)
            self.assertEqual(
                overrides,
                {"明细": {"paper": "a3", "landscape": "force", "page_range": "2-3"}},
            )
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_expand_inputs_directory_and_lock_files(self):
        tmp = tempfile.mkdtemp(prefix="xlsx2pdf_dir_")
        try:
            root = Path(tmp)
            (root / "sub").mkdir()
            for rel in ("b.xlsx", "a.xls", "~$lock.xlsx", "note.txt", "sub/c.xlsx"):
                (root / rel).write_bytes(b"x")
            flat = xlsx2pdf.expand_inputs([str(root)])
            self.assertEqual([Path(p).name for p in flat], ["a.xls", "b.xlsx"])
            self.assertNotIn("~$lock.xlsx", [Path(p).name for p in flat])
            rec = xlsx2pdf.expand_inputs([str(root)], recursive=True)
            self.assertEqual(
                [Path(p).name for p in rec], ["a.xls", "b.xlsx", "c.xlsx"]
            )
            # 文件保持原样、重复输入去重
            one = xlsx2pdf.expand_inputs([str(root / "a.xls"), str(root / "a.xls")])
            self.assertEqual(one, [str(root / "a.xls")])
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_convert_api_option_normalization(self):
        self.assertEqual(xlsx2pdf._options_to_argv({}), [])
        argv = xlsx2pdf._options_to_argv({
            "sheets": ["1", "3-5"],
            "exclude_sheets": ["草稿"],
            "no_merge": True,
            "page_number": True,
            "skip-empty": True,
            "font_map": {"宋体": "SimSun"},
            "margin": 1.5,
            "page_range": "1-2",
            "watermark_image": "logo.png",
            "upgrade_xls": True,
            "reuse_soffice": True,
            "header": None,
            "center": False,
        })
        self.assertEqual(argv[:2], ["--sheets", "1,3-5"])
        self.assertIn("--exclude-sheets", argv)
        self.assertIn("--no-merge", argv)
        self.assertIn("--page-number", argv)
        self.assertIn("--skip-empty", argv)
        self.assertIn("--font-map", argv)
        self.assertIn("宋体=SimSun", argv)
        self.assertIn("--margin", argv)
        self.assertIn("1.5", argv)
        self.assertIn("--page-range", argv)
        self.assertIn("--watermark-image", argv)
        self.assertIn("--upgrade-xls", argv)
        self.assertIn("--reuse-soffice", argv)
        self.assertNotIn("--header", argv)
        self.assertNotIn("--center", argv)
        with self.assertRaises(ValueError):
            xlsx2pdf._options_to_argv({"input": "x.xlsx"})
        self.assertRegex(xlsx2pdf_pkg.__version__, r"^\d+\.\d+\.\d+")

    def test_report_paths_and_stamp_text(self):
        import argparse

        args = argparse.Namespace(report="out/report.json")
        single = xlsx2pdf.report_path_for(args, "C:/x/a.xlsx", False)
        self.assertTrue(single.endswith("a.xlsx") is False)
        self.assertTrue(single.endswith("report.json"))
        multi = xlsx2pdf.report_path_for(args, "C:/x/a.xlsx", True)
        self.assertEqual(Path(multi).name, "a_report.json")
        dir_args = argparse.Namespace(report="out/")
        self.assertEqual(
            Path(xlsx2pdf.report_path_for(dir_args, "C:/x/a.xlsx", False)).name,
            "a_report.json",
        )
        self.assertIsNone(
            xlsx2pdf.report_path_for(argparse.Namespace(report=None), "a.xlsx", False)
        )
        self.assertEqual(
            xlsx2pdf.format_stamp_text("第{page}页/共{pages}页 {file}", 2, 5, "表"),
            "第2页/共5页 表",
        )


@unittest.skipUnless(SOFFICE and HAS_DEPS, "需要 LibreOffice、openpyxl、pypdf 才能跑端到端测试")
class EndToEndTests(unittest.TestCase):
    def setUp(self):
        self.tmp = tempfile.mkdtemp(prefix="xlsx2pdf_e2e_")
        self.root = Path(self.tmp)
        self.xlsx = self.root / "测试工作簿.xlsx"
        _make_test_workbook(self.xlsx)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def _run(self, *args, timeout=180):
        cmd = [sys.executable, str(ROOT / "xlsx2pdf.py"), *map(str, args)]
        env = dict(os.environ)
        env["PYTHONIOENCODING"] = "utf-8"
        return subprocess.run(
            cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, encoding="utf-8", errors="replace", env=env, timeout=timeout,
        )

    @unittest.skipUnless(HAS_PYMUPDF, "需要可选依赖 pymupdf 才能测试叠印功能")
    def test_fonts_selectors_stamps_and_report(self):
        outdir = self.root / "out"
        report = self.root / "report.json"
        proc = self._run(
            self.xlsx, "--outdir", outdir,
            "--sheets", "1-4", "--exclude-sheets", "2", "--skip-hidden", "--skip-empty",
            "--header", "{file} 内部资料", "--footer", "项目部",
            "--page-number", "--watermark", "内部资料 禁止外传",
            "--watermark-image", str(ROOT / "docs" / "demo.png"),
            "--watermark-image-opacity", "0.06", "--watermark-image-scale", "0.3",
            "--report", report,
        )
        self.assertEqual(proc.returncode, 0, proc.stdout)
        self.assertIn("字体纠偏", proc.stdout)
        self.assertIn("字体兼容", proc.stdout)
        self.assertNotIn("注意：以下 PDF 含有 Excel 错误值", proc.stdout)
        self.assertNotIn("字体嵌入风险", proc.stdout)

        # 筛选结果：排除空表/隐藏表后只剩 数据、尾表
        split_pdfs = sorted(outdir.glob("[0-9][0-9]_*.pdf"))
        self.assertEqual([p.name for p in split_pdfs], ["01_数据.pdf", "02_尾表.pdf"])
        merged = outdir / "测试工作簿_合并.pdf"
        self.assertTrue(merged.is_file())

        # 字体审计：不应有 Type3 / 未嵌入 / 缺 ToUnicode
        audit = xlsx2pdf.audit_pdf_fonts(merged)
        self.assertEqual(audit, {}, audit)
        self.assertGreater(merged.stat().st_size, 0)

        data = json.loads(report.read_text(encoding="utf-8"))
        self.assertEqual([s["name"] for s in data["sheets"]], ["数据", "尾表"])
        self.assertTrue(data["summary"]["font_fixed"] > 0)
        self.assertEqual(data["font_audit"], {})
        self.assertEqual(data["formula_errors"], {})
        self.assertTrue(data["merged"]["pages"] >= 2)
        self.assertGreater(data["summary"]["pages"], 0)
        self.assertNotEqual(data["fonts"].get("skipped"), True)
        self.assertTrue(data["stamped"])

        # 文本提取：中文、符号、页码、水印都在，且无乱码替换符
        from pypdf import PdfReader

        reader = PdfReader(str(merged))
        text = "\n".join(p.extract_text() or "" for p in reader.pages)
        self.assertIn("验工计价汇总表", text)
        self.assertIn("中文与符号", text)
        self.assertIn("±×÷", text)
        self.assertIn("第 1 页 / 共 ", text)
        self.assertIn("内部资料 禁止外传", text)
        self.assertIn("内部资料", text)
        self.assertNotIn("\ufffd", text)

        # 若安装了 pymupdf，再核对书签与逐页文本
        try:
            import pymupdf
            doc = pymupdf.open(str(merged))
            self.assertGreaterEqual(len(doc.get_toc()), 1)
            self.assertIn("内部资料 禁止外传", doc[0].get_text())
            self.assertGreaterEqual(len(doc[0].get_images()), 1)
            doc.close()
        except ImportError:
            pass

        # 字体报告：应规范了宋体/黑体/缺失字体（具体目标取决于本机已安装字体）
        replaced_from = {r["from"]: r["to"] for r in data["fonts"]["replaced"]}
        installed = _wps_fonts.get_installed_fonts()
        expected_song = _wps_fonts.resolve_font("宋体", installed)[0]
        self.assertEqual(replaced_from.get("宋体"), expected_song)

    def test_list_sheets_and_config_per_sheet_override(self):
        proc = self._run(self.xlsx, "--list-sheets")
        self.assertEqual(proc.returncode, 0, proc.stdout)
        for name in ("数据", "空表", "隐藏表", "尾表"):
            self.assertIn(name, proc.stdout)
        self.assertIn("hidden", proc.stdout)

        cfg = self.root / "cfg.json"
        cfg.write_text(json.dumps({
            "options": {"skip_hidden": True, "font_map": {"Calibri": "Arial"}},
            "sheet_overrides": {
                "尾表": {"paper": "a3", "landscape": "force", "margin": 1.0}
            },
        }, ensure_ascii=False), encoding="utf-8")
        outdir = self.root / "out_cfg"
        report = self.root / "cfg_report.json"
        proc = self._run(
            self.xlsx, "--config", cfg, "--outdir", outdir,
            "--no-merge", "--report", report,
        )
        self.assertEqual(proc.returncode, 0, proc.stdout)
        data = json.loads(report.read_text(encoding="utf-8"))
        self.assertEqual(data["font_audit"], {})
        self.assertIn(("Calibri", "Arial"),
                      {(r["from"], r["to"]) for r in data["fonts"]["replaced"]})
        from pypdf import PdfReader

        pdfs = {p.name: p for p in outdir.glob("[0-9][0-9]_*.pdf")}
        # 数据表默认 A4；空表会被导出？未加 --skip-empty 时 openpyxl 空表仍会被 LibreOffice 导出为 0 页或被跳过
        tail = pdfs.get("04_尾表.pdf") or pdfs.get("03_尾表.pdf")
        self.assertIsNotNone(tail, list(pdfs))
        box = PdfReader(str(tail)).pages[0].mediabox
        self.assertGreater(float(box.width), 1000)   # A3 横向约 1191pt
        self.assertLess(float(box.height), 900)
        data_pdf = pdfs.get("01_数据.pdf")
        self.assertIsNotNone(data_pdf)
        box = PdfReader(str(data_pdf)).pages[0].mediabox
        self.assertLess(float(box.width), 700)       # A4 纵向约 595pt

    def test_convert_api(self):
        from northbound_xlsx2pdf import convert

        outdir = self.root / "api_out"
        report = convert(
            self.xlsx, outdir=outdir, sheets=["1"], no_merge=True, skip_hidden=True
        )
        self.assertEqual([s["name"] for s in report["sheets"]], ["数据"])
        self.assertGreater(report["summary"]["font_fixed"], 0)
        self.assertLessEqual(len(report["font_audit"]), 1)
        self.assertTrue(any(outdir.glob("01_数据.pdf")))
        with self.assertRaises(ValueError):
            convert(self.xlsx, input="bad")

    def test_batch_directory_parallel_and_per_file_reports(self):
        batch = self.root / "批量"
        batch.mkdir()
        shutil.copy2(self.xlsx, batch / "甲.xlsx")
        shutil.copy2(self.xlsx, batch / "乙.xlsx")
        (batch / "~$临时锁定.xlsx").write_bytes(b"lock")
        outdir = self.root / "batch_out"
        report_dir = self.root / "reports"
        proc = self._run(
            batch, "--jobs", "2", "--outdir", outdir,
            "--no-merge", "--report", report_dir,
        )
        self.assertEqual(proc.returncode, 0, proc.stdout)
        self.assertIn("并行转换 2 个文件", proc.stdout)
        reports = sorted(p.name for p in report_dir.glob("*.json"))
        self.assertEqual(reports, ["乙_report.json", "甲_report.json"])
        for stem in ("甲", "乙"):
            self.assertTrue((outdir / stem).is_dir(), stem)
            self.assertTrue(any((outdir / stem).glob("*.pdf")))


if __name__ == "__main__":
    unittest.main(verbosity=2)

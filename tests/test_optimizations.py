# -*- coding: utf-8 -*-
"""优化项与边界场景的单元测试（不依赖 LibreOffice 的用例始终执行）。

运行：
    python -m unittest discover -s tests -v
"""

import argparse
import json
import os
import re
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

try:
    import pypdf  # noqa: F401
    HAS_PYPDF = True
except ImportError:  # pragma: no cover
    HAS_PYPDF = False


def _soffice_or_none():
    try:
        return xlsx2pdf.find_soffice()
    except SystemExit:
        return None


SOFFICE = _soffice_or_none()

try:
    from openpyxl import Workbook
    from openpyxl.styles import Font
    HAS_OPENPYXL = True
except ImportError:  # pragma: no cover
    HAS_OPENPYXL = False


def _patch_cached(xml, ref, value, attrs=""):
    # 新版 openpyxl 写 <f>...</f><v></v>，旧版（如 Python 3.8 环境）可能省略空 <v> 标签
    pattern = re.compile(
        r'<c r="%s"([^>]*)>(<f[^>]*>.*?</f>)(?:<v>.*?</v>|<v\s*/>)?</c>' % re.escape(ref)
    )
    match = pattern.search(xml)
    if not match:
        raise AssertionError("未找到单元格 %s 的公式" % ref)
    replacement = '<c r="%s"%s>%s<v>%s</v></c>' % (ref, attrs, match.group(2), value)
    return xml[:match.start()] + replacement + xml[match.end():]


def _build_cached_workbook(path):
    """构造含公式缓存值、数组公式、字体误用、隐藏表与打印标题的工作簿。"""
    wb = Workbook()
    ws = wb.active
    ws.title = "数据"
    ws["A1"] = "中文标题"
    ws["A1"].font = Font(name="Calibri")
    ws["A2"] = "中文"
    ws["A2"].font = Font(name="Wingdings")
    ws["A3"] = "文本"
    ws["A3"].font = Font(name="宋体")
    ws["B1"] = 1
    ws["B2"] = 2.5
    ws["C1"] = "=B1+B2"
    ws["C2"] = "=TRUE()"
    ws["C3"] = '="结果"'
    ws["C4"] = "=NA()"
    ws["D1"] = "=EVALUATE(B1)"
    ws.print_title_rows = "1:1"
    hidden = wb.create_sheet("隐藏")
    hidden["A1"] = "隐藏内容"
    hidden.sheet_state = "hidden"
    wb.save(path)

    with zipfile.ZipFile(path) as zin:
        entries = {item.filename: zin.read(item.filename) for item in zin.infolist()}
    xml = entries["xl/worksheets/sheet1.xml"].decode("utf-8")
    xml = _patch_cached(xml, "C1", "3.5")
    xml = _patch_cached(xml, "C2", "1", ' t="b"')
    xml = _patch_cached(xml, "C3", "结果", ' t="str"')
    xml = _patch_cached(xml, "C4", "#N/A", ' t="e"')
    xml = re.sub(r"<f>EVALUATE\(B1\)</f>", '<f t="array" ref="D1">EVALUATE(B1)</f>', xml)
    xml = _patch_cached(xml, "D1", "7")
    entries["xl/worksheets/sheet1.xml"] = xml.encode("utf-8")
    with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as zout:
        for name, data in entries.items():
            zout.writestr(name, data)


class FontFastPathTests(unittest.TestCase):
    def test_symbol_and_asian_override_edge_cases(self):
        # PUA / Latin-1 字符保持符号字体原用法
        self.assertFalse(_wps_fonts.needs_cjk_override("ü", "Wingdings"))
        self.assertFalse(_wps_fonts.needs_cjk_override("þ", "Wingdings"))
        self.assertFalse(_wps_fonts.needs_cjk_override("\ue000", "Wingdings"))
        self.assertFalse(_wps_fonts.needs_cjk_override("abc", "Wingdings"))
        # 中文 / 通用符号 / 全角 / Latin-1 运算符需要纠偏
        self.assertTrue(_wps_fonts.needs_cjk_override("中文", "Wingdings"))
        self.assertTrue(_wps_fonts.needs_cjk_override("±×÷", "Symbol"))
        self.assertTrue(_wps_fonts.needs_cjk_override("¬", "Symbol"))
        self.assertTrue(_wps_fonts.needs_cjk_override("①㎡", "Wingdings"))
        self.assertTrue(_wps_fonts.needs_cjk_override("😀", "Wingdings"))

        self.assertTrue(_wps_fonts.needs_asian_override("中文", "Calibri"))
        self.assertTrue(_wps_fonts.needs_asian_override("ＡＢ", "Calibri"))
        self.assertFalse(_wps_fonts.needs_asian_override("abc", "Calibri"))
        self.assertFalse(_wps_fonts.needs_asian_override("café", "Calibri"))
        self.assertFalse(_wps_fonts.needs_asian_override("中文", "宋体"))
        self.assertFalse(_wps_fonts.needs_asian_override("中文", "Wingdings"))
        self.assertFalse(_wps_fonts.needs_asian_override("", "Calibri"))

    def test_rewrite_counts_repeated_fonts_and_streams_binary(self):
        tmp = tempfile.mkdtemp(prefix="xlsx2pdf_opt_")
        try:
            path = Path(tmp) / "book.xlsx"
            styles = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<fonts count="3">'
                '<font><name val="宋体"/></font>'
                '<font><name val="宋体"/></font>'
                '<font><name val="宋体"/></font>'
                '</fonts></styleSheet>'
            )
            blob = bytes(range(256)) * 4096  # 1MB 二进制，应原样流式拷贝
            with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
                z.writestr("xl/styles.xml", styles)
                z.writestr("xl/media/image1.bin", blob)
            fake = {"simsun": "SimSun"}
            with mock.patch.object(_wps_fonts, "get_installed_fonts", return_value=fake):
                info = _wps_fonts.rewrite_xlsx_fonts(path)
            replace = [r for r in info["replaced"] if r["from"] == "宋体"]
            self.assertEqual(len(replace), 1)
            self.assertEqual(replace[0]["to"], "SimSun")
            self.assertEqual(replace[0]["count"], 3)
            with zipfile.ZipFile(path) as z:
                self.assertEqual(z.namelist(), ["xl/styles.xml", "xl/media/image1.bin"])
                self.assertEqual(z.read("xl/media/image1.bin"), blob)
                self.assertEqual(z.read("xl/styles.xml").decode("utf-8").count("SimSun"), 3)
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_rewrite_noop_keeps_file_valid(self):
        tmp = tempfile.mkdtemp(prefix="xlsx2pdf_noop_")
        try:
            path = Path(tmp) / "book.xlsx"
            styles = (
                '<?xml version="1.0" encoding="UTF-8"?>'
                '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">'
                '<fonts count="1"><font><name val="SimSun"/></font></fonts></styleSheet>'
            )
            with zipfile.ZipFile(path, "w", zipfile.ZIP_DEFLATED) as z:
                z.writestr("xl/styles.xml", styles)
            fake = {"simsun": "SimSun"}
            with mock.patch.object(_wps_fonts, "get_installed_fonts", return_value=fake):
                info = _wps_fonts.rewrite_xlsx_fonts(path)
            self.assertEqual(info["rewritten_entries"], [])
            with zipfile.ZipFile(path) as z:
                self.assertIn("SimSun", z.read("xl/styles.xml").decode("utf-8"))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    def test_clear_font_cache(self):
        calls = {"n": 0}

        def fake_enum():
            calls["n"] += 1
            return {"simsun": "SimSun"}

        with mock.patch.object(_wps_fonts, "_get_installed_fonts_uncached", side_effect=fake_enum):
            _wps_fonts.clear_font_cache()
            a = _wps_fonts.get_installed_fonts()
            b = _wps_fonts.get_installed_fonts()
            self.assertIs(a, b)
            self.assertEqual(calls["n"], 1)
            _wps_fonts.clear_font_cache()
            _wps_fonts.get_installed_fonts()
            self.assertEqual(calls["n"], 2)
        _wps_fonts.clear_font_cache()


class PdfPipelineTests(unittest.TestCase):
    @unittest.skipUnless(
        __import__("importlib").util.find_spec("pypdf") is not None, "需要 pypdf")
    def test_inspect_pdf_pages_and_merge_fallback_name(self):
        import builtins
        from pypdf import PdfReader, PdfWriter

        tmp = Path(tempfile.mkdtemp(prefix="xlsx2pdf_pdf_"))
        try:
            items = []
            for idx in (1, 2):
                pdf = tmp / ("s%d.pdf" % idx)
                writer = PdfWriter()
                for _ in range(idx):
                    writer.add_blank_page(width=200, height=200)
                with open(pdf, "wb") as fh:
                    writer.write(fh)
                items.append({"sheet": "表%d" % idx, "pdf": str(pdf)})

            info = xlsx2pdf.inspect_pdf(items[1]["pdf"])
            self.assertEqual(info["pages"], 2)
            self.assertEqual(info["errors"], {})
            self.assertEqual(info["fonts"], {})
            self.assertEqual(
                xlsx2pdf.inspect_pdf(items[1]["pdf"], check_errors=False, check_fonts=False),
                {"pages": 2, "errors": {}, "fonts": {}},
            )
            self.assertEqual(xlsx2pdf.scan_pdf_errors(items[0]["pdf"]), {})
            self.assertEqual(xlsx2pdf.audit_pdf_fonts(items[0]["pdf"]), {})

            out = tmp / "merged.pdf"
            real_open = builtins.open

            def fake_open(file, mode="r", *args, **kwargs):
                if str(file) == str(out) and "w" in mode:
                    raise PermissionError("locked for test")
                return real_open(file, mode, *args, **kwargs)

            with mock.patch("builtins.open", side_effect=fake_open):
                pages, target = xlsx2pdf.merge_pdfs(items, out, title="测试")
            self.assertEqual(pages, 3)
            self.assertEqual(Path(target).name, "merged_2.pdf")
            self.assertEqual(items[0]["pages"], 1)
            self.assertEqual(items[1]["pages"], 2)
            merged = PdfReader(str(target))
            try:
                self.assertEqual(len(merged.pages), 3)
            finally:
                merged.close()
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    @unittest.skipUnless(
        __import__("importlib").util.find_spec("pymupdf") is not None, "需要 pymupdf")
    def test_inspect_pdf_detects_calc_error(self):
        import pymupdf

        tmp = Path(tempfile.mkdtemp(prefix="xlsx2pdf_pdf_err_"))
        try:
            pdf = tmp / "err.pdf"
            doc = pymupdf.open()
            page = doc.new_page()
            page.insert_text((72, 72), "#CALC! #NAME?")
            doc.save(str(pdf))
            doc.close()
            info = xlsx2pdf.inspect_pdf(pdf)
            self.assertEqual(info["pages"], 1)
            self.assertEqual(info["errors"], {1: ["#CALC!", "#NAME?"]})
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


class EnvAndTeeTests(unittest.TestCase):
    def test_find_soffice_is_cached(self):
        calls = {"n": 0}
        target = xlsx2pdf.SOFFICE_CANDIDATES[0]

        def fake_isfile(path):
            calls["n"] += 1
            return path == target

        xlsx2pdf._detect_soffice.cache_clear()
        try:
            with mock.patch.object(xlsx2pdf.os.path, "isfile", side_effect=fake_isfile):
                self.assertEqual(xlsx2pdf.find_soffice(), target)
                self.assertEqual(xlsx2pdf.find_soffice(), target)
            self.assertEqual(calls["n"], 1)
        finally:
            xlsx2pdf._detect_soffice.cache_clear()

    def test_install_tee_and_restore(self):
        tmp = tempfile.mkdtemp(prefix="xlsx2pdf_tee_")
        try:
            log = Path(tmp) / "run.log"
            original = (sys.stdout, sys.stderr)
            saved = xlsx2pdf.install_tee(str(log))
            try:
                print("tee-测试-line")
                sys.stdout.flush()
            finally:
                xlsx2pdf.restore_tee(saved)
            self.assertEqual((sys.stdout, sys.stderr), original)
            self.assertIn("tee-测试-line", log.read_text(encoding="gbk", errors="replace"))
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


@unittest.skipUnless(HAS_OPENPYXL, "需要 openpyxl")
class ApiConsistencyTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="xlsx2pdf_api_"))
        self.xlsx = self.tmp / "list.xlsx"
        wb = Workbook()
        ws = wb.active
        ws.title = "可见表"
        ws["A1"] = "内容"
        wb.create_sheet("空表")
        hidden = wb.create_sheet("隐藏表")
        hidden["A1"] = "x"
        hidden.sheet_state = "hidden"
        wb.save(self.xlsx)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_list_sheets_api_and_errors(self):
        result = xlsx2pdf_pkg.convert(self.xlsx, list_sheets=True)
        self.assertEqual(Path(result["source"]).name, "list.xlsx")
        names = [s["name"] for s in result["sheets"]]
        self.assertEqual(names, ["可见表", "空表", "隐藏表"])
        self.assertEqual([s["index"] for s in result["sheets"]], [1, 2, 3])
        self.assertEqual(result["sheets"][2]["state"], "hidden")
        self.assertTrue(result["sheets"][0]["nonempty"])
        self.assertFalse(result["sheets"][1]["nonempty"])
        self.assertFalse((self.tmp / "list_PDF").exists())

        missing = self.tmp / "不存在.xlsx"
        with self.assertRaises(xlsx2pdf_pkg.Xlsx2PdfError):
            xlsx2pdf_pkg.convert(missing, list_sheets=True)
        with self.assertRaises(xlsx2pdf_pkg.Xlsx2PdfError):
            xlsx2pdf_pkg.convert(missing, no_merge=True)

        txt = self.tmp / "a.txt"
        txt.write_text("x", encoding="utf-8")
        with self.assertRaises(xlsx2pdf_pkg.Xlsx2PdfError):
            xlsx2pdf_pkg.convert(txt, list_sheets=True)


class LayoutAndOptionTests(unittest.TestCase):
    def test_version_consistent_with_pyproject(self):
        pyproject = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
        match = re.search(r'(?m)^version\s*=\s*"([^"]+)"', pyproject)
        self.assertIsNotNone(match)
        self.assertEqual(xlsx2pdf_pkg.__version__, match.group(1))
        self.assertRegex(xlsx2pdf_pkg.__version__, r"^\d+\.\d+\.\d+$")

    def test_should_share_soffice_for_serial_batches(self):
        ns = argparse.Namespace(soffice_port=None, reuse_soffice=False)
        self.assertFalse(xlsx2pdf.should_share_soffice(ns, 1, 1))
        self.assertTrue(xlsx2pdf.should_share_soffice(ns, 3, 1))
        self.assertFalse(xlsx2pdf.should_share_soffice(ns, 3, 2))
        ns.soffice_port = 2002
        self.assertFalse(xlsx2pdf.should_share_soffice(ns, 3, 1))

    def test_parse_repeat_rows(self):
        parse = xlsx2pdf._lo_export.parse_repeat_rows
        self.assertEqual(parse("1:1"), (0, 0))
        self.assertEqual(parse("1:2"), (0, 1))
        self.assertEqual(parse("2"), (1, 1))
        self.assertEqual(parse("$1:$2"), (0, 1))
        self.assertEqual(parse("1-2"), (0, 1))
        self.assertEqual(parse(True), (0, 0))
        self.assertEqual(parse(None), (0, 0))
        for bad in ("abc", "0", "3:1", "1:", ":2", "-1"):
            with self.assertRaises(ValueError):
                parse(bad)

    def test_decide_auto_layout(self):
        decide = xlsx2pdf._lo_export.decide_auto_layout
        self.assertEqual(
            decide(21000, 29700, 0, 0, False, 15000),
            {"landscape": False, "fit_width": False, "est_scale": 1.0},
        )
        # 纵向放不下但横向能放下 -> 转横向且无需缩放
        res = decide(21000, 29700, 0, 0, False, 25000)
        self.assertTrue(res["landscape"])
        self.assertFalse(res["fit_width"])
        self.assertEqual(res["est_scale"], 1.0)
        # 横向也放不下 -> 转横向并压到一页宽
        res = decide(21000, 29700, 0, 0, False, 40000)
        self.assertTrue(res["landscape"])
        self.assertTrue(res["fit_width"])
        self.assertAlmostEqual(res["est_scale"], 29700 / 40000.0, places=3)
        # 已是横向 -> 不重复转横向，直接缩放
        res = decide(29700, 21000, 0, 0, True, 40000)
        self.assertFalse(res["landscape"])
        self.assertTrue(res["fit_width"])
        self.assertAlmostEqual(res["est_scale"], 29700 / 40000.0, places=3)
        # 内容为空/纸张非法不改变
        self.assertEqual(
            decide(21000, 29700, 0, 0, False, 0),
            {"landscape": False, "fit_width": False, "est_scale": 1.0},
        )

    def test_apply_overrides_landscape_swaps_page_dimensions(self):
        import argparse
        apply_overrides = xlsx2pdf._lo_export.apply_overrides

        class FakeStyle:
            IsLandscape = False
            Width = 21000
            Height = 29700
            ScaleToPages = 0
            ScaleToPagesX = 0
            ScaleToPagesY = 0
            PageScale = 100
            LeftMargin = RightMargin = TopMargin = BottomMargin = 0
            CenterHorizontally = False
            HeaderIsOn = FooterIsOn = True

        base = dict(fit="none", scale=100, paper="auto", margin=None,
                    center=False, no_header_footer=False)
        style = FakeStyle()
        apply_overrides(style, argparse.Namespace(landscape="force", **base))
        self.assertTrue(style.IsLandscape)
        self.assertEqual((style.Width, style.Height), (29700, 21000))
        apply_overrides(style, argparse.Namespace(landscape="portrait", **base))
        self.assertFalse(style.IsLandscape)
        self.assertEqual((style.Width, style.Height), (21000, 29700))
        apply_overrides(style, argparse.Namespace(landscape="force", **dict(base, paper="a3")))
        self.assertEqual((style.Width, style.Height), (42000, 29700))
        self.assertIn("b5", xlsx2pdf._lo_export.PAPERS)
        self.assertIn("legal", xlsx2pdf._lo_export.PAPERS)
        args = xlsx2pdf.build_parser().parse_args(["x.xlsx", "--paper", "b5"])
        self.assertEqual(args.paper, "b5")

    def test_config_accepts_wave2_keys(self):
        tmp = tempfile.mkdtemp(prefix="xlsx2pdf_cfg2_")
        try:
            cfg = Path(tmp) / "cfg.json"
            cfg.write_text(json.dumps({
                "options": {
                    "repeat_header": "1:2",
                    "auto_layout": True,
                    "auto_width": True,
                    "min_scale": 0.4,
                    "quiet": True,
                    "verbose": True,
                    "no_audit": True,
                }
            }), encoding="utf-8")
            defaults, _overrides = xlsx2pdf.load_config_file(cfg)
            self.assertEqual(defaults["repeat_header"], "1:2")
            self.assertTrue(defaults["auto_layout"])
            self.assertTrue(defaults["auto_width"])
            self.assertTrue(defaults["quiet"])
            self.assertTrue(defaults["no_audit"])
        finally:
            shutil.rmtree(tmp, ignore_errors=True)


@unittest.skipUnless(SOFFICE and HAS_OPENPYXL and HAS_PYPDF,
                     "需要 LibreOffice、openpyxl、pypdf 才能跑功能端到端测试")
class Wave2EndToEndTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="xlsx2pdf_w2_"))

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

    def _workbook(self, name, builder):
        path = self.tmp / name
        wb = Workbook()
        builder(wb)
        wb.save(path)
        return path

    def test_repeat_header_verbose_and_invalid_range(self):
        def build(wb):
            ws = wb.active
            ws.title = "长表"
            ws.append(["表头A", "表头B", "表头C"])
            for i in range(1, 121):
                ws.append(["数据%d" % i, i, "说明%d" % i])
        src = self._workbook("长表.xlsx", build)

        out1 = self.tmp / "out_rh"
        report = self.tmp / "report_rh.json"
        proc = self._run(
            src, "--outdir", out1, "--repeat-header", "1:1",
            "--verbose", "--no-audit", "--report", report,
        )
        self.assertEqual(proc.returncode, 0, proc.stdout)
        self.assertIn("[verbose]", proc.stdout)
        self.assertIn("耗时：", proc.stdout)
        from pypdf import PdfReader

        merged = out1 / "长表_合并.pdf"
        reader = PdfReader(str(merged))
        self.assertGreaterEqual(len(reader.pages), 2)
        self.assertIn("表头A", reader.pages[1].extract_text() or "")
        data = json.loads(report.read_text(encoding="utf-8"))
        self.assertEqual(data["sheets"][0]["repeat_header"], "1:1")

        # 不加参数时保持原有行为：跨页第 2 页没有表头
        out2 = self.tmp / "out_plain"
        proc2 = self._run(src, "--outdir", out2, "--no-merge", "--no-audit")
        self.assertEqual(proc2.returncode, 0, proc2.stdout)
        split = out2 / "01_长表.pdf"
        reader2 = PdfReader(str(split))
        self.assertNotIn("表头A", reader2.pages[1].extract_text() or "")

        bad = self._run(src, "--repeat-header", "abc", "--outdir", self.tmp / "bad")
        self.assertEqual(bad.returncode, 1)
        self.assertIn("无效的 --repeat-header", bad.stdout)

    def test_auto_layout_auto_width_and_min_scale_warning(self):
        from pypdf import PdfReader

        def build(wb):
            wide = wb.active
            wide.title = "宽表"
            for c in range(1, 15):
                wide.cell(row=1, column=c, value="列%d标题说明" % c)
                wide.column_dimensions[wide.cell(row=1, column=c).column_letter].width = 20
            narrow = wb.create_sheet("窄列")
            narrow["A1"] = "这是一段较长的中文内容用于测试自动列宽"
            narrow.column_dimensions["A"].width = 3
        src = self._workbook("版式.xlsx", build)
        out = self.tmp / "out_al"
        report = self.tmp / "report_al.json"
        proc = self._run(
            src, "--outdir", out, "--no-merge", "--no-audit",
            "--auto-layout", "--auto-width", "--min-scale", "0.9",
            "--report", report,
        )
        self.assertEqual(proc.returncode, 0, proc.stdout)
        self.assertIn("[auto-layout]", proc.stdout)
        self.assertIn("预计缩放", proc.stdout)
        data = json.loads(report.read_text(encoding="utf-8"))
        by_name = {s["name"]: s for s in data["sheets"]}
        self.assertEqual(by_name["宽表"]["auto_layout"]["applied"].get("landscape"), "force")
        self.assertIsNotNone(by_name["宽表"]["auto_width"])
        self.assertIsNotNone(by_name["窄列"]["auto_width"])

        wide_pdf = out / Path(by_name["宽表"]["pdf"]).name
        narrow_pdf = out / Path(by_name["窄列"]["pdf"]).name
        wide_box = PdfReader(str(wide_pdf)).pages[0].mediabox
        narrow_box = PdfReader(str(narrow_pdf)).pages[0].mediabox
        self.assertGreater(float(wide_box.width), float(wide_box.height))
        self.assertLess(float(narrow_box.width), float(narrow_box.height))

    def test_skip_empty_ignores_format_and_whitespace_only_sheets(self):
        from openpyxl.styles import PatternFill

        def build(wb):
            ws = wb.active
            ws.title = "真实"
            ws["A1"] = "有内容"
            fmt = wb.create_sheet("仅格式")
            fmt["A1"] = "   "
            fmt["A1"].fill = PatternFill("solid", fgColor="FFFF00")
            fmt["B2"].fill = PatternFill("solid", fgColor="00FF00")
            blank = wb.create_sheet("仅空格")
            blank["A1"] = "   "
            blank["B2"] = "\t"
            zero = wb.create_sheet("零值")
            zero["B2"] = 0
            formula = wb.create_sheet("公式")
            formula["A1"] = '=""'
        src = self._workbook("空表.xlsx", build)
        out = self.tmp / "out_se"
        proc = self._run(src, "--outdir", out, "--no-merge", "--skip-empty", "--no-audit")
        self.assertEqual(proc.returncode, 0, proc.stdout)
        names = sorted(p.name for p in out.glob("[0-9][0-9]_*.pdf"))
        self.assertEqual(names, ["01_真实.pdf", "02_零值.pdf", "03_公式.pdf"])

    def test_quiet_no_audit_failure_stderr_and_timeout(self):
        def build(wb):
            ws = wb.active
            ws.title = "数据"
            ws["A1"] = "内容"
        src = self._workbook("安静.xlsx", build)
        out = self.tmp / "out_q"
        report = self.tmp / "report_q.json"
        proc = self._run(
            src, "--outdir", out, "--no-merge", "--quiet", "--no-audit",
            "--report", report,
        )
        self.assertEqual(proc.returncode, 0, proc.stdout)
        self.assertEqual(proc.stdout.strip(), "")
        data = json.loads(report.read_text(encoding="utf-8"))
        self.assertEqual(data["font_audit"], {})
        self.assertEqual(data["formula_errors"], {})
        self.assertGreaterEqual(data["sheets"][0]["pages"], 1)

        missing = subprocess.run(
            [sys.executable, str(ROOT / "xlsx2pdf.py"), str(self.tmp / "no.xlsx"), "--quiet"],
            stdout=subprocess.PIPE, stderr=subprocess.PIPE,
            text=True, encoding="utf-8", errors="replace",
            env=dict(os.environ, PYTHONIOENCODING="utf-8"),
        )
        self.assertEqual(missing.returncode, 1)
        self.assertEqual(missing.stdout.strip(), "")
        self.assertIn("找不到输入文件", missing.stderr)

        timed = self._run(src, "--outdir", self.tmp / "out_to", "--no-merge", "--timeout", "0")
        self.assertEqual(timed.returncode, 1)
        self.assertIn("超时", timed.stdout)


@unittest.skipUnless(SOFFICE and HAS_OPENPYXL and HAS_PYPDF,
                     "需要 LibreOffice、openpyxl、pypdf 才能跑 API 端到端测试")
class ApiEndToEndTests(unittest.TestCase):
    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="xlsx2pdf_api_e2e_"))
        self.batch = self.tmp / "批量"
        self.batch.mkdir()
        for name in ("甲.xlsx", "乙.xlsx"):
            wb = Workbook()
            ws = wb.active
            ws.title = "数据"
            ws["A1"] = "中文标题"
            ws["B1"] = 42
            wb.save(self.batch / name)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_api_jobs_log_file_and_reuse_soffice(self):
        outdir = self.tmp / "out_parallel"
        log = self.tmp / "api.log"
        reports = xlsx2pdf_pkg.convert(
            self.batch, outdir=outdir, no_merge=True, jobs=2, log_file=str(log),
        )
        self.assertEqual(len(reports), 2)
        self.assertTrue(all(r.get("sheets") for r in reports))
        for stem in ("甲", "乙"):
            self.assertTrue((outdir / stem).is_dir(), stem)
            self.assertTrue(any((outdir / stem).glob("[0-9][0-9]_*.pdf")))
        self.assertTrue(log.is_file())
        self.assertIn("并行转换 2 个文件", log.read_text(encoding="gbk", errors="replace"))
        # 并行返回的报告应带页数（--no-merge 也统计）
        self.assertTrue(all(r["sheets"][0]["pages"] >= 1 for r in reports))

        outdir2 = self.tmp / "out_reuse"
        reports2 = xlsx2pdf_pkg.convert(
            self.batch, outdir=outdir2, no_merge=True, sheets=["1"],
            reuse_soffice=True,
        )
        self.assertEqual(len(reports2), 2)
        self.assertTrue(all([s["name"] for s in r["sheets"]] == ["数据"] for r in reports2))


@unittest.skipUnless(HAS_OPENPYXL, "需要 openpyxl")
class AnalyzeSourceTests(unittest.TestCase):
    def test_patch_cached_handles_openpyxl_xml_variants(self):
        for xml in (
            '<c r="C1"><f>A1+B1</f><v></v></c>',
            '<c r="C1"><f>A1+B1</f></c>',
            '<c r="C1"><f>A1+B1</f><v/></c>',
        ):
            patched = _patch_cached(xml, "C1", "3.5")
            self.assertIn("<v>3.5</v>", patched)
            self.assertIn("<f>A1+B1</f>", patched)

    def setUp(self):
        self.tmp = Path(tempfile.mkdtemp(prefix="xlsx2pdf_analyze_"))
        self.xlsx = self.tmp / "cached.xlsx"
        _build_cached_workbook(self.xlsx)

    def tearDown(self):
        shutil.rmtree(self.tmp, ignore_errors=True)

    def test_cache_values_titles_and_font_overrides(self):
        diag = {}
        titles, cache, overrides = xlsx2pdf.analyze_source(self.xlsx, diagnostics=diag)
        self.assertIsNone(diag.get("error"))
        # 打印标题行从 workbook.xml 的 definedName 解析
        self.assertEqual(titles, {"数据": True, "隐藏": False})
        # 缓存值：数值、布尔、字符串、数组公式；错误值 #N/A 被跳过
        self.assertEqual(cache["数据"], [
            [0, 2, 3.5, "n"],
            [0, 3, 7.0, "n"],
            [1, 2, True, "b"],
            [2, 2, "结果", "s"],
        ])
        self.assertEqual(overrides["symbol"], {"数据": [[1, 0]]})
        self.assertEqual(overrides["asian"], {"数据": [[0, 0]], "隐藏": [[0, 0]]})

    def test_on_demand_flags_and_sheet_filters(self):
        titles, cache, overrides = xlsx2pdf.analyze_source(
            self.xlsx, need_cache=False, need_fonts=False)
        self.assertEqual(titles, {"数据": True, "隐藏": False})
        self.assertEqual(cache, {})
        self.assertEqual(overrides, {"symbol": {}, "asian": {}})

        titles, cache, overrides = xlsx2pdf.analyze_source(
            self.xlsx, need_titles=False, need_fonts=False)
        self.assertEqual(titles, {})
        self.assertEqual(cache["数据"], [
            [0, 2, 3.5, "n"], [0, 3, 7.0, "n"], [1, 2, True, "b"], [2, 2, "结果", "s"],
        ])
        self.assertEqual(overrides, {"symbol": {}, "asian": {}})

        titles, cache, overrides = xlsx2pdf.analyze_source(self.xlsx, skip_hidden=True)
        self.assertEqual(titles, {"数据": True})
        self.assertNotIn("隐藏", cache)
        self.assertNotIn("隐藏", overrides["asian"])

        _titles, cache, _ov = xlsx2pdf.analyze_source(
            self.xlsx, sheets_spec="2", need_fonts=False)
        self.assertEqual(cache, {})

        _titles, cache, _ov = xlsx2pdf.analyze_source(
            self.xlsx, exclude_spec="数据", need_fonts=False)
        self.assertEqual(cache, {})

    def test_bad_workbook_reports_diagnostic(self):
        bad = self.tmp / "bad.xlsx"
        bad.write_bytes(b"not a zip")
        diag = {}
        titles, cache, overrides = xlsx2pdf.analyze_source(bad, diagnostics=diag)
        self.assertEqual((titles, cache), ({}, {}))
        self.assertEqual(overrides, {"symbol": {}, "asian": {}})
        self.assertTrue(diag.get("error"))
        self.assertIn("BadZipFile", diag["error"])


if __name__ == "__main__":
    unittest.main(verbosity=2)

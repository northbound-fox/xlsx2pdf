# xlsx2pdf

[![CI](https://github.com/northbound-fox/xlsx2pdf/actions/workflows/ci.yml/badge.svg)](https://github.com/northbound-fox/xlsx2pdf/actions/workflows/ci.yml)
[![Release](https://img.shields.io/github/v/release/northbound-fox/xlsx2pdf)](https://github.com/northbound-fox/xlsx2pdf/releases)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Python](https://img.shields.io/badge/python-3.8%2B-blue.svg)](pyproject.toml)

**Export each Excel worksheet as an individual PDF, then merge them into one complete PDF — with first-class support for Chinese/WPS workbooks, formula cache fallback, font auditing, batch conversion, reports, and optional page numbers/watermarks.**

Engine: LibreOffice headless + UNO. Merger: `pypdf`. No Microsoft Office required.

![xlsx2pdf demo](docs/demo.png)

> 中文文档：[README.md](README.md) · 快速上手：[使用说明.txt](使用说明.txt)

## Why xlsx2pdf?

Most generic converters call `libreoffice --convert-to pdf` and stop there. Real-world Chinese
business workbooks made in WPS often hit:

- Chinese/WPS font names (`宋体`, `仿宋_GB2312`, `方正小标宋简体`, `@宋体`) that are missing or
  rendered with Type3 fallback glyphs on another machine;
- empty theme East-Asian fonts (`<a:ea typeface=""/>`), unnamed `<font>` entries, rich-text
  `<rFont>` overrides, and numeric character references in `styles.xml`;
- `=EVALUATE(...)` / array formulas and `ca="1"` forced recalculation that LibreOffice cannot
  compute, producing pages full of `#NAME?` unless Excel/WPS cached values are restored;
- the need to deliver **one PDF per worksheet** while keeping a **merged, bookmarked PDF** with
  page setup, print areas and repeating header rows preserved.

xlsx2pdf solves this workflow end to end:

- **Per-sheet export + merged PDF with bookmarks** — page setup, print titles, print areas,
  manual page breaks and cross-sheet formulas are preserved.
- **Formula cache fallback** — restores Excel/WPS cached values only for cells LibreOffice marks
  as errors; handles plain formulas, shared formulas and `ArrayFormula` (`{=EVALUATE(...)}`).
- **WPS/CJK font compatibility** — enumerates installed fonts, aliases/maps font names (including
  missing `仿宋_GB2312`/`楷体_GB2312`/`方正小标宋简体` fallbacks), rewrites fonts in a temporary
  copy (`styles.xml`, `theme1.xml`, `sharedStrings.xml`, rich-text runs), fixes symbol fonts
  misused for CJK/Unicode symbols, and sets the Asian font slot when Latin fonts carry Chinese.
- **PDF font audit** — detects Type3 fonts, unembedded fonts and missing `ToUnicode` mappings;
  `--strict-fonts` turns warnings into a non-zero exit code for CI gates.
- **Sheet & batch controls** — choose sheets by name/index/range, exclude sheets, skip hidden or
  empty sheets, list sheets, recurse directories, skip `~$` lock files, automatic parallel jobs.
- **Reports & repeatable presets** — JSON report with font mappings, patched formulas, errors,
  audit and page counts; JSON config with defaults and per-sheet page overrides.
- **Optional PDF stamps** — header/footer text, `第 X 页 / 共 Y 页` page numbers and diagonal text
  watermark (requires optional `pymupdf`).

## Requirements

- **LibreOffice** installed locally (auto-detected; `soffice`/`libreoffice` on Linux).
- **Python 3.8+**.
- On Linux distributions that package LibreOffice without a bundled Python, install the UNO
  bindings, e.g. Debian/Ubuntu: `sudo apt install python3-uno`.
- Python dependencies: `pypdf`, `openpyxl`; optional `pymupdf` for stamps/watermarks.

## Installation

### 1. pip from GitHub (works today)

```bash
pip install "northbound-xlsx2pdf @ git+https://github.com/northbound-fox/xlsx2pdf.git"
# with optional page-number / watermark support (PyMuPDF, AGPL-3.0):
pip install "northbound-xlsx2pdf[stamp] @ git+https://github.com/northbound-fox/xlsx2pdf.git"
```

### 2. Wheel / source archive from GitHub Releases

Download `northbound_xlsx2pdf-<version>-py3-none-any.whl` (or the portable `.zip`) from
[Releases](https://github.com/northbound-fox/xlsx2pdf/releases/latest):

```bash
pip install northbound_xlsx2pdf-1.2.0-py3-none-any.whl
# optional stamps:
pip install pymupdf
```

> The PyPI project is named **`northbound-xlsx2pdf`** (the name `xlsx2pdf` is already used by
> another PyPI project), so once published install with `pip install northbound-xlsx2pdf`.
> The import package is `northbound_xlsx2pdf`; the command-line executable remains `xlsx2pdf`.

### 3. Docker

The Dockerfile bundles Debian LibreOffice Calc, CJK fonts (`fonts-noto-cjk`, `fonts-wqy-microhei`)
and the package. Core build stays on MIT/permissive dependencies:

```bash
docker build -t xlsx2pdf .
docker run --rm -v "$PWD:/work" xlsx2pdf /work/report.xlsx

# Build with optional page numbers / watermark support (adds PyMuPDF, AGPL-3.0):
docker build --build-arg INSTALL_STAMP=1 -t xlsx2pdf:full .
docker run --rm -v "$PWD:/work" xlsx2pdf:full /work/report.xlsx --page-number --watermark "Internal"
```

### 4. Portable zip / source checkout

- **Windows non-technical users**: download the Release `.zip`, extract it, double-click
  `拖入Excel转PDF.bat`, drag Excel files into the window and press Enter. The first run installs
  `pypdf` and `openpyxl` automatically.
- **From source**:

```bash
git clone https://github.com/northbound-fox/xlsx2pdf.git
cd xlsx2pdf
pip install -r requirements.txt
python xlsx2pdf.py report.xlsx
```

## Quick start

```bash
# Per-sheet PDFs + merged PDF in <source_dir>/<name>_PDF/
xlsx2pdf report.xlsx

# Specific sheets, landscape, fit to one page wide, custom output
xlsx2pdf report.xlsx -o final.pdf --sheets "封面,1,3-5" --landscape force --fit width

# Exclude sheets / skip hidden & empty sheets
xlsx2pdf report.xlsx --exclude-sheets "草稿" --skip-hidden --skip-empty

# List worksheets first
xlsx2pdf report.xlsx --list-sheets

# Batch directory (recursive) with parallel jobs and JSON report
xlsx2pdf "reports/2026-12" --recursive --jobs 4 --report "out/reports"

# Page numbers, header/footer and watermark (needs pymupdf)
xlsx2pdf report.xlsx --header "{file} · Internal" --footer "Finance" \
    --page-number --watermark "INTERNAL" --watermark-opacity 0.12

# Quality gate: non-zero exit if PDF font audit finds risks
xlsx2pdf report.xlsx --strict-fonts --report quality.json
```

Default output:

```
source_dir/
├── report.xlsx
└── report_PDF/
    ├── 01_Cover.pdf
    ├── 02_Details.pdf
    ├── 03_Charts.pdf
    └── report_merged.pdf      # merged in worksheet order, with bookmarks
```

## Python API

```python
from northbound_xlsx2pdf import convert

report = convert(
    "report.xlsx",
    output="final.pdf",
    sheets=["1", "3-5"],
    fit="width",
    landscape="force",
    page_number=True,
    watermark="INTERNAL",
)
print(report["merged"]["path"], report["summary"]["pages"])
```

`convert()` accepts the same option names as the CLI (snake_case or hyphenated). It returns the
report dictionary and raises `northbound_xlsx2pdf.Xlsx2PdfError` (with `.report` and `.returncode`) on failure.

## Configuration file

```json
{
  "options": {
    "skip_hidden": true,
    "skip_empty": true,
    "page_number": true,
    "watermark": "INTERNAL",
    "font_map": {"Calibri": "Arial"}
  },
  "sheet_overrides": {
    "Details": {"paper": "a3", "landscape": "force", "margin": 1.2},
    "Cover": {"fit": "none", "center": true}
  }
}
```

```bash
xlsx2pdf report.xlsx --config report.json -o final.pdf --report quality.json
```

## WPS / font notes

- Font handling happens only on a temporary copy; source workbooks are never modified.
- If a required font is not installed, xlsx2pdf maps it to an installed fallback (`SimSun` →
  `Microsoft YaHei` → `DengXian` → `Noto Sans CJK` etc. depending on availability) and reports
  every replacement. Use `--font-map "Original=Target"` to override.
- `--list-sheets` and `--report` help diagnose problems; `--no-font-fix` disables copy rewriting.
- Legacy `.xls` files convert through LibreOffice but skip font rewriting and cache fallback;
  save as `.xlsx` first for best results.

## Development

```bash
pip install -r requirements.txt
pip install build twine
python -m unittest discover -s tests -v
python scripts/build_release.py v1.2.0        # portable zip in dist/
python -m build                               # sdist + wheel in dist/
```

End-to-end tests automatically skip when LibreOffice, `openpyxl` or `pypdf` is unavailable.

## License

MIT — see [LICENSE](LICENSE). Optional stamp support uses PyMuPDF (AGPL-3.0 or commercial); it
is not installed by default and is only imported when `--header/--footer/--page-number/--watermark`
are used.

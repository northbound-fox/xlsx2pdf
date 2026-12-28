# xlsx2pdf

[![CI](https://github.com/northbound-fox/xlsx2pdf/actions/workflows/ci.yml/badge.svg)](https://github.com/northbound-fox/xlsx2pdf/actions/workflows/ci.yml)
[![PyPI](https://img.shields.io/pypi/v/northbound-xlsx2pdf.svg)](https://pypi.org/project/northbound-xlsx2pdf/)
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
  audit, page counts and stage timings; JSON config with defaults and per-sheet page overrides.
- **Optional PDF stamps** — header/footer text, `第 X 页 / 共 Y 页` page numbers and diagonal text
  watermark (requires optional `pymupdf`).
- **Layout controls (opt-in)** — `--repeat-header 1:1` repeats header rows when no print titles are
  set, `--auto-layout` chooses landscape / fit-to-width from used column widths with `--min-scale`
  readability warnings, `--auto-width` applies optimal column widths; paper sizes include
  `a4/a3/a5/b5/letter/legal`.
- **Performance & observability** — read-only paired openpyxl pre-analysis (large-table peak RSS
  reduced by ~93%), cached font resolution, streaming zip rewrite, single-pass PDF inspection
  (`--no-audit` to skip), direct-to-file merge, `--quiet` / `--verbose` stage timings and
  line-streamed parallel progress, plus `scripts/benchmark.py --workload all --json out.json` with
  peak RSS sampling. v1.4.1 overlaps LibreOffice startup with pre-analysis and auto-reuses one
  LibreOffice instance for serial multi-file jobs.

## Requirements

- **LibreOffice** installed locally (auto-detected; `soffice`/`libreoffice` on Linux).
- **Python 3.8+**.
- On Linux distributions that package LibreOffice without a bundled Python, install the UNO
  bindings, e.g. Debian/Ubuntu: `sudo apt install python3-uno`.
- Python dependencies: `pypdf`, `openpyxl`; optional `pymupdf` for stamps/watermarks.

## Installation

### 1. PyPI (recommended)

```bash
pip install northbound-xlsx2pdf
# optional page numbers / text or image watermark (PyMuPDF, AGPL-3.0):
pip install "northbound-xlsx2pdf[stamp]"
```

The distribution name is **`northbound-xlsx2pdf`** (the name `xlsx2pdf` is already used by
another PyPI project). The import package is `northbound_xlsx2pdf`; the command-line executable
remains `xlsx2pdf`.

### 2. Portable zip (Windows non-technical users)

Download the Release `.zip`, extract it, double-click `拖入Excel转PDF.bat`, drag Excel files
into the window and press Enter. The first run installs `pypdf` and `openpyxl` automatically.
Python 3.8+ and LibreOffice are still required on the machine.

### 3. Docker (GHCR core & full images)

```bash
docker run --rm -v "$PWD:/work" ghcr.io/northbound-fox/xlsx2pdf:latest /work/report.xlsx
# full image includes optional PyMuPDF (AGPL-3.0) for stamps:
docker run --rm -v "$PWD:/work" ghcr.io/northbound-fox/xlsx2pdf:latest-full \
    /work/report.xlsx --page-number --watermark "Internal"
```

Or build locally: `docker build -t xlsx2pdf .` / `docker build --build-arg INSTALL_STAMP=1 -t xlsx2pdf:full .`.

### 4. From source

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

# Legacy .xls: convert to temporary .xlsx first (enables font fixes + cache fallback)
xlsx2pdf legacy.xls --upgrade-xls

# Per-sheet page range (applied after export, before merge)
xlsx2pdf report.xlsx --page-range 1-2

# Image/logo watermark (needs PyMuPDF)
xlsx2pdf report.xlsx --watermark-image logo.png \
    --watermark-image-opacity 0.12 --watermark-image-scale 0.3

# Reuse one LibreOffice instance across multiple workbooks
xlsx2pdf reports-dir --reuse-soffice
# or connect to an existing headless listener
xlsx2pdf report.xlsx --soffice-port 2002

# Repeat header rows on every page (only affects sheets without print titles)
xlsx2pdf report.xlsx --repeat-header 1:1

# Opt-in auto layout / optimal column widths, with readability warning threshold
xlsx2pdf wide.xlsx --auto-layout --min-scale 0.5 --auto-width

# Quiet mode (errors on stderr) or verbose stage timings / live parallel progress
xlsx2pdf report.xlsx --quiet
xlsx2pdf batch-dir --verbose --jobs 2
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

`convert()` accepts the same option names as the CLI (snake_case or hyphenated) — including
`log_file`, `list_sheets`, `reuse_soffice`, `jobs` and `soffice_port`. It returns the report
dictionary (or `{"source": ..., "sheets": [...]}` with `list_sheets=True`) and raises
`northbound_xlsx2pdf.Xlsx2PdfError` (with `.report` and `.returncode`) on failure.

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
python scripts/build_release.py v1.4.0        # portable zip in dist/
python scripts/benchmark.py --copies 4       # serial / reuse / parallel comparison
python scripts/benchmark.py --workload all --copies 3 --json docs/benchmarks/latest.json
python scripts/verify_pypi.py 1.4.0        # clean-venv verification from PyPI
python -m build                               # sdist + wheel in dist/
```

End-to-end tests automatically skip when LibreOffice, `openpyxl` or `pypdf` is unavailable.

## Contributing & docs

- [CONTRIBUTING.md](CONTRIBUTING.md) · [CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md) · [SECURITY.md](SECURITY.md)
- [ROADMAP.md](ROADMAP.md) · [Comparison](docs/COMPARISON.md) · [Releasing](docs/RELEASING.md)

## License

MIT — see [LICENSE](LICENSE). Optional stamp support uses PyMuPDF (AGPL-3.0 or commercial); it
is not installed by default and is only imported when `--header/--footer/--page-number/--watermark`
are used.

# Contributing to xlsx2pdf

Thanks for considering a contribution! Bug reports, WPS/Excel fixtures, docs improvements and
code changes are all welcome.

## Development setup

```bash
git clone https://github.com/northbound-fox/xlsx2pdf.git
cd xlsx2pdf
python -m pip install -r requirements.txt
python -m pip install pymupdf build twine
python -m unittest discover -s tests -v
```

Requirements for end-to-end tests:

- **LibreOffice** installed locally (the CLI auto-detects it).
- On Debian/Ubuntu: `sudo apt install python3-uno`.
- For the optional page-number/watermark tests: `pip install pymupdf` (tests skip otherwise).

Source layout:

```
src/northbound_xlsx2pdf/cli.py        CLI, config, batch, report, API
src/northbound_xlsx2pdf/lo_export.py  LibreOffice UNO exporter
src/northbound_xlsx2pdf/wps_fonts.py  font resolution + xlsx font rewriting + selectors
xlsx2pdf.py, _lo_export.py, _wps_fonts.py   compatibility wrappers
tests/test_wps_compat.py   unit + end-to-end tests
scripts/build_release.py   builds the portable release zip
```

## Before opening a PR

1. Run `ruff check src tests scripts xlsx2pdf.py _lo_export.py _wps_fonts.py` and
   `pip-audit -r requirements.txt`.
2. Run `python -m unittest discover -s tests -v` (all tests should pass or skip for missing optional deps).
3. Add tests for new behavior, especially font/XML rewriting, formula cache and page-range cases.
4. Avoid adding heavy runtime dependencies. Optional features must be optional extras (see
   `pyproject.toml` and the AGPL note for PyMuPDF).
5. Keep source files UTF-8; `拖入Excel转PDF.bat` **must stay GBK encoded** (Windows cmd compatibility).
6. Do not commit generated PDFs, `dist/`, local logs (`转换日志.txt`) or personal file paths.
7. Before releasing, follow [docs/RELEASING.md](docs/RELEASING.md) (`scripts/build_release.py`,
   `scripts/verify_pypi.py`, `scripts/benchmark.py`).

## Reporting issues

Please use the issue templates and include:

- OS, Python version, LibreOffice version (`soffice --version`) and xlsx2pdf version (`xlsx2pdf --version`);
- the exact command or API call used;
- full console output (or `--report report.json` JSON);
- if possible, an anonymized/minimal `.xlsx` that reproduces the issue (or the relevant
  `styles.xml`/`theme1.xml`/sheet XML). Never upload confidential business data.

## License

By contributing, you agree that your contributions are licensed under the MIT License.

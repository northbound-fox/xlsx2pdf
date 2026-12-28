# xlsx2pdf Roadmap

This is a living document; priorities may change based on user feedback.
Items marked ✅ are shipped, 🚧 in progress / partial, and ⏳ planned.

## Shipped

- ✅ Per-worksheet PDF export + merged PDF with bookmarks, preserving page setup,
  print areas, repeating header rows and cross-sheet formulas
- ✅ WPS/CJK font compatibility: system font detection, aliases/fallbacks,
  copy-level xlsx font rewriting (styles/theme/rich-text runs), symbol-font and
  Latin+CJK cell fixes, PDF font audit + `--strict-fonts`
- ✅ Formula cache fallback including WPS `EVALUATE` / `ArrayFormula` / `ca="1"`
- ✅ Sheet selectors (name/index/range/exclude), skip hidden/empty, `--list-sheets`
- ✅ Batch directories, recursion, parallel files, `--report`, `--config` with
  per-sheet overrides
- ✅ Page numbers, header/footer, diagonal text watermark (optional PyMuPDF)
- ✅ Standard Python packaging (`northbound-xlsx2pdf` on PyPI), console script
  `xlsx2pdf`, `python -m northbound_xlsx2pdf`, `convert()` API
- ✅ Docker core & full (stamp) images, GitHub Releases, CI (Ubuntu 3.8/3.13,
  Windows 3.13), release pipeline with PyPI Trusted Publishing
- ✅ Date/time formula cache fallback, `.xls` auto-upgrade (`--upgrade-xls`)
- ✅ Image/logo watermark, per-sheet page range export
- ✅ LibreOffice instance reuse (`--reuse-soffice`, `--soffice-port`) and
  benchmark script (now with JSON output, analysis workload and peak-RSS sampling)
- ✅ Performance: read-only paired pre-analysis (large-table peak RSS ~1GB → ~70MB),
  cached font resolution, streaming zip rewrite, single-pass PDF inspection,
  direct-to-file merge, `--no-audit`, `--quiet` / `--verbose`
- ✅ Layout enhancements: `--repeat-header`, `--auto-layout` / `--min-scale`,
  `--auto-width`, paper sizes `a5` / `b5` / `legal`, robust `--skip-empty`
- ✅ Python API parity (`log_file`, `list_sheets`, `reuse_soffice`, `jobs`,
  `soffice_port`, `Xlsx2PdfError` wrapping)
- ✅ Performance: overlap LibreOffice startup with pre-analysis and auto-reuse
  soffice for serial batches

## Next

- ⏳ Performance: optional `unoserver` backend / persistent worker queue for
  large multi-file jobs, benchmark in CI or scheduled workflow
- ⏳ Password-protected workbook support where LibreOffice/pyuno can decrypt
  safely; clearer guidance for encrypted files
- ⏳ Optional Excel COM backend (`--engine excel`) for highest rendering
  fidelity on Windows machines with Microsoft Office
- ⏳ Additional localization (English CLI output / `--lang en`)
- ⏳ Watch-folder mode and lightweight GUI wrapper for non-CLI users
- ⏳ Release provenance for container images and signed release checksums
- ⏳ Evaluate a permissively licensed replacement for the optional PyMuPDF
  stamp dependency (or keep it clearly isolated as an optional extra)

## Non-goals

- Replacing general-purpose PDF platforms (form filling, PDF/A, PDF/UA,
  signing, redaction). We focus on reliable Chinese/WPS spreadsheet → PDF
  delivery workflows.
- Bundling LibreOffice or Python runtimes inside the Python package.

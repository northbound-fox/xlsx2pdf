# Security Policy

## Reporting a vulnerability

Please **do not** open a public issue for security problems. Use GitHub's private vulnerability
reporting (**Security → Advisories → Report a vulnerability**) on
https://github.com/northbound-fox/xlsx2pdf/security/advisories/new.

Include the affected version, reproduction steps, impact, and any suggested fix. You can expect
an initial acknowledgement within 7 days.

## Scope and notes

- xlsx2pdf converts files **locally**; it does not upload user documents to any service.
- Conversion relies on a local LibreOffice installation and `openpyxl`/`pypdf`. Treat untrusted
  Excel files with the same caution you would use before opening them in LibreOffice/Excel.
- Optional PDF stamping uses `pymupdf` (AGPL-3.0/commercial); see `README_EN.md`.
- Please redact confidential data, local paths and credentials from logs before sharing them.

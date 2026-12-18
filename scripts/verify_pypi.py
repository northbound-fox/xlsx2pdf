#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""在全新虚拟环境里验证 PyPI 安装包，并可执行一次示例转换。

用法：
    python scripts/verify_pypi.py                  # 版本取自 pyproject.toml
    python scripts/verify_pypi.py 1.4.0 --sample sample/示例报表.xlsx
    python scripts/verify_pypi.py 1.4.0 --no-convert
"""

import argparse
import os
import re
import shutil
import subprocess
import sys
import tempfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent


def default_version():
    text = (ROOT / "pyproject.toml").read_text(encoding="utf-8")
    match = re.search(r'(?m)^version\s*=\s*"([^"]+)"', text)
    return match.group(1) if match else ""


def run(cmd, timeout=180, check=True, capture=True):
    proc = subprocess.run(
        [str(c) for c in cmd],
        stdout=subprocess.PIPE if capture else None,
        stderr=subprocess.STDOUT if capture else None,
        text=True, encoding="utf-8", errors="replace", timeout=timeout,
        check=False,
    )
    if check and proc.returncode != 0:
        output = (proc.stdout or "") if capture else ""
        raise RuntimeError("命令失败（退出码 %s）：%s\n%s" % (proc.returncode, cmd, output))
    return proc


def main(argv=None):
    parser = argparse.ArgumentParser(description="从 PyPI 全新安装并验证 northbound-xlsx2pdf")
    parser.add_argument("version", nargs="?", default=default_version(), help="版本号（默认取 pyproject.toml）")
    parser.add_argument("--sample", default=str(ROOT / "sample" / "示例报表.xlsx"),
                        help="用于最小转换验证的示例工作簿")
    parser.add_argument("--no-convert", action="store_true", help="只验证 --version 与 API 导入")
    parser.add_argument("--keep", action="store_true", help="保留临时目录")
    args = parser.parse_args(argv)

    if not args.version:
        print("无法确定版本号，请显式传入，例如 1.4.0", file=sys.stderr)
        return 1
    spec = "northbound-xlsx2pdf==%s" % args.version
    tmp = Path(tempfile.mkdtemp(prefix="xlsx2pdf_verify_"))
    try:
        venv = tmp / "venv"
        print("1. 创建全新虚拟环境：%s" % venv)
        run([sys.executable, "-m", "venv", str(venv)], timeout=120)

        bindir = venv / ("Scripts" if os.name == "nt" else "bin")
        python = bindir / ("python.exe" if os.name == "nt" else "python")
        cli = bindir / ("xlsx2pdf.exe" if os.name == "nt" else "xlsx2pdf")

        print("2. 从 PyPI 安装：%s" % spec)
        run([python, "-m", "pip", "install", "--quiet", spec], timeout=240)

        out = run([cli, "--version"]).stdout.strip()
        print("3. xlsx2pdf --version => %s" % out)
        if args.version not in out:
            raise RuntimeError("版本不符：期望包含 %s，实际 %r" % (args.version, out))

        code = (
            "from northbound_xlsx2pdf import convert, Xlsx2PdfError, __version__; "
            "print(__version__, convert.__module__)"
        )
        imported = run([python, "-c", code]).stdout.strip()
        print("4. API 导入 => %s" % imported)

        if not args.no_convert:
            sample = Path(args.sample).expanduser().resolve()
            if not sample.is_file():
                raise RuntimeError("找不到示例工作簿：%s" % sample)
            print("5. 执行最小转换：%s" % sample)
            outdir = tmp / "out"
            report = tmp / "report.json"
            proc = run([
                cli, sample, "--outdir", outdir, "--no-merge",
                "--report", report,
            ], timeout=180, check=False)
            if proc.returncode != 0:
                raise RuntimeError("示例转换失败（退出码 %s）：\n%s"
                                   % (proc.returncode, proc.stdout))
            pdfs = sorted(p.name for p in outdir.glob("*.pdf"))
            if not pdfs:
                raise RuntimeError("示例转换未生成 PDF")
            print("   生成分表：%s" % ", ".join(pdfs))
        print("验证通过：%s" % spec)
        return 0
    except Exception as exc:  # noqa: BLE001
        print("验证失败：%s" % exc, file=sys.stderr)
        return 1
    finally:
        if not args.keep:
            shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())

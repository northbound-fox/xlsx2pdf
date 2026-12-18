#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""构建 GitHub Releases 免安装压缩包。

用法：
    python scripts/build_release.py v1.0.0
    python scripts/build_release.py 1.0.0 --outdir dist

产物：
    dist/xlsx2pdf-<版本号>.zip
"""

import argparse
import hashlib
import sys
import zipfile
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent

RELEASE_FILES = [
    "xlsx2pdf.py",
    "_lo_export.py",
    "_wps_fonts.py",
    "src/northbound_xlsx2pdf/__init__.py",
    "src/northbound_xlsx2pdf/__main__.py",
    "src/northbound_xlsx2pdf/cli.py",
    "src/northbound_xlsx2pdf/lo_export.py",
    "src/northbound_xlsx2pdf/wps_fonts.py",
    "pyproject.toml",
    "拖入Excel转PDF.bat",
    "requirements.txt",
    "README.md",
    "README_EN.md",
    "使用说明.txt",
    "CHANGELOG.md",
    "ROADMAP.md",
    "CONTRIBUTING.md",
    "CODE_OF_CONDUCT.md",
    "SECURITY.md",
    "LICENSE",
    "docs/demo.png",
    "docs/COMPARISON.md",
    "docs/RELEASING.md",
    "docs/benchmarks/baseline.json",
    "docs/benchmarks/optimized.json",
    "scripts/benchmark.py",
    "scripts/verify_pypi.py",
    "sample/make_sample.py",
    "sample/make_layout_test.py",
    "sample/示例报表.xlsx",
    "sample/版式测试.xlsx",
]

REQUIRED_FILES = [
    "xlsx2pdf.py",
    "src/northbound_xlsx2pdf/__init__.py",
    "src/northbound_xlsx2pdf/__main__.py",
    "src/northbound_xlsx2pdf/cli.py",
    "src/northbound_xlsx2pdf/lo_export.py",
    "src/northbound_xlsx2pdf/wps_fonts.py",
    "pyproject.toml",
    "拖入Excel转PDF.bat",
    "requirements.txt",
    "README.md",
    "README_EN.md",
    "使用说明.txt",
    "LICENSE",
]


def normalize_tag(version):
    version = str(version).strip()
    if not version:
        raise ValueError("版本号不能为空")
    if not version.startswith("v"):
        version = "v" + version
    return version


def build_release(version, outdir=None):
    tag = normalize_tag(version)
    folder = "xlsx2pdf-%s" % tag.lstrip("v")
    out_dir = Path(outdir).resolve() if outdir else ROOT / "dist"
    out_dir.mkdir(parents=True, exist_ok=True)
    zip_path = out_dir / ("%s.zip" % folder)

    missing = [rel for rel in REQUIRED_FILES if not (ROOT / rel).is_file()]
    if missing:
        raise FileNotFoundError("缺少发布所需文件：%s" % "、".join(missing))

    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED, compresslevel=9) as zf:
        for rel in RELEASE_FILES:
            src = ROOT / rel
            if not src.is_file():
                continue
            arcname = "%s/%s" % (folder, rel.replace("\\", "/"))
            zf.write(src, arcname)
        # 附一个版本标记文件，便于用户确认下载的是哪个版本
        zf.writestr("%s/VERSION" % folder, tag + "\n")
        # 解压后中文文件名兼容：使用 UTF-8 文件名标记（zipfile 对非 ASCII 自动设置）
    digest = hashlib.sha256(zip_path.read_bytes()).hexdigest()
    return zip_path, digest, folder


def main(argv=None):
    parser = argparse.ArgumentParser(description="构建 xlsx2pdf GitHub Release 压缩包")
    parser.add_argument("version", help="版本号或标签，如 v1.0.0 或 1.0.0")
    parser.add_argument("--outdir", default=None, help="输出目录（默认 dist/）")
    args = parser.parse_args(argv)

    try:
        zip_path, digest, folder = build_release(args.version, args.outdir)
    except Exception as exc:  # noqa: BLE001
        print("构建失败：%s" % exc, file=sys.stderr)
        return 1

    size = zip_path.stat().st_size
    print("已生成：%s" % zip_path)
    print("压缩包内目录：%s/" % folder)
    print("大小：%.1f KB" % (size / 1024.0))
    print("SHA256：%s" % digest)
    return 0


if __name__ == "__main__":
    sys.exit(main())

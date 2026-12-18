#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""批量转换耗时基准：比较逐文件独立启动、--reuse-soffice 共享实例与并行模式。

用法：
    python scripts/benchmark.py
    python scripts/benchmark.py --sample sample/示例报表.xlsx --copies 4
    python scripts/benchmark.py --copies 4 --repeat 2
"""

import argparse
import shutil
import subprocess
import sys
import tempfile
import time
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CLI = ROOT / "xlsx2pdf.py"


def run_case(name, files, extra_args, outroot, timeout):
    outdir = outroot / name
    if outdir.exists():
        shutil.rmtree(outdir)
    cmd = [sys.executable, str(CLI), *[str(f) for f in files],
           "--outdir", str(outdir), "--no-merge", "--report", str(outdir / "report.json"),
           *extra_args]
    started = time.time()
    proc = subprocess.run(
        cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
        text=True, encoding="utf-8", errors="replace", timeout=timeout,
    )
    elapsed = time.time() - started
    pdfs = list(outdir.glob("*/*.pdf")) if outdir.is_dir() else []
    return {
        "name": name, "seconds": elapsed, "returncode": proc.returncode,
        "pdfs": len(pdfs), "ok": proc.returncode == 0 and len(pdfs) > 0,
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description="xlsx2pdf 批量性能基准")
    parser.add_argument("--sample", default=str(ROOT / "sample" / "示例报表.xlsx"))
    parser.add_argument("--copies", type=int, default=3, help="复制几份示例文件（默认 3）")
    parser.add_argument("--repeat", type=int, default=1, help="每个模式重复次数（取最快）")
    parser.add_argument("--parallel-jobs", type=int, default=4)
    parser.add_argument("--timeout", type=int, default=600)
    args = parser.parse_args(argv)

    sample = Path(args.sample).expanduser().resolve()
    if not sample.is_file():
        print("找不到示例工作簿：%s" % sample, file=sys.stderr)
        return 1
    tmp = Path(tempfile.mkdtemp(prefix="xlsx2pdf_bench_"))
    try:
        work = tmp / "input"
        work.mkdir()
        files = []
        for idx in range(max(1, args.copies)):
            target = work / ("%s_%02d%s" % (sample.stem, idx + 1, sample.suffix))
            shutil.copy2(sample, target)
            files.append(target)

        cases = [
            ("serial (独立实例/文件)", ["--jobs", "1"]),
            ("reuse-soffice (共享实例)", ["--jobs", "1", "--reuse-soffice"]),
            ("parallel (自动并发)", ["--jobs", str(args.parallel_jobs)]),
        ]
        results = []
        for name, extra in cases:
            best = None
            for _ in range(max(1, args.repeat)):
                res = run_case(
                    name.split(" ")[0], files, extra, tmp / "out", args.timeout,
                )
                if best is None or res["seconds"] < best["seconds"]:
                    best = res
            results.append(best)
            print("%-34s %6.2fs  rc=%s  PDF=%d" % (
                name, best["seconds"], best["returncode"], best["pdfs"]))

        base = results[0]["seconds"] if results and results[0]["seconds"] > 0 else 1.0
        print("\n加速比（相对 serial）：")
        for res in results:
            print("  %-32s %.2fx" % (res["name"], base / max(res["seconds"], 0.01)))
        ok = all(r["ok"] for r in results)
        print("全部模式生成 PDF：%s" % ("是" if ok else "否"))
        return 0 if ok else 1
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    sys.exit(main())

#!/usr/bin/env python
# -*- coding: utf-8 -*-
"""批量转换与预读性能基准。

衡量三类指标：
  * analyze —— 进程内 ``analyze_source`` 的耗时与 Python 峰值内存（tracemalloc）；
  * convert —— 多文件在 serial / reuse-soffice / parallel 三种模式下的端到端耗时；
  * 子进程峰值内存 —— 采样 CLI 进程树 RSS（需要可选包 psutil，缺失时记 None）。

用法：
    python scripts/benchmark.py
    python scripts/benchmark.py --sample sample/示例报表.xlsx --copies 4
    python scripts/benchmark.py --copies 4 --repeat 2
    python scripts/benchmark.py --workload all --json docs/benchmarks/latest.json
    python scripts/benchmark.py --workload analyze --large-rows 20000 --large-sheets 3
"""

import argparse
import json
import os
import shutil
import subprocess
import sys
import tempfile
import threading
import time
import tracemalloc
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
CLI = ROOT / "xlsx2pdf.py"
SRC = ROOT / "src"

try:
    import psutil  # type: ignore
except Exception:  # pragma: no cover - psutil 为可选依赖
    psutil = None


# --------------------------------------------------------------------------- #
# 峰值内存采样（进程树 RSS 之和）
# --------------------------------------------------------------------------- #
def _tree_rss_mb(pid):
    if psutil is None:
        return None
    try:
        proc = psutil.Process(pid)
        total = proc.memory_info().rss
        for child in proc.children(recursive=True):
            try:
                total += child.memory_info().rss
            except Exception:
                pass
        return total / (1024.0 * 1024.0)
    except Exception:
        return None


class _PeakSampler:
    """在后台线程按固定间隔采样目标进程树 RSS，记录峰值。"""

    def __init__(self, pid, interval=0.15):
        self.pid = pid
        self.interval = interval
        self.peak = None
        self._stop = threading.Event()
        self._thread = None

    def _run(self):
        while not self._stop.is_set():
            value = _tree_rss_mb(self.pid)
            if value is not None and (self.peak is None or value > self.peak):
                self.peak = value
            self._stop.wait(self.interval)

    def __enter__(self):
        if psutil is not None:
            self._thread = threading.Thread(target=self._run, daemon=True)
            self._thread.start()
        return self

    def __exit__(self, *exc):
        self._stop.set()
        if self._thread is not None:
            self._thread.join(timeout=1.0)


# --------------------------------------------------------------------------- #
# 大表生成（缓存到系统临时目录，跨多次基准复用）
# --------------------------------------------------------------------------- #
def ensure_large_workbook(sheets, rows, cols):
    cache_dir = Path(tempfile.gettempdir()) / "xlsx2pdf_bench_cache"
    cache_dir.mkdir(parents=True, exist_ok=True)
    path = cache_dir / ("large_%dx%dx%d.xlsx" % (sheets, rows, cols))
    if path.is_file():
        return path
    from openpyxl import Workbook

    print("生成大表基准文件 %dx%dx%d（首次较慢，之后复用缓存）…" % (sheets, rows, cols))
    wb = Workbook()
    for si in range(max(1, sheets)):
        ws = wb.active if si == 0 else wb.create_sheet()
        ws.title = "大表%d" % (si + 1)
        for r in range(1, rows + 1):
            row = [r, "区域-%d" % (r % 7), "产品-%d" % (r % 20), r * 1.5, r * 0.8,
                   "=D%d-E%d" % (r, r)]
            row.extend(r + c for c in range(max(0, cols - 6)))
            ws.append(row)
    wb.save(path)
    return path


# --------------------------------------------------------------------------- #
# analyze 工作负载
# --------------------------------------------------------------------------- #
def run_analysis(path):
    if str(SRC) not in sys.path:
        sys.path.insert(0, str(SRC))
    from northbound_xlsx2pdf import cli as xlsx2pdf

    before_rss = _tree_rss_mb(os.getpid())
    peak_python = None
    if psutil is not None:
        # 用后台线程采样进程 RSS，避免 tracemalloc 对分配密集循环造成数倍计时干扰
        started = time.perf_counter()
        with _PeakSampler(os.getpid()) as sampler:
            try:
                _titles, cache, overrides = xlsx2pdf.analyze_source(Path(path))
                error = None
            except Exception as exc:  # noqa: BLE001 - 基准需要记录失败而非中断
                cache, overrides = {}, {"symbol": {}, "asian": {}}
                error = "%s: %s" % (type(exc).__name__, exc)
        elapsed = time.perf_counter() - started
        peak_rss = sampler.peak
    else:
        # 无 psutil 时退回 tracemalloc（仅用于内存估算，计时会偏慢）
        tracemalloc.start()
        started = time.perf_counter()
        try:
            _titles, cache, overrides = xlsx2pdf.analyze_source(Path(path))
            error = None
        except Exception as exc:  # noqa: BLE001
            cache, overrides = {}, {"symbol": {}, "asian": {}}
            error = "%s: %s" % (type(exc).__name__, exc)
        elapsed = time.perf_counter() - started
        _current, peak = tracemalloc.get_traced_memory()
        tracemalloc.stop()
        peak_rss = None
        peak_python = round(peak / (1024.0 * 1024.0), 2)
    after_rss = _tree_rss_mb(os.getpid())
    return {
        "file": str(path),
        "file_mb": round(os.path.getsize(path) / (1024.0 * 1024.0), 2),
        "seconds": round(elapsed, 3),
        "peak_rss_mb": round(peak_rss, 1) if peak_rss is not None else None,
        "peak_python_mb": peak_python,
        "rss_before_mb": round(before_rss, 1) if before_rss is not None else None,
        "rss_after_mb": round(after_rss, 1) if after_rss is not None else None,
        "cache_cells": sum(len(v) for v in cache.values()),
        "font_cells": sum(len(v) for v in overrides.get("symbol", {}).values())
        + sum(len(v) for v in overrides.get("asian", {}).values()),
        "error": error,
    }


# --------------------------------------------------------------------------- #
# convert 工作负载
# --------------------------------------------------------------------------- #
def run_case(name, files, extra_args, outroot, timeout):
    outdir = outroot / name
    if outdir.exists():
        shutil.rmtree(outdir)
    cmd = [sys.executable, str(CLI), *[str(f) for f in files],
           "--outdir", str(outdir), "--no-merge", "--report", str(outdir / "report.json"),
           *extra_args]
    started = time.time()
    proc = subprocess.Popen(
        cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
        text=True, encoding="utf-8", errors="replace",
    )
    with _PeakSampler(proc.pid) as sampler:
        try:
            output, _ = proc.communicate(timeout=timeout)
        except subprocess.TimeoutExpired:
            proc.kill()
            output, _ = proc.communicate()
    elapsed = time.time() - started
    pdfs = list(outdir.glob("*/*.pdf")) if outdir.is_dir() else []
    return {
        "name": name, "seconds": round(elapsed, 2), "returncode": proc.returncode,
        "pdfs": len(pdfs), "peak_rss_mb": round(sampler.peak, 1) if sampler.peak else None,
        "ok": proc.returncode == 0 and len(pdfs) > 0,
        "tail": (output or "")[-400:],
    }


def main(argv=None):
    parser = argparse.ArgumentParser(description="xlsx2pdf 批量性能基准")
    parser.add_argument("--sample", default=str(ROOT / "sample" / "示例报表.xlsx"))
    parser.add_argument("--copies", type=int, default=3, help="复制几份示例文件（默认 3）")
    parser.add_argument("--repeat", type=int, default=1, help="每个模式重复次数（取最快）")
    parser.add_argument("--parallel-jobs", type=int, default=4)
    parser.add_argument("--timeout", type=int, default=600)
    parser.add_argument("--workload", choices=["convert", "analyze", "all"], default="convert",
                        help="convert=批量转换（原行为）；analyze=进程内预读；all=两者都跑")
    parser.add_argument("--large-sheets", type=int, default=3)
    parser.add_argument("--large-rows", type=int, default=20000)
    parser.add_argument("--large-cols", type=int, default=20)
    parser.add_argument("--large-file", default=None,
                        help="直接指定大表路径（默认自动生成并缓存合成表）")
    parser.add_argument("--no-large", action="store_true", help="analyze 只跑示例文件，不生成合成大表")
    parser.add_argument("--json", default=None, help="把完整结果写入该 JSON 文件")
    args = parser.parse_args(argv)

    sample = Path(args.sample).expanduser().resolve()
    if not sample.is_file():
        print("找不到示例工作簿：%s" % sample, file=sys.stderr)
        return 1

    report = {
        "tool": "xlsx2pdf-benchmark",
        "time": time.strftime("%Y-%m-%d %H:%M:%S"),
        "platform": sys.platform,
        "python": sys.version.split()[0],
        "psutil": bool(psutil),
        "pythonpath_src": True,
    }
    ok = True

    if args.workload in ("analyze", "all"):
        print("=== 预读分析（analyze_source）===")
        analysis = []
        cases = [("sample", sample)]
        if not args.no_large:
            large = (Path(args.large_file).expanduser().resolve()
                     if args.large_file else ensure_large_workbook(
                         args.large_sheets, args.large_rows, args.large_cols))
            cases.append(("large", large))
        for label, path in cases:
            res = run_analysis(path)
            res["label"] = label
            analysis.append(res)
            print("  %-8s %6.2fs  peak_rss=%sMB  py_peak=%sMB  file=%.1fMB  err=%s" % (
                label, res["seconds"], res["peak_rss_mb"],
                res["peak_python_mb"], res["file_mb"], res["error"]))
            if res["error"]:
                ok = False
        report["analysis"] = analysis

    if args.workload in ("convert", "all"):
        print("=== 批量转换 ===")
        tmp = Path(tempfile.mkdtemp(prefix="xlsx2pdf_bench_"))
        try:
            work = tmp / "input"
            work.mkdir()
            files = []
            for idx in range(max(1, args.copies)):
                target = work / ("%s_%02d%s" % (sample.stem, idx + 1, sample.suffix))
                shutil.copy2(sample, target)
                files.append(target)

            modes = [
                ("serial (独立实例/文件)", ["--jobs", "1"]),
                ("reuse-soffice (共享实例)", ["--jobs", "1", "--reuse-soffice"]),
                ("parallel (自动并发)", ["--jobs", str(args.parallel_jobs)]),
            ]
            results = []
            for name, extra in modes:
                best = None
                for _ in range(max(1, args.repeat)):
                    res = run_case(
                        name.split(" ")[0], files, extra, tmp / "out", args.timeout,
                    )
                    if best is None or res["seconds"] < best["seconds"]:
                        best = res
                results.append(best)
                print("%-34s %6.2fs  rc=%s  PDF=%d  peak_rss=%sMB" % (
                    name, best["seconds"], best["returncode"], best["pdfs"],
                    best["peak_rss_mb"]))

            base = results[0]["seconds"] if results and results[0]["seconds"] > 0 else 1.0
            print("\n加速比（相对 serial）：")
            for res in results:
                print("  %-32s %.2fx" % (res["name"], base / max(res["seconds"], 0.01)))
            case_ok = all(r["ok"] for r in results)
            ok = ok and case_ok
            print("全部模式生成 PDF：%s" % ("是" if case_ok else "否"))
            report["convert"] = results
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    if args.json:
        out = Path(args.json).expanduser().resolve()
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8")
        print("基准结果已写入：%s" % out)
    return 0 if ok else 1


if __name__ == "__main__":
    sys.exit(main())

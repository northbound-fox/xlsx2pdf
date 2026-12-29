# xlsx2pdf —— Excel 按工作表拆分导出 PDF 并合并

[![CI](https://github.com/northbound-fox/xlsx2pdf/actions/workflows/ci.yml/badge.svg)](https://github.com/northbound-fox/xlsx2pdf/actions/workflows/ci.yml)
[![PyPI](https://img.shields.io/pypi/v/northbound-xlsx2pdf.svg)](https://pypi.org/project/northbound-xlsx2pdf/)
[![Release](https://img.shields.io/github/v/release/northbound-fox/xlsx2pdf)](https://github.com/northbound-fox/xlsx2pdf/releases)
[![License: MIT](https://img.shields.io/badge/License-MIT-yellow.svg)](LICENSE)
[![Python](https://img.shields.io/badge/python-3.8%2B-blue.svg)](pyproject.toml)

**English:** [README_EN.md](README_EN.md) · **Release ZIP:** 双击 `拖入Excel转PDF.bat` 即用

把一份 Excel 工作簿的**每个工作表**分别导出成独立 PDF，再按原顺序合并成**一份完整 PDF**。
引擎为 LibreOffice（headless + UNO），**不需要安装 Microsoft Office**；合并使用 pypdf。

![xlsx2pdf 导出示例](docs/demo.png)

## 安装

### PyPI（推荐）

```bash
pip install northbound-xlsx2pdf
# 可选：页眉/页脚/页码/水印/图片水印扩展（PyMuPDF，AGPL-3.0）
pip install "northbound-xlsx2pdf[stamp]"

xlsx2pdf --version
xlsx2pdf 报表.xlsx
```

> PyPI 发行包名为 `northbound-xlsx2pdf`（`xlsx2pdf` 已被其他 PyPI 项目占用）；安装后的
> 命令行仍为 `xlsx2pdf`，导入包为 `northbound_xlsx2pdf`。

### 免安装压缩包（Windows 普通用户）

前往 [Releases](https://github.com/northbound-fox/xlsx2pdf/releases/latest) 下载
`xlsx2pdf-<版本>.zip`，解压后双击 `拖入Excel转PDF.bat` 即可使用（首次运行自动安装
`pypdf`、`openpyxl`）。仍需本机已安装 **Python 3.8+** 与 **LibreOffice**；详细步骤见
[使用说明.txt](使用说明.txt)。

### 其他安装方式

```bash
# 直接从 GitHub 安装
pip install "northbound-xlsx2pdf @ git+https://github.com/northbound-fox/xlsx2pdf.git"
pip install "northbound-xlsx2pdf[stamp] @ git+https://github.com/northbound-fox/xlsx2pdf.git"

# 或安装 Release 里的 wheel
pip install northbound_xlsx2pdf-1.4.1-py3-none-any.whl

# Docker（GHCR 已提供 core 与 full 两个标签）
docker run --rm -v "$PWD:/work" ghcr.io/northbound-fox/xlsx2pdf:latest /work/报表.xlsx
# 含页码/文字水印/图片水印（full 镜像内含 PyMuPDF，AGPL-3.0）：
docker run --rm -v "$PWD:/work" ghcr.io/northbound-fox/xlsx2pdf:latest-full \
    /work/报表.xlsx --page-number --watermark "内部资料"
```

### Python API

```python
from northbound_xlsx2pdf import convert

report = convert(
    "报表.xlsx",
    output="最终版.pdf",
    sheets=["1", "3-5"],
    fit="width",
    landscape="force",
    page_number=True,
    watermark="内部资料",
)
print(report["merged"]["path"], report["summary"]["pages"])
```

`convert()` 参数与命令行同名（下划线/连字符均可），返回导出报告字典；失败抛出
`northbound_xlsx2pdf.Xlsx2PdfError`（含 `.report`、`.returncode`）。

## 输出结构

在 Excel 文件所在位置创建一个同名文件夹，分表 PDF 与合并 PDF 都放在里面：

```
你的文件夹/
├── 年度报表.xlsx
└── 年度报表_PDF/            ← 自动创建
    ├── 01_封面.pdf
    ├── 02_明细数据.pdf
    ├── 03_趋势图表.pdf
    └── 年度报表_合并.pdf     ← 按原顺序合并，带书签
```

分表文件名带两位序号，严格对应工作簿内的工作表顺序。

## 环境要求

| 依赖 | 说明 |
|---|---|
| Windows / macOS / Linux | Windows 已实测；Linux/macOS 通过 CI 与 `python3-uno` 支持 |
| LibreOffice | 提供导出引擎，脚本自动探测安装路径（含 Ubuntu/Debian/snap/Homebrew 常见路径） |
| Python 3.8+ | 运行脚本或安装 `northbound-xlsx2pdf` 包；依赖见 `requirements.txt` |
| openpyxl | 公式缓存值回填、符号字体纠偏、`--list-sheets` 需要 |
| pymupdf（可选） | 仅使用页眉/页脚/页码/文字或图片水印时需要：`pip install "northbound-xlsx2pdf[stamp]"` 或 `pip install pymupdf` |

验证环境：Windows + Python 3.13 + LibreOffice 26.2.4 + pypdf 7.0 + openpyxl 3.1.5。
运行自动化测试：`python -m unittest discover -s tests -v`（未安装 LibreOffice 时端到端用例自动跳过）。

```bash
pip install -r requirements.txt          # 必需：pypdf、openpyxl
# pip install pymupdf                     # 可选：页眉/页脚/页码/水印
```

## 开源许可

本项目采用 [MIT License](LICENSE)。

## 最快用法：把文件拖到 bat 上

**推荐方式**：双击 `拖入Excel转PDF.bat`，把 Excel 文件拖进弹出的黑色窗口，
**按一次回车即开始转换**（不需要再按第二次）。可一次拖入多个文件，
文件多时会**自动并发**处理（见"多文件并行"一节）。

这种方式对含 `&`、`(`、`)` 等特殊字符的路径也完全安全。

也可以把文件直接拖到 bat 图标上，但路径含 `&` 时会失败（见下节）。

默认参数 `--skip-hidden`（跳过隐藏工作表，其余排版全部沿用 Excel 设置）。
想换行为，用记事本打开 bat 改 `OPTS` 那一行（例如改成
`set "OPTS=--skip-hidden --jobs 2"` 固定两路并发），改完**另存为 ANSI 编码**
（该文件是 GBK 编码，存成 UTF-8 会导致中文乱码与命令解析错位）。

### 拖放没反应 / 报"找不到文件"

**最常见的原因是路径里含有 `&` 字符**（例如项目目录名
`动力照明工程(医疗专项)&给排水工程(医疗专项)`）。`&` 在 cmd 里是命令分隔符，
会把路径从中间截断，报成"找不到输入文件"。

Windows 的 `.bat` 在传参环节无法可靠处理这个字符，属于平台限制，不是工具缺陷。

| 情况 | 处理 |
|---|---|
| 路径含 `&` | **双击 bat，把文件拖进黑色窗口后回车** —— 这条路不经过 cmd 解析，100% 可用 |
| 普通路径 | 拖到图标上即可 |
| 拖到图标完全没反应 | 双击 bat 用交互模式；若 bat 同目录没有生成 `转换日志.txt`，说明被系统或杀软拦截 |

交互模式（双击打开后拖进窗口）是最稳的方式，对任何路径字符都安全，建议作为默认习惯。

**日志**：每次运行都会在与 bat 同目录写 `转换日志.txt`，记录启动时间、是否收到文件参数、
完整输出与退出码。若这个文件根本没生成，说明 bat 压根没被执行。

## 命令行用法

```bash
pip install pypdf

# 最简：输出到 <源目录>/<原名>_PDF/（分表 + 合并 PDF）
python xlsx2pdf.py 报表.xlsx

# 只导指定工作表，并全部横向
python xlsx2pdf.py 报表.xlsx --sheets "封面,明细,汇总" --landscape force

# 不要分表，只要一个合并 PDF（放源文件旁边）
python xlsx2pdf.py 报表.xlsx --no-split

# 自定义合并文件的路径与文件名
python xlsx2pdf.py 报表.xlsx -o D:\交付\年度报表_打印版.pdf
```

## 新增功能示例（v1.3+）

```bash
# 老格式 .xls 自动先另存为临时 .xlsx，启用字体重写与公式缓存回填
xlsx2pdf 老报表.xls --upgrade-xls

# 每个工作表导出后只保留第 1 页（也支持 -2 / 3- / 1-3,5）
xlsx2pdf 报表.xlsx --page-range 1

# 图片/Logo 水印（可与文字水印、页码同时使用）
xlsx2pdf 报表.xlsx --watermark-image logo.png \
    --watermark-image-opacity 0.12 --watermark-image-scale 0.3

# 多文件复用同一个 LibreOffice 实例，减少反复启动开销
xlsx2pdf 报表目录 --reuse-soffice
# 或连接外部已启动的 LibreOffice 监听端口
xlsx2pdf 报表.xlsx --soffice-port 2002
```

- 配置文件的 `sheet_overrides` 支持按表设置 `page_range`（如 `"明细表": {"page_range": "1-2"}`）；
- 日期/时间公式缓存值现在也会回填（`datetime`/`date`/`time`/`timedelta` → Excel 序列数）；
- 加密工作簿（非 zip 的 `.xlsx/.xlsm`）会在开始时给出明确提示，不会产生空 PDF；
- 性能对比见 [ROADMAP.md](ROADMAP.md)、[docs/COMPARISON.md](docs/COMPARISON.md)，
  可运行 `python scripts/benchmark.py --copies 4` 实测独立实例/共享实例/并行模式。

## 参数

| 参数 | 说明 |
|---|---|
| `--outdir` | 分表 PDF 的存放文件夹，默认 `<源目录>/<原名>_PDF` |
| `-o, --output` | 合并后的 PDF 路径，默认放在上述文件夹内 |
| `--no-split` | 不保存分表 PDF，只输出一个合并文件（放源文件旁） |
| `--sheets` | 只导出指定工作表，支持名称 / 序号 / 区间，逗号分隔（如 `封面,1,3-5`） |
| `--exclude-sheets` | 排除指定工作表，同样支持名称 / 序号 / 区间 |
| `--skip-hidden` | 跳过隐藏工作表 |
| `--skip-empty` | 跳过空白工作表 |
| `--list-sheets` | 只列出工作表序号/名称/可见性/尺寸/是否为空，不执行转换 |
| `--recursive` | 传入目录时递归查找子目录里的 Excel 文件 |
| `--fit` | `auto`（默认，见下）/ `none` 完全不动 / `width` 强制一页宽 / `both` 整表压进一页 / `scale` 指定百分比 |
| `--scale` | `--fit scale` 时的百分比，10–400 |
| `--paper` | `auto`（默认，沿用源文件）/ `a4` / `a3` / `a5` / `b5` / `letter` / `legal` |
| `--landscape` | `auto`（默认，沿用源文件）/ `force` 全部横向 / `portrait` 全部纵向 |
| `--repeat-header` | 跨页时重复打印表头行，可写 `1:1`、`1:2`、`1`（默认 `1:1`）；仅对未设置打印标题行的表生效，不写则沿用源文件 |
| `--auto-layout` | 按已用列宽自动选择横向/一页宽（默认关闭，完全沿用源文件页面设置） |
| `--min-scale` | `--auto-layout` 预计缩放低于该比例（0~1，默认 `0.5`）时给出可读性警告 |
| `--auto-width` | 导出前按内容自动调整已用列宽（OptimalWidth，默认关闭，不改源文件） |
| `--margin` | 页边距，单位 cm，四边相同 |
| `--center` | 内容在页面上水平居中 |
| `--no-header-footer` | 不输出页眉页脚（默认沿用源文件） |
| `--no-audit` | 跳过导出后的 PDF 错误值与字体审计扫描（只统计页数；默认执行审计） |
| `--quiet` | 只输出错误信息（写 stderr），抑制进度与提示 |
| `--verbose` | 输出各阶段耗时（预读/导出/合并/叠印/审计）与并行逐行进度 |
| `--no-merge` | 只输出分表，不合并 |
| `--no-bookmarks` | 合并不生成书签目录 |
| `--recalc` | 强制重算全部公式（**默认不重算**，见下节） |
| `--no-cache-fallback` | 关闭"用 Excel 缓存值回填"（默认开启，见下节） |
| `--ask-file` | 交互模式：由程序自己读取你拖入窗口的路径（bat 使用） |
| `--log-file` | 把输出同时写入该日志文件（bat 使用） |
| `--open` | 转换完成后自动打开合并好的 PDF（`--no-merge` 时打开文件夹） |
| `--clean` | 导出前清空输出目录里上次残留的分表 PDF（`--outdir` 指向共享目录时默认不清） |
| `--font-map` | 自定义字体映射 `原字体=目标字体`，可重复（如 `--font-map "仿宋_GB2312=仿宋"`） |
| `--no-font-fix` | 关闭导出副本的字体规范化（默认开启） |
| `--strict-fonts` | PDF 字体审计发现 Type3/未嵌入/缺 ToUnicode 时返回非零退出码 |
| `--report` | 写入 JSON 导出报告（字体映射、公式回填、错误值、页数、字体审计） |
| `--header` | 页眉文字，支持占位符 `{page}` `{pages}` `{file}` |
| `--footer` | 页脚文字，支持占位符 `{page}` `{pages}` `{file}` |
| `--page-number` | 添加页码「第 X 页 / 共 Y 页」（合并文件按总页数、分表各自编号） |
| `--watermark` | 斜向文字水印（支持 `{file}`） |
| `--watermark-opacity` | 水印不透明度，默认 `0.12` |
| `--watermark-angle` | 水印角度，默认 `45` |
| `--config` | 读取 JSON 配置文件（`options` 默认参数 + `sheet_overrides` 分表页面设置） |
| `--jobs` | 同时转换几个文件：`0` 自动（默认，多文件时最多 4 个并发）/ `1` 逐个转换 / `N` 最多 N 个 |
| `--keep-temp` | 保留中间产物便于排查 |
| `--timeout` | 单文件总超时预算秒数（默认 1800），覆盖导出与后处理阶段；预读阶段不中断 |

## 性能与排版增强（v1.3.x 优化批次）

### 性能优化

- **预读分析只读流式化**：`analyze_source()` 改用 openpyxl `read_only=True` 成对迭代（公式视图 + 数值视图同一行对齐），不再随机坐标访问；按开关按需执行（`--no-cache-fallback` / `--no-font-fix` 跳过对应扫描），并只扫描 `--sheets` 选中的工作表。
- **字体解析缓存**：字体名解析映射预构建并 memo；系统字体枚举进程内缓存；`--font-overrides.json` 由导出器复用本次字体规范化结果选择默认中文字体，避免二次枚举。
- **副本字体重写流式化**：`rewrite_xlsx_fonts()` 对图片/嵌入对象等非目标 zip 条目直接流式拷贝，不再整块读入内存；无字体需要替换时原文件保持不变。
- **PDF 后处理单通道**：`inspect_pdf()` 一次打开同时获取页数、Excel 错误值与字体审计；`--no-audit` 可跳过文本/字体扫描；Reader 均显式关闭。
- **合并写盘去双缓冲**：合并 PDF 直接流式写入目标文件（不再整份序列化进 `BytesIO`），保留目标被占用时自动换名重试。
- **环境探测缓存**：`find_soffice` / `find_lo_python` 结果进程内缓存。
- **启动与预读重叠（v1.4.1）**：校验通过后立即拉起 LibreOffice，同时做 `analyze_source`；端口探测改为短间隔退避。`--jobs 1` 的多文件转换会自动复用同一个 LibreOffice 实例。

实测数据（Windows + Python 3.13 + LibreOffice 26.2，`scripts/benchmark.py --workload all --copies 3 --json ...`）：

| 场景 | 优化前 | 优化后 | 变化 |
|---|---|---|---|
| 大表预读（3 表 × 20000 行 × 20 列，120 万单元格） | 13.79s / 峰值 RSS 1042.5MB | 8.81s / 69.5MB | 耗时 1.57×；峰值内存 **-93.3%** |
| 示例报表预读（4 表 / 6 页） | 0.35s / 50.9MB | 0.29s / 46.7MB | 约 1.2× |
| 批量 3 副本 serial（独立实例/文件） | 8.38s | 8.38s | 小文件耗时由 LibreOffice 启动主导 |
| 批量 3 副本 reuse-soffice | 5.11s | 5.10s | 相对 serial 1.64× |
| 批量 3 副本 parallel | 4.58s | 4.28s | 相对 serial **1.96×** |

原始数据见 [docs/benchmarks/baseline.json](docs/benchmarks/baseline.json) 与 [docs/benchmarks/optimized.json](docs/benchmarks/optimized.json)。
重新采集：`python scripts/benchmark.py --workload all --copies 3 --json docs/benchmarks/latest.json`（`--workload analyze|convert|all`，内存采样依赖可选 `psutil`，缺失时退回 `tracemalloc`）。

### 排版与体验增强

- **跨页重复表头**：`--repeat-header 1:1` 自动为未设置打印标题行的表设置重复行（基于 UNO `TitleRows`），默认行为不变；
- **自适应排版**：`--auto-layout` 依据已用列总宽判断是否需要转横向或压到一页宽，`--min-scale` 低于阈值时提示可读性风险（例如超宽表预计缩放 11%）；
- **自动列宽**：`--auto-width` 对已用列设置 `OptimalWidth`，改善无列宽信息或列宽过窄导致的换行/截断；
- **空表判定更准确**：`--skip-empty` 基于 UNO `queryContentCells` 判断，忽略仅格式/边框的表与纯空白字符串，数值 `0` 与公式仍视为有内容；
- **纸张扩展**：`--paper` 新增 `a5` / `b5` / `legal`；
- **静默与详细模式**：`--quiet` 仅输出错误（stderr）；`--verbose` 输出各阶段耗时，并行模式下逐行流式打印各文件进度；
- **修复**：`--landscape force` / `portrait` 在 `--paper auto` 下仅改方向标志而未同步页面宽高，导致 PDF 实际仍为纵向的问题；`scan_pdf_errors` 补充 `#CALC!`，字体审计支持从页面树继承的 Resources；
- **Python API 对齐**：`convert()` 现支持 `log_file`、`list_sheets`、`reuse_soffice`、`jobs`、`soffice_port`，非 `SystemExit` 异常统一包装为 `Xlsx2PdfError`；`--no-merge` 报告补齐页数与总页数；预读失败给出明确警告。

## 公式与 `#NAME?`（重要）

原则：**绝不让 LibreOffice 重算，改为直接取 Excel 存好的结果。**

Excel（和 WPS）每次保存都会把公式结果缓存在 xlsx 里。LibreOffice 对大部分函数能识别缓存，
但有两类会失守：

1. **它认识的函数却被禁用** ——典型是 `EVALUATE`（Excel 4.0 宏函数 / XLM）。WPS 允许在单元格里
   直接写 `=EVALUATE(D6)`，Excel 和 LibreOffice 都会报 `#NAME?`。
2. **源文件带 `ca="1"` 强制重算标记** ——WPS 会给单元格写 `calculate always`，
   LibreOffice 读到就无视缓存、强行重算，于是又掉进第 1 条。

所以工具做了两层防护：

- **不调用 `doc.calculateAll()`**，只在显式加 `--recalc` 时才重算；
- **缓存值回填**（默认开启）：导出前用 openpyxl 取出每个公式单元格的缓存结果，
  导出时把 LibreOffice 报错（`getError() != 0`）的单元格替换成该缓存值。
  只替换真正报错的单元格，能正常计算的单元格一律不动。

> **2026-11 修复**：WPS 写的 `=EVALUATE(Dn)` 是**数组公式**（`<f t="array">`），
> openpyxl 读出来不是字符串而是 `ArrayFormula` 对象。旧代码只认 `str`，
> 于是这类单元格的缓存值**整批被漏掉**，回填等于没生效——
> 表现就是"缓存回填明明开着，部分工作表仍然整页都是 `#NAME?`"。
> 现已按 `.text` 取出公式文本，缓存值回填恢复生效，`#NAME?` 归零。

效果示例（某份含 `{=EVALUATE(Dn)}` 公式列的工作表）：

| 阶段 | 结果 |
|---|---|
| 修复前 | 公式列所在页面大量显示 `#NAME?`，回填提示为空（数组公式被漏掉） |
| 修复后 | 该表示例回填 463 个单元格，`#NAME?` 归零，数值与 Excel 显示一致 |

回填发生时终端会明确告知：

```
提示：有 463 个单元格的公式 LibreOffice 无法计算，已用 Excel 保存的结果替代：
    - 明细表                      463 个
```

注意：回填后这些单元格在 PDF 里是**静态数值**，不再随公式联动——但 PDF 本来就是静态的，
不影响结果。想关掉回填用 `--no-cache-fallback`。

若回填后仍有错误值（说明源文件本身没存缓存，或缓存值就是错误），脚本会逐页点名：

```
注意：以下工作表的 PDF 中含有 Excel 错误值：
    - 明细表                  第1页 #NAME?
```

### 治本建议

`EVALUATE` 这类公式只在 WPS 里成立，换 Excel 打开同样报错。如果这份表还要发给别人用，
建议把 `=EVALUATE(D6)` 改成直接引用或等价的常规公式（例如被引用单元格本身就是所需结果时，
改为 `=D6`），一劳永逸地消除兼容问题。

## 版面继承规则

默认**完全沿用 Excel 里的页面设置**，不做任何改写：

| 项目 | 处理方式 |
|---|---|
| 纸张方向（横/纵） | 沿用源表，每张表可以不同 |
| 纸张大小（A4/A3/Letter 等） | 沿用源表 |
| 页边距、页眉页脚、水平居中 | 沿用源表 |
| 打印区域 | 沿用源表，只导出该区域 |
| 打印标题行（跨页重复表头） | 沿用源表 |
| 手动分页符 | 保留 |
| 缩放比例 / 适应页数 | 源表设过就原样保留 |

`--fit auto`（默认值）只在一个前提动作：**当源表完全没设过缩放**（缩放 100%、且未勾选
"调整为 N 页宽"）时，自动补一个"所有列压到一页宽"。这样宽表和图不会被切成两页，
而你自己精心设过缩放的表不会被改动。要求绝对原样时用 `--fit none`。

## WPS 字体与中文/符号乱码（2026-12 修复）

WPS 生成的 `.xlsx` 常见以下差异，旧版本直接交给 LibreOffice 时可能出现缺字、方块、
中文变成极细/错位字形、符号变成别的符号，或因字体缺失回退成 Type3 字形：

1. **中文字体名依赖本机安装**：`仿宋_GB2312`、`楷体_GB2312`、`方正小标宋简体`
   等常只装在用户字体目录（`%LOCALAPPDATA%\Microsoft\Windows\Fonts`），换一台电脑
   就没有；LibreOffice 只能回退到通用字体（实测退到 `NotoSansSC-Thin` 变量字体，
   导出成 Type3 字形，影响显示与复制）。
2. **主题字体 `<a:ea typeface=""/>` 为空**，主题里 `Hans` 字体是中文名；部分 WPS
   字体条目还省略 `<name>`（如 `<font><b/><sz .../></font>`），都会触发通用回退。
3. **字体名写成数字字符引用**（如 `&#x5B8B;&#x4F53;`）或带竖排前缀 `@宋体`。
4. **富文本 run 级字体**在 `sharedStrings.xml`/工作表 XML 的 `<rFont val="...">`，
   与 `styles.xml` 的 `<font><name>` 相互独立。
5. **西文字体承载中文（Calibri/Arial/Times 等）**：LibreOffice 会调用通用 CJK 回退，
   而不是西文字体的亚洲字体槽位。
6. **符号字体误用**：`Wingdings`/`Symbol`/`Webdings` 等被用在中文或 `±×÷≤≥√①㎡℃`
   上会出现错字；同时真正用 Wingdings 存的 `ü`/`þ` 等图标字符不能被误改。

导出器现在会在**临时副本**上自动做兼容处理（不改源文件，只影响本次导出）：

- 枚举系统字体（Windows 读注册表 HKLM/HKCU，Linux 读 `fc-list`），把 `宋体`→`SimSun`、
  `黑体`→`SimHei`、`仿宋`→`FangSong`、`楷体`→`KaiTi`；缺失的 `仿宋_GB2312`、
  `楷体_GB2312`、`方正小标宋简体` 等按可用字体回退；去掉 `@` 前缀；给未写名字的
  字体补默认中文字体（`SimSun`/`Microsoft YaHei`/`Noto Sans CJK` 优先级）；
- 重写 `styles.xml`、`theme1.xml`、`sharedStrings.xml` 与内联富文本的字体名；
- 对西文字体承载中文的单元格，通过 UNO 只改 `CharFontNameAsian`（保留原西文字体）；
- 对符号字体误用于中文/通用 Unicode 符号的单元格，改回中文字体；纯 ASCII / Latin-1
  / 私有区字符的 Wingdings 用法保持不动；
- 导出后审计 PDF：检查 Type3 字体、未嵌入字体、缺少 ToUnicode 的字体并汇总提示。

实测一份 WPS 生成的报表样本：36 处字体名完成规范化（12 处无名 Bold 条目补
`SimSun`、23 处 `宋体`→`SimSun`、1 处 `黑体`→`SimHei`），6 个 `=EVALUATE(...)` /
依赖公式单元格用缓存值正确回填，输出 PDF 只剩嵌入良好的 TrueType 字体，
`#NAME?` 归零，无 Type3 告警。

常用排障参数：

```bash
# 查看报告（字体映射、回填、字体审计、页数）
python xlsx2pdf.py 表.xlsx --report 报告.json
# 指定某字体替换，或忽略某个缺失字体提示
python xlsx2pdf.py 表.xlsx --font-map "仿宋_GB2312=仿宋"
# 严格模式：字体审计有问题时返回非零退出码（适合脚本/CI）
python xlsx2pdf.py 表.xlsx --strict-fonts
# 关闭自动字体规范化（完全按源文件字体交给 LibreOffice）
python xlsx2pdf.py 表.xlsx --no-font-fix
```

## 工作表筛选

```bash
# 先看序号、可见性、是否空表
python xlsx2pdf.py 表.xlsx --list-sheets

# 只导第 1、3~5 张，排除第 4 张和「草稿」表
python xlsx2pdf.py 表.xlsx --sheets "1,3-5" --exclude-sheets "4,草稿"

# 跳过隐藏表 + 空表
python xlsx2pdf.py 表.xlsx --skip-hidden --skip-empty
```

- `--sheets` / `--exclude-sheets` 均支持中文表名、1 起始序号、`a-b` 区间，可中英文逗号；
- 无效序号/区间与不存在的表名会分别提示；导出顺序始终按工作簿内工作表顺序。

## 批量目录转换

输入可以直接是文件夹（默认不递归，`--recursive` 递归子目录）：

```bash
python xlsx2pdf.py "D:\报表\2026-12" --recursive --report "D:\报表\报告"
```

- 自动只挑 `.xlsx/.xlsm/.xls`，跳过 `~$` 开头的 Office 临时/锁定文件，重复路径去重；
- 多文件沿用自动并发（`--jobs N` 可固定并发数），每个文件输出独立报告
  （`--report` 给 `.json` 时生成 `<原文件名>_report.json`；给目录或空后缀目录路径时
  生成 `<目录>/<原文件名>_report.json`）。

## 页眉 / 页脚 / 页码 / 水印

这三类叠印在合并完成后处理（可选依赖 `pymupdf`，`pip install pymupdf`）：

```bash
python xlsx2pdf.py 报表.xlsx --header "{file} · 内部资料" \
    --footer "编制：项目部" --page-number \
    --watermark "内部资料 禁止外传" --watermark-opacity 0.14 --watermark-angle 45
```

- 占位符：`{page}` 当前页、`{pages}` 总页数、`{file}` 源文件名（不含扩展名）；
- 合并 PDF 的页码按**整份合并文件**总页数编号；`--no-split` 时只处理合并文件；
- 同时存在 `--footer` 和 `--page-number` 时，页脚在左下、页码在右下；
- 水印为斜向居中半透明文字，字号按页面宽度自动适配；
- 叠加后会做字体子集化，避免内嵌整套 CJK 字体导致文件膨胀；书签与文档属性保留。

## 配置文件与分表页面覆盖

`--config` 读取 JSON，`options` 提供默认参数（命令行显式参数优先），
`sheet_overrides` 可按工作表名覆盖纸张、方向、缩放、页边距、居中、页眉页脚开关：

```json
{
  "options": {
    "skip_hidden": true,
    "skip_empty": true,
    "fit": "auto",
    "page_number": true,
    "watermark": "内部资料",
    "font_map": {"Calibri": "Arial"}
  },
  "sheet_overrides": {
    "明细表": {"paper": "a3", "landscape": "force", "margin": 1.2},
    "封面": {"fit": "none", "center": true}
  }
}
```

```bash
python xlsx2pdf.py 报表.xlsx --config 报表.json -o 报表_打印版.pdf --report 报告.json
```

- `options` 支持上表所有 CLI 参数（连字符/下划线等价，`font_map` 可写对象）；
- `sheet_overrides` 支持 `fit`、`scale`、`paper`、`landscape`、`margin`、`center`、
  `no_header_footer`，仅对列出的工作表临时应用，不影响其他表；
- 未知键会给出提示并忽略，不会静默改变行为。

## 导出报告

`--report PATH`（或目录）写出 JSON 报告，包含：源文件、引擎路径、每表分表 PDF、
页数、回填单元格数、字体纠偏数、字体映射表（`fonts`）、PDF 字体审计（`font_audit`）、
公式错误值（`formula_errors`）、缺失/无效工作表选择器、合并输出与叠印文件列表。
配合 `--strict-fonts` 可用于批处理流水线质量门禁。

## 合并结果的特性

- **顺序**：严格按工作簿内工作表顺序，不按字母序。
- **书签**：自动生成一级书签，每个工作表一个条目，可直接跳转。
- **内容保真**：单元格格式、列宽行高、合并单元格、条件格式、图表、图片均按源文件呈现。
- **跨表公式**：完整保留。汇总表引用明细表的公式仍能算出正确值，不会出现 `#REF!`。
- **空表处理**：导出为 0 页的工作表会被跳过，不会在合并结果里留下空页。
- **文档属性**：标题写为源文件名，便于阅读器标题栏与后续检索。

## 多文件并行

一次拖入 / 传入多个文件时，默认**自动并发**：并发数 = `min(4, CPU 核数, 文件数)`，
单个文件时恒为 1（并发没有意义）。想强制逐个转换用 `--jobs 1`，
想固定并发数用 `--jobs N`。`--jobs 1` 或 `-o` 导致的单路批量转换会自动复用同一个
LibreOffice 实例，不必再手动加 `--reuse-soffice`。

```
拖入 5 个表 →  并行转换 5 个文件（同时最多 4 个）…
                [1/5] A.xlsx 完成（第 1 个，成功）
                ...
              全部完成：5 个文件，用时 41.2 秒，全部成功
```

实测两个 10 表 / 52 页的文件：逐个转换 35.5s，两路并发 20.5s（约 1.7 倍）。
并发收益达不到线性，是因为每个 LibreOffice 实例本身就要吃 CPU 和磁盘，
多开时互相争抢。

**为什么用子进程而不是线程**：`run_one()` 会改 `args.input`，线程共享同一个
Namespace 会互相覆盖；`--log-file` 的 Tee 替换的也是全局 `sys.stdout`，
多线程写同一份日志会串行错乱；而每个文件本来就要拉起一个独立的 LibreOffice
（独立 user profile + 随机端口），进程边界与资源边界天然对齐。

几个配套细节：

| 情况 | 处理 |
|---|---|
| 某个文件失败 | 不影响其他文件，结束时汇总"失败 N 个（第 x、y 个）"，退出码 1 |
| 多个文件 + `--outdir` | 自动按 `<outdir>/<文件名>/` 分子目录，避免分表 PDF 互相覆盖 |
| 多个文件 + `-o` | 强制改为逐个转换（同一路径并发写会互相覆盖） |
| `Ctrl+C` | 回收所有子进程（含它们拉起的 soffice），不再等全部跑完 |
| 父进程被强杀 | Windows 下子进程挂在 Job Object 上，父进程一死整棵树被内核回收，不留孤儿 |

**内存**：每个并发实例约占 200–400MB。`--jobs 4` 大致需要 1–1.5GB 空闲内存；
老旧机器建议 `--jobs 2`。

## 实现要点

1. 启动独立的 headless LibreOffice 实例（独立 user profile + 随机空闲端口，不干扰已打开的 LibreOffice）。
2. 把源文件复制为一份临时副本（只复制一次，副本本身不被修改）。
3. **整份文档只加载一次**（旧版是每张表重新加载一次）。每个目标表导出前**把其他所有工作表设为隐藏**——
   Calc 导出 PDF 时会跳过隐藏表，同时它们仍在文档里，跨表公式引用不会断。
4. 导出 `calc_pdf_Export`，随后还原可见性、打印区域、页面样式，再处理下一张表。
5. 全部导出后按顺序用 pypdf 合并，写入书签与文档属性，并扫描错误值。

为什么要自己管"还原"：页面样式是**文档级共享**的（多张表可能引用同一个 PageStyle），
单次加载省下的时间必须用"每张表导出后把改过的东西按快照写回去"来换。
实测同一份 10 表 / 52 页的文件：23.7s → 17.2s，输出逐页比对一致。

### 全局覆盖作用于全部分节

Calc 允许在**手动分页符**处切换页面样式，一张表可以有多套页面样式。
旧版只改 `sheet.PageStyle` 一套，于是 `--landscape force` 会出现
"前两页还是纵向、第三页才横向"的半吊子结果。现在覆盖项写到**所有页面样式**上，
导出后整体还原。

### 六个必须避开的坑（均已实测）

- **不能用 `Sheets.importSheet()` 复制工作表**：它不携带页面样式。源表的 A3 横向、
  2cm 页边距、居中设置复制后全部丢失，统一退化为 A4 纵向的 `Default` 样式，
  表现为"导出的横纵向和 Excel 里不一致"。
- **不能靠"删除其他工作表"来隔离**：删表会让跨表公式变成 `#REF!`
  （实测 `=SUM(明细!A1:A5)` 由 150 变成 `#REF!`）。
- **仅隐藏还不够**：隐藏工作表的 `PrintAreas` 仍会被当成独立打印作业输出，
  在每个 PDF 末尾混入一页别人的内容。必须在隐藏的同时清空其打印区域。
- **不能强制重算**：会把缓存值冲成 `#NAME?`。但仅仅"不主动重算"还不够——
  WPS 写的 `ca="1"` 属性会让 LibreOffice 自己重算，所以必须有缓存值回填兜底。
- **缓存值不能只认字符串公式**：数组公式在 openpyxl 里是 `ArrayFormula` 对象，
  只判断 `isinstance(value, str)` 会把整批 `{=EVALUATE(...)}` 漏掉（旧版的真实 bug）。
- 另注：Calc 的百分比缩放属性是 `PageScale`（`ScaleToWidth` 并不存在）。
- 目标文件被占用时（PDF 阅读器正打开），自动改存为 `xxx_2.pdf` 并提示，不会中断整个任务。

## 关于跨页重复表头

第 2 页起是否重复表头，取决于**源文件的打印设置**，脚本会忠实沿用：
Excel 中 `页面布局 → 打印标题 → 顶端标题行` 填 `$1:$1`，保存后重新导出即可。
脚本会在导出后检测并提示哪些跨页工作表没有设置打印标题。

## 参与贡献与对比

- 贡献指南：[CONTRIBUTING.md](CONTRIBUTING.md) · 行为准则：[CODE_OF_CONDUCT.md](CODE_OF_CONDUCT.md) · 安全策略：[SECURITY.md](SECURITY.md)
- 路线图：[ROADMAP.md](ROADMAP.md) · 同类项目对比：[docs/COMPARISON.md](docs/COMPARISON.md) · 发布流程：[docs/RELEASING.md](docs/RELEASING.md)

## 文件说明

```
拖入Excel转PDF.bat  拖放入口：把 xlsx 拖到它图标上即可
pyproject.toml     打包配置（pip/PyPI、命令入口 xlsx2pdf、可选依赖 stamp）
Dockerfile         无头容器：LibreOffice + 中文字体 + xlsx2pdf
xlsx2pdf.py        兼容旧入口；实际实现位于 src/northbound_xlsx2pdf/
src/northbound_xlsx2pdf/
  __init__.py      版本号、convert() / Xlsx2PdfError 导出
  __main__.py      python -m northbound_xlsx2pdf
  cli.py           主入口：环境探测、引擎调度、合并、叠印、配置与报告、Python API
  lo_export.py     UNO 导出器（由 LibreOffice 可用 python 执行）
  wps_fonts.py     字体兼容：系统字体枚举、映射表、副本字体重写、工作表选择器
使用说明.txt       面向普通用户的快速上手说明（随 Release 压缩包分发）
README_EN.md       英文说明（PyPI 项目描述）
CHANGELOG.md      版本更新记录
ROADMAP.md        路线图；docs/COMPARISON.md 同类项目对比；docs/RELEASING.md 发布流程
CONTRIBUTING.md / CODE_OF_CONDUCT.md / SECURITY.md   贡献指南、行为准则与安全策略
docs/demo.png      README 演示截图
scripts/
  build_release.py  构建 GitHub Releases 免安装压缩包
  benchmark.py      独立实例/共享实例/并行模式耗时基准
  verify_pypi.py    全新虚拟环境从 PyPI 安装并做最小转换验证
tests/
  test_wps_compat.py     字体兼容与新增功能自动化测试（unittest）
  test_optimizations.py  预读/字体缓存/PDF 管线/API 一致性/Wave2 功能测试
docs/
  benchmarks/            基准测试基线（baseline.json）与优化后（optimized.json）数据
sample/
  make_sample.py       生成示例工作簿（含格式、图表、隐藏表）
  make_layout_test.py  生成版面测试工作簿（横/纵、A3/A4、缩放、打印区域、分页符）
  示例报表.xlsx         示例文件，可直接用于试跑
```

`src/northbound_xlsx2pdf/` 包目录需与 `xlsx2pdf.py` 位于同一层级；`_lo_export.py`、`_wps_fonts.py`
为兼容旧脚本的转发入口。Linux 发行版打包的 LibreOffice 若没有内置 python，请安装
`python3-uno`（Debian/Ubuntu：`sudo apt install python3-uno`），程序会自动探测带 `uno` 的
系统 `python3`。
`拖入Excel转PDF.bat` 若被单独复制到别处（如桌面），会先找同级目录，
再回退到 `%USERPROFILE%\Desktop\WorkBuddy\xlsx2pdf\` 下的主脚本。

## 已知限制

- `.xls` 老格式依赖 LibreOffice 能正常打开，个别加密文件会失败；
  且 `.xls` 不走缓存值回填（openpyxl 读不了），此类文件的 `#NAME?` 无法兜底。
- 工作表很多的大文件仍要逐张导出（导出本身无法并行，每表约 0.5–2 秒）；
  逐表导出时版面重排的累积误差，偶尔会让**极窄列**里的中文换行位置与旧版差一个字
  （列宽、字号、内容均完全相同，肉眼几乎不可见）。
- 极复杂图表（数据透视表联动、外部链接图表）可能因 LibreOffice 渲染差异与 Excel 有细微不同。
- 工作表若设了"顶端标题行"，同时又被 `--fit` 强制改变缩放，标题行的重复位置以 Calc 计算为准。
- 若源文件存在 LibreOffice 无法计算的函数且**文件内没有缓存值**（如由程序生成、从未用 Excel 打开保存过），
  对应单元格会显示 `#NAME?`，此时可试 `--recalc`；仍不行则只能用 Excel 处理。
- `.xls` 老格式不是 zip 包，字体规范化与符号字体/西文承载中文纠偏无法自动处理，
  导出时会提示已跳过；建议先用 WPS/Excel 另存为 `.xlsx`。
- 页眉/页脚/页码/水印依赖可选包 `pymupdf`；未安装时只有使用这些参数才会报错提示。
- 分表页面覆盖（`sheet_overrides`）仅对列出的表临时切换页面样式，切回时会影响该表排版重算，
  工作表很多且全部设置了覆盖时可感知耗时增加。
- 字体纠偏通过逐单元格设置 UNO 属性，超大表若包含大量「西文字体+中文」单元格，导出前会略增耗时。

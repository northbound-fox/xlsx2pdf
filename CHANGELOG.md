# 更新记录

## v1.4.1（2026-12-28）

### 性能优化
- 单文件转换时提前启动 LibreOffice，与 `analyze_source` 预读重叠，缩短总耗时。
- LibreOffice 端口探测与 UNO 连接改为更短的退避轮询，减少就绪后的空等。
- `--jobs 1`、`-o` 等多文件单路转换时自动复用同一个 LibreOffice 实例。

## v1.4.0（2026-12-18）

### 性能优化
- 预读 `analyze_source` 改为 openpyxl 只读模式成对迭代，按开关与工作表选择器按需扫描；120 万单元格大表预读耗时 13.79s → 8.81s，峰值 RSS 1042.5MB → 69.5MB（-93.3%）。
- 字体解析映射预构建并 memo，系统字体枚举进程内缓存；`rewrite_xlsx_fonts` 非目标 zip 条目流式拷贝，无替换时不改写副本。
- PDF 后处理 `inspect_pdf()` 单次打开同时取页数/错误值/字体审计，Reader 显式关闭；新增 `--no-audit`；合并 PDF 直接流式写盘（去掉整份 `BytesIO` 副本）。
- `find_soffice` / `find_lo_python` 结果缓存；`scripts/benchmark.py` 支持 `--workload analyze|convert|all`、`--json` 与峰值 RSS 采样。

### 新增功能与易用性
- `--repeat-header [ROWS]`：为未设置打印标题行的表自动设置跨页重复表头行（默认关闭）。
- `--auto-layout` / `--min-scale`：按已用列宽自动选择横向/一页宽，并提示预计缩放过低的可读性风险。
- `--auto-width`：按内容设置列宽（`OptimalWidth`）。
- `--paper` 新增 `a5` / `b5` / `legal`。
- `--quiet` / `--verbose`：安静模式仅错误输出到 stderr；详细模式输出各阶段耗时与并行逐行进度。
- Python API `convert()` 对齐 CLI：支持 `log_file`、`list_sheets`、`reuse_soffice`、`jobs`、`soffice_port`，异常统一包装为 `Xlsx2PdfError`；`--no-merge` 报告补齐页数。

### 正确性与边界修复
- 修复 `--landscape force` / `portrait` 在 `--paper auto` 下未同步交换页面宽高、PDF 仍为纵向的问题。
- `--skip-empty` 改用 UNO `queryContentCells` 判定：忽略仅格式/纯空白字符串表，数值 0 与公式仍保留。
- 错误扫描补充 `#CALC!`；字体审计支持页面树继承的 Resources；预读失败给出明确诊断；`--timeout` 覆盖单文件导出与后处理预算。
- 测试扩充至 38 个用例（新增 `tests/test_optimizations.py`），基准数据保存于 `docs/benchmarks/`。

## v1.3.0（2026-12-18）

### 新功能
- 日期/时间类公式缓存值回填：`datetime`/`date`/`time`/`timedelta` 自动换算为 Excel 序列数并保留数字格式。
- 老格式 `.xls` 支持 `--upgrade-xls`：先由 LibreOffice 另存为临时 `.xlsx`，再启用字体规范化与公式缓存回填；未开启时也会给出明确提示。
- 加密/损坏工作簿检测：非 zip 的 `.xlsx/.xlsm` 提前提示不支持自动解密，LibreOffice 无法打开时错误信息更明确。
- 图片/Logo 水印：`--watermark-image`、`--watermark-image-opacity`、`--watermark-image-scale`（可选 PyMuPDF，支持透明 PNG/JPG）。
- 单表页码范围导出：`--page-range` 支持 `1-3,5`、`-2`、`3-`；配置 `sheet_overrides.<表>.page_range` 可按表设置。
- 性能：`--reuse-soffice` 多文件复用同一个常驻 LibreOffice 实例；`--soffice-port` 可连接外部已启动的监听实例（自动单路串行）。
- 新增 `scripts/benchmark.py`（独立/共享/并行模式耗时对比）与 `scripts/verify_pypi.py`（全新虚拟环境从 PyPI 安装并验证）。

### 质量、发布与文档
- 新增 `ruff` lint 与 `pip-audit` 依赖审计门禁（CI 与 Release 工作流），新增 CodeQL 与 Dependabot 配置。
- Release 资产增加 `SHA256SUMS.txt` 与 GitHub Artifact Attestations；GHCR 同时发布 core 标签与 `-full`（含 PyMuPDF）镜像；PyPI 发布后自动执行全新安装复测。
- 新增 `CODE_OF_CONDUCT.md`、`ROADMAP.md`、`docs/COMPARISON.md`；README/README_EN 更新为 PyPI 首选安装状态、PyPI 徽章、新功能示例与社区链接。

## v1.2.0（2026-12-18）

- **PyPI 发行包改名**：`xlsx2pdf` 已被 INSOFT s.r.o. 的 PyPI 项目占用，发行包名改为
  `northbound-xlsx2pdf`，导入包名相应改为 `northbound_xlsx2pdf`；命令行 `xlsx2pdf` 与仓库名保持不变。
- 修复 Release 工作流的 PyPI 发布目录：仅上传 `.whl` 与 `.tar.gz`，不再把便携 `.zip` 交给 PyPI 校验。
- PyPI Trusted Publisher 需指向项目 `northbound-xlsx2pdf`（Workflow `release.yml`、Environment `pypi`）。

## v1.1.1（2026-12-18）

- 修复非 UTF-8 控制台（如英文 Windows cp1252 或 CI 环境）直接运行 CLI/Python API 时打印中文抛
  `UnicodeEncodeError` 的问题：主程序与 LibreOffice 导出器 stdout/stderr 均启用 `errors="replace"`；
  同时避免导出成功后的日志编码错误被误判为工作表导出失败。
- CI 增加 Windows 3.13 与 Ubuntu 3.8/3.13 实测，并自动构建 wheel/sdist/zip、发布 GHCR Docker 镜像。

## v1.1.0（2026-12-18）

### 打包与集成
- 重构为标准 `src/xlsx2pdf/` 包布局，新增 `pyproject.toml`，支持 `pip install` / `pipx install`、
  `xlsx2pdf` 控制台命令与 `python -m xlsx2pdf`；旧根目录脚本保留为兼容入口。
- 新增 Python API：`xlsx2pdf.convert(path, output=..., outdir=..., **options)`，返回报告字典，
  失败抛出 `Xlsx2PdfError`（含 `.report`、`.returncode`），版本号 `xlsx2pdf --version`。
- 新增 `Dockerfile` / `.dockerignore`：内置 Debian LibreOffice Calc、`python3-uno` 与
  `fonts-noto-cjk`/`fonts-wqy-microhei`；`INSTALL_STAMP=1` 可按需加入 PyMuPDF 叠印能力。
- 新增 CI（Ubuntu 3.8/3.13 + Windows 3.13）与 Release 工作流（构建 wheel/sdist/zip、
  发布 GitHub Release、可选 GHCR 镜像与 PyPI Trusted Publishing）。
- 修复 Linux 下 `find_lo_python()`：当 LibreOffice 无内置 python 时自动探测带 `uno` 的系统
  `python3`（Debian/Ubuntu 的 `python3-uno`），并补充 snap/flatpak/Homebrew/hash 等 `soffice` 候选路径。

### 文档与社区
- 新增英文 `README_EN.md`（PyPI 长描述）、`docs/demo.png` 演示截图；
- 新增 `CONTRIBUTING.md`、`SECURITY.md`、Issue 表单与 PR 模板；README 补充 badges、安装方式与 API 示例。

## v1.0.0（2026-12-18）

首个公开版本。

### 核心功能
- Excel 工作簿按工作表拆分导出 PDF（LibreOffice headless + UNO），并按原顺序合并为一份 PDF（pypdf，带书签与文档属性）。
- 公式缓存值回填：保留 Excel/WPS 已算好的结果，兼容 WPS `EVALUATE`、`ArrayFormula` 数组公式与 `ca="1"` 强制重算标记。
- WPS 字体兼容：系统字体枚举、字体名映射与回退、副本字体规范化（styles/theme/sharedStrings/内联富文本）、西文字体承载中文与符号字体误用纠偏。
- PDF 字体审计：检查 Type3 字体、未嵌入字体、缺少 ToUnicode 映射，支持 `--strict-fonts`。
- 工作表筛选：名称/序号/区间选择、排除、跳过隐藏表与空表、`--list-sheets`。
- 批量目录转换与自动并发（`--recursive`、`--jobs`），跳过 `~$` 临时文件。
- 页眉/页脚/页码/斜向文字水印（可选依赖 pymupdf）。
- JSON 导出报告（`--report`）与配置文件/分表页面覆盖（`--config`）。

### 发布物
- `xlsx2pdf-1.0.0.zip`：免安装压缩包，解压后双击 `拖入Excel转PDF.bat` 使用。
  （仍需本机已安装 Python 3.8+ 与 LibreOffice；首次运行自动安装 Python 依赖。）

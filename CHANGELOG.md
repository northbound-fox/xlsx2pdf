# 更新记录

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

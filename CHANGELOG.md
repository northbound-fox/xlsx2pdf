# 更新记录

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

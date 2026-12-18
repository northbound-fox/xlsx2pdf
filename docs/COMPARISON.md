# 同类项目对比（2026-12）

GitHub 与 PyPI 上同类工具众多，但定位差异明显。下表按公开仓库信息（Stars 为
2026-12-18 抓取值）整理，仅供选型参考；Stars 不是质量指标。

| 项目 | 路线 | 跨平台 / 无需 MS Office | Chinese/WPS 兼容 | 分表导出 + 合并书签 | 公式缓存回填 | 批量/并发/报告 | 许可 |
|---|---|---|---|---|---|---|---|
| **northbound-xlsx2pdf** | LibreOffice UNO + pypdf | ✅ / ✅ | ✅ 字体重写、符号字体纠偏、Type3 审计 | ✅ | ✅ 含 ArrayFormula | ✅ 目录/并发/JSON 报告/配置 | MIT |
| [gotenberg/gotenberg](https://github.com/gotenberg/gotenberg) | Docker HTTP API（LibreOffice + Chromium） | ✅ / ✅ | 由 LibreOffice 自动替换 | 通用 PDF 后处理，非按工作表 | 否 | ✅ API、PDF/A、PDF/UA、签名等 | MIT |
| [unoconv/unoconv](https://github.com/unoconv/unoconv) | LibreOffice UNO CLI | ✅ / ✅ | 由 LibreOffice 自动替换 | 否 | 否 | 单次转换 CLI（已由 unoserver 接替） | GPL-2.0 |
| [unoconv/unoserver](https://github.com/unoconv/unoserver) | LibreOffice 常驻监听服务 | ✅ / ✅ | 由 LibreOffice 自动替换 | 否 | 否 | ✅ 高性能批量服务 | MIT |
| [AlJohri/docx2pdf](https://github.com/AlJohri/docx2pdf) | Windows/macOS 调 Microsoft Word | ❌ 需 MS Office | 不涉及（Word） | 不涉及 | 否 | 批量文件夹 | MIT |
| [caryyu/excel2pdf](https://github.com/caryyu/excel2pdf) | Java POI + iText 重排 | ✅ / ✅ | 无专门处理；复杂版式依实现 | 支持多文件合并 | 否 | 类库集成 | Apache-2.0 |
| [fortianwei/office-convert](https://github.com/fortianwei/office-convert) | Windows COM 调 Office | ❌ 需 MS Office | 取决于 Office | 否 | 否 | Windows 服务化示例 | 未声明 |

## 我们的差异化

1. **面向中文/WPS 工程报表的完整兼容链路**：字体名映射/回退、styles/theme/富文本
   重写、西文字体承载中文、`Wingdings`/`Symbol` 误用纠偏、Type3 字体审计，以及
   WPS `EVALUATE`/数组公式的缓存值回填。
2. **报表交付级工作流**：按工作表拆分、按原顺序合并并生成书签，保留页面设置、
   打印区域、重复表头与跨表公式；支持筛表、跳过隐藏/空表、页码范围、配置覆盖、
   质量报告与严格门禁。
3. **本地隐私与轻量运行**：只依赖本机 LibreOffice 与两个 Python 包（可选 PyMuPDF），
   不上传文档；同时提供免安装 zip、PyPI wheel 与 Docker 镜像。
4. **可观测与可调排版（v1.4+）**：大表预读改为只读流式（120 万单元格峰值 RSS 约 1GB →
   70MB），提供阶段耗时/静默模式、跨页表头重复、自适应横纵向/一页宽、自动列宽与
   可复现基准脚本（`scripts/benchmark.py`，含峰值内存与 JSON 输出）。

## 何时选择其他项目

- 需要通用 HTTP 文档 API、PDF/A 归档、签名/脱敏或 Chromium 网页转 PDF：选 Gotenberg。
- 需要极致 Excel 打印保真度且本机有 Microsoft Office：可考虑 Office COM 方案。
- 需要自行重排版式并嵌入 Java 业务系统：可评估 POI/iText 类库。
- 只需要把一批 Excel 原样转成整本 PDF，不关心分表、中文 WPS 字体和公式缓存：
  直接调用 `libreoffice --headless --convert-to pdf` 或 unoserver 更轻。

## 已知限制

- 渲染质量最终受 LibreOffice 版本影响（复杂图表/数据透视/外链等可能与 Excel 略有差异）。
- 打开密码加密的工作簿暂不自动解密，会给出明确提示。
- 页码/水印/图片叠印依赖可选 PyMuPDF（AGPL-3.0 或商业许可），核心功能不依赖它。

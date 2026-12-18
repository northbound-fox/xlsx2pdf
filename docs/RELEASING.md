# 发布流程（维护者）

## 1. 版本号

同步修改：

- `src/northbound_xlsx2pdf/__init__.py` 的 `__version__`
- `src/northbound_xlsx2pdf/cli.py` 兼容脚本模式时的 `__version__` 回退值
- `pyproject.toml` 的 `project.version`
- `CHANGELOG.md` 增加对应版本段落
- `README.md` / `README_EN.md`、`docs/RELEASING.md`、`.github/workflows/release.yml`
  示例，以及 `scripts/verify_pypi.py` 中的版本示例

## 2. 本地验证

```bash
python -m ruff check src tests scripts xlsx2pdf.py _lo_export.py _wps_fonts.py
python -m pip_audit -r requirements.txt
python -m unittest discover -s tests -v
python -m build                         # dist/*.whl + *.tar.gz
python scripts/build_release.py vX.Y.Z  # dist/xlsx2pdf-X.Y.Z.zip
```

建议在全新虚拟环境安装 wheel 后执行 `xlsx2pdf --version` 与一次示例转换（见 CI）。

## 3. 自动发布（GitHub Actions）

`.github/workflows/release.yml` 在推送 `v*` 标签（或手动 `workflow_dispatch`）时：

1. Ubuntu + LibreOffice + 中文字体环境运行全部测试；
2. 构建 sdist、wheel 与免安装 zip；
3. 生成 `dist/SHA256SUMS.txt`，为构建产物生成 GitHub Artifact Attestations；
4. 创建/更新 GitHub Release 并上传 `*.zip`、`*.whl`、`*.tar.gz`、`SHA256SUMS.txt`；
5. 构建并推送 GHCR 镜像：基础标签（core，`INSTALL_STAMP=0`）与 `-full` 标签（含 PyMuPDF；
   同时生成 `latest-full`）；
6. 可选发布 PyPI，并在发布后于全新环境从 PyPI 安装复测 `--version` 与 API 导入。

```bash
git tag -a v1.4.0 -m "xlsx2pdf v1.4.0"
git push origin v1.4.0
```

## 4. 启用 PyPI Trusted Publishing（可选）

无需保存 PyPI Token：

1. 在 PyPI 账户的 **Publishing / Trusted Publishers** 新增 GitHub Publisher：
   - Project name: `northbound-xlsx2pdf`
   - Owner: `northbound-fox`
   - Repository: `xlsx2pdf`
   - Workflow name: `release.yml`
   - Environment: `pypi`
2. 在 GitHub 仓库 **Settings → Environments** 新建 `pypi` 环境；
3. 在 **Settings → Variables → Actions** 新建仓库变量 `PYPI_PUBLISH=true`。

满足以上条件后，release 工作流的 `pypi` 任务会自动发布。未配置前该任务自动跳过。

## 5. 注意事项

- 可选叠印功能依赖 PyMuPDF（AGPL-3.0 或商业许可）。本地核心 wheel / zip / GHCR 默认镜像
  不带 PyMuPDF；Docker 可加 `--build-arg INSTALL_STAMP=1` 自行构建完整版。
- 提交新增/修改的工作流文件需要 GitHub 凭据具备 `workflow` 权限：
  `gh auth refresh -h github.com -s workflow`。

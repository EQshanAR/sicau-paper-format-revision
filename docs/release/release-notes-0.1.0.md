# Thesis Formatter 0.1.0 发布说明

## 发布范围

- Windows 桌面版 Thesis Formatter。
- 支持从 `dist\ThesisFormatter` 运行 portable 版。
- 支持通过 `output\installer\ThesisFormatter-Setup.exe` 安装。
- 支持导入文本、TXT、Markdown、DOCX、PDF 和图片格式规则。
- 支持论文 DOC/DOCX 的格式审查、报告导出和安全修复输出。

## 新增：格式审查与安全修复

- 格式审查会生成 `audit.json`、`audit.md`、`audit.html` 和 `patch_plan.json`。
- 审查结果区分通过、失败、跳过、依赖缺失和需要人工复核的项目。
- 安全修复读取 `patch_plan.json`，输出新的 DOCX、`.changes.json` 和 `.changes.md`。
- 源 DOCX 不会被覆盖，输出路径必须不同于源路径，已有输出 DOCX 或 `.changes.*` 记录会被拒绝。

## 已知限制

- Microsoft Word 未安装时，高保真处理、`.doc` 转换和部分 PDF 预览能力会降级。
- Tesseract 未安装时，图片规则和扫描版 PDF OCR 不可用。
- Poppler 未安装时，扫描版 PDF 页面转图片能力不可用。
- 安全修复只覆盖低风险格式项；复杂表格、页眉页脚、分页、目录和学校特殊模板仍需人工复核。
- OCR 和云端辅助解析结果可能需要人工校对。

## 外部依赖

- Microsoft Word，用于 Word COM 高保真文档处理。
- Tesseract OCR，可选，用于本地 OCR。
- Poppler，可选，用于 PDF 页面渲染。
- Inno Setup 6，用于构建 installer。
- `OPENAI_API_KEY`，可选，用于云端辅助规则解析。

## 发布前验证命令

发布前应在仓库根目录运行以下命令：

```powershell
.\.venv\Scripts\python -m pytest
.\scripts\build_portable.ps1
.\scripts\smoke_portable.ps1
.\scripts\build_installer.ps1
```

还应验证关键文档内容：

```powershell
rg -n "portable|installer|Microsoft Word|Tesseract|Poppler|格式审查|安全修复" README.md docs/release
```

发布产物检查：

```powershell
Test-Path .\dist\ThesisFormatter\ThesisFormatter.exe
Test-Path .\output\installer\ThesisFormatter-Setup.exe
Get-Item .\dist\ThesisFormatter\ThesisFormatter.exe | Select-Object FullName,Length,LastWriteTime
```

预期结果：

- 测试通过。
- portable 构建成功，`dist\ThesisFormatter\ThesisFormatter.exe` 存在且为当前构建。
- portable smoke 通过。
- installer 构建成功，`output\installer\ThesisFormatter-Setup.exe` 存在。
- README 和 `docs/release` 覆盖 portable、installer、Microsoft Word、Tesseract、Poppler、格式审查和安全修复说明。

# Thesis Formatter

Thesis Formatter 是一个 Windows 桌面工具，用于按学校或论文模板要求检查并辅助修复论文文档格式。它可以导入规则文本或文件，读取 DOC/DOCX/PDF/图片规则来源，生成格式审查报告，并在可判断安全的范围内输出修复后的 DOCX。

## 适用场景

- 将论文 DOC/DOCX 与格式规则进行对照，生成 `audit.json`、`audit.md`、`audit.html` 等报告。
- 根据 `patch_plan.json` 应用安全修复，生成新的 DOCX 和变更记录。
- 保留原始文档不变，所有处理都写入工作副本或指定输出文件。

## 直接运行 portable 版

适合不想安装的用户。

```powershell
cd dist\ThesisFormatter
.\ThesisFormatter.exe
```

也可以把整个 `dist\ThesisFormatter` 文件夹复制到另一台 Windows 电脑后运行。不要只复制单个 exe，旁边的运行库文件需要一起保留。

## 使用 installer 安装

适合希望创建开始菜单快捷方式的用户。

```powershell
.\output\installer\ThesisFormatter-Setup.exe
```

安装完成后，从开始菜单或桌面快捷方式启动 Thesis Formatter。卸载时使用 Windows“应用和功能”或安装目录中的卸载程序。

## 外部依赖

- Microsoft Word：高保真 DOC/DOCX 处理、`.doc` 转换、Word COM 排版检查和 PDF 预览导出需要本机安装 Word。没有 Word 时，部分流程会降级或显示警告。
- Tesseract：可选，用于图片规则或扫描版 PDF 的本地 OCR。需要让 `tesseract.exe` 位于 `PATH`。
- Poppler：可选，用于将扫描版 PDF 页面转换为图片，再交给 OCR 读取。需要让 Poppler 的 `bin` 目录位于 `PATH`。
- `OPENAI_API_KEY`：可选，用于云端辅助解析复杂规则；未配置时仍可使用离线解析。

## 格式审查与安全修复

格式审查会读取论文文档和规则，输出差异报告与 `patch_plan.json`。报告会区分通过项、失败项、需要人工确认的项目，以及 Microsoft Word、Tesseract、Poppler 等依赖缺失导致的降级。

安全修复只应用明确可自动处理的规则，例如部分段落样式、字体、间距或标题格式。源 DOCX 不会被覆盖；输出文件必须与源文件不同，且已有输出 DOCX 或 `.changes.*` 变更记录不会被静默覆盖。无法可靠判断的项目会保留为人工复核项。

## 开发启动

```powershell
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -e .[dev]
python -m thesis_formatter.main
```

## 项目结构

- `src/thesis_formatter/` 应用代码
- `scripts/` 构建、格式审查和安全修复脚本
- `tests/` 自动化测试
- `docs/release/` 用户安装说明、发布说明和验证记录

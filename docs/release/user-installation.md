# 用户安装与首次运行

本文面向只需要使用 Thesis Formatter 的 Windows 用户。

## 方式一：portable 版

1. 获取完整文件夹 `dist\ThesisFormatter`。
2. 将整个文件夹复制到本机任意位置，例如桌面或 `D:\Apps\ThesisFormatter`。
3. 打开文件夹并运行：

```powershell
.\ThesisFormatter.exe
```

不要只复制 `ThesisFormatter.exe`，同目录下的依赖文件也必须保留。

## 方式二：installer 安装

1. 获取安装程序：

```text
output\installer\ThesisFormatter-Setup.exe
```

2. 双击运行安装程序，按向导完成安装。
3. 从开始菜单、桌面快捷方式或安装目录启动 Thesis Formatter。
4. 如需卸载，使用 Windows“应用和功能”。

## 首次运行检查

1. 启动 Thesis Formatter。
2. 在环境或依赖提示中确认 Microsoft Word 状态。
3. 导入学校格式规则，可使用粘贴文本、TXT、Markdown、DOCX、PDF 或图片。
4. 选择待处理 DOCX。
5. 指定输出目录，确保输出 DOCX 路径不同于源 DOCX。
6. 运行“格式审查”，查看 `audit.md` 或 `audit.html`。
7. 如生成 `patch_plan.json`，可运行“安全修复”并检查 `.changes.md`。
8. 打开修复后的 DOCX，用 Microsoft Word 复核需要人工确认的项目。

## 依赖说明

- Microsoft Word：推荐安装。高保真 DOC/DOCX 处理、`.doc` 转换和部分预览导出依赖 Word COM。
- Tesseract：可选。图片规则和扫描版 PDF OCR 需要它。
- Poppler：可选。扫描版 PDF 转图片再 OCR 时需要它。

缺少可选依赖时，程序应显示警告并降级处理，而不是直接崩溃。

## 使用建议

- 每次处理前保留原始论文备份。
- 优先阅读格式审查报告，再决定是否应用安全修复。
- 安全修复只处理明确可自动修复的项目；表格、页眉页脚、复杂分页等仍建议人工复核。

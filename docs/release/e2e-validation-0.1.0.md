# Thesis Formatter 0.1.0 端到端验证

验证日期：2026-05-27

验证环境：

- Windows 10 10.0.19045
- Python 3.12.6
- PyInstaller 6.19.0
- Inno Setup 6.7.1
- 分支：`codex/delivery-exe`

## 发布产物

- 便携版：`dist\ThesisFormatter\ThesisFormatter.exe`
- 安装包：`output\installer\ThesisFormatter-Setup.exe`
- 便携版构建时间：`2026-05-27 11:40:12`
- 安装包构建时间：`2026-05-27 11:41:17`
- 安装包大小：`53546597` bytes

## 自动化验证

运行命令：

```powershell
.\.venv\Scripts\python -m pytest
.\scripts\build_portable.ps1
.\scripts\smoke_portable.ps1
.\scripts\build_installer.ps1
```

结果：

- 测试：`119 passed, 2 skipped, 5 warnings`
- 覆盖保护修复后复测：`122 passed, 2 skipped, 5 warnings`
- 便携版构建：成功
- 便携版启动 smoke：成功，脚本只关闭自己启动的 PID
- 安装包构建：成功

## 真实文档验证

输入文档：

```text
output\doc\acceptance-final.docx
```

输出目录：

```text
output\release-validation\0.1.0-final
```

运行命令：

```powershell
.\.venv\Scripts\python .\scripts\audit_format_pipeline.py --paper .\output\doc\acceptance-final.docx --out .\output\release-validation\0.1.0-final\audit-before
.\.venv\Scripts\python .\scripts\apply_format_patches.py --paper .\output\doc\acceptance-final.docx --patch-plan .\output\release-validation\0.1.0-final\audit-before\patch_plan.json --out .\output\release-validation\0.1.0-final\acceptance-final.safe-fixed.docx
.\.venv\Scripts\python .\scripts\audit_format_pipeline.py --paper .\output\release-validation\0.1.0-final\acceptance-final.safe-fixed.docx --out .\output\release-validation\0.1.0-final\audit-after
```

修复前审查：

- total：`2556`
- passed：`1052`
- failed：`588`
- needs_review：`916`

安全修复：

- requested：`588`
- applied：`588`
- skipped：`0`

修复后审查：

- total：`2556`
- passed：`1497`
- failed：`143`
- needs_review：`916`

结论：

- 自动安全修复成功应用到新 DOCX，源文档未覆盖。
- 已增加并验证输出保护：已有输出 DOCX 或 `.changes.*` sidecar 会被拒绝，不会被静默覆盖。
- failed 项从 `588` 降至 `143`，减少 `445` 项。
- needs_review 项保持 `916`，需要人工确认的复杂项目没有被自动改写。

## 输出文件

- `output\release-validation\0.1.0-final\audit-before\format_audit.json`
- `output\release-validation\0.1.0-final\audit-before\format_audit.md`
- `output\release-validation\0.1.0-final\audit-before\format_audit.html`
- `output\release-validation\0.1.0-final\audit-before\patch_plan.json`
- `output\release-validation\0.1.0-final\acceptance-final.safe-fixed.docx`
- `output\release-validation\0.1.0-final\acceptance-final.safe-fixed.changes.json`
- `output\release-validation\0.1.0-final\acceptance-final.safe-fixed.changes.md`
- `output\release-validation\0.1.0-final\audit-after\format_audit.json`
- `output\release-validation\0.1.0-final\audit-after\format_audit.md`
- `output\release-validation\0.1.0-final\audit-after\format_audit.html`

## 剩余人工项

- 需要人工复核的 `916` 项未被自动修复，这是预期行为。
- 发布前如要做正式对外分发，建议在另一台干净 Windows 机器上复跑 `docs\release\smoke-test-checklist.md`。

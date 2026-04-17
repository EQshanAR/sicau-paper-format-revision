# PyInstaller Step 1 Design

**Date:** 2026-04-10

## Goal

为 `Thesis Formatter` 建立一个正式的 `PyInstaller` 打包入口，产出适合后续安装器集成的 `onedir` 目录，并保证首轮范围仅覆盖：

- GUI 主程序可启动
- `Word COM` 主链路可导入并运行
- `PySide6` 运行时插件随包带出
- OCR 外部依赖不内置，只在运行时由现有环境检查提示

## Scope

### In scope

- 新增正式打包文件 `ThesisFormatter.spec`
- 将现有 [build_portable.ps1](E:/codex/geshixiugai/thesis_formatter/scripts/build_portable.ps1) 改为调用 `.spec`
- 为打包配置增加自动化回归测试
- 在本机执行一次真实构建，验证 `exe` 至少可以启动并生成 `dist/ThesisFormatter`

### Out of scope

- `Inno Setup` 安装器
- `Tesseract` / `Poppler` 二进制随包分发
- 代码签名
- 彻底解决所有运行时业务逻辑问题

## Constraints

- 当前项目的高保真格式化依赖 `Microsoft Word`，因此分发边界必须保持为“目标机已安装 Word”
- 项目没有成熟 git 历史，不能依赖 release branch / tag 流程来管理分发
- 当前仓库只有一个开发机自用级脚本，不能直接视为分发链路

## Recommended approach

采用 `PyInstaller onedir`：

- 主构建入口是仓库根目录的 `ThesisFormatter.spec`
- `pathex` 指向 `src`
- 通过 `hiddenimports` 明确打包 `pythoncom`、`pywintypes`、`win32timezone` 以及 `win32com` 子模块
- 让 `build_portable.ps1` 只负责创建环境、安装依赖、调用 `.spec`

这样做的好处：

- 比 `onefile` 更稳定，适合 `PySide6 + pywin32`
- 为第二步运行时依赖检查和第三步 `Inno Setup` 留出标准产物目录
- 构建行为从命令行参数迁移到可审查的规范文件，更容易维护

## Deliverables

- `ThesisFormatter.spec`
- 更新后的 `scripts/build_portable.ps1`
- 打包回归测试
- 首轮构建验证记录

## Acceptance criteria

- `pytest` 中存在打包配置回归测试，并全部通过
- 执行打包脚本后生成 `dist/ThesisFormatter/ThesisFormatter.exe`
- `exe` 在当前机器可启动
- 应用主窗口可显示，不因缺少打包依赖而立即崩溃

## Risks

- `pywin32` 在打包环境下可能仍有隐藏模块缺失，需要基于真实构建结果补充
- `PySide6` 插件收集若不完整，应用会在启动时崩溃
- 现有业务逻辑若在启动阶段触发 Word/OCR 依赖，也可能影响首轮 smoke test

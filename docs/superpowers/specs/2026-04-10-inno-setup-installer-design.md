# Inno Setup Installer Design

**Date:** 2026-04-10

## Goal

为 `Thesis Formatter` 建立首个可分发安装器，覆盖：

- 安装主程序目录
- 创建开始菜单快捷方式
- 可选桌面快捷方式
- 卸载入口
- 随安装包带出 `README.md`

## Scope

### In scope

- 新增 `Inno Setup` 脚本
- 新增安装器构建脚本
- 新增安装器资源回归测试
- 安装器默认基于现有 `dist/ThesisFormatter` 产物打包

### Out of scope

- 自动安装 `Microsoft Word`
- 自动安装 `Tesseract` / `Poppler`
- 代码签名
- 自定义图标和版本资源细化

## Design

### Packaging flow

1. 先运行 [build_portable.ps1](E:/codex/geshixiugai/thesis_formatter/scripts/build_portable.ps1) 生成 `dist/ThesisFormatter`
2. 再运行新的安装器构建脚本
3. 安装器脚本从 `dist/ThesisFormatter` 递归收集主程序及其 `_internal`

### Installer layout

- 安装根目录：`{autopf}\Thesis Formatter`
- 开始菜单组：`Thesis Formatter`
- 快捷方式：
  - `Thesis Formatter`
  - `README`
  - `Uninstall Thesis Formatter`
- 桌面快捷方式：
  - 作为可选任务 `desktopicon`

### Runtime expectation

安装器不负责安装 Word/OCR 依赖；用户安装完成后，应用启动时由第二步已实现的依赖检查负责提示缺失项并给出安装链接。

## Acceptance criteria

- 仓库内存在 `Inno Setup` 脚本
- 仓库内存在安装器构建脚本
- 回归测试验证安装器脚本包含主程序、README 和快捷方式定义
- 若本机安装了 `Inno Setup 6`，可生成一个 `.exe` 安装包

## Risks

- 当前机器未安装 `Inno Setup`，因此真实编译需要额外安装该工具
- 安装器会基于现有 `dist` 打包，所以 `PyInstaller` 产物必须先构建成功

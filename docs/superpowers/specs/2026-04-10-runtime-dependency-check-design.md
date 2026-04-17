# Runtime Dependency Check Design

**Date:** 2026-04-10

## Goal

将运行时依赖检查从“只展示状态”升级为“可阻断 + 可直接打开安装入口”的分发级体验，覆盖：

- Microsoft Word
- Tesseract OCR
- Poppler

## Scope

### In scope

- 为依赖状态增加安装入口元数据
- 在主界面和处理向导中渲染安装链接
- 预检阶段按需阻断缺失依赖
- 当阻断发生时，允许用户直接打开安装说明或下载页

### Out of scope

- 自动下载安装依赖
- 将 OCR 依赖打进安装包
- 非 Windows 平台适配

## Design

### 1. Dependency metadata

扩展 `DependencyStatus`，新增：

- `install_url`
- `install_label`

环境检查服务负责填充这些字段，不把链接硬编码在 UI 里。

### 2. Shared HTML rendering

新增一个纯 Python 的环境展示工具模块，统一输出依赖 HTML：

- 显示 Ready / Missing
- 当存在安装入口时，附上 “Install / Guide” 链接

主窗口与处理向导都复用这份渲染逻辑，避免两处模板漂移。

### 3. Blocking rules

预检阻断策略改为：

- 缺 `Word COM`：
  - `.doc` 输入直接阻断
  - 若当前后端为 `python-docx`，允许应用继续打开，但在预检中明确告知高保真格式化需要 Word
- 缺 `Tesseract`：
  - 当规则来源是图片，且尚未成功提取规则文本时阻断
- 缺 `Poppler`：
  - 当规则来源是 PDF，且尚未成功提取规则文本时阻断

### 4. Install actions in UI

执行页在预检失败时：

- 弹出阻断对话框
- 对每个缺失依赖提供一个“打开安装页”按钮

主窗口和规则页则直接通过 HTML 链接展示安装入口。

## Acceptance criteria

- 主窗口环境状态可显示依赖安装链接
- 向导环境状态可显示依赖安装链接
- 图片规则缺 OCR 时预检阻断
- PDF 规则缺 Poppler 时预检阻断
- 阻断弹窗可打开缺失依赖的安装页

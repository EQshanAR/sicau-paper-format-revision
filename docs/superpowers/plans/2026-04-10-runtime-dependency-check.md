# Runtime Dependency Check Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 为桌面应用增加分发级运行时依赖检查，让缺失依赖既能阻断必要流程，也能直接打开安装说明页面。

**Architecture:** 用 `EnvironmentService` 提供依赖安装元数据，用一个共享展示模块统一渲染 HTML，再由 `PreflightService` 决定阻断规则，最后在 UI 中提供安装入口和阻断弹窗。

**Tech Stack:** Python 3.12, PySide6, pytest, PowerShell

---

### Task 1: Add failing tests for dependency guidance

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/tests/test_preflight_service.py`
- Create: `E:/codex/geshixiugai/thesis_formatter/tests/test_environment_presenter.py`

- [ ] **Step 1: Add preflight blocking tests**
- [ ] **Step 2: Add HTML rendering tests for install links**
- [ ] **Step 3: Run tests and watch them fail**

### Task 2: Add dependency install metadata

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/environment_service.py`

- [ ] **Step 1: Extend `DependencyStatus`**
- [ ] **Step 2: Add install URLs and labels for Word, Tesseract, Poppler**
- [ ] **Step 3: Keep OCR language status without install link**

### Task 3: Add shared environment presenter

**Files:**
- Create: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/ui/environment_presenter.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/ui/main_window.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/ui/process_wizard.py`

- [ ] **Step 1: Add pure renderer returning HTML**
- [ ] **Step 2: Replace duplicate inline environment HTML builders**
- [ ] **Step 3: Ensure links open externally**

### Task 4: Add blocking logic and install actions

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/preflight_service.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/ui/process_wizard.py`

- [ ] **Step 1: Block missing Tesseract for image rule files when no rules were extracted**
- [ ] **Step 2: Block missing Poppler for PDF rule files when no rules were extracted**
- [ ] **Step 3: Add dialog action to open install URLs for blocking dependencies**

### Task 5: Verify end-to-end

**Files:**
- Reuse files above

- [ ] **Step 1: Run targeted tests**
- [ ] **Step 2: Run full pytest suite**
- [ ] **Step 3: Smoke test app startup if needed**

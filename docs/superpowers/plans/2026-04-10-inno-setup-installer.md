# Inno Setup Installer Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 为项目新增 `Inno Setup` 安装器脚本和构建入口，并让其与现有 `PyInstaller` 产物衔接。

**Architecture:** 使用 `dist/ThesisFormatter` 作为安装源目录，新增 `installer/ThesisFormatter.iss` 作为正式安装器定义，`scripts/build_installer.ps1` 负责检查 `dist` 与 `ISCC.exe`，然后编译安装包。

**Tech Stack:** Inno Setup 6, PowerShell, pytest

---

### Task 1: Add failing installer asset tests

**Files:**
- Create: `E:/codex/geshixiugai/thesis_formatter/tests/test_installer_assets.py`

- [ ] **Step 1: Write failing tests for `.iss` existence**
- [ ] **Step 2: Write failing tests for build script existence**
- [ ] **Step 3: Write failing tests for shortcuts and README coverage**
- [ ] **Step 4: Run tests and watch them fail**

### Task 2: Add Inno Setup script

**Files:**
- Create: `E:/codex/geshixiugai/thesis_formatter/installer/ThesisFormatter.iss`

- [ ] **Step 1: Define setup metadata**
- [ ] **Step 2: Include `dist/ThesisFormatter/*` recursively**
- [ ] **Step 3: Add README shortcut and desktop icon task**

### Task 3: Add installer build script

**Files:**
- Create: `E:/codex/geshixiugai/thesis_formatter/scripts/build_installer.ps1`

- [ ] **Step 1: Check `dist/ThesisFormatter` exists**
- [ ] **Step 2: Check for `ISCC.exe` in standard install paths**
- [ ] **Step 3: Call `ISCC.exe` against `installer/ThesisFormatter.iss`**
- [ ] **Step 4: Emit clear error message if `Inno Setup` is not installed**

### Task 4: Verify tests and, if possible, compile

**Files:**
- Reuse files above

- [ ] **Step 1: Run targeted tests**
- [ ] **Step 2: Run full pytest suite**
- [ ] **Step 3: Compile installer if `Inno Setup` is available**

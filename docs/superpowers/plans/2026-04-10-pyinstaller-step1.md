# PyInstaller Step 1 Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** 为项目建立正式的 `PyInstaller` 打包入口，并验证当前机器上可以稳定产出可启动的 `onedir` 目录。

**Architecture:** 采用仓库根目录 `.spec` 作为唯一打包规范入口，`build_portable.ps1` 只负责虚拟环境和构建命令。通过测试先锁定“必须存在 spec 且脚本必须引用 spec”这两个行为，再补真实构建验证。

**Tech Stack:** Python 3.11, PyInstaller, PySide6, pywin32, pytest, PowerShell

---

### Task 1: Add packaging regression test

**Files:**
- Create: `E:/codex/geshixiugai/thesis_formatter/tests/test_packaging_assets.py`

- [ ] **Step 1: Write the failing test**

```python
from pathlib import Path


def test_pyinstaller_spec_exists() -> None:
    assert (Path(__file__).resolve().parents[1] / "ThesisFormatter.spec").exists()


def test_build_script_uses_spec() -> None:
    script = (Path(__file__).resolve().parents[1] / "scripts" / "build_portable.ps1").read_text(encoding="utf-8")
    assert "ThesisFormatter.spec" in script
    assert "python -m PyInstaller" in script
```

- [ ] **Step 2: Run test to verify it fails**

Run: `pytest tests/test_packaging_assets.py -q`
Expected: FAIL because `ThesisFormatter.spec` does not yet exist and script does not yet reference it.

### Task 2: Add formal PyInstaller spec

**Files:**
- Create: `E:/codex/geshixiugai/thesis_formatter/ThesisFormatter.spec`

- [ ] **Step 1: Write minimal spec**

Requirements:
- `onedir`
- name is `ThesisFormatter`
- entry point is `src/thesis_formatter/main.py`
- `pathex=["src"]`
- include `README.md`
- explicitly include Word COM related hidden imports

- [ ] **Step 2: Keep scope narrow**

Do not bundle OCR executables or installer assets in this task.

### Task 3: Update build script

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/scripts/build_portable.ps1`

- [ ] **Step 1: Switch script to spec-based build**

Requirements:
- create `.venv` if missing
- activate it
- install project editable mode
- install `pyinstaller`
- run `python -m PyInstaller --noconfirm --clean ThesisFormatter.spec`

- [ ] **Step 2: Print stable output path**

Expected message should point to `dist/ThesisFormatter`

### Task 4: Verify tests and build

**Files:**
- Reuse created/modified files above

- [ ] **Step 1: Run regression test**

Run: `pytest tests/test_packaging_assets.py -q`
Expected: PASS

- [ ] **Step 2: Run broader test subset if needed**

Run: `pytest -q`
Expected: packaging changes should not break existing tests

- [ ] **Step 3: Run build**

Run: `powershell -ExecutionPolicy Bypass -File scripts/build_portable.ps1`
Expected: `dist/ThesisFormatter/ThesisFormatter.exe` is created

- [ ] **Step 4: Smoke check build artifact**

Run the generated `exe` and verify the main window opens without immediate startup failure.

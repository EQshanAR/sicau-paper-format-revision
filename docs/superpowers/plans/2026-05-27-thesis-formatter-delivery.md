# Thesis Formatter Delivery Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Ship Thesis Formatter as a distributable Windows desktop application that another user can install or unzip, launch, run the main thesis-format workflow, and understand missing external dependencies.

**Architecture:** Keep the existing PySide6 desktop app as the primary product surface. Integrate the new read-only format audit and safe patch application services into the GUI, then harden packaging, installer creation, release verification, and git hygiene around that surface. Treat Microsoft Word, Tesseract, and Poppler as external dependencies that are detected and explained rather than silently bundled.

**Tech Stack:** Python 3.12, PySide6, python-docx, pywin32/Word COM, PyInstaller, Inno Setup 6, pytest, Windows PowerShell, Git.

---

## Controller Rules

- The controller agent owns progress tracking, task ordering, final integration, and release readiness.
- Implementation subagents must receive one bounded task at a time with explicit file ownership.
- Subagents are not alone in the codebase. They must not revert unrelated edits, and must work with existing uncommitted changes.
- Parallel implementation is allowed only for disjoint write sets. GUI integration and packaging spec changes must be sequenced.
- Every task ends with a verification command and an objective pass/fail criterion.
- No task is considered complete until tests pass and the controller reviews the changed files.

## Current Baseline

- Project root: `E:\codex\geshixiugai\thesis_formatter`
- Existing GUI entry: `src/thesis_formatter/main.py`
- Existing packaging files:
  - `ThesisFormatter.spec`
  - `scripts/build_portable.ps1`
  - `scripts/build_installer.ps1`
  - `installer/ThesisFormatter.iss`
- Existing old build: `dist\ThesisFormatter\ThesisFormatter.exe`, modified `2026-04-10`
- Current test baseline after audit/patch work: `103 passed, 2 skipped, 5 warnings`
- Current gap: new audit and safe patch services exist as scripts/services, but are not yet exposed in the GUI.
- Current GitHub gap: local git works; GitHub CLI `gh` is not installed in the current shell.

---

## Phase 0: Git Safety and Release Branch

**Owner:** Controller agent

**Files:**
- No code changes required.

- [ ] **Step 0.1: Inspect current branch and uncommitted work**

Run:

```powershell
git status --short --branch
```

Expected:

```text
## master
?? docs/superpowers/plans/...
?? scripts/apply_format_patches.py
?? scripts/audit_format_pipeline.py
?? src/thesis_formatter/services/format_...
?? tests/test_format_...
```

- [ ] **Step 0.2: Create an isolated delivery branch**

Run:

```powershell
git switch -c codex/delivery-exe
```

Expected: current branch becomes `codex/delivery-exe`.

- [ ] **Step 0.3: Commit the already validated audit/patch baseline**

Run:

```powershell
git add docs/superpowers/plans scripts src/thesis_formatter/services tests
git commit -m "feat: add format audit and safe patch pipeline"
```

Expected: commit succeeds and `git status --short` is clean or contains only known generated outputs.

- [ ] **Step 0.4: Run baseline tests after branch creation**

Run:

```powershell
.\.venv\Scripts\python -m pytest
```

Expected: `103 passed, 2 skipped`; warnings may remain if they match the known duplicate DOCX zip warnings.

---

## Phase 1: GUI Integration for Audit and Safe Patch

**Subagent:** `worker-gui-audit`

**Purpose:** Make the new audit/patch workflow usable from the desktop app, not only from scripts.

**Files:**
- Modify: `src/thesis_formatter/ui/main_window.py`
- Modify: `src/thesis_formatter/ui/process_wizard.py`
- Create or modify focused UI helper if needed: `src/thesis_formatter/ui/format_audit_panel.py`
- Test: `tests/test_gui_format_audit_workflow.py` or targeted service-level tests if GUI testing is not practical in headless pytest.

- [ ] **Step 1.1: Add a GUI entry for format audit**

Implementation requirement:

- Add a visible page or wizard step named `格式审查 / Format Audit`.
- Inputs:
  - original DOCX path
  - rule/template source already parsed into `FormattingSpec`
  - output audit directory
- Actions:
  - run snapshot
  - run diff
  - write `audit.json`, `audit.md`, `audit.html`, `patch_plan.json`

Verification:

```powershell
.\.venv\Scripts\python -m pytest tests/test_audit_format_pipeline_script.py tests/test_format_diff_service.py tests/test_format_patch_plan_service.py
```

Expected: all selected tests pass.

- [ ] **Step 1.2: Add a GUI action for safe patch application**

Implementation requirement:

- Add a button named `应用安全修复 / Apply Safe Fixes`.
- It must require:
  - existing source DOCX
  - existing `patch_plan.json`
  - output DOCX path different from source path
- It must write:
  - patched DOCX
  - `.changes.json`
  - `.changes.md`
- It must display applied/skipped counts and backend name.

Verification:

```powershell
.\.venv\Scripts\python -m pytest tests/test_apply_format_patches_script.py tests/test_format_patch_apply_service.py
```

Expected: all selected tests pass.

- [ ] **Step 1.3: Add a user-facing warning boundary**

Implementation requirement:

- The UI must clearly distinguish:
  - automatically applied safe fixes
  - items requiring manual review
  - external dependency problems
- It must never overwrite the source DOCX.

Verification:

```powershell
.\.venv\Scripts\python -m pytest tests/test_format_patch_apply_service.py
```

Expected: source overwrite prevention test passes.

- [ ] **Step 1.4: Run full tests**

Run:

```powershell
.\.venv\Scripts\python -m pytest
```

Expected: full suite passes.

---

## Phase 2: Packaging Spec Hardening

**Subagent:** `worker-packaging`

**Purpose:** Ensure PyInstaller collects the current app, new services, hidden imports, metadata, README, and any required runtime assets.

**Files:**
- Modify: `ThesisFormatter.spec`
- Modify: `scripts/build_portable.ps1`
- Modify: `pyproject.toml` if entry points or package metadata need adjustment
- Test: `tests/test_packaging_config.py`

- [ ] **Step 2.1: Add packaging config tests**

Create `tests/test_packaging_config.py` with checks that:

- `ThesisFormatter.spec` uses `src/thesis_formatter/main.py`
- hidden imports include `win32com`, `win32com.client`, `pythoncom`, `pywintypes`
- `README.md` is included as data
- build script invokes `PyInstaller --clean` against the spec

Run:

```powershell
.\.venv\Scripts\python -m pytest tests/test_packaging_config.py
```

Expected: tests pass.

- [ ] **Step 2.2: Rebuild portable distribution**

Run:

```powershell
.\scripts\build_portable.ps1
```

Expected:

```text
Portable build is available under dist\ThesisFormatter
```

And this file exists:

```text
dist\ThesisFormatter\ThesisFormatter.exe
```

- [ ] **Step 2.3: Verify the exe is newly built**

Run:

```powershell
Get-Item .\dist\ThesisFormatter\ThesisFormatter.exe | Select-Object FullName,Length,LastWriteTime
```

Expected: `LastWriteTime` is the current build date, not `2026-04-10`.

---

## Phase 3: Portable EXE Smoke Test

**Subagent:** `worker-portable-smoke`

**Purpose:** Confirm the newly built portable app launches and supports the core workflow on this machine.

**Files:**
- Create: `scripts/smoke_portable.ps1`
- Create: `docs/release/smoke-test-checklist.md`

- [ ] **Step 3.1: Add launch smoke script**

Create `scripts/smoke_portable.ps1` that:

- checks `dist\ThesisFormatter\ThesisFormatter.exe` exists
- launches it
- waits briefly
- confirms a process named `ThesisFormatter` exists
- stops only the process it started

Run:

```powershell
.\scripts\smoke_portable.ps1
```

Expected: script exits with code 0 and reports launch success.

- [ ] **Step 3.2: Manual GUI smoke checklist**

Create `docs/release/smoke-test-checklist.md` with these required checks:

- app launches from `dist\ThesisFormatter\ThesisFormatter.exe`
- environment page reports Word COM status
- rules can be imported from text or file
- a DOCX can be selected
- output DOCX path cannot equal source DOCX path
- audit report files are generated
- safe patch output DOCX is generated
- changes report opens
- missing Tesseract or Poppler is shown as warning, not a crash

Verification: controller manually performs the checklist and records pass/fail in `docs/release/smoke-test-results.md`.

---

## Phase 4: Installer Build Readiness

**Subagent:** `worker-installer`

**Purpose:** Produce a Windows installer after Inno Setup is available.

**Files:**
- Modify: `installer/ThesisFormatter.iss`
- Modify: `scripts/build_installer.ps1`
- Create: `tests/test_installer_config.py`

- [ ] **Step 4.1: Add installer config tests**

Create `tests/test_installer_config.py` with checks that:

- `installer/ThesisFormatter.iss` points to `..\dist\ThesisFormatter\*`
- installer output directory is `..\output\installer`
- app version matches `pyproject.toml` version
- installer creates Start Menu shortcut
- installer creates optional desktop shortcut

Run:

```powershell
.\.venv\Scripts\python -m pytest tests/test_installer_config.py
```

Expected: tests pass.

- [ ] **Step 4.2: Install Inno Setup 6 if missing**

Manual prerequisite:

- Install Inno Setup 6 from the official installer or through a trusted Windows package manager.

Verification:

```powershell
Test-Path 'C:\Program Files (x86)\Inno Setup 6\ISCC.exe'
Test-Path 'C:\Program Files\Inno Setup 6\ISCC.exe'
```

Expected: one command returns `True`.

- [ ] **Step 4.3: Build installer**

Run:

```powershell
.\scripts\build_installer.ps1
```

Expected:

```text
Installer build is available under output\installer
```

And this file exists:

```text
output\installer\ThesisFormatter-Setup.exe
```

---

## Phase 5: Dependency and First-Run Documentation

**Subagent:** `worker-docs-release`

**Purpose:** Make the app understandable to another user who does not know the development environment.

**Files:**
- Modify: `README.md`
- Create: `docs/release/user-installation.md`
- Create: `docs/release/release-notes-0.1.0.md`

- [ ] **Step 5.1: Document supported installation modes**

`README.md` must describe:

- portable zip usage from `dist\ThesisFormatter`
- installer usage from `output\installer\ThesisFormatter-Setup.exe`
- Windows requirement
- Microsoft Word requirement for high-fidelity DOC/DOCX processing
- Tesseract/Poppler optional role for OCR/scanned PDF rules

Verification:

```powershell
rg -n "portable|installer|Microsoft Word|Tesseract|Poppler|格式审查|安全修复" README.md docs/release
```

Expected: all keywords are documented.

- [ ] **Step 5.2: Create release notes**

`docs/release/release-notes-0.1.0.md` must include:

- core workflow summary
- known limitations
- external dependencies
- exact verification commands run
- test result summary

Verification:

```powershell
Test-Path .\docs\release\release-notes-0.1.0.md
```

Expected: returns `True`.

---

## Phase 6: End-to-End Real Document Validation

**Subagent:** `worker-e2e-validation`

**Purpose:** Prove the distributable build works on representative thesis documents, not only unit tests.

**Files:**
- Create: `docs/release/e2e-validation-0.1.0.md`

- [ ] **Step 6.1: Run full test suite**

Run:

```powershell
.\.venv\Scripts\python -m pytest
```

Expected: full suite passes.

- [ ] **Step 6.2: Run script-based audit and patch on the real sample document**

Run the same real-document audit/patch commands used during development, writing fresh outputs under:

```text
output\release-validation\0.1.0
```

Expected:

- audit before patch exists
- patch plan exists
- patched DOCX exists
- changes report exists
- audit after patch exists
- after-patch failed count is lower than before-patch failed count

- [ ] **Step 6.3: Run packaged app manually on a real sample**

Use:

```text
dist\ThesisFormatter\ThesisFormatter.exe
```

Expected:

- GUI launches
- real DOCX can be processed
- audit report opens
- patched output opens in Word
- no crash during normal workflow

- [ ] **Step 6.4: Record validation evidence**

Write `docs/release/e2e-validation-0.1.0.md` with:

- date
- machine/environment
- commands run
- input document path or anonymized description
- output files
- before/after failed counts
- known manual-review count
- pass/fail conclusion

---

## Phase 7: GitHub and Release Management

**Owner:** Controller agent

**Files:**
- No code changes required unless adding CI later.

- [ ] **Step 7.1: Decide whether GitHub remote is needed**

Local git is enough for:

- branch management
- commit history
- rollback points
- local tags

GitHub login is needed for:

- pushing to a remote repository
- creating pull requests
- using GitHub Issues/Releases
- sharing installer artifacts through GitHub Releases
- using GitHub Actions CI

Verification:

```powershell
git remote -v
```

Expected: if no remote exists, local git can still continue; GitHub release features require adding one.

- [ ] **Step 7.2: Install or enable GitHub CLI if GitHub workflow is desired**

Run:

```powershell
gh auth status
```

Expected: if `gh` is unavailable, install GitHub CLI or use browser-based Git credentials.

- [ ] **Step 7.3: Push branch and tag release if GitHub is configured**

Run only after GitHub login/remote setup:

```powershell
git push -u origin codex/delivery-exe
git tag v0.1.0
git push origin v0.1.0
```

Expected: branch and tag exist on GitHub.

---

## Phase 8: Final Release Gate

**Owner:** Controller agent plus reviewer subagent

- [ ] **Step 8.1: Final code review**

Dispatch reviewer subagent with scope:

- GUI audit/patch integration
- packaging and installer scripts
- release docs
- tests
- real-document validation evidence

Expected: no blocker-level findings.

- [ ] **Step 8.2: Final verification command set**

Run:

```powershell
.\.venv\Scripts\python -m pytest
.\scripts\build_portable.ps1
.\scripts\smoke_portable.ps1
.\scripts\build_installer.ps1
```

Expected:

- tests pass
- portable exe rebuilt
- portable smoke passes
- installer exe produced

- [ ] **Step 8.3: Release artifact checklist**

Required artifacts:

- `dist\ThesisFormatter\ThesisFormatter.exe`
- `output\installer\ThesisFormatter-Setup.exe`
- `README.md`
- `docs\release\user-installation.md`
- `docs\release\release-notes-0.1.0.md`
- `docs\release\e2e-validation-0.1.0.md`
- clean git status or only explicitly ignored generated outputs

Expected: all required artifacts exist and are current.


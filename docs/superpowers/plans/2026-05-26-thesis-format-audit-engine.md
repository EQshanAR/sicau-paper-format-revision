# Thesis Format Audit Engine Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:dispatching-parallel-agents for the explicitly parallel waves in this plan, then use superpowers:verification-before-completion before reporting completion. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Build a verifiable formatting pipeline that exports school rules, reads actual Word formatting, compares expected vs actual values, applies safe fixes, and reports before/after evidence for thesis documents.

**Architecture:** Keep the existing `FormattingSpec` and `WordCOMService` as the compatibility layer, but add focused services around it: rule export, format snapshot, diff, patch orchestration, and report rendering. The first implementation wave is split into disjoint files so subagents can work in parallel without editing the same modules.

**Tech Stack:** Python 3.11, PySide6, python-docx, pywin32 Word COM on Windows, pytest, standard-library JSON/CSV/Markdown generation.

---

## Current Project Facts

- Project root: `E:\codex\geshixiugai\thesis_formatter`
- Main package: `E:\codex\geshixiugai\thesis_formatter\src\thesis_formatter`
- Existing rule model: `src/thesis_formatter/models.py`
- Existing school defaults: `src/thesis_formatter/school_guideline_rules.py`
- Existing Word execution layer: `src/thesis_formatter/services/word_com_service.py`
- Existing lightweight audit layer: `src/thesis_formatter/services/output_audit_service.py`
- Existing report layer: `src/thesis_formatter/services/report_service.py`
- Existing tests: `E:\codex\geshixiugai\thesis_formatter\tests`
- Full test command:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest
```

If the virtualenv is unavailable, use:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
python -m pytest
```

## Parallelization Rule

Only the tasks in the same wave may run in parallel. Each wave has disjoint write ownership. The controller session is responsible for integration, conflicts, and full-suite verification.

- Wave 1: Agent A, Agent B, Agent E can run in parallel.
- Wave 2: Agent C starts only after Agent A and Agent B are merged.
- Wave 3: Agent D starts only after Agent C is merged.
- Wave 4: Agent F starts only after Agent D is merged.

## Shared Output Contract

All agents must return a final message with:

```text
STATUS: DONE | DONE_WITH_CONCERNS | BLOCKED
FILES_CHANGED:
- path
TESTS_RUN:
- command -> result
SUMMARY:
- concise implementation summary
RISKS:
- unresolved risk or "none"
```

---

## Task 0: Controller Baseline

**Owner:** Main designer/controller session

**Files:**
- Read only: `E:\codex\geshixiugai\thesis_formatter\pyproject.toml`
- Read only: `E:\codex\geshixiugai\thesis_formatter\README.md`
- Read only: `E:\codex\geshixiugai\thesis_formatter\tests`

- [ ] **Step 1: Confirm project root**

Run:

```powershell
Test-Path -LiteralPath 'E:\codex\geshixiugai\thesis_formatter'
```

Expected:

```text
True
```

- [ ] **Step 2: Confirm package and tests exist**

Run:

```powershell
Test-Path -LiteralPath 'E:\codex\geshixiugai\thesis_formatter\src\thesis_formatter'
Test-Path -LiteralPath 'E:\codex\geshixiugai\thesis_formatter\tests'
```

Expected:

```text
True
True
```

- [ ] **Step 3: Run baseline tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest
```

Expected:

```text
all collected tests pass
```

If this fails because optional Word COM or OCR dependencies are unavailable, capture the exact failing tests and continue only with tests unrelated to unavailable integrations.

---

## Task A: Rule Export Service

**Agent:** Agent A

**Purpose:** Convert the existing `FormattingSpec` into a stable, inspectable list of formatting rule items that can be exported as JSON and Markdown.

**Write ownership:**
- Create: `src/thesis_formatter/services/rule_export_service.py`
- Create: `tests/test_rule_export_service.py`
- Do not modify: `word_com_service.py`, `report_service.py`, UI files

**Interface to implement:**

```python
from thesis_formatter.models import FormattingSpec

class RuleExportService:
    def export_rule_items(self, spec: FormattingSpec) -> list[dict[str, object]]:
        ...

    def export_jsonable(self, spec: FormattingSpec) -> dict[str, object]:
        ...

    def render_markdown(self, spec: FormattingSpec) -> str:
        ...
```

Each exported rule item must contain:

```python
{
    "rule_id": "body.font_size_pt",
    "category": "body",
    "target": "body",
    "property": "font_size_pt",
    "expected": 12.0,
    "severity": "error",
    "source": "FormattingSpec",
}
```

- [ ] **Step 1: Write tests**

Create `tests/test_rule_export_service.py` with these tests:

```python
from thesis_formatter.models import FormattingSpec
from thesis_formatter.services.rule_export_service import RuleExportService


def test_rule_export_includes_core_school_rules():
    spec = FormattingSpec.empty()
    items = RuleExportService().export_rule_items(spec)
    ids = {item["rule_id"] for item in items}

    assert "page_setup.margins_cm.top" in ids
    assert "page_setup.margins_cm.left" in ids
    assert "title_styles.heading_1.font_size_pt" in ids
    assert "body_styles.body.font_size_pt" in ids
    assert "body_styles.abstract.line_spacing" in ids
    assert "references.hanging_indent_chars" in ids


def test_rule_export_jsonable_is_stable_and_traceable():
    spec = FormattingSpec.empty()
    payload = RuleExportService().export_jsonable(spec)

    assert payload["schema_version"] == "format-rules-v1"
    assert payload["source"] == "FormattingSpec"
    assert isinstance(payload["rules"], list)
    assert payload["rules"][0]["rule_id"]
    assert payload["rules"][0]["severity"] in {"error", "warning", "review"}


def test_rule_export_markdown_contains_expected_vs_source_columns():
    spec = FormattingSpec.empty()
    markdown = RuleExportService().render_markdown(spec)

    assert "| Rule ID | Target | Property | Expected | Severity |" in markdown
    assert "page_setup.margins_cm.top" in markdown
    assert "title_styles.heading_1.font_size_pt" in markdown
```

- [ ] **Step 2: Run tests and confirm failure**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest tests/test_rule_export_service.py -v
```

Expected: import failure because `rule_export_service.py` does not exist.

- [ ] **Step 3: Implement service**

Create `src/thesis_formatter/services/rule_export_service.py`. Use only `FormattingSpec.to_dict()` and deterministic traversal. Suggested implementation shape:

```python
from __future__ import annotations

from dataclasses import dataclass
from typing import Any

from thesis_formatter.models import FormattingSpec


@dataclass(frozen=True)
class RuleItem:
    rule_id: str
    category: str
    target: str
    property: str
    expected: Any
    severity: str
    source: str = "FormattingSpec"

    def to_dict(self) -> dict[str, object]:
        return {
            "rule_id": self.rule_id,
            "category": self.category,
            "target": self.target,
            "property": self.property,
            "expected": self.expected,
            "severity": self.severity,
            "source": self.source,
        }
```

The traversal must flatten nested dictionaries into rule ids such as `body_styles.body.font_size_pt`. Ignore empty dictionaries and non-scalar containers except nested dictionaries. For list values, export the whole list as the expected value.

- [ ] **Step 4: Run focused tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest tests/test_rule_export_service.py -v
```

Expected: all tests pass.

- [ ] **Step 5: Run related tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest tests/test_rule_parser.py tests/test_models.py tests/test_rule_export_service.py -v
```

Expected: all tests pass.

---

## Task B: Format Snapshot Service

**Agent:** Agent B

**Purpose:** Add a focused service that reads actual `.docx` paragraph properties through Word COM when available, and provides a python-docx/OOXML fallback for basic structure when COM is unavailable.

**Write ownership:**
- Create: `src/thesis_formatter/services/format_snapshot_service.py`
- Create: `tests/test_format_snapshot_service.py`
- Do not modify: `word_com_service.py`, `models.py`, `report_service.py`, UI files

**Interface to implement:**

```python
class FormatSnapshotService:
    def snapshot_docx(self, path: str | Path) -> dict[str, object]:
        ...
```

Snapshot payload:

```python
{
    "schema_version": "format-snapshot-v1",
    "source_path": "paper.docx",
    "backend": "word-com" | "ooxml",
    "paragraphs": [
        {
            "index": 1,
            "text": "摘要",
            "style_name": "标题 1",
            "font_name": "黑体",
            "font_size_pt": 16.0,
            "bold": True,
            "color": "000000",
            "alignment": "center",
            "first_line_chars": 0.0,
            "left_indent_pt": 0.0,
            "line_spacing": 20.0,
            "space_before_pt": 0.0,
            "space_after_pt": 18.0,
            "section_index": 2,
        }
    ],
    "sections": [],
    "warnings": [],
}
```

- [ ] **Step 1: Write fallback tests**

Create `tests/test_format_snapshot_service.py`:

```python
from pathlib import Path

from docx import Document

from thesis_formatter.services.format_snapshot_service import FormatSnapshotService


def test_ooxml_snapshot_reads_paragraph_text_and_style(tmp_path):
    path = Path(tmp_path) / "sample.docx"
    document = Document()
    document.add_paragraph("摘要", style="Heading 1")
    document.add_paragraph("关键词：菜籽油；热处理")
    document.save(path)

    snapshot = FormatSnapshotService(prefer_word_com=False).snapshot_docx(path)

    assert snapshot["schema_version"] == "format-snapshot-v1"
    assert snapshot["backend"] == "ooxml"
    assert snapshot["paragraphs"][0]["index"] == 1
    assert snapshot["paragraphs"][0]["text"] == "摘要"
    assert snapshot["paragraphs"][0]["style_name"]
    assert snapshot["warnings"] == []


def test_snapshot_marks_section_boundaries_from_ooxml(tmp_path):
    path = Path(tmp_path) / "sections.docx"
    document = Document()
    document.add_paragraph("目录")
    document.add_section()
    document.add_paragraph("摘要")
    document.save(path)

    snapshot = FormatSnapshotService(prefer_word_com=False).snapshot_docx(path)
    paragraphs = snapshot["paragraphs"]

    assert paragraphs[0]["section_index"] == 1
    assert paragraphs[-1]["section_index"] >= 1
```

- [ ] **Step 2: Run tests and confirm failure**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest tests/test_format_snapshot_service.py -v
```

Expected: import failure because `format_snapshot_service.py` does not exist.

- [ ] **Step 3: Implement fallback first**

Implement `FormatSnapshotService(prefer_word_com: bool = True)`. The first pass must work without Word COM by opening the package as OOXML and reading paragraph text, paragraph style id/name if available, section boundary markers, and warnings. Do not attempt to fully resolve inherited Word styles in the fallback.

- [ ] **Step 4: Add Word COM path without requiring it in CI**

If `pywin32` is available and `prefer_word_com=True`, use COM to collect paragraph properties. Protect COM imports and runtime errors by falling back to OOXML with a warning:

```python
"Word COM snapshot failed; fell back to OOXML: <error>"
```

- [ ] **Step 5: Run focused tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest tests/test_format_snapshot_service.py -v
```

Expected: all tests pass.

---

## Task E: Audit Report Data Contract

**Agent:** Agent E

**Purpose:** Prepare report rendering for future rule-vs-actual audit results without changing the current UI workflow.

**Write ownership:**
- Create: `src/thesis_formatter/services/format_audit_report_service.py`
- Create: `tests/test_format_audit_report_service.py`
- Do not modify: `report_service.py`, `process_wizard.py`, `main_window.py`

**Interface to implement:**

```python
class FormatAuditReportService:
    def render_markdown(self, audit: dict[str, object]) -> str:
        ...

    def render_html(self, audit: dict[str, object]) -> str:
        ...

    def render_csv_rows(self, audit: dict[str, object]) -> list[dict[str, object]]:
        ...
```

- [ ] **Step 1: Write tests**

Create `tests/test_format_audit_report_service.py`:

```python
from thesis_formatter.services.format_audit_report_service import FormatAuditReportService


def sample_audit():
    return {
        "schema_version": "format-audit-v1",
        "summary": {"total": 2, "passed": 1, "failed": 1, "needs_review": 0},
        "findings": [
            {
                "rule_id": "body_styles.body.font_size_pt",
                "target": "body",
                "property": "font_size_pt",
                "expected": 12.0,
                "actual": 10.5,
                "status": "fail",
                "severity": "error",
                "location": "paragraph 12",
                "evidence": "正文段落字号为 10.5pt",
            },
            {
                "rule_id": "page_setup.margins_cm.top",
                "target": "document",
                "property": "top_margin_cm",
                "expected": 2.5,
                "actual": 2.5,
                "status": "pass",
                "severity": "error",
                "location": "section 1",
                "evidence": "页边距匹配",
            },
        ],
    }


def test_render_markdown_contains_expected_actual_status():
    markdown = FormatAuditReportService().render_markdown(sample_audit())

    assert "| Rule ID | Location | Expected | Actual | Status | Severity | Evidence |" in markdown
    assert "body_styles.body.font_size_pt" in markdown
    assert "10.5" in markdown
    assert "fail" in markdown


def test_render_html_escapes_values_and_groups_summary():
    html = FormatAuditReportService().render_html(sample_audit())

    assert "<h1>Format Audit Report</h1>" in html
    assert "Failed: 1" in html
    assert "body_styles.body.font_size_pt" in html


def test_render_csv_rows_is_flat_and_exportable():
    rows = FormatAuditReportService().render_csv_rows(sample_audit())

    assert rows[0]["rule_id"] == "body_styles.body.font_size_pt"
    assert rows[0]["status"] == "fail"
    assert rows[0]["expected"] == "12.0"
```

- [ ] **Step 2: Run tests and confirm failure**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest tests/test_format_audit_report_service.py -v
```

Expected: import failure because `format_audit_report_service.py` does not exist.

- [ ] **Step 3: Implement renderer**

Use only standard library modules. Escape HTML with `html.escape`. Convert values to strings for CSV rows. Keep this service independent from the existing `ProcessReport` model.

- [ ] **Step 4: Run focused tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest tests/test_format_audit_report_service.py -v
```

Expected: all tests pass.

---

## Task C: Rule vs Snapshot Diff Service

**Agent:** Agent C

**Depends on:** Task A and Task B

**Purpose:** Compare exported rules against actual format snapshots and produce `format-audit-v1` findings.

**Write ownership:**
- Create: `src/thesis_formatter/services/format_diff_service.py`
- Create: `tests/test_format_diff_service.py`
- May read: `rule_export_service.py`, `format_snapshot_service.py`
- Do not modify: `word_com_service.py`, UI files

**Interface to implement:**

```python
class FormatDiffService:
    def diff(self, rules_payload: dict[str, object], snapshot: dict[str, object]) -> dict[str, object]:
        ...
```

- [ ] **Step 1: Write tests for pass/fail output**

Create `tests/test_format_diff_service.py`:

```python
from thesis_formatter.services.format_diff_service import FormatDiffService


def test_diff_reports_failed_body_font_size():
    rules = {
        "schema_version": "format-rules-v1",
        "rules": [
            {
                "rule_id": "body_styles.body.font_size_pt",
                "category": "body_styles",
                "target": "body",
                "property": "font_size_pt",
                "expected": 12.0,
                "severity": "error",
                "source": "FormattingSpec",
            }
        ],
    }
    snapshot = {
        "schema_version": "format-snapshot-v1",
        "paragraphs": [
            {
                "index": 3,
                "text": "这是正文。",
                "logical_role": "body",
                "font_size_pt": 10.5,
            }
        ],
    }

    audit = FormatDiffService().diff(rules, snapshot)

    assert audit["schema_version"] == "format-audit-v1"
    assert audit["summary"]["failed"] == 1
    finding = audit["findings"][0]
    assert finding["rule_id"] == "body_styles.body.font_size_pt"
    assert finding["expected"] == 12.0
    assert finding["actual"] == 10.5
    assert finding["status"] == "fail"
    assert finding["location"] == "paragraph 3"


def test_diff_marks_missing_actual_as_review():
    rules = {
        "schema_version": "format-rules-v1",
        "rules": [
            {
                "rule_id": "references.hanging_indent_chars",
                "category": "references",
                "target": "references",
                "property": "hanging_indent_chars",
                "expected": 2.0,
                "severity": "warning",
                "source": "FormattingSpec",
            }
        ],
    }
    snapshot = {"schema_version": "format-snapshot-v1", "paragraphs": []}

    audit = FormatDiffService().diff(rules, snapshot)

    assert audit["summary"]["needs_review"] == 1
    assert audit["findings"][0]["status"] == "review"
```

- [ ] **Step 2: Run tests and confirm failure**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest tests/test_format_diff_service.py -v
```

Expected: import failure because `format_diff_service.py` does not exist.

- [ ] **Step 3: Implement minimal logical matching**

Use `logical_role` when present. When it is absent, infer from text/style:

- text starts with `摘要` or `关键词`: `abstract`
- text starts with `Abstract` or `Keywords`: `english_abstract`
- style contains `标题 1`, `Heading 1`, or text matches Chinese chapter heading: `heading_1`
- text starts with `[1]` or contains reference-like numbering under references section: `references`
- otherwise: `body`

- [ ] **Step 4: Run focused tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest tests/test_format_diff_service.py tests/test_rule_export_service.py tests/test_format_snapshot_service.py -v
```

Expected: all tests pass.

---

## Task D: Safe Patch Orchestrator

**Agent:** Agent D

**Depends on:** Task C

**Purpose:** Provide a thin patch orchestration layer that classifies findings into auto-fixable, skipped, and manual-review items. Actual low-level Word changes should continue to use `WordCOMService` in later integration.

**Write ownership:**
- Create: `src/thesis_formatter/services/format_patch_plan_service.py`
- Create: `tests/test_format_patch_plan_service.py`
- Do not modify: `word_com_service.py` in this task

**Interface to implement:**

```python
class FormatPatchPlanService:
    def build_patch_plan(self, audit: dict[str, object]) -> dict[str, object]:
        ...
```

Patch plan payload:

```python
{
    "schema_version": "format-patch-plan-v1",
    "auto_fixable": [],
    "manual_review": [],
    "skipped": [],
}
```

- [ ] **Step 1: Write tests**

Create `tests/test_format_patch_plan_service.py`:

```python
from thesis_formatter.services.format_patch_plan_service import FormatPatchPlanService


def test_patch_plan_classifies_safe_paragraph_style_fixes():
    audit = {
        "schema_version": "format-audit-v1",
        "findings": [
            {
                "rule_id": "body_styles.body.font_size_pt",
                "target": "body",
                "property": "font_size_pt",
                "expected": 12.0,
                "actual": 10.5,
                "status": "fail",
                "severity": "error",
                "location": "paragraph 8",
            },
            {
                "rule_id": "toc.levels",
                "target": "toc",
                "property": "levels",
                "expected": 3,
                "actual": None,
                "status": "review",
                "severity": "review",
                "location": "document",
            },
        ],
    }

    plan = FormatPatchPlanService().build_patch_plan(audit)

    assert plan["schema_version"] == "format-patch-plan-v1"
    assert plan["auto_fixable"][0]["rule_id"] == "body_styles.body.font_size_pt"
    assert plan["manual_review"][0]["rule_id"] == "toc.levels"


def test_patch_plan_skips_passed_findings():
    audit = {
        "schema_version": "format-audit-v1",
        "findings": [
            {
                "rule_id": "page_setup.margins_cm.top",
                "status": "pass",
                "target": "document",
                "property": "top_margin_cm",
            }
        ],
    }

    plan = FormatPatchPlanService().build_patch_plan(audit)

    assert plan["auto_fixable"] == []
    assert plan["manual_review"] == []
    assert plan["skipped"][0]["reason"] == "already_passed"
```

- [ ] **Step 2: Implement safe classification**

Treat these properties as auto-fixable:

- `font_name`
- `font_name_ascii`
- `font_name_far_east`
- `font_size_pt`
- `bold`
- `alignment`
- `line_spacing`
- `space_before_pt`
- `space_after_pt`
- `first_line_chars`
- `left_indent_pt`
- `hanging_indent_chars`
- page margins under `page_setup.margins_cm.*`

Treat these as manual-review:

- TOC generation
- caption position relative to figure/table
- semantic section order
- page-number restart when the exact section cannot be identified
- fields, citations, and references that require content judgment

- [ ] **Step 3: Run focused tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest tests/test_format_patch_plan_service.py -v
```

Expected: all tests pass.

---

## Task F: End-to-End Audit Script

**Agent:** Agent F

**Depends on:** Tasks A through E

**Purpose:** Add a script that runs rule export, snapshot, diff, patch-plan classification, and report rendering on a target document without changing the document.

**Write ownership:**
- Create: `scripts/audit_format_pipeline.py`
- Create: `tests/test_audit_format_pipeline_script.py`
- May read all new services
- Do not modify UI files

**CLI contract:**

```powershell
python scripts/audit_format_pipeline.py --paper path\to\paper.docx --out output\audit
```

Expected output files:

- `requirements.json`
- `requirements.md`
- `actual_format.json`
- `format_audit.json`
- `format_audit.md`
- `format_audit.html`
- `patch_plan.json`

- [ ] **Step 1: Write script smoke test**

Create `tests/test_audit_format_pipeline_script.py`:

```python
from pathlib import Path
import json
import subprocess
import sys

from docx import Document


def test_audit_format_pipeline_script_writes_expected_outputs(tmp_path):
    paper = Path(tmp_path) / "paper.docx"
    out = Path(tmp_path) / "audit"
    document = Document()
    document.add_paragraph("摘要")
    document.add_paragraph("这是摘要正文。")
    document.add_paragraph("第一章 引言")
    document.add_paragraph("这是正文。")
    document.save(paper)

    result = subprocess.run(
        [
            sys.executable,
            "scripts/audit_format_pipeline.py",
            "--paper",
            str(paper),
            "--out",
            str(out),
            "--no-word-com",
        ],
        cwd=Path(__file__).resolve().parents[1],
        text=True,
        capture_output=True,
        check=False,
    )

    assert result.returncode == 0, result.stderr
    assert (out / "requirements.json").exists()
    assert (out / "requirements.md").exists()
    assert (out / "actual_format.json").exists()
    assert (out / "format_audit.json").exists()
    assert (out / "format_audit.md").exists()
    assert (out / "format_audit.html").exists()
    assert (out / "patch_plan.json").exists()
    audit = json.loads((out / "format_audit.json").read_text(encoding="utf-8"))
    assert audit["schema_version"] == "format-audit-v1"
```

- [ ] **Step 2: Implement script**

Use `argparse`, `json`, and `Path`. Use `FormattingSpec.empty()` as the first rule source. Do not apply patches in this script.

- [ ] **Step 3: Run smoke test**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest tests/test_audit_format_pipeline_script.py -v
```

Expected: all tests pass.

- [ ] **Step 4: Run integrated service tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest tests/test_rule_export_service.py tests/test_format_snapshot_service.py tests/test_format_diff_service.py tests/test_format_patch_plan_service.py tests/test_format_audit_report_service.py tests/test_audit_format_pipeline_script.py -v
```

Expected: all tests pass.

---

## Controller Integration After All Tasks

**Owner:** Main designer/controller session

- [ ] **Step 1: Review changed files**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
git status --short
git diff -- src tests scripts
```

Expected: changes are limited to planned files unless an agent explicitly justified a deviation.

- [ ] **Step 2: Run full test suite**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python -m pytest
```

Expected: all tests pass or only pre-existing environment-gated tests fail with documented dependency reasons.

- [ ] **Step 3: Run audit pipeline on latest available output document**

Use the latest existing document from:

```powershell
Get-ChildItem -LiteralPath 'E:\codex\geshixiugai\thesis_formatter\output\doc' -Filter '*.docx' |
  Sort-Object LastWriteTime -Descending |
  Select-Object -First 1 -ExpandProperty FullName
```

Then run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python scripts\audit_format_pipeline.py --paper "<latest-docx>" --out "output\audit\latest" --no-word-com
```

Expected: all seven audit output files are created.

- [ ] **Step 4: Manual Word COM verification gate**

If Microsoft Word COM is available, run the same script without `--no-word-com`:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.\.venv\Scripts\python scripts\audit_format_pipeline.py --paper "<latest-docx>" --out "output\audit\latest-word-com"
```

Expected: `actual_format.json` contains `"backend": "word-com"` or contains a clear warning explaining why it fell back to OOXML.

## Acceptance Criteria

The improvement is accepted when all of these are true:

- `requirements.json` and `requirements.md` can be produced from `FormattingSpec.empty()`.
- `actual_format.json` can be produced from a `.docx` without modifying it.
- `format_audit.json/md/html` contains expected value, actual value, status, severity, location, and evidence.
- `patch_plan.json` separates auto-fixable items from manual-review items.
- The new pipeline can run against at least one existing output `.docx`.
- The full pytest suite is run and results are reported.


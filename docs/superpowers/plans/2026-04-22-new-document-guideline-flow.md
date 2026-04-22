# New Document Guideline Flow Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Make the thesis formatter reliably accept a new Sichuan Agricultural University graduate thesis `.docx` and output a guideline-conforming `.docx`, `.pdf`, and report without requiring hidden manual post-processing.

**Architecture:** Keep `school_guideline_rules.py` as the in-repo rule source of truth. Stabilize the Word COM formatting pipeline around document mapping, section boundaries, page-number regimes, TOC generation, image/caption layout, reference formatting, and a final output audit. Content requirements such as abstract length, missing acknowledgements, missing author profile, and bibliography content quality remain report-only findings and must not rewrite the author's original content.

**Tech Stack:** Python 3.12, pytest, python-docx, Word COM via pywin32, OOXML inspection with `zipfile`/`xml.etree.ElementTree`, Poppler PDF rendering for visual smoke checks.

---

## Current State

- The guideline source has been added to `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/school_guideline_rules.py`.
- The best currently reviewable document is `E:/codex/geshixiugai/thesis_formatter/output/doc/thesis-final-remediated-v53-guideline-manual.docx`.
- The automatic pipeline still has a known gap: the `v53` result required a manual COM-level front-matter section repair after the main `process_document()` run.
- Current uncommitted files at the time this plan was written:
  - `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py`
  - `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service.py`
  - `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py`
- Release packaging is intentionally out of scope for this plan.

## Non-Negotiable Requirements

- Do not automatically rewrite content-only requirements. Examples: Chinese abstract length, missing conclusion content, missing acknowledgements, missing author profile, reference bibliographic correctness.
- Format-only requirements must be fixed automatically when the document structure is detectable.
- When structure detection is ambiguous, the system must report a blocking or review item instead of silently applying a wrong transformation.
- The processing pipeline must be idempotent: running the formatter twice on its own output must not duplicate TOC entries, captions, references, page breaks, or section breaks.
- Final success must be verified by automated tests and by at least one real Word COM run on the current thesis baseline.

## File Responsibility Map

- `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py`
  - Owns high-fidelity Word formatting, section boundaries, TOC rebuild, page-number regimes, body/title/caption/reference formatting, and final COM/OOXML cleanup.
- `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/document_map_service.py`
  - Owns detection of document sections from a new input `.docx`.
- `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/preflight_service.py`
  - Owns input readiness checks, content-only guideline findings, and blocking conditions before processing.
- `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/report_service.py`
  - Owns HTML/JSON report rendering.
- `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py`
  - Owns shared dataclasses such as `FormattingSpec`, `ProcessReport`, `PreflightResult`, and module results.
- Create `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/output_audit_service.py`
  - Owns post-processing audit of generated `.docx` outputs.
- Create `E:/codex/geshixiugai/thesis_formatter/tests/test_output_audit_service.py`
  - Tests output audit behavior using synthetic `.docx` files.
- Modify `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service.py`
  - Tests Word COM service helper behavior without needing Word for every test.
- Modify `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py`
  - Tests OOXML cleanup behavior.
- Modify `E:/codex/geshixiugai/thesis_formatter/tests/test_document_map_service.py`
  - Tests robust section detection against synthetic new-document shapes.
- Create `E:/codex/geshixiugai/thesis_formatter/scripts/process_sample_document.py`
  - Provides a deterministic CLI smoke path for a new `.docx` input.

---

### Task 1: Freeze the Current Baseline and Commit the Guideline Pipeline Work

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py`

- [ ] **Step 1: Inspect the current working tree**

Run:

```powershell
git -C E:\codex\geshixiugai\thesis_formatter status --short
```

Expected:

```text
 M src/thesis_formatter/services/word_com_service.py
 M tests/test_word_com_service.py
 M tests/test_word_com_service_formatting.py
```

- [ ] **Step 2: Run the existing full verification before adding new work**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q
.venv\Scripts\python.exe -m compileall src
```

Expected:

```text
63 passed, 1 skipped
```

The warning count may include `zipfile Duplicate name: 'word/document.xml'`; this warning is acceptable only if all tests pass.

- [ ] **Step 3: Commit the synchronized guideline-source and current regression tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
git add src/thesis_formatter/services/word_com_service.py tests/test_word_com_service.py tests/test_word_com_service_formatting.py
git commit -m "fix: stabilize guideline front matter boundaries"
```

Expected:

```text
[master <hash>] fix: stabilize guideline front matter boundaries
```

- [ ] **Step 4: Verify the working tree is clean**

Run:

```powershell
git -C E:\codex\geshixiugai\thesis_formatter status --short
```

Expected: no output.

### Task 2: Integrate the v53 Manual Front-Matter Repair into the Automatic Pipeline

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py`

- [ ] **Step 1: Write a failing unit test for front-matter section repair**

Append this test to `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service.py`:

```python
def test_ensure_front_matter_section_boundaries_inserts_missing_toc_abstract_and_english_breaks():
    service = WordCOMService()
    toc = make_record(1, "目录", style_name="标题 1")
    abstract = make_record(2, "摘要", style_name="标题 1")
    english = make_record(3, "Abstract", style_name="Heading 1")
    records = [toc, abstract, english]
    sections = {
        id(toc.paragraph): 1,
        id(abstract.paragraph): 1,
        id(english.paragraph): 1,
    }
    inserted: list[tuple[object, int | None]] = []

    class FakeBoundaryDocument:
        pass

    document = FakeBoundaryDocument()
    service._collect_paragraph_records = lambda _document: records
    service._find_structure_markers = lambda _records, document_map=None: {
        "toc": toc,
        "abstract": abstract,
        "english_abstract": english,
    }
    service._paragraph_section_number = lambda paragraph: sections[id(paragraph)]

    def insert_break(paragraph, *, paragraph_index=None):
        inserted.append((paragraph, paragraph_index))
        sections[id(paragraph)] = max(sections.values()) + 1

    service._insert_section_break_before = insert_break

    service._ensure_front_matter_section_boundaries(document)

    assert inserted == [
        (abstract.paragraph, 2),
        (english.paragraph, 3),
    ]
```

- [ ] **Step 2: Run the new test and verify it fails if the automatic repair is incomplete**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_word_com_service.py -k front_matter_section_boundaries
```

Expected before implementation: FAIL if the current implementation does not refresh markers and section numbers correctly.

- [ ] **Step 3: Extract the v53 manual repair into a reusable helper**

In `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py`, add this method near `_ensure_front_matter_section_boundaries`:

```python
    def _repair_front_matter_section_boundaries(self, document, *, document_map: DocumentMap | None = None) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        toc = markers.get("toc")
        abstract = markers.get("abstract")
        english_abstract = markers.get("english_abstract")

        if toc is not None and abstract is not None:
            toc_section = self._paragraph_section_number(toc.paragraph)
            abstract_section = self._paragraph_section_number(abstract.paragraph)
            if toc_section == abstract_section:
                self._insert_section_break_before(abstract.paragraph, paragraph_index=abstract.index)

        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        abstract = markers.get("abstract")
        english_abstract = markers.get("english_abstract")
        if abstract is not None and english_abstract is not None:
            abstract_section = self._paragraph_section_number(abstract.paragraph)
            english_section = self._paragraph_section_number(english_abstract.paragraph)
            if abstract_section == english_section:
                self._insert_section_break_before(english_abstract.paragraph, paragraph_index=english_abstract.index)
```

- [ ] **Step 4: Call the reusable repair in the main processing sequence**

In `process_document()` in `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py`, after `_ensure_front_matter_section_boundaries(...)` and before the second `_apply_headers_footers(...)`, ensure the sequence is:

```python
            self._strip_leading_page_breaks_from_structural_paragraphs(document, document_map=document_map)
            self._rebuild_required_section_breaks(document, document_map=document_map)
            self._ensure_front_matter_section_boundaries(document, document_map=document_map)
            self._repair_front_matter_section_boundaries(document, document_map=document_map)
            self._apply_headers_footers(document, spec.headers_footers)
```

- [ ] **Step 5: Run the targeted test and verify it passes**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_word_com_service.py -k front_matter_section_boundaries
```

Expected:

```text
1 passed
```

- [ ] **Step 6: Run focused formatting tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_word_com_service.py tests/test_word_com_service_formatting.py
```

Expected:

```text
28 passed
```

- [ ] **Step 7: Commit**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
git add src/thesis_formatter/services/word_com_service.py tests/test_word_com_service.py
git commit -m "fix: automate front matter section repair"
```

Expected: commit succeeds.

### Task 3: Preserve Section Properties During OOXML Generated Paragraph Normalization

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py`

- [ ] **Step 1: Add a failing test for preserving `sectPr` on existing TOC entries**

Add this test to `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py`:

```python
def test_normalize_generated_paragraphs_preserves_existing_section_properties_on_toc_entry(tmp_path):
    service = WordCOMService()
    path = Path(tmp_path) / "toc-sectpr.docx"
    document = Document()
    document.add_paragraph("目录")
    document.add_paragraph("摘要\tI")
    document.add_paragraph("摘要")
    document.save(path)

    namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ns = {"w": namespace}

    def qn(tag: str) -> str:
        return f"{{{namespace}}}{tag}"

    with ZipFile(path, "a") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
        paragraphs = root.findall(".//w:body/w:p", ns)
        ppr = ET.SubElement(paragraphs[1], qn("pPr"))
        ET.SubElement(ppr, qn("ind")).set(qn("firstLine"), "480")
        sectpr = ET.SubElement(ppr, qn("sectPr"))
        pgnum = ET.SubElement(sectpr, qn("pgNumType"))
        pgnum.set(qn("fmt"), "lowerRoman")
        pgnum.set(qn("start"), "1")
        zf.writestr("word/document.xml", ET.tostring(root, encoding="utf-8", xml_declaration=True))

    service._normalize_generated_paragraphs_in_docx(path)

    with ZipFile(path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
        paragraphs = root.findall(".//w:body/w:p", ns)
        ppr = paragraphs[1].find("w:pPr", ns)
        sectpr = ppr.find("w:sectPr", ns)
        pgnum = sectpr.find("w:pgNumType", ns)
        assert sectpr is not None
        assert pgnum.get(qn("fmt")) == "lowerRoman"
        assert pgnum.get(qn("start")) == "1"
```

- [ ] **Step 2: Run the test and verify the current behavior**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_word_com_service_formatting.py -k section_properties_on_toc_entry
```

Expected before implementation: FAIL if `replace_ppr()` removes existing `sectPr`.

- [ ] **Step 3: Update `replace_ppr()` to preserve existing `sectPr`**

In `_normalize_generated_paragraphs_in_docx()` in `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py`, replace the local `replace_ppr()` helper with:

```python
        def replace_ppr(paragraph, children: list[ET.Element]) -> None:
            nonlocal changed
            existing = paragraph.find("w:pPr", ns)
            existing_sectpr = None
            if existing is not None:
                existing_sectpr = existing.find("w:sectPr", ns)

            new_ppr = ET.Element(qn("pPr"))
            has_new_sectpr = False
            for child in children:
                if child.tag == qn("sectPr"):
                    has_new_sectpr = True
                new_ppr.append(child)

            if existing_sectpr is not None and not has_new_sectpr:
                new_ppr.append(deepcopy(existing_sectpr))

            sort_children(new_ppr)
            if existing is None:
                paragraph.insert(0, new_ppr)
            else:
                paragraph.remove(existing)
                paragraph.insert(0, new_ppr)
            changed = True
```

- [ ] **Step 4: Run the targeted test**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_word_com_service_formatting.py -k section_properties_on_toc_entry
```

Expected:

```text
1 passed
```

- [ ] **Step 5: Run the full OOXML formatting tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_word_com_service_formatting.py
```

Expected: all tests in the file pass.

- [ ] **Step 6: Commit**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
git add src/thesis_formatter/services/word_com_service.py tests/test_word_com_service_formatting.py
git commit -m "fix: preserve section properties during docx normalization"
```

Expected: commit succeeds.

### Task 4: Add a Post-Processing Output Audit Service

**Files:**
- Create: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/output_audit_service.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/report_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_output_audit_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_report_service.py`

- [ ] **Step 1: Add model fields for audit findings**

In `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py`, add `audit_findings` to `ProcessReport`:

```python
@dataclass
class ProcessReport:
    ...
    audit_findings: list[str] = field(default_factory=list)
```

If `ProcessReport.create()` manually maps fields, include:

```python
audit_findings=kwargs.get("audit_findings", []),
```

- [ ] **Step 2: Write failing audit service tests**

Create `E:/codex/geshixiugai/thesis_formatter/tests/test_output_audit_service.py` with:

```python
from pathlib import Path

from docx import Document

from thesis_formatter.services.output_audit_service import OutputAuditService


def test_output_audit_reports_missing_required_front_matter_boundaries(tmp_path):
    path = Path(tmp_path) / "bad-front-matter.docx"
    document = Document()
    document.add_paragraph("目录")
    document.add_paragraph("摘要\tI")
    document.add_paragraph("摘要")
    document.add_paragraph("Abstract")
    document.add_paragraph("第一章 引言")
    document.save(path)

    result = OutputAuditService().audit_docx(path)

    assert any("目录与中文摘要未形成独立分节" in item for item in result)


def test_output_audit_accepts_basic_guideline_order(tmp_path):
    path = Path(tmp_path) / "good-order.docx"
    document = Document()
    document.add_paragraph("目录")
    document.add_section()
    document.add_paragraph("摘要")
    document.add_section()
    document.add_paragraph("Abstract")
    document.add_section()
    document.add_paragraph("第一章 引言")
    document.save(path)

    result = OutputAuditService().audit_docx(path)

    assert not any("目录与中文摘要未形成独立分节" in item for item in result)
    assert not any("中文摘要与英文摘要未形成独立分节" in item for item in result)
```

- [ ] **Step 3: Run tests and verify they fail because the service does not exist**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_output_audit_service.py
```

Expected:

```text
ModuleNotFoundError: No module named 'thesis_formatter.services.output_audit_service'
```

- [ ] **Step 4: Implement `OutputAuditService`**

Create `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/output_audit_service.py`:

```python
from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile


@dataclass(frozen=True)
class ParagraphAuditRecord:
    index: int
    text: str
    has_sectpr: bool


class OutputAuditService:
    def audit_docx(self, path: str | Path) -> list[str]:
        records = self._read_records(Path(path))
        findings: list[str] = []
        positions = {record.text: record for record in records if record.text in {"目录", "摘要", "Abstract"}}
        toc = positions.get("目录")
        abstract = positions.get("摘要")
        english = positions.get("Abstract")

        if toc is not None and abstract is not None:
            between = [item for item in records if toc.index < item.index < abstract.index]
            if not any(item.has_sectpr for item in between):
                findings.append("目录与中文摘要未形成独立分节，可能导致目录尾页与摘要混页。")

        if abstract is not None and english is not None:
            between = [item for item in records if abstract.index < item.index < english.index]
            if not any(item.has_sectpr for item in between):
                findings.append("中文摘要与英文摘要未形成独立分节，可能导致摘要页码体系错误。")

        return findings

    def _read_records(self, path: Path) -> list[ParagraphAuditRecord]:
        namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        ns = {"w": namespace}
        with ZipFile(path) as zf:
            root = ET.fromstring(zf.read("word/document.xml"))
        records: list[ParagraphAuditRecord] = []
        for index, paragraph in enumerate(root.findall(".//w:body/w:p", ns), start=1):
            text = "".join(node.text or "" for node in paragraph.findall(".//w:t", ns)).strip()
            ppr = paragraph.find("w:pPr", ns)
            has_sectpr = ppr is not None and ppr.find("w:sectPr", ns) is not None
            records.append(ParagraphAuditRecord(index=index, text=text, has_sectpr=has_sectpr))
        return records
```

- [ ] **Step 5: Run audit tests and verify they pass**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_output_audit_service.py
```

Expected:

```text
2 passed
```

- [ ] **Step 6: Wire audit findings into `process_document()`**

In `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py`, import:

```python
from thesis_formatter.services.output_audit_service import OutputAuditService
```

After the post-save docx cleanup calls and before building `ProcessReport`, collect:

```python
        audit_findings: list[str] = []
        try:
            audit_findings = OutputAuditService().audit_docx(output)
        except Exception as exc:
            warnings.append(f"输出审计失败: {exc}")
```

When creating `ProcessReport`, pass:

```python
audit_findings=audit_findings,
```

- [ ] **Step 7: Render audit findings in reports**

In `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/report_service.py`, add an HTML section named `输出格式审计` that lists every `report.audit_findings` item. The section must render only when the list is non-empty.

- [ ] **Step 8: Add report test**

In `E:/codex/geshixiugai/thesis_formatter/tests/test_report_service.py`, add:

```python
def test_report_service_renders_output_audit_findings(tmp_path):
    service = ReportService(directory=tmp_path)
    report = ProcessReport.create(
        source_document="source.docx",
        output_document="output.docx",
        scan=DocumentScanResult(source_path="source.docx", format="docx"),
        module_results=[],
        audit_findings=["目录与中文摘要未形成独立分节，可能导致目录尾页与摘要混页。"],
    )

    _, html_path = service.save(report)
    html = html_path.read_text(encoding="utf-8")

    assert "输出格式审计" in html
    assert "目录与中文摘要未形成独立分节" in html
```

- [ ] **Step 9: Run report and audit tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_output_audit_service.py tests/test_report_service.py
```

Expected: all selected tests pass.

- [ ] **Step 10: Commit**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
git add src/thesis_formatter/services/output_audit_service.py src/thesis_formatter/models.py src/thesis_formatter/services/word_com_service.py src/thesis_formatter/services/report_service.py tests/test_output_audit_service.py tests/test_report_service.py
git commit -m "feat: audit generated thesis outputs"
```

Expected: commit succeeds.

### Task 5: Strengthen New Document Structure Detection

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/document_map_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_document_map_service.py`

- [ ] **Step 1: Add synthetic document-map tests**

Add these tests to `E:/codex/geshixiugai/thesis_formatter/tests/test_document_map_service.py`:

```python
from docx import Document


def test_document_map_detects_new_thesis_without_toc(tmp_path):
    path = tmp_path / "new-no-toc.docx"
    document = Document()
    document.add_paragraph("摘要")
    document.add_paragraph("本文研究菜籽油热氧化。")
    document.add_paragraph("Abstract")
    document.add_paragraph("This study investigates rapeseed oil.")
    document.add_paragraph("第一章 引言")
    document.add_paragraph("正文开始。")
    document.add_paragraph("参考文献")
    document.add_paragraph("[1] Example reference.")
    document.save(path)

    result = DocumentMapService().detect(path)
    labels = [section.label for section in result.sections]

    assert "中文摘要" in labels
    assert "英文摘要" in labels
    assert "论文正文" in labels
    assert "参考文献" in labels


def test_document_map_detects_reference_heading_with_suffix(tmp_path):
    path = tmp_path / "new-reference-suffix.docx"
    document = Document()
    document.add_paragraph("中文摘要")
    document.add_paragraph("Abstract")
    document.add_paragraph("第1章 绪论")
    document.add_paragraph("主要内容。")
    document.add_paragraph("参考文献 References")
    document.add_paragraph("[1] Example reference.")
    document.save(path)

    result = DocumentMapService().detect(path)
    labels = [section.label for section in result.sections]

    assert "参考文献" in labels
```

- [ ] **Step 2: Run tests and verify failures**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_document_map_service.py -k "new_thesis or reference_heading"
```

Expected: FAIL if the detector cannot classify the synthetic shapes.

- [ ] **Step 3: Extend section definitions and matching rules**

In `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/document_map_service.py`, ensure `_match_named_section()` recognizes these normalized forms:

```python
SECTION_ALIASES = {
    "中文摘要": {"摘要", "中文摘要"},
    "英文摘要": {"abstract", "英文摘要"},
    "目录": {"目录"},
    "参考文献": {"参考文献", "参考文献references", "references"},
    "致谢": {"致谢"},
    "作者简历": {"作者简历", "作者简介", "作者简历及在学期间成果"},
}
```

Then implement alias matching with normalized lowercase text:

```python
normalized = self._normalize_text(text).lower().replace(" ", "")
for label, aliases in SECTION_ALIASES.items():
    if normalized in aliases or any(normalized.startswith(alias) for alias in aliases):
        key = next(key for key, current_label in SECTION_DEFINITIONS if current_label == label)
        return key, label, 0.95
```

- [ ] **Step 4: Run document-map tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_document_map_service.py
```

Expected: all tests in this file pass.

- [ ] **Step 5: Commit**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
git add src/thesis_formatter/services/document_map_service.py tests/test_document_map_service.py
git commit -m "feat: strengthen thesis section detection"
```

Expected: commit succeeds.

### Task 6: Enforce Idempotent Formatting for New Documents

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py`

- [ ] **Step 1: Add OOXML idempotency test for TOC and front matter**

Add this test:

```python
def test_normalize_generated_paragraphs_is_idempotent_for_toc_and_front_matter(tmp_path):
    service = WordCOMService()
    path = Path(tmp_path) / "idempotent.docx"
    document = Document()
    document.add_paragraph("目录")
    document.add_paragraph("摘要\tI")
    document.add_paragraph("Abstract\tII")
    document.add_paragraph("摘要")
    document.add_paragraph("Abstract")
    document.add_paragraph("第一章 引言")
    document.save(path)

    service._normalize_generated_paragraphs_in_docx(path)
    first_xml = ZipFile(path).read("word/document.xml")
    service._normalize_generated_paragraphs_in_docx(path)
    second_xml = ZipFile(path).read("word/document.xml")

    assert first_xml == second_xml
```

- [ ] **Step 2: Run the test and verify current behavior**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_word_com_service_formatting.py -k idempotent
```

Expected: FAIL if normalization drifts between runs.

- [ ] **Step 3: Make cleanup deterministic**

In `_normalize_generated_paragraphs_in_docx()`:

- Do not append duplicate `w:pgNumType` nodes.
- Do not repeatedly move `sectPr` across paragraphs.
- Do not rewrite paragraph XML if the generated `pPr` is byte-equivalent to the existing `pPr`.

Implement this local guard inside `replace_ppr()`:

```python
            if existing is not None and ET.tostring(existing, encoding="unicode") == ET.tostring(new_ppr, encoding="unicode"):
                return
```

- [ ] **Step 4: Run idempotency test**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_word_com_service_formatting.py -k idempotent
```

Expected:

```text
1 passed
```

- [ ] **Step 5: Run all formatting tests**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_word_com_service_formatting.py
```

Expected: all tests in the file pass.

- [ ] **Step 6: Commit**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
git add src/thesis_formatter/services/word_com_service.py tests/test_word_com_service_formatting.py
git commit -m "fix: make generated paragraph normalization idempotent"
```

Expected: commit succeeds.

### Task 7: Add a Deterministic New-Document Processing CLI

**Files:**
- Create: `E:/codex/geshixiugai/thesis_formatter/scripts/process_sample_document.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_process_sample_document_script.py`

- [ ] **Step 1: Write a script existence and argument test**

Create `E:/codex/geshixiugai/thesis_formatter/tests/test_process_sample_document_script.py`:

```python
from pathlib import Path


def test_process_sample_document_script_exists_and_documents_required_arguments():
    path = Path("scripts/process_sample_document.py")
    text = path.read_text(encoding="utf-8")

    assert "argparse" in text
    assert "--input" in text
    assert "--output-dir" in text
    assert "WordCOMService" in text
    assert "FormattingSpec.empty()" in text
```

- [ ] **Step 2: Run test and verify it fails before script exists**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_process_sample_document_script.py
```

Expected: FAIL with `FileNotFoundError`.

- [ ] **Step 3: Create processing script**

Create `E:/codex/geshixiugai/thesis_formatter/scripts/process_sample_document.py`:

```python
from __future__ import annotations

import argparse
from pathlib import Path

from thesis_formatter.models import FormattingSpec
from thesis_formatter.services.word_com_service import WordCOMService


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Process a thesis docx through the guideline formatter.")
    parser.add_argument("--input", required=True, help="Input .docx or .doc path.")
    parser.add_argument("--output-dir", required=True, help="Directory for generated docx and pdf.")
    parser.add_argument("--name", default="processed-thesis", help="Output base filename without extension.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    source = Path(args.input).resolve()
    output_dir = Path(args.output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    output_docx = output_dir / f"{args.name}.docx"
    output_pdf = output_dir / f"{args.name}.pdf"

    service = WordCOMService()
    spec = FormattingSpec.empty()
    report = service.process_document(source, output_docx, spec)
    service.export_pdf(output_docx, output_pdf)

    print(f"OUTPUT_DOCX={output_docx}")
    print(f"OUTPUT_PDF={output_pdf}")
    print(f"WARNINGS={report.warnings}")
    print(f"GUIDELINE_FINDINGS={report.guideline_findings}")
    print(f"AUDIT_FINDINGS={getattr(report, 'audit_findings', [])}")
    return 0 if not report.warnings else 1


if __name__ == "__main__":
    raise SystemExit(main())
```

- [ ] **Step 4: Run script test**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_process_sample_document_script.py
```

Expected:

```text
1 passed
```

- [ ] **Step 5: Commit**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
git add scripts/process_sample_document.py tests/test_process_sample_document_script.py
git commit -m "chore: add deterministic thesis processing smoke script"
```

Expected: commit succeeds.

### Task 8: Real Document Acceptance Test on the Current Baseline

**Files:**
- Runtime output only:
  - `E:/codex/geshixiugai/thesis_formatter/output/doc/acceptance-v1.docx`
  - `E:/codex/geshixiugai/thesis_formatter/output/doc/acceptance-v1.pdf`

- [ ] **Step 1: Run the CLI on the current stable thesis baseline**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe scripts/process_sample_document.py --input output/doc/thesis-final-remediated-v47-manual.docx --output-dir output/doc --name acceptance-v1
```

Expected:

```text
OUTPUT_DOCX=E:\codex\geshixiugai\thesis_formatter\output\doc\acceptance-v1.docx
OUTPUT_PDF=E:\codex\geshixiugai\thesis_formatter\output\doc\acceptance-v1.pdf
WARNINGS=[]
```

`AUDIT_FINDINGS=[]` is required for acceptance. `GUIDELINE_FINDINGS=[]` is expected for the current `v47-manual` baseline; if content-only findings appear, verify they are report-only and do not fail the formatting acceptance.

- [ ] **Step 2: Render acceptance PDF pages**

Run:

```powershell
New-Item -ItemType Directory -Force -Path E:\codex\geshixiugai\thesis_formatter\tmp\acceptance-v1-pages
& 'C:\Users\xulei\AppData\Local\Programs\poppler-25.12.0\Library\bin\pdftoppm.exe' -png -f 1 -l 12 E:\codex\geshixiugai\thesis_formatter\output\doc\acceptance-v1.pdf E:\codex\geshixiugai\thesis_formatter\tmp\acceptance-v1-pages\page
& 'C:\Users\xulei\AppData\Local\Programs\poppler-25.12.0\Library\bin\pdftoppm.exe' -png -f 29 -l 29 E:\codex\geshixiugai\thesis_formatter\output\doc\acceptance-v1.pdf E:\codex\geshixiugai\thesis_formatter\tmp\acceptance-v1-pages\page
```

Expected:

- `page-01.png` exists.
- `page-02.png` exists.
- `page-03.png` exists.
- `page-04.png` exists.
- `page-05.png` exists.
- `page-11.png` exists.
- `page-29.png` exists.

- [ ] **Step 3: Visual acceptance checklist**

Open the rendered PNGs and verify:

- `page-01.png`: directory only, header `目录`, footer `i`.
- `page-02.png`: directory tail only, header `目录`, footer `ii`.
- `page-03.png`: Chinese abstract only, header `摘要`, footer `I`.
- `page-04.png`: English abstract only, header `Abstract`, footer `II`.
- `page-05.png`: first body page, heading `第一章 引言`, footer `1`.
- `page-11.png`: representative image is centered; Chinese and English captions are centered and bold.
- `page-29.png`: figure/caption/body paragraph after figure does not inherit caption centering or bold.

- [ ] **Step 4: Commit acceptance script or test-only changes if any**

If this task produced no source changes, do not commit runtime output files. If a source fix was required, commit that source fix with a focused message.

### Task 9: New Synthetic Document End-to-End Smoke

**Files:**
- Create: `E:/codex/geshixiugai/thesis_formatter/tests/test_new_document_e2e_smoke.py`

- [ ] **Step 1: Add an opt-in Word COM smoke test**

Create `E:/codex/geshixiugai/thesis_formatter/tests/test_new_document_e2e_smoke.py`:

```python
import os
from pathlib import Path

import pytest
from docx import Document

from thesis_formatter.models import FormattingSpec
from thesis_formatter.services.word_com_service import WordCOMService


@pytest.mark.skipif(os.environ.get("THESIS_FORMATTER_WORD_E2E") != "1", reason="Word COM e2e smoke is opt-in")
def test_new_synthetic_thesis_can_be_processed_end_to_end(tmp_path):
    source = Path(tmp_path) / "new-thesis.docx"
    document = Document()
    document.add_paragraph("摘要")
    document.add_paragraph("本文研究菜籽油热氧化过程中的脂质变化。")
    document.add_paragraph("关键词：菜籽油；热氧化")
    document.add_paragraph("Abstract")
    document.add_paragraph("This study investigates lipid changes in thermally oxidized rapeseed oil.")
    document.add_paragraph("Keywords: rapeseed oil; thermal oxidation")
    document.add_paragraph("第一章 引言")
    document.add_paragraph("菜籽油热处理会引起复杂变化。")
    document.add_paragraph("参考文献")
    document.add_paragraph("Junsai T. Example reference[J]. Foods, 2021, 10(11): 2795.")
    document.save(source)

    output = Path(tmp_path) / "new-thesis-output.docx"
    service = WordCOMService()
    report = service.process_document(source, output, FormattingSpec.empty())

    assert output.exists()
    assert report.warnings == []
    assert not getattr(report, "audit_findings", [])
```

- [ ] **Step 2: Verify the default test suite skips the opt-in smoke**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q tests/test_new_document_e2e_smoke.py
```

Expected:

```text
1 skipped
```

- [ ] **Step 3: Run the opt-in smoke on the development machine**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
$env:THESIS_FORMATTER_WORD_E2E='1'
.venv\Scripts\python.exe -m pytest -q tests/test_new_document_e2e_smoke.py
Remove-Item Env:\THESIS_FORMATTER_WORD_E2E
```

Expected:

```text
1 passed
```

- [ ] **Step 4: Commit**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
git add tests/test_new_document_e2e_smoke.py
git commit -m "test: add new thesis document e2e smoke"
```

Expected: commit succeeds.

### Task 10: Final Verification Gate for the New Document Flow

**Files:**
- No new source file required unless prior tasks reveal a defect.

- [ ] **Step 1: Run full test suite**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m pytest -q
```

Expected:

```text
all tests pass
```

The opt-in Word COM smoke should be skipped unless `THESIS_FORMATTER_WORD_E2E=1` is set.

- [ ] **Step 2: Run compile check**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe -m compileall src
```

Expected: exit code `0`.

- [ ] **Step 3: Run real acceptance generation**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
.venv\Scripts\python.exe scripts/process_sample_document.py --input output/doc/thesis-final-remediated-v47-manual.docx --output-dir output/doc --name acceptance-final
```

Expected:

```text
WARNINGS=[]
AUDIT_FINDINGS=[]
```

- [ ] **Step 4: Run opt-in synthetic new-document smoke**

Run:

```powershell
cd E:\codex\geshixiugai\thesis_formatter
$env:THESIS_FORMATTER_WORD_E2E='1'
.venv\Scripts\python.exe -m pytest -q tests/test_new_document_e2e_smoke.py
Remove-Item Env:\THESIS_FORMATTER_WORD_E2E
```

Expected:

```text
1 passed
```

- [ ] **Step 5: Confirm git status**

Run:

```powershell
git -C E:\codex\geshixiugai\thesis_formatter status --short
```

Expected: no output.

## Acceptance Criteria for the Whole Plan

- A new `.docx` thesis can be processed through one command without hidden manual post-processing.
- The generated `.docx` and `.pdf` exist.
- The report has no `warnings` for the normal happy path.
- The report has no `audit_findings` for the current stable baseline.
- Directory, Chinese abstract, English abstract, and body start are independent sections with the expected page-number regimes.
- Figures remain centered with centered bold bilingual captions.
- Figure-following body paragraphs do not inherit caption centering or bold.
- Content-only guideline issues are reported but not rewritten.
- Full test suite passes.
- Opt-in Word COM e2e smoke passes on the development machine.

## Risks and Mitigations

- **Risk:** Word COM section breaks behave differently depending on paragraph state.  
  **Mitigation:** Use both helper-level tests and real Word COM acceptance runs.

- **Risk:** OOXML cleanup may erase section properties after COM inserts them.  
  **Mitigation:** Preserve existing `sectPr` in `replace_ppr()` and audit final `.docx` structure after processing.

- **Risk:** New documents may not have recognizable structure.  
  **Mitigation:** Strengthen `DocumentMapService` and report ambiguous structure instead of silently formatting the wrong ranges.

- **Risk:** Idempotency drift creates duplicate TOC entries, captions, or references on repeated runs.  
  **Mitigation:** Add idempotency tests for generated paragraphs and run the formatter twice on acceptance documents during later hardening.

- **Risk:** The formatter oversteps into content editing.  
  **Mitigation:** Keep abstract word count, missing sections, and bibliographic correctness as report-only findings.

## Execution Notes for Other AI Agents

- Start from `E:/codex/geshixiugai/thesis_formatter`.
- Use the existing `.venv` at `E:/codex/geshixiugai/thesis_formatter/.venv`.
- Do not edit generated thesis outputs unless the task explicitly says runtime output is expected.
- Use TDD for every source change: write the failing test, run it, implement, rerun.
- Commit after each task if tests pass.
- Do not resume packaging work until this new-document formatting flow passes the final verification gate.

## Self-Review Checklist

- [x] The plan prioritizes new-document formatting flow over release packaging.
- [x] Every source-changing task includes a failing test step.
- [x] Every task includes a verification command and expected result.
- [x] Content-only requirements are report-only and not auto-rewritten.
- [x] The plan identifies the current `v53-guideline-manual` manual-repair gap and turns it into automatic pipeline work.
- [x] The plan includes real Word COM acceptance verification.

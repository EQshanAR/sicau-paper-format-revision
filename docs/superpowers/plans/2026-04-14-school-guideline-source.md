# School Guideline Source Implementation Plan

> **For agentic workers:** REQUIRED SUB-SKILL: Use superpowers:subagent-driven-development (recommended) or superpowers:executing-plans to implement this plan task-by-task. Steps use checkbox (`- [ ]`) syntax for tracking.

**Goal:** Make the newly extracted Sichuan Agricultural University guideline rules the single in-repo source of truth, and drive existing formatting plus final-report-only content findings from that source.

**Architecture:** Add a dedicated guideline source module, refactor `FormattingSpec` and the local rule parser to use it as the baseline, then route content-only rules into preflight/final reporting while keeping formatting rules wired into `WordCOMService`. The implementation stays local and deterministic: no runtime re-parsing of the full guide during document processing.

**Tech Stack:** Python 3.12, dataclasses, pytest, python-docx, Word COM (`pywin32`)

---

### Task 1: Create the guideline source module and refactor `FormattingSpec` defaults

**Files:**
- Create: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/school_guideline_rules.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_models.py`

- [ ] **Step 1: Write the failing tests for guideline-source-backed defaults**

```python
from thesis_formatter.models import FormattingSpec
from thesis_formatter.school_guideline_rules import guideline_default_payload


def test_guideline_default_payload_contains_school_guideline_sections_and_styles():
    spec = FormattingSpec.from_dict(guideline_default_payload())

    assert spec.document_structure["sections"][:5] == [
        "封面",
        "学位论文答辩委员会名单",
        "中文题名页",
        "英文题名页",
        "独创性及使用授权声明",
    ]
    assert spec.page_regimes["toc"]["number_format"] == "lower-roman"
    assert spec.page_regimes["abstract"]["number_format"] == "upper-roman"
    assert spec.page_setup["footer_distance_cm"] == 1.5
    assert spec.body_styles["body"]["line_spacing"] == 1.5
    assert spec.captions["figure"]["line_spacing"] == 1.25


def test_formatting_spec_empty_uses_guideline_source_defaults():
    spec = FormattingSpec.empty()

    assert spec.document_structure["sections"][6] == "目录"
    assert spec.body_styles["english_abstract"]["font_name_ascii"] == "Times New Roman"
    assert spec.references["hanging_indent_cm"] == 0.74
    assert spec.headers_footers["page_number"]["position"] == "footer"
```

- [ ] **Step 2: Run the targeted tests and verify they fail for the right reason**

Run: `pytest E:/codex/geshixiugai/thesis_formatter/tests/test_models.py -q`

Expected: FAIL with import errors for `thesis_formatter.school_guideline_rules` and/or missing school-guideline-specific assertions.

- [ ] **Step 3: Add the guideline source module and switch `FormattingSpec` to use it**

```python
# E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/school_guideline_rules.py
from __future__ import annotations

from copy import deepcopy


def guideline_section_order() -> list[str]:
    return [
        "封面",
        "学位论文答辩委员会名单",
        "中文题名页",
        "英文题名页",
        "独创性及使用授权声明",
        "其他特别备注",
        "目录",
        "中文摘要",
        "英文摘要",
        "符号说明",
        "论文正文",
        "参考文献",
        "致谢",
        "附录",
        "作者简历",
    ]


def guideline_content_rules() -> dict[str, object]:
    return {
        "abstract_word_count": {"min": 500, "max": 800, "report_only": True},
        "requires_conclusion_section": {"enabled": True, "report_only": True},
        "requires_bilingual_figure_captions": {"enabled": True, "report_only": True},
    }


def guideline_default_payload() -> dict[str, object]:
    return {
        "output_variant": "final",
        "generated_sections": {},
        "document_structure": {
            "thesis_type": "graduate",
            "sections": guideline_section_order(),
            "normalize_heading_numbers": True,
        },
        "content_rules": deepcopy(guideline_content_rules()),
        "page_setup": {
            "paper_size": "A4",
            "margins_cm": {"top": 2.5, "bottom": 2.5, "left": 3.0, "right": 3.0},
            "header_distance_cm": 1.5,
            "footer_distance_cm": 1.5,
            "gutter_cm": 0.0,
        },
    }
```

```python
# E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py
@classmethod
def empty(cls) -> "FormattingSpec":
    from thesis_formatter.school_guideline_rules import guideline_default_payload

    return cls.from_dict(guideline_default_payload())
```

- [ ] **Step 4: Run the targeted tests and verify they pass**

Run: `pytest E:/codex/geshixiugai/thesis_formatter/tests/test_models.py -q`

Expected: PASS for the new guideline-source-backed tests.

- [ ] **Step 5: Commit**

```bash
git -C E:/codex/geshixiugai/thesis_formatter add src/thesis_formatter/school_guideline_rules.py src/thesis_formatter/models.py tests/test_models.py
git -C E:/codex/geshixiugai/thesis_formatter commit -m "feat: add school guideline source defaults"
```

### Task 2: Make the local rule parser use the guideline source as its baseline

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/rule_parser.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_rule_parser.py`

- [ ] **Step 1: Write the failing parser tests for baseline-plus-override behavior**

```python
from thesis_formatter.services.rule_parser import LocalRuleParser


def test_rule_parser_uses_guideline_source_as_baseline_when_text_is_sparse():
    parser = LocalRuleParser()
    result = parser.parse("目录建议自动生成。")

    spec = result.spec
    assert spec.document_structure["sections"][6] == "目录"
    assert spec.page_regimes["toc"]["number_format"] == "lower-roman"
    assert spec.body_styles["body"]["line_spacing"] == 1.5


def test_rule_parser_only_overrides_explicit_values_from_user_rule_text():
    parser = LocalRuleParser()
    result = parser.parse("页码置于页脚居中，目录显示三级标题。")

    spec = result.spec
    assert spec.headers_footers["page_number"]["alignment"] == "center"
    assert spec.toc["levels"] == 3
    assert spec.page_setup["margins_cm"]["left"] == 3.0
```

- [ ] **Step 2: Run the parser tests and verify they fail**

Run: `pytest E:/codex/geshixiugai/thesis_formatter/tests/test_rule_parser.py -q`

Expected: FAIL because the parser still bootstraps from scattered defaults instead of the guideline source baseline.

- [ ] **Step 3: Refactor the parser to start from the guideline-source-built spec**

```python
# E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/rule_parser.py
from thesis_formatter.school_guideline_rules import guideline_default_payload


class LocalRuleParser:
    def parse(self, text: str) -> RuleParseResult:
        spec = guideline_default_payload()
        normalized_text = text.strip()
        searchable_text = self._collapse_whitespace(normalized_text)
        ...
        return RuleParseResult(
            spec=FormattingSpec.from_dict(spec),
            notes=notes,
            warnings=warnings,
            source_excerpt=excerpt,
            parser_mode="local",
        )
```

```python
# E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py
@dataclass
class FormattingSpec:
    ...
    content_rules: dict[str, Any] = field(default_factory=dict)
```

- [ ] **Step 4: Run the parser tests and verify they pass**

Run: `pytest E:/codex/geshixiugai/thesis_formatter/tests/test_rule_parser.py -q`

Expected: PASS for baseline preservation plus override-only behavior.

- [ ] **Step 5: Commit**

```bash
git -C E:/codex/geshixiugai/thesis_formatter add src/thesis_formatter/models.py src/thesis_formatter/services/rule_parser.py tests/test_rule_parser.py
git -C E:/codex/geshixiugai/thesis_formatter commit -m "feat: baseline local rule parsing on guideline source"
```

### Task 3: Route content-only guideline rules into preflight and final reports

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/preflight_service.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/report_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_preflight_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_report_service.py`

- [ ] **Step 1: Write failing tests for report-only content findings**

```python
from thesis_formatter.models import DocumentScanResult, ProcessReport
from thesis_formatter.services.report_service import ReportService


def test_preflight_reports_content_findings_without_blocking_format_only_run(tmp_path):
    ...
    result = service.validate(str(source), str(output), "学校指南规则")

    assert result.ready is True
    assert any("摘要字数" in item for item in result.guideline_findings)


def test_report_service_renders_guideline_findings_section(tmp_path):
    service = ReportService(directory=tmp_path)
    report = ProcessReport.create(
        source_document="source.docx",
        output_document="output.docx",
        scan=DocumentScanResult(source_path="source.docx", format="docx"),
        module_results=[],
        guideline_findings=["中文摘要字数不在 500-800 字范围内。"],
    )

    _, html_path = service.save(report)
    html = html_path.read_text(encoding="utf-8")

    assert "学校指南内容提示" in html
    assert "中文摘要字数不在 500-800 字范围内。" in html
```

- [ ] **Step 2: Run the targeted tests and verify they fail**

Run: `pytest E:/codex/geshixiugai/thesis_formatter/tests/test_preflight_service.py E:/codex/geshixiugai/thesis_formatter/tests/test_report_service.py -q`

Expected: FAIL because `guideline_findings` does not exist yet and no reporting section renders it.

- [ ] **Step 3: Add `guideline_findings` to the models and report rendering**

```python
# E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py
@dataclass
class PreflightResult:
    ...
    guideline_findings: list[str] = field(default_factory=list)


@dataclass
class ProcessReport:
    ...
    guideline_findings: list[str] = field(default_factory=list)

    @classmethod
    def create(..., guideline_findings: list[str] | None = None, ...):
        return cls(..., guideline_findings=guideline_findings or [], ...)
```

```python
# E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/report_service.py
guideline_findings = self._render_list(report.guideline_findings, "无")
...
<div class="card">
  <h2>学校指南内容提示</h2>
  {guideline_findings}
</div>
```

- [ ] **Step 4: Implement report-only content checks in preflight**

```python
# E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/preflight_service.py
from docx import Document


def validate(...):
    ...
    guideline_findings: list[str] = []
    if source and source.exists() and source.suffix.lower() == ".docx":
        detected_map = self.document_map_service.detect(source)
        guideline_findings.extend(self._collect_guideline_content_findings(source, detected_map))
    ...
    return PreflightResult(
        ...,
        guideline_findings=guideline_findings,
    )


def _collect_guideline_content_findings(self, source: Path, detected_map) -> list[str]:
    findings: list[str] = []
    document = Document(str(source))
    abstract_text = self._section_text(document, detected_map, "中文摘要")
    if abstract_text:
        count = len("".join(ch for ch in abstract_text if not ch.isspace()))
        if count < 500 or count > 800:
            findings.append(f"中文摘要字数不在 500-800 字范围内，当前约 {count} 字。")
    if "结论" not in "".join(section.label for section in detected_map.sections):
        findings.append("正文未识别到“结论及主要创新点”或展望类结束部分。")
    return findings


def _section_text(self, document, detected_map, label: str) -> str:
    for section in detected_map.sections:
        if section.label != label:
            continue
        parts = [
            document.paragraphs[index].text
            for index in range(section.start_paragraph, min(section.end_paragraph + 1, len(document.paragraphs)))
        ]
        return "\n".join(part for part in parts if part.strip())
    return ""
```

- [ ] **Step 5: Run the targeted tests and verify they pass**

Run: `pytest E:/codex/geshixiugai/thesis_formatter/tests/test_preflight_service.py E:/codex/geshixiugai/thesis_formatter/tests/test_report_service.py -q`

Expected: PASS, and the findings appear in HTML/JSON without blocking formatting runs.

- [ ] **Step 6: Commit**

```bash
git -C E:/codex/geshixiugai/thesis_formatter add src/thesis_formatter/models.py src/thesis_formatter/services/preflight_service.py src/thesis_formatter/services/report_service.py tests/test_preflight_service.py tests/test_report_service.py
git -C E:/codex/geshixiugai/thesis_formatter commit -m "feat: report content-only guideline findings"
```

### Task 4: Drive `WordCOMService` formatting behavior from the guideline source

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py`
- Modify: `E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/models.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py`

- [ ] **Step 1: Write failing tests for rule-driven formatting behavior**

```python
from thesis_formatter.models import FormattingSpec
from thesis_formatter.services.word_com_service import WordCOMService


def test_apply_style_descriptor_uses_guideline_body_spacing_not_hardcoded_value():
    service = WordCOMService()
    style = {"alignment": "justify", "line_spacing": 1.5, "space_after_pt": 0.0}
    paragraph = FakeWordParagraph("正文")

    service._apply_style_descriptor(paragraph.Range, style)

    assert paragraph.Range.ParagraphFormat.LineSpacingRule == 1


def test_collect_guideline_findings_from_processed_document_is_report_only():
    service = WordCOMService()
    spec = FormattingSpec.empty()
    records = [
        make_record(1, "摘要", style_name="标题 1"),
        make_record(2, "过短摘要"),
        make_record(3, "第一章 引言", style_name="标题 1"),
    ]

    findings = service._collect_guideline_findings_from_records(records, spec)

    assert any("摘要字数不在 500-800 字范围内" in item for item in findings)
```

- [ ] **Step 2: Run the Word service tests and verify they fail**

Run: `pytest E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service.py E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py -q`

Expected: FAIL because line spacing is still partially hardcoded and no record-level guideline findings helper exists.

- [ ] **Step 3: Refactor style application helpers to read the new rule fields**

```python
# E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py
def _apply_style_descriptor(self, target_range, descriptor: dict[str, Any]) -> None:
    paragraph_format = target_range.ParagraphFormat
    line_spacing = descriptor.get("line_spacing", 1.5)
    if isinstance(line_spacing, (int, float)) and line_spacing == 1.5:
        paragraph_format.LineSpacingRule = WD_LINE_SPACE_1PT5
    elif isinstance(line_spacing, (int, float)) and line_spacing > 10:
        paragraph_format.LineSpacingRule = WD_LINE_SPACE_EXACTLY
        paragraph_format.LineSpacing = float(line_spacing)
    elif isinstance(line_spacing, (int, float)):
        paragraph_format.LineSpacingRule = WD_LINE_SPACE_MULTIPLE
        paragraph_format.LineSpacing = float(line_spacing) * 12
```

```python
# E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py
def _table_note_descriptor(self, spec: FormattingSpec) -> dict[str, Any]:
    return spec.captions.get("table_note", spec.body_styles["body"])


def _footnote_descriptor(self, spec: FormattingSpec) -> dict[str, Any]:
    return spec.body_styles.get("footnote", spec.body_styles["body"])
```

- [ ] **Step 4: Add final-report-only guideline findings collection to `process_document`**

```python
# E:/codex/geshixiugai/thesis_formatter/src/thesis_formatter/services/word_com_service.py
def process_document(...):
    ...
    guideline_findings = self._collect_guideline_findings(document, spec, document_map=document_map)
    ...
    return ProcessReport.create(
        ...,
        unresolved_items=review_items,
        guideline_findings=guideline_findings,
        document_map=document_map,
    )


def _collect_guideline_findings(self, document, spec: FormattingSpec, *, document_map=None) -> list[str]:
    records = self._collect_paragraph_records(document)
    return self._collect_guideline_findings_from_records(records, spec, document_map=document_map)
```

- [ ] **Step 5: Run the Word service tests and verify they pass**

Run: `pytest E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service.py E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py -q`

Expected: PASS, with style behavior controlled by spec values and content findings emitted without text rewriting.

- [ ] **Step 6: Commit**

```bash
git -C E:/codex/geshixiugai/thesis_formatter add src/thesis_formatter/models.py src/thesis_formatter/services/word_com_service.py tests/test_word_com_service.py tests/test_word_com_service_formatting.py
git -C E:/codex/geshixiugai/thesis_formatter commit -m "feat: drive word formatting from guideline source"
```

### Task 5: Run full verification and sample regression checks

**Files:**
- Modify: `E:/codex/geshixiugai/thesis_formatter/output/reports/guide-extraction-comparison.md` (only if implementation findings require doc update)
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_models.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_rule_parser.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_preflight_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_report_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service.py`
- Test: `E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py`

- [ ] **Step 1: Run the focused test suite**

Run: `pytest E:/codex/geshixiugai/thesis_formatter/tests/test_models.py E:/codex/geshixiugai/thesis_formatter/tests/test_rule_parser.py E:/codex/geshixiugai/thesis_formatter/tests/test_preflight_service.py E:/codex/geshixiugai/thesis_formatter/tests/test_report_service.py E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service.py E:/codex/geshixiugai/thesis_formatter/tests/test_word_com_service_formatting.py -q`

Expected: PASS for all targeted tests.

- [ ] **Step 2: Run the full test suite**

Run: `pytest -q`

Expected: PASS with no newly introduced failures.

- [ ] **Step 3: Run compile verification**

Run: `python -m compileall E:/codex/geshixiugai/thesis_formatter/src`

Expected: compileall completes without syntax errors.

- [ ] **Step 4: Run one sample document smoke check**

Run:

```bash
$env:PYTHONUTF8='1'; @'
from pathlib import Path

from thesis_formatter.models import FormattingSpec
from thesis_formatter.services.word_com_service import WordCOMService

source = Path(r"E:/codex/geshixiugai/菜籽油热处理过程中甘油三酯的组学变化研究.docx")
output = Path(r"E:/codex/geshixiugai/thesis_formatter/output/doc/thesis-guideline-source-smoke.docx")

service = WordCOMService()
report = service.process_document(source, output, FormattingSpec.empty())
print(output)
print(report.guideline_findings)
'@ | python -
```

Expected:

- processing completes
- final report contains any content-only findings instead of rewriting those content sections
- formatting rules still apply to headings, margins, page numbering, captions, and references

- [ ] **Step 5: Commit**

```bash
git -C E:/codex/geshixiugai/thesis_formatter add .
git -C E:/codex/geshixiugai/thesis_formatter commit -m "test: verify guideline source integration"
```

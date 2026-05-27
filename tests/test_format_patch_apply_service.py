from pathlib import Path

from docx import Document
from docx.enum.text import WD_LINE_SPACING
from docx.shared import Cm, Pt

from thesis_formatter.services.format_patch_apply_service import FormatPatchApplyService
from thesis_formatter.services.format_diff_service import FormatDiffService
from thesis_formatter.services.format_snapshot_service import FormatSnapshotService


def test_apply_patches_writes_new_docx_and_preserves_source(tmp_path):
    source = Path(tmp_path) / "source.docx"
    output = Path(tmp_path) / "patched.docx"
    document = Document()
    run = document.add_paragraph().add_run("这是正文。")
    run.font.size = Pt(10.5)
    document.save(source)

    patch_plan = {
        "schema_version": "format-patch-plan-v1",
        "auto_fixable": [
            {
                "rule_id": "body_styles.body.font_size_pt",
                "target": "body",
                "property": "font_size_pt",
                "expected": 12.0,
                "actual": 10.5,
                "location": "paragraph 1",
            }
        ],
        "manual_review": [],
        "skipped": [],
    }

    changes = FormatPatchApplyService(prefer_word_com=False).apply_patches(source, output, patch_plan)

    assert output.exists()
    assert changes["schema_version"] == "format-changes-v1"
    assert changes["summary"]["applied"] == 1
    assert changes["changes"][0]["status"] == "applied"

    source_doc = Document(source)
    output_doc = Document(output)
    assert source_doc.paragraphs[0].runs[0].font.size.pt == 10.5
    assert output_doc.paragraphs[0].runs[0].font.size.pt == 12.0


def test_apply_patches_rejects_existing_output_docx(tmp_path):
    source = Path(tmp_path) / "source.docx"
    output = Path(tmp_path) / "patched.docx"
    document = Document()
    document.add_paragraph("source")
    document.save(source)
    existing = Document()
    existing.add_paragraph("existing output")
    existing.save(output)

    patch_plan = {"schema_version": "format-patch-plan-v1", "auto_fixable": []}

    try:
        FormatPatchApplyService(prefer_word_com=False).apply_patches(source, output, patch_plan)
    except ValueError as exc:
        assert "already exists" in str(exc)
    else:
        raise AssertionError("existing output path was not rejected")

    assert Document(output).paragraphs[0].text == "existing output"


def test_apply_patches_updates_section_margin_in_new_docx(tmp_path):
    source = Path(tmp_path) / "source.docx"
    output = Path(tmp_path) / "patched.docx"
    document = Document()
    document.sections[0].top_margin = Cm(3.0)
    document.add_paragraph("正文")
    document.save(source)

    patch_plan = {
        "schema_version": "format-patch-plan-v1",
        "auto_fixable": [
            {
                "rule_id": "page_setup.margins_cm.top",
                "target": "margins_cm",
                "property": "top",
                "expected": 2.5,
                "actual": 3.0,
                "location": "section 1",
            }
        ],
        "manual_review": [],
        "skipped": [],
    }

    changes = FormatPatchApplyService(prefer_word_com=False).apply_patches(source, output, patch_plan)

    assert changes["summary"]["applied"] == 1
    assert round(Document(source).sections[0].top_margin.cm, 2) == 3.0
    assert round(Document(output).sections[0].top_margin.cm, 2) == 2.5


def test_apply_patches_skips_imprecise_location(tmp_path):
    source = Path(tmp_path) / "source.docx"
    output = Path(tmp_path) / "patched.docx"
    document = Document()
    document.add_paragraph("正文")
    document.save(source)

    patch_plan = {
        "schema_version": "format-patch-plan-v1",
        "auto_fixable": [
            {
                "rule_id": "body_styles.body.font_size_pt",
                "target": "body",
                "property": "font_size_pt",
                "expected": 12.0,
                "actual": None,
                "location": "target body",
            }
        ],
        "manual_review": [],
        "skipped": [],
    }

    changes = FormatPatchApplyService(prefer_word_com=False).apply_patches(source, output, patch_plan)

    assert changes["summary"]["applied"] == 0
    assert changes["summary"]["skipped"] == 1
    assert changes["changes"][0]["status"] == "skipped"


def test_apply_patches_reduces_sample_audit_failures(tmp_path):
    source = Path(tmp_path) / "source.docx"
    output = Path(tmp_path) / "patched.docx"
    document = Document()
    run = document.add_paragraph().add_run("这是正文。")
    run.font.size = Pt(10.5)
    document.save(source)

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
                "source": "test",
            }
        ],
    }
    snapshot_service = FormatSnapshotService(prefer_word_com=False)
    diff_service = FormatDiffService()
    before = diff_service.diff(rules, snapshot_service.snapshot_docx(source))
    assert before["summary"]["failed"] == 1

    patch_plan = {
        "schema_version": "format-patch-plan-v1",
        "auto_fixable": [before["findings"][0]],
        "manual_review": [],
        "skipped": [],
    }
    FormatPatchApplyService(prefer_word_com=False).apply_patches(source, output, patch_plan)

    after = diff_service.diff(rules, snapshot_service.snapshot_docx(output))
    assert after["summary"]["failed"] == 0
    assert after["summary"]["passed"] == 1


def test_python_docx_fallback_writes_exact_point_line_spacing(tmp_path):
    source = Path(tmp_path) / "source.docx"
    output = Path(tmp_path) / "patched.docx"
    document = Document()
    document.add_paragraph("摘要正文")
    document.save(source)

    patch_plan = {
        "schema_version": "format-patch-plan-v1",
        "auto_fixable": [
            {
                "rule_id": "body_styles.abstract.line_spacing",
                "target": "abstract",
                "property": "line_spacing",
                "expected": 20.0,
                "actual": 1.5,
                "location": "paragraph 1",
            }
        ],
        "manual_review": [],
        "skipped": [],
    }

    FormatPatchApplyService(prefer_word_com=False).apply_patches(source, output, patch_plan)

    paragraph_format = Document(output).paragraphs[0].paragraph_format
    assert paragraph_format.line_spacing_rule == WD_LINE_SPACING.EXACTLY
    assert paragraph_format.line_spacing.pt == 20.0

    snapshot = FormatSnapshotService(prefer_word_com=False).snapshot_docx(output)
    assert snapshot["paragraphs"][0]["line_spacing"] == 20.0

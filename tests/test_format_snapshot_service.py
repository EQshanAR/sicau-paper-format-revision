from pathlib import Path

from docx import Document
from docx.enum.text import WD_LINE_SPACING
from docx.shared import Pt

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


def test_ooxml_snapshot_includes_section_margin_values(tmp_path):
    path = Path(tmp_path) / "margins.docx"
    document = Document()
    section = document.sections[0]
    section.top_margin = 914400  # 1 inch, in EMU
    section.left_margin = 914400
    document.add_paragraph("正文")
    document.save(path)

    snapshot = FormatSnapshotService(prefer_word_com=False).snapshot_docx(path)

    margins = snapshot["sections"][0]["page_setup"]["margins_cm"]
    assert margins["top"] == 2.54
    assert margins["left"] == 2.54


def test_line_spacing_normalization_matches_formatting_spec_semantics():
    service = FormatSnapshotService(prefer_word_com=False)

    assert service._normalize_line_spacing(0, 12.0) == 1.0
    assert service._normalize_line_spacing(1, 18.0) == 1.5
    assert service._normalize_line_spacing(2, 24.0) == 2.0
    assert service._normalize_line_spacing(4, 20.0) == 20.0


def test_ooxml_snapshot_reads_direct_run_font_size(tmp_path):
    path = Path(tmp_path) / "font-size.docx"
    document = Document()
    run = document.add_paragraph().add_run("正文")
    run.font.size = Pt(12)
    document.save(path)

    snapshot = FormatSnapshotService(prefer_word_com=False).snapshot_docx(path)

    assert snapshot["paragraphs"][0]["font_size_pt"] == 12.0


def test_ooxml_snapshot_does_not_report_large_multiple_spacing_as_exact_points(tmp_path):
    path = Path(tmp_path) / "bad-multiple-spacing.docx"
    document = Document()
    paragraph = document.add_paragraph("摘要正文")
    paragraph.paragraph_format.line_spacing = 20.0
    document.save(path)

    reloaded = Document(path)
    assert reloaded.paragraphs[0].paragraph_format.line_spacing_rule == WD_LINE_SPACING.MULTIPLE

    snapshot = FormatSnapshotService(prefer_word_com=False).snapshot_docx(path)

    assert snapshot["paragraphs"][0]["line_spacing"] == "multiple:20.0"

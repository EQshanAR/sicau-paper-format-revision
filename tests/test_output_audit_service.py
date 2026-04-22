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

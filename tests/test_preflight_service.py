from thesis_formatter.models import DependencyStatus, EnvironmentStatus
from thesis_formatter.services.preflight_service import PreflightService
from docx import Document


class DummyEnvironmentService:
    def __init__(self, backend_name: str = "word-com", tesseract: bool = True, poppler: bool = True) -> None:
        self._environment = EnvironmentStatus(
            backend_name=backend_name,
            dependencies=[
                DependencyStatus("word_com", "Word COM", backend_name == "word-com", "word"),
                DependencyStatus("python_docx", "python-docx", True, "fallback"),
                DependencyStatus("tesseract", "Tesseract OCR", tesseract, "ocr"),
                DependencyStatus("poppler", "Poppler", poppler, "pdf"),
                DependencyStatus("ocr_languages", "OCR languages", tesseract, "langs"),
            ],
        )

    def collect(self) -> EnvironmentStatus:
        return self._environment


def test_preflight_rejects_missing_rule_text(tmp_path):
    source = tmp_path / "sample.docx"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "sample_out.docx"
    service = PreflightService(environment_service=DummyEnvironmentService())
    result = service.validate(str(source), str(output), "")
    assert not result.ready
    assert "No extracted formatting rules are available." in result.issues[0]


def test_preflight_requires_word_com_for_doc(tmp_path):
    source = tmp_path / "sample.doc"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "sample_out.docx"
    service = PreflightService(environment_service=DummyEnvironmentService(backend_name="python-docx"))
    result = service.validate(str(source), str(output), "body text")
    assert not result.ready
    assert any("DOC files require the Word COM backend." == item for item in result.issues)


def test_preflight_warns_when_image_rules_lack_ocr(tmp_path):
    source = tmp_path / "sample.docx"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "sample_out.docx"
    rule = tmp_path / "rules.png"
    rule.write_text("x", encoding="utf-8")
    service = PreflightService(environment_service=DummyEnvironmentService(tesseract=False))
    result = service.validate(str(source), str(output), "rule text", str(rule))
    assert result.ready
    assert not any("Image rule files require Tesseract OCR." == item for item in result.issues)


def test_preflight_blocks_image_rules_without_tesseract_when_no_rules_are_extracted(tmp_path):
    source = tmp_path / "sample.docx"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "sample_out.docx"
    rule = tmp_path / "rules.png"
    rule.write_text("x", encoding="utf-8")
    service = PreflightService(environment_service=DummyEnvironmentService(tesseract=False))
    result = service.validate(str(source), str(output), "", str(rule))

    assert not result.ready
    assert any("Image rule files require Tesseract OCR." == item for item in result.issues)
    assert [item.key for item in result.blocking_dependencies] == ["tesseract"]


def test_preflight_skips_pdf_ocr_warnings_when_rules_are_already_extracted(tmp_path):
    source = tmp_path / "sample.docx"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "sample_out.docx"
    rule = tmp_path / "rules.pdf"
    rule.write_text("x", encoding="utf-8")
    service = PreflightService(environment_service=DummyEnvironmentService(tesseract=False, poppler=False))
    result = service.validate(str(source), str(output), "已有规则文本", str(rule))
    assert result.ready
    assert not any("Scanned PDF rules need Poppler for rendering." == item for item in result.warnings)
    assert not any("Scanned PDF rules need Tesseract OCR when no text layer is present." == item for item in result.warnings)


def test_preflight_blocks_pdf_rules_without_poppler_when_no_rules_are_extracted(tmp_path):
    source = tmp_path / "sample.docx"
    source.write_text("x", encoding="utf-8")
    output = tmp_path / "sample_out.docx"
    rule = tmp_path / "rules.pdf"
    rule.write_text("x", encoding="utf-8")
    service = PreflightService(environment_service=DummyEnvironmentService(tesseract=True, poppler=False))
    result = service.validate(str(source), str(output), "", str(rule))

    assert not result.ready
    assert any("Scanned PDF rules require Poppler for rendering." == item for item in result.issues)
    assert [item.key for item in result.blocking_dependencies] == ["poppler"]


def test_preflight_attaches_detected_map_and_missing_section_warnings(tmp_path):
    source = tmp_path / "sample.docx"
    output = tmp_path / "sample_out.docx"
    doc = Document()
    doc.add_paragraph("摘 要")
    doc.add_paragraph("这是摘要。")
    doc.add_paragraph("1. 引言", style="Heading 1")
    doc.add_paragraph("正文。")
    doc.save(source)

    service = PreflightService(environment_service=DummyEnvironmentService())
    result = service.validate(str(source), str(output), "学校指南规则")

    assert result.ready
    assert result.detected_map is not None
    assert any("参考文献" in item for item in result.warnings)


def test_preflight_warns_about_high_risk_sections_for_blind_review(tmp_path):
    source = tmp_path / "blind_sample.docx"
    output = tmp_path / "blind_sample_out.docx"
    doc = Document()
    doc.add_paragraph("摘 要")
    doc.add_paragraph("这是摘要。")
    doc.add_paragraph("1. 引言", style="Heading 1")
    doc.add_paragraph("正文。")
    doc.add_paragraph("致谢")
    doc.add_paragraph("感谢导师。")
    doc.add_paragraph("作者简历")
    doc.add_paragraph("张三。")
    doc.save(source)

    service = PreflightService(environment_service=DummyEnvironmentService())
    result = service.validate(str(source), str(output), "学校指南规则", output_variant="blind-review")

    assert result.ready
    assert any("致谢" in item for item in result.warnings)
    assert any("作者简历" in item for item in result.warnings)


def test_preflight_reports_content_findings_without_blocking_format_only_run(tmp_path):
    source = tmp_path / "content_sample.docx"
    output = tmp_path / "content_sample_out.docx"
    doc = Document()
    doc.add_paragraph("摘要")
    doc.add_paragraph("过短摘要。")
    doc.add_paragraph("1. 引言", style="Heading 1")
    doc.add_paragraph("正文内容。")
    doc.add_paragraph("参考文献")
    doc.add_paragraph("[1] 示例文献。")
    doc.save(source)

    service = PreflightService(environment_service=DummyEnvironmentService())
    result = service.validate(str(source), str(output), "学校指南规则")

    assert result.ready is True
    assert any("摘要字数" in item for item in result.guideline_findings)
    assert any("结论及主要创新点" in item for item in result.guideline_findings)

from thesis_formatter.models import DetectedSection, DocumentMap, DocumentScanResult, ModuleResult, ProcessReport
from thesis_formatter.services.report_service import ReportService


def test_report_service_writes_json_and_html(tmp_path):
    service = ReportService(directory=tmp_path)
    report = ProcessReport.create(
        source_document="source.docx",
        output_document="output.docx",
        scan=DocumentScanResult(source_path="source.docx", format="docx"),
        module_results=[
            ModuleResult(
                module_name="页面与分节",
                status="completed",
                summary="已应用学校指南要求的页面设置。",
                preview_pdf="preview.pdf",
                changes=["A4 纸张", "页边距 2.5/2.5/3.0/3.0 cm"],
            )
        ],
        output_variant="blind-review",
        warnings=["warn"],
        needs_review=["review"],
        confirmed_modules=["页面与分节"],
        anonymization_actions=["移除文档作者属性"],
        blocking_issues=["目录尚未检测到字段"],
        unresolved_items=["请人工核对答辩委员会名单是否已匿名"],
        guideline_findings=["中文摘要字数不在 500-800 字范围内，当前约 240 字。"],
        document_map=DocumentMap(
            sections=[
                DetectedSection(
                    key="cover",
                    label="封面",
                    start_paragraph=0,
                    end_paragraph=5,
                    confidence=0.98,
                )
            ]
        ),
    )
    json_path, html_path = service.save(report)

    assert json_path.exists()
    assert html_path.exists()

    html = html_path.read_text(encoding="utf-8")
    payload = json_path.read_text(encoding="utf-8")
    assert "页面与分节" in html
    assert "移除文档作者属性" in html
    assert "封面" in html
    assert "学校指南内容提示" in html
    assert "中文摘要字数不在 500-800 字范围内" in html
    assert "blind-review" in payload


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

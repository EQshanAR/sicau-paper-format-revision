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


def test_render_markdown_escapes_html_and_table_breaks():
    audit = {
        "schema_version": "format-audit-v1",
        "summary": {"total": 1, "passed": 0, "failed": 1, "needs_review": 0},
        "findings": [
            {
                "rule_id": "body.<script>",
                "target": "body",
                "property": "font_size_pt",
                "expected": "12|pt",
                "actual": "<script>alert(1)</script>",
                "status": "fail",
                "severity": "error",
                "location": "paragraph 1",
                "evidence": "bad\nvalue",
            }
        ],
    }

    markdown = FormatAuditReportService().render_markdown(audit)

    assert "<script>" not in markdown
    assert "&lt;script&gt;" in markdown
    assert "12\\|pt" in markdown
    assert "bad<br>value" in markdown

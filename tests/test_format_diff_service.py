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


def test_diff_does_not_treat_toc_as_body():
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
        "paragraphs": [{"index": 1, "text": "目录", "font_size_pt": 10.5}],
    }

    audit = FormatDiffService().diff(rules, snapshot)

    assert audit["summary"]["failed"] == 0
    assert audit["summary"]["needs_review"] == 1
    assert audit["findings"][0]["location"] == "target body"


def test_diff_compares_page_margin_rules_from_sections():
    rules = {
        "schema_version": "format-rules-v1",
        "rules": [
            {
                "rule_id": "page_setup.margins_cm.top",
                "category": "page_setup",
                "target": "margins_cm",
                "property": "top",
                "expected": 2.5,
                "severity": "error",
                "source": "FormattingSpec",
            }
        ],
    }
    snapshot = {
        "schema_version": "format-snapshot-v1",
        "paragraphs": [],
        "sections": [{"index": 1, "page_setup": {"margins_cm": {"top": 2.54}}}],
    }

    audit = FormatDiffService().diff(rules, snapshot)

    assert audit["summary"]["failed"] == 1
    assert audit["findings"][0]["location"] == "section 1"
    assert audit["findings"][0]["actual"] == 2.54


def test_diff_ignores_toc_rows_when_inferring_content_roles():
    rules = {
        "schema_version": "format-rules-v1",
        "rules": [
            {
                "rule_id": "references.font_size_pt",
                "category": "references",
                "target": "references",
                "property": "font_size_pt",
                "expected": 10.5,
                "severity": "error",
                "source": "FormattingSpec",
            },
            {
                "rule_id": "body_styles.body.font_size_pt",
                "category": "body_styles",
                "target": "body",
                "property": "font_size_pt",
                "expected": 12.0,
                "severity": "error",
                "source": "FormattingSpec",
            },
        ],
    }
    snapshot = {
        "schema_version": "format-snapshot-v1",
        "paragraphs": [
            {"index": 1, "text": "目录", "font_size_pt": 12.0},
            {"index": 2, "text": "摘要\tI", "font_size_pt": 12.0},
            {"index": 3, "text": "第一章 引言\t1", "font_size_pt": 12.0},
            {"index": 4, "text": "参考文献\t21", "font_size_pt": 12.0},
            {"index": 5, "text": "摘要", "font_size_pt": 12.0},
            {"index": 6, "text": "这是摘要正文。", "font_size_pt": 12.0},
            {"index": 7, "text": "第一章 引言", "font_size_pt": 16.0},
            {"index": 8, "text": "这是正文。", "font_size_pt": 12.0},
            {"index": 9, "text": "参考文献", "font_size_pt": 16.0},
            {"index": 10, "text": "[1] Zhang. Title.", "font_size_pt": 10.5},
        ],
    }

    audit = FormatDiffService().diff(rules, snapshot)
    reference_findings = [finding for finding in audit["findings"] if finding["target"] == "references"]
    body_findings = [finding for finding in audit["findings"] if finding["target"] == "body"]

    assert {finding["location"] for finding in reference_findings} == {"paragraph 9", "paragraph 10"}
    assert {finding["location"] for finding in body_findings} == {"paragraph 8"}

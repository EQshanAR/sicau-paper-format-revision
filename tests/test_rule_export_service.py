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

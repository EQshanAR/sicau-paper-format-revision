from thesis_formatter.services.format_patch_plan_service import FormatPatchPlanService


def test_patch_plan_classifies_safe_paragraph_style_fixes():
    audit = {
        "schema_version": "format-audit-v1",
        "findings": [
            {
                "rule_id": "body_styles.body.font_size_pt",
                "target": "body",
                "property": "font_size_pt",
                "expected": 12.0,
                "actual": 10.5,
                "status": "fail",
                "severity": "error",
                "location": "paragraph 8",
            },
            {
                "rule_id": "toc.levels",
                "target": "toc",
                "property": "levels",
                "expected": 3,
                "actual": None,
                "status": "review",
                "severity": "review",
                "location": "document",
            },
        ],
    }

    plan = FormatPatchPlanService().build_patch_plan(audit)

    assert plan["schema_version"] == "format-patch-plan-v1"
    assert plan["auto_fixable"][0]["rule_id"] == "body_styles.body.font_size_pt"
    assert plan["manual_review"][0]["rule_id"] == "toc.levels"


def test_patch_plan_skips_passed_findings():
    audit = {
        "schema_version": "format-audit-v1",
        "findings": [
            {
                "rule_id": "page_setup.margins_cm.top",
                "status": "pass",
                "target": "document",
                "property": "top_margin_cm",
            }
        ],
    }

    plan = FormatPatchPlanService().build_patch_plan(audit)

    assert plan["auto_fixable"] == []
    assert plan["manual_review"] == []
    assert plan["skipped"][0]["reason"] == "already_passed"


def test_patch_plan_classifies_page_margin_rule_ids_as_safe():
    audit = {
        "schema_version": "format-audit-v1",
        "findings": [
            {
                "rule_id": "page_setup.margins_cm.top",
                "status": "fail",
                "target": "margins_cm",
                "property": "top",
                "expected": 2.5,
                "actual": 2.0,
                "location": "section 1",
            }
        ],
    }

    plan = FormatPatchPlanService().build_patch_plan(audit)

    assert plan["auto_fixable"][0]["rule_id"] == "page_setup.margins_cm.top"
    assert plan["auto_fixable"][0]["reason"] == "safe_format_property"
    assert plan["manual_review"] == []

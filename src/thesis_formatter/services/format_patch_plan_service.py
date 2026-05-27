from __future__ import annotations

from typing import Any


FORMAT_PATCH_PLAN_SCHEMA_VERSION = "format-patch-plan-v1"

_AUTO_FIXABLE_PROPERTIES = {
    "font_name",
    "font_name_ascii",
    "font_name_far_east",
    "font_size_pt",
    "bold",
    "alignment",
    "line_spacing",
    "space_before_pt",
    "space_after_pt",
    "first_line_chars",
    "left_indent_pt",
    "hanging_indent_chars",
}

_PAGE_MARGIN_RULE_PREFIX = "page_setup.margins_cm."


class FormatPatchPlanService:
    def build_patch_plan(self, audit: dict[str, object]) -> dict[str, object]:
        plan: dict[str, object] = {
            "schema_version": FORMAT_PATCH_PLAN_SCHEMA_VERSION,
            "auto_fixable": [],
            "manual_review": [],
            "skipped": [],
        }

        auto_fixable = plan["auto_fixable"]
        manual_review = plan["manual_review"]
        skipped = plan["skipped"]
        assert isinstance(auto_fixable, list)
        assert isinstance(manual_review, list)
        assert isinstance(skipped, list)

        for finding in self._findings(audit):
            status = self._text(finding.get("status")).lower()

            if status == "pass":
                skipped.append(self._with_reason(finding, "already_passed"))
                continue

            if self._is_safe_auto_fix(finding):
                if status == "review" and not self._has_precise_review_context(finding):
                    manual_review.append(
                        self._with_reason(finding, "review_requires_precise_location_and_actual")
                    )
                    continue
                auto_fixable.append(self._with_reason(finding, "safe_format_property"))
                continue

            manual_review.append(self._with_reason(finding, self._manual_review_reason(finding)))

        return plan

    @staticmethod
    def _findings(audit: dict[str, object]) -> list[dict[str, Any]]:
        findings = audit.get("findings")
        if not isinstance(findings, list):
            return []
        return [finding for finding in findings if isinstance(finding, dict)]

    def _is_safe_auto_fix(self, finding: dict[str, Any]) -> bool:
        property_name = self._text(finding.get("property"))
        rule_id = self._text(finding.get("rule_id"))
        return property_name in _AUTO_FIXABLE_PROPERTIES or rule_id.startswith(_PAGE_MARGIN_RULE_PREFIX)

    def _manual_review_reason(self, finding: dict[str, Any]) -> str:
        rule_id = self._text(finding.get("rule_id")).lower()
        target = self._text(finding.get("target")).lower()
        property_name = self._text(finding.get("property")).lower()
        combined = " ".join([rule_id, target, property_name])

        if "toc" in combined or "table_of_contents" in combined:
            return "toc_generation_requires_manual_review"
        if "caption" in combined and ("position" in combined or "relative" in combined):
            return "caption_position_requires_manual_review"
        if "section" in combined and "order" in combined:
            return "semantic_section_order_requires_manual_review"
        if "page" in combined and "number" in combined and "restart" in combined:
            return "page_number_restart_requires_manual_review"
        if "field" in combined or "citation" in combined or "cite" in combined:
            return "content_judgment_required"
        if "reference" in combined and property_name not in _AUTO_FIXABLE_PROPERTIES:
            return "reference_content_requires_manual_review"
        return "not_safe_to_auto_fix"

    def _has_precise_review_context(self, finding: dict[str, Any]) -> bool:
        actual = finding.get("actual")
        location = self._text(finding.get("location")).strip().lower()
        if actual is None or not location:
            return False
        return location != "document" and "unknown" not in location and not location.startswith("target ")

    @staticmethod
    def _with_reason(finding: dict[str, Any], reason: str) -> dict[str, object]:
        classified = dict(finding)
        classified["reason"] = reason
        return classified

    @staticmethod
    def _text(value: object) -> str:
        if value is None:
            return ""
        return str(value)


__all__ = ["FORMAT_PATCH_PLAN_SCHEMA_VERSION", "FormatPatchPlanService"]

from __future__ import annotations

import re
from typing import Any


FORMAT_AUDIT_SCHEMA_VERSION = "format-audit-v1"
_MISSING = object()
_NUMERIC_TOLERANCE = 0.01
_CHINESE_CHAPTER_HEADING = re.compile(r"^第[一二三四五六七八九十百千万零〇0-9]+[章节篇]\b")
_REFERENCE_NUMBER = re.compile(r"^\[\d+\]")
_PAGE_MARGIN_RULE_PREFIX = "page_setup.margins_cm."
_STRUCTURAL_TITLES = {
    "目录": "toc",
    "table of contents": "toc",
    "封面": "front_matter",
    "中文题名页": "front_matter",
    "英文题名页": "front_matter",
    "独创性及使用授权声明": "front_matter",
    "学位论文答辩委员会名单": "front_matter",
    "符号说明": "front_matter",
    "致谢": "acknowledgements",
    "附录": "appendix",
    "作者简历": "front_matter",
}


class FormatDiffService:
    def diff(self, rules_payload: dict[str, object], snapshot: dict[str, object]) -> dict[str, object]:
        paragraphs = self._paragraphs(snapshot)
        paragraphs_by_role = self._paragraphs_by_role(paragraphs)
        findings: list[dict[str, object]] = []

        for rule in self._rules(rules_payload):
            if self._is_page_margin_rule(rule):
                findings.extend(self._diff_page_margin_rule(rule, snapshot))
                continue

            target = self._text(rule.get("target"))
            property_name = self._text(rule.get("property"))
            matching_paragraphs = paragraphs_by_role.get(target, [])

            if not matching_paragraphs:
                findings.append(self._review_finding(rule, actual=None, location=f"target {target}"))
                continue

            for paragraph in matching_paragraphs:
                location = self._paragraph_location(paragraph)
                actual = paragraph.get(property_name, _MISSING)
                if actual is _MISSING or actual is None:
                    findings.append(self._review_finding(rule, actual=None, location=location))
                    continue

                expected = rule.get("expected")
                status = "pass" if self._matches(expected, actual) else "fail"
                findings.append(
                    {
                        "rule_id": self._text(rule.get("rule_id")),
                        "target": target,
                        "property": property_name,
                        "expected": expected,
                        "actual": actual,
                        "status": status,
                        "severity": self._severity(rule),
                        "location": location,
                        "evidence": self._evidence(property_name, expected, actual),
                    }
                )

        return {
            "schema_version": FORMAT_AUDIT_SCHEMA_VERSION,
            "summary": self._summary(findings),
            "findings": findings,
        }

    @staticmethod
    def _rules(rules_payload: dict[str, object]) -> list[dict[str, Any]]:
        rules = rules_payload.get("rules")
        if not isinstance(rules, list):
            return []
        return [rule for rule in rules if isinstance(rule, dict)]

    @staticmethod
    def _paragraphs(snapshot: dict[str, object]) -> list[dict[str, Any]]:
        paragraphs = snapshot.get("paragraphs")
        if not isinstance(paragraphs, list):
            return []
        return [paragraph for paragraph in paragraphs if isinstance(paragraph, dict)]

    def _paragraphs_by_role(self, paragraphs: list[dict[str, Any]]) -> dict[str, list[dict[str, Any]]]:
        by_role: dict[str, list[dict[str, Any]]] = {}
        in_references = False
        in_toc = False
        current_content_role: str | None = None

        for paragraph in paragraphs:
            role = self._paragraph_role(paragraph, in_references, in_toc, current_content_role)
            by_role.setdefault(role, []).append(paragraph)
            if role == "toc":
                in_toc = True
                current_content_role = None
            elif in_toc and role not in {"toc_row", "unknown"}:
                in_toc = False

            if not in_toc and role == "references":
                in_references = True
                current_content_role = "references"
            elif role in {"abstract", "english_abstract"}:
                current_content_role = role
            elif role in {"heading_1", "toc", "front_matter", "acknowledgements", "appendix"}:
                current_content_role = None

        return by_role

    def _paragraph_role(
        self,
        paragraph: dict[str, Any],
        in_references: bool,
        in_toc: bool,
        current_content_role: str | None,
    ) -> str:
        logical_role = paragraph.get("logical_role")
        if isinstance(logical_role, str) and logical_role.strip():
            return logical_role.strip()

        text = self._text(paragraph.get("text")).strip()
        style = self._text(paragraph.get("style_name") or paragraph.get("style"))
        lowered_text = text.lower()

        if not text:
            return "unknown"
        if in_toc and self._looks_like_toc_row(text):
            return "toc_row"
        if text in _STRUCTURAL_TITLES:
            return _STRUCTURAL_TITLES[text]
        if lowered_text in _STRUCTURAL_TITLES:
            return _STRUCTURAL_TITLES[lowered_text]
        if text.startswith(("摘要", "关键词")):
            return "abstract"
        if text.startswith(("Abstract", "Keywords")):
            return "english_abstract"
        if self._starts_references_section(paragraph):
            return "references"
        if self._is_heading_1(text, style):
            return "heading_1"
        if in_references or _REFERENCE_NUMBER.match(text):
            return "references"
        if current_content_role in {"abstract", "english_abstract"}:
            return current_content_role
        return "body"

    @staticmethod
    def _is_heading_1(text: str, style: str) -> bool:
        normalized_style = style.lower()
        return "标题 1" in style or "heading 1" in normalized_style or bool(_CHINESE_CHAPTER_HEADING.match(text))

    @staticmethod
    def _starts_references_section(paragraph: dict[str, Any]) -> bool:
        text = FormatDiffService._text(paragraph.get("text")).strip()
        return text.startswith(("参考文献", "References"))

    @staticmethod
    def _looks_like_toc_row(text: str) -> bool:
        if "\t" not in text:
            return False
        title, page = text.rsplit("\t", 1)
        if not title.strip() or not page.strip():
            return False
        return bool(re.fullmatch(r"[ivxlcdmIVXLCDM一二三四五六七八九十百千万零〇0-9]+", page.strip()))

    def _diff_page_margin_rule(
        self,
        rule: dict[str, Any],
        snapshot: dict[str, object],
    ) -> list[dict[str, object]]:
        sections = self._sections(snapshot)
        property_name = self._text(rule.get("property"))
        if not sections:
            return [self._review_finding(rule, actual=None, location="document")]

        findings: list[dict[str, object]] = []
        for section in sections:
            actual = self._section_margin(section, property_name)
            location = self._section_location(section)
            if actual is _MISSING or actual is None:
                findings.append(self._review_finding(rule, actual=None, location=location))
                continue
            expected = rule.get("expected")
            status = "pass" if self._matches(expected, actual) else "fail"
            findings.append(
                {
                    "rule_id": self._text(rule.get("rule_id")),
                    "target": self._text(rule.get("target")),
                    "property": property_name,
                    "expected": expected,
                    "actual": actual,
                    "status": status,
                    "severity": self._severity(rule),
                    "location": location,
                    "evidence": self._evidence(property_name, expected, actual),
                }
            )
        return findings

    @staticmethod
    def _is_page_margin_rule(rule: dict[str, Any]) -> bool:
        return FormatDiffService._text(rule.get("rule_id")).startswith(_PAGE_MARGIN_RULE_PREFIX)

    @staticmethod
    def _sections(snapshot: dict[str, object]) -> list[dict[str, Any]]:
        sections = snapshot.get("sections")
        if not isinstance(sections, list):
            return []
        return [section for section in sections if isinstance(section, dict)]

    @staticmethod
    def _section_margin(section: dict[str, Any], property_name: str) -> object:
        page_setup = section.get("page_setup")
        if not isinstance(page_setup, dict):
            return _MISSING
        margins = page_setup.get("margins_cm")
        if not isinstance(margins, dict):
            return _MISSING
        return margins.get(property_name, _MISSING)

    @staticmethod
    def _section_location(section: dict[str, Any]) -> str:
        index = section.get("index")
        if index is None:
            return "section unknown"
        return f"section {index}"

    def _review_finding(
        self,
        rule: dict[str, Any],
        *,
        actual: object,
        location: str,
    ) -> dict[str, object]:
        property_name = self._text(rule.get("property"))
        expected = rule.get("expected")
        return {
            "rule_id": self._text(rule.get("rule_id")),
            "target": self._text(rule.get("target")),
            "property": property_name,
            "expected": expected,
            "actual": actual,
            "status": "review",
            "severity": self._severity(rule),
            "location": location,
            "evidence": self._review_evidence(property_name, expected),
        }

    @staticmethod
    def _matches(expected: object, actual: object) -> bool:
        if FormatDiffService._is_number(expected) and FormatDiffService._is_number(actual):
            return abs(float(expected) - float(actual)) <= _NUMERIC_TOLERANCE
        return expected == actual

    @staticmethod
    def _is_number(value: object) -> bool:
        return isinstance(value, (int, float)) and not isinstance(value, bool)

    @staticmethod
    def _summary(findings: list[dict[str, object]]) -> dict[str, int]:
        passed = sum(1 for finding in findings if finding.get("status") == "pass")
        failed = sum(1 for finding in findings if finding.get("status") == "fail")
        needs_review = sum(1 for finding in findings if finding.get("status") == "review")
        return {
            "total": len(findings),
            "passed": passed,
            "failed": failed,
            "needs_review": needs_review,
        }

    @staticmethod
    def _paragraph_location(paragraph: dict[str, Any]) -> str:
        index = paragraph.get("index")
        if index is None:
            return "paragraph unknown"
        return f"paragraph {index}"

    @staticmethod
    def _severity(rule: dict[str, Any]) -> str:
        severity = rule.get("severity")
        if isinstance(severity, str) and severity:
            return severity
        return "review"

    @staticmethod
    def _evidence(property_name: str, expected: object, actual: object) -> str:
        return f"Expected {property_name}={expected}; actual={actual}."

    @staticmethod
    def _review_evidence(property_name: str, expected: object) -> str:
        return f"Expected {property_name}={expected}; actual unavailable."

    @staticmethod
    def _text(value: object) -> str:
        if value is None:
            return ""
        return str(value)


__all__ = ["FormatDiffService"]

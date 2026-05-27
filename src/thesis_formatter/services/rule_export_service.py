from __future__ import annotations

from dataclasses import dataclass
import json
from typing import Any, Iterable

from thesis_formatter.models import FormattingSpec


SCHEMA_VERSION = "format-rules-v1"
SOURCE_NAME = "FormattingSpec"

_ERROR_CATEGORIES = {"page_setup", "title_styles", "body_styles", "references"}
_REVIEW_CATEGORIES = {
    "blind_review_rules",
    "content_rules",
    "document_structure",
    "generated_sections",
    "output_variant",
}


@dataclass(frozen=True)
class RuleItem:
    rule_id: str
    category: str
    target: str
    property_name: str
    expected: Any
    severity: str
    source: str = SOURCE_NAME

    def to_dict(self) -> dict[str, object]:
        return {
            "rule_id": self.rule_id,
            "category": self.category,
            "target": self.target,
            "property": self.property_name,
            "expected": self.expected,
            "severity": self.severity,
            "source": self.source,
        }


class RuleExportService:
    def export_rule_items(self, spec: FormattingSpec) -> list[dict[str, object]]:
        rules = [
            RuleItem(
                rule_id=".".join(path),
                category=path[0],
                target=self._target_for(path),
                property_name=path[-1],
                expected=expected,
                severity=self._severity_for(path),
            )
            for path, expected in self._iter_rule_paths(self._normalized_spec_dict(spec))
        ]
        return [rule.to_dict() for rule in rules]

    def export_jsonable(self, spec: FormattingSpec) -> dict[str, object]:
        return {
            "schema_version": SCHEMA_VERSION,
            "source": SOURCE_NAME,
            "rules": self.export_rule_items(spec),
        }

    def render_markdown(self, spec: FormattingSpec) -> str:
        lines = [
            "| Rule ID | Target | Property | Expected | Severity | Source |",
            "| --- | --- | --- | --- | --- | --- |",
        ]
        for item in self.export_rule_items(spec):
            lines.append(
                "| {rule_id} | {target} | {property_name} | {expected} | {severity} | {source} |".format(
                    rule_id=self._markdown_cell(item["rule_id"]),
                    target=self._markdown_cell(item["target"]),
                    property_name=self._markdown_cell(item["property"]),
                    expected=self._markdown_cell(self._format_expected(item["expected"])),
                    severity=self._markdown_cell(item["severity"]),
                    source=self._markdown_cell(item["source"]),
                )
            )
        return "\n".join(lines) + "\n"

    def _normalized_spec_dict(self, spec: FormattingSpec) -> dict[str, Any]:
        data = spec.to_dict()
        references = data.get("references")
        if isinstance(references, dict) and "hanging_indent_chars" not in references:
            hanging_indent_cm = references.get("hanging_indent_cm")
            if isinstance(hanging_indent_cm, (int, float)):
                references["hanging_indent_chars"] = round(float(hanging_indent_cm) / 0.37, 2)
        return data

    def _iter_rule_paths(self, data: dict[str, Any]) -> Iterable[tuple[list[str], object]]:
        yield from self._flatten_dict([], data)

    def _flatten_dict(self, prefix: list[str], data: dict[Any, Any]) -> Iterable[tuple[list[str], object]]:
        for raw_key in sorted(data, key=lambda key: str(key)):
            key = str(raw_key)
            value = data[raw_key]
            path = [*prefix, key]
            if isinstance(value, dict):
                if value:
                    yield from self._flatten_dict(path, value)
                continue
            if self._is_exportable_expected(value):
                yield path, value

    @staticmethod
    def _is_exportable_expected(value: object) -> bool:
        return value is None or isinstance(value, (str, int, float, bool, list))

    @staticmethod
    def _target_for(path: list[str]) -> str:
        if len(path) >= 3:
            return path[-2]
        return path[0]

    @staticmethod
    def _severity_for(path: list[str]) -> str:
        category = path[0]
        if category in _REVIEW_CATEGORIES:
            return "review"
        if category in _ERROR_CATEGORIES:
            return "error"
        if "report_only" in path:
            return "review"
        return "warning"

    @staticmethod
    def _format_expected(value: object) -> str:
        if value is None:
            return ""
        if isinstance(value, str):
            return value
        if isinstance(value, bool):
            return "true" if value else "false"
        if isinstance(value, (int, float)):
            return str(value)
        return json.dumps(value, ensure_ascii=False, sort_keys=True)

    @staticmethod
    def _markdown_cell(value: object) -> str:
        return str(value).replace("|", "\\|").replace("\r", " ").replace("\n", " ")


__all__ = ["RuleExportService"]

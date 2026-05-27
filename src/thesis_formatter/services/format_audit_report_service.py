from __future__ import annotations

from html import escape
from typing import Any


class FormatAuditReportService:
    _CSV_FIELDS = (
        "rule_id",
        "target",
        "property",
        "expected",
        "actual",
        "status",
        "severity",
        "location",
        "evidence",
    )
    _REPORT_COLUMNS = (
        ("rule_id", "Rule ID"),
        ("location", "Location"),
        ("expected", "Expected"),
        ("actual", "Actual"),
        ("status", "Status"),
        ("severity", "Severity"),
        ("evidence", "Evidence"),
    )

    def render_markdown(self, audit: dict[str, object]) -> str:
        summary = self._summary(audit)
        findings = self._findings(audit)
        header = "| " + " | ".join(label for _, label in self._REPORT_COLUMNS) + " |"
        separator = "| " + " | ".join("---" for _ in self._REPORT_COLUMNS) + " |"
        rows = [
            "| "
            + " | ".join(self._markdown_cell(finding.get(key)) for key, _ in self._REPORT_COLUMNS)
            + " |"
            for finding in findings
        ]

        return "\n".join(
            [
                "# Format Audit Report",
                "",
                f"Schema Version: {self._text(audit.get('schema_version'))}",
                "",
                f"Total: {self._text(summary.get('total'))}",
                f"Passed: {self._text(summary.get('passed'))}",
                f"Failed: {self._text(summary.get('failed'))}",
                f"Needs Review: {self._text(summary.get('needs_review'))}",
                "",
                header,
                separator,
                *rows,
            ]
        )

    def render_html(self, audit: dict[str, object]) -> str:
        summary = self._summary(audit)
        findings = self._findings(audit)
        summary_items = "".join(
            f"<li>{label}: {escape(self._text(summary.get(key)))}</li>"
            for key, label in (
                ("total", "Total"),
                ("passed", "Passed"),
                ("failed", "Failed"),
                ("needs_review", "Needs Review"),
            )
        )
        header_cells = "".join(f"<th>{escape(label)}</th>" for _, label in self._REPORT_COLUMNS)
        body_rows = "".join(
            "<tr>"
            + "".join(f"<td>{escape(self._text(finding.get(key)))}</td>" for key, _ in self._REPORT_COLUMNS)
            + "</tr>"
            for finding in findings
        )

        return (
            "<!DOCTYPE html>\n"
            "<html lang=\"en\">\n"
            "<head>\n"
            "  <meta charset=\"utf-8\" />\n"
            "  <title>Format Audit Report</title>\n"
            "</head>\n"
            "<body>\n"
            "  <h1>Format Audit Report</h1>\n"
            f"  <p>Schema Version: {escape(self._text(audit.get('schema_version')))}</p>\n"
            f"  <ul>{summary_items}</ul>\n"
            "  <table>\n"
            f"    <thead><tr>{header_cells}</tr></thead>\n"
            f"    <tbody>{body_rows}</tbody>\n"
            "  </table>\n"
            "</body>\n"
            "</html>"
        )

    def render_csv_rows(self, audit: dict[str, object]) -> list[dict[str, object]]:
        return [
            {field: self._text(finding.get(field)) for field in self._CSV_FIELDS}
            for finding in self._findings(audit)
        ]

    @staticmethod
    def _summary(audit: dict[str, object]) -> dict[str, Any]:
        summary = audit.get("summary")
        if isinstance(summary, dict):
            return summary
        return {}

    @staticmethod
    def _findings(audit: dict[str, object]) -> list[dict[str, Any]]:
        findings = audit.get("findings")
        if not isinstance(findings, list):
            return []
        return [finding for finding in findings if isinstance(finding, dict)]

    @staticmethod
    def _text(value: object) -> str:
        if value is None:
            return ""
        return str(value)

    def _markdown_cell(self, value: object) -> str:
        return escape(self._text(value)).replace("\n", "<br>").replace("|", "\\|")

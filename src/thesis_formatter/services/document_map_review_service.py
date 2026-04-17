from __future__ import annotations

from typing import Any

from thesis_formatter.models import DetectedSection, DocumentMap, default_section_order
from thesis_formatter.services.document_map_service import LABEL_BY_KEY


KEY_BY_LABEL = {label: key for key, label in LABEL_BY_KEY.items()}


class DocumentMapReviewService:
    def available_labels(self) -> list[str]:
        return default_section_order()

    def build_rows(self, document_map: DocumentMap) -> list[dict[str, Any]]:
        rows: list[dict[str, Any]] = []
        for section in document_map.sections:
            rows.append(
                {
                    "source_key": section.key,
                    "source_label": section.label,
                    "target_label": section.label,
                    "start_paragraph": section.start_paragraph,
                    "end_paragraph": section.end_paragraph,
                    "confidence": section.confidence,
                    "user_confirmed": section.user_confirmed,
                    "notes": "；".join(section.notes),
                }
            )
        return rows

    def apply_rows(self, document_map: DocumentMap, rows: list[dict[str, Any]]) -> DocumentMap:
        sections: list[DetectedSection] = []
        for original, row in zip(document_map.sections, rows, strict=False):
            target_label = str(row.get("target_label") or original.label).strip() or original.label
            target_key = KEY_BY_LABEL.get(target_label, original.key)
            notes = list(original.notes)
            if target_label != original.label:
                notes.append(f"用户映射：{original.label} -> {target_label}")
            extra_notes = str(row.get("notes") or "").strip()
            if extra_notes:
                for item in [part.strip() for part in extra_notes.split("；") if part.strip()]:
                    if item not in notes:
                        notes.append(item)
            sections.append(
                DetectedSection(
                    key=target_key,
                    label=target_label,
                    start_paragraph=original.start_paragraph,
                    end_paragraph=original.end_paragraph,
                    confidence=original.confidence,
                    user_confirmed=bool(row.get("user_confirmed", False)),
                    notes=notes,
                )
            )

        found_labels = [section.label for section in sections]
        missing = [label for label in default_section_order() if label not in set(found_labels)]
        warnings = list(document_map.warnings)
        duplicate_labels = sorted({label for label in found_labels if found_labels.count(label) > 1})
        for label in duplicate_labels:
            warning = f"多个区块映射到同一章节：{label}"
            if warning not in warnings:
                warnings.append(warning)
        if any(not section.user_confirmed for section in sections):
            warning = "仍有未确认的章节映射，请在执行前复核。"
            if warning not in warnings:
                warnings.append(warning)

        return DocumentMap(sections=sections, missing_sections=missing, warnings=warnings)

    def summary_lines(self, document_map: DocumentMap) -> list[str]:
        lines = ["已识别并映射的章节："]
        for section in document_map.sections:
            status = "已确认" if section.user_confirmed else "待确认"
            lines.append(
                f"- {section.label} | 段落 {section.start_paragraph}-{section.end_paragraph} | "
                f"置信度 {section.confidence:.2f} | {status}"
            )
        lines.append("")
        lines.append("缺失章节：")
        lines.extend(f"- {item}" for item in (document_map.missing_sections or ["无"]))
        lines.append("")
        lines.append("结构警告：")
        lines.extend(f"- {item}" for item in (document_map.warnings or ["无"]))
        return lines

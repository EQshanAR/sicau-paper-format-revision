from __future__ import annotations

from pathlib import Path
import re

from docx import Document

from thesis_formatter.models import DetectedSection, DocumentMap, default_section_order


SECTION_DEFINITIONS = [
    ("cover", "封面"),
    ("committee", "学位论文答辩委员会名单"),
    ("chinese-title-page", "中文题名页"),
    ("english-title-page", "英文题名页"),
    ("declaration", "独创性及使用授权声明"),
    ("notes", "其他特别备注"),
    ("toc", "目录"),
    ("chinese-abstract", "中文摘要"),
    ("english-abstract", "英文摘要"),
    ("symbols", "符号说明"),
    ("body", "论文正文"),
    ("references", "参考文献"),
    ("acknowledgements", "致谢"),
    ("appendix", "附录"),
    ("resume", "作者简历"),
]


LABEL_BY_KEY = dict(SECTION_DEFINITIONS)
KEY_BY_LABEL = {label: key for key, label in SECTION_DEFINITIONS}
SECTION_ALIASES = {
    "目录": {"目录"},
    "中文摘要": {"摘要", "摘要：", "中文摘要"},
    "英文摘要": {"abstract", "英文摘要"},
    "参考文献": {"参考文献", "参考文献references", "references"},
    "致谢": {"致谢"},
    "作者简历": {"作者简历", "作者简介", "作者简历及在学期间成果"},
}
PREFIX_ALIAS_LABELS = {"参考文献", "作者简历"}


class DocumentMapService:
    def detect(self, path: str | Path) -> DocumentMap:
        document = Document(str(path))
        paragraph_count = len(document.paragraphs)
        sections = self._find_sections(document)
        sections.sort(key=lambda item: item.start_paragraph)

        for index, section in enumerate(sections):
            next_start = sections[index + 1].start_paragraph if index + 1 < len(sections) else paragraph_count - 1
            section.end_paragraph = max(section.start_paragraph, next_start - 1)

        found_labels = {section.label for section in sections}
        missing = [label for label in default_section_order() if label not in found_labels]
        warnings = []
        if "论文正文" not in found_labels:
            warnings.append("未识别到正文起始位置，请人工确认第一个一级标题。")
        return DocumentMap(sections=sections, missing_sections=missing, warnings=warnings)

    def _find_sections(self, document: Document) -> list[DetectedSection]:
        sections: list[DetectedSection] = []
        seen_keys: set[str] = set()
        has_identity_fields = False
        has_university_name = False

        for index, paragraph in enumerate(document.paragraphs):
            raw_text = paragraph.text.strip()
            if not raw_text:
                continue
            text = self._normalize_text(raw_text)
            style_name = paragraph.style.name if paragraph.style else ""

            if any(field in text for field in ("姓名", "学号", "指导教师", "院所名称", "培养单位")):
                has_identity_fields = True
            if "四川农业大学" in text:
                has_university_name = True

            match = self._match_named_section(text, style_name)
            if match and match[0] not in seen_keys:
                key, label, confidence = match
                sections.append(
                    DetectedSection(
                        key=key,
                        label=label,
                        start_paragraph=index,
                        end_paragraph=index,
                        confidence=confidence,
                    )
                )
                seen_keys.add(key)

        if has_university_name and "cover" not in seen_keys and (has_identity_fields or self._looks_like_cover(document)):
            sections.insert(
                0,
                DetectedSection(
                    key="cover",
                    label="封面",
                    start_paragraph=0,
                    end_paragraph=0,
                    confidence=0.75,
                    notes=["根据学校名称和身份字段推断为封面。"],
                ),
            )
            seen_keys.add("cover")

        body_candidate = self._detect_body_start(document)
        if body_candidate is not None and "body" not in seen_keys:
            index, notes = body_candidate
            sections.append(
                DetectedSection(
                    key="body",
                    label="论文正文",
                    start_paragraph=index,
                    end_paragraph=index,
                    confidence=0.92,
                    notes=notes,
                )
            )

        return sections

    def _match_named_section(self, text: str, style_name: str) -> tuple[str, str, float] | None:
        lowered = text.lower()
        normalized = self._normalize_text(text).lower()
        for label, aliases in SECTION_ALIASES.items():
            if normalized in aliases or (
                label in PREFIX_ALIAS_LABELS and any(normalized.startswith(alias) for alias in aliases)
            ):
                return (KEY_BY_LABEL[label], label, 0.95)
        if text == "目录":
            return ("toc", "目录", 0.99)
        if text in {"摘要", "摘要："}:
            return ("chinese-abstract", "中文摘要", 0.99)
        if lowered == "abstract":
            return ("english-abstract", "英文摘要", 0.99)
        if text.startswith("参考文献"):
            return ("references", "参考文献", 0.99)
        if text == "致谢":
            return ("acknowledgements", "致谢", 0.99)
        if text.startswith("附录"):
            return ("appendix", "附录", 0.95)
        if text == "作者简历":
            return ("resume", "作者简历", 0.99)
        if "答辩委员会" in text:
            return ("committee", "学位论文答辩委员会名单", 0.98)
        if "独创性声明" in text or "使用授权声明" in text:
            return ("declaration", "独创性及使用授权声明", 0.96)
        if "特别备注" in text:
            return ("notes", "其他特别备注", 0.95)
        if text in {"符号说明", "符号和缩略语说明"}:
            return ("symbols", "符号说明", 0.95)
        if style_name == "Title" and text:
            if re.search(r"[A-Za-z]", text):
                return ("english-title-page", "英文题名页", 0.7)
            return ("chinese-title-page", "中文题名页", 0.7)
        return None

    def _detect_body_start(self, document: Document) -> tuple[int, list[str]] | None:
        for index, paragraph in enumerate(document.paragraphs):
            text = self._normalize_text(paragraph.text)
            if not text:
                continue
            style_name = paragraph.style.name if paragraph.style else ""
            if self._looks_like_body_heading(text, style_name):
                return index, ["根据一级标题或章节编号识别为正文起点。"]
        return None

    @staticmethod
    def _looks_like_body_heading(text: str, style_name: str) -> bool:
        if "Heading 1" in style_name:
            return True
        if style_name in {"标题 1", "标题1"}:
            return True
        patterns = [
            r"^第[一二三四五六七八九十]+章",
            r"^\d+[\.、]\s*\S+",
            r"^\d+\s*[引言绪论前言结果讨论结论]",
        ]
        return any(re.search(pattern, text) for pattern in patterns)

    @staticmethod
    def _looks_like_cover(document: Document) -> bool:
        lead_text = [re.sub(r"\s+", "", paragraph.text).strip() for paragraph in document.paragraphs[:8]]
        lead_text = [text for text in lead_text if text]
        if not lead_text:
            return False
        return any("四川农业大学" in text for text in lead_text[:3])

    @staticmethod
    def _normalize_text(text: str) -> str:
        return re.sub(r"\s+", "", text).strip()

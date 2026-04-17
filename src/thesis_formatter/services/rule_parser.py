from __future__ import annotations

import re
from typing import Any

from thesis_formatter.models import FormattingSpec, RuleParseResult
from thesis_formatter.school_guideline_rules import guideline_default_payload
from thesis_formatter.utils import deep_merge


CHINESE_FONT_SIZE_MAP = {
    "初号": 42.0,
    "小初": 36.0,
    "一号": 26.0,
    "小一": 24.0,
    "二号": 22.0,
    "小二": 18.0,
    "三号": 16.0,
    "小三": 15.0,
    "四号": 14.0,
    "小四": 12.0,
    "五号": 10.5,
    "小五": 9.0,
    "六号": 7.5,
}

FONT_NAME_MAP = {
    "宋体": "宋体",
    "黑体": "黑体",
    "楷体": "楷体",
    "仿宋": "仿宋",
    "times new roman": "Times New Roman",
    "arial": "Arial",
    "cambria": "Cambria",
    "cambria math": "Cambria Math",
}

SECTION_ALIASES = {
    "heading_1": ("一级标题", "1级标题", "标题1", "heading 1", "章标题", "一级章标题"),
    "heading_2": ("二级标题", "2级标题", "标题2", "heading 2"),
    "heading_3": ("三级标题", "3级标题", "标题3", "heading 3"),
    "body": ("正文", "main text", "body text"),
    "abstract": ("摘要", "abstract"),
    "references": ("参考文献", "references", "bibliography"),
    "figure": ("图题", "图注", "figure caption", "插图标题"),
    "table": ("表题", "表注", "table caption", "表格标题"),
}


class LocalRuleParser:
    def parse(self, text: str) -> RuleParseResult:
        spec = guideline_default_payload()
        normalized_text = text.strip()
        searchable_text = self._collapse_whitespace(normalized_text)
        notes: list[str] = []
        warnings: list[str] = []

        if not searchable_text:
            warnings.append("规则文本为空，已生成默认格式草案。")
            return RuleParseResult(spec=FormattingSpec.from_dict(spec), warnings=warnings, parser_mode="local")

        page_setup_patch, page_notes = self._parse_page_setup(searchable_text)
        spec["page_setup"] = deep_merge(spec["page_setup"], page_setup_patch)
        notes.extend(page_notes)

        style_patch, style_notes = self._parse_styles(searchable_text)
        for key in ("title_styles", "body_styles", "captions", "references", "equations"):
            if key in style_patch:
                spec[key] = deep_merge(spec[key], style_patch[key])
        notes.extend(style_notes)

        spec["toc"] = deep_merge(spec["toc"], self._parse_toc(searchable_text))
        spec["citations"] = deep_merge(spec["citations"], self._parse_citations(searchable_text))
        spec["document_structure"] = deep_merge(spec["document_structure"], self._parse_structure(searchable_text))
        spec["headers_footers"] = deep_merge(spec["headers_footers"], self._parse_headers_footers(searchable_text))

        if not page_notes and not style_notes:
            warnings.append("规则文本已读取，但未提取出明确的版式细节，请在向导中人工确认。")

        excerpt = normalized_text[:240]
        return RuleParseResult(
            spec=FormattingSpec.from_dict(spec),
            notes=notes,
            warnings=warnings,
            source_excerpt=excerpt,
            parser_mode="local",
        )

    @staticmethod
    def _collapse_whitespace(text: str) -> str:
        return re.sub(r"\s+", " ", text).strip()

    def _parse_page_setup(self, text: str) -> tuple[dict[str, Any], list[str]]:
        notes: list[str] = []
        patch: dict[str, Any] = {"margins_cm": {}}

        paper_match = re.search(r"\b(A4|A3|Letter|B5)\b", text, flags=re.IGNORECASE)
        if paper_match:
            patch["paper_size"] = paper_match.group(1).upper().replace("LETTER", "Letter")
            notes.append(f"识别到纸张大小: {patch['paper_size']}")

        direction_aliases = {
            "top": ("上", "top"),
            "bottom": ("下", "bottom"),
            "left": ("左", "left"),
            "right": ("右", "right"),
        }
        for direction, aliases in direction_aliases.items():
            label_pattern = "|".join(re.escape(alias) for alias in aliases)
            pattern = rf"(?:页边距[^。；]*?)?(?:{label_pattern})\s*[-—－:：]?\s*(\d+(?:\.\d+)?)\s*(?:厘米|cm)"
            match = re.search(pattern, text, flags=re.IGNORECASE)
            if match:
                patch["margins_cm"][direction] = float(match.group(1))
        return patch, notes

    def _parse_styles(self, text: str) -> tuple[dict[str, Any], list[str]]:
        notes: list[str] = []
        patch: dict[str, Any] = {
            "title_styles": {},
            "body_styles": {},
            "captions": {},
            "references": {},
            "equations": {},
        }

        structured_contexts = self._extract_structured_contexts(text)
        for style_key, context in structured_contexts.items():
            if not context:
                continue
            style = self._parse_style_context(context)
            if not style:
                continue
            notes.append(f"识别到 {SECTION_ALIASES[style_key][0]} 的样式信息")
            self._merge_style_patch(patch, style_key, style, context)

        for style_key, aliases in SECTION_ALIASES.items():
            if self._style_already_parsed(patch, style_key):
                continue
            context = self._find_context_window(text, aliases)
            if not context:
                continue
            style = self._parse_style_context(context)
            if not style:
                continue
            notes.append(f"识别到 {aliases[0]} 的样式信息")
            self._merge_style_patch(patch, style_key, style, context)

        return patch, notes

    def _parse_toc(self, text: str) -> dict[str, Any]:
        patch: dict[str, Any] = {}
        if re.search(r"(目录|table of contents)", text, flags=re.IGNORECASE):
            patch["enabled"] = True

        level_match = re.search(r"(?:目录[^。]{0,80}?(?:三级标题|3级标题|3 levels?))|(?:一般应列出三级标题)", text, flags=re.IGNORECASE)
        if level_match:
            patch["levels"] = 3
        return patch

    def _parse_citations(self, text: str) -> dict[str, Any]:
        patch: dict[str, Any] = {}
        if re.search(r"(EndNote|Mendeley|Zotero|Word 引用|引文域|citation field)", text, flags=re.IGNORECASE):
            patch["preserve_fields"] = True
        return patch

    def _parse_structure(self, text: str) -> dict[str, Any]:
        patch: dict[str, Any] = {}
        sections: list[str] = []
        for section_name in ("摘要", "目录", "正文", "参考文献", "附录", "致谢", "Abstract"):
            if section_name in text:
                sections.append(section_name)
        if len(sections) >= 3:
            patch["sections"] = sections
        if re.search(r"(学位论文|毕业论文|硕士论文|博士论文)", text):
            patch["thesis_type"] = "graduate"
        return patch

    def _parse_headers_footers(self, text: str) -> dict[str, Any]:
        patch: dict[str, Any] = {}
        if re.search(r"(首页不同|different first page|首页不显示页码)", text, flags=re.IGNORECASE):
            patch["different_first_page"] = True

        page_cfg: dict[str, Any] = {}
        if "页码" in text or "page number" in text.lower():
            page_cfg["enabled"] = True

        if re.search(r"(页码|page number)[^。]{0,40}?(页脚|footer)", text, flags=re.IGNORECASE) or "页码置于页脚部分" in text:
            page_cfg["position"] = "footer"
        elif re.search(r"(页码|page number)[^。]{0,40}?(页眉|header)", text, flags=re.IGNORECASE) or "页码置于页眉部分" in text:
            page_cfg["position"] = "header"

        if re.search(r"(页码|page number)[^。]{0,60}?(居中|center)", text, flags=re.IGNORECASE):
            page_cfg["alignment"] = "center"
        elif re.search(r"(页码|page number)[^。]{0,60}?(居左|left)", text, flags=re.IGNORECASE):
            page_cfg["alignment"] = "left"
        elif re.search(r"(页码|page number)[^。]{0,60}?(居右|right)", text, flags=re.IGNORECASE):
            page_cfg["alignment"] = "right"

        if page_cfg:
            patch["page_number"] = page_cfg
        return patch

    def _extract_structured_contexts(self, text: str) -> dict[str, str]:
        contexts: dict[str, str] = {}

        heading_1, cursor = self._slice_between(
            text,
            ["章标题（一级标题）", "章标题(一级标题)"],
            ["二级标题"],
        )
        if heading_1:
            contexts["heading_1"] = heading_1

        heading_2, cursor = self._slice_between(
            text,
            ["二级标题"],
            ["三级标题"],
            start_at=cursor,
        )
        if heading_2:
            contexts["heading_2"] = heading_2

        heading_3, cursor = self._slice_between(
            text,
            ["三级标题"],
            ["论文段落的文字部分", "脚注", "注释"],
            start_at=cursor,
        )
        if heading_3:
            contexts["heading_3"] = heading_3

        body_block, _ = self._slice_between(
            text,
            ["论文段落的文字部分"],
            ["脚注", "注释", "参考文献"],
            start_at=cursor,
        )
        if body_block:
            body_clause = self._extract_clause_from_text(body_block, ["采用", "正文部分采用", "内容采用"])
            contexts["body"] = body_clause or body_block

        abstract_block, _ = self._slice_between(
            text,
            ["中文摘要另页右页开始", "中文摘要另页开始"],
            ["英文摘要另页右页开始", "英文摘要另页开始", "符号说明"],
        )
        if abstract_block:
            abstract_clause = self._extract_clause_from_text(abstract_block, ["内容用", "摘要内容用", "内容部分采用"])
            contexts["abstract"] = abstract_clause or abstract_block

        references_window = self._extract_window_after_marker(
            text,
            ["参考文献的正文部分用", "参考文献表内容用"],
            200,
        )
        if references_window:
            contexts["references"] = references_window

        figure_window = self._extract_window_after_marker(
            text,
            ["图题", "图名在图号后"],
            160,
        )
        if figure_window:
            contexts["figure"] = figure_window

        table_window = self._extract_window_after_marker(
            text,
            ["表题", "表名在表号后"],
            160,
        )
        if table_window:
            contexts["table"] = table_window

        return contexts

    def _merge_style_patch(self, patch: dict[str, Any], style_key: str, style: dict[str, Any], context: str) -> None:
        if style_key.startswith("heading_"):
            patch["title_styles"][style_key] = style
        elif style_key in {"body", "abstract"}:
            patch["body_styles"][style_key] = style
        elif style_key in {"figure", "table"}:
            patch["captions"][style_key] = style
        elif style_key == "references":
            patch["references"] = {
                "font_name": style.get("font_name", "宋体"),
                "font_size_pt": style.get("font_size_pt", 10.5),
                "alignment": style.get("alignment", "justify"),
                "line_spacing": style.get("line_spacing", 1.5),
                "hanging_indent_cm": self._extract_hanging_indent(context) or 0.74,
            }

    def _style_already_parsed(self, patch: dict[str, Any], style_key: str) -> bool:
        if style_key.startswith("heading_"):
            return style_key in patch["title_styles"]
        if style_key in {"body", "abstract"}:
            return style_key in patch["body_styles"]
        if style_key in {"figure", "table"}:
            return style_key in patch["captions"]
        if style_key == "references":
            return bool(patch["references"])
        return False

    def _find_context_window(self, text: str, aliases: tuple[str, ...], window: int = 220) -> str:
        lowered = text.lower()
        for alias in aliases:
            index = lowered.find(alias.lower())
            if index != -1:
                return text[index : index + window]
        return ""

    def _slice_between(
        self,
        text: str,
        start_markers: list[str],
        end_markers: list[str],
        start_at: int = 0,
    ) -> tuple[str, int]:
        start_index, marker = self._find_first_marker(text, start_markers, start_at)
        if start_index == -1:
            return "", start_at
        body_start = start_index + len(marker)
        end_index = len(text)
        for end_marker in end_markers:
            index = text.find(end_marker, body_start)
            if index != -1 and index < end_index:
                end_index = index
        return text[body_start:end_index].strip(), end_index

    def _extract_window_after_marker(self, text: str, markers: list[str], width: int) -> str:
        start_index, marker = self._find_first_marker(text, markers)
        if start_index == -1:
            return ""
        body_start = start_index + len(marker)
        return text[body_start : body_start + width].strip()

    @staticmethod
    def _find_first_marker(text: str, markers: list[str], start_at: int = 0) -> tuple[int, str]:
        hits = [(index, marker) for marker in markers if (index := text.find(marker, start_at)) != -1]
        if not hits:
            return -1, ""
        return min(hits, key=lambda item: item[0])

    @staticmethod
    def _extract_clause_from_text(text: str, prefixes: list[str]) -> str:
        for prefix in prefixes:
            match = re.search(rf"{re.escape(prefix)}\s*([^。]+)", text)
            if match:
                return match.group(1).strip()
        return ""

    def _parse_style_context(self, context: str) -> dict[str, Any]:
        style: dict[str, Any] = {}
        font = self._extract_font_name(context)
        if font:
            style["font_name"] = font
        font_size = self._extract_font_size(context)
        if font_size:
            style["font_size_pt"] = font_size
        if re.search(r"(加粗|bold)", context, flags=re.IGNORECASE):
            style["bold"] = True
        if re.search(r"(斜体|italic)", context, flags=re.IGNORECASE):
            style["italic"] = True
        alignment = self._extract_alignment(context)
        if alignment:
            style["alignment"] = alignment
        line_spacing = self._extract_line_spacing(context)
        if line_spacing is not None:
            style["line_spacing"] = line_spacing
        space_before = self._extract_paragraph_spacing(context, "before")
        if space_before is not None:
            style["space_before_pt"] = space_before
        space_after = self._extract_paragraph_spacing(context, "after")
        if space_after is not None:
            style["space_after_pt"] = space_after
        first_line = self._extract_first_line_indent(context)
        if first_line is not None:
            style["first_line_chars"] = first_line
        return style

    def _extract_font_name(self, text: str) -> str | None:
        lowered = text.lower()
        hits = [(lowered.find(key), mapped) for key, mapped in FONT_NAME_MAP.items() if lowered.find(key) != -1]
        if not hits:
            return None
        return min(hits, key=lambda item: item[0])[1]

    def _extract_font_size(self, text: str) -> float | None:
        hits = [(text.find(chinese_name), point) for chinese_name, point in CHINESE_FONT_SIZE_MAP.items() if text.find(chinese_name) != -1]
        if hits:
            return min(hits, key=lambda item: item[0])[1]
        point_match = re.search(r"(\d+(?:\.\d+)?)\s*(?:pt|磅)", text, flags=re.IGNORECASE)
        if point_match:
            return float(point_match.group(1))
        return None

    def _extract_alignment(self, text: str) -> str | None:
        return self._alignment_from_text(text)

    @staticmethod
    def _alignment_from_text(text: str) -> str | None:
        lowered = text.lower()
        if "居中" in text or "center" in lowered:
            return "center"
        if "居右" in text or "right" in lowered:
            return "right"
        if "居左" in text or "left" in lowered:
            return "left"
        if "两端对齐" in text or "justify" in lowered:
            return "justify"
        return None

    def _extract_line_spacing(self, text: str) -> float | None:
        lowered = text.lower()
        if "单倍" in text or "single" in lowered:
            return 1.0
        if "1.5倍" in text or "1.5 倍" in text or "1.5 lines" in lowered:
            return 1.5
        if "2倍" in text or "double" in lowered:
            return 2.0
        exact_match = re.search(r"(?:固定\s*值|exactly)\s*(\d+(?:\.\d+)?)\s*(?:磅|pt)", text, flags=re.IGNORECASE)
        if exact_match:
            return float(exact_match.group(1))
        return None

    def _extract_first_line_indent(self, text: str) -> float | None:
        match = re.search(
            r"(?:首行(?:左)?缩进|first line indent)\s*(\d+(?:\.\d+)?)\s*(?:个?(?:汉字|字符)|chars?)",
            text,
            flags=re.IGNORECASE,
        )
        if match:
            return float(match.group(1))
        return None

    def _extract_hanging_indent(self, text: str) -> float | None:
        match = re.search(r"(?:悬挂缩进|hanging indent)\s*(\d+(?:\.\d+)?)\s*(?:厘米|cm|字符)", text, flags=re.IGNORECASE)
        if match:
            return float(match.group(1))
        if "悬挂格式" in text:
            return 0.74
        return None

    def _extract_paragraph_spacing(self, text: str, which: str) -> float | None:
        labels = {
            "before": r"(?:段前\s*(?:空)?|space before)",
            "after": r"(?:段后\s*(?:空)?|space after)",
        }
        label = labels[which]
        match = re.search(rf"{label}\s*(\d+(?:\.\d+)?)\s*(?:磅|pt)", text, flags=re.IGNORECASE)
        if match:
            return float(match.group(1))
        return None

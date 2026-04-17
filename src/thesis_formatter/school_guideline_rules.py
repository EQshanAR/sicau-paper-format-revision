from __future__ import annotations

from copy import deepcopy
from typing import Any


def default_style(font_name: str = "宋体", font_size_pt: float = 12.0) -> dict[str, Any]:
    return {
        "font_name": font_name,
        "font_size_pt": font_size_pt,
        "bold": False,
        "italic": False,
        "alignment": "justify",
        "line_spacing": 1.5,
        "space_before_pt": 0.0,
        "space_after_pt": 0.0,
        "first_line_chars": 2.0,
    }


def guideline_section_order() -> list[str]:
    return [
        "封面",
        "学位论文答辩委员会名单",
        "中文题名页",
        "英文题名页",
        "独创性及使用授权声明",
        "其他特别备注",
        "目录",
        "中文摘要",
        "英文摘要",
        "符号说明",
        "论文正文",
        "参考文献",
        "致谢",
        "附录",
        "作者简历",
    ]


def guideline_page_setup() -> dict[str, Any]:
    return {
        "paper_size": "A4",
        "margins_cm": {"top": 2.5, "bottom": 2.5, "left": 3.0, "right": 3.0},
        "header_distance_cm": 1.5,
        "footer_distance_cm": 1.5,
        "gutter_cm": 0.0,
    }


def guideline_section_breaks() -> dict[str, Any]:
    return {"front_matter": True, "body": True, "back_matter": True}


def guideline_page_regimes() -> dict[str, dict[str, Any]]:
    return {
        "front-matter": {"start_section": "中文题名页", "number_format": "none", "header_mode": "none"},
        "toc": {"start_section": "目录", "number_format": "lower-roman", "header_mode": "section-title"},
        "abstract": {"start_section": "中文摘要", "number_format": "upper-roman", "header_mode": "section-title"},
        "body": {"start_section": "论文正文", "number_format": "arabic", "header_mode": "thesis-title"},
    }


def guideline_blind_review_rules() -> dict[str, Any]:
    return {
        "mode": "anonymize-only",
        "remove_comments": True,
        "remove_revisions": True,
        "clear_document_properties": True,
        "cover_fields": ["姓名", "学号", "指导教师", "校外导师", "院所名称", "培养单位"],
        "title_page_fields": ["姓名", "学号", "指导教师", "校外导师", "培养单位"],
        "high_risk_sections": ["学位论文答辩委员会名单", "独创性及使用授权声明", "致谢", "作者简历"],
    }


def guideline_title_styles() -> dict[str, Any]:
    return {
        "heading_1": {
            **default_style(font_name="黑体", font_size_pt=16.0),
            "bold": True,
            "alignment": "center",
            "line_spacing": 1.0,
            "space_after_pt": 18.0,
            "first_line_chars": 0.0,
            "font_name_ascii": "Arial",
            "font_name_far_east": "黑体",
        },
        "heading_2": {
            **default_style(font_name="黑体", font_size_pt=15.0),
            "bold": True,
            "alignment": "left",
            "line_spacing": 20.0,
            "space_before_pt": 12.0,
            "space_after_pt": 6.0,
            "first_line_chars": 0.0,
            "font_name_ascii": "Arial",
            "font_name_far_east": "黑体",
        },
        "heading_3": {
            **default_style(font_name="黑体", font_size_pt=14.0),
            "bold": True,
            "alignment": "left",
            "line_spacing": 20.0,
            "space_before_pt": 12.0,
            "space_after_pt": 6.0,
            "first_line_chars": 0.0,
            "font_name_ascii": "Arial",
            "font_name_far_east": "黑体",
        },
    }


def guideline_body_styles() -> dict[str, Any]:
    return {
        "body": {
            **default_style(font_name="宋体", font_size_pt=12.0),
            "font_name_ascii": "Times New Roman",
            "font_name_far_east": "宋体",
            "line_spacing": 1.5,
        },
        "abstract": {
            **default_style(font_name="宋体", font_size_pt=12.0),
            "alignment": "justify",
            "line_spacing": 20.0,
            "first_line_chars": 2.0,
            "font_name_ascii": "Times New Roman",
            "font_name_far_east": "宋体",
        },
        "english_abstract": {
            **default_style(font_name="Times New Roman", font_size_pt=12.0),
            "alignment": "justify",
            "line_spacing": 20.0,
            "first_line_chars": 2.0,
            "font_name_ascii": "Times New Roman",
            "font_name_far_east": "Times New Roman",
        },
        "footnote": {
            **default_style(font_name="宋体", font_size_pt=10.5),
            "alignment": "justify",
            "line_spacing": 1.0,
            "first_line_chars": 0.0,
            "font_name_ascii": "Times New Roman",
            "font_name_far_east": "宋体",
        },
    }


def guideline_caption_rules() -> dict[str, Any]:
    caption_base = {
        **default_style(font_name="宋体", font_size_pt=10.5),
        "bold": True,
        "alignment": "center",
        "line_spacing": 1.25,
        "first_line_chars": 0.0,
        "font_name_ascii": "Times New Roman",
        "font_name_far_east": "宋体",
    }
    return {
        "figure": deepcopy(caption_base),
        "table": deepcopy(caption_base),
        "table_note": {
            **default_style(font_name="宋体", font_size_pt=10.5),
            "alignment": "justify",
            "line_spacing": 1.25,
            "first_line_chars": 0.0,
            "font_name_ascii": "Times New Roman",
            "font_name_far_east": "宋体",
        },
    }


def guideline_equation_rules() -> dict[str, Any]:
    return {
        "alignment": "center",
        "number_alignment": "right",
        "font_name": "Cambria Math",
        "font_size_pt": 12.0,
    }


def guideline_headers_footers() -> dict[str, Any]:
    return {
        "different_first_page": True,
        "odd_even_different": True,
        "header_font_name": "宋体",
        "header_font_size_pt": 10.5,
        "page_number": {"enabled": True, "position": "footer", "alignment": "outer"},
    }


def guideline_toc_rules() -> dict[str, Any]:
    return {
        "enabled": True,
        "levels": 3,
        "title_style": {
            "font_name": "黑体",
            "font_size_pt": 16.0,
            "alignment": "center",
            "font_name_ascii": "Arial",
            "font_name_far_east": "黑体",
        },
        "indent_by_level_cm": {1: 0.0, 2: 0.74, 3: 1.48},
    }


def guideline_citation_rules() -> dict[str, Any]:
    return {"preserve_fields": True, "source_manager": "word-compatible"}


def guideline_reference_rules() -> dict[str, Any]:
    return {
        "font_name": "宋体",
        "font_name_ascii": "Times New Roman",
        "font_name_far_east": "宋体",
        "font_size_pt": 10.5,
        "alignment": "justify",
        "line_spacing": 20.0,
        "hanging_indent_cm": 0.74,
    }


def guideline_content_rules() -> dict[str, Any]:
    return {
        "abstract_word_count": {"min": 500, "max": 800, "report_only": True},
        "requires_conclusion_section": {"enabled": True, "report_only": True},
        "requires_bilingual_figure_captions": {"enabled": True, "report_only": True},
    }


def guideline_default_payload() -> dict[str, Any]:
    return {
        "output_variant": "final",
        "generated_sections": {},
        "document_structure": {
            "thesis_type": "graduate",
            "sections": guideline_section_order(),
            "normalize_heading_numbers": True,
        },
        "content_rules": guideline_content_rules(),
        "page_setup": guideline_page_setup(),
        "section_breaks": guideline_section_breaks(),
        "page_regimes": guideline_page_regimes(),
        "blind_review_rules": guideline_blind_review_rules(),
        "title_styles": guideline_title_styles(),
        "body_styles": guideline_body_styles(),
        "captions": guideline_caption_rules(),
        "equations": guideline_equation_rules(),
        "headers_footers": guideline_headers_footers(),
        "toc": guideline_toc_rules(),
        "citations": guideline_citation_rules(),
        "references": guideline_reference_rules(),
    }

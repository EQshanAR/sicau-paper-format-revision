from thesis_formatter.models import (
    DetectedSection,
    DocumentMap,
    DocumentScanResult,
    FormattingSpec,
    ModuleResult,
    ProcessReport,
)
from thesis_formatter.school_guideline_rules import guideline_default_payload


def test_formatting_spec_defaults_follow_sichuan_agriculture_university_rules():
    spec = FormattingSpec.empty()

    assert spec.output_variant == "final"
    assert spec.document_structure["sections"] == [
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
    assert spec.page_setup["margins_cm"] == {"top": 2.5, "bottom": 2.5, "left": 3.0, "right": 3.0}
    assert spec.page_regimes["toc"]["number_format"] == "lower-roman"
    assert spec.page_regimes["abstract"]["number_format"] == "upper-roman"
    assert spec.page_regimes["body"]["number_format"] == "arabic"
    assert spec.blind_review_rules["mode"] == "anonymize-only"
    assert spec.blind_review_rules["remove_comments"] is True
    assert spec.blind_review_rules["remove_revisions"] is True


def test_formatting_spec_defaults_separate_western_fonts_and_use_exact_body_spacing():
    spec = FormattingSpec.empty()

    assert spec.title_styles["heading_3"]["font_name_ascii"] == "Arial"
    assert spec.body_styles["body"]["font_name_ascii"] == "Times New Roman"
    assert spec.body_styles["body"]["line_spacing"] == 1.5
    assert spec.body_styles["abstract"]["first_line_chars"] == 2.0
    assert spec.captions["figure"]["font_name_ascii"] == "Times New Roman"
    assert spec.references["font_name_ascii"] == "Times New Roman"
    assert spec.title_styles["heading_1"]["space_after_pt"] == 18.0
    assert spec.generated_sections == {}


def test_guideline_default_payload_contains_school_guideline_sections_and_content_rules():
    spec = FormattingSpec.from_dict(guideline_default_payload())

    assert spec.document_structure["sections"][:5] == [
        "封面",
        "学位论文答辩委员会名单",
        "中文题名页",
        "英文题名页",
        "独创性及使用授权声明",
    ]
    assert spec.page_regimes["toc"]["number_format"] == "lower-roman"
    assert spec.page_regimes["abstract"]["number_format"] == "upper-roman"
    assert spec.page_setup["footer_distance_cm"] == 1.5
    assert spec.content_rules["abstract_word_count"] == {"min": 500, "max": 800, "report_only": True}
    assert spec.content_rules["requires_conclusion_section"]["report_only"] is True
    assert spec.captions["table_note"]["font_size_pt"] == 10.5


def test_formatting_spec_empty_uses_guideline_source_defaults():
    spec = FormattingSpec.empty()

    assert spec.document_structure["sections"][6] == "目录"
    assert spec.body_styles["english_abstract"]["font_name_ascii"] == "Times New Roman"
    assert spec.references["hanging_indent_cm"] == 0.74
    assert spec.headers_footers["page_number"]["position"] == "footer"
    assert spec.content_rules["requires_bilingual_figure_captions"]["enabled"] is True


def test_document_map_tracks_detection_and_user_overrides():
    document_map = DocumentMap(
        sections=[
            DetectedSection(
                key="cover",
                label="封面",
                start_paragraph=0,
                end_paragraph=3,
                confidence=0.95,
            ),
            DetectedSection(
                key="body",
                label="论文正文",
                start_paragraph=50,
                end_paragraph=320,
                confidence=0.87,
                user_confirmed=True,
                notes=["用户确认正文从第一个一级标题开始"],
            ),
        ],
        missing_sections=["作者简历"],
    )

    data = document_map.to_dict()

    assert data["sections"][1]["user_confirmed"] is True
    assert data["missing_sections"] == ["作者简历"]
    assert DocumentMap.from_dict(data).sections[0].label == "封面"


def test_process_report_serializes_variant_metadata_and_document_map():
    report = ProcessReport.create(
        source_document="input.docx",
        output_document="output.docx",
        scan=DocumentScanResult(source_path="input.docx", format="docx"),
        module_results=[
            ModuleResult(
                module_name="盲审匿名化",
                status="completed",
                summary="已匿名化封面和文档属性。",
                changes=["清空作者", "移除批注"],
            )
        ],
        output_variant="blind-review",
        confirmed_modules=["盲审匿名化"],
        anonymization_actions=["清空作者"],
        blocking_issues=[],
        unresolved_items=["请检查英文题名页是否残留导师姓名"],
        document_map=DocumentMap(
            sections=[DetectedSection(key="cover", label="封面", start_paragraph=0, end_paragraph=2, confidence=1.0)]
        ),
    )

    payload = report.to_dict()

    assert payload["output_variant"] == "blind-review"
    assert payload["module_results"][0]["changes"] == ["清空作者", "移除批注"]
    assert payload["document_map"]["sections"][0]["label"] == "封面"

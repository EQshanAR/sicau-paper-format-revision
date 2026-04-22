from pathlib import Path

import pytest

from thesis_formatter.models import DetectedSection, DocumentMap, FormattingSpec
from thesis_formatter.services.word_com_service import ParagraphRecord, WordCOMService


class FakeWordFont:
    def __init__(self) -> None:
        self.Name = ""
        self.NameAscii = ""
        self.NameFarEast = ""
        self.NameOther = ""
        self.Size = None
        self.Bold = None
        self.Italic = None
        self.Color = None


class FakeWordParagraphFormat:
    def __init__(self) -> None:
        self.Alignment = None
        self.LineSpacingRule = None
        self.LineSpacing = None
        self.SpaceBefore = None
        self.SpaceAfter = None
        self.FirstLineIndent = None
        self.LeftIndent = None
        self.CharacterUnitFirstLineIndent = None
        self.KeepTogether = None
        self.KeepWithNext = None
        self.WidowControl = None


class FakeWordStyle:
    def __init__(self, name: str) -> None:
        self.Name = name
        self.NameLocal = name
        self.Font = FakeWordFont()
        self.ParagraphFormat = FakeWordParagraphFormat()


class FakeWordListFormat:
    def __init__(self, list_string: str = "") -> None:
        self.ListString = list_string
        self.removed = False

    def RemoveNumbers(self) -> None:
        self.removed = True
        self.ListString = ""


class FakeWordRange:
    def __init__(self, text: str, *, style_name: str = "\u6b63\u6587", list_string: str = "") -> None:
        self.Text = text
        self.Font = FakeWordFont()
        self.ParagraphFormat = FakeWordParagraphFormat()
        self.Style = FakeWordStyle(style_name)
        self.Fields = type("Fields", (), {"Count": 0})()
        self.OMaths = type("OMaths", (), {"Count": 0})()
        self.ListFormat = FakeWordListFormat(list_string=list_string)


class FakeWordParagraph:
    def __init__(self, text: str, *, style_name: str = "\u6b63\u6587", list_string: str = "") -> None:
        self.Range = FakeWordRange(text, style_name=style_name, list_string=list_string)
        self.Alignment = None
        self.LeftIndent = 0
        self.FirstLineIndent = 0
        self.KeepTogether = 0
        self.KeepWithNext = 0
        self.CharacterUnitFirstLineIndent = 0


class FakeReferenceDocument:
    def __init__(self, paragraphs: list[FakeWordParagraph]) -> None:
        self.Paragraphs = paragraphs
        self._styles = {
            "Normal": FakeWordStyle("Normal"),
            "\u6b63\u6587": FakeWordStyle("\u6b63\u6587"),
        }

    def Styles(self, alias: str):
        if alias in self._styles:
            return self._styles[alias]
        raise KeyError(alias)


class FakeInfoRange:
    def __init__(self, text: str, page_number: int) -> None:
        self.Text = text
        self._page_number = page_number

    def Information(self, _kind: int) -> int:
        return self._page_number


class FakeInfoParagraph:
    def __init__(self, text: str, page_number: int) -> None:
        self.Range = FakeInfoRange(text, page_number)


class FakeInfoParagraphCollection:
    def __init__(self, paragraphs: list[FakeInfoParagraph]) -> None:
        self._paragraphs = paragraphs
        self.Count = len(paragraphs)

    def __iter__(self):
        return iter(self._paragraphs)

    def Item(self, index: int) -> FakeInfoParagraph:
        return self._paragraphs[index - 1]


class FakeInfoDocument:
    def __init__(self, paragraphs: list[FakeInfoParagraph]) -> None:
        self.Paragraphs = FakeInfoParagraphCollection(paragraphs)


def make_record(
    index: int,
    text: str,
    *,
    style_name: str = "\u6b63\u6587",
    heading_numbers: list[str] | None = None,
    heading_title: str = "",
    heading_level: int | None = None,
) -> ParagraphRecord:
    paragraph = FakeWordParagraph(text, style_name=style_name)
    return ParagraphRecord(
        index=index,
        paragraph=paragraph,
        text=text,
        compact_text=text.replace(" ", ""),
        style_name=style_name,
        heading_numbers=heading_numbers or [],
        heading_title=heading_title,
        heading_level=heading_level,
    )


def reference_document_map() -> DocumentMap:
    return DocumentMap(
        sections=[
            DetectedSection(
                key="references",
                label="\u53c2\u8003\u6587\u732e",
                start_paragraph=0,
                end_paragraph=8,
                confidence=0.99,
                user_confirmed=True,
            )
        ]
    )


def test_apply_reference_paragraph_style_normalizes_typography():
    service = WordCOMService()
    paragraph = FakeWordParagraph("[1] Example reference.", list_string="[1]")
    paragraph.Range.Font.NameAscii = "Arial"
    paragraph.Range.Font.NameFarEast = "\u9ed1\u4f53"
    paragraph.Range.Font.Size = 16.0
    paragraph.Range.ParagraphFormat.LineSpacingRule = 1
    paragraph.Range.ParagraphFormat.LineSpacing = 18.0
    document = FakeReferenceDocument([paragraph])

    service._apply_reference_paragraph_style(document, paragraph, FormattingSpec.empty().references)

    assert paragraph.Range.ListFormat.removed is True
    assert paragraph.Range.Font.NameAscii == "Times New Roman"
    assert paragraph.Range.Font.NameFarEast == "\u5b8b\u4f53"
    assert paragraph.Range.Font.Size == 10.5
    assert paragraph.Range.ParagraphFormat.LineSpacingRule == 4
    assert paragraph.Range.ParagraphFormat.LineSpacing == 20.0
    assert paragraph.Range.ParagraphFormat.LeftIndent == pytest.approx(21.0, abs=0.05)
    assert paragraph.Range.ParagraphFormat.FirstLineIndent == pytest.approx(-21.0, abs=0.05)


def test_apply_reference_section_numbers_entries_and_keeps_them_together():
    service = WordCOMService()
    paragraphs = [
        FakeWordParagraph("\u53c2\u8003\u6587\u732e", style_name="\u6807\u9898 1"),
        FakeWordParagraph("Junsai T. Example reference one."),
        FakeWordParagraph("[9] Poiana M A. Example reference two."),
    ]
    document = FakeReferenceDocument(paragraphs)

    service._apply_reference_section(document, FormattingSpec.empty().references, document_map=reference_document_map())

    assert paragraphs[1].Range.Text == "[1] Junsai T. Example reference one.\r"
    assert paragraphs[2].Range.Text == "[2] Poiana M A. Example reference two.\r"
    assert paragraphs[1].Range.ParagraphFormat.KeepTogether == -1
    assert paragraphs[2].Range.ParagraphFormat.KeepTogether == -1


def test_strip_reference_list_format_clears_reference_range_after_numbering():
    service = WordCOMService()
    paragraphs = [
        FakeWordParagraph("\u53c2\u8003\u6587\u732e", style_name="\u6807\u9898 1"),
        FakeWordParagraph("[1] Example reference one.", list_string="[1]"),
        FakeWordParagraph("[2] Example reference two.", list_string="[2]"),
    ]
    document = FakeReferenceDocument(paragraphs)

    service._strip_reference_list_format(document, document_map=reference_document_map())

    assert paragraphs[1].Range.ListFormat.removed is True
    assert paragraphs[2].Range.ListFormat.removed is True


def test_prevent_reference_page_splits_inserts_breaks_before_cross_page_entries():
    service = WordCOMService()
    paragraphs = [
        FakeWordParagraph("\u53c2\u8003\u6587\u732e", style_name="\u6807\u9898 1"),
        FakeWordParagraph("[1] Ref one."),
        FakeWordParagraph("[2] Ref two."),
        FakeWordParagraph("[3] Ref three."),
    ]
    document = FakeReferenceDocument(paragraphs)
    page_spans = {
        id(paragraphs[1]): (3, 3),
        id(paragraphs[2]): (3, 4),
        id(paragraphs[3]): (4, 5),
    }
    inserted: list[FakeWordParagraph] = []

    def fake_page_span(paragraph):
        if paragraph in inserted:
            start_page, _ = page_spans[id(paragraph)]
            return (start_page + 1, start_page + 1)
        return page_spans.get(id(paragraph))

    service._reference_page_span = fake_page_span
    service._insert_page_break_before_paragraph = lambda paragraph: inserted.append(paragraph)

    service._prevent_reference_page_splits(document, document_map=reference_document_map())

    assert inserted == [paragraphs[2], paragraphs[3]]


def test_stabilize_reference_paragraph_styles_reapplies_reference_typography():
    service = WordCOMService()
    paragraphs = [
        FakeWordParagraph("\u53c2\u8003\u6587\u732e", style_name="\u6807\u9898 1"),
        FakeWordParagraph("[1] Junsai T. Example reference one."),
        FakeWordParagraph("[2] Poiana M A. Example reference two."),
    ]
    document = FakeReferenceDocument(paragraphs)
    paragraphs[1].Range.Font.NameAscii = "Arial"
    paragraphs[1].Range.Font.NameFarEast = "\u9ed1\u4f53"
    paragraphs[1].Range.Font.Size = 16.0
    paragraphs[1].Range.ParagraphFormat.LineSpacingRule = 1
    paragraphs[1].Range.ParagraphFormat.LineSpacing = 18.0
    paragraphs[1].Range.ParagraphFormat.LeftIndent = 32.15
    paragraphs[1].Range.ParagraphFormat.FirstLineIndent = -32.15

    service._stabilize_reference_paragraph_styles(
        document,
        FormattingSpec.empty().references,
        document_map=reference_document_map(),
    )

    assert paragraphs[1].Range.Font.NameAscii == "Times New Roman"
    assert paragraphs[1].Range.Font.NameFarEast == "\u5b8b\u4f53"
    assert paragraphs[1].Range.Font.Size == 10.5
    assert paragraphs[1].Range.ParagraphFormat.LineSpacingRule == 4
    assert paragraphs[1].Range.ParagraphFormat.LineSpacing == 20.0
    assert paragraphs[1].Range.ParagraphFormat.LeftIndent == pytest.approx(21.0, abs=0.05)
    assert paragraphs[1].Range.ParagraphFormat.FirstLineIndent == pytest.approx(-21.0, abs=0.05)


def test_build_page_number_plans_keep_bilingual_abstract_continuous_and_body_not_reset():
    service = WordCOMService()
    spec = FormattingSpec.empty()

    plans = service._build_page_number_plans(
        ["摘要", "Abstract", "第一章 引言", "第二章 材料与方法", "参考文献"],
        spec,
    )

    assert plans[0]["number_style"] == "upper-roman"
    assert plans[0]["restart_numbering"] is True
    assert plans[1]["number_style"] == "upper-roman"
    assert plans[1]["restart_numbering"] is False
    assert plans[2]["number_style"] == "arabic"
    assert plans[2]["restart_numbering"] is True
    assert plans[3]["number_style"] == "arabic"
    assert plans[3]["restart_numbering"] is False
    assert plans[4]["number_style"] == "arabic"
    assert plans[4]["restart_numbering"] is False


def test_page_number_field_switch_matches_requested_number_style():
    service = WordCOMService()

    assert service._page_number_field_switch(0) is None
    assert service._page_number_field_switch(1) == "ROMAN"
    assert service._page_number_field_switch(2) == "roman"


def test_find_structure_markers_detects_toc_between_title_and_abstract():
    service = WordCOMService()
    records = [
        make_record(1, "\u57fa\u4e8e\u8102\u8d28\u7ec4\u5b66\u7684\u83dc\u7c7d\u6cb9\u70ed\u6c27\u5316\u7814\u7a76"),
        make_record(2, "\u76ee\u5f55", style_name="\u6807\u9898 1"),
        make_record(3, "\u6458\u8981", style_name="\u6807\u9898 1"),
        make_record(4, "Abstract", style_name="Heading 1"),
        make_record(5, "\u7b2c\u4e00\u7ae0 \u5f15\u8a00", style_name="\u6807\u9898 1", heading_numbers=["1"], heading_title="\u5f15\u8a00", heading_level=1),
    ]

    markers = service._find_structure_markers_from_records(records)

    assert markers["toc"] is records[1]
    assert markers["abstract"] is records[2]
    assert markers["english_abstract"] is records[3]


def test_find_structure_markers_detect_body_start_from_plain_chapter_heading():
    service = WordCOMService()
    records = [
        make_record(1, "\u76ee\u5f55", style_name="\u6807\u9898 1"),
        make_record(2, "\u6458\u8981", style_name="\u6807\u9898 1"),
        make_record(3, "Abstract", style_name="Heading 1"),
        make_record(4, "\u7b2c\u4e00\u7ae0 \u5f15\u8a00", style_name="\u6b63\u6587"),
        make_record(5, "1.1 \u7814\u7a76\u80cc\u666f", style_name="\u6807\u9898 2", heading_numbers=["1", "1"], heading_title="\u7814\u7a76\u80cc\u666f", heading_level=2),
    ]

    markers = service._find_structure_markers_from_records(records)

    assert markers["body_start"] is records[3]


def test_find_structure_markers_ignores_toc_reference_entry_when_locating_reference_section():
    service = WordCOMService()
    records = [
        make_record(1, "\u76ee\u5f55", style_name="\u6807\u9898 1"),
        make_record(2, "\u53c2\u8003\u6587\u732e\t30", style_name="\u6b63\u6587"),
        make_record(3, "\u6458\u8981", style_name="\u6807\u9898 1"),
        make_record(4, "Abstract", style_name="Heading 1"),
        make_record(5, "\u7b2c\u4e00\u7ae0 \u5f15\u8a00", style_name="\u6b63\u6587"),
        make_record(6, "\u53c2\u8003\u6587\u732e", style_name="\u6807\u9898 1"),
    ]

    markers = service._find_structure_markers_from_records(records)

    assert markers["references"] is records[5]


def test_ensure_front_matter_section_boundaries_inserts_missing_toc_abstract_and_english_breaks():
    service = WordCOMService()
    toc = make_record(1, "\u76ee\u5f55", style_name="\u6807\u9898 1")
    abstract = make_record(2, "\u6458\u8981", style_name="\u6807\u9898 1")
    english = make_record(3, "Abstract", style_name="Heading 1")
    records = [toc, abstract, english]
    sections = {
        id(toc.paragraph): 1,
        id(abstract.paragraph): 1,
        id(english.paragraph): 1,
    }
    inserted: list[tuple[object, int | None]] = []

    class FakeBoundaryDocument:
        pass

    document = FakeBoundaryDocument()
    service._collect_paragraph_records = lambda _document: records
    service._find_structure_markers = lambda _records, document_map=None: {
        "toc": toc,
        "abstract": abstract,
        "english_abstract": english,
    }
    service._paragraph_section_number = lambda paragraph: sections[id(paragraph)]

    def insert_break(paragraph, *, paragraph_index=None):
        inserted.append((paragraph, paragraph_index))
        sections[id(paragraph)] = max(sections.values()) + 1

    service._insert_section_break_before = insert_break

    service._ensure_front_matter_section_boundaries(document)

    assert inserted == [
        (abstract.paragraph, 2),
        (english.paragraph, 3),
    ]


def test_finalize_front_matter_section_boundaries_reopens_output_and_reapplies_headers():
    service = WordCOMService()
    document = object()
    calls: list[tuple[str, object]] = []

    class FakeDocuments:
        def Open(self, path, ReadOnly=False, AddToRecentFiles=False):
            calls.append(("open", (path, ReadOnly, AddToRecentFiles)))
            return document

    class FakeWord:
        Documents = FakeDocuments()

    spec = FormattingSpec.empty()
    service._open_word = lambda: FakeWord()
    service._repair_front_matter_section_boundaries = lambda doc, document_map=None: calls.append(
        ("repair", (doc, document_map))
    )
    service._apply_headers_footers = lambda doc, headers: calls.append(("headers", headers))
    service._safe_close_document = lambda doc, save_changes: calls.append(("close", (doc, save_changes)))

    service._finalize_front_matter_section_boundaries(Path("out.docx"), spec)

    assert calls == [
        ("open", ("out.docx", False, False)),
        ("repair", (document, None)),
        ("headers", spec.headers_footers),
        ("close", (document, True)),
    ]


def test_section_break_targets_include_only_toc_abstract_and_body_sections():
    service = WordCOMService()
    records = [
        make_record(1, "\u57fa\u4e8e\u8102\u8d28\u7ec4\u5b66\u7684\u83dc\u7c7d\u6cb9\u70ed\u6c27\u5316\u7814\u7a76"),
        make_record(2, "\u76ee\u5f55", style_name="\u6807\u9898 1"),
        make_record(3, "\u6458\u8981", style_name="\u6807\u9898 1"),
        make_record(4, "Abstract", style_name="Heading 1"),
        make_record(5, "\u7b2c\u4e00\u7ae0 \u5f15\u8a00", style_name="\u6807\u9898 1", heading_numbers=["1"], heading_title="\u5f15\u8a00", heading_level=1),
        make_record(6, "\u7b2c\u4e8c\u7ae0 \u6750\u6599\u4e0e\u65b9\u6cd5", style_name="\u6807\u9898 1", heading_numbers=["2"], heading_title="\u6750\u6599\u4e0e\u65b9\u6cd5", heading_level=1),
        make_record(7, "\u53c2\u8003\u6587\u732e", style_name="\u6807\u9898 1"),
    ]
    markers = {
        "title": records[0],
        "toc": records[1],
        "abstract": records[2],
        "english_abstract": records[3],
        "body_start": records[4],
        "references": records[6],
    }

    targets = service._section_break_targets(records, markers)

    assert [record.index for record in targets] == [2, 3, 5]


def test_should_remove_leading_title_before_abstract_only_when_it_is_orphaned():
    service = WordCOMService()
    title = make_record(1, "\u57fa\u4e8e\u8102\u8d28\u7ec4\u5b66\u7684\u83dc\u7c7d\u6cb9\u70ed\u6c27\u5316\u7814\u7a76")
    abstract = make_record(2, "\u6458\u8981", style_name="\u6807\u9898 1")

    assert service._should_remove_leading_title_before_abstract({"title": title, "toc": None, "abstract": abstract}) is True
    assert service._should_remove_leading_title_before_abstract({"title": title, "toc": make_record(2, "\u76ee\u5f55"), "abstract": abstract}) is False


def test_should_insert_toc_before_abstract_when_missing():
    service = WordCOMService()
    abstract = make_record(3, "\u6458\u8981", style_name="\u6807\u9898 1")

    assert service._should_insert_toc_before_abstract({"toc": None, "abstract": abstract}) is True
    assert service._should_insert_toc_before_abstract({"toc": make_record(2, "\u76ee\u5f55"), "abstract": abstract}) is False


def test_collect_manual_toc_entries_skips_toc_title_and_keeps_three_levels():
    service = WordCOMService()
    records = [
        make_record(1, "\u57fa\u4e8e\u8102\u8d28\u7ec4\u5b66\u7684\u83dc\u7c7d\u6cb9\u70ed\u6c27\u5316\u7814\u7a76"),
        make_record(2, "\u76ee\u5f55", style_name="\u6807\u9898 1"),
        make_record(3, "\u6458\u8981", style_name="\u6807\u9898 1"),
        make_record(4, "Abstract", style_name="Heading 1"),
        make_record(5, "\u7b2c\u4e00\u7ae0 \u5f15\u8a00", style_name="\u6b63\u6587"),
        make_record(6, "1.1 \u7814\u7a76\u80cc\u666f", style_name="\u6807\u9898 2", heading_numbers=["1", "1"], heading_title="\u7814\u7a76\u80cc\u666f", heading_level=2),
        make_record(7, "1.1.1 \u6982\u5ff5\u754c\u5b9a", style_name="\u6807\u9898 3", heading_numbers=["1", "1", "1"], heading_title="\u6982\u5ff5\u754c\u5b9a", heading_level=3),
        make_record(8, "\u53c2\u8003\u6587\u732e", style_name="\u6807\u9898 1"),
    ]

    entries = service._collect_manual_toc_entries(records)

    assert [item["text"] for item in entries] == [
        "\u6458\u8981",
        "Abstract",
        "\u7b2c\u4e00\u7ae0 \u5f15\u8a00",
        "1.1 \u7814\u7a76\u80cc\u666f",
        "1.1.1 \u6982\u5ff5\u754c\u5b9a",
        "\u53c2\u8003\u6587\u732e",
    ]
    assert [item["level"] for item in entries] == [1, 1, 1, 2, 3, 1]


def test_manual_toc_level_distinguishes_first_second_and_third_level_entries():
    service = WordCOMService()

    assert service._manual_toc_level("第一章 引言\t1") == 1
    assert service._manual_toc_level("3.1 热处理菜籽油中的脂质成分变化\t8") == 2
    assert service._manual_toc_level("3.11.3 基于 PLS 回归的声学预测模型构建\t22") == 3


def test_plan_body_heading_numbers_renumbers_duplicate_second_and_third_level_headings():
    service = WordCOMService()
    records = [
        make_record(1, "\u7b2c\u4e09\u7ae0 \u7ed3\u679c", style_name="\u6b63\u6587"),
        make_record(2, "3.1 \u9996\u4e2a\u8282", style_name="\u6807\u9898 2", heading_numbers=["3", "1"], heading_title="\u9996\u4e2a\u8282", heading_level=2),
        make_record(3, "3.2 \u7b2c\u4e8c\u4e2a\u8282", style_name="\u6807\u9898 2", heading_numbers=["3", "2"], heading_title="\u7b2c\u4e8c\u4e2a\u8282", heading_level=2),
        make_record(4, "3.2 \u91cd\u590d\u6807\u9898", style_name="\u6807\u9898 2", heading_numbers=["3", "2"], heading_title="\u91cd\u590d\u6807\u9898", heading_level=2),
        make_record(5, "3.2.1 \u4e09\u7ea7\u6807\u9898A", style_name="\u6807\u9898 3", heading_numbers=["3", "2", "1"], heading_title="\u4e09\u7ea7\u6807\u9898A", heading_level=3),
        make_record(6, "3.2.1 \u4e09\u7ea7\u6807\u9898B", style_name="\u6807\u9898 3", heading_numbers=["3", "2", "1"], heading_title="\u4e09\u7ea7\u6807\u9898B", heading_level=3),
        make_record(7, "\u53c2\u8003\u6587\u732e", style_name="\u6807\u9898 1"),
    ]

    planned = service._plan_body_heading_numbers(records, body_start_index=1, references_start=7)

    assert planned[2] == ["3", "1"]
    assert planned[3] == ["3", "2"]
    assert planned[4] == ["3", "3"]
    assert planned[5] == ["3", "3", "1"]
    assert planned[6] == ["3", "3", "2"]


def test_plan_body_heading_numbers_resets_when_heading_prefix_enters_new_chapter():
    service = WordCOMService()
    records = [
        make_record(1, "2.4 \u65b9\u6cd5", style_name="\u6807\u9898 2", heading_numbers=["2", "4"], heading_title="\u65b9\u6cd5", heading_level=2),
        make_record(2, "2.4.1 \u6837\u672c\u5236\u5907", style_name="\u6807\u9898 3", heading_numbers=["2", "4", "1"], heading_title="\u6837\u672c\u5236\u5907", heading_level=3),
        make_record(3, "3.1 \u8102\u8d28\u6210\u5206\u53d8\u5316", style_name="\u6807\u9898 2", heading_numbers=["3", "1"], heading_title="\u8102\u8d28\u6210\u5206\u53d8\u5316", heading_level=2),
        make_record(4, "3.1.1 \u5c40\u90e8\u5c0f\u8282", style_name="\u6807\u9898 3", heading_numbers=["3", "1", "1"], heading_title="\u5c40\u90e8\u5c0f\u8282", heading_level=3),
    ]

    planned = service._plan_body_heading_numbers(records, body_start_index=1, references_start=None)

    assert planned[1] == ["2", "1"]
    assert planned[2] == ["2", "1", "1"]
    assert planned[3] == ["3", "1"]
    assert planned[4] == ["3", "1", "1"]


def test_figure_caption_translation_and_chapter_number_helpers():
    service = WordCOMService()

    assert service._heading_chapter_number_from_text("第五章 结论与创新点") == 5
    assert service._english_figure_caption_body("DBI与超声参数相关性图") == "Correlation between DBI and ultrasonic parameters"
    assert (
        service._english_figure_caption_body("（A）菜籽油12-24h代谢物VIP分析图;（B）菜籽油12-24h差异脂质链不饱和度气泡图")
        == "(A) VIP analysis of differential metabolites in rapeseed oil at 12-24h; "
        "(B) Bubble plot of unsaturation levels of differential lipid chains at 12-24h"
    )


def test_collect_guideline_findings_from_records_is_report_only():
    service = WordCOMService()
    spec = FormattingSpec.empty()
    records = [
        make_record(1, "摘要", style_name="标题 1"),
        make_record(2, "过短摘要。"),
        make_record(3, "第一章 引言", style_name="标题 1", heading_numbers=["1"], heading_title="引言", heading_level=1),
    ]

    findings = service._collect_guideline_findings_from_records(records, spec)

    assert any("摘要字数不在 500-800 字范围内" in item for item in findings)
    assert any("结论及主要创新点" in item for item in findings)


def test_ensure_manual_toc_abstract_page_boundary_inserts_break_before_abstract_heading():
    service = WordCOMService()
    paragraphs = [
        FakeInfoParagraph("目录", 1),
        FakeInfoParagraph("摘要\tI", 1),
        FakeInfoParagraph("3.1 热处理菜籽油中的脂质成分变化\t8", 1),
        FakeInfoParagraph("摘要", 1),
        FakeInfoParagraph("油脂热氧化会重构分子组成。", 2),
    ]
    document = FakeInfoDocument(paragraphs)
    inserted: list[tuple[FakeInfoParagraph, int | None]] = []
    service._insert_section_break_before = lambda paragraph, *, paragraph_index=None: inserted.append(
        (paragraph, paragraph_index)
    )

    service._ensure_manual_toc_abstract_page_boundary(document, 3)

    assert inserted == [(paragraphs[3], 4)]


def test_ensure_manual_toc_abstract_page_boundary_uses_actual_abstract_marker_when_last_toc_index_overshoots():
    service = WordCOMService()
    paragraphs = [
        FakeInfoParagraph("目录", 1),
        FakeInfoParagraph("摘要\tI", 1),
        FakeInfoParagraph("Abstract\tII", 1),
        FakeInfoParagraph("第一章 引言\t1", 1),
        FakeInfoParagraph("摘要", 1),
        FakeInfoParagraph("油脂热氧化会重构分子组成。", 2),
    ]
    document = FakeInfoDocument(paragraphs)
    inserted: list[tuple[FakeInfoParagraph, int | None]] = []
    service._insert_section_break_before = lambda paragraph, *, paragraph_index=None: inserted.append(
        (paragraph, paragraph_index)
    )

    service._ensure_manual_toc_abstract_page_boundary(document, 5)

    assert inserted == [(paragraphs[4], 5)]

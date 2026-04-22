from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile

from docx import Document

from thesis_formatter.models import FormattingSpec
from thesis_formatter.services.word_com_service import WordCOMService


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
    def __init__(self, text: str, *, style_name: str = "正文", list_string: str = "") -> None:
        self.Text = text
        self.Font = FakeWordFont()
        self.ParagraphFormat = FakeWordParagraphFormat()
        self.Style = FakeWordStyle(style_name)
        self.Fields = type("Fields", (), {"Count": 0})()
        self.OMaths = type("OMaths", (), {"Count": 0})()
        self.ListFormat = FakeWordListFormat(list_string=list_string)


class FakeWordParagraph:
    def __init__(self, text: str, *, style_name: str = "正文", list_string: str = "") -> None:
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
            "正文": FakeWordStyle("正文"),
        }

    def Styles(self, alias: str):
        if alias in self._styles:
            return self._styles[alias]
        raise KeyError(alias)


def test_stabilize_caption_styles_reapplies_center_and_bold_for_bilingual_figure_captions():
    service = WordCOMService()
    paragraphs = [
        FakeWordParagraph("图3-1 （A）菜籽油脂质分类统计;（B）脂质分类含量分布统计"),
        FakeWordParagraph(
            "Figure 3-1 (A) Lipid class composition of rapeseed oil; (B) Distribution of lipid class abundance"
        ),
    ]
    document = FakeReferenceDocument(paragraphs)
    paragraphs[0].Range.ParagraphFormat.Alignment = 3
    paragraphs[0].Range.Font.Bold = False
    paragraphs[1].Range.ParagraphFormat.Alignment = 3
    paragraphs[1].Range.Font.Bold = False

    service._stabilize_caption_styles(document, FormattingSpec.empty())

    assert paragraphs[0].Alignment == 1
    assert paragraphs[0].Range.ParagraphFormat.Alignment == 1
    assert paragraphs[0].Range.Font.Bold is True
    assert paragraphs[1].Alignment == 1
    assert paragraphs[1].Range.ParagraphFormat.Alignment == 1
    assert paragraphs[1].Range.Font.Bold is True
    assert paragraphs[1].Range.Font.NameAscii == "Times New Roman"


def test_normalize_temperature_text_uses_chinese_and_english_celsius_forms():
    service = WordCOMService()

    assert (
        service._normalize_temperature_text("在180 ± 2 °C下每天加热12 h。", prefer_celsius_symbol=True)
        == "在180 ± 2 ℃下每天加热12 h。"
    )
    assert (
        service._normalize_temperature_text("Heated at 180 ℃ for 12 h.", prefer_celsius_symbol=False)
        == "Heated at 180 °C for 12 h."
    )


def test_abstract_keyword_descriptor_clears_first_line_indent_and_left_aligns():
    service = WordCOMService()
    spec = FormattingSpec.empty()

    zh = service._abstract_keyword_descriptor(spec, english=False)
    en = service._abstract_keyword_descriptor(spec, english=True)

    assert zh["alignment"] == "left"
    assert zh["first_line_chars"] == 0.0
    assert zh["line_spacing"] == 20.0
    assert en["alignment"] == "left"
    assert en["first_line_chars"] == 0.0
    assert en["font_name_ascii"] == "Times New Roman"


def test_manual_toc_descriptor_uses_spec_values_not_hardcoded():
    service = WordCOMService()
    spec = FormattingSpec.empty()
    spec.body_styles["abstract"]["font_name"] = "仿宋"
    spec.body_styles["abstract"]["font_name_far_east"] = "仿宋"
    spec.body_styles["abstract"]["line_spacing"] = 24.0

    descriptor = service._manual_toc_descriptor(spec)

    assert descriptor["font_name"] == "仿宋"
    assert descriptor["font_name_far_east"] == "仿宋"
    assert descriptor["line_spacing"] == 24.0
    assert descriptor["alignment"] == "left"
    assert descriptor["first_line_chars"] == 0.0


def test_normalize_keyword_paragraph_indents_in_docx_removes_first_line_indent(tmp_path):
    service = WordCOMService()
    path = Path(tmp_path) / "keywords.docx"
    document = Document()
    document.add_paragraph("关键词：菜籽油；热氧化")
    document.add_paragraph("Keywords: rapeseed oil; thermal oxidation")
    document.save(path)

    with ZipFile(path, "a") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        paragraphs = root.findall(".//w:body/w:p", ns)
        for paragraph in paragraphs:
            text = "".join(node.text or "" for node in paragraph.findall(".//w:t", ns))
            if not text.startswith(("关键词", "Keywords")):
                continue
            ppr = paragraph.find("w:pPr", ns)
            if ppr is None:
                ppr = ET.SubElement(paragraph, "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}pPr")
            ind = ppr.find("w:ind", ns)
            if ind is None:
                ind = ET.SubElement(ppr, "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}ind")
            ind.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}firstLine", "480")
            ind.set("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}firstLineChars", "200")
        zf.writestr("word/document.xml", ET.tostring(root, encoding="utf-8", xml_declaration=True))

    service._normalize_keyword_paragraph_indents_in_docx(path)

    with ZipFile(path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
        ns = {"w": "http://schemas.openxmlformats.org/wordprocessingml/2006/main"}
        paragraphs = root.findall(".//w:body/w:p", ns)
        for paragraph in paragraphs:
            text = "".join(node.text or "" for node in paragraph.findall(".//w:t", ns))
            if not text.startswith(("关键词", "Keywords")):
                continue
            ppr = paragraph.find("w:pPr", ns)
            ind = ppr.find("w:ind", ns)
            assert ind.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}firstLine") in {None, "0"}
            assert ind.get("{http://schemas.openxmlformats.org/wordprocessingml/2006/main}firstLineChars") in {None, "0"}


def test_normalize_keyword_paragraph_indents_in_docx_preserves_root_namespaces(tmp_path):
    service = WordCOMService()
    path = Path(tmp_path) / "keywords-ns.docx"
    document = Document()
    document.add_paragraph("Keywords: rapeseed oil; thermal oxidation")
    document.save(path)

    namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    with ZipFile(path, "a") as zf:
        xml = zf.read("word/document.xml").decode("utf-8")
        if 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"' not in xml:
            xml = xml.replace(
                "<w:document ",
                '<w:document xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml" ',
                1,
            )
        if 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"' not in xml:
            xml = xml.replace(
                "<w:document ",
                '<w:document xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml" ',
                1,
            )
        if 'xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006"' not in xml:
            xml = xml.replace(
                "<w:document ",
                '<w:document xmlns:mc="http://schemas.openxmlformats.org/markup-compatibility/2006" ',
                1,
            )
        if 'mc:Ignorable="' in xml:
            xml = xml.replace('mc:Ignorable="', 'mc:Ignorable="w14 w15 ', 1)
        else:
            xml = xml.replace("<w:document ", '<w:document mc:Ignorable="w14 w15" ', 1)
        xml = xml.replace(
            "<w:pPr>",
            '<w:pPr><w:ind w:firstLine="480" w:firstLineChars="200"/>',
            1,
        )
        zf.writestr("word/document.xml", xml.encode("utf-8"))

    service._normalize_keyword_paragraph_indents_in_docx(path)

    with ZipFile(path) as zf:
        xml = zf.read("word/document.xml").decode("utf-8")
        assert 'mc:Ignorable="' in xml
        assert "w14" in xml and "w15" in xml
        assert 'xmlns:w14="http://schemas.microsoft.com/office/word/2010/wordml"' in xml
        assert 'xmlns:w15="http://schemas.microsoft.com/office/word/2012/wordml"' in xml


def test_normalize_generated_paragraphs_in_docx_fixes_toc_entries_section_carriers_and_drawing_blocks(tmp_path):
    service = WordCOMService()
    path = Path(tmp_path) / "generated.docx"
    document = Document()
    document.add_paragraph("目录")
    document.add_paragraph("摘要\tI")
    document.add_paragraph("3.1 热处理菜籽油中的脂质成分变化\t8")
    document.add_paragraph("")
    document.add_paragraph("摘要")
    document.add_paragraph("")
    document.save(path)

    namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ns = {"w": namespace}

    def qn(tag: str) -> str:
        return f"{{{namespace}}}{tag}"

    with ZipFile(path, "a") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
        paragraphs = root.findall(".//w:body/w:p", ns)

        title_ppr = ET.SubElement(paragraphs[0], qn("pPr"))
        title_ind = ET.SubElement(title_ppr, qn("ind"))
        title_ind.set(qn("firstLine"), "643")
        title_ind.set(qn("firstLineChars"), "0")

        for paragraph in (paragraphs[1], paragraphs[2]):
            ppr = ET.SubElement(paragraph, qn("pPr"))
            ind = ET.SubElement(ppr, qn("ind"))
            ind.set(qn("firstLine"), "480")
            ind.set(qn("firstLineChars"), "200")

        carrier_ppr = ET.SubElement(paragraphs[3], qn("pPr"))
        ET.SubElement(carrier_ppr, qn("pStyle")).set(qn("val"), "1")
        spacing = ET.SubElement(carrier_ppr, qn("spacing"))
        spacing.set(qn("after"), "360")
        spacing.set(qn("line"), "240")
        spacing.set(qn("lineRule"), "auto")
        ind = ET.SubElement(carrier_ppr, qn("ind"))
        ind.set(qn("firstLine"), "480")
        ET.SubElement(carrier_ppr, qn("jc")).set(qn("val"), "center")
        ET.SubElement(carrier_ppr, qn("sectPr"))

        drawing_ppr = ET.SubElement(paragraphs[5], qn("pPr"))
        drawing_ind = ET.SubElement(drawing_ppr, qn("ind"))
        drawing_ind.set(qn("firstLine"), "480")
        drawing_ind.set(qn("firstLineChars"), "200")
        run = ET.SubElement(paragraphs[5], qn("r"))
        ET.SubElement(run, qn("drawing"))

        zf.writestr("word/document.xml", ET.tostring(root, encoding="utf-8", xml_declaration=True))

    service._normalize_generated_paragraphs_in_docx(path)

    with ZipFile(path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
        paragraphs = root.findall(".//w:body/w:p", ns)

        title_ppr = paragraphs[0].find("w:pPr", ns)
        title_ind = title_ppr.find("w:ind", ns)
        title_jc = title_ppr.find("w:jc", ns)
        assert title_ind.get(qn("firstLine")) in {None, "0"}
        assert title_ind.get(qn("firstLineChars")) in {None, "0"}
        assert title_jc.get(qn("val")) == "center"

        toc_entry_ppr = paragraphs[1].find("w:pPr", ns)
        toc_entry_ind = toc_entry_ppr.find("w:ind", ns)
        toc_entry_jc = toc_entry_ppr.find("w:jc", ns)
        toc_entry_tabs = toc_entry_ppr.find("w:tabs", ns)
        assert toc_entry_ind.get(qn("firstLine")) in {None, "0"}
        assert toc_entry_ind.get(qn("firstLineChars")) in {None, "0"}
        assert toc_entry_jc.get(qn("val")) == "left"
        assert toc_entry_tabs is not None

        second_level_ppr = paragraphs[2].find("w:pPr", ns)
        second_level_ind = second_level_ppr.find("w:ind", ns)
        assert second_level_ind.get(qn("left")) == "420"
        assert second_level_ind.get(qn("firstLine")) in {None, "0"}
        moved_sectpr = second_level_ppr.find("w:sectPr", ns)
        moved_pgnum = moved_sectpr.find("w:pgNumType", ns)
        assert moved_sectpr is not None
        assert moved_pgnum.get(qn("fmt")) == "lowerRoman"
        assert moved_pgnum.get(qn("start")) == "1"

        assert len(paragraphs) == 5

        drawing_ppr = paragraphs[4].find("w:pPr", ns)
        drawing_ind = drawing_ppr.find("w:ind", ns)
        drawing_jc = drawing_ppr.find("w:jc", ns)
        assert drawing_ind.get(qn("firstLine")) in {None, "0"}
        assert drawing_ind.get(qn("firstLineChars")) in {None, "0"}
        assert drawing_jc.get(qn("val")) == "center"


def test_normalize_generated_paragraphs_in_docx_preserves_sectpr_on_existing_toc_entry(tmp_path):
    service = WordCOMService()
    path = Path(tmp_path) / "generated-sectpr.docx"
    document = Document()
    document.add_paragraph("目录")
    document.add_paragraph("摘要\tI")
    document.add_paragraph("摘要")
    document.save(path)

    namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ns = {"w": namespace}

    def qn(tag: str) -> str:
        return f"{{{namespace}}}{tag}"

    with ZipFile(path, "a") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
        paragraphs = root.findall(".//w:body/w:p", ns)
        toc_entry_ppr = ET.SubElement(paragraphs[1], qn("pPr"))
        ind = ET.SubElement(toc_entry_ppr, qn("ind"))
        ind.set(qn("firstLine"), "480")
        ind.set(qn("firstLineChars"), "200")
        sectpr = ET.SubElement(toc_entry_ppr, qn("sectPr"))
        ET.SubElement(sectpr, qn("pgNumType")).set(qn("fmt"), "upperRoman")
        zf.writestr("word/document.xml", ET.tostring(root, encoding="utf-8", xml_declaration=True))

    service._normalize_generated_paragraphs_in_docx(path)

    with ZipFile(path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
        paragraphs = root.findall(".//w:body/w:p", ns)
        toc_entry_ppr = paragraphs[1].find("w:pPr", ns)
        sectpr = toc_entry_ppr.find("w:sectPr", ns)
        pgnum = sectpr.find("w:pgNumType", ns)
        assert sectpr is not None
        assert pgnum is not None


def test_normalize_generated_paragraphs_preserves_existing_section_properties_on_toc_entry(tmp_path):
    service = WordCOMService()
    path = Path(tmp_path) / "toc-sectpr.docx"
    document = Document()
    document.add_paragraph("\u76ee\u5f55")
    document.add_paragraph("\u6458\u8981\tI")
    document.add_paragraph("\u6458\u8981")
    document.save(path)

    namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
    ns = {"w": namespace}

    def qn(tag: str) -> str:
        return f"{{{namespace}}}{tag}"

    with ZipFile(path, "a") as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
        paragraphs = root.findall(".//w:body/w:p", ns)
        ppr = ET.SubElement(paragraphs[1], qn("pPr"))
        ET.SubElement(ppr, qn("ind")).set(qn("firstLine"), "480")
        sectpr = ET.SubElement(ppr, qn("sectPr"))
        pgnum = ET.SubElement(sectpr, qn("pgNumType"))
        pgnum.set(qn("fmt"), "lowerRoman")
        pgnum.set(qn("start"), "1")
        zf.writestr("word/document.xml", ET.tostring(root, encoding="utf-8", xml_declaration=True))

    service._normalize_generated_paragraphs_in_docx(path)

    with ZipFile(path) as zf:
        root = ET.fromstring(zf.read("word/document.xml"))
        paragraphs = root.findall(".//w:body/w:p", ns)
        ppr = paragraphs[1].find("w:pPr", ns)
        sectpr = ppr.find("w:sectPr", ns)
        pgnum = sectpr.find("w:pgNumType", ns)
        assert sectpr is not None
        assert pgnum.get(qn("fmt")) == "lowerRoman"
        assert pgnum.get(qn("start")) == "1"


def test_normalize_generated_paragraphs_is_idempotent_for_toc_and_front_matter(tmp_path):
    service = WordCOMService()
    path = Path(tmp_path) / "idempotent.docx"
    document = Document()
    document.add_paragraph("\u76ee\u5f55")
    document.add_paragraph("\u6458\u8981\tI")
    document.add_paragraph("Abstract\tII")
    document.add_paragraph("\u6458\u8981")
    document.add_paragraph("Abstract")
    document.add_paragraph("\u7b2c\u4e00\u7ae0 \u5f15\u8a00")
    document.save(path)

    service._normalize_generated_paragraphs_in_docx(path)
    first_xml = ZipFile(path).read("word/document.xml")
    service._normalize_generated_paragraphs_in_docx(path)
    second_xml = ZipFile(path).read("word/document.xml")

    assert first_xml == second_xml

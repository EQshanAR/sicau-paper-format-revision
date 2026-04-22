from pathlib import Path

from docx import Document
import pytest

from thesis_formatter.services.document_map_service import DocumentMapService


def _resolve_real_sample_path() -> Path | None:
    test_file = Path(__file__).resolve()
    candidates = [
        test_file.parents[4] / "菜籽油热处理过程中甘油三酯的组学变化研究.docx",
        test_file.parents[3] / "tmp" / "source-thesis.docx",
        test_file.parents[3] / "output" / "doc" / "real-run" / "菜籽油热处理过程中甘油三酯的组学变化研究-formatted.docx",
    ]
    return next((path for path in candidates if path.exists()), None)


def test_document_map_service_detects_sections_from_real_sample():
    service = DocumentMapService()
    sample_path = _resolve_real_sample_path()
    if sample_path is None:
        pytest.skip("No real sample thesis document is available in this workspace.")

    document_map = service.detect(sample_path)
    labels = [section.label for section in document_map.sections]

    assert "中文摘要" in labels
    assert "论文正文" in labels
    assert "参考文献" in labels
    assert "封面" in document_map.missing_sections
    assert "作者简历" in document_map.missing_sections


def test_document_map_service_detects_appendix_and_acknowledgements_in_synthetic_docx(tmp_path):
    doc_path = tmp_path / "structured.docx"
    doc = Document()
    doc.add_paragraph("四川农业大学")
    doc.add_paragraph("学位论文答辩委员会名单")
    doc.add_paragraph("目录")
    doc.add_paragraph("摘 要")
    doc.add_paragraph("这里是中文摘要。")
    doc.add_paragraph("Abstract")
    doc.add_paragraph("This is the english abstract.")
    doc.add_paragraph("1. 引言", style="Heading 1")
    doc.add_paragraph("正文内容。")
    doc.add_paragraph("参考文献")
    doc.add_paragraph("示例文献。")
    doc.add_paragraph("致谢")
    doc.add_paragraph("感谢导师。")
    doc.add_paragraph("附录一 实验补充数据")
    doc.add_paragraph("附录内容。")
    doc.add_paragraph("作者简历")
    doc.add_paragraph("张三，四川农业大学。")
    doc.save(doc_path)

    document_map = DocumentMapService().detect(doc_path)
    keys = [section.key for section in document_map.sections]

    assert "committee" in keys
    assert "toc" in keys
    assert "chinese-abstract" in keys
    assert "english-abstract" in keys
    assert "body" in keys
    assert "references" in keys
    assert "acknowledgements" in keys
    assert "appendix" in keys
    assert "resume" in keys
    assert "封面" not in document_map.missing_sections


def test_document_map_detects_new_thesis_without_toc(tmp_path):
    path = tmp_path / "new-no-toc.docx"
    document = Document()
    document.add_paragraph("摘要")
    document.add_paragraph("本文研究菜籽油热氧化。")
    document.add_paragraph("Abstract")
    document.add_paragraph("This study investigates rapeseed oil.")
    document.add_paragraph("第一章 引言")
    document.add_paragraph("正文开始。")
    document.add_paragraph("参考文献")
    document.add_paragraph("[1] Example reference.")
    document.save(path)

    result = DocumentMapService().detect(path)
    labels = [section.label for section in result.sections]

    assert "中文摘要" in labels
    assert "英文摘要" in labels
    assert "论文正文" in labels
    assert "参考文献" in labels


def test_document_map_detects_reference_heading_with_suffix(tmp_path):
    path = tmp_path / "new-reference-suffix.docx"
    document = Document()
    document.add_paragraph("中文摘要")
    document.add_paragraph("Abstract")
    document.add_paragraph("第1章 绪论")
    document.add_paragraph("主要内容。")
    document.add_paragraph("参考文献 References")
    document.add_paragraph("[1] Example reference.")
    document.save(path)

    result = DocumentMapService().detect(path)
    labels = [section.label for section in result.sections]

    assert "中文摘要" in labels
    assert "参考文献" in labels

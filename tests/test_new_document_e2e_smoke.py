import os
from pathlib import Path

from docx import Document
import pytest

from thesis_formatter.models import FormattingSpec
from thesis_formatter.services.word_com_service import WordCOMService


@pytest.mark.skipif(os.environ.get("THESIS_FORMATTER_WORD_E2E") != "1", reason="Word COM e2e smoke is opt-in")
def test_new_synthetic_thesis_can_be_processed_end_to_end(tmp_path):
    source = Path(tmp_path) / "new-thesis.docx"
    document = Document()
    document.add_paragraph("摘要")
    document.add_paragraph("本文研究菜籽油热氧化过程中的脂质变化。")
    document.add_paragraph("关键词：菜籽油；热氧化")
    document.add_paragraph("Abstract")
    document.add_paragraph("This study investigates lipid changes in thermally oxidized rapeseed oil.")
    document.add_paragraph("Keywords: rapeseed oil; thermal oxidation")
    document.add_paragraph("第一章 引言")
    document.add_paragraph("菜籽油热处理会引起复杂变化。")
    document.add_paragraph("参考文献")
    document.add_paragraph("Junsai T. Example reference[J]. Foods, 2021, 10(11): 2795.")
    document.save(source)

    output = Path(tmp_path) / "new-thesis-output.docx"
    service = WordCOMService()
    try:
        report = service.process_document(source, output, FormattingSpec.empty())
    finally:
        service.shutdown()

    assert output.exists()
    assert report.warnings == []
    assert not getattr(report, "audit_findings", [])

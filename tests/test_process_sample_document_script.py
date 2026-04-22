from pathlib import Path


def test_process_sample_document_script_exists_and_documents_required_arguments():
    path = Path("scripts/process_sample_document.py")
    text = path.read_text(encoding="utf-8")

    assert "argparse" in text
    assert "--input" in text
    assert "--output-dir" in text
    assert "WordCOMService" in text
    assert "FormattingSpec.empty()" in text
    assert "shutdown()" in text

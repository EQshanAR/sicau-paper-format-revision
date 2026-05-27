from pathlib import Path
import json
import subprocess
import sys

from docx import Document


def test_audit_format_pipeline_script_writes_expected_outputs(tmp_path):
    paper = Path(tmp_path) / "paper.docx"
    out = Path(tmp_path) / "audit"
    document = Document()
    document.add_paragraph("摘要")
    document.add_paragraph("这是摘要正文。")
    document.add_paragraph("第一章 引言")
    document.add_paragraph("这是正文。")
    document.save(paper)

    result = subprocess.run(
        [
            sys.executable,
            "scripts/audit_format_pipeline.py",
            "--paper",
            str(paper),
            "--out",
            str(out),
            "--no-word-com",
        ],
        cwd=Path(__file__).resolve().parents[1],
        text=True,
        capture_output=True,
        check=False,
    )

    assert result.returncode == 0, result.stderr
    assert (out / "requirements.json").exists()
    assert (out / "requirements.md").exists()
    assert (out / "actual_format.json").exists()
    assert (out / "format_audit.json").exists()
    assert (out / "format_audit.md").exists()
    assert (out / "format_audit.html").exists()
    assert (out / "patch_plan.json").exists()
    audit = json.loads((out / "format_audit.json").read_text(encoding="utf-8"))
    assert audit["schema_version"] == "format-audit-v1"


def test_audit_format_pipeline_script_runs_with_clean_src_layout(tmp_path):
    paper = Path(tmp_path) / "paper.docx"
    out = Path(tmp_path) / "audit-clean"
    script = Path(__file__).resolve().parents[1] / "scripts" / "audit_format_pipeline.py"
    document = Document()
    document.add_paragraph("正文")
    document.save(paper)

    result = subprocess.run(
        [
            sys.executable,
            str(script),
            "--paper",
            str(paper),
            "--out",
            str(out),
            "--no-word-com",
        ],
        cwd=tmp_path,
        text=True,
        capture_output=True,
        check=False,
    )

    assert result.returncode == 0, result.stderr
    assert (out / "format_audit.json").exists()

from pathlib import Path
import json
import subprocess
import sys

from docx import Document
from docx.shared import Pt


def test_apply_format_patches_script_writes_docx_and_changes(tmp_path):
    paper = Path(tmp_path) / "paper.docx"
    output = Path(tmp_path) / "patched.docx"
    patch_plan = Path(tmp_path) / "patch_plan.json"
    document = Document()
    run = document.add_paragraph().add_run("这是正文。")
    run.font.size = Pt(10.5)
    document.save(paper)
    patch_plan.write_text(
        json.dumps(
            {
                "schema_version": "format-patch-plan-v1",
                "auto_fixable": [
                    {
                        "rule_id": "body_styles.body.font_size_pt",
                        "target": "body",
                        "property": "font_size_pt",
                        "expected": 12.0,
                        "actual": 10.5,
                        "location": "paragraph 1",
                    }
                ],
                "manual_review": [],
                "skipped": [],
            },
            ensure_ascii=False,
        ),
        encoding="utf-8",
    )

    result = subprocess.run(
        [
            sys.executable,
            "scripts/apply_format_patches.py",
            "--paper",
            str(paper),
            "--patch-plan",
            str(patch_plan),
            "--out",
            str(output),
            "--no-word-com",
        ],
        cwd=Path(__file__).resolve().parents[1],
        text=True,
        capture_output=True,
        check=False,
    )

    assert result.returncode == 0, result.stderr
    assert output.exists()
    assert output.with_suffix(".changes.json").exists()
    assert output.with_suffix(".changes.md").exists()
    assert Document(output).paragraphs[0].runs[0].font.size.pt == 12.0


def test_apply_format_patches_script_rejects_existing_changes_sidecar(tmp_path):
    paper = Path(tmp_path) / "paper.docx"
    output = Path(tmp_path) / "patched.docx"
    patch_plan = Path(tmp_path) / "patch_plan.json"
    sidecar = output.with_suffix(".changes.json")
    document = Document()
    document.add_paragraph("正文")
    document.save(paper)
    patch_plan.write_text(
        json.dumps({"schema_version": "format-patch-plan-v1", "auto_fixable": []}),
        encoding="utf-8",
    )
    sidecar.write_text("keep me", encoding="utf-8")

    result = subprocess.run(
        [
            sys.executable,
            "scripts/apply_format_patches.py",
            "--paper",
            str(paper),
            "--patch-plan",
            str(patch_plan),
            "--out",
            str(output),
            "--no-word-com",
        ],
        cwd=Path(__file__).resolve().parents[1],
        text=True,
        capture_output=True,
        check=False,
    )

    assert result.returncode != 0
    assert "already exists" in result.stderr
    assert not output.exists()
    assert sidecar.read_text(encoding="utf-8") == "keep me"


def test_apply_format_patches_script_runs_with_clean_src_layout(tmp_path):
    paper = Path(tmp_path) / "paper.docx"
    output = Path(tmp_path) / "patched.docx"
    patch_plan = Path(tmp_path) / "patch_plan.json"
    script = Path(__file__).resolve().parents[1] / "scripts" / "apply_format_patches.py"
    document = Document()
    document.add_paragraph("正文")
    document.save(paper)
    patch_plan.write_text(
        json.dumps({"schema_version": "format-patch-plan-v1", "auto_fixable": []}),
        encoding="utf-8",
    )

    result = subprocess.run(
        [
            sys.executable,
            str(script),
            "--paper",
            str(paper),
            "--patch-plan",
            str(patch_plan),
            "--out",
            str(output),
            "--no-word-com",
        ],
        cwd=tmp_path,
        text=True,
        capture_output=True,
        check=False,
    )

    assert result.returncode == 0, result.stderr
    assert output.exists()
    assert output.with_suffix(".changes.json").exists()

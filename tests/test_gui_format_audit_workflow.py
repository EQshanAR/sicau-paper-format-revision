import os
from pathlib import Path

import pytest
from docx import Document
from docx.shared import Pt

from thesis_formatter.models import FormattingSpec


def _make_docx(path: Path) -> None:
    document = Document()
    run = document.add_paragraph().add_run("这是正文。")
    run.font.size = Pt(10.5)
    document.save(path)


def test_run_format_audit_writes_gui_named_outputs(tmp_path):
    from thesis_formatter.ui.format_audit_panel import run_format_audit

    source = tmp_path / "paper.docx"
    output_dir = tmp_path / "audit"
    _make_docx(source)

    result = run_format_audit(
        source_path=source,
        output_dir=output_dir,
        spec=FormattingSpec.empty(),
        prefer_word_com=False,
    )

    expected_names = {
        "rules.json",
        "rules.md",
        "snapshot.json",
        "audit.json",
        "audit.md",
        "audit.html",
        "patch_plan.json",
    }
    assert expected_names == {path.name for path in result.output_paths}
    assert all((output_dir / name).exists() for name in expected_names)
    assert set(result.audit_summary) >= {"total", "passed", "failed", "needs_review"}
    assert set(result.patch_plan_summary) == {"auto_fixable", "manual_review", "skipped"}


def test_apply_safe_fixes_writes_changes_and_rejects_source_overwrite(tmp_path):
    from thesis_formatter.ui.format_audit_panel import apply_safe_fixes, write_json

    source = tmp_path / "paper.docx"
    patch_plan_path = tmp_path / "patch_plan.json"
    output = tmp_path / "paper.safe-fixed.docx"
    _make_docx(source)
    write_json(
        patch_plan_path,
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
    )

    with pytest.raises(ValueError, match="must be different"):
        apply_safe_fixes(
            source_path=source,
            patch_plan_path=patch_plan_path,
            output_path=source,
            prefer_word_com=False,
        )

    result = apply_safe_fixes(
        source_path=source,
        patch_plan_path=patch_plan_path,
        output_path=output,
        prefer_word_com=False,
    )

    assert output.exists()
    assert output.with_suffix(".changes.json").exists()
    assert output.with_suffix(".changes.md").exists()
    assert result.change_summary["applied"] == 1
    assert result.change_summary["skipped"] == 0
    assert Document(source).paragraphs[0].runs[0].font.size.pt == 10.5
    assert Document(output).paragraphs[0].runs[0].font.size.pt == 12.0


def test_apply_safe_fixes_rejects_existing_changes_sidecar(tmp_path):
    from thesis_formatter.ui.format_audit_panel import apply_safe_fixes, write_json

    source = tmp_path / "paper.docx"
    patch_plan_path = tmp_path / "patch_plan.json"
    output = tmp_path / "paper.safe-fixed.docx"
    existing_sidecar = output.with_suffix(".changes.md")
    _make_docx(source)
    existing_sidecar.write_text("keep me", encoding="utf-8")
    write_json(
        patch_plan_path,
        {
            "schema_version": "format-patch-plan-v1",
            "auto_fixable": [],
            "manual_review": [],
            "skipped": [],
        },
    )

    with pytest.raises(ValueError, match="already exists"):
        apply_safe_fixes(
            source_path=source,
            patch_plan_path=patch_plan_path,
            output_path=output,
            prefer_word_com=False,
        )

    assert not output.exists()
    assert existing_sidecar.read_text(encoding="utf-8") == "keep me"


def test_format_audit_panel_constructs_without_visible_window(tmp_path):
    pytest.importorskip("PySide6")
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

    from PySide6.QtWidgets import QApplication

    from thesis_formatter.models import RuleTemplate
    from thesis_formatter.ui.format_audit_panel import FormatAuditPanel

    class TemplateStoreStub:
        def list_templates(self):
            return [RuleTemplate.create(name="测试模板", spec=FormattingSpec.empty())]

        def load(self, template_id):
            return self.list_templates()[0]

    class MainWindowStub:
        template_store = TemplateStoreStub()

    app = QApplication.instance() or QApplication([])
    panel = FormatAuditPanel(MainWindowStub())
    panel.refresh()

    assert panel.template_combo.itemText(0) == "默认规则 / Default FormattingSpec"
    assert panel.template_combo.count() == 2
    assert panel.run_audit_button.text() == "运行审查 / Run Audit"
    assert panel.apply_fixes_button.text() == "应用安全修复 / Apply Safe Fixes"
    panel.deleteLater()
    app.processEvents()


def test_main_window_navigation_contains_format_audit(monkeypatch):
    pytest.importorskip("PySide6")
    os.environ.setdefault("QT_QPA_PLATFORM", "offscreen")

    from PySide6.QtWidgets import QApplication

    from thesis_formatter.models import EnvironmentStatus
    import thesis_formatter.ui.main_window as main_window_module

    class TemplateStoreStub:
        def list_templates(self):
            return []

    class ReportServiceStub:
        def list_reports(self):
            return []

    class DocumentServiceStub:
        def shutdown(self):
            return None

    class EnvironmentServiceStub:
        def __init__(self, document_service):
            self.document_service = document_service

        def collect(self):
            return EnvironmentStatus(backend_name="test", dependencies=[])

    monkeypatch.setattr(main_window_module, "TemplateStore", TemplateStoreStub)
    monkeypatch.setattr(main_window_module, "ReportService", ReportServiceStub)
    monkeypatch.setattr(main_window_module, "DocumentProcessingService", DocumentServiceStub)
    monkeypatch.setattr(main_window_module, "EnvironmentService", EnvironmentServiceStub)

    app = QApplication.instance() or QApplication([])
    window = main_window_module.MainWindow()

    labels = [window.navigation.item(index).text() for index in range(window.navigation.count())]
    assert "格式审查 / Format Audit" in labels
    assert window.stack.count() == len(labels)
    window.close()
    app.processEvents()

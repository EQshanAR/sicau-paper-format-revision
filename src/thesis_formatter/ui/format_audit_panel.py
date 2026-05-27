from __future__ import annotations

from dataclasses import dataclass
import json
from pathlib import Path
from typing import Any

from PySide6.QtCore import QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QMessageBox,
    QPushButton,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from thesis_formatter.models import FormattingSpec
from thesis_formatter.services.format_audit_report_service import FormatAuditReportService
from thesis_formatter.services.format_diff_service import FormatDiffService
from thesis_formatter.services.format_patch_apply_service import FormatPatchApplyService
from thesis_formatter.services.format_patch_plan_service import FormatPatchPlanService
from thesis_formatter.services.format_snapshot_service import FormatSnapshotService
from thesis_formatter.services.rule_export_service import RuleExportService


@dataclass(frozen=True)
class AuditRunResult:
    output_paths: list[Path]
    audit_summary: dict[str, int]
    patch_plan_summary: dict[str, int]
    warnings: list[str]
    patch_plan_path: Path


@dataclass(frozen=True)
class PatchApplyResult:
    output_path: Path
    changes_json_path: Path
    changes_md_path: Path
    change_summary: dict[str, int]
    warnings: list[str]


def write_json(path: str | Path, payload: object) -> None:
    target = Path(path)
    target.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def read_json(path: str | Path) -> dict[str, object]:
    payload = json.loads(Path(path).read_text(encoding="utf-8"))
    if not isinstance(payload, dict):
        raise ValueError(f"Expected a JSON object: {path}")
    return payload


def run_format_audit(
    *,
    source_path: str | Path,
    output_dir: str | Path,
    spec: FormattingSpec,
    prefer_word_com: bool = True,
) -> AuditRunResult:
    source = Path(source_path).expanduser().resolve()
    destination = Path(output_dir).expanduser().resolve()
    if not source.exists():
        raise FileNotFoundError(f"Input DOCX not found: {source}")
    if source.suffix.lower() != ".docx":
        raise ValueError("Input file must be a .docx document.")

    destination.mkdir(parents=True, exist_ok=True)

    rule_export_service = RuleExportService()
    snapshot_service = FormatSnapshotService(prefer_word_com=prefer_word_com)
    diff_service = FormatDiffService()
    patch_plan_service = FormatPatchPlanService()
    report_service = FormatAuditReportService()

    rules = rule_export_service.export_jsonable(spec)
    rules_markdown = rule_export_service.render_markdown(spec)
    snapshot = snapshot_service.snapshot_docx(source)
    audit = diff_service.diff(rules, snapshot)
    patch_plan = patch_plan_service.build_patch_plan(audit)
    audit_markdown = report_service.render_markdown(audit)
    audit_html = report_service.render_html(audit)

    output_paths = [
        destination / "rules.json",
        destination / "rules.md",
        destination / "snapshot.json",
        destination / "audit.json",
        destination / "audit.md",
        destination / "audit.html",
        destination / "patch_plan.json",
    ]

    write_json(output_paths[0], rules)
    output_paths[1].write_text(rules_markdown, encoding="utf-8")
    write_json(output_paths[2], snapshot)
    write_json(output_paths[3], audit)
    output_paths[4].write_text(audit_markdown, encoding="utf-8")
    output_paths[5].write_text(audit_html, encoding="utf-8")
    write_json(output_paths[6], patch_plan)

    return AuditRunResult(
        output_paths=output_paths,
        audit_summary=_int_summary(audit.get("summary"), ("total", "passed", "failed", "needs_review")),
        patch_plan_summary={
            "auto_fixable": len(_list_payload(patch_plan.get("auto_fixable"))),
            "manual_review": len(_list_payload(patch_plan.get("manual_review"))),
            "skipped": len(_list_payload(patch_plan.get("skipped"))),
        },
        warnings=_string_list(snapshot.get("warnings")),
        patch_plan_path=output_paths[6],
    )


def apply_safe_fixes(
    *,
    source_path: str | Path,
    patch_plan_path: str | Path,
    output_path: str | Path,
    prefer_word_com: bool = True,
) -> PatchApplyResult:
    source = Path(source_path).expanduser().resolve()
    patch_plan_file = Path(patch_plan_path).expanduser().resolve()
    output = Path(output_path).expanduser().resolve()
    if not source.exists():
        raise FileNotFoundError(f"Input DOCX not found: {source}")
    if not patch_plan_file.exists():
        raise FileNotFoundError(f"Patch plan not found: {patch_plan_file}")
    if source == output:
        raise ValueError("Output DOCX must be different from source DOCX.")

    changes_json_path = output.with_suffix(".changes.json")
    changes_md_path = output.with_suffix(".changes.md")
    _ensure_paths_do_not_exist(output, changes_json_path, changes_md_path)

    patch_plan = read_json(patch_plan_file)
    service = FormatPatchApplyService(prefer_word_com=prefer_word_com)
    changes = service.apply_patches(source, output, patch_plan)

    write_json(changes_json_path, changes)
    changes_md_path.write_text(service.render_changes_markdown(changes), encoding="utf-8")

    return PatchApplyResult(
        output_path=output,
        changes_json_path=changes_json_path,
        changes_md_path=changes_md_path,
        change_summary=_int_summary(changes.get("summary"), ("requested", "applied", "skipped")),
        warnings=_string_list(changes.get("warnings")),
    )


class FormatAuditPanel(QWidget):
    def __init__(self, main_window) -> None:
        super().__init__()
        self.main_window = main_window

        layout = QVBoxLayout(self)
        title = QLabel("格式审查 / Format Audit")
        title.setObjectName("pageTitle")
        description = QLabel("对 DOCX 生成格式快照、规则差异审查和安全修复计划；应用修复时始终写入新的 DOCX。")
        description.setWordWrap(True)
        layout.addWidget(title)
        layout.addWidget(description)

        form_widget = QWidget()
        form = QFormLayout(form_widget)

        self.source_edit = QLineEdit()
        self.source_edit.setPlaceholderText("选择待审查的 .docx")
        source_browse = QPushButton("选择 / Browse")
        source_row = QHBoxLayout()
        source_row.addWidget(self.source_edit)
        source_row.addWidget(source_browse)
        form.addRow("输入 DOCX / Input", self._wrap_layout(source_row))

        self.output_dir_edit = QLineEdit()
        self.output_dir_edit.setPlaceholderText("选择审查输出目录")
        output_browse = QPushButton("选择 / Browse")
        output_row = QHBoxLayout()
        output_row.addWidget(self.output_dir_edit)
        output_row.addWidget(output_browse)
        form.addRow("审查目录 / Audit dir", self._wrap_layout(output_row))

        self.template_combo = QComboBox()
        form.addRow("规则模板 / Template", self.template_combo)

        self.patch_plan_edit = QLineEdit()
        self.patch_plan_edit.setPlaceholderText("默认使用审查目录中的 patch_plan.json")
        patch_plan_browse = QPushButton("选择 / Browse")
        patch_plan_row = QHBoxLayout()
        patch_plan_row.addWidget(self.patch_plan_edit)
        patch_plan_row.addWidget(patch_plan_browse)
        form.addRow("补丁计划 / Patch plan", self._wrap_layout(patch_plan_row))

        self.patch_output_edit = QLineEdit()
        self.patch_output_edit.setPlaceholderText("安全修复输出 .docx，不能与源文件相同")
        patch_output_browse = QPushButton("保存为 / Save as")
        patch_output_row = QHBoxLayout()
        patch_output_row.addWidget(self.patch_output_edit)
        patch_output_row.addWidget(patch_output_browse)
        form.addRow("修复输出 / Patched DOCX", self._wrap_layout(patch_output_row))

        self.prefer_word_com_check = QCheckBox("优先使用 Word COM / Prefer Word COM")
        self.prefer_word_com_check.setChecked(True)
        form.addRow("执行后端 / Backend", self.prefer_word_com_check)
        layout.addWidget(form_widget)

        button_row = QHBoxLayout()
        self.run_audit_button = QPushButton("运行审查 / Run Audit")
        self.apply_fixes_button = QPushButton("应用安全修复 / Apply Safe Fixes")
        self.open_output_button = QPushButton("打开审查目录 / Open Audit Dir")
        button_row.addWidget(self.run_audit_button)
        button_row.addWidget(self.apply_fixes_button)
        button_row.addWidget(self.open_output_button)
        button_row.addStretch(1)
        layout.addLayout(button_row)

        self.summary_browser = QTextBrowser()
        self.summary_browser.setOpenExternalLinks(True)
        layout.addWidget(self.summary_browser, stretch=1)

        source_browse.clicked.connect(self._browse_source)
        output_browse.clicked.connect(self._browse_output_dir)
        patch_plan_browse.clicked.connect(self._browse_patch_plan)
        patch_output_browse.clicked.connect(self._browse_patch_output)
        self.run_audit_button.clicked.connect(self._run_audit)
        self.apply_fixes_button.clicked.connect(self._apply_fixes)
        self.open_output_button.clicked.connect(self._open_output_dir)

    def refresh(self) -> None:
        current_id = self.template_combo.currentData()
        self.template_combo.clear()
        self.template_combo.addItem("默认规则 / Default FormattingSpec", None)
        try:
            for template in self.main_window.template_store.list_templates():
                self.template_combo.addItem(f"{template.name} | {template.language}", template.template_id)
        except Exception as exc:
            self._show_warning("Template warning", f"模板列表读取失败：{exc}")
            return

        if current_id:
            index = self.template_combo.findData(current_id)
            if index >= 0:
                self.template_combo.setCurrentIndex(index)

    def _browse_source(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "选择 DOCX", "", "Word Documents (*.docx);;All Files (*.*)")
        if path:
            self.source_edit.setText(path)
            self._fill_default_patch_output()

    def _browse_output_dir(self) -> None:
        path = QFileDialog.getExistingDirectory(self, "选择审查输出目录")
        if path:
            self.output_dir_edit.setText(path)
            self.patch_plan_edit.setText(str(Path(path) / "patch_plan.json"))
            self._fill_default_patch_output()

    def _browse_patch_plan(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "选择 patch_plan.json", "", "JSON (*.json);;All Files (*.*)")
        if path:
            self.patch_plan_edit.setText(path)

    def _browse_patch_output(self) -> None:
        path, _ = QFileDialog.getSaveFileName(self, "保存修复 DOCX", "", "Word Documents (*.docx);;All Files (*.*)")
        if path:
            if not path.lower().endswith(".docx"):
                path = f"{path}.docx"
            self.patch_output_edit.setText(path)

    def _run_audit(self) -> None:
        try:
            source = self._source_path()
            output_dir = self._output_dir()
            result = run_format_audit(
                source_path=source,
                output_dir=output_dir,
                spec=self._selected_spec(),
                prefer_word_com=self.prefer_word_com_check.isChecked(),
            )
        except Exception as exc:
            self._show_warning("Audit warning", str(exc))
            return

        self.patch_plan_edit.setText(str(result.patch_plan_path))
        self._fill_default_patch_output()
        self._render_audit_result(result)

    def _apply_fixes(self) -> None:
        try:
            result = apply_safe_fixes(
                source_path=self._source_path(),
                patch_plan_path=self._patch_plan_path(),
                output_path=self._patch_output_path(),
                prefer_word_com=self.prefer_word_com_check.isChecked(),
            )
        except Exception as exc:
            self._show_warning("Patch warning", str(exc))
            return

        self._render_patch_result(result)

    def _open_output_dir(self) -> None:
        directory_text = self.output_dir_edit.text().strip()
        if directory_text:
            QDesktopServices.openUrl(QUrl.fromLocalFile(str(Path(directory_text))))

    def _selected_spec(self) -> FormattingSpec:
        template_id = self.template_combo.currentData()
        if not template_id:
            return FormattingSpec.empty()
        return self.main_window.template_store.load(template_id).spec

    def _source_path(self) -> Path:
        value = self.source_edit.text().strip()
        if not value:
            raise ValueError("请选择输入 DOCX。")
        return Path(value)

    def _output_dir(self) -> Path:
        value = self.output_dir_edit.text().strip()
        if not value:
            raise ValueError("请选择审查输出目录。")
        return Path(value)

    def _patch_plan_path(self) -> Path:
        value = self.patch_plan_edit.text().strip()
        if value:
            return Path(value)
        return self._output_dir() / "patch_plan.json"

    def _patch_output_path(self) -> Path:
        value = self.patch_output_edit.text().strip()
        if not value:
            raise ValueError("请选择安全修复输出 DOCX。")
        return Path(value)

    def _fill_default_patch_output(self) -> None:
        if self.patch_output_edit.text().strip():
            return
        source_text = self.source_edit.text().strip()
        if not source_text:
            return
        source = Path(source_text)
        directory_text = self.output_dir_edit.text().strip()
        directory = Path(directory_text) if directory_text else source.parent
        self.patch_output_edit.setText(str(directory / f"{source.stem}.safe-fixed.docx"))

    def _render_audit_result(self, result: AuditRunResult) -> None:
        self.summary_browser.setHtml(
            self._summary_html(
                title="Audit completed",
                rows=[
                    ("Total", result.audit_summary.get("total", 0)),
                    ("Passed", result.audit_summary.get("passed", 0)),
                    ("Failed", result.audit_summary.get("failed", 0)),
                    ("Needs Review", result.audit_summary.get("needs_review", 0)),
                    ("Auto-fixable", result.patch_plan_summary.get("auto_fixable", 0)),
                    ("Manual Review", result.patch_plan_summary.get("manual_review", 0)),
                    ("Patch Skipped", result.patch_plan_summary.get("skipped", 0)),
                    ("Patch Applied", 0),
                ],
                paths=result.output_paths,
                warnings=result.warnings,
            )
        )

    def _render_patch_result(self, result: PatchApplyResult) -> None:
        self.summary_browser.setHtml(
            self._summary_html(
                title="Safe fixes completed",
                rows=[
                    ("Requested", result.change_summary.get("requested", 0)),
                    ("Patch Applied", result.change_summary.get("applied", 0)),
                    ("Patch Skipped", result.change_summary.get("skipped", 0)),
                ],
                paths=[result.output_path, result.changes_json_path, result.changes_md_path],
                warnings=result.warnings,
            )
        )

    def _show_warning(self, title: str, message: str) -> None:
        self.summary_browser.setHtml(
            f"<h3>{title}</h3><p style=\"color:#991b1b;\">{_html_escape(message)}</p>"
        )
        QMessageBox.warning(self, title, message)

    @staticmethod
    def _summary_html(
        *,
        title: str,
        rows: list[tuple[str, object]],
        paths: list[Path],
        warnings: list[str],
    ) -> str:
        row_html = "".join(f"<tr><th>{_html_escape(label)}</th><td>{_html_escape(value)}</td></tr>" for label, value in rows)
        path_html = "".join(f"<li>{_html_escape(path)}</li>" for path in paths)
        warnings_html = "".join(f"<li>{_html_escape(warning)}</li>" for warning in warnings) or "<li>No warnings.</li>"
        return (
            f"<h3>{_html_escape(title)}</h3>"
            "<table>"
            f"{row_html}"
            "</table>"
            "<h4>Outputs</h4>"
            f"<ul>{path_html}</ul>"
            "<h4>Warnings</h4>"
            f"<ul>{warnings_html}</ul>"
        )

    @staticmethod
    def _wrap_layout(layout) -> QWidget:
        widget = QWidget()
        widget.setLayout(layout)
        return widget


def _int_summary(payload: object, keys: tuple[str, ...]) -> dict[str, int]:
    if not isinstance(payload, dict):
        return {key: 0 for key in keys}
    summary: dict[str, int] = {}
    for key in keys:
        value = payload.get(key, 0)
        try:
            summary[key] = int(value)
        except (TypeError, ValueError):
            summary[key] = 0
    return summary


def _list_payload(payload: object) -> list[Any]:
    if isinstance(payload, list):
        return payload
    return []


def _string_list(payload: object) -> list[str]:
    if not isinstance(payload, list):
        return []
    return [str(item) for item in payload]


def _ensure_paths_do_not_exist(*paths: Path) -> None:
    existing = [path for path in paths if path.exists()]
    if existing:
        raise ValueError(f"Output path already exists: {existing[0]}")


def _html_escape(value: object) -> str:
    return (
        str(value)
        .replace("&", "&amp;")
        .replace("<", "&lt;")
        .replace(">", "&gt;")
        .replace('"', "&quot;")
    )


__all__ = [
    "AuditRunResult",
    "FormatAuditPanel",
    "PatchApplyResult",
    "apply_safe_fixes",
    "read_json",
    "run_format_audit",
    "write_json",
]

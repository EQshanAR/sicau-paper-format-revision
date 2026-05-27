from __future__ import annotations

import json
from pathlib import Path

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QFileDialog,
    QFormLayout,
    QHBoxLayout,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMainWindow,
    QMessageBox,
    QPushButton,
    QPlainTextEdit,
    QSplitter,
    QStackedWidget,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

from thesis_formatter.config import APP_DISPLAY_NAME
from thesis_formatter.models import RuleTemplate
from thesis_formatter.services.ai_rule_parser import AIRuleParser
from thesis_formatter.services.document_service import DocumentProcessingService
from thesis_formatter.services.environment_service import EnvironmentService
from thesis_formatter.services.report_service import ReportService
from thesis_formatter.services.rule_ingestion import RuleIngestionService
from thesis_formatter.services.rule_parser import LocalRuleParser
from thesis_formatter.services.template_store import TemplateStore
from thesis_formatter.ui.environment_presenter import render_environment_html
from thesis_formatter.ui.format_audit_panel import FormatAuditPanel
from thesis_formatter.ui.process_wizard import ProcessWizardDialog


class NewProcessPage(QWidget):
    def __init__(self, main_window: "MainWindow") -> None:
        super().__init__()
        self.main_window = main_window

        layout = QVBoxLayout(self)
        title = QLabel("新建处理 / New Process")
        title.setObjectName("pageTitle")
        description = QLabel(
            "从格式规则、模板和原始 Word 文档启动处理流程。当前版本优先走离线模式，"
            "并在执行前展示环境状态、文档扫描结果和风险提示。"
        )
        description.setWordWrap(True)
        self.backend_label = QLabel()
        self.environment_browser = QTextBrowser()
        self.environment_browser.setOpenExternalLinks(True)
        self.summary_browser = QTextBrowser()
        self.launch_button = QPushButton("启动向导 / Launch Wizard")
        self.refresh_button = QPushButton("刷新状态 / Refresh")

        layout.addWidget(title)
        layout.addWidget(description)
        layout.addWidget(self.backend_label)
        layout.addWidget(self.environment_browser, stretch=1)

        button_row = QHBoxLayout()
        button_row.addWidget(self.launch_button)
        button_row.addWidget(self.refresh_button)
        button_row.addStretch(1)
        layout.addLayout(button_row)
        layout.addWidget(self.summary_browser, stretch=1)

        self.launch_button.clicked.connect(self.main_window.open_process_wizard)
        self.refresh_button.clicked.connect(self.refresh)

    def refresh(self) -> None:
        environment = self.main_window.environment_service.collect()
        templates = self.main_window.template_store.list_templates()
        reports = self.main_window.report_service.list_reports()

        self.backend_label.setText(f"Current backend: {environment.backend_name}")
        self.environment_browser.setHtml(render_environment_html(environment))
        self.summary_browser.setText(
            "\n".join(
                [
                    f"Templates: {len(templates)}",
                    f"Reports: {len(reports)}",
                    "",
                    "Recent templates:",
                    *(f"- {template.name} ({template.updated_at})" for template in templates[:5]),
                    "",
                    "Recent reports:",
                    *(f"- {Path(item.get('output_document', '')).name or 'Unknown output'}" for item in reports[:5]),
                ]
            )
        )


class ImportRulesPage(QWidget):
    def __init__(self, main_window: "MainWindow") -> None:
        super().__init__()
        self.main_window = main_window
        self.ingestion_service = RuleIngestionService()
        self.local_parser = LocalRuleParser()
        self.ai_parser = AIRuleParser()
        self.current_spec = None
        self.extracted_text = ""

        layout = QVBoxLayout(self)
        title = QLabel("导入规则 / Import Rules")
        title.setObjectName("pageTitle")
        layout.addWidget(title)

        self.environment_browser = QTextBrowser()
        self.environment_browser.setOpenExternalLinks(True)
        layout.addWidget(self.environment_browser)

        form_widget = QWidget()
        form = QFormLayout(form_widget)
        self.file_edit = QLineEdit()
        browse = QPushButton("选择文件 / Browse")
        file_row = QHBoxLayout()
        file_row.addWidget(self.file_edit)
        file_row.addWidget(browse)
        form.addRow("规则文件 / Rule file", self._wrap_layout(file_row))

        self.rule_text = QPlainTextEdit()
        self.rule_text.setPlaceholderText("粘贴学校、学院或期刊的格式要求。")
        form.addRow("规则文本 / Rule text", self.rule_text)

        self.extract_button = QPushButton("提取文本 / Extract")
        self.parse_button = QPushButton("生成草案 / Parse")
        parse_row = QHBoxLayout()
        parse_row.addWidget(self.extract_button)
        parse_row.addWidget(self.parse_button)
        form.addRow("提取与解析 / Workflow", self._wrap_layout(parse_row))

        self.template_name_edit = QLineEdit()
        self.template_name_edit.setPlaceholderText("模板名称")
        self.save_button = QPushButton("保存模板 / Save Template")
        save_row = QHBoxLayout()
        save_row.addWidget(self.template_name_edit)
        save_row.addWidget(self.save_button)
        form.addRow("模板保存 / Save", self._wrap_layout(save_row))
        layout.addWidget(form_widget)

        splitter = QSplitter(Qt.Horizontal)
        self.extract_browser = QPlainTextEdit()
        self.extract_browser.setReadOnly(True)
        self.extract_browser.setPlaceholderText("提取到的规则文本会显示在这里。")
        self.result_browser = QTextBrowser()
        splitter.addWidget(self.extract_browser)
        splitter.addWidget(self.result_browser)
        splitter.setSizes([480, 620])
        layout.addWidget(splitter, stretch=1)

        browse.clicked.connect(self._browse)
        self.extract_button.clicked.connect(self._extract)
        self.parse_button.clicked.connect(self._parse)
        self.save_button.clicked.connect(self._save)

    def refresh(self) -> None:
        self.environment_browser.setHtml(render_environment_html(self.main_window.environment_service.collect()))

    def _browse(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择规则文件",
            "",
            "Rules (*.txt *.md *.docx *.pdf *.png *.jpg *.jpeg *.bmp *.tif *.tiff);;All Files (*.*)",
        )
        if path:
            self.file_edit.setText(path)

    def _extract(self) -> None:
        parts: list[str] = []
        notes: list[str] = []
        warnings: list[str] = []

        if self.file_edit.text().strip():
            ingestion = self.ingestion_service.ingest_file(self.file_edit.text().strip())
            parts.append(ingestion.extracted_text)
            notes.extend(ingestion.notes)
            warnings.extend(ingestion.warnings)

        if self.rule_text.toPlainText().strip():
            manual = self.ingestion_service.ingest_text(self.rule_text.toPlainText())
            parts.append(manual.extracted_text)
            warnings.extend(manual.warnings)

        self.extracted_text = "\n\n".join(part for part in parts if part).strip()
        self.extract_browser.setPlainText(self.extracted_text)
        self.result_browser.setHtml(
            "<b>Extraction</b>"
            + "<br /><b>Notes</b><ul>"
            + "".join(f"<li>{item}</li>" for item in (notes or ["No extraction notes."]))
            + "</ul><b>Warnings</b><ul>"
            + "".join(f"<li>{item}</li>" for item in (warnings or ["No warnings."]))
            + "</ul>"
        )

    def _parse(self) -> None:
        if not self.extracted_text.strip():
            self._extract()
        if not self.extracted_text.strip():
            QMessageBox.warning(self, "No rules", "请先导入或粘贴规则文本。")
            return

        result = self.local_parser.parse(self.extracted_text)
        self.current_spec = result.spec
        payload = json.dumps(result.spec.to_dict(), ensure_ascii=False, indent=2)
        self.result_browser.setHtml(
            f"<b>Parse mode</b>: {result.parser_mode}"
            + "<br /><b>Notes</b><ul>"
            + "".join(f"<li>{item}</li>" for item in (result.notes or ["No parse notes."]))
            + "</ul><b>Warnings</b><ul>"
            + "".join(f"<li>{item}</li>" for item in (result.warnings or ["No parse warnings."]))
            + f"</ul><pre>{payload}</pre>"
        )

    def _save(self) -> None:
        if self.current_spec is None:
            QMessageBox.warning(self, "Not parsed", "请先生成规则草案。")
            return
        name = self.template_name_edit.text().strip()
        if not name:
            QMessageBox.warning(self, "Missing name", "请填写模板名称。")
            return
        template = RuleTemplate.create(name=name, spec=self.current_spec)
        self.main_window.template_store.save(template)
        self.main_window.refresh_all()
        QMessageBox.information(self, "Saved", f"模板“{name}”已保存。")

    @staticmethod
    def _wrap_layout(layout) -> QWidget:
        widget = QWidget()
        widget.setLayout(layout)
        return widget


class TemplateLibraryPage(QWidget):
    def __init__(self, main_window: "MainWindow") -> None:
        super().__init__()
        self.main_window = main_window
        layout = QVBoxLayout(self)
        title = QLabel("模板库 / Template Library")
        title.setObjectName("pageTitle")
        layout.addWidget(title)

        splitter = QSplitter(Qt.Horizontal)
        self.template_list = QListWidget()
        self.details_browser = QTextBrowser()
        splitter.addWidget(self.template_list)
        splitter.addWidget(self.details_browser)
        splitter.setSizes([320, 700])
        layout.addWidget(splitter, stretch=1)

        buttons = QHBoxLayout()
        self.use_button = QPushButton("用于处理 / Use Template")
        self.duplicate_button = QPushButton("复制 / Duplicate")
        self.delete_button = QPushButton("删除 / Delete")
        self.refresh_button = QPushButton("刷新 / Refresh")
        buttons.addWidget(self.use_button)
        buttons.addWidget(self.duplicate_button)
        buttons.addWidget(self.delete_button)
        buttons.addWidget(self.refresh_button)
        buttons.addStretch(1)
        layout.addLayout(buttons)

        self.template_list.currentItemChanged.connect(self._show_details)
        self.use_button.clicked.connect(self._use_template)
        self.duplicate_button.clicked.connect(self._duplicate_template)
        self.delete_button.clicked.connect(self._delete_template)
        self.refresh_button.clicked.connect(self.refresh)

    def refresh(self) -> None:
        self.template_list.clear()
        for template in self.main_window.template_store.list_templates():
            item = QListWidgetItem(f"{template.name} | {template.language}")
            item.setData(Qt.UserRole, template.template_id)
            self.template_list.addItem(item)
        if self.template_list.count():
            self.template_list.setCurrentRow(0)
        else:
            self.details_browser.setText("暂无模板。")

    def _show_details(self, *_args) -> None:
        current = self.template_list.currentItem()
        if not current:
            self.details_browser.setText("暂无模板。")
            return
        template = self.main_window.template_store.load(current.data(Qt.UserRole))
        self.details_browser.setHtml(
            f"<h3>{template.name}</h3>"
            f"<p>Language: {template.language}<br />Scenario: {template.scenario}<br />Updated: {template.updated_at}</p>"
            f"<pre>{json.dumps(template.spec.to_dict(), ensure_ascii=False, indent=2)}</pre>"
        )

    def _use_template(self) -> None:
        current = self.template_list.currentItem()
        if current:
            self.main_window.open_process_wizard(self.main_window.template_store.load(current.data(Qt.UserRole)))

    def _duplicate_template(self) -> None:
        current = self.template_list.currentItem()
        if not current:
            return
        template = self.main_window.template_store.load(current.data(Qt.UserRole))
        self.main_window.template_store.duplicate(template.template_id, f"{template.name}-copy")
        self.refresh()

    def _delete_template(self) -> None:
        current = self.template_list.currentItem()
        if current:
            self.main_window.template_store.delete(current.data(Qt.UserRole))
            self.refresh()


class ReportHistoryPage(QWidget):
    def __init__(self, main_window: "MainWindow") -> None:
        super().__init__()
        self.main_window = main_window
        layout = QVBoxLayout(self)
        title = QLabel("历史报告 / History Reports")
        title.setObjectName("pageTitle")
        layout.addWidget(title)

        splitter = QSplitter(Qt.Horizontal)
        self.report_list = QListWidget()
        self.report_browser = QTextBrowser()
        splitter.addWidget(self.report_list)
        splitter.addWidget(self.report_browser)
        splitter.setSizes([320, 700])
        layout.addWidget(splitter, stretch=1)

        buttons = QHBoxLayout()
        self.open_html_button = QPushButton("打开 HTML / Open HTML")
        self.open_output_button = QPushButton("打开输出文档 / Open Output")
        self.refresh_button = QPushButton("刷新 / Refresh")
        buttons.addWidget(self.open_html_button)
        buttons.addWidget(self.open_output_button)
        buttons.addWidget(self.refresh_button)
        buttons.addStretch(1)
        layout.addLayout(buttons)

        self.report_list.currentItemChanged.connect(self._show_details)
        self.open_html_button.clicked.connect(self._open_html)
        self.open_output_button.clicked.connect(self._open_output)
        self.refresh_button.clicked.connect(self.refresh)

    def refresh(self) -> None:
        self.report_list.clear()
        for report in self.main_window.report_service.list_reports():
            item = QListWidgetItem(Path(report.get("output_document", "unknown")).name or report["report_id"])
            item.setData(Qt.UserRole, report)
            self.report_list.addItem(item)
        if self.report_list.count():
            self.report_list.setCurrentRow(0)
        else:
            self.report_browser.setText("暂无历史报告。")

    def _show_details(self, *_args) -> None:
        current = self.report_list.currentItem()
        if not current:
            self.report_browser.setText("暂无历史报告。")
            return
        report = current.data(Qt.UserRole)
        modules = report.get("module_results", [])
        self.report_browser.setText(
            "\n".join(
                [
                    f"Source: {report.get('source_document', '')}",
                    f"Output: {report.get('output_document', '')}",
                    f"HTML: {report.get('html_report_path', '')}",
                    "",
                    "Module results:",
                    *(f"- {module.get('module_name')}: {module.get('summary')}" for module in modules),
                    "",
                    "Manual review:",
                    *(f"- {item}" for item in report.get("needs_review", [])),
                ]
            )
        )

    def _open_html(self) -> None:
        current = self.report_list.currentItem()
        if current:
            html_path = current.data(Qt.UserRole).get("html_report_path")
            if html_path:
                QDesktopServices.openUrl(QUrl.fromLocalFile(html_path))

    def _open_output(self) -> None:
        current = self.report_list.currentItem()
        if current:
            output_path = current.data(Qt.UserRole).get("output_document")
            if output_path:
                QDesktopServices.openUrl(QUrl.fromLocalFile(output_path))


class MainWindow(QMainWindow):
    def __init__(self) -> None:
        super().__init__()
        self.template_store = TemplateStore()
        self.report_service = ReportService()
        self.document_service = DocumentProcessingService()
        self.environment_service = EnvironmentService(self.document_service)

        self.setWindowTitle(APP_DISPLAY_NAME)
        self.resize(1480, 920)
        self._build_ui()
        self.refresh_all()

    def _build_ui(self) -> None:
        central = QWidget()
        self.setCentralWidget(central)
        root = QHBoxLayout(central)
        root.setContentsMargins(0, 0, 0, 0)

        self.navigation = QListWidget()
        for label in (
            "新建处理 / New Process",
            "导入规则 / Import Rules",
            "格式审查 / Format Audit",
            "模板库 / Templates",
            "历史报告 / Reports",
        ):
            QListWidgetItem(label, self.navigation)
        self.navigation.setMaximumWidth(260)
        root.addWidget(self.navigation)

        self.stack = QStackedWidget()
        self.new_process_page = NewProcessPage(self)
        self.import_rules_page = ImportRulesPage(self)
        self.format_audit_page = FormatAuditPanel(self)
        self.template_library_page = TemplateLibraryPage(self)
        self.report_history_page = ReportHistoryPage(self)
        self.stack.addWidget(self.new_process_page)
        self.stack.addWidget(self.import_rules_page)
        self.stack.addWidget(self.format_audit_page)
        self.stack.addWidget(self.template_library_page)
        self.stack.addWidget(self.report_history_page)
        root.addWidget(self.stack, stretch=1)

        self.navigation.currentRowChanged.connect(self.stack.setCurrentIndex)
        self.navigation.setCurrentRow(0)

    def refresh_all(self) -> None:
        self.new_process_page.refresh()
        self.import_rules_page.refresh()
        self.format_audit_page.refresh()
        self.template_library_page.refresh()
        self.report_history_page.refresh()

    def open_process_wizard(self, template: RuleTemplate | None = None) -> None:
        dialog = ProcessWizardDialog(
            template_store=self.template_store,
            report_service=self.report_service,
            document_service=self.document_service,
            template=template,
            parent=self,
        )
        dialog.exec()
        self.refresh_all()

    def closeEvent(self, event) -> None:  # noqa: N802 - Qt API
        self.document_service.shutdown()
        super().closeEvent(event)

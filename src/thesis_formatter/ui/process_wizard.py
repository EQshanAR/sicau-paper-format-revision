from __future__ import annotations

from pathlib import Path

from PySide6.QtCore import Qt, QUrl
from PySide6.QtGui import QDesktopServices
from PySide6.QtWidgets import (
    QCheckBox,
    QComboBox,
    QDialog,
    QDoubleSpinBox,
    QFileDialog,
    QFormLayout,
    QGridLayout,
    QGroupBox,
    QHBoxLayout,
    QHeaderView,
    QLabel,
    QLineEdit,
    QListWidget,
    QListWidgetItem,
    QMessageBox,
    QPlainTextEdit,
    QPushButton,
    QSpinBox,
    QSplitter,
    QStackedWidget,
    QTableWidget,
    QTableWidgetItem,
    QTextBrowser,
    QVBoxLayout,
    QWidget,
)

try:  # pragma: no cover - Qt optional modules
    from PySide6.QtPdf import QPdfDocument
    from PySide6.QtPdfWidgets import QPdfView
except ImportError:  # pragma: no cover
    QPdfDocument = None
    QPdfView = None

from thesis_formatter.models import DocumentMap, FormattingSpec, PreflightResult, RuleIngestionResult, RuleTemplate
from thesis_formatter.services.ai_rule_parser import AIRuleParser
from thesis_formatter.services.document_map_review_service import DocumentMapReviewService
from thesis_formatter.services.document_service import DocumentProcessingService
from thesis_formatter.services.document_map_service import DocumentMapService
from thesis_formatter.services.environment_service import EnvironmentService
from thesis_formatter.services.preflight_service import PreflightService
from thesis_formatter.services.report_service import ReportService
from thesis_formatter.services.rule_ingestion import RuleIngestionService
from thesis_formatter.services.rule_parser import LocalRuleParser
from thesis_formatter.services.template_store import TemplateStore
from thesis_formatter.ui.environment_presenter import render_environment_html


STEP_TITLES = [
    "导入规则 / Rules",
    "章节结构 / Structure",
    "页面与目录 / Layout",
    "样式设置 / Styles",
    "引用与题注 / References",
    "预检与执行 / Execute",
]

STYLE_ROWS = [
    ("body", "正文 / Body"),
    ("heading_1", "一级标题 / Heading 1"),
    ("heading_2", "二级标题 / Heading 2"),
    ("heading_3", "三级标题 / Heading 3"),
    ("figure", "图题 / Figure"),
    ("table", "表题 / Table"),
]

class PdfPreviewPane(QWidget):
    def __init__(self, parent: QWidget | None = None) -> None:
        super().__init__(parent)
        layout = QVBoxLayout(self)
        layout.setContentsMargins(0, 0, 0, 0)
        if QPdfDocument and QPdfView:
            self.document = QPdfDocument(self)
            self.view = QPdfView(self)
            self.view.setDocument(self.document)
            layout.addWidget(self.view)
            self.placeholder = None
        else:
            self.document = None
            self.view = None
            self.placeholder = QLabel("当前环境未启用 Qt PDF 预览，请使用“打开 PDF”按钮查看。")
            self.placeholder.setWordWrap(True)
            layout.addWidget(self.placeholder)

    def load_pdf(self, path: str | None) -> None:
        if not path:
            if self.placeholder:
                self.placeholder.setText("当前步骤尚未生成预览 PDF。")
            return
        if self.document is not None:
            self.document.load(path)
        elif self.placeholder is not None:
            self.placeholder.setText(f"Preview file: {path}")


class ProcessWizardDialog(QDialog):
    def __init__(
        self,
        template_store: TemplateStore,
        report_service: ReportService,
        document_service: DocumentProcessingService,
        template: RuleTemplate | None = None,
        parent: QWidget | None = None,
    ) -> None:
        super().__init__(parent)
        self.setWindowTitle("新建处理 / New Process")
        self.resize(1460, 940)

        self.template_store = template_store
        self.report_service = report_service
        self.document_service = document_service
        self.environment_service = EnvironmentService(document_service)
        self.preflight_service = PreflightService(self.environment_service)
        self.document_map_service = DocumentMapService()
        self.document_map_review_service = DocumentMapReviewService()
        self.ingestion_service = RuleIngestionService()
        self.local_parser = LocalRuleParser()
        self.ai_parser = AIRuleParser()
        self.current_spec = template.spec if template else FormattingSpec.empty()
        self.current_report = None
        self.current_report_html = None
        self.current_ingestion: RuleIngestionResult | None = None
        self.extracted_rule_text = ""
        self.last_preflight: PreflightResult | None = None
        self.current_document_map: DocumentMap | None = None

        self._build_ui()
        self._connect_signals()
        self._refresh_environment_status()
        self._populate_ui_from_spec(self.current_spec)
        if template:
            self.rule_template_name_edit.setText(template.name)
            self._populate_ui_from_spec(template.spec)

    def _build_ui(self) -> None:
        root = QVBoxLayout(self)
        root.setContentsMargins(18, 18, 18, 18)
        root.setSpacing(12)

        title = QLabel("论文格式规范化向导 / Thesis Formatting Workflow")
        title.setObjectName("windowTitle")
        subtitle = QLabel(
            "离线工作流：先检查环境，再提取规则文本、生成结构化草案，最后执行文档格式化并生成预览与报告。"
        )
        subtitle.setWordWrap(True)
        root.addWidget(title)
        root.addWidget(subtitle)

        splitter = QSplitter(Qt.Horizontal)
        root.addWidget(splitter, stretch=1)

        self.step_list = QListWidget()
        for item in STEP_TITLES:
            QListWidgetItem(item, self.step_list)
        self.step_list.setMaximumWidth(220)
        self.step_list.setCurrentRow(0)
        splitter.addWidget(self.step_list)

        center = QWidget()
        center_layout = QVBoxLayout(center)
        self.stack = QStackedWidget()
        center_layout.addWidget(self.stack)
        self.stack.addWidget(self._build_rule_page())
        self.stack.addWidget(self._build_structure_page())
        self.stack.addWidget(self._build_layout_page())
        self.stack.addWidget(self._build_styles_page())
        self.stack.addWidget(self._build_reference_page())
        self.stack.addWidget(self._build_execute_page())
        splitter.addWidget(center)

        preview_box = QGroupBox("预览 / Preview")
        preview_layout = QVBoxLayout(preview_box)
        self.preview_pane = PdfPreviewPane()
        preview_layout.addWidget(self.preview_pane)
        self.open_preview_button = QPushButton("打开当前预览 PDF / Open PDF")
        preview_layout.addWidget(self.open_preview_button)
        splitter.addWidget(preview_box)
        splitter.setSizes([200, 850, 380])

        navigation = QHBoxLayout()
        self.previous_button = QPushButton("上一步 / Previous")
        self.next_button = QPushButton("下一步 / Next")
        self.close_button = QPushButton("关闭 / Close")
        navigation.addWidget(self.previous_button)
        navigation.addWidget(self.next_button)
        navigation.addStretch(1)
        navigation.addWidget(self.close_button)
        root.addLayout(navigation)

    def _build_rule_page(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)

        environment_box = QGroupBox("环境状态 / Environment")
        environment_layout = QVBoxLayout(environment_box)
        self.environment_browser = QTextBrowser()
        self.environment_browser.setOpenExternalLinks(True)
        environment_layout.addWidget(self.environment_browser)
        layout.addWidget(environment_box)

        source_box = QGroupBox("规则来源 / Rule Source")
        source_form = QFormLayout(source_box)
        self.rule_file_edit = QLineEdit()
        self.rule_file_button = QPushButton("选择文件 / Browse")
        file_row = QHBoxLayout()
        file_row.addWidget(self.rule_file_edit)
        file_row.addWidget(self.rule_file_button)
        source_form.addRow("规则文件 / Rule file", self._wrap_layout(file_row))

        self.document_file_edit = QLineEdit()
        self.document_browse_button = QPushButton("选择文档 / Browse")
        document_row = QHBoxLayout()
        document_row.addWidget(self.document_file_edit)
        document_row.addWidget(self.document_browse_button)
        source_form.addRow("原始文档 / Document", self._wrap_layout(document_row))

        self.rule_text_edit = QPlainTextEdit()
        self.rule_text_edit.setPlaceholderText("粘贴学校、学院或期刊的格式要求。")
        source_form.addRow("补充规则 / Extra rules", self.rule_text_edit)

        self.extract_button = QPushButton("提取规则文本 / Extract")
        self.parse_button = QPushButton("解析规则草案 / Parse")
        self.use_ai_checkbox = QCheckBox("启用云端解析 / Enable cloud parse")
        if not self.ai_parser.is_configured():
            self.use_ai_checkbox.setChecked(False)
            self.use_ai_checkbox.setEnabled(False)
            self.use_ai_checkbox.setToolTip("当前未配置 OPENAI_API_KEY，已固定为本地离线解析。")
        action_row = QHBoxLayout()
        action_row.addWidget(self.extract_button)
        action_row.addWidget(self.parse_button)
        action_row.addWidget(self.use_ai_checkbox)
        source_form.addRow("提取与解析 / Workflow", self._wrap_layout(action_row))

        self.rule_template_name_edit = QLineEdit()
        self.rule_template_name_edit.setPlaceholderText("例如：某高校硕士论文模板")
        self.save_template_button = QPushButton("保存模板 / Save Template")
        template_row = QHBoxLayout()
        template_row.addWidget(self.rule_template_name_edit)
        template_row.addWidget(self.save_template_button)
        source_form.addRow("模板名称 / Template", self._wrap_layout(template_row))
        layout.addWidget(source_box)

        preview_splitter = QSplitter(Qt.Horizontal)
        self.extracted_browser = QPlainTextEdit()
        self.extracted_browser.setReadOnly(True)
        self.extracted_browser.setPlaceholderText("提取到的规则文本会显示在这里。")
        self.rule_status_browser = QTextBrowser()
        preview_splitter.addWidget(self.extracted_browser)
        preview_splitter.addWidget(self.rule_status_browser)
        preview_splitter.setSizes([540, 420])
        layout.addWidget(preview_splitter, stretch=1)
        return page

    def _build_structure_page(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        form = QFormLayout()
        self.thesis_type_combo = QComboBox()
        self.thesis_type_combo.addItems(["graduate", "journal", "general"])
        self.sections_edit = QPlainTextEdit()
        self.sections_edit.setPlaceholderText("每行一个章节，例如：摘要\n目录\n正文\n参考文献")
        self.normalize_headings_checkbox = QCheckBox("规范标题编号 / Normalize heading numbering")
        form.addRow("论文类型 / Type", self.thesis_type_combo)
        form.addRow("章节清单 / Sections", self.sections_edit)
        form.addRow("", self.normalize_headings_checkbox)
        layout.addLayout(form)

        detection_box = QGroupBox("结构识别与人工确认 / Detected Structure")
        detection_layout = QVBoxLayout(detection_box)
        self.refresh_structure_button = QPushButton("重新识别文档结构 / Detect Structure")
        self.apply_structure_mapping_button = QPushButton("应用章节映射 / Apply Mapping")
        self.structure_table = QTableWidget(0, 6)
        self.structure_table.setHorizontalHeaderLabels(["识别结果", "段落范围", "置信度", "映射到", "已确认", "备注"])
        self.structure_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        self.structure_table.verticalHeader().setVisible(False)
        self.structure_browser = QTextBrowser()
        button_row = QHBoxLayout()
        button_row.addWidget(self.refresh_structure_button)
        button_row.addWidget(self.apply_structure_mapping_button)
        button_row.addStretch(1)
        detection_layout.addLayout(button_row)
        detection_layout.addWidget(self.structure_table)
        detection_layout.addWidget(self.structure_browser)
        layout.addWidget(detection_box, stretch=1)
        return page

    def _build_layout_page(self) -> QWidget:
        page = QWidget()
        layout = QGridLayout(page)

        self.paper_size_combo = QComboBox()
        self.paper_size_combo.addItems(["A4", "A3", "Letter", "B5"])
        layout.addWidget(QLabel("纸张 / Paper"), 0, 0)
        layout.addWidget(self.paper_size_combo, 0, 1)

        self.margin_spins: dict[str, QDoubleSpinBox] = {}
        for row, key in enumerate(("top", "bottom", "left", "right"), start=1):
            spin = QDoubleSpinBox()
            spin.setRange(0.5, 10.0)
            spin.setDecimals(2)
            spin.setSingleStep(0.1)
            spin.setSuffix(" cm")
            layout.addWidget(QLabel(f"{key.title()} margin"), row, 0)
            layout.addWidget(spin, row, 1)
            self.margin_spins[key] = spin

        self.different_first_page_checkbox = QCheckBox("首页不同 / Different first page")
        self.page_number_enabled_checkbox = QCheckBox("启用页码 / Enable page numbers")
        self.page_number_position_combo = QComboBox()
        self.page_number_position_combo.addItems(["footer", "header"])
        self.page_number_alignment_combo = QComboBox()
        self.page_number_alignment_combo.addItems(["center", "left", "right"])
        self.toc_levels_spin = QSpinBox()
        self.toc_levels_spin.setRange(1, 9)

        layout.addWidget(self.different_first_page_checkbox, 0, 2, 1, 2)
        layout.addWidget(self.page_number_enabled_checkbox, 1, 2, 1, 2)
        layout.addWidget(QLabel("页码位置 / Page number position"), 2, 2)
        layout.addWidget(self.page_number_position_combo, 2, 3)
        layout.addWidget(QLabel("页码对齐 / Page number alignment"), 3, 2)
        layout.addWidget(self.page_number_alignment_combo, 3, 3)
        layout.addWidget(QLabel("目录层级 / TOC levels"), 4, 2)
        layout.addWidget(self.toc_levels_spin, 4, 3)
        layout.setColumnStretch(4, 1)
        return page

    def _build_styles_page(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)
        self.styles_table = QTableWidget(len(STYLE_ROWS), 6)
        self.styles_table.setHorizontalHeaderLabels(["Font", "Size", "Bold", "Align", "Spacing", "FirstLine"])
        self.styles_table.setVerticalHeaderLabels([item[1] for item in STYLE_ROWS])
        self.styles_table.horizontalHeader().setSectionResizeMode(QHeaderView.Stretch)
        layout.addWidget(self.styles_table)
        hint = QLabel("Bold 列填写 true/false；Align 使用 left/center/right/justify。")
        hint.setWordWrap(True)
        layout.addWidget(hint)
        return page

    def _build_reference_page(self) -> QWidget:
        page = QWidget()
        layout = QFormLayout(page)
        self.preserve_fields_checkbox = QCheckBox("保留 Word 引用域 / Preserve citation fields")
        self.ref_font_edit = QLineEdit()
        self.ref_size_spin = QDoubleSpinBox()
        self.ref_size_spin.setRange(6.0, 30.0)
        self.ref_size_spin.setDecimals(1)
        self.ref_hanging_indent_spin = QDoubleSpinBox()
        self.ref_hanging_indent_spin.setRange(0.0, 4.0)
        self.ref_hanging_indent_spin.setDecimals(2)
        self.equation_alignment_combo = QComboBox()
        self.equation_alignment_combo.addItems(["center", "left", "right"])
        layout.addRow("", self.preserve_fields_checkbox)
        layout.addRow("参考文献字体 / Reference font", self.ref_font_edit)
        layout.addRow("参考文献字号 / Reference size", self.ref_size_spin)
        layout.addRow("悬挂缩进 / Hanging indent", self.ref_hanging_indent_spin)
        layout.addRow("公式对齐 / Equation alignment", self.equation_alignment_combo)
        return page

    def _build_execute_page(self) -> QWidget:
        page = QWidget()
        layout = QVBoxLayout(page)

        config_box = QGroupBox("执行设置 / Execution")
        config_form = QFormLayout(config_box)
        self.output_file_edit = QLineEdit()
        self.output_browse_button = QPushButton("输出位置 / Browse")
        output_row = QHBoxLayout()
        output_row.addWidget(self.output_file_edit)
        output_row.addWidget(self.output_browse_button)
        config_form.addRow("输出文档 / Output", self._wrap_layout(output_row))
        self.output_variant_combo = QComboBox()
        self.output_variant_combo.addItem("终稿版 / Final", "final")
        self.output_variant_combo.addItem("盲审版 / Blind Review", "blind-review")
        config_form.addRow("输出版本 / Variant", self.output_variant_combo)
        self.backend_label = QLabel()
        config_form.addRow("处理后端 / Backend", self.backend_label)
        self.scan_summary_browser = QTextBrowser()
        config_form.addRow("文档扫描 / Scan", self.scan_summary_browser)
        layout.addWidget(config_box)

        preflight_box = QGroupBox("执行前预检 / Preflight")
        preflight_layout = QVBoxLayout(preflight_box)
        button_row = QHBoxLayout()
        self.preflight_button = QPushButton("运行预检 / Run preflight")
        self.run_button = QPushButton("开始处理 / Run processing")
        button_row.addWidget(self.preflight_button)
        button_row.addWidget(self.run_button)
        button_row.addStretch(1)
        preflight_layout.addLayout(button_row)
        self.preflight_browser = QTextBrowser()
        preflight_layout.addWidget(self.preflight_browser)
        layout.addWidget(preflight_box)

        result_box = QGroupBox("处理结果 / Result")
        result_layout = QVBoxLayout(result_box)
        self.result_browser = QTextBrowser()
        self.preview_list = QListWidget()
        result_buttons = QHBoxLayout()
        self.open_output_button = QPushButton("打开输出文档 / Open output")
        self.open_report_button = QPushButton("打开 HTML 报告 / Open report")
        result_buttons.addWidget(self.open_output_button)
        result_buttons.addWidget(self.open_report_button)
        result_buttons.addStretch(1)
        result_layout.addWidget(self.result_browser)
        result_layout.addWidget(self.preview_list)
        result_layout.addLayout(result_buttons)
        layout.addWidget(result_box, stretch=1)
        return page

    def _connect_signals(self) -> None:
        self.step_list.currentRowChanged.connect(self.stack.setCurrentIndex)
        self.stack.currentChanged.connect(self.step_list.setCurrentRow)
        self.previous_button.clicked.connect(self._go_previous)
        self.next_button.clicked.connect(self._go_next)
        self.close_button.clicked.connect(self.close)
        self.open_preview_button.clicked.connect(self._open_current_preview)
        self.rule_file_button.clicked.connect(self._browse_rule_file)
        self.document_browse_button.clicked.connect(self._browse_document_file)
        self.output_browse_button.clicked.connect(self._browse_output_file)
        self.extract_button.clicked.connect(self._extract_rules)
        self.parse_button.clicked.connect(self._parse_rules)
        self.save_template_button.clicked.connect(self._save_template)
        self.refresh_structure_button.clicked.connect(self._refresh_document_map)
        self.apply_structure_mapping_button.clicked.connect(self._apply_structure_mapping)
        self.preflight_button.clicked.connect(self._run_preflight)
        self.run_button.clicked.connect(self._run_processing)
        self.preview_list.currentItemChanged.connect(self._load_preview_from_item)
        self.open_output_button.clicked.connect(self._open_output)
        self.open_report_button.clicked.connect(self._open_report)

    def _refresh_environment_status(self) -> None:
        environment = self.environment_service.collect()
        self.environment_browser.setHtml(render_environment_html(environment))
        self.backend_label.setText(environment.backend_name)

    def _populate_ui_from_spec(self, spec: FormattingSpec) -> None:
        self.thesis_type_combo.setCurrentText(spec.document_structure.get("thesis_type", "graduate"))
        self.sections_edit.setPlainText("\n".join(spec.document_structure.get("sections", [])))
        self.normalize_headings_checkbox.setChecked(bool(spec.document_structure.get("normalize_heading_numbers", False)))
        index = self.output_variant_combo.findData(spec.output_variant)
        self.output_variant_combo.setCurrentIndex(index if index >= 0 else 0)

        self.paper_size_combo.setCurrentText(spec.page_setup.get("paper_size", "A4"))
        margins = spec.page_setup.get("margins_cm", {})
        for key, spin in self.margin_spins.items():
            spin.setValue(float(margins.get(key, 2.5)))

        self.different_first_page_checkbox.setChecked(bool(spec.headers_footers.get("different_first_page", True)))
        page_number = spec.headers_footers.get("page_number", {})
        self.page_number_enabled_checkbox.setChecked(bool(page_number.get("enabled", True)))
        self.page_number_position_combo.setCurrentText(page_number.get("position", "footer"))
        self.page_number_alignment_combo.setCurrentText(page_number.get("alignment", "center"))
        self.toc_levels_spin.setValue(int(spec.toc.get("levels", 3)))

        style_lookup = {
            "body": spec.body_styles.get("body", {}),
            "heading_1": spec.title_styles.get("heading_1", {}),
            "heading_2": spec.title_styles.get("heading_2", {}),
            "heading_3": spec.title_styles.get("heading_3", {}),
            "figure": spec.captions.get("figure", {}),
            "table": spec.captions.get("table", {}),
        }
        for row, (key, _) in enumerate(STYLE_ROWS):
            self._set_style_row(row, style_lookup.get(key, {}))

        self.preserve_fields_checkbox.setChecked(bool(spec.citations.get("preserve_fields", True)))
        self.ref_font_edit.setText(spec.references.get("font_name", "宋体"))
        self.ref_size_spin.setValue(float(spec.references.get("font_size_pt", 10.5)))
        self.ref_hanging_indent_spin.setValue(float(spec.references.get("hanging_indent_cm", 0.74)))
        self.equation_alignment_combo.setCurrentText(spec.equations.get("alignment", "center"))

    def _browse_rule_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(
            self,
            "选择规则文件",
            "",
            "Rules (*.txt *.md *.docx *.pdf *.png *.jpg *.jpeg *.bmp *.tif *.tiff);;All Files (*.*)",
        )
        if path:
            self.rule_file_edit.setText(path)
            self.last_preflight = None

    def _browse_document_file(self) -> None:
        path, _ = QFileDialog.getOpenFileName(self, "选择原始文档", "", "Word Documents (*.doc *.docx)")
        if not path:
            return
        self.document_file_edit.setText(path)
        source = Path(path)
        self.output_file_edit.setText(str(source.with_name(f"{source.stem}_formatted.docx")))
        self._refresh_scan_summary()
        self._refresh_document_map()
        self.last_preflight = None

    def _browse_output_file(self) -> None:
        path, _ = QFileDialog.getSaveFileName(self, "选择输出文档", self.output_file_edit.text(), "Word Document (*.docx)")
        if path:
            if not path.lower().endswith(".docx"):
                path += ".docx"
            self.output_file_edit.setText(path)
            self.last_preflight = None

    def _extract_rules(self) -> None:
        parts: list[str] = []
        notes: list[str] = []
        warnings: list[str] = []
        source_type = "manual"

        if self.rule_file_edit.text().strip():
            self.current_ingestion = self.ingestion_service.ingest_file(self.rule_file_edit.text().strip())
            parts.append(self.current_ingestion.extracted_text)
            notes.extend(self.current_ingestion.notes)
            warnings.extend(self.current_ingestion.warnings)
            source_type = self.current_ingestion.source_type
        else:
            self.current_ingestion = None

        if self.rule_text_edit.toPlainText().strip():
            manual = self.ingestion_service.ingest_text(self.rule_text_edit.toPlainText())
            parts.append(manual.extracted_text)
            warnings.extend(manual.warnings)
            source_type = manual.source_type if source_type == "manual" else f"{source_type}+manual"

        self.extracted_rule_text = "\n\n".join(part for part in parts if part).strip()
        self.extracted_browser.setPlainText(self.extracted_rule_text)
        self.rule_status_browser.setHtml(
            f"<b>Source type</b>: {source_type}"
            + f"<br /><b>Characters</b>: {len(self.extracted_rule_text)}"
            + "<br /><b>Notes</b><ul>"
            + "".join(f"<li>{item}</li>" for item in (notes or ["No extraction notes."]))
            + "</ul><b>Warnings</b><ul>"
            + "".join(f"<li>{item}</li>" for item in (warnings or ["No extraction warnings."]))
            + "</ul>"
        )
        self.last_preflight = None

    def _parse_rules(self) -> None:
        if not self.extracted_rule_text.strip():
            self._extract_rules()
        if not self.extracted_rule_text.strip():
            QMessageBox.warning(self, "No rules", "请先导入或粘贴规则文本。")
            return

        parser = self.ai_parser if self.use_ai_checkbox.isChecked() else self.local_parser
        parse_result = parser.parse(self.extracted_rule_text)
        self.current_spec = parse_result.spec
        self._populate_ui_from_spec(parse_result.spec)

        self.rule_status_browser.setHtml(
            "<b>Parse complete</b>"
            + f"<br /><b>Mode</b>: {parse_result.parser_mode}"
            + f"<br /><b>Excerpt</b>: {parse_result.source_excerpt or 'n/a'}"
            + "<br /><b>Notes</b><ul>"
            + "".join(f"<li>{item}</li>" for item in (parse_result.notes or ["No parse notes."]))
            + "</ul><b>Warnings</b><ul>"
            + "".join(f"<li>{item}</li>" for item in (parse_result.warnings or ["No parse warnings."]))
            + "</ul>"
        )
        self._refresh_scan_summary()
        self.last_preflight = None

    def _save_template(self) -> None:
        name = self.rule_template_name_edit.text().strip()
        if not name:
            QMessageBox.warning(self, "Missing name", "请先填写模板名称。")
            return
        self._collect_spec_from_ui()
        template = RuleTemplate.create(name=name, spec=self.current_spec)
        self.template_store.save(template)
        QMessageBox.information(self, "Saved", f"模板“{name}”已保存。")

    def _collect_spec_from_ui(self) -> None:
        spec = self.current_spec.to_dict()
        spec["output_variant"] = self.output_variant_combo.currentData()
        spec["document_structure"]["thesis_type"] = self.thesis_type_combo.currentText()
        spec["document_structure"]["sections"] = [line.strip() for line in self.sections_edit.toPlainText().splitlines() if line.strip()]
        spec["document_structure"]["normalize_heading_numbers"] = self.normalize_headings_checkbox.isChecked()

        spec["page_setup"]["paper_size"] = self.paper_size_combo.currentText()
        spec["page_setup"]["margins_cm"] = {key: spin.value() for key, spin in self.margin_spins.items()}
        spec["headers_footers"]["different_first_page"] = self.different_first_page_checkbox.isChecked()
        spec["headers_footers"]["page_number"] = {
            "enabled": self.page_number_enabled_checkbox.isChecked(),
            "position": self.page_number_position_combo.currentText(),
            "alignment": self.page_number_alignment_combo.currentText(),
        }
        spec["toc"]["enabled"] = True
        spec["toc"]["levels"] = self.toc_levels_spin.value()

        styles = {key: self._read_style_row(index) for index, (key, _) in enumerate(STYLE_ROWS)}
        spec["body_styles"]["body"] = styles["body"]
        spec["title_styles"]["heading_1"] = styles["heading_1"]
        spec["title_styles"]["heading_2"] = styles["heading_2"]
        spec["title_styles"]["heading_3"] = styles["heading_3"]
        spec["captions"]["figure"] = styles["figure"]
        spec["captions"]["table"] = styles["table"]

        spec["citations"]["preserve_fields"] = self.preserve_fields_checkbox.isChecked()
        spec["references"]["font_name"] = self.ref_font_edit.text().strip() or "宋体"
        spec["references"]["font_size_pt"] = self.ref_size_spin.value()
        spec["references"]["hanging_indent_cm"] = self.ref_hanging_indent_spin.value()
        spec["equations"]["alignment"] = self.equation_alignment_combo.currentText()
        self.current_spec = FormattingSpec.from_dict(spec)

    def _set_style_row(self, row: int, descriptor: dict) -> None:
        values = [
            descriptor.get("font_name", "宋体"),
            str(descriptor.get("font_size_pt", 12.0)),
            "true" if descriptor.get("bold", False) else "false",
            descriptor.get("alignment", "justify"),
            str(descriptor.get("line_spacing", 1.5)),
            str(descriptor.get("first_line_chars", 2.0)),
        ]
        for column, value in enumerate(values):
            self.styles_table.setItem(row, column, QTableWidgetItem(value))

    def _read_style_row(self, row: int) -> dict:
        def cell_text(column: int, fallback: str) -> str:
            item = self.styles_table.item(row, column)
            return item.text().strip() if item and item.text().strip() else fallback

        return {
            "font_name": cell_text(0, "宋体"),
            "font_size_pt": float(cell_text(1, "12")),
            "bold": cell_text(2, "false").lower() == "true",
            "alignment": cell_text(3, "justify"),
            "line_spacing": float(cell_text(4, "1.5")),
            "first_line_chars": float(cell_text(5, "2.0")),
        }

    def _refresh_scan_summary(self) -> None:
        self._refresh_environment_status()
        document_path = self.document_file_edit.text().strip()
        if not document_path:
            self.scan_summary_browser.setText("尚未选择原始文档。")
            return
        try:
            scan = self.document_service.scan_document(document_path)
        except Exception as exc:
            self.scan_summary_browser.setText(f"扫描失败: {exc}")
            return
        lines = [
            f"Document: {scan.source_path}",
            f"Format: {scan.format}",
            f"Sections: {scan.sections}",
            f"Tables: {scan.table_count}",
            f"Figures: {scan.figure_count}",
            f"Equations: {scan.equation_count}",
            f"Comments: {scan.comments_count}",
            f"Revisions: {scan.revisions_count}",
            f"Fields: {scan.fields_count}",
            "",
            "Risk items:",
            *(f"- {item}" for item in (scan.risk_items or ["No detected risk items."])),
            "",
            "Warnings:",
            *(f"- {item}" for item in (scan.warnings or ["No scan warnings."])),
        ]
        self.scan_summary_browser.setText("\n".join(lines))

    def _refresh_document_map(self) -> None:
        document_path = self.document_file_edit.text().strip()
        if not document_path:
            self.current_document_map = None
            self.structure_table.setRowCount(0)
            self.structure_browser.setText("尚未选择原始文档。")
            return
        try:
            document_map = self.document_map_service.detect(document_path)
        except Exception as exc:
            self.current_document_map = None
            self.structure_table.setRowCount(0)
            self.structure_browser.setText(f"结构识别失败: {exc}")
            return

        self.current_document_map = document_map
        self._populate_structure_editor(document_map)
        self._render_document_map_summary(document_map)

    def _populate_structure_editor(self, document_map: DocumentMap) -> None:
        rows = self.document_map_review_service.build_rows(document_map)
        labels = self.document_map_review_service.available_labels()
        self.structure_table.setRowCount(len(rows))
        for row_index, row in enumerate(rows):
            self.structure_table.setItem(row_index, 0, QTableWidgetItem(row["source_label"]))
            self.structure_table.setItem(
                row_index,
                1,
                QTableWidgetItem(f'{row["start_paragraph"]}-{row["end_paragraph"]}'),
            )
            self.structure_table.setItem(row_index, 2, QTableWidgetItem(f'{row["confidence"]:.2f}'))

            target_combo = QComboBox()
            target_combo.addItems(labels)
            target_index = target_combo.findText(str(row["target_label"]))
            if target_index >= 0:
                target_combo.setCurrentIndex(target_index)
            self.structure_table.setCellWidget(row_index, 3, target_combo)

            confirmed_item = QTableWidgetItem()
            confirmed_item.setFlags(
                Qt.ItemIsEnabled | Qt.ItemIsUserCheckable | Qt.ItemIsSelectable
            )
            confirmed_item.setCheckState(Qt.Checked if row["user_confirmed"] else Qt.Unchecked)
            self.structure_table.setItem(row_index, 4, confirmed_item)
            self.structure_table.setItem(row_index, 5, QTableWidgetItem(str(row["notes"])))

    def _collect_document_map_from_table(self) -> DocumentMap | None:
        if self.current_document_map is None:
            return None

        rows: list[dict[str, object]] = []
        for row_index in range(self.structure_table.rowCount()):
            source_item = self.structure_table.item(row_index, 0)
            note_item = self.structure_table.item(row_index, 5)
            confirmed_item = self.structure_table.item(row_index, 4)
            target_combo = self.structure_table.cellWidget(row_index, 3)
            if source_item is None or target_combo is None:
                continue
            rows.append(
                {
                    "source_label": source_item.text(),
                    "target_label": target_combo.currentText(),
                    "user_confirmed": bool(
                        confirmed_item and confirmed_item.checkState() == Qt.Checked
                    ),
                    "notes": note_item.text().strip() if note_item else "",
                }
            )

        self.current_document_map = self.document_map_review_service.apply_rows(self.current_document_map, rows)
        self.sections_edit.setPlainText("\n".join(section.label for section in self.current_document_map.sections))
        return self.current_document_map

    def _render_document_map_summary(self, document_map: DocumentMap | None) -> None:
        if document_map is None:
            self.structure_browser.setText("尚未生成结构映射。")
            return
        self.structure_browser.setText("\n".join(self.document_map_review_service.summary_lines(document_map)))

    def _apply_structure_mapping(self) -> None:
        document_map = self._collect_document_map_from_table()
        self._render_document_map_summary(document_map)

    def _run_preflight(self) -> PreflightResult:
        if not self.extracted_rule_text.strip():
            self._extract_rules()
        self._collect_spec_from_ui()
        preflight = self.preflight_service.validate(
            document_path=self.document_file_edit.text().strip(),
            output_path=self.output_file_edit.text().strip(),
            extracted_rule_text=self.extracted_rule_text,
            rule_file_path=self.rule_file_edit.text().strip(),
            output_variant=self.current_spec.output_variant,
        )
        self.last_preflight = preflight
        if self.current_document_map is None and preflight.detected_map is not None:
            self.current_document_map = preflight.detected_map
            self._populate_structure_editor(preflight.detected_map)
        self._render_document_map_summary(self._collect_document_map_from_table() or preflight.detected_map)
        self.preflight_browser.setHtml(
            f"<b>Backend</b>: {preflight.backend_name}"
            + f"<br /><b>Ready</b>: {'Yes' if preflight.ready else 'No'}"
            + "<br /><b>Issues</b><ul>"
            + "".join(f"<li>{item}</li>" for item in (preflight.issues or ["No blocking issues."]))
            + "</ul><b>Warnings</b><ul>"
            + "".join(f"<li>{item}</li>" for item in (preflight.warnings or ["No warnings."]))
            + "</ul><b>Notes</b><ul>"
            + "".join(f"<li>{item}</li>" for item in (preflight.notes or ["No extra notes."]))
            + "</ul>"
        )
        return preflight

    def _run_processing(self) -> None:
        preflight = self._run_preflight()
        if not preflight.ready:
            QMessageBox.warning(self, "Preflight failed", "执行前预检未通过，请先解决阻塞项。")
            self._show_dependency_install_dialog(preflight.blocking_dependencies)
            return

        document_path = self.document_file_edit.text().strip()
        output_path = self.output_file_edit.text().strip()
        current_document_map = self._collect_document_map_from_table()
        try:
            report = self.document_service.process_document(
                document_path,
                output_path,
                self.current_spec,
                document_map=current_document_map,
            )
        except Exception as exc:
            QMessageBox.critical(self, "Processing failed", str(exc))
            return

        report.output_variant = self.current_spec.output_variant
        report.document_map = current_document_map
        report.warnings = preflight.warnings + report.warnings
        report.needs_review = report.needs_review + [f"Preflight: {note}" for note in preflight.notes]
        _, html_path = self.report_service.save(report)
        self.current_report = report
        self.current_report_html = str(html_path)

        lines = [
            f"Output variant: {report.output_variant}",
            f"Output document: {report.output_document}",
            f"HTML report: {html_path}",
            "",
            "Module results:",
            *(f"- {item.module_name}: {item.summary}" for item in report.module_results),
            "",
            "Warnings:",
            *(f"- {item}" for item in (report.warnings or ["No warnings."])),
            "",
            "Manual review:",
            *(f"- {item}" for item in (report.needs_review or ["No review items."])),
        ]
        self.result_browser.setText("\n".join(lines))

        self.preview_list.clear()
        for item in report.module_results:
            if item.preview_pdf:
                preview_item = QListWidgetItem(item.module_name)
                preview_item.setData(Qt.UserRole, item.preview_pdf)
                self.preview_list.addItem(preview_item)
        if self.preview_list.count():
            self.preview_list.setCurrentRow(0)

        QMessageBox.information(self, "Completed", "已生成输出文档、模块预览和 HTML 报告。")

    def _show_dependency_install_dialog(self, blocking_dependencies) -> None:
        actionable = [item for item in blocking_dependencies if item.install_url and item.install_label]
        if not actionable:
            return

        dialog = QMessageBox(self)
        dialog.setIcon(QMessageBox.Warning)
        dialog.setWindowTitle("Missing dependencies")
        dialog.setText("Required dependencies are missing.")
        dialog.setInformativeText("Open the installation pages below, complete the setup, and rerun preflight.")
        button_map = {}
        for dependency in actionable:
            button = dialog.addButton(dependency.install_label, QMessageBox.ActionRole)
            button_map[button] = dependency.install_url
        dialog.addButton(QMessageBox.Close)
        dialog.exec()

        clicked = dialog.clickedButton()
        if clicked in button_map:
            QDesktopServices.openUrl(QUrl(button_map[clicked]))

    def _load_preview_from_item(self, current, _previous) -> None:
        preview_path = current.data(Qt.UserRole) if current else None
        self.preview_pane.load_pdf(preview_path)

    def _open_output(self) -> None:
        if self.current_report:
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.current_report.output_document))

    def _open_report(self) -> None:
        if self.current_report_html:
            QDesktopServices.openUrl(QUrl.fromLocalFile(self.current_report_html))

    def _go_previous(self) -> None:
        self.step_list.setCurrentRow(max(0, self.step_list.currentRow() - 1))

    def _go_next(self) -> None:
        self.step_list.setCurrentRow(min(self.step_list.count() - 1, self.step_list.currentRow() + 1))

    def _open_current_preview(self) -> None:
        current = getattr(self, "preview_list", None)
        if current is not None and current.currentItem():
            QDesktopServices.openUrl(QUrl.fromLocalFile(current.currentItem().data(Qt.UserRole)))

    @staticmethod
    def _wrap_layout(layout) -> QWidget:
        widget = QWidget()
        widget.setLayout(layout)
        return widget

from __future__ import annotations

from copy import deepcopy
from dataclasses import dataclass, field
import html
import re
import shutil
from pathlib import Path
from typing import Any
from xml.etree import ElementTree as ET
from zipfile import ZIP_DEFLATED, ZipFile

from thesis_formatter.config import ensure_app_dirs, work_dir
from thesis_formatter.models import DocumentMap, DocumentScanResult, FormattingSpec, ModuleResult, ProcessReport
from thesis_formatter.services.output_audit_service import OutputAuditService
from thesis_formatter.services.preview_service import PreviewService

try:
    import pythoncom
    import win32com.client
except ImportError:  # pragma: no cover - optional dependency
    pythoncom = None
    win32com = None


WD_FORMAT_XML_DOCUMENT = 12
WD_EXPORT_FORMAT_PDF = 17
WD_ALIGN_PARAGRAPH_LEFT = 0
WD_ALIGN_PARAGRAPH_CENTER = 1
WD_ALIGN_PARAGRAPH_RIGHT = 2
WD_ALIGN_PARAGRAPH_JUSTIFY = 3
WD_LINE_SPACE_SINGLE = 0
WD_LINE_SPACE_1PT5 = 1
WD_LINE_SPACE_DOUBLE = 2
WD_LINE_SPACE_EXACTLY = 4
WD_LINE_SPACE_MULTIPLE = 5
WD_HEADER_FOOTER_PRIMARY = 1
WD_HEADER_FOOTER_EVEN_PAGES = 3
WD_PAGE_NUMBER_CENTER = 1
WD_PAGE_NUMBER_LEFT = 0
WD_PAGE_NUMBER_RIGHT = 2
WD_PAGE_NUMBER_STYLE_ARABIC = 0
WD_PAGE_NUMBER_STYLE_UPPERCASE_ROMAN = 1
WD_PAGE_NUMBER_STYLE_LOWERCASE_ROMAN = 2
WD_SECTION_BREAK_NEXT_PAGE = 2
WD_PAGE_BREAK = 7
WD_COLLAPSE_START = 1
WD_COLLAPSE_END = 0
WD_INFO_SECTION_NUMBER = 2
WD_INFO_ADJUSTED_PAGE_NUMBER = 1

CITATION_PATTERN = re.compile(r"\[(?:\d+(?:\s*[-–]\s*\d+)?)(?:\s*,\s*\d+(?:\s*[-–]\s*\d+)?)*\]")
FIGURE_CAPTION_PATTERN = re.compile(r"^(?:图|Figure)\s*\d+(?:[-.]\d+)?\s*", flags=re.IGNORECASE)
TABLE_CAPTION_PATTERN = re.compile(r"^(?:表|Table)\s*\d+(?:[-.]\d+)?\s*", flags=re.IGNORECASE)


class WordCOMUnavailableError(RuntimeError):
    pass


@dataclass
class ParagraphRecord:
    index: int
    paragraph: Any
    text: str
    compact_text: str
    style_name: str
    heading_numbers: list[str] = field(default_factory=list)
    heading_title: str = ""
    heading_level: int | None = None


class WordCOMService:
    def __init__(self, preview_service: PreviewService | None = None) -> None:
        ensure_app_dirs()
        self.preview_service = preview_service or PreviewService()
        self._word_app: Any | None = None
        self._work_dir = work_dir()
        self._work_dir.mkdir(parents=True, exist_ok=True)

    def is_available(self) -> bool:
        return pythoncom is not None and win32com is not None

    def scan_document(self, path: str | Path) -> DocumentScanResult:
        document_path = Path(path)
        if not self.is_available():
            return DocumentScanResult(
                source_path=str(document_path),
                format=document_path.suffix.lower().lstrip("."),
                warnings=["未安装 pywin32，无法执行 Word 深度扫描。"],
            )

        word = self._open_word()
        document = None
        try:
            document = word.Documents.Open(str(document_path), ReadOnly=True, AddToRecentFiles=False)
            style_distribution: dict[str, int] = {}
            chapters: list[str] = []
            for paragraph in list(document.Paragraphs)[:400]:
                text = self._clean_text(paragraph.Range.Text)
                if not text:
                    continue
                style_name = self._style_name(paragraph) or "Unknown"
                style_distribution[style_name] = style_distribution.get(style_name, 0) + 1
                if len(chapters) < 20 and (self._is_heading_style_name(style_name) or self._parse_heading_outline(text)):
                    chapters.append(text)

            scan = DocumentScanResult(
                source_path=str(document_path),
                format=document_path.suffix.lower().lstrip("."),
                sections=document.Sections.Count,
                comments_count=document.Comments.Count,
                revisions_count=document.Revisions.Count,
                fields_count=document.Fields.Count,
                toc_count=document.TablesOfContents.Count,
                table_count=document.Tables.Count,
                figure_count=document.InlineShapes.Count + document.Shapes.Count,
                equation_count=getattr(document.OMaths, "Count", 0),
                style_distribution=style_distribution,
                detected_chapters=chapters,
            )
            if scan.revisions_count:
                scan.risk_items.append("文档包含修订痕迹，处理时会尽量保留。")
            if scan.comments_count:
                scan.risk_items.append("文档包含批注，建议输出后人工复核批注锚点。")
            if scan.fields_count:
                scan.risk_items.append("文档包含域对象，处理后将尝试刷新目录与页码。")
            return scan
        except Exception as exc:  # pragma: no cover - COM dependent
            return DocumentScanResult(
                source_path=str(document_path),
                format=document_path.suffix.lower().lstrip("."),
                warnings=[f"Word 扫描失败: {exc}"],
            )
        finally:
            if document is not None:
                self._safe_close_document(document, False)

    def process_document(
        self,
        source_path: str | Path,
        output_path: str | Path,
        spec: FormattingSpec,
        document_map: DocumentMap | None = None,
    ) -> ProcessReport:
        source = Path(source_path)
        output = Path(output_path)
        output.parent.mkdir(parents=True, exist_ok=True)

        if not self.is_available():
            raise WordCOMUnavailableError("pywin32/Word COM 不可用，无法执行文档处理。")

        scan = self.scan_document(source)
        working_copy = self._prepare_working_copy(source)
        if source.suffix.lower() == ".doc":
            working_copy = self.convert_doc_to_docx(working_copy)

        shutil.copy2(working_copy, output)
        word = self._open_word()
        reference_field_results = self._snapshot_reference_field_results(word, working_copy)
        document = None
        module_results: list[ModuleResult] = []
        warnings: list[str] = []
        review_items: list[str] = list(scan.risk_items)
        anonymization_actions: list[str] = []
        try:
            document = word.Documents.Open(str(output), ReadOnly=False, AddToRecentFiles=False)
            track_revisions = bool(document.TrackRevisions)
            document.TrackRevisions = False

            base_name = output.stem
            self._apply_page_setup(document, spec.page_setup)
            self._ensure_generated_sections(document, spec, document_map=document_map)
            self._normalize_document_structure(document, spec, document_map=document_map)
            document.Save()
            module_results.append(self._build_module_result(document, base_name, "页面与分节", "已应用页边距、摘要分页和参考文献分节。"))

            self._apply_style_definitions(document, spec)
            self._apply_paragraph_styles(document, spec, document_map=document_map)
            self._repair_reference_fields(
                document,
                document_map=document_map,
                source_field_results=reference_field_results,
            )
            self._normalize_figure_paragraphs(document)
            self._normalize_figure_layout(document, spec)
            self._apply_caption_styles(document, spec)
            self._apply_generated_text_replacements(document, spec)
            self._normalize_temperature_notation_in_document(document, document_map=document_map)
            self._reapply_body_paragraph_styles(document, spec, document_map=document_map)
            self._apply_citation_superscripts(document, document_map=document_map)
            self._stabilize_caption_styles(document, spec)
            document.Save()
            module_results.append(
                self._build_module_result(
                    document,
                    base_name,
                    "标题与正文",
                    "已重建标题层级，并按学校指南修正文摘、关键词与引文上标样式。",
                )
            )

            self._apply_equation_format(document, spec.equations)
            document.Save()
            module_results.append(self._build_module_result(document, base_name, "图表与公式", "已处理题注与公式段落。"))

            self._apply_headers_footers(document, spec.headers_footers)
            self._refresh_toc(document, spec)
            self._strip_leading_page_breaks_from_structural_paragraphs(document, document_map=document_map)
            self._rebuild_required_section_breaks(document, document_map=document_map)
            self._ensure_front_matter_section_boundaries(document, document_map=document_map)
            self._repair_front_matter_section_boundaries(document, document_map=document_map)
            self._apply_headers_footers(document, spec.headers_footers)
            document.Save()
            module_results.append(self._build_module_result(document, base_name, "页眉页脚与目录", "已按分节更新页眉页脚与页码。"))

            self._apply_reference_section(document, spec.references, document_map=document_map)
            document.Save()
            self._strip_reference_list_format(document, document_map=document_map)
            document.Save()
            self._stabilize_reference_paragraph_styles(document, spec.references, document_map=document_map)
            document.Save()
            self._prevent_reference_page_splits(document, document_map=document_map)
            document.Save()
            module_results.append(self._build_module_result(document, base_name, "引用与参考文献", "已规范参考文献标题和段落格式。"))

            blind_review_plan = self._blind_review_plan(spec)
            if blind_review_plan.get("enabled"):
                anonymization_actions, blind_review_notes = self._apply_blind_review(
                    document,
                    spec,
                    scan=scan,
                    document_map=document_map,
                )
                review_items.extend(blind_review_notes)
                module_results.append(
                    self._build_module_result(
                        document,
                        base_name,
                        "盲审匿名化",
                        "已按盲审策略处理身份信息、批注和修订风险。",
                        changes=anonymization_actions,
                    )
                )

            document.TrackRevisions = track_revisions
        except Exception as exc:  # pragma: no cover - COM dependent
            warnings.append(f"Word 处理过程中发生异常: {exc}")
        finally:
            if document is not None:
                self._safe_close_document(document, True)

        if scan.comments_count or scan.revisions_count:
            review_items.append("请复核批注与修订在导出文档中的锚定位置。")
        if scan.fields_count:
            review_items.append("请在 Word 中再次更新全部域，确认引用和交叉引用显示正确。")
        try:
            self._normalize_keyword_paragraph_indents_in_docx(output)
        except Exception as exc:
            warnings.append(f"关键词段缩进兜底清理失败: {exc}")
        try:
            self._normalize_generated_paragraphs_in_docx(output)
        except Exception as exc:
            warnings.append(f"导出 DOCX XML 兜底清理失败: {exc}")
        try:
            self._finalize_front_matter_section_boundaries(output, spec, document_map=document_map)
        except Exception as exc:
            warnings.append(f"输出分节收尾修复失败: {exc}")

        audit_findings: list[str] = []
        try:
            audit_findings = OutputAuditService().audit_docx(output)
        except Exception as exc:
            warnings.append(f"输出审计失败: {exc}")

        guideline_findings: list[str] = []
        try:
            final_document = word.Documents.Open(str(output), ReadOnly=True, AddToRecentFiles=False)
            try:
                guideline_findings = self._collect_guideline_findings(final_document, spec)
            finally:
                self._safe_close_document(final_document, False)
        except Exception as exc:
            warnings.append(f"学校指南内容校验失败: {exc}")

        return ProcessReport.create(
            source_document=str(source),
            output_document=str(output),
            scan=scan,
            module_results=module_results,
            output_variant=spec.output_variant,
            warnings=warnings,
            needs_review=review_items,
            anonymization_actions=anonymization_actions,
            guideline_findings=guideline_findings,
            audit_findings=audit_findings,
            document_map=document_map,
        )

    def convert_doc_to_docx(self, path: Path) -> Path:
        if path.suffix.lower() != ".doc":
            return path
        word = self._open_word()
        document = None
        target_path = self._work_dir / f"{path.stem}-converted.docx"
        try:
            document = word.Documents.Open(str(path), ReadOnly=True, AddToRecentFiles=False)
            document.SaveAs2(str(target_path), FileFormat=WD_FORMAT_XML_DOCUMENT)
            return target_path
        finally:
            if document is not None:
                self._safe_close_document(document, False)

    def export_pdf(self, docx_path: Path, pdf_path: Path) -> Path:
        word = self._open_word()
        document = None
        try:
            document = word.Documents.Open(str(docx_path), ReadOnly=True, AddToRecentFiles=False)
            self._export_document_pdf(document, pdf_path)
            return pdf_path
        finally:
            if document is not None:
                self._safe_close_document(document, False)

    def _finalize_front_matter_section_boundaries(
        self,
        output_path: Path,
        spec: FormattingSpec,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        word = self._open_word()
        document = None
        try:
            document = word.Documents.Open(str(output_path), ReadOnly=False, AddToRecentFiles=False)
            self._repair_front_matter_section_boundaries(document, document_map=document_map)
            self._apply_headers_footers(document, spec.headers_footers)
        finally:
            if document is not None:
                self._safe_close_document(document, True)

    def shutdown(self) -> None:
        if self._word_app is not None:
            self._word_app.Quit()
            self._word_app = None

    def _open_word(self):
        if not self.is_available():
            raise WordCOMUnavailableError("Word COM 不可用。")
        if self._word_app is None:
            pythoncom.CoInitialize()
            self._word_app = win32com.client.DispatchEx("Word.Application")
            self._word_app.Visible = False
            self._word_app.DisplayAlerts = 0
        return self._word_app

    def _prepare_working_copy(self, source: Path) -> Path:
        target = self._work_dir / source.name
        shutil.copy2(source, target)
        return target

    def _build_module_result(
        self,
        document,
        base_name: str,
        module_name: str,
        summary: str,
        changes: list[str] | None = None,
    ) -> ModuleResult:
        preview_path = self.preview_service.module_preview_path(base_name, module_name)
        try:
            self._export_document_pdf(document, preview_path)
            preview_pdf = str(preview_path)
        except Exception:
            preview_pdf = None
        return ModuleResult(
            module_name=module_name,
            status="completed",
            summary=summary,
            preview_pdf=preview_pdf,
            changes=changes or [],
        )

    @staticmethod
    def _export_document_pdf(document, pdf_path: Path) -> None:
        document.ExportAsFixedFormat(str(pdf_path), ExportFormat=WD_EXPORT_FORMAT_PDF)

    @staticmethod
    def _safe_close_document(document, save_changes: bool) -> None:
        try:
            document.Close(save_changes)
        except Exception:
            pass

    def _apply_page_setup(self, document, page_setup: dict[str, Any]) -> None:
        margins = page_setup.get("margins_cm", {})
        for section in document.Sections:
            page = section.PageSetup
            paper_size = page_setup.get("paper_size", "A4")
            if str(paper_size).upper() == "A4":
                page.PaperSize = 7
            elif str(paper_size).upper() == "A3":
                page.PaperSize = 6
            for key, value in margins.items():
                points = float(value) * 28.3465
                if key == "top":
                    page.TopMargin = points
                elif key == "bottom":
                    page.BottomMargin = points
                elif key == "left":
                    page.LeftMargin = points
                elif key == "right":
                    page.RightMargin = points
            header_distance = page_setup.get("header_distance_cm")
            if isinstance(header_distance, (int, float)):
                page.HeaderDistance = float(header_distance) * 28.3465
            footer_distance = page_setup.get("footer_distance_cm")
            if isinstance(footer_distance, (int, float)):
                page.FooterDistance = float(footer_distance) * 28.3465
            gutter = page_setup.get("gutter_cm")
            if isinstance(gutter, (int, float)):
                page.Gutter = float(gutter) * 28.3465

    def _ensure_generated_sections(
        self,
        document,
        spec: FormattingSpec,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        self._ensure_front_matter_sections(document, spec, document_map=document_map)
        self._ensure_english_abstract(document, spec, document_map=document_map)
        self._ensure_conclusion_section(document, spec, document_map=document_map)

    def _ensure_front_matter_sections(
        self,
        document,
        spec: FormattingSpec,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)

        if self._should_remove_leading_title_before_abstract(markers):
            markers["title"].paragraph.Range.Delete()
            records = self._collect_paragraph_records(document)
            markers = self._find_structure_markers(records, document_map=document_map)

        if spec.toc.get("enabled", True) and self._should_insert_toc_before_abstract(markers):
            self._insert_toc_placeholder_before(document, markers["abstract"].index)

    @staticmethod
    def _should_remove_leading_title_before_abstract(markers: dict[str, ParagraphRecord | None]) -> bool:
        title = markers.get("title")
        toc = markers.get("toc")
        abstract = markers.get("abstract")
        if title is None or abstract is None or toc is not None:
            return False
        return title.index + 1 == abstract.index

    @staticmethod
    def _should_insert_toc_before_abstract(markers: dict[str, ParagraphRecord | None]) -> bool:
        return markers.get("toc") is None and markers.get("abstract") is not None

    def _insert_toc_placeholder_before(self, document, paragraph_index: int) -> None:
        target_index = min(max(int(paragraph_index), 1), int(document.Paragraphs.Count))
        target_range = document.Paragraphs.Item(target_index).Range.Duplicate
        target_range.Collapse(WD_COLLAPSE_START)
        target_range.InsertBefore("目录\r\r")

    def _ensure_english_abstract(
        self,
        document,
        spec: FormattingSpec,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        english_spec = dict(spec.generated_sections.get("english_abstract") or {})
        if not english_spec:
            return

        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        if markers.get("english_abstract") is not None:
            return

        abstract_record = markers.get("abstract")
        body_start = markers.get("body_start")
        if abstract_record is None or body_start is None:
            return

        summary = self._clean_text(str(english_spec.get("content", "") or ""))
        keywords_line = self._clean_text(str(english_spec.get("keywords_line", "") or ""))
        if not summary or not keywords_line:
            return

        title = self._clean_text(str(english_spec.get("title", "") or "Abstract"))
        self._insert_paragraph_block_before(document, body_start.index, [title, summary, keywords_line])

    def _ensure_conclusion_section(
        self,
        document,
        spec: FormattingSpec,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        conclusion_spec = dict(spec.generated_sections.get("conclusion") or {})
        if not conclusion_spec:
            return

        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        references_record = markers.get("references")
        if references_record is None:
            return

        for record in records:
            if record.index >= references_record.index:
                break
            if "结论" in record.text and self._heading_chapter_number(record) is not None:
                return

        paragraphs = [
            self._clean_text(str(item or ""))
            for item in conclusion_spec.get("paragraphs", [])
            if self._clean_text(str(item or ""))
        ]
        if not paragraphs:
            return

        title = self._clean_text(str(conclusion_spec.get("title", "") or ""))
        if not title:
            title = f"{self._to_chinese_chapter_number(self._next_body_chapter_number(records, references_record.index))} 结论与创新点"
        self._insert_paragraph_block_before(document, references_record.index, [title, *paragraphs])

    def _insert_paragraph_block_before(self, document, paragraph_index: int, lines: list[str]) -> None:
        content = [self._clean_text(line) for line in lines if self._clean_text(line)]
        if not content:
            return
        target_index = min(max(int(paragraph_index), 1), int(document.Paragraphs.Count))
        target_range = document.Paragraphs.Item(target_index).Range.Duplicate
        target_range.Collapse(WD_COLLAPSE_START)
        target_range.InsertBefore("".join(f"{line}\r" for line in content))

    def _apply_generated_text_replacements(self, document, spec: FormattingSpec) -> None:
        replacements = spec.generated_sections.get("text_replacements") or []
        for paragraph in self._iter_collection(getattr(document, "Paragraphs", [])):
            text = self._clean_text(getattr(paragraph.Range, "Text", ""))
            if not text:
                continue
            updated = text
            for item in replacements:
                if isinstance(item, dict):
                    find_text = str(item.get("find", "") or "")
                    replace_text = str(item.get("replace", "") or "")
                else:
                    try:
                        find_text, replace_text = item
                    except Exception:
                        continue
                if find_text:
                    updated = updated.replace(find_text, replace_text)
            if updated != text:
                self._replace_paragraph_text(paragraph, updated)

    def _normalize_temperature_notation_in_document(
        self,
        document,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        english_abstract_start = markers.get("english_abstract").index if markers.get("english_abstract") else None
        body_start = markers.get("body_start").index if markers.get("body_start") else None
        references_start = markers.get("references").index if markers.get("references") else None

        for record in records:
            if references_start and record.index >= references_start:
                continue
            if self._looks_like_caption(record.text):
                continue
            prefer_celsius_symbol = True
            if english_abstract_start and body_start and english_abstract_start < record.index < body_start:
                prefer_celsius_symbol = False
            updated = self._normalize_temperature_text(
                record.text,
                prefer_celsius_symbol=prefer_celsius_symbol,
            )
            if updated != record.text:
                self._replace_paragraph_text(record.paragraph, updated)

    @staticmethod
    def _normalize_temperature_text(text: str, *, prefer_celsius_symbol: bool) -> str:
        source = text or ""
        if prefer_celsius_symbol:
            normalized = re.sub(r"(?<=\d)\s*°\s*C", " ℃", source)
            normalized = re.sub(r"(?<=\d)\s*℃", " ℃", normalized)
            return normalized
        normalized = re.sub(r"(?<=\d)\s*℃", " °C", source)
        normalized = re.sub(r"(?<=\d)\s*°\s*C", " °C", normalized)
        return normalized

    def _normalize_document_structure(
        self,
        document,
        spec: FormattingSpec,
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        targets = self._section_break_targets(records, markers)
        self._trim_breaks_before_targets(document, targets)

        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        targets = self._section_break_targets(records, markers)
        self._insert_required_section_breaks(targets)

        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)

        title_record = markers.get("title")
        toc_record = markers.get("toc")
        abstract_record = markers.get("abstract")
        english_abstract_record = markers.get("english_abstract")
        references_record = markers.get("references")
        body_start = markers.get("body_start")

        if title_record is not None:
            self._apply_title_paragraph(title_record.paragraph)

        if toc_record is not None:
            self._replace_paragraph_text(toc_record.paragraph, "目录")
            self._apply_non_outline_heading_style(document, toc_record.paragraph, spec.title_styles.get("heading_1", {}))

        if abstract_record is not None:
            self._replace_paragraph_text(abstract_record.paragraph, "摘要")
            self._apply_heading_paragraph_style(document, abstract_record.paragraph, 1, spec)

        if english_abstract_record is not None:
            self._replace_paragraph_text(english_abstract_record.paragraph, "Abstract")
            self._apply_heading_paragraph_style(document, english_abstract_record.paragraph, 1, spec)

        if references_record is not None:
            self._replace_paragraph_text(references_record.paragraph, "参考文献")
            self._apply_heading_paragraph_style(document, references_record.paragraph, 1, spec)

        abstract_start = abstract_record.index if abstract_record else None
        english_abstract_start = english_abstract_record.index if english_abstract_record else None
        body_start_index = body_start.index if body_start else None
        references_start = references_record.index if references_record else None
        planned_heading_numbers = self._plan_body_heading_numbers(
            records,
            body_start_index=body_start_index,
            references_start=references_start,
        )

        for record in records:
            if title_record and record.index == title_record.index:
                continue
            if abstract_record and record.index == abstract_record.index:
                continue
            if english_abstract_record and record.index == english_abstract_record.index:
                continue
            if references_record and record.index == references_record.index:
                continue
            if references_start and record.index > references_start:
                continue

            special_level = self._special_heading_level(record.text)
            if special_level is not None:
                if record.compact_text.rstrip("：:") == "目录":
                    self._apply_non_outline_heading_style(document, record.paragraph, spec.title_styles.get("heading_1", {}))
                else:
                    self._apply_heading_paragraph_style(document, record.paragraph, special_level, spec)
                continue

            if record.heading_level is not None:
                normalized = self._normalized_heading_text(record, heading_numbers=planned_heading_numbers.get(record.index))
                self._replace_paragraph_text(record.paragraph, normalized)
                self._apply_heading_paragraph_style(document, record.paragraph, record.heading_level, spec)
                continue

            if abstract_start and english_abstract_start and abstract_start < record.index < english_abstract_start:
                descriptor = (
                    self._abstract_keyword_descriptor(spec, english=False)
                    if self._is_keyword_paragraph(record.text)
                    else spec.body_styles.get("abstract", {})
                )
                self._apply_body_paragraph_style(document, record.paragraph, descriptor)
                continue
            if english_abstract_start and body_start_index and english_abstract_start < record.index < body_start_index:
                descriptor = (
                    self._abstract_keyword_descriptor(spec, english=True)
                    if self._is_keyword_paragraph(record.text)
                    else spec.body_styles.get("english_abstract", {})
                )
                self._apply_body_paragraph_style(document, record.paragraph, descriptor)
                continue
            if abstract_start and body_start_index and not english_abstract_start and abstract_start < record.index < body_start_index:
                descriptor = (
                    self._abstract_keyword_descriptor(spec, english=False)
                    if self._is_keyword_paragraph(record.text)
                    else spec.body_styles.get("abstract", {})
                )
                self._apply_body_paragraph_style(document, record.paragraph, descriptor)
                continue

            if self._looks_like_caption(record.text):
                continue

            self._apply_body_paragraph_style(document, record.paragraph, spec.body_styles.get("body", {}))

    def _apply_style_definitions(self, document, spec: FormattingSpec) -> None:
        normal_style = self._resolve_style(document, ("Normal", "正文", "Body Text", "First Paragraph"))
        if normal_style:
            self._apply_style_descriptor(normal_style, spec.body_styles.get("body", {}))

        heading_map = {
            "heading_1": ("Heading 1", "标题 1"),
            "heading_2": ("Heading 2", "标题 2"),
            "heading_3": ("Heading 3", "标题 3"),
        }
        for key, aliases in heading_map.items():
            style = self._resolve_style(document, aliases)
            if style:
                self._apply_style_descriptor(style, spec.title_styles.get(key, {}))

    def _apply_paragraph_styles(
        self,
        document,
        spec: FormattingSpec,
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        abstract_start = markers.get("abstract").index if markers.get("abstract") else None
        english_abstract_start = markers.get("english_abstract").index if markers.get("english_abstract") else None
        body_start = markers.get("body_start").index if markers.get("body_start") else None
        references_start = markers.get("references").index if markers.get("references") else None

        for record in records:
            special_level = self._special_heading_level(record.text)
            if special_level is not None:
                if record.compact_text.rstrip("：:") == "目录":
                    self._apply_non_outline_heading_style(document, record.paragraph, spec.title_styles.get("heading_1", {}))
                else:
                    self._apply_heading_paragraph_style(document, record.paragraph, special_level, spec)
                continue
            if abstract_start and english_abstract_start and abstract_start < record.index < english_abstract_start:
                self._apply_body_paragraph_style(document, record.paragraph, spec.body_styles.get("abstract", {}))
                continue
            if english_abstract_start and body_start and english_abstract_start < record.index < body_start:
                self._apply_body_paragraph_style(document, record.paragraph, spec.body_styles.get("english_abstract", {}))
                continue
            if abstract_start and body_start and not english_abstract_start and abstract_start < record.index < body_start:
                self._apply_body_paragraph_style(document, record.paragraph, spec.body_styles.get("abstract", {}))
                continue
            if references_start and record.index > references_start:
                continue
            if self._looks_like_caption(record.text):
                continue
            if record.heading_level is not None:
                self._apply_heading_paragraph_style(document, record.paragraph, record.heading_level, spec)

    def _apply_caption_styles(self, document, spec: FormattingSpec) -> None:
        caption_style = self._resolve_style(document, ("Caption", "题注"))
        if caption_style:
            self._apply_style_descriptor(caption_style, spec.captions.get("figure", {}))
        for paragraph in document.Paragraphs:
            text = self._clean_text(paragraph.Range.Text)
            if not text:
                continue
            if self._looks_like_figure_caption(text):
                if caption_style:
                    try:
                        paragraph.Range.Style = caption_style
                    except Exception:
                        pass
                self._apply_range_style(paragraph.Range, spec.captions.get("figure", {}))
            elif self._looks_like_table_caption(text):
                if caption_style:
                    try:
                        paragraph.Range.Style = caption_style
                    except Exception:
                        pass
                self._apply_range_style(paragraph.Range, spec.captions.get("table", {}))
        self._renumber_figure_captions(document, spec)

    def _stabilize_caption_styles(self, document, spec: FormattingSpec) -> None:
        caption_style = self._resolve_style(document, ("Caption", "题注"))
        figure_descriptor = dict(spec.captions.get("figure", {}))
        english_figure_descriptor = dict(figure_descriptor)
        english_figure_descriptor["font_name"] = "Times New Roman"
        english_figure_descriptor["font_name_ascii"] = "Times New Roman"
        english_figure_descriptor["font_name_far_east"] = "Times New Roman"
        table_descriptor = dict(spec.captions.get("table", {}))
        english_table_descriptor = dict(table_descriptor)
        english_table_descriptor["font_name"] = "Times New Roman"
        english_table_descriptor["font_name_ascii"] = "Times New Roman"
        english_table_descriptor["font_name_far_east"] = "Times New Roman"

        for paragraph in self._iter_collection(getattr(document, "Paragraphs", [])):
            text = self._clean_text(getattr(paragraph.Range, "Text", ""))
            if not text:
                continue

            descriptor = None
            if self._looks_like_figure_caption(text):
                descriptor = english_figure_descriptor if text.lower().startswith("figure ") else figure_descriptor
            elif self._looks_like_table_caption(text):
                descriptor = english_table_descriptor if text.lower().startswith("table ") else table_descriptor
            if descriptor is None:
                continue

            if caption_style:
                try:
                    paragraph.Range.Style = caption_style
                except Exception:
                    pass
            self._apply_range_style(paragraph.Range, descriptor)
            self._center_paragraph(paragraph)

    def _normalize_figure_paragraphs(self, document) -> None:
        paragraphs = list(self._iter_collection(getattr(document, "Paragraphs", [])))
        for paragraph_index, paragraph in enumerate(paragraphs, start=1):
            if not self._paragraph_has_drawing(paragraph):
                continue
            self._apply_figure_paragraph_style(paragraph)
            embedded_caption = self._extract_embedded_figure_caption(getattr(paragraph.Range, "Text", ""))
            if embedded_caption is None:
                continue
            caption_text = embedded_caption["text"]
            if not self._looks_like_figure_caption(caption_text):
                continue
            self._split_embedded_figure_caption(
                document,
                paragraph,
                paragraph_index=paragraph_index,
                start_offset=embedded_caption["start_offset"],
                caption_text=caption_text,
            )

    def _apply_figure_paragraph_style(self, paragraph) -> None:
        self._center_paragraph(paragraph)
        paragraph_format = paragraph.Range.ParagraphFormat
        paragraph_format.LineSpacingRule = WD_LINE_SPACE_SINGLE
        paragraph_format.LineSpacing = 12.0
        paragraph_format.SpaceBefore = 0
        paragraph_format.SpaceAfter = 0
        paragraph_format.FirstLineIndent = 0
        try:
            paragraph_format.CharacterUnitFirstLineIndent = 0
        except Exception:
            pass

    @staticmethod
    def _extract_embedded_figure_caption(text: str) -> dict[str, Any] | None:
        trimmed = (text or "").rstrip("\r")
        if not trimmed:
            return None
        match = re.match(r"^([/\x01\s\t]+)(.+?)\s*$", trimmed)
        if match is None:
            return None
        prefix = match.group(1)
        if "/" not in prefix and "\x01" not in prefix:
            return None
        caption_text = match.group(2).strip()
        if not caption_text or not re.search(r"[^\s/\x01]", caption_text):
            return None
        return {"start_offset": len(prefix), "text": caption_text}

    def _split_embedded_figure_caption(
        self,
        document,
        paragraph,
        *,
        paragraph_index: int,
        start_offset: int,
        caption_text: str,
    ) -> None:
        next_paragraph_text = ""
        if paragraph_index < int(getattr(document.Paragraphs, "Count", 0) or 0):
            next_paragraph = document.Paragraphs.Item(paragraph_index + 1)
            next_paragraph_text = self._clean_text(getattr(next_paragraph.Range, "Text", ""))
        if self._compact_text(next_paragraph_text) == self._compact_text(caption_text):
            self._delete_paragraph_text(paragraph, start_offset)
            return

        self._delete_paragraph_text(paragraph, start_offset)
        paragraph.Range.InsertParagraphAfter()
        inserted = document.Paragraphs.Item(paragraph_index + 1)
        self._replace_paragraph_text(inserted, caption_text)
        self._center_paragraph(inserted)

    @staticmethod
    def _delete_paragraph_text(paragraph, start_offset: int) -> None:
        text_range = paragraph.Range.Duplicate
        text_range.SetRange(paragraph.Range.Start + start_offset, paragraph.Range.End - 1)
        if text_range.Start < text_range.End:
            text_range.Delete()

    def _apply_citation_superscripts(
        self,
        document,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        references_start = markers.get("references").index if markers.get("references") else None

        for paragraph_index, paragraph in enumerate(self._iter_collection(getattr(document, "Paragraphs", [])), start=1):
            raw_text = str(getattr(paragraph.Range, "Text", "") or "")
            text = self._clean_text(raw_text)
            if not text:
                continue
            if references_start and paragraph_index >= references_start:
                continue
            flags = self._citation_superscript_flags(raw_text)
            if not any(flags):
                continue
            self._apply_superscript_flags_to_paragraph(paragraph, flags)

    def _citation_superscript_flags(self, text: str) -> list[bool]:
        content = str(text or "").rstrip("\r")
        flags = [False] * len(content)
        for occurrence in self._collect_citation_occurrences(content):
            if not occurrence["superscript"]:
                continue
            for index in range(occurrence["start"], occurrence["end"]):
                flags[index] = True
        return flags

    def _apply_superscript_flags_to_paragraph(self, paragraph, flags: list[bool]) -> None:
        paragraph_text = str(getattr(paragraph.Range, "Text", "") or "").rstrip("\r")
        base_start = int(getattr(paragraph.Range, "Start", 0) or 0)
        for index in range(min(len(paragraph_text), len(flags))):
            character_range = paragraph.Range.Duplicate
            character_range.SetRange(base_start + index, base_start + index + 1)
            try:
                character_range.Font.Superscript = bool(flags[index])
            except Exception:
                continue

    def _normalize_figure_layout(self, document, spec: FormattingSpec) -> None:
        paragraphs = list(self._iter_collection(getattr(document, "Paragraphs", [])))
        texts = [self._clean_text(getattr(paragraph.Range, "Text", "")) for paragraph in paragraphs]
        figure_plans: list[dict[str, Any]] = []
        next_number = 1

        for index, paragraph in enumerate(paragraphs):
            if not self._paragraph_has_drawing(paragraph):
                continue
            caption = self._find_nearby_figure_caption(texts, index)
            if caption is None:
                caption_text = self._infer_missing_figure_caption(self._nearby_context_texts(texts, index), next_number)
                figure_plans.append(
                    {
                        "drawing_index": index,
                        "caption_index": None,
                        "caption_text": caption_text,
                    }
                )
            else:
                caption_index, caption_text = caption
                normalized = self._normalize_figure_caption_text(caption_text, next_number)
                figure_plans.append(
                    {
                        "drawing_index": index,
                        "caption_index": caption_index,
                        "caption_text": normalized,
                        "old_number": self._extract_figure_number(caption_text),
                        "new_number": next_number,
                    }
                )
            next_number += 1

        for plan in reversed(figure_plans):
            drawing_paragraph = document.Paragraphs.Item(plan["drawing_index"] + 1)
            self._center_paragraph(drawing_paragraph)
            caption_index = plan.get("caption_index")
            if caption_index is None:
                self._insert_caption_after_paragraph(
                    document,
                    plan["drawing_index"] + 1,
                    plan["caption_text"],
                    spec.captions.get("figure", {}),
                )
                continue

            removed = self._trim_blank_paragraphs_between(document, plan["drawing_index"] + 1, caption_index + 1)
            caption_paragraph = document.Paragraphs.Item(caption_index + 1 - removed)
            self._replace_paragraph_text(caption_paragraph, plan["caption_text"])
            self._apply_range_style(caption_paragraph.Range, spec.captions.get("figure", {}))
            self._center_paragraph(caption_paragraph)
            old_number = plan.get("old_number")
            new_number = plan.get("new_number")
            if old_number and new_number and old_number != new_number:
                self._update_nearby_figure_references(document, caption_index + 1, old_number, new_number)

    def _repair_reference_fields(self, document, *, document_map: DocumentMap | None = None) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        references_record = markers.get("references")
        if references_record is None:
            return

        bookmark_numbers = self._reference_bookmark_numbers(document, references_record.index)
        if not bookmark_numbers:
            return

        references_start = int(references_record.index)
        for paragraph_index, paragraph in enumerate(self._iter_collection(getattr(document, "Paragraphs", [])), start=1):
            if paragraph_index >= references_start:
                break
            fields = list(self._iter_collection(getattr(paragraph.Range, "Fields", [])))
            for field in reversed(fields):
                number = self._resolve_reference_field_number(field.Code.Text, bookmark_numbers)
                if number is None:
                    continue
                field.Result.Text = f"[{number}]"
                self._apply_range_style(field.Result, {"font_name_ascii": "Times New Roman", "font_name_far_east": "宋体"}, font_only=False)
                try:
                    field.Result.Font.Superscript = True
                except Exception:
                    pass
                try:
                    field.Unlink()
                except Exception:
                    pass

    def _reference_bookmark_numbers(self, document, references_start: int) -> dict[str, int]:
        numbers: dict[str, int] = {}
        reference_number = 0
        bookmarks = list(self._iter_collection(getattr(document, "Bookmarks", [])))
        for paragraph_index, paragraph in enumerate(self._iter_collection(getattr(document, "Paragraphs", [])), start=1):
            if paragraph_index < references_start:
                continue
            text = self._clean_text(paragraph.Range.Text)
            if not text:
                continue
            style_name = self._style_name(paragraph)
            compact = self._compact_text(text).rstrip("：:")
            if paragraph_index == references_start and compact == "参考文献":
                continue
            if paragraph_index > references_start and self._is_structural_heading_paragraph(text, style_name):
                break
            reference_number += 1
            para_start = paragraph.Range.Start
            para_end = paragraph.Range.End
            for bookmark in bookmarks:
                bookmark_start = getattr(bookmark.Range, "Start", -1)
                if para_start <= bookmark_start < para_end:
                    numbers[getattr(bookmark, "Name", "")] = reference_number
        return numbers

    @staticmethod
    def _extract_reference_bookmark_name(field_code: str) -> str | None:
        match = re.search(r"\bREF\s+([A-Za-z_][A-Za-z0-9_]*)\b", field_code or "", flags=re.IGNORECASE)
        if match is None:
            return None
        return match.group(1)

    def _resolve_reference_field_number(
        self,
        field_code: str,
        bookmark_numbers: dict[str, int],
    ) -> int | None:
        bookmark_name = self._extract_reference_bookmark_name(field_code)
        if bookmark_name is None:
            return None
        return bookmark_numbers.get(bookmark_name)

    def _repair_reference_fields(
        self,
        document,
        *,
        document_map: DocumentMap | None = None,
        source_field_results: dict[str, str] | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        references_record = markers.get("references")
        if references_record is None:
            return

        bookmark_numbers = self._reference_bookmark_numbers(document, references_record.index)
        if not bookmark_numbers and not source_field_results:
            return

        references_start = int(references_record.index)
        for paragraph_index, paragraph in enumerate(self._iter_collection(getattr(document, "Paragraphs", [])), start=1):
            if paragraph_index >= references_start:
                break
            fields = list(self._iter_collection(getattr(paragraph.Range, "Fields", [])))
            for field in reversed(fields):
                replacement = self._resolve_reference_field_text(
                    getattr(field.Code, "Text", ""),
                    source_field_results or {},
                    bookmark_numbers,
                )
                if replacement is None:
                    continue
                field.Result.Text = replacement
                self._apply_range_style(
                    field.Result,
                    {"font_name_ascii": "Times New Roman", "font_name_far_east": "宋体"},
                    font_only=True,
                )
                try:
                    field.Result.Font.Superscript = True
                except Exception:
                    pass
                try:
                    field.Unlink()
                except Exception:
                    pass

    @staticmethod
    def _normalize_field_code(field_code: str) -> str:
        return " ".join((field_code or "").split())

    def _resolve_reference_field_text(
        self,
        field_code: str,
        source_field_results: dict[str, str],
        bookmark_numbers: dict[str, int],
    ) -> str | None:
        normalized_code = self._normalize_field_code(field_code)
        if normalized_code in source_field_results:
            return source_field_results[normalized_code]
        number = self._resolve_reference_field_number(field_code, bookmark_numbers)
        if number is None:
            return None
        return f"[{number}]"

    def _snapshot_reference_field_results(self, word, path: Path) -> dict[str, str]:
        document = None
        results: dict[str, str] = {}
        try:
            document = word.Documents.Open(str(path), ReadOnly=True, AddToRecentFiles=False)
            for paragraph in self._iter_collection(getattr(document, "Paragraphs", [])):
                for field in self._iter_collection(getattr(paragraph.Range, "Fields", [])):
                    normalized_code = self._normalize_field_code(getattr(field.Code, "Text", ""))
                    if not normalized_code.startswith("REF "):
                        continue
                    result_text = self._clean_text(getattr(field.Result, "Text", ""))
                    if result_text:
                        results[normalized_code] = result_text
        finally:
            if document is not None:
                self._safe_close_document(document, False)
        return results

    def _apply_equation_format(self, document, equation_spec: dict[str, Any]) -> None:
        for paragraph in document.Paragraphs:
            omaths = getattr(paragraph.Range, "OMaths", None)
            omath_count = getattr(omaths, "Count", 0) if omaths is not None else 0
            if not self._is_display_equation_paragraph(self._clean_text(paragraph.Range.Text), omath_count):
                continue
            if equation_spec.get("alignment") == "center":
                paragraph.Alignment = WD_ALIGN_PARAGRAPH_CENTER
                try:
                    paragraph.Range.ParagraphFormat.Alignment = WD_ALIGN_PARAGRAPH_CENTER
                except Exception:
                    pass

    def _apply_headers_footers(self, document, header_footer_spec: dict[str, Any]) -> None:
        sections = list(document.Sections)
        if not sections:
            return

        try:
            document.PageSetup.OddAndEvenPagesHeaderFooter = True
        except Exception:
            pass

        page_cfg = header_footer_spec.get("page_number", {})
        page_position = page_cfg.get("position", "footer")
        thesis_header = self._thesis_header_text(document)
        runtime_spec = FormattingSpec(headers_footers=header_footer_spec)
        section_titles = [self._section_title(section) for section in sections]
        page_plans = self._build_page_number_plans(section_titles, runtime_spec)

        for section, plan in zip(sections, page_plans):
            section_title = self._section_title(section)
            compact_title = self._compact_text(section_title).rstrip("：:")
            odd_header_text = section_title or "正文"
            even_header_text = thesis_header
            odd_style_ref_name = ""
            even_style_ref_name = ""
            if compact_title in {"摘要", "Abstract"}:
                odd_header_text = ""
                even_header_text = ""
                odd_style_ref_name = "标题 1"
                even_style_ref_name = "标题 1"
            elif compact_title.startswith("参考文献"):
                odd_header_text = "参考文献"
            elif compact_title == "目录":
                odd_header_text = "目录"
                even_header_text = "目录"
            else:
                odd_header_text = ""
                odd_style_ref_name = "标题 1"

            self._configure_section_header_footer(
                section,
                page_position=page_position,
                odd_header_text=odd_header_text,
                even_header_text=even_header_text,
                odd_style_ref_name=odd_style_ref_name,
                even_style_ref_name=even_style_ref_name,
                number_style={
                    "upper-roman": WD_PAGE_NUMBER_STYLE_UPPERCASE_ROMAN,
                    "lower-roman": WD_PAGE_NUMBER_STYLE_LOWERCASE_ROMAN,
                    "arabic": WD_PAGE_NUMBER_STYLE_ARABIC,
                }.get(plan["number_style"], WD_PAGE_NUMBER_STYLE_ARABIC),
                number_enabled=plan.get("number_enabled", True),
                restart_numbering=plan["restart_numbering"],
                starting_number=plan["starting_number"],
            )

    def _configure_section_header_footer(
        self,
        section,
        *,
        page_position: str,
        odd_header_text: str = "",
        even_header_text: str = "",
        odd_style_ref_name: str = "",
        even_style_ref_name: str = "",
        odd_header_fallback: str = "",
        even_header_fallback: str = "",
        number_style: int = WD_PAGE_NUMBER_STYLE_ARABIC,
        number_enabled: bool = True,
        restart_numbering: bool = False,
        starting_number: int = 1,
    ) -> None:
        try:
            section.PageSetup.OddAndEvenPagesHeaderFooter = True
        except Exception:
            pass
        section.PageSetup.DifferentFirstPageHeaderFooter = False

        odd_header = section.Headers(WD_HEADER_FOOTER_PRIMARY)
        even_header = section.Headers(WD_HEADER_FOOTER_EVEN_PAGES)
        odd_footer = section.Footers(WD_HEADER_FOOTER_PRIMARY)
        even_footer = section.Footers(WD_HEADER_FOOTER_EVEN_PAGES)

        for container in (odd_header, even_header, odd_footer, even_footer):
            container.LinkToPrevious = False
            container.Range.Text = ""

        self._configure_header_range(
            odd_header.Range,
            header_text=odd_header_text,
            style_ref_name=odd_style_ref_name,
            fallback_text=odd_header_fallback,
        )
        self._configure_header_range(
            even_header.Range,
            header_text=even_header_text,
            style_ref_name=even_style_ref_name,
            fallback_text=even_header_fallback,
        )

        self._clear_page_numbers(odd_header)
        self._clear_page_numbers(even_header)
        self._clear_page_numbers(odd_footer)
        self._clear_page_numbers(even_footer)

        if not number_enabled:
            return

        odd_container = odd_header if page_position == "header" else odd_footer
        even_container = even_header if page_position == "header" else even_footer
        self._configure_page_numbers(
            odd_container,
            alignment="right",
            number_style=number_style,
            restart_numbering=restart_numbering,
            starting_number=starting_number,
        )
        self._configure_page_numbers(
            even_container,
            alignment="left",
            number_style=number_style,
            restart_numbering=restart_numbering,
            starting_number=starting_number,
        )

    def _refresh_toc(self, document, spec: FormattingSpec) -> None:
        toc_spec = spec.toc
        if not toc_spec.get("enabled", True):
            return
        self._rewrite_manual_toc(document, toc_spec, spec)

    def _rewrite_manual_toc(self, document, toc_spec: dict[str, Any], spec: FormattingSpec) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records)
        toc_record = markers.get("toc")
        abstract_record = markers.get("abstract")
        if toc_record is None or abstract_record is None:
            return

        break_index = None
        for index in range(abstract_record.index - 1, toc_record.index, -1):
            raw_text = getattr(document.Paragraphs.Item(index).Range, "Text", "")
            if "\x0c" in raw_text:
                break_index = index
                break
        if break_index is None:
            break_index = abstract_record.index

        for index in range(break_index - 1, toc_record.index, -1):
            document.Paragraphs.Item(index).Range.Delete()

        if break_index < abstract_record.index:
            break_paragraph = document.Paragraphs.Item(break_index)
            raw_text = getattr(break_paragraph.Range, "Text", "")
            if "\x0c" in raw_text and self._clean_text(raw_text):
                page_break_at = raw_text.index("\x0c")
                if page_break_at > 0:
                    visible_range = break_paragraph.Range.Duplicate
                    visible_range.SetRange(
                        break_paragraph.Range.Start,
                        break_paragraph.Range.Start + page_break_at,
                    )
                    visible_range.Delete()

        records = self._collect_paragraph_records(document)
        entries = self._collect_manual_toc_entries(records, levels=int(toc_spec.get("levels", 3) or 3))
        if not entries:
            return

        for entry in reversed(entries):
            anchor_paragraph = document.Paragraphs.Item(toc_record.index)
            anchor_paragraph.Range.InsertParagraphAfter()
            inserted = document.Paragraphs.Item(toc_record.index + 1)
            inserted.Range.Text = f"{entry['text']}\t{entry['page_text']}\r"
        self._format_manual_toc_paragraphs(document, toc_record.index + 1, toc_record.index + len(entries), spec)
        self._ensure_manual_toc_abstract_page_boundary(document, toc_record.index + len(entries))

    def _ensure_manual_toc_abstract_page_boundary(self, document, last_toc_index: int) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records)
        abstract_record = markers.get("abstract")
        toc_record = markers.get("toc")
        if abstract_record is None or toc_record is None or abstract_record.index <= toc_record.index:
            return

        actual_last_toc_index = abstract_record.index - 1
        if actual_last_toc_index < toc_record.index:
            actual_last_toc_index = toc_record.index
        abstract_paragraph = abstract_record.paragraph

        toc_section = self._paragraph_section_number(document.Paragraphs.Item(actual_last_toc_index))
        abstract_section = self._paragraph_section_number(abstract_paragraph)
        if toc_section == abstract_section:
            self._insert_section_break_before(abstract_paragraph, paragraph_index=abstract_record.index)

    def _collect_manual_toc_entries(
        self,
        records: list[ParagraphRecord],
        *,
        levels: int = 3,
    ) -> list[dict[str, Any]]:
        markers = self._find_structure_markers(records)
        abstract_start = markers.get("abstract").index if markers.get("abstract") else None
        body_start = markers.get("body_start").index if markers.get("body_start") else None
        entries: list[dict[str, Any]] = []

        for record in records:
            compact = record.compact_text.rstrip("：:")
            if compact == "目录":
                continue

            level = None
            if compact in {"摘要", "Abstract", "参考文献", "致谢"}:
                level = 1
            elif self._heading_chapter_number_from_text(record.text) is not None:
                level = 1
            elif record.heading_level is not None and record.heading_level <= levels:
                level = record.heading_level
            if level is None:
                continue

            try:
                adjusted_page = int(record.paragraph.Range.Information(WD_INFO_ADJUSTED_PAGE_NUMBER))
            except Exception:
                adjusted_page = max(len(entries) + 1, 1)
            if compact in {"摘要", "Abstract"}:
                page_text = self._to_roman(adjusted_page)
            elif abstract_start is not None and body_start is not None and abstract_start <= record.index < body_start:
                page_text = self._to_roman(adjusted_page)
            else:
                page_text = str(adjusted_page)
            entries.append({"text": record.text, "level": level, "page_text": page_text})
        return entries

    def _format_manual_toc_paragraphs(self, document, start_index: int, end_index: int, spec: FormattingSpec) -> None:
        section = document.Sections(1)
        right_tab = float(section.PageSetup.PageWidth - section.PageSetup.LeftMargin - section.PageSetup.RightMargin - 6)
        descriptor = self._manual_toc_descriptor(spec)
        indent_by_level = dict(spec.toc.get("indent_by_level_cm", {}))
        for index in range(start_index, min(end_index, int(document.Paragraphs.Count)) + 1):
            paragraph = document.Paragraphs.Item(index)
            text = self._clean_text(getattr(paragraph.Range, "Text", ""))
            if not text:
                continue
            self._apply_direct_paragraph_style(paragraph, descriptor)
            level = 1
            if re.match(r"^\d+\.\d+\.\d+", text):
                level = 3
            elif re.match(r"^\d+\.\d+", text):
                level = 2
            paragraph.LeftIndent = float(indent_by_level.get(level, 0.0)) * 28.3465
            paragraph.FirstLineIndent = 0
            try:
                paragraph.Range.ParagraphFormat.TabStops.ClearAll()
                paragraph.Range.ParagraphFormat.TabStops.Add(Position=right_tab, Alignment=2, Leader=1)
            except Exception:
                pass

    def _manual_toc_descriptor(self, spec: FormattingSpec) -> dict[str, Any]:
        base = dict(spec.body_styles.get("abstract", spec.body_styles.get("body", {})))
        base["alignment"] = "left"
        base["first_line_chars"] = 0.0
        base.setdefault("line_spacing", 20.0)
        return base

    @staticmethod
    def _manual_toc_level(text: str) -> int:
        normalized = re.sub(r"\s+", " ", text or "").strip()
        if re.match(r"^\d+\.\d+\.\d+", normalized):
            return 3
        if re.match(r"^\d+\.\d+", normalized):
            return 2
        return 1

    @staticmethod
    def _to_roman(value: int) -> str:
        value = max(int(value), 1)
        table = (
            (1000, "M"),
            (900, "CM"),
            (500, "D"),
            (400, "CD"),
            (100, "C"),
            (90, "XC"),
            (50, "L"),
            (40, "XL"),
            (10, "X"),
            (9, "IX"),
            (5, "V"),
            (4, "IV"),
            (1, "I"),
        )
        result = []
        for number, symbol in table:
            while value >= number:
                result.append(symbol)
                value -= number
        return "".join(result)

    def _apply_reference_section(
        self,
        document,
        reference_spec: dict[str, Any],
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        references_record = markers.get("references")
        if references_record is None:
            return

        in_references = False
        for paragraph in document.Paragraphs:
            text = self._clean_text(paragraph.Range.Text)
            if not text:
                continue
            compact = self._compact_text(text).rstrip("：:")
            if compact == "参考文献":
                in_references = True
                continue

            style_name = self._style_name(paragraph)
            if in_references and self._is_heading_style_name(style_name):
                break
            if in_references:
                self._apply_body_paragraph_style(document, paragraph, reference_spec)
                hanging_indent_cm = float(reference_spec.get("hanging_indent_cm", 0.74))
                paragraph.LeftIndent = hanging_indent_cm * 28.3465
                paragraph.FirstLineIndent = -hanging_indent_cm * 28.3465

    def _apply_reference_section(
        self,
        document,
        reference_spec: dict[str, Any],
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        references_record = markers.get("references")
        if references_record is None:
            return

        reference_start_index = max(int(references_record.index), 1)
        in_references = False
        for paragraph_index, paragraph in enumerate(document.Paragraphs, start=1):
            text = self._clean_text(paragraph.Range.Text)
            if not text:
                continue
            if paragraph_index < reference_start_index:
                continue

            compact = self._compact_text(text).rstrip("：:")
            style_name = self._style_name(paragraph)
            is_reference_heading = compact == "参考文献" or (
                paragraph_index == reference_start_index
                and (self._is_heading_style_name(style_name) or self._special_heading_level(text) == 1)
            )
            if is_reference_heading:
                in_references = True
                continue

            if not in_references:
                in_references = True
            if self._is_heading_style_name(style_name):
                break
            self._apply_reference_paragraph_style(document, paragraph, reference_spec)

    def _apply_reference_paragraph_style(self, document, paragraph, reference_spec: dict[str, Any]) -> None:
        self._clear_reference_list_format(paragraph)
        self._apply_body_paragraph_style(document, paragraph, reference_spec)
        hanging_indent = float(reference_spec.get("hanging_indent_cm", 0.74)) * 28.3465
        paragraph.LeftIndent = hanging_indent
        paragraph.FirstLineIndent = -hanging_indent
        try:
            paragraph.CharacterUnitFirstLineIndent = 0
        except Exception:
            pass
        paragraph_format = getattr(paragraph.Range, "ParagraphFormat", None)
        if paragraph_format is not None:
            try:
                paragraph_format.LeftIndent = hanging_indent
            except Exception:
                pass
            try:
                paragraph_format.FirstLineIndent = -hanging_indent
            except Exception:
                pass
            try:
                paragraph_format.CharacterUnitFirstLineIndent = 0
            except Exception:
                pass
            self._apply_paragraph_descriptor(paragraph_format, reference_spec)
        alignment = reference_spec.get("alignment")
        if alignment:
            paragraph.Alignment = self._map_alignment(alignment)
        final_paragraph_format = getattr(paragraph.Range, "ParagraphFormat", None)
        if final_paragraph_format is not None:
            try:
                final_paragraph_format.KeepTogether = -1
            except Exception:
                pass
            try:
                paragraph.KeepTogether = -1
            except Exception:
                pass
            try:
                final_paragraph_format.KeepWithNext = 0
            except Exception:
                pass
            try:
                paragraph.KeepWithNext = 0
            except Exception:
                pass
            try:
                final_paragraph_format.WidowControl = 0
            except Exception:
                pass

    @staticmethod
    def _clear_reference_list_format(paragraph) -> None:
        list_format = getattr(getattr(paragraph, "Range", None), "ListFormat", None)
        if list_format is None:
            return
        try:
            list_string = str(getattr(list_format, "ListString", "") or "").strip()
        except Exception:
            list_string = ""
        if not list_string:
            return
        try:
            list_format.RemoveNumbers()
        except Exception:
            pass

    def _normalize_reference_entry_number(self, paragraph, number: int) -> None:
        text = self._clean_text(getattr(paragraph.Range, "Text", "")).strip()
        if not text:
            return
        content = re.sub(r"^\[\d+\]\s*", "", text).strip()
        self._replace_paragraph_text(paragraph, f"[{number}] {content}")

    def _is_structural_heading_paragraph(self, text: str, style_name: str) -> bool:
        if not self._is_heading_style_name(style_name):
            return False
        return self._special_heading_level(text) == 1 or self._parse_heading_outline(text) is not None

    def _apply_reference_section(
        self,
        document,
        reference_spec: dict[str, Any],
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        references_record = markers.get("references")
        if references_record is None:
            return

        reference_start_index = max(int(references_record.index), 1)
        in_references = False
        reference_number = 0
        processed_references: list[Any] = []
        paragraphs = self._iter_collection(getattr(document, "Paragraphs", []))
        for paragraph_index, paragraph in enumerate(paragraphs, start=1):
            text = self._clean_text(paragraph.Range.Text)
            if not text:
                continue
            if paragraph_index < reference_start_index:
                continue

            compact = self._compact_text(text).rstrip("：:")
            style_name = self._style_name(paragraph)
            is_reference_heading = compact == "参考文献" or (
                paragraph_index == reference_start_index
                and self._is_structural_heading_paragraph(text, style_name)
            )
            if is_reference_heading:
                in_references = True
                continue

            if not in_references:
                in_references = True
            if self._is_structural_heading_paragraph(text, style_name):
                break
            reference_number += 1
            self._normalize_reference_entry_number(paragraph, reference_number)
            self._apply_reference_paragraph_style(document, paragraph, reference_spec)
            processed_references.append(paragraph)
        for paragraph in processed_references:
            self._clear_reference_list_format(paragraph)

    def _strip_reference_list_format(
        self,
        document,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        references_record = markers.get("references")
        if references_record is None:
            return

        reference_start_index = max(int(references_record.index), 1)
        in_references = False
        paragraphs = self._iter_collection(getattr(document, "Paragraphs", []))
        for paragraph_index, paragraph in enumerate(paragraphs, start=1):
            text = self._clean_text(getattr(paragraph.Range, "Text", ""))
            if not text:
                continue
            if paragraph_index < reference_start_index:
                continue

            style_name = self._style_name(paragraph)
            compact = self._compact_text(text).rstrip("：:")
            is_reference_heading = compact == "参考文献" or (
                paragraph_index == reference_start_index
                and self._is_structural_heading_paragraph(text, style_name)
            )
            if is_reference_heading:
                in_references = True
                continue
            if not in_references:
                in_references = True
            if self._is_structural_heading_paragraph(text, style_name):
                break
            self._clear_reference_list_format(paragraph)

    def _stabilize_reference_paragraph_styles(
        self,
        document,
        reference_spec: dict[str, Any],
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        for paragraph in self._reference_paragraphs(document, document_map=document_map):
            self._apply_reference_paragraph_style(document, paragraph, reference_spec)

    def _prevent_reference_page_splits(
        self,
        document,
        *,
        document_map: DocumentMap | None = None,
        max_passes: int = 3,
    ) -> None:
        for _ in range(max_passes):
            changed = False
            for paragraph in self._reference_paragraphs(document, document_map=document_map):
                span = self._reference_page_span(paragraph)
                if span is None:
                    continue
                start_page, end_page = span
                if start_page == end_page:
                    continue
                self._insert_page_break_before_paragraph(paragraph)
                changed = True
                break
            if not changed:
                return

    def _reference_paragraphs(
        self,
        document,
        *,
        document_map: DocumentMap | None = None,
    ) -> list[Any]:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        references_record = markers.get("references")
        if references_record is None:
            return []

        reference_start_index = max(int(references_record.index), 1)
        in_references = False
        targets: list[Any] = []
        paragraphs = self._iter_collection(getattr(document, "Paragraphs", []))
        for paragraph_index, paragraph in enumerate(paragraphs, start=1):
            text = self._clean_text(getattr(paragraph.Range, "Text", ""))
            if not text:
                continue
            if paragraph_index < reference_start_index:
                continue

            style_name = self._style_name(paragraph)
            compact = self._compact_text(text).rstrip("：:")
            is_reference_heading = compact == "参考文献" or (
                paragraph_index == reference_start_index
                and self._is_structural_heading_paragraph(text, style_name)
            )
            if is_reference_heading:
                in_references = True
                continue
            if not in_references:
                in_references = True
            if self._is_structural_heading_paragraph(text, style_name):
                break
            targets.append(paragraph)
        return targets

    @staticmethod
    def _reference_page_span(paragraph) -> tuple[int, int] | None:
        try:
            start_range = paragraph.Range.Duplicate
            start_range.Collapse(WD_COLLAPSE_START)
            end_range = paragraph.Range.Duplicate
            end_range.Collapse(WD_COLLAPSE_END)
            start_page = int(start_range.Information(WD_INFO_ADJUSTED_PAGE_NUMBER))
            end_page = int(end_range.Information(WD_INFO_ADJUSTED_PAGE_NUMBER))
        except Exception:
            return None
        if start_page <= 0 or end_page <= 0:
            return None
        return start_page, end_page

    @staticmethod
    def _insert_page_break_before_paragraph(paragraph) -> None:
        break_range = paragraph.Range.Duplicate
        break_range.Collapse(WD_COLLAPSE_START)
        break_range.InsertBreak(WD_PAGE_BREAK)

    def _collect_paragraph_records(self, document) -> list[ParagraphRecord]:
        records: list[ParagraphRecord] = []
        for index, paragraph in enumerate(document.Paragraphs, start=1):
            text = self._clean_text(paragraph.Range.Text)
            if not text:
                continue
            outline = self._parse_heading_outline(text)
            records.append(
                ParagraphRecord(
                    index=index,
                    paragraph=paragraph,
                    text=text,
                    compact_text=self._compact_text(text).rstrip("：:"),
                    style_name=self._style_name(paragraph),
                    heading_numbers=outline[0] if outline else [],
                    heading_title=outline[1] if outline else "",
                    heading_level=len(outline[0]) if outline else None,
                )
            )
        return records

    def _collect_guideline_findings(self, document, spec: FormattingSpec) -> list[str]:
        records = self._collect_paragraph_records(document)
        return self._collect_guideline_findings_from_records(records, spec)

    def _collect_guideline_findings_from_records(
        self,
        records: list[ParagraphRecord],
        spec: FormattingSpec,
    ) -> list[str]:
        findings: list[str] = []
        content_rules = spec.content_rules or {}
        markers = self._find_structure_markers_from_records(records)

        abstract_rule = content_rules.get("abstract_word_count", {})
        if abstract_rule.get("report_only") and markers.get("abstract") is not None:
            abstract_text = self._collect_section_body_text(records, markers["abstract"], markers)
            abstract_count = len("".join(ch for ch in abstract_text if not ch.isspace()))
            if abstract_count and (abstract_count < abstract_rule.get("min", 0) or abstract_count > abstract_rule.get("max", 10**9)):
                findings.append(f"中文摘要字数不在 500-800 字范围内，当前约 {abstract_count} 字。")

        conclusion_rule = content_rules.get("requires_conclusion_section", {})
        if conclusion_rule.get("report_only") and not self._has_conclusion_heading(records):
            findings.append("正文未识别到“结论及主要创新点”或同类结尾部分。")

        return findings

    @staticmethod
    def _collect_section_body_text(
        records: list[ParagraphRecord],
        section_start: ParagraphRecord,
        markers: dict[str, ParagraphRecord | None],
    ) -> str:
        stop_indexes = [
            marker.index
            for key, marker in markers.items()
            if marker is not None and marker.index > section_start.index and key != "title"
        ]
        stop_index = min(stop_indexes) if stop_indexes else len(records) + 1
        parts = [record.text for record in records if section_start.index < record.index < stop_index]
        return "\n".join(parts)

    @staticmethod
    def _has_conclusion_heading(records: list[ParagraphRecord]) -> bool:
        conclusion_tokens = ("结论", "结论与创新点", "结论及主要创新点", "结论与展望")
        for record in records:
            if any(token in record.text for token in conclusion_tokens):
                return True
        return False

    def _find_structure_markers(
        self,
        records: list[ParagraphRecord],
        document_map: DocumentMap | None = None,
    ) -> dict[str, ParagraphRecord | None]:
        auto_markers = self._find_structure_markers_from_records(records)
        if document_map is None:
            return auto_markers

        mapped_markers = self._find_structure_markers_from_document_map(records, document_map)
        for key, value in mapped_markers.items():
            if value is not None:
                auto_markers[key] = value
        return auto_markers

    def _find_structure_markers_from_records(self, records: list[ParagraphRecord]) -> dict[str, ParagraphRecord | None]:
        toc_record = next((item for item in records if item.compact_text == "目录"), None)
        abstract_record = next((item for item in records if item.compact_text == "摘要"), None)
        english_abstract_record = next((item for item in records if item.compact_text == "Abstract"), None)
        references_record = next(
            (
                item
                for item in records
                if item.compact_text == "参考文献"
                or (
                    item.compact_text.startswith("参考文献")
                    and self._special_heading_level(item.text) == 1
                )
            ),
            None,
        )

        title_record = None
        if abstract_record is not None:
            title_record = next((item for item in records if item.index < abstract_record.index), None)
        elif records:
            title_record = records[0]

        def is_body_start_candidate(record: ParagraphRecord) -> bool:
            if record.heading_level == 1:
                return True
            if self._heading_chapter_number_from_text(record.text) is not None:
                return True
            if self._special_heading_level(record.text) != 1:
                return False
            compact = record.compact_text.rstrip("：:")
            if compact in {"摘要", "Abstract", "目录", "参考文献", "致谢"}:
                return False
            return self._is_heading_style_name(record.style_name)

        abstract_boundary = english_abstract_record.index if english_abstract_record is not None else (
            abstract_record.index if abstract_record is not None else None
        )
        if abstract_boundary is not None:
            body_start = next((item for item in records if item.index > abstract_boundary and is_body_start_candidate(item)), None)
        else:
            body_start = next((item for item in records if is_body_start_candidate(item)), None)

        return {
            "title": title_record,
            "toc": toc_record,
            "abstract": abstract_record,
            "english_abstract": english_abstract_record,
            "body_start": body_start,
            "references": references_record,
        }

    def _find_structure_markers_from_document_map(
        self,
        records: list[ParagraphRecord],
        document_map: DocumentMap,
    ) -> dict[str, ParagraphRecord | None]:
        title_record = None
        toc_record = None
        abstract_record = None
        english_abstract_record = None
        body_record = None
        references_record = None

        for section in document_map.sections:
            label = self._compact_text(section.label)
            record = self._record_for_document_map_index(records, section.start_paragraph)
            if record is None:
                continue
            if title_record is None and label in {"封面", "中文题名页", "英文题名页"}:
                title_record = record
            elif toc_record is None and label == "目录":
                toc_record = record
            elif abstract_record is None and label == "中文摘要":
                abstract_record = record
            elif english_abstract_record is None and label == "英文摘要":
                english_abstract_record = record
            elif body_record is None and label == "论文正文":
                body_record = record
            elif references_record is None and label.startswith("参考文献"):
                references_record = record

        return {
            "title": title_record,
            "toc": toc_record,
            "abstract": abstract_record,
            "english_abstract": english_abstract_record,
            "body_start": body_record,
            "references": references_record,
        }

    @staticmethod
    def _record_for_document_map_index(
        records: list[ParagraphRecord],
        paragraph_index: int,
    ) -> ParagraphRecord | None:
        if not records:
            return None
        record_by_index = {record.index: record for record in records}
        # python-docx exposes paragraph indexes as 0-based, while Word COM is 1-based.
        return record_by_index.get(paragraph_index + 1) or record_by_index.get(paragraph_index)

    def _collect_citation_occurrences(self, text: str) -> list[dict[str, Any]]:
        occurrences: list[dict[str, Any]] = []
        for match in CITATION_PATTERN.finditer(text or ""):
            occurrences.append(
                {
                    "start": match.start(),
                    "end": match.end(),
                    "text": match.group(0),
                    "superscript": self._should_superscript_citation(text, match.start()),
                }
            )
        return occurrences

    @staticmethod
    def _should_superscript_citation(text: str, start: int) -> bool:
        prefix = (text or "")[:start].rstrip()
        return not bool(re.search(r"(?:文献|由文献|参见|见)$", prefix))

    def _apply_superscript_to_range(self, paragraph, start: int, end: int) -> None:
        try:
            citation_range = paragraph.Range.Duplicate
            citation_range.SetRange(paragraph.Range.Start + start, paragraph.Range.Start + end)
            citation_range.Font.Superscript = True
        except Exception:
            pass

    @staticmethod
    def _find_nearby_figure_caption(paragraphs: list[str], drawing_index: int) -> tuple[int, str] | None:
        for direction in (1, -1):
            non_empty_seen = 0
            cursor = drawing_index + direction
            while 0 <= cursor < len(paragraphs):
                text = (paragraphs[cursor] or "").strip()
                if not text:
                    cursor += direction
                    continue
                non_empty_seen += 1
                if FIGURE_CAPTION_PATTERN.match(text):
                    return cursor, text
                if non_empty_seen >= 2:
                    break
                cursor += direction
        return None

    @staticmethod
    def _nearby_context_texts(paragraphs: list[str], drawing_index: int) -> list[str]:
        texts: list[str] = []
        for cursor in range(max(0, drawing_index - 2), min(len(paragraphs), drawing_index + 4)):
            text = (paragraphs[cursor] or "").strip()
            if text:
                texts.append(text)
        return texts

    def _infer_missing_figure_caption(self, paragraphs: list[str], figure_number: int) -> str:
        combined = " ".join(paragraphs)
        if re.search(r"\bDBI\b", combined, flags=re.IGNORECASE):
            title = "DBI变化趋势图"
        elif "超声波脉冲回波系统" in combined:
            title = "超声波脉冲回波系统图"
        elif "Subcluster_1" in combined or "subcluster_1" in combined.lower():
            title = "Subcluster_1结果图"
        elif "相关性" in combined and "超声" in combined:
            title = "脂质与超声特征相关性图"
        elif "PLS" in combined.upper() or "回归" in combined:
            title = "PLS回归结果图"
        elif "热图" in combined:
            title = "结果热图"
        else:
            title = self._fallback_figure_title(paragraphs)
        return f"图{figure_number} {title}"

    @staticmethod
    def _fallback_figure_title(paragraphs: list[str]) -> str:
        for text in paragraphs:
            compact = re.sub(r"\s+", "", text)
            if not compact:
                continue
            if not re.search(r"[^\s/\x01]", compact):
                continue
            compact = re.sub(r"^如图\d*所示[，,:：]?", "", compact)
            compact = re.sub(r"^如图[（(]?[A-Za-z0-9一二三四五六七八九十]+[）)]?所示[，,:：]?", "", compact)
            compact = re.sub(r"[。；;，,].*$", "", compact)
            compact = re.sub(r"^(第[一二三四五六七八九十]+章|[0-9.]+)", "", compact)
            compact = compact[:18].strip("：:，,。；;（）() ")
            if compact:
                return f"{compact}图"
        return "结果图"

    @staticmethod
    def _extract_figure_number(text: str) -> int | None:
        match = re.match(r"^(?:图|Figure)\s*(\d+)", text or "", flags=re.IGNORECASE)
        if match is None:
            return None
        return int(match.group(1))

    def _normalize_figure_caption_text(self, text: str, figure_number: int) -> str:
        normalized = (text or "").strip()
        normalized = FIGURE_CAPTION_PATTERN.sub("", normalized, count=1)
        normalized = normalized.strip()
        return f"图{figure_number} {normalized}" if normalized else f"图{figure_number}"

    def _plan_figure_caption_sequence(
        self,
        captions: list[tuple[int, str]],
    ) -> list[dict[str, Any]]:
        plan: list[dict[str, Any]] = []
        for new_number, (paragraph_index, text) in enumerate(captions, start=1):
            old_number = self._extract_figure_number(text)
            plan.append(
                {
                    "index": paragraph_index,
                    "old_number": old_number,
                    "new_number": new_number,
                    "text": self._normalize_figure_caption_text(text, new_number),
                }
            )
        return plan

    def _renumber_figure_captions(self, document, spec: FormattingSpec) -> None:
        paragraphs = list(self._iter_collection(getattr(document, "Paragraphs", [])))
        records = self._collect_paragraph_records(document)
        texts = [self._clean_text(getattr(paragraph.Range, "Text", "")) for paragraph in paragraphs]
        counters: dict[int, int] = {}
        plans: list[dict[str, Any]] = []
        for paragraph_index, paragraph in enumerate(paragraphs, start=1):
            text = self._clean_text(paragraph.Range.Text)
            if not self._looks_like_figure_caption(text) or text.lower().startswith("figure "):
                continue
            chapter_number = self._chapter_number_before_paragraph(records, paragraph_index)
            counters[chapter_number] = counters.get(chapter_number, 0) + 1
            figure_label = f"{chapter_number}-{counters[chapter_number]}"
            body, continuation_indexes = self._figure_caption_body_with_continuations(texts, paragraph_index)
            context = self._nearby_context_texts(texts, paragraph_index - 1)
            chinese_body = self._normalized_chinese_figure_caption_body(body, context)
            english_body = self._english_figure_caption_body(chinese_body)
            plans.append(
                {
                    "index": paragraph_index,
                    "continuation_indexes": continuation_indexes,
                    "old_number": self._extract_figure_number(text),
                    "label": figure_label,
                    "chinese_text": f"图{figure_label} {chinese_body}".strip(),
                    "english_text": f"Figure {figure_label} {english_body}".strip(),
                }
            )

        for plan in reversed(plans):
            paragraph = document.Paragraphs.Item(plan["index"])
            self._replace_paragraph_text(paragraph, plan["chinese_text"])
            self._apply_range_style(paragraph.Range, spec.captions.get("figure", {}))
            self._center_paragraph(paragraph)
            for continuation_index in sorted(plan.get("continuation_indexes", []), reverse=True):
                if continuation_index <= int(document.Paragraphs.Count):
                    document.Paragraphs.Item(continuation_index).Range.Delete()
            self._ensure_english_figure_caption_after(
                document,
                plan["index"],
                plan["english_text"],
                spec.captions.get("figure", {}),
            )
        self._rewrite_body_figure_references(
            document,
            [(int(plan["old_number"]), str(plan["label"])) for plan in plans if plan.get("old_number")],
        )

    def _insert_caption_after_paragraph(
        self,
        document,
        paragraph_index: int,
        caption_text: str,
        descriptor: dict[str, Any],
    ) -> None:
        paragraph = document.Paragraphs.Item(paragraph_index)
        paragraph.Range.InsertParagraphAfter()
        inserted = document.Paragraphs.Item(paragraph_index + 1)
        self._replace_paragraph_text(inserted, caption_text)
        self._apply_range_style(inserted.Range, descriptor)
        self._center_paragraph(inserted)

    def _ensure_english_figure_caption_after(
        self,
        document,
        paragraph_index: int,
        caption_text: str,
        descriptor: dict[str, Any],
    ) -> None:
        english_descriptor = dict(descriptor)
        english_descriptor["font_name"] = "Times New Roman"
        english_descriptor["font_name_ascii"] = "Times New Roman"
        english_descriptor["font_name_far_east"] = "Times New Roman"

        target = None
        next_index = paragraph_index + 1
        if next_index <= int(document.Paragraphs.Count):
            next_paragraph = document.Paragraphs.Item(next_index)
            next_text = self._clean_text(next_paragraph.Range.Text)
            if next_text.lower().startswith("figure "):
                target = next_paragraph

        if target is None:
            paragraph = document.Paragraphs.Item(paragraph_index)
            paragraph.Range.InsertParagraphAfter()
            target = document.Paragraphs.Item(paragraph_index + 1)

        self._replace_paragraph_text(target, caption_text)
        self._apply_range_style(target.Range, english_descriptor)
        self._center_paragraph(target)

    def _trim_blank_paragraphs_between(self, document, start_index: int, end_index: int) -> int:
        removed = 0
        for cursor in range(end_index - 1, start_index, -1):
            paragraph = document.Paragraphs.Item(cursor)
            if not self._is_blank_break_text(getattr(paragraph.Range, "Text", "")):
                continue
            paragraph.Range.Delete()
            removed += 1
        return removed

    def _update_nearby_figure_references(
        self,
        document,
        center_index: int,
        old_number: int,
        new_number: int,
    ) -> None:
        pattern = re.compile(rf"图\s*{old_number}(?!\d)")
        for cursor in range(max(1, center_index - 6), min(document.Paragraphs.Count, center_index + 6) + 1):
            paragraph = document.Paragraphs.Item(cursor)
            text = self._clean_text(getattr(paragraph.Range, "Text", ""))
            if not text or self._looks_like_figure_caption(text):
                continue
            updated = pattern.sub(f"图{new_number}", text)
            if updated != text:
                self._replace_paragraph_text(paragraph, updated)

    @staticmethod
    def _figure_caption_body(text: str) -> str:
        return FIGURE_CAPTION_PATTERN.sub("", text or "", count=1).strip()

    def _figure_caption_body_with_continuations(self, texts: list[str], paragraph_index: int) -> tuple[str, list[int]]:
        body = self._figure_caption_body(texts[paragraph_index - 1])
        continuation_indexes: list[int] = []
        cursor = paragraph_index
        while cursor < len(texts):
            candidate = (texts[cursor] or "").strip()
            if not candidate:
                cursor += 1
                continue
            if self._looks_like_caption(candidate):
                break
            if not self._looks_like_caption_continuation(candidate):
                break
            body = f"{body};{candidate.lstrip('；;')}".strip()
            continuation_indexes.append(cursor + 1)
            cursor += 1
        return body, continuation_indexes

    @staticmethod
    def _looks_like_caption_continuation(text: str) -> bool:
        stripped = (text or "").strip()
        if not stripped:
            return False
        return stripped.startswith("（") or stripped.startswith("(")

    @staticmethod
    def _normalized_chinese_figure_caption_body(body: str, context_texts: list[str]) -> str:
        normalized = (body or "").strip()
        if normalized == "DBI变化趋势图":
            joined = " ".join(context_texts)
            if "Pearson" in joined or "相关性分析" in joined or "声速" in joined:
                return "DBI与超声参数相关性图"
        return normalized

    @staticmethod
    def _english_figure_caption_body(body: str) -> str:
        normalized = (body or "").strip().replace("；", ";").replace("（", "(").replace("）", ")")
        exact_map = {
            "超声波脉冲回波系统的图像": "Image of the ultrasonic pulse-echo system",
            "(A)菜籽油脂质分类统计;(B)脂质分类含量分布统计": "(A) Lipid class composition of rapeseed oil; (B) Distribution of lipid class abundance",
            "(A)菜籽油PCA得分图;(B)菜籽油代谢物聚类热图": "(A) PCA score plot of rapeseed oil samples; (B) Clustering heatmap of rapeseed oil metabolites",
            "DBI变化趋势图": "Trend of DBI during heating",
            "DBI与超声参数相关性图": "Correlation between DBI and ultrasonic parameters",
            "(A)超声速度;(B)第一回波最大幅值;(C)超声衰减": "(A) Ultrasonic velocity; (B) Maximum amplitude of the first echo; (C) Ultrasonic attenuation",
            "(A)超声速度;(B)第一回波最大幅值;(C)超声衰减;(D)FFT25;(E)FFT50;(F)FFT75": "(A) Ultrasonic velocity; (B) Maximum amplitude of the first echo; (C) Ultrasonic attenuation; (D) FFT25; (E) FFT50; (F) FFT75",
            "Subcluster_1结果图": "Results for Subcluster_1",
            "菜籽油脂质组学与超声特征值相关性网络图": "Correlation network between rapeseed oil lipidomics and ultrasonic features",
            "菜籽油脂质亚类含量与超声特征值相关性热图": "Correlation heatmap between lipid subclass abundance and ultrasonic features of rapeseed oil",
        }
        if normalized in exact_map:
            return exact_map[normalized]

        vip_match = re.match(
            r"^\(A\)菜籽油(\d+-\d+h)代谢物VIP分析图;\(B\)菜籽油\1差异脂质链不饱和度气泡图$",
            normalized,
        )
        if vip_match:
            window = vip_match.group(1)
            return (
                f"(A) VIP analysis of differential metabolites in rapeseed oil at {window}; "
                f"(B) Bubble plot of unsaturation levels of differential lipid chains at {window}"
            )

        return normalized

    def _rewrite_body_figure_references(self, document, updates: list[tuple[int, str]]) -> None:
        mapping = {old_number: new_label for old_number, new_label in updates}
        if not mapping:
            return
        for paragraph in self._iter_collection(getattr(document, "Paragraphs", [])):
            text = self._clean_text(getattr(paragraph.Range, "Text", ""))
            if not text or self._looks_like_caption(text):
                continue
            updated = text
            for old_number, new_label in sorted(mapping.items(), reverse=True):
                updated = re.sub(
                    rf"图\s*{old_number}(?![\d-])",
                    f"图{new_label}",
                    updated,
                )
            if updated != text:
                self._replace_paragraph_text(paragraph, updated)

    @staticmethod
    def _center_paragraph(paragraph) -> None:
        paragraph.Alignment = WD_ALIGN_PARAGRAPH_CENTER
        paragraph.Range.ParagraphFormat.Alignment = WD_ALIGN_PARAGRAPH_CENTER

    @staticmethod
    def _paragraph_has_drawing(paragraph) -> bool:
        try:
            if getattr(paragraph.Range, "InlineShapes", None) and paragraph.Range.InlineShapes.Count:
                return True
        except Exception:
            pass
        try:
            if getattr(paragraph.Range, "ShapeRange", None) and paragraph.Range.ShapeRange.Count:
                return True
        except Exception:
            pass
        return False

    def _section_break_targets(
        self,
        records: list[ParagraphRecord],
        markers: dict[str, ParagraphRecord | None],
    ) -> list[ParagraphRecord]:
        toc = markers.get("toc")
        abstract = markers.get("abstract")
        body_start = markers.get("body_start")
        targets: dict[int, ParagraphRecord] = {}

        if toc is not None:
            targets[toc.index] = toc
        if abstract is not None:
            targets[abstract.index] = abstract
        if body_start is not None:
            targets[body_start.index] = body_start

        return [targets[index] for index in sorted(targets)]

    def _insert_required_section_breaks(self, targets: list[ParagraphRecord]) -> None:
        for target in sorted(targets, key=lambda item: item.index, reverse=True):
            self._insert_section_break_before(target.paragraph, paragraph_index=target.index)

    def _trim_breaks_before_targets(self, document, targets: list[ParagraphRecord]) -> None:
        for target in sorted(targets, key=lambda item: item.index, reverse=True):
            self._remove_break_paragraphs_before_index(document, target.index)

    def _strip_leading_page_breaks_from_structural_paragraphs(
        self,
        document,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        for key in ("abstract", "english_abstract", "body_start", "references"):
            record = markers.get(key)
            if record is None:
                continue
            raw_text = str(getattr(record.paragraph.Range, "Text", "") or "")
            while raw_text.startswith("\x0c"):
                leading_break = record.paragraph.Range.Duplicate
                leading_break.SetRange(record.paragraph.Range.Start, record.paragraph.Range.Start + 1)
                leading_break.Delete()
                raw_text = str(getattr(record.paragraph.Range, "Text", "") or "")

    def _rebuild_required_section_breaks(
        self,
        document,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        targets = self._section_break_targets(records, markers)
        self._trim_breaks_before_targets(document, targets)

        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        targets = self._section_break_targets(records, markers)
        self._insert_required_section_breaks(targets)

    def _ensure_front_matter_section_boundaries(
        self,
        document,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        self._repair_front_matter_section_boundaries(document, document_map=document_map)

    def _repair_front_matter_section_boundaries(
        self,
        document,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        toc = markers.get("toc")
        abstract = markers.get("abstract")
        english_abstract = markers.get("english_abstract")

        if toc is not None and abstract is not None:
            toc_section = self._paragraph_section_number(toc.paragraph)
            abstract_section = self._paragraph_section_number(abstract.paragraph)
            if toc_section == abstract_section:
                self._insert_section_break_before(abstract.paragraph, paragraph_index=abstract.index)
                records = self._collect_paragraph_records(document)
                markers = self._find_structure_markers(records, document_map=document_map)
                abstract = markers.get("abstract")
                english_abstract = markers.get("english_abstract")

        if abstract is not None and english_abstract is not None:
            abstract_section = self._paragraph_section_number(abstract.paragraph)
            english_section = self._paragraph_section_number(english_abstract.paragraph)
            if english_section <= abstract_section:
                self._insert_section_break_before(english_abstract.paragraph, paragraph_index=english_abstract.index)

    def _remove_break_paragraphs_before_index(self, document, index: int) -> None:
        current_index = index
        while current_index > 1:
            previous = document.Paragraphs.Item(current_index - 1)
            if not self._is_blank_break_text(previous.Range.Text):
                break
            previous.Range.Delete()
            current_index -= 1

    def _insert_section_break_before(self, paragraph, *, paragraph_index: int | None = None) -> None:
        section_number = paragraph.Range.Information(WD_INFO_SECTION_NUMBER)
        section_start = paragraph.Range.Document.Sections(section_number).Range.Start
        if paragraph.Range.Start == section_start:
            return
        break_range = None
        if paragraph_index is not None and paragraph_index > 1:
            for candidate_index in range(paragraph_index - 1, 0, -1):
                candidate = paragraph.Range.Document.Paragraphs.Item(candidate_index)
                if self._is_blank_break_text(candidate.Range.Text):
                    continue
                break_range = candidate.Range.Duplicate
                insert_at = max(int(candidate.Range.End) - 1, int(candidate.Range.Start))
                break_range.SetRange(insert_at, insert_at)
                break
        if break_range is None:
            break_range = paragraph.Range.Duplicate
            break_range.Collapse(WD_COLLAPSE_START)
        break_range.InsertBreak(WD_SECTION_BREAK_NEXT_PAGE)

    @staticmethod
    def _paragraph_section_number(paragraph) -> int:
        try:
            return int(paragraph.Range.Information(WD_INFO_SECTION_NUMBER))
        except Exception:
            return -1

    def _apply_title_paragraph(self, paragraph) -> None:
        paragraph.Alignment = WD_ALIGN_PARAGRAPH_CENTER
        paragraph.Range.ParagraphFormat.Alignment = WD_ALIGN_PARAGRAPH_CENTER
        paragraph.Range.ParagraphFormat.FirstLineIndent = 0
        try:
            paragraph.Range.ParagraphFormat.CharacterUnitFirstLineIndent = 0
        except Exception:
            pass

    def _apply_heading_paragraph_style(self, document, paragraph, level: int, spec: FormattingSpec) -> None:
        level = min(max(level, 1), 3)
        aliases = {
            1: ("Heading 1", "标题 1"),
            2: ("Heading 2", "标题 2"),
            3: ("Heading 3", "标题 3"),
        }[level]
        style = self._resolve_style(document, aliases)
        if style is not None:
            try:
                paragraph.Range.Style = style
            except Exception:
                pass
        descriptor = spec.title_styles.get(f"heading_{level}", {})
        self._apply_direct_paragraph_style(paragraph, descriptor)
        paragraph.Range.Font.Color = 0

    def _apply_non_outline_heading_style(self, document, paragraph, descriptor: dict[str, Any]) -> None:
        normal_style = self._resolve_style(document, ("Normal", "正文", "Body Text", "First Paragraph"))
        if normal_style is not None:
            try:
                paragraph.Range.Style = normal_style
            except Exception:
                pass
        self._apply_direct_paragraph_style(paragraph, descriptor)
        paragraph.Range.Font.Color = 0

    def _apply_body_paragraph_style(self, document, paragraph, descriptor: dict[str, Any]) -> None:
        normal_style = self._resolve_style(document, ("Normal", "正文", "Body Text", "First Paragraph"))
        if normal_style is not None:
            try:
                paragraph.Range.Style = normal_style
            except Exception:
                pass
        self._apply_direct_paragraph_style(paragraph, descriptor)

    def _abstract_keyword_descriptor(self, spec: FormattingSpec, *, english: bool) -> dict[str, Any]:
        base = dict(spec.body_styles.get("english_abstract" if english else "abstract", {}))
        base["alignment"] = "left"
        base["first_line_chars"] = 0.0
        base.setdefault("line_spacing", 20.0)
        if english:
            base.setdefault("font_name_ascii", "Times New Roman")
            base.setdefault("font_name_far_east", "Times New Roman")
        return base

    def _reapply_body_paragraph_styles(
        self,
        document,
        spec: FormattingSpec,
        *,
        document_map: DocumentMap | None = None,
    ) -> None:
        records = self._collect_paragraph_records(document)
        markers = self._find_structure_markers(records, document_map=document_map)
        abstract_start = markers.get("abstract").index if markers.get("abstract") else None
        english_abstract_start = markers.get("english_abstract").index if markers.get("english_abstract") else None
        body_start = markers.get("body_start").index if markers.get("body_start") else None
        references_start = markers.get("references").index if markers.get("references") else None

        for record in records:
            if self._looks_like_caption(record.text):
                continue
            if self._paragraph_has_drawing(record.paragraph):
                continue
            if record.heading_level is not None or self._special_heading_level(record.text) is not None:
                continue
            if abstract_start and english_abstract_start and abstract_start < record.index < english_abstract_start:
                descriptor = (
                    self._abstract_keyword_descriptor(spec, english=False)
                    if self._is_keyword_paragraph(record.text)
                    else spec.body_styles.get("abstract", {})
                )
                self._apply_body_paragraph_style(document, record.paragraph, descriptor)
                continue
            if english_abstract_start and body_start and english_abstract_start < record.index < body_start:
                descriptor = (
                    self._abstract_keyword_descriptor(spec, english=True)
                    if self._is_keyword_paragraph(record.text)
                    else spec.body_styles.get("english_abstract", {})
                )
                self._apply_body_paragraph_style(document, record.paragraph, descriptor)
                continue
            if abstract_start and body_start and not english_abstract_start and abstract_start < record.index < body_start:
                descriptor = (
                    self._abstract_keyword_descriptor(spec, english=False)
                    if self._is_keyword_paragraph(record.text)
                    else spec.body_styles.get("abstract", {})
                )
                self._apply_body_paragraph_style(document, record.paragraph, descriptor)
                continue
            if body_start and record.index > body_start and (references_start is None or record.index < references_start):
                self._apply_body_paragraph_style(document, record.paragraph, spec.body_styles.get("body", {}))

    def _apply_direct_paragraph_style(self, paragraph, descriptor: dict[str, Any]) -> None:
        self._apply_range_style(paragraph.Range, descriptor)
        alignment = descriptor.get("alignment")
        if alignment:
            paragraph.Alignment = self._map_alignment(alignment)

    def _replace_paragraph_text(self, paragraph, text: str) -> None:
        if self._clean_text(paragraph.Range.Text) == text:
            return
        paragraph.Range.Text = f"{text}\r"

    @staticmethod
    def _parse_heading_outline(text: str) -> tuple[list[str], str] | None:
        normalized = re.sub(r"\s+", " ", text).strip()
        match = re.match(r"^(\d+(?:\.\d+)*)(?:[.．、])?\s*(.+)$", normalized)
        if not match:
            return None
        numbers = match.group(1).split(".")
        if len(numbers) > 3 or not all(item.isdigit() for item in numbers):
            return None
        title = match.group(2).strip()
        if not title:
            return None
        return numbers, title

    def _normalized_heading_text(self, record: ParagraphRecord, heading_numbers: list[str] | None = None) -> str:
        if record.heading_level is None:
            return record.text
        numbers = heading_numbers or record.heading_numbers
        if record.heading_level == 1:
            return f"{self._to_chinese_chapter_number(int(numbers[0]))} {record.heading_title}"
        return f"{'.'.join(numbers)} {record.heading_title}"

    def _plan_body_heading_numbers(
        self,
        records: list[ParagraphRecord],
        *,
        body_start_index: int | None,
        references_start: int | None,
    ) -> dict[int, list[str]]:
        if body_start_index is None:
            return {}

        planned: dict[int, list[str]] = {}
        current_chapter: int | None = None
        second_level = 0
        third_level = 0

        for record in records:
            if record.index < body_start_index:
                continue
            if references_start is not None and record.index >= references_start:
                break

            chapter_number = self._heading_chapter_number_from_text(record.text)
            if chapter_number is not None:
                current_chapter = chapter_number
                second_level = 0
                third_level = 0
                continue

            if record.heading_level is None:
                continue

            if record.heading_numbers:
                prefix_chapter = int(record.heading_numbers[0])
                if current_chapter is None or prefix_chapter != current_chapter:
                    current_chapter = prefix_chapter
                    second_level = 0
                    third_level = 0

            if record.heading_level == 1 and record.heading_numbers:
                current_chapter = int(record.heading_numbers[0])
                second_level = 0
                third_level = 0
                planned[record.index] = [str(current_chapter)]
                continue

            if current_chapter is None:
                if record.heading_numbers:
                    current_chapter = int(record.heading_numbers[0])
                else:
                    current_chapter = 1

            if record.heading_level == 2:
                second_level += 1
                third_level = 0
                planned[record.index] = [str(current_chapter), str(second_level)]
                continue

            if record.heading_level == 3:
                if second_level == 0:
                    second_level = 1
                third_level += 1
                planned[record.index] = [str(current_chapter), str(second_level), str(third_level)]

        return planned

    def _build_page_number_plans(self, section_titles: list[str], spec: FormattingSpec) -> list[dict[str, Any]]:
        toc_started = False
        abstract_started = False
        body_started = False
        plans: list[dict[str, Any]] = []

        for section_title in section_titles:
            regime_kind = self._section_regime_kind(section_title)
            if regime_kind == "front":
                plans.append(
                    {
                        "number_style": "arabic",
                        "number_enabled": False,
                        "restart_numbering": False,
                        "starting_number": 1,
                    }
                )
                continue

            if regime_kind == "toc":
                regime = spec.page_regimes.get("toc", {})
                plans.append(
                    {
                        "number_style": regime.get("number_format", "lower-roman"),
                        "number_enabled": True,
                        "restart_numbering": not toc_started,
                        "starting_number": 1,
                    }
                )
                toc_started = True
                continue

            if regime_kind == "abstract":
                regime = spec.page_regimes.get("abstract", {})
                plans.append(
                    {
                        "number_style": regime.get("number_format", "upper-roman"),
                        "number_enabled": True,
                        "restart_numbering": not abstract_started,
                        "starting_number": 1,
                    }
                )
                abstract_started = True
                continue

            regime = spec.page_regimes.get("body", {})
            plans.append(
                {
                    "number_style": regime.get("number_format", "arabic"),
                    "number_enabled": True,
                    "restart_numbering": not body_started,
                    "starting_number": 1,
                }
            )
            body_started = True

        return plans

    def _section_regime_kind(self, section_title: str) -> str:
        compact_title = self._compact_text(section_title).rstrip("：:")
        if not compact_title:
            return "front"
        if compact_title == "目录":
            return "toc"
        if compact_title in {"摘要", "Abstract"}:
            return "abstract"
        if compact_title.startswith("参考文献") or compact_title in {"致谢", "作者简历"} or compact_title.startswith("附录"):
            return "body"
        outline = self._parse_heading_outline(section_title)
        if outline and len(outline[0]) == 1:
            return "body"
        if self._heading_chapter_number_from_text(section_title) is not None:
            return "body"
        return "front"

    def _blind_review_plan(self, spec: FormattingSpec) -> dict[str, Any]:
        rules = dict(spec.blind_review_rules)
        rules["enabled"] = spec.output_variant == "blind-review"
        return rules

    def _blind_review_actions_from_scan(
        self,
        scan: DocumentScanResult,
        plan: dict[str, Any],
    ) -> tuple[list[str], list[str]]:
        if not plan.get("enabled"):
            return [], []

        actions = ["匿名化封面和题名页身份字段", "清空文档内置和自定义属性"]
        review_items: list[str] = []
        if plan.get("remove_comments") and scan.comments_count:
            actions.append("清理文档批注")
        if plan.get("remove_revisions") and scan.revisions_count:
            actions.append("接受或移除修订痕迹")
        if scan.fields_count:
            review_items.append("盲审版中仍存在域对象，请人工确认目录、交叉引用和页码是否暴露身份信息。")
        return actions, review_items

    def _apply_blind_review(
        self,
        document,
        spec: FormattingSpec,
        *,
        scan: DocumentScanResult | None = None,
        document_map: DocumentMap | None = None,
    ) -> tuple[list[str], list[str]]:
        plan = self._blind_review_plan(spec)
        if not plan.get("enabled"):
            return [], []

        runtime_scan = scan or DocumentScanResult(source_path="", format="docx")
        actions: list[str] = []
        review_items: list[str] = []

        redacted_count = self._redact_front_matter_identity_fields(document, plan, document_map=document_map)
        if redacted_count:
            actions.append(f"匿名化封面和题名页身份字段（{redacted_count}处）")
        else:
            actions.append("匿名化封面和题名页身份字段")
            review_items.append("未在前置页中识别到可自动匿名的身份字段，请人工复核封面和题名页。")

        if plan.get("clear_document_properties") and self._clear_document_properties(document):
            actions.append("清空文档内置和自定义属性")
        elif plan.get("clear_document_properties"):
            actions.append("清空文档内置和自定义属性")

        removed_comments = 0
        if plan.get("remove_comments"):
            removed_comments = self._remove_document_comments(document)
            if removed_comments or runtime_scan.comments_count:
                actions.append("清理文档批注")

        removed_revisions = 0
        if plan.get("remove_revisions"):
            removed_revisions = self._remove_document_revisions(document)
            if removed_revisions or runtime_scan.revisions_count:
                actions.append("接受全部修订并关闭修订跟踪")

        _, scan_review_items = self._blind_review_actions_from_scan(runtime_scan, plan)
        review_items.extend(scan_review_items)
        return actions, review_items

    def _redact_front_matter_identity_fields(
        self,
        document,
        plan: dict[str, Any],
        *,
        document_map: DocumentMap | None = None,
    ) -> int:
        redacted = 0
        fields = list(plan.get("cover_fields", [])) + list(plan.get("title_page_fields", []))
        for paragraph in self._blind_review_target_paragraphs(document, document_map=document_map):
            original = self._clean_text(getattr(paragraph.Range, "Text", ""))
            updated, changed = self._redact_identity_text(original, fields)
            if not changed:
                continue
            self._replace_range_text(paragraph.Range, updated)
            redacted += 1
        return redacted

    def _blind_review_target_paragraphs(self, document, *, document_map: DocumentMap | None = None) -> list[Any]:
        if document_map is not None:
            target_sections = {"封面", "中文题名页", "英文题名页"}
            paragraphs: list[Any] = []
            for section in document_map.sections:
                if self._compact_text(section.label) not in target_sections:
                    continue
                paragraphs.extend(
                    self._paragraphs_for_range(document, section.start_paragraph, section.end_paragraph)
                )
            if paragraphs:
                return paragraphs

        paragraphs = []
        for paragraph in self._iter_collection(getattr(document, "Paragraphs", [])):
            text = self._clean_text(getattr(paragraph.Range, "Text", ""))
            if not text:
                continue
            compact = self._compact_text(text).rstrip("：:")
            if compact in {"摘要", "Abstract", "目录"}:
                break
            if self._special_heading_level(text) == 1 and compact not in {"封面", "中文题名页", "英文题名页"}:
                break
            paragraphs.append(paragraph)
        return paragraphs

    def _paragraphs_for_range(self, document, start_paragraph: int, end_paragraph: int) -> list[Any]:
        collection = list(self._iter_collection(getattr(document, "Paragraphs", [])))
        if not collection:
            return []
        start = max(start_paragraph, 0)
        end = max(end_paragraph, start)
        if start < len(collection):
            return collection[start : min(end + 1, len(collection))]
        start = max(start - 1, 0)
        end = max(end - 1, start)
        return collection[start : min(end + 1, len(collection))]

    def _redact_identity_text(self, text: str, fields: list[str]) -> tuple[str, bool]:
        aliases = self._blind_review_field_aliases(fields)
        for alias in aliases:
            colon_pattern = re.compile(rf"^(\s*{re.escape(alias)}\s*[:：]\s*)(.+?)\s*$", flags=re.IGNORECASE)
            colon_match = colon_pattern.match(text)
            if colon_match:
                return f"{colon_match.group(1)}已匿名", True

            spaced_pattern = re.compile(rf"^(\s*{re.escape(alias)}\s+)(.+?)\s*$", flags=re.IGNORECASE)
            spaced_match = spaced_pattern.match(text)
            if spaced_match:
                return f"{spaced_match.group(1)}已匿名", True
        return text, False

    @staticmethod
    def _blind_review_field_aliases(fields: list[str]) -> list[str]:
        aliases = {
            "姓名": ["姓名", "作者", "作者姓名", "研究生姓名", "Name", "Student Name"],
            "学号": ["学号", "Student ID", "Student Number", "ID No."],
            "指导教师": ["指导教师", "导师", "Supervisor", "Adviser"],
            "校外导师": ["校外导师", "External Supervisor", "Co-supervisor"],
            "院所名称": ["院所名称", "学院", "School", "College"],
            "培养单位": ["培养单位", "单位", "Institution", "Affiliation"],
        }
        ordered: list[str] = []
        seen: set[str] = set()
        for field in fields:
            for alias in aliases.get(field, [field]):
                normalized = alias.strip()
                if not normalized or normalized in seen:
                    continue
                ordered.append(normalized)
                seen.add(normalized)
        return ordered

    def _clear_document_properties(self, document) -> int:
        cleared = 0
        built_in_names = [
            "Author",
            "Last Author",
            "Manager",
            "Company",
            "Category",
            "Keywords",
            "Comments",
            "Subject",
            "Title",
        ]
        for name in built_in_names:
            try:
                prop = document.BuiltInDocumentProperties(name)
            except Exception:
                continue
            value = getattr(prop, "Value", "")
            if value not in {"", None}:
                prop.Value = ""
                cleared += 1

        for prop in self._iter_collection(getattr(document, "CustomDocumentProperties", [])):
            value = getattr(prop, "Value", "")
            if value not in {"", None}:
                prop.Value = ""
                cleared += 1
        return cleared

    def _remove_document_comments(self, document) -> int:
        comments = list(self._iter_collection(getattr(document, "Comments", [])))
        removed = 0
        for comment in reversed(comments):
            try:
                comment.Delete()
                removed += 1
            except Exception:
                continue
        return removed

    def _remove_document_revisions(self, document) -> int:
        revisions = list(self._iter_collection(getattr(document, "Revisions", [])))
        if not revisions:
            try:
                document.TrackRevisions = False
            except Exception:
                pass
            return 0

        try:
            document.AcceptAllRevisions()
        except Exception:
            for revision in reversed(revisions):
                try:
                    revision.Accept()
                except Exception:
                    continue

        try:
            document.TrackRevisions = False
        except Exception:
            pass
        return len(revisions)

    @staticmethod
    def _iter_collection(collection) -> list[Any]:
        if collection is None:
            return []
        try:
            return list(collection)
        except TypeError:
            items: list[Any] = []
            count = int(getattr(collection, "Count", 0) or 0)
            for index in range(1, count + 1):
                try:
                    items.append(collection.Item(index))
                except Exception:
                    try:
                        items.append(collection(index))
                    except Exception:
                        continue
            return items

    @staticmethod
    def _replace_range_text(range_obj, text: str) -> None:
        suffix = "\r" if str(getattr(range_obj, "Text", "")).endswith("\r") else ""
        range_obj.Text = f"{text}{suffix}"

    @staticmethod
    def _to_chinese_chapter_number(number: int) -> str:
        digits = "零一二三四五六七八九"
        if number <= 10:
            return f"第{digits[number]}章" if number < 10 else "第十章"
        if number < 20:
            return f"第十{digits[number % 10]}章"
        tens, ones = divmod(number, 10)
        if ones == 0:
            return f"第{digits[tens]}十章"
        return f"第{digits[tens]}十{digits[ones]}章"

    def _next_body_chapter_number(self, records: list[ParagraphRecord], stop_index: int | None = None) -> int:
        highest = 0
        for record in records:
            if stop_index is not None and record.index >= stop_index:
                break
            chapter_number = self._heading_chapter_number(record)
            if chapter_number is not None:
                highest = max(highest, chapter_number)
        return highest + 1 if highest else 1

    def _chapter_number_before_paragraph(self, records: list[ParagraphRecord], paragraph_index: int) -> int:
        current = 1
        for record in records:
            if record.index >= paragraph_index:
                break
            chapter_number = self._heading_chapter_number(record)
            if chapter_number is not None:
                current = chapter_number
        return current

    def _heading_chapter_number(self, record: ParagraphRecord) -> int | None:
        if record.heading_level == 1 and record.heading_numbers:
            try:
                return int(record.heading_numbers[0])
            except Exception:
                return None
        return self._heading_chapter_number_from_text(record.text)

    @staticmethod
    def _heading_chapter_number_from_text(text: str) -> int | None:
        match = re.match(r"^第([零一二三四五六七八九十百]+)章", text or "")
        if match is None:
            return None
        return WordCOMService._chinese_number_to_int(match.group(1))

    @staticmethod
    def _chinese_number_to_int(value: str) -> int | None:
        digits = {"零": 0, "一": 1, "二": 2, "三": 3, "四": 4, "五": 5, "六": 6, "七": 7, "八": 8, "九": 9}
        if not value:
            return None
        if value == "十":
            return 10
        if "十" not in value:
            return digits.get(value)
        parts = value.split("十", 1)
        tens = digits.get(parts[0], 1) if parts[0] else 1
        ones = digits.get(parts[1], 0) if parts[1] else 0
        return tens * 10 + ones

    @staticmethod
    def _compact_text(text: str) -> str:
        return re.sub(r"\s+", "", text or "")

    def _resolve_style(self, document, aliases: tuple[str, ...]):
        for alias in aliases:
            try:
                return document.Styles(alias)
            except Exception:
                continue
        return None

    def _apply_style_descriptor(self, style, descriptor: dict[str, Any]) -> None:
        self._apply_range_style(style.Font, descriptor, font_only=True)
        paragraph = style.ParagraphFormat
        alignment = descriptor.get("alignment")
        if alignment:
            paragraph.Alignment = self._map_alignment(alignment)
        self._apply_paragraph_descriptor(paragraph, descriptor)

    def _apply_range_style(self, target, descriptor: dict[str, Any], font_only: bool = False) -> None:
        font = target if font_only else target.Font
        font_name = descriptor.get("font_name")
        font_name_ascii = descriptor.get("font_name_ascii") or descriptor.get("font_name_latin")
        font_name_far_east = descriptor.get("font_name_far_east") or font_name
        font_name_other = descriptor.get("font_name_other") or font_name_ascii or font_name
        if font_name:
            font.Name = font_name
        if font_name_ascii:
            try:
                font.NameAscii = font_name_ascii
            except Exception:
                pass
        if font_name_far_east:
            try:
                font.NameFarEast = font_name_far_east
            except Exception:
                pass
        if font_name_other:
            try:
                font.NameOther = font_name_other
            except Exception:
                pass
        if "font_size_pt" in descriptor:
            font.Size = float(descriptor["font_size_pt"])
        if "bold" in descriptor:
            font.Bold = bool(descriptor["bold"])
        if "italic" in descriptor:
            font.Italic = bool(descriptor["italic"])
        try:
            font.Color = int(descriptor.get("color", 0))
        except Exception:
            pass

        if font_only:
            return

        paragraph = target.ParagraphFormat
        alignment = descriptor.get("alignment")
        if alignment:
            paragraph.Alignment = self._map_alignment(alignment)
        self._apply_paragraph_descriptor(paragraph, descriptor)

    def _apply_paragraph_descriptor(self, paragraph, descriptor: dict[str, Any]) -> None:
        line_spacing = descriptor.get("line_spacing")
        if line_spacing in {1.0, 1.5, 2.0}:
            paragraph.LineSpacingRule = {
                1.0: WD_LINE_SPACE_SINGLE,
                1.5: WD_LINE_SPACE_1PT5,
                2.0: WD_LINE_SPACE_DOUBLE,
            }[line_spacing]
        elif isinstance(line_spacing, (int, float)):
            paragraph.LineSpacingRule = WD_LINE_SPACE_EXACTLY if line_spacing > 3 else WD_LINE_SPACE_MULTIPLE
            paragraph.LineSpacing = float(line_spacing) if line_spacing > 3 else float(line_spacing) * 12
        if "space_before_pt" in descriptor:
            paragraph.SpaceBefore = float(descriptor["space_before_pt"])
        if "space_after_pt" in descriptor:
            paragraph.SpaceAfter = float(descriptor["space_after_pt"])
        if "first_line_chars" in descriptor:
            paragraph.FirstLineIndent = 0
            try:
                paragraph.CharacterUnitFirstLineIndent = float(descriptor["first_line_chars"])
            except Exception:
                paragraph.FirstLineIndent = float(descriptor["first_line_chars"]) * 10

    @staticmethod
    def _map_alignment(alignment: str) -> int:
        return {
            "left": WD_ALIGN_PARAGRAPH_LEFT,
            "center": WD_ALIGN_PARAGRAPH_CENTER,
            "right": WD_ALIGN_PARAGRAPH_RIGHT,
            "justify": WD_ALIGN_PARAGRAPH_JUSTIFY,
        }.get(alignment, WD_ALIGN_PARAGRAPH_JUSTIFY)

    @staticmethod
    def _page_number_alignment(alignment: str) -> int:
        return {
            "left": WD_PAGE_NUMBER_LEFT,
            "center": WD_PAGE_NUMBER_CENTER,
            "right": WD_PAGE_NUMBER_RIGHT,
        }.get(alignment, WD_PAGE_NUMBER_CENTER)

    def _configure_header_range(
        self,
        range_obj,
        *,
        header_text: str = "",
        style_ref_name: str = "",
        fallback_text: str = "",
    ) -> None:
        range_obj.Text = ""
        range_obj.ParagraphFormat.Alignment = WD_ALIGN_PARAGRAPH_CENTER
        if style_ref_name:
            try:
                range_obj.Fields.Add(
                    Range=range_obj,
                    Type=-1,
                    Text=f' STYLEREF "{style_ref_name}" ',
                    PreserveFormatting=True,
                )
                range_obj.Fields.Update()
                header_value = self._clean_text(range_obj.Text)
                if not header_value or header_value.startswith("错误!"):
                    raise RuntimeError("style ref header is empty")
            except Exception:
                range_obj.Text = fallback_text or header_text
        elif header_text:
            range_obj.Text = header_text
        self._apply_header_range_font(range_obj)

    def _configure_page_numbers(
        self,
        container,
        *,
        alignment: str,
        number_style: int,
        restart_numbering: bool,
        starting_number: int,
    ) -> None:
        container.Range.ParagraphFormat.Alignment = self._map_alignment(alignment)
        container.Range.Font.Name = "Times New Roman"
        container.Range.Font.Size = 9.0
        page_numbers = container.PageNumbers
        page_numbers.Add(PageNumberAlignment=self._page_number_alignment(alignment))
        try:
            page_numbers.NumberStyle = number_style
        except Exception:
            pass
        try:
            page_numbers.RestartNumberingAtSection = restart_numbering
        except Exception:
            pass
        if restart_numbering:
            try:
                page_numbers.StartingNumber = starting_number
            except Exception:
                pass
        self._apply_page_number_field_switch(container, number_style)

    @staticmethod
    def _page_number_field_switch(number_style: int) -> str | None:
        if number_style == WD_PAGE_NUMBER_STYLE_UPPERCASE_ROMAN:
            return "ROMAN"
        if number_style == WD_PAGE_NUMBER_STYLE_LOWERCASE_ROMAN:
            return "roman"
        return None

    def _apply_page_number_field_switch(self, container, number_style: int) -> None:
        field_switch = self._page_number_field_switch(number_style)
        field_code = " PAGE " if field_switch is None else f" PAGE \\* {field_switch} "
        for field in self._iter_collection(getattr(container.Range, "Fields", [])):
            try:
                field.Code.Text = field_code
                field.Update()
            except Exception:
                continue

    def _thesis_header_text(self, document) -> str:
        thesis_type = ""
        try:
            thesis_type = str(getattr(document.BuiltInDocumentProperties("Category"), "Value", "") or "").lower()
        except Exception:
            thesis_type = ""
        if "doctor" in thesis_type or "博士" in thesis_type:
            return "四川农业大学博士学位论文"
        return "四川农业大学硕士学位论文"

    @staticmethod
    def _clear_page_numbers(container) -> None:
        while container.PageNumbers.Count:
            container.PageNumbers(1).Delete()

    @staticmethod
    def _apply_header_range_font(range_obj) -> None:
        range_obj.Font.Name = "宋体"
        try:
            range_obj.Font.NameFarEast = "宋体"
        except Exception:
            pass
        range_obj.Font.Size = 10.5

    @staticmethod
    def _is_display_equation_paragraph(text: str, omath_count: int) -> bool:
        if omath_count <= 0:
            return False
        compact = re.sub(r"\s+", "", text or "")
        if not compact:
            return False
        if re.search(r"[\u4e00-\u9fff]", compact):
            return False
        residual = re.sub(
            r"[A-Za-z0-9\u0370-\u03ff\u1d400-\u1d7ff_+\-*/=<>≤≥≈∑Σ∏Ππ√·.,:;(){}\[\]|^%!‰°×−–—\\]+",
            "",
            compact,
        )
        return residual == ""

    @staticmethod
    def _style_name(paragraph) -> str:
        style = getattr(paragraph.Range, "Style", None)
        return (getattr(style, "NameLocal", None) or getattr(style, "Name", "") or "").strip()

    def _section_title(self, section) -> str:
        first_text = ""
        paragraph_count = min(section.Range.Paragraphs.Count, 20)
        for index in range(1, paragraph_count + 1):
            text = self._clean_text(section.Range.Paragraphs(index).Range.Text)
            if not text:
                continue
            if not first_text:
                first_text = text
            compact = self._compact_text(text).rstrip("：:")
            if compact in {"目录", "摘要", "Abstract", "参考文献"}:
                return text
            outline = self._parse_heading_outline(text)
            if outline and len(outline[0]) == 1:
                return text
            if text.startswith("第") and "章" in text:
                return text
        return first_text

    @staticmethod
    def _special_heading_level(text: str) -> int | None:
        compact = re.sub(r"\s+", "", text or "").rstrip("：:")
        if compact in {"摘要", "Abstract", "参考文献", "目录", "致谢"}:
            return 1
        if re.match(r"^第[零一二三四五六七八九十百千万]+章\s*", text or ""):
            return 1
        return None

    @staticmethod
    def _is_heading_style_name(style_name: str) -> bool:
        lowered = style_name.lower()
        return lowered.startswith("heading") or style_name.startswith("标题 ")

    @staticmethod
    def _looks_like_figure_caption(text: str) -> bool:
        return bool(FIGURE_CAPTION_PATTERN.match(text or ""))

    @staticmethod
    def _looks_like_table_caption(text: str) -> bool:
        return bool(TABLE_CAPTION_PATTERN.match(text or ""))

    @staticmethod
    def _looks_like_caption(text: str) -> bool:
        return WordCOMService._looks_like_figure_caption(text) or WordCOMService._looks_like_table_caption(text)

    @staticmethod
    def _clean_text(text: str) -> str:
        return re.sub(r"[\r\a]+", "", text or "").strip()

    @staticmethod
    def _is_keyword_paragraph(text: str) -> bool:
        compact = re.sub(r"\s+", "", text or "").lstrip("\ufeff").rstrip("：:")
        return compact.startswith("关键词") or compact.lower().startswith("keywords")

    @staticmethod
    def _is_blank_break_text(text: str) -> bool:
        return re.sub(r"[\r\a\f\v\s]+", "", text or "") == ""

    def _normalize_generated_paragraphs_in_docx(self, docx_path: Path) -> None:
        return self._normalize_generated_paragraphs_in_docx_structured(docx_path)
        with ZipFile(docx_path, "r") as archive:
            file_map = {name: archive.read(name) for name in archive.namelist()}

        document_xml = file_map.get("word/document.xml")
        if document_xml is None:
            return

        namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        ns = {"w": namespace}

        def qn(tag: str) -> str:
            return f"{{{namespace}}}{tag}"

        root = ET.fromstring(document_xml)
        paragraphs = root.findall(".//w:body/w:p", ns)
        if not paragraphs:
            return

        changed = False
        inside_toc = False
        current_regime = "front"
        toc_started = False
        abstract_started = False
        body_started = False
        last_toc_label: str | None = None

        def paragraph_text(paragraph) -> str:
            return "".join(node.text or "" for node in paragraph.findall(".//w:t", ns))

        def paragraph_has_tab(paragraph) -> bool:
            return paragraph.find(".//w:tab", ns) is not None

        def paragraph_has_drawing(paragraph) -> bool:
            return paragraph.find(".//w:drawing", ns) is not None

        def ensure_ppr(paragraph):
            ppr = paragraph.find("w:pPr", ns)
            if ppr is None:
                ppr = ET.Element(qn("pPr"))
                paragraph.insert(0, ppr)
            return ppr

        def replace_ppr(paragraph, children: list[ET.Element]) -> None:
            nonlocal changed
            existing = paragraph.find("w:pPr", ns)
            new_ppr = ET.Element(qn("pPr"))
            for child in children:
                new_ppr.append(child)
            if existing is None:
                paragraph.insert(0, new_ppr)
            else:
                paragraph.remove(existing)
                paragraph.insert(0, new_ppr)
            changed = True

        def title_ppr() -> list[ET.Element]:
            spacing = ET.Element(qn("spacing"))
            spacing.set(qn("before"), "0")
            spacing.set(qn("after"), "360")
            spacing.set(qn("line"), "240")
            spacing.set(qn("lineRule"), "auto")
            ind = ET.Element(qn("ind"))
            ind.set(qn("firstLine"), "0")
            ind.set(qn("firstLineChars"), "0")
            jc = ET.Element(qn("jc"))
            jc.set(qn("val"), "center")
            rpr = ET.Element(qn("rPr"))
            rfonts = ET.SubElement(rpr, qn("rFonts"))
            rfonts.set(qn("ascii"), "Arial")
            rfonts.set(qn("hAnsi"), "Arial")
            rfonts.set(qn("eastAsia"), "黑体")
            ET.SubElement(rpr, qn("b"))
            sz = ET.SubElement(rpr, qn("sz"))
            sz.set(qn("val"), "32")
            return [spacing, ind, jc, rpr]

        def toc_entry_ppr(level: int) -> list[ET.Element]:
            tabs = ET.Element(qn("tabs"))
            tab = ET.SubElement(tabs, qn("tab"))
            tab.set(qn("val"), "right")
            tab.set(qn("leader"), "dot")
            tab.set(qn("pos"), "8400")
            spacing = ET.Element(qn("spacing"))
            spacing.set(qn("before"), "0")
            spacing.set(qn("after"), "0")
            spacing.set(qn("line"), "400")
            spacing.set(qn("lineRule"), "exact")
            ind = ET.Element(qn("ind"))
            ind.set(qn("left"), str(max(level - 1, 0) * 420))
            ind.set(qn("firstLine"), "0")
            ind.set(qn("firstLineChars"), "0")
            jc = ET.Element(qn("jc"))
            jc.set(qn("val"), "left")
            rpr = ET.Element(qn("rPr"))
            rfonts = ET.SubElement(rpr, qn("rFonts"))
            rfonts.set(qn("ascii"), "Times New Roman")
            rfonts.set(qn("hAnsi"), "Times New Roman")
            rfonts.set(qn("eastAsia"), "宋体")
            sz = ET.SubElement(rpr, qn("sz"))
            sz.set(qn("val"), "24")
            return [tabs, spacing, ind, jc, rpr]

        def drawing_ppr() -> list[ET.Element]:
            spacing = ET.Element(qn("spacing"))
            spacing.set(qn("before"), "0")
            spacing.set(qn("after"), "0")
            spacing.set(qn("line"), "240")
            spacing.set(qn("lineRule"), "auto")
            ind = ET.Element(qn("ind"))
            ind.set(qn("firstLine"), "0")
            ind.set(qn("firstLineChars"), "0")
            jc = ET.Element(qn("jc"))
            jc.set(qn("val"), "center")
            return [spacing, ind, jc]

        def apply_pgnum_to_sectpr(sectpr) -> None:
            nonlocal changed, toc_started, abstract_started, body_started
            for node in list(sectpr):
                if node.tag == qn("pgNumType"):
                    sectpr.remove(node)
            if current_regime == "front":
                changed = True
                return

            pg_num = ET.Element(qn("pgNumType"))
            if current_regime == "toc":
                pg_num.set(qn("fmt"), "lowerRoman")
                if not toc_started:
                    pg_num.set(qn("start"), "1")
                    toc_started = True
            elif current_regime == "abstract":
                pg_num.set(qn("fmt"), "upperRoman")
                if not abstract_started:
                    pg_num.set(qn("start"), "1")
                    abstract_started = True
            else:
                if not body_started:
                    pg_num.set(qn("start"), "1")
                    body_started = True
            insert_at = 2 if len(sectpr) >= 2 else len(sectpr)
            sectpr.insert(insert_at, pg_num)
            changed = True

        for paragraph in paragraphs:
            text = paragraph_text(paragraph)
            compact = self._compact_text(text).rstrip("：:")
            has_tab = paragraph_has_tab(paragraph)
            has_drawing = paragraph_has_drawing(paragraph)
            ppr = ensure_ppr(paragraph)
            sectpr = ppr.find("w:sectPr", ns)

            if compact == "目录":
                current_regime = "toc"
                inside_toc = True
                replace_ppr(paragraph, title_ppr())
                ppr = ensure_ppr(paragraph)
            elif inside_toc and compact in {"摘要", "Abstract"} and not has_tab:
                inside_toc = False

            if not inside_toc and compact in {"摘要", "Abstract"}:
                current_regime = "abstract"
            elif not inside_toc and (compact.startswith("参考文献") or self._heading_chapter_number_from_text(text) is not None):
                current_regime = "body"

            if inside_toc and compact and compact != "目录":
                replace_ppr(paragraph, toc_entry_ppr(self._manual_toc_level(text)))
                ppr = ensure_ppr(paragraph)
                sectpr = ppr.find("w:sectPr", ns)

            if has_drawing:
                replace_ppr(paragraph, drawing_ppr())
                ppr = ensure_ppr(paragraph)
                sectpr = ppr.find("w:sectPr", ns)

            if sectpr is not None and self._is_blank_break_text(text) and not has_drawing:
                replace_ppr(paragraph, [deepcopy(sectpr)])
                ppr = ensure_ppr(paragraph)
                sectpr = ppr.find("w:sectPr", ns)

            if sectpr is not None:
                apply_pgnum_to_sectpr(sectpr)

        if not changed:
            return

        file_map["word/document.xml"] = ET.tostring(root, encoding="utf-8", xml_declaration=True)
        with ZipFile(docx_path, "w", compression=ZIP_DEFLATED) as archive:
            for name, data in file_map.items():
                archive.writestr(name, data)

    def _normalize_generated_paragraphs_in_docx_structured(self, docx_path: Path) -> None:
        with ZipFile(docx_path, "r") as archive:
            file_map = {name: archive.read(name) for name in archive.namelist()}

        document_xml = file_map.get("word/document.xml")
        if document_xml is None:
            return

        namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        ns = {"w": namespace}

        def qn(tag: str) -> str:
            return f"{{{namespace}}}{tag}"

        root = ET.fromstring(document_xml)
        body = root.find(".//w:body", ns)
        if body is None:
            return

        paragraphs = list(body.findall("w:p", ns))
        if not paragraphs:
            return

        changed = False
        inside_toc = False
        current_regime = "front"
        toc_started = False
        abstract_started = False
        body_started = False

        def paragraph_text(paragraph) -> str:
            return "".join(node.text or "" for node in paragraph.findall(".//w:t", ns))

        def paragraph_has_drawing(paragraph) -> bool:
            return paragraph.find(".//w:drawing", ns) is not None

        def ensure_ppr(paragraph):
            ppr = paragraph.find("w:pPr", ns)
            if ppr is None:
                ppr = ET.Element(qn("pPr"))
                paragraph.insert(0, ppr)
            return ppr

        def find_child(parent, local_name: str):
            return parent.find(f"w:{local_name}", ns)

        def remove_child(parent, local_name: str) -> bool:
            child = find_child(parent, local_name)
            if child is None:
                return False
            parent.remove(child)
            return True

        def ensure_child(parent, local_name: str):
            child = find_child(parent, local_name)
            if child is None:
                child = ET.Element(qn(local_name))
                parent.append(child)
            return child

        def set_attr(element, attr_name: str, value: str | None) -> None:
            attribute = qn(attr_name)
            if value is None:
                element.attrib.pop(attribute, None)
            else:
                element.set(attribute, value)

        def sort_children(parent) -> None:
            ppr_order = {
                "rFonts": 10,
                "b": 20,
                "sz": 30,
                "pStyle": 10,
                "tabs": 120,
                "spacing": 220,
                "ind": 230,
                "jc": 340,
                "outlineLvl": 430,
                "rPr": 440,
                "sectPr": 900,
            }
            sectpr_order = {
                "headerReference": 10,
                "footerReference": 20,
                "footnotePr": 30,
                "endnotePr": 40,
                "type": 50,
                "pgSz": 60,
                "pgMar": 70,
                "paperSrc": 80,
                "pgBorders": 90,
                "lnNumType": 100,
                "pgNumType": 110,
                "cols": 120,
                "formProt": 130,
                "vAlign": 140,
                "noEndnote": 150,
                "titlePg": 160,
                "textDirection": 170,
                "bidi": 180,
                "rtlGutter": 190,
                "docGrid": 200,
                "printerSettings": 210,
                "sectPrChange": 999,
            }
            order = sectpr_order if parent.tag == qn("sectPr") else ppr_order
            children = list(parent)
            children.sort(key=lambda child: order.get(child.tag.rsplit("}", 1)[-1], 500))
            parent[:] = children

        def restore_root_namespaces(serialized_xml: bytes) -> bytes:
            original_xml = document_xml.decode("utf-8")
            updated_xml = serialized_xml.decode("utf-8")
            required_prefixes = [
                "mc",
                "w14",
                "w15",
                "w16",
                "w16cex",
                "w16cid",
                "w16sdtdh",
                "w16se",
                "wp14",
            ]
            for prefix in required_prefixes:
                match = re.search(rf'xmlns:{prefix}="([^"]+)"', original_xml)
                if match is None or f'xmlns:{prefix}="' in updated_xml:
                    continue
                updated_xml = updated_xml.replace(
                    "<ns0:document ",
                    f'<ns0:document xmlns:{prefix}="{match.group(1)}" ',
                    1,
                )
            return updated_xml.encode("utf-8")

        def set_spacing(
            ppr,
            *,
            before: str | None = None,
            after: str | None = None,
            line: str | None = None,
            line_rule: str | None = None,
        ) -> None:
            spacing = ensure_child(ppr, "spacing")
            set_attr(spacing, "before", before)
            set_attr(spacing, "after", after)
            set_attr(spacing, "line", line)
            set_attr(spacing, "lineRule", line_rule)

        def set_indentation(
            ppr,
            *,
            left: str | None = None,
            first_line: str | None = None,
            first_line_chars: str | None = None,
        ) -> None:
            ind = ensure_child(ppr, "ind")
            set_attr(ind, "left", left)
            set_attr(ind, "firstLine", first_line)
            set_attr(ind, "firstLineChars", first_line_chars)

        def set_alignment(ppr, value: str) -> None:
            jc = ensure_child(ppr, "jc")
            set_attr(jc, "val", value)

        def set_toc_tabs(ppr) -> None:
            tabs = ensure_child(ppr, "tabs")
            tabs[:] = []
            tab = ET.SubElement(tabs, qn("tab"))
            set_attr(tab, "val", "right")
            set_attr(tab, "leader", "dot")
            set_attr(tab, "pos", "8400")

        def set_run_properties(
            ppr,
            *,
            ascii_font: str,
            east_asia_font: str,
            size: str,
            bold: bool,
        ) -> None:
            rpr = ensure_child(ppr, "rPr")
            rfonts = find_child(rpr, "rFonts")
            if rfonts is None:
                rfonts = ET.Element(qn("rFonts"))
                rpr.insert(0, rfonts)
            set_attr(rfonts, "ascii", ascii_font)
            set_attr(rfonts, "hAnsi", ascii_font)
            set_attr(rfonts, "eastAsia", east_asia_font)
            if bold:
                if find_child(rpr, "b") is None:
                    rpr.append(ET.Element(qn("b")))
            else:
                remove_child(rpr, "b")
            sz = ensure_child(rpr, "sz")
            set_attr(sz, "val", size)
            sort_children(rpr)

        def apply_toc_title(paragraph) -> None:
            nonlocal changed
            ppr = ensure_ppr(paragraph)
            set_spacing(ppr, before="0", after="360", line="240", line_rule="auto")
            set_indentation(ppr, first_line="0", first_line_chars="0")
            set_alignment(ppr, "center")
            set_run_properties(
                ppr,
                ascii_font="Arial",
                east_asia_font="黑体",
                size="32",
                bold=True,
            )
            sort_children(ppr)
            changed = True

        def apply_toc_entry(paragraph, level: int) -> None:
            nonlocal changed
            ppr = ensure_ppr(paragraph)
            set_toc_tabs(ppr)
            set_spacing(ppr, before="0", after="0", line="400", line_rule="exact")
            set_indentation(
                ppr,
                left=str(max(level - 1, 0) * 420),
                first_line="0",
                first_line_chars="0",
            )
            set_alignment(ppr, "left")
            set_run_properties(
                ppr,
                ascii_font="Times New Roman",
                east_asia_font="宋体",
                size="24",
                bold=False,
            )
            sort_children(ppr)
            changed = True

        def apply_drawing_paragraph(paragraph) -> None:
            nonlocal changed
            ppr = ensure_ppr(paragraph)
            set_spacing(ppr, before="0", after="0", line="240", line_rule="auto")
            set_indentation(ppr, first_line="0", first_line_chars="0")
            set_alignment(ppr, "center")
            sort_children(ppr)
            changed = True

        def apply_pgnum_to_sectpr(sectpr) -> None:
            nonlocal changed, toc_started, abstract_started, body_started
            for node in list(sectpr):
                if node.tag == qn("pgNumType"):
                    sectpr.remove(node)
            if current_regime == "front":
                changed = True
                return

            pg_num = ET.Element(qn("pgNumType"))
            if current_regime == "toc":
                pg_num.set(qn("fmt"), "lowerRoman")
                if not toc_started:
                    pg_num.set(qn("start"), "1")
                    toc_started = True
            elif current_regime == "abstract":
                pg_num.set(qn("fmt"), "upperRoman")
                if not abstract_started:
                    pg_num.set(qn("start"), "1")
                    abstract_started = True
            else:
                pg_num.set(qn("fmt"), "decimal")
                if not body_started:
                    pg_num.set(qn("start"), "1")
                    body_started = True
            sectpr.append(pg_num)
            sort_children(sectpr)
            changed = True

        def previous_content_paragraph(start_index: int):
            cursor = start_index - 1
            while cursor >= 0:
                candidate = paragraphs[cursor]
                if paragraph_has_drawing(candidate) or not self._is_blank_break_text(paragraph_text(candidate)):
                    return candidate
                cursor -= 1
            return None

        def move_sectpr_to_previous(index: int, sectpr) -> None:
            nonlocal changed
            previous = previous_content_paragraph(index)
            if previous is None:
                return
            previous_ppr = ensure_ppr(previous)
            remove_child(previous_ppr, "sectPr")
            previous_ppr.append(deepcopy(sectpr))
            sort_children(previous_ppr)
            body.remove(paragraphs[index])
            paragraphs.pop(index)
            changed = True

        index = 0
        while index < len(paragraphs):
            paragraph = paragraphs[index]
            text = paragraph_text(paragraph)
            compact = self._compact_text(text).rstrip("锛?")
            has_drawing = paragraph_has_drawing(paragraph)
            ppr = ensure_ppr(paragraph)
            sectpr = ppr.find("w:sectPr", ns)
            leaving_toc = inside_toc and compact in {"摘要", "Abstract"}

            if compact == "目录":
                current_regime = "toc"
                inside_toc = True
                last_toc_label = None
                apply_toc_title(paragraph)
                ppr = ensure_ppr(paragraph)
                sectpr = ppr.find("w:sectPr", ns)
            elif leaving_toc:
                inside_toc = False

            if not inside_toc and compact in {"摘要", "Abstract"}:
                current_regime = "abstract"
            elif not inside_toc and (compact.startswith("参考文献") or self._heading_chapter_number_from_text(text) is not None):
                current_regime = "body"

            if inside_toc and compact and compact != "目录":
                toc_label = re.sub(r"(?:\d+|[ivxlcdmIVXLCDM]+)$", "", self._compact_text(text)).strip()
                if toc_label and toc_label == last_toc_label:
                    body.remove(paragraphs[index])
                    paragraphs.pop(index)
                    changed = True
                    continue
                last_toc_label = toc_label
                apply_toc_entry(paragraph, self._manual_toc_level(text))
                ppr = ensure_ppr(paragraph)
                sectpr = ppr.find("w:sectPr", ns)

            if has_drawing:
                apply_drawing_paragraph(paragraph)
                ppr = ensure_ppr(paragraph)
                sectpr = ppr.find("w:sectPr", ns)

            if sectpr is not None and self._is_blank_break_text(text) and not has_drawing:
                moved_sectpr = deepcopy(sectpr)
                apply_pgnum_to_sectpr(moved_sectpr)
                move_sectpr_to_previous(index, moved_sectpr)
                continue

            if sectpr is not None and compact:
                apply_pgnum_to_sectpr(sectpr)
                sort_children(ppr)

            index += 1

        body_sectpr = body.find("w:sectPr", ns)
        if body_sectpr is not None:
            apply_pgnum_to_sectpr(body_sectpr)

        if not changed:
            return

        file_map["word/document.xml"] = restore_root_namespaces(
            ET.tostring(root, encoding="utf-8", xml_declaration=True)
        )
        with ZipFile(docx_path, "w", compression=ZIP_DEFLATED) as archive:
            for name, data in file_map.items():
                archive.writestr(name, data)

    def _normalize_keyword_paragraph_indents_in_docx(self, docx_path: Path) -> None:
        with ZipFile(docx_path, "r") as archive:
            file_map = {name: archive.read(name) for name in archive.namelist()}

        document_xml = file_map.get("word/document.xml")
        if document_xml is None:
            return

        xml_text = document_xml.decode("utf-8")
        changed = False
        paragraph_pattern = re.compile(r"(<(?P<prefix>[\w]+):p\b[^>]*>.*?</(?P=prefix):p>)", re.S)

        def replace_paragraph(match: re.Match[str]) -> str:
            nonlocal changed
            block = match.group(1)
            prefix = match.group("prefix")
            text = "".join(
                html.unescape(item)
                for item in re.findall(rf"<{prefix}:t\b[^>]*>(.*?)</{prefix}:t>", block, re.S)
            )
            if not self._is_keyword_paragraph(text):
                return block

            updated = block
            if f"<{prefix}:pPr" in updated:
                if re.search(rf"<{prefix}:ind\b[^>]*/>", updated):
                    updated = re.sub(
                        rf"<{prefix}:ind\b[^>]*/>",
                        f'<{prefix}:ind {prefix}:firstLine="0" {prefix}:firstLineChars="0"/>',
                        updated,
                        count=1,
                    )
                elif re.search(rf"<{prefix}:ind\b[^>]*>.*?</{prefix}:ind>", updated, re.S):
                    updated = re.sub(
                        rf"<{prefix}:ind\b[^>]*>.*?</{prefix}:ind>",
                        f'<{prefix}:ind {prefix}:firstLine="0" {prefix}:firstLineChars="0"/>',
                        updated,
                        count=1,
                        flags=re.S,
                    )
                else:
                    updated = updated.replace(
                        f"<{prefix}:pPr>",
                        f'<{prefix}:pPr><{prefix}:ind {prefix}:firstLine="0" {prefix}:firstLineChars="0"/>',
                        1,
                    )

                if re.search(rf"<{prefix}:jc\b[^>]*/>", updated):
                    updated = re.sub(rf"<{prefix}:jc\b[^>]*/>", f'<{prefix}:jc {prefix}:val="left"/>', updated, count=1)
                elif re.search(rf"<{prefix}:jc\b[^>]*>.*?</{prefix}:jc>", updated, re.S):
                    updated = re.sub(
                        rf"<{prefix}:jc\b[^>]*>.*?</{prefix}:jc>",
                        f'<{prefix}:jc {prefix}:val="left"/>',
                        updated,
                        count=1,
                        flags=re.S,
                    )
                else:
                    updated = updated.replace(f"<{prefix}:pPr>", f'<{prefix}:pPr><{prefix}:jc {prefix}:val="left"/>', 1)
            else:
                updated = re.sub(
                    rf"(<{prefix}:p\b[^>]*>)",
                    rf'\1<{prefix}:pPr><{prefix}:ind {prefix}:firstLine="0" {prefix}:firstLineChars="0"/><{prefix}:jc {prefix}:val="left"/></{prefix}:pPr>',
                    updated,
                    count=1,
                )

            if updated != block:
                changed = True
            return updated

        updated_xml = paragraph_pattern.sub(replace_paragraph, xml_text)
        if not changed and updated_xml == xml_text:
            return

        file_map["word/document.xml"] = updated_xml.encode("utf-8")
        with ZipFile(docx_path, "w", compression=ZIP_DEFLATED) as archive:
            for name, data in file_map.items():
                archive.writestr(name, data)

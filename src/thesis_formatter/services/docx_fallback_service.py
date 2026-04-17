from __future__ import annotations

import re
import shutil
from collections import Counter
from pathlib import Path

from thesis_formatter.models import DocumentMap, DocumentScanResult, FormattingSpec, ModuleResult, ProcessReport
from thesis_formatter.services.preview_service import PreviewService

try:
    from docx import Document
    from docx.enum.section import WD_SECTION_START
    from docx.enum.text import WD_ALIGN_PARAGRAPH
    from docx.oxml.ns import qn
    from docx.shared import Cm, Pt
except ImportError:  # pragma: no cover - optional dependency
    Document = None
    WD_SECTION_START = None
    WD_ALIGN_PARAGRAPH = None
    qn = None
    Cm = None
    Pt = None


class DocxFallbackService:
    def __init__(self, preview_service: PreviewService | None = None) -> None:
        self.preview_service = preview_service or PreviewService()

    def is_available(self) -> bool:
        return Document is not None

    def scan_document(self, path: str | Path) -> DocumentScanResult:
        source = Path(path)
        if not self.is_available():
            return DocumentScanResult(
                source_path=str(source),
                format=source.suffix.lower().lstrip("."),
                warnings=["未安装 python-docx，无法执行降级扫描。"],
            )
        document = Document(str(source))
        style_counter: Counter[str] = Counter()
        chapters: list[str] = []
        for paragraph in document.paragraphs:
            text = paragraph.text.strip()
            if not text:
                continue
            style_name = paragraph.style.name if paragraph.style else "Unknown"
            style_counter[style_name] += 1
            if len(chapters) < 20 and ("Heading" in style_name or "标题" in style_name):
                chapters.append(text)
        return DocumentScanResult(
            source_path=str(source),
            format=source.suffix.lower().lstrip("."),
            sections=len(document.sections),
            table_count=len(document.tables),
            figure_count=sum(1 for paragraph in document.paragraphs if re.match(r"^(图|Figure)\s*\d+", paragraph.text.strip(), re.IGNORECASE)),
            equation_count=sum(1 for paragraph in document.paragraphs if "=" in paragraph.text),
            style_distribution=dict(style_counter),
            detected_chapters=chapters,
            risk_items=["当前使用 python-docx 降级模式，批注/修订/域对象无法完整保真。"],
        )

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
            raise RuntimeError("python-docx 不可用，无法执行降级处理。")
        shutil.copy2(source, output)
        document = Document(str(output))
        scan = self.scan_document(output)
        module_results: list[ModuleResult] = []

        self._apply_page_setup(document, spec.page_setup)
        document.save(str(output))
        module_results.append(ModuleResult(module_name="页面与分节", status="completed", summary="已在降级模式下应用纸张与页边距。"))

        self._apply_styles(document, spec)
        document.save(str(output))
        module_results.append(ModuleResult(module_name="标题与正文", status="completed", summary="已更新正文和标题样式。"))

        self._apply_caption_and_equations(document, spec)
        document.save(str(output))
        module_results.append(ModuleResult(module_name="图表与公式", status="completed", summary="已更新图表题注和公式段落。"))

        self._apply_references(document, spec.references)
        document.save(str(output))
        module_results.append(ModuleResult(module_name="引用与参考文献", status="completed", summary="已规范参考文献段落格式。"))

        return ProcessReport.create(
            source_document=str(source),
            output_document=str(output),
            scan=scan,
            module_results=module_results,
            warnings=["当前输出未生成 PDF 预览，因为未通过 Word COM 导出。"],
            needs_review=[
                "请在 Word 中检查目录、页码和交叉引用。",
                "请复核批注、修订和引用域是否完整保留。",
            ],
        )

    def _apply_page_setup(self, document, page_setup: dict) -> None:
        if Cm is None:
            return
        margins = page_setup.get("margins_cm", {})
        for section in document.sections:
            if "top" in margins:
                section.top_margin = Cm(float(margins["top"]))
            if "bottom" in margins:
                section.bottom_margin = Cm(float(margins["bottom"]))
            if "left" in margins:
                section.left_margin = Cm(float(margins["left"]))
            if "right" in margins:
                section.right_margin = Cm(float(margins["right"]))

    def _apply_styles(self, document, spec: FormattingSpec) -> None:
        style_map = {
            "Normal": spec.body_styles.get("body", {}),
            "Heading 1": spec.title_styles.get("heading_1", {}),
            "Heading 2": spec.title_styles.get("heading_2", {}),
            "Heading 3": spec.title_styles.get("heading_3", {}),
            "Caption": spec.captions.get("figure", {}),
        }
        for style_name, descriptor in style_map.items():
            if style_name in document.styles:
                self._apply_style_descriptor(document.styles[style_name], descriptor)

        for paragraph in document.paragraphs:
            text = paragraph.text.strip()
            if re.match(r"^(图|Figure)\s*\d+", text, re.IGNORECASE):
                self._apply_paragraph_descriptor(paragraph, spec.captions.get("figure", {}))
            elif re.match(r"^(表|Table)\s*\d+", text, re.IGNORECASE):
                self._apply_paragraph_descriptor(paragraph, spec.captions.get("table", {}))

    def _apply_caption_and_equations(self, document, spec: FormattingSpec) -> None:
        for paragraph in document.paragraphs:
            text = paragraph.text.strip()
            if not text:
                continue
            if "=" in text:
                paragraph.alignment = WD_ALIGN_PARAGRAPH.CENTER
            if re.match(r"^(图|Figure)\s*\d+", text, re.IGNORECASE):
                self._apply_paragraph_descriptor(paragraph, spec.captions.get("figure", {}))
            elif re.match(r"^(表|Table)\s*\d+", text, re.IGNORECASE):
                self._apply_paragraph_descriptor(paragraph, spec.captions.get("table", {}))

    def _apply_references(self, document, reference_spec: dict) -> None:
        in_references = False
        for paragraph in document.paragraphs:
            text = paragraph.text.strip()
            if not text:
                continue
            if text in {"参考文献", "References", "Bibliography"}:
                in_references = True
                continue
            if in_references and paragraph.style and ("Heading" in paragraph.style.name or "标题" in paragraph.style.name):
                break
            if in_references:
                self._apply_paragraph_descriptor(paragraph, reference_spec, treat_as_reference=True)

    def _apply_style_descriptor(self, style, descriptor: dict) -> None:
        font_name = descriptor.get("font_name")
        font_name_ascii = descriptor.get("font_name_ascii") or descriptor.get("font_name_latin") or font_name
        font_name_far_east = descriptor.get("font_name_far_east") or font_name
        if font_name_ascii:
            style.font.name = font_name_ascii
        if qn is not None and style.element.rPr is not None:
            if font_name_ascii:
                style.element.rPr.rFonts.set(qn("w:ascii"), font_name_ascii)
                style.element.rPr.rFonts.set(qn("w:hAnsi"), font_name_ascii)
                style.element.rPr.rFonts.set(qn("w:cs"), font_name_ascii)
            if font_name_far_east:
                style.element.rPr.rFonts.set(qn("w:eastAsia"), font_name_far_east)
        if descriptor.get("font_size_pt"):
            style.font.size = Pt(float(descriptor["font_size_pt"]))
        if "bold" in descriptor:
            style.font.bold = bool(descriptor["bold"])
        if "italic" in descriptor:
            style.font.italic = bool(descriptor["italic"])

        paragraph_format = style.paragraph_format
        alignment = descriptor.get("alignment")
        if alignment:
            paragraph_format.alignment = self._alignment(alignment)
        line_spacing = descriptor.get("line_spacing")
        if line_spacing:
            paragraph_format.line_spacing = float(line_spacing)
        if "first_line_chars" in descriptor and descriptor["first_line_chars"] > 0:
            font_size = descriptor.get("font_size_pt", 12.0)
            paragraph_format.first_line_indent = Pt(float(font_size) * float(descriptor["first_line_chars"]))

    def _apply_paragraph_descriptor(self, paragraph, descriptor: dict, treat_as_reference: bool = False) -> None:
        for run in paragraph.runs:
            font_name = descriptor.get("font_name")
            font_name_ascii = descriptor.get("font_name_ascii") or descriptor.get("font_name_latin") or font_name
            font_name_far_east = descriptor.get("font_name_far_east") or font_name
            if font_name_ascii:
                run.font.name = font_name_ascii
            if qn is not None and run._element.rPr is not None:
                if font_name_ascii:
                    run._element.rPr.rFonts.set(qn("w:ascii"), font_name_ascii)
                    run._element.rPr.rFonts.set(qn("w:hAnsi"), font_name_ascii)
                    run._element.rPr.rFonts.set(qn("w:cs"), font_name_ascii)
                if font_name_far_east:
                    run._element.rPr.rFonts.set(qn("w:eastAsia"), font_name_far_east)
            if descriptor.get("font_size_pt"):
                run.font.size = Pt(float(descriptor["font_size_pt"]))
            if "bold" in descriptor:
                run.font.bold = bool(descriptor["bold"])
        paragraph.alignment = self._alignment(descriptor.get("alignment", "justify"))
        if descriptor.get("line_spacing"):
            paragraph.paragraph_format.line_spacing = float(descriptor["line_spacing"])
        if treat_as_reference:
            hanging = float(descriptor.get("hanging_indent_cm", 0.74))
            paragraph.paragraph_format.left_indent = Cm(hanging)
            paragraph.paragraph_format.first_line_indent = Cm(-hanging)
        elif descriptor.get("first_line_chars"):
            font_size = descriptor.get("font_size_pt", 12.0)
            paragraph.paragraph_format.first_line_indent = Pt(float(font_size) * float(descriptor["first_line_chars"]))

    def _alignment(self, alignment: str):
        mapping = {
            "left": WD_ALIGN_PARAGRAPH.LEFT,
            "center": WD_ALIGN_PARAGRAPH.CENTER,
            "right": WD_ALIGN_PARAGRAPH.RIGHT,
            "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
        }
        return mapping.get(alignment, WD_ALIGN_PARAGRAPH.JUSTIFY)

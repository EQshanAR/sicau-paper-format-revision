from __future__ import annotations

from pathlib import Path

from docx import Document

from thesis_formatter.models import EnvironmentStatus, PreflightResult
from thesis_formatter.services.document_map_service import DocumentMapService
from thesis_formatter.services.environment_service import EnvironmentService


RULE_FILE_SUFFIXES = {".txt", ".md", ".markdown", ".docx", ".pdf", ".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"}
CORE_SECTION_LABELS = {"中文摘要", "论文正文", "参考文献"}


class PreflightService:
    def __init__(
        self,
        environment_service: EnvironmentService | None = None,
        document_map_service: DocumentMapService | None = None,
    ) -> None:
        self.environment_service = environment_service or EnvironmentService()
        self.document_map_service = document_map_service or DocumentMapService()

    def validate(
        self,
        document_path: str,
        output_path: str,
        extracted_rule_text: str,
        rule_file_path: str = "",
        output_variant: str = "final",
    ) -> PreflightResult:
        environment = self.environment_service.collect()
        issues: list[str] = []
        warnings: list[str] = []
        notes: list[str] = []
        guideline_findings: list[str] = []
        blocking_dependencies: list = []

        source = Path(document_path) if document_path else None
        output = Path(output_path) if output_path else None
        rule_file = Path(rule_file_path) if rule_file_path else None
        detected_map = None

        if source is None or not document_path:
            issues.append("Please choose a source Word document.")
        elif not source.exists():
            issues.append("The selected source document does not exist.")
        elif source.suffix.lower() not in {".doc", ".docx"}:
            issues.append("Only .doc and .docx source documents are supported.")

        if output is None or not output_path:
            issues.append("Please choose an output .docx path.")
        else:
            if output.suffix.lower() != ".docx":
                issues.append("The output file must use the .docx extension.")
            if source and source.exists() and output.resolve() == source.resolve():
                issues.append("The output path must be different from the source file.")
            if not output.parent.exists():
                warnings.append("The output folder does not exist yet; it will be created when possible.")

        if not extracted_rule_text.strip():
            issues.append("No extracted formatting rules are available. Import or paste rules before running.")

        if rule_file_path:
            if not rule_file or not rule_file.exists():
                issues.append("The selected rule file does not exist.")
            elif rule_file.suffix.lower() not in RULE_FILE_SUFFIXES:
                issues.append("The selected rule file type is not supported.")

        if source and source.suffix.lower() == ".doc" and environment.backend_name != "word-com":
            issues.append("DOC files require the Word COM backend.")
            self._append_blocking_dependency(blocking_dependencies, environment, "word_com")

        if environment.backend_name == "unavailable":
            issues.append("No document backend is available.")
            self._append_blocking_dependency(blocking_dependencies, environment, "word_com")

        needs_rule_ingestion_support = not extracted_rule_text.strip()

        if needs_rule_ingestion_support and rule_file and rule_file.suffix.lower() in {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"}:
            if not self._ready(environment, "tesseract"):
                issues.append("Image rule files require Tesseract OCR.")
                self._append_blocking_dependency(blocking_dependencies, environment, "tesseract")
            if not self._ready(environment, "ocr_languages"):
                warnings.append("OCR image parsing works best with eng and chi_sim installed.")

        if needs_rule_ingestion_support and rule_file and rule_file.suffix.lower() == ".pdf":
            if not self._ready(environment, "poppler"):
                issues.append("Scanned PDF rules require Poppler for rendering.")
                self._append_blocking_dependency(blocking_dependencies, environment, "poppler")
            if not self._ready(environment, "tesseract"):
                warnings.append("Scanned PDF rules work best with Tesseract OCR when no text layer is present.")

        if source and source.exists() and source.suffix.lower() == ".docx":
            try:
                detected_map = self.document_map_service.detect(source)
                missing_core = [label for label in detected_map.missing_sections if label in CORE_SECTION_LABELS]
                for label in missing_core:
                    warnings.append(f"未识别到学校规范要求的组成部分：{label}")
                warnings.extend(detected_map.warnings)
                guideline_findings.extend(self._collect_guideline_content_findings(source, detected_map))
                if output_variant == "blind-review":
                    for label in ("学位论文答辩委员会名单", "独创性及使用授权声明", "致谢", "作者简历"):
                        if any(section.label == label for section in detected_map.sections):
                            warnings.append(f"盲审版检测到高风险区块：{label}，请确认是否需要匿名化处理。")
            except Exception as exc:
                warnings.append(f"文档结构检测失败：{exc}")

        if environment.backend_name == "python-docx":
            warnings.append("The current backend is python-docx; Word fields and revisions may need manual review.")
        if self._ready(environment, "word_com"):
            notes.append("Word COM is ready, so DOC conversion and PDF previews are available.")
        if self._ready(environment, "tesseract") and self._ready(environment, "poppler"):
            notes.append("OCR and scanned PDF extraction are available in offline mode.")

        return PreflightResult(
            backend_name=environment.backend_name,
            ready=not issues,
            issues=issues,
            warnings=warnings,
            notes=notes,
            guideline_findings=guideline_findings,
            blocking_dependencies=blocking_dependencies,
            detected_map=detected_map,
        )

    def _collect_guideline_content_findings(self, source: Path, detected_map) -> list[str]:
        findings: list[str] = []
        document = Document(str(source))
        abstract_text = self._section_text(document, detected_map, "中文摘要")
        if abstract_text:
            count = len("".join(ch for ch in abstract_text if not ch.isspace()))
            if count < 500 or count > 800:
                findings.append(f"中文摘要字数不在 500-800 字范围内，当前约 {count} 字。")

        if not self._contains_conclusion_section(document):
            findings.append("正文未识别到“结论及主要创新点”或同类结尾部分。")
        return findings

    @staticmethod
    def _section_text(document: Document, detected_map, label: str) -> str:
        for section in detected_map.sections:
            if section.label != label:
                continue
            parts = [
                document.paragraphs[index].text
                for index in range(section.start_paragraph, min(section.end_paragraph + 1, len(document.paragraphs)))
            ]
            return "\n".join(part for part in parts if part.strip())
        return ""

    @staticmethod
    def _contains_conclusion_section(document: Document) -> bool:
        conclusion_tokens = ("结论", "结论与创新点", "结论及主要创新点", "结论与展望")
        for paragraph in document.paragraphs:
            text = paragraph.text.strip()
            if any(token in text for token in conclusion_tokens):
                return True
        return False

    @staticmethod
    def _ready(environment: EnvironmentStatus, key: str) -> bool:
        status = environment.get(key)
        return bool(status and status.ready)

    @staticmethod
    def _append_blocking_dependency(blocking_dependencies: list, environment: EnvironmentStatus, key: str) -> None:
        status = environment.get(key)
        if status is None:
            return
        if any(item.key == status.key for item in blocking_dependencies):
            return
        blocking_dependencies.append(status)

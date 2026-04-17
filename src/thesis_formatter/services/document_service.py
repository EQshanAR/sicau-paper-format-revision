from __future__ import annotations

from pathlib import Path

from thesis_formatter.models import DocumentMap, DocumentScanResult, FormattingSpec, ProcessReport
from thesis_formatter.services.docx_fallback_service import DocxFallbackService
from thesis_formatter.services.word_com_service import WordCOMService


class DocumentProcessingService:
    def __init__(
        self,
        word_service: WordCOMService | None = None,
        fallback_service: DocxFallbackService | None = None,
    ) -> None:
        self.word_service = word_service or WordCOMService()
        self.fallback_service = fallback_service or DocxFallbackService()

    def backend_name(self) -> str:
        if self.word_service.is_available():
            return "word-com"
        if self.fallback_service.is_available():
            return "python-docx"
        return "unavailable"

    def scan_document(self, path: str | Path) -> DocumentScanResult:
        if self.word_service.is_available():
            return self.word_service.scan_document(path)
        return self.fallback_service.scan_document(path)

    def process_document(
        self,
        source_path: str | Path,
        output_path: str | Path,
        spec: FormattingSpec,
        document_map: DocumentMap | None = None,
    ) -> ProcessReport:
        suffix = Path(source_path).suffix.lower()
        if self.word_service.is_available():
            return self.word_service.process_document(source_path, output_path, spec, document_map=document_map)
        if suffix != ".docx":
            raise RuntimeError("当前环境未检测到 Word COM，无法处理 .doc 文件。")
        if self.fallback_service.is_available():
            return self.fallback_service.process_document(source_path, output_path, spec, document_map=document_map)
        raise RuntimeError("当前环境既没有 Word COM 也没有 python-docx，无法处理文档。")

    def shutdown(self) -> None:
        self.word_service.shutdown()

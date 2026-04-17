from __future__ import annotations

import os
import subprocess

from thesis_formatter.models import DependencyStatus, EnvironmentStatus
from thesis_formatter.services.document_service import DocumentProcessingService
from thesis_formatter.utils import find_pdftoppm_cmd, find_tessdata_dir, find_tesseract_cmd

try:
    import pdf2image
except ImportError:  # pragma: no cover - optional dependency
    pdf2image = None

try:
    import pytesseract
except ImportError:  # pragma: no cover - optional dependency
    pytesseract = None


class EnvironmentService:
    def __init__(self, document_service: DocumentProcessingService | None = None) -> None:
        self.document_service = document_service or DocumentProcessingService()

    def collect(self) -> EnvironmentStatus:
        backend_name = self.document_service.backend_name()
        dependencies = [
            self._word_status(),
            self._docx_status(),
            self._tesseract_status(),
            self._poppler_status(),
            self._ocr_language_status(),
        ]
        return EnvironmentStatus(backend_name=backend_name, dependencies=dependencies)

    def _word_status(self) -> DependencyStatus:
        ready = self.document_service.word_service.is_available()
        detail = "Word COM is ready for DOC conversion and high-fidelity formatting." if ready else "Word COM is unavailable."
        return DependencyStatus(
            key="word_com",
            label="Word COM",
            ready=ready,
            detail=detail,
            install_url="https://support.microsoft.com/office/download-and-install-or-reinstall-microsoft-365-or-office-4414eaaf-0478-48be-9c42-23adc4716658",
            install_label="Install Microsoft Word",
        )

    def _docx_status(self) -> DependencyStatus:
        ready = self.document_service.fallback_service.is_available()
        detail = "python-docx fallback is available." if ready else "python-docx fallback is unavailable."
        return DependencyStatus(
            key="python_docx",
            label="python-docx",
            ready=ready,
            detail=detail,
        )

    def _tesseract_status(self) -> DependencyStatus:
        executable = find_tesseract_cmd()
        ready = bool(pytesseract) and bool(executable)
        detail = "Tesseract OCR is available for image and scanned PDF rules." if ready else "Tesseract OCR is unavailable."
        return DependencyStatus(
            key="tesseract",
            label="Tesseract OCR",
            ready=ready,
            detail=detail,
            path=executable,
            install_url="https://github.com/UB-Mannheim/tesseract/wiki",
            install_label="Install Tesseract OCR",
        )

    def _poppler_status(self) -> DependencyStatus:
        executable = find_pdftoppm_cmd()
        ready = bool(pdf2image) and bool(executable)
        detail = "Poppler is available for scanned PDF rendering." if ready else "Poppler is unavailable."
        return DependencyStatus(
            key="poppler",
            label="Poppler",
            ready=ready,
            detail=detail,
            path=executable,
            install_url="https://github.com/oschwartz10612/poppler-windows/releases",
            install_label="Install Poppler",
        )

    def _ocr_language_status(self) -> DependencyStatus:
        tesseract = find_tesseract_cmd()
        if not tesseract:
            return DependencyStatus(
                key="ocr_languages",
                label="OCR languages",
                ready=False,
                detail="Tesseract is not available, so OCR languages cannot be checked.",
            )

        try:
            env = os.environ.copy()
            tessdata_dir = find_tessdata_dir()
            if tessdata_dir:
                env["TESSDATA_PREFIX"] = tessdata_dir
            output = subprocess.run(
                [tesseract, "--list-langs"],
                check=True,
                capture_output=True,
                text=True,
                env=env,
            ).stdout
            lowered = output.lower()
            has_english = "eng" in lowered
            has_chinese = "chi_sim" in lowered
            ready = has_english and has_chinese
            if ready:
                detail = "OCR languages include eng and chi_sim."
            else:
                detail = "OCR languages are incomplete; eng and chi_sim are recommended."
            return DependencyStatus(
                key="ocr_languages",
                label="OCR languages",
                ready=ready,
                detail=detail,
            )
        except Exception as exc:  # pragma: no cover - runtime dependent
            return DependencyStatus(
                key="ocr_languages",
                label="OCR languages",
                ready=False,
                detail=f"Failed to inspect OCR languages: {exc}",
            )

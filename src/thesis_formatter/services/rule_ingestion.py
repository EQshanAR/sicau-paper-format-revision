from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
import re
import shutil
import zipfile
from xml.etree import ElementTree

from pypdf import PdfReader
from PIL import Image

from thesis_formatter.models import RuleIngestionResult
from thesis_formatter.utils import find_pdftoppm_cmd, find_tessdata_dir, find_tesseract_cmd

try:
    import pytesseract
except ImportError:  # pragma: no cover - optional dependency
    pytesseract = None

try:
    from docx import Document
except ImportError:  # pragma: no cover - optional dependency
    Document = None

try:
    from pdf2image import convert_from_path
except ImportError:  # pragma: no cover - optional dependency
    convert_from_path = None


TEXT_EXTENSIONS = {".txt", ".md", ".markdown"}
IMAGE_EXTENSIONS = {".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff"}


@dataclass
class OCRSettings:
    enable_ocr: bool = True


class RuleIngestionService:
    def __init__(self, ocr_settings: OCRSettings | None = None) -> None:
        self.ocr_settings = ocr_settings or OCRSettings()

    def ingest_text(self, text: str) -> RuleIngestionResult:
        cleaned = text.strip()
        warnings: list[str] = []
        if not cleaned:
            warnings.append("未输入规则文本。")
        return RuleIngestionResult(source_type="text", source_path=None, extracted_text=cleaned, warnings=warnings)

    def ingest_file(self, path: str | Path) -> RuleIngestionResult:
        file_path = Path(path)
        suffix = file_path.suffix.lower()
        if suffix in TEXT_EXTENSIONS:
            return self._ingest_text_file(file_path)
        if suffix == ".docx":
            return self._ingest_docx(file_path)
        if suffix == ".pdf":
            return self._ingest_pdf(file_path)
        if suffix in IMAGE_EXTENSIONS:
            return self._ingest_image(file_path)
        return RuleIngestionResult(
            source_type="unsupported",
            source_path=str(file_path),
            extracted_text="",
            warnings=[f"暂不支持的规则文件类型: {suffix or '无扩展名'}"],
        )

    def _ingest_text_file(self, path: Path) -> RuleIngestionResult:
        warnings: list[str] = []
        content = ""
        for encoding in ("utf-8", "utf-8-sig", "gb18030", "gbk"):
            try:
                content = path.read_text(encoding=encoding)
                break
            except UnicodeDecodeError:
                continue
        if not content:
            warnings.append("文本文件无法解析，建议改用 UTF-8 编码。")
        return RuleIngestionResult(
            source_type="text-file",
            source_path=str(path),
            extracted_text=content.strip(),
            warnings=warnings,
        )

    def _ingest_docx(self, path: Path) -> RuleIngestionResult:
        if Document is not None:
            try:
                doc = Document(str(path))
                text = "\n".join(paragraph.text for paragraph in doc.paragraphs if paragraph.text.strip())
                return RuleIngestionResult(source_type="docx", source_path=str(path), extracted_text=text.strip())
            except Exception as exc:  # pragma: no cover - library error path
                return RuleIngestionResult(
                    source_type="docx",
                    source_path=str(path),
                    extracted_text="",
                    warnings=[f"DOCX 解析失败: {exc}"],
                )

        try:
            with zipfile.ZipFile(path) as archive:
                document_xml = archive.read("word/document.xml")
            root = ElementTree.fromstring(document_xml)
            text = "\n".join(
                node.text.strip()
                for node in root.iter()
                if node.tag.endswith("}t") and node.text and node.text.strip()
            )
            return RuleIngestionResult(source_type="docx", source_path=str(path), extracted_text=text)
        except Exception as exc:  # pragma: no cover - fallback error path
            return RuleIngestionResult(
                source_type="docx",
                source_path=str(path),
                extracted_text="",
                warnings=[f"DOCX 解析失败: {exc}"],
            )

    def _ingest_pdf(self, path: Path) -> RuleIngestionResult:
        warnings: list[str] = []
        notes: list[str] = []
        text_chunks: list[str] = []
        try:
            reader = PdfReader(str(path))
            for page in reader.pages:
                extracted = page.extract_text() or ""
                if extracted.strip():
                    text_chunks.append(extracted.strip())
        except Exception as exc:
            warnings.append(f"PDF 文本提取失败: {exc}")

        extracted_text = "\n".join(text_chunks).strip()
        if extracted_text:
            notes.append("已使用 PDF 文本层提取规则内容。")
        elif self.ocr_settings.enable_ocr:
            ocr_text, ocr_warnings = self._ocr_pdf(path)
            extracted_text = ocr_text
            warnings.extend(ocr_warnings)
            if extracted_text:
                notes.append("PDF 无可复制文本，已尝试 OCR 提取。")
        else:
            warnings.append("PDF 无可复制文本，且 OCR 未启用。")

        return RuleIngestionResult(
            source_type="pdf",
            source_path=str(path),
            extracted_text=extracted_text,
            warnings=warnings,
            notes=notes,
        )

    def _ingest_image(self, path: Path) -> RuleIngestionResult:
        text, warnings = self._ocr_image(path)
        notes = ["已尝试从图片中识别规则内容。"] if text else []
        return RuleIngestionResult(
            source_type="image",
            source_path=str(path),
            extracted_text=text,
            warnings=warnings,
            notes=notes,
        )

    def _ocr_pdf(self, path: Path) -> tuple[str, list[str]]:
        warnings: list[str] = []
        if convert_from_path is None:
            return "", ["未安装 pdf2image，无法对扫描 PDF 做 OCR。"]
        poppler_binary = find_pdftoppm_cmd()
        poppler_path = str(Path(poppler_binary).parent) if poppler_binary else None
        images = convert_from_path(str(path), dpi=180, poppler_path=poppler_path)
        texts: list[str] = []
        for image in images:
            image_text, image_warnings = self._ocr_image_object(image)
            warnings.extend(image_warnings)
            if image_text:
                texts.append(image_text)
        if not texts and not warnings:
            warnings.append("扫描 PDF OCR 未提取到可用文本。")
        return "\n".join(texts).strip(), warnings

    def _ocr_image(self, path: Path) -> tuple[str, list[str]]:
        with Image.open(path) as image:
            return self._ocr_image_object(image)

    def _ocr_image_object(self, image: Image.Image) -> tuple[str, list[str]]:
        if pytesseract is None:
            return "", ["未安装 pytesseract，无法进行本地 OCR。"]
        tesseract_binary = find_tesseract_cmd()
        if tesseract_binary is None:
            return "", ["未检测到 tesseract.exe，无法进行本地 OCR。"]
        try:
            pytesseract.pytesseract.tesseract_cmd = tesseract_binary
            tessdata_dir = find_tessdata_dir()
            config = f'--tessdata-dir "{tessdata_dir}"' if tessdata_dir else ""
            text = pytesseract.image_to_string(image, lang="chi_sim+eng", config=config)
            cleaned = self._normalize_ocr_text(text)
            if not cleaned:
                return "", ["OCR 未提取到可用文本。"]
            return cleaned, []
        except Exception as exc:  # pragma: no cover - external dependency error
            return "", [f"OCR 处理失败: {exc}"]

    @staticmethod
    def _normalize_ocr_text(text: str) -> str:
        text = text.replace("\x0c", "")
        text = re.sub(r"[ \t]+", " ", text)
        text = re.sub(r"\n{3,}", "\n\n", text)
        return text.strip()

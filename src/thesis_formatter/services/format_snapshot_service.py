from __future__ import annotations

from pathlib import Path
from typing import Any

from docx import Document
from docx.enum.text import WD_LINE_SPACING


FORMAT_SNAPSHOT_SCHEMA_VERSION = "format-snapshot-v1"
WORD_COM_FAILURE_WARNING = "Word COM snapshot failed; fell back to OOXML: {error}"


class WordComUnavailable(RuntimeError):
    """Raised when pywin32 is not installed in the current environment."""


class FormatSnapshotService:
    def __init__(self, prefer_word_com: bool = True) -> None:
        self.prefer_word_com = prefer_word_com

    def snapshot_docx(self, path: str | Path) -> dict[str, object]:
        source = Path(path)
        warnings: list[str] = []

        if self.prefer_word_com:
            try:
                return self._snapshot_with_word_com(source)
            except WordComUnavailable:
                pass
            except Exception as exc:
                warnings.append(WORD_COM_FAILURE_WARNING.format(error=exc))

        snapshot = self._snapshot_with_ooxml(source)
        snapshot["warnings"] = warnings
        return snapshot

    def _snapshot_with_ooxml(self, source: Path) -> dict[str, object]:
        document = Document(str(source))
        paragraphs: list[dict[str, object]] = []
        section_index = 1
        sections = [
            self._section_payload(
                index=index,
                margins_cm={
                    "top": self._length_to_cm(section.top_margin),
                    "bottom": self._length_to_cm(section.bottom_margin),
                    "left": self._length_to_cm(section.left_margin),
                    "right": self._length_to_cm(section.right_margin),
                },
            )
            for index, section in enumerate(document.sections, start=1)
        ]

        for index, paragraph in enumerate(document.paragraphs, start=1):
            paragraphs.append(
                self._paragraph_payload(
                    index=index,
                    text=paragraph.text,
                    style_name=self._ooxml_style_name(paragraph),
                    font_name=self._ooxml_font_name(paragraph),
                    font_size_pt=self._ooxml_font_size_pt(paragraph),
                    bold=self._ooxml_bold(paragraph),
                    alignment=self._ooxml_alignment(paragraph),
                    first_line_chars=self._ooxml_first_line_chars(paragraph),
                    left_indent_pt=self._ooxml_left_indent_pt(paragraph),
                    line_spacing=self._ooxml_line_spacing(paragraph),
                    space_before_pt=self._ooxml_space_before_pt(paragraph),
                    space_after_pt=self._ooxml_space_after_pt(paragraph),
                    section_index=section_index,
                )
            )
            if self._paragraph_ends_section(paragraph):
                section_index += 1

        return {
            "schema_version": FORMAT_SNAPSHOT_SCHEMA_VERSION,
            "source_path": str(source),
            "backend": "ooxml",
            "paragraphs": paragraphs,
            "sections": sections,
            "warnings": [],
        }

    def _snapshot_with_word_com(self, source: Path) -> dict[str, object]:
        word = None
        document = None
        pythoncom = None
        co_initialized = False

        try:
            try:
                import pythoncom as pythoncom_module
                import win32com.client
            except ImportError as exc:
                raise WordComUnavailable(str(exc)) from exc

            pythoncom = pythoncom_module
            pythoncom.CoInitialize()
            co_initialized = True

            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            document = word.Documents.Open(
                str(source.resolve()),
                ReadOnly=True,
                AddToRecentFiles=False,
                ConfirmConversions=False,
            )

            paragraphs = [
                self._com_paragraph_payload(document.Paragraphs(index), index)
                for index in range(1, document.Paragraphs.Count + 1)
            ]
            sections = [
                self._com_section_payload(document.Sections(index), index)
                for index in range(1, document.Sections.Count + 1)
            ]
            return {
                "schema_version": FORMAT_SNAPSHOT_SCHEMA_VERSION,
                "source_path": str(source),
                "backend": "word-com",
                "paragraphs": paragraphs,
                "sections": sections,
                "warnings": [],
            }
        finally:
            if document is not None:
                try:
                    document.Close(False)
                except Exception:
                    pass
            if word is not None:
                try:
                    word.Quit()
                except Exception:
                    pass
            if co_initialized and pythoncom is not None:
                try:
                    pythoncom.CoUninitialize()
                except Exception:
                    pass

    def _com_paragraph_payload(self, paragraph: Any, index: int) -> dict[str, object]:
        paragraph_format = paragraph.Format
        font = paragraph.Range.Font
        line_spacing_rule = self._none_if_undefined(self._safe_get(paragraph_format, "LineSpacingRule"))
        line_spacing = self._none_if_undefined(self._safe_get(paragraph_format, "LineSpacing"))
        return self._paragraph_payload(
            index=index,
            text=self._clean_com_text(paragraph.Range.Text),
            style_name=self._com_style_name(paragraph),
            font_name=self._none_if_undefined(self._safe_get(font, "Name")),
            font_name_ascii=self._none_if_undefined(self._safe_get(font, "NameAscii")),
            font_name_far_east=self._none_if_undefined(self._safe_get(font, "NameFarEast")),
            font_size_pt=self._none_if_undefined(self._safe_get(font, "Size")),
            bold=self._com_bool(self._safe_get(font, "Bold")),
            color=self._none_if_undefined(self._safe_get(font, "Color")),
            alignment=self._alignment_name(self._safe_get(paragraph_format, "Alignment")),
            first_line_chars=self._none_if_undefined(
                self._safe_get(paragraph_format, "CharacterUnitFirstLineIndent")
            ),
            left_indent_pt=self._none_if_undefined(self._safe_get(paragraph_format, "LeftIndent")),
            line_spacing=self._normalize_line_spacing(line_spacing_rule, line_spacing),
            line_spacing_rule=line_spacing_rule,
            space_before_pt=self._none_if_undefined(self._safe_get(paragraph_format, "SpaceBefore")),
            space_after_pt=self._none_if_undefined(self._safe_get(paragraph_format, "SpaceAfter")),
            section_index=self._com_section_index(paragraph),
        )

    def _com_section_payload(self, section: Any, index: int) -> dict[str, object]:
        page_setup = section.PageSetup
        return self._section_payload(
            index=index,
            margins_cm={
                "top": self._points_to_cm(self._safe_get(page_setup, "TopMargin")),
                "bottom": self._points_to_cm(self._safe_get(page_setup, "BottomMargin")),
                "left": self._points_to_cm(self._safe_get(page_setup, "LeftMargin")),
                "right": self._points_to_cm(self._safe_get(page_setup, "RightMargin")),
            },
        )

    @staticmethod
    def _paragraph_payload(
        *,
        index: int,
        text: str,
        style_name: str | None,
        section_index: int,
        font_name: object = None,
        font_name_ascii: object = None,
        font_name_far_east: object = None,
        font_size_pt: object = None,
        bold: object = None,
        color: object = None,
        alignment: object = None,
        first_line_chars: object = None,
        left_indent_pt: object = None,
        line_spacing: object = None,
        line_spacing_rule: object = None,
        space_before_pt: object = None,
        space_after_pt: object = None,
    ) -> dict[str, object]:
        return {
            "index": index,
            "text": text,
            "style_name": style_name,
            "font_name": font_name,
            "font_name_ascii": font_name_ascii,
            "font_name_far_east": font_name_far_east,
            "font_size_pt": font_size_pt,
            "bold": bold,
            "color": color,
            "alignment": alignment,
            "first_line_chars": first_line_chars,
            "left_indent_pt": left_indent_pt,
            "line_spacing": line_spacing,
            "line_spacing_rule": line_spacing_rule,
            "space_before_pt": space_before_pt,
            "space_after_pt": space_after_pt,
            "section_index": section_index,
        }

    @staticmethod
    def _section_payload(*, index: int, margins_cm: dict[str, object]) -> dict[str, object]:
        return {
            "index": index,
            "page_setup": {
                "margins_cm": margins_cm,
            },
        }

    @staticmethod
    def _ooxml_style_name(paragraph: Any) -> str | None:
        if paragraph.style is None:
            return None
        return paragraph.style.name

    @staticmethod
    def _ooxml_font_name(paragraph: Any) -> str | None:
        run = FormatSnapshotService._first_run(paragraph)
        if run is None:
            return None
        return run.font.name

    @staticmethod
    def _ooxml_font_size_pt(paragraph: Any) -> float | None:
        run = FormatSnapshotService._first_run(paragraph)
        if run is None or run.font.size is None:
            return None
        return float(run.font.size.pt)

    @staticmethod
    def _ooxml_bold(paragraph: Any) -> bool | None:
        run = FormatSnapshotService._first_run(paragraph)
        if run is None:
            return None
        return run.font.bold

    @staticmethod
    def _ooxml_alignment(paragraph: Any) -> str | None:
        if paragraph.alignment is None:
            return None
        value = paragraph.alignment
        return {
            0: "left",
            1: "center",
            2: "right",
            3: "justify",
        }.get(int(value), str(value))

    @staticmethod
    def _ooxml_first_line_chars(paragraph: Any) -> float | None:
        indent = paragraph.paragraph_format.first_line_indent
        if indent is None:
            return None
        return round(float(indent.pt) / 10, 2)

    @staticmethod
    def _ooxml_left_indent_pt(paragraph: Any) -> float | None:
        indent = paragraph.paragraph_format.left_indent
        if indent is None:
            return None
        return float(indent.pt)

    @staticmethod
    def _ooxml_line_spacing(paragraph: Any) -> object:
        line_spacing = paragraph.paragraph_format.line_spacing
        if line_spacing is None:
            return None
        if paragraph.paragraph_format.line_spacing_rule == WD_LINE_SPACING.EXACTLY:
            return float(line_spacing.pt)
        if isinstance(line_spacing, (int, float)) and float(line_spacing) > 3:
            return f"multiple:{float(line_spacing)}"
        return line_spacing

    @staticmethod
    def _ooxml_space_before_pt(paragraph: Any) -> float | None:
        value = paragraph.paragraph_format.space_before
        if value is None:
            return None
        return float(value.pt)

    @staticmethod
    def _ooxml_space_after_pt(paragraph: Any) -> float | None:
        value = paragraph.paragraph_format.space_after
        if value is None:
            return None
        return float(value.pt)

    @staticmethod
    def _first_run(paragraph: Any) -> Any | None:
        if not paragraph.runs:
            return None
        return paragraph.runs[0]

    @staticmethod
    def _paragraph_ends_section(paragraph: Any) -> bool:
        paragraph_properties = paragraph._p.pPr
        return paragraph_properties is not None and getattr(paragraph_properties, "sectPr", None) is not None

    @staticmethod
    def _clean_com_text(text: str) -> str:
        return text.rstrip("\r\x07")

    @staticmethod
    def _com_style_name(paragraph: Any) -> str | None:
        style = paragraph.Style
        name = getattr(style, "NameLocal", None) or getattr(style, "Name", None)
        return FormatSnapshotService._none_if_undefined(name)

    @staticmethod
    def _com_section_index(paragraph: Any) -> int:
        section_index = FormatSnapshotService._safe_call(paragraph.Range.Information, 2)
        normalized = FormatSnapshotService._none_if_undefined(section_index)
        if normalized is None:
            return 1
        return int(normalized)

    @staticmethod
    def _safe_get(obj: Any, name: str) -> object:
        try:
            return getattr(obj, name)
        except Exception:
            return None

    @staticmethod
    def _safe_call(func: Any, *args: object) -> object:
        try:
            return func(*args)
        except Exception:
            return None

    @staticmethod
    def _none_if_undefined(value: object) -> object:
        if value is None:
            return None
        if isinstance(value, str):
            return value or None
        if isinstance(value, (int, float)) and value in {9999998, 9999999, -9999999}:
            return None
        return value

    @staticmethod
    def _normalize_line_spacing(line_spacing_rule: object, line_spacing: object) -> object:
        rule = FormatSnapshotService._none_if_undefined(line_spacing_rule)
        spacing = FormatSnapshotService._none_if_undefined(line_spacing)
        try:
            rule_number = int(rule) if rule is not None else None
        except (TypeError, ValueError):
            rule_number = None

        if rule_number == 0:
            return 1.0
        if rule_number == 1:
            return 1.5
        if rule_number == 2:
            return 2.0
        return spacing

    @staticmethod
    def _length_to_cm(value: object) -> float | None:
        if value is None:
            return None
        cm_value = getattr(value, "cm", None)
        if cm_value is None:
            return None
        return round(float(cm_value), 2)

    @staticmethod
    def _points_to_cm(value: object) -> float | None:
        value = FormatSnapshotService._none_if_undefined(value)
        if value is None:
            return None
        try:
            return round(float(value) / 28.3464566929, 2)
        except (TypeError, ValueError):
            return None

    @staticmethod
    def _com_bool(value: object) -> bool | None:
        value = FormatSnapshotService._none_if_undefined(value)
        if value is None:
            return None
        try:
            numeric = int(value)
        except (TypeError, ValueError):
            return None
        if numeric == 0:
            return False
        if numeric in {-1, 1}:
            return True
        return None

    @staticmethod
    def _alignment_name(value: object) -> str | None:
        value = FormatSnapshotService._none_if_undefined(value)
        if value is None:
            return None
        alignment_by_code = {
            0: "left",
            1: "center",
            2: "right",
            3: "justify",
            4: "distribute",
            5: "justify-medium",
            7: "justify-high",
            8: "justify-low",
            9: "thai-justify",
        }
        try:
            return alignment_by_code.get(int(value), str(value))
        except (TypeError, ValueError):
            return str(value)

from __future__ import annotations

from pathlib import Path
import re
import shutil
from typing import Any

from docx import Document
from docx.enum.text import WD_ALIGN_PARAGRAPH, WD_LINE_SPACING
from docx.oxml.ns import qn
from docx.shared import Cm, Pt


FORMAT_CHANGES_SCHEMA_VERSION = "format-changes-v1"

_PARAGRAPH_LOCATION = re.compile(r"^paragraph\s+(\d+)$", re.IGNORECASE)
_SECTION_LOCATION = re.compile(r"^section\s+(\d+)$", re.IGNORECASE)
_CM_TO_POINTS = 28.3464566929


class FormatPatchApplyService:
    def __init__(self, prefer_word_com: bool = True) -> None:
        self.prefer_word_com = prefer_word_com

    def apply_patches(
        self,
        source_path: str | Path,
        output_path: str | Path,
        patch_plan: dict[str, object],
    ) -> dict[str, object]:
        source = Path(source_path)
        output = Path(output_path)
        if source.resolve() == output.resolve():
            raise ValueError("output_path must be different from source_path")
        if output.exists():
            raise ValueError(f"output_path already exists: {output}")

        output.parent.mkdir(parents=True, exist_ok=True)
        shutil.copy2(source, output)

        patches = self._auto_fixable_items(patch_plan)
        warnings: list[str] = []
        if self.prefer_word_com:
            try:
                changes = self._apply_with_word_com(output, patches)
                return self._changes_payload(source, output, "word-com", changes, warnings)
            except Exception as exc:
                warnings.append(f"Word COM patching failed; fell back to python-docx: {exc}")
                shutil.copy2(source, output)

        changes = self._apply_with_python_docx(output, patches)
        return self._changes_payload(source, output, "python-docx", changes, warnings)

    def render_changes_markdown(self, changes: dict[str, object]) -> str:
        summary = changes.get("summary") if isinstance(changes.get("summary"), dict) else {}
        rows = [
            "| Rule ID | Location | Property | Before | After | Status | Reason |",
            "| --- | --- | --- | --- | --- | --- | --- |",
        ]
        for item in self._change_items(changes):
            rows.append(
                "| {rule_id} | {location} | {property_name} | {before} | {after} | {status} | {reason} |".format(
                    rule_id=self._markdown_cell(item.get("rule_id")),
                    location=self._markdown_cell(item.get("location")),
                    property_name=self._markdown_cell(item.get("property")),
                    before=self._markdown_cell(item.get("before")),
                    after=self._markdown_cell(item.get("after")),
                    status=self._markdown_cell(item.get("status")),
                    reason=self._markdown_cell(item.get("reason")),
                )
            )

        return "\n".join(
            [
                "# Format Patch Changes",
                "",
                f"Requested: {summary.get('requested', 0)}",
                f"Applied: {summary.get('applied', 0)}",
                f"Skipped: {summary.get('skipped', 0)}",
                "",
                *rows,
                "",
            ]
        )

    def _apply_with_python_docx(self, output: Path, patches: list[dict[str, Any]]) -> list[dict[str, object]]:
        document = Document(str(output))
        changes: list[dict[str, object]] = []

        for patch in patches:
            property_name = self._text(patch.get("property"))
            expected = patch.get("expected")
            location = self._text(patch.get("location"))
            paragraph_index = self._parse_location(location, _PARAGRAPH_LOCATION)
            section_index = self._parse_location(location, _SECTION_LOCATION)

            if paragraph_index is not None:
                if paragraph_index < 1 or paragraph_index > len(document.paragraphs):
                    changes.append(self._skipped_change(patch, "paragraph_not_found"))
                    continue
                paragraph = document.paragraphs[paragraph_index - 1]
                before = self._docx_paragraph_value(paragraph, property_name)
                applied = self._apply_docx_paragraph_property(paragraph, property_name, expected)
                changes.append(self._result_change(patch, before, expected, applied))
                continue

            if section_index is not None:
                if section_index < 1 or section_index > len(document.sections):
                    changes.append(self._skipped_change(patch, "section_not_found"))
                    continue
                section = document.sections[section_index - 1]
                before = self._docx_section_margin_value(section, property_name)
                applied = self._apply_docx_section_margin(section, property_name, expected)
                changes.append(self._result_change(patch, before, expected, applied))
                continue

            changes.append(self._skipped_change(patch, "imprecise_location"))

        document.save(str(output))
        return changes

    def _apply_with_word_com(self, output: Path, patches: list[dict[str, Any]]) -> list[dict[str, object]]:
        import pythoncom
        import win32com.client

        pythoncom.CoInitialize()
        word = None
        document = None
        try:
            word = win32com.client.DispatchEx("Word.Application")
            word.Visible = False
            word.DisplayAlerts = 0
            document = word.Documents.Open(str(output.resolve()), ReadOnly=False, AddToRecentFiles=False)
            changes: list[dict[str, object]] = []

            for patch in patches:
                property_name = self._text(patch.get("property"))
                expected = patch.get("expected")
                location = self._text(patch.get("location"))
                paragraph_index = self._parse_location(location, _PARAGRAPH_LOCATION)
                section_index = self._parse_location(location, _SECTION_LOCATION)

                if paragraph_index is not None:
                    if paragraph_index < 1 or paragraph_index > document.Paragraphs.Count:
                        changes.append(self._skipped_change(patch, "paragraph_not_found"))
                        continue
                    paragraph = document.Paragraphs(paragraph_index)
                    before = self._com_paragraph_value(paragraph, property_name)
                    applied = self._apply_com_paragraph_property(paragraph, property_name, expected)
                    changes.append(self._result_change(patch, before, expected, applied))
                    continue

                if section_index is not None:
                    if section_index < 1 or section_index > document.Sections.Count:
                        changes.append(self._skipped_change(patch, "section_not_found"))
                        continue
                    section = document.Sections(section_index)
                    before = self._com_section_margin_value(section, property_name)
                    applied = self._apply_com_section_margin(section, property_name, expected)
                    changes.append(self._result_change(patch, before, expected, applied))
                    continue

                changes.append(self._skipped_change(patch, "imprecise_location"))

            document.Save()
            return changes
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
            pythoncom.CoUninitialize()

    @staticmethod
    def _apply_docx_paragraph_property(paragraph: Any, property_name: str, expected: object) -> bool:
        paragraph_format = paragraph.paragraph_format
        runs = list(paragraph.runs)
        if not runs:
            runs = [paragraph.add_run("")]

        if property_name in {"font_name", "font_name_ascii"}:
            for run in runs:
                run.font.name = str(expected)
            return True
        if property_name == "font_name_far_east":
            for run in runs:
                run._element.get_or_add_rPr().get_or_add_rFonts().set(qn("w:eastAsia"), str(expected))
            return True
        if property_name == "font_size_pt":
            for run in runs:
                run.font.size = Pt(float(expected))
            return True
        if property_name == "bold":
            for run in runs:
                run.font.bold = bool(expected)
            return True
        if property_name == "alignment":
            paragraph.alignment = {
                "left": WD_ALIGN_PARAGRAPH.LEFT,
                "center": WD_ALIGN_PARAGRAPH.CENTER,
                "right": WD_ALIGN_PARAGRAPH.RIGHT,
                "justify": WD_ALIGN_PARAGRAPH.JUSTIFY,
            }.get(str(expected), paragraph.alignment)
            return True
        if property_name == "line_spacing":
            value = float(expected)
            if value > 3:
                paragraph_format.line_spacing = Pt(value)
                paragraph_format.line_spacing_rule = WD_LINE_SPACING.EXACTLY
            else:
                paragraph_format.line_spacing = value
            return True
        if property_name == "space_before_pt":
            paragraph_format.space_before = Pt(float(expected))
            return True
        if property_name == "space_after_pt":
            paragraph_format.space_after = Pt(float(expected))
            return True
        if property_name == "first_line_chars":
            paragraph_format.first_line_indent = Pt(float(expected) * 10)
            return True
        if property_name == "left_indent_pt":
            paragraph_format.left_indent = Pt(float(expected))
            return True
        if property_name == "hanging_indent_chars":
            indent = float(expected) * 10
            paragraph_format.left_indent = Pt(indent)
            paragraph_format.first_line_indent = Pt(-indent)
            return True
        return False

    @staticmethod
    def _apply_docx_section_margin(section: Any, property_name: str, expected: object) -> bool:
        margin = Cm(float(expected))
        if property_name == "top":
            section.top_margin = margin
            return True
        if property_name == "bottom":
            section.bottom_margin = margin
            return True
        if property_name == "left":
            section.left_margin = margin
            return True
        if property_name == "right":
            section.right_margin = margin
            return True
        return False

    @staticmethod
    def _apply_com_paragraph_property(paragraph: Any, property_name: str, expected: object) -> bool:
        paragraph_format = paragraph.Range.ParagraphFormat
        font = paragraph.Range.Font
        if property_name == "font_name":
            font.Name = str(expected)
            return True
        if property_name == "font_name_ascii":
            font.NameAscii = str(expected)
            return True
        if property_name == "font_name_far_east":
            font.NameFarEast = str(expected)
            return True
        if property_name == "font_size_pt":
            font.Size = float(expected)
            return True
        if property_name == "bold":
            font.Bold = -1 if bool(expected) else 0
            return True
        if property_name == "alignment":
            paragraph_format.Alignment = {"left": 0, "center": 1, "right": 2, "justify": 3}.get(str(expected), 3)
            return True
        if property_name == "line_spacing":
            value = float(expected)
            if value == 1.0:
                paragraph_format.LineSpacingRule = 0
            elif value == 1.5:
                paragraph_format.LineSpacingRule = 1
            elif value == 2.0:
                paragraph_format.LineSpacingRule = 2
            else:
                paragraph_format.LineSpacingRule = 4
                paragraph_format.LineSpacing = value
            return True
        if property_name == "space_before_pt":
            paragraph_format.SpaceBefore = float(expected)
            return True
        if property_name == "space_after_pt":
            paragraph_format.SpaceAfter = float(expected)
            return True
        if property_name == "first_line_chars":
            chars = float(expected)
            paragraph_format.CharacterUnitFirstLineIndent = chars
            paragraph_format.FirstLineIndent = chars * 10
            return True
        if property_name == "left_indent_pt":
            paragraph_format.LeftIndent = float(expected)
            return True
        if property_name == "hanging_indent_chars":
            indent = float(expected) * 10
            paragraph_format.LeftIndent = indent
            paragraph_format.FirstLineIndent = -indent
            paragraph_format.CharacterUnitFirstLineIndent = 0
            return True
        return False

    @staticmethod
    def _apply_com_section_margin(section: Any, property_name: str, expected: object) -> bool:
        page_setup = section.PageSetup
        points = float(expected) * _CM_TO_POINTS
        if property_name == "top":
            page_setup.TopMargin = points
            return True
        if property_name == "bottom":
            page_setup.BottomMargin = points
            return True
        if property_name == "left":
            page_setup.LeftMargin = points
            return True
        if property_name == "right":
            page_setup.RightMargin = points
            return True
        return False

    @staticmethod
    def _docx_paragraph_value(paragraph: Any, property_name: str) -> object:
        paragraph_format = paragraph.paragraph_format
        runs = list(paragraph.runs)
        first_run = runs[0] if runs else None
        if property_name in {"font_name", "font_name_ascii"} and first_run is not None:
            return first_run.font.name
        if property_name == "font_size_pt" and first_run is not None and first_run.font.size is not None:
            return first_run.font.size.pt
        if property_name == "bold" and first_run is not None:
            return first_run.font.bold
        if property_name == "alignment":
            return str(paragraph.alignment)
        if property_name == "line_spacing":
            return paragraph_format.line_spacing
        if property_name == "space_before_pt" and paragraph_format.space_before is not None:
            return paragraph_format.space_before.pt
        if property_name == "space_after_pt" and paragraph_format.space_after is not None:
            return paragraph_format.space_after.pt
        if property_name == "first_line_chars" and paragraph_format.first_line_indent is not None:
            return paragraph_format.first_line_indent.pt / 10
        if property_name == "left_indent_pt" and paragraph_format.left_indent is not None:
            return paragraph_format.left_indent.pt
        return None

    @staticmethod
    def _docx_section_margin_value(section: Any, property_name: str) -> object:
        margin = {
            "top": section.top_margin,
            "bottom": section.bottom_margin,
            "left": section.left_margin,
            "right": section.right_margin,
        }.get(property_name)
        if margin is None:
            return None
        return round(float(margin.cm), 2)

    @staticmethod
    def _com_paragraph_value(paragraph: Any, property_name: str) -> object:
        paragraph_format = paragraph.Range.ParagraphFormat
        font = paragraph.Range.Font
        if property_name == "font_name":
            return getattr(font, "Name", None)
        if property_name == "font_name_ascii":
            return getattr(font, "NameAscii", None)
        if property_name == "font_name_far_east":
            return getattr(font, "NameFarEast", None)
        if property_name == "font_size_pt":
            return getattr(font, "Size", None)
        if property_name == "bold":
            return bool(getattr(font, "Bold", 0))
        if property_name == "alignment":
            return getattr(paragraph_format, "Alignment", None)
        if property_name == "line_spacing":
            return getattr(paragraph_format, "LineSpacing", None)
        if property_name == "space_before_pt":
            return getattr(paragraph_format, "SpaceBefore", None)
        if property_name == "space_after_pt":
            return getattr(paragraph_format, "SpaceAfter", None)
        if property_name == "first_line_chars":
            return getattr(paragraph_format, "CharacterUnitFirstLineIndent", None)
        if property_name == "left_indent_pt":
            return getattr(paragraph_format, "LeftIndent", None)
        return None

    @staticmethod
    def _com_section_margin_value(section: Any, property_name: str) -> object:
        value = {
            "top": section.PageSetup.TopMargin,
            "bottom": section.PageSetup.BottomMargin,
            "left": section.PageSetup.LeftMargin,
            "right": section.PageSetup.RightMargin,
        }.get(property_name)
        if value is None:
            return None
        return round(float(value) / _CM_TO_POINTS, 2)

    @staticmethod
    def _changes_payload(
        source: Path,
        output: Path,
        backend: str,
        changes: list[dict[str, object]],
        warnings: list[str],
    ) -> dict[str, object]:
        applied = sum(1 for change in changes if change.get("status") == "applied")
        skipped = sum(1 for change in changes if change.get("status") == "skipped")
        return {
            "schema_version": FORMAT_CHANGES_SCHEMA_VERSION,
            "source_path": str(source),
            "output_path": str(output),
            "backend": backend,
            "summary": {"requested": len(changes), "applied": applied, "skipped": skipped},
            "changes": changes,
            "warnings": warnings,
        }

    @staticmethod
    def _result_change(patch: dict[str, Any], before: object, expected: object, applied: bool) -> dict[str, object]:
        if not applied:
            return FormatPatchApplyService._skipped_change(patch, "unsupported_property", before=before)
        return {
            "rule_id": FormatPatchApplyService._text(patch.get("rule_id")),
            "location": FormatPatchApplyService._text(patch.get("location")),
            "property": FormatPatchApplyService._text(patch.get("property")),
            "before": before,
            "after": expected,
            "status": "applied",
            "reason": "safe_format_property",
        }

    @staticmethod
    def _skipped_change(patch: dict[str, Any], reason: str, before: object = None) -> dict[str, object]:
        return {
            "rule_id": FormatPatchApplyService._text(patch.get("rule_id")),
            "location": FormatPatchApplyService._text(patch.get("location")),
            "property": FormatPatchApplyService._text(patch.get("property")),
            "before": before,
            "after": patch.get("expected"),
            "status": "skipped",
            "reason": reason,
        }

    @staticmethod
    def _auto_fixable_items(patch_plan: dict[str, object]) -> list[dict[str, Any]]:
        items = patch_plan.get("auto_fixable")
        if not isinstance(items, list):
            return []
        return [item for item in items if isinstance(item, dict)]

    @staticmethod
    def _change_items(changes: dict[str, object]) -> list[dict[str, Any]]:
        items = changes.get("changes")
        if not isinstance(items, list):
            return []
        return [item for item in items if isinstance(item, dict)]

    @staticmethod
    def _parse_location(location: str, pattern: re.Pattern[str]) -> int | None:
        match = pattern.match(location.strip())
        if not match:
            return None
        return int(match.group(1))

    @staticmethod
    def _text(value: object) -> str:
        if value is None:
            return ""
        return str(value)

    @staticmethod
    def _markdown_cell(value: object) -> str:
        return FormatPatchApplyService._text(value).replace("|", "\\|").replace("\n", "<br>")


__all__ = ["FORMAT_CHANGES_SCHEMA_VERSION", "FormatPatchApplyService"]

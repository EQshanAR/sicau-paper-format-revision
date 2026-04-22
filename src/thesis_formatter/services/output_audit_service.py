from __future__ import annotations

from dataclasses import dataclass
from pathlib import Path
from xml.etree import ElementTree as ET
from zipfile import ZipFile


@dataclass(frozen=True)
class ParagraphAuditRecord:
    index: int
    text: str
    has_sectpr: bool


class OutputAuditService:
    def audit_docx(self, path: str | Path) -> list[str]:
        records = self._read_records(Path(path))
        findings: list[str] = []
        positions = {record.text: record for record in records if record.text in {"目录", "摘要", "Abstract"}}
        toc = positions.get("目录")
        abstract = positions.get("摘要")
        english = positions.get("Abstract")

        if toc is not None and abstract is not None and not self._has_boundary_between(records, toc, abstract):
            findings.append("目录与中文摘要未形成独立分节，可能导致目录尾页与摘要混页。")

        if abstract is not None and english is not None and not self._has_boundary_between(records, abstract, english):
            findings.append("中文摘要与英文摘要未形成独立分节，可能导致摘要页码体系错误。")

        return findings

    def _read_records(self, path: Path) -> list[ParagraphAuditRecord]:
        namespace = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
        ns = {"w": namespace}
        with ZipFile(path) as zf:
            root = ET.fromstring(zf.read("word/document.xml"))

        records: list[ParagraphAuditRecord] = []
        for index, paragraph in enumerate(root.findall(".//w:body/w:p", ns), start=1):
            text = self._paragraph_text(paragraph, ns).strip()
            ppr = paragraph.find("w:pPr", ns)
            has_sectpr = ppr is not None and ppr.find("w:sectPr", ns) is not None
            records.append(ParagraphAuditRecord(index=index, text=text, has_sectpr=has_sectpr))
        return records

    @staticmethod
    def _has_boundary_between(
        records: list[ParagraphAuditRecord],
        previous: ParagraphAuditRecord,
        following: ParagraphAuditRecord,
    ) -> bool:
        if previous.has_sectpr:
            return True
        return any(previous.index < item.index < following.index and item.has_sectpr for item in records)

    @staticmethod
    def _paragraph_text(paragraph: ET.Element, ns: dict[str, str]) -> str:
        parts: list[str] = []
        for run in paragraph.findall("w:r", ns):
            for child in list(run):
                local_name = child.tag.rsplit("}", 1)[-1]
                if local_name == "t":
                    parts.append(child.text or "")
                elif local_name == "tab":
                    parts.append("\t")
        return "".join(parts)

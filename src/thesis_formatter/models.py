from __future__ import annotations

from dataclasses import asdict, dataclass, field
from datetime import UTC, datetime
from pathlib import Path
from typing import Any
import uuid

from thesis_formatter.school_guideline_rules import (
    default_style as guideline_default_style,
    guideline_blind_review_rules,
    guideline_body_styles,
    guideline_caption_rules,
    guideline_citation_rules,
    guideline_content_rules,
    guideline_default_payload,
    guideline_equation_rules,
    guideline_headers_footers,
    guideline_page_regimes,
    guideline_page_setup,
    guideline_reference_rules,
    guideline_section_breaks,
    guideline_section_order,
    guideline_title_styles,
    guideline_toc_rules,
)


def utc_now_iso() -> str:
    return datetime.now(UTC).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def default_style(font_name: str = "宋体", font_size_pt: float = 12.0) -> dict[str, Any]:
    return guideline_default_style(font_name=font_name, font_size_pt=font_size_pt)


def default_section_order() -> list[str]:
    return guideline_section_order()


def default_page_regimes() -> dict[str, dict[str, Any]]:
    return guideline_page_regimes()


def default_blind_review_rules() -> dict[str, Any]:
    return guideline_blind_review_rules()


@dataclass
class FormattingSpec:
    output_variant: str = "final"
    generated_sections: dict[str, Any] = field(default_factory=dict)
    document_structure: dict[str, Any] = field(
        default_factory=lambda: {
            "thesis_type": "graduate",
            "sections": default_section_order(),
            "normalize_heading_numbers": True,
        }
    )
    content_rules: dict[str, Any] = field(default_factory=guideline_content_rules)
    page_setup: dict[str, Any] = field(default_factory=guideline_page_setup)
    section_breaks: dict[str, Any] = field(default_factory=guideline_section_breaks)
    page_regimes: dict[str, dict[str, Any]] = field(default_factory=default_page_regimes)
    blind_review_rules: dict[str, Any] = field(default_factory=default_blind_review_rules)
    title_styles: dict[str, Any] = field(default_factory=guideline_title_styles)
    body_styles: dict[str, Any] = field(default_factory=guideline_body_styles)
    captions: dict[str, Any] = field(default_factory=guideline_caption_rules)
    equations: dict[str, Any] = field(default_factory=guideline_equation_rules)
    headers_footers: dict[str, Any] = field(default_factory=guideline_headers_footers)
    toc: dict[str, Any] = field(default_factory=guideline_toc_rules)
    citations: dict[str, Any] = field(default_factory=guideline_citation_rules)
    references: dict[str, Any] = field(default_factory=guideline_reference_rules)

    def __post_init__(self) -> None:
        self._ensure_school_typography_defaults()

    def _ensure_school_typography_defaults(self) -> None:
        for key in ("heading_1", "heading_2", "heading_3"):
            descriptor = self.title_styles.setdefault(key, {})
            descriptor.setdefault("font_name_ascii", "Arial")
            descriptor.setdefault("font_name_far_east", descriptor.get("font_name", "黑体"))

        body = self.body_styles.setdefault("body", {})
        body.setdefault("font_name_ascii", "Times New Roman")
        body.setdefault("font_name_far_east", body.get("font_name", "宋体"))
        body.setdefault("line_spacing", 1.5)

        abstract = self.body_styles.setdefault("abstract", {})
        abstract.setdefault("font_name_ascii", "Times New Roman")
        abstract.setdefault("font_name_far_east", abstract.get("font_name", "宋体"))
        abstract["line_spacing"] = 20.0

        english_abstract = self.body_styles.setdefault("english_abstract", {})
        english_abstract.setdefault("font_name_ascii", english_abstract.get("font_name", "Times New Roman"))
        english_abstract.setdefault("font_name_far_east", english_abstract.get("font_name", "Times New Roman"))
        english_abstract["line_spacing"] = 20.0

        for key in ("figure", "table"):
            descriptor = self.captions.setdefault(key, {})
            descriptor.setdefault("font_name_ascii", "Times New Roman")
            descriptor.setdefault("font_name_far_east", descriptor.get("font_name", "宋体"))

        table_note = self.captions.setdefault("table_note", {})
        table_note.setdefault("font_name_ascii", "Times New Roman")
        table_note.setdefault("font_name_far_east", table_note.get("font_name", "宋体"))

        self.references.setdefault("font_name_ascii", "Times New Roman")
        self.references.setdefault("font_name_far_east", self.references.get("font_name", "宋体"))

        footnote = self.body_styles.setdefault("footnote", {})
        footnote.setdefault("font_name_ascii", "Times New Roman")
        footnote.setdefault("font_name_far_east", footnote.get("font_name", "宋体"))

    @classmethod
    def empty(cls) -> "FormattingSpec":
        return cls.from_dict(guideline_default_payload())

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "FormattingSpec":
        return cls(**data)


@dataclass
class RuleIngestionResult:
    source_type: str
    source_path: str | None
    extracted_text: str
    warnings: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class RuleParseResult:
    spec: FormattingSpec
    notes: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    source_excerpt: str = ""
    parser_mode: str = "local"

    def to_dict(self) -> dict[str, Any]:
        data = asdict(self)
        data["spec"] = self.spec.to_dict()
        return data


@dataclass
class RuleTemplate:
    template_id: str
    name: str
    language: str
    scenario: str
    source_type: str
    spec: FormattingSpec
    parsing_notes: list[str] = field(default_factory=list)
    version: str = "1.0"
    created_at: str = field(default_factory=utc_now_iso)
    updated_at: str = field(default_factory=utc_now_iso)

    @classmethod
    def create(
        cls,
        name: str,
        spec: FormattingSpec,
        language: str = "zh-CN",
        scenario: str = "研究生学位论文",
        source_type: str = "text",
        parsing_notes: list[str] | None = None,
    ) -> "RuleTemplate":
        return cls(
            template_id=uuid.uuid4().hex,
            name=name,
            language=language,
            scenario=scenario,
            source_type=source_type,
            spec=spec,
            parsing_notes=parsing_notes or [],
        )

    def to_dict(self) -> dict[str, Any]:
        data = asdict(self)
        data["spec"] = self.spec.to_dict()
        return data

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "RuleTemplate":
        copied = dict(data)
        copied["spec"] = FormattingSpec.from_dict(copied["spec"])
        return cls(**copied)


@dataclass
class DetectedSection:
    key: str
    label: str
    start_paragraph: int
    end_paragraph: int
    confidence: float
    user_confirmed: bool = False
    notes: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "DetectedSection":
        return cls(**data)


@dataclass
class DocumentMap:
    sections: list[DetectedSection] = field(default_factory=list)
    missing_sections: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return {
            "sections": [section.to_dict() for section in self.sections],
            "missing_sections": self.missing_sections,
            "warnings": self.warnings,
        }

    @classmethod
    def from_dict(cls, data: dict[str, Any]) -> "DocumentMap":
        return cls(
            sections=[DetectedSection.from_dict(item) for item in data.get("sections", [])],
            missing_sections=list(data.get("missing_sections", [])),
            warnings=list(data.get("warnings", [])),
        )


@dataclass
class DocumentScanResult:
    source_path: str
    format: str
    sections: int = 0
    comments_count: int = 0
    revisions_count: int = 0
    fields_count: int = 0
    toc_count: int = 0
    table_count: int = 0
    figure_count: int = 0
    equation_count: int = 0
    style_distribution: dict[str, int] = field(default_factory=dict)
    detected_chapters: list[str] = field(default_factory=list)
    risk_items: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class ModuleResult:
    module_name: str
    status: str
    summary: str
    preview_pdf: str | None = None
    changes: list[str] = field(default_factory=list)

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class ProcessReport:
    report_id: str
    source_document: str
    output_document: str
    scan: DocumentScanResult
    module_results: list[ModuleResult]
    output_variant: str = "final"
    warnings: list[str] = field(default_factory=list)
    needs_review: list[str] = field(default_factory=list)
    confirmed_modules: list[str] = field(default_factory=list)
    anonymization_actions: list[str] = field(default_factory=list)
    blocking_issues: list[str] = field(default_factory=list)
    unresolved_items: list[str] = field(default_factory=list)
    guideline_findings: list[str] = field(default_factory=list)
    audit_findings: list[str] = field(default_factory=list)
    document_map: DocumentMap | None = None
    html_report_path: str | None = None
    created_at: str = field(default_factory=utc_now_iso)

    @classmethod
    def create(
        cls,
        source_document: str,
        output_document: str,
        scan: DocumentScanResult,
        module_results: list[ModuleResult],
        output_variant: str = "final",
        warnings: list[str] | None = None,
        needs_review: list[str] | None = None,
        confirmed_modules: list[str] | None = None,
        anonymization_actions: list[str] | None = None,
        blocking_issues: list[str] | None = None,
        unresolved_items: list[str] | None = None,
        guideline_findings: list[str] | None = None,
        audit_findings: list[str] | None = None,
        document_map: DocumentMap | None = None,
    ) -> "ProcessReport":
        return cls(
            report_id=uuid.uuid4().hex,
            source_document=source_document,
            output_document=output_document,
            scan=scan,
            module_results=module_results,
            output_variant=output_variant,
            warnings=warnings or [],
            needs_review=needs_review or [],
            confirmed_modules=confirmed_modules or [],
            anonymization_actions=anonymization_actions or [],
            blocking_issues=blocking_issues or [],
            unresolved_items=unresolved_items or [],
            guideline_findings=guideline_findings or [],
            audit_findings=audit_findings or [],
            document_map=document_map,
        )

    def to_dict(self) -> dict[str, Any]:
        return {
            "report_id": self.report_id,
            "source_document": self.source_document,
            "output_document": self.output_document,
            "scan": self.scan.to_dict(),
            "module_results": [module.to_dict() for module in self.module_results],
            "output_variant": self.output_variant,
            "warnings": self.warnings,
            "needs_review": self.needs_review,
            "confirmed_modules": self.confirmed_modules,
            "anonymization_actions": self.anonymization_actions,
            "blocking_issues": self.blocking_issues,
            "unresolved_items": self.unresolved_items,
            "guideline_findings": self.guideline_findings,
            "audit_findings": self.audit_findings,
            "document_map": self.document_map.to_dict() if self.document_map else None,
            "html_report_path": self.html_report_path,
            "created_at": self.created_at,
        }


@dataclass
class DependencyStatus:
    key: str
    label: str
    ready: bool
    detail: str
    path: str | None = None
    install_url: str | None = None
    install_label: str | None = None

    def to_dict(self) -> dict[str, Any]:
        return asdict(self)


@dataclass
class EnvironmentStatus:
    backend_name: str
    dependencies: list[DependencyStatus]

    def to_dict(self) -> dict[str, Any]:
        return {
            "backend_name": self.backend_name,
            "dependencies": [item.to_dict() for item in self.dependencies],
        }

    def get(self, key: str) -> DependencyStatus | None:
        for item in self.dependencies:
            if item.key == key:
                return item
        return None


@dataclass
class PreflightResult:
    backend_name: str
    ready: bool
    issues: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)
    notes: list[str] = field(default_factory=list)
    guideline_findings: list[str] = field(default_factory=list)
    blocking_dependencies: list[DependencyStatus] = field(default_factory=list)
    detected_map: DocumentMap | None = None

    def to_dict(self) -> dict[str, Any]:
        payload = asdict(self)
        if self.detected_map is not None:
            payload["detected_map"] = self.detected_map.to_dict()
        return payload


@dataclass
class PreviewArtifact:
    module_name: str
    pdf_path: Path

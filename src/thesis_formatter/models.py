from __future__ import annotations

from dataclasses import asdict, dataclass, field
from datetime import UTC, datetime
from pathlib import Path
from typing import Any
import uuid


def utc_now_iso() -> str:
    return datetime.now(UTC).replace(microsecond=0).isoformat().replace("+00:00", "Z")


def default_style(font_name: str = "宋体", font_size_pt: float = 12.0) -> dict[str, Any]:
    return {
        "font_name": font_name,
        "font_size_pt": font_size_pt,
        "bold": False,
        "italic": False,
        "alignment": "justify",
        "line_spacing": 1.5,
        "space_before_pt": 0.0,
        "space_after_pt": 0.0,
        "first_line_chars": 2.0,
    }


def default_section_order() -> list[str]:
    return [
        "封面",
        "学位论文答辩委员会名单",
        "中文题名页",
        "英文题名页",
        "独创性及使用授权声明",
        "其他特别备注",
        "目录",
        "中文摘要",
        "英文摘要",
        "符号说明",
        "论文正文",
        "参考文献",
        "致谢",
        "附录",
        "作者简历",
    ]


def default_page_regimes() -> dict[str, dict[str, Any]]:
    return {
        "front-matter": {"start_section": "中文题名页", "number_format": "none", "header_mode": "none"},
        "toc": {"start_section": "目录", "number_format": "lower-roman", "header_mode": "section-title"},
        "abstract": {"start_section": "中文摘要", "number_format": "upper-roman", "header_mode": "section-title"},
        "body": {"start_section": "论文正文", "number_format": "arabic", "header_mode": "thesis-title"},
    }


def default_blind_review_rules() -> dict[str, Any]:
    return {
        "mode": "anonymize-only",
        "remove_comments": True,
        "remove_revisions": True,
        "clear_document_properties": True,
        "cover_fields": ["姓名", "学号", "指导教师", "校外导师", "院所名称", "培养单位"],
        "title_page_fields": ["姓名", "学号", "指导教师", "校外导师", "培养单位"],
        "high_risk_sections": ["学位论文答辩委员会名单", "独创性及使用授权声明", "致谢", "作者简历"],
    }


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
    page_setup: dict[str, Any] = field(
        default_factory=lambda: {
            "paper_size": "A4",
            "margins_cm": {"top": 2.5, "bottom": 2.5, "left": 3.0, "right": 3.0},
            "header_distance_cm": 1.5,
            "footer_distance_cm": 1.5,
            "gutter_cm": 0.0,
        }
    )
    section_breaks: dict[str, Any] = field(
        default_factory=lambda: {"front_matter": True, "body": True, "back_matter": True}
    )
    page_regimes: dict[str, dict[str, Any]] = field(default_factory=default_page_regimes)
    blind_review_rules: dict[str, Any] = field(default_factory=default_blind_review_rules)
    title_styles: dict[str, Any] = field(
        default_factory=lambda: {
            "heading_1": {
                **default_style(font_name="黑体", font_size_pt=16.0),
                "bold": True,
                "alignment": "center",
                "line_spacing": 1.0,
                "space_after_pt": 18.0,
                "first_line_chars": 0.0,
            },
            "heading_2": {
                **default_style(font_name="黑体", font_size_pt=15.0),
                "bold": True,
                "alignment": "left",
                "line_spacing": 20.0,
                "space_before_pt": 12.0,
                "space_after_pt": 6.0,
                "first_line_chars": 0.0,
            },
            "heading_3": {
                **default_style(font_name="黑体", font_size_pt=14.0),
                "bold": True,
                "alignment": "left",
                "line_spacing": 20.0,
                "space_before_pt": 12.0,
                "space_after_pt": 6.0,
                "first_line_chars": 0.0,
            },
        }
    )
    body_styles: dict[str, Any] = field(
        default_factory=lambda: {
            "body": default_style(font_name="宋体", font_size_pt=12.0),
            "abstract": {
                **default_style(font_name="宋体", font_size_pt=12.0),
                "alignment": "justify",
                "line_spacing": 20.0,
                "first_line_chars": 2.0,
            },
            "english_abstract": {
                **default_style(font_name="Times New Roman", font_size_pt=12.0),
                "alignment": "justify",
                "line_spacing": 20.0,
                "first_line_chars": 2.0,
            },
        }
    )
    captions: dict[str, Any] = field(
        default_factory=lambda: {
            "figure": {
                **default_style(font_name="宋体", font_size_pt=10.5),
                "bold": True,
                "alignment": "center",
                "line_spacing": 1.25,
                "first_line_chars": 0.0,
            },
            "table": {
                **default_style(font_name="宋体", font_size_pt=10.5),
                "bold": True,
                "alignment": "center",
                "line_spacing": 1.25,
                "first_line_chars": 0.0,
            },
        }
    )
    equations: dict[str, Any] = field(
        default_factory=lambda: {
            "alignment": "center",
            "number_alignment": "right",
            "font_name": "Cambria Math",
            "font_size_pt": 12.0,
        }
    )
    headers_footers: dict[str, Any] = field(
        default_factory=lambda: {
            "different_first_page": True,
            "odd_even_different": True,
            "header_font_name": "宋体",
            "header_font_size_pt": 10.5,
            "page_number": {"enabled": True, "position": "footer", "alignment": "outer"},
        }
    )
    toc: dict[str, Any] = field(
        default_factory=lambda: {
            "enabled": True,
            "levels": 3,
            "title_style": {"font_name": "黑体", "font_size_pt": 16.0, "alignment": "center"},
        }
    )
    citations: dict[str, Any] = field(
        default_factory=lambda: {"preserve_fields": True, "source_manager": "word-compatible"}
    )
    references: dict[str, Any] = field(
        default_factory=lambda: {
            "font_name": "宋体",
            "font_size_pt": 10.5,
            "alignment": "justify",
            "line_spacing": 20.0,
            "hanging_indent_cm": 0.74,
        }
    )

    def __post_init__(self) -> None:
        self._ensure_school_typography_defaults()

    def _ensure_school_typography_defaults(self) -> None:
        for key in ("heading_1", "heading_2", "heading_3"):
            descriptor = self.title_styles.setdefault(key, {})
            descriptor.setdefault("font_name_ascii", "Arial")
            descriptor.setdefault("font_name_far_east", descriptor.get("font_name", "榛戜綋"))

        body = self.body_styles.setdefault("body", {})
        body.setdefault("font_name_ascii", "Times New Roman")
        body.setdefault("font_name_far_east", body.get("font_name", "瀹嬩綋"))
        body.setdefault("line_spacing", 1.5)

        abstract = self.body_styles.setdefault("abstract", {})
        abstract.setdefault("font_name_ascii", "Times New Roman")
        abstract.setdefault("font_name_far_east", abstract.get("font_name", "瀹嬩綋"))
        abstract["line_spacing"] = 20.0

        english_abstract = self.body_styles.setdefault("english_abstract", {})
        english_abstract.setdefault("font_name_ascii", english_abstract.get("font_name", "Times New Roman"))
        english_abstract.setdefault("font_name_far_east", english_abstract.get("font_name", "Times New Roman"))
        english_abstract["line_spacing"] = 20.0

        for key in ("figure", "table"):
            descriptor = self.captions.setdefault(key, {})
            descriptor.setdefault("font_name_ascii", "Times New Roman")
            descriptor.setdefault("font_name_far_east", descriptor.get("font_name", "瀹嬩綋"))

        self.references.setdefault("font_name_ascii", "Times New Roman")
        self.references.setdefault("font_name_far_east", self.references.get("font_name", "瀹嬩綋"))

    @classmethod
    def empty(cls) -> "FormattingSpec":
        return cls()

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

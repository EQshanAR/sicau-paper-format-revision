from __future__ import annotations

from pathlib import Path

from thesis_formatter.config import ensure_app_dirs, templates_dir
from thesis_formatter.models import RuleTemplate
from thesis_formatter.utils import read_json, slugify, write_json


class TemplateStore:
    def __init__(self, directory: Path | None = None) -> None:
        ensure_app_dirs()
        self.directory = directory or templates_dir()
        self.directory.mkdir(parents=True, exist_ok=True)

    def save(self, template: RuleTemplate) -> Path:
        path = self.directory / f"{slugify(template.name)}-{template.template_id}.json"
        write_json(path, template.to_dict())
        return path

    def list_templates(self) -> list[RuleTemplate]:
        templates: list[RuleTemplate] = []
        for path in sorted(self.directory.glob("*.json"), key=lambda item: item.stat().st_mtime, reverse=True):
            templates.append(RuleTemplate.from_dict(read_json(path)))
        return templates

    def load(self, template_id: str) -> RuleTemplate:
        for path in self.directory.glob("*.json"):
            payload = read_json(path)
            if payload["template_id"] == template_id:
                return RuleTemplate.from_dict(payload)
        raise FileNotFoundError(f"Template not found: {template_id}")

    def delete(self, template_id: str) -> None:
        for path in self.directory.glob("*.json"):
            payload = read_json(path)
            if payload["template_id"] == template_id:
                path.unlink()
                return
        raise FileNotFoundError(f"Template not found: {template_id}")

    def duplicate(self, template_id: str, new_name: str) -> RuleTemplate:
        original = self.load(template_id)
        duplicated = RuleTemplate.create(
            name=new_name,
            spec=original.spec,
            language=original.language,
            scenario=original.scenario,
            source_type=original.source_type,
            parsing_notes=original.parsing_notes,
        )
        self.save(duplicated)
        return duplicated

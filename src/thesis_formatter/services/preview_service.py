from __future__ import annotations

from pathlib import Path

from thesis_formatter.config import ensure_app_dirs, previews_dir


class PreviewService:
    def __init__(self, directory: Path | None = None) -> None:
        ensure_app_dirs()
        self.directory = directory or previews_dir()
        self.directory.mkdir(parents=True, exist_ok=True)

    def module_preview_path(self, base_name: str, module_name: str) -> Path:
        safe_module = module_name.replace(" ", "_").replace("/", "_")
        return self.directory / f"{base_name}-{safe_module}.pdf"

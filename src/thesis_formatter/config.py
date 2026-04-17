from __future__ import annotations

import os
from pathlib import Path


APP_DIR_NAME = "ThesisFormatter"
APP_DISPLAY_NAME = "论文格式规范化工具 / Thesis Formatter"


def local_appdata_dir() -> Path:
    base = os.getenv("LOCALAPPDATA")
    if base:
        return Path(base)
    return Path.home() / "AppData" / "Local"


def app_data_dir() -> Path:
    return local_appdata_dir() / APP_DIR_NAME


def templates_dir() -> Path:
    return app_data_dir() / "templates"


def reports_dir() -> Path:
    return app_data_dir() / "reports"


def previews_dir() -> Path:
    return app_data_dir() / "previews"


def work_dir() -> Path:
    return app_data_dir() / "work"


def ensure_app_dirs() -> None:
    for directory in (app_data_dir(), templates_dir(), reports_dir(), previews_dir(), work_dir()):
        directory.mkdir(parents=True, exist_ok=True)

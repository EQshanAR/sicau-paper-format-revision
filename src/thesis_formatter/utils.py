from __future__ import annotations

import json
import os
import re
import shutil
from pathlib import Path
from typing import Any


def deep_merge(base: dict[str, Any], override: dict[str, Any]) -> dict[str, Any]:
    result = dict(base)
    for key, value in override.items():
        if isinstance(value, dict) and isinstance(result.get(key), dict):
            result[key] = deep_merge(result[key], value)
        else:
            result[key] = value
    return result


def slugify(text: str) -> str:
    normalized = re.sub(r"[^\w\u4e00-\u9fff-]+", "-", text.strip(), flags=re.UNICODE)
    normalized = normalized.strip("-")
    return normalized or "item"


def write_json(path: Path, payload: dict[str, Any]) -> None:
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2), encoding="utf-8")


def read_json(path: Path) -> dict[str, Any]:
    return json.loads(path.read_text(encoding="utf-8"))


def find_tesseract_cmd() -> str | None:
    candidates = _collect_candidates(
        "tesseract",
        [
            _env_path("TESSERACT_CMD"),
            _env_path("TESSERACT_EXE"),
            Path(r"C:\Program Files\Tesseract-OCR\tesseract.exe"),
            Path(r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe"),
            _local_appdata() / "Programs" / "Tesseract-OCR" / "tesseract.exe",
        ],
    )
    return _first_existing_path(candidates)


def find_pdftoppm_cmd() -> str | None:
    candidates = _collect_candidates(
        "pdftoppm",
        [
            _env_path("POPPLER_PDFTOPPM"),
            Path(r"C:\Program Files\poppler\Library\bin\pdftoppm.exe"),
            Path(r"C:\Program Files (x86)\poppler\Library\bin\pdftoppm.exe"),
        ],
    )

    programs_dir = _local_appdata() / "Programs"
    if programs_dir.exists():
        for directory in sorted(programs_dir.glob("poppler-*"), reverse=True):
            candidates.append(directory / "Library" / "bin" / "pdftoppm.exe")
            candidates.append(directory / "bin" / "pdftoppm.exe")

    return _first_existing_path(candidates)


def find_tessdata_dir() -> str | None:
    candidates: list[Path] = []
    env_dir = _env_path("TESSDATA_PREFIX")
    if env_dir is not None:
        candidates.extend(_expand_tessdata_candidates(env_dir))

    tesseract_cmd = find_tesseract_cmd()
    if tesseract_cmd:
        candidates.append(Path(tesseract_cmd).parent / "tessdata")

    candidates.extend(
        [
            _local_appdata() / "TesseractData" / "tessdata",
            _local_appdata() / "TesseractData",
        ]
    )
    return _first_tessdata_dir(candidates)


def _collect_candidates(binary_name: str, explicit_candidates: list[Path | None]) -> list[Path]:
    candidates: list[Path] = []
    discovered = shutil.which(binary_name)
    if discovered:
        candidates.append(Path(discovered))

    for candidate in explicit_candidates:
        if candidate is not None:
            candidates.append(candidate)
    return candidates


def _first_existing_path(candidates: list[Path]) -> str | None:
    seen: set[str] = set()
    for candidate in candidates:
        normalized = str(candidate)
        if normalized in seen:
            continue
        seen.add(normalized)
        if candidate.exists():
            return normalized
    return None


def _env_path(name: str) -> Path | None:
    value = os.getenv(name)
    return Path(value) if value else None


def _expand_tessdata_candidates(path: Path) -> list[Path]:
    if path.name.lower() == "tessdata":
        return [path]
    return [path / "tessdata", path]


def _first_tessdata_dir(candidates: list[Path]) -> str | None:
    seen: set[str] = set()
    ranked: list[tuple[int, str]] = []
    for candidate in candidates:
        normalized = str(candidate)
        if normalized in seen:
            continue
        seen.add(normalized)
        if not candidate.exists():
            continue
        has_eng = (candidate / "eng.traineddata").exists()
        has_chi = (candidate / "chi_sim.traineddata").exists()
        if not (has_eng or has_chi):
            continue
        score = int(has_chi) * 2 + int(has_eng)
        ranked.append((score, normalized))
    if not ranked:
        return None
    ranked.sort(reverse=True)
    return ranked[0][1]


def _local_appdata() -> Path:
    base = os.getenv("LOCALAPPDATA")
    if base:
        return Path(base)
    return Path.home() / "AppData" / "Local"

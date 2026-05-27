import re
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]
SPEC_PATH = PROJECT_ROOT / "ThesisFormatter.spec"
BUILD_SCRIPT_PATH = PROJECT_ROOT / "scripts" / "build_portable.ps1"


def _read_spec() -> str:
    return SPEC_PATH.read_text(encoding="utf-8")


def _read_build_script() -> str:
    return BUILD_SCRIPT_PATH.read_text(encoding="utf-8")


def _quoted_values(text: str) -> set[str]:
    return set(re.findall(r"""["']([^"']+)["']""", text))


def test_spec_uses_desktop_app_entrypoint() -> None:
    spec = _read_spec()

    assert re.search(r"src_root\s*=\s*project_root\s*/\s*[\"']src[\"']", spec)
    assert re.search(
        r"entrypoint\s*=\s*src_root\s*/\s*[\"']thesis_formatter[\"']\s*/\s*[\"']main\.py[\"']",
        spec,
    )
    assert re.search(r"Analysis\(\s*\[\s*str\(entrypoint\)\s*\]", spec, re.DOTALL)


def test_spec_includes_expected_pywin32_hidden_imports() -> None:
    values = _quoted_values(_read_spec())

    assert {
        "pythoncom",
        "pywintypes",
        "win32com",
        "win32com.client",
        "win32com.client.gencache",
        "win32timezone",
    }.issubset(values)


def test_spec_includes_readme_as_data_file() -> None:
    spec = _read_spec()

    assert re.search(
        r"datas\s*=\s*\[.*\(str\(project_root\s*/\s*[\"']README\.md[\"']\),\s*[\"']\.[\"']\)",
        spec,
        re.DOTALL,
    )


def test_build_script_invokes_pyinstaller_clean_against_spec() -> None:
    script = _read_build_script()
    collapsed = re.sub(r"`\s*\r?\n\s*", " ", script)

    assert re.search(
        r"\$spec\s*=\s*Join-Path\s+\$root\s+[\"']ThesisFormatter\.spec[\"']",
        script,
    )
    assert "python -m PyInstaller" in collapsed
    assert "--clean" in collapsed
    assert re.search(r"\bPyInstaller\b.*\s\$spec\b", collapsed)

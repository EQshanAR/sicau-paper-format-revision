import re
import tomllib
from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]
ISS_PATH = PROJECT_ROOT / "installer" / "ThesisFormatter.iss"
PYPROJECT_PATH = PROJECT_ROOT / "pyproject.toml"
BUILD_SCRIPT_PATH = PROJECT_ROOT / "scripts" / "build_installer.ps1"


def _read_installer_script() -> str:
    return ISS_PATH.read_text(encoding="utf-8")


def _read_build_script() -> str:
    return BUILD_SCRIPT_PATH.read_text(encoding="utf-8")


def test_installer_sources_portable_distribution() -> None:
    script = _read_installer_script()

    assert re.search(
        r'^Source:\s*"\.\.\\dist\\ThesisFormatter\\\*";\s*DestDir:\s*"\{app\}"',
        script,
        re.MULTILINE,
    )


def test_installer_output_location_and_filename_are_release_paths() -> None:
    script = _read_installer_script()

    assert re.search(r"^OutputDir=\.\.\\output\\installer$", script, re.MULTILINE)
    assert re.search(r"^OutputBaseFilename=ThesisFormatter-Setup$", script, re.MULTILINE)


def test_installer_version_matches_pyproject_version() -> None:
    script = _read_installer_script()
    version_match = re.search(
        r'^#define\s+MyAppVersion\s+"(?P<version>[^"]+)"$',
        script,
        re.MULTILINE,
    )
    assert version_match is not None

    pyproject = tomllib.loads(PYPROJECT_PATH.read_text(encoding="utf-8"))

    assert version_match.group("version") == pyproject["project"]["version"]


def test_installer_creates_start_menu_shortcut() -> None:
    script = _read_installer_script()

    assert re.search(
        r'^Name:\s*"\{autoprograms\}\\Thesis Formatter\\Thesis Formatter";\s*'
        r'Filename:\s*"\{app\}\\\{#MyAppExeName\}"$',
        script,
        re.MULTILINE,
    )


def test_installer_has_optional_desktop_shortcut() -> None:
    script = _read_installer_script()

    assert re.search(
        r'^Name:\s*"desktopicon";.*Flags:\s*unchecked',
        script,
        re.MULTILINE,
    )
    assert re.search(
        r'^Name:\s*"\{autodesktop\}\\Thesis Formatter";\s*'
        r'Filename:\s*"\{app\}\\\{#MyAppExeName\}";\s*Tasks:\s*desktopicon$',
        script,
        re.MULTILINE,
    )


def test_installer_build_checks_portable_exe_before_invoking_iscc() -> None:
    script = _read_build_script()

    portable_check = re.search(
        r"if\s*\(-not\s*\(Test-Path\s+\$portableExe\)\)\s*\{",
        script,
    )
    iscc_selection = re.search(r"\$iscc\s*=\s*\$innoCandidates", script)
    iscc_invocation = re.search(r"&\s*\$iscc\s+\$issPath", script)

    assert portable_check is not None
    assert iscc_selection is not None
    assert iscc_invocation is not None
    assert portable_check.start() < iscc_selection.start() < iscc_invocation.start()

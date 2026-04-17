from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]


def test_inno_setup_script_exists() -> None:
    assert (PROJECT_ROOT / "installer" / "ThesisFormatter.iss").exists()


def test_installer_build_script_exists() -> None:
    assert (PROJECT_ROOT / "scripts" / "build_installer.ps1").exists()


def test_inno_setup_script_covers_shortcuts_and_readme() -> None:
    script = (PROJECT_ROOT / "installer" / "ThesisFormatter.iss").read_text(encoding="utf-8")
    assert "[Icons]" in script
    assert "README" in script
    assert "desktopicon" in script
    assert "dist\\ThesisFormatter\\*" in script


def test_installer_build_script_uses_iscc() -> None:
    script = (PROJECT_ROOT / "scripts" / "build_installer.ps1").read_text(encoding="utf-8")
    assert "ISCC.exe" in script
    assert "ThesisFormatter.iss" in script

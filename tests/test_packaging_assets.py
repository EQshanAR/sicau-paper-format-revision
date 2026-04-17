from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]


def test_pyinstaller_spec_exists() -> None:
    assert (PROJECT_ROOT / "ThesisFormatter.spec").exists()


def test_build_script_uses_spec() -> None:
    script = (PROJECT_ROOT / "scripts" / "build_portable.ps1").read_text(encoding="utf-8")
    assert "ThesisFormatter.spec" in script
    assert "python -m PyInstaller" in script

from pathlib import Path


PROJECT_ROOT = Path(__file__).resolve().parents[1]


def test_smoke_portable_script_launches_and_stops_only_started_process() -> None:
    script = PROJECT_ROOT / "scripts" / "smoke_portable.ps1"
    text = script.read_text(encoding="utf-8")

    assert 'dist\\ThesisFormatter\\ThesisFormatter.exe' in text
    assert "Start-Process" in text
    assert "-PassThru" in text
    assert "Stop-Process -Id $started.Id" in text
    assert "Stop-Process -Name" not in text
    assert "Get-Process -Name" not in text
    assert "$started.ExitCode -eq 0" in text
    assert "AllowSuccessfulEarlyExit" in text


def test_release_smoke_checklist_covers_required_manual_checks() -> None:
    checklist = PROJECT_ROOT / "docs" / "release" / "smoke-test-checklist.md"
    text = checklist.read_text(encoding="utf-8").lower()

    required_checks = [
        "launch",
        "environment page",
        "rule import",
        "docx selection",
        "source/output overwrite prevention",
        "audit report generation",
        "safe patch output",
        "changes report",
        "missing dependency warnings",
    ]

    for check in required_checks:
        assert check in text

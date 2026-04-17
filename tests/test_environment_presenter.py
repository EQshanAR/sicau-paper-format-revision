from thesis_formatter.models import DependencyStatus, EnvironmentStatus
from thesis_formatter.ui.environment_presenter import render_environment_html


def test_render_environment_html_includes_install_link_for_missing_dependency() -> None:
    environment = EnvironmentStatus(
        backend_name="python-docx",
        dependencies=[
            DependencyStatus(
                key="word_com",
                label="Word COM",
                ready=False,
                detail="Word COM is unavailable.",
                install_url="https://example.com/install-word",
                install_label="Install Microsoft Word",
            )
        ],
    )

    html = render_environment_html(environment)

    assert "Install Microsoft Word" in html
    assert "https://example.com/install-word" in html


def test_render_environment_html_omits_install_link_when_not_available() -> None:
    environment = EnvironmentStatus(
        backend_name="word-com",
        dependencies=[
            DependencyStatus(
                key="ocr_languages",
                label="OCR languages",
                ready=False,
                detail="OCR languages are incomplete.",
            )
        ],
    )

    html = render_environment_html(environment)

    assert "OCR languages are incomplete." in html
    assert "Install" not in html

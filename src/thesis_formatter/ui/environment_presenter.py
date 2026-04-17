from __future__ import annotations

from html import escape

from thesis_formatter.models import EnvironmentStatus


def render_environment_html(environment: EnvironmentStatus) -> str:
    lines = [f"<b>Backend</b>: {escape(environment.backend_name)}", "<ul>"]
    for item in environment.dependencies:
        badge = "Ready" if item.ready else "Missing"
        path = f"<br /><small>{escape(item.path)}</small>" if item.path else ""
        install = ""
        if item.install_url and item.install_label:
            install = f'<br /><a href="{escape(item.install_url, quote=True)}">{escape(item.install_label)}</a>'
        lines.append(
            f"<li><b>{escape(item.label)}</b> [{badge}]<br />{escape(item.detail)}{path}{install}</li>"
        )
    lines.append("</ul>")
    return "".join(lines)

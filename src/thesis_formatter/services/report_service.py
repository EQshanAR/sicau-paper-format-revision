from __future__ import annotations

from html import escape
from pathlib import Path
import json

from thesis_formatter.config import ensure_app_dirs, reports_dir
from thesis_formatter.models import ProcessReport
from thesis_formatter.utils import slugify, write_json


class ReportService:
    def __init__(self, directory: Path | None = None) -> None:
        ensure_app_dirs()
        self.directory = directory or reports_dir()
        self.directory.mkdir(parents=True, exist_ok=True)

    def save(self, report: ProcessReport) -> tuple[Path, Path]:
        stem = f"{slugify(Path(report.source_document).stem)}-{report.report_id}"
        json_path = self.directory / f"{stem}.json"
        html_path = self.directory / f"{stem}.html"
        report.html_report_path = str(html_path)
        write_json(json_path, report.to_dict())
        html_path.write_text(self.render_html(report), encoding="utf-8")
        return json_path, html_path

    def list_reports(self) -> list[dict]:
        items: list[dict] = []
        for path in sorted(self.directory.glob("*.json"), key=lambda item: item.stat().st_mtime, reverse=True):
            items.append({"path": str(path), **json.loads(path.read_text(encoding="utf-8"))})
        return items

    def render_html(self, report: ProcessReport) -> str:
        module_rows = "".join(
            (
                "<tr>"
                f"<td>{escape(module.module_name)}</td>"
                f"<td>{escape(module.status)}</td>"
                f"<td>{escape(module.summary)}</td>"
                f"<td>{escape(module.preview_pdf or '')}</td>"
                f"<td>{escape('；'.join(module.changes))}</td>"
                "</tr>"
            )
            for module in report.module_results
        )
        warnings = self._render_list(report.warnings, "无")
        reviews = self._render_list(report.needs_review, "无")
        confirmed = self._render_list(report.confirmed_modules, "无")
        anonymization = self._render_list(report.anonymization_actions, "无")
        blocking = self._render_list(report.blocking_issues, "无")
        unresolved = self._render_list(report.unresolved_items, "无")
        guideline_findings = self._render_list(report.guideline_findings, "无")
        audit_findings = (
            "<div class=\"card\">"
            "<h2>输出格式审计</h2>"
            f"{self._render_list(report.audit_findings, '无')}"
            "</div>"
            if report.audit_findings
            else ""
        )
        scan = report.scan
        document_map_html = self._render_document_map(report)

        return f"""<!DOCTYPE html>
<html lang="zh-CN">
<head>
  <meta charset="utf-8" />
  <title>论文格式规范化处理报告 - {escape(Path(report.source_document).name)}</title>
  <style>
    body {{ font-family: 'Segoe UI', 'Microsoft YaHei UI', sans-serif; background: #f4f1ea; color: #1f2937; margin: 32px; }}
    .card {{ background: #fffdf8; border-radius: 18px; padding: 24px; box-shadow: 0 14px 40px rgba(20, 27, 45, 0.08); margin-bottom: 20px; }}
    h1, h2 {{ margin: 0 0 16px; }}
    table {{ width: 100%; border-collapse: collapse; }}
    th, td {{ border-bottom: 1px solid #e5e7eb; padding: 10px 8px; text-align: left; vertical-align: top; }}
    th {{ background: #fef3c7; }}
    .meta {{ display: grid; grid-template-columns: repeat(2, minmax(220px, 1fr)); gap: 12px; }}
    .metric {{ padding: 12px 14px; background: #f8fafc; border-radius: 12px; }}
    .list {{ margin: 0; padding-left: 20px; }}
  </style>
</head>
<body>
  <div class="card">
    <h1>论文格式规范化处理报告</h1>
    <div class="meta">
      <div class="metric"><strong>源文档</strong><br />{escape(report.source_document)}</div>
      <div class="metric"><strong>输出文档</strong><br />{escape(report.output_document)}</div>
      <div class="metric"><strong>输出版本</strong><br />{escape(report.output_variant)}</div>
      <div class="metric"><strong>创建时间</strong><br />{escape(report.created_at)}</div>
      <div class="metric"><strong>报告编号</strong><br />{escape(report.report_id)}</div>
    </div>
  </div>
  <div class="card">
    <h2>文档扫描摘要</h2>
    <div class="meta">
      <div class="metric">格式: {escape(scan.format)}</div>
      <div class="metric">节数: {scan.sections}</div>
      <div class="metric">批注数: {scan.comments_count}</div>
      <div class="metric">修订数: {scan.revisions_count}</div>
      <div class="metric">域对象数: {scan.fields_count}</div>
      <div class="metric">目录数: {scan.toc_count}</div>
      <div class="metric">表格数: {scan.table_count}</div>
      <div class="metric">图片数: {scan.figure_count}</div>
      <div class="metric">公式数: {scan.equation_count}</div>
    </div>
  </div>
  <div class="card">
    <h2>模块处理结果</h2>
    <table>
      <thead>
        <tr><th>模块</th><th>状态</th><th>摘要</th><th>预览 PDF</th><th>关键变更</th></tr>
      </thead>
      <tbody>{module_rows}</tbody>
    </table>
  </div>
  <div class="card">
    <h2>文档结构识别</h2>
    {document_map_html}
  </div>
  <div class="card">
    <h2>已确认模块</h2>
    {confirmed}
  </div>
  <div class="card">
    <h2>匿名化动作</h2>
    {anonymization}
  </div>
  <div class="card">
    <h2>阻塞问题</h2>
    {blocking}
  </div>
  <div class="card">
    <h2>学校指南内容提示</h2>
    {guideline_findings}
  </div>
  {audit_findings}
  <div class="card">
    <h2>警告</h2>
    {warnings}
  </div>
  <div class="card">
    <h2>建议人工复核</h2>
    {reviews}
  </div>
  <div class="card">
    <h2>未解决项</h2>
    {unresolved}
  </div>
</body>
</html>"""

    @staticmethod
    def _render_list(items: list[str], empty_text: str) -> str:
        if not items:
            return f"<ul class='list'><li>{escape(empty_text)}</li></ul>"
        rows = "".join(f"<li>{escape(item)}</li>" for item in items)
        return f"<ul class='list'>{rows}</ul>"

    def _render_document_map(self, report: ProcessReport) -> str:
        if report.document_map is None or not report.document_map.sections:
            return "<p>未生成文档结构映射。</p>"

        rows = "".join(
            (
                "<tr>"
                f"<td>{escape(section.label)}</td>"
                f"<td>{section.start_paragraph}</td>"
                f"<td>{section.end_paragraph}</td>"
                f"<td>{section.confidence:.2f}</td>"
                f"<td>{'是' if section.user_confirmed else '否'}</td>"
                f"<td>{escape('；'.join(section.notes))}</td>"
                "</tr>"
            )
            for section in report.document_map.sections
        )
        missing = self._render_list(report.document_map.missing_sections, "无")
        warnings = self._render_list(report.document_map.warnings, "无")
        return (
            "<table>"
            "<thead><tr><th>部分</th><th>起始段落</th><th>结束段落</th><th>置信度</th><th>人工确认</th><th>备注</th></tr></thead>"
            f"<tbody>{rows}</tbody></table>"
            "<h3>缺失部分</h3>"
            f"{missing}"
            "<h3>结构警告</h3>"
            f"{warnings}"
        )

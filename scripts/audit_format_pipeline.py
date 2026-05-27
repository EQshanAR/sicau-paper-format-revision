import argparse
import json
from pathlib import Path
import sys

PROJECT_ROOT = Path(__file__).resolve().parents[1]
SRC_ROOT = PROJECT_ROOT / "src"
if str(SRC_ROOT) not in sys.path:
    sys.path.insert(0, str(SRC_ROOT))

from thesis_formatter.models import FormattingSpec
from thesis_formatter.services.format_audit_report_service import FormatAuditReportService
from thesis_formatter.services.format_diff_service import FormatDiffService
from thesis_formatter.services.format_patch_plan_service import FormatPatchPlanService
from thesis_formatter.services.format_snapshot_service import FormatSnapshotService
from thesis_formatter.services.rule_export_service import RuleExportService


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(
        description="Run the thesis formatting audit pipeline without changing the source document."
    )
    parser.add_argument("--paper", required=True, help="Target .docx file to audit.")
    parser.add_argument("--out", required=True, help="Directory for audit outputs.")
    parser.add_argument(
        "--no-word-com",
        action="store_true",
        help="Force the OOXML snapshot backend instead of trying Word COM first.",
    )
    return parser.parse_args()


def write_json(path: Path, payload: object) -> None:
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def main() -> int:
    args = parse_args()
    paper = Path(args.paper).resolve()
    output_dir = Path(args.out).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)

    rule_export_service = RuleExportService()
    snapshot_service = FormatSnapshotService(prefer_word_com=not args.no_word_com)
    diff_service = FormatDiffService()
    patch_plan_service = FormatPatchPlanService()
    report_service = FormatAuditReportService()

    spec = FormattingSpec.empty()
    requirements = rule_export_service.export_jsonable(spec)
    requirements_markdown = rule_export_service.render_markdown(spec)
    snapshot = snapshot_service.snapshot_docx(paper)
    audit = diff_service.diff(requirements, snapshot)
    patch_plan = patch_plan_service.build_patch_plan(audit)
    audit_markdown = report_service.render_markdown(audit)
    audit_html = report_service.render_html(audit)

    output_paths = [
        output_dir / "requirements.json",
        output_dir / "requirements.md",
        output_dir / "actual_format.json",
        output_dir / "format_audit.json",
        output_dir / "format_audit.md",
        output_dir / "format_audit.html",
        output_dir / "patch_plan.json",
    ]

    write_json(output_paths[0], requirements)
    output_paths[1].write_text(requirements_markdown, encoding="utf-8")
    write_json(output_paths[2], snapshot)
    write_json(output_paths[3], audit)
    output_paths[4].write_text(audit_markdown, encoding="utf-8")
    output_paths[5].write_text(audit_html, encoding="utf-8")
    write_json(output_paths[6], patch_plan)

    for path in output_paths:
        print(path)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

import argparse
import json
from pathlib import Path
import sys

PROJECT_ROOT = Path(__file__).resolve().parents[1]
SRC_ROOT = PROJECT_ROOT / "src"
if str(SRC_ROOT) not in sys.path:
    sys.path.insert(0, str(SRC_ROOT))

from thesis_formatter.services.format_patch_apply_service import FormatPatchApplyService


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Apply safe thesis formatting patches to a new DOCX copy.")
    parser.add_argument("--paper", required=True, help="Source .docx file. It is never modified.")
    parser.add_argument("--patch-plan", required=True, help="Patch plan JSON from audit_format_pipeline.py.")
    parser.add_argument("--out", required=True, help="Output .docx file path for the patched copy.")
    parser.add_argument(
        "--no-word-com",
        action="store_true",
        help="Use the python-docx fallback instead of Word COM.",
    )
    return parser.parse_args()


def write_json(path: Path, payload: object) -> None:
    path.write_text(json.dumps(payload, ensure_ascii=False, indent=2) + "\n", encoding="utf-8")


def ensure_paths_do_not_exist(*paths: Path) -> None:
    existing = [path for path in paths if path.exists()]
    if existing:
        raise ValueError(f"Output path already exists: {existing[0]}")


def main() -> int:
    args = parse_args()
    paper = Path(args.paper).resolve()
    patch_plan_path = Path(args.patch_plan).resolve()
    output = Path(args.out).resolve()
    changes_json_path = output.with_suffix(".changes.json")
    changes_md_path = output.with_suffix(".changes.md")
    ensure_paths_do_not_exist(output, changes_json_path, changes_md_path)

    patch_plan = json.loads(patch_plan_path.read_text(encoding="utf-8"))
    service = FormatPatchApplyService(prefer_word_com=not args.no_word_com)
    changes = service.apply_patches(paper, output, patch_plan)

    write_json(changes_json_path, changes)
    changes_md_path.write_text(service.render_changes_markdown(changes), encoding="utf-8")

    for path in (output, changes_json_path, changes_md_path):
        print(path)

    return 0


if __name__ == "__main__":
    raise SystemExit(main())

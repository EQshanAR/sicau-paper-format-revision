from __future__ import annotations

import argparse
from pathlib import Path

from thesis_formatter.models import FormattingSpec
from thesis_formatter.services.word_com_service import WordCOMService


def parse_args() -> argparse.Namespace:
    parser = argparse.ArgumentParser(description="Process a thesis docx through the guideline formatter.")
    parser.add_argument("--input", required=True, help="Input .docx or .doc path.")
    parser.add_argument("--output-dir", required=True, help="Directory for generated docx and pdf.")
    parser.add_argument("--name", default="processed-thesis", help="Output base filename without extension.")
    return parser.parse_args()


def main() -> int:
    args = parse_args()
    source = Path(args.input).resolve()
    output_dir = Path(args.output_dir).resolve()
    output_dir.mkdir(parents=True, exist_ok=True)
    output_docx = output_dir / f"{args.name}.docx"
    output_pdf = output_dir / f"{args.name}.pdf"

    service = WordCOMService()
    try:
        spec = FormattingSpec.empty()
        report = service.process_document(source, output_docx, spec)
        service.export_pdf(output_docx, output_pdf)

        print(f"OUTPUT_DOCX={output_docx}")
        print(f"OUTPUT_PDF={output_pdf}")
        print(f"WARNINGS={report.warnings}")
        print(f"GUIDELINE_FINDINGS={report.guideline_findings}")
        print(f"AUDIT_FINDINGS={getattr(report, 'audit_findings', [])}")
        return 0 if not report.warnings else 1
    finally:
        service.shutdown()


if __name__ == "__main__":
    raise SystemExit(main())

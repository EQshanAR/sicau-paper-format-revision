# Thesis Formatter

Windows desktop MVP for formatting thesis documents against textual requirements.

## Features

- `DOC/DOCX -> DOCX` processing with Microsoft Word COM when available
- Rule import from pasted text, `txt`, `md`, `docx`, `pdf`, and images
- Offline-first rule parsing with optional cloud-assisted parsing
- Local rule template library under `%LOCALAPPDATA%`
- Guided processing workflow, preview PDF snapshots, and HTML reports

## Quick start

```powershell
cd D:\研究生\论文文献\thesis_formatter
python -m venv .venv
.\.venv\Scripts\Activate.ps1
python -m pip install -e .[dev]
python -m thesis_formatter.main
```

## Optional capabilities

- Install Microsoft Word for `.doc` conversion, PDF preview export, and higher-fidelity formatting.
- Install Tesseract OCR and ensure `tesseract.exe` is on `PATH` for local image/scanned PDF OCR.
- Set `OPENAI_API_KEY` to enable cloud-assisted rule parsing from the UI.

## Project layout

- `src/thesis_formatter/` application package
- `tests/` non-UI automated tests

## Notes

- The original source document is never modified. Processing happens on a working copy.
- If Word COM or OCR dependencies are unavailable, the UI surfaces clear downgrade warnings.

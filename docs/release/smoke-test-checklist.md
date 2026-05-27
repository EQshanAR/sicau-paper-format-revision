# Portable EXE Smoke Test Checklist

Use this checklist on Windows after building the portable package into `dist\ThesisFormatter`.

## Automated Launch Smoke

- [ ] Open Windows PowerShell from the repository root.
- [ ] Run `.\scripts\smoke_portable.ps1`.
- [ ] Confirm the script finds `dist\ThesisFormatter\ThesisFormatter.exe`.
- [ ] Confirm the app launch leaves the started process running after the wait.
- [ ] Confirm the script closes only the PID it started and does not close any other ThesisFormatter windows already open.
- [ ] Only use `-AllowSuccessfulEarlyExit` when the tested build has a documented non-interactive path where exit code `0` means launch succeeded without a persistent window.

## Manual Release Checks

- [ ] Launch: double-click `dist\ThesisFormatter\ThesisFormatter.exe` and confirm the main window opens without a console error or Windows security warning loop.
- [ ] Environment page: open the environment page and confirm Word/PDF/OCR dependency status is readable and matches the machine setup.
- [ ] Rule import: import a real school guideline/rule file and confirm parsed rules appear in the app instead of silently failing.
- [ ] DOCX selection: choose a `.docx` thesis document from Windows File Explorer and confirm the selected path is shown correctly.
- [ ] Source/output overwrite prevention: set the output path to the source `.docx` or an existing protected output and confirm the app blocks overwrite before processing.
- [ ] Audit report generation: run an audit and confirm the expected audit report files are generated under the chosen output folder.
- [ ] Safe patch output: generate or apply patches only to a new output file/folder and confirm the original source `.docx` remains unchanged.
- [ ] Changes report: confirm the changes report opens or is written next to the generated output and lists the detected formatting changes.
- [ ] Missing dependency warnings: temporarily test on a Windows machine without one optional dependency, or disable the dependency path, and confirm the app shows a clear warning with the affected feature.

## Evidence To Keep

- [ ] Save the PowerShell output from `.\scripts\smoke_portable.ps1`.
- [ ] Record the Windows version, Office/Word version, and portable build date.
- [ ] Keep the generated audit report, safe patch output, and changes report with the release notes.

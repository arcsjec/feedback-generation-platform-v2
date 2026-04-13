# Feedback Generator V2.0

Windows-friendly Python tool that converts SJEC feedback Excel exports into formatted Word reports, with optional EXE packaging.

## Features

- GUI-based file selection (single or batch)
- Automated report generation from `.xlsx` feedback data
- Word document formatting with institutional structure
- Signature block insertion and layout helpers
- Packaged EXE support via PyInstaller workflow

## Main Files

- `Feedback.py`: primary application script
- `setup.bat`: automated setup/build launcher
- `TROUBLESHOOTING.md`: issue resolution guide
- `SJEC Word File.docx`: required template file

## Setup

Option 1 (recommended):
- Run `setup.bat`

Option 2 (manual):
1. `pip install -r requirements.txt`
2. `python Feedback.py`

## Build EXE

Use the setup script or run PyInstaller command described in existing setup docs.

## Notes

- Keep `SJEC Word File.docx` in the runtime folder.
- Generated report files are saved near selected input files.

## License

MIT License. See `LICENSE`.

# Office to PDF (Windows)

Convert Microsoft Office files (Word, Excel, PowerPoint) to PDF from a simple GUI, via the command line, and through the Windows context menu (right-click).

## Requirements
- Windows 10/11
- Microsoft Office installed (Word/Excel/PowerPoint depending on what you convert)
- Python 3.10+ (to run from source) or the packaged EXE

## Installation (from source)
```bash
python -m venv .venv
.\.venv\Scripts\activate
pip install -r requirements.txt
```

## Usage

### GUI
```bash
python -m office_to_pdf
```
If you do not pass arguments, the interface opens. It lets you add files or folders, choose the output directory, and convert in batches.

### CLI
```bash
python -m office_to_pdf <paths...> [--recurse] [--outdir <folder>] [--overwrite]
```
- `--recurse`: when you provide folders, traverse subfolders.
- `--outdir`: write PDFs to this folder while keeping relative structure.
- `--overwrite`: overwrite existing PDFs.

Examples:
```bash
python -m office_to_pdf C:\Docs\report.docx
python -m office_to_pdf C:\Docs --recurse --outdir C:\PDFs
```

## Context menu (right-click)
Adds "Convert to PDF" options for supported file extensions and "Convert all to PDF" on folders.

- Install (current user):
```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install_context_menu.ps1
```
- Install for all users (requires elevation):
```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\install_context_menu.ps1 -AllUsers
```
- Uninstall:
```powershell
powershell -ExecutionPolicy Bypass -File .\scripts\uninstall_context_menu.ps1
```

Note: The scripts assume the EXE is at `dist/OfficeToPDF/OfficeToPDF.exe`. If you run from source, adjust `$exePath` in the script.

## Build the EXE
With PyInstaller (uses `build.spec`):
```bash
.\.venv\Scripts\activate
pyinstaller build.spec
```
The EXE will be at `dist/OfficeToPDF/OfficeToPDF.exe`.

- Double-click opens the GUI.
- Passing paths as arguments runs the CLI.

## Supported formats
- Word: `.doc`, `.docx`, `.rtf`, `.txt`, `.odt`
- Excel: `.xls`, `.xlsx`, `.xlsm`, `.csv`, `.ods`
- PowerPoint: `.ppt`, `.pptx`, `.pps`, `.ppsx`, `.odp`

Requires the corresponding Office application to be installed to open the file.

## Common issues
- "pywin32 is required...": install dependencies (`pip install -r requirements.txt`).
- Office shows windows: the process runs hidden, but prompts may appear if the file requires interaction.
- Registry permissions: for `-AllUsers` run PowerShell as Administrator.

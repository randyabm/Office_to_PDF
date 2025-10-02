import os
from typing import Optional, Tuple

try:
    import win32com.client  # type: ignore
except Exception as exc:  # pragma: no cover
    raise RuntimeError("pywin32 is required for Office→PDF conversion on Windows") from exc


WORD_EXPORT_FORMAT_PDF = 17  # WdExportFormat.wdExportFormatPDF
EXCEL_FIXED_FORMAT_TYPE_PDF = 0  # XlFixedFormatType.xlTypePDF
POWERPOINT_SAVE_AS_PDF = 32  # PpSaveAsFileType.ppSaveAsPDF

WORD_EXTENSIONS = {".doc", ".docx", ".rtf", ".txt", ".odt"}
EXCEL_EXTENSIONS = {".xls", ".xlsx", ".xlsm", ".csv", ".ods"}
PPT_EXTENSIONS = {".ppt", ".pptx", ".pps", ".ppsx", ".odp"}


class ConversionError(Exception):
    """Office→PDF conversion error."""


def _ensure_output_path(input_path: str, output_path: Optional[str]) -> str:
    if output_path:
        final_path = output_path
    else:
        base, _ = os.path.splitext(input_path)
        final_path = base + ".pdf"
    os.makedirs(os.path.dirname(os.path.abspath(final_path)) or ".", exist_ok=True)
    return final_path


def _normalize_paths(input_path: str, output_path: Optional[str]) -> Tuple[str, Optional[str]]:
    inp = os.path.abspath(input_path)
    out = os.path.abspath(output_path) if output_path else None
    return inp, out


def convert_file_to_pdf(input_path: str, output_path: Optional[str] = None, overwrite: bool = False) -> str:
    """
    Convert an Office file to PDF by detecting the right app (Word/Excel/PowerPoint).

    Args:
        input_path: Input file path.
        output_path: Output PDF path. If None, uses the same name with .pdf.
        overwrite: If True, overwrite if the PDF exists.

    Returns:
        Path to the generated PDF.
    """
    inp, out = _normalize_paths(input_path, output_path)
    if not os.path.exists(inp):
        raise FileNotFoundError(f"File does not exist: {inp}")

    ext = os.path.splitext(inp)[1].lower()
    final_out = _ensure_output_path(inp, out)

    if os.path.exists(final_out) and not overwrite:
        raise FileExistsError(f"Output file already exists: {final_out}")

    if ext in WORD_EXTENSIONS:
        return _convert_with_word(inp, final_out)
    if ext in EXCEL_EXTENSIONS:
        return _convert_with_excel(inp, final_out)
    if ext in PPT_EXTENSIONS:
        return _convert_with_powerpoint(inp, final_out)

    raise ConversionError(f"Unsupported extension for conversion: {ext}")


def _convert_with_word(input_path: str, output_pdf_path: str) -> str:
    word = None
    doc = None
    try:
        word = win32com.client.DispatchEx("Word.Application")
        word.Visible = False
        doc = word.Documents.Open(input_path, ReadOnly=True)
        doc.ExportAsFixedFormat(OutputFileName=output_pdf_path, ExportFormat=WORD_EXPORT_FORMAT_PDF)
        return output_pdf_path
    except Exception as exc:  # noqa: BLE001
        raise ConversionError(f"Error converting with Word: {exc}") from exc
    finally:
        try:
            if doc is not None:
                doc.Close(False)
        except Exception:
            pass
        try:
            if word is not None:
                word.Quit()
        except Exception:
            pass


def _convert_with_excel(input_path: str, output_pdf_path: str) -> str:
    excel = None
    wb = None
    try:
        excel = win32com.client.DispatchEx("Excel.Application")
        excel.Visible = False
        wb = excel.Workbooks.Open(input_path, ReadOnly=True)
        wb.ExportAsFixedFormat(Type=EXCEL_FIXED_FORMAT_TYPE_PDF, Filename=output_pdf_path)
        return output_pdf_path
    except Exception as exc:  # noqa: BLE001
        raise ConversionError(f"Error converting with Excel: {exc}") from exc
    finally:
        try:
            if wb is not None:
                wb.Close(False)
        except Exception:
            pass
        try:
            if excel is not None:
                excel.Quit()
        except Exception:
            pass


def _convert_with_powerpoint(input_path: str, output_pdf_path: str) -> str:
    ppt = None
    presentation = None
    try:
        ppt = win32com.client.DispatchEx("PowerPoint.Application")
        try:
            ppt.Visible = False
            # ppAlertsNone = 1 → suprime avisos
            ppt.DisplayAlerts = 1
        except Exception:
            pass
        presentation = ppt.Presentations.Open(input_path, WithWindow=False)
        presentation.SaveAs(output_pdf_path, POWERPOINT_SAVE_AS_PDF)
        return output_pdf_path
    except Exception as exc:  # noqa: BLE001
        raise ConversionError(f"Error converting with PowerPoint: {exc}") from exc
    finally:
        try:
            if presentation is not None:
                presentation.Close()
        except Exception:
            pass
        try:
            if ppt is not None:
                ppt.Quit()
        except Exception:
            pass


def is_office_file(path: str) -> bool:
    ext = os.path.splitext(path)[1].lower()
    return ext in WORD_EXTENSIONS or ext in EXCEL_EXTENSIONS or ext in PPT_EXTENSIONS

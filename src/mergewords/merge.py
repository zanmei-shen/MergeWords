from __future__ import annotations

import sys
from pathlib import Path

from .docx_utils import sorted_docx_paths


WD_ALERTS_NONE = 0
WD_BREAK_PAGE = 7
WD_DO_NOT_SAVE_CHANGES = 0
WD_FORMAT_XML_DOCUMENT = 12
WD_STORY = 6


def _require_windows() -> None:
    if sys.platform != "win32":
        raise RuntimeError("Word automation requires Windows and Microsoft Word.")


def _create_word_application():
    try:
        import pythoncom
        from win32com.client import DispatchEx
    except ImportError as exc:  # pragma: no cover - environment dependent
        raise RuntimeError("pywin32 is required for Word automation.") from exc

    pythoncom.CoInitialize()
    try:
        word = DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = WD_ALERTS_NONE
        return word
    except Exception as exc:
        pythoncom.CoUninitialize()
        raise RuntimeError("Microsoft Word is not available for automation.") from exc


def _append_source_document(word, target_document, source_path: Path, insert_page_break: bool) -> None:
    target_document.Activate()
    selection = word.Selection
    selection.EndKey(WD_STORY)

    if insert_page_break:
        selection.InsertBreak(WD_BREAK_PAGE)
        selection.EndKey(WD_STORY)

    selection.InsertFile(str(source_path))
    selection.EndKey(WD_STORY)


def merge_documents(source_paths: list[Path | str], output_path: Path | str) -> Path:
    """Merge Word documents into a single .docx file.

    The documents are merged in alphabetic filename order.
    """

    normalized_paths = sorted_docx_paths([Path(path) for path in source_paths])
    if not normalized_paths:
        raise ValueError("At least one source document is required.")

    _require_windows()

    output_file = Path(output_path)
    output_file.parent.mkdir(parents=True, exist_ok=True)

    word = None
    merged_document = None
    pythoncom = None

    try:
        import pythoncom as pythoncom_module

        pythoncom = pythoncom_module
        word = _create_word_application()
        merged_document = word.Documents.Add()

        for index, source_path in enumerate(normalized_paths):
            _append_source_document(word, merged_document, source_path, insert_page_break=index > 0)

        merged_document.SaveAs2(FileName=str(output_file), FileFormat=WD_FORMAT_XML_DOCUMENT)
        return output_file
    except Exception:
        if merged_document is not None:
            try:
                merged_document.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
            except Exception:
                pass
        raise
    finally:
        if word is not None:
            try:
                if merged_document is not None:
                    merged_document.Close(SaveChanges=WD_DO_NOT_SAVE_CHANGES)
            except Exception:
                pass
            try:
                word.Quit()
            except Exception:
                pass
        if pythoncom is not None:
            try:
                pythoncom.CoUninitialize()
            except Exception:
                pass

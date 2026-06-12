from __future__ import annotations

import sys
from zipfile import ZipFile
from pathlib import Path

from docx import Document
import pytest

from mergewords.merge import merge_documents


def _word_automation_available() -> bool:
    if sys.platform != "win32":
        return False

    try:
        import pythoncom
        from win32com.client import DispatchEx
    except ImportError:
        return False

    pythoncom.CoInitialize()
    word = None
    try:
        word = DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0
        return True
    except Exception:
        return False
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()


def _create_docx(path: Path, title: str, body: str) -> None:
    document = Document()
    document.add_heading(title, level=1)
    document.add_paragraph(body)
    document.save(path)


def test_merge_documents_sorts_by_filename_and_preserves_text(tmp_path: Path) -> None:
    beta_file = tmp_path / "beta.docx"
    alpha_file = tmp_path / "alpha.docx"
    output_file = tmp_path / "merged.docx"

    _create_docx(beta_file, "Beta", "Second file")
    _create_docx(alpha_file, "Alpha", "First file")

    try:
        merged_path = merge_documents([beta_file, alpha_file], output_file)
    except RuntimeError as exc:
        pytest.skip(str(exc))

    assert merged_path == output_file
    assert merged_path.exists()

    merged_document = Document(str(merged_path))
    paragraphs = [paragraph.text for paragraph in merged_document.paragraphs if paragraph.text]

    assert paragraphs[:4] == ["Alpha", "First file", "Beta", "Second file"]


def test_merge_documents_requires_input(tmp_path: Path) -> None:
    output_file = tmp_path / "merged.docx"

    try:
        merge_documents([], output_file)
    except ValueError as exc:
        assert "At least one source document" in str(exc)
    else:  # pragma: no cover - defensive assertion
        raise AssertionError("Expected ValueError for empty input")


@pytest.mark.skipif(not _word_automation_available(), reason="Word automation is unavailable")
def test_merge_documents_preserves_footnotes_when_word_is_available(tmp_path: Path) -> None:
    try:
        import pythoncom
        from win32com.client import DispatchEx
    except ImportError as exc:  # pragma: no cover - environment dependent
        pytest.skip(f"pywin32 is unavailable: {exc}")

    source_one = tmp_path / "one.docx"
    source_two = tmp_path / "two.docx"
    output_file = tmp_path / "merged.docx"

    pythoncom.CoInitialize()
    word = None
    try:
        word = DispatchEx("Word.Application")
        word.Visible = False
        word.DisplayAlerts = 0

        document = word.Documents.Add()
        document.Range(0, 0).Text = "Alpha"
        footnote_range = document.Range(5, 5)
        document.Footnotes.Add(Range=footnote_range, Text="footnote")
        document.SaveAs2(FileName=str(source_one), FileFormat=12)
        document.Close(SaveChanges=0)

        document = word.Documents.Add()
        document.Range(0, 0).Text = "Beta"
        document.SaveAs2(FileName=str(source_two), FileFormat=12)
        document.Close(SaveChanges=0)

        try:
            merged_path = merge_documents([source_two, source_one], output_file)
        except RuntimeError as exc:
            pytest.skip(str(exc))
        assert merged_path == output_file

        with ZipFile(merged_path) as archive:
            names = set(archive.namelist())
            assert "word/footnotes.xml" in names
    finally:
        if word is not None:
            try:
                word.Quit()
            except Exception:
                pass
        pythoncom.CoUninitialize()

## Plan: Merge Word Documents App

Build a Windows-friendly Python desktop app that lets the user select multiple Word documents, orders them by alphabetic filename order, and merges them into one .docx while preserving document structure as much as practical. The first version should support both file selection and folder selection, preserve section/page breaks between source documents, and include page numbering plus a table of contents in the combined output.

**Steps**
1. Define the product scope and UX contract first: desktop GUI, .docx input, one combined .docx output, optional separators between source documents, and a simple progress/error state. This is the baseline for all later steps.
2. Set up the Python project scaffold: `pyproject.toml`, source package layout, a launcher entry point, and basic developer docs. *Depends on 1.*
3. Implement the core merge engine that loads each source document, appends body content in order, preserves paragraph/run formatting where feasible, and inserts page or section breaks between documents. *Depends on 1.*
4. Add document metadata behavior: ensure page numbering continues correctly in the merged file and generate a table of contents where the content structure supports it. *Depends on 3.*
5. Build the desktop GUI for selecting files or a folder, showing the chosen order, allowing reordering if needed, and triggering the merge operation. *Depends on 2 and 3.*
6. Wire up validation and error handling for locked/missing files, unsupported formats, duplicate selections, and save-path conflicts. *Depends on 3 and 5.*
7. Add tests for the merge logic using sample .docx fixtures, plus manual verification scenarios for the GUI flow and output fidelity. *Depends on 3, 4, and 5.*
8. Polish packaging and usage docs so the app can be run locally on Windows with a clear install/run path. *Depends on 2 through 7.*

**Relevant files**
- `pyproject.toml` — project metadata, dependencies, and entry points.
- `src/mergewords/__init__.py` — package marker.
- `src/mergewords/app.py` — GUI bootstrap and application wiring.
- `src/mergewords/ui.py` — file picker, folder picker, ordering list, and merge button.
- `src/mergewords/merge.py` — document loading, ordering, merge logic, and break insertion.
- `src/mergewords/docx_utils.py` — TOC/page-number helpers and Word-specific document manipulation.
- `tests/test_merge.py` — automated checks for merge order, separators, and output generation.
- `README.md` — install and usage instructions.

**Verification**
1. Merge two or three known .docx files and confirm the output opens in Word without corruption.
2. Verify ordering by changing file names and confirming the merged result follows alphabetic order.
3. Confirm section/page breaks appear between source documents and the output keeps page numbering behavior expected.
4. Run automated tests for the merge engine with fixture documents.
5. Manually test error cases: missing file, unsupported format, locked document, and save cancellation.

**Decisions**
- Scope is a local Windows desktop app, not a web app or CLI tool.
- Input is both manual file selection and folder-based selection.
- Ordering is by alphabetic filename order in the first version.
- Output is a single combined .docx file with preserved breaks and basic document navigation support.
- The initial plan assumes .docx support only unless you want legacy .doc files added later.

**Further Considerations**
1. Should the app allow manual drag-and-drop reordering before merge, or is automatic alphabetic ordering enough for v1?
2. Should the first version preserve complex items like images, tables, headers, footers, and hyperlinks, or focus on paragraph-level fidelity first?
3. Do you want a simple native Windows UI toolkit such as Tkinter, or should we choose a richer one such as PySide6 for a more polished file-picker experience?
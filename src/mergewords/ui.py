from __future__ import annotations

from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox

from .merge import merge_documents


class MergeWordsApp(tk.Tk):
    def __init__(self) -> None:
        super().__init__()
        self.title("MergeWords")
        self.geometry("760x480")
        self.minsize(680, 420)

        self.source_files: list[Path] = []
        self.status_var = tk.StringVar(value="Choose .docx files or a folder to begin.")

        self._build_ui()
        self._refresh_file_list()

    def _build_ui(self) -> None:
        header = tk.Label(self, text="Merge Word documents in alphabetic filename order", font=("Segoe UI", 14, "bold"))
        header.pack(anchor="w", padx=16, pady=(16, 4))

        subtitle = tk.Label(self, text="Select multiple .docx files or add all .docx files from a folder.")
        subtitle.pack(anchor="w", padx=16, pady=(0, 12))

        controls = tk.Frame(self)
        controls.pack(fill="x", padx=16)

        tk.Button(controls, text="Add Files", command=self.add_files).pack(side="left")
        tk.Button(controls, text="Add Folder", command=self.add_folder).pack(side="left", padx=(8, 0))
        tk.Button(controls, text="Remove Selected", command=self.remove_selected).pack(side="left", padx=(8, 0))
        tk.Button(controls, text="Clear", command=self.clear_files).pack(side="left", padx=(8, 0))

        list_frame = tk.Frame(self)
        list_frame.pack(fill="both", expand=True, padx=16, pady=12)

        self.file_list = tk.Listbox(list_frame, selectmode=tk.EXTENDED)
        scrollbar = tk.Scrollbar(list_frame, orient="vertical", command=self.file_list.yview)
        self.file_list.configure(yscrollcommand=scrollbar.set)

        self.file_list.pack(side="left", fill="both", expand=True)
        scrollbar.pack(side="right", fill="y")

        footer = tk.Frame(self)
        footer.pack(fill="x", padx=16, pady=(0, 16))

        tk.Label(footer, textvariable=self.status_var, anchor="w").pack(fill="x")
        tk.Button(footer, text="Merge and Save", command=self.merge_and_save).pack(anchor="e", pady=(10, 0))

    def add_files(self) -> None:
        selected_files = filedialog.askopenfilenames(
            title="Select Word documents",
            filetypes=[("Word documents", "*.docx")],
        )
        self._add_paths(Path(file_path) for file_path in selected_files)

    def add_folder(self) -> None:
        folder = filedialog.askdirectory(title="Select a folder containing Word documents")
        if not folder:
            return

        folder_path = Path(folder)
        self._add_paths(sorted(folder_path.glob("*.docx"), key=lambda path: path.name.casefold()))

    def remove_selected(self) -> None:
        selected_indices = list(self.file_list.curselection())
        if not selected_indices:
            return

        for index in reversed(selected_indices):
            del self.source_files[index]

        self._refresh_file_list()

    def clear_files(self) -> None:
        self.source_files.clear()
        self._refresh_file_list()

    def merge_and_save(self) -> None:
        if not self.source_files:
            messagebox.showwarning("MergeWords", "Add at least one .docx file first.")
            return

        output_path = filedialog.asksaveasfilename(
            title="Save merged document",
            defaultextension=".docx",
            filetypes=[("Word document", "*.docx")],
            initialfile="merged-documents.docx",
        )
        if not output_path:
            return

        try:
            merged_file = merge_documents(self.source_files, output_path)
        except Exception as exc:  # pragma: no cover - UI level error handling
            messagebox.showerror("MergeWords", f"Unable to merge documents:\n{exc}")
            return

        self.status_var.set(f"Saved merged document to {merged_file}")
        messagebox.showinfo("MergeWords", f"Merged document saved to:\n{merged_file}")

    def _add_paths(self, paths) -> None:
        existing = {path.resolve() for path in self.source_files}
        for path in paths:
            if path.suffix.lower() != ".docx":
                continue
            resolved = path.resolve()
            if resolved in existing:
                continue
            self.source_files.append(resolved)
            existing.add(resolved)

        self.source_files.sort(key=lambda path: path.name.casefold())
        self._refresh_file_list()

    def _refresh_file_list(self) -> None:
        self.file_list.delete(0, tk.END)
        for path in self.source_files:
            self.file_list.insert(tk.END, path.name)

        self.status_var.set(f"{len(self.source_files)} document(s) selected.")

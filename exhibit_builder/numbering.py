"""Preview and apply an optional sequence to a batch in the current row order."""

from collections import Counter
import tkinter as tk
from tkinter import ttk

from .naming import numbered_names


class NumberingDialog(tk.Toplevel):
    def __init__(self, parent, rows, first="Annex 001", headers=False, on_apply=None):
        super().__init__(parent)
        self.title("Number files")
        self.transient(parent)
        self.rows = rows
        self.on_apply = on_apply
        self.checked = [r for r in rows if r.selected.get()]
        self.first = tk.StringVar(self, first)
        self.selected_only = tk.BooleanVar(self, bool(self.checked))
        self.headers = tk.BooleanVar(self, headers)
        self.plan = []
        body = ttk.Frame(self, padding=18)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        body.rowconfigure(5, weight=1)
        ttk.Label(body, text="First output name", style="Field.TLabel").grid(sticky="w")
        entry = ttk.Entry(body, font=("Segoe UI", 11), textvariable=self.first)
        entry.grid(row=1, column=0, sticky="ew", pady=(5, 4))
        ttk.Label(body, text="End with a number. Use leading zeros for names like Annex 001.").grid(
            row=2, column=0, sticky="w"
        )
        scope = ttk.Frame(body)
        scope.grid(row=3, column=0, sticky="w", pady=(12, 8))
        for label, flag, group in (("All files", False, rows), ("Selected only", True, self.checked)):
            radio = ttk.Radiobutton(scope, text=f"{label} ({len(group)})", variable=self.selected_only,
                                    value=flag, command=self.refresh)
            radio.pack(side="left", padx=(0, 20))
            if not group:
                radio.state(["disabled"])
        ttk.Checkbutton(body, text="Also replace PDF headers with the numbered names",
                        variable=self.headers, command=self.refresh).grid(row=4, column=0, sticky="w", pady=(0, 12))
        table = ttk.Frame(body)
        table.grid(row=5, column=0, sticky="nsew")
        self.preview = ttk.Treeview(table, columns=("source", "current", "new"),
                                    show="headings", height=8, selectmode="none")
        for col, text in zip(self.preview["columns"], ("Original file", "Current output", "New output")):
            self.preview.heading(col, text=text, anchor="w")
            self.preview.column(col, width=200, minwidth=90)
        scroll = ttk.Scrollbar(table, command=self.preview.yview)
        scroll.pack(side="right", fill="y")
        self.preview.configure(yscrollcommand=scroll.set)
        self.preview.pack(fill="both", expand=True)
        self.note = ttk.Label(body, wraplength=600)
        self.note.grid(row=6, column=0, sticky="w", pady=(10, 14))
        actions = ttk.Frame(body)
        actions.grid(row=7, column=0, sticky="e")
        ttk.Button(actions, text="Cancel", command=self.destroy).pack(side="left", padx=(0, 8))
        self.apply_button = ttk.Button(actions, text="Apply names", style="Action.TButton", command=self.apply)
        self.apply_button.pack(side="left")
        self.first.trace_add("write", self.refresh)
        self.refresh()
        self.bind("<Escape>", lambda _: self.destroy())
        self.update_idletasks()
        x = parent.winfo_rootx() + (parent.winfo_width() - self.winfo_reqwidth()) // 2
        y = parent.winfo_rooty() + (parent.winfo_height() - self.winfo_reqheight()) // 2
        self.geometry(f"+{max(0, x)}+{max(0, y)}")
        self.grab_set()
        entry.focus_set()
        entry.selection_range(0, "end")

    def refresh(self, *_):
        rows = self.checked if self.selected_only.get() else self.rows
        self.preview.delete(*self.preview.get_children())
        self.plan = []
        self.apply_button.state(["disabled"])
        try:
            names = numbered_names(self.first.get(), len(rows))
        except ValueError as error:
            self.note.configure(text=str(error), foreground="#a12715")
            return
        self.plan = list(zip(rows, names))
        counts = Counter(row.source.name.casefold() for row in rows)
        for row, name in self.plan:
            source = row.source.name
            if counts[source.casefold()] > 1:
                source = f"{row.source.parent.name} / {source}"
            self.preview.insert("", "end", values=(source, row.name.get(), name))
        note = "Names and headers will change." if self.headers.get() else "Headers will stay unchanged."
        self.note.configure(text=note + " You can edit each row before converting.", foreground="#334155")
        if self.plan:
            self.apply_button.state(["!disabled"])

    def apply(self):
        for row, filename in self.plan:
            row.set_numbered_name(filename, self.headers.get())
        if self.on_apply is not None:
            self.on_apply(self.first.get(), self.headers.get())
        self.destroy()

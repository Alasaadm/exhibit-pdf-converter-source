"""Choose a report or a list of citations, and review the proposed batch before conversion."""
from dataclasses import dataclass
from functools import partial
from pathlib import Path
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from .locations import discover_sync_folders, is_network_path
from .annex import exhibit_note, write_annex
from . import theme, workspace_ui as ui
from .describe import ADDED_CITATION
from .quicklook import summarize_later, summary_lines
from .describe import suggest
from .quicklook import bind_dropdown, summarize
from .report_list import (Citation, choose_file, exhibit_names, exhibits, renumber, save_list, scan,
                          unjoin)


NOT_REPEAT = "Not a repeat (make it its own exhibit)"


FONT = ("Segoe UI", 10)
# Row tints: the row under the mouse, and the row you last clicked (the selected row).
HOVER = "#e7f0fa"
ACTIVE = "#d4e5f7"
ROW_STYLES = {"": "ReportRow", "hover": "ReportRowHover", "active": "ReportRowActive"}


@dataclass
class ReportState:
    """The review kept while the batch is open, so Back returns to it unchanged."""
    report: Path
    case: Path
    rows: list[Citation]
    files: list[Path]
    skipped: int
    selected: int = 0
    as_list: bool = False  # The citations came from a list typed in Notepad or Word, not a report.


def _grab(window):
    try:
        window.grab_set()
    except tk.TclError:  # The window is not shown yet, for example while the main window is minimised.
        pass


def ask_list(parent, title: str, intro: str, lines: list[str], question: str = "",
             continue_label: str = "") -> bool:
    """Show a long list in a scrolling box. Returns True only if the user chooses to continue."""
    window = tk.Toplevel(parent)
    window.title(title)
    window.transient(parent)
    window.resizable(True, True)
    window.minsize(480, 300)
    answer = tk.BooleanVar(window, False)
    body = ttk.Frame(window, padding=16)
    body.pack(fill="both", expand=True)
    body.columnconfigure(0, weight=1)
    body.rowconfigure(1, weight=1)
    ttk.Label(body, text=intro, wraplength=560, style="Field.TLabel").grid(row=0, column=0, sticky="w", pady=(0, 8))
    details = ScrolledText(body, width=78, height=14, font=FONT, wrap="word", padx=6, pady=5)
    details.insert("1.0", "\n".join(lines))
    details.configure(state="disabled")
    details.grid(row=1, column=0, sticky="nsew")
    if question:
        ttk.Label(body, text=question, wraplength=560).grid(row=2, column=0, sticky="w", pady=(10, 0))
    actions = ttk.Frame(body)
    actions.grid(row=3, column=0, sticky="e", pady=(12, 0))

    def close(value):
        answer.set(value)
        window.destroy()

    back = ttk.Button(actions, text="Go back", command=partial(close, False))
    back.pack(side="left")
    if continue_label:
        ttk.Button(actions, text=continue_label, style="Action.TButton",
                   command=partial(close, True)).pack(side="left", padx=(8, 0))
    window.bind("<Escape>", lambda _: close(False))
    window.protocol("WM_DELETE_WINDOW", partial(close, False))
    window.update_idletasks()
    x = parent.winfo_rootx() + max(0, (parent.winfo_width() - window.winfo_reqwidth()) // 2)
    y = parent.winfo_rooty() + max(0, (parent.winfo_height() - window.winfo_reqheight()) // 2)
    window.geometry(f"+{x}+{y}")
    _grab(window)
    back.focus_set()
    parent.wait_window(window)
    return answer.get()


class ReportView:
    def __init__(self, app, state: ReportState | None = None):
        self.app = app
        self.root = app.root
        self.view = app.view
        self.rows = []
        self.report = tk.StringVar(self.root)
        self.folder = tk.StringVar(self.root)
        self.selected = tk.IntVar(self.root, 0)
        self.sync = discover_sync_folders()
        self.libraries = self.sync.choices()
        self.status = tk.StringVar(self.root, "Choose a report or a list of citations, and a local case folder. "
                                              "Subfolders are included.")
        header = ttk.Frame(self.view)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        ttk.Label(header, text="Build exhibit list from report", style="Title.TLabel").pack(side="left")
        self.change = ttk.Button(header, text="Change inputs", command=self._reset, image=app._image("folder"),
                                 compound="left")
        self.picker = ttk.Frame(self.view, style="Paper.TFrame", padding=20)
        self.picker.grid(row=1, column=0, sticky="ew")
        self.picker.columnconfigure(1, weight=1)
        ttk.Label(self.picker, text="Choose the citations and evidence", style="Paper.TLabel",
                  font=("Segoe UI Semibold", 13)).grid(row=0, column=0, columnspan=4, sticky="w", pady=(0, 6))
        # Where the citations come from: bold brackets in a report, or a list the user typed.
        self.as_list = tk.BooleanVar(self.root, bool(state and state.as_list))
        sources = ttk.Frame(self.picker, style="Table.TFrame")
        sources.grid(row=1, column=0, columnspan=4, sticky="w")
        ttk.Label(sources, text="Read the citations from", style="Paper.TLabel").pack(side="left", padx=(0, 12))
        for text, value in (("A report", False), ("A list I made", True)):
            ttk.Radiobutton(sources, text=text, value=value, variable=self.as_list, command=self._source_changed,
                            style="Paper.TRadiobutton").pack(side="left", padx=(0, 14))
        self.hint = ttk.Label(self.picker, style="Table.TLabel", wraplength=640, foreground=theme.MUTED)
        self.hint.grid(row=2, column=0, columnspan=4, sticky="w", pady=(4, 14))
        self.source_label = ttk.Label(self.picker, style="Paper.TLabel", width=12)  # Same width for both labels.
        for i, (label, var, action) in enumerate((
            (self.source_label, self.report, self._browse_report),
            (ttk.Label(self.picker, text="Case folder", style="Paper.TLabel"), self.folder, self._browse_folder)
        )):
            i += 3
            label.grid(row=i, column=0, sticky="w")
            ttk.Entry(self.picker, textvariable=var, width=12, font=FONT).grid(
                row=i, column=1, sticky="ew", padx=8)
            ttk.Button(self.picker, text="Browse…", command=action).grid(row=i, column=2, pady=2)
        self._source_changed()
        ttk.Label(self.picker, text="SharePoint folders", style="Paper.TLabel").grid(
            row=3, column=3, sticky="sw", padx=(10, 0))
        self.library = ttk.Combobox(self.picker, values=tuple(self.libraries), state="readonly", font=FONT, width=25)
        self.library.grid(row=4, column=3, padx=(10, 0))
        self.library.set("Select a folder…" if self.libraries else "No synced SharePoint folders")
        if not self.libraries:
            self.library.state(["disabled"])
        self.library.bind("<<ComboboxSelected>>", self._choose_library)
        self.library.bind("<MouseWheel>", lambda _: "break")
        self.find = ttk.Button(self.picker, text="Find citations", style="Action.TButton", command=self.start)
        self.find.grid(row=5, column=0, columnspan=4, sticky="w", pady=12)
        self.info = ttk.Label(self.view, textvariable=self.status, style="Muted.TLabel", wraplength=720)
        self.info.grid(row=2, column=0, sticky="w", pady=(2, 4))
        self.view.rowconfigure(3, weight=1)
        if state is not None:
            self.report.set(str(state.report))
            self.folder.set(str(state.case))
            self.case = state.case
            self.picker.grid_remove()
            self._review(state.rows, state.files, state.skipped, restored=state)

    def _source_changed(self):
        if self.as_list.get():
            self.source_label.configure(text="Citation list")
            self.hint.configure(text="A Notepad or Word file with one citation per line. A page such as p. 5 "
                                     "can follow the citation. The list order becomes the exhibit order. "
                                     "The case folder can include subfolders.")
        else:
            self.source_label.configure(text="Word report")
            self.hint.configure(text="A Word report with bold citations in round brackets. "
                                     "The case folder can include subfolders.")

    def _browse_report(self):
        if self.as_list.get():
            path = filedialog.askopenfilename(parent=self.root, title="Choose the citation list", filetypes=[
                ("Notepad or Word list", ("*.txt", "*.docx")), ("Notepad", "*.txt"), ("Word", "*.docx")])
        else:
            path = filedialog.askopenfilename(parent=self.root, title="Choose the report",
                                              filetypes=[("Word report", "*.docx")])
        if path:
            self.report.set(path)

    def _choose_library(self, _event):
        self.folder.set(str(self.libraries[self.library.get()]))

    def _browse_folder(self):
        folder = Path(self.folder.get())
        initial = str(folder) if folder.is_absolute() and not is_network_path(folder) else None
        path = filedialog.askdirectory(parent=self.root, title="Choose the case folder",
                                       initialdir=initial, mustexist=True)
        if path:
            self.folder.set(path)

    def start(self):
        if self.app.busy:
            return
        self.report_path = Path(self.report.get().strip().strip('"'))
        self.case = Path(self.folder.get().strip().strip('"'))
        self.scan_list = self.as_list.get()
        self.app.busy = True
        self.picker.grid_remove()
        self.status.set(f"Reading the {'list' if self.scan_list else 'report'} and checking local files…")
        self.app._launch(self._scan, self.report_path, self.case, self.scan_list)
        self.root.after(75, self.app._poll)

    def _scan(self, report, case, as_list):
        try:
            result = scan(report, case, as_list)
        except Exception as error:
            fallback = "Could not read the list." if as_list else "Could not read the report."
            self.app.events.put(partial(self._failed, str(error) or fallback))
        else:
            self.app.events.put(partial(self._review, *result))

    def _failed(self, message):
        self.app.busy = False
        self.status.set(message)
        self.picker.grid()

    def _reset(self):
        if messagebox.askokcancel("Choose a different report", "Discard this review and choose files again?",
                                  parent=self.root):
            self.root.unbind("<MouseWheel>")
            self.change.pack_forget()
            self.panel.destroy()
            self.rows = []
            self.app.report_state = None
            self.app.last_report_batch = False
            self.picker.grid()
            self.status.set("Choose a report or a list of citations, and a case folder.")

    def _review(self, rows, files, skipped, restored: ReportState | None = None):
        self.app.busy = False
        self.rows = rows
        self.files = files
        self.skipped = skipped
        self.paths = {str(path.relative_to(self.case)): path for path in files}
        self.options = ["No file", *self.paths]
        if restored is None:
            # A new scan starts a new batch: names typed for another review do not apply.
            self.app.report_state = ReportState(self.report_path, self.case, rows, files, skipped,
                                                as_list=self.scan_list)
            self.app.custom_names = {}
            self.app.descriptions = {}
            self.app.report_outcomes = {}
            self.app.exhibit_output = None
            self.app.batch_extras = []
        self.selected.set(min(restored.selected, len(rows) - 1) if restored else 0)
        self.change.pack(side="right")
        self.filter = 0
        self.detail_key = None
        self.poll_detail = None
        self.panel = ttk.Frame(self.view)
        self.panel.grid(row=3, column=0, sticky="nsew")
        self.panel.columnconfigure(0, weight=1)
        self.panel.rowconfigure(1, weight=1)
        toolbar = ttk.Frame(self.panel)
        toolbar.grid(row=0, column=0, columnspan=3, sticky="ew", pady=(4, 6))
        self._metrics(toolbar)
        self.up = ttk.Button(toolbar, text="↑ Move up", style="Row.TButton", command=partial(self._move, -1))
        self.down = ttk.Button(toolbar, text="↓ Move down", style="Row.TButton", command=partial(self._move, 1))
        self.up.pack(side="left")
        self.down.pack(side="left", padx=(5, 10))
        ttk.Button(toolbar, text="Add citation…", image=self.app._image("add"), compound="left",
                   style="Row.TButton", command=self._add_citation).pack(side="left")
        self.show_details = self.root.winfo_width() >= 970 * self.app.scale
        self.panel.bind("<Configure>", self._fit_details)
        self.manual_details = False
        self.details_button = ttk.Button(toolbar, command=self._toggle_details, style="Row.TButton",
                                         image=self.app._image("panel"), compound="left")
        self.details_button.pack(side="right")
        self.detail_panel = ttk.Frame(self.panel, style="Paper.TFrame", padding=10, width=round(218*self.app.scale))
        self.detail_panel.pack_propagate(False)
        ttk.Label(self.detail_panel, text="Evidence details", style="Paper.TLabel").pack(anchor="w", pady=4)
        ttk.Separator(self.detail_panel).pack(fill="x", pady=(4, 6))
        self.detail = tk.Text(self.detail_panel, wrap="word", relief="flat", bg="white", fg=theme.INK,
                              width=1, height=1, font=theme.SMALL, padx=3, state="disabled")
        self.detail.tag_configure("key", foreground=theme.MUTED, spacing1=7)
        self.detail.tag_configure("title", foreground=theme.NAVY, font=theme.SEMIBOLD, spacing3=3)
        bar = ttk.Scrollbar(self.detail_panel, command=self.detail.yview)
        bar.pack(side="right", fill="y")
        self.detail.configure(yscrollcommand=bar.set)
        self.detail.pack(fill="both", expand=True)
        self._set_details()
        self.panel.bind("<Destroy>", self._cancel_details)
        self.canvas = tk.Canvas(self.panel, height=120, width=10, highlightthickness=0, bg="white")
        self.canvas.grid(row=1, column=0, sticky="nsew")
        scroll = ttk.Scrollbar(self.panel, command=self.canvas.yview)
        scroll.grid(row=1, column=1, sticky="ns")
        self.canvas.configure(yscrollcommand=scroll.set, yscrollincrement=24)
        self.body = ttk.Frame(self.canvas, style="Table.TFrame")
        window = self.canvas.create_window(0, 0, window=self.body, anchor="nw")
        self.body.bind("<Configure>", lambda _: self.canvas.configure(scrollregion=self.canvas.bbox("all")))
        horizontal = ttk.Scrollbar(self.panel, command=self.canvas.xview, orient="horizontal")
        self.canvas.configure(xscrollcommand=horizontal.set)

        def fit_columns(event):
            width = max(self.body.winfo_reqwidth(), event.width)
            self.canvas.itemconfigure(window, width=width)
            if width > event.width:
                horizontal.grid(row=2, column=0, sticky="ew")
            else:
                horizontal.grid_remove()

        self.canvas.bind("<Configure>", fit_columns)
        self.root.bind("<MouseWheel>", self._wheel)
        self._row_styles()
        self.hovered = None
        self.frames = {}
        self.parts = {}
        self.painted = {}
        self.body.columnconfigure(3, weight=3)
        self.body.columnconfigure(4, weight=2)
        self.body.columnconfigure(6, weight=4)
        for i, label in enumerate(("", "Use", "Exhibit", "Citation in report", "References",
                                   "Times\ncited", "Matched file", "Match")):
            ttk.Label(self.body, text=label, style="Head.TLabel", padding=(3, 4)).grid(row=0, column=i, sticky="nsew")

        lists = ttk.Frame(self.panel)
        lists.grid(row=3, column=0, columnspan=3, sticky="ew", pady=(6, 7))
        self.missing = self._list(lists, 0, "Citations without a file")
        self.unused = self._list(lists, 1, "Unused files")
        self.unused.bind("<Motion>", self._unused_motion, add="+")
        for sequence in ("<Leave>", "<ButtonPress>", "<MouseWheel>"):
            self.unused.bind(sequence, lambda _event: self.app.quicklook.hide(), add="+")
        actions = ttk.Frame(self.panel)
        actions.grid(row=4, column=0, columnspan=3, sticky="ew")
        self.save = ttk.Button(actions, text="Save list", command=self._save)
        self.save.pack(side="left")
        self.annex = ttk.Button(actions, text="Save annex", command=self._save_annex)
        self.annex.pack(side="left", padx=(8, 0))
        self.preview = ttk.Button(actions, text="  Preview annex", image=self.app._image("preview"), compound="left",
                                  command=self._preview_annex)
        self.preview.pack(side="left", padx=(8, 0))
        self.send = ttk.Button(actions, text="Send to converter", style="Action.TButton", command=self._send)
        self.send.pack(side="right")
        self.widgets = [self._make_row(row) for row in self.rows]
        self._refresh()
        if restored is not None:
            self.root.after_idle(self._show_selected)

    def _metrics(self, toolbar):
        strip = ttk.Frame(toolbar)
        strip.pack(fill="x", pady=(0, 8))
        self.metrics = []
        for i, (label, glyph, color) in enumerate((
            ("Total exhibits", "files", theme.ACTION), ("Matched", "check", theme.GREEN),
            ("Needs review", "warning", theme.AMBER), ("Missing", "cross", theme.RED),
            ("Added", "added", theme.ACTION),
        )):
            strip.columnconfigure(i, weight=1, uniform="counts")
            button = ttk.Button(strip, image=self.app._image(glyph, color, 16), compound="left",
                                command=partial(self._filter, i))
            button.grid(row=0, column=i, padx=(0, 6 if i < 4 else 0), sticky="ew")
            self.metrics.append((button, label))

    @staticmethod
    def _category(row):
        if row.strength == "Unclear" or row.strength == "Weak" or row.shared or row.repeat_check:
            return 2
        if not row.file:
            return 3
        if row.strength == "Added" or row.text == ADDED_CITATION:
            return 4
        return 1

    def _filter(self, index):
        self.filter = 0 if self.filter == index else index
        self._refresh()
        self.canvas.yview_moveto(0)

    def _apply_filter(self):
        groups = {}
        for row in self.rows:
            if row.include:
                category = self._category(row)
                if row.number not in groups or category == 2:
                    groups[row.number] = category
        for i, (button, label) in enumerate(self.metrics):
            count = list(groups.values()).count(i) if i else len(groups)
            if self.filter == i and not count:
                self.filter = 0
            button.configure(text=f"  {count}  {label}", padding=(4, 8))
            button.state(["!disabled" if count or i == 0 else "disabled"])
        for i, (button, _) in enumerate(self.metrics):
            button.configure(style="Selected.Tab.TButton" if i == self.filter else "TButton")
        visible = []
        for i, (row, widgets) in enumerate(zip(self.rows, self.widgets)):
            if not self.filter or groups.get(row.number) == self.filter:
                visible.append(i)
            else:
                self.frames[id(row)].grid_remove()
                for widget in widgets:
                    widget.grid_remove()
        if visible and self.selected.get() not in visible:
            self.selected.set(visible[0])

    def _set_details(self):
        if self.show_details:
            self.detail_panel.grid(row=1, column=2, sticky="nsew", padx=(10, 0))
        else:
            self.detail_panel.grid_remove()
        self.details_button.configure(text="  Hide details" if self.show_details else "  Show details")

    def _fit_details(self, event):
        if not self.manual_details:
            wide = event.width >= 935 * self.app.scale
            if wide != self.show_details:
                self.show_details = wide
                self._set_details()
                self._update_details()

    def _toggle_details(self):
        self.manual_details = True
        self.show_details = not self.show_details
        self._set_details()
        self._update_details()

    def _cancel_details(self, event=None):
        if self.poll_detail:
            self.root.after_cancel(self.poll_detail)
            self.poll_detail = None

    def _update_details(self):
        if not self.show_details or not self.rows:
            return
        row = self.rows[self.selected.get()]
        key = (id(row), row.file, row.number, row.match_status)
        if key == self.detail_key:
            return
        self._cancel_details()
        self.detail_key = key

        def display(lines):
            self.detail.configure(state="normal")
            self.detail.delete("1.0", "end")
            self.detail.insert("end", (row.file.name if row.file else "No file selected") + "\n", "title")
            self.detail.insert("end", (f"Exhibit {row.number}" if row.include else "Excluded") + "\n")
            for title, text in lines:
                if title:
                    self.detail.insert("end", title + "\n", "key")
                self.detail.insert("end", str(text) + "\n")
            self.detail.configure(state="disabled")
            self.detail.yview_moveto(0)

        if not row.file:
            display([("Citation", row.text), ("Match", row.match_status), ("References", ", ".join(row.references))])
            return
        display([("", "Reading…")])
        future = summarize_later(row.file, self.case)
        panel = self.detail_panel

        def collect():
            self.poll_detail = None
            if not panel.winfo_exists() or self.detail_key != key:
                return
            if not future.done():
                self.poll_detail = self.root.after(100, collect)
                return
            try:
                lines = summary_lines(future.result())
            except Exception:
                lines = [("", "Preview unavailable.")]
            display(lines)

        collect()

    def _make_row(self, row):
        # One frame behind the whole row carries its tint across the gaps between cells.
        if True:
            frame = tk.Frame(self.body, background=self.row_colors[""], highlightthickness=0)
            radio = ttk.Radiobutton(self.body, variable=self.selected, value=0, command=self._buttons,
                                    style="ReportRow.TRadiobutton")
            included = tk.BooleanVar(self.body, row.include)
            check = ttk.Checkbutton(self.body, variable=included, command=partial(self._toggle, row, included),
                                    style="ReportRow.TCheckbutton")
            number = ttk.Label(self.body, width=5, anchor="center", style="ReportRow.TLabel")
            citation = ttk.Label(self.body, text=row.text, width=14, font=theme.SMALL, wraplength=108, style="ReportRow.TLabel")
            citation.bind("<Configure>", self._wrap_cell)
            refs = ttk.Label(self.body, text=", ".join(row.references), width=11, font=theme.SMALL, wraplength=90,
                             style="ReportRow.TLabel")
            refs.bind("<Configure>", self._wrap_cell)
            count = ttk.Label(self.body, text=str(len(row.references)), anchor="center", style="ReportRow.TLabel")
            combo = ttk.Combobox(self.body, state="readonly", font=theme.SMALL, width=16, height=14)
            if row.file:
                combo.set(str(row.file.relative_to(self.case)))
            else:
                combo.set("Choose a file…" if row.candidates else "No file")
            combo.configure(postcommand=partial(self._file_options, row, combo))
            self.app.quicklook.bind(combo, partial(self._chosen_look, row))
            combo.bind("<<ComboboxSelected>>", partial(self._choose, row))
            combo.bind("<MouseWheel>", lambda _: "break")
            strength = ttk.Label(self.body, width=14, font=theme.SMALL, wraplength=round(98*self.app.scale), padding=(3, 3), style="ReportRow.TLabel")
            widgets = (radio, check, number, citation, refs, count, combo, strength)
            self.frames[id(row)] = frame
            for part in (frame, *widgets):
                self.parts[str(part)] = row
                part.bind("<Enter>", partial(self._enter, row), add="+")
                part.bind("<Leave>", self._leave, add="+")
                part.bind("<ButtonPress-1>", partial(self._activate, row), add="+")
                part.bind("<FocusIn>", partial(self._activate, row), add="+")
        return widgets

    def _show_selected(self):
        if not self.rows or not self.panel.winfo_exists():
            return
        self.body.update_idletasks()
        target = self.selected.get()
        _, y, _, height = self.body.grid_bbox(0, target + 1)
        top = self.canvas.canvasy(0)
        if y < top or y + height > top + self.canvas.winfo_height():
            self.canvas.yview_moveto(max(0, y - 48) / max(1, self.body.winfo_height()))

    def _add_citation(self):
        """Add a citation the scan missed, with a file chosen from the case folder."""
        window = tk.Toplevel(self.root)
        window.title("Add citation")
        window.transient(self.root)
        body = ttk.Frame(window, padding=16)
        body.pack(fill="both", expand=True)
        body.columnconfigure(0, weight=1)
        text, reference = tk.StringVar(window), tk.StringVar(window)
        ttk.Label(body, text="Citation as written in the report", style="Field.TLabel").grid(sticky="w")
        entry = ttk.Entry(body, textvariable=text, font=FONT, width=70)
        entry.grid(row=1, column=0, sticky="ew", pady=(4, 10))
        ttk.Label(body, text="Page or paragraph (optional), for example p. 15", style="Field.TLabel").grid(
            row=2, column=0, sticky="w")
        ttk.Entry(body, textvariable=reference, font=FONT).grid(row=3, column=0, sticky="ew", pady=(4, 10))
        ttk.Label(body, text="File", style="Field.TLabel").grid(row=4, column=0, sticky="w")
        choice = ttk.Combobox(body, values=self.options, state="readonly", font=FONT, height=16)
        choice.set("No file")
        choice.configure(postcommand=lambda: bind_dropdown(self.app.quicklook, choice, self.paths.get, self.case))
        self.app.quicklook.bind(choice, lambda: (
            ("added", choice.get()), self.paths[choice.get()], [], None, self.case
        ) if choice.get() in self.paths else None)
        choice.grid(row=5, column=0, sticky="ew", pady=(4, 4))
        where = "after the selected row" if self.rows else "to the list"
        ttk.Label(body, text=f"The citation is added {where}. You can move it afterwards.").grid(
            row=6, column=0, sticky="w")
        note = ttk.Label(body, foreground="#a12715")
        note.grid(row=7, column=0, sticky="w", pady=(6, 0))
        actions = ttk.Frame(body)
        actions.grid(row=8, column=0, sticky="e", pady=(10, 0))

        def add():
            wording = " ".join(text.get().split())
            if not wording.strip("()"):
                note.configure(text="Type the citation first.")
                return
            if not (wording.startswith("(") and wording.endswith(")")):
                wording = f"({wording})"
            page = " ".join(reference.get().split())
            file = self.paths.get(choice.get())
            row = Citation(wording, file, "Manual" if file else "No match",
                           references=(page or "Unspecified",))
            index = self.selected.get() + 1 if self.rows else 0
            self.filter = 0
            self.rows.insert(index, row)
            self.widgets.insert(index, self._make_row(row))
            self.selected.set(index)
            window.destroy()
            self._refresh()
            self.root.after_idle(self._show_selected)

        ttk.Button(actions, text="Cancel", command=window.destroy).pack(side="left", padx=(0, 8))
        ttk.Button(actions, text="Add", style="Action.TButton", command=add).pack(side="left")
        window.bind("<Escape>", lambda _: window.destroy())
        window.bind("<Return>", lambda _: add())
        window.update_idletasks()
        x = self.root.winfo_rootx() + max(0, (self.root.winfo_width() - window.winfo_reqwidth()) // 2)
        y = self.root.winfo_rooty() + max(0, (self.root.winfo_height() - window.winfo_reqheight()) // 2)
        window.geometry(f"+{x}+{y}")
        _grab(window)
        entry.focus_set()

    def _row_styles(self):
        style = ttk.Style(self.root)
        base = "white"
        self.row_colors = {"": base, "hover": HOVER, "active": ACTIVE}
        for state, name in ROW_STYLES.items():
            color = self.row_colors[state]
            style.configure(f"{name}.TLabel", background=color)
            for kind in ("TCheckbutton", "TRadiobutton"):
                style.configure(f"{name}.{kind}", background=color)
                style.map(f"{name}.{kind}", background=[("active", color), ("!active", color)])

    def _enter(self, row, _event=None):
        if self.hovered is not row:
            self.hovered = row
            self._paint()

    def _leave(self, _event=None):
        # Moving between cells of one row leaves one widget and enters the next.
        self.root.after(15, self._check_hover)

    def _check_hover(self):
        if not self.rows or not self.panel.winfo_exists():
            return
        x, y = self.root.winfo_pointerxy()
        widget = self.root.winfo_containing(x, y)
        row = self.parts.get(str(widget)) if widget is not None else None
        if row is not self.hovered:
            self.hovered = row
            self._paint()

    def _activate(self, row, _event=None):
        index = next(i for i, other in enumerate(self.rows) if other is row)
        if self.selected.get() != index:
            self.selected.set(index)
            self._buttons()
            self._paint()

    def _paint(self):
        active = self.selected.get()
        for i, (row, widgets) in enumerate(zip(self.rows, self.widgets)):
            state = "active" if i == active else "hover" if row is self.hovered else ""
            if self.painted.get(id(row)) == state:
                continue
            self.painted[id(row)] = state
            self.frames[id(row)].configure(background=self.row_colors[state])
            name = ROW_STYLES[state]
            for widget in widgets:
                if isinstance(widget, ttk.Combobox):
                    continue
                kind = "TLabel" if isinstance(widget, ttk.Label) else widget.winfo_class()
                widget.configure(style=f"{name}.{kind}")

    @staticmethod
    def _wrap_cell(event):
        if str(event.widget.cget("wraplength")) != str(event.width):
            event.widget.configure(wraplength=event.width)

    def _chosen_look(self, row):
        if not row.file:
            return None
        return ("chosen", id(row), str(row.file)), row.file, [], None, self.case

    def _unused_motion(self, event):
        box = event.widget
        index = box.nearest(event.y)
        bounds = box.bbox(index) if index >= 0 else None
        path = self.paths.get(box.get(index)) if bounds and bounds[1] <= event.y <= bounds[1] + bounds[3] else None
        if path is None:
            self.app.quicklook.hide()
            return
        self.app.quicklook.request(event.x_root, event.y_root, ("unused", str(path)), path, case_folder=self.case)

    def _file_options(self, row, combo):
        bind_dropdown(self.app.quicklook, combo, self.paths.get, self.case)
        lead = [NOT_REPEAT] if row.is_repeat else []
        if not row.candidates:
            combo.configure(values=[*lead, *self.options])
            return
        first = [str(path.relative_to(self.case)) for path in row.candidates]
        candidates = set(first)
        others = [name for name in self.paths if name not in candidates]
        combo.configure(values=[*lead, "No file", *first, *others])

    def _file_text(self, row):
        if row.file:
            return str(row.file.relative_to(self.case))
        return "Choose a file…" if row.candidates else "No file"

    def _list(self, parent, column, title):
        parent.columnconfigure(column, weight=1, uniform="lists")
        group = ttk.Frame(parent)
        group.grid(row=0, column=column, sticky="ew", padx=(0, 8))
        group.columnconfigure(0, weight=1)
        ttk.Label(group, text=title, style="Field.TLabel").grid(row=0, column=0, sticky="w", pady=3)
        box = tk.Listbox(group, font=theme.SMALL, width=14, height=2, relief="flat", bd=0, fg=theme.INK,
                         highlightbackground=theme.LINE, highlightthickness=1, exportselection=False)
        box.grid(row=1, column=0, sticky="ew")
        vertical = ttk.Scrollbar(group, command=box.yview)
        vertical.grid(row=1, column=1, sticky="ns")
        horizontal = ttk.Scrollbar(group, command=box.xview, orient="horizontal")
        horizontal.grid(row=2, column=0, sticky="ew")
        box.configure(yscrollcommand=vertical.set, xscrollcommand=horizontal.set)
        return box

    def _wheel(self, event):
        if str(event.widget).startswith(str(self.canvas)):
            self.canvas.yview_scroll(-int(event.delta / 120), "units")

    def _choose(self, row, event):
        value = event.widget.get()
        if value == NOT_REPEAT:
            unjoin(row)
        else:
            choose_file(self.rows, row, self.paths.get(value))
        self._refresh()

    def _toggle(self, row, included):
        row.include = included.get()
        self._refresh()

    def _buttons(self):
        if self.rows:
            self._paint()
        i = self.selected.get()
        self._update_details()
        self.up.state(["disabled" if self.filter or i == 0 else "!disabled"])
        self.down.state(["disabled" if self.filter or i == len(self.rows) - 1 else "!disabled"])

    def _move(self, delta):
        i = self.selected.get()
        target = i + delta
        if not 0 <= target < len(self.rows):
            return
        self.rows.insert(target, self.rows.pop(i))
        self.widgets.insert(target, self.widgets.pop(i))
        self.selected.set(target)
        self._refresh()
        self.body.update_idletasks()
        _, y, _, height = self.body.grid_bbox(0, target + 1)
        top = self.canvas.canvasy(0)
        if y < top or y + height > top + self.canvas.winfo_height():
            self.canvas.yview_moveto(max(0, y - 48) / max(1, self.body.winfo_height()))

    def _refresh(self):
        total = renumber(self.rows)
        used = {r.file for r in self.rows if r.include and r.file}
        pending = []
        unclear = 0
        shared = set()
        repeats = checks = 0
        for i, (row, widgets) in enumerate(zip(self.rows, self.widgets)):
            radio, check, number, citation, refs, count, combo, label = widgets
            radio.configure(value=i)
            number.configure(text=str(row.number or "—"))
            status = row.match_status
            if row.shared:
                shared.add(row.number)
            repeat = row.include and row.is_repeat
            if repeat:
                repeats += 1
                checks += row.repeat_check
            elif row.include and not row.file:
                if row.strength == "Unclear":
                    unclear += 1
                pending.append(f"Exhibit {row.number}  ·  {status}  ·  {row.text}")
            color, tint = {
                1: (theme.GREEN, theme.GREEN_TINT), 2: (theme.AMBER, theme.AMBER_TINT),
                3: (theme.RED, theme.RED_TINT), 4: (theme.ACTION, theme.NAVY_TINT),
            }[self._category(row)]
            if not row.include:
                color, tint = theme.MUTED, theme.HEADING
            label.configure(text=status, foreground=color, background=tint)
            text = self._file_text(row)
            if combo.get() != text:
                combo.set(text)
            frame = self.frames[id(row)]
            frame.grid(row=i + 1, column=0, columnspan=len(widgets), sticky="nsew")
            frame.lower()
            for column, widget in enumerate(widgets):
                widget.grid(row=i + 1, column=column, sticky="ew" if column >= 3 else "", padx=4, pady=3)
        unused = [str(path.relative_to(self.case)) for path in self.files if path not in used]
        for box, values in ((self.missing, pending), (self.unused, unused)):
            box.delete(0, "end")
            box.insert("end", *(values or ["None"]))
        summary = (f"{total} exhibits  ·  {len(pending) - unclear} missing  ·  "
                   f"{unclear} unclear  ·  {len(shared)} shared")
        if repeats:
            summary += f"  ·  {repeats} repeat{'s' if repeats != 1 else ''}"
            if checks:
                summary += f" ({checks} to check)"
        if unclear:
            summary += "  ·  Possible matches appear first after “No file”."
        if self.skipped:
            summary += f"  ·  {self.skipped} unavailable files or folders skipped"
        self._apply_filter()
        self.preview.state(["!disabled" if total else "disabled"])
        self.status.set(summary)
        self.save.state(["!disabled" if total else "disabled"])
        self.annex.state(["!disabled" if total else "disabled"])
        self.send.state(["!disabled" if used else "disabled"])
        self._buttons()
        self._paint()

    def _descriptions(self) -> dict[int, str]:
        """The annex description of each exhibit: the one typed in the batch, or a suggestion."""
        from .gui import ExhibitApp

        found = {}
        self.root.configure(cursor="watch")
        self.root.update_idletasks()
        try:
            for exhibit in exhibits(self.rows):
                typed = self.app.descriptions.get(ExhibitApp._exhibit_key(exhibit))
                if typed is None:
                    usable = exhibit.file is not None and exhibit.problem != "Unclear"
                    typed = suggest(exhibit, summarize(exhibit.file, self.case) if usable else None)[0]
                found[exhibit.number] = typed
        finally:
            self.root.configure(cursor="")
        return found

    def _preview_annex(self):
        try:
            notes = {e.number: exhibit_note(e.problem) for e in exhibits(self.rows)}
            entries = [(n, text, notes[n]) for n, text in sorted(self._descriptions().items())]
            ui.annex_window(self.app, entries, f"{len(entries)} entries from the report review. "
                            "See the batch for conversion results.", self._save_annex)
        except Exception as error:
            messagebox.showerror("Annex preview", str(error), parent=self.root)

    def _save_annex(self):
        report = self.app.report_state.report if self.app.report_state else None
        # Exhibits without a file keep their number, marked so the annex does not suggest a PDF exists.
        notes = {exhibit.number: exhibit_note(exhibit.problem) for exhibit in exhibits(self.rows)}
        entries = [(number, text, notes.get(number, "")) for number, text in sorted(self._descriptions().items())]
        try:
            output = write_annex(entries, self.case, report)
        except Exception as error:
            messagebox.showerror("Could not save the annex", str(error), parent=self.root)
            return
        text = f"Saved {output}\nThe descriptions are suggestions. Check them in Word."
        marked = [str(number) for number, _, note in entries if note]
        if marked:
            text += (f"\nEntries without a file are marked in the annex: {', '.join(marked)}.")
        if self.sync.library_for(output):
            text += "\nOneDrive can sync this file to SharePoint."
        messagebox.showinfo("Annex", text, parent=self.root)

    def _save(self):
        try:
            output = save_list(self.rows, self.case, self._descriptions())
        except Exception as error:
            messagebox.showerror("Could not save list", str(error), parent=self.root)
            return
        text = f"Saved {output}"
        if self.sync.library_for(output):
            text += "\nOneDrive can sync this file to SharePoint."
        messagebox.showinfo("Exhibit list", text, parent=self.root)

    def _send(self):
        found = exhibits(self.rows)
        missing = [f"{exhibit_names(e.number, len(found))[0]} — {e.detail}" for e in found if e.problem]
        if len(missing) == len(found):
            ask_list(self.root, "No convertible files",
                     "None of these exhibits has a file that can be converted.", missing)
            return
        if missing and not ask_list(
            self.root, "Missing exhibits",
            f"{len(missing)} of {len(found)} exhibits have no file to convert. They appear greyed out in the "
            "batch and keep their numbers.",
            missing, "Continue with the other files, or go back to fix them here.", "Continue",
        ):
            return
        if self.app.report_state is not None:
            self.app.report_state.selected = self.selected.get()
        self.app.load_exhibits(found, self.case)

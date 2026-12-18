"""Tkinter desktop window for converting evidence files one at a time or in batches."""

from __future__ import annotations

from collections import Counter
from dataclasses import dataclass
from functools import partial
from itertools import count
import gc
import os
import re
from pathlib import Path
from queue import Empty, Queue
from threading import Thread
import tkinter as tk
from tkinter import filedialog, messagebox, ttk
from tkinter.scrolledtext import ScrolledText

from . import __version__, theme, workspace_ui as ui
from .desktop import APP_ICON, APP_LOGO
from .locations import discover_sync_folders, is_network_path, local_export_folder, output_folder_issue
from .naming import available_path, pdf_name
from .numbering import NumberingDialog
from .office import CALC_EXTENSIONS
from .pipeline import SUPPORTED_EXTENSIONS, convert
from .annex import NOT_CONVERTED, exhibit_note, write_annex
from .describe import ADDED_CITATION, describe_file, suggest
from .quicklook import QuickLook, summarize_later
from .quicklook import bind_dropdown
from .report_list import Citation, anchor, choose_file, exhibit_names, exhibits, reorder
from .runtime import installed_programs
from .settings import Settings
from .theme import GLYPH, NAVY, NAVY_MID, NAVY_TINT, tip


FONT = ("Segoe UI", 10)
ANNEX_FILE = "Annex A - List of exhibits.docx"
# A plain next step for problems people can fix themselves. Matched against the error text.
ADVICE = (
    ("password-protected", "Open the file, save a copy without a password, then add that copy."),
    ("encrypted", "Open the file, save a copy without a password, then add that copy."),
    ("damaged", "Open the file in its own program and save a new copy, then add that copy."),
    ("Stream has ended", "The file looks damaged or incomplete. Get a fresh copy, then add that copy."),
    ("startxref", "The file looks damaged or incomplete. Get a fresh copy, then add that copy."),
    ("EOF marker", "The file looks damaged or incomplete. Get a fresh copy, then add that copy."),
    ("invalid pdf header", "The file looks damaged or incomplete. Get a fresh copy, then add that copy."),
    ("could not be found", "Check that the file has not been moved, renamed or deleted, then add it again."),
    ("Unsupported format", "Save the file as PDF from its own program, then add the PDF."),
    ("only available online", "In File Explorer, right-click the file and choose Always keep on this device."),
    ("LibreOffice was not found", "Install LibreOffice from libreoffice.org, or use the Full installer."),
    ("Microsoft Edge was not found", "Install Microsoft Edge, or use the Full installer."),
    ("timed out", "Close other programs and try this file again on its own."),
    ("too long to fit", "Use a shorter header."),
    ("shorter header", "Use a shorter header."),
)
TIPS = {
    "Original file name": "Drag a name up or down to change the order.",
    "Citation in report": "How the report cites this exhibit. Hover over a row to see every citation.",
    "Header text": "The label stamped at the top of every page of this PDF, for example Exhibit 3. "
                   "Leave it empty for no label.",
    "Output name": "The name of the PDF saved in the output folder.",
    "Description for the annex": "The line for this file in Annex A - List of exhibits. "
                                 "It is filled in from the file. Type to change it.",
    "Status": "What happened to this file the last time you converted.",
}
SHAREPOINT_NOTICE = "Saved to a SharePoint folder. OneDrive will upload these files."
MISSING_STATUS = {
    "No file": "No file",
    "Unclear": "Unclear match",
    "Unsupported": "Unsupported format",
    "Unavailable": "File unavailable",
}
GREYED = "#8a8f98"
READING = "Reading…"
NOT_IN_ANNEX = "Not in Annex A"
LABEL_NUMBER = re.compile(r"(\d+)\s*$")
EXCEL_OPTIONS = (
    ("include_hidden_sheets", "Hidden sheets"),
    ("include_hidden_rows", "Hidden rows"),
    ("include_hidden_columns", "Hidden columns"),
)


@dataclass(frozen=True)
class _Request:
    source: Path
    heading: str
    name: str


@dataclass(frozen=True)
class _Result:
    request: _Request
    destination: Path | None = None
    warnings: tuple[str, ...] = ()
    error: str = ""
    annex: Path | None = None


@dataclass(frozen=True)
class _AnnexPlan:
    """What Annex A will list. Worked out on the Tk thread, so a conversion thread never reads Tk."""
    # (number, description, note, row index). The note is set for an exhibit that has no file.
    entries: tuple[tuple[int, str, str, int], ...]
    left_out: tuple[str, ...] = ()     # Files in the batch that Annex A does not list.
    mismatches: tuple[str, ...] = ()   # PDFs whose header carries another number than their entry.
    report: Path | None = None

    def lines(self, failed: set[int]) -> list[tuple[int, str, str]]:
        """The entries to write. A file that failed to convert is marked too."""
        return [(number, text, note or (NOT_CONVERTED if index in failed else ""))
                for number, text, note, index in self.entries]

    def check(self, failed: set[int], done: set[int]) -> tuple[str, bool]:
        """A short completeness check, and whether it found something to look at before relying on it."""
        missing = [(number, note) for number, _, note, _ in self.entries if note]
        failures = [number for number, _, note, index in self.entries if not note and index in failed]
        converted = sum(not note and index in done and index not in failed for _, _, note, index in self.entries)
        total = len(self.entries)
        pending = total - len(missing) - len(failures) - converted
        parts = [f"{converted} converted" if converted else "",
                 f"{pending} not converted yet" if pending else "",
                 f"{len(missing)} without a file" if missing else "",
                 f"{len(failures)} failed to convert" if failures else ""]
        lines = [f"Annex A check: {total} exhibit{'s' if total != 1 else ''} listed, "
                 + ", ".join(filter(None, parts)) + "."]
        marked = [f"{number} [{note}]" for number, note in missing] + [f"{n} [{NOT_CONVERTED}]" for n in failures]
        if marked:
            lines.append("Entries marked in Annex A because they have no PDF: " + ", ".join(sorted(
                marked, key=lambda text: int(text.split(" ")[0]))) + ".")
        if self.left_out:
            names = ", ".join(self.left_out)
            lines.append(f"Not in Annex A: {names}. "
                         + ("It was" if len(self.left_out) == 1 else "They were")
                         + " added to the batch without an exhibit number.")
        lines.extend(self.mismatches)
        return "\n".join(lines), bool(missing or failures or self.left_out or self.mismatches)


def advice(error: str) -> str:
    """A next step for an error the user can fix, or "" when there is no simple one."""
    folded = error.casefold()
    return next((text for match, text in ADVICE if match.casefold() in folded), "")


def ask_extra_files(parent: tk.Misc, count: int, first_number: int) -> str | None:
    """Ask how files the report does not cite join a report batch: "exhibits", "plain" or None (cancel)."""
    window = tk.Toplevel(parent)
    window.title("Add files to the exhibit batch")
    window.transient(parent)
    window.resizable(False, False)
    answer = tk.StringVar(window, "exhibits")
    chosen: list[str | None] = [None]
    one = count == 1
    them, they = ("it", "It") if one else ("them", "They")
    becomes, keeps, gets = ("becomes", "keeps", "gets") if one else ("become", "keep", "get")
    numbers = (f"Exhibit {first_number}" if one else f"Exhibits {first_number} to {first_number + count - 1}")
    body = ttk.Frame(window, padding=18)
    body.pack(fill="both", expand=True)
    ttk.Label(body, text=("The report does not cite this file." if one else
                          f"The report does not cite these {count} files.") + f" How should {them} be added?",
              style="Field.TLabel", wraplength=470).pack(anchor="w", pady=(0, 10))
    for value, label, detail in (
        ("exhibits", "Add as exhibits (recommended)",
         f"{they} {becomes} {numbers}, after the exhibits from the report. Annex A and the exhibit list "
         f"include {them}, so the PDFs and the annex match."),
        ("plain", "Convert only",
         f"{they} {keeps} {'its' if one else 'their'} own name and {gets} no exhibit number. Annex A does not list "
         f"{them}. The batch shows “{NOT_IN_ANNEX}” beside {them}."),
    ):
        ttk.Radiobutton(body, text=label, value=value, variable=answer).pack(anchor="w")
        ttk.Label(body, text=detail, style="Muted.TLabel", wraplength=450).pack(anchor="w", padx=(24, 0),
                                                                               pady=(0, 10))
    actions = ttk.Frame(body)
    actions.pack(anchor="e", pady=(6, 0))

    def close(value):
        chosen[0] = value
        window.destroy()

    ttk.Button(actions, text="Cancel", command=partial(close, None)).pack(side="left")
    add = ttk.Button(actions, text="Add files", style="Action.TButton", command=lambda: close(answer.get()))
    add.pack(side="left", padx=(8, 0))
    window.bind("<Escape>", lambda _: close(None))
    window.bind("<Return>", lambda _: close(answer.get()))
    window.protocol("WM_DELETE_WINDOW", partial(close, None))
    window.update_idletasks()
    x = parent.winfo_rootx() + max(0, (parent.winfo_width() - window.winfo_reqwidth()) // 2)
    y = parent.winfo_rooty() + max(0, (parent.winfo_height() - window.winfo_reqheight()) // 3)
    window.geometry(f"+{x}+{y}")
    try:
        window.grab_set()
    except tk.TclError:
        pass
    add.focus_set()
    parent.wait_window(window)
    return chosen[0]


class _NameFields:
    def __init__(self, parent: tk.Misc, source: Path | None, exhibit=None) -> None:
        # source is None for an exhibit from a report that has no file to convert.
        self.source = source
        self.exhibit = exhibit
        self.heading = tk.StringVar(parent)
        self.name = tk.StringVar(parent, pdf_name("", source.name) if source else "")
        missing = MISSING_STATUS.get(exhibit.problem, "No file") if exhibit and not source else ""
        self.status = tk.StringVar(parent, missing or "Pending")
        self.selected = tk.BooleanVar(parent, False)
        self._edited = False
        self._autofilling = False
        self.numbered = False  # The output name came from Number files.
        self.auto_heading: str | None = None
        self.auto_name: str | None = None
        # Description for the annex: the suggestion is kept apart so a typed one can be recognised.
        self.description = tk.StringVar(parent, "")
        self.auto_description: str | None = None
        self.check_reason = ""
        self.check = tk.StringVar(parent, "")
        # The batch table sets this to restyle the row's status cell when the status changes.
        self.on_change = None
        self._description_trace = self.description.trace_add("write", self._on_description)
        self._heading_trace = self.heading.trace_add("write", self._on_heading)
        self._name_trace = self.name.trace_add("write", self._on_name)
        self._status_trace = self.status.trace_add("write", self._changed)
        self._check_trace = self.check.trace_add("write", self._changed)

    def _changed(self, *_args) -> None:
        if self.on_change is not None:
            self.on_change(self)

    def _on_heading(self, *_args) -> None:
        if not self._edited and self.source is not None:
            self._autofilling = True
            self.name.set(pdf_name(self.heading.get(), self.source.name))
            self._autofilling = False

    def _on_name(self, *_args) -> None:
        if not self._autofilling:
            self._edited = True

    def _on_description(self, *_args) -> None:
        own = self.typed_description() is not None
        self.check.set("Check" if self.check_reason and not own else "")

    def typed_description(self) -> str | None:
        """The description the user typed, or None while it still shows the suggestion."""
        text = self.description.get()
        if self.auto_description is None:
            return text if text else None
        return text if text != self.auto_description else None

    def set_suggestion(self, text: str, needs_check: bool, reason: str) -> None:
        typed = self.typed_description()
        self.auto_description = text
        self.check_reason = reason if needs_check else ""
        if typed is None:
            self.description.set(text)
        self._on_description()

    def custom_names(self) -> tuple[str | None, str | None]:
        """The header and file name the user typed, or None where the numbered name is unchanged."""
        heading, name = self.heading.get(), self.name.get()
        return (heading if heading != self.auto_heading else None,
                name if name != self.auto_name else None)

    def apply_number(self, heading: str, filename: str) -> None:
        """Give an exhibit its numbered names, keeping a header or file name the user typed."""
        custom_heading, custom_name = self.custom_names() if self.auto_heading is not None else (None, None)
        if custom_heading is None:
            self.heading.set(heading)
        if custom_name is None:
            self.name.set(filename)
        self.auto_heading, self.auto_name = heading, filename

    def set_numbered_name(self, filename: str, include_header: bool) -> None:
        self.numbered = True
        if include_header:
            self._edited = False
            self.heading.set(filename[:-4])
        else:
            self.name.set(filename)
        self.status.set("Pending")

    def request(self) -> _Request:
        name = pdf_name(self.name.get(), self.source.name)
        if self.name.get() != name:
            self.name.set(name)
        return _Request(self.source, self.heading.get(), name)

    def dispose(self) -> None:
        self.heading.trace_remove("write", self._heading_trace)
        self.name.trace_remove("write", self._name_trace)
        self.description.trace_remove("write", self._description_trace)
        self.status.trace_remove("write", self._status_trace)
        self.check.trace_remove("write", self._check_trace)
        self.on_change = None


class _TableRow:
    """The widgets that show one batch row, kept while the row stays in the list."""
    _serials = count()

    def __init__(self, label: str, missing: bool, band: str) -> None:
        self.label, self.missing, self.band = label, missing, band
        self.index: int | None = None
        self.serial = next(self._serials)  # Creation order, which is also stacking and Tab order.
        self.cells: list[tk.Widget] = []  # Grid cells in column order.
        self.decor: list[tk.Widget] = []  # The stripe behind the row, then the tags placed on cells.
        self.stripe = self.check = self.name = self.heading = self.output = self.status = None
        self.description = self.citation = None
        self.look = ""

    def destroy(self) -> None:
        for widget in (*self.decor, *self.cells):
            widget.destroy()

    def restack(self) -> None:
        for widget in (self.stripe, *self.cells, *self.decor[1:]):
            widget.lift()
        self.serial = next(self._serials)


class _Steps(tk.Frame):
    """The three steps of a conversion screen, with the current one highlighted."""

    def __init__(self, parent: tk.Misc, labels: tuple[str, str, str]) -> None:
        super().__init__(parent, background=theme.PAGE)
        self.parts = []
        size = round(22 * theme.scale(parent))
        for index, label in enumerate(labels, 1):
            if index > 1:
                tk.Label(self, text="›", background=theme.PAGE, foreground="#9aa1a9",
                         font=("Segoe UI", 12)).pack(side="left", padx=10)
            dot = tk.Canvas(self, width=size, height=size, highlightthickness=0, background=theme.PAGE)
            dot.pack(side="left", padx=(0, 6))
            text = tk.Label(self, text=label, background=theme.PAGE, font=FONT)
            text.pack(side="left")
            self.parts.append((dot, text, index, size))
        self.current = 0

    def show(self, current: int, finished: bool = False) -> None:
        self.current = 4 if finished else current
        icons = theme.icon_font(self)
        for dot, text, index, size in self.parts:
            dot.delete("all")
            done = index < current or finished
            here = index == current and not finished
            fill, outline, colour = ((theme.GREEN_TINT, "#97C459", theme.GREEN) if done else
                                     (NAVY, NAVY, "white") if here else ("white", "#b4b8be", theme.MUTED))
            dot.create_oval(1, 1, size - 1, size - 1, fill=fill, outline=outline)
            if done and icons:
                dot.create_text(size / 2, size / 2, text=GLYPH["check"], fill=colour, font=(icons, 8))
            else:
                dot.create_text(size / 2, size / 2, text=str(index), fill=colour, font=("Segoe UI", 9, "bold"))
            text.configure(foreground=NAVY if here else theme.INK if done else theme.MUTED,
                           font=("Segoe UI", 10, "bold") if here else FONT)


class ExhibitApp:
    def __init__(self, root: tk.Tk, settings: Settings | None = None, desktop=None) -> None:
        # Finalize widgets from any previous window on Tk's thread, before starting workers.
        gc.collect()
        self.root = root
        # Without settings nothing is remembered between sessions (tests pass none).
        self.prefs = settings or Settings()
        # Windows taskbar progress and finished notices; None when running tests.
        self.desktop = desktop
        self.screen = "home"
        self.finished = False
        self.steps: _Steps | None = None
        self.empty_zone: tk.Widget | None = None
        self.done_panel: tk.Widget | None = None
        self.row_decor: list[tk.Widget] = []
        self.drop_ready = False
        self.events = Queue()
        self.busy = False
        self.rows: list[_NameFields] = []
        self.open_folder: Path | None = None
        # The report review behind a batch of exhibits, so Back can return to it.
        self.report_state = None
        self.custom_names: dict = {}
        self.descriptions: dict = {}
        self.description_jobs: list = []
        self.exhibit_output: Path | None = None
        # Files added to a report batch without an exhibit number, kept while the user visits the review.
        self.batch_extras: list[tuple] = []
        self.exhibit_mode = False
        # Whether Convert all (or Convert) also saves Annex A. Remembered between sessions.
        self.annex_choice = tk.BooleanVar(root, self.prefs.annex)
        self.annex_choice.trace_add("write", self._annex_choice_changed)
        self.summary_window: tk.Toplevel | None = None
        self.root.title("Exhibit PDF Converter")
        theme.configure(root, FONT)
        self.scale = theme.scale(root)
        width = min(round(1150 * self.scale), root.winfo_screenwidth() - 40)
        height = min(round(860 * self.scale), root.winfo_screenheight() - 90)
        self.root.minsize(min(round(800 * self.scale), width), min(round(600 * self.scale), height))
        self.root.geometry(f"{width}x{height}")
        self.root.protocol("WM_DELETE_WINDOW", self._close)
        if APP_ICON.is_file():
            try:
                self.root.iconbitmap(default=str(APP_ICON))
            except tk.TclError:
                pass
        self.images = {}
        self.standard = {}
        self.report_outcomes = {}
        self.last_report_batch = False
        self.desc_timer = None
        # Every screen sits in this frame, so a file dropped anywhere on the window arrives here.
        self.shell = tk.Frame(root, background=theme.PAGE)
        self.shell.pack(fill="both", expand=True)
        # Bound to the shell, not the window: a window binding runs for every widget inside it,
        # hundreds of times on each resize of a long batch and on every change of screen.
        self.shell.bind("<Destroy>", self._shutdown_view, add="+")
        self._make_menu()
        self.shell.bind("<Configure>", self._compact_shell, add="+")
        self.view = ttk.Frame(self.shell)
        self._enable_drop()
        self._bind_shortcuts()
        self.quicklook = QuickLook(root, FONT)
        self.show_home()

    def _annex_choice_changed(self, *_args) -> None:
        self.prefs.annex = bool(self.annex_choice.get())
        self.prefs.save()
        if self.screen == "conversion" and self.batch:
            self._update_summary()

    def _image(self, name: str, colour: str = NAVY, size: int = 16):
        return theme.glyph_image(self.root, name, colour, size)

    def _logo(self, size: int):
        key = ("logo", size)
        if key not in self.images:
            try:
                from PIL import Image, ImageTk

                pixels = round(size * self.scale)
                with Image.open(APP_LOGO) as logo:
                    self.images[key] = ImageTk.PhotoImage(logo.resize((pixels, pixels), Image.LANCZOS),
                                                          master=self.root)
            except (ImportError, OSError):
                self.images[key] = None
        return self.images[key]

    # Menus, shortcuts and dropped files ---------------------------------------------------------

    def _make_menu(self) -> None:
        menu = tk.Menu(self.root)
        files = tk.Menu(menu, tearoff=False)
        files.add_command(label="Home", command=partial(self.navigate, 0))
        files.add_command(label="Try with sample files", command=self.try_samples)
        files.add_separator()
        files.add_command(label="Exit", command=self._close)
        menu.add_cascade(label="File", menu=files, underline=0)
        guide = tk.Menu(menu, tearoff=False)
        guide.add_command(label="How it works", command=self.show_how_it_works)
        guide.add_command(label="Full guide", command=self._open_guide)
        guide.add_command(label="Keyboard shortcuts", command=self.show_shortcuts)
        guide.add_separator()
        guide.add_command(label="About Exhibit PDF Converter", command=self.show_about)
        menu.add_cascade(label="Help", menu=guide, underline=0)
        ui.shell(self, files, guide)

    def _bind_shortcuts(self) -> None:
        self.root.bind_all("<Control-o>", lambda _e: self._shortcut(self._pick_files))
        self.root.bind_all("<Control-Return>", lambda _e: self._shortcut(self._start_conversion))
        self.root.bind_all("<Alt-Up>", lambda _e: self._shortcut(partial(self._move_checked, -1), batch=True))
        self.root.bind_all("<Alt-Down>", lambda _e: self._shortcut(partial(self._move_checked, 1), batch=True))
        self.root.bind_all("<Delete>", self._delete_key)
        for key in ("<Control-f>", "<Control-F>"):
            self.root.bind_all(key, lambda _e: self._shortcut(self._focus_search, batch=True))

    def _shortcut(self, action, batch: bool = False):
        if self.screen == "conversion" and not self.busy and (self.batch or not batch):
            if self._modal_open():
                return None
            action()
            return "break"
        return None

    def _modal_open(self) -> bool:
        return any(isinstance(w, tk.Toplevel) and w.winfo_viewable() and w.grab_current()
                   for w in self.root.winfo_children())

    def _delete_key(self, event):
        # Delete keeps its usual meaning while typing in a field.
        if isinstance(event.widget, (ttk.Entry, tk.Entry, ttk.Combobox, tk.Text)):
            return None
        if self.screen == "conversion" and self.batch and not self.busy:
            selected = {row for row in self.rows if row.selected.get()}
            if selected:
                self._remove_rows(selected)
                return "break"
        return None

    def _enable_drop(self) -> None:
        """Accept files dragged from File Explorer. Without the drag-and-drop add-on this does nothing."""
        try:
            from tkinterdnd2 import DND_FILES, TkinterDnD

            TkinterDnD._require(self.root)
            self.shell.drop_target_register(DND_FILES)
            self.shell.dnd_bind("<<Drop>>", self._on_drop)
            self.drop_ready = True
        except Exception:
            self.drop_ready = False

    def _on_drop(self, event):
        try:
            paths = [Path(item) for item in self.root.tk.splitlist(event.data) if item]
        except tk.TclError:
            paths = []
        self.add_dropped(paths)
        return getattr(event, "action", "copy")

    def add_dropped(self, paths: list[Path]) -> None:
        """Add files or folders dropped on the window to the current conversion screen."""
        if self.busy or self.screen == "report" or not paths or self._modal_open():
            self.root.bell()
            return
        files, skipped = [], 0
        for path in paths:
            path = path.absolute()
            if is_network_path(path):
                skipped += 1
                continue
            if path.is_dir():
                try:
                    with os.scandir(path) as entries:
                        found = sorted((Path(e.path) for e in entries if e.is_file(follow_symlinks=False)),
                                       key=lambda file: file.name.casefold())
                except OSError:
                    found = []
                files.extend(found)
            elif path.is_file():
                files.append(path)
        supported = [f for f in dict.fromkeys(files) if f.suffix.casefold() in SUPPORTED_EXTENSIONS]
        skipped += len(files) - len(supported)
        if not supported:
            if self.screen == "conversion":
                self._set_result("None of the dropped files can be converted. "
                                 "Drop PDF, Word, Excel, PowerPoint, email or image files.")
            else:
                self.root.bell()
            return
        batch = len(supported) > 1 or any(path.is_dir() for path in paths)
        if self.screen == "home" or (self.screen == "conversion" and batch and not self.batch):
            self.show_conversion(batch)
        if self.batch:
            self._set_sources(supported, supported[0].parent / "Converted")
        else:
            self._set_sources(supported[:1], supported[0].parent / "Converted")
        if skipped:
            note = (f"Skipped {skipped} file{'s' if skipped != 1 else ''} that cannot be converted "
                    "or are on a network share.")
            current = self.result_text.get("1.0", "end-1c")
            self._set_result("\n".join(filter(None, (current, note))))

    # Help ---------------------------------------------------------------------------------------

    def _dialog(self, title: str) -> tuple[tk.Toplevel, ttk.Frame]:
        window = tk.Toplevel(self.root)
        window.title(title)
        window.transient(self.root)
        window.resizable(False, False)
        window.bind("<Escape>", lambda _e: window.destroy())
        body = ttk.Frame(window, padding=(22, 18))
        body.pack(fill="both", expand=True)
        return window, body

    def _place(self, window: tk.Toplevel) -> None:
        window.update_idletasks()
        x = self.root.winfo_rootx() + (self.root.winfo_width() - window.winfo_reqwidth()) // 2
        y = self.root.winfo_rooty() + (self.root.winfo_height() - window.winfo_reqheight()) // 3
        window.geometry(f"+{max(0, x)}+{max(0, y)}")
        window.focus_set()

    def show_about(self) -> None:
        window, body = self._dialog("About Exhibit PDF Converter")
        logo = self._logo(48)
        if logo:
            tk.Label(body, image=logo).pack(pady=(0, 8))
        ttk.Label(body, text=f"Exhibit PDF Converter {__version__}", style="Field.TLabel",
                  font=("Segoe UI", 12, "bold")).pack()
        for line in ("Converts evidence files to labelled PDFs and builds Annex A.",
                     "Works entirely on this computer. Nothing is uploaded.",
                     "Free software under the GNU Affero General Public License 3.0."):
            ttk.Label(body, text=line, style="Muted.TLabel").pack(pady=(4, 0))
        actions = ttk.Frame(body)
        actions.pack(pady=(16, 0))
        licences = self._install_root() / "Source and licenses" if self._install_root() else None
        if licences and licences.is_dir():
            ttk.Button(actions, text="Licences and source",
                       command=partial(self._open_path, licences)).pack(side="left", padx=(0, 8))
        ttk.Button(actions, text="Close", command=window.destroy).pack(side="left")
        self._place(window)

    def show_how_it_works(self) -> None:
        window, body = self._dialog("How it works")
        sections = (
            ("Convert one file", "Choose or drag in a file, check the label and name, then select Convert."),
            ("Convert a batch", "Add files or a folder, put them in order, number them if you like, "
                                "check each description, then select Convert all. Annex A and a "
                                "conversion log are saved with the PDFs."),
            ("Build exhibit list from report", "Choose the Word report, or a list of citations you typed in "
                                               "Notepad or Word, and the case folder. The converter finds "
                                               "each cited file, numbers the exhibits in the order they are "
                                               "cited and describes them for Annex A."),
            ("Your files stay where they are", "Originals are never changed. Everything happens on this "
                                               "computer."),
        )
        for title, text in sections:
            ttk.Label(body, text=title, style="Field.TLabel").pack(anchor="w", pady=(8, 2))
            ttk.Label(body, text=text, wraplength=round(440 * self.scale), justify="left").pack(anchor="w")
        ttk.Button(body, text="Close", command=window.destroy).pack(anchor="e", pady=(16, 0))
        self._place(window)

    def show_shortcuts(self) -> None:
        window, body = self._dialog("Keyboard shortcuts")
        for keys, action in (("Ctrl+O", "Add files, or choose a file"), ("Ctrl+Enter", "Convert all, or Convert"),
                             ("Alt+Up / Alt+Down", "Move the ticked rows"),
                             ("Ctrl+F", "Search the batch (Esc clears the search)"),
                             ("Delete", "Remove the ticked rows from the list (your files are kept)")):
            row = ttk.Frame(body)
            row.pack(fill="x", pady=2)
            ttk.Label(row, text=keys, style="Field.TLabel", width=18).pack(side="left")
            ttk.Label(row, text=action).pack(side="left")
        ttk.Button(body, text="Close", command=window.destroy).pack(anchor="e", pady=(14, 0))
        self._place(window)

    @staticmethod
    def _install_root() -> Path | None:
        app = installed_programs()
        return app.parent if app else None

    def _open_guide(self) -> None:
        root = self._install_root()
        guide = root / "Read me first.txt" if root else Path(__file__).resolve().parents[1] / "README.txt"
        if guide.is_file():
            self._open_path(guide)
        else:
            self.show_how_it_works()

    def _open_path(self, path: Path) -> None:
        try:
            os.startfile(path)
        except OSError as error:
            messagebox.showerror("Could not open", str(error), parent=self.root)

    def try_samples(self) -> None:
        """Open a batch of made-up practice files."""
        if self.busy:
            return
        from .samples import make_samples

        try:
            files = make_samples()
        except Exception as error:
            messagebox.showerror("Could not create the sample files", str(error), parent=self.root)
            return
        self.show_conversion(True)
        self._set_sources(files, files[0].parent / "Converted")
        self._set_result("These are made-up practice files. Try dragging the rows into a new order, "
                         "Number files…, editing a description, then Convert all.")

    def _new_view(self, padding=(18, 10)) -> None:
        if self.desc_timer:
            self.root.after_cancel(self.desc_timer)
            self.desc_timer = None
        self.description_jobs.clear()
        self.quicklook.hide()
        self._close_summary()
        for row in self.rows:
            row.dispose()
        self.rows.clear()
        self.row_decor.clear()
        self.view.destroy()
        self.report_view = None
        self.steps = self.empty_zone = self.done_panel = None
        self.finished = False
        self.view = ttk.Frame(self.shell, padding=padding)
        self.view.pack(fill="both", expand=True)
        self.view.columnconfigure(0, weight=1)
        self.root.unbind("<MouseWheel>")
        if getattr(self, "drag_timer", None) is not None:
            self._cancel_scroll()
        if self.desktop is not None:
            self.desktop.progress(0, 0)

    def show_home(self) -> None:
        if self.busy:
            return
        self._new_view(padding=0)
        self.screen = "home"
        ui.select_tab(self, 0)
        ui.home(self)

    def _compact_shell(self, event):
        if event.widget is not self.shell:
            return
        compact = event.height < 710 * self.scale
        if compact and self.footer.winfo_manager():
            self.footer.pack_forget()
            self.footer_line.pack_forget()
        elif not compact and not self.footer.winfo_manager():
            # Footer first, so it sits at the very bottom with its divider line above it.
            self.footer.pack(side="bottom", fill="x", before=self.view)
            self.footer_line.pack(side="bottom", fill="x", before=self.view)

    def _shutdown_view(self, event):
        if event.widget is self.shell and self.desc_timer:
            self.root.after_cancel(self.desc_timer)
            self.desc_timer = None

    def _remember_view(self):
        if self.screen != "conversion":
            return
        if self.exhibit_mode:
            self._remember_batch()
        else:
            self.standard[self.batch] = (self.folder_text.get(), [
                (r.source, r.heading.get(), r.name.get(), r._edited, r.numbered, r.typed_description(),
                 r.selected.get(), r.status.get()) for r in self.rows
            ])

    def navigate(self, index):
        """Switch workspaces without throwing away a prepared batch or edited fields."""
        if self.busy or self._modal_open():
            return
        current = 0 if self.screen == "home" else 3 if self.screen == "report" else 2 if self.batch else 1
        if current == index:
            return
        self._remember_view()
        if index == 0:
            self.show_home()
        elif index == 3:
            self.show_report()
        elif index == 2 and self.last_report_batch and self.report_state:
            self.load_exhibits(exhibits(self.report_state.rows), self.report_state.case)
        else:
            self._standard_view(index == 2)

    def _standard_view(self, batch):
        self.show_conversion(batch)
        if batch not in self.standard:
            return
        folder, fields = self.standard[batch]
        if not fields:
            return
        self._set_sources([f[0] for f in fields], Path(folder))
        self.folder_text.set(folder)
        for row, (_, label, name, edited, numbered, description, ticked, status) in zip(self.rows, fields):
            row.heading.set(label)
            row.name.set(name)
            row._edited, row.numbered = edited, numbered
            if description is not None:
                row.description.set(description)
            row.selected.set(ticked)
            row.status.set(status)
        if batch:
            self._selection_changed()

    def _toggle_mode(self):
        if self.busy:
            return
        self._remember_view()
        if self.exhibit_mode:
            self._standard_view(True)
        elif self.report_state:
            self.load_exhibits(exhibits(self.report_state.rows), self.report_state.case)
        else:
            self.show_report()

    def _card(self, parent: tk.Misc, glyph: str, title: str, hint: str, command) -> tk.Frame:
        """A large home-screen button with an icon and a one-line explanation."""
        card = tk.Frame(parent, background="white", highlightthickness=1, highlightbackground=theme.LINE,
                        highlightcolor=NAVY, cursor="hand2", takefocus=True)
        badge = tk.Frame(card, background="white")
        badge.pack(fill="x", padx=16, pady=(16, 10))
        tk.Label(badge, image=ui.artwork(self, glyph, 49, 49), bg="white").pack(side="left")
        tk.Label(badge, image=self._image("right", theme.ACTION, 20), bg="white").pack(side="right", anchor="n")
        words = tk.Frame(card, background="white")
        words.pack(fill="x", padx=18, pady=(0, 20))
        heading = tk.Label(words, text=title, background="white", foreground=NAVY, width=1, anchor="w",
                           justify="left", wraplength=240, font=("Segoe UI Semibold", 13))
        heading.pack(fill="x")
        subtitle = tk.Label(words, text=hint, background="white", foreground=theme.MUTED, font=FONT,
                            width=1, anchor="w", justify="left", wraplength=230)
        subtitle.pack(fill="x", pady=(6, 0))

        def fit(event):
            for label in (heading, subtitle):
                label.configure(wraplength=max(50, event.width - 6))

        words.bind("<Configure>", fit)
        parts = (card, badge, words, *badge.winfo_children(), *words.winfo_children())
        widgets = parts
        card.hovered = False

        def pointer_inside() -> bool:
            try:
                under = card.winfo_containing(*card.winfo_pointerxy())
            except (KeyError, tk.TclError):
                return False
            return under is not None and (str(under) == str(card) or str(under).startswith(f"{card}."))

        def paint(hovered: bool) -> None:
            # Moving between the card's own labels fires Leave then Enter. Repaint only on a
            # real change so the colours never flicker, and the card's size never changes.
            if not card.winfo_exists() or hovered == card.hovered:
                return
            card.hovered = hovered
            colour = NAVY_TINT if hovered else "white"
            for widget in widgets:
                widget.configure(background=colour)
            card.configure(highlightbackground=NAVY_MID if hovered else theme.LINE)

        for widget in parts:
            widget.bind("<Enter>", lambda _e: paint(True), add="+")
            widget.bind("<Leave>", lambda _e: card.after_idle(lambda: paint(pointer_inside())), add="+")
            widget.bind("<Button-1>", lambda _e: command(), add="+")
        card.bind("<Return>", lambda _e: command())
        card.bind("<space>", lambda _e: command())
        card.invoke = command
        return card

    def show_report(self):
        from .report_view import ReportView

        if self.busy:
            return
        if self.screen == "conversion":
            self._remember_view()
        self._new_view()
        self.screen = "report"
        ui.select_tab(self, 3)
        self.report_view = ReportView(self, self.report_state)

    def load_exhibits(self, found, folder):
        """Open the batch with every exhibit in report order. Exhibits without a file are greyed out."""
        self.show_conversion(True, exhibit_mode=True)
        output = self.exhibit_output or folder / "Converted"
        message = ""
        if issue := output_folder_issue(output, self.sync, automatic=True):
            output = local_export_folder()
            message = f"{issue}\nUsing a local Converted folder instead."
        self.folder_text.set(str(output))
        for exhibit in found:
            row = _NameFields(self.root, None if exhibit.problem else exhibit.file, exhibit)
            self.rows.append(row)
        self._number_exhibits()
        numbered = {exhibit.file for exhibit in found}
        extras = []
        for source, heading, name, typed in self.batch_extras:
            if source in numbered:
                continue
            row = _NameFields(self.root, source)
            row.heading.set(heading)
            if name != row.name.get():
                row.name.set(name)
            self.rows.append(row)
            extras.append((row, typed))
        for row in self.rows:
            if not row.exhibit:
                continue
            heading, name = self.custom_names.get(self._exhibit_key(row.exhibit), (None, None))
            if heading is not None:
                row.heading.set(heading)
            if name is not None:
                row.name.set(name)
        self._fill_descriptions()
        for row in self.rows:
            typed = self.descriptions.get(self._exhibit_key(row.exhibit)) if row.exhibit else None
            if typed is not None:
                row.description.set(typed)
        for row, typed in extras:
            if typed is not None:
                row.description.set(typed)
        for row in self.rows:
            outcome = self.report_outcomes.get((row.source, row.heading.get(), row.name.get(), self.folder_text.get()))
            if outcome:
                row.status.set(outcome[0])
                row.selected.set(outcome[1])
        self._refresh_batch()
        missing = sum(row.source is None for row in self.rows)
        if missing:
            message = "\n".join(filter(None, (
                ("1 exhibit has no file to convert. It is greyed out and keeps its number." if missing == 1 else
                 f"{missing} exhibits have no file to convert. They are greyed out and keep their numbers."),
                message)))
        self._set_result(message)

    @staticmethod
    def _exhibit_key(exhibit):
        return str(exhibit.file) if exhibit.file else id(exhibit.citations[0])

    def _number_exhibits(self) -> None:
        exhibits = [row for row in self.rows if row.exhibit]
        for row in exhibits:
            row.apply_number(*exhibit_names(row.exhibit.citations[0].number, len(exhibits)))

    def _fill_descriptions(self) -> None:
        """Suggest a description for each row that has none yet, reading files on a worker thread."""
        case = self.report_state.case if self.exhibit_mode and self.report_state else None
        started = not self.description_jobs
        for row in self.rows:
            if row.auto_description is not None:
                continue
            path = row.source or (row.exhibit.file if row.exhibit and row.exhibit.problem != "Unclear" else None)
            if path is None:
                row.set_suggestion(*self._suggestion(row, None))
                continue
            row.set_suggestion(READING, False, "")
            self.description_jobs.append((row, summarize_later(path, case)))
        if started and self.description_jobs:
            self.desc_timer = self.root.after(80, self._collect_descriptions)

    def _collect_descriptions(self) -> None:
        self.desc_timer = None
        waiting = []
        for row, future in self.description_jobs:
            if row not in self.rows:
                continue
            if future.done():
                try:
                    summary = future.result()
                except Exception:
                    summary = None
                row.set_suggestion(*self._suggestion(row, summary))
            else:
                waiting.append((row, future))
        self.description_jobs = waiting
        if waiting:
            self.desc_timer = self.root.after(80, self._collect_descriptions)

    def _suggestion(self, row: _NameFields, summary) -> tuple[str, bool, str]:
        """A report batch describes the exhibit from its citation; otherwise the file describes itself."""
        if self.exhibit_mode:
            return suggest(row.exhibit, summary)
        return describe_file(summary, row.source), False, ""

    def _annex_items(self) -> list[tuple[int, str, _NameFields]]:
        """Each Annex A entry: its number, its description and the row it comes from."""
        items = []
        if not self.exhibit_mode:
            # Without a report the annex follows the list: one numbered entry per file, in order.
            # When the headers number the files on from another start, such as Annex 010, so does the annex.
            rows = [row for row in self.rows if row.source is not None]
            numbers = [self._label_number(row) for row in rows]
            first = numbers[0] if numbers and None not in numbers else 1
            if not first or numbers != list(range(first, first + len(rows))):
                first = 1
            for row in rows:
                text = " ".join(row.description.get().split())
                if not text or text == READING:
                    text = describe_file(None, row.source)
                items.append((first + len(items), text, row))
            return items
        for row in self.rows:
            if not row.exhibit:
                continue
            text = " ".join(row.description.get().split())
            if not text or text == READING:
                text = suggest(row.exhibit, None)[0]
            items.append((row.exhibit.citations[0].number, text, row))
        return sorted(items, key=lambda item: item[0])

    def _annex_entries(self) -> list[tuple[int, str]]:
        return [(number, text) for number, text, _ in self._annex_items()]

    @staticmethod
    def _label_number(row: _NameFields) -> int | None:
        """The number a PDF is labelled with: from its header, or from a name given by Number files."""
        text = row.heading.get().strip() or (Path(row.name.get()).stem if row.numbered else "")
        found = LABEL_NUMBER.search(text)
        return int(found.group(1)) if found else None

    def _annex_plan(self) -> _AnnexPlan:
        items = self._annex_items()
        index = {id(row): position for position, row in enumerate(self.rows)}
        entries = tuple((number, text, exhibit_note(row.exhibit.problem if row.exhibit else "No file")
                         if row.source is None else "", index[id(row)]) for number, text, row in items)
        listed = {id(row) for _, _, row in items}
        left_out = tuple(row.source.name for row in self.rows if row.source is not None and id(row) not in listed)
        mismatches = []
        if not self.exhibit_mode:
            for number, _, row in items:
                label = self._label_number(row)
                if label is not None and label != number:
                    shown = row.heading.get().strip() or row.name.get()
                    mismatches.append(f"Check the numbering: entry {number} in Annex A is the PDF labelled {shown}. "
                                      "Annex A numbers the files in the order of the list.")
            if len(mismatches) > 3:
                mismatches[3:] = [f"{len(mismatches) - 3} more PDFs are labelled with other numbers."]
        return _AnnexPlan(entries, left_out, tuple(mismatches), self._annex_report())

    def _row_outcomes(self) -> tuple[set[int], set[int]]:
        """Rows whose last conversion failed, and rows whose PDF was saved."""
        failed = {i for i, row in enumerate(self.rows) if row.status.get() == "Failed"}
        done = {i for i, row in enumerate(self.rows) if row.status.get().startswith("Saved")}
        return failed, done

    def _preview_annex(self):
        if self.busy or not self.rows:
            return
        plan = self._annex_plan()
        failed, done = self._row_outcomes()
        check, _ = plan.check(failed, done)
        ui.annex_window(self, plan.lines(failed), check, self._save_annex)

    def _save_annex(self) -> None:
        if self.busy or not self.rows:
            return
        folder = Path(self.folder_text.get().strip().strip('"'))
        if issue := output_folder_issue(folder, self.sync):
            self._set_result(issue)
            return
        plan = self._annex_plan()
        if not plan.entries:
            self._set_result("Annex A has no exhibits to list yet.")
            return
        failed, done = self._row_outcomes()
        check, attention = plan.check(failed, done)
        if attention and not messagebox.askokcancel(
                "Check Annex A", f"{check}\n\nSave Annex A anyway?", icon="warning", parent=self.root):
            self._set_result(f"Annex A was not saved.\n\n{check}")
            return
        try:
            path = write_annex(plan.lines(failed), folder, plan.report)
        except (OSError, ValueError) as error:
            self._set_result(f"Could not save the annex.\n{error}")
            return
        self.open_folder = folder
        self.open_button.state(["!disabled"])
        self._set_result(f"Annex saved to {path}\n\n{check}")

    def _annex_report(self) -> Path | None:
        """The report whose font the annex uses, when the batch came from one."""
        return self.report_state.report if self.exhibit_mode and self.report_state else None

    def _sync_exhibits(self) -> None:
        """Put the report rows in the batch order, so both screens show the same numbers."""
        if not self.exhibit_mode or self.report_state is None:
            return
        rows = self.report_state.rows
        rows[:] = reorder(rows, [row.exhibit.citations for row in self.rows if row.exhibit])
        self._number_exhibits()

    def _back_to_report(self) -> None:
        if self.busy or self.report_state is None:
            return
        self.show_report()

    def _remember_batch(self) -> None:
        """Keep names and descriptions the user typed, and the output folder, for the next batch."""
        self.report_outcomes = {(r.source, r.heading.get(), r.name.get(), self.folder_text.get()):
                                (r.status.get(), r.selected.get()) for r in self.rows if r.source}
        self.custom_names = {}
        self.descriptions = {}
        self.batch_extras = [(row.source, row.heading.get(), row.name.get(), row.typed_description())
                             for row in self.rows if not row.exhibit and row.source is not None]
        for row in self.rows:
            if row.exhibit:
                names = row.custom_names()
                if names != (None, None):
                    self.custom_names[self._exhibit_key(row.exhibit)] = names
                typed = row.typed_description()
                if typed is not None and typed != READING:
                    self.descriptions[self._exhibit_key(row.exhibit)] = typed
        text = self.folder_text.get().strip().strip('"')
        self.exhibit_output = Path(text) if text else None

    def _file_choices(self, row: _NameFields) -> dict[str, Path]:
        """Files offered for an exhibit without a file: possible matches first, then the case folder."""
        state = self.report_state
        first = [path for citation in row.exhibit.citations for path in citation.candidates]
        if row.exhibit.file:
            first.insert(0, row.exhibit.file)
        choices = {}
        for path in dict.fromkeys([*first, *state.files]):
            try:
                choices[str(path.relative_to(state.case))] = path
            except ValueError:
                choices[str(path)] = path
        return choices

    def _choose_exhibit_file(self, row: _NameFields, combo: ttk.Combobox, choices: dict) -> None:
        """Give a greyed-out exhibit its file here, and in the review behind the batch."""
        path = choices.get(combo.get())
        if self.busy or path is None or self.report_state is None:
            return
        old_key = self._exhibit_key(row.exhibit)
        target = anchor(row.exhibit.citations[0])
        self._remember_batch()
        for store in (self.custom_names, self.descriptions):
            if old_key in store:
                store.setdefault(str(path), store.pop(old_key))
        choose_file(self.report_state.rows, target, path)
        self.load_exhibits(exhibits(self.report_state.rows), self.report_state.case)
        index = next((i for i, other in enumerate(self.rows)
                      if other.exhibit and any(c is target for c in other.exhibit.citations)), None)
        if index is not None:
            self._show_order(index)
            self._set_result(f"{self.rows[index].heading.get()} now uses {path.name}.")

    def show_conversion(self, batch: bool, exhibit_mode: bool = False) -> None:
        if self.busy:
            return
        self._new_view()
        self.screen = "conversion"
        self.batch = batch
        self.exhibit_mode = exhibit_mode
        ui.select_tab(self, 2 if batch else 1)
        if batch:
            self.last_report_batch = exhibit_mode
        self.open_folder = None
        self.annex_path: Path | None = None
        self.editable: list[ttk.Widget] = []
        self.row_widgets: list[ttk.Widget | ui.Description] = []
        # Each batch row's widgets, kept while the row stays in the list so a move only re-grids them.
        self.table_rows: dict[_NameFields, _TableRow] = {}
        self.folder_text = tk.StringVar(self.root)
        self.source_text = tk.StringVar(self.root)
        title = "Convert a batch" if batch else "Convert one file"
        header = ttk.Frame(self.view)
        header.grid(row=0, column=0, sticky="ew", pady=(0, 10))
        header.columnconfigure(0, weight=1)
        ttk.Label(header, text=title, style="Title.TLabel").grid(row=0, column=0, sticky="w")
        buttons = ttk.Frame(header)
        buttons.grid(row=0, column=1, sticky="e")
        if batch:
            mode = self._button(buttons, "Standard batch" if exhibit_mode else "Report batch", self._toggle_mode,
                                "Switch between the report and your standard batch.", "files" if exhibit_mode else "report")
            mode.pack(side="right")
            ttk.Label(buttons, text="Report batch" if exhibit_mode else "Standard batch",
                      background=NAVY_TINT, foreground=theme.ACTION, font=theme.SEMIBOLD,
                      padding=(9, 7)).pack(side="right", padx=(6, 0))
        if exhibit_mode and self.report_state is not None:
            self._button(buttons, "← Back to exhibit list", self._back_to_report,
                         "Return to the exhibits found in the report.").pack(side="right", padx=(0, 8))
        labels = (("Review" if exhibit_mode else "Add files", "Check details", "Convert")
                  if batch else ("Choose a file", "Check the names", "Convert"))
        self.steps = _Steps(header, labels)
        if not batch:
            self.steps.grid(row=0, column=1, sticky="e")
        else:
            self._make_search(header)
            self.audit = tk.Frame(self.view, bg="white", highlightbackground=theme.LINE, highlightthickness=1)
            self.audit.grid(row=1, sticky="ew", pady=(0, 7))
            self.audit_side = tk.Frame(self.audit, width=4, bg=theme.ACTION)
            self.audit_side.pack(side="left", fill="y")
            self.audit_heading = tk.Label(self.audit, text="Annex A check", bg="white", fg=NAVY,
                                          font=theme.SEMIBOLD, compound="left", padx=9)
            self.audit_heading.pack(side="left", pady=7)
            self.audit_link = self._button(self.audit, "Review Annex A", self._preview_annex,
                                           "See the proposed Word entries and conversion issues.", "preview")
            self.audit_link.pack(side="right", padx=9, pady=6)
            self.audit_text = tk.Label(self.audit, font=theme.SMALL, bg="white", fg=theme.MUTED,
                                       justify="left", anchor="w", width=1)
            self.audit_text.pack(side="left", fill="x", expand=True)
            self.audit_text.bind("<Configure>", self._wrap_cell)
            self.audit.grid_remove()

        chooser = ttk.Frame(self.view)
        chooser.grid(row=2, column=0, sticky="ew", pady=(0, 6))
        self.chooser = chooser
        first_picker = self._button(
            chooser, "Add files…" if batch else "Choose file…", self._pick_files,
            "Choose files to add to the list (Ctrl+O)." if batch else "Choose the file to convert (Ctrl+O).",
            icon="add",
        )
        first_picker.pack(side="left", padx=(0, 8))
        if batch:
            self._button(chooser, "Add folder…", self._pick_folder,
                         "Add every file in a folder (not its subfolders).", icon="folder").pack(
                side="left", padx=(0, 12))
            self.clear_button = self._button(
                chooser, "Clear list", lambda: self._remove_rows(set(self.rows), clearing=True),
                "Remove every file from the list. Your files are not deleted.")
            self.clear_button.pack(side="right")
            self.remove_selected = self._button(
                chooser, "Remove selected", lambda: self._remove_rows({r for r in self.rows if r.selected.get()}),
                "Remove the ticked files from the list (Delete). Your files are not deleted.",
            )
            self.remove_selected.pack(side="right", padx=(0, 8))
            self.select_all = tk.BooleanVar(self.root, False)
            self.select_all_button = ttk.Checkbutton(
                chooser, text="Select all", variable=self.select_all, command=self._toggle_all
            )
            self.select_all_button.pack(side="left", padx=(2, 8))
            self.editable.append(self.select_all_button)
            self.selection_label = ttk.Label(chooser, textvariable=self.source_text, style="Muted.TLabel")
        else:
            ttk.Entry(chooser, textvariable=self.source_text, state="readonly", font=FONT).pack(
                side="left", fill="x", expand=True
            )

        if batch:
            self._make_table()
            self.selection_label.pack(side="left", padx=(6, 0))
        else:
            split = ttk.Frame(self.view)
            split.grid(row=3, column=0, sticky="nsew", pady=(0, 8))
            self.view.rowconfigure(3, weight=1)
            split.columnconfigure(0, weight=1, uniform="proof")
            split.columnconfigure(1, weight=1, uniform="proof")
            split.rowconfigure(0, weight=1)
            self.single_fields = ttk.Frame(split, style="Paper.TFrame", padding=(13, 7))
            self.single_fields.columnconfigure(0, weight=1)
            self.single_fields.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
            self.proof = ui.Proof(self, split)
            self.proof.grid(row=0, column=1, rowspan=2, sticky="nsew", padx=(7, 0))

        self.settings = ttk.Frame(self.view if batch else split, style="Paper.TFrame", padding=(10, 6))
        self.settings.grid(row=4 if batch else 1, column=0, sticky="ew", pady=(0, 7) if batch else (6, 0),
                           padx=(0, 0 if batch else 8))
        # Labels sit beside their fields, so the batch table keeps more height.
        self.settings.columnconfigure(1, weight=1)
        tip(ttk.Label(self.settings, text="Output folder", style="Paper.TLabel"),
            "Where the PDFs, Annex A and the conversion log are saved. Your original files are never changed."
            ).grid(row=1, column=0, sticky="w", padx=(0, 8))
        self.folder_entry = ttk.Entry(self.settings, textvariable=self.folder_text, font=FONT, width=12)
        self.folder_entry.grid(row=1, column=1, sticky="ew", padx=(0, 8))
        self.editable.append(self.folder_entry)
        self._button(self.settings, "Browse…", self._pick_output_folder,
                     "Choose a different output folder.").grid(row=1, column=2)
        self.sync = discover_sync_folders()
        self.libraries = self.sync.choices()
        library_label = tip(ttk.Label(self.settings, text="SharePoint" if not batch else "SharePoint folders", style="Paper.TLabel"),
            "Save straight into a SharePoint folder that OneDrive keeps in sync on this computer."
            )
        if self.libraries:
            library_label.grid(row=1 if batch else 2, column=3 if batch else 0, sticky="w",
                               padx=(16 if batch else 0, 8))
        self.sharepoint = ttk.Combobox(
            self.settings, font=theme.SMALL, width=24, values=tuple(self.libraries), state="readonly"
        )
        if self.libraries:
            self.sharepoint.grid(row=1 if batch else 2, column=4 if batch else 1, columnspan=1 if batch else 2,
                                 sticky="ew", pady=(0, 0) if batch else (4, 0))
            self.sharepoint.set("Select a folder…")
            self.sharepoint.bind("<<ComboboxSelected>>", self._pick_library)
            self.sharepoint.bind("<MouseWheel>", lambda _: "break")
            self.editable.append(self.sharepoint)
        else:
            self.sharepoint.set("No synced SharePoint folders")
            self.sharepoint.state(["disabled"])
        self.folder_text.trace_add("write", self._output_changed)
        # Shown only when the list has an Excel file, to keep the screen short.
        excel = self.excel_frame = ttk.Frame(self.settings, style="Table.TFrame")
        excel.grid(row=2 if batch else 3, column=0, columnspan=5, sticky="e" if batch else "w", pady=(4, 0))
        if batch:
            ttk.Label(excel, text="Excel", style="Paper.TLabel").pack(side="left", padx=6)
        excel.grid_remove()
        self.excel_options = {}
        for key, label in EXCEL_OPTIONS:
            flag = tk.BooleanVar(self.root, value=self.prefs.excel.get(key, True))
            flag.trace_add("write", partial(self._excel_option_changed, key))
            self.excel_options[key] = flag
            checkbox = ttk.Checkbutton(excel, text=label, variable=flag, style="Table.TCheckbutton")
            checkbox.pack(side="left", padx=(0, 6))
            tip(checkbox, f"Also show {label.lower()} when converting an Excel workbook.")
            self.editable.append(checkbox)
        when = "Convert all" if batch else "Convert"
        self.annex_option = ttk.Checkbutton(
            self.settings, variable=self.annex_choice,
            text="Also save Annex A in Word", style="Table.TCheckbutton",
        )
        tip(self.annex_option, f"{when} also saves {ANNEX_FILE} in the output folder.")
        if batch and not self.libraries:
            self.annex_option.grid(row=1, column=3, sticky="w", padx=(12, 0))
        else:
            self.annex_option.grid(row=2 if batch else 4, column=0, columnspan=5, sticky="w", pady=(4, 0))
        self.editable.append(self.annex_option)

        actions = self.actions = ttk.Frame(self.view)
        actions.grid(row=5, column=0, sticky="ew", pady=(0, 5))
        actions.columnconfigure(0, weight=1)
        self.progress = ttk.Progressbar(actions, style="Accent.Horizontal.TProgressbar")
        self.progress.grid(row=0, column=0, sticky="ew", padx=(0, 12))
        self.progress.grid_remove()
        self.progress_text = ttk.Label(actions, style="Muted.TLabel")
        self.progress_text.grid(row=0, column=1, padx=(0, 12))
        self.progress_text.grid_remove()
        action = "Convert all" if batch else "Convert"
        self.convert_button = ttk.Button(
            actions, text=action, command=self._start_conversion, style="Action.TButton"
        )
        self.convert_button.grid(row=0, column=3)
        self.convert_button.state(["disabled"])
        tip(self.convert_button, ("Convert every file in the list (Ctrl+Enter)." if batch else
                                  "Convert this file (Ctrl+Enter)."))
        if batch:
            self.summary_line = ttk.Label(actions, style="Summary.TLabel", width=1, justify="left")
            self.summary_line.grid(row=0, column=0, sticky="ew", padx=(0, 6))
            self.summary_line.bind("<Configure>", self._wrap_cell)
            self.annex_button = self._button(actions, "Save annex", self._save_annex,
                                             f"Save {ANNEX_FILE} in the output folder now.", "document")
            self.annex_button.grid(row=0, column=1, padx=(0, 8))
            self.convert_selected = self._button(
                actions, "Convert selected", partial(self._start_conversion, selected_only=True),
                "Convert only the ticked files. Annex A is not saved.",
            )
            self.convert_selected.grid(row=0, column=2, padx=(0, 8))
            self._selection_changed()

        else:
            self.single_save = self._button(actions, "Save annex", self._save_annex,
                                            "Save the Word entry without converting.", "document")
            self.single_save.grid(row=0, column=2, padx=(0, 9))
            self.single_save.state(["disabled"])
        self._make_result_panel(batch)
        self.settings.grid_remove()
        self._show_empty_zone()
        self._update_steps()
        self._set_result("")
        first_picker.focus_set()

    # Batch search -------------------------------------------------------------------------------

    def _make_search(self, header: ttk.Frame) -> None:
        """A search box over the batch. It only hides rows from view: the list, its order, the numbers,
        Convert all and Annex A always cover every row."""
        self.search_text = tk.StringVar(self.root)
        self.search_timer = None
        self.search_active = False
        self.search_hidden: set[_NameFields] = set()
        bar = self.search_bar = ttk.Frame(header)
        self.search_count = ttk.Label(bar, style="Muted.TLabel")
        self.search_count.pack(side="left", padx=(0, 8))
        box = tk.Frame(bar, background=theme.TABLE, highlightthickness=1, highlightbackground=theme.LINE)
        box.pack(side="left")
        tk.Label(box, image=self._image("search", theme.MUTED, 14), background=theme.TABLE).pack(
            side="left", padx=(7, 0))
        entry = self.search_entry = ttk.Entry(box, textvariable=self.search_text, width=24, font=theme.SMALL,
                                              style="Search.TEntry")
        entry.pack(side="left")
        tip(entry, "Show only the rows whose file name, header, output name, description or citation contain "
                   "every word you type (Ctrl+F). Esc clears it. The list itself does not change.")
        self.search_clear = ttk.Button(box, image=self._image("cross", theme.MUTED, 10), style="Search.TButton",
                                       command=self._clear_search, takefocus=False)
        entry.bind("<Escape>", lambda _event: self._clear_search() or "break")
        entry.bind("<FocusIn>", lambda _event: box.configure(highlightbackground=theme.ACTION), add="+")
        entry.bind("<FocusOut>", lambda _event: box.configure(highlightbackground=theme.LINE), add="+")
        entry.bind("<Destroy>", lambda _event: self._cancel_search(), add="+")
        self.search_text.trace_add("write", self._search_typed)

    def _search_words(self) -> list[str]:
        return self.search_text.get().casefold().split()

    def _search_typed(self, *_args) -> None:
        if self.search_text.get():
            self.search_clear.pack(side="left", padx=(0, 3))
        else:
            self.search_clear.pack_forget()
        # Wait until typing pauses: showing and hiding many rows is the slow part, not the matching.
        self._cancel_search()
        self.search_timer = self.root.after(200, self._apply_search)

    def _cancel_search(self) -> None:
        if self.search_timer is not None:
            self.root.after_cancel(self.search_timer)
            self.search_timer = None

    def _apply_search(self) -> None:
        self._cancel_search()  # Applied now, so a wait still pending for it is not needed.
        if self.screen != "conversion" or not self.batch or not self.search_entry.winfo_exists():
            return
        self._lay_out_rows()
        self._selection_changed()
        self.table_canvas.yview_moveto(0)

    def _clear_search(self) -> None:
        self.search_text.set("")
        self._apply_search()

    def _forget_search(self) -> None:
        """Drop the search without laying out the rows, for callers that refresh the table themselves."""
        self.search_text.set("")
        self._cancel_search()

    def _focus_search(self) -> None:
        if self.rows:
            self.search_entry.focus_set()
            self.search_entry.select_range(0, "end")

    def _row_matches(self, row: _NameFields, words: list[str]) -> bool:
        if not words:
            return True
        cells = self.table_rows.get(row)
        parts = [cells.label if cells else "", row.heading.get(), row.name.get(), row.description.get()]
        if row.exhibit:
            parts.extend(citation.text for citation in row.exhibit.citations)
        text = " ".join(parts).casefold()
        return all(word in text for word in words)

    def _lay_out_rows(self) -> None:
        """Grid the rows that match the search, one after another, and take the others off the table."""
        words = self._search_words()
        body = self.table_body
        if words and not self.search_active:
            # Hold the columns at their full-list widths, so they do not jump about as rows come and go.
            for column in range(body.grid_size()[0]):
                body.columnconfigure(column, minsize=body.grid_bbox(column, 0)[2])
        elif not words and self.search_active:
            for column in range(body.grid_size()[0]):
                body.columnconfigure(column, minsize=0)
        shown = 0
        hidden = set()
        for row in self.rows:
            cells = self.table_rows[row]
            if self._row_matches(row, words):
                shown += 1
                self._place_table_row(row, cells, shown)
            else:
                hidden.add(row)
                if cells.index is not None:
                    # Tags placed on a cell disappear with it.
                    for widget in (cells.stripe, *cells.cells):
                        widget.grid_remove()
                    cells.index = None
        self.search_active, self.search_hidden = bool(words), hidden

    def _show_search_count(self, hidden_ticked: int) -> None:
        """Beside the search box, so it stays in view when a narrow window hides the selection count."""
        shown = len(self.rows) - len(self.search_hidden)
        if not self.search_active:
            text = ""
        elif shown:
            text = f"Showing {shown} of {len(self.rows)}"
        else:
            text = f"No rows match “{self.search_text.get().strip()}”"
        if hidden_ticked:
            text += f"  ·  {hidden_ticked} ticked {'row' if hidden_ticked == 1 else 'rows'} hidden"
        self.search_count.configure(text=text, foreground=theme.AMBER if self.search_active and (
            not shown or hidden_ticked) else theme.MUTED)

    def _excel_option_changed(self, key: str, *_args) -> None:
        self.prefs.excel[key] = bool(self.excel_options[key].get())
        self.prefs.save()

    def _button(self, parent: tk.Misc, label: str, action, hint: str = "", icon: str = "") -> ttk.Button:
        button = ttk.Button(parent, text=label, command=action)
        image = self._image(icon) if icon else None
        if image:
            button.configure(image=image, compound="left")
        if hint:
            tip(button, hint)
        self.editable.append(button)
        return button

    def _show_excel_options(self) -> None:
        excel = any(row.source is not None and row.source.suffix.casefold() in CALC_EXTENSIONS
                    for row in self.rows)
        if excel:
            self.excel_frame.grid()
        else:
            self.excel_frame.grid_remove()

    def _update_steps(self) -> None:
        if self.steps is None:
            return
        if self.busy:
            self.steps.show(3)
        elif self.finished:
            self.steps.show(3, finished=True)
        else:
            self.steps.show(2 if self.rows else 1)

    def _show_empty_zone(self) -> None:
        """Invite the user to add files while the list (or the single file) is empty."""
        if self.empty_zone is not None:
            self.empty_zone.destroy()
            self.empty_zone = None
        if self.rows:
            return
        parent = self.table_area if self.batch else self.single_fields
        zone = self.empty_zone = tk.Frame(parent, background=NAVY_TINT, highlightthickness=1,
                                          highlightbackground=NAVY_MID)
        inner = tk.Frame(zone, background=NAVY_TINT)
        inner.place(relx=0.5, rely=0.5, anchor="center")
        icons = theme.icon_font(zone)
        if icons:
            tk.Label(inner, text=GLYPH["upload"], font=(icons, 24), background=NAVY_TINT,
                     foreground=NAVY).pack()
        many = "files" if self.batch else "a file"
        heading = (f"Drag {many} here from File Explorer" if self.drop_ready else
                   ("Add files or a folder to start" if self.batch else "Choose a file to start"))
        tk.Label(inner, text=heading, font=("Segoe UI", 12, "bold"), background=NAVY_TINT,
                 foreground=NAVY).pack(pady=(4, 2))
        tk.Label(inner, text="PDF, Word, Excel, PowerPoint, email (.msg, .eml) and image files",
                 font=theme.SMALL, background=NAVY_TINT, foreground=theme.MUTED, wraplength=round(290*self.scale)).pack()
        buttons = tk.Frame(inner, background=NAVY_TINT)
        buttons.pack(pady=(10, 0))
        ttk.Button(buttons, text="Add files…" if self.batch else "Choose file…", style="Action.TButton",
                   command=self._pick_files).pack(side="left")
        if self.batch:
            ttk.Button(buttons, text="Add folder…", command=self._pick_folder).pack(side="left", padx=(8, 0))
        if self.batch:
            zone.grid(row=1, column=0, columnspan=2, sticky="nsew")
        else:
            zone.place(x=0, y=0, relwidth=1, relheight=1)

    def _make_result_panel(self, batch: bool) -> None:
        results = ttk.Frame(self.view)
        results.grid(row=6, column=0, sticky="nsew")
        results.columnconfigure(0, weight=1)
        results.rowconfigure(2, weight=1)
        self.results = results
        self.result_label = ttk.Label(results, text="Summary" if batch else "Result", style="Field.TLabel")
        self.result_label.grid(row=1, column=0, sticky="w", pady=(0, 4))
        tools = ttk.Frame(results)
        tools.grid(row=1, column=1, columnspan=2, sticky="e", pady=(0, 4))
        self.copy_button = ttk.Button(tools, text="Copy details", command=self._copy_result)
        image = self._image("copy")
        if image:
            self.copy_button.configure(image=image, compound="left")
        tip(self.copy_button, "Copy this summary, for example to paste into an email to IT.")
        self.copy_button.pack(side="left", padx=(0, 8))
        self.open_button = ttk.Button(tools, text="Open output folder", command=self._open_output)
        image = self._image("folder")
        if image:
            self.open_button.configure(image=image, compound="left")
        self.open_button.pack(side="left")
        self.open_button.state(["disabled"])
        if batch:
            self.batch_status = ttk.Label(results, text="", wraplength=620)
            self.batch_status.grid(row=3, column=0, columnspan=3, sticky="w", pady=(4, 0))
            self.batch_status.grid_remove()
        self.result_text = tk.Text(results, height=2, width=42, wrap="word", font=theme.SMALL, fg=theme.INK, padx=7,
                                   pady=4, relief="flat", highlightthickness=1, highlightbackground=theme.LINE)
        self.result_text.grid(row=2, column=0, columnspan=2, sticky="nsew")
        self.view.bind("<Configure>", self._fit_summary, add="+")
        scrollbar = ttk.Scrollbar(results, command=self.result_text.yview, takefocus=False)
        scrollbar.grid(row=2, column=2, sticky="ns")
        self.result_text.configure(yscrollcommand=scrollbar.set, state="disabled")
        self.result_scroll, self.result_tools = scrollbar, tools

    def _fit_summary(self, event=None):
        if not self.result_text.winfo_exists():
            return
        compact = self.view.winfo_height() < 640 * self.scale
        lines = 2 if compact or not self.batch else 3
        if int(self.result_text.cget("height")) != lines:
            self.result_text.configure(height=lines)
        if compact:
            self.result_label.grid_remove()
            self.result_text.grid(row=1, column=0, columnspan=1, padx=(0, 4))
            self.result_scroll.grid(row=1, column=1)
            self.result_tools.grid(row=1, column=2, columnspan=1)
        else:
            self.result_label.grid()
            self.result_text.grid(row=2, column=0, columnspan=2, padx=0)
            self.result_scroll.grid(row=2, column=2)
            self.result_tools.grid(row=1, column=1, columnspan=2)

    def _copy_result(self) -> None:
        text = self.result_text.get("1.0", "end-1c").strip()
        if text:
            self.root.clipboard_clear()
            self.root.clipboard_append(text)
            self.copy_button.configure(text="Copied")
            self.root.after(1500, lambda: self.copy_button.winfo_exists() and
                            self.copy_button.configure(text="Copy details"))

    def _show_done(self, saved: int, failed: int, warnings: bool, folder: Path | None,
                   annex: Path | None, annex_attention: bool = False) -> None:
        """A clear finished panel above the summary, with the next things to do."""
        self._hide_done()
        self.finished = True
        self._update_steps()
        if failed and not saved:
            glyph, colour, tint = "cross", theme.RED, theme.RED_TINT
        elif failed or warnings or (annex and annex_attention):
            glyph, colour, tint = "warning", theme.AMBER, theme.AMBER_TINT
        else:
            glyph, colour, tint = "check", theme.GREEN, theme.GREEN_TINT
        if self.batch:
            headline = f"{saved} PDF{'s' if saved != 1 else ''} saved"
            if failed:
                headline = f"{saved} saved, {failed} failed. See the summary"
            elif annex:
                headline = headline.replace(" saved", "") + " and Annex A saved"
        else:
            headline = ("PDF and Annex A saved" if annex else "PDF saved") if saved else "Conversion failed"
            if warnings and saved:
                headline += ". Check the notes below."
        # It takes the place of the progress bar, beside the Convert buttons.
        self.progress.grid_remove()
        self.progress_text.grid_remove()
        panel = self.done_panel = tk.Frame(self.actions, background=tint, highlightthickness=1,
                                           highlightbackground=colour)
        panel.grid(row=1, column=0, columnspan=4, sticky="ew", pady=(3, 0))
        icons = theme.icon_font(panel)
        tk.Label(panel, text=GLYPH[glyph] if icons else "", font=(icons, 18) if icons else FONT,
                 background=tint, foreground=colour).pack(side="left", padx=(10, 8), pady=4)
        words = tk.Frame(panel, background=tint)
        words.pack(side="left", pady=4)
        tk.Label(words, text=headline, font=("Segoe UI", 11, "bold"), background=tint,
                 foreground=colour).pack(anchor="w")
        if annex and annex_attention and not failed:
            tk.Label(words, text="Read the Annex A check in the summary.", font=FONT, background=tint,
                     foreground=colour).pack(anchor="w")
        buttons = tk.Frame(panel, background=tint)
        buttons.pack(side="right", padx=6, pady=4)
        label = ("Back to exhibit list" if self.exhibit_mode and self.report_state is not None else
                 "Start a new batch" if self.batch else "Convert another file")
        again = ttk.Button(buttons, text=label, command=self._start_again, padding=(8, 3))
        again.pack(side="right")
        if annex is not None and annex.is_file():
            ttk.Button(buttons, text="Open annex", padding=(8, 3), command=partial(self._open_path, annex)).pack(
                side="right", padx=(0, 8))
        if saved and folder is not None and folder.is_dir():
            ttk.Button(buttons, text="Open folder", style="Action.TButton", padding=(10, 3),
                       command=partial(self._open_path, folder)).pack(side="right", padx=(0, 8))

    def _hide_done(self) -> None:
        if self.done_panel is not None:
            self.done_panel.destroy()
            self.done_panel = None
        if self.finished:
            self.finished = False
            self._update_steps()

    def _start_again(self) -> None:
        if self.busy:
            return
        if self.batch:
            if self.exhibit_mode and self.report_state is not None:
                self._back_to_report()
            else:
                self.show_conversion(True)
        else:
            self._pick_files()

    def _make_table(self) -> None:
        table = self.table_area = ttk.Frame(self.view)
        self.view.rowconfigure(3, weight=1)
        table.grid(row=3, column=0, sticky="nsew", pady=(0, 8))
        table.columnconfigure(0, weight=1)
        table.rowconfigure(1, weight=1)
        toolbar = self.chooser
        order = ("Exhibit numbers follow the order." if self.exhibit_mode else "")
        self.move_up = self._button(toolbar, "↑ Move up", partial(self._move_checked, -1),
                                    f"Move the ticked rows up one place (Alt+Up). {order}".strip())
        self.move_down = self._button(toolbar, "↓ Move down", partial(self._move_checked, 1),
                                      f"Move the ticked rows down one place (Alt+Down). {order}".strip())
        self.number_button = self._button(
            toolbar, "Number files…", self._number_files,
            "Give the files numbered names, such as Annex 001, Annex 002 and so on, in the list order.")
        for button in (self.move_up, self.move_down, self.number_button):
            button.configure(padding=(9, 4))
        self.move_up.pack(side="left")
        self.move_down.pack(side="left", padx=(6, 9))
        self.number_button.pack(side="left")
        self.number_button.configure(padding=(6, 4))
        for button in toolbar.winfo_children():
            if isinstance(button, ttk.Button):
                button.configure(padding=(6, 5))
        def fit_toolbar(event):
            if event.width < 900 * self.scale:
                self.selection_label.pack_forget()
            elif not self.selection_label.winfo_manager():
                self.selection_label.pack(side="left", padx=(6, 0))
        toolbar.bind("<Configure>", fit_toolbar)
        self.table_canvas = tk.Canvas(table, height=140, highlightthickness=1, background=theme.TABLE,
                                      highlightbackground=theme.LINE, highlightcolor=theme.LINE)
        self.table_canvas.grid(row=1, column=0, sticky="nsew")
        scrollbar = ttk.Scrollbar(table, command=self.table_canvas.yview, takefocus=False)
        scrollbar.grid(row=1, column=1, sticky="ns")
        self.table_canvas.configure(yscrollcommand=scrollbar.set, yscrollincrement=24)
        # In a narrow window the table keeps a usable width and scrolls sideways instead.
        self.table_sideways = ttk.Scrollbar(table, command=self.table_canvas.xview, orient="horizontal",
                                            takefocus=False)
        self.table_canvas.configure(xscrollcommand=self.table_sideways.set)
        self.table_body = ttk.Frame(self.table_canvas, style="Table.TFrame")
        self.drop_mark = tk.Frame(self.table_body, background=NAVY_MID, height=3)
        self.drag_index = None
        self.drag_timer = None
        self.table_window = self.table_canvas.create_window((0, 0), window=self.table_body, anchor="nw")
        self.table_body.bind("<Configure>", self._update_scroll_bounds)
        self.table_canvas.bind("<Configure>", self._fit_table)
        self.root.bind("<MouseWheel>", self._scroll_table, add=True)
        # Columns take the width they need and share any spare width, most of it for the description.
        # (Forcing them into proportion made a report batch wider than the window.)
        labels = ("Original file name", "Header text", "Output name", "Description for the annex", "Status")
        weights = (1, 1, 1, 6, 0)
        if self.exhibit_mode:
            labels = ("Citation in report", "Original file name", "Header text", "Output name",
                      "Description for the annex", "Status")
            weights = (1, 1, 1, 1, 6, 0)
        style = ttk.Style(self.root)
        style.configure("Missing.TLabel", foreground=GREYED)
        style.configure("Check.TLabel", foreground="#a15c00", font=("Segoe UI", 9, "bold"))
        band = ttk.Frame(self.table_body, style="Head.TFrame")
        band.grid(row=0, column=0, columnspan=len(labels) + 2, sticky="nsew")
        for column, (label, weight) in enumerate(zip(labels, weights), 1):
            if weight:
                self.table_body.columnconfigure(column, weight=weight)
            heading = ttk.Label(self.table_body, text=label, style="Head.TLabel")
            heading.grid(row=0, column=column, sticky="w", padx=(0, 7), pady=(5, 5))
            if label in TIPS:
                tip(heading, TIPS[label])

    def _number_files(self) -> None:
        rows = [row for row in self.rows if row.source is not None]
        if rows and not self.busy:
            NumberingDialog(self.root, rows, self.prefs.numbering_first, self.prefs.numbering_headers,
                            on_apply=self._numbering_applied)

    def _numbering_applied(self, first: str, headers: bool) -> None:
        self.prefs.numbering_first, self.prefs.numbering_headers = first, headers
        self.prefs.save()

    def _move_checked(self, step: int) -> None:
        if self.busy or self.search_active:
            return
        # Walk from the leading edge so adjacent checked rows stay in order.
        positions = range(1, len(self.rows)) if step < 0 else range(len(self.rows) - 2, -1, -1)
        first_moved = None
        for i in positions:
            j = i + step
            if self.rows[i].selected.get() and not self.rows[j].selected.get():
                self.rows[i], self.rows[j] = self.rows[j], self.rows[i]
                if first_moved is None:
                    first_moved = j
        if first_moved is not None:
            self._show_order(first_moved)

    def _show_order(self, index: int) -> None:
        self._sync_exhibits()
        self._refresh_batch()
        self._set_result("")
        self.table_body.update_idletasks()
        _, top, _, height = self.table_body.grid_bbox(0, index + 1)
        canvas = self.table_canvas
        offset = canvas.canvasy(0)
        if top < offset or top + height > offset + canvas.winfo_height():
            target = top - (canvas.winfo_height() - height) // 2
            canvas.yview_moveto(max(0, target) / max(1, self.table_body.winfo_height()))

    def _start_drag(self, event, index):
        if not self.busy and not self.search_active:
            self.drag_index = index
            self.drag_start = event.y_root
        return "break"

    def _drag_position(self, y_root):
        y = y_root - self.table_body.winfo_rooty()
        _, line = self.table_body.grid_location(0, y)
        line = max(1, min(line, len(self.rows)))
        _, top, _, height = self.table_body.grid_bbox(0, line)
        after = y >= top + height / 2
        return line - 1 + int(after), top + (height if after else 0)

    def _drag_motion(self, event):
        self._cancel_scroll()
        if self.drag_index is None or self.busy:
            return "break"
        if abs(event.y_root - self.drag_start) < 4:
            self.drop_mark.place_forget()
            return "break"
        canvas = self.table_canvas
        y = event.y_root - canvas.winfo_rooty()
        if y < 12 or y > canvas.winfo_height() - 12:
            canvas.yview_scroll(-1 if y < 12 else 1, "units")
            self.drag_timer = self.root.after(110, self._drag_motion, event)
        _, top = self._drag_position(event.y_root)
        self.drop_mark.place(x=0, y=top - 2, relwidth=1)
        self.drop_mark.lift()
        return "break"

    def _cancel_scroll(self):
        if self.drag_timer is not None:
            self.root.after_cancel(self.drag_timer)
            self.drag_timer = None

    def _end_drag(self, event):
        self._cancel_scroll()
        self.drop_mark.place_forget()
        index, self.drag_index = self.drag_index, None
        if index is None or self.busy or abs(event.y_root - self.drag_start) < 4:
            return "break"
        canvas = self.table_canvas
        if not (0 <= event.x_root - canvas.winfo_rootx() < canvas.winfo_width()
                and 0 <= event.y_root - canvas.winfo_rooty() < canvas.winfo_height()):
            return "break"
        slot, _ = self._drag_position(event.y_root)
        target = slot - int(slot > index)
        if target != index:
            self.rows.insert(target, self.rows.pop(index))
            self._show_order(target)
        return "break"

    def _update_scroll_bounds(self, _event) -> None:
        self._fit_table()
        self.table_canvas.configure(scrollregion=self.table_canvas.bbox("all"))

    def _fit_table(self, event=None) -> None:
        available = event.width if event is not None else self.table_canvas.winfo_width()
        width = max(available, self.table_body.winfo_reqwidth())
        if int(self.table_canvas.itemcget(self.table_window, "width") or 0) != width:
            self.table_canvas.itemconfigure(self.table_window, width=width)
        if width > available + 1:
            self.table_sideways.grid(row=2, column=0, sticky="ew")
        else:
            self.table_sideways.grid_remove()
            self.table_canvas.xview_moveto(0)

    def _scroll_table(self, event) -> str | None:
        widget = self.root.winfo_containing(event.x_root, event.y_root)
        while widget is not None:
            if widget is self.table_canvas:
                self.table_canvas.yview_scroll(-int(event.delta / 120), "units")
                return "break"
            widget = widget.master
        return None

    def _pick_files(self) -> None:
        choose = filedialog.askopenfilenames if self.batch else filedialog.askopenfilename
        patterns = " ".join(f"*{suffix}" for suffix in sorted(SUPPORTED_EXTENSIONS))
        selected = choose(
            parent=self.root, title="Choose evidence files" if self.batch else "Choose an evidence file",
            initialdir=next((str(row.source.parent) for row in self.rows if row.source), None),
            filetypes=(("Supported files", patterns), ("All files", "*.*")),
        )
        if selected:
            values = selected if self.batch else (selected,)
            files = list(dict.fromkeys(Path(path).absolute() for path in values))
            if not self.batch and is_network_path(files[0]):
                self._set_result("The evidence file is on a network share. Choose a local copy.")
                return
            self._set_sources(files, files[0].parent / "Converted")

    def _pick_folder(self) -> None:
        selected = filedialog.askdirectory(parent=self.root, title="Choose a folder of evidence files")
        if selected:
            folder = Path(selected).absolute()
            if is_network_path(folder):
                self._set_result("The evidence folder is on a network share. Choose a local folder.")
                return
            try:
                with os.scandir(folder) as entries:
                    files = [Path(entry.path) for entry in entries if entry.is_file(follow_symlinks=False)]
            except OSError as error:
                self._set_result(f"Could not read the folder.\n{error}")
                return
            self._set_sources(sorted(files, key=lambda file: file.name.casefold()), folder / "Converted")

    def _output_changed(self, *_args) -> None:
        if self.libraries:
            path = Path(self.folder_text.get().strip().strip('"'))
            root = self.sync.library_for(path)
            self.sharepoint.set(next((k for k, v in self.libraries.items() if v == root), "Select a folder…"))
        self.open_folder = None
        self.open_button.state(["disabled"])
        self._hide_done()
        self._set_result("")

    def _pick_library(self, _event) -> None:
        folder = self.libraries[self.sharepoint.get()]
        self.folder_text.set(str(folder))
        self.folder_entry.xview_moveto(1)

    def _pick_output_folder(self) -> None:
        default = Path(self.folder_text.get().strip().strip('"'))
        initial_folder = None
        if default.is_absolute() and not is_network_path(default):
            initial_folder = next((path for path in (default, *default.parents) if path.is_dir()), None)
        folder = filedialog.askdirectory(
            parent=self.root, title="Choose the output folder", mustexist=True,
            initialdir=str(initial_folder) if initial_folder else None,
        )
        if folder:
            selected = Path(folder).absolute()
            if issue := output_folder_issue(selected, self.sync):
                self._set_result(issue)
                return
            self.folder_text.set(str(selected))
            self.folder_entry.xview_moveto(1)

    def _set_sources(self, sources: list[Path], output_folder: Path) -> None:
        if not sources:
            self._set_result("The selected folder contains no files.")
            return
        messages = []
        if self.batch:
            existing = {row.source for row in self.rows}
            new = [path for path in dict.fromkeys(sources) if path not in existing]
            if not new:
                self._set_result("These files are already in the list.")
                return
            if len(new) < len(sources):
                messages.append("Skipped files already in the list.")
            sources = new
            if self.exhibit_mode and self.report_state is not None:
                # The report does not cite these files: number them as exhibits, or keep them out of Annex A.
                first = 1 + max((row.exhibit.citations[0].number for row in self.rows if row.exhibit), default=0)
                choice = ask_extra_files(self.root, len(new), first)
                if choice is None:
                    self._set_result("No files were added.")
                    return
                if choice == "exhibits":
                    self._add_as_exhibits(new, messages)
                    return
        else:
            for row in self.rows:
                row.dispose()
            self.rows.clear()
            self._clear_row_widgets()
        if not self.rows:
            if issue := output_folder_issue(output_folder, self.sync, automatic=True):
                output_folder = local_export_folder()
                messages.append(f"{issue}\nUsing a local Converted folder instead.")
            self.folder_text.set(str(output_folder))
        if self.batch:
            self._forget_search()  # So the files just added are on show.
        self.rows.extend(_NameFields(self.root, source) for source in sources)
        self._hide_done()
        if self.batch:
            self._fill_descriptions()
            self._refresh_batch()
            self.table_canvas.update_idletasks()
            self.table_canvas.yview_moveto(1 if len(self.rows) > len(sources) else 0)
        else:
            self._show_empty_zone()
            self._show_excel_options()
            self.source_text.set(str(sources[0]))
            self._add_single_fields(self.rows[0])
            self.proof.attach(self.rows[0])
            self.single_save.state(["!disabled"])
            self._fill_descriptions()
            self.progress.grid_remove()
            self.settings.grid()
            self.convert_button.state(["!disabled"])
            self._update_steps()
        self._set_result("\n".join(messages))

    def _add_as_exhibits(self, paths: list[Path], messages: list[str]) -> None:
        """Number files the report does not cite after its exhibits, in the review and in Annex A."""
        state = self.report_state
        self._remember_batch()
        added = [Citation(ADDED_CITATION, path, "Added", not_repeat=True) for path in paths]
        state.rows.extend(added)
        self.load_exhibits(exhibits(state.rows), state.case)
        numbers = sorted({citation.number for citation in added if citation.number})
        if numbers:
            span = (f"Exhibit {numbers[0]}" if len(numbers) == 1 else
                    f"Exhibits {numbers[0]} to {numbers[-1]}")
            messages.append(f"Added {span} at the end of the list. The report does not cite "
                            f"{'it' if len(numbers) == 1 else 'them'}, but Annex A and the exhibit list do.")
        self._set_result("\n".join(messages))
        self.table_canvas.update_idletasks()
        self.table_canvas.yview_moveto(1)

    def _clear_row_widgets(self) -> None:
        for widget in (*self.row_widgets, *self.row_decor):
            widget.destroy()
        self.row_widgets.clear()
        self.row_decor.clear()
        self.table_rows.clear()

    def _toggle_all(self) -> None:
        # While searching, Select all ticks or unticks only the rows on show.
        for row in self.rows:
            if row not in self.search_hidden:
                row.selected.set(self.select_all.get())
        self._selection_changed()

    def _selection_changed(self) -> None:
        total = len(self.rows)
        count = sum(row.selected.get() for row in self.rows)
        convertible = any(row.source is not None for row in self.rows)
        # Ticked rows the search hides still count, and are named, so nothing is converted or removed unseen.
        hidden = sum(row.selected.get() for row in self.search_hidden)
        self.source_text.set(f"{count} of {total} selected" + (f" ({hidden} hidden)" if hidden else ""))
        self._show_search_count(hidden)
        self.convert_selected.configure(style="Action.TButton" if count else "TButton")
        self.convert_button.configure(style="TButton" if count else "Action.TButton")
        shown = [row.selected.get() for row in self.rows if row not in self.search_hidden]
        ticked = sum(shown)
        self.select_all.set(bool(shown) and ticked == len(shown))
        self.select_all_button.state(["alternate" if 0 < ticked < len(shown) else "!alternate"])
        flags = [row.selected.get() for row in self.rows]
        for button, order in ((self.move_up, flags), (self.move_down, flags[::-1])):
            # Moving past rows the search hides would be confusing, so moves wait until it is cleared.
            possible = any(b and not a for a, b in zip(order, order[1:])) and not self.search_active
            button.state(["!disabled" if possible and not self.busy else "disabled"])
        for button in (self.select_all_button, self.clear_button):
            button.state(["!disabled" if total and not self.busy else "disabled"])
        for button in (self.convert_button, self.number_button):
            button.state(["!disabled" if convertible and not self.busy else "disabled"])
        for button in (self.remove_selected, self.convert_selected):
            button.state(["!disabled" if count and not self.busy else "disabled"])
        if self.rows or self.exhibit_mode:
            self.steps.grid_remove()
        else:
            self.steps.grid(row=0, column=0, sticky="e", padx=(170, 10))
        if self.rows:
            self.search_bar.grid(row=0, column=0, sticky="e", padx=(round(190 * self.scale), 10))
        else:
            self.search_bar.grid_remove()
        self._update_summary()

    def _update_summary(self) -> None:
        """One line above the table: how many files, how many need a look, and whether Annex A is saved."""
        if not self.batch or not self.summary_line.winfo_exists():
            return
        if not self.rows:
            self.audit.grid_remove()
            self.annex_button.state(["disabled"])
            self.summary_line.configure(text="")
            return
        files = sum(row.source is not None for row in self.rows)
        missing = len(self.rows) - files
        check = sum(bool(row.check.get()) for row in self.rows)
        failed = sum(row.status.get() == "Failed" for row in self.rows)
        parts = [f"{files} file{'s' if files != 1 else ''}"]
        if missing:
            parts.append(f"{missing} without a file")
        if check:
            parts.append(f"{check} description{'s' if check != 1 else ''} to check")
        if failed:
            parts.append(f"{failed} failed")
        outside = sum(row.source is not None and not row.exhibit for row in self.rows) if self.exhibit_mode else 0
        if outside:
            parts.append(f"{outside} not in Annex A")
        self.audit.grid()
        listed = len(self.rows) - outside
        saved = sum(row.status.get().startswith("Saved") for row in self.rows
                    if not self.exhibit_mode or row.exhibit)
        listed_failed = sum(row.status.get() == "Failed" for row in self.rows
                            if not self.exhibit_mode or row.exhibit)
        pending = listed - saved - missing - listed_failed
        stats = [f"{listed} listed"]
        for value, label in ((saved, "converted"), (pending, "pending"), (missing, "without a file"),
                             (listed_failed, "failed"), (outside, "outside Annex A")):
            if value:
                stats.append(f"{value} {label}")
        self.audit_text.configure(text="   ·   ".join(stats))
        attention = missing or failed or outside or check
        colour = theme.AMBER if attention else theme.ACTION if pending else theme.GREEN
        self.audit_side.configure(bg=colour)
        self.audit_heading.configure(image=self._image("warning" if attention else "document" if pending else "check",
                                                      colour), text="  Annex A check")
        for button in (self.audit_link, self.annex_button):
            button.state(["!disabled" if listed and not self.busy else "disabled"])
        self.summary_line.configure(text="  ·  ".join(parts))
        self.summary_line.configure(foreground=theme.AMBER if (check or failed or outside) else theme.MUTED)

    def _remove_rows(self, removed: set[_NameFields], clearing: bool = False) -> None:
        if self.busy or not removed:
            return
        for row in removed:
            row.dispose()
            # Removing an exhibit unticks it in the review; clearing the list leaves the review as it was.
            if row.exhibit and not clearing:
                for citation in row.exhibit.citations:
                    citation.include = False
        self.rows = [row for row in self.rows if row not in removed]
        if not clearing:
            self._sync_exhibits()
        self._refresh_batch()
        self._set_result("" if self.rows else "List cleared. Add files or a folder to start a batch.")

    def _refresh_batch(self) -> None:
        """Show the rows in list order. A row already on screen keeps its widgets and is only re-gridded:
        rebuilding about ten native widgets per row made every move, removal and addition slow."""
        listed = set(self.rows)
        for row in [row for row in self.table_rows if row not in listed]:
            self.table_rows.pop(row).destroy()
        counts = Counter(row.source.name.casefold() for row in self.rows if row.source)
        for index, row in enumerate(self.rows, 1):
            if row.source is None:
                label = row.exhibit.file.name if row.exhibit.file else "No file"
            else:
                label = row.source.name
                if counts[label.casefold()] > 1:
                    label = f"{row.source.parent.name} / {label}"
            cells = self.table_rows.get(row)
            if cells is not None and cells.label != label:
                self.table_rows.pop(row).destroy()
                cells = None
            if cells is None:
                cells = self.table_rows[row] = self._add_table_row(index, row, label)
        self._lay_out_rows()
        shown = [self.table_rows[row] for row in self.rows]
        serials = [cells.serial for cells in shown]
        if serials != sorted(serials):
            # Tab moves through widgets in stacking order, so restack a reordered table in list order.
            for cells in shown:
                cells.restack()
        self.row_widgets[:] = [widget for cells in shown for widget in cells.cells]
        self.row_decor[:] = [widget for cells in shown for widget in cells.decor]
        self._selection_changed()
        self.progress.grid_remove()
        self.progress_text.grid_remove()
        self.open_folder = None
        self.open_button.state(["disabled"])
        self.result_label.configure(text="Summary")
        self._hide_done()
        self._show_empty_zone()
        self._show_excel_options()
        self._update_steps()
        if self.rows:
            self.settings.grid()
        else:
            self.folder_text.set("")
            self.settings.grid_remove()

    def _add_table_row(self, index: int, row: _NameFields, label: str) -> _TableRow:
        band = "Stripe" if index % 2 == 0 else "Table"
        missing = row.source is None
        cells = _TableRow(label, missing, band)
        # Drag handlers look the row up, so they stay right after the row moves.
        def drag(event):
            return self._start_drag(event, self.rows.index(row))

        cells.stripe = ttk.Frame(self.table_body, style=f"{band}.TFrame")
        cells.decor.append(cells.stripe)
        check = cells.check = ttk.Checkbutton(self.table_body, variable=row.selected,
                                              command=self._selection_changed, style=f"{band}.TCheckbutton")
        name = ttk.Entry(self.table_body, font=theme.SMALL, width=12, style=f"{band}.File.TEntry")
        name.insert(0, label)
        name.configure(state="readonly", cursor="size_ns")
        name.bind("<ButtonPress-1>", drag)
        name.bind("<B1-Motion>", self._drag_motion)
        name.bind("<ButtonRelease-1>", self._end_drag)
        heading = cells.heading = ttk.Entry(self.table_body, textvariable=row.heading, font=theme.SMALL, width=11,
                                            style=f"{band}.Cell.TEntry")
        output = cells.output = ttk.Entry(self.table_body, textvariable=row.name, font=theme.SMALL, width=14,
                                          style=f"{band}.Cell.TEntry")
        status = cells.status = ttk.Label(self.table_body, textvariable=row.status, width=11, compound="left",
                                          wraplength=round(69 * self.scale),
                                          style=theme.status_style(band, row.status.get(), missing))
        row.on_change = partial(self._table_row_changed, cells)
        remove = ttk.Button(self.table_body, text="Remove", style="Row.TButton",
                            command=partial(self._remove_rows, {row}))
        cross = self._image("cross", theme.MUTED, 12)
        if cross:
            remove.configure(image=cross, text="", padding=(4, 3))
        tip(remove, "Remove this file from the list. The file itself is not deleted.")
        self.quicklook.bind(name, partial(self._row_look, row))
        cells.cells = [check, name, heading, output, status, remove]
        if missing and self.exhibit_mode and row.exhibit and self.report_state is not None:
            # A greyed-out exhibit can be given its file here. Its names stay editable.
            name.destroy()
            choices = self._file_choices(row)
            name = ttk.Combobox(self.table_body, values=list(choices), state="readonly", font=FONT, width=13,
                                height=16)
            current = row.exhibit.file
            name.set(str(current.relative_to(self.report_state.case)) if current else "Choose a file…")
            name.bind("<<ComboboxSelected>>", lambda _event, box=name: self._choose_exhibit_file(row, box, choices))
            name.bind("<MouseWheel>", lambda _event: "break")
            name.configure(postcommand=lambda box=name: bind_dropdown(
                self.quicklook, box, choices.get, self.report_state.case))
            self.quicklook.bind(name, partial(self._row_look, row))
            cells.cells[1] = name
        elif missing:
            name.state(["disabled"])
        cells.name = name
        if not isinstance(name, ttk.Combobox):
            cells.decor.append(self._tag_file(name, row.source or (row.exhibit.file if row.exhibit else None),
                                              missing, drag))
        description = cells.description = ui.Description(self.table_body, row, theme.STRIPE if index % 2 == 0
                                                          else theme.TABLE)
        description.convert = self._start_conversion
        self.quicklook.bind(description, partial(self._row_look, row))
        cells.cells.insert(4, description)
        if self.exhibit_mode:
            # Report batches flag descriptions to check, for example a shortened citation. The flag sits
            # inside the description's right end rather than in a column of its own, to save width.
            flag = tk.Label(self.table_body, textvariable=row.check, background=theme.AMBER_TINT,
                            foreground=theme.AMBER, font=("Segoe UI", 7, "bold"), padx=3, pady=0)
            self.quicklook.bind(flag, partial(self._row_look, row))
            cells.decor.append(flag)
            row.check_flag = (flag, description)
            text = ""
            if row.exhibit:
                # Repeats and other citations of the same file are listed in full in the hover box.
                text = row.exhibit.citations[0].text
                more = len(row.exhibit.citations) - 1
                if more:
                    text += f"\n+ {more} more citation{'s' if more != 1 else ''}"
            elif row.source is not None:
                text = NOT_IN_ANNEX  # Added without an exhibit number.
            cells.look = "Missing" if missing else "Check" if not row.exhibit else ""
            citation = cells.citation = ttk.Label(
                self.table_body, text=text, width=13, wraplength=100, font=theme.SMALL, cursor="size_ns",
                style=f"{band}.{cells.look}.TLabel" if cells.look else f"{band}.TLabel")
            citation.bind("<Configure>", self._wrap_cell)
            citation.bind("<ButtonPress-1>", drag)
            citation.bind("<B1-Motion>", self._drag_motion)
            citation.bind("<ButtonRelease-1>", self._end_drag)
            self.quicklook.bind(citation, partial(self._row_look, row))
            cells.cells.insert(1, citation)
        # Stack the row in column order, so Tab follows the columns.
        cells.restack()
        self._row_changed(status, band, missing, row, summary=False)
        return cells

    def _place_table_row(self, row: _NameFields, cells: _TableRow, index: int) -> None:
        """Grid a row's widgets on its line of the table, restriping them if the line's band changed."""
        if cells.index == index:
            return
        cells.index = index
        cells.stripe.grid(row=index, column=0, columnspan=10, sticky="nsew")
        for column, widget in enumerate(cells.cells):
            widget.grid(row=index, column=column, sticky="ew", padx=(6 if column == 0 else 0, 7), pady=3)
        band = "Stripe" if index % 2 == 0 else "Table"
        if band == cells.band:
            return
        cells.band = band
        cells.stripe.configure(style=f"{band}.TFrame")
        cells.check.configure(style=f"{band}.TCheckbutton")
        if not isinstance(cells.name, ttk.Combobox):
            cells.name.configure(style=f"{band}.File.TEntry")
        for entry in (cells.heading, cells.output):
            entry.configure(style=f"{band}.Cell.TEntry")
        background = theme.STRIPE if band == "Stripe" else theme.TABLE
        cells.description.configure(background=background, highlightbackground=background)
        if cells.citation is not None:
            cells.citation.configure(style=f"{band}.{cells.look}.TLabel" if cells.look else f"{band}.TLabel")
        self._row_changed(cells.status, band, cells.missing, row, summary=False)

    def _table_row_changed(self, cells: _TableRow, row: _NameFields, summary: bool = True) -> None:
        self._row_changed(cells.status, cells.band, cells.missing, row, summary)

    def _tag_file(self, entry: ttk.Entry, path: Path | None, missing: bool, drag) -> tk.Label:
        """A small coloured tag inside the file name showing what kind of file it is."""
        text, colour = theme.file_tag(path)
        tint = {"PDF": theme.RED_TINT, "XLS": theme.GREEN_TINT, "PPT": theme.AMBER_TINT,
                "MAIL": "#eeeafb"}.get(text, NAVY_TINT)
        tag = tk.Label(self.table_body, text=text, background=theme.HEADING if missing else tint,
                       foreground=theme.MUTED if missing else colour, font=("Segoe UI Semibold", 7),
                       padx=2, pady=2, cursor="size_ns")
        tag.place(in_=entry, x=4, rely=0.5, anchor="w")
        tag.lift(entry)
        # Dragging by the tag works like dragging by the file name.
        tag.bind("<ButtonPress-1>", drag)
        tag.bind("<B1-Motion>", self._drag_motion)
        tag.bind("<ButtonRelease-1>", self._end_drag)
        return tag

    def _row_changed(self, status: ttk.Label, band: str, missing: bool, row: _NameFields,
                     summary: bool = True) -> None:
        """Colour the status cell and give it an icon that matches the status."""
        if not status.winfo_exists():
            return
        flag = getattr(row, "check_flag", None)
        if flag is not None and flag[0].winfo_exists():
            mark, entry = flag
            if row.check.get():
                mark.place(in_=entry, relx=1, x=-4, rely=0.5, anchor="e")
                mark.lift(entry)
                entry.tag_configure("flag", rmargin=round(42*self.scale))
                entry.tag_add("flag", "1.0", "end")
                entry._fit()
            else:
                mark.place_forget()
                entry.tag_remove("flag", "1.0", "end")
                entry._fit()
        text = row.status.get()
        look = theme.STATUS_LOOK.get(text)
        image = self._image(*look) if look and not missing else None
        status.configure(style=theme.status_style(band, text, missing), image=image or "")
        if summary and self.screen == "conversion" and self.batch:
            self._update_summary()

    def _row_look(self, row: _NameFields):
        """What the hover box shows for a batch row: the file, and for exhibits their citation."""
        path = row.source or (row.exhibit.file if row.exhibit else None)
        extra = []
        if row.exhibit:
            extra.append(("Citations in report" if len(row.exhibit.citations) > 1 else "Citation in report",
                          "\n".join(citation.text for citation in row.exhibit.citations)))
            if row.source is None:
                extra.append(("Status", row.status.get()))
        elif self.exhibit_mode:
            extra.append(("Annex A", "Not listed. This file was added without an exhibit number."))
        if row.auto_description and row.auto_description != READING:
            if row.typed_description() is not None:
                extra.append(("Suggested description", row.auto_description))
            if row.check.get():
                extra.append(("Why check", row.check_reason))
        case = self.report_state.case if self.exhibit_mode and self.report_state else None
        return ("batch", id(row), str(path)), path, extra, None if path else "No file chosen", case

    @staticmethod
    def _wrap_cell(event) -> None:
        if str(event.widget.cget("wraplength")) != str(event.width):
            event.widget.configure(wraplength=event.width)

    def _add_single_fields(self, row: _NameFields) -> None:
        for index, (label, variable) in enumerate((
            ("Header text (optional)", row.heading), ("Output file name", row.name),
            ("Description for the annex", row.description),
        )):
            field = ttk.Label(self.single_fields, text=label, style="Paper.TLabel")
            field.grid(row=index * 2, column=0, sticky="w", pady=(3, 2))
            if index == 2:
                entry = ui.Description(self.single_fields, row, "white", single=True)
                entry.convert = self._start_conversion
            else:
                entry = ttk.Entry(self.single_fields, textvariable=variable, font=FONT, width=10)
            entry.grid(row=index * 2 + 1, column=0, sticky="ew")
            self.row_widgets.extend((field, entry))
            if index == 2:
                self.quicklook.bind(entry, partial(self._row_look, row))

    def _start_conversion(self, *, selected_only: bool = False) -> None:
        if self.busy or not self.rows:
            return
        folder = Path(self.folder_text.get().strip().strip('"'))
        if issue := output_folder_issue(folder, self.sync):
            self._set_result(issue)
            return
        requests = [(index, row.request()) for index, row in enumerate(self.rows)
                    if row.source is not None and (not selected_only or row.selected.get())]
        if not requests:
            self._set_result("The selected rows have no file to convert.")
            return
        options = {key: value.get() for key, value in self.excel_options.items()}
        self.open_folder = None
        self.open_button.state(["disabled"])
        self._hide_done()
        self._set_busy(True)
        if self.batch:
            for index, _ in requests:
                self.rows[index].status.set("Pending")
            self.progress.configure(maximum=len(requests), value=0, mode="determinate")
            self.progress.grid()
            self._show_progress(0, len(requests))
            self.result_label.configure(text="Summary")
            self._set_result("Converting files…")
            annex = None
            if self.annex_choice.get() and not selected_only:
                plan = self._annex_plan()
                annex = plan if plan.entries else None
            self._launch(self._run_batch, requests, folder, options, annex)
        else:
            self.progress.configure(mode="indeterminate")
            self.progress.grid()
            self.progress.start(15)
            request = requests[0][1]
            self._set_result(f"Converting {request.source.name}…")
            annex = self._annex_entries() if self.annex_choice.get() else None
            self._launch(self._run_single, request, folder, options, annex)
        self.root.after(75, self._poll)

    def _show_progress(self, done: int, total: int, failed: int = 0) -> None:
        self.progress_text.configure(text=f"{done} of {total} converted" + (f", {failed} failed" if failed else ""))
        self.progress_text.grid()
        if self.desktop is not None:
            self.desktop.progress(done, total, failed=bool(failed))

    def _launch(self, action, *args) -> None:
        Thread(target=action, args=args, daemon=True).start()

    def _poll(self) -> None:
        while self.busy:
            try:
                action = self.events.get_nowait()
            except Empty:
                self.root.after(75, self._poll)
                return
            action()

    def _set_busy(self, busy: bool) -> None:
        self.busy = busy
        state = "disabled" if busy else "!disabled"
        for widget in (*self.editable, *self.row_widgets, self.convert_button):
            widget.state([state])
        if self.batch:
            if busy:
                self.annex_button.grid_remove()
                self.summary_line.grid_remove()
            else:
                self.annex_button.grid()
                self.summary_line.grid()
            self._selection_changed()
        self._update_steps()

    def _run_single(self, request: _Request, folder: Path, options: dict, annex: list | None = None,
                    overwrite: bool = False) -> None:
        destination = folder / request.name
        annex_path = None
        try:
            folder.mkdir(parents=True, exist_ok=True)
            try:
                result = convert(request.source, destination, request.heading, overwrite=overwrite, **options)
            except FileExistsError:
                if overwrite:
                    raise
                self.events.put(partial(self._request_overwrite, request, folder, options, annex))
                return
        except Exception as error:
            outcome = _Result(request, error=str(error) or type(error).__name__)
        else:
            warnings = result.warnings
            if annex is not None:
                try:
                    annex_path = write_annex(annex, folder)
                    warnings = (*warnings, f"Annex saved to {annex_path}")
                except (OSError, ValueError) as error:
                    warnings = (*warnings, f"Could not save the annex. {error}")
            outcome = _Result(request, result.destination, warnings, annex=annex_path)
        self.events.put(partial(self._finish_single, outcome))

    def _request_overwrite(self, request: _Request, folder: Path, options: dict, annex: list | None) -> None:
        destination = folder / request.name
        if messagebox.askyesno(
            "Replace existing PDF?",
            f"A file already exists at this location. Replace it?\n\n{destination}",
            parent=self.root, default=messagebox.NO,
        ):
            self._launch(self._run_single, request, folder, options, annex, True)
        else:
            self.progress.stop()
            self.progress.grid_remove()
            self._set_busy(False)
            self._set_result("The existing file was kept. Change the output name or folder to try again.")

    def _finish_single(self, result: _Result) -> None:
        self.progress.stop()
        self.progress.grid_remove()
        self._set_busy(False)
        if result.destination:
            self.open_folder = result.destination.parent
            self.open_button.state(["!disabled"])
            details = "\n".join((f"PDF saved to {result.destination}", *result.warnings))
        else:
            details = f"Conversion failed\n{result.error}"
            if hint := advice(result.error):
                details += f"\nWhat to do: {hint}"
        self._set_result(details)
        notes = [w for w in result.warnings if not w.startswith("Annex saved")]
        self._show_done(int(result.destination is not None), int(result.destination is None), bool(notes),
                        result.destination.parent if result.destination else None, result.annex)
        self._tell_desktop("Conversion finished" if result.destination else "Conversion failed",
                           result.request.source.name)

    def _tell_desktop(self, title: str, message: str) -> None:
        if self.desktop is not None:
            self.desktop.progress(0, 0)
            self.desktop.notify(title, message)

    def _run_batch(self, requests: list[tuple[int, _Request]], folder: Path, options: dict,
                   annex: _AnnexPlan | None = None) -> None:
        results = []
        for index, request in requests:
            self.events.put(partial(self._mark_batch_running, index))
            try:
                folder.mkdir(parents=True, exist_ok=True)
                requested_path = folder / request.name
                while True:
                    destination = available_path(requested_path)
                    try:
                        result = convert(request.source, destination, request.heading, **options)
                    except FileExistsError:
                        continue
                    break
                outcome = _Result(request, result.destination, result.warnings)
            except Exception as error:
                outcome = _Result(request, error=str(error) or type(error).__name__)
            results.append(outcome)
            self.events.put(partial(self._update_batch_row, index, outcome, len(results), len(requests),
                                    sum(r.destination is None for r in results)))
        summary = self._batch_summary(results, folder)
        annex_path = None
        annex_attention = False
        if annex is not None:
            failed = {index for (index, _), result in zip(requests, results) if result.destination is None}
            done = {index for index, _ in requests} - failed
            check, annex_attention = annex.check(failed, done)
            try:
                annex_path = write_annex(annex.lines(failed), folder, annex.report)
                note = f"Annex saved  {annex_path.name}\n{check}"
            except (OSError, ValueError) as error:
                note = f"Could not save the annex. {error}"
            head, rest = summary.split("\n", 2)[:2], summary.split("\n", 2)[2:]
            summary = "\n".join([*head, "", note, *rest])
        log_path, log_error = None, ""
        try:
            while True:
                log_path = available_path(folder / "Conversion log.txt")
                try:
                    with log_path.open("x", encoding="utf-8-sig") as log:
                        log.write(summary)
                except FileExistsError:
                    continue
                break
        except OSError as error:
            log_path, log_error = None, str(error)
        counts = (sum(r.destination is not None for r in results), sum(r.destination is None for r in results),
                  any(r.warnings for r in results))
        self.events.put(partial(self._finish_batch, summary, folder, log_path, log_error, counts, annex_path,
                                annex_attention))

    def _mark_batch_running(self, index: int) -> None:
        self.rows[index].status.set("Converting…")

    def _update_batch_row(self, index: int, result: _Result, completed: int, total: int = 0,
                          failed: int = 0) -> None:
        status = "Saved" if result.destination else "Failed"
        if result.warnings:
            status = "Saved with warnings"
        self.rows[index].status.set(status)
        self.progress.configure(value=completed)
        self._show_progress(completed, total or completed, failed)

    @staticmethod
    def _batch_summary(results: list[_Result], folder: Path) -> str:
        saved = sum(result.destination is not None for result in results)
        lines = [f"{saved} saved, {len(results) - saved} failed", f"Output folder  {folder}"]
        for result in results:
            lines.append("")
            if result.destination is None:
                lines.extend((f"Failed  {result.request.source.name}", f"  {result.error}"))
                if hint := advice(result.error):
                    lines.append(f"  What to do: {hint}")
                continue
            name = result.destination.name
            lines.append(f"Saved  {result.request.source.name} → {name}")
            if name != result.request.name:
                lines.append(f"  Renamed from {result.request.name} because that name was already in use.")
            lines.extend(f"  {warning}" for warning in result.warnings)
        return "\n".join(lines) + "\n"

    def _finish_batch(self, summary: str, folder: Path, log_path: Path | None, log_error: str,
                      counts: tuple[int, int, bool], annex_path: Path | None = None,
                      annex_attention: bool = False) -> None:
        saved_count, failed_count, warnings = counts
        saved = bool(saved_count)
        self._set_busy(False)
        self.progress_text.grid_remove()
        self.result_label.configure(text=f"Summary · {log_path.name}" if log_path else "Summary")
        if log_error:
            summary += f"\nCould not save the log. {log_error}"
        self._set_result(summary)
        if saved and self.sync.library_for(folder.resolve()):
            self.batch_status.configure(text=SHAREPOINT_NOTICE)
            self.batch_status.grid()
            self._show_sharepoint_summary(summary)
        if folder.is_dir():
            self.open_folder = folder
            self.open_button.state(["!disabled"])
        self._show_done(saved_count, failed_count, warnings, folder if folder.is_dir() else None, annex_path,
                        annex_attention)
        self._tell_desktop("Batch finished", f"{saved_count} saved, {failed_count} failed"
                           + (" and Annex A saved" if annex_path else ""))

    def _show_sharepoint_summary(self, summary: str) -> None:
        window = self.summary_window = tk.Toplevel(self.root)
        window.title("Batch summary")
        window.transient(self.root)
        window.protocol("WM_DELETE_WINDOW", self._close_summary)
        window.bind("<Escape>", lambda _: self._close_summary())
        ttk.Label(window, text=SHAREPOINT_NOTICE, style="Field.TLabel", wraplength=540).pack(
            anchor="w", padx=16, pady=(16, 10)
        )
        details = ScrolledText(window, width=76, height=12, font=FONT, wrap="word", padx=6, pady=5)
        details.insert("1.0", summary)
        details.configure(state="disabled")
        details.pack(fill="both", expand=True, padx=16)
        ttk.Button(window, text="Close", command=self._close_summary).pack(anchor="e", padx=16, pady=12)

    def _close_summary(self) -> None:
        if self.summary_window is not None:
            self.summary_window.destroy()
            self.summary_window = None

    def _set_result(self, text: str) -> None:
        self._close_summary()
        if self.batch:
            self.batch_status.configure(text="")
            self.batch_status.grid_remove()
        if text:
            self.results.grid()
            self._fit_summary()
        else:
            self.results.grid_remove()
        self.result_text.configure(state="normal")
        self.result_text.delete("1.0", "end")
        self.result_text.insert("1.0", text)
        self.result_text.configure(state="disabled")
        self.result_text.yview_moveto(0)

    def _open_output(self) -> None:
        if self.open_folder:
            try:
                os.startfile(self.open_folder)
            except OSError as error:
                messagebox.showerror("Could not open the folder", str(error), parent=self.root)

    def _close(self) -> None:
        if self.busy:
            self.root.bell()
        else:
            for row in self.rows:
                row.dispose()
            if self.desktop is not None:
                self.desktop.clear_notice()
            self.root.destroy()


def main() -> None:
    from .desktop import Desktop, sharpen_text

    sharpen_text()
    root = tk.Tk()
    app = ExhibitApp(root, Settings.load(), Desktop(root))
    try:
        root.mainloop()
    finally:
        app.desktop.clear_notice()


if __name__ == "__main__":
    main()

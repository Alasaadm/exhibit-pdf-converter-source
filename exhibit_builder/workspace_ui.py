"""Shared shell and read-only previews. All evidence stays in the local conversion pipeline."""
from functools import partial
from pathlib import Path
import tempfile
import tkinter as tk
from tkinter import ttk
from tkinter.scrolledtext import ScrolledText

from PIL import Image, ImageTk
import pymupdf

from . import __version__, theme as t
from .desktop import ASSETS
from .pipeline import convert


def artwork(app, name, width, height):
    size = (round(width * app.scale), round(height * app.scale))
    key = name, size
    if key not in app.images:
        with Image.open(ASSETS / (name + ".png")) as raw:
            app.images[key] = ImageTk.PhotoImage(raw.resize(size, Image.LANCZOS), master=app.root)
    return app.images[key]


def shell(app, files, guide):
    bar = tk.Frame(app.shell, bg=t.BAR)
    bar.pack(fill="x")
    tk.Label(bar, image=artwork(app, "brand", 25, 30), bg=t.BAR, bd=0).pack(
        side="left", padx=(20, 9), pady=9)
    tk.Label(bar, text="Exhibit PDF Converter", font=("Segoe UI Semibold", 14),
             fg="white", bg=t.BAR).pack(side="left")
    tk.Label(bar, image=artwork(app, "arcs", 315, 98), bg=t.BAR, bd=0).place(
        relx=1, x=-155, rely=.5, anchor="e")

    def show_menu(menu, button):
        menu.tk_popup(button.winfo_rootx(), button.winfo_rooty() + button.winfo_height())

    for label, menu, glyph, key in (("Help", guide, "help", "h"), ("File", files, "menu", "f")):
        button = ttk.Button(bar, text="  " + label, style="Bar.TButton",
                            image=app._image(glyph, "#ffffff"), compound="left")
        button.configure(command=partial(show_menu, menu, button))
        button.pack(side="right", padx=(4, 14))
        app.root.bind(f"<Alt-{key}>", lambda event, b=button: b.invoke())
    tk.Frame(app.shell, height=3, bg=t.NAVY_MID).pack(fill="x")
    nav = tk.Frame(app.shell, bg="white")
    nav.pack(fill="x")
    app.tabs = {}
    for index, (label, glyph) in enumerate((("Home", "home"), ("Single file", "document"),
                                            ("Batch", "files"), ("Report review", "report"))):
        item = tk.Frame(nav, bg="white")
        item.pack(side="left", padx=(16 if not index else 7, 6))
        button = ttk.Button(item, text="  " + label, compound="left", command=partial(app.navigate, index))
        button.pack()
        tk.Frame(item, bg="white", height=3).pack(fill="x")
        app.tabs[index] = (item, button, glyph)
    tk.Frame(app.shell, bg=t.LINE, height=1).pack(fill="x")
    footer = tk.Frame(app.shell, bg="white", padx=18, pady=4)
    footer.pack(fill="x", side="bottom")
    tk.Label(footer, text="  Offline processing", image=app._image("shield", t.GREEN, 14), compound="left",
             font=t.SMALL, bg="white", fg=t.MUTED).pack(side="left")
    tk.Label(footer, text="Version " + __version__, font=t.SMALL, bg="white", fg=t.MUTED).pack(side="right")
    line = tk.Frame(app.shell, bg=t.LINE, height=1)
    line.pack(fill="x", side="bottom")
    app.footer, app.footer_line = footer, line


def select_tab(app, active):
    for key, (item, button, glyph) in app.tabs.items():
        button.configure(style="Selected.Tab.TButton" if key == active else "Tab.TButton",
                         image=app._image(glyph, t.ACTION if key == active else t.MUTED))
        item.winfo_children()[-1].configure(bg=t.ACTION if key == active else "white")


def home(app):
    view = app.view
    view.rowconfigure(0, weight=3)
    view.rowconfigure(2, weight=4)
    body = ttk.Frame(view)
    body.grid(row=1, column=0, sticky="ew", padx=round(42 * app.scale))
    body.columnconfigure(0, weight=1)
    ttk.Label(body, text="What would you like to do?", style="Title.TLabel",
              font=("Segoe UI Semibold", 21)).grid(row=0, sticky="w")
    ttk.Label(body, text="Prepare labelled PDFs and check Annex A against your exhibit list.",
              foreground=t.MUTED, font=("Segoe UI", 11)).grid(row=1, sticky="w", pady=(4, 20))
    cards = ttk.Frame(body)
    cards.grid(row=2, sticky="ew")
    app.home_cards = []
    for i, spec in enumerate((
        ("document", "Convert one file", "Preview the PDF label and its numbered entry in Annex A."),
        ("files", "Convert a batch", "Number files and check for missing or failed conversions."),
        ("list", "Build exhibit list from report", "Match cited sources and decide how to include extra files."),
    )):
        cards.columnconfigure(i, weight=1, uniform="tasks")
        card = app._card(cards, *spec, partial(app.navigate, i + 1))
        card.grid(row=0, column=i, sticky="nsew", padx=(0 if not i else 7, 0 if i == 2 else 7))
        app.home_cards.append(card)
    strip = tk.Frame(body, bg="white", highlightbackground="#bed3e4", highlightthickness=1, padx=14, pady=6)
    strip.grid(row=3, sticky="ew", pady=(17, 0))
    tk.Label(strip, text="  " + ("Drag files or folders here to start" if app.drop_ready else
             "Choose a task to get started"), font=("Segoe UI", 10), bg="white", fg=t.MUTED,
             image=app._image("upload", t.ACTION), compound="left").pack(side="left")
    sample = ttk.Button(strip, text="  Try with sample files", style="Tab.TButton", command=app.try_samples,
                        image=app._image("sample", t.ACTION), compound="left")
    sample.pack(side="right")
    t.tip(sample, "Open a batch of made-up files to practise with or to show colleagues.")
    fields = tk.Canvas(view, height=1, width=1, bg=t.PAGE, highlightthickness=0)
    fields.grid(row=2, sticky="nsew")
    if "fields" not in app.images:
        # Decode the large drawing once; Home is shown again on every return to it.
        with Image.open(ASSETS / "fields.png") as src:
            app.images["fields"] = src.copy()
    drawing = app.images["fields"]

    def resize(event):
        if fields.pending:
            fields.after_cancel(fields.pending)
        def repaint():
            fields.pending = None
            height = min(event.height, max(1, round(event.width * .14)))
            fields.image = ImageTk.PhotoImage(drawing.resize((event.width, height), Image.LANCZOS), master=fields)
            fields.delete("all")
            fields.create_image(0, event.height, anchor="sw", image=fields.image)
        fields.pending = fields.after(45, repaint)

    fields.pending = None
    fields.bind("<Configure>", resize)
    fields.bind("<Destroy>", lambda event: fields.after_cancel(fields.pending) if fields.pending else None)
    app.home_cards[0].focus_set()


def annex_window(app, entries, summary, save):
    """Display the same numbers, descriptions and missing-file markers sent to Word."""
    win, body = app._dialog("Annex A preview")
    win.resizable(True, True)
    body.columnconfigure(0, weight=1)
    body.rowconfigure(1, weight=1)
    ttk.Label(body, text=summary, wraplength=round(550 * app.scale), justify="left",
              foreground=t.NAVY).grid(row=0, column=0, sticky="ew", pady=(0, 10))
    page = ScrolledText(body, width=64, height=14, wrap="word", relief="flat", background="white",
                        foreground=t.INK, font=("Calibri", 11), padx=22, pady=18, spacing3=8)
    page.grid(row=1, column=0, sticky="nsew")
    page.tag_configure("heading", font=("Calibri", 12, "bold"), spacing3=16)
    page.tag_configure("note", font=("Calibri", 11, "italic"), foreground=t.RED)
    page.insert("end", "ANNEX A: LIST OF EXHIBITS\n", "heading")
    for number, text, note in entries:
        page.insert("end", f"{number}.   {text}")
        if note:
            page.insert("end", f" [{note}]", "note")
        page.insert("end", "\n")
    page.configure(state="disabled")
    actions = ttk.Frame(body)
    actions.grid(row=2, column=0, sticky="e", pady=(12, 0))
    ttk.Button(actions, text="Close", command=win.destroy).pack(side="left", padx=8)

    def accept():
        win.destroy()
        save()

    ttk.Button(actions, text="Save annex", style="Action.TButton", command=accept).pack(side="left")
    win.maxsize(max(350, app.root.winfo_screenwidth()-50), max(320, app.root.winfo_screenheight()-100))
    app._place(win)
    win.grab_set()


def render_page(path, heading, options, max_size):
    """Render a real first page with the same offline pipeline, without writing to the output directory."""
    with tempfile.TemporaryDirectory(prefix="exhibit-preview-") as tmp:
        result = convert(path, Path(tmp) / "preview.pdf", heading, **options)
        with pymupdf.open(result.destination) as pdf:
            page = pdf[0]
            ratio = min(max_size / max(page.rect.width, page.rect.height), 3)
            pix = page.get_pixmap(matrix=pymupdf.Matrix(ratio, ratio), colorspace=pymupdf.csRGB, alpha=False)
            return Image.frombytes("RGB", (pix.width, pix.height), pix.samples), len(pdf)


class Proof(ttk.Frame):
    """The single-file proof is generated on request. Never show a stale stamp."""
    def __init__(self, app, parent):
        super().__init__(parent, style="Paper.TFrame", padding=1)
        self.app = app
        self.image = self.row = None
        self.annex = False
        self.traces = []
        self.timer = None
        tools = ttk.Frame(self, style="Table.TFrame", padding=(7, 6))
        tools.pack(fill="x")
        self.pdf_button = ttk.Button(tools, text="PDF preview", command=lambda: self.switch(False))
        self.doc_button = ttk.Button(tools, text="Annex A", command=lambda: self.switch(True))
        self.pdf_button.pack(side="left")
        self.doc_button.pack(side="left", padx=3)
        self.label = ttk.Label(tools, style="Table.TLabel", font=t.SMALL, foreground=t.MUTED)
        self.label.pack(side="right", padx=4)
        self.canvas = tk.Canvas(self, height=1, width=1, background="#e6edf3", highlightthickness=0)
        self.canvas.pack(fill="both", expand=True)
        self.generate = ttk.Button(self.canvas, text="Generate preview", command=self.start)
        self.canvas.bind("<Configure>", self.schedule)
        self.canvas.bind("<Button-1>", self.enlarge)
        self.canvas.bind("<Return>", self.enlarge)
        self.canvas.configure(takefocus=True)
        self.bind("<Destroy>", self.detach)
        self.switch(False)

    def detach(self, event=None):
        if self.timer:
            self.after_cancel(self.timer)
            self.timer = None
        for variable, token in self.traces:
            variable.trace_remove("write", token)
        self.traces.clear()
        self.image = self.photo = self.row = None

    def attach(self, row):
        self.detach()
        self.row = row
        self.pages = 0
        self.error = ""
        for v in [row.heading, *self.app.excel_options.values()]:
            self.traces.append((v, v.trace_add("write", self.invalidate)))
        self.traces.append((row.description, row.description.trace_add("write", self.schedule)))
        self.switch(False)

    def invalidate(self, *_args):
        self.image = None
        self.error = ""
        self.schedule()

    def schedule(self, *_args):
        if self.timer:
            self.after_cancel(self.timer)
        self.timer = self.after(50, self.draw)

    def switch(self, annex):
        self.annex = annex
        for active, b in ((annex, self.doc_button), (not annex, self.pdf_button)):
            b.configure(style="Selected.Tab.TButton" if active else "Tab.TButton")
        self.draw()

    def start(self):
        app = self.app
        if not self.row or app.busy:
            return
        options = {k: v.get() for k, v in app.excel_options.items()}
        app._set_busy(True)
        self.generate.configure(text="Preparing…", state="disabled")
        app._launch(self._worker, self.row.source, self.row.heading.get(), options, round(1200 * app.scale))
        app.root.after(70, app._poll)

    def _worker(self, *args):
        try:
            result = render_page(*args)
        except Exception as error:
            self.app.events.put(partial(self.finish, None, 0, str(error)))
        else:
            self.app.events.put(partial(self.finish, *result))

    def enlarge(self, event=None):
        if self.app.busy or self.annex or not self.image:
            return
        win, body = self.app._dialog("PDF preview · First page")
        im = self.image.copy()
        im.thumbnail((max(250, win.winfo_screenwidth()-120), max(250, win.winfo_screenheight()-180)),
                     Image.LANCZOS)
        win.image = ImageTk.PhotoImage(im, master=win)
        ttk.Label(body, image=win.image).pack()
        win.bind("<Button-1>", lambda _event: win.destroy())
        self.app._place(win)
        win.grab_set()

    def finish(self, image, pages, error=""):
        self.image, self.pages, self.error = image, pages, error
        self.app._set_busy(False)
        self.generate.configure(text="Generate preview", state="normal")
        self.draw()

    def draw(self):
        if self.timer:
            self.after_cancel(self.timer)
            self.timer = None
        c = self.canvas
        c.delete("all")
        c.configure(cursor="arrow")
        self.generate.place_forget()
        w, h = c.winfo_width(), c.winfo_height()
        self.label.configure(text="")
        if not self.row or w < 60 or h < 60:
            return
        if self.annex:
            number, text = self.app._annex_entries()[0]
            self.label.configure(text=f"Entry {number}")
            c.create_rectangle(15, 12, w-15, h-12, fill="white", outline=t.LINE)
            c.create_text(30, 29, anchor="nw", text="ANNEX A: LIST OF EXHIBITS", fill=t.NAVY,
                          font=("Calibri", 11, "bold"), width=w-60)
            c.create_text(30, 64, text=f"{number}.   {text}", width=w-60, anchor="nw",
                          font=("Calibri", 11), fill=t.INK)
        elif self.image:
            copy = self.image.copy()
            copy.thumbnail((w-20, h-20), Image.LANCZOS)
            self.photo = ImageTk.PhotoImage(copy, master=self)
            c.create_image(w//2, h//2, image=self.photo)
            c.configure(cursor="hand2")
            self.label.configure(text=f"1 of {self.pages}  ·  Enlarge")
        else:
            c.create_text(w//2, h//2-25, text=self.error[:130] or "Preview the first page with your header.",
                          font=t.SMALL, fill=t.RED if self.error else t.MUTED, width=w-35, justify="center")
            self.generate.place(relx=.5, rely=.5, y=20, anchor="center")



class Description(tk.Text):
    """A wrapped inline editor backed by the same StringVar as the annex and the batch."""

    def __init__(self, parent, row, background, single=False):
        super().__init__(parent, width=14, height=2 if single else 1, font=("Segoe UI", 10) if single else t.SMALL,
                         wrap="word", undo=True, padx=4, pady=4, borderwidth=0, highlightthickness=1,
                         background=background, foreground=t.INK, highlightcolor=t.ACTION,
                         highlightbackground=t.LINE if single else background)
        self.row, self.single = row, single
        self.trace = row.description.trace_add("write", self._read)
        self._read()
        self.bind("<<Modified>>", self._write)
        self.bind("<Configure>", self._fit)
        self.bind("<Tab>", self._next)
        self.bind("<Shift-Tab>", self._previous)
        self.bind("<Destroy>", self._detach)
        self.bind("<MouseWheel>", self._wheel)
        self.bind("<Control-Return>", lambda event: self._convert())
        self.bind("<Return>", self._no_newline)
        self.bind("<KP_Enter>", self._no_newline)
        self.bind("<Shift-Return>", self._no_newline)
        self.convert = None

    def _convert(self):
        if self.convert:
            self.convert()
        return "break"

    def _wheel(self, event):
        # A batch description that fits lets the wheel through to the window, which scrolls the table.
        # A longer one, or the single-file description, scrolls its own text and nothing else.
        if self.single or self.yview() != (0.0, 1.0):
            self.yview_scroll(-int(event.delta / 120), "units")
            return "break"
        return None

    @staticmethod
    def _no_newline(_event):
        # A description is one annex entry: Enter never starts a new line (Ctrl+Enter converts).
        return "break"

    def _next(self, event):
        self.tk_focusNext().focus_set()
        return "break"

    def _previous(self, event):
        self.tk_focusPrev().focus_set()
        return "break"

    def _detach(self, event):
        self.row.description.trace_remove("write", self.trace)

    def state(self, states):
        self.configure(state="disabled" if "disabled" in states else "normal")

    def _fit(self, *_):
        if self.single or self.winfo_width() <= 1:
            return
        count = self.count("1.0", "end-1c", "displaylines")
        height = min(6, 1 + (count[0] if count else 0))
        if self.cget("height") != height:
            self.configure(height=height)

    def _read(self, *_):
        value = self.row.description.get()
        if self.get("1.0", "end-1c") == value:
            return
        state = self.cget("state")
        self.configure(state="normal")
        self.delete("1.0", "end")
        self.insert("1.0", value)
        self.edit_reset()
        self.edit_modified(False)
        self.configure(state=state)
        self._fit()

    def _write(self, event):
        if self.edit_modified():
            self.edit_modified(False)
            text = self.get("1.0", "end-1c")
            # Pasted line breaks become spaces, as they would in Annex A.
            self.row.description.set(" ".join(text.splitlines()) if "\n" in text else text)
            self._fit()

"""The navy look: colours, button styles, icons, file-type tags and hover tips."""

from __future__ import annotations

from functools import lru_cache
from pathlib import Path
import tkinter as tk
from tkinter import font as tkfont, ttk


NAVY = "#123b5d"
BAR = "#103958"
ACTION = "#006fb6"
NAVY_HOVER = "#055b97"
NAVY_PRESSED = "#044477"
NAVY_MID = "#229ad5"
NAVY_TINT = "#e6f1fb"
NAVY_DISABLED = "#8faabe"
INK = "#20394f"
MUTED = "#50687d"
LINE = "#d3e0eb"
PAGE = "#f4f8fb"
TABLE = "#ffffff"
STRIPE = "#f8fbfd"
HEADING = "#eef4f8"
GREEN, GREEN_TINT = "#227050", "#e3f3eb"
AMBER, AMBER_TINT = "#925716", "#fff1d9"
RED, RED_TINT = "#a13545", "#fbe9ed"
GREY = "#4c657d"
SMALL = ("Segoe UI", 9)
SEMIBOLD = ("Segoe UI Semibold", 10)

# Segoe icon font glyphs, shipped with Windows 10 and 11.
GLYPH = {
    "home": "\uE80F", "report": "\uE8A1", "shield": "\uEA18", "right": "\uE72A",
    "preview": "\uE7B3", "menu": "\uE700", "added": "\uE710", "panel": "\uE8A0", "search": "\uE721",
    "document": "\uE8A5", "files": "\uE8C8", "list": "\uE8FD", "mail": "\uE715", "folder": "\uE8B7",
    "upload": "\uE898", "check": "\uE73E", "cross": "\uE711", "warning": "\uE7BA", "clock": "\uE823",
    "sync": "\uE895", "info": "\uE946", "help": "\uE897", "copy": "\uE8C8", "sample": "\uEA80",
    "next": "\uE76C", "add": "\uE710",
}
ICON_FONTS = ("Segoe Fluent Icons", "Segoe MDL2 Assets")
ICON_FILES = ("SegoeIcons.ttf", "segmdl2.ttf")

# Status text shown in a batch row: (glyph, colour).
STATUS_LOOK = {
    "Pending": ("clock", GREY),
    "Converting…": ("sync", NAVY),
    "Saved": ("check", GREEN),
    "Saved with warnings": ("warning", AMBER),
    "Failed": ("cross", RED),
}

# File-type tags beside each file name: (label, colour).
FILE_TAGS = (
    ({".pdf"}, "PDF", "#A32D2D"),
    ({".doc", ".docx", ".odt", ".ott", ".rtf", ".txt"}, "DOC", "#185FA5"),
    ({".xls", ".xlsx", ".xlsm", ".xlsb", ".ods", ".ots", ".csv"}, "XLS", "#3B6D11"),
    ({".ppt", ".pptx", ".odp", ".otp"}, "PPT", "#993C1D"),
    ({".msg", ".eml"}, "MAIL", "#534AB7"),
    ({".jpg", ".jpeg", ".png", ".tif", ".tiff"}, "IMG", "#0F6E56"),
    ({".odg", ".otg"}, "DRAW", "#72243E"),
)


def file_tag(path: Path | None) -> tuple[str, str]:
    suffix = path.suffix.casefold() if path else ""
    for suffixes, label, colour in FILE_TAGS:
        if suffix in suffixes:
            return label, colour
    return ("FILE" if path else "NONE"), GREY


def icon_font(root: tk.Misc) -> str | None:
    families = set(tkfont.families(root))
    return next((name for name in ICON_FONTS if name in families), None)


def scale(root: tk.Misc) -> float:
    """1.0 at 100 % Windows scaling, 1.5 at 150 %."""
    try:
        return max(1.0, root.winfo_fpixels("1i") / 96)
    except tk.TclError:
        return 1.0


@lru_cache(maxsize=None)
def _icon_font_file() -> str | None:
    fonts = Path(r"C:\Windows\Fonts")
    return next((str(fonts / name) for name in ICON_FILES if (fonts / name).is_file()), None)


def glyph_image(root: tk.Misc, name: str, colour: str, size: int = 16):
    """A small coloured icon for ttk widgets, which cannot mix an icon font with text."""
    pixels = round(size * scale(root))
    top = root.winfo_toplevel()
    # Images belong to one Tk interpreter, so each window keeps its own.
    cache = top.__dict__.setdefault("_glyph_images", {})
    key = (name, colour, pixels)
    if key in cache:
        return cache[key]
    try:
        from PIL import Image, ImageDraw, ImageFont, ImageTk
    except ImportError:
        return None
    big = pixels * 4
    image = Image.new("RGBA", (big, big), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    rgb = tuple(int(colour[i:i + 2], 16) for i in (1, 3, 5))
    font_file = _icon_font_file()
    if font_file:
        font = ImageFont.truetype(font_file, int(big * 0.86))
        draw.text((big / 2, big / 2), GLYPH[name], font=font, fill=(*rgb, 255), anchor="mm")
    else:
        draw.ellipse((big * 0.2, big * 0.2, big * 0.8, big * 0.8), fill=(*rgb, 255))
    photo = ImageTk.PhotoImage(image.resize((pixels, pixels), Image.LANCZOS), master=root)
    cache[key] = photo
    return photo


def configure(root: tk.Misc, font: tuple) -> None:
    """Set up the navy styles on top of the native Windows look."""
    style = ttk.Style(root)
    style.theme_use("clam")
    root.configure(background=PAGE)
    bold = SEMIBOLD
    style.configure(".", font=font, background=PAGE, foreground=INK, bordercolor=LINE,
                    lightcolor=LINE, darkcolor=LINE, selectbackground=ACTION, selectforeground="white")
    style.configure("TButton", font=("Segoe UI Semibold", 9), foreground=NAVY, padding=(10, 6),
                    width=-1, background=TABLE, bordercolor="#c4d5e2", lightcolor=TABLE, darkcolor=TABLE)
    style.map("TButton", background=[("pressed", NAVY_TINT), ("active", "#edf7ff")],
              foreground=[("disabled", "#8297aa"), ("active", ACTION)],
              bordercolor=[("active", "#86b9dc"), ("focus", ACTION)])
    style.configure("Title.TLabel", font=("Segoe UI Semibold", 17), foreground=NAVY)
    style.configure("Field.TLabel", font=bold, foreground=NAVY)
    style.configure("Row.TButton", font=SMALL, padding=(6, 4))
    style.configure("Muted.TLabel", foreground=MUTED, font=SMALL)
    style.configure("Summary.TLabel", foreground=MUTED, font=SMALL)
    style.configure("Paper.TFrame", background=TABLE, relief="solid", borderwidth=1)
    style.configure("Paper.TLabel", background=TABLE, foreground=NAVY, font=SEMIBOLD)
    style.configure("Paper.TRadiobutton", background=TABLE, foreground=INK, indicatorcolor=TABLE)
    style.map("Paper.TRadiobutton", indicatorcolor=[("selected", ACTION)], background=[("active", TABLE)])
    style.configure("TEntry", fieldbackground=TABLE, padding=(6, 5))
    style.configure("TCombobox", padding=4, arrowsize=13, arrowcolor=NAVY)
    style.map("TCombobox", fieldbackground=[("readonly", TABLE)], selectbackground=[("readonly", TABLE)],
              selectforeground=[("readonly", INK)])
    style.configure("TCheckbutton", font=SMALL, indicatorcolor=TABLE)
    style.map("TCheckbutton", indicatorcolor=[("selected", NAVY_TINT)], background=[("active", NAVY_TINT)])
    style.configure("Action.TButton", font=bold, padding=(13, 7), foreground="white", background=ACTION,
                    bordercolor=ACTION, lightcolor=ACTION, darkcolor=ACTION, focuscolor="white", relief="flat")
    fills = [("disabled", NAVY_DISABLED), ("pressed", NAVY_PRESSED), ("active", NAVY_HOVER)]
    style.map("Action.TButton", background=fills, bordercolor=fills, lightcolor=fills, darkcolor=fills,
              foreground=[("disabled", "#f3f7fb"), ("!disabled", TABLE)])
    style.configure("Tab.TButton", background=TABLE, foreground=MUTED, padding=(10, 7),
                    bordercolor=TABLE, darkcolor=TABLE, lightcolor=TABLE, font=SEMIBOLD)
    style.configure("Selected.Tab.TButton", foreground=ACTION, background="#edf7ff", bordercolor=NAVY_TINT)
    style.configure("Bar.TButton", foreground=TABLE, background=BAR, bordercolor=BAR,
                    lightcolor=BAR, darkcolor=BAR, padding=(7, 4))
    style.map("Bar.TButton", background=[("active", NAVY_HOVER)], foreground=[("active", TABLE)])
    # The batch search: a borderless field and clear button inside one white box that draws the border.
    style.configure("Search.TEntry", padding=(4, 4), fieldbackground=TABLE, bordercolor=TABLE,
                    lightcolor=TABLE, darkcolor=TABLE)
    style.map("Search.TEntry", bordercolor=[("focus", TABLE)], lightcolor=[("focus", TABLE)])
    style.configure("Search.TButton", background=TABLE, bordercolor=TABLE, lightcolor=TABLE, darkcolor=TABLE,
                    padding=(4, 3))
    style.map("Search.TButton", background=[("active", NAVY_TINT)], bordercolor=[("focus", TABLE)])
    # A navy progress bar instead of the Windows green one.
    try:
        style.element_create("Accent.Progressbar.pbar", "from", "clam", "Horizontal.Progressbar.pbar")
    except tk.TclError:
        pass
    style.layout("Accent.Horizontal.TProgressbar", [("Horizontal.Progressbar.trough", {"sticky": "nswe", "children": [
        ("Accent.Progressbar.pbar", {"side": "left", "sticky": "ns"})]})])
    style.configure("Accent.Horizontal.TProgressbar", background=NAVY_MID, bordercolor=NAVY_MID,
                    lightcolor=NAVY_MID, darkcolor=NAVY_MID, troughcolor="#e3e5e8", thickness=14)
    # The batch table: white rows, every other one lightly striped.
    for name, background in (("Table", TABLE), ("Stripe", STRIPE), ("Head", HEADING)):
        style.configure(f"{name}.TFrame", background=background)
        style.configure(f"{name}.TLabel", background=background)
        style.configure(f"{name}.TCheckbutton", background=background)
        style.configure(f"{name}.Missing.TLabel", background=RED_TINT, foreground=RED, font=SMALL, padding=(4, 3))
        style.configure(f"{name}.Check.TLabel", background=background, foreground="#a15c00",
                        font=(font[0], 9, "bold"))
        style.configure(f"{name}.Row.TButton", font=(font[0], 9), padding=(5, 2), background=background)
        for status, (_glyph, colour) in STATUS_LOOK.items():
            tint = {GREEN: GREEN_TINT, RED: RED_TINT, AMBER: AMBER_TINT, NAVY: NAVY_TINT}.get(colour, HEADING)
            style.configure(f"{name}.{_status_key(status)}.TLabel", background=tint, foreground=colour,
                            padding=(4, 3), font=("Segoe UI Semibold", 9))
        for prefix, padding in (("Cell", (2, 4)), ("File", (round(36 * scale(root)), 4, 1, 4)),
                                ("Flagged", (2, 4, round(38 * scale(root)), 4))):
            entry = f"{name}.{prefix}.TEntry"
            style.configure(entry, padding=padding, fieldbackground=background, bordercolor=background,
                            lightcolor=background, darkcolor=background)
            style.map(entry, bordercolor=[("focus", ACTION), ("active", LINE)],
                      fieldbackground=[("readonly", background), ("focus", TABLE)])
    style.configure("Head.TLabel", font=("Segoe UI Semibold", 9), foreground="#415b70")
    # Room inside the file-name box for the file-type tag.
    style.configure("File.TEntry", padding=(round(40 * scale(root)), 1, 2, 1))
    # A description marked Check leaves room at its right end for the small Check flag.
    style.configure("Flagged.TEntry", padding=(2, 1, round(44 * scale(root)), 1))
    # Let Tk apply the borrowed theme elements now rather than at an idle moment after closing.
    root.update_idletasks()


def _status_key(status: str) -> str:
    return "".join(ch for ch in status if ch.isalpha())


def status_style(band: str, status: str, missing: bool) -> str:
    if missing:
        return f"{band}.Missing.TLabel"
    return f"{band}.{_status_key(status)}.TLabel" if status in STATUS_LOOK else f"{band}.TLabel"


class Tooltip:
    """A short explanation that appears after the pointer rests on a control."""

    def __init__(self, widget: tk.Misc, text: str, delay: int = 550) -> None:
        self.widget, self.text, self.delay = widget, text, delay
        self.window: tk.Toplevel | None = None
        self.timer = None
        widget.bind("<Enter>", self._schedule, add="+")
        widget.bind("<Leave>", self.hide, add="+")
        widget.bind("<ButtonPress>", self.hide, add="+")
        widget.bind("<Destroy>", self.hide, add="+")

    def _schedule(self, _event=None) -> None:
        self._cancel()
        self.timer = self.widget.after(self.delay, self.show)

    def _cancel(self) -> None:
        if self.timer is not None:
            try:
                self.widget.after_cancel(self.timer)
            except tk.TclError:
                pass
            self.timer = None

    def show(self) -> None:
        self.timer = None
        if self.window is not None or not self.widget.winfo_exists():
            return
        window = self.window = tk.Toplevel(self.widget)
        window.wm_overrideredirect(True)
        window.attributes("-topmost", True)
        tk.Label(window, text=self.text, background="#2C2C2A", foreground="white", font=("Segoe UI", 9),
                 justify="left", wraplength=round(280 * scale(self.widget)), padx=9, pady=6).pack()
        window.update_idletasks()
        x = self.widget.winfo_rootx()
        y = self.widget.winfo_rooty() + self.widget.winfo_height() + 6
        right = self.widget.winfo_screenwidth() - window.winfo_reqwidth() - 8
        window.geometry(f"+{max(0, min(x, right))}+{y}")

    def hide(self, _event=None) -> None:
        self._cancel()
        if self.window is not None:
            try:
                self.window.destroy()
            except tk.TclError:
                pass
            self.window = None


def tip(widget: tk.Misc, text: str) -> tk.Misc:
    widget._tooltip = Tooltip(widget, text)
    return widget

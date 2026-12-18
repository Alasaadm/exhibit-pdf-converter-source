"""Short read-only summaries of evidence files, and the hover box that shows them."""

from __future__ import annotations

from concurrent.futures import ThreadPoolExecutor
from dataclasses import dataclass, field
from datetime import datetime
from email import policy
from email.parser import BytesParser
from email.utils import getaddresses, parseaddr, parsedate_to_datetime
from pathlib import Path
from queue import Empty, Queue
import re
from threading import Lock
import tkinter as tk
from zipfile import ZipFile

from defusedxml import ElementTree as XML

from .report_list import _local


TEXT_LIMIT = 300
XML_LIMIT = 40_000_000  # Bytes of document XML read for the opening text.
W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
A = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
P = "{http://schemas.openxmlformats.org/presentationml/2006/main}"
S = "{http://schemas.openxmlformats.org/spreadsheetml/2006/main}"
R = "{http://schemas.openxmlformats.org/officeDocument/2006/relationships}"
PKG = "{http://schemas.openxmlformats.org/package/2006/relationships}"
DC = "{http://purl.org/dc/elements/1.1/}"
OFFICE = "{urn:oasis:names:tc:opendocument:xmlns:office:1.0}"
TEXT = "{urn:oasis:names:tc:opendocument:xmlns:text:1.0}"
TABLE = "{urn:oasis:names:tc:opendocument:xmlns:table:1.0}"
DRAW = "{urn:oasis:names:tc:opendocument:xmlns:drawing:1.0}"
META = "{urn:oasis:names:tc:opendocument:xmlns:meta:1.0}"
IMAGE_TYPES = {".jpg", ".jpeg", ".png", ".tif", ".tiff", ".gif", ".bmp", ".webp"}
JUNK_TITLE = re.compile(
    r"^(?:untitled|document\d*|presentation\d*|book\d*|powerpoint presentation|slide \d+|"
    r"microsoft (?:word|powerpoint|excel) - .*|.*\.(?:docx?|xlsx?|pptx?|pdf|rtf|txt))$", re.I,
)


@dataclass(frozen=True)
class Person:
    name: str
    address: str

    def display(self) -> str:
        return self.name or self.address


@dataclass
class EmailFacts:
    sender: Person | None = None
    to: list[Person] = field(default_factory=list)
    cc: list[Person] = field(default_factory=list)
    date: datetime | None = None
    subject: str = ""
    attachments: list[str] = field(default_factory=list)


@dataclass
class Summary:
    path: Path
    name: str
    folder: str = ""
    size: int | None = None
    modified: datetime | None = None
    kind: str = "File"
    facts: list[tuple[str, str]] = field(default_factory=list)
    text: str = ""
    note: str = ""
    title: str = ""
    email: EmailFacts | None = None
    readable: bool = True


def _clip(text: str, limit: int = TEXT_LIMIT) -> str:
    text = " ".join(text.split())
    return text if len(text) <= limit else text[:limit].rsplit(" ", 1)[0] + " …"


def _title(value, path: Path) -> str:
    title = " ".join(str(value or "").split())
    if not title or JUNK_TITLE.match(title) or title.casefold() == path.stem.casefold():
        return ""
    return title


def _size(count: int) -> str:
    for unit in ("bytes", "KB", "MB", "GB"):
        if count < 1024 or unit == "GB":
            return f"{count:,.0f} {unit}" if unit == "bytes" else f"{count:,.1f} {unit}"
        count /= 1024
    return ""


def long_date(value: datetime | None) -> str:
    """A date as the reports write it, for example 1 November 2021."""
    return f"{value.day} {value:%B %Y}" if value else ""


def _people(value: str) -> list[Person]:
    value = (value or "").strip("\x00 ")
    if not value:
        return []
    # Outlook separates recipients with semicolons, and display names may contain commas.
    parts = [parseaddr(part) for part in value.split(";")] if ";" in value else getaddresses([value])
    people = []
    for name, address in parts:
        name = " ".join(name.strip(" '\"").split())
        if name or address:
            people.append(Person(name, address))
    return people


def _zip_xml(archive: ZipFile, name: str):
    if name not in archive.namelist() or archive.getinfo(name).file_size > XML_LIMIT:
        return None
    return XML.fromstring(archive.read(name))


def _collect(paragraphs, limit: int = TEXT_LIMIT) -> str:
    found, length = [], 0
    for text in paragraphs:
        text = " ".join(text.split())
        if text:
            found.append(text)
            length += len(text)
            if length >= limit:
                break
    return _clip(" ".join(found))


def _read_pdf(path: Path, summary: Summary) -> None:
    import pymupdf

    with pymupdf.open(path) as pdf:
        pages = pdf.page_count
        summary.kind = f"PDF, {pages} page{'s' if pages != 1 else ''}"
        metadata = pdf.metadata or {}
        summary.title = _title(metadata.get("title"), path)
        author = " ".join((metadata.get("author") or "").split())
        text = ""
        for page in pdf.pages(0, min(pages, 3)):
            text += " " + page.get_text()
            if len(text.strip()) >= TEXT_LIMIT:
                break
    if summary.title:
        summary.facts.append(("Title", summary.title))
    if author:
        summary.facts.append(("Author", author))
    summary.text = _clip(text)
    if not summary.text:
        summary.note = "No readable text. It may be a scan."


def _core(archive: ZipFile, path: Path, summary: Summary, open_document: bool) -> None:
    root = _zip_xml(archive, "meta.xml" if open_document else "docProps/core.xml")
    if root is None:
        return
    summary.title = _title(root.findtext(f".//{DC}title"), path)
    author = root.findtext(f".//{DC}creator") or root.findtext(f".//{META}initial-creator") or ""
    if summary.title:
        summary.facts.append(("Title", summary.title))
    if author.strip():
        summary.facts.append(("Author", " ".join(author.split())))


def _read_word(path: Path, summary: Summary) -> None:
    open_document = path.suffix.lower() in {".odt", ".ott"}
    summary.kind = "Word document" if not open_document else "OpenDocument text"
    with ZipFile(path) as archive:
        _core(archive, path, summary, open_document)
        root = _zip_xml(archive, "content.xml" if open_document else "word/document.xml")
    if root is None:
        return
    if open_document:
        paragraphs = ("".join(p.itertext()) for p in root.iter() if p.tag in (f"{TEXT}p", f"{TEXT}h"))
    else:
        paragraphs = ("".join(t.text or "" for t in p.iter(f"{W}t")) for p in root.iter(f"{W}p"))
    summary.text = _collect(paragraphs)


def _relationships(archive: ZipFile, name: str) -> dict[str, str]:
    folder, file = name.rsplit("/", 1)
    root = _zip_xml(archive, f"{folder}/_rels/{file}.rels")
    if root is None:
        return {}
    targets = {}
    for item in root.iter(f"{PKG}Relationship"):
        target = item.get("Target", "")
        targets[item.get("Id")] = target.lstrip("/") if target.startswith("/") else f"{folder}/{target}"
    return targets


def _read_excel(path: Path, summary: Summary) -> None:
    with ZipFile(path) as archive:
        if path.suffix.lower() in {".ods", ".ots"}:
            _core(archive, path, summary, True)
            root = _zip_xml(archive, "content.xml")
            tables = list(root.iter(f"{TABLE}table")) if root is not None else []
            names = [table.get(f"{TABLE}name", "") for table in tables]
            cells = (("".join(p.itertext()) for p in tables[0].iter(f"{TEXT}p")) if tables else ())
        else:
            _core(archive, path, summary, False)
            book = _zip_xml(archive, "xl/workbook.xml")
            sheets = list(book.iter(f"{S}sheet")) if book is not None else []
            names = [sheet.get("name", "") for sheet in sheets]
            shared_root = _zip_xml(archive, "xl/sharedStrings.xml")
            shared = ["".join(t.text or "" for t in item.iter(f"{S}t"))
                      for item in shared_root.iter(f"{S}si")] if shared_root is not None else []
            targets = _relationships(archive, "xl/workbook.xml")
            first = targets.get(sheets[0].get(f"{R}id")) if sheets else None
            sheet = _zip_xml(archive, first) if first else None
            cells = _cell_values(sheet, shared) if sheet is not None else ()
        values = []
        for value in cells:
            value = " ".join(str(value).split())
            if value:
                values.append(value)
            if len(values) >= 8:
                break
    count = len(names)
    summary.kind = f"Spreadsheet, {count} sheet{'s' if count != 1 else ''}"
    if names:
        summary.facts.append(("Sheets", _clip(", ".join(names), 160)))
    summary.text = _clip(" · ".join(values))


def _cell_values(sheet, shared):
    for cell in sheet.iter(f"{S}c"):
        kind = cell.get("t")
        if kind == "inlineStr":
            yield "".join(t.text or "" for t in cell.iter(f"{S}t"))
            continue
        value = cell.findtext(f"{S}v")
        if value is None:
            continue
        if kind == "s":
            try:
                yield shared[int(value)]
            except (ValueError, IndexError):
                continue
        else:
            yield value


def _read_slides(path: Path, summary: Summary) -> None:
    with ZipFile(path) as archive:
        if path.suffix.lower() in {".odp", ".otp"}:
            _core(archive, path, summary, True)
            root = _zip_xml(archive, "content.xml")
            pages = list(root.iter(f"{DRAW}page")) if root is not None else []
            count = len(pages)
            first = _collect(("".join(p.itertext()) for p in pages[0].iter(f"{TEXT}p")), 160) if pages else ""
        else:
            _core(archive, path, summary, False)
            presentation = _zip_xml(archive, "ppt/presentation.xml")
            ids = list(presentation.iter(f"{P}sldId")) if presentation is not None else []
            count = len(ids)
            targets = _relationships(archive, "ppt/presentation.xml")
            slide = _zip_xml(archive, targets[ids[0].get(f"{R}id")]) if ids else None
            first = _slide_title(slide) if slide is not None else ""
    summary.kind = f"Presentation, {count} slide{'s' if count != 1 else ''}"
    if first:
        summary.facts.append(("First slide", first))


def _slide_title(slide) -> str:
    texts = []
    for shape in slide.iter(f"{P}sp"):
        placeholder = shape.find(f".//{P}ph")
        text = _collect(("".join(t.text or "" for t in p.iter(f"{A}t")) for p in shape.iter(f"{A}p")), 160)
        if placeholder is not None and placeholder.get("type") in {"title", "ctrTitle"} and text:
            return text
        if text:
            texts.append(text)
    return texts[0] if texts else ""


def _email_summary(summary: Summary, facts: EmailFacts, body: str) -> None:
    summary.email = facts
    if facts.sender:
        sender = facts.sender
        summary.facts.append(("From", f"{sender.name} <{sender.address}>" if sender.name and sender.address
                              else sender.display()))
    for label, people in (("To", facts.to), ("Cc", facts.cc)):
        if people:
            names = [person.display() for person in people]
            shown = ", ".join(names[:4]) + (f" and {len(names) - 4} others" if len(names) > 4 else "")
            summary.facts.append((label, shown))
    if facts.date:
        summary.facts.append(("Date", f"{long_date(facts.date)}, {facts.date:%H:%M}"))
    if facts.subject:
        summary.facts.append(("Subject", facts.subject))
    if facts.attachments:
        summary.facts.append(("Attachments", _clip(", ".join(facts.attachments), 200)))
    summary.text = _clip(body)


def _html_text(html: str) -> str:
    from bs4 import BeautifulSoup

    soup = BeautifulSoup(html, "html.parser")
    for tag in soup(["style", "script", "head"]):
        tag.decompose()
    return soup.get_text(" ")


def _read_eml(path: Path, summary: Summary) -> None:
    summary.kind = "Email"
    with path.open("rb") as stream:
        parsed = BytesParser(policy=policy.default).parse(stream)
    try:
        date = parsedate_to_datetime(str(parsed.get("Date", "")))
    except (TypeError, ValueError, IndexError):
        date = None
    sender = _people(str(parsed.get("From", "")))
    facts = EmailFacts(
        sender[0] if sender else None, _people(str(parsed.get("To", ""))), _people(str(parsed.get("Cc", ""))),
        date, " ".join(str(parsed.get("Subject", "")).split()),
        [part.get_filename() for part in parsed.iter_attachments() if part.get_filename()],
    )
    body = ""
    part = parsed.get_body(preferencelist=("plain", "html"))
    if part is not None:
        try:
            body = part.get_content()
        except (LookupError, ValueError):
            body = ""
        if part.get_content_type() == "text/html":
            body = _html_text(body)
    _email_summary(summary, facts, body)


def _read_msg(path: Path, summary: Summary) -> None:
    import extract_msg
    from extract_msg.enums import DeencapType, ErrorBehavior
    from extract_msg.msg_classes import MessageBase

    summary.kind = "Outlook email"
    behavior = ErrorBehavior.ATTACH_SUPPRESS_ALL | ErrorBehavior.RTFDE
    with extract_msg.openMsg(path, errorBehavior=behavior) as parsed:
        if not isinstance(parsed, MessageBase):
            summary.kind = "Outlook item"
            summary.note = "This Outlook file is not an email."
            return
        date = parsed.date
        if isinstance(date, datetime) or date is None:
            when = date
        else:
            try:
                when = parsedate_to_datetime(str(date))
            except (TypeError, ValueError, IndexError):
                when = None
        sender = _people(parsed.sender or "")
        names = []
        for item in parsed.attachments:
            if getattr(item, "hidden", False):
                continue
            name = getattr(item, "longFilename", None) or getattr(item, "shortFilename", None)
            names.append(name or getattr(item, "displayName", None) or "Attachment")
        facts = EmailFacts(sender[0] if sender else None, _people(parsed.to or ""), _people(parsed.cc or ""),
                           when, " ".join((parsed.subject or "").strip("\x00").split()), names)
        body = (parsed.body or "").strip("\x00")
        if not body.strip():
            html = parsed.getStream("__substg1.0_10130102")
            if html:
                body = _html_text(html.decode("utf-8", "replace") if isinstance(html, bytes) else html)
            elif parsed.rtfBody:
                try:
                    body = parsed.deencapsulateBody(parsed.rtfBody, DeencapType.PLAIN) or ""
                except Exception:
                    body = ""
    _email_summary(summary, facts, body)


def _read_image(path: Path, summary: Summary) -> None:
    from PIL import Image

    with Image.open(path) as image:
        width, height = image.size
        summary.kind = f"Image, {width} × {height} pixels"
        exif = image.getexif()
        taken = exif.get_ifd(0x8769).get(0x9003) or exif.get(0x0132)
    if taken:
        try:
            when = datetime.strptime(str(taken).strip("\x00 "), "%Y:%m:%d %H:%M:%S")
            summary.facts.append(("Date taken", f"{long_date(when)}, {when:%H:%M}"))
        except ValueError:
            pass


def _read_ole(path: Path, summary: Summary) -> None:
    import olefile

    summary.kind = {".doc": "Word document (old format)", ".xls": "Spreadsheet (old format)",
                    ".ppt": "Presentation (old format)"}[path.suffix.lower()]
    with olefile.OleFileIO(str(path)) as container:
        metadata = container.get_metadata()

    def text(value):
        return value.decode("cp1252", "replace") if isinstance(value, bytes) else str(value or "")

    summary.title = _title(text(metadata.title), path)
    if summary.title:
        summary.facts.append(("Title", summary.title))
    if text(metadata.author).strip():
        summary.facts.append(("Author", text(metadata.author).strip()))
    if metadata.create_time:
        summary.facts.append(("Created", long_date(metadata.create_time)))
    summary.note = "Only the details are shown for this older format."


def _read_text(path: Path, summary: Summary) -> None:
    with path.open("rb") as stream:
        raw = stream.read(64 * 1024)
    if path.suffix.lower() == ".rtf":
        summary.kind = "Rich text document"
        text = raw.decode("cp1252", "replace")
        text = re.sub(r"\{\\\*[^{}]*\}", " ", text)
        text = re.sub(r"\\'[0-9a-f]{2}", "", text, flags=re.I)
        text = re.sub(r"\\[a-z]+-?\d* ?", " ", text, flags=re.I)
        text = re.sub(r"[{}\\]", " ", text)
        text = re.sub(r"\b(?:Arial|Calibri|Times New Roman|Courier New|Symbol)\b;?", " ", text)
    else:
        summary.kind = "Text file"
        for encoding in ("utf-8-sig", "utf-16", "cp1252"):
            try:
                text = raw.decode(encoding)
                if encoding != "utf-16" or raw[:2] in (b"\xff\xfe", b"\xfe\xff"):
                    break
            except UnicodeDecodeError:
                continue
        else:
            text = raw.decode("cp1252", "replace")
    summary.text = _clip(text)


READERS = {
    ".pdf": _read_pdf,
    **dict.fromkeys((".docx", ".docm", ".dotx", ".odt", ".ott"), _read_word),
    **dict.fromkeys((".xlsx", ".xlsm", ".ods", ".ots"), _read_excel),
    **dict.fromkeys((".pptx", ".pptm", ".odp", ".otp"), _read_slides),
    ".eml": _read_eml,
    ".msg": _read_msg,
    **dict.fromkeys(IMAGE_TYPES, _read_image),
    **dict.fromkeys((".doc", ".xls", ".ppt"), _read_ole),
    **dict.fromkeys((".txt", ".csv", ".rtf"), _read_text),
}

_CACHE: dict[tuple[str, int, int], Summary] = {}
_CACHE_LOCK = Lock()
_POOL = ThreadPoolExecutor(max_workers=2, thread_name_prefix="quicklook")


def summarize(path: Path, case_folder: Path | None = None) -> Summary:
    """Read a few details from the start of a file. Never raises and never changes the file."""
    path = Path(path)
    summary = Summary(path, path.name)
    try:
        summary.folder = str(path.parent.relative_to(case_folder)) if case_folder else str(path.parent)
    except ValueError:
        summary.folder = str(path.parent)
    if summary.folder == ".":
        summary.folder = "Case folder"
    try:
        local = _local(path) and path.is_file()
    except OSError:
        local = False
    if not local:
        summary.kind, summary.note, summary.readable = "File", "Not on this computer.", False
        return summary
    try:
        info = path.stat()
    except OSError:
        summary.note, summary.readable = "Could not read this file.", False
        return summary
    key = (str(path), info.st_size, info.st_mtime_ns)
    with _CACHE_LOCK:
        cached = _CACHE.get(key)
    if cached is not None:
        return cached
    summary.size = info.st_size
    summary.modified = datetime.fromtimestamp(info.st_mtime)
    reader = READERS.get(path.suffix.lower())
    if reader is not None:
        try:
            reader(path, summary)
        except Exception:
            if summary.kind == "File":
                summary.kind = f"{path.suffix[1:].upper()} file"
            summary.facts.clear()
            summary.text = ""
            summary.note, summary.readable = "Could not read this file. It may be damaged, locked or protected.", False
    with _CACHE_LOCK:
        if len(_CACHE) > 2000:
            _CACHE.clear()
        _CACHE[key] = summary
    return summary


def summarize_later(path: Path, case_folder: Path | None = None):
    """Start reading on a worker thread and return the Future."""
    return _POOL.submit(summarize, path, case_folder)


def summary_lines(summary: Summary) -> list[tuple[str, str]]:
    """Labelled lines for display. An empty label means a plain line."""
    lines = [("", summary.kind)]
    lines.extend(summary.facts)
    if summary.text:
        lines.append(("Opens with", summary.text))
    details = [summary.folder]
    if summary.size is not None:
        details.append(_size(summary.size))
    if summary.modified:
        details.append(f"modified {long_date(summary.modified)}")
    lines.append(("Location", " · ".join(filter(None, details))))
    if summary.note:
        lines.append(("Note", summary.note))
    return lines


def bind_dropdown(look: "QuickLook", combo, resolve, case_folder: Path | None = None) -> None:
    """Describe the file under the mouse inside an open Combobox list. resolve(text) gives a Path or None."""
    if getattr(combo, "_quicklook_bound", False):
        return
    try:
        popdown = str(combo.tk.call("ttk::combobox::PopdownWindow", combo))
    except tk.TclError:
        return
    combo._quicklook_bound = True
    listbox = f"{popdown}.f.l"

    def motion(_x, y):
        try:
            index = int(combo.tk.call(listbox, "nearest", int(y)))
            text = str(combo.tk.call(listbox, "get", index))
        except (tk.TclError, ValueError):
            return
        path = resolve(text)
        if path is None:
            look.hide()
            return
        look.request(combo.winfo_pointerx(), combo.winfo_pointery(), ("list", str(path)), path,
                     case_folder=case_folder)

    hide = combo.register(look.hide)
    combo.tk.call("bind", listbox, "<Motion>", f"+{combo.register(motion)} %x %y")
    for sequence in ("<Leave>", "<ButtonPress>", "<MouseWheel>"):
        combo.tk.call("bind", listbox, sequence, f"+{hide}")
    combo.tk.call("bind", popdown, "<Unmap>", f"+{hide}")


class QuickLook:
    """A small box that describes a file while the mouse rests on it."""

    DELAY = 400
    WIDTH = 440

    def __init__(self, root: tk.Misc, font=("Segoe UI", 10)) -> None:
        self.root = root
        self.font = font
        self.window: tk.Toplevel | None = None
        self.timer = None
        self.key = None
        self.results: Queue = Queue()
        self.polling = False
        for sequence in ("<Deactivate>", "<Unmap>"):
            try:
                root.bind(sequence, lambda _event: self.hide(), add="+")
            except tk.TclError:
                pass

    def bind(self, widget: tk.Misc, provider) -> None:
        """provider() returns (key, path or None, extra lines, heading) or None for nothing to show."""
        widget.bind("<Enter>", lambda event: self._hover(event, provider), add="+")
        widget.bind("<Leave>", lambda _event: self.hide(), add="+")
        for sequence in ("<ButtonPress>", "<MouseWheel>", "<KeyPress>"):
            widget.bind(sequence, lambda _event: self.hide(), add="+")

    def _hover(self, event, provider) -> None:
        look = provider()
        if look is None:
            self.hide()
            return
        self.request(event.x_root, event.y_root, *look)

    def request(self, x: int, y: int, key, path: Path | None, extra=(), heading: str | None = None,
                case_folder: Path | None = None) -> None:
        if key is not None and key == self.key:
            return
        self.hide()
        self.key = key
        self.timer = self.root.after(self.DELAY, self._open, x, y, key, path, list(extra), heading, case_folder)

    def hide(self) -> None:
        if self.timer is not None:
            try:
                self.root.after_cancel(self.timer)
            except tk.TclError:
                pass
            self.timer = None
        if self.window is not None:
            try:
                self.window.destroy()
            except tk.TclError:
                pass
            self.window = None
        self.key = None

    def _open(self, x, y, key, path, extra, heading, case_folder) -> None:
        self.timer = None
        if self.key != key:
            return
        window = self.window = tk.Toplevel(self.root)
        window.withdraw()
        window.overrideredirect(True)
        try:
            window.attributes("-topmost", True)
        except tk.TclError:
            pass
        window.configure(background="#8c96a3")
        self.body = tk.Frame(window, background="#fffdf6", padx=10, pady=8)
        self.body.pack(padx=1, pady=1)
        self.position = (x, y)
        self.extra, self.heading = extra, heading
        if path is None:
            self._fill(None)
            return
        future = summarize_later(path, case_folder)
        if future.done():
            self._fill(future.result())
            return
        self._fill(Summary(Path(path), Path(path).name, kind="Reading…"))
        future.add_done_callback(lambda done, key=key: self.results.put((key, done)))
        if not self.polling:
            self.polling = True
            self.root.after(60, self._poll)

    def _poll(self) -> None:
        while True:
            try:
                key, future = self.results.get_nowait()
            except Empty:
                break
            if key == self.key and self.window is not None:
                self._fill(future.result())
        if self.key is not None and self.window is not None and not self._settled():
            self.root.after(60, self._poll)
        else:
            self.polling = False

    def _settled(self) -> bool:
        return getattr(self, "_shown_kind", "") != "Reading…"

    def _fill(self, summary: Summary | None) -> None:
        if self.window is None:
            return
        for child in self.body.winfo_children():
            child.destroy()
        bold = (self.font[0], self.font[1], "bold")
        small = (self.font[0], max(8, self.font[1] - 1))
        title = self.heading or (summary.name if summary else "No file chosen")
        tk.Label(self.body, text=title, font=bold, background="#fffdf6", anchor="w", justify="left",
                 wraplength=self.WIDTH).pack(fill="x")
        lines = list(self.extra)
        if summary is not None:
            if self.heading:
                lines.append(("File", summary.name))
            lines.extend(summary_lines(summary))
        self._shown_kind = summary.kind if summary else ""
        grid = tk.Frame(self.body, background="#fffdf6")
        grid.pack(fill="x")
        line = 0
        for label, value in lines:
            if not value:
                continue
            color = "#8a5a00" if label in ("Why check", "Note") else "#1f2933"
            if not label:
                tk.Label(grid, text=value, font=self.font, foreground="#4a5563", background="#fffdf6",
                         anchor="w", justify="left", wraplength=self.WIDTH).grid(
                    row=line, column=0, columnspan=2, sticky="w", pady=(2, 2))
            else:
                tk.Label(grid, text=label, font=(self.font[0], max(8, self.font[1] - 1), "bold"),
                         foreground="#4a5563", background="#fffdf6", anchor="nw").grid(
                    row=line, column=0, sticky="nw", pady=(3, 0))
                tk.Label(grid, text=value, font=small if label == "Opens with" else self.font, foreground=color,
                         background="#fffdf6", anchor="w", justify="left", wraplength=self.WIDTH - 120).grid(
                    row=line, column=1, sticky="w", padx=(10, 0), pady=(3, 0))
            line += 1
        self._place()

    def _place(self) -> None:
        window = self.window
        window.update_idletasks()
        x, y = self.position
        width, height = window.winfo_reqwidth(), window.winfo_reqheight()
        screen_width, screen_height = window.winfo_screenwidth(), window.winfo_screenheight()
        left = min(x + 16, max(0, screen_width - width - 4))
        top = y + 20
        if top + height > screen_height - 40:
            top = max(0, y - height - 12)
        window.geometry(f"+{left}+{top}")
        window.deiconify()
        window.lift()

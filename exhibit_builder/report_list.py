"""Local case-folder indexing, editable exhibit assignments and Excel export."""
from collections import Counter, defaultdict
from dataclasses import dataclass, field
from email import policy
from email.parser import BytesHeaderParser
from io import BytesIO
from pathlib import Path
import re
import stat
import unicodedata
from zipfile import BadZipFile, ZipFile

from defusedxml import ElementTree as XML
import olefile
import pymupdf
import xlsxwriter

from .citations import LIST_TYPES, ReportSource, read_citations, read_list
from .locations import is_network_path
from .naming import available_path
from .pipeline import SUPPORTED_EXTENSIONS, _CLOUD_RECALL_ATTRIBUTES


@dataclass
class Citation:
    text: str
    file: Path | None
    strength: str
    include: bool = True
    number: int | None = None
    shared: bool = False
    references: tuple[str, ...] = ("Unspecified",)
    candidates: tuple[Path, ...] = ()
    # A later citation of a document cited earlier joins that citation's exhibit.
    repeat_of: "Citation | None" = field(default=None, compare=False, repr=False)
    repeat_check: bool = False  # Joined on a near match: the user should look at it.
    not_repeat: bool = False  # The user unjoined it, so it is never joined again automatically.
    own_match: tuple = field(default=(), compare=False, repr=False)  # file, strength, candidates

    @property
    def is_repeat(self) -> bool:
        return self.repeat_of is not None and anchor(self) is not self

    @property
    def match_status(self):
        if not self.include:
            return "Excluded"
        if self.is_repeat:
            return f"Repeat of Exhibit {self.number}" + (" · Check" if self.repeat_check else "")
        if self.strength == "Unclear":
            return f"Unclear ({len(self.candidates)})"
        if self.file and self.file.suffix.lower() not in SUPPORTED_EXTENSIONS:
            return "Unsupported · Shared" if self.shared else "Unsupported"
        return "Shared · Check" if self.shared else self.strength


def anchor(row: Citation) -> Citation:
    """The citation a repeat joined, following chains, as long as it is still included."""
    seen = {id(row)}
    while row.repeat_of is not None and row.repeat_of.include and id(row.repeat_of) not in seen:
        row = row.repeat_of
        seen.add(id(row))
    return row


def group_key(row: Citation):
    """Citations with the same key share one exhibit number."""
    root = anchor(row)
    return root.file if root.file else id(root)


def renumber(rows: list[Citation]) -> int:
    # Shared means different citations were pointed at one file by hand or by matching, not by joining.
    counts = Counter(group_key(row) for row in rows if row.include and not row.is_repeat)
    numbers = {}
    total = 0
    for row in rows:
        row.number = None
        if row.is_repeat and anchor(row).file != row.file:
            row.file = anchor(row).file
        row.shared = row.include and not row.is_repeat and counts[group_key(row)] > 1
        if not row.include:
            continue
        key = group_key(row)
        if key in numbers:
            row.number = numbers[key]
        else:
            total += 1
            row.number = total
            numbers[key] = total
    return total


def _repeat_keys(text: str) -> tuple[str, str, bool]:
    """(exact key, near key, several) for the document a citation names, ignoring pages and comments."""
    from .describe import REFERENCE, SEVERAL, base_wording

    wording, _, several = base_wording(text)
    if several:
        cuts = [match.start() for pattern in (REFERENCE, SEVERAL) if (match := pattern.search(wording))]
        wording = wording[:min(cuts)] if cuts else wording
    wording = unicodedata.normalize("NFKC", wording).casefold()
    wording = re.sub(r"[’`´]", "'", wording)
    wording = re.sub(r"'s\b|'(?=\W|$)", "", wording)  # Jones's, Jones' and Jones are the same name.
    words = re.findall(r"[^\W_]+", wording)
    if words[:1] == ["the"]:
        words = words[1:]
    exact = " ".join(words)
    near = " ".join(word[:-1] if len(word) > 3 and word.endswith("s") and not word.endswith("ss") else word
                    for word in words)
    return exact, near, several


def join_repeats(rows: list[Citation]) -> int:
    """Join each citation to an earlier citation of the same document. Returns how many joined."""
    earlier: dict[str, Citation] = {}
    loose: dict[str, Citation] = {}
    joined = 0
    for row in rows:
        if row.repeat_of is not None or not row.include:
            continue
        exact, near, several = _repeat_keys(row.text)
        if not exact:
            continue
        target = None if several else earlier.get(exact)
        check = False
        if target is None and len(near.split()) >= 2:
            target = loose.get(near)
            check = target is not None
        if target is None or row.not_repeat:
            earlier.setdefault(exact, row)
            loose.setdefault(near, row)
            continue
        root = anchor(target)
        if root.file and row.file and root.file != row.file and row.strength == "Strong":
            continue  # Both found different files with confidence: leave them apart.
        row.own_match = (row.file, row.strength, row.candidates)
        if root.file is None and row.file is not None:
            root.file, root.strength, root.candidates = row.file, row.strength, ()
        row.repeat_of, row.repeat_check = root, check or several
        row.file, row.strength, row.candidates = root.file, "Repeat", ()
        joined += 1
    return joined


def unjoin(row: Citation) -> None:
    """Make a repeat its own exhibit again, with the file it matched before it was joined."""
    if row.repeat_of is None:
        return
    file, strength, candidates = row.own_match or (None, "No match", ())
    if file is not None and file == anchor(row).file:
        file, strength = None, "No match"  # Its own match was the same file: let the user choose.
    row.repeat_of, row.repeat_check, row.not_repeat = None, False, True
    row.file, row.strength, row.candidates = file, strength, candidates


def choose_file(rows: list[Citation], row: Citation, file: Path | None) -> None:
    """Set a citation's file as the user chose it. Repeats follow the citation they joined."""
    if row.is_repeat:
        if file == anchor(row).file:
            return
        unjoin(row)
    row.file = file
    row.strength = "Manual" if file else "No match"
    for other in rows:
        if other is not row and other.repeat_of is not None and anchor(other) is row:
            other.file = file


def _offline_entry(info):
    return (getattr(info, "st_reparse_tag", 0) not in (
        stat.IO_REPARSE_TAG_SYMLINK, stat.IO_REPARSE_TAG_MOUNT_POINT
    ) and not getattr(info, "st_file_attributes", 0) & _CLOUD_RECALL_ATTRIBUTES)


def _local(path):
    if not path.is_absolute() or is_network_path(path):
        return False
    # Avoid traversing junctions, mapped shares or cloud placeholders during indexing.
    return all(_offline_entry(part.lstat()) for part in (*reversed(path.parents), path))


def _title(path):
    ext = path.suffix.lower()
    if ext == ".eml":
        with path.open("rb") as stream:
            headers = BytesHeaderParser(policy=policy.default).parsebytes(stream.read(256 * 1024))
            return str(headers.get("Subject", ""))
    if ext in {".msg", ".doc", ".xls", ".ppt"}:
        with olefile.OleFileIO(str(path)) as container:
            if ext == ".msg":
                for code, encoding in (("001F", "utf-16-le"), ("001E", "cp1252")):
                    name = "__substg1.0_0037" + code
                    if container.exists(name):
                        return container.openstream(name).read().decode(encoding, "replace")
            title = container.get_metadata().title
            return title.decode("cp1252", "replace") if isinstance(title, bytes) else title
    if ext in {".docx", ".xlsx", ".pptx", ".docm", ".xlsm", ".pptm",
               ".odt", ".ods", ".odp", ".odg", ".ott", ".ots", ".otp", ".otg"}:
        with ZipFile(path) as archive:
            entry = "meta.xml" if ext.startswith(".o") else "docProps/core.xml"
            if entry in archive.namelist() and archive.getinfo(entry).file_size <= 2_000_000:
                root = XML.fromstring(archive.read(entry))
                return root.findtext(".//{http://purl.org/dc/elements/1.1/}title")
    if ext == ".pdf":
        with pymupdf.open(path) as pdf:
            return (pdf.metadata or {}).get("title")
    return ""


def _words(text):
    words = frozenset(re.findall(r"[^\W_]+", unicodedata.normalize("NFKC", text).casefold()))
    return words - {"of", "the", "with"} or words


def _score(query, candidate):
    hits = len(query & candidate)
    if not hits or (hits == 1 and len(query) > 1 and not any(
            len(word) >= 5 for word in query & candidate)):
        return 0
    return 0.8 * hits / len(query) + 0.2 * hits / len(candidate)


def _suggest(source: ReportSource, labels, index):
    query = _words(source.name)
    candidates = set()
    for word in query:
        candidates.update(index.get(word, ()))
    # Score each file once, even when its name and title both match.
    scores = {file: max(_score(query, words) for words in labels[file]) for file in candidates}
    possible = sorted((file for file in candidates if scores[file] >= 0.4),
                      key=lambda file: (-scores[file], file))
    row = Citation(source.first, None, "No match", references=tuple(source.references))
    if not possible:
        return row
    # A full match is a file whose name or title contains every word of the citation.
    full = [file for file in possible if any(query <= words for words in labels[file])]
    best = scores[possible[0]]
    if len(full) == 1:
        choice = full[0]
    elif not full and (len(possible) == 1 or best - scores[possible[1]] >= 0.1):
        choice = possible[0]
    else:
        # Several full matches, or partial matches too close to call: let the user pick.
        row.strength = "Unclear"
        row.candidates = tuple(full) if full else tuple(
            file for file in possible if best - scores[file] < 0.1)
        return row
    row.file = choice
    score = scores[choice]
    strong = choice in full and score >= 0.8 and (len(query) > 1 or score == 1)
    row.strength = "Strong" if strong else "Weak"
    return row


# Files the app writes into a case folder. They must never be offered as exhibits.
_OWN_OUTPUT = re.compile(r"(?:exhibit list(?: \(\d+\))?\.xlsx|conversion log(?: \(\d+\))?\.txt|"
                         r"annex a - list of exhibits(?: \(\d+\))?\.docx)", re.I)


def _own_output(file: Path, folder: Path) -> bool:
    if file.parent == folder and file.name.casefold() == "converted":
        return True
    return bool(_OWN_OUTPUT.fullmatch(file.name))


def _read_list(report: Path) -> list[ReportSource]:
    try:
        return read_list(report)
    except (BadZipFile, KeyError, XML.ParseError):
        raise ValueError("This Word list could not be read. Open it in Word, save it as a .docx "
                         "and try again.") from None


def scan(report: Path, folder: Path, as_list: bool = False):
    """Match each citation in a Word report, or in a list typed one per line in Notepad or Word,
    to a file in the case folder."""
    if as_list:
        if report.suffix.lower() not in LIST_TYPES or not _local(report) or not report.is_file():
            raise ValueError("Choose a Notepad (.txt) or Word (.docx) list available on this computer.")
    elif report.suffix.lower() != ".docx" or not _local(report) or not report.is_file():
        raise ValueError("Choose a Word .docx report available on this computer.")
    if not _local(folder) or not folder.is_dir():
        raise ValueError("Choose a case folder available on this computer.")
    citations = _read_list(report) if as_list else read_citations(report)
    if not citations:
        raise ValueError("No citations were found in this list." if as_list else
                         "No bold citations in round brackets were found in this report.")
    labels = {}
    index = defaultdict(set)
    skipped = 0
    pending = [folder]
    while pending:
        directory = pending.pop()
        try:
            entries = list(directory.iterdir())
        except OSError:
            if directory == folder:
                raise
            skipped += 1
            continue
        for file in entries:
            if file.name.startswith("~$") or file == report or _own_output(file, folder):
                continue
            try:
                info = file.lstat()
                if not _offline_entry(info):
                    skipped += 1
                    continue
                if stat.S_ISDIR(info.st_mode):
                    pending.append(file)
                    continue
                if not stat.S_ISREG(info.st_mode) or file.samefile(report):
                    continue
            except OSError:
                skipped += 1
                continue
            try:
                title = _title(file) or ""
            except Exception:
                # Damaged, locked or encrypted metadata still permits a filename match.
                title = ""
            labels[file] = (_words(file.stem), _words(title))
            for words in labels[file]:
                for word in words:
                    index[word].add(file)
    rows = [_suggest(source, labels, index) for source in citations]
    join_repeats(rows)
    renumber(rows)
    return rows, sorted(labels, key=lambda p: str(p.relative_to(folder)).casefold()), skipped


@dataclass
class Exhibit:
    """One exhibit number: every included citation that shares it, and its file."""
    number: int
    citations: list[Citation]
    file: Path | None
    problem: str = ""  # Empty when the file can be converted.
    detail: str = ""   # The explanation used in the missing-exhibits list.

    @property
    def text(self) -> str:
        return "; ".join(row.text for row in self.citations)


def exhibit_names(number: int, total: int) -> tuple[str, str]:
    """The header and output file name for an exhibit number in a list of this size."""
    return f"Exhibit {number}", f"Exhibit {number:0{max(2, len(str(total)))}d}.pdf"


def exhibits(rows: list[Citation]) -> list[Exhibit]:
    renumber(rows)
    groups: dict[int, list[Citation]] = {}
    for row in rows:
        if row.include:
            groups.setdefault(row.number, []).append(row)
    result = []
    for number, members in groups.items():
        file = members[0].file
        exhibit = Exhibit(number, members, file)
        if not file:
            unclear = any(row.strength == "Unclear" for row in members)
            exhibit.problem = "Unclear" if unclear else "No file"
            exhibit.detail = members[0].text + (" (unclear match)" if unclear else "")
        elif file.suffix.lower() not in SUPPORTED_EXTENSIONS:
            exhibit.problem, exhibit.detail = "Unsupported", f"{file.name} (unsupported format)"
        else:
            try:
                local = _local(file) and file.is_file()
            except OSError:
                local = False
            if not local:
                exhibit.problem, exhibit.detail = "Unavailable", f"{file.name} (unavailable)"
        result.append(exhibit)
    return result


def batch_plan(rows):
    found = exhibits(rows)
    ready, missing = [], []
    for exhibit in found:
        header, filename = exhibit_names(exhibit.number, len(found))
        if exhibit.problem:
            missing.append(f"{header} — {exhibit.detail}")
        else:
            ready.append((exhibit.file, header, filename))
    return ready, missing


def _group(row: Citation):
    return group_key(row)


def reorder(rows: list[Citation], order: list[list[Citation]]) -> list[Citation]:
    """Rearrange the report rows so the exhibits in order get numbers in that sequence.

    order lists exhibits by their citations, as the batch shows them. Exhibits missing
    from order keep their places, so their numbers stay reserved. Only the citation that
    first mentions each file moves; later mentions stay where they are in the report unless
    they would then come first, and unticked rows stay after the row they followed.
    """
    renumber(rows)
    prefix, units = [], []
    for row in rows:
        if row.include:
            units.append([row])
        elif units:
            units[-1].append(row)
        else:
            prefix.append(row)
    firsts, seen = [], set()
    for index, unit in enumerate(units):
        if _group(unit[0]) not in seen:
            seen.add(_group(unit[0]))
            firsts.append(index)
    by_group = {_group(units[index][0]): index for index in firsts}
    wanted = []
    for members in order:
        index = by_group.get(_group(members[0])) if members else None
        if index is not None and index not in wanted:
            wanted.append(index)
    moved = iter(wanted)
    chosen = set(wanted)
    slots = [next(moved) if index in chosen else index for index in firsts]
    placed = dict(zip(firsts, slots))
    sequence = [units[placed.get(index, index)] if index in placed else units[index]
                for index in range(len(units))]
    # A later mention must not come before its file's first mention, or the numbers shift.
    result, started, waiting = list(prefix), set(), {}
    designated = {_group(units[index][0]): units[index][0] for index in firsts}
    for unit in sequence:
        group = _group(unit[0])
        if unit[0] is designated[group]:
            started.add(group)
            result.extend(unit)
            for later in waiting.pop(group, ()):
                result.extend(later)
        elif group in started:
            result.extend(unit)
        else:
            waiting.setdefault(group, []).append(unit)
    for later in waiting.values():
        for unit in later:
            result.extend(unit)
    renumber(result)
    return result


def save_list(rows, folder, descriptions=None):
    if not _local(folder):
        raise ValueError("Choose a case folder stored on this computer.")
    renumber(rows)
    stream = BytesIO()
    with xlsxwriter.Workbook(stream, {"in_memory": True}) as book:
        sheet = book.add_worksheet("Exhibits")
        heading = book.add_format({"bold": True, "font_color": "white", "bg_color": "#244464"})
        for col, (label, width) in enumerate(zip(
            ("Exhibit number", "Citation", "Original file name", "File location",
             "References", "Times cited", "Match", "Description"), (18, 50, 40, 65, 48, 15, 24, 60)
        )):
            sheet.set_column(col, col, width)
            sheet.write_string(0, col, label, heading)
        sheet.freeze_panes(1, 0)
        wrap = book.add_format({"text_wrap": True})
        for i, row in enumerate((r for r in rows if r.include), 1):
            sheet.write_number(i, 0, row.number)
            sheet.write_string(i, 1, row.text)
            if row.file:
                sheet.write_string(i, 2, row.file.name)
                sheet.write_string(i, 3, str(row.file))
            sheet.write_string(i, 4, ", ".join(row.references), wrap)
            sheet.write_number(i, 5, len(row.references))
            sheet.write_string(i, 6, row.match_status)
            if descriptions and row.number in descriptions:
                sheet.write_string(i, 7, descriptions[row.number], wrap)
    while True:
        output = available_path(folder / "Exhibit list.xlsx")
        try:
            with output.open("xb") as handle:
                handle.write(stream.getvalue())
            return output
        except FileExistsError:
            continue

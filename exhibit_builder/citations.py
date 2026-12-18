"""Read visible Word text and its emphasis without opening Word."""
from dataclasses import dataclass, field
from pathlib import Path
import re
import unicodedata
from zipfile import ZipFile

from defusedxml import ElementTree as XML


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"
LOCATOR = re.compile(
    r"(?:\s*[,،:]\s*|\s+)(?P<reference>(?:pages?|pp?|paras?|paragraphs?)\.?\s*"
    r"\d+(?:\s*[-–—]\s*\d+)?(?:\s*,\s*\d+(?:\s*[-–—]\s*\d+)?)*)\.?\s*$", re.I
)


def _value(node, path):
    child = node.find(path)
    return child.get(W + "val") if child is not None else None


def _bold(properties):
    if properties is not None:
        for tag in ("b", "bCs"):
            flag = properties.find(W + tag)
            if flag is not None:
                return flag.get(W + "val", "1").lower() not in ("false", "0", "off")
    return None


class _Styles:
    def __init__(self, archive):
        self.styles = {}
        self.default = None
        self.base = False
        if "word/styles.xml" in archive.namelist():
            styles = XML.fromstring(archive.read("word/styles.xml"))
            self.base = bool(_bold(styles.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr")))
            for style in styles.findall(W + "style"):
                key = style.get(W + "styleId")
                self.styles[key] = (_value(style, W + "basedOn"), _bold(style.find(W + "rPr")))
                if style.get(W + "type") == "paragraph" and style.get(W + "default") == "1":
                    self.default = key

    def resolve(self, key, fallback):
        seen = set()
        while key in self.styles and key not in seen:
            seen.add(key)
            key, flag = self.styles[key]
            if flag is not None:
                return flag
        return fallback


def _visible(node, target):
    for child in node:
        if child.tag in (W + "del", W + "moveFrom"):
            continue
        if child.tag == target:
            yield child
        else:
            yield from _visible(child, target)


def _paragraph(paragraph, styles):
    base = styles.resolve(_value(paragraph, f"{W}pPr/{W}pStyle") or styles.default, styles.base)
    chunks, flags, refs = [], [], []
    for run in _visible(paragraph, W + "r"):
        bold = _bold(run.find(W + "rPr"))
        if bold is None:
            bold = styles.resolve(_value(run, f"{W}rPr/{W}rStyle"), base)
        for child in run:
            if child.tag == W + "footnoteReference":
                refs.append((len(flags), child.get(W + "id")))
            elif child.tag in (W + "t", W + "tab", W + "br", W + "cr"):
                text = (child.text or "") if child.tag == W + "t" else " "
                chunks.append(text)
                flags.extend([bold] * len(text))
    text = "".join(chunks)
    events = []
    # Balance inner parentheses, e.g. (Interview (revised), p. 5).
    depth = 0
    for pos, char in enumerate(text):
        if char == "(":
            if depth == 0:
                start = pos
            depth += 1
        elif char == ")" and depth:
            depth -= 1
            if not depth and any(flags[start:pos + 1]):
                events.append((start, text[start + 1:pos]))
    return events, refs


@dataclass
class ReportSource:
    first: str
    name: str
    references: list[str] = field(default_factory=list)


def _add(unique: dict, text: str) -> None:
    """Add each citation in one bracket's text, split at semicolons, to the sources found so far."""
    for item in re.split("[;؛]", text):
        original = " ".join(item.split())
        if not original:
            continue
        locator = LOCATOR.search(original)
        source = original[:locator.start()].strip() if locator else original
        reference = locator.group("reference") if locator else "Unspecified"
        key = unicodedata.normalize("NFKC", source).casefold()
        if key not in unique:
            unique[key] = ReportSource(f"({original})", source)
        unique[key].references.append(reference)


def read_citations(report: Path) -> list[ReportSource]:
    """Group by wording and retain one reference per occurrence, in reading order."""
    with ZipFile(report) as archive:
        styles = _Styles(archive)
        doc = XML.fromstring(archive.read("word/document.xml"))
        notes = {}
        if "word/footnotes.xml" in archive.namelist():
            notes = {n.get(W + "id"): n for n in XML.fromstring(archive.read("word/footnotes.xml"))}

    unique = {}
    for paragraph in _visible(doc, W + "p"):
        body, refs = _paragraph(paragraph, styles)
        events = []
        for offset, key in refs:
            if key in notes:
                for part in _visible(notes[key], W + "p"):
                    events.extend((offset, text) for _, text in _paragraph(part, styles)[0])
        # A reference immediately before "(" has the same text offset as the citation.
        events.extend(body)
        for _, text in sorted(events, key=lambda event: event[0]):
            _add(unique, text)
    return list(unique.values())


LIST_TYPES = (".txt", ".docx")
# Numbers or bullets typed at the start of a line: "1.", "2)", "(3)", "a)", "(iv)", "-", "•".
# Letters need a bracket, so an initial such as "J. Smith" is kept.
_MARKER = re.compile(r"^(?:[-–—•▪◦·*]|\(?\d{1,4}[.)]|\(?(?:[a-z]|[ivxlc]{1,6})\))\s+", re.I)


def _text(data: bytes) -> str:
    """Decode a Notepad file saved as UTF-8, UTF-16 or ANSI."""
    if data.startswith((b"\xff\xfe", b"\xfe\xff")):
        return data.decode("utf-16", "replace")
    try:
        return data.decode("utf-8-sig")
    except UnicodeDecodeError:
        return data.decode("cp1252", "replace")


def _word_lines(path: Path) -> list[str]:
    """The visible lines of a Word document: each paragraph, split at manual line breaks."""
    with ZipFile(path) as archive:
        doc = XML.fromstring(archive.read("word/document.xml"))
    lines = []
    for paragraph in _visible(doc, W + "p"):
        chunks = []
        for run in _visible(paragraph, W + "r"):
            for child in run:
                if child.tag == W + "t":
                    chunks.append(child.text or "")
                elif child.tag == W + "tab":
                    chunks.append(" ")
                elif child.tag in (W + "br", W + "cr"):
                    chunks.append("\n")
        lines.extend("".join(chunks).split("\n"))
    return lines


def _unwrap(line: str) -> str:
    """Remove brackets around the whole line, as in "(Interview, p. 5).", but not inner ones."""
    bracketed = line.rstrip(".;,").rstrip()
    if not (bracketed.startswith("(") and bracketed.endswith(")")):
        return line
    line, depth = bracketed, 0
    for pos, char in enumerate(line):
        depth += {"(": 1, ")": -1}.get(char, 0)
        if depth == 0:
            return line[1:-1] if pos == len(line) - 1 else line
    return line


def read_list(path: Path) -> list[ReportSource]:
    """Citations typed one per line in a Notepad (.txt) or Word (.docx) list, in list order."""
    if path.suffix.lower() == ".docx":
        lines = _word_lines(path)
    else:
        lines = _text(path.read_bytes()).splitlines()
    unique = {}
    for line in lines:
        line = _MARKER.sub("", " ".join(line.split()), count=1)
        if line:
            _add(unique, _unwrap(line))
    return list(unique.values())

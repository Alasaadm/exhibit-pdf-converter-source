"""Prepare offline HTML from a native RTF email body."""

from dataclasses import dataclass, field
from pathlib import Path
import re
from tempfile import TemporaryDirectory
from urllib.parse import unquote, urlsplit

from bs4 import BeautifulSoup, UnicodeDammit

from .office import export_office


RTF_TOKEN = re.compile(rb"\\([a-zA-Z]+)(-?[0-9]+)? ?|\\[^a-zA-Z]|[{}]", re.DOTALL)
DESTINATION = re.compile(rb"\{\s*(?:\\\*\s*)?\\([A-Za-z]+) ?")
EXTERNAL_FIELD = re.compile(rb'HYPERLINK\s+(?:"([^"\\{}\r\n]+)"|([^"\\{}\s]+))', re.IGNORECASE)
BOOKMARK_FIELD = re.compile(rb'HYPERLINK\s+\\\\l\s+"[A-Za-z0-9_-]+"', re.IGNORECASE)
DISABLED_DESTINATIONS = {
    b"objdata", b"object", b"objclass", b"objname", b"filetbl", b"datastore",
    b"datafield", b"mailmerge", b"htmltag", b"mhtmltag",
}


@dataclass
class _Group:
    start: int
    header_end: int
    destination: bytes
    end: int = 0
    children: list["_Group"] = field(default_factory=list)


def _rtf_tree(data: bytes) -> _Group:
    """Track RTF groups without interpreting braces inside escapes or binary payloads."""
    groups: list[_Group] = []
    cursor = 0
    while (token := RTF_TOKEN.search(data, cursor)) is not None:
        cursor = token.end()
        value = token.group()
        if value == b"{":
            header = DESTINATION.match(data, token.start())
            groups.append(_Group(
                token.start(), header.end() if header else cursor,
                header[1].lower() if header else b"",
            ))
        elif value == b"}":
            if not groups:
                break
            group = groups.pop()
            group.end = cursor
            if not groups:
                if group.destination == b"rtf":
                    return group
                break
            groups[-1].children.append(group)
        elif token[1] == b"bin":
            length = int(token[2] or b"0")
            if length < 0 or cursor + length > len(data):
                break
            cursor += length
    raise ValueError("The rich-text message body is damaged.")


def _safe_hyperlink(data: bytes, instruction: _Group) -> bool:
    value = data[instruction.header_end:instruction.end - 1].strip()
    if BOOKMARK_FIELD.fullmatch(value):
        return True
    link = EXTERNAL_FIELD.fullmatch(value)
    if not link:
        return False
    try:
        target = (link[1] or link[2]).decode("ascii")
        scheme = urlsplit(target).scheme.lower()
    except (UnicodeError, ValueError):
        return False
    return all(ord(character) >= 32 for character in target) and scheme in {
        "http", "https", "mailto", "ftp", "tel", "sms",
    }


def _local_rtf(data: bytes) -> tuple[bytes, int]:
    root = _rtf_tree(data)
    skipped = 0

    def export(group: _Group, allow_instruction: bool = False) -> bytes:
        nonlocal skipped
        destination = group.destination
        if destination in DISABLED_DESTINATIONS:
            skipped += 1
            return b""
        if destination == b"fldinst":
            if allow_instruction and _safe_hyperlink(data, group):
                return data[group.start:group.end]
            skipped += 1
            return b""
        if destination == b"field":
            instructions = [child for child in group.children if child.destination == b"fldinst"]
            if len(instructions) != 1 or not _safe_hyperlink(data, instructions[0]):
                skipped += 1
                cached = next((child for child in group.children if child.destination == b"fldrslt"), None)
                if cached is None:
                    return b""
                # Write the cached field result as an ordinary group of visible text.
                return b"{" + contents(cached, cached.header_end)
        return contents(group, group.start, allow_instruction=destination == b"field")

    def contents(group: _Group, cursor: int, allow_instruction: bool = False) -> bytes:
        pieces = []
        for child in group.children:
            pieces.extend((data[cursor:child.start], export(child, allow_instruction)))
            cursor = child.end
        pieces.append(data[cursor:group.end])
        return b"".join(pieces)

    return export(root), skipped


def convert_rtf_body(data: bytes, workspace: Path, warnings: list[str]) -> tuple[str, dict[str, bytes]]:
    source_bytes, skipped = _local_rtf(data)
    if skipped:
        warnings.append(f"Skipped {skipped} active or unsupported item(s) from the rich-text message body.")
    with TemporaryDirectory(prefix="email-rtf-", dir=workspace) as directory:
        scratch = Path(directory).resolve()
        source = scratch / "body.rtf"
        source.write_bytes(source_bytes)
        output = export_office(source, scratch, warnings, export_html=True)
        html = UnicodeDammit(output.read_bytes(), is_html=True).unicode_markup
        if html is None:
            raise ValueError("LibreOffice's HTML output could not be read.")
        soup = BeautifulSoup(html, "html.parser")
        images = {}
        for image in soup.find_all("img", src=True):
            source_name = image["src"]
            # Only sibling image files written by this export can be read. Reject
            # paths, network shares, device names, streams and arbitrary file URLs.
            filename = unquote(source_name)
            if re.fullmatch(r"rendered[\w-]*\.[a-zA-Z0-9]{2,5}", filename, flags=re.ASCII):
                path = scratch / filename
                if path.is_file():
                    images[source_name] = path.read_bytes()
        return html, images

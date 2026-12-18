"""Write the annex that lists every exhibit with its description, as a Word document."""

from __future__ import annotations

from io import BytesIO
from pathlib import Path
import re
from xml.sax.saxutils import escape
from zipfile import ZIP_DEFLATED, BadZipFile, ZipFile

from defusedxml import ElementTree as XML

from .naming import available_path


ANNEX_NAME = "Annex A - List of exhibits.docx"
HEADING = "ANNEX A: LIST OF EXHIBITS"
# Notes beside an entry whose exhibit has no PDF, so the annex never suggests every exhibit is attached.
NOT_AVAILABLE = "File not available"
NOT_CONVERTED = "File not converted"
W_NS = "http://schemas.openxmlformats.org/wordprocessingml/2006/main"
W = "{%s}" % W_NS
THEME = "{http://schemas.openxmlformats.org/drawingml/2006/main}"
RTL = re.compile("[֐-ࣿיִ-﷿ﹰ-ﻼ]")

_TYPES = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>
<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>
</Types>"""
_ROOT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/>
</Relationships>"""
_DOCUMENT_RELS = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>
<Relationship Id="rId2" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/numbering" Target="numbering.xml"/>
</Relationships>"""
_NUMBERING = """<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:numbering xmlns:w="{namespace}">
<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="singleLevel"/>
<w:lvl w:ilvl="0"><w:start w:val="{first}"/><w:numFmt w:val="decimal"/><w:lvlText w:val="%1."/><w:lvlJc w:val="left"/>
<w:suff w:val="tab"/><w:pPr><w:tabs><w:tab w:val="num" w:pos="720"/></w:tabs><w:ind w:left="720" w:hanging="720"/></w:pPr></w:lvl>
</w:abstractNum>
<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>
</w:numbering>"""


def exhibit_note(problem: str) -> str:
    """The annex note for a report exhibit that has no PDF, or "" when its file can be converted."""
    if not problem:
        return ""
    return NOT_CONVERTED if problem == "Unsupported" else NOT_AVAILABLE


def report_font(report: Path | None) -> tuple[str, int]:
    """The report's normal font and size in half-points, or Calibri 11 (also for a Notepad list)."""
    font, size = "Calibri", 22
    if report is None:
        return font, size
    try:
        with ZipFile(report) as archive:
            names = archive.namelist()
            styles = XML.fromstring(archive.read("word/styles.xml")) if "word/styles.xml" in names else None
            theme = XML.fromstring(archive.read("word/theme/theme1.xml")) if "word/theme/theme1.xml" in names else None
    except (OSError, ValueError, KeyError, BadZipFile, XML.ParseError):
        return font, size
    if styles is None:
        return font, size
    sources = [styles.find(f"{W}docDefaults/{W}rPrDefault/{W}rPr")]
    for style in styles.iter(f"{W}style"):
        if style.get(f"{W}type") == "paragraph" and style.get(f"{W}default") == "1":
            sources.append(style.find(f"{W}rPr"))
    for properties in sources:
        if properties is None:
            continue
        fonts = properties.find(f"{W}rFonts")
        if fonts is not None:
            if fonts.get(f"{W}ascii"):
                font = fonts.get(f"{W}ascii")
            elif fonts.get(f"{W}asciiTheme") and theme is not None:
                kind = "major" if fonts.get(f"{W}asciiTheme").startswith("major") else "minor"
                latin = theme.find(f".//{THEME}{kind}Font/{THEME}latin")
                if latin is not None and latin.get("typeface"):
                    font = latin.get("typeface")
        found = properties.find(f"{W}sz")
        if found is not None and (found.get(f"{W}val") or "").isdigit():
            size = int(found.get(f"{W}val"))
    return font, size


def _styles(font: str, size: int) -> str:
    font = escape(font, {'"': "&quot;"})
    return f"""<?xml version="1.0" encoding="UTF-8" standalone="yes"?>
<w:styles xmlns:w="{W_NS}">
<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="{font}" w:hAnsi="{font}" w:eastAsia="{font}" w:cs="{font}"/>
<w:sz w:val="{size}"/><w:szCs w:val="{size}"/><w:lang w:val="en-GB"/></w:rPr></w:rPrDefault>
<w:pPrDefault><w:pPr><w:spacing w:after="120" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>
<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>
<w:style w:type="paragraph" w:styleId="ListParagraph"><w:name w:val="List Paragraph"/><w:basedOn w:val="Normal"/><w:qFormat/></w:style>
</w:styles>"""


def _run(text: str, bold: bool = False, italic: bool = False) -> str:
    text = re.sub(r"[\x00-\x08\x0b\x0c\x0e-\x1f]", "", text)
    properties = "<w:b/><w:bCs/>" if bold else ""
    if italic:
        properties += "<w:i/><w:iCs/>"
    if RTL.search(text):
        properties += "<w:rtl/>"
    if properties:
        properties = f"<w:rPr>{properties}</w:rPr>"
    return f'<w:r>{properties}<w:t xml:space="preserve">{escape(text)}</w:t></w:r>'


def _document(entries: list[tuple]) -> str:
    body = [f'<w:p><w:pPr><w:spacing w:after="240"/></w:pPr>{_run(HEADING, bold=True)}</w:p>']
    for _, description, note in entries:
        text = _run(description) + (_run(f" [{note}]", italic=True) if note else "")
        body.append(
            '<w:p><w:pPr><w:pStyle w:val="ListParagraph"/><w:numPr><w:ilvl w:val="0"/><w:numId w:val="1"/>'
            f"</w:numPr></w:pPr>{text}</w:p>"
        )
    body.append('<w:sectPr><w:pgSz w:w="11906" w:h="16838"/><w:pgMar w:top="1440" w:right="1440" '
                'w:bottom="1440" w:left="1440" w:header="708" w:footer="708" w:gutter="0"/></w:sectPr>')
    return (f'<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
            f'<w:document xmlns:w="{W_NS}"><w:body>{"".join(body)}</w:body></w:document>')


def write_annex(entries: list[tuple], folder: Path, report: Path | None = None) -> Path:
    """Save the annex in folder without overwriting anything.

    Each entry is (number, description) or (number, description, note). A note such as
    NOT_AVAILABLE is shown after the description. Numbers run on with no gaps, usually from 1;
    a batch numbered from, say, Annex 010 starts at 10.
    """
    entries = sorted((number, text, *rest[:1], "")[:3] for number, text, *rest in entries)
    numbers = [number for number, _, _ in entries]
    first = numbers[0] if numbers else 1
    if not entries or first < 1 or numbers != list(range(first, first + len(entries))):
        raise ValueError("The exhibit numbers must run on with no gaps or repeats.")
    font, size = report_font(report)
    stream = BytesIO()
    with ZipFile(stream, "w", compression=ZIP_DEFLATED) as archive:
        for name, text in (
            ("[Content_Types].xml", _TYPES), ("_rels/.rels", _ROOT_RELS),
            ("word/_rels/document.xml.rels", _DOCUMENT_RELS), ("word/document.xml", _document(entries)),
            ("word/styles.xml", _styles(font, size)),
            ("word/numbering.xml", _NUMBERING.format(namespace=W_NS, first=first)),
        ):
            archive.writestr(name, text.encode("utf-8"))
    folder.mkdir(parents=True, exist_ok=True)
    while True:
        output = available_path(folder / ANNEX_NAME)
        try:
            with output.open("xb") as handle:
                handle.write(stream.getvalue())
            return output
        except FileExistsError:
            continue

"""Build synthetic input files without using Outlook or Microsoft Office."""

from __future__ import annotations

import argparse
from dataclasses import dataclass
from email.message import EmailMessage
from email.policy import SMTP
from io import BytesIO
from pathlib import Path
from struct import pack
import sys
from zipfile import ZIP_DEFLATED, ZipFile

from compressed_rtf import compress
from extract_msg import OleWriter
from openpyxl import Workbook
from openpyxl.utils import get_column_letter
from PIL import Image, ImageDraw
from pptx import Presentation
from pptx.util import Inches, Pt
import pymupdf as fitz


HEADING = "Exhibit 1 – Email from 15 October 2026"
ARABIC_HEADING = "المرفق الأول"
ARABIC_BODY = "هذا نص عربي للتحقق من اتجاه الكتابة"
SUBJECT = "October exhibit review"
DATE = "Thu, 15 Oct 2026 09:30:00 +0300"
SENDER = "Alice Example <alice@example.invalid>"
RECIPIENT = "Bob Example <bob@example.invalid>"
CC = "Case Archive <archive@example.invalid>"
EMAIL_URL = "https://example.invalid/email-reference"
EMAIL_LABEL = "Open case portal"
PLAIN_URL = "https://example.invalid/plain-email-reference"
RTF_URL = "https://example.invalid/rtf-email-reference"
RTF_LABEL = "Open the rich text reference"
WORD_URL = "https://example.invalid/word-reference"
WORD_LABEL = "Open the Word reference"
EXCEL_URL = "https://example.invalid/excel-reference"
EXCEL_LABEL = "Open the invoice reference"
PPT_URL = "https://example.invalid/slides-reference"
PPT_LABEL = "Open the slide reference"
PDF_URL = "https://example.invalid/landscape-reference"
PDF_LABEL = "Open the landscape reference"
PDF_JUMP_LABEL = "Jump to the second landscape page"
PDF_RETURN_LABEL = "Return to the first landscape page"
PDF_TARGET_LABEL = "Landscape destination page"
ROTATED_LABEL = "Open the rotated page reference"
WORD_SECOND_PAGE = "Word exhibit second page"
PPT_SECOND_SLIDE = "PowerPoint exhibit second slide"
WIDE_LEFT = "Wide left edge"
WIDE_RIGHT = "Wide right edge"
SECOND_SHEET = "Second sheet evidence"
HIDDEN_SHEET = "Hidden sheet evidence"
HIDDEN_ROW = "HiddenRowOnly"
HIDDEN_COLUMN = "HiddenColumnOnly"
IMAGE_ID = "badge@example.invalid"
IMAGE_SIZE = (96, 40)
REMOTE_URL = "http://127.0.0.1:9/tracking-fixture.png"


@dataclass(frozen=True)
class Attachment:
    name: str
    data: bytes
    mime_type: str


@dataclass(frozen=True)
class Samples:
    eml: Path
    msg: Path
    nested: Path
    rtf_msg: Path
    docx: Path
    xlsx: Path
    pptx: Path
    pdf: Path
    rotated: Path
    attachments: tuple[Attachment, ...]
    nested_original: Attachment


def _badge() -> bytes:
    image = Image.new("RGB", IMAGE_SIZE, color="#4f64cb")
    draw = ImageDraw.Draw(image)
    draw.rectangle((7, 7, 30, 32), fill="#f0b74f")
    draw.line((40, 20, 85, 20), fill="#ffffff", width=4)
    stream = BytesIO()
    image.save(stream, "PNG")
    return stream.getvalue()


def _html_body(remote_url: str) -> str:
    return f"""<!doctype html><html><head><meta charset="utf-8">
    <link rel="stylesheet" href="{remote_url}?style">
    <style>@import url("{remote_url}?import");</style></head><body>
    <p>Please review the enclosed documents.</p>
    <p dir="rtl" lang="ar">{ARABIC_BODY}</p>
    <table border="1"><tr><th>Record</th><th>Status</th></tr>
    <tr><td>Exhibit A</td><td>For review</td></tr></table>
    <p><a href="{EMAIL_URL}">{EMAIL_LABEL}</a></p>
    <p><img src="cid:{IMAGE_ID}" alt="Inline exhibit badge" width="96" height="40"></p>
    <p><img src="{remote_url}" alt="Remote tracker" width="96" height="40"></p>
    <p style="background-image: url('{remote_url}?background')">End of email.</p>
    </body></html>"""


def _eml(path: Path, attachments: tuple[Attachment, ...], badge: bytes, html: str) -> None:
    message = EmailMessage(policy=SMTP)
    for field, value in (("From", SENDER), ("To", RECIPIENT), ("Cc", CC), ("Date", DATE),
                         ("Subject", SUBJECT), ("Message-ID", "<exhibit@example.invalid>")):
        message[field] = value
    message.set_content("Please review the enclosed documents.")
    message.add_alternative(html, subtype="html")
    html_part = message.get_body(preferencelist=("html",))
    html_part.add_related(badge, maintype="image", subtype="png", cid=f"<{IMAGE_ID}>",
                          filename="badge.png", disposition="inline")
    for attachment in attachments:
        main, subtype = attachment.mime_type.split("/", 1)
        message.add_attachment(attachment.data, maintype=main, subtype=subtype,
                               filename=attachment.name)
    path.write_bytes(message.as_bytes())


def _nested_eml(path: Path) -> Attachment:
    original = (
        b"From: nested@example.invalid\r\n"
        b"To: archive@example.invalid\r\n"
        b"Subject:   Original nested mail\r\n"
        b"X-Synthetic-Folding: first\r\n\tsecond\r\n"
        b"\r\nNested original body  \r\n"
    )
    outer = (
        b"From: Alice Example <alice@example.invalid>\r\n"
        b"To: Bob Example <bob@example.invalid>\r\n"
        b"Subject: Forwarded original\r\n"
        b"MIME-Version: 1.0\r\n"
        b'Content-Type: multipart/mixed; boundary="synthetic-outer"\r\n'
        b"\r\n--synthetic-outer\r\n"
        b"Content-Type: text/plain; charset=utf-8\r\n"
        b"\r\n"
        + f"Plain text body. Reference: {PLAIN_URL}\r\n".encode("ascii")
        + b"--synthetic-outer\r\n"
        b"Content-Type: message/rfc822\r\n"
        b'Content-Disposition: attachment; filename="Original.eml"\r\n'
        b"\r\n"
        + original
        + b"\r\n--synthetic-outer--\r\n"
    )
    path.write_bytes(outer)
    return Attachment("Original.eml", original, "message/rfc822")


def _properties(writer: OleWriter, storage: list[str], header: bytes,
                properties: dict[int, str | bytes | int]) -> None:
    """Write the MS-OXMSG property stream and its variable-length values."""
    entries = bytearray(header)
    for tag, value in sorted(properties.items()):
        property_type = tag & 0xFFFF
        if isinstance(value, str):
            value = value.encode("utf-16le")
        if isinstance(value, bytes):
            writer.addEntry([*storage, f"__substg1.0_{tag:08X}"], value)
            declared_size = len(value) + (2 if property_type == 0x001F else 0)
            field = pack("<II", declared_size, 0)
        elif property_type == 0x0040:
            field = pack("<Q", value)
        else:
            field = pack("<II", value, 0)
        entries.extend(pack("<II", tag, 6))
        entries.extend(field)
    writer.addEntry([*storage, "__properties_version1.0"], bytes(entries))


def _msg(path: Path, attachments: tuple[Attachment, ...], badge: bytes | None,
         html: str | None = None, rtf: bytes | None = None) -> None:
    """Write an Outlook MSG compound file with IPM.Note, recipients and by-value attachments."""
    writer = OleWriter()
    writer.addEntry("__nameid_version1.0", storage=True)
    for stream in ("00020102", "00030102", "00040102"):
        writer.addEntry(["__nameid_version1.0", f"__substg1.0_{stream}"], b"")
    headers = (
        f"From: {SENDER}\r\nTo: {RECIPIENT}\r\nCc: {CC}\r\nDate: {DATE}\r\n"
        f"Subject: {SUBJECT}\r\nMessage-ID: <exhibit@example.invalid>\r\n"
    )
    filetime = 134_365_194_000_000_000  # 2026-10-15 06:30 UTC
    parts = (*attachments, Attachment("badge.png", badge, "image/png")) if badge else attachments
    properties = {
        0x001A001F: "IPM.Note",
        0x0037001F: SUBJECT,
        0x00390040: filetime,
        0x0E060040: filetime,
        0x007D001F: headers,
        0x0C1A001F: "Alice Example",
        0x0C1E001F: "SMTP",
        0x0C1F001F: "alice@example.invalid",
        0x0E03001F: "Case Archive",
        0x0E04001F: "Bob Example",
        0x0E070003: 0x11 if parts else 1,  # Read and has attachments
        0x3FDE0003: 65001,  # Internet code page
        0x3FFD0003: 65001,  # Message code page
        0x340D0003: 0x00040000,  # Unicode strings
    }
    if html:
        properties[0x1000001F] = "Please review the enclosed documents."
        properties[0x10130102] = html.encode("utf-8")
    if rtf:
        properties[0x10090102] = compress(rtf)
        properties[0x0E1F000B] = 1  # RTF body is synchronized
    _properties(writer, [], pack("<Q4IQ", 0, 2, len(parts), 2, len(parts), 0), properties)
    for index, (display, address) in enumerate(
        (("Bob Example", "bob@example.invalid"), ("Case Archive", "archive@example.invalid"))
    ):
        _properties(writer, [f"__recip_version1.0_#{index:08X}"], bytes(8), {
            0x0C150003: index + 1,  # To, then Cc
            0x30000003: index,
            0x3001001F: display,
            0x3002001F: "SMTP",
            0x3003001F: address,
            0x39FE001F: address,
        })
    for index, part in enumerate(parts):
        values = {
            0x0E200003: len(part.data),
            0x0E210003: index,
            0x3001001F: part.name,
            0x37010102: part.data,
            0x3703001F: Path(part.name).suffix,
            0x3704001F: part.name,
            0x37050003: 1,  # ATTACH_BY_VALUE
            0x3707001F: part.name,
            0x370B0003: 0xFFFFFFFF,
            0x370E001F: part.mime_type,
        }
        if part.name == "badge.png":
            values.update({0x3712001F: IMAGE_ID, 0x37140003: 4, 0x7FFE000B: 1})
        _properties(writer, [f"__attach_version1.0_#{index:08X}"], bytes(8), values)
    writer.write(str(path))


_DOCX_TYPES = """<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">
<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>
<Default Extension="xml" ContentType="application/xml"/>
<Override PartName="/word/document.xml"
 ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>
</Types>"""
_DOCX_ROOT_RELS = """<Relationships
 xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1"
 Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument"
 Target="word/document.xml"/>
</Relationships>"""
_DOCX_BODY = f"""<w:document
 xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"
 xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">
<w:body><w:p><w:hyperlink r:id="rId1"><w:r>
<w:rPr><w:color w:val="2255A4"/><w:u w:val="single"/></w:rPr>
<w:t>{WORD_LABEL}</w:t></w:r></w:hyperlink></w:p>
<w:p><w:r><w:t>Synthetic Word exhibit</w:t><w:br w:type="page"/></w:r></w:p>
<w:p><w:r><w:t>{WORD_SECOND_PAGE}</w:t></w:r></w:p>
<w:sectPr><w:pgSz w:w="12240" w:h="15840"/>
<w:pgMar w:top="110" w:right="720" w:bottom="720" w:left="720" w:header="0" w:footer="0"/>
</w:sectPr></w:body>
</w:document>"""
_DOCX_LINK = f"""<Relationships
 xmlns="http://schemas.openxmlformats.org/package/2006/relationships">
<Relationship Id="rId1"
 Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/hyperlink"
 Target="{WORD_URL}" TargetMode="External"/>
</Relationships>"""


def _docx(path: Path) -> None:
    with ZipFile(path, "w", compression=ZIP_DEFLATED) as output:
        for name, xml in (("[Content_Types].xml", _DOCX_TYPES), ("_rels/.rels", _DOCX_ROOT_RELS),
                          ("word/document.xml", _DOCX_BODY), ("word/_rels/document.xml.rels", _DOCX_LINK)):
            output.writestr(name, xml)


def _xlsx(path: Path) -> None:
    workbook = Workbook()
    sheet = workbook.active
    sheet.title = "Wide evidence"
    for column in range(1, 25):
        sheet.column_dimensions[get_column_letter(column)].width = 16
        sheet.cell(2, column, f"Column {column:02d}")
        for row in range(3, 46):
            sheet.cell(row, column, f"{row:02d}-{column:02d}")
    sheet["A1"] = WIDE_LEFT
    sheet["X1"] = WIDE_RIGHT
    sheet["A3"] = EXCEL_LABEL
    sheet["A3"].hyperlink = EXCEL_URL
    sheet["A3"].style = "Hyperlink"
    sheet.column_dimensions["A"].width = 34
    sheet["D1"] = HIDDEN_COLUMN
    sheet.column_dimensions["D"].hidden = True
    sheet["A4"] = HIDDEN_ROW
    sheet.row_dimensions[4].hidden = True
    # The workbook itself starts with portrait, zoom 100, and no fit settings.
    sheet.page_setup.orientation = sheet.ORIENTATION_PORTRAIT
    sheet.page_setup.paperSize = sheet.PAPERSIZE_A4
    sheet.page_setup.scale = 100
    second = workbook.create_sheet("Second sheet")
    second.column_dimensions["A"].width = 32
    second["A1"] = SECOND_SHEET
    hidden = workbook.create_sheet("Hidden sheet")
    hidden.column_dimensions["A"].width = 32
    hidden["A1"] = HIDDEN_SHEET
    hidden.sheet_state = "hidden"
    workbook.save(path)
    workbook.close()


def _pptx(path: Path) -> None:
    presentation = Presentation()
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    box = slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(2))
    box.text_frame.paragraphs[0].text = "Synthetic PowerPoint exhibit"
    run = box.text_frame.add_paragraph().add_run()
    run.text = PPT_LABEL
    run.font.size = Pt(20)
    run.hyperlink.address = PPT_URL
    slide = presentation.slides.add_slide(presentation.slide_layouts[6])
    slide.shapes.add_textbox(Inches(1), Inches(1), Inches(6), Inches(2)).text = PPT_SECOND_SLIDE
    presentation.save(path)


def _pdf(path: Path) -> None:
    with fitz.open() as document:
        document.new_page(width=792, height=612)
        document.new_page(width=792, height=612)
        first, second = document[0], document[1]
        first.insert_image(fitz.Rect(666, 1, 762, 41), stream=_badge())
        first.insert_text((22, 19), PDF_LABEL, fontsize=12, color=(0.1, 0.25, 0.55))
        first.insert_text((22, 43), PDF_JUMP_LABEL, fontsize=12, color=(0.1, 0.25, 0.55))
        second.insert_text((22, 19), PDF_TARGET_LABEL, fontsize=12)
        second.insert_text((22, 43), PDF_RETURN_LABEL, fontsize=12, color=(0.1, 0.25, 0.55))
        first.insert_link({"kind": fitz.LINK_URI, "from": first.search_for(PDF_LABEL)[0], "uri": PDF_URL})
        first.insert_link({"kind": fitz.LINK_GOTO, "from": first.search_for(PDF_JUMP_LABEL)[0],
                           "page": 1, "to": fitz.Point(22, 12)})
        second.insert_link({"kind": fitz.LINK_GOTO, "from": second.search_for(PDF_RETURN_LABEL)[0],
                            "page": 0, "to": fitz.Point(22, 12)})
        document.xref_set_key(document.pdf_catalog(), "Names",
                              f"<< /Dests << /Names [(landscape-start) [{first.xref} 0 R /XYZ 22 600 0]] >> >>")
        return_link = document.reload_page(second).get_links()[0]
        document.xref_set_key(return_link["xref"], "A", "<< /S /GoTo /D (landscape-start) >>")
        document.save(path)


def _rotated_pdf(path: Path) -> None:
    with fitz.open() as document:
        page = document.new_page(width=420, height=650)
        # This red stripe sits outside the crop box. Adding a heading must not reveal it.
        page.draw_rect(fitz.Rect(5, 100, 20, 350), color=None, fill=(1, 0, 0))
        page.insert_text((49, 538), ROTATED_LABEL, fontsize=13, rotate=90)
        page.insert_link({"kind": fitz.LINK_URI, "from": page.search_for(ROTATED_LABEL)[0],
                          "uri": PDF_URL})
        page.set_cropbox(fitz.Rect(35, 30, 370, 575))
        page.set_rotation(90)
        document.save(path)


def make_samples(directory: Path, remote_url: str = REMOTE_URL) -> Samples:
    directory.mkdir(parents=True, exist_ok=True)
    docx, xlsx, pptx, pdf = (
        directory / filename for filename in
        ("Word.docx", "Wide.xlsx", "Slides.pptx", "Landscape.pdf")
    )
    _docx(docx)
    _xlsx(xlsx)
    _pptx(pptx)
    _pdf(pdf)
    rotated = directory / "Rotated-crop.pdf"
    _rotated_pdf(rotated)
    notes = directory / "Notes.bin"
    notes.write_bytes(b"Synthetic attachment, kept as an original.\x00\x01\xff\r\n")
    attachments = (
        Attachment(pdf.name, pdf.read_bytes(), "application/pdf"),
        Attachment(docx.name, docx.read_bytes(),
                   "application/vnd.openxmlformats-officedocument.wordprocessingml.document"),
    )
    eml, msg = directory / "Review.eml", directory / "Review.msg"
    nested, rtf_msg = directory / "Forwarded.eml", directory / "Rich text.msg"
    badge, html = _badge(), _html_body(remote_url)
    _eml(eml, attachments, badge, html)
    _msg(msg, attachments, badge, html)
    nested_original = _nested_eml(nested)
    rtf = (
        r"{\rtf1\ansi{\fonttbl{\f0 Arial;}}"
        r"\f0\fs24 Readable native Outlook rich text.\par "
        r'{\field{\*\fldinst HYPERLINK "' + RTF_URL + r'"}{\fldrslt ' + RTF_LABEL + r"}}}"
    ).encode("ascii")
    _msg(rtf_msg, (), None, rtf=rtf)
    return Samples(eml, msg, nested, rtf_msg, docx, xlsx, pptx, pdf, rotated, attachments, nested_original)


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("directory", type=Path)
    arguments = parser.parse_args()
    make_samples(arguments.directory)
    sys.stdout.reconfigure(errors="backslashreplace")
    print(f"Synthetic inputs saved to {arguments.directory.resolve()}")

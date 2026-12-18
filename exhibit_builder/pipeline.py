"""Convert a single evidence file without modifying the original."""

from dataclasses import dataclass
from io import BytesIO
import os
from pathlib import Path
import re
import tempfile

from PIL import Image, ImageOps, ImageSequence
import pymupdf
from pypdf import PdfReader, PdfWriter
from pypdf.generic import NameObject, TextStringObject

from .mail import attachment_uri, load_email, render_email
from .locations import is_network_path
from .office import FILTERS, export_office
from .pdf import add_headings, link_attachments


EMAIL_EXTENSIONS = {".msg", ".eml"}
IMAGE_EXTENSIONS = {".jpg", ".jpeg", ".png", ".tif", ".tiff"}
SUPPORTED_EXTENSIONS = frozenset({*EMAIL_EXTENSIONS, *FILTERS, *IMAGE_EXTENSIONS, ".pdf"})
_CLOUD_RECALL_ATTRIBUTES = 0x1000 | 0x40000 | 0x400000


class ConversionError(Exception):
    """A conversion problem that can be shown directly in the app."""


@dataclass(frozen=True)
class ConversionResult:
    destination: Path
    warnings: tuple[str, ...]


def _read_pdf(source: Path) -> PdfReader:
    reader = PdfReader(source)
    if reader.is_encrypted:
        raise ValueError("This PDF is password-protected or encrypted.")
    if not reader.pages:
        raise ValueError("The document has no printable pages.")
    return reader


def _images_to_pdf(source: Path, output: Path) -> None:
    with Image.open(source) as image, pymupdf.open() as pdf:
        for frame in ImageSequence.Iterator(image):
            bitmap = ImageOps.exif_transpose(frame).convert("RGBA")
            landscape = bitmap.width > bitmap.height
            width, height = (792, 612) if landscape else (612, 792)
            page = pdf.new_page(width=width, height=height)
            data = BytesIO()
            bitmap.save(data, "PNG")
            page.insert_image(page.rect + (24, 24, -24, -24), stream=data.getvalue())
        pdf.save(output, deflate=True)


def _embed_email_attachments(writer: PdfWriter, attachments) -> None:
    used = {name.casefold() for name in writer.attachments}
    targets = {}
    for index, attachment in enumerate(attachments):
        name = attachment.filename.replace("\\", "/").rsplit("/", 1)[-1]
        basename = re.sub(r'[<>:"|?*\x00-\x1f]', "_", name).rstrip(" .") or "attachment"
        stem, suffix = os.path.splitext(basename)
        name = basename
        counter = 2
        while name.casefold() in used:
            name = f"{stem} ({counter}){suffix}"
            counter += 1
        used.add(name.casefold())
        embedded = writer.add_attachment(name, attachment.data)
        embedded.alternative_name = TextStringObject(name)
        embedded.description = TextStringObject(attachment.filename)
        embedded.associated_file_relationship = NameObject("/Supplement")
        targets[attachment_uri(index)] = embedded.pdf_object
    link_attachments(writer, targets)


def _write_pdf(writer, destination: Path, overwrite: bool) -> None:
    temporary = None
    try:
        with tempfile.NamedTemporaryFile(
            mode="wb", dir=destination.parent, prefix=".exhibit-", suffix=".tmp", delete=False,
        ) as handle:
            temporary = Path(handle.name)
            writer.write(handle)
        if overwrite:
            os.replace(temporary, destination)
        elif os.name == "nt":
            temporary.rename(destination)
        else:
            os.link(temporary, destination)
    finally:
        if temporary is not None:
            temporary.unlink(missing_ok=True)


def convert(
    source: Path, destination: Path, heading: str = "", *, include_hidden_sheets: bool = True,
    include_hidden_rows: bool = True, include_hidden_columns: bool = True, overwrite: bool = False,
) -> ConversionResult:
    source, destination = Path(source).expanduser(), Path(destination).expanduser()
    try:
        if is_network_path(source) or is_network_path(destination):
            raise ValueError("Choose files and output folders stored on this computer.")
        source = source.resolve()
        destination = destination.absolute()
        if is_network_path(source) or is_network_path(destination.parent.resolve()):
            raise ValueError("Choose files and output folders stored on this computer.")
        suffix = source.suffix.lower()
        if suffix not in SUPPORTED_EXTENSIONS:
            raise ValueError(f"Unsupported format: {suffix or 'no extension'}.")
        if not source.is_file():
            raise ValueError("The source file could not be found.")
        if getattr(source.stat(), "st_file_attributes", 0) & _CLOUD_RECALL_ATTRIBUTES:
            raise ValueError("This file is only available online. Choose a copy already stored on this computer.")
        if destination.suffix.lower() != ".pdf":
            raise ValueError("Choose an output filename that ends in .pdf.")
        if source == destination.resolve() or (destination.exists() and source.samefile(destination)):
            raise ValueError("Choose a different output file to keep the original untouched.")
        if destination.is_dir():
            raise ValueError("Choose a PDF filename, not an output folder.")
        if destination.exists() and not overwrite:
            raise FileExistsError(destination)
        destination.parent.mkdir(parents=True, exist_ok=True)

        warnings: list[str] = []
        with tempfile.TemporaryDirectory(prefix="ex-", ignore_cleanup_errors=True) as temporary:
            scratch = Path(temporary).resolve()
            message = None
            if suffix in EMAIL_EXTENSIONS:
                message = load_email(source)
                rendered = scratch / "message.pdf"
                render_email(message, rendered)
                warnings.extend(message.warnings)
            elif suffix in IMAGE_EXTENSIONS:
                rendered = scratch / "image.pdf"
                _images_to_pdf(source, rendered)
            elif suffix in FILTERS:
                hidden = (include_hidden_sheets, include_hidden_rows, include_hidden_columns)
                rendered = export_office(source, scratch, warnings, hidden)
            else:
                rendered = source
            writer = PdfWriter(clone_from=_read_pdf(rendered))
            if heading.strip():
                add_headings(writer, heading.strip())
            if message and message.attachments:
                _embed_email_attachments(writer, message.attachments)
            _write_pdf(writer, destination, overwrite)
        return ConversionResult(destination, tuple(warnings))
    except FileExistsError:
        raise
    except PermissionError as error:
        raise ConversionError(
            "Windows denied access to a file. Close the output PDF if it is open and check folder permissions."
        ) from error
    except Exception as error:
        details = " ".join(str(error).split()) or type(error).__name__
        raise ConversionError(details) from error

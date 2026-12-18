"""Add searchable exhibit headings and preserve interactive PDF content."""

from dataclasses import dataclass
from html import escape
from io import BytesIO
from math import isfinite
import os
from pathlib import Path
from unicodedata import bidirectional

import pymupdf
from pypdf import PdfReader
from pypdf.generic import (
    ArrayObject, ContentStream, DecodedStreamObject, DictionaryObject,
    FloatObject, IndirectObject, NameObject, NumberObject, RectangleObject,
    TextStringObject,
)


def _get(dictionary, key, default=None):
    value = dictionary.get(key, default)
    return value.get_object() if value is not None else None


@dataclass(frozen=True)
class PageTransform:
    scale: float
    dx: float
    dy: float

    def x(self, coordinate):
        return self._offset(coordinate, self.dx)

    def y(self, coordinate):
        return self._offset(coordinate, self.dy)

    def _offset(self, coordinate, offset):
        if isinstance(coordinate, (FloatObject, NumberObject)):
            return FloatObject(float(coordinate) * self.scale + offset)
        return coordinate

    def points(self, coordinates):
        return ArrayObject([
            (self.y if index % 2 else self.x)(value)
            for index, value in enumerate(coordinates)
        ])


def _heading_overlay(heading: str, width: float) -> PdfReader:
    padding = min(24, width * 0.08)
    strong = next((bidirectional(c) for c in heading if bidirectional(c) in ("L", "R", "AL")), "L")
    direction = "ltr" if strong == "L" else "rtl"
    markup = escape(heading).replace("\n", "<br>")
    font_css = ""
    family = "sans-serif"
    archive = pymupdf.Archive()
    font = Path(os.environ.get("WINDIR", "C:/Windows")) / "Fonts" / "segoeuib.ttf"
    if font.is_file():
        archive.add((font.read_bytes(), "heading.ttf"))
        font_css = "@font-face {font-family: Exhibit; font-weight: bold; src: url(heading.ttf);}"
        family = "Exhibit, sans-serif"
    story = pymupdf.Story(
        f'<div dir="{direction}">{markup}</div>',
        user_css=font_css + "body {margin: 0; font-size: 12pt; font-weight: bold; color: black;"
                 f" font-family: {family};}}"
                 " div {margin: 0; padding: 0; text-align: center; overflow-wrap: anywhere;}",
        archive=archive,
    )
    more, filled = story.place(pymupdf.Rect(padding, 7, width - padding, 120))
    if more or filled[2] > width + 0.5:
        raise ValueError("The header is too long to fit on the page. Use fewer words.")
    data = BytesIO()
    writer = pymupdf.DocumentWriter(data)
    surface = writer.begin_page(pymupdf.Rect(0, 0, width, max(29, filled[3] + 7)))
    story.draw(surface)
    writer.end_page()
    writer.close()
    # Arabic shaping can use presentation glyphs. Give readers the original Unicode text.
    with pymupdf.open(stream=data.getvalue(), filetype="pdf") as pdf:
        pdf.subset_fonts()
        streams = pdf[0].get_contents()
        original = b"\n".join(pdf.xref_stream(reference) for reference in streams)
        actual = ("FEFF" + heading.encode("utf-16-be").hex()).encode("ascii")
        pdf.update_stream(streams[0], b"/Span << /ActualText <" + actual + b"> >> BDC\n"
                          + original + b"\nEMC\n")
        for reference in streams[1:]:
            pdf.update_stream(reference, b"")
        return PdfReader(BytesIO(pdf.tobytes(garbage=4, deflate=True)))


def _transform_annotations(page, transform: PageTransform) -> None:
    for annotation in _get(page, "/Annots", ArrayObject()):
        annotation = annotation.get_object()
        for key in ("/Rect", "/QuadPoints", "/L", "/CL", "/Vertices"):
            coordinates = _get(annotation, key)
            if isinstance(coordinates, ArrayObject):
                annotation[NameObject(key)] = transform.points(coordinates)
        ink = _get(annotation, "/InkList")
        if isinstance(ink, ArrayObject):
            annotation[NameObject("/InkList")] = ArrayObject([
                transform.points(stroke.get_object()) for stroke in ink
            ])


def _named_destinations(node):
    if not isinstance(node, DictionaryObject):
        return
    names = _get(node, "/Names", ArrayObject())
    yield from names[1::2]
    for child in _get(node, "/Kids", ArrayObject()):
        yield from _named_destinations(child.get_object())


def _adjust_destinations(writer, transforms) -> None:
    positions = {
        "/XYZ": ((2, "x"), (3, "y")),
        "/FitH": ((2, "y"),), "/FitBH": ((2, "y"),),
        "/FitV": ((2, "x"),), "/FitBV": ((2, "x"),),
        "/FitR": ((2, "x"), (3, "y"), (4, "x"), (5, "y")),
    }
    seen = set()

    def adjust(value):
        if value is None:
            return
        value = value.get_object()
        if id(value) in seen:
            return
        seen.add(id(value))
        if isinstance(value, DictionaryObject):
            adjust(value.get("/Dest"))
            if "/S" not in value or value.get("/S") == "/GoTo":
                adjust(value.get("/D"))
            adjust(value.get("/A"))
            following = _get(value, "/Next")
            if isinstance(following, ArrayObject):
                for action in following:
                    adjust(action)
            else:
                adjust(following)
            adjust(value.get("/First"))
        elif isinstance(value, ArrayObject) and len(value) >= 2:
            target = value[0]
            if isinstance(target, NumberObject) and 0 <= target < len(writer.pages):
                target = writer.pages[target].indirect_reference
            if isinstance(target, IndirectObject) and (transform := transforms.get(target.idnum)):
                for index, axis in positions.get(value[1], ()):
                    if index < len(value):
                        value[index] = (transform.x if axis == "x" else transform.y)(value[index])

    root = writer.root_object
    adjust(root.get("/OpenAction"))
    adjust(root.get("/Outlines"))
    legacy = _get(root, "/Dests", DictionaryObject())
    if isinstance(legacy, DictionaryObject):
        for value in legacy.values():
            adjust(value)
    names = _get(root, "/Names", DictionaryObject())
    for value in _named_destinations(_get(names, "/Dests")):
        adjust(value)
    for page in writer.pages:
        for annotation in _get(page, "/Annots", ArrayObject()):
            adjust(annotation)


def add_headings(writer, heading: str) -> None:
    overlays = {}
    transforms = {}
    for page in writer.pages:
        media = list(map(float, page.mediabox))
        crop = list(map(float, page.cropbox))
        x0, y0 = max(media[0], crop[0]), max(media[1], crop[1])
        x1, y1 = min(media[2], crop[2]), min(media[3], crop[3])
        rotation = page.rotation % 360
        unit = float(page.user_unit)
        if (rotation not in (0, 90, 180, 270) or not isfinite(unit) or unit <= 0
                or not all(map(isfinite, (x0, y0, x1, y1))) or x1 <= x0 or y1 <= y0):
            raise ValueError("A PDF page has unsupported bounds or rotation.")
        sideways = rotation in (90, 270)
        width = round(((y1 - y0) if sideways else (x1 - x0)) * unit, 5)
        visual_height = (x1 - x0) if sideways else (y1 - y0)
        if width < 40:
            raise ValueError("A PDF page is too narrow for an exhibit header.")
        if width not in overlays:
            overlays[width] = _heading_overlay(heading, width)
        overlay = overlays[width].pages[0]
        inverse = 1 / unit
        band = float(overlay.mediabox.height) * inverse
        if band > visual_height * 0.45:
            raise ValueError("The exhibit header takes up too much of a page. Use a shorter header.")
        gap = band / visual_height
        center_x, center_y = (x0 + x1) / 2, (y0 + y1) / 2

        if rotation == 0:
            overlay_transform = (inverse, 0, 0, inverse, x0, y1 - band)
            transform = PageTransform(1 - gap, gap * center_x, gap * y0)
        elif rotation == 90:
            overlay_transform = (0, inverse, -inverse, 0, x0 + band, y0)
            transform = PageTransform(1 - gap, gap * x1, gap * center_y)
        elif rotation == 180:
            overlay_transform = (-inverse, 0, 0, -inverse, x1, y0 + band)
            transform = PageTransform(1 - gap, gap * center_x, gap * y1)
        else:
            overlay_transform = (0, -inverse, inverse, 0, x1 - band, y1)
            transform = PageTransform(1 - gap, gap * x0, gap * center_y)

        if (original := page.get_contents()) is not None:
            content = ContentStream(None, writer)
            matrix = (transform.scale, 0, 0, transform.scale, transform.dx, transform.dy)
            clip = (x0, y0, x1 - x0, y1 - y0)
            content.operations = [
                ([], b"q"), (list(map(FloatObject, matrix)), b"cm"),
                (list(map(FloatObject, clip)), b"re"), ([], b"W"), ([], b"n"),
                *original.operations, ([], b"Q"),
            ]
            page.replace_contents(content)
        _transform_annotations(page, transform)
        transforms[page.indirect_reference.idnum] = transform
        page.merge_transformed_page(overlay, overlay_transform)
    _adjust_destinations(writer, transforms)


def link_attachments(writer, targets) -> None:
    """Turn the rendered filename hit areas into PDF file-attachment annotations."""
    remaining = set(targets)
    for page in writer.pages:
        for reference in _get(page, "/Annots", ArrayObject()):
            annotation = reference.get_object()
            action = _get(annotation, "/A")
            if annotation.get("/Subtype") != "/Link" or not isinstance(action, DictionaryObject):
                continue
            marker = action.get("/URI") if action.get("/S") == "/URI" else None
            if marker not in targets:
                continue
            file_spec = targets[marker]
            rect = RectangleObject(annotation["/Rect"])
            # The page already draws the filename. An empty appearance suppresses a second icon.
            appearance = DecodedStreamObject()
            appearance.set_data(b"q Q")
            appearance.update({
                NameObject("/Type"): NameObject("/XObject"),
                NameObject("/Subtype"): NameObject("/Form"),
                NameObject("/BBox"): RectangleObject([0, 0, rect.width, rect.height]),
                NameObject("/Resources"): DictionaryObject(),
            })
            annotation.clear()
            annotation.update({
                NameObject("/Type"): NameObject("/Annot"),
                NameObject("/Subtype"): NameObject("/FileAttachment"),
                NameObject("/Rect"): rect,
                NameObject("/P"): page.indirect_reference,
                NameObject("/FS"): file_spec.indirect_reference,
                NameObject("/Name"): NameObject("/Paperclip"),
                NameObject("/F"): NumberObject(4),
                NameObject("/Contents"): TextStringObject(file_spec["/UF"]),
                NameObject("/AP"): DictionaryObject({
                    NameObject("/N"): writer._add_object(appearance),
                }),
            })
            remaining.discard(marker)
    if remaining:
        raise ValueError("The email renderer did not create clickable names for all embedded files.")

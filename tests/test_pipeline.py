"""Convert synthetic evidence and inspect pages and interactions in two PDF engines."""

from __future__ import annotations

from collections import Counter
from contextlib import closing
import ctypes
from hashlib import sha256
from http.server import BaseHTTPRequestHandler, ThreadingHTTPServer
import os
from pathlib import Path
from tempfile import TemporaryDirectory
from threading import Thread
import unicodedata
import unittest

import pymupdf as fitz
import pypdfium2 as pdfium
import pypdfium2.raw as pdfium_raw
from pypdf import PdfReader

from exhibit_builder.pipeline import ConversionError, convert
from tests import fixtures as fx


class TrackingHandler(BaseHTTPRequestHandler):
    requests: list[str] = []

    def do_GET(self):
        self.requests.append(self.path)
        self.send_response(404)
        self.end_headers()

    do_HEAD = do_GET

    def log_message(self, format, *args):
        pass


def _searchable(text):
    text = unicodedata.normalize("NFKC", text)
    return " ".join("".join(c for c in text if unicodedata.category(c) != "Cf").split())


def _filespecs(tree):
    if "/Names" in tree:
        pairs = tree["/Names"]
        yield from zip(pairs[::2], pairs[1::2])
    for child in tree.get("/Kids", []):
        yield from _filespecs(child.get_object())


def _embedded_stream(filespec):
    box = filespec["/EF"]
    return box.raw_get("/UF" if "/UF" in box else "/F")


class PipelineChecks(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.tracker = ThreadingHTTPServer(("127.0.0.1", 0), TrackingHandler)
        cls.addClassCleanup(cls.tracker.server_close)
        TrackingHandler.requests.clear()
        cls.tracker_thread = Thread(target=cls.tracker.serve_forever, daemon=True)
        cls.tracker_thread.start()
        cls.addClassCleanup(cls.tracker_thread.join)
        cls.addClassCleanup(cls.tracker.shutdown)

        requested_output = os.environ.get("EXHIBIT_TEST_OUTPUT")
        if requested_output:
            cls.workspace = Path(requested_output).resolve()
        else:
            temp = TemporaryDirectory(prefix="exhibit-checks-")
            cls.addClassCleanup(temp.cleanup)
            cls.workspace = Path(temp.name)
        cls.output_dir = cls.workspace / "exhibits"
        cls.output_dir.mkdir(parents=True, exist_ok=True)
        cls.preview_dir = cls.workspace / "pages"
        cls.preview_dir.mkdir(parents=True, exist_ok=True)
        port = cls.tracker.server_port
        cls.samples = fx.make_samples(cls.workspace / "inputs", f"http://127.0.0.1:{port}/tracking.png")
        cls.source_digests = {
            path: sha256(path.read_bytes()).digest() for path in cls.samples.eml.parent.iterdir()
        }

    @classmethod
    def tearDownClass(cls):
        for path, digest in cls.source_digests.items():
            if sha256(path.read_bytes()).digest() != digest:
                raise AssertionError(f"Source input was modified: {path.name}")
        if TrackingHandler.requests:
            raise AssertionError(f"Email requested external resources: {TrackingHandler.requests}")

    def _convert(self, source: Path, filename: str, heading=fx.HEADING, **options):
        output = self.output_dir / filename
        result = convert(source, output, heading=heading, overwrite=True, **options)
        self.assertEqual(Path(result.destination).resolve(), output.resolve())
        self.assertTrue(output.is_file())
        with fitz.open(output) as document:
            for page in document:
                png = self.preview_dir / f"{output.stem}-{page.number + 1:02d}.png"
                page.get_pixmap(dpi=96).save(png)
        return output, result.warnings

    def _heading(self, page: fitz.Page, heading=fx.HEADING):
        lines = [line for block in page.get_text("dict", flags=fitz.TEXTFLAGS_TEXT)["blocks"]
                 for line in block.get("lines", [])]
        matches = [line for line in lines if _searchable("".join(span["text"] for span in line["spans"]))
                   == _searchable(heading)]
        self.assertEqual(len(matches), 1, f"Searchable heading on page {page.number + 1}: {page.get_text()!r}")
        line = matches[0]
        rect = fitz.Rect(line["bbox"]) * page.rotation_matrix
        self.assertLess(rect.y0, 35, "Heading starts at the top")
        self.assertAlmostEqual(rect.x0 + rect.width / 2, page.rect.width / 2, delta=6)
        for span in line["spans"]:
            if span["text"].strip():
                self.assertEqual(span["color"], 0, "Heading is black")
                self.assertAlmostEqual(span["size"], 12, delta=1.5)
                self.assertTrue(span["flags"] & fitz.TEXT_FONT_BOLD, f"Heading font is bold: {span['font']}")
        body = [fitz.Rect(other["bbox"]) * page.rotation_matrix
                for other in lines if other is not line and any(s["text"].strip() for s in other["spans"])]
        self.assertTrue(body, "Original page stays searchable")
        self.assertLess(rect.y1, min(box.y0 for box in body), "Heading and original content have clear space")
        return rect

    def _assert_original_box(self, page, source_page):
        self.assertAlmostEqual(page.rect.width, source_page.rect.width, delta=0.1)
        self.assertAlmostEqual(page.rect.height, source_page.rect.height, delta=0.1)
        for after, before in zip(page.mediabox, source_page.mediabox):
            self.assertAlmostEqual(after, before, delta=0.1)

    def _pdfium_hit(self, document: pdfium.PdfDocument, page_index: int, rect: fitz.Rect,
                    *, destination: int | None = None, uri: str | None = None):
        with closing(document[page_index]) as page:
            point = (rect.tl + rect.br) / 2
            x, y = ctypes.c_double(), ctypes.c_double()
            self.assertTrue(pdfium_raw.FPDF_DeviceToPage(
                page, 0, 0, round(page.get_width() * 2), round(page.get_height() * 2), 0,
                round(point.x * 2), round(point.y * 2), ctypes.byref(x), ctypes.byref(y)
            ))
            link = pdfium_raw.FPDFLink_GetLinkAtPoint(page, x.value, y.value)
            self.assertTrue(link, f"Independent PDF engine found no clickable link at {point}")
            if destination is not None:
                target = pdfium_raw.FPDFLink_GetDest(document, link)
                self.assertTrue(target, "Internal target is readable")
                self.assertEqual(pdfium_raw.FPDFDest_GetDestPageIndex(document, target), destination)
            if uri is not None:
                action = pdfium_raw.FPDFLink_GetAction(link)
                self.assertTrue(action, "URI action is readable")
                self.assertEqual(pdfium_raw.FPDFAction_GetType(action), pdfium_raw.PDFACTION_URI)
                length = pdfium_raw.FPDFAction_GetURIPath(document, action, None, 0)
                buffer = ctypes.create_string_buffer(length)
                pdfium_raw.FPDFAction_GetURIPath(document, action, buffer, length)
                self.assertEqual(buffer.value.decode("utf-8"), uri)

    def _label(self, page, text):
        labels = page.search_for(text)
        self.assertTrue(labels, f"Missing label {text!r} on page {page.number + 1}")
        return labels[0] * page.rotation_matrix

    def _uri(self, page: fitz.Page, reader, display_text: str, target: str):
        label = self._label(page, display_text)
        matches = [
            link for link in page.get_links()
            if link["kind"] == fitz.LINK_URI and link.get("uri") == target
            and link["from"].intersects(label)
        ]
        self.assertEqual(len(matches), 1, (target, page.get_links()))
        self._pdfium_hit(reader, page.number, label, uri=target)

    def _link_counts(self, document, *uris):
        self.assertEqual(Counter(
            link["uri"] for page in document for link in page.get_links() if link["kind"] == fitz.LINK_URI
        ), Counter(uris))

    def test_word_and_powerpoint_keep_display_text_links(self):
        cases = (
            (self.samples.docx, fx.WORD_LABEL, fx.WORD_URL, fx.WORD_SECOND_PAGE),
            (self.samples.pptx, fx.PPT_LABEL, fx.PPT_URL, fx.PPT_SECOND_SLIDE),
        )
        for source, label, uri, second_page in cases:
            with self.subTest(extension=source.suffix):
                path, warnings = self._convert(source, f"{source.stem}.pdf")
                self.assertFalse(warnings, warnings)
                with fitz.open(path) as document, pdfium.PdfDocument(path) as reader:
                    self.assertEqual(len(document), 2)
                    for page in document:
                        self._heading(page)
                    self.assertIn(second_page, document[1].get_text())
                    self._link_counts(document, uri)
                    self._uri(document[0], reader, label, uri)
                    self.assertNotIn(uri, document[0].get_text())
                    if source.suffix == ".docx":
                        self.assertLess(self._label(document[0], label).y0, 65)

    def test_wide_workbook_all_sheets_with_hidden_content_options(self):
        for include_hidden in (True, False):
            with self.subTest(include_hidden=include_hidden):
                path, warnings = self._convert(
                    self.samples.xlsx,
                    "Wide-including-hidden.pdf" if include_hidden else "Wide-visible-only.pdf",
                    include_hidden_sheets=include_hidden,
                    include_hidden_rows=include_hidden,
                    include_hidden_columns=include_hidden,
                )
                self.assertFalse(warnings, warnings)
                with fitz.open(path) as document, pdfium.PdfDocument(path) as reader:
                    self.assertGreaterEqual(len(document), 3 if include_hidden else 2)
                    for page in document:
                        self._heading(page)
                    self._link_counts(document, fx.EXCEL_URL)
                    first = document[0]
                    self._uri(first, reader, fx.EXCEL_LABEL, fx.EXCEL_URL)
                    first_text = first.get_text()
                    self.assertIn(fx.WIDE_LEFT, first_text)
                    self.assertIn(fx.WIDE_RIGHT, first_text)
                    self.assertGreater(first.rect.width, first.rect.height, "Wide sheet uses landscape")
                    self.assertAlmostEqual(first.rect.width, 841.89, delta=1)
                    self.assertAlmostEqual(first.rect.height, 595.28, delta=1)
                    texts = [page.get_text() for page in document]
                    self.assertTrue(any(fx.SECOND_SHEET in text for text in texts[1:]))
                    self.assertEqual(any(fx.HIDDEN_SHEET in text for text in texts), include_hidden)
                    self.assertEqual(fx.HIDDEN_ROW in first_text, include_hidden)
                    self.assertEqual(fx.HIDDEN_COLUMN in first_text, include_hidden)

    def test_landscape_pdf_keeps_size_and_external_and_internal_links(self):
        path, warnings = self._convert(self.samples.pdf, "Landscape.pdf", heading=fx.ARABIC_HEADING)
        self.assertFalse(warnings, warnings)
        with fitz.open(path) as document, fitz.open(self.samples.pdf) as original, pdfium.PdfDocument(path) as reader:
            self.assertEqual(len(document), len(original))
            for page, source in zip(document, original):
                self._heading(page, fx.ARABIC_HEADING)
                self._assert_original_box(page, source)
                self.assertEqual(len(page.get_links()), len(source.get_links()))
            first, second = document
            self._link_counts(document, fx.PDF_URL)
            self._uri(first, reader, fx.PDF_LABEL, fx.PDF_URL)
            self._pdfium_hit(reader, 0, self._label(first, fx.PDF_JUMP_LABEL), destination=1)
            self._pdfium_hit(reader, 1, self._label(second, fx.PDF_RETURN_LABEL), destination=0)
            self.assertGreater(self._label(first, fx.PDF_LABEL).y0, self._label(original[0], fx.PDF_LABEL).y0 + 10)
            moved = fitz.Rect(first.get_image_info()[0]["bbox"])
            original_image = fitz.Rect(original[0].get_image_info()[0]["bbox"])
            self.assertGreater(moved.y0, original_image.y0 + 10)
            self.assertGreater(moved.y0, self._heading(first, fx.ARABIC_HEADING).y1)

    def test_rotated_crop_stays_hidden_and_link_remains_over_visible_text(self):
        path, warnings = self._convert(self.samples.rotated, "Rotated-crop.pdf")
        self.assertFalse(warnings, warnings)
        with fitz.open(path) as document, fitz.open(self.samples.rotated) as original:
            page, source = document[0], original[0]
            self._assert_original_box(page, source)
            heading = self._heading(page)
            label = self._label(page, fx.ROTATED_LABEL)
            original_label = self._label(source, fx.ROTATED_LABEL)
            self.assertGreater(label.y0, original_label.y0 + 10)
            pixels = page.get_pixmap(clip=fitz.Rect(0, 0, page.rect.width, heading.y1))
            rgb = pixels.samples
            self.assertFalse(any(red > 220 and green < 25 and blue < 25
                                 for red, green, blue in zip(rgb[::3], rgb[1::3], rgb[2::3])),
                             "Source content beyond the original crop box stays invisible")
            with pdfium.PdfDocument(path) as reader:
                self._link_counts(document, fx.PDF_URL)
                self._uri(page, reader, fx.ROTATED_LABEL, fx.PDF_URL)

    def test_blank_heading_and_no_default_overwrite(self):
        path, warnings = self._convert(self.samples.pdf, "No-heading.pdf", heading="")
        self.assertFalse(warnings, warnings)
        before = path.read_bytes()
        with self.assertRaises(FileExistsError):
            convert(self.samples.pdf, path, heading=fx.HEADING)
        with self.assertRaises(ConversionError):
            convert(self.samples.eml.with_name("Notes.bin"), path, overwrite=True)
        with self.assertRaises(ConversionError):
            convert(self.samples.pdf, self.samples.pdf, overwrite=True)
        self.assertEqual(path.read_bytes(), before)
        with fitz.open(path) as document, fitz.open(self.samples.pdf) as original:
            for page, source in zip(document, original):
                self._assert_original_box(page, source)
                self.assertEqual(page.get_text(), source.get_text())
                self.assertEqual(len(page.get_links()), len(source.get_links()))

    def _attachments(self, path, rendered_page, originals):
        source = {original.name: original.data for original in originals}
        pdf = PdfReader(path)
        embedded_tree = pdf.root_object["/Names"]["/EmbeddedFiles"]
        filespecs = {str(key): value.get_object() for key, value in _filespecs(embedded_tree)}
        self.assertEqual(set(filespecs), set(source))
        with pdfium.PdfDocument(path) as reader:
            found = {reader.get_attachment(i).get_name(): bytes(reader.get_attachment(i).get_data())
                     for i in range(reader.count_attachments())}
        self.assertEqual(found, source, "Attachments panel exposes the original bytes")
        annot_refs = pdf.pages[rendered_page.number].get("/Annots", [])
        annotations = [ref.get_object() for ref in annot_refs if ref.get_object()["/Subtype"] == "/FileAttachment"]
        self.assertEqual(len(annotations), len(source))
        for annotation in annotations:
            filespec = annotation["/FS"]
            filename = str(filespec.get("/UF") or filespec["/F"])
            self.assertIn(filename, source)
            target = _embedded_stream(filespec)
            panel_target = _embedded_stream(filespecs[filename])
            self.assertEqual(target, panel_target, f"{filename} uses the same embedded stream as the panel")
            self.assertEqual(target.get_object().get_data(), source[filename])
            box = fitz.Rect(*map(float, annotation["/Rect"])) * rendered_page.transformation_matrix
            label = self._label(rendered_page, filename)
            self.assertTrue(box.contains((label.tl + label.br) / 2), (filename, box, label))

    def _html_mail(self, source: Path, filename: str):
        path, _warnings = self._convert(source, filename, heading=fx.ARABIC_HEADING)
        with fitz.open(path) as document, pdfium.PdfDocument(path) as reader:
            self.assertEqual(len(document), 1, "Only the email has pages. Attachments stay as files.")
            email = document[0]
            self._heading(email, fx.ARABIC_HEADING)
            text = _searchable(email.get_text())
            for expected in ("From", "Sent", "To", "Cc", "Subject", "Attachments", "alice@example.invalid",
                             "bob@example.invalid", "archive@example.invalid", fx.SUBJECT,
                             "Please review the enclosed documents.", "Exhibit A", fx.ARABIC_BODY):
                self.assertIn(expected, text)
            self.assertLess(self._label(email, "Alice Example").y0, self._label(email, "From:").y0)
            self._link_counts(document, fx.EMAIL_URL)
            self._uri(email, reader, fx.EMAIL_LABEL, fx.EMAIL_URL)
            images = email.get_image_info()
            self.assertEqual([(info["width"], info["height"]) for info in images], [fx.IMAGE_SIZE])
            cid = email.get_pixmap(clip=fitz.Rect(images[0]["bbox"]))
            color = cid.pixel(cid.width // 2, cid.height // 2)
            self.assertGreater(min(color), 232, "CID badge has its original white middle line")
            background = cid.pixel(cid.width - 5, 5)
            self.assertLess(background[0], background[2], "CID badge has its blue background")
            self._attachments(path, email, self.samples.attachments)
        self.assertEqual(TrackingHandler.requests, [])

    def test_html_eml_outlook_style_arabic_and_original_attachments(self):
        self._html_mail(self.samples.eml, "Mail-eml.pdf")

    def test_synthetic_msg_outlook_style_arabic_and_original_attachments(self):
        self._html_mail(self.samples.msg, "Mail-msg.pdf")

    def test_plain_text_email_and_attached_original_email(self):
        path, _warnings = self._convert(self.samples.nested, "Mail-forwarded.pdf")
        with fitz.open(path) as document, pdfium.PdfDocument(path) as reader:
            self.assertEqual(len(document), 1)
            page = document[0]
            self._heading(page)
            self.assertIn("Plain text body.", page.get_text())
            self._link_counts(document, fx.PLAIN_URL)
            self._uri(page, reader, fx.PLAIN_URL, fx.PLAIN_URL)
            self._attachments(path, page, (self.samples.nested_original,))

    def test_native_rtf_body_preserves_readable_text_and_hyperlink(self):
        path, _warnings = self._convert(self.samples.rtf_msg, "Mail-rtf.pdf")
        with fitz.open(path) as document, pdfium.PdfDocument(path) as reader:
            self.assertEqual(len(document), 1)
            page = document[0]
            self._heading(page)
            self.assertIn("Readable native Outlook rich text.", page.get_text())
            self._link_counts(document, fx.RTF_URL)
            self._uri(page, reader, fx.RTF_LABEL, fx.RTF_URL)


if __name__ == "__main__":
    unittest.main(verbosity=2)

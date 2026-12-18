"""Check the short file summaries shown when hovering over a file."""

from pathlib import Path
from tempfile import TemporaryDirectory
from time import perf_counter
import unittest
from unittest.mock import patch

from PIL import Image

from exhibit_builder import quicklook
from exhibit_builder.quicklook import summarize, summary_lines
from tests.fixtures import CC, RECIPIENT, SENDER, SUBJECT, make_samples


class SummaryChecks(unittest.TestCase):
    @classmethod
    def setUpClass(cls):
        cls.folder = TemporaryDirectory(prefix="quicklook-test-")
        cls.root = Path(cls.folder.name).absolute()
        cls.samples = make_samples(cls.root / "Case")

    @classmethod
    def tearDownClass(cls):
        cls.folder.cleanup()

    def _facts(self, path):
        summary = summarize(path, self.root / "Case")
        return summary, dict(summary.facts)

    def test_emails(self):
        for path, kind in ((self.samples.eml, "Email"), (self.samples.msg, "Outlook email")):
            summary, facts = self._facts(path)
            self.assertEqual(summary.kind, kind)
            self.assertEqual(facts["From"], SENDER)
            self.assertEqual(facts["To"], RECIPIENT.split(" <")[0])
            self.assertEqual(facts["Cc"], CC.split(" <")[0])
            self.assertEqual(facts["Subject"], SUBJECT)
            self.assertEqual(facts["Date"], "15 October 2026, 09:30")
            self.assertIn("Landscape.pdf", facts["Attachments"])
            self.assertTrue(summary.text)
            self.assertEqual(summary.email.sender.name, "Alice Example")
            self.assertEqual(summary.email.date.date().isoformat(), "2026-10-15")
            self.assertEqual(summary.folder, "Case folder")

    def test_office_and_pdf(self):
        summary, facts = self._facts(self.samples.docx)
        self.assertEqual(summary.kind, "Word document")
        self.assertIn("Synthetic Word exhibit", summary.text)
        summary, facts = self._facts(self.samples.xlsx)
        self.assertEqual(summary.kind, "Spreadsheet, 3 sheets")
        self.assertEqual(facts["Sheets"], "Wide evidence, Second sheet, Hidden sheet")
        self.assertIn("Wide left edge", summary.text)
        summary, facts = self._facts(self.samples.pptx)
        self.assertEqual(summary.kind, "Presentation, 2 slides")
        self.assertIn("Synthetic PowerPoint exhibit", facts["First slide"])
        summary, _ = self._facts(self.samples.pdf)
        self.assertEqual(summary.kind, "PDF, 2 pages")
        self.assertIn("landscape", summary.text.casefold())

    def test_images_text_and_damaged_files(self):
        case = self.root / "Case"
        photo = case / "Photo.jpg"
        exif = Image.Exif()
        exif[0x0132] = "2024:05:02 10:11:12"
        Image.new("RGB", (64, 32)).save(photo, exif=exif)
        summary, facts = self._facts(photo)
        self.assertEqual(summary.kind, "Image, 64 × 32 pixels")
        self.assertEqual(facts["Date taken"], "2 May 2024, 10:11")
        notes = case / "Notes.txt"
        notes.write_text("First line of notes.\nSecond line.", encoding="utf-8")
        self.assertEqual(summarize(notes).text, "First line of notes. Second line.")
        broken = case / "Broken.pdf"
        broken.write_bytes(b"%PDF-1.4 nonsense")
        summary = summarize(broken)
        self.assertFalse(summary.readable)
        self.assertEqual(summary.kind, "PDF file")
        self.assertIn("Could not read", summary.note)
        labels = [label for label, _ in summary_lines(summary)]
        self.assertIn("Location", labels)

    def test_files_not_on_this_computer_are_never_opened(self):
        with patch.object(quicklook, "_local", return_value=False), \
                patch.object(quicklook, "_read_pdf", side_effect=AssertionError("opened")):
            summary = summarize(self.samples.pdf)
        self.assertEqual(summary.note, "Not on this computer.")
        self.assertFalse(summary.readable)
        self.assertEqual(summarize(self.root / "Missing.pdf").note, "Not on this computer.")

    def test_many_files_are_quick(self):
        folder = self.root / "Many"
        folder.mkdir()
        for index in range(50):
            (folder / f"Note {index}.txt").write_text(f"Note number {index}", encoding="utf-8")
        started = perf_counter()
        summaries = [summarize(path) for path in folder.iterdir()]
        self.assertLess(perf_counter() - started, 5)
        self.assertEqual(len({summary.text for summary in summaries}), 50)


if __name__ == "__main__":
    unittest.main()

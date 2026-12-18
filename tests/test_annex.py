"""Check the suggested descriptions and the Word annex."""

from datetime import datetime, timezone
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from zipfile import ZipFile

from defusedxml import ElementTree as XML
import pymupdf

from exhibit_builder import office
from exhibit_builder.annex import (ANNEX_NAME, HEADING, NOT_AVAILABLE, NOT_CONVERTED, exhibit_note,
                                   write_annex)
from exhibit_builder.describe import base_wording, describe_file, suggest
from exhibit_builder.quicklook import EmailFacts, Person, Summary
from exhibit_builder.report_list import Citation, Exhibit


W = "{http://schemas.openxmlformats.org/wordprocessingml/2006/main}"


def _exhibit(*texts, file=Path("C:/Case/File.msg"), problem=""):
    return Exhibit(1, [Citation(text, file, "Strong") for text in texts], file, problem)


def _email(sender, *recipients, date=datetime(2021, 11, 1, 9, 30, tzinfo=timezone.utc)):
    summary = Summary(Path("C:/Case/File.msg"), "File.msg", kind="Outlook email")
    summary.email = EmailFacts(Person(*sender), [Person(*person) for person in recipients], [], date, "Subject")
    return summary


class WordingChecks(unittest.TestCase):
    def test_real_citations(self):
        cases = {
            "(Transcript of Mr Evans' interview)": ("Transcript of Mr Evans' interview", False, False),
            "(see also Transcript of Ms Jones' interview, p.5, confirming the delivery date)":
                ("Transcript of Ms Jones' interview", True, False),
            "(see also Transcript of Mr Evans' interview, pp. 4-8, in which Mr Evans described the delivery)":
                ("Transcript of Mr Evans' interview", True, False),
            "(the 7QX2LMN, pp. 177 et. seq.)": ("the 7QX2LMN", False, False),
            "(ACME-NET 2024 Annual report, pp 2, 4, 6, 9)": ("ACME-NET 2024 Annual report", False, False),
            "(Email 9 June 2023-2)": ("Email 9 June 2023-2", False, False),
            "(Transcript of Ms Novak's interview, pp. 2-3, 6-7, 11-12)":
                ("Transcript of Ms Novak's interview", False, False),
            "(Terms and Conditions 2024)": ("Terms and Conditions 2024", False, False),
        }
        for citation, expected in cases.items():
            self.assertEqual(base_wording(citation), expected, citation)
        text, tidied, several = base_wording(
            "(and Email exchanges sent by Ms Kim to Legal, a consolidation of all the emails received from "
            "ACME related to 7QX2LMN sent by Ms Kim to Legal, in which Mr Evans was not copied)")
        self.assertTrue(text.startswith("Email exchanges sent by Ms Kim to Legal"))
        self.assertTrue(tidied)
        self.assertFalse(several)
        for citation in (
            "(Email 12 January 2023, see also Transcript of Mr Evans' interview, p.52, in which Mr Evans "
            "confirmed they were the same documents as those in the email to Ms Brown)",
            "(Transcripts of Ms Jones, p.8, Ms Singh, p.22, Ms Novak, p.4-5, and Ms Kim's interviews, "
            "pp.3, 6, 8)",
            "(7 March 2023 meeting chat, Picture 7 March 2023 meeting)",
            "(Email 4 April 2023, Compare DRAFT SITE PLAN)",
            "(Extract from ERP - ABCD-XYZ-001-A and Extract from ERP - ABCD-XYZ-002-A)",
        ):
            self.assertTrue(base_wording(citation)[2], citation)


class SuggestionChecks(unittest.TestCase):
    def test_email_description(self):
        summary = _email(("Ali, Mohammad", "m@example.invalid"), ("John Smith", "j@example.invalid"))
        self.assertEqual(suggest(_exhibit("(Email 1 November 2021)"), summary),
                         ("Email from Mohammad Ali to John Smith, dated 1 November 2021.", False, ""))
        many = _email(("", "m@example.invalid"), *[(f"Person {n}", "") for n in range(4)])
        text, check, _ = suggest(_exhibit("(Email from the director)"), many)
        self.assertEqual(text, "Email from m@example.invalid to Person 0 and 3 others, dated 1 November 2021.")
        self.assertFalse(check)
        text, check, reason = suggest(_exhibit("(Email 2 November 2021)"), summary)
        self.assertTrue(check)
        self.assertIn("2 November 2021", reason)
        text, check, reason = suggest(_exhibit("(Email exchanges with the vendor)"), summary)
        self.assertEqual(text, "Email exchanges with the vendor.")
        self.assertTrue(check)

    def test_other_descriptions(self):
        pdf = Summary(Path("C:/Case/Report.pdf"), "Report.pdf", kind="PDF, 3 pages")
        exhibit = _exhibit("(ACME-NET 2024 Annual report, pp 21, 23)", file=Path("C:/Case/Report.pdf"))
        self.assertEqual(suggest(exhibit, pdf), ("ACME-NET 2024 Annual report.", False, ""))
        text, check, reason = suggest(_exhibit("(see also Annual report, p.2, in which it says so)"), pdf)
        self.assertEqual((text, check), ("Annual report.", True))
        self.assertIn("Shortened", reason)
        text, check, reason = suggest(_exhibit("(Annual report)", "(Yearly report)"), pdf)
        self.assertTrue(check)
        self.assertIn("different wordings", reason)
        text, check, reason = suggest(_exhibit("(Missing letter, p. 4)", file=None, problem="No file"), None)
        self.assertEqual((text, check), ("Missing letter.", True))
        self.assertIn("No file", reason)
        unread = Summary(Path("C:/Case/Locked.pdf"), "Locked.pdf", readable=False)
        self.assertTrue(suggest(_exhibit("(Locked file)"), unread)[1])
        self.assertEqual(suggest(None, Summary(Path("C:/Case/Extra notes.pdf"), "Extra notes.pdf"))[:2],
                         ("Extra notes.", True))

    def test_files_without_a_report_describe_themselves(self):
        email = _email(("Ali, Mohammad", "m.ali@example.org"), ("John Smith", "j.smith@example.org"))
        self.assertEqual(describe_file(email),
                         "Email from Mohammad Ali to John Smith, dated 1 November 2021.")
        titled = Summary(Path("C:/Case/scan_0042.pdf"), "scan_0042.pdf", title="Lease agreement for Unit 4")
        self.assertEqual(describe_file(titled), "Lease agreement for Unit 4.")
        self.assertEqual(describe_file(Summary(Path("C:/Case/site photo.jpg"), "site photo.jpg")), "Site photo.")
        self.assertEqual(describe_file(None, Path("C:/Case/invoice 12.xlsx")), "Invoice 12.")
        self.assertEqual(describe_file(None), "")
        self.assertEqual(suggest(None, email)[0], "Email from Mohammad Ali to John Smith, dated 1 November 2021.")


class AnnexChecks(unittest.TestCase):
    def setUp(self):
        folder = TemporaryDirectory(prefix="annex-test-")
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name).absolute()
        self.entries = [(2, "Transcript of Mr Evans' interview."),
                        (1, "Email from Mohammad Ali to John Smith & others <draft>, dated 1 November 2021."),
                        (3, "رسالة بريد إلكتروني من أحمد إلى سارة.")]

    def test_document_parts_and_order(self):
        path = write_annex(self.entries, self.folder)
        self.assertEqual(path.name, ANNEX_NAME)
        with ZipFile(path) as archive:
            for name in archive.namelist():
                if name.endswith((".xml", ".rels")):
                    XML.fromstring(archive.read(name))
            document = XML.fromstring(archive.read("word/document.xml"))
            numbering = archive.read("word/numbering.xml").decode()
        paragraphs = ["".join(t.text or "" for t in p.iter(f"{W}t")) for p in document.iter(f"{W}p")]
        self.assertEqual(paragraphs[0], HEADING)
        self.assertEqual(paragraphs[1:], [text for _, text in sorted(self.entries)])
        numbered = [p for p in document.iter(f"{W}p") if p.find(f".//{W}numPr") is not None]
        self.assertEqual(len(numbered), 3)
        self.assertIn('w:lvlText w:val="%1."', numbering)
        self.assertEqual(write_annex(self.entries, self.folder).name, "Annex A - List of exhibits (2).docx")
        self.assertEqual(path.read_bytes()[:2], b"PK")

    def test_numbers_must_run_without_gaps(self):
        for entries in ([], [(1, "A"), (3, "B")], [(1, "A"), (1, "B")], [(0, "A")]):
            with self.assertRaises(ValueError):
                write_annex(entries, self.folder)
        self.assertEqual(list(self.folder.iterdir()), [])

    def test_exhibits_without_a_pdf_are_marked_and_numbers_can_start_later(self):
        path = write_annex([(11, "Survey.", NOT_CONVERTED), (10, "Contract."), (12, "Ledger.", NOT_AVAILABLE)],
                           self.folder)
        with ZipFile(path) as archive:
            document = XML.fromstring(archive.read("word/document.xml"))
            numbering = archive.read("word/numbering.xml").decode()
        paragraphs = ["".join(t.text or "" for t in p.iter(f"{W}t")) for p in document.iter(f"{W}p")]
        self.assertEqual(paragraphs[1:], ["Contract.", "Survey. [File not converted]", "Ledger. [File not available]"])
        self.assertIn('w:start w:val="10"', numbering)
        notes = [run for run in document.iter(f"{W}r") if "[" in "".join(t.text or "" for t in run.iter(f"{W}t"))]
        self.assertTrue(all(run.find(f"{W}rPr/{W}i") is not None for run in notes))
        self.assertEqual((exhibit_note(""), exhibit_note("No file"), exhibit_note("Unsupported")),
                         ("", NOT_AVAILABLE, NOT_CONVERTED))

    def test_word_processors_can_open_it(self):
        path = write_annex(self.entries, self.folder)
        scratch = self.folder / "scratch"
        scratch.mkdir()
        pdf = office.export_office(path, scratch, [])
        with pymupdf.open(pdf) as document:
            text = document[0].get_text()
        self.assertIn(HEADING, text)
        self.assertIn("Email from Mohammad Ali to John Smith & others <draft>", text)


if __name__ == "__main__":
    unittest.main()

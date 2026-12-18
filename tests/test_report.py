"""Matching citations in a Word report to files in a case folder."""

from pathlib import Path
import tempfile
import unittest
from zipfile import ZipFile

import pymupdf

from exhibit_builder.annex import report_font
from exhibit_builder.citations import read_list
from exhibit_builder.report_list import batch_plan, choose_file, exhibits, renumber, scan, unjoin


DOCUMENT = (
    '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>'
    '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main">'
    "<w:body>{}</w:body></w:document>"
)


def _paragraph(text: str) -> str:
    """One paragraph whose text is entirely bold, so every bracket is a citation."""
    return f'<w:p><w:r><w:rPr><w:b/></w:rPr><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'


def _report(path: Path, *citations: str) -> Path:
    with ZipFile(path, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
        archive.writestr("word/document.xml", DOCUMENT.format("".join(
            _paragraph(f"Finding ({citation}).") for citation in citations
        )))
    return path


class ReportMatching(unittest.TestCase):
    def setUp(self):
        self._temporary = tempfile.TemporaryDirectory()
        self.case = Path(self._temporary.name).resolve() / "Case"
        self.case.mkdir()
        self.addCleanup(self._temporary.cleanup)

    def _files(self, *names):
        for name in names:
            path = self.case / name
            path.parent.mkdir(parents=True, exist_ok=True)
            path.write_text("evidence", encoding="utf-8")

    def _scan(self, *citations):
        report = _report(self.case.parent / "Report.docx", *citations)
        rows, files, _ = scan(report, self.case)
        return {row.text: row for row in rows}, files

    def test_full_match_wins_over_similar_names(self):
        self._files("Transcript of interview with John.txt", "Transcript of interview with Sarah.txt",
                    "Payment records 2023.txt", "Payment records 2024.txt")
        rows, _ = self._scan("Transcript of interview with John, p. 15", "Payment records 2023, page 4")
        john = rows["(Transcript of interview with John, p. 15)"]
        self.assertEqual(john.file.name, "Transcript of interview with John.txt")
        self.assertEqual(john.strength, "Strong")
        payments = rows["(Payment records 2023, page 4)"]
        self.assertEqual(payments.file.name, "Payment records 2023.txt")
        self.assertEqual(payments.strength, "Strong")

    def test_several_full_matches_are_unclear(self):
        self._files("Transcript of interview with John.txt", "Transcript of interview with Sarah.txt",
                    "Payment records 2023.txt", "Payment records 2024.txt", "Contract.docx", "Contract.pdf")
        rows, _ = self._scan("Transcript of interview, p. 3", "Payment records", "Contract")
        for text, expected in (
            ("(Transcript of interview, p. 3)", {"Transcript of interview with John.txt",
                                                 "Transcript of interview with Sarah.txt"}),
            ("(Payment records)", {"Payment records 2023.txt", "Payment records 2024.txt"}),
            ("(Contract)", {"Contract.docx", "Contract.pdf"}),
        ):
            row = rows[text]
            self.assertIsNone(row.file, text)
            self.assertEqual(row.strength, "Unclear", text)
            self.assertEqual({path.name for path in row.candidates}, expected, text)
            self.assertEqual(row.match_status, "Unclear (2)", text)

    def test_partial_matches_need_a_clear_lead(self):
        self._files("Bank statement March.txt", "Bank letter April.txt", "Witness notes.txt")
        rows, _ = self._scan("Bank statement May", "Bank statement or letter June")
        statement = rows["(Bank statement May)"]
        self.assertEqual(statement.file.name, "Bank statement March.txt")
        self.assertEqual(statement.strength, "Weak")
        unclear = rows["(Bank statement or letter June)"]
        self.assertEqual(unclear.strength, "Unclear")
        self.assertEqual({path.name for path in unclear.candidates},
                         {"Bank statement March.txt", "Bank letter April.txt"})

    def test_app_output_is_ignored(self):
        self._files("Transcript of interview with John.txt", "Transcript of interview with Sarah.txt",
                    "Exhibit list.xlsx", "Exhibit list (2).xlsx", "Converted/Conversion log.txt",
                    "Annex A - List of exhibits.docx", "Annex A - List of exhibits (2).docx")
        with pymupdf.open() as pdf:
            pdf.new_page()
            pdf.set_metadata({"title": "Transcript of interview with John"})
            pdf.save(self.case / "Converted" / "Exhibit 01.pdf")
        rows, files = self._scan("Transcript of interview with John")
        row = rows["(Transcript of interview with John)"]
        self.assertEqual(row.file.name, "Transcript of interview with John.txt")
        self.assertEqual(row.strength, "Strong")
        self.assertEqual({path.name for path in files},
                         {"Transcript of interview with John.txt", "Transcript of interview with Sarah.txt"})

    def test_references_and_shared_numbers(self):
        self._files("Transcript of interview with John.txt", "Payment records 2023.txt")
        rows, _ = self._scan(
            "Transcript of interview with John, p. 15", "Payment records 2023, para 12",
            "Transcript of interview with John, pp. 27-34", "Interview with John",
        )
        transcript = rows["(Transcript of interview with John, p. 15)"]
        self.assertEqual(transcript.references, ("p. 15", "pp. 27-34"))
        self.assertEqual(transcript.number, 1)
        self.assertEqual(rows["(Payment records 2023, para 12)"].number, 2)
        other_wording = rows["(Interview with John)"]
        self.assertEqual(other_wording.file, transcript.file)
        self.assertEqual(other_wording.number, 1)
        self.assertEqual(other_wording.match_status, "Shared · Check")
        ready, missing = batch_plan(list(rows.values()))
        self.assertEqual([name for _, _, name in ready], ["Exhibit 01.pdf", "Exhibit 02.pdf"])
        self.assertEqual(missing, [])

    def test_repeats_join_the_first_citation(self):
        self._files("Transcript of Mr Evans interview.txt", "Email 3 July 2026.txt",
                    "Ms Jones CV 2024.txt", "Transcript of Ms Jones interview.txt")
        rows, _ = self._scan(
            "Transcript of Mr Evans' interview",
            "Email 3 July 2026",
            "see also Transcript of Mr Evans' interview, p.21, in which Mr Evans clarified that it was so",
            "Transcripts of Mr Evans' interview, p.9",
            "Transcript of Mr Evans' interview, p.36, see also Mr Evans 2023 statement and Mr Evans 2025 statement",
            "Transcript of Ms Jones' interview, p.5",
            "see also Transcript of Ms Jones's interview, pp.24-25, confirming the delivery date",
        )
        first = rows["(Transcript of Mr Evans' interview)"]
        exact = rows["(see also Transcript of Mr Evans' interview, p.21, in which Mr Evans clarified that it was so)"]
        plural = rows["(Transcripts of Mr Evans' interview, p.9)"]
        mixed = rows["(Transcript of Mr Evans' interview, p.36, see also Mr Evans 2023 statement and Mr Evans 2025 statement)"]
        jones = rows["(see also Transcript of Ms Jones's interview, pp.24-25, confirming the delivery date)"]
        self.assertEqual(first.match_status, "Strong")
        self.assertEqual(exact.match_status, "Repeat of Exhibit 1")
        self.assertEqual(plural.match_status, "Repeat of Exhibit 1 · Check")
        self.assertEqual(mixed.match_status, "Repeat of Exhibit 1 · Check")
        self.assertEqual(jones.match_status, "Repeat of Exhibit 3")
        for row in (exact, plural, mixed):
            self.assertIs(row.file, first.file)
        found = exhibits(list(rows.values()))
        self.assertEqual([len(exhibit.citations) for exhibit in found], [4, 1, 2])
        self.assertFalse(first.shared)

        ordered = list(rows.values())
        unjoin(mixed)
        renumber(ordered)
        self.assertEqual((mixed.match_status, mixed.file), ("No match", None))
        self.assertEqual(mixed.number, 3)
        self.assertTrue(mixed.not_repeat)
        other = self.case / "Ms Jones CV 2024.txt"
        choose_file(ordered, first, other)
        renumber(ordered)
        self.assertEqual((exact.file, plural.file), (other, other))
        self.assertEqual(exact.match_status, "Repeat of Exhibit 1")
        choose_file(ordered, plural, self.case / "Email 3 July 2026.txt")
        renumber(ordered)
        self.assertEqual((plural.match_status, plural.number), ("Shared · Check", 2))

    def test_repeats_of_a_citation_without_a_file(self):
        self._files("Unrelated.txt")
        rows, _ = self._scan("the 7QX2LMN, p.3", "Unrelated", "7QX2LMN, pp. 890 et seq")
        first, repeat = rows["(the 7QX2LMN, p.3)"], rows["(7QX2LMN, pp. 890 et seq)"]
        self.assertEqual((first.number, repeat.number), (1, 1))
        self.assertEqual(repeat.match_status, "Repeat of Exhibit 1")
        ready, missing = batch_plan(list(rows.values()))
        self.assertEqual(len(missing), 1)
        choose_file(list(rows.values()), first, self.case / "Unrelated.txt")
        self.assertEqual(repeat.file, self.case / "Unrelated.txt")


def _plain(text: str) -> str:
    """A paragraph with no bold, as typed in a Word list."""
    return f'<w:p><w:r><w:t xml:space="preserve">{text}</w:t></w:r></w:p>'


def _word_list(path: Path, body: str) -> Path:
    with ZipFile(path, "w") as archive:
        archive.writestr("[Content_Types].xml", "<Types/>")
        archive.writestr("word/document.xml", DOCUMENT.format(body))
    return path


class CitationLists(unittest.TestCase):
    """Citations typed one per line in Notepad or Word, instead of read from a report."""

    def setUp(self):
        self._temporary = tempfile.TemporaryDirectory()
        self.case = Path(self._temporary.name).resolve() / "Case"
        self.case.mkdir()
        self.addCleanup(self._temporary.cleanup)
        for name in ("Transcript of interview with John.txt", "Transcript of interview with Sarah.txt",
                     "Payment records 2023.txt", "Bank statement May.txt", "J Smith statement.txt"):
            (self.case / name).write_text("evidence", encoding="utf-8")

    def _notepad(self, text: str, encoding: str = "utf-8") -> Path:
        path = self.case.parent / "Citations.txt"
        path.write_bytes(text.encode(encoding))
        return path

    def test_notepad_list_matches_in_list_order(self):
        path = self._notepad("1. Payment records 2023, page 4\n\n"
                             "2) Transcript of interview with John, p. 15\n"
                             "- (Transcript of interview with John, p. 20).\n"
                             "List of citations\n")
        rows, _, _ = scan(path, self.case, as_list=True)
        self.assertEqual([row.text for row in rows], [
            "(Payment records 2023, page 4)", "(Transcript of interview with John, p. 15)",
            "(List of citations)"])
        payments, john, heading = rows
        self.assertEqual((payments.file.name, payments.number), ("Payment records 2023.txt", 1))
        self.assertEqual((john.file.name, john.strength, john.number),
                         ("Transcript of interview with John.txt", "Strong", 2))
        self.assertEqual(john.references, ("p. 15", "p. 20"))
        self.assertEqual((heading.file, heading.strength), (None, "No match"))

    def test_notepad_encodings(self):
        for encoding in ("utf-8-sig", "utf-16", "cp1252"):
            path = self._notepad("Bank statement May – café\r\nJ. Smith statement\r\n", encoding)
            self.assertEqual([source.name for source in read_list(path)],
                             ["Bank statement May – café", "J. Smith statement"], encoding)

    def test_typed_numbers_are_removed_but_initials_kept(self):
        path = self._notepad("(a) Bank statement May\nJ. Smith statement\n(iv) Payment records 2023\n"
                             "2023 accounts\n• Transcript of interview with Sarah")
        self.assertEqual([source.name for source in read_list(path)], [
            "Bank statement May", "J. Smith statement", "Payment records 2023", "2023 accounts",
            "Transcript of interview with Sarah"])

    def test_word_list(self):
        body = (_plain("Citations")
                + _plain("3. Bank statement May, p. 2")
                # Two citations in one paragraph, split by a manual line break.
                + '<w:p><w:r><w:t>Payment records 2023</w:t><w:br/><w:t>J. Smith statement</w:t></w:r></w:p>'
                + '<w:p><w:del><w:r><w:delText>Deleted line</w:delText></w:r></w:del></w:p>'
                + '<w:tbl><w:tr><w:tc>' + _plain("Transcript of interview with Sarah") + '</w:tc></w:tr></w:tbl>')
        path = _word_list(self.case.parent / "Citations.docx", body)
        rows, _, _ = scan(path, self.case, as_list=True)
        self.assertEqual([(row.text, row.file and row.file.name) for row in rows], [
            ("(Citations)", None),
            ("(Bank statement May, p. 2)", "Bank statement May.txt"),
            ("(Payment records 2023)", "Payment records 2023.txt"),
            ("(J. Smith statement)", "J Smith statement.txt"),
            ("(Transcript of interview with Sarah)", "Transcript of interview with Sarah.txt")])

    def test_a_word_list_needs_no_bold(self):
        path = _word_list(self.case.parent / "Citations.docx", _plain("Bank statement May"))
        with self.assertRaisesRegex(ValueError, "No bold citations"):
            scan(path, self.case)
        rows, _, _ = scan(path, self.case, as_list=True)
        self.assertEqual(rows[0].file.name, "Bank statement May.txt")

    def test_the_list_in_the_case_folder_is_not_an_exhibit(self):
        path = self.case / "Bank statement May list.txt"
        path.write_text("Bank statement May", encoding="utf-8")
        rows, files, _ = scan(path, self.case, as_list=True)
        self.assertNotIn(path, files)
        self.assertEqual(rows[0].file.name, "Bank statement May.txt")

    def test_unusable_lists(self):
        with self.assertRaisesRegex(ValueError, "Notepad"):
            scan(self._notepad("Bank statement May").with_suffix(".pdf"), self.case, as_list=True)
        with self.assertRaisesRegex(ValueError, "Word .docx report"):
            scan(self._notepad("Bank statement May"), self.case)
        with self.assertRaisesRegex(ValueError, "No citations were found"):
            scan(self._notepad("\n  \n"), self.case, as_list=True)
        broken = self.case.parent / "Broken.docx"
        broken.write_text("not a Word file", encoding="utf-8")
        with self.assertRaisesRegex(ValueError, "could not be read"):
            scan(broken, self.case, as_list=True)

    def test_annex_uses_the_default_font_for_a_notepad_list(self):
        self.assertEqual(report_font(self._notepad("Bank statement May")), ("Calibri", 22))


if __name__ == "__main__":
    unittest.main()

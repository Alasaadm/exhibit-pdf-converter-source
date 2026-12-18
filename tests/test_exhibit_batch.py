"""Check the link between the report review and the batch of exhibits."""

from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic, sleep
import tkinter as tk
import unittest
from unittest.mock import patch

from pypdf import PdfWriter

from zipfile import ZipFile

from exhibit_builder.annex import ANNEX_NAME
from exhibit_builder.gui import READING, ExhibitApp
from exhibit_builder.locations import SyncFolders
from exhibit_builder.report_list import Citation, exhibits, reorder
from exhibit_builder.report_view import NOT_REPEAT, ReportState, ReportView


def _order(rows):
    return [exhibit.file.stem if exhibit.file else exhibit.text for exhibit in exhibits(rows)]


class ReorderChecks(unittest.TestCase):
    def setUp(self):
        self.files = {name: Path(f"C:/Case/{name}.pdf") for name in ("A", "B", "C")}

    def _row(self, text, name=None, include=True):
        return Citation(text, self.files.get(name), "Strong" if name else "No match", include=include)

    def _move(self, rows, names):
        groups = {exhibit.file.stem if exhibit.file else exhibit.text: exhibit.citations
                  for exhibit in exhibits(rows)}
        return reorder(rows, [groups[name] for name in names])

    def test_order_follows_the_batch(self):
        rows = [self._row("(A)", "A"), self._row("(Missing)"), self._row("(B)", "B"), self._row("(C)", "C")]
        moved = self._move(rows, ["C", "(Missing)", "A", "B"])
        self.assertEqual(_order(moved), ["C", "(Missing)", "A", "B"])
        self.assertEqual([row.number for row in moved if row.text == "(C)"], [1])

    def test_later_mentions_never_take_a_new_number(self):
        rows = [self._row("(A)", "A"), self._row("(A again)", "A"), self._row("(B)", "B"),
                self._row("(skipped)", "C", include=False), self._row("(C)", "C")]
        for names in (["B", "C", "A"], ["C", "A", "B"], ["C", "B", "A"]):
            moved = self._move(rows, names)
            self.assertEqual(_order(moved), names)
            self.assertEqual(len(moved), 5)
            numbers = {row.text: row.number for row in moved if row.include}
            self.assertEqual(numbers["(A)"], numbers["(A again)"])
            self.assertEqual(numbers["(skipped)"] if "(skipped)" in numbers else None, None)
            self.assertLess(moved.index(next(r for r in moved if r.text == "(A)")),
                            moved.index(next(r for r in moved if r.text == "(A again)")))


class CitationListPicker(unittest.TestCase):
    """Choosing a list typed in Notepad or Word instead of a report."""

    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(f"Windows Tk desktop session required: {error}")
        self.root.withdraw()
        for target in ("exhibit_builder.gui.discover_sync_folders", "exhibit_builder.report_view.discover_sync_folders"):
            patcher = patch(target, return_value=SyncFolders())
            patcher.start()
            self.addCleanup(patcher.stop)
        self.app = ExhibitApp(self.root)
        self.addCleanup(self.root.destroy)
        self.addCleanup(self.root.update)
        folder = TemporaryDirectory(prefix="exhibit-list-test-")
        self.addCleanup(folder.cleanup)
        self.case = Path(folder.name).absolute() / "Case"
        self.case.mkdir()
        (self.case / "Contract.pdf").write_bytes(b"%PDF-1.4")
        self.list = self.case.parent / "Citations.txt"
        self.list.write_text("1. Contract, p. 2\n2. Annual report\n", encoding="utf-8")

    def test_a_list_is_read_and_remembered(self):
        self.app.show_report()
        view = self.app.report_view
        self.assertEqual(view.source_label.cget("text"), "Word report")
        view.as_list.set(True)
        view._source_changed()
        self.assertEqual(view.source_label.cget("text"), "Citation list")
        self.assertIn("one citation per line", view.hint.cget("text"))
        view.report.set(str(self.list))
        view.folder.set(str(self.case))
        view.start()
        deadline = monotonic() + 10
        while self.app.busy and monotonic() < deadline:
            self.root.update()
            sleep(0.02)
        self.assertEqual([(row.text, row.file) for row in view.rows], [
            ("(Contract, p. 2)", self.case / "Contract.pdf"), ("(Annual report)", None)])
        self.assertTrue(self.app.report_state.as_list)
        # Coming back to the screen shows the same choice.
        self.app.show_report()
        self.assertTrue(self.app.report_view.as_list.get())
        self.assertEqual(self.app.report_view.source_label.cget("text"), "Citation list")


class BatchChecks(unittest.TestCase):
    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(f"Windows Tk desktop session required: {error}")
        self.root.withdraw()
        for target in ("exhibit_builder.gui.discover_sync_folders", "exhibit_builder.report_view.discover_sync_folders"):
            patcher = patch(target, return_value=SyncFolders())
            patcher.start()
            self.addCleanup(patcher.stop)
        self.app = ExhibitApp(self.root)
        self.addCleanup(self.root.destroy)
        self.addCleanup(self.root.update)  # Runs first: lets pending idle work finish.
        folder = TemporaryDirectory(prefix="exhibit-batch-test-")
        self.addCleanup(folder.cleanup)
        self.case = Path(folder.name).absolute()
        self.files = []
        for name in ("Contract", "Email", "Workplan"):
            path = self.case / f"{name}.pdf"
            writer = PdfWriter()
            writer.add_blank_page(width=612, height=792)
            writer.write(path)
            self.files.append(path)
        contract, email, workplan = self.files
        self.citations = [
            Citation("(Contract, p. 2)", contract, "Strong", references=("p. 2",)),
            Citation("(Annual report)", None, "No match", references=("p. 5",)),
            Citation("(Email)", email, "Strong"),
            Citation("(Contract, p. 9)", contract, "Weak", references=("p. 9",)),
            Citation("(Interview)", None, "Unclear", candidates=(contract, email)),
            Citation("(Workplan)", workplan, "Strong"),
        ]
        self.app.report_state = ReportState(self.case / "Report.docx", self.case, self.citations, self.files, 0)
        self.app.load_exhibits(exhibits(self.citations), self.case)

    def _names(self):
        return [(row.heading.get(), row.name.get(), row.status.get()) for row in self.app.rows]

    def test_missing_exhibits_are_shown_greyed_out(self):
        self.assertEqual(self._names(), [
            ("Exhibit 1", "Exhibit 01.pdf", "Pending"),
            ("Exhibit 2", "Exhibit 02.pdf", "No file"),
            ("Exhibit 3", "Exhibit 03.pdf", "Pending"),
            ("Exhibit 4", "Exhibit 04.pdf", "Unclear match"),
            ("Exhibit 5", "Exhibit 05.pdf", "Pending"),
        ])
        self.assertEqual(self.app.rows[0].exhibit.text, "(Contract, p. 2); (Contract, p. 9)")
        citation = self.app.table_body.grid_slaves(row=2, column=1)[0]
        self.assertEqual(citation.cget("text"), "(Annual report)")
        # Rows are striped, so the greyed-out style carries the row's band: Table.Missing or Stripe.Missing.
        self.assertTrue(str(citation.cget("style")).endswith(".Missing.TLabel"))
        output = self.app.table_body.grid_slaves(row=2, column=4)[0]
        self.assertFalse(output.instate(["disabled"]))
        chooser = self.app.table_body.grid_slaves(row=2, column=2)[0]
        self.assertEqual(chooser.winfo_class(), "TCombobox")
        self.assertEqual(chooser.get(), "Choose a file…")
        unclear = self.app.table_body.grid_slaves(row=4, column=2)[0]
        unclear.configure(postcommand="")
        self.assertEqual(list(unclear.cget("values"))[:2], ["Contract.pdf", "Email.pdf"])

    def test_choosing_a_file_in_the_batch(self):
        app = self.app
        app.rows[1].heading.set("Annual report 2024")
        chooser = app.table_body.grid_slaves(row=2, column=2)[0]
        chooser.set("Workplan.pdf")
        chooser.event_generate("<<ComboboxSelected>>")
        # The report now points at the workplan twice, so the two share Exhibit 2.
        self.assertEqual(self.citations[1].file, self.files[2])
        self.assertEqual(self.citations[1].strength, "Manual")
        self.assertEqual(self._names(), [
            ("Exhibit 1", "Exhibit 01.pdf", "Pending"),
            ("Annual report 2024", "Exhibit 02.pdf", "Pending"),
            ("Exhibit 3", "Exhibit 03.pdf", "Pending"),
            ("Exhibit 4", "Exhibit 04.pdf", "Unclear match"),
        ])
        self.assertEqual(app.rows[1].exhibit.text, "(Annual report); (Workplan)")
        self.assertIn("now uses Workplan.pdf", app.result_text.get("1.0", "end"))
        chooser = app.table_body.grid_slaves(row=4, column=2)[0]
        chooser.set("Email.pdf")
        chooser.event_generate("<<ComboboxSelected>>")
        self.assertEqual([status for _, _, status in self._names()], ["Pending"] * 3)

    def test_moving_renumbers_and_keeps_typed_names(self):
        app = self.app
        app.rows[2].heading.set("Email from the director")
        app.rows[4].selected.set(True)
        app._move_checked(-1)
        app._move_checked(-1)
        self.assertEqual(self._names(), [
            ("Exhibit 1", "Exhibit 01.pdf", "Pending"),
            ("Exhibit 2", "Exhibit 02.pdf", "No file"),
            ("Exhibit 3", "Exhibit 03.pdf", "Pending"),
            ("Email from the director", "Exhibit 04.pdf", "Pending"),
            ("Exhibit 5", "Exhibit 05.pdf", "Unclear match"),
        ])
        self.assertEqual(app.rows[2].source, self.files[2])
        numbers = {row.text: row.number for row in self.citations}
        self.assertEqual(numbers["(Workplan)"], 3)
        self.assertEqual(numbers["(Contract, p. 9)"], 1)

        app._back_to_report()
        view = app.report_view
        self.assertIsInstance(view, ReportView)
        self.assertIs(view.rows, self.citations)
        self.assertEqual([w[2].cget("text") for w in view.widgets], ["1", "2", "3", "1", "4", "5"])
        with patch("exhibit_builder.report_view.ask_list", return_value=True) as asked:
            view._send()
        self.assertEqual(len(asked.call_args.args[3]), 2)
        self.assertTrue(app.exhibit_mode)
        self.assertEqual(self._names()[2:4], [
            ("Exhibit 3", "Exhibit 03.pdf", "Pending"),
            ("Email from the director", "Exhibit 04.pdf", "Pending"),
        ])

    def test_remove_unticks_the_citation_and_closes_the_gap(self):
        app = self.app
        app._remove_rows({app.rows[1]})
        self.assertFalse(self.citations[1].include)
        self.assertEqual([name for name, _, _ in self._names()], [f"Exhibit {n}" for n in range(1, 5)])

    def test_convert_all_skips_missing_exhibits(self):
        app = self.app
        app.convert_button.invoke()
        deadline = monotonic() + 60
        while app.busy and monotonic() < deadline:
            self.root.update()
            sleep(0.02)
        self.assertFalse(app.busy)
        output = self.case / "Converted"
        self.assertEqual(sorted(p.name for p in output.glob("*.pdf")),
                         ["Exhibit 01.pdf", "Exhibit 03.pdf", "Exhibit 05.pdf"])
        self.assertEqual([status for _, _, status in self._names()],
                         ["Saved", "No file", "Saved", "Unclear match", "Saved"])
        with ZipFile(output / ANNEX_NAME) as annex:
            document = annex.read("word/document.xml").decode()
        for text in ("ANNEX A: LIST OF EXHIBITS", "Contract.", "Annual report.", "Interview.", "Workplan."):
            self.assertIn(text, document)
        # Exhibits without a file keep their numbers but are marked, so the annex never implies a PDF.
        self.assertEqual(document.count("[File not available]"), 2)
        summary = app.result_text.get("1.0", "end")
        self.assertIn(ANNEX_NAME, summary)
        self.assertIn("Annex A check: 5 exhibits listed, 3 converted, 2 without a file.", summary)
        self.assertIn("2 [File not available], 4 [File not available]", summary)

    def _add_files(self, names, answer):
        paths = []
        for name in names:
            path = self.case / "Extra" / name
            path.parent.mkdir(exist_ok=True)
            writer = PdfWriter()
            writer.add_blank_page(width=612, height=792)
            writer.write(path)
            paths.append(path)
        with patch("exhibit_builder.gui.ask_extra_files", return_value=answer) as asked:
            self.app._set_sources(paths, self.case / "Converted")
        self.assertEqual(asked.call_args.args[1:], (len(names), 6))
        return paths

    def test_files_added_to_a_report_batch_can_become_exhibits(self):
        app = self.app
        survey, photo = self._add_files(["Survey.pdf", "Photo.pdf"], "exhibits")
        self.assertEqual(self._names()[5:], [("Exhibit 6", "Exhibit 06.pdf", "Pending"),
                                             ("Exhibit 7", "Exhibit 07.pdf", "Pending")])
        self.assertEqual([row.source for row in app.rows[5:]], [survey, photo])
        # The review behind the batch numbers them too, so Annex A and the exhibit list include them.
        self.assertEqual([row.file for row in app.report_state.rows[-2:]], [survey, photo])
        self.assertEqual([row.match_status for row in app.report_state.rows[-2:]], ["Added", "Added"])
        self._wait_for_descriptions()
        self.assertEqual(app._annex_entries()[5:], [(6, "Survey."), (7, "Photo.")])
        self.assertEqual(app.rows[5].check.get(), "Check")
        self.assertIn("Exhibits 6 to 7", app.result_text.get("1.0", "end"))
        self.assertEqual(app._annex_plan().left_out, ())

    def test_files_added_to_a_report_batch_can_stay_out_of_the_annex(self):
        app = self.app
        (survey,) = self._add_files(["Survey.pdf"], "plain")
        self.assertIsNone(app.rows[-1].exhibit)
        citation = app.table_body.grid_slaves(row=len(app.rows), column=1)[0]
        self.assertEqual(citation.cget("text"), "Not in Annex A")
        self.assertIn("1 not in Annex A", app.summary_line.cget("text"))
        plan = app._annex_plan()
        self.assertEqual(plan.left_out, ("Survey.pdf",))
        self.assertEqual(len(plan.entries), 5)
        check, attention = plan.check(set(), set())
        self.assertTrue(attention)
        self.assertIn("Not in Annex A: Survey.pdf.", check)
        # Saving the annex asks first, because the PDFs and the annex would not match.
        with patch("exhibit_builder.gui.messagebox.askokcancel", return_value=False) as asked:
            app.annex_button.invoke()
        self.assertIn("Not in Annex A: Survey.pdf", asked.call_args.args[1])
        self.assertFalse((self.case / "Converted" / ANNEX_NAME).exists())
        # The file stays in the batch after a visit to the review.
        app.rows[-1].heading.set("Survey")
        app._back_to_report()
        with patch("exhibit_builder.report_view.ask_list", return_value=True):
            app.report_view._send()
        self.assertEqual((app.rows[-1].source, app.rows[-1].heading.get()), (survey, "Survey"))
        self.assertIsNone(app.rows[-1].exhibit)

    def test_adding_files_to_a_report_batch_can_be_cancelled(self):
        self._add_files(["Survey.pdf"], None)
        self.assertEqual(len(self.app.rows), 5)
        self.assertIn("No files were added.", self.app.result_text.get("1.0", "end"))

    def test_report_batch_fits_the_window(self):
        # A report batch used to be wider than the window, hiding the status and cutting descriptions.
        self.root.update_idletasks()
        self.assertLess(self.app.table_body.winfo_reqwidth(), 935 * self.app.scale)

    def _wait_for_descriptions(self):
        deadline = monotonic() + 20
        while self.app.description_jobs and monotonic() < deadline:
            self.root.update()
            sleep(0.02)
        self.assertFalse(self.app.description_jobs)

    def test_descriptions_follow_the_rows(self):
        app = self.app
        self._wait_for_descriptions()
        self.assertEqual([row.description.get() for row in app.rows],
                         ["Contract.", "Annual report.", "Email.", "Interview.", "Workplan."])
        # Two page references to the contract are one wording; exhibits without a file need checking.
        self.assertEqual([row.check.get() for row in app.rows], ["", "Check", "", "Check", ""])
        self.assertIn("No file", app.rows[1].check_reason)
        self.assertNotIn(READING, [row.description.get() for row in app.rows])
        app.rows[0].description.set("Signed contract, 2 March 2024.")
        self.assertEqual(app.rows[0].check.get(), "")
        app.rows[0].selected.set(True)
        app._move_checked(1)
        self.assertEqual(app.rows[1].description.get(), "Signed contract, 2 March 2024.")
        self.assertEqual(app._annex_entries()[:2], [(1, "Annual report."), (2, "Signed contract, 2 March 2024.")])
        look = app._row_look(app.rows[1])
        self.assertIn(("Suggested description", "Contract."), look[2])
        app._back_to_report()
        with patch("exhibit_builder.report_view.ask_list", return_value=True):
            app.report_view._send()
        self._wait_for_descriptions()
        self.assertEqual(app.rows[1].description.get(), "Signed contract, 2 March 2024.")
        self.assertEqual(app.rows[0].description.get(), "Annual report.")

    def test_repeats_can_be_unjoined_in_the_review(self):
        app = self.app
        repeat = Citation("(see also Email, p. 3, in which it is confirmed)", self.files[1], "Repeat")
        repeat.repeat_of, repeat.own_match = self.citations[2], (None, "No match", ())
        self.citations.insert(3, repeat)
        app.load_exhibits(exhibits(self.citations), self.case)
        self.assertEqual(app.rows[2].exhibit.text, "(Email); (see also Email, p. 3, in which it is confirmed)")
        app._back_to_report()
        view = app.report_view
        self.assertEqual(view.widgets[3][7].cget("text"), "Repeat of Exhibit 3")
        self.assertIn("1 repeat", view.status.get())
        combo = view.widgets[3][6]
        view._file_options(repeat, combo)
        self.assertEqual(combo.cget("values")[0], NOT_REPEAT)
        combo.set(NOT_REPEAT)
        combo.event_generate("<<ComboboxSelected>>")
        self.assertIsNone(repeat.repeat_of)
        self.assertEqual(view.widgets[3][7].cget("text"), "No match")
        self.assertEqual(combo.get(), "No file")
        self.assertEqual([w[2].cget("text") for w in view.widgets], ["1", "2", "3", "4", "1", "5", "6"])

    def test_add_citation_by_hand(self):
        app = self.app
        app._back_to_report()
        view = app.report_view
        view._activate(view.rows[2])
        view._add_citation()
        window = next(w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel))
        entries = [w for w in window.winfo_children()[0].winfo_children() if w.winfo_class() == "TEntry"]
        combo = next(w for w in window.winfo_children()[0].winfo_children() if w.winfo_class() == "TCombobox")
        entries[0].insert(0, "Payment schedule")
        entries[1].insert(0, "p. 4")
        combo.set("Workplan.pdf")
        next(w for w in window.winfo_children()[0].winfo_children()[-1].winfo_children()
             if w.cget("text") == "Add").invoke()
        added = view.rows[3]
        self.assertEqual((added.text, added.file, added.strength, added.references),
                         ("(Payment schedule)", self.files[2], "Manual", ("p. 4",)))
        self.assertEqual(view.selected.get(), 3)
        self.assertEqual(added.number, 4)


if __name__ == "__main__":
    unittest.main()

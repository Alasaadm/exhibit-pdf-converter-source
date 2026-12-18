"""Check the friendlier window: remembered choices, dropped files, hints, the finished panel and samples."""

import json
from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic, sleep
import tkinter as tk
from types import SimpleNamespace
import unittest
from unittest.mock import patch

from pypdf import PdfWriter

from exhibit_builder.annex import ANNEX_NAME
from exhibit_builder.gui import ExhibitApp, advice
from exhibit_builder.locations import SyncFolders
from exhibit_builder.report_list import Citation, exhibits, renumber
from exhibit_builder.report_view import ReportState
from exhibit_builder.samples import make_samples
from exhibit_builder.settings import Settings
from exhibit_builder.theme import file_tag


STATUS = 5


class SettingsChecks(unittest.TestCase):
    def test_choices_round_trip_and_bad_files_fall_back_to_defaults(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "Exhibit PDF Converter" / "settings.json"
            self.assertEqual(Settings.load(path), Settings())
            settings = Settings.load(path)
            settings.annex = False
            settings.excel["include_hidden_rows"] = False
            settings.numbering_first = "Exhibit 01"
            settings.save()
            again = Settings.load(path)
            self.assertFalse(again.annex)
            self.assertFalse(again.excel["include_hidden_rows"])
            self.assertTrue(again.excel["include_hidden_sheets"])
            self.assertEqual(again.numbering_first, "Exhibit 01")
            path.write_text(json.dumps({"annex": "yes", "excel": {"unknown": False}, "numbering_first": 5}),
                            encoding="utf-8")
            self.assertEqual(Settings.load(path), Settings())
            path.write_text("not json", encoding="utf-8")
            self.assertEqual(Settings.load(path), Settings())
            Settings().save()  # A Settings without a path is never written.

    def test_advice_and_file_tags(self):
        self.assertIn("without a password", advice("This PDF is password-protected or encrypted."))
        self.assertIn("libreoffice.org", advice("LibreOffice was not found. Install it or set EXHIBIT_SOFFICE."))
        self.assertEqual(advice("Something unexpected"), "")
        self.assertEqual(file_tag(Path("a.MSG"))[0], "MAIL")
        self.assertEqual(file_tag(Path("b.xlsx"))[0], "XLS")
        self.assertEqual(file_tag(None)[0], "NONE")


class WindowChecks(unittest.TestCase):
    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(f"Windows Tk desktop session required: {error}")
        self.root.withdraw()
        discovery = patch("exhibit_builder.gui.discover_sync_folders", return_value=SyncFolders())
        discovery.start()
        self.addCleanup(discovery.stop)
        folder = TemporaryDirectory(prefix="exhibit-look-test-")
        self.addCleanup(folder.cleanup)
        self.folder = Path(folder.name).absolute()
        self.settings_path = self.folder / "settings" / "settings.json"
        self.app = ExhibitApp(self.root, Settings.load(self.settings_path))
        self.addCleanup(self.root.destroy)

    def _pdf(self, name):
        path = self.folder / name
        path.parent.mkdir(parents=True, exist_ok=True)
        writer = PdfWriter()
        writer.add_blank_page(width=612, height=792)
        writer.write(path)
        return path

    def _wait(self):
        deadline = monotonic() + 30
        while self.app.busy and monotonic() < deadline:
            self.root.update()
            sleep(0.02)
        self.assertFalse(self.app.busy)

    def test_tab_changes_preserve_prepared_rows(self):
        app = self.app
        source = self._pdf("Contract.pdf")
        app.navigate(1)
        app._set_sources([source], self.folder)
        app.rows[0].heading.set("Exhibit 7")
        app.rows[0].name.set("Contract copy.pdf")
        app.rows[0].description.set("Signed copy")
        app.navigate(2)
        app._set_sources([self._pdf("Memo.pdf"), source], self.folder)
        app.rows[1].selected.set(True)
        app.rows[1].heading.set("Exhibit 2")
        app.navigate(0)
        app.navigate(1)
        row = app.rows[0]
        self.assertEqual((row.heading.get(), row.name.get(), row.description.get()),
                         ("Exhibit 7", "Contract copy.pdf", "Signed copy"))
        app.navigate(2)
        self.assertEqual(len(app.rows), 2)
        self.assertTrue(app.rows[1].selected.get())
        self.assertEqual(app.rows[1].heading.get(), "Exhibit 2")

    def test_first_page_preview_leaves_only_the_original(self):
        source = self._pdf("Original.pdf")
        original = source.read_bytes()
        self.app.navigate(1)
        self.app._set_sources([source], self.folder)
        self.app.rows[0].heading.set("Exhibit 1")
        proof = self.app.proof
        proof.start()
        self._wait()
        self.assertIsNotNone(proof.image, proof.error)
        self.assertEqual(proof.pages, 1)
        self.assertEqual(source.read_bytes(), original)
        self.assertEqual(list(self.folder.glob("*.pdf")), [source])
        self.app.rows[0].heading.set("Exhibit 2")
        self.assertIsNone(proof.image)

    @patch("exhibit_builder.report_view.discover_sync_folders", return_value=SyncFolders())
    def test_filters_keep_all_exhibits_and_their_numbers(self, _discovery):
        source = self._pdf("Agreement.pdf")
        rows = [Citation("(Agreement)", source, "Strong"), Citation("(Receipt)", None, "No match"),
                Citation("(Transcript)", None, "Unclear", candidates=(source,))]
        self.app.report_state = ReportState(self.folder / "Report.docx", self.folder, rows, [source], 0)
        self.app.navigate(3)
        view = self.app.report_view
        self.root.update_idletasks()
        for index, visible in ((2, [2]), (3, [1]), (0, [0, 1, 2])):
            view._filter(index)
            self.assertEqual([i for i, widgets in enumerate(view.widgets) if widgets[0].grid_info()], visible)
            self.assertEqual([row.number for row in rows], [1, 2, 3])

    def test_moving_and_removing_rows_reuses_their_widgets(self):
        # Rebuilding every row on each move made a long batch slow. Moved rows keep their widgets,
        # take the stripe of their new line, and Tab follows the new order.
        app = self.app
        app.navigate(2)
        app._set_sources([self._pdf(f"File {i}.pdf") for i in range(4)], self.folder)
        first, second = app.rows[0], app.rows[1]
        cells = app.table_rows[first]
        description = cells.description
        second.selected.set(True)
        app._move_checked(-1)
        self.assertEqual(app.rows[:2], [second, first])
        self.assertIs(app.table_rows[first], cells)
        self.assertIs(cells.description, description)
        self.assertEqual(int(description.grid_info()["row"]), 2)
        self.assertEqual(str(description.cget("background")), "#f8fbfd")  # Even lines are striped.
        self.assertEqual(str(cells.check.cget("style")), "Stripe.TCheckbutton")
        order = [w for w in app.table_body.winfo_children() if w in app.row_widgets]
        self.assertLess(order.index(app.table_rows[second].check), order.index(cells.check))
        app._remove_rows({second})
        self.assertIs(app.table_rows[first], cells)
        self.assertNotIn(second, app.table_rows)
        self.assertEqual(int(description.grid_info()["row"]), 1)
        self.assertEqual(str(cells.check.cget("style")), "Table.TCheckbutton")
        self.assertEqual(len(app.row_widgets), 3 * 7)

    def _search(self, text):
        self.app.search_text.set(text)
        self.app._apply_search()  # The box waits for typing to pause; apply it straight away here.

    def _shown(self):
        return [row for row in self.app.rows if self.app.table_rows[row].index is not None]

    def test_search_shows_matching_rows_without_changing_the_list(self):
        app = self.app
        app.navigate(2)
        names = ("Invoice - March.pdf", "Invoice - April.pdf", "Contract.pdf", "Memo.pdf")
        app._set_sources([self._pdf(name) for name in names], self.folder)
        rows = list(app.rows)
        rows[2].description.set("Signed in March")
        self.assertFalse(app.search_bar.grid_info() == {})
        self._search("MARCH")
        self.assertEqual(self._shown(), [rows[0], rows[2]])
        self.assertEqual(app.search_count.cget("text"), "Showing 2 of 4")
        # The rows on show take consecutive, striped lines.
        self.assertEqual([app.table_rows[row].index for row in self._shown()], [1, 2])
        self.assertEqual(str(app.table_rows[rows[2]].check.cget("style")), "Stripe.TCheckbutton")
        self._search("invoice march")  # Every word must match.
        self.assertEqual(self._shown(), [rows[0]])
        self.assertEqual(app.rows, rows)  # The list and its order never change.
        self._search("nothing like this")
        self.assertEqual(self._shown(), [])
        self.assertIn("No rows match", app.search_count.cget("text"))
        app._clear_search()
        self.assertEqual(self._shown(), rows)
        self.assertEqual(app.search_count.cget("text"), "")
        self.assertEqual([app.table_rows[row].index for row in rows], [1, 2, 3, 4])

    def test_buttons_while_searching(self):
        app = self.app
        app.navigate(2)
        app._set_sources([self._pdf(f"{name}.pdf") for name in ("Alpha", "Beta", "Alpha two", "Gamma")],
                         self.folder)
        rows = list(app.rows)
        rows[1].selected.set(True)  # Ticked before searching, then hidden by it.
        self._search("alpha")
        self.assertEqual(app.source_text.get(), "1 of 4 selected (1 hidden)")
        self.assertEqual(app.search_count.cget("text"), "Showing 2 of 4  ·  1 ticked row hidden")
        app.select_all.set(True)
        app._toggle_all()  # Select all ticks only the rows on show.
        self.assertEqual([row.selected.get() for row in rows], [True, True, True, False])
        self.assertTrue(app.select_all.get())
        # Moving past hidden rows would be confusing: buttons, Alt+Up and dragging all wait.
        self.assertTrue(app.move_up.instate(["disabled"]))
        app._move_checked(-1)
        app._start_drag(SimpleNamespace(y_root=0), 2)
        self.assertIsNone(app.drag_index)
        self.assertEqual(app.rows, rows)
        # Remove acts on every ticked row, hidden ones included, as the count said.
        self.assertTrue(app.remove_selected.instate(["!disabled"]))
        # Annex A still lists every file.
        self.assertEqual(len(app._annex_entries()), 4)
        # Adding files clears the search so they are on show.
        app._set_sources([self._pdf("Delta.pdf")], self.folder)
        self.assertEqual(app.search_text.get(), "")
        self.assertEqual(len(self._shown()), 5)
        self.assertFalse(app.search_active)

    def test_ctrl_f_and_escape(self):
        app = self.app
        self.root.geometry("+-4000+-4000")
        self.root.deiconify()
        app.navigate(2)
        app._set_sources([self._pdf("Alpha.pdf"), self._pdf("Beta.pdf")], self.folder)
        self.root.update()
        app.table_rows[app.rows[0]].description.focus_force()
        self.root.update()
        app.table_rows[app.rows[0]].description.event_generate("<Control-f>")
        self.root.update()
        self.assertIs(self.root.focus_get(), app.search_entry)
        self._search("beta")
        self.assertEqual(len(self._shown()), 1)
        app.search_entry.event_generate("<Escape>")
        self.root.update()
        self.assertEqual(app.search_text.get(), "")
        self.assertEqual(len(self._shown()), 2)

    def test_search_matches_citations_in_a_report_batch(self):
        source = self._pdf("Scan 001.pdf")
        rows = [Citation("(Harbour master letter)", source, "Strong"), Citation("(Receipt)", None, "No match")]
        app = self.app
        renumber(rows)
        app.report_state = ReportState(self.folder / "Report.docx", self.folder, rows, [source], 0)
        app.load_exhibits(exhibits(rows), self.folder)
        self._search("harbour")
        self.assertEqual([row.source for row in self._shown()], [source])
        self._search("receipt")
        self.assertEqual([row.source for row in self._shown()], [None])

    def test_wheel_over_a_description_scrolls_the_batch(self):
        self.root.geometry("1150x700+-4000+-4000")
        self.root.deiconify()
        app = self.app
        app.navigate(2)
        app._set_sources([self._pdf(f"File {i}.pdf") for i in range(30)], self.folder)
        self.root.update()
        description = app.table_rows[app.rows[0]].description
        x, y = description.winfo_rootx() + 5, description.winfo_rooty() + 5
        self.assertIs(self.root.winfo_containing(x, y), description)
        description.event_generate("<MouseWheel>", delta=-120, x=5, y=5, rootx=x, rooty=y)
        self.root.update()
        self.assertGreater(app.table_canvas.yview()[0], 0)

    def test_descriptions_stay_on_one_line(self):
        app = self.app
        app.navigate(2)
        app._set_sources([self._pdf("Memo.pdf")], self.folder)
        row = app.rows[0]
        description = app.table_rows[row].description
        row.description.set("Signed memo")
        description.focus_force()
        description.mark_set("insert", "end-1c")
        description.event_generate("<Return>")
        self.root.update()
        self.assertEqual(row.description.get(), "Signed memo")
        description.insert("end", "\nsecond line")
        self.root.update()
        self.assertEqual(row.description.get(), "Signed memo second line")

    def test_footer_keeps_its_divider_above_it_on_a_short_window(self):
        app, shell = self.app, self.app.shell
        for height in (500, 900):
            app._compact_shell(SimpleNamespace(widget=shell, height=height * app.scale))
        slaves = shell.pack_slaves()
        self.assertLess(slaves.index(app.footer), slaves.index(app.footer_line))

    def test_home_cards_keep_their_size_when_hovered(self):
        # Hovering used to resize the cards, which moved them under the pointer and flickered.
        # Tk only delivers Enter and Leave to a shown window, so show it away from the pointer.
        self.root.geometry("+-4000+-4000")
        self.root.deiconify()
        self.root.update()
        cards = self.app.home_cards
        sizes = [(card.winfo_reqwidth(), card.winfo_reqheight()) for card in cards]
        body = cards[0].master
        width = body.winfo_reqwidth()
        label = cards[1].winfo_children()[-1].winfo_children()[0]
        for _ in range(3):
            label.event_generate("<Enter>")
            self.root.update()
            self.assertTrue(cards[1].hovered)
            self.assertEqual(str(label.cget("background")).lower(), "#e6f1fb")
            label.event_generate("<Leave>")
            self.root.update()
            self.assertFalse(cards[1].hovered)
            self.assertEqual(str(label.cget("background")), "white")
            self.assertEqual([(card.winfo_reqwidth(), card.winfo_reqheight()) for card in cards], sizes)
            self.assertEqual(body.winfo_reqwidth(), width)

    def test_annex_numbers_follow_the_labels_and_mismatches_are_flagged(self):
        app = self.app
        app.show_conversion(True)
        app._set_sources([self._pdf(f"{name}.pdf") for name in ("A", "B", "C")], self.folder / "Converted")
        # Names from Number files starting at Annex 010: the annex starts at 10 too.
        for row, number in zip(app.rows, (10, 11, 12)):
            row.set_numbered_name(f"Annex {number:03d}.pdf", False)
        self.assertEqual([number for number, _ in app._annex_entries()], [10, 11, 12])
        self.assertEqual(app._annex_plan().mismatches, ())
        # A header typed by hand that breaks the run: the annex numbers by position and says so.
        app.rows[1].heading.set("Exhibit 15")
        self.assertEqual([number for number, _ in app._annex_entries()], [1, 2, 3])
        plan = app._annex_plan()
        self.assertEqual(len(plan.mismatches), 3)
        self.assertEqual(plan.lines({0})[0][2], "File not converted")
        with patch("exhibit_builder.gui.messagebox.askokcancel", return_value=True) as asked:
            app.annex_button.invoke()
        self.assertIn("entry 2 in Annex A is the PDF labelled Exhibit 15", asked.call_args.args[1])
        self.assertTrue((self.folder / "Converted" / ANNEX_NAME).is_file())
        self.assertIn("Annex A check: 3 exhibits listed, 3 not converted yet.", app.result_text.get("1.0", "end"))

    def test_choices_are_remembered_for_the_next_session(self):
        app = self.app
        app.show_conversion(True)
        app._set_sources([self._pdf("A.pdf"), self._pdf("B.pdf")], self.folder / "Converted")
        app.annex_option.invoke()
        app.excel_options["include_hidden_columns"].set(False)
        app._numbering_applied("Tab 1", True)
        stored = Settings.load(self.settings_path)
        self.assertFalse(stored.annex)
        self.assertFalse(stored.excel["include_hidden_columns"])
        self.assertEqual((stored.numbering_first, stored.numbering_headers), ("Tab 1", True))
        second = tk.Toplevel(self.root)
        self.addCleanup(second.destroy)
        later = ExhibitApp(second, Settings.load(self.settings_path))
        later.show_conversion(True)
        self.assertFalse(later.annex_choice.get())
        self.assertFalse(later.excel_options["include_hidden_columns"].get())

    def test_dropped_files_and_folders_open_the_right_screen(self):
        app = self.app
        single = self._pdf("One.pdf")
        app.add_dropped([single])
        self.assertEqual((app.screen, app.batch), ("conversion", False))
        self.assertEqual(app.rows[0].source, single)
        self.assertIsNone(app.empty_zone)
        app.show_home()
        folder = self.folder / "Bundle"
        inside = [self._pdf("Bundle/B.pdf"), self._pdf("Bundle/A.pdf")]
        (folder / "notes.zip").write_bytes(b"zip")
        app.add_dropped([folder, single])
        self.assertTrue(app.batch)
        self.assertEqual([row.source for row in app.rows], [inside[1], inside[0], single])
        self.assertIn("Skipped 1 file", app.result_text.get("1.0", "end"))
        self.assertEqual(app.folder_text.get(), str(folder / "Converted"))
        app.add_dropped([self.folder / "Bundle" / "notes.zip"])
        self.assertEqual(len(app.rows), 3)
        self.assertIn("None of the dropped files", app.result_text.get("1.0", "end"))

    def test_batch_steps_summary_status_and_finished_panel(self):
        app = self.app
        app.show_conversion(True)
        self.assertIsNotNone(app.empty_zone)
        self.assertEqual(app.steps.current, 1)
        broken = self.folder / "Broken.pdf"
        broken.write_bytes(b"%PDF-1.7\ntruncated")
        app._set_sources([self._pdf("A.pdf"), broken], self.folder / "Converted")
        self.assertIsNone(app.empty_zone)
        self.assertEqual(app.steps.current, 2)
        self.assertIn("2 files", app.summary_line.cget("text"))
        self.assertEqual(app.summary_line.cget("text"), "2 files")
        status = app.table_body.grid_slaves(row=1, column=STATUS)[0]
        self.assertTrue(str(status.cget("style")).endswith("Pending.TLabel"))
        app.convert_button.invoke()
        self.assertEqual(app.steps.current, 3)
        self._wait()
        self.assertTrue(str(status.cget("style")).endswith(".Saved.TLabel"))
        self.assertIn("1 failed", app.summary_line.cget("text"))
        self.assertEqual(app.steps.current, 4)
        panel_text = [w.cget("text") for w in app.done_panel.winfo_children()[1].winfo_children()]
        self.assertEqual(panel_text, ["1 saved, 1 failed. See the summary"])
        buttons = [w.cget("text") for w in app.done_panel.winfo_children()[2].winfo_children()]
        self.assertEqual(set(buttons), {"Open folder", "Open annex", "Start a new batch"})
        self.assertIn("What to do:", app.result_text.get("1.0", "end"))
        app.copy_button.invoke()
        self.assertTrue(self.root.clipboard_get().startswith("1 saved, 1 failed"))
        app._set_sources([self._pdf("C.pdf")], self.folder / "Converted")
        self.assertIsNone(app.done_panel)
        self.assertEqual(app.steps.current, 2)

    def test_delete_key_removes_ticked_rows_but_not_while_typing(self):
        app = self.app
        app.show_conversion(True)
        app._set_sources([self._pdf("A.pdf"), self._pdf("B.pdf")], self.folder / "Converted")
        app.rows[0].selected.set(True)
        self.assertIsNone(app._delete_key(SimpleNamespace(widget=app.folder_entry)))
        self.assertEqual(len(app.rows), 2)
        self.assertEqual(app._delete_key(SimpleNamespace(widget=app.root)), "break")
        self.assertEqual([row.source.name for row in app.rows], ["B.pdf"])

    def test_sample_files_open_as_a_batch(self):
        with patch("exhibit_builder.samples.sample_folder", return_value=self.folder / "Samples"):
            self.app.try_samples()
        names = [row.source.name for row in self.app.rows]
        self.assertEqual(names, ["Notice of delay.eml", "Charter party.pdf", "Survey report.pdf",
                                 "Hull damage photo.png"])
        self.assertEqual(self.app.folder_text.get(), str(self.folder / "Samples" / "Converted"))
        self.assertTrue(all(row.source.stat().st_size for row in self.app.rows))

    def test_help_windows_open_and_close(self):
        for show in (self.app.show_about, self.app.show_how_it_works, self.app.show_shortcuts):
            show()
            windows = [w for w in self.root.winfo_children() if isinstance(w, tk.Toplevel)]
            self.assertTrue(windows)
            windows[-1].destroy()


class SampleChecks(unittest.TestCase):
    def test_samples_are_rewritten_each_time(self):
        with TemporaryDirectory() as folder:
            first = make_samples(Path(folder))
            first[1].write_bytes(b"changed")
            again = make_samples(Path(folder))
            self.assertEqual(first, again)
            self.assertTrue(again[1].read_bytes().startswith(b"%PDF"))


if __name__ == "__main__":
    unittest.main(verbosity=2)

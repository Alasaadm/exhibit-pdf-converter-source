"""Check filename editing and batch behavior through the Tk window and real PDF converter."""

import os
from pathlib import Path
from tempfile import TemporaryDirectory
from time import monotonic, sleep
import tkinter as tk
import unittest
from unittest.mock import patch

from zipfile import ZipFile

import pymupdf
from pypdf import PdfReader, PdfWriter

from exhibit_builder.annex import ANNEX_NAME
from exhibit_builder.gui import READING, ExhibitApp, SHAREPOINT_NOTICE, convert
from exhibit_builder.locations import SyncFolders, is_network_path, output_folder_issue
from exhibit_builder.naming import available_path, numbered_names, pdf_name
from exhibit_builder.numbering import NumberingDialog


# Columns of a plain batch row: check, file, header, output name, description, status, Remove.
DESCRIPTION, REMOVE = 4, 6


class NameChecks(unittest.TestCase):
    def test_sequence_width_and_invalid_names(self):
        self.assertEqual(numbered_names("Annex 009", 2), ["Annex 009.pdf", "Annex 010.pdf"])
        self.assertEqual(numbered_names("Case 30 - 99.pdf", 2), ["Case 30 - 99.pdf", "Case 30 - 100.pdf"])
        self.assertEqual(numbered_names("مرفق 000", 1), ["مرفق 000.pdf"])
        for invalid in ("Annex", "", "Annex/1", "item? 01", "COM1", "X" * 240 + "1"):
            with self.assertRaises(ValueError):
                numbered_names(invalid, 3)

    def test_windows_names(self):
        self.assertEqual(pdf_name("", "مستند.docx"), "مستند.pdf")
        self.assertEqual(pdf_name(' Exhibit: / 1? ', "Evidence.docx"), "Exhibit  1.pdf")
        self.assertEqual(pdf_name("Exhibit 1.PDF.", "Evidence.docx"), "Exhibit 1.pdf")
        self.assertEqual(pdf_name("CON.pdf", "Evidence.docx"), "_CON.pdf")
        self.assertEqual(pdf_name("?", "Evidence.docx"), "Evidence.pdf")
        self.assertLessEqual(len(pdf_name("😀" * 200, "Evidence.docx").encode("utf-16-le")), 488)

    def test_duplicate_names(self):
        with TemporaryDirectory() as folder:
            path = Path(folder) / "Exhibit 1.pdf"
            self.assertEqual(available_path(path), path)
            path.touch()
            numbered = path.with_name("Exhibit 1 (2).pdf")
            self.assertEqual(available_path(path), numbered)
            numbered.touch()
            self.assertEqual(available_path(path), path.with_name("Exhibit 1 (3).pdf"))

    @unittest.skipUnless(os.name == "nt", "Windows share syntax")
    def test_share_and_mapped_drive_recognition(self):
        shared = Path(r"\\server\share\folder")
        self.assertTrue(is_network_path(shared))
        self.assertIn("network share", output_folder_issue(shared))
        with patch("exhibit_builder.locations.ctypes.windll.kernel32.GetDriveTypeW", return_value=4):
            self.assertTrue(is_network_path(Path(r"Q:\Folder")))


class AppChecks(unittest.TestCase):
    def setUp(self):
        try:
            self.root = tk.Tk()
        except tk.TclError as error:
            self.skipTest(f"Windows Tk desktop session required: {error}")
        self.root.withdraw()
        self.root.update_idletasks()
        discovery = patch("exhibit_builder.gui.discover_sync_folders", return_value=SyncFolders())
        self.discover = discovery.start()
        self.addCleanup(discovery.stop)
        self.app = ExhibitApp(self.root)
        self.addCleanup(self.root.destroy)
        source_folder = TemporaryDirectory(prefix="exhibit-window-test-")
        self.addCleanup(source_folder.cleanup)
        self.folder = Path(source_folder.name).absolute()

    def _pdf(self, name):
        path = self.folder / name
        writer = PdfWriter()
        writer.add_blank_page(width=612, height=792)
        writer.write(path)
        return path

    def _wait_for_conversion(self):
        deadline = monotonic() + 60  # Edge and LibreOffice are slow on a busy computer.
        self.assertTrue(self.app.busy)
        while self.app.busy and monotonic() < deadline:
            self.root.update()
            sleep(0.02)
        self.assertFalse(self.app.busy, "The window did not receive the conversion result.")

    def _row_control(self, row, column):
        return self.app.table_body.grid_slaves(row=row, column=column)[0]

    def _number_dialog(self):
        self.app.number_button.invoke()
        return next(w for w in self.root.winfo_children() if isinstance(w, NumberingDialog))

    def _titled_pdf(self, name, title):
        path = self.folder / name
        with pymupdf.open() as pdf:
            pdf.new_page()
            pdf.set_metadata({"title": title})
            pdf.save(path)
        return path

    def _email_file(self, name):
        path = self.folder / name
        path.write_text(
            "From: Omar Nasser <omar@example.com>\nTo: Layla Karim <layla@example.com>\n"
            "Subject: Payment run\nDate: Tue, 11 Mar 2025 10:15:00 +0000\nMIME-Version: 1.0\n"
            "Content-Type: text/plain; charset=utf-8\n\nApproved.\n", encoding="utf-8")
        return path

    def _wait_for_descriptions(self):
        deadline = monotonic() + 20
        while self.app.description_jobs and monotonic() < deadline:
            self.root.update()
            sleep(0.02)
        self.assertFalse(self.app.description_jobs)

    @staticmethod
    def _annex_lines(path):
        with ZipFile(path) as annex:
            text = annex.read("word/document.xml").decode("utf-8")
        return [line.split(">")[-1] for line in text.split("</w:t>")[:-1]]

    def test_plain_batch_describes_files_and_saves_the_annex(self):
        app = self.app
        app.show_conversion(True)
        self.assertEqual(self._row_control(0, DESCRIPTION).cget("text"), "Description for the annex")
        lease = self._titled_pdf("scan_0042.pdf", "Lease agreement for Unit 4")
        mail = self._email_file("Approval.eml")
        photo = self._pdf("site photo.pdf")
        output = self.folder / "Converted"
        app._set_sources([lease, mail, photo], output)
        self.assertIn(READING, [row.description.get() for row in app.rows])
        self._wait_for_descriptions()
        self.assertEqual([row.description.get() for row in app.rows], [
            "Lease agreement for Unit 4.",
            "Email from Omar Nasser to Layla Karim, dated 11 March 2025.",
            "Site photo.",
        ])
        self.assertEqual([row.check.get() for row in app.rows], ["", "", ""])
        app.rows[2].description.set("Photograph of the loading bay.")
        self._row_control(3, 0).invoke()
        app.move_up.invoke()
        app.move_up.invoke()
        self.assertEqual(app.rows[0].description.get(), "Photograph of the loading bay.")
        app.annex_button.invoke()
        self.assertEqual(self._annex_lines(output / ANNEX_NAME), [
            "ANNEX A: LIST OF EXHIBITS", "Photograph of the loading bay.", "Lease agreement for Unit 4.",
            "Email from Omar Nasser to Layla Karim, dated 11 March 2025.",
        ])
        self.assertIn(ANNEX_NAME, app.result_text.get("1.0", "end"))
        app.convert_selected.invoke()
        self._wait_for_conversion()
        self.assertEqual(len(list(output.glob("Annex A*.docx"))), 1)
        app.convert_button.invoke()
        self._wait_for_conversion()
        self.assertEqual(len(list(output.glob("Annex A*.docx"))), 2)
        self.assertIn("Annex saved  Annex A - List of exhibits (2).docx", app.result_text.get("1.0", "end"))
        app.annex_option.invoke()
        self.assertFalse(app.annex_choice.get())
        app.convert_button.invoke()
        self._wait_for_conversion()
        self.assertEqual(len(list(output.glob("Annex A*.docx"))), 2)
        app.show_conversion(True)
        self.assertFalse(app.annex_choice.get(), "The annex choice is kept while the app is open.")

    def test_single_file_has_a_description_and_annex(self):
        app = self.app
        mail = self._email_file("Approval.eml")
        app.show_conversion(False)
        with patch("exhibit_builder.gui.filedialog.askopenfilename", return_value=str(mail)):
            app._pick_files()
        self._wait_for_descriptions()
        row = app.rows[0]
        self.assertEqual(row.description.get(), "Email from Omar Nasser to Layla Karim, dated 11 March 2025.")
        fields = [w.cget("text") for w in app.single_fields.winfo_children() if w.winfo_class() == "TLabel"]
        self.assertEqual(fields, ["Header text (optional)", "Output file name", "Description for the annex"])
        row.description.set("Approval of the March payment run.")
        app.convert_button.invoke()
        self._wait_for_conversion()
        folder = self.folder / "Converted"
        self.assertTrue((folder / "Approval.pdf").is_file())
        self.assertEqual(self._annex_lines(folder / ANNEX_NAME),
                         ["ANNEX A: LIST OF EXHIBITS", "Approval of the March payment run."])
        self.assertIn("Annex saved to", app.result_text.get("1.0", "end"))
        app.annex_choice.set(False)
        row.name.set("Second.pdf")
        app.convert_button.invoke()
        self._wait_for_conversion()
        self.assertTrue((folder / "Second.pdf").is_file())
        self.assertEqual(len(list(folder.glob("Annex A*.docx"))), 1)

    def test_reorder_checked_rows_and_cancel_numbering(self):
        app = self.app
        app.show_conversion(True)
        self.assertTrue(app.number_button.instate(["disabled"]))
        app._set_sources([self._pdf(name + ".pdf") for name in "ABCDE"], self.folder / "Output")
        a, b, c, d, e = app.rows
        b.heading.set("First header")
        b.name.set("Original manual name.pdf")
        for i in (2, 3, 5):
            self._row_control(i, 0).invoke()
        app.move_up.invoke()
        self.assertEqual(app.rows, [b, c, a, e, d])
        app.move_up.invoke()
        self.assertEqual(app.rows, [b, c, e, a, d])
        self.assertTrue(app.move_up.instate(["disabled"]))
        app.move_down.invoke()
        self.assertEqual(app.rows, [a, b, c, e, d])
        self.assertTrue(b.selected.get())
        dialog = self._number_dialog()
        self.assertTrue(dialog.selected_only.get())
        self.assertEqual([r for r, name in dialog.plan], [b, c, e])
        dialog.first.set("Invalid")
        self.assertTrue(dialog.apply_button.instate(["disabled"]))
        dialog.first.set("Annex 005")
        self.assertEqual(dialog.plan[-1][1], "Annex 007.pdf")
        dialog.destroy()
        self.assertEqual(b.name.get(), "Original manual name.pdf")
        self.assertEqual(b.heading.get(), "First header")
        self.assertEqual(c.name.get(), "C.pdf")

    def test_number_checked_in_list_order_keep_headers_and_convert(self):
        app = self.app
        app.show_conversion(True)
        paths = [self._pdf(name + ".pdf") for name in "ABC"]
        before = [path.read_bytes() for path in paths]
        output = self.folder / "Converted"
        app._set_sources(paths, output)
        a, b, c = app.rows
        b.heading.set("Private")
        c.heading.set("Original header")
        self._row_control(3, 0).invoke()
        app.move_up.invoke()
        app.move_up.invoke()
        self._row_control(2, 0).invoke()
        dialog = self._number_dialog()
        self.assertFalse(dialog.headers.get())
        self.assertEqual(dialog.plan, [(c, "Annex 001.pdf"), (a, "Annex 002.pdf")])
        dialog.apply_button.invoke()
        self.assertEqual(b.name.get(), "Private.pdf")
        self.assertEqual(c.heading.get(), "Original header")
        c.heading.set("Kept header")
        self.assertEqual(c.name.get(), "Annex 001.pdf")
        self.assertFalse(output.exists())
        app.convert_selected.invoke()
        for control in (app.move_up, app.move_down, app.number_button):
            self.assertTrue(control.instate(["disabled"]))
        self._wait_for_conversion()
        self.assertEqual(sorted(p.name for p in output.glob("*.pdf")), ["Annex 001.pdf", "Annex 002.pdf"])
        self.assertIn("Kept header", PdfReader(output / "Annex 001.pdf").pages[0].extract_text())
        log = (output / "Conversion log.txt").read_text(encoding="utf-8-sig")
        self.assertLess(log.index("C.pdf"), log.index("A.pdf"))
        self.assertNotIn("B.pdf", log)
        self.assertEqual(before, [p.read_bytes() for p in paths])

    def test_number_all_with_headers_and_adjust_afterwards(self):
        app = self.app
        app.show_conversion(True)
        output = self.folder / "Converted"
        app._set_sources([self._pdf(x + ".pdf") for x in "AB"], output)
        app.rows[0].name.set("Custom.pdf")
        self._row_control(2, 0).invoke()
        dialog = self._number_dialog()
        dialog.selected_only.set(False)
        dialog.headers.set(True)
        dialog.first.set("Exhibit 099")
        dialog.apply_button.invoke()
        self.assertEqual([r.heading.get() for r in app.rows], ["Exhibit 099", "Exhibit 100"])
        self.assertEqual([r.name.get() for r in app.rows], ["Exhibit 099.pdf", "Exhibit 100.pdf"])
        app.rows[1].name.set("My exception.pdf")
        app._set_sources([self._pdf("C.pdf")], output)
        self.assertEqual(app.rows[2].name.get(), "C.pdf")
        app.convert_button.invoke()
        self._wait_for_conversion()
        for name, header in (("Exhibit 099.pdf", "Exhibit 099"), ("My exception.pdf", "Exhibit 100")):
            self.assertIn(header, PdfReader(output / name).pages[0].extract_text())

    def test_batch_add_files_and_folders_then_remove_without_losing_edits(self):
        app = self.app
        app.show_conversion(True)
        first = self._pdf("A.pdf")
        second = self._pdf("B.pdf")
        extra = self.folder / "Extra"
        extra.mkdir()
        third = self._pdf("Extra/A.pdf")
        fourth = self._pdf("D.pdf")
        with patch("exhibit_builder.gui.filedialog.askopenfilenames", return_value=(first, second)):
            app._pick_files()
        kept = app.rows[0]
        kept.heading.set("Exhibit 1")
        kept.name.set("My manual name.pdf")
        kept.status.set("Saved")
        self._row_control(1, 0).invoke()
        custom = str(self.folder / "Other output")
        app.folder_text.set(custom)
        app.excel_options["include_hidden_rows"].set(False)
        with patch("exhibit_builder.gui.filedialog.askdirectory", return_value=extra):
            app._pick_folder()
            app._pick_folder()
        with patch("exhibit_builder.gui.filedialog.askopenfilenames", return_value=(second, fourth)):
            app._pick_files()
        self.assertEqual([r.source for r in app.rows], [first, second, third, fourth])
        self.assertNotEqual(self._row_control(1, 1).get(), self._row_control(3, 1).get())
        empty = self.folder / "Empty"
        empty.mkdir()
        with patch("exhibit_builder.gui.filedialog.askdirectory", return_value=empty):
            app._pick_folder()
        with patch("exhibit_builder.gui.filedialog.askopenfilenames", return_value=()):
            app._pick_files()
        self._row_control(2, REMOVE).invoke()
        self.assertEqual([r.source for r in app.rows], [first, third, fourth])
        self.assertIs(app.rows[0], kept)
        self.assertTrue(kept.selected.get())
        self.assertEqual(kept.heading.get(), "Exhibit 1")
        self.assertEqual(kept.status.get(), "Saved")
        kept.heading.set("Revised")
        self.assertEqual(kept.name.get(), "My manual name.pdf")
        self.assertEqual(app.folder_text.get(), custom)
        self.assertFalse(app.excel_options["include_hidden_rows"].get())
        self._row_control(3, 0).invoke()
        app.remove_selected.invoke()
        self.assertEqual([r.source for r in app.rows], [third])
        self.assertTrue(app.convert_selected.instate(["disabled"]))
        app.clear_button.invoke()
        self.assertFalse(app.rows)
        for control in (app.convert_selected, app.convert_button, app.clear_button, app.remove_selected):
            self.assertTrue(control.instate(["disabled"]))
        self.assertTrue(all(path.exists() for path in (first, second, third, fourth)))
        app._set_sources([third], extra / "Converted")
        self.assertEqual(app.folder_text.get(), str(extra / "Converted"))
        self._row_control(1, REMOVE).invoke()
        self.assertFalse(app.rows)

    def test_batch_selected_only_and_convert_all_afterwards(self):
        app = self.app
        app.show_conversion(True)
        paths = [self._pdf(name + ".pdf") for name in "ABCD"]
        folder = self.folder / "Output"
        app._set_sources(paths, folder)
        app.convert_selected.invoke()
        self.assertFalse(app.busy)
        self.assertFalse(folder.exists())
        app.select_all_button.invoke()
        self.assertTrue(all(row.selected.get() for row in app.rows))
        app.select_all_button.invoke()
        self.assertFalse(any(row.selected.get() for row in app.rows))
        app.rows[0].name.set("Keep this")
        app.rows[2].status.set("Saved")
        self._row_control(2, 0).invoke()
        self._row_control(4, 0).invoke()
        self.assertEqual(app.source_text.get(), "2 of 4 selected")
        app.convert_selected.invoke()
        for control in (app.convert_button, app.convert_selected, app.clear_button, app.remove_selected,
                        app.select_all_button, self._row_control(1, REMOVE), self._row_control(2, 0)):
            self.assertTrue(control.instate(["disabled"]))
        self._wait_for_conversion()
        self.assertEqual([r.status.get() for r in app.rows], ["Pending", "Saved", "Saved", "Saved"])
        self.assertEqual(app.rows[0].name.get(), "Keep this")
        self.assertEqual({p.name for p in folder.glob("*.pdf")}, {"B.pdf", "D.pdf"})
        self.assertEqual(int(app.progress.cget("value")), 2)
        self.assertEqual(int(app.progress.cget("maximum")), 2)
        log = (folder / "Conversion log.txt").read_text(encoding="utf-8-sig")
        self.assertEqual(log, app.result_text.get("1.0", "end-1c"))
        self.assertIn("2 saved, 0 failed", log)
        self.assertNotIn("A.pdf", log)
        self.assertNotIn("C.pdf", log)
        app.convert_button.invoke()
        self._wait_for_conversion()
        self.assertEqual({p.name for p in folder.glob("*.pdf")},
                         {"Keep this.pdf", "B.pdf", "B (2).pdf", "C.pdf", "D.pdf", "D (2).pdf"})
        self.assertIn("4 saved, 0 failed", app.result_text.get("1.0", "end"))
        self.assertEqual(int(app.progress.cget("value")), 4)

    def test_single_preserves_manual_arabic_name_and_asks_about_conflict(self):
        source = self._pdf("Original.pdf")
        original = source.read_bytes()
        self.app.show_conversion(False)
        with patch("exhibit_builder.gui.filedialog.askopenfilename", return_value=str(source)):
            self.app._pick_files()
        row = self.app.rows[0]
        folder = self.folder / "Converted"
        self.assertEqual(self.app.folder_text.get(), str(folder))
        self.assertEqual(row.name.get(), "Original.pdf")
        row.heading.set("Exhibit 1")
        self.assertEqual(row.name.get(), "Exhibit 1.pdf")
        row.heading.set("")
        self.assertEqual(row.name.get(), "Original.pdf")
        row.name.set("دليل؟:?")
        row.heading.set("Exhibit 2")
        self.assertEqual(row.name.get(), "دليل؟:?")
        self.app.convert_button.invoke()
        self._wait_for_conversion()
        output = folder / "دليل؟.pdf"
        self.assertEqual(len(PdfReader(output).pages), 1)
        self.assertTrue(self.app.open_button.instate(["!disabled"]))
        saved = output.read_bytes()
        row.heading.set("Exhibit 3")
        with patch("exhibit_builder.gui.messagebox.askyesno", return_value=False) as ask:
            self.app.convert_button.invoke()
            self._wait_for_conversion()
        ask.assert_called_once()
        self.assertEqual(saved, output.read_bytes())
        self.assertEqual(original, source.read_bytes())

    def test_empty_dropdown_and_typed_path_validation(self):
        for batch in (False, True):
            self.app.show_conversion(batch)
            self.app._set_sources([self._pdf("A.pdf")], self.folder / "Converted")
            self.assertTrue(self.app.sharepoint.instate(["disabled"]))
            self.assertEqual(self.app.sharepoint.get(), "No synced SharePoint folders")
            for path in ("", "relative", str(self.folder / "OneDrive" / "Case")):
                self.app.folder_text.set(path)
                self.app.convert_button.invoke()
                self.assertFalse(self.app.busy)
                self.assertTrue(self.app.result_text.get("1.0", "end-1c"))
            with patch("exhibit_builder.gui.filedialog.askdirectory", return_value=str(self.folder)):
                self.app._pick_output_folder()
            self.assertEqual(self.app.folder_text.get(), str(self.folder))

    def test_sharepoint_both_screens_and_each_output_method(self):
        library = self.folder / "Legal - Cases"
        case = library / "Case 123"
        case.mkdir(parents=True)
        self.discover.return_value = SyncFolders((library,))
        source = self._pdf("A.pdf")
        for method in ("single", "dropdown", "browse", "typed", "sibling", "failed"):
            with self.subTest(method=method):
                app = self.app
                app.show_conversion(method != "single")
                app._set_sources([source], library / "Converted")
                self.assertFalse(Path(app.folder_text.get()).is_relative_to(library))
                self.assertTrue(app.sharepoint.instate(["readonly", "!disabled"]))
                if method in ("single", "dropdown", "browse"):
                    app.sharepoint.current(0)
                    app.sharepoint.event_generate("<<ComboboxSelected>>")
                    self.assertEqual(app.folder_text.get(), str(library))
                if method in ("single", "browse"):
                    with patch("exhibit_builder.gui.filedialog.askdirectory", return_value=str(case)) as dialog:
                        app._pick_output_folder()
                    self.assertEqual(dialog.call_args.kwargs["initialdir"], str(library))
                    self.assertEqual(app.sharepoint.get(), library.name)
                if method in ("typed", "sibling", "failed"):
                    destination = self.folder / "Legal - Cases old" if method == "sibling" else case / method
                    app.folder_entry.delete(0, "end")
                    app.folder_entry.insert(0, str(destination))
                folder = Path(app.folder_text.get())
                app.rows[0].heading.set(method)
                if method == "failed":
                    source.write_bytes(b"broken")
                app.convert_button.invoke()
                self.assertTrue(app.sharepoint.instate(["disabled"]))
                self._wait_for_conversion()
                self.assertTrue(app.sharepoint.instate(["readonly", "!disabled"]))
                result = app.result_text.get("1.0", "end-1c")
                if method != "failed":
                    pdf = PdfReader(folder / f"{method}.pdf")
                    self.assertEqual(len(pdf.pages), 1)
                    self.assertIn(method, pdf.pages[0].extract_text())
                if method == "single":
                    self.assertNotIn(SHAREPOINT_NOTICE, result)
                    continue
                log = (folder / "Conversion log.txt").read_text(encoding="utf-8-sig")
                self.assertNotIn(SHAREPOINT_NOTICE, log)
                notice = method not in ("sibling", "failed")
                self.assertEqual(app.batch_status.cget("text"), SHAREPOINT_NOTICE if notice else "")
                self.assertEqual(result, log)
                self.assertEqual(app.summary_window is not None, notice)
                if notice:
                    labels = [w.cget("text") for w in app.summary_window.winfo_children()
                              if w.winfo_class() == "TLabel"]
                    self.assertIn(SHAREPOINT_NOTICE, labels)

    def test_batch_continues_after_failure_and_keeps_the_same_summary_in_its_log(self):
        first = self._pdf("A.pdf")
        broken = self.folder / "B.pdf"
        broken.write_bytes(b"%PDF-1.7\ntruncated")
        last = self._pdf("C.pdf")
        self.app.show_conversion(True)
        with patch("exhibit_builder.gui.filedialog.askdirectory", return_value=str(self.folder)):
            self.app._pick_folder()
        self.assertEqual([row.source for row in self.app.rows], [first, broken, last])
        folder = self.folder / "Converted"
        folder.mkdir()
        existing_output = folder / "Exhibit 1.pdf"
        existing_output.write_text("Existing PDF bytes", encoding="utf-8")
        existing_log = folder / "Conversion log.txt"
        existing_log.write_text("Existing log", encoding="utf-8")
        for row in self.app.rows:
            row.heading.set("Exhibit 1")
        self.assertTrue(all(flag.get() for flag in self.app.excel_options.values()))
        self.app.excel_options["include_hidden_rows"].set(False)
        with patch("exhibit_builder.gui.convert", wraps=convert) as recorded_converter:
            self.app.convert_button.invoke()
            self._wait_for_conversion()
        self.assertEqual([row.status.get() for row in self.app.rows], ["Saved", "Failed", "Saved"])
        self.assertEqual(int(self.app.progress.cget("value")), 3)
        self.assertEqual(len(recorded_converter.call_args_list), 3)
        for call in recorded_converter.call_args_list:
            self.assertEqual(call.kwargs, {
                "include_hidden_sheets": True,
                "include_hidden_rows": False,
                "include_hidden_columns": True,
            })
        self.assertTrue((folder / "Exhibit 1 (2).pdf").is_file())
        self.assertTrue((folder / "Exhibit 1 (3).pdf").is_file())
        summary = self.app.result_text.get("1.0", "end-1c")
        self.assertIn("2 saved, 1 failed", summary)
        self.assertIn("Failed  B.pdf", summary)
        self.assertIn("Renamed from Exhibit 1.pdf", summary)
        self.assertEqual(summary, (folder / "Conversion log (2).txt").read_text(encoding="utf-8-sig"))
        self.assertEqual(existing_output.read_text(encoding="utf-8"), "Existing PDF bytes")
        self.assertEqual(existing_log.read_text(encoding="utf-8"), "Existing log")

    def test_synced_input_defaults_to_local_output_and_synced_output_is_blocked(self):
        self.app.show_conversion(False)
        sync_folder = self.folder / "Custom sync root"
        sync_folder.mkdir()
        source = sync_folder / "Original.pdf"
        self._pdf("Temporary.pdf").replace(source)
        local_root = self.folder / "Local"
        with patch.dict(os.environ, {"OneDrive": str(sync_folder), "LOCALAPPDATA": str(local_root)}):
            with patch("exhibit_builder.gui.filedialog.askopenfilename", return_value=str(source)):
                self.app._pick_files()
            fallback = local_root / "Exhibit PDF Converter" / "Converted"
            self.assertEqual(self.app.folder_text.get(), str(fallback))
            self.assertIn("cloud sync", self.app.result_text.get("1.0", "end"))
            synced_destination = self.folder / "Dropbox (Personal)"
            synced_destination.mkdir()
            with patch("exhibit_builder.gui.filedialog.askdirectory", return_value=str(synced_destination)):
                self.app._pick_output_folder()
            self.assertEqual(self.app.folder_text.get(), str(fallback))
            self.assertIn("cloud sync", self.app.result_text.get("1.0", "end"))
            self.app.convert_button.invoke()
            self._wait_for_conversion()
            self.assertTrue((fallback / "Original.pdf").is_file())
            self.assertFalse((sync_folder / "Converted").exists())
            self.assertFalse(any(synced_destination.iterdir()))


if __name__ == "__main__":
    unittest.main(verbosity=2)

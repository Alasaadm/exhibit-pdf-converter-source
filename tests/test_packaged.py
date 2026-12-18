"""Where files go, and what changes, when the app runs as a Microsoft Store (MSIX) package."""

import importlib.util
import os
from pathlib import Path
import tempfile
import unittest
from unittest import mock

from exhibit_builder import desktop, locations, office, runtime, samples


class PackagedFoldersTest(unittest.TestCase):
    def setUp(self):
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        root = Path(temporary.name)
        self.app_data, self.home = root / "AppData", root / "Home"
        patches = (
            mock.patch.dict(os.environ, {"LOCALAPPDATA": str(self.app_data)}),
            mock.patch.object(Path, "home", return_value=self.home),
        )
        for patch in patches:
            patch.start()
            self.addCleanup(patch.stop)

    def packaged(self, value):
        return mock.patch.object(locations, "is_packaged", return_value=value)

    def test_installed_copy_keeps_its_folders_under_local_app_data(self):
        with self.packaged(False):
            base = self.app_data / "Exhibit PDF Converter"
            self.assertEqual(locations.local_export_folder(), base / "Converted")
            self.assertEqual(samples.sample_folder(), base / "Sample files")

    def test_package_puts_files_the_user_opens_outside_app_data(self):
        # Windows redirects a package's AppData writes where File Explorer does not look.
        with self.packaged(True):
            base = self.home / "Exhibit PDF Converter"
            self.assertEqual(locations.local_export_folder(), base / "Converted")
            self.assertEqual(samples.sample_folder(), base / "Sample files")

    def test_package_keeps_office_profiles_in_app_data(self):
        soffice = self.home / "LibreOffice" / "program" / "soffice.com"
        soffice.parent.mkdir(parents=True)
        soffice.write_bytes(b"")
        with self.packaged(True):
            self.assertTrue(office._template_folder(soffice).is_relative_to(self.app_data))


class PackagedIdentityTest(unittest.TestCase):
    def test_tests_do_not_run_inside_a_package(self):
        self.assertFalse(runtime.is_packaged())

    @unittest.skipUnless(os.name == "nt", "Windows only")
    def test_package_keeps_the_identity_windows_gave_it(self):
        with mock.patch.object(desktop, "is_packaged", return_value=True), \
                mock.patch.object(desktop.ctypes, "windll") as windll:
            desktop.sharpen_text()
        windll.shell32.SetCurrentProcessExplicitAppUserModelID.assert_not_called()


class PackagedOfficeTest(unittest.TestCase):
    """Windows ignores PATH when a packaged program looks for DLLs."""

    def setUp(self):
        script = Path(__file__).resolve().parents[1] / "installer" / "msix" / "add-python-dlls.py"
        spec = importlib.util.spec_from_file_location("add_python_dlls", script)
        self.script = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(self.script)
        temporary = tempfile.TemporaryDirectory()
        self.addCleanup(temporary.cleanup)
        self.program = Path(temporary.name) / "LibreOffice" / "program"
        self.bin = self.program / "python-core-3.13.1" / "bin"
        self.bin.mkdir(parents=True)
        (self.bin / "python.exe").write_bytes(b"exe")

    def add_dll(self, name):
        (self.program / name).write_bytes(name.encode())

    def test_librepython_gets_the_dlls_it_would_find_through_path(self):
        for name in ("python3.dll", "python313.dll", "vcruntime140.dll", "vcruntime140_1.dll", "sal3.dll"):
            self.add_dll(name)
        self.script.add_python_dlls(self.program.parent)
        self.assertEqual(
            sorted(path.name for path in self.bin.glob("*.dll")),
            ["python3.dll", "python313.dll", "vcruntime140.dll", "vcruntime140_1.dll"])
        self.assertEqual((self.bin / "python313.dll").read_bytes(), b"python313.dll")

    def test_build_stops_when_a_new_libreoffice_is_laid_out_differently(self):
        self.add_dll("vcruntime140.dll")
        with self.assertRaises(FileNotFoundError):
            self.script.add_python_dlls(self.program.parent)


if __name__ == "__main__":
    unittest.main()

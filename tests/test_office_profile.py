"""The prepared LibreOffice profile that lets later conversions start faster."""

import os
from pathlib import Path
import tempfile
import unittest
from unittest import mock

from exhibit_builder import office


class ProfileTemplate(unittest.TestCase):
    def test_template_is_reused_and_holds_no_evidence(self):
        with tempfile.TemporaryDirectory() as temporary:
            root = Path(temporary).resolve()
            with mock.patch.dict(os.environ, {"LOCALAPPDATA": str(root / "AppData")}):
                office._TEMPLATE_FAILED.clear()
                template = office._template_folder(office._find_soffice())
                self.assertTrue(template.is_relative_to(root / "AppData" / "Exhibit PDF Converter"))
                outputs = []
                for run in (1, 2):
                    source = root / f"Confidential witness statement {run}.txt"
                    source.write_text("Statement text", encoding="utf-8")
                    scratch = root / f"scratch-{run}"
                    scratch.mkdir()
                    outputs.append(office.export_office(source, scratch, []))
                    settings = (scratch / "lo" / "user" / "registrymodifications.xcu").read_text(encoding="utf-8")
                    self.assertIn("DisableMacrosExecution", settings)
                    if run == 1:
                        built = (template / "user").stat().st_mtime_ns
                self.assertTrue(all(output.is_file() and output.stat().st_size for output in outputs))
                self.assertTrue((template / "user" / "extensions" / "bundled").is_dir())
                self.assertEqual((template / "user").stat().st_mtime_ns, built, "the template was rebuilt")
                self.assertFalse((template / "user" / "registrymodifications.xcu").exists())
                for file in template.rglob("*"):
                    if file.is_file():
                        self.assertNotIn(b"Confidential witness", file.read_bytes(), file)


if __name__ == "__main__":
    unittest.main()

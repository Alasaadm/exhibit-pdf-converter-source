"""OneDrive discovery tests, entirely backed by fake registry keys and temp folders."""
from contextlib import nullcontext
from pathlib import Path
from tempfile import TemporaryDirectory
import unittest
from unittest.mock import patch

from exhibit_builder.locations import discover_sync_folders, output_folder_issue


class Registry:
    HKEY_CURRENT_USER = object()

    def __init__(self, entries):
        self.entries = entries

    def OpenKey(self, parent, name):
        if parent is self.HKEY_CURRENT_USER:
            assert name == r"Software\SyncEngines\Providers\OneDrive"
            if self.entries is None:
                raise PermissionError
            return nullcontext(self.entries)
        if parent[name] is None:
            raise FileNotFoundError
        return nullcontext(parent[name])

    def QueryInfoKey(self, key):
        return len(key), 0, 0

    def EnumKey(self, key, index):
        return index

    def QueryValueEx(self, key, value):
        if value not in key:
            raise FileNotFoundError
        return key[value], 1


LIBRARY = "https://example.sharepoint.com/sites/Legal/Shared Documents/"


class FolderTests(unittest.TestCase):
    def setUp(self):
        temp = TemporaryDirectory()
        self.addCleanup(temp.cleanup)
        self.root = Path(temp.name).resolve()

    def test_registry_names_duplicates_and_missing_paths(self):
        roots = [self.root / suffix for suffix in (
            "North/Legal - Cases", "South/Legal - Cases", "West/North/Legal - Cases", "Team - Finance",
        )]
        for path in roots:
            path.mkdir(parents=True)
        entries = [{"MountPoint": str(p), "UrlNamespace": LIBRARY} for p in roots]
        entries.extend([
            entries[0], {}, None, {"MountPoint": str(self.root / "Deleted"), "UrlNamespace": LIBRARY},
            {"MountPoint": "relative", "UrlNamespace": LIBRARY},
        ])
        sync = discover_sync_folders(Registry(entries))
        self.assertEqual(set(sync.choices()), {
            "Legal - Cases (North)", "Legal - Cases (North) (2)", "Legal - Cases (South)", "Team - Finance",
        })
        self.assertEqual(set(sync.libraries), set(roots))
        case = roots[0] / "Case 123"
        self.assertEqual(sync.library_for(case), roots[0])
        self.assertFalse(sync.library_for(roots[0].with_name("Legal - Cases old")))
        self.assertEqual(output_folder_issue(case, sync), "")
        self.assertIn("cloud sync", output_folder_issue(case, sync, automatic=True))
        roots[0].rmdir()
        self.assertIn("no longer available", output_folder_issue(case, sync))

    def test_exclude_personal_or_unknown_sync_even_with_custom_folder_names(self):
        for url in ("https://org-my.sharepoint.com/personal/user", "https://d.docs.live.net/123",
                    "https://org.sharepoint.com/personal/user", "https://org.sharepoint.com.example.net/",
                    "https://[broken", ""):
            with self.subTest(url=url):
                sync = discover_sync_folders(Registry([{"MountPoint": str(self.root), "UrlNamespace": url}]))
                self.assertFalse(sync.choices())
                self.assertIn("cloud sync", output_folder_issue(self.root / "Private", sync))

    def test_unavailable_or_empty_registry(self):
        for entries in (None, [], [None], [{}]):
            self.assertEqual(discover_sync_folders(Registry(entries)).choices(), {})

    def test_only_explicit_child_library_in_work_onedrive_is_allowed(self):
        work = self.root / "OneDrive - Example"
        library = work / "Legal - Cases"
        library.mkdir(parents=True)
        entries = [{"MountPoint": str(work), "UrlNamespace": "https://org-my.sharepoint.com/personal/me"},
                   {"MountPoint": str(library), "UrlNamespace": LIBRARY}]
        with patch.dict("os.environ", {"OneDriveCommercial": str(work), "OneDrive": str(work)}):
            sync = discover_sync_folders(Registry(entries))
            self.assertEqual(sync.libraries, (library,))
            self.assertEqual(output_folder_issue(library / "subfolder", sync), "")
            self.assertIn("cloud sync", output_folder_issue(work / "Private", sync))
            self.assertIn("cloud sync", output_folder_issue(library, sync, automatic=True))

    def test_fallback_url_and_other_clouds(self):
        sync = discover_sync_folders(Registry([{"MountPoint": str(self.root), "WebUrl": LIBRARY}]))
        self.assertEqual(sync.libraries, (self.root,))
        for name in ("OneDrive", "Dropbox", "Google Drive"):
            self.assertIn("cloud sync", output_folder_issue(self.root / name, sync))

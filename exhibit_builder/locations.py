"""Recognize Windows network and common cloud-sync locations."""

import ctypes
from collections import Counter
from dataclasses import dataclass
import os
from pathlib import Path
from urllib.parse import unquote, urlsplit

from .runtime import is_packaged


_SYNC_ENV = ("OneDrive", "OneDriveCommercial", "OneDriveConsumer", "Dropbox", "GoogleDrive")
_SYNC_NAMES = {"onedrive", "dropbox", "google drive", "googledrive", "google drive file stream"}


def is_network_path(path: Path) -> bool:
    if os.name != "nt":
        return False
    drive = Path(path).absolute().drive
    if drive.startswith(("\\\\?\\", "\\\\.\\")):
        drive = drive[4:]
        if drive.casefold().startswith("unc\\"):
            return True
    elif drive.startswith("\\\\"):
        return True
    # DRIVE_REMOTE also identifies a share entered through a mapped drive letter.
    return bool(drive) and ctypes.windll.kernel32.GetDriveTypeW(ctypes.c_wchar_p(drive + "\\")) == 4


def is_synced_path(path: Path, *, library: Path | None = None) -> bool:
    directory = Path(path).absolute()
    commercial = os.environ.get("OneDriveCommercial")
    for key in _SYNC_ENV:
        root = os.environ.get(key)
        if root and directory.is_relative_to(Path(root).expanduser().absolute()):
            if (library and commercial and key in ("OneDrive", "OneDriveCommercial")
                    and Path(root) == Path(commercial) and Path(root) in library.parents):
                continue
            return True
    return any(
        part.casefold() in _SYNC_NAMES
        or part.casefold().startswith(("dropbox (", "google drive - "))
        or (part.casefold().startswith("onedrive - ") and
            (not library or depth >= len(library.parts) or part.casefold() == "onedrive - personal"))
        for depth, part in enumerate(directory.parts, 1)
    )


def _onedrive_entries(registry):
    """Read only OneDrive sync provider metadata. A key may vanish during enumeration."""
    try:
        with registry.OpenKey(registry.HKEY_CURRENT_USER, r"Software\SyncEngines\Providers\OneDrive") as parent:
            for index in range(registry.QueryInfoKey(parent)[0]):
                try:
                    with registry.OpenKey(parent, registry.EnumKey(parent, index)) as key:
                        mount = registry.QueryValueEx(key, "MountPoint")[0]
                        if not isinstance(mount, str) or not mount:
                            continue
                        url = ""
                        for name in ("UrlNamespace", "LibraryScopeUrl", "WebUrl"):
                            try:
                                value = registry.QueryValueEx(key, name)[0]
                            except OSError:
                                continue
                            if isinstance(value, str) and value:
                                url = value
                                break
                        yield Path(mount), url
                except OSError:
                    continue
    except OSError:
        return


def _is_library(url: str) -> bool:
    try:
        parsed = urlsplit(url)
        host = parsed.hostname or ""
    except ValueError:
        return False
    tenant, _, domain = host.partition(".")
    return (
        parsed.scheme == "https" and bool(tenant)
        and domain in {"sharepoint.com", "sharepoint.us", "sharepoint.de", "sharepoint.cn", "sharepoint-mil.us"}
        and not tenant.endswith("-my")
        and unquote(parsed.path).casefold().strip("/").split("/")[0] != "personal"
    )


@dataclass(frozen=True)
class SyncFolders:
    libraries: tuple[Path, ...] = ()
    other: tuple[Path, ...] = ()

    def choices(self) -> dict[str, Path]:
        labels = {}
        counts = Counter(p.name.casefold() for p in self.libraries)
        for root in self.libraries:
            label = root.name
            if counts[label.casefold()] > 1:
                label += f" ({root.parent.name or root.drive})"
            base = label
            number = 2
            while label.casefold() in labels:
                label = f"{base} ({number})"
                number += 1
            labels[label.casefold()] = (label, root)
        return dict(labels.values())

    def library_for(self, path: Path) -> Path | None:
        return max((p for p in self.libraries if path.is_relative_to(p)),
                   key=lambda p: len(p.parts), default=None)


def discover_sync_folders(registry=None) -> SyncFolders:
    if registry is None:
        if os.name != "nt":
            return SyncFolders()
        import winreg as registry

    libraries, other = set(), set()
    for path, url in _onedrive_entries(registry):
        if not path.is_absolute() or not path.name or is_network_path(path):
            continue
        try:
            root = path.resolve()
            if is_network_path(root) or not root.is_dir():
                continue
        except (OSError, RuntimeError, ValueError):
            continue
        if _is_library(url) and not is_synced_path(root, library=root):
            libraries.add(root)
        elif not (os.environ.get("OneDriveCommercial") and root == Path(os.environ["OneDriveCommercial"])):
            other.add(root)
    # An ambiguous or personal mount must never become a SharePoint exception.
    roots = [p for p in libraries if not any(p.is_relative_to(o) for o in other)]
    return SyncFolders(tuple(sorted(roots, key=lambda p: (p.name.casefold(), p))), tuple(other))


def output_folder_issue(folder: Path, sync: SyncFolders = SyncFolders(), *, automatic=False) -> str:
    """Return the issue, if any, before the desktop app writes to this folder."""
    def check_path(path: Path) -> str:
        if is_network_path(path):
            return "The output folder is on a network share. Choose a folder stored on this computer."
        library = sync.library_for(path)
        if (is_synced_path(path, library=library) or any(path.is_relative_to(p) for p in sync.other)
                or (automatic and library)):
            return "The output folder uses cloud sync. Choose a folder stored on this computer."
        return ""

    if not folder.is_absolute():
        return "Enter a complete output folder path or choose Browse."
    issue = check_path(folder)
    if issue:
        return issue
    try:
        resolved = folder.resolve()
    except (OSError, RuntimeError, ValueError) as error:
        return f"Windows could not check this output folder. {error}"
    if resolved != folder:
        if issue := check_path(resolved):
            return issue
    library = sync.library_for(resolved)
    if library and not library.is_dir():
        return "This SharePoint folder is no longer available. Choose another output folder."
    return ""


def app_data_folder() -> Path:
    """Where the app keeps its own working files."""
    local_app_data = os.environ.get("LOCALAPPDATA")
    base = Path(local_app_data) if local_app_data else Path.home() / "AppData" / "Local"
    return base / "Exhibit PDF Converter"


def user_files_folder() -> Path:
    """Where the app writes files that people open themselves.

    Windows redirects a package's AppData writes to a private place that File Explorer
    does not show at the same path, so the Store copy uses the user's own folder.
    """
    return Path.home() / "Exhibit PDF Converter" if is_packaged() else app_data_folder()


def local_export_folder() -> Path:
    return user_files_folder() / "Converted"

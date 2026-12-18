"""Collect application source, bundled library notices, and upstream archives."""

from importlib.metadata import distribution
from pathlib import Path
import shutil
import sys
import tarfile
from zipfile import ZIP_DEFLATED, ZipFile

from packaging.requirements import Requirement


ROOT = Path(__file__).resolve().parents[1]
LICENSE_PREFIXES = (
    "license", "licence", "copying", "notice", "copyright", "authors",
    "thirdpartynotices", "third_party_notices",
)
SOURCE_FILES = (
    "pymupdf-2.2.tar.gz", "mupdf-1.28.6-source.tar.gz",
    "extract_msg-0.55.0.tar.gz", "pcodedmp-1.2.6.tar.gz",
)


def install_notices(target: Path, root: Path = ROOT) -> None:
    required = [line for line in (root / "requirements.txt").read_text().splitlines() if line.strip()]
    seen = set()
    versions = []
    while required:
        dependency = Requirement(required.pop())
        if dependency.marker is not None and not dependency.marker.evaluate({"extra": ""}):
            continue
        library = distribution(dependency.name)
        name = library.metadata["Name"]
        if name.casefold() in seen:
            continue
        seen.add(name.casefold())
        versions.append(f"{name}=={library.version}")
        for file in library.files or ():
            if file.name.casefold().startswith(LICENSE_PREFIXES) and file.suffix not in {".py", ".pyc"}:
                original = Path(library.locate_file(file))
                if original.is_file() and ".." not in file.parts:
                    destination = target / name / file
                    destination.parent.mkdir(parents=True, exist_ok=True)
                    shutil.copyfile(original, destination)
        required.extend(library.requires or ())
    (target / "Versions.txt").write_text("\n".join(sorted(versions, key=str.casefold)) + "\n", encoding="utf-8")
    python_license = Path(sys.base_prefix) / "LICENSE.txt"
    if python_license.is_file():
        (target / "Python").mkdir(exist_ok=True)
        shutil.copyfile(python_license, target / "Python/LICENSE.txt")


def stage(target: Path, archives: Path, root: Path = ROOT) -> None:
    """Stage materials for the application source in root (the project folder or a saved copy)."""
    target.mkdir(parents=True, exist_ok=True)
    install_notices(target, root)
    notice = root / "installer/Distribution.txt"
    shutil.copyfile(notice, target / notice.name)
    # The tkDnD library inside tkinterdnd2 has its own license, which the package does not ship.
    tkdnd = root / "installer/tkDnD-license.txt"
    if tkdnd.is_file():
        (target / "tkinterdnd2").mkdir(parents=True, exist_ok=True)
        shutil.copyfile(tkdnd, target / "tkinterdnd2" / "tkDnD license.txt")
    selected = (
        "launch.pyw", "README.txt", "requirements.txt", "requirements-test.txt",
        "Setup.bat", "Start Converter.bat",
    )
    source_files = [root / name for name in selected]
    for folder in ("exhibit_builder", "installer", "installer/msix", "tests"):
        if not (root / folder).is_dir():
            continue
        source_files.extend(
            p for p in (root / folder).iterdir()
            if p.is_file() and p.suffix.lower() in {".py", ".txt", ".cs", ".ps1", ".manifest", ".xml", ".json"}
        )
    assets = root / "exhibit_builder" / "assets"
    if assets.is_dir():
        source_files.extend(p for p in assets.iterdir() if p.is_file())
    with ZipFile(target / "Exhibit PDF Converter source.zip", "w", ZIP_DEFLATED) as output:
        for file in sorted(source_files):
            output.write(file, file.relative_to(root))
    upstream = target / "Upstream source"
    upstream.mkdir(exist_ok=True)
    for filename in SOURCE_FILES:
        archive = archives / filename
        if not archive.is_file() or not archive.stat().st_size:
            raise FileNotFoundError(f"Missing source archive: {filename}")
        shutil.copyfile(archive, upstream / filename)
    for filename, member, label in (
        (SOURCE_FILES[0], "pymupdf-2.2/COPYING", "GNU AGPL 3.0.txt"),
        (SOURCE_FILES[2], "extract_msg-0.55.0/LICENSE.txt", "GNU GPL 3.0.txt"),
    ):
        with tarfile.open(archives / filename, "r:gz") as archive:
            (target / label).write_bytes(archive.extractfile(member).read())


if __name__ == "__main__":
    stage(*map(Path, sys.argv[1:4]))

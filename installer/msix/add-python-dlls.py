"""Put the DLLs that LibreOffice's Python needs beside it, for the Store package.

program/python.exe starts python-core-*/bin/python.exe and relies on PATH to reach the
Python and Visual C++ DLLs in program/. Windows ignores PATH when a packaged program
looks for DLLs, so without these copies no Word, Excel or PowerPoint file converts.
"""

from pathlib import Path
import re
import shutil
import sys


NEEDED = re.compile(r"(python3\d*|vcruntime\d+(_\w+)?)\.dll", re.IGNORECASE)


def add_python_dlls(office: Path) -> None:
    program = office / "program"
    folders = [python.parent for python in program.glob("python-core-*/bin/python.exe")]
    libraries = [path for path in program.iterdir() if NEEDED.fullmatch(path.name)]
    if not folders or not any(path.name.lower().startswith("python") for path in libraries):
        raise FileNotFoundError(f"LibreOffice's Python is not laid out as expected under {program}.")
    for folder in folders:
        for library in libraries:
            shutil.copyfile(library, folder / library.name)


if __name__ == "__main__":
    add_python_dlls(Path(sys.argv[1]))

"""Windows-safe filenames shared by the single and batch forms."""

from itertools import count
import os
from pathlib import Path
import re


_INVALID = re.compile(r'[<>:"/\\|?*\x00-\x1f]')
_DEVICES = {"CON", "PRN", "AUX", "NUL", "CLOCK$", "CONIN$", "CONOUT$"} | {
    f"{prefix}{number}" for prefix in ("COM", "LPT") for number in "123456789¹²³"
}


def pdf_name(text: str, original: str) -> str:
    """Make a PDF name from edited text, falling back to the source filename."""
    stem = _INVALID.sub("", text).strip().rstrip(" .")
    if stem.lower().endswith(".pdf"):
        stem = stem[:-4].rstrip(" .")
    if not stem:
        stem = _INVALID.sub("", Path(original).stem).strip().rstrip(" .") or "Exhibit"
    if stem.split(".", 1)[0].rstrip().upper() in _DEVICES:
        stem = f"_{stem}"
    # Leave room for the extension and duplicate suffixes within the Windows component limit.
    stem = stem.encode("utf-16-le")[:480].decode("utf-16-le", errors="ignore").rstrip(" .")
    return f"{stem}.pdf"


def numbered_names(first: str, size: int) -> list[str]:
    """Increment only the final number, keeping its width as a minimum."""
    first = first.strip()
    if first.lower().endswith(".pdf"):
        first = first[:-4].rstrip()
    match = re.search(r"[0-9]+$", first)
    if not match:
        raise ValueError("End the first name with a number, for example Annex 001.")
    if len(first.encode("utf-16-le")) > 480:
        raise ValueError("Use a shorter first name.")
    prefix, digits = first[:match.start()], match.group()
    start = int(digits)
    names = []
    for n in range(start, start + size):
        stem = prefix + str(n).zfill(len(digits))
        filename = pdf_name(stem, "")
        if filename != stem + ".pdf":
            raise ValueError("Choose a shorter name without reserved words or invalid filename characters.")
        names.append(filename)
    return names


def available_path(path: Path) -> Path:
    """Find the requested name or its first available numbered variant."""
    if not os.path.lexists(path):
        return path
    for number in count(2):
        candidate = path.with_name(f"{path.stem} ({number}){path.suffix}")
        if not os.path.lexists(candidate):
            return candidate

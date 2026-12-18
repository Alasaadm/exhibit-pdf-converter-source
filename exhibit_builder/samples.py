"""Made-up practice files, so the converter can be tried or shown without opening real case files."""

from __future__ import annotations

from pathlib import Path

from .locations import user_files_folder


SAMPLE_EMAIL = """From: Jane Smith <j.smith@example.org>
To: Mark Ali <m.ali@example.org>
Subject: Notice of delay at berth 4
Date: Mon, 3 Mar 2025 09:30:00 +0000
MIME-Version: 1.0
Content-Type: text/plain; charset=utf-8

Dear Mark,

The vessel will not be able to unload at berth 4 until Thursday. The harbour master has
confirmed that the crane is out of service.

This is a made-up sample message for trying Exhibit PDF Converter.

Kind regards,
Jane
"""


def sample_folder() -> Path:
    return user_files_folder() / "Sample files"


def _pdf(path: Path, title: str, lines: list[str]) -> None:
    import pymupdf

    with pymupdf.open() as document:
        page = document.new_page()
        page.insert_text((72, 96), title, fontsize=18)
        page.insert_textbox(pymupdf.Rect(72, 124, 540, 760), "\n\n".join(lines), fontsize=11)
        page.insert_text((72, 790), "Made-up sample document for trying Exhibit PDF Converter.", fontsize=8)
        document.set_metadata({"title": title})
        document.save(path)


def _photo(path: Path) -> None:
    from PIL import Image, ImageDraw

    image = Image.new("RGB", (900, 600), (196, 220, 238))
    draw = ImageDraw.Draw(image)
    draw.rectangle((0, 380, 900, 600), fill=(52, 96, 140))
    draw.polygon([(120, 250), (780, 250), (700, 400), (200, 400)], fill=(90, 96, 104))
    draw.rectangle((300, 170, 520, 250), fill=(232, 232, 228))
    draw.line((420, 300, 470, 340, 440, 370), fill=(200, 60, 40), width=8)
    draw.text((20, 570), "Made-up sample photo", fill=(255, 255, 255))
    image.save(path)


def make_samples(folder: Path | None = None) -> list[Path]:
    """Write the practice files (replacing older copies) and return them in a sensible order."""
    folder = folder or sample_folder()
    folder.mkdir(parents=True, exist_ok=True)
    email = folder / "Notice of delay.eml"
    email.write_text(SAMPLE_EMAIL, encoding="utf-8")
    charter = folder / "Charter party.pdf"
    _pdf(charter, "Charter party, final version", [
        "Between Harbour Shipping Ltd (the Owners) and Coastal Trading Co (the Charterers).",
        "1. The vessel shall be delivered at berth 4 ready to load.",
        "2. Laytime shall start six hours after notice of readiness is given.",
    ])
    survey = folder / "Survey report.pdf"
    _pdf(survey, "Hull survey report", [
        "Survey carried out on 6 March 2025 after the vessel left berth 4.",
        "Findings: a dent of about 40 cm on the starboard side, above the waterline.",
    ])
    photo = folder / "Hull damage photo.png"
    _photo(photo)
    return [email, charter, survey, photo]

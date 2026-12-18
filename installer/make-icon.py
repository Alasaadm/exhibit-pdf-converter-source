"""Draw the app logo and write exhibit_builder/assets/app.ico and app.png (run with the project's .venv)."""

from pathlib import Path

from PIL import Image, ImageDraw


NAVY = (12, 68, 124, 255)
TAB = (133, 183, 235, 255)
LINE = (180, 190, 204, 255)
WHITE = (255, 255, 255, 255)
ASSETS = Path(__file__).resolve().parents[1] / "exhibit_builder" / "assets"


def logo(size: int, background: bool = True) -> Image.Image:
    """A document with a folded corner and an exhibit tab, on a navy tile."""
    scale = 8
    big = size * scale
    image = Image.new("RGBA", (big, big), (0, 0, 0, 0))
    draw = ImageDraw.Draw(image)
    unit = big / 64
    if background:
        draw.rounded_rectangle((0, 0, big - 1, big - 1), radius=13 * unit, fill=NAVY)
    left, top, right, bottom, fold = 17 * unit, 11 * unit, 45 * unit, 53 * unit, 9 * unit
    draw.rounded_rectangle((right - 2 * unit, 22 * unit, right + 6 * unit, 32 * unit), radius=2 * unit, fill=TAB)
    draw.polygon([(left, top), (right - fold, top), (right, top + fold), (right, bottom), (left, bottom)],
                 fill=WHITE)
    draw.polygon([(right - fold, top), (right - fold, top + fold), (right, top + fold)], fill=LINE)
    for y in (27, 34, 41):
        draw.rounded_rectangle((left + 5 * unit, y * unit, right - 6 * unit, (y + 3) * unit),
                               radius=1.5 * unit, fill=LINE)
    return image.resize((size, size), Image.LANCZOS)


def main() -> None:
    ASSETS.mkdir(parents=True, exist_ok=True)
    sizes = (16, 20, 24, 32, 40, 48, 64, 128, 256)
    largest = logo(256)
    largest.save(ASSETS / "app.ico", sizes=[(s, s) for s in sizes],
                 append_images=[logo(s) for s in sizes[:-1]])
    logo(64).save(ASSETS / "app.png")
    print("Wrote", ASSETS / "app.ico", "and", ASSETS / "app.png")


if __name__ == "__main__":
    main()

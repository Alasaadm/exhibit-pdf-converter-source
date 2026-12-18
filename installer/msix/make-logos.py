"""Write the package's logo files from the app logo (run with the project's .venv)."""

import importlib.util
from pathlib import Path
import sys


SPEC = importlib.util.spec_from_file_location("make_icon", Path(__file__).resolve().parents[1] / "make-icon.py")
ICON = importlib.util.module_from_spec(SPEC)
SPEC.loader.exec_module(ICON)


def main(target: Path) -> None:
    target.mkdir(parents=True, exist_ok=True)
    for name, size in (("StoreLogo", 50), ("Square44x44Logo", 44), ("Square150x150Logo", 150)):
        ICON.logo(size).save(target / f"{name}.png")
    # Sizes the taskbar and Start menu show without a coloured plate behind them.
    for size in (16, 24, 32, 48, 256):
        ICON.logo(size).save(target / f"Square44x44Logo.targetsize-{size}_altform-unplated.png")


if __name__ == "__main__":
    main(Path(sys.argv[1]))

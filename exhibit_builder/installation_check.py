"""Run local, synthetic conversions against the files installed by Setup."""

import json
from pathlib import Path

import pymupdf

from .mail import find_edge
from .office import _find_soffice
from .pipeline import convert


def check(inputs: str, output: str) -> int:
    root = Path(output)
    root.mkdir(parents=True, exist_ok=True)
    results: dict[str, list[str]] = {}
    report: dict[str, object] = {"pdf_engine": pymupdf.version, "results": results}
    exit_code = 0
    try:
        report["office"] = str(_find_soffice())
        report["browser"] = str(find_edge())
        for name in ("Word.docx", "Wide.xlsx", "Review.eml", "Review.msg", "Rich text.msg"):
            result = convert(
                Path(inputs) / name, root / (name + ".pdf"), "المرفق الأول", overwrite=True,
            )
            results[name] = list(result.warnings)
    except Exception as error:
        report["error"] = str(error)
        exit_code = 1
    (root / "installation-check.json").write_text(
        json.dumps(report, ensure_ascii=False, indent=2), encoding="utf-8",
    )
    return exit_code

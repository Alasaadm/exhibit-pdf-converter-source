"""Suggest a one-sentence description of each exhibit for the annex."""

from __future__ import annotations

from datetime import datetime
from pathlib import Path
import re

from .quicklook import Person, Summary, long_date


# The citation given to a file added to a report batch as an exhibit of its own.
ADDED_CITATION = "(Not cited in the report)"
LEAD_IN = re.compile(r"^(?:see also|see,? e\.g\.,?|see|e\.g\.,?|cf\.?|compare|also|and)\s+", re.I)
REFERENCE = re.compile(
    r"(?:[,،:;]\s*|\s+)\b(?:pages?|pp|p|paras?|paragraphs?)\b\.?\s*\d+(?:\s*[-–—]\s*\d+)?"
    r"(?:\s*,\s*\d+(?:\s*[-–—]\s*\d+)?)*(?:\s*,?\s*et\.?\s*seq\.?)?", re.I,
)
COMMENTARY = re.compile(
    r",\s*(?:in which|where|which|whereby|confirming|showing|stating|noting|describing|explaining|"
    r"including|indicating|demonstrating|according to which|as\b)|,\s*(?:a|an)\s", re.I,
)
SEVERAL = re.compile(
    r",\s*(?:see also|see|compare|cf\.?)\s|,\s*(?:Email|E-mail|Transcript|Transcripts|Extract|Picture|"
    r"Screenshot|Letter|Memo|Memorandum|Report|Contract|Minutes|Invoice|Annex)\b|"
    r"\band\s+(?:Email|E-mail|Transcript|Extract|Picture|Screenshot|Letter|Memo|Contract|Minutes)\b|"
    r"\b(?:19|20)\d\d\s+and\s+(?:19|20)\d\d\b", re.I,
)
MONTHS = "January|February|March|April|May|June|July|August|September|October|November|December"
DATE_IN_TEXT = re.compile(
    rf"\b(?:(?P<day>\d{{1,2}})\s+(?P<month>{MONTHS})\s+(?P<year>\d{{4}})|"
    rf"(?P<month2>{MONTHS})\s+(?P<day2>\d{{1,2}}),?\s+(?P<year2>\d{{4}}))\b", re.I,
)
EMAIL_WORD = re.compile(r"\be-?mails?\b", re.I)
SEVERAL_EMAILS = re.compile(r"\b(?:exchanges?|chains?|threads?|correspondence|emails)\b", re.I)


def base_wording(citation: str) -> tuple[str, bool, bool]:
    """Tidy a citation for the annex. Returns (text, tidied, several). Not used for matching."""
    text = " ".join(citation.split())
    if text.startswith("(") and text.endswith(")"):
        text = text[1:-1].strip()
    tidied = False
    while (lead := LEAD_IN.match(text)) and lead.end() < len(text):
        text = text[lead.end():]
        tidied = True
    commentary = COMMENTARY.search(text)
    scope = text[:commentary.start()] if commentary else text
    references = list(REFERENCE.finditer(scope))
    several = bool(SEVERAL.search(scope))
    for before, after in zip(references, references[1:]):
        if re.search(r"[^\W\d_]{2,}", scope[before.end():after.start()].replace(" and ", " ")):
            several = True  # Words between two page references name another document.
    if several:
        result = scope
        if references and not scope[references[-1].end():].strip(" .,;"):
            result = scope[:references[-1].start()]
        return result.strip(" ,;"), tidied or bool(commentary), True
    if references:
        result = text[:references[0].start()]
        rest = text[references[0].end():].strip(" .,;")
        tidied = tidied or bool(rest)
    else:
        result = scope
        tidied = tidied or bool(commentary)
    return result.strip(" ,;"), tidied, False


def _sentence(text: str) -> str:
    text = text.strip()
    if not text:
        return ""
    text = text[0].upper() + text[1:]
    return text if text[-1] in ".?!" else text + "."


def _name(person: Person) -> str:
    name = person.name
    if name.count(",") == 1:
        last, first = (part.strip() for part in name.split(","))
        if last and first and "@" not in name:
            name = f"{first} {last}"
    return name or person.address


def _recipients(people: list[Person]) -> str:
    names = [_name(person) for person in people]
    if len(names) <= 2:
        return " and ".join(names)
    return f"{names[0]} and {len(names) - 1} others"


def _cited_date(text: str):
    found = DATE_IN_TEXT.search(text)
    if not found:
        return None
    day = found.group("day") or found.group("day2")
    month = found.group("month") or found.group("month2")
    year = found.group("year") or found.group("year2")
    try:
        return datetime.strptime(f"{day} {month} {year}", "%d %B %Y").date()
    except ValueError:
        return None


def _email_line(email) -> str:
    text = f"Email from {_name(email.sender)} to {_recipients(email.to)}"
    if email.date:
        text += f", dated {long_date(email.date)}"
    return text


def describe_file(summary: Summary | None, path: Path | None = None) -> str:
    """A description taken from the file alone, for a batch or file that has no report behind it."""
    email = summary.email if summary else None
    if email and email.sender and email.to:
        return _sentence(_email_line(email))
    if summary and summary.title:
        return _sentence(summary.title)
    path = summary.path if summary else path
    return _sentence(path.stem) if path else ""


def suggest(exhibit, summary: Summary | None) -> tuple[str, bool, str]:
    """Return (description, needs_check, reason). exhibit may be None for a file added by hand."""
    if exhibit is None or not exhibit.citations:
        return describe_file(summary), True, "This file is not cited in the report."
    citations = exhibit.citations
    if all(row.text == ADDED_CITATION for row in citations):
        return describe_file(summary, exhibit.file), True, "Added to the batch. The report does not cite it."
    base, tidied, several = base_wording(citations[0].text)
    reasons = []
    if several:
        reasons.append("This citation may name more than one document.")
    elif tidied:
        reasons.append("Shortened from the report wording.")
    if len({base_wording(row.text)[0].casefold() for row in citations}) > 1:
        reasons.append("The report uses different wordings for this exhibit.")
    if exhibit.file is None or exhibit.problem in ("No file", "Unclear"):
        return _sentence(base), True, " ".join(["No file.", *reasons])
    if summary is None or not summary.readable:
        reasons.append("The file could not be read.")
    text = base
    email = summary.email if summary else None
    if email and EMAIL_WORD.search(base) and not several:
        if SEVERAL_EMAILS.search(base):
            reasons.append("This may cover several emails.")
        elif email.sender and email.to:
            text = f"Email from {_name(email.sender)} to {_recipients(email.to)}"
            if email.date:
                text += f", dated {long_date(email.date)}"
            cited = _cited_date(base)
            if cited and email.date and cited != email.date.date():
                reasons.append(f"The report says {long_date(datetime.combine(cited, datetime.min.time()))}. "
                               f"The email is dated {long_date(email.date)}.")
    return _sentence(text), bool(reasons), " ".join(reasons)

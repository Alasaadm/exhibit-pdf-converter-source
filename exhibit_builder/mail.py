"""Load EML and Outlook MSG files and lay out their message pages offline."""

from __future__ import annotations

import asyncio
import base64
import binascii
import io
import mimetypes
import os
import quopri
import re
from secrets import token_hex
from collections import Counter
from dataclasses import dataclass, field
from email import policy
from email.message import EmailMessage as MimeMessage
from email.parser import BytesParser
from email.utils import parseaddr
from html import escape
from pathlib import Path
from urllib.parse import unquote, unquote_to_bytes, urljoin, urlsplit

from bs4 import BeautifulSoup, Comment, Tag, UnicodeDammit
from PIL import Image, ImageOps


HEADER_FIELDS = ("From", "To", "Cc", "Date", "Subject")
ATTACHED_EMAIL_TYPES = {"message/rfc822", "message/global"}
RTF_TYPES = {"text/rtf", "application/rtf", "application/x-rtf"}
INLINE_IMAGE_FORMATS = ("PNG", "JPEG", "GIF", "WEBP", "BMP", "TIFF", "ICO")
ATTACHMENT_HOST = "exhibit-attachment.invalid"
ATTACHMENT_URI_PREFIX = f"https://{ATTACHMENT_HOST}/open/{token_hex(16)}/"
LINK_SCHEMES = {"http", "https", "mailto", "ftp", "tel", "sms"}
PLAIN_URL = re.compile(r"(?:https?://|ftp://|mailto:)[^\s<>'\"]+", re.IGNORECASE)
HEADER_END = re.compile(rb"\r\n\r\n|\n\n|\r\r|\A(?:\r\n|\n|\r)")
RENDERABLE_TAGS = {
    "a", "abbr", "b", "bdi", "bdo", "blockquote", "br", "caption", "center",
    "code", "col", "colgroup", "dd", "del", "div", "dl", "dt", "em", "font",
    "h1", "h2", "h3", "h4", "h5", "h6", "hr", "i", "img", "li", "ol", "p",
    "pre", "s", "small", "span", "strike", "strong",
    "sub", "sup", "table", "tbody", "td", "tfoot", "th", "thead", "tr", "u", "ul",
}
DISCARD_TAGS = {
    "audio", "canvas", "head", "iframe", "math", "noscript", "object", "script",
    "style", "svg", "template", "video",
}
LAYOUT_ATTRIBUTES = {
    "align", "alt", "bgcolor", "border", "cellpadding", "cellspacing", "class",
    "color", "colspan", "dir", "face", "height", "id", "lang", "name", "rowspan",
    "size", "start", "style", "title", "valign", "value", "width",
}
BODY_ATTRIBUTES = {"class", "dir", "lang", "style"}
CONTENT_POLICY = (
    "default-src 'none'; img-src data:; style-src 'unsafe-inline'; base-uri 'none'; "
    "form-action 'none'; object-src 'none'; frame-src 'none'"
)
EDGE_ARGUMENTS = [
    "--disable-background-networking", "--disable-component-update", "--disable-quic",
    "--disable-sync", "--no-first-run", "--no-pings", "--disable-breakpad",
    "--proxy-server=http://127.0.0.1:9", "--proxy-bypass-list=<-loopback>",
    "--host-resolver-rules=MAP * ~NOTFOUND",
]
EMAIL_CSS = """
@font-face { font-family: Exhibit Arabic; src: local("Segoe UI"); font-weight: 400;
             unicode-range: U+0020, U+00A0, U+0600-06FF, U+0750-077F, U+0870-08FF, U+FB50-FDFF, U+FE70-FEFF; }
@font-face { font-family: Exhibit Arabic; src: local("Segoe UI Bold"); font-weight: 700;
             unicode-range: U+0020, U+00A0, U+0600-06FF, U+0750-077F, U+0870-08FF, U+FB50-FDFF, U+FE70-FEFF; }
@page { size: Letter; margin: 0.65in 0.75in; }
html { print-color-adjust: exact; }
body { margin: 0; font: 11pt "Exhibit Arabic", Calibri, Aptos, Arial, sans-serif; color: black; }
a { color: #0563c1; text-decoration: underline; }
.memo-heading { margin: 0 0 9pt; padding-bottom: 5pt; border-bottom: 1pt solid black;
                font-size: 16pt; line-height: 1.1; text-align: start; }
.memo-details { border-collapse: collapse; margin-bottom: 20pt; }
.memo-details th { min-width: 53pt; padding: 0 7pt 2pt 0; text-align: left; vertical-align: top; }
.memo-details td { padding: 0 0 2pt; overflow-wrap: anywhere; }
.memo-attachment { unicode-bidi: isolate; }
.memo-unavailable { color: #444; }
#memo-message { overflow-wrap: break-word; }
#memo-message img { max-width: 100%; max-height: 8.5in; object-fit: contain; }
#memo-message table { max-width: 100%; }
#memo-message pre, .plain-text { white-space: pre-wrap; }
.plain-line { min-height: 1em; text-align: start; }
"""


@dataclass(frozen=True)
class EmailAttachment:
    filename: str
    data: bytes


@dataclass
class EmailMessage:
    headers: dict[str, str]
    html: str = ""
    plain: str = ""
    rtf: bytes = b""
    attachments: list[EmailAttachment] = field(default_factory=list)
    inline_images: dict[str, bytes] = field(default_factory=dict)
    unavailable: list[str] = field(default_factory=list)
    warnings: list[str] = field(default_factory=list)


def attachment_uri(index: int) -> str:
    """A temporary link target for the attachment at a zero-based list index."""
    return f"{ATTACHMENT_URI_PREFIX}{index}"


def load_email(source: Path) -> EmailMessage:
    if source.suffix.lower() == ".eml":
        return _load_eml(source)
    if source.suffix.lower() == ".msg":
        return _load_msg(source)
    raise ValueError(f"Unsupported email format: {source.suffix}")


def _cid(value: str | None) -> str:
    cid = unquote(value or "").strip(" \t\r\n\x00<>").casefold()
    return f"cid:{cid}" if cid else ""


def _image_key(source: str) -> str:
    source = source.strip()
    return _cid(source[4:]) if source[:4].lower() == "cid:" else source


def _image_refs(html: str) -> set[str]:
    soup = BeautifulSoup(html, "html.parser")
    base_tag = soup.find("base", href=True)
    base = _web_link(base_tag["href"]) if base_tag else ""
    sources = [tag["src"] for tag in soup.find_all(("img", "v:imagedata"), src=True)]
    return {_image_key(source) for source in sources} | {
        absolute for source in sources if base and (absolute := _web_link(source, base))
    }


def _filename(name: str | None, index: int, suffix: str = ".bin") -> str:
    # An attachment can contain a sender's full path. Only its basename is useful.
    basename = re.split(r"[/\\]", name or "")[-1].strip()
    basename = "".join(character for character in basename if character.isprintable())
    return basename if basename not in {"", ".", ".."} else f"Attachment {index}{suffix}"


def _unavailable(message: EmailMessage, name: str) -> None:
    message.unavailable.append(name)
    message.warnings.append(f"{name}: attachment data could not be recovered from the email.")


def _mime_body(raw: bytes) -> bytes:
    separator = HEADER_END.search(raw)
    return raw[separator.end():] if separator else b""


def _mime_parts(part: MimeMessage, raw: bytes):
    """Walk outer MIME parts alongside their bytes, without descending into attached emails."""
    if part.get_content_maintype() != "multipart" or part.is_attachment():
        yield part, raw
        return

    boundary = part.get_boundary()
    payload = _mime_body(raw)
    if not boundary:
        return
    delimiter = re.compile(
        rb"(?m)^--" + re.escape(boundary.encode("ascii", "replace")) + rb"(--)?[ \t]*(?:\r\n|\n|\r|\Z)"
    )
    boundaries = list(delimiter.finditer(payload))
    for index, child in enumerate(part.iter_parts()):
        child_bytes = b""
        if index < len(boundaries):
            end = boundaries[index + 1].start() if index + 1 < len(boundaries) else len(payload)
            child_bytes = payload[boundaries[index].end():end]
            if index + 1 < len(boundaries):
                # The line break immediately preceding a MIME boundary belongs to the delimiter.
                child_bytes = re.sub(rb"(?:\r\n|\n|\r)\Z", b"", child_bytes, count=1)
        yield from _mime_parts(child, child_bytes)


def _attachment_bytes(part: MimeMessage, raw: bytes) -> bytes | None:
    if part.get_content_type() in ATTACHED_EMAIL_TYPES:
        if not raw:
            return None
        data = _mime_body(raw)
        transfer_encoding = str(part.get("Content-Transfer-Encoding", "")).strip().lower()
        if transfer_encoding == "base64":
            try:
                return base64.b64decode(data)
            except binascii.Error:
                return None
        return quopri.decodestring(data) if transfer_encoding == "quoted-printable" else data
    if part.get_content_maintype() == "multipart":
        return raw or None
    return part.get_payload(decode=True)


def _load_eml(source: Path) -> EmailMessage:
    raw = source.read_bytes()
    parsed = BytesParser(policy=policy.default).parsebytes(raw)
    message = EmailMessage({label: str(parsed.get(label, "")) for label in HEADER_FIELDS})
    parts = list(_mime_parts(parsed, raw))
    body = parsed.get_body(preferencelist=("html", "plain"))
    if body is not None:
        try:
            content = body.get_content(errors="replace")
        except LookupError:
            content = UnicodeDammit(body.get_payload(decode=True) or b"").unicode_markup or ""
        if body.get_content_type() == "text/html":
            message.html = content
        else:
            message.plain = content

    rtf_part = None
    if not message.html:
        rtf_part = next(
            (part for part, _ in parts if part.get_content_type() in RTF_TYPES
             and not part.is_attachment() and not part.get_filename()),
            None,
        )
        if rtf_part is not None:
            message.rtf = rtf_part.get_payload(decode=True) or b""

    references = _image_refs(message.html)
    for index, (part, wire_bytes) in enumerate(parts, 1):
        if part is parsed or part is body or part is rtf_part:
            continue
        filename = part.get_filename()
        media_type = part.get_content_type()
        location = str(part.get("Content-Location", "")).strip()
        keys = {_cid(part.get("Content-ID")), location} - {""}
        if media_type.startswith("image/") and keys & references:
            image_data = _attachment_bytes(part, wire_bytes)
            if image_data is not None:
                for key in keys:
                    message.inline_images.setdefault(key, image_data)
            if not part.is_attachment():
                continue
        if not (filename or part.is_attachment() or not media_type.startswith("text/")):
            continue
        suffix = ".eml" if media_type in ATTACHED_EMAIL_TYPES else mimetypes.guess_extension(media_type)
        name = _filename(filename, index, suffix or ".bin")
        data = _attachment_bytes(part, wire_bytes)
        if data is None:
            _unavailable(message, name)
        else:
            message.attachments.append(EmailAttachment(name, data))
    return message


def _load_msg(source: Path) -> EmailMessage:
    import extract_msg
    from extract_msg.enums import DeencapType, ErrorBehavior
    from extract_msg.msg_classes import MessageBase, MessageSigned

    behavior = ErrorBehavior.ATTACH_SUPPRESS_ALL | ErrorBehavior.RTFDE
    with extract_msg.openMsg(source, errorBehavior=behavior) as parsed:
        if not isinstance(parsed, MessageBase):
            raise ValueError("This Outlook file does not contain an email message.")
        if not parsed.headerInit:
            _ = parsed.header  # Initialize the original transport headers before reading sender.
        headers = {
            "From": parsed.sender or "",
            "To": parsed.to or "",
            "Cc": parsed.cc or "",
            "Date": str(parsed.header.get("Date") or parsed.date or ""),
            "Subject": parsed.subject or str(parsed.header.get("Subject", "")),
        }
        raw_html = parsed.getStream("__substg1.0_10130102")
        if not raw_html and isinstance(parsed, MessageSigned):
            raw_html = parsed.htmlBody
        rtf = b"" if raw_html else parsed.rtfBody or b""
        if rtf:
            raw_html = parsed.deencapsulateBody(rtf, DeencapType.HTML)
        html = raw_html if isinstance(raw_html, str) else (
            UnicodeDammit(raw_html, is_html=True).unicode_markup if raw_html else ""
        )
        message = EmailMessage(
            {key: value.strip("\x00") for key, value in headers.items()},
            html=(html or "").strip("\x00"),
            plain=(parsed.body or "").strip("\x00"),
            rtf=b"" if raw_html else rtf,
        )
        references = _image_refs(message.html)
        for index, item in enumerate(parsed.attachments, 1):
            try:
                display_name = item.longFilename or item.shortFilename or item.getFilename()
            except (AttributeError, NotImplementedError):
                display_name = getattr(item, "displayName", None)
            name = _filename(display_name, index)
            try:
                data = item.data
                if hasattr(data, "exportBytes"):
                    data = data.exportBytes()
                    message.warnings.append(
                        f"{name}: the nested Outlook message was saved from its stored properties."
                    )
            except (OSError, ValueError, RuntimeError):
                data = None
            if not isinstance(data, bytes):
                _unavailable(message, name)
                continue
            location = (item.getStringStream("__substg1.0_3713") or "").strip(" \x00")
            keys = {_cid(item.cid), location} - {""}
            if keys & references:
                for key in keys:
                    message.inline_images.setdefault(key, data)
                if item.hidden:
                    continue
            message.attachments.append(EmailAttachment(name, data))
        return message


def _web_link(value: str, base: str = "") -> str:
    value = value.strip()
    if not value or any(ord(character) < 32 for character in value):
        return ""
    try:
        value = urljoin(base, value) if base else value
        parts = urlsplit(value)
    except ValueError:
        return ""
    host = (parts.hostname or "").rstrip(".").casefold()
    return value if parts.scheme.lower() in LINK_SCHEMES and host != ATTACHMENT_HOST else ""


def _plain_html(body: str) -> str:
    segments = []
    previous = 0
    for match in PLAIN_URL.finditer(body):
        target = match.group().rstrip(".,;:!?]")
        while target.endswith(")") and target.count(")") > target.count("("):
            target = target[:-1]
        if _web_link(target):
            segments.append(escape(body[previous:match.start()]))
            segments.append(f'<a href="{escape(target)}">{escape(target)}</a>')
            previous = match.start() + len(target)
    segments.append(escape(body[previous:]))
    return "".join(segments)


def _image_bytes(source: str, stored: dict[str, bytes]) -> bytes | None:
    if not source.lower().startswith("data:image/"):
        return stored.get(_image_key(source))
    description, separator, content = source.partition(",")
    if not separator:
        return None
    try:
        data = unquote_to_bytes(content)
        return base64.b64decode(data) if description.lower().endswith(";base64") else data
    except (ValueError, binascii.Error):
        return None




def _embed_image(soup: BeautifulSoup, image: Tag, stored: dict[str, bytes], base: str) -> None:
    source = image.get("src", "").strip()
    data = _image_bytes(source, stored)
    if data is None and base:
        data = stored.get(_web_link(source, base))
    if data is not None:
        try:
            # Decode only raster formats. SVG and helper-backed formats can reference other files.
            with Image.open(io.BytesIO(data), formats=INLINE_IMAGE_FORMATS) as original:
                raster = ImageOps.exif_transpose(original)
                buffer = io.BytesIO()
                raster.convert("RGBA").save(buffer, format="PNG")
            image.name = "img"
            image.attrs = {key: value for key, value in image.attrs.items() if key in LAYOUT_ATTRIBUTES}
            image["src"] = "data:image/png;base64," + base64.b64encode(buffer.getvalue()).decode("ascii")
            return
        except (OSError, ValueError, Image.DecompressionBombError):
            description = "Stored image could not be rendered"
    else:
        description = "Image omitted because its data is unavailable locally"
    label = image.get("alt", "").strip()
    replacement = soup.new_tag("span")
    replacement["class"] = "memo-unavailable"
    replacement.string = f"[{description}: {label}]" if label else f"[{description}]"
    image.replace_with(replacement)


def _html_body(html: str, stored: dict[str, bytes]) -> tuple[str, str]:
    """Keep inert email formatting and rewrite all image bytes as inline rasters."""
    soup = BeautifulSoup(html, "html.parser")
    root = soup.body or soup
    base_tag = soup.find("base", href=True)
    base = _web_link(base_tag["href"]) if base_tag else ""
    styles = "\n".join(style.get_text() for style in soup.find_all("style"))
    # Scope message styles to the body region so they cannot restyle the print memo.
    styles = re.sub(r"</style", r"<\\/style", styles, flags=re.IGNORECASE)
    scoped_styles = f"<style>@scope (#memo-message) {{ {styles} }}</style>" if styles else ""

    for comment in root.find_all(string=lambda text: isinstance(text, Comment)):
        comment.extract()
    for element in root.find_all(True):
        if not element.name or element.parent is None:
            continue
        if element.name in DISCARD_TAGS:
            element.decompose()
            continue
        if element.name in {"img", "v:imagedata"}:
            _embed_image(soup, element, stored, base)
            continue
        if element.name not in RENDERABLE_TAGS:
            if element.is_empty_element:
                element.decompose()
            elif element.parent is not None:
                element.unwrap()
            continue
        attrs = {key: value for key, value in element.attrs.items() if key in LAYOUT_ATTRIBUTES}
        if element.name == "a":
            link = element.get("href", "").strip()
            link = link if link.startswith("#") else _web_link(link, base)
            if link:
                attrs["href"] = link
        element.attrs = attrs

    region = soup.new_tag("div")
    region.attrs = {key: val for key, val in getattr(root, "attrs", {}).items() if key in BODY_ATTRIBUTES}
    region.attrs.update({"id": "memo-message", "dir": region.get("dir", "auto")})
    for child in list(root.contents):
        region.append(child.extract())
    return str(region), scoped_styles


def _body_region(message: EmailMessage, output: Path) -> tuple[str, str]:
    if message.html:
        return _html_body(message.html, message.inline_images)
    if message.rtf:
        from .mail_rtf import convert_rtf_body

        try:
            html, images = convert_rtf_body(message.rtf, output.parent, message.warnings)
        except (OSError, ValueError, RuntimeError) as exc:
            if not message.plain:
                raise ValueError(f"The rich-text email body could not be converted. {exc}") from exc
            message.warnings.append("The rich-text body could not be converted. Used the message's plain-text copy.")
        else:
            return _html_body(html, images)
    if not message.plain:
        return '<div id="memo-message" class="memo-unavailable">[No message body]</div>', ""
    lines = message.plain.replace("\r\n", "\n").replace("\r", "\n").split("\n")
    body_lines = "".join(f'<div class="plain-line" dir="auto">{_plain_html(line)}</div>' for line in lines)
    return f'<div id="memo-message" class="plain-text">{body_lines}</div>', ""


def _attachment_names(message: EmailMessage) -> str:
    duplicates = Counter(attachment.filename.casefold() for attachment in message.attachments)
    listed = Counter()
    entries = []
    for index, attachment in enumerate(message.attachments):
        key = attachment.filename.casefold()
        listed[key] += 1
        note = f" (copy {listed[key]} of {duplicates[key]})" if duplicates[key] > 1 else ""
        entries.append(
            f'<span class="memo-attachment"><a href="{attachment_uri(index)}" dir="auto">'
            f'{escape(attachment.filename)}</a>{note}</span>'
        )
    entries.extend(
        f'<span class="memo-unavailable">{escape(name)} (file data unavailable)</span>'
        for name in message.unavailable
    )
    return "; ".join(entries)


def _memo_html(message: EmailMessage, output: Path) -> str:
    raw_sender = message.headers.get("From", "")
    display_name, email_address = parseaddr(raw_sender)
    sender_name = (display_name or email_address) if "@" in email_address or "<" in raw_sender else raw_sender
    sender = escape(sender_name or raw_sender or "Unknown sender")
    rows = [
        f'<tr><th scope="row">{label}:</th><td dir="auto">{escape(message.headers.get(key) or "")}</td></tr>'
        for label, key in (("From", "From"), ("Sent", "Date"), ("To", "To"), ("Cc", "Cc"), ("Subject", "Subject"))
    ]
    attachments = _attachment_names(message)
    rows.append(f'<tr><th scope="row">Attachments:</th><td>{attachments}</td></tr>')
    body, styles = _body_region(message, output)
    return (
        '<!doctype html><html lang="en"><head><meta charset="utf-8">'
        f'<meta http-equiv="Content-Security-Policy" content="{escape(CONTENT_POLICY, quote=True)}">'
        f"<style>{EMAIL_CSS}</style>{styles}</head><body>"
        f'<h1 class="memo-heading" dir="auto">{sender}</h1>'
        f'<table class="memo-details">{"".join(rows)}</table>{body}</body></html>'
    )


def find_edge() -> Path:
    """Locate the system browser without opening a profile or downloading anything."""
    configured = os.environ.get("EXHIBIT_EDGE")
    if configured:
        path = Path(configured).expanduser()
        if path.is_file():
            return path.resolve()
        raise FileNotFoundError("EXHIBIT_EDGE does not point to an installed Microsoft Edge executable.")
    from .runtime import installed_programs

    installed = installed_programs()
    if installed is not None:
        bundled = installed / "Chromium/chrome-headless-shell.exe"
        if bundled.is_file():
            return bundled
    roots = [os.environ.get(key) for key in ("ProgramFiles(x86)", "ProgramW6432", "ProgramFiles", "LocalAppData")]
    for root in roots:
        if root:
            candidate = Path(root) / "Microsoft/Edge/Application/msedge.exe"
            if candidate.is_file():
                return candidate
    raise FileNotFoundError("Microsoft Edge was not found. Install Edge or set EXHIBIT_EDGE during setup.")


async def _print_pdf(edge: Path, html: str, output: Path) -> None:
    from playwright.async_api import async_playwright
    from .runtime import external_programs

    # Playwright controls the installed Edge through a process pipe and uses a
    # temporary browser profile. It does not read the user's normal Edge profile.
    with external_programs():
        async with async_playwright() as driver:
            browser = await driver.chromium.launch(
                executable_path=edge, headless=True, chromium_sandbox=True,
                args=EDGE_ARGUMENTS, timeout=20000,
            )
            try:
                async with await browser.new_context(
                    offline=True, java_script_enabled=False,
                    accept_downloads=False, service_workers="block",
                ) as context:
                    await context.route("**/*", lambda route: route.abort())
                    page = await context.new_page()
                    await page.set_content(html, wait_until="load", timeout=20000)
                    await page.pdf(path=output, prefer_css_page_size=True, print_background=True)
            finally:
                await browser.close()


def render_email(message: EmailMessage, output: Path) -> None:
    """Print an Outlook-style memo whose attachment markers are replaced by the PDF assembler."""
    edge = find_edge()
    markup = _memo_html(message, output)

    async def print_with_deadline() -> None:
        await asyncio.wait_for(_print_pdf(edge, markup, output), timeout=60)

    try:
        asyncio.run(print_with_deadline())
    except TimeoutError as exc:
        raise ValueError("The local browser timed out while printing this email.") from exc

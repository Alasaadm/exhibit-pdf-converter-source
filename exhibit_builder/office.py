"""Export documents through an isolated, headless LibreOffice process."""

from hashlib import sha256
import json
import os
import shutil
import subprocess
import sys
import tempfile
from itertools import chain
from pathlib import Path
from threading import Lock
from uuid import uuid4
from urllib.parse import urljoin, urlsplit
from xml.sax.saxutils import quoteattr
from zipfile import BadZipFile, ZipFile

from defusedxml import ElementTree
from xml.etree.ElementTree import tostring

from .locations import app_data_folder
from .runtime import external_programs, installed_programs


CALC_EXTENSIONS = {".xls", ".xlsx", ".ods", ".csv", ".ots"}
FILTERS = {
    **dict.fromkeys((".doc", ".docx", ".odt", ".ott", ".rtf", ".txt"), "writer_pdf_Export"),
    **dict.fromkeys(CALC_EXTENSIONS, "calc_pdf_Export"),
    **dict.fromkeys((".ppt", ".pptx", ".odp", ".otp"), "impress_pdf_Export"),
    **dict.fromkeys((".odg", ".otg"), "draw_pdf_Export"),
}
OOXML_EXTENSIONS = {".docx", ".xlsx", ".pptx"}
# Seconds the helper may take to start LibreOffice, open the file and export it.
EXPORT_TIMEOUT = 180
_TEMPLATE_LOCK = Lock()
_TEMPLATE_FAILED: set[Path] = set()

SCRIPTING = "/org.openoffice.Office.Common/Security/Scripting"
PROFILE_SETTINGS = {
    SCRIPTING: {
        "DisableMacrosExecution": "true",
        "DisableActiveContent": "true",
        "BlockUntrustedRefererLinks": "true",
    },
    "/org.openoffice.Office.Calc/Content/Update": {"Link": "1"},
    "/org.openoffice.Office.Writer/Content/Update": {"Link": "1"},
    "/org.openoffice.Inet/Settings": {
        "ooInetProxyType": "2",
        "ooInetHTTPProxyName": "127.0.0.1", "ooInetHTTPProxyPort": "9",
        "ooInetHTTPSProxyName": "127.0.0.1", "ooInetHTTPSProxyPort": "9",
        "ooInetNoProxy": "",
    },
    "/org.openoffice.Office.Jobs/Jobs/org.openoffice.Office.Jobs:Job['UpdateCheck']/Arguments": {
        "AutoCheckEnabled": "false",
    },
}


def _find_soffice() -> Path:
    configured = os.environ.get("EXHIBIT_SOFFICE")
    if configured:
        path = Path(configured).expanduser()
        if path.is_file():
            return path.resolve()
        raise FileNotFoundError("EXHIBIT_SOFFICE does not point to a LibreOffice executable.")

    if os.name == "nt":
        installed = installed_programs()
        folders = [
            Path(os.environ[env]) / "LibreOffice" / "program"
            for env in ("ProgramW6432", "ProgramFiles", "ProgramFiles(x86)")
            if os.environ.get(env)
        ]
        folders.append(Path.home() / "AppData/Local/Programs/LibreOffice/program")
        if installed is not None:
            folders.insert(0, installed / "LibreOffice/program")
        else:
            folders.append(Path(__file__).resolve().parents[1] / ".setup/LibreOffice/program")
        local = (folder / filename for folder in folders for filename in ("soffice.com", "soffice.exe"))
        commands = ("soffice.com", "soffice.exe")
    else:
        local = ()
        commands = ("libreoffice", "soffice")

    for path in chain(local, (Path(found) for name in commands if (found := shutil.which(name)))):
        if path.is_file():
            return path
    raise FileNotFoundError("LibreOffice was not found. Install it or set EXHIBIT_SOFFICE, then try again.")


def _write_profile(profile: Path) -> None:
    user = profile / "user"
    user.mkdir(parents=True, exist_ok=True)
    settings = [
        f'<item oor:path={quoteattr(path)}><prop oor:name="{name}" oor:op="fuse">'
        f'<value>{value}</value></prop></item>'
        for path, properties in PROFILE_SETTINGS.items()
        for name, value in properties.items()
    ]
    xml = '<oor:items xmlns:oor="http://openoffice.org/2001/registry">' + "".join(settings) + "</oor:items>"
    (user / "registrymodifications.xcu").write_text(xml, encoding="utf-8")


def _local_office_copy(source: Path, target: Path, rebase_links: bool) -> int:
    """Remove linked resources from a temporary package while keeping hyperlink relationships."""
    replacements = {}
    removed = 0
    with ZipFile(source) as package:
        if "[Content_Types].xml" not in package.namelist():
            raise ValueError("The file does not contain a valid Office document package.")
        for member in package.infolist():
            if not member.filename.endswith(".rels"):
                continue
            relationships = ElementTree.fromstring(package.read(member))
            changed = False
            for relationship in list(relationships):
                if relationship.get("TargetMode", "").casefold() != "external":
                    continue
                if not relationship.get("Type", "").endswith("/hyperlink"):
                    relationships.remove(relationship)
                    removed += 1
                    changed = True
                elif rebase_links:
                    link = relationship.get("Target", "")
                    if link and not link.startswith("#") and not urlsplit(link).scheme:
                        relationship.set("Target", urljoin(source.as_uri(), link.replace("\\", "/")))
                        changed = True
            if changed:
                replacements[member.filename] = tostring(relationships, encoding="utf-8", xml_declaration=True)
        if replacements:
            with ZipFile(target, "w") as local:
                for member in package.infolist():
                    replacement = replacements.get(member.filename)
                    if replacement is not None:
                        local.writestr(member, replacement)
                    else:
                        with package.open(member) as original, local.open(member, "w") as output:
                            shutil.copyfileobj(original, output)
    if not replacements:
        shutil.copyfile(source, target)
    return removed


def _stop(process: subprocess.Popen, flags: int) -> None:
    """End LibreOffice and its child process if it has not exited on its own."""
    if process.poll() is None:
        try:
            process.wait(timeout=3)
        except subprocess.TimeoutExpired:
            if os.name == "nt":
                subprocess.run(
                    [str(Path(os.environ["SystemRoot"]) / "System32/taskkill.exe"),
                     "/PID", str(process.pid), "/T", "/F"],
                    stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                    timeout=10, check=False, creationflags=flags,
                )
            if process.poll() is None:
                process.kill()
            process.wait()


def _template_folder(soffice: Path) -> Path:
    # A new or updated LibreOffice gets its own template.
    extensions = soffice.parents[1] / "share" / "extensions"
    stamp = "|".join(str(part) for part in (
        soffice.resolve(), soffice.stat().st_mtime_ns,
        extensions.stat().st_mtime_ns if extensions.is_dir() else "",
    ))
    return app_data_folder() / "LibreOffice profiles" / sha256(stamp.encode("utf-8")).hexdigest()[:16]


def _profile_template(soffice: Path, flags: int) -> Path | None:
    """Return a profile in which LibreOffice has already registered its bundled extensions.

    A brand-new profile registers every bundled dictionary on its first start, which can
    take over a minute for the installed copy. The template is made once by converting a
    one-line text file the app writes itself, so it never holds evidence names or content.
    """
    try:
        template = _template_folder(soffice)
    except OSError:
        return None
    with _TEMPLATE_LOCK:
        if (template / "user" / "extensions" / "bundled").is_dir():
            return template
        if template in _TEMPLATE_FAILED:
            return None  # Do not repeat a failed warm-up for every file in a batch.
        try:
            shutil.rmtree(template, ignore_errors=True)
            template.parent.mkdir(parents=True, exist_ok=True)
            with tempfile.TemporaryDirectory(prefix=".building-", dir=template.parent) as temporary:
                work = Path(temporary)
                profile = work / "profile"
                _write_profile(profile)
                (work / "warm-up.txt").write_text("Exhibit PDF Converter\n", encoding="utf-8")
                process = subprocess.Popen(
                    [str(soffice), f"-env:UserInstallation={profile.as_uri()}", "--headless", "--nologo",
                     "--norestore", "--nofirststartwizard", "--convert-to", "pdf",
                     "--outdir", str(work), str(work / "warm-up.txt")],
                    stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
                    creationflags=flags,
                )
                try:
                    process.wait(timeout=EXPORT_TIMEOUT)
                except subprocess.TimeoutExpired:
                    pass
                finally:
                    _stop(process, flags)
                if not (process.returncode == 0 and (work / "warm-up.pdf").is_file()
                        and (profile / "user" / "extensions" / "bundled").is_dir()):
                    _TEMPLATE_FAILED.add(template)
                    return None
                # Settings and the recent-file list are rewritten for every conversion.
                (profile / "user" / "registrymodifications.xcu").unlink(missing_ok=True)
                os.replace(profile, template)
        except OSError:
            _TEMPLATE_FAILED.add(template)
            return None
        return template if template.is_dir() else None


@external_programs()
def export_office(
    source: Path, scratch: Path, warnings: list[str], hidden=(True, True, True), *,
    export_html: bool = False,
) -> Path:
    soffice = _find_soffice()
    helper_python = soffice.with_name("python.exe") if os.name == "nt" else Path(sys.executable)
    if not helper_python.is_file():
        raise FileNotFoundError("LibreOffice's Python component is missing. Reinstall LibreOffice with Python support.")
    extension = source.suffix.lower()
    staged = scratch / f"doc{extension}"
    if extension in OOXML_EXTENSIONS:
        try:
            removed = _local_office_copy(source, staged, True)
        except BadZipFile as error:
            raise ValueError("The Office file is damaged or password-protected.") from error
        if removed:
            warnings.append(f"Skipped {removed} linked Office resources during offline export.")
    elif extension in {".txt", ".csv"}:
        data = source.read_bytes()
        # A fresh UTF-8 copy gives both Writer and Calc a deterministic encoding.
        if data.startswith((b"\xff\xfe", b"\xfe\xff")):
            body = data.decode("utf-16")
        else:
            try:
                body = data.decode("utf-8-sig")
            except UnicodeDecodeError:
                body = data.decode("cp1252")
        staged.write_text(body, encoding="utf-8", newline="")
    else:
        shutil.copyfile(source, staged)
    flags = subprocess.CREATE_NO_WINDOW if os.name == "nt" else 0
    profile = scratch / "lo"
    template = _profile_template(soffice, flags)
    if template is not None:
        try:
            shutil.copytree(template, profile)
        except OSError:
            shutil.rmtree(profile, ignore_errors=True)
            template = None
    _write_profile(profile)
    output = scratch / ("rendered.html" if export_html else "rendered.pdf")
    pipe = "exhibit_" + uuid4().hex
    config = scratch / "job.json"
    config.write_text(json.dumps({
        "pipe": pipe, "source": str(staged), "output": str(output),
        "filter": "HTML (StarWriter)" if export_html else FILTERS[extension],
        "hidden": list(hidden),
    }), encoding="utf-8")
    process = subprocess.Popen(
        [str(soffice), f"-env:UserInstallation={profile.as_uri()}", "--headless", "--nologo",
         "--norestore", "--nodefault", "--nofirststartwizard",
         f"--accept=pipe,name={pipe};urp;StarOffice.ServiceManager"],
        stdin=subprocess.DEVNULL, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL,
        creationflags=flags,
    )
    try:
        completed = subprocess.run(
            [str(helper_python), str(Path(__file__).with_name("office_uno.py")), str(config)],
            capture_output=True, encoding="utf-8", errors="replace", timeout=EXPORT_TIMEOUT, check=False,
            creationflags=flags,
        )
    except subprocess.TimeoutExpired as error:
        raise ValueError("LibreOffice stopped responding. Conversion timed out after three minutes.") from error
    finally:
        _stop(process, flags)
    if completed.returncode or not output.is_file() or not output.stat().st_size:
        diagnostics = " ".join(completed.stderr.strip().splitlines()[-1:])[:350]
        if template is not None and "did not start" in diagnostics:
            # A damaged template must not block later conversions: the next one rebuilds it.
            shutil.rmtree(template, ignore_errors=True)
        raise ValueError(
            "LibreOffice could not export this file."
            + (f" LibreOffice reported: {diagnostics}" if diagnostics else "")
        )
    return output

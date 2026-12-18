"""Append the installation files to the Windows setup executable."""

from hashlib import file_digest
from pathlib import Path
import shutil
import sys
from zipfile import ZIP_DEFLATED, ZipFile


def package(bootstrap: Path, stage: Path, output: Path) -> None:
    pending = output.with_suffix(".building")
    try:
        shutil.copyfile(bootstrap, pending)
        with ZipFile(pending, "a", compression=ZIP_DEFLATED, compresslevel=1) as payload:
            payload.write(bootstrap, "Maintenance.exe")
            for source in sorted(stage.rglob("*")):
                if source.is_file() and not source.name.startswith(".~lock."):
                    payload.write(source, source.relative_to(stage))
        pending.replace(output)
    finally:
        pending.unlink(missing_ok=True)
    with output.open("rb") as stream:
        checksum = file_digest(stream, "sha256").hexdigest()
    output.with_suffix(".sha256.txt").write_text(f"{checksum}  {output.name}\n", encoding="ascii")
    print(f"Created {output.name} ({output.stat().st_size:,} bytes)", flush=True)


if __name__ == "__main__":
    package(*map(Path, sys.argv[1:]))

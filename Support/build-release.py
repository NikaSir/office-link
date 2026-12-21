"""Package only runtime installation files; build Windows installers from the checked source."""

import argparse
from hashlib import sha256
from pathlib import Path
import re
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo

ROOT = Path(__file__).resolve().parents[1]
SUMS = ROOT / "SHA256SUMS.txt"

# Keep the historical COM identifiers and installed Mac template name for upgrade/removal.
# Distribute neutral filenames, not checked-in legacy EXEs or developer source.
RUNTIME_FILES = (
    "Install-Outlook-Windows.cmd", "Install-Windows.cmd", "Install-Word-Mac.command",
    "Install-Word-Windows.cmd", "Remove/Remove-Outlook-Windows.cmd",
    "Remove/Remove-Word-Mac.command", "Remove/Remove-Word-Windows.cmd",
    "Support/Mac/word-mac.sh", "Support/Outlook/Run-Outlook.cmd",
    "Support/Word/Run-Word.cmd", "Support/Run-Windows.cmd", "Инструкция.txt", "VERSION", "LICENSE",
)
INSTALLERS = (
    ("OfficeLink_Outlook_Setup.exe", "Support/Outlook"),
    ("OfficeLink_Word_Setup.exe", "Support/Word"),
)


def build_package(destination: Path, windows_build: Path) -> Path:
    version = (ROOT / "VERSION").read_text(encoding="utf-8").strip()
    if not re.fullmatch(r"[0-9]+\.[0-9]+\.[0-9]+", version):
        raise ValueError(f"Invalid Office package version: {version}")
    verified = {}
    for line in SUMS.read_text(encoding="utf-8").splitlines():
        expected, name = line.split("  ", 1)
        path = ROOT / name
        if not path.resolve().is_relative_to(ROOT) or sha256(path.read_bytes()).hexdigest() != expected:
            raise ValueError(f"Package checksum mismatch: {name}")
        verified[name] = path

    files = [(name, verified[name]) for name in RUNTIME_FILES]
    files.append(("Support/Mac/OfficeLink_Word.dotm", verified["Support/Mac/NikaS_1C_Word.dotm"]))
    for filename, folder in INSTALLERS:
        path = windows_build / filename
        if not path.is_file() or path.stat().st_size == 0:
            raise ValueError(f"Fresh Windows installer missing: {path}")
        files.append((f"{folder}/{filename}", path))

    destination.mkdir(parents=True, exist_ok=True)
    package = destination / f"OfficeLink_{version}_win-x64-macos_Setup.zip"
    with ZipFile(package, "x", compression=ZIP_DEFLATED) as archive:
        checksums = []
        for name, path in files:
            entry = ZipInfo.from_file(path, name)
            entry.date_time = (2000, 1, 1, 0, 0, 0)
            data = path.read_bytes()
            archive.writestr(entry, data, compress_type=ZIP_DEFLATED)
            checksums.append(f"{sha256(data).hexdigest()}  {name}\n")
        entry = ZipInfo("SHA256SUMS.txt", (2000, 1, 1, 0, 0, 0))
        entry.create_system = 3
        entry.external_attr = 0o100644 << 16
        archive.writestr(entry, "".join(checksums).encode("utf-8"), compress_type=ZIP_DEFLATED)
    return package


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("destination", type=Path)
    parser.add_argument("--windows-build", type=Path, required=True)
    args = parser.parse_args()
    print(build_package(args.destination, args.windows_build))

"""Pack the checked-in Office installation kit after verifying its files."""

import argparse
from hashlib import sha256
from pathlib import Path
import re
from zipfile import ZIP_DEFLATED, ZipFile, ZipInfo


ROOT = Path(__file__).resolve().parents[1]
SUMS = ROOT / "SHA256SUMS.txt"


def build_package(destination: Path) -> Path:
    version = (ROOT / "VERSION").read_text(encoding="utf-8").strip()
    if not re.fullmatch(r"[0-9]+\.[0-9]+\.[0-9]+", version):
        raise ValueError(f"Invalid Office package version: {version}")
    files = []
    for line in SUMS.read_text(encoding="utf-8").splitlines():
        expected, name = line.split("  ", 1)
        path = ROOT / name
        if not path.resolve().is_relative_to(ROOT) or sha256(path.read_bytes()).hexdigest() != expected:
            raise ValueError(f"Package checksum mismatch: {name}")
        files.append(path)

    destination.mkdir(parents=True, exist_ok=True)
    package = destination / f"NikaS_1C_Office_Setup_{version}_RU.zip"
    with ZipFile(package, "x", compression=ZIP_DEFLATED) as archive:
        for path in [*files, SUMS]:
            entry = ZipInfo.from_file(path, path.relative_to(ROOT).as_posix())
            entry.date_time = (2000, 1, 1, 0, 0, 0)
            archive.writestr(entry, path.read_bytes(), compress_type=ZIP_DEFLATED)
    return package


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    parser.add_argument("destination", type=Path)
    print(build_package(parser.parse_args().destination))

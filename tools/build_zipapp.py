"""Build a deterministic single-file TinyRepro CLI with an unmodified Python 3."""

from pathlib import Path
import sys
from zipfile import ZIP_STORED, ZipFile, ZipInfo


def build(destination):
    root = Path(__file__).resolve().parents[1]
    entries = {"__main__.py": b"from tinyrepro.cli import main\nraise SystemExit(main())\n"}
    for path in sorted((root / "tinyrepro").glob("*.py")):
        entries["tinyrepro/" + path.name] = path.read_bytes()
    for name in ("LICENSE", "THIRD_PARTY.md"):
        entries[name] = (root / name).read_bytes()
    # Stored members and fixed metadata make bytes independent of OS and zlib.
    with ZipFile(destination, "x", compression=ZIP_STORED) as archive:
        for name in sorted(entries):
            part = ZipInfo(name, date_time=(2000, 1, 1, 0, 0, 0))
            part.create_system = 3
            part.external_attr = 0o100644 << 16
            archive.writestr(part, entries[name])


if __name__ == "__main__":
    if len(sys.argv) != 2:
        raise SystemExit("usage: python tools/build_zipapp.py NEW_FILE.pyz")
    try:
        build(Path(sys.argv[1]))
    except OSError as exc:
        raise SystemExit(f"build_zipapp: {exc}")

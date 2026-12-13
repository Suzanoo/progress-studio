"""Compile exact stale-file entries from a pristine, verified 2.3.1 installation."""
import argparse
import hashlib
from pathlib import Path
import re


def obsolete_entries(previous: Path, current: Path):
    # The previous app is a one-folder bundle. Inno's own uninstall files and
    # user data are outside its _internal payload and never become candidates.
    for folder in (previous, current):
        if not (folder / "ProgressStudio.exe").is_file() or not (folder / "_internal").is_dir():
            raise ValueError(f"Expected a complete Progress Studio payload at {folder}")
    for old in sorted((previous / "_internal").rglob("*")):
        relative = old.relative_to(previous)
        if not old.is_file() or (current / relative).exists():
            continue
        name = str(relative).replace("/", "\\")
        if not re.fullmatch(r"[\w .()+,\-\\]+", name):
            raise ValueError(f"Review unsupported obsolete path: {name!r}")
        digest = hashlib.sha256(old.read_bytes()).hexdigest()
        yield f'Type: files; Name: "{{app}}\\{name}"; Check: MatchesOldPayload(\'{name}\', \'{digest}\')'


if __name__ == "__main__":
    parser = argparse.ArgumentParser(description=__doc__)
    for argument in ("previous", "current", "output"):
        parser.add_argument(argument, type=Path)
    args = parser.parse_args()
    entries = list(obsolete_entries(args.previous, args.current))
    args.output.write_text("\n".join(entries) + "\n", encoding="utf-8-sig")
    print(f"Exact, hash-guarded obsolete file entries: {len(entries)}")

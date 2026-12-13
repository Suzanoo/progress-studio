"""Release identity and scope of cleanup when upgrading a controlled pilot."""
import ast
import hashlib
import re
import runpy
import tomllib
from pathlib import Path

from progress_studio.config.settings import SETTINGS
from progress_studio.version import __version__

ROOT = Path(__file__).resolve().parents[2]
WINDOWS = ROOT / "packaging/windows"


def test_candidate_versions_and_application_identity():
    project = tomllib.loads((ROOT / "pyproject.toml").read_text(encoding="utf-8"))
    iss = (WINDOWS / "ProgressStudio.iss").read_text(encoding="utf-8")
    version = re.search(r'^#define MyAppVersion "(.*?)"$', iss, re.MULTILINE)[1]
    assert SETTINGS.version == __version__ == project["project"]["version"] == version
    assert "AppId={{8D34D0D6-17C4-4A6B-B1E6-0CE8E445D81B}" in iss
    assert "VersionInfoVersion={#MyAppVersion}" in iss
    assert "VersionInfoProductVersion={#MyAppVersion}" in iss
    assert 'version=str(SPEC_DIR / "version_info.txt")' in (WINDOWS / "ProgressStudio.spec").read_text()
    tree = ast.parse((WINDOWS / "version_info.txt").read_text())
    calls = [n for n in ast.walk(tree) if isinstance(n, ast.Call)]
    fixed = next(call for call in calls if call.func.id == "FixedFileInfo")
    fields = {x.arg: ast.literal_eval(x.value) for x in fixed.keywords}
    assert fields["filevers"] == fields["prodvers"] == (*map(int, version.split(".")), 0)
    strings = dict(tuple(ast.literal_eval(arg) for arg in call.args)
                   for call in calls if call.func.id == "StringStruct")
    assert strings["FileVersion"] == strings["ProductVersion"] == version
    assert strings["OriginalFilename"] == "ProgressStudio.exe"


def test_obsolete_payload_entries_target_only_known_missing_files(tmp_path):
    previous, current = tmp_path / "old", tmp_path / "new"
    for root in (previous, current):
        (root / "_internal").mkdir(parents=True)
        (root / "ProgressStudio.exe").touch()
        (root / "_internal" / "retained.dll").write_bytes(root.name.encode())
    (previous / "Project.xlsx").touch()
    (previous / "_internal" / "retired.dll").write_bytes(b"known old")
    entries = runpy.run_path(str(WINDOWS / "upgrade_files.py"))["obsolete_entries"]
    digest = hashlib.sha256(b"known old").hexdigest()
    assert list(entries(previous, current)) == [
        f"""Type: files; Name: "{{app}}\\_internal\\retired.dll"; Check: MatchesOldPayload('_internal\\retired.dll', '{digest}')"""
    ]

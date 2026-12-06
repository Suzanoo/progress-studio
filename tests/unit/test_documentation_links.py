"""Keep relative Markdown links and the three documentation indexes usable."""
import os
import re
from pathlib import Path
from urllib.parse import unquote, urlsplit

from tests._paths import REPO_ROOT

DOCS = REPO_ROOT / "docs"
MAIN = DOCS / "README.md"
HISTORY = DOCS / "history"
INDEXES = (MAIN, HISTORY / "README.md", HISTORY / "INDEX.md")
EXCLUDED = {
    ".git", ".venv", ".build-venv", "venv", ".tox", ".nox", "node_modules",
    "build", "dist", "__pycache__", ".pytest_cache", ".mypy_cache", ".ruff_cache",
}
FENCE = re.compile(r"^ {0,3}(`{3,}|~{3,})(.*)$")
CODE = re.compile(r"(?<!`)(`+)(?!`).*?(?<!`)\1(?!`)", re.S)
DEFINITION = re.compile(r"^ {0,3}\[([^\]\n]+)\]:[ \t]*(?:\n[ \t]*)?", re.M)
INLINE = re.compile(r"(?<!\\)\]\(\s*")
REFERENCE = re.compile(r"(?<!\\)\[([^\[\]]+)\](?:\[([^\[\]]*)\])?(?!\()")


def documents(root):
    for directory, folders, files in os.walk(root):
        folders[:] = [name for name in folders if name not in EXCLUDED
                      and not name.endswith(".egg-info")
                      and not (Path(directory) / name / "pyvenv.cfg").is_file()]
        for name in files:
            yield Path(directory) / name


def prose(text):
    lines = []
    marker = ""
    for line in text.splitlines():
        match = FENCE.match(line)
        if marker:
            if match and match[1].startswith(marker) and not match[2].strip():
                marker = ""
            lines.append("")
        elif match:
            marker = match[1]
            lines.append("")
        else:
            lines.append(line)
    return CODE.sub(" ", "\n".join(lines))


def destination(text, start):
    """Read an angle-quoted or balanced bare destination, leaving any title."""
    if text.startswith("<", start):
        end = text.find(">", start + 1)
        return text[start + 1:end] if end >= 0 else ""
    end = start
    depth = 0
    while end < len(text) and not text[end].isspace():
        char = text[end]
        if char == "\\" and end + 1 < len(text):
            end += 2
            continue
        if char == ")" and not depth:
            break
        depth += (char == "(") - (char == ")")
        end += 1
    return re.sub(r"\\([^\w\s])", r"\1", text[start:end])


def label_key(label):
    return " ".join(label.split()).casefold()


def link_targets(source, *, used_only=False):
    text = prose(source.read_text(encoding="utf-8-sig"))
    definitions = {label_key(m[1]): destination(text, m.end()) for m in DEFINITION.finditer(text)}
    if not used_only:
        yield from definitions.values()
    # Definition labels are not references to themselves.
    text = DEFINITION.sub("", text)
    for match in INLINE.finditer(text):
        yield destination(text, match.end())
    for match in REFERENCE.finditer(text):
        label = label_key(match[2] or match[1])
        if label in definitions:
            yield definitions[label]


def relative_links(source, *, used_only=False):
    for target in link_targets(source, used_only=used_only):
        url = urlsplit(target)
        if url.scheme or url.netloc or not url.path or url.path.startswith("/"):
            continue
        yield target, (source.parent / unquote(url.path)).resolve()


def test_relative_markdown_links_resolve():
    broken = []
    for source in sorted(documents(REPO_ROOT)):
        if source.suffix.lower() == ".md":
            for raw, target in relative_links(source):
                if not target.exists():
                    broken.append(f"{source.relative_to(REPO_ROOT)} -> {raw}")
    assert not broken, "Unresolved links:\n" + "\n".join(broken)


def test_documentation_index_coverage():
    links = {index: {path for _, path in relative_links(index, used_only=True)}
             if index.is_file() else set() for index in INDEXES}
    required = {p for p in documents(DOCS) if p.suffix.lower() in {".md", ".txt"}}
    missing = required - {MAIN, INDEXES[2]} - set.union(*links.values())
    problems = [f"No inbound index link: {p.relative_to(REPO_ROOT)}" for p in sorted(missing)]
    reachable = set(links[MAIN])
    if INDEXES[1] in reachable:
        reachable.update(links[INDEXES[1]])
    if not INDEXES[2].is_file() or INDEXES[2] not in reachable:
        problems.append("docs/history/INDEX.md must exist and be reachable from docs/README.md")
    assert not problems, "\n" + "\n".join(problems)

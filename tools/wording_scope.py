"""Tracked documents keep to this repository and its maintainer's wording (#211).

The check reads every tracked text file except source code (Python,
PowerShell, command scripts and VBA exports) and reports three kinds of
finding:

- ``repository``: a github.com link to another repository, or an
  ``owner/repo#N`` reference into one, usually text copied from another
  project that does not apply here;
- ``identity``: the maintainer's GitHub login or personal name. This
  repository's own address (its ``owner/repo`` slug, wiki and GitHub Pages
  host) is not counted;
- ``role``: "the owner" or "the maintainer", third-person wording about the
  maintainer where direct wording may be meant.

The login is the owner in tools/repository-settings.json; the personal names
are listed in tools/wording-allowlist.json. That file also lists the
legitimate uses: attribution, licensing and notices, the security contact,
assignee configuration, frozen release records, and documents written for
contributors, where "the maintainer" names a role. An entry names a path (a
glob), a kind, an optional text that the finding's line must contain, and a
reason. An entry that excuses no finding fails, so the list cannot rot. The
check never changes a file.
"""
from __future__ import annotations

import json
import re
import subprocess
from dataclasses import dataclass
from fnmatch import fnmatchcase
from pathlib import Path, PurePosixPath
from typing import Any

ALLOWLIST = "tools/wording-allowlist.json"
SETTINGS = "tools/repository-settings.json"
CHECK = "repository references and maintainer wording are reviewed"
KINDS = ("repository", "identity", "role")
CODE_SUFFIXES = frozenset({".py", ".ps1", ".cmd", ".bat", ".bas", ".cls", ".frm", ".frx"})
SNIFF_BYTES = 8000

# First path segments of github.com that are not repository owners.
RESERVED_OWNERS = frozenset({
    "about", "advisories", "apps", "collections", "contact", "enterprise", "explore",
    "features", "login", "marketplace", "new", "notifications", "orgs", "pricing",
    "search", "security", "settings", "site", "sponsors", "topics", "trending",
})
# A repository name never ends in a dot, so a full stop after a link is prose.
NAME = r"[\w.-]*[\w-]"
GITHUB_LINK = re.compile(rf"(?<![\w.-])github\.com/([A-Za-z0-9-]+)(?:/({NAME}))?", re.I)
REPOSITORY_LINK = re.compile(rf"(?<![\w.-])github\.com/[A-Za-z0-9-]+/{NAME}", re.I)
CROSS_REFERENCE = re.compile(r"(?<![\w./-])([A-Za-z0-9][A-Za-z0-9-]*)/([\w.-]+)#\d+\b")
ROLE = re.compile(r"\bthe\s+(?:(?:repository|project|repo)\s+)?(?:owner|maintainer)s?\b", re.I)


@dataclass(frozen=True)
class Finding:
    path: str
    line: int
    kind: str
    match: str
    text: str


@dataclass(frozen=True)
class Entry:
    path: str
    kind: str
    text: str | None


def _git(root: Path, *args: str) -> str:
    return subprocess.run(["git", *args], cwd=root, text=True, capture_output=True,
                          check=True, encoding="utf-8", errors="replace").stdout


def _repo_name(name: str) -> str:
    """A repository segment without the .git or .wiki suffix, in lower case."""
    return re.sub(r"(\.wiki)?(\.git)?$", "", name, flags=re.I).lower()


def _locate(text: str, start: int) -> tuple[int, str]:
    """The 1-based line number at offset start, and that line's text."""
    begin = text.rfind("\n", 0, start) + 1
    end = text.find("\n", start)
    return text.count("\n", 0, start) + 1, text[begin:end if end >= 0 else len(text)]


def _blank(text: str, pattern: re.Pattern[str]) -> str:
    """Replace each match with spaces, keeping offsets and line breaks."""
    return pattern.sub(lambda m: re.sub(r"[^\n]", " ", m.group(0)), text)


def scan(path: str, text: str, slug: str, names: list[str],
         tracked: set[str]) -> list[Finding]:
    """The findings in one file, for the repository slug ("owner/name")."""
    owner, repo = slug.lower().split("/", 1)
    findings: list[Finding] = []

    def add(kind: str, start: int, match: str) -> None:
        line, line_text = _locate(text, start)
        findings.append(Finding(path, line, kind, match, line_text))

    for m in GITHUB_LINK.finditer(text):
        link_owner, link_repo = m.group(1), m.group(2)
        if link_repo is None or link_owner.lower() in RESERVED_OWNERS:
            continue
        if (link_owner.lower(), _repo_name(link_repo)) != (owner, repo):
            add("repository", m.start(), f"{link_owner}/{link_repo}")
    for m in CROSS_REFERENCE.finditer(text):
        ref_owner, ref_repo = m.group(1), m.group(2)
        local = f"{ref_owner}/{ref_repo}"
        if (ref_owner.lower(), _repo_name(ref_repo)) == (owner, repo):
            continue
        if local in tracked or any(name.startswith(local + "/") for name in tracked):
            continue
        add("repository", m.start(), local)

    # Repository links are reported above; this repository's own address is
    # not the maintainer named in prose.
    plain = _blank(_blank(text, REPOSITORY_LINK), CROSS_REFERENCE)
    plain = _blank(plain, re.compile(
        rf"(?<![\w-]){re.escape(owner)}(?:/{re.escape(repo)}(?:\.wiki)?(?:\.git)?(?![\w-])"
        rf"|\.github\.io(?![\w-]))", re.I))
    for name in [owner, *names]:
        words = r"\s+".join(re.escape(word) for word in name.split())
        for m in re.finditer(rf"(?<![\w-]){words}(?![\w-])", plain, re.I):
            add("identity", m.start(), " ".join(m.group(0).split()))
    for m in ROLE.finditer(text):
        add("role", m.start(), " ".join(m.group(0).split()))
    return sorted(findings, key=lambda f: (f.line, f.kind, f.match))


def parse_allowlist(text: str) -> tuple[list[str], list[Entry], list[str]]:
    """Return the maintainer's names, the entries and the allowlist's own problems."""
    try:
        data: Any = json.loads(text)
    except json.JSONDecodeError as exc:
        return [], [], [f"{ALLOWLIST}: invalid JSON: {exc}"]
    if not isinstance(data, dict) or data.get("schema_version") != 1 \
            or not isinstance(data.get("names"), list) \
            or not isinstance(data.get("entries"), list):
        return [], [], [f"{ALLOWLIST}: expected {{\"schema_version\": 1, \"names\": [...], "
                        "\"entries\": [...]}"]
    problems: list[str] = []
    names = [n for n in data["names"] if isinstance(n, str) and n.strip()]
    if len(names) != len(data["names"]):
        problems.append(f"{ALLOWLIST}: names must be non-empty strings")
    entries: list[Entry] = []
    for index, item in enumerate(data["entries"], 1):
        if not isinstance(item, dict):
            problems.append(f"{ALLOWLIST}: entry {index} must be an object")
            continue
        path, kind, line, reason = (item.get(k) for k in ("path", "kind", "text", "reason"))
        if not isinstance(path, str) or not path.strip():
            problems.append(f"{ALLOWLIST}: entry {index}: a path is required")
        elif kind not in KINDS:
            problems.append(f"{ALLOWLIST}: entry {index} ({path}): kind must be one of "
                            f"{', '.join(KINDS)}")
        elif line is not None and (not isinstance(line, str) or not line.strip()):
            problems.append(f"{ALLOWLIST}: entry {index} ({path}): text must be a "
                            "non-empty string when given")
        elif not isinstance(reason, str) or not reason.strip():
            problems.append(f"{ALLOWLIST}: entry {index} ({path}): a reason is required")
        else:
            entries.append(Entry(path, kind, line))
    return names, entries, problems


def review(findings: list[Finding], entries: list[Entry]) -> list[str]:
    """The findings no entry excuses, then the entries that excuse nothing."""
    used = [False] * len(entries)
    problems: list[str] = []
    advice = f"write to the reader directly, or add an entry with a reason to {ALLOWLIST}"
    for f in findings:
        excused = False
        for index, e in enumerate(entries):
            if e.kind == f.kind and fnmatchcase(f.path, e.path) \
                    and (e.text is None or e.text in f.text):
                used[index] = excused = True
        if excused:
            continue
        where = f"{f.path}:{f.line}"
        if f.kind == "repository":
            problems.append(f"{where}: names another repository ({f.match}); remove the "
                            f"copied reference, or add an entry with a reason to {ALLOWLIST}")
        elif f.kind == "identity":
            problems.append(f"{where}: names the maintainer ({f.match}); {advice}")
        else:
            problems.append(f"{where}: refers to the maintainer in the third person "
                            f"(\"{f.match}\"); {advice}")
    for index, e in enumerate(entries):
        if not used[index]:
            text = f", \"{e.text}\"" if e.text else ""
            problems.append(f"{ALLOWLIST}: entry {index + 1} ({e.path}, {e.kind}{text}) "
                            "excuses no finding; remove it")
    return problems


def scanned(name: str, path: Path) -> str | None:
    """The text of a tracked documentation, configuration or template file."""
    if name == ALLOWLIST or PurePosixPath(name).suffix.lower() in CODE_SUFFIXES \
            or not path.is_file():
        return None
    data = path.read_bytes()
    if b"\0" in data[:SNIFF_BYTES]:
        return None
    try:
        return data.decode("utf-8")
    except UnicodeDecodeError:
        return None


def repository_problems(root: Path) -> list[str]:
    """Review every tracked text file in the repository at root."""
    try:
        tracked = sorted(n for n in _git(root, "ls-files", "-z").split("\0") if n)
    except (OSError, subprocess.CalledProcessError) as exc:
        return [f"git could not list the tracked files, so wording was not reviewed: {exc}"]
    try:
        settings: Any = json.loads((root / SETTINGS).read_text(encoding="utf-8"))
        slug = settings["repository"]
        if not isinstance(slug, str) or slug.count("/") != 1:
            raise ValueError(slug)
    except (OSError, ValueError, KeyError, TypeError) as exc:
        return [f"{SETTINGS}: no \"repository\": \"owner/name\" to compare against: {exc}"]
    allowlist_path = root / ALLOWLIST
    if not allowlist_path.exists():
        return [f"{ALLOWLIST} not found"]
    names, entries, problems = parse_allowlist(allowlist_path.read_text(encoding="utf-8"))
    names_set = set(tracked)
    findings: list[Finding] = []
    for name in tracked:
        text = scanned(name, root / name)
        if text is not None:
            findings += scan(name, text, slug, names, names_set)
    return problems + review(findings, entries)


def main() -> int:
    problems = repository_problems(Path(__file__).resolve().parent.parent)
    for problem in problems:
        print(problem)
    print(f"{len(problems)} finding(s)")
    return 1 if problems else 0


if __name__ == "__main__":
    raise SystemExit(main())

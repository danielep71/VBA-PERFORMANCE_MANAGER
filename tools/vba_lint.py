#!/usr/bin/env python3
"""
vba_lint.py — static consistency checks for the VBA Performance Manager sources.

These checks cover source and release-assurance defects found during project
development. None requires Excel; a pass is not VBA compilation or execution
evidence. They can run on a hosted runner and gate every push.

    python3 tools/vba_lint.py

Exit code 0 when all checks pass, 1 otherwise.
"""

from __future__ import annotations

import argparse
import json
import os
import platform
import re
import subprocess
import sys
import tempfile
from dataclasses import dataclass, field
from datetime import datetime, timezone
from pathlib import Path

from binary_review import CHECK as BINARY_CHECK
from binary_review import repository_problems as binary_problems
from gate_checks import NAMES as GATE_CHECKS
from markdown_links import CHECK as LINK_CHECK
from markdown_links import repository_problems as link_problems
from readme_facts import CHECK as FACTS_CHECK
from readme_facts import fixture_problems as facts_fixture_problems
from readme_facts import repository_problems as facts_problems
from release_provenance import OPTIONAL as PROVENANCE_OPTIONAL
from release_provenance import REQUIRED as PROVENANCE_REQUIRED
from release_state import evaluate as release_state_results
from release_state import source_version_problems
from source_inventory import repository_problems as source_inventory_problems
from test_vba_compile_safety import fixture_problems
from test_workflow_pins import fixture_problems as pin_fixture_problems
from vba_compile_safety import ASSIGN_CHECK, LABEL_CHECK, analyse
from vba_format import CHECK as FORMAT_CHECK
from vba_format import fixture_problems as format_fixture_problems
from vba_format import problems as format_problems
from vba_inventory import ROLES, ROOTS, inventory_problems, module_name, tracked_vba, under
from vba_source_rules import fixture_problems as rule_fixture_problems
from vba_source_rules import repository_problems as rule_problems
from wording_scope import CHECK as WORDING_CHECK
from wording_scope import repository_problems as wording_problems
from workflow_pins import CHECK as PIN_CHECK
from workflow_pins import analyse as analyse_pins
from workflow_pins import repository_files

# --------------------------------------------------------------------------- #
# Configuration
# --------------------------------------------------------------------------- #

ROOT = Path(__file__).resolve().parent.parent

# Role files, for the checks that inspect one specific component (#82).
CLASS_FILE = ROOT / ROLES["class"]
MODULE_FILE = ROOT / ROLES["module"]
NATIVE_FILE = ROOT / ROLES["native"]
STATS_FILE = ROOT / ROLES["statistics"]
MEASURE_FILE = ROOT / ROLES["measurement"]
REPORT_FILE = ROOT / ROLES["reporting"]
TEST_FILE = ROOT / ROLES["test"]
README_FILE = ROOT / "README.md"
CHANGELOG_FILE = ROOT / "CHANGELOG.md"
INVENTORY_CHECK = "tracked VBA components are inventoried"

# Every other check covers the tracked components, read from git, so a new
# component is checked as soon as it is committed. If git cannot list them,
# main() fails instead of checking an empty set.
try:
    TRACKED_VBA = tracked_vba(ROOT)
    INVENTORY_ERROR: str | None = None
except RuntimeError as exc:
    TRACKED_VBA = []
    INVENTORY_ERROR = str(exc)
VBA_SOURCES = [ROOT / path for path in under(TRACKED_VBA, "src", "test")]
ALL_SOURCES = [ROOT / path for path in under(TRACKED_VBA, *ROOTS)]

# Names VBA reserves. Using one as a variable produces a bare "Syntax error"
# with no indication of the cause, which is how Dim Empty() reached the repo.
RESERVED_WORDS = {
    "empty", "null", "nothing", "true", "false", "error", "date", "time",
    "string", "name", "line", "input", "print", "type", "base", "stop",
    "next", "loop", "step", "then", "else", "case", "each", "exit",
    "resume", "new", "me", "and", "or", "not", "mod", "is", "like",
    "to", "as", "byval", "byref", "optional", "call", "dim", "redim",
    "erase", "static", "public", "private", "friend", "const", "declare",
    "sub", "function", "property", "end", "select", "with", "do", "while",
    "until", "for", "if", "option", "set", "let", "get", "on", "goto",
}

PROC_START = re.compile(
    r"^(?:Public|Private|Friend)(?:\s+Static)?\s+"
    r"(?:Sub|Function|Property\s+(?:Get|Let|Set))\s+(\w+)",
    re.M,
)
PROC_END = re.compile(r"^End\s+(?:Sub|Function|Property)\s*$")


# --------------------------------------------------------------------------- #
# Result plumbing
# --------------------------------------------------------------------------- #

@dataclass
class Report:
    failures: list[str] = field(default_factory=list)
    checks_run: int = 0
    results: list[dict[str, object]] = field(default_factory=list)
    release_state: dict[str, object] = field(default_factory=dict)

    def check(self, name: str, problems: list[str]) -> None:
        self.checks_run += 1
        self.results.append({
            "check": name,
            "passed": not problems,
            "problems": list(problems),
        })
        if problems:
            self.failures.append(name)
            print(f"FAIL  {name}")
            for p in problems[:20]:
                print(f"        {p}")
            if len(problems) > 20:
                print(f"        ... and {len(problems) - 20} more")
        else:
            print(f"ok    {name}")


def strip_strings(text: str) -> str:
    """Blank out string literals.

    Assertion messages routinely contain procedure names, so identifier scans
    must not treat string content as code.
    """
    return re.sub(r'"[^"\n]*"', '""', text)


def read(path: Path) -> str:
    """Read a source file, normalising line endings for analysis only."""
    return path.read_text(encoding="utf-8", errors="replace").replace("\r\n", "\n")


def code_lines(text: str) -> list[tuple[int, str]]:
    """Numbered lines with comment-only lines removed."""
    out = []
    for i, line in enumerate(text.split("\n"), 1):
        if line.lstrip().startswith("'"):
            continue
        out.append((i, line))
    return out


# --------------------------------------------------------------------------- #
# Checks
# --------------------------------------------------------------------------- #

def check_conflict_markers(rep: Report) -> None:
    """A conflicted README was published to the repository homepage."""
    problems = []
    for path in ALL_SOURCES + [README_FILE, ROOT / "CHANGELOG.md"]:
        if not path.exists():
            continue
        for i, line in enumerate(read(path).split("\n"), 1):
            if line.startswith(("<<<<<<<", ">>>>>>>")) or line.rstrip() == "=======":
                problems.append(f"{path.name}:{i}: merge conflict marker")
    rep.check("no merge conflict markers", problems)


def check_procedure_balance(rep: Report) -> None:
    """A dropped declaration line left an orphaned End Sub."""
    problems = []
    for path in ALL_SOURCES:
        if not path.exists():
            continue
        depth, current = 0, None
        for i, line in code_lines(read(path)):
            m = PROC_START.match(line)
            if m:
                if depth:
                    problems.append(f"{path.name}:{i}: '{m.group(1)}' starts inside '{current}'")
                depth, current = 1, m.group(1)
            elif PROC_END.match(line):
                if not depth:
                    problems.append(f"{path.name}:{i}: End with no open procedure")
                depth = 0
        if depth:
            problems.append(f"{path.name}: '{current}' is never closed")
    rep.check("procedure blocks balanced", problems)


def check_block_pairs(rep: Report) -> None:
    """Unbalanced Select/With/If/Type blocks."""
    pairs = [
        (r"^\s*Select\s+Case\b", r"^\s*End\s+Select\b", "Select Case"),
        (r"^\s*With\s+\S", r"^\s*End\s+With\b", "With"),
        (r"^\s*(?:Public|Private)\s+Type\s+\w+", r"^\s*End\s+Type\b", "Type"),
        (r"^\s*(?:Public|Private)\s+Enum\s+\w+", r"^\s*End\s+Enum\b", "Enum"),
        (r"^\s*#If\b", r"^\s*#End\s+If\b", "#If"),
    ]
    problems = []
    for path in ALL_SOURCES:
        if not path.exists():
            continue
        text = "\n".join(code for _, code in code_lines(read(path)))
        for open_re, close_re, label in pairs:
            o = len(re.findall(open_re, text, re.M))
            c = len(re.findall(close_re, text, re.M))
            if o != c:
                problems.append(f"{path.name}: {label} {o} open / {c} close")
    rep.check("block pairs balanced", problems)


def check_reserved_words(rep: Report) -> None:
    """Dim Empty() compiled to a bare 'Syntax error' with no explanation."""
    problems = []
    # "Private Type Foo" declares a type, not a variable called Type. Skip the
    # keywords that can legally follow a declaration modifier.
    not_a_variable = {
        "type", "declare", "enum", "sub", "function", "property",
        "const", "withevents", "static", "ptrsafe",
    }
    dim_re = re.compile(r"^\s*(?:Dim|Private|Public|Const|Static)\s+(\w+)", re.I)
    for path in ALL_SOURCES:
        if not path.exists():
            continue
        for i, line in code_lines(read(path)):
            m = dim_re.match(line)
            if not m:
                continue
            name = m.group(1)
            if name.lower() in not_a_variable:
                continue
            if name.lower() in RESERVED_WORDS:
                problems.append(f"{path.name}:{i}: '{name}' is a VBA reserved word")
    rep.check("no reserved words as identifiers", problems)


def check_error_sources(rep: Report) -> None:
    """Error sources named M_cPM_ReportHelpers and M_cPM_RegressionTests,
    neither of which has ever existed.

    The expected module is each component's own Attribute VB_Name, so the
    check covers every tracked component, not a hand-kept name table.
    """
    src_re = re.compile(r'"([A-Za-z_]\w*)\.([A-Za-z_]\w*)"')
    problems = []
    for path in VBA_SOURCES:
        if not path.exists():
            continue
        expected_module = module_name(read(path)) or path.stem
        current = None
        for i, line in enumerate(read(path).split("\n"), 1):
            m = PROC_START.match(line)
            if m:
                current = m.group(1)
                continue
            if line.lstrip().startswith("'"):
                continue
            for sm in src_re.finditer(line):
                mod, proc = sm.group(1), sm.group(2)
                if proc != current:
                    continue
                if mod.lower() != expected_module.lower():
                    problems.append(
                        f"{path.name}:{i}: source says '{mod}.{proc}' "
                        f"but this is {expected_module}"
                    )
    rep.check("error sources name the right module", problems)


def check_no_bare_error_numbers(rep: Report) -> None:
    """All raised error numbers must be named constants.

    Scoped to the shipped component. The regression harness raises three of its
    own bare offsets (2400-2402); those are reported separately as a note rather
    than a failure, because they are not part of the distributed surface.
    """
    problems = []
    for path in (CLASS_FILE, MODULE_FILE, NATIVE_FILE, STATS_FILE, MEASURE_FILE, REPORT_FILE):
        if not path.exists():
            continue
        for i, line in code_lines(read(path)):
            if re.search(r"Err\.Raise\s+vbObjectError\s*\+\s*\d+", line):
                problems.append(f"{path.name}:{i}: bare vbObjectError offset in Err.Raise")
    rep.check("no bare error numbers (shipped source)", problems)

    if TEST_FILE.exists():
        harness = [
            f"{TEST_FILE.name}:{i}"
            for i, line in code_lines(read(TEST_FILE))
            if re.search(r"Err\.Raise\s+vbObjectError\s*\+\s*\d+", line)
        ]
        if harness:
            print(f"note  test harness has {len(harness)} bare error numbers "
                  f"({', '.join(harness)}) - not gated")


def check_undefined_callees(rep: Report) -> None:
    """Renaming a private helper without updating its callers.

    Two things must be excluded or this produces noise: string literals, because
    assertion messages contain procedure names, and member access, because
    cPM.Stats_Min resolves against the class rather than the calling file.
    """
    problems = []
    prefixes = ("Elapsed_", "Method_", "Checkpoint_", "Stats_", "Timestamp_",
                "QPC_", "Start_", "Read_", "SystemTime_", "PM_TW_", "PM_ST_",
                "PM_MS_", "cPM_Report_")
    call_re = re.compile(r"(?<![.\w])((?:%s)\w+)\b" % "|".join(prefixes))

    for path in VBA_SOURCES:
        if not path.exists():
            continue
        raw = read(path)
        code = strip_strings("\n".join(code for _, code in code_lines(raw)))

        defined = {m.group(1) for m in PROC_START.finditer(raw)}
        defined |= {m.group(1) for m in
                    re.finditer(r"^\s*(?:Public|Private)\s+Enum\s+(\w+)", raw, re.M)}
        defined |= {m.group(1) for m in
                    re.finditer(r"^\s*(?:Public|Private)\s+Const\s+(\w+)", raw, re.M)}

        called = {m.group(1) for m in call_re.finditer(code)}
        # PM_TW_* live in the companion module; cross-file calls are expected.
        # PM_ST_* and PM_MS_* are checked only inside the module that owns them.
        # cPM_Report_* live in the optional reporting module (#40): only the test
        # module may call them, so a core file that does fails here.
        local = {c for c in called if not c.startswith("PM_TW_")
                 and (path == STATS_FILE or not c.startswith("PM_ST_"))
                 and (path == MEASURE_FILE or not c.startswith("PM_MS_"))
                 and (path != TEST_FILE or not c.startswith("cPM_Report_"))}

        for name in sorted(local - defined):
            problems.append(f"{path.name}: calls '{name}' which is not defined here")

    rep.check("no undefined local callees", problems)


def check_test_wiring(rep: Report) -> None:
    """A test can be defined but never called, or called but never defined."""
    if not TEST_FILE.exists():
        rep.check("test wiring", [f"{TEST_FILE} not found"])
        return
    text = read(TEST_FILE)
    defined = set(re.findall(r"^Private Sub (Test_[A-Za-z_0-9]+)\(\)", text, re.M))
    defined -= {d for d in defined if d.startswith("Test_Assert_")}
    called = set(re.findall(r"^\s+(Test_[A-Za-z_0-9]+)\s*$", text, re.M))
    problems = []
    for name in sorted(defined - called):
        problems.append(f"defined but never called: {name}")
    for name in sorted(called - defined):
        problems.append(f"called but never defined: {name}")
    rep.check("every test is defined and called", problems)


def check_total_steps(rep: Report) -> None:
    """TotalSteps drifted from 41 to 52 to 62 without being updated."""
    if not TEST_FILE.exists():
        rep.check("TotalSteps matches case count", [f"{TEST_FILE} not found"])
        return
    text = read(TEST_FILE)
    m = re.search(r"TotalSteps\s+As Long\s*=\s*(\d+)", text)
    if not m:
        rep.check("TotalSteps matches case count", ["TotalSteps constant not found"])
        return
    declared = int(m.group(1))
    called = set(re.findall(r"^\s+(Test_[A-Za-z_0-9]+)\s*$", text, re.M))
    problems = []
    if declared != len(called):
        problems.append(f"TotalSteps = {declared} but {len(called)} cases are invoked")
    rep.check("TotalSteps matches case count", problems)


def check_version_consistency(rep: Report) -> None:
    """The class and module shipped as 1.2.1 while everything else said 1.2.0."""
    versions: dict[str, str] = {}
    if CLASS_FILE.exists():
        m = re.search(r"VERSION:\s*(\d+\.\d+\.\d+)", read(CLASS_FILE))
        if m:
            versions[CLASS_FILE.name] = m.group(1)
    for path in (MODULE_FILE, NATIVE_FILE, STATS_FILE, MEASURE_FILE, REPORT_FILE, TEST_FILE):
        if path.exists():
            m = re.search(r"^' VERSION\n'\s+(\d+\.\d+\.\d+)", read(path), re.M)
            if m:
                versions[path.name] = m.group(1)
    if README_FILE.exists():
        m = re.search(r"Version-(\d+\.\d+\.\d+)", read(README_FILE))
        if m:
            versions["README.md"] = m.group(1)

    problems = source_version_problems(ROOT, versions)
    distinct = set(versions.values())
    if len(distinct) > 1:
        for name, v in sorted(versions.items()):
            problems.append(f"{name}: {v}")
    elif not versions:
        problems.append("no version stamp found in any file")
    rep.check("version stamps agree", problems)


def _changelog_sections(text: str) -> dict[str, str]:
    """Split a changelog into {version: body}, keyed by the heading label.

    Line endings are normalised first. A Windows checkout holds CRLF while
    `git show` returns the blob with LF, so comparing them raw reports every
    released section as changed - a failure that depends on the reader's
    platform rather than on the content.
    """
    text = text.replace("\r\n", "\n")
    out: dict[str, str] = {}
    current: str | None = None
    buf: list[str] = []
    for line in text.split("\n"):
        m = re.match(r"^## \[([^\]]+)\]", line)
        if m:
            if current is not None:
                out[current] = "\n".join(buf).rstrip()
            current, buf = m.group(1), []
            continue
        if current is not None:
            buf.append(line)
    if current is not None:
        out[current] = "\n".join(buf).rstrip()
    return out


def _tagged_changelog_body(version: str, tagged: dict[str, str]) -> str | None:
    """Return the body that was published for a released version.

    v1.4.0 is the sole legacy exception: its tag accidentally froze the shipped
    section under ``[Unreleased]``. Current ``[1.4.0]`` must therefore match
    that tagged body exactly. Later releases receive no such fallback.
    """
    if version in tagged:
        return tagged[version]
    if version == "1.4.0":
        return tagged.get("Unreleased")
    return None


def _git(*args: str) -> str | None:
    """Run a git command, returning None if git or the repository is unavailable.

    The encoding is pinned deliberately. subprocess decodes with the locale
    codepage by default, which on Windows is cp1252, so UTF-8 output from git
    came back mangled and every comparison against a file read as UTF-8 failed
    on the first non-ASCII character.
    """
    try:
        r = subprocess.run(
            ["git", *args], cwd=ROOT, capture_output=True, text=True, check=True,
            encoding="utf-8", errors="replace",
        )
        return r.stdout.strip()
    except Exception:
        return None


def _git_show(ref: str, path: str) -> str | None:
    try:
        r = subprocess.run(["git", "show", f"{ref}:{path}"], cwd=ROOT,
                           capture_output=True, text=True, check=True,
            encoding="utf-8", errors="replace")
        return r.stdout
    except Exception:
        return None


def check_changelog_released_sections_frozen(rep: Report) -> None:  # noqa: C901 - executable compatibility rules for released sections, fixture-proven
    """A released changelog section describes a tag and must never change.

    Entries have twice been appended to a released section instead of
    [Unreleased], which would claim a shipped release contained work that is not
    in its tag. Comparing each released section against its own content at that
    tag catches it without maintaining a separate list of what is allowed.

    Sections whose tag predates the changelog cannot be compared and are
    reported as unverifiable rather than passed silently. Sections with no
    local tag are reported as not tagged yet; that covers the release being
    prepared and, in a clone without all tags, older releases too.
    """
    if not CHANGELOG_FILE.exists():
        rep.check("released changelog sections frozen", ["CHANGELOG.md not found"])
        return

    # Checking `git --version` is not enough: it succeeds whenever the binary
    # exists, including when git then refuses the repository - most commonly
    # Windows' dubious-ownership guard under OneDrive. That reported every tag
    # as missing, pointing the reader at the tags rather than the real cause.
    if _git("rev-parse", "--git-dir") is None:
        rep.check("released changelog sections frozen", [])
        print("note  git cannot read this repository, so no released section was verified.")
        print("      Run 'git status' to see why. Two common causes: git is not on")
        print("      PATH (use Repository -> Open in Command Prompt), or Windows")
        print("      refuses the folder as dubious ownership, which is frequent")
        print("      under OneDrive.")
        return

    current_text = CHANGELOG_FILE.read_text(encoding="utf-8")
    current = _changelog_sections(current_text)
    problems: list[str] = []
    compared: int = 0
    unreleased: list[str] = []   # section exists, tag does not yet
    predates: list[str] = []     # tag exists, but had no changelog

    heading_counts: dict[str, int] = {}
    for version in re.findall(r"^## \[([^\]]+)\]", current_text.replace("\r\n", "\n"), re.M):
        heading_counts[version] = heading_counts.get(version, 0) + 1
    for version, count in sorted(heading_counts.items()):
        if count != 1:
            problems.append(f"CHANGELOG.md: [{version}] appears {count} times")

    # Keep the one-time v1.4.0 compatibility rule executable and bounded. The
    # negative cases prove both content drift and a later-release fallback are
    # rejected without adding a separate headline check to the gate.
    fixture_body = "released body"
    if _tagged_changelog_body("1.4.0", {"Unreleased": fixture_body}) != fixture_body:
        problems.append("internal fixture: v1.4.0 legacy promotion was not accepted")
    if _tagged_changelog_body("1.4.0", {"Unreleased": fixture_body}) == "changed body":
        problems.append("internal fixture: v1.4.0 promoted-section drift was accepted")
    if _tagged_changelog_body("1.4.1", {"Unreleased": fixture_body}) is not None:
        problems.append("internal fixture: legacy promotion exception escaped v1.4.0")

    for version, body in current.items():
        if version.lower() == "unreleased":
            continue
        tag = f"v{version}"
        # A section with no local tag is normally the release being prepared,
        # which is a different situation from a tag that predates the changelog.
        # A clone that has not fetched every tag also lands here for older
        # releases; CI fetches all tags, so it compares every released section.
        if _git("rev-parse", "-q", "--verify", f"refs/tags/{tag}") is None:
            unreleased.append(tag)
            continue

        at_tag = _git_show(tag, "CHANGELOG.md")
        if at_tag is None:
            predates.append(tag)
            continue
        tagged_sections = _changelog_sections(at_tag)
        tagged = _tagged_changelog_body(version, tagged_sections)
        if tagged is None:
            problems.append(f"{tag}: section [{version}] is absent from the changelog at that tag")
            continue
        compared += 1
        if tagged.rstrip() != body.rstrip():
            problems.append(
                f"[{version}] differs from its content at {tag}. "
                "A released section describes a tag and cannot change; "
                "move the entry to [Unreleased]."
            )

    rep.check("released changelog sections frozen", problems)
    if unreleased:
        print(f"note  {', '.join(unreleased)} not tagged yet - section is the release being prepared")
    if predates:
        print(f"note  {', '.join(predates)} predate the changelog and cannot be verified")
    if compared == 0 and not problems:
        print("note  no released section could be compared - are tags fetched?")


def check_api_declarations(rep: Report) -> None:
    """QueryPerformanceCounter and timeGetSystemTime must each have one call site.

    The declarations live in the native-timing module under the PM_NT_ prefix
    (#37); the calls are counted across that module and the class together.
    Other native timing APIs (timeGetTime, GetTickCount) have several call
    sites by design and are not checked here.
    """
    missing = [str(path) for path in (CLASS_FILE, NATIVE_FILE) if not path.exists()]
    if missing:
        rep.check("native APIs have a single call site", [f"{path} not found" for path in missing])
        return
    text = "\n".join(code for path in (CLASS_FILE, NATIVE_FILE) for _, code in code_lines(read(path)))
    problems = []
    for api in ("PM_NT_QueryPerformanceCounter", "PM_NT_timeGetSystemTime"):
        # Declarations read "Name Lib \"kernel32\" Alias ...", so "Name(" only
        # ever matches a genuine call site.
        calls = len(re.findall(rf"\b{api}\(", text))
        if calls != 1:
            problems.append(f"{api}: {calls} call sites, expected exactly 1")
    rep.check("native APIs have a single call site", problems)


def check_release_provenance_fixtures(rep: Report) -> None:
    """Delegate the strict provenance matrix to its own module.

    The matrix asserts process exit codes against a copy of the release tool in
    throwaway repositories, so unlike the changelog fixtures it cannot run
    inline. Invoking it here keeps it enforced by the same gate rather than by
    whoever remembers to run it, which is the failure this check exists to
    prevent in the first place.
    """
    harness = ROOT / "tools" / "test_release_provenance.py"
    if not harness.exists():
        rep.check("release provenance strict fixtures",
                  [f"harness not found: {harness}"])
        return

    with tempfile.TemporaryDirectory() as td:
        out = Path(td) / "provenance-fixtures.json"
        proc = subprocess.run(
            [sys.executable, str(harness), "--json", str(out)],
            cwd=str(ROOT), capture_output=True, text=True,
            encoding="utf-8", errors="replace",
        )
        problems: list[str] = []
        if out.exists():
            problems = json.loads(out.read_text(encoding="utf-8")).get("failures", [])
        # A crash before the result document is written must still fail the gate.
        if proc.returncode != 0 and not problems:
            problems = [f"harness exited {proc.returncode}"]
            tail = (proc.stderr or proc.stdout).strip().splitlines()[-5:]
            problems.extend(f"  {line}" for line in tail)

    rep.check("release provenance strict fixtures", problems)


def check_readme_facts(rep: Report) -> None:
    """The README's version, regression and check facts drifted by hand (#89).

    The README renders them from the source and the certified evidence. Its
    check list comes from tools/gate_checks.py, so the gate must run exactly
    those checks, in that order, with this one last.
    """
    problems, notes = facts_problems(ROOT)
    for note in notes:
        print(f"note  {note}")
    ran = tuple(str(result["check"]) for result in rep.results) + (FACTS_CHECK,)
    if ran != GATE_CHECKS:
        problems.append("the checks run differ from tools/gate_checks.py: "
                        f"ran {list(ran)}, listed {list(GATE_CHECKS)}")
    rep.check(FACTS_CHECK, problems + facts_fixture_problems())


# --------------------------------------------------------------------------- #
# Result output and entry point
# --------------------------------------------------------------------------- #

def write_json(rep: Report, path: Path) -> None:
    """Emit a machine-readable result document.

    A release currently rests on a human asserting that the checks passed. An
    artifact lets that assertion be verified after the fact, and lets the
    provenance block point at a run rather than a recollection.
    """
    payload = {
        "tool": "vba_lint",
        "generated": datetime.now(timezone.utc).isoformat(timespec="seconds"),
        "commit": _git("rev-parse", "HEAD"),
        "branch": _git("rev-parse", "--abbrev-ref", "HEAD"),
        "dirty": bool(_git("status", "--porcelain")),
        "platform": platform.platform(),
        "checks_run": rep.checks_run,
        "failures": len(rep.failures),
        "passed": not rep.failures,
        "results": rep.results,
        "release_state": rep.release_state,
    }
    path.parent.mkdir(parents=True, exist_ok=True)
    path.write_text(json.dumps(payload, indent=2) + "\n", encoding="utf-8")
    print(f"\nresults written to {path}")


def main() -> int:
    ap = argparse.ArgumentParser(description="Static consistency checks for the VBA sources.")
    ap.add_argument("--json", metavar="PATH",
                    help="Also write a machine-readable result document to PATH.")
    ap.add_argument("--wiki-root", type=Path,
                    default=Path(os.environ.get("PERFORMANCE_MANAGER_WIKI", ROOT / ".cache/release-wiki")),
                    help="Clean checkout of the wiki commit pinned in tools/release-state.json")
    args = ap.parse_args()

    if INVENTORY_ERROR:
        print(f"FAIL  {INVENTORY_ERROR}")
        return 1
    missing = [p for p in (CLASS_FILE, MODULE_FILE, NATIVE_FILE, STATS_FILE, MEASURE_FILE,
                           REPORT_FILE, TEST_FILE)
               if not p.exists()]
    if missing:
        for p in missing:
            print(f"FAIL  source not found: {p}")
        return 1

    print("VBA static checks")
    print("-" * 60)

    rep = Report()
    check_conflict_markers(rep)
    check_procedure_balance(rep)
    check_block_pairs(rep)
    check_reserved_words(rep)
    check_error_sources(rep)
    check_no_bare_error_numbers(rep)
    check_undefined_callees(rep)
    check_test_wiring(rep)
    check_total_steps(rep)
    check_version_consistency(rep)
    check_api_declarations(rep)
    check_changelog_released_sections_frozen(rep)
    check_release_provenance_fixtures(rep)
    # The source inventory must build, with no unclassified component or
    # procedure and no duplicate error number, and the installation documents
    # must name its core sources in import order (#42).
    rep.check(INVENTORY_CHECK, inventory_problems(
        TRACKED_VBA, PROVENANCE_REQUIRED + PROVENANCE_OPTIONAL)
        + source_inventory_problems(ROOT))
    # All tracked shipped, demo and regression exports, including future ones.
    sources = {path: read(ROOT / path) for path in under(TRACKED_VBA, *ROOTS)}
    label_problems, assignment_problems = analyse(sources)
    label_fixtures, assignment_fixtures = fixture_problems()
    rep.check(LABEL_CHECK, label_problems + label_fixtures)
    rep.check(ASSIGN_CHECK, assignment_problems + assignment_fixtures)
    # Every external workflow action, including steps reached through local
    # actions, must be pinned to a full commit SHA or image digest (#46).
    pin_problems, _ = analyse_pins(repository_files(ROOT))
    rep.check(PIN_CHECK, pin_problems + pin_fixture_problems())
    # A tracked binary needs an approved path or an allowlist digest (#84).
    rep.check(BINARY_CHECK, binary_problems(ROOT))
    # Relative links and anchors in tracked Markdown resolve (#85).
    rep.check(LINK_CHECK, link_problems(ROOT))
    # Per-component source rules and layout over every tracked export (#83).
    exports = under(TRACKED_VBA, *ROOTS)
    rules = rule_problems({path: (ROOT / path).read_bytes() for path in exports})
    fixtures = rule_fixture_problems()
    for name, found in rules.items():
        rep.check(name, found + fixtures[name])
    rep.check(FORMAT_CHECK, format_problems(ROOT, exports) + format_fixture_problems())
    release_results, metadata = release_state_results(ROOT, args.wiki_root, len(GATE_CHECKS))
    rep.release_state = metadata
    print(f"note  source {metadata.get('source_commit')}; wiki {metadata.get('wiki_commit')} "
          f"(expected {metadata.get('expected_wiki_commit')})")
    for name, problems in release_results.items():
        rep.check(name, problems)
    # Tracked documents name no other repository, and name or refer to the
    # maintainer only where the wording allowlist says why (#211).
    rep.check(WORDING_CHECK, wording_problems(ROOT))
    check_readme_facts(rep)

    print("-" * 60)

    if args.json:
        write_json(rep, Path(args.json))

    if rep.failures:
        print(f"{len(rep.failures)} of {rep.checks_run} checks failed:")
        for f in rep.failures:
            print(f"  - {f}")
        return 1

    print(f"all {rep.checks_run} checks passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())

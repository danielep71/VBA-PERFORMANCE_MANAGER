#!/usr/bin/env python3
"""Strict-mode fixture matrix for release_provenance.py."""

from __future__ import annotations

import argparse
import hashlib
import importlib.util
import io
import json
import re
import shutil
import subprocess
import sys
import tempfile
import unittest
import warnings
import zipfile
from pathlib import Path
from typing import Any

TOOL = Path(__file__).resolve().parent / "release_provenance.py"
ROOT = TOOL.parent.parent
PROVENANCE_MARKER = "## 🔐 Provenance"

SOURCES = [
    "src/modules/M_cPM_TIMEWASTERS.bas",
    "src/modules/M_cPM_NATIVE_TIMING.bas",
    "src/modules/M_cPM_STATISTICS.bas",
    "src/modules/M_cPM_MEASUREMENT.bas",
    "src/classes/cPerformanceManager.cls",
    "src/modules/M_cPM_REPORTING.bas",
    "test/M_cPM_Test.bas",
    "demo/M_cPM_DEMO.bas",
    "demo/M_cPM_USAGE_EXAMPLES.bas",
    "demo/M_DEMO_BUILDER.bas",
]
# The modules release_provenance.py imports, and the role manifest it reads.
HELPERS = ("vba_inventory.py", "build_workbook.py", "vba_project.py")
ROLES = "source-roles.json"
WORKBOOK = "PERFORMANCE MANAGER.xlsm"
CORE_NS = "http://schemas.openxmlformats.org/package/2006/metadata/core-properties"
X15AC_NS = "http://schemas.microsoft.com/office/spreadsheetml/2010/11/ac"
CLEAN_PARTS: dict[str, str | bytes | None] = {
    "[Content_Types].xml": '<?xml version="1.0"?><Types/>',
    "_rels/.rels": '<?xml version="1.0"?><Relationships/>',
    "docProps/core.xml": ('<?xml version="1.0"?><cp:coreProperties '
                          f'xmlns:cp="{CORE_NS}"><cp:category></cp:category></cp:coreProperties>'),
    "xl/workbook.xml": '<?xml version="1.0"?><workbook><sheets/></workbook>',
    "xl/worksheets/sheet1.xml": '<?xml version="1.0"?><worksheet><headerFooter/></worksheet>',
    "xl/vbaProject.bin": b"fixture vba project",
}


def make_workbook(**changes: str | bytes | None) -> bytes:
    """A minimal Office Open XML workbook; changes add, replace or (None) drop parts."""
    parts = {**CLEAN_PARTS, **changes}
    buffer = io.BytesIO()
    with zipfile.ZipFile(buffer, "w", zipfile.ZIP_DEFLATED) as book:
        for name, body in parts.items():
            if body is not None:
                book.writestr(zipfile.ZipInfo(name, (2026, 1, 1, 0, 0, 0)), body)
    return buffer.getvalue()


WORKBOOK_BYTES = make_workbook()
LICENSE_TEXT = b"fixture license text\n"
NOTICE_TEXT = b"fixture notice text\n"
NOTES = "NOTES.txt"


def package_name(version: str) -> str:
    return f"VBA-Performance-Manager-v{version}.zip"


ASSET = package_name("1.4.0")

VALID = {
    "--version": "1.4.0",
    "--tag": "v1.4.0",
    "--asset": ASSET,
    "--excel": "Microsoft 365 MSO, Version 2607, Build 16.0.20228.20188",
    "--bitness": "64-bit",
    "--cases": "80",
    "--assertions": "643",
    "--failures": "0",
}


def _git(repo: Path, *args: str) -> None:
    subprocess.run(
        ["git", *args], cwd=repo, check=True, capture_output=True, text=True,
        encoding="utf-8", errors="replace",
    )


def fixture_module(rel: str) -> str:
    """A minimal module that tools/build_workbook.py accepts."""
    header = "VERSION 1.0 CLASS\nBEGIN\n  MultiUse = -1  'True\nEND\n" if rel.endswith(".cls") else ""
    return f'{header}Attribute VB_Name = "{Path(rel).stem}"\n\' fixture content for {rel}\n'


def make_repo(
    tmp: Path,
    tag: str = "v1.4.0",
    *,
    version: str = "1.4.0",
    annotated: bool = True,
    include_version: bool = True,
    include_license: bool = True,
    include_roles: bool = True,
) -> Path:
    repo = tmp / "repo"
    (repo / "tools").mkdir(parents=True)
    shutil.copy2(TOOL, repo / "tools" / TOOL.name)
    for helper in HELPERS:
        shutil.copy2(TOOL.parent / helper, repo / "tools" / helper)
    if include_roles:
        shutil.copy2(TOOL.parent / ROLES, repo / "tools" / ROLES)

    for rel in SOURCES:
        path = repo / rel
        path.parent.mkdir(parents=True, exist_ok=True)
        path.write_text(fixture_module(rel), encoding="utf-8")
    if include_version:
        (repo / "VERSION").write_text(version + "\n", encoding="utf-8")
    # A tracked file outside the hashed source set, which only the complete
    # tracked-content check covers.
    (repo / NOTES).write_text("tracked, not hashed\n", encoding="utf-8")
    if include_license:
        (repo / "LICENSE").write_bytes(LICENSE_TEXT)
        (repo / "NOTICE").write_bytes(NOTICE_TEXT)

    _git(repo, "init", "-q", "-b", "main")
    _git(repo, "config", "user.email", "fixture@example.invalid")
    _git(repo, "config", "user.name", "fixture")
    _git(repo, "add", "-A")
    _git(repo, "commit", "-q", "-m", "fixture baseline")
    if tag:
        if annotated:
            _git(repo, "tag", "-a", tag, "-m", f"fixture {tag}")
        else:
            _git(repo, "tag", tag)

    write_package(repo, package_name(version))
    return repo


def write_package(repo: Path, name: str = ASSET, members: list[tuple[str, bytes]] | None = None,
                  *, compression: int = zipfile.ZIP_DEFLATED) -> Path:
    """Write a Release package; by default the valid workbook, LICENSE and NOTICE."""
    if members is None:
        members = [(WORKBOOK, WORKBOOK_BYTES), ("LICENSE", LICENSE_TEXT), ("NOTICE", NOTICE_TEXT)]
    path = repo / name
    with zipfile.ZipFile(path, "w", compression) as package, warnings.catch_warnings():
        warnings.simplefilter("ignore", UserWarning)   # duplicate members are a fixture
        for member, data in members:
            package.writestr(member, data)
    return path


def run(repo: Path, *args: str) -> subprocess.CompletedProcess[str]:
    return subprocess.run(
        [sys.executable, str(repo / "tools" / TOOL.name), *args], cwd=repo,
        capture_output=True, text=True, encoding="utf-8", errors="replace",
    )


def valid_args(**overrides: str | None) -> list[str]:
    merged = dict(VALID)
    for key, value in overrides.items():
        flag = "--" + key.replace("_", "-")
        if value is None:
            merged.pop(flag, None)
        else:
            merged[flag] = value
    result: list[str] = []
    for flag, value in merged.items():
        result += [flag, value]
    return result


class Matrix:
    def __init__(self, verbose: bool = True) -> None:
        self.failures: list[str] = []
        self.run_count = 0
        self.verbose = verbose

    def case(self, name: str, ok: bool, detail: str = "") -> None:
        self.run_count += 1
        if ok:
            if self.verbose:
                print(f"ok    {name}")
            return
        self.failures.append(f"{name}: {detail}" if detail else name)
        if self.verbose:
            print(f"FAIL  {name}")
            if detail:
                print(f"        {detail}")

    def rejects(
        self, name: str, repo: Path, args: list[str], *,
        out_name: str = "release-manifest.json", expected: str | tuple[str, ...] | None = None,
    ) -> None:
        out = repo / out_name
        sentinel = "PREVIOUS MANIFEST - MUST NOT BE TOUCHED\n"
        out.parent.mkdir(parents=True, exist_ok=True)
        out.write_text(sentinel, encoding="utf-8")
        before = out.stat().st_mtime_ns
        proc = run(repo, *args, "--out", out_name)

        problems = []
        if proc.returncode != 1:
            problems.append(f"exit {proc.returncode}, expected 1")
        if PROVENANCE_MARKER in proc.stdout:
            problems.append("a publishable provenance block was printed")
        if out.read_text(encoding="utf-8") != sentinel:
            problems.append("the existing --out file was overwritten")
        if out.stat().st_mtime_ns != before:
            problems.append("the existing --out file was touched")
        for text in (expected,) if isinstance(expected, str) else expected or ():
            if text not in proc.stderr:
                problems.append(f"stderr does not contain {text!r}")
        self.case(name, not problems, "; ".join(problems))


def _argument_cases(m: Matrix, tmp: Path) -> None:
    """Missing, malformed and inconsistent arguments; parser syntax errors."""
    repo = make_repo(tmp / "a")

    m.rejects("missing --version", repo, valid_args(version=None))
    m.rejects("missing --asset", repo, valid_args(asset=None))
    m.rejects("missing --tag", repo, valid_args(tag=None))
    m.rejects("missing --excel", repo, valid_args(excel=None))
    m.rejects("missing --bitness", repo, valid_args(bitness=None))
    m.rejects("missing --cases", repo, valid_args(cases=None))
    m.rejects("missing --assertions", repo, valid_args(assertions=None))
    m.rejects("missing --failures", repo, valid_args(failures=None))
    m.rejects("blank --excel", repo, valid_args(excel="   "))

    m.rejects("asset file does not exist", repo, valid_args(asset="NOT THERE.xlsm"))
    (repo / "a-directory").mkdir()
    m.rejects("asset is not a regular file", repo, valid_args(asset="a-directory"))
    m.rejects("cases is zero", repo, valid_args(cases="0"))
    m.rejects("cases is negative", repo, valid_args(cases="-1"))
    m.rejects("assertions is zero", repo, valid_args(assertions="0"))
    m.rejects("failures is negative", repo, valid_args(failures="-1"))
    m.rejects("failures is non-zero", repo, valid_args(failures="1"))

    m.rejects("malformed version", repo, valid_args(version="1.4"))
    m.rejects("malformed tag", repo, valid_args(tag="release-1.4.0"))
    m.rejects("version and tag disagree", repo, valid_args(version="9.9.9", tag="v1.4.0"))
    m.rejects("version has a leading zero", repo, valid_args(version="01.4.0", tag="v01.4.0"))
    m.rejects("tag has a leading zero", repo, valid_args(tag="v01.4.0"))
    m.rejects("pre-release numeric identifier has a leading zero", repo,
              valid_args(version="1.4.0-01", tag="v1.4.0-01"))
    m.rejects("empty pre-release identifier is invalid", repo,
              valid_args(version="1.4.0-", tag="v1.4.0-"))

    for name, extra in [
        ("unknown option is exit 2", ["--nonsense"]),
        ("non-integer count is exit 2", ["--cases", "eighty"]),
        ("invalid bitness choice is exit 2", ["--bitness", "128-bit"]),
    ]:
        proc = run(repo, *valid_args(), *extra)
        m.case(name, proc.returncode == 2, f"exit {proc.returncode}, expected 2")


def _identity_cases(m: Matrix, tmp: Path) -> None:
    """Tag identity, HEAD, the working tree and the hashed sources."""
    untagged = make_repo(tmp / "b", tag="")
    m.rejects("tag does not exist", untagged, valid_args())
    lightweight = make_repo(tmp / "c", annotated=False)
    m.rejects("lightweight tag is rejected", lightweight, valid_args(), expected="annotated tag")

    ahead = make_repo(tmp / "d")
    (ahead / SOURCES[1]).write_text("' a later commit\n", encoding="utf-8")
    _git(ahead, "add", "-A")
    _git(ahead, "commit", "-q", "-m", "later than the tag")
    m.rejects("HEAD is not the tag target", ahead, valid_args())

    dirty = make_repo(tmp / "e")
    (dirty / SOURCES[1]).write_text("' uncommitted edit\n", encoding="utf-8")
    m.rejects("tracked file is modified", dirty, valid_args())

    missing_src = make_repo(tmp / "f", tag="")
    (missing_src / SOURCES[0]).unlink()
    _git(missing_src, "add", "-A")
    _git(missing_src, "commit", "-q", "-m", "drop a required source")
    _git(missing_src, "tag", "-a", "v1.4.0", "-m", "fixture")
    m.rejects("required source is missing", missing_src, valid_args())

    content = make_repo(tmp / "g")
    _git(content, "update-index", "--assume-unchanged", SOURCES[1])
    (content / SOURCES[1]).write_text("' drifted from the tag\n", encoding="utf-8")
    m.rejects("source content differs from the tag", content, valid_args())

    # #42: the required and optional sources come from the role manifest, which
    # must be present and must match the tag like the sources it names.
    no_roles = make_repo(tmp / "g1", include_roles=False)
    m.rejects("role manifest is missing", no_roles, valid_args(),
              expected="tools/source-roles.json: unreadable")
    roles = make_repo(tmp / "g2")
    _git(roles, "update-index", "--assume-unchanged", f"tools/{ROLES}")
    manifest = roles / "tools" / ROLES
    manifest.write_text(manifest.read_text(encoding="utf-8").replace('"core"', '"optional"', 1),
                        encoding="utf-8")
    m.rejects("role manifest differs from the tag", roles, valid_args(),
              expected=f"tools/{ROLES}: differs from v1.4.0")


def _tracked_content_cases(m: Matrix, tmp: Path) -> None:
    """#71: index flags and the complete tracked-content check."""
    # #71: git status trusts the index, so index flags can hide an edited
    # tracked file that is outside the hashed source set.
    hidden = make_repo(tmp / "o")
    _git(hidden, "update-index", "--assume-unchanged", NOTES)
    (hidden / NOTES).write_text("edited behind assume-unchanged\n", encoding="utf-8")
    m.rejects("assume-unchanged hides a modified non-hashed file", hidden, valid_args(),
              expected=("assume-unchanged", f"differs: {NOTES}"))

    skipped = make_repo(tmp / "p")
    _git(skipped, "update-index", "--skip-worktree", NOTES)
    (skipped / NOTES).write_text("edited behind skip-worktree\n", encoding="utf-8")
    m.rejects("skip-worktree hides a modified non-hashed file", skipped, valid_args(),
              expected=("skip-worktree", f"differs: {NOTES}"))

    deleted = make_repo(tmp / "q")
    _git(deleted, "update-index", "--skip-worktree", NOTES)
    (deleted / NOTES).unlink()
    m.rejects("skip-worktree hides a deleted file", deleted, valid_args(),
              expected=("skip-worktree", f"missing: {NOTES}"))

    flag_only = make_repo(tmp / "r")
    _git(flag_only, "update-index", "--assume-unchanged", NOTES)
    m.rejects("an index flag is rejected even without an edit", flag_only, valid_args(),
              expected=f"git update-index --no-assume-unchanged -- {NOTES}")

    both_flags = make_repo(tmp / "s")
    _git(both_flags, "update-index", "--assume-unchanged", NOTES)
    _git(both_flags, "update-index", "--skip-worktree", NOTES)
    m.rejects("both index flags on one entry are reported", both_flags, valid_args(),
              expected=("assume-unchanged", "skip-worktree"))

    gitlink = make_repo(tmp / "t", tag="")
    base = subprocess.run(["git", "rev-parse", "HEAD"], cwd=gitlink, capture_output=True,
                          text=True, encoding="utf-8").stdout.strip()
    _git(gitlink, "update-index", "--add", "--cacheinfo", f"160000,{base},vendor/module")
    _git(gitlink, "commit", "-q", "-m", "track a gitlink")
    _git(gitlink, "tag", "-a", "v1.4.0", "-m", "fixture")
    m.rejects("an unverifiable tracked entry fails closed", gitlink, valid_args(),
              expected="vendor/module: tracked commit 160000 cannot be verified")


def _package_cases(m: Matrix, tmp: Path) -> None:
    """#72: the Release package and its LICENSE and NOTICE."""
    # #72: the Release package must carry the tagged LICENSE and NOTICE
    # with exactly one workbook, and nothing else.
    def package_rejects(name: str, label: str, expected: str, *,
                        members: list[tuple[str, bytes]] | None = None,
                        asset_name: str = ASSET, **repo_kwargs: Any) -> None:
        repo_dir = make_repo(tmp / f"pkg-{label}", **repo_kwargs)
        if members is not None:
            write_package(repo_dir, asset_name, members)
        m.rejects(name, repo_dir, valid_args(asset=asset_name), expected=expected)

    wb, lic, notice = (WORKBOOK, WORKBOOK_BYTES), ("LICENSE", LICENSE_TEXT), ("NOTICE", NOTICE_TEXT)
    package_rejects("package without LICENSE", "no-license", "package is missing LICENSE",
                    members=[wb, notice])
    package_rejects("package without NOTICE", "no-notice", "package is missing NOTICE",
                    members=[wb, lic])
    package_rejects("package NOTICE differs from the tag", "notice-drift",
                    "package NOTICE differs from NOTICE at v1.4.0",
                    members=[wb, lic, ("NOTICE", b"edited notice\n")])
    package_rejects("package LICENSE line endings differ from the tag", "license-crlf",
                    "package LICENSE differs from LICENSE at v1.4.0",
                    members=[wb, ("LICENSE", LICENSE_TEXT.replace(b"\n", b"\r\n")), notice])
    package_rejects("package without a workbook", "no-workbook", "package has no .xlsm workbook",
                    members=[lic, notice])
    package_rejects("package with two workbooks", "two-workbooks", "exactly one is allowed",
                    members=[wb, ("Other.xlsm", WORKBOOK_BYTES), lic, notice])
    package_rejects("package with an empty workbook", "empty-workbook", "is empty",
                    members=[(WORKBOOK, b""), lic, notice])
    package_rejects("package with an unexpected file", "extra", "unexpected file 'README.md'",
                    members=[wb, lic, notice, ("README.md", b"extra\n")])
    package_rejects("package with a nested member", "nested", "not a plain file at the package root",
                    members=[wb, ("legal/LICENSE", LICENSE_TEXT), lic, notice])
    package_rejects("package with a directory entry", "directory", "not a plain file at the package root",
                    members=[wb, lic, notice, ("docs/", b"")])
    package_rejects("package with a duplicate member", "duplicate", "lists 'NOTICE' more than once",
                    members=[wb, lic, notice, notice])
    package_rejects("package named for another version", "wrong-name",
                    "must be the Release package 'VBA-Performance-Manager-v1.4.0.zip'",
                    asset_name=package_name("1.4.1"),
                    members=[wb, lic, notice])
    package_rejects("LICENSE missing from the tagged source", "untracked-license",
                    "LICENSE is missing from tagged source v1.4.0",
                    members=[wb, lic, notice], include_license=False)

    # #191: the packaged workbook carries no managed-machine metadata.
    rejected_metadata: dict[str, tuple[dict[str, str | bytes | None], str]] = {
        "label": ({"docMetadata/LabelInfo.xml": '<labelList/>'},
                  "sensitivity label part: docMetadata/LabelInfo.xml"),
        "label-rel": ({"_rels/.rels": '<Relationships><Relationship Type="x/classificationlabels"/>'
                                      '</Relationships>'},
                      "relates a sensitivity label part in _rels/.rels"),
        "msip": ({"docProps/custom.xml": '<Properties><property name="MSIP_Label_x_Enabled"/>'
                                         '</Properties>'},
                 "sensitivity-label properties in docProps/custom.xml"),
        "category": ({"docProps/core.xml": f'<cp:coreProperties xmlns:cp="{CORE_NS}">'
                                           '<cp:category>Internal</cp:category></cp:coreProperties>'},
                     "sets the document category in docProps/core.xml"),
        "status": ({"docProps/core.xml": f'<cp:coreProperties xmlns:cp="{CORE_NS}">'
                                         '<cp:contentStatus>Restricted</cp:contentStatus></cp:coreProperties>'},
                   "sets the document contentStatus in docProps/core.xml"),
        # #213: another prefix for the same namespace is still the same element.
        "category-prefix": ({"docProps/core.xml": f'<p:coreProperties xmlns:p="{CORE_NS}">'
                                                  '<p:category>Internal</p:category></p:coreProperties>'},
                            "sets the document category in docProps/core.xml"),
        # #213: a UTF-16 part is decoded from its byte-order mark, not as UTF-8.
        "category-utf16": ({"docProps/core.xml": (f'<?xml version="1.0" encoding="UTF-16"?>'
                                                  f'<cp:coreProperties xmlns:cp="{CORE_NS}">'
                                                  '<cp:category>Internal</cp:category>'
                                                  '</cp:coreProperties>').encode("utf-16")},
                           "sets the document category in docProps/core.xml"),
        "abspath": ({"xl/workbook.xml": f'<workbook xmlns:x15ac="{X15AC_NS}">'
                                        '<x15ac:absPath url="C:/Users/someone/"/></workbook>'},
                    "folder it was saved from in xl/workbook.xml"),
        "footer-prefix": ({"xl/worksheets/sheet1.xml": '<s:worksheet xmlns:s="urn:s"><s:headerFooter>'
                                                       '<s:oddFooter>&amp;CText</s:oddFooter>'
                                                       '</s:headerFooter></s:worksheet>'},
                          "print header or footer in xl/worksheets/sheet1.xml"),
        "malformed": ({"xl/workbook.xml": '<workbook><sheets></workbook>'},
                      "workbook part xl/workbook.xml is not well-formed XML"),
        "doctype": ({"xl/workbook.xml": '<!DOCTYPE workbook [<!ENTITY a "a">]><workbook/>'},
                    "workbook part xl/workbook.xml declares a DOCTYPE"),
        # #213: a readable ZIP that is not a workbook is refused.
        "not-a-workbook": ({"[Content_Types].xml": None, "xl/workbook.xml": None,
                            "xl/vbaProject.bin": None},
                           "package workbook is not a readable Office Open XML file: missing"),
        "footer": ({"xl/worksheets/sheet1.xml": '<worksheet><headerFooter><oddFooter>&amp;CText'
                                                '</oddFooter></headerFooter></worksheet>'},
                   "print header or footer in xl/worksheets/sheet1.xml"),
        "header": ({"xl/worksheets/sheet1.xml": '<worksheet><headerFooter><firstHeader>Text'
                                                '</firstHeader></headerFooter></worksheet>'},
                   "print header or footer in xl/worksheets/sheet1.xml"),
    }
    for label, (changes, expected) in rejected_metadata.items():
        package_rejects(f"package workbook metadata: {label}", f"meta-{label}", expected,
                        members=[(WORKBOOK, make_workbook(**changes)), lic, notice])
    package_rejects("package workbook that is not Office Open XML", "meta-not-ooxml",
                    "package workbook is not a readable Office Open XML file",
                    members=[(WORKBOOK, b"not a workbook"), lic, notice])

    bare = make_repo(tmp / "pkg-bare")
    (bare / WORKBOOK).write_bytes(WORKBOOK_BYTES)
    m.rejects("a bare workbook asset is rejected", bare, valid_args(asset=WORKBOOK),
              expected="must be the Release package")

    not_zip = make_repo(tmp / "pkg-not-zip")
    (not_zip / ASSET).write_bytes(b"fixture bytes that are not a ZIP")
    m.rejects("an asset that is not a ZIP is rejected", not_zip, valid_args(),
              expected="is not a readable ZIP package")

    corrupt = make_repo(tmp / "pkg-corrupt")
    write_package(corrupt, members=[wb, lic, notice], compression=zipfile.ZIP_STORED)
    raw = bytearray((corrupt / ASSET).read_bytes())
    offset = raw.find(WORKBOOK_BYTES)
    raw[offset] ^= 0xFF
    (corrupt / ASSET).write_bytes(bytes(raw))
    m.rejects("a corrupt package member is rejected", corrupt, valid_args(),
              expected="is corrupt (CRC mismatch)")


def _output_cases(m: Matrix, tmp: Path) -> None:
    """VERSION identity, protected --out destinations and write failures."""
    wrong_version = make_repo(tmp / "h", tag="v9.9.9", version="1.4.0")
    m.rejects("requested version disagrees with tagged VERSION", wrong_version,
              valid_args(version="9.9.9", tag="v9.9.9"), expected="VERSION")
    missing_version = make_repo(tmp / "i", include_version=False)
    m.rejects("tagged VERSION is required", missing_version, valid_args(), expected="VERSION")

    alias_asset = make_repo(tmp / "j")
    original_asset = (alias_asset / ASSET).read_bytes()
    proc = run(alias_asset, *valid_args(), "--out", ASSET)
    m.case(
        "--out cannot alias the release asset",
        proc.returncode == 1 and PROVENANCE_MARKER not in proc.stdout
        and (alias_asset / ASSET).read_bytes() == original_asset
        and "aliases a protected release input" in proc.stderr,
        proc.stderr.strip()[:300],
    )

    alias_source = make_repo(tmp / "k")
    source_path = alias_source / SOURCES[1]
    original_source = source_path.read_bytes()
    proc = run(alias_source, *valid_args(), "--out", SOURCES[1])
    m.case(
        "--out cannot alias a protected source",
        proc.returncode == 1 and PROVENANCE_MARKER not in proc.stdout
        and source_path.read_bytes() == original_source
        and "aliases a protected release input" in proc.stderr,
        proc.stderr.strip()[:300],
    )

    tracked_output = make_repo(tmp / "tracked-output", tag="")
    for rel in ("README.md", "docs/release notes [draft].md"):
        target = tracked_output / rel
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_text("tracked content must survive\n", encoding="utf-8")
    _git(tracked_output, "add", "-A")
    _git(tracked_output, "commit", "-q", "-m", "track documentation")
    _git(tracked_output, "tag", "-a", "v1.4.0", "-m", "fixture")
    for destination in (
        "README.md", "docs/../README.md", str(tracked_output / "README.md"),
        "docs/release notes [draft].md",
    ):
        target = (tracked_output / destination).resolve()
        before_bytes = target.read_bytes()
        before_mtime = target.stat().st_mtime_ns
        proc = run(tracked_output, *valid_args(), "--out", destination)
        m.case(
            f"--out rejects tracked destination {destination}",
            proc.returncode == 1 and PROVENANCE_MARKER not in proc.stdout
            and "aliases a tracked file" in proc.stderr
            and target.read_bytes() == before_bytes
            and target.stat().st_mtime_ns == before_mtime,
            proc.stderr.strip()[:300],
        )

    write_failure = make_repo(tmp / "l")
    (write_failure / "manifest-target").mkdir()
    proc = run(write_failure, *valid_args(), "--out", "manifest-target")
    m.case(
        "manifest write failure emits no publishable Markdown",
        proc.returncode == 1 and PROVENANCE_MARKER not in proc.stdout
        and "manifest write failed" in proc.stderr,
        f"exit={proc.returncode}; stdout={proc.stdout[:80]!r}; stderr={proc.stderr[:200]!r}",
    )


def _documentation_cases(m: Matrix, tmp: Path) -> None:
    """The documented invocation matches the tool docstring."""
    releasing = ROOT / "RELEASING.md"
    problems = []
    if not releasing.exists():
        problems.append("RELEASING.md not found")
    else:
        spec = importlib.util.spec_from_file_location("_rp", TOOL)
        assert spec is not None and spec.loader is not None
        mod = importlib.util.module_from_spec(spec)
        spec.loader.exec_module(mod)
        found = re.search(
            r"```bash\n(python tools/release_provenance\.py --version.*?)\n```",
            releasing.read_text(encoding="utf-8"), re.S,
        )
        if not found:
            problems.append("RELEASING.md has no provenance invocation block")
        elif found.group(1) not in (mod.__doc__ or ""):
            problems.append("the RELEASING.md invocation is not verbatim in the tool docstring")
    m.case("documented invocation matches the tool docstring", not problems, "; ".join(problems))


def _manifest_problems(manifest_path: Path) -> list[str]:
    """Check the manifest written by a valid invocation."""
    problems: list[str] = []
    if not manifest_path.exists():
        problems.append("no manifest was written")
    else:
        data = json.loads(manifest_path.read_text(encoding="utf-8"))
        head = subprocess.run(
            ["git", "rev-parse", "HEAD"], cwd=manifest_path.parent, capture_output=True,
            text=True, encoding="utf-8",
        ).stdout.strip()
        if data.get("version") != "1.4.0":
            problems.append(f"version is {data.get('version')!r}")
        if data.get("tag") != "v1.4.0":
            problems.append(f"tag is {data.get('tag')!r}")
        if data.get("commit") != head:
            problems.append("commit does not match HEAD")
        if data.get("tag_problems") != []:
            problems.append(f"tag_problems is {data.get('tag_problems')!r}")
        if data["certification"]["failures"] != 0:
            problems.append("certification.failures is not 0")
        scope = data.get("scope", {})
        for key in (
            "source_files_match_tag", "head_equals_tag_target", "tag_is_annotated",
            "version_matches_tagged_source", "tracked_files_unmodified",
        ):
            if scope.get(key) is not True:
                problems.append(f"scope.{key} is {scope.get(key)!r}")
        if ASSET not in data.get("sha256", {}):
            problems.append("the asset digest is absent")
        members = data.get("package", {}).get("members", {})
        expected_members = {
            WORKBOOK: hashlib.sha256(WORKBOOK_BYTES).hexdigest(),
            "LICENSE": hashlib.sha256(LICENSE_TEXT).hexdigest(),
            "NOTICE": hashlib.sha256(NOTICE_TEXT).hexdigest(),
        }
        if members != expected_members:
            problems.append(f"package members are {members!r}")
        if scope.get("package_contents_verified") is not True:
            problems.append("scope.package_contents_verified is not true")
        inventory = data.get("source_inventory", {})
        roles_digest = hashlib.sha256((manifest_path.parent / "tools" / ROLES).read_bytes()).hexdigest()
        if inventory != {"roles": f"tools/{ROLES}", "roles_sha256": roles_digest,
                         "required": SOURCES[:5], "optional": SOURCES[5:],
                         "generator": "tools/source_inventory.py", "commit": head}:
            problems.append(f"source_inventory is {inventory!r}")
        build = data.get("workbook_build", {})
        if (scope.get("workbook_built_from_source"), scope.get("workbook_build_is_manual"),
                build.get("matches"), build.get("reason")) != (
                False, True, False, "differs from the rebuild of the tagged source"):
            problems.append(f"an unbuilt workbook is not reported as such: {build!r}")
        if "TODO" in manifest_path.read_text(encoding="utf-8"):
            problems.append("the manifest contains TODO")
    return problems


def _success_cases(m: Matrix, tmp: Path) -> None:
    """Valid invocations, the manifest contents, CRLF sources and pre-releases."""
    good = make_repo(tmp / "m")
    out_name = "release-manifest.json"
    proc = run(good, *valid_args(), "--out", out_name)
    problems = []
    if proc.returncode != 0:
        problems.append(f"exit {proc.returncode}: {proc.stderr.strip()[:300]}")
    if PROVENANCE_MARKER not in proc.stdout:
        problems.append("no provenance block was printed")
    for text in ("**Package contents**", f"`{WORKBOOK}`", "`LICENSE`", "`NOTICE`"):
        if text not in proc.stdout:
            problems.append(f"success output lacks {text!r}")
    for marker in ("TODO", "not found", "not checked", "*not present*"):
        if marker in proc.stdout:
            problems.append(f"success output contains {marker!r}")
    m.case("valid invocation succeeds and emits a complete block", not problems, "; ".join(problems))

    problems = _manifest_problems(good / out_name)
    m.case("successful manifest is complete and identity-consistent", not problems, "; ".join(problems))

    # The content check hashes through git's attribute filters, so a CRLF
    # checkout of eol=crlf sources, as this repository ships, is clean.
    crlf = make_repo(tmp / "u", tag="")
    (crlf / ".gitattributes").write_text("*.bas text eol=crlf\n*.cls text eol=crlf\n",
                                         encoding="utf-8")
    _git(crlf, "add", "-A")
    _git(crlf, "commit", "-q", "-m", "declare CRLF sources")
    _git(crlf, "tag", "-a", "v1.4.0", "-m", "fixture")
    for rel in SOURCES:
        (crlf / rel).unlink()
    _git(crlf, "checkout", "--", ".")
    crlf_on_disk = all(b"\r\n" in (crlf / rel).read_bytes() for rel in SOURCES)
    proc = run(crlf, *valid_args(), "--out", "release-manifest.json")
    m.case(
        "CRLF checkout of eol=crlf sources succeeds",
        crlf_on_disk and proc.returncode == 0 and PROVENANCE_MARKER in proc.stdout,
        f"crlf_on_disk={crlf_on_disk}; exit={proc.returncode}; stderr={proc.stderr[:200]!r}",
    )

    proc = run(good, *valid_args())
    m.case(
        "valid invocation without --out succeeds",
        proc.returncode == 0 and PROVENANCE_MARKER in proc.stdout,
        f"exit {proc.returncode}",
    )

    # A workbook that tools/build_workbook.py builds from the tag is proven to
    # come from it (#87); any other workbook is not.
    built = make_repo(tmp / "built-from-tag")
    target = tmp / "built-from-tag-output" / WORKBOOK
    build = subprocess.run([sys.executable, str(built / "tools" / "build_workbook.py"),
                            str(target), "--root", str(built)], capture_output=True, text=True)
    problems = [] if build.returncode == 0 else [f"build failed: {build.stdout}{build.stderr}"]
    if not problems:
        write_package(built, members=[(WORKBOOK, target.read_bytes()), ("LICENSE", LICENSE_TEXT),
                                      ("NOTICE", NOTICE_TEXT)])
        proc = run(built, *valid_args(), "--out", out_name)
        if proc.returncode != 0:
            problems.append(f"exit {proc.returncode}: {proc.stderr.strip()[:300]}")
        else:
            data = json.loads((built / out_name).read_text(encoding="utf-8"))
            digest = hashlib.sha256(target.read_bytes()).hexdigest()
            if (data["scope"]["workbook_built_from_source"], data["scope"]["workbook_build_is_manual"],
                    data["workbook_build"]["rebuild_sha256"]) != (True, False, digest):
                problems.append(f"the built workbook is not proven: {data['workbook_build']!r}")
            for text in ("| The workbook was built from the tagged source |", digest):
                if text not in proc.stdout:
                    problems.append(f"output lacks {text!r}")
            if "does not prove" in proc.stdout:
                problems.append("output still denies the build")
    m.case("a workbook rebuilt identically from the tag is proven built from it",
           not problems, "; ".join(problems))

    prerelease = make_repo(
        tmp / "n", tag="v1.4.1-rc.1", version="1.4.1-rc.1", annotated=True,
    )
    proc = run(
        prerelease,
        *valid_args(version="1.4.1-rc.1", tag="v1.4.1-rc.1",
                    asset=package_name("1.4.1-rc.1")),
        "--out", "release-manifest.json",
    )
    m.case(
        "valid SemVer pre-release succeeds",
        proc.returncode == 0 and PROVENANCE_MARKER in proc.stdout
        and (prerelease / "release-manifest.json").exists(),
        f"exit={proc.returncode}; stderr={proc.stderr[:200]!r}",
    )


SECTIONS = (
    _argument_cases, _identity_cases, _tracked_content_cases, _package_cases,
    _output_cases, _documentation_cases, _success_cases,
)


def run_matrix(verbose: bool = True) -> Matrix:
    """Run every fixture section in fresh throwaway repositories."""
    m = Matrix(verbose)
    with tempfile.TemporaryDirectory() as td:
        tmp = Path(td)
        for section in SECTIONS:
            section(m, tmp)
    return m


class ReleaseProvenanceMatrix(unittest.TestCase):
    """Runs the strict matrix under unittest discovery."""

    def test_strict_matrix(self) -> None:
        m = run_matrix(verbose=False)
        self.assertGreater(m.run_count, 0)
        self.assertEqual(m.failures, [])


def main() -> int:
    for stream in (sys.stdout, sys.stderr):
        if hasattr(stream, "reconfigure"):
            stream.reconfigure(encoding="utf-8")

    ap = argparse.ArgumentParser(description=__doc__)
    ap.add_argument("-v", "--verbose", action="store_true")
    ap.add_argument("--json", metavar="PATH")
    args = ap.parse_args()

    m = run_matrix()

    print("-" * 60)
    if args.json:
        Path(args.json).write_text(
            json.dumps({
                "tool": "test_release_provenance",
                "cases_run": m.run_count,
                "failures": m.failures,
                "passed": not m.failures,
            }, indent=2) + "\n",
            encoding="utf-8",
        )

    if m.failures:
        print(f"{len(m.failures)} of {m.run_count} fixtures failed:")
        for failure in m.failures:
            print(f"  - {failure}")
        return 1

    print(f"all {m.run_count} fixtures passed")
    return 0


if __name__ == "__main__":
    sys.exit(main())

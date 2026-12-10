"""Machine-readable inventory of the VBA component's source (#42).

The README and the release notes used to count the public API, the named
error values and the files to import by hand, and those counts drifted. This
tool reads the tracked exports and emits one deterministic JSON document,
bound to the commit it describes, that holds:

- ``components``: every tracked VBA component, its ``VB_Name``, its kind
  (class or standard module), its role and its visibility attributes
  (``Option Private Module`` for a standard module, ``VB_Exposed`` for a
  class). The role is policy, not something the source can say: it comes
  from tools/source-roles.json. ``core`` is a compile-time requirement of the
  component, ``optional`` is test, demo or presentation tooling.
- ``sources``: the core components in import order, which is their order in
  tools/source-roles.json, and the optional ones.
- ``class_api``: the Public members of each class under src/, by kind (Sub,
  Function, Property with its accessors), and its Friend members apart. The
  class's Public members are the supported facade.
- ``module_procedures``: the Public procedures of each standard module under
  src/, each with the exposure tools/source-roles.json gives it:
  ``supported`` (an entry point callers may use), ``internal`` (project-
  visible plumbing for the class) or ``test`` (test infrastructure). VBA's
  ``Public`` keyword alone does not make a procedure supported API.
- ``enums``: the Public enums under src/ with their numeric values. An enum
  whose every value is ``vbObjectError + N`` is an error enum; ``errors``
  counts their values.
- ``tests``: the regression cases the test module invokes.
- ``static_checks``: the static gate's checks, from tools/gate_checks.py.
- ``version``: the VERSION file and every version stamp in the sources.

The inventory refuses to build, and ``--check`` fails, when:

- a tracked component has no role, or the manifest names a file that is not
  a tracked component, or no component or one outside src/ is core;
- a Public procedure of a standard module under src/ has no exposure, or an
  exposure names a procedure the module does not define;
- two error values share a number, two enum members share a name, or one
  enum holds a value twice;
- an enum value is an expression this tool cannot evaluate, or a component
  parses differently in two conditional-compilation profiles.

Source-only: none of this compiles or runs VBA, and Excel is not needed.

Usage:
    python3 tools/source_inventory.py                # JSON to stdout
    python3 tools/source_inventory.py --output FILE  # JSON to FILE
    python3 tools/source_inventory.py --check        # problems only

Writing the JSON needs every input to match the commit: the components, the
manifest, VERSION, README.md, this generator and the tools/ modules it
imports. The document then describes exactly the commit it names.
``--check`` reads the working tree and needs no commit.
"""
from __future__ import annotations

import argparse
import json
import re
import subprocess
import sys
from dataclasses import dataclass, field
from pathlib import Path, PurePosixPath
from typing import Any

from gate_checks import NAMES
from vba_compile_safety import IDENT, PROFILES
from vba_inventory import (
    INVOKED_CASE,
    ROLES_FILE,
    ROOTS,
    TEST_MODULE,
    module_name,
    tracked_vba,
    under,
)
from vba_source_rules import BLOCK, BLOCK_END, statements

ROOT = Path(__file__).resolve().parent.parent
# The generator and every tools/ module it imports, directly or not: a change to
# any of them changes the JSON, so the commit binding covers them too.
TOOL_INPUTS = ("tools/source_inventory.py", "tools/gate_checks.py",
               "tools/vba_compile_safety.py", "tools/vba_inventory.py",
               "tools/vba_source_rules.py")
SCHEMA_VERSION = 1
ROLES = ("core", "optional")
EXPOSURES = ("supported", "internal", "test")
VB_OBJECT_ERROR = -2147221504          # &H80040000

PROC = re.compile(rf"^(?:(Public|Private|Friend|Global)\s+)?(?:Static\s+)?"
                  rf"(Sub|Function|Property\s+(Get|Let|Set))\s+({IDENT})", re.I)
PROC_END = re.compile(r"^End\s+(?:Sub|Function|Property)\b", re.I)
OPTION_PRIVATE = re.compile(r"^Option\s+Private\s+Module\b", re.I)
EXPOSED = re.compile(r'^Attribute\s+VB_Exposed\s*=\s*(True|False)\s*$', re.I | re.M)
ENUM_MEMBER = re.compile(rf"^({IDENT})(?:\s*=\s*(.+))?$")
ERROR_VALUE = re.compile(r"vbObjectError\s*([+-])\s*(\d+)", re.I)
DECIMAL = re.compile(r"-?\d+")
CLASS_STAMP = re.compile(r"VERSION:\s*(\d+\.\d+\.\d+)")
MODULE_STAMP = re.compile(r"^' VERSION\n'\s+(\d+\.\d+\.\d+)", re.M)
README_STAMP = re.compile(r"Version-(\d+\.\d+\.\d+)")


# --------------------------------------------------------------------------- #
# Reading one component
# --------------------------------------------------------------------------- #

@dataclass(frozen=True)
class Procedure:
    visibility: str                     # Public, Private or Friend
    kind: str                           # Sub, Function or Property
    accessor: str | None                # Get, Let or Set for a Property
    name: str
    line: int = field(compare=False)    # Diagnostics only: profiles compare by surface


@dataclass(frozen=True)
class Member:
    name: str
    expression: str | None
    line: int = field(compare=False)


@dataclass(frozen=True)
class Enum:
    public: bool
    name: str
    members: tuple[Member, ...]
    line: int = field(compare=False)


@dataclass(frozen=True)
class Parsed:
    option_private: bool
    procedures: tuple[Procedure, ...]
    enums: tuple[Enum, ...]


@dataclass
class _Open:
    public: bool
    name: str
    line: int
    members: list[Member] = field(default_factory=list)


def parse(text: str, vba7: bool, win64: bool) -> Parsed:
    """The module-level facts of one export in one compilation profile."""
    option_private = False
    procedures: list[Procedure] = []
    enums: list[Enum] = []
    in_procedure = False
    block: _Open | None = None
    in_type = False
    for number, statement in statements(text, vba7, win64):
        if in_procedure:
            in_procedure = not PROC_END.match(statement)
            continue
        if block is not None:
            if BLOCK_END.match(statement):
                enums.append(Enum(block.public, block.name, tuple(block.members), block.line))
                block = None
            else:
                member = ENUM_MEMBER.match(statement)
                if not member:
                    raise ValueError(f"line {number}: unreadable enum member {statement!r}")
                block.members.append(Member(member.group(1), member.group(2), number))
            continue
        if in_type:
            in_type = not BLOCK_END.match(statement)
            continue
        procedure = PROC.match(statement)
        if procedure:
            kind = procedure.group(2).split()[0].capitalize()
            accessor = procedure.group(3).capitalize() if procedure.group(3) else None
            procedures.append(Procedure((procedure.group(1) or "Public").capitalize(),
                                        kind, accessor, procedure.group(4), number))
            in_procedure = True
            continue
        found = BLOCK.match(statement)
        if found:
            if found.group(2).lower() == "enum":
                block = _Open((found.group(1) or "Public").lower() == "public",
                              found.group(3), number)
            else:
                in_type = True
            continue
        if OPTION_PRIVATE.match(statement):
            option_private = True
    if in_procedure or block is not None or in_type:
        raise ValueError("unterminated procedure, Enum or Type block")
    return Parsed(option_private, tuple(procedures), tuple(enums))


def parse_all_profiles(path: str, text: str) -> tuple[Parsed | None, list[str]]:
    """Parse in every profile; the facts must not depend on the profile."""
    results: list[Parsed] = []
    for profile, vba7, win64 in PROFILES:
        try:
            results.append(parse(text, vba7, win64))
        except ValueError as exc:
            return None, [f"{path}: [{profile}] unsupported source: {exc}"]
    if any(result != results[0] for result in results[1:]):
        return None, [f"{path}: public surface differs between compilation profiles"]
    return results[0], []


def enum_values(enum: Enum) -> tuple[list[dict[str, Any]], list[str]]:
    """Each member's numeric value; VBA numbers an implicit member previous + 1."""
    values: list[dict[str, Any]] = []
    problems: list[str] = []
    previous: tuple[int, int | None] | None = None        # (value, error offset)
    for member in enum.members:
        name, expression, line = member.name, member.expression, member.line
        if expression is None:
            if previous is None:
                value, offset = 0, None
            else:
                value = previous[0] + 1
                offset = previous[1] + 1 if previous[1] is not None else None
        elif ERROR_VALUE.fullmatch(expression.strip()):
            match = ERROR_VALUE.fullmatch(expression.strip())
            assert match is not None
            offset = int(match.group(2)) * (1 if match.group(1) == "+" else -1)
            value = VB_OBJECT_ERROR + offset
        elif DECIMAL.fullmatch(expression.strip()):
            value, offset = int(expression.strip()), None
        else:
            problems.append(f"line {line}: {enum.name}.{name} = {expression.strip()} "
                            "is not a value this tool evaluates")
            continue
        previous = (value, offset)
        entry: dict[str, Any] = {"name": name, "value": value}
        if offset is not None:
            entry["error_offset"] = offset
        values.append(entry)
    return values, problems


def version_stamp(text: str) -> str | None:
    """The component's own version stamp, in the class or module header form."""
    match = CLASS_STAMP.search(text) or MODULE_STAMP.search(text)
    return match.group(1) if match else None


def exposed(text: str) -> bool | None:
    match = EXPOSED.search(text)
    return match.group(1).lower() == "true" if match else None


def read_source(root: Path, path: str) -> str:
    return (root / path).read_text(encoding="latin-1").replace("\r\n", "\n")


# --------------------------------------------------------------------------- #
# The manifest
# --------------------------------------------------------------------------- #

def manifest_problems(manifest: Any) -> list[str]:
    """Shape problems in tools/source-roles.json."""
    if not isinstance(manifest, dict) or manifest.get("schema_version") != SCHEMA_VERSION \
            or set(manifest) != {"schema_version", "components", "module_procedures"}:
        return [f"{ROLES_FILE}: expected schema_version {SCHEMA_VERSION}, components "
                "and module_procedures"]
    problems: list[str] = []
    components, procedures = manifest["components"], manifest["module_procedures"]
    if not isinstance(components, dict) or not all(
            isinstance(key, str) and value in ROLES for key, value in components.items()):
        problems.append(f"{ROLES_FILE}: each component's role must be one of {', '.join(ROLES)}")
    if not isinstance(procedures, dict) or not all(
            isinstance(names, dict) and all(isinstance(name, str) and value in EXPOSURES
                                            for name, value in names.items())
            for names in procedures.values()):
        problems.append(f"{ROLES_FILE}: each procedure's exposure must be one of "
                        f"{', '.join(EXPOSURES)}")
    return problems


def role_problems(tracked: list[str], roles: dict[str, str]) -> list[str]:
    """Every tracked component has a role, and every core one lies under src/."""
    problems: list[str] = []
    components = set(under(tracked, *ROOTS))
    for path in sorted(components - set(roles)):
        problems.append(f"{path}: tracked component has no role in {ROLES_FILE}")
    for path in sorted(set(roles) - components):
        problems.append(f"{ROLES_FILE}: {path} is not a tracked VBA component")
    for path, role in sorted(roles.items()):
        if role == "core" and PurePosixPath(path).parts[0] != "src":
            problems.append(f"{ROLES_FILE}: core component {path} must lie under src/")
    if roles and "core" not in roles.values():
        problems.append(f"{ROLES_FILE}: no component is core")
    return problems


# --------------------------------------------------------------------------- #
# The inventory
# --------------------------------------------------------------------------- #

def _members(procedures: list[Procedure]) -> list[dict[str, Any]]:
    """Procedures grouped by name, in source order; a Property lists its accessors."""
    grouped: dict[str, dict[str, Any]] = {}
    for procedure in procedures:
        entry = grouped.setdefault(procedure.name.lower(),
                                   {"name": procedure.name, "kind": procedure.kind})
        if procedure.accessor:
            entry.setdefault("accessors", []).append(procedure.accessor)
    return list(grouped.values())


def _class_api(path: str, parsed: Parsed) -> dict[str, Any]:
    public = [p for p in parsed.procedures if p.visibility == "Public"]
    friend = [p for p in parsed.procedures if p.visibility == "Friend"]
    members = _members(public)
    return {
        "component": path,
        "members": members,
        "friend": _members(friend),
        "counts": {
            "public_declarations": len(public),
            "members": len(members),
            "subs_and_functions": sum(m["kind"] != "Property" for m in members),
            "properties": sum(m["kind"] == "Property" for m in members),
            "friend_declarations": len(friend),
        },
    }


def _module_procedures(path: str, parsed: Parsed,
                       exposure: dict[str, str]) -> tuple[list[dict[str, Any]], list[str]]:
    problems: list[str] = []
    public = [p for p in parsed.procedures if p.visibility in ("Public", "Global")]
    entries = _members(public)
    known = {entry["name"] for entry in entries}
    for entry in entries:
        given = exposure.get(entry["name"])
        if given is None:
            problems.append(f"{path}: Public procedure {entry['name']} has no exposure in "
                            f"{ROLES_FILE} (supported, internal or test)")
        entry["exposure"] = given
    for name in sorted(set(exposure) - known):
        problems.append(f"{ROLES_FILE}: {path} defines no Public procedure {name}")
    return entries, problems


def _enum_entries(path: str, parsed: Parsed) -> tuple[list[dict[str, Any]], list[str]]:
    entries: list[dict[str, Any]] = []
    problems: list[str] = []
    for enum in parsed.enums:
        if not enum.public:
            continue
        values, found = enum_values(enum)
        problems.extend(f"{path}:{problem}" for problem in found)
        offsets = ["error_offset" in value for value in values]
        if any(offsets) and not all(offsets):
            problems.append(f"{path}:{enum.line}: {enum.name} mixes error and plain values")
        entries.append({"component": path, "name": enum.name, "error": bool(values) and all(offsets),
                        "values": values})
    return entries, problems


def duplicate_problems(enums: list[dict[str, Any]]) -> list[str]:
    """Shared error numbers, shared member names and repeated values in one enum."""
    problems: list[str] = []
    numbers: dict[int, list[str]] = {}
    names: dict[str, list[str]] = {}
    for enum in enums:
        seen: dict[int, str] = {}
        for value in enum["values"]:
            qualified = f"{enum['name']}.{value['name']}"
            names.setdefault(value["name"].lower(), []).append(qualified)
            if value["value"] in seen:
                problems.append(f"{enum['component']}: {qualified} repeats the value of "
                                f"{enum['name']}.{seen[value['value']]} ({value['value']})")
            seen.setdefault(value["value"], value["name"])
            if enum["error"]:
                numbers.setdefault(value["value"], []).append(qualified)
    for number, owners in sorted(numbers.items()):
        if len(owners) > 1:
            problems.append(f"duplicate error number {number} (vbObjectError + "
                            f"{number - VB_OBJECT_ERROR}): {', '.join(owners)}")
    for owners in names.values():
        if len(owners) > 1:
            problems.append(f"duplicate enum member name: {', '.join(owners)}")
    return problems


def build(root: Path, tracked: list[str], manifest: Any) -> tuple[dict[str, Any], list[str]]:
    """The inventory of the given tree (without its commit), and its problems."""
    problems = manifest_problems(manifest)
    if problems:
        return {}, problems
    roles: dict[str, str] = manifest["components"]
    exposures: dict[str, dict[str, str]] = manifest["module_procedures"]
    problems.extend(role_problems(tracked, roles))
    components: list[dict[str, Any]] = []
    class_api: list[dict[str, Any]] = []
    procedures: list[dict[str, Any]] = []
    enums: list[dict[str, Any]] = []
    stamps: dict[str, str] = {}
    standard_in_src: set[str] = set()
    for path in under(tracked, *ROOTS):
        text = read_source(root, path)
        parsed, found = parse_all_profiles(path, text)
        problems.extend(found)
        is_class = PurePosixPath(path).suffix.lower() == ".cls"
        entry: dict[str, Any] = {"path": path, "name": module_name(text),
                                 "kind": "class" if is_class else "standard",
                                 "role": roles.get(path)}
        if is_class:
            entry["exposed"] = exposed(text)
        else:
            entry["option_private_module"] = parsed.option_private if parsed else None
        components.append(entry)
        stamp = version_stamp(text)
        if stamp:
            stamps[path] = stamp
        if parsed is None or PurePosixPath(path).parts[0] != "src":
            continue
        if is_class:
            class_api.append(_class_api(path, parsed))
        else:
            standard_in_src.add(path)
            found_procedures, found = _module_procedures(path, parsed, exposures.get(path, {}))
            problems.extend(found)
            procedures.extend({"component": path, **p} for p in found_procedures)
        found_enums, found = _enum_entries(path, parsed)
        problems.extend(found)
        enums.extend(found_enums)
    for path in sorted(set(exposures) - standard_in_src):
        problems.append(f"{ROLES_FILE}: module_procedures names {path}, which is not a tracked "
                        "standard module under src/")
    problems.extend(duplicate_problems(enums))
    error_enums = [enum for enum in enums if enum["error"]]

    test_path = root / TEST_MODULE
    cases = list(dict.fromkeys(INVOKED_CASE.findall(read_source(root, TEST_MODULE)))) \
        if TEST_MODULE in tracked and test_path.is_file() else []
    if not cases:
        problems.append(f"{TEST_MODULE}: no invoked regression case found")
    version_file = root / "VERSION"
    readme = root / "README.md"
    if readme.is_file():
        badge = README_STAMP.search(readme.read_text(encoding="utf-8"))
        if badge:
            stamps["README.md"] = badge.group(1)
    inventory: dict[str, Any] = {
        "schema_version": SCHEMA_VERSION,
        "generator": "tools/source_inventory.py",
        "version": {
            "VERSION": version_file.read_text(encoding="utf-8").strip()
            if version_file.is_file() else None,
            "stamps": stamps,
        },
        "components": components,
        "sources": {"core": [path for path, role in roles.items() if role == "core"],
                    "optional": [path for path, role in roles.items() if role == "optional"]},
        "class_api": class_api,
        "module_procedures": procedures,
        "enums": enums,
        "errors": {
            "count": sum(len(enum["values"]) for enum in error_enums),
            "enums": {enum["name"]: len(enum["values"]) for enum in error_enums},
        },
        "tests": {"component": TEST_MODULE, "count": len(cases), "cases": cases},
        "static_checks": {"count": len(NAMES), "names": list(NAMES)},
    }
    return inventory, problems


# --------------------------------------------------------------------------- #
# The installation documents
# --------------------------------------------------------------------------- #

INSTALL_GUIDE = "INSTALLATION.md"
PACKAGE_HEADING = re.compile(r"^## .*Production source package\s*$", re.M)
CORE_ROW = re.compile(r"^\| *(\d+) *\| *`([^`]+)` *\| *`([^`]+)` *\|", re.M)
OPTIONAL_ROW = re.compile(r"^\| *`([^`]+\.(?:bas|cls|frm))` *\|", re.M)
QUICK_START = re.compile(r"Import these files in this order:\n\n```text\n(.*?)```", re.S)


def documentation_problems(inventory: dict[str, Any], guide: str, readme: str) -> list[str]:
    """The installation guide and the README's quick start name the core sources.

    The guide's production-package table must list the core components in
    import order, each with its VB_Name, and its optional table exactly the
    optional components. The quick start's import list must be the core
    components in import order.
    """
    core = inventory["sources"]["core"]
    optional = inventory["sources"]["optional"]
    names = {entry["path"]: entry["name"] for entry in inventory["components"]}
    problems: list[str] = []
    heading = PACKAGE_HEADING.search(guide)
    if heading is None:
        return [f"{INSTALL_GUIDE}: no Production source package section"]
    end = guide.find("\n## ", heading.end())
    section = guide[heading.end():end if end >= 0 else len(guide)]
    rows = [(int(order), path, name) for order, path, name in CORE_ROW.findall(section)]
    expected = [(order, path, names.get(path)) for order, path in enumerate(core, 1)]
    if rows != expected:
        problems.append(f"{INSTALL_GUIDE}: the production package table must list "
                        f"{', '.join(f'{o}. {p} ({n})' for o, p, n in expected)}; "
                        f"found {', '.join(f'{o}. {p} ({n})' for o, p, n in rows) or 'none'}")
    listed = sorted(OPTIONAL_ROW.findall(section))
    if listed != sorted(optional):
        problems.append(f"{INSTALL_GUIDE}: the optional table must list exactly "
                        f"{', '.join(sorted(optional))}; found {', '.join(listed) or 'none'}")
    quick = QUICK_START.search(readme)
    imports = quick.group(1).split() if quick else None
    if imports != core:
        problems.append(f"README.md: the quick start must import {', '.join(core)} in that "
                        f"order; found {', '.join(imports) if imports else 'no import list'}")
    return problems


def repository_problems(root: Path = ROOT) -> list[str]:
    """Every inventory problem of the working tree, and the documents' agreement."""
    try:
        inventory, problems = build(root, tracked_vba(root), load_manifest(root))
    except (RuntimeError, OSError) as exc:
        return [f"source inventory: {exc}"]
    if problems:
        return problems
    try:
        guide = (root / INSTALL_GUIDE).read_text(encoding="utf-8")
        readme = (root / "README.md").read_text(encoding="utf-8")
    except OSError as exc:
        return [f"source inventory: {exc}"]
    return documentation_problems(inventory, guide, readme)


def render(inventory: dict[str, Any], commit: str) -> str:
    """The JSON document: keys sorted, two-space indent, LF, trailing newline."""
    return json.dumps({"commit": commit, **inventory}, indent=2, sort_keys=True) + "\n"


# --------------------------------------------------------------------------- #
# Command line
# --------------------------------------------------------------------------- #

def _git(root: Path, *args: str) -> str:
    try:
        return subprocess.run(["git", *args], cwd=root, capture_output=True, check=True,
                              text=True, encoding="utf-8").stdout
    except (OSError, subprocess.CalledProcessError) as exc:
        raise RuntimeError(f"git {' '.join(args)} failed: {exc}") from exc


def inputs(tracked: list[str]) -> list[str]:
    """Every file that shapes the JSON, so the commit binding can be checked."""
    return sorted(set(under(tracked, *ROOTS)) | {"VERSION", "README.md", ROLES_FILE}
                  | set(TOOL_INPUTS))


def load_manifest(root: Path) -> Any:
    try:
        return json.loads((root / ROLES_FILE).read_text(encoding="utf-8"))
    except (OSError, ValueError) as exc:
        return {"unreadable": str(exc)}


def main(argv: list[str] | None = None, root: Path = ROOT) -> int:
    parser = argparse.ArgumentParser(description=__doc__.split("\n\n")[0] if __doc__ else None)
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--check", action="store_true",
                      help="report problems only, reading the working tree")
    mode.add_argument("--output", type=Path, help="write the JSON inventory to this file")
    args = parser.parse_args(argv)
    try:
        tracked = tracked_vba(root)
        inventory, problems = build(root, tracked, load_manifest(root))
    except (RuntimeError, OSError) as exc:
        print(f"source inventory: {exc}", file=sys.stderr)
        return 2
    for problem in problems:
        print(f"source inventory: {problem}", file=sys.stderr)
    if problems:
        return 1
    if args.check:
        print(f"source inventory: ok ({len(inventory['components'])} components, "
              f"{inventory['errors']['count']} error values)")
        return 0
    try:
        changed = _git(root, "status", "--porcelain", "--untracked-files=all", "--",
                       *inputs(tracked))
        commit = _git(root, "rev-parse", "HEAD").strip()
    except RuntimeError as exc:
        print(f"source inventory: {exc}", file=sys.stderr)
        return 2
    if changed.strip():
        print("source inventory: inputs differ from HEAD, so the JSON would not describe "
              f"commit {commit}; commit or stash them first:\n{changed.rstrip()}",
              file=sys.stderr)
        return 2
    document = render(inventory, commit)
    if args.output:
        args.output.write_text(document, encoding="utf-8", newline="\n")
    else:
        sys.stdout.write(document)
    return 0


if __name__ == "__main__":
    sys.exit(main())

"""Fixtures for the machine-readable source inventory (#42)."""
from __future__ import annotations

import ast
import contextlib
import copy
import io
import json
import subprocess
import tempfile
import unittest
from pathlib import Path
from typing import Any

from source_inventory import (
    TOOL_INPUTS,
    VB_OBJECT_ERROR,
    build,
    documentation_problems,
    inputs,
    load_manifest,
    main,
    render,
    repository_problems,
)
from vba_inventory import ROLES_FILE, source_roles, tracked_vba

ROOT = Path(__file__).resolve().parent.parent
CLASS = "src/classes/cPerformanceManager.cls"
MODULE = "src/modules/M_cPM_TIMEWASTERS.bas"
TEST = "test/M_cPM_Test.bas"
DEMOS = ("demo/M_cPM_DEMO.bas", "demo/M_cPM_USAGE_EXAMPLES.bas", "demo/M_DEMO_BUILDER.bas")

CLASS_TEXT = """VERSION 1.0 CLASS
BEGIN
  MultiUse = -1  'True
END
Attribute VB_Name = "cPerformanceManager"
Attribute VB_Exposed = False
Option Explicit
' VERSION: 1.4.1
Public Enum cPM_Mode
    cPM_ModeA = 0
    cPM_ModeB
End Enum
Public Enum cPM_Error
    ERR_A = vbObjectError + 1000
    ERR_B
End Enum
Private Enum Hidden_Enum
    HiddenA = 1
End Enum
Private Type Pair
    Left As Long
End Type
Public Sub Go()
End Sub
Public Property Get Level() As Long
End Property
Public Property Let Level(ByVal Value As Long)
End Property
Friend Sub Hook()
End Sub
Private Sub Helper()
End Sub
"""

MODULE_TEXT = """Attribute VB_Name = "M_cPM_TimeWasters"
    Option Explicit
    Option Private Module
' VERSION
'   1.4.1
Public Enum cPM_TWError
    ERR_TW_A = vbObjectError + 2200
End Enum
Public Sub cPM_Report_WriteToRange()
End Sub
Public Function PM_TW_Helper() As Long
End Function
Private Sub Hidden()
End Sub
"""

TEST_TEXT = """Attribute VB_Name = "M_cPM_Test"
Option Explicit
Public Sub RunAll()
    Test_One
    Test_Two
    Test_One
End Sub
"""

MANIFEST: dict[str, Any] = {
    "schema_version": 1,
    "components": {CLASS: "core", MODULE: "core", TEST: "optional",
                   **{demo: "optional" for demo in DEMOS}},
    "module_procedures": {MODULE: {"cPM_Report_WriteToRange": "supported",
                                   "PM_TW_Helper": "internal"}},
}


def git(cwd: Path, *args: str) -> str:
    return subprocess.run(["git", *args], cwd=cwd, check=True, capture_output=True,
                          text=True).stdout


class Fixture:
    """A throwaway tree holding the six components at their real paths."""

    def __init__(self, root: Path) -> None:
        self.root = root
        self.write(CLASS, CLASS_TEXT)
        self.write(MODULE, MODULE_TEXT)
        self.write(TEST, TEST_TEXT)
        for demo in DEMOS:
            name = Path(demo).stem
            self.write(demo, f'Attribute VB_Name = "{name}"\nOption Explicit\n')
        (root / "VERSION").write_text("1.4.1\n", encoding="utf-8")
        (root / "README.md").write_text("![Version-1.4.1]\n", encoding="utf-8")
        self.tracked = sorted([CLASS, MODULE, TEST, *DEMOS])
        self.manifest = copy.deepcopy(MANIFEST)

    def write(self, path: str, text: str) -> None:
        target = self.root / path
        target.parent.mkdir(parents=True, exist_ok=True)
        target.write_bytes(text.replace("\n", "\r\n").encode("ascii"))

    def build(self) -> tuple[dict[str, Any], list[str]]:
        return build(self.root, self.tracked, self.manifest)


class FixtureCase(unittest.TestCase):
    def setUp(self) -> None:
        self._dir = tempfile.TemporaryDirectory()
        self.fx = Fixture(Path(self._dir.name))

    def tearDown(self) -> None:
        self._dir.cleanup()

    def problems(self) -> list[str]:
        return self.fx.build()[1]


class RepositoryTests(unittest.TestCase):
    def test_repository_inventory_has_no_problems(self) -> None:
        inventory, problems = build(ROOT, tracked_vba(ROOT), load_manifest(ROOT))
        self.assertEqual(problems, [])
        core, optional, found = source_roles(ROOT)
        self.assertEqual(found, [])
        self.assertEqual(inventory["sources"], {"core": core, "optional": optional})
        self.assertEqual(len(inventory["components"]), len(core + optional))

    def test_repository_documents_name_the_core_sources(self) -> None:
        self.assertEqual(repository_problems(ROOT), [])
        core, _, _ = source_roles(ROOT)
        self.assertEqual(core, ["src/modules/M_cPM_TIMEWASTERS.bas",
                                "src/modules/M_cPM_NATIVE_TIMING.bas",
                                "src/modules/M_cPM_STATISTICS.bas",
                                "src/modules/M_cPM_MEASUREMENT.bas",
                                "src/classes/cPerformanceManager.cls"])

    def test_repository_counts_match_the_documented_surface(self) -> None:
        inventory, _ = build(ROOT, tracked_vba(ROOT), load_manifest(ROOT))
        counts = inventory["class_api"][0]["counts"]
        self.assertEqual((counts["members"], counts["subs_and_functions"], counts["properties"]),
                         (44, 25, 19))
        self.assertEqual(inventory["errors"]["count"], 31)
        supported = [p["name"] for p in inventory["module_procedures"]
                     if p["exposure"] == "supported"]
        self.assertEqual(supported, ["cPM_Report_WriteToRange"])


class InventoryContentTests(FixtureCase):
    def test_fixture_inventory(self) -> None:
        inventory, problems = self.fx.build()
        self.assertEqual(problems, [])
        components = {c["path"]: c for c in inventory["components"]}
        self.assertEqual(components[CLASS]["exposed"], False)
        self.assertEqual(components[MODULE]["option_private_module"], True)
        self.assertEqual(components[TEST]["option_private_module"], False)
        self.assertEqual(components[MODULE]["role"], "core")
        api = inventory["class_api"][0]
        self.assertEqual(api["members"], [
            {"name": "Go", "kind": "Sub"},
            {"name": "Level", "kind": "Property", "accessors": ["Get", "Let"]}])
        self.assertEqual(api["friend"], [{"name": "Hook", "kind": "Sub"}])
        self.assertEqual(api["counts"]["public_declarations"], 3)
        self.assertEqual([(p["name"], p["exposure"]) for p in inventory["module_procedures"]],
                         [("cPM_Report_WriteToRange", "supported"), ("PM_TW_Helper", "internal")])

    def test_enum_values_and_error_inventory(self) -> None:
        inventory, _ = self.fx.build()
        enums = {e["name"]: e for e in inventory["enums"]}
        self.assertNotIn("Hidden_Enum", enums)
        self.assertEqual([v["value"] for v in enums["cPM_Mode"]["values"]], [0, 1])
        self.assertFalse(enums["cPM_Mode"]["error"])
        self.assertEqual(enums["cPM_Error"]["values"], [
            {"name": "ERR_A", "value": VB_OBJECT_ERROR + 1000, "error_offset": 1000},
            {"name": "ERR_B", "value": VB_OBJECT_ERROR + 1001, "error_offset": 1001}])
        self.assertEqual(inventory["errors"], {"count": 3,
                                               "enums": {"cPM_Error": 2, "cPM_TWError": 1}})

    def test_tests_checks_and_versions(self) -> None:
        inventory, _ = self.fx.build()
        self.assertEqual(inventory["tests"]["cases"], ["Test_One", "Test_Two"])
        self.assertEqual(inventory["static_checks"]["count"],
                         len(inventory["static_checks"]["names"]))
        self.assertEqual(inventory["version"], {"VERSION": "1.4.1", "stamps": {
            CLASS: "1.4.1", MODULE: "1.4.1", "README.md": "1.4.1"}})

    def test_render_is_deterministic_and_names_the_commit(self) -> None:
        inventory, _ = self.fx.build()
        first = render(inventory, "a" * 40)
        self.assertEqual(first, render(self.fx.build()[0], "a" * 40))
        self.assertEqual(json.loads(first)["commit"], "a" * 40)
        self.assertTrue(first.endswith("}\n"))
        self.assertEqual(first, json.dumps(json.loads(first), indent=2, sort_keys=True) + "\n")


class RoleTests(FixtureCase):
    def test_new_component_without_role_fails(self) -> None:
        self.fx.write("src/modules/M_cPM_New.bas", 'Attribute VB_Name = "M_cPM_New"\n')
        self.fx.tracked.append("src/modules/M_cPM_New.bas")
        self.assertIn(f"src/modules/M_cPM_New.bas: tracked component has no role in {ROLES_FILE}",
                      self.problems())

    def test_role_for_an_untracked_file_fails(self) -> None:
        self.fx.manifest["components"]["demo/M_Gone.bas"] = "optional"
        self.assertIn(f"{ROLES_FILE}: demo/M_Gone.bas is not a tracked VBA component",
                      self.problems())

    def test_core_outside_src_fails(self) -> None:
        self.fx.manifest["components"][TEST] = "core"
        problems = self.problems()
        self.assertIn(f"{ROLES_FILE}: core component {TEST} must lie under src/", problems)

    def test_no_core_component_fails(self) -> None:
        for path in (CLASS, MODULE):
            self.fx.manifest["components"][path] = "optional"
        self.assertIn(f"{ROLES_FILE}: no component is core", self.problems())

    def test_sources_keep_the_manifest_order(self) -> None:
        self.fx.manifest["components"] = dict(reversed(self.fx.manifest["components"].items()))
        inventory, problems = self.fx.build()
        self.assertEqual(problems, [])
        self.assertEqual(inventory["sources"], {"core": [MODULE, CLASS],
                                                "optional": [*reversed(DEMOS), TEST]})

    def test_malformed_manifest_fails_closed(self) -> None:
        for broken in ({}, {"schema_version": 2}, {**MANIFEST, "extra": 1},
                       {**MANIFEST, "components": {CLASS: "required"}},
                       {**MANIFEST, "module_procedures": {MODULE: {"X": "public"}}}):
            with self.subTest(broken=broken):
                inventory, problems = build(self.fx.root, self.fx.tracked, broken)
                self.assertEqual(inventory, {})
                self.assertTrue(problems and all(p.startswith(ROLES_FILE) for p in problems))


class ExposureTests(FixtureCase):
    def test_unclassified_public_procedure_fails(self) -> None:
        del self.fx.manifest["module_procedures"][MODULE]["PM_TW_Helper"]
        self.assertIn(f"{MODULE}: Public procedure PM_TW_Helper has no exposure in {ROLES_FILE} "
                      "(supported, internal or test)", self.problems())

    def test_exposure_for_a_missing_procedure_fails(self) -> None:
        self.fx.manifest["module_procedures"][MODULE]["PM_TW_Gone"] = "internal"
        self.assertIn(f"{ROLES_FILE}: {MODULE} defines no Public procedure PM_TW_Gone",
                      self.problems())

    def test_exposure_for_a_module_outside_src_fails(self) -> None:
        self.fx.manifest["module_procedures"][TEST] = {}
        self.assertIn(f"{ROLES_FILE}: module_procedures names {TEST}, which is not a tracked "
                      "standard module under src/", self.problems())

    def test_private_procedures_and_optional_modules_need_no_exposure(self) -> None:
        self.fx.write(TEST, TEST_TEXT + "Public Sub Extra()\nEnd Sub\n")
        self.assertEqual(self.problems(), [])


class DuplicateTests(FixtureCase):
    def test_duplicate_error_number_across_enums_fails(self) -> None:
        self.fx.write(MODULE, MODULE_TEXT.replace("vbObjectError + 2200", "vbObjectError + 1001"))
        self.assertIn(f"duplicate error number {VB_OBJECT_ERROR + 1001} (vbObjectError + 1001): "
                      "cPM_Error.ERR_B, cPM_TWError.ERR_TW_A", self.problems())

    def test_repeated_value_in_one_enum_fails(self) -> None:
        self.fx.write(CLASS, CLASS_TEXT.replace("    cPM_ModeB\n", "    cPM_ModeB = 0\n"))
        self.assertIn(f"{CLASS}: cPM_Mode.cPM_ModeB repeats the value of cPM_Mode.cPM_ModeA (0)",
                      self.problems())

    def test_duplicate_member_name_fails(self) -> None:
        self.fx.write(MODULE, MODULE_TEXT.replace("ERR_TW_A =", "ERR_A ="))
        self.assertIn("duplicate enum member name: cPM_Error.ERR_A, cPM_TWError.ERR_A",
                      self.problems())

    def test_unevaluated_expression_fails_closed(self) -> None:
        self.fx.write(CLASS, CLASS_TEXT.replace("cPM_ModeA = 0", "cPM_ModeA = &H10"))
        self.assertTrue(any("cPM_Mode.cPM_ModeA = &H10 is not a value this tool evaluates" in p
                            for p in self.problems()))

    def test_mixed_error_and_plain_values_fail(self) -> None:
        self.fx.write(MODULE, MODULE_TEXT.replace(
            "    ERR_TW_A = vbObjectError + 2200\n",
            "    ERR_TW_A = vbObjectError + 2200\n    ERR_TW_PLAIN = 7\n"))
        self.assertTrue(any("cPM_TWError mixes error and plain values" in p
                            for p in self.problems()))


class ProfileTests(FixtureCase):
    def test_profile_dependent_surface_fails(self) -> None:
        self.fx.write(MODULE, MODULE_TEXT + "#If VBA7 Then\nPublic Sub PM_TW_Only7()\nEnd Sub\n"
                      "#End If\n")
        self.fx.manifest["module_procedures"][MODULE]["PM_TW_Only7"] = "internal"
        self.assertIn(f"{MODULE}: public surface differs between compilation profiles",
                      self.problems())

    def test_identical_declarations_in_both_branches_pass(self) -> None:
        self.fx.write(MODULE, MODULE_TEXT + "#If VBA7 Then\nPublic Sub PM_TW_Both()\nEnd Sub\n"
                      "Public Enum cPM_Branch\n    cPM_BranchA = 1\nEnd Enum\n#Else\n"
                      "Public Sub PM_TW_Both()\nEnd Sub\nPublic Enum cPM_Branch\n"
                      "    cPM_BranchA = 1\nEnd Enum\n#End If\n")
        self.fx.manifest["module_procedures"][MODULE]["PM_TW_Both"] = "internal"
        self.assertEqual(self.problems(), [])

    def test_unterminated_block_fails(self) -> None:
        self.fx.write(CLASS, CLASS_TEXT + "Public Enum Open_Enum\n    OpenA = 1\n")
        self.assertTrue(any(p.startswith(f"{CLASS}: [pre-VBA7] unsupported source")
                            for p in self.problems()))


GUIDE = f"""# Install

## 📂 Production source package

| Order | Repository source | VBE component | Responsibility |
|---:|---|---|---|
| 1 | `{CLASS}` | `cPerformanceManager` | Facade |
| 2 | `{MODULE}` | `M_cPM_TimeWasters` | Shared state |

| Source | Purpose |
|---|---|
| `{TEST}` | Harness |
{"".join(f"| `{demo}` | Demo |{chr(10)}" for demo in DEMOS)}
## 🚀 Fresh installation

| `{TEST}` | outside the section, not counted |
"""
README = f"Import these files in this order:\n\n```text\n{CLASS}\n{MODULE}\n```\n"


class DocumentationTests(FixtureCase):
    def setUp(self) -> None:
        super().setUp()
        self.inventory, problems = self.fx.build()
        self.assertEqual(problems, [])

    def check(self, guide: str = GUIDE, readme: str = README) -> list[str]:
        return documentation_problems(self.inventory, guide, readme)

    def test_documents_that_agree_pass(self) -> None:
        self.assertEqual(self.check(), [])

    def test_core_rows_out_of_import_order_fail(self) -> None:
        swapped = GUIDE.replace(f"| 1 | `{CLASS}`", "| 1 | `X`").replace(
            f"| 2 | `{MODULE}`", f"| 2 | `{CLASS}`").replace("| 1 | `X`", f"| 1 | `{MODULE}`")
        self.assertTrue(any("production package table must list" in p
                            for p in self.check(guide=swapped)))

    def test_wrong_vb_name_fails(self) -> None:
        wrong = GUIDE.replace("`M_cPM_TimeWasters`", "`M_cPM_Other`")
        self.assertTrue(any("production package table" in p for p in self.check(guide=wrong)))

    def test_missing_core_row_fails(self) -> None:
        missing = GUIDE.replace(f"| 2 | `{MODULE}` | `M_cPM_TimeWasters` | Shared state |\n", "")
        self.assertTrue(any("production package table" in p for p in self.check(guide=missing)))

    def test_optional_table_must_list_every_optional_source(self) -> None:
        missing = GUIDE.replace(f"| `{DEMOS[0]}` | Demo |\n", "")
        self.assertTrue(any("optional table must list exactly" in p
                            for p in self.check(guide=missing)))

    def test_missing_section_fails(self) -> None:
        self.assertEqual(self.check(guide="# Install\n"),
                         ["INSTALLATION.md: no Production source package section"])

    def test_quick_start_must_import_the_core_sources_in_order(self) -> None:
        for readme in (README.replace(f"{CLASS}\n{MODULE}", f"{MODULE}\n{CLASS}"),
                       README.replace(f"{MODULE}\n", ""), "no list\n"):
            with self.subTest(readme=readme):
                self.assertTrue(any(p.startswith("README.md: the quick start must import")
                                    for p in self.check(readme=readme)))


class CommandLineTests(FixtureCase):
    def setUp(self) -> None:
        super().setUp()
        root = self.fx.root
        (root / ROLES_FILE).parent.mkdir(parents=True, exist_ok=True)
        (root / ROLES_FILE).write_text(json.dumps(MANIFEST), encoding="utf-8")
        for tool in TOOL_INPUTS:
            (root / tool).write_text("# fixture\n", encoding="utf-8")
        git(root, "init", "-q")
        git(root, "add", ".")
        git(root, "-c", "user.name=Fixture", "-c", "user.email=fixture@example.invalid",
            "commit", "-q", "-m", "fixture")

    def run_main(self, *argv: str) -> tuple[int, str, str]:
        out, err = io.StringIO(), io.StringIO()
        with contextlib.redirect_stdout(out), contextlib.redirect_stderr(err):
            code = main(list(argv), root=self.fx.root)
        return code, out.getvalue(), err.getvalue()

    def test_clean_tree_writes_the_inventory_of_head(self) -> None:
        target = self.fx.root.parent / f"{self.fx.root.name}-inventory.json"
        try:
            code, _, err = self.run_main("--output", str(target))
            self.assertEqual((code, err), (0, ""))
            document = json.loads(target.read_text(encoding="utf-8"))
        finally:
            target.unlink(missing_ok=True)
        self.assertEqual(document["commit"], git(self.fx.root, "rev-parse", "HEAD").strip())

    def test_changed_input_refuses_to_write(self) -> None:
        manifest = self.fx.root / ROLES_FILE
        manifest.write_text(manifest.read_text(encoding="utf-8") + "\n", encoding="utf-8")
        code, out, err = self.run_main()
        self.assertEqual((code, out), (2, ""))
        self.assertIn("inputs differ from HEAD", err)

    def test_changed_tool_refuses_to_write(self) -> None:
        for tool in ("tools/vba_inventory.py", "tools/source_inventory.py"):
            with self.subTest(tool=tool):
                (self.fx.root / tool).write_text("# changed\n", encoding="utf-8")
                code, out, err = self.run_main()
                self.assertEqual((code, out), (2, ""))
                self.assertIn(f" M {tool}", err)
                git(self.fx.root, "checkout", "-q", "--", tool)

    def test_untracked_input_refuses_to_write(self) -> None:
        git(self.fx.root, "rm", "-q", "--cached", ROLES_FILE)
        git(self.fx.root, "-c", "user.name=Fixture", "-c", "user.email=fixture@example.invalid",
            "commit", "-q", "-m", "untrack")
        code, _, err = self.run_main()
        self.assertEqual(code, 2)
        self.assertIn(f"?? {ROLES_FILE}", err)

    def test_check_reads_the_working_tree(self) -> None:
        self.fx.write(MODULE, MODULE_TEXT + "Public Sub PM_TW_Unclassified()\nEnd Sub\n")
        code, _, err = self.run_main("--check")
        self.assertEqual(code, 1)
        self.assertIn("PM_TW_Unclassified has no exposure", err)

    def test_inputs_cover_the_manifest_and_every_component(self) -> None:
        self.assertEqual(inputs(self.fx.tracked), sorted(
            [*self.fx.tracked, "VERSION", "README.md", ROLES_FILE, *TOOL_INPUTS]))

    def test_tool_inputs_are_the_generator_and_its_local_imports(self) -> None:
        tools = ROOT / "tools"
        found, pending = set(), ["source_inventory"]
        while pending:
            name = pending.pop()
            if name in found:
                continue
            found.add(name)
            tree = ast.parse((tools / f"{name}.py").read_text(encoding="utf-8"))
            for node in ast.walk(tree):
                modules = [node.module] if isinstance(node, ast.ImportFrom) and node.module \
                    else [a.name for a in node.names] if isinstance(node, ast.Import) else []
                pending.extend(m for m in modules if (tools / f"{m}.py").is_file())
        self.assertEqual(sorted(TOOL_INPUTS), sorted(f"tools/{name}.py" for name in found))


if __name__ == "__main__":
    unittest.main(verbosity=2)

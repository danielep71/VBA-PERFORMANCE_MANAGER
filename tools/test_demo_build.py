"""Keep tools/Build-DemoWorkbook.ps1 in step with the demo it builds (#47).

The build needs Windows and desktop Excel, so these tests check its contract
against the repository: the components it imports, the entry point and the
sheets it expects, the demo actions it smoke-tests, the metadata kinds it
removes, and its safety rules.
"""
from __future__ import annotations

import re
import unittest
from pathlib import Path

ROOT = Path(__file__).resolve().parent.parent
SCRIPT = ROOT / "tools" / "Build-DemoWorkbook.ps1"
LAUNCHER = ROOT / "tools" / "Build-DemoWorkbook.cmd"
DEMO = ROOT / "demo" / "M_cPM_DEMO.bas"
SYNC = ROOT / "tools" / "Manage-PerformanceManagerVBA.ps1"
PROVENANCE = ROOT / "tools" / "release_provenance.py"


def script() -> str:
    return SCRIPT.read_text(encoding="ascii")


def demo() -> str:
    return DEMO.read_text(encoding="latin-1")


def ps_list(text: str, name: str) -> list[str]:
    listed = re.search(rf"\${name} = @\((.*?)\)", text, re.S)
    assert listed, name
    return re.findall(r"'([^']+)'", listed.group(1))


def split_top_level(text: str, sep: str) -> list[str]:
    """Split VBA text on sep outside string literals and parentheses."""
    parts, depth, quoted, start = [], 0, False, 0
    for i, ch in enumerate(text):
        if ch == '"':
            quoted = not quoted
        elif not quoted and ch in "()":
            depth += 1 if ch == "(" else -1
        elif not quoted and depth == 0 and ch == sep:
            parts.append(text[start:i].strip())
            start = i + 1
    parts.append(text[start:].strip())
    return parts


def vba_string(expr: str) -> str:
    """Value of a VBA string expression made of literals joined with vbLf."""
    value = ""
    for part in split_top_level(expr, "&"):
        if part == "vbLf":
            value += "\n"
        else:
            literal = re.fullmatch(r'"((?:[^"]|"")*)"', part)
            assert literal, part
            value += literal.group(1).replace('""', '"')
    return value


def input_rows() -> list[tuple[list[str], dict[str, str]]]:
    """Positional and named arguments of each DEMO_Write_NamedInputRow call."""
    joined = re.sub(r" _\r?\n\s*", " ", demo())
    rows = []
    for call in re.findall(r"(?m)^\s*DEMO_Write_NamedInputRow (.+)$", joined):
        positional, named = [], {}
        for arg in split_top_level(call, ","):
            if ":=" in arg:
                key, value = arg.split(":=", 1)
                named[key.strip()] = vba_string(value.strip())
            else:
                positional.append(arg)
        rows.append((positional, named))
    return rows


class DemoBuildContractTests(unittest.TestCase):
    def test_files_are_ascii_with_crlf(self) -> None:
        for path in (SCRIPT, LAUNCHER):
            with self.subTest(path=path.name):
                data = path.read_bytes()
                data.decode("ascii")
                self.assertEqual(data.count(b"\n"), data.count(b"\r\n"))

    def test_components_are_the_six_managed_ones(self) -> None:
        self.assertEqual(sorted(ps_list(script(), "Components")), sorted(ps_list(SYNC.read_text(encoding="ascii"), "components")))
        for component in ps_list(script(), "Components"):
            self.assertTrue((ROOT / component.replace("\\", "/")).is_file(), component)

    def test_entry_point_sheets_and_log_exist_in_the_demo(self) -> None:
        source = demo()
        self.assertRegex(source, r"(?m)^Public Sub cPM_CreateDemoSheets\(\)")
        sheets = dict(re.findall(r'Private Const (cPM_SHEET_\w+)\s+As String = "([^"]+)"', source))
        self.assertEqual(sorted(ps_list(script(), "Sheets")), sorted(sheets.values()))
        self.assertIn('Private Const cPM_TABLE_LOG             As String = "Tbl_cPM_Log"', source)
        self.assertIn("$LogTable = 'Tbl_cPM_Log'", script())

    def test_every_demo_action_is_smoke_tested(self) -> None:
        grid = re.findall(r'Array\("btn_cPM_\w+", "[^"]+", "(\w+)"\)', demo())
        self.assertEqual(sorted(ps_list(script(), "SmokeActions") + ["cPM_ClearResultsLog"]), sorted(grid))
        for helper in ("cPM_Demo_SetUnattended", "cPM_Demo_FailureCount"):
            self.assertRegex(demo(), rf"(?m)^Public (Sub|Function) {helper}\(")
            self.assertIn(f"'{helper}'", script())

    def test_measured_procedures_are_reachable_by_application_run(self) -> None:
        targets = re.findall(r'Private Const cPM_MEASURED_\w+\s+As String = "(\w+)"', demo())
        self.assertEqual(len(targets), 2)
        modules = [ROOT / c.replace("\\", "/") for c in ps_list(script(), "Components") if c.endswith(".bas")]
        for target in targets:
            with self.subTest(target=target):
                hosts = [m for m in modules if re.search(rf"(?m)^Public Sub {target}\(\)", m.read_text(encoding="latin-1"))]
                self.assertEqual(len(hosts), 1, target)
                self.assertNotRegex(hosts[0].read_text(encoding="latin-1"), r"(?m)^[ \t]*Option Private Module")

    def test_actions_report_failures_instead_of_raising(self) -> None:
        for action in ps_list(script(), "SmokeActions"):
            body = re.search(rf"(?ms)^Public Sub {action}\(\)(.*?)^End Sub", demo())
            assert body, action
            self.assertIn("cPM_Demo_ReportFailure", body.group(1))
            self.assertNotIn("Err.Raise SavedErrNumber", body.group(1))

    def test_every_input_row_has_help_and_error_text(self) -> None:
        # Excel limits: titles up to 32 characters, messages up to 255 (#216).
        rows = input_rows()
        self.assertEqual(len(rows), 12)
        for positional, named in rows:
            restricted = len(positional) > 7 and positional[7] != "demoInputValidationNone"
            required = ("InputTitle", "InputMessage") + (("ErrorTitle", "ErrorMessage") if restricted else ())
            with self.subTest(row=positional[4]):
                for key in required:
                    self.assertTrue(named.get(key, "").strip(), key)
                for key, text in named.items():
                    self.assertLessEqual(len(text), 32 if key.endswith("Title") else 255, key)

    def test_build_checks_the_help_of_every_input_row(self) -> None:
        names = re.findall(r'Private Const (cPM_NAME_\w+)\s+As String = "([^"]+)"', demo())
        bound = {positional[6] for positional, _ in input_rows()}
        self.assertEqual(sorted(ps_list(script(), "InputNames")), sorted(v for k, v in names if k in bound))
        builder = (ROOT / "demo" / "M_DEMO_BUILDER.bas").read_text(encoding="latin-1")
        body = re.search(r"(?ms)^Public Sub DEMO_Write_NamedInputRow\((.*?)^End Sub", builder)
        assert body
        self.assertIn("DEMO_Set_ValidationMessages ValueCell, InputTitle, InputMessage, ErrorTitle, ErrorMessage",
                      body.group(1))
        self.assertIn("DEMO_Apply_InputOnlyValidation ValueCell", body.group(1))

    def test_metadata_kinds_match_the_provenance_check(self) -> None:
        text = script()
        for marker in ("docMetadata/", "classificationlabels", "MSIP_Label_", "category|contentStatus",
                       "absPath", "(odd|even|first)(Header|Footer)"):
            self.assertIn(marker, text, marker)
        provenance = PROVENANCE.read_text(encoding="utf-8")
        for marker in ("docmetadata/", "classificationlabels", "MSIP_Label_",
                       '("category", "contentStatus")', '"absPath"',
                       '("odd", "even", "first")', '("Header", "Footer")'):
            self.assertIn(marker, provenance, marker)

    def test_safety_rules(self) -> None:
        text = script()
        self.assertRegex(text, r"(?s)\} finally \{.*?if \(\$vbomTouched\)")
        self.assertIn("-OutDir must be outside the repository.", text)
        self.assertIn("The checkout has local changes", text)
        self.assertIn("if ($process.MainWindowTitle) {", text)
        for verb in ("checkout", "reset", "push", "commit", "stash", "clean"):
            self.assertNotRegex(text, rf"git[^\r\n]*\s{verb}\b", verb)
        self.assertIn('"%~dp0Build-DemoWorkbook.ps1" -AllowVbomAccess', LAUNCHER.read_text(encoding="ascii"))

    def test_documented(self) -> None:
        self.assertIn("`Build-DemoWorkbook.cmd`", (ROOT / "docs" / "LOCAL_EXCEL_TOOLS.md").read_text(encoding="utf-8"))
        self.assertIn("`Build-DemoWorkbook.cmd`", (ROOT / "README.md").read_text(encoding="utf-8"))


if __name__ == "__main__":
    unittest.main(verbosity=2)

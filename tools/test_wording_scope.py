"""Fixtures for the repository-reference and maintainer-wording review (#211)."""
from __future__ import annotations

import json
import subprocess
import tempfile
import unittest
from pathlib import Path
from typing import Any

from wording_scope import ALLOWLIST, SETTINGS, parse_allowlist, repository_problems, scan

ROOT = Path(__file__).resolve().parent.parent
SLUG = "octo-dev/Sample_Project"
NAMES = ["Ada Example"]


def allowlist(entries: list[dict[str, Any]], names: list[str] | None = None) -> str:
    return json.dumps({"schema_version": 1, "names": NAMES if names is None else names,
                       "entries": entries})


class ScanTests(unittest.TestCase):
    def kinds(self, text: str, tracked: set[str] | None = None,
              path: str = "doc.md") -> list[tuple[int, str, str]]:
        return [(f.line, f.kind, f.match)
                for f in scan(path, text, SLUG, NAMES, tracked or set())]

    def test_own_repository_address_is_not_a_finding(self) -> None:
        text = ("See https://github.com/octo-dev/Sample_Project/blob/main/README.md,\n"
                "the wiki at https://github.com/OCTO-DEV/sample_project.wiki.git,\n"
                "octo-dev/Sample_Project#12 and https://octo-dev.github.io/Sample_Project/.\n")
        self.assertEqual(self.kinds(text), [])

    def test_other_repository_links_and_references_are_findings(self) -> None:
        text = ("Copied from https://github.com/acme/widgets/issues/4.\n"
                "Fixed in acme/widgets#7, and in octo-dev/other-tool#2.\n")
        self.assertEqual(self.kinds(text), [
            (1, "repository", "acme/widgets"),
            (2, "repository", "acme/widgets"),
            (2, "repository", "octo-dev/other-tool"),
        ])

    def test_a_full_stop_after_a_link_is_not_part_of_the_name(self) -> None:
        text = ("See https://github.com/octo-dev/Sample_Project.\n"
                "Copied from https://github.com/acme/widgets.\n")
        self.assertEqual(self.kinds(text), [(2, "repository", "acme/widgets")])

    def test_site_pages_and_subdomains_are_not_repositories(self) -> None:
        text = ("Install https://github.com/apps/example, read "
                "https://docs.github.com/en/actions and https://github.com/settings/tokens.\n")
        self.assertEqual(self.kinds(text), [])

    def test_a_tracked_path_with_an_anchor_is_not_a_cross_reference(self) -> None:
        text = "See tools/notes#3 and docs/guide.md#2.\n"
        tracked = {"tools/notes/a.md", "docs/guide.md"}
        self.assertEqual(self.kinds(text, tracked), [])

    def test_login_and_name_are_identity_findings(self) -> None:
        text = ("Assigned to octo-dev.\n"
                "Written by Ada\n  Example; profile https://github.com/octo-dev.\n"
                "Mail octo-dev@example.org.\n")
        self.assertEqual(self.kinds(text), [
            (1, "identity", "octo-dev"),
            (2, "identity", "Ada Example"),
            (3, "identity", "octo-dev"),
            (4, "identity", "octo-dev"),
        ])

    def test_a_longer_word_is_not_the_login(self) -> None:
        self.assertEqual(self.kinds("octo-developer and xocto-dev are others.\n"), [])

    def test_owner_and_maintainer_are_role_findings_even_when_wrapped(self) -> None:
        text = ("Ask the owner.\nThis needs the\nmaintainer's review, and the project "
                "maintainers agree.\nThe user decides; the copyright owner is unchanged.\n")
        self.assertEqual(self.kinds(text), [
            (1, "role", "the owner"),
            (2, "role", "the maintainer"),
            (3, "role", "the project maintainers"),
        ])


class AllowlistTests(unittest.TestCase):
    def test_entries_need_a_known_kind_and_a_reason(self) -> None:
        names, entries, problems = parse_allowlist(allowlist([
            {"path": "a.md", "kind": "identity", "reason": "ok"},
            {"path": "b.md", "kind": "people", "reason": "x"},
            {"path": "c.md", "kind": "role"},
            {"path": "d.md", "kind": "role", "text": "", "reason": "x"},
            {"kind": "role", "reason": "x"},
        ]))
        self.assertEqual(names, NAMES)
        self.assertEqual(len(entries), 1)
        self.assertEqual(problems, [
            f"{ALLOWLIST}: entry 2 (b.md): kind must be one of repository, identity, role",
            f"{ALLOWLIST}: entry 3 (c.md): a reason is required",
            f"{ALLOWLIST}: entry 4 (d.md): text must be a non-empty string when given",
            f"{ALLOWLIST}: entry 5: a path is required",
        ])

    def test_a_malformed_allowlist_is_reported(self) -> None:
        self.assertEqual(parse_allowlist("{")[2][0][:len(ALLOWLIST) + 15],
                         f"{ALLOWLIST}: invalid JSON:")
        self.assertIn("expected", parse_allowlist('{"schema_version": 2}')[2][0])


class RepositoryTests(unittest.TestCase):
    def problems(self, files: dict[str, str], entries: list[dict[str, Any]]) -> list[str]:
        """Review a scratch repository that tracks files, with the given entries."""
        with tempfile.TemporaryDirectory() as td:
            repo = Path(td)
            subprocess.run(["git", "init", "-q"], cwd=repo, check=True)
            files = {SETTINGS: json.dumps({"repository": SLUG}),
                     ALLOWLIST: allowlist(entries), **files}
            for name, text in files.items():
                path = repo / name
                path.parent.mkdir(parents=True, exist_ok=True)
                path.write_text(text, encoding="utf-8")
            subprocess.run(["git", "add", "-A"], cwd=repo, check=True)
            return repository_problems(repo)

    def test_unexcused_findings_fail_with_their_location(self) -> None:
        problems = self.problems({"docs/a.md": "Intro.\nAsk the maintainer.\n"}, [])
        self.assertEqual(len(problems), 1)
        self.assertTrue(problems[0].startswith(
            'docs/a.md:2: refers to the maintainer in the third person ("the maintainer")'))

    def test_an_entry_excuses_matching_findings_only(self) -> None:
        files = {"NOTICE": "Copyright Ada Example\n",
                 "SECURITY.md": "Email octo-dev@example.org.\nAsk octo-dev in a pull request.\n"}
        problems = self.problems(files, [
            {"path": "NOTICE", "kind": "identity", "reason": "copyright"},
            {"path": "SECURITY.md", "kind": "identity", "text": "Email", "reason": "contact"},
        ])
        self.assertEqual(len(problems), 1)
        self.assertTrue(problems[0].startswith("SECURITY.md:2: names the maintainer (octo-dev)"))

    def test_a_glob_entry_covers_several_files(self) -> None:
        files = {".github/forms/bug.yml": "assignees: [octo-dev]\n",
                 ".github/forms/idea.yml": "assignees: [octo-dev]\n"}
        self.assertEqual(self.problems(files, [
            {"path": ".github/forms/*.yml", "kind": "identity", "text": "assignees:",
             "reason": "issue forms assign the maintainer"},
        ]), [])

    def test_an_entry_that_excuses_nothing_fails(self) -> None:
        problems = self.problems({"README.md": "Nothing to see.\n"}, [
            {"path": "README.md", "kind": "role", "reason": "stale"},
        ])
        self.assertEqual(problems, [
            f"{ALLOWLIST}: entry 1 (README.md, role) excuses no finding; remove it"])

    def test_a_kind_mismatch_does_not_excuse(self) -> None:
        problems = self.problems({"a.md": "See acme/widgets#3.\n"}, [
            {"path": "a.md", "kind": "identity", "reason": "wrong kind"},
        ])
        self.assertEqual([p.split(";")[0] for p in problems], [
            "a.md:1: names another repository (acme/widgets)",
            f"{ALLOWLIST}: entry 1 (a.md, identity) excuses no finding",
        ])

    def test_source_code_and_binaries_are_not_read(self) -> None:
        files = {"tools/tool.py": "ASSIGNEE = 'octo-dev'  # the maintainer\n",
                 "run.ps1": "# the owner\n", "src/M.bas": "' Ada Example\r\n",
                 "image.bin": "\0octo-dev"}
        self.assertEqual(self.problems(files, []), [])

    def test_missing_settings_or_allowlist_is_reported(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            repo = Path(td)
            subprocess.run(["git", "init", "-q"], cwd=repo, check=True)
            self.assertTrue(repository_problems(repo)[0].startswith(SETTINGS))
            (repo / SETTINGS).parent.mkdir(parents=True)
            (repo / SETTINGS).write_text(json.dumps({"repository": SLUG}), encoding="utf-8")
            self.assertEqual(repository_problems(repo), [f"{ALLOWLIST} not found"])

    def test_this_repository_passes(self) -> None:
        self.assertEqual(repository_problems(ROOT), [])


if __name__ == "__main__":
    unittest.main()

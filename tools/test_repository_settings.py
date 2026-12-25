"""Fixtures for the repository settings baseline (#86) and its drift check (#250)."""
from __future__ import annotations

import contextlib
import copy
import io
import json
import tempfile
import unittest
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

import repository_settings as rs

REPO = "danielep71/VBA-PERFORMANCE_MANAGER"
BASELINE = rs.BASELINE.read_text(encoding="utf-8")
MERGE_KEYS = ("allow_squash_merge", "allow_merge_commit", "allow_rebase_merge",
              "allow_auto_merge", "allow_update_branch", "delete_branch_on_merge",
              "squash_merge_commit_title", "squash_merge_commit_message")


class FakeGitHub:
    """A repository whose settings start as today's and change through the API."""

    def __init__(self, *, readable_alerts: bool = True, readable_fixes: bool = True,
                 fixes_delay: int = 0, summary_fixes: bool = True,
                 workflow_token: bool = False) -> None:
        baseline = json.loads(BASELINE)
        self.general = dict(baseline["general"])
        self.analysis = {key: "disabled" for key in rs.ANALYSIS}
        self.alerts = False
        self.fixes = False
        self.fixes_delay = fixes_delay      # reads that still see the old state after a PUT
        self.reporting = False
        self.readable_alerts = readable_alerts
        self.readable_fixes = readable_fixes
        self.summary_fixes = summary_fixes  # whether security_and_analysis reports them
        self.rulesets = {7 + n: {"id": 7 + n, **copy.deepcopy(ruleset)}
                         for n, ruleset in enumerate(baseline["rulesets"])}
        self.next_id = 99
        self.actions = dict(baseline["actions"])
        # What GitHub shows a workflow GITHUB_TOKEN with contents: read: no merge
        # options, no security_and_analysis, no bypass lists, and refusals that
        # can look like "off" on the endpoints that need Administration: read.
        self.workflow_token = workflow_token
        self.writes: list[tuple[str, str, Any]] = []
        self.reads: list[str] = []

    def call(self, method: str, endpoint: str, payload: Any = None) -> tuple[int, Any]:
        base = f"repos/{REPO}"
        if method != "GET":
            self.writes.append((method, endpoint, copy.deepcopy(payload)))
        else:
            self.reads.append(endpoint)
        payload = copy.deepcopy(payload)
        if endpoint == base and method == "GET":
            if self.workflow_token:
                return 200, {k: v for k, v in self.general.items() if k not in MERGE_KEYS}
            summary = {key: {"status": value} for key, value in self.analysis.items()}
            if self.summary_fixes:
                summary[rs.DEPENDABOT] = {"status": "enabled" if self.fixes_visible(consume=False)
                                          else "disabled"}
            return 200, {**self.general, "security_and_analysis": summary}
        answer = self.admin_read(method, endpoint)
        if answer is not None:
            return answer
        if endpoint == f"{base}/automated-security-fixes":
            if method == "GET":
                return (200, {"enabled": self.fixes_visible(), "paused": False}) \
                    if self.readable_fixes else (403, {"message": "forbidden"})
            self.fixes = method == "PUT"
            return 204, None
        if endpoint == base and method == "PATCH":
            analysis = payload.pop("security_and_analysis", {})
            self.general.update(payload)
            self.analysis.update({key: value["status"] for key, value in analysis.items()})
            return 200, {}
        if endpoint == f"{base}/vulnerability-alerts":
            if method == "GET":
                return (204 if self.alerts else 404) if self.readable_alerts else 403, None
            self.alerts = method == "PUT"
            return 204, None
        if endpoint == f"{base}/private-vulnerability-reporting":
            if method == "GET":
                return 200, {"enabled": self.reporting}
            self.reporting = method == "PUT"
            return 204, None
        if endpoint.startswith(f"{base}/rulesets"):
            return self.ruleset_call(method, endpoint, payload)
        return 404, {"message": "not found"}

    def ruleset_call(self, method: str, endpoint: str, payload: Any) -> tuple[int, Any]:
        """List, read, create or replace a ruleset."""
        if endpoint == f"repos/{REPO}/rulesets":
            if method == "GET":
                return 200, [{"id": key} for key in self.rulesets]
            self.rulesets[self.next_id] = {"id": self.next_id, **payload}
            self.next_id += 1
            return 201, {}
        number = int(endpoint.rsplit("/", 1)[1])
        if method == "GET":
            ruleset = copy.deepcopy(self.rulesets[number])
            if self.workflow_token:
                ruleset.pop("bypass_actors", None)
            return 200, ruleset
        self.rulesets[number] = {"id": number, **payload}
        return 200, {}


    def admin_read(self, method: str, endpoint: str) -> tuple[int, Any] | None:
        """The workflow token's refusals, and the Actions settings; else None."""
        base = f"repos/{REPO}"
        if method != "GET":
            return None
        if self.workflow_token and (endpoint.startswith(f"{base}/actions/") or endpoint in (
                f"{base}/vulnerability-alerts", f"{base}/automated-security-fixes",
                f"{base}/private-vulnerability-reporting")):
            return 404, {"message": "Not Found"}
        if endpoint.startswith(f"{base}/actions/permissions"):
            suffix = endpoint[len(f"{base}/actions/permissions"):]
            return 200, {field: self.actions[key] for key, (source, field)
                         in rs.ACTIONS_SOURCES.items() if source == suffix}
        return None

    def fixes_visible(self, consume: bool = True) -> bool:
        """GitHub turns security updates on asynchronously: the first snapshots lag.

        Each snapshot reads the summary first and the dedicated endpoint last,
        so only the endpoint read counts one lagging snapshot.
        """
        if self.fixes and self.fixes_delay:
            if consume:
                self.fixes_delay -= 1
            return False
        return self.fixes


def no_wait(_: float) -> None:
    """Stand-in for time.sleep, so the re-read loop runs instantly."""


def apply(github: FakeGitHub, **options: object) -> tuple[int, list[str]]:
    return rs.run("apply", github.call, wait=no_wait, **options)  # type: ignore[arg-type]


class SettingsTests(unittest.TestCase):
    def test_baseline_file_is_valid_and_enables_security(self) -> None:
        baseline, problems = rs.load_baseline(BASELINE)
        self.assertEqual(problems, [])
        self.assertEqual(baseline["repository"], REPO)
        self.assertTrue(all(baseline["security"].values()))
        self.assertEqual([r["name"] for r in baseline["rulesets"]], [
            "Protect main", "Protect release branches", "Protect release tags",
            "Protect traffic history"])
        self.assertFalse(baseline["general"]["has_projects"])
        self.assertEqual(baseline["actions"], {
            "sha_pinning_required": True, "default_workflow_permissions": "read",
            "can_approve_pull_request_reviews": False,
            "fork_pr_approval_policy": "all_external_contributors", "retention_days": 90})

    def test_preview_lists_differences_and_changes_nothing(self) -> None:
        github = FakeGitHub()
        status, out = rs.run("preview", github.call)
        self.assertEqual(status, 0)
        self.assertEqual(github.writes, [])
        self.assertEqual([line for line in out if line.startswith("would call")], [
            f"would call: PUT repos/{REPO}/vulnerability-alerts",
            f"would call: PUT repos/{REPO}/automated-security-fixes",
            f"would call: PATCH repos/{REPO}",
            f"would call: PUT repos/{REPO}/private-vulnerability-reporting"])
        self.assertIn("5 setting(s) differ from the baseline", out)

    def test_apply_converges_and_verify_then_passes(self) -> None:
        github = FakeGitHub()
        status, out = apply(github)
        self.assertEqual(status, 0, out)
        self.assertEqual([w[:2] for w in github.writes[:2]], [
            ("PUT", f"repos/{REPO}/vulnerability-alerts"),
            ("PUT", f"repos/{REPO}/automated-security-fixes")])
        self.assertIn("verified with 1 read(s)", out)
        patch = github.writes[2][2]
        self.assertEqual(patch, {"security_and_analysis": {key: {"status": "enabled"}
                                                           for key in rs.ANALYSIS}})
        self.assertEqual(rs.run("verify", github.call), (0, ["settings match the baseline"]))

    def test_verify_fails_on_any_difference(self) -> None:
        status, out = rs.run("verify", FakeGitHub().call)
        self.assertEqual(status, 1)
        self.assertIn("differs: security.secret_scanning: expected true, live false", out)

    def test_unreadable_setting_is_a_difference(self) -> None:
        github = FakeGitHub(readable_alerts=False)
        status, out = apply(github)
        self.assertEqual(status, 1)
        self.assertIn("verified with 5 read(s)", out)
        status, out = rs.run("verify", github.call)
        self.assertEqual(status, 1)
        self.assertIn('differs: security.vulnerability_alerts: expected true, live "unreadable"', out)

    def test_general_and_ruleset_drift_are_restored(self) -> None:
        github = FakeGitHub()
        github.general["delete_branch_on_merge"] = False
        github.rulesets[7]["rules"] = list(reversed(github.rulesets[7]["rules"]))   # order only
        github.rulesets[7]["enforcement"] = "disabled"
        apply(github)
        self.assertIn(("PUT", f"repos/{REPO}/rulesets/7"), [w[:2] for w in github.writes])
        self.assertEqual(rs.run("verify", github.call)[0], 0)

    def test_missing_ruleset_is_created(self) -> None:
        github = FakeGitHub()
        github.rulesets.clear()
        apply(github)
        self.assertIn(("POST", f"repos/{REPO}/rulesets"), [w[:2] for w in github.writes])

    def test_default_branch_is_never_patched(self) -> None:
        github = FakeGitHub()
        github.general["default_branch"] = "develop"
        status, _ = apply(github)
        self.assertEqual(status, 1)
        self.assertFalse(any("default_branch" in (w[2] or {}) for w in github.writes))

    def test_evidence_record_is_dated_and_complete(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            now = datetime(2026, 11, 3, 9, 30, tzinfo=timezone.utc)
            _, out = rs.run("verify", FakeGitHub().call, evidence=Path(td), now=now)
            path = Path(td) / "repository-settings-20261103T093000Z.json"
            self.assertIn(f"evidence written to {path}", out)
            record = json.loads(path.read_text(encoding="utf-8"))
        self.assertEqual(record["checked_at"], "2026-11-03T09:30:00Z")
        self.assertEqual(record["result"], "differs")
        self.assertEqual(len(record["differences"]), 5)
        self.assertEqual(len(record["baseline_sha256"]), 64)

    def test_a_late_setting_passes_after_a_re_read(self) -> None:
        """The #103 case: security updates read as off just after the apply."""
        github = FakeGitHub(fixes_delay=2)
        waits: list[float] = []
        status, out = rs.run("apply", github.call, wait=waits.append)
        self.assertEqual(status, 0, out)
        self.assertEqual(waits, [rs.PAUSE, rs.PAUSE])
        self.assertIn("re-read 1 of 5: 1 setting(s) still differ; waiting 3 s", out)
        self.assertIn("verified with 3 read(s)", out)

    def test_verify_reads_once(self) -> None:
        github = FakeGitHub(fixes_delay=1)
        apply(github, attempts=1)
        status, out = rs.run("verify", github.call, wait=self.fail)   # never waits
        self.assertEqual(status, 0, out)

    def test_dependabot_read_falls_back_then_is_unreadable(self) -> None:
        github = FakeGitHub(readable_fixes=False)
        apply(github)
        self.assertEqual(rs.run("verify", github.call)[0], 0)    # from security_and_analysis
        github = FakeGitHub(readable_fixes=False, summary_fixes=False)
        status, out = apply(github)
        self.assertEqual(status, 1)
        self.assertIn('still differs: security.dependabot_security_updates: expected true, '
                      'live "unreadable"', out)

    def test_disabling_turns_security_updates_off_before_alerts(self) -> None:
        github = FakeGitHub()
        apply(github)
        baseline = json.loads(BASELINE)
        baseline["security"].update(vulnerability_alerts=False, dependabot_security_updates=False)
        github.writes.clear()
        apply(github, baseline_text=json.dumps(baseline))
        self.assertEqual([w[:2] for w in github.writes[:2]], [
            ("DELETE", f"repos/{REPO}/automated-security-fixes"),
            ("DELETE", f"repos/{REPO}/vulnerability-alerts")])

    def test_actions_drift_is_reported_and_never_written(self) -> None:
        github = FakeGitHub()
        apply(github)
        github.actions["default_workflow_permissions"] = "write"
        github.writes.clear()
        status, out = apply(github)
        self.assertEqual(status, 1)
        self.assertEqual(github.writes, [])
        self.assertIn("not applied: actions.default_workflow_permissions: set it in "
                      f"{rs.ACTIONS_PAGE}", out)
        status, out = rs.run("verify", github.call)
        self.assertEqual(status, 1)
        self.assertIn('differs: actions.default_workflow_permissions: expected "read", '
                      'live "write"', out)

    def test_unreadable_actions_setting_is_a_difference_in_full_scope(self) -> None:
        github = FakeGitHub()
        apply(github)
        original = github.call

        def refuse_retention(method: str, endpoint: str, payload: Any = None) -> tuple[int, Any]:
            if endpoint.endswith("/artifact-and-log-retention"):
                return 403, {"message": "forbidden"}
            return original(method, endpoint, payload)

        status, out = rs.run("verify", refuse_retention)
        self.assertEqual(status, 1)
        self.assertIn('differs: actions.retention_days: expected 90, live "unreadable"', out)

    def test_workflow_scope_matches_and_lists_what_it_cannot_read(self) -> None:
        github = FakeGitHub(workflow_token=True)
        with tempfile.TemporaryDirectory() as td:
            summary = Path(td) / "summary.md"
            status, out = rs.run("verify", github.call, scope="workflow", summary=summary)
            text = summary.read_text(encoding="utf-8")
        self.assertEqual(status, 0, out)
        unread = [line for line in out if line.startswith("not checked: ")]
        expected = ([f"general.{key}" for key in json.loads(BASELINE)["general"]
                     if key in MERGE_KEYS]
                    + [f"security.{key}" for key in json.loads(BASELINE)["security"]]
                    + [f"actions.{key}" for key in rs.ACTIONS_SOURCES]
                    + [f"ruleset {r['name']}.bypass_actors" for r in json.loads(BASELINE)["rulesets"]])
        self.assertEqual(sorted(line.split(": ")[1] for line in unread), sorted(expected))
        self.assertFalse(any(line.startswith("differs") for line in out))
        self.assertIn("**PARTIAL** (no drift in what was read)", text)
        self.assertIn("- `actions.retention_days`", text)

    def test_workflow_scope_never_reads_admin_endpoints(self) -> None:
        github = FakeGitHub(workflow_token=True)
        rs.run("verify", github.call, scope="workflow")
        self.assertEqual(github.writes, [])
        self.assertFalse([e for e in github.reads if e.endswith((
            "/vulnerability-alerts", "/automated-security-fixes",
            "/private-vulnerability-reporting")) or "/actions/" in e])

    def test_workflow_scope_fails_on_drift_in_what_it_reads(self) -> None:
        github = FakeGitHub(workflow_token=True)
        github.general["has_projects"] = True
        github.rulesets[8]["enforcement"] = "disabled"
        with tempfile.TemporaryDirectory() as td:
            summary = Path(td) / "summary.md"
            status, out = rs.run("verify", github.call, scope="workflow", summary=summary)
            text = summary.read_text(encoding="utf-8")
        self.assertEqual(status, 1)
        self.assertIn("differs: general.has_projects: expected false, live true", out)
        self.assertIn('differs: ruleset Protect release branches.enforcement: expected "active", '
                      'live "disabled"', out)
        self.assertIn("**DRIFT**", text)

    def test_workflow_scope_reports_a_missing_ruleset(self) -> None:
        github = FakeGitHub(workflow_token=True)
        del github.rulesets[9]
        status, out = rs.run("verify", github.call, scope="workflow")
        self.assertEqual(status, 1)
        self.assertIn('differs: ruleset Protect release tags: expected "present", live "missing"', out)

    def test_workflow_scope_is_only_for_verify(self) -> None:
        github = FakeGitHub(workflow_token=True)
        self.assertEqual(rs.run("apply", github.call, scope="workflow")[0], 1)
        self.assertEqual(rs.run("preview", github.call, scope="workflow")[0], 1)
        with tempfile.TemporaryDirectory() as td:
            self.assertEqual(rs.run("verify", github.call, scope="workflow",
                                    evidence=Path(td))[0], 1)
        self.assertEqual(github.writes, [])
        with contextlib.redirect_stderr(io.StringIO()):
            with self.assertRaises(SystemExit):
                rs.main(["--apply", "--token-scope", "workflow"])
            with self.assertRaises(SystemExit):
                rs.main(["--verify", "--summary", "x.md"])

    def test_invalid_actions_block_fails(self) -> None:
        broken = json.loads(BASELINE)
        broken["actions"]["retention_days"] = 0
        status, out = rs.run("verify", FakeGitHub().call, baseline_text=json.dumps(broken))
        self.assertEqual(status, 1)
        self.assertIn("actions needs exactly", out[0])
        broken = json.loads(BASELINE)
        broken["schema_version"] = 1
        self.assertEqual(rs.run("verify", FakeGitHub().call, baseline_text=json.dumps(broken))[0], 1)

    def test_invalid_baseline_fails(self) -> None:
        self.assertEqual(rs.run("verify", FakeGitHub().call, baseline_text="{")[0], 1)
        broken = json.loads(BASELINE)
        broken["rulesets"][0].pop("bypass_actors")
        status, out = rs.run("verify", FakeGitHub().call, baseline_text=json.dumps(broken))
        self.assertEqual(status, 1)
        self.assertIn("each ruleset needs exactly", out[0])


if __name__ == "__main__":
    unittest.main(verbosity=2)

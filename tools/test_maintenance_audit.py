"""Fixtures for the pre-release maintenance audit (#211)."""
from __future__ import annotations

import copy
import subprocess
import tempfile
import unittest
from pathlib import Path
from typing import Any

import maintenance_audit as ma

REPO = "danielep71/VBA-PERFORMANCE_MANAGER"
OPEN_MILESTONE = {"title": "v1.5.0", "state": "open"}
CLOSED_MILESTONE = {"title": "v1.4.1", "state": "closed"}
CRITERIA = "## Acceptance criteria\n\n- [x] First\n- [x] Second\n\n## Dependencies\n\n- None\n"

# The closing events of #216's timeline as the REST API returned them on
# 2026-12-11, trimmed to the fields the audit reads.
RECORDED_TIMELINE: list[dict[str, Any]] = [
    {"event": "cross-referenced",
     "source": {"type": "issue",
                "issue": {"number": 220, "pull_request": {"merged_at": "2026-12-04T18:07:18Z"}}}},
    {"event": "referenced", "commit_id": "571c683fb87080d9192eb9387b0ca9e122c1190e"},
    {"event": "commented",
     "body": "Done in #220 as `571c683`, squash-merged into `release/v1.5.0` on 2026-12-04; "
             "it reaches `main` with the v1.5.0 alignment."},
    {"event": "closed"},
]

NO_MORE: dict[str, Any] = {"hasNextPage": False, "endCursor": None}

# A GraphQL response in the shape THREADS_QUERY returns, one page.
THREADS_PAGE: dict[str, Any] = {"data": {"repository": {"pullRequests": {
    "pageInfo": {"hasNextPage": False, "endCursor": None},
    "nodes": [
        {"number": 68, "state": "MERGED", "reviewThreads": {"pageInfo": NO_MORE, "nodes": [
            {"isResolved": False, "isOutdated": True,
             "comments": {"totalCount": 2, "nodes": [{"url": "https://example.invalid/68#r1"}]}},
            {"isResolved": True, "isOutdated": False,
             "comments": {"totalCount": 1, "nodes": [{"url": "https://example.invalid/68#r2"}]}},
        ]}},
        {"number": 90, "state": "OPEN", "reviewThreads": {"pageInfo": NO_MORE, "nodes": [
            {"isResolved": False, "isOutdated": True,
             "comments": {"totalCount": 1, "nodes": [{"url": "https://example.invalid/90#r1"}]}},
            {"isResolved": False, "isOutdated": True,
             "comments": {"totalCount": 2, "nodes": [{"url": "https://example.invalid/90#r2"}]}},
            {"isResolved": False, "isOutdated": False,
             "comments": {"totalCount": 1, "nodes": [{"url": "https://example.invalid/90#r3"}]}},
        ]}},
        {"number": 91, "state": "CLOSED", "reviewThreads": {"pageInfo": NO_MORE, "nodes": [
            {"isResolved": False, "isOutdated": False,
             "comments": {"totalCount": 1, "nodes": [{"url": "https://example.invalid/91#r1"}]}},
        ]}},
    ]}}}}


def issue(number: int = 1, state: str = "open", body: str = CRITERIA.replace("[x] Second",
          "[ ] Second"), **overrides: Any) -> dict[str, Any]:
    item: dict[str, Any] = {"number": number, "state": state, "title": "A title", "body": body,
                            "labels": [], "milestone": dict(OPEN_MILESTONE),
                            "state_reason": "completed" if state == "closed" else None}
    item.update(overrides)
    return item


def run(*items: dict[str, Any], timeline: list[dict[str, Any]] | None = None,
        tracked: set[str] | None = None) -> list[str]:
    events = RECORDED_TIMELINE if timeline is None else timeline
    return ma.audit(list(items), lambda _: copy.deepcopy(events), REPO, tracked)[0]


class ClosedIssueTests(unittest.TestCase):
    def test_a_closed_issue_with_evidence_passes(self) -> None:
        self.assertEqual(run(issue(state="closed", body=CRITERIA)), [])

    def test_missing_reason(self) -> None:
        self.assertEqual(run(issue(state="closed", body=CRITERIA, state_reason=None)),
                         ["#1: closed without a reason"])

    def test_unticked_criterion(self) -> None:
        self.assertEqual(run(issue(state="closed")),
                         ["#1: closed as completed with an unticked criterion: Second"])

    def test_not_planned_needs_no_ticks_or_evidence(self) -> None:
        self.assertEqual(run(issue(state="closed", state_reason="not_planned"), timeline=[]), [])

    def test_each_kind_of_evidence_counts_alone(self) -> None:
        for event in RECORDED_TIMELINE[:3]:
            with self.subTest(event=event["event"]):
                found = run(issue(state="closed", body=CRITERIA), timeline=[event])
                expected = [] if event["event"] != "referenced" else [
                    "#1: closed as completed without closing evidence (a merged PR, a closing "
                    "commit or a 'Done in #N' line)"]
                self.assertEqual(found, expected)
        closing_commit = [{"event": "closed", "commit_id": "a" * 40}]
        self.assertEqual(run(issue(state="closed", body=CRITERIA), timeline=closing_commit), [])
        done_in_body = CRITERIA + "\nDone in #5 as `abc1234`.\n"
        self.assertEqual(run(issue(state="closed", body=done_in_body), timeline=[]), [])

    def test_missing_evidence(self) -> None:
        unmerged = copy.deepcopy(RECORDED_TIMELINE[0])
        unmerged["source"]["issue"]["pull_request"]["merged_at"] = None
        self.assertEqual(run(issue(state="closed", body=CRITERIA), timeline=[unmerged]), [
            "#1: closed as completed without closing evidence (a merged PR, a closing "
            "commit or a 'Done in #N' line)"])

    def test_closed_milestones_and_pull_requests_are_not_examined(self) -> None:
        old = issue(state="closed", state_reason=None, milestone=dict(CLOSED_MILESTONE))
        pull = issue(2, state="closed", state_reason=None, pull_request={})
        self.assertEqual(run(old, pull), [])

    def test_boxes_outside_the_criteria_section_are_ignored(self) -> None:
        body = CRITERIA + "\n## Notes\n\n- [ ] an aside\n"
        self.assertEqual(run(issue(state="closed", body=body)), [])

    def test_the_feature_form_heading_is_recognised(self) -> None:
        body = ("### 🎯 Problem and user story\n\nSlow.\n\n### ✅ Acceptance criteria\n\n"
                "- [x] Faster\n- [ ] Documented\n\n### 📐 Scope and affected boundaries\n\n"
                "- [ ] Core timing and elapsed reads\n- [X] Statistics\n")
        self.assertEqual(ma.acceptance_boxes(body), [(True, "Faster"), (False, "Documented")])
        self.assertEqual(run(issue(state="closed", body=body)), [
            "#1: closed as completed with an unticked criterion: Documented"])

    def test_a_form_without_criteria_has_none(self) -> None:
        body = ("### 🔍 Summary\n\nWrong.\n\n### ✅ Reporter checklist\n\n"
                "- [X] I searched open and closed issues for this problem.\n"
                "- [ ] This is not a security vulnerability.\n")
        self.assertEqual(ma.acceptance_boxes(body), [])
        self.assertEqual(run(issue(state="closed", body=body)), [])
        self.assertEqual(run(issue(body=body.replace("[ ]", "[x]"))), [])

    def test_a_body_without_headings_counts_every_box(self) -> None:
        self.assertEqual(ma.acceptance_boxes("- [x] One\n- [ ] Two\n"),
                         [(True, "One"), (False, "Two")])


class OpenIssueTests(unittest.TestCase):
    def test_an_open_issue_with_work_left_passes(self) -> None:
        self.assertEqual(run(issue()), [])

    def test_every_box_ticked(self) -> None:
        self.assertEqual(run(issue(body=CRITERIA)),
                         ["#1: every acceptance box is ticked, but the issue is open"])

    def test_closed_dependency_must_be_marked_met(self) -> None:
        body = issue()["body"].replace("- None", "- #2 (the inventory)")
        dependency = issue(2, state="closed", body=CRITERIA)
        self.assertEqual(run(issue(body=body), dependency),
                         ["#1: dependency #2 is closed; say it is met or drop it"])
        met = body.replace("(the inventory)", "(the inventory): met by #9")
        self.assertEqual(run(issue(body=met), dependency), [])

    def test_blocked_label_without_an_open_dependency(self) -> None:
        blocked = [{"name": "blocked"}]
        body = issue()["body"].replace("- None", "- #2 (work): met")
        closed = issue(2, state="closed", body=CRITERIA)
        self.assertEqual(run(issue(body=body, labels=blocked), closed),
                         ["#1: labelled blocked, but no listed dependency is open"])
        still_open = issue(2)
        self.assertEqual(run(issue(body=body, labels=blocked), still_open), [])

    def test_priority_prefix_in_title(self) -> None:
        for title in ("P1 — Fix it", "[P2] - Fix it", "P3: Fix it"):
            with self.subTest(title=title):
                self.assertEqual(run(issue(title=title)), [
                    "#1: the title carries a priority prefix; the label is the source of truth"])
        self.assertEqual(run(issue(title="Plan P1 work")), [])

    def test_links_to_this_repository(self) -> None:
        base = f"https://github.com/{REPO}"
        body = issue()["body"] + (
            f"\nSee {base}/issues/1, {base}/pull/77, {base}/blob/main/README.md, "
            f"{base}/blob/main/docs/GONE.md, {base}/tree/main/tools and "
            f"{base}/blob/release/v1.5.0/tools/new.py, and https://github.com/other/repo/issues/5.\n")
        self.assertEqual(run(issue(body=body), tracked={"README.md", "tools/a.py"}), [
            "#1: link to #77, which does not exist",
            "#1: link to docs/GONE.md on main, which is not tracked"])
        self.assertEqual(run(issue(body=body), tracked=None), [
            "#1: link to #77, which does not exist"])

    def test_encoded_file_names_are_decoded(self) -> None:
        body = issue()["body"] + (
            f"\nSee https://github.com/{REPO}/blob/main/images/cPM%20Test%20Results.png.\n")
        self.assertEqual(run(issue(body=body), tracked={"images/cPM Test Results.png"}), [])
        self.assertEqual(run(issue(body=body), tracked={"images/other.png"}), [
            "#1: link to images/cPM Test Results.png on main, which is not tracked"])

    def test_file_links_are_checked_against_the_main_tree(self) -> None:
        with tempfile.TemporaryDirectory() as td:
            repo = Path(td)

            def git(*args: str) -> None:
                subprocess.run(["git", "-c", "user.name=t", "-c", "user.email=t@example.invalid",
                                *args], cwd=repo, check=True, capture_output=True)

            git("init", "-q")
            self.assertIsNone(ma.tracked_files(repo))
            (repo / "kept.md").write_text("x", encoding="utf-8")
            (repo / "docs").mkdir()
            (repo / "docs" / "gone.md").write_text("x", encoding="utf-8")
            git("add", "-A")
            git("commit", "-q", "-m", "main")
            git("update-ref", ma.MAIN_REF, "HEAD")
            git("rm", "-q", "docs/gone.md")
            (repo / "branch-only.md").write_text("x", encoding="utf-8")
            git("add", "-A")
            self.assertEqual(ma.tracked_files(repo), {"kept.md", "docs/gone.md"})


class ReviewThreadTests(unittest.TestCase):
    def test_threads_from_a_recorded_page(self) -> None:
        pulls = ma.fetch_threads(lambda query, variables: copy.deepcopy(THREADS_PAGE), REPO)
        self.assertEqual(ma.thread_problems(pulls), [
            "PR #68: unresolved review thread on a merged pull request: "
            "https://example.invalid/68#r1",
            "PR #90: outdated review thread without a reply: https://example.invalid/90#r1",
            "PR #91: unresolved review thread on a closed pull request: "
            "https://example.invalid/91#r1",
        ])

    def test_pages_are_followed_with_the_cursor(self) -> None:
        first = copy.deepcopy(THREADS_PAGE)
        first["data"]["repository"]["pullRequests"]["pageInfo"] = {
            "hasNextPage": True, "endCursor": "CURSOR"}
        cursors: list[Any] = []

        def post(query: str, variables: dict[str, Any]) -> Any:
            cursors.append(variables["cursor"])
            return first if len(cursors) == 1 else copy.deepcopy(THREADS_PAGE)

        self.assertEqual(len(ma.fetch_threads(post, REPO)), 6)
        self.assertEqual(cursors, [None, "CURSOR"])

    def test_threads_beyond_the_first_hundred_are_fetched(self) -> None:
        first = copy.deepcopy(THREADS_PAGE)
        first["data"]["repository"]["pullRequests"]["nodes"][2]["reviewThreads"]["pageInfo"] = {
            "hasNextPage": True, "endCursor": "T1"}
        more = {"data": {"repository": {"pullRequest": {"reviewThreads": {
            "pageInfo": NO_MORE, "nodes": [
                {"isResolved": False, "isOutdated": False,
                 "comments": {"totalCount": 1,
                              "nodes": [{"url": "https://example.invalid/91#r101"}]}}]}}}}}
        calls: list[dict[str, Any]] = []

        def post(query: str, variables: dict[str, Any]) -> Any:
            calls.append(variables)
            return first if query == ma.THREADS_QUERY else copy.deepcopy(more)

        problems = ma.thread_problems(ma.fetch_threads(post, REPO))
        self.assertEqual(calls[1], {"owner": "danielep71", "name": "VBA-PERFORMANCE_MANAGER",
                                    "number": 91, "cursor": "T1"})
        self.assertEqual(problems[-1], "PR #91: unresolved review thread on a closed pull "
                                       "request: https://example.invalid/91#r101")
        self.assertEqual(len(problems), 4)

    def test_graphql_errors_fail(self) -> None:
        with self.assertRaises(RuntimeError):
            ma.fetch_threads(lambda q, v: {"errors": [{"message": "denied"}]}, REPO)


if __name__ == "__main__":
    unittest.main(verbosity=2)

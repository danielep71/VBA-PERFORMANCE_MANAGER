"""Audit tracking state against evidence before a release (#211).

tools/issue_triage.py checks the metadata of open issues. This sibling checks
what that leaves out, and is read-only in the same way: it never changes an
issue, a pull request or a thread. Each finding is resolved by hand, or
accepted in the maintenance audit (docs/MAINTENANCE_AUDIT.md).

Closed issues in an open milestone:

- an issue closed without a reason;
- an issue closed as completed with an unticked acceptance criterion;
- an issue closed as completed without closing evidence: a merged pull
  request that references it, a commit that closed it, or a "Done in #N"
  line in its body or a comment.

Open issues:

- every acceptance box is ticked, yet the issue is open;
- a dependency that is already closed and whose line does not say it is met
  (met, done, closed, satisfied or delivered), or a ``blocked`` label when no
  listed dependency is open;
- a priority prefix such as ``P1 —`` in the title, where the label is the
  source of truth;
- a link to an issue or pull request of this repository that does not exist,
  or to a file on the default branch that is not tracked in the checkout.

Review threads (GraphQL, which needs a token):

- an unresolved thread on a merged or closed pull request;
- an unresolved thread on an open pull request that is outdated by a later
  head and has no reply.

Without a token the review threads are not examined, and the report says so.
"""
from __future__ import annotations

import argparse
import json
import os
import re
import subprocess
import sys
import urllib.parse
import urllib.request
from collections.abc import Callable
from pathlib import Path
from typing import Any

from issue_triage import REFERENCE, Get, _get, dependency_lines, fetch, normalize_line_endings

ROOT = Path(__file__).resolve().parent.parent
DEFAULT_BRANCH = "main"

HEADING = re.compile(r"^#{2,3}[ \t]+(.+?)[ \t]*$", re.M)
CHECKBOX = re.compile(r"^[ \t]*[-*][ \t]+\[([ xX])\][ \t]+(.+?)[ \t]*$", re.M)
TITLE_PRIORITY = re.compile(r"^\s*\[?P[1-3]\]?\s*[—–:-]")
DONE_IN = re.compile(r"\bDone in\b[^\n]*?#\d+", re.I)
MET = re.compile(r"\b(?:met|done|closed|satisfied|delivered)\b", re.I)
REPO_LINK = re.compile(
    r"https://github\.com/(?P<repo>[\w.-]+/[\w.-]+)/(?P<kind>issues|pull|blob|tree)/"
    r"(?P<rest>[^\s)>\]\"'#?]+)")

# post(query, variables) -> the GraphQL response document
Post = Callable[[str, dict[str, Any]], Any]

THREADS_QUERY = """
query($owner: String!, $name: String!, $cursor: String) {
  repository(owner: $owner, name: $name) {
    pullRequests(first: 50, after: $cursor, orderBy: {field: UPDATED_AT, direction: DESC}) {
      pageInfo { hasNextPage endCursor }
      nodes {
        number
        state
        reviewThreads(first: 100) { ...threads }
      }
    }
  }
}
""" + """
fragment threads on PullRequestReviewThreadConnection {
  pageInfo { hasNextPage endCursor }
  nodes {
    isResolved
    isOutdated
    comments(first: 1) { totalCount nodes { url } }
  }
}
"""

# The review threads of one pull request after the first 100.
MORE_THREADS_QUERY = """
query($owner: String!, $name: String!, $number: Int!, $cursor: String) {
  repository(owner: $owner, name: $name) {
    pullRequest(number: $number) {
      reviewThreads(first: 100, after: $cursor) { ...threads }
    }
  }
}
""" + THREADS_QUERY[THREADS_QUERY.index("fragment"):]


# --------------------------------------------------------------------------- #
# Issue bodies
# --------------------------------------------------------------------------- #

def acceptance_boxes(body: str) -> list[tuple[bool, str]]:
    """(ticked, text) for each box of the Acceptance criteria section.

    The heading may carry a leading emoji, as the feature form writes it. A
    body without headings counts every box; a body with headings but no such
    section, such as a bug report's checklist, has no criteria.
    """
    body = normalize_line_endings(body)
    headings = list(HEADING.finditer(body))
    if not headings:
        return [(mark != " ", text) for mark, text in CHECKBOX.findall(body)]
    for index, heading in enumerate(headings):
        title = re.sub(r"^\W+", "", heading.group(1)).lower()
        if title.startswith("acceptance criteria"):
            end = headings[index + 1].start() if index + 1 < len(headings) else len(body)
            section = body[heading.end():end]
            return [(mark != " ", text) for mark, text in CHECKBOX.findall(section)]
    return []


def _short(text: str, limit: int = 60) -> str:
    return text if len(text) <= limit else text[:limit - 1] + "…"


def closing_evidence(issue: dict[str, Any], timeline: list[dict[str, Any]]) -> bool:
    """A merged PR referencing the issue, a closing commit, or a Done-in line."""
    if DONE_IN.search(issue.get("body") or ""):
        return True
    for event in timeline:
        source = (event.get("source") or {}).get("issue") or {}
        if event.get("event") == "cross-referenced" \
                and (source.get("pull_request") or {}).get("merged_at"):
            return True
        if event.get("event") == "closed" and event.get("commit_id"):
            return True
        if event.get("event") == "commented" and DONE_IN.search(event.get("body") or ""):
            return True
    return False


def closed_issue_problems(issue: dict[str, Any], timeline: list[dict[str, Any]]) -> list[str]:
    """Findings for one closed issue of an open milestone."""
    reason = issue.get("state_reason")
    if not reason:
        return ["closed without a reason"]
    if reason != "completed":
        return []
    problems = [f"closed as completed with an unticked criterion: {_short(text)}"
                for ticked, text in acceptance_boxes(issue.get("body") or "") if not ticked]
    if not closing_evidence(issue, timeline):
        problems.append("closed as completed without closing evidence (a merged PR, a "
                        "closing commit or a 'Done in #N' line)")
    return problems


def open_issue_problems(issue: dict[str, Any], states: dict[int, str],
                        repo: str, tracked: set[str] | None) -> list[str]:
    """Findings for one open issue; states maps every issue and PR number to its state."""
    body = normalize_line_endings(issue.get("body") or "")
    problems: list[str] = []
    boxes = acceptance_boxes(body)
    if boxes and all(ticked for ticked, _ in boxes):
        problems.append("every acceptance box is ticked, but the issue is open")
    open_dependencies = 0
    for line in dependency_lines(body) or []:
        for number in (int(n) for n in REFERENCE.findall(line)):
            if states.get(number) == "open":
                open_dependencies += 1
            elif states.get(number) == "closed" and not MET.search(line):
                problems.append(f"dependency #{number} is closed; say it is met or drop it")
    labels = {label["name"] for label in issue.get("labels") or []}
    if "blocked" in labels and not open_dependencies:
        problems.append("labelled blocked, but no listed dependency is open")
    if TITLE_PRIORITY.match(issue.get("title") or ""):
        problems.append("the title carries a priority prefix; the label is the source of truth")
    return problems + link_problems(body, repo, states, tracked)


def link_problems(body: str, repo: str, states: dict[int, str],
                  tracked: set[str] | None) -> list[str]:
    """Links to this repository's issues, PRs and default-branch files that do not resolve."""
    problems: list[str] = []
    for match in REPO_LINK.finditer(body):
        if match.group("repo").lower() != repo.lower():
            continue
        rest = match.group("rest").rstrip(".,;:")
        if match.group("kind") in ("issues", "pull"):
            number = rest.split("/")[0]
            if number.isdigit() and int(number) not in states:
                problems.append(f"link to #{number}, which does not exist")
        elif tracked is not None and rest.startswith(DEFAULT_BRANCH + "/"):
            path = urllib.parse.unquote(rest[len(DEFAULT_BRANCH) + 1:])
            if path and path not in tracked and not any(t.startswith(path + "/") for t in tracked):
                problems.append(f"link to {path} on {DEFAULT_BRANCH}, which is not tracked")
    return problems


# --------------------------------------------------------------------------- #
# Review threads
# --------------------------------------------------------------------------- #

def thread_problems(pulls: list[dict[str, Any]]) -> list[str]:
    """Findings over pull request nodes from THREADS_QUERY."""
    findings: list[str] = []
    for pull in sorted(pulls, key=lambda p: p["number"]):
        for thread in pull["reviewThreads"]["nodes"]:
            if thread["isResolved"]:
                continue
            comments = thread["comments"]
            url = comments["nodes"][0]["url"] if comments["nodes"] else "(no comment)"
            if pull["state"] in ("MERGED", "CLOSED"):
                findings.append(f"PR #{pull['number']}: unresolved review thread on a "
                                f"{pull['state'].lower()} pull request: {url}")
            elif thread["isOutdated"] and comments["totalCount"] == 1:
                findings.append(f"PR #{pull['number']}: outdated review thread without a "
                                f"reply: {url}")
    return findings


def fetch_threads(post: Post, repo: str) -> list[dict[str, Any]]:
    """Every pull request with its review threads, newest first."""
    owner, name = repo.split("/", 1)
    pulls: list[dict[str, Any]] = []
    cursor: str | None = None
    while True:
        document = post(THREADS_QUERY, {"owner": owner, "name": name, "cursor": cursor})
        if document.get("errors"):
            raise RuntimeError(f"GraphQL errors: {document['errors']}")
        page = document["data"]["repository"]["pullRequests"]
        for pull in page["nodes"]:
            _more_threads(post, owner, name, pull)
        pulls += page["nodes"]
        if not page["pageInfo"]["hasNextPage"]:
            return pulls
        cursor = page["pageInfo"]["endCursor"]


def _more_threads(post: Post, owner: str, name: str, pull: dict[str, Any]) -> None:
    """Append the review threads of pull beyond its first page."""
    threads = pull["reviewThreads"]
    info = threads["pageInfo"]
    while info["hasNextPage"]:
        document = post(MORE_THREADS_QUERY, {"owner": owner, "name": name,
                                             "number": pull["number"],
                                             "cursor": info["endCursor"]})
        if document.get("errors"):
            raise RuntimeError(f"GraphQL errors: {document['errors']}")
        page = document["data"]["repository"]["pullRequest"]["reviewThreads"]
        threads["nodes"] += page["nodes"]
        info = page["pageInfo"]


def _post(token: str) -> Post:
    def post(query: str, variables: dict[str, Any]) -> Any:
        request = urllib.request.Request(
            "https://api.github.com/graphql",
            data=json.dumps({"query": query, "variables": variables}).encode("utf-8"),
            headers={"Authorization": f"Bearer {token}", "User-Agent": "maintenance-audit",
                     "Content-Type": "application/json"})
        with urllib.request.urlopen(request, timeout=30) as response:
            return json.loads(response.read())
    return post


# --------------------------------------------------------------------------- #
# The audit
# --------------------------------------------------------------------------- #

def audit(items: list[dict[str, Any]], timeline: Callable[[int], list[dict[str, Any]]],
          repo: str, tracked: set[str] | None) -> tuple[list[str], dict[str, int]]:
    """(findings, counts examined) over every issue and PR of the repository."""
    states = {item["number"]: item["state"] for item in items}
    findings: list[str] = []
    counts = {"open issues": 0, "closed issues in open milestones": 0}
    for item in sorted(items, key=lambda i: i["number"]):
        if "pull_request" in item:
            continue
        if item["state"] == "open":
            counts["open issues"] += 1
            problems = open_issue_problems(item, states, repo, tracked)
        elif (item.get("milestone") or {}).get("state") == "open":
            counts["closed issues in open milestones"] += 1
            problems = closed_issue_problems(item, timeline(item["number"]))
        else:
            continue
        findings += [f"#{item['number']}: {problem}" for problem in problems]
    return findings, counts


MAIN_REF = f"refs/remotes/origin/{DEFAULT_BRANCH}"


def tracked_files(root: Path) -> set[str] | None:
    """The files of the default branch's tree, which its links point at.

    The checkout may be another branch, so its index is no evidence about
    the default branch. None when that branch has not been fetched.
    """
    try:
        listing = subprocess.run(["git", "ls-tree", "-r", "-z", "--name-only", MAIN_REF],
                                 cwd=root, capture_output=True,
                                 check=True).stdout.decode("utf-8", errors="replace")
    except (OSError, subprocess.CalledProcessError):
        return None
    return {path for path in listing.split("\0") if path}


def fetch_timeline(get: Get, repo: str) -> Callable[[int], list[dict[str, Any]]]:
    def timeline(number: int) -> list[dict[str, Any]]:
        events: list[dict[str, Any]] = []
        page = 1
        while True:
            batch = get(f"/repos/{repo}/issues/{number}/timeline?per_page=100&page={page}")
            events += batch
            if len(batch) < 100:
                return events
            page += 1
    return timeline


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    parser.add_argument("--repo", default=os.environ.get("GITHUB_REPOSITORY"),
                        help="owner/name; defaults to GITHUB_REPOSITORY")
    args = parser.parse_args(argv)
    if not args.repo:
        print("--repo or GITHUB_REPOSITORY is required")
        return 1
    token = os.environ.get("GITHUB_TOKEN") or os.environ.get("GH_TOKEN")
    get = _get(token)
    tracked = tracked_files(ROOT)
    findings, counts = audit(fetch(get, args.repo), fetch_timeline(get, args.repo),
                             args.repo, tracked)
    notes = [] if tracked is not None else [f"file links not examined: {MAIN_REF} is not available"]
    if token:
        pulls = fetch_threads(_post(token), args.repo)
        counts["pull requests"] = len(pulls)
        findings += thread_problems(pulls)
    else:
        notes.append("review threads not examined: GraphQL needs GITHUB_TOKEN or GH_TOKEN")
    print("\n".join(findings) or "no finding")
    print("examined: " + ", ".join(f"{count} {name}" for name, count in counts.items()))
    for note in notes:
        print(f"note: {note}")
    print(f"{len(findings)} finding(s)")
    return 1 if findings else 0


if __name__ == "__main__":
    sys.exit(main())

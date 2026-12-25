"""Preview, apply and verify the repository settings baseline (#86).

tools/repository-settings.json records the settings this repository relies
on: general options and merge methods, the security features, and the
rulesets with their required checks. This script compares the live
repository with that baseline through the GitHub CLI (``gh api``), using the
maintainer's own authentication.

- ``--preview`` (the default) lists every difference and the API calls that
  ``--apply`` would make, and changes nothing;
- ``--apply`` makes those calls, then verifies. GitHub enables some security
  features asynchronously, so the verify re-reads the settings a bounded
  number of times, with a pause between attempts, before it reports a
  difference;
- ``--verify`` changes nothing, reads once and exits 1 on any difference.

Dependabot security updates go through their own endpoint,
``/automated-security-fixes``, after vulnerability alerts (#103).

``--evidence DIR`` writes a dated JSON record of the run, with the live
snapshot, the differences and the result, for the maintainer to keep. A
setting the token cannot read is a difference, never a pass.

The Actions settings (#250) are read and compared, never written: GitHub
offers no write for some of them to a repository token, and a change there is
a deliberate maintainer action in Settings -> Actions -> General.

``--verify --token-scope workflow`` is the read-only check of the
settings-drift workflow (#250). A workflow GITHUB_TOKEN with contents: read
cannot read the security features, the Actions settings, a ruleset's bypass
list or, possibly, the merge options, and some of those endpoints answer it
in a way that would look like "off". That scope never reads the endpoints
that need Administration: read, compares everything else, and lists each
setting it could not read as not checked: never a match, never a failure.
``--summary FILE`` appends a Markdown summary, for the job summary.
"""
from __future__ import annotations

import argparse
import hashlib
import json
import subprocess
import sys
import time
from collections.abc import Callable
from datetime import datetime, timezone
from pathlib import Path
from typing import Any

ROOT = Path(__file__).resolve().parent.parent
BASELINE = ROOT / "tools" / "repository-settings.json"
RULESET_KEYS = ("name", "target", "enforcement", "conditions", "bypass_actors", "rules")
# Settings the general PATCH carries in security_and_analysis.
ANALYSIS = ("secret_scanning", "secret_scanning_push_protection")
DEPENDABOT = "dependabot_security_updates"
ATTEMPTS = 5          # reads after an apply before a difference is reported
PAUSE = 3.0           # seconds between those reads
UNREADABLE = "unreadable"
SCHEMA_VERSION = 2
TOKEN_SCOPES = ("full", "workflow")
# Each Actions setting: the endpoint under actions/permissions and its field.
ACTIONS_SOURCES = {
    "sha_pinning_required": ("", "sha_pinning_required"),
    "default_workflow_permissions": ("/workflow", "default_workflow_permissions"),
    "can_approve_pull_request_reviews": ("/workflow", "can_approve_pull_request_reviews"),
    "fork_pr_approval_policy": ("/fork-pr-contributor-approval", "approval_policy"),
    "retention_days": ("/artifact-and-log-retention", "days"),
}
FORK_POLICIES = ("first_time_contributors_new_to_github", "first_time_contributors",
                 "all_external_contributors")
ACTIONS_PAGE = "Settings -> Actions -> General"

# call(method, endpoint, payload) -> (HTTP status, parsed body or None)
Call = Callable[[str, str, "Any"], "tuple[int, Any]"]


def gh_call(method: str, endpoint: str, payload: Any = None) -> tuple[int, Any]:
    """Call the REST API through the authenticated GitHub CLI."""
    command = ["gh", "api", "--include", "--method", method,
               "-H", "Accept: application/vnd.github+json", endpoint]
    if payload is not None:
        command += ["--input", "-"]
    run = subprocess.run(command, input=None if payload is None else json.dumps(payload),
                         capture_output=True, text=True)
    head, _, body = run.stdout.replace("\r\n", "\n").partition("\n\n")
    try:
        status = int(head.split()[1])
    except (IndexError, ValueError):
        status = 0
    try:
        parsed = json.loads(body) if body.strip() else None
    except json.JSONDecodeError:
        parsed = body
    return status, parsed


def load_baseline(text: str) -> tuple[dict[str, Any], list[str]]:
    try:
        data: Any = json.loads(text)
    except json.JSONDecodeError as exc:
        return {}, [f"repository-settings.json: invalid JSON: {exc}"]
    problems = []
    if not isinstance(data, dict) or data.get("schema_version") != SCHEMA_VERSION:
        return {}, [f'repository-settings.json: expected "schema_version": {SCHEMA_VERSION}']
    for key, kind in (("repository", str), ("general", dict), ("security", dict),
                      ("actions", dict), ("rulesets", list)):
        if not isinstance(data.get(key), kind):
            problems.append(f"repository-settings.json: {key} must be a {kind.__name__}")
    actions = data.get("actions")
    if isinstance(actions, dict):
        days = actions.get("retention_days")
        if (set(actions) != set(ACTIONS_SOURCES)
                or type(actions.get("sha_pinning_required")) is not bool
                or type(actions.get("can_approve_pull_request_reviews")) is not bool
                or actions.get("default_workflow_permissions") not in ("read", "write")
                or actions.get("fork_pr_approval_policy") not in FORK_POLICIES
                or type(days) is not int or days < 1):
            problems.append("repository-settings.json: actions needs exactly "
                            + ", ".join(ACTIONS_SOURCES) + " (two booleans, read or write, "
                            "a fork approval policy and a positive number of days)")
    for ruleset in data.get("rulesets") or []:
        if not isinstance(ruleset, dict) or set(ruleset) != set(RULESET_KEYS):
            problems.append("repository-settings.json: each ruleset needs exactly "
                            + ", ".join(RULESET_KEYS))
    return data, problems


def _normal_rules(rules: list[dict[str, Any]]) -> list[dict[str, Any]]:
    return sorted(({"type": r["type"], **({"parameters": r["parameters"]} if r.get("parameters")
                                          else {})} for r in rules), key=lambda r: str(r["type"]))


def _actions(call: Call, repo: str) -> dict[str, Any]:
    """Each Actions setting as read, or UNREADABLE."""
    answers: dict[str, tuple[int, Any]] = {}
    found: dict[str, Any] = {}
    for setting, (suffix, field) in ACTIONS_SOURCES.items():
        endpoint = f"repos/{repo}/actions/permissions{suffix}"
        if endpoint not in answers:
            answers[endpoint] = call("GET", endpoint, None)
        status, body = answers[endpoint]
        found[setting] = (body[field] if status == 200 and isinstance(body, dict)
                          and field in body else UNREADABLE)
    return found


def snapshot(call: Call, repo: str, scope: str = "full") -> dict[str, Any]:
    """Read the live settings the baseline covers.

    The workflow scope never calls an endpoint that needs Administration: read,
    and records what it did not read as UNREADABLE.
    """
    status, info = call("GET", f"repos/{repo}", None)
    if status != 200 or not isinstance(info, dict):
        raise RuntimeError(f"cannot read repos/{repo}: HTTP {status}")
    live: dict[str, Any] = {"general": info, "security": {}, "actions": {}, "rulesets": {}}
    analysis = info.get("security_and_analysis") or {}
    for key in ANALYSIS:
        state = (analysis.get(key) or {}).get("status")
        live["security"][key] = UNREADABLE if state is None else state == "enabled"
    if scope == "workflow":
        for key in (DEPENDABOT, "vulnerability_alerts", "private_vulnerability_reporting"):
            live["security"][key] = UNREADABLE
        live["actions"] = {key: UNREADABLE for key in ACTIONS_SOURCES}
        _rulesets(call, repo, live)
        return live
    live["actions"] = _actions(call, repo)
    # Dependabot security updates: the dedicated endpoint, then the summary in
    # security_and_analysis, else unreadable (#103).
    status, fixes = call("GET", f"repos/{repo}/automated-security-fixes", None)
    if status == 200 and isinstance(fixes, dict) and "enabled" in fixes:
        live["security"][DEPENDABOT] = bool(fixes["enabled"])
    else:
        state = (analysis.get(DEPENDABOT) or {}).get("status")
        live["security"][DEPENDABOT] = UNREADABLE if state is None else state == "enabled"
    status, _ = call("GET", f"repos/{repo}/vulnerability-alerts", None)
    live["security"]["vulnerability_alerts"] = {204: True, 404: False}.get(status, UNREADABLE)
    status, body = call("GET", f"repos/{repo}/private-vulnerability-reporting", None)
    live["security"]["private_vulnerability_reporting"] = (
        bool(body.get("enabled")) if status == 200 and isinstance(body, dict) else UNREADABLE)
    _rulesets(call, repo, live)
    return live


def _rulesets(call: Call, repo: str, live: dict[str, Any]) -> None:
    """Add each live ruleset; a key GitHub does not report is UNREADABLE."""
    status, listing = call("GET", f"repos/{repo}/rulesets", None)
    if status != 200 or not isinstance(listing, list):
        raise RuntimeError(f"cannot list rulesets: HTTP {status}")
    for item in listing:
        status, ruleset = call("GET", f"repos/{repo}/rulesets/{item['id']}", None)
        if status == 200 and isinstance(ruleset, dict):
            live["rulesets"][ruleset["name"]] = {
                "id": ruleset["id"],
                **{k: ruleset[k] if k in ruleset else UNREADABLE for k in RULESET_KEYS}}


def differences(baseline: dict[str, Any], live: dict[str, Any]) -> list[tuple[str, Any, Any]]:
    """(setting, expected, actual) for every setting that does not match."""
    found: list[tuple[str, Any, Any]] = []
    for key, expected in baseline["general"].items():
        actual = live["general"].get(key, UNREADABLE)
        if actual != expected:
            found.append((f"general.{key}", expected, actual))
    for group in ("security", "actions"):
        for key, expected in baseline[group].items():
            actual = live[group].get(key, UNREADABLE)
            if actual != expected:
                found.append((f"{group}.{key}", expected, actual))
    for ruleset in baseline["rulesets"]:
        current = live["rulesets"].get(ruleset["name"])
        if current is None:
            found.append((f"ruleset {ruleset['name']}", "present", "missing"))
            continue
        for key in RULESET_KEYS:
            want, have = ruleset[key], current.get(key)
            if key == "rules" and have != UNREADABLE:
                want, have = _normal_rules(want), _normal_rules(have or [])
            if want != have:
                found.append((f"ruleset {ruleset['name']}.{key}", want, have))
    return found


def planned_calls(baseline: dict[str, Any], live: dict[str, Any],
                  found: list[tuple[str, Any, Any]]) -> list[tuple[str, str, Any]]:
    """The API calls that bring the live settings to the baseline, in a safe order."""
    repo = baseline["repository"]
    changed = {setting for setting, _, _ in found}
    calls: list[tuple[str, str, Any]] = []
    security = baseline["security"]
    # Dependabot security updates need vulnerability alerts: enable alerts
    # first, and disable the updates first.
    alerts: list[tuple[str, str, Any]] = [
        ("PUT" if security.get("vulnerability_alerts") else "DELETE",
         f"repos/{repo}/vulnerability-alerts", None)
    ] if "security.vulnerability_alerts" in changed else []
    fixes: list[tuple[str, str, Any]] = [
        ("PUT" if security.get(DEPENDABOT) else "DELETE",
         f"repos/{repo}/automated-security-fixes", None)
    ] if f"security.{DEPENDABOT}" in changed else []
    calls += alerts + fixes if security.get(DEPENDABOT) else fixes + alerts
    general = {key: value for key, value in baseline["general"].items()
               if f"general.{key}" in changed and key != "default_branch"}
    analysis = {key: {"status": "enabled" if security[key] else "disabled"}
                for key in ANALYSIS if f"security.{key}" in changed and key in security}
    if general or analysis:
        payload: dict[str, Any] = dict(general)
        if analysis:
            payload["security_and_analysis"] = analysis
        calls.append(("PATCH", f"repos/{repo}", payload))
    if "security.private_vulnerability_reporting" in changed:
        method = "PUT" if security["private_vulnerability_reporting"] else "DELETE"
        calls.append((method, f"repos/{repo}/private-vulnerability-reporting", None))
    for ruleset in baseline["rulesets"]:
        if any(s.startswith(f"ruleset {ruleset['name']}") for s in changed):
            current = live["rulesets"].get(ruleset["name"])
            if current is None:
                calls.append(("POST", f"repos/{repo}/rulesets", ruleset))
            else:
                calls.append(("PUT", f"repos/{repo}/rulesets/{current['id']}", ruleset))
    return calls


def write_evidence(directory: Path, record: dict[str, Any]) -> Path:
    directory.mkdir(parents=True, exist_ok=True)
    stamp = record["checked_at"].replace(":", "").replace("-", "")
    path = directory / f"repository-settings-{stamp}.json"
    path.write_text(json.dumps(record, indent=2, sort_keys=True) + "\n", encoding="utf-8")
    return path


def split_unread(found: list[tuple[str, Any, Any]]) -> tuple[list[tuple[str, Any, Any]], list[str]]:
    """The workflow scope: (differences in what was read, settings not checked)."""
    unread = [setting for setting, _, actual in found if actual == UNREADABLE]
    return [item for item in found if item[2] != UNREADABLE], unread


def markdown_summary(repo: str, found: list[tuple[str, Any, Any]], unread: list[str]) -> str:
    """A short Markdown summary of a workflow-scope check, for a job summary."""
    lines = ["## Repository settings drift", "",
             f"- Repository: `{repo}`",
             "- Token scope: workflow (contents: read); what it cannot read is not checked",
             "- Result: " + ("**DRIFT**" if found else "**PARTIAL** (no drift in what was read)"
                             if unread else "**MATCH**"), ""]
    if found:
        lines += ["### Differences", ""]
        lines += [f"- `{s}`: expected `{json.dumps(e)}`, live `{json.dumps(a)}`" for s, e, a in found]
        lines.append("")
    if unread:
        lines += ["### Not checked", "",
                  "Not readable with this token: neither a match nor a failure. "
                  "`python tools/repository_settings.py --verify` with the maintainer's "
                  "authentication checks them.", ""]
        lines += [f"- `{setting}`" for setting in unread]
        lines.append("")
    return "\n".join(lines)


def run(mode: str, call: Call = gh_call, baseline_text: str | None = None,
        evidence: Path | None = None, now: datetime | None = None,
        attempts: int = ATTEMPTS, pause: float = PAUSE,
        wait: Callable[[float], None] = time.sleep, scope: str = "full",
        summary: Path | None = None) -> tuple[int, list[str]]:
    """Run one mode; return (exit status, output lines).

    The workflow scope works only with verify, without evidence.
    """
    if scope not in TOKEN_SCOPES:
        return 1, [f"unknown token scope: {scope}"]
    if scope == "workflow" and (mode != "verify" or evidence is not None):
        return 1, ["--token-scope workflow works only with --verify, without --evidence"]
    text = baseline_text if baseline_text is not None else BASELINE.read_text(encoding="utf-8")
    baseline, problems = load_baseline(text)
    if problems:
        return 1, problems
    repo = baseline["repository"]
    out: list[str] = []
    live = snapshot(call, repo, scope)
    found = differences(baseline, live)
    if scope == "workflow":
        found, unread = split_unread(found)
        out += [f"differs: {s}: expected {json.dumps(e)}, live {json.dumps(a)}"
                for s, e, a in found]
        out += [f"not checked: {setting}: not readable with this token" for setting in unread]
        out.append(f"{len(found)} setting(s) differ from the baseline" if found else
                   f"no drift in what this token can read; {len(unread)} setting(s) not checked"
                   if unread else "settings match the baseline")
        if summary is not None:
            with summary.open("a", encoding="utf-8") as handle:
                handle.write(markdown_summary(repo, found, unread) + "\n")
        return (1 if found else 0), out
    calls = planned_calls(baseline, live, found)
    for setting, expected, actual in found:
        out.append(f"differs: {setting}: expected {json.dumps(expected)}, live {json.dumps(actual)}")
    if mode == "preview":
        out += [f"would call: {method} {endpoint}" for method, endpoint, _ in calls]
    if mode == "apply":
        for method, endpoint, payload in calls:
            status, body = call(method, endpoint, payload)
            out.append(f"called: {method} {endpoint} -> HTTP {status}")
            if status >= 300:
                out.append(f"  failed: {body}")
        for attempt in range(1, attempts + 1):
            live = snapshot(call, repo)
            found = differences(baseline, live)
            if not found or attempt == attempts:
                break
            out.append(f"re-read {attempt} of {attempts}: {len(found)} setting(s) still "
                       f"differ; waiting {pause:g} s")
            wait(pause)
        out.append(f"verified with {attempt} read(s)")
        out += [f"still differs: {s}: expected {json.dumps(e)}, live {json.dumps(a)}"
                for s, e, a in found]
    out += [f"not applied: {s}: set it in {ACTIONS_PAGE}"
            for s, _, _ in found if s.startswith("actions.") and mode != "verify"]
    status = 1 if (found and mode in ("apply", "verify")) else 0
    out.append("settings match the baseline" if not found else
               f"{len(found)} setting(s) differ from the baseline")
    if evidence is not None:
        moment = (now or datetime.now(timezone.utc)).strftime("%Y-%m-%dT%H:%M:%SZ")
        record = {
            "checked_at": moment, "mode": mode, "repository": repo,
            "baseline_sha256": hashlib.sha256(text.encode("utf-8")).hexdigest(),
            "differences": [{"setting": s, "expected": e, "live": a} for s, e, a in found],
            "result": "match" if not found else "differs",
            "live": {"general": {k: live["general"].get(k) for k in baseline["general"]},
                     "security": live["security"], "actions": live["actions"],
                     "rulesets": live["rulesets"]},
        }
        out.append(f"evidence written to {write_evidence(evidence, record)}")
    return status, out


def main(argv: list[str] | None = None) -> int:
    parser = argparse.ArgumentParser(description=__doc__.splitlines()[0])
    mode = parser.add_mutually_exclusive_group()
    mode.add_argument("--preview", action="store_true", help="show differences (default)")
    mode.add_argument("--apply", action="store_true", help="apply the baseline, then verify")
    mode.add_argument("--verify", action="store_true", help="exit 1 on any difference")
    parser.add_argument("--evidence", type=Path, metavar="DIR", help="write a dated JSON record")
    parser.add_argument("--token-scope", choices=TOKEN_SCOPES, default="full",
                        help="workflow: with --verify, compare only what a workflow token with "
                             "contents: read can read and list the rest as not checked")
    parser.add_argument("--summary", type=Path, metavar="FILE",
                        help="with --token-scope workflow, append a Markdown summary to FILE")
    args = parser.parse_args(argv)
    selected = "apply" if args.apply else "verify" if args.verify else "preview"
    if args.token_scope == "workflow" and (selected != "verify" or args.evidence):
        parser.error("--token-scope workflow requires --verify and takes no --evidence")
    if args.summary and args.token_scope != "workflow":
        parser.error("--summary requires --token-scope workflow")
    try:
        status, out = run(selected, evidence=args.evidence, scope=args.token_scope,
                          summary=args.summary)
    except RuntimeError as exc:
        print(f"error: {exc}")
        return 1
    print("\n".join(out))
    return status


if __name__ == "__main__":
    sys.exit(main())

# Maintenance audit

Before each release candidate is frozen, audit the repository's tracking
state against evidence: merge commits, CI runs and final-head reviews, not
titles, labels or ticked boxes. Run it once per release, before step 1 of
[RELEASING.md](../RELEASING.md#1-freeze-and-identify-the-candidate) (#211).

Part of the audit is automated and read-only. The rest needs judgement and is
done by hand. Record each run at the end of this document.

## Rules

- The audit observes and reports. It never merges a pull request, changes a
  repository setting, deletes a branch or publishes a release.
- Never rewrite accurate history or someone else's words. Correct a stale
  note of your own, or add a dated note under it.
- Leave an ambiguous item as it is, and report it as unresolved.
- Fix each finding, or accept it explicitly with a reason in the run record.

## Automated checks

| Check | Tool | Where it runs |
|---|---|---|
| Open issues: assignee, one priority label, open milestone, schedule and dependency lines | `tools/issue_triage.py` | Issue-triage workflow, on issue and milestone events and weekly |
| Closed issues of open milestones: closure reason, ticked acceptance criteria, closing evidence | `tools/maintenance_audit.py` | Same workflow, second step |
| Open issues: every box ticked but still open, closed dependency not marked met, stale `blocked` label, priority prefix in the title, broken links to issues, pull requests or files on `main` | `tools/maintenance_audit.py` | Same workflow, second step |
| Review threads: unresolved on a merged or closed pull request, outdated without a reply on an open one | `tools/maintenance_audit.py` | Same workflow, second step; needs the workflow token |
| Tracked documents: references to other repositories, your name or login, third-person wording about you | `tools/wording_scope.py` | Static gate, check 31 |

To run the audit for a candidate, dispatch the issue-triage workflow on the
release branch and run the static gate on the candidate:

```bash
python3 tools/vba_lint.py --wiki-root <pinned wiki checkout>
```

The workflow log lists what was examined. It says so when review threads
or file links were not examined.

## Manual checks

1. **Acceptance criteria.** For each issue closed since the last run, read
   each ticked criterion against the merge commit, the CI run and the
   final-head review. Untick what does not hold, and reopen the issue if work
   remains.
2. **Comments and reviews.** Check that closing comments and review replies
   name the commit SHA that actually fixed the finding, and that they still
   describe the merged code.
3. **Duplicates and deferrals.** Compare open issues with each other and with
   recently closed ones. Tell duplicates apart from deferred or rejected work,
   and make the relation explicit with a link.
4. **Dependencies.** For each open issue, check that its prerequisite lines
   and any `blocked` label match the state of the issues they name.
5. **Notifications.** Read your GitHub notifications for mentions, review
   requests and security alerts. They are personal, so no workflow can read
   them.

## Coverage report

Record each run as a short section in [Recorded runs](#recorded-runs):

- the date, the release branch and its commit, and the workflow run;
- the counts examined: open issues, closed issues of open milestones, pull
  requests and tracked documents;
- the changes made, each with a link: issues edited, reopened or closed, and
  threads resolved;
- notifications still pending;
- findings left unresolved, each with the reason it was accepted;
- what was not examined, and why.

## Recorded runs

### 2026-12-12 — first run

- **Branch:** `release/v1.5.0` at `6a07a6a`.
- **Automated checks:** [issue-triage run 48976804762](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/actions/runs/48976804762):
  `issue_triage.py` and `maintenance_audit.py` both reported no finding.
  Check 31 reported no finding.
- **Examined:**
  - 15 open issues;
  - 3 closed issues of the open v1.5.0 milestone (#42, #213, #216);
  - 133 pull requests, none open, with their review threads;
  - every tracked documentation, configuration and template file.
- **Manual checks:**
  1. #216 and #42 were verified criterion by criterion when they were
     closed, on 2026-12-10 against #220 (`571c683`) and on 2026-12-11 against
     #221 and #222 (`ca76c6d`). #213's resolution section maps each finding to its outcome
     in #214 (`58da08b`); it was not re-verified line by line in this run.
  2. The closing comments of #42 and #216, and #213's resolution section,
     name the fixing pull requests and commits.
  3. No duplicates among the 15 open issues. #43, #87 and #88 all concern
     release trust, but cover different deliverables: signing and
     attestation, building the workbook under test, and drafting releases
     from tags.
  4. The prerequisite lines of #37, #38, #39, #40 and #48 record #42 as met
     (updated on 2026-12-11). No issue carries a `blocked` label.
  5. Notifications: not examined in this run; they are read by hand outside
     the repository.
- **Changes:** none needed.
- **Unresolved:** none. Before the allowlist existed, check 31 found 62 uses
  across 19 files; all were reviewed and allowlisted with reasons (#224).
- **Observed outside the audit's scope:** the Pull request milestones
  workflow fails at start-up on pull request events (seen since 2026-12-04).
  It is a CI fault, not tracking state, and is left for its own issue.
- **Not examined:** notifications (see above).

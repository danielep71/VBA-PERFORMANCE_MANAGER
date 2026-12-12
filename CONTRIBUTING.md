<div align="center">

# 🤝 Contributing to VBA Performance Manager

### Benchmark-grade timing, measurement, and Excel execution control

[![Contributions](https://img.shields.io/badge/Contributions-Welcome-2ea44f?style=flat-square)](#ways-to-contribute)
[![Conduct](https://img.shields.io/badge/Conduct-Required-6f42c1?style=flat-square)](CODE_OF_CONDUCT.md)
[![Security](https://img.shields.io/badge/Security-Private_reporting-d73a49?style=flat-square)](SECURITY.md)
[![Workflow](https://img.shields.io/badge/Workflow-Source--first-0969da?style=flat-square)](#source-first-vba)
[![License](https://img.shields.io/badge/License-Apache_2.0-217346?style=flat-square)](LICENSE)

<br>

**Focused scope · Reviewable source · Reproducible evidence · Honest limitations**

<br>

[Start here](#start-here)
&nbsp;·&nbsp;
[Workflow](#development-workflow)
&nbsp;·&nbsp;
[VBA rules](#source-first-vba)
&nbsp;·&nbsp;
[Validation](#validation-and-evidence)
&nbsp;·&nbsp;
[Pull requests](#pull-requests)

</div>

---

Thank you for helping improve **VBA Performance Manager**.

Contributions are welcome when they strengthen correctness, clarity,
maintainability, compatibility, documentation, tests, or reproducibility. The
standard is not simply that a change works once: another person must be able to
review it, reproduce the evidence, and understand its operational boundaries.

Participation is governed by the [Code of Conduct](CODE_OF_CONDUCT.md).
Report suspected vulnerabilities privately under [SECURITY.md](SECURITY.md);
never disclose sensitive details in a public issue or pull request.

---

<a id="start-here"></a>

## 🧭 Start here

Before opening work:

1. Read the README, this guide, the [Code of Conduct](CODE_OF_CONDUCT.md),
   [Security Policy](SECURITY.md), and [CHANGELOG.md](CHANGELOG.md).
2. Search open and closed issues and pull requests for related work.
3. Open an issue before a non-trivial feature, public-API change, dependency,
   architectural change, compatibility break, or broad refactor.
4. Agree the observable contract and validation approach before implementation.
5. Keep credentials, personal/client data, proprietary workbooks, and restricted
   reference material out of the repository.

Small documentation corrections and narrowly obvious fixes may go directly to a
focused pull request.

> [!IMPORTANT]
> A benchmark result without sample classification, environment, timing method,
> and baseline is not reproducible evidence. Preserve measurement failures and
> exclusions instead of folding them into successful samples.

---

<a id="ways-to-contribute"></a>

## 🌱 Ways to contribute

| Contribution | Good first action |
|---|---|
| 🐛 Reproducible defect | Open an issue with minimal inputs, expected behavior, observed behavior, and environment. |
| ✨ Feature or API change | Open an issue describing users, contract, alternatives, compatibility, and validation. |
| 🧪 Tests or reference evidence | Explain provenance, independence, precision, coverage, and expected failure detection. |
| 📖 Documentation | Identify the affected behavior and keep examples executable and current. |
| ⚙️ Repository/tooling | Explain developer impact, failure behavior, portability, and maintenance cost. |
| 🔐 Security concern | Follow [SECURITY.md](SECURITY.md); do not open a public report. |
| 💬 Usage question | Read the [Wiki FAQ](https://github.com/danielep71/vba-performance_manager/wiki/FAQ); report a reproducible defect with the Bug report form, without sensitive data. Discussions are not enabled. |

A proposal may be adapted, deferred, or declined when it is out of scope,
duplicates an existing capability, weakens a contract, or creates maintenance
cost disproportionate to its benefit.

---

## 📁 Repository model

This is a **source-first measurement library**. The Git diff, not an opaque workbook, is
the review artifact.

| Location | Purpose |
|---|---|
| `src/classes/` | Authoritative performance-manager class source |
| `src/modules/` | Authoritative support modules |
| `test/` | Regression harness |
| `demo/` | Demo builders and usage examples |
| `tools/` | Static gate, release provenance and state, governance as code, and local Excel runners |
| `docs/` and wiki | Contracts, architecture, and usage guidance |

The README and current tree are authoritative if a listed optional directory is
not present.

---

<a id="development-workflow"></a>

## 🌿 Development workflow

1. Fork or clone the repository and start from the active release branch,
   `release/vX.Y.Z` (currently `release/v1.4.1`), not from `main`.
2. Create a short, focused branch named as in
   [Maintainer workflow](#maintainer-workflow), such as
   `fix/<issue>-<slug>`, `test/<issue>-<slug>` or `docs/<slug>`.
3. Reproduce the existing behavior before changing it.
4. Define the intended contract, affected callers, compatibility impact, and
   evidence plan.
5. Make the smallest coherent source change; do not mix unrelated formatting,
   refactoring, generated files, or cleanup.
6. Compile and run the relevant static, regression, host, and manual checks.
7. Re-export changed VBA components and review the complete text/binary
   diff. `tools/Export-PerformanceManager-VBA.cmd` exports a workbook's
   components to a new directory outside the checkout for comparison.
8. Update documentation and release notes required by the change.
9. Push the branch and open a pull request against the active release branch
   with evidence and limitations.

Every change, including the maintainer's, reaches the release branch through a
pull request; `main` accepts changes only through a pull request.

### Maintainer workflow

Planning lives in GitHub issues and milestones, not in repository documents.

- **Issue metadata.** Every open issue has:
  - `danielep71` among its assignees;
  - exactly one priority label (`P1`, `P2` or `P3`);
  - an open milestone;
  - a `## Dependencies` section listing `None`, `#` references or
    `External condition:` lines;
  - a `## Schedule` with a `- Target date: YYYY-MM-DD` line (optionally
    preceded by a `- Start date:` that is not later) on or before the
    milestone's due date.

  The issue-triage workflow (`tools/issue_triage.py`) audits every open issue
  for these, and `tools/maintenance_audit.py` checks closed issues, open
  issues and review threads against their evidence (#211). The issue forms set the assignee and a default priority and ask
  for the dependencies and target date; the maintainer sets the milestone
  during triage.
- **Release branch.** Work for the next release happens on one branch,
  `release/vX.Y.Z`.
- **Topic branches.** Each change goes on a topic branch (`fix/<issue>-<slug>`,
  `test/<issue>-<slug>`, `ci/<issue>-<slug>` or `docs/<slug>`) and reaches the
  release branch through its own pull request.
- **Merges to `main`.** These happen only at the maintainer's request, through
  an "Align main with release/vX.Y.Z" pull request. The `Protect main` ruleset
  requires a pull request; squash merge is the project's convention. The
  release branch is then recreated from the new `main`.
- **Excel boundary.** A change to executable VBA reaches `main` only after an
  Excel run on its exact SHA. If such a change is ready but unrun when `main`
  is aligned, it is withdrawn by one commit for the merge and restored on the
  recreated branch.
- **Evidence.** Each issue closes with a comment that records the commit, the
  checks actually run and their results. Each release keeps a short evidence
  record in `docs/releases/vX.Y.Z/EVIDENCE.md`; see
  [RELEASING.md](RELEASING.md#-evidence-record).

### Commit discipline

Write imperative, specific subjects, normally in this form:

```text
fix: preserve formulas during write-back
feat: add explicit tail calculation
test: cover cleanup after initialization failure
docs: clarify supported Office environments
chore: harden repository validation
```

Keep commits reviewable. Reference the issue when one exists. Do not include
secrets, private links, generated attribution boilerplate, or unverifiable test
claims in commit messages.

---

<a id="source-first-vba"></a>

## 📦 Source-first VBA

Exported source is authoritative.

- Use `Option Explicit`.
- Preserve the repository's VBE export metadata, module names, encoding, and
  line-ending policy.
- Match `.bas`, `.cls`, and `.frm` filenames to their component identity.
- Keep every required `.frm` / `.frx` pair together; treat `.frx` as binary.
- Do not edit a binary form resource as text.
- Do not use a workbook or add-in as the only record of a code change.
- Do not commit Office lock files, recovery copies, local exports, test output,
  or generated binaries unless the repository explicitly designates them as
  source.
- Qualify workbook, worksheet, range, and application references.
- Avoid implicit active-workbook, active-sheet, selection, and default-member
  dependencies.
- Keep `On Error Resume Next` scopes narrow and intentional.
- Preserve useful diagnostic context and clean up on success and failure.
- Avoid new references, APIs, dependencies, or platform assumptions until their
  support and deployment impact is agreed.

### Public contracts and compatibility

Treat documented procedures, functions, classes, enums, parameters, defaults,
return values, errors, side effects, workbook formats, and supported platforms
as contracts.

A contract-changing contribution must:

1. identify affected callers and migration needs;
2. explain what changes and what remains unchanged;
3. add or update regression coverage;
4. update user-facing documentation and examples; and
5. state whether the release impact is patch, minor, or major.

Do not make an internal helper public merely to simplify a test. Use an explicit
test seam where the project supports one.

### Excel state ownership

Assume these surfaces belong to the caller or host unless the project explicitly
owns them:

```text
Application.Calculation
Application.EnableEvents
Application.ScreenUpdating
Application.DisplayAlerts
Application.StatusBar
active workbook / worksheet / selection
window styles, shortcuts, timers, names, links, connections, and shapes
```

Capture state before changing it. Restore only state the component successfully
changed and still owns. Cleanup must not conceal the original failure.

---

## 🧩 Project engineering contract

| Area | Required behavior |
|---|---|
| **Timing session** | Bind a session to one backend and preserve its counter-frequency and rollover semantics. |
| **Measurement validity** | Keep retained, excluded, failed, warm-up, and baseline samples distinguishable; never report a failed measurement as zero duration. |
| **Statistics** | Document sample population, percentile convention, dispersion, baseline subtraction, and units. |
| **Excel state** | Acquire and release application-state ownership transactionally; overlapping managers must not restore state prematurely. |
| **Strict mode** | Preserve the documented distinction between fail-soft status and raised errors. |
| **Performance claims** | Include representative workload, warm-up, timing method, sample size, dispersion, baseline, and environment. |

---

<a id="validation-and-evidence"></a>

## 🧪 Validation and evidence

Validation must be proportional to risk and reproducible from the exact source
under review.

- Compile the complete VBA project.
- Run the repository's full regression/certification harness and relevant focused checks.
- Run the static gate locally and confirm the hosted **Static checks** workflow passes.
- Write documentation to its reader. The static gate fails on links or
  `owner/repo#N` references into other repositories, and on the maintainer's
  name, login or third-person wording such as "the maintainer", unless
  `tools/wording-allowlist.json` lists the use with a reason.
- Exercise changed timing backends, rollover/backwards-clock paths, sample classification, strict-mode behavior, and cleanup.
- For Excel-state changes, test overlapping instances, partial failure, and restoration on success and error.
- Record exact commit, Excel/Windows/Office bitness, backend, timer-resolution state, verdict, skips, and cleanup.

Treat cleanup and session-release failures as test failures. Validate statistics against an independent calculation where formulas or percentile behavior change, and test both ordinary and degenerate sample sets.

### Local commands

The static gate (its checks are listed in `tools/gate_checks.py`) needs the
repository's tags and the wiki revision pinned in `tools/release-state.json`.
Prepare the wiki into a new directory outside the checkout:

```bash
git fetch --tags
python3 tools/release_state.py --fetch-wiki --wiki-root <new directory outside the checkout>
python3 tools/vba_lint.py --wiki-root <same directory> --json vba-lint-results.json
git diff --check
```

For changes under `tools/` or `.github/`, also run what the Static checks
workflow runs, after installing the hash-locked `tools/requirements-ci.txt` and
`tools/requirements-quality.txt` (actionlint is installed separately):

```bash
python3 -m unittest discover -s tools -p "test_*.py"
ruff check tools
mypy
actionlint
```

Changes to the PowerShell Excel tools also run `tools/Test-ExcelRunnerVerdicts.ps1`
and `tools/Test-LocalExcelTools.ps1`, which need PowerShell but not Excel.

For executable VBA, run the full regression suite in desktop Excel on
Windows from a clean checkout of the exact commit. Double-click
`tools/Certify-PerformanceManager.cmd`, or run the local runner directly:

```powershell
powershell -ExecutionPolicy Bypass -File tools\Invoke-ExcelRegression.ps1 `
    -ExpectedSha <full commit SHA> -AllowVbomAccess -OutDir <folder outside the checkout>
```

Windows blocks unsigned scripts by default, hence `-ExecutionPolicy Bypass`.
[Local Excel tools](docs/LOCAL_EXCEL_TOOLS.md) describes every launcher and
what its evidence proves.

### Evidence principles

- Test the behavior, not only the implementation path.
- Add a permanent regression for every corrected defect.
- Include ordinary, boundary, invalid-input, error, and cleanup paths.
- Use an independent source for expected numerical results.
- State skips and unavailable environments explicitly; a skipped check is not a
  pass.
- Do not claim compatibility, accuracy, performance, or certification beyond
  what was actually observed.
- Treat cleanup failures and incomplete runs as failures.
- Never generate expected values with the implementation under test.

### Suggested evidence block

```text
Source
------
Commit / tag:
Files or components changed:

Environment
-----------
Excel:
Office bitness:
Operating system:
Locale / date system:
Deployment or host:

Checks
------
Compile:
Static checks:
Focused tests:
Full regression:
Manual / UI / platform checks:
Cleanup:

Evidence
--------
Independent reference and version:
Inputs / workload:
Tolerance or acceptance rule:
Expected:
Observed:
Worst discrepancy / dispersion:

Limitations
-----------
Skipped or unverified:
Follow-up:
```

Remove non-applicable fields, but do not omit a material limitation.

---

## 📖 Documentation and release notes

Installation or packaging changes must keep [INSTALLATION.md](INSTALLATION.md) current. Release preparation must follow [RELEASING.md](RELEASING.md).

Update the README, relevant wiki/contract material, examples, and the `[Unreleased]` section of `CHANGELOG.md` when behavior changes.

Documentation must say:

- what users can rely on;
- inputs, outputs, defaults, side effects, and failure behavior;
- supported and untested environments;
- installation or migration steps;
- numerical or platform assumptions; and
- any known limitation introduced or exposed by the change.

Do not edit a released version or tag merely to describe unreleased work. Release
numbers, artifacts, hashes, and dates belong to the repository's release
workflow.

---

## 🔐 Security, privacy, and provenance

- Follow [SECURITY.md](SECURITY.md) for vulnerability reports.
- Use synthetic, anonymized, or explicitly redistributable examples and data.
- Remove names, email addresses, account identifiers, workbook properties,
  document metadata, credentials, tokens, private URLs, and machine-specific
  paths.
- Verify the license and redistribution rights of copied code, formulas,
  reference tables, images, and generated material.
- Cite material algorithms and external reference data precisely enough for a
  reviewer to verify them.
- You remain responsible for the correctness, licensing, security, and
  reviewability of tool-assisted contributions.

---

<a id="pull-requests"></a>

## 🚀 Pull requests

A pull request should answer:

```text
What problem does this solve?
What observable contract changes?
What remains compatible?
How was it validated from this exact source?
What evidence is independent?
What remains unverified?
```

### Checklist

```text
[ ] Scope is focused and the related issue is linked
[ ] Public API, compatibility, and release impact are assessed
[ ] Exported VBA source and required binary companions are synchronized
[ ] Relevant compile, static, regression, and manual checks are recorded
[ ] Numerical/performance evidence is independent and reproducible where relevant
[ ] Error, boundary, recovery, and cleanup paths are covered
[ ] Caller-owned Excel state and platform/bitness concerns are addressed
[ ] README, contracts, examples, and release notes are updated
[ ] No confidential, restricted, generated, or accidental binary content is added
[ ] Unverified environments and skipped checks are stated plainly
[ ] Final diff contains no unrelated formatting or local artifacts
```

Reviews may request changes to scope, tests, contracts, compatibility,
documentation, or evidence. Discussion must remain technical and respectful
under the [Code of Conduct](CODE_OF_CONDUCT.md).

---

## 🤝 Review and maintainer decisions

Reviewers evaluate correctness, safety, maintainability, compatibility,
evidence, documentation, and fit with the project's direction. Approval of an
idea does not guarantee acceptance of every implementation detail.

The maintainer may edit, squash, defer, or decline a contribution to protect the
coherence and supportability of the project. Contributors will be credited
through Git history and release notes where appropriate.

---

## 📄 Licensing

By contributing, you agree that your contribution is licensed under the
repository's [Apache License, Version 2.0](LICENSE), as described in its
section 5. You must have the right to submit every
part of the contribution, including code, tests, data, images, and generated
material.

---

## 👤 Maintainer

Maintained by **Daniele Penza**.

For ordinary contributions, use GitHub issues and pull requests. For sensitive
security matters, use the private channel in [SECURITY.md](SECURITY.md).

---

### Contribution principle

> Make the contract explicit, keep the diff focused, and leave evidence another
> person can reproduce.

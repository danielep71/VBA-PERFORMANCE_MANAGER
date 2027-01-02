# 🚀 VBA Performance Manager Release Guide

[![Release model: exact source](https://img.shields.io/badge/release-exact%20source-0969da)](#release-invariants)
[![Versioning: SemVer](https://img.shields.io/badge/versioning-SemVer-3f4551)](#versioning)
[![Evidence: required](https://img.shields.io/badge/evidence-required-success)](#evidence-record)
[![Security policy](https://img.shields.io/badge/security-policy-success)](SECURITY.md)
[![License: Apache 2.0](https://img.shields.io/badge/license-Apache_2.0-yellow.svg)](LICENSE)

This maintainer guide turns a reviewed commit into a traceable VBA Performance Manager release. Source identity, validation, packaging, provenance, and publication must describe the same candidate.

> [!IMPORTANT]
> A release is invalid if the packaged workbook cannot be tied to the exact tagged source or if `tools/release_provenance.py` does not exit 0 on the exact tag.

## 🧭 Release profile

| Property | Requirement |
| --- | --- |
| Project maturity | Versioned library with hash-verified, manually packaged workbook releases |
| Version source | [VERSION](VERSION) |
| Version scheme | Semantic Versioning |
| Tag format | Lower-case `vX.Y.Z` matching `VERSION` |
| Changelog | [CHANGELOG.md](CHANGELOG.md) |
| Installation contract | [INSTALLATION.md](INSTALLATION.md) |
| Vulnerability handling | [SECURITY.md](SECURITY.md) |
| License | [Apache 2.0](LICENSE) with [NOTICE](NOTICE) |

<a id="release-invariants"></a>
## 🔒 Release invariants

A release is valid only when all of these statements are true:

1. The candidate is identified by its full SHA and is reachable from protected `main`.
2. Release scope is frozen; unrelated work is deferred.
3. `VERSION`, changelog, source headers, package metadata, and documentation agree.
4. Static checks pass on the exact candidate.
5. VBA compiles and project-specific certification passes on that candidate.
6. Every binary artifact is built from that candidate, then tested as packaged.
7. Hashes and evidence bind artifacts to the candidate and tool environment.
8. The annotated lower-case tag points to the certified commit.
9. The GitHub Release uses that tag and the reviewed notes and assets.
10. Post-publication checks confirm that a new user can retrieve and validate it.

If an invariant is false, stop and repair the candidate. Never compensate by editing an already-tested artifact manually.

## 🗂️ Authority map

| Concern | Authoritative record |
| --- | --- |
| Current project version | `VERSION` |
| User-visible changes | `CHANGELOG.md` |
| Released source identity | Annotated Git tag and full commit SHA |
| Supported installation | `INSTALLATION.md` |
| Published binaries | GitHub Release assets |
| Integrity | SHA-256 hashes recorded with the release |
| Validation | Evidence record retained for the candidate |
| Vulnerability disclosure | `SECURITY.md` |

<a id="versioning"></a>
## 🧮 Versioning

Use `MAJOR.MINOR.PATCH` without a leading `v` inside `VERSION`.

- **MAJOR**: incompatible public API, behavior, file-format, or migration change.
- **MINOR**: backward-compatible capability.
- **PATCH**: backward-compatible correction or package/documentation fix included in the release.
- Do not use pre-release identifiers. `tools/release_provenance.py` accepts a
  version such as `1.4.1-rc.1`, but the static gate requires `VERSION`, every
  changelog release heading and every release tag to be plain `X.Y.Z` /
  `vX.Y.Z`. Use one only after `tools/release_state.py` and
  `tools/readme_facts.py` accept it.

The Git tag adds the lower-case prefix: version `1.2.3` becomes annotated tag `v1.2.3`. Do not use upper-case `V`, moving tags, or a tag that differs from `VERSION`.

## ✅ Readiness review

- The class and time-waster module match the installation manifest.
- The package build starts from a clean workbook and the exact candidate export set.
- Every planned item is merged or explicitly deferred.
- Compatibility and migration consequences are understood.
- Security-sensitive work has completed private handling where necessary.
- The working tree and exported VBA sources are reproducible.
- Maintainers and required reviewers are available.
- The [maintenance audit](docs/MAINTENANCE_AUDIT.md) has run on the release
  branch, and its run is recorded with each finding fixed or accepted.

`tools/release_provenance.py` is the repository-specific provenance gate. It runs after tagging, in step 9, and fails before producing anything when its inputs are incomplete or inconsistent.

It hashes the required and optional sources that `tools/source-roles.json` names, and checks that manifest against the tag too. The source inventory is not a separate asset: `python tools/source_inventory.py --output source-inventory.json` at the tag regenerates it, and the provenance manifest records the generator and the role manifest's digest.

## 1. Freeze and identify the candidate

1. Update refs. Release work already lives on `release/vX.Y.Z`, which is
   recreated from `main` after each alignment (see
   [CONTRIBUTING.md](CONTRIBUTING.md#maintainer-workflow)).
2. Freeze that branch: merge or explicitly defer every planned item and stop
   feature work. The candidate reaches `main` through the final
   "Align main with release/vX.Y.Z" pull request (step 8).
3. Record the base and candidate full commit SHAs.
4. Review the complete diff from the previous release tag.
5. Confirm that generated and binary changes are intentional.

```bash
git fetch --tags --prune
git rev-parse HEAD
git status --short
git diff --stat <previous-tag>...HEAD
```

A dirty tree, unknown generated file, or unreviewed binary delta is blocking.

## 2. Synchronize version surfaces

Update every applicable surface in one reviewable change:

- `VERSION`
- `CHANGELOG.md`
- `src/classes/cPerformanceManager.cls`
- `src/modules/M_cPM_TIMEWASTERS.bas`
- `src/modules/M_cPM_NATIVE_TIMING.bas`
- `src/modules/M_cPM_STATISTICS.bas`
- `src/modules/M_cPM_MEASUREMENT.bas`
- `src/modules/M_cPM_REPORTING.bas`
- test and demo version stamps
- README release examples, and the README facts blocks rendered by
  `python3 tools/readme_facts.py --write` (the Version badge follows `VERSION`)
- `INSTALLATION.md`'s current published package and release date

Search for the prior version and retain only intentional historical references. Never rewrite historical changelog sections or immutable evidence.

### Release-state claims and the wiki pin

The candidate itself must carry the claims that the new tag will make true,
because the static gate compares them with the highest local `vX.Y.Z` tag and
with the wiki revision pinned in `tools/release-state.json`. Follow
[Release-state consistency](docs/RELEASE_STATE.md) and update them in this
order:

1. Edit and publish the wiki first: Home's `Release` badge, Version History's
   `Current` badge and the `<!-- release-state -->` blocks on Home, Testing
   and Validation, and Version History name `vX.Y.Z`. When the required
   production source changed since the previous release (v1.5.0 adds
   `M_cPM_NATIVE_TIMING.bas`, #37, `M_cPM_STATISTICS.bas`, #39, and
   `M_cPM_MEASUREMENT.bas`, #38), also update the wiki's installation
   guidance in the same edit: Installation and Import's required-file table,
   badge and import steps, and Home's start list, repository map and import
   warning. v1.5.0 also moves `cPM_Report_WriteToRange` into the optional
   `M_cPM_REPORTING.bas` (#40): name it on Installation and Import's optional
   list and on Checkpoint and Reporting, which says where the procedure lives.
   Until the tag exists the wiki describes the published release.
2. Put the resulting full wiki commit in `tools/release-state.json`.
3. In the source, make README's latest-release note
   ("The latest tagged release is **vX.Y.Z**"), its
   "## vX.Y.Z — latest tagged release" heading and its `<!-- release-state -->`
   block name `vX.Y.Z`, and give the changelog its comparison links (step 3).

Until the tag exists, four checks fail by design: `release comparison links
form the tag chain`, `README current-release claims agree with tags`, `wiki
current-release badges agree with tags` and `current-status blocks agree with
release evidence`. Step 5 explains how to verify them before the tag is
published. Never bypass the gate, keep the old claims in the candidate, or pin
an obsolete wiki to make it pass.

## 3. Finalize the changelog

Move relevant entries from **Unreleased** into a dated `[MAJOR.MINOR.PATCH] - YYYY-MM-DD` section.

- Describe user-visible behavior, not commit mechanics.
- Use Added, Changed, Deprecated, Removed, Fixed, and Security where applicable.
- Link issues or pull requests when they improve traceability.
- Do not claim an artifact, platform, or guarantee that was not certified.
- Keep an empty Unreleased section for future work.
- Add `[X.Y.Z]: …/compare/v<previous>...vX.Y.Z` and move `[Unreleased]` to
  `…/compare/vX.Y.Z...main`. Both fail the gate until the tag exists (step 5).

## 4. Verify documentation and installation

- Follow [INSTALLATION.md](INSTALLATION.md) from a clean environment.
- Verify source paths, import order, module names, prerequisites, and upgrades.
- Confirm README examples use the supported API and current version.
- Check [CONTRIBUTING.md](CONTRIBUTING.md), [SECURITY.md](SECURITY.md), and license links.
- Remove stale commands and promises beyond the tested support matrix.

## 5. Run static gates

Run from a clean checkout of the candidate, with all tags fetched:

```bash
git fetch --tags
python3 tools/release_state.py --fetch-wiki --wiki-root <new directory outside the checkout>
python3 tools/vba_lint.py --wiki-root <same directory> --json vba-lint-results.json
python3 -m unittest discover -s tools -p "test_*.py"
git diff --check
```

- The gate's checks cover exported-source integrity, version stamps,
  relative Markdown links and anchors, and release state.
- External links are checked only by the **Link check** workflow, which runs
  weekly and never blocks a merge. Dispatch it manually for the candidate.
- Scan for credentials, generated noise, and unresolved release markers.

Before the tag exists, expect exactly the four release-state failures listed in
step 2. To verify them, create the annotated tag of step 9 locally on the
candidate, without pushing it, and rerun `tools/vba_lint.py`: every check
must pass. Delete the local tag again if the candidate then changes. The
hosted Static checks run on the candidate shows the same four failures until
the tag is pushed; rerun it afterwards.

Capture commands, tool versions, timestamps, check count and complete results, including `vba-lint-results.json`. Rerun affected gates after any change.

## 6. Certify in Excel

- Run **Debug → Compile VBAProject** on the exact candidate.
- Run `Run_cPerformanceManager_RegressionSuite`.
- On Windows, run the local runner from the clean candidate checkout. It
  performs the import, compile and regression run, and writes the
  v1.4.0-schema `result` record to keep as evidence:

  ```powershell
  powershell -ExecutionPolicy Bypass -File tools\Invoke-ExcelRegression.ps1 `
      -ExpectedSha <candidate SHA> -AllowVbomAccess -OutDir <folder outside the checkout>
  ```

  Windows blocks unsigned scripts by default, hence `-ExecutionPolicy Bypass`.
  `-OutDir` is mandatory and must lie outside the repository. The one-click
  alternative is `tools\Certify-PerformanceManager.cmd`; add
  `tools\Certify-MeasurementExamples.cmd` for the usage examples. See
  [Local Excel tools](docs/LOCAL_EXCEL_TOOLS.md).
- Exercise timing backends, nested scopes, error recovery, and Excel-state restoration.
- Record each Excel environment actually run, including Office bitness.
- A release may claim execution certification only for environments actually run.
- State retained source-compatibility paths separately from certified environments.

Certification rules:

- Use a clean workbook or documented clean fixture.
- Import only candidate files.
- Record Excel version, Windows version, and Office bitness.
- Test the advertised environment matrix.
- Treat warnings, repairs, or unexplained numerical deltas as failures.
- If code changes after certification, restart static and Excel validation.

### Historical decision — v1.4.0, 31 August 2026

v1.4.0 shipped with exact-SHA **64-bit-only certification** at
`a5390b4c6ca56ebbd87eca121b5167ee5dc09963`: 80 cases, 643 assertions,
0 failures, and 12 static checks. Real Office 32-bit certification was
transparently deferred to [#29](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/29).
The 32-bit source branches remain supported but execution-unverified. #29 is
contributor-dependent, not an unconditional release gate while no host is
available. This history does not certify any later candidate or additional host.

<a id="legacy-host-evidence"></a>

### Retained legacy-host evidence

v1.4.1 retains pre-VBA7 legacy 32-bit, VBA7 Win32 and VBA7 Win64 source
compatibility. No numeric oldest Office version is execution-certified and no
new Office 2010/VBA7 floor is imposed. Pre-VBA7 is best-effort and unverified;
retain its declarations and conditional paths. A static profile pass does not
certify a host, and a VBA7 Win32 run does not certify pre-VBA7.

A qualified contributor can provide evidence without requiring the maintainer
to obtain an older host. Use an isolated Windows desktop Excel environment
where macro/import policy permits the test; do not weaken ordinary workstation
policy. For each candidate and runtime family:

1. Record full source SHA, Excel product/version/build, VBA runtime family,
   Windows version and Office process bitness.
2. Freshly import the candidate's runtime and regression dependencies into a
   clean workbook and record a successful VBA compile. Call
   `tools\Invoke-ExcelRegression.ps1` directly: the double-click
   `Certify-*.cmd` launchers accept only a 64-bit run. Its `result` record
   includes `office_bitness`.
3. Run the full suite, including backend-2 native binding, unsigned conversion,
   rollover and applicable timing/lifecycle paths. Record cases, assertions,
   failures and completion/cleanup state. Retain the established JSON evidence
   schema; add runtime-family details in the accompanying evidence record.
4. Keep results separate for pre-VBA7, VBA7 Win32 and VBA7 Win64. Update claims
   only for the exact tested build and SHA. Report failures as an open support
   gap; never infer success from a different family or static checks.

#29 remains contributor-dependent v1.5.0 work, not an unconditional v1.4.1
gate. If no qualified legacy-host evidence exists, publish the limitation and
keep the retained branches. Any proposal to remove a family needs a separate
compatibility/versioning decision and appropriate release scope.

## 7. Build release artifacts

Planned outputs:

- `VBA-Performance-Manager-vX.Y.Z.zip`, the Release package, holding exactly
  `PERFORMANCE MANAGER.xlsm`, `LICENSE` and `NOTICE` at its root
- Source archive created by GitHub from the tag

The workbook is published only inside the package, so the Apache 2.0 licence
and attribution notice always travel with it. Releases up to and including
v1.4.0 published the bare workbook; their assets stay as published.

For each artifact:

1. Start from a clean build location.
2. Use only candidate-controlled inputs.
3. Preserve required form and resource companions.
4. Compile before saving.
5. Remove the metadata of the machine it was built on: no sensitivity
   label, no document category or content status, no print headers or
   footers. Build it in a folder outside any synced or managed location, so
   the workbook does not record the folder it was saved from. File > Info >
   Check for Issues > Inspect Document finds the properties and the headers
   and footers.
6. Exclude developer-only tests unless the artifact promises them.
7. Extract the package, reopen the extracted workbook, and run the packaged
   smoke or regression test.
8. Record filename, size, and SHA-256.
9. Never edit the artifact after hashing.

```powershell
Get-FileHash -Algorithm SHA256 .\dist\<artifact>
```

```bash
sha256sum dist/<artifact>
```

`tools/Build-DemoWorkbook.cmd` performs steps 1–8 for the demo workbook from a
clean checkout and writes the package and a build record; see
[local Excel tools](docs/LOCAL_EXCEL_TOOLS.md#building-the-demo-workbook).

Build the package from the certified checkout once the workbook is frozen.
Take `LICENSE` and `NOTICE` from that checkout, never from another branch or an
edited copy:

```powershell
Compress-Archive -Path ".\PERFORMANCE MANAGER.xlsm", .\LICENSE, .\NOTICE `
    -DestinationPath .\VBA-Performance-Manager-vX.Y.Z.zip
```

```bash
zip -X VBA-Performance-Manager-vX.Y.Z.zip "PERFORMANCE MANAGER.xlsm" LICENSE NOTICE
```

Provenance generation (step 9) verifies the package before it emits anything.
It also opens the workbook and refuses one that carries a sensitivity label,
a document category or content status, the folder it was saved from, or a
sheet print header or footer (#191).

Publish only artifacts promised by the installation guide.

## 8. Review and merge

Where policy requires a pull request, make these items easy to verify:

- intended version, previous tag, and candidate SHA;
- changelog and version synchronization;
- static and Excel results;
- artifact manifest and hashes;
- compatibility, migration, and security notes;
- remaining limitations.

Require the **Static checks** workflow to pass, apart from the four expected
release-state failures of step 5. The `Protect main` ruleset requires a pull
request but no status check, so this is the maintainer's responsibility.
Record the resulting full `main` SHA.

Every merge into `main` creates a new commit. Squash is the project's
convention, and merge and rebase merges also rewrite commits, so the `main`
SHA always differs from the SHA used for steps 5–7, even when the exported VBA
files are unchanged. Treat steps 5–7 as pre-merge candidate evidence only. From
a clean checkout of the resulting `main` SHA, rerun static and Excel
certification, rebuild the workbook from that checkout's exports, reopen and
test the packaged workbook, and record its new size and SHA-256. Supersede the
earlier artifact and evidence; do not relabel a pre-merge workbook or reuse its
hash as final release evidence.

Retain evidence in one directory per certified full SHA. Freeze that final
source and workbook before step 9. Provenance generation hashes an existing
asset; it proves that the asset was built from the tagged checkout only in the
case described in [Built-from-tag claim](#built-from-tag-claim).

## 9. Create the annotated tag

Tag only the certified commit on `main`.

```bash
git switch main
git pull --ff-only
git rev-parse HEAD
git tag -a vX.Y.Z -m "VBA Performance Manager X.Y.Z"
git show --no-patch --decorate vX.Y.Z
git push origin vX.Y.Z
```

Before pushing, confirm the tag equals `VERSION`, targets the certified commit, and has a matching dated changelog section, and that every static check passes with the tag present (step 5). After pushing, rerun the hosted Static checks on that commit. Never delete and recreate a public tag to hide a mistake.

### Generate the provenance manifest

Run this from the certified checkout, after the tag exists and before publishing. `HEAD` must be the tag target, so check the tag out first if the working branch has moved on.

```bash
python tools/release_provenance.py --version X.Y.Z --tag vX.Y.Z \
    --asset VBA-Performance-Manager-vX.Y.Z.zip \
    --excel "Microsoft 365 MSO, Version 2607, Build 16.0.20228.20188" \
    --bitness 64-bit --cases 80 --assertions 643 --failures 0 \
    --out release-manifest.json
```

The values shown are v1.4.0's and stay as they are, because a fixture keeps this block identical to the tool's own documentation. Use the candidate's Excel build, bitness and counts from its runner record.

There is one strict path and no preview mode. Every flag above except `--out` is required by the tool; `--out` is optional to the tool but required by this procedure, because the manifest is a published artifact. Everything is validated before any Markdown is constructed or any JSON is serialized:

- the asset must be the Release package named `VBA-Performance-Manager-vX.Y.Z.zip` for the requested version: a readable ZIP holding exactly one `.xlsm` workbook, `LICENSE` and `NOTICE` at its root, with no other entry, and with `LICENSE` and `NOTICE` byte-identical to the tagged files. It is normally untracked, which is allowed;
- the Excel build must be recorded and non-blank;
- cases and assertions must be positive, and failures must be supplied explicitly and equal zero;
- the version and tag must be well formed SemVer, without leading zeros, and must correspond;
- the tag must resolve, and `HEAD` must equal its target commit;
- no tracked file may be modified. The tool does not rely on `git status` alone: it rejects `assume-unchanged` and `skip-worktree` index flags, which hide edits from status, and names the `git update-index` command that clears each one. It then re-hashes every file tracked at `HEAD` through git's own attribute filters, including end-of-line conversion, and compares it with the committed blob. A tracked entry it cannot verify, such as a submodule, fails the run. Untracked files are ignored, so the workbook and the manifest itself may sit in the working tree.

Exit codes:

| Code | Meaning |
|---|---|
| 0 | A validated manifest was produced |
| 1 | The command parsed but violates the release contract |
| 2 | A command-line syntax error, reported by the argument parser |

A failed run writes diagnostics to stderr, prints no provenance block, and leaves any existing `--out` file untouched. A successful run writes the JSON through a temporary file and replaces the destination atomically. Never hand-edit the result: regenerate it.

The Markdown block goes to stdout and is UTF-8. Redirect it if you want it in a file:

```bash
python tools/release_provenance.py ... > provenance.md
```

`tools/vba_lint.py` runs the tool's fixture matrix as the `release provenance strict fixtures` check, so a regression in this contract fails the ordinary static gate.

<a id="built-from-tag-claim"></a>
### Built-from-tag claim

The manifest claims that the packaged workbook was built from the tagged source
only when the tool proves it: it rebuilds the workbook with
`tools/build_workbook.py` from the tag's Git blobs and the packaged `.xlsm` is
byte-identical to that rebuild. The builder writes the VBA project without
Excel and its output depends only on the commit, so anyone can repeat the check
at the tag. Then `scope.workbook_built_from_source` is `true`, `workbook_build`
records the rebuild's SHA-256, and the Markdown block lists the claim.

Any other workbook, including the demo workbook that `tools/Build-DemoWorkbook.ps1`
builds and saves through Excel, is reported as not built from the tag
(`workbook_build_is_manual` is `true`), and the block keeps its warning that
the digest does not prove the source. A tag the builder cannot rebuild proves
nothing and is not an error.

Before relying on a built workbook as evidence, run the regression suite in it
at the exact SHA:

```powershell
python tools\build_workbook.py ..\workbook-build\cpm-regression.xlsm
powershell -ExecutionPolicy Bypass -File tools\Invoke-ExcelRegression.ps1 `
    -ExpectedSha <full commit SHA> -OutDir ..\excel-evidence `
    -BuiltWorkbook ..\workbook-build\cpm-regression.xlsm
```

The runner refuses a workbook that `tools/verify_workbook.py` does not report
VERIFIED for the checked-out commit, or whose `build_commit` stamp names
another commit.

<a id="evidence-record"></a>
## 🧾 Evidence record

Retain at least:

- candidate commit SHA
- static and lint output, with the check count and `vba-lint-results.json`
- the pinned wiki commit from `tools/release-state.json`
- Excel version and bitness
- regression-suite result and the Excel runner's JSON record
- `tools/release_provenance.py` output
- package and package-member SHA-256 hashes
- version and tag
- previous release tag
- release-preparation pull request
- artifact filenames and sizes
- validation timestamps
- known deviations and approving reviewer

A release note summarizes evidence; it does not replace it.

Each release keeps this record in `docs/releases/vX.Y.Z/EVIDENCE.md`, started
while the release is in development and completed from the frozen candidate.
It links to the issues, pull requests and runs that hold the detail instead of
repeating their state. v1.4.0's record is its archived
[implementation and release plan](docs/releases/v1.4.0/IMPLEMENTATION_AND_RELEASE_PLAN.md);
v1.4.1's is [docs/releases/v1.4.1/EVIDENCE.md](docs/releases/v1.4.1/EVIDENCE.md).

## 10. Publish the GitHub Release

Create the release from the annotated tag and include:

1. User-facing summary and highlights.
2. Upgrade or migration notes.
3. Supported platform statement.
4. Known limitations.
5. Installation link.
6. Asset table with the package SHA-256 and the package contents table from
   the provenance block.
7. Full changelog comparison link.
8. Security-reporting link.

Upload the already-hashed `VBA-Performance-Manager-vX.Y.Z.zip` and
`release-manifest.json`; do not upload the bare workbook. Do not rebuild
between tagging and upload.

## 11. Verify after publication

| Check | Result |
| --- | :---: |
| Tag resolves to the certified SHA | ☐ |
| `VERSION` and changelog match the tag | ☐ |
| Assets download and hashes match | ☐ |
| Downloaded package holds exactly the workbook, `LICENSE` and `NOTICE`, matching the package contents table | ☐ |
| Installation links and examples work | ☐ |
| Workbook extracted from the downloaded package opens and passes its smoke test | ☐ |
| Source archive contains expected release files | ☐ |
| Default branch is ready for the next Unreleased cycle | ☐ |

Do not announce broad availability until these checks pass.

## 12. Record the certified evidence

The certified record can only follow the tag, because it names the tag's
commit. Make these changes in the first pull request into the next release
branch, once step 13 has created it:

1. Add the release's record at the top of `releases` in
   `tools/certified-evidence.json`: `tag`, `commit` (the tag target),
   `certified`, `excel`, `bitness`, `cases`, `assertions`, `failures`,
   `static_checks`, `workbook`, `workbook_sha256` and `manifest_sha256`.
   The gate fails if `commit` differs from the tag's target.
2. Add `<!-- facts:evidence:vX.Y.Z -->` and `<!-- facts:summary:vX.Y.Z -->`
   blocks, each closed by its `<!-- /facts:… -->` marker, to README where the
   release's evidence belongs, then run
   `python3 tools/readme_facts.py --write`. The README's regression badge
   follows the newest record.
3. Leave the released `[X.Y.Z]` changelog section untouched: from now on the
   gate compares it with its content at the tag.

## 13. Start the next cycle

1. Create the next release branch, `release/vA.B.C` for the next planned
   version, from `main`.
2. Change both `target-branch` entries in `.github/dependabot.yml` to the new
   branch.
3. Confirm that `CHANGELOG.md` has an empty `[Unreleased]` section whose link
   runs `…/compare/vX.Y.Z...main` (set in step 3).
4. Create the next milestone with a due date, move any open issue off the
   released milestone, then close it. The issue-triage workflow fails for an
   open issue without an open milestone.

## 🧯 Recovery

### Before tag publication

Fix the branch or pull request, update evidence, and rerun affected gates. Rebuilding invalidates the prior hash and packaged-test result.

### After tag, before GitHub Release

Pause publication and document the correction. Prefer a new patch candidate whenever the tag may have propagated.

### After public release

Do not silently replace assets or move the tag.

- Mark a dangerous release clearly and remove assets only for user safety.
- Publish a corrected patch with a new tag.
- Record the problem and remedy in the changelog.
- Use [SECURITY.md](SECURITY.md) for vulnerabilities.
- Preserve evidence explaining what users received.

## ☑️ Final maintainer checklist

| # | Gate | Done |
| ---: | --- | :---: |
| 1 | Maintenance audit recorded; scope frozen and diff reviewed | ☐ |
| 2 | Version surfaces, README facts and release-state claims synchronized; wiki published and pinned | ☐ |
| 3 | Changelog finalized | ☐ |
| 4 | Installation verified cleanly | ☐ |
| 5 | Static checks pass (every check, with the tag present locally) | ☐ |
| 6 | Excel certification passes | ☐ |
| 7 | Package built (workbook, `LICENSE`, `NOTICE`) and packaged-tested | ☐ |
| 8 | Hashes and evidence recorded | ☐ |
| 9 | Required pull request merged | ☐ |
| 10 | Annotated tag targets certified main SHA | ☐ |
| 11 | GitHub Release published | ☐ |
| 12 | Post-publication checks pass | ☐ |
| 13 | Certified evidence recorded and README facts rendered | ☐ |
| 14 | Next release branch, Dependabot target, `[Unreleased]` link and milestone ready | ☐ |

## 📚 Related documents

- [README.md](README.md) — project overview
- [INSTALLATION.md](INSTALLATION.md) — deployment and removal
- [CONTRIBUTING.md](CONTRIBUTING.md) — change and review workflow
- [CHANGELOG.md](CHANGELOG.md) — release history
- [SECURITY.md](SECURITY.md) — supported versions and private reporting
- [VERSION](VERSION) — authoritative version
- [LICENSE](LICENSE) — Apache 2.0 license
- [NOTICE](NOTICE) — attribution notice carried with every release
- [docs/RELEASE_STATE.md](docs/RELEASE_STATE.md) — paired source and wiki release-state checks
- [docs/MAINTENANCE_AUDIT.md](docs/MAINTENANCE_AUDIT.md) — pre-release audit of issues, review threads and wording
- [docs/LOCAL_EXCEL_TOOLS.md](docs/LOCAL_EXCEL_TOOLS.md) — local Excel certification launchers

---

**Release principle:** certify one exact source revision, build from it once, and publish only evidence-backed artifacts derived from it.

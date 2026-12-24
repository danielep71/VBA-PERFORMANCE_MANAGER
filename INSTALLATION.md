<div align="center">

# 📦 Installation and Upgrade Guide

### Install, validate, upgrade, troubleshoot, and remove benchmark-grade VBA timing

[![Deployment](https://img.shields.io/badge/Deployment-Source--first-0969da?style=flat-square)](#deployment-model)
[![Validation](https://img.shields.io/badge/Validation-Required-d97706?style=flat-square)](#validation)
[![Security](https://img.shields.io/badge/Security-Review_before_enabling-d73a49?style=flat-square)](SECURITY.md)
[![Version](https://img.shields.io/badge/Version-VERSION_file-6f42c1?style=flat-square)](VERSION)
[![License](https://img.shields.io/badge/License-Apache_2.0-217346?style=flat-square)](LICENSE)

<br>

**Back up · Import one coherent version · Compile · Validate · Preserve caller state**

</div>

---

This guide covers installation, validation, upgrade, recovery, and removal of
**VBA Performance Manager**.

> [!IMPORTANT]
> VBA source can execute with the user's Office permissions. Review the exact
> source or use a trusted tagged release, follow the organization's macro
> security policy, and never enable macros in an untrusted workbook.

---

## 🧭 Support baseline

| Item | Requirement |
|---|---|
| Host | Desktop Microsoft Excel for Windows |
| Office bitness | 32-bit compatibility branches retained; v1.4.1 execution-certified on 64-bit only |
| Version identity | Root `VERSION` file and the selected tag/commit |
| Source policy | Exported repository source is authoritative |
| Licence | Apache 2.0 (v1.4.0 and earlier: MIT) |
| Current deployment status | Source-first runtime of required modules imported in order, with an optional evaluation workbook. |

The current published package is **v1.4.1**, released on 28 November 2026.
Import `src/modules/M_cPM_TIMEWASTERS.bas` and
`src/classes/cPerformanceManager.cls` from the same tag. The optional
`VBA-Performance-Manager-v1.4.1.zip` package, holding the demo workbook with
`LICENSE` and `NOTICE`, and `release-manifest.json` are on the
[official release page](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases/tag/v1.4.1);
the [v1.4.1 evidence record](docs/releases/v1.4.1/EVIDENCE.md) records their
hashes and the exact tag target.

> [!NOTE]
> The current source adds three required files,
> `src/modules/M_cPM_NATIVE_TIMING.bas` (#37),
> `src/modules/M_cPM_STATISTICS.bas` (#39) and
> `src/modules/M_cPM_MEASUREMENT.bas` (#38), which the next release will ship.
> Worksheet report output moved from `M_cPM_TIMEWASTERS.bas` into the optional
> `src/modules/M_cPM_REPORTING.bas` (#40). The [production source package](#-production-source-package) below
> lists the current source; to move an existing installation to it, see
> [Upgrading from v1.4.1 or earlier](#upgrading-from-v141-or-earlier).

Source compatibility and execution certification are separate claims. v1.4.1
is execution-certified on Microsoft 365 Excel **64-bit** only, as recorded in
its [evidence record](docs/releases/v1.4.1/EVIDENCE.md); real Office
**32-bit remains unverified**
([#29](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/29)). The
retained source families, and what is and is not certified for older hosts,
are set by the [Office/VBA support policy](README.md#officevba-support-policy-v141)
and the [legacy-host evidence procedure](RELEASING.md#legacy-host-evidence).

Read [README.md](README.md), [CHANGELOG.md](CHANGELOG.md), and the selected
release notes before installation. Historical evidence describes only its own tag.

<a id="deployment-model"></a>

## 🎯 Deployment model

Choose one supported model and keep its source identity explicit:

| Model | Use when | Trust boundary |
|---|---|---|
| Embedded source | The component must travel with a workbook or add-in | Destination project contains the reviewed source |
| Tagged source | You build or integrate the component yourself | Tag/commit and exported files define identity |
| Published binary | The project ships a workbook asset (no official add-in yet, [#48](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/48)) | Hash, tag binding, and package smoke evidence are required |
| Development source | Focused testing or contribution work | Not a supported release unless the project says otherwise |

Do not combine files from different tags, commits, release assets, local exports,
or copied workbooks.

### Release workbook package

From v1.4.1
([#72](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/72)) the
optional workbook is published only inside
`VBA-Performance-Manager-vX.Y.Z.zip`. The package holds exactly
`PERFORMANCE MANAGER.xlsm`, `LICENSE` and `NOTICE`. To verify a download:

1. Compare the package SHA-256 with the asset table in the release notes.
2. Extract it and compare each file with the package contents table.
3. Keep `LICENSE` and `NOTICE` with the workbook if you redistribute it, as
   the Apache 2.0 licence requires.

```powershell
Get-FileHash -Algorithm SHA256 .\VBA-Performance-Manager-vX.Y.Z.zip
Expand-Archive .\VBA-Performance-Manager-vX.Y.Z.zip -DestinationPath .\VBA-Performance-Manager-vX.Y.Z
Get-FileHash -Algorithm SHA256 .\VBA-Performance-Manager-vX.Y.Z\*
```

v1.4.0 and earlier published the bare workbook as `PERFORMANCE.MANAGER.xlsm`
under the MIT licence; those assets are unchanged.

---

## 📂 Production source package

| Order | Repository source | VBE component | Responsibility |
|---:|---|---|---|
| 1 | `src/modules/M_cPM_TIMEWASTERS.bas` | `M_cPM_TimeWasters` | Shared Excel-state ownership |
| 2 | `src/modules/M_cPM_NATIVE_TIMING.bas` | `M_cPM_NATIVE_TIMING` | Windows API declarations and stateless native-counter helpers |
| 3 | `src/modules/M_cPM_STATISTICS.bas` | `M_cPM_STATISTICS` | Timing-sample validation and the statistics behind the `Stats_*` wrappers |
| 4 | `src/modules/M_cPM_MEASUREMENT.bas` | `M_cPM_MEASUREMENT` | Measurement harness behind the `Measure*` functions |
| 5 | `src/classes/cPerformanceManager.cls` | `cPerformanceManager` | Timing, measurement, statistics, checkpoints, pause, and execution control |

Optional material is not part of the normal runtime unless stated otherwise:

| Source | Purpose |
|---|---|
| `src/modules/M_cPM_REPORTING.bas` | Worksheet report output (`cPM_Report_WriteToRange`); import it after the class when your code calls that procedure |
| `test/M_cPM_Test.bas` | Regression harness |
| `demo/M_DEMO_BUILDER.bas` | Helpers required by the interactive harness |
| `demo/M_cPM_DEMO.bas` | Demonstration construction |
| `demo/M_cPM_USAGE_EXAMPLES.bas` | Curated examples |

---

## 🚀 Fresh installation

1. Back up the macro-enabled host and identify any older installed copy.
2. Import `M_cPM_TIMEWASTERS.bas`, `M_cPM_NATIVE_TIMING.bas`,
   `M_cPM_STATISTICS.bas` and `M_cPM_MEASUREMENT.bas` before
   `cPerformanceManager.cls`. If your code writes checkpoint reports to a
   worksheet with `cPM_Report_WriteToRange`, also import
   `M_cPM_REPORTING.bas`; the core compiles without it.
3. Compile the complete VBA project.
4. Create a manager, run a basic QPC timing session, and inspect elapsed seconds/text.
5. Exercise shared Excel-state suppression and restoration.
6. Benchmark a representative procedure and verify retained/failed/rejected sample reporting.

### VBE import procedure

1. Open the destination workbook or add-in and press `Alt+F11`.
2. Select the intended project in Project Explorer.
3. Use **File → Import File…** for the exported module and class.
4. Confirm component names match the repository source.
5. Run **Debug → Compile VBAProject**.
6. Save in a macro-capable format such as `.xlsm`, `.xlsb`, or `.xlam`
   when the project requires executable VBA.
7. Close and reopen the host before the clean-session smoke test.

Do not paste source into arbitrarily named modules when an exported component is
available. VBE attributes, component identity, and line endings are part of a
reproducible source installation.

---

<a id="validation"></a>

## ✅ Validation

A successful import is not sufficient evidence that the installation is correct.

Run the regression suite in a disposable workbook, not in the production host:
it writes a results worksheet and needs the demo helper module.

1. In a new macro-enabled workbook, import `src/modules/M_cPM_TIMEWASTERS.bas`,
   `src/modules/M_cPM_NATIVE_TIMING.bas`, `src/modules/M_cPM_STATISTICS.bas`,
   `src/modules/M_cPM_MEASUREMENT.bas`, `src/classes/cPerformanceManager.cls`,
   `src/modules/M_cPM_REPORTING.bas`, `demo/M_DEMO_BUILDER.bas` and
   `test/M_cPM_Test.bas` from the same tag or commit.
2. Compile, then run `Run_cPerformanceManager_RegressionSuite`.

On Windows with Git and desktop Excel, `tools/Certify-PerformanceManager.cmd`
does the same from a clean checkout in a new workbook that is closed without
saving, and writes JSON evidence. See
[README regression testing](README.md#regression-testing) and
[local Excel tools](docs/LOCAL_EXCEL_TOOLS.md).

- Require zero failures, a completed verdict, and valid cleanup.
- Exercise each changed timing backend, rollover/backwards-clock handling, strict/non-strict paths, and overlapping managers.
- Validate statistics independently when arithmetic or percentile behavior changes.
- Record Excel version/build, Office bitness, backend, cases, assertions, failures, and exact source SHA.

A short result vector, rejected sample, failed clock read, or undefined
overhead is diagnostic behavior, not a zero-duration observation. Preserve
those distinctions when validating an installation.

### Minimum installation evidence

~~~text
Source tag or full commit SHA:
VERSION:
Files imported:
Excel version/build:
Office bitness:
Operating system:
Compile:
Consumer smoke:
Regression/certification:
Cleanup:
Skipped or unverified:
~~~

Treat a skipped, incomplete, cleanup-failed, or wrong-environment run as not
certified. Static checks and source review do not replace execution in Excel.

---

## ⬆️ Upgrade

Before upgrading:

1. read the complete version-to-version changelog;
2. back up the host and export any local modifications;
3. call `ResetEnvironment` on every live manager, or `PM_TW_EndAllSessions`
   when no legitimate session should remain;
4. identify every required production component;
5. decide whether stored configuration or generated assets are compatible.

- Replace every required component together, from the same version.
- Review changed measurement validity, failure publication, optional output, and statistics contracts.
- Reset active sessions cleanly before replacing source.
- Re-run compile and the complete regression harness.

After replacement, compile and repeat the full installation validation. Do not
claim an upgrade is non-breaking solely because VBA signatures compile.

### Upgrading from v1.4.1 or earlier

v1.4.1 and earlier had two required files. The current source has five: the
Windows API declarations and the native-counter helpers moved out of the class
into `M_cPM_NATIVE_TIMING` (#37), sample validation and the statistics
behind the `Stats_*` functions moved into `M_cPM_STATISTICS` (#39), and the
measurement harness behind the `Measure*` functions moved into
`M_cPM_MEASUREMENT` (#38).

1. Remove the old `M_cPM_TimeWasters` module and `cPerformanceManager` class.
2. Import `M_cPM_TIMEWASTERS.bas`, then `M_cPM_NATIVE_TIMING.bas`, then
   `M_cPM_STATISTICS.bas`, then `M_cPM_MEASUREMENT.bas`, then
   `cPerformanceManager.cls`, all from the same version.
3. If your code calls `cPM_Report_WriteToRange`, also import
   `M_cPM_REPORTING.bas` from the same version.
4. Compile and repeat the installation validation.

Replacing only the two earlier files fails to compile with *Sub or Function
not defined*, *Variable not defined* or *User-defined type not defined* on a
`PM_NT_`, `PM_ST_` or `PM_MS_` name. The new declarations are renamed with the `PM_NT_`
prefix, so a `Sleep` or `GetTickCount` that your own project declares does not
clash with them. No public member, result, error number, error source or
default changed: the `Stats_*` and `Measure*` functions keep their signatures
and still report `cPerformanceManager.Stats_...` or
`cPerformanceManager.Measure...` as the error source.

Worksheet report output moved out of `M_cPM_TimeWasters` into the optional
`M_cPM_REPORTING` module (#40). The call `cPM_Report_WriteToRange cPM,
Target[, ClearOutputArea]` is unchanged, and so are the written values, the
formats and the error numbers `ERR_TW_REPORT_NO_INSTANCE` and
`ERR_TW_REPORT_NO_TARGET`, which stay in the `cPM_TWError` enum. Two things
differ: the error source now reads `M_cPM_REPORTING.cPM_Report_WriteToRange`,
and a call qualified with the old module name
(`M_cPM_TimeWasters.cPM_Report_WriteToRange`), which was never documented,
no longer compiles; drop the qualifier. Without the module, a call fails to
compile with *Sub or Function not defined*.

### Local modifications

A locally modified copy is a fork. Diff it against the old and new exported
source, reapply changes deliberately, and retest. Do not overwrite it and assume
the local behavior survived.

---

## 🧯 Troubleshooting

| Symptom | Check |
|---|---|
| Compile error or missing procedure | Confirm every required component was imported from one version and optional dependencies are present. |
| *Sub or Function not defined* on a `PM_NT_` name | `M_cPM_NATIVE_TIMING.bas` is missing; import it before the class (see [Upgrading from v1.4.1 or earlier](#upgrading-from-v141-or-earlier)). |
| *Sub or Function not defined* or *Variable not defined* on a `PM_ST_` name | `M_cPM_STATISTICS.bas` is missing; import it before the class (see [Upgrading from v1.4.1 or earlier](#upgrading-from-v141-or-earlier)). |
| *Sub or Function not defined* on a `PM_MS_` name | `M_cPM_MEASUREMENT.bas` is missing; import it before the class (see [Upgrading from v1.4.1 or earlier](#upgrading-from-v141-or-earlier)). |
| Ambiguous name | Remove duplicate/legacy modules; do not paste new source beside old components. |
| Behavior differs by workbook | Check caller, active-workbook and locale assumptions. |
| 32/64-bit failure | Confirm the tested Office bitness and conditional WinAPI declarations. |
| Excel left altered after failure | Call `ResetEnvironment` on each live manager; if none remains, run `PM_TW_EndAllSessions` (see the [README cleanup contract](README.md#cleanup-contract)). Do not blindly force global state. |
| Security warning | Verify source origin, signature/hash where provided, trusted location policy, and macro settings. |
| Output differs from reference | Confirm exact version, inputs, parameterization, tolerance, environment, and reference independence. |

If recovery is uncertain, save user data separately, close Excel, reopen a clean
session, and reproduce with a minimal sanitized workbook before changing code.

Report suspected vulnerabilities privately under [SECURITY.md](SECURITY.md).

---

## 🗑️ Removal

1. End active manager sessions and release shared Excel-state ownership: call
   `ResetEnvironment` on every live manager, or `PM_TW_EndAllSessions` when no
   legitimate session should remain.
2. Remove the class and support module plus optional demo/test source.
3. Compile and reopen the host; confirm calculation, events, screen updating, status bar, and timer-resolution state are normal.

Removing files does not automatically remove workbook formulas, Ribbon XML,
registry settings, trusted-location configuration, cached add-ins, shortcuts,
scheduled callbacks, or other integrations. Remove only state the component
owns and document anything intentionally retained.

---

## 🔐 Security and privacy

- Obtain source and assets from the official repository or a verified release.
- Compare the selected tag, `VERSION`, release notes, and any published hash.
- Review VBA before enabling macros.
- Do not test with client, personal, regulated, or confidential workbooks.
- Inspect example and release workbooks for links, connections, names,
  properties, hidden content, and embedded code.
- Follow organizational macro, add-in, trusted-location, and signing policy.
- Report vulnerabilities through [SECURITY.md](SECURITY.md), not publicly.

---

## 📚 Related documentation

- [README.md](README.md) — capabilities, requirements, and public API
- [CHANGELOG.md](CHANGELOG.md) — version history and compatibility
- [CONTRIBUTING.md](CONTRIBUTING.md) — source and validation standards
- [RELEASING.md](RELEASING.md) — maintainer release and provenance procedure
- [SECURITY.md](SECURITY.md) — private vulnerability reporting
- [LICENSE](LICENSE) — Apache 2.0 licence terms
- [NOTICE](NOTICE) — attribution notice for redistribution

---

### Installation principle

> Install one identifiable source version, compile it, exercise its real host
> behavior, and keep evidence of what was—and was not—validated.

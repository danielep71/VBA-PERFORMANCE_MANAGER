<div align="center">

# ⚙️ VBA Performance Manager

### Benchmark-grade timing, measurement, and Excel execution control for pure VBA

**Session-bound clocks · High-resolution QPC · Full sample vectors · Distribution-aware statistics · Structured checkpoints · Shared Application-state ownership**

<br>

<!-- facts:badges -->
[![Excel VBA](https://img.shields.io/badge/Excel_VBA-source_support_32_%2F_64--bit-217346?style=for-the-badge&logo=microsoft-excel&logoColor=white)](#requirements)
[![Windows](https://img.shields.io/badge/Platform-Windows_desktop-0078D6?style=for-the-badge&logo=windows&logoColor=white)](#requirements)
[![Version](https://img.shields.io/badge/Version-1.4.1-6f42c1?style=for-the-badge)](#release-status)
[![Regression v1.4.1](https://img.shields.io/badge/Regression_v1.4.1-861_%2F_861-2ea44f?style=for-the-badge)](#regression-testing)
[![Static checks](https://img.shields.io/badge/Static_checks-32_%2F_32-0969da?style=for-the-badge)](#static-source-analysis)
[![License](https://img.shields.io/badge/License-Apache_2.0-2ea44f?style=for-the-badge)](LICENSE)
<!-- /facts:badges -->

<br>

[![Static checks](https://img.shields.io/github/actions/workflow/status/danielep71/VBA-PERFORMANCE_MANAGER/static-checks.yml?branch=main&style=flat-square&label=static%20checks)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/actions/workflows/static-checks.yml)
[![OpenSSF Best Practices](https://www.bestpractices.dev/projects/16603/badge)](https://www.bestpractices.dev/projects/16603)
[![Last commit](https://img.shields.io/github/last-commit/danielep71/VBA-PERFORMANCE_MANAGER/main?style=flat-square&label=last%20commit&color=217346)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/commits/main)
[![Clones](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-PERFORMANCE_MANAGER%2Ftraffic-history%2Fdata%2Fbadges%2Fclones.json&style=flat-square&label=clones)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER)
[![Visitors](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-PERFORMANCE_MANAGER%2Ftraffic-history%2Fdata%2Fbadges%2Fvisitors.json&style=flat-square&label=visitors%20%2814d%29)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER)
[![Visits](https://img.shields.io/endpoint?url=https%3A%2F%2Fraw.githubusercontent.com%2Fdanielep71%2FVBA-PERFORMANCE_MANAGER%2Ftraffic-history%2Fdata%2Fbadges%2Fvisits.json&style=flat-square&label=visits)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER)
[![Downloads](https://img.shields.io/github/downloads/danielep71/VBA-PERFORMANCE_MANAGER/total?style=flat-square&label=downloads&color=217346)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases/latest)
[![P1 issues](https://img.shields.io/github/issues/danielep71/VBA-PERFORMANCE_MANAGER/P1?style=flat-square&label=P1&color=B60205)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues?q=is%3Aissue%20is%3Aopen%20label%3AP1)
[![P2 issues](https://img.shields.io/github/issues/danielep71/VBA-PERFORMANCE_MANAGER/P2?style=flat-square&label=P2&color=D93F0B)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues?q=is%3Aissue%20is%3Aopen%20label%3AP2)
[![P3 issues](https://img.shields.io/github/issues/danielep71/VBA-PERFORMANCE_MANAGER/P3?style=flat-square&label=P3&color=FBCA04)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues?q=is%3Aissue%20is%3Aopen%20label%3AP3)
[![Stars](https://img.shields.io/github/stars/danielep71/VBA-PERFORMANCE_MANAGER?style=flat-square&color=bf8700)](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER)

<br>

**Source-only runtime · No installer for source import · No admin rights normally required · No COM add-in · No third-party DLL · No external numerical runtime**

[Project website](https://danielep71.github.io/VBA-PERFORMANCE_MANAGER/)
&nbsp;·&nbsp;
[Quick start](#quick-start)
&nbsp;·&nbsp;
[Timing backends](#timing-backends)
&nbsp;·&nbsp;
[Measurement](#measurement-and-statistics)
&nbsp;·&nbsp;
[Excel state](#excel-application-state)
&nbsp;·&nbsp;
[Public API](#public-api)
&nbsp;·&nbsp;
[Assurance](#regression-testing)
&nbsp;·&nbsp;
[Limitations](#limitations)
&nbsp;·&nbsp;
[Changelog](CHANGELOG.md)
&nbsp;·&nbsp;
[Wiki](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/wiki)
&nbsp;·&nbsp;
[Releases](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases)

---

<p align="center">
  <img width="100%"
       alt="VBA Performance Manager — timing and execution control for Excel VBA"
       src="images/performance_manager_banner2.png">
</p>

---

</div>

> [!IMPORTANT]
> **The primary deployment model is source-first.** Import the exported VBA
> source into the workbook or add-in that needs the component. For the current
> `v1.4.1` release, the production package is
> the core files listed in [Quick start](#quick-start), imported in that order.
>
> The macro-enabled workbook published with GitHub Releases, inside the
> release package with `LICENSE` and `NOTICE`, is a convenience artifact for
> evaluation, demonstration, and package-level validation. The tagged source
> remains the authoritative implementation.

> [!NOTE]
> The latest tagged release is **v1.4.1**. Its certification record is
> [docs/releases/v1.4.1/EVIDENCE.md](docs/releases/v1.4.1/EVIDENCE.md), and
> [Execution evidence](#execution-evidence) keeps the record of every earlier
> tag. Development for **v1.5.0** is tracked in the
> [v1.5.0 milestone](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/milestone/5).

## ✨ What this project is

**VBA Performance Manager** is a reusable timing, benchmarking, and
execution-control component for Microsoft Excel VBA on Windows.

Its public facade, `cPerformanceManager`, provides:

- six timing backends behind one session-bound interface;
- high-resolution, monotonic `QueryPerformanceCounter` timing by default;
- numeric and human-readable elapsed-time reporting;
- repeated measurement with the complete retained per-run sample vector;
- dispatch-matched baselines and backend-overhead sampling;
- median, percentile, spread, and contamination diagnostics;
- structured checkpoints with delta and cumulative timing;
- shared, reference-counted control of expensive Excel Application settings;
- strict and non-strict failure policies with explicit timing-read status;
- diagnostics for QPC frequency, system tick interval, and observed overhead.

The component is intended for:

- benchmarking VBA procedures and comparing optimization strategies;
- instrumenting long-running workbook automation;
- controlling Excel state during calculation-heavy or write-heavy work;
- diagnosing timing backends and scheduler noise;
- teaching how Windows timing sources behave from VBA.

> **Positioning**
>
> This is a production-oriented VBA timing component with an explicitly
> documented operating domain. It emphasizes measurement integrity, observable
> failures, shared-state safety, and reviewable source. It is not a replacement
> for a compiled profiler and does not claim nanosecond measurement resolution.

---

## ⭐ Why use it

Inline `Timer()` calls are convenient, but they leave the caller responsible
for clock selection, rollover, session consistency, failure semantics,
benchmark repetition, statistics, and Excel-state cleanup.

| Capability | Inline `Timer()` | Typical small helper | VBA Performance Manager |
|---|:---:|:---:|:---:|
| Multiple timing backends | — | Sometimes | ✅ |
| Backend bound to the active session | — | — | ✅ |
| High-resolution monotonic QPC default | — | Sometimes | ✅ |
| Unsigned 32-bit counter conversion | — | Rarely | ✅ |
| One-wrap elapsed correction | — | Rarely | ✅ |
| Backwards-clock detection where meaningful | — | — | ✅ |
| Transactional session start | — | — | ✅ |
| Explicit multimedia timer-resolution request/release lifecycle | — | Rarely | ✅ |
| Repeated measurement returning every retained sample | — | Rarely | ✅ |
| Dispatch-matched baseline | — | — | ✅ |
| Median, percentile, and spread statistics | — | — | ✅ |
| Named checkpoints and structured reports | — | Rarely | ✅ |
| Overlapping instances share Excel-state ownership | — | — | ✅ |
| Strict/non-strict policy with explicit read status | — | — | ✅ |
| Named production error values | — | Rarely | ✅ |
| Regression harness and hosted static checks | — | Rarely | ✅ |

---

## 🎯 Core capabilities

| Area | Capability | Current behavior |
|---|---|---|
| Timing | Six selectable backends | Backend is bound by `StartTimer`; later reads validate against the session |
| Default clock | QPC | High-resolution and monotonic on supported Windows hosts |
| Measurement | Full retained vector | Warm-ups, repeated runs, isolated worker, failed endpoint reads excluded |
| Baseline | Dispatch-matched | `MeasureBaseline` uses the same `Application.Run` path as the workload |
| Statistics | Timing-vector analytics | Median, min/max, mean, P95/other percentiles, sample standard deviation, CV |
| Checkpoints | Structured workflow timing | Named delta and cumulative observations; array and text export |
| Excel state | Shared ownership | Screen updating, events, alerts, calculation, and cursor coordinated across instances |
| Diagnostics | Timing environment | QPC frequency, system tick interval, backend overhead, active method and read status |
| Failure policy | Strict by default | Raise on invalid measurement; optional non-strict fallback/zero with explicit status |
| Deployment | Source-first | Required source modules imported in a fixed order (see [INSTALLATION.md](INSTALLATION.md)); no official `.xlam` distribution |
| Assurance | Static plus real Excel evidence | Exact-tag certification on 64-bit Excel for each release, recorded under [Execution evidence](#execution-evidence); Office 32-bit remains unverified |

---

<p align="center">
  <img width="100%"
       alt="VBA Performance Manager demo control panel"
       src="images/cPM_Home.png">
</p>

---

<a id="quick-start"></a>

# ⚡ Quick start

## 1. Import the production source

Import these files in this order:

```text
src/modules/M_cPM_TIMEWASTERS.bas
src/modules/M_cPM_NATIVE_TIMING.bas
src/modules/M_cPM_STATISTICS.bas
src/modules/M_cPM_MEASUREMENT.bas
src/classes/cPerformanceManager.cls
```

Then compile:

```text
VBA Editor → Debug → Compile VBAProject
```

> [!WARNING]
> Import `M_cPM_TIMEWASTERS.bas`, `M_cPM_NATIVE_TIMING.bas`,
> `M_cPM_STATISTICS.bas` and `M_cPM_MEASUREMENT.bas` **before**
> `cPerformanceManager.cls`. The class calls project-internal support
> procedures, native declarations, the statistics implementation and the
> measurement harness in those modules and is not a complete installation by
> itself.

Worksheet report output is optional: if your code calls
`cPM_Report_WriteToRange`, also import `src/modules/M_cPM_REPORTING.bas`. The
core compiles without it.

For step-by-step installation, validation, upgrade, troubleshooting, and
removal, see **[INSTALLATION.md](INSTALLATION.md)**.

## 2. Time a block of code

```vb
Dim cPM As cPerformanceManager
Dim ElapsedS As Double

Set cPM = New cPerformanceManager

cPM.StartTimer cPM_MethodQPC
    ' ... workload ...
ElapsedS = cPM.ElapsedSeconds

Debug.Print Format$(ElapsedS, "0.000000000") & " seconds"
Debug.Print cPM.ElapsedTime(ElapsedSecondsIn:=ElapsedS)

cPM.ResetEnvironment
Set cPM = Nothing
```

Supplying `ElapsedSecondsIn` formats the value already captured; it does not
take a second timing sample. From v1.4.1 (#30), `ElapsedTime`
formats any duration from 0 to 1E+15 seconds (about 31.7 million years)
exactly, with hours that never wrap at 24. Negative values are clamped to 0
and larger values to 1E+15, so no supplied value raises an overflow. In v1.4.0
a supplied value above 2,147,483,647 seconds raises a VBA overflow.

## 3. Benchmark a procedure with statistics

The target must be a `Public Sub` in a standard module:

```vb
Public Sub Benchmark_Target()

    ' ... workload ...

End Sub
```

Measure it:

```vb
Dim cPM As cPerformanceManager
Dim Samples() As Double
Dim FailedReads As Long
Dim Rejected As Long
Dim LastFailure As cPM_ReadStatus

Set cPM = New cPerformanceManager

Samples = cPM.MeasureProcedure( _
              ProcedureName:="Benchmark_Target", _
              Iterations:=30, _
              WarmupIterations:=3, _
              iMethod:=cPM_MethodQPC, _
              FailedReadsOut:=FailedReads, _
              LastFailureStatusOut:=LastFailure, _
              RejectedSamplesOut:=Rejected)

'A negative count means the run ended before classifying anything, so no
'evidence was published and Err carried the diagnosis instead
If FailedReads < 0 Then
    Debug.Print "No evidence published for this run."
ElseIf FailedReads > 0 Or Rejected > 0 Then
    'A degraded run: report the evidence, not statistics
    Debug.Print "Failed reads: " & FailedReads & _
                " | rejected for backend fallback: " & Rejected & _
                " | last failure status: " & LastFailure
Else
    Debug.Print cPM.Stats_Text(Samples, "Benchmark_Target")
End If

cPM.ResetEnvironment
Set cPM = Nothing
```

Report statistics only when both counts are zero, as the curated examples in
`demo/M_cPM_USAGE_EXAMPLES.bas` do: a shorter vector from a degraded run is not
comparable with a clean one.

`StrictMode` defaults to `True`. Keep that default for release-quality
benchmarks unless the non-strict behavior described below is explicitly
acceptable.

## 4. Subtract a matched dispatch baseline

Add an empty `Public Sub` in a standard module:

```vb
Public Sub Benchmark_Empty()
End Sub
```

Then compare medians:

```vb
Dim Work() As Double, Base() As Double
Dim WFailed As Long, WRejected As Long
Dim BFailed As Long, BRejected As Long
Dim WStatus As cPM_ReadStatus, BStatus As cPM_ReadStatus
Dim NetMedian As Double

Work = cPM.MeasureProcedure("Benchmark_Target", 30, 3, cPM_MethodQPC, _
                            WFailed, WStatus, WRejected)
Base = cPM.MeasureBaseline("Benchmark_Empty", 30, 3, cPM_MethodQPC, _
                           BFailed, BStatus, BRejected)

'Check validity before subtracting. A clean 30-sample workload compared
'against a baseline quietly reduced to 4 samples is not a comparison
If WFailed < 0 Or BFailed < 0 Then
    Debug.Print "A run published no evidence - inspect Err, not these counts."
ElseIf WRejected > 0 Or BRejected > 0 Then
    Debug.Print "Backend fallback rejected samples - not a matched pair."
ElseIf WFailed > 0 Or BFailed > 0 Then
    Debug.Print "Read failures occurred - check the status before trusting these."
Else
    NetMedian = cPM.Stats_Median(Work) - cPM.Stats_Median(Base)
    Debug.Print "Net median: " & Format$(NetMedian, "0.000000000") & " seconds"
End If
```

Use `MeasureBaseline`, not `MeasureOverhead_Samples`, when removing the cost of
the `Application.Run` harness.

## 5. Instrument a workflow with checkpoints

```vb
cPM.StartTimer cPM_MethodQPC, False, "Import run"

LoadSourceData
cPM.Checkpoint "Load"

TransformRecords
cPM.Checkpoint "Transform", "22 400 rows"

WriteResults
cPM.Checkpoint "Write back"

Debug.Print cPM.ReportAsText
```

Example output:

```text
CHECKPOINT REPORT | RunLabel=Import run
Seq | Checkpoint | DeltaSeconds | CumulativeSeconds | MethodName | Note
----+------------+--------------+-------------------+------------+------------
  1 | Load       |  1.204881200 |       1.204881200 | QPC        |
  2 | Transform  |  3.771003400 |       4.975884600 | QPC        | 22 400 rows
  3 | Write back |  0.918224100 |       5.894108700 | QPC        |
```

Each column is padded to its widest value, so the report reads as a table in a
fixed-width font.

## 6. Control expensive Excel state

```vb
cPM.TW_Turn_OFF
    ' ... heavy workbook automation ...
cPM.TW_Turn_ON
```

Keep selected settings live by passing an exemption mask:

```vb
cPM.TW_Turn_OFF Except:=TW_Enum.EnableEvents Or TW_Enum.Calculation
```

In production code, call `ResetEnvironment` from the procedure's centralized
cleanup path so timer-resolution and Excel-state ownership are released after
both success and failure.

---

<a id="timing-backends"></a>

# ⏱️ Timing backends

Select a backend with the first argument to `StartTimer`. The default is
`cPM_MethodQPC` (`5`).

| ID | Enum value | Backend | Clock type | Important boundary |
|:-:|---|---|---|---|
| **1** | `cPM_MethodTimer` | VBA `Timer` | Wall-clock seconds since midnight | Midnight and a backward clock adjustment are indistinguishable |
| **2** | `cPM_MethodTickCount` | `GetTickCount` / `GetTickCount64` | Monotonic uptime counter | Win32 wraps after about 49.7 days; Win64 uses `GetTickCount64` |
| **3** | `cPM_MethodTimeGetTime` | `timeGetTime` | Monotonic multimedia timer | Requests 1 ms timer resolution while held; 32-bit counter wraps |
| **4** | `cPM_MethodSystemTime` | `timeGetSystemTime` / `TIME_MS` | Monotonic multimedia time | 32-bit counter wraps; returned format is validated |
| **5** | `cPM_MethodQPC` | `QueryPerformanceCounter` | High-resolution monotonic counter | **Default and recommended** |
| **6** | `cPM_MethodNow` | `Now() * 86400` | Wall clock | Diagnostic/compatibility path; subject to clock changes |

> [!TIP]
> Use QPC unless a target environment gives you a specific reason to select a
> different backend. Inspect `QPC_FrequencyPerSecond_Value` on that environment
> rather than inferring resolution from the formatted nanosecond field.

### Session binding

`StartTimer` resolves a requested backend and commits the new session only after
a valid start value has been captured. `ElapsedSeconds` then resolves against
the active session rather than silently reading an unrelated clock.

In strict mode, an invalid request or failed read raises. In non-strict mode,
the class may fall back to backend 2 during session start and records that
coercion as `cPM_ReadFallbackToMethod2`.

### Enum semantics

The named enums make call sites readable and improve IntelliSense:

```vb
cPM.StartTimer cPM_MethodQPC
cPM.Pause 0.25, cPM_PauseSleep
```

VBA enum parameters nevertheless use `Long` semantics. Separate timer and pause
enums document intent; they do **not** make equal numeric values compile-time
non-interchangeable.

### Rollover handling

On Win32, backends 2–4 expose 32-bit millisecond counters through signed VBA
`Long` values. `UInt32ToDouble` reinterprets the bit pattern as an unsigned
quantity, and `RolloverSeconds` supplies the appropriate wrap period.

The implementation corrects at most one wrap. It cannot recover a session that
spans more than one complete counter period.

---

<a id="measurement-and-statistics"></a>

# 📊 Measurement and statistics

> [!IMPORTANT]
> **Lead with the median and inspect the minimum and tail. Do not report the
> mean alone.** Timing distributions are commonly right-skewed: scheduler
> preemption or background work can move the mean materially while leaving the
> median much more stable.

## Measurement primitives

| Member | Returns | Purpose |
|---|---|---|
| `MeasureProcedure` | `Double()` | Repeatedly runs a trusted named `Public Sub` through `Application.Run`; returns each retained measured sample |
| `MeasureBaseline` | `Double()` | Runs an empty procedure through the same dispatch path for matched-baseline subtraction |
| `MeasureOverhead_Samples` | `Double()` | Samples the near-empty backend timing cycle without `Application.Run` |
| `OverheadMeasurement_Seconds` | `Double` | Legacy arithmetic-mean overhead helper; reports no distribution and can raise |

Measurement uses an isolated `cPerformanceManager` worker so the caller's
active session, checkpoint rows, cached elapsed value, and run label are not
disturbed.

### Measured-cycle classification

Every measured cycle ends in exactly one of three states.

| State | What happened | Counted in |
|---|---|---|
| **Retained** | The requested backend started and the endpoint read succeeded | the returned vector |
| **Rejected** | The requested backend could not start, so the session fell back to backend 2 | `RejectedSamplesOut` |
| **Failed** | The backend started, but the endpoint read failed | `FailedReadsOut` |

The two losses are counted separately because their remedies differ. A failed
read says this host's clock is unreliable; a rejection says this host cannot
start the backend you asked for.

In non-strict mode a failed endpoint read returns zero. Storing that zero would
make the failure appear to be the fastest observation, so it is excluded.

```text
Iterations = Stats_Count(vector) + measured endpoint failures + RejectedSamplesOut
```

`FailedReadsOut` includes warm-up endpoint failures, so it can exceed the
shortfall in the vector. `RejectedSamplesOut` excludes warm-up fallback: every
measured cycle starts and validates a session of its own, so a warm-up fallback
determines no returned observation.

All three harness members — `MeasureProcedure`, `MeasureBaseline` and
`MeasureOverhead_Samples` — report `FailedReadsOut`, `LastFailureStatusOut` and
`RejectedSamplesOut`. They are optional and trailing, so every v1.3.0 call shape
still compiles. When nothing is retained, `ERR_CPM_MEASURE_NO_VALID_SAMPLES` is
raised and its description names the dominant cause.

> [!IMPORTANT]
> **Existing callers: a negative count means no evidence.** Both counts are `-1`
> until the run reaches a publication point — a normal return, or the aggregate
> raise, which publishes before raising. A negative value does not mean nothing
> failed; it means nothing was recorded, and `Err` carries the diagnosis.
> `LastFailureStatusOut` is meaningful only while the counts are non-negative.

> [!CAUTION]
> A non-strict `StartTimer` can still fall back to backend 2 when a start read
> fails. That cycle is **rejected** rather than retained, so every element of a
> returned vector was measured on the backend you requested.
>
> **Existing callers:** on a host that cannot start the requested backend, a
> non-strict run returns a shorter vector, or raises
> `ERR_CPM_MEASURE_NO_VALID_SAMPLES` when nothing survives. A rejected cycle
> also does not dispatch the workload, so a procedure with side effects executes
> fewer times than `Iterations` requested. `StrictMode=True` fails fast instead.

### `Application.Run` contract

The measured target must be a `Public Sub` in a standard module.
`Application.Run` cannot reach:

- `Private` procedures;
- class methods;
- procedures in a module declared `Option Private Module`.

An unqualified name is qualified to the workbook hosting the component, rather
than resolved against whichever workbook happens to be active.

> [!WARNING]
> `ProcedureName` is executable input. Pass a literal or a name controlled by
> trusted code. Do not pass a procedure name read from a worksheet, external
> file, or other untrusted source.

`Application.Run` adds dispatch cost to each measurement. That cost varies by
Excel build, bitness, host load, and project structure. Measure an empty target
through `MeasureBaseline` on the same host and compare medians.

## Statistics contract

All statistics accept a one-dimensional `Double()` vector of non-negative
timing observations up to 1E+15 seconds (about 31.7 million years). NaN, a
negative value or a value above that bound is rejected at the shared
validation gate with `ERR_CPM_STATS_OUT_OF_DOMAIN`, naming the offending index.
Within the bound no statistic can overflow: the mean, the median's midpoint,
the standard deviation's squared deviations and the coefficient of variation
all stay far inside the `Double` range. The 1E+15 bound is v1.4.1 behavior
(#32): v1.4.0 accepts values up to 1E+300, and a large value can then overflow
`Stats_StdDev`.

| Member | Result |
|---|---|
| `Stats_Count` | Observation count; `0` for an uninitialized array |
| `Stats_Min` / `Stats_Max` | Smallest and largest observation |
| `Stats_Mean` | Arithmetic mean |
| `Stats_Median` | Median |
| `Stats_Percentile` | Nearest-rank percentile; the returned value was observed |
| `Stats_StdDev` | Sample standard deviation with `N - 1` divisor |
| `Stats_CoefficientOfVariation` | Sample standard deviation divided by a strictly positive mean |
| `Stats_IsContaminated` | Heuristic: `True` when CV exceeds the threshold, default `0.25` |
| `Stats_Text` | Multiline summary with explicit quality warning |

For a zero-mean non-negative vector, `Stats_CoefficientOfVariation` is
undefined and raises `ERR_CPM_STATS_UNDEFINED_CV`. `Stats_IsContaminated`
fails safe by returning `True`; `Stats_Text` prints that sample validity could
not be established.

### Reading a benchmark

| Signal | Interpretation |
|---|---|
| Median | Primary comparison statistic |
| Minimum | Best observed run or observed near-empty floor; not a hardware-resolution guarantee |
| P95 versus median | Tail sensitivity and interruption evidence |
| CV below `0.05` | Commonly stable, but still host- and workload-dependent |
| CV from `0.05` to `0.25` | Material spread; compare medians and inspect the tail |
| CV above `0.25` | Heuristically contaminated; rerun under cleaner conditions |

These statistics are descriptive, not inferential. A contamination flag is a
reason to inspect or repeat a run, not mathematical proof that a result is
wrong.

---

<a id="excel-application-state"></a>

# 🧹 Excel Application state

`ScreenUpdating`, `EnableEvents`, `DisplayAlerts`, `Calculation`, and `Cursor`
belong to the Excel Application process, not to one workbook or one class
instance.

`cPerformanceManager` therefore delegates ownership to the shared
`M_cPM_TimeWasters` module:

1. the first active session captures the original Application baseline;
2. every manager instance registers its own disable mask;
3. the effective mask is the union of all active requests;
4. removing one instance leaves settings required by other instances suppressed;
5. the last session restores the captured baseline once.

| Flag | `TW_Enum` value | Suppressed value |
|---|---|---|
| Screen updating | `ScreenUpdating` | `False` |
| Event handling | `EnableEvents` | `False` |
| Alert dialogs | `DisplayAlerts` | `False` |
| Recalculation | `Calculation` | `xlCalculationManual` |
| Mouse cursor | `Cursor` | `xlWait` |

### Calculation invariant

`Application.Calculation` is the most delicate flag because Excel can reject or
constrain calculation-mode changes depending on workbook state.

The component distinguishes:

```text
known captured baseline
≠
unknown baseline
≠
xlCalculationAutomatic
```

The documented invariant is that the open-workbook set remains stable while
Calculation suppression is active. If Calculation control cannot be honored,
`TW_CalculationExempted` exposes that outcome rather than inventing a baseline.
From v1.4.1 the exemption lasts for the rest of the shared
scope: a workbook that opens later does not reactivate Calculation control, and
final teardown leaves Calculation as the host has it (#33).

### Cleanup contract

`ResetEnvironment` is the primary explicit cleanup call. `Class_Terminate` is a
best-effort fallback.

A hard VBA `End` statement clears module/class state without running normal
termination logic and can leave Excel visibly suppressed. When no legitimate
Performance Manager session should remain, recover with:

```vb
PM_TW_EndAllSessions
```

Use that recovery procedure deliberately: it ends every shared suppression
session in the VBA project, not merely one instance.

---

<a id="public-api"></a>

# 🧩 Public API

The supported consumer facade is `cPerformanceManager`.

<!-- facts:api-surface -->
The `cPerformanceManager` class exposes **44 unique public members**: 25
Subs/Functions and 19 properties.
<!-- /facts:api-surface -->

The `StrictMode` Get/Let pair is one property, not two members.

v1.4.0 adds no new public member. It widens three existing signatures with
trailing optional parameters, so the count is unchanged and every v1.3.0 call
shape still compiles. v1.4.1 changes no public member or signature.

<details open>
<summary><strong>⏱️ Core timing</strong></summary>

<br>

| Member | Description |
|---|---|
| `StartTimer([Method], [AlignToNextTick], [RunLabel])` | Starts a session and binds the resolved backend |
| `ElapsedSeconds([Method])` | Returns numeric elapsed seconds and updates the valid-read cache |
| `ElapsedTime([Method], [ElapsedSecondsIn])` | Measures and formats, or formats a supplied elapsed value without re-reading |
| `T1` / `T2` / `ET` | Raw start, raw end, and last valid cached elapsed value |
| `ActiveMethodID` / `HasActiveSession` | Active session state |
| `MethodName(Index)` | Human-readable backend label |

</details>

<details>
<summary><strong>📊 Measurement and statistics</strong></summary>

<br>

| Member | Description |
|---|---|
| `MeasureProcedure` | Repeated measurement of a trusted named procedure |
| `MeasureBaseline` | Dispatch-matched empty-procedure baseline |
| `MeasureOverhead_Samples` | Per-cycle backend-overhead vector |
| `Stats_Count` / `Stats_Min` / `Stats_Max` / `Stats_Mean` | Count, extremes, and arithmetic mean |
| `Stats_Median` / `Stats_Percentile` | Robust center and nearest-rank percentile |
| `Stats_StdDev` / `Stats_CoefficientOfVariation` | Sample spread |
| `Stats_IsContaminated` / `Stats_Text` | Quality heuristic and formatted summary |

</details>

<details>
<summary><strong>🧱 Checkpoints and reporting</strong></summary>

<br>

| Member | Description |
|---|---|
| `Checkpoint(Name, [Note])` | Captures one named checkpoint |
| `CheckpointCount` | Number captured in the active run |
| `SetRunLabel(Label)` / `RunLabel` | Sets or reads the current run label |
| `ClearCheckpoints` | Clears checkpoint state without ending the timer session |
| `ReportAsArray` | Returns a two-dimensional report with a header row |
| `ReportAsText` | Returns a readable multiline report |

</details>

<details>
<summary><strong>🔎 Diagnostics and failure state</strong></summary>

<br>

| Member | Description |
|---|---|
| `StrictMode` | Get/Let the error policy; default `True` |
| `LastReadStatus` | Outcome of this instance's most recent timing read |
| `OverheadMeasurement_Seconds` | Legacy mean near-empty overhead helper |
| `OverheadMeasurement_Text` | Formats a measured or supplied mean overhead |
| `QPC_FrequencyPerSecond` / `QPC_FrequencyPerSecond_Value` | QPC frequency as text and number |
| `QPC_Get_SystemTickInterval` / `Get_SystemTickInterval` | QPC and system tick diagnostics |

</details>

<details>
<summary><strong>🧭 Execution control and environment</strong></summary>

<br>

| Member | Description |
|---|---|
| `Pause(Seconds, [Method])` | Four pause strategies; a request of 0 or less, or over 3,600 seconds, returns immediately without pausing |
| `TW_Turn_OFF([Except])` / `TW_Turn_ON` | Shared Application-state suppression |
| `TW_IsActive` / `TW_ActiveSessionCount` | This-instance and shared-session state |
| `TW_CalculationExempted` | Whether Calculation suppression could not be honored |
| `ResetEnvironment` | Releases timer resolution and this instance's TW ownership |

</details>

## Named enums and errors

<!-- facts:error-values -->
| Enum | Values | Purpose |
|---|---:|---|
| `TW_Enum` | 6 | Bitmask values for Application-state exemptions |
| `cPM_TimerMethod` | 7 | Session sentinel plus six timing backends |
| `cPM_PauseMethod` | 4 | Pause strategy names |
| `cPM_ReadStatus` | 6 | Timing-read and fallback outcomes |
| `cPM_Error` | 24 | Named class error values |
| `cPM_TWError` | 7 | Named shared-state/reporting error values |

The production source centralizes **31 named error values** in 2 error enums.
<!-- /facts:error-values -->

No bare `vbObjectError + N` offsets appear in the shipped class or support
module, and the static gate fails when two error values share a number. The
seventh `cPM_TWError` value, `ERR_TW_KEY_SPACE_EXHAUSTED`, is new in v1.4.1
(#35); v1.4.0 has 6 shared-state values and 30 in total.

The enum names are an API readability contract. They do not override VBA's
underlying `Long` calling semantics.

## Internal module surface

`M_cPM_TimeWasters` is declared `Option Private Module`. Its `Public`
procedures are project-visible so the class and test/report infrastructure can
call them, but they are not a second supported cross-project consumer facade.
Only the supported entry points below are meant for callers in the same
project; the others are plumbing for the class or hooks for the tests.

The statistics follow the same split. The `Stats_*` functions on the class are
the supported public wrappers: their signatures, defaults, error numbers and
error sources are the compatibility contract. The `PM_ST_` procedures in
`M_cPM_STATISTICS` are the numerical implementation helpers behind them, with
sample validation and the timing domain in one place; call the wrappers, not
the helpers. The measurement harness works the same way: `MeasureProcedure`,
`MeasureBaseline`, `MeasureOverhead_Samples` and `OverheadMeasurement_Seconds`
are the supported members, and the `PM_MS_` procedures in `M_cPM_MEASUREMENT`
are the loop behind them.

<!-- facts:module-surface -->
`M_cPM_MEASUREMENT` (`Option Private Module`) has **3 Public procedures**: 0
supported entry points, 3 project-internal helpers and 0 test hooks.

`M_cPM_NATIVE_TIMING` (`Option Private Module`) has **3 Public procedures**: 0
supported entry points, 3 project-internal helpers and 0 test hooks.

`M_cPM_REPORTING` (`Option Private Module`) has **1 Public procedure**: 1
supported entry point (`cPM_Report_WriteToRange`), 0 project-internal helpers
and 0 test hooks.

`M_cPM_STATISTICS` (`Option Private Module`) has **10 Public procedures**: 0
supported entry points, 10 project-internal helpers and 0 test hooks.

`M_cPM_TimeWasters` (`Option Private Module`) has **10 Public procedures**: 0
supported entry points, 7 project-internal helpers and 3 test hooks.
<!-- /facts:module-surface -->

`tools/source-roles.json` records each procedure's exposure, and the static
gate fails when a new Public procedure has none.

This distinction matters: a stable public class can remain source-compatible
even if a future release changes the physical set of internal modules that must
be imported. Use the source inventory in the installation guide shipped with
the tag being installed.

---

# 🛡️ Failure contract

## Strict mode

`StrictMode` defaults to `True`.

| Condition | Strict mode | Non-strict mode |
|---|---|---|
| Invalid `StartTimer` method | Raises | Falls back to QPC |
| QPC unavailable or unreadable at start | Raises | Attempts backend 2 before committing |
| Elapsed read before the first `StartTimer` | Raises | Returns `0` with `LastReadStatus = cPM_ReadOK`; check `HasActiveSession` (known v1.4.x limitation, [#66](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/66)) |
| Requested elapsed method differs from session | Raises | Uses the session backend |
| Naturally negative elapsed delta after correction: backend 2 on Win64, or backend 6 | Raises | Returns `0`; status is invalid |
| QPC or system-time endpoint read fails | Raises | Returns `0`; cache remains unchanged |
| Tick alignment exceeds its spin guard | Raises | Returns the current timestamp path |

For backend 1, negative raw deltas receive one-day rollover correction. For
backend 2 on Win32/pre-VBA7 and backends 3 and 4, they receive one 32-bit counter
wrap correction. These paths cannot distinguish a backward step from rollover;
the negative-value helper tests do not establish natural rejection on every
backend. QPC (backend 5) bypasses this validation. See [#65](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/65).

`StartTimer` is transactional: a strict-mode failure does not replace a
previously valid session with a partial one.

## `LastReadStatus`

A numeric zero is not self-describing. Check the status when using non-strict
mode. Before the first successful `StartTimer`, also check `HasActiveSession`:
in v1.4.x the no-session path returns zero with `cPM_ReadOK`. That is a known
limitation, not evidence of a valid zero-duration read. A dedicated no-session
status is tracked in [#66](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/66) for v1.5.0.

| Value | Meaning |
|---|---|
| `cPM_ReadOK` | A valid read completed |
| `cPM_ReadQpcFailed` | `QueryPerformanceCounter` failed |
| `cPM_ReadSystemTimeFailed` | `timeGetSystemTime` failed |
| `cPM_ReadSystemTimeFormatInvalid` | `timeGetSystemTime` returned an unexpected format |
| `cPM_ReadFallbackToMethod2` | Requested start backend failed; backend 2 was bound |
| `cPM_ReadElapsedInvalid` | Corrected elapsed value was still negative |

`LastReadStatus` describes the current instance's own most recent read. The
`MeasureProcedure` worker is released before its vector is returned, so its
endpoint-failure evidence is returned through `FailedReadsOut` and
`LastFailureStatusOut` instead.

Because `LastReadStatus` is per-operation and reset by each read, a start
fallback is gone as soon as `ElapsedSeconds` runs. `ActiveMethodID` is the
durable indicator: compare it against the backend you requested. The harness
does exactly that, and reports rejections through `RejectedSamplesOut`.

---

<a id="architecture"></a>

# 🏗️ Architecture

```mermaid
flowchart TD
    HOST[Workbook or add-in]
    CLASS[cPerformanceManager facade]
    NT["M_cPM_NATIVE_TIMING"]
    ST["M_cPM_STATISTICS"]
    MS["M_cPM_MEASUREMENT"]
    WIN[Windows timing APIs]
    RUN["Trusted Application.Run target"]
    TW["M_cPM_TimeWasters"]
    EXCEL[Excel Application state]
    REPORT["M_cPM_REPORTING (optional)"]
    SHEET[Worksheet report output]

    HOST --> CLASS
    CLASS --> NT
    CLASS --> ST
    CLASS --> MS
    MS -.->|isolated worker| CLASS
    MS --> RUN
    NT --> WIN
    CLASS --> TW
    TW --> EXCEL
    REPORT -->|ReportAsArray| CLASS
    REPORT --> SHEET
```

| Component | Responsibility |
|---|---|
| `cPerformanceManager.cls` | Public facade: timing, measurement, statistics, checkpoints, pauses, diagnostics, and per-instance state |
| `M_cPM_TIMEWASTERS.bas` | Shared Excel Application-state ownership |
| `M_cPM_NATIVE_TIMING.bas` | Windows API declarations and stateless native-counter helpers used by the timing backends |
| `M_cPM_STATISTICS.bas` | Timing-sample domain, validation, sorting and the numerical implementation behind the public `Stats_*` wrappers |
| `M_cPM_MEASUREMENT.bas` | Measurement harness behind the public `Measure*` functions: procedure qualification, isolated worker, warm-up, cycle classification and cleanup |
| `M_cPM_REPORTING.bas` | Optional worksheet report output (`cPM_Report_WriteToRange`) built on `ReportAsArray` |
| `M_cPM_Test.bas` | Interactive regression harness |
| `M_DEMO_BUILDER.bas` | Worksheet/status-bar helpers required by the current regression runner |
| `M_cPM_DEMO.bas` | Demo workbook construction and presentation |
| `M_cPM_USAGE_EXAMPLES.bas` | Curated consumer examples and benchmark targets |
| `vba_lint.py` | Hosted static source-consistency checks |
| `release_provenance.py` | Tag/source/asset hashing and release-evidence manifest |

The class remains the supported facade. The shared module owns process-wide
state because class-local ownership cannot coordinate overlapping instances.

Dependencies point from the class to the modules. The one edge back is
deliberate: `M_cPM_MEASUREMENT` creates a fresh `cPerformanceManager` as an
isolated worker for each run and releases it before returning. It holds no
reference to the calling instance and no state of its own; the armed test
seams stay in the calling instance and are passed in. The worker is
early-bound because a late-bound call would add dispatch cost inside the
measured window.

`M_cPM_REPORTING` sits outside the core: it calls `ReportAsArray` on the class
and no core component calls it, so a core-only project compiles without it.
The static gate fails if a core file calls a `cPM_Report_` procedure.

---

<a id="regression-testing"></a>

# ✅ Regression testing

Import the optional regression dependencies:

```text
src/modules/M_cPM_TIMEWASTERS.bas
src/modules/M_cPM_NATIVE_TIMING.bas
src/modules/M_cPM_STATISTICS.bas
src/modules/M_cPM_MEASUREMENT.bas
src/classes/cPerformanceManager.cls
src/modules/M_cPM_REPORTING.bas
demo/M_DEMO_BUILDER.bas
test/M_cPM_Test.bas
```

Compile, then run:

```vb
Run_cPerformanceManager_RegressionSuite
```

On Windows with desktop Excel, `tools/Invoke-ExcelRegression.ps1` runs the same
steps from an exact, clean checkout. It imports these files into a new
workbook, compiles, runs the suite, reads every case from the log worksheet,
and closes Excel without saving:

```powershell
powershell -ExecutionPolicy Bypass -File tools\Invoke-ExcelRegression.ps1 `
    -ExpectedSha <full commit SHA> -AllowVbomAccess -OutDir ..\excel-evidence
```

It writes a JSON record whose `result` follows the v1.4.0 execution-result
schema. `-RedFile` and `-RedExpectedCase` repeat the run with one component
replaced, to show that a regression case fails without its fix.

To run several commits in one unattended pass, for example the heads of open
pull requests, list them in a JSON manifest outside the repository and run
`tools\Invoke-ExcelBatch.ps1`:

```powershell
powershell -ExecutionPolicy Bypass -File tools\Invoke-ExcelBatch.ps1 `
    -Manifest ..\batch.json -OutDir ..\excel-evidence
```

Each entry runs in its own temporary Git worktree, so the current checkout is
left alone, through that commit's own runner. An entry's red file is built
from Git: `from_ref` takes the component as it is at another commit, and
`find`/`replace` changes one exact text occurrence. The manifest is validated
before Excel starts, and the script ends with a summary and a batch record.
`tools/excel-batch.example.json` is a complete example. Importing
modules needs Excel's *Trust access to the VBA project object model*.
`-AllowVbomAccess` enables it for the current user only for the run, and
restores the previous value afterwards. The runner is local and maintainer-run
(#11); the automated CI gate is tracked in #156.

## Local Excel launchers

Double-click launchers in `tools/` wrap the runner for a supervised local run
on Windows with Git and desktop Excel:

- `Certify-PerformanceManager.cmd` certifies the core suite at the checked-out
  commit;
- `Certify-MeasurementExamples.cmd` also imports and runs the measurement usage
  examples;
- `Certify-TimerRollback.cmd` repeats the suite with the #31 timer-period
  rollback disabled, as a negative control in which only that case must fail;
- `Sync-PerformanceManager-VBA.cmd` replaces the managed modules in a new copy
  of a workbook;
- `Export-PerformanceManager-VBA.cmd` exports a workbook's VBA components with
  a SHA-256 manifest;
- `Build-DemoWorkbook.cmd` builds the demo workbook from the commit, smoke-tests
  every demo action and packages it with `LICENSE` and `NOTICE`;
- `Verify-SyncRefusals.cmd` records that the sync refuses a protected project
  and a component type conflict, and cleans up after itself.

See [local Excel tools](docs/LOCAL_EXCEL_TOOLS.md) and
[Excel certification with a double click](docs/EXCEL_CERTIFICATION.md).

<!-- facts:source-cases -->
The regression module in the current source invokes **94 cases**, and
`TotalSteps` must equal that count. Assertion counts are not derived from the
source: they come from an Excel run, recorded below for each published tag.
<!-- /facts:source-cases -->

The current interactive harness writes detailed case/assertion evidence to a
dedicated worksheet and summarizes the run in the Immediate Window.

## Execution evidence

A regression pass certifies the exact commit, Excel build and Office bitness
that ran it. Each record below names all three, so a reader can tell what was
actually executed rather than inferring it from the source.

### Latest published tagged evidence

<!-- facts:evidence:v1.4.1 -->
| Evidence | v1.4.1 result |
|---|---|
| Tag target | [`189668851754ec10e4c86d02f2e12b16739a54a5`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/commit/189668851754ec10e4c86d02f2e12b16739a54a5) |
| Certified | 2026-11-28 |
| Excel | Microsoft Excel 16.0 build 20527 (16.0.20527.20194) |
| Office bitness | **64-bit** |
| Regression | **93 cases · 861 assertions · 0 failures** |
| Static checks | 31 checks · 0 failures |
| Release workbook | `PERFORMANCE MANAGER.xlsm` |
| Workbook SHA-256 | `60f999e65f86f4dfbd976eab66326424f5f07b8d05deda07458ac1b3ec02778c` |
| Manifest SHA-256 | `02d893480d0f7d98c590ef05359533415d8f41abbf041eebd3cd6b00e941c9d9` |
<!-- /facts:evidence:v1.4.1 -->

From v1.4.1 the workbook is published only inside
`VBA-Performance-Manager-v1.4.1.zip` (SHA-256
`0411b6e167cb4e9556b8ddd11adce462f2120fb83399ecb3b5f39a2fed8f29ec`), with
`LICENSE` and `NOTICE`. The package and the manifest were downloaded from the
release and re-hashed, and each package member matches the build record. The
full record, with the static-gate result, the Excel runner records and the
workbook build, is [docs/releases/v1.4.1/EVIDENCE.md](docs/releases/v1.4.1/EVIDENCE.md).

### Previous published tagged evidence

<!-- facts:evidence:v1.4.0 -->
| Evidence | v1.4.0 result |
|---|---|
| Tag target | [`a5390b4c6ca56ebbd87eca121b5167ee5dc09963`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/commit/a5390b4c6ca56ebbd87eca121b5167ee5dc09963) |
| Certified | 2026-08-31 |
| Excel | Microsoft 365 MSO Version 2607, Build 16.0.20228.20188 |
| Office bitness | **64-bit** |
| Regression | **80 cases · 643 assertions · 0 failures** |
| Static checks | 12 checks · 0 failures |
| Release workbook | `PERFORMANCE.MANAGER.xlsm` |
| Workbook SHA-256 | `4b2c4c4bedc31f70ab6dc48c8e0a0f7ab34db0412182e95b1fa7ad4220704fc5` |
| Manifest SHA-256 | `c5d5438d937b5e67351cd111d0bf405ce8b08ad564c5b8e1961a77984ea7eb2e` |
<!-- /facts:evidence:v1.4.0 -->

Both published assets were downloaded from the release and re-hashed: the
workbook and manifest match the values above, so the upload preserved bytes and
a downloader can verify what they received.

On 16 November 2026 the published workbooks of v1.1.0 to v1.4.0 were
re-issued without the document metadata of the machine they were saved on: a
sensitivity label, a document category, the folder they were saved from and a
print footer (#191). Only those parts changed. The VBA project and every other
part of each workbook are byte-identical, so the certification above still
describes them. The v1.3.0 and v1.4.0 manifests changed only in the workbook
digest. The re-issued assets were downloaded and re-hashed against the values
above. The originally published digests were `5eddd647…` (workbook) and
`d13567b4…` (manifest) for v1.4.0, and `05cb9d79…` and `56c3a199…` for v1.3.0.

> [!NOTE]
> The locally assembled workbook and the uploaded Release asset use different
> names. The manifest records `PERFORMANCE MANAGER.xlsm`; the actual published
> asset name, which downloaders must use, is `PERFORMANCE.MANAGER.xlsm`.

### Earlier published tagged evidence

<!-- facts:evidence:v1.3.0 -->
| Evidence | v1.3.0 result |
|---|---|
| Tag target | [`cbc7ccd8b9ea4988ad325b0dd4019d423c640798`](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/commit/cbc7ccd8b9ea4988ad325b0dd4019d423c640798) |
| Certified | 2026-08-16 |
| Excel | Microsoft 365 MSO Version 2606, Build 16.0.20131.20152 |
| Office bitness | **64-bit** |
| Regression | **72 cases · 511 assertions · 0 failures** |
| Release workbook | `PERFORMANCE.MANAGER.xlsm` |
| Workbook SHA-256 | `5405e100bca16d61e35d5ac67c59cf3a4a2e80dbb63bb97934ef5bc17065005e` |
| Manifest SHA-256 | `6335f2c0bc16d9082600eaf355d690889fab704548894646ebf390cd9e6f8cc9` |
<!-- /facts:evidence:v1.3.0 -->

### Architecture scope

v1.3.0, v1.4.0 and v1.4.1 are executed and certified on Microsoft 365 Excel
**64-bit**. The source retains its Office 32-bit compatibility branches, but no
release has been executed or certified on a real 32-bit Office host, so 32-bit behavior remains
**unverified rather than unsupported**. That assurance gap is tracked in
[#29](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/29), now in v1.5.0
as contributor-dependent work. The maintainer has no 32-bit Office test host;
this gap does not block an otherwise complete release while qualified
contributor evidence is unavailable. No 32-bit execution certification is inferred.

The suite covers, among other areas:

- all six timing backends across start, elapsed, aligned-start, and formatting paths;
- next-tick alignment faults: initial-read failure (#2), and loop-read failure and spin-guard timeout for QPC and method 4 in strict and non-strict mode (#44);
- strict/non-strict validation and injected native-read failures;
- unsigned 32-bit conversion boundaries and backend rollover constants;
- checkpoint growth, cache preservation, delta/cumulative semantics, and exports;
- overlapping TW scopes, termination cleanup, and 75 instance create/destroy cycles;
- Calculation baseline validity, exemptions, overlapping scopes, no synthetic baseline, and sticky exemption across the workbook lifecycle;
- known-vector statistics, order independence, domain validation, and CV policy;
- measurement harness, workbook qualification, dispatch baseline, and failed-read exclusion.

> [!IMPORTANT]
> A regression pass certifies the Excel build and Office bitness that actually
> ran it. Neither the v1.3.0 nor the v1.4.0 evidence above is Office 32-bit
> execution evidence.

---

<a id="static-source-analysis"></a>

# 🔍 Static source analysis

The hosted workflow runs the equivalent of:

```bash
python3 tools/release_state.py --fetch-wiki --wiki-root /tmp/cpm-wiki-input
python3 tools/vba_lint.py --wiki-root /tmp/cpm-wiki-input --json vba-lint-results.json
```

on every pull request, whatever its base, and on every push to `main` and the
release branches. A push to a topic branch is checked by its pull request
instead (#180). The workflow publishes the machine-readable result even when a
check fails.

The first command fetches the wiki commit pinned in `tools/release-state.json`
into a new directory, which must not exist yet; checks 28–30 read it. Without
that input a local run fails those three checks. `PERFORMANCE_MANAGER_WIKI` can
name the checkout instead of `--wiki-root`. See
[release-state checks](docs/RELEASE_STATE.md).

The published certifications above record the checks of their own tags and
are not recertified by later additions.

<!-- facts:static-checks -->
The current development linter performs **32 checks**:

1. no merge-conflict markers;
2. balanced procedure blocks;
3. balanced control blocks;
4. no reserved words used as identifiers;
5. error sources name the correct module;
6. no bare error numbers in shipped production source;
7. no undefined local callees;
8. every test is defined and called;
9. `TotalSteps` matches the executed case count;
10. version stamps agree;
11. native APIs have a single call site;
12. released CHANGELOG sections remain frozen against their tags;
13. strict release-provenance fixtures;
14. tracked VBA components are inventoried, and the installation documents name the core sources in import order;
15. error-handler labels resolve within their procedure;
16. assigned identifiers are declared;
17. workflow actions use immutable pins;
18. tracked binaries are reviewed;
19. Markdown links and anchors resolve;
20. VBA components follow the source rules: `VB_Name` matches the file name, ASCII only, `Option Explicit` and no `Option Base`, no tab or trailing white space, closed string literals;
21. `Declare` statements carry `PtrSafe` under VBA7, and only there, in every compilation profile;
22. procedures and module-level declarations state Public, Private or Friend;
23. no public name is defined in two standard modules;
24. VBA source layout matches `tools/vba_format.py`;
25. release changelog sections agree with tags;
26. release comparison links form the tag chain;
27. README current-release claims agree with tags;
28. wiki input matches its pinned revision;
29. wiki current-release badges agree with tags;
30. current-status blocks agree with release evidence;
31. tracked documentation, configuration and templates name no other repository, and name or refer to the maintainer only where `tools/wording-allowlist.json` allows it;
32. README facts match their sources.
<!-- /facts:static-checks -->

The checks cover every tracked `.bas`, `.cls` and `.frm` export under `src/`,
`test/` and `demo/`, read from `git ls-files`, so a new component is checked
as soon as it is committed. Check 14 fails when a tracked export lies outside
those directories, when a role file (class, time-waster module, regression
module) is missing, or when release provenance does not hash exactly the
tracked components. It also builds the source inventory
(`tools/source_inventory.py`) and fails when a component has no core or
optional role in `tools/source-roles.json`, when a Public procedure of a
shipped standard module has no exposure there, when two error values share a
number, or when [INSTALLATION.md](INSTALLATION.md) and the quick start do not
name the core sources in the manifest's import order. Release provenance reads
its required and optional files from the same manifest.

Check 18 treats a tracked file as binary when `.gitattributes` unsets `text`
for it or it contains a NUL byte. Such a file passes only as a UserForm `.frx`
beside its `.frm`, or through an entry in `tools/binary-allowlist.json` that
records its SHA-256 and a reason. A committed workbook or a changed image
therefore fails until its entry is reviewed and updated.

Check 19 resolves every relative link in the tracked Markdown files, and every
`#anchor` against the target file's headings (GitHub's slug rules) and explicit
`<a id>` anchors. External links are requested weekly by the link-check
workflow (`python tools/markdown_links.py --external`), and never block a merge.
Dependabot proposes updates to the pinned actions and the hash-locked Python
requirements, and an OpenSSF Scorecard workflow reports the default branch's
supply-chain posture to code scanning. A CodeQL workflow scans the workflows
and the Python tooling on every pull request, whatever its base, on pushes to
`main` and the release branches, and weekly.

Checks 20–24 apply per-component source rules to every tracked export, in
each conditional-compilation profile that checks 15 and 16 model (pre-VBA7,
VBA7-Win32, VBA7-Win64):

- `VB_Name` matches the file name (case is not compared, as in VBA and on
  Windows), and the source is ASCII, declares `Option Explicit` before its
  first procedure, never uses `Option Base`, and has no tab, no trailing white
  space and no unclosed string literal;
- every reachable `Declare` carries `PtrSafe` under VBA7, and none carries it
  before VBA7, where it does not compile;
- every procedure and module-level declaration states Public, Private or
  Friend (`Dim` and `Global` at module level fail);
- no public name (procedure, variable, constant, `Declare`, `Type`, `Enum` or
  `Enum` member) is defined in two standard modules, which Excel reports as an
  ambiguous name;
- the layout matches `tools/vba_format.py`.

The formatter changes whitespace only. It produces CRLF line ends with one
final line end, removes trailing white space, expands indentation tabs, keeps
procedure declarations, their End statements and labels in column 0, and puts
one or two blank lines after each End. `python3 tools/vba_format.py --check`
fails without writing; `--write` rewrites the files that differ, which are then
re-imported into the VBE.

Check 31 reads every tracked text file except source code (Python,
PowerShell, command scripts and VBA exports). It fails on a link to, or an
`owner/repo#N` reference into, another repository, usually text copied from
another project; on the maintainer's name or GitHub login, apart from this
repository's own address; and on third-person wording such as "the
maintainer" or "the owner". Legitimate uses are listed in
`tools/wording-allowlist.json` by path, kind and, where it narrows the entry,
a text the line must contain, each with a reason: attribution, notices, the
security and conduct contacts, assignee configuration, frozen release records,
and the documents written for contributors, where "the maintainer" names a
role. An entry that excuses nothing fails, so the list stays current.

Check 32 keeps this README's facts in rendered blocks, marked
`<!-- facts:NAME -->`. Derived facts come from the source: the version in
`VERSION`, the regression module's case count, the check list in
`tools/gate_checks.py`, which the gate must run exactly and in order, and the
public member, module procedure and named-value counts of the source
inventory.
Certified facts come only from `tools/certified-evidence.json`, one record per
published tag, bound to the tag's commit. The tool never writes that file, so
a source change cannot rewrite historical evidence. A stale block fails; run
`python3 tools/readme_facts.py --write` to render it.

Issues are filed through issue forms (bug, feature, documentation). Each form
sets one priority label, assigns the maintainer, and asks for the issue's
dependencies and an optional target date. Labels are kept as data in
`tools/labels.json`: the labels-sync workflow creates and updates them on the
default branch, and a weekly drift check fails when the live labels differ.
Milestones plan issues, not pull requests, so a workflow removes any milestone
set on a pull request.

The issue-triage workflow audits every open issue, read-only, on issue and
milestone events and weekly. Each issue needs:

- the maintainer as assignee;
- exactly one priority label;
- an open milestone;
- a Schedule target date on or before the milestone's due date;
- a Dependencies section whose `#` references exist.

The same workflow runs `tools/maintenance_audit.py`, which checks the tracking
state against evidence (#211):

- a closed issue of an open milestone needs a closure reason, and, when closed
  as completed, ticked acceptance criteria and closing evidence (a merged pull
  request, a closing commit or a "Done in #N" line);
- an open issue must not have every acceptance box ticked, a closed
  dependency not marked as met, a `blocked` label without an open dependency,
  a priority prefix in its title, or a link to a missing issue, pull request
  or default-branch file of this repository;
- no review thread may stay unresolved on a merged or closed pull request,
  and no outdated thread on an open one may go unanswered.

The checks that need judgement, such as whether criteria are really met,
duplicates and notifications, are a manual procedure in
[docs/MAINTENANCE_AUDIT.md](docs/MAINTENANCE_AUDIT.md), which also records
each run. [RELEASING.md](RELEASING.md) requires a recorded run before each
candidate is frozen.

`tools/repository-settings.json` records the repository settings baseline:
general options and merge methods, the security features, and the rulesets
with their required checks. `python tools/repository_settings.py` previews the
differences, `--apply` applies them through the maintainer's authenticated
GitHub CLI, `--verify` fails on any difference, and `--evidence DIR` writes a
dated JSON record of the run. GitHub enables Dependabot security updates
asynchronously, through their own endpoint, so `--apply` re-reads the settings
up to five times, three seconds apart, before it reports a difference. The
Actions settings are read and compared, never written: a difference there is
set in Settings → Actions → General. A daily settings-drift workflow runs
`--verify --token-scope workflow` with its read-only token: it fails on drift in
what that token can read and lists the rest as not checked in the job summary,
never as a match.

The two compile-safety checks (15 and 16) scan production, regression and demo
exports with separate Windows conditional-compilation profiles and
fixture-backed grammar.
See [scope, limitations and verification](docs/COMPILE_SAFETY_CHECKS.md).

The tools need Python 3.11 or later; the static gate itself uses only the
standard library. CI runs the exact version in `.python-version`, and a
non-required job reruns the tools on the 3.11 floor. The workflow hardening
rules (fixed runner images, job timeouts, read-only tokens by default,
`persist-credentials: false`, the single Python pin) are checked by
`tools/test_workflow_controls.py`, which needs PyYAML from the hash-locked
`tools/requirements-ci.txt`.

Every tool test runs through unittest discovery, so a new `tools/test_*.py`
file runs without further wiring:

```bash
python -m pip install --only-binary=:all: --require-hashes \
    -r tools/requirements-ci.txt -r tools/requirements-quality.txt
python -m unittest discover -s tools -p "test_*.py"
ruff check tools
mypy
```

CI also runs Ruff, strict mypy (configured in `pyproject.toml`) and a
checksum-verified actionlint over the workflows. Ruff and mypy come from the
hash-locked `tools/requirements-quality.txt`.

The pin check follows every `uses:` reference reachable from
`.github/workflows/`, including steps inside local composite actions. External
actions and reusable workflows must name a full 40-hex commit SHA and Docker
actions a complete `@sha256:` digest, each with a trailing version comment
(`# v4.4.0`). Constructs the scanner does not model fail the check rather than
being skipped. Run its fixtures with `python tools/test_workflow_pins.py`.

> [!CAUTION]
> Static source analysis does **not** establish VBE import success, VBA
> compilation, Excel object-model behavior, Windows API runtime behavior,
> Office-bitness behavior, regression execution, or workbook packaging
> correctness. Local real-Excel runs come from the maintainer runner (#11); an
> automated CI execution gate is tracked in
> [#156](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/156).

---

## 🧪 Demo workbook

<p align="center">
  <img width="100%"
       alt="VBA Performance Manager regression results worksheet"
       src="images/cPM Test Results.png">
</p>

The macro-enabled demo workbook is distributed from
[GitHub Releases](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases)
rather than maintained as an opaque binary in the source tree. From v1.4.1
(#72) it is published only inside `VBA-Performance-Manager-vX.Y.Z.zip`, as
`PERFORMANCE MANAGER.xlsm` together with `LICENSE` and `NOTICE`; keep all
three together when redistributing it. The workbook is built from the tagged
commit by `tools\Build-DemoWorkbook.cmd`.
v1.4.0 and earlier published the bare `PERFORMANCE.MANAGER.xlsm`. See
[verifying a release package](INSTALLATION.md#release-workbook-package).

It is useful for:

- exploring the six timing backends;
- running the regression suite in Excel;
- viewing checkpoint and statistics output;
- testing TW state suppression and recovery;
- validating the actual workbook asset published with a release.

The release workbook is not a deterministic source-to-binary build product.
Its SHA-256 proves the identity of the downloaded file, not how it was assembled.
Building the workbook from the exact commit is tracked in
[#87](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/87).

---

## 📦 Repository structure

```text
VBA-PERFORMANCE_MANAGER/
├─ .github/
│  ├─ ISSUE_TEMPLATE/         # issue forms: bug, feature, documentation
│  ├─ PULL_REQUEST_TEMPLATE.md
│  ├─ dependabot.yml
│  └─ workflows/              # static checks, CodeQL, issue triage, labels
│                             # sync and drift, pull-request milestones, link
│                             # check, Scorecard, daily traffic export,
│                             # settings drift
├─ demo/
│  ├─ M_DEMO_BUILDER.bas
│  ├─ M_cPM_DEMO.bas
│  └─ M_cPM_USAGE_EXAMPLES.bas
├─ docs/
│  ├─ assets/                 # website images and their provenance
│  ├─ releases/               # per-release plans and evidence
│  ├─ COMPILE_SAFETY_CHECKS.md
│  ├─ EXCEL_CERTIFICATION.md
│  ├─ LOCAL_EXCEL_TOOLS.md
│  ├─ MAINTENANCE_AUDIT.md
│  ├─ RELEASE_STATE.md
│  ├─ TEMPLATE_ADAPTATIONS.md
│  ├─ TRAFFIC_HISTORY.md
│  ├─ WEBSITE.md
│  ├─ index.html              # project website (GitHub Pages)
│  └─ sitemap.xml
├─ images/
├─ src/
│  ├─ classes/
│  │  └─ cPerformanceManager.cls
│  └─ modules/
│     ├─ M_cPM_MEASUREMENT.bas
│     ├─ M_cPM_NATIVE_TIMING.bas
│     ├─ M_cPM_REPORTING.bas
│     ├─ M_cPM_STATISTICS.bas
│     └─ M_cPM_TIMEWASTERS.bas
├─ test/
│  └─ M_cPM_Test.bas
├─ tools/
│  ├─ vba_lint.py             # the static gate
│  ├─ gate_checks.py          # the gate's ordered check list
│  ├─ readme_facts.py         # renders this README's facts blocks
│  ├─ release_provenance.py   # release package and manifest verifier
│  ├─ source_inventory.py     # API, error, test and source-role inventory
│  ├─ source-roles.json       # core/optional roles, module-procedure exposure
│  ├─ maintenance_audit.py    # closed/open issue and review-thread audit
│  ├─ Invoke-Excel*.ps1       # local real-Excel runner and batch runner
│  ├─ *.cmd                   # double-click Excel certify/sync/export launchers
│  ├─ labels.json             # issue labels: names, colours, descriptions
│  ├─ binary-allowlist.json   # reviewed tracked binaries
│  ├─ wording-allowlist.json  # allowed repository and maintainer wording
│  ├─ requirements-*.txt      # hash-locked CI dependencies
│  └─ test_*.py               # tool tests, run by unittest discovery
├─ .python-version
├─ pyproject.toml
├─ CHANGELOG.md
├─ CODE_OF_CONDUCT.md
├─ CONTRIBUTING.md
├─ INSTALLATION.md
├─ LICENSE
├─ NOTICE
├─ README.md
├─ RELEASING.md
├─ SECURITY.md
└─ VERSION
```

Exported VBA source uses CRLF in the repository policy; cross-platform
documentation, workflows, and Python tooling use LF. Office binaries are
treated as binary artifacts.

---

<a id="requirements"></a>

# 💻 Requirements

| Requirement | Detail |
|---|---|
| Host | Microsoft Excel desktop for **Windows** |
| VBA project | Macro-enabled workbook (`.xlsm` / `.xlsb`) or add-in (`.xlam`) |
| Office bitness | Source contains VBA7 / Win64 branches for 32-bit and 64-bit Office. Certified on 64-bit; 32-bit unverified ([#29](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/29)) |
| References | None required; `Scripting.Dictionary` is late-bound |
| Third-party runtime | None |
| Windows APIs | Uses OS-provided `kernel32` and `winmm` timing APIs |
| Macro policy | VBA execution and source import must be permitted by the host organization |

### Office/VBA support policy (v1.4.1)

This patch retains the existing Windows desktop Excel source-compatibility
contract, including **pre-VBA7 legacy 32-bit**, **VBA7 Win32** and **VBA7 Win64**.
It does not impose a new Office 2010/VBA7 minimum or remove older-host branches.
Pre-VBA7 compatibility is retained on a best-effort, execution-unverified basis;
it is not a promise that every older Office release works.

| Runtime family | Source compatibility | Execution evidence |
|---|---|---|
| Pre-VBA7, legacy 32-bit (Office 2007-era and earlier) | Retained; statically reviewed conditional profile | No real-host certification; no oldest certified release established |
| VBA7, 32-bit | Retained; statically reviewed conditional profile | No real-host certification; contributor evidence tracked in #29 |
| VBA7, 64-bit | Retained | Only the exact builds and source SHAs in [Execution evidence](#execution-evidence) are certified |

**Minimum-version boundary:** no numeric oldest Office release is certified.
The supported source families above are explicit; each release's evidence
names the exact Microsoft 365 Excel 64-bit build it ran on, not a blanket
certification of all VBA7 hosts. Static review does not establish a minimum
working Office version.

For an older-host certification, a contributor must import the exact candidate
sources into a clean workbook, compile, run the full suite and applicable native
backend paths, and retain the SHA, Excel build, Office bitness, assertions,
failures and cleanup outcome. A VBA7 32-bit result does not certify pre-VBA7.
[The release procedure](RELEASING.md#legacy-host-evidence) defines that route.
#29 remains contributor-dependent v1.5.0 work and does not block this patch.
Any future removal of a retained family requires an explicit compatibility and
versioning decision; an incompatible removal cannot silently ship in v1.4.1.

There is no official Performance Manager `.xlam` distribution. You may embed
the source in your own add-in, but that host is built and maintained by you.

---

<a id="limitations"></a>

## ⚠️ Known limitations and boundaries

### Platform and bitness

- The supported host is Windows desktop Excel. Backends 2–5 use Windows APIs.
- The source contains 32-/64-bit conditional branches, but v1.3.0, v1.4.0 and
  v1.4.1 were executed and certified only on 64-bit Office, so 32-bit behavior
  remains unverified.
- Shared unsigned arithmetic tests reduce the untested 32-bit surface; they do
  not replace a real 32-bit Excel run. Support is unchanged;
  contributor-provided verification is tracked in
  [#29](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/29) for v1.5.0.

### Changed in v1.4.1

Behavior that differs from v1.4.0, consolidated. The authoritative ledger is
[CHANGELOG.md](CHANGELOG.md).

| Area | v1.4.0 | v1.4.1 |
|---|---|---|
| `ElapsedTime` range | A supplied value above 2,147,483,647 seconds raises a VBA overflow | 0 to 1E+15 seconds formatted exactly; values outside are clamped to that range ([#30](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/30)) |
| Statistics domain | Values up to 1E+300 accepted, so a large value can overflow `Stats_StdDev` | Values above 1E+15 seconds raise `ERR_CPM_STATS_OUT_OF_DOMAIN` ([#32](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/32)) |
| TW instance keys | The shared key seed overflows after 2,147,483,647 keys | Counts exactly to 1E+15 keys, then raises `ERR_TW_KEY_SPACE_EXHAUSTED` (`vbObjectError + 2204`) ([#35](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/35)) |
| Aligned method-3 start | A strict alignment timeout leaves the 1 ms timer period requested | The period that attempt acquired is released before the original error is re-raised ([#31](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/31)) |
| Calculation exemption | Once a workbook reappears, a later begin, update or end can force Calculation back to Manual, and teardown can restore a stale baseline | The exemption lasts for the rest of the shared scope; an exempt scope never reads, writes or restores Calculation ([#33](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/33)) |
| Demo buttons (demo module only) | A button built without an action macro raises Excel's "Cannot run the macro" | `DEMO_DemoButton_NotAssigned` shows a message naming the button and changes no state ([#73](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/73)) |

### Changed in v1.4.0

Behavior that differs from v1.3.0, consolidated. The authoritative ledger is
[CHANGELOG.md](CHANGELOG.md).

| Area | v1.3.0 | v1.4.0 |
|---|---|---|
| Vector homogeneity | A non-strict start fallback was retained, so one vector could mix backends | A fallback cycle is rejected; every retained element used the requested backend ([#23](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/23)) |
| Evidence outputs | `MeasureProcedure` only, two outputs | All three harness members, three outputs each ([#23](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/23), [#27](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/27), [#28](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/28)) |
| Unpublished evidence | Outputs read `0`, indistinguishable from a clean run | Outputs read `-1` until a publication point ([#23](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/23)) |
| Workbook qualification | Apostrophes unescaped | Escaped; outer spaces trimmed ([#25](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/25)) |
| Legacy overhead mean | Failed reads added as zeros, denominator unchanged | Mean of retained samples; can raise ([#24](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/24)) |
| Legacy overhead text | Propagated every error | Renders `undefined (...)` for the no-valid-sample condition only ([#24](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/24)) |
| Enum documentation | Claimed compile-time type safety | States VBA `Long` semantics ([#26](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/26)) |

Passages marked **Existing callers** above are the changes that can alter what
working code does.

### Timing and measurement

- Backend 1 cannot distinguish midnight rollover from a backward wall-clock
  adjustment; both appear as a negative raw delta and receive one-day correction.
- Rollover correction handles one wrap only.
- Enforcing backend homogeneity costs samples. A non-strict cycle that falls
  back is rejected, so a host that cannot start the requested backend yields a
  shorter vector or a raise, and a rejected cycle does not dispatch the
  workload. `StrictMode=True` fails fast instead.
- Harness failure evidence is opt-in. A caller who omits `FailedReadsOut`,
  `LastFailureStatusOut` and `RejectedSamplesOut` cannot distinguish a clean run
  from one degraded by read failures or backend rejections.
- `OverheadMeasurement_Seconds` remains the legacy mean-only path. It now
  averages retained samples and can raise, but it still reports no distribution.
  Prefer `MeasureOverhead_Samples` with `Stats_Text` for anything you will act
  on.
- `ElapsedTime` formats exactly only from 0 to 1E+15 seconds; a supplied value
  outside that range is clamped to it, not reported as an error (v1.4.1; #30).
- Statistics accept timing observations up to 1E+15 seconds only. That bound
  keeps every statistic free of overflow, but a larger value is rejected rather
  than computed (v1.4.1; #32).

### Excel and Windows state

- `Application.Run` dispatch cost is part of each `MeasureProcedure` sample.
- `Application.Run` targets are trusted executable input, not data.
- `timeBeginPeriod(1)` affects timer resolution beyond this class while the
  request is held. `ResetEnvironment` balances the request during normal cleanup.
- A hard VBA `End` bypasses `Class_Terminate`.
- Calculation suppression assumes a stable open-workbook set for the lifetime
  of the shared scope.
- `Pause` method 3 skips `Application.Wait` when less than two seconds remain,
  so requests under about two seconds behave like method 2. Methods 3 and 4
  bound every coarse wait by `Timer`, so neither overshoots by more than
  `DoEvents` granularity.
- `Pause` returns immediately, without pausing or raising, for a request of 0
  or less or over 3,600 seconds.
- The nanosecond group in `ElapsedTime` is formatting precision, not a claim of
  nanosecond clock resolution.

### Assurance and release trust

- Hosted CI currently performs static source analysis only; it does not run
  Excel. An automated Excel gate is tracked in
  [#156](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/156).
- The v1.3.0, v1.4.0 and v1.4.1 tags and tagged commits are unsigned.
- From v1.4.1 the release workbook is built from the tagged commit by a local
  launcher on the maintainer's Excel, not in CI, and the build is not
  byte-reproducible. Building the workbook under test in CI is tracked in
  [#87](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/87).
- Published hashes establish file identity, not cryptographic authorship or reproducible build provenance.
- GitHub Release assets are technically mutable; stronger signing, attestation,
  and immutability controls are tracked in
  [#43](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/43).

---

## 🆘 Recovery and troubleshooting

| Symptom | Recommended action |
|---|---|
| Excel remains suppressed after an error | Run the owning instance's cleanup path; if no valid shared session remains, call `PM_TW_EndAllSessions`; restart Excel if the captured baseline was lost or ownership is uncertain |
| A non-strict elapsed call returns `0` | Inspect `LastReadStatus`; do not assume a genuine zero-duration result |
| QPC fails in strict mode | Preserve the error/status evidence; select another backend only as an explicit policy decision |
| `Stats_Count` is below requested iterations | Inspect `FailedReadsOut`, `RejectedSamplesOut` and `LastFailureStatusOut`. A rejection means the requested backend could not start on this host; a failed read means the clock is unreliable |
| A measurement call raised and the counts read `-1` | That is the not-published sentinel: the run ended before any cycle was classified, so no evidence exists. Read `Err.Number` and `Err.Description` instead |
| A session reports `cPM_ReadOK` but timings look wrong | `LastReadStatus` describes the most recent read and is reset by each one, so a start fallback is gone once `ElapsedSeconds` runs. Compare `ActiveMethodID` against the backend you requested |
| `MeasureProcedure` cannot find a target | Confirm it is a `Public Sub` in a standard module and that the workbook qualification is correct |
| Workbook name contains an apostrophe | Handled automatically. To target a *different* workbook, escape it yourself: `'O''Brien.xlsm'!ProcedureName` |
| Calculation was not suppressed | Check `TW_CalculationExempted` and the stable-open-workbook invariant |
| Regression module does not compile | Confirm `demo/M_DEMO_BUILDER.bas` is imported; the harness calls its `DEMO_*` and `Demo_SB_SetProgress` helpers |
| State is uncertain after a hard `End` or VBA reset | Save work, close every Excel window, confirm `EXCEL.EXE` exits, restart Excel, and rerun validation in a controlled workbook |

For fuller procedures, see
**[INSTALLATION.md — Troubleshooting](INSTALLATION.md#-troubleshooting)**.

---

## 📚 Documentation

| Resource | Purpose |
|---|---|
| [README.md](README.md) | High-level contract, usage, architecture, assurance, and limitations |
| [INSTALLATION.md](INSTALLATION.md) | Source import, validation, upgrade, recovery, and removal |
| [CHANGELOG.md](CHANGELOG.md) | Released behavior and compatibility history |
| [SECURITY.md](SECURITY.md) | Security model, private reporting, trusted inputs, runner and release boundaries |
| [RELEASING.md](RELEASING.md) | Maintainer-only exact-SHA release procedure and evidence chain |
| [CONTRIBUTING.md](CONTRIBUTING.md) | Source and validation standards, and the maintainer workflow |
| [Local Excel tools](docs/LOCAL_EXCEL_TOOLS.md) | Double-click certify, sync and export launchers |
| [Excel certification](docs/EXCEL_CERTIFICATION.md) | Supervised local certification run and the timer-rollback negative control |
| [Release-state checks](docs/RELEASE_STATE.md) | How the gate checks release claims against tags and the pinned wiki |
| [Maintenance audit](docs/MAINTENANCE_AUDIT.md) | The pre-release audit of issues, review threads and wording, and its recorded runs |
| [Project website](docs/WEBSITE.md) | The GitHub Pages landing page: publishing and maintenance |
| [Traffic history](docs/TRAFFIC_HISTORY.md) | The daily traffic export behind the clones, visitors and visits badges |
| [Regression suite](test/M_cPM_Test.bas) | Executable Excel/VBA behavioral verification |
| [Static linter](tools/vba_lint.py) | Machine-readable source consistency checks |
| [GitHub Releases](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases) | Published workbook and release manifest assets |
| [Wiki](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/wiki) | Extended API, timing, benchmarking, architecture, and testing guidance |

The Wiki is useful extended documentation, but branch source and root documents
are the immediate reference for changes made after its last reviewed baseline.

---

<a id="release-status"></a>

# 🧭 Release status

<!-- release-state -->
Latest release: v1.4.1
Release status: published
Development static checks: 32
Execution evidence: 64-bit only
32-bit follow-up: #29, v1.5.0, contributor-dependent
<!-- /release-state -->

## v1.4.1 — latest tagged release

Published on **2026-11-28**, v1.4.1 hardens the v1.4.0 runtime at its
boundaries:

- `ElapsedTime` formats 0 to 1E+15 seconds exactly and never overflows (#30);
- an aligned method-3 start releases its timer period on a strict timeout (#31);
- statistics reject observations above 1E+15 seconds instead of overflowing (#32);
- a Calculation exemption lasts for the rest of the shared scope (#33);
- the shared TW key space counts to 1E+15 and then raises
  `ERR_TW_KEY_SPACE_EXHAUSTED` (#35);
- next-tick alignment faults are covered in strict and non-strict mode (#44).

The assurance chain grew with it: fail-closed release provenance (#51),
compile-safety checks (#45), pinned workflow actions (#46), a local real-Excel
runner (#11), and a demo workbook rebuilt from source and published with
`LICENSE` and `NOTICE` (#47, #72). See [CHANGELOG.md](CHANGELOG.md), the
[v1.4.1 Release](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases/tag/v1.4.1)
and its [evidence record](docs/releases/v1.4.1/EVIDENCE.md).

<!-- facts:summary:v1.4.1 -->
The release is bound to tag target `189668851754ec10e4c86d02f2e12b16739a54a5`
and certified on 64-bit Excel with **93 cases, 861 assertions and 0 failures**,
plus **31/31** static checks.
<!-- /facts:summary:v1.4.1 -->

## v1.4.0 — previous tagged release

Published on **2026-08-31**, v1.4.0 delivered backend-homogeneous measurement,
complete failure/rejection evidence across all three measurement APIs, validated
legacy overhead calculation, and robust workbook-name qualification.

<!-- facts:summary:v1.4.0 -->
The release is bound to tag target `a5390b4c6ca56ebbd87eca121b5167ee5dc09963`
and certified on 64-bit Excel with **80 cases, 643 assertions and 0 failures**,
plus **12/12** static checks.
<!-- /facts:summary:v1.4.0 -->

See [CHANGELOG.md](CHANGELOG.md) and
the [v1.4.0 Release](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases/tag/v1.4.0).

Real Office 32-bit execution remains unverified and is tracked in
[#29](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/29); this is
an assurance limitation, not a claim that 32-bit source support was removed.

## v1.3.0 — earlier tagged release

Published on **2026-08-16**, v1.3.0 focused on enforceable consistency, named
API values, failure observability, honest statistics, and release provenance.

Material additions and corrections included:

- hosted static source analysis with machine-readable output;
- named timer, pause, read-status, and error values;
- dispatch-matched `MeasureBaseline`;
- worker failure metadata on `MeasureProcedure`;
- exclusion of failed endpoint reads from retained vectors;
- finite, non-negative timing-vector validation;
- explicit undefined-CV behavior for non-positive means;
- deterministic workbook qualification for unqualified `Application.Run` names;
- release-source and asset provenance tooling.

See [CHANGELOG.md](CHANGELOG.md) for the complete released record and the
[v1.3.0 Release](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/releases/tag/v1.3.0)
for the published workbook and manifest.

## v1.5.0 — next development cycle

v1.5.0 covers modularization and release trust: the automated CI Excel gate
([#156](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/156)),
contributor-provided Office 32-bit evidence
([#29](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/29)) and
the official add-in artifact
([#48](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/issues/48)). See the
[v1.5.0 milestone](https://github.com/danielep71/VBA-PERFORMANCE_MANAGER/milestone/5).

---

## 🔐 Security and trust

This project executes VBA inside Excel, calls Windows system timing APIs,
controls process-wide Excel settings, and can dispatch trusted procedures
through `Application.Run`.

Before using it in a business-critical workbook:

- review the exact tagged source you intend to import;
- pass only trusted procedure names to measurement APIs;
- follow your organization's macro-signing and deployment policy;
- validate the exact Excel build and Office bitness used in production;
- verify release-asset SHA-256 values after download;
- understand the shared Application-state and timer-resolution boundaries;
- do not treat the component as a sandbox or authorization boundary.

Report suspected vulnerabilities privately. Do not publish exploit workbooks,
credentials, client files, or sensitive runner details in a public issue.

See **[SECURITY.md](SECURITY.md)** for the complete policy.

---

## 📌 Status

The latest tagged source is suitable for controlled Windows Excel/VBA
environments when the documented timing, bitness, `Application.Run`, and shared
Application-state boundaries are respected.

The repository deliberately separates:

```text
source consistency
≠
Excel execution
≠
Office-bitness certification
≠
release-workbook identity
≠
reproducible source-to-binary provenance
```

That distinction is part of the product contract, not a footnote.

---

## 👤 Author

**Daniele Penza**

[![GitHub](https://img.shields.io/badge/GitHub-danielep71-181717?style=for-the-badge&logo=github)](https://github.com/danielep71)

## 📄 License

Licensed under the [Apache License, Version 2.0](LICENSE). See [NOTICE](NOTICE)
for the attribution notice that redistributions must carry.

Releases up to and including v1.4.0 were published under the MIT License, and
copies obtained under those terms remain MIT-licensed. Later changes are
licensed under Apache 2.0.

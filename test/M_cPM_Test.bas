Attribute VB_Name = "M_cPM_Test"

Option Explicit     'Force explicit declaration of all variables

'
'===============================================================================
' MODULE: M_cPM_Test
'===============================================================================
' PURPOSE
'   Full regression test suite for cPerformanceManager and its required
'   companion module M_cPM_TimeWasters
'
' WHY THIS EXISTS
'   A simple smoke test is useful, but it is not sufficient for a component
'   whose behavior depends on:
'
'     - multiple timing backends
'     - session-bound validation rules
'     - strict vs non-strict behavior
'     - diagnostic / reporting helpers
'     - explicit environment cleanup
'     - shared Excel Application-state coordination
'
'   This module therefore provides:
'
'     - isolated test cases
'     - reusable assertion helpers
'     - suite-level counters and summary output
'     - a dedicated worksheet log for durable regression evidence
'     - validation of both success paths and error / fallback paths
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   Run_cPerformanceManager_RegressionSuite resets the suite counters,
'   rebuilds the regression worksheet, runs the cases in a fixed order and
'   prints the summary. Within each case:
'     - Case_Begin opens the case and Case_Finalize closes it, writing one
'       summary row and one Immediate Window line
'     - the Test_Assert_* helpers count every assertion; a failed one is
'       written to the failure-detail area by LogFailureDetail
'     - an unexpected error is recorded as one failure by
'       RecordUnexpectedError
'
' ERROR POLICY
'   Each case traps its own unexpected errors and records them as failures.
'   The runner captures a runner-level error, restores the shared and
'   Application state, and then re-raises the original error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters
'   - M_cPM_REPORTING, for the worksheet report case (cPM_Report_WriteToRange)
'   - M_DEMO_BUILDER, for the worksheet and status-bar presentation helpers:
'       DEMO_Build_DemoTemplate, DEMO_Begin_FastMode, DEMO_End_FastMode,
'       DEMO_Write_BandHeader, DEMO_Set_RangeBorder, Demo_SB_SetProgress,
'       Btn_Click, the COLOR_SUBHEADER constant and the tDemoFastModeState type
'   - Excel Application object model
'
' NOTES
'   - Place this code in a STANDARD MODULE
'   - The class name must be exactly: cPerformanceManager
'   - The companion TW manager module must already be imported and compiled
'   - Results are written to a dedicated worksheet log and summarized in the
'     Immediate Window
'   - Eleven class members are declared Friend rather than Private so that the
'     suite can reach them directly:
'       * arithmetic helpers: UInt32ToDouble, Elapsed_Validate and
'         RolloverSeconds
'       * test seams: Test_QualifyProcedureNameFor and the Test_Force*
'         failure-injection members
'   - cPM_Test_Workload must remain Public. Application.Run, used by
'     MeasureProcedure, cannot reach Private procedures
'   - This suite assumes the class surface of the VERSION below, where:
'       * MethodName(2) returns "GetTickCount / GetTickCount64"
'       * ElapsedTime supports formatting an already measured elapsed value
'       * OverheadMeasurement_Text supports an optional Iterations argument
'       * StartTimer accepts an optional RunLabel argument
'       * Checkpoint does not overwrite the cached T2 / ET values
'       * MeasureProcedure and MeasureOverhead_Samples return Double() vectors
'       * The Stats_* routines accept a Double() vector of finite, non-negative
'         timing observations and raise on an empty vector or out-of-domain
'         value (Stats_Count alone tolerates an uninitialized array)
'
' ENTRY POINT
'   Run:
'
'     Run_cPerformanceManager_RegressionSuite
'
' VERSION
'   1.4.1
'
' AUTHOR
'   Daniele Penza
'
' HISTORY
'   2026-12-24 - Added the worksheet report output regression (#40)
'   2026-10-21 - Comment accuracy pass
'   2026-10-07 - Added the sticky Calculation-exemption regression (#33)
'   2026-08-30
'
' UPDATED
'   2026-12-24
'===============================================================================

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    Private Const cPM_SHEET_LOG     As String = "REGRESSION_cPM"    'Worksheet that holds the regression log ' style-ignore: ConstCase
    Private Const TotalSteps        As Long = 95                    'Total number of executed regression cases ' style-ignore: ConstCase

'-------------------------------------------------------------------------------
' PRIVATE TYPES
'-------------------------------------------------------------------------------
    'Snapshot of Excel Application state used by TW regression tests
    Private Type T_AppState
        ScreenUpdating  As Boolean   'Application.ScreenUpdating
        EnableEvents    As Boolean   'Application.EnableEvents
        DisplayAlerts   As Boolean   'Application.DisplayAlerts
        Calculation     As Long      'Application.Calculation
        Cursor          As Long      'Application.Cursor
    End Type

'-------------------------------------------------------------------------------
' PRIVATE STATE
'-------------------------------------------------------------------------------
    Private m_TotalCases            As Long      'Number of executed test cases
    Private m_TotalAssertions       As Long      'Number of executed assertions
    Private m_TotalFailures         As Long      'Number of failed assertions
    Private m_CurrentCaseName       As String    'Current case name

    Private m_CaseAssertions_Begin  As Long      'Assertion count at case start
    Private m_CaseFailures_Begin    As Long      'Failure count at case start

    Private m_RunTimestamp          As String    'Timestamp shared by the whole run
    Private m_SummaryNextRow        As Long      'Next writable row in the case-summary section
    Private m_DetailNextRow         As Long      'Next writable row in the failure-detail section

Public Sub Run_cPerformanceManager_RegressionSuite()

'
'-------------------------------------------------------------------------------
'                   RUN CPERFORMANCEMANAGER REGRESSION SUITE
'-------------------------------------------------------------------------------
' PURPOSE
'   Executes the full regression suite for cPerformanceManager
'
' WHY THIS EXISTS
'   This is the single public entry point for the regression module. It resets
'   suite state, prepares the dedicated regression worksheet, runs every test
'   case in a deterministic order, and then prints / writes the final summary
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Forces a clean TW baseline before the suite begins
'   - Resets suite counters and run-level state
'   - Builds or rebuilds the dedicated regression worksheet
'   - Initializes the worksheet log and suite header
'   - Executes all regression cases in a deterministic order
'   - Updates the Excel status bar with live suite progress
'   - Forces a clean TW baseline again at the end of the suite
'   - Prints the suite footer when the logging infrastructure is ready
'   - Restores Application state before re-raising any unexpected runner error
'
' ERROR POLICY
'   Individual cases handle their own unexpected errors and record failures
'
'   This runner captures any unexpected runner-level error, performs centralized
'   cleanup, and then re-raises the original runner-level error
'
' DEPENDENCIES
'   - PM_TW_EndAllSessions
'   - Suite_ResetCounters
'   - DEMO_Begin_FastMode
'   - DEMO_End_FastMode
'   - DEMO_Build_DemoTemplate
'   - Suite_InitLogSheet
'   - Suite_PrintHeader
'   - Suite_PrintFooter
'   - Demo_SB_SetProgress
'   - All private Test_* procedures in this module
'
' NOTES
'   The suite is intentionally ordered from simpler / core behaviors toward
'   shared-state and cleanup behaviors
'
'   TotalSteps must be kept aligned with the number of executed regression cases
'
' Author: Daniele Penza
' Updated: 2026-10-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME             As String = "M_cPM_Test.Run_cPerformanceManager_RegressionSuite"

    Dim WB                      As Workbook             'Target workbook
    Dim TestSheet               As Worksheet            'Dedicated regression worksheet

    Dim FastModeState           As tDemoFastModeState   'Saved Application-state snapshot
    Dim FastModeOn              As Boolean              'TRUE when fast mode was entered
    Dim FooterCanPrint          As Boolean              'TRUE when footer/log infrastructure is ready
    Dim SuppressCleanupErrors   As Boolean              'TRUE when cleanup must not mask an earlier error

    Dim SavedErrNum             As Long                 'Captured error number
    Dim SavedErrSrc             As String               'Captured error source
    Dim SavedErrDesc            As String               'Captured error description

    Dim CurrentStep             As Long                 'Current regression-step counter

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo Clean_Fail
    'Simulate a pressed button when the routine was launched by a shape
        Btn_Click
    'Force the shared TW manager to a clean baseline before the suite begins
        PM_TW_EndAllSessions
    'Reset suite-level counters and current-case tracking
        Suite_ResetCounters
    'Resolve the workbook that contains the regression module
        Set WB = ThisWorkbook
    'Capture and apply fast-mode Application settings
        DEMO_Begin_FastMode FastModeState
        FastModeOn = True
    'Show a wait cursor while the regression environment is being prepared
        Application.Cursor = xlWait
    'Initialize status-bar progress
        CurrentStep = 0
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Preparing regression environment"

'-------------------------------------------------------------------------------
' PREPARE REGRESSION SHEET
'-------------------------------------------------------------------------------
    'Build or rebuild the dedicated regression worksheet
        DEMO_Build_DemoTemplate _
            cPM_SHEET_LOG, _
            "CLASS PERFORMANCE MANAGER", _
            "REGRESSION TESTS", , 6, , , , "C:O", , , , , , , , , , TotalSteps + 7
    'Resolve the prepared regression worksheet
        Set TestSheet = WB.Worksheets(cPM_SHEET_LOG)
    'Initialize the dedicated worksheet log
        Suite_InitLogSheet
    'Print the suite header
        Suite_PrintHeader
    'Mark that the footer can safely be printed during centralized cleanup
        FooterCanPrint = True

'-------------------------------------------------------------------------------
' RUN CORE / TIMING REGRESSION CASES
'-------------------------------------------------------------------------------
    'Validate constructor/default state
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Default constructor state"
        Test_DefaultState

    'Validate valid MethodName mappings
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "MethodName valid indices"
        Test_MethodName_ValidIndices

    'Validate invalid MethodName behavior
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "MethodName invalid indices"
        Test_MethodName_InvalidIndices

    'Validate StartTimer session-state transitions for all methods
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "StartTimer sets session state for all methods"
        Test_StartTimer_SetsSessionState_AllMethods

    'Validate numeric elapsed-time reads for all methods
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "ElapsedSeconds across all methods"
        Test_ElapsedSeconds_AllMethods

    'Validate formatted elapsed-time reads for all methods
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "ElapsedTime across all methods"
        Test_ElapsedTime_AllMethods

    'Validate formatting of an already measured elapsed-seconds value
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "ElapsedTime formats an existing elapsed-seconds value"
        Test_ElapsedTime_FormatExistingSeconds

    'Validate aligned-start timing for all methods
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "AlignToNextTick across all methods"
        Test_AlignedStart_AllMethods

    'Validate raw accessor behavior after a QPC measurement
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Accessors after QPC measurement"
        Test_Accessors_QPC

    'Validate method 4 timeGetSystemTime low-level timestamp behavior
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Method 4 timeGetSystemTime nonzero and advances"
        Test_Method4_TimeGetSystemTime_NonZeroAndAdvances

'-------------------------------------------------------------------------------
' RUN VALIDATION / FALLBACK REGRESSION CASES
'-------------------------------------------------------------------------------
    'Validate strict-mode behavior when elapsed time is requested before StartTimer
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "StrictMode: ElapsedSeconds before StartTimer"
        Test_StrictMode_ElapsedBeforeStart

    'Validate the non-strict no-session read status
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "NonStrictMode: ElapsedSeconds before StartTimer"
        Test_NonStrictMode_ElapsedBeforeStart

    'Validate strict-mode behavior for explicit method mismatch
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "StrictMode: explicit elapsed-method mismatch"
        Test_StrictMode_MethodMismatch

    'Validate strict-mode behavior for invalid start-method input
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "StrictMode: invalid StartTimer method"
        Test_StrictMode_InvalidStartMethod

    'Validate non-strict fallback for invalid start-method input
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "NonStrictMode: invalid StartTimer fallback"
        Test_NonStrictMode_InvalidStartFallback

    'Validate non-strict fallback for explicit elapsed-method mismatch
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "NonStrictMode: explicit elapsed-method mismatch fallback"
        Test_NonStrictMode_MethodMismatchFallback

'-------------------------------------------------------------------------------
' RUN DIAGNOSTIC / OVERHEAD REGRESSION CASES
'-------------------------------------------------------------------------------
    'Validate numeric overhead measurement helpers
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "OverheadMeasurement_Seconds across all methods"
        Test_OverheadMeasurement_Seconds

    'Validate formatted overhead measurement helpers
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "OverheadMeasurement_Text across all methods"
        Test_OverheadMeasurement_Text

    'Validate diagnostic / informational properties
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Diagnostic and informational properties"
        Test_Diagnostics_Properties

'-------------------------------------------------------------------------------
' RUN PAUSE REGRESSION CASES
'-------------------------------------------------------------------------------
    'Validate Pause method 1
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Pause method 1 (Sleep)"
        Test_Pause_Method1

    'Validate Pause method 2
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Pause method 2 (Timer + DoEvents)"
        Test_Pause_Method2

    'Validate Pause method 3
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Pause method 3 (Timer guard and Application.Wait)"
        Test_Pause_Method3

    'Validate Pause method 4
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Pause method 4 (Now + DoEvents)"
        Test_Pause_Method4

'-------------------------------------------------------------------------------
' RUN TW / CLEANUP REGRESSION CASES
'-------------------------------------------------------------------------------
    'Validate blank-key behavior in the shared TW manager
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW manager blank-key validation"
        Test_TW_BlankKeyValidation

    'Validate single-instance TW lifecycle
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW single-instance lifecycle"
        Test_TW_SingleInstance

    'Validate overlapping multi-instance TW lifecycle
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW overlapping multi-instance lifecycle"
        Test_TW_OverlappingInstances

    'Validate ResetEnvironment idempotence and cleanup behavior
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "ResetEnvironment idempotence"
        Test_ResetEnvironment_Idempotent

'-------------------------------------------------------------------------------
' RUN CHECKPOINT / REPORTING REGRESSION CASES
'-------------------------------------------------------------------------------
    'Validate that Checkpoint raises before StartTimer
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Checkpoint before StartTimer"
        Test_Checkpoint_BeforeStart

    'Validate SetRunLabel before first checkpoint
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "SetRunLabel before first checkpoint"
        Test_SetRunLabel_BeforeFirstCheckpoint

    'Validate SetRunLabel rejection after first checkpoint
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "SetRunLabel after first checkpoint"
        Test_SetRunLabel_AfterFirstCheckpoint

    'Validate default checkpoint naming when the supplied name is blank
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Checkpoint default name when blank"
        Test_Checkpoint_DefaultName_WhenBlank

    'Validate checkpoint count and ReportAsArray structure/content
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "CheckpointCount and ReportAsArray"
        Test_CheckpointCount_And_ReportArray

    'Validate ReportAsText behavior when no checkpoints exist
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "ReportAsText when no checkpoints exist"
        Test_ReportAsText_Empty

    'Validate ReportAsText behavior after checkpoint capture
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "ReportAsText with checkpoints"
        Test_ReportAsText_WithCheckpoints

    'Validate ClearCheckpoints behavior
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "ClearCheckpoints resets checkpoint state"
        Test_ClearCheckpoints

    'Validate that StartTimer resets checkpoint/report state
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "StartTimer clears checkpoint state"
        Test_StartTimer_ClearsCheckpointState

    'Validate direct empty-array export when no checkpoints exist
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "ReportAsArray direct empty export"
        Test_ReportAsArray_Empty_Direct

    'Validate delta/cumulative checkpoint timing semantics
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Checkpoint delta/cumulative semantics"
        Test_Checkpoint_DeltaAndCumulativeSemantics

    'Validate reuse of the same session after ClearCheckpoints
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "ClearCheckpoints then reuse session"
        Test_ClearCheckpoints_ThenReuseSession

    'Validate SetRunLabel after ClearCheckpoints
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "SetRunLabel after ClearCheckpoints"
        Test_SetRunLabel_AfterClearCheckpoints

'-------------------------------------------------------------------------------
' RUN BOUNDARY / ARITHMETIC / CHECKPOINT / LIFECYCLE REGRESSION CASES
'-------------------------------------------------------------------------------
    'Validate idempotent TW_Turn_ON behavior when no TW session is active
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW_Turn_ON when inactive"
        Test_TW_Turn_ON_WhenInactive

    'Validate Pause no-op boundary behavior
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Pause no-op boundary behavior"
        Test_Pause_Boundary_NoOpBehavior

    'Validate unsigned 32-bit conversion arithmetic
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "UInt32ToDouble boundaries"
        Test_UInt32ToDouble_Boundaries

    'Validate rollover periods per timing backend
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "RolloverSeconds per method"
        Test_RolloverSeconds_PerMethod

    'Validate negative-elapsed handling in both strict modes
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Elapsed_Validate strict and non-strict"
        Test_ElapsedValidate_StrictAndNonStrict

    'Validate checkpoint storage growth across ReDim Preserve boundaries
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Checkpoint capacity growth"
        Test_Checkpoint_CapacityGrowth

    'Validate that Checkpoint no longer overwrites cached T2/ET
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Checkpoint preserves cached ET"
        Test_Checkpoint_PreservesCachedElapsed

    'Validate the StartTimer RunLabel argument
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "StartTimer RunLabel argument"
        Test_StartTimer_RunLabelArgument

    'Validate that Class_Terminate releases a shared TW session
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Class_Terminate releases TW session"
        Test_Terminate_ReleasesTWSession

    'Validate that a destroyed instance leaves no stale TW registration
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW instance key is not reused"
        Test_TW_InstanceKey_NoStaleReuse

'-------------------------------------------------------------------------------
' RUN STATISTICS REGRESSION CASES
'-------------------------------------------------------------------------------
    'Validate statistics against a hand-computed sample vector
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Statistics on a known vector"
        Test_Stats_KnownVector

    'Validate statistics error and boundary behavior
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Statistics boundaries and errors"
        Test_Stats_BoundariesAndErrors

    'Validate the supported statistics domain
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Statistics: supported domain"
        Test_Stats_DomainValidation

    'Validate that the coefficient of variation is undefined for a non-positive mean
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Statistics: CV undefined for a non-positive mean"
        Test_Stats_CV_UndefinedForNonPositiveMean

    'Validate fail-safe contamination reporting and threshold validation
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Statistics: IsContaminated fails safe"
        Test_Stats_IsContaminated_FailsSafe

    'Validate that the summary reports an undefined CV rather than raising
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Statistics: Stats_Text reports an undefined CV"
        Test_Stats_Text_ReportsUndefinedCV

'-------------------------------------------------------------------------------
' RUN MEASUREMENT HARNESS REGRESSION CASES
'-------------------------------------------------------------------------------
    'Validate the repeated-measurement harness
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "MeasureProcedure and overhead samples"
        Test_Measure_Harness

    'Validate deterministic resolution of the measured procedure name
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: qualified procedure resolution"
        Test_Measure_QualifiedResolution

    'Validate the qualification rule across workbook and procedure name shapes
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: qualification matrix"
        Test_Measure_QualificationMatrix

    'Validate that worker read failures reach the caller
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: worker read failures are surfaced"
        Test_Measure_SurfacesWorkerReadFailures

    'Validate that failed reads never enter the sample vector
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: failed reads are excluded from the vector"
        Test_Measure_ExcludesFailedSamples

    'Validate the dispatch-matched baseline
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: dispatch-matched baseline"
        Test_Measure_DispatchMatchedBaseline

    'Validate that a fallback cycle is rejected rather than retained
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: start fallback rejected"
        Test_Measure_RejectsStartFallback

    'Validate the aggregate raise when every cycle is rejected
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: all cycles rejected"
        Test_Measure_AllRejectedPublishesEvidence

    'Validate the evidence boundary on an early worker raise
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: worker-raise evidence boundary"
        Test_Measure_WorkerRaiseEvidenceBoundary

    'Validate that MeasureBaseline forwards harness evidence
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: baseline forwards evidence"
        Test_MeasureBaseline_ForwardsEvidence

    'Validate baseline degradation and total-loss paths
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: baseline degradation paths"
        Test_MeasureBaseline_DegradationPaths

    'Validate the overhead-vector evidence contract
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: overhead evidence contract"
        Test_MeasureOverhead_EvidenceContract

    'Validate the legacy overhead mean and its text formatter
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: legacy overhead validity"
        Test_LegacyOverhead_ValidatedPath

'-------------------------------------------------------------------------------
' RUN FAULT-INJECTION / READ-STATUS REGRESSION CASES
'-------------------------------------------------------------------------------
    'Validate strict-mode rejection of a failed QPC start read
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Fault injection: QPC start failure, strict"
        Test_FaultInject_QpcStartFailure_Strict

    'Validate non-strict fallback to method 2 before any commit
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Fault injection: QPC start failure, non-strict"
        Test_FaultInject_QpcStartFailure_NonStrict

    'Validate cache and session preservation on a failed elapsed read
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Fault injection: QPC elapsed failure, non-strict"
        Test_FaultInject_QpcElapsedFailure_NonStrict

    'Validate the method-4 start contract in both modes
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Fault injection: method-4 start failure"
        Test_FaultInject_SystemTimeStartFailure

    'Validate that a failed read never enters rollover arithmetic
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Fault injection: method-4 elapsed failure, no rollover"
        Test_FaultInject_SystemTimeElapsedFailure_NoRollover

    'Validate that a wrong-format read is a distinct reported condition
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Fault injection: method-4 wrong format"
        Test_FaultInject_SystemTimeFormatInvalid

    'Validate checkpoint abandonment on a failed read
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Fault injection: checkpoint read failure"
        Test_FaultInject_CheckpointFailure

    'Validate that LastReadStatus survives a strict-mode raise
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "LastReadStatus after a strict-mode failure"
        Test_LastReadStatus_AfterStrictFailure

'-------------------------------------------------------------------------------
' RUN TW CALCULATION REGRESSION CASES
'-------------------------------------------------------------------------------
    'Validate that a real Calculation baseline is captured and restored
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW Calculation baseline validity"
        Test_TW_Calculation_BaselineValidity

    'Validate that a deliberately exempted Calculation flag is left untouched
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW Calculation exempted by request"
        Test_TW_Calculation_ExemptedRequest

    'Validate Calculation across overlapping instance scopes
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW Calculation across overlapping scopes"
        Test_TW_Calculation_OverlappingScopes

    'Validate that a synthetic Calculation baseline is never written
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW Calculation never writes a synthetic baseline"
        Test_TW_Calculation_NoSyntheticBaseline

    'Validate that a Calculation exemption stays sticky across the workbook lifecycle
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW Calculation exemption is sticky across the workbook lifecycle"
        Test_TW_Calculation_StickyExemption

    'Validate update rollback after a partially applied Application-state failure
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW update rollback preserves original error"
        Test_TW_UpdateFailure_RollbackPreservesOriginalError

    'Validate recoverable bookkeeping after a final-restore failure
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW end restore failure leaves recoverable bookkeeping"
        Test_TW_EndRestoreFailure_IsRecoverable

    'Validate emergency recovery after a failed normal teardown
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW EndAllSessions emergency recovery"
        Test_TW_EndAllSessions_EmergencyRecovery

    'Validate the deterministic zero-workbook/open/close lifecycle matrix
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW Calculation zero-workbook lifecycle matrix"
        Test_TW_Calculation_ZeroWorkbookLifecycleMatrix

    'Validate method-3 timer-period rollback (#31)
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Method 3 aligned-start timeout releases only the timer period it acquired"
        Test_Method3_AlignTimeout_PeriodRollback

    'Validate worker fault isolation after input validation failures (#75)
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Measure: validation disarms worker faults"
        Test_Measure_ValidationDisarmsWorkerFaults

    'Validate QPC alignment-loop read failure and spin-guard timeout (#44)
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "QPC alignment: loop-read failure and spin-guard timeout, strict and non-strict"
        Test_AlignLoop_QpcInjection

    'Validate method-4 alignment-loop read failure and spin-guard timeout (#44)
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Method-4 alignment: loop-read failure and spin-guard timeout, strict and non-strict"
        Test_AlignLoop_SystemTimeInjection

    'Validate ElapsedTime across and beyond the Long boundary (#30)
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "ElapsedTime formats durations across the Long boundary"
        Test_ElapsedTime_LargeDurations

    'Validate TW instance keys across the Long boundary and at exhaustion (#35)
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "TW instance keys continue past the Long boundary and fail explicitly at exhaustion"
        Test_TW_KeySeed_Boundaries

    'Validate the fallback action of demo buttons built without one (#73)
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Demo buttons built without an action run DEMO_DemoButton_NotAssigned"
        Test_Demo_ButtonFallbackAction

    'Validate the statistics domain bound and its arithmetic (#32)
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Statistics compute at the 1E+15 s bound and reject values above it"
        Test_Stats_TimingDomainLimit

    'Validate worksheet report output in the optional reporting module (#40)
        CurrentStep = CurrentStep + 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "cPM_Report_WriteToRange worksheet output"
        Test_Report_WriteToRange

'-------------------------------------------------------------------------------
' FINALIZE
'-------------------------------------------------------------------------------
Clean_Exit:
    'Determine whether cleanup must be best-effort to preserve an earlier error
        SuppressCleanupErrors = (SavedErrNum <> 0)
    'Do not let cleanup failures mask the original runner-level error
        If SuppressCleanupErrors Then
            On Error Resume Next
        End If

'-------------------------------------------------------------------------------
' RESTORE SHARED / APPLICATION STATE
'-------------------------------------------------------------------------------
    'Force the shared TW manager to a clean baseline after the suite ends
        PM_TW_EndAllSessions
    'Print the final suite summary when the logging infrastructure is available
        If FooterCanPrint Then
            Suite_PrintFooter
        End If
    'Clear the custom status-bar message
        Application.StatusBar = False
    'Restore the normal cursor
        Application.Cursor = xlDefault
    'Restore the original Excel Application state only when fast mode was entered
        If FastModeOn Then
            DEMO_End_FastMode FastModeState
        End If

'-------------------------------------------------------------------------------
' APPLY FINAL PRESENTATION STEP
'-------------------------------------------------------------------------------
    'Bring the regression worksheet to the foreground on a best-effort basis
        On Error Resume Next
        If Not TestSheet Is Nothing Then
            TestSheet.Activate
            TestSheet.Range("A1").Select
        End If

'-------------------------------------------------------------------------------
' RESTORE ERROR MODE
'-------------------------------------------------------------------------------
    'Restore the appropriate error mode after cleanup / presentation work
        If SuppressCleanupErrors Then
            On Error GoTo 0
        Else
            On Error GoTo Clean_Fail
        End If

'-------------------------------------------------------------------------------
' RE-RAISE ORIGINAL ERROR
'-------------------------------------------------------------------------------
    'Re-raise the original runner-level error after cleanup when needed
        If SavedErrNum <> 0 Then
            Err.Raise SavedErrNum, SavedErrSrc, SavedErrDesc ' style-ignore: RaiseSource
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the worksheet and workbook references
        Set TestSheet = Nothing
        Set WB = Nothing
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Clean_Fail:
    'Capture the original error details before centralized cleanup
        SavedErrNum = Err.Number
        SavedErrSrc = Err.Source
        SavedErrDesc = Err.Description
    'Continue through the centralized cleanup path
        Resume Clean_Exit

End Sub

'
'-------------------------------------------------------------------------------
'
'                            SUITE / ASSERT HELPERS
'
'-------------------------------------------------------------------------------
'

Private Sub Suite_ResetCounters()

'
'-------------------------------------------------------------------------------
'                             SUITE RESET COUNTERS
'-------------------------------------------------------------------------------
' PURPOSE
'   Resets suite-level counters and run-level tracking state
'
' WHY THIS EXISTS
'   Each regression run should start from a deterministic baseline so that case
'   counts, assertion counts, failure counts, and worksheet-log pointers are
'   not contaminated by prior runs
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RESET SUITE COUNTERS
'-------------------------------------------------------------------------------
    'Reset the executed-case counter
        m_TotalCases = 0
    'Reset the assertion counter
        m_TotalAssertions = 0
    'Reset the failure counter
        m_TotalFailures = 0

'-------------------------------------------------------------------------------
' RESET CURRENT-CASE TRACKING
'-------------------------------------------------------------------------------
    'Clear the current-case name
        m_CurrentCaseName = vbNullString
    'Reset the per-case assertion baseline
        m_CaseAssertions_Begin = 0
    'Reset the per-case failure baseline
        m_CaseFailures_Begin = 0

'-------------------------------------------------------------------------------
' RESET RUN-LEVEL LOG STATE
'-------------------------------------------------------------------------------
    'Clear the shared run timestamp
        m_RunTimestamp = vbNullString
    'Reset the next writable row in the case-summary section
        m_SummaryNextRow = 0
    'Reset the next writable row in the failure-detail section
        m_DetailNextRow = 0

End Sub

Private Sub Suite_InitLogSheet()

'
'-------------------------------------------------------------------------------
'                             SUITE INIT LOG SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Initializes the dedicated worksheet log used by the regression suite
'
' WHY THIS EXISTS
'   Debug.Print alone is not a reliable medium for a large suite because older
'   lines become difficult to inspect. A dedicated worksheet preserves the run
'   output in a structured, reviewable format
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Resolves the dedicated regression-log worksheet
'   - Stamps one run timestamp for the whole suite
'   - Adjusts the visible worksheet layout required by the regression log
'   - Rebuilds the case-summary section
'   - Rebuilds the failure-detail section
'   - Applies deterministic widths, alignments, headers, and borders
'   - Initializes row pointers for case summaries and failure details
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - Suite_GetOrCreateLogSheet
'   - DEMO_Write_BandHeader
'   - DEMO_Set_RangeBorder
'
' NOTES
'   This routine assumes the regression sheet has just been rebuilt by the
'   suite runner before initialization begins
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Suite_InitLogSheet"

    Dim WS                  As Worksheet    'Regression-log worksheet
    Dim SummaryHeaders      As Variant      'Case-summary column headers
    Dim DetailHeaders       As Variant      'Failure-detail column headers
    Dim HeaderIndex         As Long         'Header loop index

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Stamp the current run timestamp once for the whole suite
        m_RunTimestamp = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    'Resolve the regression-log worksheet
        Set WS = Suite_GetOrCreateLogSheet()

'-------------------------------------------------------------------------------
' DEFINE HEADER SETS
'-------------------------------------------------------------------------------
    'Define the case-summary headers
        SummaryHeaders = Array( _
            "RunTimestamp", _
            "CaseNo", _
            "CaseName", _
            "Assertions", _
            "Failures", _
            "Result")
    'Define the failure-detail headers
        DetailHeaders = Array( _
            "RunTimestamp", _
            "CaseNo", _
            "CaseName", _
            "FailureType", _
            "Message", _
            "ErrNumber", _
            "ErrDescription")

'-------------------------------------------------------------------------------
' APPLY COLUMN LAYOUT
'-------------------------------------------------------------------------------
    'Apply the width layout for the case-summary section
        WS.Columns("C").ColumnWidth = 15
        WS.Columns("D").ColumnWidth = 10
        WS.Columns("E").ColumnWidth = 40
        WS.Columns("F:H").ColumnWidth = 10
    'Apply the width layout for the failure-detail section
        WS.Columns("I").ColumnWidth = 15
        WS.Columns("J").ColumnWidth = 10
        WS.Columns("K").ColumnWidth = 40
        WS.Columns("L").ColumnWidth = 10
        WS.Columns("M").ColumnWidth = 40
        WS.Columns("N").ColumnWidth = 10
        WS.Columns("O").ColumnWidth = 30

'-------------------------------------------------------------------------------
' APPLY BASE ALIGNMENT
'-------------------------------------------------------------------------------
    'Apply center alignment to the structured log block by default
        With WS.Range("C6:O100")
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
            .Font.Size = 9
        End With
    'Restore left alignment for text-heavy columns
        WS.Columns("E").HorizontalAlignment = xlLeft
        WS.Columns("K").HorizontalAlignment = xlLeft
        WS.Columns("M").HorizontalAlignment = xlLeft
        WS.Columns("O").HorizontalAlignment = xlLeft

'-------------------------------------------------------------------------------
' BUILD CASE SUMMARY AREA
'-------------------------------------------------------------------------------
    '--------------------------------------------------------------------------
    ' WRITE SECTION HEADER
    '--------------------------------------------------------------------------
    'Write the case-summary section header band
        DEMO_Write_BandHeader WS.Range("C4:H4"), "CASE SUMMARY"

    '--------------------------------------------------------------------------
    ' WRITE COLUMN CAPTIONS
    '--------------------------------------------------------------------------
    'Write the case-summary headers
        For HeaderIndex = LBound(SummaryHeaders) To UBound(SummaryHeaders)
            WS.Cells(5, "C").Offset(0, HeaderIndex).Value = SummaryHeaders(HeaderIndex)
        Next HeaderIndex

    '--------------------------------------------------------------------------
    ' FORMAT HEADER ROW
    '--------------------------------------------------------------------------
    'Apply standard header styling to the case-summary header row
        With WS.Range("C5:H5")
            .Interior.Color = COLOR_SUBHEADER
            .Font.Bold = True
            .Font.Color = vbWhite
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With

    '--------------------------------------------------------------------------
    ' APPLY VISUAL FRAME
    '--------------------------------------------------------------------------
    'Apply a border around the visible case-summary block
        DEMO_Set_RangeBorder WS.Range("C4:H" & TotalSteps + 5)

'-------------------------------------------------------------------------------
' BUILD FAILURE DETAILS AREA
'-------------------------------------------------------------------------------
    '--------------------------------------------------------------------------
    ' WRITE SECTION HEADER
    '--------------------------------------------------------------------------
    'Write the failure-details section header band
        DEMO_Write_BandHeader WS.Range("I4:O4"), "FAILURE DETAILS"

    '--------------------------------------------------------------------------
    ' WRITE COLUMN CAPTIONS
    '--------------------------------------------------------------------------
    'Write the failure-detail headers
        For HeaderIndex = LBound(DetailHeaders) To UBound(DetailHeaders)
            WS.Cells(5, "I").Offset(0, HeaderIndex).Value = DetailHeaders(HeaderIndex)
        Next HeaderIndex

    '--------------------------------------------------------------------------
    ' FORMAT HEADER ROW
    '--------------------------------------------------------------------------
    'Apply standard header styling to the failure-detail header row
        With WS.Range("I5:O5")
            .Interior.Color = COLOR_SUBHEADER
            .Font.Bold = True
            .Font.Color = vbWhite
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With

    '--------------------------------------------------------------------------
    ' APPLY VISUAL FRAME
    '--------------------------------------------------------------------------
    'Apply a border around the visible failure-detail block
        DEMO_Set_RangeBorder WS.Range("I4:O" & TotalSteps + 5)

'-------------------------------------------------------------------------------
' INITIALIZE ROW POINTERS
'-------------------------------------------------------------------------------
    'Initialize the first writable summary row
        m_SummaryNextRow = 6
    'Initialize the first writable detail row
        m_DetailNextRow = 6

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release the worksheet reference
        Set WS = Nothing

End Sub

Private Function Suite_GetOrCreateLogSheet() As Worksheet

'
'-------------------------------------------------------------------------------
'                         SUITE GET OR CREATE LOG SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the dedicated regression-log worksheet, creating it if missing
'
' WHY THIS EXISTS
'   The regression module should remain self-contained and able to resolve its
'   own output worksheet without depending on external sheet-builder logic
'
' INPUTS
'   None
'
' RETURNS
'   Worksheet
'     Existing or newly created regression-log worksheet
'
' BEHAVIOR
'   - Trims cPM_SHEET_LOG and raises when the name is blank, longer than 31
'     characters, or holds one of the characters : \ / ? * [ ]
'   - Returns the first worksheet of ThisWorkbook whose name matches it
'     (StrComp, vbTextCompare)
'   - Otherwise adds a worksheet after the last one, gives it the name and
'     returns it
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - ThisWorkbook
'   - cPM_SHEET_LOG
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Suite_GetOrCreateLogSheet"

    Dim WB                  As Workbook     'Target workbook
    Dim WS                  As Worksheet    'Worksheet iterator / result
    Dim SheetNameText       As String       'Requested regression sheet name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Resolve the workbook that contains the regression module
        Set WB = ThisWorkbook
    'Resolve the requested regression sheet name
        SheetNameText = Trim$(cPM_SHEET_LOG)

'-------------------------------------------------------------------------------
' VALIDATE SHEET NAME
'-------------------------------------------------------------------------------
    'Reject a blank regression-sheet name
        If Len(SheetNameText) = 0 Then
            Err.Raise vbObjectError + 2400, _
                PROC_NAME, _
                "Regression sheet name cannot be blank."
        End If
    'Reject names longer than Excel's worksheet-name limit
        If Len(SheetNameText) > 31 Then
            Err.Raise vbObjectError + 2401, _
                PROC_NAME, _
                "Regression sheet name cannot exceed 31 characters."
        End If
    'Reject worksheet names containing invalid Excel characters
        If InStr(1, SheetNameText, ":", vbBinaryCompare) > 0 _
            Or InStr(1, SheetNameText, "\", vbBinaryCompare) > 0 _
            Or InStr(1, SheetNameText, "/", vbBinaryCompare) > 0 _
            Or InStr(1, SheetNameText, "?", vbBinaryCompare) > 0 _
            Or InStr(1, SheetNameText, "*", vbBinaryCompare) > 0 _
            Or InStr(1, SheetNameText, "[", vbBinaryCompare) > 0 _
            Or InStr(1, SheetNameText, "]", vbBinaryCompare) > 0 Then
            Err.Raise vbObjectError + 2402, _
                PROC_NAME, _
                "Regression sheet name contains one or more invalid Excel worksheet-name characters."
        End If

'-------------------------------------------------------------------------------
' SEARCH EXISTING SHEETS
'-------------------------------------------------------------------------------
    'Search for an existing worksheet with the requested regression-sheet name
        For Each WS In WB.Worksheets
            If StrComp(WS.Name, SheetNameText, vbTextCompare) = 0 Then
                Set Suite_GetOrCreateLogSheet = WS
                Exit Function
            End If
        Next WS

'-------------------------------------------------------------------------------
' CREATE SHEET
'-------------------------------------------------------------------------------
    'Create a new worksheet because the requested one does not yet exist
        Set WS = WB.Worksheets.Add(After:=WB.Worksheets(WB.Worksheets.Count))
    'Assign the requested regression-sheet name to the new worksheet
        WS.Name = SheetNameText

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the existing or newly created regression worksheet
        Set Suite_GetOrCreateLogSheet = WS

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release the object references
        Set WS = Nothing
        Set WB = Nothing

End Function

Private Sub Suite_PrintHeader()

'
'-------------------------------------------------------------------------------
'                              SUITE PRINT HEADER
'-------------------------------------------------------------------------------
' PURPOSE
'   Prints the suite-level header to the Immediate Window
'
' WHY THIS EXISTS
'   Makes a regression run easy to identify and separates it from prior
'   Immediate Window output
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRINT HEADER
'-------------------------------------------------------------------------------
    'Print a blank line before the suite header block
        Debug.Print vbNullString
    'Print the opening delimiter
        Debug.Print String$(100, "=")
    'Print the suite title
        Debug.Print "REGRESSION SUITE START : cPerformanceManager"
    'Print the suite timestamp
        Debug.Print "Timestamp              : " & m_RunTimestamp
    'Print the worksheet-log target
        Debug.Print "Worksheet log          : " & cPM_SHEET_LOG
    'Print the closing delimiter
        Debug.Print String$(100, "=")

End Sub

Private Sub Suite_PrintFooter()

'
'-------------------------------------------------------------------------------
'                              SUITE PRINT FOOTER
'-------------------------------------------------------------------------------
' PURPOSE
'   Prints the suite-level summary to the Immediate Window
'
' WHY THIS EXISTS
'   A regression run should end with a concise summary of execution volume and
'   overall pass / fail status
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRINT SUMMARY
'-------------------------------------------------------------------------------
    'Print a delimiter line before the summary block
        Debug.Print String$(100, "-")
    'Print the total number of executed cases
        Debug.Print "Total cases           : " & m_TotalCases
    'Print the total number of executed assertions
        Debug.Print "Total assertions      : " & m_TotalAssertions
    'Print the total number of recorded failures
        Debug.Print "Total failures        : " & m_TotalFailures
    'Print the overall suite status
        If m_TotalFailures = 0 Then
            Debug.Print "OVERALL RESULT        : PASS"
        Else
            Debug.Print "OVERALL RESULT        : FAIL"
        End If
    'Print the worksheet-log target
        Debug.Print "Worksheet log         : " & cPM_SHEET_LOG
    'Print the closing delimiter
        Debug.Print String$(100, "=")

End Sub

Private Sub Test_Assert_ApproxDouble( _
    ByVal Expected As Double, _
    ByVal Actual As Double, _
    ByVal Tolerance As Double, _
    ByVal MessageText As String)
'
'-------------------------------------------------------------------------------
'                           TEST ASSERT APPROX DOUBLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass/fail assertion for approximate Double equality
'
' WHY THIS EXISTS
'   Floating-point values are often better compared within a tolerance than by
'   exact equality
'
' INPUTS
'   Expected
'     Expected Double value
'
'   Actual
'     Actual Double value
'
'   Tolerance
'     Maximum allowed absolute difference
'
'   MessageText
'     Human-readable assertion label
'
' RETURNS
'   Nothing
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSERT APPROXIMATE EQUALITY
'-------------------------------------------------------------------------------
    'Assert that the absolute difference is within the requested tolerance
        Test_Assert_True (Abs(Actual - Expected) <= Tolerance), _
            MessageText & " | expected=" & Format$(Expected, "0.000000000") & _
            " actual=" & Format$(Actual, "0.000000000") & _
            " tol=" & Format$(Tolerance, "0.000000000")

End Sub

Private Sub Test_Assert_InRangeDouble( _
    ByVal LowerBound As Double, _
    ByVal UpperBound As Double, _
    ByVal Actual As Double, _
    ByVal MessageText As String)
'
'-------------------------------------------------------------------------------
'                          TEST ASSERT INRANGE DOUBLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass/fail assertion that a Double lies within a closed interval
'
' WHY THIS EXISTS
'   Pause and elapsed-time checks are often more meaningful as range checks than
'   as exact-value checks
'
' INPUTS
'   LowerBound
'     Minimum acceptable value
'
'   UpperBound
'     Maximum acceptable value
'
'   Actual
'     Actual measured value
'
'   MessageText
'     Human-readable assertion label
'
' RETURNS
'   Nothing
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSERT RANGE
'-------------------------------------------------------------------------------
    'Assert that the actual value lies within the closed interval
        Test_Assert_True ((Actual >= LowerBound) And (Actual <= UpperBound)), _
            MessageText & " | range=[" & Format$(LowerBound, "0.000000000") & _
            ", " & Format$(UpperBound, "0.000000000") & _
            "] actual=" & Format$(Actual, "0.000000000")

End Sub

Private Sub Test_Assert_NonNegativeDouble( _
    ByVal Actual As Double, _
    ByVal MessageText As String)
'
'-------------------------------------------------------------------------------
'                        TEST ASSERT NONNEGATIVE DOUBLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass/fail assertion that a Double is nonnegative
'
' WHY THIS EXISTS
'   Many timing and diagnostic values should never be negative
'
' INPUTS
'   Actual
'     Actual Double value
'
'   MessageText
'     Human-readable assertion label
'
' RETURNS
'   Nothing
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSERT NONNEGATIVE
'-------------------------------------------------------------------------------
    'Assert that the actual value is nonnegative
        Test_Assert_True (Actual >= 0#), _
            MessageText & " | actual=" & Format$(Actual, "0.000000000")

End Sub

Private Sub Test_Assert_True( _
    ByVal Condition As Boolean, _
    ByVal MessageText As String)
'
'-------------------------------------------------------------------------------
'                               TEST ASSERT TRUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass/fail assertion based on a Boolean condition
'
' WHY THIS EXISTS
'   Most regression checks reduce naturally to a Boolean predicate. This helper
'   centralizes assertion counting and failure logging
'
' INPUTS
'   Condition
'     Boolean result to evaluate
'
'   MessageText
'     Human-readable assertion label
'
' RETURNS
'   Nothing
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' UPDATE ASSERTION COUNT
'-------------------------------------------------------------------------------
    'Increment the total assertion count
        m_TotalAssertions = m_TotalAssertions + 1

'-------------------------------------------------------------------------------
' RECORD FAILURE ONLY
'-------------------------------------------------------------------------------
    'Exit quietly for passing assertions
        If Condition Then Exit Sub
    'Count one failing assertion
        m_TotalFailures = m_TotalFailures + 1
    'Write the failure detail to the worksheet log
        LogFailureDetail "ASSERT", MessageText

End Sub

Private Sub Test_Assert_EqualLong( _
    ByVal Expected As Long, _
    ByVal Actual As Long, _
    ByVal MessageText As String)
'
'-------------------------------------------------------------------------------
'                            TEST ASSERT EQUAL LONG
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass/fail assertion for Long equality
'
' WHY THIS EXISTS
'   Many regression checks compare IDs, counters, and other Long-valued states
'
' INPUTS
'   Expected
'     Expected Long value
'
'   Actual
'     Actual Long value
'
'   MessageText
'     Human-readable assertion label
'
' RETURNS
'   Nothing
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSERT EQUALITY
'-------------------------------------------------------------------------------
    'Assert that the actual Long equals the expected Long
        Test_Assert_True (Actual = Expected), _
            MessageText & " | expected=" & CStr(Expected) & _
            " actual=" & CStr(Actual)

End Sub

Private Sub Test_Assert_EqualBoolean( _
    ByVal Expected As Boolean, _
    ByVal Actual As Boolean, _
    ByVal MessageText As String)
'
'-------------------------------------------------------------------------------
'                           TEST ASSERT EQUAL BOOLEAN
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass/fail assertion for Boolean equality
'
' WHY THIS EXISTS
'   Many state and lifecycle checks are Boolean in nature
'
' INPUTS
'   Expected
'     Expected Boolean value
'
'   Actual
'     Actual Boolean value
'
'   MessageText
'     Human-readable assertion label
'
' RETURNS
'   Nothing
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSERT EQUALITY
'-------------------------------------------------------------------------------
    'Assert that the actual Boolean equals the expected Boolean
        Test_Assert_True (Actual = Expected), _
            MessageText & " | expected=" & CStr(Expected) & _
            " actual=" & CStr(Actual)

End Sub

Private Sub Test_Assert_EqualString( _
    ByVal Expected As String, _
    ByVal Actual As String, _
    ByVal MessageText As String)
'
'-------------------------------------------------------------------------------
'                           TEST ASSERT EQUAL STRING
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass/fail assertion for String equality
'
' WHY THIS EXISTS
'   Method labels and text diagnostics often need exact text comparison
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Q                   As String        'Double-quote character

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Prepare a reusable double-quote character
        Q = Chr$(34)

'-------------------------------------------------------------------------------
' ASSERT EQUALITY
'-------------------------------------------------------------------------------
    'Assert that the actual String equals the expected String
        Test_Assert_True (Actual = Expected), _
            MessageText & " | expected=" & Q & Expected & Q & _
            " actual=" & Q & Actual & Q

End Sub

Private Sub Test_Assert_ContainsString( _
    ByVal SourceText As String, _
    ByVal SubText As String, _
    ByVal MessageText As String)
'
'-------------------------------------------------------------------------------
'                          TEST ASSERT CONTAINS STRING
'-------------------------------------------------------------------------------
' PURPOSE
'   Records a pass/fail assertion that one String contains another
'
' WHY THIS EXISTS
'   Many formatted outputs are better validated by required markers than by
'   exact whole-string equality
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Q                   As String        'Double-quote character

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Prepare a reusable double-quote character
        Q = Chr$(34)

'-------------------------------------------------------------------------------
' ASSERT CONTAINS
'-------------------------------------------------------------------------------
    'Assert that the source text contains the required substring
        Test_Assert_True (InStr(1, SourceText, SubText, vbTextCompare) > 0), _
            MessageText & " | required=" & Q & SubText & Q

End Sub

Private Sub Case_Begin( _
    ByVal CaseName As String)
'
'-------------------------------------------------------------------------------
'                                  CASE BEGIN
'-------------------------------------------------------------------------------
' PURPOSE
'   Marks the start of one regression case
'
' WHY THIS EXISTS
'   Centralizes case counting, current-case naming, and per-case counter
'   baselining
'
' INPUTS
'   CaseName
'     Human-readable regression case name
'
' RETURNS
'   Nothing
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' UPDATE CASE COUNTER
'-------------------------------------------------------------------------------
    'Increment the total number of executed cases
        m_TotalCases = m_TotalCases + 1

'-------------------------------------------------------------------------------
' UPDATE CURRENT-CASE STATE
'-------------------------------------------------------------------------------
    'Store the current case name in trimmed form
        m_CurrentCaseName = Trim$(CaseName)

'-------------------------------------------------------------------------------
' CAPTURE PER-CASE BASELINES
'-------------------------------------------------------------------------------
    'Capture the assertion counter at case start
        m_CaseAssertions_Begin = m_TotalAssertions
    'Capture the failure counter at case start
        m_CaseFailures_Begin = m_TotalFailures

End Sub

Private Sub Case_Finalize()

'
'-------------------------------------------------------------------------------
'                                 CASE FINALIZE
'-------------------------------------------------------------------------------
' PURPOSE
'   Finalizes one regression case by writing a compact summary to the worksheet
'   log and to the Immediate Window
'
' WHY THIS EXISTS
'   Keeps the Immediate Window readable while preserving structured case output
'   on the dedicated regression sheet
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Resolves the log worksheet with Suite_GetOrCreateLogSheet
'   - Computes the assertions and failures of the case from the counters
'     captured by Case_Begin; the result is PASS when no failure was recorded,
'     FAIL otherwise
'   - Writes the run timestamp, case number, case name, assertions, failures
'     and result to columns C to H of the next summary row
'   - Prints one CASE line to the Immediate Window and advances
'     m_SummaryNextRow
'
' ERROR POLICY
'   No local handler: an error, for example from the worksheet write,
'   propagates to the caller
'
' DEPENDENCIES
'   - Suite_GetOrCreateLogSheet
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Case_Finalize"

    Dim WS                  As Worksheet    'Regression-log worksheet
    Dim SummaryRow          As Long         'Current summary-row target
    Dim CaseAssertions      As Long         'Assertions executed in this case
    Dim CaseFailures        As Long         'Failures recorded in this case
    Dim ResultText          As String       'Per-case result text

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Resolve the regression-log worksheet
        Set WS = Suite_GetOrCreateLogSheet()
    'Resolve the current summary-row target
        SummaryRow = m_SummaryNextRow
    'Compute assertions executed in this case
        CaseAssertions = m_TotalAssertions - m_CaseAssertions_Begin
    'Compute failures recorded in this case
        CaseFailures = m_TotalFailures - m_CaseFailures_Begin
    'Resolve the per-case result text
        If CaseFailures = 0 Then
            ResultText = "PASS"
        Else
            ResultText = "FAIL"
        End If

'-------------------------------------------------------------------------------
' WRITE WORKSHEET SUMMARY ROW
'-------------------------------------------------------------------------------
    'Write the compact worksheet summary row
        With WS
            .Cells(SummaryRow, "C").Value = m_RunTimestamp
            .Cells(SummaryRow, "D").Value = m_TotalCases
            .Cells(SummaryRow, "E").Value = m_CurrentCaseName
            .Cells(SummaryRow, "F").Value = CaseAssertions
            .Cells(SummaryRow, "G").Value = CaseFailures
            .Cells(SummaryRow, "H").Value = ResultText
        End With

'-------------------------------------------------------------------------------
' PRINT COMPACT CASE SUMMARY
'-------------------------------------------------------------------------------
    'Print one compact case summary line
        If CaseFailures = 0 Then
            Debug.Print "CASE " & Format$(m_TotalCases, "00") & " PASS - " & _
                m_CurrentCaseName & " | assertions=" & CStr(CaseAssertions)
        Else
            Debug.Print "CASE " & Format$(m_TotalCases, "00") & " FAIL - " & _
                m_CurrentCaseName & " | assertions=" & CStr(CaseAssertions) & _
                " | failures=" & CStr(CaseFailures)
        End If

'-------------------------------------------------------------------------------
' ADVANCE POINTER
'-------------------------------------------------------------------------------
    'Advance the summary-row pointer
        m_SummaryNextRow = SummaryRow + 1

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release the worksheet reference
        Set WS = Nothing

End Sub

Private Sub LogFailureDetail( _
    ByVal FailureType As String, _
    ByVal MessageText As String, _
    Optional ByVal ErrNumberIn As Variant, _
    Optional ByVal ErrDescriptionIn As Variant)
'
'-------------------------------------------------------------------------------
'                              LOG FAILURE DETAIL
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes one detailed failure row to the worksheet log
'
' WHY THIS EXISTS
'   Failure details are easier to review and filter on a worksheet than in the
'   Immediate Window alone
'
' INPUTS
'   FailureType
'     Short failure category such as ASSERT or ERROR
'
'   MessageText
'     Human-readable failure message
'
'   ErrNumberIn (optional)
'     Optional error number for unexpected-error cases
'
'   ErrDescriptionIn (optional)
'     Optional error description for unexpected-error cases
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Resolves the log worksheet with Suite_GetOrCreateLogSheet
'   - Writes the run timestamp, case number, case name, FailureType (trimmed)
'     and MessageText to columns I to M of the next detail row
'   - Writes ErrNumberIn to column N and ErrDescriptionIn to column O only when
'     they are supplied and not Empty
'   - Advances m_DetailNextRow
'
' ERROR POLICY
'   No local handler: an error, for example from the worksheet write,
'   propagates to the caller
'
' DEPENDENCIES
'   - Suite_GetOrCreateLogSheet
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.LogFailureDetail"

    Dim WS                  As Worksheet    'Regression-log worksheet
    Dim DetailRow           As Long         'Current detail-row target

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Resolve the regression-log worksheet
        Set WS = Suite_GetOrCreateLogSheet()
    'Resolve the current detail-row target
        DetailRow = m_DetailNextRow

'-------------------------------------------------------------------------------
' WRITE DETAIL ROW
'-------------------------------------------------------------------------------
    'Write the detailed failure row to the worksheet log
        With WS
            .Cells(DetailRow, "I").Value = m_RunTimestamp
            .Cells(DetailRow, "J").Value = m_TotalCases
            .Cells(DetailRow, "K").Value = m_CurrentCaseName
            .Cells(DetailRow, "L").Value = Trim$(FailureType)
            .Cells(DetailRow, "M").Value = MessageText

        'Write the optional error number when supplied
            If Not IsMissing(ErrNumberIn) Then
                If Not IsEmpty(ErrNumberIn) Then
                    .Cells(DetailRow, "N").Value = ErrNumberIn
                End If
            End If

        'Write the optional error description when supplied
            If Not IsMissing(ErrDescriptionIn) Then
                If Not IsEmpty(ErrDescriptionIn) Then
                    .Cells(DetailRow, "O").Value = ErrDescriptionIn
                End If
            End If
        End With

'-------------------------------------------------------------------------------
' ADVANCE POINTER
'-------------------------------------------------------------------------------
    'Advance the detail-row pointer
        m_DetailNextRow = DetailRow + 1

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release the worksheet reference
        Set WS = Nothing

End Sub

Private Sub RecordUnexpectedError( _
    ByVal ProcName As String)
'
'-------------------------------------------------------------------------------
'                            RECORD UNEXPECTED ERROR
'-------------------------------------------------------------------------------
' PURPOSE
'   Records one unexpected test-case error as a suite failure
'
' WHY THIS EXISTS
'   A regression case may fail before reaching some or all of its explicit
'   assertions. This helper converts that event into one recorded suite failure
'   and stores diagnostic detail in the worksheet log
'
' INPUTS
'   ProcName
'     Name of the regression procedure that encountered the error
'
' RETURNS
'   Nothing
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RECORD FAILURE
'-------------------------------------------------------------------------------
    'Count one synthetic assertion for the unexpected error event
        m_TotalAssertions = m_TotalAssertions + 1
    'Count one failure for the unexpected error event
        m_TotalFailures = m_TotalFailures + 1

'-------------------------------------------------------------------------------
' STORE DIAGNOSTIC
'-------------------------------------------------------------------------------
    'Write the unexpected error detail to the worksheet log
        If Len(Trim$(ProcName)) = 0 Then
            LogFailureDetail "ERROR", _
                "Unexpected error in (unknown procedure)", _
                Err.Number, _
                Err.Description
        Else
            LogFailureDetail "ERROR", _
                "Unexpected error in " & Trim$(ProcName), _
                Err.Number, _
                Err.Description
        End If

End Sub

Private Sub CaptureAppState( _
    ByRef StateOut As T_AppState)
'
'-------------------------------------------------------------------------------
'                               CAPTURE APP STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Captures the current Excel Application state used by TW regression tests
'
' WHY THIS EXISTS
'   TW tests need a precise before/after baseline for the Application
'   properties intentionally modified by the shared TW manager
'
' INPUTS
'   StateOut
'     Output structure that receives the Application snapshot
'
' RETURNS
'   Nothing
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' CAPTURE STATE
'-------------------------------------------------------------------------------
    'Copy the current Excel Application state into the output structure
        With Application
            StateOut.ScreenUpdating = .ScreenUpdating
            StateOut.EnableEvents = .EnableEvents
            StateOut.DisplayAlerts = .DisplayAlerts
            StateOut.Calculation = .Calculation
            StateOut.Cursor = .Cursor
        End With

End Sub

Private Function DelayForTimingMethod( _
    ByVal iMethod As Integer) _
    As Double
'
'-------------------------------------------------------------------------------
'                            DELAY FOR TIMING METHOD
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a practical per-method delay used by timing regression tests
'
' WHY THIS EXISTS
'   Different timing backends have different practical resolution
'   characteristics. In particular, method 6 is much coarser for test purposes
'   than the other timing methods
'
' INPUTS
'   iMethod
'     Timing backend identifier
'
' RETURNS
'   Double
'     Suggested delay in seconds for regression tests
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Use a longer delay for the coarse wall-clock method
        If iMethod = 6 Then
            DelayForTimingMethod = 1.1
            Exit Function
        End If

    'Use a shorter delay for the remaining methods
        DelayForTimingMethod = 0.05

End Function

'
'-------------------------------------------------------------------------------
'
'                               REGRESSION CASES
'
'-------------------------------------------------------------------------------
'

Private Sub Test_DefaultState()

'
'-------------------------------------------------------------------------------
'                              TEST DEFAULT STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the constructor/default state of a fresh cPerformanceManager
'   instance
'
' WHY THIS EXISTS
'   A deterministic constructor baseline is essential for predictable timing,
'   validation behavior, and TW lifecycle behavior
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT DEFAULT STATE
'     - ASSERT DEFAULT TIMING CACHE
'     - ASSERT DEFAULT TW STATE
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualBoolean, Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_DefaultState"

    Dim PerfManager         As cPerformanceManager    'Class under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Default constructor state"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT DEFAULT STATE
'-------------------------------------------------------------------------------
    'Assert the default strict-mode state
        Test_Assert_EqualBoolean True, PerfManager.StrictMode, "StrictMode defaults to True"
    'Assert that no active timing session exists yet
        Test_Assert_EqualBoolean False, PerfManager.HasActiveSession, "HasActiveSession defaults to False"
    'Assert that no active method is bound yet
        Test_Assert_EqualLong 0, PerfManager.ActiveMethodID, "ActiveMethodID defaults to 0"

'-------------------------------------------------------------------------------
' ASSERT DEFAULT TIMING CACHE
'-------------------------------------------------------------------------------
    'Assert the default raw/cached timing values
        Test_Assert_ApproxDouble 0#, PerfManager.T1, 0#, "T1 defaults to 0"
    'Assert the default raw/cached timing values
        Test_Assert_ApproxDouble 0#, PerfManager.T2, 0#, "T2 defaults to 0"
    'Assert the default raw/cached timing values
        Test_Assert_ApproxDouble 0#, PerfManager.ET, 0#, "ET defaults to 0"

'-------------------------------------------------------------------------------
' ASSERT DEFAULT TW STATE
'-------------------------------------------------------------------------------
    'Assert that no TW session is active for the new instance
        Test_Assert_EqualBoolean False, PerfManager.TW_IsActive, "TW_IsActive defaults to False"
    'Assert that the shared TW manager is currently idle
        Test_Assert_EqualLong 0, PerfManager.TW_ActiveSessionCount, "TW_ActiveSessionCount defaults to 0"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_DefaultState" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_MethodName_ValidIndices()

'
'-------------------------------------------------------------------------------
'                         TEST METHODNAME VALID INDICES
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates exact MethodName mappings for valid indices 1..6
'
' WHY THIS EXISTS
'   The method-name map is both a public diagnostic surface and a documentation
'   contract for the class
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT METHOD LABELS
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_MethodName_ValidIndices"

    Dim PerfManager         As cPerformanceManager    'Class under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "MethodName valid indices"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT METHOD LABELS
'-------------------------------------------------------------------------------
    'Assert each documented method label exactly
        Test_Assert_EqualString "Timer", PerfManager.MethodName(1), "MethodName(1)"
        Test_Assert_EqualString "GetTickCount / GetTickCount64", PerfManager.MethodName(2), "MethodName(2)"
        Test_Assert_EqualString "timeGetTime", PerfManager.MethodName(3), "MethodName(3)"
        Test_Assert_EqualString "timeGetSystemTime", PerfManager.MethodName(4), "MethodName(4)"
        Test_Assert_EqualString "QPC", PerfManager.MethodName(5), "MethodName(5)"
        Test_Assert_EqualString "Now()", PerfManager.MethodName(6), "MethodName(6)"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_MethodName_ValidIndices" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_MethodName_InvalidIndices()

'
'-------------------------------------------------------------------------------
'                        TEST METHODNAME INVALID INDICES
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates MethodName behavior for out-of-range indices
'
' WHY THIS EXISTS
'   The class documents that invalid MethodName indices should return
'   vbNullString rather than raising or returning misleading text
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT INVALID INDICES
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_MethodName_InvalidIndices"

    Dim PerfManager         As cPerformanceManager    'Class under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "MethodName invalid indices"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT INVALID INDICES
'-------------------------------------------------------------------------------
    'Assert vbNullString for representative invalid indices
        Test_Assert_EqualString vbNullString, PerfManager.MethodName(0), "MethodName(0)"
        Test_Assert_EqualString vbNullString, PerfManager.MethodName(-1), "MethodName(-1)"
        Test_Assert_EqualString vbNullString, PerfManager.MethodName(7), "MethodName(7)"
        Test_Assert_EqualString vbNullString, PerfManager.MethodName(99), "MethodName(99)"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_MethodName_InvalidIndices" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_StartTimer_SetsSessionState_AllMethods()

'
'-------------------------------------------------------------------------------
'                TEST STARTTIMER SETS SESSION STATE ALL METHODS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates StartTimer session-state transitions for all timing methods
'
' WHY THIS EXISTS
'   StartTimer is the root of the session-bound timing model. A regression in
'   this area undermines elapsed-time validity across the whole class
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT SESSION STATE ACROSS METHODS
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong,
'     Test_Assert_NonNegativeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_StartTimer_SetsSessionState_AllMethods"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim MethodIndex         As Integer                'Timing backend index

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "StartTimer sets session state for all methods"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT SESSION STATE ACROSS METHODS
'-------------------------------------------------------------------------------
    'Iterate over every documented timing backend
        For MethodIndex = 1 To 6

        'Start a new timing session for the selected backend
            PerfManager.StartTimer MethodIndex, False

        'Assert that a session is now active
            Test_Assert_EqualBoolean True, PerfManager.HasActiveSession, _
                "HasActiveSession after StartTimer(" & CStr(MethodIndex) & ")"

        'Assert that the active method ID matches the requested method
            Test_Assert_EqualLong MethodIndex, PerfManager.ActiveMethodID, _
                "ActiveMethodID after StartTimer(" & CStr(MethodIndex) & ")"

        'Assert that the method name is available for the active method
            Test_Assert_True (Len(PerfManager.MethodName(PerfManager.ActiveMethodID)) > 0), _
                "MethodName available after StartTimer(" & CStr(MethodIndex) & ")"

        'Assert that the raw start capture is nonnegative
            Test_Assert_NonNegativeDouble PerfManager.T1, _
                "T1 nonnegative after StartTimer(" & CStr(MethodIndex) & ")"

        Next MethodIndex

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_StartTimer_SetsSessionState_AllMethods" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_ElapsedSeconds_AllMethods()

'
'-------------------------------------------------------------------------------
'                        TEST ELAPSEDSECONDS ALL METHODS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates basic numeric elapsed-time behavior across all timing methods
'
' WHY THIS EXISTS
'   Numeric elapsed-time retrieval is the central timing output of the class and
'   must behave sensibly across all documented backends
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT ELAPSED-TIME BEHAVIOR ACROSS METHODS
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, DelayForTimingMethod
'   - Test_Assert_NonNegativeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_ElapsedSeconds_AllMethods"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim MethodIndex         As Integer                'Timing backend index
    Dim DelayS              As Double                 'Requested delay in seconds
    Dim ElapsedS            As Double                 'Measured elapsed seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "ElapsedSeconds across all methods"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT ELAPSED-TIME BEHAVIOR ACROSS METHODS
'-------------------------------------------------------------------------------
    'Iterate over every documented timing backend
        For MethodIndex = 1 To 6

        'Choose a practical per-method delay
            DelayS = DelayForTimingMethod(MethodIndex)

        'Start a new timing session
            PerfManager.StartTimer MethodIndex, False

        'Perform a deliberate pause so the elapsed value should become positive
            PerfManager.Pause DelayS, 1

        'Read numeric elapsed time
            ElapsedS = PerfManager.ElapsedSeconds(MethodIndex)

        'Assert that the numeric elapsed time is nonnegative
            Test_Assert_NonNegativeDouble ElapsedS, _
                "ElapsedSeconds nonnegative for method " & CStr(MethodIndex)

        'Assert that the measured value is meaningfully positive relative to the delay
            Test_Assert_True (ElapsedS >= (DelayS / 4#)), _
                "ElapsedSeconds meaningfully positive for method " & CStr(MethodIndex)

        Next MethodIndex

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_ElapsedSeconds_AllMethods" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_ElapsedTime_AllMethods()

'
'-------------------------------------------------------------------------------
'                         TEST ELAPSEDTIME ALL METHODS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates formatted elapsed-time output across all timing methods
'
' WHY THIS EXISTS
'   ElapsedTime is the public display/reporting companion to ElapsedSeconds and
'   should return readable, semantically complete output for every backend
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT FORMATTED ELAPSED-TIME OUTPUT ACROSS METHODS
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, DelayForTimingMethod
'   - Test_Assert_ContainsString, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_ElapsedTime_AllMethods"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim MethodIndex         As Integer                'Timing backend index
    Dim DelayS              As Double                 'Requested delay in seconds
    Dim TextOut             As String                 'Formatted elapsed-time output

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "ElapsedTime across all methods"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT FORMATTED ELAPSED-TIME OUTPUT ACROSS METHODS
'-------------------------------------------------------------------------------
    'Iterate over every documented timing backend
        For MethodIndex = 1 To 6
        'Choose a practical per-method delay
            DelayS = DelayForTimingMethod(MethodIndex)
        'Start a new timing session
            PerfManager.StartTimer MethodIndex, False
        'Perform a deliberate pause
            PerfManager.Pause DelayS, 1
        'Read formatted elapsed time
            TextOut = PerfManager.ElapsedTime(MethodIndex)
        'Assert that the formatted string is non-empty
            Test_Assert_True (Len(TextOut) > 0), _
                "ElapsedTime non-empty for method " & CStr(MethodIndex)
        'Assert that the formatted string contains each documented unit group
            Test_Assert_ContainsString TextOut, "milliseconds", _
                "ElapsedTime contains milliseconds for method " & CStr(MethodIndex)
            Test_Assert_ContainsString TextOut, "microseconds", _
                "ElapsedTime contains microseconds for method " & CStr(MethodIndex)
            Test_Assert_ContainsString TextOut, "nanoseconds", _
                "ElapsedTime contains nanoseconds for method " & CStr(MethodIndex)
        Next MethodIndex

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0
    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_ElapsedTime_AllMethods" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_ElapsedTime_FormatExistingSeconds()

'
'-------------------------------------------------------------------------------
'                   TEST ELAPSEDTIME FORMAT EXISTING SECONDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the ElapsedTime path that formats an already measured
'   elapsed-seconds value without taking a second timing sample
'
' WHY THIS EXISTS
'   This behavior avoids double measurement in callers that already captured
'   ElapsedSeconds separately for logging or further numeric processing
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE MEASURED ELAPSED VALUE
'     - CAPTURE PRE-FORMATTING STATE
'     - FORMAT EXISTING ELAPSED VALUE
'     - ASSERT FORMATTED OUTPUT
'     - ASSERT NO NEW TIMING SAMPLE
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_ContainsString, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_ElapsedTime_FormatExistingSeconds"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim ElapsedS            As Double                 'Measured elapsed seconds
    Dim TextOut             As String                 'Formatted elapsed-time output
    Dim T2Before            As Double                 'Cached raw end timestamp before formatting
    Dim ETBefore            As Double                 'Cached elapsed seconds before formatting

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "ElapsedTime formats an existing elapsed-seconds value"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' PREPARE MEASURED ELAPSED VALUE
'-------------------------------------------------------------------------------
    'Start a QPC timing session
        PerfManager.StartTimer 5, False
    'Perform a short pause
        PerfManager.Pause 0.05, 1
    'Measure elapsed time numerically once
        ElapsedS = PerfManager.ElapsedSeconds(5)

'-------------------------------------------------------------------------------
' CAPTURE PRE-FORMATTING STATE
'-------------------------------------------------------------------------------
    'Capture T2 before formatting-only use
        T2Before = PerfManager.T2
    'Capture ET before formatting-only use
        ETBefore = PerfManager.ET

'-------------------------------------------------------------------------------
' FORMAT EXISTING ELAPSED VALUE
'-------------------------------------------------------------------------------
    'Format the existing elapsed-seconds value directly
        TextOut = PerfManager.ElapsedTime(, ElapsedS)

'-------------------------------------------------------------------------------
' ASSERT FORMATTED OUTPUT
'-------------------------------------------------------------------------------
    'Assert that the formatted string is non-empty
        Test_Assert_True (Len(TextOut) > 0), _
            "ElapsedTime(, ElapsedSecondsIn) returns non-empty text"

    'Assert that the formatted string contains the documented unit groups
        Test_Assert_ContainsString TextOut, "milliseconds", _
            "ElapsedTime(, ElapsedSecondsIn) contains milliseconds"
        Test_Assert_ContainsString TextOut, "microseconds", _
            "ElapsedTime(, ElapsedSecondsIn) contains microseconds"
        Test_Assert_ContainsString TextOut, "nanoseconds", _
            "ElapsedTime(, ElapsedSecondsIn) contains nanoseconds"

'-------------------------------------------------------------------------------
' ASSERT NO NEW TIMING SAMPLE
'-------------------------------------------------------------------------------
    'Assert that formatting-only use does not take a new timing sample
        Test_Assert_ApproxDouble T2Before, PerfManager.T2, 0#, _
            "T2 unchanged when ElapsedTime formats an existing elapsed value"
    'Assert that formatting-only use does not update the cached elapsed value
        Test_Assert_ApproxDouble ETBefore, PerfManager.ET, 0#, _
            "ET unchanged when ElapsedTime formats an existing elapsed value"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_ElapsedTime_FormatExistingSeconds" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_ElapsedTime_LargeDurations()

'
'-------------------------------------------------------------------------------
'                       TEST ELAPSED TIME LARGE DURATIONS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that ElapsedTime formats durations at and beyond the Long
'   boundary exactly, clamps above its documented domain, and keeps its
'   negative clamp and 24-hour-free decomposition (#30)
'
' WHY THIS EXISTS
'   Whole seconds used to be narrowed with CLng(Fix(Sec)), so any supplied
'   value above 2,147,483,647 seconds raised a VBA overflow instead of being
'   formatted. Expected strings were computed independently with exact
'   integer arithmetic
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - AROUND THE LONG BOUNDARY
'     - FAR ABOVE IT, UP TO AND BEYOND THE DOMAIN LIMIT
'     - EXISTING POLICIES ARE UNCHANGED
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-10
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_ElapsedTime_LargeDurations"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Zeros           As String                 'Sub-second text for whole values

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "ElapsedTime formats durations across the Long boundary"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Formatting a supplied value needs no timing session
        Set PerfManager = New cPerformanceManager
        Zeros = " - 000 milliseconds - 000 microseconds - 000 nanoseconds"

'-------------------------------------------------------------------------------
' AROUND THE LONG BOUNDARY
'-------------------------------------------------------------------------------
    'The largest whole Long, with a half second that must survive
        Test_Assert_EqualString _
            "596523:14:07 - 500 milliseconds - 000 microseconds - 000 nanoseconds", _
            PerfManager.ElapsedTime(, 2147483647.5), _
            "2,147,483,647.5 s formats exactly"
    'One second past it used to raise an overflow
        Test_Assert_EqualString "596523:14:08" & Zeros, PerfManager.ElapsedTime(, 2147483648#), _
            "2,147,483,648 s formats without overflow"

'-------------------------------------------------------------------------------
' FAR ABOVE IT, UP TO AND BEYOND THE DOMAIN LIMIT
'-------------------------------------------------------------------------------
        Test_Assert_EqualString "277777777:46:40" & Zeros, PerfManager.ElapsedTime(, 1000000000000#), _
            "1E+12 s formats exactly"
        Test_Assert_EqualString "277777777777:46:40" & Zeros, PerfManager.ElapsedTime(, 1E+15), _
            "1E+15 s, the domain limit, formats exactly"
        Test_Assert_EqualString "277777777777:46:40" & Zeros, PerfManager.ElapsedTime(, 1E+16), _
            "Values above 1E+15 s are clamped to the domain limit"

'-------------------------------------------------------------------------------
' EXISTING POLICIES ARE UNCHANGED
'-------------------------------------------------------------------------------
        Test_Assert_EqualString "25:00:00" & Zeros, PerfManager.ElapsedTime(, 90000#), _
            "Hours do not wrap at 24"
        Test_Assert_EqualString "0:00:00" & Zeros, PerfManager.ElapsedTime(, -5#), _
            "Negative values are still clamped to zero"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_ElapsedTime_LargeDurations" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_AlignedStart_AllMethods()

'
'-------------------------------------------------------------------------------
'                         TEST ALIGNEDSTART ALL METHODS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates aligned-start timing behavior across all timing methods
'
' WHY THIS EXISTS
'   AlignToNextTick is a specialized benchmark feature and should still behave
'   sanely across all documented backends
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT ALIGNED-START BEHAVIOR ACROSS METHODS
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, DelayForTimingMethod
'   - Test_Assert_NonNegativeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_AlignedStart_AllMethods"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim MethodIndex         As Integer                'Timing backend index
    Dim DelayS              As Double                 'Requested delay in seconds
    Dim ElapsedS            As Double                 'Measured elapsed seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "AlignToNextTick across all methods"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT ALIGNED-START BEHAVIOR ACROSS METHODS
'-------------------------------------------------------------------------------
    'Iterate over every documented timing backend
        For MethodIndex = 1 To 6
        'Choose a practical per-method delay
            DelayS = DelayForTimingMethod(MethodIndex)
        'Start a new aligned timing session
            PerfManager.StartTimer MethodIndex, True
        'Perform a deliberate pause
            PerfManager.Pause DelayS, 1
        'Read numeric elapsed time
            ElapsedS = PerfManager.ElapsedSeconds(MethodIndex)
        'Assert that the aligned elapsed time is nonnegative
            Test_Assert_NonNegativeDouble ElapsedS, _
                "Aligned ElapsedSeconds nonnegative for method " & CStr(MethodIndex)
        'Assert that the aligned elapsed time is meaningfully positive
            Test_Assert_True (ElapsedS >= (DelayS / 4#)), _
                "Aligned ElapsedSeconds meaningfully positive for method " & CStr(MethodIndex)
        Next MethodIndex

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0
    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_AlignedStart_AllMethods" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Accessors_QPC()

'
'-------------------------------------------------------------------------------
'                              TEST ACCESSORS QPC
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates raw/cached accessor behavior after a QPC measurement
'
' WHY THIS EXISTS
'   T1, T2, and ET are explicit inspection/debugging surfaces and should remain
'   coherent with the underlying elapsed measurement
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE QPC MEASUREMENT
'     - ASSERT RAW ACCESSORS
'     - ASSERT CACHED ELAPSED VALUE
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_NonNegativeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Accessors_QPC"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim ElapsedS            As Double                 'Measured elapsed seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Accessors after QPC measurement"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' PREPARE QPC MEASUREMENT
'-------------------------------------------------------------------------------
    'Start a QPC timing session
        PerfManager.StartTimer 5, False
    'Perform a short pause
        PerfManager.Pause 0.03, 1
    'Read numeric elapsed time through the public API
        ElapsedS = PerfManager.ElapsedSeconds(5)

'-------------------------------------------------------------------------------
' ASSERT RAW ACCESSORS
'-------------------------------------------------------------------------------
    'Assert that the raw captures are nonnegative
        Test_Assert_NonNegativeDouble PerfManager.T1, _
            "T1 nonnegative after QPC measurement"
        Test_Assert_NonNegativeDouble PerfManager.T2, _
            "T2 nonnegative after QPC measurement"
    'Assert that the raw end capture is not earlier than the raw start capture
        Test_Assert_True (PerfManager.T2 >= PerfManager.T1), _
            "T2 >= T1 after QPC measurement"

'-------------------------------------------------------------------------------
' ASSERT CACHED ELAPSED VALUE
'-------------------------------------------------------------------------------
    'Assert that ET mirrors the cached elapsed value
        Test_Assert_ApproxDouble ElapsedS, PerfManager.ET, 0.000000001, _
            "ET matches ElapsedSeconds after QPC measurement"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0
    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Accessors_QPC" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_StrictMode_ElapsedBeforeStart()

'
'-------------------------------------------------------------------------------
'                     TEST STRICTMODE ELAPSED BEFORE START
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates strict-mode behavior when elapsed time is requested before
'   StartTimer
'
' WHY THIS EXISTS
'   Calling ElapsedSeconds before a timing session exists is a fundamental
'   contract violation that strict mode must reject
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT STRICT-MODE FAILURE
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString, Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_StrictMode_ElapsedBeforeStart"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Dummy               As Double                 'Throwaway target for the failing call

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "StrictMode: ElapsedSeconds before StartTimer"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Force strict mode explicitly for clarity
        PerfManager.StrictMode = True

'-------------------------------------------------------------------------------
' ASSERT STRICT-MODE FAILURE
'-------------------------------------------------------------------------------
    'Switch to local expected-error handling
        On Error Resume Next

    'Attempt an invalid elapsed-time read before StartTimer
        Dummy = PerfManager.ElapsedSeconds

    'Assert that an error was raised
        Test_Assert_EqualLong ERR_CPM_NO_ACTIVE_SESSION, Err.Number, _
            "Strict mode raises when ElapsedSeconds is called before StartTimer (ERR_CPM_NO_ACTIVE_SESSION)"

    'Assert that the error description mentions StartTimer
        Test_Assert_ContainsString Err.Description, "StartTimer", _
            "Strict-mode error text mentions StartTimer"

    'Clear the expected error state
        Err.Clear

    'Restore normal error handling for the remainder of the case
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_StrictMode_ElapsedBeforeStart" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_NonStrictMode_ElapsedBeforeStart()

'
'-------------------------------------------------------------------------------
'                    TEST NONSTRICTMODE ELAPSED BEFORE START
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the non-strict read status when elapsed time is requested before
'   StartTimer
'
' WHY THIS EXISTS
'   Without a session there is no measurement. Non-strict mode returns 0 and
'   must say so through cPM_ReadNoSession, so the zero is not mistaken for a
'   valid zero-duration read (#66)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - READ WITHOUT A SESSION
'     - ASSERT NO-SESSION STATUS
'     - ASSERT STATUS AFTER STARTTIMER
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_True, Test_Assert_EqualLong, Test_Assert_EqualBoolean,
'     Test_Assert_ContainsString
'
' NOTES
'   Read_StatusToErrorNumber is private, so its mapping of cPM_ReadNoSession to
'   ERR_CPM_NO_ACTIVE_SESSION is not asserted here; the strict case covers the
'   error number actually raised
'
' Author: Daniele Penza
' Updated: 2026-12-25
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_NonStrictMode_ElapsedBeforeStart"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim ElapsedS            As Double                 'Elapsed seconds returned
    Dim ElapsedText         As String                 'Formatted elapsed time

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "NonStrictMode: ElapsedSeconds before StartTimer"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Force non-strict mode
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' READ WITHOUT A SESSION
'-------------------------------------------------------------------------------
    'Request elapsed seconds before any StartTimer
        ElapsedS = PerfManager.ElapsedSeconds

'-------------------------------------------------------------------------------
' ASSERT NO-SESSION STATUS
'-------------------------------------------------------------------------------
    'Assert that no value is reported
        Test_Assert_True ElapsedS = 0#, _
            "Non-strict ElapsedSeconds before StartTimer returns 0"
    'Assert that the status says no session exists
        Test_Assert_EqualLong cPM_ReadNoSession, PerfManager.LastReadStatus, _
            "Non-strict ElapsedSeconds before StartTimer reports cPM_ReadNoSession"
    'Assert that no session was created by the read
        Test_Assert_EqualBoolean False, PerfManager.HasActiveSession, _
            "The no-session read does not create a session"
    'Assert that no endpoint was cached as a measurement
        Test_Assert_True PerfManager.T2 = 0#, _
            "The no-session read does not publish a T2 endpoint"
    'Assert that no elapsed value was cached as a measurement
        Test_Assert_True PerfManager.ET = 0#, _
            "The no-session read does not publish an ET value"
    'Measure through ElapsedTime, which delegates to ElapsedSeconds
        ElapsedText = PerfManager.ElapsedTime
    'Assert that the measuring ElapsedTime keeps the same status
        Test_Assert_EqualLong cPM_ReadNoSession, PerfManager.LastReadStatus, _
            "Measuring ElapsedTime before StartTimer reports cPM_ReadNoSession"
    'Assert that the status has its own description
        Test_Assert_ContainsString PerfManager.Read_StatusToText(cPM_ReadNoSession), "StartTimer", _
            "cPM_ReadNoSession has its own description naming StartTimer"

'-------------------------------------------------------------------------------
' ASSERT STATUS AFTER STARTTIMER
'-------------------------------------------------------------------------------
    'Start a session and read it
        PerfManager.StartTimer 5, False
        ElapsedS = PerfManager.ElapsedSeconds
    'Assert that a read within a session no longer reports the missing session
        Test_Assert_EqualLong cPM_ReadOK, PerfManager.LastReadStatus, _
            "ElapsedSeconds after StartTimer reports cPM_ReadOK"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_NonStrictMode_ElapsedBeforeStart" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_StrictMode_MethodMismatch()

'
'-------------------------------------------------------------------------------
'                        TEST STRICTMODE METHOD MISMATCH
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates strict-mode behavior for explicit elapsed-method mismatch
'
' WHY THIS EXISTS
'   The class is intentionally session-bound. Strict mode must reject attempts
'   to read elapsed time with a method different from the one that started the
'   session
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT STRICT-MODE FAILURE
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString, Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_StrictMode_MethodMismatch"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Dummy               As Double                 'Throwaway target for the failing call

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "StrictMode: explicit elapsed-method mismatch"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Force strict mode explicitly for clarity
        PerfManager.StrictMode = True
    'Start a session with method 1
        PerfManager.StartTimer 1, False
    'Perform a short pause so the session is live
        PerfManager.Pause 0.05, 1

'-------------------------------------------------------------------------------
' ASSERT STRICT-MODE FAILURE
'-------------------------------------------------------------------------------
    'Switch to local expected-error handling
        On Error Resume Next

    'Attempt an invalid explicit elapsed read with a mismatched method
        Dummy = PerfManager.ElapsedSeconds(2)

    'Assert that an error was raised
        Test_Assert_EqualLong ERR_CPM_METHOD_MISMATCH, Err.Number, _
            "Strict mode raises on explicit elapsed-method mismatch (ERR_CPM_METHOD_MISMATCH)"

    'Assert that the error description mentions the method mismatch
        Test_Assert_ContainsString Err.Description, "does not match", _
            "Strict-mode mismatch error text is informative"

    'Clear the expected error state
        Err.Clear

    'Restore normal error handling for the remainder of the case
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_StrictMode_MethodMismatch" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_StrictMode_InvalidStartMethod()

'
'-------------------------------------------------------------------------------
'                     TEST STRICTMODE INVALID START METHOD
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates strict-mode behavior for invalid start-method input
'
' WHY THIS EXISTS
'   StartTimer should fail fast in strict mode when the caller passes an invalid
'   method identifier
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT STRICT-MODE FAILURE
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString, Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_StrictMode_InvalidStartMethod"

    Dim PerfManager         As cPerformanceManager    'Class under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "StrictMode: invalid StartTimer method"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Force strict mode explicitly for clarity
        PerfManager.StrictMode = True

'-------------------------------------------------------------------------------
' ASSERT STRICT-MODE FAILURE
'-------------------------------------------------------------------------------
    'Switch to local expected-error handling
        On Error Resume Next

    'Attempt an invalid StartTimer call
        PerfManager.StartTimer 99, False

    'Assert that an error was raised
        Test_Assert_EqualLong ERR_CPM_INVALID_START_METHOD, Err.Number, _
            "Strict mode raises on invalid StartTimer method (ERR_CPM_INVALID_START_METHOD)"

    'Assert that the error description mentions invalid timer method
        Test_Assert_ContainsString Err.Description, "Invalid timer method", _
            "Strict-mode invalid-start error text is informative"

    'Clear the expected error state
        Err.Clear

    'Restore normal error handling for the remainder of the case
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_StrictMode_InvalidStartMethod" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_NonStrictMode_InvalidStartFallback()

'
'-------------------------------------------------------------------------------
'                   TEST NONSTRICTMODE INVALID START FALLBACK
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates non-strict fallback behavior for invalid start-method input
'
' WHY THIS EXISTS
'   In non-strict mode the class documents that invalid start-method inputs are
'   coerced toward a usable backend rather than immediately rejected
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - APPLY NON-STRICT FALLBACK
'     - ASSERT FALLBACK SESSION STATE
'     - ASSERT FALLBACK ELAPSED-TIME PATH
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, DelayForTimingMethod
'   - Test_Assert_EqualBoolean, Test_Assert_NonNegativeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_NonStrictMode_InvalidStartFallback"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim DelayS              As Double                 'Requested delay in seconds
    Dim ElapsedS            As Double                 'Measured elapsed seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "NonStrictMode: invalid StartTimer fallback"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Force non-strict mode
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' APPLY NON-STRICT FALLBACK
'-------------------------------------------------------------------------------
    'Call StartTimer with an invalid method
        PerfManager.StartTimer 99, False

'-------------------------------------------------------------------------------
' ASSERT FALLBACK SESSION STATE
'-------------------------------------------------------------------------------
    'Assert that a session is active after fallback
        Test_Assert_EqualBoolean True, PerfManager.HasActiveSession, _
            "Non-strict invalid StartTimer still establishes a session"

    'Assert that the resolved active method is valid
        Test_Assert_True ((PerfManager.ActiveMethodID = 5) Or (PerfManager.ActiveMethodID = 2)), _
            "Non-strict invalid StartTimer resolves to method 5 or 2"

    'Assert that the resolved active method has a non-empty name
        Test_Assert_True (Len(PerfManager.MethodName(PerfManager.ActiveMethodID)) > 0), _
            "Resolved fallback method has a valid MethodName"

'-------------------------------------------------------------------------------
' ASSERT FALLBACK ELAPSED-TIME PATH
'-------------------------------------------------------------------------------
    'Choose a practical delay for the resolved backend
        DelayS = DelayForTimingMethod(PerfManager.ActiveMethodID)

    'Perform a deliberate pause
        PerfManager.Pause DelayS, 1

    'Read elapsed time using the active-session path
        ElapsedS = PerfManager.ElapsedSeconds

    'Assert that the fallback path produces a nonnegative elapsed value
        Test_Assert_NonNegativeDouble ElapsedS, _
            "Non-strict fallback path returns nonnegative elapsed time"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_NonStrictMode_InvalidStartFallback" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_NonStrictMode_MethodMismatchFallback()

'
'-------------------------------------------------------------------------------
'                  TEST NONSTRICTMODE METHOD MISMATCH FALLBACK
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates non-strict fallback behavior for explicit elapsed-method mismatch
'
' WHY THIS EXISTS
'   In non-strict mode, an explicit elapsed-method mismatch should not raise.
'   Instead, the class should fall back to the active session method where
'   allowed
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE SESSION
'     - APPLY NON-STRICT FALLBACK
'     - ASSERT FALLBACK BEHAVIOR
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_NonNegativeDouble
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_NonStrictMode_MethodMismatchFallback"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim ElapsedS            As Double                 'Measured elapsed seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "NonStrictMode: explicit elapsed-method mismatch fallback"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Force non-strict mode
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' PREPARE SESSION
'-------------------------------------------------------------------------------
    'Start a session with method 1
        PerfManager.StartTimer 1, False
    'Perform a short pause
        PerfManager.Pause 0.05, 1

'-------------------------------------------------------------------------------
' APPLY NON-STRICT FALLBACK
'-------------------------------------------------------------------------------
    'Request elapsed time with an explicit mismatched method
        ElapsedS = PerfManager.ElapsedSeconds(2)

'-------------------------------------------------------------------------------
' ASSERT FALLBACK BEHAVIOR
'-------------------------------------------------------------------------------
    'Assert that the active method remains the original session method
        Test_Assert_EqualLong 1, PerfManager.ActiveMethodID, _
            "ActiveMethodID remains unchanged after non-strict mismatch fallback"

    'Assert that the fallback elapsed value is nonnegative
        Test_Assert_NonNegativeDouble ElapsedS, _
            "Non-strict mismatch fallback returns nonnegative elapsed time"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_NonStrictMode_MethodMismatchFallback" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_OverheadMeasurement_Seconds()

'
'-------------------------------------------------------------------------------
'                      TEST OVERHEADMEASUREMENT IN SECONDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates numeric overhead-measurement helpers across all methods
'
' WHY THIS EXISTS
'   Benchmark-support helpers are part of the public API and should remain
'   callable and sane even for coarse timing methods
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT OVERHEAD HELPERS ACROSS METHODS
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_NonNegativeDouble
'
' NOTES
'   Coarse timing methods can legitimately report very small or zero overhead
'   values, so this test asserts nonnegativity rather than strict positivity
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_OverheadMeasurement_Seconds"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim MethodIndex         As Integer                'Timing backend index
    Dim OverheadS           As Double                 'Measured overhead in seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "OverheadMeasurement_Seconds across all methods"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT OVERHEAD HELPERS ACROSS METHODS
'-------------------------------------------------------------------------------
    'Iterate over every documented timing backend
        For MethodIndex = 1 To 6

        'Measure average near-empty timing overhead with a modest iteration count
            OverheadS = PerfManager.OverheadMeasurement_Seconds(MethodIndex, 25)

        'Assert that the reported overhead is nonnegative
            Test_Assert_NonNegativeDouble OverheadS, _
                "OverheadMeasurement_Seconds nonnegative for method " & CStr(MethodIndex)

        Next MethodIndex

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_OverheadMeasurement_Seconds" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_OverheadMeasurement_Text()

'
'-------------------------------------------------------------------------------
'                         TEST OVERHEADMEASUREMENT TEXT
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates formatted overhead-measurement reporting across all methods
'
' WHY THIS EXISTS
'   The text-reporting companion to the numeric overhead helper should remain
'   readable, non-empty, and semantically informative
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT OVERHEAD TEXT ACROSS METHODS
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_OverheadMeasurement_Text"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim MethodIndex         As Integer                'Timing backend index
    Dim TextOut             As String                 'Formatted overhead text

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "OverheadMeasurement_Text across all methods"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT OVERHEAD TEXT ACROSS METHODS
'-------------------------------------------------------------------------------
    'Iterate over every documented timing backend
        For MethodIndex = 1 To 6

        'Read formatted overhead text for the current backend using a small explicit iteration count
            TextOut = PerfManager.OverheadMeasurement_Text(MethodIndex, 25)

        'Assert that the formatted string is non-empty
            Test_Assert_True (Len(TextOut) > 0), _
                "OverheadMeasurement_Text non-empty for method " & CStr(MethodIndex)

        'Assert that the backend label appears in the formatted string
            Test_Assert_ContainsString TextOut, PerfManager.MethodName(MethodIndex), _
                "OverheadMeasurement_Text contains backend label for method " & CStr(MethodIndex)

        'Assert that the formatted string mentions seconds
            Test_Assert_ContainsString TextOut, "seconds", _
                "OverheadMeasurement_Text contains seconds for method " & CStr(MethodIndex)

        Next MethodIndex

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_OverheadMeasurement_Text" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Diagnostics_Properties()

'
'-------------------------------------------------------------------------------
'                          TEST DIAGNOSTICS PROPERTIES
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates diagnostic and informational properties
'
' WHY THIS EXISTS
'   The class exposes several human-readable and numeric diagnostics that are
'   useful for environment inspection, troubleshooting, and documentation
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT TEXT DIAGNOSTICS
'     - ASSERT NUMERIC DIAGNOSTICS
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString, Test_Assert_NonNegativeDouble,
'     Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Diagnostics_Properties"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim TextOut             As String                 'Diagnostic text
    Dim QpcHz               As Double                 'Numeric QPC frequency

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Diagnostic and informational properties"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT TEXT DIAGNOSTICS
'-------------------------------------------------------------------------------
    'Read and validate the nominal system tick-interval text
        TextOut = PerfManager.Get_SystemTickInterval
        Test_Assert_True (Len(TextOut) > 0), _
            "Get_SystemTickInterval is non-empty"
        Test_Assert_ContainsString TextOut, "Tick Interval", _
            "Get_SystemTickInterval contains label text"

    'Read and validate the QPC tick-interval text
        TextOut = PerfManager.QPC_Get_SystemTickInterval
        Test_Assert_True (Len(TextOut) > 0), _
            "QPC_Get_SystemTickInterval is non-empty"
        Test_Assert_ContainsString TextOut, "QPC Tick interval", _
            "QPC_Get_SystemTickInterval contains label text"

    'Read and validate the QPC frequency text
        TextOut = PerfManager.QPC_FrequencyPerSecond
        Test_Assert_True (Len(TextOut) > 0), _
            "QPC_FrequencyPerSecond is non-empty"
        Test_Assert_ContainsString TextOut, "QPC Tick frequency", _
            "QPC_FrequencyPerSecond contains label text"

'-------------------------------------------------------------------------------
' ASSERT NUMERIC DIAGNOSTICS
'-------------------------------------------------------------------------------
    'Read and validate the numeric QPC frequency
        QpcHz = PerfManager.QPC_FrequencyPerSecond_Value
        Test_Assert_NonNegativeDouble QpcHz, _
            "QPC_FrequencyPerSecond_Value is nonnegative"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Diagnostics_Properties" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Pause_Method1()

'
'-------------------------------------------------------------------------------
'                              TEST PAUSE METHOD 1
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates Pause method 1 (Sleep API) using QPC timing
'
' WHY THIS EXISTS
'   Pause method 1 is the lowest-overhead pause path and should produce a delay
'   reasonably close to the requested duration
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT PAUSE METHOD 1
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_InRangeDouble
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Pause_Method1"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim ElapsedS            As Double                 'Measured elapsed seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Pause method 1 (Sleep)"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT PAUSE METHOD 1
'-------------------------------------------------------------------------------
    'Start QPC timing
        PerfManager.StartTimer 5, False
    'Pause for 1 second using method 1
        PerfManager.Pause 1, 1
    'Measure elapsed time using QPC
        ElapsedS = PerfManager.ElapsedSeconds(5)
    'Assert that the measured pause lies within a practical tolerance band
        Test_Assert_InRangeDouble 0.8, 1.25, ElapsedS, _
            "Pause method 1 elapsed range"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Pause_Method1" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Pause_Method2()

'
'-------------------------------------------------------------------------------
'                              TEST PAUSE METHOD 2
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates Pause method 2 (Timer + DoEvents loop) using QPC timing
'
' WHY THIS EXISTS
'   Pause method 2 is a yielding pause path and should still respect the
'   requested duration within a practical tolerance
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT PAUSE METHOD 2
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_InRangeDouble
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Pause_Method2"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim ElapsedS            As Double                 'Measured elapsed seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Pause method 2 (Timer + DoEvents)"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT PAUSE METHOD 2
'-------------------------------------------------------------------------------
    'Start QPC timing
        PerfManager.StartTimer 5, False
    'Pause for 1 second using method 2
        PerfManager.Pause 1, 2
    'Measure elapsed time using QPC
        ElapsedS = PerfManager.ElapsedSeconds(5)
    'Assert that the measured pause lies within a practical tolerance band
        Test_Assert_InRangeDouble 0.8, 1.25, ElapsedS, _
            "Pause method 2 elapsed range"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Pause_Method2" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Pause_Method3()

'
'-------------------------------------------------------------------------------
'                              TEST PAUSE METHOD 3
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates both method-3 paths using independent QPC elapsed timing
'
' WHY THIS EXISTS
'   The 1-second request covers only the Timer guard (budget below 2 seconds).
'   The 2.5-second request enters the coarse Application.Wait loop on a quiet
'   host, then the Timer guard. Its upper bound detects an extra coarse second.
'   Allow 0.05 seconds early for Timer quantization versus QPC and 0.25 seconds
'   late for Timer/DoEvents scheduling on the controlled certification host.
'   This tolerance is below one whole-second API tick; it is not a hard OS
'   scheduling guarantee. Host suspension or heavy load invalidates this run.
'   Adds one assertion and approximately 2.5 seconds; case count is unchanged.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT PAUSE METHOD 3
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_InRangeDouble
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Pause_Method3"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim ElapsedS            As Double                 'Measured elapsed seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Pause method 3 (Timer guard and Application.Wait)"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT PAUSE METHOD 3
'-------------------------------------------------------------------------------
    'Start QPC timing
        PerfManager.StartTimer 5, True
    'Sub-two-second request: the coarse wait is skipped; only the Timer guard runs
        PerfManager.Pause 1, 3
    'Measure elapsed time using QPC
        ElapsedS = PerfManager.ElapsedSeconds(5)
    'Assert that the measured pause lies within a broad practical range
        Test_Assert_InRangeDouble 0.8, 1.5, ElapsedS, _
            "Pause method 3 short request: Timer guard elapsed range"

    'Restart independent QPC timing for a request with enough coarse-wait budget
        PerfManager.StartTimer cPM_MethodQPC, True
    'At entry 2.5 seconds remain, exceeding the 2-second Application.Wait guard
        PerfManager.Pause 2.5, cPM_PauseAppWait
    'Measure the complete coarse wait plus trailing Timer guard
        ElapsedS = PerfManager.ElapsedSeconds(cPM_MethodQPC)
    'Bound early completion and overshoot without allowing an extra coarse second
        Test_Assert_InRangeDouble 2.45, 2.75, ElapsedS, _
            "Pause method 3 coarse request: Application.Wait plus Timer guard"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Pause_Method3" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Pause_Method4()

'
'-------------------------------------------------------------------------------
'                              TEST PAUSE METHOD 4
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates Pause method 4 (Now + DoEvents loop) using QPC timing
'
' WHY THIS EXISTS
'   The Date/Now loop path is coarser and higher-overhead than Sleep or QPC,
'   but it should still approximate the requested delay within a practical
'   range
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT PAUSE METHOD 4
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_InRangeDouble
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Pause_Method4"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim ElapsedS            As Double                 'Measured elapsed seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Pause method 4 (Now + DoEvents)"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT PAUSE METHOD 4
'-------------------------------------------------------------------------------
    'Start QPC timing
        PerfManager.StartTimer 5, True
    'Pause for 1 second using method 4
        PerfManager.Pause 1, 4
    'Measure elapsed time using QPC
        ElapsedS = PerfManager.ElapsedSeconds(5)
    'Assert that the measured pause lies within a broad practical range
        Test_Assert_InRangeDouble 0.8, 1.5, ElapsedS, _
            "Pause method 4 elapsed range"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Pause_Method4" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Method4_TimeGetSystemTime_NonZeroAndAdvances()

'
'-------------------------------------------------------------------------------
'             TEST METHOD 4 TIMEGETSYSTEMTIME NONZERO AND ADVANCES
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that method 4 obtains real, nonzero timeGetSystemTime timestamps
'   that advance over a real delay.
'
' WHY THIS EXISTS
'   Method 4 depends on the MMTIME structure layout. A wrong layout can cause
'   timeGetSystemTime to fail or return unusable data. This test verifies that
'   method 4 captures a nonzero start timestamp, advances after a real delay,
'   and produces a positive elapsed-time value. The class has no zero fallback:
'   a failed read or a non-TIME_MS format raises in strict mode, but a read that
'   succeeds with an empty Units field is not rejected, which is what the
'   nonzero checks guard against.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Starts a method 4 timing session.
'   - Verifies that the raw start timestamp is greater than zero.
'   - Pauses briefly using the class Pause method.
'   - Reads elapsed seconds using method 4.
'   - Verifies that the end timestamp is greater than the start timestamp.
'   - Verifies that elapsed seconds is positive and reasonable.
'
' ERROR POLICY
'   Records unexpected errors through the suite logging helper.
'
' DEPENDENCIES
'   - cPerformanceManager
'   - DelayForTimingMethod
'   - Test_Assert_True
'   - Test_Assert_InRangeDouble
'   - Case_Begin
'   - Case_Finalize
'   - RecordUnexpectedError
'
' NOTES
'   This test intentionally uses Pause method 1 so the delay mechanism is not
'   itself dependent on method 4.
'
' Author: Daniele Penza
' Updated: 2026-10-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_Method4_TimeGetSystemTime_NonZeroAndAdvances"

    Dim PerfManager As cPerformanceManager    'Class under test
    Dim DelayS      As Double                 'Requested delay in seconds
    Dim ElapsedS    As Double                 'Measured elapsed seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route unexpected failures to the suite logger
        On Error GoTo Err_Handler
    'Start the test case
        Case_Begin "Method 4 timeGetSystemTime nonzero and advances"
    'Create the class under test
        Set PerfManager = New cPerformanceManager
    'Use the timing-method-specific delay from the test harness
        DelayS = DelayForTimingMethod(4)
    'Enforce a practical minimum delay for millisecond counter advancement
        If DelayS < 0.05 Then DelayS = 0.05

'-------------------------------------------------------------------------------
' ASSERT METHOD 4 REAL TIMESTAMP
'-------------------------------------------------------------------------------
    'Start a method 4 session
        PerfManager.StartTimer 4, False
    'Assert that method 4 did not return an empty (zero) start timestamp
        Test_Assert_True PerfManager.T1 > 0#, _
            "Method 4 start timestamp is greater than zero"
    'Pause using Sleep-based pause method 1
        PerfManager.Pause DelayS, 1
    'Measure elapsed seconds using method 4
        ElapsedS = PerfManager.ElapsedSeconds(4)
    'Assert that method 4 produced a nonzero end timestamp
        Test_Assert_True PerfManager.T2 > 0#, _
            "Method 4 end timestamp is greater than zero"
    'Assert that method 4 advanced after the deliberate delay
        Test_Assert_True PerfManager.T2 > PerfManager.T1, _
            "Method 4 end timestamp is greater than start timestamp"
    'Assert that elapsed time is positive and reasonable
        Test_Assert_InRangeDouble 0.001, 10#, ElapsedS, _
            "Method 4 elapsed seconds positive and reasonable"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Reset class environment explicitly
        If Not PerfManager Is Nothing Then PerfManager.ResetEnvironment
    'Release object reference
        Set PerfManager = Nothing
    'Finalize the test case
        Case_Finalize
    'Exit normally
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Err_Handler:
    'Record the unexpected error
        RecordUnexpectedError "Test_Method4_TimeGetSystemTime_NonZeroAndAdvances" ' style-ignore: ErrorCapture
    'Attempt cleanup
        On Error Resume Next
        If Not PerfManager Is Nothing Then PerfManager.ResetEnvironment
        Set PerfManager = Nothing
        On Error GoTo 0
    'Finalize the test case
        Case_Finalize

End Sub

Private Sub Test_TW_BlankKeyValidation()

'
'-------------------------------------------------------------------------------
'                         TEST TW BLANK KEY VALIDATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates blank-key behavior in the shared TW manager
'
' WHY THIS EXISTS
'   Blank keys must remain rejected because they would otherwise create
'   collisions or ambiguous shared-session bookkeeping
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT BLANK-KEY BEGINSESSION
'     - ASSERT BLANK-KEY ENDSESSION
'     - ASSERT BLANK-KEY ISINSTANCEACTIVE
'     - RESTORE NORMAL ERROR HANDLING
'   At CleanExit it ends every shared TW session on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - M_cPM_TimeWasters: PM_TW_BeginSession, PM_TW_EndAllSessions,
'     PM_TW_EndSession, PM_TW_IsInstanceActive, its TW error constants
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_TW_BlankKeyValidation"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "TW manager blank-key validation"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' ASSERT BLANK-KEY BEGINSESSION
'-------------------------------------------------------------------------------
    'Switch to local expected-error handling
        On Error Resume Next
    'Attempt an invalid blank-key begin
        PM_TW_BeginSession ""
    'Assert that blank-key begin raises
        Test_Assert_EqualLong ERR_TW_BEGIN_BLANK_KEY, Err.Number, _
            "PM_TW_BeginSession raises on blank key (ERR_TW_BEGIN_BLANK_KEY)"
    'Clear the expected error state
        Err.Clear

'-------------------------------------------------------------------------------
' ASSERT BLANK-KEY ENDSESSION
'-------------------------------------------------------------------------------
    'Attempt an invalid blank-key end
        PM_TW_EndSession ""
    'Assert that blank-key end raises
        Test_Assert_EqualLong ERR_TW_END_BLANK_KEY, Err.Number, _
            "PM_TW_EndSession raises on blank key (ERR_TW_END_BLANK_KEY)"
    'Clear the expected error state
        Err.Clear

'-------------------------------------------------------------------------------
' ASSERT BLANK-KEY ISINSTANCEACTIVE
'-------------------------------------------------------------------------------
    'Attempt an invalid blank-key activity query
        Call PM_TW_IsInstanceActive("")
    'Assert that blank-key activity query raises
        Test_Assert_EqualLong ERR_TW_ISACTIVE_BLANK_KEY, Err.Number, _
            "PM_TW_IsInstanceActive raises on blank key (ERR_TW_ISACTIVE_BLANK_KEY)"
    'Clear the expected error state
        Err.Clear

'-------------------------------------------------------------------------------
' RESTORE NORMAL ERROR HANDLING
'-------------------------------------------------------------------------------
    'Restore normal error handling for the remainder of the case
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Force the shared TW manager to a clean baseline on a best-effort basis
        On Error Resume Next
        PM_TW_EndAllSessions
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_TW_BlankKeyValidation" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_TW_SingleInstance()

'
'-------------------------------------------------------------------------------
'                            TEST TW SINGLE INSTANCE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates single-instance TW lifecycle behavior
'
' WHY THIS EXISTS
'   The class publicly exposes TW lifecycle control, and the simplest shared
'   manager behavior must work correctly before overlapping cases are tested
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT PRECONDITIONS
'     - ACTIVATE TW SUPPRESSION
'     - ASSERT ACTIVE STATE
'     - ASSERT FORCED APPLICATION STATE
'     - DEACTIVATE TW SUPPRESSION
'     - ASSERT RESTORED STATE
'     - ASSERT BASELINE RESTORATION
'   At CleanExit it resets and releases PerfManager and ends every shared TW
'   session on a best-effort basis (On Error Resume Next), then calls
'   Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_EndAllSessions
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, CaptureAppState
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_TW_SingleInstance"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Baseline            As T_AppState             'Captured Application baseline

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "TW single-instance lifecycle"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Capture the current Application baseline
        CaptureAppState Baseline

'-------------------------------------------------------------------------------
' ASSERT PRECONDITIONS
'-------------------------------------------------------------------------------
    'Assert that the instance starts inactive with zero shared TW sessions
        Test_Assert_EqualBoolean False, PerfManager.TW_IsActive, _
            "TW_IsActive before TW_Turn_OFF"
        Test_Assert_EqualLong 0, PerfManager.TW_ActiveSessionCount, _
            "TW_ActiveSessionCount before TW_Turn_OFF"

'-------------------------------------------------------------------------------
' ACTIVATE TW SUPPRESSION
'-------------------------------------------------------------------------------
    'Begin TW suppression for the instance with no exemptions
        PerfManager.TW_Turn_OFF TW_Enum.None

'-------------------------------------------------------------------------------
' ASSERT ACTIVE STATE
'-------------------------------------------------------------------------------
    'Assert that the instance is now active
        Test_Assert_EqualBoolean True, PerfManager.TW_IsActive, _
            "TW_IsActive after TW_Turn_OFF"

    'Assert that exactly one shared TW session is active
        Test_Assert_EqualLong 1, PerfManager.TW_ActiveSessionCount, _
            "TW_ActiveSessionCount after TW_Turn_OFF"

'-------------------------------------------------------------------------------
' ASSERT FORCED APPLICATION STATE
'-------------------------------------------------------------------------------
    'Assert forced benchmark/performance-state values
        Test_Assert_EqualBoolean False, Application.ScreenUpdating, _
            "ScreenUpdating forced OFF"
        Test_Assert_EqualBoolean False, Application.EnableEvents, _
            "EnableEvents forced OFF"
        Test_Assert_EqualBoolean False, Application.DisplayAlerts, _
            "DisplayAlerts forced OFF"
        Test_Assert_EqualLong xlCalculationManual, Application.Calculation, _
            "Calculation forced MANUAL"
        Test_Assert_EqualLong xlWait, Application.Cursor, _
            "Cursor forced WAIT"

'-------------------------------------------------------------------------------
' DEACTIVATE TW SUPPRESSION
'-------------------------------------------------------------------------------
    'End TW suppression for the instance
        PerfManager.TW_Turn_ON

'-------------------------------------------------------------------------------
' ASSERT RESTORED STATE
'-------------------------------------------------------------------------------
    'Assert that the instance is now inactive
        Test_Assert_EqualBoolean False, PerfManager.TW_IsActive, _
            "TW_IsActive after TW_Turn_ON"

    'Assert that the shared TW manager is idle again
        Test_Assert_EqualLong 0, PerfManager.TW_ActiveSessionCount, _
            "TW_ActiveSessionCount after TW_Turn_ON"

'-------------------------------------------------------------------------------
' ASSERT BASELINE RESTORATION
'-------------------------------------------------------------------------------
    'Assert baseline restoration
        Test_Assert_EqualBoolean Baseline.ScreenUpdating, Application.ScreenUpdating, _
            "ScreenUpdating restored"
        Test_Assert_EqualBoolean Baseline.EnableEvents, Application.EnableEvents, _
            "EnableEvents restored"
        Test_Assert_EqualBoolean Baseline.DisplayAlerts, Application.DisplayAlerts, _
            "DisplayAlerts restored"
        Test_Assert_EqualLong Baseline.Calculation, Application.Calculation, _
            "Calculation restored"
        Test_Assert_EqualLong Baseline.Cursor, Application.Cursor, _
            "Cursor restored"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If

    'Force the shared TW manager to a clean baseline
        PM_TW_EndAllSessions
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_TW_SingleInstance" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_TW_OverlappingInstances()

'
'-------------------------------------------------------------------------------
'                         TEST TW OVERLAPPING INSTANCES
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates overlapping multi-instance TW lifecycle behavior
'
' WHY THIS EXISTS
'   The shared TW manager exists specifically because overlapping class
'   instances must be coordinated safely. This is one of the most important
'   architectural regression surfaces in the project
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ACTIVATE INSTANCE 1
'     - ASSERT STATE AFTER INSTANCE 1 BEGINS
'     - ACTIVATE INSTANCE 2
'     - ASSERT OVERLAPPING ACTIVE STATE
'     - END INSTANCE 1
'     - ASSERT STATE AFTER INSTANCE 1 ENDS
'     - END INSTANCE 2
'     - ASSERT FINAL RESTORED STATE
'   At CleanExit it resets and releases PerfManager1 and PerfManager2 and ends
'   every shared TW session on a best-effort basis (On Error Resume Next), then
'   calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_EndAllSessions
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, CaptureAppState
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_TW_OverlappingInstances"

    Dim PerfManager1        As cPerformanceManager    'First class instance
    Dim PerfManager2        As cPerformanceManager    'Second class instance
    Dim Baseline            As T_AppState             'Captured Application baseline

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "TW overlapping multi-instance lifecycle"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create both class instances
        Set PerfManager1 = New cPerformanceManager
        Set PerfManager2 = New cPerformanceManager
    'Capture the current Application baseline
        CaptureAppState Baseline

'-------------------------------------------------------------------------------
' ACTIVATE INSTANCE 1
'-------------------------------------------------------------------------------
    'Begin TW suppression on the first instance with no exemptions
        PerfManager1.TW_Turn_OFF TW_Enum.None

'-------------------------------------------------------------------------------
' ASSERT STATE AFTER INSTANCE 1 BEGINS
'-------------------------------------------------------------------------------
    'Assert the shared active-session count after instance 1 begins
        Test_Assert_EqualLong 1, PerfManager1.TW_ActiveSessionCount, _
            "Shared TW count after instance 1 begins"

'-------------------------------------------------------------------------------
' ACTIVATE INSTANCE 2
'-------------------------------------------------------------------------------
    'Begin TW suppression on the second instance while exempting ScreenUpdating
        PerfManager2.TW_Turn_OFF TW_Enum.ScreenUpdating

'-------------------------------------------------------------------------------
' ASSERT OVERLAPPING ACTIVE STATE
'-------------------------------------------------------------------------------
    'Assert the shared active-session count after instance 2 begins
        Test_Assert_EqualLong 2, PerfManager2.TW_ActiveSessionCount, _
            "Shared TW count after instance 2 begins"

    'Assert that ScreenUpdating is still forced OFF because instance 1 still requires it
        Test_Assert_EqualBoolean False, Application.ScreenUpdating, _
            "ScreenUpdating remains forced OFF with overlapping sessions"

    'Assert that the remaining shared flags are still forced OFF / MANUAL / WAIT
        Test_Assert_EqualBoolean False, Application.EnableEvents, _
            "EnableEvents remains forced OFF with overlapping sessions"
        Test_Assert_EqualBoolean False, Application.DisplayAlerts, _
            "DisplayAlerts remains forced OFF with overlapping sessions"
        Test_Assert_EqualLong xlCalculationManual, Application.Calculation, _
            "Calculation remains MANUAL with overlapping sessions"
        Test_Assert_EqualLong xlWait, Application.Cursor, _
            "Cursor remains WAIT with overlapping sessions"

'-------------------------------------------------------------------------------
' END INSTANCE 1
'-------------------------------------------------------------------------------
    'End the first instance's TW participation
        PerfManager1.TW_Turn_ON

'-------------------------------------------------------------------------------
' ASSERT STATE AFTER INSTANCE 1 ENDS
'-------------------------------------------------------------------------------
    'Assert the shared active-session count after instance 1 ends
        Test_Assert_EqualLong 1, PerfManager2.TW_ActiveSessionCount, _
            "Shared TW count after instance 1 ends"

    'Assert instance-local activity state after instance 1 ends
        Test_Assert_EqualBoolean False, PerfManager1.TW_IsActive, _
            "Instance 1 inactive after TW_Turn_ON"
        Test_Assert_EqualBoolean True, PerfManager2.TW_IsActive, _
            "Instance 2 still active after instance 1 ends"

    'Assert that ScreenUpdating now returns to baseline because the remaining
    'instance exempts that flag
        Test_Assert_EqualBoolean Baseline.ScreenUpdating, Application.ScreenUpdating, _
            "ScreenUpdating restored to baseline when only instance 2 remains"

    'Assert that the remaining flags are still forced by the second instance
        Test_Assert_EqualBoolean False, Application.EnableEvents, _
            "EnableEvents still forced OFF by instance 2"
        Test_Assert_EqualBoolean False, Application.DisplayAlerts, _
            "DisplayAlerts still forced OFF by instance 2"
        Test_Assert_EqualLong xlCalculationManual, Application.Calculation, _
            "Calculation still MANUAL by instance 2"
        Test_Assert_EqualLong xlWait, Application.Cursor, _
            "Cursor still WAIT by instance 2"

'-------------------------------------------------------------------------------
' END INSTANCE 2
'-------------------------------------------------------------------------------
    'End the second instance's TW participation
        PerfManager2.TW_Turn_ON

'-------------------------------------------------------------------------------
' ASSERT FINAL RESTORED STATE
'-------------------------------------------------------------------------------
    'Assert the shared manager is now idle
        Test_Assert_EqualLong 0, PerfManager2.TW_ActiveSessionCount, _
            "Shared TW count after instance 2 ends"

    'Assert full baseline restoration
        Test_Assert_EqualBoolean Baseline.ScreenUpdating, Application.ScreenUpdating, _
            "ScreenUpdating restored after final TW session ends"
        Test_Assert_EqualBoolean Baseline.EnableEvents, Application.EnableEvents, _
            "EnableEvents restored after final TW session ends"
        Test_Assert_EqualBoolean Baseline.DisplayAlerts, Application.DisplayAlerts, _
            "DisplayAlerts restored after final TW session ends"
        Test_Assert_EqualLong Baseline.Calculation, Application.Calculation, _
            "Calculation restored after final TW session ends"
        Test_Assert_EqualLong Baseline.Cursor, Application.Cursor, _
            "Cursor restored after final TW session ends"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the first instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager1 Is Nothing Then
            PerfManager1.ResetEnvironment
            Set PerfManager1 = Nothing
        End If

    'Release any environment changes held by the second instance on a best-effort basis
        If Not PerfManager2 Is Nothing Then
            PerfManager2.ResetEnvironment
            Set PerfManager2 = Nothing
        End If

    'Force the shared TW manager to a clean baseline
        PM_TW_EndAllSessions
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_TW_OverlappingInstances" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_ResetEnvironment_Idempotent()

'
'-------------------------------------------------------------------------------
'                       TEST RESETENVIRONMENT IDEMPOTENT
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that ResetEnvironment is safe to call more than once and correctly
'   cleans up active environment changes
'
' WHY THIS EXISTS
'   ResetEnvironment is the explicit cleanup contract for the class. Its
'   idempotence is important for defensive calling patterns and error-handling
'   cleanup paths
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - EXERCISE CLEANUP SURFACES
'     - APPLY EXPLICIT CLEANUP TWICE
'     - ASSERT INSTANCE / SHARED STATE
'     - ASSERT APPLICATION BASELINE RESTORATION
'   At CleanExit it resets and releases PerfManager and ends every shared TW
'   session on a best-effort basis (On Error Resume Next), then calls
'   Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_EndAllSessions
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, CaptureAppState
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_ResetEnvironment_Idempotent"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Baseline            As T_AppState             'Captured Application baseline
    Dim Dummy               As Double                 'Throwaway elapsed-time holder

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "ResetEnvironment idempotence"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Capture the current Application baseline
        CaptureAppState Baseline

'-------------------------------------------------------------------------------
' EXERCISE CLEANUP SURFACES
'-------------------------------------------------------------------------------
    'Activate TW suppression for the instance
        PerfManager.TW_Turn_OFF TW_Enum.None
    'Start method 3 so that timer-resolution activation may occur
        PerfManager.StartTimer 3, False
    'Perform a short pause and read elapsed time to exercise the method 3 path
        PerfManager.Pause 0.03, 1
        Dummy = PerfManager.ElapsedSeconds(3)

'-------------------------------------------------------------------------------
' APPLY EXPLICIT CLEANUP TWICE
'-------------------------------------------------------------------------------
    'Call the explicit cleanup routine for the first time
        PerfManager.ResetEnvironment
    'Call the explicit cleanup routine a second time to validate idempotence
        PerfManager.ResetEnvironment

'-------------------------------------------------------------------------------
' ASSERT INSTANCE / SHARED STATE
'-------------------------------------------------------------------------------
    'Assert that the instance is no longer active in TW
        Test_Assert_EqualBoolean False, PerfManager.TW_IsActive, _
            "TW_IsActive is False after repeated ResetEnvironment"
    'Assert that the shared TW manager is idle
        Test_Assert_EqualLong 0, PerfManager.TW_ActiveSessionCount, _
            "TW_ActiveSessionCount is 0 after repeated ResetEnvironment"

'-------------------------------------------------------------------------------
' ASSERT APPLICATION BASELINE RESTORATION
'-------------------------------------------------------------------------------
    'Assert Application baseline restoration
        Test_Assert_EqualBoolean Baseline.ScreenUpdating, Application.ScreenUpdating, _
            "ScreenUpdating restored after repeated ResetEnvironment"
        Test_Assert_EqualBoolean Baseline.EnableEvents, Application.EnableEvents, _
            "EnableEvents restored after repeated ResetEnvironment"
        Test_Assert_EqualBoolean Baseline.DisplayAlerts, Application.DisplayAlerts, _
            "DisplayAlerts restored after repeated ResetEnvironment"
        Test_Assert_EqualLong Baseline.Calculation, Application.Calculation, _
            "Calculation restored after repeated ResetEnvironment"
        Test_Assert_EqualLong Baseline.Cursor, Application.Cursor, _
            "Cursor restored after repeated ResetEnvironment"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any remaining environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If

    'Force the shared TW manager to a clean baseline
        PM_TW_EndAllSessions
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_ResetEnvironment_Idempotent" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Checkpoint_BeforeStart()

'
'-------------------------------------------------------------------------------
'                         TEST CHECKPOINT BEFORE START
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that Checkpoint raises before StartTimer
'
' WHY THIS EXISTS
'   Checkpoint capture is valid only within an active timing session
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT CHECKPOINT REJECTION
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString, Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Checkpoint_BeforeStart"

    Dim PerfManager         As cPerformanceManager    'Class under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Checkpoint before StartTimer"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT CHECKPOINT REJECTION
'-------------------------------------------------------------------------------
    'Switch to local expected-error handling
        On Error Resume Next

    'Attempt checkpoint capture before a timing session exists
        PerfManager.Checkpoint "Phase 1"

    'Assert that an error was raised
        Test_Assert_EqualLong ERR_CPM_CHECKPOINT_NO_SESSION, Err.Number, _
            "Checkpoint raises before StartTimer (ERR_CPM_CHECKPOINT_NO_SESSION)"

    'Assert that the error text mentions StartTimer
        Test_Assert_ContainsString Err.Description, "StartTimer", _
            "Checkpoint-before-start error text mentions StartTimer"

    'Clear the expected error state
        Err.Clear

    'Restore normal error handling for the remainder of the case
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Checkpoint_BeforeStart" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_SetRunLabel_BeforeFirstCheckpoint()

'
'-------------------------------------------------------------------------------
'                   TEST SETRUNLABEL BEFORE FIRST CHECKPOINT
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates SetRunLabel behavior before the first checkpoint
'
' WHY THIS EXISTS
'   Run labels are intended to tag structured checkpoint output for the current
'   timing session
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE SESSION
'     - APPLY RUN LABEL
'     - ASSERT RUN-LABEL STATE
'     - CAPTURE ONE CHECKPOINT
'     - ASSERT EXPORTED RUN LABEL
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_SetRunLabel_BeforeFirstCheckpoint"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Arr                 As Variant                'Structured report export

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "SetRunLabel before first checkpoint"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' PREPARE SESSION
'-------------------------------------------------------------------------------
    'Start a fresh timing session
        PerfManager.StartTimer 5, False

'-------------------------------------------------------------------------------
' APPLY RUN LABEL
'-------------------------------------------------------------------------------
    'Assign the run label before any checkpoint is captured
        PerfManager.SetRunLabel "Run A"

'-------------------------------------------------------------------------------
' ASSERT RUN-LABEL STATE
'-------------------------------------------------------------------------------
    'Assert that the current run label was stored
        Test_Assert_EqualString "Run A", PerfManager.RunLabel, _
            "RunLabel stored before first checkpoint"

'-------------------------------------------------------------------------------
' CAPTURE ONE CHECKPOINT
'-------------------------------------------------------------------------------
    'Perform a short pause
        PerfManager.Pause 0.02, 1
    'Capture one named checkpoint
        PerfManager.Checkpoint "Phase 1"

'-------------------------------------------------------------------------------
' ASSERT EXPORTED RUN LABEL
'-------------------------------------------------------------------------------
    'Export the structured checkpoint report
        Arr = PerfManager.ReportAsArray

    'Assert one captured checkpoint
        Test_Assert_EqualLong 1, PerfManager.CheckpointCount, _
            "CheckpointCount after first labeled checkpoint"

    'Assert that the exported run label matches the assigned label
        Test_Assert_EqualString "Run A", CStr(Arr(2, 1)), _
            "ReportAsArray exports the assigned run label"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_SetRunLabel_BeforeFirstCheckpoint" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_SetRunLabel_AfterFirstCheckpoint()

'
'-------------------------------------------------------------------------------
'                    TEST SETRUNLABEL AFTER FIRST CHECKPOINT
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that SetRunLabel raises after checkpoint capture has begun
'
' WHY THIS EXISTS
'   The class contract requires the run label to be set before the first
'   checkpoint of the current timing session
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE SESSION
'     - ASSERT RUN-LABEL REJECTION
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString, Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_SetRunLabel_AfterFirstCheckpoint"

    Dim PerfManager         As cPerformanceManager    'Class under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "SetRunLabel after first checkpoint"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' PREPARE SESSION
'-------------------------------------------------------------------------------
    'Start a fresh timing session
        PerfManager.StartTimer 5, False
    'Perform a short pause
        PerfManager.Pause 0.02, 1
    'Capture the first checkpoint
        PerfManager.Checkpoint "Phase 1"

'-------------------------------------------------------------------------------
' ASSERT RUN-LABEL REJECTION
'-------------------------------------------------------------------------------
    'Switch to local expected-error handling
        On Error Resume Next

    'Attempt to assign a run label after checkpoint capture has begun
        PerfManager.SetRunLabel "Late Label"

    'Assert that an error was raised
        Test_Assert_EqualLong ERR_CPM_RUNLABEL_AFTER_CAPTURE, Err.Number, _
            "SetRunLabel raises after first checkpoint (ERR_CPM_RUNLABEL_AFTER_CAPTURE)"

    'Assert that the error text mentions the first checkpoint rule
        Test_Assert_ContainsString Err.Description, "first checkpoint", _
            "SetRunLabel-after-checkpoint error text is informative"

    'Clear the expected error state
        Err.Clear

    'Restore normal error handling for the remainder of the case
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_SetRunLabel_AfterFirstCheckpoint" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Checkpoint_DefaultName_WhenBlank()

'
'-------------------------------------------------------------------------------
'                    TEST CHECKPOINT DEFAULT NAME WHEN BLANK
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates automatic checkpoint naming when the supplied label is blank
'
' WHY THIS EXISTS
'   Structured reports should remain readable even when the caller omits a
'   checkpoint name
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE SESSION
'     - CAPTURE BLANK-NAME CHECKPOINT
'     - ASSERT GENERATED NAME
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Checkpoint_DefaultName_WhenBlank"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Arr                 As Variant                'Structured report export

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Checkpoint default name when blank"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' PREPARE SESSION
'-------------------------------------------------------------------------------
    'Start a fresh timing session
        PerfManager.StartTimer 5, False
    'Perform a short pause
        PerfManager.Pause 0.02, 1

'-------------------------------------------------------------------------------
' CAPTURE BLANK-NAME CHECKPOINT
'-------------------------------------------------------------------------------
    'Capture a checkpoint with a blank label
        PerfManager.Checkpoint vbNullString

'-------------------------------------------------------------------------------
' ASSERT GENERATED NAME
'-------------------------------------------------------------------------------
    'Export the structured checkpoint report
        Arr = PerfManager.ReportAsArray

    'Assert one captured checkpoint
        Test_Assert_EqualLong 1, PerfManager.CheckpointCount, _
            "CheckpointCount after blank-name checkpoint"

    'Assert that the generated checkpoint name is used
        Test_Assert_EqualString "Checkpoint 1", CStr(Arr(2, 3)), _
            "ReportAsArray uses the default generated checkpoint name"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Checkpoint_DefaultName_WhenBlank" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_CheckpointCount_And_ReportArray()

'
'-------------------------------------------------------------------------------
'                    TEST CHECKPOINTCOUNT AND REPORTASARRAY
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates checkpoint count and structured array export
'
' WHY THIS EXISTS
'   ReportAsArray is the main machine-readable reporting surface for structured
'   checkpoints and should remain stable in shape and content
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE SESSION
'     - CAPTURE CHECKPOINTS
'     - EXPORT STRUCTURED REPORT
'     - ASSERT CHECKPOINT COUNT AND ARRAY SHAPE
'     - ASSERT HEADER ROW
'     - ASSERT DATA ROWS
'     - ASSERT TIMING VALUES
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_EqualString,
'     Test_Assert_NonNegativeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_CheckpointCount_And_ReportArray"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Arr                 As Variant                'Structured report export

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "CheckpointCount and ReportAsArray"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' PREPARE SESSION
'-------------------------------------------------------------------------------
    'Start a fresh timing session
        PerfManager.StartTimer 5, False
    'Assign a run label
        PerfManager.SetRunLabel "Run A"

'-------------------------------------------------------------------------------
' CAPTURE CHECKPOINTS
'-------------------------------------------------------------------------------
    'Perform a short pause before the first checkpoint
        PerfManager.Pause 0.02, 1
    'Capture the first checkpoint
        PerfManager.Checkpoint "Phase 1", "First phase"

    'Perform a short pause before the second checkpoint
        PerfManager.Pause 0.02, 1
    'Capture the second checkpoint
        PerfManager.Checkpoint "Phase 2"

'-------------------------------------------------------------------------------
' EXPORT STRUCTURED REPORT
'-------------------------------------------------------------------------------
    'Export the structured checkpoint report
        Arr = PerfManager.ReportAsArray

'-------------------------------------------------------------------------------
' ASSERT CHECKPOINT COUNT AND ARRAY SHAPE
'-------------------------------------------------------------------------------
    'Assert the number of captured checkpoints
        Test_Assert_EqualLong 2, PerfManager.CheckpointCount, _
            "CheckpointCount after two checkpoints"

    'Assert export row count including the header row
        Test_Assert_EqualLong 3, UBound(Arr, 1), _
            "ReportAsArray row count including header"

    'Assert export column count
        Test_Assert_EqualLong 8, UBound(Arr, 2), _
            "ReportAsArray column count"

'-------------------------------------------------------------------------------
' ASSERT HEADER ROW
'-------------------------------------------------------------------------------
    'Assert header column 1
        Test_Assert_EqualString "RunLabel", CStr(Arr(1, 1)), "ReportAsArray header column 1"
    'Assert header column 2
        Test_Assert_EqualString "Seq", CStr(Arr(1, 2)), "ReportAsArray header column 2"
    'Assert header column 3
        Test_Assert_EqualString "Checkpoint", CStr(Arr(1, 3)), "ReportAsArray header column 3"
    'Assert header column 4
        Test_Assert_EqualString "Note", CStr(Arr(1, 4)), "ReportAsArray header column 4"
    'Assert header column 5
        Test_Assert_EqualString "MethodID", CStr(Arr(1, 5)), "ReportAsArray header column 5"
    'Assert header column 6
        Test_Assert_EqualString "MethodName", CStr(Arr(1, 6)), "ReportAsArray header column 6"
    'Assert header column 7
        Test_Assert_EqualString "DeltaSeconds", CStr(Arr(1, 7)), "ReportAsArray header column 7"
    'Assert header column 8
        Test_Assert_EqualString "CumulativeSeconds", CStr(Arr(1, 8)), "ReportAsArray header column 8"

'-------------------------------------------------------------------------------
' ASSERT DATA ROWS
'-------------------------------------------------------------------------------
    'Assert run label export
        Test_Assert_EqualString "Run A", CStr(Arr(2, 1)), "ReportAsArray row 2 run label"
        Test_Assert_EqualString "Run A", CStr(Arr(3, 1)), "ReportAsArray row 3 run label"

    'Assert sequence export
        Test_Assert_EqualLong 1, Arr(2, 2), "ReportAsArray row 2 sequence"
        Test_Assert_EqualLong 2, Arr(3, 2), "ReportAsArray row 3 sequence"

    'Assert checkpoint-name export
        Test_Assert_EqualString "Phase 1", CStr(Arr(2, 3)), "ReportAsArray row 2 checkpoint name"
        Test_Assert_EqualString "Phase 2", CStr(Arr(3, 3)), "ReportAsArray row 3 checkpoint name"

    'Assert note export
        Test_Assert_EqualString "First phase", CStr(Arr(2, 4)), "ReportAsArray row 2 note"
        Test_Assert_EqualString vbNullString, CStr(Arr(3, 4)), "ReportAsArray row 3 note"

    'Assert method metadata export
        Test_Assert_EqualLong 5, Arr(2, 5), "ReportAsArray row 2 method ID"
        Test_Assert_EqualLong 5, Arr(3, 5), "ReportAsArray row 3 method ID"
        Test_Assert_EqualString "QPC", CStr(Arr(2, 6)), "ReportAsArray row 2 method name"
        Test_Assert_EqualString "QPC", CStr(Arr(3, 6)), "ReportAsArray row 3 method name"

'-------------------------------------------------------------------------------
' ASSERT TIMING VALUES
'-------------------------------------------------------------------------------
    'Assert nonnegative delta/cumulative values
        Test_Assert_NonNegativeDouble CDbl(Arr(2, 7)), "ReportAsArray row 2 delta is nonnegative"
        Test_Assert_NonNegativeDouble CDbl(Arr(3, 7)), "ReportAsArray row 3 delta is nonnegative"
        Test_Assert_NonNegativeDouble CDbl(Arr(2, 8)), "ReportAsArray row 2 cumulative is nonnegative"
        Test_Assert_NonNegativeDouble CDbl(Arr(3, 8)), "ReportAsArray row 3 cumulative is nonnegative"

    'Assert monotonic cumulative timing
        Test_Assert_True (CDbl(Arr(3, 8)) >= CDbl(Arr(2, 8))), _
            "ReportAsArray cumulative timing is nondecreasing"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_CheckpointCount_And_ReportArray" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_ReportAsText_Empty()

'
'-------------------------------------------------------------------------------
'                            TEST REPORTASTEXT EMPTY
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates ReportAsText behavior when no checkpoints exist
'
' WHY THIS EXISTS
'   The class should return a deterministic readable message even when no
'   checkpoint has been captured
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - READ EMPTY REPORT
'     - ASSERT EMPTY REPORT
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_ReportAsText_Empty"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim TextOut             As String                 'Structured text report

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "ReportAsText when no checkpoints exist"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' READ EMPTY REPORT
'-------------------------------------------------------------------------------
    'Read the text report before any checkpoint is captured
        TextOut = PerfManager.ReportAsText

'-------------------------------------------------------------------------------
' ASSERT EMPTY REPORT
'-------------------------------------------------------------------------------
    'Assert that the empty-report message is returned
        Test_Assert_EqualString "No checkpoints captured.", TextOut, _
            "ReportAsText returns the empty-report message before checkpoint capture"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_ReportAsText_Empty" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_ReportAsText_WithCheckpoints()

'
'-------------------------------------------------------------------------------
'                      TEST REPORTASTEXT WITH CHECKPOINTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates ReportAsText behavior after checkpoint capture
'
' WHY THIS EXISTS
'   ReportAsText is the main human-readable reporting surface for structured
'   checkpoint output and should remain readable and semantically complete
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE SESSION
'     - CAPTURE CHECKPOINTS
'     - READ TEXT REPORT
'     - ASSERT TEXT REPORT CONTENT
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_ReportAsText_WithCheckpoints"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim TextOut             As String                 'Structured text report

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "ReportAsText with checkpoints"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' PREPARE SESSION
'-------------------------------------------------------------------------------
    'Start a fresh timing session
        PerfManager.StartTimer 5, False
    'Assign a run label
        PerfManager.SetRunLabel "Run A"

'-------------------------------------------------------------------------------
' CAPTURE CHECKPOINTS
'-------------------------------------------------------------------------------
    'Perform a short pause before the first checkpoint
        PerfManager.Pause 0.02, 1
    'Capture the first checkpoint
        PerfManager.Checkpoint "Phase 1", "First phase"

    'Perform a short pause before the second checkpoint
        PerfManager.Pause 0.02, 1
    'Capture the second checkpoint
        PerfManager.Checkpoint "Phase 2"

'-------------------------------------------------------------------------------
' READ TEXT REPORT
'-------------------------------------------------------------------------------
    'Read the human-readable checkpoint report
        TextOut = PerfManager.ReportAsText

'-------------------------------------------------------------------------------
' ASSERT TEXT REPORT CONTENT
'-------------------------------------------------------------------------------
    'Assert that the report title is present
        Test_Assert_ContainsString TextOut, "CHECKPOINT REPORT", _
            "ReportAsText contains the report title"
    'Assert that the run label is present
        Test_Assert_ContainsString TextOut, "RunLabel=Run A", _
            "ReportAsText contains the run label"
    'Assert that the checkpoint legend line is present
    'The legend is padded to the widest value in each column, so assert on the
    'column names rather than on a fixed concatenation that alignment would break
        Test_Assert_ContainsString TextOut, "Seq", _
            "ReportAsText contains the Seq column"
        Test_Assert_ContainsString TextOut, "DeltaSeconds", _
            "ReportAsText contains the DeltaSeconds column"
        Test_Assert_ContainsString TextOut, "CumulativeSeconds", _
            "ReportAsText contains the CumulativeSeconds column"
        Test_Assert_ContainsString TextOut, "---+---", _
            "ReportAsText contains the header rule"
    'Assert that the first checkpoint name is present
        Test_Assert_ContainsString TextOut, "Phase 1", _
            "ReportAsText contains the first checkpoint name"
    'Assert that the second checkpoint name is present
        Test_Assert_ContainsString TextOut, "Phase 2", _
            "ReportAsText contains the second checkpoint name"
    'Assert that the note text is present
        Test_Assert_ContainsString TextOut, "First phase", _
            "ReportAsText contains the first checkpoint note"
    'Assert that the method name is present
        Test_Assert_ContainsString TextOut, "QPC", _
            "ReportAsText contains the method name"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_ReportAsText_WithCheckpoints" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_ClearCheckpoints()

'
'-------------------------------------------------------------------------------
'                             TEST CLEARCHECKPOINTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates ClearCheckpoints behavior
'
' WHY THIS EXISTS
'   Callers should be able to clear structured checkpoint/report state without
'   recreating the class instance
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE SESSION
'     - CLEAR CHECKPOINT STATE
'     - ASSERT CLEARED STATE
'     - ASSERT CLEARED EXPORT SURFACES
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_ClearCheckpoints"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Arr                 As Variant                'Structured report export
    Dim TextOut             As String                 'Structured text report

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "ClearCheckpoints resets checkpoint state"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' PREPARE SESSION
'-------------------------------------------------------------------------------
    'Start a fresh timing session
        PerfManager.StartTimer 5, False
    'Assign a run label
        PerfManager.SetRunLabel "Run A"
    'Perform a short pause
        PerfManager.Pause 0.02, 1
    'Capture the first checkpoint
        PerfManager.Checkpoint "Phase 1"

'-------------------------------------------------------------------------------
' CLEAR CHECKPOINT STATE
'-------------------------------------------------------------------------------
    'Clear the structured checkpoint/report state
        PerfManager.ClearCheckpoints

'-------------------------------------------------------------------------------
' ASSERT CLEARED STATE
'-------------------------------------------------------------------------------
    'Assert that the checkpoint counter is reset
        Test_Assert_EqualLong 0, PerfManager.CheckpointCount, _
            "CheckpointCount is reset by ClearCheckpoints"
    'Assert that the run label is reset
        Test_Assert_EqualString vbNullString, PerfManager.RunLabel, _
            "RunLabel is reset by ClearCheckpoints"

'-------------------------------------------------------------------------------
' ASSERT CLEARED EXPORT SURFACES
'-------------------------------------------------------------------------------
    'Read the structured export array after clearing
        Arr = PerfManager.ReportAsArray
    'Read the text report after clearing
        TextOut = PerfManager.ReportAsText

    'Assert header-only array shape
        Test_Assert_EqualLong 1, UBound(Arr, 1), _
            "ReportAsArray returns header-only row count after ClearCheckpoints"
        Test_Assert_EqualLong 8, UBound(Arr, 2), _
            "ReportAsArray column count remains stable after ClearCheckpoints"

    'Assert the empty-report text path
        Test_Assert_EqualString "No checkpoints captured.", TextOut, _
            "ReportAsText returns the empty-report message after ClearCheckpoints"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_ClearCheckpoints" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_StartTimer_ClearsCheckpointState()

'
'-------------------------------------------------------------------------------
'                    TEST STARTTIMER CLEARS CHECKPOINT STATE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a new StartTimer session clears checkpoint/report state
'
' WHY THIS EXISTS
'   Checkpoints and run label belong to a timing session and should be reset
'   deterministically when a new session begins
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE FIRST SESSION
'     - ASSERT PRE-RESET STATE
'     - START NEW SESSION
'     - ASSERT RESET STATE
'     - ASSERT RESET EXPORT SURFACES
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_StartTimer_ClearsCheckpointState"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Arr                 As Variant                'Structured report export
    Dim TextOut             As String                 'Structured text report

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "StartTimer clears checkpoint state"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' PREPARE FIRST SESSION
'-------------------------------------------------------------------------------
    'Start the first timing session
        PerfManager.StartTimer 5, False
    'Assign a run label for the first session
        PerfManager.SetRunLabel "Run A"
    'Perform a short pause
        PerfManager.Pause 0.02, 1
    'Capture one checkpoint in the first session
        PerfManager.Checkpoint "Phase 1"

'-------------------------------------------------------------------------------
' ASSERT PRE-RESET STATE
'-------------------------------------------------------------------------------
    'Assert one checkpoint before starting the new session
        Test_Assert_EqualLong 1, PerfManager.CheckpointCount, _
            "CheckpointCount before starting a new session"
    'Assert the run label before starting the new session
        Test_Assert_EqualString "Run A", PerfManager.RunLabel, _
            "RunLabel before starting a new session"

'-------------------------------------------------------------------------------
' START NEW SESSION
'-------------------------------------------------------------------------------
    'Start a new timing session, which should reset checkpoint/report state
        PerfManager.StartTimer 5, False

'-------------------------------------------------------------------------------
' ASSERT RESET STATE
'-------------------------------------------------------------------------------
    'Assert that checkpoint count is reset for the new session
        Test_Assert_EqualLong 0, PerfManager.CheckpointCount, _
            "CheckpointCount is reset by StartTimer"
    'Assert that the run label is reset for the new session
        Test_Assert_EqualString vbNullString, PerfManager.RunLabel, _
            "RunLabel is reset by StartTimer"

'-------------------------------------------------------------------------------
' ASSERT RESET EXPORT SURFACES
'-------------------------------------------------------------------------------
    'Read the structured export array after the new session starts
        Arr = PerfManager.ReportAsArray
    'Read the text report after the new session starts
        TextOut = PerfManager.ReportAsText

    'Assert header-only array shape after session reset
        Test_Assert_EqualLong 1, UBound(Arr, 1), _
            "ReportAsArray returns header-only row count after StartTimer resets checkpoint state"
        Test_Assert_EqualLong 8, UBound(Arr, 2), _
            "ReportAsArray column count remains stable after StartTimer resets checkpoint state"

    'Assert the empty-report text path after session reset
        Test_Assert_EqualString "No checkpoints captured.", TextOut, _
            "ReportAsText returns the empty-report message after StartTimer resets checkpoint state"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_StartTimer_ClearsCheckpointState" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_ReportAsArray_Empty_Direct()

'
'-------------------------------------------------------------------------------
'                        TEST REPORTASARRAY EMPTY DIRECT
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates ReportAsArray behavior when no checkpoints exist
'
' WHY THIS EXISTS
'   The class should return a deterministic header-only array even when no
'   checkpoint has been captured
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - READ EMPTY EXPORT
'     - ASSERT ARRAY SHAPE
'     - ASSERT HEADER ROW
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_ReportAsArray_Empty_Direct"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Arr                 As Variant                'Structured report export

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "ReportAsArray direct empty export"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' READ EMPTY EXPORT
'-------------------------------------------------------------------------------
    'Read the structured report before any checkpoint is captured
        Arr = PerfManager.ReportAsArray

'-------------------------------------------------------------------------------
' ASSERT ARRAY SHAPE
'-------------------------------------------------------------------------------
    'Assert header-only row count
        Test_Assert_EqualLong 1, UBound(Arr, 1), _
            "ReportAsArray returns a single header row when no checkpoints exist"
    'Assert stable column count
        Test_Assert_EqualLong 8, UBound(Arr, 2), _
            "ReportAsArray returns 8 columns when no checkpoints exist"

'-------------------------------------------------------------------------------
' ASSERT HEADER ROW
'-------------------------------------------------------------------------------
    'Assert header column 1
        Test_Assert_EqualString "RunLabel", CStr(Arr(1, 1)), _
            "ReportAsArray empty export header column 1"
    'Assert header column 2
        Test_Assert_EqualString "Seq", CStr(Arr(1, 2)), _
            "ReportAsArray empty export header column 2"
    'Assert header column 3
        Test_Assert_EqualString "Checkpoint", CStr(Arr(1, 3)), _
            "ReportAsArray empty export header column 3"
    'Assert header column 4
        Test_Assert_EqualString "Note", CStr(Arr(1, 4)), _
            "ReportAsArray empty export header column 4"
    'Assert header column 5
        Test_Assert_EqualString "MethodID", CStr(Arr(1, 5)), _
            "ReportAsArray empty export header column 5"
    'Assert header column 6
        Test_Assert_EqualString "MethodName", CStr(Arr(1, 6)), _
            "ReportAsArray empty export header column 6"
    'Assert header column 7
        Test_Assert_EqualString "DeltaSeconds", CStr(Arr(1, 7)), _
            "ReportAsArray empty export header column 7"
    'Assert header column 8
        Test_Assert_EqualString "CumulativeSeconds", CStr(Arr(1, 8)), _
            "ReportAsArray empty export header column 8"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_ReportAsArray_Empty_Direct" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Report_WriteToRange()

'
'-------------------------------------------------------------------------------
'                          TEST REPORT WRITE TO RANGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates worksheet report output through cPM_Report_WriteToRange
'
' WHY THIS EXISTS
'   Worksheet rendering lives in the optional M_cPM_REPORTING module (#40).
'   The unqualified call, its error numbers, the written values, the timing
'   formats and the ClearOutputArea switch must stay what earlier releases
'   delivered
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT MISSING ARGUMENTS
'     - CAPTURE CHECKPOINTS
'     - WRITE REPORT
'     - ASSERT VALUES
'     - ASSERT FORMATS
'     - ASSERT CLEAR SWITCH
'   At CleanExit it deletes the scratch worksheet with alerts off, restores
'   DisplayAlerts and the previously active sheet, resets and releases
'   PerfManager on a best-effort basis (On Error Resume Next), then calls
'   Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_REPORTING (cPM_Report_WriteToRange)
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_EqualString, Test_Assert_EqualBoolean,
'     Test_Assert_ApproxDouble, Test_Assert_True
'
' NOTES
'   The scratch worksheet is added to the workbook that hosts the suite and
'   deleted before the case ends
'
' Author: Daniele Penza
' Updated: 2026-12-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Report_WriteToRange"
    Const TIMING_FORMAT     As String = "0.000000000"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim WS                  As Worksheet              'Scratch output worksheet
    Dim Arr                 As Variant                'Structured report export
    Dim AlertsBefore        As Boolean                'DisplayAlerts to restore
    Dim SheetBefore         As Object                 'Sheet active before the case

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "cPM_Report_WriteToRange worksheet output"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Remember the alert setting the scratch-sheet deletion changes
        AlertsBefore = Application.DisplayAlerts
    'Remember the sheet that adding the scratch worksheet deactivates
        Set SheetBefore = ActiveSheet
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Add the scratch output worksheet
        Set WS = ThisWorkbook.Worksheets.Add( _
            After:=ThisWorkbook.Worksheets(ThisWorkbook.Worksheets.Count))

'-------------------------------------------------------------------------------
' ASSERT MISSING ARGUMENTS
'-------------------------------------------------------------------------------
    'Switch to local expected-error handling
        On Error Resume Next
    'Attempt output without a class instance
        cPM_Report_WriteToRange Nothing, WS.Range("B2")
    'Assert the unchanged error number and the owning module as source
        Test_Assert_EqualLong ERR_TW_REPORT_NO_INSTANCE, Err.Number, _
            "cPM_Report_WriteToRange raises ERR_TW_REPORT_NO_INSTANCE"
        Test_Assert_EqualString "M_cPM_REPORTING.cPM_Report_WriteToRange", _
            Err.Source, "cPM_Report_WriteToRange names M_cPM_REPORTING as source"
        Err.Clear
    'Attempt output without a target cell
        cPM_Report_WriteToRange PerfManager, Nothing
    'Assert the unchanged error number
        Test_Assert_EqualLong ERR_TW_REPORT_NO_TARGET, Err.Number, _
            "cPM_Report_WriteToRange raises ERR_TW_REPORT_NO_TARGET"
        Err.Clear
    'Restore case-level unexpected-error handling
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' CAPTURE CHECKPOINTS
'-------------------------------------------------------------------------------
    'Capture two labelled checkpoints
        PerfManager.StartTimer cPM_MethodQPC, , "WriteToRange"
        PerfManager.Checkpoint "First", "Note one"
        PerfManager.Checkpoint "Second"
    'Read the structured report the worksheet must mirror
        Arr = PerfManager.ReportAsArray

'-------------------------------------------------------------------------------
' WRITE REPORT
'-------------------------------------------------------------------------------
    'Write the report with the unqualified call earlier releases documented
        cPM_Report_WriteToRange PerfManager, WS.Range("B2")

'-------------------------------------------------------------------------------
' ASSERT VALUES
'-------------------------------------------------------------------------------
    'Assert the header row corners
        Test_Assert_EqualString "RunLabel", CStr(WS.Range("B2").Value), _
            "Worksheet header starts at the target cell"
        Test_Assert_EqualString "CumulativeSeconds", CStr(WS.Range("I2").Value), _
            "Worksheet header ends in the eighth column"
    'Assert the data rows
        Test_Assert_EqualString "WriteToRange", CStr(WS.Range("B3").Value), _
            "Worksheet row 1 carries the run label"
        Test_Assert_EqualString "First", CStr(WS.Range("D3").Value), _
            "Worksheet row 1 carries the first checkpoint name"
        Test_Assert_EqualString "Note one", CStr(WS.Range("E3").Value), _
            "Worksheet row 1 carries the checkpoint note"
        Test_Assert_EqualString "Second", CStr(WS.Range("D4").Value), _
            "Worksheet row 2 carries the second checkpoint name"
        Test_Assert_ApproxDouble CDbl(Arr(3, 8)), CDbl(WS.Range("I4").Value), _
            1E-12, "Worksheet cumulative seconds equal ReportAsArray"
    'Assert that nothing is written past the report block
        Test_Assert_True IsEmpty(WS.Range("B5").Value) And _
            IsEmpty(WS.Range("J2").Value), _
            "Worksheet output stays inside the report block"

'-------------------------------------------------------------------------------
' ASSERT FORMATS
'-------------------------------------------------------------------------------
    'Assert the bold header row
        Test_Assert_EqualBoolean True, CBool(WS.Range("B2").Font.Bold), _
            "Worksheet header row is bold"
    'Assert the timing formats on the delta and cumulative columns only
        Test_Assert_EqualString TIMING_FORMAT, CStr(WS.Range("H3").NumberFormat), _
            "Delta column uses the nine-decimal timing format"
        Test_Assert_EqualString TIMING_FORMAT, CStr(WS.Range("I4").NumberFormat), _
            "Cumulative column uses the nine-decimal timing format"
        Test_Assert_True CStr(WS.Range("G3").NumberFormat) <> TIMING_FORMAT, _
            "MethodName column keeps its own format"

'-------------------------------------------------------------------------------
' ASSERT CLEAR SWITCH
'-------------------------------------------------------------------------------
    'Place a sentinel that touches the report block
        WS.Range("B5").Value = "Sentinel"
    'Rewrite without clearing: the sentinel must survive
        cPM_Report_WriteToRange PerfManager, WS.Range("B2")
        Test_Assert_EqualString "Sentinel", CStr(WS.Range("B5").Value), _
            "ClearOutputArea FALSE leaves cells outside the report block"
    'Rewrite with clearing: the current region goes first
        cPM_Report_WriteToRange PerfManager, WS.Range("B2"), True
        Test_Assert_True IsEmpty(WS.Range("B5").Value), _
            "ClearOutputArea TRUE clears the current region first"
        Test_Assert_EqualString "RunLabel", CStr(WS.Range("B2").Value), _
            "ClearOutputArea TRUE still writes the report"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Delete the scratch worksheet and restore alerts on a best-effort basis
        On Error Resume Next
        If Not WS Is Nothing Then
            Application.DisplayAlerts = False
            WS.Delete
            Application.DisplayAlerts = AlertsBefore
            Set WS = Nothing
        End If
    'Reactivate the sheet that was active before the case
        If Not SheetBefore Is Nothing Then
            SheetBefore.Activate
            Set SheetBefore = Nothing
        End If
    'Release any environment changes held by the instance
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Report_WriteToRange" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Checkpoint_DeltaAndCumulativeSemantics()

'
'-------------------------------------------------------------------------------
'                TEST CHECKPOINT DELTA AND CUMULATIVE SEMANTICS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates semantic relationships between checkpoint delta and cumulative
'   timing values
'
' WHY THIS EXISTS
'   Structured checkpoint reporting is only useful if exported timing values
'   remain internally coherent
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE SESSION
'     - CAPTURE CHECKPOINTS
'     - EXPORT STRUCTURED REPORT
'     - RESOLVE TIMING VALUES
'     - ASSERT BASIC NONNEGATIVITY
'     - ASSERT FIRST-CHECKPOINT SEMANTICS
'     - ASSERT MONOTONIC / DIFFERENCE SEMANTICS
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_NonNegativeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Checkpoint_DeltaAndCumulativeSemantics"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Arr                 As Variant                'Structured report export
    Dim Delta1              As Double                 'First checkpoint delta
    Dim Delta2              As Double                 'Second checkpoint delta
    Dim Cum1                As Double                 'First checkpoint cumulative
    Dim Cum2                As Double                 'Second checkpoint cumulative

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Checkpoint delta/cumulative semantics"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' PREPARE SESSION
'-------------------------------------------------------------------------------
    'Start a fresh timing session
        PerfManager.StartTimer 5, False

'-------------------------------------------------------------------------------
' CAPTURE CHECKPOINTS
'-------------------------------------------------------------------------------
    'Perform a short pause before the first checkpoint
        PerfManager.Pause 0.02, 1
    'Capture the first checkpoint
        PerfManager.Checkpoint "Phase 1"

    'Perform a short pause before the second checkpoint
        PerfManager.Pause 0.02, 1
    'Capture the second checkpoint
        PerfManager.Checkpoint "Phase 2"

'-------------------------------------------------------------------------------
' EXPORT STRUCTURED REPORT
'-------------------------------------------------------------------------------
    'Export the structured checkpoint report
        Arr = PerfManager.ReportAsArray

'-------------------------------------------------------------------------------
' RESOLVE TIMING VALUES
'-------------------------------------------------------------------------------
    'Resolve the first checkpoint delta
        Delta1 = CDbl(Arr(2, 7))
    'Resolve the second checkpoint delta
        Delta2 = CDbl(Arr(3, 7))
    'Resolve the first checkpoint cumulative time
        Cum1 = CDbl(Arr(2, 8))
    'Resolve the second checkpoint cumulative time
        Cum2 = CDbl(Arr(3, 8))

'-------------------------------------------------------------------------------
' ASSERT BASIC NONNEGATIVITY
'-------------------------------------------------------------------------------
    'Assert nonnegative first checkpoint delta
        Test_Assert_NonNegativeDouble Delta1, _
            "First checkpoint delta is nonnegative"
    'Assert nonnegative second checkpoint delta
        Test_Assert_NonNegativeDouble Delta2, _
            "Second checkpoint delta is nonnegative"
    'Assert nonnegative first checkpoint cumulative time
        Test_Assert_NonNegativeDouble Cum1, _
            "First checkpoint cumulative time is nonnegative"
    'Assert nonnegative second checkpoint cumulative time
        Test_Assert_NonNegativeDouble Cum2, _
            "Second checkpoint cumulative time is nonnegative"

'-------------------------------------------------------------------------------
' ASSERT FIRST-CHECKPOINT SEMANTICS
'-------------------------------------------------------------------------------
    'Assert that the first checkpoint cumulative time matches its delta
        Test_Assert_ApproxDouble Delta1, Cum1, 0.000000001, _
            "First checkpoint cumulative time matches first checkpoint delta"

'-------------------------------------------------------------------------------
' ASSERT MONOTONIC / DIFFERENCE SEMANTICS
'-------------------------------------------------------------------------------
    'Assert that cumulative timing is nondecreasing
        Test_Assert_True (Cum2 >= Cum1), _
            "Checkpoint cumulative timing is nondecreasing"

    'Assert that each cumulative value is at least as large as its delta
        Test_Assert_True (Cum1 >= Delta1), _
            "First checkpoint cumulative time is at least as large as first checkpoint delta"
        Test_Assert_True (Cum2 >= Delta2), _
            "Second checkpoint cumulative time is at least as large as second checkpoint delta"

    'Assert that the second delta equals the incremental cumulative difference
        Test_Assert_ApproxDouble Delta2, (Cum2 - Cum1), 0.000000001, _
            "Second checkpoint delta matches the incremental cumulative difference"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Checkpoint_DeltaAndCumulativeSemantics" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_ClearCheckpoints_ThenReuseSession()

'
'-------------------------------------------------------------------------------
'                   TEST CLEARCHECKPOINTS THEN REUSE SESSION
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that the same session can continue normally after ClearCheckpoints
'
' WHY THIS EXISTS
'   Callers may want to clear structured checkpoint/report state and then
'   continue using the same class instance without starting over
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE SESSION
'     - CLEAR CHECKPOINT STATE
'     - REUSE SESSION
'     - ASSERT REUSED SESSION OUTPUT
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_ClearCheckpoints_ThenReuseSession"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Arr                 As Variant                'Structured report export

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "ClearCheckpoints then reuse session"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' PREPARE SESSION
'-------------------------------------------------------------------------------
    'Start a fresh timing session
        PerfManager.StartTimer 5, False
    'Perform a short pause
        PerfManager.Pause 0.02, 1
    'Capture the first checkpoint
        PerfManager.Checkpoint "Phase 1"

'-------------------------------------------------------------------------------
' CLEAR CHECKPOINT STATE
'-------------------------------------------------------------------------------
    'Clear the structured checkpoint/report state
        PerfManager.ClearCheckpoints

'-------------------------------------------------------------------------------
' REUSE SESSION
'-------------------------------------------------------------------------------
    'Perform another short pause
        PerfManager.Pause 0.02, 1
    'Capture a new checkpoint after clearing
        PerfManager.Checkpoint "Phase 2"

'-------------------------------------------------------------------------------
' ASSERT REUSED SESSION OUTPUT
'-------------------------------------------------------------------------------
    'Export the structured checkpoint report
        Arr = PerfManager.ReportAsArray

    'Assert one captured checkpoint after reuse
        Test_Assert_EqualLong 1, PerfManager.CheckpointCount, _
            "CheckpointCount after ClearCheckpoints and reuse"
    'Assert that the surviving exported checkpoint is the new one
        Test_Assert_EqualString "Phase 2", CStr(Arr(2, 3)), _
            "ReportAsArray contains only the new checkpoint after reuse"
    'Assert that the exported sequence restarts at 1 after clearing
        Test_Assert_EqualLong 1, Arr(2, 2), _
            "Checkpoint sequence restarts at 1 after ClearCheckpoints"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_ClearCheckpoints_ThenReuseSession" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_SetRunLabel_AfterClearCheckpoints()

'
'-------------------------------------------------------------------------------
'                    TEST SETRUNLABEL AFTER CLEARCHECKPOINTS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that SetRunLabel is usable again after ClearCheckpoints
'
' WHY THIS EXISTS
'   ClearCheckpoints resets structured reporting state, so the run label should
'   again be assignable before the next checkpoint is captured
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - PREPARE INITIAL SESSION STATE
'     - CLEAR CHECKPOINT STATE
'     - ASSIGN NEW RUN LABEL
'     - CAPTURE NEW CHECKPOINT
'     - ASSERT NEW RUN-LABEL EXPORT
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_SetRunLabel_AfterClearCheckpoints"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Arr                 As Variant                'Structured report export

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "SetRunLabel after ClearCheckpoints"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' PREPARE INITIAL SESSION STATE
'-------------------------------------------------------------------------------
    'Start a fresh timing session
        PerfManager.StartTimer 5, False
    'Assign the initial run label
        PerfManager.SetRunLabel "Run A"
    'Perform a short pause
        PerfManager.Pause 0.02, 1
    'Capture one checkpoint under the initial run label
        PerfManager.Checkpoint "Phase 1"

'-------------------------------------------------------------------------------
' CLEAR CHECKPOINT STATE
'-------------------------------------------------------------------------------
    'Clear the structured checkpoint/report state
        PerfManager.ClearCheckpoints

'-------------------------------------------------------------------------------
' ASSIGN NEW RUN LABEL
'-------------------------------------------------------------------------------
    'Assign a new run label after clearing checkpoint state
        PerfManager.SetRunLabel "Run B"

'-------------------------------------------------------------------------------
' CAPTURE NEW CHECKPOINT
'-------------------------------------------------------------------------------
    'Perform a short pause
        PerfManager.Pause 0.02, 1
    'Capture one checkpoint under the new run label
        PerfManager.Checkpoint "Phase 2"

'-------------------------------------------------------------------------------
' ASSERT NEW RUN-LABEL EXPORT
'-------------------------------------------------------------------------------
    'Export the structured checkpoint report
        Arr = PerfManager.ReportAsArray

    'Assert that the current run label is updated
        Test_Assert_EqualString "Run B", PerfManager.RunLabel, _
            "RunLabel can be reassigned after ClearCheckpoints"
    'Assert one captured checkpoint after reassignment
        Test_Assert_EqualLong 1, PerfManager.CheckpointCount, _
            "CheckpointCount after SetRunLabel following ClearCheckpoints"
    'Assert that the exported run label matches the reassigned value
        Test_Assert_EqualString "Run B", CStr(Arr(2, 1)), _
            "ReportAsArray exports the reassigned run label after ClearCheckpoints"
    'Assert that the exported checkpoint belongs to the second phase
        Test_Assert_EqualString "Phase 2", CStr(Arr(2, 3)), _
            "ReportAsArray exports the new checkpoint after reassigned run label"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_SetRunLabel_AfterClearCheckpoints" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_TW_Turn_ON_WhenInactive()

'
'-------------------------------------------------------------------------------
'                         TEST TW TURN ON WHEN INACTIVE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates idempotent TW_Turn_ON behavior when no TW session is active
'
' WHY THIS EXISTS
'   The TW lifecycle surface should remain safe when callers attempt to end TW
'   participation that does not currently exist
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - APPLY NO-OP TW TURN ON
'     - ASSERT IDLE STATE
'     - ASSERT APPLICATION STATE UNCHANGED
'   At CleanExit it resets and releases PerfManager and ends every shared TW
'   session on a best-effort basis (On Error Resume Next), then calls
'   Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_EndAllSessions
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, CaptureAppState
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_TW_Turn_ON_WhenInactive"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Baseline            As T_AppState             'Captured Application baseline

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "TW_Turn_ON when inactive"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Force the shared TW manager to a clean baseline
        PM_TW_EndAllSessions
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Capture the current Application baseline
        CaptureAppState Baseline

'-------------------------------------------------------------------------------
' APPLY NO-OP TW TURN ON
'-------------------------------------------------------------------------------
    'Attempt to end TW participation when no TW session is active
        PerfManager.TW_Turn_ON

'-------------------------------------------------------------------------------
' ASSERT IDLE STATE
'-------------------------------------------------------------------------------
    'Assert that the instance remains inactive
        Test_Assert_EqualBoolean False, PerfManager.TW_IsActive, _
            "TW_IsActive remains False when TW_Turn_ON is called while inactive"
    'Assert that the shared TW manager remains idle
        Test_Assert_EqualLong 0, PerfManager.TW_ActiveSessionCount, _
            "TW_ActiveSessionCount remains 0 when TW_Turn_ON is called while inactive"

'-------------------------------------------------------------------------------
' ASSERT APPLICATION STATE UNCHANGED
'-------------------------------------------------------------------------------
    'Assert that Application state remains unchanged
        Test_Assert_EqualBoolean Baseline.ScreenUpdating, Application.ScreenUpdating, _
            "ScreenUpdating remains unchanged when TW_Turn_ON is called while inactive"
        Test_Assert_EqualBoolean Baseline.EnableEvents, Application.EnableEvents, _
            "EnableEvents remains unchanged when TW_Turn_ON is called while inactive"
        Test_Assert_EqualBoolean Baseline.DisplayAlerts, Application.DisplayAlerts, _
            "DisplayAlerts remains unchanged when TW_Turn_ON is called while inactive"
        Test_Assert_EqualLong Baseline.Calculation, Application.Calculation, _
            "Calculation remains unchanged when TW_Turn_ON is called while inactive"
        Test_Assert_EqualLong Baseline.Cursor, Application.Cursor, _
            "Cursor remains unchanged when TW_Turn_ON is called while inactive"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If

    'Force the shared TW manager to a clean baseline
        PM_TW_EndAllSessions
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_TW_Turn_ON_WhenInactive" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Pause_Boundary_NoOpBehavior()

'
'-------------------------------------------------------------------------------
'                      TEST PAUSE BOUNDARY NO-OP BEHAVIOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates no-op boundary behavior for Pause
'
' WHY THIS EXISTS
'   The class documents that non-positive pause durations and excessively large
'   pause durations are treated as no-op exits
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT PAUSE(0)
'     - ASSERT PAUSE(-1)
'     - ASSERT PAUSE(> 3600)
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_InRangeDouble
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Pause_Boundary_NoOpBehavior"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim ElapsedZero         As Double                 'Measured elapsed time for Pause 0
    Dim ElapsedNegative     As Double                 'Measured elapsed time for negative pause
    Dim ElapsedTooLarge     As Double                 'Measured elapsed time for oversized pause

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Pause no-op boundary behavior"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT PAUSE(0)
'-------------------------------------------------------------------------------
    'Start QPC timing for the zero-duration pause
        PerfManager.StartTimer 5, False
    'Invoke Pause with zero seconds
        PerfManager.Pause 0, 1
    'Measure elapsed time
        ElapsedZero = PerfManager.ElapsedSeconds(5)

    'Assert near-no-op elapsed range for Pause(0)
        Test_Assert_InRangeDouble 0#, 0.25, ElapsedZero, _
            "Pause(0) behaves as a no-op"

'-------------------------------------------------------------------------------
' ASSERT PAUSE(-1)
'-------------------------------------------------------------------------------
    'Start QPC timing for the negative-duration pause
        PerfManager.StartTimer 5, False
    'Invoke Pause with a negative duration
        PerfManager.Pause -1, 1
    'Measure elapsed time
        ElapsedNegative = PerfManager.ElapsedSeconds(5)

    'Assert near-no-op elapsed range for negative Pause
        Test_Assert_InRangeDouble 0#, 0.25, ElapsedNegative, _
            "Pause(-1) behaves as a no-op"

'-------------------------------------------------------------------------------
' ASSERT PAUSE(> 3600)
'-------------------------------------------------------------------------------
    'Start QPC timing for the oversized-duration pause
        PerfManager.StartTimer 5, False
    'Invoke Pause with a duration beyond the allowed upper bound
        PerfManager.Pause 3601, 1
    'Measure elapsed time
        ElapsedTooLarge = PerfManager.ElapsedSeconds(5)

    'Assert near-no-op elapsed range for oversized Pause
        Test_Assert_InRangeDouble 0#, 0.25, ElapsedTooLarge, _
            "Pause(3601) behaves as a no-op"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Pause_Boundary_NoOpBehavior" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Public Sub cPM_Test_Workload()

'
'-------------------------------------------------------------------------------
'                               CPM TEST WORKLOAD
'-------------------------------------------------------------------------------
' PURPOSE
'   Trivial measurable workload used as the target of MeasureProcedure
'
' WHY THIS EXISTS
'   MeasureProcedure calls its target through Application.Run, which only
'   reaches Public procedures in standard modules. This routine provides a
'   deterministic, dependency-free target that always costs a small but nonzero
'   amount of time
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Adds the square roots of 1 to 20000 into a local accumulator; the total is
'   not returned
'
' ERROR POLICY
'   None
'
' DEPENDENCIES
'   None
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.cPM_Test_Workload"

    Dim StepIndex As Long     'Loop counter
    Dim Total     As Double   'Accumulator, prevents the loop being optimized away

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'Perform a small deterministic amount of arithmetic work
        For StepIndex = 1 To 20000
            Total = Total + Sqr(CDbl(StepIndex))
        Next StepIndex

End Sub

Private Sub Test_UInt32ToDouble_Boundaries()

'
'-------------------------------------------------------------------------------
'                        TEST UINT32TODOUBLE BOUNDARIES
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates signed-to-unsigned conversion at the 32-bit boundaries
'
' WHY THIS EXISTS
'   Methods 3 and 4 depend on this conversion. A sign error here would corrupt
'   every measurement taken once the underlying counter passes 2^31 milliseconds,
'   roughly 24.9 days after boot, which is exactly when nobody is testing
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT NONNEGATIVE RANGE
'     - ASSERT NEGATIVE RANGE REMAPS ABOVE 2^31
'     - ASSERT MONOTONICITY ACROSS THE BOUNDARY
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_UInt32ToDouble_Boundaries"

    Dim PerfManager As cPerformanceManager    'Class under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "UInt32ToDouble boundaries"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT NONNEGATIVE RANGE
'-------------------------------------------------------------------------------
    'Assert that zero maps to zero
        Test_Assert_ApproxDouble 0#, PerfManager.UInt32ToDouble(0&), 0.000000001, _
            "UInt32ToDouble maps 0 to 0"

    'Assert that the largest positive Long is unchanged
        Test_Assert_ApproxDouble 2147483647#, PerfManager.UInt32ToDouble(2147483647), 0.000000001, _
            "UInt32ToDouble leaves 2147483647 unchanged"

'-------------------------------------------------------------------------------
' ASSERT NEGATIVE RANGE REMAPS ABOVE 2^31
'-------------------------------------------------------------------------------
    'Assert that the sign-bit boundary maps to 2^31
        Test_Assert_ApproxDouble 2147483648#, PerfManager.UInt32ToDouble(&H80000000), 0.000000001, _
            "UInt32ToDouble maps the sign-bit boundary to 2147483648"

    'Assert that all-bits-set maps to 2^32-1
        Test_Assert_ApproxDouble 4294967295#, PerfManager.UInt32ToDouble(-1&), 0.000000001, _
            "UInt32ToDouble maps -1 to 4294967295"

'-------------------------------------------------------------------------------
' ASSERT MONOTONICITY ACROSS THE BOUNDARY
'-------------------------------------------------------------------------------
    'Assert that the mapping stays increasing across the sign-bit boundary
        Test_Assert_True (PerfManager.UInt32ToDouble(&H80000000) > PerfManager.UInt32ToDouble(2147483647)), _
            "UInt32ToDouble remains monotonic across the sign-bit boundary"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_UInt32ToDouble_Boundaries" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_RolloverSeconds_PerMethod()

'
'-------------------------------------------------------------------------------
'                        TEST ROLLOVERSECONDS PER METHOD
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the rollover period returned for each timing backend
'
' WHY THIS EXISTS
'   ElapsedSeconds adds this value whenever a raw difference comes out negative.
'   A wrong constant would silently add or omit roughly 49.7 days from a
'   measurement
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT NON-ROLLOVER BACKENDS
'     - ASSERT 32-BIT MILLISECOND BACKENDS
'     - ASSERT BITNESS-DEPENDENT BACKEND
'     - ASSERT OUT-OF-RANGE INPUT
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_RolloverSeconds_PerMethod"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Expected32Bit   As Double                 'Expected 32-bit rollover in seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "RolloverSeconds per method"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Resolve the expected 32-bit millisecond-counter rollover in seconds
        Expected32Bit = 4294967296# / 1000#

'-------------------------------------------------------------------------------
' ASSERT NON-ROLLOVER BACKENDS
'-------------------------------------------------------------------------------
    'Assert that Timer, QPC and Now report no central rollover correction
        Test_Assert_ApproxDouble 0#, PerfManager.RolloverSeconds(1), 0.000000001, _
            "RolloverSeconds returns 0 for method 1"
        Test_Assert_ApproxDouble 0#, PerfManager.RolloverSeconds(5), 0.000000001, _
            "RolloverSeconds returns 0 for method 5"
        Test_Assert_ApproxDouble 0#, PerfManager.RolloverSeconds(6), 0.000000001, _
            "RolloverSeconds returns 0 for method 6"

'-------------------------------------------------------------------------------
' ASSERT 32-BIT MILLISECOND BACKENDS
'-------------------------------------------------------------------------------
    'Assert that methods 3 and 4 always report the 32-bit rollover period
        Test_Assert_ApproxDouble PerfManager.RolloverSeconds(3), Expected32Bit, 0.000001, _
            "RolloverSeconds returns the 32-bit period for method 3"
        Test_Assert_ApproxDouble PerfManager.RolloverSeconds(4), Expected32Bit, 0.000001, _
            "RolloverSeconds returns the 32-bit period for method 4"

'-------------------------------------------------------------------------------
' ASSERT BITNESS-DEPENDENT BACKEND
'-------------------------------------------------------------------------------
    'Method 2 depends on whether GetTickCount64 is in use
        #If VBA7 And Win64 Then
        Test_Assert_ApproxDouble 0#, PerfManager.RolloverSeconds(2), 0.000000001, _
            "RolloverSeconds returns 0 for method 2 on Win64"
        #Else
        Test_Assert_ApproxDouble PerfManager.RolloverSeconds(2), Expected32Bit, 0.000001, _
            "RolloverSeconds returns the 32-bit period for method 2 on Win32"
        #End If

'-------------------------------------------------------------------------------
' ASSERT OUT-OF-RANGE INPUT
'-------------------------------------------------------------------------------
    'Assert that unsupported method identifiers return zero rather than raising
        Test_Assert_ApproxDouble 0#, PerfManager.RolloverSeconds(0), 0.000000001, _
            "RolloverSeconds returns 0 for an unsupported method"
        Test_Assert_ApproxDouble 0#, PerfManager.RolloverSeconds(99), 0.000000001, _
            "RolloverSeconds returns 0 for an out-of-range method"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_RolloverSeconds_PerMethod" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_ElapsedValidate_StrictAndNonStrict()

'
'-------------------------------------------------------------------------------
'                  TEST ELAPSED VALIDATE STRICT AND NON-STRICT
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the negative-elapsed helper and its public caller behavior once a
'   negative value reaches Elapsed_Validate.
'
' WHY THIS EXISTS
'   Natural negative-delta reachability exists for Win64 method 2 and method 6.
'   The deterministic seam injects at Elapsed_Validate so clamp/status/strict
'   behavior can be tested without manipulating the host clock. It does not prove
'   that methods whose negative raw deltas are corrected as rollover can
'   naturally reach the helper.
'
'   Clamping alone was not enough. It produced "zero seconds, status OK", which
'   is indistinguishable from a genuine measurement of zero, so an invalid
'   negative elapsed value could be recorded as a valid checkpoint or kept as
'   the fastest sample in a benchmark.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT PASS-THROUGH FOR VALID VALUES
'     - ASSERT A NEGATIVE VALUE IS CLAMPED AND REPORTED
'     - ASSERT NON-STRICT REPORTS THE CONDITION END TO END
'     - ASSERT CHECKPOINT ABANDONS A CLAMPED RESULT
'     - ASSERT STRICT MODE RAISES
'     - ASSERT A HEALTHY HARNESS RUN IS UNAFFECTED
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualLong, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-10-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_ElapsedValidate_StrictAndNonStrict"

    Dim PerfManager As cPerformanceManager    'Class under test
    Dim Status      As cPM_ReadStatus         'Status reported by the validator
    Dim Returned    As Double                 'Value returned by the validator
    Dim ElapsedS    As Double                 'Elapsed value from a full read
    Dim CountBefore As Long                   'Checkpoint count before the failure
    Dim Raised      As Boolean                'TRUE when the expected error was raised
    Dim Samples()   As Double                 'Harness samples
    Dim FailedReads As Long                   'Harness failure count
    Dim LastStatus  As cPM_ReadStatus         'Harness failure status

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Elapsed_Validate strict and non-strict"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT PASS-THROUGH FOR VALID VALUES
'-------------------------------------------------------------------------------
    'A valid value is returned unchanged and leaves the status alone
        Status = cPM_ReadOK
        Test_Assert_ApproxDouble 0#, PerfManager.Elapsed_Validate(0#, Status), 0.000000001, _
            "Elapsed_Validate returns 0 unchanged"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(Status), _
            "A valid value leaves the status at OK"

        Status = cPM_ReadOK
        Test_Assert_ApproxDouble 1.25, PerfManager.Elapsed_Validate(1.25, Status), 0.000000001, _
            "Elapsed_Validate returns a positive value unchanged"

'-------------------------------------------------------------------------------
' ASSERT A NEGATIVE VALUE IS CLAMPED AND REPORTED
'-------------------------------------------------------------------------------
    'The clamp must be accompanied by a status, or the zero is indistinguishable
    'from a real measurement of zero
        Status = cPM_ReadOK
        Returned = PerfManager.Elapsed_Validate(-1#, Status)

        Test_Assert_ApproxDouble 0#, Returned, 0.000000001, _
            "Elapsed_Validate clamps a negative value to 0"
        Test_Assert_EqualLong CLng(cPM_ReadElapsedInvalid), CLng(Status), _
            "A clamped value reports cPM_ReadElapsedInvalid"

'-------------------------------------------------------------------------------
' ASSERT NON-STRICT REPORTS THE CONDITION END TO END
'-------------------------------------------------------------------------------
    'Method 2 exercises the public path. The forced-negative seam acts inside
    'Elapsed_Validate, so this proves caller behavior rather than native
    'backwards-step reachability for every backend
        PerfManager.StrictMode = False
        PerfManager.StartTimer cPM_MethodTickCount
        PerfManager.Pause 0.02, cPM_PauseSleep

        PerfManager.Test_ForceNextNegativeElapsed
        ElapsedS = PerfManager.ElapsedSeconds

        Test_Assert_ApproxDouble 0#, ElapsedS, 0.000000001, _
            "A backward source returns 0 in non-strict mode"
        Test_Assert_EqualLong CLng(cPM_ReadElapsedInvalid), CLng(PerfManager.LastReadStatus), _
            "A backward source reports cPM_ReadElapsedInvalid"

'-------------------------------------------------------------------------------
' ASSERT CHECKPOINT ABANDONS A CLAMPED RESULT
'-------------------------------------------------------------------------------
    'Establish a session with one good checkpoint
        PerfManager.StartTimer cPM_MethodTickCount, False, "Backward clock"
        PerfManager.Pause 0.02, cPM_PauseSleep
        PerfManager.Checkpoint "Phase 1"
        CountBefore = PerfManager.CheckpointCount

    'A clamped result must not become a checkpoint row
        PerfManager.Test_ForceNextNegativeElapsed
        PerfManager.Checkpoint "Phase 2 - should not be recorded"

        Test_Assert_EqualLong CountBefore, PerfManager.CheckpointCount, _
            "Checkpoint abandons a clamped result"
        Test_Assert_EqualLong CLng(cPM_ReadElapsedInvalid), CLng(PerfManager.LastReadStatus), _
            "The abandoned checkpoint reports the reason"

'-------------------------------------------------------------------------------
' ASSERT STRICT MODE RAISES
'-------------------------------------------------------------------------------
    'Strict mode must reject the condition rather than clamp it
        PerfManager.StrictMode = True
        PerfManager.StartTimer cPM_MethodTickCount
        PerfManager.Pause 0.02, cPM_PauseSleep
        PerfManager.Test_ForceNextNegativeElapsed

        Raised = False
        On Error Resume Next
        ElapsedS = PerfManager.ElapsedSeconds
        If Err.Number <> 0 Then
            Raised = True
            Err.Clear
        End If
        On Error GoTo CleanFail

        Test_Assert_True Raised, _
            "A backward source raises in strict mode"
        Test_Assert_EqualLong CLng(cPM_ReadElapsedInvalid), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus reports the reason after a strict raise"

'-------------------------------------------------------------------------------
' ASSERT A HEALTHY HARNESS RUN IS UNAFFECTED
'-------------------------------------------------------------------------------
    'No negative elapsed is injected here: this only checks that a healthy
    'method-2 harness run keeps every sample. Harness rejection of a clamped
    'sample is not exercised by this case
        PerfManager.StrictMode = False
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 4, 1, _
            cPM_MethodTickCount, FailedReads, LastStatus)
        Test_Assert_EqualLong 4, PerfManager.Stats_Count(Samples), _
            "A healthy method-2 harness run returns a full vector"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_ElapsedValidate_StrictAndNonStrict" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Checkpoint_CapacityGrowth()

'
'-------------------------------------------------------------------------------
'                        TEST CHECKPOINT CAPACITY GROWTH
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates checkpoint storage integrity across many ReDim Preserve cycles
'
' WHY THIS EXISTS
'   Checkpoint storage starts at a capacity of one and doubles. No previous test
'   crossed a growth boundary, so the ReDim Preserve path had never been
'   exercised. A lost or reordered row would be invisible in short runs
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - CAPTURE CHECKPOINTS
'     - ASSERT COUNT
'     - EXPORT AND VERIFY EVERY ROW
'     - ASSERT ROW INTEGRITY
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Checkpoint_CapacityGrowth"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Arr             As Variant                'Structured report export
    Dim CheckpointIndex As Long                   'Loop index
    Dim TargetCount     As Long                   'Number of checkpoints to capture
    Dim SeqOk           As Boolean                'TRUE while sequence numbers are correct
    Dim NamesOk         As Boolean                'TRUE while labels match their sequence
    Dim MonotonicOk     As Boolean                'TRUE while cumulative time is nondecreasing
    Dim PrevCumulative  As Double                 'Previous cumulative value

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Checkpoint capacity growth"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Capture enough checkpoints to cross many doubling boundaries
        TargetCount = 1000
    'Seed the integrity flags
        SeqOk = True
        NamesOk = True
        MonotonicOk = True

'-------------------------------------------------------------------------------
' CAPTURE CHECKPOINTS
'-------------------------------------------------------------------------------
    'Start a fresh timing session
        PerfManager.StartTimer 5, False

    'Capture a uniquely named checkpoint per iteration
        For CheckpointIndex = 1 To TargetCount
            PerfManager.Checkpoint "CP_" & CStr(CheckpointIndex)
        Next CheckpointIndex

'-------------------------------------------------------------------------------
' ASSERT COUNT
'-------------------------------------------------------------------------------
    'Assert that every captured checkpoint was retained
        Test_Assert_EqualLong PerfManager.CheckpointCount, TargetCount, _
            "CheckpointCount matches the number of captured checkpoints"

'-------------------------------------------------------------------------------
' EXPORT AND VERIFY EVERY ROW
'-------------------------------------------------------------------------------
    'Export the structured checkpoint report
        Arr = PerfManager.ReportAsArray

    'Assert that the export holds one header row plus every checkpoint
        Test_Assert_EqualLong UBound(Arr, 1), TargetCount + 1, _
            "ReportAsArray row count includes the header and every checkpoint"

    'Walk every exported row and verify integrity
        PrevCumulative = -1#
        For CheckpointIndex = 1 To TargetCount
            If CLng(Arr(CheckpointIndex + 1, 2)) <> CheckpointIndex Then SeqOk = False
            If CStr(Arr(CheckpointIndex + 1, 3)) <> "CP_" & CStr(CheckpointIndex) Then NamesOk = False
            If CDbl(Arr(CheckpointIndex + 1, 8)) < PrevCumulative Then MonotonicOk = False
            PrevCumulative = CDbl(Arr(CheckpointIndex + 1, 8))
        Next CheckpointIndex

'-------------------------------------------------------------------------------
' ASSERT ROW INTEGRITY
'-------------------------------------------------------------------------------
    'Assert that no row was lost, reordered, or corrupted during array growth
        Test_Assert_True SeqOk, _
            "Checkpoint sequence numbers survive every capacity growth"
        Test_Assert_True NamesOk, _
            "Checkpoint labels survive every capacity growth"
        Test_Assert_True MonotonicOk, _
            "Cumulative checkpoint time is nondecreasing across every row"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Checkpoint_CapacityGrowth" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Checkpoint_PreservesCachedElapsed()

'
'-------------------------------------------------------------------------------
'                   TEST CHECKPOINT PRESERVES CACHED ELAPSED
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that capturing a checkpoint does not overwrite the cached T2/ET
'
' WHY THIS EXISTS
'   Checkpoint previously measured through Me.ElapsedSeconds, which cached its
'   result and silently replaced any earlier explicit measurement the caller was
'   still holding. This test locks in the corrected behavior
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - TAKE AN EXPLICIT MEASUREMENT
'     - CAPTURE CHECKPOINTS AFTERWARDS
'     - ASSERT CACHE PRESERVATION
'     - ASSERT CHECKPOINTS STILL MEASURED CORRECTLY
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualLong, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Checkpoint_PreservesCachedElapsed"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim ExplicitET      As Double                 'Explicitly measured elapsed value
    Dim CachedAfter     As Double                 'Cached ET after checkpoint capture
    Dim CountAfter      As Long                   'Checkpoint count after capture

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Checkpoint preserves cached ET"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' TAKE AN EXPLICIT MEASUREMENT
'-------------------------------------------------------------------------------
    'Start a fresh timing session
        PerfManager.StartTimer 5, False
    'Allow a measurable interval to accumulate
        PerfManager.Pause 0.02, 1
    'Take and retain an explicit elapsed measurement
        ExplicitET = PerfManager.ElapsedSeconds

'-------------------------------------------------------------------------------
' CAPTURE CHECKPOINTS AFTERWARDS
'-------------------------------------------------------------------------------
    'Allow more time to pass, then capture checkpoints
        PerfManager.Pause 0.02, 1
        PerfManager.Checkpoint "After explicit measurement"
        PerfManager.Pause 0.02, 1
        PerfManager.Checkpoint "Second capture"

    'Read the cached elapsed value and the checkpoint count
        CachedAfter = PerfManager.ET
        CountAfter = PerfManager.CheckpointCount

'-------------------------------------------------------------------------------
' ASSERT CACHE PRESERVATION
'-------------------------------------------------------------------------------
    'Assert that the cached elapsed value still holds the explicit measurement
        Test_Assert_ApproxDouble CachedAfter, ExplicitET, 0.000000001, _
            "Cached ET still holds the explicit measurement after checkpoint capture"

'-------------------------------------------------------------------------------
' ASSERT CHECKPOINTS STILL MEASURED CORRECTLY
'-------------------------------------------------------------------------------
    'Assert that both checkpoints were still captured
        Test_Assert_EqualLong 2, CountAfter, _
            "Both checkpoints were captured"

    'Assert that checkpoint timing advanced beyond the explicit measurement
        Test_Assert_True (CDbl(PerfManager.ReportAsArray(3, 8)) > ExplicitET), _
            "Checkpoint cumulative time advanced past the explicit measurement"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Checkpoint_PreservesCachedElapsed" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_StartTimer_RunLabelArgument()

'
'-------------------------------------------------------------------------------
'                       TEST STARTTIMER RUNLABEL ARGUMENT
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the optional RunLabel argument added to StartTimer
'
' WHY THIS EXISTS
'   Starting a session clears the run label, so a label set beforehand through
'   SetRunLabel was silently discarded. The argument closes that trap, and
'   omitting it must preserve the historical reset behavior exactly
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT LABEL SUPPLIED THROUGH STARTTIMER
'     - ASSERT LABEL REACHES THE STRUCTURED REPORT
'     - ASSERT OMITTED ARGUMENT PRESERVES THE RESET
'     - ASSERT SETRUNLABEL STILL WORKS AFTER STARTTIMER
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_StartTimer_RunLabelArgument"

    Dim PerfManager As cPerformanceManager    'Class under test
    Dim Arr         As Variant                'Structured report export

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "StartTimer RunLabel argument"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT LABEL SUPPLIED THROUGH STARTTIMER
'-------------------------------------------------------------------------------
    'Start a session with an inline run label
        PerfManager.StartTimer 5, False, "Baseline run"
    'Assert that the supplied label survived the checkpoint reset
        Test_Assert_EqualString "Baseline run", PerfManager.RunLabel, _
            "StartTimer applies the supplied RunLabel"

'-------------------------------------------------------------------------------
' ASSERT LABEL REACHES THE STRUCTURED REPORT
'-------------------------------------------------------------------------------
    'Capture a checkpoint and export the report
        PerfManager.Checkpoint "Phase 1"
        Arr = PerfManager.ReportAsArray
    'Assert that the label is carried into the exported row
        Test_Assert_EqualString CStr(Arr(2, 1)), "Baseline run", _
            "The supplied RunLabel appears in the structured report"

'-------------------------------------------------------------------------------
' ASSERT OMITTED ARGUMENT PRESERVES THE RESET
'-------------------------------------------------------------------------------
    'Start a new session without supplying a label
        PerfManager.StartTimer 5, False
    'Assert that the previous label was cleared as before
        Test_Assert_EqualString vbNullString, PerfManager.RunLabel, _
            "Omitting RunLabel still clears the previous label"

'-------------------------------------------------------------------------------
' ASSERT SETRUNLABEL STILL WORKS AFTER STARTTIMER
'-------------------------------------------------------------------------------
    'Set a label through the existing API after starting the session
        PerfManager.SetRunLabel "Scenario A"
    'Assert that the label was accepted
        Test_Assert_EqualString "Scenario A", PerfManager.RunLabel, _
            "SetRunLabel still applies after StartTimer"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_StartTimer_RunLabelArgument" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Terminate_ReleasesTWSession()

'
'-------------------------------------------------------------------------------
'                      TEST TERMINATE RELEASES TW SESSION
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that dropping an instance releases its shared TW session
'
' WHY THIS EXISTS
'   Class_Terminate is the safety net for callers who never call
'   ResetEnvironment. If it fails, Excel is left suppressed with no active
'   session to end, which is the worst failure this component can produce
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - SUPPRESS THEN DROP THE INSTANCE WITHOUT CLEANUP
'     - ASSERT SESSION LIFECYCLE
'     - ASSERT APPLICATION STATE RESTORED
'   At CleanExit it resets and releases PerfManager and ends every shared TW
'   session on a best-effort basis (On Error Resume Next), then calls
'   Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_ActiveCount, PM_TW_EndAllSessions
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, CaptureAppState
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Terminate_ReleasesTWSession"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Before          As T_AppState             'Application state before suppression
    Dim After           As T_AppState             'Application state after teardown
    Dim CountDuring     As Long                   'Active TW sessions while suppressed
    Dim CountAfter      As Long                   'Active TW sessions after teardown

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Class_Terminate releases TW session"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Force a clean shared baseline before the case begins
        PM_TW_EndAllSessions
    'Capture the Application state before any suppression
        CaptureAppState Before

'-------------------------------------------------------------------------------
' SUPPRESS THEN DROP THE INSTANCE WITHOUT CLEANUP
'-------------------------------------------------------------------------------
    'Create an instance and begin shared TW suppression
        Set PerfManager = New cPerformanceManager
        PerfManager.TW_Turn_OFF
    'Record the active session count while suppressed
        CountDuring = PM_TW_ActiveCount()

    'Drop the instance WITHOUT calling ResetEnvironment
        Set PerfManager = Nothing

    'Record the active session count after teardown
        CountAfter = PM_TW_ActiveCount()
    'Capture the Application state after teardown
        CaptureAppState After

'-------------------------------------------------------------------------------
' ASSERT SESSION LIFECYCLE
'-------------------------------------------------------------------------------
    'Assert that suppression registered exactly one session
        Test_Assert_EqualLong 1, CountDuring, _
            "TW_Turn_OFF registers one shared session"

    'Assert that dropping the instance deregistered it
        Test_Assert_EqualLong 0, CountAfter, _
            "Class_Terminate releases the shared TW session"

'-------------------------------------------------------------------------------
' ASSERT APPLICATION STATE RESTORED
'-------------------------------------------------------------------------------
    'Assert that every suppressed flag returned to its original value
        Test_Assert_EqualBoolean After.ScreenUpdating, Before.ScreenUpdating, _
            "ScreenUpdating restored after Class_Terminate"
        Test_Assert_EqualBoolean After.EnableEvents, Before.EnableEvents, _
            "EnableEvents restored after Class_Terminate"
        Test_Assert_EqualBoolean After.DisplayAlerts, Before.DisplayAlerts, _
            "DisplayAlerts restored after Class_Terminate"
        Test_Assert_EqualLong After.Calculation, Before.Calculation, _
            "Calculation restored after Class_Terminate"
        Test_Assert_EqualLong After.Cursor, Before.Cursor, _
            "Cursor restored after Class_Terminate"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any surviving instance and force a clean shared baseline
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        PM_TW_EndAllSessions
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Terminate_ReleasesTWSession" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_TW_InstanceKey_NoStaleReuse()

'
'-------------------------------------------------------------------------------
'                      TEST TW INSTANCE KEY NO STALE REUSE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a new instance never inherits a destroyed instance's session
'
' WHY THIS EXISTS
'   The previous ObjPtr-based key returned a reusable heap address. This test
'   creates and destroys instances repeatedly so that address reuse is likely,
'   and asserts that session accounting stays exact
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - CYCLE INSTANCES THROUGH THE SAME LIKELY ADDRESS
'     - ASSERT EXACT ACCOUNTING
'     - ASSERT A SURVIVING INSTANCE IS NOT DISPLACED
'   At CleanExit it resets and releases PerfManager and HoldingManager and ends
'   every shared TW session on a best-effort basis (On Error Resume Next), then
'   calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_ActiveCount, PM_TW_EndAllSessions
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_TW_InstanceKey_NoStaleReuse"

    Dim PerfManager     As cPerformanceManager  'Class under test
    Dim LoopIndex       As Long                 'Loop index
    Dim CountsOk        As Boolean              'TRUE while session accounting stays exact
    Dim HoldingManager  As cPerformanceManager  'Long-lived instance holding a session

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "TW instance key is not reused"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Force a clean shared baseline before the case begins
        PM_TW_EndAllSessions
    'Seed the accounting flag
        CountsOk = True

'-------------------------------------------------------------------------------
' CYCLE INSTANCES THROUGH THE SAME LIKELY ADDRESS
'-------------------------------------------------------------------------------
    'Create, register, and destroy repeatedly so heap addresses are reused
        For LoopIndex = 1 To 50
            Set PerfManager = New cPerformanceManager
            PerfManager.TW_Turn_OFF
            If PM_TW_ActiveCount() <> 1 Then CountsOk = False
            Set PerfManager = Nothing
            If PM_TW_ActiveCount() <> 0 Then CountsOk = False
        Next LoopIndex

'-------------------------------------------------------------------------------
' ASSERT EXACT ACCOUNTING
'-------------------------------------------------------------------------------
    'Assert that every cycle registered and deregistered exactly one session
        Test_Assert_True CountsOk, _
            "Session accounting stays exact across repeated instance reuse"

    'Assert that no registration survived the loop
        Test_Assert_EqualLong 0, PM_TW_ActiveCount(), _
            "No TW session survives after all instances are released"

'-------------------------------------------------------------------------------
' ASSERT A SURVIVING INSTANCE IS NOT DISPLACED
'-------------------------------------------------------------------------------
    'Hold one session open, then cycle short-lived instances alongside it
        Set HoldingManager = New cPerformanceManager
        HoldingManager.TW_Turn_OFF

        For LoopIndex = 1 To 25
            Set PerfManager = New cPerformanceManager
            PerfManager.TW_Turn_OFF
            Set PerfManager = Nothing
        Next LoopIndex

    'Assert that only the held session remains
        Test_Assert_EqualLong 1, PM_TW_ActiveCount(), _
            "A held TW session survives repeated short-lived instances"

    'Assert that the held instance still reports itself as active
        Test_Assert_EqualBoolean True, HoldingManager.TW_IsActive, _
            "The held instance still owns its shared TW session"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release both instances and force a clean shared baseline
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        If Not HoldingManager Is Nothing Then
            HoldingManager.ResetEnvironment
            Set HoldingManager = Nothing
        End If
        PM_TW_EndAllSessions
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_TW_InstanceKey_NoStaleReuse" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Stats_KnownVector()

'
'-------------------------------------------------------------------------------
'                            TEST STATS KNOWN VECTOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates every statistic against a hand-computed sample vector
'
' WHY THIS EXISTS
'   Timing-based tests can only assert loose properties. Feeding a fixed vector
'   with known answers is the only way to prove the arithmetic itself is right
'
'   Vector 1..10 gives: min 1, max 10, mean 5.5, median 5.5,
'   sample StdDev 3.0276503541, CV 0.5504818826
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT COUNT AND EXTREMES
'     - ASSERT CENTRAL TENDENCY
'     - ASSERT SPREAD
'     - ASSERT ORDER INDEPENDENCE
'     - ASSERT THE CALLER ARRAY IS NEVER REORDERED
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_Stats_KnownVector"

    Dim PerfManager         As cPerformanceManager  'Class under test
    Dim Samples(1 To 10)    As Double               'Ascending known sample vector
    Dim Shuffled(1 To 10)   As Double               'Same values in a scrambled order
    Dim SampleIndex         As Long                 'Loop index

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Statistics on a known vector"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

    'Build the ascending sample vector 1..10
        For SampleIndex = 1 To 10
            Samples(SampleIndex) = CDbl(SampleIndex)
        Next SampleIndex

    'Build the same values in a deliberately scrambled order
        Shuffled(1) = 7#
        Shuffled(2) = 2#
        Shuffled(3) = 10#
        Shuffled(4) = 4#
        Shuffled(5) = 1#
        Shuffled(6) = 9#
        Shuffled(7) = 3#
        Shuffled(8) = 6#
        Shuffled(9) = 8#
        Shuffled(10) = 5#

'-------------------------------------------------------------------------------
' ASSERT COUNT AND EXTREMES
'-------------------------------------------------------------------------------
    'Assert the element count and the observed extremes
        Test_Assert_EqualLong 10, PerfManager.Stats_Count(Samples), _
            "Stats_Count returns the element count"
        Test_Assert_ApproxDouble 1#, PerfManager.Stats_Min(Samples), 0.000000001, _
            "Stats_Min returns the smallest value"
        Test_Assert_ApproxDouble 10#, PerfManager.Stats_Max(Samples), 0.000000001, _
            "Stats_Max returns the largest value"

'-------------------------------------------------------------------------------
' ASSERT CENTRAL TENDENCY
'-------------------------------------------------------------------------------
    'Assert the mean and the even-count median
        Test_Assert_ApproxDouble 5.5, PerfManager.Stats_Mean(Samples), 0.000000001, _
            "Stats_Mean returns the arithmetic mean"
        Test_Assert_ApproxDouble 5.5, PerfManager.Stats_Median(Samples), 0.000000001, _
            "Stats_Median averages the two central values for an even count"

'-------------------------------------------------------------------------------
' ASSERT SPREAD
'-------------------------------------------------------------------------------
    'Assert the sample standard deviation and the coefficient of variation
        Test_Assert_ApproxDouble 3.0276503541, PerfManager.Stats_StdDev(Samples), 0.000001, _
            "Stats_StdDev returns the sample standard deviation"
        Test_Assert_ApproxDouble 0.5504818826, PerfManager.Stats_CoefficientOfVariation(Samples), 0.000001, _
            "Stats_CoefficientOfVariation returns StdDev divided by mean"

'-------------------------------------------------------------------------------
' ASSERT ORDER INDEPENDENCE
'-------------------------------------------------------------------------------
    'Assert that input order does not change any order-sensitive statistic
        Test_Assert_ApproxDouble 5.5, PerfManager.Stats_Median(Shuffled), 0.000000001, _
            "Stats_Median is independent of input order"
        Test_Assert_ApproxDouble PerfManager.Stats_Percentile(Shuffled, 95#), 10#, 0.000000001, _
            "Stats_Percentile is independent of input order"

'-------------------------------------------------------------------------------
' ASSERT THE CALLER ARRAY IS NEVER REORDERED
'-------------------------------------------------------------------------------
    'Assert that the scrambled array still holds its original first element
        Test_Assert_ApproxDouble 7#, Shuffled(1), 0.000000001, _
            "Statistics routines do not reorder the caller's array"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Stats_KnownVector" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Function Test_Stats_RaisesFor( _
    ByVal cPM As cPerformanceManager, _
    ByRef Samples() As Double) _
    As Boolean
'
'-------------------------------------------------------------------------------
'                             TEST STATS RAISES FOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns TRUE when Stats_IsContaminated raises for the supplied vector
'
' WHY THIS EXISTS
'   Isolating the On Error Resume Next block keeps the calling case readable and
'   stops a suppressed error leaking into later assertions
'
' INPUTS
'   cPM       - instance under test
'   Samples   - vector to attempt
'
' RETURNS
'   Boolean
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Discarded   As Boolean  'Discarded return value

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'The callers supply negative samples: require the documented domain error (#76)
        On Error Resume Next
        Discarded = cPM.Stats_IsContaminated(Samples)
        Test_Stats_RaisesFor = (Err.Number = ERR_CPM_STATS_OUT_OF_DOMAIN)
        Err.Clear
        On Error GoTo 0

End Function

Private Sub Test_Stats_BoundariesAndErrors()

'
'-------------------------------------------------------------------------------
'                       TEST STATS BOUNDARIES AND ERRORS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates percentile bounds, single-sample behavior, and error paths
'
' WHY THIS EXISTS
'   The interesting failures in statistics code are at the edges: an empty
'   vector, a single sample, and the extreme percentile ranks
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT PERCENTILE BOUNDS
'     - ASSERT SINGLE-SAMPLE BEHAVIOR
'     - ASSERT EMPTY-VECTOR HANDLING
'     - ASSERT INVALID PERCENTILE HANDLING
'     - ASSERT CONTAMINATION DETECTION
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_ContainsString,
'     Test_Assert_EqualBoolean, Test_Assert_EqualLong, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_Stats_BoundariesAndErrors"

    Dim PerfManager         As cPerformanceManager  'Class under test
    Dim Samples(1 To 10)    As Double               'Ascending known sample vector
    Dim Single1(1 To 1)     As Double               'Single-element sample vector
    Dim EmptySamples()      As Double               'Deliberately uninitialized vector
    Dim SampleIndex         As Long                 'Loop index
    Dim Raised              As Boolean              'TRUE when the expected error was raised

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Statistics boundaries and errors"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

    'Build the ascending sample vector 1..10
        For SampleIndex = 1 To 10
            Samples(SampleIndex) = CDbl(SampleIndex)
        Next SampleIndex

    'Build a single-element vector
        Single1(1) = 42#

'-------------------------------------------------------------------------------
' ASSERT PERCENTILE BOUNDS
'-------------------------------------------------------------------------------
    'Assert that the extreme ranks clamp to real observed values
        Test_Assert_ApproxDouble PerfManager.Stats_Percentile(Samples, 0#), 1#, 0.000000001, _
            "Stats_Percentile clamps rank 0 to the smallest value"
        Test_Assert_ApproxDouble PerfManager.Stats_Percentile(Samples, 100#), 10#, 0.000000001, _
            "Stats_Percentile returns the largest value at 100"
        Test_Assert_ApproxDouble PerfManager.Stats_Percentile(Samples, 50#), 5#, 0.000000001, _
            "Stats_Percentile uses nearest-rank at 50"

'-------------------------------------------------------------------------------
' ASSERT SINGLE-SAMPLE BEHAVIOR
'-------------------------------------------------------------------------------
    'Assert that a single sample has no spread and reports itself everywhere
        Test_Assert_ApproxDouble 42#, PerfManager.Stats_Median(Single1), 0.000000001, _
            "Stats_Median returns the only value for a single sample"
        Test_Assert_ApproxDouble 0#, PerfManager.Stats_StdDev(Single1), 0.000000001, _
            "Stats_StdDev returns 0 for a single sample"
        Test_Assert_EqualBoolean False, PerfManager.Stats_IsContaminated(Single1), _
            "A single sample is not reported as contaminated"

'-------------------------------------------------------------------------------
' ASSERT EMPTY-VECTOR HANDLING
'-------------------------------------------------------------------------------
    'Assert that Stats_Count tolerates an uninitialized array
        Test_Assert_EqualLong 0, PerfManager.Stats_Count(EmptySamples), _
            "Stats_Count returns 0 for an uninitialized array"

    'Expect a raise when statistics are requested for an empty vector
        Raised = False
        On Error Resume Next
        Call PerfManager.Stats_Mean(EmptySamples)
        If Err.Number <> 0 Then
            Raised = True
            Err.Clear
        End If
        On Error GoTo CleanFail

    'Assert that the empty vector was rejected
        Test_Assert_True Raised, _
            "Stats_Mean raises on an empty sample vector"

'-------------------------------------------------------------------------------
' ASSERT INVALID PERCENTILE HANDLING
'-------------------------------------------------------------------------------
    'Expect a raise for an out-of-range percentile
        Raised = False
        On Error Resume Next
        Call PerfManager.Stats_Percentile(Samples, 101#)
        If Err.Number <> 0 Then
            Raised = True
            Err.Clear
        End If
        On Error GoTo CleanFail

    'Assert that the out-of-range percentile was rejected
        Test_Assert_True Raised, _
            "Stats_Percentile raises for a percentile above 100"

'-------------------------------------------------------------------------------
' ASSERT CONTAMINATION DETECTION
'-------------------------------------------------------------------------------
    'Assert that the wide 1..10 vector is flagged as noisy
        Test_Assert_EqualBoolean True, PerfManager.Stats_IsContaminated(Samples), _
            "A high-variance vector is reported as contaminated"

    'Assert that the summary text names the sample count
        Test_Assert_ContainsString PerfManager.Stats_Text(Samples), "Samples", _
            "Stats_Text reports the sample count"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Stats_BoundariesAndErrors" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Measure_Harness()

'
'-------------------------------------------------------------------------------
'                             TEST MEASURE HARNESS
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates MeasureProcedure and MeasureOverhead_Samples
'
' WHY THIS EXISTS
'   The harness is the surface that makes repeated benchmarking possible. It
'   must return the requested number of samples, leave the caller's session
'   untouched, and reject a blank procedure name
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ESTABLISH A CALLER SESSION TO PROTECT
'     - MEASURE A NAMED PROCEDURE
'     - ASSERT CALLER STATE IS UNDISTURBED
'     - MEASURE BACKEND OVERHEAD
'     - ASSERT BLANK PROCEDURE NAME IS REJECTED
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualLong, Test_Assert_EqualString,
'     Test_Assert_NonNegativeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Measure_Harness"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Samples()       As Double                 'Per-run measurement samples
    Dim Overhead()      As Double                 'Per-cycle overhead samples
    Dim CallerET        As Double                 'Caller elapsed value before measuring
    Dim Raised          As Boolean                'TRUE when the expected error was raised
    Dim AllPositive     As Boolean                'TRUE while every sample is positive
    Dim SampleIndex     As Long                   'Loop index

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "MeasureProcedure and overhead samples"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Seed the sample-sign flag
        AllPositive = True

'-------------------------------------------------------------------------------
' ESTABLISH A CALLER SESSION TO PROTECT
'-------------------------------------------------------------------------------
    'Start a session on the caller instance and take a measurement
        PerfManager.StartTimer 5, False, "Harness caller"
        PerfManager.Pause 0.02, 1
        CallerET = PerfManager.ElapsedSeconds

'-------------------------------------------------------------------------------
' MEASURE A NAMED PROCEDURE
'-------------------------------------------------------------------------------
    'Run the workload through the harness
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 5, 2)

    'Assert that the requested number of samples came back
        Test_Assert_EqualLong 5, PerfManager.Stats_Count(Samples), _
            "MeasureProcedure returns one sample per iteration"

    'Verify that every measured run took a positive amount of time
        For SampleIndex = LBound(Samples) To UBound(Samples)
            If Samples(SampleIndex) <= 0# Then AllPositive = False
        Next SampleIndex

    'Assert that the workload was actually measured
        Test_Assert_True AllPositive, _
            "Every MeasureProcedure sample is strictly positive"

'-------------------------------------------------------------------------------
' ASSERT CALLER STATE IS UNDISTURBED
'-------------------------------------------------------------------------------
    'Assert that the caller's cached measurement survived the harness run
        Test_Assert_ApproxDouble PerfManager.ET, CallerET, 0.000000001, _
            "MeasureProcedure leaves the caller's cached ET untouched"

    'Assert that the caller's run label survived the harness run
        Test_Assert_EqualString "Harness caller", PerfManager.RunLabel, _
            "MeasureProcedure leaves the caller's run label untouched"

'-------------------------------------------------------------------------------
' MEASURE BACKEND OVERHEAD
'-------------------------------------------------------------------------------
    'Collect a small overhead sample vector
        Overhead = PerfManager.MeasureOverhead_Samples(50, 5)

    'Assert that the requested number of cycles came back
        Test_Assert_EqualLong 50, PerfManager.Stats_Count(Overhead), _
            "MeasureOverhead_Samples returns one sample per cycle"

    'Assert that the reported floor is nonnegative
        Test_Assert_NonNegativeDouble PerfManager.Stats_Min(Overhead), _
            "The measured overhead floor is nonnegative"

    'Assert that the median never falls below the observed minimum
        Test_Assert_True (PerfManager.Stats_Median(Overhead) >= PerfManager.Stats_Min(Overhead)), _
            "Overhead median is at least the observed minimum"

'-------------------------------------------------------------------------------
' ASSERT BLANK PROCEDURE NAME IS REJECTED
'-------------------------------------------------------------------------------
    'Expect a raise for a blank procedure name
        Raised = False
        On Error Resume Next
        Samples = PerfManager.MeasureProcedure(vbNullString, 1, 0)
        If Err.Number <> 0 Then
            Raised = True
            Err.Clear
        End If
        On Error GoTo CleanFail

    'Assert that the blank name was rejected
        Test_Assert_True Raised, _
            "MeasureProcedure raises on a blank procedure name"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Measure_Harness" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_FaultInject_QpcStartFailure_Strict()

'
'-------------------------------------------------------------------------------
'                  TEST FAULT INJECT QPC START FAILURE STRICT
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a failed QPC start read raises in strict mode and leaves the
'   previous timing session completely untouched
'
' WHY THIS EXISTS
'   Covers both AlignToNextTick settings. The aligned capture runs through
'   QPC_TryGetNextTick, a different function with its own early exit, so the
'   unaligned assertions do not speak for it.
'
'   Scope boundary: only the initial tick read is forced to fail (#2). The
'   loop's later read and the spin-guard timeout are covered by
'   Test_AlignLoop_QpcInjection and Test_AlignLoop_SystemTimeInjection (#44).
'
'   StartTimer is transactional. A failed start capture must not disturb state
'   the caller may still be relying on. Without fault injection this contract
'   could never be exercised, because QueryPerformanceCounter does not fail on
'   demand
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ESTABLISH A GOOD SESSION TO PROTECT
'     - FORCE THE NEXT QPC READ TO FAIL
'     - ASSERT STRICT MODE RAISED
'     - ASSERT THE PRIOR SESSION SURVIVED INTACT
'     - ASSERT THE FAILURE IS REPORTED
'     - ASSERT THE INJECTION FLAG WAS ONE-SHOT
'     - ALIGNED START, SAME CONTRACT
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualBoolean, Test_Assert_EqualLong,
'     Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_FaultInject_QpcStartFailure_Strict"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim T1Before        As Double                 'Start timestamp of the good session
    Dim MethodBefore    As Integer                'Backend bound by the good session
    Dim RaisedNumber    As Long                   'Error number raised by the rejected start

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Fault injection: QPC start failure, strict"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance in strict mode
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = True

'-------------------------------------------------------------------------------
' ESTABLISH A GOOD SESSION TO PROTECT
'-------------------------------------------------------------------------------
    'Start a normal QPC session and record its committed state
        PerfManager.StartTimer 5, False, "Protected run"
        T1Before = PerfManager.T1
        MethodBefore = PerfManager.ActiveMethodID

    'Assert the baseline session is what we expect
        Test_Assert_EqualLong 5, CLng(MethodBefore), _
            "Baseline session is bound to method 5"

'-------------------------------------------------------------------------------
' FORCE THE NEXT QPC READ TO FAIL
'-------------------------------------------------------------------------------
    'Arm a single forced failure, then attempt a new session
        PerfManager.Test_ForceNextQPCReadFailure

        RaisedNumber = 0
        On Error Resume Next
        PerfManager.StartTimer 5
        RaisedNumber = Err.Number
        Err.Clear
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' ASSERT STRICT MODE RAISED
'-------------------------------------------------------------------------------
    'Assert the start was rejected, and rejected for the stated reason. "Some
    'error was raised" would pass for the wrong error, which is exactly what a
    'regression on this path would look like
        Test_Assert_EqualLong CLng(ERR_CPM_QPC_READ_FAILED), RaisedNumber, _
            "A failed QPC start read raises ERR_CPM_QPC_READ_FAILED in strict mode"

'-------------------------------------------------------------------------------
' ASSERT THE PRIOR SESSION SURVIVED INTACT
'-------------------------------------------------------------------------------
    'Assert no part of the previous session was overwritten
        Test_Assert_EqualBoolean True, PerfManager.HasActiveSession, _
            "The previous session is still active"
        Test_Assert_EqualLong CLng(PerfManager.ActiveMethodID), CLng(MethodBefore), _
            "The previous backend binding is unchanged"
        Test_Assert_ApproxDouble PerfManager.T1, T1Before, 0.000000001, _
            "The previous start timestamp is unchanged"
        Test_Assert_EqualString "Protected run", PerfManager.RunLabel, _
            "The previous run label is unchanged"

'-------------------------------------------------------------------------------
' ASSERT THE FAILURE IS REPORTED
'-------------------------------------------------------------------------------
    'Assert the status names the specific failure
        Test_Assert_EqualLong CLng(cPM_ReadQpcFailed), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus reports a QPC read failure"

'-------------------------------------------------------------------------------
' ASSERT THE INJECTION FLAG WAS ONE-SHOT
'-------------------------------------------------------------------------------
    'Assert the very next start succeeds, proving the flag self-cleared
        PerfManager.StartTimer 5
        Test_Assert_EqualLong 5, CLng(PerfManager.ActiveMethodID), _
            "The forced failure was one-shot and did not persist"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus resets to OK on the next successful start"

'-------------------------------------------------------------------------------
' ALIGNED START, SAME CONTRACT
'-------------------------------------------------------------------------------
    'AlignToNextTick routes the capture through QPC_TryGetNextTick rather than
    'QPC_TryReadTick. That is a different function with its own early exit, and
    'until now every forced-failure case used the unaligned default, so the
    'aligned failure path had never run
        PerfManager.StartTimer 5, True, "Protected aligned run"
        T1Before = PerfManager.T1
        MethodBefore = PerfManager.ActiveMethodID
        Test_Assert_EqualLong 5, CLng(MethodBefore), _
            "Aligned baseline session is bound to method 5"

    'Arm one forced failure. The seam is one-shot, so it is consumed by the
    'first tick read inside the alignment helper
        PerfManager.Test_ForceNextQPCReadFailure
        RaisedNumber = 0
        On Error Resume Next
        PerfManager.StartTimer 5, True
        RaisedNumber = Err.Number
        Err.Clear
        On Error GoTo CleanFail

    'The aligned capture runs through a different function, so the error
    'identity is asserted rather than assumed to match the unaligned path
        Test_Assert_EqualLong CLng(ERR_CPM_QPC_READ_FAILED), RaisedNumber, _
            "A failed aligned QPC start read raises ERR_CPM_QPC_READ_FAILED in strict mode"

    'The transactional guarantee must hold on this path too
        Test_Assert_EqualBoolean True, PerfManager.HasActiveSession, _
            "The previous aligned session is still active"
        Test_Assert_EqualLong CLng(PerfManager.ActiveMethodID), CLng(MethodBefore), _
            "The previous aligned backend binding is unchanged"
        Test_Assert_ApproxDouble PerfManager.T1, T1Before, 0.000000001, _
            "The previous aligned start timestamp is unchanged"
        Test_Assert_EqualString "Protected aligned run", PerfManager.RunLabel, _
            "The previous aligned run label is unchanged"
        Test_Assert_EqualLong CLng(cPM_ReadQpcFailed), CLng(PerfManager.LastReadStatus), _
            "Aligned LastReadStatus reports a QPC read failure"

    'And the seam must still self-clear on the aligned path
        PerfManager.StartTimer 5, True
        Test_Assert_EqualLong 5, CLng(PerfManager.ActiveMethodID), _
            "The aligned forced failure was one-shot"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(PerfManager.LastReadStatus), _
            "Aligned LastReadStatus resets to OK on the next success"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_FaultInject_QpcStartFailure_Strict" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_FaultInject_QpcStartFailure_NonStrict()

'
'-------------------------------------------------------------------------------
'                TEST FAULT INJECT QPC START FAILURE NON-STRICT
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a failed QPC start read falls back to method 2 BEFORE any
'   session state is committed
'
' WHY THIS EXISTS
'   This is the regression test for the release-blocking defect in issue #2.
'
'   The previous implementation committed method 5 with a QPC start of zero. A
'   subsequent successful end read then measured from zero and reported a value
'   resembling machine uptime rather than the operation's runtime
'
'   Covers both AlignToNextTick settings. The aligned capture runs through
'   QPC_TryGetNextTick, a different function with its own early exit, so the
'   unaligned assertions do not speak for it.
'
'   Scope boundary: only the initial tick read is forced to fail (#2). The
'   loop's later read and the spin-guard timeout are covered by
'   Test_AlignLoop_QpcInjection and Test_AlignLoop_SystemTimeInjection (#44).
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - FORCE THE NEXT QPC READ TO FAIL
'     - ASSERT THE FALLBACK WAS APPLIED BEFORE COMMIT
'     - ASSERT NO SENTINEL START WAS COMMITTED
'     - ASSERT THE MEASUREMENT IS SANE
'     - ALIGNED START, SAME CONTRACT
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong,
'     Test_Assert_InRangeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_FaultInject_QpcStartFailure_NonStrict"

    Dim PerfManager As cPerformanceManager    'Class under test
    Dim ElapsedS    As Double                 'Elapsed value from the fallback session

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Fault injection: QPC start failure, non-strict"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance in non-strict mode
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' FORCE THE NEXT QPC READ TO FAIL
'-------------------------------------------------------------------------------
    'Arm a single forced failure, then request a QPC session
        PerfManager.Test_ForceNextQPCReadFailure
        PerfManager.StartTimer 5

'-------------------------------------------------------------------------------
' ASSERT THE FALLBACK WAS APPLIED BEFORE COMMIT
'-------------------------------------------------------------------------------
    'Assert method 2 was actually bound, not method 5 with a sentinel start
        Test_Assert_EqualLong 2, CLng(PerfManager.ActiveMethodID), _
            "Non-strict QPC start failure binds method 2"

    'Assert the session is genuinely usable
        Test_Assert_EqualBoolean True, PerfManager.HasActiveSession, _
            "The fallback session is active"

    'Assert the coercion is visible rather than silent
        Test_Assert_EqualLong CLng(cPM_ReadFallbackToMethod2), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus reports the fallback to method 2"

'-------------------------------------------------------------------------------
' ASSERT NO SENTINEL START WAS COMMITTED
'-------------------------------------------------------------------------------
    'A method-2 start is seconds since boot, so it must be strictly positive
        Test_Assert_True (PerfManager.T1 > 0#), _
            "The committed start timestamp is a real method-2 reading"

'-------------------------------------------------------------------------------
' ASSERT THE MEASUREMENT IS SANE
'-------------------------------------------------------------------------------
    'Measure a short, known interval through the fallback session
        PerfManager.Pause 0.05, 1
        ElapsedS = PerfManager.ElapsedSeconds

    'The defect produced an uptime-like value here. A short pause cannot exceed
    'a few seconds, so this bound is the core regression assertion
        Test_Assert_InRangeDouble 0#, 60#, ElapsedS, _
            "Elapsed time is a real interval, not machine uptime"

    'Assert the interval is at least roughly the requested pause
        Test_Assert_True (ElapsedS >= 0.01), _
            "Elapsed time reflects the requested pause"

'-------------------------------------------------------------------------------
' ALIGNED START, SAME CONTRACT
'-------------------------------------------------------------------------------
    'The aligned capture routes through QPC_TryGetNextTick. Its failure must
    'produce the same usable method-2 session, not a half-bound one
        PerfManager.Test_ForceNextQPCReadFailure
        PerfManager.StartTimer 5, True

    'Method 2 must actually be bound, not method 5 with a sentinel start
        Test_Assert_EqualLong 2, CLng(PerfManager.ActiveMethodID), _
            "Non-strict aligned QPC start failure binds method 2"
        Test_Assert_EqualBoolean True, PerfManager.HasActiveSession, _
            "The aligned fallback session is active"
        Test_Assert_EqualLong CLng(cPM_ReadFallbackToMethod2), CLng(PerfManager.LastReadStatus), _
            "Aligned LastReadStatus reports the fallback to method 2"
        Test_Assert_True (PerfManager.T1 > 0#), _
            "The committed aligned start timestamp is a real method-2 reading"

    'The fallback session must measure a real interval, not machine uptime
        PerfManager.Pause 0.05, 1
        ElapsedS = PerfManager.ElapsedSeconds
        Test_Assert_InRangeDouble 0#, 60#, ElapsedS, _
            "Aligned fallback elapsed time is a real interval"
        Test_Assert_True (ElapsedS >= 0.01), _
            "Aligned fallback elapsed time reflects the requested pause"

    'The seam must self-clear, so the next aligned start binds method 5 again
        PerfManager.StartTimer 5, True
        Test_Assert_EqualLong 5, CLng(PerfManager.ActiveMethodID), _
            "The aligned forced failure did not persist"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(PerfManager.LastReadStatus), _
            "Aligned LastReadStatus resets to OK after the fallback"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_FaultInject_QpcStartFailure_NonStrict" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_FaultInject_QpcElapsedFailure_NonStrict()

'
'-------------------------------------------------------------------------------
'               TEST FAULT INJECT QPC ELAPSED FAILURE NON-STRICT
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a failed QPC end read reports failure without corrupting the
'   cached measurement or the session
'
' WHY THIS EXISTS
'   In non-strict mode a failed read returns 0. That value must be
'   distinguishable from a genuine zero-second measurement, and it must not
'   destroy the last known good result
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ESTABLISH A GOOD MEASUREMENT
'     - FORCE THE NEXT QPC READ TO FAIL
'     - ASSERT THE FAILURE IS REPORTED, NOT DISGUISED
'     - ASSERT THE CACHE AND SESSION SURVIVED
'     - ASSERT RECOVERY
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualBoolean, Test_Assert_EqualLong,
'     Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_FaultInject_QpcElapsedFailure_NonStrict"

    Dim PerfManager As cPerformanceManager    'Class under test
    Dim GoodET      As Double                 'Last good elapsed value
    Dim GoodT2      As Double                 'Last good end timestamp
    Dim FailedRead  As Double                 'Value returned by the failed read

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Fault injection: QPC elapsed failure, non-strict"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance in non-strict mode
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' ESTABLISH A GOOD MEASUREMENT
'-------------------------------------------------------------------------------
    'Take a real measurement and retain it
        PerfManager.StartTimer 5
        PerfManager.Pause 0.05, 1
        GoodET = PerfManager.ElapsedSeconds
        GoodT2 = PerfManager.T2

    'Assert the baseline measurement is genuine
        Test_Assert_True (GoodET > 0#), _
            "The baseline measurement is positive"

'-------------------------------------------------------------------------------
' FORCE THE NEXT QPC READ TO FAIL
'-------------------------------------------------------------------------------
    'Arm a single forced failure, then attempt an elapsed read
        PerfManager.Test_ForceNextQPCReadFailure
        FailedRead = PerfManager.ElapsedSeconds

'-------------------------------------------------------------------------------
' ASSERT THE FAILURE IS REPORTED, NOT DISGUISED
'-------------------------------------------------------------------------------
    'Assert the failed read returns zero rather than a fabricated value
        Test_Assert_ApproxDouble 0#, FailedRead, 0.000000001, _
            "A failed elapsed read returns 0 in non-strict mode"

    'Assert the caller can tell this apart from a genuine zero measurement
        Test_Assert_EqualLong CLng(cPM_ReadQpcFailed), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus distinguishes failure from zero elapsed"

'-------------------------------------------------------------------------------
' ASSERT THE CACHE AND SESSION SURVIVED
'-------------------------------------------------------------------------------
    'Assert the last known good measurement was preserved
        Test_Assert_ApproxDouble PerfManager.ET, GoodET, 0.000000001, _
            "A failed read does not overwrite the cached ET"
        Test_Assert_ApproxDouble PerfManager.T2, GoodT2, 0.000000001, _
            "A failed read does not overwrite the cached T2"

    'Assert the session itself is untouched
        Test_Assert_EqualBoolean True, PerfManager.HasActiveSession, _
            "The session survives a failed elapsed read"
        Test_Assert_EqualLong 5, CLng(PerfManager.ActiveMethodID), _
            "The backend binding survives a failed elapsed read"

'-------------------------------------------------------------------------------
' ASSERT RECOVERY
'-------------------------------------------------------------------------------
    'Assert the next read succeeds and clears the status
        Test_Assert_True (PerfManager.ElapsedSeconds > 0#), _
            "The next elapsed read succeeds normally"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus resets to OK on a successful read"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_FaultInject_QpcElapsedFailure_NonStrict" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_FaultInject_SystemTimeStartFailure()

'
'-------------------------------------------------------------------------------
'                  TEST FAULT INJECT SYSTEM TIME START FAILURE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a failed method-4 start read follows the same contract as a
'   failed QPC start read, in both strict and non-strict modes
'
' WHY THIS EXISTS
'   Backend 4 previously committed a start of zero on failure, after which a
'   successful end read produced an uptime-like value. The fallback policy must
'   be identical across backends so callers do not have to reason about which
'   clock they happened to select
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - STRICT MODE - ASSERT RAISE AND SESSION PRESERVATION
'     - NON-STRICT MODE - ASSERT FALLBACK TO METHOD 2
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualLong, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_FaultInject_SystemTimeStartFailure"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim T1Before        As Double                 'Start timestamp of the good session
    Dim Raised          As Boolean                'TRUE when the expected error was raised

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Fault injection: method-4 start failure"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance in strict mode
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = True

'-------------------------------------------------------------------------------
' STRICT MODE - ASSERT RAISE AND SESSION PRESERVATION
'-------------------------------------------------------------------------------
    'Establish a good method-4 session
        PerfManager.StartTimer 4
        T1Before = PerfManager.T1

    'Arm a single forced failure, then attempt a new session
        PerfManager.Test_ForceNextSystemTimeReadFailure

        Raised = False
        On Error Resume Next
        PerfManager.StartTimer 4
        If Err.Number <> 0 Then
            Raised = True
            Err.Clear
        End If
        On Error GoTo CleanFail

    'Assert the failed start capture was rejected
        Test_Assert_True Raised, _
            "A failed method-4 start read raises in strict mode"

    'Assert the previous session survived intact
        Test_Assert_EqualLong 4, CLng(PerfManager.ActiveMethodID), _
            "The previous method-4 binding is unchanged"
        Test_Assert_ApproxDouble PerfManager.T1, T1Before, 0.000000001, _
            "The previous start timestamp is unchanged"
        Test_Assert_EqualLong CLng(cPM_ReadSystemTimeFailed), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus reports a timeGetSystemTime failure"

'-------------------------------------------------------------------------------
' NON-STRICT MODE - ASSERT FALLBACK TO METHOD 2
'-------------------------------------------------------------------------------
    'Switch to non-strict and force another failure
        PerfManager.StrictMode = False
        PerfManager.Test_ForceNextSystemTimeReadFailure
        PerfManager.StartTimer 4

    'Assert the fallback policy matches the QPC path exactly
        Test_Assert_EqualLong 2, CLng(PerfManager.ActiveMethodID), _
            "Non-strict method-4 start failure binds method 2"
        Test_Assert_EqualLong CLng(cPM_ReadFallbackToMethod2), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus reports the fallback to method 2"
        Test_Assert_True (PerfManager.T1 > 0#), _
            "The committed start timestamp is a real method-2 reading"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_FaultInject_SystemTimeStartFailure" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_FaultInject_SystemTimeElapsedFailure_NoRollover()

'
'-------------------------------------------------------------------------------
'           TEST FAULT INJECT SYSTEM TIME ELAPSED FAILURE NO ROLLOVER
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a failed method-4 end read never enters rollover arithmetic
'
' WHY THIS EXISTS
'   This is the regression test for the release-blocking defect in issue #3.
'
'   The previous implementation returned 0 from a failed read, computed a
'   negative delta against the start timestamp, and then added the 32-bit
'   rollover period - converting a failure into an elapsed value of roughly
'   4 294 967 seconds that passed validation unchallenged
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ESTABLISH A GOOD MEASUREMENT
'     - FORCE THE NEXT SYSTEM TIME READ TO FAIL
'     - ASSERT NO ROLLOVER CORRECTION WAS APPLIED
'     - ASSERT THE FAILURE IS REPORTED AND THE CACHE SURVIVED
'     - ASSERT RECOVERY
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualLong,
'     Test_Assert_InRangeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_FaultInject_SystemTimeElapsedFailure_NoRollover"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim GoodET          As Double                 'Last good elapsed value
    Dim FailedRead      As Double                 'Value returned by the failed read
    Dim RolloverPeriod  As Double                 'The 32-bit rollover period in seconds

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Fault injection: method-4 elapsed failure, no rollover"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance in non-strict mode
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False
    'Resolve the value the defect used to produce
        RolloverPeriod = 4294967296# / 1000#

'-------------------------------------------------------------------------------
' ESTABLISH A GOOD MEASUREMENT
'-------------------------------------------------------------------------------
    'Take a real method-4 measurement and retain it
        PerfManager.StartTimer 4
        PerfManager.Pause 0.05, 1
        GoodET = PerfManager.ElapsedSeconds

    'Assert the baseline measurement is genuine
        Test_Assert_InRangeDouble 0#, 60#, GoodET, _
            "The baseline method-4 measurement is a real interval"

'-------------------------------------------------------------------------------
' FORCE THE NEXT SYSTEM TIME READ TO FAIL
'-------------------------------------------------------------------------------
    'Arm a single forced failure, then attempt an elapsed read
        PerfManager.Test_ForceNextSystemTimeReadFailure
        FailedRead = PerfManager.ElapsedSeconds

'-------------------------------------------------------------------------------
' ASSERT NO ROLLOVER CORRECTION WAS APPLIED
'-------------------------------------------------------------------------------
    'The defect produced approximately 4 294 967 seconds here
        Test_Assert_True (FailedRead < 1000#), _
            "A failed read is never inflated by rollover correction"

    'Assert the result is specifically not the rollover period
        Test_Assert_True (Abs(FailedRead - RolloverPeriod) > 1000#), _
            "The returned value is not the 32-bit rollover period"

    'Assert the failed read returns zero
        Test_Assert_ApproxDouble 0#, FailedRead, 0.000000001, _
            "A failed method-4 elapsed read returns 0 in non-strict mode"

'-------------------------------------------------------------------------------
' ASSERT THE FAILURE IS REPORTED AND THE CACHE SURVIVED
'-------------------------------------------------------------------------------
    'Assert the caller can tell this apart from a genuine zero measurement
        Test_Assert_EqualLong CLng(cPM_ReadSystemTimeFailed), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus reports a timeGetSystemTime failure"

    'Assert the last known good measurement was preserved
        Test_Assert_ApproxDouble PerfManager.ET, GoodET, 0.000000001, _
            "A failed read does not overwrite the cached ET"

'-------------------------------------------------------------------------------
' ASSERT RECOVERY
'-------------------------------------------------------------------------------
    'Assert the next read succeeds and stays within a sane range
        Test_Assert_InRangeDouble 0#, 60#, PerfManager.ElapsedSeconds, _
            "The next method-4 read succeeds and is sane"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus resets to OK on a successful read"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_FaultInject_SystemTimeElapsedFailure_NoRollover" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_FaultInject_CheckpointFailure()

'
'-------------------------------------------------------------------------------
'                     TEST FAULT INJECT CHECKPOINT FAILURE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a failed read during Checkpoint leaves the checkpoint count
'   and the last-checkpoint marker completely unchanged
'
' WHY THIS EXISTS
'   A failed measurement must not appear in a report, and it must not distort
'   the delta of the next successful checkpoint. Advancing the marker on a
'   failed read would silently shorten the following interval
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - CAPTURE TWO GOOD CHECKPOINTS
'     - FORCE THE NEXT READ TO FAIL DURING CHECKPOINT
'     - ASSERT THE FAILED CHECKPOINT WAS ABANDONED
'     - ASSERT THE MARKER WAS NOT ADVANCED
'     - ASSERT SESSION INTEGRITY
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong, Test_Assert_EqualString,
'     Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-10-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_FaultInject_CheckpointFailure"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Arr             As Variant                'Structured report export
    Dim CountBefore     As Long                   'Checkpoint count before the failure
    Dim DeltaAfter      As Double                 'Delta of the checkpoint after the failure

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Fault injection: checkpoint read failure"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance in non-strict mode
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' CAPTURE TWO GOOD CHECKPOINTS
'-------------------------------------------------------------------------------
    'Establish a session with two successful checkpoints
        PerfManager.StartTimer 5, False, "Fault run"
        PerfManager.Pause 0.03, 1
        PerfManager.Checkpoint "Phase 1"
        PerfManager.Pause 0.03, 1
        PerfManager.Checkpoint "Phase 2"

        CountBefore = PerfManager.CheckpointCount

    'Assert the baseline is what we expect
        Test_Assert_EqualLong 2, CountBefore, _
            "Two checkpoints were captured successfully"

'-------------------------------------------------------------------------------
' FORCE THE NEXT READ TO FAIL DURING CHECKPOINT
'-------------------------------------------------------------------------------
    'Allow time to pass, then arm a single forced failure
        PerfManager.Pause 0.03, 1
        PerfManager.Test_ForceNextQPCReadFailure
        PerfManager.Checkpoint "Phase 3 - should not be recorded"

'-------------------------------------------------------------------------------
' ASSERT THE FAILED CHECKPOINT WAS ABANDONED
'-------------------------------------------------------------------------------
    'Assert no row was appended
        Test_Assert_EqualLong PerfManager.CheckpointCount, CountBefore, _
            "A failed read appends no checkpoint row"

    'Assert the failure is reported
        Test_Assert_EqualLong CLng(cPM_ReadQpcFailed), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus reports the failed checkpoint read"

    'Assert the exported report is unchanged
        Arr = PerfManager.ReportAsArray
        Test_Assert_EqualLong UBound(Arr, 1), CountBefore + 1, _
            "The exported report still holds only the successful rows"

'-------------------------------------------------------------------------------
' ASSERT THE MARKER WAS NOT ADVANCED
'-------------------------------------------------------------------------------
    'Capture a successful checkpoint after the failure
        PerfManager.Checkpoint "Phase 4"

    'Assert it was recorded
        Test_Assert_EqualLong PerfManager.CheckpointCount, CountBefore + 1, _
            "A successful checkpoint after a failure is recorded"

    'Its delta must still include the pause before the failed Phase 3 capture,
    'because the failed capture must not have advanced the last-checkpoint marker
        Arr = PerfManager.ReportAsArray
        DeltaAfter = CDbl(Arr(UBound(Arr, 1), 7))

        Test_Assert_True (DeltaAfter >= 0.02), _
            "The delta still measures from the last successful checkpoint"

'-------------------------------------------------------------------------------
' ASSERT SESSION INTEGRITY
'-------------------------------------------------------------------------------
    'Assert the session and its label survived the failed capture
        Test_Assert_EqualBoolean True, PerfManager.HasActiveSession, _
            "The session survives a failed checkpoint read"
        Test_Assert_EqualString "Fault run", PerfManager.RunLabel, _
            "The run label survives a failed checkpoint read"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_FaultInject_CheckpointFailure" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_TW_Calculation_BaselineValidity()

'
'-------------------------------------------------------------------------------
'                     TEST TW CALCULATION BASELINE VALIDITY
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a normal workbook host captures a real Calculation baseline
'   and applies suppression to it
'
' WHY THIS EXISTS
'   The exemption paths only mean something if the ordinary path still works.
'   This case pins the baseline behaviour so the lifecycle cases that follow
'   have something to be measured against
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - SUPPRESS AND RESTORE
'     - ASSERT THE ORDINARY PATH IS UNAFFECTED
'   At CleanExit it resets and releases PerfManager and ends every shared TW
'   session on a best-effort basis (On Error Resume Next), then calls
'   Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_EndAllSessions
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_TW_Calculation_BaselineValidity"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim CalcBefore      As XlCalculation          'Calculation before suppression
    Dim CalcDuring      As XlCalculation          'Calculation while suppressed
    Dim CalcAfter       As XlCalculation          'Calculation after restore

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "TW Calculation baseline validity"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Force a clean shared baseline before the case begins
        PM_TW_EndAllSessions
    'Record the real Calculation baseline
        CalcBefore = Application.Calculation

'-------------------------------------------------------------------------------
' SUPPRESS AND RESTORE
'-------------------------------------------------------------------------------
    'Begin a strict scope that includes Calculation suppression
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = True
        PerfManager.TW_Turn_OFF

        CalcDuring = Application.Calculation

    'End the scope and read the restored state
        PerfManager.TW_Turn_ON
        CalcAfter = Application.Calculation

'-------------------------------------------------------------------------------
' ASSERT THE ORDINARY PATH IS UNAFFECTED
'-------------------------------------------------------------------------------
    'Assert suppression was actually applied
        Test_Assert_EqualLong CLng(xlCalculationManual), CLng(CalcDuring), _
            "Calculation is suppressed to manual while the scope is active"

    'Assert the real baseline was restored, not a synthetic one
        Test_Assert_EqualLong CLng(CalcBefore), CLng(CalcAfter), _
            "The captured Calculation baseline is restored exactly"

    'Assert no exemption was reported on a healthy host
        Test_Assert_EqualBoolean False, PerfManager.TW_CalculationExempted, _
            "Calculation is not exempted when a workbook is open"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release the instance and force a clean shared baseline
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        PM_TW_EndAllSessions
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_TW_Calculation_BaselineValidity" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_TW_Calculation_ExemptedRequest()

'
'-------------------------------------------------------------------------------
'                     TEST TW CALCULATION EXEMPTED REQUEST
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that exempting Calculation leaves the host setting untouched and
'   reports no exemption condition
'
' WHY THIS EXISTS
'   TW_CalculationExempted must mean "control was wanted but could not be
'   honoured", not "control was never wanted". Conflating the two would make the
'   property useless as a health signal
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - SUPPRESS EVERYTHING EXCEPT CALCULATION
'     - ASSERT THE HOST SETTING IS UNTOUCHED
'     - ASSERT A DELIBERATE EXEMPTION IS NOT A FAILURE SIGNAL
'     - ASSERT CLEAN RESTORE
'   At CleanExit it resets and releases PerfManager and ends every shared TW
'   session on a best-effort basis (On Error Resume Next), then calls
'   Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_EndAllSessions
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_TW_Calculation_ExemptedRequest"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim CalcBefore      As XlCalculation          'Calculation before suppression
    Dim CalcDuring      As XlCalculation          'Calculation while suppressed

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "TW Calculation exempted by request"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Force a clean shared baseline before the case begins
        PM_TW_EndAllSessions
    'Record the real Calculation baseline
        CalcBefore = Application.Calculation

'-------------------------------------------------------------------------------
' SUPPRESS EVERYTHING EXCEPT CALCULATION
'-------------------------------------------------------------------------------
    'Begin a scope that deliberately exempts Calculation
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = True
        PerfManager.TW_Turn_OFF Except:=TW_Enum.Calculation

        CalcDuring = Application.Calculation

'-------------------------------------------------------------------------------
' ASSERT THE HOST SETTING IS UNTOUCHED
'-------------------------------------------------------------------------------
    'Assert an exempted flag is left exactly as it was
        Test_Assert_EqualLong CLng(CalcBefore), CLng(CalcDuring), _
            "An exempted Calculation flag is left untouched"

'-------------------------------------------------------------------------------
' ASSERT A DELIBERATE EXEMPTION IS NOT A FAILURE SIGNAL
'-------------------------------------------------------------------------------
    'Assert the health signal stays clear when control was never wanted
        Test_Assert_EqualBoolean False, PerfManager.TW_CalculationExempted, _
            "Choosing to exempt Calculation is not reported as unhonoured"

    'Assert other flags were still suppressed
        Test_Assert_EqualBoolean False, Application.ScreenUpdating, _
            "Non-exempted flags are still suppressed"

'-------------------------------------------------------------------------------
' ASSERT CLEAN RESTORE
'-------------------------------------------------------------------------------
    'End the scope and confirm Calculation is still the original value
        PerfManager.TW_Turn_ON
        Test_Assert_EqualLong CLng(CalcBefore), CLng(Application.Calculation), _
            "Calculation is unchanged after an exempted scope ends"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release the instance and force a clean shared baseline
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        PM_TW_EndAllSessions
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_TW_Calculation_ExemptedRequest" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_TW_Calculation_OverlappingScopes()

'
'-------------------------------------------------------------------------------
'                    TEST TW CALCULATION OVERLAPPING SCOPES
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that Calculation follows the aggregate mask across overlapping
'   instances and is restored exactly once
'
' WHY THIS EXISTS
'   Calculation is one of two supported flags with a non-Boolean baseline
'   (Cursor is the other) and the only one whose baseline depends on an open
'   workbook, so it is the one most likely to be mishandled when the effective
'   state is recomputed after a partial release
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - A EXEMPTS CALCULATION
'     - B JOINS AND REQUESTS CALCULATION SUPPRESSION
'     - B RELEASES, A REMAINS
'     - A RELEASES
'   At CleanExit it resets and releases PerfManagerA and PerfManagerB and ends
'   every shared TW session on a best-effort basis (On Error Resume Next), then
'   calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_ActiveCount, PM_TW_EndAllSessions
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-10-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_TW_Calculation_OverlappingScopes"

    Dim PerfManagerA    As cPerformanceManager    'Instance exempting Calculation
    Dim PerfManagerB    As cPerformanceManager    'Instance suppressing everything
    Dim CalcBefore      As XlCalculation          'Calculation before any scope
    Dim CalcAfterA      As XlCalculation          'Calculation after A alone
    Dim CalcAfterB      As XlCalculation          'Calculation after B joins
    Dim CalcAfterBEnds  As XlCalculation          'Calculation after B releases
    Dim CalcFinal       As XlCalculation          'Calculation after both release

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "TW Calculation across overlapping scopes"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Force a clean shared baseline before the case begins
        PM_TW_EndAllSessions
    'Record the real Calculation baseline
        CalcBefore = Application.Calculation

'-------------------------------------------------------------------------------
' A EXEMPTS CALCULATION
'-------------------------------------------------------------------------------
    'A wants everything suppressed except Calculation
        Set PerfManagerA = New cPerformanceManager
        PerfManagerA.TW_Turn_OFF Except:=TW_Enum.Calculation
        CalcAfterA = Application.Calculation

    'Assert Calculation is untouched while only A is active
        Test_Assert_EqualLong CLng(CalcBefore), CLng(CalcAfterA), _
            "Calculation is untouched while only the exempting instance is active"

'-------------------------------------------------------------------------------
' B JOINS AND REQUESTS CALCULATION SUPPRESSION
'-------------------------------------------------------------------------------
    'B wants everything suppressed, including Calculation
        Set PerfManagerB = New cPerformanceManager
        PerfManagerB.TW_Turn_OFF
        CalcAfterB = Application.Calculation

    'Assert the aggregate mask now includes Calculation
        Test_Assert_EqualLong CLng(xlCalculationManual), CLng(CalcAfterB), _
            "Calculation is suppressed once any active instance requests it"

'-------------------------------------------------------------------------------
' B RELEASES, A REMAINS
'-------------------------------------------------------------------------------
    'Removing B should restore Calculation while leaving A's scope intact
        PerfManagerB.TW_Turn_ON
        CalcAfterBEnds = Application.Calculation

    'Assert the real baseline came back, not a synthetic value
        Test_Assert_EqualLong CLng(CalcBefore), CLng(CalcAfterBEnds), _
            "Calculation returns to the captured baseline when the requester leaves"

    'Assert A is still holding the shared scope
        Test_Assert_EqualLong 1, PM_TW_ActiveCount(), _
            "The exempting instance still holds the shared scope"

'-------------------------------------------------------------------------------
' A RELEASES
'-------------------------------------------------------------------------------
    'The final release restores everything exactly once
        PerfManagerA.TW_Turn_ON
        CalcFinal = Application.Calculation

    'Assert the baseline survived the whole sequence
        Test_Assert_EqualLong CLng(CalcBefore), CLng(CalcFinal), _
            "Calculation is correct after the final release"
        Test_Assert_EqualLong 0, PM_TW_ActiveCount(), _
            "No shared session remains"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release both instances and force a clean shared baseline
        On Error Resume Next
        If Not PerfManagerA Is Nothing Then
            PerfManagerA.ResetEnvironment
            Set PerfManagerA = Nothing
        End If
        If Not PerfManagerB Is Nothing Then
            PerfManagerB.ResetEnvironment
            Set PerfManagerB = Nothing
        End If
        PM_TW_EndAllSessions
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_TW_Calculation_OverlappingScopes" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_TW_Calculation_NoSyntheticBaseline()

'
'-------------------------------------------------------------------------------
'                   TEST TW CALCULATION NO SYNTHETIC BASELINE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a scope which never captured a real Calculation baseline can
'   never write one, and that repeated scopes do not corrupt the host setting
'
' WHY THIS EXISTS
'   This is the regression test for issue #4.
'
'   The previous implementation stored xlCalculationAutomatic when no baseline
'   could be read, making "unknown" indistinguishable from "Automatic". A later
'   apply could then write that synthetic value over a real workbook's setting
'
'   A regression suite cannot close every workbook, so this case proves the
'   invariant that is testable in-process: a non-Automatic host setting survives
'   repeated suppression scopes intact, which a synthetic Automatic baseline
'   would silently destroy
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ESTABLISH A NON-AUTOMATIC BASELINE
'     - RUN REPEATED SUPPRESSION SCOPES
'     - ASSERT THE REAL BASELINE SURVIVED
'     - ASSERT NO EXEMPTION WAS REPORTED
'   At CleanExit it resets and releases PerfManager, ends every shared TW
'   session and restores Application.Calculation on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_EndAllSessions
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong, Test_Assert_True
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_TW_Calculation_NoSyntheticBaseline"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim CalcOriginal    As XlCalculation          'The caller's original setting
    Dim LoopIndex       As Long                   'Loop index
    Dim Survived        As Boolean                'TRUE while the setting is preserved

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "TW Calculation never writes a synthetic baseline"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Force a clean shared baseline before the case begins
        PM_TW_EndAllSessions
    'Record the caller's setting so it can be restored on exit
        CalcOriginal = Application.Calculation
    'Seed the survival flag
        Survived = True

'-------------------------------------------------------------------------------
' ESTABLISH A NON-AUTOMATIC BASELINE
'-------------------------------------------------------------------------------
    'Semi-automatic is distinguishable from both Manual and Automatic, so a
    'synthetic Automatic baseline would be immediately visible
        Application.Calculation = xlSemiautomatic

'-------------------------------------------------------------------------------
' RUN REPEATED SUPPRESSION SCOPES
'-------------------------------------------------------------------------------
    'Each scope must capture, suppress, and restore the real baseline
        For LoopIndex = 1 To 5
            Set PerfManager = New cPerformanceManager
            PerfManager.TW_Turn_OFF

        'Assert suppression was applied within the scope
            If Application.Calculation <> xlCalculationManual Then Survived = False

            PerfManager.TW_Turn_ON
            Set PerfManager = Nothing

        'Assert the real baseline came back, not xlCalculationAutomatic
            If Application.Calculation <> xlSemiautomatic Then Survived = False
        Next LoopIndex

'-------------------------------------------------------------------------------
' ASSERT THE REAL BASELINE SURVIVED
'-------------------------------------------------------------------------------
    'Assert no scope substituted a synthetic Automatic baseline
        Test_Assert_True Survived, _
            "A non-Automatic baseline survives repeated suppression scopes"

    'Assert the final state is the real baseline
        Test_Assert_EqualLong CLng(xlSemiautomatic), CLng(Application.Calculation), _
            "The captured baseline is restored, not a synthetic Automatic"

'-------------------------------------------------------------------------------
' ASSERT NO EXEMPTION WAS REPORTED
'-------------------------------------------------------------------------------
    'Assert a healthy host never reports an exemption
        Set PerfManager = New cPerformanceManager
        PerfManager.TW_Turn_OFF
        Test_Assert_EqualBoolean False, PerfManager.TW_CalculationExempted, _
            "No exemption is reported while a workbook is open"
        PerfManager.TW_Turn_ON

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release the instance and force a clean shared baseline
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        PM_TW_EndAllSessions
    'Restore the caller's original setting
        Application.Calculation = CalcOriginal
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_TW_Calculation_NoSyntheticBaseline" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_TW_Calculation_StickyExemption()

'
'-------------------------------------------------------------------------------
'                     TEST TW CALCULATION STICKY EXEMPTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that once a scope records a Calculation exemption, no later begin,
'   update, end or final teardown in that scope writes or restores Calculation,
'   even after a workbook becomes available again
'
' WHY THIS EXISTS
'   This is the regression test for issue #33.
'
'   The apply guard previously checked only for a valid baseline and an open
'   workbook. A scope that captured a real baseline, lost its workbook and
'   recorded an exemption would, once a workbook reappeared, force Manual on
'   the next recomputation and restore the stale baseline at teardown
'
'   A regression suite cannot close every workbook, so the workbook-less
'   transition is driven through PM_TW_Test_SimulateNoWorkbook. The exemption
'   itself is recorded by the production apply path, not set directly
'
'   Both participants run non-strict. In strict mode the second begin would
'   raise ERR_TW_CALCULATION_UNAVAILABLE before the sticky assertions run
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - BEGIN A SCOPE WITH A REAL BASELINE
'     - RECORD THE EXEMPTION ON A WORKBOOK-LESS HOST
'     - A WORKBOOK BECOMES AVAILABLE AGAIN
'     - FINAL TEARDOWN
'     - A FRESH SCOPE IS HEALTHY AGAIN
'   At CleanExit it switches PM_TW_Test_SimulateNoWorkbook off, resets and
'   releases PerfManagerC, PerfManagerB and PerfManagerA, ends every shared TW
'   session and restores Application.Calculation on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_ActiveCount, PM_TW_CalculationExempted,
'     PM_TW_EndAllSessions, PM_TW_Test_SimulateNoWorkbook
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-10-07
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_TW_Calculation_StickyExemption"

    Dim PerfManagerA    As cPerformanceManager    'Scope owner with a real baseline
    Dim PerfManagerB    As cPerformanceManager    'Joins while no workbook is open
    Dim PerfManagerC    As cPerformanceManager    'Fresh scope after teardown
    Dim CalcOriginal    As XlCalculation          'The caller's original setting

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "TW Calculation exemption is sticky across the workbook lifecycle"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Force a clean shared baseline before the case begins
        PM_TW_EndAllSessions
    'Record the caller's setting so it can be restored on exit
        CalcOriginal = Application.Calculation
    'Automatic is the baseline the scope captures; Semi-automatic is the later
    'host value that a stale write or restore would overwrite
        Application.Calculation = xlCalculationAutomatic

'-------------------------------------------------------------------------------
' BEGIN A SCOPE WITH A REAL BASELINE
'-------------------------------------------------------------------------------
    'A captures Automatic and forces Manual while a workbook is open
        Set PerfManagerA = New cPerformanceManager
        PerfManagerA.StrictMode = False
        PerfManagerA.TW_Turn_OFF

        Test_Assert_EqualLong CLng(xlCalculationManual), CLng(Application.Calculation), _
            "Calculation is suppressed while a workbook is open"
        Test_Assert_EqualBoolean False, PerfManagerA.TW_CalculationExempted, _
            "No exemption before the workbook disappears"

'-------------------------------------------------------------------------------
' RECORD THE EXEMPTION ON A WORKBOOK-LESS HOST
'-------------------------------------------------------------------------------
    'B joins while no workbook is available; the apply path records the exemption
        PM_TW_Test_SimulateNoWorkbook True
        Set PerfManagerB = New cPerformanceManager
        PerfManagerB.StrictMode = False
        PerfManagerB.TW_Turn_OFF

        Test_Assert_EqualBoolean True, PerfManagerB.TW_CalculationExempted, _
            "The workbook-less apply records the exemption"
        Test_Assert_EqualLong CLng(xlCalculationManual), CLng(Application.Calculation), _
            "Recording the exemption does not touch Calculation"

'-------------------------------------------------------------------------------
' A WORKBOOK BECOMES AVAILABLE AGAIN
'-------------------------------------------------------------------------------
    'Return the probe to the live workbook count and change the host value
        PM_TW_Test_SimulateNoWorkbook False
        Application.Calculation = xlSemiautomatic

    'A later update must not reactivate Calculation management
        PerfManagerA.TW_Turn_OFF
        Test_Assert_EqualLong CLng(xlSemiautomatic), CLng(Application.Calculation), _
            "A later update does not force Manual after the exemption"

    'A later end with participants remaining must not reapply Manual
        PerfManagerB.TW_Turn_ON
        Test_Assert_EqualLong CLng(xlSemiautomatic), CLng(Application.Calculation), _
            "A later end does not reactivate Calculation"
        Test_Assert_EqualBoolean True, PerfManagerA.TW_CalculationExempted, _
            "The exemption persists for the rest of the scope"

'-------------------------------------------------------------------------------
' FINAL TEARDOWN
'-------------------------------------------------------------------------------
    'Final teardown must not restore the stale Automatic baseline
        PerfManagerA.TW_Turn_ON
        Test_Assert_EqualLong CLng(xlSemiautomatic), CLng(Application.Calculation), _
            "Final teardown does not restore a stale baseline"
        Test_Assert_EqualLong 0, PM_TW_ActiveCount(), _
            "No shared session remains after teardown"
        Test_Assert_EqualBoolean False, PM_TW_CalculationExempted(), _
            "Final teardown clears the exemption"

'-------------------------------------------------------------------------------
' A FRESH SCOPE IS HEALTHY AGAIN
'-------------------------------------------------------------------------------
    'Teardown cleared the exemption and baseline, so a new scope captures and
    'restores the current host value normally
        Set PerfManagerC = New cPerformanceManager
        PerfManagerC.StrictMode = False
        PerfManagerC.TW_Turn_OFF
        Test_Assert_EqualLong CLng(xlCalculationManual), CLng(Application.Calculation), _
            "A fresh scope suppresses Calculation again"
        PerfManagerC.TW_Turn_ON
        Test_Assert_EqualLong CLng(xlSemiautomatic), CLng(Application.Calculation), _
            "A fresh scope restores its own captured baseline"
        Test_Assert_EqualBoolean False, PM_TW_CalculationExempted(), _
            "A fresh scope on a live host reports no exemption"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Disarm the seam, release the instances and force a clean shared baseline
        On Error Resume Next
        PM_TW_Test_SimulateNoWorkbook False
        If Not PerfManagerC Is Nothing Then
            PerfManagerC.ResetEnvironment
            Set PerfManagerC = Nothing
        End If
        If Not PerfManagerB Is Nothing Then
            PerfManagerB.ResetEnvironment
            Set PerfManagerB = Nothing
        End If
        If Not PerfManagerA Is Nothing Then
            PerfManagerA.ResetEnvironment
            Set PerfManagerA = Nothing
        End If
        PM_TW_EndAllSessions
    'Restore the caller's original setting
        Application.Calculation = CalcOriginal
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_TW_Calculation_StickyExemption" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_TW_UpdateFailure_RollbackPreservesOriginalError()

'
'-------------------------------------------------------------------------------
'           TEST TW UPDATE FAILURE ROLLBACK PRESERVES ORIGINAL ERROR
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves that an update apply failure rolls registration and Application state
'   back while re-raising the exact original failure
'
' WHY THIS EXISTS
'   PM_TW_BeginSession promises best-effort rollback without masking the error
'   that triggered it. The deterministic seam fails after ScreenUpdating has
'   already changed, so this case verifies both bookkeeping and state repair.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ESTABLISH THE PREVIOUS EFFECTIVE STATE
'     - FORCE AN UPDATE FAILURE AFTER SCREENUPDATING HAS CHANGED
'     - ASSERT ORIGINAL ERROR AND ROLLBACK
'     - PROVE NORMAL TEARDOWN STILL WORKS
'   At CleanExit it disarms PM_TW_Test_FailNextApply, ends every shared TW
'   session and restores Application.ScreenUpdating on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_ActiveCount, PM_TW_BeginSession,
'     PM_TW_EndAllSessions, PM_TW_EndSession, PM_TW_IsInstanceActive,
'     PM_TW_NewInstanceKey, PM_TW_Test_FailNextApply
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong, Test_Assert_EqualString
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME    As String = "M_cPM_Test.Test_TW_UpdateFailure_RollbackPreservesOriginalError"

    Const ForcedNumber      As Long = vbObjectError + 2991
    Const ForcedSource      As String = "M_cPM_TimeWasters.Test.Update"
    Const ForcedDescription As String = "Forced update apply failure"

    Dim InstanceKey        As String
    Dim ScreenOriginal     As Boolean
    Dim ExceptAllButScreen As Long
    Dim ExceptAll          As Long
    Dim SeenNumber         As Long
    Dim SeenSource         As String
    Dim SeenDescription    As String

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        Case_Begin "TW update rollback preserves original error"
        On Error GoTo CleanFail

        ScreenOriginal = Application.ScreenUpdating
        PM_TW_EndAllSessions
        Application.ScreenUpdating = True

        ExceptAllButScreen = TW_Enum.EnableEvents Or TW_Enum.DisplayAlerts Or _
            TW_Enum.Calculation Or TW_Enum.Cursor
        ExceptAll = ExceptAllButScreen Or TW_Enum.ScreenUpdating
        InstanceKey = PM_TW_NewInstanceKey()

'-------------------------------------------------------------------------------
' ESTABLISH THE PREVIOUS EFFECTIVE STATE
'-------------------------------------------------------------------------------
        PM_TW_BeginSession InstanceKey, ExceptAllButScreen, False
        Test_Assert_EqualBoolean False, Application.ScreenUpdating, _
            "Initial session suppresses ScreenUpdating"
        Test_Assert_EqualLong 1, PM_TW_ActiveCount(), _
            "Initial registration is active"

'-------------------------------------------------------------------------------
' FORCE AN UPDATE FAILURE AFTER SCREENUPDATING HAS CHANGED
'-------------------------------------------------------------------------------
        PM_TW_Test_FailNextApply ForcedNumber, ForcedSource, ForcedDescription

        On Error Resume Next
        PM_TW_BeginSession InstanceKey, ExceptAll, False
        SeenNumber = Err.Number
        SeenSource = Err.Source
        SeenDescription = Err.Description
        Err.Clear
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' ASSERT ORIGINAL ERROR AND ROLLBACK
'-------------------------------------------------------------------------------
        Test_Assert_EqualLong ForcedNumber, SeenNumber, _
            "Update re-raises the original apply error number"
        Test_Assert_EqualString ForcedSource, SeenSource, _
            "Update preserves the original apply error source"
        Test_Assert_EqualString ForcedDescription, SeenDescription, _
            "Update preserves the original apply error description"
        Test_Assert_EqualLong 1, PM_TW_ActiveCount(), _
            "Failed update keeps the previous registration"
        Test_Assert_EqualBoolean True, PM_TW_IsInstanceActive(InstanceKey), _
            "Failed update leaves the instance registered"
        Test_Assert_EqualBoolean False, Application.ScreenUpdating, _
            "Rollback reapplies the previous ScreenUpdating state"

'-------------------------------------------------------------------------------
' PROVE NORMAL TEARDOWN STILL WORKS
'-------------------------------------------------------------------------------
        PM_TW_EndSession InstanceKey
        Test_Assert_EqualLong 0, PM_TW_ActiveCount(), _
            "Successful teardown clears the registration"
        Test_Assert_EqualBoolean True, Application.ScreenUpdating, _
            "Successful teardown restores the captured baseline"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
        On Error Resume Next
        PM_TW_Test_FailNextApply 0
        PM_TW_EndAllSessions
        Application.ScreenUpdating = ScreenOriginal
        On Error GoTo 0

        Case_Finalize
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
        RecordUnexpectedError "Test_TW_UpdateFailure_RollbackPreservesOriginalError" ' style-ignore: ErrorCapture
        Resume CleanExit

End Sub

Private Sub Test_TW_EndRestoreFailure_IsRecoverable()

'
'-------------------------------------------------------------------------------
'                  TEST TW END RESTORE FAILURE IS RECOVERABLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves that a failed final baseline restore reinstates session bookkeeping
'   and that a later ordinary end can complete cleanly
'
' WHY THIS EXISTS
'   PM_TW_EndSession removes the registration before the final restore. A restore
'   error must put that registration back and reapply the prior effective state;
'   otherwise the caller has no recoverable ownership record.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ESTABLISH AN ACTIVE SESSION
'     - FORCE A FINAL RESTORE FAILURE
'     - PROVE A RETRIED END COMPLETES
'     - ASSERT ORIGINAL ERROR AND RECOVERED BOOKKEEPING
'   At CleanExit it disarms PM_TW_Test_FailNextApply, ends every shared TW
'   session and restores Application.ScreenUpdating on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_ActiveCount, PM_TW_BeginSession,
'     PM_TW_EndAllSessions, PM_TW_EndSession, PM_TW_IsInstanceActive,
'     PM_TW_NewInstanceKey, PM_TW_Test_FailNextApply
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong, Test_Assert_EqualString
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME    As String = "M_cPM_Test.Test_TW_EndRestoreFailure_IsRecoverable"

    Const ForcedNumber      As Long = vbObjectError + 2992
    Const ForcedSource      As String = "M_cPM_TimeWasters.Test.End"
    Const ForcedDescription As String = "Forced final restore failure"

    Dim InstanceKey        As String
    Dim ScreenOriginal     As Boolean
    Dim ExceptAllButScreen As Long
    Dim SeenNumber         As Long
    Dim SeenSource         As String
    Dim SeenDescription    As String

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        Case_Begin "TW end restore failure leaves recoverable bookkeeping"
        On Error GoTo CleanFail

        ScreenOriginal = Application.ScreenUpdating
        PM_TW_EndAllSessions
        Application.ScreenUpdating = True

        ExceptAllButScreen = TW_Enum.EnableEvents Or TW_Enum.DisplayAlerts Or _
            TW_Enum.Calculation Or TW_Enum.Cursor
        InstanceKey = PM_TW_NewInstanceKey()

'-------------------------------------------------------------------------------
' ESTABLISH AN ACTIVE SESSION
'-------------------------------------------------------------------------------
        PM_TW_BeginSession InstanceKey, ExceptAllButScreen, False

'-------------------------------------------------------------------------------
' FORCE A FINAL RESTORE FAILURE
'-------------------------------------------------------------------------------
        PM_TW_Test_FailNextApply ForcedNumber, ForcedSource, ForcedDescription

        On Error Resume Next

'-------------------------------------------------------------------------------
' PROVE A RETRIED END COMPLETES
'-------------------------------------------------------------------------------
        PM_TW_EndSession InstanceKey
        SeenNumber = Err.Number
        SeenSource = Err.Source
        SeenDescription = Err.Description
        Err.Clear
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' ASSERT ORIGINAL ERROR AND RECOVERED BOOKKEEPING
'-------------------------------------------------------------------------------
        Test_Assert_EqualLong ForcedNumber, SeenNumber, _
            "End re-raises the original restore error number"
        Test_Assert_EqualString ForcedSource, SeenSource, _
            "End preserves the original restore error source"
        Test_Assert_EqualString ForcedDescription, SeenDescription, _
            "End preserves the original restore error description"
        Test_Assert_EqualLong 1, PM_TW_ActiveCount(), _
            "Failed final restore reinstates the session"
        Test_Assert_EqualBoolean True, PM_TW_IsInstanceActive(InstanceKey), _
            "Failed final restore keeps ownership recoverable"
        Test_Assert_EqualBoolean False, Application.ScreenUpdating, _
            "Failed final restore reapplies the active state"

        PM_TW_EndSession InstanceKey

        Test_Assert_EqualLong 0, PM_TW_ActiveCount(), _
            "Retrying EndSession clears the recovered registration"
        Test_Assert_EqualBoolean True, Application.ScreenUpdating, _
            "Retrying EndSession restores the baseline"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
        On Error Resume Next
        PM_TW_Test_FailNextApply 0
        PM_TW_EndAllSessions
        Application.ScreenUpdating = ScreenOriginal
        On Error GoTo 0

        Case_Finalize
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
        RecordUnexpectedError "Test_TW_EndRestoreFailure_IsRecoverable" ' style-ignore: ErrorCapture
        Resume CleanExit

End Sub

Private Sub Test_TW_EndAllSessions_EmergencyRecovery()

'
'-------------------------------------------------------------------------------
'                   TEST TW ENDALLSESSIONS EMERGENCY RECOVERY
'-------------------------------------------------------------------------------
' PURPOSE
'   Proves that PM_TW_EndAllSessions can recover the shared manager after a
'   normal final teardown fails and rolls its registration back
'
' WHY THIS EXISTS
'   PM_TW_EndAllSessions is the recovery path when a normal teardown has
'   failed. The case forces such a failure, checks that the session is still
'   registered, and then checks that PM_TW_EndAllSessions clears every
'   registration and the Calculation exemption bookkeeping and restores the
'   captured baseline
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ESTABLISH AN ACTIVE SESSION
'     - FORCE A FAILED NORMAL TEARDOWN
'     - ASSERT THE RECOVERABLE FAILURE
'     - RECOVER WITH ENDALLSESSIONS
'   At CleanExit it disarms PM_TW_Test_FailNextApply, ends every shared TW
'   session and restores Application.ScreenUpdating on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_ActiveCount, PM_TW_BeginSession,
'     PM_TW_CalculationExempted, PM_TW_EndAllSessions, PM_TW_EndSession,
'     PM_TW_IsInstanceActive, PM_TW_NewInstanceKey, PM_TW_Test_FailNextApply
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME    As String = "M_cPM_Test.Test_TW_EndAllSessions_EmergencyRecovery"

    Const ForcedNumber As Long = vbObjectError + 2993

    Dim InstanceKey        As String
    Dim ScreenOriginal     As Boolean
    Dim ExceptAllButScreen As Long
    Dim SeenNumber         As Long

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        Case_Begin "TW EndAllSessions emergency recovery"
        On Error GoTo CleanFail

        ScreenOriginal = Application.ScreenUpdating
        PM_TW_EndAllSessions
        Application.ScreenUpdating = True

        ExceptAllButScreen = TW_Enum.EnableEvents Or TW_Enum.DisplayAlerts Or _
            TW_Enum.Calculation Or TW_Enum.Cursor
        InstanceKey = PM_TW_NewInstanceKey()

'-------------------------------------------------------------------------------
' ESTABLISH AN ACTIVE SESSION
'-------------------------------------------------------------------------------
        PM_TW_BeginSession InstanceKey, ExceptAllButScreen, False

'-------------------------------------------------------------------------------
' FORCE A FAILED NORMAL TEARDOWN
'-------------------------------------------------------------------------------
        PM_TW_Test_FailNextApply ForcedNumber, _
            "M_cPM_TimeWasters.Test.Recovery", _
            "Forced teardown failure before emergency recovery"

        On Error Resume Next
        PM_TW_EndSession InstanceKey
        SeenNumber = Err.Number
        Err.Clear
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' ASSERT THE RECOVERABLE FAILURE
'-------------------------------------------------------------------------------
        Test_Assert_EqualLong ForcedNumber, SeenNumber, _
            "The setup failure occurred before emergency recovery"
        Test_Assert_EqualLong 1, PM_TW_ActiveCount(), _
            "Failed normal teardown leaves a recoverable session"

'-------------------------------------------------------------------------------
' RECOVER WITH ENDALLSESSIONS
'-------------------------------------------------------------------------------
        PM_TW_EndAllSessions

        Test_Assert_EqualLong 0, PM_TW_ActiveCount(), _
            "EndAllSessions clears all shared registrations"
        Test_Assert_EqualBoolean False, PM_TW_IsInstanceActive(InstanceKey), _
            "EndAllSessions removes the failed session owner"
        Test_Assert_EqualBoolean True, Application.ScreenUpdating, _
            "EndAllSessions restores the captured baseline"
        Test_Assert_EqualBoolean False, PM_TW_CalculationExempted(), _
            "EndAllSessions clears Calculation exemption bookkeeping"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
        On Error Resume Next
        PM_TW_Test_FailNextApply 0
        PM_TW_EndAllSessions
        Application.ScreenUpdating = ScreenOriginal
        On Error GoTo 0

        Case_Finalize
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
        RecordUnexpectedError "Test_TW_EndAllSessions_EmergencyRecovery" ' style-ignore: ErrorCapture
        Resume CleanExit

End Sub

Private Sub Test_TW_Calculation_ZeroWorkbookLifecycleMatrix()

'
'-------------------------------------------------------------------------------
'              TEST TW CALCULATION ZERO-WORKBOOK LIFECYCLE MATRIX
'-------------------------------------------------------------------------------
' PURPOSE
'   Repeats the deterministic zero-workbook begin -> workbook appears ->
'   workbook disappears before final teardown lifecycle twice
'
' WHY THIS EXISTS
'   The suite itself must remain hosted in a workbook, so it cannot literally
'   close every workbook and continue executing. PM_TW_Test_SimulateNoWorkbook
'   drives the manager's workbook-availability decision without claiming a real
'   zero-workbook Excel execution. Repeating the full sequence proves that the
'   seam and shared bookkeeping reset cleanly between scopes.
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - REPEAT THE ZERO-WORKBOOK LIFECYCLE
'   At CleanExit it switches PM_TW_Test_SimulateNoWorkbook off, ends every
'   shared TW session and restores Application.Calculation on a best-effort
'   basis (On Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_ActiveCount, PM_TW_BeginSession,
'     PM_TW_CalculationExempted, PM_TW_EndAllSessions, PM_TW_EndSession,
'     PM_TW_NewInstanceKey, PM_TW_Test_SimulateNoWorkbook
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualBoolean, Test_Assert_EqualLong
'   - Excel Application object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME        As String = "M_cPM_Test.Test_TW_Calculation_ZeroWorkbookLifecycleMatrix"

    Dim InstanceKey        As String
    Dim CalcOriginal       As XlCalculation
    Dim ExceptNonCalc      As Long
    Dim Iteration          As Long

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        Case_Begin "TW Calculation zero-workbook lifecycle matrix"
        On Error GoTo CleanFail

        PM_TW_EndAllSessions
        CalcOriginal = Application.Calculation
        ExceptNonCalc = TW_Enum.ScreenUpdating Or TW_Enum.EnableEvents Or _
            TW_Enum.DisplayAlerts Or TW_Enum.Cursor

'-------------------------------------------------------------------------------
' REPEAT THE ZERO-WORKBOOK LIFECYCLE
'-------------------------------------------------------------------------------
        For Iteration = 1 To 2
            Application.Calculation = xlSemiautomatic

        '----------------------------------------------------------------------
        ' ZERO-WORKBOOK BEGIN
        '----------------------------------------------------------------------
            PM_TW_Test_SimulateNoWorkbook True
            InstanceKey = PM_TW_NewInstanceKey()
            PM_TW_BeginSession InstanceKey, ExceptNonCalc, False

            Test_Assert_EqualLong 1, PM_TW_ActiveCount(), _
                "Zero-workbook begin registers one scope, pass " & CStr(Iteration)
            Test_Assert_EqualBoolean True, PM_TW_CalculationExempted(), _
                "Zero-workbook begin records Calculation exemption, pass " & CStr(Iteration)
            Test_Assert_EqualLong CLng(xlSemiautomatic), CLng(Application.Calculation), _
                "Zero-workbook begin does not write Calculation, pass " & CStr(Iteration)

        '----------------------------------------------------------------------
        ' A WORKBOOK APPEARS DURING THE SCOPE
        '----------------------------------------------------------------------
            PM_TW_Test_SimulateNoWorkbook False
            PM_TW_BeginSession InstanceKey, ExceptNonCalc, False

            Test_Assert_EqualBoolean True, PM_TW_CalculationExempted(), _
                "Opening a workbook does not clear the sticky exemption, pass " & CStr(Iteration)
            Test_Assert_EqualLong CLng(xlSemiautomatic), CLng(Application.Calculation), _
                "Opening a workbook does not lazily capture or suppress Calculation, pass " & CStr(Iteration)

        '----------------------------------------------------------------------
        ' ALL WORKBOOKS DISAPPEAR BEFORE FINAL RESTORE
        '----------------------------------------------------------------------
            PM_TW_Test_SimulateNoWorkbook True
            PM_TW_EndSession InstanceKey

            Test_Assert_EqualLong 0, PM_TW_ActiveCount(), _
                "Final teardown clears the scope, pass " & CStr(Iteration)
            Test_Assert_EqualLong CLng(xlSemiautomatic), CLng(Application.Calculation), _
                "Workbook-less final teardown does not restore a synthetic baseline, pass " & CStr(Iteration)
            Test_Assert_EqualBoolean False, PM_TW_CalculationExempted(), _
                "Final teardown resets exemption bookkeeping, pass " & CStr(Iteration)

            PM_TW_Test_SimulateNoWorkbook False
        Next Iteration

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
        On Error Resume Next
        PM_TW_Test_SimulateNoWorkbook False
        PM_TW_EndAllSessions
        Application.Calculation = CalcOriginal
        On Error GoTo 0

        Case_Finalize
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
        RecordUnexpectedError "Test_TW_Calculation_ZeroWorkbookLifecycleMatrix" ' style-ignore: ErrorCapture
        Resume CleanExit

End Sub

Private Sub Test_FaultInject_SystemTimeFormatInvalid()

'
'-------------------------------------------------------------------------------
'                 TEST FAULT INJECT SYSTEM TIME FORMAT INVALID
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a wrong-format timeGetSystemTime result is reported as a
'   distinct condition from an outright read failure
'
' WHY THIS EXISTS
'   The runtime distinguishes cPM_ReadSystemTimeFailed from
'   cPM_ReadSystemTimeFormatInvalid, and raises a different error number for
'   each. Without this case that distinction would be asserted by the code but
'   never by a test, which is the gap identified in the acceptance criteria for
'   the method-4 defect
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ESTABLISH A GOOD MEASUREMENT
'     - FORCE A WRONG-FORMAT RESULT ON THE NEXT READ
'     - ASSERT THE SPECIFIC CONDITION IS REPORTED
'     - ASSERT NO ROLLOVER CORRECTION WAS APPLIED
'     - ASSERT THE CACHE SURVIVED
'     - ASSERT STRICT MODE RAISES
'     - ASSERT THE INJECTION FLAG WAS ONE-SHOT
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualLong,
'     Test_Assert_InRangeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_FaultInject_SystemTimeFormatInvalid"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim GoodET          As Double                 'Last good elapsed value
    Dim FailedRead      As Double                 'Value returned by the failed read
    Dim RolloverPeriod  As Double                 'The 32-bit rollover period in seconds
    Dim Raised          As Boolean                'TRUE when the expected error was raised

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Fault injection: method-4 wrong format"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance in non-strict mode
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False
    'Resolve the value an unguarded rollover correction would produce
        RolloverPeriod = 4294967296# / 1000#

'-------------------------------------------------------------------------------
' ESTABLISH A GOOD MEASUREMENT
'-------------------------------------------------------------------------------
    'Take a real method-4 measurement and retain it
        PerfManager.StartTimer 4
        PerfManager.Pause 0.05, 1
        GoodET = PerfManager.ElapsedSeconds

    'Assert the baseline measurement is genuine
        Test_Assert_InRangeDouble 0#, 60#, GoodET, _
            "The baseline method-4 measurement is a real interval"

'-------------------------------------------------------------------------------
' FORCE A WRONG-FORMAT RESULT ON THE NEXT READ
'-------------------------------------------------------------------------------
    'Arm a single forced wrong-format result, then attempt an elapsed read
        PerfManager.Test_ForceNextSystemTimeFormatInvalid
        FailedRead = PerfManager.ElapsedSeconds

'-------------------------------------------------------------------------------
' ASSERT THE SPECIFIC CONDITION IS REPORTED
'-------------------------------------------------------------------------------
    'Assert the status names the format problem, not a generic read failure
        Test_Assert_EqualLong CLng(cPM_ReadSystemTimeFormatInvalid), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus distinguishes a wrong format from a read failure"

    'Assert the failed read returns zero
        Test_Assert_ApproxDouble 0#, FailedRead, 0.000000001, _
            "A wrong-format read returns 0 in non-strict mode"

'-------------------------------------------------------------------------------
' ASSERT NO ROLLOVER CORRECTION WAS APPLIED
'-------------------------------------------------------------------------------
    'A wrong-format result must never reach the rollover arithmetic
        Test_Assert_True (Abs(FailedRead - RolloverPeriod) > 1000#), _
            "A wrong-format read is never inflated by rollover correction"

'-------------------------------------------------------------------------------
' ASSERT THE CACHE SURVIVED
'-------------------------------------------------------------------------------
    'Assert the last known good measurement was preserved
        Test_Assert_ApproxDouble GoodET, PerfManager.ET, 0.000000001, _
            "A wrong-format read does not overwrite the cached ET"

'-------------------------------------------------------------------------------
' ASSERT STRICT MODE RAISES
'-------------------------------------------------------------------------------
    'Switch to strict policy and force the condition again
        PerfManager.StrictMode = True
        PerfManager.Test_ForceNextSystemTimeFormatInvalid

        Raised = False
        On Error Resume Next
        FailedRead = PerfManager.ElapsedSeconds
        If Err.Number <> 0 Then
            Raised = True
            Err.Clear
        End If
        On Error GoTo CleanFail

    'Assert the wrong format was rejected rather than tolerated
        Test_Assert_True Raised, _
            "A wrong-format read raises in strict mode"

'-------------------------------------------------------------------------------
' ASSERT THE INJECTION FLAG WAS ONE-SHOT
'-------------------------------------------------------------------------------
    'Assert the next read succeeds, proving the flag self-cleared
        PerfManager.StrictMode = False
        Test_Assert_InRangeDouble 0#, 60#, PerfManager.ElapsedSeconds, _
            "The next method-4 read succeeds and is sane"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus resets to OK on a successful read"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_FaultInject_SystemTimeFormatInvalid" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Stats_CV_UndefinedForNonPositiveMean()

'
'-------------------------------------------------------------------------------
'                 TEST STATS CV UNDEFINED FOR NON-POSITIVE MEAN
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that the coefficient of variation is returned when defined and
'   raises when it is not
'
' WHY THIS EXISTS
'   Earlier releases returned 0 for a zero mean. For non-negative timing data a
'   zero mean means every observation was zero, which is what a run of failed
'   non-strict reads produces. Returning 0 made that run look perfectly stable
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT A DEFINED VALUE IS RETURNED
'     - ASSERT AN ALL-ZERO VECTOR RAISES
'     - ASSERT A NEGATIVE MEAN RAISES
'     - ASSERT THE OTHER STATISTICS ARE UNAFFECTED
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Stats_CV_UndefinedForNonPositiveMean"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Samples(1 To 10)    As Double                 'Ascending known vector
    Dim AllZero(1 To 5)     As Double                 'Every observation zero
    Dim Negative(1 To 3)    As Double                 'Impossible for timing data
    Dim SampleIndex         As Long                   'Loop index
    Dim Raised              As Boolean                'TRUE when the expected error was raised
    Dim Dummy               As Double                 'Discarded return value

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Statistics: CV undefined for a non-positive mean"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

    'Build the ascending sample vector 1..10
        For SampleIndex = 1 To 10
            Samples(SampleIndex) = CDbl(SampleIndex)
        Next SampleIndex

    'AllZero is left at its default of zero throughout

    'Build a vector that could not arise from valid timing data
        Negative(1) = -1#
        Negative(2) = -2#
        Negative(3) = -3#

'-------------------------------------------------------------------------------
' ASSERT A DEFINED VALUE IS RETURNED
'-------------------------------------------------------------------------------
    'Assert the known vector still returns its hand-computed value
        Test_Assert_ApproxDouble 0.5504818826, PerfManager.Stats_CoefficientOfVariation(Samples), 0.000001, _
            "CV returns the expected value for a positive mean"

'-------------------------------------------------------------------------------
' ASSERT AN ALL-ZERO VECTOR RAISES
'-------------------------------------------------------------------------------
    'Expect a raise rather than a misleading zero
        Raised = False
        On Error Resume Next
        Dummy = PerfManager.Stats_CoefficientOfVariation(AllZero)
        If Err.Number <> 0 Then
            Raised = True
            Err.Clear
        End If
        On Error GoTo CleanFail

    'Assert the undefined quantity was reported as undefined
        Test_Assert_True Raised, _
            "CV raises for an all-zero vector rather than returning 0"

'-------------------------------------------------------------------------------
' ASSERT A NEGATIVE MEAN RAISES
'-------------------------------------------------------------------------------
    'Expect a raise for a mean that cannot arise from valid timing data
        Raised = False
        On Error Resume Next
        Dummy = PerfManager.Stats_CoefficientOfVariation(Negative)
        If Err.Number <> 0 Then
            Raised = True
            Err.Clear
        End If
        On Error GoTo CleanFail

    'Assert the negative vector was rejected. It no longer reaches the CV
    'arithmetic at all - Stats_RequireSamples rejects it as out of domain, since
    'a negative value means the vector is not a set of timing observations
        Test_Assert_True Raised, _
            "A negative vector raises before reaching the CV arithmetic"

'-------------------------------------------------------------------------------
' ASSERT THE OTHER STATISTICS ARE UNAFFECTED
'-------------------------------------------------------------------------------
    'An all-zero vector still has a well-defined mean and spread
        Test_Assert_ApproxDouble 0#, PerfManager.Stats_Mean(AllZero), 0.000000001, _
            "Stats_Mean is still defined for an all-zero vector"
        Test_Assert_ApproxDouble 0#, PerfManager.Stats_StdDev(AllZero), 0.000000001, _
            "Stats_StdDev is still defined for an all-zero vector"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Stats_CV_UndefinedForNonPositiveMean" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Stats_IsContaminated_FailsSafe()

'
'-------------------------------------------------------------------------------
'                     TEST STATS IS CONTAMINATED FAILS SAFE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a sample set whose validity cannot be established is reported
'   as contaminated rather than clean, and that a negative threshold is rejected
'
' WHY THIS EXISTS
'   This is the regression test for the practical consequence of the old
'   zero-mean behaviour. A vector of zeros produced by failed non-strict reads
'   was reported as perfectly stable - a failed measurement certified as clean,
'   which is the worst direction for the error to point
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT THE ORDINARY CASES STILL WORK
'     - ASSERT A FAILED-READ VECTOR IS NOT CERTIFIED AS CLEAN
'     - ASSERT THRESHOLD VALIDATION
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, Test_Stats_RaisesFor
'   - Test_Assert_EqualBoolean, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Stats_IsContaminated_FailsSafe"

    Dim PerfManager             As cPerformanceManager  'Class under test
    Dim Samples(1 To 10)        As Double               'Ascending known vector
    Dim Steady(1 To 5)          As Double               'Low-variance positive vector
    Dim FailedReads(1 To 30)    As Double               'Every read returned zero
    Dim Negative(1 To 3)        As Double               'Impossible for timing data
    Dim SampleIndex             As Long                 'Loop index
    Dim Raised                  As Boolean              'TRUE when the expected error was raised
    Dim Dummy                   As Boolean              'Discarded return value

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Statistics: IsContaminated fails safe"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

    'Build the ascending sample vector 1..10
        For SampleIndex = 1 To 10
            Samples(SampleIndex) = CDbl(SampleIndex)
        Next SampleIndex

    'Build a tight positive vector that should read as clean
        For SampleIndex = 1 To 5
            Steady(SampleIndex) = 1# + (CDbl(SampleIndex) * 0.001)
        Next SampleIndex

    'FailedReads models the vector a non-strict run of failed reads produces:
    'every ElapsedSeconds returned 0 because no endpoint could be read
    'and it is left at its default of zero throughout

    'Build a vector that could not arise from valid timing data
        Negative(1) = -1#
        Negative(2) = -2#
        Negative(3) = -3#

'-------------------------------------------------------------------------------
' ASSERT THE ORDINARY CASES STILL WORK
'-------------------------------------------------------------------------------
    'Assert a tight positive vector reads as clean
        Test_Assert_EqualBoolean False, PerfManager.Stats_IsContaminated(Steady), _
            "A low-variance positive vector is not contaminated"

    'Assert a wide positive vector reads as contaminated
        Test_Assert_EqualBoolean True, PerfManager.Stats_IsContaminated(Samples), _
            "A high-variance positive vector is contaminated"

'-------------------------------------------------------------------------------
' ASSERT A FAILED-READ VECTOR IS NOT CERTIFIED AS CLEAN
'-------------------------------------------------------------------------------
    'This is the defect: an all-zero vector from failed reads reported FALSE
        Test_Assert_EqualBoolean True, PerfManager.Stats_IsContaminated(FailedReads), _
            "A failed-read all-zero vector is reported as contaminated"

    'A negative vector is now rejected as out of domain rather than judged.
    'Fail-safe applies to data that is in domain but unverifiable; data that
    'should never have arrived is a different problem and gets a different answer
        Test_Assert_True Test_Stats_RaisesFor(PerfManager, Negative), _
            "A negative vector raises rather than being judged contaminated"

'-------------------------------------------------------------------------------
' ASSERT THRESHOLD VALIDATION
'-------------------------------------------------------------------------------
    'A zero threshold is valid: any positive spread exceeds it
        Test_Assert_EqualBoolean True, PerfManager.Stats_IsContaminated(Samples, 0#), _
            "A zero threshold is accepted and reports any spread"

    'Expect a raise for a negative threshold
        Raised = False
        On Error Resume Next
        Dummy = PerfManager.Stats_IsContaminated(Samples, -0.5)
        If Err.Number <> 0 Then
            Raised = True
            Err.Clear
        End If
        On Error GoTo CleanFail

    'Assert the nonsensical threshold was rejected
        Test_Assert_True Raised, _
            "A negative CvThreshold raises"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Stats_IsContaminated_FailsSafe" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Stats_Text_ReportsUndefinedCV()

'
'-------------------------------------------------------------------------------
'                     TEST STATS TEXT REPORTS UNDEFINED CV
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that the summary reports an undefined coefficient of variation
'   diagnostically rather than raising
'
' WHY THIS EXISTS
'   Stats_Text is the surface a caller reaches for when trying to understand a
'   suspect run. Raising on the very sample set being diagnosed would be
'   precisely the wrong behaviour
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT A NUMERIC CV IS STILL PRINTED
'     - ASSERT AN UNDEFINED CV IS REPORTED, NOT RAISED
'     - ASSERT THE TWO WARNINGS ARE DISTINGUISHABLE
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Stats_Text_ReportsUndefinedCV"

    Dim PerfManager         As cPerformanceManager    'Class under test
    Dim Samples(1 To 10)    As Double                 'Ascending known vector
    Dim AllZero(1 To 5)     As Double                 'Every observation zero
    Dim SampleIndex         As Long                   'Loop index
    Dim TextOut             As String                 'Generated summary

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Statistics: Stats_Text reports an undefined CV"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

    'Build the ascending sample vector 1..10
        For SampleIndex = 1 To 10
            Samples(SampleIndex) = CDbl(SampleIndex)
        Next SampleIndex

    'AllZero is left at its default of zero throughout

'-------------------------------------------------------------------------------
' ASSERT A NUMERIC CV IS STILL PRINTED
'-------------------------------------------------------------------------------
    'A positive mean must still produce a numeric coefficient of variation
        TextOut = PerfManager.Stats_Text(Samples, "Positive mean")
        Test_Assert_ContainsString TextOut, "CoeffOfVariation", _
            "Stats_Text reports the coefficient of variation"
    'Assert a numeric value was printed rather than the undefined marker.
    'The formatted number itself is locale-dependent - VBA's Format$ uses the
    'system decimal separator - so asserting on its text would make this case
    'pass or fail according to regional settings rather than behaviour.
        Test_Assert_True (InStr(1, TextOut, "undefined", vbTextCompare) = 0), _
            "Stats_Text prints a numeric CV, not 'undefined', for a positive mean"

'-------------------------------------------------------------------------------
' ASSERT AN UNDEFINED CV IS REPORTED, NOT RAISED
'-------------------------------------------------------------------------------
    'The summary must survive the sample set it is being used to diagnose
        TextOut = PerfManager.Stats_Text(AllZero, "Failed reads")
        Test_Assert_ContainsString TextOut, "undefined", _
            "Stats_Text reports an undefined CV rather than raising"
        Test_Assert_ContainsString TextOut, "validity cannot be established", _
            "Stats_Text warns that validity cannot be established"

'-------------------------------------------------------------------------------
' ASSERT THE TWO WARNINGS ARE DISTINGUISHABLE
'-------------------------------------------------------------------------------
    'A merely noisy run gets the variance warning, not the validity warning
        TextOut = PerfManager.Stats_Text(Samples, "Noisy")
        Test_Assert_ContainsString TextOut, "high variance", _
            "A noisy but valid run gets the variance warning"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Stats_Text_ReportsUndefinedCV" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Public Sub cPM_Test_BaselineEmpty()

'
'-------------------------------------------------------------------------------
'                            CPM TEST BASELINE EMPTY
'-------------------------------------------------------------------------------
' PURPOSE
'   Empty procedure used as the target of MeasureBaseline
'
' WHY THIS EXISTS
'   A dispatch-matched baseline needs a procedure that does nothing, reached
'   through the same Application.Run path as a real workload. It must be Public
'   and in a standard module, because Application.Run cannot resolve anything
'   else
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

    'Deliberately empty

End Sub

Private Sub Test_Measure_QualifiedResolution()

'
'-------------------------------------------------------------------------------
'                       TEST MEASURE QUALIFIED RESOLUTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that the harness resolves its target deterministically, and that
'   an explicitly qualified name is honored
'
' WHY THIS EXISTS
'   Application.Run resolves an unqualified name against the active workbook
'   first. With several workbooks open, the harness could measure a procedure of
'   the same name belonging to whichever one the user happened to have in front
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT AN UNQUALIFIED NAME STILL RESOLVES
'     - ASSERT AN EXPLICIT QUALIFICATION IS HONORED
'     - ASSERT AN UNRESOLVABLE NAME FAILS LOUDLY
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, Test_Measure_RaisesFor
'   - Test_Assert_EqualLong, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_Measure_QualifiedResolution"

    Dim PerfManager As cPerformanceManager    'Class under test
    Dim Bare()      As Double                 'Samples from an unqualified name
    Dim Qualified() As Double                 'Samples from an explicit qualification
    Dim TargetName  As String                 'Explicitly qualified target

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Measure: qualified procedure resolution"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager
    'Build the qualified form the class should produce internally
        TargetName = "'" & ThisWorkbook.Name & "'!cPM_Test_Workload"

'-------------------------------------------------------------------------------
' ASSERT AN UNQUALIFIED NAME STILL RESOLVES
'-------------------------------------------------------------------------------
    'A bare name must keep working, now resolved against this workbook
        Bare = PerfManager.MeasureProcedure("cPM_Test_Workload", 3, 1)
        Test_Assert_EqualLong 3, PerfManager.Stats_Count(Bare), _
            "An unqualified name resolves and returns samples"
        Test_Assert_True (PerfManager.Stats_Min(Bare) > 0#), _
            "Unqualified resolution produced real measurements"

'-------------------------------------------------------------------------------
' ASSERT AN EXPLICIT QUALIFICATION IS HONORED
'-------------------------------------------------------------------------------
    'A caller-supplied qualification must be passed through untouched
        Qualified = PerfManager.MeasureProcedure(TargetName, 3, 1)
        Test_Assert_EqualLong 3, PerfManager.Stats_Count(Qualified), _
            "An explicitly qualified name resolves and returns samples"
        Test_Assert_True (PerfManager.Stats_Min(Qualified) > 0#), _
            "Explicit qualification produced real measurements"

'-------------------------------------------------------------------------------
' ASSERT AN UNRESOLVABLE NAME FAILS LOUDLY
'-------------------------------------------------------------------------------
    'A name that cannot resolve must raise rather than return empty samples
        Test_Assert_True Test_Measure_RaisesFor(PerfManager, "cPM_NoSuchProcedure_XYZ"), _
            "An unresolvable procedure name raises"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Measure_QualifiedResolution" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Measure_RejectsStartFallback()

'
'-------------------------------------------------------------------------------
'                      TEST MEASURE REJECTS START FALLBACK
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that a measured cycle whose requested backend fell back is rejected
'   rather than retained, and counted separately from a failed read
'
' WHY THIS EXISTS
'   In v1.3.0 the harness read the worker's status only after ElapsedSeconds,
'   which resets it on entry. A start fallback was erased before it could be
'   seen, so the method-2 observation was kept as though it came from the
'   requested backend and the returned vector could silently mix backends
'
'   Nothing in the v1.3.0 suite could catch that, because the only worker seam
'   armed after Application.Run and so could never fail a start capture
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - A clean run reports no failures and no rejections
'   - A forced QPC start failure is rejected, not counted as a failed read
'   - A forced method-4 start failure is rejected the same way
'   - Rejected cycles remove only their own samples; the later valid cycles
'     are kept and the fallback status is still reported
'   - Endpoint failures and rejections are counted independently
'   - Armed seam counts do not leak into the next run
'
' ERROR POLICY
'   Unexpected errors are recorded and the case continues through cleanup
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-10-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Measure_RejectsStartFallback"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Samples()       As Double                 'Per-run samples
    Dim FailedReads     As Long                   'Reported native failure count
    Dim LastStatus      As cPM_ReadStatus         'Reported failure or rejection status
    Dim Rejected        As Long                   'Reported rejection count

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Measure: start fallback rejected"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Non-strict, so a start failure falls back instead of raising
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' ASSERT A CLEAN RUN
'-------------------------------------------------------------------------------
    'Nothing armed, so nothing should be failed or rejected
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 4, PerfManager.Stats_Count(Samples), _
            "A clean run retains every measured cycle"
        Test_Assert_EqualLong 0, FailedReads, "A clean run reports no failed reads"
        Test_Assert_EqualLong 0, Rejected, "A clean run reports no rejections"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(LastStatus), _
            "A clean run reports cPM_ReadOK"

'-------------------------------------------------------------------------------
' ASSERT A FORCED QPC START FALLBACK IS REJECTED
'-------------------------------------------------------------------------------
    'Two measured cycles fail to start on QPC and fall back to method 2
        PerfManager.Test_ForceWorkerStartReadFailures 2
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 5, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)

    'The rejected cycles contribute no samples
        Test_Assert_EqualLong 3, PerfManager.Stats_Count(Samples), _
            "Rejected cycles contribute no sample"
        Test_Assert_EqualLong 2, Rejected, _
            "A start fallback is counted as a rejection"

    'A rejection is not a read failure. The read would have succeeded; it would
    'simply have measured the wrong clock
        Test_Assert_EqualLong 0, FailedReads, _
            "A rejection is not counted as a failed read"
        Test_Assert_EqualLong CLng(cPM_ReadFallbackToMethod2), CLng(LastStatus), _
            "The reported status names the fallback"

    'The three retained cycles prove the start status survived to be seen. In
    'v1.3.0 ElapsedSeconds had already reset it and all five were retained
        Test_Assert_True PerfManager.Stats_Count(Samples) < 5, _
            "The vector is shorter than the requested iterations"

'-------------------------------------------------------------------------------
' ASSERT THE SAME FOR METHOD 4
'-------------------------------------------------------------------------------
    'The seam selects the fault the requested backend can actually suffer
        PerfManager.Test_ForceWorkerStartReadFailures 1
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 4, 1, cPM_MethodSystemTime, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 1, Rejected, _
            "A method-4 start failure is rejected too"
        Test_Assert_EqualLong 3, PerfManager.Stats_Count(Samples), _
            "Method-4 rejection removes exactly one sample"

'-------------------------------------------------------------------------------
' ASSERT FAILURES AND REJECTIONS ARE COUNTED INDEPENDENTLY
'-------------------------------------------------------------------------------
    'One cycle rejected at the start, one failed at the endpoint
        PerfManager.Test_ForceWorkerStartReadFailures 1
        PerfManager.Test_ForceWorkerEndpointReadFailures 1
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 5, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 1, Rejected, "The rejection is counted once"
        Test_Assert_EqualLong 1, FailedReads, "The endpoint failure is counted once"
        Test_Assert_EqualLong 3, PerfManager.Stats_Count(Samples), _
            "Both classes of loss remove one sample each"

'-------------------------------------------------------------------------------
' ASSERT THE SEAMS SELF-CLEAR
'-------------------------------------------------------------------------------
    'An armed count consumed by one run must not survive into the next
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 0, Rejected, "Armed start failures do not leak"
        Test_Assert_EqualLong 0, FailedReads, "Armed endpoint failures do not leak"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Measure_RejectsStartFallback" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Measure_AllRejectedPublishesEvidence()

'
'-------------------------------------------------------------------------------
'                 TEST MEASURE ALL REJECTED PUBLISHES EVIDENCE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that when every measured cycle is rejected, the harness publishes
'   its evidence BEFORE raising, and that the message names the real cause
'
' WHY THIS EXISTS
'   The all-rejected path destroys exactly the evidence needed to explain it if
'   the outputs are assigned after the raise. A caller who traps the error would
'   read zero failures and zero rejections, and conclude nothing went wrong
'
'   The message matters as much. The reads did not fail: the host could not
'   start the requested backend. Reporting "no measured read produced a value"
'   sends that caller to inspect a clock that is working perfectly
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Every cycle rejected raises ERR_CPM_MEASURE_NO_VALID_SAMPLES
'   - The outputs are populated when the error is trapped
'   - The description names the fallback rather than a read failure
'
' ERROR POLICY
'   Unexpected errors are recorded and the case continues through cleanup
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString, Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Measure_AllRejectedPublishesEvidence"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Discarded()     As Double                 'Vector that must not be returned
    Dim FailedReads     As Long                   'Reported native failure count
    Dim LastStatus      As cPM_ReadStatus         'Reported failure or rejection status
    Dim Rejected        As Long                   'Reported rejection count
    Dim RaisedNumber    As Long                   'Trapped error number
    Dim RaisedText      As String                 'Trapped error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Measure: all cycles rejected"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Non-strict, so a start failure falls back instead of raising
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' FORCE EVERY MEASURED CYCLE TO FALL BACK
'-------------------------------------------------------------------------------
    'Arm one start failure per measured iteration
        PerfManager.Test_ForceWorkerStartReadFailures 4
        On Error Resume Next
        Discarded = PerfManager.MeasureProcedure("cPM_Test_Workload", 4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        RaisedNumber = Err.Number
        RaisedText = Err.Description
        Err.Clear
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' ASSERT THE RAISE AND THE PUBLISHED EVIDENCE
'-------------------------------------------------------------------------------
    'An empty vector is not a measurement
        Test_Assert_EqualLong CLng(ERR_CPM_MEASURE_NO_VALID_SAMPLES), RaisedNumber, _
            "An all-rejected run raises the no-valid-samples error"

    'The evidence must survive the raise, or the caller cannot diagnose it
        Test_Assert_EqualLong 4, Rejected, _
            "Rejections are published before the raise"
        Test_Assert_EqualLong 0, FailedReads, _
            "No read failure is reported for an all-rejected run"
        Test_Assert_EqualLong CLng(cPM_ReadFallbackToMethod2), CLng(LastStatus), _
            "The published status names the fallback"

    'The description must name the real cause, not a read failure
        Test_Assert_ContainsString RaisedText, "fell back", _
            "The message names the fallback"
        Test_Assert_ContainsString RaisedText, "rejected", _
            "The message says the observations were rejected"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Measure_AllRejectedPublishesEvidence" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Measure_WorkerRaiseEvidenceBoundary()

'
'-------------------------------------------------------------------------------
'                  TEST MEASURE WORKER RAISE EVIDENCE BOUNDARY
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that when the worker raises before the harness can classify a cycle,
'   the optional count outputs read the not-published sentinel (-1) and cannot
'   be mistaken for evidence that nothing failed
'
' WHY THIS EXISTS
'   In strict mode the worker raises from inside StartTimer, so execution never
'   reaches the line that would count anything. The counters genuinely hold
'   nothing at that moment, and writing zeros into the outputs on the error path
'   would manufacture evidence rather than report it
'
'   The contract is therefore stated by control flow, not by mode: the outputs
'   are authoritative on a normal return and on the aggregate raise, and nowhere
'   else. This case pins that so a future change cannot quietly start publishing
'   from the error handler
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - A strict-mode forced start failure raises
'   - FailedReadsOut and RejectedSamplesOut are overwritten with -1, not left
'     at their pre-call values; the sentinel is assigned before validation, so
'     a blank-name raise reports it too
'   - Err.Number carries the diagnosis instead
'   - An armed start failure does not survive the raise
'
' ERROR POLICY
'   Unexpected errors are recorded and the case continues through cleanup
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-10-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Measure_WorkerRaiseEvidenceBoundary"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Discarded()     As Double                 'Vector that must not be returned
    Dim FailedReads     As Long                   'Reported native failure count
    Dim LastStatus      As cPM_ReadStatus         'Reported failure or rejection status
    Dim Rejected        As Long                   'Reported rejection count
    Dim RaisedNumber    As Long                   'Trapped error number

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Measure: worker-raise evidence boundary"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Strict, so a start failure raises instead of falling back
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = True

'-------------------------------------------------------------------------------
' SEED THE OUTPUTS WITH VALUES THE CLASS MUST OVERWRITE
'-------------------------------------------------------------------------------
    'Seeding with 99 rather than -1 proves the class assigned the sentinel
    'itself. If it merely left the caller's values alone, this would still read
    '99 and the assertions below would fail
        FailedReads = 99
        Rejected = 99
        LastStatus = cPM_ReadElapsedInvalid

'-------------------------------------------------------------------------------
' FORCE A STRICT-MODE START FAILURE
'-------------------------------------------------------------------------------
    'The worker mirrors strict mode, so this raises from inside StartTimer
        PerfManager.Test_ForceWorkerStartReadFailures 1
        On Error Resume Next
        Discarded = PerfManager.MeasureProcedure("cPM_Test_Workload", 4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        RaisedNumber = Err.Number
        Err.Clear
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' ASSERT THE BOUNDARY
'-------------------------------------------------------------------------------
    'The forced QPC start read must propagate its exact error (#76)
        Test_Assert_EqualLong ERR_CPM_QPC_READ_FAILED, RaisedNumber, _
            "A strict-mode start failure propagates to the caller (ERR_CPM_QPC_READ_FAILED)"

    'It must not be the aggregate error: no cycle was ever classified
        Test_Assert_True RaisedNumber <> CLng(ERR_CPM_MEASURE_NO_VALID_SAMPLES), _
            "An early worker raise is not the aggregate no-samples error"

    'Both counts must read the NOT PUBLISHED sentinel. Zeros here would be
    'indistinguishable from a flawless run, which is the whole point
        Test_Assert_EqualLong -1, FailedReads, _
            "FailedReadsOut reads the not-published sentinel"
        Test_Assert_EqualLong -1, Rejected, _
            "RejectedSamplesOut reads the not-published sentinel"
        Test_Assert_True FailedReads < 0, _
            "A negative count is the caller's not-published signal"

'-------------------------------------------------------------------------------
' ASSERT THE SENTINEL PRECEDES VALIDATION
'-------------------------------------------------------------------------------
    'A blank name raises during validation, before any measurement work. The
    'sentinel has to be assigned before that, or this earliest of all failures
    'would be the one case that still reports a clean-run shape
        FailedReads = 99
        Rejected = 99
        On Error Resume Next
        Discarded = PerfManager.MeasureProcedure(vbNullString, 4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        RaisedNumber = Err.Number
        Err.Clear
        On Error GoTo CleanFail

        Test_Assert_EqualLong CLng(ERR_CPM_MEASURE_BLANK_PROC), RaisedNumber, _
            "A blank procedure name still raises"
        Test_Assert_EqualLong -1, FailedReads, _
            "The sentinel is assigned before validation"
        Test_Assert_EqualLong -1, Rejected, _
            "Both counts are sentinelled before validation"

'-------------------------------------------------------------------------------
' ASSERT THE SEAM STILL SELF-CLEARS
'-------------------------------------------------------------------------------
    'A raise must not leave a forced failure armed for the next caller
        PerfManager.StrictMode = False
        FailedReads = 0
        Rejected = 0
        Discarded = PerfManager.MeasureProcedure("cPM_Test_Workload", 4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 0, Rejected, _
            "An armed start failure does not survive a raise"
        Test_Assert_EqualLong 4, PerfManager.Stats_Count(Discarded), _
            "The following run is unaffected by the raised one"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Measure_WorkerRaiseEvidenceBoundary" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_MeasureBaseline_ForwardsEvidence()

'
'-------------------------------------------------------------------------------
'                    TEST MEASURE BASELINE FORWARDS EVIDENCE
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that MeasureBaseline exposes the same harness evidence as
'   MeasureProcedure, forwarded from the delegated run
'
' WHY THIS EXISTS
'   Before v1.4.0 MeasureBaseline exposed no failure evidence at all. A caller
'   could see that a workload vector had been shortened but had no way to ask
'   whether the baseline being subtracted had been shortened for the same
'   reason. Comparing a clean workload against a quietly degraded baseline is
'   not a comparison, and nothing said so
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - A clean baseline reports no failures and no rejections
'   - A rejected baseline cycle is reported through the forwarded outputs
'   - The outputs remain optional, so existing calls still compile
'
' ERROR POLICY
'   Unexpected errors are recorded and the case continues through cleanup
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_MeasureBaseline_ForwardsEvidence"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Baseline()      As Double                 'Baseline samples
    Dim FailedReads     As Long                   'Reported native failure count
    Dim LastStatus      As cPM_ReadStatus         'Reported failure or rejection status
    Dim Rejected        As Long                   'Reported rejection count
    Dim RaisedNumber    As Long                   'Trapped error number

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Measure: baseline forwards evidence"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Non-strict, so a start failure falls back instead of raising
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' ASSERT A CLEAN BASELINE
'-------------------------------------------------------------------------------
    'Nothing armed, so the baseline should be complete
        Baseline = PerfManager.MeasureBaseline("cPM_Test_BaselineEmpty", 5, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 5, PerfManager.Stats_Count(Baseline), _
            "A clean baseline retains every cycle"
        Test_Assert_EqualLong 0, FailedReads, "A clean baseline reports no failed reads"
        Test_Assert_EqualLong 0, Rejected, "A clean baseline reports no rejections"

'-------------------------------------------------------------------------------
' ASSERT A REJECTED BASELINE CYCLE IS VISIBLE
'-------------------------------------------------------------------------------
    'The forwarded outputs are the only way a caller can learn this
        PerfManager.Test_ForceWorkerStartReadFailures 2
        Baseline = PerfManager.MeasureBaseline("cPM_Test_BaselineEmpty", 5, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 2, Rejected, _
            "Baseline rejections reach the caller"
        Test_Assert_EqualLong 3, PerfManager.Stats_Count(Baseline), _
            "Rejected baseline cycles contribute no sample"
        Test_Assert_EqualLong CLng(cPM_ReadFallbackToMethod2), CLng(LastStatus), _
            "The forwarded status names the fallback"

'-------------------------------------------------------------------------------
' ASSERT THE SENTINEL PRECEDES BASELINE VALIDATION
'-------------------------------------------------------------------------------
    'MeasureBaseline raises its own blank-name error before delegating, so it
    'must apply the sentinel itself. Otherwise this is the one path where the
    'guarantee would not hold
        FailedReads = 99
        Rejected = 99
        On Error Resume Next
        Baseline = PerfManager.MeasureBaseline(vbNullString, 4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        RaisedNumber = Err.Number
        Err.Clear
        On Error GoTo CleanFail

        Test_Assert_EqualLong CLng(ERR_CPM_MEASURE_NO_BASELINE), RaisedNumber, _
            "A blank baseline name still raises"
        Test_Assert_EqualLong -1, FailedReads, _
            "MeasureBaseline sentinels before its own validation"
        Test_Assert_EqualLong -1, Rejected, _
            "Both baseline counts are sentinelled before validation"

'-------------------------------------------------------------------------------
' ASSERT THE OUTPUTS REMAIN OPTIONAL
'-------------------------------------------------------------------------------
    'The pre-v1.4.0 call shape must still compile and behave
        Baseline = PerfManager.MeasureBaseline("cPM_Test_BaselineEmpty", 4, 1, cPM_MethodQPC)
        Test_Assert_EqualLong 4, PerfManager.Stats_Count(Baseline), _
            "The four-argument baseline call is unchanged"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_MeasureBaseline_ForwardsEvidence" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_MeasureBaseline_DegradationPaths()

'
'-------------------------------------------------------------------------------
'                    TEST MEASURE BASELINE DEGRADATION PATHS
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts the partially failed, all-failed and all-fallback baseline runs
'
' WHY THIS EXISTS
'   A baseline is only useful as something to subtract, and a degraded baseline
'   is worse than no baseline: it looks like a number. A caller comparing a
'   clean thirty-sample workload against a baseline quietly reduced to four is
'   not comparing anything, and before v1.4.0 nothing said so
'
'   Test_MeasureBaseline_ForwardsEvidence covers the clean and partially
'   rejected runs. This case covers the ones where the baseline is degraded by
'   read failures rather than fallback, and the two total-loss paths, because
'   those are where a caller most needs the counters to be right
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Endpoint failures shorten the baseline and are reported, without being
'     counted as rejections
'   - An all-failed baseline raises with its evidence already published
'   - An all-fallback baseline raises with the fallback status preserved and a
'     message naming the backend rather than a read failure
'
' ERROR POLICY
'   Unexpected errors are recorded and the case continues through cleanup
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString, Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_MeasureBaseline_DegradationPaths"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Baseline()      As Double                 'Baseline samples
    Dim FailedReads     As Long                   'Reported native failure count
    Dim LastStatus      As cPM_ReadStatus         'Reported failure or rejection status
    Dim Rejected        As Long                   'Reported rejection count
    Dim RaisedNumber    As Long                   'Trapped error number
    Dim RaisedText      As String                 'Trapped error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Measure: baseline degradation paths"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Non-strict, so failures and fallbacks return rather than raise per cycle
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' ASSERT A PARTIALLY FAILED BASELINE
'-------------------------------------------------------------------------------
    'Two endpoint reads fail. These shorten the vector but do not change the
    'backend, so they are failures and not rejections
        PerfManager.Test_ForceWorkerEndpointReadFailures 2
        Baseline = PerfManager.MeasureBaseline("cPM_Test_BaselineEmpty", 5, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 3, PerfManager.Stats_Count(Baseline), _
            "Failed baseline reads contribute no sample"
        Test_Assert_EqualLong 2, FailedReads, _
            "Baseline endpoint failures are reported"
        Test_Assert_EqualLong 0, Rejected, _
            "An endpoint failure is not a rejection"
        Test_Assert_EqualLong CLng(cPM_ReadQpcFailed), CLng(LastStatus), _
            "The forwarded status names the read failure"

'-------------------------------------------------------------------------------
' ASSERT AN ALL-FAILED BASELINE
'-------------------------------------------------------------------------------
    'Every endpoint read fails, so no sample survives
        PerfManager.Test_ForceWorkerEndpointReadFailures 4
        FailedReads = 99
        Rejected = 99
        On Error Resume Next
        Baseline = PerfManager.MeasureBaseline("cPM_Test_BaselineEmpty", 4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        RaisedNumber = Err.Number
        RaisedText = Err.Description
        Err.Clear
        On Error GoTo CleanFail

        Test_Assert_EqualLong CLng(ERR_CPM_MEASURE_NO_VALID_SAMPLES), RaisedNumber, _
            "An all-failed baseline raises the no-valid-samples error"
        Test_Assert_EqualLong 4, FailedReads, _
            "All-failed baseline evidence is published before the raise"
        Test_Assert_EqualLong 0, Rejected, _
            "An all-failed baseline reports no rejections"
        Test_Assert_ContainsString RaisedText, "failed", _
            "The all-failed message reports failed reads"

'-------------------------------------------------------------------------------
' ASSERT AN ALL-FALLBACK BASELINE
'-------------------------------------------------------------------------------
    'Every start capture fails, so every cycle falls back and is rejected. The
    'reads themselves would all have succeeded
        PerfManager.Test_ForceWorkerStartReadFailures 4
        FailedReads = 99
        Rejected = 99
        On Error Resume Next
        Baseline = PerfManager.MeasureBaseline("cPM_Test_BaselineEmpty", 4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        RaisedNumber = Err.Number
        RaisedText = Err.Description
        Err.Clear
        On Error GoTo CleanFail

        Test_Assert_EqualLong CLng(ERR_CPM_MEASURE_NO_VALID_SAMPLES), RaisedNumber, _
            "An all-fallback baseline raises the no-valid-samples error"
        Test_Assert_EqualLong 4, Rejected, _
            "All-fallback baseline rejections are published before the raise"
        Test_Assert_EqualLong 0, FailedReads, _
            "An all-fallback baseline reports no failed reads"
        Test_Assert_EqualLong CLng(cPM_ReadFallbackToMethod2), CLng(LastStatus), _
            "The forwarded status preserves the fallback"
        Test_Assert_ContainsString RaisedText, "fell back", _
            "The all-fallback message names the backend, not a read failure"

'-------------------------------------------------------------------------------
' ASSERT RECOVERY
'-------------------------------------------------------------------------------
    'Neither raise may leave a forced failure armed for the next caller
        Baseline = PerfManager.MeasureBaseline("cPM_Test_BaselineEmpty", 4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 4, PerfManager.Stats_Count(Baseline), _
            "The following baseline run is unaffected"
        Test_Assert_EqualLong 0, FailedReads, "No failures leak past a raise"
        Test_Assert_EqualLong 0, Rejected, "No rejections leak past a raise"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_MeasureBaseline_DegradationPaths" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_MeasureOverhead_EvidenceContract()

'
'-------------------------------------------------------------------------------
'                    TEST MEASURE OVERHEAD EVIDENCE CONTRACT
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that MeasureOverhead_Samples reports failures and rejections on the
'   same contract as MeasureProcedure
'
' WHY THIS EXISTS
'   v1.3.0 gave this routine no failure evidence at all. It tracked the last
'   failure status internally and then discarded it, so the only signal a caller
'   had was a short vector, with nothing to say whether the loss was a broken
'   clock or a backend the host could not start
'
'   It also read the worker status only after ElapsedSeconds had reset it, so a
'   start fallback was invisible and the method-2 cycle was retained as though
'   it measured the requested backend. An overhead figure could describe a
'   different clock than the one asked for
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - A clean run reports no failures and no rejections
'   - Endpoint failures shorten the vector and are counted as failures
'   - Start fallbacks are counted as rejections, not failures
'   - A forced failure lands on a measured cycle, never on a warm-up cycle,
'     because the seams are not armed during warm-up
'   - All-rejected raises with evidence published and a cycle-worded message
'   - All-endpoint-failed raises with its own evidence and its own message,
'     distinguishing "the clock broke" from "the backend would not start"
'   - Both seams self-clear across normal and raised exits
'   - The pre-v1.4.0 call shape still works
'
' ERROR POLICY
'   Unexpected errors are recorded and the case continues through cleanup
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString, Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-10-21
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_MeasureOverhead_EvidenceContract"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Samples()       As Double                 'Per-cycle overhead samples
    Dim FailedReads     As Long                   'Reported native failure count
    Dim LastStatus      As cPM_ReadStatus         'Reported failure or rejection status
    Dim Rejected        As Long                   'Reported rejection count
    Dim RaisedNumber    As Long                   'Trapped error number
    Dim RaisedText      As String                 'Trapped error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Measure: overhead evidence contract"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Non-strict, so failures and fallbacks return rather than raise per cycle
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' ASSERT A CLEAN RUN
'-------------------------------------------------------------------------------
    'Nothing armed, so nothing should be failed or rejected
        Samples = PerfManager.MeasureOverhead_Samples(6, 2, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 6, PerfManager.Stats_Count(Samples), _
            "A clean overhead run retains every cycle"
        Test_Assert_EqualLong 0, FailedReads, "A clean overhead run reports no failed reads"
        Test_Assert_EqualLong 0, Rejected, "A clean overhead run reports no rejections"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(LastStatus), _
            "A clean overhead run reports cPM_ReadOK"

'-------------------------------------------------------------------------------
' ASSERT ENDPOINT FAILURES ARE COUNTED AS FAILURES
'-------------------------------------------------------------------------------
    'The v1.3.0 seam could reach this path but reported nothing about it
        PerfManager.Test_ForceWorkerEndpointReadFailures 2
        Samples = PerfManager.MeasureOverhead_Samples(6, 2, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 4, PerfManager.Stats_Count(Samples), _
            "Failed overhead reads contribute no sample"
        Test_Assert_EqualLong 2, FailedReads, _
            "Overhead endpoint failures are counted"
        Test_Assert_EqualLong 0, Rejected, _
            "An endpoint failure is not an overhead rejection"

'-------------------------------------------------------------------------------
' ASSERT START FALLBACKS ARE COUNTED AS REJECTIONS
'-------------------------------------------------------------------------------
    'This path was entirely unreachable before v1.4.0: the old seam armed after
    'the session was already open
        PerfManager.Test_ForceWorkerStartReadFailures 2
        Samples = PerfManager.MeasureOverhead_Samples(6, 2, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 4, PerfManager.Stats_Count(Samples), _
            "Rejected overhead cycles contribute no sample"
        Test_Assert_EqualLong 2, Rejected, _
            "An overhead start fallback is counted as a rejection"
        Test_Assert_EqualLong 0, FailedReads, _
            "An overhead rejection is not counted as a failed read"
        Test_Assert_EqualLong CLng(cPM_ReadFallbackToMethod2), CLng(LastStatus), _
            "The overhead status names the fallback"

'-------------------------------------------------------------------------------
' ASSERT A FORCED FAILURE LANDS ON A MEASURED CYCLE
'-------------------------------------------------------------------------------
    'Neither seam is armed during warm-up, so a forced failure always lands on a
    'measured cycle. That is what makes the counts above attributable
        PerfManager.Test_ForceWorkerEndpointReadFailures 1
        Samples = PerfManager.MeasureOverhead_Samples(4, 3, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 3, PerfManager.Stats_Count(Samples), _
            "The forced failure landed on a measured cycle, not a warm-up one"
        Test_Assert_EqualLong 1, FailedReads, _
            "Exactly one failure is reported"

'-------------------------------------------------------------------------------
' ASSERT THE ALL-REJECTED RAISE
'-------------------------------------------------------------------------------
    'Every measured cycle falls back, so nothing survives
        PerfManager.Test_ForceWorkerStartReadFailures 4
        FailedReads = 99
        Rejected = 99
        On Error Resume Next
        Samples = PerfManager.MeasureOverhead_Samples(4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        RaisedNumber = Err.Number
        RaisedText = Err.Description
        Err.Clear
        On Error GoTo CleanFail

        Test_Assert_EqualLong CLng(ERR_CPM_MEASURE_NO_VALID_SAMPLES), RaisedNumber, _
            "An all-rejected overhead run raises the no-valid-samples error"
        Test_Assert_EqualLong 4, Rejected, _
            "Overhead rejections are published before the raise"
        Test_Assert_EqualLong 0, FailedReads, _
            "No read failure is reported for an all-rejected overhead run"
        Test_Assert_EqualLong CLng(cPM_ReadFallbackToMethod2), CLng(LastStatus), _
            "The published overhead status names the fallback"

    'The message must speak this API's own vocabulary, not MeasureProcedure's
        Test_Assert_ContainsString RaisedText, "cycle", _
            "The overhead message says cycle, not iteration"
        Test_Assert_ContainsString RaisedText, "fell back", _
            "The overhead message names the fallback"

'-------------------------------------------------------------------------------
' ASSERT THE ALL-ENDPOINT-FAILED RAISE
'-------------------------------------------------------------------------------
    'The counterpart to the all-rejected path. Every measured cycle starts on
    'the requested backend and then fails to read, so nothing survives for a
    'different reason. The message must say so rather than naming a fallback
        PerfManager.Test_ForceWorkerEndpointReadFailures 4
        FailedReads = 99
        Rejected = 99
        On Error Resume Next
        Samples = PerfManager.MeasureOverhead_Samples(4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        RaisedNumber = Err.Number
        RaisedText = Err.Description
        Err.Clear
        On Error GoTo CleanFail

        Test_Assert_EqualLong CLng(ERR_CPM_MEASURE_NO_VALID_SAMPLES), RaisedNumber, _
            "An all-failed overhead run raises the no-valid-samples error"
        Test_Assert_EqualLong 4, FailedReads, _
            "Overhead failures are published before the raise"
        Test_Assert_EqualLong 0, Rejected, _
            "No rejection is reported for an all-failed overhead run"
        Test_Assert_EqualLong CLng(cPM_ReadQpcFailed), CLng(LastStatus), _
            "The published overhead status names the read failure"

    'The all-failed branch of the message helper must also use this API's noun
        Test_Assert_ContainsString RaisedText, "cycle", _
            "The all-failed overhead message says cycle"
        Test_Assert_ContainsString RaisedText, "produced a value", _
            "The all-failed overhead message reports failed reads"

'-------------------------------------------------------------------------------
' ASSERT THE EVIDENCE BOUNDARY AND SEAM RECOVERY
'-------------------------------------------------------------------------------
    'A blank-free routine still has one raise before classification: strict mode
        PerfManager.StrictMode = True
        PerfManager.Test_ForceWorkerStartReadFailures 1
        FailedReads = 99
        Rejected = 99
        On Error Resume Next
        Samples = PerfManager.MeasureOverhead_Samples(4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        RaisedNumber = Err.Number
        Err.Clear
        On Error GoTo CleanFail

        Test_Assert_EqualLong CLng(ERR_CPM_QPC_READ_FAILED), RaisedNumber, _
            "A strict overhead start failure raises ERR_CPM_QPC_READ_FAILED"
        Test_Assert_EqualLong -1, FailedReads, _
            "Overhead FailedReadsOut reads the not-published sentinel"
        Test_Assert_EqualLong -1, Rejected, _
            "Overhead RejectedSamplesOut reads the not-published sentinel"

    'Neither raise may leave a forced failure armed for the next caller
        PerfManager.StrictMode = False
        Samples = PerfManager.MeasureOverhead_Samples(4, 1, cPM_MethodQPC, _
            FailedReads, LastStatus, Rejected)
        Test_Assert_EqualLong 4, PerfManager.Stats_Count(Samples), _
            "The following overhead run is unaffected"
        Test_Assert_EqualLong 0, Rejected, "No overhead rejections leak past a raise"
        Test_Assert_EqualLong 0, FailedReads, "No overhead failures leak past a raise"

'-------------------------------------------------------------------------------
' ASSERT THE OUTPUTS REMAIN OPTIONAL
'-------------------------------------------------------------------------------
    'The pre-v1.4.0 call shape must still compile and behave
        Samples = PerfManager.MeasureOverhead_Samples(5, 1, cPM_MethodQPC)
        Test_Assert_EqualLong 5, PerfManager.Stats_Count(Samples), _
            "The three-argument overhead call is unchanged"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_MeasureOverhead_EvidenceContract" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_LegacyOverhead_ValidatedPath()

'
'-------------------------------------------------------------------------------
'                      TEST LEGACY OVERHEAD VALIDATED PATH
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts that OverheadMeasurement_Seconds averages only retained samples and
'   that OverheadMeasurement_Text degrades for the expected condition alone
'
' WHY THIS EXISTS
'   v1.3.0 accumulated every endpoint read into a running total and divided by
'   the requested iteration count. A failed non-strict read returns zero, so it
'   was added as a zero and still counted in the denominator, pulling the mean
'   down by exactly the proportion of reads that failed. The result looked like
'   a faster machine
'
'   A start fallback was retained too, so the figure could describe method 2
'   while claiming to describe the requested backend
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - A clean run returns a positive mean
'   - Endpoint failures no longer drag the mean toward zero
'   - An all-failed run raises rather than returning a meaningless number
'   - An all-rejected run raises with the fallback named
'   - The text formatter renders undefined(...) for that expected condition
'   - The text formatter carries the original description, so all-failed and
'     all-fallback read differently
'   - The text formatter propagates any other error unchanged
'   - A supplied numeric value still formats without measuring
'
' ERROR POLICY
'   Unexpected errors are recorded and the case continues through cleanup
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ContainsString, Test_Assert_EqualLong,
'     Test_Assert_InRangeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-30
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_LegacyOverhead_ValidatedPath"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim CleanMean       As Double                 'Mean from an undisturbed run
    Dim DegradedMean    As Double                 'Mean from a run with failures
    Dim Discarded       As Double                 'Value that must not be returned
    Dim TextOut         As String                 'Rendered overhead line
    Dim RaisedNumber    As Long                   'Trapped error number

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Measure: legacy overhead validity"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Non-strict, so failures and fallbacks return rather than raise per cycle
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' ASSERT A CLEAN MEAN
'-------------------------------------------------------------------------------
    'An undisturbed run must produce a positive, finite overhead figure
        CleanMean = PerfManager.OverheadMeasurement_Seconds(cPM_MethodQPC, 20)
        Test_Assert_True (CleanMean > 0#), _
            "A clean overhead mean is positive"
        Test_Assert_InRangeDouble 0#, 1#, CleanMean, _
            "A clean overhead mean is a plausible per-cycle cost"

'-------------------------------------------------------------------------------
' ASSERT FAILED READS NO LONGER DRAG THE MEAN DOWN
'-------------------------------------------------------------------------------
    'Half the measured reads fail. In v1.3.0 each contributed a zero while still
    'counting in the denominator, roughly halving the reported mean. The
    'validated path averages only what survived, so the figure stays comparable
        PerfManager.Test_ForceWorkerEndpointReadFailures 10
        DegradedMean = PerfManager.OverheadMeasurement_Seconds(cPM_MethodQPC, 20)
        Test_Assert_True (DegradedMean > 0#), _
            "A degraded overhead mean is still positive"
        Test_Assert_True (DegradedMean > CleanMean / 4#), _
            "Failed reads no longer pull the mean toward zero"

'-------------------------------------------------------------------------------
' ASSERT THE ALL-FAILED RAISE
'-------------------------------------------------------------------------------
    'Every measured read fails, so there is nothing to average. Returning zero
    'here would be a number with no measurement behind it
        PerfManager.Test_ForceWorkerEndpointReadFailures 5
        On Error Resume Next
        Discarded = PerfManager.OverheadMeasurement_Seconds(cPM_MethodQPC, 5)
        RaisedNumber = Err.Number
        Err.Clear
        On Error GoTo CleanFail
        Test_Assert_EqualLong CLng(ERR_CPM_MEASURE_NO_VALID_SAMPLES), RaisedNumber, _
            "An all-failed legacy overhead run raises"

'-------------------------------------------------------------------------------
' ASSERT THE ALL-REJECTED RAISE
'-------------------------------------------------------------------------------
    'Every measured cycle falls back instead, so the reads all succeed on the
    'wrong clock. v1.3.0 averaged those method-2 numbers and called them QPC
        PerfManager.Test_ForceWorkerStartReadFailures 5
        On Error Resume Next
        Discarded = PerfManager.OverheadMeasurement_Seconds(cPM_MethodQPC, 5)
        RaisedNumber = Err.Number
        Err.Clear
        On Error GoTo CleanFail
        Test_Assert_EqualLong CLng(ERR_CPM_MEASURE_NO_VALID_SAMPLES), RaisedNumber, _
            "An all-rejected legacy overhead run raises"

'-------------------------------------------------------------------------------
' ASSERT THE TEXT FORMATTER DEGRADES
'-------------------------------------------------------------------------------
    'A formatter should render the expected condition, not push it at its caller
        PerfManager.Test_ForceWorkerEndpointReadFailures 5
        TextOut = PerfManager.OverheadMeasurement_Text(cPM_MethodQPC, 5)
        Test_Assert_ContainsString TextOut, "undefined", _
            "All-failed overhead text renders undefined"
        Test_Assert_ContainsString TextOut, "produced a value", _
            "All-failed overhead text carries the read-failure reason"

    'The same rendering for a different cause must read differently, or the
    'formatter has discarded the distinction the counters exist to preserve
        PerfManager.Test_ForceWorkerStartReadFailures 5
        TextOut = PerfManager.OverheadMeasurement_Text(cPM_MethodQPC, 5)
        Test_Assert_ContainsString TextOut, "undefined", _
            "All-rejected overhead text renders undefined"
        Test_Assert_ContainsString TextOut, "fell back", _
            "All-rejected overhead text names the fallback instead"

'-------------------------------------------------------------------------------
' ASSERT THE FORMATTER STILL PROPAGATES OTHER ERRORS
'-------------------------------------------------------------------------------
    'Only the no-valid-samples condition is caught. An invalid argument is not
    'an undefined measurement, and hiding it would be worse than raising it
        PerfManager.StrictMode = True
        On Error Resume Next
        TextOut = PerfManager.OverheadMeasurement_Text(99, 5)
        RaisedNumber = Err.Number
        Err.Clear
        On Error GoTo CleanFail
        Test_Assert_EqualLong ERR_CPM_INVALID_START_METHOD, RaisedNumber, _
            "An invalid backend still raises from the text formatter (ERR_CPM_INVALID_START_METHOD)"
        Test_Assert_True RaisedNumber <> CLng(ERR_CPM_MEASURE_NO_VALID_SAMPLES), _
            "An invalid backend is not reported as an undefined measurement"
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' ASSERT A SUPPLIED VALUE STILL FORMATS WITHOUT MEASURING
'-------------------------------------------------------------------------------
    'The pre-existing shortcut must be untouched by any of the above. The
    'expected string is built with the same Format$ mask the property uses,
    'because Format$ honours the system decimal separator: hard-coding a period
    'would fail on any locale that writes 0,000001234
        TextOut = PerfManager.OverheadMeasurement_Text(cPM_MethodQPC, 5, 0.000001234)
        Test_Assert_ContainsString TextOut, Format$(0.000001234, "0.000000000"), _
            "A supplied overhead value is formatted directly"
        Test_Assert_True (InStr(1, TextOut, "undefined", vbBinaryCompare) = 0), _
            "A supplied value never renders as undefined"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_LegacyOverhead_ValidatedPath" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Measure_QualificationMatrix()

'
'-------------------------------------------------------------------------------
'                       TEST MEASURE QUALIFICATION MATRIX
'-------------------------------------------------------------------------------
' PURPOSE
'   Asserts the workbook-qualification rule across the workbook-name and
'   procedure-name shapes that reach it
'
' WHY THIS EXISTS
'   Before v1.4.0 the rule quoted the workbook name without escaping embedded
'   apostrophes, so a host named O'Brien.xlsm produced "'O'Brien.xlsm'!Proc".
'   The quoted section ends at the apostrophe, so the target did not resolve and
'   the measurement failed for a reason that had nothing to do with timing
'
'   The rule reads ThisWorkbook.Name, which this suite cannot rename. Asserting
'   only against the real host would leave every interesting case unexercised,
'   so the decision is exposed through Test_QualifyProcedureNameFor and checked
'   with names the host will never have
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Asserts ordinary, spaced, apostrophe-containing and combined workbook names,
'   the outer-space policy and the tab boundary it stops at, interior-space
'   preservation, and that an explicitly qualified target keeps its own quoting
'
' ERROR POLICY
'   Unexpected errors are recorded and the case continues through cleanup
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualString
'
' NOTES
'   String construction only. That a constructed target actually dispatches from
'   an apostrophe-named workbook needs a second workbook on disk, so it is
'   verified by hand and recorded in the release evidence for the exact commit
'
' Author: Daniele Penza
' Updated: 2026-08-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_Test.Test_Measure_QualificationMatrix"

    Dim PerfManager         As cPerformanceManager    'Class under test

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Measure: qualification matrix"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT WORKBOOK NAME SHAPES
'-------------------------------------------------------------------------------
    'An ordinary name still quotes exactly as before
        Test_Assert_EqualString "'Book1.xlsm'!Proc", _
            PerfManager.Test_QualifyProcedureNameFor("Book1.xlsm", "Proc"), _
            "Ordinary workbook name"

    'A name containing spaces still resolves, which the quoting already handled
        Test_Assert_EqualString "'PERFORMANCE MANAGER.xlsm'!Proc", _
            PerfManager.Test_QualifyProcedureNameFor("PERFORMANCE MANAGER.xlsm", "Proc"), _
            "Workbook name containing spaces"

    'The v1.4.0 fix: an embedded apostrophe is doubled, not left to end the quote
        Test_Assert_EqualString "'O''Brien.xlsm'!Proc", _
            PerfManager.Test_QualifyProcedureNameFor("O'Brien.xlsm", "Proc"), _
            "Workbook name containing an apostrophe"

    'Spaces and an apostrophe together
        Test_Assert_EqualString "'O''Brien Timing Tests.xlsm'!Proc", _
            PerfManager.Test_QualifyProcedureNameFor("O'Brien Timing Tests.xlsm", "Proc"), _
            "Workbook name containing spaces and an apostrophe"

    'More than one apostrophe, each escaped independently
        Test_Assert_EqualString "'O''Brien''s Book.xlsm'!Proc", _
            PerfManager.Test_QualifyProcedureNameFor("O'Brien's Book.xlsm", "Proc"), _
            "Workbook name containing two apostrophes"

'-------------------------------------------------------------------------------
' ASSERT SPACE POLICY
'-------------------------------------------------------------------------------
    'Leading and trailing spaces are removed from the procedure name
        Test_Assert_EqualString "'Book1.xlsm'!Proc", _
            PerfManager.Test_QualifyProcedureNameFor("Book1.xlsm", "  Proc  "), _
            "Outer spaces are normalized"

    'Trim$ removes space characters only, so a tab survives at either end. This
    'is the documented boundary, and it matches the blank check in
    'MeasureProcedure, which trims with the same function
        Test_Assert_EqualString "'Book1.xlsm'!" & vbTab & "Proc" & vbTab, _
            PerfManager.Test_QualifyProcedureNameFor("Book1.xlsm", vbTab & "Proc" & vbTab), _
            "Outer tabs are not normalized"

    'Interior spaces are preserved, because the caller meant something by them
        Test_Assert_EqualString "'Book1.xlsm'!My Proc", _
            PerfManager.Test_QualifyProcedureNameFor("Book1.xlsm", "My Proc"), _
            "Interior spaces are preserved"

'-------------------------------------------------------------------------------
' ASSERT EXPLICIT QUALIFICATION WINS
'-------------------------------------------------------------------------------
    'A target already containing "!" keeps its own quoting untouched
        Test_Assert_EqualString "'Other Book.xlsm'!Proc", _
            PerfManager.Test_QualifyProcedureNameFor("Book1.xlsm", "'Other Book.xlsm'!Proc"), _
            "Explicit qualification is preserved"

    'Including one the caller escaped itself, which must not be escaped twice
        Test_Assert_EqualString "'O''Brien.xlsm'!Proc", _
            PerfManager.Test_QualifyProcedureNameFor("Book1.xlsm", "'O''Brien.xlsm'!Proc"), _
            "Caller-escaped qualification is not re-escaped"

    'Outer spaces are normalized on the explicit branch as well
        Test_Assert_EqualString "'Other Book.xlsm'!Proc", _
            PerfManager.Test_QualifyProcedureNameFor("Book1.xlsm", "  'Other Book.xlsm'!Proc  "), _
            "Explicit target outer spaces are normalized"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Measure_QualificationMatrix" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Function Test_Measure_RaisesFor( _
    ByVal cPM As cPerformanceManager, _
    ByVal ProcedureName As String) _
    As Boolean
'
'-------------------------------------------------------------------------------
'                            TEST MEASURE RAISES FOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns TRUE when MeasureProcedure raises for the supplied name
'
' WHY THIS EXISTS
'   Isolating the On Error Resume Next block keeps the calling case readable and
'   stops a suppressed error leaking into later assertions
'
' INPUTS
'   cPM             - instance under test
'   ProcedureName   - name to attempt
'
' RETURNS
'   Boolean
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Discarded() As Double   'Discarded sample vector

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'Attempt the call and report whether it raised
        On Error Resume Next
        Discarded = cPM.MeasureProcedure(ProcedureName, 1, 0)
        Test_Measure_RaisesFor = (Err.Number <> 0)
        Err.Clear
        On Error GoTo 0

End Function

Private Sub Test_Measure_SurfacesWorkerReadFailures()

'
'-------------------------------------------------------------------------------
'                  TEST MEASURE SURFACES WORKER READ FAILURES
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that read failures inside the harness worker are reported to the
'   caller, and that the caller's own status is not overwritten
'
' WHY THIS EXISTS
'   The harness measures on an isolated worker that is released before the
'   sample vector is returned. Without explicit reporting, a run in which every
'   read failed is indistinguishable from a run of a procedure that does nothing
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ESTABLISH A CALLER MEASUREMENT TO PROTECT
'     - ASSERT A HEALTHY RUN REPORTS NO FAILURES
'     - ASSERT INJECTED WORKER FAILURES ARE COUNTED
'     - ASSERT THE CALLER STATE IS UNDISTURBED
'     - ASSERT THE INJECTION IS CLEARED
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Measure_SurfacesWorkerReadFailures"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Samples()       As Double                 'Per-run samples
    Dim FailedReads     As Long                   'Reported failure count
    Dim LastStatus      As cPM_ReadStatus         'Reported failure status
    Dim CallerET        As Double                 'Caller measurement to protect

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Measure: worker read failures are surfaced"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance in non-strict mode so failures return rather than raise
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' ESTABLISH A CALLER MEASUREMENT TO PROTECT
'-------------------------------------------------------------------------------
    'Take a real measurement on the caller instance
        PerfManager.StartTimer cPM_MethodQPC
        PerfManager.Pause 0.02, cPM_PauseSleep
        CallerET = PerfManager.ElapsedSeconds

'-------------------------------------------------------------------------------
' ASSERT A HEALTHY RUN REPORTS NO FAILURES
'-------------------------------------------------------------------------------
    'A normal run must report a clean outcome
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 4, 1, _
            cPM_MethodQPC, FailedReads, LastStatus)
        Test_Assert_EqualLong 0, FailedReads, _
            "A healthy harness run reports no failed reads"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(LastStatus), _
            "A healthy harness run reports cPM_ReadOK"

'-------------------------------------------------------------------------------
' ASSERT INJECTED WORKER FAILURES ARE COUNTED
'-------------------------------------------------------------------------------
    'Force two of the measured reads to fail inside the worker
        PerfManager.Test_ForceWorkerReadFailures 2
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 4, 1, _
            cPM_MethodQPC, FailedReads, LastStatus)

    'Assert the failures reached the caller
        Test_Assert_EqualLong 2, FailedReads, _
            "Injected worker read failures are counted"
        Test_Assert_EqualLong CLng(cPM_ReadQpcFailed), CLng(LastStatus), _
            "The reported status names the failure"

    'A failed read contributes no sample, so the vector is short by exactly the
    'number of failures. Storing the zero would make the failure look like the
    'fastest run in the set
        Test_Assert_EqualLong 2, PerfManager.Stats_Count(Samples), _
            "Failed reads are excluded from the sample vector"

'-------------------------------------------------------------------------------
' ASSERT THE CALLER STATE IS UNDISTURBED
'-------------------------------------------------------------------------------
    'The harness must not overwrite the caller's own measurement or status
        Test_Assert_ApproxDouble CallerET, PerfManager.ET, 0.000000001, _
            "The harness leaves the caller's cached ET untouched"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(PerfManager.LastReadStatus), _
            "The harness does not overwrite the caller's LastReadStatus"

'-------------------------------------------------------------------------------
' ASSERT THE INJECTION IS CLEARED
'-------------------------------------------------------------------------------
    'A later run must not inherit the previous injection
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 3, 1, _
            cPM_MethodQPC, FailedReads, LastStatus)
        Test_Assert_EqualLong 0, FailedReads, _
            "Worker fault injection does not leak into a later run"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Measure_SurfacesWorkerReadFailures" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Measure_DispatchMatchedBaseline()

'
'-------------------------------------------------------------------------------
'                    TEST MEASURE DISPATCH MATCHED BASELINE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that MeasureBaseline measures the dispatch path and that its cost
'   sits below a real workload measured the same way
'
' WHY THIS EXISTS
'   MeasureOverhead_Samples measures the timing cycle only and does not call
'   Application.Run, so subtracting it from a MeasureProcedure result removes the
'   wrong quantity. This case pins the difference between the two
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT THE BASELINE MEASURES SOMETHING REAL
'     - ASSERT THE BASELINE SITS BELOW A REAL WORKLOAD
'     - ASSERT SUBTRACTION YIELDS A SANE NET COST
'     - ASSERT A BLANK NAME RAISES WITH GUIDANCE
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_NonNegativeDouble, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_Measure_DispatchMatchedBaseline"

    Dim PerfManager As cPerformanceManager    'Class under test
    Dim Baseline()  As Double                 'Dispatch-matched baseline
    Dim Workload()  As Double                 'Real workload through the same path
    Dim Raised      As Boolean                'TRUE when the expected error was raised
    Dim Discarded() As Double                 'Discarded sample vector

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Measure: dispatch-matched baseline"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT THE BASELINE MEASURES SOMETHING REAL
'-------------------------------------------------------------------------------
    'An empty procedure still costs a dispatch
        Baseline = PerfManager.MeasureBaseline("cPM_Test_BaselineEmpty", 10, 2)
        Test_Assert_EqualLong 10, PerfManager.Stats_Count(Baseline), _
            "MeasureBaseline returns one sample per iteration"
        Test_Assert_NonNegativeDouble PerfManager.Stats_Min(Baseline), _
            "The dispatch baseline is nonnegative"

'-------------------------------------------------------------------------------
' ASSERT THE BASELINE SITS BELOW A REAL WORKLOAD
'-------------------------------------------------------------------------------
    'Measured the same way, an empty procedure must cost less than a real one
        Workload = PerfManager.MeasureProcedure("cPM_Test_Workload", 10, 2)
        Test_Assert_True (PerfManager.Stats_Median(Baseline) < PerfManager.Stats_Median(Workload)), _
            "The dispatch baseline is cheaper than a real workload"

'-------------------------------------------------------------------------------
' ASSERT SUBTRACTION YIELDS A SANE NET COST
'-------------------------------------------------------------------------------
    'Subtracting medians must leave a positive net workload cost
        Test_Assert_True ((PerfManager.Stats_Median(Workload) - PerfManager.Stats_Median(Baseline)) > 0#), _
            "Subtracting the baseline leaves a positive net cost"

'-------------------------------------------------------------------------------
' ASSERT A BLANK NAME RAISES WITH GUIDANCE
'-------------------------------------------------------------------------------
    'A blank name must explain what to create rather than failing bare
        Raised = False
        On Error Resume Next
        Discarded = PerfManager.MeasureBaseline(vbNullString, 1, 0)
        If Err.Number <> 0 Then
            Raised = True
            Err.Clear
        End If
        On Error GoTo CleanFail

    'Assert the blank name was rejected
        Test_Assert_True Raised, _
            "MeasureBaseline raises on a blank procedure name"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Measure_DispatchMatchedBaseline" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_LastReadStatus_AfterStrictFailure()

'
'-------------------------------------------------------------------------------
'                   TEST LASTREADSTATUS AFTER STRICT FAILURE
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that LastReadStatus describes the failed read after a strict-mode
'   error has been trapped
'
' WHY THIS EXISTS
'   Strict mode previously raised from inside the private reader, before the
'   status could be returned. The public operation had already reset
'   LastReadStatus to cPM_ReadOK, so a caller who trapped the error and then
'   inspected the status was told the last read succeeded
'
'   The error was never silent, but the two public surfaces disagreed, and the
'   one documented as authoritative was the one that lied
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ESTABLISH A GOOD MEASUREMENT TO PROTECT
'     - STRICT QPC ENDPOINT FAILURE
'     - STRICT METHOD-4 ENDPOINT FAILURE
'     - STRICT WRONG-FORMAT ENDPOINT
'     - STRICT FAILURE DURING CHECKPOINT
'     - ASSERT RECOVERY
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualLong, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_LastReadStatus_AfterStrictFailure"

    Dim PerfManager As cPerformanceManager    'Class under test
    Dim GoodET      As Double                 'Last good elapsed value
    Dim GoodT2      As Double                 'Last good end timestamp
    Dim CountBefore As Long                   'Checkpoint count before the failure
    Dim ErrNum      As Long                   'Trapped error number
    Dim Dummy       As Double                 'Discarded return value

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "LastReadStatus after a strict-mode failure"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance in strict mode
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = True

'-------------------------------------------------------------------------------
' ESTABLISH A GOOD MEASUREMENT TO PROTECT
'-------------------------------------------------------------------------------
    'Take a real measurement and retain it
        PerfManager.StartTimer cPM_MethodQPC
        PerfManager.Pause 0.02, cPM_PauseSleep
        GoodET = PerfManager.ElapsedSeconds
        GoodT2 = PerfManager.T2

    'Assert the baseline read reports success
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(PerfManager.LastReadStatus), _
            "A successful read reports cPM_ReadOK"

'-------------------------------------------------------------------------------
' STRICT QPC ENDPOINT FAILURE
'-------------------------------------------------------------------------------
    'Force the next QPC read to fail and trap the resulting error
        PerfManager.Test_ForceNextQPCReadFailure

        ErrNum = 0
        On Error Resume Next
        Dummy = PerfManager.ElapsedSeconds
        ErrNum = Err.Number
        Err.Clear
        On Error GoTo CleanFail

    'Assert the error still fires with the correct number
        Test_Assert_EqualLong ERR_CPM_QPC_READ_FAILED, ErrNum, _
            "A failed QPC read still raises in strict mode (ERR_CPM_QPC_READ_FAILED)"

    'This is the defect: the status must describe the failed read, not the one before
        Test_Assert_EqualLong CLng(cPM_ReadQpcFailed), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus reports the QPC failure after a strict raise"

    'Assert the raise happened before any cached value was disturbed
        Test_Assert_ApproxDouble GoodET, PerfManager.ET, 0.000000001, _
            "A strict failure leaves the cached ET untouched"
        Test_Assert_ApproxDouble GoodT2, PerfManager.T2, 0.000000001, _
            "A strict failure leaves the cached T2 untouched"

'-------------------------------------------------------------------------------
' STRICT METHOD-4 ENDPOINT FAILURE
'-------------------------------------------------------------------------------
    'Establish a method-4 session, then force its next read to fail
        PerfManager.StartTimer cPM_MethodSystemTime
        PerfManager.Pause 0.02, cPM_PauseSleep
        Dummy = PerfManager.ElapsedSeconds

        PerfManager.Test_ForceNextSystemTimeReadFailure

        ErrNum = 0
        On Error Resume Next
        Dummy = PerfManager.ElapsedSeconds
        ErrNum = Err.Number
        Err.Clear
        On Error GoTo CleanFail

    'Assert the specific condition is reported, not a generic one
        Test_Assert_EqualLong ERR_CPM_TIMEGETSYSTEMTIME_FAILED, ErrNum, _
            "A failed method-4 read still raises in strict mode (ERR_CPM_TIMEGETSYSTEMTIME_FAILED)"
        Test_Assert_EqualLong CLng(cPM_ReadSystemTimeFailed), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus reports the timeGetSystemTime failure"

'-------------------------------------------------------------------------------
' STRICT WRONG-FORMAT ENDPOINT
'-------------------------------------------------------------------------------
    'Force a wrong-format result and trap the error
        PerfManager.Test_ForceNextSystemTimeFormatInvalid

        ErrNum = 0
        On Error Resume Next
        Dummy = PerfManager.ElapsedSeconds
        ErrNum = Err.Number
        Err.Clear
        On Error GoTo CleanFail

    'Assert the format problem is distinguished from an outright read failure
        Test_Assert_EqualLong ERR_CPM_TIMEGETSYSTEMTIME_FORMAT, ErrNum, _
            "A wrong-format read still raises in strict mode (ERR_CPM_TIMEGETSYSTEMTIME_FORMAT)"
        Test_Assert_EqualLong CLng(cPM_ReadSystemTimeFormatInvalid), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus distinguishes a wrong format from a read failure"

'-------------------------------------------------------------------------------
' STRICT FAILURE DURING CHECKPOINT
'-------------------------------------------------------------------------------
    'Establish a QPC session with one good checkpoint
        PerfManager.StartTimer cPM_MethodQPC, False, "Strict run"
        PerfManager.Pause 0.02, cPM_PauseSleep
        PerfManager.Checkpoint "Phase 1"
        CountBefore = PerfManager.CheckpointCount

    'Force the checkpoint read to fail and trap the error
        PerfManager.Test_ForceNextQPCReadFailure

        ErrNum = 0
        On Error Resume Next
        PerfManager.Checkpoint "Phase 2 - should not be recorded"
        ErrNum = Err.Number
        Err.Clear
        On Error GoTo CleanFail

    'Assert the failure is reported through both surfaces
        Test_Assert_EqualLong ERR_CPM_QPC_READ_FAILED, ErrNum, _
            "A failed checkpoint read raises in strict mode (ERR_CPM_QPC_READ_FAILED)"
        Test_Assert_EqualLong CLng(cPM_ReadQpcFailed), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus reports the failed checkpoint read"

    'Assert the abandoned capture left the report untouched
        Test_Assert_EqualLong CountBefore, PerfManager.CheckpointCount, _
            "A strict checkpoint failure appends no row"

'-------------------------------------------------------------------------------
' ASSERT RECOVERY
'-------------------------------------------------------------------------------
    'A successful read afterwards must clear the status again
        Test_Assert_True (PerfManager.ElapsedSeconds > 0#), _
            "The next read succeeds normally"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(PerfManager.LastReadStatus), _
            "LastReadStatus resets to OK on a successful read"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_LastReadStatus_AfterStrictFailure" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Measure_ExcludesFailedSamples()

'
'-------------------------------------------------------------------------------
'                     TEST MEASURE EXCLUDES FAILED SAMPLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a failed read contributes no sample to the returned vector
'
' WHY THIS EXISTS
'   In non-strict mode a failed endpoint read returns zero. Recording that zero
'   would make the failure look like the fastest run in the set: Stats_Min would
'   return it, and on small samples the median would move too
'
'   A rare native failure would then be indistinguishable from a genuinely fast
'   iteration, which is the worst way for a benchmark to be wrong
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT A HEALTHY RUN IS UNAFFECTED
'     - ASSERT FAILED READS DO NOT ENTER THE VECTOR
'     - ASSERT THE STATISTICS ARE NOT POISONED
'     - ASSERT THE SHORTFALL IS SELF-DESCRIBING
'     - ASSERT A TOTAL FAILURE RAISES
'     - ASSERT THE CALLER IS UNDISTURBED AND INJECTION IS CLEARED
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_Measure_ExcludesFailedSamples"

    Dim PerfManager As cPerformanceManager    'Class under test
    Dim Samples()   As Double                 'Per-run samples
    Dim FailedReads As Long                   'Reported failure count
    Dim LastStatus  As cPM_ReadStatus         'Reported failure status
    Dim Raised      As Boolean                'TRUE when the expected error was raised

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Measure: failed reads are excluded from the vector"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance in non-strict mode, where a failed read
    'returns zero instead of raising
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = False

'-------------------------------------------------------------------------------
' ASSERT A HEALTHY RUN IS UNAFFECTED
'-------------------------------------------------------------------------------
    'Every iteration should contribute a sample when nothing fails
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 6, 1, _
            cPM_MethodQPC, FailedReads, LastStatus)
        Test_Assert_EqualLong 6, PerfManager.Stats_Count(Samples), _
            "A healthy run returns one sample per iteration"
        Test_Assert_EqualLong 0, FailedReads, _
            "A healthy run reports no failed reads"

'-------------------------------------------------------------------------------
' ASSERT FAILED READS DO NOT ENTER THE VECTOR
'-------------------------------------------------------------------------------
    'Force two of the six measured reads to fail
        PerfManager.Test_ForceWorkerReadFailures 2
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 6, 1, _
            cPM_MethodQPC, FailedReads, LastStatus)

    'The vector must be short by exactly the number of failures
        Test_Assert_EqualLong 4, PerfManager.Stats_Count(Samples), _
            "Failed reads contribute no sample to the vector"
        Test_Assert_EqualLong 2, FailedReads, _
            "The failure count is reported"
        Test_Assert_EqualLong CLng(cPM_ReadQpcFailed), CLng(LastStatus), _
            "The reported status names the failure"

'-------------------------------------------------------------------------------
' ASSERT THE STATISTICS ARE NOT POISONED
'-------------------------------------------------------------------------------
    'This is the defect: a stored zero would become the minimum
        Test_Assert_True (PerfManager.Stats_Min(Samples) > 0#), _
            "No zero-valued failed read survives as the minimum"
        Test_Assert_True (PerfManager.Stats_Median(Samples) > 0#), _
            "The median is computed only from real readings"

'-------------------------------------------------------------------------------
' ASSERT THE SHORTFALL IS SELF-DESCRIBING
'-------------------------------------------------------------------------------
    'Iterations minus the sample count is the measured-failure count
        Test_Assert_EqualLong 2, 6 - PerfManager.Stats_Count(Samples), _
            "The shortfall against Iterations is the failure count"

'-------------------------------------------------------------------------------
' ASSERT A TOTAL FAILURE RAISES
'-------------------------------------------------------------------------------
    'An empty vector is not a measurement, so it must not be returned
        PerfManager.Test_ForceWorkerReadFailures 4

        Raised = False
        On Error Resume Next
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 4, 1, _
            cPM_MethodQPC, FailedReads, LastStatus)
        If Err.Number <> 0 Then
            Raised = True
            Err.Clear
        End If
        On Error GoTo CleanFail

    'Assert the run was rejected rather than returning nothing
        Test_Assert_True Raised, _
            "A run in which every read failed raises"

'-------------------------------------------------------------------------------
' ASSERT THE CALLER IS UNDISTURBED AND INJECTION IS CLEARED
'-------------------------------------------------------------------------------
    'The harness must not overwrite the caller's own status
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(PerfManager.LastReadStatus), _
            "The harness does not overwrite the caller's LastReadStatus"

    'A later run must not inherit the previous injection
        Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 5, 1, _
            cPM_MethodQPC, FailedReads, LastStatus)
        Test_Assert_EqualLong 5, PerfManager.Stats_Count(Samples), _
            "A later run returns a full vector again"
        Test_Assert_EqualLong 0, FailedReads, _
            "Worker fault injection does not leak into a later run"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Measure_ExcludesFailedSamples" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Stats_DomainValidation()

'
'-------------------------------------------------------------------------------
'                         TEST STATS DOMAIN VALIDATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that the statistics accept only finite, non-negative timing
'   observations, and reject anything else at a single gate
'
' WHY THIS EXISTS
'   The statistics were documented as operating on any Double vector, while the
'   coefficient of variation already assumed positive timing data. A contract
'   broader than the implementation invites callers to rely on behavior that was
'   never designed
'
'   Rejecting out-of-domain data is not about Stats_Min breaking on negatives -
'   it does not. It is that a negative value means the vector is not a timing
'   vector, so every figure computed from it describes something the caller did
'   not intend
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT IN-DOMAIN DATA IS ACCEPTED
'     - ASSERT A NEGATIVE SAMPLE IS REJECTED BY EVERY ROUTINE
'     - ASSERT THE ERROR IDENTIFIES THE OFFENDING SAMPLE
'     - ASSERT HARNESS OUTPUT IS ALWAYS IN DOMAIN
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, Test_Stats_ErrorTextFor,
'     Test_Stats_MedianRaisesFor, Test_Stats_MinRaisesFor, Test_Stats_RaisesFor
'   - Test_Assert_ApproxDouble, Test_Assert_ContainsString, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Stats_DomainValidation"

    Dim PerfManager         As cPerformanceManager  'Class under test
    Dim Valid(1 To 4)       As Double               'In-domain vector
    Dim WithZero(1 To 3)    As Double               'Zero is in domain
    Dim WithNeg(1 To 3)     As Double               'Contains a negative value
    Dim SampleIndex         As Long                 'Loop index

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Statistics: supported domain"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance
        Set PerfManager = New cPerformanceManager

    'A plain, in-domain timing vector
        For SampleIndex = 1 To 4
            Valid(SampleIndex) = CDbl(SampleIndex) * 0.001
        Next SampleIndex

    'Zero is a legitimate observation: a operation can be too fast to resolve
        WithZero(1) = 0#
        WithZero(2) = 0.002
        WithZero(3) = 0.004

    'One negative value is enough to put the vector out of domain
        WithNeg(1) = 0.001
        WithNeg(2) = -0.002
        WithNeg(3) = 0.003

'-------------------------------------------------------------------------------
' ASSERT IN-DOMAIN DATA IS ACCEPTED
'-------------------------------------------------------------------------------
    'Ordinary timing vectors must be unaffected
        Test_Assert_ApproxDouble 0.001, PerfManager.Stats_Min(Valid), 0.000000001, _
            "An in-domain vector is accepted"

    'Zero is in domain, so a vector containing it must still compute
        Test_Assert_ApproxDouble 0#, PerfManager.Stats_Min(WithZero), 0.000000001, _
            "Zero is a valid timing observation"
        Test_Assert_ApproxDouble 0.002, PerfManager.Stats_Median(WithZero), 0.000000001, _
            "A vector containing zero still yields a median"

'-------------------------------------------------------------------------------
' ASSERT A NEGATIVE SAMPLE IS REJECTED BY EVERY ROUTINE
'-------------------------------------------------------------------------------
    'The gate is shared, so every statistic must reject the same vector
        Test_Assert_True Test_Stats_MinRaisesFor(PerfManager, WithNeg), _
            "Stats_Min rejects a negative sample"
        Test_Assert_True Test_Stats_MedianRaisesFor(PerfManager, WithNeg), _
            "Stats_Median rejects a negative sample"
        Test_Assert_True Test_Stats_RaisesFor(PerfManager, WithNeg), _
            "Stats_IsContaminated rejects a negative sample"

'-------------------------------------------------------------------------------
' ASSERT THE ERROR IDENTIFIES THE OFFENDING SAMPLE
'-------------------------------------------------------------------------------
    'A domain error is only actionable if it says which value is wrong
        Test_Assert_ContainsString Test_Stats_ErrorTextFor(PerfManager, WithNeg), "2", _
            "The domain error names the offending index"
        Test_Assert_ContainsString Test_Stats_ErrorTextFor(PerfManager, WithNeg), "negative", _
            "The domain error names the reason"

'-------------------------------------------------------------------------------
' ASSERT HARNESS OUTPUT IS ALWAYS IN DOMAIN
'-------------------------------------------------------------------------------
    'Whatever the harness returns must be usable by the statistics without
    'the caller having to sanitize it first
        Test_Assert_True (PerfManager.Stats_Min(PerfManager.MeasureOverhead_Samples(20, 2)) >= 0#), _
            "Harness output is always within the supported domain"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Stats_DomainValidation" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Function Test_Stats_MinRaisesFor( _
    ByVal cPM As cPerformanceManager, _
    ByRef Samples() As Double) _
    As Boolean
'
'-------------------------------------------------------------------------------
'                           TEST STATS MIN RAISES FOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns TRUE when Stats_Min raises for the supplied vector
'
' INPUTS
'   cPM       - instance under test
'   Samples   - vector to attempt
'
' RETURNS
'   Boolean
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Discarded   As Double   'Discarded return value

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'The callers supply negative samples: require the documented domain error (#76)
        On Error Resume Next
        Discarded = cPM.Stats_Min(Samples)
        Test_Stats_MinRaisesFor = (Err.Number = ERR_CPM_STATS_OUT_OF_DOMAIN)
        Err.Clear
        On Error GoTo 0

End Function

Private Function Test_Stats_MedianRaisesFor( _
    ByVal cPM As cPerformanceManager, _
    ByRef Samples() As Double) _
    As Boolean
'
'-------------------------------------------------------------------------------
'                         TEST STATS MEDIAN RAISES FOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns TRUE when Stats_Median raises for the supplied vector
'
' INPUTS
'   cPM       - instance under test
'   Samples   - vector to attempt
'
' RETURNS
'   Boolean
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Discarded   As Double   'Discarded return value

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'The callers supply negative samples: require the documented domain error (#76)
        On Error Resume Next
        Discarded = cPM.Stats_Median(Samples)
        Test_Stats_MedianRaisesFor = (Err.Number = ERR_CPM_STATS_OUT_OF_DOMAIN)
        Err.Clear
        On Error GoTo 0

End Function

Private Function Test_Stats_ErrorTextFor( _
    ByVal cPM As cPerformanceManager, _
    ByRef Samples() As Double) _
    As String
'
'-------------------------------------------------------------------------------
'                           TEST STATS ERROR TEXT FOR
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the description raised by Stats_Min for the supplied vector
'
' WHY THIS EXISTS
'   A domain error is only actionable if it identifies the offending sample, so
'   the message content is worth asserting rather than only the fact of a raise
'
' INPUTS
'   cPM       - instance under test
'   Samples   - vector to attempt
'
' RETURNS
'   String
'
' Author: Daniele Penza
' Updated: 2026-08-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Discarded   As Double   'Discarded return value

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'Attempt the call and capture the description
        On Error Resume Next
        Discarded = cPM.Stats_Min(Samples)
        Test_Stats_ErrorTextFor = Err.Description
        Err.Clear
        On Error GoTo 0

End Function

Private Sub Test_Method3_AlignTimeout_PeriodRollback()

'
'-------------------------------------------------------------------------------
'                  TEST METHOD 3 ALIGN TIMEOUT PERIOD ROLLBACK
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that a failed aligned method-3 start releases only the 1 ms
'   multimedia timer period it acquired itself, and that ResetEnvironment stays
'   balanced and idempotent (#31)
'
' WHY THIS EXISTS
'   An aligned method-3 start calls timeBeginPeriod(1) before it waits for the
'   next timeGetTime tick. When that wait times out in strict mode the session
'   is rolled back, but the period used to stay held until ResetEnvironment or
'   Class_Terminate. A real clock never stalls, so the timeout is forced with
'   the one-shot Test_ForceNextAlignmentTimeout seam
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - A FAILED START RELEASES THE PERIOD IT ACQUIRED
'     - A PERIOD HELD BEFORE THE ATTEMPT IS KEPT
'     - RESET ENVIRONMENT STAYS BALANCED AND IDEMPOTENT
'     - NON-STRICT TIMEOUT KEEPS THE REQUEST, AS BEFORE
'     - THE SEAM WAS ONE-SHOT
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_EqualBoolean, Test_Assert_EqualLong,
'     Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-03
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Method3_AlignTimeout_PeriodRollback"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim RaisedNumber    As Long                   'Error number raised by the rejected start
    Dim RaisedSource    As String                 'Error source raised by the rejected start
    Dim T1Before        As Double                 'Start timestamp of the protected session

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Method 3 aligned-start timeout releases only the timer period it acquired"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Create a fresh class instance in strict mode
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = True

    'A fresh instance has requested nothing
        Test_Assert_EqualBoolean False, PerfManager.Test_TimerPeriodHeld, _
            "A new instance holds no timer period"

'-------------------------------------------------------------------------------
' A FAILED START RELEASES THE PERIOD IT ACQUIRED
'-------------------------------------------------------------------------------
    'Force the next alignment to time out, then attempt an aligned method-3 start
        PerfManager.Test_ForceNextAlignmentTimeout
        RaisedNumber = 0
        RaisedSource = vbNullString
        On Error Resume Next
        PerfManager.StartTimer cPM_MethodTimeGetTime, True
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        Err.Clear
        On Error GoTo CleanFail

    'The original error reaches the caller unchanged
        Test_Assert_EqualLong CLng(ERR_CPM_ALIGN_TICK_TIMEOUT), RaisedNumber, _
            "A strict aligned method-3 timeout raises ERR_CPM_ALIGN_TICK_TIMEOUT"
        Test_Assert_EqualString "cPerformanceManager.Timestamp_TryGetNextSeconds", RaisedSource, _
            "The raised error still names the helper that timed out"
    'Nothing was committed, and the side effect was rolled back with the state
        Test_Assert_EqualBoolean False, PerfManager.HasActiveSession, _
            "The failed start commits no session"
        Test_Assert_EqualBoolean False, PerfManager.Test_TimerPeriodHeld, _
            "The failed start releases the timer period it acquired"

'-------------------------------------------------------------------------------
' A PERIOD HELD BEFORE THE ATTEMPT IS KEPT
'-------------------------------------------------------------------------------
    'A successful aligned method-3 start holds the period for its session
        PerfManager.StartTimer cPM_MethodTimeGetTime, True, "Held period"
        T1Before = PerfManager.T1
        Test_Assert_EqualBoolean True, PerfManager.Test_TimerPeriodHeld, _
            "A successful aligned method-3 start holds the timer period"

    'A later failed attempt must not release the earlier request
        PerfManager.Test_ForceNextAlignmentTimeout
        RaisedNumber = 0
        On Error Resume Next
        PerfManager.StartTimer cPM_MethodTimeGetTime, True
        RaisedNumber = Err.Number
        Err.Clear
        On Error GoTo CleanFail

        Test_Assert_EqualLong CLng(ERR_CPM_ALIGN_TICK_TIMEOUT), RaisedNumber, _
            "The second forced timeout raises in strict mode"
        Test_Assert_EqualBoolean True, PerfManager.Test_TimerPeriodHeld, _
            "A period held before the attempt is not released twice"
        Test_Assert_EqualBoolean True, PerfManager.HasActiveSession, _
            "The previous session is still active"
        Test_Assert_EqualLong CLng(cPM_MethodTimeGetTime), CLng(PerfManager.ActiveMethodID), _
            "The previous backend binding is unchanged"
        Test_Assert_ApproxDouble PerfManager.T1, T1Before, 0.000000001, _
            "The previous start timestamp is unchanged"
        Test_Assert_EqualString "Held period", PerfManager.RunLabel, _
            "The previous run label is unchanged"

'-------------------------------------------------------------------------------
' RESET ENVIRONMENT STAYS BALANCED AND IDEMPOTENT
'-------------------------------------------------------------------------------
    'One release for the one outstanding request
        PerfManager.ResetEnvironment
        Test_Assert_EqualBoolean False, PerfManager.Test_TimerPeriodHeld, _
            "ResetEnvironment releases the held timer period"
    'A second call has nothing left to release
        PerfManager.ResetEnvironment
        Test_Assert_EqualBoolean False, PerfManager.Test_TimerPeriodHeld, _
            "A second ResetEnvironment is a balanced no-op"

'-------------------------------------------------------------------------------
' NON-STRICT TIMEOUT KEEPS THE REQUEST, AS BEFORE
'-------------------------------------------------------------------------------
    'Non-strict mode settles for a current timestamp and starts the session
        PerfManager.StrictMode = False
        PerfManager.Test_ForceNextAlignmentTimeout
        PerfManager.StartTimer cPM_MethodTimeGetTime, True
        Test_Assert_EqualLong CLng(cPM_MethodTimeGetTime), CLng(PerfManager.ActiveMethodID), _
            "A non-strict forced timeout still binds method 3"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(PerfManager.LastReadStatus), _
            "A non-strict forced timeout settles without a read failure"
        Test_Assert_EqualBoolean True, PerfManager.Test_TimerPeriodHeld, _
            "A successful non-strict start keeps the timer period"

'-------------------------------------------------------------------------------
' THE SEAM WAS ONE-SHOT
'-------------------------------------------------------------------------------
    'An ordinary strict aligned start succeeds once no timeout is armed
        PerfManager.StrictMode = True
        PerfManager.StartTimer cPM_MethodTimeGetTime, True, "Ordinary aligned run"
        Test_Assert_EqualString "Ordinary aligned run", PerfManager.RunLabel, _
            "An ordinary aligned method-3 start succeeds after the forced timeouts"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any environment changes held by the instance on a best-effort basis
        On Error Resume Next
        If Not PerfManager Is Nothing Then
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        End If
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Method3_AlignTimeout_PeriodRollback" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Measure_ValidationDisarmsWorkerFaults()

'
'-------------------------------------------------------------------------------
'                   TEST MEASUREMENT VALIDATION SEAM CLEANUP
'-------------------------------------------------------------------------------
' PURPOSE
'   A rejected measurement must not leave either worker-failure seam armed.
'
' WHY THIS EXISTS
'   Blank procedure/baseline names used to raise before the cleanup boundary.
'   Check empty and whitespace names plus strict invalid-method errors through
'   all three measurement entry points, then measure on the same instance.
'
' INPUTS
'   None.
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - ASSERT VALIDATION AND FOLLOWING CLEAN RUN
'   At CleanExit it resets and releases PerfManager on a best-effort basis (On
'   Error Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-08
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Measure_ValidationDisarmsWorkerFaults"

    Dim PerfManager     As cPerformanceManager    'Instance under test
    Dim Samples()       As Double                 'Returned measurement vector
    Dim Scenario        As Long                   'Validation path under test
    Dim RaisedNumber    As Long                   'Original validation error
    Dim ExpectedNumber  As Long                   'Contractual validation error
    Dim FailedReads     As Long                   'Failure output or sentinel
    Dim Rejected        As Long                   'Rejection output or sentinel
    Dim LastStatus      As cPM_ReadStatus         'Status output
    Dim Context         As String                 'Assertion scenario label

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
        Case_Begin "Measure: validation disarms worker faults"
        On Error GoTo CleanFail
        Set PerfManager = New cPerformanceManager

'-------------------------------------------------------------------------------
' ASSERT VALIDATION AND FOLLOWING CLEAN RUN
'-------------------------------------------------------------------------------
        For Scenario = 1 To 7
            Context = "Validation scenario " & CStr(Scenario) & ": "
            PerfManager.StrictMode = True
            PerfManager.Test_ForceWorkerStartReadFailures 1
            PerfManager.Test_ForceWorkerEndpointReadFailures 1
            FailedReads = 99
            Rejected = 99
            LastStatus = cPM_ReadElapsedInvalid
            ExpectedNumber = ERR_CPM_INVALID_START_METHOD
            Err.Clear
            On Error Resume Next
            Select Case Scenario ' style-ignore: CaseElse
                Case 1, 2
                    ExpectedNumber = ERR_CPM_MEASURE_BLANK_PROC
                    If Scenario = 1 Then
                        Samples = PerfManager.MeasureProcedure("", 3, 0, cPM_MethodQPC, _
                            FailedReads, LastStatus, Rejected)
                    Else
                        Samples = PerfManager.MeasureProcedure("   ", 3, 0, cPM_MethodQPC, _
                            FailedReads, LastStatus, Rejected)
                    End If
                Case 3, 4
                    ExpectedNumber = ERR_CPM_MEASURE_NO_BASELINE
                    If Scenario = 3 Then
                        Samples = PerfManager.MeasureBaseline("", 3, 0, cPM_MethodQPC, _
                            FailedReads, LastStatus, Rejected)
                    Else
                        Samples = PerfManager.MeasureBaseline("   ", 3, 0, cPM_MethodQPC, _
                            FailedReads, LastStatus, Rejected)
                    End If
                Case 5
                    Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 3, 0, -1, FailedReads, LastStatus, Rejected)
                Case 6
                    Samples = PerfManager.MeasureBaseline("cPM_Test_BaselineEmpty", 3, 0, -1, FailedReads, LastStatus, Rejected)
                Case 7
                    Samples = PerfManager.MeasureOverhead_Samples(3, 0, -1, FailedReads, LastStatus, Rejected)
            End Select
            RaisedNumber = Err.Number
            Err.Clear
            On Error GoTo CleanFail
            Test_Assert_EqualLong ExpectedNumber, RaisedNumber, Context & "original validation error preserved"
            Test_Assert_EqualLong -1, FailedReads, Context & "failed reads remain unpublished"
            Test_Assert_EqualLong -1, Rejected, Context & "rejections remain unpublished"
            Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(LastStatus), Context & "status sentinel preserved"

            'Non-strict next call exposes leaked faults as losses rather than stopping the case
            PerfManager.StrictMode = False
            Samples = PerfManager.MeasureProcedure("cPM_Test_Workload", 3, 0, cPM_MethodQPC, _
                FailedReads, LastStatus, Rejected)
            Test_Assert_EqualLong 3, PerfManager.Stats_Count(Samples), Context & "next run retains all samples"
            Test_Assert_EqualLong 0, FailedReads, Context & "endpoint fault did not leak"
            Test_Assert_EqualLong 0, Rejected, Context & "start fault did not leak"
            Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(LastStatus), Context & "next run is clean"
        Next Scenario

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
        On Error Resume Next
        If Not PerfManager Is Nothing Then PerfManager.ResetEnvironment
        Set PerfManager = Nothing
        On Error GoTo 0
        Case_Finalize
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
        RecordUnexpectedError "Test_Measure_ValidationDisarmsWorkerFaults" ' style-ignore: ErrorCapture
        Resume CleanExit

End Sub

Private Sub Test_AlignLoop_QpcInjection()

'
'-------------------------------------------------------------------------------
'                         TEST ALIGN LOOP QPC INJECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the QPC next-tick alignment branches that follow a successful
'   initial read: a failed loop read and an exhausted spin guard, each in
'   strict and non-strict mode (#44)
'
' WHY THIS EXISTS
'   The initial-read failure is covered by the #2 fault-injection cases. The
'   later branches were unreachable until the one-shot loop-read and timeout
'   seams existed
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - RUN THE INJECTED ALIGNMENT SCENARIOS
'   At CleanExit it calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, AlignInjection_Check
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-11
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_AlignLoop_QpcInjection"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "QPC alignment: loop-read failure and spin-guard timeout, strict and non-strict"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' RUN THE INJECTED ALIGNMENT SCENARIOS
'-------------------------------------------------------------------------------
    'Loop-read failure: strict raises the read error; non-strict falls back to method 2
        AlignInjection_Check cPM_MethodQPC, True, True, ERR_CPM_QPC_READ_FAILED, vbNullString, _
            cPM_MethodQPC, cPM_ReadOK, "QPC loop-read failure, strict"
        AlignInjection_Check cPM_MethodQPC, True, False, 0, vbNullString, _
            cPM_MethodTickCount, cPM_ReadFallbackToMethod2, _
            "QPC loop-read failure, non-strict"
    'Timeout: strict raises from the QPC helper; non-strict keeps the valid initial tick
        AlignInjection_Check cPM_MethodQPC, False, True, ERR_CPM_ALIGN_TICK_TIMEOUT, _
            "cPerformanceManager.QPC_TryGetNextTick", _
            cPM_MethodQPC, cPM_ReadOK, "QPC timeout, strict"
        AlignInjection_Check cPM_MethodQPC, False, False, 0, vbNullString, _
            cPM_MethodQPC, cPM_ReadOK, "QPC timeout, non-strict"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_AlignLoop_QpcInjection" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_AlignLoop_SystemTimeInjection()

'
'-------------------------------------------------------------------------------
'                     TEST ALIGN LOOP SYSTEM TIME INJECTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates the method-4 (timeGetSystemTime) next-tick alignment branches
'   that follow a successful initial read: a failed loop read and an exhausted
'   spin guard, each in strict and non-strict mode (#44)
'
' WHY THIS EXISTS
'   As for QPC: the initial-read failure is covered by #2, and the later
'   branches need the one-shot loop-read and timeout seams
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - RUN THE INJECTED ALIGNMENT SCENARIOS
'   At CleanExit it calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError, AlignInjection_Check
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-11
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_Test.Test_AlignLoop_SystemTimeInjection"

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Method-4 alignment: loop-read failure and spin-guard timeout, strict and non-strict"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail

'-------------------------------------------------------------------------------
' RUN THE INJECTED ALIGNMENT SCENARIOS
'-------------------------------------------------------------------------------
    'Loop-read failure: strict raises the read error; non-strict falls back to method 2
        AlignInjection_Check cPM_MethodSystemTime, True, True, ERR_CPM_TIMEGETSYSTEMTIME_FAILED, _
            vbNullString, cPM_MethodSystemTime, cPM_ReadOK, _
            "Method-4 loop-read failure, strict"
        AlignInjection_Check cPM_MethodSystemTime, True, False, 0, vbNullString, _
            cPM_MethodTickCount, cPM_ReadFallbackToMethod2, _
            "Method-4 loop-read failure, non-strict"
    'Timeout: strict raises from the generic helper; non-strict settles on a current timestamp
        AlignInjection_Check cPM_MethodSystemTime, False, True, ERR_CPM_ALIGN_TICK_TIMEOUT, _
            "cPerformanceManager.Timestamp_TryGetNextSeconds", _
            cPM_MethodSystemTime, cPM_ReadOK, "Method-4 timeout, strict"
        AlignInjection_Check cPM_MethodSystemTime, False, False, 0, vbNullString, _
            cPM_MethodSystemTime, cPM_ReadOK, "Method-4 timeout, non-strict"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_AlignLoop_SystemTimeInjection" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub AlignInjection_Check( _
    ByVal Method As cPM_TimerMethod, _
    ByVal InjectLoopRead As Boolean, _
    ByVal StrictRun As Boolean, _
    ByVal ExpectedNumber As Long, _
    ByVal ExpectedSource As String, _
    ByVal ExpectedMethod As cPM_TimerMethod, _
    ByVal ExpectedStatus As cPM_ReadStatus, _
    ByVal Context As String)
'
'-------------------------------------------------------------------------------
'                             ALIGN INJECTION CHECK
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs one injected aligned start against a protected session and asserts the
'   outcome, then proves every seam self-cleared (#44)
'
' WHY THIS EXISTS
'   The eight QPC and method-4 scenarios share one contract. Named without the
'   Test_ prefix, so the case-wiring check does not count it as a case
'
' INPUTS
'   Method          Backend of the injected aligned start
'   InjectLoopRead  TRUE => fail the first loop read; FALSE => force a timeout
'   StrictRun       Strict mode of the injected start
'   ExpectedNumber  Strict only: the error the start must raise
'   ExpectedSource  Strict only: the error source, or blank to skip that check
'   ExpectedMethod  Non-strict only: the backend the new session binds
'   ExpectedStatus  Non-strict only: the LastReadStatus it publishes
'   Context         Prefix for assertion messages
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Commits a strict cPM_MethodTickCount session labelled Protected and
'     records its T1
'   - Sets StrictMode to StrictRun, arms the one-shot loop-read failure when
'     InjectLoopRead is True or the alignment timeout otherwise, and starts an
'     aligned Method session labelled Injected under On Error Resume Next,
'     capturing Err
'   - Strict run: asserts ExpectedNumber, the source and the spin-guard text
'     when ExpectedSource is not blank, and that the protected session,
'     backend, T1 and run label are unchanged
'   - Non-strict run: asserts that nothing was raised, the ExpectedMethod
'     binding, the ExpectedStatus, the Injected label and a positive T1
'   - Starts an ordinary strict aligned session and asserts that it binds
'     Method and reads cleanly
'   - Resets the environment and releases the instance
'
' ERROR POLICY
'   The injected start runs under On Error Resume Next; its error is captured
'   and asserted, then On Error GoTo 0 restores normal handling. There is no
'   handler, so any other error propagates to the calling case
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Test_Assert_ApproxDouble, Test_Assert_ContainsString,
'     Test_Assert_EqualBoolean, Test_Assert_EqualLong, Test_Assert_EqualString,
'     Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-11
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.AlignInjection_Check"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim T1Before        As Double                 'Start of the protected session
    Dim RaisedNumber    As Long                   'Error number of the injected start
    Dim RaisedSource    As String                 'Error source of the injected start
    Dim RaisedText      As String                 'Error description of the injected start

'-------------------------------------------------------------------------------
' COMMIT A SESSION TO PROTECT
'-------------------------------------------------------------------------------
        Set PerfManager = New cPerformanceManager
        PerfManager.StrictMode = True
        PerfManager.StartTimer cPM_MethodTickCount, False, "Protected"
        T1Before = PerfManager.T1

'-------------------------------------------------------------------------------
' INJECT AND START
'-------------------------------------------------------------------------------
        PerfManager.StrictMode = StrictRun
        If InjectLoopRead Then
            PerfManager.Test_ForceNextAlignmentLoopReadFailure
        Else
            PerfManager.Test_ForceNextAlignmentTimeout
        End If
        On Error Resume Next
        PerfManager.StartTimer Method, True, "Injected"
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        RaisedText = Err.Description
        Err.Clear
        On Error GoTo 0

'-------------------------------------------------------------------------------
' ASSERT THE OUTCOME
'-------------------------------------------------------------------------------
        If StrictRun Then
            Test_Assert_EqualLong ExpectedNumber, RaisedNumber, Context & ": raises the expected error"
            If Len(ExpectedSource) > 0 Then
                Test_Assert_EqualString ExpectedSource, RaisedSource, _
                    Context & ": the error names the helper that timed out"
                Test_Assert_ContainsString RaisedText, "spin guard", _
                    Context & ": the description names the spin guard"
            End If
            'The previous session survives, so no failed or sentinel start was committed
            Test_Assert_EqualBoolean True, PerfManager.HasActiveSession, Context & ": the previous session is active"
            Test_Assert_EqualLong CLng(cPM_MethodTickCount), CLng(PerfManager.ActiveMethodID), _
                Context & ": the previous backend binding is unchanged"
            Test_Assert_ApproxDouble T1Before, PerfManager.T1, 0.000000001, Context & ": the previous start is unchanged"
            Test_Assert_EqualString "Protected", PerfManager.RunLabel, Context & ": the previous run label is unchanged"
        Else
            Test_Assert_EqualLong 0, RaisedNumber, Context & ": does not raise"
            Test_Assert_EqualLong CLng(ExpectedMethod), CLng(PerfManager.ActiveMethodID), _
                Context & ": binds the documented backend"
            Test_Assert_EqualLong CLng(ExpectedStatus), CLng(PerfManager.LastReadStatus), _
                Context & ": publishes the documented status"
            Test_Assert_EqualString "Injected", PerfManager.RunLabel, Context & ": commits the new session"
            Test_Assert_True PerfManager.T1 > 0#, Context & ": commits a real start timestamp, not a sentinel"
        End If

'-------------------------------------------------------------------------------
' EVERY SEAM SELF-CLEARED
'-------------------------------------------------------------------------------
        PerfManager.StrictMode = True
        PerfManager.StartTimer Method, True, "Ordinary"
        Test_Assert_EqualLong CLng(Method), CLng(PerfManager.ActiveMethodID), _
            Context & ": an ordinary aligned start binds its backend afterwards"
        Test_Assert_EqualLong CLng(cPM_ReadOK), CLng(PerfManager.LastReadStatus), _
            Context & ": an ordinary aligned start reads cleanly afterwards"

'-------------------------------------------------------------------------------
' CLEANUP
'-------------------------------------------------------------------------------
        PerfManager.ResetEnvironment
        Set PerfManager = Nothing

End Sub

Private Sub Test_TW_KeySeed_Boundaries()

'
'-------------------------------------------------------------------------------
'                          TEST TW KEY SEED BOUNDARIES
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that shared TW instance keys keep their format past the Long
'   boundary, stay distinct for live registrations, are not rewound by
'   PM_TW_EndAllSessions, and fail explicitly when the key space is exhausted
'   (#35)
'
' WHY THIS EXISTS
'   The key seed was a Long, so the key after 2,147,483,647 raised an
'   unhandled overflow. The boundary lies billions of keys away, so the seed
'   is positioned with PM_TW_Test_SetKeySeed
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - KEYS ACROSS THE LONG BOUNDARY
'     - EMERGENCY RECOVERY DOES NOT REWIND THE SEED
'     - EXHAUSTION IS EXPLICIT
'   At CleanExit it resets and releases PerfManagerA and PerfManagerB, ends
'   every shared TW session and restores the previous TW key seed when the case
'   replaced it on a best-effort basis (On Error Resume Next), then calls
'   Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_cPM_TimeWasters: PM_TW_ActiveCount, PM_TW_EndAllSessions,
'     PM_TW_NewInstanceKey, PM_TW_Test_SetKeySeed, its TW error constants
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_EqualLong, Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-10
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_TW_KeySeed_Boundaries"

    Dim PerfManagerA    As cPerformanceManager    'First instance keyed past the boundary
    Dim PerfManagerB    As cPerformanceManager    'Second instance keyed past the boundary
    Dim PreviousSeed    As Double                 'Seed to restore after the case
    Dim SeedReplaced    As Boolean                'TRUE once the seed was positioned
    Dim KeyText         As String                 'Key issued by the manager
    Dim RaisedNumber    As Long                   'Error number raised at exhaustion
    Dim RaisedSource    As String                 'Error source raised at exhaustion

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "TW instance keys continue past the Long boundary and fail explicitly at exhaustion"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Start from a clean shared baseline
        PM_TW_EndAllSessions
    'Position the seed one below the largest Long
        PreviousSeed = PM_TW_Test_SetKeySeed(2147483646#)
        SeedReplaced = True

'-------------------------------------------------------------------------------
' KEYS ACROSS THE LONG BOUNDARY
'-------------------------------------------------------------------------------
        Test_Assert_EqualString "cPM#2147483647", PM_TW_NewInstanceKey(), _
            "The largest Long seed issues its key in the usual format"
        Test_Assert_EqualString "cPM#2147483648", PM_TW_NewInstanceKey(), _
            "Key issuance continues past the Long boundary"

    'Two instances keyed past the boundary register as distinct sessions
        Set PerfManagerA = New cPerformanceManager
        PerfManagerA.StrictMode = False
        PerfManagerA.TW_Turn_OFF
        Set PerfManagerB = New cPerformanceManager
        PerfManagerB.StrictMode = False
        PerfManagerB.TW_Turn_OFF
        Test_Assert_EqualLong 2, PM_TW_ActiveCount(), _
            "Instances keyed past the boundary register separately"
        PerfManagerB.TW_Turn_ON
        PerfManagerA.TW_Turn_ON
        Test_Assert_EqualLong 0, PM_TW_ActiveCount(), _
            "Both sessions end cleanly"

'-------------------------------------------------------------------------------
' EMERGENCY RECOVERY DOES NOT REWIND THE SEED
'-------------------------------------------------------------------------------
    'The two instances took 2,147,483,649 and 2,147,483,650
        PM_TW_EndAllSessions
        Test_Assert_EqualString "cPM#2147483651", PM_TW_NewInstanceKey(), _
            "PM_TW_EndAllSessions does not rewind the key seed"

'-------------------------------------------------------------------------------
' EXHAUSTION IS EXPLICIT
'-------------------------------------------------------------------------------
    'The last key of the space is still issued in full digits
        PM_TW_Test_SetKeySeed 999999999999999#
        Test_Assert_EqualString "cPM#1000000000000000", PM_TW_NewInstanceKey(), _
            "The last key of the space is issued in full digits"

    'The next request is refused with a named error, not an overflow
        RaisedNumber = 0
        RaisedSource = vbNullString
        On Error Resume Next
        KeyText = PM_TW_NewInstanceKey()
        RaisedNumber = Err.Number
        RaisedSource = Err.Source
        Err.Clear
        On Error GoTo CleanFail
        Test_Assert_EqualLong CLng(ERR_TW_KEY_SPACE_EXHAUSTED), RaisedNumber, _
            "An exhausted key space raises ERR_TW_KEY_SPACE_EXHAUSTED"
        Test_Assert_EqualString "M_cPM_TimeWasters.PM_TW_NewInstanceKey", RaisedSource, _
            "The exhaustion error names the issuing routine"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release the instances, then restore the seed: no key issued here is live
        On Error Resume Next
        If Not PerfManagerA Is Nothing Then
            PerfManagerA.ResetEnvironment
            Set PerfManagerA = Nothing
        End If
        If Not PerfManagerB Is Nothing Then
            PerfManagerB.ResetEnvironment
            Set PerfManagerB = Nothing
        End If
        PM_TW_EndAllSessions
        If SeedReplaced Then PM_TW_Test_SetKeySeed PreviousSeed
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_TW_KeySeed_Boundaries" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Demo_ButtonFallbackAction()

'
'-------------------------------------------------------------------------------
'                       TEST DEMO BUTTON FALLBACK ACTION
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that every demo-builder path that creates a button without an
'   action macro assigns DEMO_DemoButton_NotAssigned, and that its message
'   names the button (#73)
'
' WHY THIS EXISTS
'   The builder assigned a fallback macro that did not exist, so such a
'   button raised Excel's "Cannot run the macro" error. Clicking a button is
'   interactive and the fallback shows a modal message, so this case checks
'   the assignment and the message text; the click itself stays a manual
'   check
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - BUILD BUTTONS THROUGH EVERY FALLBACK PATH
'     - THE MESSAGE NAMES THE BUTTON
'   At CleanExit it deletes the test buttons on a best-effort basis (On Error
'   Resume Next), releases WS, then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
' DEPENDENCIES
'   - M_DEMO_BUILDER: DEMO_Add_ButtonGrid, DEMO_Add_DemoButton,
'     DEMO_DemoButton_NotAssignedText
'   - Case_Begin, Case_Finalize, RecordUnexpectedError,
'     Suite_GetOrCreateLogSheet
'   - Test_Assert_EqualString
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-11
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Demo_ButtonFallbackAction"

    Dim WS              As Worksheet              'Sheet that hosts the test buttons
    Dim ShapeName       As Variant                'Each test button name
    Dim Fallback        As String                 'Expected fallback macro name

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Demo buttons built without an action run DEMO_DemoButton_NotAssigned"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
    'Use the suite's own log sheet; the buttons are removed afterwards
        Set WS = Suite_GetOrCreateLogSheet()
        Fallback = "DEMO_DemoButton_NotAssigned"

'-------------------------------------------------------------------------------
' BUILD BUTTONS THROUGH EVERY FALLBACK PATH
'-------------------------------------------------------------------------------
    'Omitted action macro: the optional parameter's default
        DEMO_Add_DemoButton WS, "cPM_Test_FallbackDefault", "Default", 10, 10, 60, 20
    'Blank action macro
        DEMO_Add_DemoButton WS, "cPM_Test_FallbackBlank", "Blank", 80, 10, 60, 20, vbNullString
    'Grid specification without a third element
        DEMO_Add_ButtonGrid WS, WS.Range("A1"), Array(Array("cPM_Test_FallbackGrid", "Grid"))

    'Each button runs the fallback macro, however Excel qualifies the name
        For Each ShapeName In Array("cPM_Test_FallbackDefault", "cPM_Test_FallbackBlank", _
            "cPM_Test_FallbackGrid")
            Test_Assert_EqualString Fallback, _
                Right$(WS.Shapes(CStr(ShapeName)).OnAction, Len(Fallback)), _
                CStr(ShapeName) & " runs the fallback macro"
        Next ShapeName

'-------------------------------------------------------------------------------
' THE MESSAGE NAMES THE BUTTON
'-------------------------------------------------------------------------------
        Test_Assert_EqualString _
            "The demo button ""cPM_Test_FallbackBlank"" has no action assigned.", _
            DEMO_DemoButton_NotAssignedText("cPM_Test_FallbackBlank"), _
            "The fallback message names the clicked button"
        Test_Assert_EqualString "This demo button has no action assigned.", _
            DEMO_DemoButton_NotAssignedText(vbNullString), _
            "The fallback message still reads well without a name"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Remove the test buttons from the log sheet
        On Error Resume Next
        If Not WS Is Nothing Then
            For Each ShapeName In Array("cPM_Test_FallbackDefault", "cPM_Test_FallbackBlank", _
                "cPM_Test_FallbackGrid")
                WS.Shapes(CStr(ShapeName)).Delete
            Next ShapeName
        End If
        On Error GoTo 0
    'Release the worksheet reference
        Set WS = Nothing

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Demo_ButtonFallbackAction" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

Private Sub Test_Stats_TimingDomainLimit()

'
'-------------------------------------------------------------------------------
'                        TEST STATS TIMING DOMAIN LIMIT
'-------------------------------------------------------------------------------
' PURPOSE
'   Validates that every statistics routine computes exactly at the upper
'   bound of the timing domain, and that a value above it is rejected as out
'   of domain rather than overflowing or being called non-finite (#32)
'
' WHY THIS EXISTS
'   The validator accepted values up to 1E+300, so [0, 1E+200] passed and then
'   overflowed when Stats_StdDev squared a deviation. The supported domain is
'   now 0 to 1E+15 seconds. Expected values were computed independently
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Opens the case with Case_Begin, enables the CleanFail handler and runs
'   these sections in order:
'     - AT THE BOUND EVERY ROUTINE HAS A DEFINED RESULT
'     - ABOVE THE BOUND IS OUT OF DOMAIN, NOT AN OVERFLOW
'   At CleanExit it releases PerfManager on a best-effort basis (On Error
'   Resume Next), then calls Case_Finalize
'
' ERROR POLICY
'   An unexpected error jumps to CleanFail, is recorded as one failure by
'   RecordUnexpectedError, and resumes at CleanExit, so the clean-up and
'   Case_Finalize still run. The case does not re-raise the error
'
'   Errors the case expects are trapped locally with On Error Resume Next, read
'   from Err and asserted; On Error GoTo CleanFail is restored afterwards
'
' DEPENDENCIES
'   - cPerformanceManager
'   - Case_Begin, Case_Finalize, RecordUnexpectedError
'   - Test_Assert_ApproxDouble, Test_Assert_ContainsString,
'     Test_Assert_EqualLong, Test_Assert_True
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-11
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_Test.Test_Stats_TimingDomainLimit"

    Dim PerfManager     As cPerformanceManager    'Class under test
    Dim Edge(0 To 1)    As Double                 'Vector at the domain bound
    Dim Above(0 To 1)   As Double                 'Vector just beyond it
    Dim Huge(0 To 1)    As Double                 'Vector that used to overflow
    Dim RaisedNumber    As Long                   'Error number raised on rejection
    Dim RaisedText      As String                 'Error description raised on rejection

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Start the regression case
        Case_Begin "Statistics compute at the 1E+15 s bound and reject values above it"
    'Enable case-level unexpected-error handling
        On Error GoTo CleanFail
        Set PerfManager = New cPerformanceManager
        Edge(0) = 0#
        Edge(1) = 1E+15
        Above(0) = 0#
        Above(1) = 1E+15 + 1#
        Huge(0) = 0#
        Huge(1) = 1E+200

'-------------------------------------------------------------------------------
' AT THE BOUND EVERY ROUTINE HAS A DEFINED RESULT
'-------------------------------------------------------------------------------
        Test_Assert_ApproxDouble 500000000000000#, PerfManager.Stats_Mean(Edge), 0#, _
            "Mean at the bound is exact"
        Test_Assert_ApproxDouble 500000000000000#, PerfManager.Stats_Median(Edge), 0#, _
            "Even-count median at the bound is exact"
        Test_Assert_ApproxDouble 1E+15 / Sqr(2#), PerfManager.Stats_StdDev(Edge), 1#, _
            "Sample standard deviation at the bound does not overflow"
        Test_Assert_ApproxDouble 1.4142135623731, PerfManager.Stats_CoefficientOfVariation(Edge), 0.000000001, _
            "Coefficient of variation inherits the corrected arithmetic"
        Test_Assert_ApproxDouble 1E+15, PerfManager.Stats_Max(Edge), 0#, _
            "The bound itself is accepted"
        Test_Assert_True Len(PerfManager.Stats_Text(Edge)) > 0, _
            "Stats_Text summarizes a vector at the bound"

'-------------------------------------------------------------------------------
' ABOVE THE BOUND IS OUT OF DOMAIN, NOT AN OVERFLOW
'-------------------------------------------------------------------------------
    'One second past the bound
        RaisedNumber = 0
        RaisedText = vbNullString
        On Error Resume Next
        PerfManager.Stats_Mean Above
        RaisedNumber = Err.Number
        RaisedText = Err.Description
        Err.Clear
        On Error GoTo CleanFail
        Test_Assert_EqualLong CLng(ERR_CPM_STATS_OUT_OF_DOMAIN), RaisedNumber, _
            "A value one second above the bound is out of domain"
        Test_Assert_ContainsString RaisedText, "exceeds the supported maximum", _
            "The rejection names the supported maximum"

    'The vector that used to pass validation and overflow Stats_StdDev
        RaisedNumber = 0
        RaisedText = vbNullString
        On Error Resume Next
        PerfManager.Stats_StdDev Huge
        RaisedNumber = Err.Number
        RaisedText = Err.Description
        Err.Clear
        On Error GoTo CleanFail
        Test_Assert_EqualLong CLng(ERR_CPM_STATS_OUT_OF_DOMAIN), RaisedNumber, _
            "[0, 1E+200] is rejected as out of domain instead of overflowing"
        Test_Assert_True InStr(1, RaisedText, "not finite", vbTextCompare) = 0, _
            "A large finite value is not described as non-finite"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release the instance on a best-effort basis
        On Error Resume Next
        Set PerfManager = Nothing
        On Error GoTo 0

    'Finalize the current case
        Case_Finalize
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Record the unexpected case-level error
        RecordUnexpectedError "Test_Stats_TimingDomainLimit" ' style-ignore: ErrorCapture
    'Continue through centralized cleanup
        Resume CleanExit

End Sub

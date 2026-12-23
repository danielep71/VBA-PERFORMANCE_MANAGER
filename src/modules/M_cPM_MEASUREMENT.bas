Attribute VB_Name = "M_cPM_MEASUREMENT"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cPM_MEASUREMENT
'-------------------------------------------------------------------------------
' PURPOSE
'   Owns the measurement harness behind MeasureProcedure, MeasureBaseline,
'   MeasureOverhead_Samples and OverheadMeasurement_Seconds: procedure
'   qualification, the isolated worker, warm-up, measured-cycle
'   classification, failure evidence and cleanup
'
' WHY THIS EXISTS
'   cPerformanceManager held two physically separate copies of the same
'   measured loop, one for a procedure and one for the empty timing cycle.
'   This module gives the harness one owner and one loop (#38), while the
'   class keeps the four public members as compatibility wrappers
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Qualifies a procedure name with the host workbook, so Application.Run
'     resolves it deterministically
'   - Runs warm-up and measured cycles on an isolated cPerformanceManager
'     worker, with or without a workload, through one loop
'   - Classifies every measured cycle as retained, rejected (backend
'     fallback) or failed (endpoint read), and publishes the counts
'   - Releases the worker and disarms the worker test seams on every path,
'     preserving the original error
'   - Holds no state: the armed seam counts belong to the calling instance and
'     are passed in by reference
'
' ERROR POLICY
'   - Raises the cPM_Error numbers declared in cPerformanceManager; the
'     numbers are unchanged from earlier releases
'   - Raises with the SourceProc that the public wrapper passes, so a caller
'     still sees "cPerformanceManager.MeasureProcedure" or
'     "cPerformanceManager.MeasureOverhead_Samples" as the error source
'   - Re-raises an error from the worker or the workload unchanged, after
'     cleanup
'
' DEPENDENCIES
'   - cPerformanceManager: the worker type, its public timing members, its
'     Friend fault-injection seams and Friend Read_StatusToText, and the
'     cPM_Error, cPM_TimerMethod and cPM_ReadStatus enums
'   - Excel Application object model (Run, ThisWorkbook)
'
' NOTES
'   Dependency direction: the class is the public facade and calls this
'   module; this module creates class instances only as isolated workers and
'   holds no reference to the caller. The worker is early-bound on purpose:
'   a late-bound call would add dispatch cost inside the measured window
'
'   Option Private Module keeps every name in this module out of other
'   projects and out of the macro list
'
' TRUSTED INPUT
'   The run target reaches Application.Run, which executes it. Qualification
'   narrows which workbook resolves the name; it does not make an untrusted
'   name safe. Callers pass literals, or names their own code controls
'
' VERSION
'   1.4.1
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-23
'-------------------------------------------------------------------------------


'
'-------------------------------------------------------------------------------
'
'                       MEASUREMENT HARNESS PRIMITIVES
'
'-------------------------------------------------------------------------------
'

Public Function PM_MS_RunSamples( _
    ByVal RunTarget As String, _
    ByVal Iterations As Long, _
    ByVal WarmupIterations As Long, _
    ByVal ResolvedMethod As cPM_TimerMethod, _
    ByVal StrictMode As Boolean, _
    ByRef StartFaultsArmed As Long, _
    ByRef EndpointFaultsArmed As Long, _
    ByVal UnitNoun As String, _
    ByVal SourceProc As String, _
    ByRef FailedReadsOut As Long, _
    ByRef LastFailureStatusOut As cPM_ReadStatus, _
    ByRef RejectedSamplesOut As Long) _
    As Double()
'
'-------------------------------------------------------------------------------
'                             RUN MEASURED SAMPLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the warm-up and measured cycles on an isolated worker and returns the
'   retained per-cycle elapsed times
'
' WHY THIS EXISTS
'   MeasureProcedure and MeasureOverhead_Samples applied the same validity
'   contract through two copies of the same loop. One loop means the
'   classification, the evidence and the cleanup cannot drift apart
'
' INPUTS
'   RunTarget
'     Workbook-qualified procedure name for Application.Run, or an empty
'     string to time the empty cycle with no workload
'
'   Iterations
'     Measured cycles; the caller has already coerced it to at least 1
'
'   WarmupIterations
'     Discarded cycles; the caller has already coerced it to at least 0
'
'   ResolvedMethod
'     Backend already validated by the caller's Method_NormalizeStart
'
'   StrictMode
'     The caller's policy, mirrored into the worker
'
'   StartFaultsArmed, EndpointFaultsArmed
'     The caller's armed worker test seams, consumed one per measured cycle
'     and set to 0 when the run ends, on every path
'
'   UnitNoun
'     "iteration" or "cycle": the word the calling API uses in its messages
'
'   SourceProc
'     Full name of the public wrapper, used as the source of a raised error
'
'   FailedReadsOut, LastFailureStatusOut, RejectedSamplesOut
'     Receive the evidence at a publication point; untouched otherwise, so
'     the caller's entry sentinel survives an aborted run
'
' RETURNS
'   Double()
'     1-based vector of retained elapsed seconds, every element measured on
'     ResolvedMethod. A failed or rejected cycle contributes no element
'
' BEHAVIOR
'   - Creates the worker and mirrors StrictMode into it
'   - Runs the warm-up cycles, dispatching the workload when there is one,
'     and counts any failed warm-up read
'   - Runs the measured cycles. Each captures its start transaction at once,
'     rejects a fallback without running the workload, raises on an
'     impossible bound method, and otherwise runs the workload, reads the
'     endpoint and retains or excludes the value
'   - Publishes the evidence, then raises when nothing was retained, or trims
'     and returns the vector
'   - Releases the worker and disarms the seams on every path
'
' ERROR POLICY
'   - Raises ERR_CPM_MEASURE_NO_VALID_SAMPLES, with SourceProc as the source,
'     when no measured cycle was retained, after publishing the evidence
'   - Raises ERR_CPM_METHOD_MISMATCH, with SourceProc as the source, if the
'     worker bound a backend other than the one it reported
'   - Re-raises any other error (the worker in strict mode, the workload)
'     with its own number, source and description, after cleanup
'
' DEPENDENCIES
'   - cPerformanceManager (worker)
'   - PM_MS_ArmStartFault, PM_MS_ArmEndpointFault
'   - PM_MS_NoValidSamplesText
'   - Application.Run
'
' NOTES
'   The measured window runs from StartTimer to ElapsedSeconds. It holds the
'   start-status capture, the classification test, the workload dispatch when
'   there is a workload, and the endpoint seam check, exactly as each of the
'   two former loops did; the only addition is the test that decides whether
'   a workload is dispatched, which costs a few nanoseconds
'
'   The cycle classification, the count equation and the evidence boundary are
'   documented on cPerformanceManager.MeasureProcedure and
'   MeasureOverhead_Samples, which are their public contract
'
' Author: Daniele Penza
' Updated: 2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Samples()           As Double                'Retained elapsed seconds ' style-ignore: ProcName
    Dim K                   As Long                  'Loop counter
    Dim Worker              As cPerformanceManager   'Isolated worker instance
    Dim HasWorkload         As Boolean               'TRUE when a procedure is dispatched
    Dim DiscardedElapsedS   As Double                'Throwaway warm-up value
    Dim FailedReads         As Long                  'Native read failures, warm-up included
    Dim RejectedSamples     As Long                  'Measured cycles rejected for backend fallback
    Dim ValidCount          As Long                  'Measured reads that produced a value
    Dim LastFailure         As cPM_ReadStatus        'Status of the most recent failure or rejection
    Dim ThisSample          As Double                'Elapsed value for the current cycle
    Dim StartStatus         As cPM_ReadStatus        'Status of the start transaction
    Dim StartedMethod       As cPM_TimerMethod       'Backend the start transaction actually bound
    Dim EndpointStatus      As cPM_ReadStatus        'Status of the endpoint read
    Dim ErrNumber           As Long                  'Captured error number
    Dim ErrSource           As String                'Captured error source
    Dim ErrDescription      As String                'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Route every failure through worker cleanup and seam disarming
        On Error GoTo Err_Handler

    'Start from a clean evidence state; the outputs stay untouched until a
    'publication point below
        LastFailure = cPM_ReadOK
        HasWorkload = (Len(RunTarget) > 0)

'-------------------------------------------------------------------------------
' PREPARE RUN
'-------------------------------------------------------------------------------
    'Size the result vector
        ReDim Samples(1 To Iterations)

'-------------------------------------------------------------------------------
' INITIALIZE ISOLATED WORKER
'-------------------------------------------------------------------------------
    'Create an isolated worker instance, so the caller's session and
    'checkpoint state are untouched
        Set Worker = New cPerformanceManager

    'Mirror the caller's strict-mode policy into the isolated worker
        Worker.StrictMode = StrictMode

'-------------------------------------------------------------------------------
' WARM UP
'-------------------------------------------------------------------------------
    'Run and discard the warm-up cycles. Neither deterministic seam is armed
    'here, so a forced failure always lands on a measured cycle
        For K = 1 To WarmupIterations
            Worker.StartTimer ResolvedMethod, False
            If HasWorkload Then Application.Run RunTarget
            DiscardedElapsedS = Worker.ElapsedSeconds()
            'A warm-up read that fails is still evidence the host cannot be
            'measured reliably, so it is counted even though its value is
            'discarded either way. A warm-up FALLBACK is not counted: every
            'measured cycle starts and validates a session of its own, so it
            'determines no returned observation
            If Worker.LastReadStatus <> cPM_ReadOK Then
                FailedReads = FailedReads + 1
                LastFailure = Worker.LastReadStatus
            End If
        Next K

'-------------------------------------------------------------------------------
' MEASURE
'-------------------------------------------------------------------------------
    'Record one elapsed value per measured cycle
        For K = 1 To Iterations
            'Arm a forced start failure before the session opens, so the
            'fallback it produces is the one this cycle is classified on
            PM_MS_ArmStartFault Worker, ResolvedMethod, StartFaultsArmed
            Worker.StartTimer ResolvedMethod, False
            'Capture the whole start transaction before anything can overwrite
            'it. ElapsedSeconds resets LastReadStatus on entry, so reading the
            'start status afterwards reports the endpoint's outcome and loses
            'the fallback entirely. That erasure is the v1.3.0 defect
            StartStatus = Worker.LastReadStatus
            StartedMethod = Worker.ActiveMethodID
            If StartStatus = cPM_ReadFallbackToMethod2 Then
                'The read succeeded, on the wrong backend. Retaining it would
                'mix method-2 observations into a vector the caller believes is
                'homogeneous, so the cycle is rejected rather than failed. No
                'workload runs and no endpoint is read: an observation that
                'cannot be kept is not worth the time or the side effects of
                'producing it
                RejectedSamples = RejectedSamples + 1
                LastFailure = StartStatus
            ElseIf StartedMethod <> ResolvedMethod Then
                'Unreachable under the current start transaction, which either
                'binds the requested backend, falls back and says so, or raises.
                'If it is ever reached the session is not what it claims to be,
                'and no cPM_ReadStatus describes that truthfully. Raise rather
                'than invent a rejection status
                Err.Raise ERR_CPM_METHOD_MISMATCH, SourceProc, _
                    "Internal invariant violated: StartTimer reported success but " & _
                    "bound method " & CLng(StartedMethod) & _
                    " instead of expected method " & CLng(ResolvedMethod) & "."
            Else
                If HasWorkload Then Application.Run RunTarget
                'Arm a forced endpoint failure only after the workload returns,
                'or after the session opens when there is none, so the injected
                'fault lands on the measured read
                PM_MS_ArmEndpointFault Worker, ResolvedMethod, EndpointFaultsArmed
                ThisSample = Worker.ElapsedSeconds()
                EndpointStatus = Worker.LastReadStatus
                'A failed read returns zero in non-strict mode. Storing that
                'zero would make the failure look like the fastest cycle in the
                'set, so the sample is excluded rather than recorded.
                '
                'Strict mode never reaches here: the worker mirrors the caller's
                'policy and raises, which propagates through Err_Handler
                If EndpointStatus <> cPM_ReadOK Then
                    FailedReads = FailedReads + 1
                    LastFailure = EndpointStatus
                Else
                    ValidCount = ValidCount + 1
                    Samples(ValidCount) = ThisSample
                End If
            End If
        Next K

    'An empty vector is not a measurement, and every statistic over it would
    'raise anyway. Fail here, where the reason is still known.
    '
    'The outputs are published first. Without that the all-rejected path would
    'destroy the only evidence explaining it, leaving a caller who traps the
    'error unable to tell a broken clock from a backend this host cannot start
        If ValidCount = 0 Then
            FailedReadsOut = FailedReads
            LastFailureStatusOut = LastFailure
            RejectedSamplesOut = RejectedSamples
            StartFaultsArmed = 0
            EndpointFaultsArmed = 0
            Err.Raise ERR_CPM_MEASURE_NO_VALID_SAMPLES, SourceProc, _
                PM_MS_NoValidSamplesText(Worker, Iterations, RejectedSamples, _
                ResolvedMethod, LastFailure, UnitNoun)
        End If

    'Trim to the readings actually obtained
        If ValidCount < Iterations Then
            ReDim Preserve Samples(1 To ValidCount)
        End If

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'The worker is released below, so its outcome has to be surfaced here or it
    'is lost. The caller's own LastReadStatus is deliberately not touched: it
    'describes the caller's own reads, not a run delegated to a worker
        FailedReadsOut = FailedReads
        LastFailureStatusOut = LastFailure
        RejectedSamplesOut = RejectedSamples
        StartFaultsArmed = 0
        EndpointFaultsArmed = 0

    'Return the retained sample vector
        PM_MS_RunSamples = Samples

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the isolated worker instance
        On Error Resume Next
        If Not Worker Is Nothing Then Worker.ResetEnvironment
        Set Worker = Nothing
        On Error GoTo 0
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Err_Handler:
    'Capture the original error before cleanup
        ErrNumber = Err.Number
        ErrSource = Err.Source
        ErrDescription = Err.Description
    'Cleanup must be best-effort so that we can preserve the original error
        On Error Resume Next
        If Not Worker Is Nothing Then Worker.ResetEnvironment
        Set Worker = Nothing
        On Error GoTo 0
    'Disarm on the error path as well, or a forced failure armed for this run
    'leaks into the next one and produces a result nobody asked for. The
    'outputs are deliberately NOT written here: at this point they hold
    'nothing the caller could act on, and publishing zeros would say that
    'nothing failed
        StartFaultsArmed = 0
        EndpointFaultsArmed = 0
    'Re-raise the original error with its own source
        Err.Raise ErrNumber, ErrSource, ErrDescription

End Function

Public Function PM_MS_QualifyProcedureName( _
    ByVal ProcedureName As String) _
    As String
'
'-------------------------------------------------------------------------------
'                            QUALIFY PROCEDURE NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a workbook-qualified name for Application.Run
'
' WHY THIS EXISTS
'   Application.Run resolves an unqualified name against the active workbook
'   first. When several open workbooks define a procedure of the same name, the
'   harness could silently measure the wrong one, and which one would depend on
'   what the user happened to have in front
'
'   Qualifying with the workbook that hosts this project makes resolution
'   deterministic
'
' INPUTS
'   ProcedureName
'     Name as supplied by the caller, qualified or not
'
' RETURNS
'   String
'     The name Application.Run should be given
'
' BEHAVIOR
'   Supplies ThisWorkbook.Name to PM_MS_BuildQualifiedTarget, which holds the
'   qualification rule. See that function for the spacing, quoting and escaping
'   contract
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   - PM_MS_BuildQualifiedTarget
'   - ThisWorkbook
'
' NOTES
'   To measure a procedure in a different workbook, pass the qualified form
'   yourself
'
' Author: Daniele Penza
' Updated: 2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'Apply the qualification rule to the workbook that hosts this project
        PM_MS_QualifyProcedureName = _
            PM_MS_BuildQualifiedTarget(ThisWorkbook.Name, ProcedureName)

End Function

Public Function PM_MS_BuildQualifiedTarget( _
    ByVal WorkbookName As String, _
    ByVal ProcedureName As String) _
    As String
'
'-------------------------------------------------------------------------------
'                          BUILD QUALIFIED RUN TARGET
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the string Application.Run should be given, from an explicit
'   workbook name
'
' WHY THIS EXISTS
'   PM_MS_QualifyProcedureName reads ThisWorkbook.Name, which a test cannot
'   substitute. The host workbook has whatever name it has, so the apostrophe
'   case could only ever be exercised by renaming the project or by trusting a
'   comment
'
'   Separating the decision from the source of the workbook name makes the rule
'   itself testable with any name, while production still supplies the real one
'
' INPUTS
'   WorkbookName
'     Name of the workbook to bind an unqualified procedure to
'
'   ProcedureName
'     Name as supplied by the caller, qualified or not
'
' RETURNS
'   String
'     The name Application.Run should be given
'
' BEHAVIOR
'   - Leading and trailing spaces are removed from ProcedureName first, so
'     both branches below see the same normalized value
'   - A normalized name already containing "!" is returned as-is, so an explicit
'     qualification always wins
'   - Otherwise the name is bound to WorkbookName, single-quoted so that a name
'     containing spaces still resolves, with embedded apostrophes doubled so
'     that a name such as O'Brien.xlsm resolves too
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   None
'
' NOTES
'   The quoting matters. "PERFORMANCE MANAGER.xlsm!Proc" fails to resolve;
'   "'PERFORMANCE MANAGER.xlsm'!Proc" succeeds. So does the escaping:
'   "'O'Brien.xlsm'!Proc" terminates the quoted section at the apostrophe and
'   resolves to nothing useful, while "'O''Brien.xlsm'!Proc" is correct
'
'   Only leading and trailing spaces are removed. Trim$ removes space
'   characters only, so a tab, carriage return or line feed at either end
'   survives and reaches Application.Run
'
'   That boundary is deliberate. MeasureProcedure rejects a blank name with
'   Len(Trim$(ProcedureName)) = 0, and using the same function in both places is
'   what stops validation and qualification drifting apart. A name that passes
'   the blank check is the same name this function normalizes
'
'   Interior spaces are preserved. A caller who supplied them meant something
'   this function should not silently rewrite
'
'   cPerformanceManager.Test_QualifyProcedureNameFor exposes this rule to the
'   regression suite
'
' Author: Daniele Penza
' Updated: 2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_MEASUREMENT.PM_MS_BuildQualifiedTarget"

    Dim NormalizedName  As String   'Procedure name with outer spaces removed
    Dim SafeWorkbook    As String   'Workbook name with apostrophes escaped

'-------------------------------------------------------------------------------
' NORMALIZE
'-------------------------------------------------------------------------------
    'Normalize once, so both branches below agree on what the caller asked for
        NormalizedName = Trim$(ProcedureName)

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'An explicit qualification always wins; the caller owns its own quoting
        If InStr(1, NormalizedName, "!", vbBinaryCompare) > 0 Then
            PM_MS_BuildQualifiedTarget = NormalizedName
            Exit Function
        End If

    'Double any embedded apostrophe so the quoted section is not terminated early
        SafeWorkbook = Replace(WorkbookName, "'", "''")

    'Bind to the supplied workbook, quoted for names containing spaces
        PM_MS_BuildQualifiedTarget = "'" & SafeWorkbook & "'!" & NormalizedName

End Function

'
'-------------------------------------------------------------------------------
'
'                    PRIVATE: FAULT SEAMS AND DIAGNOSTICS
'
'-------------------------------------------------------------------------------
'

Private Sub PM_MS_ArmStartFault( _
    ByRef WorkerInstance As cPerformanceManager, _
    ByVal ExpectedMethod As cPM_TimerMethod, _
    ByRef FaultsArmed As Long)
'
'-------------------------------------------------------------------------------
'                            ARM WORKER START FAULT
'-------------------------------------------------------------------------------
' PURPOSE
'   Arms one forced native read failure on the worker's next start capture, if
'   any remain armed
'
' WHY THIS EXISTS
'   Rejecting a fallback cycle can only be tested if a fallback can be produced
'   on demand, and a backend does not fail because a test would like it to
'
'   The start and endpoint seams are separate because they arm at different
'   moments and prove different things. A start failure produces a fallback the
'   harness must reject; an endpoint failure produces a read the harness must
'   exclude. One counter could not express both
'
' INPUTS
'   WorkerInstance
'     The isolated worker whose next start capture should fail
'
'   ExpectedMethod
'     The backend the cycle intends to bind, which selects the fault
'
'   FaultsArmed
'     The calling instance's armed start-failure count, decremented here
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Consumes one armed start failure and forwards it to the matching low-level
'   seam. Method 5 arms a QPC read failure, method 4 a system-time read failure.
'   Every other backend is a no-op, because backends 1, 2, 3 and 6 have no start
'   failure mode and so cannot fall back
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   - cPerformanceManager.Test_ForceNextQPCReadFailure (Friend)
'   - cPerformanceManager.Test_ForceNextSystemTimeReadFailure (Friend)
'
' NOTES
'   The low-level seams are one-shot, so the forced failure is consumed by the
'   requested backend's capture and the method-2 fallback capture then succeeds.
'   That is exactly the state this seam exists to produce
'
' Author: Daniele Penza
' Updated: 2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'Nothing armed, nothing to do
        If FaultsArmed <= 0 Then Exit Sub

    'Consume one, whether or not the backend can act on it, so an armed count
    'against a backend with no start failure mode still drains
        FaultsArmed = FaultsArmed - 1

    'Select the fault the requested backend can actually suffer
        Select Case ExpectedMethod ' style-ignore: CaseElse
            Case cPM_MethodQPC
                WorkerInstance.Test_ForceNextQPCReadFailure
            Case cPM_MethodSystemTime
                WorkerInstance.Test_ForceNextSystemTimeReadFailure
        End Select

End Sub

Private Sub PM_MS_ArmEndpointFault( _
    ByRef WorkerInstance As cPerformanceManager, _
    ByVal ExpectedMethod As cPM_TimerMethod, _
    ByRef FaultsArmed As Long)
'
'-------------------------------------------------------------------------------
'                           ARM WORKER ENDPOINT FAULT
'-------------------------------------------------------------------------------
' PURPOSE
'   Arms one forced native read failure on the worker's next endpoint read, if
'   any remain armed
'
' WHY THIS EXISTS
'   The counterpart to PM_MS_ArmStartFault. Kept separate so a test can target
'   start validation or endpoint handling precisely, rather than arming
'   something that lands wherever the loop happens to consume it
'
' INPUTS
'   WorkerInstance
'     The isolated worker whose next endpoint read should fail
'
'   ExpectedMethod
'     The backend bound by this cycle, which selects the fault
'
'   FaultsArmed
'     The calling instance's armed endpoint-failure count, decremented here
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Consumes one armed endpoint failure and forwards it to the matching
'   low-level seam. Method 5 arms a QPC read failure, method 4 a system-time
'   read failure. Every other backend is a no-op
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   - cPerformanceManager.Test_ForceNextQPCReadFailure (Friend)
'   - cPerformanceManager.Test_ForceNextSystemTimeReadFailure (Friend)
'
' NOTES
'   PM_MS_RunSamples calls it after the workload returns, or after the measured
'   session opens when there is no workload, so the injected fault cannot land
'   on the workload or on a warm-up cycle
'
' Author: Daniele Penza
' Updated: 2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'Nothing armed, nothing to do
        If FaultsArmed <= 0 Then Exit Sub

    'Consume one, whether or not the backend can act on it
        FaultsArmed = FaultsArmed - 1

    'Select the fault the bound backend can actually suffer
        Select Case ExpectedMethod ' style-ignore: CaseElse
            Case cPM_MethodQPC
                WorkerInstance.Test_ForceNextQPCReadFailure
            Case cPM_MethodSystemTime
                WorkerInstance.Test_ForceNextSystemTimeReadFailure
        End Select

End Sub

Private Function PM_MS_NoValidSamplesText( _
    ByRef WorkerInstance As cPerformanceManager, _
    ByVal Iterations As Long, _
    ByVal RejectedSamples As Long, _
    ByVal ExpectedMethod As cPM_TimerMethod, _
    ByVal LastFailure As cPM_ReadStatus, _
    ByVal UnitNoun As String) _
    As String
'
'-------------------------------------------------------------------------------
'                        DESCRIBE MISSING VALID SAMPLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the description for ERR_CPM_MEASURE_NO_VALID_SAMPLES, naming the
'   reason the vector is empty
'
' WHY THIS EXISTS
'   Two very different conditions produce an empty vector, and one message
'   cannot describe both honestly. If every cycle fell back, the reads did not
'   fail at all: the host could not start the requested backend. Telling that
'   caller "no measured read produced a value" sends them to look at a clock
'   that is working perfectly
'
' INPUTS
'   WorkerInstance    - the run's worker, which names methods and statuses
'   Iterations        - measured iterations requested
'   RejectedSamples   - measured cycles rejected for backend fallback
'   ExpectedMethod    - backend the caller asked for
'   LastFailure       - most recent failure or rejection status
'   UnitNoun          - what one unit of work is called in this API's own
'                       vocabulary. MeasureProcedure measures iterations;
'                       MeasureOverhead_Samples measures cycles. Letting the
'                       wrong noun leak into a diagnostic makes the message read
'                       as though it came from somewhere else
'
' RETURNS
'   String
'     A description naming the dominant cause
'
' BEHAVIOR
'   - All cycles rejected: names the fallback and the backend that was requested
'   - No cycle rejected: reports failed reads, as before
'   - Mixed: reports both counts, then the most recent status
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   - cPerformanceManager.MethodName
'   - cPerformanceManager.Read_StatusToText (Friend)
'
' NOTES
'   The error number is unchanged. At the aggregate level it remains accurate:
'   there is no valid requested-backend sample to return. Only the explanation
'   is status-aware
'
' Author: Daniele Penza
' Updated: 2026-12-23
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'Every cycle fell back: the reads worked, the backend did not
        If RejectedSamples = Iterations Then
            PM_MS_NoValidSamplesText = _
                "No requested-backend sample was retained. All " & _
                CStr(Iterations) & " measured " & UnitNoun & "(s) fell back from " & _
                WorkerInstance.MethodName(ExpectedMethod) & " to " & _
                WorkerInstance.MethodName(cPM_MethodTickCount) & _
                "; mixed-backend observations were rejected."
            Exit Function
        End If

    'Nothing was rejected: this is the pre-v1.4.0 condition
        If RejectedSamples = 0 Then
            PM_MS_NoValidSamplesText = _
                "No measured " & UnitNoun & " produced a value. " & _
                WorkerInstance.Read_StatusToText(LastFailure) & _
                " All " & CStr(Iterations) & " " & UnitNoun & "(s) failed."
            Exit Function
        End If

    'Both causes contributed, so report both rather than picking one
        PM_MS_NoValidSamplesText = _
            "No measured sample was retained across " & CStr(Iterations) & _
            " " & UnitNoun & "(s): " & CStr(RejectedSamples) & _
            " rejected after falling back from " & _
            WorkerInstance.MethodName(ExpectedMethod) & ", " & _
            CStr(Iterations - RejectedSamples) & " failed to read. " & _
            WorkerInstance.Read_StatusToText(LastFailure)

End Function

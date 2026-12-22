Attribute VB_Name = "M_cPM_STATISTICS"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cPM_STATISTICS
'-------------------------------------------------------------------------------
' PURPOSE
'   Owns the timing-sample domain and the numerical implementation behind the
'   public Stats_* functions of cPerformanceManager
'
' WHY THIS EXISTS
'   cPerformanceManager had grown into a facade that also validated samples,
'   sorted them and computed every statistic. This module gives that work one
'   owner (#39), while the class keeps the public Stats_* surface as thin
'   compatibility wrappers
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - States the supported timing domain: non-negative observations up to
'     PM_ST_MAX_TIMING_SECONDS (1E+15 seconds)
'   - Validates a sample vector against that domain in one place,
'     PM_ST_RequireSamples
'   - Computes count, minimum, maximum, mean, median, nearest-rank
'     percentile, sample standard deviation and coefficient of variation
'   - Applies the coefficient-of-variation and contamination policy, and
'     renders the Stats_Text summary from the same routines
'   - Sorts a private copy of the samples; the caller's array is never
'     reordered
'   - Holds no state
'
' ERROR POLICY
'   - Raises the cPM_Error numbers declared in cPerformanceManager; the
'     numbers are unchanged from earlier releases
'   - Every routine that can raise takes SourceProc, the full name of the
'     public class wrapper, and raises with it as the error source. A caller
'     therefore still sees "cPerformanceManager.Stats_Mean", not a name from
'     this module
'
' DEPENDENCIES
'   - cPM_Error (cPerformanceManager)
'   - Used by cPerformanceManager
'
' NOTES
'   Two layers, with distinct jobs:
'   - The public policy wrappers are the Stats_* functions of
'     cPerformanceManager. They are the supported surface: their signatures,
'     defaults and error sources are the compatibility contract
'   - The numerical implementation helpers are the PM_ST_ procedures here.
'     They are project-internal and are not a supported entry point
'
'   Option Private Module keeps every name in this module out of other
'   projects and out of the macro list
'
' VERSION
'   1.4.1
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PUBLIC CONSTANTS
'-------------------------------------------------------------------------------
    'Largest timing magnitude, in seconds, that the statistics accept and that
    'cPerformanceManager.ElapsedTime formats exactly (about 31.7 million
    'years). Every whole second up to it is an exact Double (#30, #32)
    Public Const PM_ST_MAX_TIMING_SECONDS           As Double = 1E+15

    'Coefficient of variation above which a sample set is reported as noisy
    Public Const PM_ST_CV_CONTAMINATION_THRESHOLD   As Double = 0.25


'
'-------------------------------------------------------------------------------
'
'                      NUMERICAL IMPLEMENTATION HELPERS
'
'-------------------------------------------------------------------------------
'

Public Function PM_ST_Count( _
    ByRef Samples() As Double) _
    As Long
'
'-------------------------------------------------------------------------------
'                                 COUNT SAMPLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of elements in a sample vector, or 0 when uninitialized
'
' WHY THIS EXISTS
'   Calling UBound on an uninitialized dynamic array raises. Every statistics
'   routine needs a safe emptiness test, so that check lives here once
'
' INPUTS
'   Samples
'     Sample vector to inspect
'
' RETURNS
'   Long
'     Element count, or 0 when the array has never been dimensioned
'
' BEHAVIOR
'   - Attempts to read the array bounds
'   - Returns 0 when the bounds read fails
'
' ERROR POLICY
'   Does not raise errors
'
' DEPENDENCIES
'   None
'
' NOTES
'   This is the only routine in the statistics set that tolerates an
'   uninitialized array. All others raise through PM_ST_RequireSamples
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ROUTINE
'-------------------------------------------------------------------------------
    'Reading bounds of an uninitialized array raises, so probe defensively
        On Error Resume Next
        PM_ST_Count = UBound(Samples) - LBound(Samples) + 1
        If Err.Number <> 0 Then
            Err.Clear
            PM_ST_Count = 0
        End If
        On Error GoTo 0

End Function

Public Function PM_ST_Min( _
    ByRef Samples() As Double, _
    ByVal SourceProc As String) _
    As Double
'
'-------------------------------------------------------------------------------
'                              FIND MINIMUM SAMPLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the smallest value in a sample vector
'
' WHY THIS EXISTS
'   The minimum is the single most informative benchmark statistic. It is the
'   run least disturbed by scheduling, and therefore the closest estimate of the
'   true cost of the measured work
'
' INPUTS
'   Samples
'     Sample vector
'
'   SourceProc
'     Full name of the public wrapper, used as the source of a raised error
'
' RETURNS
'   Double
'     Smallest observed value
'
' BEHAVIOR
'   - Validates the samples through PM_ST_RequireSamples
'   - Scans every element and keeps the smallest
'
' ERROR POLICY
'   Raises through PM_ST_RequireSamples on a vector outside the domain
'
' DEPENDENCIES
'   - PM_ST_RequireSamples
'
' NOTES
'   Implements cPerformanceManager.Stats_Min
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_STATISTICS.PM_ST_Min"

    Dim SampleIndex As Long     'Loop index
    Dim Lo          As Double   'Running minimum

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a vector outside the supported domain
        PM_ST_RequireSamples Samples, SourceProc

'-------------------------------------------------------------------------------
' SCAN
'-------------------------------------------------------------------------------
    'Seed the running minimum from the first element
        Lo = Samples(LBound(Samples))

    'Retain the smallest observed value
        For SampleIndex = LBound(Samples) To UBound(Samples)
            If Samples(SampleIndex) < Lo Then Lo = Samples(SampleIndex)
        Next SampleIndex

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the smallest observed value
        PM_ST_Min = Lo

End Function

Public Function PM_ST_Max( _
    ByRef Samples() As Double, _
    ByVal SourceProc As String) _
    As Double
'
'-------------------------------------------------------------------------------
'                              FIND MAXIMUM SAMPLE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the largest value in a sample vector
'
' WHY THIS EXISTS
'   The maximum shows the worst observed case and, compared against the median,
'   indicates how badly the run was disturbed
'
' INPUTS
'   Samples
'     Sample vector
'
'   SourceProc
'     Full name of the public wrapper, used as the source of a raised error
'
' RETURNS
'   Double
'     Largest observed value
'
' BEHAVIOR
'   - Validates the samples through PM_ST_RequireSamples
'   - Scans every element and keeps the largest
'
' ERROR POLICY
'   Raises through PM_ST_RequireSamples on a vector outside the domain
'
' DEPENDENCIES
'   - PM_ST_RequireSamples
'
' NOTES
'   Implements cPerformanceManager.Stats_Max
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_STATISTICS.PM_ST_Max"

    Dim SampleIndex As Long     'Loop index
    Dim Hi          As Double   'Running maximum

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a vector outside the supported domain
        PM_ST_RequireSamples Samples, SourceProc

'-------------------------------------------------------------------------------
' SCAN
'-------------------------------------------------------------------------------
    'Seed the running maximum from the first element
        Hi = Samples(LBound(Samples))

    'Retain the largest observed value
        For SampleIndex = LBound(Samples) To UBound(Samples)
            If Samples(SampleIndex) > Hi Then Hi = Samples(SampleIndex)
        Next SampleIndex

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the largest observed value
        PM_ST_Max = Hi

End Function

Public Function PM_ST_Mean( _
    ByRef Samples() As Double, _
    ByVal SourceProc As String) _
    As Double
'
'-------------------------------------------------------------------------------
'                              COMPUTE SAMPLE MEAN
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the arithmetic mean of a sample vector
'
' WHY THIS EXISTS
'   The mean is familiar and is retained for continuity with
'   OverheadMeasurement_Seconds
'
' INPUTS
'   Samples
'     Sample vector
'
'   SourceProc
'     Full name of the public wrapper, used as the source of a raised error
'
' RETURNS
'   Double
'     Arithmetic mean
'
' BEHAVIOR
'   - Validates the samples through PM_ST_RequireSamples
'   - Sums every element and divides by PM_ST_Count
'
' ERROR POLICY
'   Raises through PM_ST_RequireSamples on a vector outside the domain
'
' DEPENDENCIES
'   - PM_ST_RequireSamples
'   - PM_ST_Count
'
' NOTES
'   Implements cPerformanceManager.Stats_Mean. Prefer the median for
'   reporting: a single scheduler preemption shifts the mean materially while
'   barely moving the median
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_STATISTICS.PM_ST_Mean"

    Dim SampleIndex As Long     'Loop index
    Dim Total       As Double   'Accumulated sum

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a vector outside the supported domain
        PM_ST_RequireSamples Samples, SourceProc

'-------------------------------------------------------------------------------
' ACCUMULATE
'-------------------------------------------------------------------------------
    'Sum every sample
        For SampleIndex = LBound(Samples) To UBound(Samples)
            Total = Total + Samples(SampleIndex)
        Next SampleIndex

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the arithmetic mean
        PM_ST_Mean = Total / CDbl(PM_ST_Count(Samples))

End Function

Public Function PM_ST_Median( _
    ByRef Samples() As Double, _
    ByVal SourceProc As String) _
    As Double
'
'-------------------------------------------------------------------------------
'                             COMPUTE SAMPLE MEDIAN
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the median of a sample vector
'
' WHY THIS EXISTS
'   The median is the headline statistic for timing work. It is insensitive to
'   the occasional very slow run that scheduling produces, so it represents the
'   typical case far better than the mean
'
' INPUTS
'   Samples
'     Sample vector
'
'   SourceProc
'     Full name of the public wrapper, used as the source of a raised error
'
' RETURNS
'   Double
'     Median value.
'     For an even element count, the mean of the two central values
'
' BEHAVIOR
'   - Validates the samples through PM_ST_RequireSamples
'   - Sorts a private copy of the samples
'   - Returns the central value, or the mean of the two central values
'
' ERROR POLICY
'   Raises through PM_ST_RequireSamples on a vector outside the domain
'
' DEPENDENCIES
'   - PM_ST_RequireSamples
'   - PM_ST_SortedCopy
'
' NOTES
'   Implements cPerformanceManager.Stats_Median. The caller's array is never
'   reordered
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_STATISTICS.PM_ST_Median"

    Dim Sorted()    As Double   'Sorted working copy
    Dim N           As Long     'Element count
    Dim Mid         As Long     'Central index

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a vector outside the supported domain
        PM_ST_RequireSamples Samples, SourceProc

'-------------------------------------------------------------------------------
' SORT A PRIVATE COPY
'-------------------------------------------------------------------------------
    'Work on a 1-based sorted copy so the caller's array is untouched
        Sorted = PM_ST_SortedCopy(Samples)
        N = UBound(Sorted)

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Odd count returns the central value
        If (N Mod 2) = 1 Then
            PM_ST_Median = Sorted((N + 1) \ 2)
    'Even count returns the mean of the two central values
        Else
            Mid = N \ 2
            PM_ST_Median = (Sorted(Mid) + Sorted(Mid + 1)) / 2#
        End If

End Function

Public Function PM_ST_Percentile( _
    ByRef Samples() As Double, _
    ByVal Percent As Double, _
    ByVal SourceProc As String) _
    As Double
'
'-------------------------------------------------------------------------------
'                           COMPUTE SAMPLE PERCENTILE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the nearest-rank percentile of a sample vector
'
' WHY THIS EXISTS
'   A high percentile such as P95 shows the tail of the distribution. Comparing
'   P95 against the median is the quickest way to see whether a benchmark run
'   was disturbed
'
' INPUTS
'   Samples
'     Sample vector
'
'   Percent
'     Requested percentile in the range 0 to 100
'
'   SourceProc
'     Full name of the public wrapper, used as the source of a raised error
'
' RETURNS
'   Double
'     Sample value at the requested nearest rank
'
' BEHAVIOR
'   - Validates the samples, then the percentile
'   - Sorts a private copy of the samples
'   - Computes the nearest rank as Ceiling(Percent / 100 * N)
'   - Clamps the rank into the valid index range
'
' ERROR POLICY
'   - Raises through PM_ST_RequireSamples on a vector outside the domain
'   - Raises ERR_CPM_STATS_BAD_PERCENTILE, with SourceProc as the source,
'     when Percent falls outside 0 to 100
'
' DEPENDENCIES
'   - PM_ST_RequireSamples
'   - PM_ST_SortedCopy
'
' NOTES
'   Implements cPerformanceManager.Stats_Percentile. Nearest-rank is used
'   rather than interpolation, so every returned value is an actually observed
'   measurement rather than a synthetic one
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Sorted()    As Double   'Sorted working copy ' style-ignore: ProcName
    Dim N           As Long     'Element count
    Dim Rank        As Long     'Nearest rank index

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a vector outside the supported domain
        PM_ST_RequireSamples Samples, SourceProc

    'Reject an out-of-range percentile
        If (Percent < 0#) Or (Percent > 100#) Then
            Err.Raise ERR_CPM_STATS_BAD_PERCENTILE, SourceProc, _
                "Percent must be between 0 and 100."
        End If

'-------------------------------------------------------------------------------
' SORT A PRIVATE COPY
'-------------------------------------------------------------------------------
    'Work on a 1-based sorted copy so the caller's array is untouched
        Sorted = PM_ST_SortedCopy(Samples)
        N = UBound(Sorted)

'-------------------------------------------------------------------------------
' RESOLVE NEAREST RANK
'-------------------------------------------------------------------------------
    'Ceiling of Percent/100 * N, using -Int(-x) because Int floors toward -inf
        Rank = CLng(-Int(-((Percent / 100#) * CDbl(N))))

    'Clamp the rank into the valid index range
        If Rank < 1 Then Rank = 1
        If Rank > N Then Rank = N

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the sample at the resolved rank
        PM_ST_Percentile = Sorted(Rank)

End Function

Public Function PM_ST_StdDev( _
    ByRef Samples() As Double, _
    ByVal SourceProc As String) _
    As Double
'
'-------------------------------------------------------------------------------
'                          COMPUTE STANDARD DEVIATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the sample standard deviation of a sample vector
'
' WHY THIS EXISTS
'   Spread is what distinguishes a stable measurement from a noisy one. Two runs
'   can share a mean while one is trustworthy and the other is not
'
' INPUTS
'   Samples
'     Sample vector
'
'   SourceProc
'     Full name of the public wrapper, used as the source of a raised error
'
' RETURNS
'   Double
'     Sample standard deviation.
'     Returns 0 when fewer than two samples are present
'
' BEHAVIOR
'   - Validates the samples through PM_ST_RequireSamples
'   - Computes the mean
'   - Accumulates squared deviations
'   - Divides by N-1 and returns the square root
'
' ERROR POLICY
'   Raises through PM_ST_RequireSamples on a vector outside the domain
'
' DEPENDENCIES
'   - PM_ST_RequireSamples
'   - PM_ST_Count
'   - PM_ST_Mean
'
' NOTES
'   Implements cPerformanceManager.Stats_StdDev. The N-1 divisor is used
'   because these are samples of a process, not a complete population
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_STATISTICS.PM_ST_StdDev"

    Dim SampleIndex As Long     'Loop index
    Dim N           As Long     'Element count
    Dim Avg         As Double   'Arithmetic mean
    Dim SumSq       As Double   'Accumulated squared deviations
    Dim Deviation   As Double   'Deviation of the current sample

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a vector outside the supported domain
        PM_ST_RequireSamples Samples, SourceProc

    'A single sample has no spread
        N = PM_ST_Count(Samples)
        If N < 2 Then
            PM_ST_StdDev = 0#
            Exit Function
        End If

'-------------------------------------------------------------------------------
' ACCUMULATE SQUARED DEVIATIONS
'-------------------------------------------------------------------------------
    'Resolve the mean once
        Avg = PM_ST_Mean(Samples, SourceProc)

    'Sum the squared deviations from the mean
        For SampleIndex = LBound(Samples) To UBound(Samples)
            Deviation = Samples(SampleIndex) - Avg
            SumSq = SumSq + (Deviation * Deviation)
        Next SampleIndex

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the sample standard deviation
        PM_ST_StdDev = Sqr(SumSq / CDbl(N - 1))

End Function

Public Function PM_ST_CoefficientOfVariation( _
    ByRef Samples() As Double, _
    ByVal SourceProc As String) _
    As Double
'
'-------------------------------------------------------------------------------
'                       COMPUTE COEFFICIENT OF VARIATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the coefficient of variation: standard deviation divided by mean
'
' WHY THIS EXISTS
'   Standard deviation alone cannot be compared across benchmarks of different
'   magnitudes. Expressing spread relative to the mean gives a dimensionless
'   noise measure that is comparable between runs
'
' INPUTS
'   Samples
'     Sample vector
'
'   SourceProc
'     Full name of the public wrapper, used as the source of a raised error
'
' RETURNS
'   Double
'     Coefficient of variation
'
' BEHAVIOR
'   Delegates the validity decision to PM_ST_TryCoefficientOfVariation and
'   raises when the quantity is undefined
'
' ERROR POLICY
'   - Raises through PM_ST_RequireSamples on a vector outside the domain
'   - Raises ERR_CPM_STATS_UNDEFINED_CV, with SourceProc as the source, when
'     the mean is not strictly positive
'
' DEPENDENCIES
'   - PM_ST_RequireSamples
'   - PM_ST_TryCoefficientOfVariation
'
' NOTES
'   Implements cPerformanceManager.Stats_CoefficientOfVariation. As a rough
'   guide: below 0.05 is a clean run, above PM_ST_CV_CONTAMINATION_THRESHOLD
'   the result should not be trusted without re-running on a quieter machine
'
' BEHAVIOURAL CORRECTION IN 1.3.0
'   Earlier releases returned 0 when the mean was zero. For non-negative timing
'   data a zero mean means every sample was zero, which is what a run of failed
'   non-strict reads produces. Returning 0 then made the contamination check
'   report that run as perfectly stable - certifying a failed measurement as
'   clean.
'
'   The quantity is undefined here, so the routine says so.
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Cv      As Double   'Computed coefficient of variation ' style-ignore: ProcName

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a vector outside the supported domain
        PM_ST_RequireSamples Samples, SourceProc

'-------------------------------------------------------------------------------
' COMPUTE
'-------------------------------------------------------------------------------
    'Reject a sample set for which the quantity is not defined
        If Not PM_ST_TryCoefficientOfVariation(Samples, Cv, SourceProc) Then
            Err.Raise ERR_CPM_STATS_UNDEFINED_CV, SourceProc, _
                "The coefficient of variation is undefined because the sample " & _
                "mean is not strictly positive. For timing data this means every " & _
                "observation was zero, which usually indicates failed reads " & _
                "rather than a fast operation."
        End If

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return spread expressed relative to the mean
        PM_ST_CoefficientOfVariation = Cv

End Function

Public Function PM_ST_IsContaminated( _
    ByRef Samples() As Double, _
    ByVal CvThreshold As Double, _
    ByVal SourceProc As String) _
    As Boolean
'
'-------------------------------------------------------------------------------
'                          CHECK SAMPLE CONTAMINATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns TRUE when a sample vector is too noisy to be trusted
'
' WHY THIS EXISTS
'   A benchmark result that looks precise can still be worthless if the machine
'   was busy during the run. Callers should be told this explicitly rather than
'   having to infer it from the numbers
'
' INPUTS
'   Samples
'     Sample vector
'
'   CvThreshold
'     Coefficient-of-variation threshold above which the run is reported as
'     contaminated. Must not be negative
'
'   SourceProc
'     Full name of the public wrapper, used as the source of a raised error
'
' RETURNS
'   Boolean
'     TRUE  => spread exceeds the threshold, or validity cannot be established
'     FALSE => spread is within the threshold
'
' BEHAVIOR
'   - Validates the samples, then rejects a negative threshold
'   - Returns TRUE when the coefficient of variation is undefined
'   - Otherwise compares relative spread against the threshold
'
' ERROR POLICY
'   - Raises through PM_ST_RequireSamples on a vector outside the domain
'   - Raises ERR_CPM_STATS_BAD_CV_THRESHOLD, with SourceProc as the source,
'     on a negative threshold
'   - Does NOT raise when the coefficient of variation is undefined
'
' DEPENDENCIES
'   - PM_ST_RequireSamples
'   - PM_ST_TryCoefficientOfVariation
'
' NOTES
'   Implements cPerformanceManager.Stats_IsContaminated, whose optional
'   threshold defaults to PM_ST_CV_CONTAMINATION_THRESHOLD. This is a
'   heuristic, not a statistical test. It flags runs worth repeating; it does
'   not prove a result is wrong
'
' FAIL-SAFE POLICY
'   This routine deliberately differs from PM_ST_CoefficientOfVariation. That
'   function answers a mathematical question and raises when the answer does not
'   exist. This one answers a judgement question - "should I trust this run?" -
'   and a sample set whose validity cannot be established is exactly the kind
'   that should not be trusted.
'
'   Reporting FALSE there would certify a failed measurement as clean.
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim Cv      As Double   'Computed coefficient of variation ' style-ignore: ProcName

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a vector outside the supported domain
        PM_ST_RequireSamples Samples, SourceProc

    'Reject a negative threshold. A negative threshold would report every
    'sample set as contaminated, since the coefficient of variation is never
    'negative, which is a silently useless answer rather than an error
        If CvThreshold < 0# Then
            Err.Raise ERR_CPM_STATS_BAD_CV_THRESHOLD, SourceProc, _
                "CvThreshold cannot be negative."
        End If

'-------------------------------------------------------------------------------
' FAIL SAFE WHEN VALIDITY CANNOT BE ESTABLISHED
'-------------------------------------------------------------------------------
    'Treat an undefined coefficient of variation as suspect rather than clean
        If Not PM_ST_TryCoefficientOfVariation(Samples, Cv, SourceProc) Then
            PM_ST_IsContaminated = True
            Exit Function
        End If

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Compare relative spread against the supplied threshold
        PM_ST_IsContaminated = (Cv > CvThreshold)

End Function

Public Function PM_ST_Text( _
    ByRef Samples() As Double, _
    ByVal Caption As String, _
    ByVal SourceProc As String) _
    As String
'
'-------------------------------------------------------------------------------
'                           FORMAT SAMPLE STATISTICS
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns a readable multiline summary of a sample vector
'
' WHY THIS EXISTS
'   This is the presentation companion to the numeric statistics routines, for
'   Immediate Window output and quick inspection. Every figure comes from the
'   same PM_ST_ routine that the matching Stats_* wrapper calls, so the text
'   cannot disagree with the numbers
'
' INPUTS
'   Samples
'     Sample vector
'
'   Caption
'     Optional heading for the summary block; empty for none
'
'   SourceProc
'     Full name of the public wrapper, used as the source of a raised error
'
' RETURNS
'   String
'     Multiline statistics summary
'
' BEHAVIOR
'   - Reports N, median, min, P95, max, mean, standard deviation and CV
'   - Appends a warning line when the run looks contaminated
'
' ERROR POLICY
'   Raises through PM_ST_RequireSamples on a vector outside the domain. An
'   undefined coefficient of variation is reported, not raised
'
' DEPENDENCIES
'   - PM_ST_RequireSamples
'   - The PM_ST_ statistics routines
'   - PM_ST_TryCoefficientOfVariation
'   - PM_ST_CV_CONTAMINATION_THRESHOLD
'
' NOTES
'   Implements cPerformanceManager.Stats_Text. Median and minimum are listed
'   first deliberately. They are the statistics that should drive conclusions;
'   the mean is reported last for continuity
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_STATISTICS.PM_ST_Text"

    Dim S       As String   'Accumulated summary text
    Dim Cv      As Double   'Computed coefficient of variation

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a vector outside the supported domain
        PM_ST_RequireSamples Samples, SourceProc

'-------------------------------------------------------------------------------
' BUILD HEADER
'-------------------------------------------------------------------------------
    'Start with the optional caption
        S = "TIMING STATISTICS"
        If Len(Caption) > 0 Then
            S = S & " | " & Caption
        End If
        S = S & vbCrLf & "Samples           : " & CStr(PM_ST_Count(Samples))

'-------------------------------------------------------------------------------
' BUILD PRIMARY STATISTICS
'-------------------------------------------------------------------------------
    'Report the robust statistics first
        S = S & vbCrLf & "Median            : " & Format$(PM_ST_Median(Samples, SourceProc), "0.000000000") & " s"
        S = S & vbCrLf & "Min               : " & Format$(PM_ST_Min(Samples, SourceProc), "0.000000000") & " s"
        S = S & vbCrLf & "P95               : " & Format$(PM_ST_Percentile(Samples, 95#, SourceProc), "0.000000000") & " s"
        S = S & vbCrLf & "Max               : " & Format$(PM_ST_Max(Samples, SourceProc), "0.000000000") & " s"

'-------------------------------------------------------------------------------
' BUILD SPREAD STATISTICS
'-------------------------------------------------------------------------------
    'Report the mean and spread afterwards
        S = S & vbCrLf & "Mean              : " & Format$(PM_ST_Mean(Samples, SourceProc), "0.000000000") & " s"
        S = S & vbCrLf & "StdDev            : " & Format$(PM_ST_StdDev(Samples, SourceProc), "0.000000000") & " s"
    'Report the coefficient of variation, or say plainly that it is undefined.
    'The summary is a diagnostic surface and must not raise on the very sample
    'set a caller is trying to diagnose.
        If PM_ST_TryCoefficientOfVariation(Samples, Cv, SourceProc) Then
            S = S & vbCrLf & "CoeffOfVariation  : " & Format$(Cv, "0.0000")
        Else
            S = S & vbCrLf & "CoeffOfVariation  : undefined (mean is not positive)"
        End If

'-------------------------------------------------------------------------------
' APPEND CONTAMINATION WARNING
'-------------------------------------------------------------------------------
    'Tell the caller explicitly when the run looks too noisy to trust, and
    'distinguish "noisy" from "not demonstrably valid at all"
        If Not PM_ST_TryCoefficientOfVariation(Samples, Cv, SourceProc) Then
            S = S & vbCrLf & "WARNING           : sample validity cannot be established; " & _
                "inspect the observations."
        ElseIf Cv > PM_ST_CV_CONTAMINATION_THRESHOLD Then
            S = S & vbCrLf & "WARNING           : high variance; re-run on a quieter machine."
        End If

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the assembled summary
        PM_ST_Text = S

End Function

'
'-------------------------------------------------------------------------------
'
'                     PRIVATE: VALIDATION, POLICY AND SORTING
'
'-------------------------------------------------------------------------------
'

Private Sub PM_ST_RequireSamples( _
    ByRef Samples() As Double, _
    ByVal SourceProc As String)
'
'-------------------------------------------------------------------------------
'                               VALIDATE SAMPLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Rejects a sample vector that lies outside the supported domain
'
' WHY THIS EXISTS
'   Every statistics routine needs the same guard, so it lives here once. It
'   is the only implementation of timing-sample validation in the project
'
' INPUTS
'   Samples
'     Sample vector to validate
'
'   SourceProc
'     Full name of the public wrapper, used as the raised error source
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Checks the vector size first, then scans every sample once
'   - Raises on the first sample outside the domain; the error source is
'     SourceProc, so it names the public statistic
'
' ERROR POLICY
'   - Raises ERR_CPM_STATS_NO_SAMPLES on an empty or uninitialized vector
'   - Raises ERR_CPM_STATS_OUT_OF_DOMAIN on NaN, a negative value or a value
'     above PM_ST_MAX_TIMING_SECONDS, naming the offending index and value.
'     Infinity is rejected as above the maximum; a large finite value is
'     never described as non-finite
'
' DEPENDENCIES
'   - PM_ST_Count
'   - PM_ST_MAX_TIMING_SECONDS
'
' NOTES
'   The scan is O(n) and runs once per statistics call, so the text summary
'   scans several times over. For a diagnostic surface over sample vectors that
'   number in the thousands at most, that cost is not worth optimizing away with
'   a validity cache that could go stale.
'
'   VBA raises on arithmetic overflow instead of producing infinities, and offers
'   no IsFinite, so NaN and Inf can only arrive through deliberate construction
'   or an API round-trip. NaN is caught by the self-inequality test; infinity
'   is caught by the upper bound.
'
' SUPPORTED DOMAIN
'   Non-negative timing observations up to PM_ST_MAX_TIMING_SECONDS (1E+15
'   seconds, about 31.7 million years).
'
'   The bound is what makes every statistics routine safe without special
'   arithmetic: a sum of n accepted values stays below n * 1E+15, a squared
'   deviation below 1E+30, and a midpoint below 1E+15, all far from Double
'   overflow. A larger value used to pass validation and could overflow the
'   standard deviation (#32).
'
'   The statistics exist to describe elapsed times, which cannot be negative.
'   A negative value means the vector is not a timing vector, and every figure
'   computed from it would then describe something the caller did not intend.
'
'   The objection that a minimum works perfectly well on negative numbers is
'   true and beside the point: returning a confident answer over data that
'   should not have reached the routine is the failure this rejects.
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Dim SampleIndex       As Long     'Sample index ' style-ignore: ProcName
    Dim SampleValue       As Double   'Sample under inspection

'-------------------------------------------------------------------------------
' VALIDATE SIZE
'-------------------------------------------------------------------------------
    'Reject an empty or uninitialized sample vector
        If PM_ST_Count(Samples) < 1 Then
            Err.Raise ERR_CPM_STATS_NO_SAMPLES, SourceProc, _
                "Statistics require at least one sample."
        End If

'-------------------------------------------------------------------------------
' VALIDATE DOMAIN
'-------------------------------------------------------------------------------
    'Reject anything that is not a finite, non-negative timing observation
        For SampleIndex = LBound(Samples) To UBound(Samples)
            SampleValue = Samples(SampleIndex)

            'NaN is the only value that is not equal to itself
            If SampleValue <> SampleValue Then
                Err.Raise ERR_CPM_STATS_OUT_OF_DOMAIN, SourceProc, _
                    "Sample " & CStr(SampleIndex) & " is not a number. Statistics " & _
                    "accept finite, non-negative timing observations."
            End If

            'A negative elapsed time is not a timing observation
            If SampleValue < 0# Then
                Err.Raise ERR_CPM_STATS_OUT_OF_DOMAIN, SourceProc, _
                    "Sample " & CStr(SampleIndex) & " is negative (" & CStr(SampleValue) & "). " & _
                    "Statistics accept finite, non-negative timing observations."
            End If

            'Above the supported timing magnitude (this also rejects infinity)
            If SampleValue > PM_ST_MAX_TIMING_SECONDS Then
                Err.Raise ERR_CPM_STATS_OUT_OF_DOMAIN, SourceProc, _
                    "Sample " & CStr(SampleIndex) & " (" & CStr(SampleValue) & ") exceeds the " & _
                    "supported maximum of 1E+15 seconds. Statistics accept " & _
                    "non-negative timing observations up to that bound."
            End If
        Next SampleIndex

End Sub

Private Function PM_ST_TryCoefficientOfVariation( _
    ByRef Samples() As Double, _
    ByRef CvOut As Double, _
    ByVal SourceProc As String) _
    As Boolean
'
'-------------------------------------------------------------------------------
'                     TRY COMPUTE COEFFICIENT OF VARIATION
'-------------------------------------------------------------------------------
' PURPOSE
'   Computes the coefficient of variation and reports whether it is defined
'
' WHY THIS EXISTS
'   Three routines need to know whether the coefficient of variation exists,
'   and each responds differently: PM_ST_CoefficientOfVariation raises,
'   PM_ST_IsContaminated fails safe, and PM_ST_Text reports it diagnostically.
'
'   Duplicating the validity decision across all three would let those policies
'   drift apart. This helper is the single definition; the callers hold only the
'   policy
'
' INPUTS
'   Samples
'     Sample vector, already validated by the caller
'
'   CvOut
'     Receives the coefficient of variation. Written ONLY when it is defined,
'     so a caller cannot consume a value that does not exist
'
'   SourceProc
'     Full name of the public wrapper, passed on to the mean and standard
'     deviation
'
' RETURNS
'   Boolean
'     TRUE  => the mean is strictly positive and CvOut holds StdDev / Mean
'     FALSE => the mean is not strictly positive and CvOut is untouched
'
' BEHAVIOR
'   - Computes the arithmetic mean
'   - Reports FALSE when that mean is zero or negative
'   - Otherwise divides the sample standard deviation by the mean
'
' ERROR POLICY
'   Does not raise on an undefined value. The caller decides what an
'   undefined value means
'
' DEPENDENCIES
'   - PM_ST_Mean
'   - PM_ST_StdDev
'
' NOTES
'   For non-negative timing data a mean of zero implies every observation was
'   zero, which in practice means the reads failed rather than that the work was
'   instantaneous. A negative mean cannot arise from valid timing data at all;
'   it is handled here for completeness rather than because it is expected
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_STATISTICS.PM_ST_TryCoefficientOfVariation"

    Dim Avg     As Double   'Arithmetic mean

'-------------------------------------------------------------------------------
' VALIDATE THE DENOMINATOR
'-------------------------------------------------------------------------------
    'The quantity is only defined for a strictly positive mean.
    '
    'Only the zero case is reachable: PM_ST_RequireSamples rejects negative
    'samples, so a negative mean cannot arrive. The <= test is retained as a
    'defensive bound rather than narrowed to = 0
        Avg = PM_ST_Mean(Samples, SourceProc)

        If Avg <= 0# Then
            PM_ST_TryCoefficientOfVariation = False
            Exit Function
        End If

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Publish the value only now that it is known to be defined
        CvOut = PM_ST_StdDev(Samples, SourceProc) / Avg
        PM_ST_TryCoefficientOfVariation = True

End Function

Private Function PM_ST_SortedCopy( _
    ByRef Samples() As Double) _
    As Double()
'
'-------------------------------------------------------------------------------
'                             COPY AND SORT SAMPLES
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns an ascending-sorted 1-based copy of a sample vector
'
' WHY THIS EXISTS
'   Median and percentile both need sorted data, and neither should reorder the
'   caller's array. Copying once here keeps that contract in one place
'
' INPUTS
'   Samples
'     Sample vector to copy and sort, already validated by the caller
'
' RETURNS
'   Double()
'     Ascending-sorted 1-based copy
'
' BEHAVIOR
'   - Copies the samples into a fresh 1-based array
'   - Sorts the copy in place
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - PM_ST_QuickSort
'
' NOTES
'   The returned array is always 1-based regardless of the input bounds, so
'   callers can index it directly
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_STATISTICS.PM_ST_SortedCopy"

    Dim Copy()      As Double   'Working copy
    Dim SampleIndex As Long     'Source index
    Dim N           As Long     'Element count

'-------------------------------------------------------------------------------
' COPY
'-------------------------------------------------------------------------------
    'Rebase the samples into a fresh 1-based array
        N = UBound(Samples) - LBound(Samples) + 1
        ReDim Copy(1 To N)

        For SampleIndex = 1 To N
            Copy(SampleIndex) = Samples(LBound(Samples) + SampleIndex - 1)
        Next SampleIndex

'-------------------------------------------------------------------------------
' SORT
'-------------------------------------------------------------------------------
    'Sort the copy ascending
        If N > 1 Then
            PM_ST_QuickSort Copy, 1, N
        End If

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the sorted copy
        PM_ST_SortedCopy = Copy

End Function

Private Sub PM_ST_QuickSort( _
    ByRef A() As Double, _
    ByVal FirstIdx As Long, _
    ByVal LastIdx As Long)
'
'-------------------------------------------------------------------------------
'                             SORT SAMPLES IN PLACE
'-------------------------------------------------------------------------------
' PURPOSE
'   Sorts a Double array ascending, in place, between the supplied bounds
'
' WHY THIS EXISTS
'   Median and percentile need sorted data. A quicksort keeps the cost near
'   N log N, which matters because overhead sampling routinely produces
'   thousands of values
'
' INPUTS
'   A
'     Array to sort in place
'
'   FirstIdx
'     Lower bound of the partition
'
'   LastIdx
'     Upper bound of the partition
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Partitions around the middle element
'   - Recurses into each partition that still holds more than one element
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   None
'
' NOTES
'   Recursion depth stays near log2(N), so even a million samples reaches only
'   about twenty frames
'
' Author: Daniele Penza
' Updated: 2026-12-22
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_STATISTICS.PM_ST_QuickSort"

    Dim LowIndex    As Long     'Ascending scan index
    Dim HighIndex   As Long     'Descending scan index
    Dim Pivot       As Double   'Partition pivot value
    Dim Swap        As Double   'Temporary used during exchange

'-------------------------------------------------------------------------------
' PARTITION
'-------------------------------------------------------------------------------
    'Seed the scan indices and pivot
        LowIndex = FirstIdx
        HighIndex = LastIdx
        Pivot = A((FirstIdx + LastIdx) \ 2)

    'Exchange out-of-place pairs until the scans cross
        Do While LowIndex <= HighIndex
            Do While A(LowIndex) < Pivot
                LowIndex = LowIndex + 1
            Loop
            Do While A(HighIndex) > Pivot
                HighIndex = HighIndex - 1
            Loop
            If LowIndex <= HighIndex Then
                Swap = A(LowIndex)
                A(LowIndex) = A(HighIndex)
                A(HighIndex) = Swap
                LowIndex = LowIndex + 1
                HighIndex = HighIndex - 1
            End If
        Loop

'-------------------------------------------------------------------------------
' RECURSE
'-------------------------------------------------------------------------------
    'Sort the lower partition
        If FirstIdx < HighIndex Then
            PM_ST_QuickSort A, FirstIdx, HighIndex
        End If
    'Sort the upper partition
        If LowIndex < LastIdx Then
            PM_ST_QuickSort A, LowIndex, LastIdx
        End If

End Sub

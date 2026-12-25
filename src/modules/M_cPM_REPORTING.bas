Attribute VB_Name = "M_cPM_REPORTING"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cPM_REPORTING
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the structured checkpoint report of a cPerformanceManager instance
'   to a worksheet range (cPM_Report_WriteToRange)
'
' WHY THIS EXISTS
'   Worksheet rendering is a presentation concern. It used to live in
'   M_cPM_TimeWasters, whose job is shared Excel Application-state
'   suppression. This module gives worksheet output one owner (#40), while the
'   class keeps the structured checkpoint data and its array and text exports
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Reads cPerformanceManager.ReportAsArray and writes it to the target
'     range, header row included
'   - Formats the header row and the two timing columns, then autofits
'   - Holds no state
'
' ERROR POLICY
'   - Raises ERR_TW_REPORT_NO_INSTANCE and ERR_TW_REPORT_NO_TARGET, declared
'     in the cPM_TWError enum of M_cPM_TimeWasters; names and numbers are
'     unchanged from earlier releases
'   - Lets Excel object-model errors propagate unchanged
'
' DEPENDENCIES
'   - cPerformanceManager.ReportAsArray
'   - M_cPM_TimeWasters: the cPM_TWError enum
'   - Excel Range object model
'
' NOTES
'   Optional module. The core components never call it, so a project that
'   imports only the core still compiles. Import it when your code calls
'   cPM_Report_WriteToRange; the call itself is unchanged
'
'   Dependency direction: this module depends on the core, never the reverse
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
'   2026-12-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'Structured report column positions. These must track the column order
    'built by cPerformanceManager.ReportAsArray, which the regression suite
    'pins header by header
    Private Const PM_RPT_COL_DELTA              As Long = 7                 'Delta timing column
    Private Const PM_RPT_COL_CUMULATIVE         As Long = 8                 'Cumulative timing column

    'Number format applied to the numeric timing columns
    Private Const PM_RPT_TIMING_FORMAT          As String = "0.000000000"   'Nine decimal places


'
'-------------------------------------------------------------------------------
'
'                           WORKSHEET REPORT OUTPUT
'
'-------------------------------------------------------------------------------
'

Public Sub cPM_Report_WriteToRange( _
    ByVal cPM As cPerformanceManager, _
    ByVal TargetTopLeft As Range, _
    Optional ByVal ClearOutputArea As Boolean = False)
'
'-------------------------------------------------------------------------------
'                             WRITE REPORT TO RANGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Writes the structured checkpoint report to a worksheet range
'
' WHY THIS EXISTS
'   The class should own timing and structured capture, while worksheet output
'   belongs in a presentation module
'
' INPUTS
'   cPM
'     Source cPerformanceManager instance
'
'   TargetTopLeft
'     Top-left output cell for the report
'
'   ClearOutputArea (optional)
'     TRUE  => clears the CurrentRegion of TargetTopLeft first
'     FALSE => writes only into the resized target report block
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the report as a 2D array
'   - Writes it to the target worksheet
'   - Applies lightweight formatting to headers and numeric columns
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - cPerformanceManager.ReportAsArray
'   - Excel Range object model
'
' NOTES
'   PM_RPT_COL_DELTA and PM_RPT_COL_CUMULATIVE must track the column order
'   produced by cPerformanceManager.ReportAsArray. Changing that column order
'   without updating these constants would format the wrong columns silently
'
' Author: Daniele Penza
' Updated: 2026-12-24
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_REPORTING.cPM_Report_WriteToRange"

    Dim Data                As Variant              'Structured report array
    Dim RowCount            As Long                 'Report row count
    Dim ColCount            As Long                 'Report column count
    Dim OutputRange         As Range                'Resolved output range

'-------------------------------------------------------------------------------
' VALIDATE
'-------------------------------------------------------------------------------
    'Reject a missing class instance
        If cPM Is Nothing Then
            Err.Raise ERR_TW_REPORT_NO_INSTANCE, PROC_NAME, _
                "cPerformanceManager instance cannot be Nothing."
        End If
    'Reject a missing output anchor cell
        If TargetTopLeft Is Nothing Then
            Err.Raise ERR_TW_REPORT_NO_TARGET, PROC_NAME, _
                "TargetTopLeft cannot be Nothing."
        End If

'-------------------------------------------------------------------------------
' READ REPORT ARRAY
'-------------------------------------------------------------------------------
    'Read the structured checkpoint report as a 2D array
        Data = cPM.ReportAsArray
    'Resolve the report dimensions
        RowCount = UBound(Data, 1)
        ColCount = UBound(Data, 2)

'-------------------------------------------------------------------------------
' RESOLVE OUTPUT RANGE
'-------------------------------------------------------------------------------
    'Resolve the resized output range
        Set OutputRange = TargetTopLeft.Resize(RowCount, ColCount)

'-------------------------------------------------------------------------------
' OPTIONAL CLEAR
'-------------------------------------------------------------------------------
    'Clear the surrounding output area when requested
        If ClearOutputArea Then
            TargetTopLeft.CurrentRegion.Clear
        End If

'-------------------------------------------------------------------------------
' WRITE REPORT
'-------------------------------------------------------------------------------
    'Write the structured report array into the worksheet
        OutputRange.Value = Data

'-------------------------------------------------------------------------------
' FORMAT OUTPUT
'-------------------------------------------------------------------------------
    'Format the header row
        With OutputRange.Rows(1)
            .Font.Bold = True
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With
    'Format numeric timing columns
        OutputRange.Columns(PM_RPT_COL_DELTA).NumberFormat = PM_RPT_TIMING_FORMAT
        OutputRange.Columns(PM_RPT_COL_CUMULATIVE).NumberFormat = PM_RPT_TIMING_FORMAT
    'Apply lightweight autofit
        OutputRange.EntireColumn.AutoFit

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release the output range
        Set OutputRange = Nothing

End Sub

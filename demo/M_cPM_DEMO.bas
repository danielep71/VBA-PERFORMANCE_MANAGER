Attribute VB_Name = "M_cPM_DEMO"

Option Explicit
Option Private Module

'
'-------------------------------------------------------------------------------
' MODULE: M_cPM_DEMO
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the cPerformanceManager demo workbook layout and provides the
'   executable demo actions used by that layout
'
' WHY THIS EXISTS
'   cPerformanceManager is easier to understand and validate when users can:
'
'     - configure benchmark parameters from a visible control panel
'     - run predefined actions from dedicated buttons
'     - inspect structured timing outputs in a results log
'     - use a dedicated DATA sheet for configured workload anchors
'     - consult an embedded HELP sheet without leaving the workbook
'
'   This module centralizes both:
'
'     - sheet-building logic
'     - demo-action logic
'
'   while keeping the implementation in a single module
'
' INPUTS
'   None at module level
'
' RETURNS
'   Nothing at module level
'
' BEHAVIOR
'   - Rebuilds DEMO_cPM, DATA_cPM, and HELP_cPM
'   - Creates the control panel, action buttons, and log table
'   - Creates the DATA sheet workload-anchor setup
'   - Creates the HELP sheet guidance sections
'   - Runs the demo actions used by the buttons
'   - Appends structured log rows to the demo log table
'
' ERROR POLICY
'   - The demo actions (cPM_RunBasicTiming to cPM_RunMeasuredBenchmark) route
'     failures through a handler, restore the cPerformanceManager environment
'     and report the original error through cPM_Demo_ReportFailure, so a
'     failure reaches the caller as a log row and a message and not as a raised
'     error
'   - cPM_CreateDemoSheets restores the Application state and re-raises the
'     original error
'   - cPM_ClearResultsLog, the sheet builders and the control readers raise
'     errors normally
'   - cPM_Demo_GetConfiguredTargetRange raises vbObjectError + 2100 to 2103
'     with its own name as the source
'
' DEPENDENCIES
'   - cPerformanceManager
'   - M_DEMO_BUILDER
'   - M_cPM_TimeWasters
'   - M_cPM_USAGE_EXAMPLES (the procedures the measured benchmark runs)
'
' NOTES
'   - Place this code in a STANDARD MODULE
'   - Public routines are intentionally hidden from Excel's Macro dialog via
'     Option Private Module
'   - Generic sheet creation / reset / template formatting is delegated to
'     M_DEMO_BUILDER
'   - This module keeps one coherent cPM-specific surface in a single place
'   - Target ranges are configured through workbook-level names that store the
'     text address of the workload anchor cell
'   - Effective workload height is controlled by cPM_RangeRows
'   - All demo actions release environment changes deterministically through
'     ResetEnvironment
'
' ENTRY POINTS
'   - cPM_CreateDemoSheets
'   - cPM_RunBasicTiming
'   - cPM_RunAllMethods
'   - cPM_RunAlignedDemo
'   - cPM_RunDiagnostics
'   - cPM_RunOverheadDemo
'   - cPM_RunPauseDemo
'   - cPM_RunTWComparison
'   - cPM_RunMeasuredBenchmark
'   - cPM_ClearResultsLog
'
' AUTHOR
'   Daniele Penza
'
' UPDATED
'   2026-11-27
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' PRIVATE CONSTANTS
'-------------------------------------------------------------------------------
    'cPM_SHEET_*, cPM_TABLE_LOG, cPM_MEASURED_* and cPM_NAME_* keep their spelling
    'because tools/test_demo_build.py reads them from this file

    Private Const cPM_SHEET_DEMO            As String = "DEMO_cPM" ' style-ignore: ConstCase
    Private Const cPM_SHEET_DATA            As String = "DATA_cPM" ' style-ignore: ConstCase
    Private Const cPM_SHEET_HELP            As String = "HELP_cPM" ' style-ignore: ConstCase
    Private Const cPM_SHEET_HOME            As String = "Home" ' style-ignore: ConstCase

    Private Const cPM_TABLE_LOG             As String = "Tbl_cPM_Log" ' style-ignore: ConstCase

    'Procedures measured by cPM_RunMeasuredBenchmark. They live in
    'M_cPM_USAGE_EXAMPLES because Application.Run reaches only Public
    'procedures in a module without Option Private Module.
    Private Const cPM_MEASURED_WORKLOAD     As String = "cPM_Usage_Workload_Compute" ' style-ignore: ConstCase
    Private Const cPM_MEASURED_BASELINE     As String = "cPM_Usage_BaselineEmpty" ' style-ignore: ConstCase

    Private Const CPM_DEMO_TITLE            As String = "CLASS PERFORMANCE MANAGER"

    Private Const CPM_SUBTITLE_DEMO         As String = _
                    "Demo Sheet: Interactive control panel, run buttons, and structured results log"

    Private Const CPM_SUBTITLE_DATA         As String = _
                    "Data Sheet: Sample areas for worksheet-write, formula-fill, and calculation demonstrations"

    Private Const CPM_SUBTITLE_HELP         As String = _
                    "Help Sheet: Quick in-workbook guidance for the demo layout"

    Private Const CPM_SUBTITLE_HOME         As String = _
                    "Start here: what this workbook is, where to begin, and what it does not claim"

    Private Const cPM_NAME_METHOD           As String = "cPM_MethodID" ' style-ignore: ConstCase
    Private Const cPM_NAME_ALIGN            As String = "cPM_AlignToNextTick" ' style-ignore: ConstCase
    Private Const cPM_NAME_STRICT           As String = "cPM_StrictMode" ' style-ignore: ConstCase
    Private Const cPM_NAME_PAUSESEC         As String = "cPM_PauseSeconds" ' style-ignore: ConstCase
    Private Const cPM_NAME_PAUSEMETH        As String = "cPM_PauseMethod" ' style-ignore: ConstCase
    Private Const cPM_NAME_ITER             As String = "cPM_Iterations" ' style-ignore: ConstCase
    Private Const cPM_NAME_ROWS             As String = "cPM_RangeRows" ' style-ignore: ConstCase
    Private Const cPM_NAME_TWMODE           As String = "cPM_TWMode" ' style-ignore: ConstCase

    Private Const cPM_NAME_VALUEFILL        As String = "cPM_ValueFill" ' style-ignore: ConstCase
    Private Const cPM_NAME_VALUEFILLVALUE   As String = "cPM_ValueFillValue" ' style-ignore: ConstCase
    Private Const cPM_NAME_FORMULAFILL      As String = "cPM_FormulaFill" ' style-ignore: ConstCase
    Private Const cPM_NAME_FORMULAFILLEXPR  As String = "cPM_FormulaFillExpr" ' style-ignore: ConstCase

'-------------------------------------------------------------------------------
' MODULE STATE
'-------------------------------------------------------------------------------
    Private m_Unattended                    As Boolean  'TRUE: report failures without a message box
    Private m_FailureCount                  As Long     'Demo actions that failed since the last reset

Public Sub cPM_CreateDemoSheets()

'
'-------------------------------------------------------------------------------
'                              CREATE DEMO SHEETS
'-------------------------------------------------------------------------------
' PURPOSE
'   Creates or rebuilds the demo sheets used to showcase cPerformanceManager
'
' WHY THIS EXISTS
'   This routine provides a single orchestration entry point for rebuilding the
'   cPerformanceManager demo environment using the shared demo-builder
'   infrastructure together with the three sheet-specific build routines in
'   this module
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Delegates generic sheet preparation to DEMO_Build_DemoTemplate
'   - Resolves the prepared worksheets from ThisWorkbook
'   - Builds the sheet-specific content for DEMO_cPM, DATA_cPM, and HELP_cPM
'   - Builds the Home start page, places it first and activates it
'
' ERROR POLICY
'   Restores Application state and then re-raises the original error
'
' DEPENDENCIES
'   - DEMO_Build_DemoTemplate
'   - DEMO_Begin_FastMode
'   - DEMO_End_FastMode
'   - cPM_BuildDemoSheet
'   - cPM_BuildDataSheet
'   - cPM_BuildHelpSheet
'   - cPM_BuildHomeSheet
'
' NOTES
'   Generic worksheet lifecycle concerns such as create / get / reset are
'   delegated to DEMO_Build_DemoTemplate and are therefore not repeated here
'
'   This routine rebuilds the three demo sheets and the Home start page, and
'   activates Home as the user-facing landing sheet
'
' Author: Daniele Penza
' Updated: 2026-04-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME As String = "M_cPM_DEMO.cPM_CreateDemoSheets"

    Dim WB      As Workbook     'Target workbook
    Dim WSDemo  As Worksheet    'Demo / control sheet
    Dim WSData  As Worksheet    'Data / benchmark sheet
    Dim WSHelp  As Worksheet    'Embedded help sheet
    Dim WSHome  As Worksheet    'Start page

    Dim FastModeState       As tDemoFastModeState   'Saved Application-state snapshot
    Dim FastModeOn          As Boolean              'TRUE when fast mode was entered

    Dim SavedErrNumber      As Long                 'Captured error number
    Dim SavedErrSource      As String               'Captured error source
    Dim SavedErrDescription As String               'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo Clean_Fail
    'Target the workbook that contains this module
        Set WB = ThisWorkbook
    'Capture and apply fast-mode Application settings
        DEMO_Begin_FastMode FastModeState
        FastModeOn = True
    'Show the wait cursor while rebuilding the demo workbook
        Application.Cursor = xlWait

'-------------------------------------------------------------------------------
' PREPARE GENERIC SHEETS
'-------------------------------------------------------------------------------
    'Build or rebuild the generic template for the main demo sheet
        DEMO_Build_DemoTemplate _
            cPM_SHEET_DEMO, _
            CPM_DEMO_TITLE, _
            CPM_SUBTITLE_DEMO, , 17
    'Build or rebuild the generic template for the data sheet
        DEMO_Build_DemoTemplate _
            cPM_SHEET_DATA, _
            CPM_DEMO_TITLE, _
            CPM_SUBTITLE_DATA
    'Build or rebuild the generic template for the help sheet
        DEMO_Build_DemoTemplate _
            cPM_SHEET_HELP, _
            CPM_DEMO_TITLE, _
            CPM_SUBTITLE_HELP

'-------------------------------------------------------------------------------
' RESOLVE PREPARED SHEETS
'-------------------------------------------------------------------------------
    'Resolve the main demo sheet after template preparation
        Set WSDemo = WB.Worksheets(cPM_SHEET_DEMO)
    'Resolve the data sheet after template preparation
        Set WSData = WB.Worksheets(cPM_SHEET_DATA)
    'Resolve the help sheet after template preparation
        Set WSHelp = WB.Worksheets(cPM_SHEET_HELP)

'-------------------------------------------------------------------------------
' BUILD SHEET-SPECIFIC CONTENT
'-------------------------------------------------------------------------------
    'Build the main demo / control sheet content
        cPM_BuildDemoSheet WB, WSDemo
    'Build the supporting data / benchmark sheet content
        cPM_BuildDataSheet WB, WSData
    'Build the embedded help / documentation sheet content
        cPM_BuildHelpSheet WSHelp

    'Build the start page and place it first
        DEMO_Build_DemoTemplate _
            cPM_SHEET_HOME, _
            CPM_DEMO_TITLE, _
            CPM_SUBTITLE_HOME
        Set WSHome = WB.Worksheets(cPM_SHEET_HOME)
        cPM_BuildHomeSheet WSHome
        WSHome.Move Before:=WB.Worksheets(1)
        WSHome.Activate

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
Clean_Exit:
    'Restore the normal cursor
        Application.Cursor = xlDefault
    'Restore the original Excel Application state only when fast mode was entered
        If FastModeOn Then
            DEMO_End_FastMode FastModeState
        End If
    'Release the workbook and worksheet references
        Set WSHome = Nothing
        Set WSHelp = Nothing
        Set WSData = Nothing
        Set WSDemo = Nothing
        Set WB = Nothing
    'Re-raise the original error after cleanup when needed
        If SavedErrNumber <> 0 Then
            Err.Raise SavedErrNumber, SavedErrSource, SavedErrDescription ' style-ignore: RaiseSource
        End If
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
Clean_Fail:
    'Capture the original error details before cleanup
        SavedErrNumber = Err.Number
        SavedErrSource = Err.Source
        SavedErrDescription = Err.Description
    'Continue through the centralized cleanup path
        Resume Clean_Exit

End Sub

Private Sub cPM_BuildDemoSheet(ByVal WB As Workbook, ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                               BUILD DEMO SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the DEMO_cPM worksheet
'
' WHY THIS EXISTS
'   This sheet acts as the visible control panel and results dashboard for the
'   cPerformanceManager demo workbook
'
' INPUTS
'   WB
'     Target workbook
'
'   WS
'     DEMO worksheet to populate
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Builds the control panel
'   - Builds the action-button area
'   - Adds the "Regression Suite" button in a separate MAINTAINER box, which runs
'     Run_cPerformanceManager_RegressionSuite
'   - Builds the structured results-log table
'   - Applies lightweight number-format refinements to the results log
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - DEMO_Prepare_LabeledInputSection
'   - DEMO_Write_NamedInputRow
'   - DEMO_Write_BandHeader
'   - DEMO_Add_ButtonGrid
'   - DEMO_Add_DemoButton
'   - DEMO_Set_RangeBorder
'   - DEMO_Create_TableSection
'   - M_cPM_Test (Run_cPerformanceManager_RegressionSuite is the regression
'     button's macro; it is resolved only when the button is clicked)
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_DEMO.cPM_BuildDemoSheet"

    Dim Lo                  As ListObject       'Results log table
    Dim ButtonSpecs         As Variant          'Button name / caption / macro specification
    Dim LogHeaders          As Variant          'Results-log column captions

'-------------------------------------------------------------------------------
' ADJUST COLUMNS
'-------------------------------------------------------------------------------
    'Keep the sheet within one screen: narrow columns by default (#47)
        WS.Columns("C:M").ColumnWidth = 12
    'Widen the control-panel label column
        WS.Columns("C").ColumnWidth = 18
    'Fit the log's timestamp (yyyy-mm-dd hh:mm:ss) and scenario names
        WS.Columns("D:E").ColumnWidth = 20
    'Leave room for the header filter arrows of Method Name and Elapsed Seconds
        WS.Columns("G").ColumnWidth = 18
        WS.Columns("H").ColumnWidth = 16
    'Give the T1 and T2 clock readings room for their digits
        WS.Columns("J:K").ColumnWidth = 16
    'Widen the elapsed-time text column
        WS.Columns("I").ColumnWidth = 20
    'Widen the notes column
        WS.Columns("M").ColumnWidth = 30

'-------------------------------------------------------------------------------
' BUILD CONTROL PANEL
'-------------------------------------------------------------------------------
    '--------------------------------------------------------------------------
    ' PREPARE SECTION FRAME
    '--------------------------------------------------------------------------
    'Apply the standard section / label / input formatting
        DEMO_Prepare_LabeledInputSection _
            WS, _
            WS.Range("C4:D4"), _
            "CONTROL PANEL", _
            WS.Range("C5:C12"), _
            WS.Range("D5:D12")

    '--------------------------------------------------------------------------
    ' WRITE INPUT ROWS
    '--------------------------------------------------------------------------
    'Write the timing-method input row
        DEMO_Write_NamedInputRow _
            WB, WS, _
            WS.Range("C5"), WS.Range("D5"), _
            "Timing Method ID", 5, _
            cPM_NAME_METHOD, _
            DemoInputValidationList, _
            "1,2,3,4,5,6", _
            InputTitle:="Timing method", _
            InputMessage:="Timing backend for the runs:" & vbLf & _
            "1 Timer" & vbLf & "2 GetTickCount / GetTickCount64" & vbLf & _
            "3 timeGetTime" & vbLf & "4 timeGetSystemTime" & vbLf & _
            "5 QPC (default)" & vbLf & "6 Now()", _
            ErrorTitle:="Invalid timing method", _
            ErrorMessage:="Pick a timing method from 1 to 6 in the list."

    'Write the align-to-next-tick input row
        DEMO_Write_NamedInputRow _
            WB, WS, _
            WS.Range("C6"), WS.Range("D6"), _
            "AlignToNextTick", "FALSE", _
            cPM_NAME_ALIGN, _
            DemoInputValidationBoolean, _
            InputTitle:="Align to next tick", _
            InputMessage:="TRUE waits for the next clock tick before the timer starts, " & _
            "so each run begins on a tick boundary. FALSE (default) starts at once.", _
            ErrorTitle:="Invalid value", _
            ErrorMessage:="Pick TRUE or FALSE in the list."

    'Write the strict-mode input row
        DEMO_Write_NamedInputRow _
            WB, WS, _
            WS.Range("C7"), WS.Range("D7"), _
            "StrictMode", "TRUE", _
            cPM_NAME_STRICT, _
            DemoInputValidationBoolean, _
            InputTitle:="Strict mode", _
            InputMessage:="TRUE (default) raises an error when a measurement is invalid. " & _
            "FALSE falls back and reports the reason in LastReadStatus.", _
            ErrorTitle:="Invalid value", _
            ErrorMessage:="Pick TRUE or FALSE in the list."

    'Write the pause-seconds input row
        DEMO_Write_NamedInputRow _
            WB, WS, _
            WS.Range("C8"), WS.Range("D8"), _
            "Pause Seconds", 0.25, _
            cPM_NAME_PAUSESEC, _
            DemoInputValidationNumeric, _
            "", _
            0, 100, _
            True, _
            "0.00", _
            InputTitle:="Pause seconds", _
            InputMessage:="Length of the pause in Run Pause Demo, in seconds: " & _
            "a number from 0 to 100, decimals allowed. 0 returns at once.", _
            ErrorTitle:="Invalid pause length", _
            ErrorMessage:="Enter a number of seconds from 0 to 100. Decimals are allowed."

    'Write the pause-method input row
        DEMO_Write_NamedInputRow _
            WB, WS, _
            WS.Range("C9"), WS.Range("D9"), _
            "Pause Method", 1, _
            cPM_NAME_PAUSEMETH, _
            DemoInputValidationList, _
            "1,2,3,4", _
            InputTitle:="Pause method", _
            InputMessage:="Pause mechanism for Run Pause Demo:" & vbLf & _
            "1 Sleep API (default)" & vbLf & "2 Timer + DoEvents loop" & vbLf & _
            "3 Application.Wait, Timer-bounded" & vbLf & _
            "4 Now + DoEvents loop, Timer-bounded", _
            ErrorTitle:="Invalid pause method", _
            ErrorMessage:="Pick a pause method from 1 to 4 in the list."

    'Write the iterations input row
        DEMO_Write_NamedInputRow _
            WB, WS, _
            WS.Range("C10"), WS.Range("D10"), _
            "Iterations", 100, _
            cPM_NAME_ITER, _
            DemoInputValidationNumeric, _
            "", _
            0, 100000, _
            False, _
            "#,##0", _
            InputTitle:="Iterations", _
            InputMessage:="How many times each demo repeats its workload: a whole number " & _
            "from 0 to 100,000; 0 counts as 1. Run Benchmark uses it as its " & _
            "run count, clamped to 5 to 1,000.", _
            ErrorTitle:="Invalid iteration count", _
            ErrorMessage:="Enter a whole number from 0 to 100,000."

    'Write the range-rows input row
        DEMO_Write_NamedInputRow _
            WB, WS, _
            WS.Range("C11"), WS.Range("D11"), _
            "Range Rows", 100000, _
            cPM_NAME_ROWS, _
            DemoInputValidationNumeric, _
            "", _
            0, 1000000, _
            False, _
            "#,##0", _
            InputTitle:="Range rows", _
            InputMessage:="Rows in each workload range on DATA_cPM, counted down from " & _
            "its Target Range cell: a whole number from 0 to 1,000,000; " & _
            "0 counts as 1. The range must fit on the sheet.", _
            ErrorTitle:="Invalid row count", _
            ErrorMessage:="Enter a whole number from 0 to 1,000,000."

    'Write the time-waster mode input row
        DEMO_Write_NamedInputRow _
            WB, WS, _
            WS.Range("C12"), WS.Range("D12"), _
            "TW Mode", "All Off", _
            cPM_NAME_TWMODE, _
            DemoInputValidationList, _
            "None,All Off,Keep ScreenUpdating,Keep EnableEvents," & _
            "Keep ScreenUpdating+EnableEvents", _
            InputTitle:="Time-waster mode", _
            InputMessage:="Excel settings turned off during the timed runs:" & vbLf & _
            "None: change nothing" & vbLf & _
            "All Off (default): turn all of them off" & vbLf & _
            "Keep ...: turn them off but keep the named ones on", _
            ErrorTitle:="Invalid TW mode", _
            ErrorMessage:="Pick a TW mode in the list."

    '--------------------------------------------------------------------------
    ' APPLY VISUAL FRAME
    '--------------------------------------------------------------------------
    'Apply a border around the full control-panel area
        DEMO_Set_RangeBorder WS.Range("C4:D12")

'-------------------------------------------------------------------------------
' BUILD ACTION BUTTONS
'-------------------------------------------------------------------------------
    '--------------------------------------------------------------------------
    ' PREPARE ACTION SECTION
    '--------------------------------------------------------------------------
    'Write the actions section header band
        DEMO_Write_BandHeader WS.Range("F4:I4"), "DEMO ACTIONS"

    '--------------------------------------------------------------------------
    ' DEFINE BUTTON GRID
    '--------------------------------------------------------------------------
    'Define the button grid specification
        ButtonSpecs = Array( _
            Array("btn_cPM_Basic", "Run Basic Timing", "cPM_RunBasicTiming"), _
            Array("btn_cPM_AllMethods", "Run All Methods", "cPM_RunAllMethods"), _
            Array("btn_cPM_Aligned", "Run Aligned Demo", "cPM_RunAlignedDemo"), _
            Array("btn_cPM_Diagnostics", "Run Diagnostics", "cPM_RunDiagnostics"), _
            Array("btn_cPM_Overhead", "Run Overhead Demo", "cPM_RunOverheadDemo"), _
            Array("btn_cPM_Pause", "Run Pause Demo", "cPM_RunPauseDemo"), _
            Array("btn_cPM_TW", "Run TW Comparison", "cPM_RunTWComparison"), _
            Array("btn_cPM_Measured", "Run Benchmark", "cPM_RunMeasuredBenchmark"), _
            Array("btn_cPM_ClearLog", "Clear Results Log", "cPM_ClearResultsLog"))

    '--------------------------------------------------------------------------
    ' CREATE BUTTONS
    '--------------------------------------------------------------------------
    'Create a three-column grid so nine buttons fit the box in three rows
        DEMO_Add_ButtonGrid _
            WS, _
            WS.Range("F5"), _
            ButtonSpecs, _
            3, _
            110, _
            25, _
            12, _
            25, _
            6, _
            5

    '--------------------------------------------------------------------------
    ' APPLY VISUAL FRAME
    '--------------------------------------------------------------------------
    'Apply a border around the full action-button area
        DEMO_Set_RangeBorder WS.Range("F4:I12")

    '--------------------------------------------------------------------------
    ' CREATE REGRESSION TEST BUTTON
    '--------------------------------------------------------------------------
    'Keep the maintainer tool apart from the demo actions (#47)
        DEMO_Write_BandHeader WS.Range("K4:L4"), "MAINTAINER"
        DEMO_Add_DemoButton WS, "Btn_cPM_Regression", "Regression Suite", _
            WS.Range("K5").Left + 6, WS.Range("K5").Top + 5, _
            WS.Range("K5:L5").Width - 12, 25, "Run_cPerformanceManager_RegressionSuite"
        DEMO_Set_RangeBorder WS.Range("K4:L6")

'-------------------------------------------------------------------------------
' BUILD RESULTS LOG
'-------------------------------------------------------------------------------
    'Define the ordered results-log headers
        LogHeaders = Array( _
            "Run ID", _
            "Timestamp", _
            "Scenario", _
            "Method ID", _
            "Method Name", _
            "Elapsed Seconds", _
            "Elapsed Time", _
            "T1", _
            "T2", _
            "ET", _
            "Notes")

    'Create the titled results-log table section
        Set Lo = DEMO_Create_TableSection( _
            WS, _
            WS.Range("C15:M15"), _
            "RESULTS LOG", _
            WS.Range("C16"), _
            LogHeaders, _
            cPM_TABLE_LOG, _
            "TableStyleMedium6")

'-------------------------------------------------------------------------------
' APPLY TABLE FORMATTING
'-------------------------------------------------------------------------------
    'Apply lightweight number formatting to the created log table
        On Error Resume Next

    'Format the run identifier column as an integer
        Lo.ListColumns("Run ID").DataBodyRange.NumberFormat = "0"
    'Format the timestamp column as date + time
        Lo.ListColumns("Timestamp").DataBodyRange.NumberFormat = "yyyy-mm-dd hh:mm:ss"
    'Format the method identifier column as an integer
        Lo.ListColumns("Method ID").DataBodyRange.NumberFormat = "0"
    'Format elapsed / timer metrics with higher precision
        Lo.ListColumns("Elapsed Seconds").DataBodyRange.NumberFormat = "0.000000"
        Lo.ListColumns("T1").DataBodyRange.NumberFormat = "General"
        Lo.ListColumns("T2").DataBodyRange.NumberFormat = "General"
        Lo.ListColumns("ET").DataBodyRange.NumberFormat = "0.000000"

        On Error GoTo 0

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release the table reference
        Set Lo = Nothing

End Sub

Private Sub cPM_BuildDataSheet(ByVal WB As Workbook, ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                               BUILD DATA SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the DATA_cPM worksheet
'
' WHY THIS EXISTS
'   This sheet provides pre-positioned workload anchors and benchmark-oriented
'   worksheet areas for cPerformanceManager demos
'
' INPUTS
'   WB
'     Target workbook
'
'   WS
'     DATA worksheet to populate
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Builds the value-fill setup panel
'   - Builds the formula-fill setup panel
'   - Builds a visible benchmark-target descriptor area
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - DEMO_Prepare_LabeledInputSection
'   - DEMO_Write_NamedInputRow
'   - DEMO_Write_BandHeader
'   - DEMO_Set_RangeBorder
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ADDITIONAL FORMATTING
'-------------------------------------------------------------------------------
    'Adjust a few specific worksheet columns for the benchmark layout
        WS.Columns("E").ColumnWidth = 5
        WS.Columns("H").ColumnWidth = 5
        WS.Columns("I:J").HorizontalAlignment = xlCenter

'-------------------------------------------------------------------------------
' BUILD VALUE-FILL TEST PANEL
'-------------------------------------------------------------------------------
    '--------------------------------------------------------------------------
    ' PREPARE SECTION FRAME
    '--------------------------------------------------------------------------
    'Apply the standard section / label / input formatting
        DEMO_Prepare_LabeledInputSection _
            WS, _
            WS.Range("C4:D4"), _
            "VALUE FILL TEST", _
            WS.Range("C5:C6"), _
            WS.Range("D5:D6")

    '--------------------------------------------------------------------------
    ' WRITE INPUT ROWS
    '--------------------------------------------------------------------------
    'Write the target-anchor input row for the value-fill scenario
        DEMO_Write_NamedInputRow _
            WB, WS, _
            WS.Range("C5"), WS.Range("D5"), _
            "Target Range", "I6", _
            cPM_NAME_VALUEFILL, _
            InputTitle:="Value-fill target", _
            InputMessage:="Address of the first cell of the value-fill range on " & _
            "this sheet, such as I6. The range runs down for Range Rows rows " & _
            "(set on DEMO_cPM)."

    'Write the fill-value input row for the value-fill scenario
        DEMO_Write_NamedInputRow _
            WB, WS, _
            WS.Range("C6"), WS.Range("D6"), _
            "Fill Value", 1, _
            cPM_NAME_VALUEFILLVALUE, _
            DemoInputValidationNumeric, _
            "", _
            -1000000000, 1000000000, _
            True, _
            "0.00", _
            InputTitle:="Fill value", _
            InputMessage:="Number written into every cell of the value-fill range: " & _
            "from -1,000,000,000 to 1,000,000,000, decimals allowed.", _
            ErrorTitle:="Invalid fill value", _
            ErrorMessage:="Enter a number from -1,000,000,000 to 1,000,000,000."

    '--------------------------------------------------------------------------
    ' APPLY VISUAL FRAME
    '--------------------------------------------------------------------------
    'Apply a border around the full value-fill panel
        DEMO_Set_RangeBorder WS.Range("C4:D6")

'-------------------------------------------------------------------------------
' BUILD FORMULA-FILL TEST PANEL
'-------------------------------------------------------------------------------
    '--------------------------------------------------------------------------
    ' PREPARE SECTION FRAME
    '--------------------------------------------------------------------------
    'Apply the standard section / label / input formatting
        DEMO_Prepare_LabeledInputSection _
            WS, _
            WS.Range("F4:G4"), _
            "FORMULA FILL TEST", _
            WS.Range("F5:F6"), _
            WS.Range("G5:G6")

    '--------------------------------------------------------------------------
    ' WRITE INPUT ROWS
    '--------------------------------------------------------------------------
    'Write the target-anchor input row for the formula-fill scenario
        DEMO_Write_NamedInputRow _
            WB, WS, _
            WS.Range("F5"), WS.Range("G5"), _
            "Target Range", "J6", _
            cPM_NAME_FORMULAFILL, _
            InputTitle:="Formula-fill target", _
            InputMessage:="Address of the first cell of the formula-fill range on " & _
            "this sheet, such as J6. The range runs down for Range Rows rows " & _
            "(set on DEMO_cPM)."

    'Force the formula-expression cell to text before writing the default
        WS.Range("G6").NumberFormat = "@"

    'Write the formula-text input row for the formula-fill scenario
        DEMO_Write_NamedInputRow _
            WB, WS, _
            WS.Range("F6"), WS.Range("G6"), _
            "Formula", "=RAND()", _
            cPM_NAME_FORMULAFILLEXPR, _
            InputTitle:="Fill formula", _
            InputMessage:="Formula that Run TW Comparison writes into every cell of " & _
            "the formula-fill range, such as =RAND(). The cell holds it as text."

    '--------------------------------------------------------------------------
    ' APPLY VISUAL FRAME
    '--------------------------------------------------------------------------
    'Apply a border around the full formula-fill panel
        DEMO_Set_RangeBorder WS.Range("F4:G6")

'-------------------------------------------------------------------------------
' BUILD BENCHMARK TARGET AREA
'-------------------------------------------------------------------------------
    '--------------------------------------------------------------------------
    ' WRITE SECTION HEADER
    '--------------------------------------------------------------------------
    'Write the benchmark target-area section header
        DEMO_Write_BandHeader WS.Range("I4:J4"), "BENCHMARK TARGET AREA"

    '--------------------------------------------------------------------------
    ' WRITE COLUMN CAPTIONS
    '--------------------------------------------------------------------------
    'Write the value-fill target caption
        WS.Range("I5").Value = "Value Fill Target"
    'Write the formula-fill target caption
        WS.Range("J5").Value = "Formula Fill Target"

    '--------------------------------------------------------------------------
    ' FORMAT HEADER ROW
    '--------------------------------------------------------------------------
    'Apply standard header styling to the benchmark-area captions
        With WS.Range("I5:J5")
            .Interior.Color = COLOR_SUBHEADER
            .Font.Bold = True
            .Font.Color = vbWhite
            .HorizontalAlignment = xlCenter
            .VerticalAlignment = xlCenter
        End With

    '--------------------------------------------------------------------------
    ' APPLY VISUAL FRAME
    '--------------------------------------------------------------------------
    'Apply a border around the visible benchmark-area descriptor block
        DEMO_Set_RangeBorder WS.Range("I4:J5")

End Sub

Private Sub cPM_BuildHelpSheet(ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                               BUILD HELP SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the HELP_cPM worksheet
'
' WHY THIS EXISTS
'   A demo workbook is easier to use when it contains short embedded guidance
'   rather than assuming users will read external documentation first
'
' INPUTS
'   WS
'     HELP worksheet to populate
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Creates titled help sections
'   - Explains what each workbook sheet contains
'   - Summarizes the recommended first steps
'   - Documents the timing-method map
'   - Documents the supported pause methods
'   - Notes the meaning of TW mode
'   - Records a few practical reminders
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - DEMO_Write_BandHeader
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' WHAT THIS WORKBOOK CONTAINS
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C4:D4"), "WHAT THIS WORKBOOK CONTAINS", , , , , , False

    'Write the workbook-overview guidance lines
        WS.Range("D5").Value = "DEMO_cPM contains the control panel, action buttons, and the results log."
        WS.Range("D6").Value = "DATA_cPM contains worksheet areas suitable for write / fill / calculate demonstrations."
        WS.Range("D7").Value = "HELP_cPM is this guide; Home is the start page."
        WS.Range("D8").Value = "REGRESSION_cPM holds the regression-suite log once the maintainer has run it."

'-------------------------------------------------------------------------------
' RECOMMENDED FIRST STEPS
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C9:D9"), "RECOMMENDED FIRST STEPS", , , , , , False

    'Write the recommended-first-step guidance lines
        WS.Range("D10").Value = "1. Go to DEMO_cPM."
        WS.Range("D11").Value = "2. Leave Method ID = 5 unless you are explicitly comparing methods."
        WS.Range("D12").Value = "3. Use the control panel to adjust AlignToNextTick, StrictMode, Pause Seconds, Pause Method, and TW Mode."
        WS.Range("D13").Value = "4. Use the demo buttons to run the benchmark actions."

'-------------------------------------------------------------------------------
' METHOD MAP
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C15:D15"), "METHOD MAP", , , , , , False

    'Write the timer-method map lines
        WS.Range("D16").Value = "1 = Timer"
        WS.Range("D17").Value = "2 = GetTickCount / GetTickCount64"
        WS.Range("D18").Value = "3 = timeGetTime"
        WS.Range("D19").Value = "4 = timeGetSystemTime"
        WS.Range("D20").Value = "5 = QPC (recommended default)"
        WS.Range("D21").Value = "6 = Now() * 86400"

'-------------------------------------------------------------------------------
' PAUSE METHODS
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C23:D23"), "PAUSE METHODS", , , , , , False

    'Write the pause-method guidance lines
        WS.Range("D24").Value = "1 = Sleep API: millisecond-style kernel wait; lowest overhead; does not yield via DoEvents."
        WS.Range("D25").Value = "2 = Timer + DoEvents loop: coarser wait; yields to Excel / UI; higher overhead."
        WS.Range("D26").Value = "3 = Application.Wait for coarse waits, bounded by the same elapsed check as the final guard; below about two seconds it behaves like method 2."
        WS.Range("D27").Value = "4 = Now + DoEvents loop: Date-based yielding wait; useful as a fallback / comparison path."

'-------------------------------------------------------------------------------
' TW MODE
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C29:D29"), "TW MODE", , , , , , False

    'Write the TW guidance lines
        WS.Range("D30").Value = "TW means Time-Wasters suppression."
        WS.Range("D31").Value = "The demo control supports modes such as All Off and selected exemptions."
        WS.Range("D32").Value = "The current project design requires the companion module M_cPM_TIMEWASTERS.bas."

'-------------------------------------------------------------------------------
' IMPORTANT NOTES
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C34:D34"), "IMPORTANT NOTES", , , , , , False

    'Write the practical reminder lines
        WS.Range("D35").Value = "Use method 5 for the main benchmark path."
        WS.Range("D36").Value = "Use ElapsedSeconds for numeric comparisons and ElapsedTime for readable output."
        WS.Range("D37").Value = "Always call ResetEnvironment in real demo / benchmark macros."

'-------------------------------------------------------------------------------
' MEASUREMENT AND EVIDENCE
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C39:D39"), "MEASUREMENT AND EVIDENCE", , , , , , False
    'Write the measurement-contract guidance lines
        WS.Range("D40").Value = "MeasureProcedure runs a Public Sub repeatedly and returns every retained sample; MeasureBaseline measures an empty procedure through the same path."
        WS.Range("D41").Value = "Samples whose read failed, or that fell back to another backend, are excluded and counted in FailedReadsOut and RejectedSamplesOut."
        WS.Range("D42").Value = "Those counts read -1 until a run publishes them: a negative count means nothing was recorded, not that nothing failed."
        WS.Range("D43").Value = "Report statistics only when both counts are zero; Stats_Median, Stats_Percentile and Stats_CoefficientOfVariation describe the vector."
        WS.Range("D44").Value = "Checkpoint, ReportAsArray and ReportAsText time named steps inside one session."
        WS.Range("D45").Value = "Run Benchmark on DEMO_cPM applies these rules: it measures a workload and a baseline, and logs the net median, P95 and CV only when every count is zero."

'-------------------------------------------------------------------------------
' STRICT MODE
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C47:D47"), "STRICT MODE", , , , , , False
    'Write the strict-mode guidance line
        WS.Range("D48").Value = "StrictMode = TRUE (the default) raises when a measurement is invalid; FALSE falls back and reports the reason in LastReadStatus."

'-------------------------------------------------------------------------------
' DEMO, EXAMPLES AND REGRESSION
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C50:D50"), "DEMO, EXAMPLES AND REGRESSION", , , , , , False
    'Write the responsibility guidance lines
        WS.Range("D51").Value = "DEMO_cPM shows behaviour interactively; M_cPM_USAGE_EXAMPLES holds code examples; the regression suite is the evidence."
        WS.Range("D52").Value = "Demo results are illustrative and depend on the machine; they are not benchmarks of the component."
        WS.Range("D53").Value = "A failed demo action is written to the results log and reported in a message, without opening the VBA editor."

End Sub

Private Sub cPM_BuildHomeSheet(ByVal WS As Worksheet)

'
'-------------------------------------------------------------------------------
'                               BUILD HOME SHEET
'-------------------------------------------------------------------------------
' PURPOSE
'   Builds the Home start page of the demo workbook
'
' WHY THIS EXISTS
'   The workbook needs one landing page that says what it is, where to begin
'   and what it does not claim. It is built from source so that a rebuild
'   reproduces the distributed workbook (#47)
'
' INPUTS
'   WS
'     Home worksheet to populate
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Writes the start-here steps
'   - States what the workbook is and how it relates to the source
'   - States the execution-evidence boundary
'   - Adds hyperlinks to DEMO_cPM and HELP_cPM
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - DEMO_Write_BandHeader
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' START HERE
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C4:D4"), "START HERE", , , , , , False
    'Write the first steps
        WS.Range("D5").Value = "1. Open DEMO_cPM and press Run Basic Timing: it times a worksheet value fill with the QPC clock (method 5)."
        WS.Range("D6").Value = "2. Change the control panel (method, StrictMode, TW Mode) and run again; every run adds a row to the results log."
        WS.Range("D7").Value = "3. Read HELP_cPM for the timing methods, the pause methods and the measurement contract."

'-------------------------------------------------------------------------------
' WHAT THIS WORKBOOK IS
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C9:D9"), "WHAT THIS WORKBOOK IS", , , , , , False
    'Write the scope lines
        WS.Range("D10").Value = "A demonstration of cPerformanceManager, a timing and execution-control class for Excel VBA."
        WS.Range("D11").Value = "The runtime is two source files; this workbook is a convenience copy. Where they disagree, the tagged source is right."
        WS.Range("D12").Value = "Demo actions show behaviour; the regression suite is the evidence, and REGRESSION_cPM holds its log."

'-------------------------------------------------------------------------------
' PLATFORM
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C14:D14"), "PLATFORM", , , , , , False
    'Write the execution-evidence boundary
        WS.Range("D15").Value = "Windows desktop Excel. Releases are executed and certified on 64-bit Excel; 32-bit Office is kept in the source but not execution-certified."

'-------------------------------------------------------------------------------
' GO TO
'-------------------------------------------------------------------------------
    'Write the section header
        DEMO_Write_BandHeader WS.Range("C17:D17"), "GO TO", , , , , , False
    'Link the demo and help sheets
        WS.Hyperlinks.Add Anchor:=WS.Range("D18"), Address:=vbNullString, _
            SubAddress:="'" & cPM_SHEET_DEMO & "'!A1", _
            TextToDisplay:="DEMO_cPM: control panel, demo actions and results log"
        WS.Hyperlinks.Add Anchor:=WS.Range("D19"), Address:=vbNullString, _
            SubAddress:="'" & cPM_SHEET_HELP & "'!A1", _
            TextToDisplay:="HELP_cPM: methods, measurement contract and boundaries"

End Sub

Public Sub cPM_RunBasicTiming()

'
'-------------------------------------------------------------------------------
'                               RUN BASIC TIMING
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs one basic worksheet-write timing scenario using the current control
'   panel settings
'
' WHY THIS EXISTS
'   This is the simplest end-to-end demo path:
'     - read the current timing controls
'     - resolve the configured value-fill target
'     - write the configured fill value
'     - repeat the workload for the configured number of iterations
'     - log the measured result
'
'   This version also supports optional in-loop progress in the Excel status
'   bar, enabled only when the iteration count is high enough to justify it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the selected method and alignment flag
'   - Resolves the configured value-fill target range
'   - Reads the configured fill value
'   - Reads the configured iteration count
'   - Executes the timed value-fill workload repeatedly
'   - Updates the status bar periodically during the timed loop only when
'     Iterations >= 100
'   - Appends one log row
'
' ERROR POLICY
'   Restores the cPerformanceManager environment, then reports the error on
'   the results log and in a message through cPM_Demo_ReportFailure
'
' DEPENDENCIES
'   - Btn_Click
'   - cPM_Demo_PrepareInstance
'   - cPM_Demo_GetValueTargetRange
'   - cPM_Demo_GetValueFillValue
'   - cPM_Demo_GetIterations
'   - cPM_Demo_ApplyTWMode
'   - cPM_Demo_GetTWMode
'   - cPM_Demo_AppendLog
'   - cPM_Demo_ReportFailure
'   - Demo_SB_SetProgress
'
' NOTES
'   Showing progress inside the timed loop adds UI overhead and therefore
'   slightly contaminates the measurement. To reduce that effect:
'     - in-loop progress is shown only when Iterations >= 100
'     - the status bar is updated periodically rather than on every iteration
'
' Author: Daniele Penza
' Updated: 2026-04-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_DEMO.cPM_RunBasicTiming"

    Dim PerfManager     As cPerformanceManager  'Timer instance
    Dim MethodID        As Integer              'Selected timing method
    Dim AlignFlag       As Boolean              'Selected alignment flag
    Dim Target          As Range                'Worksheet target range
    Dim FillValue       As Variant              'Configured fill value
    Dim Iterations      As Long                 'Configured iteration count
    Dim TWMode          As String               'Selected TW mode
    Dim LoopIndex       As Long                 'Loop counter
    Dim ElapsedS        As Double               'Measured elapsed seconds
    Dim ElapsedTxt      As String               'Formatted elapsed-time text
    Dim Notes           As String               'Scenario note text
    Dim ProgressEvery   As Long                 'Status-bar update frequency
    Dim ProgressEnabled As Boolean              'TRUE when in-loop progress should be shown

    Dim SavedErrNumber      As Long                  'Captured error number
    Dim SavedErrSource      As String                'Captured error source
    Dim SavedErrDescription As String                'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail
    'Simulate a pressed button when the routine was launched by a shape
        Btn_Click
    'Read the selected timing method
        MethodID = cPM_Demo_GetMethodID()
    'Read the selected alignment flag
        AlignFlag = cPM_Demo_GetAlignFlag()
    'Resolve the selected TW mode once
        TWMode = cPM_Demo_GetTWMode()
    'Prepare the timer instance from the current control-panel settings
        Set PerfManager = cPM_Demo_PrepareInstance()
    'Resolve the target worksheet range for the value-fill workload
        Set Target = cPM_Demo_GetValueTargetRange()
    'Read the configured fill value
        FillValue = cPM_Demo_GetValueFillValue()
    'Read the configured iteration count
        Iterations = cPM_Demo_GetIterations()

'-------------------------------------------------------------------------------
' RESOLVE PROGRESS POLICY
'-------------------------------------------------------------------------------
    'Enable in-loop progress only for sufficiently large iteration counts
        ProgressEnabled = (Iterations >= 100)

    'Resolve the status-bar update interval only when progress is enabled
        If ProgressEnabled Then
            ProgressEvery = Iterations \ 100
            If ProgressEvery < 1 Then
                ProgressEvery = 1
            End If
        End If

'-------------------------------------------------------------------------------
' APPLY OPTIONAL TW MODE
'-------------------------------------------------------------------------------
    'Apply the selected TW mode before the measurement starts
        cPM_Demo_ApplyTWMode PerfManager, TWMode

'-------------------------------------------------------------------------------
' PREPARE WORKLOAD
'-------------------------------------------------------------------------------
    'Clear the target range before starting the timed block
        Target.ClearContents
    'Write an initial status-bar message before timing starts when enabled
        If ProgressEnabled Then
            Demo_SB_SetProgress 0, Iterations, "Basic Timing - " & PerfManager.MethodName(MethodID)
        End If

'-------------------------------------------------------------------------------
' RUN WORKLOAD
'-------------------------------------------------------------------------------
    'Start the timing session using the selected method and alignment
        PerfManager.StartTimer MethodID, AlignFlag
    'Repeat the value-fill workload for the configured number of iterations
        For LoopIndex = 1 To Iterations
            'Run the value-fill workload
            Target.Value = FillValue
            'Update the status bar periodically during the timed loop when enabled
            If ProgressEnabled Then
                If (LoopIndex = 1) Or ((LoopIndex Mod ProgressEvery) = 0) Or (LoopIndex = Iterations) Then
                    Demo_SB_SetProgress LoopIndex, Iterations, "Basic Timing - " & PerfManager.MethodName(MethodID)
                End If
            End If
        Next LoopIndex

'-------------------------------------------------------------------------------
' READ RESULTS
'-------------------------------------------------------------------------------
    'Read the numeric elapsed time
        ElapsedS = PerfManager.ElapsedSeconds()
    'Read the formatted elapsed time without taking a second timing sample
        ElapsedTxt = PerfManager.ElapsedTime(, ElapsedS)
    'Build the scenario note text
        Notes = "Rows=" & CStr(Target.Rows.Count) & _
            " | Iterations=" & CStr(Iterations) & _
            " | Align=" & CStr(AlignFlag) & _
            " | FillValue=" & CStr(FillValue) & _
            " | TW=" & TWMode

'-------------------------------------------------------------------------------
' LOG RESULT
'-------------------------------------------------------------------------------
    'Append one log row for the measured workload
        cPM_Demo_AppendLog "Basic Timing", _
            MethodID, _
            PerfManager.MethodName(MethodID), _
            ElapsedS, _
            ElapsedTxt, _
            PerfManager.T1, _
            PerfManager.T2, _
            PerfManager.ET, _
            Notes

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release environment changes deterministically
        If Not PerfManager Is Nothing Then
            On Error Resume Next
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
            On Error GoTo 0
        End If
    'Return control of the status bar to Excel
        Application.StatusBar = False
    'Release the worksheet range reference
        Set Target = Nothing
    'Report a failure on the results log and in a message after cleanup
        If SavedErrNumber <> 0 Then
            cPM_Demo_ReportFailure "Basic Timing", SavedErrNumber, SavedErrSource, _
                SavedErrDescription
        End If
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Capture the original error details before cleanup
        SavedErrNumber = Err.Number
        SavedErrSource = Err.Source
        SavedErrDescription = Err.Description
    'Continue through the centralized cleanup path
        Resume CleanExit

End Sub

Public Sub cPM_RunAllMethods()

'
'-------------------------------------------------------------------------------
'                                RUN ALL METHODS
'-------------------------------------------------------------------------------
' PURPOSE
'   Runs the same worksheet-write workload across all six timing backends
'
' WHY THIS EXISTS
'   This routine provides a side-by-side comparison of the supported timing
'   backends under the same workload and current control settings
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the selected alignment flag once
'   - Resolves the configured value-fill target range once
'   - Reads the configured fill value once
'   - Reads the configured iteration count once
'   - Reads the selected TW mode once
'   - Loops through timing methods 1 to 6
'   - Updates the Excel status bar with method-level progress
'   - Optionally updates the Excel status bar inside the iterations loop when
'     Iterations >= 100
'   - Executes the timed workload repeatedly for each method
'   - Appends one log row per method
'
' ERROR POLICY
'   Restores the cPerformanceManager environment, then reports the error on
'   the results log and in a message through cPM_Demo_ReportFailure
'
' DEPENDENCIES
'   - Btn_Click
'   - cPM_Demo_PrepareInstance
'   - cPM_Demo_GetAlignFlag
'   - cPM_Demo_GetValueTargetRange
'   - cPM_Demo_GetValueFillValue
'   - cPM_Demo_GetIterations
'   - cPM_Demo_GetTWMode
'   - cPM_Demo_ApplyTWMode
'   - cPM_Demo_AppendLog
'   - cPM_Demo_ReportFailure
'   - Demo_SB_SetProgress
'   - cPM_Demo_MethodName
'
' NOTES
'   Showing progress inside the timed loop adds UI overhead and therefore
'   slightly contaminates the measurement. To reduce that effect:
'     - in-loop progress is shown only when Iterations >= 100
'     - the status bar is updated periodically rather than on every iteration
'
' Author: Daniele Penza
' Updated: 2026-04-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME                 As String = "M_cPM_DEMO.cPM_RunAllMethods"

    Dim PerfManager                 As cPerformanceManager   'Timer instance

    Dim SavedErrNumber      As Long                  'Captured error number
    Dim SavedErrSource      As String                'Captured error source
    Dim SavedErrDescription As String                'Captured error description

    Dim MethodID    As Integer  'Looped timing method
    Dim AlignFlag   As Boolean  'Selected alignment flag
    Dim Target      As Range    'Worksheet target range
    Dim FillValue   As Variant  'Configured fill value
    Dim Iterations  As Long     'Configured iteration count
    Dim TWMode      As String   'Selected TW mode
    Dim LoopIndex   As Long     'Workload loop counter
    Dim ElapsedS    As Double   'Measured elapsed seconds
    Dim ElapsedTxt  As String   'Formatted elapsed-time text
    Dim Notes       As String   'Scenario note text

    Dim CurrentStep         As Long                  'Current method-level progress step
    Dim ProgressEnabled     As Boolean               'TRUE when in-loop progress should be shown
    Dim ProgressEvery       As Long                  'In-loop status-bar update frequency

    Const TotalSteps As Long = 6                     'Total number of timing methods

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail
    'Simulate a pressed button when the routine was launched by a shape
        Btn_Click
    'Read the selected alignment flag once
        AlignFlag = cPM_Demo_GetAlignFlag()
    'Resolve the target worksheet range once
        Set Target = cPM_Demo_GetValueTargetRange()
    'Read the configured fill value once
        FillValue = cPM_Demo_GetValueFillValue()
    'Read the configured iteration count once
        Iterations = cPM_Demo_GetIterations()
    'Read the selected TW mode once
        TWMode = cPM_Demo_GetTWMode()

'-------------------------------------------------------------------------------
' RESOLVE PROGRESS POLICY
'-------------------------------------------------------------------------------
    'Enable in-loop progress only for sufficiently large iteration counts
        ProgressEnabled = (Iterations >= 100)
    'Resolve the in-loop update interval only when progress is enabled
        If ProgressEnabled Then
            ProgressEvery = Iterations \ 100
            If ProgressEvery < 1 Then
                ProgressEvery = 1
            End If
        End If
    'Initialize method-level progress
        CurrentStep = 0
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Preparing all-methods comparison"

'-------------------------------------------------------------------------------
' RUN WORKLOADS
'-------------------------------------------------------------------------------
    'Loop through all documented timing backends
        For MethodID = 1 To 6
            'Advance method-level progress and update the Excel status bar
            CurrentStep = CurrentStep + 1
            Demo_SB_SetProgress CurrentStep, _
                TotalSteps, _
                "Running method " & CStr(MethodID) & " - " & cPM_Demo_MethodName(MethodID)

            'Create and configure a fresh timer instance for this method
            Set PerfManager = cPM_Demo_PrepareInstance()
            'Apply the selected TW mode
            cPM_Demo_ApplyTWMode PerfManager, TWMode
            'Clear the target range before the timed block
            Target.ClearContents
            'Write an initial in-loop status-bar message when enabled
            If ProgressEnabled Then
                Demo_SB_SetProgress 0, Iterations, _
                    "Method " & CStr(MethodID) & " - " & cPM_Demo_MethodName(MethodID)
            End If
            'Start the timing session
            PerfManager.StartTimer MethodID, AlignFlag
            'Repeat the value-fill workload for the configured number of iterations
            For LoopIndex = 1 To Iterations
                'Run the value-fill workload
                Target.Value = FillValue
                'Update the status bar periodically during the timed loop when enabled
                If ProgressEnabled Then
                    If (LoopIndex = 1) Or ((LoopIndex Mod ProgressEvery) = 0) Or (LoopIndex = Iterations) Then
                        Demo_SB_SetProgress LoopIndex, Iterations, _
                            "Method " & CStr(MethodID) & " - " & cPM_Demo_MethodName(MethodID)
                    End If
                End If
            Next LoopIndex
            'Read numeric elapsed time
            ElapsedS = PerfManager.ElapsedSeconds()
            'Read formatted elapsed time without taking a second timing sample
            ElapsedTxt = PerfManager.ElapsedTime(, ElapsedS)
            'Build the scenario note text
            Notes = "Rows=" & CStr(Target.Rows.Count) & _
                " | Iterations=" & CStr(Iterations) & _
                " | Align=" & CStr(AlignFlag) & _
                " | FillValue=" & CStr(FillValue) & _
                " | TW=" & TWMode
            'Append one result row for the current method
            cPM_Demo_AppendLog "All Methods", _
                MethodID, _
                PerfManager.MethodName(MethodID), _
                ElapsedS, _
                ElapsedTxt, _
                PerfManager.T1, _
                PerfManager.T2, _
                PerfManager.ET, _
                Notes
            'Release the current method instance cleanly before the next loop
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
        Next MethodID

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release environment changes deterministically
        If Not PerfManager Is Nothing Then
            On Error Resume Next
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
            On Error GoTo 0
        End If
    'Return control of the status bar to Excel
        Application.StatusBar = False
    'Release the worksheet range reference
        Set Target = Nothing
    'Report a failure on the results log and in a message after cleanup
        If SavedErrNumber <> 0 Then
            cPM_Demo_ReportFailure "All Methods", SavedErrNumber, SavedErrSource, _
                SavedErrDescription
        End If
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Capture the original error details before cleanup
        SavedErrNumber = Err.Number
        SavedErrSource = Err.Source
        SavedErrDescription = Err.Description

    'Continue through the centralized cleanup path
        Resume CleanExit

End Sub

Public Sub cPM_RunAlignedDemo()

'
'-------------------------------------------------------------------------------
'                               RUN ALIGNED DEMO
'-------------------------------------------------------------------------------
' PURPOSE
'   Compares non-aligned and aligned start timing for the currently selected
'   timing backend
'
' WHY THIS EXISTS
'   Alignment effects are easier to understand when the same workload is run
'   twice under the same method:
'     - once without alignment
'     - once with alignment
'
'   This version also supports optional in-loop status-bar progress for both
'   passes, enabled only when the iteration count is high enough to justify it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the selected timing method
'   - Resolves the configured value-fill target range
'   - Reads the configured fill value
'   - Reads the configured iteration count
'   - Reads the selected TW mode once
'   - Runs one non-aligned pass and one aligned pass
'   - Updates the Excel status bar periodically inside each iterations loop
'     only when Iterations >= 100
'   - Appends one log row for each pass
'
' ERROR POLICY
'   Restores the cPerformanceManager environment, then reports the error on
'   the results log and in a message through cPM_Demo_ReportFailure
'
' DEPENDENCIES
'   - Btn_Click
'   - cPM_Demo_PrepareInstance
'   - cPM_Demo_GetMethodID
'   - cPM_Demo_GetValueTargetRange
'   - cPM_Demo_GetValueFillValue
'   - cPM_Demo_GetIterations
'   - cPM_Demo_GetTWMode
'   - cPM_Demo_ApplyTWMode
'   - cPM_Demo_AppendLog
'   - cPM_Demo_ReportFailure
'   - Demo_SB_SetProgress
'   - cPM_Demo_MethodName
'
' NOTES
'   Showing progress inside the timed loops adds UI overhead and therefore
'   slightly contaminates the measurement. To reduce that effect:
'     - progress is shown only when Iterations >= 100
'     - the status bar is updated periodically rather than on every iteration
'
' Author: Daniele Penza
' Updated: 2026-04-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME                 As String = "M_cPM_DEMO.cPM_RunAlignedDemo"

    Dim PerfManager                 As cPerformanceManager   'Timer instance

    Dim SavedErrNumber      As Long                  'Captured error number
    Dim SavedErrSource      As String                'Captured error source
    Dim SavedErrDescription As String                'Captured error description

    Dim MethodID        As Integer  'Selected timing method
    Dim Target          As Range    'Worksheet target range
    Dim FillValue       As Variant  'Configured fill value
    Dim Iterations      As Long     'Configured iteration count
    Dim TWMode          As String   'Selected TW mode
    Dim LoopIndex       As Long     'Loop counter
    Dim ElapsedS        As Double   'Measured elapsed seconds
    Dim ElapsedTxt      As String   'Formatted elapsed-time text
    Dim ProgressEvery   As Long     'Status-bar update frequency
    Dim ProgressEnabled As Boolean  'TRUE when in-loop progress should be shown

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail
    'Simulate a pressed button when the routine was launched by a shape
        Btn_Click
    'Read the selected timing method
        MethodID = cPM_Demo_GetMethodID()
    'Resolve the target worksheet range
        Set Target = cPM_Demo_GetValueTargetRange()
    'Read the configured fill value
        FillValue = cPM_Demo_GetValueFillValue()
    'Read the configured iteration count
        Iterations = cPM_Demo_GetIterations()
    'Read the selected TW mode once
        TWMode = cPM_Demo_GetTWMode()

'-------------------------------------------------------------------------------
' RESOLVE PROGRESS POLICY
'-------------------------------------------------------------------------------
    'Enable in-loop progress only for sufficiently large iteration counts
        ProgressEnabled = (Iterations >= 100)
    'Resolve the status-bar update interval only when progress is enabled
        If ProgressEnabled Then
            ProgressEvery = Iterations \ 100
            If ProgressEvery < 1 Then
                ProgressEvery = 1
            End If
        End If

'-------------------------------------------------------------------------------
' RUN NON-ALIGNED PASS
'-------------------------------------------------------------------------------
    'Write an initial status-bar message for the non-aligned pass when enabled
        If ProgressEnabled Then
            Demo_SB_SetProgress 0, Iterations, _
                "Aligned Demo - Non-Aligned Pass - " & cPM_Demo_MethodName(MethodID)
        End If

    'Create and configure a timer instance for the non-aligned pass
        Set PerfManager = cPM_Demo_PrepareInstance()
    'Apply the selected TW mode
        cPM_Demo_ApplyTWMode PerfManager, TWMode
    'Clear the target range before the timed block
        Target.ClearContents
    'Start the non-aligned timing session
        PerfManager.StartTimer MethodID, False
    'Repeat the value-fill workload for the configured number of iterations
        For LoopIndex = 1 To Iterations
            'Run the value-fill workload
            Target.Value = FillValue

            'Update the status bar periodically during the timed loop when enabled
            If ProgressEnabled Then
                If (LoopIndex = 1) Or ((LoopIndex Mod ProgressEvery) = 0) Or (LoopIndex = Iterations) Then
                    Demo_SB_SetProgress LoopIndex, Iterations, _
                        "Aligned Demo - Non-Aligned Pass - " & cPM_Demo_MethodName(MethodID)
                End If
            End If
        Next LoopIndex
    'Read the non-aligned results
        ElapsedS = PerfManager.ElapsedSeconds()
        ElapsedTxt = PerfManager.ElapsedTime(, ElapsedS)
    'Log the non-aligned measurement
        cPM_Demo_AppendLog "Aligned Demo", _
            MethodID, _
            PerfManager.MethodName(MethodID), _
            ElapsedS, _
            ElapsedTxt, _
            PerfManager.T1, _
            PerfManager.T2, _
            PerfManager.ET, _
            "Iterations=" & CStr(Iterations) & _
            " | Align=False | FillValue=" & CStr(FillValue)
    'Release the first pass cleanly
        PerfManager.ResetEnvironment
        Set PerfManager = Nothing

'-------------------------------------------------------------------------------
' RUN ALIGNED PASS
'-------------------------------------------------------------------------------
    'Write an initial status-bar message for the aligned pass when enabled
        If ProgressEnabled Then
            Demo_SB_SetProgress 0, Iterations, _
                "Aligned Demo - Aligned Pass - " & cPM_Demo_MethodName(MethodID)
        End If

    'Create and configure a timer instance for the aligned pass
        Set PerfManager = cPM_Demo_PrepareInstance()
    'Apply the selected TW mode
        cPM_Demo_ApplyTWMode PerfManager, TWMode
    'Clear the target range before the timed block
        Target.ClearContents
    'Start the aligned timing session
        PerfManager.StartTimer MethodID, True
    'Repeat the value-fill workload for the configured number of iterations
        For LoopIndex = 1 To Iterations
            'Run the value-fill workload
            Target.Value = FillValue

            'Update the status bar periodically during the timed loop when enabled
            If ProgressEnabled Then
                If (LoopIndex = 1) Or ((LoopIndex Mod ProgressEvery) = 0) Or (LoopIndex = Iterations) Then
                    Demo_SB_SetProgress LoopIndex, Iterations, _
                        "Aligned Demo - Aligned Pass - " & cPM_Demo_MethodName(MethodID)
                End If
            End If
        Next LoopIndex
    'Read the aligned results
        ElapsedS = PerfManager.ElapsedSeconds()
        ElapsedTxt = PerfManager.ElapsedTime(, ElapsedS)
    'Log the aligned measurement
        cPM_Demo_AppendLog "Aligned Demo", _
            MethodID, _
            PerfManager.MethodName(MethodID), _
            ElapsedS, _
            ElapsedTxt, _
            PerfManager.T1, _
            PerfManager.T2, _
            PerfManager.ET, _
            "Iterations=" & CStr(Iterations) & _
            " | Align=True | FillValue=" & CStr(FillValue)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release environment changes deterministically
        If Not PerfManager Is Nothing Then
            On Error Resume Next
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
            On Error GoTo 0
        End If
    'Return control of the status bar to Excel
        Application.StatusBar = False
    'Release the worksheet range reference
        Set Target = Nothing
    'Report a failure on the results log and in a message after cleanup
        If SavedErrNumber <> 0 Then
            cPM_Demo_ReportFailure "Aligned Demo", SavedErrNumber, SavedErrSource, _
                SavedErrDescription
        End If
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Capture the original error details before cleanup
        SavedErrNumber = Err.Number
        SavedErrSource = Err.Source
        SavedErrDescription = Err.Description
    'Continue through the centralized cleanup path
        Resume CleanExit

End Sub

Public Sub cPM_RunDiagnostics()

'
'-------------------------------------------------------------------------------
'                                RUN DIAGNOSTICS
'-------------------------------------------------------------------------------
' PURPOSE
'   Logs the main diagnostic and informational properties of the current
'   environment
'
' WHY THIS EXISTS
'   Demo users benefit from a quick diagnostic view of the timer environment
'   and QPC-related characteristics without needing to inspect the class code
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Creates one cPerformanceManager instance
'   - Logs system tick information
'   - Logs QPC tick / frequency information
'
' ERROR POLICY
'   Restores the cPerformanceManager environment, then reports the error on
'   the results log and in a message through cPM_Demo_ReportFailure
'
' DEPENDENCIES
'   - Btn_Click
'   - cPM_Demo_PrepareInstance
'   - cPM_Demo_AppendLog
'   - cPM_Demo_ReportFailure
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME                 As String = "M_cPM_DEMO.cPM_RunDiagnostics"

    Dim PerfManager                 As cPerformanceManager   'Timer instance

    Dim SavedErrNumber      As Long                  'Captured error number
    Dim SavedErrSource      As String                'Captured error source
    Dim SavedErrDescription As String                'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail
    'Simulate a pressed button when the routine was launched by a shape
        Btn_Click
    'Prepare a timer instance using the current strict-mode setting
        Set PerfManager = cPM_Demo_PrepareInstance()

'-------------------------------------------------------------------------------
' LOG DIAGNOSTICS
'-------------------------------------------------------------------------------
    'Append the nominal system tick interval
        cPM_Demo_AppendLog "Diagnostics", 0, "", 0#, "", 0#, 0#, 0#, _
            PerfManager.Get_SystemTickInterval
    'Append the QPC tick interval
        cPM_Demo_AppendLog "Diagnostics", 0, "", 0#, "", 0#, 0#, 0#, _
            PerfManager.QPC_Get_SystemTickInterval
    'Append the QPC frequency text
        cPM_Demo_AppendLog "Diagnostics", 0, "", 0#, "", 0#, 0#, 0#, _
            PerfManager.QPC_FrequencyPerSecond
    'Append the QPC frequency numeric value
        cPM_Demo_AppendLog "Diagnostics", 0, "", 0#, "", 0#, 0#, 0#, _
            "QPC Frequency Value = " & CStr(PerfManager.QPC_FrequencyPerSecond_Value)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release environment changes deterministically
        If Not PerfManager Is Nothing Then
            On Error Resume Next
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
            On Error GoTo 0
        End If

    'Report a failure on the results log and in a message after cleanup
        If SavedErrNumber <> 0 Then
            cPM_Demo_ReportFailure "Diagnostics", SavedErrNumber, SavedErrSource, _
                SavedErrDescription
        End If
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Capture the original error details before cleanup
        SavedErrNumber = Err.Number
        SavedErrSource = Err.Source
        SavedErrDescription = Err.Description

    'Continue through the centralized cleanup path
        Resume CleanExit

End Sub

Public Sub cPM_RunOverheadDemo()

'
'-------------------------------------------------------------------------------
'                               RUN OVERHEAD DEMO
'-------------------------------------------------------------------------------
' PURPOSE
'   Measures and logs benchmark-overhead information for the currently selected
'   timing method
'
' WHY THIS EXISTS
'   A benchmark result is easier to interpret when users can also inspect the
'   approximate measurement overhead of the selected backend
'
'   This version assumes the corrected class design where:
'     - OverheadMeasurement_Seconds performs the numeric measurement
'     - OverheadMeasurement_Text can format an already measured overhead value
'       without taking a second measurement
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the selected timing method
'   - Reads the selected iteration count
'   - Shows coarse stage progress in the status bar
'   - Measures the numeric timing overhead once
'   - Formats the text output from the same measured value
'   - Appends one log row
'
' ERROR POLICY
'   Restores the cPerformanceManager environment, then reports the error on
'   the results log and in a message through cPM_Demo_ReportFailure
'
' DEPENDENCIES
'   - Btn_Click
'   - cPM_Demo_PrepareInstance
'   - cPM_Demo_GetMethodID
'   - cPM_Demo_GetIterations
'   - cPM_Demo_AppendLog
'   - cPM_Demo_ReportFailure
'   - Demo_SB_SetProgress
'
' NOTES
'   No progress is shown inside the measured loop because that would distort the
'   overhead measurement itself
'
' Author: Daniele Penza
' Updated: 2026-04-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME                 As String = "M_cPM_DEMO.cPM_RunOverheadDemo"

    Dim PerfManager                 As cPerformanceManager   'Timer instance

    Dim SavedErrNumber      As Long                  'Captured error number
    Dim SavedErrSource      As String                'Captured error source
    Dim SavedErrDescription As String                'Captured error description

    Dim MethodID            As Integer               'Selected timing method
    Dim Iterations          As Long                  'Selected iteration count
    Dim OverheadS           As Double                'Numeric overhead measurement
    Dim OverheadTxt         As String                'Formatted overhead text

    Dim CurrentStep     As Long     'Current stage progress step
    Const TotalSteps    As Long = 3 'Total number of visible execution stages

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail
    'Simulate a pressed button when the routine was launched by a shape
        Btn_Click
    'Initialize stage progress
        CurrentStep = 0
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Preparing overhead demo"
    'Read the selected timing method
        MethodID = cPM_Demo_GetMethodID()
    'Read the selected iteration count
        Iterations = cPM_Demo_GetIterations()
    'Prepare a timer instance using the current strict-mode setting
        Set PerfManager = cPM_Demo_PrepareInstance()

'-------------------------------------------------------------------------------
' RUN NUMERIC MEASUREMENT
'-------------------------------------------------------------------------------
    'Advance progress before numeric overhead measurement
        CurrentStep = 1
        Demo_SB_SetProgress CurrentStep, _
            TotalSteps, _
            "Measuring numeric overhead - " & PerfManager.MethodName(MethodID)
    'Measure numeric timing overhead once
        OverheadS = PerfManager.OverheadMeasurement_Seconds(MethodID, Iterations)

'-------------------------------------------------------------------------------
' FORMAT SAME MEASURED VALUE
'-------------------------------------------------------------------------------
    'Advance progress before text formatting
        CurrentStep = 2
        Demo_SB_SetProgress CurrentStep, _
            TotalSteps, _
            "Formatting overhead result - " & PerfManager.MethodName(MethodID)
    'Format the same measured numeric value without taking a second measurement
        OverheadTxt = PerfManager.OverheadMeasurement_Text(MethodID, Iterations, OverheadS)

'-------------------------------------------------------------------------------
' LOG RESULT
'-------------------------------------------------------------------------------
    'Append one results row for the overhead demo
        cPM_Demo_AppendLog "Overhead Demo", _
            MethodID, _
            PerfManager.MethodName(MethodID), _
            OverheadS, _
            OverheadTxt, _
            0#, _
            0#, _
            0#, _
            "Iterations=" & CStr(Iterations)

    'Mark completion in the status bar
        CurrentStep = 3
        Demo_SB_SetProgress CurrentStep, _
            TotalSteps, _
            "Overhead demo complete - " & PerfManager.MethodName(MethodID)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release environment changes deterministically
        If Not PerfManager Is Nothing Then
            On Error Resume Next
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
            On Error GoTo 0
        End If
    'Return control of the status bar to Excel
        Application.StatusBar = False
    'Report a failure on the results log and in a message after cleanup
        If SavedErrNumber <> 0 Then
            cPM_Demo_ReportFailure "Overhead Demo", SavedErrNumber, SavedErrSource, _
                SavedErrDescription
        End If
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Capture the original error details before cleanup
        SavedErrNumber = Err.Number
        SavedErrSource = Err.Source
        SavedErrDescription = Err.Description

    'Continue through the centralized cleanup path
        Resume CleanExit

End Sub

Public Sub cPM_RunPauseDemo()

'
'-------------------------------------------------------------------------------
'                                RUN PAUSE DEMO
'-------------------------------------------------------------------------------
' PURPOSE
'   Measures the requested Pause() scenario using QPC
'
' WHY THIS EXISTS
'   The demo workbook exposes pause controls separately from write / fill
'   workloads so users can inspect pause behavior and overshoot more directly
'
'   This version also shows coarse progress in the Excel status bar across the
'   main execution stages of the routine
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the selected pause seconds and pause method
'   - Uses QPC as the measurement backend
'   - Shows stage-level progress in the status bar
'   - Runs the selected pause scenario
'   - Appends one log row
'
' ERROR POLICY
'   Restores the cPerformanceManager environment, then reports the error on
'   the results log and in a message through cPM_Demo_ReportFailure
'
' DEPENDENCIES
'   - Btn_Click
'   - cPM_Demo_PrepareInstance
'   - cPM_Demo_GetPauseSeconds
'   - cPM_Demo_GetPauseMethod
'   - cPM_Demo_AppendLog
'   - cPM_Demo_ReportFailure
'   - Demo_SB_SetProgress
'
' NOTES
'   This routine cannot show true live pause progress because the waiting logic
'   runs inside cPM.Pause
'
' Author: Daniele Penza
' Updated: 2026-04-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME                 As String = "M_cPM_DEMO.cPM_RunPauseDemo"

    Dim PerfManager                 As cPerformanceManager   'Timer instance

    Dim SavedErrNumber      As Long                  'Captured error number
    Dim SavedErrSource      As String                'Captured error source
    Dim SavedErrDescription As String                'Captured error description

    Dim PauseS              As Double                'Requested pause seconds
    Dim PauseMethod         As Integer               'Requested pause method
    Dim ElapsedS            As Double                'Measured elapsed seconds
    Dim ElapsedTxt          As String                'Formatted elapsed text

    Dim CurrentStep     As Long     'Current stage progress step
    Const TotalSteps    As Long = 4 'Total number of visible execution stages

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail
    'Simulate a pressed button when the routine was launched by a shape
        Btn_Click
    'Initialize stage progress
        CurrentStep = 0
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Preparing pause demo"
    'Read the selected pause seconds
        PauseS = cPM_Demo_GetPauseSeconds()
    'Read the selected pause method
        PauseMethod = cPM_Demo_GetPauseMethod()
    'Prepare a timer instance using the current strict-mode setting; QPC is
    'selected by the StartTimer call below
        Set PerfManager = cPM_Demo_PrepareInstance()

'-------------------------------------------------------------------------------
' RUN PAUSE
'-------------------------------------------------------------------------------
    'Advance progress before starting the timing session
        CurrentStep = 1
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Starting QPC timing session"
    'Start a QPC timing session
        PerfManager.StartTimer 5, False
    'Advance progress before running the pause scenario
        CurrentStep = 2
        Demo_SB_SetProgress CurrentStep, _
            TotalSteps, _
            "Running pause scenario - Method " & CStr(PauseMethod) & _
            " | PauseSeconds=" & CStr(PauseS)
    'Run the selected pause scenario
        PerfManager.Pause PauseS, PauseMethod

'-------------------------------------------------------------------------------
' READ RESULTS
'-------------------------------------------------------------------------------
    'Advance progress before reading the results
        CurrentStep = 3
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Reading pause results"
    'Read numeric elapsed time
        ElapsedS = PerfManager.ElapsedSeconds()
    'Read formatted elapsed time without taking a second timing sample
        ElapsedTxt = PerfManager.ElapsedTime(, ElapsedS)

'-------------------------------------------------------------------------------
' LOG RESULT
'-------------------------------------------------------------------------------
    'Append one results row for the pause demo
        cPM_Demo_AppendLog "Pause Demo", _
            5, _
            PerfManager.MethodName(5), _
            ElapsedS, _
            ElapsedTxt, _
            PerfManager.T1, _
            PerfManager.T2, _
            PerfManager.ET, _
            "PauseSeconds=" & CStr(PauseS) & " | PauseMethod=" & CStr(PauseMethod)
    'Mark completion in the status bar
        CurrentStep = 4
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Pause demo complete"

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release environment changes deterministically
        If Not PerfManager Is Nothing Then
            On Error Resume Next
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
            On Error GoTo 0
        End If
    'Return control of the status bar to Excel
        Application.StatusBar = False
    'Report a failure on the results log and in a message after cleanup
        If SavedErrNumber <> 0 Then
            cPM_Demo_ReportFailure "Pause Demo", SavedErrNumber, SavedErrSource, _
                SavedErrDescription
        End If
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Capture the original error details before cleanup
        SavedErrNumber = Err.Number
        SavedErrSource = Err.Source
        SavedErrDescription = Err.Description

    'Continue through the centralized cleanup path
        Resume CleanExit

End Sub

Public Sub cPM_RunTWComparison()

'
'-------------------------------------------------------------------------------
'                               RUN TW COMPARISON
'-------------------------------------------------------------------------------
' PURPOSE
'   Compares the same worksheet workload with TW inactive and with the selected
'   TW mode active
'
' WHY THIS EXISTS
'   This routine lets the user compare the same formula-fill workload under two
'   conditions:
'     - normal Excel environment
'     - selected Time-Wasters suppression mode
'
'   This version also supports optional in-loop progress in the Excel status
'   bar for both passes, enabled only when the iteration count is high enough
'   to justify it
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the selected timing method, alignment flag, and TW mode
'   - Resolves the configured formula-fill target range
'   - Reads the configured formula text
'   - Reads the configured iteration count
'   - Runs one normal pass and one TW-managed pass
'   - Updates the status bar periodically inside each iterations loop only when
'     Iterations >= 100
'   - Appends one structured log row for each pass
'
' ERROR POLICY
'   Restores the cPerformanceManager environment, then reports the error on
'   the results log and in a message through cPM_Demo_ReportFailure
'
' DEPENDENCIES
'   - Btn_Click
'   - cPM_Demo_PrepareInstance
'   - cPM_Demo_GetMethodID
'   - cPM_Demo_GetAlignFlag
'   - cPM_Demo_GetTWMode
'   - cPM_Demo_GetFormulaTargetRange
'   - cPM_Demo_GetFormulaFillExpr
'   - cPM_Demo_GetIterations
'   - cPM_Demo_ApplyTWMode
'   - cPM_Demo_AppendLog
'   - cPM_Demo_ReportFailure
'   - Demo_SB_SetProgress
'   - cPM_Demo_MethodName
'
' NOTES
'   The configured formula text is expected to be stored in invariant Excel /
'   VBA formula syntax suitable for Range.Formula assignment, for example:
'
'     =RAND()
'     =ROW()*2
'     =SUM(A1:A10)
'
'   This routine intentionally uses Range.Formula rather than FormulaLocal
'   and therefore does not expect localized function names or locale-specific
'   list separators in the configured formula text
'
'   Showing progress inside the timed loops adds UI overhead and therefore
'   slightly contaminates the measurement. To reduce that effect:
'     - in-loop progress is shown only when Iterations >= 100
'     - the status bar is updated periodically rather than on every iteration
'
' Author: Daniele Penza
' Updated: 2026-04-19
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "M_cPM_DEMO.cPM_RunTWComparison"

    Dim PerfManager     As cPerformanceManager  'Timer instance
    Dim MethodID        As Integer              'Selected timing method
    Dim AlignFlag       As Boolean              'Selected alignment flag
    Dim TWMode          As String               'Selected TW mode
    Dim Target          As Range                'Worksheet target range
    Dim FormulaText     As String               'Configured formula text
    Dim Iterations      As Long                 'Configured iteration count
    Dim LoopIndex       As Long                 'Loop counter
    Dim ElapsedS        As Double               'Measured elapsed seconds
    Dim ElapsedTxt      As String               'Formatted elapsed text
    Dim ProgressEnabled As Boolean              'TRUE when in-loop progress should be shown
    Dim ProgressEvery   As Long                 'Status-bar update frequency

    Dim SavedErrNumber      As Long                  'Captured error number
    Dim SavedErrSource      As String                'Captured error source
    Dim SavedErrDescription As String                'Captured error description

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail
    'Simulate a pressed button when the routine was launched by a shape
        Btn_Click
    'Read the selected timing method
        MethodID = cPM_Demo_GetMethodID()
    'Read the selected alignment flag
        AlignFlag = cPM_Demo_GetAlignFlag()
    'Read the selected TW mode
        TWMode = cPM_Demo_GetTWMode()
    'Resolve the target worksheet range
        Set Target = cPM_Demo_GetFormulaTargetRange()
    'Read the configured formula text
        FormulaText = cPM_Demo_GetFormulaFillExpr()
    'Read the configured iteration count
        Iterations = cPM_Demo_GetIterations()

'-------------------------------------------------------------------------------
' RESOLVE PROGRESS POLICY
'-------------------------------------------------------------------------------
    'Enable in-loop progress only for sufficiently large iteration counts
        ProgressEnabled = (Iterations >= 100)
    'Resolve the in-loop update interval only when progress is enabled
        If ProgressEnabled Then
            ProgressEvery = Iterations \ 100
            If ProgressEvery < 1 Then
                ProgressEvery = 1
            End If
        End If

'-------------------------------------------------------------------------------
' RUN NORMAL PASS
'-------------------------------------------------------------------------------
    'Write an initial status-bar message for the normal pass when enabled
        If ProgressEnabled Then
            Demo_SB_SetProgress 0, Iterations, _
                "TW Comparison - Normal Pass - " & cPM_Demo_MethodName(MethodID)
        End If

    'Create and configure a timer instance for the normal pass
        Set PerfManager = cPM_Demo_PrepareInstance()
    'Clear the target range before the timed block
        Target.ClearContents
    'Start the normal timing session
        PerfManager.StartTimer MethodID, AlignFlag
    'Repeat the formula-fill workload for the configured number of iterations
        For LoopIndex = 1 To Iterations
            'Apply the configured invariant formula text to the target range
            Target.Formula = FormulaText
            'Update the status bar periodically during the timed loop when enabled
            If ProgressEnabled Then
                If (LoopIndex = 1) Or ((LoopIndex Mod ProgressEvery) = 0) Or (LoopIndex = Iterations) Then
                    Demo_SB_SetProgress LoopIndex, Iterations, _
                        "TW Comparison - Normal Pass - " & cPM_Demo_MethodName(MethodID)
                End If
            End If
        Next LoopIndex
    'Read the normal-pass results
        ElapsedS = PerfManager.ElapsedSeconds()
    'Read the formatted elapsed time without taking a second timing sample
        ElapsedTxt = PerfManager.ElapsedTime(, ElapsedS)
    'Append the normal-pass result row
        cPM_Demo_AppendLog "TW Comparison", _
            MethodID, _
            PerfManager.MethodName(MethodID), _
            ElapsedS, _
            ElapsedTxt, _
            PerfManager.T1, _
            PerfManager.T2, _
            PerfManager.ET, _
            "Rows=" & CStr(Target.Rows.Count) & _
            " | Iterations=" & CStr(Iterations) & _
            " | Align=" & CStr(AlignFlag) & _
            " | Formula=" & FormulaText & _
            " | TW=Normal"
    'Release the normal pass cleanly before starting the TW-managed pass
        PerfManager.ResetEnvironment
        Set PerfManager = Nothing

'-------------------------------------------------------------------------------
' RUN TW PASS
'-------------------------------------------------------------------------------
    'Write an initial status-bar message for the TW pass when enabled
        If ProgressEnabled Then
            Demo_SB_SetProgress 0, Iterations, _
                "TW Comparison - TW Pass - " & cPM_Demo_MethodName(MethodID)
        End If

    'Create and configure a timer instance for the TW pass
        Set PerfManager = cPM_Demo_PrepareInstance()
    'Apply the selected TW mode
        cPM_Demo_ApplyTWMode PerfManager, TWMode
    'Clear the target range before the timed block
        Target.ClearContents
    'Start the TW timing session
        PerfManager.StartTimer MethodID, AlignFlag
    'Repeat the formula-fill workload for the configured number of iterations
        For LoopIndex = 1 To Iterations
            'Apply the configured invariant formula text to the target range
            Target.Formula = FormulaText
            'Update the status bar periodically during the timed loop when enabled
            If ProgressEnabled Then
                If (LoopIndex = 1) Or ((LoopIndex Mod ProgressEvery) = 0) Or (LoopIndex = Iterations) Then
                    Demo_SB_SetProgress LoopIndex, Iterations, _
                        "TW Comparison - TW Pass - " & cPM_Demo_MethodName(MethodID)
                End If
            End If
        Next LoopIndex
    'Read the TW-pass results
        ElapsedS = PerfManager.ElapsedSeconds()
    'Read the formatted elapsed time without taking a second timing sample
        ElapsedTxt = PerfManager.ElapsedTime(, ElapsedS)
    'Append the TW-pass result row
        cPM_Demo_AppendLog "TW Comparison", _
            MethodID, _
            PerfManager.MethodName(MethodID), _
            ElapsedS, _
            ElapsedTxt, _
            PerfManager.T1, _
            PerfManager.T2, _
            PerfManager.ET, _
            "Rows=" & CStr(Target.Rows.Count) & _
            " | Iterations=" & CStr(Iterations) & _
            " | Align=" & CStr(AlignFlag) & _
            " | Formula=" & FormulaText & _
            " | TW=" & TWMode

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release any remaining environment changes
        If Not PerfManager Is Nothing Then
            On Error Resume Next
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
            On Error GoTo 0
        End If
    'Return control of the status bar to Excel
        Application.StatusBar = False
    'Release the worksheet range reference
        Set Target = Nothing
    'Report a failure on the results log and in a message after cleanup
        If SavedErrNumber <> 0 Then
            cPM_Demo_ReportFailure "TW Comparison", SavedErrNumber, SavedErrSource, _
                SavedErrDescription
        End If
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Capture the original error details before cleanup
        SavedErrNumber = Err.Number
        SavedErrSource = Err.Source
        SavedErrDescription = Err.Description
    'Continue through the centralized cleanup path
        Resume CleanExit

End Sub

Public Sub cPM_RunMeasuredBenchmark()

'
'-------------------------------------------------------------------------------
'                            RUN MEASURED BENCHMARK
'-------------------------------------------------------------------------------
' PURPOSE
'   Measures a fixed workload repeatedly, subtracts a dispatch-matched baseline
'   and logs the distribution of the retained samples
'
' WHY THIS EXISTS
'   One timing is one observation. This action shows the measurement harness:
'   repeated runs after warm-up, a baseline measured through the same
'   Application.Run path, the evidence counts, and the statistics a reader
'   should use (median, P95 and coefficient of variation)
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Reads the selected timing method and iteration count
'   - Uses the iteration count as the number of measured runs, kept within
'     cMinRuns to cMaxRuns, after cWarmupRuns discarded warm-up runs
'   - Measures cPM_Usage_Workload_Compute with MeasureProcedure and
'     cPM_Usage_BaselineEmpty with MeasureBaseline, with the same method and
'     run count
'   - Reports statistics only when every failed-read and rejected-sample count
'     is zero; otherwise logs the counts and says that no statistic is shown
'   - Appends one log row: Elapsed Seconds holds the net median (workload
'     median minus baseline median), Notes holds the evidence and statistics
'   - Reports the CV as undefined, without failing, when every workload sample
'     is zero, as a coarse clock can produce
'
' ERROR POLICY
'   Restores the cPerformanceManager environment, then reports the error on
'   the results log and in a message through cPM_Demo_ReportFailure
'
' DEPENDENCIES
'   - Btn_Click
'   - cPM_Demo_PrepareInstance
'   - cPM_Demo_GetMethodID
'   - cPM_Demo_GetIterations
'   - cPM_Demo_AppendLog
'   - cPM_Demo_ReportFailure
'   - Demo_SB_SetProgress
'   - cPM_Usage_Workload_Compute and cPM_Usage_BaselineEmpty in
'     M_cPM_USAGE_EXAMPLES
'
' NOTES
'   A count below zero means the run published nothing, not that nothing
'   failed, so the test is "not zero" rather than "greater than zero"
'
' Author: Daniele Penza
' Updated: 2026-11-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME                 As String = "M_cPM_DEMO.cPM_RunMeasuredBenchmark"

    Dim PerfManager                 As cPerformanceManager   'Timer instance

    Dim SavedErrNumber      As Long                  'Captured error number
    Dim SavedErrSource      As String                'Captured error source
    Dim SavedErrDescription As String                'Captured error description

    Dim MethodID            As Integer               'Selected timing method
    Dim Runs                As Long                  'Measured runs per vector
    Dim Work()              As Double                'Workload samples
    Dim Baseline()          As Double                'Baseline samples
    Dim WorkFailed          As Long                  'Workload failed reads
    Dim WorkStatus          As cPM_ReadStatus        'Workload last failure status
    Dim WorkRejected        As Long                  'Workload rejected samples
    Dim BaseFailed          As Long                  'Baseline failed reads
    Dim BaseStatus          As cPM_ReadStatus        'Baseline last failure status
    Dim BaseRejected        As Long                  'Baseline rejected samples
    Dim WorkMedian          As Double                'Workload median
    Dim BaseMedian          As Double                'Baseline median
    Dim NetMedian           As Double                'Workload minus baseline median
    Dim WorkP95             As Double                'Workload 95th percentile
    Dim WorkCv              As Double                'Workload coefficient of variation
    Dim CvText              As String                'Formatted CV, or why it is undefined
    Dim Evidence            As String                'Evidence part of the notes
    Dim Verdict             As String                'Variance verdict

    Dim CurrentStep     As Long         'Current stage progress step
    Const TotalSteps    As Long = 4     'Total number of visible execution stages
    Const cWarmupRuns   As Long = 3     'Discarded warm-up runs
    Const cMinRuns      As Long = 5     'Fewest measured runs
    Const cMaxRuns      As Long = 1000  'Most measured runs

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail
    'Simulate a pressed button when the routine was launched by a shape
        Btn_Click
    'Initialize stage progress
        CurrentStep = 0
        Demo_SB_SetProgress CurrentStep, TotalSteps, "Preparing measured benchmark"
    'Read the selected timing method
        MethodID = cPM_Demo_GetMethodID()
    'Read the selected iteration count and keep it within the run limits
        Runs = cPM_Demo_GetIterations()
        If Runs < cMinRuns Then Runs = cMinRuns
        If Runs > cMaxRuns Then Runs = cMaxRuns
    'Prepare a timer instance using the current strict-mode setting
        Set PerfManager = cPM_Demo_PrepareInstance()

'-------------------------------------------------------------------------------
' MEASURE WORKLOAD AND BASELINE
'-------------------------------------------------------------------------------
    'Measure the workload
        CurrentStep = 1
        Demo_SB_SetProgress CurrentStep, _
            TotalSteps, _
            "Measuring workload - " & PerfManager.MethodName(MethodID)
        Work = PerfManager.MeasureProcedure(cPM_MEASURED_WORKLOAD, Runs, cWarmupRuns, MethodID, _
            WorkFailed, WorkStatus, WorkRejected)
    'Measure the empty procedure through the same dispatch path
        CurrentStep = 2
        Demo_SB_SetProgress CurrentStep, _
            TotalSteps, _
            "Measuring baseline - " & PerfManager.MethodName(MethodID)
        Baseline = PerfManager.MeasureBaseline(cPM_MEASURED_BASELINE, Runs, cWarmupRuns, MethodID, _
            BaseFailed, BaseStatus, BaseRejected)

'-------------------------------------------------------------------------------
' LOG RESULT
'-------------------------------------------------------------------------------
    'Describe the evidence first, as workload / baseline
        CurrentStep = 3
        Demo_SB_SetProgress CurrentStep, _
            TotalSteps, _
            "Summarizing measured benchmark - " & PerfManager.MethodName(MethodID)
        Evidence = "Runs=" & CStr(Runs) & _
            "; Warmup=" & CStr(cWarmupRuns) & _
            "; FailedReads=" & CStr(WorkFailed) & "/" & CStr(BaseFailed) & _
            "; Rejected=" & CStr(WorkRejected) & "/" & CStr(BaseRejected)
    'Report statistics only from complete evidence
        If WorkFailed <> 0 Or WorkRejected <> 0 Or BaseFailed <> 0 Or BaseRejected <> 0 Then
            cPM_Demo_AppendLog "Measured Benchmark", _
                MethodID, _
                PerfManager.MethodName(MethodID), _
                0#, _
                "not reported", _
                0#, _
                0#, _
                0#, _
                Evidence & "; incomplete evidence, no statistics reported"
        Else
            WorkMedian = PerfManager.Stats_Median(Work)
            WorkP95 = PerfManager.Stats_Percentile(Work, 95#)
            BaseMedian = PerfManager.Stats_Median(Baseline)
            NetMedian = WorkMedian - BaseMedian
            'The CV is undefined when every sample is zero, which a coarse clock
            'such as method 6 (Now) can produce for a short workload (#213)
            If PerfManager.Stats_Mean(Work) > 0# Then
                WorkCv = PerfManager.Stats_CoefficientOfVariation(Work)
                CvText = Format$(WorkCv, "0.000")
                If PerfManager.Stats_IsContaminated(Work) Then
                    Verdict = "high variance, run again"
                Else
                    Verdict = "clean"
                End If
            Else
                CvText = "undefined"
                Verdict = "every sample is zero: the clock is too coarse for this workload"
            End If
            cPM_Demo_AppendLog "Measured Benchmark", _
                MethodID, _
                PerfManager.MethodName(MethodID), _
                NetMedian, _
                Format$(NetMedian * 1000#, "0.000") & " ms net median", _
                0#, _
                0#, _
                0#, _
                Evidence & _
                "; Median=" & Format$(WorkMedian, "0.000000") & _
                "; P95=" & Format$(WorkP95, "0.000000") & _
                "; Baseline=" & Format$(BaseMedian, "0.000000") & _
                "; CV=" & CvText & _
                "; " & Verdict
        End If

    'Mark completion in the status bar
        CurrentStep = 4
        Demo_SB_SetProgress CurrentStep, _
            TotalSteps, _
            "Measured benchmark complete - " & PerfManager.MethodName(MethodID)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release environment changes deterministically
        If Not PerfManager Is Nothing Then
            On Error Resume Next
            PerfManager.ResetEnvironment
            Set PerfManager = Nothing
            On Error GoTo 0
        End If
    'Return control of the status bar to Excel
        Application.StatusBar = False
    'Report a failure on the results log and in a message after cleanup
        If SavedErrNumber <> 0 Then
            cPM_Demo_ReportFailure "Measured Benchmark", SavedErrNumber, SavedErrSource, _
                SavedErrDescription
        End If
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Capture the original error details before cleanup
        SavedErrNumber = Err.Number
        SavedErrSource = Err.Source
        SavedErrDescription = Err.Description

    'Continue through the centralized cleanup path
        Resume CleanExit

End Sub

Public Sub cPM_ClearResultsLog()

'
'-------------------------------------------------------------------------------
'                               CLEAR RESULTS LOG
'-------------------------------------------------------------------------------
' PURPOSE
'   Clears the data rows from tbl_cPM_Log while preserving the table structure
'
' WHY THIS EXISTS
'   Demo users often need to reset the visible results area without rebuilding
'   the whole workbook layout
'
' INPUTS
'   None
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Deletes the current DataBodyRange when rows are present, then returns those
'   worksheet rows to the header height, since wrapped notes make them taller
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - Btn_Click
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_DEMO.cPM_ClearResultsLog"

    Dim Lo                  As ListObject       'Results-log table
    Dim FirstRow            As Long             'First worksheet row of the log body
    Dim RowCount            As Long             'Log body rows before the clear

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Enable structured cleanup on failure
        On Error GoTo CleanFail

    'Simulate a pressed button when the routine was launched by a shape
        Btn_Click

    'Resolve the results-log table on the demo sheet
        Set Lo = ThisWorkbook.Worksheets(cPM_SHEET_DEMO).ListObjects(cPM_TABLE_LOG)

'-------------------------------------------------------------------------------
' CLEAR BODY
'-------------------------------------------------------------------------------
    'Delete the table body when rows are present
        If Not Lo.DataBodyRange Is Nothing Then
            FirstRow = Lo.DataBodyRange.Row
            RowCount = Lo.DataBodyRange.Rows.Count
            Lo.DataBodyRange.Delete
            Lo.Parent.Rows(FirstRow).Resize(RowCount).RowHeight = Lo.HeaderRowRange.RowHeight
        End If

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
CleanExit:
    'Release the table reference
        Set Lo = Nothing
    'Exit before the error handler
        Exit Sub

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
CleanFail:
    'Re-raise the original error
        Err.Raise Err.Number, Err.Source, Err.Description ' style-ignore: RaiseSource

End Sub

'
'-------------------------------------------------------------------------------
'                  PRIVATE: DEMO INSTANCE / CONTROL READERS
'-------------------------------------------------------------------------------

Private Function cPM_Demo_MethodName(ByVal MethodID As Integer) As String

'
'-------------------------------------------------------------------------------
'                               DEMO METHOD NAME
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the display name of one timing method for demo/status-bar use
'
' WHY THIS EXISTS
'   Some demo/status-bar messages need a method label before a timer instance
'   has been created for the current loop iteration
'
' INPUTS
'   MethodID
'     Timing backend identifier
'
' RETURNS
'   String
'     Human-readable method label, or vbNullString when the ID is invalid
'
' BEHAVIOR
'   Maps the method IDs 1 to 6 to their display names and returns
'   vbNullString for any other value
'
' ERROR POLICY
'   Does not raise
'
' DEPENDENCIES
'   VBA library only
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-04-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the human-readable method label
        Select Case MethodID
            Case 1
                cPM_Demo_MethodName = "Timer"
            Case 2
                cPM_Demo_MethodName = "GetTickCount / GetTickCount64"
            Case 3
                cPM_Demo_MethodName = "timeGetTime"
            Case 4
                cPM_Demo_MethodName = "timeGetSystemTime"
            Case 5
                cPM_Demo_MethodName = "QPC"
            Case 6
                cPM_Demo_MethodName = "Now()"
            Case Else
                cPM_Demo_MethodName = vbNullString
        End Select

End Function

Private Function cPM_Demo_PrepareInstance() As cPerformanceManager

'
'-------------------------------------------------------------------------------
'                             PREPARE DEMO INSTANCE
'-------------------------------------------------------------------------------
' PURPOSE
'   Creates and configures one cPerformanceManager instance from the current
'   control-panel settings
'
' WHY THIS EXISTS
'   Every public demo action needs the same base class setup:
'     - create a fresh instance
'     - apply the current strict-mode setting
'
'   Centralizing that setup avoids duplication and prevents inconsistent
'   configuration across demo routines
'
' INPUTS
'   None
'
' RETURNS
'   cPerformanceManager
'     Newly created and configured instance
'
' ERROR POLICY
'   Raises errors normally
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME                 As String = "M_cPM_DEMO.cPM_Demo_PrepareInstance"

    Dim PerfManager                 As cPerformanceManager   'Configured class instance

'-------------------------------------------------------------------------------
' CREATE / CONFIGURE INSTANCE
'-------------------------------------------------------------------------------
    'Create a fresh timer instance
        Set PerfManager = New cPerformanceManager
    'Apply the selected strict-mode flag
        PerfManager.StrictMode = cPM_Demo_GetStrictFlag()

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the configured class instance
        Set cPM_Demo_PrepareInstance = PerfManager

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release the local instance reference
        Set PerfManager = Nothing

End Function

Private Function cPM_Demo_GetControlValue(ByVal NameText As String) As Variant

'
'-------------------------------------------------------------------------------
'                               GET CONTROL VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the current value of one workbook-level named control cell
'
' WHY THIS EXISTS
'   The demo workbook exposes its controls through workbook-level names so demo
'   logic can remain independent from hard-coded worksheet addresses
'
' INPUTS
'   NameText
'     Workbook-level defined name to read
'
' RETURNS
'   Variant
'     The value stored in the named cell
'
' ERROR POLICY
'   Raises errors normally
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the value from the workbook-level named control cell
        cPM_Demo_GetControlValue = ThisWorkbook.Names(NameText).RefersToRange.Value

End Function

Private Function cPM_Demo_GetMethodID() As Integer

'
'-------------------------------------------------------------------------------
'                                 GET METHOD ID
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads and normalizes the selected timing method from the demo control panel
'
' WHY THIS EXISTS
'   The timing-method control should always resolve into the documented method
'   range even when users type unexpected values manually
'
' RETURNS
'   Integer
'     Normalized method identifier between 1 and 6 inclusive
'
' ERROR POLICY
'   Raises errors normally
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_DEMO.cPM_Demo_GetMethodID"

    Dim V                   As Variant          'Raw control value

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Read the raw control value
        V = cPM_Demo_GetControlValue(cPM_NAME_METHOD)

'-------------------------------------------------------------------------------
' NORMALIZE
'-------------------------------------------------------------------------------
    'Coerce the control value into the documented method range
        If Val(V) < 1 Then
            cPM_Demo_GetMethodID = 1
        ElseIf Val(V) > 6 Then
            cPM_Demo_GetMethodID = 6
        Else
            cPM_Demo_GetMethodID = CInt(Val(V))
        End If

End Function

Private Function cPM_Demo_GetAlignFlag() As Boolean

'
'-------------------------------------------------------------------------------
'                                GET ALIGN FLAG
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the selected AlignToNextTick flag from the demo control panel
'
' RETURNS
'   Boolean
'     TRUE when the control contains TRUE, otherwise FALSE
'
' ERROR POLICY
'   Raises errors normally
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Convert the control value into a Boolean flag
        cPM_Demo_GetAlignFlag = _
            (UCase$(Trim$(CStr(cPM_Demo_GetControlValue(cPM_NAME_ALIGN)))) = "TRUE")

End Function

Private Function cPM_Demo_GetStrictFlag() As Boolean

'
'-------------------------------------------------------------------------------
'                                GET STRICT FLAG
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the selected StrictMode flag from the demo control panel
'
' RETURNS
'   Boolean
'     TRUE when the control contains TRUE, otherwise FALSE
'
' ERROR POLICY
'   Raises errors normally
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Convert the control value into a Boolean flag
        cPM_Demo_GetStrictFlag = _
            (UCase$(Trim$(CStr(cPM_Demo_GetControlValue(cPM_NAME_STRICT)))) = "TRUE")

End Function

Private Function cPM_Demo_GetPauseSeconds() As Double

'
'-------------------------------------------------------------------------------
'                               GET PAUSE SECONDS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads and normalizes the Pause Seconds control value
'
' RETURNS
'   Double
'     Pause seconds clamped to zero or above
'
' ERROR POLICY
'   Raises errors normally
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_DEMO.cPM_Demo_GetPauseSeconds"

    Dim V                   As Variant          'Raw control value

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Read the raw control value
        V = cPM_Demo_GetControlValue(cPM_NAME_PAUSESEC)

'-------------------------------------------------------------------------------
' NORMALIZE
'-------------------------------------------------------------------------------
    'Clamp negative values to zero
        If CDbl(V) < 0# Then
            cPM_Demo_GetPauseSeconds = 0#
        Else
            cPM_Demo_GetPauseSeconds = CDbl(V)
        End If

End Function

Private Function cPM_Demo_GetPauseMethod() As Integer

'
'-------------------------------------------------------------------------------
'                               GET PAUSE METHOD
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads and normalizes the Pause Method control value
'
' RETURNS
'   Integer
'     Pause method clamped to the documented range 1 to 4 inclusive
'
' ERROR POLICY
'   Raises errors normally
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_DEMO.cPM_Demo_GetPauseMethod"

    Dim V                   As Variant          'Raw control value

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Read the raw control value
        V = cPM_Demo_GetControlValue(cPM_NAME_PAUSEMETH)

'-------------------------------------------------------------------------------
' NORMALIZE
'-------------------------------------------------------------------------------
    'Coerce the pause method into the documented range
        If Val(V) < 1 Then
            cPM_Demo_GetPauseMethod = 1
        ElseIf Val(V) > 4 Then
            cPM_Demo_GetPauseMethod = 4
        Else
            cPM_Demo_GetPauseMethod = CInt(Val(V))
        End If

End Function

Private Function cPM_Demo_GetIterations() As Long

'
'-------------------------------------------------------------------------------
'                                GET ITERATIONS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads and normalizes the Iterations control value
'
' RETURNS
'   Long
'     Iteration count clamped to a minimum of 1
'
' ERROR POLICY
'   Raises errors normally
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_DEMO.cPM_Demo_GetIterations"

    Dim V                   As Variant          'Raw control value

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Read the raw control value
        V = cPM_Demo_GetControlValue(cPM_NAME_ITER)

'-------------------------------------------------------------------------------
' NORMALIZE
'-------------------------------------------------------------------------------
    'Clamp the iteration count to a minimum of 1
        If CLng(V) < 1 Then
            cPM_Demo_GetIterations = 1
        Else
            cPM_Demo_GetIterations = CLng(V)
        End If

End Function

Private Function cPM_Demo_GetRangeRows() As Long

'
'-------------------------------------------------------------------------------
'                                GET RANGE ROWS
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads and normalizes the Range Rows control value
'
' RETURNS
'   Long
'     Row count clamped to a minimum of 1
'
' ERROR POLICY
'   Raises errors normally
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_DEMO.cPM_Demo_GetRangeRows"

    Dim V                   As Variant          'Raw control value

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Read the raw control value
        V = cPM_Demo_GetControlValue(cPM_NAME_ROWS)

'-------------------------------------------------------------------------------
' NORMALIZE
'-------------------------------------------------------------------------------
    'Clamp the row count to a minimum of 1
        If CLng(V) < 1 Then
            cPM_Demo_GetRangeRows = 1
        Else
            cPM_Demo_GetRangeRows = CLng(V)
        End If

End Function

Private Function cPM_Demo_GetTWMode() As String

'
'-------------------------------------------------------------------------------
'                                  GET TW MODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Reads the selected TW mode text from the demo control panel
'
' RETURNS
'   String
'     Trimmed TW mode text
'
' ERROR POLICY
'   Raises errors normally
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the selected TW mode text
        cPM_Demo_GetTWMode = Trim$(CStr(cPM_Demo_GetControlValue(cPM_NAME_TWMODE)))

End Function

'
'-------------------------------------------------------------------------------
'                 PRIVATE: TW DISPATCH / RANGE / VALUE HELPERS
'-------------------------------------------------------------------------------

Private Sub cPM_Demo_ApplyTWMode(ByVal cPM As cPerformanceManager, ByVal TWMode As String)

'
'-------------------------------------------------------------------------------
'                                 APPLY TW MODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Applies the selected demo TW mode to one cPerformanceManager instance
'
' WHY THIS EXISTS
'   The demo workbook exposes user-friendly TW mode text, while the class
'   expects the corresponding TW enumeration flags
'
' INPUTS
'   cPM
'     Target cPerformanceManager instance
'
'   TWMode
'     Selected TW mode text from the control panel
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Raises errors normally
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DISPATCH
'-------------------------------------------------------------------------------
    'Apply the TW setting that matches the selected mode
        Select Case UCase$(TWMode)
            Case "", "NONE"
                'Do nothing when TW is not requested
            Case "ALL OFF"
                'Disable all supported TW settings
                cPM.TW_Turn_OFF TW_Enum.None
            Case "KEEP SCREENUPDATING"
                'Keep ScreenUpdating ON
                cPM.TW_Turn_OFF TW_Enum.ScreenUpdating
            Case "KEEP ENABLEEVENTS"
                'Keep EnableEvents ON
                cPM.TW_Turn_OFF TW_Enum.EnableEvents
            Case "KEEP SCREENUPDATING+ENABLEEVENTS"
                'Keep both ScreenUpdating and EnableEvents ON
                cPM.TW_Turn_OFF (TW_Enum.ScreenUpdating Or TW_Enum.EnableEvents)
            Case Else
            'Fallback: treat unknown text as no TW action
        End Select

End Sub

Private Function cPM_Demo_GetValueTargetRange() As Range

'
'-------------------------------------------------------------------------------
'                            GET VALUE TARGET RANGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Resolves the value-fill target range configured on DATA_cPM
'
' WHY THIS EXISTS
'   The demo control stores the value target anchor as text in a workbook-level
'   named input cell. This helper reads that configured text address, resolves
'   it to a real worksheet range, and resizes it to the requested row count
'
' RETURNS
'   Range
'     Resolved one-column value-fill target range
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - cPM_Demo_GetConfiguredTargetRange
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Resolve and return the configured value-fill target range
        Set cPM_Demo_GetValueTargetRange = cPM_Demo_GetConfiguredTargetRange(cPM_NAME_VALUEFILL)

End Function

Private Function cPM_Demo_GetFormulaTargetRange() As Range

'
'-------------------------------------------------------------------------------
'                           GET FORMULA TARGET RANGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Resolves the formula-fill target range configured on DATA_cPM
'
' WHY THIS EXISTS
'   The demo control stores the formula target anchor as text in a workbook-level
'   named input cell. This helper reads that configured text address, resolves
'   it to a real worksheet range, and resizes it to the requested row count
'
' RETURNS
'   Range
'     Resolved one-column formula-fill target range
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   - cPM_Demo_GetConfiguredTargetRange
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Resolve and return the configured formula-fill target range
        Set cPM_Demo_GetFormulaTargetRange = cPM_Demo_GetConfiguredTargetRange(cPM_NAME_FORMULAFILL)

End Function

Private Function cPM_Demo_GetConfiguredTargetRange(ByVal AddressNameText As String) As Range

'
'-------------------------------------------------------------------------------
'                          GET CONFIGURED TARGET RANGE
'-------------------------------------------------------------------------------
' PURPOSE
'   Resolves one configured DATA_cPM target range from a workbook-level named
'   cell containing the text address of the workload anchor cell
'
' WHY THIS EXISTS
'   Both value-fill and formula-fill workloads follow the same pattern:
'     - read a text address from a named cell
'     - resolve the anchor cell on DATA_cPM
'     - resize the anchor to the requested number of rows
'
'   Centralizing that logic avoids duplication and keeps both target-resolution
'   paths consistent
'
' INPUTS
'   AddressNameText
'     Workbook-level name whose cell contains the text address to resolve
'
' RETURNS
'   Range
'     Resolved one-column target range
'
' BEHAVIOR
'   - Reads the text address stored in the named cell
'   - Resolves it to one anchor cell on DATA_cPM
'   - Returns the anchor resized to the configured number of rows
'
' ERROR POLICY
'   Raises when:
'     - the configured address is blank
'     - the configured address cannot be resolved on DATA_cPM
'     - the configured address resolves to more than one cell
'     - the requested resized range would exceed worksheet row limits
'
' DEPENDENCIES
'   - cPM_Demo_GetRangeRows
'
' NOTES
'   The error numbers are vbObjectError + 2100 (blank address), + 2101 (more than
'   one cell), + 2102 (row limit exceeded) and + 2103 (address cannot be resolved)
'
' Author: Daniele Penza
' Updated: 2026-04-18
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME     As String = "cPM_Demo_GetConfiguredTargetRange" ' style-ignore: ProcName

    Dim WSData          As Worksheet    'DATA worksheet
    Dim TargetAddress   As String       'Configured anchor-cell address
    Dim AnchorCell      As Range        'Top-left anchor cell of the target range
    Dim RowCount        As Long         'Requested target row count
    Dim LastRequiredRow As Long         'Last row required by the resized target

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Resolve the DATA worksheet
        Set WSData = ThisWorkbook.Worksheets(cPM_SHEET_DATA)

'-------------------------------------------------------------------------------
' READ CONFIGURED TARGET ADDRESS
'-------------------------------------------------------------------------------
    'Read the text address stored in the workbook-level named input cell
        TargetAddress = _
            Trim$(CStr(ThisWorkbook.Names(AddressNameText).RefersToRange.Value))
    'Reject blank configured addresses
        If Len(TargetAddress) = 0 Then
            Err.Raise vbObjectError + 2100, PROC_NAME, _
                "The configured target address is blank for name '" & _
                AddressNameText & "'"
        End If

'-------------------------------------------------------------------------------
' RESOLVE TARGET ANCHOR
'-------------------------------------------------------------------------------
    'Resolve the configured target anchor on DATA_cPM
        On Error GoTo InvalidAddress ' style-ignore: OnErrorInit
        Set AnchorCell = WSData.Range(TargetAddress)
        On Error GoTo 0
    'Reject multi-cell configured addresses
        If AnchorCell.Cells.CountLarge <> 1 Then
            Err.Raise vbObjectError + 2101, PROC_NAME, _
                "The configured target address must resolve to exactly one cell on '" _
                & cPM_SHEET_DATA & "'"
        End If

'-------------------------------------------------------------------------------
' VALIDATE REQUESTED SIZE
'-------------------------------------------------------------------------------
    'Read the requested target row count
        RowCount = cPM_Demo_GetRangeRows()
    'Resolve the last worksheet row required by the resized target
        LastRequiredRow = AnchorCell.Row + RowCount - 1
    'Reject targets that would run past the worksheet row limit
        If LastRequiredRow > WSData.Rows.Count Then
            Err.Raise vbObjectError + 2102, PROC_NAME, _
                "The configured target range exceeds the available rows on '" & cPM_SHEET_DATA & "'"
        End If

'-------------------------------------------------------------------------------
' RETURN RESIZED RANGE
'-------------------------------------------------------------------------------
    'Return the target range resized to the requested number of rows
        Set cPM_Demo_GetConfiguredTargetRange = AnchorCell.Resize(RowCount, 1)

'-------------------------------------------------------------------------------
' EXIT PROCEDURE
'-------------------------------------------------------------------------------
    'Release the worksheet and anchor references
        Set AnchorCell = Nothing
        Set WSData = Nothing
    'Exit before the error handler
        Exit Function

'-------------------------------------------------------------------------------
' ERROR HANDLER
'-------------------------------------------------------------------------------
InvalidAddress:
    'Raise a clearer error when the configured address cannot be resolved
        Err.Raise vbObjectError + 2103, PROC_NAME, _
            "The configured target address '" & TargetAddress & "' is invalid on '" & cPM_SHEET_DATA & "'" ' style-ignore: ErrorCapture

End Function

Private Function cPM_Demo_GetValueFillValue() As Variant

'
'-------------------------------------------------------------------------------
'                             GET VALUE FILL VALUE
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the configured value used by value-fill demo workloads
'
' RETURNS
'   Variant
'     Value stored in cPM_ValueFillValue
'
' ERROR POLICY
'   Raises errors normally
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the configured value-fill value
        cPM_Demo_GetValueFillValue = ThisWorkbook.Names(cPM_NAME_VALUEFILLVALUE).RefersToRange.Value

End Function

Private Function cPM_Demo_GetFormulaFillExpr() As String

'
'-------------------------------------------------------------------------------
'                          GET FORMULA FILL EXPRESSION
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the configured formula text used by formula-fill demo workloads
'
' RETURNS
'   String
'     Formula text stored in cPM_FormulaFillExpr
'
' ERROR POLICY
'   Raises errors normally
'
' NOTES
'   The configured formula text is expected to be stored in invariant Excel /
'   VBA formula syntax suitable for Range.Formula assignment, for example:
'
'     =RAND()
'     =ROW()*2
'     =SUM(A1:A10)
'
'   This demo does not use FormulaLocal and therefore does not expect localized
'   function names or locale-specific list separators in the configured formula
'   text
'
' Author: Daniele Penza
' Updated: 2026-04-15
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' ASSIGN RESULT
'-------------------------------------------------------------------------------
    'Return the configured formula-fill expression text
        cPM_Demo_GetFormulaFillExpr = CStr(ThisWorkbook.Names(cPM_NAME_FORMULAFILLEXPR).RefersToRange.Value)

End Function

'
'-------------------------------------------------------------------------------
'                         PRIVATE: LOG APPEND HELPERS
'-------------------------------------------------------------------------------

Public Sub cPM_Demo_SetUnattended(ByVal Unattended As Boolean)

'
'-------------------------------------------------------------------------------
'                              SET UNATTENDED MODE
'-------------------------------------------------------------------------------
' PURPOSE
'   Switches failure reporting between a message box and the results log only
'
' WHY THIS EXISTS
'   A scripted build runs every demo action as a smoke test. A message box
'   would block it, so the build sets unattended mode and reads the failure
'   count instead. It also resets that count
'
' INPUTS
'   Unattended
'     TRUE: report failures on the results log only
'     FALSE: also show a message box (the default for interactive use)
'
' RETURNS
'   Nothing
'
' ERROR POLICY
'   Raises no errors
'
' Author: Daniele Penza
' Updated: 2026-11-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' STORE MODE
'-------------------------------------------------------------------------------
    'Store the reporting mode and start a new failure count
        m_Unattended = Unattended
        m_FailureCount = 0

End Sub

Public Function cPM_Demo_FailureCount() As Long

'
'-------------------------------------------------------------------------------
'                                 FAILURE COUNT
'-------------------------------------------------------------------------------
' PURPOSE
'   Returns the number of demo actions that failed since the last call to
'   cPM_Demo_SetUnattended
'
' WHY THIS EXISTS
'   A scripted smoke test reads it after running every demo action
'
' INPUTS
'   None
'
' RETURNS
'   Long
'     The failure count
'
' ERROR POLICY
'   Raises no errors
'
' Author: Daniele Penza
' Updated: 2026-11-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' RETURN FAILURE COUNT
'-------------------------------------------------------------------------------
    'Return the module-level failure count
        cPM_Demo_FailureCount = m_FailureCount

End Function

Private Sub cPM_Demo_ReportFailure( _
    ByVal ScenarioText As String, _
    ByVal ErrNumber As Long, _
    ByVal ErrSource As String, _
    ByVal ErrDescription As String)
'
'-------------------------------------------------------------------------------
'                                REPORT FAILURE
'-------------------------------------------------------------------------------
' PURPOSE
'   Reports a failed demo action on the results log and, when attended, in a
'   message box
'
' WHY THIS EXISTS
'   A demo action started from a button must not end in a VBA runtime-error
'   dialog: the failure is shown where the user is looking, without opening
'   the VBA editor (#47)
'
' INPUTS
'   ScenarioText
'     Scenario label of the failed action
'
'   ErrNumber, ErrSource, ErrDescription
'     The original error, captured before cleanup
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   - Increments the failure count
'   - Appends a "FAILED: <scenario>" row whose notes carry the error
'   - Shows a message box unless unattended mode is on
'
' ERROR POLICY
'   Never raises: a failure to log is ignored so the message still appears
'
' DEPENDENCIES
'   - cPM_Demo_AppendLog
'
' Author: Daniele Penza
' Updated: 2026-11-16
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_DEMO.cPM_Demo_ReportFailure"

    Dim Detail              As String           'Error text for the log and the message

'-------------------------------------------------------------------------------
' REPORT
'-------------------------------------------------------------------------------
    'Count the failure and compose its description
        m_FailureCount = m_FailureCount + 1
        Detail = "Error " & CStr(ErrNumber) & " (" & ErrSource & "): " & ErrDescription
    'Write the failure to the results log on a best-effort basis
        On Error Resume Next
        cPM_Demo_AppendLog "FAILED: " & ScenarioText, 0, vbNullString, 0#, vbNullString, _
            0#, 0#, 0#, Detail
        On Error GoTo 0
    'Show the failure unless a scripted build is running
        If Not m_Unattended Then
            MsgBox ScenarioText & " did not complete." & vbCrLf & vbCrLf & Detail, _
                vbExclamation, CPM_DEMO_TITLE
        End If

End Sub

Private Sub cPM_Demo_AppendLog( _
    ByVal ScenarioText As String, _
    ByVal MethodID As Integer, _
    ByVal MethodNameText As String, _
    ByVal ElapsedSecondsValue As Double, _
    ByVal ElapsedTimeText As String, _
    ByVal T1Value As Double, _
    ByVal T2Value As Double, _
    ByVal ETValue As Double, _
    ByVal NotesText As String)
'
'-------------------------------------------------------------------------------
'                                APPEND LOG ROW
'-------------------------------------------------------------------------------
' PURPOSE
'   Appends one result row to Tbl_cPM_Log on DEMO_cPM
'
' WHY THIS EXISTS
'   Every demo action should leave a persistent structured result so users can
'   compare runs directly in the workbook instead of relying only on the
'   Immediate Window
'
' INPUTS
'   ScenarioText
'     Scenario label
'
'   MethodID
'     Timing method identifier
'
'   MethodNameText
'     Timing method descriptive name
'
'   ElapsedSecondsValue
'     Numeric elapsed-seconds result
'
'   ElapsedTimeText
'     Human-readable elapsed-time result
'
'   T1Value
'     Logged T1 value
'
'   T2Value
'     Logged T2 value
'
'   ETValue
'     Logged ET value
'
'   NotesText
'     Free-text notes for the run
'
' RETURNS
'   Nothing
'
' BEHAVIOR
'   Wraps the method name, elapsed-time text and notes, and fits the row height
'   to them, never below the header height, so long text stays readable in a
'   narrow column. T1 and T2 use the General format, which adapts to the column
'   width, because they are absolute clock readings that can exceed 1E+09
'
' ERROR POLICY
'   Raises errors normally
'
' DEPENDENCIES
'   Excel ListObject and ListRow object model
'
' NOTES
'   None
'
' Author: Daniele Penza
' Updated: 2026-11-28
'-------------------------------------------------------------------------------

'-------------------------------------------------------------------------------
' DECLARE
'-------------------------------------------------------------------------------
    Const PROC_NAME         As String = "M_cPM_DEMO.cPM_Demo_AppendLog"

    Dim Lo                  As ListObject       'Results-log table
    Dim LR                  As ListRow          'Newly added log row
    Dim RunID               As Long             'Sequential run ID

'-------------------------------------------------------------------------------
' INITIALIZE
'-------------------------------------------------------------------------------
    'Resolve the results-log table on the demo sheet
        Set Lo = ThisWorkbook.Worksheets(cPM_SHEET_DEMO).ListObjects(cPM_TABLE_LOG)
    'Add one new row to the table
        Set LR = Lo.ListRows.Add
    'Compute the sequential run ID from the current body-row count
        RunID = Lo.ListRows.Count

'-------------------------------------------------------------------------------
' WRITE LOG FIELDS
'-------------------------------------------------------------------------------
    'Write the run ID
        LR.Range(1, 1).Value = RunID
        LR.Range(1, 1).HorizontalAlignment = xlCenter
    'Write the timestamp
        LR.Range(1, 2).Value = Now
        LR.Range(1, 2).HorizontalAlignment = xlCenter
    'Write the scenario label
        LR.Range(1, 3).Value = ScenarioText
        LR.Range(1, 3).HorizontalAlignment = xlCenter
    'Write the method ID
        LR.Range(1, 4).Value = MethodID
        LR.Range(1, 4).HorizontalAlignment = xlCenter
    'Write the method name
        LR.Range(1, 5).Value = MethodNameText
        LR.Range(1, 5).HorizontalAlignment = xlCenter
    'Write the numeric elapsed seconds
        LR.Range(1, 6).Value = ElapsedSecondsValue
        LR.Range(1, 6).HorizontalAlignment = xlCenter
    'Write the formatted elapsed time
        LR.Range(1, 7).Value = ElapsedTimeText
    'Write T1
        LR.Range(1, 8).Value = T1Value
        LR.Range(1, 8).HorizontalAlignment = xlCenter
    'Write T2
        LR.Range(1, 9).Value = T2Value
        LR.Range(1, 9).HorizontalAlignment = xlCenter
    'Write ET
        LR.Range(1, 10).Value = ETValue
        LR.Range(1, 10).HorizontalAlignment = xlCenter
    'Write notes
        LR.Range(1, 11).Value = NotesText

'-------------------------------------------------------------------------------
' FORMAT FIELDS
'-------------------------------------------------------------------------------
    'Format the timestamp
        LR.Range(1, 2).NumberFormat = "yyyy-mm-dd hh:mm:ss"
    'Format the elapsed values with fixed precision
        LR.Range(1, 6).NumberFormat = "0.000000000"
        LR.Range(1, 10).NumberFormat = "0.000000000"
    'T1 and T2 are absolute clock readings (Now() * 86400 is about 4E+09), which
    'a fixed nine-decimal format cannot show in the column; General adapts (#47)
        LR.Range(1, 8).NumberFormat = "General"
        LR.Range(1, 9).NumberFormat = "General"

    'Wrap the text columns and fit the row so nothing is cut off (#47)
        LR.Range(1, 5).WrapText = True
        LR.Range(1, 7).WrapText = True
        LR.Range(1, 11).WrapText = True
        LR.Range(1, 11).HorizontalAlignment = xlLeft
        LR.Range.VerticalAlignment = xlCenter
        LR.Range.EntireRow.AutoFit
    'Never let a short row fall below the header height
        If LR.Range.RowHeight < Lo.HeaderRowRange.RowHeight Then
            LR.Range.RowHeight = Lo.HeaderRowRange.RowHeight
        End If

'-------------------------------------------------------------------------------
' RELEASE REFERENCES
'-------------------------------------------------------------------------------
    'Release the table and row references
        Set LR = Nothing
        Set Lo = Nothing

End Sub

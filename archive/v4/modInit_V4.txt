Attribute VB_Name = "modInit_V4"

Option Explicit

' ============================================================================
'  MODULE  : modInit_V4
'  PURPOSE : Initialization for the HTM -> PDIX migration tool.
'            V4.2 changes:
'              - Outputs go to "Output_Migration_YYYY-MM-DD" folder
'                (created next to the source HTM, not next to the .xlsm)
'              - Tracking sheets live in a SEPARATE Report .xlsx workbook,
'                NOT in this .xlsm. The .xlsm stays clean.
'  COMPANION: modConfig, MigrationTool_V4_FULL
'  VERSION : 4.2
' ============================================================================


' ============================================================================
'  PUBLIC STATE (shared with MigrationTool_V4_FULL via Public scope)
' ============================================================================

Public g_objWb            As Workbook         ' THIS .xlsm (host)
Public g_wbReport         As Workbook         ' Separate Report.xlsx
Public g_shTreeView       As Worksheet        ' In the Report workbook
Public g_shMapping        As Worksheet
Public g_shSummary        As Worksheet
Public g_shErrors         As Worksheet
Public g_strOutputDir     As String           ' Output_Migration_YYYY-MM-DD\
Public g_strSourceHtm     As String           ' Selected HTM path
Public g_strReportPath    As String           ' Final .xlsx report path
Public g_strPdixPath      As String           ' Final .pdix path
Public g_dblTimeStart     As Double           ' Migration start (Timer)

' --- Saved Excel runtime settings (restored on cleanup) ---
Private m_blnSavedScreen   As Boolean
Private m_blnSavedEvents   As Boolean
Private m_blnSavedAlerts   As Boolean
Private m_lngSavedCalc     As Long
Private m_blnSettingsSaved As Boolean


' ============================================================================
'  CONSTANTS
' ============================================================================

' --- Sheet names inside the Report workbook ---
Public Const SHEET_TREEVIEW As String = "TreeView"
Public Const SHEET_MAPPING  As String = "Mapping"
Public Const SHEET_SUMMARY  As String = "Summary"
Public Const SHEET_ERRORS   As String = "Errors"

' --- Column counts per sheet ---
Public Const TV_COLS  As Long = 17
Public Const MAP_COLS As Long = 9

' --- Status enumeration values ---
Public Const STATUS_MIGRATED    As String = "MIGRATED"
Public Const STATUS_CONTAINER   As String = "CONTAINER"
Public Const STATUS_UNSUPPORTED As String = "UNSUPPORTED"
Public Const STATUS_SKIPPED     As String = "SKIPPED"
Public Const STATUS_ERROR       As String = "ERROR"

' --- Output folder name pattern ---
Private Const OUTPUT_DIR_PREFIX As String = "Output_Migration_"


' ============================================================================
'  PUBLIC ENTRY POINTS
' ============================================================================

' ---------------------------------------------------------------
'  InitGlobal : top-level setup called once per migration run.
'  Saves Excel runtime, switches to batch mode, resets timer.
'  NOTE: it does NOT yet create the Report workbook -- that happens
'        in InitScreen() once we know the HTM path and folder.
' ---------------------------------------------------------------
Public Sub InitGlobal()

    Set g_objWb = ThisWorkbook

    SaveExcelSettings
    ConfigureExcelForBatch

    g_dblTimeStart = Timer
End Sub


' ---------------------------------------------------------------
'  InitScreen : per-screen setup after the user picks the HTM.
'   1. Build dated output folder Output_Migration_YYYY-MM-DD
'   2. Compose final pdix and report paths
'   3. Create a fresh Report .xlsx workbook with 4 sheets
' ---------------------------------------------------------------
Public Sub InitScreen(ByVal strHtmPath As String)

    Dim objFso     As Object
    Dim strHtmDir  As String
    Dim strBase    As String
    Dim strDate    As String

    g_strSourceHtm = strHtmPath
    Set objFso = CreateObject("Scripting.FileSystemObject")

    ' --- 1. Dated output folder, next to the HTM ---
    strHtmDir = objFso.GetParentFolderName(strHtmPath)
    strDate = Format(Date, "yyyy-mm-dd")
    g_strOutputDir = strHtmDir & "\" & OUTPUT_DIR_PREFIX & strDate & "\"

    If Not objFso.FolderExists(g_strOutputDir) Then
        objFso.CreateFolder g_strOutputDir
    End If

    ' --- 2. Output paths ---
    strBase = objFso.GetBaseName(strHtmPath)
    g_strPdixPath = g_strOutputDir & strBase & ".pdix"
    g_strReportPath = g_strOutputDir & strBase & "_Report.xlsx"

    ' --- 3. Create / replace the Report workbook ---
    CreateReportWorkbook
End Sub


' ---------------------------------------------------------------
'  FinalizeReport : save Report.xlsx, close it, return path.
'  Called near the end of RunMigration (after sheets are populated).
' ---------------------------------------------------------------
Public Sub FinalizeReport()

    On Error Resume Next

    If Not g_wbReport Is Nothing Then
        ' Activate first sheet for nicer initial view
        g_wbReport.Worksheets(SHEET_SUMMARY).Activate

        ' Suppress "file already exists" prompt
        Application.DisplayAlerts = False
        g_wbReport.SaveAs Filename:=g_strReportPath, _
                          FileFormat:=51            ' xlOpenXMLWorkbook
        Application.DisplayAlerts = m_blnSavedAlerts

        g_wbReport.Close SaveChanges:=False
        Set g_wbReport = Nothing
    End If

    Set g_shTreeView = Nothing
    Set g_shMapping = Nothing
    Set g_shSummary = Nothing
    Set g_shErrors = Nothing

    On Error GoTo 0
End Sub


' ---------------------------------------------------------------
'  CleanupGlobal : restore Excel settings, even on error path.
'  If the Report workbook is still open, close it without saving.
' ---------------------------------------------------------------
Public Sub CleanupGlobal()

    On Error Resume Next
    If Not g_wbReport Is Nothing Then
        g_wbReport.Close SaveChanges:=False
        Set g_wbReport = Nothing
    End If
    On Error GoTo 0

    RestoreExcelSettings
End Sub


' ============================================================================
'  EXCEL RUNTIME CONFIG
' ============================================================================

Private Sub SaveExcelSettings()
    If m_blnSettingsSaved Then Exit Sub
    m_blnSavedScreen = Application.ScreenUpdating
    m_blnSavedEvents = Application.EnableEvents
    m_blnSavedAlerts = Application.DisplayAlerts
    m_lngSavedCalc = Application.Calculation
    m_blnSettingsSaved = True
End Sub


Private Sub ConfigureExcelForBatch()
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = xlCalculationManual
    Application.Cursor = xlWait
    Application.StatusBar = "Migration starting..."
End Sub


Private Sub RestoreExcelSettings()
    On Error Resume Next
    If m_blnSettingsSaved Then
        Application.ScreenUpdating = m_blnSavedScreen
        Application.EnableEvents = m_blnSavedEvents
        Application.DisplayAlerts = m_blnSavedAlerts
        Application.Calculation = m_lngSavedCalc
        m_blnSettingsSaved = False
    Else
        Application.ScreenUpdating = True
        Application.EnableEvents = True
        Application.DisplayAlerts = True
        Application.Calculation = xlCalculationAutomatic
    End If
    Application.Cursor = xlDefault
    Application.StatusBar = False
    On Error GoTo 0
End Sub


' ============================================================================
'  REPORT WORKBOOK MANAGEMENT
' ============================================================================

' ---------------------------------------------------------------
'  CreateReportWorkbook : new .xlsx workbook with 4 named sheets,
'                        each pre-populated with header row.
' ---------------------------------------------------------------
Private Sub CreateReportWorkbook()

    Dim wbNew  As Workbook
    Dim sh     As Worksheet
    Dim lngI   As Long

    ' --- New blank workbook ---
    Set wbNew = Workbooks.Add
    Set g_wbReport = wbNew

    ' --- Remove every default sheet except the first one (will be renamed) ---
    Application.DisplayAlerts = False
    Do While wbNew.Worksheets.Count > 1
        wbNew.Worksheets(wbNew.Worksheets.Count).Delete
    Loop
    Application.DisplayAlerts = True

    ' --- Rename + add the 4 we need: Summary first (front sheet) ---
    wbNew.Worksheets(1).Name = SHEET_SUMMARY
    Set g_shSummary = wbNew.Worksheets(SHEET_SUMMARY)

    Set g_shErrors = wbNew.Worksheets.Add(After:=g_shSummary)
    g_shErrors.Name = SHEET_ERRORS

    Set g_shMapping = wbNew.Worksheets.Add(After:=g_shErrors)
    g_shMapping.Name = SHEET_MAPPING

    Set g_shTreeView = wbNew.Worksheets.Add(After:=g_shMapping)
    g_shTreeView.Name = SHEET_TREEVIEW

    ' --- Headers ---
    WriteSummaryHeaders g_shSummary
    WriteMappingHeaders g_shErrors
    WriteMappingHeaders g_shMapping
    WriteTreeViewHeaders g_shTreeView
End Sub


' ---------------------------------------------------------------
'  EnsureSheet : kept as a public helper for any code that may
'                still want to look up by name.
' ---------------------------------------------------------------
Public Function EnsureSheet(ByVal strName As String) As Worksheet

    Dim shResult As Worksheet
    Dim wbTarget As Workbook

    If Not g_wbReport Is Nothing Then
        Set wbTarget = g_wbReport
    Else
        Set wbTarget = ThisWorkbook
    End If

    On Error Resume Next
    Set shResult = wbTarget.Worksheets(strName)
    On Error GoTo 0

    If shResult Is Nothing Then
        Set shResult = wbTarget.Worksheets.Add( _
            After:=wbTarget.Worksheets(wbTarget.Worksheets.Count))
        shResult.Name = strName
    End If

    Set EnsureSheet = shResult
End Function


' ---------------------------------------------------------------
'  WriteTreeViewHeaders : header row for TreeView sheet.
' ---------------------------------------------------------------
Private Sub WriteTreeViewHeaders(ByVal sh As Worksheet)

    Dim arrHdr() As Variant

    arrHdr = Array( _
        "Depth", "ID", "TagName", "Type", "Role", _
        "OffLeft", "OffTop", "Left", "Top", _
        "Width", "Height", "Rotation", _
        "LineColor", "FillColor", "LineWidth", _
        "Status", "Notes")

    sh.Range("A1").Resize(1, TV_COLS).Value = arrHdr
    With sh.Range("A1").Resize(1, TV_COLS)
        .Font.Bold = True
        .Interior.Color = RGB(220, 230, 245)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
    End With
End Sub


' ---------------------------------------------------------------
'  WriteMappingHeaders : header row for Mapping / Errors sheet.
' ---------------------------------------------------------------
Private Sub WriteMappingHeaders(ByVal sh As Worksheet)

    Dim arrHdr() As Variant

    arrHdr = Array( _
        "HTM_ID", "Type", "Role", "Status", _
        "PDIX_Symbol", "DCS_Tag", _
        "Source_L", "Source_T", "Notes")

    sh.Range("A1").Resize(1, MAP_COLS).Value = arrHdr
    With sh.Range("A1").Resize(1, MAP_COLS)
        .Font.Bold = True
        .Interior.Color = RGB(220, 245, 230)
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
    End With
End Sub


' ---------------------------------------------------------------
'  WriteSummaryHeaders : layout for Summary sheet.
' ---------------------------------------------------------------
Private Sub WriteSummaryHeaders(ByVal sh As Worksheet)

    sh.Range("A1").Value = "Migration Summary"
    With sh.Range("A1")
        .Font.Bold = True
        .Font.Size = 14
        .Interior.Color = RGB(245, 230, 220)
    End With
    sh.Range("A2").Value = "Metric"
    sh.Range("B2").Value = "Value"
    With sh.Range("A2:B2")
        .Font.Bold = True
        .Borders(xlEdgeBottom).LineStyle = xlContinuous
    End With

    sh.Columns("A").ColumnWidth = 32
    sh.Columns("B").ColumnWidth = 60
End Sub


' ============================================================================
'  END OF MODULE  --  modInit_V4  (V4.2)
' ============================================================================


Attribute VB_Name = "modV5Main"

Option Explicit

' ============================================================================
'  MODULE  : modV5Main
'  PURPOSE : Public entry point RunMigration() + the 13-step pipeline,
'            counter reset, and result message.
'
'  Part of the MODULAR V5 build (src/modular/). Shares state through
'  modV5Globals. Do not import alongside src/combined/.
' ============================================================================

' ============================================================================
'  SECTION 3 -- MAIN ENTRY POINT
' ============================================================================

Public Sub RunMigration()

    Dim strHtmPath    As String
    Dim strHtmContent As String
    Dim objDoc        As Object
    Dim dictBgData    As Object

    On Error GoTo ErrHandler

    ' --- 0. Initialize workbook, sheets, runtime settings ---
    InitGlobal

    ' --- 0b. Load configuration from Experion.xlsx (defaults if missing) ---
    Application.StatusBar = "Loading configuration..."
    LoadConfig

    ' --- 1. Pick HTM file ---
    strHtmPath = PromptForHtmFile()
    If strHtmPath = "" Then GoTo Cleanup

    ' --- 2. Build dated output folder + create Report .xlsx workbook ---
    InitScreen strHtmPath
    ResetCounters

    ' --- 3. Read HTM (CP1250) ---
    Application.StatusBar = "Reading HTM file..."
    strHtmContent = ReadHtmFile(strHtmPath)
    If strHtmContent = "" Then
        MsgBox "Failed to read HTM file or file is empty.", vbExclamation
        GoTo Cleanup
    End If

    ' --- 4. PreParse BEHAVIOR tokens (must run before MSHTML strips them) ---
    Application.StatusBar = "Pre-parsing element types..."
    Set g_dictBehaviors = PreParseBehaviors(strHtmContent)

    ' --- 5. Build MSHTML DOM ---
    Application.StatusBar = "Parsing HTML DOM..."
    Set objDoc = LoadHtmlDom(strHtmContent)
    If objDoc Is Nothing Then
        MsgBox "Failed to build DOM (MSHTML).", vbCritical
        GoTo Cleanup
    End If

    ' --- 6. Read canvas (id=Background) and compute scale ratio ---
    Application.StatusBar = "Reading canvas properties..."
    Set dictBgData = ParseScreenDom(objDoc)
    CalculateScaleRatio dictBgData

    ' --- 7. Allocate buffers ---
    ' Pre-allocate generously: realistic DCS screens have 500-3000 nodes;
    ' 16384 leaves plenty of headroom and avoids 2D ReDim Preserve traps.
    ReDim g_arrSymbols(8191)
    ReDim g_arrTreeRows(16383, TV_COLS - 1)
    ReDim g_arrMapRows(16383, MAP_COLS - 1)
    ReDim g_arrErrRows(4095, MAP_COLS - 1)

    ' --- 8. Recursive traversal from id="Page" ---
    Application.StatusBar = "Traversing DOM tree..."
    TraverseFromPage objDoc

    ' --- 9. Write PDIX file (path computed by InitScreen) ---
    Application.StatusBar = "Writing PDIX..."
    WritePdixFile dictBgData

    ' --- 10. Flush tracking buffers to the Report workbook ---
    Application.StatusBar = "Writing tracking sheets..."
    FlushTreeViewSheet
    FlushMappingSheet
    FlushErrorsSheet
    WriteSummarySheet

    ' --- 11. Release DOM (must be AFTER all writes) ---
    Set objDoc = Nothing

    ' --- 12. Save & close Report workbook ---
    Application.StatusBar = "Saving report..."
    FinalizeReport

    ' --- 13. Cleanup runtime ---
    CleanupGlobal

    Application.StatusBar = "Done in " & _
        Format(Timer - g_dblTimeStart, "0.00") & " s"

    MsgBox BuildResultMessage(), vbInformation, "HTM -> PDIX"
    Exit Sub

Cleanup:
    CleanupGlobal
    Exit Sub

ErrHandler:
    Dim strErr As String
    strErr = "Migration error " & Err.Number & ": " & Err.Description
    CleanupGlobal
    MsgBox strErr, vbCritical, "RunMigration"
End Sub


' ---------------------------------------------------------------
'  ResetCounters : zero out all per-screen counters and indices.
' ---------------------------------------------------------------
Public Sub ResetCounters()
    g_lngSymIdx = 0
    g_lngTreeIdx = 0
    g_lngMapIdx = 0
    g_lngErrIdx = 0
    g_lngProcessed = 0
    g_lngTotalDivs = 0

    g_lngStatNodes = 0
    g_lngStatContainers = 0
    g_lngStatLeaves = 0
    g_lngStatMigrated = 0
    g_lngStatUnsupported = 0
    g_lngStatSkipped = 0
    g_lngStatErrors = 0

    ' --- Symbol registry (Symbol0 is reserved for the background) ---
    g_lngNameCtr = 0
    Set g_dictSymL = CreateObject("Scripting.Dictionary")
    Set g_dictSymT = CreateObject("Scripting.Dictionary")
    Set g_dictSymW = CreateObject("Scripting.Dictionary")
    Set g_dictSymH = CreateObject("Scripting.Dictionary")
    g_dictSymL.CompareMode = 1
    g_dictSymT.CompareMode = 1
    g_dictSymW.CompareMode = 1
    g_dictSymH.CompareMode = 1
End Sub


' ---------------------------------------------------------------
'  BuildResultMessage : friendly summary shown in the final MsgBox.
' ---------------------------------------------------------------
Public Function BuildResultMessage() As String

    Dim dblPct As Double
    Dim strMsg As String

    If g_lngStatLeaves > 0 Then
        dblPct = g_lngStatMigrated * 100# / g_lngStatLeaves
    End If

    strMsg = "Migration finished." & vbCrLf & vbCrLf
    strMsg = strMsg & _
        "Total nodes:    " & g_lngStatNodes & vbCrLf & _
        "Containers:     " & g_lngStatContainers & vbCrLf & _
        "Leaves:         " & g_lngStatLeaves & vbCrLf & vbCrLf
    strMsg = strMsg & _
        "MIGRATED:       " & g_lngStatMigrated & vbCrLf & _
        "UNSUPPORTED:    " & g_lngStatUnsupported & vbCrLf & _
        "SKIPPED:        " & g_lngStatSkipped & vbCrLf & _
        "ERRORS:         " & g_lngStatErrors & vbCrLf & vbCrLf
    strMsg = strMsg & _
        "Migration rate: " & Format(dblPct, "0.0") & "%" & vbCrLf & _
        "Time:           " & Format(Timer - g_dblTimeStart, "0.00") & " s"
    strMsg = strMsg & vbCrLf & vbCrLf & _
        "Output folder:" & vbCrLf & g_strOutputDir & vbCrLf & vbCrLf & _
        "Files:" & vbCrLf & _
        "  - " & Mid(g_strPdixPath, InStrRev(g_strPdixPath, "\") + 1) & vbCrLf & _
        "  - " & Mid(g_strReportPath, InStrRev(g_strReportPath, "\") + 1)

    BuildResultMessage = strMsg
End Function

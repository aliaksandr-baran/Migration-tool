Attribute VB_Name = "modV6Main"

Option Explicit

' ============================================================================
'  MODULE  : modV6Main  (EXPERIMENTAL -- live-IE parser variant)
'  PURPOSE : Public entry point RunMigration() -- same pipeline shape as
'            src/modular/modV6Main.bas, minus the CP1250 read + BEHAVIOR
'            pre-parse steps (unnecessary with a live-IE DOM, see
'            modV6Dom.bas), plus IE process cleanup on every exit path.
'
'            Output contract is UNCHANGED: same PDIX JSON writer
'            (WritePdixFile, src/modular/modV6Pdix.bas, untouched), same
'            Report .xlsx (TreeView/Mapping/Summary/Errors, untouched),
'            same capability matrix as documented in README.md/ANALYSIS.md.
'            Only the DOM-acquisition layer changes.
'
'  ASSEMBLY: part of the EXPERIMENTAL live-IE-parser V6 variant
'            (src/experimental/V6_IEParser/) -- see README.md in this
'            folder for the full module list. This file REPLACES
'            src/modular/modV6Main.bas; do not import both.
' ============================================================================

' ============================================================================
'  SECTION 3 -- MAIN ENTRY POINT
' ============================================================================

Public Sub RunMigration()

    Dim strHtmPath    As String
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

    ' --- 3. Build DOM via a live, hidden IE instance (legacy-style parser).
    ' No separate CP1250 read + PreParseBehaviors pass: IE opens and decodes
    ' the file itself, and "behavior:url(#...)" survives on the live style
    ' attribute (see modV6Dom.bas header). Trade-off: encoding is no longer
    ' pinned to Windows-1250 the way the modular build's ADODB.Stream read
    ' pins it -- IE picks its own charset. See README.md in this folder. ---
    Application.StatusBar = "Parsing HTML DOM (live IE)..."
    Set objDoc = LoadHtmlDom(strHtmPath)
    If objDoc Is Nothing Then
        MsgBox "Failed to build DOM via Internet Explorer automation." & vbCrLf & _
               "Check that Internet Explorer is installed and registered for " & _
               "COM automation on this machine (CreateObject(""InternetExplorer." & _
               "Application"")), and that no security-zone prompt is blocking " & _
               "the local-file navigation.", vbCritical
        GoTo Cleanup
    End If

    ' --- 4. Read canvas (id=Background) and compute scale ratio ---
    Application.StatusBar = "Reading canvas properties..."
    Set dictBgData = ParseScreenDom(objDoc)
    CalculateScaleRatio dictBgData

    ' --- 5. Allocate buffers ---
    ' Pre-allocate generously: realistic DCS screens have 500-3000 nodes;
    ' 16384 leaves plenty of headroom and avoids 2D ReDim Preserve traps.
    ReDim g_arrSymbols(8191)
    ReDim g_arrTreeRows(16383, TV_COLS - 1)
    ReDim g_arrMapRows(16383, MAP_COLS - 1)
    ReDim g_arrErrRows(4095, MAP_COLS - 1)

    ' --- 6. Recursive traversal from id="Page" ---
    Application.StatusBar = "Traversing DOM tree..."
    TraverseFromPage objDoc

    ' --- 7. Write PDIX file (path computed by InitScreen) ---
    Application.StatusBar = "Writing PDIX..."
    WritePdixFile dictBgData

    ' --- 8. Flush tracking buffers to the Report workbook ---
    Application.StatusBar = "Writing tracking sheets..."
    FlushTreeViewSheet
    FlushMappingSheet
    FlushErrorsSheet
    WriteSummarySheet

    ' --- 9. Release DOM and quit the hidden IE instance (must be AFTER all
    ' writes -- quitting IE earlier would invalidate objDoc mid-traversal) ---
    Set objDoc = Nothing
    QuitIE

    ' --- 10. Save & close Report workbook ---
    Application.StatusBar = "Saving report..."
    FinalizeReport

    ' --- 11. Cleanup runtime ---
    CleanupGlobal

    Application.StatusBar = "Done in " & _
        Format(Timer - g_dblTimeStart, "0.00") & " s"

    MsgBox BuildResultMessage(), vbInformation, "HTM -> PDIX"
    Exit Sub

Cleanup:
    QuitIE
    CleanupGlobal
    Exit Sub

ErrHandler:
    Dim strErr As String
    strErr = "Migration error " & Err.Number & ": " & Err.Description
    QuitIE
    CleanupGlobal
    MsgBox strErr, vbCritical, "RunMigration"
End Sub


' ---------------------------------------------------------------
'  ResetCounters : zero out all per-screen counters and indices.
'  Unchanged from src/modular/modV6Main.bas.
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
'  Unchanged from src/modular/modV6Main.bas.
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

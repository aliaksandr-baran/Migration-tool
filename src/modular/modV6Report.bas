Attribute VB_Name = "modV6Report"

Option Explicit

' ============================================================================
'  MODULE  : modV6Report
'  PURPOSE : Report workbook population -- TreeView, Mapping, Errors,
'            Summary flush + formatting.
'
'  Part of the MODULAR V6 build (src/modular/). Shares state through
'  modV6Globals. Do not import alongside src/combined/.
' ============================================================================

' ============================================================================
'  SECTION 9 -- TRACKING (TreeView, Mapping, Errors, Summary sheets)
' ============================================================================

' ---------------------------------------------------------------
'  LogTreeNode : append a row to the in-memory TreeView buffer.
'  Order MUST match the headers in modInit_V4.WriteTreeViewHeaders.
' ---------------------------------------------------------------
Public Sub LogTreeNode(ByVal dictMerged As Object, _
                         ByVal strTagName As String, _
                         ByVal lngDepth As Long, _
                         ByVal strRole As String)

    EnsureTreeCapacity

    g_arrTreeRows(g_lngTreeIdx, 0) = lngDepth
    g_arrTreeRows(g_lngTreeIdx, 1) = SafeStr(dictMerged("id"))
    g_arrTreeRows(g_lngTreeIdx, 2) = strTagName
    g_arrTreeRows(g_lngTreeIdx, 3) = SafeStr(dictMerged("type"))
    g_arrTreeRows(g_lngTreeIdx, 4) = strRole
    g_arrTreeRows(g_lngTreeIdx, 5) = SafeDbl(dictMerged("offset_left"))
    g_arrTreeRows(g_lngTreeIdx, 6) = SafeDbl(dictMerged("offset_top"))
    g_arrTreeRows(g_lngTreeIdx, 7) = SafeDbl(dictMerged("left"))
    g_arrTreeRows(g_lngTreeIdx, 8) = SafeDbl(dictMerged("top"))
    g_arrTreeRows(g_lngTreeIdx, 9) = SafeDbl(dictMerged("width"))
    g_arrTreeRows(g_lngTreeIdx, 10) = SafeDbl(dictMerged("height"))
    g_arrTreeRows(g_lngTreeIdx, 11) = SafeDbl(dictMerged("rotation"))
    g_arrTreeRows(g_lngTreeIdx, 12) = SafeStr(dictMerged("linecolor"))
    g_arrTreeRows(g_lngTreeIdx, 13) = SafeStr(dictMerged("fillcolor"))
    g_arrTreeRows(g_lngTreeIdx, 14) = SafeDbl(dictMerged("linewidth"))
    g_arrTreeRows(g_lngTreeIdx, 15) = ""    ' Status (filled later via map)
    g_arrTreeRows(g_lngTreeIdx, 16) = ""    ' Notes

    g_lngTreeIdx = g_lngTreeIdx + 1
End Sub


' ---------------------------------------------------------------
'  LogMapping : append a row to Mapping buffer (and Errors buffer
'  if the status warrants attention).
' ---------------------------------------------------------------
Public Sub LogMapping(ByVal dictMerged As Object, _
                        ByVal strTagName As String, _
                        ByVal strRole As String, _
                        ByVal strStatus As String, _
                        ByVal strSymName As String, _
                        ByVal strNote As String)

    EnsureMapCapacity

    Dim strTag As String
    strTag = SafeStr(dictMerged("dcs_tag"))
    If strTag <> "" And g_strPIPrefix <> "" Then
        ' Prepend PI prefix only if tag isn't already qualified
        If InStr(strTag, "\\") = 0 Then strTag = g_strPIPrefix & strTag
    End If

    g_arrMapRows(g_lngMapIdx, 0) = SafeStr(dictMerged("id"))
    g_arrMapRows(g_lngMapIdx, 1) = SafeStr(dictMerged("type"))
    g_arrMapRows(g_lngMapIdx, 2) = strRole
    g_arrMapRows(g_lngMapIdx, 3) = strStatus
    g_arrMapRows(g_lngMapIdx, 4) = strSymName
    g_arrMapRows(g_lngMapIdx, 5) = strTag
    g_arrMapRows(g_lngMapIdx, 6) = SafeDbl(dictMerged("offset_left")) + _
                                    SafeDbl(dictMerged("left"))
    g_arrMapRows(g_lngMapIdx, 7) = SafeDbl(dictMerged("offset_top")) + _
                                    SafeDbl(dictMerged("top"))
    g_arrMapRows(g_lngMapIdx, 8) = strNote
    g_lngMapIdx = g_lngMapIdx + 1

    ' --- Mirror ERROR / UNSUPPORTED / SKIPPED rows to the Errors sheet ---
    If strStatus = STATUS_ERROR Or strStatus = STATUS_UNSUPPORTED _
       Or strStatus = STATUS_SKIPPED Then
        EnsureErrCapacity
        g_arrErrRows(g_lngErrIdx, 0) = SafeStr(dictMerged("id"))
        g_arrErrRows(g_lngErrIdx, 1) = SafeStr(dictMerged("type"))
        g_arrErrRows(g_lngErrIdx, 2) = strRole
        g_arrErrRows(g_lngErrIdx, 3) = strStatus
        g_arrErrRows(g_lngErrIdx, 4) = strSymName
        g_arrErrRows(g_lngErrIdx, 5) = strTag
        g_arrErrRows(g_lngErrIdx, 6) = SafeDbl(dictMerged("offset_left")) + _
                                        SafeDbl(dictMerged("left"))
        g_arrErrRows(g_lngErrIdx, 7) = SafeDbl(dictMerged("offset_top")) + _
                                        SafeDbl(dictMerged("top"))
        g_arrErrRows(g_lngErrIdx, 8) = strNote
        g_lngErrIdx = g_lngErrIdx + 1
    End If

    ' --- Stamp the most recent TreeView row with this status (best-effort)
    '     so the TreeView sheet shows MIGRATED/UNSUPPORTED inline. ---
    If g_lngTreeIdx > 0 Then
        g_arrTreeRows(g_lngTreeIdx - 1, 15) = strStatus
        If strNote <> "" Then
            g_arrTreeRows(g_lngTreeIdx - 1, 16) = strNote
        End If
    End If
End Sub


' ---------------------------------------------------------------
'  EnsureTreeCapacity : safe copy-grow for 2D buffer.
'  VBA limitation: ReDim Preserve cannot resize a non-LAST dimension
'  of a multi-dim array (raises Error 9).  Workaround: allocate a new
'  larger array and copy contents row-by-row.
' ---------------------------------------------------------------
Public Sub EnsureTreeCapacity()

    Dim arrNew()  As Variant
    Dim lngOldUB  As Long, lngNewUB As Long
    Dim lngI      As Long, lngJ As Long

    lngOldUB = UBound(g_arrTreeRows, 1)
    If g_lngTreeIdx < lngOldUB - 1 Then Exit Sub

    lngNewUB = lngOldUB * 2 + 1
    ReDim arrNew(lngNewUB, TV_COLS - 1)

    For lngI = 0 To g_lngTreeIdx - 1
        For lngJ = 0 To TV_COLS - 1
            arrNew(lngI, lngJ) = g_arrTreeRows(lngI, lngJ)
        Next lngJ
    Next lngI

    g_arrTreeRows = arrNew
End Sub


' ---------------------------------------------------------------
'  EnsureMapCapacity : safe copy-grow.
' ---------------------------------------------------------------
Public Sub EnsureMapCapacity()

    Dim arrNew()  As Variant
    Dim lngOldUB  As Long, lngNewUB As Long
    Dim lngI      As Long, lngJ As Long

    lngOldUB = UBound(g_arrMapRows, 1)
    If g_lngMapIdx < lngOldUB - 1 Then Exit Sub

    lngNewUB = lngOldUB * 2 + 1
    ReDim arrNew(lngNewUB, MAP_COLS - 1)

    For lngI = 0 To g_lngMapIdx - 1
        For lngJ = 0 To MAP_COLS - 1
            arrNew(lngI, lngJ) = g_arrMapRows(lngI, lngJ)
        Next lngJ
    Next lngI

    g_arrMapRows = arrNew
End Sub


' ---------------------------------------------------------------
'  EnsureErrCapacity : safe copy-grow.
' ---------------------------------------------------------------
Public Sub EnsureErrCapacity()

    Dim arrNew()  As Variant
    Dim lngOldUB  As Long, lngNewUB As Long
    Dim lngI      As Long, lngJ As Long

    lngOldUB = UBound(g_arrErrRows, 1)
    If g_lngErrIdx < lngOldUB - 1 Then Exit Sub

    lngNewUB = lngOldUB * 2 + 1
    ReDim arrNew(lngNewUB, MAP_COLS - 1)

    For lngI = 0 To g_lngErrIdx - 1
        For lngJ = 0 To MAP_COLS - 1
            arrNew(lngI, lngJ) = g_arrErrRows(lngI, lngJ)
        Next lngJ
    Next lngI

    g_arrErrRows = arrNew
End Sub


' ---------------------------------------------------------------
'  FlushTreeViewSheet : single bulk write of the buffer to the sheet.
' ---------------------------------------------------------------
Public Sub FlushTreeViewSheet()

    Dim arrSlice() As Variant
    Dim lngI As Long, lngJ As Long

    If g_lngTreeIdx = 0 Then Exit Sub

    ReDim arrSlice(1 To g_lngTreeIdx, 1 To TV_COLS)
    For lngI = 0 To g_lngTreeIdx - 1
        For lngJ = 0 To TV_COLS - 1
            arrSlice(lngI + 1, lngJ + 1) = g_arrTreeRows(lngI, lngJ)
        Next lngJ
    Next lngI

    g_shTreeView.Range("A2").Resize(g_lngTreeIdx, TV_COLS).Value = arrSlice

    ApplyTreeViewFormatting
End Sub


' ---------------------------------------------------------------
'  FlushMappingSheet : bulk write of Mapping buffer.
' ---------------------------------------------------------------
Public Sub FlushMappingSheet()

    Dim arrSlice() As Variant
    Dim lngI As Long, lngJ As Long

    If g_lngMapIdx = 0 Then Exit Sub

    ReDim arrSlice(1 To g_lngMapIdx, 1 To MAP_COLS)
    For lngI = 0 To g_lngMapIdx - 1
        For lngJ = 0 To MAP_COLS - 1
            arrSlice(lngI + 1, lngJ + 1) = g_arrMapRows(lngI, lngJ)
        Next lngJ
    Next lngI

    g_shMapping.Range("A2").Resize(g_lngMapIdx, MAP_COLS).Value = arrSlice

    ApplyMappingFormatting g_shMapping, g_lngMapIdx
End Sub


' ---------------------------------------------------------------
'  FlushErrorsSheet : bulk write of Errors buffer (subset of Mapping).
' ---------------------------------------------------------------
Public Sub FlushErrorsSheet()

    Dim arrSlice() As Variant
    Dim lngI As Long, lngJ As Long

    If g_lngErrIdx = 0 Then Exit Sub

    ReDim arrSlice(1 To g_lngErrIdx, 1 To MAP_COLS)
    For lngI = 0 To g_lngErrIdx - 1
        For lngJ = 0 To MAP_COLS - 1
            arrSlice(lngI + 1, lngJ + 1) = g_arrErrRows(lngI, lngJ)
        Next lngJ
    Next lngI

    g_shErrors.Range("A2").Resize(g_lngErrIdx, MAP_COLS).Value = arrSlice

    ApplyMappingFormatting g_shErrors, g_lngErrIdx
End Sub


' ---------------------------------------------------------------
'  WriteSummarySheet : aggregate counters as Metric / Value pairs.
' ---------------------------------------------------------------
Public Sub WriteSummarySheet()

    Dim lngRow As Long
    Dim dblPct As Double
    Dim arr() As Variant

    lngRow = 3
    g_shSummary.Cells(lngRow, 1).Value = "Source HTM"
    g_shSummary.Cells(lngRow, 2).Value = g_strSourceHtm
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "Output folder"
    g_shSummary.Cells(lngRow, 2).Value = g_strOutputDir
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "PDIX file"
    g_shSummary.Cells(lngRow, 2).Value = g_strPdixPath
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "Report file"
    g_shSummary.Cells(lngRow, 2).Value = g_strReportPath
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "Time elapsed (s)"
    g_shSummary.Cells(lngRow, 2).Value = Format(Timer - g_dblTimeStart, "0.00")
    lngRow = lngRow + 2

    ' --- Configuration block (read from Experion.xlsx) ---
    g_shSummary.Cells(lngRow, 1).Value = "Configuration"
    g_shSummary.Cells(lngRow, 1).Font.Bold = True
    g_shSummary.Cells(lngRow, 1).Interior.Color = RGB(220, 230, 245)
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "Config source"
    g_shSummary.Cells(lngRow, 2).Value = g_strConfigSource
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "Font size conv"
    g_shSummary.Cells(lngRow, 2).Value = g_dblFontSizeConv
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "PI prefix"
    g_shSummary.Cells(lngRow, 2).Value = g_strPIPrefix
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "Unit prefix SK"
    g_shSummary.Cells(lngRow, 2).Value = g_strUnitPrefixSK
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "Unit prefix EN"
    g_shSummary.Cells(lngRow, 2).Value = g_strUnitPrefixEN
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "Default line color"
    g_shSummary.Cells(lngRow, 2).Value = g_strDefaultLineColor
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "Styles loaded"
    g_shSummary.Cells(lngRow, 2).Value = g_lngStylesLoaded
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "HDX properties loaded"
    g_shSummary.Cells(lngRow, 2).Value = g_lngHdxLoaded
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "Screens dictionary"
    g_shSummary.Cells(lngRow, 2).Value = g_lngScreensLoaded
    lngRow = lngRow + 2

    g_shSummary.Cells(lngRow, 1).Value = "Total nodes traversed"
    g_shSummary.Cells(lngRow, 2).Value = g_lngStatNodes
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "Containers"
    g_shSummary.Cells(lngRow, 2).Value = g_lngStatContainers
    lngRow = lngRow + 1
    g_shSummary.Cells(lngRow, 1).Value = "Leaves"
    g_shSummary.Cells(lngRow, 2).Value = g_lngStatLeaves
    lngRow = lngRow + 2

    g_shSummary.Cells(lngRow, 1).Value = STATUS_MIGRATED
    g_shSummary.Cells(lngRow, 2).Value = g_lngStatMigrated
    g_shSummary.Cells(lngRow, 1).Interior.Color = RGB(220, 245, 220)
    lngRow = lngRow + 1

    g_shSummary.Cells(lngRow, 1).Value = STATUS_UNSUPPORTED
    g_shSummary.Cells(lngRow, 2).Value = g_lngStatUnsupported
    g_shSummary.Cells(lngRow, 1).Interior.Color = RGB(255, 240, 200)
    lngRow = lngRow + 1

    g_shSummary.Cells(lngRow, 1).Value = STATUS_SKIPPED
    g_shSummary.Cells(lngRow, 2).Value = g_lngStatSkipped
    g_shSummary.Cells(lngRow, 1).Interior.Color = RGB(255, 235, 200)
    lngRow = lngRow + 1

    g_shSummary.Cells(lngRow, 1).Value = STATUS_ERROR
    g_shSummary.Cells(lngRow, 2).Value = g_lngStatErrors
    g_shSummary.Cells(lngRow, 1).Interior.Color = RGB(255, 215, 215)
    lngRow = lngRow + 2

    If g_lngStatLeaves > 0 Then
        dblPct = g_lngStatMigrated * 100# / g_lngStatLeaves
    End If
    g_shSummary.Cells(lngRow, 1).Value = "Migration rate (%)"
    g_shSummary.Cells(lngRow, 2).Value = Format(dblPct, "0.0")
    With g_shSummary.Cells(lngRow, 1).Resize(1, 2)
        .Font.Bold = True
        .Interior.Color = RGB(220, 230, 245)
    End With

    ' Note: do NOT AutoFit columns -- col B already set to 60 wide in
    ' WriteSummaryHeaders so long file paths stay readable.
End Sub


' ---------------------------------------------------------------
'  ApplyTreeViewFormatting : color rows by Status, autofit columns.
' ---------------------------------------------------------------
Public Sub ApplyTreeViewFormatting()

    Dim lngI As Long
    Dim strStat As String
    Dim rngRow As Range

    For lngI = 0 To g_lngTreeIdx - 1
        strStat = CStr(g_arrTreeRows(lngI, 15))
        If strStat <> "" Then
            Set rngRow = g_shTreeView.Range("A" & (lngI + 2)).Resize(1, TV_COLS)
            ColorRowByStatus rngRow, strStat
        End If
    Next lngI

    g_shTreeView.Columns("A:Q").AutoFit
End Sub


' ---------------------------------------------------------------
'  ApplyMappingFormatting : color rows by Status.
' ---------------------------------------------------------------
Public Sub ApplyMappingFormatting(ByVal sh As Worksheet, _
                                    ByVal lngRows As Long)

    Dim lngI As Long
    Dim strStat As String
    Dim rngRow As Range

    For lngI = 1 To lngRows
        strStat = CStr(sh.Cells(lngI + 1, 4).Value)
        Set rngRow = sh.Range("A" & (lngI + 1)).Resize(1, MAP_COLS)
        ColorRowByStatus rngRow, strStat
    Next lngI

    sh.Columns("A:I").AutoFit
End Sub


' ---------------------------------------------------------------
'  ColorRowByStatus : single-cell -> row color helper.
' ---------------------------------------------------------------
Public Sub ColorRowByStatus(ByVal rngRow As Range, _
                              ByVal strStat As String)

    Select Case strStat
        Case STATUS_MIGRATED:    rngRow.Interior.Color = RGB(232, 248, 232)
        Case STATUS_CONTAINER:   rngRow.Interior.Color = RGB(240, 240, 248)
        Case STATUS_UNSUPPORTED: rngRow.Interior.Color = RGB(255, 245, 220)
        Case STATUS_SKIPPED:     rngRow.Interior.Color = RGB(255, 235, 200)
        Case STATUS_ERROR:       rngRow.Interior.Color = RGB(255, 220, 220)
    End Select
End Sub

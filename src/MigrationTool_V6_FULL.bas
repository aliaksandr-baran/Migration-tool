Attribute VB_Name = "MigrationTool_V6_FULL"

Option Explicit

' ============================================================================
'  MODULE  : MigrationTool_V6_FULL
'  PURPOSE : Convert Honeywell Experion DCS HTM screen files into
'            PI Vision PDIX (JSON).  All configuration (Inputs,
'            Screens, Styles, HDX) is read directly from the host
'            workbook (Experion.xlsm).  Outputs land in a dated
'            "Output_Migration_YYYY-MM-DD" folder next to the HTM.
'
'  COMPANIONS:
'    modConfig   -- reads ThisWorkbook sheets Inputs/Screens/Styles/HDX
'    modInit_V4  -- creates output folder and Report .xlsx workbook
'
'  VERSION : 6.0 — V5's recursive leaf-only migration + group-and-rotate,
'                   plus shape-object (.sha shapelink) migration
'
'  WHAT'S NEW IN V6
'  -----------------
'  - HSC "shape" library references (class="hsc.shape.1": valve bodies,
'    GSH navigation icons, page/ack push-buttons) are now detected
'    reliably via their CSS class instead of the BEHAVIOR token (whose
'    extra "url(#HSCShapeLinkBehavior)" prefix broke the generic 2-hash
'    parse and produced an unmatched type string).
'  - Composite shapes (children are ordinary DIV primitives) already
'    migrated correctly in V5 through plain recursion; this was invisible
'    in the audit trail only.  Shapes that reach the traversal as a bare
'    LEAF (no decomposable DOM children -- e.g. a pushbutton icon) used
'    to vanish as UNSUPPORTED; V6 emits a bounding-box "rectangle"
'    placeholder for them instead (ConvertShapeToSymbol), annotated in
'    the Mapping sheet since the real vector art lives in an external
'    .sha file this tool does not parse.
'
'  ARCHITECTURE NOTES  (ported from legacy ProcessBook read_html)
'  ------------------
'  - DOM parser : MSHTML in-process via CreateObject("htmlfile")
'  - PreParseBehaviors() runs BEFORE DOM build to capture BEHAVIOR tokens
'  - TraverseNode() = recursive walker that RETURNS the collection of
'    symbol names produced by a node + its subtree.  Leaf/container rule:
'        0 DIV children   -> leaf      -> draw ONE symbol (its name returned)
'        1+ DIV children  -> container -> inherit + recurse; never drawn
'    "Draw only leaves, no parents" -- containers contribute nothing of
'    their own, only their leaf descendants.
'  - Rotation = GROUP-AND-ROTATE (legacy):
'        * children are recursed with rotation reset to 0 (base angle)
'        * a rotated container wraps its subtree's symbols in a PDIX
'          "group" symbol and rotates the group
'        * a single rotated leaf is rotated in place
'        * rotation is NOT inherited; each node owns its own
'        * NormalizeRotation maps DCS angle to PI Vision (360 - a); the
'          HDX -1 sentinel means "unset" -> 0
'  - Coordinates: % CSS resolved against parent abs size; left/top
'    accumulate down the tree (abs_left/abs_top), width/height replace.
'  - Property inheritance: LineColor, LineWidth, FillColor, FontSize,
'    FontColor cascade parent -> child.
'  - Line vs polyline: 4 point tokens = line, 6+ = polyline
'  - Bounding box of a line = point extents +/- stroke-width margin
'  - Every emitted symbol records its PIV bounding box so a parent
'    group can compute the union box of its children.
'  - FmtDbl() forces a period as decimal separator (SK/CZ locale fix)
'  - HTM is read CP1250, PDIX is written UTF-8 without BOM
'  - PDIX "Name" field = description from Screens sheet (EN > SK > basename)
'  - Mapping/TreeView/Errors/Summary report sheets = debug + audit trail
'
'  OUTPUT FILES
'  ------------
'  Two files in Output_Migration_YYYY-MM-DD\ next to the HTM:
'    - <basename>.pdix          : UTF-8 JSON for PI Vision import
'    - <basename>_Report.xlsx   : 4 sheets (Summary, Errors, Mapping,
'                                  TreeView) - audit trail
'
'  - Naming  : Hungarian (str, int, lng, dbl, bln, obj, col, dict, arr)
'  - Comments: English (per project standard)
' ============================================================================


' ============================================================================
'  SECTION 1 -- CONSTANTS
' ============================================================================

' --- PI Vision canvas (reverse-engineered from display_46077.pdix) ---
Private Const PIV_LEFT          As Double = 11.34
Private Const PIV_TOP           As Double = 61.23
Private Const PIV_MAX_WIDTH     As Double = 1667.68
Private Const PIV_MAX_HEIGHT    As Double = 708.66
Private Const PIV_PARENT_ID     As Long = 4411

' --- Line bounding-box geometry ---
Private Const LINE_PERP_BASE    As Double = 1.89
Private Const LINE_PERP_INC     As Double = 0.38
Private Const LINE_ALONG_BASE   As Double = 0.76
Private Const LINE_MIN_BOX      As Double = 0.5

' --- Element-type markers ---
Private Const TYPE_LINE         As String = "line"
Private Const TYPE_POLYLINE     As String = "polyline"
Private Const TYPE_RECT         As String = "rect"
Private Const TYPE_OVAL         As String = "oval"
Private Const TYPE_TEXT         As String = "text"
Private Const TYPE_VALUE        As String = "value"
Private Const TYPE_POLYGON      As String = "polygon"
Private Const TYPE_ROUNDRECT    As String = "roundrect"
Private Const TYPE_WEDGE        As String = "wedge"
Private Const TYPE_SHAPE        As String = "shape"     ' HSC shapelink (.sha) leaf
Private Const TYPE_VALVE        As String = "valve"     ' reserved, unused
Private Const TYPE_INDICATOR    As String = "indicator" ' reserved, unused
Private Const TYPE_UNKNOWN      As String = ""

' --- Defaults / placeholders ---
Private Const DEFAULT_BG_COLOR    As String = "#c0c0c0"
Private Const DEFAULT_LINE_COLOR  As String = "rgba(0,0,0,1)"
Private Const TRANSPARENT_FILL    As String = "rgba(255,255,255,0)"

' --- Misc ---
Private Const DOEVENTS_EVERY    As Long = 25      ' DoEvents period


' ============================================================================
'  SECTION 2 -- MODULE-LEVEL STATE
' ============================================================================

' --- Conversion state ---
Private g_dblScaleRatio  As Double      ' HTM-to-PDIX uniform scale
Private g_dictBehaviors  As Object      ' lcase(id) -> element type
Private g_arrSymbols()   As String      ' PDIX symbol JSON accumulator
Private g_lngSymIdx      As Long
Private g_lngProcessed   As Long
Private g_lngTotalDivs   As Long

' --- Symbol naming + bounding-box registry (for group-and-rotate) ---
' Every emitted symbol (leaf or group) gets a unique sequential name and
' has its PIV-space bounding box recorded so a parent group can compute the
' union box of its children.  Names are referenced by group "Children".
Private g_lngNameCtr     As Long        ' running symbol counter (Symbol0 = bg)
Private g_dictSymL       As Object      ' name -> Left   (PIV space)
Private g_dictSymT       As Object      ' name -> Top
Private g_dictSymW       As Object      ' name -> Width
Private g_dictSymH       As Object      ' name -> Height

' --- Per-conversion scratch: the last leaf's bounding box (PIV space) ---
' Set by every ConvertXxxToSymbol() just before it returns, read back by
' ConvertLeaf() so it can register the box without re-parsing the JSON.
Private g_dblLastL       As Double
Private g_dblLastT       As Double
Private g_dblLastW       As Double
Private g_dblLastH       As Double

' --- Name the current ConvertXxxToSymbol() should bake into its JSON.
'     Set by ConvertLeaf()/EmitGroup() before dispatch. ---
Private g_strCurName     As String

' --- Tracking buffers (written to sheets in batch at end of run) ---
Private g_arrTreeRows()  As Variant     ' 2D buffer for TreeView sheet
Private g_lngTreeIdx     As Long
Private g_arrMapRows()   As Variant     ' 2D buffer for Mapping sheet
Private g_lngMapIdx      As Long
Private g_arrErrRows()   As Variant     ' 2D buffer for Errors sheet
Private g_lngErrIdx      As Long

' --- Aggregate counters for Summary sheet ---
Private g_lngStatNodes        As Long
Private g_lngStatContainers   As Long
Private g_lngStatLeaves       As Long
Private g_lngStatMigrated     As Long
Private g_lngStatUnsupported  As Long
Private g_lngStatSkipped      As Long
Private g_lngStatErrors       As Long

' --- Canvas dimensions (DCS pixels, set by CalculateScaleRatio) ---
Private g_dblCanvasW          As Double
Private g_dblCanvasH          As Double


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
Private Sub ResetCounters()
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
Private Function BuildResultMessage() As String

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


' ============================================================================
'  SECTION 4 -- FILE I/O
' ============================================================================

' ---------------------------------------------------------------
'  PromptForHtmFile : show file-open dialog filtered to *.htm
' ---------------------------------------------------------------
Private Function PromptForHtmFile() As String
    Dim varRet As Variant
    varRet = Application.GetOpenFilename( _
        FileFilter:="HTM files (*.htm), *.htm", _
        Title:="Select Honeywell DCS HTM screen file")
    If VarType(varRet) = vbBoolean Then
        PromptForHtmFile = ""
    Else
        PromptForHtmFile = CStr(varRet)
    End If
End Function


' ---------------------------------------------------------------
'  ReadHtmFile : read file as CP1250 (DCS Slovak locale).
' ---------------------------------------------------------------
Private Function ReadHtmFile(ByVal strPath As String) As String

    Dim objStream As Object
    Dim objFso    As Object
    Dim objTs     As Object
    Dim strRet    As String

    On Error GoTo TryFso

    Set objStream = CreateObject("ADODB.Stream")
    objStream.Type = 2
    objStream.Charset = "Windows-1250"
    objStream.Open
    objStream.LoadFromFile strPath
    strRet = objStream.ReadText
    objStream.Close
    Set objStream = Nothing

    ReadHtmFile = strRet
    Exit Function

TryFso:
    On Error GoTo Fail
    Set objFso = CreateObject("Scripting.FileSystemObject")
    Set objTs = objFso.OpenTextFile(strPath, 1, False)
    strRet = objTs.ReadAll
    objTs.Close
    ReadHtmFile = strRet
    Exit Function

Fail:
    ReadHtmFile = ""
End Function


' ---------------------------------------------------------------
'  WritePdixFile : assemble JSON and write as UTF-8 (no BOM).
'  Uses g_strPdixPath that was computed by InitScreen().
' ---------------------------------------------------------------
Private Sub WritePdixFile(ByVal dictBgData As Object)

    Dim objFso       As Object
    Dim strBaseName  As String
    Dim strContent   As String

    Set objFso = CreateObject("Scripting.FileSystemObject")
    strBaseName = objFso.GetBaseName(g_strSourceHtm)

    strContent = BuildPdix(dictBgData, strBaseName)

    WriteUtf8 g_strPdixPath, strContent
End Sub


' ---------------------------------------------------------------
'  WriteUtf8 : ADODB.Stream write, UTF-8 without BOM.
' ---------------------------------------------------------------
Private Sub WriteUtf8(ByVal strPath As String, ByVal strContent As String)

    Dim objText As Object
    Dim objBin  As Object

    Set objText = CreateObject("ADODB.Stream")
    objText.Type = 2
    objText.Charset = "UTF-8"
    objText.Open
    objText.WriteText strContent

    objText.Position = 0
    objText.Type = 1
    objText.Position = 3        ' skip UTF-8 BOM

    Set objBin = CreateObject("ADODB.Stream")
    objBin.Type = 1
    objBin.Open
    objText.CopyTo objBin
    objText.Close

    objBin.SaveToFile strPath, 2
    objBin.Close

    Set objText = Nothing
    Set objBin = Nothing
End Sub


' ============================================================================
'  SECTION 5 -- DOM PARSING
' ============================================================================

' ---------------------------------------------------------------
'  PreParseBehaviors : extract id -> type from raw HTML before
'                      MSHTML strips the BEHAVIOR token.
' ---------------------------------------------------------------
Private Function PreParseBehaviors(ByVal strHtml As String) As Object

    Dim dictRes   As Object
    Dim lngPos    As Long
    Dim lngIdSt   As Long
    Dim lngBehSt  As Long
    Dim lngEndDiv As Long
    Dim strId     As String
    Dim strChunk  As String
    Dim strType   As String

    Set dictRes = CreateObject("Scripting.Dictionary")
    dictRes.CompareMode = 1                ' TextCompare

    lngPos = 1
    Do
        lngPos = InStr(lngPos, strHtml, "<DIV", vbTextCompare)
        If lngPos = 0 Then Exit Do

        lngEndDiv = InStr(lngPos, strHtml, ">")
        If lngEndDiv = 0 Then Exit Do

        strChunk = Mid(strHtml, lngPos, lngEndDiv - lngPos + 1)

        lngIdSt = InStr(1, strChunk, "id=", vbTextCompare)
        If lngIdSt > 0 Then
            strId = ExtractAttrValue(strChunk, lngIdSt + 3)
        Else
            strId = ""
        End If

        lngBehSt = InStr(1, strChunk, "BEHAVIOR:", vbTextCompare)
        If lngBehSt > 0 And strId <> "" Then
            strType = ExtractBehaviorType(strChunk, lngBehSt)
            If strType <> "" Then
                If Not dictRes.Exists(LCase(strId)) Then
                    dictRes.Add LCase(strId), strType
                End If
            End If
        End If

        lngPos = lngEndDiv + 1
    Loop

    Set PreParseBehaviors = dictRes
End Function


Private Function ExtractAttrValue(ByVal strChunk As String, _
                                   ByVal lngStart As Long) As String

    Dim lngLen As Long, lngI As Long
    Dim strCh  As String, strQ As String, strVal As String

    lngLen = Len(strChunk)
    If lngStart > lngLen Then Exit Function

    strCh = Mid(strChunk, lngStart, 1)
    If strCh = """" Or strCh = "'" Then
        strQ = strCh
        lngI = lngStart + 1
        Do While lngI <= lngLen
            strCh = Mid(strChunk, lngI, 1)
            If strCh = strQ Then Exit Do
            strVal = strVal & strCh
            lngI = lngI + 1
        Loop
    Else
        lngI = lngStart
        Do While lngI <= lngLen
            strCh = Mid(strChunk, lngI, 1)
            If strCh = " " Or strCh = ">" Or strCh = vbTab Then Exit Do
            strVal = strVal & strCh
            lngI = lngI + 1
        Loop
    End If

    ExtractAttrValue = strVal
End Function


Private Function ExtractBehaviorType(ByVal strChunk As String, _
                                      ByVal lngBehStart As Long) As String

    Dim lngHash1 As Long, lngHash2 As Long, lngClose As Long

    lngHash1 = InStr(lngBehStart, strChunk, "#")
    If lngHash1 = 0 Then Exit Function
    lngHash2 = InStr(lngHash1 + 1, strChunk, "#")
    If lngHash2 = 0 Then Exit Function
    lngClose = InStr(lngHash2 + 1, strChunk, ")")
    If lngClose = 0 Then Exit Function

    ExtractBehaviorType = LCase(Trim(Mid(strChunk, lngHash2 + 1, _
                                          lngClose - lngHash2 - 1)))
End Function


Private Function LoadHtmlDom(ByVal strHtml As String) As Object

    Dim objDoc As Object

    On Error GoTo Fail

    Set objDoc = CreateObject("htmlfile")
    objDoc.designMode = "On"
    objDoc.write strHtml
    objDoc.Close
    objDoc.designMode = "Off"

    Set LoadHtmlDom = objDoc
    Exit Function

Fail:
    Set LoadHtmlDom = Nothing
End Function


Private Function ParseScreenDom(ByVal objDoc As Object) As Object

    Dim dictRes  As Object
    Dim objBg    As Object
    Dim strStyle As String
    Dim dblW     As Double, dblH As Double
    Dim strBg    As String

    Set dictRes = CreateObject("Scripting.Dictionary")
    dictRes.CompareMode = 1

    Set objBg = objDoc.getElementById("Background")
    If objBg Is Nothing Then Set objBg = objDoc.getElementById("Page")

    If Not objBg Is Nothing Then
        strStyle = "" & objBg.getAttribute("style")
        dblW = ParseStylePx(strStyle, "width")
        dblH = ParseStylePx(strStyle, "height")
        strBg = ParseStyleColor(strStyle, "background-color")
    End If

    If dblW <= 0 Then dblW = PIV_MAX_WIDTH
    If dblH <= 0 Then dblH = PIV_MAX_HEIGHT
    If strBg = "" Then strBg = DEFAULT_BG_COLOR

    dictRes("width") = dblW
    dictRes("height") = dblH
    dictRes("background-color") = strBg

    Set ParseScreenDom = dictRes
End Function


Private Sub CalculateScaleRatio(ByVal dictBg As Object)

    Dim dblW As Double, dblH As Double
    Dim dblRW As Double, dblRH As Double

    dblW = CDbl(dictBg("width"))
    dblH = CDbl(dictBg("height"))

    If dblW <= 0 Or dblH <= 0 Then
        g_dblScaleRatio = 1#
        g_dblCanvasW = PIV_MAX_WIDTH
        g_dblCanvasH = PIV_MAX_HEIGHT
        Exit Sub
    End If

    g_dblCanvasW = dblW
    g_dblCanvasH = dblH

    dblRW = PIV_MAX_WIDTH / dblW
    dblRH = PIV_MAX_HEIGHT / dblH

    If dblRW < dblRH Then
        g_dblScaleRatio = dblRW
    Else
        g_dblScaleRatio = dblRH
    End If
End Sub


' ============================================================================
'  SECTION 6 -- RECURSIVE TRAVERSAL
' ============================================================================

Private Sub TraverseFromPage(ByVal objDoc As Object)

    Dim objPage  As Object
    Dim objDivs  As Object
    Dim dictRoot As Object
    Dim colDummy As Collection

    Set objPage = objDoc.getElementById("Page")
    If objPage Is Nothing Then Set objPage = objDoc.body
    If objPage Is Nothing Then Exit Sub

    Set objDivs = objDoc.getElementsByTagName("DIV")
    g_lngTotalDivs = objDivs.Length

    Set dictRoot = NewPropDict()
    dictRoot("abs_width") = g_dblCanvasW
    dictRoot("abs_height") = g_dblCanvasH

    ' The page root has no rotation, so the returned collection of top-level
    ' symbol names is simply discarded -- every symbol is already registered.
    Set colDummy = TraverseNode(objPage, dictRoot, 0)
End Sub


' ---------------------------------------------------------------
'  TraverseNode : recursive heart of the converter (V6).
'
'  Returns a Collection of the PDIX symbol *names* produced by this
'  node and its whole subtree.  This is what makes "draw only leaves"
'  and "rotation via groups" work together (legacy read_html logic):
'
'    - LEAF (0 DIV children) -> ConvertLeaf draws one symbol; the
'      collection holds that single name.
'    - CONTAINER -> recurse into DIV children, gathering every leaf
'      name from the subtree.  Containers never draw themselves.
'
'  Rotation (group-and-rotate, ported from legacy):
'    - Children are always traversed with rotation reset to 0 so they
'      are emitted at base orientation.
'    - If THIS node carries a nonzero rotation and produced >= 1
'      symbols, those symbols are wrapped in a PDIX "group" symbol and
'      the group is rotated.  The group name replaces the children in
'      what we hand back to our own parent.
'    - A single rotated leaf is rotated in place (no group needed),
'      mirroring legacy's colGroup.Count = 1 branch.
' ---------------------------------------------------------------
Private Function TraverseNode(ByVal objNode As Object, _
                              ByVal dictParent As Object, _
                              ByVal lngDepth As Long) As Collection

    Dim dictMerged   As Object
    Dim dictChildIn  As Object
    Dim objChildren  As Object
    Dim lngChildCnt  As Long
    Dim objChild     As Object
    Dim lngI         As Long
    Dim strRole      As String
    Dim strTagName   As String
    Dim dblRot       As Double
    Dim strLeafName  As String
    Dim colNames     As Collection
    Dim colSub       As Collection
    Dim varNm        As Variant
    Dim strGroupName As String

    Set colNames = New Collection
    If objNode Is Nothing Then
        Set TraverseNode = colNames
        Exit Function
    End If

    g_lngStatNodes = g_lngStatNodes + 1

    ' --- 1. Build merged property dict (own + inherited) ---
    Set dictMerged = MergeProperties(objNode, dictParent)

    ' --- 2. Tag name + this node's own rotation ---
    On Error Resume Next
    strTagName = "" & objNode.tagName
    On Error GoTo 0
    dblRot = NormalizeRotation(SafeDbl(dictMerged("rotation")))

    ' --- 3. Count DIV children directly under this node ---
    Set objChildren = objNode.Children
    lngChildCnt = CountDivChildren(objChildren)

    ' --- 4. Determine role ---
    If lngChildCnt = 0 Then
        strRole = "LEAF"
        g_lngStatLeaves = g_lngStatLeaves + 1
    Else
        strRole = "CONTAINER"
        g_lngStatContainers = g_lngStatContainers + 1
    End If

    ' --- 5. Log to TreeView buffer (ALL nodes, leaf or container) ---
    LogTreeNode dictMerged, strTagName, lngDepth, strRole

    ' --- 6. Leaf vs container action ---
    If lngChildCnt = 0 Then
        ' A leaf carries its own rotation directly (legacy: 1-symbol branch).
        strLeafName = ConvertLeaf(objNode, dictMerged, strTagName, lngDepth, dblRot)
        If strLeafName <> "" Then colNames.Add strLeafName
    Else
        LogMapping dictMerged, strTagName, "CONTAINER", _
                   STATUS_CONTAINER, "", "passes properties to children"

        ' Children inherit everything EXCEPT rotation: a rotated container
        ' rotates its assembled group, so descendants stay at base angle.
        Set dictChildIn = CloneDict(dictMerged)
        dictChildIn("rotation") = 0#

        For lngI = 0 To objChildren.Length - 1
            Set objChild = objChildren(lngI)
            If TagIsDiv(objChild) Then
                Set colSub = TraverseNode(objChild, dictChildIn, lngDepth + 1)
                For Each varNm In colSub
                    colNames.Add varNm
                Next varNm
            End If
        Next lngI

        ' Group-and-rotate: if this container is rotated, wrap the subtree.
        If dblRot <> 0 And colNames.Count >= 1 Then
            strGroupName = EmitGroup(colNames, dblRot, dictMerged, strTagName)
            If strGroupName <> "" Then
                Set colNames = New Collection
                colNames.Add strGroupName
            End If
        End If
    End If

    ' --- 7. Cooperative yield to Excel UI ---
    g_lngProcessed = g_lngProcessed + 1
    If (g_lngProcessed Mod DOEVENTS_EVERY) = 0 Then
        Application.StatusBar = "Traversing... " & _
            g_lngProcessed & " / " & g_lngTotalDivs
        DoEvents
    End If

    Set TraverseNode = colNames
End Function


' ---------------------------------------------------------------
'  NewPropDict : empty property dictionary with sentinel values.
' ---------------------------------------------------------------
Private Function NewPropDict() As Object

    Dim dict As Object

    Set dict = CreateObject("Scripting.Dictionary")
    dict.CompareMode = 1

    dict("id") = ""
    dict("type") = TYPE_UNKNOWN
    dict("left") = 0#
    dict("top") = 0#
    dict("width") = 0#
    dict("height") = 0#
    dict("rotation") = 0#
    dict("linecolor") = ""
    dict("linewidth") = 1#
    dict("fillcolor") = ""
    dict("points") = ""
    dict("startarrow") = 0
    dict("endarrow") = 0
    dict("text") = ""
    dict("dcs_tag") = ""
    dict("offset_left") = 0#
    dict("offset_top") = 0#
    dict("unit_left") = "px"
    dict("unit_top") = "px"
    dict("unit_width") = "px"
    dict("unit_height") = "px"
    dict("abs_left") = 0#
    dict("abs_top") = 0#
    dict("abs_width") = 0#
    dict("abs_height") = 0#
    dict("pointtypes") = ""
    dict("fontsize") = 0#
    dict("fontcolor") = ""

    Set NewPropDict = dict
End Function


' ---------------------------------------------------------------
'  MergeProperties : copy parent dict, overlay own values; offsets
'                    and rotation accumulate.
' ---------------------------------------------------------------
Private Function MergeProperties(ByVal objNode As Object, _
                                  ByVal dictParent As Object) As Object

    Dim dictRes As Object, dictOwn As Object
    Dim varKey  As Variant

    Dim dblParentAbsL As Double, dblParentAbsT As Double
    Dim dblParentAbsW As Double, dblParentAbsH As Double
    Dim dblOwnLeft As Double, dblOwnTop As Double
    Dim dblOwnW As Double, dblOwnH As Double

    Set dictRes = NewPropDict()
    For Each varKey In dictParent.Keys
        dictRes(varKey) = dictParent(varKey)
    Next varKey

    Set dictOwn = ReadOwnProperties(objNode)

    ' --- Resolve absolute DCS pixel coordinates (% resolved against parent size) ---
    dblParentAbsL = SafeDbl(dictRes("abs_left"))
    dblParentAbsT = SafeDbl(dictRes("abs_top"))
    dblParentAbsW = SafeDbl(dictRes("abs_width"))
    dblParentAbsH = SafeDbl(dictRes("abs_height"))

    If SafeStr(dictOwn("unit_left")) = "%" Then
        dblOwnLeft = SafeDbl(dictOwn("left")) / 100# * dblParentAbsW
    Else
        dblOwnLeft = SafeDbl(dictOwn("left"))
    End If
    If SafeStr(dictOwn("unit_top")) = "%" Then
        dblOwnTop = SafeDbl(dictOwn("top")) / 100# * dblParentAbsH
    Else
        dblOwnTop = SafeDbl(dictOwn("top"))
    End If
    If SafeStr(dictOwn("unit_width")) = "%" Then
        dblOwnW = SafeDbl(dictOwn("width")) / 100# * dblParentAbsW
    Else
        dblOwnW = SafeDbl(dictOwn("width"))
    End If
    If SafeStr(dictOwn("unit_height")) = "%" Then
        dblOwnH = SafeDbl(dictOwn("height")) / 100# * dblParentAbsH
    Else
        dblOwnH = SafeDbl(dictOwn("height"))
    End If

    dictRes("abs_left") = dblParentAbsL + dblOwnLeft
    dictRes("abs_top") = dblParentAbsT + dblOwnTop
    dictRes("abs_width") = dblOwnW
    dictRes("abs_height") = dblOwnH

    ' --- Rotation does NOT inherit: each node owns its rotation, which is
    '     applied to its own group/leaf.  TraverseNode already zeroes the
    '     rotation it passes down to children (group-and-rotate model). ---
    dictRes("rotation") = SafeDbl(dictOwn("rotation"))

    ' --- offset_left/top still accumulate (lines read them directly) ---
    dictRes("offset_left") = SafeDbl(dictRes("offset_left")) + SafeDbl(dictOwn("left"))
    dictRes("offset_top") = SafeDbl(dictRes("offset_top")) + SafeDbl(dictOwn("top"))

    OverrideIfPresent dictRes, dictOwn, "id"
    OverrideIfPresent dictRes, dictOwn, "type"
    OverrideIfPresent dictRes, dictOwn, "left"
    OverrideIfPresent dictRes, dictOwn, "top"
    OverrideIfPresent dictRes, dictOwn, "width"
    OverrideIfPresent dictRes, dictOwn, "height"
    OverrideIfPresent dictRes, dictOwn, "linecolor"
    OverrideIfPresent dictRes, dictOwn, "linewidth"
    OverrideIfPresent dictRes, dictOwn, "fillcolor"
    OverrideIfPresent dictRes, dictOwn, "points"
    OverrideIfPresent dictRes, dictOwn, "startarrow"
    OverrideIfPresent dictRes, dictOwn, "endarrow"
    OverrideIfPresent dictRes, dictOwn, "text"
    OverrideIfPresent dictRes, dictOwn, "dcs_tag"
    OverrideIfPresent dictRes, dictOwn, "pointtypes"
    OverrideIfPresent dictRes, dictOwn, "fontsize"
    OverrideIfPresent dictRes, dictOwn, "fontcolor"

    Set MergeProperties = dictRes
End Function


Private Sub OverrideIfPresent(ByVal dictDst As Object, _
                               ByVal dictSrc As Object, _
                               ByVal strKey As String)

    Dim varVal As Variant

    If Not dictSrc.Exists(strKey) Then Exit Sub
    varVal = dictSrc(strKey)

    Select Case VarType(varVal)
        Case vbString
            If CStr(varVal) <> "" Then dictDst(strKey) = varVal
        Case vbDouble, vbSingle, vbInteger, vbLong
            If CDbl(varVal) <> 0 Then dictDst(strKey) = varVal
        Case Else
            dictDst(strKey) = varVal
    End Select
End Sub


Private Function ReadOwnProperties(ByVal objNode As Object) As Object

    Dim dict     As Object
    Dim strId    As String, strStyle As String
    Dim strHdx   As String, strType  As String
    Dim strClass As String
    Dim strUL    As String, strUT As String, strUW As String, strUH As String

    Set dict = NewPropDict()

    On Error Resume Next
    strId = "" & objNode.getAttribute("id")
    strStyle = "" & objNode.getAttribute("style")
    strHdx = "" & objNode.getAttribute("hdxproperties")
    strClass = "" & objNode.className
    If strClass = "" Then strClass = "" & objNode.getAttribute("class")
    On Error GoTo 0

    dict("id") = strId
    strType = DetectElementType(strId, strHdx, strStyle, strClass)
    dict("type") = strType

    dict("left") = ParseStylePxUnit(strStyle, "left", strUL)
    dict("unit_left") = strUL
    dict("top") = ParseStylePxUnit(strStyle, "top", strUT)
    dict("unit_top") = strUT
    dict("width") = ParseStylePxUnit(strStyle, "width", strUW)
    dict("unit_width") = strUW
    dict("height") = ParseStylePxUnit(strStyle, "height", strUH)
    dict("unit_height") = strUH

    dict("rotation") = ParseHdxNum(strHdx, "rotation")

    dict("linecolor") = ParseHdxStr(strHdx, "linecolor")
    dict("linewidth") = ParseHdxNum(strHdx, "linewidth")
    If dict("linewidth") = 0 Then dict("linewidth") = 1
    dict("fillcolor") = ParseHdxStr(strHdx, "fillcolor")

    dict("points") = ParseHdxStr(strHdx, "points")
    dict("startarrow") = ParseHdxNum(strHdx, "startarrow")
    dict("endarrow") = ParseHdxNum(strHdx, "endarrow")
    dict("pointtypes") = ParseHdxStr(strHdx, "pointtypes")

    ' --- Font size from CSS (pt as-is, px * 0.75; legacy convention) ---
    dict("fontsize") = ParseStyleFontSize(strStyle)

    ' --- Text glyph colour from CSS "color" (statictext Fill).
    '     Boundary-safe: avoids matching inside "background-color". ---
    dict("fontcolor") = ParseStyleColorBoundary(strStyle, "color")

    On Error Resume Next
    dict("text") = "" & objNode.innerText
    On Error GoTo 0

    dict("dcs_tag") = ParseHdxTag(strHdx)

    Set ReadOwnProperties = dict
End Function


Private Function DetectElementType(ByVal strId As String, _
                                    ByVal strHdx As String, _
                                    ByVal strStyle As String, _
                                    ByVal strClass As String) As String

    Dim strRet As String, strLid As String

    ' Stage 0: HSC "shape" library reference (id.sha valve bodies, GSH nav
    ' icons, page/ack push-buttons) -- detected by CSS class, not the
    ' BEHAVIOR token.  shapelink's BEHAVIOR carries an extra leading
    ' "url(#HSCShapeLinkBehavior)" token ahead of the usual
    ' "url(#HDXVectorFactory#<type>)" one, which throws off the generic
    ' 2-hash walk in ExtractBehaviorType (it would extract the garbage
    ' "hdxvectorfactory#shapelink" instead of a clean type).  Composite
    ' shapes (the vast majority) already convert fine via ordinary DIV
    ' recursion since containers never dispatch on their own "type"; this
    ' only changes the outcome for shapes that reach ConvertLeaf as a bare
    ' leaf (no decomposable DOM children -- e.g. a naked INPUT pushbutton).
    If Left(LCase(Trim(strClass)), 9) = "hsc.shape" Then
        DetectElementType = TYPE_SHAPE
        Exit Function
    End If

    ' Stage 1: PreParse dict
    If Not g_dictBehaviors Is Nothing Then
        If g_dictBehaviors.Exists(LCase(strId)) Then
            DetectElementType = g_dictBehaviors(LCase(strId))
            Exit Function
        End If
    End If

    ' Stage 2: inline BEHAVIOR (rarely survives MSHTML)
    strRet = ExtractBehaviorTypeAnywhere(strStyle)
    If strRet <> "" Then DetectElementType = strRet: Exit Function

    ' Stage 3: id prefix heuristic
    strLid = LCase(strId)
    If LCase(Left(strLid, 8)) = "polyline" Then DetectElementType = TYPE_POLYLINE: Exit Function
    If Left(strLid, 4) = "line" Then DetectElementType = TYPE_LINE: Exit Function
    If Left(strLid, 4) = "rect" Then DetectElementType = TYPE_RECT: Exit Function
    If Left(strLid, 4) = "oval" Then DetectElementType = TYPE_OVAL: Exit Function
    If Left(strLid, 4) = "text" Then DetectElementType = TYPE_TEXT: Exit Function
    If Left(strLid, 5) = "value" Then DetectElementType = TYPE_VALUE: Exit Function

    ' Stage 4: point-token count fallback
    Dim strPts As String, arrPts() As String
    strPts = ParseHdxStr(strHdx, "points")
    If strPts <> "" Then
        arrPts = Split(strPts, " ")
        If UBound(arrPts) - LBound(arrPts) + 1 = 4 Then
            DetectElementType = TYPE_LINE: Exit Function
        ElseIf UBound(arrPts) - LBound(arrPts) + 1 >= 6 Then
            DetectElementType = TYPE_POLYLINE: Exit Function
        End If
    End If

    DetectElementType = TYPE_UNKNOWN
End Function


Private Function ExtractBehaviorTypeAnywhere(ByVal strInput As String) As String
    Dim lngB As Long
    lngB = InStr(1, strInput, "BEHAVIOR:", vbTextCompare)
    If lngB = 0 Then Exit Function
    ExtractBehaviorTypeAnywhere = ExtractBehaviorType(strInput, lngB)
End Function


Private Function TagIsDiv(ByVal objNode As Object) As Boolean
    On Error Resume Next
    TagIsDiv = (UCase(objNode.tagName) = "DIV")
End Function


Private Function CountDivChildren(ByVal objChildren As Object) As Long
    Dim lngI As Long, lngCnt As Long
    On Error Resume Next
    For lngI = 0 To objChildren.Length - 1
        If TagIsDiv(objChildren(lngI)) Then lngCnt = lngCnt + 1
    Next lngI
    CountDivChildren = lngCnt
End Function


' ============================================================================
'  SECTION 7 -- LEAF CONVERSION (with mapping logging)
' ============================================================================

' ---------------------------------------------------------------
'  ConvertLeaf : dispatch on type, register the symbol + its bounding
'  box, log to Mapping, and RETURN the symbol's name (or "").
'  dblRot is the leaf's own PDIX rotation (already normalized).
' ---------------------------------------------------------------
Private Function ConvertLeaf(ByVal objNode As Object, _
                             ByVal dictMerged As Object, _
                             ByVal strTagName As String, _
                             ByVal lngDepth As Long, _
                             ByVal dblRot As Double) As String

    Dim strType    As String
    Dim strJson    As String
    Dim strSymName As String
    Dim strNote    As String

    On Error GoTo HandleError

    strType = LCase(SafeStr(dictMerged("type")))

    ' A single leaf carries its own rotation directly (legacy 1-symbol path).
    dictMerged("rotation") = dblRot

    ' Reserve the name up-front so the JSON bakes it in.
    strSymName = NextSymbolName()
    g_strCurName = strSymName

    Select Case strType
        Case TYPE_LINE, TYPE_POLYLINE
            strJson = ConvertLineToSymbol(dictMerged, strNote)
        Case TYPE_RECT, TYPE_ROUNDRECT
            strJson = ConvertRectToSymbol(dictMerged)
        Case TYPE_OVAL
            strJson = ConvertOvalToSymbol(dictMerged)
        Case TYPE_TEXT, TYPE_VALUE
            strJson = ConvertTextToSymbol(dictMerged)
        Case TYPE_POLYGON
            strJson = ConvertPolygonToSymbol(dictMerged)
        Case TYPE_WEDGE
            strJson = ConvertWedgeToSymbol(dictMerged)
        Case TYPE_SHAPE
            strJson = ConvertShapeToSymbol(dictMerged, strNote)
        Case Else
            ' --- UNSUPPORTED: type not recognized or not handled ---
            g_lngStatUnsupported = g_lngStatUnsupported + 1
            LogMapping dictMerged, strTagName, "LEAF", STATUS_UNSUPPORTED, _
                       "", "type='" & SafeStr(dictMerged("type")) & "' not handled"
            Exit Function
    End Select

    If strJson = "" Then
        ' --- SKIPPED: type was supported but conversion produced nothing
        '     (e.g. invalid points, zero size) ---
        g_lngStatSkipped = g_lngStatSkipped + 1
        If strNote = "" Then strNote = "conversion returned empty"
        LogMapping dictMerged, strTagName, "LEAF", STATUS_SKIPPED, _
                   "", strNote
        Exit Function
    End If

    ' --- MIGRATED: store JSON + register bounding box under the name ---
    EnsureSymCapacity
    g_arrSymbols(g_lngSymIdx) = strJson
    g_lngSymIdx = g_lngSymIdx + 1
    RegisterSymbol strSymName, g_dblLastL, g_dblLastT, g_dblLastW, g_dblLastH

    g_lngStatMigrated = g_lngStatMigrated + 1
    LogMapping dictMerged, strTagName, "LEAF", STATUS_MIGRATED, _
               strSymName, strNote
    ConvertLeaf = strSymName
    Exit Function

HandleError:
    g_lngStatErrors = g_lngStatErrors + 1
    LogMapping dictMerged, strTagName, "LEAF", STATUS_ERROR, _
               "", "Err " & Err.Number & ": " & Err.Description
    Err.Clear
End Function


Private Sub EnsureSymCapacity()
    If g_lngSymIdx >= UBound(g_arrSymbols) - 1 Then
        ReDim Preserve g_arrSymbols(UBound(g_arrSymbols) * 2 + 1)
    End If
End Sub


' ---------------------------------------------------------------
'  NextSymbolName : hand out the next unique "SymbolN" name.
'  Symbol0 is reserved for the background, so the first leaf is
'  Symbol1 (g_lngNameCtr starts at 0 and is pre-incremented).
' ---------------------------------------------------------------
Private Function NextSymbolName() As String
    g_lngNameCtr = g_lngNameCtr + 1
    NextSymbolName = "Symbol" & g_lngNameCtr
End Function


' ---------------------------------------------------------------
'  RegisterSymbol : record a symbol's PIV-space bounding box so a
'  parent group can later compute the union box of its children.
' ---------------------------------------------------------------
Private Sub RegisterSymbol(ByVal strName As String, _
                            ByVal dblL As Double, ByVal dblT As Double, _
                            ByVal dblW As Double, ByVal dblH As Double)
    g_dictSymL(strName) = dblL
    g_dictSymT(strName) = dblT
    g_dictSymW(strName) = dblW
    g_dictSymH(strName) = dblH
End Sub


' ---------------------------------------------------------------
'  CloneDict : shallow copy of a Scripting.Dictionary (TextCompare).
' ---------------------------------------------------------------
Private Function CloneDict(ByVal dictSrc As Object) As Object
    Dim dictRes As Object, varKey As Variant
    Set dictRes = CreateObject("Scripting.Dictionary")
    dictRes.CompareMode = 1
    For Each varKey In dictSrc.Keys
        dictRes(varKey) = dictSrc(varKey)
    Next varKey
    Set CloneDict = dictRes
End Function


' ---------------------------------------------------------------
'  NormalizeRotation : DCS rotation -> PDIX rotation.
'  Legacy applied compos.Rotation = 360 - rotation (ProcessBook
'  rotates counter-clockwise; PI Vision clockwise).  We reproduce
'  that mapping and clamp into [0,360).
' ---------------------------------------------------------------
Private Function NormalizeRotation(ByVal dblRaw As Double) As Double
    Dim dblR As Double
    ' DCS rotation is 0..360; a negative value (e.g. -1) is the HDX
    ' "unset" sentinel and means no rotation.
    If dblRaw < 0 Then
        NormalizeRotation = 0#
        Exit Function
    End If
    dblR = dblRaw - Int(dblRaw / 360#) * 360#   ' raw mod 360, >= 0
    If dblR = 0 Then
        NormalizeRotation = 0#
    Else
        NormalizeRotation = 360# - dblR
    End If
End Function


' ---------------------------------------------------------------
'  EmitGroup : wrap a set of already-emitted child symbol names in a
'  PDIX "group" symbol and apply rotation to it (legacy group-and-
'  rotate).  Computes the union bounding box of the children, stores
'  the group JSON, registers the group's own box, and returns its
'  name.  The group becomes the single handle its parent sees.
' ---------------------------------------------------------------
Private Function EmitGroup(ByVal colNames As Collection, _
                            ByVal dblRot As Double, _
                            ByVal dictMerged As Object, _
                            ByVal strTagName As String) As String

    Dim varNm     As Variant
    Dim strNm     As String
    Dim dblL As Double, dblT As Double, dblR As Double, dblB As Double
    Dim dblCL As Double, dblCT As Double, dblCR As Double, dblCB As Double
    Dim blnFirst  As Boolean
    Dim strChildren As String
    Dim strGrpName  As String
    Dim strJson     As String

    On Error GoTo HandleError

    If colNames Is Nothing Then Exit Function
    If colNames.Count < 1 Then Exit Function

    ' --- Union bounding box over all children (PIV space) ---
    blnFirst = True
    strChildren = ""
    For Each varNm In colNames
        strNm = CStr(varNm)
        If g_dictSymL.Exists(strNm) Then
            dblCL = SafeDbl(g_dictSymL(strNm))
            dblCT = SafeDbl(g_dictSymT(strNm))
            dblCR = dblCL + SafeDbl(g_dictSymW(strNm))
            dblCB = dblCT + SafeDbl(g_dictSymH(strNm))
            If blnFirst Then
                dblL = dblCL: dblT = dblCT: dblR = dblCR: dblB = dblCB
                blnFirst = False
            Else
                If dblCL < dblL Then dblL = dblCL
                If dblCT < dblT Then dblT = dblCT
                If dblCR > dblR Then dblR = dblCR
                If dblCB > dblB Then dblB = dblCB
            End If
        End If
        If strChildren <> "" Then strChildren = strChildren & ","
        strChildren = strChildren & """" & EscapeJson(strNm) & """"
    Next varNm

    If blnFirst Then Exit Function   ' no child had a registered box

    strGrpName = NextSymbolName()

    strJson = _
        "{""Name"":""" & strGrpName & """,""SymbolType"":""group""," & _
        """Configuration"":{" & _
        """Left"":" & FmtDbl(dblL) & _
        ",""Top"":" & FmtDbl(dblT) & _
        ",""Width"":" & FmtDbl(dblR - dblL) & _
        ",""Height"":" & FmtDbl(dblB - dblT) & _
        ",""HideThumbnail"":true" & _
        ",""Fill"":""rgba(0,0,0,0)""" & _
        ",""Rotation"":" & FmtDbl(dblRot) & _
        ",""Children"":[" & strChildren & "]}}"

    EnsureSymCapacity
    g_arrSymbols(g_lngSymIdx) = strJson
    g_lngSymIdx = g_lngSymIdx + 1
    RegisterSymbol strGrpName, dblL, dblT, dblR - dblL, dblB - dblT

    g_lngStatMigrated = g_lngStatMigrated + 1
    LogMapping dictMerged, strTagName, "GROUP", STATUS_MIGRATED, _
               strGrpName, "rotated group of " & colNames.Count & " symbol(s)"

    EmitGroup = strGrpName
    Exit Function

HandleError:
    g_lngStatErrors = g_lngStatErrors + 1
    LogMapping dictMerged, strTagName, "GROUP", STATUS_ERROR, _
               "", "Err " & Err.Number & ": " & Err.Description
    Err.Clear
End Function


' ---------------------------------------------------------------
'  ConvertLineToSymbol : line OR polyline.  strNote is set on
'  validation failures so the Mapping row gets a useful reason.
' ---------------------------------------------------------------
Private Function ConvertLineToSymbol(ByVal d As Object, _
                                      ByRef strNote As String) As String

    Dim arrTok()    As String
    Dim lngTokens   As Long, lngPts As Long
    Dim arrX()      As Double, arrY() As Double
    Dim lngI        As Long
    Dim dblBaseX    As Double, dblBaseY As Double
    Dim dblXmin As Double, dblXmax As Double
    Dim dblYmin As Double, dblYmax As Double
    Dim dblBLeft As Double, dblBTop As Double
    Dim dblBW As Double, dblBH As Double
    Dim dblSW As Double, dblMargin As Double
    Dim strPts As String, strLineCol As String
    Dim strBboxFlds As String, strArrows As String
    Dim strName As String

    strPts = SafeStr(d("points"))
    If strPts = "" Then
        strNote = "no points attribute"
        Exit Function
    End If

    arrTok = Split(Trim(strPts), " ")
    lngTokens = UBound(arrTok) - LBound(arrTok) + 1
    If lngTokens < 4 Then
        strNote = "only " & lngTokens & " tokens (need >= 4)"
        Exit Function
    End If
    If (lngTokens Mod 2) <> 0 Then
        strNote = "odd token count (" & lngTokens & ")"
        Exit Function
    End If

    lngPts = lngTokens \ 2
    ReDim arrX(lngPts - 1)
    ReDim arrY(lngPts - 1)

    dblBaseX = PIV_LEFT + (SafeDbl(d("offset_left")) + _
                            SafeDbl(d("left"))) * g_dblScaleRatio
    dblBaseY = PIV_TOP + (SafeDbl(d("offset_top")) + _
                           SafeDbl(d("top"))) * g_dblScaleRatio

    For lngI = 0 To lngPts - 1
        arrX(lngI) = dblBaseX + SafeDbl(arrTok(2 * lngI)) * g_dblScaleRatio
        arrY(lngI) = dblBaseY + SafeDbl(arrTok(2 * lngI + 1)) * g_dblScaleRatio
    Next lngI

    dblXmin = arrX(0): dblXmax = arrX(0)
    dblYmin = arrY(0): dblYmax = arrY(0)
    For lngI = 1 To lngPts - 1
        If arrX(lngI) < dblXmin Then dblXmin = arrX(lngI)
        If arrX(lngI) > dblXmax Then dblXmax = arrX(lngI)
        If arrY(lngI) < dblYmin Then dblYmin = arrY(lngI)
        If arrY(lngI) > dblYmax Then dblYmax = arrY(lngI)
    Next lngI

    dblSW = SafeDbl(d("linewidth"))
    If dblSW < 1 Then dblSW = 1
    dblMargin = LINE_PERP_BASE + (dblSW - 1) * LINE_PERP_INC

    dblBLeft = dblXmin - dblMargin
    dblBTop = dblYmin - dblMargin
    dblBW = (dblXmax - dblXmin) + 2 * dblMargin
    dblBH = (dblYmax - dblYmin) + 2 * dblMargin
    If dblBW < LINE_MIN_BOX Then dblBW = LINE_MIN_BOX
    If dblBH < LINE_MIN_BOX Then dblBH = LINE_MIN_BOX

    strBboxFlds = """Left"":" & FmtDbl(dblBLeft) & _
                  ",""Top"":" & FmtDbl(dblBTop) & _
                  ",""Width"":" & FmtDbl(dblBW) & _
                  ",""Height"":" & FmtDbl(dblBH)

    strLineCol = NormalizeColorToRgba(SafeStr(d("linecolor")))
    If strLineCol = "" Then strLineCol = DEFAULT_LINE_COLOR

    strArrows = BuildArrowsJson(SafeLng(d("startarrow")), _
                                SafeLng(d("endarrow")))

    strName = g_strCurName

    ' Record bounding box (PIV space) for parent group union.
    g_dblLastL = dblBLeft: g_dblLastT = dblBTop
    g_dblLastW = dblBW:    g_dblLastH = dblBH

    If lngPts = 2 Then
        Dim dblP1X As Double, dblP1Y As Double
        Dim dblP2X As Double, dblP2Y As Double
        dblP1X = arrX(0) - dblBLeft: dblP1Y = arrY(0) - dblBTop
        dblP2X = arrX(1) - dblBLeft: dblP2Y = arrY(1) - dblBTop

        ConvertLineToSymbol = _
            "{""Name"":""" & strName & """,""SymbolType"":""line""," & _
            """Configuration"":{" & strBboxFlds & _
            ",""Stroke"":""" & strLineCol & """" & _
            ",""StrokeWidth"":" & FmtDbl(dblSW) & _
            ",""StrokeStyle"":""""" & _
            ",""Rotation"":" & FmtDbl(SafeDbl(d("rotation"))) & _
            ",""Fill"":""" & strLineCol & """" & _
            ",""Points"":[{""X"":" & FmtDbl(dblP1X) & _
            ",""Y"":" & FmtDbl(dblP1Y) & "}," & _
            "{""X"":" & FmtDbl(dblP2X) & _
            ",""Y"":" & FmtDbl(dblP2Y) & "}]" & _
            ",""Arrows"":" & strArrows & "}}"
    Else
        Dim strPtsOut As String
        strPtsOut = ""
        For lngI = 0 To lngPts - 1
            If lngI > 0 Then strPtsOut = strPtsOut & " "
            strPtsOut = strPtsOut & _
                FmtDbl(arrX(lngI) - dblBLeft) & "," & _
                FmtDbl(arrY(lngI) - dblBTop)
        Next lngI

        ConvertLineToSymbol = _
            "{""Name"":""" & strName & """,""SymbolType"":""polyline""," & _
            """Configuration"":{" & strBboxFlds & _
            ",""Fill"":""" & TRANSPARENT_FILL & """" & _
            ",""Stroke"":""" & strLineCol & """" & _
            ",""StrokeWidth"":" & FmtDbl(dblSW) & _
            ",""StrokeStyle"":""""" & _
            ",""Rotation"":" & FmtDbl(SafeDbl(d("rotation"))) & _
            ",""Points"":""" & strPtsOut & """" & _
            ",""Arrows"":" & strArrows & "}}"
    End If
End Function


Private Function ConvertRectToSymbol(ByVal d As Object) As String

    Dim dblX As Double, dblY As Double
    Dim dblW As Double, dblH As Double
    Dim dblSW As Double
    Dim strFill As String, strStr As String, strName As String

    dblX = PIV_LEFT + SafeDbl(d("abs_left")) * g_dblScaleRatio
    dblY = PIV_TOP + SafeDbl(d("abs_top")) * g_dblScaleRatio
    dblW = SafeDbl(d("abs_width")) * g_dblScaleRatio
    dblH = SafeDbl(d("abs_height")) * g_dblScaleRatio
    If dblW <= 0 Or dblH <= 0 Then Exit Function

    dblSW = SafeDbl(d("linewidth"))
    If dblSW < 1 Then dblSW = 1

    strFill = NormalizeColorToRgba(SafeStr(d("fillcolor")))
    If strFill = "" Then strFill = TRANSPARENT_FILL
    strStr = NormalizeColorToRgba(SafeStr(d("linecolor")))
    If strStr = "" Then strStr = DEFAULT_LINE_COLOR

    strName = g_strCurName

    g_dblLastL = dblX: g_dblLastT = dblY
    g_dblLastW = dblW: g_dblLastH = dblH

    ConvertRectToSymbol = _
        "{""Name"":""" & strName & """,""SymbolType"":""rectangle""," & _
        """Configuration"":{" & _
        """Left"":" & FmtDbl(dblX) & _
        ",""Top"":" & FmtDbl(dblY) & _
        ",""Width"":" & FmtDbl(dblW) & _
        ",""Height"":" & FmtDbl(dblH) & _
        ",""Fill"":""" & strFill & """" & _
        ",""Stroke"":""" & strStr & """" & _
        ",""StrokeWidth"":" & FmtDbl(dblSW) & _
        ",""StrokeStyle"":""""" & _
        ",""Rotation"":" & FmtDbl(SafeDbl(d("rotation"))) & "}}"
End Function


Private Function ConvertOvalToSymbol(ByVal d As Object) As String
    Dim strRect As String
    strRect = ConvertRectToSymbol(d)
    If strRect = "" Then Exit Function
    ConvertOvalToSymbol = Replace(strRect, """rectangle""", """ellipse""")
End Function


' ---------------------------------------------------------------
'  ConvertTextToSymbol : PDIX "statictext".  Fill = text colour,
'  Stroke = (transparent) outline, StaticText holds the label.
' ---------------------------------------------------------------
Private Function ConvertTextToSymbol(ByVal d As Object) As String

    Dim dblX As Double, dblY As Double
    Dim dblW As Double, dblH As Double
    Dim dblFont As Double
    Dim strFill As String, strStr As String
    Dim strText As String, strName As String

    dblX = PIV_LEFT + SafeDbl(d("abs_left")) * g_dblScaleRatio
    dblY = PIV_TOP + SafeDbl(d("abs_top")) * g_dblScaleRatio
    dblW = SafeDbl(d("abs_width")) * g_dblScaleRatio
    dblH = SafeDbl(d("abs_height")) * g_dblScaleRatio
    If dblW <= 0 Then dblW = 50
    If dblH <= 0 Then dblH = 16

    strText = EscapeJson(SafeStr(d("text")))
    If Trim(strText) = "" Then Exit Function   ' nothing to draw

    ' Fill carries the glyph colour (statictext renders text in Fill):
    ' prefer CSS "color", then HDX linecolor, else black.
    strFill = NormalizeColorToRgba(SafeStr(d("fontcolor")))
    If strFill = "" Then strFill = NormalizeColorToRgba(SafeStr(d("linecolor")))
    If strFill = "" Then strFill = DEFAULT_LINE_COLOR
    strStr = NormalizeColorToRgba(SafeStr(d("fillcolor")))
    If strStr = "" Then strStr = TRANSPARENT_FILL

    dblFont = SafeDbl(d("fontsize"))
    If dblFont <= 0 Then dblFont = 8

    strName = g_strCurName

    g_dblLastL = dblX: g_dblLastT = dblY
    g_dblLastW = dblW: g_dblLastH = dblH

    ConvertTextToSymbol = _
        "{""Name"":""" & strName & """,""SymbolType"":""statictext""," & _
        """Configuration"":{" & _
        """Left"":" & FmtDbl(dblX) & _
        ",""Top"":" & FmtDbl(dblY) & _
        ",""Width"":" & FmtDbl(dblW) & _
        ",""Height"":" & FmtDbl(dblH) & _
        ",""SetTextFromLink"":false" & _
        ",""StaticText"":""" & strText & """" & _
        ",""LinkURL"":""""" & _
        ",""Fill"":""" & strFill & """" & _
        ",""Stroke"":""" & strStr & """" & _
        ",""Rotation"":" & FmtDbl(SafeDbl(d("rotation"))) & _
        ",""FontSize"":" & FmtDbl(dblFont) & _
        ",""UseIntegerFontSize"":false" & _
        ",""NewTab"":null" & _
        ",""Align"":true}}"
End Function


Private Function BuildArrowsJson(ByVal lngStart As Long, _
                                  ByVal lngEnd As Long) As String

    Dim strSt As String, strEd As String

    Select Case lngStart
        Case 0:    strSt = "none"
        Case 1, 3: strSt = "open"
        Case 2:    strSt = "filled"
        Case Else: strSt = "none"
    End Select

    Select Case lngEnd
        Case 0:    strEd = "none"
        Case 1, 3: strEd = "open"
        Case 2:    strEd = "filled"
        Case Else: strEd = "none"
    End Select

    BuildArrowsJson = "{""Start"":""" & strSt & _
                      """,""End"":""" & strEd & """}"
End Function


' ---------------------------------------------------------------
'  ConvertPolygonFromPoints : shared core for polygon and wedge.
'  Points in d("points") are space-separated pairs in 0-100
'  normalized space relative to the element's own bounding box.
'  The element's absolute DCS position/size come from abs_*.
' ---------------------------------------------------------------
Private Function ConvertPolygonFromPoints(ByVal d As Object, _
                                           ByVal strSymType As String) As String

    Dim strRawPts As String
    Dim arrTok()  As String
    Dim lngTok    As Long, lngPts As Long, lngI As Long
    Dim dblAbsL   As Double, dblAbsT As Double
    Dim dblAbsW   As Double, dblAbsH As Double
    Dim arrPX()   As Double, arrPY() As Double
    Dim dblNX     As Double, dblNY As Double
    Dim dblXmin   As Double, dblXmax As Double
    Dim dblYmin   As Double, dblYmax As Double
    Dim dblBLeft  As Double, dblBTop As Double
    Dim dblBW     As Double, dblBH As Double
    Dim strPtsOut As String, strFill As String, strStr As String
    Dim dblSW     As Double
    Dim strName   As String

    strRawPts = Trim(SafeStr(d("points")))
    If strRawPts = "" Then Exit Function

    arrTok = Split(strRawPts, " ")
    lngTok = UBound(arrTok) - LBound(arrTok) + 1
    If lngTok < 6 Or (lngTok Mod 2) <> 0 Then Exit Function

    dblAbsL = SafeDbl(d("abs_left"))
    dblAbsT = SafeDbl(d("abs_top"))
    dblAbsW = SafeDbl(d("abs_width"))
    dblAbsH = SafeDbl(d("abs_height"))
    If dblAbsW <= 0 Or dblAbsH <= 0 Then Exit Function

    lngPts = lngTok \ 2
    ReDim arrPX(lngPts - 1)
    ReDim arrPY(lngPts - 1)

    For lngI = 0 To lngPts - 1
        dblNX = SafeDbl(arrTok(2 * lngI))
        dblNY = SafeDbl(arrTok(2 * lngI + 1))
        arrPX(lngI) = PIV_LEFT + (dblAbsL + dblNX / 100# * dblAbsW) * g_dblScaleRatio
        arrPY(lngI) = PIV_TOP + (dblAbsT + dblNY / 100# * dblAbsH) * g_dblScaleRatio
    Next lngI

    dblXmin = arrPX(0): dblXmax = arrPX(0)
    dblYmin = arrPY(0): dblYmax = arrPY(0)
    For lngI = 1 To lngPts - 1
        If arrPX(lngI) < dblXmin Then dblXmin = arrPX(lngI)
        If arrPX(lngI) > dblXmax Then dblXmax = arrPX(lngI)
        If arrPY(lngI) < dblYmin Then dblYmin = arrPY(lngI)
        If arrPY(lngI) > dblYmax Then dblYmax = arrPY(lngI)
    Next lngI

    dblBLeft = dblXmin
    dblBTop = dblYmin
    dblBW = dblXmax - dblXmin
    dblBH = dblYmax - dblYmin
    If dblBW < 0.5 Then dblBW = 0.5
    If dblBH < 0.5 Then dblBH = 0.5

    strPtsOut = ""
    For lngI = 0 To lngPts - 1
        If lngI > 0 Then strPtsOut = strPtsOut & " "
        strPtsOut = strPtsOut & _
            FmtDbl(arrPX(lngI) - dblBLeft) & "," & _
            FmtDbl(arrPY(lngI) - dblBTop)
    Next lngI

    dblSW = SafeDbl(d("linewidth"))
    If dblSW < 1 Then dblSW = 1

    strFill = NormalizeColorToRgba(SafeStr(d("fillcolor")))
    If strFill = "" Then strFill = NormalizeColorToRgba(DEFAULT_BG_COLOR)
    strStr = NormalizeColorToRgba(SafeStr(d("linecolor")))
    If strStr = "" Then strStr = DEFAULT_LINE_COLOR

    strName = g_strCurName

    g_dblLastL = dblBLeft: g_dblLastT = dblBTop
    g_dblLastW = dblBW:    g_dblLastH = dblBH

    ConvertPolygonFromPoints = _
        "{""Name"":""" & strName & """,""SymbolType"":""" & strSymType & """," & _
        """Configuration"":{" & _
        """Left"":" & FmtDbl(dblBLeft) & _
        ",""Top"":" & FmtDbl(dblBTop) & _
        ",""Width"":" & FmtDbl(dblBW) & _
        ",""Height"":" & FmtDbl(dblBH) & _
        ",""Fill"":""" & strFill & """" & _
        ",""Stroke"":""" & strStr & """" & _
        ",""StrokeWidth"":" & FmtDbl(dblSW) & _
        ",""StrokeStyle"":""""" & _
        ",""Rotation"":" & FmtDbl(SafeDbl(d("rotation"))) & _
        ",""Points"":""" & strPtsOut & """" & _
        ",""Arrows"":{""Type"":0,""Start"":false,""End"":false}}}"
End Function


Private Function ConvertPolygonToSymbol(ByVal d As Object) As String
    ConvertPolygonToSymbol = ConvertPolygonFromPoints(d, "polygon")
End Function


' ---------------------------------------------------------------
'  FilterWedgePoints : remove the second path segment from wedge
'  point data.  The wedge PointTypes field uses: m=move, l=line,
'  lx=close-path (no coord).  The second "m" starts a degenerate
'  out-of-bounds segment (e.g. "220 50") that must be stripped.
' ---------------------------------------------------------------
Private Function FilterWedgePoints(ByVal strPts As String, _
                                    ByVal strTypes As String) As String

    Dim arrTypes()  As String, arrPts() As String
    Dim lngI        As Long, lngMCount As Long
    Dim lngCoordIdx As Long, lngLast As Long
    Dim strT        As String, strOut As String

    strTypes = Trim(strTypes)
    strPts = Trim(strPts)
    If strTypes = "" Or strPts = "" Then
        FilterWedgePoints = strPts: Exit Function
    End If

    arrTypes = Split(strTypes, " ")
    arrPts = Split(strPts, " ")

    lngMCount = 0
    lngCoordIdx = 0

    For lngI = 0 To UBound(arrTypes)
        strT = LCase(Trim(arrTypes(lngI)))
        Select Case strT
            Case "m"
                lngMCount = lngMCount + 1
                If lngMCount = 2 Then Exit For
                lngCoordIdx = lngCoordIdx + 2
            Case "l"
                lngCoordIdx = lngCoordIdx + 2
            Case "lx"
                ' close-path, no coordinate consumed
        End Select
    Next lngI

    lngLast = lngCoordIdx - 1
    If lngLast > UBound(arrPts) Then lngLast = UBound(arrPts)

    strOut = ""
    For lngI = 0 To lngLast
        If lngI > 0 Then strOut = strOut & " "
        strOut = strOut & arrPts(lngI)
    Next lngI

    FilterWedgePoints = strOut
End Function


' ---------------------------------------------------------------
'  ConvertWedgeToSymbol : approximate wedge arc as polygon.
'  Filters out the degenerate second path segment, then delegates
'  to ConvertPolygonFromPoints.
' ---------------------------------------------------------------
Private Function ConvertWedgeToSymbol(ByVal d As Object) As String

    Dim dictCopy As Object
    Dim varKey   As Variant
    Dim strPts   As String, strTypes As String

    strPts = SafeStr(d("points"))
    strTypes = SafeStr(d("pointtypes"))
    strPts = FilterWedgePoints(strPts, strTypes)

    Set dictCopy = CreateObject("Scripting.Dictionary")
    dictCopy.CompareMode = 1
    For Each varKey In d.Keys
        dictCopy(varKey) = d(varKey)
    Next varKey
    dictCopy("points") = strPts

    ConvertWedgeToSymbol = ConvertPolygonFromPoints(dictCopy, "polygon")
End Function


' ---------------------------------------------------------------
'  ConvertShapeToSymbol : HSC "shape" library references (id.sha
'  files: valve bodies, GSH navigation icons, page/ack push-buttons)
'  that reached ConvertLeaf as a bare leaf, i.e. the shape has no
'  DOM-decomposable geometry of its own.  (Composite shapes built
'  from ordinary DIV primitives -- rect/roundrect/polygon/wedge/
'  text/line -- already convert correctly through plain recursion
'  and never reach here; only shapes whose sole child is a non-DIV
'  control, such as an <INPUT type=button>, end up as a leaf.)
'
'  The actual vector artwork lives in an external .sha shape-library
'  file that this tool does not parse (proprietary format, not
'  shipped with the HTM export), so there is no geometry to recover.
'  We emit a bounding-box "rectangle" placeholder at the shape's
'  correct position/size instead of dropping it silently -- the same
'  approximation rationale V5 already uses for roundrect and wedge --
'  and leave a Mapping-sheet note explaining the approximation.
' ---------------------------------------------------------------
Private Function ConvertShapeToSymbol(ByVal d As Object, _
                                        ByRef strNote As String) As String

    ConvertShapeToSymbol = ConvertRectToSymbol(d)
    If ConvertShapeToSymbol <> "" Then
        strNote = "shapelink placeholder: '" & SafeStr(d("id")) & _
                  "' references an external .sha shape file (not parsed); " & _
                  "emitted bounding-box rectangle in its place"
    End If
End Function


' ============================================================================
'  SECTION 8 -- PDIX ENVELOPE BUILDER
' ============================================================================

Private Function BuildPdix(ByVal dictBg As Object, _
                            ByVal strName As String) As String

    Dim dblHtmW As Double, dblHtmH As Double
    Dim dblScW As Double, dblScH As Double
    Dim strBgRgba As String
    Dim arrAll() As String
    Dim lngOut As Long, lngI As Long, lngValidCnt As Long

    dblHtmW = SafeDbl(dictBg("width"))
    dblHtmH = SafeDbl(dictBg("height"))
    dblScW = Int(dblHtmW * g_dblScaleRatio)
    dblScH = Int(dblHtmH * g_dblScaleRatio)
    strBgRgba = NormalizeColorToRgba(SafeStr(dictBg("background-color")))
    If strBgRgba = "" Then strBgRgba = NormalizeColorToRgba(DEFAULT_BG_COLOR)

    lngValidCnt = 1
    For lngI = 0 To g_lngSymIdx - 1
        If g_arrSymbols(lngI) <> "" Then lngValidCnt = lngValidCnt + 1
    Next lngI

    ReDim arrAll(lngValidCnt - 1)
    arrAll(0) = BuildBackgroundSymbol(dblScW, dblScH, strBgRgba)

    lngOut = 1
    For lngI = 0 To g_lngSymIdx - 1
        If g_arrSymbols(lngI) <> "" Then
            arrAll(lngOut) = g_arrSymbols(lngI)
            lngOut = lngOut + 1
        End If
    Next lngI

    Dim strSymJoin As String
    Dim strJson    As String
    Dim strDispName As String

    strSymJoin = Join(arrAll, ",")

    ' --- Resolve display name from Screens sheet (EN > SK > basename) ---
    strDispName = LookupScreenDescription(strName)

    ' --- Part A : header + identities + display intro ---
    strJson = "{""DatabaseID"":""""," & _
              """Identities"":[" & _
              "{""Identifier"":"""",""Name"":""PIV_PIA_Editors"",""Permission"":1}," & _
              "{""Identifier"":"""",""Name"":""World"",""Permission"":0}]," & _
              """Labels"":[]," & _
              """Display"":{" & _
              """Symbols"":[" & strSymJoin & "],"

    ' --- Part B : display metadata ---
    strJson = strJson & _
              """AttachmentIds"":[]," & _
              """RequestId"":null," & _
              """StartTime"":""*-8h""," & _
              """EndTime"":""*""," & _
              """LegacyDisplay"":null," & _
              """EventFramePath"":null," & _
              """Id"":null," & _
              """Name"":""" & EscapeJson(strDispName) & """," & _
              """Path"":null," & _
              """Owner"":""""," & _
              """ReadOnly"":false," & _
              """Revision"":0,"

    ' --- Part C : display props, then CLOSE the Display object ---
    '     Note: the root-level "Symbols":null/COG/... live OUTSIDE Display.
    '     (Earlier versions emitted them inside Display, producing a
    '     duplicate "Symbols" key that shadowed Display.Symbols.)
    strJson = strJson & _
              """DisplayProperties"":{" & _
              """BackgroundColor"":""" & strBgRgba & """," & _
              """Calculations"":[]}" & _
              "}," & _
              """Symbols"":null," & _
              """COG"":null," & _
              """StorageTypeId"":0," & _
              """ParentId"":" & PIV_PARENT_ID & "," & _
              """Attachments"":[]}"

    BuildPdix = strJson
End Function


Private Function BuildBackgroundSymbol(ByVal dblW As Double, _
                                        ByVal dblH As Double, _
                                        ByVal strBg As String) As String

    BuildBackgroundSymbol = _
        "{""Name"":""Symbol0"",""SymbolType"":""rectangle""," & _
        """Configuration"":{" & _
        """Left"":" & FmtDbl(PIV_LEFT) & _
        ",""Top"":" & FmtDbl(PIV_TOP) & _
        ",""Width"":" & FmtDbl(dblW) & _
        ",""Height"":" & FmtDbl(dblH) & _
        ",""Fill"":""" & strBg & """" & _
        ",""Stroke"":""rgba(0,0,0,1)""" & _
        ",""StrokeWidth"":1.0" & _
        ",""StrokeStyle"":""""" & _
        ",""Rotation"":0.0}}"
End Function


' ============================================================================
'  SECTION 9 -- TRACKING (TreeView, Mapping, Errors, Summary sheets)
' ============================================================================

' ---------------------------------------------------------------
'  LogTreeNode : append a row to the in-memory TreeView buffer.
'  Order MUST match the headers in modInit_V4.WriteTreeViewHeaders.
' ---------------------------------------------------------------
Private Sub LogTreeNode(ByVal dictMerged As Object, _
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
Private Sub LogMapping(ByVal dictMerged As Object, _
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
Private Sub EnsureTreeCapacity()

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
Private Sub EnsureMapCapacity()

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
Private Sub EnsureErrCapacity()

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
Private Sub FlushTreeViewSheet()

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
Private Sub FlushMappingSheet()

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
Private Sub FlushErrorsSheet()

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
Private Sub WriteSummarySheet()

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
Private Sub ApplyTreeViewFormatting()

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
Private Sub ApplyMappingFormatting(ByVal sh As Worksheet, _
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
Private Sub ColorRowByStatus(ByVal rngRow As Range, _
                              ByVal strStat As String)

    Select Case strStat
        Case STATUS_MIGRATED:    rngRow.Interior.Color = RGB(232, 248, 232)
        Case STATUS_CONTAINER:   rngRow.Interior.Color = RGB(240, 240, 248)
        Case STATUS_UNSUPPORTED: rngRow.Interior.Color = RGB(255, 245, 220)
        Case STATUS_SKIPPED:     rngRow.Interior.Color = RGB(255, 235, 200)
        Case STATUS_ERROR:       rngRow.Interior.Color = RGB(255, 220, 220)
    End Select
End Sub


' ============================================================================
'  SECTION 10 -- HELPER FUNCTIONS
' ============================================================================

' ---------------------------------------------------------------
'  FmtDbl : double -> string with PERIOD as decimal (locale fix).
' ---------------------------------------------------------------
Private Function FmtDbl(ByVal dbl As Double) As String
    FmtDbl = Replace(Format(dbl, "0.00"), ",", ".")
End Function


' ---------------------------------------------------------------
'  SafeStr / SafeDbl / SafeLng : null-safe converters.
' ---------------------------------------------------------------
Private Function SafeStr(ByVal varV As Variant) As String
    If IsNull(varV) Or IsEmpty(varV) Then
        SafeStr = ""
    Else
        SafeStr = CStr(varV)
    End If
End Function

Private Function SafeDbl(ByVal varV As Variant) As Double
    Dim strV As String
    If IsNumeric(varV) Then
        SafeDbl = CDbl(Replace(CStr(varV), ",", "."))
    Else
        strV = Replace(CStr(varV), ",", ".")
        If IsNumeric(strV) Then SafeDbl = CDbl(strV)
    End If
End Function

Private Function SafeLng(ByVal varV As Variant) As Long
    If IsNumeric(varV) Then SafeLng = CLng(varV)
End Function


' ---------------------------------------------------------------
'  ParseStylePx : pull "<prop>:<number>px" from inline style string.
' ---------------------------------------------------------------
Private Function ParseStylePx(ByVal strStyle As String, _
                               ByVal strProp As String) As Double

    Dim lngStart As Long, lngEnd As Long
    Dim strCh    As String, strVal As String

    lngStart = InStr(1, strStyle, strProp & ":", vbTextCompare)
    If lngStart = 0 Then Exit Function

    lngStart = lngStart + Len(strProp) + 1
    Do While lngStart <= Len(strStyle)
        strCh = Mid(strStyle, lngStart, 1)
        If strCh <> " " And strCh <> vbTab Then Exit Do
        lngStart = lngStart + 1
    Loop

    lngEnd = lngStart
    Do While lngEnd <= Len(strStyle)
        strCh = Mid(strStyle, lngEnd, 1)
        If (strCh >= "0" And strCh <= "9") Or _
           strCh = "." Or strCh = "-" Then
            lngEnd = lngEnd + 1
        Else
            Exit Do
        End If
    Loop

    strVal = Trim(Mid(strStyle, lngStart, lngEnd - lngStart))
    strVal = Replace(strVal, ",", ".")
    If IsNumeric(strVal) Then ParseStylePx = CDbl(strVal)
End Function


' ---------------------------------------------------------------
'  ParseStylePxUnit : like ParseStylePx but also returns the unit
'  ("px" or "%") via the strUnit out-param.
' ---------------------------------------------------------------
Private Function ParseStylePxUnit(ByVal strStyle As String, _
                                   ByVal strProp As String, _
                                   ByRef strUnit As String) As Double

    Dim lngStart As Long, lngEnd As Long
    Dim strCh    As String, strVal As String

    strUnit = "px"
    lngStart = InStr(1, strStyle, strProp & ":", vbTextCompare)
    If lngStart = 0 Then Exit Function

    lngStart = lngStart + Len(strProp) + 1
    Do While lngStart <= Len(strStyle)
        strCh = Mid(strStyle, lngStart, 1)
        If strCh <> " " And strCh <> vbTab Then Exit Do
        lngStart = lngStart + 1
    Loop

    lngEnd = lngStart
    Do While lngEnd <= Len(strStyle)
        strCh = Mid(strStyle, lngEnd, 1)
        If (strCh >= "0" And strCh <= "9") Or _
           strCh = "." Or strCh = "-" Then
            lngEnd = lngEnd + 1
        Else
            Exit Do
        End If
    Loop

    strVal = Trim(Mid(strStyle, lngStart, lngEnd - lngStart))
    strVal = Replace(strVal, ",", ".")
    If Not IsNumeric(strVal) Then Exit Function

    If lngEnd <= Len(strStyle) Then
        If Mid(strStyle, lngEnd, 1) = "%" Then strUnit = "%"
    End If

    ParseStylePxUnit = CDbl(strVal)
End Function


Private Function ParseStyleColor(ByVal strStyle As String, _
                                  ByVal strProp As String) As String

    Dim lngS As Long, lngE As Long, strV As String

    lngS = InStr(1, strStyle, strProp & ":", vbTextCompare)
    If lngS = 0 Then Exit Function

    lngS = lngS + Len(strProp) + 1
    lngE = InStr(lngS, strStyle, ";")
    If lngE = 0 Then lngE = Len(strStyle) + 1

    strV = Trim(Mid(strStyle, lngS, lngE - lngS))
    ParseStyleColor = strV
End Function


' ---------------------------------------------------------------
'  ParseStyleColorBoundary : like ParseStyleColor but only matches
'  the property at a token boundary (start of string, or after ";"
'  or whitespace), so reading "color" does NOT match inside
'  "background-color".  Returns "" if not found.
' ---------------------------------------------------------------
Private Function ParseStyleColorBoundary(ByVal strStyle As String, _
                                          ByVal strProp As String) As String

    Dim strSearch As String, lngPos As Long, lngS As Long, lngE As Long
    Dim strBefore As String, strV As String

    strSearch = strProp & ":"
    lngPos = 1
    Do
        lngPos = InStr(lngPos, strStyle, strSearch, vbTextCompare)
        If lngPos = 0 Then Exit Function

        ' Check the character before the match is a boundary.
        If lngPos = 1 Then
            strBefore = ";"
        Else
            strBefore = Mid(strStyle, lngPos - 1, 1)
        End If

        If strBefore = ";" Or strBefore = " " Or strBefore = vbTab Then
            lngS = lngPos + Len(strSearch)
            lngE = InStr(lngS, strStyle, ";")
            If lngE = 0 Then lngE = Len(strStyle) + 1
            strV = Trim(Mid(strStyle, lngS, lngE - lngS))
            If LCase(strV) <> "something" And LCase(strV) <> "inherit" Then
                ParseStyleColorBoundary = strV
            End If
            Exit Function
        End If

        lngPos = lngPos + Len(strSearch)
    Loop
End Function


' ---------------------------------------------------------------
'  ParseStyleFontSize : read CSS "font-size".  pt used as-is; px is
'  scaled by 0.75 (legacy convention).  Returns 0 if absent.
' ---------------------------------------------------------------
Private Function ParseStyleFontSize(ByVal strStyle As String) As Double

    Dim strRaw As String, dblVal As Double

    strRaw = ParseStyleColorBoundary(strStyle, "font-size")
    If strRaw = "" Then Exit Function

    strRaw = LCase(Trim(strRaw))
    If Right(strRaw, 2) = "pt" Then
        dblVal = SafeDbl(Left(strRaw, Len(strRaw) - 2))
    ElseIf Right(strRaw, 2) = "px" Then
        dblVal = SafeDbl(Left(strRaw, Len(strRaw) - 2)) * 0.75
    Else
        dblVal = SafeDbl(strRaw)
    End If

    ParseStyleFontSize = dblVal
End Function


Private Function ParseHdxStr(ByVal strHdx As String, _
                              ByVal strName As String) As String

    Dim lngS As Long, lngE As Long
    If strHdx = "" Then Exit Function

    lngS = InStr(1, strHdx, strName & ":", vbTextCompare)
    If lngS = 0 Then Exit Function

    lngS = lngS + Len(strName) + 1
    lngE = InStr(lngS, strHdx, ";")
    If lngE = 0 Then lngE = Len(strHdx) + 1

    ParseHdxStr = Trim(Mid(strHdx, lngS, lngE - lngS))
End Function


Private Function ParseHdxNum(ByVal strHdx As String, _
                              ByVal strName As String) As Double
    Dim strRaw As String
    strRaw = Replace(ParseHdxStr(strHdx, strName), ",", ".")
    If IsNumeric(strRaw) Then ParseHdxNum = CDbl(strRaw)
End Function


Private Function ParseHdxTag(ByVal strHdx As String) As String

    Dim strTag As String, strPar As String

    strTag = ParseHdxStr(strHdx, "PointName")
    If strTag = "" Then strTag = ParseHdxStr(strHdx, "PV")
    If strTag = "" Then strTag = ParseHdxStr(strHdx, "OP")

    strPar = ParseHdxStr(strHdx, "PointParameter")
    If strPar = "" Then strPar = ParseHdxStr(strHdx, "Parameter")

    If strTag <> "" And strPar <> "" Then
        ParseHdxTag = strTag & "." & strPar
    ElseIf strTag <> "" Then
        ParseHdxTag = strTag
    End If
End Function


Private Function NormalizeColorToRgba(ByVal strIn As String) As String

    Dim strC As String
    Dim lngR As Long, lngG As Long, lngB As Long

    strC = LCase(Trim(strIn))
    If strC = "" Or strC = "transparent" Or strC = "something" Then Exit Function

    If Left(strC, 5) = "rgba(" Then
        NormalizeColorToRgba = strC: Exit Function
    End If

    If Left(strC, 4) = "rgb(" Then
        Dim strBody As String
        strBody = Mid(strC, 5, Len(strC) - 5)
        NormalizeColorToRgba = "rgba(" & strBody & ",1)"
        Exit Function
    End If

    If Left(strC, 1) = "#" Then
        Dim strHex As String
        strHex = Mid(strC, 2)
        If Len(strHex) = 3 Then
            strHex = String(2, Mid(strHex, 1, 1)) & _
                     String(2, Mid(strHex, 2, 1)) & _
                     String(2, Mid(strHex, 3, 1))
        End If
        If Len(strHex) = 6 Then
            On Error Resume Next
            lngR = CLng("&H" & Mid(strHex, 1, 2))
            lngG = CLng("&H" & Mid(strHex, 3, 2))
            lngB = CLng("&H" & Mid(strHex, 5, 2))
            On Error GoTo 0
            NormalizeColorToRgba = "rgba(" & lngR & "," & lngG & "," & _
                                    lngB & ",1)"
            Exit Function
        End If
    End If

    Select Case strC
        Case "black":   NormalizeColorToRgba = "rgba(0,0,0,1)"
        Case "white":   NormalizeColorToRgba = "rgba(255,255,255,1)"
        Case "red":     NormalizeColorToRgba = "rgba(255,0,0,1)"
        Case "green":   NormalizeColorToRgba = "rgba(0,128,0,1)"
        Case "blue":    NormalizeColorToRgba = "rgba(0,0,255,1)"
        Case "yellow":  NormalizeColorToRgba = "rgba(255,255,0,1)"
        Case "cyan":    NormalizeColorToRgba = "rgba(0,255,255,1)"
        Case "magenta": NormalizeColorToRgba = "rgba(255,0,255,1)"
        Case "gray", "grey": NormalizeColorToRgba = "rgba(128,128,128,1)"
        Case "silver":  NormalizeColorToRgba = "rgba(192,192,192,1)"
        Case "orange":  NormalizeColorToRgba = "rgba(255,165,0,1)"
        Case "teal":    NormalizeColorToRgba = "rgba(0,128,128,1)"
        Case Else:      NormalizeColorToRgba = ""
    End Select
End Function


Private Function EscapeJson(ByVal strIn As String) As String

    Dim strRet As String

    strRet = strIn
    strRet = Replace(strRet, "\", "\\")
    strRet = Replace(strRet, """", "\""")
    strRet = Replace(strRet, vbCr, "\r")
    strRet = Replace(strRet, vbLf, "\n")
    strRet = Replace(strRet, vbTab, "\t")
    EscapeJson = strRet
End Function


' ============================================================================
'  END OF MODULE  --  MigrationTool_V4_FULL  (V4.1 with tracking sheets)
' ============================================================================


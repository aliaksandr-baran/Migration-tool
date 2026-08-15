Attribute VB_Name = "modV6Traversal"

Option Explicit

' ============================================================================
'  MODULE  : modV6Traversal  (EXPERIMENTAL -- live-IE parser variant)
'  PURPOSE : Recursive tree walk -- TraverseNode (leaf/container),
'            property inheritance, and group-and-rotate emission.
'            Identical to src/modular/modV6Traversal.bas EXCEPT for
'            DetectElementType, which drops the raw-HTML-text
'            PreParseBehaviors() pre-pass (Stage 1 in the modular
'            build) -- see modV6Dom.bas in this folder for why that
'            pre-pass is unnecessary once the DOM comes from a live IE
'            instance instead of CreateObject("htmlfile").
'
'  ASSEMBLY: part of the EXPERIMENTAL live-IE-parser V6 variant
'            (src/experimental/V6_IEParser/) -- see README.md in this
'            folder for the full module list. This file REPLACES
'            src/modular/modV6Traversal.bas; do not import both.
' ============================================================================

' ============================================================================
'  SECTION 6 -- RECURSIVE TRAVERSAL
' ============================================================================

Public Sub TraverseFromPage(ByVal objDoc As Object)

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
'
'  Unchanged in this variant: works identically whether objNode comes
'  from CreateObject("htmlfile") (modular build) or from a live IE's
'  .document (this build) -- both are the same MSHTML node interface.
' ---------------------------------------------------------------
Public Function TraverseNode(ByVal objNode As Object, _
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
Public Function NewPropDict() As Object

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
Public Function MergeProperties(ByVal objNode As Object, _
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


Public Sub OverrideIfPresent(ByVal dictDst As Object, _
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


Public Function ReadOwnProperties(ByVal objNode As Object) As Object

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


' ---------------------------------------------------------------
'  DetectElementType : CHANGED from src/modular/modV6Traversal.bas.
'
'  The modular build's Stage 1 ("PreParse dict") looked up strId in
'  g_dictBehaviors, a map built by scanning the RAW HTML TEXT before
'  DOM load -- necessary there because CreateObject("htmlfile") strips
'  "behavior:url(#...)" out of the live DOM's getAttribute("style").
'
'  This build's DOM comes from a live, hidden IE instance instead
'  (modV6Dom.bas), which does NOT strip that token -- confirmed by
'  archive/legacy/citanie struktury htm.txt, which reads
'  colStyles("behavior") straight off getAttribute("style") with no
'  pre-pass at all. So Stage 1 and g_dictBehaviors are dropped here,
'  and the strStyle scan (old Stage 2, "rarely survives MSHTML") is
'  promoted to the primary/only generic path.
'
'  NOTE: this still calls the same ExtractBehaviorType 2-hash walk as
'  the modular build, so it inherits the same blind spot on BEHAVIOR
'  values carrying 3+ "#" tokens (e.g. shapelink's extra leading
'  "url(#HSCShapeLinkBehavior)", see ANALYSIS.md Sec 0.2) -- Stage 0
'  below (class-based) is what actually covers that case, in both
'  builds alike. Swapping the DOM source fixes the LOST-TEXT problem;
'  it does not by itself fix the extractor's hash-counting logic.
' ---------------------------------------------------------------
Public Function DetectElementType(ByVal strId As String, _
                                    ByVal strHdx As String, _
                                    ByVal strStyle As String, _
                                    ByVal strClass As String) As String

    Dim strRet As String, strLid As String

    ' Stage 0: HSC "shape" library reference (id.sha valve bodies, GSH nav
    ' icons, page/ack push-buttons) -- detected by CSS class, not the
    ' BEHAVIOR token. Unchanged from the modular V6 build.
    If Left(LCase(Trim(strClass)), 9) = "hsc.shape" Then
        DetectElementType = TYPE_SHAPE
        Exit Function
    End If

    ' Stage 1: BEHAVIOR token read straight off the live style attribute
    ' (see the module-level comment above for why no pre-parse dict is
    ' needed here).
    strRet = ExtractBehaviorTypeAnywhere(strStyle)
    If strRet <> "" Then DetectElementType = strRet: Exit Function

    ' Stage 2: id prefix heuristic
    strLid = LCase(strId)
    If LCase(Left(strLid, 8)) = "polyline" Then DetectElementType = TYPE_POLYLINE: Exit Function
    If Left(strLid, 4) = "line" Then DetectElementType = TYPE_LINE: Exit Function
    If Left(strLid, 4) = "rect" Then DetectElementType = TYPE_RECT: Exit Function
    If Left(strLid, 4) = "oval" Then DetectElementType = TYPE_OVAL: Exit Function
    If Left(strLid, 4) = "text" Then DetectElementType = TYPE_TEXT: Exit Function
    If Left(strLid, 5) = "value" Then DetectElementType = TYPE_VALUE: Exit Function

    ' Stage 3: point-token count fallback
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


Public Function ExtractBehaviorTypeAnywhere(ByVal strInput As String) As String
    Dim lngB As Long
    lngB = InStr(1, strInput, "BEHAVIOR:", vbTextCompare)
    If lngB = 0 Then Exit Function
    ExtractBehaviorTypeAnywhere = ExtractBehaviorType(strInput, lngB)
End Function


Public Function TagIsDiv(ByVal objNode As Object) As Boolean
    On Error Resume Next
    TagIsDiv = (UCase(objNode.tagName) = "DIV")
End Function


Public Function CountDivChildren(ByVal objChildren As Object) As Long
    Dim lngI As Long, lngCnt As Long
    On Error Resume Next
    For lngI = 0 To objChildren.Length - 1
        If TagIsDiv(objChildren(lngI)) Then lngCnt = lngCnt + 1
    Next lngI
    CountDivChildren = lngCnt
End Function

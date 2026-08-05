Attribute VB_Name = "modV6Convert"

Option Explicit

' ============================================================================
'  MODULE  : modV6Convert
'  PURPOSE : Leaf conversion -- line/polyline, rect, oval, polygon,
'            wedge, text/value -> PDIX symbol JSON (+ mapping logging).
'
'  Part of the MODULAR V6 build (src/modular/). Shares state through
'  modV6Globals. Do not import alongside src/combined/.
' ============================================================================

' ============================================================================
'  SECTION 7 -- LEAF CONVERSION (with mapping logging)
' ============================================================================

' ---------------------------------------------------------------
'  ConvertLeaf : dispatch on type, register the symbol + its bounding
'  box, log to Mapping, and RETURN the symbol's name (or "").
'  dblRot is the leaf's own PDIX rotation (already normalized).
' ---------------------------------------------------------------
Public Function ConvertLeaf(ByVal objNode As Object, _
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


Public Sub EnsureSymCapacity()
    If g_lngSymIdx >= UBound(g_arrSymbols) - 1 Then
        ReDim Preserve g_arrSymbols(UBound(g_arrSymbols) * 2 + 1)
    End If
End Sub


' ---------------------------------------------------------------
'  NextSymbolName : hand out the next unique "SymbolN" name.
'  Symbol0 is reserved for the background, so the first leaf is
'  Symbol1 (g_lngNameCtr starts at 0 and is pre-incremented).
' ---------------------------------------------------------------
Public Function NextSymbolName() As String
    g_lngNameCtr = g_lngNameCtr + 1
    NextSymbolName = "Symbol" & g_lngNameCtr
End Function


' ---------------------------------------------------------------
'  RegisterSymbol : record a symbol's PIV-space bounding box so a
'  parent group can later compute the union box of its children.
' ---------------------------------------------------------------
Public Sub RegisterSymbol(ByVal strName As String, _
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
Public Function CloneDict(ByVal dictSrc As Object) As Object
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
Public Function NormalizeRotation(ByVal dblRaw As Double) As Double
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
Public Function EmitGroup(ByVal colNames As Collection, _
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
Public Function ConvertLineToSymbol(ByVal d As Object, _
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


Public Function ConvertRectToSymbol(ByVal d As Object) As String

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


Public Function ConvertOvalToSymbol(ByVal d As Object) As String
    Dim strRect As String
    strRect = ConvertRectToSymbol(d)
    If strRect = "" Then Exit Function
    ConvertOvalToSymbol = Replace(strRect, """rectangle""", """ellipse""")
End Function


' ---------------------------------------------------------------
'  ConvertTextToSymbol : PDIX "statictext".  Fill = text colour,
'  Stroke = (transparent) outline, StaticText holds the label.
' ---------------------------------------------------------------
Public Function ConvertTextToSymbol(ByVal d As Object) As String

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


Public Function BuildArrowsJson(ByVal lngStart As Long, _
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
Public Function ConvertPolygonFromPoints(ByVal d As Object, _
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


Public Function ConvertPolygonToSymbol(ByVal d As Object) As String
    ConvertPolygonToSymbol = ConvertPolygonFromPoints(d, "polygon")
End Function


' ---------------------------------------------------------------
'  FilterWedgePoints : remove the second path segment from wedge
'  point data.  The wedge PointTypes field uses: m=move, l=line,
'  lx=close-path (no coord).  The second "m" starts a degenerate
'  out-of-bounds segment (e.g. "220 50") that must be stripped.
' ---------------------------------------------------------------
Public Function FilterWedgePoints(ByVal strPts As String, _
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
Public Function ConvertWedgeToSymbol(ByVal d As Object) As String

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
Public Function ConvertShapeToSymbol(ByVal d As Object, _
                                       ByRef strNote As String) As String

    ConvertShapeToSymbol = ConvertRectToSymbol(d)
    If ConvertShapeToSymbol <> "" Then
        strNote = "shapelink placeholder: '" & SafeStr(d("id")) & _
                  "' references an external .sha shape file (not parsed); " & _
                  "emitted bounding-box rectangle in its place"
    End If
End Function

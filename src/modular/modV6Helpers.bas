Attribute VB_Name = "modV6Helpers"

Option Explicit

' ============================================================================
'  MODULE  : modV6Helpers
'  PURPOSE : Low-level helpers -- number/string coercion, JSON escape,
'            colour normalisation, HDX/CSS parsing, capacity growers.
'
'  Part of the MODULAR V6 build (src/modular/). Shares state through
'  modV6Globals. Do not import alongside src/combined/.
' ============================================================================

' ============================================================================
'  SECTION 10 -- HELPER FUNCTIONS
' ============================================================================

' ---------------------------------------------------------------
'  FmtDbl : double -> string with PERIOD as decimal (locale fix).
' ---------------------------------------------------------------
Public Function FmtDbl(ByVal dbl As Double) As String
    FmtDbl = Replace(Format(dbl, "0.00"), ",", ".")
End Function


' ---------------------------------------------------------------
'  SafeStr / SafeDbl / SafeLng : null-safe converters.
' ---------------------------------------------------------------
Public Function SafeStr(ByVal varV As Variant) As String
    If IsNull(varV) Or IsEmpty(varV) Then
        SafeStr = ""
    Else
        SafeStr = CStr(varV)
    End If
End Function

Public Function SafeDbl(ByVal varV As Variant) As Double
    Dim strV As String
    If IsNumeric(varV) Then
        SafeDbl = CDbl(Replace(CStr(varV), ",", "."))
    Else
        strV = Replace(CStr(varV), ",", ".")
        If IsNumeric(strV) Then SafeDbl = CDbl(strV)
    End If
End Function

Public Function SafeLng(ByVal varV As Variant) As Long
    If IsNumeric(varV) Then SafeLng = CLng(varV)
End Function


' ---------------------------------------------------------------
'  ParseStylePx : pull "<prop>:<number>px" from inline style string.
' ---------------------------------------------------------------
Public Function ParseStylePx(ByVal strStyle As String, _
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
Public Function ParseStylePxUnit(ByVal strStyle As String, _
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


Public Function ParseStyleColor(ByVal strStyle As String, _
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
Public Function ParseStyleColorBoundary(ByVal strStyle As String, _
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
Public Function ParseStyleFontSize(ByVal strStyle As String) As Double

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


Public Function ParseHdxStr(ByVal strHdx As String, _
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


Public Function ParseHdxNum(ByVal strHdx As String, _
                              ByVal strName As String) As Double
    Dim strRaw As String
    strRaw = Replace(ParseHdxStr(strHdx, strName), ",", ".")
    If IsNumeric(strRaw) Then ParseHdxNum = CDbl(strRaw)
End Function


Public Function ParseHdxTag(ByVal strHdx As String) As String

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


Public Function NormalizeColorToRgba(ByVal strIn As String) As String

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


Public Function EscapeJson(ByVal strIn As String) As String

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

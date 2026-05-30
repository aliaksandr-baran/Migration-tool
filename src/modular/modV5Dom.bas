Attribute VB_Name = "modV5Dom"

Option Explicit

' ============================================================================
'  MODULE  : modV5Dom
'  PURPOSE : DOM parsing -- PreParseBehaviors, MSHTML load, canvas size,
'            and scale-ratio calculation.
'
'  Part of the MODULAR V5 build (src/modular/). Shares state through
'  modV5Globals. Do not import alongside src/combined/.
' ============================================================================

' ============================================================================
'  SECTION 5 -- DOM PARSING
' ============================================================================

' ---------------------------------------------------------------
'  PreParseBehaviors : extract id -> type from raw HTML before
'                      MSHTML strips the BEHAVIOR token.
' ---------------------------------------------------------------
Public Function PreParseBehaviors(ByVal strHtml As String) As Object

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


Public Function ExtractAttrValue(ByVal strChunk As String, _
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


Public Function ExtractBehaviorType(ByVal strChunk As String, _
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


Public Function LoadHtmlDom(ByVal strHtml As String) As Object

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


Public Function ParseScreenDom(ByVal objDoc As Object) As Object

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


Public Sub CalculateScaleRatio(ByVal dictBg As Object)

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

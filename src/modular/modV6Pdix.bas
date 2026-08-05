Attribute VB_Name = "modV6Pdix"

Option Explicit

' ============================================================================
'  MODULE  : modV6Pdix
'  PURPOSE : PDIX envelope builder -- wraps the symbol array in the
'            full PI Vision display JSON structure.
'
'  Part of the MODULAR V6 build (src/modular/). Shares state through
'  modV6Globals. Do not import alongside src/combined/.
' ============================================================================

' ============================================================================
'  SECTION 8 -- PDIX ENVELOPE BUILDER
' ============================================================================

Public Function BuildPdix(ByVal dictBg As Object, _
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


Public Function BuildBackgroundSymbol(ByVal dblW As Double, _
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

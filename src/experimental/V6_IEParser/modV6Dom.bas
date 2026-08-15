Attribute VB_Name = "modV6Dom"

Option Explicit

' ============================================================================
'  MODULE  : modV6Dom  (EXPERIMENTAL -- live-IE parser variant)
'  PURPOSE : DOM parsing -- the DOM is now acquired from a live, hidden
'            Internet Explorer instance (CreateObject
'            ("InternetExplorer.Application") + .navigate), the same
'            technique the original ProcessBook-SDK tool used -- see
'            archive/legacy/init.txt, init_screen(), lines 198-224 -- in
'            place of the in-process CreateObject("htmlfile") + .write()
'            used by the production build (src/modular/modV6Dom.bas).
'
'            Why this matters: a live-rendered IE document keeps the
'            proprietary "behavior:url(#HDXVectorFactory#...)" CSS token
'            in getAttribute("style"); the in-process "htmlfile" document
'            strips it during parsing (documented since archive/v2/
'            HTM2JSON.txt, "BLOCK 2a: PRE-PARSE BEHAVIOR"). The production
'            build works around that loss with a raw-HTML-text scan
'            (PreParseBehaviors/ExtractAttrValue) run BEFORE DOM load, fed
'            through g_dictBehaviors. Because the live IE document never
'            loses that text in the first place, BOTH of those functions
'            and g_dictBehaviors are REMOVED in this variant -- see
'            modV6Traversal.bas's DetectElementType for the matching change.
'            ExtractBehaviorType (the hash-position parser itself) is KEPT,
'            since it is still needed to pull the type out of whatever
'            BEHAVIOR string is now read directly off the live node.
'
'  ASSEMBLY: part of the EXPERIMENTAL live-IE-parser V6 variant
'            (src/experimental/V6_IEParser/) -- see README.md in this
'            folder for the full module list. This file REPLACES
'            src/modular/modV6Dom.bas; do not import both.
'
'  STATUS  : NOT executed end-to-end -- this sandbox has no Windows/Excel/
'            IE available. Verified statically only, by reading this code
'            against archive/legacy's proven behavior and against
'            src/modular/modV6Dom.bas. Needs a real Windows run before use.
'            See README.md in this folder for known risks (IE availability
'            on Windows 10/11, encoding, live-behavior side effects).
' ============================================================================

' ============================================================================
'  SECTION 5 -- DOM PARSING
' ============================================================================

' --- IE ReadyState "complete" value. Late-bound CreateObject has no type
'     library attached, so the named READYSTATE_COMPLETE enum member (which
'     archive/legacy's code uses directly) is not available without adding
'     a "Microsoft Internet Controls" project reference -- something no
'     other module in this tool requires. 4 is the stable numeric value of
'     READYSTATE_COMPLETE across every IE version, so it is used literally
'     here to keep this file just as reference-free as the rest of the
'     tool (Tools > References > browse > OK is a step legacy needed and
'     this build deliberately avoids). ---
Private Const IE_READYSTATE_COMPLETE As Long = 4
Private Const IE_READY_TIMEOUT_SEC   As Double = 30#


' ---------------------------------------------------------------
'  LoadHtmlDom : navigate a hidden IE instance to the HTM file on
'                disk and return its live document object.
'
'  Legacy equivalent: archive/legacy/init.txt, init_screen(), lines
'  198-224 ("objIE.navigate ... Do While objIE.ReadyState <>
'  READYSTATE_COMPLETE : DoEvents : Loop"). Two things are hardened
'  here relative to that original, both flagged during the parser
'  comparison in ANALYSIS.md Sec 9 and absent from the legacy code:
'    - A Timer-based timeout, so a blocked/modal IE (security-zone
'      prompt, blocked ActiveX/behavior content bar -- plausible on
'      exactly the HDX behavior-heavy pages this tool parses) fails
'      the migration with a message instead of hanging RunMigration
'      forever the way legacy's bare wait loop would.
'    - A ".Busy" check alongside ReadyState, the standard IE-automation
'      idiom for catching in-page navigation/redraw that ReadyState
'      alone can miss.
'
'  g_objIE (modV6Globals) is a MODULE-LEVEL global and MUST stay alive
'  for as long as the returned document is used -- quitting IE
'  invalidates every COM reference derived from its .document. Call
'  QuitIE() only once traversal AND all PDIX/report writes are done
'  (see modV6Main.bas step 9), never right after this function returns.
' ---------------------------------------------------------------
Public Function LoadHtmlDom(ByVal strPath As String) As Object

    Dim dblStart As Double

    On Error GoTo Fail

    If Dir(strPath) = "" Then GoTo Fail

    Set g_objIE = CreateObject("InternetExplorer.Application")
    g_objIE.Visible = False
    g_objIE.navigate strPath

    dblStart = Timer
    Do While g_objIE.Busy Or g_objIE.ReadyState <> IE_READYSTATE_COMPLETE
        DoEvents
        If Timer - dblStart > IE_READY_TIMEOUT_SEC Then GoTo Fail
    Loop

    Set LoadHtmlDom = g_objIE.document
    Exit Function

Fail:
    QuitIE
    Set LoadHtmlDom = Nothing
End Function


' ---------------------------------------------------------------
'  QuitIE : close and release the hidden IE instance, if one is open.
'           Idempotent -- safe to call from Cleanup/ErrHandler even
'           when LoadHtmlDom never ran, already failed, or QuitIE was
'           already called once. Without this call on every exit path
'           (success, early Cleanup, and ErrHandler all call it -- see
'           modV6Main.bas), a failed or interrupted run leaks a hidden
'           iexplore.exe process per HTM file, since a live IE instance
'           -- unlike CreateObject("htmlfile") -- is a real OS process
'           that outlives simple COM reference release.
' ---------------------------------------------------------------
Public Sub QuitIE()
    On Error Resume Next
    If Not g_objIE Is Nothing Then
        g_objIE.Quit
    End If
    Set g_objIE = Nothing
    On Error GoTo 0
End Sub


' ---------------------------------------------------------------
'  ExtractBehaviorType : unchanged from src/modular/modV6Dom.bas.
'  Walks from the 1st to the 2nd "#" in a BEHAVIOR string and takes
'  everything up to the next ")" -- correct for the ordinary 2-hash
'  "url(#HDXVectorFactory#<type>)" token, but see modV6Traversal.bas's
'  DetectElementType for why shapelink's 3-hash BEHAVIOR is handled by
'  a separate class-based Stage 0 check instead of relying on this.
' ---------------------------------------------------------------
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

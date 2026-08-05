Attribute VB_Name = "modV6FileIO"

Option Explicit

' ============================================================================
'  MODULE  : modV6FileIO
'  PURPOSE : File I/O -- HTM read (CP1250) and PDIX write (UTF-8, no BOM).
'
'  Part of the MODULAR V6 build (src/modular/). Shares state through
'  modV6Globals. Do not import alongside src/combined/.
' ============================================================================

' ============================================================================
'  SECTION 4 -- FILE I/O
' ============================================================================

' ---------------------------------------------------------------
'  PromptForHtmFile : show file-open dialog filtered to *.htm
' ---------------------------------------------------------------
Public Function PromptForHtmFile() As String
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
Public Function ReadHtmFile(ByVal strPath As String) As String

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
Public Sub WritePdixFile(ByVal dictBgData As Object)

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
Public Sub WriteUtf8(ByVal strPath As String, ByVal strContent As String)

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

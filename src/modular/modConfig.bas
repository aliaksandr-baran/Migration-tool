Attribute VB_Name = "modConfig"

Option Explicit

' ============================================================================
'  MODULE  : modConfig
'  PURPOSE : Load default migration parameters from THIS workbook's
'            sheets. Code lives inside Experion.xlsm so we no longer
'            open an external file - everything reads ThisWorkbook.
'  USAGE   : RunMigration() calls LoadConfig() at startup.
'  VERSION : 4.3 (sheets-in-self)
'
'  SHEETS READ
'  -----------
'    Inputs   : key-value parameters (col A = name, col B = value)
'    Screens  : screen lookup (col A = id, col B = SK, col C = EN, col D = use)
'    Styles   : CSS property defaults + inheritance flags
'    HDX      : hdxproperties defaults + inheritance flags
'  CSS sheet is intentionally ignored (it is currently empty).
' ============================================================================


' ============================================================================
'  PUBLIC GLOBALS - read from Inputs sheet
' ============================================================================

Public g_dblFontSizeConv       As Double
Public g_dblFontSizeNewLine    As Double
Public g_dblValueSpaceRatio    As Double
Public g_strPIPrefix           As String
Public g_strUnitPrefixSK       As String
Public g_strUnitPrefixEN       As String
Public g_strDefaultLineColor   As String
Public g_dblOpLoDefault        As Double
Public g_dblOpHiDefault        As Double
Public g_dblBarRngHiDefault    As Double
Public g_dblBarRngLoDefault    As Double

' --- Read from Screens sheet ---
Public g_dictScreensSK         As Object   ' lcase(id) -> SK description
Public g_dictScreensEN         As Object   ' lcase(id) -> EN description

' --- Read from Styles sheet (CSS properties) ---
Public g_dictStyleDefault      As Object   ' lcase(prop) -> default value
Public g_dictStyleInherit      As Object   ' lcase(prop) -> Boolean

' --- Read from HDX sheet (hdxproperties properties) ---
Public g_dictHdxDefault        As Object   ' lcase(prop) -> default value
Public g_dictHdxInherit        As Object   ' lcase(prop) -> Boolean

' --- Diagnostics ---
Public g_blnConfigLoaded       As Boolean
Public g_strConfigSource       As String
Public g_lngStylesLoaded       As Long
Public g_lngHdxLoaded          As Long
Public g_lngScreensLoaded      As Long


' ============================================================================
'  CONSTANTS - hardcoded fallback used only if a sheet is missing
' ============================================================================

Private Const DEF_FONT_SIZE_CONV     As Double = 0.386
Private Const DEF_FONT_NEW_LINE      As Double = 4.1
Private Const DEF_VALUE_SPACE_RATIO  As Double = 1.8888
Private Const DEF_PI_PREFIX          As String = "\\spi_vds\"
Private Const DEF_UNIT_PREFIX_SK     As String = "SFCC"
Private Const DEF_UNIT_PREFIX_EN     As String = "BFCCU"
Private Const DEF_LINE_COLOR         As String = "#000000"
Private Const DEF_OP_LO              As Double = -6.9
Private Const DEF_OP_HI              As Double = 106.9
Private Const DEF_BAR_HI             As Double = 100
Private Const DEF_BAR_LO             As Double = 0

Private Const SHEET_INPUTS           As String = "Inputs"
Private Const SHEET_SCREENS          As String = "Screens"
Private Const SHEET_STYLES           As String = "Styles"
Private Const SHEET_HDX              As String = "HDX"


' ============================================================================
'  PUBLIC ENTRY POINT
' ============================================================================

' ---------------------------------------------------------------
'  LoadConfig : read all configuration sheets from THIS workbook.
'  Each sheet is independent: a missing sheet just means that
'  category falls back to defaults; the migration still runs.
' ---------------------------------------------------------------
Public Sub LoadConfig()

    Dim wb           As Workbook
    Dim strMissing   As String

    SetDefaults

    Set wb = ThisWorkbook
    g_strConfigSource = wb.FullName

    ' --- Inputs (key-value parameters) ---
    If SheetExists(wb, SHEET_INPUTS) Then
        ReadInputsSheet wb.Worksheets(SHEET_INPUTS)
    Else
        strMissing = strMissing & SHEET_INPUTS & " "
    End If

    ' --- Screens (id -> description lookup) ---
    If SheetExists(wb, SHEET_SCREENS) Then
        ReadScreensSheet wb.Worksheets(SHEET_SCREENS)
    Else
        strMissing = strMissing & SHEET_SCREENS & " "
    End If

    ' --- Styles (CSS property defaults + inheritance) ---
    If SheetExists(wb, SHEET_STYLES) Then
        ReadPropSheet wb.Worksheets(SHEET_STYLES), _
                      g_dictStyleDefault, g_dictStyleInherit
        g_lngStylesLoaded = g_dictStyleDefault.Count
    Else
        strMissing = strMissing & SHEET_STYLES & " "
    End If

    ' --- HDX (hdxproperties defaults + inheritance) ---
    If SheetExists(wb, SHEET_HDX) Then
        ReadPropSheet wb.Worksheets(SHEET_HDX), _
                      g_dictHdxDefault, g_dictHdxInherit
        g_lngHdxLoaded = g_dictHdxDefault.Count

        ' --- HDX may override the default line color if it has rgb() ---
        If g_dictHdxDefault.Exists("linecolor") Then
            Dim strLC As String
            strLC = CStr(g_dictHdxDefault("linecolor"))
            If LCase(Left(strLC, 4)) = "rgb(" Or _
               LCase(Left(strLC, 5)) = "rgba(" Or _
               Left(strLC, 1) = "#" Then
                g_strDefaultLineColor = strLC
            End If
        End If
    Else
        strMissing = strMissing & SHEET_HDX & " "
    End If

    g_blnConfigLoaded = True

    If strMissing <> "" Then
        MsgBox "Configuration loaded with missing sheet(s): " & _
               vbCrLf & strMissing & vbCrLf & vbCrLf & _
               "Defaults used for those categories.", _
               vbExclamation, "modConfig"
    End If
End Sub


' ============================================================================
'  PRIVATE: SHEET PARSERS
' ============================================================================

' ---------------------------------------------------------------
'  ReadInputsSheet : key-value pairs from "Inputs" sheet.
'    col A = parameter name
'    col B = default value
' ---------------------------------------------------------------
Private Sub ReadInputsSheet(ByVal sh As Worksheet)

    Dim lngLastRow As Long
    Dim lngRow     As Long
    Dim strName    As String
    Dim strValue   As String

    lngLastRow = LastRow(sh)
    If lngLastRow < 2 Then Exit Sub

    For lngRow = 2 To lngLastRow
        strName = LCase(Trim(CStr(sh.Cells(lngRow, 1).Value)))
        strValue = Trim(CStr(sh.Cells(lngRow, 2).Value))
        If strName = "" Then GoTo NextRow

        Select Case strName
            Case "font size conv"
                If IsNumeric(strValue) Then _
                    g_dblFontSizeConv = SafeCfgDbl(strValue)

            Case "font size conv new line"
                If IsNumeric(strValue) Then _
                    g_dblFontSizeNewLine = SafeCfgDbl(strValue)

            Case "value space ratio"
                If IsNumeric(strValue) Then _
                    g_dblValueSpaceRatio = SafeCfgDbl(strValue)

            Case "pi preffix", "pi prefix"
                If strValue <> "" Then g_strPIPrefix = strValue

            Case "unit prefix"
                If strValue <> "" Then g_strUnitPrefixSK = strValue

            Case "unit prefix en"
                If strValue <> "" Then g_strUnitPrefixEN = strValue

            Case "line polyg line col def", _
                 "line polyg line color def", _
                 "line color def"
                If strValue <> "" Then g_strDefaultLineColor = strValue

            Case "oplolm (not used)", "oplolm"
                If IsNumeric(strValue) Then _
                    g_dblOpLoDefault = SafeCfgDbl(strValue)

            Case "ophilm (not used)", "ophilm"
                If IsNumeric(strValue) Then _
                    g_dblOpHiDefault = SafeCfgDbl(strValue)

            Case "bar rng hi def (not used)", "bar rng hi def", "bar rng hi"
                If IsNumeric(strValue) Then _
                    g_dblBarRngHiDefault = SafeCfgDbl(strValue)

            Case "bar rng lo def (not used)", "bar rng lo def", "bar rng lo"
                If IsNumeric(strValue) Then _
                    g_dblBarRngLoDefault = SafeCfgDbl(strValue)
        End Select
NextRow:
    Next lngRow
End Sub


' ---------------------------------------------------------------
'  ReadScreensSheet : id -> SK / EN description.
'    col A = screen id (e.g. "FCC3112")
'    col B = description SK
'    col C = description EN
' ---------------------------------------------------------------
Private Sub ReadScreensSheet(ByVal sh As Worksheet)

    Dim lngLastRow As Long
    Dim lngRow     As Long
    Dim strId      As String
    Dim strSK      As String
    Dim strEN      As String

    lngLastRow = LastRow(sh)
    If lngLastRow < 2 Then Exit Sub

    For lngRow = 2 To lngLastRow
        strId = Trim(CStr(sh.Cells(lngRow, 1).Value))
        If strId = "" Then GoTo NextRow

        strSK = Trim(CStr(sh.Cells(lngRow, 2).Value))
        strEN = Trim(CStr(sh.Cells(lngRow, 3).Value))

        If Not g_dictScreensSK.Exists(LCase(strId)) Then
            g_dictScreensSK.Add LCase(strId), strSK
            g_dictScreensEN.Add LCase(strId), strEN
            g_lngScreensLoaded = g_lngScreensLoaded + 1
        End If
NextRow:
    Next lngRow
End Sub


' ---------------------------------------------------------------
'  ReadPropSheet : generic reader for Styles / HDX layout.
'    col A = property name
'    col B = default value (string, may be "something" or "0")
'    col C = "x" if inherits by default
'    col D = "x" if inheritable at all (informational, not used here)
' ---------------------------------------------------------------
Private Sub ReadPropSheet(ByVal sh As Worksheet, _
                           ByVal dictDef As Object, _
                           ByVal dictInh As Object)

    Dim lngLastRow As Long
    Dim lngRow     As Long
    Dim strName    As String
    Dim strDef     As String
    Dim strInh     As String

    lngLastRow = LastRow(sh)
    If lngLastRow < 2 Then Exit Sub

    For lngRow = 2 To lngLastRow
        ' Sheets in user's file have leading-space artefacts in col A
        strName = LCase(Trim(CStr(sh.Cells(lngRow, 1).Value)))
        If strName = "" Or strName = "styles" Then GoTo NextRow

        strDef = Trim(CStr(sh.Cells(lngRow, 2).Value))
        strInh = LCase(Trim(CStr(sh.Cells(lngRow, 3).Value)))

        If Not dictDef.Exists(strName) Then
            dictDef.Add strName, strDef
            dictInh.Add strName, (strInh = "x")
        End If
NextRow:
    Next lngRow
End Sub


' ============================================================================
'  PUBLIC HELPERS (used by migration code to query config)
' ============================================================================

' ---------------------------------------------------------------
'  LookupScreenDescription : screen id -> EN description (or SK fallback,
'                            or the id itself if not found).
'  Used when building the PDIX "Name" field.
' ---------------------------------------------------------------
Public Function LookupScreenDescription(ByVal strId As String) As String

    Dim strKey As String
    strKey = LCase(Trim(strId))

    If g_dictScreensEN Is Nothing Then
        LookupScreenDescription = strId
        Exit Function
    End If

    If g_dictScreensEN.Exists(strKey) Then
        If CStr(g_dictScreensEN(strKey)) <> "" Then
            LookupScreenDescription = CStr(g_dictScreensEN(strKey))
            Exit Function
        End If
    End If

    If g_dictScreensSK.Exists(strKey) Then
        If CStr(g_dictScreensSK(strKey)) <> "" Then
            LookupScreenDescription = CStr(g_dictScreensSK(strKey))
            Exit Function
        End If
    End If

    LookupScreenDescription = strId
End Function


' ---------------------------------------------------------------
'  HdxInherits : True if HDX property cascades from parent to child.
'                Used by MergeProperties() in the main module.
' ---------------------------------------------------------------
Public Function HdxInherits(ByVal strProp As String) As Boolean
    Dim strKey As String
    If g_dictHdxInherit Is Nothing Then Exit Function
    strKey = LCase(Trim(strProp))
    If g_dictHdxInherit.Exists(strKey) Then
        HdxInherits = CBool(g_dictHdxInherit(strKey))
    End If
End Function


' ---------------------------------------------------------------
'  StyleInherits : same as HdxInherits but for CSS Styles sheet.
' ---------------------------------------------------------------
Public Function StyleInherits(ByVal strProp As String) As Boolean
    Dim strKey As String
    If g_dictStyleInherit Is Nothing Then Exit Function
    strKey = LCase(Trim(strProp))
    If g_dictStyleInherit.Exists(strKey) Then
        StyleInherits = CBool(g_dictStyleInherit(strKey))
    End If
End Function


' ============================================================================
'  PRIVATE UTILITIES
' ============================================================================

Private Sub SetDefaults()

    g_dblFontSizeConv = DEF_FONT_SIZE_CONV
    g_dblFontSizeNewLine = DEF_FONT_NEW_LINE
    g_dblValueSpaceRatio = DEF_VALUE_SPACE_RATIO
    g_strPIPrefix = DEF_PI_PREFIX
    g_strUnitPrefixSK = DEF_UNIT_PREFIX_SK
    g_strUnitPrefixEN = DEF_UNIT_PREFIX_EN
    g_strDefaultLineColor = DEF_LINE_COLOR
    g_dblOpLoDefault = DEF_OP_LO
    g_dblOpHiDefault = DEF_OP_HI
    g_dblBarRngHiDefault = DEF_BAR_HI
    g_dblBarRngLoDefault = DEF_BAR_LO

    Set g_dictScreensSK = NewDict()
    Set g_dictScreensEN = NewDict()
    Set g_dictStyleDefault = NewDict()
    Set g_dictStyleInherit = NewDict()
    Set g_dictHdxDefault = NewDict()
    Set g_dictHdxInherit = NewDict()

    g_lngStylesLoaded = 0
    g_lngHdxLoaded = 0
    g_lngScreensLoaded = 0
    g_blnConfigLoaded = False
    g_strConfigSource = "(defaults)"
End Sub


Private Function NewDict() As Object
    Dim d As Object
    Set d = CreateObject("Scripting.Dictionary")
    d.CompareMode = 1                         ' TextCompare
    Set NewDict = d
End Function


Private Function SheetExists(ByVal wb As Workbook, _
                              ByVal strName As String) As Boolean

    Dim sh As Worksheet
    On Error Resume Next
    Set sh = wb.Worksheets(strName)
    On Error GoTo 0
    SheetExists = (Not sh Is Nothing)
End Function


Private Function LastRow(ByVal sh As Worksheet) As Long

    Dim lngRow As Long
    On Error Resume Next
    lngRow = sh.Cells(sh.Rows.Count, 1).End(xlUp).Row
    On Error GoTo 0
    LastRow = lngRow
End Function


Private Function SafeCfgDbl(ByVal strV As String) As Double

    Dim strT As String
    strT = Replace(strV, ",", ".")
    If IsNumeric(strT) Then SafeCfgDbl = CDbl(strT)
End Function


' ============================================================================
'  END OF MODULE  --  modConfig (V4.3)
' ============================================================================


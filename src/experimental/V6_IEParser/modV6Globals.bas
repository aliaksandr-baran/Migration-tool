Attribute VB_Name = "modV6Globals"

Option Explicit

' ============================================================================
'  MODULE  : modV6Globals  (EXPERIMENTAL -- live-IE parser variant)
'  PURPOSE : Shared constants and module-level state -- identical to
'            src/modular/modV6Globals.bas except g_dictBehaviors (only
'            needed by the raw-HTML-text PreParseBehaviors() workaround)
'            is replaced by g_objIE (the live IE COM instance that now
'            owns the DOM's lifetime). See modV6Dom.bas in this folder.
'
'  ASSEMBLY: part of the EXPERIMENTAL live-IE-parser V6 variant
'            (src/experimental/V6_IEParser/) -- see README.md in this
'            folder for the full module list. This file REPLACES
'            src/modular/modV6Globals.bas; do not import both.
' ============================================================================


' ============================================================================
'  SECTION 1 -- CONSTANTS
' ============================================================================

' --- PI Vision canvas (reverse-engineered from display_46077.pdix) ---
Public Const PIV_LEFT          As Double = 11.34
Public Const PIV_TOP           As Double = 61.23
Public Const PIV_MAX_WIDTH     As Double = 1667.68
Public Const PIV_MAX_HEIGHT    As Double = 708.66
Public Const PIV_PARENT_ID     As Long = 4411

' --- Line bounding-box geometry ---
Public Const LINE_PERP_BASE    As Double = 1.89
Public Const LINE_PERP_INC     As Double = 0.38
Public Const LINE_ALONG_BASE   As Double = 0.76
Public Const LINE_MIN_BOX      As Double = 0.5

' --- Element-type markers ---
Public Const TYPE_LINE         As String = "line"
Public Const TYPE_POLYLINE     As String = "polyline"
Public Const TYPE_RECT         As String = "rect"
Public Const TYPE_OVAL         As String = "oval"
Public Const TYPE_TEXT         As String = "text"
Public Const TYPE_VALUE        As String = "value"
Public Const TYPE_POLYGON      As String = "polygon"
Public Const TYPE_ROUNDRECT    As String = "roundrect"
Public Const TYPE_WEDGE        As String = "wedge"
Public Const TYPE_SHAPE        As String = "shape"     ' HSC shapelink (.sha) leaf
Public Const TYPE_VALVE        As String = "valve"     ' reserved, unused
Public Const TYPE_INDICATOR    As String = "indicator" ' reserved, unused
Public Const TYPE_UNKNOWN      As String = ""

' --- Defaults / placeholders ---
Public Const DEFAULT_BG_COLOR    As String = "#c0c0c0"
Public Const DEFAULT_LINE_COLOR  As String = "rgba(0,0,0,1)"
Public Const TRANSPARENT_FILL    As String = "rgba(255,255,255,0)"

' --- Misc ---
Public Const DOEVENTS_EVERY    As Long = 25      ' DoEvents period


' ============================================================================
'  SECTION 2 -- MODULE-LEVEL STATE
' ============================================================================

' --- Conversion state ---
Public g_dblScaleRatio  As Double      ' HTM-to-PDIX uniform scale
Public g_objIE          As Object      ' live IE instance; owns objDoc's lifetime
Public g_arrSymbols()   As String      ' PDIX symbol JSON accumulator
Public g_lngSymIdx      As Long
Public g_lngProcessed   As Long
Public g_lngTotalDivs   As Long

' --- Symbol naming + bounding-box registry (for group-and-rotate) ---
' Every emitted symbol (leaf or group) gets a unique sequential name and
' has its PIV-space bounding box recorded so a parent group can compute the
' union box of its children.  Names are referenced by group "Children".
Public g_lngNameCtr     As Long        ' running symbol counter (Symbol0 = bg)
Public g_dictSymL       As Object      ' name -> Left   (PIV space)
Public g_dictSymT       As Object      ' name -> Top
Public g_dictSymW       As Object      ' name -> Width
Public g_dictSymH       As Object      ' name -> Height

' --- Per-conversion scratch: the last leaf's bounding box (PIV space) ---
' Set by every ConvertXxxToSymbol() just before it returns, read back by
' ConvertLeaf() so it can register the box without re-parsing the JSON.
Public g_dblLastL       As Double
Public g_dblLastT       As Double
Public g_dblLastW       As Double
Public g_dblLastH       As Double

' --- Name the current ConvertXxxToSymbol() should bake into its JSON.
'     Set by ConvertLeaf()/EmitGroup() before dispatch. ---
Public g_strCurName     As String

' --- Tracking buffers (written to sheets in batch at end of run) ---
Public g_arrTreeRows()  As Variant     ' 2D buffer for TreeView sheet
Public g_lngTreeIdx     As Long
Public g_arrMapRows()   As Variant     ' 2D buffer for Mapping sheet
Public g_lngMapIdx      As Long
Public g_arrErrRows()   As Variant     ' 2D buffer for Errors sheet
Public g_lngErrIdx      As Long

' --- Aggregate counters for Summary sheet ---
Public g_lngStatNodes        As Long
Public g_lngStatContainers   As Long
Public g_lngStatLeaves       As Long
Public g_lngStatMigrated     As Long
Public g_lngStatUnsupported  As Long
Public g_lngStatSkipped      As Long
Public g_lngStatErrors       As Long

' --- Canvas dimensions (DCS pixels, set by CalculateScaleRatio) ---
Public g_dblCanvasW          As Double
Public g_dblCanvasH          As Double

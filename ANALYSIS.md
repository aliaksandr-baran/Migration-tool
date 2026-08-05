# HTM → PDIX Migration Tool — Status Analysis

**Tool version:** V6.0 (VBA, Excel 2016+) — see §0 for what's new; sections
1-8 below are the original V5 analysis and still apply unchanged to V6's
inherited engine (traversal, coordinates, rotation, colour handling).  
**Analysis date:** 2026-05-30 (V5); V6 update 2026-08-05  
**Branch:** `feature/v5-full-migration`

---

## 0. V6 Update — Shape-Object Migration

### 0.1 The gap

Honeywell HDX marks every `.sha` shape-library reference (valve bodies, GSH
navigation icons, page/ack push-buttons) with `class="hsc.shape.1"` and
`BEHAVIOR: url(#HSCShapeLinkBehavior) url(#HDXVectorFactory#shapelink)`. In
the two sample screens these account for **87** (`FCC3112`) and **60**
(`FCC3201`) elements — a sizeable, previously undocumented category that sat
outside both the README Capability Matrix and this file.

Measured by walking the actual HTM DOM (see `analyze_shapes.py` methodology
below), shapelink elements split into two structurally different groups:

| Group | FCC3112 | FCC3201 | DOM shape | V5 outcome |
|-------|--------:|--------:|-----------|------------|
| **Composite** — children are ordinary DIV primitives (rect/roundrect/polygon/wedge/text/line) | 81 | 54 | CONTAINER (≥1 DIV child) | Already migrated correctly — containers never dispatch on their own `type`, they just recurse. Only the audit trail (TreeView/Mapping "Type" column) was wrong. |
| **Leaf** — sole child is a non-DIV control (`<INPUT type=button>`: page-navigation / alarm-ack buttons) | 6 | 6 | LEAF (0 DIV children) | **Silently dropped.** `ConvertLeaf` hit `Case Else` → `STATUS_UNSUPPORTED`, no symbol emitted. |

### 0.2 Root cause

`DetectElementType`'s BEHAVIOR-token parser (`ExtractBehaviorType`) walks
from the 1st to the 2nd `#` in the `BEHAVIOR:` string and takes everything up
to the next `)`. That works for every ordinary primitive, whose BEHAVIOR is a
single `url(#HDXVectorFactory#<type>)` token (exactly 2 hashes). Shapelink's
BEHAVIOR carries an **extra leading token**,
`url(#HSCShapeLinkBehavior) url(#HDXVectorFactory#shapelink)` — 3 hashes
total — which shifts the 2-hash window and extracts the garbage string
`"hdxvectorfactory#shapelink"` instead of a clean type. That string matches
no `Case` branch in `ConvertLeaf`, so any shapelink that reaches it as a bare
leaf falls straight to `UNSUPPORTED`.

`TYPE_VALVE` and `TYPE_INDICATOR` were already stubbed as constants in every
V4/V5 build (`modV5Globals.bas` etc.) but never wired to any detection logic
or converter — dead code, apparently reserved for exactly this kind of work
but never finished. They are left untouched and still unused; `HSCIndicatorBehavior`
(4 elements in FCC3112, matching the "4 vertical gauge" count in §4 below) is
a live-data element, out of scope here, and `TYPE_VALVE` was never wired to
anything in the first place.

### 0.3 The fix

1. **Robust detection, independent of the fragile hash parse.** `ReadOwnProperties`
   now also reads the node's `class` (via `objNode.className`, falling back to
   `getAttribute("class")`). A new **Stage 0** in `DetectElementType` checks
   `Left(LCase(Trim(strClass)), 9) = "hsc.shape"` and classifies the node as
   `TYPE_SHAPE` immediately — before the BEHAVIOR-dict lookup ever runs. This
   fixes classification for *every* shapelink node (composite and leaf alike),
   which incidentally also cleans up the TreeView/Mapping "Type" column for
   the 81/54 composite shapes that were already migrating correctly.
2. **A converter for the leaf case.** `ConvertShapeToSymbol()` handles shapes
   that reach `ConvertLeaf` as a bare leaf. The actual vector artwork lives in
   an external `.sha` file (proprietary format, not shipped with the HTM
   export, not parsed by this tool), so there is no geometry to recover. The
   function delegates straight to `ConvertRectToSymbol()` — the same
   bounding-box-placeholder approximation V5 already uses for `roundrect` —
   and sets a Mapping-sheet note (`"shapelink placeholder: '<id>' references
   an external .sha shape file (not parsed); emitted bounding-box rectangle
   in its place"`) so a reviewer can find and manually replace every
   approximated icon.
3. **Scope boundary.** Only the `hsc.shape` class signal is touched. The
   generic `ExtractBehaviorType` hash-walk, and every other object family
   (`HDXAlphaBehavior`/value bindings, `AlarmStateIconFactory`/multistate,
   `HSCIndicatorBehavior`/vertical gauge) are untouched — those remain the
   already-documented "Deferred" items in §4 below, not part of this change.

### 0.4 Where it lives

Same convention as V4 → V5: V5 is preserved unmodified, V6 is a full new
snapshot (`src/MigrationTool_V6_FULL.bas`, `src/combined/MigrationToolV6_AllInOne.bas`,
`src/modular/modV6*.bas`). The patch touches exactly:

- `modV6Globals.bas` — new `TYPE_SHAPE = "shape"` constant.
- `modV6Traversal.bas` — `ReadOwnProperties` reads `class`; `DetectElementType`
  gains the Stage 0 check above (new 4th parameter `strClass`).
- `modV6Convert.bas` — new `ConvertShapeToSymbol()`; `ConvertLeaf` gains a
  `Case TYPE_SHAPE` dispatch; the MIGRATED `LogMapping` call now forwards
  `strNote` instead of a hardcoded `""` (harmless for every other type, which
  never sets it on success).

### 0.5 What this does NOT do

No `.sha` file parser was written — the placeholder is geometry-only
(position + size from the DOM, same as every other type), not a recreation of
the original icon artwork. Value bindings, vertical gauges, and multistate
colour (§4 below) remain deferred, unchanged from V5.

### 0.6 Verification method (no Windows/Excel available)

This tool is VBA-only and requires MSHTML + Excel COM objects that don't
exist on this Linux environment, so the change could not be executed
end-to-end. Verification was static: a standalone Python script
(`html.parser`-based, no external deps) walked the real DOM of both sample
HTM files to confirm the composite-vs-leaf split above (81/6 and 54/6), and
the exact `ConvertRectToSymbol` code path was hand-traced against a real leaf
example (`shape040`, `.\FCC3112_files\All_ButtonAckPage_eoc_01.sha`,
40×40px, no `FillColor`/`LineColor` in `hdxproperties`) to confirm it
produces a valid, non-empty, correctly-positioned `rectangle` symbol.

---

## 1. What the Tool Does

Converts Honeywell Experion DCS operator screens (`.htm`) into PI Vision display files (`.pdix` JSON).

**Pipeline:**
```
FCC3112.htm  +  FCC3112_files/bindings.xml  +  DS_datasource1.dsd
      │
      ├─ PreParseBehaviors()   extracts BEHAVIOR: tokens before MSHTML strips them
      ├─ MSHTML DOM            parses HTML structure
      ├─ TraverseNode()        walks DOM recursively (returns Collection of symbol names)
      │      leaf   → ConvertLeaf() → ConvertXxxToSymbol() → symbol JSON
      │      container → recurse children; if rotated → EmitGroup(names, angle)
      └─ BuildPdix()           assembles final JSON → FCC3112.pdix
```

---

## 2. Reference vs. Actual Output (FCC3112)

The **true reference** is `samples/FCC3112/FCC3112_reference.pdix` (manually verified, 568 symbols).

| Symbol Type     | Reference | V4.3 Output | V5.0 Status        |
|-----------------|-----------|-------------|--------------------|
| `statictext`    | 188       | 0 (wrong type) | ✅ Fixed          |
| `line`          | 85        | ~95         | ✅                 |
| `polyline`      | 45        | ~71         | ✅ (45 confirmed by validation) |
| `polygon`       | 104       | 0           | ✅ Implemented     |
| `rectangle`     | 23        | ~42         | ✅                 |
| `value`         | 115       | 0           | ❌ Deferred (live data) |
| `ellipse`       | 1         | ~4          | ✅                 |
| `verticalgauge` | 4         | 0           | ❌ Deferred (live data) |
| `group`         | 2         | 0           | ✅ Emitted by EmitGroup() |
| `image`         | 1         | 0           | Out of scope       |
| **TOTAL**       | **568**   | **481**     | Static geometry covered; live data deferred |

---

## 3. Static Objects — V5 Status

### ✅ Lines and Polylines
- 4 point tokens → `"line"` with `Points:[{X,Y},{X,Y}]`
- 6+ point tokens → `"polyline"` with space-separated relative coordinate string
- Bounding box from point extents + perpendicular stroke-width margin
- Arrow heads from `startarrow`/`endarrow` HDX fields

### ✅ Rectangles
- `"rectangle"` with `Fill`, `Stroke`, `StrokeWidth`, `Rotation`
- Zero-size elements skipped

### ✅ Ellipses
- Delegates to rect converter; replaces type string with `"ellipse"`

### ✅ Polygons
- `ConvertPolygonToSymbol()` — points from `hdxproperties` in 0–100 normalized space
- Scaled to element `abs_width` / `abs_height`, then to PIV
- Closed shape with `Fill`; output type `"polygon"`

### ✅ Roundrects
- `Case "roundrect"` in `ConvertLeaf` dispatch → delegates to rect converter
- PDIX has no roundrect; output is `"rectangle"` (visually close enough)

### ✅ Wedge
- Complex arc shape with `points` + `pointtypes` path commands
- Second `m` segment (degenerate, e.g. `220 50`) stripped automatically
- Approximated as polygon — acceptable for DCS valve body shapes

### ✅ Static Text
- Fixed: `"SymbolType":"statictext"` (was `"text"`)
- Fixed: key `"StaticText"` (was `"Text"`)
- Added: `FontSize`, `UseIntegerFontSize`, `Align`, `SetTextFromLink`, `LinkURL`, `NewTab`
- `Fill` = glyph colour from CSS `color` / HDX `linecolor`; `Stroke` = background (transparent)

### ✅ Rotation — Group-and-Rotate Model
- Container nodes with nonzero rotation → `EmitGroup(names, angle)` → PDIX `"group"` symbol
- Single rotated leaf → rotation embedded directly on the leaf symbol
- `NormalizeRotation`: DCS→PIV = `360 - DCS_angle`; HDX `-1` sentinel treated as 0
- Children always recursed with rotation reset to 0 (rotation not inherited)

### ✅ Coordinate System
- `%` CSS values resolved against parent's `abs_width` / `abs_height`
- `abs_left`, `abs_top` accumulate down the tree; `abs_width`, `abs_height` replace
- PIV conversion: `PIV_X = PIV_LEFT + abs_left_px * scaleRatio`
- `FmtDbl()` forces period decimal separator (Slovak/Czech locale fix)

### ✅ Color Normalization
- Handles `#RRGGBB`, `rgb()`, `rgba()`, named colors → `rgba(r,g,b,a)` output
- `ParseStyleColorBoundary()` — boundary-safe parse prevents `background-color` matching `color`
- Font colour cascade: CSS `color:` → HDX `linecolor` → black

---

## 4. Live Data — What Remains (V5 Deferred)

### ❌ Value Symbols (`"value"`)
- Reference has **115** numeric value displays
- Require `"DataSources":["pi:\\\\spi_vds?<guid>\\sfcc...pv?<pointid>"]`
- Binding chain: `HDXBINDINGID` → `bindings.xml` → `objectid` → `DS_datasource1.dsd` → `PointRefPointName` + `PointRefParamName`
- V5 currently maps `TYPE_VALUE` → statictext placeholder

### ❌ Vertical Gauge (`"verticalgauge"`)
- Reference has **4** level indicators
- Require `DataSources` + `RngHi`/`RngLo` from `hdxproperties`

### ❌ Multistate (Dynamic Colour from PI Tags)
- ~71 elements in FCC3112 have `ondatachange` VBScript for colour changes
- In PDIX these become `"Multistates"` blocks
- Not in V5 scope

---

## 5. Known V5 Bugs Fixed

| Bug | Root cause | Fix |
|-----|-----------|-----|
| `Display.Symbols` returns null after JSON parse | `"Symbols":null` emitted inside `Display` object, shadowing the array | Close `Display` before root-level metadata fields |
| `"text"` rejected by PI Vision | Wrong `SymbolType` string | Changed to `"statictext"` throughout |
| `%` coordinates treated as pixels | `ParseStylePx` stripped `%` suffix and returned raw number | `ParseStylePxUnit()` returns value + unit; `%` resolved against parent `abs_width`/`abs_height` |
| `ParseHdxStr("width")` matched `"linewidth:"` | Substring search | Removed HDX `width`/`height` reads; rely on CSS % math |
| `color:` matched inside `background-color:` | Substring search | `ParseStyleColorBoundary()` checks boundary character before match |
| HDX `rotation:-1` treated as 315° | −1 is "unset" sentinel | Guard `If dblRaw < 0 → 0` in `NormalizeRotation()` |
| `TraverseNode` couldn't return child names to parent | Was a `Sub` | Changed to `Function As Collection` |
| `ConvertLeaf` couldn't return symbol name | Was a `Sub` | Changed to `Function As String` |
| Symbol names in JSON didn't match array index | Name baked from `g_lngSymIdx` after write | `NextSymbolName()` pre-assigns name; all converters use `g_strCurName` |

---

## 6. V5 Remaining Priorities

| Priority | Task | Impact |
|----------|------|--------|
| 1 | Parse `bindings.xml` + `DS_datasource1.dsd`; implement `ConvertValueToSymbol()` | +115 value symbols |
| 2 | Implement `verticalgauge` | +4 symbols |
| 3 | Implement `Multistates` for `ondatachange` elements | Dynamic display |
| 4 | Tune `%` coordinate accuracy against reference for text elements | Minor position drift |

---

## 7. Repository File Map

```
/
├── src/
│   ├── MigrationTool_V6_FULL.bas   ← ACTIVE: V6 conversion engine (V5 + shape objects)
│   ├── MigrationTool_V5_FULL.bas   ← PRESERVED: V5 baseline
│   ├── MigrationTool_V4_FULL.bas   ← PRESERVED: V4 baseline (smoke-tested, 481 symbols)
│   ├── modConfig.bas               ← reads Inputs/Screens/Styles/HDX sheets
│   └── modInit_V4.bas              ← output folder + Report.xlsx creation
│
├── samples/
│   ├── FCC3112/
│   │   ├── FCC3112.htm             ← source DCS screen (CP1250)
│   │   ├── FCC3112_reference.pdix  ← VERIFIED TARGET (568 symbols)
│   │   └── FCC3112_files/          ← bindings.xml, DS_datasource1.dsd, .cnf.xml
│   ├── FCC3201/
│   │   ├── FCC3201.htm
│   │   ├── FCC3201_reference.pdix
│   │   └── FCC3201_files/
│   └── display_46077_reference.pdix  ← used to reverse-engineer PIV canvas constants
│
├── output/
│   └── FCC3112_v4_output.pdix      ← V4.3 smoke-test output (481 symbols, no live data)
│
├── config/
│   └── Experion.xlsx               ← configuration workbook
│
├── docs/
│   ├── Doc_V4_EN.md                ← V4 technical reference
│   ├── Doc_V5_EN.md                ← V5 technical reference (current)
│   └── Project_Analysis.md
│
├── archive/                        ← old versions + legacy ProcessBook SDK code
│
├── ANALYSIS.md                     ← this file
└── README.md
```

---

## 8. How to Run (V6)

1. Open `config/Experion.xlsx` in Excel (enable macros)
2. Import the 3 `.bas` files from `src/` into the VBA editor (Alt+F11 → File → Import)
   - Import `MigrationTool_V6_FULL.bas` (not V4 or V5)
   - Import `modConfig.bas`
   - Import `modInit_V4.bas`
3. Run `RunMigration` macro
4. Select `samples/FCC3112/FCC3112.htm` when prompted
5. Output lands in `samples/FCC3112/Output_Migration_YYYY-MM-DD\`

Compare output against `samples/FCC3112/FCC3112_reference.pdix` to measure progress.
Open `_Report.xlsx` to audit the Mapping, Errors, and TreeView sheets — filter
the Mapping sheet's Note column for `"shapelink placeholder"` to find every
shape-object placeholder V6 emitted.

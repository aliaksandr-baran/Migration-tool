# HTM → PDIX Migration Tool — Status Analysis

**Tool version:** V5.0 (VBA, Excel 2016+)  
**Analysis date:** 2026-05-30  
**Branch:** `feature/v5-full-migration`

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
│   ├── MigrationTool_V5_FULL.bas   ← ACTIVE: V5 conversion engine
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

## 8. How to Run (V5)

1. Open `config/Experion.xlsx` in Excel (enable macros)
2. Import the 3 `.bas` files from `src/` into the VBA editor (Alt+F11 → File → Import)
   - Import `MigrationTool_V5_FULL.bas` (not V4)
   - Import `modConfig.bas`
   - Import `modInit_V4.bas`
3. Run `RunMigration` macro
4. Select `samples/FCC3112/FCC3112.htm` when prompted
5. Output lands in `samples/FCC3112/Output_Migration_YYYY-MM-DD\`

Compare output against `samples/FCC3112/FCC3112_reference.pdix` to measure progress.
Open `_Report.xlsx` to audit the Mapping, Errors, and TreeView sheets.

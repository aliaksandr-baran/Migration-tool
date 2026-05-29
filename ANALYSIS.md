# HTM → PDIX Migration Tool — Status Analysis

**Tool version:** V4.3 (VBA, Excel 2016+)  
**Analysis date:** 2026-05-29  
**Branch:** `claude/optimistic-franklin-A2YKU`

---

## 1. What the Tool Does

Converts Honeywell Experion DCS operator screens (`.htm`) into PI Vision display files (`.pdix` JSON).

**Pipeline:**
```
FCC3112.htm  +  FCC3112_files/bindings.xml  +  DS_datasource1.dsd
      │
      ├─ PreParseBehaviors()   extracts BEHAVIOR: tokens before MSHTML strips them
      ├─ MSHTML DOM            parses HTML structure
      ├─ TraverseNode()        walks DOM recursively, leaf = write symbol
      └─ BuildPdix()           assembles final JSON → FCC3112.pdix
```

---

## 2. Reference vs. Actual Output (FCC3112)

The **true reference** is `samples/FCC3112/FCC3112_reference.pdix` (manually verified, 568 symbols).  
The **V4.3 output** is `output/FCC3112_v4_output.pdix` (481 symbols, no live data).

| Symbol Type     | Reference | V4.3 Output | Gap                         |
|-----------------|-----------|-------------|-----------------------------|
| `statictext`    | 188       | 0           | Wrong type name: uses "text"|
| `text` (wrong)  | 0         | 269         | Output uses wrong type key  |
| `line`          | 85        | 95          | ~OK (slight over-count)     |
| `polyline`      | 45        | 71          | ~OK (slight over-count)     |
| `polygon`       | 104       | **0**       | Not implemented             |
| `rectangle`     | 23        | 42          | roundrect→rect OK, count differs |
| `value`         | 115       | **0**       | Not implemented             |
| `ellipse`       | 1         | 4           | Minor over-count            |
| `verticalgauge` | 4         | **0**       | Not implemented             |
| `group`         | 2         | 0           | Containers, treated as passthrough |
| `image`         | 1         | 0           | Header image, not in scope  |
| **TOTAL**       | **568**   | **481**     | **87 symbols missing + live data** |

---

## 3. Static Objects — What Is Working

### ✅ Lines (`BEHAVIOR: url(#HDXVectorFactory#line)` with 4 point tokens)
- Detected via `PreParseBehaviors()` + point count
- Bounding box computed with stroke-width margin (constants `LINE_PERP_BASE`, `LINE_PERP_INC`)
- `Points` array output with local coordinates (relative to bounding box)
- Arrow heads (`startarrow`, `endarrow`) from `hdxproperties`
- **Output:** correct `"SymbolType":"line"` with `Points:[{X,Y},{X,Y}]`

### ✅ Polylines (`BEHAVIOR: url(#HDXVectorFactory#line)` with 6+ point tokens)
- Same detection path as line, dispatched by point count
- Points output as space-separated string `"x1,y1 x2,y2 ..."`
- **Output:** correct `"SymbolType":"polyline"`

### ✅ Rectangles (`BEHAVIOR: url(#HDXVectorFactory#rect)`)
- Detected, position/size/color converted correctly
- **Output:** correct `"SymbolType":"rectangle"`

### ✅ Ellipses (`BEHAVIOR: url(#HDXVectorFactory#oval)`)
- Reuses rect conversion, replaces type name
- **Output:** correct `"SymbolType":"ellipse"`

### ✅ Coordinate Transformation
- Formula: `PIV_X = PIV_LEFT + DCS_px * scaleRatio`
- Scale computed from canvas width ratio (DCS_W → 1667.68 pts)
- `FmtDbl()` prevents Slovak locale comma-as-decimal bug in JSON

### ✅ Property Inheritance (Partial)
- `linecolor`, `fillcolor`, `linewidth` cascade parent → child
- `offset_left`, `offset_top`, `rotation` accumulate through tree

### ✅ Color Normalization
- Handles `#RRGGBB`, `rgb(r,g,b)`, `rgba(...)`, named colors
- Outputs `rgba(r,g,b,1)` for solid, `rgba(255,255,255,0)` for transparent

### ✅ Infrastructure
- ADODB.Stream: CP1250 read, UTF-8 write (no BOM)
- PreParseBehaviors: regex-free raw-text scan before DOM load
- Report workbook: 4 sheets (Summary, Errors, Mapping, TreeView)
- Array-based JSON accumulation (avoids O(N²) string concat)

---

## 4. Static Objects — What Is Missing

### ❌ Polygons (`BEHAVIOR: url(#HDXVectorFactory#polygon)`)
- **Count in FCC3112:** 41 elements (valve body shapes, triangles, etc.)
- **Problem:** `ConvertLeaf` has no `Case "polygon"` branch → goes to UNSUPPORTED
- **Fix needed:** Add `ConvertPolygonToSymbol()` — identical to polyline logic but
  the PDIX type is `"polygon"` (closed shape with Fill) instead of `"polyline"` (open)
- **Points format:** `hdxproperties` stores `points` as space-separated floats
  (0..100 coordinate space relative to element bounding box, must be scaled)

### ❌ Roundrects (`BEHAVIOR: url(#HDXVectorFactory#roundrect)`)
- **Count in FCC3112:** 159 elements (most display frames/panels)
- **Problem:** `DetectElementType` never matches `"roundrect"` in the `ConvertLeaf`
  dispatch — `TYPE_RECT = "rect"` but the behavior string is `"roundrect"`
- **Fix needed:** In `ConvertLeaf` add `Case "roundrect"` → treat as rectangle
  (PDIX has no rounded-corner rectangle; use plain `"rectangle"`)
- **Quick fix:** change `TYPE_RECT = "rect"` to a Case that also covers `"roundrect"`

### ❌ Wedge (`BEHAVIOR: url(#HDXVectorFactory#wedge)`)
- **Count in FCC3112:** 6 elements (valve body arc shapes)
- Complex arc/wedge shape with `PointTypes` field (m/l/c path commands)
- **Fix needed:** Parse points + pointtypes → approximate as polygon

### ❌ Text SymbolType Bug
- Current output: `"SymbolType":"text"` — this is NOT a valid PDIX type
- Reference uses: `"SymbolType":"statictext"`
- **Fix:** One-line change in `ConvertTextToSymbol`: `"statictext"` instead of `"text"`

### ❌ Statictext Configuration Fields Missing
Current output for a text element:
```json
{"SymbolType":"text","Configuration":{"Left":...,"Text":"label"}}
```
Reference format:
```json
{"SymbolType":"statictext","Configuration":{
  "Left":..., "Top":..., "Width":..., "Height":...,
  "SetTextFromLink": false,
  "StaticText": "label",       ← key name is "StaticText" not "Text"
  "NewTab": null,
  "Fill": "rgba(255,255,255,0)",
  "Stroke": "rgba(0,0,0,1)",
  "UseIntegerFontSize": false,
  "FontSize": 8,
  "Align": true
}}
```
Issues:
- JSON key `"Text"` → must be `"StaticText"`
- Missing `SetTextFromLink`, `NewTab`, `FontSize`, `Align`, `UseIntegerFontSize`
- `FontSize` must come from `hdxproperties` or CSS `font-size` property

---

## 5. Live Data Connection — What Is Missing

This is the most important gap. **Zero** live data connections are produced by V4.3.

### ❌ No `"value"` Symbols Generated
- Reference has **115 value symbols** (numeric display of PI tag values)
- Each requires a `"DataSources"` array with a PI tag URI:
  ```json
  "DataSources": ["pi:\\\\spi_vds?<guid>\\sfcc13fc1051.pv?<pointid>"]
  ```
- V4.3 maps `TYPE_VALUE` → `ConvertTextToSymbol` → produces static text, no DataSources

### ❌ Binding Resolution Chain Not Implemented
Each live element in HTM has a binding ID in `hdxproperties`:
```
HDXBINDINGID → bindings.xml → objectid → DS_datasource1.dsd → PointName + PointParameter
```
Example chain:
```
hdxproperties: "HDXBINDINGID:42"
bindings.xml:  <binding ID="42"><dataobject objectid="157"/>
DS_datasource1.dsd: <dataobject id="157">
                      <property name="PointRefPointName">13FC1051</property>
                      <property name="PointRefParamName">PV</property>
```
Final PI tag: `sfcc13fc1051.pv` (with server prefix `SFCC` from config)

V4.3 has `ParseHdxTag()` that looks for `PointName`/`PointParameter` directly in `hdxproperties` — but DCS elements never put tag names there directly. The XML chain is never parsed.

### ❌ No `"verticalgauge"` Symbols
- Reference has 4 level gauge indicators
- Require `DataSources` + `RngHi`/`RngLo` from `hdxproperties`
- Not implemented at all

### ❌ No Multistate (Dynamic Color from PI Tags)
- 71 elements in FCC3112 have `ondatachange` VBScript that changes color/linewidth
  based on a PI tag value (e.g., different pipe color when in service)
- In PDIX these become `"Multistates"` blocks on the symbol
- Not implemented

### ❌ JSON Structure Bug (Duplicate "Symbols" Key)
`BuildPdix()` generates:
```json
"Display":{"Symbols":[...valid content...], ...},  ← correct
..., "Symbols":null, ...                            ← second "Symbols":null field
```
The second `"Symbols":null` (from the PDIX metadata fields) shadows the first when parsed by strict JSON parsers. Python's `json.load` returns `None` for `Display.Symbols` because the outer `"Symbols":null` key appears after the nested `Display.Symbols` in the raw JSON.

**Fix:** In `BuildPdix()`, Part C, rename the outer `"Symbols":null` to `"SymbolRefs":null`
or whatever the correct PDIX schema field is (check reference PDIX — it does not have this).

---

## 6. Priority Fixes (Ordered)

| Priority | Fix | Impact |
|----------|-----|--------|
| 1 | `"roundrect"` → Case in ConvertLeaf → rectangle | +159 symbols |
| 2 | `"polygon"` → ConvertPolygonToSymbol() | +41 symbols  |
| 3 | `"text"` → `"statictext"` + correct JSON fields | Fixes all 269 text symbols |
| 4 | Parse `bindings.xml` + `DS_datasource1.dsd` | Enables live data |
| 5 | Implement `ConvertValueToSymbol()` with DataSources | +115 value symbols |
| 6 | Fix duplicate `"Symbols":null` JSON bug | Fixes JSON validity |
| 7 | Implement `verticalgauge` | +4 symbols |
| 8 | Implement Multistate for `ondatachange` elements | Dynamic display |

---

## 7. Repository File Map

```
/
├── src/                          ← ACTIVE VBA CODE (import into Experion.xlsm)
│   ├── MigrationTool_V4_FULL.bas ← main module: traversal + conversion + JSON
│   ├── modConfig.bas             ← reads Inputs/Screens/Styles/HDX sheets
│   └── modInit_V4.bas            ← output folder + Report.xlsx creation
│
├── samples/                      ← TEST DATA
│   ├── FCC3112/
│   │   ├── FCC3112.htm           ← source DCS screen (CP1250)
│   │   ├── FCC3112_reference.pdix← VERIFIED TARGET (568 symbols, 119 with live data)
│   │   └── FCC3112_files/        ← bindings.xml, DS_datasource1.dsd, .cnf.xml
│   ├── FCC3201/
│   │   ├── FCC3201.htm
│   │   ├── FCC3201_reference.pdix
│   │   └── FCC3201_files/
│   └── display_46077_reference.pdix  ← used to reverse-engineer PIV constants
│
├── output/                       ← LAST TOOL RUN (generated, may differ from reference)
│   ├── FCC3112_v4_output.pdix    ← V4.3 output: 481 symbols, no live data
│   └── FCC3112_v4_annotated.txt  ← formatted/readable version
│
├── config/
│   └── Experion.xlsx             ← configuration workbook (Inputs/Screens/Styles/HDX sheets)
│
├── docs/
│   ├── Doc_V4_EN.md              ← technical documentation
│   └── Project_Analysis.md       ← project overview (Belarusian)
│
├── archive/                      ← OLD VERSIONS (reference only)
│   ├── v1/                       ← first attempt
│   ├── v2/                       ← HTM2JSON v2
│   ├── v3/                       ← JavaScript experiment
│   ├── legacy/                   ← early VBA fragments
│   └── old_outputs/              ← old PDIX outputs
│
├── ANALYSIS.md                   ← this file
└── README.md
```

---

## 8. How to Run

1. Open `config/Experion.xlsx` in Excel (enable macros)
2. Import the 3 `.bas` files from `src/` into the VBA editor (Alt+F11 → File → Import)
3. Run the `RunMigration` macro
4. Select `samples/FCC3112/FCC3112.htm` when prompted
5. Output lands in `samples/FCC3112/Output_Migration_YYYY-MM-DD/`

Compare output against `samples/FCC3112/FCC3112_reference.pdix` to measure progress.

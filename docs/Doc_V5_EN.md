# HTM → PDIX Migration Tool — Version 5 Technical Documentation

**Version:** 5.0  
**Platform:** Microsoft Excel / VBA (Windows)  
**Date:** 2026-05-30  
**Branch:** `feature/v5-full-migration`

---

## Table of Contents

1. [Project Overview](#1-project-overview)
2. [System Requirements](#2-system-requirements)
3. [Architecture](#3-architecture)
4. [Module Reference](#4-module-reference)
5. [Processing Pipeline](#5-processing-pipeline)
6. [Element Type Detection](#6-element-type-detection)
7. [Property Inheritance](#7-property-inheritance)
8. [Coordinate System](#8-coordinate-system)
9. [Rotation Model](#9-rotation-model)
10. [Element Conversion](#10-element-conversion)
11. [Symbol Registry and Naming](#11-symbol-registry-and-naming)
12. [Group-and-Rotate Emission](#12-group-and-rotate-emission)
13. [Output Format](#13-output-format)
14. [Report Sheets](#14-report-sheets)
15. [Configuration Reference](#15-configuration-reference)
16. [Constants Reference](#16-constants-reference)
17. [Known Limitations](#17-known-limitations)

---

## 1. Project Overview

The **HTM → PDIX Migration Tool** is a VBA macro running inside `Experion.xlsm` that
automates conversion of **Honeywell Experion DCS** operator displays into **PI Vision**
display format.

| Attribute      | Value                                                     |
|----------------|-----------------------------------------------------------|
| Input format   | Honeywell HTM screen file (CP1250 encoding)              |
| Output format  | PI Vision `.pdix` file (UTF-8 JSON)                      |
| Audit output   | `_Report.xlsx` with 4 tracking sheets                    |
| Platform       | Microsoft Excel + VBA (Windows)                          |
| Version        | 5.0 — recursive leaf-only + group-and-rotate             |

### What Changed from V4

V4.3 drew every element it encountered (containers and leaves alike) and used a flat
accumulation model with `Sub` procedures.  
V5.0 implements three fundamental upgrades:

1. **Leaf-only drawing** — containers are never drawn; only leaf nodes (no DIV children)
   produce PDIX symbols. This eliminates duplicate outlines from parent containers.

2. **Group-and-rotate** — rotation is handled by wrapping a subtree's symbols in a
   PDIX `group` symbol that carries the rotation angle, matching the legacy ProcessBook
   SDK model exactly.

3. **Full static type coverage** — polygon, roundrect, wedge, and statictext (with correct
   type name and fields) are all now supported.

---

## 2. System Requirements

| Requirement     | Detail                                                          |
|-----------------|-----------------------------------------------------------------|
| Microsoft Excel | 2016 or later (32-bit or 64-bit), macros enabled               |
| OS              | Windows (MSHTML COM required)                                   |
| COM Objects     | `ADODB.Stream`, `Scripting.Dictionary`, `htmlfile` (MSHTML)    |
| Host Workbook   | `Experion.xlsm` with sheets: Inputs, Screens, Styles, HDX      |

---

## 3. Architecture

### Source vs. Build Variants

The V5 logic exists once and is shipped in two interchangeable packagings of
the **same 91 procedures**. Both are generated from the same source files under
`src/` and behave identically — choose one to import.

| Layer            | Location                              | Files | Purpose                          |
|------------------|---------------------------------------|-------|----------------------------------|
| **Source**       | `src/MigrationTool_V5_FULL.bas` + `modConfig.bas` + `modInit_V4.bas` | 3 | The canonical V5 engine + companions |
| **Combined build** | `src/combined/MigrationToolV5_AllInOne.bas` | 1 | Single-module fusion — one *File → Import* |
| **Modular build**  | `src/modular/*.bas`                | 11 | One module per concern — for documenting/editing |

> ⚠️ Import **one** build only. The combined and modular builds define the same
> procedure names; loading both into one project causes name collisions.

### Combined Build (single module)

```
Experion.xlsm
└── MigrationToolV5_AllInOne   — engine + config + init, fused into one module
```

### Modular Build (11 modules)

```
Experion.xlsm
├── modV5Globals     — shared Public state + constants (all g_* and Const)
├── modV5Main        — RunMigration + 13-step pipeline
├── modV5FileIO      — HTM read (CP1250) + PDIX write (UTF-8)
├── modV5Dom         — PreParseBehaviors, MSHTML load, scale ratio
├── modV5Traversal   — TraverseNode, MergeProperties, EmitGroup
├── modV5Convert     — all ConvertXxxToSymbol leaf converters
├── modV5Pdix        — BuildPdix envelope builder
├── modV5Report      — TreeView / Mapping / Errors / Summary sheets
├── modV5Helpers     — coercion, JSON escape, colour / HDX / CSS parsing
├── modConfig        — configuration loader
└── modInit_V4       — output folder + Report workbook creation
```

In the modular build, the engine's module-level state was promoted from `Private`
to `Public` in `modV5Globals`, and every engine procedure was made `Public` so
calls resolve across module boundaries. The combined build keeps that state
module-`Private` because everything lives in one module.

The original 3-file source under `src/` (`MigrationTool_V5_FULL`, `modConfig`,
`modInit_V4`) remains importable on its own — it is the master from which both
builds are generated. **This document's section/procedure references map onto all
three packagings identically**, since the procedure set is the same.

### Data Flow

```
 HTM file (CP1250)
        │
        ▼
 ReadHtmFile()              ← ADODB.Stream, charset "Windows-1250"
        │
        ├──► PreParseBehaviors()    extracts id→type from BEHAVIOR: tokens
        │                           (must run before MSHTML strips them)
        ▼
 LoadHtmlDom()              ← CreateObject("htmlfile")
        │
        ▼
 ParseScreenDom()           ← reads canvas width, height, background-color
 CalculateScaleRatio()      ← scale = min(PIV_MAX_WIDTH/htmW, PIV_MAX_HEIGHT/htmH)
        │
        ▼
 TraverseFromPage()         ← starts recursion at id="Page"
        │
  TraverseNode()            ← Function As Collection (returns symbol names)
        │
        ├─ CONTAINER (has DIV children)
        │    recurse each child with rotation reset to 0
        │    if node has nonzero rotation → EmitGroup(names, angle)
        │    return names (or [groupName])
        │
        └─ LEAF (no DIV children)
             ConvertLeaf()  ← dispatches by element type
                │
                ├── ConvertLineToSymbol()
                ├── ConvertRectToSymbol()
                ├── ConvertOvalToSymbol()
                ├── ConvertPolygonToSymbol()
                ├── ConvertTextToSymbol()
                └── ConvertValueToSymbol()  (placeholder — live data deferred)
                │
                g_arrSymbols[]  ← JSON fragment accumulator
        │
        ▼
 WritePdixFile()            ← BuildPdix() + WriteUtf8()
 Flush*Sheet() x4           ← bulk-write tracking buffers to Report
```

---

## 4. Module Reference

> **Packaging note.** The procedures below are the canonical V5 engine. In the
> **combined** build they all live in `MigrationToolV5_AllInOne`; in the
> **modular** build they are distributed across the `modV5*` modules (see the
> map in Section 3). The procedure *signatures and behaviour are identical* in
> every packaging — only the file they reside in differs. Where this section
> says "Private", that is the original single-module scope; in the modular build
> these are promoted to `Public` so they can be called across modules.

### 4.1 Engine Procedures (MigrationTool_V5_FULL / MigrationToolV5_AllInOne / modV5* set)

#### Public Interface

| Procedure      | Description                                |
|----------------|--------------------------------------------|
| `RunMigration()` | Single public entry point. 13-step pipeline. |

#### Key Procedures (single-module scope shown; `Public` in the modular build)

| Procedure                   | Role        | Description                                                                         |
|-----------------------------|-------------|-------------------------------------------------------------------------------------|
| `PreParseBehaviors()`       | DOM prep    | Linear scan of raw HTML for `BEHAVIOR:url(#...#TYPE)` before MSHTML strips them    |
| `LoadHtmlDom()`             | DOM prep    | `CreateObject("htmlfile")` — in-process MSHTML parser                              |
| `ParseScreenDom()`          | DOM prep    | Reads `width`, `height`, `background-color` from `id="Background"` or `id="Page"` |
| `CalculateScaleRatio()`     | DOM prep    | Computes uniform scale; sets `g_dblScaleRatio`, `g_dblCanvasW`, `g_dblCanvasH`    |
| `TraverseFromPage()`        | Traversal   | Roots the recursion; initialises `dictRoot` with canvas `abs_width`/`abs_height`  |
| `TraverseNode()`            | Traversal   | Recursive walker; returns `Collection` of PDIX symbol names from its subtree       |
| `ReadOwnProperties()`       | Parsing     | Reads `id`, inline `style`, `hdxproperties` from one DOM node into a property dict |
| `MergeProperties()`         | Inheritance | Overlays child values onto a copy of the parent dict; resolves `%` coordinates     |
| `DetectElementType()`       | Detection   | 4-stage pipeline: PreParse dict → inline BEHAVIOR → id prefix → point token count  |
| `ConvertLeaf()`             | Conversion  | Dispatches to type converter; returns symbol name or `""` on skip/error            |
| `ConvertLineToSymbol()`     | Conversion  | Line / polyline: point transform, bounding box, JSON                               |
| `ConvertRectToSymbol()`     | Conversion  | Rectangle: coordinate transform, fill/stroke, JSON                                 |
| `ConvertOvalToSymbol()`     | Conversion  | Delegates to rect converter; replaces type with `"ellipse"`                        |
| `ConvertPolygonToSymbol()`  | Conversion  | Polygon: normalised 0–100 points scaled to element bbox then to PIV               |
| `ConvertTextToSymbol()`     | Conversion  | Static text: `"statictext"` type, correct JSON fields, glyph colour from CSS      |
| `ConvertValueToSymbol()`    | Conversion  | Placeholder — emits statictext; live data deferred                                 |
| `EmitGroup()`               | Grouping    | Wraps a set of symbols in a PDIX `group`; computes union bounding box              |
| `NextSymbolName()`          | Naming      | Returns next `"SymbolN"` and increments `g_lngNameCtr`                             |
| `RegisterSymbol()`          | Registry    | Stores PIV bbox in `g_dictSymL/T/W/H` for later group union computation            |
| `NormalizeRotation()`       | Rotation    | DCS angle → PIV angle (`360 − raw`); treats HDX `−1` sentinel as 0               |
| `CloneDict()`               | Utility     | Shallow copy of a `Scripting.Dictionary` (TextCompare)                             |
| `NewPropDict()`             | Utility     | Returns a fresh property dictionary with all keys initialised to defaults          |
| `BuildPdix()`               | Output      | Joins symbol JSON fragments into the complete PDIX envelope                        |
| `WritePdixFile()`           | Output      | Calls `BuildPdix()` then `WriteUtf8()`                                             |
| `WriteUtf8()`               | Output      | ADODB.Stream write: UTF-8, no BOM (skip first 3 bytes)                            |
| `FlushTreeViewSheet()`      | Reporting   | Bulk-writes 2D `g_arrTreeRows` buffer to Report sheet                              |
| `FlushMappingSheet()`       | Reporting   | Bulk-writes `g_arrMapRows` buffer                                                  |
| `FlushErrorsSheet()`        | Reporting   | Bulk-writes `g_arrErrRows` buffer                                                  |
| `WriteSummarySheet()`       | Reporting   | Aggregate counters + config metadata                                               |

#### Module-Level State

| Variable              | Type         | Description                                                    |
|-----------------------|--------------|----------------------------------------------------------------|
| `g_dblScaleRatio`     | Double       | Uniform HTM→PIV scale multiplier                               |
| `g_dblCanvasW`        | Double       | DCS canvas width (pixels, from `id="Background"`)              |
| `g_dblCanvasH`        | Double       | DCS canvas height (pixels)                                     |
| `g_dictBehaviors`     | Dictionary   | `lcase(id)` → element type (from PreParseBehaviors)            |
| `g_arrSymbols()`      | String array | PDIX symbol JSON fragment accumulator                          |
| `g_lngSymIdx`         | Long         | Next free index in `g_arrSymbols`                              |
| `g_lngNameCtr`        | Long         | Symbol name counter (`Symbol0` = background)                   |
| `g_dictSymL/T/W/H`   | Dictionary   | Per-name PIV bounding box (Left/Top/Width/Height)              |
| `g_strCurName`        | String       | Name assigned to the current ConvertXxx call                   |
| `g_dblLastL/T/W/H`   | Double       | PIV bbox of last emitted symbol (set by every ConvertXxx)      |
| `g_arrTreeRows()`     | Variant 2D   | TreeView sheet buffer (17 columns per row)                     |
| `g_arrMapRows()`      | Variant 2D   | Mapping sheet buffer (9 columns per row)                       |
| `g_arrErrRows()`      | Variant 2D   | Errors sheet buffer (9 columns per row)                        |
| `g_lngStat*`          | Long ×7      | Counters: Nodes, Containers, Leaves, Migrated, Unsupported, Skipped, Errors |

---

### 4.2 modConfig

Reads all migration parameters from the host workbook's sheets.  
See `Doc_V4_EN.md` section 4.2 — the module is unchanged from V4.

---

### 4.3 modInit_V4

Output folder and Report workbook lifecycle management.  
See `Doc_V4_EN.md` section 4.3 — the module is unchanged from V4.

---

## 5. Processing Pipeline

`RunMigration()` executes **13 sequential steps**:

| Step | Procedure                 | Description                                                           |
|------|---------------------------|-----------------------------------------------------------------------|
| 0    | `InitGlobal`              | Save Excel settings; start timer                                      |
| 0b   | `LoadConfig`              | Read Inputs / Screens / Styles / HDX sheets                           |
| 1    | `PromptForHtmFile`        | File-open dialog filtered to `*.htm`                                  |
| 2    | `InitScreen`              | Create `Output_Migration_YYYY-MM-DD\` folder; create Report workbook  |
| 3    | `ReadHtmFile`             | Read HTM as CP1250 via ADODB.Stream (fallback: FSO)                  |
| 4    | `PreParseBehaviors`       | Regex-free linear scan for `BEHAVIOR:` tokens → `g_dictBehaviors`    |
| 5    | `LoadHtmlDom`             | Build MSHTML DOM (`CreateObject("htmlfile")`)                         |
| 6    | `ParseScreenDom` + `CalculateScaleRatio` | Canvas dimensions + uniform scale                  |
| 7    | Buffer allocation         | `ReDim g_arrSymbols(8191)`, `g_arrTreeRows(16383,16)`, etc.          |
| 8    | `TraverseFromPage`        | Recursive DOM walk + conversion                                        |
| 9    | `WritePdixFile`           | Assemble PDIX JSON; write UTF-8 file                                  |
| 10   | `Flush*Sheet` ×4          | Bulk-write tracking buffers to Report workbook                        |
| 11   | DOM release               | `Set objDoc = Nothing`                                                |
| 12   | `FinalizeReport`          | `SaveAs` Report.xlsx; close it                                        |
| 13   | `CleanupGlobal`           | Restore Excel settings; show result `MsgBox`                          |

---

## 6. Element Type Detection

`DetectElementType()` uses a **4-stage pipeline**:

| Stage | Method                         | Trigger                                  | Example                          |
|-------|--------------------------------|------------------------------------------|----------------------------------|
| 1     | `g_dictBehaviors` lookup       | `id` found in PreParse dict              | `BEHAVIOR:#sha#rect)` → `"rect"` |
| 2     | Inline `BEHAVIOR:` scan        | `BEHAVIOR:` survives in style attribute  | Rarely; MSHTML usually strips    |
| 3     | `id` prefix heuristic          | `id` starts with known prefix            | `"polyline_02"` → `"polyline"`   |
| 4     | Point-token count fallback     | `hdxproperties` contains `points:`      | 4 tokens → `"line"`, ≥6 → `"polyline"` |

### Recognized Type Strings

| Constant          | Value          | PDIX SymbolType            |
|-------------------|----------------|----------------------------|
| `TYPE_LINE`       | `"line"`       | `"line"`                   |
| `TYPE_POLYLINE`   | `"polyline"`   | `"polyline"`               |
| `TYPE_RECT`       | `"rect"`       | `"rectangle"`              |
| `TYPE_OVAL`       | `"oval"`       | `"ellipse"`                |
| `TYPE_TEXT`       | `"text"`       | `"statictext"`             |
| `TYPE_VALUE`      | `"value"`      | `"statictext"` (placeholder) |
| `TYPE_POLYGON`    | `"polygon"`    | `"polygon"`                |
| `TYPE_ROUNDRECT`  | `"roundrect"`  | `"rectangle"`              |
| `TYPE_WEDGE`      | `"wedge"`      | `"polygon"` (approximated) |
| `TYPE_UNKNOWN`    | `""`           | — (UNSUPPORTED)            |

---

## 7. Property Inheritance

`MergeProperties(dictParent, dictOwn)` returns a new `dictRes` by copying `dictParent`
and overlaying `dictOwn` values. Different properties follow different rules:

| Property                                | Rule              | Detail                                                        |
|-----------------------------------------|-------------------|---------------------------------------------------------------|
| `abs_left`, `abs_top`                   | Accumulate        | `abs_left = parent.abs_left + own.left` (resolved to px)     |
| `abs_width`, `abs_height`              | Replace           | Child's own size replaces parent                              |
| `offset_left`, `offset_top`            | Accumulate        | Used directly by line converters as raw DCS coordinate offset |
| `rotation`                              | Own (no inherit)  | Each node owns its rotation; does NOT accumulate             |
| `linecolor`, `fillcolor`               | Cascade           | Child overrides parent only if non-empty                     |
| `linewidth`                             | Cascade           | Child overrides parent only if non-zero                      |
| `fontsize`, `fontcolor`                | Cascade           | Child overrides parent if non-zero / non-empty               |
| `left`, `top`, `width`, `height`       | Own               | Child overrides parent if non-zero                            |
| `id`, `type`, `text`, `points`, `pointtypes` | Own        | Child overrides parent if non-empty                          |

### Percent Coordinate Resolution

When a CSS property is `%`-valued, `MergeProperties` resolves it against the parent's
`abs_width` or `abs_height`:

```
abs_left = parent.abs_left + (own.left_pct / 100) * parent.abs_width
abs_top  = parent.abs_top  + (own.top_pct  / 100) * parent.abs_height
abs_width  = (own.width_pct  / 100) * parent.abs_width
abs_height = (own.height_pct / 100) * parent.abs_height
```

---

## 8. Coordinate System

### DCS (HTM) Space

- Origin: top-left of `id="Background"` element
- Units: pixels
- Typical canvas: FCC3112 = 1704 × 976 px

### PIV (PDIX) Space

- Origin: `(PIV_LEFT=11.34, PIV_TOP=61.23)` in PI Vision display units
- Canvas: `PIV_MAX_WIDTH=1667.68`, `PIV_MAX_HEIGHT=708.66`

### Conversion Formula

```
scaleRatio = Min(PIV_MAX_WIDTH / canvasW_px, PIV_MAX_HEIGHT / canvasH_px)

PIV_X = PIV_LEFT + abs_left_px * scaleRatio
PIV_Y = PIV_TOP  + abs_top_px  * scaleRatio
PIV_W = abs_width_px  * scaleRatio
PIV_H = abs_height_px * scaleRatio
```

`FmtDbl(d)` formats doubles with a period decimal separator (prevents Slovak/Czech
locale from writing commas into JSON).

---

## 9. Rotation Model

### DCS → PIV Mapping

PI Vision rotates clockwise; the legacy ProcessBook SDK rotated counter-clockwise.

```
PIV_rotation = 360 − DCS_rotation        (both in degrees)
```

Special cases:
- HDX `rotation: -1` is the "not set" sentinel → treated as 0 (no rotation)
- `NormalizeRotation` also reduces modulo 360 and returns 0 for exact multiples

### Group-and-Rotate Rule (ported from legacy `read_html`)

```
TraverseNode(container, dictParent):
    dictChildIn = clone(dictMerged)
    dictChildIn("rotation") = 0              ← reset rotation for children

    For each DIV child:
        colSub = TraverseNode(child, dictChildIn)
        add all colSub names to colNames

    dblRot = NormalizeRotation(dictMerged("rotation"))

    If dblRot <> 0 And colNames.Count >= 1:
        groupName = EmitGroup(colNames, dblRot, ...)
        return Collection([groupName])
    Else:
        return colNames                      ← pass names up unchanged
```

**Leaf rotation** — a leaf node's own nonzero rotation is applied directly to its
symbol's `Rotation` field; no group is created.

**Why groups:** A PDIX `group` symbol has a `Children` array (symbol names) and its own
`Rotation` field. Rotating the group rotates all children around the group's bounding
box centre. This is the exact PI Vision equivalent of `dispScreen.SelectedSymbols.Group`
+ `compos.Rotation` in the ProcessBook SDK.

---

## 10. Element Conversion

All converter functions share the same contract:

- **Input:** `dictMerged` — the fully merged/resolved property dictionary
- **Output:** writes JSON fragment into `g_arrSymbols(g_lngSymIdx)`; increments `g_lngSymIdx`
- **Side effects:** sets `g_dblLastL/T/W/H` (PIV bbox); calls `RegisterSymbol(g_strCurName, ...)`
- **Name:** reads `g_strCurName` (pre-assigned by `ConvertLeaf` via `NextSymbolName()`)
- **Returns:** nothing (all state via module globals)

### 10.1 Line / Polyline (`ConvertLineToSymbol`)

1. Reads `points` from `hdxproperties` — space-separated DCS pixel coordinates
2. Each point: `PIV_X = PIV_LEFT + (offset_left + px) * scale`
3. Bounding box from point extents + perpendicular margin:
   `margin = LINE_PERP_BASE + (strokeWidth − 1) * LINE_PERP_INC`
4. 4 tokens → `"line"` with `Points:[{X,Y},{X,Y}]` (absolute PIV coords)
5. 6+ tokens → `"polyline"` with `Points:"x1,y1 x2,y2 ..."` (relative to bbox)

### 10.2 Rectangle (`ConvertRectToSymbol`)

- `abs_left/top/width/height` → PIV coords
- Zero-size → skip (returns `""`)
- Outputs `"rectangle"` with `Fill`, `Stroke`, `StrokeWidth`, `Rotation`

### 10.3 Oval / Ellipse (`ConvertOvalToSymbol`)

Delegates to `ConvertRectToSymbol`; replaces `"rectangle"` with `"ellipse"` in JSON.

### 10.4 Polygon (`ConvertPolygonToSymbol`)

1. Reads `points` from `hdxproperties` — space-separated floats in 0–100 normalised space
2. Converts to absolute DCS pixels: `px = abs_left + (norm/100) * abs_width`
3. Then to PIV: `PIV_X = PIV_LEFT + px * scale`
4. Outputs `"polygon"` with `Fill`, `Stroke`, `StrokeWidth`, `Rotation`
5. Closed shape (Fill applies); wedge is approximated as polygon after stripping
   the degenerate second `m` path segment

### 10.5 Roundrect

`Case "roundrect"` in `ConvertLeaf` → delegates to `ConvertRectToSymbol`.
PDIX has no rounded-rectangle primitive; plain `"rectangle"` is the closest equivalent.

### 10.6 Static Text (`ConvertTextToSymbol`)

- Text content from `objNode.innerText`; JSON-escaped (`\`, `"`, CRLF, tab)
- Auto-size: width → 50 default, height → 16 default if zero
- Font size: `ParseStyleFontSize()` from CSS `font-size:` (pt: direct; px: × 0.75)
- Glyph colour (`Fill`): CSS `color:` via `ParseStyleColorBoundary()` → HDX `linecolor` → black
- Background (`Stroke`): element `fillcolor` if set; else `TRANSPARENT_FILL`
- JSON fields required by PI Vision:
  ```json
  {
    "SymbolType": "statictext",
    "Configuration": {
      "Left": ..., "Top": ..., "Width": ..., "Height": ...,
      "StaticText": "label text",
      "FontSize": 8,
      "UseIntegerFontSize": false,
      "Align": true,
      "SetTextFromLink": false,
      "LinkURL": "",
      "NewTab": null,
      "Fill": "rgba(0,0,0,1)",
      "Stroke": "rgba(255,255,255,0)",
      "Rotation": 0.0
    }
  }
  ```

### 10.7 Color Normalization (`NormalizeColorToRgba`)

| Input            | Output                  |
|------------------|-------------------------|
| `rgba(r,g,b,a)`  | Pass-through            |
| `rgb(r,g,b)`     | `rgba(r,g,b,1)`         |
| `#RRGGBB`        | `rgba(R,G,B,1)`         |
| `#RGB`           | Expand then convert     |
| Named color      | Lookup table (12 entries)|
| `transparent`/`""` | `""` → caller picks default |

`ParseStyleColorBoundary(strStyle, strProp)` — boundary-safe parse: only matches
`"color:"` when preceded by `;`, space, or tab, preventing false matches inside
`"background-color:"`.

---

## 11. Symbol Registry and Naming

### Sequential Naming

All PDIX symbols are named `Symbol0`, `Symbol1`, `Symbol2`, …

- `Symbol0` is always the background rectangle (emitted by `WritePdixFile` before traversal)
- `NextSymbolName()` increments `g_lngNameCtr` and returns the next name
- `ConvertLeaf()` calls `NextSymbolName()` and stores the result in `g_strCurName`
  before dispatching to the converter
- All `ConvertXxxToSymbol()` functions read `g_strCurName` to bake the name into JSON

### Bounding Box Registry

After every successful symbol emission (leaf or group), `RegisterSymbol()` stores the
PIV-space bounding box:

```
g_dictSymL(name) = PIV_left
g_dictSymT(name) = PIV_top
g_dictSymW(name) = PIV_width
g_dictSymH(name) = PIV_height
```

This registry is the sole source of geometry for `EmitGroup()` when computing the
union bounding box of a group's children.

---

## 12. Group-and-Rotate Emission

`EmitGroup(colNames, dblRot, dictMerged, strTagName)`:

1. Iterates `colNames`; for each name looks up `g_dictSymL/T/W/H`
2. Computes union bounding box (min/max of all children's PIV boxes)
3. Assigns the next symbol name via `NextSymbolName()`
4. Emits:
   ```json
   {
     "Name": "SymbolN",
     "SymbolType": "group",
     "Configuration": {
       "Left": L,
       "Top": T,
       "Width": W,
       "Height": H,
       "HideThumbnail": true,
       "Fill": "rgba(0,0,0,0)",
       "Rotation": R,
       "Children": ["Symbol3", "Symbol4", ...]
     }
   }
   ```
5. Calls `RegisterSymbol()` with the group's union box
6. Returns the group's name so `TraverseNode` can pass it up

---

## 13. Output Format

### PDIX Top-Level Structure

```json
{
  "DatabaseID": "",
  "Identities": [],
  "Labels": [],
  "Display": {
    "Symbols": [ <Symbol0>, <Symbol1>, ... ],
    "Id": "",
    "Name": "<screen description>",
    "DisplayProperties": { "BackgroundColor": "rgba(...,1)" },
    "ProductVersion": "4.1.0.1"
  },
  "Symbols": null,
  "COG": null,
  "StorageTypeId": 0,
  "ParentId": 4411,
  "Attachments": []
}
```

**Note:** `"Symbols":null` at root level is a PI Vision metadata field (symbol
reference catalogue, not the display's symbol list). It is emitted AFTER the
`Display` object closes. The array `Display.Symbols` is the actual symbol list.

### Symbol0 — Background Rectangle

Always present; covers the full PIV canvas:

```json
{
  "Name": "Symbol0",
  "SymbolType": "rectangle",
  "Configuration": {
    "Left": 11.34, "Top": 61.23,
    "Width": 1667.68, "Height": 708.66,
    "Fill": "rgba(192,192,192,1)",
    "Stroke": "rgba(0,0,0,0)",
    "StrokeWidth": 0,
    "Rotation": 0.0
  }
}
```

---

## 14. Report Sheets

### Summary Sheet

Run metadata and aggregate counters written by `WriteSummarySheet()`.

### Mapping Sheet (9 columns)

Every processed element. Written in batch by `FlushMappingSheet()`.

| Col | Header       | Description                                         |
|-----|--------------|-----------------------------------------------------|
| A   | `HTM_ID`     | Element `id` attribute                              |
| B   | `Type`       | Detected element type                               |
| C   | `Role`       | `LEAF` or `CONTAINER`                              |
| D   | `Status`     | `MIGRATED / UNSUPPORTED / SKIPPED / ERROR / CONTAINER` |
| E   | `PDIX_Symbol`| Assigned symbol name (e.g. `Symbol42`)              |
| F   | `DCS_Tag`    | PI tag from `hdxproperties` (with PI prefix)       |
| G   | `Source_L`   | Absolute left in DCS pixels                        |
| H   | `Source_T`   | Absolute top in DCS pixels                         |
| I   | `Notes`      | Skip/error reason                                   |

### Errors Sheet

Filtered subset of Mapping containing only `ERROR`, `UNSUPPORTED`, `SKIPPED` rows.
Same 9 columns.

### TreeView Sheet (17 columns)

Full DOM hierarchy with merged property values at each node.

| Col | Header      | Description                                      |
|-----|-------------|--------------------------------------------------|
| A   | `Depth`     | DOM nesting depth (0 = Page element)            |
| B   | `ID`        | Element `id` attribute                          |
| C   | `TagName`   | HTML tag name                                   |
| D   | `Type`      | Detected element type                           |
| E   | `Role`      | `LEAF` or `CONTAINER`                          |
| F   | `AbsLeft`   | Resolved absolute left (DCS px)                |
| G   | `AbsTop`    | Resolved absolute top (DCS px)                 |
| H   | `AbsWidth`  | Resolved absolute width (DCS px)               |
| I   | `AbsHeight` | Resolved absolute height (DCS px)              |
| J   | `Left`      | Own `left` raw value                           |
| K   | `Top`       | Own `top` raw value                            |
| L   | `Rotation`  | Own rotation (degrees; −1 = unset)             |
| M   | `LineColor` | Merged stroke color                            |
| N   | `FillColor` | Merged fill color                              |
| O   | `LineWidth` | Merged line width                              |
| P   | `Status`    | Conversion status                              |
| Q   | `Notes`     | Error or skip reason                           |

### Status Codes

| Code          | Meaning                                                        |
|---------------|----------------------------------------------------------------|
| `MIGRATED`    | Symbol written to PDIX                                        |
| `CONTAINER`   | Interior node; passes properties to children; not drawn       |
| `UNSUPPORTED` | Element type not handled by any converter                     |
| `SKIPPED`     | Converter returned `""` (zero size, empty text, etc.)        |
| `ERROR`       | VBA runtime error caught during conversion                    |

---

## 15. Configuration Reference

All parameters read from the **Inputs** sheet of `Experion.xlsm` by `modConfig.LoadConfig()`.

| Sheet Key               | Variable              | Default      | Description                              |
|-------------------------|-----------------------|--------------|------------------------------------------|
| `font size conv`        | `g_dblFontSizeConv`   | `0.386`      | HTM pt → PIV font size scale             |
| `font size conv new line`| `g_dblFontSizeNewLine`| `4.1`        | Extra height per wrapped text line       |
| `value space ratio`     | `g_dblValueSpaceRatio`| `1.8888`     | Width multiplier for value elements      |
| `pi prefix`             | `g_strPIPrefix`       | `\\spi_vds\` | PI server UNC prefix                     |
| `unit prefix`           | `g_strUnitPrefixSK`   | `SFCC`       | Slovak unit prefix for tag names         |
| `unit prefix en`        | `g_strUnitPrefixEN`   | `BFCCU`      | English unit prefix                      |
| `line color def`        | `g_strDefaultLineColor`| `#000000`   | Fallback stroke color                    |
| `oplolm`                | `g_dblOpLoDefault`    | `-6.9`       | Default operator low limit               |
| `ophilm`                | `g_dblOpHiDefault`    | `106.9`      | Default operator high limit              |
| `bar rng hi`            | `g_dblBarRngHiDefault`| `100`        | Default bar range high                   |
| `bar rng lo`            | `g_dblBarRngLoDefault`| `0`          | Default bar range low                    |

---

## 16. Constants Reference

### PI Vision Canvas

| Constant         | Value      | Description                                |
|------------------|------------|--------------------------------------------|
| `PIV_LEFT`       | `11.34`    | Canvas left margin (PIV units)            |
| `PIV_TOP`        | `61.23`    | Canvas top margin (PIV units)             |
| `PIV_MAX_WIDTH`  | `1667.68`  | PI Vision display width (PIV units)       |
| `PIV_MAX_HEIGHT` | `708.66`   | PI Vision display height (PIV units)      |
| `PIV_PARENT_ID`  | `4411`     | Parent folder ID in PI Vision             |

### Line Bounding Box

| Constant          | Value  | Description                                       |
|-------------------|--------|---------------------------------------------------|
| `LINE_PERP_BASE`  | `1.89` | Base perpendicular margin for strokeWidth = 1    |
| `LINE_PERP_INC`   | `0.38` | Additional margin per strokeWidth unit above 1   |
| `LINE_ALONG_BASE` | `0.76` | Along-axis margin                                |
| `LINE_MIN_BOX`    | `0.5`  | Minimum bounding box dimension                   |

### Default Colors

| Constant             | Value                  | Used when                                 |
|----------------------|------------------------|-------------------------------------------|
| `DEFAULT_BG_COLOR`   | `#c0c0c0`              | Canvas background not found in HTM       |
| `DEFAULT_LINE_COLOR` | `rgba(0,0,0,1)`        | Stroke not specified                      |
| `TRANSPARENT_FILL`   | `rgba(255,255,255,0)`  | Fill not specified                        |

---

## 17. Known Limitations

| Issue                       | Detail                                                                      |
|-----------------------------|-----------------------------------------------------------------------------|
| **Live data (value)**       | `value` elements emit a statictext placeholder; DataSources not populated  |
| **Vertical gauge**          | Not implemented; logged as UNSUPPORTED                                      |
| **Multistate**              | `ondatachange` VBScript colour bindings not converted to PDIX Multistates  |
| **Wedge approximation**     | Complex bezier arc approximated as polygon; shape is close but not exact   |
| **Font size accuracy**      | `g_dblFontSizeConv = 0.386` scale; may drift from reference for large text |
| **MSHTML (32-bit COM)**     | Behaviour may differ on 64-bit Excel; test COM interop if issues appear    |
| **Single-file mode**        | One HTM per run; no batch loop                                              |
| **CP1250 fallback**         | If ADODB.Stream fails, FSO reads with system locale — may misread accented characters |
| **Image element**           | Not in scope; header images are skipped                                     |

---

*End of Documentation — HTM → PDIX Migration Tool v5.0*

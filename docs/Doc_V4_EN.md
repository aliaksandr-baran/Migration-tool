# HTM → PDIX Migration Tool — Version 4 Technical Documentation

**Version:** 4.3 (sheets-in-self)  
**Platform:** Microsoft Excel / VBA  
**Date:** 2026-05-19  
**Status:** 🔒 Preserved baseline — superseded by V5

> **This documents the V4.3 baseline**, which is retained unchanged in
> `src/MigrationTool_V4_FULL.bas` as a smoke-tested reference (481 symbols:
> rect / line / polyline / text / ellipse only). It draws every element it
> encounters and has no `%`-coordinate resolution, polygon/roundrect/wedge
> support, rotation, or the `statictext` type fix.
>
> **For current work use V5** — see [`Doc_V5_EN.md`](Doc_V5_EN.md). V5 adds
> leaf-only drawing, group-and-rotate, full static type coverage, and ships in
> two build variants (combined / modular). Do not modify V4.

---

## Table of Contents

1. [Project Overview](#1-project-overview)
2. [System Requirements](#2-system-requirements)
3. [Architecture](#3-architecture)
4. [Module Reference](#4-module-reference)
5. [Processing Pipeline](#5-processing-pipeline)
6. [Element Type Detection](#6-element-type-detection)
7. [Property Inheritance](#7-property-inheritance)
8. [Element Conversion](#8-element-conversion)
9. [Configuration Reference](#9-configuration-reference)
10. [Output Files](#10-output-files)
11. [Status Codes](#11-status-codes)
12. [Constants Reference](#12-constants-reference)
13. [Known Limitations](#13-known-limitations)

---

## 1. Project Overview

The **HTM → PDIX Migration Tool** is a VBA macro embedded in `Experion.xlsm` that automates the conversion of **Honeywell Experion DCS** process-control operator displays into **PI Vision** display format.

| Attribute      | Value                                           |
|----------------|-------------------------------------------------|
| Input format   | Honeywell HTM screen file (CP1250 encoding)    |
| Output format  | PI Vision `.pdix` file (UTF-8 JSON)            |
| Audit output   | `_Report.xlsx` with 4 tracking sheets          |
| Platform       | Microsoft Excel + VBA (Windows)                |
| Version        | 4.3 — configuration sheets live inside the host workbook |

### Background and Motivation

Honeywell Experion DCS stores operator displays as HTML-like `.htm` files with proprietary CSS extensions: `BEHAVIOR:` tokens for element type and `hdxproperties` attributes for graphical properties. PI Vision expects `.pdix` files — a JSON-based format with its own coordinate system and symbol schema. Manual conversion is impractical for industrial installations with dozens to hundreds of screens; a single screen can contain thousands of graphical elements.

---

## 2. System Requirements

| Requirement              | Detail                                                  |
|--------------------------|---------------------------------------------------------|
| Microsoft Excel          | 2013 or later (32-bit or 64-bit), VBA macros enabled   |
| Operating System         | Windows (MSHTML COM component required)                |
| COM Objects              | `ADODB.Stream`, `Scripting.Dictionary`, `Scripting.FileSystemObject` |
| MSHTML                   | `htmlfile` COM class (Internet Explorer engine)        |
| Host Workbook            | `Experion.xlsm` with sheets: **Inputs**, **Screens**, **Styles**, **HDX** |

---

## 3. Architecture

The tool is structured as three VBA modules inside `Experion.xlsm`:

```
Experion.xlsm
├── MigrationTool_V4_FULL   — main conversion engine
├── modConfig               — configuration loader
└── modInit_V4              — initialization & output management
```

### Data Flow Diagram

```
 HTM file (CP1250 encoded)
         │
         ▼
  ReadHtmFile()          ← ADODB.Stream with Windows-1250 charset
         │
         ├──► PreParseBehaviors()    ← scans raw HTML for BEHAVIOR: tokens
         │                              builds g_dictBehaviors (id → type)
         ▼
  LoadHtmlDom()          ← creates MSHTML COM "htmlfile" object
         │
         ▼
  ParseScreenDom()       ← reads canvas width, height, background-color
  CalculateScaleRatio()  ← uniform HTM→PIV scale = min(W_ratio, H_ratio)
         │
         ▼
  TraverseFromPage()     ← starts recursive walk at id="Page"
         │
    TraverseNode()       ← recursive; leaf vs container decision
         │
    ┌────┴────────────────────────────────────┐
    ▼                                         ▼
 CONTAINER                                  LEAF
 (has DIV children)                   (no DIV children)
 → inherit properties                       │
 → recurse into children              ConvertLeaf()
                                            │
                        ┌───────────────────┼─────────────────────┐
                        ▼                   ▼                     ▼
               ConvertLineToSymbol()  ConvertRectToSymbol()  ConvertTextToSymbol()
               ConvertOvalToSymbol()
                        │
                        ▼
               g_arrSymbols[]  ← JSON fragment accumulator
                        │
                        ▼
               BuildPdix()     ← assemble complete PDIX JSON
               WritePdixFile() ← write UTF-8, no BOM
                        │
                        ▼
               Report.xlsx: Summary / Errors / Mapping / TreeView
```

---

## 4. Module Reference

### 4.1 MigrationTool_V4_FULL

**Role:** Conversion engine. Orchestrates the full 13-step pipeline from HTM file selection to PDIX output.

#### Public Interface

| Procedure       | Description                                     |
|-----------------|-------------------------------------------------|
| `RunMigration()` | Single public entry point. Calls all sub-steps. |

#### Key Private Procedures

| Procedure                  | Section       | Description                                                              |
|----------------------------|---------------|--------------------------------------------------------------------------|
| `PreParseBehaviors()`      | DOM parsing   | Linear scan of raw HTML; extracts `id → type` from `BEHAVIOR:` tokens before MSHTML strips them |
| `LoadHtmlDom()`            | DOM parsing   | Creates MSHTML `htmlfile` COM object; writes and closes HTML            |
| `ParseScreenDom()`         | DOM parsing   | Reads `width`, `height`, `background-color` from `id="Background"` or `id="Page"` |
| `CalculateScaleRatio()`    | DOM parsing   | `scale = min(PIV_MAX_WIDTH/htmW, PIV_MAX_HEIGHT/htmH)`                  |
| `TraverseFromPage()`       | Traversal     | Entry point for recursion; sets `g_lngTotalDivs` for status-bar progress |
| `TraverseNode()`           | Traversal     | Recursive walker: reads own props, merges with parent, logs to TreeView, dispatches leaf/container |
| `MergeProperties()`        | Inheritance   | Copies parent dict into child dict; overlays child's own values; accumulates offsets and rotation |
| `ReadOwnProperties()`      | Parsing       | Extracts `id`, inline `style`, `hdxproperties` from a single DOM node  |
| `DetectElementType()`      | Type detection| 4-stage pipeline: PreParse dict → inline BEHAVIOR → id prefix → point-token count |
| `ConvertLeaf()`            | Conversion    | Dispatches to type-specific converter; logs MIGRATED / UNSUPPORTED / SKIPPED / ERROR |
| `ConvertLineToSymbol()`    | Conversion    | Line and polyline: point transform, bounding box, JSON assembly         |
| `ConvertRectToSymbol()`    | Conversion    | Rectangle: coordinate transform, fill/stroke, JSON assembly             |
| `ConvertOvalToSymbol()`    | Conversion    | Delegates to rect converter; replaces `"rectangle"` with `"ellipse"`   |
| `ConvertTextToSymbol()`    | Conversion    | Text/value: geometry + `innerText` extraction + JSON-escape             |
| `BuildPdix()`              | Output        | Joins all symbol JSON fragments into the complete PDIX envelope         |
| `WritePdixFile()`          | Output        | Assembles final JSON and calls `WriteUtf8()`                            |
| `WriteUtf8()`              | Output        | ADODB.Stream write: UTF-8 encoding, BOM stripped (skip first 3 bytes)  |
| `FlushTreeViewSheet()`     | Reporting     | Bulk array write of the 2D TreeView buffer to the Report sheet          |
| `FlushMappingSheet()`      | Reporting     | Bulk array write of the Mapping buffer                                  |
| `FlushErrorsSheet()`       | Reporting     | Bulk array write of the Errors buffer                                   |
| `WriteSummarySheet()`      | Reporting     | Writes aggregate counters, config metadata, migration rate              |

#### Module-Level State Variables

| Variable              | Type           | Description                                             |
|-----------------------|----------------|---------------------------------------------------------|
| `g_dblScaleRatio`     | Double         | Uniform HTM-to-PDIX coordinate multiplier              |
| `g_dictBehaviors`     | Dictionary     | `lcase(id)` → element type string (from PreParse)      |
| `g_arrSymbols()`      | String array   | Accumulated PDIX symbol JSON fragments                 |
| `g_lngSymIdx`         | Long           | Next free index in `g_arrSymbols`                      |
| `g_arrTreeRows()`     | Variant 2D     | TreeView sheet buffer (17 columns per row)             |
| `g_arrMapRows()`      | Variant 2D     | Mapping sheet buffer (9 columns per row)               |
| `g_arrErrRows()`      | Variant 2D     | Errors sheet buffer (9 columns per row)                |
| `g_lngStatNodes`      | Long           | Total DOM nodes traversed                              |
| `g_lngStatContainers` | Long           | Container nodes (have DIV children)                    |
| `g_lngStatLeaves`     | Long           | Leaf nodes (no DIV children)                           |
| `g_lngStatMigrated`   | Long           | Successfully converted leaves                          |
| `g_lngStatUnsupported`| Long           | Leaves with unrecognized type                          |
| `g_lngStatSkipped`    | Long           | Leaves where conversion returned empty string          |
| `g_lngStatErrors`     | Long           | Leaves that triggered a VBA runtime error              |

---

### 4.2 modConfig

**Role:** Reads all migration parameters from the host workbook's own sheets and exposes them as public module-level variables.

#### Public Entry Point

| Procedure      | Description                                                              |
|----------------|--------------------------------------------------------------------------|
| `LoadConfig()` | Reads all 4 sheets; falls back to hardcoded defaults for any missing sheet |

#### Sheets Read

| Sheet      | Columns                              | Purpose                                     |
|------------|--------------------------------------|---------------------------------------------|
| **Inputs** | A = parameter name, B = value        | Key-value migration parameters              |
| **Screens**| A = id, B = SK desc, C = EN desc     | Display name lookup by screen identifier    |
| **Styles** | A = prop, B = default, C = inherits  | CSS property defaults and inheritance flags |
| **HDX**    | A = prop, B = default, C = inherits  | `hdxproperties` defaults and inheritance    |

#### Public Global Variables (set by LoadConfig)

| Variable                | Default         | Description                                    |
|-------------------------|-----------------|------------------------------------------------|
| `g_dblFontSizeConv`     | `0.386`         | HTM point → PIV font size scale factor        |
| `g_dblFontSizeNewLine`  | `4.1`           | Extra height per additional text line         |
| `g_dblValueSpaceRatio`  | `1.8888`        | Width multiplier for value display elements   |
| `g_strPIPrefix`         | `\\spi_vds\`   | PI server UNC path prefix for DCS tags        |
| `g_strUnitPrefixSK`     | `SFCC`          | Slovak unit identification prefix             |
| `g_strUnitPrefixEN`     | `BFCCU`         | English unit identification prefix            |
| `g_strDefaultLineColor` | `#000000`       | Default stroke color when none specified      |
| `g_dblOpLoDefault`      | `-6.9`          | Default operator low limit                    |
| `g_dblOpHiDefault`      | `106.9`         | Default operator high limit                   |
| `g_dblBarRngHiDefault`  | `100`           | Default bar range high                        |
| `g_dblBarRngLoDefault`  | `0`             | Default bar range low                         |
| `g_dictScreensSK`       | —               | Dictionary: `lcase(id)` → Slovak description |
| `g_dictScreensEN`       | —               | Dictionary: `lcase(id)` → English description|
| `g_dictStyleDefault`    | —               | Dictionary: CSS property → default value     |
| `g_dictStyleInherit`    | —               | Dictionary: CSS property → inherits Boolean  |
| `g_dictHdxDefault`      | —               | Dictionary: HDX property → default value     |
| `g_dictHdxInherit`      | —               | Dictionary: HDX property → inherits Boolean  |

#### Public Helper Functions

| Function                          | Description                                                    |
|-----------------------------------|----------------------------------------------------------------|
| `LookupScreenDescription(id)`     | Returns EN description → SK description → id (fallback chain) |
| `HdxInherits(prop)`               | Returns `True` if HDX property cascades from parent to child  |
| `StyleInherits(prop)`             | Returns `True` if CSS property cascades from parent to child  |

---

### 4.3 modInit_V4

**Role:** Excel runtime lifecycle management; output folder and Report workbook creation.

#### Public Entry Points

| Procedure              | Description                                                              |
|------------------------|--------------------------------------------------------------------------|
| `InitGlobal()`         | Saves Excel settings, enables batch mode (`ScreenUpdating=False`, `Calculation=Manual`), starts timer |
| `InitScreen(htmPath)`  | Creates dated output folder, composes `.pdix` and `_Report.xlsx` paths, creates blank Report workbook with 4 sheets |
| `FinalizeReport()`     | Saves Report.xlsx to `g_strReportPath`, closes it                       |
| `CleanupGlobal()`      | Restores all saved Excel settings; safe to call from error handlers     |

#### Public Constants

| Constant              | Value           | Description                                      |
|-----------------------|-----------------|--------------------------------------------------|
| `SHEET_TREEVIEW`      | `"TreeView"`    | DOM hierarchy audit sheet                        |
| `SHEET_MAPPING`       | `"Mapping"`     | Full element-level mapping sheet                 |
| `SHEET_SUMMARY`       | `"Summary"`     | Run metadata and aggregate counters              |
| `SHEET_ERRORS`        | `"Errors"`      | Filtered subset: ERROR, UNSUPPORTED, SKIPPED     |
| `TV_COLS`             | `17`            | Columns in the TreeView sheet                    |
| `MAP_COLS`            | `9`             | Columns in Mapping and Errors sheets             |
| `STATUS_MIGRATED`     | `"MIGRATED"`    | Leaf successfully converted to PDIX symbol       |
| `STATUS_CONTAINER`    | `"CONTAINER"`   | Interior node; passes properties to children     |
| `STATUS_UNSUPPORTED`  | `"UNSUPPORTED"` | Element type not handled by any converter        |
| `STATUS_SKIPPED`      | `"SKIPPED"`     | Type handled but conversion produced empty output|
| `STATUS_ERROR`        | `"ERROR"`       | VBA runtime error during conversion              |

#### Public State Variables

| Variable           | Description                                      |
|--------------------|--------------------------------------------------|
| `g_objWb`          | Reference to the host `.xlsm` workbook          |
| `g_wbReport`       | Reference to the separate `_Report.xlsx`        |
| `g_shTreeView`     | Worksheet reference inside Report               |
| `g_shMapping`      | Worksheet reference inside Report               |
| `g_shSummary`      | Worksheet reference inside Report               |
| `g_shErrors`       | Worksheet reference inside Report               |
| `g_strOutputDir`   | Absolute path of dated output folder            |
| `g_strSourceHtm`   | Absolute path of selected HTM file             |
| `g_strReportPath`  | Absolute path of output `_Report.xlsx`         |
| `g_strPdixPath`    | Absolute path of output `.pdix` file           |
| `g_dblTimeStart`   | `Timer` value at migration start (for elapsed time) |

---

## 5. Processing Pipeline

`RunMigration()` executes **13 sequential steps**:

| Step | Procedure               | Description                                                     |
|------|-------------------------|-----------------------------------------------------------------|
| 0    | `InitGlobal`            | Save Excel settings; start timer                               |
| 0b   | `LoadConfig`            | Read Inputs / Screens / Styles / HDX sheets                   |
| 1    | `PromptForHtmFile`      | Show file-open dialog filtered to `*.htm`                      |
| 2    | `InitScreen`            | Create `Output_Migration_YYYY-MM-DD\` folder; create Report workbook |
| 3    | `ReadHtmFile`           | Read HTM as CP1250 via ADODB.Stream (fallback: FileSystemObject) |
| 4    | `PreParseBehaviors`     | Linear scan of raw HTML for `BEHAVIOR:` tokens; populate `g_dictBehaviors` |
| 5    | `LoadHtmlDom`           | Build MSHTML DOM (`CreateObject("htmlfile")`)                  |
| 6    | `ParseScreenDom` + `CalculateScaleRatio` | Read canvas dimensions; compute uniform scale |
| 7    | Buffer allocation       | `ReDim g_arrSymbols(8191)`, `g_arrTreeRows(16383,16)`, etc.   |
| 8    | `TraverseFromPage`      | Recursive DOM walk + element conversion                        |
| 9    | `WritePdixFile`         | Assemble PDIX JSON via `BuildPdix()`; write UTF-8 file        |
| 10   | `Flush*Sheet`           | Bulk-write 3 tracking buffers to Report sheets                |
| 11   | DOM release             | `Set objDoc = Nothing`                                         |
| 12   | `FinalizeReport`        | `SaveAs` Report.xlsx; close it                                 |
| 13   | `CleanupGlobal`         | Restore Excel settings; show result `MsgBox`                  |

---

## 6. Element Type Detection

`DetectElementType()` uses a **4-stage pipeline** to determine the graphical type of each DOM node:

| Stage | Method                              | Trigger condition                         | Example                        |
|-------|-------------------------------------|-------------------------------------------|--------------------------------|
| 1     | `g_dictBehaviors` lookup            | `id` found in PreParse dictionary         | `BEHAVIOR:#sha#rect)` → `rect` |
| 2     | Inline `BEHAVIOR:` scan             | `BEHAVIOR:` present in `style` attribute  | Rarely survives MSHTML         |
| 3     | `id` prefix heuristic               | `id` starts with a recognized prefix     | `"line_045"` → `line`         |
| 4     | Point-token count fallback          | `hdxproperties` contains `points:` value | 4 tokens → `line`, ≥6 → `polyline` |

### ID Prefix Map (Stage 3)

| id Prefix   | Detected Type |
|-------------|---------------|
| `polyline`  | `polyline`    |
| `line`      | `line`        |
| `rect`      | `rect`        |
| `oval`      | `oval`        |
| `text`      | `text`        |
| `value`     | `value`       |

If all stages fail, the type is set to `TYPE_UNKNOWN` (`""`) and the element is logged as **UNSUPPORTED**.

---

## 7. Property Inheritance

`MergeProperties()` builds a child property dictionary by copying the parent dictionary and overlaying the child's own values. Different properties follow different merge rules:

| Property                           | Rule             | Detail                                           |
|------------------------------------|------------------|--------------------------------------------------|
| `rotation`                         | Accumulate       | `child.rotation += parent.rotation`             |
| `offset_left`                      | Accumulate       | `child.offset_left += parent.left`              |
| `offset_top`                       | Accumulate       | `child.offset_top += parent.top`                |
| `linecolor`, `linewidth`, `fillcolor` | Cascade       | Child overrides parent only if child value is non-empty / non-zero |
| `left`, `top`, `width`, `height`   | Own              | Child overrides parent if non-zero              |
| `id`, `type`, `text`, `dcs_tag`, `points` | Own       | Child overrides parent if non-empty string      |
| `startarrow`, `endarrow`           | Own              | Child overrides parent if non-zero              |

The helper `OverrideIfPresent()` implements the override rule: strings override only if non-empty (`""`); numbers override only if non-zero.

> **Rationale:** DCS HTM files use nested `<DIV>` containers to group elements and propagate shared styling. Rotation and position accumulate because child coordinates are relative to their parent container's origin.

---

## 8. Element Conversion

### 8.1 Line / Polyline (`ConvertLineToSymbol`)

1. Reads `points` from `hdxproperties` — space-separated tokens: `x0 y0 x1 y1 ...`
2. Validates: ≥ 4 tokens, even count
3. Transforms each point to PIV coordinates:
   `X = PIV_LEFT + (offset_left + left + px) × scale`
4. Computes bounding box from point extents + perpendicular margin:
   `margin = LINE_PERP_BASE + (strokeWidth − 1) × LINE_PERP_INC`
5. Enforces minimum box size: `LINE_MIN_BOX = 0.5`
6. **2 points** → `"SymbolType":"line"` — `Points[]` array with absolute coordinates
7. **≥4 points** → `"SymbolType":"polyline"` — `Points` string with relative coordinates

### 8.2 Rectangle (`ConvertRectToSymbol`)

- Reads `left`, `top`, `width`, `height` from inline `style` (pixels)
- Applies uniform scale factor
- Zero-width or zero-height elements are **skipped** (returns `""`)
- Outputs `"SymbolType":"rectangle"` with `Fill`, `Stroke`, `StrokeWidth`, `Rotation`

### 8.3 Oval / Ellipse (`ConvertOvalToSymbol`)

- Delegates to `ConvertRectToSymbol`
- Replaces `"rectangle"` with `"ellipse"` in the resulting JSON string

### 8.4 Text / Value (`ConvertTextToSymbol`)

- Same geometry as rectangle
- Auto-sizes: width defaults to `50`, height to `16` if zero
- Reads text content via `objNode.innerText`
- JSON-escapes: `\`, `"`, `\r`, `\n`, `\t`
- Outputs `"SymbolType":"text"` with a `Text` field

### 8.5 Color Normalization (`NormalizeColorToRgba`)

All colors in the PDIX output use the `rgba(r,g,b,a)` format. The normalizer converts:

| Input format         | Conversion                            |
|----------------------|---------------------------------------|
| `rgba(r,g,b,a)`      | Pass-through unchanged               |
| `rgb(r,g,b)`         | Append `,1)` → `rgba(r,g,b,1)`      |
| `#RRGGBB`            | Hex parse → `rgba(R,G,B,1)`         |
| `#RGB`               | Expand to `#RRGGBB`, then convert   |
| Named color          | Lookup table (12 entries)            |
| `transparent` or `""` | Returns `""` → triggers default    |

### 8.6 Arrow Decoration (`BuildArrowsJson`)

Maps `hdxproperties` `startarrow` / `endarrow` integer codes:

| Code | PDIX arrow type |
|------|-----------------|
| 0    | `"none"`        |
| 1, 3 | `"open"`       |
| 2    | `"filled"`      |

---

## 9. Configuration Reference

All parameters are read from the **Inputs** sheet of `Experion.xlsm`. Missing sheets cause a warning dialog; defaults are used.

| Sheet Key                      | Module Variable          | Default         | Description                           |
|--------------------------------|--------------------------|-----------------|---------------------------------------|
| `font size conv`               | `g_dblFontSizeConv`      | `0.386`         | HTM pt → PIV font size multiplier    |
| `font size conv new line`      | `g_dblFontSizeNewLine`   | `4.1`           | Extra height per wrapped text line   |
| `value space ratio`            | `g_dblValueSpaceRatio`   | `1.8888`        | Width multiplier for value elements  |
| `pi prefix`                    | `g_strPIPrefix`          | `\\spi_vds\`   | PI server UNC prefix for tag names   |
| `unit prefix`                  | `g_strUnitPrefixSK`      | `SFCC`          | Slovak unit identification prefix    |
| `unit prefix en`               | `g_strUnitPrefixEN`      | `BFCCU`         | English unit identification prefix   |
| `line color def`               | `g_strDefaultLineColor`  | `#000000`       | Fallback stroke color                |
| `oplolm`                       | `g_dblOpLoDefault`       | `-6.9`          | Default operator low limit           |
| `ophilm`                       | `g_dblOpHiDefault`       | `106.9`         | Default operator high limit          |
| `bar rng hi`                   | `g_dblBarRngHiDefault`   | `100`           | Default bar range high value         |
| `bar rng lo`                   | `g_dblBarRngLoDefault`   | `0`             | Default bar range low value          |

---

## 10. Output Files

### 10.1 Output Folder

Created next to the source HTM file:

```
<HTM directory>\Output_Migration_YYYY-MM-DD\
```

### 10.2 PDIX File (`<basename>.pdix`)

- **Encoding:** UTF-8, no BOM
- **Format:** JSON — valid PI Vision import file

#### Top-level JSON Structure

```json
{
  "DatabaseID": "",
  "Identities": [ ... ],
  "Labels": [],
  "Display": {
    "Symbols": [ Symbol0, Symbol1, ..., SymbolN ],
    "Name": "<screen description>",
    "ParentId": 4411,
    "DisplayProperties": { "BackgroundColor": "rgba(...)" },
    ...
  }
}
```

- `Symbol0` — background rectangle at PIV canvas origin
- `Symbol1..N` — converted graphical elements
- `Display.Name` — resolved via `LookupScreenDescription()`: EN → SK → filename

### 10.3 Report Workbook (`<basename>_Report.xlsx`)

| Sheet       | Columns | Purpose                                              |
|-------------|---------|------------------------------------------------------|
| **Summary** | 2       | Run metadata, config values, aggregate counters     |
| **Errors**  | 9       | Subset: ERROR, UNSUPPORTED, SKIPPED rows only       |
| **Mapping** | 9       | Every processed element with its conversion status  |
| **TreeView**| 17      | Full DOM hierarchy with inherited property values   |

#### Mapping / Errors Sheet Columns

| Col | Header       | Description                                              |
|-----|--------------|----------------------------------------------------------|
| A   | `HTM_ID`     | Element `id` attribute from the HTM file                |
| B   | `Type`       | Detected element type                                   |
| C   | `Role`       | `LEAF` or `CONTAINER`                                  |
| D   | `Status`     | `MIGRATED / UNSUPPORTED / SKIPPED / ERROR / CONTAINER` |
| E   | `PDIX_Symbol`| Assigned symbol name (e.g. `Symbol42`)                 |
| F   | `DCS_Tag`    | PI tag from `hdxproperties` (with PI prefix prepended) |
| G   | `Source_L`   | Computed absolute left coordinate (HTM pixels)         |
| H   | `Source_T`   | Computed absolute top coordinate (HTM pixels)          |
| I   | `Notes`      | Human-readable reason for skip or error                |

#### TreeView Sheet Columns

| Col | Header      | Description                                       |
|-----|-------------|---------------------------------------------------|
| A   | `Depth`     | DOM nesting depth (0 = Page element)             |
| B   | `ID`        | Element `id` attribute                           |
| C   | `TagName`   | HTML tag name (`DIV`, `BODY`, …)                |
| D   | `Type`      | Detected element type                            |
| E   | `Role`      | `LEAF` or `CONTAINER`                           |
| F   | `OffLeft`   | Accumulated `offset_left` from ancestor chain   |
| G   | `OffTop`    | Accumulated `offset_top` from ancestor chain    |
| H   | `Left`      | Own `left` value from inline style              |
| I   | `Top`       | Own `top` value from inline style               |
| J   | `Width`     | Own `width` value                               |
| K   | `Height`    | Own `height` value                              |
| L   | `Rotation`  | Accumulated rotation (degrees)                  |
| M   | `LineColor` | Merged line / stroke color                      |
| N   | `FillColor` | Merged fill color                               |
| O   | `LineWidth` | Merged line width                               |
| P   | `Status`    | Conversion status (stamped after ConvertLeaf)   |
| Q   | `Notes`     | Error or skip reason                            |

---

## 11. Status Codes

| Code          | Row Color    | Meaning                                                     |
|---------------|--------------|-------------------------------------------------------------|
| `MIGRATED`    | Light green  | Element converted; JSON symbol written to PDIX             |
| `CONTAINER`   | Light blue   | Interior node; only passes properties to children          |
| `UNSUPPORTED` | Light yellow | Element type not handled by any converter function         |
| `SKIPPED`     | Light orange | Type handled but conversion returned `""` (bad geometry, zero size) |
| `ERROR`       | Light red    | VBA runtime error (`Err.Number`) caught during conversion  |

---

## 12. Constants Reference

### PI Vision Canvas (reverse-engineered from `display_46077.pdix`)

| Constant         | Value      | Description                             |
|------------------|------------|-----------------------------------------|
| `PIV_LEFT`       | `11.34`    | Canvas left margin (PIV units)         |
| `PIV_TOP`        | `61.23`    | Canvas top margin (PIV units)          |
| `PIV_MAX_WIDTH`  | `1667.68`  | PI Vision display width (PIV units)    |
| `PIV_MAX_HEIGHT` | `708.66`   | PI Vision display height (PIV units)   |
| `PIV_PARENT_ID`  | `4411`     | Parent display ID in PI Vision         |

### Line Bounding-Box Geometry

| Constant          | Value  | Description                                          |
|-------------------|--------|------------------------------------------------------|
| `LINE_PERP_BASE`  | `1.89` | Base perpendicular margin for stroke-width = 1      |
| `LINE_PERP_INC`   | `0.38` | Additional margin per stroke-width unit above 1     |
| `LINE_ALONG_BASE` | `0.76` | Along-axis base margin                              |
| `LINE_MIN_BOX`    | `0.5`  | Minimum bounding box dimension (width or height)    |

### Default Colors

| Constant             | Value                   | Used when                                       |
|----------------------|-------------------------|-------------------------------------------------|
| `DEFAULT_BG_COLOR`   | `#c0c0c0`               | Canvas background not found in HTM             |
| `DEFAULT_LINE_COLOR` | `rgba(0,0,0,1)`         | Stroke color not specified or not parseable    |
| `TRANSPARENT_FILL`   | `rgba(255,255,255,0)`   | Fill not specified (polyline, text)            |

---

## 13. Known Limitations

| Issue                        | Detail                                                                     |
|------------------------------|----------------------------------------------------------------------------|
| **Valve / Indicator types**  | Detected via BEHAVIOR but no converter implemented; logged as UNSUPPORTED |
| **Rotation geometry**        | Rotation accumulates correctly but bounding box is NOT rotated; exported as 0.0 for rects/ovals |
| **Font size accuracy**       | Fixed `g_dblFontSizeConv = 0.386` scale; may not perfectly reproduce HTM font sizes |
| **DCS tag extraction**       | Only `PointName`, `PV`, `OP` HDX attributes; other dynamic bindings not migrated |
| **MSHTML (32-bit COM)**      | May behave differently on 64-bit Excel; verify COM interop if issues occur |
| **Single-file mode**         | One HTM per execution; no batch processing loop implemented               |
| **CP1250 fallback**          | If ADODB.Stream fails, FSO fallback reads with system locale — may misread accented characters |

---

*End of Documentation — HTM → PDIX Migration Tool v4.3*

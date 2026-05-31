# Presentation Guide — HTM → PDIX Migration Tool v4
## Speaker Script and Slide Notes

**Target duration:** 10 minutes (±2 minutes)  
**Language:** English  
**Audience:** Academic — semestral project defence

---

## Timing Overview

| Segment                          | Duration | Cumulative |
|----------------------------------|----------|------------|
| 1. Opening & context             | 1:00     | 1:00       |
| 2. Problem statement             | 1:30     | 2:30       |
| 3. Solution overview             | 1:00     | 3:30       |
| 4. Architecture                  | 2:00     | 5:30       |
| 5. Key algorithms                | 2:00     | 7:30       |
| 6. Output & results              | 1:30     | 9:00       |
| 7. Conclusion & future work      | 1:00     | 10:00      |

---

## Segment 1 — Opening & Context (1:00)

> **Slide:** Title — project name, version, date

Good morning / afternoon everyone.

Today I am presenting my semestral project: an automated migration tool that converts operator display screens from a **Honeywell Experion DCS** system into the format used by **PI Vision** — a modern SCADA visualization platform.

The tool is implemented as a VBA macro inside a Microsoft Excel workbook, version 4.3, and it runs entirely on a standard Windows machine without any additional software installation.

Let me start by explaining why this conversion is necessary.

---

## Segment 2 — Problem Statement (1:30)

> **Slide:** Problem — two system logos or a before/after screenshot pair

Industrial process control systems store operator screens in vendor-specific formats. When a company migrates from an older DCS to a newer SCADA platform, all of these screens must be recreated in the target format.

In our case, the **source system is Honeywell Experion**. It stores displays as `.htm` files — HTML documents with proprietary extensions. Graphical element types are encoded using a token called `BEHAVIOR:` inside the style attribute, and element properties such as colors, line widths, and coordinates are stored in a custom attribute called `hdxproperties`.

The **target system is PI Vision**, which uses a completely different format: `.pdix` files — JSON documents with their own coordinate system and symbol schema.

Manual conversion would mean opening each screen, identifying each graphical element, and re-drawing it in PI Vision by hand. A single screen can contain **hundreds or even thousands of elements**. With dozens of screens to migrate, this would take weeks of manual work and introduce many human errors.

The task of this project is to automate that conversion completely.

---

## Segment 3 — Solution Overview (1:00)

> **Slide:** One-sentence description + key numbers

The solution is a single-click macro. The user opens `Experion.xlsm` in Excel, clicks **Run Migration**, selects a `.htm` file, and within seconds receives two output files: the `.pdix` display file ready for import into PI Vision, and a `_Report.xlsx` audit workbook that documents every element and its conversion status.

The tool handles **six graphical element types**: lines, polylines, rectangles, ovals, text labels, and value displays. It correctly propagates inherited properties through the DOM hierarchy, handles Slovak-locale decimal separators, and produces clean UTF-8 output.

During testing on production screens, the migration rate — the share of leaf elements successfully converted — exceeded **85%** on typical screens.

---

## Segment 4 — Architecture (2:00)

> **Slide:** Three-module diagram + data flow arrows

The tool is organized into three VBA modules.

**`modConfig`** loads all configuration from four sheets inside the workbook: conversion parameters, screen name lookup tables, CSS property defaults, and HDX property defaults. If a sheet is missing, the module falls back to hardcoded defaults and shows a warning.

**`modInit_V4`** manages the Excel runtime lifecycle. It saves and restores Excel settings — screen updating, auto-calculation, display alerts — switches Excel into batch mode for performance, creates the dated output folder next to the HTM file, and creates the blank Report workbook with its four sheets pre-populated with headers.

**`MigrationTool_V4_FULL`** is the main conversion engine. It runs a 13-step pipeline:

1. Load configuration from the config module.
2. Prompt the user to select an HTM file.
3. Read the HTM file using CP1250 encoding via ADODB.Stream.
4. **Pre-parse** the raw HTML text to extract element types from `BEHAVIOR:` tokens — this must happen before the MSHTML parser processes the file, because MSHTML strips those tokens.
5. Build the HTML DOM using the MSHTML COM engine.
6. Read the canvas dimensions and compute the scale ratio.
7. Walk the DOM recursively.
8. Write the PDIX file.
9. Write the four audit sheets.
10. Save and close the Report workbook.

The key architectural decision is the **pre-parse step**. Because MSHTML normalizes and strips non-standard style tokens like `BEHAVIOR:`, we cannot rely on the DOM to tell us what type an element is. Instead, we scan the raw HTML text first using a simple linear string search, and store the results in a dictionary keyed by element ID.

---

## Segment 5 — Key Algorithms (2:00)

> **Slide:** Three sub-sections: DOM traversal, type detection, coordinate transform

I want to highlight three core algorithms.

### DOM Traversal

The recursive walker `TraverseNode` follows a simple rule: if a `<DIV>` element has at least one `<DIV>` child, it is a **container** — it only passes its properties to its children and then recurses. If a `<DIV>` has no `<DIV>` children, it is a **leaf** — it gets converted to a PDIX symbol.

This mirrors how the original HTM files are structured: outer divs define logical groups and shared styling, inner divs define the actual visible elements.

### Property Inheritance

Because graphical properties like colors and line widths are often set on container elements and inherited by their children, the tool implements a **property merge** at every level of the tree. Some properties **cascade** — line color overrides parent only if the child specifies its own. Other properties **accumulate** — rotation and position offsets add up as we go deeper in the tree, because child coordinates in the HTM are relative to their parent container's origin.

### Coordinate Transformation

The HTM canvas has its own pixel size, typically around 1600×860 pixels. PI Vision has a fixed canvas of 1667×708 units. We compute a **uniform scale factor** as the minimum of the width ratio and the height ratio, then apply it to every coordinate. This preserves the aspect ratio of the original design while fitting it into the PI Vision canvas.

For line elements specifically, we compute a **bounding box** from the point coordinates plus a margin proportional to the stroke width. This is required because PI Vision represents lines as positioned rectangles with embedded point data, not as absolute canvas coordinates.

---

## Segment 6 — Output & Results (1:30)

> **Slide:** Screenshot of Report.xlsx Summary tab + a sample imported screen in PI Vision (or the migration screenshot)

The tool produces two files in a dated output folder.

The **PDIX file** is a valid PI Vision JSON import file. The first symbol in the file is always a background rectangle that sets the canvas color. Each subsequent symbol carries its geometry, fill and stroke colors, and for line elements, the embedded point coordinates.

The **Report workbook** provides a complete audit trail. The **Summary** sheet shows the migration rate, elapsed time, and all configuration values used. The **Mapping** sheet has one row per DOM element, showing its detected type, conversion status, PI tag, and coordinates. The **Errors** sheet filters only the problematic rows, making it easy for the engineer to see what needs manual attention. The **TreeView** sheet shows the full DOM hierarchy with all inherited property values, which is useful for debugging edge cases.

During testing, I ran the tool on two production screens from the FCC unit. On FCC3112, all rectangle, line, and text elements were successfully migrated. The valve and indicator symbols — which use complex SHA-based graphics — were flagged as UNSUPPORTED, which is the expected and correct behavior for version 4.

---

## Segment 7 — Conclusion & Future Work (1:00)

> **Slide:** Summary bullet points + next steps

To summarize: the tool automates a conversion task that would otherwise require days of manual work. It is self-contained — no installation required, no external dependencies — and it produces a structured audit report alongside the converted display.

The **current limitations** are clear: valve and indicator elements are not yet converted, rotation is tracked but not applied to bounding boxes, and the tool processes one screen at a time.

The natural next steps for **version 5** would be:
- Implement converters for valve and indicator symbols using SHA graphics lookup.
- Add a batch mode that processes an entire folder of HTM files in sequence.
- Apply rotation transforms to bounding boxes for rotated elements.
- Replace the MSHTML COM dependency with a pure-VBA XML parser to eliminate the 32-bit COM constraint.

Thank you. I am ready for questions.

---

## Quick Reference Card

Use these bullet points if you need to fill time or recover from an interruption:

- **Why VBA?** No installation required on industrial workstations; runs on any Excel-enabled PC in the plant network.
- **Why MSHTML?** It is the only reliable HTML parser available in VBA without external dependencies; the pre-parse step compensates for its normalization behavior.
- **Why in-workbook config?** Version 3 read from an external `Experion.xlsx`; version 4 moved it into the same workbook to make the tool self-contained and portable.
- **Migration rate formula:** `migrated / total_leaves × 100%`
- **Scale formula:** `scale = min(PIV_MAX_WIDTH / htmWidth, PIV_MAX_HEIGHT / htmHeight)`
- **Buffer strategy:** Arrays pre-allocated at 8192 / 16384 entries; doubled if full; final slice written in one `Range.Value = array` call to avoid per-cell write overhead.

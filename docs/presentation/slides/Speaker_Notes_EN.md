# Speaker Notes — HTM → PDIX Migration Tool v4
## Slide-by-Slide Script | 23 slides | Target: 10 min (±2 min)

---

## Slide 1 — Title
**"From Honeywell DCS to PI Vision — Automated migration of operator screens"**

Good morning. My name is Aliaksandr, and for the next ten minutes I want to show you a tool I built that automates the migration of operator display screens from Honeywell Experion into PI Vision. Let's start with why this problem even exists.

---

## Slide 2 — Chapter 01: The Problem
**"350 operator screens locked in a legacy system."**

The refinery runs 350 operator screens — all of them locked in a legacy DCS. Moving them by hand is weeks of slow, error-prone work.

---

## Slide 3 — Real Operator Display
**"A real screen: FCC 13R103 / 13R101 — 568 symbols, 939 DOM nodes"**

This is FCC3112, one of the actual screens from the refinery. 568 symbols, 939 DOM nodes. Two reactor vessels, all their instruments, valves, and flow connections — everything an operator watches from the control room.

---

## Slide 4 — Format Gap
**"Two formats, zero compatibility"**

Left side: Honeywell's HTM format. CP-1250 encoding, CSS pixel positions, a proprietary BEHAVIOR token for element types, Honeywell tag names. Right side: PI Vision's PDIX. UTF-8 JSON, floating-point coordinates, a SymbolType field, PI tag paths. Nothing in common. There is no direct import path between them — that is the whole problem.

---

## Slide 5 — Manual Migration Pain
**"Three guaranteed mistakes"**

Every time someone migrates these screens by hand, the same three things go wrong. Coordinates drift — pixel conversions pile up and the layout shifts. Colours break — alarm-state colours get misread and operators lose their visual cues. Tags disappear — bindings get forgotten or mistyped, and the indicator shows nothing at runtime. Not hypothetical. Every time.

---

## Slide 6 — Chapter 02: The Screens
**"What we are migrating — real refinery operator displays."**

Let me show you what we are actually migrating.

---

## Slide 7 — Element Breakdown
**"568 elements — at a glance"**

188 static text labels, 115 live value displays, 104 polygon vessel shapes — those are the hard ones — and the rest is lines, polylines, and rectangles. I will come back to the polygon issue in the results section.

---

## Slide 8 — HTM Anatomy
**"What hides inside one HTM file? — 939 nested DIV nodes"**

One screen — FCC3112 — has 939 nested DIV nodes, up to 8 levels deep. The element type sits in the BEHAVIOR token inside the CSS style attribute. Position, colour, stroke width — those live in a custom attribute called `hdxproperties`. Here is the catch: HTM files are not valid HTML. Standard parsers fail on them. That is exactly why we run a pre-parse step before handing anything to MSHTML.

---

## Slide 9 — Vocabulary
**"PDIX building blocks — Six primitive shape types"**

PI Vision has six primitive shape types: line, polyline, rectangle, oval, polygon, and text or value display. Six types, covering about 94% of everything on a typical screen.

---

## Slide 10 — Chapter 03: The Tool
**"A single Excel macro turns HTM into PDIX."**

Now the tool itself.

---

## Slide 11 — Pipeline
**"Pipeline: 6 stages, one Excel file, no installation"**

Six stages. Read the HTM in CP-1250 encoding. Pre-parse the raw text to capture BEHAVIOR tokens before building the DOM — MSHTML strips them on load. Build the DOM. Walk it recursively, converting each element. Assemble the PDIX JSON. Output is a `.pdix` display file and a four-sheet `Report.xlsx` audit trail. Everything runs inside a single `Experion.xlsm` — no installation, no dependencies.

---

## Slide 12 — Code & Deploy
**"Three VBA modules — 2,691 lines — deploys as a single .xlsm"**

2,691 lines of VBA across three modules. `modConfig` reads four Excel sheets and fills global dictionaries. `modInit_V4` creates the output folder and blank report workbook. `MigrationTool_V4_FULL` runs the pipeline. To use it: open the file, click Run Migration, pick an HTM, wait, import the result.

---

## Slide 13 — Output Format
**"PDIX: JSON that PI Vision imports directly"**

This is the actual PDIX output for FCC3112. 568 symbol entries, each with a SymbolType and a Configuration object carrying geometry and style. One thing worth mentioning: decimal separators must be periods, not commas. Slovak locale VBA writes commas by default. A one-line fix — `FmtDbl()` — handles it, but without it every coordinate breaks JSON parsing. This file imports directly into PI Vision with no manual editing.

---

## Slide 14 — Chapter 04: Key Techniques
**"How the converter actually thinks — the hard parts."**

Six techniques that made this work. Worth knowing if you ever build something like this.

---

## Slide 15 — Leaf vs Container
**"2/6 — Every DIV is either a layout box or a leaf that becomes a symbol"**

Every node in the DOM is either a container or a leaf. A container has child DIVs — it collects inherited properties and recurses down. A leaf has no children — it outputs exactly one PDIX symbol. This maps directly to the HTM structure: outer divs group, inner divs define shapes. HTM is not valid HTML, so MSHTML's fault-tolerant engine handles parsing throughout.

---

## Slide 16 — Property Inheritance
**"3/6 — Colour OVERRIDES from child, rotation ACCUMULATES"**

Two inheritance rules, not one. Colour and fill: if the child has its own value, it wins. Rotation and position: they accumulate — child adds to parent. The accumulation rule exists because HTM coordinates are relative to the parent container's origin, not the canvas.

---

## Slide 17 — Coordinate Mapping
**"4/6 — One uniform scale ratio — no distortion"**

HTM canvas: 1280×1024 pixels. PI Vision canvas: 1667.68×708.66 units. We compute one uniform scale ratio — the smaller of the two dimension ratios — and apply it to both axes. One ratio keeps circles round. Taking the minimum keeps everything on the canvas. Then we add the PIV canvas offset and the coordinates are done.

---

## Slide 18 — Colour Normalisation
**"5/6 — Six input formats → one output: rgba(r,g,b,a)"**

Six colour formats appear in the HTM files: 6-digit hex, 3-digit hex, CSS `rgb()`, `rgba()`, named colours like `gray`, and a Honeywell-specific null that maps to transparent. All of them collapse to `rgba(r,g,b,a)`. The locale issue: Slovak VBA writes a comma as the decimal separator in `Format()` output. The helper `FmtDbl()` replaces every comma with a period before writing JSON — otherwise the rgba values break.

---

## Slide 19 — Line Bounding Box
**"6/6 — A diagonal line still needs Left/Top/Width/Height plus a stroke margin"**

Even a diagonal line needs a bounding box in PI Vision: Left, Top, Width, Height, plus embedded point coordinates. We calculate the box from the point extents — min and max x/y of pt1 and pt2. Then we add a perpendicular margin, because a thick stroke extends beyond the geometric line and gets clipped without it. The formula: `LINE_PERP_BASE + (StrokeWidth − 1) × LINE_PERP_INC`. And again — HTM files are not valid HTML. Standard parsers fail on them, which is the whole reason for the pre-parse step before MSHTML.

---

## Slide 20 — Chapter 05: The Results
**"What we have today — and where this can go."**

Results.

---

## Slide 21 — Results Today
**"~78% migration rate — 6 of 8 element types — 412 symbols migrated"**

On FCC3112: 412 of 528 symbols converted automatically — 78%. The rest: 79 unsupported types, a few skipped, a few errored. We validated 481 symbols against the original and every supported element type matched exactly. The only difference was the display name field, and that is handled by the Screens configuration sheet. Six of eight element types done. Two to go.

---

## Slide 22 — The Hard Part: Vessel Shapes
**"Vessel shapes: the 22% we cannot yet migrate — 104 polygons in FCC3112"**

The remaining 22% is almost entirely one shape type: closed polygons. FCC3112 has 104 of them — reactor and vessel outlines, up to 34 points each, and the most visually prominent elements on the screen. Polygon support is the planned next step. Add it and the automatic rate goes from 78% to around 93%.

---

## Slide 23 — Thank You
**"Questions and comments?"**

That is the project. A tool that runs in Excel, needs no installation, converts HTM operator screens to PDIX automatically, and produces a full audit trail. Saves weeks of manual work per screen set. Happy to take questions.

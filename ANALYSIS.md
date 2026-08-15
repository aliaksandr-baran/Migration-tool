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

---

## 9. Alternative Parser Analysis — MSHTML (`htmlfile`) vs Legacy (live IE)

**Added:** 2026-08-15. Answers "what would change if the tool used the same
HTML parser as the original ProcessBook-SDK code in `archive/legacy/`
instead of MSHTML-in-process?" A working test variant based on this
analysis lives in `src/experimental/V6_IEParser/`.

### 9.1 The two parsers

| | Production (V4/V5/V6) | Legacy (`archive/legacy/`) |
|---|---|---|
| Call | `CreateObject("htmlfile")` (`modV6Dom.bas:126`) | `CreateObject("InternetExplorer.Application")` (`archive/legacy/init.txt:199`) |
| How the DOM is built | HTML string written into an inert in-process document (`.designMode="On"`, `.write`, `.Close`) | Hidden IE process `.navigate`s the `.htm` file on disk; DOM read off the live, rendered page after `Do While ReadyState <> READYSTATE_COMPLETE` |
| Process model | No OS process, just a COM object | A real `iexplore.exe`, kept in a `Public objIE` global for the whole run |

Both return the same underlying MSHTML `HTMLDocument` interface
(`getElementById`, `.children`, `.getAttribute`, `.innerText`, `.tagName`,
...), which is what makes a scoped swap possible at all (Sec. 9.4).

### 9.2 Why the tool moved off live IE

`archive/v2/HTM2JSON.txt` (the first JSON-output rewrite after the
`archive/legacy` ProcessBook original and `archive/v1`'s regex-only pilot)
already documents the reason in a comment directly above its own
`PreParseBehaviors`:

> *"MSHTML (CreateObject("htmlfile")) strips the proprietary BEHAVIOR:
> url(#HDXVectorFactory#...) CSS token during parsing."*

An in-process `htmlfile` document never renders the page, so it never
attaches the IE "CSS behavior" components (`HDXVectorFactory`,
`HSCIndicatorBehavior`, `BindingBehavior`, `HSCShapeLinkBehavior`, ...) the
Experion HDX export relies on for its custom shapes — and the
`behavior:url(#...)` token that names which one applies gets discarded
from `getAttribute("style")` as a side effect. `PreParseBehaviors`
(`modV6Dom.bas:22-67`) exists purely to recover that one piece of text, by
scanning the *raw HTML source* for `<DIV ... id=... BEHAVIOR:...>` before
handing the string to `htmlfile` at all, and stashing `id -> type` in the
global `g_dictBehaviors` for `DetectElementType` (`modV6Traversal.bas:394`)
to consult later. This workaround is unchanged from v2 through V4, V5, and
V6 — it is a structural, long-standing part of the current parsing
strategy, not a V6-specific detail.

`archive/legacy/citanie struktury htm.txt`'s `read_html()` never needed
this: it reads `colStyles("behavior").varStyle` straight from
`objHTMLEl.getAttribute("style")` (populated by `update_styles()`,
line 1209, a plain `Split(strStyle, ";")` / `Split(pair, ":")` parse) and
checks it with plain `InStr(..., "url(#HDXVectorFactory#rect)")`
containment tests — because on a live, navigated IE document that text was
never stripped in the first place.

### 9.3 What changes if the DOM comes from live IE instead

Confirmed by grepping every `.bas` in `src/` for `g_dictBehaviors` /
`PreParseBehaviors`: both are referenced in exactly one place per build
(the `DetectElementType` lookup) and nowhere else. That bounds the change
precisely:

| File | Change |
|---|---|
| `modV6Dom.bas::LoadHtmlDom` | `CreateObject("htmlfile")` + `.write(strHtml)` → `CreateObject("InternetExplorer.Application")` + `.navigate(strPath)` + bounded `ReadyState`/`.Busy` wait. Signature changes from `(ByVal strHtml As String)` to `(ByVal strPath As String)` — IE navigates a file, it doesn't accept a pre-read string. |
| `modV6Dom.bas` | `PreParseBehaviors` and `ExtractAttrValue` deleted (no other callers). `ExtractBehaviorType` (the hash-position walker) is **kept** — see Sec. 9.5. New `QuitIE` cleanup helper. |
| `modV6Traversal.bas::DetectElementType` | "Stage 1: PreParse dict" block deleted; the old "Stage 2: inline BEHAVIOR (rarely survives MSHTML)" becomes the primary/only generic path — same code, promoted, comment updated to drop the "rarely survives" caveat since it no longer applies. |
| `modV6Globals.bas` | `g_dictBehaviors` replaced by `g_objIE` (must outlive every use of the DOM it owns — see Sec. 9.6). |
| `modV6Main.bas` | Steps "Read HTM (CP1250)" and "PreParse BEHAVIOR tokens" collapse into one DOM-build step; `QuitIE` added to every exit path (success, early `Cleanup`, `ErrHandler`). |
| `modV6FileIO.bas::ReadHtmFile` | No longer called for DOM purposes (IE reads/decodes the file itself). Left in place untouched — `PromptForHtmFile` lives in the same module. |

**Unchanged:** `TraverseNode`, `MergeProperties`, `ReadOwnProperties` (aside
from the type-detection call), `ConvertLeaf`/`ConvertXxxToSymbol`,
`EmitGroup`, `BuildPdix`/`WritePdixFile`, all of `modV6Report.bas` and
`modV6Helpers.bas`. None of them call `CreateObject("htmlfile")` or IE
directly — they only call standard MSHTML node methods on whatever
`objDoc` they're handed, and that interface is identical either way. This
is also why `TraverseNode`'s own docstring already credits its algorithm
to legacy ("group-and-rotate ... ported from legacy" /
*"legacy read_html logic"*, `modV6Traversal.bas:47,54`) — the traversal
was already a faithful port; only the DOM's origin was ever different.

### 9.4 A nuance: this does not fix the shapelink-class bug

It's tempting to read "BEHAVIOR text stops getting lost" as "the Sec. 0.2
shapelink bug goes away." It doesn't, fully. That bug is in
`ExtractBehaviorType`'s 2-hash-window walk itself (finds the 1st and 2nd
`#`, takes everything up to the next `)`), which mis-extracts any BEHAVIOR
value with a 3rd `#` — shapelink's
`url(#HSCShapeLinkBehavior) url(#HDXVectorFactory#shapelink)` being the
known case. That function is reused unchanged by the promoted Stage 1
(Sec. 9.3), reading from the live style attribute instead of the raw-text
scan — so the same 2-hash assumption is still evaluated, just against a
differently-sourced (but equally 3-hash) string.

Legacy structurally never had this failure mode, but not because it solved
it: `update_styles`/`read_html` never extract "the type" positionally at
all — every branch is a hardcoded `InStr(behavior, "url(#HDXVectorFactory#
rect)")`-style containment check against one known literal (see the
`ElseIf` chain in `read_html`, `archive/legacy/citanie struktury htm.txt:
490-618`). That style of check is immune to extra tokens by construction,
at the cost of needing a new hardcoded branch per type. It's also why
grepping the entire legacy file for `hsc.shape` / `shapelink` /
`HSCShapeLinkBehavior` returns nothing — shapelink objects were never
handled there either; they were simply never reached, not mis-parsed.

Net: swapping the DOM source fixes the *lost-text* problem this section is
about. Fixing the *extractor* is an independent, still-open change (Stage
0's class-based check in `DetectElementType` is what actually covers
shapelink today, in both the production and experimental builds).

### 9.5 `g_objIE` lifetime — the one new failure class

`objIE.document` is a live reference into the IE process. Unlike
`CreateObject("htmlfile")`, which is a self-contained COM object that can
be dropped any time, quitting IE invalidates every COM reference derived
from `.document` still in scope. The experimental build therefore keeps
`g_objIE` as a module-level global (mirroring legacy's own `Public objIE`)
and only calls the new `QuitIE` after traversal *and* every PDIX/report
write is finished — the same "release DOM only after all writes" ordering
`modV6Main.bas` already used for `Set objDoc = Nothing`, just extended to
also quit the process that backs it. `QuitIE` is additionally wired into
every early-exit and error path, which legacy's own code was not
consistently seen to do — without that, a failed or interrupted batch run
leaks one hidden `iexplore.exe` per file.

### 9.6 Pros / cons

| Criterion | `htmlfile` (current) | Live IE (legacy) |
|---|---|---|
| BEHAVIOR token | Stripped — needs `PreParseBehaviors` workaround | Survives on `getAttribute("style")` natively |
| Element-type detection strategy | Positional hash-walk (fragile to extra tokens — Sec. 9.4) | Legacy itself uses per-type substring whitelist (robust, but exhaustive-list maintenance) |
| Speed | Fast — no rendering, no page load | Slower — full page load/render per file |
| OS/machine dependency | MSHTML component only (ships with Windows regardless of IE) | Needs a real, COM-registered IE — retired from Windows 10 (Feb 2023), disabled by default in Windows 11, the very OS versions this tool targets (root README) |
| Process hygiene | None needed — GC'd COM object | Must explicitly `Quit`/release on every exit path or leak hidden `iexplore.exe` |
| Hang risk | None — `.write()` is synchronous | Wait loop can hang on a security/ActiveX-block dialog; legacy has no timeout, the experimental variant adds one (Sec. 9.7) |
| Encoding control | Explicit — forced `Windows-1250` via `ADODB.Stream` | Implicit — IE auto-detects from the page/system locale |
| Live side effects | None — inert parse, no behaviors attached | Real navigation may attempt to attach Honeywell/HSC ActiveX behavior components, which plausibly requires the Experion HMIWeb client to be installed |
| Determinism | High | Lower (real browser page-load, external dependencies) |

### 9.7 Where the test variant lives

`src/experimental/V6_IEParser/` implements Sec. 9.3's change as a drop-in
4-module replacement for `modV6Dom.bas`, `modV6Traversal.bas`,
`modV6Main.bas`, and `modV6Globals.bas`, assembled with the five untouched
`modV6*` engine modules plus the two shared companions — see that folder's
`README.md` for the exact module list, assembly steps, and a fuller
write-up of the risks in Sec. 9.6. It adds one hardening beyond a literal
legacy port: a 30-second `Timer`-based timeout on the `ReadyState` wait
loop, since legacy's own unbounded version is a real hang risk on exactly
the kind of ActiveX/behavior-heavy page this tool parses.

Output contract is unchanged — same `.pdix` JSON via the same untouched
`WritePdixFile`, same Report.xlsx, same capability matrix as the rest of
V6. Only the DOM-acquisition layer differs.

**Not executed end-to-end**, for the same reason as the Sec. 0.6 shape-object
patch: this environment has no Windows/Excel/IE to run VBA against.
Verified statically only — read against legacy's proven behavior, against
`src/modular/modV6*.bas`'s current code, and by confirming (via grep) that
nothing outside the four replaced modules references the removed globals.
**Needs a real Windows run, against `samples/FCC3112/FCC3112.htm` diffed
against both `FCC3112_reference.pdix` and modular V6's own output, before
this can be trusted.**

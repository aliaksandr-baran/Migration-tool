# Experimental — V6 with the Legacy (live-IE) Parser

This is a **test/proof-of-concept variant** of the modular V6 build
(`src/modular/`) that swaps only the DOM-acquisition layer: instead of
building an in-process MSHTML document with `CreateObject("htmlfile")`, it
drives a hidden, live Internet Explorer instance
(`CreateObject("InternetExplorer.Application")` + `.navigate`) exactly the
way the original ProcessBook-SDK tool did — see
[`archive/legacy/init.txt`](../../../archive/legacy/init.txt),
`init_screen()`, lines 198-224.

**Scope and constraints are unchanged from V6**: same capability matrix
(README.md), same `.pdix` JSON output format, same Report.xlsx audit
workbook. This variant does **not** revert to legacy's ProcessBook
`Display.Symbols.Add` output model — it still ends in a PI Vision `.pdix`
file, produced by the same untouched `WritePdixFile` used everywhere else
in this repo. Only *how the DOM is obtained* changes. See
[`ANALYSIS.md`](../../../ANALYSIS.md) Sec. 9 for the full parser comparison
this variant is based on.

## Module map

Nine engine modules + two shared companions, same shape as
`src/modular/`'s documented build — **four** files come from this folder,
the rest are pulled unchanged from `src/modular/`:

| Module                | Source                    | Changed? |
|------------------------|---------------------------|----------|
| `modV6Globals.bas`    | **this folder**            | Yes — `g_dictBehaviors` replaced by `g_objIE` |
| `modV6Dom.bas`        | **this folder**            | Yes — `LoadHtmlDom` now drives live IE; `PreParseBehaviors`/`ExtractAttrValue` removed; new `QuitIE` |
| `modV6Traversal.bas`  | **this folder**            | Yes — `DetectElementType` drops the `g_dictBehaviors` lookup stage |
| `modV6Main.bas`       | **this folder**            | Yes — pipeline drops the CP1250-read + pre-parse steps; adds `QuitIE` on every exit path |
| `modV6FileIO.bas`     | `src/modular/`             | No |
| `modV6Convert.bas`    | `src/modular/`             | No |
| `modV6Pdix.bas`       | `src/modular/`             | No |
| `modV6Report.bas`     | `src/modular/`             | No |
| `modV6Helpers.bas`    | `src/modular/`             | No |
| `modConfig.bas`       | `src/` (shared companion)  | No |
| `modInit_V4.bas`      | `src/` (shared companion)  | No |

11 modules total, identical count/shape to the documented modular V6 build.

## How to assemble and run

1. Open `config/Experion.xlsx` in Excel (enable macros).
2. Import the 4 modules from **this folder**.
3. Import `modV6Convert.bas`, `modV6Pdix.bas`, `modV6Report.bas`,
   `modV6Helpers.bas`, `modV6FileIO.bas` from `src/modular/`.
4. Import `modConfig.bas` and `modInit_V4.bas` from `src/`.
5. Run the `RunMigration` macro.

> ⚠️ Do not also import `src/modular/modV6Dom.bas`, `modV6Traversal.bas`,
> `modV6Main.bas`, or `modV6Globals.bas` — this folder's copies replace
> them; importing both collides on duplicate procedure/module names.

## Why this is possible with a 4-module change

`TraverseNode`, `MergeProperties`, `ReadOwnProperties` (besides element-type
detection), `ConvertLeaf`/`ConvertXxxToSymbol`, and `WritePdixFile` never
call `CreateObject("htmlfile")` or IE directly — they only call standard
MSHTML node methods (`getElementById`, `.Children`, `.getAttribute`,
`.innerText`, `.tagName`) on whatever `objDoc` they're handed. `objIE.document`
and `CreateObject("htmlfile")` are both plain MSHTML `HTMLDocument` objects,
so the entire traversal/conversion/PDIX-serialization engine is parser-source
-agnostic by construction. This is also why V6's own code already credits
the traversal algorithm to legacy (`modV6Traversal.bas`'s `TraverseNode`
docstring: *"legacy read_html logic"*) — only the DOM's origin changes here,
not the walk.

## What actually changes, precisely

- **`PreParseBehaviors` / `ExtractAttrValue` / `g_dictBehaviors` are gone.**
  They existed solely to recover the `behavior:url(#HDXVectorFactory#...)`
  CSS token, which `CreateObject("htmlfile")` strips before it's queryable
  (documented since `archive/v2/HTM2JSON.txt`, "BLOCK 2a: PRE-PARSE
  BEHAVIOR"). A live-rendered IE document does not strip it — confirmed by
  legacy's own `read_html`, which reads `colStyles("behavior")` straight off
  `getAttribute("style")` with no pre-pass. `DetectElementType`'s old
  "Stage 2 (rarely survives MSHTML)" is promoted to the primary path.
- **`ExtractBehaviorType` itself (the 2-hash-window walker) is unchanged**
  and still has its known blind spot on BEHAVIOR strings with 3+ `#` tokens
  (shapelink, `ANALYSIS.md` Sec. 0.2) — Stage 0's class-based check is what
  actually covers that case in both builds. Swapping the DOM source fixes
  the *lost-text* problem, not the extractor's hash-counting logic.
- **`LoadHtmlDom` now takes a file path, not an HTML string**, and returns
  `g_objIE.document` after a bounded wait for `ReadyState = 4` (`.Busy`
  checked too). `g_objIE` is a new global (`modV6Globals.bas`) that MUST
  outlive every use of the returned document — it is released via the new
  `QuitIE`, called only after all PDIX/report writes finish, and also from
  every early-exit and error path so a failed run doesn't leave a hidden
  `iexplore.exe` behind.
- **The CP1250 `ADODB.Stream` read in `modV6FileIO.bas::ReadHtmFile` is no
  longer used for DOM purposes** (IE opens the file itself). That module is
  untouched and left in the module list only because `PromptForHtmFile`
  lives there too.

## Known risks / limitations of this variant specifically

These are *not* present in the production `src/modular/` V6 build; they are
the price of matching legacy's approach, flagged here rather than silently
left for a Windows run to discover:

- **IE availability.** `CreateObject("InternetExplorer.Application")`
  requires a real, COM-registered Internet Explorer. IE was retired from
  Windows 10 in February 2023 and is disabled by default in Windows 11 —
  this call may simply fail on the target machines named in the root
  README (`Windows 10/11`), even though `CreateObject("htmlfile")` (plain
  MSHTML, no IE shell needed) keeps working there.
- **Encoding is no longer pinned.** The modular build forces `Windows-1250`
  explicitly (`ADODB.Stream`). Here, IE auto-detects the page's encoding
  (`<meta charset>`/`http-equiv`, else system locale). On a non-Slovak/Czech
  locale machine this could silently decode differently than the production
  build does for the same file.
- **Live behaviors/ActiveX may actually try to attach.** Unlike an inert
  `.write()`-loaded document, a real navigation asks IE to render the page,
  which means it will attempt to instantiate whatever `behavior:url(#...)`
  components the page references (`HDXVectorFactory`, `HSCIndicatorBehavior`,
  `BindingBehavior`, ...) — Honeywell/HSC-specific IE behavior components
  tied to the Experion HMIWeb client. The production build's `.write()`
  load deliberately never attempts this. Whether this changes parsed output
  or just risks failing quietly if the machine lacks the Experion client is
  untested here.
- **Timeout added, not from legacy.** Legacy's own wait loop
  (`Do While ReadyState <> READYSTATE_COMPLETE : DoEvents : Loop`) has no
  escape hatch and can hang forever on a security-zone or blocked-content
  prompt for a local file navigation. This variant adds a 30s
  `Timer`-based bail-out (`IE_READY_TIMEOUT_SEC` in `modV6Dom.bas`) so a
  stuck run fails with a message instead of hanging `RunMigration`.
- **Process hygiene.** A live IE instance is a real OS process, not a
  lightweight in-proc COM object — `QuitIE` must run on every exit path or
  a failed batch leaks hidden `iexplore.exe` processes. Verify this in
  Task Manager during testing, especially after a forced/interrupted run.

## Verification status

**Not executed end-to-end.** Like the V6 shape-object patch (`ANALYSIS.md`
Sec. 0.6), this sandbox has no Windows/Excel/IE to run VBA against. This
variant was verified statically only: read against `archive/legacy`'s
proven working code, against `src/modular/modV6*.bas`'s current behavior,
and by tracing every call site of the removed globals/functions to confirm
nothing outside the four replaced modules references them. **Run this on a
real Windows workstation against `samples/FCC3112/FCC3112.htm` and diff the
resulting `.pdix` against `samples/FCC3112/FCC3112_reference.pdix` (and
against modular V6's own output for the same file) before relying on it.**

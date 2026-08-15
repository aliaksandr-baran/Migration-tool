# HTM → PDIX Migration Tool

Converts Honeywell Experion DCS operator screens (`.htm`) to OSIsoft PI Vision display files (`.pdix` JSON).

**Language:** VBA (Microsoft Excel 2016+, Windows 10/11)  
**Active version:** V6.0 — V5's recursive leaf-only migration, group-and-rotate,
polygon/wedge/roundrect support, **plus shape-object (`.sha` shapelink) migration**  
**Branch:** `feature/v5-full-migration`

V5 is preserved unmodified alongside V6 (same convention as V4 before it) —
see `ANALYSIS.md` for what changed and why.

---

## Two Build Variants

The tool ships in two interchangeable packagings of the same procedure set,
for both V6 (active) and the preserved V5 baseline:

| Build        | Location        | Files | Use when…                                    |
|--------------|-----------------|-------|----------------------------------------------|
| **Combined** | `src/combined/` | 1 per version | You want a single *File → Import* (deployment, "just run it") |
| **Modular**  | `src/modular/`  | 9 engine + 2 shared companions, per version | You want to read/document/edit one concern at a time |

> ⚠️ Import **one** build of **one** version only — never mix V5/V6 or
> combined/modular in the same project (duplicate procedure names collide).
> See each folder's `README.md` for the module map.

The files directly under `src/` (`MigrationTool_V6_FULL.bas` + `modConfig.bas` +
`modInit_V4.bas`) are the original V6 source the two builds are generated from.
(`MigrationTool_V5_FULL.bas` is the equivalent V5 source, preserved as-is.)

### Experimental: legacy-style parser

`src/experimental/V6_IEParser/` is a **test-only**, unofficial third variant
that swaps V6's DOM-acquisition layer for the live-IE automation the
original ProcessBook-SDK tool used (`archive/legacy/`), instead of the
in-process MSHTML (`CreateObject("htmlfile")`) the two build variants above
use. Same `.pdix` output contract and capability matrix as V6 — only how
the DOM is obtained changes. See `ANALYSIS.md` §9 for the full comparison
and `src/experimental/V6_IEParser/README.md` for assembly steps and known
risks. Not verified end-to-end (no Windows/Excel/IE available to test
against) — read the risks section before relying on it.

## Quick Start (V6)

**Combined build (simplest):**
1. Open `config/Experion.xlsx` in Excel (enable macros)
2. VBA editor (Alt+F11) → File → Import → `src/combined/MigrationToolV6_AllInOne.bas`
3. Run the `RunMigration` macro
4. Select an HTM file from `samples/` when prompted
5. Output lands in a dated `Output_Migration_YYYY-MM-DD\` folder next to the HTM

**Modular build:** import the 9 `modV6*.bas` engine modules plus `modConfig.bas`
and `modInit_V4.bas` from `src/modular/` instead (see `src/modular/README.md`),
then run `RunMigration`.

Two files are produced:
- `<basename>.pdix` — PI Vision import file (UTF-8 JSON)
- `<basename>_Report.xlsx` — audit workbook (Summary / Errors / Mapping / TreeView)

---

## Repository Structure

```
src/                              Active VBA source code
  MigrationTool_V6_FULL.bas       V6 engine (V5 + shape-object migration)
  MigrationTool_V5_FULL.bas       V5 baseline (preserved, do not modify)
  MigrationTool_V4_FULL.bas       V4 baseline (preserved, do not modify)
  modConfig.bas                   Config loader (Inputs/Screens/Styles/HDX)
  modInit_V4.bas                  Output folder + Report.xlsx creation
  combined/                       Build A: single-module fusion (1 file per version)
  modular/                        Build B: one module per concern (9 engine + 2 shared, per version)
  experimental/V6_IEParser/       Test-only: V6 with legacy's live-IE parser instead of MSHTML (see ANALYSIS.md §9)

config/
  Experion.xlsx                   Configuration workbook

samples/                          Test inputs + verified reference outputs
  FCC3112/  (FCC3112.htm, FCC3112_files/, FCC3112_reference.pdix, FCC3112.png)
  FCC3201/  (FCC3201.htm, FCC3201_files/, FCC3201_reference.pdix, FCC3201.png)
  display_46077_reference.pdix    Used to reverse-engineer PIV canvas constants

output/                           Latest tool-run results

docs/
  Doc_V5_EN|SK|RU.md / .tex       V5 technical reference (3 languages, MD + LaTeX)
  Doc_V4_EN.md                    V4 baseline reference (preserved)
  Project_Analysis.md             Project overview (Belarusian)
  Project_Analysis_EN.md          Project overview (English)
  Semester_Project_Guide.md       File index / guide
  v4/                             V4 doc translations (EN/SK/RU .tex + .pdf, Layman)
  presentation/                   Defense materials (slides, poster, blog, archive)

archive/                          Reference-only history (not built)
  v1/ v2/ v3/ v4/                 Earlier tool versions (incl. version4.xlsm)
  legacy/                         Original ProcessBook-SDK VBA fragments
  old_outputs/                    Earlier PDIX outputs
  tests/                          Test fixtures (grey_rectangle, display_45873, screenshots)
  workbooks/                      Archived Experion.xlsx copies

.gitignore                        Ignores build artifacts, caches, OS junk
ANALYSIS.md                       Gap analysis and V5/V6 status
README.md                         This file
```

## Documentation

The V5 technical reference is available in **three languages**, each as Markdown
(for reading on GitHub) and LaTeX (for a printable PDF via `pdflatex`). It still
applies to V6 — the traversal/coordinate/rotation architecture is unchanged;
V6 only adds shape-object migration, which is documented in `ANALYSIS.md`
and this README (not yet translated into the LaTeX set below):

| Language | Markdown            | LaTeX                | Notes                          |
|----------|---------------------|----------------------|--------------------------------|
| English  | `docs/Doc_V5_EN.md` | `docs/Doc_V5_EN.tex` | Canonical / most detailed      |
| Slovak   | `docs/Doc_V5_SK.md` | `docs/Doc_V5_SK.tex` | `babel` slovak                 |
| Russian  | `docs/Doc_V5_RU.md` | `docs/Doc_V5_RU.tex` | `babel` russian, T2A Cyrillic  |

Build a PDF: `pdflatex docs/Doc_V5_EN.tex` (run twice for the table of contents).
The `.tex` files need a standard TeX distribution (TeX Live / MiKTeX) with the
`babel`, `listings`, `longtable`, `underscore` and `hyperref` packages.

---

## Capability Matrix

| Object Type       | V4.3     | V5.0     | V6.0     | Notes                                    |
|-------------------|----------|----------|----------|-------------------------------------------|
| Lines             | ✅        | ✅        | ✅        |                                          |
| Polylines         | ✅        | ✅        | ✅        |                                          |
| Rectangles        | ✅        | ✅        | ✅        |                                          |
| Ellipses          | ✅        | ✅        | ✅        |                                          |
| Polygons          | ❌        | ✅        | ✅        | Valve bodies, triangles, closed shapes   |
| Roundrects        | ❌        | ✅        | ✅        | Mapped to `rectangle` (PDIX has no roundrect) |
| Wedge             | ❌        | ✅        | ✅        | Approximated as polygon                  |
| Static text       | ⚠️ wrong type | ✅   | ✅        | Fixed: `statictext`, correct JSON fields |
| Rotation          | ❌        | ✅        | ✅        | Group-and-rotate model (legacy-matching) |
| Shape objects (`.sha`) | ❌   | ❌        | ✅        | HSC shapelink refs (valve bodies, GSH nav icons, page/ack buttons); composite shapes already decomposed via V5's recursion, leaf shapes now get a bounding-box `rectangle` placeholder instead of vanishing as `UNSUPPORTED` |
| Value (live data) | ❌        | ❌        | ❌        | Deferred — binding chain not yet parsed  |
| Vertical gauge    | ❌        | ❌        | ❌        | Deferred                                 |
| Multistate        | ❌        | ❌        | ❌        | Deferred                                 |

---

## Architecture Summary (V5 / V6)

V6 reuses V5's architecture unchanged (traversal, coordinates, rotation,
colour handling) and adds shape-object detection + a placeholder converter
on top — see "V6 — Shape-Object Migration" in `ANALYSIS.md` for the details.

```
HTM (CP1250)
    │
    ├─ PreParseBehaviors()   extract BEHAVIOR: tokens before MSHTML strips them
    ├─ LoadHtmlDom()         build MSHTML in-process DOM
    ├─ ParseScreenDom()      read canvas size, background color
    ├─ CalculateScaleRatio() uniform scale = min(PIV_W/DCS_W, PIV_H/DCS_H)
    │
    └─ TraverseFromPage()
           │
           TraverseNode()  ← returns Collection of symbol names
                │
                ├─ LEAF (0 DIV children)
                │      ConvertLeaf()  → dispatch to ConvertXxxToSymbol()
                │                       returns symbol name string
                │
                └─ CONTAINER (1+ DIV children)
                       recurse children with rotation reset to 0
                       if container has rotation: EmitGroup(names, rot)
                       return names (or [groupName])
```

**Group-and-rotate rule:** A container node with nonzero rotation wraps its
children's symbols in a PDIX `group` symbol. The group carries the `Rotation`
field; children are emitted with rotation 0. This matches the legacy ProcessBook
SDK model exactly.

See `docs/Doc_V5_EN.md` for the full technical reference.

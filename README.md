# HTM → PDIX Migration Tool

Converts Honeywell Experion DCS operator screens (`.htm`) to OSIsoft PI Vision display files (`.pdix` JSON).

**Language:** VBA (Microsoft Excel 2016+, Windows 10/11)  
**Active version:** V5.0 — recursive leaf-only migration, group-and-rotate, polygon/wedge/roundrect support  
**Branch:** `feature/v5-full-migration`

---

## Two Build Variants

The V5 tool ships in two interchangeable packagings of the **same 91 procedures**:

| Build        | Location        | Files | Use when…                                    |
|--------------|-----------------|-------|----------------------------------------------|
| **Combined** | `src/combined/` | 1     | You want a single *File → Import* (deployment, "just run it") |
| **Modular**  | `src/modular/`  | 11    | You want to read/document/edit one concern at a time |

> ⚠️ Import **one** build only — never both in the same project (duplicate
> procedure names collide). See each folder's `README.md` for the module map.

The files directly under `src/` (`MigrationTool_V5_FULL.bas` + `modConfig.bas` +
`modInit_V4.bas`) are the original V5 source the two builds are generated from.

## Quick Start (V5)

**Combined build (simplest):**
1. Open `config/Experion.xlsx` in Excel (enable macros)
2. VBA editor (Alt+F11) → File → Import → `src/combined/MigrationToolV5_AllInOne.bas`
3. Run the `RunMigration` macro
4. Select an HTM file from `samples/` when prompted
5. Output lands in a dated `Output_Migration_YYYY-MM-DD\` folder next to the HTM

**Modular build:** import all 11 modules from `src/modular/` instead (see
`src/modular/README.md`), then run `RunMigration`.

Two files are produced:
- `<basename>.pdix` — PI Vision import file (UTF-8 JSON)
- `<basename>_Report.xlsx` — audit workbook (Summary / Errors / Mapping / TreeView)

---

## Repository Structure

```
src/                              Active VBA source code
  MigrationTool_V5_FULL.bas       V5 engine (recursive, group-and-rotate)
  MigrationTool_V4_FULL.bas       V4 baseline (preserved, do not modify)
  modConfig.bas                   Config loader (Inputs/Screens/Styles/HDX)
  modInit_V4.bas                  Output folder + Report.xlsx creation
  combined/                       Build A: single-module fusion (1 file)
  modular/                        Build B: one module per concern (11 files)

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
ANALYSIS.md                       Gap analysis and V5 status
README.md                         This file
```

## Documentation

The V5 technical reference is available in **three languages**, each as Markdown
(for reading on GitHub) and LaTeX (for a printable PDF via `pdflatex`):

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

| Object Type       | V4.3     | V5.0     | Notes                                    |
|-------------------|----------|----------|------------------------------------------|
| Lines             | ✅        | ✅        |                                          |
| Polylines         | ✅        | ✅        |                                          |
| Rectangles        | ✅        | ✅        |                                          |
| Ellipses          | ✅        | ✅        |                                          |
| Polygons          | ❌        | ✅        | Valve bodies, triangles, closed shapes   |
| Roundrects        | ❌        | ✅        | Mapped to `rectangle` (PDIX has no roundrect) |
| Wedge             | ❌        | ✅        | Approximated as polygon                  |
| Static text       | ⚠️ wrong type | ✅   | Fixed: `statictext`, correct JSON fields |
| Rotation          | ❌        | ✅        | Group-and-rotate model (legacy-matching) |
| Value (live data) | ❌        | ❌        | Deferred — binding chain not yet parsed  |
| Vertical gauge    | ❌        | ❌        | Deferred                                 |
| Multistate        | ❌        | ❌        | Deferred                                 |

---

## Architecture Summary (V5)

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

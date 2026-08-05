# Modular (One-Module-Per-Concern) Builds — V6 (active) and V5

This is the **split** build of the migration tool: each functional concern
lives in its own `.bas` module. Use this build when you want to read, document,
or edit one piece at a time.

Both V6 (active) and V5 (preserved baseline) module sets live in this folder
side by side — `modV6*.bas` and `modV5*.bas`. They share the two version-agnostic
companion modules (`modConfig.bas`, `modInit_V4.bas`), so **import only one
version's engine modules plus the two companions**; never mix `modV5*` and
`modV6*` engine modules in the same project (duplicate procedure names collide).

## V6 — what's new

V6 adds migration for HSC **shape objects** (`class="hsc.shape.1"`, `.sha`
library references: valve bodies, GSH navigation icons, page/ack
push-buttons), which V5 silently dropped as `UNSUPPORTED` whenever a shape
had no decomposable DOM children. See the root [`README.md`](../../README.md)
Capability Matrix and [`ANALYSIS.md`](../../ANALYSIS.md) for the full
write-up. The change touches exactly three modules:

| Module              | Change                                                                 |
|----------------------|-------------------------------------------------------------------------|
| `modV6Globals.bas`   | New `TYPE_SHAPE` constant.                                             |
| `modV6Traversal.bas` | `ReadOwnProperties`/`DetectElementType` now read the element's CSS class and classify `hsc.shape.*` nodes as `TYPE_SHAPE`, independent of the (fragile) BEHAVIOR-token parse. |
| `modV6Convert.bas`   | New `ConvertShapeToSymbol()` — emits a bounding-box `rectangle` placeholder (same approximation rationale as roundrect/wedge) with a Mapping-sheet note, for shapes that reach the traversal as a bare leaf. |

Every other module (`modV6Main`, `modV6FileIO`, `modV6Dom`, `modV6Pdix`,
`modV6Report`, `modV6Helpers`) is otherwise identical to its V5 counterpart.

## Module map (V6)

Import **all** of the following modules (Alt+F11 → *File → Import File…*):

| Module                | Concern                                                                 |
|-----------------------|-------------------------------------------------------------------------|
| `modV6Globals.bas`    | **Shared state + constants.** All `g_*` variables and constants, `Public` so every other module can read/write them. |
| `modV6Main.bas`       | `RunMigration` entry point and the 13-step pipeline orchestration.       |
| `modV6FileIO.bas`     | HTM read (CP1250) and PDIX write (UTF-8, no BOM).                        |
| `modV6Dom.bas`        | `PreParseBehaviors`, MSHTML DOM load, canvas size, scale-ratio.          |
| `modV6Traversal.bas`  | Recursive `TraverseNode`, property inheritance, group-and-rotate, element-type detection (incl. shape-object class detection). |
| `modV6Convert.bas`    | Leaf conversion: line/polyline, rect, oval, polygon, wedge, shape, text/value. |
| `modV6Pdix.bas`       | PDIX envelope builder (wraps symbols in the PI Vision display JSON).      |
| `modV6Report.bas`     | TreeView / Mapping / Errors / Summary sheet population.                  |
| `modV6Helpers.bas`    | Number/string coercion, JSON escape, colour normalisation, HDX/CSS parsing. |
| `modConfig.bas`       | Configuration loader (reads Inputs/Screens/Styles/HDX sheets).           |
| `modInit_V4.bas`      | Output folder + Report.xlsx lifecycle; sheet/status constants.           |

11 modules total (9 engine modules + 2 companions). Swap `modV6*` for `modV5*`
throughout to run the preserved V5 baseline instead.

## Dependency model

```
                 ┌──────────────────┐
                 │  modV6Globals    │  ← all shared state + constants (Public)
                 └────────▲─────────┘
                          │ read / write
   ┌───────────┬──────────┼───────────┬───────────┬───────────┐
 modV6Main  modV6Dom  modV6Traversal modV6Convert modV6Pdix  modV6Report
   │           │          │             │            │          │
   └───────────┴──────────┴──── modV6Helpers ────────┴──────────┘
                          │
                  modConfig + modInit_V4
```

Because the engine was split out of a single module, every shared variable was
promoted from `Private` to `Public` in `modV6Globals`, and every procedure was
made `Public` so it can be called across module boundaries.

## When to use this build

- **Documentation / teaching** — describe each module independently.
- **Editing / review** — smaller files, clearer responsibility boundaries.

## Relationship to the combined build

`src/combined/MigrationToolV6_AllInOne.bas` is the same procedures fused into
one module. Functionally identical.

> ⚠️ **Do not import both builds into the same project** — duplicate procedure
> names would collide. Pick one.

## How to run

1. Open `config/Experion.xlsx` in Excel (enable macros).
2. Import the 9 `modV6*.bas` engine modules plus `modConfig.bas` and
   `modInit_V4.bas` (11 files total).
3. Run the `RunMigration` macro.

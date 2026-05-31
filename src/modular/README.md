# V5 — Modular (One-Module-Per-Concern) Build

This is the **split** build of the V5 migration tool: each functional concern
lives in its own `.bas` module. Use this build when you want to read, document,
or describe one piece at a time.

## Module map

Import **all** of the following modules (Alt+F11 → *File → Import File…*):

| Module                | Concern                                                                 |
|-----------------------|-------------------------------------------------------------------------|
| `modV5Globals.bas`    | **Shared state + constants.** All `g_*` variables and constants, `Public` so every other module can read/write them. |
| `modV5Main.bas`       | `RunMigration` entry point and the 13-step pipeline orchestration.       |
| `modV5FileIO.bas`     | HTM read (CP1250) and PDIX write (UTF-8, no BOM).                        |
| `modV5Dom.bas`        | `PreParseBehaviors`, MSHTML DOM load, canvas size, scale-ratio.          |
| `modV5Traversal.bas`  | Recursive `TraverseNode`, property inheritance, group-and-rotate.        |
| `modV5Convert.bas`    | Leaf conversion: line/polyline, rect, oval, polygon, wedge, text/value.  |
| `modV5Pdix.bas`       | PDIX envelope builder (wraps symbols in the PI Vision display JSON).      |
| `modV5Report.bas`     | TreeView / Mapping / Errors / Summary sheet population.                  |
| `modV5Helpers.bas`    | Number/string coercion, JSON escape, colour normalisation, HDX/CSS parsing. |
| `modConfig.bas`       | Configuration loader (reads Inputs/Screens/Styles/HDX sheets).           |
| `modInit_V4.bas`      | Output folder + Report.xlsx lifecycle; sheet/status constants.           |

11 modules total (9 engine modules + 2 companions).

## Dependency model

```
                 ┌──────────────────┐
                 │  modV5Globals    │  ← all shared state + constants (Public)
                 └────────▲─────────┘
                          │ read / write
   ┌───────────┬──────────┼───────────┬───────────┬───────────┐
 modV5Main  modV5Dom  modV5Traversal modV5Convert modV5Pdix  modV5Report
   │           │          │             │            │          │
   └───────────┴──────────┴──── modV5Helpers ────────┴──────────┘
                          │
                  modConfig + modInit_V4
```

Because the engine was split out of a single module, every shared variable was
promoted from `Private` to `Public` in `modV5Globals`, and every procedure was
made `Public` so it can be called across module boundaries.

## When to use this build

- **Documentation / teaching** — describe each module independently.
- **Editing / review** — smaller files, clearer responsibility boundaries.

## Relationship to the combined build

`src/combined/MigrationToolV5_AllInOne.bas` is the same 91 procedures fused into
one module. Functionally identical.

> ⚠️ **Do not import both builds into the same project** — duplicate procedure
> names would collide. Pick one.

## How to run

1. Open `config/Experion.xlsx` in Excel (enable macros).
2. Import all 11 modules listed above.
3. Run the `RunMigration` macro.

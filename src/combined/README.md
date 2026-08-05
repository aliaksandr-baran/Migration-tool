# Combined (Single-Module) Builds — V6 (active) and V5

This folder holds the **all-in-one** packaging of the migration tool: every
module fused into a single importable `.bas` file.

| File                              | Contains                                                              | Status |
|------------------------------------|------------------------------------------------------------------------|--------|
| `MigrationToolV6_AllInOne.bas`     | V6 engine (V5 + shape-object migration) + config loader + report lifecycle | **Active** |
| `MigrationToolV5_AllInOne.bas`     | V5 engine + config loader + report lifecycle                          | Preserved baseline |

V6 adds migration for HSC **shape objects** (`class="hsc.shape.1"`, `.sha`
library references: valve bodies, GSH navigation icons, page/ack
push-buttons) that V5 silently dropped as `UNSUPPORTED`. See the root
[`README.md`](../../README.md) Capability Matrix and
[`ANALYSIS.md`](../../ANALYSIS.md) for the full write-up. V5 is unmodified
and kept for reference/rollback — use it only if you need to reproduce a
pre-shape-migration result.

## When to use this build

- **Deployment / hand-off** — drop the whole tool into a workbook with a single
  *File → Import* in the VBA editor (Alt+F11).
- **Technical / "just run it"** — no need to manage nine separate files.

## How to import

1. Open `config/Experion.xlsx` in Excel (enable macros).
2. VBA editor (Alt+F11) → *File → Import File…* → select
   `MigrationToolV6_AllInOne.bas` (use the V5 file instead only if you
   deliberately want the pre-shape-migration baseline).
3. Run the `RunMigration` macro.

> ⚠️ Import **one** file only — never both V5 and V6 (or combined + modular)
> in the same project. They define the same procedure names and would collide.

## Relationship to the modular build

Each combined file is generated to be **functionally identical** to its
counterpart in `src/modular/`. Same procedures, same behaviour. The only
difference is packaging:

- **Combined** — everything in one module (state is module-`Private`).
- **Modular** — split across nine engine modules (state is `Public` in
  `modV6Globals` / `modV5Globals`).

## Layout inside the file

1. **Declarations** — all module-level constants and state, gathered at the top
   (required by VBA: declarations must precede the first procedure):
   - from `MigrationTool_V6_FULL` (PIV canvas constants, type markers, traversal state)
   - from `modConfig` (configuration globals + defaults)
   - from `modInit_V4` (report workbook handles, sheet/status constants)
2. **Procedures** — grouped by their original module, in pipeline order.

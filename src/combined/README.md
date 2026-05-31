# V5 — Combined (Single-Module) Build

This is the **all-in-one** build of the V5 migration tool: the three V5 modules
fused into a single importable `.bas` file.

| File                          | Contains                                                        |
|-------------------------------|-----------------------------------------------------------------|
| `MigrationToolV5_AllInOne.bas`| Engine + configuration loader + output/report lifecycle — one module |

## When to use this build

- **Deployment / hand-off** — drop the whole tool into a workbook with a single
  *File → Import* in the VBA editor (Alt+F11).
- **Technical / "just run it"** — no need to manage nine separate files.

## How to import

1. Open `config/Experion.xlsx` in Excel (enable macros).
2. VBA editor (Alt+F11) → *File → Import File…* → select
   `MigrationToolV5_AllInOne.bas`.
3. Run the `RunMigration` macro.

## Relationship to the modular build

This file is generated to be **functionally identical** to `src/modular/`.
Same 91 procedures, same behaviour. The only difference is packaging:

- **Combined** — everything in one module (state is module-`Private`).
- **Modular** — split across nine modules (state is `Public` in `modV5Globals`).

> ⚠️ **Do not import both builds into the same project.** They define the same
> procedure names and would collide. Pick one.

## Layout inside the file

1. **Declarations** — all module-level constants and state, gathered at the top
   (required by VBA: declarations must precede the first procedure):
   - from `MigrationTool_V5_FULL` (PIV canvas constants, type markers, traversal state)
   - from `modConfig` (configuration globals + defaults)
   - from `modInit_V4` (report workbook handles, sheet/status constants)
2. **Procedures** — grouped by their original module, in pipeline order.

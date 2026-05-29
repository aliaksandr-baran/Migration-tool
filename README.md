# HTM → PDIX Migration Tool

Converts Honeywell Experion DCS operator screens (`.htm`) to OSIsoft PI Vision display files (`.pdix` JSON).

**Language:** VBA (Microsoft Excel 2016+, Windows 10/11)  
**Status:** V4.3 — static geometry migrated, live data not yet connected

---

## Quick Start

1. Open `config/Experion.xlsx` in Excel (enable macros)
2. Import the 3 VBA modules from `src/` into the VBA editor (Alt+F11 → File → Import)
3. Run the `RunMigration` macro
4. Select an HTM file from `samples/` when prompted
5. Output appears in a dated folder next to the source HTM

---

## Repository Structure

```
src/                         Active VBA source code (3 modules)
samples/FCC3112/             Test screen 1: input HTM + reference PDIX
samples/FCC3201/             Test screen 2: input HTM + reference PDIX
output/                      Last tool run results
config/Experion.xlsx         Configuration workbook (sheets: Inputs, Screens, Styles, HDX)
docs/                        Technical documentation
archive/                     Old versions (v1, v2, v3, legacy)
ANALYSIS.md                  Detailed gap analysis: what works, what is missing
```

## Current Capability

| Object Type     | Status |
|-----------------|--------|
| Lines           | ✅ Working |
| Polylines       | ✅ Working |
| Rectangles      | ✅ Working |
| Ellipses        | ✅ Working |
| Polygons        | ❌ Not implemented |
| Roundrects      | ❌ Not mapped (one-line fix) |
| Static text     | ⚠️ Wrong type name (`"text"` instead of `"statictext"`) |
| Value (live data)| ❌ Not implemented — no PI tag binding |
| Vertical gauge  | ❌ Not implemented |

See `ANALYSIS.md` for full details and fix priorities.

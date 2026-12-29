# Export Category Parameters for Revit

Exports every parameter of every element of the categories you tick to one Excel workbook. A free script for
RevitPythonShell.

![The window and the bill of quantities, shown with an invented demo project](docs/export-category-parameters.png)

[Watch the video (80 seconds, with voice and subtitles)](docs/export-category-parameters.mp4)

## What you get

| Sheet | Contents |
|---|---|
| Summary | What was exported, the result of the checks, a linked list of the sheets |
| Checks | Elements in Revit against rows in Excel, and other PASS / FAIL checks |
| One sheet per category | One row per element, units in the header, numbers as numbers. Optional: level, host, room, group, coordinates, IFC class |
| Bill of quantities | One line per category, family, type and size, with live Excel formulas |
| Data Quality | Repeated marks, possible duplicates, elements without a level, zero quantities, with ElementIDs |
| Parameter Index | How many elements have a value, for every parameter |
| Value Counts | Elements per value |
| Material Takeoff (option) | Area and volume per material |
| Type Catalogue (option) | A 3D picture of every type |

Linked models, active view, selection, and filters by phase, workset and design option are supported. Two more layouts
put everything on one sheet, or use a header layout for re-import tools.

## Install and run

1. Install [RevitPythonShell](https://github.com/architecture-building-systems/revitpythonshell) for your Revit version. Its page
   lists Revit 2018 to 2026 (December 2026); for Revit 2027, check there first.
2. Download `AVA_CategoryParameterExport.py`. No other file is needed, and Excel does not have to be installed.
3. In Revit, open the RevitPythonShell editor, load the file and run it.
4. Tick the categories, choose where to save, click **Export**.

## Before you rely on it

| Topic | State |
|---|---|
| Revit versions | Written for Revit 2022 to 2027. Used in a real Revit only in 2025 so far; the other versions are tested against a simulated API. Version 1.5.2 itself has had simulated tests only |
| Your model | The export reads values and changes nothing. The Type Catalogue pictures need a temporary 3D view, which is rolled back at the end; the Checks sheet says so |
| Rounding | Parameter values are rounded to 2 decimals unless you choose otherwise. Quantities in the bill are not rounded |
| Bill of quantities | The unit per category (m, m², pcs) is a default of the tool, listed on the Method sheet. Check it against your own rules of measurement |
| Speed | One real run: 15,956 elements in 2 min 39 s in Revit 2025, of which 82 s were 55 type pictures (version 1.5.1) |
| Language | English window. Names and values come out as Revit shows them |

Found a problem? Open an issue with your Revit version and the `.log.txt` file that is saved next to the workbook. Remove
project names from it first.

## Tests

The tests run the real script in IronPython 2.7 and 3.4 on Mono against a simulated Revit API, then recompute the workbook
with separate code.

```bash
IPY27=/path/IronPython.2.7.12 IPY34=/path/IronPython.3.4.1 OUT=/tmp/cpe bash tests/run_all.sh all
```

Needed: Mono, xvfb-run, ImageMagick, LibreOffice, and Python 3 with `openpyxl`, `Pillow` and `parso==0.7.1`.

## Licence

[MIT](LICENSE). Not affiliated with or endorsed by Autodesk. Revit is a trademark of Autodesk, Inc.

# VBA one-click report builder

Takes a CSV of sensor readings (`sample_data.csv`, simulated) and builds, in a few seconds:
- a **Summary** sheet with min / max / mean / count per tag
- one sheet per tag with the cleaned values and a trend chart
- bad-quality and blank readings are skipped

## Try it
1. Open Excel, save a new workbook as `.xlsm`.
2. `Alt+F11` → File → Import File → choose `ReportBuilder.bas`.
3. Run `ImportCsv` and pick `sample_data.csv` (creates the `Data` sheet).
4. Run `BuildReport`.

## Before/after for the portfolio
Take a screenshot of the raw `Data` sheet and of the finished `Summary` plus one tag sheet, and record a 10-15 s screen capture of step 3-4. Time the manual version yourself and quote your own real number, not a guess.

## Status / caveats
Not yet test-run in desktop Excel (written without access to Excel). Expect to fix small things on first run. `BuildReport` deletes sheets named `Summary` or containing `_` (the generated tag sheets) before rebuilding, so keep other sheets' names free of underscores.

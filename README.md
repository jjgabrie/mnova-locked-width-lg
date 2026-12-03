# Mnova Locked Width / L-G

Two standalone [MestReNova (Mnova)](https://mestrelab.com/) JavaScript scripts that copy the
per-line **Width (Hz)** and **L/G shape parameter** from one reference 1D spectrum to every other
1D spectrum in a document, **lock** those parameters, re-run the native fit, and optionally export
the result to Excel.

Built for NMR series where the same peaks are fitted across many spectra -- for example kinetic
isotope effect (KIE) experiments -- where fitting each spectrum by hand is slow and lets linewidth
drift between samples.

```
reference spectrum  ->  per-line Width + L/G
                            |
                            v
every other 1D spectrum  ->  match lines by chemical shift
                            ->  apply Width + L/G
                            ->  lock Width + L/G
                            ->  refit (Center + Height only)
                            ->  TSV report -> Excel worksheet
```

## Why

When a series is fitted manually, every spectrum can end up with a different linewidth and line
shape. That changes peak areas and makes spectra harder to compare. This script makes one spectrum
the template and enforces its line shape everywhere, so only peak position and height refine.

The scripts also avoid a failure mode of naive "keep the tallest peaks" logic: matching is done by
**chemical shift**, so a taller impurity next to the real peak cannot displace it.

## Features

- **Two directions.** `applyLockedWidthLG.qs` uses the **first** 1D spectrum as the template;
  `applyLockedWidthLGFromEnd.qs` uses the **last**. Both are standalone and namespaced, so they can
  be installed side by side.
- **Shift-based matching.** One-to-one assignment to reference lines within a configurable ppm
  tolerance (default `0.5`). Unmatched extras are kept and receive the nearest reference values.
- **Parameter locking.** Width and L/G are locked with Mnova's fit-parameter bitmask, so a later
  refit only changes Center and Height. Verified to survive save + reopen.
- **Hz <-> ppm handling.** Mnova stores linewidth in ppm internally; the scripts convert using each
  spectrum's observe frequency so the Line Fitting table keeps showing Hz.
- **Dynamic reporting.** No fixed peak count: every peak in every region is written, and the Excel
  column count adapts to the widest region.
- **Headless mode.** A CLI entry point (`--nogui --sf`) with config injection and file logging for
  batch runs and regression checks.
- **Audit log.** Every run writes the template values, the line matching per region, and one line
  per processed spectrum.

## Requirements

- Mnova 17.x (developed and validated on 17.0.1). The scripting API is undocumented and
  version-specific, so test on a copy before using an older or newer release.
- Windows for the optional Excel export.
- PowerShell 5.1+ and Excel for the optional worksheet import.

## Install

1. Run `install.cmd` (or copy the two `.qs` files into
   `%APPDATA%\Mestrelab Research S.L\MestReNova\scripts\`).
2. Restart Mnova. The scripts appear under **Scripts**:
   - `applyLockedWidthLG` -- first spectrum is the template
   - `applyLockedWidthLGFromEnd` -- last spectrum is the template
3. **Make a backup copy of your document before the first run.**

If the menu entries are missing, use **Tools -> Script Editor -> Load...**, select the `.qs` file,
choose the function, and press **Run**.

## Configure

All paths are in the `CONFIG` block near the top of each `.qs` file. They default to
`C:\MnovaTools`:

```javascript
var REPORT_TSV      = "C:/MnovaTools/applyLockedWidthLG_report.tsv";
var EXCEL_WORKBOOK  = "C:/MnovaTools/KIE_Analysis.xlsx";
var EXCEL_IMPORTER  = "C:/MnovaTools/applyLockedWidthLG_toExcel.ps1";
```

Create `C:\MnovaTools` (or change the three paths) and copy
`applyLockedWidthLG_toExcel.ps1` there. The report TSV, run log, and optional override file are
written to the same folder.

To skip Excel entirely, set `EXPORT_REPORT = false` (or `PUSH_TO_EXCEL = false` to write only the
TSV). Fitting and locking still work without Excel or PowerShell.

### Tuning

| Setting | Default | Meaning |
|---|---|---|
| `MATCH_TOLERANCE_PPM` | `0.5` | Maximum shift difference for a line to count as the same peak. |
| `PEAK_MATCH_MODE` | `"position"` | Match by chemical shift. Set `"height"` for the legacy tallest-peaks behaviour. |
| `LOCK_WIDTH` / `LOCK_LG` | `true` | Lock the parameters after applying them. |
| `RE_FIT` | `true` | Re-run the native fit after locking. |
| `LEFT_OVER_PEAK_FRACTION` | `0` | Optional height gate for deleting leftovers (`0` = no gate). |

## Run

1. Open the `.mnova` document containing your fitted 1D spectra.
2. **Scripts -> `applyLockedWidthLG`** (or `applyLockedWidthLGFromEnd`).
3. Review the run log and the summary dialog.
4. Press **Ctrl+S** to save the document.

### Headless / batch

`run-headless.cmd` is a drag-and-drop launcher. It writes the chosen document path to
`C:\MnovaTools\applyLockedWidthLG_target.txt` and calls:

```
MestReNova.exe --nogui -w --sf applyLockedWidthLGHeadless
```

The matching entry points are:

- `applyLockedWidthLGHeadless()` -- first spectrum as template
- `applyLockedWidthLGFromEndHeadless()` -- last spectrum as template

The headless run saves the document in place. Set `saveInPlace: false` in the config block to skip
that.

## The Excel report

The importer (`applyLockedWidthLG_toExcel.ps1`) adds a **new dated worksheet** to the workbook,
for example `112026 Data`, with a numeric suffix if the name already exists.

Layout: one block per spectrum, `header | region rows | blank`.

| A | B | C | D | E | F | then per peak |
|---|---|---|---|---|---|---|
| index | region # | name | from | to | error* | `Peak #, ppm, Height, Width (Hz), L/G, Area` |

- The number of peak columns is detected from the data, so regions with more than three peaks work.
- Column A is merged across each block's region rows.
- `Area` is `Peak.integralInPts` (the value shown in Mnova's Line Fitting table).
- `*Error` is intentionally left blank; the workbook's analysis sheet does not use it.

The importer reuses a running Excel instance when possible and writes the table in a single COM
call.

## How it works

1. **Find the reference spectrum.** First (or last) valid 1D spectrum with at least one fit region.
2. **Read its template.** Each line's center (ppm), width, and L/G become the reference for that
   region.
3. **Match each target line.** Compute every candidate/reference pair within the ppm tolerance,
   sort by distance, and assign one-to-one (nearest wins). Matching by position, not height, keeps
   the same physical line in every spectrum.
4. **Rebuild the peak table.** Each matched line is recreated with the reference Width and L/G;
   unmatched lines are kept as-is. This is the "gentle" path: no `setFitRegions`, no region rebuild.
5. **Lock.** Apply the Width and Shape lock flags to every region.
6. **Refit.** Run the native fit per region; Center and Height refine, Width and L/G stay frozen.
7. **Report.** Optionally write the TSV and hand it to the Excel importer.

See [`docs/MNOVA-API-NOTES.md`](docs/MNOVA-API-NOTES.md) for the undocumented API details and the
crash investigation behind the gentle path.

## Validation

The gentle path was validated on a **29-spectrum document with 87 fit regions and 0 errors**. The
original rebuild path (`setFitRegions` + native fit) triggered an access violation inside
`Qt6Core.dll` on large multi-spectrum documents, which is why the default path mutates the peak
table directly.

## Repository layout

| File | Purpose |
|---|---|
| `applyLockedWidthLG.qs` | Full-featured script: first spectrum is the template. |
| `applyLockedWidthLGFromEnd.qs` | Standalone reverse variant: last spectrum is the template. |
| `applyLockedWidthLG_toExcel.ps1` | PowerShell / Excel COM importer for the TSV report. |
| `install.cmd` | Copies both `.qs` files into Mnova's scripts folder. |
| `run-headless.cmd` | Drag-and-drop CLI launcher for `--nogui` batch runs. |
| `docs/MNOVA-API-NOTES.md` | API findings, lock bitmask, crash notes. |

## Troubleshooting

| Symptom | Fix |
|---|---|
| "No 1D spectrum with fit regions found" | The document has no fitted regions, or no valid 1D spectra. |
| No Excel sheet created | Check the three paths; make sure Excel is installed and the workbook is not locked. |
| Menu entries missing | Install into `%APPDATA%\Mestrelab Research S.L\MestReNova\scripts\`, then restart Mnova. |
| Values look wrong | Read the run log next to the report TSV; it lists the template and every match. |
| Mnova exits during a headless run | Mnova 17 can exit with code 101 when its license server is unreachable; retry once it is available. |

## Notes and limitations

- Mnova's scripting API is not fully documented and changes between versions. The lock flags and
  property names here were established empirically on 17.0.1. Test on a copy first.
- Only peaks inside fit regions are modified; all other peaks are copied unchanged.
- The scripts assume corresponding regions are in the same order across spectra. If a spectrum has
  a different region layout, lines may not match; the run log flags unmatched lines.
- L/G is the Generalized-Lorentzian shape parameter: `1.00` = pure Lorentzian, `0.00` = pure
  Gaussian, `0.50` = 50/50.

## License

MIT. See [`LICENSE`](LICENSE).

Mnova and MestReNova are trademarks of Mestrelab Research S.L. This project is not affiliated with
or endorsed by Mestrelab.

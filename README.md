# Mnova Locked Width / L-G

Standalone [MestReNova (Mnova)](https://mestrelab.com/) scripts that copy per-line **Width (Hz)** and **L/G** shape parameters from a single reference 1D spectrum to every other 1D spectrum in a document, lock both parameters, refit Center and Height, and optionally export the results to Excel.

Built for NMR series like kinetic isotope effect (KIE) time courses, where fitting each spectrum by hand is slow and lets linewidths drift across the dataset.

```text
reference 1D spectrum  ->  per-line Width + L/G
                                |
                                v
every other 1D spectrum  ->  match lines by chemical shift
                         ->  apply & lock Width + L/G
                         ->  refit (Center + Height only)
                         ->  TSV report -> Excel worksheet
```

## What it does

- **Forward or reverse template:** `applyLockedWidthLG.qs` uses the first 1D spectrum as the reference; `applyLockedWidthLGFromEnd.qs` uses the last. Both are standalone and can be installed together.
- **Shift-based matching:** Pairs lines 1:1 to reference peaks within a configurable ppm tolerance (default `0.5` ppm), so a taller impurity next to a real peak won't displace it. Unmatched extra lines are kept as-is.
- **Locked refitting:** Locks Width and L/G using Mnova's fit-parameter bitmask so `fit()` only refines Center and Height. Locks persist through save and reopen.
- **Automatic Hz/ppm conversion:** Mnova stores linewidth in ppm internally; the scripts convert using each spectrum's observe frequency so the Line Fitting table stays in Hz.
- **Dynamic Excel export:** Handles any number of regions and peaks per region, expanding columns automatically.
- **Headless batching & logging:** Supports `--nogui --sf` CLI runs and writes a per-run audit log with template values, peak matches, and per-spectrum summaries.

## Requirements

- **Mnova 17.x** (developed and tested on 17.0.1). Because Mnova's scripting API is undocumented and version-sensitive, test on a copy before running on another version.
- **Windows**, **PowerShell 5.1+**, and **Excel** (only needed for the optional Excel export).

## Setup

1. Run `install.cmd`, or copy both `.qs` files into `%APPDATA%\Mestrelab Research S.L\MestReNova\scripts\`.
2. Restart Mnova. Both scripts will show up under **Scripts** (`applyLockedWidthLG` and `applyLockedWidthLGFromEnd`).
3. If you want Excel export, create `C:\MnovaTools` and copy `applyLockedWidthLG_toExcel.ps1` into it (or update the paths in the `CONFIG` block near the top of each `.qs` file):

```javascript
var REPORT_TSV     = "C:/MnovaTools/applyLockedWidthLG_report.tsv";
var EXCEL_WORKBOOK = "C:/MnovaTools/KIE_Analysis.xlsx";
var EXCEL_IMPORTER = "C:/MnovaTools/applyLockedWidthLG_toExcel.ps1";
```

To skip Excel, set `EXPORT_REPORT = false` (or `PUSH_TO_EXCEL = false` to write only the TSV). Fitting and locking work without Excel or PowerShell.

If the menu entries don't appear after restarting, run the script via **Tools -> Script Editor -> Load...**. Always test on a backup copy first.

### Key settings

| Setting | Default | Description |
|---|---|---|
| `MATCH_TOLERANCE_PPM` | `0.5` | Max shift difference (ppm) to match a line to a reference peak. |
| `PEAK_MATCH_MODE` | `"position"` | Match by chemical shift (`"height"` restores legacy tallest-peaks behavior). |
| `LOCK_WIDTH` / `LOCK_LG` | `true` | Lock Width and L/G after applying template values. |
| `RE_FIT` | `true` | Re-run native line fitting after locking. |
| `LEFT_OVER_PEAK_FRACTION` | `0` | Optional height threshold for deleting leftover lines (`0` = disabled). |

## Usage

### Interactive (GUI)

1. Open your `.mnova` document containing fitted 1D spectra.
2. Run **Scripts -> `applyLockedWidthLG`** (or `applyLockedWidthLGFromEnd`).
3. Check the summary dialog and run log, then press **Ctrl+S** to save.

### Headless (CLI / batch)

Drag a `.mnova` file onto `run-headless.cmd` (or enter its path when prompted). It writes the target path to `C:\MnovaTools\applyLockedWidthLG_target.txt` and runs:

```cmd
MestReNova.exe --nogui -w --sf applyLockedWidthLGHeadless
```

Available CLI entry points: `applyLockedWidthLGHeadless()` (first spectrum) and `applyLockedWidthLGFromEndHeadless()` (last spectrum). Headless runs save in place by default; set `saveInPlace: false` in the config block to disable that.

## Excel output

`applyLockedWidthLG_toExcel.ps1` appends a new dated sheet (e.g., `112026 Data`, adding a numeric suffix if that name exists) to the target workbook in a single COM write, reusing an open Excel instance when available.

Each spectrum is written as a block (`header | region rows | blank row`) with column A merged across its region rows:

| A | B | C | D | E | F | Repeating per peak |
|---|---|---|---|---|---|---|
| index | region # | name | from | to | error* | `Peak #, ppm, Height, Width (Hz), L/G, Area` |

- `Area` uses `Peak.integralInPts` (matching Mnova's Line Fitting table).
- `*Error` is left blank intentionally.

Example excerpt (synthetic values; note the identical locked Width and L/G across spectra):

| Spectrum | Region # | Name | From | To | Error | Peak # | ppm | Height | Width (Hz) | L/G | Area |
|---|---|---|---|---|---|---|---|---|---|---|---|
| 1 | 1 | Example substrate | 7.40 | 7.20 | | 1 | 7.31 | 1240 | 1.8 | 0.85 | 15230 |
| 1 | 1 | Example substrate | 7.40 | 7.20 | | 2 | 7.28 | 860 | 1.8 | 0.85 | 10410 |
| 2 | 1 | Example substrate | 7.40 | 7.20 | | 1 | 7.32 | 1180 | 1.8 | 0.85 | 14480 |

## How it works & validation

1. Finds the first (or last) 1D spectrum with fit regions and records each line's shift, Width, and L/G.
2. Computes all candidate/reference pairs within `MATCH_TOLERANCE_PPM`, sorts by distance, and assigns 1:1 (nearest wins).
3. Rebuilds the peak table directly with `new Peak(...)` and updates each region's peak IDs without calling `setFitRegions()`.
4. Locks Width and L/G on every region, refits Center and Height per region, and writes the TSV/Excel report.

Mutating the peak table directly ("gentle path") was validated on a **29-spectrum document with 87 fit regions and 0 errors**. Calling `setFitRegions()` before refitting reliably caused a `Qt6Core.dll` access violation on large documents. See [`docs/MNOVA-API-NOTES.md`](docs/MNOVA-API-NOTES.md) for the undocumented API details, lock bitmask, and crash notes.

## Repository layout

| File | Purpose |
|---|---|
| `applyLockedWidthLG.qs` | Main script (first spectrum as template). |
| `applyLockedWidthLGFromEnd.qs` | Reverse variant (last spectrum as template). |
| `applyLockedWidthLG_toExcel.ps1` | PowerShell / Excel COM importer for the TSV report. |
| `install.cmd` | Installs both `.qs` files into Mnova's scripts folder. |
| `run-headless.cmd` | Drag-and-drop launcher for `--nogui` runs. |
| `docs/MNOVA-API-NOTES.md` | Undocumented Mnova 17 API notes, lock bitmask, and crash findings. |

## Troubleshooting

| Issue | Fix |
|---|---|
| "No 1D spectrum with fit regions found" | Verify the document has 1D spectra with existing fit regions. |
| No Excel sheet created | Check the three `CONFIG` paths and make sure Excel is installed and the workbook isn't locked. |
| Scripts missing from menu | Confirm both `.qs` files are in `%APPDATA%\Mestrelab Research S.L\MestReNova\scripts\` and restart Mnova. |
| Unexpected fitted values | Check the run log next to the TSV—it records the template values and every peak match. |
| Mnova exits during headless run | Exit code `101` usually means Mnova couldn't reach its license server; retry once connected. |

## Notes & limitations

- Only peaks inside fit regions are modified; all other peaks are preserved as-is.
- Corresponding fit regions are assumed to be in the same order across spectra (mismatches are flagged in the run log).
- L/G is the Generalized-Lorentzian shape parameter (`1.00` = pure Lorentzian, `0.00` = pure Gaussian, `0.50` = 50/50).

## License

MIT — see [`LICENSE`](LICENSE).

Mnova and MestReNova are trademarks of Mestrelab Research S.L. This project is not affiliated with or endorsed by Mestrelab.

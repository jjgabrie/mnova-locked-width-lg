# Mnova API Notes

Undocumented scripting behavior observed while building these scripts against **Mnova 17.0.1** on Windows.

## Fit-parameter lock bitmask

`FitRegion.lockParameter(bool, param)` takes a bitmask, not an enum index. Mnova 17 doesn't expose `FitRegion.Parameter`, so the numeric flags have to be passed directly (confirmed empirically by locking one flag at a time and checking what stays fixed after a refit):

| Parameter | Value |
|---|---|
| Center | `1` |
| Width | `2` |
| Height | `4` |
| Shape (L/G) | `8` |

```javascript
var P_WIDTH = 2;
var P_SHAPE = 8;

region.lockParameter(true, P_WIDTH);
region.lockParameter(true, P_SHAPE);
```

Verify after fitting:

```javascript
region.isParameterLocked(2, peakId); // Width
region.isParameterLocked(8, peakId); // Shape
```

## Width is stored in ppm

`Peak.width(1)` returns linewidth in **ppm**, even though the Line Fitting table displays Hz. Convert with the spectrum's observe frequency:

```javascript
var widthHz = peak.width(1) * spectrum.frequency();
```

And divide back when writing:

```javascript
peak.width = widthHz / spectrum.frequency();
```

## L/G has no setter

In Mnova 17, `kurtosis` on an existing `Peak` is read-only (`setKurtosis`, `setShapeParam`, `setShape`, and `setLg` are all `undefined`). To set both Width and L/G reliably, construct a new `Peak` from a property object:

```javascript
var replacement = new Peak({
  center:     oldPeak.delta(1),
  width:      widthHz / freq,
  height:     oldPeak.intensity,
  phase:      oldPeak.phase || 0.0,
  shapeType:  "Generalized Lorentzian",
  shapeParam: lg
});
```

Because the replacement gets a new peak ID, update each region's `peaks` array with the new IDs.

## Avoiding the `Qt6Core.dll` crash on large documents

Rebuilding the peak table and calling `setFitRegions()` followed by `fit()` works on small files, but consistently triggers an uncaught access violation inside `Qt6Core.dll` on a 29-spectrum document (not an OOM error).

### Gentle path (default)

Mutating the peak table directly avoids `setFitRegions()` and ran cleanly across 29 spectra / 87 fit regions with zero errors:

1. Build a new `Peaks` collection using `new Peak(...)` for each line.
2. Call `spectrum.setPeaks(newPeaks)`.
3. Update each region's `peaks` array with the new peak IDs.
4. Lock Width and Shape on each region.
5. Call `spectrum.update()`.
6. Refit per region with `spectrum.fit(region, false)`.

The older `processSpectrumFull()` path is still in the scripts for reference, but only runs if gentle mode is explicitly turned off.

## Region peak ordering

`FitRegion.peaks` holds an array of peak IDs resolved via `Peaks.byId(id)`. Sort by `peak.delta(1)` for consistent low-to-high ppm ordering in reports.

## Shift-based peak matching

Keeping only the tallest peaks fails when an impurity is taller than the real signal. Instead, the scripts use greedy 1:1 nearest-neighbor matching by chemical shift:

1. Collect all `(target, reference)` pairs within the ppm tolerance.
2. Sort by absolute ppm distance.
3. Accept pairs in order as long as neither peak is already assigned.

## Headless execution

Mnova can invoke a script function from the CLI:

```cmd
MestReNova.exe --nogui -w --sf applyLockedWidthLGHeadless
```

Target document paths can be set in the script config or read from a text file at startup (`run-headless.cmd` uses a text file so you don't have to edit the script between runs).

## Version caveat & probes

All of this is version-specific and may change in future Mnova releases. Before assuming compatibility on another version, check:

- `typeof peak.setKurtosis`
- `typeof peak.shapeParam`
- `FitRegion.Parameter`
- `region.isParameterLocked(flag, id)`

Both `.qs` files include `applyLockedWidthLGProbe()` and `applyLockedWidthLGProbeTiny()`, which inspect these properties (read-only except for a single restored test write) and log results to `C:/MnovaTools/temp/`.

# Mnova API notes

Notes collected while building the locked Width / L-G scripts. They document behaviour that is
not in the public Mnova scripting reference, so they are worth keeping with the code.

Tested against **Mnova 17.0.1** on Windows.

## Fit-parameter lock bitmask

`FitRegion.lockParameter(bool, param)` takes a **bitmask**, not an enum index. Mnova 17 does not
expose `FitRegion.Parameter`, so the numeric values must be supplied directly.

| Parameter | Value |
|---|---|
| Center | 1 |
| Width | 2 |
| Height | 4 |
| Shape (L/G) | 8 |

The values were confirmed empirically: lock one flag, run the native fit, and observe which
parameter stops moving.

```javascript
var P_WIDTH = 2;
var P_SHAPE = 8;

region.lockParameter(true, P_WIDTH);
region.lockParameter(true, P_SHAPE);
```

To verify after a fit:

```javascript
region.isParameterLocked(2, peakId);  // Width
region.isParameterLocked(8, peakId);  // Shape
```

## Width is stored in ppm

`Peak.width(1)` returns the linewidth in **ppm**, not Hz, even though the fit table displays Hz.
Convert with the spectrum's observe frequency:

```javascript
var widthHz = peak.width(1) * spectrum.frequency();
```

When writing a width, divide first:

```javascript
peak.width = widthHz / spectrum.frequency();
```

## L/G has no setter

Mnova 17 exposes `kurtosis` as a **read-only** property on an existing peak. Probes for
`setKurtosis`, `setShapeParam`, `setShape`, `setLg`, and similar methods all came back undefined.

The reliable way to set both Width and L/G is to create a **new** `Peak` from a property object:

```javascript
var d = {
    center:     oldPeak.delta(1),
    width:      widthHz / freq,
    height:     oldPeak.intensity,
    phase:      oldPeak.phase || 0.0,
    shapeType:  "Generalized Lorentzian",
    shapeParam: lg
};
var replacement = new Peak(d);
```

The replacement gets a new peak id, so each region's `peaks` array must be updated with the new
ids.

## Crash: rebuilding regions on large documents

The "obvious" implementation -- rebuild the peak table, call `setFitRegions()`, then `fit()` --
worked on a small test document but crashed on a 29-spectrum document:

```
access violation inside Qt6Core.dll
```

The crash occurred consistently when regions were rebuilt across many spectra. It was not an
out-of-memory issue and was not caught by the script engine.

### Gentle path (default)

The stable route mutates the peak table directly and avoids both `setFitRegions()` and a native
fit during the rebuild:

1. Build a new `Peaks` collection with `new Peak(...)` for each line.
2. Call `spectrum.setPeaks(newPeaks)`.
3. Reassign each region's `peaks` array to the new peak ids.
4. Lock Width and Shape on each region.
5. Call `spectrum.update()`.
6. Optionally refit per region with `spectrum.fit(region, false)`.

`setFitRegions()` is not called at all. This path was validated on the 29-spectrum / 87-region
document with zero errors.

The scripts still contain the older `processSpectrumFull()` path for reference, but it is only
reachable when gentle mode is explicitly disabled.

## Region peak ordering

`FitRegion.peaks` is an array of peak ids. `Peaks.byId(id)` resolves them. Sort by
`peak.delta(1)` for a stable low-to-high ppm order when reporting.

## Match by chemical shift, not height

When a region has more lines than the reference, keeping the tallest lines can delete the real
signal and keep a taller impurity. A one-to-one assignment by chemical shift avoids that:

1. Build every (target line, reference line) pair within the tolerance.
2. Sort pairs by absolute ppm distance.
3. Walk the sorted list, accepting a pair only when neither side is already used.

This is a greedy nearest-neighbour matching -- simple, deterministic, and adequate for fitted NMR
lines that drift by a few hundredths of a ppm.

## Headless entry point

Mnova can run a named script function from the command line:

```
MestReNova.exe --nogui -w --sf applyLockedWidthLGHeadless
```

The `--sf` value is the function name. A document path can be passed by setting it in the global
config object, or by writing the path to a small text file the function reads at startup (the
approach used by `run-headless.cmd`, because the launcher can change the target without editing the
script).

## Version caveat

These behaviours are version-specific. Mnova may add a shape setter, change the bitmask, or expose
`FitRegion.Parameter` in a future release. Probe before assuming:

- `typeof peak.setKurtosis`
- `typeof peak.shapeParam`
- `FitRegion.Parameter`
- `region.isParameterLocked(flag, id)`

The `.qs` files include `applyLockedWidthLGProbe()` and `applyLockedWidthLGProbeTiny()` for this
purpose. They are read-only apart from a single-peak write that is restored, and they write a log
to `C:/MnovaTools/temp/`.

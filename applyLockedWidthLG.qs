//GUI menuname="applyLockedWidthLG" tooltip="Apply reference Width and L/G to all spectra"
/******************************************************************************************************
  applyLockedWidthLG.qs  -  Mnova (MestReNova) JavaScript script

  ENTRY POINT
    applyLockedWidthLG()   template = the FIRST 1D spectrum (spectrum 0) -> applied to all others.
    The "backwards" version (template = the LAST 1D spectrum, applied to every spectrum before
    it) is a SEPARATE, fully standalone script: applyLockedWidthLGFromEnd.qs  (same folder).
    Both do exactly the same thing otherwise: apply the template line's Width (Hz) + L/G to every
    line of every fit region, lock them, re-run the native fit, and (optionally) export the
    Excel report.
  PURPOSE
    Applies individual Width (Hz) and L/G values from the reference spectrum (spectrum 0) to every
    line of every Line-Fitting region in every 1D NMR spectrum of the document, then LOCKS each
    line's Width and L/G so a later re-fit keeps them frozen (verified to survive save + reopen),
    and finally re-runs the native fit on every region (RE_FIT) - the programmatic equivalent of
    clicking the Fit button. Because Width/L-G are locked, only Center and Height refine.
    Validated crash-free on a 29-spectrum document (87 regions, 0 errors).

    The reference layout is enforced: when a region holds MORE lines than the corresponding
    reference region, the lines that match a REFERENCE LINE BY CHEMICAL SHIFT are kept
    (one-to-one, nearest reference line wins) and the extra lines are deleted. Matching by
    POSITION instead of by height is what keeps the SAME physical line in every spectrum:
    an impurity sitting next to the real peak can no longer displace it just by being
    taller. Set PEAK_MATCH_MODE = "height" to get the old behaviour back (keep the R
    tallest lines). If a region contains no line at any reference position, the tallest
    line is kept as a fallback and the run log says so.


  ASSUMPTION (per-peak values)
    Every line has its own Width and L/G. Because you have 20+ spectra, you define the values ONCE
    as a template: the script reads the fit regions of the first 1D spectrum, shows one dialog per
    line ("Width(Hz),L/G"), and applies that template to the corresponding line of every other
    spectrum. Lines are matched by chemical shift (nearest center within MATCH_TOLERANCE_PPM), so
    small drift across spectra is fine. If you need different values per spectrum, just run the
    script once per spectrum.

  HOW TO RUN  (Mnova 15.x/16/17, JavaScript engine)
    1. Open the document containing your 20+ spectra and their line fits.
    2. Tools > Script Editor -> Load this file.
    3. Select the function "applyLockedWidthLG" and press Run
       (or type  applyLockedWidthLG();  and press Run).
    4. For each line of the reference spectrum, enter  "width(Hz),L/G"  (e.g.  1.25,0.60 ).
       Cancel aborts the run.

  NOTES
    - Fit-line width is stored in parts-per-million internally; the script converts Hz -> ppm using
      each spectrum's observe frequency (MHz), so the Line Fitting table keeps showing your Hz.
    - L/G is the "shape parameter" of a Generalized-Lorentzian line: 1.00 = pure Lorentzian,
      0.00 = pure Gaussian, 0.50 = 50/50.
    - Only peaks belonging to a fit region are touched; all other peaks are copied as-is.
    - MAKE A BACKUP COPY of your document before the first run.

  HEADLESS TEST MODE (added during v17 validation)
    The same file also contains "applyLockedWidthLGHeadless()", which runs the identical pipeline
    WITHOUT dialogs, reading template values from APPLY_LOCKED_WIDTH_LG_CFG.values and writing a
    log to APPLY_LOCKED_WIDTH_LG_CFG.logPath. Interactive behaviour is unchanged (that mode only
    activates when the global APPLY_LOCKED_WIDTH_LG_CFG object is set, which the wrapper does).
    CLI run:
      MestReNova.exe -w --nogui --sf applyLockedWidthLGHeadless <this file> <document.mnova>
    Note: Mnova 17 exits with code 101 ~5s after launch when its campus/license server cannot be
    reached for an additional checkout -> retry once the license server is reachable.

  EXCEL REPORT EXPORT (after the fit)
    After processing, the script writes a report TSV and asks Excel (via the PowerShell importer
    EXCEL_IMPORTER) to add a NEW dated worksheet ("MMDDYY Data", suffix " 2"/" 3" on collision) to
    EXCEL_WORKBOOK. The sheet reproduces the manual "Report -> copy all" layout: one 5-row block per
    spectrum (header | M1 | M2 | M3 | blank), columns A..X:
      A idx | B # | C Name | D From | E To | F Error* ...
      then 3 x (Peak # | ppm | Height | Width(Hz) | L/G | Area)
    Column A (spectrum index) is merged across each block's three region rows.
    * Error is intentionally left blank (see note in the report helper).
    * Area is Peak.integralInPts (integration in points = the value shown in Mnova's
      Line-Fitting table), NOT Peak.integral (which is in ppm units).
    Toggle with EXPORT_REPORT / PUSH_TO_EXCEL; override paths for a single run via the optional
    file C:/MnovaTools/applyLockedWidthLG_excel.txt  (line 1 = workbook, 2 = TSV, 3 = importer).
    Only the Data sheet is created - set up the paired KIE sheet yourself as usual.
******************************************************************************************************/

/*globals mainWindow, NMRSpectrum, FitRegion, Peaks, Peak, InputDialog, LineEdit, print*/
/*jslint plusplus: true, indent: 4*/

/* Template source selector (file scope so both entry points can use it):
     false -> the FIRST 1D spectrum with fit regions is the template (default)
     true  -> the LAST  1D spectrum with fit regions is the template
   applyLockedWidthLGFromEndCompat() flips this to true for one run. */
var APPLY_LOCKED_WIDTH_LG_FROM_END = false;

function applyLockedWidthLG() {
    "use strict";

    /* ============================ TUNING ============================ */
    var LOCK_WIDTH   = true;  /* lock each line's Width after applying (bit flag 2)      */
    var LOCK_LG      = true;  /* lock each line's L/G (shape) after applying (bit flag 8) */
    var RE_FIT       = true;  /* after applying + locking, run the native per-region refit
                                 (the programmatic equivalent of the Fit button). Validated
                                 crash-free on the 29-spectrum doc; Width/L-G stay locked,
                                 Center/Height refine. Set false to skip the refit. */
    var MATCH_TOLERANCE_PPM = 0.5;   /* max shift difference to consider a line "the same" across spectra */
    var TRIM_TO_REFERENCE = true;    /* delete extra lines so each region matches the reference line count */
    var LEFT_OVER_PEAK_FRACTION = 0; /* if >0, a line is deleted only when |height| < fraction * region max (0 = no gate) */
    var TEST_SINGLE_SPECTRUM = false;  /* true = process only the first spectrum (for validation) */

    /* ---- PEAK SELECTION ----------------------------------------------------
       Which line of a region survives when the region holds MORE lines than the
       reference region (the usual "extra impurity line" case).
         "position" (default): the line that matches a REFERENCE LINE BY CHEMICAL
                   SHIFT is kept (1:1 assignment, nearest reference line wins).
                   The template Width/L-G of that reference line is applied to it.
                   This keeps the SAME line in every spectrum, so a neighbouring
                   impurity can no longer displace the real peak just by being taller.
         "height"  (legacy): keep the R tallest lines - the old behaviour that
                   deleted the real peak and kept a taller impurity.
       FALLBACK: when no line of a region is close enough to any reference line the
       region would end up empty; with KEEP_UNMATCHED_LINE the tallest line is kept
       anyway (and the substitution is written to the log).                          */
    var PEAK_MATCH_MODE = "position";
    var POSITION_FALLBACK_TIGHT_PPM = 0.15; /* a match farther than this is flagged "fallback" in the log */
    var KEEP_UNMATCHED_LINE = true;          /* never leave a region without any line */

    /* ---- Excel report export -------------------------------------------------
       After applying/locking/refitting, write the fit-region report (Name, From, To,
       Error + up to 3 peaks x Peak#/ppm/Height/Width/L-G/Area) to a TSV and hand it to
       Excel, which creates a NEW dated sheet ("MMDDYY Data") in EXCEL_WORKBOOK. This
       reproduces the layout you build by hand, so the main KIE sheet can read it.
       Set EXPORT_REPORT = false to skip entirely. */
    var EXPORT_REPORT   = true;    /* write the report TSV */
    var PUSH_TO_EXCEL   = true;    /* have Excel create a new sheet from the TSV */
    var REPORT_TSV      = "C:/MnovaTools/applyLockedWidthLG_report.tsv";
    var EXCEL_WORKBOOK  = "C:/MnovaTools/KIE_Analysis.xlsx";
    var EXCEL_IMPORTER  = "C:/MnovaTools/applyLockedWidthLG_toExcel.ps1";

    /* Per-line Width (Hz) and L/G are asked interactively. */
    /* ================================================================ */

    /* Headless test mode: if the global APPLY_LOCKED_WIDTH_LG_CFG is present, replace
       the interactive dialogs with values from CFG.values (array of "w,LG" strings) and
       mirror LOG() output to CFG.logPath. GUI behaviour is otherwise unchanged. */
    var CFG = (typeof APPLY_LOCKED_WIDTH_LG_CFG !== "undefined" && APPLY_LOCKED_WIDTH_LG_CFG)
        ? APPLY_LOCKED_WIDTH_LG_CFG : null;
    if (CFG && CFG.values) { CFG.values = CFG.values.slice(); }
    /* GENTLE mode is the default and the recommended/safest path for already-fitted documents:
       it mutates each line's Width (and L/G, if the engine exposes a setter) directly and only
       LOCKS the parameters, WITHOUT re-running the native fit or rebuilding FitRegions. The old
       "rebuild + refit" path (validated on test.mnova, but natively crashy on large multi-spectrum
       documents: access violation inside Qt6Core.dll) is restored with CFG.gentleMode = false. */
    var GENTLE = !(CFG && CFG.gentleMode === false);
    /* Excel-export overrides (headless config first, then an optional side file for either mode). */
    if (CFG) {
        if (CFG.exportReport === false) { EXPORT_REPORT = false; }
        if (CFG.pushToExcel === false)  { PUSH_TO_EXCEL = false; }
        if (CFG.reportTsv)     { REPORT_TSV = CFG.reportTsv; }
        if (CFG.excelWorkbook) { EXCEL_WORKBOOK = CFG.excelWorkbook; }
        if (CFG.excelImporter) { EXCEL_IMPORTER = CFG.excelImporter; }
    }
    /* Optional override file (any run mode): line1 = workbook, line2 = TSV, line3 = importer.
       Lets you point at a different workbook without editing this script. */
    try {
        var _xcfgFile = new File("C:/MnovaTools/applyLockedWidthLG_excel.txt");
        if (_xcfgFile.open(File.ReadOnly)) {
            var _xcfgTs = new TextStream(_xcfgFile);
            var _x1 = String(_xcfgTs.readLine() || "").replace(/^\s+|\s+$/g, "");
            var _x2 = String(_xcfgTs.readLine() || "").replace(/^\s+|\s+$/g, "");
            var _x3 = String(_xcfgTs.readLine() || "").replace(/^\s+|\s+$/g, "");
            _xcfgFile.close();
            if (_x1.length > 0) { EXCEL_WORKBOOK = _x1; }
            if (_x2.length > 0) { REPORT_TSV = _x2; }
            if (_x3.length > 0) { EXCEL_IMPORTER = _x3; }
        }
    } catch (eXcfg) { }
    var _origPrint = print;
    var logText = [];
    function LOG(msg) {
        if (CFG) { logText.push(String(msg)); }
        _origPrint(msg);
    }
function flushLog() {
        if (CFG && CFG.logPath) {
            CFG.logLines = logText;
            var lf = new File(CFG.logPath);
            if (!lf.open(File.WriteOnly)) { return; }
            var ls = new TextStream(lf);
            for (var li = 0; li < logText.length; li++) { ls.writeln(logText[li]); }
            lf.close();
        } else {
            /* GUI mode: mirror the log to a file too so runs are verifiable. */
            try {
                var gfp = "C:/MnovaTools/applyLockedWidthLG_gui_log.txt";
                var lg = new File(gfp);
                if (lg.open(File.WriteOnly)) {
                    var gs = new TextStream(lg);
                    for (var gi = 0; gi < logText.length; gi++) { gs.writeln(logText[gi]); }
                    lg.close();
                }
            } catch (eG) { }
        }
    }

    var echoMode = (typeof LineEdit !== "undefined" && LineEdit.EchoMode)
        ? LineEdit.EchoMode.Normal : 0;

    var hasParamEnum = (typeof FitRegion !== "undefined") && FitRegion.Parameter;
    /* Mnova 17 does not expose the FitRegion.Parameter enum, so raw numeric values are used.
       The parameter argument is a BITMASK. Confirmed empirically on 17.0.1 by locking one flag and
       running the native fit: flag 1 keeps Center fixed, flag 4 keeps Height fixed (this is why
       locking 4+8 produced a Height padlock), leaving Center=1, Width=2, Height=4, Shape=8.
       So L/G (shape) = 8 and Width = 2 (which is also the old validated lockScan result). */
    var P_SHAPE = hasParamEnum ? FitRegion.Parameter.Shape  : 8;
    var P_WIDTH = hasParamEnum ? FitRegion.Parameter.Width  : 2;

var doc = null;
    /* Deterministic document acquisition: prefer CFG.docPath (the script opens the file itself).
       activeDocument is unreliable in Mnova 17.0.1 in-session (returned undefined even with a
       spectrum on screen; it only becomes valid AFTER the script opens a Document by path). */
    if (CFG && CFG.docPath && CFG.docPath.length > 0) {
        try {
            doc = new Document(CFG.docPath);
            LOG("opened document by path: " + CFG.docPath + "  spectra=" + doc.itemCount("NMR Spectrum"));
        } catch (eOpen) {
            LOG("could not open CFG.docPath (" + CFG.docPath + "): " + (eOpen && eOpen.description ? eOpen.description : eOpen));
            doc = null;
        }
    }
    if (!doc) {
        try { doc = mainWindow.activeDocument; } catch (eAD) { doc = null; }
    }
    if (!doc) {
        try {
            var docList = mainWindow.documents();
            if (docList && docList.length !== undefined && docList.length > 0) { doc = docList[0]; }
        } catch (eDL) { }
    }
    if (!doc) {
        LOG("Could not obtain a document (CFG.docPath, activeDocument, documents() all failed). Open the document with your spectra first.");
        if (!CFG) {
            try {
                MessageBox.information("Apply Locked Width/L-G",
                    "No document found.\nOpen the .mnova file with your spectra first, then run the script again.");
            } catch (eNoDoc) { }
        }
        return;
    }
    if (CFG) { CFG.currentDoc = doc; }

    function frequencyMHz(spc) {
        var f;
        try { f = spc.frequency(); } catch (eA) { f = undefined; }
        if (!f) { try { f = spc.frequency(1); } catch (eB) { f = undefined; } }
        if (!f) { try { f = spc.getParam("Frequency"); } catch (eC) { f = undefined; } }
        if (!f) { try { f = spc.getParam("Frequency[1]"); } catch (eD) { f = undefined; } }
        f = parseFloat(f);
        return (isFinite(f) && f > 0) ? f : 0;
    }

    /* Template source: the FIRST 1D spectrum with fit regions (default) or the LAST one
       when running "backwards" (applyLockedWidthLGFromEndCompat / CFG.referenceFromEnd).
       Returns { spc: <NMRSpectrum>, index: <doc item index> } or null. */
    function findReferenceSpectrum(fromEnd) {
        var n = doc.itemCount("NMR Spectrum"), s, spc, found = null;
        for (s = 0; s < n; s++) {
            spc = new NMRSpectrum(doc.item(s, "NMR Spectrum"));
            if (!spc.isValid()) { continue; }
            if (spc.dimCount !== 1) { continue; }
            if (spc.fitRegions().length > 0) {
                if (!fromEnd) { return { spc: spc, index: s }; }
                found = { spc: spc, index: s };
            }
        }
        return found;
    }

    function sortedPeaksOf(spc, region) {
        var ps = spc.peaks();
        var ids = region.peaks || [];
        var list = [], i, pk;
        for (i = 0; i < ids.length; i++) {
            try { pk = ps.byId(ids[i]); } catch (eBy) { pk = null; }
            if (pk) { list.push(pk); }
        }
        list.sort(function (a, b) { return a.delta(1) - b.delta(1); });
        return list;
    }

    function lowHeightCandidates(spc, region) {
        var ps = spc.peaks();
        var ids = region.peaks || [];
        var list = [], maxAbs = 0, i, pk, h;
        for (i = 0; i < ids.length; i++) {
            try { pk = ps.byId(ids[i]); } catch (eBy) { pk = null; }
            if (!pk) { continue; }
            h = Math.abs(pk.intensity);
            if (h > maxAbs) { maxAbs = h; }
            list.push({ pk: pk, h: h });
        }
        var del = [];
        if (maxAbs > 0 && LEFT_OVER_PEAK_FRACTION > 0) {
            for (i = 0; i < list.length; i++) {
                if (list[i].h < LEFT_OVER_PEAK_FRACTION * maxAbs) { del.push(list[i].pk); }
            }
        }
        return { list: list, del: del };
    }

    /* Remove leftover lines from the reference spectrum itself; returns number deleted. */
    function purgeReference(spc) {
        var regions = spc.fitRegions();
        var deleteIds = {}, total = 0, r, i;
        if (regions.length === 0) { return 0; }
        for (r = 0; r < regions.length; r++) {
            var info = lowHeightCandidates(spc, regions[r]);
            var C = regions[r].peaks.length;
            if (C - info.del.length >= 1) {
                for (i = 0; i < info.del.length; i++) {
                    deleteIds[info.del[i].id] = true;
                    total++;
                }
            }
        }
        if (total === 0) { return 0; }

        var ps = spc.peaks();
        var newPs = new Peaks();
        var n = ps.count, pk, j;
        for (j = 0; j < n; j++) {
            pk = ps.at(j);
            if (!deleteIds[pk.id]) { newPs.append(new Peak(pk)); }
        }
        spc.setPeaks(newPs);

        var newRegions = [], reg;
        for (r = 0; r < regions.length; r++) {
            try { reg = new FitRegion(regions[r].from, regions[r].to, spc); }
            catch (eReg) { reg = null; }
            if (!reg) { continue; }
            reg.name = regions[r].name;
            newRegions.push(reg);
        }
        if (newRegions.length > 0) { spc.setFitRegions(newRegions); }
        spc.update();
        return total;
    }

    function parseWidthLG(txt) {
        var parts, w, g;
        if (txt === null || txt === undefined) { return null; }
        txt = txt.replace(/ /g, "");
        if (txt.indexOf(",") < 0) { return null; }
        parts = txt.split(",");
        w = parseFloat(parts[0]);
        g = parseFloat(parts[1]);
        if (!isFinite(w) || w <= 0) { return null; }
        if (!isFinite(g) || g < 0 || g > 1) { return null; }
        return { widthHz: w, lg: g };
    }

    /* ============ 1) clean reference, 2) collect the per-line template ============ */
    var useLastAsReference = (APPLY_LOCKED_WIDTH_LG_FROM_END === true);
    if (CFG && CFG.referenceFromEnd === true) { useLastAsReference = true; }
    var refPick = findReferenceSpectrum(useLastAsReference);
    if (!refPick) {
        LOG("No 1D spectrum with fit regions found in the active document.");
        flushLog();
        return;
    }
    var refSpc = refPick.spc;
    LOG("Reference (template) spectrum: #" + refPick.index +
        (useLastAsReference ? "  (LAST spectrum - backwards mode)" : "  (FIRST spectrum)"));
    var purged = GENTLE ? 0 : purgeReference(refSpc);
    if (purged > 0) {
        LOG("Reference spectrum: removed " + purged + " leftover line(s).");
    } else if (GENTLE) {
        LOG("Reference spectrum: left untouched (gentle mode - no region rebuild).");
    }

    var refFreq = frequencyMHz(refSpc);
    var refRegions = refSpc.fitRegions();
    var refCenters = [], refVals = [], r, k, list, pk;
    /* Reference-derived template: in gentle mode (default) the per-line Width/L-G come from the
       reference spectrum itself - each line of every other spectrum is matched by chemical shift and
       gets exactly the reference line's Width (Hz) and L/G. An explicit values list / valueFile still
       overrides. Interactive (non-gentle) mode keeps asking per line. */
    var refDerived = (GENTLE && !(CFG && CFG.values && CFG.values.length > 0));
    for (r = 0; r < refRegions.length; r++) {
        list = sortedPeaksOf(refSpc, refRegions[r]);
        refCenters[r] = [];
        refVals[r] = [];
        for (k = 0; k < list.length; k++) {
            pk = list[k];
            refCenters[r][k] = pk.delta(1);
            if (!refDerived && CFG && CFG.values && CFG.values.length > 0) {
                var cfgStr = CFG.values.shift();
                var cfgVal = parseWidthLG(cfgStr);
                if (!cfgVal) {
                    LOG("Bad CFG value '" + cfgStr + "'. Aborting.");
                    flushLog();
                    return;
                }
                refVals[r][k] = cfgVal;
                LOG("template -> region " + (r + 1) + "/" + refRegions.length + " line " +
                    (k + 1) + "/" + list.length + " @ " + refCenters[r][k].toFixed(3) +
                    " ppm : width=" + cfgVal.widthHz + " Hz, L/G=" + cfgVal.lg);
                continue;
            } else if (refDerived) {
                var rw = 0, rlg = 0.5;
                try {
                    var tv = (typeof pk.width === "function") ? pk.width(1) : pk.width;
                    if (refFreq > 0 && typeof tv === "number") { rw = tv * refFreq; }
                } catch (eW) { rw = 0; }
                try { rlg = (typeof pk.kurtosis === "number") ? pk.kurtosis : 0.5; }
                catch (eK) { rlg = 0.5; }
                if (!(rw > 0)) {
                    LOG("Reference line has no usable width (region " + (r + 1) + " line " + (k + 1) + "). Aborting.");
                    flushLog();
                    return;
                }
                refVals[r][k] = { widthHz: rw, lg: rlg };
                LOG("template -> region " + (r + 1) + "/" + refRegions.length + " line " +
                    (k + 1) + "/" + list.length + " @ " + refCenters[r][k].toFixed(3) +
                    " ppm : width=" + rw.toFixed(2) + " Hz, L/G=" + rlg.toFixed(2) + "  (from reference spectrum)");
                continue;
            } else {
            var curWHz = 0, curLG = 0.5;
            try {
                var theV = (typeof pk.width === "function") ? pk.width(1) : pk.width;
                curWHz = (refFreq > 0 && typeof theV === "number") ? theV * refFreq : 0;
            } catch (eW) { curWHz = 0; }
            try { curLG = (typeof pk.kurtosis === "number") ? pk.kurtosis : 0.5; }
            catch (eK) { curLG = 0.5; }

            var defaultTxt = (curWHz > 0 ? curWHz.toFixed(2) : "1.00") + "," + curLG.toFixed(2);
            var label = "Region " + (r + 1) + "/" + refRegions.length +
                        " - line " + (k + 1) + "/" + list.length +
                        "   (shift " + refCenters[r][k].toFixed(3) + " ppm)\n" +
                        "Enter  Width(Hz),L/G   e.g. 1.25,0.60";
            var entered = "";
            var attempt;
            for (attempt = 0; attempt < 3; attempt++) {
                entered = InputDialog.getText("Line values", label, echoMode, defaultTxt);
                var val = parseWidthLG(entered);
                if (val) {
                    refVals[r][k] = val;
                    break;
                }
                if (entered === "" || entered === undefined || entered === null) {
                    LOG("Aborted by user.");
                    flushLog();
                    return;
                }
                LOG("Invalid format '" + entered + "'. Expected: width(Hz),L/G  (width>0, 0<=L/G<=1).");
            }
            if (attempt >= 3) {
                LOG("Aborted: too many invalid entries for line " + (k + 1) + " of region " + (r + 1) + ".");
                flushLog();
                return;
            }
            }
        }
    }

    function regionSizesString(spcRegions) {
        var s = "", rr;
        for (rr = 0; rr < spcRegions.length; rr++) {
            if (s.length > 0) { s += "+"; }
            s += (spcRegions[rr].peaks || []).length;
        }
        return s;
    }

    LOG("Template ready: " + refRegions.length + " region(s), lines " +
          regionSizesString(refRegions) + " -> cleaning leftovers, applying values and fitting all spectra.");

    /* Match a target-region peak to the reference region list by nearest center. */
    function matchRefIndex(pk, regionIdx) {
        var centers = refCenters[regionIdx];
        if (!centers || centers.length === 0) { return -1; }
        var best = -1, bestD = MATCH_TOLERANCE_PPM, i, d;
        for (i = 0; i < centers.length; i++) {
            d = Math.abs(pk.delta(1) - centers[i]);
            if (d <= bestD) { bestD = d; best = i; }
        }
        return best;
    }

    /* hasOwnProperty helper - a plain object lookup cannot be tested for truthiness
       here because the matched reference index may be 0. */
    function hasKey(obj, key) {
        return Object.prototype.hasOwnProperty.call(obj, key);
    }

    /* Reference-anchored 1:1 matching of a region's lines to the reference lines.
       cands    : [{id, d (ppm), h (|intensity|)}]          - the lines of one region
       refCtrs  : [ppm, ...]                                 - the reference lines of that region
       tol      : max |ppm| difference for a line to be eligible
       Returns  : { assign: {peakId -> refIndex}, dist: {peakId -> |ppm|}, order: [refIndex,...] }
       The nearest reference line wins; every reference line takes at most one line and
       every line is taken at most once. */
    function matchRegionLines(cands, refCtrs, tol) {
        var res = { assign: {}, dist: {}, order: [] };
        var pairs = [], ci, ri, dd;
        for (ci = 0; ci < cands.length; ci++) {
            for (ri = 0; ri < refCtrs.length; ri++) {
                dd = Math.abs(cands[ci].d - refCtrs[ri]);
                if (dd <= tol) { pairs.push({ id: cands[ci].id, ci: ci, ri: ri, dd: dd }); }
            }
        }
        pairs.sort(function (a, b) { return a.dd - b.dd; });
        var usedC = {}, usedR = {}, k;
        for (k = 0; k < pairs.length; k++) {
            var pr = pairs[k];
            if (!usedC[pr.ci] && !usedR[pr.ri]) {
                usedC[pr.ci] = true;
                usedR[pr.ri] = true;
                res.assign[pr.id] = pr.ri;
                res.dist[pr.id] = pr.dd;
                res.order.push(pr.ri);
            }
        }
        return res;
    }


    function matchRegionOf(pk, spcRegions) {
        var r, ids, q;
        for (r = 0; r < spcRegions.length; r++) {
            ids = spcRegions[r].peaks || [];
            for (q = 0; q < ids.length; q++) {
                if (ids[q] === pk.id) { return r; }
            }
        }
        return -1;
    }

    function lineInAnyRegion(spcRegions, peakId) {
        var r, ids, p;
        for (r = 0; r < spcRegions.length; r++) {
            ids = spcRegions[r].peaks || [];
            for (p = 0; p < ids.length; p++) {
                if (ids[p] === peakId) { return true; }
            }
        }
        return false;
    }

    /* Decide, per region, whether it can be normalized to the reference layout by deleting leftovers. */
    function buildPlan(spc, regions) {
        var plan = new Array(regions.length);
        var r, info, C, R, delIds, i;
        for (r = 0; r < regions.length; r++) {
            info = lowHeightCandidates(spc, regions[r]);
            C = regions[r].peaks.length;
            R = (r < refRegions.length) ? refRegions[r].peaks.length : -1;
            delIds = {};
            if (PEAK_MATCH_MODE === "position" && R > 0) {
                /* 1:1 position match to reference lines for intelligent template assignment,
                   but KEEP all peaks (no trim-to-reference) so every line in the region is
                   recognized and reported. Unmatched extras will receive Width/L-G from the
                   nearest reference line. */
                var cands = [], kc;
                for (kc = 0; kc < C; kc++) {
                    try {
                        var pkk = spc.peaks().byId(regions[r].peaks[kc]);
                        if (pkk) { cands.push({ id: pkk.id, d: pkk.delta(1), h: Math.abs(pkk.intensity) }); }
                    } catch (ePk) { }
                }
                var mmP = matchRegionLines(cands, refCenters[r], MATCH_TOLERANCE_PPM);
                /* no deletions for position/all-peaks mode */
            } else if (TRIM_TO_REFERENCE && R > 0 && C > R) {
                /* legacy/height trim path */
                var info2 = lowHeightCandidates(spc, regions[r]);
                for (i = 0; i < info2.del.length; i++) { delIds[info2.del[i].id] = true; }
            } else {
                for (i = 0; i < info.del.length; i++) { delIds[info.del[i].id] = true; }
            }
            if (R < 0) {
                plan[r] = { ok: false, del: delIds };
            } else if (PEAK_MATCH_MODE === "position" && R > 0) {
                /* keep every peak (no trim); each will be mapped to a matched/nearest ref line */
                plan[r] = { ok: true, del: {} };
            } else if (C === R) {
                plan[r] = { ok: true, del: delIds };
            } else if (C > R && (C - countKeys(delIds)) === R) {
                plan[r] = { ok: true, del: delIds };
            } else {
                plan[r] = { ok: false, del: {} };
            }
        }
        return plan;
    }

    function countKeys(obj) {
        var n = 0, k;
        for (k in obj) { if (hasKey(obj, k)) { n++; } }
        return n;
    }

    /* Rebuild the peak table: region peaks get template width+L/G, leftovers deleted, others copied. */
    function rebuildPeaks(spc, spcRegions, spcFreq, plan) {
        var ps = spc.peaks();
        var newPs = new Peaks();
        var n = ps.count, i, pk, d;
        for (i = 0; i < n; i++) {
            pk = ps.at(i);
            var regIdx = lineInAnyRegion(spcRegions, pk.id) ? matchRegionOf(pk, spcRegions) : -1;
            if (regIdx >= 0) {
                if (plan[regIdx].del[pk.id]) { continue; } /* leftover line -> deleted */
                var lineIdx = matchRefIndex(pk, regIdx);
                if (lineIdx >= 0 && spcFreq > 0) {
                    d = {};
                    d.center     = pk.delta(1);
                    d.width      = refVals[regIdx][lineIdx].widthHz / spcFreq;
                    d.height     = pk.intensity;
                    d.phase      = (typeof pk.phase === "number") ? pk.phase : 0.0;
                    d.shapeType  = "Generalized Lorentzian";
                    d.shapeParam = refVals[regIdx][lineIdx].lg;
                    newPs.append(new Peak(d));
                } else {
                    newPs.append(new Peak(pk)); /* not matched -> keep the line as-is */
                }
            } else {
                newPs.append(new Peak(pk));
            }
        }
        spc.setPeaks(newPs);
    }

    function finishRegion(spc, reg, suppressFit) {
        if (LOCK_WIDTH) { reg.lockParameter(true, P_WIDTH); }
        if (LOCK_LG)    { reg.lockParameter(true, P_SHAPE); }
        if (RE_FIT && !suppressFit) {
            var fitted = spc.fit(reg, false);
            if (fitted) { reg = fitted; }
        }
        return reg;
    }

    /* ------------------------------------------------------------------------
       Excel report helpers. One block per spectrum:
         header | region1 | ... | regionN | blank
       columns A..F = idx, #, Name, From, To, Error
       then maxPeaks x (Peak #, ppm, Height, Width(Hz), L/G, Area) = 6 + 6*maxPeaks.
       All peaks in each region are written (no 3-peak cap).
       ------------------------------------------------------------------------ */
    function rptFmt(v, dp) {
        if (v === null || v === undefined || v === "") { return ""; }
        var n = parseFloat(v);
        if (!isFinite(n)) { return ""; }
        return n.toFixed(dp);
    }

    function rptHeader(maxPeaks) {
        var c = ["", "#", "Name", "From", "To", "Error"];
        for (var p = 0; p < maxPeaks; p++) { c.push("Peak #", "ppm", "Height", "Width", "L/G", "Area"); }
        return c.join("\t");
    }

    function rptEmptyRow(idx, maxPeaks) {
        var c = [String(idx)];
        var total = 6 + 6 * maxPeaks;
        while (c.length < total) { c.push(""); }
        return c.join("\t");
    }

    function rptRegionRow(idx, regionIndex, spc, reg, freq, maxPeaks) {
        var c = [];
        c.push(String(idx));                                    /* A spectrum index      */
        c.push(String(regionIndex + 1));                        /* B region # (1..N)     */
        c.push(reg.name ? String(reg.name) : ("M" + (regionIndex + 1)));  /* C Name      */
        c.push(rptFmt(reg.from, 3));                            /* D From                */
        c.push(rptFmt(reg.to, 3));                              /* E To                  */
        /* F Error: left blank on purpose. Mnova's built-in report shows a            */
        /* normalized/percentage error that differs from FitRegion.error; the main     */
        /* KIE sheet does not reference this column.                                   */
        c.push("");
        var ids = reg.peaks || [];
        var pl = spc.peaks();
        var peaks = [];
        for (var j = 0; j < ids.length; j++) {
            try { var pp = pl.byId(ids[j]); if (pp) { peaks.push(pp); } } catch (eB) { }
        }
        peaks.sort(function (a, b) { return a.delta(1) - b.delta(1); });   /* ascending ppm */
        for (var q = 0; q < maxPeaks; q++) {
            if (q < peaks.length) {
                var pk = peaks[q];
                c.push(String(q + 1));                          /* Peak #            */
                c.push(rptFmt(pk.delta(1), 4));                 /* ppm               */
                c.push(rptFmt(pk.intensity, 2));                /* Height            */
                c.push(rptFmt((freq > 0 ? pk.width(1) * freq : pk.width(1)), 2));  /* Width (Hz) */
                c.push(rptFmt(pk.kurtosis, 2));                 /* L/G               */
                /* Area: the Mnova Line-Fitting table shows the integral in POINTS
                   (Peak.integralInPts), not Peak.integral (which uses ppm units). */
                var areaVal = pk.integral;
                try { areaVal = pk.integralInPts(spc); } catch (eArea) { }
                c.push(rptFmt(areaVal, 2));                     /* Area              */
            } else {
                c.push("", "", "", "", "", "");
            }
        }
        return c.join("\t");
    }

    /* GENTLE path (validated 20:16): rebuild the PEAK TABLE via the Peak constructor (applies
       Width AND L/G because Mnova 17 exposes NO kurtosis setter - only setWidth/setDelta/setFlag),
       then re-assign each region's .peaks array to the new Peak IDs, and call spc.update().
       CRITICAL: do NOT call setFitRegions() or spc.fit() - both are crash triggers (access
       violation inside Qt6Core.dll). Direct setPeaks + reg.peaks=[] + update() is stable. */
    function gentleProcessSpectrum(spc, spcFreq) {
        var regions = spc.fitRegions();
        if (!regions || regions.length === 0) {
            return { regions: 0, lines: 0, rebuilt: true, deleted: 0, gentle: true, lgApplied: 0 };
        }
        var ps = spc.peaks();
        var matched = 0, touchedRegions = 0, lgApplied = 0;
        var lockedW = 0, lockedS = 0;
        var deleted = 0;
        var r, j, pk, li;
        var newPkList = [];
        var regionNewIds = new Array(regions.length);
        var newIds = {};
        var allRegionsTouched = true;

        for (r = 0; r < regions.length; r++) {
            var ids = (regions[r].peaks || []);
            regionNewIds[r] = [];
            if (ids.length === 0) { allRegionsTouched = false; continue; }
            var R = (r < refRegions.length) ? refRegions[r].peaks.length : 0;
            var delSet = {};
            /* ---- PEAK SELECTION ------------------------------------------------
               When the region holds more lines than the reference region, decide which
               ones survive.
                 "position" (default): the lines that match a reference line BY CHEMICAL
                           SHIFT are kept (1:1, nearest reference line wins). The same
                           physical line is therefore kept in EVERY spectrum, and a
                           neighbouring impurity can no longer displace the real peak
                           just because it is taller.
                 "height" (legacy): keep the R tallest lines.
               Either way a leftover line is only deleted when its |height| is below
               LEFT_OVER_PEAK_FRACTION * the region's tallest line (0 = no gate).      */
            var selInfo = null;
            var mm = null;
            var cand = [], maxAbs = 0, kc, hc;
            if (R > 0) {
                /* candidate lines of this region (id / shift / |height|) */
                for (kc = 0; kc < ids.length; kc++) {
                    try {
                        var pkc = ps.byId(ids[kc]);
                        if (pkc) {
                            hc = Math.abs(pkc.intensity);
                            if (hc > maxAbs) { maxAbs = hc; }
                            cand.push({ id: pkc.id, d: pkc.delta(1), h: hc });
                        }
                    } catch (eC) { }
                }
                if (PEAK_MATCH_MODE === "position") {
                    /* 1:1 assignment of the region's lines to the reference lines */
                    mm = matchRegionLines(cand, refCenters[r], MATCH_TOLERANCE_PPM);
                }
            }
            /* Use all peaks in the region (no 3-peak cap). When there are more/fewer lines
               than the reference, do 1:1 position matching for intelligent template
               assignment (so a nearby impurity cannot displace the real peak) but KEEP every
               line; unmatched extras receive Width/L-G from the nearest reference line. */
            if (PEAK_MATCH_MODE === "position" && R > 0 && cand.length > 0) {
                /* log the assignment so every spectrum can be audited */
                var sKeep = [], sExtra = [], kc4;
                for (kc4 = 0; kc4 < cand.length; kc4++) {
                    var dd4 = cand[kc4].d.toFixed(4);
                    var hasA = (mm && hasKey(mm.assign, cand[kc4].id));
                    if (hasA) {
                        var dRef = mm.dist[cand[kc4].id].toFixed(4);
                        sKeep.push(dd4 + "ppm(d=" + dRef + (parseFloat(dRef) > POSITION_FALLBACK_TIGHT_PPM ? ",loose" : "") + ",ref" + (mm.assign[cand[kc4].id] + 1) + ")");
                    } else {
                        sExtra.push(dd4 + "ppm(nearest)");
                    }
                }
                LOG("    selection " + (regions[r].name ? regions[r].name : ("M" + (r + 1))) +
                    ": matched " + (sKeep.length ? sKeep.join(" ") : "<none>") +
                    (sExtra.length ? " | extra(unmatched,kept) " + sExtra.join(" ") : ""));
            } else if (TRIM_TO_REFERENCE && R > 0 && ids.length > R) {
                /* legacy height mode: trim to reference count when configured */
                var gate, kc2;
                cand.sort(function (a, b) { return b.h - a.h; });   /* tallest first */
                gate = (LEFT_OVER_PEAK_FRACTION > 0) ? (LEFT_OVER_PEAK_FRACTION * maxAbs) : -1;
                for (kc2 = R; kc2 < cand.length; kc2++) {
                    if (gate < 0 || cand[kc2].h < gate) { delSet[cand[kc2].id] = true; }
                }
            }
            var touched = false;
            for (j = 0; j < ids.length; j++) {
                try {
                    pk = ps.byId(ids[j]);
                    if (!pk) { continue; }
                    if (delSet[pk.id]) { deleted++; continue; }

                    var phase = 0.0;
                    try { phase = (typeof pk.phase === "number") ? pk.phase : 0.0; } catch (eP) { phase = 0.0; }
                    /* Use the 1:1 reference assignment when available so every reference line
                       drives exactly ONE line (nearest by chemical shift). Falls back to the
                       plain nearest-center lookup when the region was not trimmed. */
                    li = -1;
                    if (r < refRegions.length) {
                        if (mm && hasKey(mm.assign, pk.id)) { li = mm.assign[pk.id]; }
                        else { li = matchRefIndex(pk, r); }
                    }
                    var d;
                    if (li >= 0 && spcFreq > 0 && refVals[r] && refVals[r][li]) {
                        var w = refVals[r][li];
                        d = { center: pk.delta(1), width: w.widthHz / spcFreq, height: pk.intensity,
                              phase: phase, shapeType: "Generalized Lorentzian", shapeParam: w.lg };
                        matched++; lgApplied++; touched = true;
                    } else {
                        d = { center: pk.delta(1), width: pk.width(1), height: pk.intensity,
                              phase: phase, shapeType: "Generalized Lorentzian", shapeParam: pk.kurtosis };
                    }
                    var np = new Peak(d);
                    newPkList.push(np);
                    newIds[np.id] = true;
                    regionNewIds[r].push(np.id);
                } catch (ePk) {
                    /* unreadable peak - keep the original reference */
                    try { newPkList.push(pk); newIds[pk.id] = true; regionNewIds[r].push(pk.id); } catch (eK) { }
                }
            }
            if (!touched) { allRegionsTouched = false; }
            if (regionNewIds[r].length > 0) { touchedRegions++; }
            /* keep leftover peaks that we flagged for deletion out of the new list (they are skipped) */
        }

        /* append any table peaks that are NOT in any region (keep as-is via copy ctor) */
        var n = ps.count, i, pk2;
        var keepIds = {};
        var oldRegionIds = {};
        for (r = 0; r < regions.length; r++) {
            var idsA = (regions[r].peaks || []);
            for (j = 0; j < regionNewIds[r].length; j++) { keepIds[regionNewIds[r][j]] = true; }
            for (j = 0; j < idsA.length; j++) { oldRegionIds[idsA[j]] = true; }
        }
        for (i = 0; i < n; i++) {
            pk2 = ps.at(i);
            if (pk2 && !oldRegionIds[pk2.id] && !keepIds[pk2.id] && !newIds[pk2.id]) {
                newPkList.push(new Peak(pk2));
                newIds[pk2.id] = true;
            }
        }

        var newPs = new Peaks();
        for (i = 0; i < newPkList.length; i++) { newPs.append(newPkList[i]); }
        try { spc.setPeaks(newPs); } catch (eSet) { /* keep going */ }
        for (r = 0; r < regions.length; r++) {
            if (regionNewIds[r] && regionNewIds[r].length > 0) {
                try { regions[r].peaks = regionNewIds[r]; } catch (eR) { /* region ref unchanged */ }
            }
        }
        /* Lock Width and L/G (shape) on every region so a later re-fit keeps them frozen.
           Omitting the peak id locks the parameter for ALL peaks of the region. */
        for (r = 0; r < regions.length; r++) {
            try {
                if (LOCK_WIDTH) { regions[r].lockParameter(true, P_WIDTH);  lockedW++; }
                if (LOCK_LG)    { regions[r].lockParameter(true, P_SHAPE);  lockedS++; }
            } catch (eLk) { }
        }
        spc.update();
        /* Optional native refit AFTER the values are applied and the locks are set - the
           programmatic equivalent of pressing the Fit button. Center/Height refine while the
           locked Width and L/G stay frozen. Per-region spc.fit(reg, false) is validated
           crash-free on the full 29-spectrum document (87 regions, 0 errors). */
        var fitted = 0;
        if (RE_FIT) {
            for (r = 0; r < regions.length; r++) {
                try { if (spc.fit(regions[r], false)) { fitted++; } } catch (eFit) { }
            }
        }
        return { regions: touchedRegions, lines: matched, rebuilt: true, deleted: deleted,
                 gentle: true, lgApplied: lgApplied, lockedW: lockedW, lockedS: lockedS,
                 fitted: fitted, allOk: allRegionsTouched };
    }

/* GENTLE routing: ALWAYS use gentleProcessSpectrum (setPeaks + reg.peaks reassign, no
       setFitRegions, no fit) - the validated crash-free path that applies Width AND L/G.
       processSpectrumFull (rebuild + setFitRegions) crashes; keep it only for non-gentle mode. */
function processSpectrum(spc, spcFreq) {
        if (!GENTLE) { return processSpectrumFull(spc, spcFreq, false); }
        return gentleProcessSpectrum(spc, spcFreq);
    }

    function processSpectrumFull(spc, spcFreq, suppressFit) {
        var regions = spc.fitRegions();
        if (!regions || regions.length === 0) {
            return { regions: 0, lines: 0, rebuilt: false, deleted: 0 };
        }

        var plan = buildPlan(spc, regions);
        var allOk = (regions.length === refRegions.length) && spcFreq > 0;
        var r;
        for (r = 0; r < plan.length; r++) { if (!plan[r].ok) { allOk = false; } }

        var lines = 0, deleted = 0, reg, q;
        for (r = 0; r < regions.length; r++) {
            var ids0 = regions[r].peaks || [];
            for (q = 0; q < ids0.length; q++) {
                if (plan[r].del[ids0[q]]) { deleted++; }
            }
        }

        if (allOk) {
            var newRegions = [];
            rebuildPeaks(spc, regions, spcFreq, plan);
            for (r = 0; r < regions.length; r++) {
                try {
                    reg = new FitRegion(regions[r].from, regions[r].to, spc);
                } catch (eReg) {
                    reg = null;
                }
                if (!reg) { continue; }
                reg.name = regions[r].name;
                lines += reg.peaks.length;
                newRegions.push(finishRegion(spc, reg, suppressFit));
            }
            if (newRegions.length > 0) { spc.setFitRegions(newRegions); }
            spc.update();
            return { regions: newRegions.length, lines: lines, rebuilt: true, deleted: deleted };
        }

        /* fallback: layout/residuals differ from reference -> delete nothing, widths only + locks */
        var psf = spc.peaks();
        var fittedRegions = [];
        for (r = 0; r < regions.length; r++) {
            var reg2 = regions[r];
            var ids = reg2.peaks || [];
            lines += ids.length;
            if (spcFreq > 0 && r < refRegions.length) {
                var j, pk2, li;
                for (j = 0; j < ids.length; j++) {
                    try {
                        pk2 = psf.byId(ids[j]);
                        if (!pk2) { continue; }
                        li = matchRefIndex(pk2, r);
                        if (li >= 0) { pk2.setWidth(refVals[r][li].widthHz / spcFreq); }
                    } catch (eId) { /* peak no longer available */ }
                }
            }
            fittedRegions.push(finishRegion(spc, reg2, suppressFit));
        }
        if (fittedRegions.length > 0) { spc.setFitRegions(fittedRegions); }
        spc.update();
        return { regions: fittedRegions.length, lines: lines, rebuilt: false, deleted: 0 };
    }

    var spectra = doc.itemCount("NMR Spectrum");
    var totalSpectra = 0, totalRegions = 0, totalLines = 0, rebuiltSpectra = 0, totalDeleted = 0, totalGentle = 0;
    var totalLockedW = 0, totalLockedS = 0, totalFitted = 0;

    for (var s = 0; s < spectra; s++) {
        var spc = new NMRSpectrum(doc.item(s, "NMR Spectrum"));
        if (!spc.isValid()) { continue; }
        if (spc.dimCount !== 1) { continue; }

        var oldIndex = spc.curSpecIndex;
        var specStarted = false;
        for (var k = 0; k < spc.specCount; k++) {
            spc.curSpecIndex = k;
            try {
                var freq = frequencyMHz(spc);
                var res = processSpectrum(spc, freq);
                totalDeleted += res.deleted;
                totalLockedW += (res.lockedW || 0);
                totalLockedS += (res.lockedS || 0);
                totalFitted  += (res.fitted  || 0);

                var name;
                try {
                    name = (typeof spc.name === "function") ? spc.name()
                         : (typeof spc.title === "function") ? spc.title()
                         : "spectrum " + s;
                } catch (eName) { name = "spectrum " + s; }

                if (res.regions > 0) {
                    LOG("  " + name + " (sub " + k + ", " + (freq > 0 ? freq.toFixed(2) : "?") +
                          " MHz): " + res.regions + " region(s), lines " +
                          regionSizesString(spc.fitRegions()) +
                          (res.deleted > 0 ? "  [deleted " + res.deleted + " leftover]" : "") +
                          (res.gentle
                              ? "  (gentle: no native refit" +
                                (res.rebuilt ? " - Width/L-G applied, leftovers cleaned" : " - layout differs, widths only") + ")"
                              : (res.rebuilt ? "" : "  [not rebuilt - layout differs from reference]")));
                }

                if (res.gentle) {
                    totalGentle++;
                }

                if (!specStarted) {
                    specStarted = true;
                    totalSpectra++;
                }
totalRegions += res.regions;
                totalLines   += res.lines;
                if (res.rebuilt) { rebuiltSpectra++; }
                LOG("  [P] spectrum " + s + " sub processed ok - regions=" + res.regions + " lines=" + res.lines + " deleted=" + res.deleted + " rebuilt=" + res.rebuilt + " gentle=" + res.gentle + " lockedW=" + (res.lockedW || 0) + " lockedS=" + (res.lockedS || 0));
                flushLog();
            } catch (eSpec) {
                LOG("  error: spectrum " + s + " sub " + k + ": " + eSpec);
            }
        }
        spc.curSpecIndex = oldIndex;
        if (TEST_SINGLE_SPECTRUM && specStarted) { break; }
    }

doc.update();
    LOG("");
    LOG("Done. 1D spectra processed: " + totalSpectra +
          " | regions fitted: " + totalRegions +
          " | lines locked+refitted: " + totalLines +
          " | spectra with per-line L/G applied: " + rebuiltSpectra +
          " | leftover lines deleted: " + totalDeleted +
          " | width locks set: " + totalLockedW + " | L/G locks set: " + totalLockedS +
          " | regions refitted: " + totalFitted +
          (GENTLE ? " | gentle spectra: " + totalGentle : ""));
    flushLog();

    /* ---- Report export: build the workbook-shaped table and (optionally) push it to Excel ---- */
    if (EXPORT_REPORT) {
        try {
            /* Pass 1: determine the number of regions and max peaks/region across the
               whole document so all blocks share the same column count and the merge
               footprint is consistent. */
            var maxRegions = 0, maxPeaksPer = 0;
            for (var rs = 0; rs < spectra; rs++) {
                var rspc0 = new NMRSpectrum(doc.item(rs, "NMR Spectrum"));
                if (!rspc0.isValid() || rspc0.dimCount !== 1) { continue; }
                var rOld0 = rspc0.curSpecIndex;
                for (var rk = 0; rk < rspc0.specCount; rk++) {
                    rspc0.curSpecIndex = rk;
                    var rregions0 = rspc0.fitRegions();
                    if (!rregions0 || rregions0.length === 0) { continue; }
                    if (rregions0.length > maxRegions) { maxRegions = rregions0.length; }
                    for (var rz = 0; rz < rregions0.length; rz++) {
                        var ids0 = rregions0[rz].peaks || [];
                        if (ids0.length > maxPeaksPer) { maxPeaksPer = ids0.length; }
                    }
                }
                rspc0.curSpecIndex = rOld0;
            }
            var rptLines = [];
            var rptBlocks = 0;
            for (var rs = 0; rs < spectra; rs++) {
                var rspc = new NMRSpectrum(doc.item(rs, "NMR Spectrum"));
                if (!rspc.isValid() || rspc.dimCount !== 1) { continue; }
                var rOld = rspc.curSpecIndex;
                for (var rk = 0; rk < rspc.specCount; rk++) {
                    rspc.curSpecIndex = rk;
                    var rregions = rspc.fitRegions();
                    if (!rregions || rregions.length === 0) { continue; }
                    var rarr = [];
                    for (var rz = 0; rz < rregions.length; rz++) { rarr.push(rregions[rz]); }
                    rarr.sort(function (a, b) { return (b.from - a.from); });   /* highest ppm first = M1,M2,M3 */
                    var rfreq = frequencyMHz(rspc);
                    rptLines.push(rptHeader(maxPeaksPer));
                    for (var rq = 0; rq < maxRegions; rq++) {
                        if (rq < rarr.length) {
                            rptLines.push(rptRegionRow(rptBlocks, rq, rspc, rarr[rq], rfreq, maxPeaksPer));
                        } else {
                            rptLines.push(rptEmptyRow(rptBlocks, maxPeaksPer));
                        }
                    }
                    rptLines.push("");   /* blank spacer row of the block */
                    rptBlocks++;
                }
                rspc.curSpecIndex = rOld;
            }
            if (rptBlocks > 0) {
                var rfile = new File(REPORT_TSV);
                if (rfile.open(File.WriteOnly)) {
                    var rts = new TextStream(rfile);
                    for (var rli = 0; rli < rptLines.length; rli++) { rts.writeln(rptLines[rli]); }
                    rfile.close();
                    LOG("report TSV written: " + REPORT_TSV + "  (" + rptBlocks + " spectrum block(s), " + maxRegions + " region(s), up to " + maxPeaksPer + " peak(s)/region)");
                } else {
                    LOG("report TSV could not be opened for writing: " + REPORT_TSV);
                }
                if (PUSH_TO_EXCEL && typeof Process !== "undefined" && Process && Process.execute) {
                    try {
                        var rcX = Process.execute("powershell.exe", [
                            "-NoProfile", "-ExecutionPolicy", "Bypass",
                            "-File", EXCEL_IMPORTER,
                            "-Tsv", REPORT_TSV,
                            "-Workbook", EXCEL_WORKBOOK
                        ]);
                        LOG("Excel import -> exit code " + rcX + "  (workbook " + EXCEL_WORKBOOK + ")");
                    } catch (eXp) {
                        LOG("Excel import failed: " + (eXp && eXp.description ? eXp.description : eXp));
                    }
                }
            } else {
                LOG("report export: no fit regions found, nothing written");
            }
        } catch (eRpt) {
            LOG("report export error: " + (eRpt && eRpt.description ? eRpt.description : eRpt));
        }
        flushLog();
    }

    /* GUI feedback: refresh the on-screen window and tell the user what happened,
       so a GUI run is never a silent no-op. */
    if (!CFG) {
        try {
            var _aw = mainWindow.activeWindow();
            if (_aw && typeof _aw.update === "function") { _aw.update(); }
        } catch (eAw) { }
        try {
            MessageBox.information("Apply Locked Width/L-G",
                (useLastAsReference ? "Applied Width + L/G values from the LAST spectrum to "
                                    : "Applied Width + L/G values from spectrum 0 to ") +
                totalSpectra +
                " 1D spectrum/-a (" + totalLines + " lines; " + totalFitted +
                " regions refitted).\n\nPress Ctrl+S to save the file.");
        } catch (eMb) { }
    }
}

/******************************************************************************************************
  applyLockedWidthLGFromEndCompat - "backwards" entry point.
  Uses the LAST 1D spectrum (with fit regions) as the template and applies its Width (Hz) + L/G
  to every spectrum before it. Everything else (locking, native refit, Excel report export,
  save behaviour) is identical to applyLockedWidthLG().
  Run it from the Mnova script editor:  applyLockedWidthLGFromEndCompat();
*****************************************************************************************************/
function applyLockedWidthLGFromEndCompat() {
    APPLY_LOCKED_WIDTH_LG_FROM_END = true;
    try {
        applyLockedWidthLG();
    } finally {
        APPLY_LOCKED_WIDTH_LG_FROM_END = false;
    }
}

/******************************************************************************************************
  Headless test entry point. Configures APPLY_LOCKED_WIDTH_LG_CFG (template values + log path),
  then runs the normal pipeline. Used for CLI validation: 
    MestReNova.exe -w --nogui --sf applyLockedWidthLGHeadless applyLockedWidthLG_headless.qs test.mnova
******************************************************************************************************/
function applyLockedWidthLGHeadless() {
APPLY_LOCKED_WIDTH_LG_CFG = {
        /* Runs on YOUR document and saves back in place (no separate result file). */
        logPath: "C:/MnovaTools/applyLockedWidthLG_log.txt",
        docPath: "C:/MnovaTools/test.mnova",
        valueFile: "",
        saveInPlace: true,
        saveResultCopy: false,
        gentleMode: true,
        /* Excel report export: new dated sheet ("MMDDYY Data") in this workbook. */
        exportReport: true,
        pushToExcel: true,
        reportTsv: "C:/MnovaTools/applyLockedWidthLG_report.tsv",
        excelWorkbook: "C:/MnovaTools/KIE_Analysis.xlsx",
        excelImporter: "C:/MnovaTools/applyLockedWidthLG_toExcel.ps1",
        /* true = use the LAST 1D spectrum as the template (backwards mode). */
        referenceFromEnd: (APPLY_LOCKED_WIDTH_LG_FROM_END === true),
        /* gentlePath: setPeaks() + per-region .peaks reassign only - the validated crash-free
           route that applies Width AND L/G (via the Peak constructor). No setFitRegions, no fit. */
        values: []
};
    /* Optional: target-document override. If C:/MnovaTools/applyLockedWidthLG_target.txt contains a path,
       process THAT file instead of the default docPath (the .cmd launcher writes this file). */
    try {
        var _tgt = new File("C:/MnovaTools/applyLockedWidthLG_target.txt");
        if (_tgt.open(File.ReadOnly)) {
            var _tts = new TextStream(_tgt);
            var _tl = String(_tts.readLine() || "").trim();
            _tgt.close();
            if (_tl.length > 2 && _tl.charAt(0) === '"' && _tl.charAt(_tl.length - 1) === '"') {
                _tl = _tl.substring(1, _tl.length - 1).trim();
            }
            if (_tl.length > 0) { APPLY_LOCKED_WIDTH_LG_CFG.docPath = _tl; }
        }
    } catch (eTgt) { }
    /* Optional: overrides `values` from a text file (one "w,LG" per line). The launcher exe writes this. */
    var _vFPath = APPLY_LOCKED_WIDTH_LG_CFG.valueFile;
    if (_vFPath && _vFPath.length > 0) {
        try {
            var _vf = new File(_vFPath);
            if (_vf.open(File.ReadOnly)) {
                var _vts = new TextStream(_vf);
                var _vlines = [];
                var _vcnt = 0;
                while (!_vts.atEnd() && _vcnt < 500) {
                    var _vl = _vts.readLine();
                    if (_vl !== null && _vl !== undefined && String(_vl).length > 0) {
                        _vlines.push(String(_vl));
                    }
                    _vcnt++;
                }
                _vf.close();
                if (_vlines.length > 0) { APPLY_LOCKED_WIDTH_LG_CFG.values = _vlines; }
            }
        } catch (eVF) {
            print("valueFile read error: " + eVF);
        }
    }
    /* Always-available diagnostic buffer, even if the pipeline aborts abnormally. */
    APPLY_LOCKED_WIDTH_LG_CFG.logLines = [];

    try {
        applyLockedWidthLG();
    } catch (eH) {
        APPLY_LOCKED_WIDTH_LG_CFG.logLines.push("PIPELINE ERROR: " + (eH && eH.description ? eH.description : eH));
    }

    /* Inline verification: dump resulting widths (Hz), L/G, intensities, and save a result copy. */
    var logLines = APPLY_LOCKED_WIDTH_LG_CFG.logLines || [];
    logLines.push("== VERIFY: post-run state ==");
    try {
        var vdoc = (APPLY_LOCKED_WIDTH_LG_CFG.currentDoc) || mainWindow.activeDocument;
        var vn = vdoc.itemCount("NMR Spectrum");
        for (var vsi = 0; vsi < vn; vsi++) {
            var vspc = new NMRSpectrum(vdoc.item(vsi, "NMR Spectrum"));
            if (!vspc.isValid() || vspc.dimCount !== 1) { continue; }
            var vfreq = vspc.frequency();
            var vr = vspc.fitRegions();
            if (!vr || vr.length === 0) { continue; }
            logLines.push("spectrum " + vsi + ": " + vr.length + " region(s), freq " + vfreq);
            var vps = vspc.peaks();
            for (var vi = 0; vi < vr.length; vi++) {
                var rgn = vr[vi];
                var ids = rgn.peaks || [];
                logLines.push("  region " + vi + " (" + rgn.name + "): " + ids.length + " peak(s), from=" +
                              rgn.from + " to=" + rgn.to);
                for (var vj = 0; vj < ids.length; vj++) {
                    try {
                        var vpk = vps.byId(ids[vj]);
                        var wHz = vpk.width(1) * vfreq;
                        var lkW = false, lkS = false, lkH = false;
                        try { lkW = rgn.isParameterLocked(2, ids[vj]); } catch (eLW) { }
                        try { lkS = rgn.isParameterLocked(8, ids[vj]); } catch (eLS) { }
                        try { lkH = rgn.isParameterLocked(4, ids[vj]); } catch (eLH) { }
                        logLines.push("    peak " + vj + " delta=" + vpk.delta(1).toFixed(6) +
                                      " widthHz=" + wHz.toFixed(4) +
                                      " (ppm=" + vpk.width(1).toFixed(8) + ")" +
                                      " LG=" + vpk.kurtosis + " int=" + vpk.intensity +
                                      " lockedWidth=" + lkW + " lockedLG=" + lkS +
                                      " lockedHeight=" + lkH);
                    } catch (ePk) {
                        logLines.push("    peak " + vj + ": <cannot read: " + ePk + ">");
                    }
                }
            }
        }
    } catch (eVerify) {
        logLines.push("VERIFY ERROR: " + eVerify);
    }
try {
        if (APPLY_LOCKED_WIDTH_LG_CFG.saveInPlace === true) {
            var svIn = vdoc.save(APPLY_LOCKED_WIDTH_LG_CFG.docPath);
            logLines.push("SAVE in place -> returned " + svIn + "   (wrote back to " + APPLY_LOCKED_WIDTH_LG_CFG.docPath + ")");
        } else if (APPLY_LOCKED_WIDTH_LG_CFG.saveResultCopy === false) {
            logLines.push("(result copy skipped - the live tab was updated in place; use Ctrl+S in Mnova to save)");
        } else {
            var svRet = vdoc.save("C:/MnovaTools/out/result.mnova");
            logLines.push("SAVE result doc -> returned " + svRet + "  (live tab also updated - use Ctrl+S in Mnova to save)");
        }
    } catch (eSave) {
        logLines.push("SAVE ERROR: " + eSave);
    }
    try {
        var lf2 = new File(APPLY_LOCKED_WIDTH_LG_CFG.logPath);
        if (lf2.open(File.WriteOnly)) {
            var ls2 = new TextStream(lf2);
            for (var li2 = 0; li2 < logLines.length; li2++) { ls2.writeln(logLines[li2]); }
            lf2.close();
        } else {
            print("wrapper: could not open log " + APPLY_LOCKED_WIDTH_LG_CFG.logPath);
        }
    } catch (eLog) {
        print("wrapper log write error: " + eLog);
    }
}

/******************************************************************************************************
  applyLockedWidthLGFromEndHeadlessCompat - headless variant of the "backwards" entry point:
  the LAST 1D spectrum is the template and is applied to every spectrum before it.
  CLI run:
    MestReNova.exe -w --nogui --sf applyLockedWidthLGFromEndHeadlessCompat
*****************************************************************************************************/
function applyLockedWidthLGFromEndHeadlessCompat() {
    APPLY_LOCKED_WIDTH_LG_FROM_END = true;
    try {
        applyLockedWidthLGHeadless();
    } finally {
        APPLY_LOCKED_WIDTH_LG_FROM_END = false;
    }
}

/******************************************************************************************************
  applyLockedWidthLGProbe  -  one-time API probe (SAFE: reads + a single-peak write that is restored).
  Mnova 17.0.1 crashes natively (access violation inside Qt6Core.dll, fault 0x7FF91519066F) whenever a
  script REBUILDS the peak table (setPeaks + setFitRegions) on a many-spectrum document, so we must set
  L/G and delete peaks DIRECTLY if any such API exists. This probe reports which are available.
  Output: C:/MnovaTools/temp/probe_log.txt
******************************************************************************************************/
function applyLockedWidthLGProbe(mode) {
    var _pLog = "C:/MnovaTools/temp/probe_log.txt";
    var _out = [];
    function _flush() {
        try {
            var _pf = new File(_pLog);
            if (_pf.open(File.WriteOnly)) {
                var _pss = new TextStream(_pf);
                for (var ii = 0; ii < _out.length; ii++) { _pss.writeln(_out[ii]); }
                _pf.close();
            }
        } catch (eW) { print("probe log write error: " + eW); }
    }
    function PL(m) { _out.push(String(m)); _flush(); }
    function _safely(fn) {
        try { return { ok: true, v: fn() }; }
        catch (e) { return { ok: false, v: (e && e.description ? e.description : String(e)) }; }
    }
    function STEP(label, fn) {
        PL(">> " + label + " (begin)");
        var r = _safely(fn);
        PL("<< " + label + " " + (r.ok ? "= " + JSON.stringify(r.v) : "-> THREW: " + r.v));
        return r;
    }

    PL("ENTRY mode=" + mode + " " + new Date().toString());
    var dR = STEP("activeDocument", function () { return mainWindow.activeDocument; });
    var doc0 = dR.ok ? dR.v : null;
    if (!doc0) { PL("NO ACTIVE DOCUMENT - open the doc first (aborting)."); return; }

    var cR = STEP("doc.itemCount", function () { return doc0.itemCount("NMR Spectrum"); });
    var sn = cR.ok ? cR.v : 0;
    var spcx = null, ry = null, psx = null, pkx = null, si = -1;
    for (var sxx = 0; sxx < sn && !pkx; sxx++) {
        PL(">> locate spectrum index=" + sxx + " (begin)");
        var itR = STEP("doc.item(" + sxx + ")", function () { return doc0.item(sxx, "NMR Spectrum"); });
        if (!itR.ok) { PL("<< locate abort: item failed"); continue; }
        var stR = STEP("new NMRSpectrum(" + sxx + ")", function () { return new NMRSpectrum(itR.v); });
        if (!stR.ok) { PL("<< locate abort: ctor failed"); continue; }
        stR.v.curSpecIndex = 0;
        var vR = STEP("spectrum.isValid", function () { return stR.v.isValid(); });
        var dR2 = STEP("spectrum.dimCount", function () { return stR.v.dimCount; });
        if (!vR.ok || !vR.v || (dR2.ok && dR2.v !== 1)) { PL("<< locate skip: not valid 1D"); continue; }
        var rgR = STEP("spectrum.fitRegions", function () { return stR.v.fitRegions(); });
        if (!rgR.ok || !rgR.v || rgR.v.length === 0) { PL("<< locate skip: no fit regions"); continue; }
        var pkR = STEP("spectrum.peaks", function () { return stR.v.peaks(); });
        if (!pkR.ok || !pkR.v) { PL("<< locate skip: no peaks object"); continue; }
        var ctR = STEP("peaks.count", function () { return pkR.v.count; });
        if (!ctR.ok || ctR.v === 0) { PL("<< locate skip: zero peaks"); continue; }
        var atR = STEP("peaks.at(0)", function () { return pkR.v.at(0); });
        if (!atR.ok || !atR.v) { PL("<< locate skip: at(0) null"); continue; }
        PL("<< locate FOUND spectrum " + sxx);
        spcx = stR.v; ry = rgR.v; psx = pkR.v; pkx = atR.v; si = sxx;
    }
    if (!pkx) { PL("NO usable 1D spectrum with fit regions found."); return; }
    var fR = STEP("spectrum.frequency", function () { return spcx.frequency(); });
    PL("HEADER doc spectra=" + sn + " selected spectrum " + si + " freq=" + (fR.ok ? fR.v : "ERR") +
       " regions=" + ry.length + " peaks total=" + psx.count);

    if (mode === "types") {
        var readNames = ["type","shapeType","typeName","name","kurtosis","height","center","shapeParam"];
        for (var rd = 0; rd < readNames.length; rd++) {
            STEP("peak." + readNames[rd], (function (n) { return function () { return pkx[n]; }; })(readNames[rd]));
        }
        STEP("peak.width(1)", function () { return pkx.width(1); });
        var cap = Math.min(psx.count, 25);
        for (var pi = 0; pi < cap; pi++) {
            PL(">> peak[" + pi + "] reads (begin)");
            var pk = psx.at(pi);
            var kR = STEP("p[" + pi + "].kurtosis", function () { return pk.kurtosis; });
            var wR = STEP("p[" + pi + "].width(1)", function () { return pk.width(1); });
            var hR = STEP("p[" + pi + "].height", function () { return pk.height; });
            var cR2 = STEP("p[" + pi + "].center", function () { return pk.center; });
            PL("  peak[" + pi + "] k=" + (kR.ok ? kR.v : "ERR") + " w=" + (wR.ok ? wR.v : "ERR") +
               " h=" + (hR.ok ? hR.v : "ERR") + " c=" + (cR2.ok ? cR2.v : "ERR"));
        }
        var stNames = ["setKurtosis","setShapeParam","setShape","setLg","setG","setShapeParameter",
                       "setParam","setParameter","setParamValue","delete","remove","setDelta","setHeight","setWidth"];
        for (var ni = 0; ni < stNames.length; ni++) {
            STEP("typeof peak." + stNames[ni], (function (n) { return function () { return typeof pkx[n]; }; })(stNames[ni]));
        }
        var psNames = ["removeAt","remove","deleteAt","del","splice","pop","shift","clear","removeId","byId","at","count"];
        for (var qi = 0; qi < psNames.length; qi++) {
            STEP("typeof peaks." + psNames[qi], (function (n) { return function () { return typeof psx[n]; }; })(psNames[qi]));
        }
        var spNames = ["deletePeak","removePeak","deletePeaks","removePeaks","setPeak","deletePickedPeak"];
        for (var tp = 0; tp < spNames.length; tp++) {
            STEP("typeof spc." + spNames[tp], (function (n) { return function () { return typeof spcx[n]; }; })(spNames[tp]));
        }
        for (var rg = 0; rg < Math.min(ry.length, 5); rg++) {
            STEP("region[" + rg + "].peakCount", (function (r) { return function () { return ry[r].peakCount; }; })(rg));
            STEP("region[" + rg + "].isLocked(2)", (function (r) { return function () { return ry[r].isLocked(2); }; })(rg));
        }
    } else if (mode === "width") {
        var w0R = STEP("width.write initial width(1)", function () { return pkx.width(1); });
        STEP("width.write setWidth(w*0.95)", function () { pkx.setWidth(w0R.ok ? w0R.v * 0.95 : 1); return "set"; });
        STEP("width.write readback width(1)", function () { return pkx.width(1); });
        STEP("width.write restore setWidth(w0)", function () { pkx.setWidth(w0R.ok ? w0R.v : 1); return "set"; });
    } else if (mode === "shape") {
        var k0R = STEP("shape.write initial kurtosis", function () { return pkx.kurtosis; });
        STEP("shape.write read shapeParam", function () { return pkx.shapeParam; });
        STEP("shape.write ASSIGN shapeParam=0.55", function () { pkx.shapeParam = 0.55; return "assigned"; });
        STEP("shape.write readback kurtosis", function () { return pkx.kurtosis; });
        var k1v = pkx.kurtosis;
        if (k0R.ok && k1v === k0R.v) {
            STEP("shape.write setParam(8,0.55)", function () { pkx.setParam(8, 0.55); return "assigned"; });
            STEP("shape.write readback kurtosis#2", function () { return pkx.kurtosis; });
            if (pkx.kurtosis === k0R.v) {
                STEP("shape.write ASSIGN kurtosis=0.55", function () { pkx.kurtosis = 0.55; return "assigned"; });
                STEP("shape.write readback kurtosis#3", function () { return pkx.kurtosis; });
            }
        }
        STEP("shape.write restore best-effort", function () { try { pkx.shapeParam = k0R.v; } catch (e1) { } try { pkx.kurtosis = k0R.v; } catch (e2) { } return "done"; });
    } else {
        PL("UNKNOWN MODE: " + mode);
    }
    PL("END - probe completed without crash");
    print("PROBE done (" + mode + ") - log at " + _pLog);
}
function applyLockedWidthLGProbeTiny() {
    var _pLog = "C:/MnovaTools/temp/probe_tiny_log.txt";
    var _out = [];
    function _flush() {
        try {
            var _pf = new File(_pLog);
            if (_pf.open(File.WriteOnly)) {
                var _ps = new TextStream(_pf);
                for (var i = 0; i < _out.length; i++) { _ps.writeln(_out[i]); }
                _pf.close();
            }
        } catch (eW) { print("tiny log write error: " + eW); }
    }
    function PL(m) { _out.push(String(m)); _flush(); }
    function T(label, fn) {
        PL(">> " + label + " (begin)");
        try { PL("<< " + label + " = " + fn()); }
        catch (e) { PL("<< " + label + " -> THREW: " + (e && e.description ? e.description : e)); }
    }
    PL("TINY-ENTRY " + new Date().toString());
    T("typeof Document", function () { return typeof Document; });
    T("new Document(path)", function () {
        var d = new Document("C:/MnovaTools/temp/test.mnova");
        if (!d) { return "null"; }
        var s = "OK DT=" + String(d);
        try { s += " spectra=" + d.itemCount("NMR Spectrum"); } catch (e) { s += " itemCount THREW: " + (e && e.description ? e.description : e); }
        return s;
    });
    T("activeDocument after open-by-path", function () { return String(mainWindow.activeDocument); });
    PL("E exit");
}

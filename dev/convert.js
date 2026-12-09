/* convert.js - high-performance two-way BOM converter for Excel (Office.js).
 *   mode "growing" = FlattenBOM.bas  (formula-driven purchase list that grows by itself)
 *   mode "fixed"   = FlattenBOM1.bas (purchase list written once, fixed rows)
 *   restore        = rebuilds converted (plain) BOM sheets back into automated BOM sheets
 * Runs inside Excel (desktop / web / Mac). Nothing leaves the workbook.
 */
(function (root) {
  "use strict";

  var CAP = 40;
  var PL_LAST = 4 + CAP + 3;   // last purchase-list row carrying formulas (growing mode)
  var BOTTOM = 320;
  var KGM2 = "kg/m²";
  var MASTER = "Master Unique Materials";
  var BLANK = "BOM Blank";
  var COMPILED = "Compiled Purchase List";
  var COLS_PO = [22, 23, 24, 25, 27];      // V W X Y AA : typed stock / PO inputs
  var PO_OFFSETS = [7, 8, 9, 10, 12];      // 0-based offsets inside O..AA (O=0 .. AA=12)
  var PAD = 4;                             // empty rows on top of Compiled Purchase List
  var BLOCK = 13;                          // purchase list is O..AA = 13 columns
  var STRIDE = BLOCK + 1;                  // one gap column between lists

  function colLetter(n) {
    var s = "";
    while (n > 0) { var m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
    return s;
  }
  function isBlank(v) { return v === "" || v === null || v === undefined; }
  function isFormula(f) { return typeof f === "string" && f.charAt(0) === "="; }
  function runExcel(fn) {
    if (root.BomTools && typeof root.BomTools.runExcel === "function") return root.BomTools.runExcel(fn);
    try {
      if (typeof Office !== "undefined" && Office.context && Office.context.requirements &&
          Office.context.requirements.isSetSupported("ExcelApi", "1.9")) {
        return Excel.run({ delayForCellEdit: true }, fn);
      }
    } catch (e) { /* fall through */ }
    return Excel.run(fn);
  }

  /* ---------- Excel calculation & screen-update suspension helpers ---------- */
  function canSuspendScreen() {
    try {
      return typeof Office !== "undefined" &&
        Office.context && Office.context.requirements &&
        Office.context.requirements.isSetSupported("ExcelApi", "1.10");
    } catch (e) { return false; }
  }
  function pauseExcel(context) {
    try { context.application.suspendApiCalculationUntilNextSync(); } catch (e) { /* ignore */ }
    try {
      if (canSuspendScreen() && typeof context.application.suspendScreenUpdatingUntilNextSync === "function") {
        context.application.suspendScreenUpdatingUntilNextSync();
      }
    } catch (e) { /* ignore */ }
  }
  function setManualCalc(wb, prevCalcMode) {
    try {
      if (prevCalcMode !== Excel.CalculationMode.manual) {
        wb.application.calculationMode = Excel.CalculationMode.manual;
      }
    } catch (e) { /* ignore */ }
  }
  async function restoreCalcAndRecalc(context, wb, prevCalcMode) {
    try {
      if (prevCalcMode !== null) wb.application.calculationMode = prevCalcMode;
      if (Excel.CalculationType && Excel.CalculationType.fullRebuild) {
        wb.application.calculate(Excel.CalculationType.fullRebuild);
      } else {
        wb.application.calculate(Excel.CalculationType.full);
      }
      await context.sync();
    } catch (e) {
      try {
        wb.application.calculate(Excel.CalculationType.full);
        await context.sync();
      } catch (e2) { /* ignore */ }
    }
  }

  /* Write Excel 365 dynamic array formulas (SORT/UNIQUE/FILTER/# spill refs).
   * Note: Office.js Range only exposes `.formulas` (NOT VBA's `.formulas2`); Range.formulas natively parses Excel 365 dynamic arrays. */
  function setDynamicFormulas(range, arr2d) {
    range.formulas = arr2d;
  }

  function ab5Formula(tot) {
    var C = "$C$5:$C$" + tot;
    return '=IFERROR(SORT(UNIQUE(FILTER(' + C + ',(' + C + '<>"")*(' + C + '<>"Materials")))),"")';
  }

  function ae2Formula() {
    return '=IF($AB$5="",0,ROWS($AB$5#))';
  }

  function areaWeightFormula(r) {
    return "=I" + r + "*G" + r + '*IF(H' + r + '="",1,H' + r + ")*IF(ISNUMBER(D" + r + "),IF(ISNUMBER(E" + r + "),D" + r + "*E" + r + "/10^6,D" + r + "/10^6),0)";
  }

  function normalizeNestOpts(opts) {
    opts = opts || {};
    var nest2D = opts.nest2D !== false;
    var rawWaste = opts.areaWastePct;
    var areaWastePct = (rawWaste === undefined || rawWaste === null || rawWaste === "")
      ? 25
      : Number(rawWaste);
    if (!isFinite(areaWastePct) || areaWastePct < 0) areaWastePct = 0;
    var kerfMm = Number(opts.kerfMm);
    if (!isFinite(kerfMm) || kerfMm < 0) kerfMm = 0;
    return { nest2D: nest2D, areaWastePct: areaWastePct, kerfMm: kerfMm };
  }

  function maxRectsPackCount(pieces, binW, binH, metric, kerf) {
    if (!pieces.length) return 0;
    var effW = binW + kerf, effH = binH + kerf;
    var bins = [];
    for (var p = 0; p < pieces.length; p++) {
      var pc = pieces[p];
      var pw = pc.w + kerf, ph = pc.h + kerf;
      var bestBin = -1, bestRectIdx = -1, bestRw = 0, bestRh = 0;
      var bestScore1 = Infinity, bestScore2 = Infinity;

      for (var b = 0; b < bins.length; b++) {
        var rects = bins[b];
        for (var r = 0; r < rects.length; r++) {
          var fr = rects[r];
          // Try upright orientation
          if (pw <= fr.w + 1e-6 && ph <= fr.h + 1e-6) {
            var s1, s2;
            if (metric === "bssf") {
              s1 = Math.min(fr.w - pw, fr.h - ph);
              s2 = Math.max(fr.w - pw, fr.h - ph);
            } else {
              s1 = fr.w * fr.h - pw * ph;
              s2 = Math.min(fr.w - pw, fr.h - ph);
            }
            if (s1 < bestScore1 - 1e-9 || (Math.abs(s1 - bestScore1) <= 1e-9 && s2 < bestScore2 - 1e-9)) {
              bestBin = b; bestRectIdx = r; bestRw = pw; bestRh = ph;
              bestScore1 = s1; bestScore2 = s2;
            }
          }
          // Try 90-degree rotated orientation
          if (Math.abs(pw - ph) > 1e-6 && ph <= fr.w + 1e-6 && pw <= fr.h + 1e-6) {
            var r1, r2;
            if (metric === "bssf") {
              r1 = Math.min(fr.w - ph, fr.h - pw);
              r2 = Math.max(fr.w - ph, fr.h - pw);
            } else {
              r1 = fr.w * fr.h - pw * ph;
              r2 = Math.min(fr.w - ph, fr.h - pw);
            }
            if (r1 < bestScore1 - 1e-9 || (Math.abs(r1 - bestScore1) <= 1e-9 && r2 < bestScore2 - 1e-9)) {
              bestBin = b; bestRectIdx = r; bestRw = ph; bestRh = pw;
              bestScore1 = r1; bestScore2 = r2;
            }
          }
        }
      }

      if (bestBin < 0) {
        // Open a new standard sheet
        var canNormal = (pw <= effW + 1e-6 && ph <= effH + 1e-6);
        var canRot = (ph <= effW + 1e-6 && pw <= effH + 1e-6);
        if (!canNormal && !canRot) return Infinity;
        bins.push([{ x: 0, y: 0, w: effW, h: effH }]);
        bestBin = bins.length - 1;
        bestRectIdx = 0;
        if (canNormal && (!canRot || pw >= ph)) {
          bestRw = pw; bestRh = ph;
        } else {
          bestRw = ph; bestRh = pw;
        }
      }

      var chosenBin = bins[bestBin];
      var chosen = chosenBin[bestRectIdx];
      var px = chosen.x, py = chosen.y;
      var nextRects = [];

      for (var j = 0; j < chosenBin.length; j++) {
        var f = chosenBin[j];
        if (px >= f.x + f.w - 1e-6 || px + bestRw <= f.x + 1e-6 ||
            py >= f.y + f.h - 1e-6 || py + bestRh <= f.y + 1e-6) {
          nextRects.push(f);
          continue;
        }
        if (px > f.x + 1e-6) {
          nextRects.push({ x: f.x, y: f.y, w: px - f.x, h: f.h });
        }
        if (px + bestRw < f.x + f.w - 1e-6) {
          nextRects.push({ x: px + bestRw, y: f.y, w: (f.x + f.w) - (px + bestRw), h: f.h });
        }
        if (py > f.y + 1e-6) {
          nextRects.push({ x: f.x, y: f.y, w: f.w, h: py - f.y });
        }
        if (py + bestRh < f.y + f.h - 1e-6) {
          nextRects.push({ x: f.x, y: py + bestRh, w: f.w, h: (f.y + f.h) - (py + bestRh) });
        }
      }

      // Prune rectangles wholly contained within another free rectangle
      var pruned = [];
      for (var a = 0; a < nextRects.length; a++) {
        var ra = nextRects[a];
        if (ra.w <= 1e-6 || ra.h <= 1e-6) continue;
        var inside = false;
        for (var b2 = 0; b2 < nextRects.length; b2++) {
          if (a === b2) continue;
          var rb = nextRects[b2];
          if (ra.x >= rb.x - 1e-6 && ra.y >= rb.y - 1e-6 &&
              ra.x + ra.w <= rb.x + rb.w + 1e-6 && ra.y + ra.h <= rb.y + rb.h + 1e-6) {
            inside = true;
            break;
          }
        }
        if (!inside) pruned.push(ra);
      }
      bins[bestBin] = pruned;
    }
    return bins.length;
  }

  function packMaterialSheets(cuts, sl, sw, opts) {
    var nOpts = normalizeNestOpts(opts);
    var S1 = Math.max(Number(sl) || 0, Number(sw) || 0);
    var S2 = Math.min(Number(sl) || 0, Number(sw) || 0);
    var sheetArea = S1 * S2;
    if (!(sheetArea > 0) || !Array.isArray(cuts) || !cuts.length) {
      return {
        sheets: 0,
        rawWeightSheets: 0,
        areaFloorSheets: 0,
        initNetWt: 0,
        areaOnlyNetWt: 0,
        oversizedWarnings: []
      };
    }

    var areaWt = (opts && Number(opts.areaWt) > 0) ? Number(opts.areaWt) : 0;
    var rawArea = 0;
    var areaOnlyRawArea = 0;
    var bufferedArea = 0;
    var oversizedBufferedArea = 0;
    var extraFullSheets = 0;
    var packPieces = [];
    var oversizedWarnings = [];

    var pushPieces = function (pw, ph, qty) {
      var whole = Math.floor(qty + 1e-9);
      var frac = qty - whole;
      var capCount = Math.min(whole, 2500);
      for (var i = 0; i < capCount; i++) packPieces.push({ w: pw, h: ph });
      if (whole > 2500) {
        // Guard against extreme synthetic counts while keeping area bound exact
        extraFullSheets += Math.ceil(((whole - 2500) * pw * ph) / sheetArea - 1e-9);
      }
      if (frac > 1e-6) {
        var fracArea = pw * ph * frac;
        var fs = Math.sqrt(fracArea);
        if (fs <= S2 + 1e-6) packPieces.push({ w: fs, h: fs });
        else packPieces.push({ w: Math.min(S1, fracArea / S2), h: S2 });
      }
    };

    for (var i = 0; i < cuts.length; i++) {
      var c = cuts[i];
      if (!c) continue;
      var qty = Number(c.qty);
      if (!isFinite(qty) || qty <= 0) continue;

      if (c.kind === "rect") {
        var l = Number(c.l), w = Number(c.w);
        if (!isFinite(l) || l <= 0 || !isFinite(w) || w <= 0) continue;
        var pArea = l * w;
        rawArea += pArea * qty;
        var pLong = Math.max(l, w), pShort = Math.min(l, w);
        var fits = (pLong <= S1 + 1e-6) && (pShort <= S2 + 1e-6);
        if (!fits) {
          var ovArea = pArea * qty * (1 + nOpts.areaWastePct / 100);
          bufferedArea += ovArea;
          oversizedBufferedArea += ovArea;
          var rLabel = c.row ? ("row " + c.row + ": ") : "";
          var mLabel = c.mat ? ("'" + c.mat + "' ") : "";
          oversizedWarnings.push(
            rLabel + mLabel + "(" + Math.round(l) + " × " + Math.round(w) + " mm) exceeds standard sheet " +
            Math.round(Number(sl)) + " × " + Math.round(Number(sw)) + " mm — estimated by area + " +
            nOpts.areaWastePct + "% waste buffer"
          );
        } else {
          bufferedArea += pArea * qty;
          if (nOpts.nest2D) pushPieces(pLong, pShort, qty);
        }
      } else if (c.kind === "area") {
        var aMm2 = Number(c.area);
        if (!isFinite(aMm2) || aMm2 <= 0) continue;
        rawArea += aMm2 * qty;
        areaOnlyRawArea += aMm2 * qty;
        var effArea = aMm2 * (1 + nOpts.areaWastePct / 100);
        bufferedArea += effArea * qty;

        if (nOpts.nest2D) {
          var wholeA = Math.floor(qty + 1e-9);
          var fracA = qty - wholeA;
          var fullEach = Math.floor(effArea / sheetArea);
          if (fullEach >= 1 && wholeA > 0) {
            extraFullSheets += fullEach * wholeA;
          }
          var remEach = effArea - fullEach * sheetArea;
          if (remEach > 1e-6 && wholeA > 0) {
            var side = Math.sqrt(remEach);
            if (side <= S2 + 1e-6) {
              pushPieces(side, side, wholeA);
            } else {
              pushPieces(Math.min(S1, remEach / S2), S2, wholeA);
            }
          }
          if (fracA > 1e-6) {
            var fracEff = effArea * fracA;
            var fFull = Math.floor(fracEff / sheetArea);
            extraFullSheets += fFull;
            var fRem = fracEff - fFull * sheetArea;
            if (fRem > 1e-6) {
              var fs2 = Math.sqrt(fRem);
              if (fs2 <= S2 + 1e-6) packPieces.push({ w: fs2, h: fs2 });
              else packPieces.push({ w: Math.min(S1, fRem / S2), h: S2 });
            }
          }
        }
      }
    }

    var rawWeightSheets = rawArea > 1e-6 ? Math.ceil(rawArea / sheetArea - 1e-9) : 0;
    var areaFloorSheets = bufferedArea > 1e-6 ? Math.ceil(bufferedArea / sheetArea - 1e-9) : 0;
    var finalSheets = areaFloorSheets;

    if (nOpts.nest2D && (packPieces.length || extraFullSheets > 0 || oversizedBufferedArea > 0)) {
      var bestBins = packPieces.length ? Infinity : 0;
      if (packPieces.length) {
        var sorters = [
          function (a, b) { return (b.w * b.h) - (a.w * a.h) || Math.max(b.w, b.h) - Math.max(a.w, a.h); },
          function (a, b) { return Math.max(b.w, b.h) - Math.max(a.w, a.h) || Math.min(b.w, b.h) - Math.min(a.w, a.h); },
          function (a, b) { return (b.w + b.h) - (a.w + a.h) || (b.w * b.h) - (a.w * a.h); },
          function (a, b) { return Math.min(b.w, b.h) - Math.min(a.w, a.h) || Math.max(b.w, b.h) - Math.max(a.w, a.h); }
        ];
        var minPieceAreaBins = Math.ceil(packPieces.reduce(function (s, p) { return s + p.w * p.h; }, 0) / sheetArea - 1e-9);
        var metrics = ["bssf", "baf"];
        outer:
        for (var si = 0; si < sorters.length; si++) {
          var ordered = packPieces.slice().sort(sorters[si]);
          for (var mi = 0; mi < metrics.length; mi++) {
            var count = maxRectsPackCount(ordered, S1, S2, metrics[mi], nOpts.kerfMm);
            if (count < bestBins) bestBins = count;
            if (bestBins <= minPieceAreaBins) break outer;
          }
        }
        if (!isFinite(bestBins)) bestBins = areaFloorSheets;
      }
      var ovSheets = oversizedBufferedArea > 1e-6 ? Math.ceil(oversizedBufferedArea / sheetArea - 1e-9) : 0;
      finalSheets = Math.max(areaFloorSheets, bestBins + extraFullSheets + ovSheets);
    }

    return {
      sheets: finalSheets,
      rawWeightSheets: rawWeightSheets,
      areaFloorSheets: areaFloorSheets,
      initNetWt: areaWt > 0 ? (areaWt * rawArea / 1e6) : 0,
      areaOnlyNetWt: areaWt > 0 ? (areaWt * areaOnlyRawArea / 1e6) : 0,
      oversizedWarnings: oversizedWarnings
    };
  }

  function extractKgm2CutsFromSnapshot(S, master) {
    var byMat = {};
    for (var r = 6; r <= S.lastOld; r++) {
      var rawMat = S.val(r, 3);
      if (isBlank(rawMat)) continue;
      var mat = String(rawMat).trim();
      var info = master[rawMat] || master[mat];
      if (!info || info.unit !== KGM2) continue;
      var qty = Number(S.val(r, 7));
      if (!isFinite(qty) || qty <= 0) continue;
      var rawH = S.val(r, 8);
      var setMul = isBlank(rawH) ? 1 : Number(rawH);
      if (!isFinite(setMul) || setMul <= 0) continue;
      var qtyEff = qty * setMul;
      var dVal = Number(S.val(r, 4));
      if (!isFinite(dVal) || dVal <= 0) continue;
      var eRaw = S.val(r, 5);
      var eStr = String(eRaw == null ? "" : eRaw).trim();
      var eVal = eStr === "" ? NaN : Number(eRaw);
      var key = mat.toLowerCase();
      var list = byMat[key] || (byMat[key] = []);
      if (eStr !== "" && isFinite(eVal) && eVal > 0) {
        list.push({ kind: "rect", l: dVal, w: eVal, qty: qtyEff, mat: mat, row: r - 1 });
      } else if (eStr === "") {
        list.push({ kind: "area", area: dVal, qty: qtyEff, mat: mat, row: r - 1 });
      }
    }
    return byMat;
  }

  function extractKgm2CutsFromBomValues(bomVals, tot, master) {
    var byMat = {};
    var maxIdx = (tot && tot > 5) ? Math.min(bomVals.length, tot - 5) : bomVals.length;
    for (var idx = 0; idx < maxIdx; idx++) {
      var row = bomVals[idx];
      if (!row) continue;
      if (String(row[8] || "").trim().toLowerCase() === "total:") break;
      var rawMat = row[2];
      if (isBlank(rawMat)) continue;
      var mat = String(rawMat).trim();
      var info = master[rawMat] || master[mat];
      if (!info || info.unit !== KGM2) continue;
      var qty = Number(row[6]);
      if (!isFinite(qty) || qty <= 0) continue;
      var rawH = row[7];
      var setMul = isBlank(rawH) ? 1 : Number(rawH);
      if (!isFinite(setMul) || setMul <= 0) continue;
      var qtyEff = qty * setMul;
      var dVal = Number(row[3]);
      if (!isFinite(dVal) || dVal <= 0) continue;
      var eRaw = row[4];
      var eStr = String(eRaw == null ? "" : eRaw).trim();
      var eVal = eStr === "" ? NaN : Number(eRaw);
      var key = mat.toLowerCase();
      var list = byMat[key] || (byMat[key] = []);
      if (eStr !== "" && isFinite(eVal) && eVal > 0) {
        list.push({ kind: "rect", l: dVal, w: eVal, qty: qtyEff, mat: mat, row: 5 + idx });
      } else if (eStr === "") {
        list.push({ kind: "area", area: dVal, qty: qtyEff, mat: mat, row: 5 + idx });
      }
    }
    return byMat;
  }

  function computePackMap(cutsByMat, master, nestOpts) {
    var map = {};
    var seen = {};
    var nOpts = normalizeNestOpts(nestOpts);
    Object.keys(master || {}).forEach(function (k) {
      var info = master[k];
      if (!info || info.unit !== KGM2) return;
      var trimmed = String(k).trim();
      var key = trimmed.toLowerCase();
      if (!key || seen[key]) return;
      seen[key] = true;
      var sl = Number(info.sl), sw = Number(info.sw), areaWt = Number(info.area);
      var cuts = (cutsByMat && cutsByMat[key]) ? cutsByMat[key] : [];
      if (isFinite(sl) && sl > 0 && isFinite(sw) && sw > 0 && isFinite(areaWt) && areaWt > 0 && cuts.length) {
        var res = packMaterialSheets(cuts, sl, sw, {
          nest2D: nOpts.nest2D,
          areaWastePct: nOpts.areaWastePct,
          kerfMm: nOpts.kerfMm,
          areaWt: areaWt
        });
        res.mat = trimmed;
        map[key] = res;
      }
    });
    return map;
  }

  function extractKgm2CutsFromTableBody(bodyVals, startRow1, master) {
    var byMat = {};
    if (!Array.isArray(bodyVals)) return byMat;
    for (var idx = 0; idx < bodyVals.length; idx++) {
      var row = bodyVals[idx];
      if (!row) continue;
      var rawMat = row[2];
      if (isBlank(rawMat)) continue;
      var mat = String(rawMat).trim();
      var info = master[rawMat] || master[mat];
      if (!info || info.unit !== KGM2) continue;
      var qty = Number(row[6]);
      if (!isFinite(qty) || qty <= 0) continue;
      var rawH = row[7];
      var setMul = isBlank(rawH) ? 1 : Number(rawH);
      if (!isFinite(setMul) || setMul <= 0) continue;
      var qtyEff = qty * setMul;
      var dVal = Number(row[3]);
      if (!isFinite(dVal) || dVal <= 0) continue;
      var eRaw = row[4];
      var eStr = String(eRaw == null ? "" : eRaw).trim();
      var eVal = eStr === "" ? NaN : Number(eRaw);
      var key = mat.toLowerCase();
      var list = byMat[key] || (byMat[key] = []);
      if (eStr !== "" && isFinite(eVal) && eVal > 0) {
        list.push({ kind: "rect", l: dVal, w: eVal, qty: qtyEff, mat: mat, row: startRow1 + idx });
      } else if (eStr === "") {
        list.push({ kind: "area", area: dVal, qty: qtyEff, mat: mat, row: startRow1 + idx });
      }
    }
    return byMat;
  }

  function buildSheetSpecs(master, packMap) {
    var seen = {}, rows = [];
    var hasPack = packMap && typeof packMap === "object";
    Object.keys(master || {}).forEach(function (k) {
      var info = master[k];
      if (!info || info.unit !== KGM2) return;
      var trimmed = String(k).trim();
      var key = trimmed.toLowerCase();
      if (!key || seen[key]) return;
      seen[key] = true;
      var sl = Number(info.sl), sw = Number(info.sw), area = Number(info.area);
      if (isFinite(sl) && sl > 0 && isFinite(sw) && sw > 0 && isFinite(area) && area > 0) {
        var pack = hasPack ? (packMap[key] || packMap[trimmed] || null) : null;
        rows.push([
          trimmed,
          sl + " x " + sw,
          area * sl * sw / 1e6,
          pack ? pack.sheets : 0,
          pack ? (Math.round(pack.initNetWt * 1e6) / 1e6) : 0
        ]);
      }
    });
    return rows;
  }

  function livePlQtyFormula(bomName, plName, specEnd) {
    var b = bomName, p = plName;
    var sEnd = Math.max(54, Number(specEnd) || 54);
    var mat = p + "[[#This Row],[Materials]]";
    var mRow = p + "[[#This Row],[Mat Row]]";
    var wtUnit = "INDEX(WtUnit," + mRow + ")";
    var shtWt = "(INDEX(AreaWt," + mRow + ")*INDEX(SheetL," + mRow + ")*INDEX(SheetW," + mRow + ")/10^6)";
    var areaExtra = "SUMIFS(" + b + "[Total Weight (kg)]," + b + "[Materials]," + mat + "," + b + '[Width],"")*N($AE$4)';
    var rawShtCalc = "ROUNDUP(ROUND((" + p + "[[#This Row],[Consumable Wt. kg]]+" + areaExtra + ")/" + shtWt + ",6),0)";
    var shtMin = "IFERROR(N(INDEX($AK$5:$AK$" + sEnd + ",MATCH(" + mat + ",$AH$5:$AH$" + sEnd + ",0))),0)";
    var shtInit = "IFERROR(N(INDEX($AL$5:$AL$" + sEnd + ",MATCH(" + mat + ",$AH$5:$AH$" + sEnd + ",0))),0)";
    var curS = p + "[[#This Row],[Consumable Wt. kg]]";
    var shtQty = 'IFERROR(IF(' + curS + '<=0,0,IF(AND(' + shtMin + '>0,ABS(' + curS + '-' + shtInit + ')<0.01),' + shtMin + ',IF(AND(' + shtMin + '>0,' + curS + '>' + shtInit + '),MAX(' + shtMin + ',' + rawShtCalc + '),' + rawShtCalc + '))),"")';
    return '=IF(' + mRow + '="","",IF(' + wtUnit + '="kg/m",IFERROR(ROUNDUP(ROUND(SUMIF(' + b + '[Materials],' + mat + ',' + b + '[Total Length mm])/' + p + '[[#This Row],[Length (mm)]],6),0),""),IF(' + wtUnit + '="kg/m²",' + shtQty + ',IF(OR(' + wtUnit + '="kg/each",' + wtUnit + '="kg/set"),IFERROR(ROUNDUP(ROUND(SUMPRODUCT((' + b + '[Materials]=' + mat + ')*' + b + '[Qty]*(' + b + '[Set]+(' + b + '[Set]=""))),6),0),""),""))))';
  }

  /* ---------- formulas of the growing purchase list (Excel 365 dynamic SORT/UNIQUE/FILTER in hidden AB5) ---------- */
  function plFormulas(r, tot, specEnd) {
    var rng = function (c) { return "$" + c + "$5:$" + c + "$" + tot; };
    var C = rng("C"), E = rng("E"), G = rng("G"), H = rng("H"), I = rng("I"), J = rng("J"), L = rng("L");
    var k = "(ROW()-4)", n = "$AE$2";
    var bar = "SUMIF(" + C + ",P" + r + "," + L + ")>0";
    var hasSpecs = typeof specEnd === "number" && specEnd >= 5;
    var SHM = "$AH$5:$AH$" + specEnd;
    var SHQ = "$AI$5:$AI$" + specEnd;
    var SHW = "$AJ$5:$AJ$" + specEnd;
    var SHK = "$AK$5:$AK$" + specEnd;
    var SHN = "$AL$5:$AL$" + specEnd;
    var sht = hasSpecs ? ("COUNTIF(" + SHM + ",P" + r + ")>0") : "";
    var shtSize = hasSpecs ? ("INDEX(" + SHQ + ",MATCH(P" + r + "," + SHM + ",0))") : '""';
    var shtWt = hasSpecs ? ("INDEX(" + SHW + ",MATCH(P" + r + "," + SHM + ",0))") : "0";
    var shtMin = hasSpecs ? ("IFERROR(N(INDEX(" + SHK + ",MATCH(P" + r + "," + SHM + ",0))),0)") : "0";
    var shtInit = hasSpecs ? ("IFERROR(N(INDEX(" + SHN + ",MATCH(P" + r + "," + SHM + ",0))),0)") : "0";
    var areaExtra = 'SUMIFS(' + J + ',' + C + ',P' + r + ',' + E + ',"")*N($AE$4)';
    var rawShtCalc = 'ROUNDUP(ROUND((S' + r + '+' + areaExtra + ')/' + shtWt + ',6),0)';
    var shtQty = 'IFERROR(IF(S' + r + '<=0,0,IF(AND(' + shtMin + '>0,ABS(S' + r + '-' + shtInit + ')<0.01),' + shtMin + ',IF(AND(' + shtMin + '>0,S' + r + '>' + shtInit + '),MAX(' + shtMin + ',' + rawShtCalc + '),' + rawShtCalc + '))),"")';
    var gt = k + "=" + n + "+1", rq = k + "=" + n + "+3", item = k + "<=" + n, after = k + ">" + n;
    var sumAbove = function (c) { return r > 5 ? "SUM(" + c + "$5:" + c + (r - 1) + ")" : '""'; };
    var cntAbove = function (c) {
      return r > 5 ? 'IF(COUNT(' + c + '$5:' + c + (r - 1) + ')=0,"",SUM(' + c + '$5:' + c + (r - 1) + '))' : '""';
    };
    // Reads directly from hidden Excel 365 dynamic array spill range $AB$5# (sorted A-Z, works for ANY custom/unlisted material)
    var matLookup = 'INDEX($AB$5#,' + k + ')';
    // Qty formula handles numeric Set, blank Set (defaults to 1 via SUMIFS), and ignores text safely
    var pieceQty = 'SUMPRODUCT(--(' + C + '=P' + r + '),' + G + ',' + H + ')+SUMIFS(' + G + ',' + C + ',P' + r + ',' + H + ',"")';
    var barQty = 'ROUNDUP(ROUND(SUMIF(' + C + ',P' + r + ',' + L + ')/Q' + r + ',6),0)';

    var f = {};
    f.O = '=IF(' + item + ',' + k + ',"")';
    f.P = '=IF(' + item + ',' + matLookup + ',' +
          'IF(' + gt + ',"Grand Total Weight in KG :",IF(' + rq + ',"Requested by:","")))';
    f.Q = hasSpecs
      ? '=IF(' + rq + ',"Procurement",IF(' + after + ',"",IF(' + bar + ',$AE$1,IF(' + sht + ',' + shtSize + ',""))))'
      : '=IF(' + rq + ',"Procurement",IF(' + after + ',"",IF(' + bar + ',$AE$1,"")))';
    f.R = hasSpecs
      ? '=IF(' + after + ',"",IF(' + bar + ',' + barQty + ',IF(' + sht + ',' + shtQty + ',' + pieceQty + ')))'
      : '=IF(' + after + ',"",IF(' + bar + ',' + barQty + ',' + pieceQty + '))';
    f.S = '=IF(' + gt + ',' + sumAbove("S") + ',IF(' + after + ',"",SUMIF(' + C + ',P' + r + ',' + J + ')))';
    f.T = '=IF(' + rq + ',"Store Section:",IF(' + after + ',"",IF(' + bar + ',INDEX(' + I + ',MATCH(P' + r + ',' + C + ',0)),"")))';
    f.U = hasSpecs
      ? '=IF(' + gt + ',' + sumAbove("U") + ',IF(' + after + ',"",IF(' + bar + ',Q' + r + '/1000*R' + r + '*T' + r + ',IF(' + sht + ',IFERROR(R' + r + '*' + shtWt + ',S' + r + '),S' + r + '))))'
      : '=IF(' + gt + ',' + sumAbove("U") + ',IF(' + after + ',"",IF(' + bar + ',Q' + r + '/1000*R' + r + '*T' + r + ',S' + r + ')))';
    f.W = '=IF(' + gt + ',' + cntAbove("W") + ',IF(' + rq + ',"Production",""))';
    f.Z = '=IF(' + gt + ',' + cntAbove("Z") + ',IF(' + rq + ',"Engineering",IF(' + after + ',"",' +
          'IF(Y' + r + '="","",W' + r + '*Y' + r + '))))';
    return f;
  }

  /* ---------- small Office.js helpers ---------- */
  function setBorders(range, on, outlineOnly) {
    var edges = outlineOnly
      ? ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight"]
      : ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideVertical", "InsideHorizontal"];
    for (var i = 0; i < edges.length; i++) {
      var b = range.format.borders.getItem(edges[i]);
      b.style = on ? "Continuous" : "None";
      if (on) b.weight = "Thin";
    }
  }

  /* Sets borders on a single row (outline + inside vertical) in 5 calls instead of 4 * ncols */
  function setSingleRowBorders(range) {
    var edges = ["EdgeTop", "EdgeBottom", "EdgeLeft", "EdgeRight", "InsideVertical"];
    for (var i = 0; i < edges.length; i++) {
      var b = range.format.borders.getItem(edges[i]);
      b.style = "Continuous";
      b.weight = "Thin";
    }
  }

  function parseMasterFromRanges(hdrValues, bodyValues) {
    var headers = hdrValues[0].map(function (s) { return String(s).trim(); });
    var col = function (prefix) {
      var i = headers.findIndex(function (h) { return h.indexOf(prefix) === 0; });
      if (i < 0) throw new Error('Master table has no column starting with "' + prefix + '".');
      return i;
    };
    var cM = col("Material"), cLin = col("Linear Weight"), cAr = col("Area Weight"), cPc = col("Piece Weight");
    var cU = col("Primary Unit"), cSL = col("Sheet Length"), cSW = col("Sheet Width");
    var m = {};
    for (var i = 0; i < bodyValues.length; i++) {
      var row = bodyValues[i];
      var name = row[cM];
      if (isBlank(name)) continue;
      var sName = String(name);
      var key = sName.trim();
      var info = { order: i, unit: row[cU], lin: row[cLin], area: row[cAr], piece: row[cPc], sl: row[cSL], sw: row[cSW] };
      m[sName] = info;
      if (key !== sName) m[key] = info;
    }
    return m;
  }

  /* ---------- Master table ---------- */
  async function readMaster(context, wb) {
    var ws = wb.worksheets.getItemOrNullObject(MASTER);
    await context.sync();
    if (ws.isNullObject) throw new Error('Sheet "' + MASTER + '" not found - is this the original, unconverted BOM workbook?');
    var t = ws.tables.getItemOrNullObject("tblMat");
    await context.sync();
    if (t.isNullObject) throw new Error('Table "tblMat" not found on the Master sheet.');
    var hdr = t.getHeaderRowRange().load("values");
    var body = t.getDataBodyRange().load("values");
    await context.sync();
    return parseMasterFromRanges(hdr.values, body.values);
  }

  /* Find active BOM sheets (skipping the hidden "BOM Blank" template sheet when real take-off sheets exist). */
  function filterBomSheets(sheets) {
    var allBom = sheets.filter(function (ws) {
      return ws.tables.items.some(function (t) { return t.name.indexOf("bom_") === 0; });
    });
    var realBom = allBom.filter(function (ws) {
      return !(ws.name === BLANK && ws.visibility !== "Visible");
    });
    return realBom.length ? realBom : allBom;
  }

  /* Parse a pre-loaded A1:AK<BOTTOM> range into sheet snapshot S */
  function parseSheetRange(vals, frms) {
    var val = function (r, c) { return vals[r - 1][c - 1]; };
    var frm = function (r, c) { return frms[r - 1][c - 1]; };
    var ae1 = val(1, 31);
    var stdLen = (typeof ae1 === "number") ? ae1 : 6000;
    var lastOld = 5;
    for (var r = 6; r <= 305; r++) {
      if (!isBlank(val(r, 2)) || !isBlank(val(r, 3)) || !isBlank(val(r, 4)) || !isBlank(val(r, 7))) lastOld = r;
    }
    return { val: val, frm: frm, stdLen: stdLen, lastOld: lastOld, title: val(2, 15) };
  }

  function readPo(S, master) {   // typed stock / PO values per material (growing + fixed both put them back)
    var po = {};
    for (var r = 6; r <= 60; r++) {
      var mat = String(S.val(r, 16)).trim();
      if (!mat || mat.indexOf("Grand Total") === 0 || mat === "Requested by:") continue;
      if (master[mat] || !isFormula(S.frm(r, 16)) || S.val(r, 15) !== "") {
        var entry = COLS_PO.map(function (c) {
          return (isFormula(S.frm(r, c)) || S.val(r, c) === "") ? undefined : S.val(r, c);
        });
        if (entry.some(function (x) { return x !== undefined; })) {
          po[mat] = entry;
        }
      }
    }
    return po;
  }

  /* Queue table stripping & row-5 removal for a sheet (tables already loaded on ws) */
  function queueStripTables(ws, title) {
    ws.getRange("O2").values = [[title]];               // title formula -> text
    ws.tables.items.forEach(function (t) { t.convertToRange(); });
    ws.getRange().conditionalFormats.clearAll();
    ws.getRange().dataValidation.clear();
    ws.getRange("AD2:AK2").unmerge();
    ws.getRange("5:5").delete("Up");                    // hidden header row
  }

  /* Batch-write BOM block in 4–5 range writes instead of ~600 per-cell writes */
  function writeBomBlockBatched(ws, S, master, o) {
    var first = o.first, last = o.last, tot = o.tot, missing = [];
    if (last < first) return missing;

    var count = last - first + 1;
    var colA = new Array(count);
    var colH = new Array(count);
    var colIJ = new Array(count);
    var colL = new Array(count);
    var colM = o.helperM ? new Array(count) : null;
    var hChanged = false;
    var boldRows = [];
    var mergeAreaRows = [];

    for (var idx = 0; idx < count; idx++) {
      var r = first + idx;
      var oldRow = r + 1;   // row index in OLD layout (before row 5 was deleted)
      var rawMat = S.val(oldRow, 3);
      var rawDesc = S.val(oldRow, 2);
      var mat = isBlank(rawMat) ? "" : String(rawMat);
      var desc = isBlank(rawDesc) ? "" : String(rawDesc);

      var origHF = S.frm(oldRow, 8);
      var origHV = S.val(oldRow, 8);
      colH[idx] = [isFormula(origHF) ? origHF : (isBlank(origHV) ? "" : origHV)];
      colA[idx] = [""];
      colIJ[idx] = ["", ""];
      colL[idx] = [""];
      if (colM) {
        colM[idx] = ['=IF(C' + r + '="","",COUNTIF($C$' + first + ':$C$' + tot + ',"<"&C' + r + '))'];
      }

      if (mat === "") {
        if (desc !== "") boldRows.push(r);
        continue;
      }

      colA[idx] = ['=IF(C' + r + '="","",COUNTA($C$' + first + ':C' + r + '))'];
      var info = master[mat] || master[mat.trim()];
      if (!info) {
        missing.push("row " + r + ": '" + mat + "' is not in the Master - weight left blank");
        continue;
      }
      if (isBlank(origHV) && !isBlank(S.val(oldRow, 7))) {
        colH[idx] = [1];
        hChanged = true;
      }
      if (info.unit === "kg/m") {
        colIJ[idx] = [info.lin, "=I" + r + "*G" + r + "*H" + r + "*D" + r + "/1000"];
        colL[idx] = ['=IF(ISNUMBER(D' + r + '),D' + r + '*G' + r + '*H' + r + ',"")'];
      } else if (info.unit === KGM2) {
        colIJ[idx] = [info.area, areaWeightFormula(r)];
        var dStr = String(S.val(oldRow, 4) == null ? "" : S.val(oldRow, 4)).trim();
        var eStr = String(S.val(oldRow, 5) == null ? "" : S.val(oldRow, 5)).trim();
        if (dStr !== "" && eStr === "") {
          mergeAreaRows.push(r);
        }
      } else {
        colIJ[idx] = [info.piece, "=I" + r + "*G" + r + "*H" + r];
      }
    }

    ws.getRange("A" + first + ":A" + last).formulas = colA;
    if (hChanged) ws.getRange("H" + first + ":H" + last).formulas = colH;
    ws.getRange("I" + first + ":J" + last).formulas = colIJ;
    ws.getRange("L" + first + ":L" + last).formulas = colL;
    if (colM) ws.getRange("M" + first + ":M" + last).formulas = colM;

    for (var mi = 0; mi < mergeAreaRows.length; mi++) {
      var mr = mergeAreaRows[mi];
      ws.getRange("D" + mr + ":E" + mr).merge();
    }

    // Group contiguous section-header rows so bold styling uses minimal API calls
    var bi = 0;
    while (bi < boldRows.length) {
      var startR = boldRows[bi], endR = startR;
      while (bi + 1 < boldRows.length && boldRows[bi + 1] === endR + 1) { bi++; endR = boldRows[bi]; }
      ws.getRange("A" + startR + ":L" + endR).format.font.bold = true;
      bi++;
    }

    return missing;
  }

  /* Consolidated grow-with-list conditional formatting (10 rules instead of 14 — identical visual output) */
  function addGrowCf(ws, c0, r1, r2, nAddr, rowOffset) {
    var off = rowOffset;
    var L = function (c) { return colLetter(c0 + c); };
    var gtF = "=ROW()-" + off + "=" + nAddr + "+1";
    var setCfEdges = function (cfObj, edges) {
      edges.forEach(function (e) {
        var b = cfObj.custom.format.borders.getItem(e);
        b.color = "#000000";
        b.style = "Continuous";
      });
    };

    // 1. Data rows: full grid borders on all 13 columns
    var cf = ws.getRange(L(0) + r1 + ":" + L(BLOCK - 1) + r2).conditionalFormats.add("Custom");
    cf.custom.rule.formula = "=ROW()-" + off + "<=" + nAddr;
    setCfEdges(cf, ["EdgeLeft", "EdgeRight", "EdgeTop", "EdgeBottom"]);
    cf.stopIfTrue = false;

    // 2. Grand Total row: Top & Bottom across all 13 columns
    var cfTB = ws.getRange(L(0) + r1 + ":" + L(BLOCK - 1) + r2).conditionalFormats.add("Custom");
    cfTB.custom.rule.formula = gtF;
    setCfEdges(cfTB, ["EdgeTop", "EdgeBottom"]);
    cfTB.stopIfTrue = false;

    // 3. Grand Total row: Left on col 0 (O), Right on col 3 (R), Left+Right on cols 4..12 (S..AA)
    var cfL = ws.getRange(L(0) + r1 + ":" + L(0) + r2).conditionalFormats.add("Custom");
    cfL.custom.rule.formula = gtF;
    setCfEdges(cfL, ["EdgeLeft"]);
    cfL.stopIfTrue = false;

    var cfR = ws.getRange(L(3) + r1 + ":" + L(3) + r2).conditionalFormats.add("Custom");
    cfR.custom.rule.formula = gtF;
    setCfEdges(cfR, ["EdgeRight"]);
    cfR.stopIfTrue = false;

    var cfLR = ws.getRange(L(4) + r1 + ":" + L(BLOCK - 1) + r2).conditionalFormats.add("Custom");
    cfLR.custom.rule.formula = gtF;
    setCfEdges(cfLR, ["EdgeLeft", "EdgeRight"]);
    cfLR.stopIfTrue = false;

    // 4. Grand Total row: Bold on cols 1 (P), 4 (S), 6 (U), 8 (W), 11 (Z)
    var boldCols = [1, 4, 6, 8, 11];
    for (var b = 0; b < boldCols.length; b++) {
      var bc = boldCols[b];
      var cfB = ws.getRange(L(bc) + r1 + ":" + L(bc) + r2).conditionalFormats.add("Custom");
      cfB.custom.rule.formula = gtF;
      cfB.custom.format.font.bold = true;
      cfB.stopIfTrue = false;
    }
  }

  /* ---------- MODE 1: queue growing purchase list writes for one sheet (no sync inside) ---------- */
  function queueConvertSheetGrowing(ws, S, master, nestOpts, packReport) {
    var first = 5, last = S.lastOld - 1, tot = Math.max(first, last + 1);
    var nOpts = normalizeNestOpts(nestOpts);

    ws.getRange("M:M").clear();
    ws.getRange("AB:AC").clear();
    ws.getRange("AF:AL").clear();
    ws.getRange("AD2:AE" + BOTTOM).clear();
    ws.getRange("M:M").columnHidden = true;
    ws.getRange("AB:AB").columnHidden = true;
    ws.getRange("AC:AC").format.columnWidth = 14;
    if (tot + 1 <= BOTTOM) ws.getRange("A" + (tot + 1) + ":L" + BOTTOM).clear();
    ws.getRange("A" + tot + ":L" + tot).clear("Contents");
    ws.getRange("O" + (PL_LAST + 1) + ":AA" + BOTTOM).clear();
    ws.getRange("O5:AA" + PL_LAST).clear("Contents");
    setBorders(ws.getRange("O5:AA" + PL_LAST), false);

    if (last >= first) setBorders(ws.getRange("A" + first + ":L" + last), true);
    var missing = writeBomBlockBatched(ws, S, master, { first: first, last: last, tot: tot, helperM: false });

    setBorders(ws.getRange("A" + tot + ":L" + tot), true, true);
    ws.getRange("I" + tot + ":J" + tot).formulas = [[
      "Total:",
      tot > first ? "=SUM(J$" + first + ":INDEX(J:J,ROW()-1))" : 0
    ]];
    ws.getRange("I" + tot + ":J" + tot).format.font.bold = true;

    var cutsByMat = extractKgm2CutsFromSnapshot(S, master);
    var packMap = computePackMap(cutsByMat, master, nOpts);
    if (packReport) {
      Object.keys(packMap).forEach(function (k) {
        var pk = packMap[k];
        if (pk.oversizedWarnings && pk.oversizedWarnings.length) {
          pk.oversizedWarnings.forEach(function (w) { missing.push(w); });
        }
        if (pk.sheets > pk.rawWeightSheets) {
          packReport.push({ mat: pk.mat, from: pk.rawWeightSheets, to: pk.sheets });
        }
      });
    }

    // Hidden AH4:AL<specEnd> stores Sheet Size, Sheet Weight (kg), 2D Packed Sheet Count & Initial Net Wt for kg/m² plates
    var sheetSpecs = buildSheetSpecs(master, packMap);
    var specEnd = 0;
    if (sheetSpecs.length) {
      specEnd = Math.max(54, 4 + sheetSpecs.length);
      ws.getRange("AH4:AL4").values = [["Sheet Material", "Sheet Size", "Sheet Weight (kg)", "Packed Min Sheets", "Initial Net Wt (kg)"]];
      ws.getRange("AH5:AL" + (4 + sheetSpecs.length)).values = sheetSpecs;
      ws.getRange("AH:AL").columnHidden = true;
    } else {
      ws.getRange("AH:AL").columnHidden = false;
    }

    // Hidden AB5 holds Excel 365 SORT(UNIQUE(FILTER(...))) dynamic spill array (AB6:AB<BOTTOM> stay clear so it never #SPILL!s)
    setDynamicFormulas(ws.getRange("AB5"), [[ab5Formula(tot)]]);

    // Batch entire purchase list O5:AA<PL_LAST> in 1 write via range.formulas (natively writes Excel 365 dynamic arrays)
    var plRows = [];
    for (var r = 5; r <= PL_LAST; r++) {
      var f = plFormulas(r, tot, specEnd);
      plRows.push([f.O, f.P, f.Q, f.R, f.S, f.T, f.U, "", f.W, "", "", f.Z, ""]);
    }
    setDynamicFormulas(ws.getRange("O5:AA" + PL_LAST), plRows);

    ws.getRange("AD2").copyFrom("AD1", "Formats");
    ws.getRange("AE2").copyFrom("AE1", "Formats");
    ws.getRange("AE2").format.fill.clear();
    ws.getRange("AD4").copyFrom("AD1", "Formats");
    ws.getRange("AE4").copyFrom("AE1", "Formats");
    ws.getRange("AE4").format.fill.clear();
    ws.getRange("AE1").values = [[S.stdLen]];
    setDynamicFormulas(ws.getRange("AD2:AE4"), [
      [
        "Materials in purchase list:",
        ae2Formula()
      ],
      [
        '=IF(AE2>' + CAP + ',"More than ' + CAP + ' materials - copy the last purchase-list row down","")',
        ""
      ],
      [
        "Area/Ring Extra Allowance:",
        nOpts.areaWastePct / 100
      ]
    ]);
    ws.getRange("AE4").numberFormat = [["0%"]];
    ws.getRange("AD3").format.font.bold = true;
    ws.getRange("AD3").format.font.color = "#C00000";

    addGrowCf(ws, 15, 5, PL_LAST, "$AE$2", 4);

    ws.pageLayout.setPrintArea("A1:AA" + Math.max(tot, PL_LAST));
    try {
      ws.pageLayout.orientation = Excel.PageOrientation.landscape;
      ws.pageLayout.zoom = { horizontalFitToPages: 1, verticalFitToPages: 0 };
      ws.pageLayout.setPrintTitleRows("3:4");
    } catch (ePl) { /* ignore on older hosts */ }
    ws.freezePanes.unfreeze();
    ws.freezePanes.freezeRows(4);
    return missing;
  }

  /* ---------- MODE 2: queue fixed purchase list writes for one sheet (no sync inside) ---------- */
  function queueConvertSheetFixed(ws, S, po, master, nestOpts, packReport) {
    var nOpts = normalizeNestOpts(nestOpts);
    // materials used in the BOM, in Master order (plus any unlisted custom materials at the end)
    var used = {};
    for (var r0 = 6; r0 <= S.lastOld; r0++) {
      var m0 = S.val(r0, 3);
      var mKey = isBlank(m0) ? "" : String(m0).trim();
      if (!mKey || used[mKey] !== undefined) continue;
      used[mKey] = master[mKey] ? master[mKey].order : (1000000 + r0);
    }
    var names = Object.keys(used).sort(function (a, b) { return used[a] - used[b]; });
    var n = names.length;

    var first = 5, last = S.lastOld - 1, tot = Math.max(first, last + 1), gt = 5 + n, rq = 7 + n;
    ws.getRange("M:M").clear();
    ws.getRange("AB:AL").clear();
    ws.getRange("M:M").format.columnWidth = 14; ws.getRange("M:M").columnHidden = false;
    ws.getRange("AB:AB").format.columnWidth = 14; ws.getRange("AB:AB").columnHidden = false;
    if (tot + 1 <= BOTTOM) ws.getRange("A" + (tot + 1) + ":L" + BOTTOM).clear();
    ws.getRange("A" + tot + ":L" + tot).clear("Contents");
    if (rq + 1 <= BOTTOM) ws.getRange("O" + (rq + 1) + ":AA" + BOTTOM).clear();
    ws.getRange("O5:AA" + rq).clear("Contents");

    if (last >= first) setBorders(ws.getRange("A" + first + ":L" + last), true);
    var missing = writeBomBlockBatched(ws, S, master, { first: first, last: last, tot: tot, helperM: false });
    setBorders(ws.getRange("A" + tot + ":L" + tot), true, true);
    ws.getRange("I" + tot + ":J" + tot).formulas = [[
      "Total:",
      last >= first ? "=SUM(J" + first + ":J" + last + ")" : 0
    ]];
    ws.getRange("I" + tot + ":J" + tot).format.font.bold = true;

    var cutsByMat = extractKgm2CutsFromSnapshot(S, master);
    var packMap = computePackMap(cutsByMat, master, nOpts);
    if (packReport) {
      Object.keys(packMap).forEach(function (k) {
        var pk = packMap[k];
        if (pk.oversizedWarnings && pk.oversizedWarnings.length) {
          pk.oversizedWarnings.forEach(function (w) { missing.push(w); });
        }
        if (pk.sheets > pk.rawWeightSheets) {
          packReport.push({ mat: pk.mat, from: pk.rawWeightSheets, to: pk.sheets });
        }
      });
    }

    // Build entire purchase list O5:AA<rq> in ONE 2D array write
    var Cr = "$C$" + first + ":$C$" + Math.max(first, last);
    var Er = "$E$" + first + ":$E$" + Math.max(first, last);
    var Jr = "$J$" + first + ":$J$" + Math.max(first, last);
    var Lr = "$L$" + first + ":$L$" + Math.max(first, last);
    var Ir = "$I$" + first + ":$I$" + Math.max(first, last);
    var Gr = "$G$" + first + ":$G$" + Math.max(first, last);
    var Hr = "$H$" + first + ":$H$" + Math.max(first, last);
    var wasteFrac = Math.round(nOpts.areaWastePct * 1e4) / 1e6;

    var plGrid = [];
    for (var i = 1; i <= n; i++) {
      var r = 4 + i, mat = names[i - 1], info = master[mat];
      var row = new Array(BLOCK).fill("");
      row[0] = '=IF(P' + r + '="","",COUNTA(P$' + first + ':P' + r + '))';
      row[1] = mat;
      row[4] = "=SUMIF(" + Cr + ",P" + r + "," + Jr + ")";
      if (info && info.unit === "kg/m") {
        row[2] = S.stdLen;
        row[3] = "=ROUNDUP(ROUND(SUMIF(" + Cr + ",P" + r + "," + Lr + ")/Q" + r + ",6),0)";
        row[5] = "=INDEX(" + Ir + ",MATCH(P" + r + "," + Cr + ",0))";
        row[6] = "=Q" + r + "/1000*R" + r + "*T" + r;
      } else if (info && info.unit === KGM2 && Number(info.area) > 0 && Number(info.sl) > 0 && Number(info.sw) > 0) {
        row[2] = info.sl + " x " + info.sw;
        var areaExtraExpr = wasteFrac > 0 ? ('SUMIFS(' + Jr + ',' + Cr + ',P' + r + ',' + Er + ',"")*' + wasteFrac) : '0';
        var rawCalc = 'ROUNDUP(ROUND((S' + r + '+' + areaExtraExpr + ')/(' + info.area + '*' + info.sl + '*' + info.sw + '/10^6),6),0)';
        var packed = packMap[mat.toLowerCase()];
        if (packed && packed.sheets > 0) {
          var initWt = Math.round(packed.initNetWt * 1e6) / 1e6;
          row[3] = '=IF(S' + r + '<=0,0,IF(ABS(S' + r + '-' + initWt + ')<0.01,' + packed.sheets + ',IF(S' + r + '>' + initWt + ',MAX(' + packed.sheets + ',' + rawCalc + '),' + rawCalc + ')))';
        } else {
          row[3] = "=" + rawCalc;
        }
        row[6] = "=R" + r + "*" + info.area + "*" + info.sl + "*" + info.sw + "/10^6";
      } else if (info) {
        row[3] = "=SUMPRODUCT(--(" + Cr + "=P" + r + ")," + Gr + "," + Hr + ")+SUMIFS(" + Gr + "," + Cr + ",P" + r + "," + Hr + ',"")';
        row[6] = "=R" + r + "*" + info.piece;
      } else {
        // Custom / unlisted material not in Master
        row[3] = "=SUMPRODUCT(--(" + Cr + "=P" + r + ")," + Gr + "," + Hr + ")+SUMIFS(" + Gr + "," + Cr + ",P" + r + "," + Hr + ',"")';
        row[6] = "=S" + r;
      }
      var pv = po[mat];
      if (pv) {
        for (var j = 0; j < pv.length; j++) {
          if (pv[j] !== undefined) row[PO_OFFSETS[j]] = pv[j];
        }
      }
      row[11] = '=IF(Y' + r + '="","",W' + r + '*Y' + r + ')';
      plGrid.push(row);
    }

    // Grand Total row (gt), blank spacer row, Requested by row (rq)
    var gtRow = new Array(BLOCK).fill("");
    gtRow[1] = "Grand Total Weight in KG :";
    gtRow[4] = n > 0 ? "=SUM(S5:S" + (gt - 1) + ")" : 0;
    gtRow[6] = n > 0 ? "=SUM(U5:U" + (gt - 1) + ")" : 0;
    gtRow[8] = n > 0 ? '=IF(COUNT(W5:W' + (gt - 1) + ')=0,"",SUM(W5:W' + (gt - 1) + '))' : "";
    gtRow[11] = n > 0 ? '=IF(COUNT(Z5:Z' + (gt - 1) + ')=0,"",SUM(Z5:Z' + (gt - 1) + '))' : "";
    plGrid.push(gtRow);
    plGrid.push(new Array(BLOCK).fill(""));

    var rqRow = new Array(BLOCK).fill("");
    rqRow[1] = "Requested by:"; rqRow[2] = "Procurement";
    rqRow[5] = "Store Section:"; rqRow[8] = "Production";
    rqRow[11] = "Engineering";
    plGrid.push(rqRow);

    ws.getRange("O5:AA" + rq).formulas = plGrid;

    if (n > 0) setBorders(ws.getRange("O5:AA" + (4 + n)), true);
    setBorders(ws.getRange("O" + gt + ":R" + gt), true, true);
    setSingleRowBorders(ws.getRange("S" + gt + ":AA" + gt));
    ["P", "S", "U", "W", "Z"].forEach(function (L) { ws.getRange(L + gt).format.font.bold = true; });

    ws.pageLayout.setPrintArea("A1:AA" + Math.max(tot, rq));
    try {
      ws.pageLayout.orientation = Excel.PageOrientation.landscape;
      ws.pageLayout.zoom = { horizontalFitToPages: 1, verticalFitToPages: 0 };
      ws.pageLayout.setPrintTitleRows("3:4");
    } catch (ePl) { /* ignore on older hosts */ }
    ws.freezePanes.unfreeze();
    ws.freezePanes.freezeRows(4);
    return missing;
  }

  /* ---------- EXTRA: compiled purchase list sheet ---------- */
  var num = function (x) { return typeof x === "number" ? x : 0; };

  /* Batch-read purchase list & BOM length + plate cut data across ALL sheets in ONE sync */
  async function readAllPurchaseData(context, sheets, master) {
    var loads = sheets.map(function (ws) {
      return {
        ws: ws,
        pl: ws.getRange("O1:AA80").load("values"),
        bom: ws.getRange("A5:L" + BOTTOM).load("values")
      };
    });
    await context.sync();

    return loads.map(function (entry) {
      var ws = entry.ws;
      var v = entry.pl.values, items = [], gt = 0, rq = 0, i;
      for (i = 4; i < v.length; i++) {
        var nm = String(v[i][1]);
        if (nm.indexOf("Grand Total") === 0) { gt = i + 1; break; }
        if (nm !== "") items.push({ mat: nm, Q: v[i][2], R: v[i][3], S: v[i][4], T: v[i][5], U: v[i][6] });
      }
      if (!gt) throw new Error(ws.name + ": purchase list has no Grand Total row.");
      for (i = gt; i < Math.min(v.length, gt + 6); i++) {
        if (String(v[i][1]) === "Requested by:") { rq = i + 1; break; }
      }
      if (!rq) rq = gt + 2;
      var L = {}, tot = 0;
      var bomVals = entry.bom.values;
      for (var idx = 0; idx < bomVals.length; idx++) {
        var row = bomVals[idx];
        var mat = String(row[2]);
        if (String(row[8]) === "Total:") tot = 5 + idx;
        if (mat !== "" && typeof row[11] === "number") L[mat] = (L[mat] || 0) + row[11];
      }
      if (!tot) tot = 5 + bomVals.length;
      var cutsByMat = master ? extractKgm2CutsFromBomValues(bomVals, tot, master) : {};
      return { name: ws.name, vals: v, items: items, gt: gt, rq: rq, L: L, tot: tot, cutsByMat: cutsByMat, ws: ws };
    });
  }

  function mergeCutsByMat(datas) {
    var combined = {};
    datas.forEach(function (d) {
      if (!d || !d.cutsByMat) return;
      Object.keys(d.cutsByMat).forEach(function (k) {
        var arr = d.cutsByMat[k];
        if (!Array.isArray(arr) || !arr.length) return;
        var out = combined[k] || (combined[k] = []);
        for (var i = 0; i < arr.length; i++) out.push(arr[i]);
      });
    });
    return combined;
  }

  function compileMaterials(datas, master, opts) {
    var nOpts = normalizeNestOpts(opts);
    var combinedCuts = mergeCutsByMat(datas);
    var packMap = master ? computePackMap(combinedCuts, master, nOpts) : {};
    var acc = {};
    datas.forEach(function (d) {
      d.items.forEach(function (it) {
        var info = master && (master[it.mat] || master[String(it.mat).trim()]);
        var a = acc[it.mat] || (acc[it.mat] = { mat: it.mat, Q: it.Q, T: it.T, sumS: 0, sumR: 0, sumU: 0, sumL: 0, sw: null });
        a.sumS += num(it.S); a.sumR += num(it.R); a.sumU += num(it.U);
        if (info && info.unit === KGM2 && Number(info.area) > 0 && Number(info.sl) > 0 && Number(info.sw) > 0) {
          if (!a.Q) a.Q = info.sl + " x " + info.sw;
          a.sw = Number(info.area) * Number(info.sl) * Number(info.sw) / 1e6;
        } else if (a.sw === null && num(it.R) > 0) {
          a.sw = num(it.U) / num(it.R);
        }
      });
      Object.keys(d.L).forEach(function (m) { if (acc[m]) acc[m].sumL += d.L[m]; });
    });
    var r3 = function (x) { return Math.round(x * 1000) / 1000; };
    var rows = Object.keys(acc).map(function (k) {
      var a = acc[k], R, U;
      if (typeof a.Q === "number" && a.sumL > 0) {
        R = Math.ceil(a.sumL / a.Q - 1e-9);
        U = a.Q / 1000 * R * num(a.T);
      } else if (typeof a.Q === "string" && a.Q !== "" && a.sw > 0) {
        var pk = packMap[String(a.mat).trim().toLowerCase()];
        if (pk && (pk.sheets > 0 || a.sumS <= 0)) {
          R = pk.sheets;
        } else {
          R = a.sumS > 0 ? Math.ceil(a.sumS / a.sw - 1e-9) : 0;
        }
        U = R * a.sw;
      } else {
        R = a.sumR;
        U = a.sumU;
      }
      return { mat: a.mat, Q: a.Q, R: R, S: r3(a.sumS), T: a.T, U: r3(U) };
    });
    var ord = function (m) { return master && master[m] ? master[m].order : 1e6; };
    rows.sort(function (a, b) { return ord(a.mat) - ord(b.mat); });
    return rows;
  }

  async function step(context, name, fn) {
    try { pauseExcel(context); fn(); await context.sync(); }
    catch (e) {
      var loc = e && e.debugInfo && e.debugInfo.errorLocation ? " [" + e.debugInfo.errorLocation + "]" : "";
      throw new Error(name + ": " + ((e && e.message) || e) + loc);
    }
  }
  async function soft(context, log, name, fn) {
    try { pauseExcel(context); fn(); await context.sync(); }
    catch (e) { log("Note: skipped '" + name + "' (" + ((e && e.message) || e) + ")"); }
  }
  var qs = function (name) { return "'" + String(name).replace(/'/g, "''") + "'"; };

  function blockBorders(cs, c0, n) {
    var L = function (c) { return colLetter(c0 + c); };
    if (n > 0) setBorders(cs.getRange(L(0) + (PAD + 5) + ":" + L(BLOCK - 1) + (PAD + 4 + n)), true);
    var gr = PAD + 5 + n;
    setBorders(cs.getRange(L(0) + gr + ":" + L(3) + gr), true, true);
    setSingleRowBorders(cs.getRange(L(4) + gr + ":" + L(BLOCK - 1) + gr));
  }

  async function growingBody(context, cs, datas, master, ctx, nestOpts) {
    var nL = datas.length, src = datas[0].ws;
    var nOpts = normalizeNestOpts(nestOpts);
    var combinedCuts = mergeCutsByMat(datas);
    var packMap = computePackMap(combinedCuts, master, nOpts);

    var capMain = Math.min(nL * CAP, 150), mainLast = PAD + 4 + capMain + 3;
    var lastListEnd = ctx.lastListEnd;
    var hs = lastListEnd + 3;
    var HN = colLetter(hs), HQ = colLetter(hs + 1), HT = colLetter(hs + 2), HS = colLetter(hs + 3), HR = colLetter(hs + 4),
        HU = colLetter(hs + 5), HL = colLetter(hs + 6), HW = colLetter(hs + 7), HK = colLetter(hs + 8), HA = colLetter(hs + 9),
        OT1 = colLetter(hs + 11), OT2 = colLetter(hs + 12), OT3 = colLetter(hs + 13), OT4 = colLetter(hs + 14), OT5 = colLetter(hs + 15),
        NC = colLetter(hs + 16), AW = colLetter(hs + 17);
    var hEnd = 4 + nL * CAP;
    var rg = function (c) { return "$" + c + "$5:$" + c + "$" + hEnd; };
    var rHN = rg(HN), rHQ = rg(HQ), rHT = rg(HT), rHS = rg(HS), rHR = rg(HR), rHU = rg(HU), rHL = rg(HL), rHW = rg(HW), rHK = rg(HK), rHA = rg(HA);
    var nMain = "$" + NC + "$5";
    var seenOrd = {};
    var ord = [];
    Object.keys(master || {}).forEach(function (k) {
      var trimmed = String(k).trim();
      var low = trimmed.toLowerCase();
      if (!low || seenOrd[low]) return;
      seenOrd[low] = true;
      var info = master[k];
      var isPlate = !!(info && info.unit === KGM2 && Number(info.area) > 0 && Number(info.sl) > 0 && Number(info.sw) > 0);
      var swKg = isPlate ? (Number(info.area) * Number(info.sl) * Number(info.sw) / 1e6) : "";
      var pk = isPlate ? (packMap[low] || null) : null;
      ord.push([
        trimmed,
        info.order,
        swKg,
        pk ? pk.sheets : 0,
        pk ? (Math.round(pk.initNetWt * 1e6) / 1e6) : 0
      ]);
    });
    var otEnd = Math.max(600, 4 + ord.length);

    await step(context, "compiled formulas & side lists", function () {
      // 1. Helper block (including HA = area-only Net Weight where Width column E is blank)
      var rows = [];
      datas.forEach(function (d, s) {
        var q = qs(d.name);
        for (var i = 1; i <= CAP; i++) {
          var hr = 4 + s * CAP + i, sr = 4 + i, nm = HN + hr;
          var key = '=IF(' + nm + '="","",IF(COUNTIF(' + HN + '$5:' + nm + ',' + nm + ')>1,"",IFERROR(VLOOKUP(' + nm + ',$' + OT1 + '$5:$' + OT2 + '$' + otEnd + ',2,0),1000000)+ROW()/100000))';
          rows.push([
            '=IF(ISNUMBER(' + q + '!O' + sr + '),' + q + '!P' + sr + ',"")',
            '=IF(' + nm + '="","",' + q + '!Q' + sr + ')',
            '=IF(' + nm + '="","",' + q + '!T' + sr + ')',
            '=IF(' + nm + '="",0,N(' + q + '!S' + sr + '))',
            '=IF(' + nm + '="",0,N(' + q + '!R' + sr + '))',
            '=IF(' + nm + '="",0,N(' + q + '!U' + sr + '))',
            '=IF(' + nm + '="",0,SUMIF(' + q + '!$C$5:$C$' + d.tot + ',' + nm + ',' + q + '!$L$5:$L$' + d.tot + '))',
            '=IF(' + nm + '="","",IFERROR(' + q + '!U' + sr + '/' + q + '!R' + sr + ',""))',
            key,
            '=IF(' + nm + '="",0,SUMIFS(' + q + '!$J$5:$J$' + d.tot + ',' + q + '!$C$5:$C$' + d.tot + ',' + nm + ',' + q + '!$E$5:$E$' + d.tot + ',""))'
          ]);
        }
      });
      cs.getRange(HN + "5:" + HA + hEnd).formulas = rows;
      if (ord.length) cs.getRange(OT1 + "5:" + OT5 + (4 + ord.length)).values = ord;
      var ncCol = [["=COUNT(" + rHK + ")"]];
      datas.forEach(function (d) { ncCol.push(["=" + qs(d.name) + "!$AE$2"]); });
      cs.getRange(NC + "5:" + NC + (5 + datas.length)).formulas = ncCol;
      cs.getRange(AW + "5").values = [[nOpts.areaWastePct / 100]];

      // 2. Compiled list formulas
      var k = "(ROW()-" + (PAD + 4) + ")", n = nMain, out = [];
      for (var r = PAD + 5; r <= mainLast; r++) {
        var B = "B" + r, C = "C" + r, D = "D" + r, F = "F" + r;
        var bar = 'AND(ISNUMBER(' + C + '),SUMIF(' + rHN + ',' + B + ',' + rHL + ')>0)';
        var sht = 'AND(ISTEXT(' + C + '),' + C + '<>"")';
        var swMaster = 'IFERROR(VLOOKUP(' + B + ',$' + OT1 + '$5:$' + OT5 + '$' + otEnd + ',3,0),"")';
        var sw = 'IF(ISNUMBER(' + swMaster + '),' + swMaster + ',INDEX(' + rHW + ',MATCH(' + B + ',' + rHN + ',0)))';
        var shtMin = 'N(IFERROR(VLOOKUP(' + B + ',$' + OT1 + '$5:$' + OT5 + '$' + otEnd + ',4,0),0))';
        var shtInit = 'N(IFERROR(VLOOKUP(' + B + ',$' + OT1 + '$5:$' + OT5 + '$' + otEnd + ',5,0),0))';
        var netS = 'SUMIF(' + rHN + ',' + B + ',' + rHS + ')';
        var areaEx = 'SUMIF(' + rHN + ',' + B + ',' + rHA + ')*N($' + AW + '$5)';
        var rawCompSht = 'ROUNDUP(ROUND((' + netS + '+' + areaEx + ')/' + sw + ',6),0)';
        var compShtQty = 'IFERROR(IF(' + netS + '<=0,0,IF(AND(' + shtMin + '>0,ABS(' + netS + '-' + shtInit + ')<0.01),' + shtMin + ',IF(AND(' + shtMin + '>0,' + netS + '>' + shtInit + '),MAX(' + shtMin + ',' + rawCompSht + '),' + rawCompSht + '))),"")';
        var above = function (c) { return r > PAD + 5 ? 'SUM(' + c + '$' + (PAD + 5) + ':' + c + (r - 1) + ')' : '""'; };
        var row = new Array(BLOCK).fill("");
        row[0] = '=IF(' + k + '<=' + n + ',' + k + ',"")';
        row[1] = '=IF(' + k + '<=' + n + ',INDEX(' + rHN + ',MATCH(SMALL(' + rHK + ',' + k + '),' + rHK + ',0)),IF(' + k + '=' + n + '+1,"Grand Total Weight in KG :",IF(' + k + '=' + n + '+3,"Requested by:","")))';
        row[2] = '=IF(' + k + '=' + n + '+3,"Procurement",IF(' + k + '>' + n + ',"",IFERROR(INDEX(' + rHQ + ',MATCH(' + B + ',' + rHN + ',0)),"")))';
        row[3] = '=IF(' + k + '>' + n + ',"",IF(' + bar + ',ROUNDUP(ROUND(SUMIF(' + rHN + ',' + B + ',' + rHL + ')/' + C + ',6),0),IF(' + sht + ',' + compShtQty + ',SUMIF(' + rHN + ',' + B + ',' + rHR + '))))';
        row[4] = '=IF(' + k + '=' + n + '+1,' + above("E") + ',IF(' + k + '>' + n + ',"",' + netS + '))';
        row[5] = '=IF(' + k + '=' + n + '+3,"Store Section:",IF(' + k + '>' + n + ',"",IFERROR(INDEX(' + rHT + ',MATCH(' + B + ',' + rHN + ',0)),"")))';
        row[6] = '=IF(' + k + '=' + n + '+1,' + above("G") + ',IF(' + k + '>' + n + ',"",IF(' + bar + ',' + C + '/1000*' + D + '*' + F + ',IF(' + sht + ',IFERROR(' + D + '*' + sw + ',' + netS + '),SUMIF(' + rHN + ',' + B + ',' + rHU + ')))))';
        row[8] = '=IF(' + k + '=' + n + '+3,"Production","")';
        row[11] = '=IF(' + k + '=' + n + '+3,"Engineering","")';
        out.push(row);
      }
      cs.getRange("A" + (PAD + 5) + ":M" + mainLast).formulas = out;

      // 3. Side lists
      datas.forEach(function (d, idx) {
        var c0 = 1 + STRIDE * (idx + 1), q = qs(d.name), sOut = [];
        for (var sr = 5; sr <= PL_LAST; sr++) {
          var sRow = [];
          for (var c = 0; c < BLOCK; c++) { var a = q + "!" + colLetter(15 + c) + sr; sRow.push('=IF(' + a + '="","",' + a + ')'); }
          sOut.push(sRow);
        }
        cs.getRange(colLetter(c0) + (PAD + 5) + ":" + colLetter(c0 + BLOCK - 1) + (PAD + PL_LAST)).formulas = sOut;
      });
    });

    await step(context, "formats & conditional formatting", function () {
      // Single tiled copyFrom instead of 120+ per-row copyFrom calls
      cs.getRange("A" + (PAD + 5) + ":M" + mainLast).copyFrom(src.getRange("O5:AA5"), "Formats");
      datas.forEach(function (d, idx) {
        var c0 = 1 + STRIDE * (idx + 1);
        cs.getRange(colLetter(c0) + (PAD + 5) + ":" + colLetter(c0 + BLOCK - 1) + (PAD + PL_LAST)).copyFrom(d.ws.getRange("O5:AA" + PL_LAST), "Formats");
      });
      cs.getRange().conditionalFormats.clearAll();
      addGrowCf(cs, 1, PAD + 5, mainLast, nMain, PAD + 4);
      datas.forEach(function (d, idx) {
        addGrowCf(cs, 1 + STRIDE * (idx + 1), PAD + 5, PAD + PL_LAST, "$" + NC + "$" + (6 + idx), PAD + 4);
      });
      cs.getRange(HN + ":" + AW).columnHidden = true;
    });
    return { lastRow: mainLast, packMap: packMap };
  }

  async function staticBody(context, cs, datas, master, nestOpts) {
    var rows = compileMaterials(datas, master, nestOpts), n = rows.length, first = datas[0], src = first.ws;
    var gr = PAD + 5 + n, rr = gr + 2;

    await step(context, "compiled list values & formats", function () {
      if (n > 0) cs.getRange("A" + (PAD + 5) + ":M" + (PAD + 4 + n)).copyFrom(src.getRange("O5:AA5"), "Formats");
      cs.getRange("A" + gr + ":M" + gr).copyFrom(src.getRange("O" + first.gt + ":AA" + first.gt), "Formats");
      cs.getRange("A" + rr + ":M" + rr).copyFrom(src.getRange("O" + first.rq + ":AA" + first.rq), "Formats");

      var vals = rows.map(function (r, i) { return [i + 1, r.mat, r.Q, r.R, r.S, r.T, r.U, "", "", "", "", "", ""]; });
      if (n > 0) cs.getRange("A" + (PAD + 5) + ":M" + (PAD + 4 + n)).values = vals;
      var tot = function (k) { return Math.round(rows.reduce(function (a, r) { return a + num(r[k]); }, 0) * 1000) / 1000; };
      cs.getRange("A" + gr + ":M" + gr).values = [["", "Grand Total Weight in KG :", "", "", tot("S"), "", tot("U"), "", "", "", "", "", ""]];
      cs.getRange("A" + rr + ":M" + rr).values = [first.vals[first.rq - 1].map(function (x) { return x === null ? "" : x; })];

      datas.forEach(function (d, k) {
        var c0 = 1 + STRIDE * (k + 1), a = colLetter(c0), b = colLetter(c0 + BLOCK - 1);
        cs.getRange(a + (PAD + 5) + ":" + b + (PAD + d.rq)).copyFrom(d.ws.getRange("O5:AA" + d.rq), "Formats");
        cs.getRange(a + (PAD + 5) + ":" + b + (PAD + d.rq)).values =
          d.vals.slice(4, d.rq).map(function (r) { return r.map(function (x) { return x === null ? "" : x; }); });
      });

      cs.getRange().conditionalFormats.clearAll();
      blockBorders(cs, 1, n);
      datas.forEach(function (d, k) { blockBorders(cs, 1 + STRIDE * (k + 1), d.items.length); });
    });
    return { lastRow: Math.max(rr, PAD + Math.max.apply(null, datas.map(function (d) { return d.rq; }))) };
  }

  async function buildCompiled(context, wb, sheets, master, log, growing, nestOpts) {
    var datas = await readAllPurchaseData(context, sheets, master);
    var nL = datas.length, first = datas[0], src = first.ws;

    var old = wb.worksheets.getItemOrNullObject(COMPILED);
    var srcCols = [];
    for (var c = 0; c < BLOCK; c++) {
      var cr = src.getRange(colLetter(15 + c) + ":" + colLetter(15 + c));
      cr.format.load("columnWidth");
      srcCols.push(cr);
    }
    await context.sync();
    var widths = srcCols.map(function (r) { return r.format.columnWidth; });

    pauseExcel(context);
    if (!old.isNullObject) old.delete();
    var cs = wb.worksheets.add(COMPILED);
    var lastListEnd = 1 + STRIDE * nL + BLOCK - 1;

    await step(context, "column widths & headers", function () {
      var setW = function (c0) {
        for (var col = 0; col < BLOCK; col++) cs.getRange(colLetter(c0 + col) + ":" + colLetter(c0 + col)).format.columnWidth = widths[col];
      };
      setW(1);
      for (var k = 0; k <= nL; k++) {
        if (k > 0) setW(1 + STRIDE * k);
        cs.getRange(colLetter(1 + STRIDE * k + BLOCK) + ":" + colLetter(1 + STRIDE * k + BLOCK)).format.columnWidth = 18;
      }

      cs.getRange("A" + (PAD + 1) + ":M" + (PAD + 4)).copyFrom(src.getRange("O1:AA4"), "All");
      datas.forEach(function (d, k2) {
        var c0 = 1 + STRIDE * (k2 + 1);
        cs.getRange(colLetter(c0) + (PAD + 1) + ":" + colLetter(c0 + BLOCK - 1) + (PAD + 4)).copyFrom(d.ws.getRange("O1:AA4"), "All");
        var lab = cs.getRange(colLetter(c0) + PAD);
        lab.values = [[d.name]];
        lab.format.font.bold = true;
      });
      var title = String(first.vals[1][0] || "");
      cs.getRange("A" + (PAD + 2)).values = [[title.indexOf("Remaining Purchase List") >= 0
        ? title.replace("Remaining Purchase List", "Compiled Purchase List (all sheets)") : "Compiled Purchase List (all sheets)"]];
    });

    var res = growing
      ? await growingBody(context, cs, datas, master, { lastListEnd: lastListEnd }, nestOpts)
      : await staticBody(context, cs, datas, master, nestOpts);

    await soft(context, log, "page layout", function () {
      cs.pageLayout.orientation = "Landscape";
      cs.pageLayout.setPrintArea("A1:" + colLetter(lastListEnd) + res.lastRow);
      for (var p = 0; p < nL; p++) cs.verticalPageBreaks.add(cs.getRange(colLetter(1 + STRIDE * (p + 1)) + "1"));
      cs.activate();
    });
    log("Compiled sheet created (" + (growing ? "grows with the BOM" : "values only") + ") from " + nL + " sheet(s).");
  }

  /* ---------- workbook level cleanup (batched in 2 syncs instead of 9) ---------- */
  async function cleanWorkbook(context, wb, convertedNames) {
    wb.names.load("items/name");
    var drop = ["Master Unique Materials", "Formulas", "README"];
    if (!convertedNames || convertedNames.indexOf(BLANK) < 0) drop.push(BLANK);
    var dropRefs = drop.map(function (name) { return wb.worksheets.getItemOrNullObject(name); });
    await context.sync();

    pauseExcel(context);
    wb.names.items.forEach(function (nm) { if (nm.name.indexOf("Print_") < 0) nm.delete(); });
    try { await context.sync(); } catch (e) { /* some names are protected - ignore */ }

    pauseExcel(context);
    var deletedAny = false;
    dropRefs.forEach(function (sh) {
      if (!sh.isNullObject) { sh.delete(); deletedAny = true; }
    });
    if (deletedAny) await context.sync();
  }

  /* ---------- detect converted (flattened) BOM sheets ---------- */
  var SKIP_SHEETS = { "master unique materials": 1, "bom blank": 1, "compiled purchase list": 1, "formulas": 1, "readme": 1 };

  async function findConvertedSheets(context, wb, preloadedSheets) {
    var sheets = preloadedSheets;
    if (!sheets) {
      wb.worksheets.load("items/name,items/visibility,items/position");
      await context.sync();
      sheets = wb.worksheets.items;
      sheets.forEach(function (ws) { ws.tables.load("items/name"); });
      await context.sync();
    }

    var candidates = sheets.filter(function (ws) {
      var low = String(ws.name || "").trim().toLowerCase();
      if (SKIP_SHEETS[low]) return false;
      if (ws.visibility !== "Visible") return false;
      var hasBomTable = ws.tables.items.some(function (t) { return t.name.indexOf("bom_") === 0; });
      return !hasBomTable;
    });
    if (!candidates.length) return [];

    var hdrs = candidates.map(function (ws) {
      return ws.getRange("A1:P4").load("values");
    });
    await context.sync();

    var found = [];
    candidates.forEach(function (ws, idx) {
      var v = hdrs[idx].values;
      var a1 = String((v[0] && v[0][0]) || "").toLowerCase();
      var o2 = String((v[1] && v[1][14]) || "").toLowerCase();
      var b3 = String((v[2] && v[2][1]) || "").toLowerCase();
      var b4 = String((v[3] && v[3][1]) || "").toLowerCase();
      var c3 = String((v[2] && v[2][2]) || "").toLowerCase();
      var c4 = String((v[3] && v[3][2]) || "").toLowerCase();
      var looksLikeBom =
        a1.indexOf("bill of materials") >= 0 ||
        o2.indexOf("purchase list") >= 0 ||
        ((b3.indexOf("description") >= 0 || b4.indexOf("description") >= 0) &&
         (c3.indexOf("material") >= 0 || c4.indexOf("material") >= 0));
      if (looksLikeBom) found.push(ws);
    });
    return found;
  }

  /* Parse pre-loaded A1:AE<BOTTOM> values & formulas from a converted BOM sheet */
  function parseConvertedSheetData(sheetName, vals, frms) {
    var val = function (r, c) { return vals[r - 1][c - 1]; };
    var frm = function (r, c) { return frms[r - 1][c - 1]; };

    var title = isBlank(val(1, 1)) ? "" : String(val(1, 1));
    var subtitle = isBlank(val(2, 1)) ? sheetName : String(val(2, 1));

    var stdLen = 6000;
    if (typeof val(1, 31) === "number" && val(1, 31) > 0) {
      stdLen = val(1, 31);
    } else {
      for (var rq = 5; rq <= 45; rq++) {
        var qv = val(rq, 17);
        if (typeof qv === "number" && qv > 0) { stdLen = qv; break; }
      }
    }

    var stopRow = BOTTOM;
    for (var r = 5; r <= BOTTOM; r++) {
      var iv = String(val(r, 9) || "").trim().toLowerCase();
      if (iv === "total:" || iv === "total") { stopRow = r - 1; break; }
    }
    var lastDataRow = 4;
    for (var r2 = 5; r2 <= stopRow; r2++) {
      if (!isBlank(val(r2, 2)) || !isBlank(val(r2, 3)) || !isBlank(val(r2, 4)) || !isBlank(val(r2, 7)) || !isBlank(val(r2, 11))) {
        lastDataRow = r2;
      }
    }

    var bomRows = [];
    var usedMaterials = {};
    for (var r3 = 5; r3 <= lastDataRow; r3++) {
      var matVal = isBlank(val(r3, 3)) ? "" : String(val(r3, 3)).trim();
      if (matVal) usedMaterials[matVal] = true;
      bomRows.push({
        desc: isBlank(val(r3, 2)) ? "" : val(r3, 2),
        mat: matVal,
        len: isBlank(val(r3, 4)) ? "" : val(r3, 4),
        wid: isBlank(val(r3, 5)) ? "" : val(r3, 5),
        thk: isBlank(val(r3, 6)) ? "" : val(r3, 6),
        qty: isBlank(val(r3, 7)) ? "" : val(r3, 7),
        set: isBlank(val(r3, 8)) ? "" : val(r3, 8),
        rem: isBlank(val(r3, 11)) ? "" : val(r3, 11)
      });
    }

    var po = {};
    for (var rp = 5; rp <= 55; rp++) {
      var pName = isBlank(val(rp, 16)) ? "" : String(val(rp, 16)).trim();
      if (!pName) continue;
      if (pName.toLowerCase().indexOf("grand total") === 0 || pName.toLowerCase().indexOf("requested by") === 0) break;
      var entry = COLS_PO.map(function (c) {
        var f = frm(rp, c), v = val(rp, c);
        return (isFormula(f) || isBlank(v)) ? undefined : v;
      });
      if (entry.some(function (x) { return x !== undefined; })) {
        po[pName.toLowerCase()] = entry;
      }
    }

    return {
      name: sheetName,
      title: title,
      subtitle: subtitle,
      stdLen: stdLen,
      bomRows: bomRows,
      usedMaterials: Object.keys(usedMaterials),
      po: po
    };
  }

  /* Restore converted (plain) BOM sheets back into full automated BOM sheets — fully batched under Manual calc mode. */
  async function restoreAutomatedWorkbook(log, opts) {
    log = log || function () {};
    opts = opts || {};
    var T = root.BomTools;
    var S = root.BomSync;
    if (!T || !S) throw new Error("Required modules (tools.js / sync.js) are not loaded.");

    var warnings = [];
    var extracted = [];

    var selectedSet = null;
    if (Array.isArray(opts.sheets)) {
      if (!opts.sheets.length) throw new Error("Select at least one converted sheet to restore.");
      selectedSet = {};
      opts.sheets.forEach(function (n) { selectedSet[String(n).trim().toLowerCase()] = true; });
    }

    // 1. Inspect and batch-read all selected converted BOM sheets in ONE sync
    var hasMaster = false, hasBlank = false;
    await runExcel(async function (context) {
      var wb = context.workbook;
      wb.worksheets.load("items/name,items/visibility,items/position");
      await context.sync();
      var allSheets = wb.worksheets.items;
      allSheets.forEach(function (ws) { ws.tables.load("items/name"); });
      await context.sync();

      hasMaster = allSheets.some(function (w) { return w.name.toLowerCase() === MASTER.toLowerCase(); });
      hasBlank = allSheets.some(function (w) { return w.name.toLowerCase() === BLANK.toLowerCase(); });

      var convSheets = await findConvertedSheets(context, wb, allSheets);
      if (selectedSet) {
        convSheets = convSheets.filter(function (ws) { return !!selectedSet[String(ws.name).trim().toLowerCase()]; });
      }
      if (!convSheets.length) {
        throw new Error(selectedSet
          ? "None of the selected converted sheets were found."
          : "No converted BOM sheets found to restore. (Automated BOM sheets with bom_ tables are already automated.)");
      }

      log("Reading " + convSheets.length + " converted sheet(s) ...");
      var ranges = convSheets.map(function (ws) {
        return ws.getRange("A1:AE" + BOTTOM).load(["values", "formulas"]);
      });
      await context.sync();
      convSheets.forEach(function (ws, idx) {
        extracted.push(parseConvertedSheetData(ws.name, ranges[idx].values, ranges[idx].formulas));
      });
    });

    // 2. Ensure Master Unique Materials and hidden BOM Blank exist
    if (!hasMaster || !hasBlank) {
      if (hasMaster && !hasBlank) {
        var existingMaster = [];
        try { existingMaster = await S.workbookList(); } catch (e) { existingMaster = []; }
        await runExcel(async function (context) {
          var mWs = context.workbook.worksheets.getItemOrNullObject(MASTER);
          await context.sync();
          if (!mWs.isNullObject) { mWs.delete(); await context.sync(); }
        });
        await S.importTemplate(log);
        if (existingMaster.length) {
          await S.applyList(existingMaster, log, { syncRemovals: false });
        }
      } else {
        await S.importTemplate(log);
      }
    }

    // 3. Apply either an explicitly chosen Project-Only list (from PC slot or .json), explicit Global Master, or auto-detected BomProjectList
    var detectedProj = { active: false, name: "" };
    try {
      if (S.loadProjectState) detectedProj = await S.loadProjectState();
    } catch (eProj) { /* ignore */ }

    if (opts.projectMaterials && Array.isArray(opts.projectMaterials.list) && opts.projectMaterials.list.length) {
      var pm = opts.projectMaterials;
      var projTitle = pm.projectName || "Project Custom Materials";
      log("Applying Project-Only materials (\"" + projTitle + "\", " + pm.list.length + " items) ...");
      if (S.saveProjectSlot) {
        await S.saveProjectSlot(projTitle, pm.list, pm.lastChange || null);
      }
      await S.applyList(pm.list, log, { syncRemovals: true, lastChange: pm.lastChange || null });
      if (T.setProjectMaterialMode) {
        await T.setProjectMaterialMode(projTitle);
      }
      log("Workbook set to Project-Only Materials mode (Global Master list untouched).");
    } else if (opts.materialSource === "global") {
      if (detectedProj.active && T.exitProjectMaterialMode) {
        await T.exitProjectMaterialMode();
        log("Switched workbook from Project-Only (\"" + detectedProj.name + "\") to Global Master list.");
      }
      if (opts.syncLocal !== false) {
        try {
          await S.pullLocal(log, { forceGlobal: true, allowPrompt: true, syncRemovals: true });
        } catch (eG) {
          log("Note: skipped local master file sync (" + (eG.message || eG) + ").");
        }
      }
    } else if (detectedProj.active) {
      log("Detected Project-Only list \"" + detectedProj.name + "\" from workbook properties ...");
      try {
        var pulledProj = await S.pullLocal(log, { syncRemovals: true });
        if (T.setProjectMaterialMode) {
          await T.setProjectMaterialMode(detectedProj.name);
        }
        if (pulledProj && pulledProj.empty) {
          warnings.push("No saved copy of project list \"" + detectedProj.name + "\" was found on this computer. Pick a saved project list or load its .json file in Restore so custom materials get their weights.");
        }
      } catch (eP) {
        log("Note: could not load project list \"" + detectedProj.name + "\" (" + (eP.message || eP) + ").");
      }
    } else if (opts.syncLocal !== false) {
      try {
        await S.pullLocal(log, { allowPrompt: true, syncRemovals: true });
      } catch (e) {
        log("Note: skipped local master file sync (" + (e.message || e) + ").");
      }
    }

    // 4. Rebuild ALL selected converted sheets in batched syncs under Manual calculation mode
    await runExcel(async function (context) {
      var wb = context.workbook;
      var prevCalcMode = null;
      try {
        wb.application.load("calculationMode");
        wb.worksheets.load("items/name");
        wb.tables.load("items/name");
        await context.sync();
        prevCalcMode = wb.application.calculationMode;
        setManualCalc(wb, prevCalcMode);
      } catch (e) {
        prevCalcMode = null;
        wb.worksheets.load("items/name");
        wb.tables.load("items/name");
        await context.sync();
      }

      try {
        var matInfo = await T._ensureMasterNames(context, wb, log);
        var masterLookup = await readMaster(context, wb);

        var blankWs = wb.worksheets.getItem(BLANK);
        blankWs.load("visibility");
        blankWs.tables.load("items/name");
        wb.worksheets.load("items/name");
        wb.tables.load("items/name");
        await context.sync();

        var srcBom = blankWs.tables.items.filter(function (t) { return t.name.indexOf("bom_") === 0; })[0];
        var srcPl = blankWs.tables.items.filter(function (t) { return t.name.indexOf("pl_") === 0; })[0];
        if (!srcBom) throw new Error("Hidden \"BOM Blank\" sheet has no bom_ table.");

        var existingNames = wb.worksheets.items.map(function (w) { return w.name; });
        var takenTables = wb.tables.items.map(function (t) { return t.name; });

        // Batch A: Temporarily unhide BOM Blank before copying (copying a hidden sheet corrupts Excel's in-cell editor view)
        log("Rebuilding " + extracted.length + " sheet(s) from template ...");
        var blankOrigVis = blankWs.visibility;
        var blankWasHidden = blankOrigVis !== "Visible";
        var jobs = [];
        try {
          if (blankWasHidden) {
            blankWs.visibility = Excel.SheetVisibility.visible;
            await context.sync();
            blankWs.activate();
            await context.sync();
          }
          pauseExcel(context);
          jobs = extracted.map(function (data, idx) {
            data.usedMaterials.forEach(function (matName) {
              if (!masterLookup[matName] && !masterLookup[matName.trim()]) {
                warnings.push(data.name + ": \"" + matName + "\" is not in Master Unique Materials (add it in the Materials tab so weights calculate).");
              }
            });
            var oldWs = wb.worksheets.getItem(data.name);
            var tmpName = T.uniqueName("__tmp_" + idx, existingNames).slice(0, 31);
            existingNames.push(tmpName);
            oldWs.name = tmpName;

            var restored = blankWs.copy(Excel.WorksheetPositionType.after, oldWs);
            return { data: data, oldWs: oldWs, restored: restored };
          });
          await context.sync();

          jobs.forEach(function (job) {
            job.restored.name = job.data.name;
            job.restored.visibility = Excel.SheetVisibility.visible;
            job.restored.tables.load("items/name");
          });
          if (jobs.length) jobs[0].restored.activate();
          await context.sync();
        } finally {
          if (blankWasHidden) {
            try {
              blankWs.visibility = blankOrigVis === "VeryHidden" ? Excel.SheetVisibility.veryHidden : Excel.SheetVisibility.hidden;
              await context.sync();
            } catch (eVis) { /* ignore */ }
          }
        }

        // Batch B: Rename tables, set titles/AE1, and load bomBody rowCount for all sheets
        pauseExcel(context);
        jobs.forEach(function (job) {
          job.bomT = job.restored.tables.items.filter(function (t) { return t.name.indexOf("bom_") === 0; })[0];
          job.plT = job.restored.tables.items.filter(function (t) { return t.name.indexOf("pl_") === 0; })[0];
          var id = T.safeId(job.data.name);
          job.bomName = T.uniqueName("bom_" + id, takenTables);
          takenTables.push(job.bomName);
          job.plName = T.uniqueName("pl_" + id, takenTables);
          takenTables.push(job.plName);

          if (job.bomT) job.bomT.name = job.bomName;
          if (job.plT) job.plT.name = job.plName;
          if (job.data.title) job.restored.getRange("A1").values = [[job.data.title]];
          job.restored.getRange("A2").values = [[job.data.subtitle || job.data.name]];
          job.restored.getRange("AE1").values = [[job.data.stdLen || 6000]];

          if (job.bomT && job.data.bomRows.length) {
            job.bomBodyMeta = job.bomT.getDataBodyRange().load("rowCount");
          }
          if (job.plT) {
            job.plQtyCol = job.plT.columns.getItemOrNullObject("Qty (nos)");
            job.plBodyMeta = job.plT.getDataBodyRange().load("rowCount");
          }
        });
        await context.sync();

        // Batch C (rare): Expand BOM table if any sheet has > 300 rows
        var expandedAny = false;
        pauseExcel(context);
        jobs.forEach(function (job) {
          if (job.bomBodyMeta && job.data.bomRows.length > job.bomBodyMeta.rowCount) {
            var extraRows = job.data.bomRows.length - job.bomBodyMeta.rowCount;
            for (var er = 0; er < extraRows; er++) job.bomT.rows.add();
            expandedAny = true;
          }
        });
        if (expandedAny) await context.sync();

        // Batch D: Write BOM input rows (B6:H & K6:K) + load formulas to verify across ALL sheets
        log("Restoring BOM rows, formulas, and dropdowns ...");
        pauseExcel(context);
        jobs.forEach(function (job) {
          if (job.bomT && job.data.bomRows.length) {
            var endRow = 5 + job.data.bomRows.length;
            var colsBtoH = job.data.bomRows.map(function (r) {
              return [r.desc, r.mat, r.len, r.wid, r.thk, r.qty, r.set];
            });
            var colK = job.data.bomRows.map(function (r) { return [r.rem]; });
            job.restored.getRange("B6:H" + endRow).values = colsBtoH;
            job.restored.getRange("K6:K" + endRow).values = colK;
          }
          // Queue header formula checks in the same sync
          job.rO2 = job.restored.getRange("O2").load("formulas");
          job.rM4 = job.restored.getRange("M4").load("formulas");
          job.rAB4 = job.restored.getRange("AB4").load("formulas");
          job.rAD2 = job.restored.getRange("AD2").load("formulas");
          if (job.bomT && srcBom.name !== job.bomName) {
            job.bomFormulas = job.bomT.getDataBodyRange().load("formulas");
          }
          if (job.plT && (srcBom.name !== job.bomName || (srcPl && srcPl.name !== job.plName))) {
            job.plFormulas = job.plT.getDataBodyRange().load("formulas");
          }
        });
        var compWs = opts.removeCompiled ? wb.worksheets.getItemOrNullObject(COMPILED) : null;
        await context.sync();

        // Batch E: Fix any stale formulas, apply live 2D plate packing, enforce layout & delete temp old sheets
        var restoreNestOpts = normalizeNestOpts(opts);
        pauseExcel(context);
        jobs.forEach(function (job) {
          var ws = job.restored;
          var bomName = job.bomName, plName = job.plT ? job.plName : "";
          var fO2 = String(job.rO2.formulas[0][0] || "");
          if (!isFormula(fO2) || fO2.indexOf("#REF!") >= 0) job.rO2.formulas = [[T._canonical.O2()]];

          var fM4 = String(job.rM4.formulas[0][0] || "");
          if (!isFormula(fM4) || fM4.indexOf(bomName + "[") < 0 || fM4.indexOf("#REF!") >= 0) {
            job.rM4.formulas = [[T._canonical.M4(bomName)]];
          }
          if (plName) {
            var fAB4 = String(job.rAB4.formulas[0][0] || "");
            if (!isFormula(fAB4) || fAB4.indexOf(plName + "[") < 0 || fAB4.indexOf("#REF!") >= 0) {
              job.rAB4.formulas = [[T._canonical.AB4(plName)]];
            }
            var fAD2 = String(job.rAD2.formulas[0][0] || "");
            if (!isFormula(fAD2) || fAD2.indexOf(bomName + "[") < 0 || fAD2.indexOf(plName + "[") < 0 || fAD2.indexOf("#REF!") >= 0) {
              job.rAD2.formulas = [[T._canonical.AD2(bomName, plName)]];
            }
          }

          if (job.bomFormulas) {
            var bomChanged = false;
            var bomOut = job.bomFormulas.formulas.map(function (row) {
              return row.map(function (cell) {
                var fixed = T._replaceTableRef(cell, srcBom.name, bomName);
                if (fixed !== cell) bomChanged = true;
                return fixed;
              });
            });
            if (bomChanged) job.bomFormulas.formulas = bomOut;
          }
          if (job.plFormulas) {
            var plChanged = false;
            var plOut = job.plFormulas.formulas.map(function (row) {
              return row.map(function (cell) {
                var fixed = T._replaceTableRef(cell, srcBom.name, bomName);
                if (srcPl && srcPl.name !== plName) fixed = T._replaceTableRef(fixed, srcPl.name, plName);
                if (fixed !== cell) plChanged = true;
                return fixed;
              });
            });
            if (plChanged) job.plFormulas.formulas = plOut;
          }

          // Equip restored automated sheets with live 2D plate packing + area/ring waste allowance
          var restCuts = extractKgm2CutsFromTableBody(
            job.data.bomRows.map(function (r) { return ["", r.desc, r.mat, r.len, r.wid, r.thk, r.qty, r.set]; }),
            6,
            masterLookup
          );
          var restPack = computePackMap(restCuts, masterLookup, restoreNestOpts);
          var restSpecs = buildSheetSpecs(masterLookup, restPack);
          var restSpecEnd = Math.max(54, 4 + restSpecs.length);
          ws.getRange("AD4").copyFrom("AD1", "Formats");
          ws.getRange("AE4").copyFrom("AE1", "Formats");
          ws.getRange("AE4").format.fill.clear();
          ws.getRange("AD4:AE4").values = [["Area/Ring Extra Allowance:", restoreNestOpts.areaWastePct / 100]];
          ws.getRange("AE4").numberFormat = [["0%"]];
          if (restSpecs.length) {
            ws.getRange("AH4:AL4").values = [["Sheet Material", "Sheet Size", "Sheet Weight (kg)", "Packed Min Sheets", "Initial Net Wt (kg)"]];
            ws.getRange("AH5:AL" + (4 + restSpecs.length)).values = restSpecs;
            ws.getRange("AH:AL").columnHidden = true;
          }
          if (plName && job.plBodyMeta && job.plBodyMeta.rowCount > 0) {
            var qFormula = livePlQtyFormula(bomName, plName, restSpecEnd);
            var qRows = new Array(job.plBodyMeta.rowCount);
            for (var qr = 0; qr < qRows.length; qr++) qRows[qr] = [qFormula];
            ws.getRange("R6:R" + (5 + qRows.length)).formulas = qRows;
          }

          ws.getRange("5:5").rowHidden = true;
          ws.getRange("M:M").columnHidden = true;
          ws.getRange("AB:AB").columnHidden = true;

          job.oldWs.delete();
        });
        if (compWs && !compWs.isNullObject) compWs.delete();
        await context.sync();

        // Batch E2: Apply Materials dropdown tightly across BOM rows on all restored sheets in 1 sync (with fallback per sheet)
        var dvFallbackJobs = [];
        try {
          pauseExcel(context);
          jobs.forEach(function (job) {
            var endRow = 5 + Math.max(300, (job.data && job.data.bomRows ? job.data.bomRows.length : 300));
            var target = null;
            if (job.bomT) {
              try { target = job.bomT.columns.getItem("Materials").getDataBodyRange(); } catch (eCol) { target = null; }
            }
            if (!target) target = job.restored.getRange("C6:C" + endRow);
            target.dataValidation.clear();
            target.dataValidation.rule = { list: { inCellDropDown: true, source: "=Materials" } };
            target.dataValidation.ignoreBlanks = true;
            target.dataValidation.prompt = { showPrompt: false, title: "", message: "" };
            target.dataValidation.errorAlert = {
              showAlert: true,
              style: Excel.DataValidationAlertStyle.stop,
              title: "Not in the materials list",
              message: "Pick a material from the dropdown (or add it to the Master Unique Materials sheet first)."
            };
          });
          await context.sync();
        } catch (batchErr) {
          dvFallbackJobs = jobs;
        }
        if (dvFallbackJobs.length) {
          for (var df = 0; df < dvFallbackJobs.length; df++) {
            await T._applyBomDataValidation(context, dvFallbackJobs[df].restored, matInfo, log, 305, dvFallbackJobs[df].bomT);
          }
        }

        // Batch F: Keep live restored sheets lightweight (landscape only — no fitToPages zoom or print title rows during editing)
        try {
          pauseExcel(context);
          jobs.forEach(function (job) {
            job.restored.pageLayout.orientation = Excel.PageOrientation.landscape;
          });
          await context.sync();
        } catch (e) { /* non-fatal on hosts without full pageLayout support */ }

        // Batch G (ONLY if any sheet had typed PO/Stock inputs): 1 recalc + batch read + batch write
        var poJobs = jobs.filter(function (job) { return job.plT && Object.keys(job.data.po).length > 0; });
        if (poJobs.length) {
          log("Restoring saved Stock / PO inputs ...");
          wb.application.calculate(Excel.CalculationType.full);
          poJobs.forEach(function (job) {
            job.plBody = job.plT.getDataBodyRange().load(["values", "rowIndex"]);
          });
          await context.sync();

          pauseExcel(context);
          var wrotePo = false;
          poJobs.forEach(function (job) {
            var plStart = (job.plBody.rowIndex || 5) + 1;
            job.plBody.values.forEach(function (row, idx) {
              var matKey = String(row[1] || "").trim().toLowerCase();
              var pv = matKey ? job.data.po[matKey] : null;
              if (!pv) return;
              var excelRow = plStart + idx;
              for (var j = 0; j < pv.length; j++) {
                if (pv[j] !== undefined) {
                  job.restored.getRange(colLetter(COLS_PO[j]) + excelRow).values = [[pv[j]]];
                  wrotePo = true;
                }
              }
            });
          });
          if (wrotePo) await context.sync();
        }

        // Apply window-view properties (showGridlines & freezePanes) & resync live table formulas while each restored sheet is active
        for (var vj = jobs.length - 1; vj >= 0; vj--) {
          try {
            var rws = jobs[vj].restored;
            rws.activate();
            await context.sync();
            if (T && T._resyncBomFormulas) await T._resyncBomFormulas(context, rws);
            rws.showGridlines = false;
            rws.freezePanes.unfreeze();
            await context.sync();
            rws.freezePanes.freezeRows(4);
            await context.sync();
          } catch (eView) { /* non-fatal */ }
        }
        if (jobs.length) {
          jobs[0].restored.activate();
          await context.sync();
          jobs[0].restored.getRange("B6").select();
          await context.sync();
        }
      } finally {
        await restoreCalcAndRecalc(context, wb, prevCalcMode);
      }
    });

    log("Restored " + extracted.length + " sheet(s) back to automated BOM format.");
    return {
      restoredCount: extracted.length,
      firstSheetName: extracted.length ? extracted[0].name : "",
      warnings: warnings
    };
  }

  async function inspectWorkbook() {
    var out = {
      master: false,
      bomSheets: [],
      convertedSheets: [],
      growingConvertedSheets: [],
      masterMode: { isProject: false, active: false, projectName: "", name: "" }
    };
    await runExcel(async function (context) {
      var wb = context.workbook;
      wb.worksheets.load("items/name,items/visibility,items/position");
      await context.sync();
      var allSheets = wb.worksheets.items;
      var masterWs = allSheets.filter(function (w) { return w.name.toLowerCase() === MASTER.toLowerCase(); })[0];
      out.master = !!masterWs;
      allSheets.forEach(function (ws) { ws.tables.load("items/name"); });
      await context.sync();
      if (root.BomTools && root.BomTools._readMasterMode) {
        out.masterMode = await root.BomTools._readMasterMode(context, masterWs || null);
      } else if (masterWs && root.BomTools && root.BomTools.parseProjectMeta) {
        var metaCell = masterWs.getRange("Z1").load("values");
        await context.sync();
        out.masterMode = root.BomTools.parseProjectMeta(metaCell.values[0][0]);
      }
      var sheets = filterBomSheets(allSheets);
      out.bomSheets = sheets.map(function (s) { return s.name; });
      var conv = await findConvertedSheets(context, wb, allSheets);
      out.convertedSheets = conv.map(function (s) { return s.name; });
      if (conv.length) {
        var checks = conv.map(function (ws) {
          return {
            ws: ws,
            p5: ws.getRange("P5:P" + PL_LAST).load(["formulas", "values"]),
            ae2: ws.getRange("AE2").load("formulas")
          };
        });
        await context.sync();
        checks.forEach(function (c) {
          var f5 = String((c.p5.formulas && c.p5.formulas[0] && c.p5.formulas[0][0]) || "");
          var fAe2 = String((c.ae2.formulas && c.ae2.formulas[0] && c.ae2.formulas[0][0]) || "");
          var hasGrandTotal = c.p5.values.some(function (row) {
            return String(row[0] || "").trim().toLowerCase().indexOf("grand total") === 0;
          });
          var isBlankBroken = !f5 && !fAe2 && !hasGrandTotal;
          if (f5.indexOf("$AE$2") >= 0 || isBlankBroken) {
            out.growingConvertedSheets.push(c.ws.name);
          }
        });
      }
    });
    return out;
  }

  /* Repairs / upgrades already-converted (plain, auto-growing) sheets to Excel 365 SORT(UNIQUE(FILTER(...))) in AB5:
   * - Updates hidden AB5, AE2, AE4, AH:AL 2D-packed specs, Column P (names), and Column R (blank-Set-safe + 2D-packed Qty).
   * - Also recovers sheets left blank by an earlier write, rebuilding O5:AA<PL_LAST> & AD2:AE4 while preserving typed Stock/PO inputs! */
  async function repairGrowingNames(log, opts) {
    log = log || function () {};
    opts = opts || {};
    var nOpts = normalizeNestOpts(opts);
    var selectedSet = null;
    if (Array.isArray(opts.sheets) && opts.sheets.length) {
      selectedSet = {};
      opts.sheets.forEach(function (n) { selectedSet[String(n).trim().toLowerCase()] = true; });
    }
    // Gather fallback kg/m² Master map from built-in local storage in case Master was removed during flatten
    var fallbackMaster = {};
    try {
      if (root.BomSync && typeof root.BomSync.readLocalMaster === "function") {
        var localRes = await root.BomSync.readLocalMaster();
        if (localRes && Array.isArray(localRes.list) && localRes.list.length) {
          localRes.list.forEach(function (m, idx) {
            if (m && m.material) {
              var k = String(m.material).trim();
              fallbackMaster[k] = { order: idx, unit: m.unit, area: m.area, sl: m.sl, sw: m.sw };
            }
          });
        }
      }
    } catch (eSpec) { /* non-fatal */ }

    var fixed = [], skipped = [];
    await runExcel(async function (context) {
      var wb = context.workbook;
      wb.worksheets.load("items/name,items/visibility,items/position");
      await context.sync();
      wb.worksheets.items.forEach(function (ws) { ws.tables.load("items/name"); });
      await context.sync();
      var conv = await findConvertedSheets(context, wb, wb.worksheets.items);
      if (selectedSet) {
        conv = conv.filter(function (ws) { return !!selectedSet[String(ws.name).trim().toLowerCase()]; });
      }
      if (!conv.length) throw new Error("No converted (plain) BOM sheets found to repair.");

      // Prefer workbook Master Unique Materials if still present (partial flatten)
      var effectiveMaster = fallbackMaster;
      try {
        var wbMaster = await readMaster(context, wb);
        if (wbMaster && Object.keys(wbMaster).length) effectiveMaster = wbMaster;
      } catch (eNoMaster) { /* converted workbook has no Master sheet */ }

      var loads = conv.map(function (ws) {
        return {
          ws: ws,
          bom: ws.getRange("A5:L" + BOTTOM).load("values"),
          colI: ws.getRange("I1:I" + BOTTOM).load("values"),
          colJ: ws.getRange("J5:J" + BOTTOM).load("formulas"),
          pl: ws.getRange("O5:AA" + PL_LAST).load(["formulas", "values"]),
          ae14: ws.getRange("AE1:AE4").load(["values", "formulas"]),
          specs: ws.getRange("AH5:AL54").load("values")
        };
      });
      await context.sync();

      pauseExcel(context);
      loads.forEach(function (L) {
        var f5 = String((L.pl.formulas[0] && L.pl.formulas[0][1]) || "");
        var fAe2 = String((L.ae14.formulas[1] && L.ae14.formulas[1][0]) || "");
        var hasGrandTotal = L.pl.values.some(function (row) {
          return String(row[1] || "").trim().toLowerCase().indexOf("grand total") === 0;
        });
        var isGrowing = f5.indexOf("$AE$2") >= 0;
        var isBlankBroken = !f5 && !fAe2 && !hasGrandTotal;
        if (!isGrowing && !isBlankBroken) {
          skipped.push(L.ws.name + " (fixed purchase list - nothing to repair)");
          return;
        }
        var tot = 0, v = L.colI.values;
        for (var i = 4; i < v.length; i++) {
          if (String(v[i][0]).trim().toLowerCase() === "total:") { tot = i + 1; break; }
        }
        if (!tot) {
          skipped.push(L.ws.name + " (no Total: row found)");
          return;
        }

        // Upgrade legacy or v2.7.0 kg/m² Total Weight formulas so combined (merged) Length/Width cells act as Area (mm²)
        if (tot > 5) {
          var jChanged = false;
          var jSlice = L.colJ.formulas.slice(0, tot - 5);
          var jUp = jSlice.map(function (row, idx) {
            var jf = String(row[0] || "");
            var rr = 5 + idx;
            if (/^=I\d+\*G\d+\*H\d+\*D\d+\*E\d+\/10\^6$/i.test(jf) ||
                /^=I\d+\*G\d+\*IF\(H\d+="",1,H\d+\)\*IF\(ISNUMBER\(D\d+\),IF\(ISNUMBER\(E\d+\),D\d+\*E\d+\/10\^6,D\d+\),0\)$/i.test(jf)) {
              jChanged = true;
              return [areaWeightFormula(rr)];
            }
            return [row[0]];
          });
          if (jChanged) L.ws.getRange("J5:J" + (tot - 1)).formulas = jUp;
        }

        // Reconstruct fallback sheet specs from existing AH5:AJ54 if Master/local storage has none
        var sheetMaster = Object.assign({}, effectiveMaster);
        L.specs.values.forEach(function (sr, sIdx) {
          var sm = String(sr[0] == null ? "" : sr[0]).trim();
          if (!sm || sheetMaster[sm]) return;
          var parts = String(sr[1] || "").split("x");
          var sl = Number(parts[0]), sw = Number(parts[1]), swKg = Number(sr[2]);
          if (sl > 0 && sw > 0 && swKg > 0) {
            sheetMaster[sm] = { order: 10000 + sIdx, unit: KGM2, area: (swKg * 1e6) / (sl * sw), sl: sl, sw: sw };
          }
        });

        var cutsByMat = extractKgm2CutsFromBomValues(L.bom.values, tot, sheetMaster);
        var sheetNestOpts = nOpts;
        if (opts.areaWastePct === undefined && L.ae14.values[3] && typeof L.ae14.values[3][0] === "number" && L.ae14.values[3][0] >= 0) {
          sheetNestOpts = normalizeNestOpts({ nest2D: nOpts.nest2D, areaWastePct: Math.round(L.ae14.values[3][0] * 1000) / 10, kerfMm: nOpts.kerfMm });
        }
        var packMap = computePackMap(cutsByMat, sheetMaster, sheetNestOpts);
        var sheetSpecs = buildSheetSpecs(sheetMaster, packMap);
        var specEnd = 0;
        if (sheetSpecs.length) {
          specEnd = Math.max(54, 4 + sheetSpecs.length);
          L.ws.getRange("AH4:AL4").values = [["Sheet Material", "Sheet Size", "Sheet Weight (kg)", "Packed Min Sheets", "Initial Net Wt (kg)"]];
          L.ws.getRange("AH5:AL" + (4 + sheetSpecs.length)).values = sheetSpecs;
          L.ws.getRange("AH:AL").columnHidden = true;
        }

        L.ws.getRange("AB5:AB" + BOTTOM).clear("Contents");
        L.ws.getRange("AB:AB").columnHidden = true;
        setDynamicFormulas(L.ws.getRange("AB5"), [[ab5Formula(tot)]]);

        L.ws.getRange("AD4").copyFrom("AD1", "Formats");
        L.ws.getRange("AE4").copyFrom("AE1", "Formats");
        L.ws.getRange("AE4").format.fill.clear();
        L.ws.getRange("AD4:AE4").values = [["Area/Ring Extra Allowance:", sheetNestOpts.areaWastePct / 100]];
        L.ws.getRange("AE4").numberFormat = [["0%"]];

        if (isBlankBroken) {
          // Full rebuild of the growing purchase list & header counters, preserving any typed Stock/PO inputs
          var plRows = [];
          for (var rb = 5; rb <= PL_LAST; rb++) {
            var fb = plFormulas(rb, tot, specEnd);
            var existingRow = L.pl.values[rb - 5] || [];
            var existingF = L.pl.formulas[rb - 5] || [];
            var keep = function (off) {
              return (!isFormula(existingF[off]) && !isBlank(existingRow[off])) ? existingRow[off] : "";
            };
            plRows.push([
              fb.O, fb.P, fb.Q, fb.R, fb.S, fb.T, fb.U,
              keep(7),
              keep(8) !== "" ? keep(8) : fb.W,
              keep(9), keep(10),
              fb.Z,
              keep(12)
            ]);
          }
          setDynamicFormulas(L.ws.getRange("O5:AA" + PL_LAST), plRows);
          var stdLen = (typeof L.ae14.values[0][0] === "number" && L.ae14.values[0][0] > 0) ? L.ae14.values[0][0] : 6000;
          L.ws.getRange("AE1").values = [[stdLen]];
          L.ws.getRange("AD2").copyFrom("AD1", "Formats");
          L.ws.getRange("AE2").copyFrom("AE1", "Formats");
          L.ws.getRange("AE2").format.fill.clear();
          setDynamicFormulas(L.ws.getRange("AD2:AE3"), [
            ["Materials in purchase list:", ae2Formula()],
            ['=IF(AE2>' + CAP + ',"More than ' + CAP + ' materials - copy the last purchase-list row down","")', ""]
          ]);
          L.ws.getRange("AD3").format.font.bold = true;
          L.ws.getRange("AD3").format.font.color = "#C00000";
          L.ws.getRange("O5:AA" + PL_LAST).conditionalFormats.clearAll();
          addGrowCf(L.ws, 15, 5, PL_LAST, "$AE$2", 4);
        } else {
          // Preserve existing sheet's row capacity (e.g. 32 on older 25-row sheets or 47 on 40-row sheets)
          var lastRow = 5;
          for (var pi = 0; pi < L.pl.formulas.length; pi++) {
            if (String(L.pl.formulas[pi][1] || "").indexOf("$AE$2") >= 0) lastRow = 5 + pi;
          }
          if (lastRow < 8) lastRow = PL_LAST;

          setDynamicFormulas(L.ws.getRange("AE2"), [[ae2Formula()]]);
          var pCol = [], qCol = [], rCol = [], uCol = [];
          for (var r = 5; r <= lastRow; r++) {
            var f = plFormulas(r, tot, specEnd);
            pCol.push([f.P]);
            qCol.push([f.Q]);
            rCol.push([f.R]);
            uCol.push([f.U]);
          }
          setDynamicFormulas(L.ws.getRange("P5:P" + lastRow), pCol);
          setDynamicFormulas(L.ws.getRange("Q5:Q" + lastRow), qCol);
          setDynamicFormulas(L.ws.getRange("R5:R" + lastRow), rCol);
          setDynamicFormulas(L.ws.getRange("U5:U" + lastRow), uCol);
        }
        fixed.push(L.ws.name);
      });
      await context.sync();
      if (fixed.length) {
        wb.application.calculate(Excel.CalculationType.full);
        await context.sync();
      }
    });
    fixed.forEach(function (n) { log("Upgraded purchase list + 2D plate packing on \"" + n + "\"."); });
    skipped.forEach(function (n) { log("Skipped " + n + "."); });
    return { fixed: fixed, skipped: skipped };
  }

  /* High-speed batched Flatten conversion across selected (or all) BOM sheets under Manual calculation mode.
   * If opts.sheets selects only a subset of automated BOM sheets, Master Unique Materials, BOM Blank, and named ranges are KEPT. */
  async function convertWorkbook(mode, log, opts) {
    log = log || function () {};
    opts = opts || {};
    var warnings = [];
    var selectedSet = null;
    if (Array.isArray(opts.sheets)) {
      if (!opts.sheets.length) throw new Error("Select at least one automated BOM sheet to flatten.");
      selectedSet = {};
      opts.sheets.forEach(function (n) { selectedSet[String(n).trim().toLowerCase()] = true; });
    }

    // Auto-snapshot active Project-Only list to this PC's per-project storage slot & re-stamp BomProjectList before converting
    var activeProjectName = "";
    try {
      if (root.BomSync && root.BomSync.loadProjectState && root.BomSync.saveProjectSlot) {
        var projInfo = await root.BomSync.loadProjectState();
        if (projInfo && projInfo.active) {
          activeProjectName = projInfo.name;
          var projList = await root.BomSync.workbookList();
          if (projList.length) {
            await root.BomSync.saveProjectSlot(projInfo.name, projList, null);
            log("Backed up Project-Only list \"" + projInfo.name + "\" (" + projList.length + " items) to this computer's project storage.");
          }
          if (root.BomTools && root.BomTools.setProjectMaterialMode) {
            await root.BomTools.setProjectMaterialMode(projInfo.name);
          }
        }
      }
    } catch (eSnap) { /* non-fatal */ }

    var keepMaster = false;
    var convertedCount = 0;

    await runExcel(async function (context) {
      var wb = context.workbook;
      var prevCalcMode = null;

      // Sync 1: Load calculationMode + all worksheets
      try { wb.application.load("calculationMode"); } catch (e) { /* ignore */ }
      wb.worksheets.load("items/name,items/visibility");
      await context.sync();

      try {
        prevCalcMode = wb.application.calculationMode;
        setManualCalc(wb, prevCalcMode);
      } catch (e) { prevCalcMode = null; }

      try {
        var allSheets = wb.worksheets.items;
        var masterWs = allSheets.filter(function (w) { return w.name.toLowerCase() === MASTER.toLowerCase(); })[0];
        if (!masterWs) throw new Error('Sheet "' + MASTER + '" not found - is this the original, unconverted BOM workbook?');

        // Sync 2: Load tables on every sheet
        allSheets.forEach(function (ws) { ws.tables.load("items/name"); });
        await context.sync();

        var tblMat = masterWs.tables.items.filter(function (t) { return t.name === "tblMat"; })[0];
        if (!tblMat) throw new Error('Table "tblMat" not found on the Master sheet.');

        var allBomSheets = filterBomSheets(allSheets);
        if (!allBomSheets.length) throw new Error("No BOM sheet (table named bom_...) found in this workbook.");

        var sheets = selectedSet
          ? allBomSheets.filter(function (ws) { return !!selectedSet[String(ws.name).trim().toLowerCase()]; })
          : allBomSheets;
        if (!sheets.length) throw new Error("None of the selected automated BOM sheets were found.");

        var selectedLookup = {};
        sheets.forEach(function (s) { selectedLookup[String(s.name).trim().toLowerCase()] = true; });
        var remainingAutomated = allBomSheets.filter(function (ws) {
          return !selectedLookup[String(ws.name).trim().toLowerCase()];
        });
        keepMaster = remainingAutomated.length > 0;
        convertedCount = sheets.length;
        var convertedNames = sheets.map(function (s) { return s.name; });

        // Sync 3: Batch-load Master table AND A1:AK<BOTTOM> for ALL selected BOM sheets in ONE sync
        log("Reading Master list and " + sheets.length + " selected BOM sheet(s) ...");
        var matHdr = tblMat.getHeaderRowRange().load("values");
        var matBody = tblMat.getDataBodyRange().load("values");
        var sheetRanges = sheets.map(function (ws) {
          return ws.getRange("A1:AK" + BOTTOM).load(["values", "formulas"]);
        });
        await context.sync();

        var master = parseMasterFromRanges(matHdr.values, matBody.values);
        var snapshots = sheets.map(function (ws, idx) {
          var S = parseSheetRange(sheetRanges[idx].values, sheetRanges[idx].formulas);
          return { ws: ws, S: S, po: readPo(S, master) };
        });

        // Sync 4: Strip tables, clear CF/DV, unmerge AD2:AK2, delete row 5 across selected sheets in ONE sync
        log("Flattening " + sheets.length + " sheet(s) (" + (mode === "growing" ? "auto-growing 365" : "fixed") + ") ...");
        pauseExcel(context);
        snapshots.forEach(function (snap) {
          queueStripTables(snap.ws, snap.S.title);
        });
        await context.sync();

        // Sync 5: Write BOM blocks, purchase lists, borders, CF, print areas & freeze panes across selected sheets in ONE sync
        var nestOpts = normalizeNestOpts(opts);
        pauseExcel(context);
        snapshots.forEach(function (snap) {
          var packReport = [];
          var w = mode === "growing"
            ? queueConvertSheetGrowing(snap.ws, snap.S, master, nestOpts, packReport)
            : queueConvertSheetFixed(snap.ws, snap.S, snap.po, master, nestOpts, packReport);
          packReport.forEach(function (pr) {
            log("Sheet \"" + snap.ws.name + "\": 2D packing adjusted " + pr.mat + " from " + pr.from + " to " + pr.to + " sheet(s).");
          });
          w.forEach(function (x) { warnings.push(snap.ws.name + ": " + x); });
        });
        await context.sync();

        // Sync 6 (only when needed): Recalculate ONCE for growing-mode PO restoration and/or Compiled sheet
        var growingPoSnaps = mode === "growing"
          ? snapshots.filter(function (snap) { return Object.keys(snap.po).length > 0; })
          : [];
        var needsMidCalc = growingPoSnaps.length > 0 || !!opts.compiled;

        if (needsMidCalc) {
          wb.application.calculate(Excel.CalculationType.full);
          if (growingPoSnaps.length) {
            growingPoSnaps.forEach(function (snap) {
              snap.ae2 = snap.ws.getRange("AE2").load("values");
              snap.plNames = snap.ws.getRange("P5:P" + PL_LAST).load("values");
            });
          }
          await context.sync();

          if (growingPoSnaps.length) {
            pauseExcel(context);
            var wrotePo = false;
            growingPoSnaps.forEach(function (snap) {
              var nn = Math.min(CAP, Math.round(Number(snap.ae2.values[0][0])) || 0);
              for (var i = 0; i < nn; i++) {
                var pv = snap.po[String(snap.plNames.values[i][0]).trim()];
                if (!pv) continue;
                for (var j = 0; j < pv.length; j++) {
                  if (pv[j] !== undefined) {
                    snap.ws.getRange(colLetter(COLS_PO[j]) + (5 + i)).values = [[pv[j]]];
                    wrotePo = true;
                  }
                }
              }
            });
            if (wrotePo) await context.sync();
          }
        }

        if (opts.compiled) {
          log("Building the compiled purchase list sheet ...");
          try { await buildCompiled(context, wb, sheets, master, log, mode === "growing", nestOpts); }
          catch (e) { warnings.push("Compiled sheet failed: " + (e.message || e)); }
        }

        if (keepMaster) {
          log("Kept \"" + MASTER + "\", \"" + BLANK + "\", and named ranges because " + remainingAutomated.length +
            " automated BOM sheet(s) remain unconverted (" + remainingAutomated.map(function (s) { return s.name; }).join(", ") + ").");
        } else {
          log("Removing template sheets and named ranges ...");
          await cleanWorkbook(context, wb, convertedNames);
        }
      } finally {
        await restoreCalcAndRecalc(context, wb, prevCalcMode);
      }
    });
    warnings.keptMaster = keepMaster;
    warnings.convertedCount = convertedCount;
    return warnings;
  }

  function specsEqual(oldRows, newRows) {
    if (!Array.isArray(oldRows) || oldRows.length < newRows.length) return false;
    for (var i = 0; i < newRows.length; i++) {
      var a = oldRows[i] || [], b = newRows[i] || [];
      if (String(a[0] == null ? "" : a[0]) !== String(b[0] == null ? "" : b[0])) return false;
      if (String(a[1] == null ? "" : a[1]) !== String(b[1] == null ? "" : b[1])) return false;
      if (Math.abs((Number(a[2]) || 0) - (Number(b[2]) || 0)) > 1e-4) return false;
      if ((Number(a[3]) || 0) !== (Number(b[3]) || 0)) return false;
      if (Math.abs((Number(a[4]) || 0) - (Number(b[4]) || 0)) > 1e-4) return false;
    }
    for (var j = newRows.length; j < oldRows.length; j++) {
      var rem = oldRows[j] || [];
      if (!isBlank(rem[0]) || !isBlank(rem[3])) return false;
    }
    return true;
  }

  /* Live pre-flatten 2D sheet packing for automated BOM sheets (bom_ / pl_ tables).
   * Safe for background onChanged edits (delayForCellEdit: true, zero selection/cursor disruption). */
  async function syncLiveSheetsPacking(opts, log) {
    opts = opts || {};
    log = log || function () {};
    var nOpts = normalizeNestOpts(opts);
    var idSet = null;
    if (Array.isArray(opts.sheetIds) && opts.sheetIds.length) {
      idSet = {};
      opts.sheetIds.forEach(function (id) { if (id) idSet[String(id)] = true; });
    }
    var nameSet = null;
    if (Array.isArray(opts.sheetNames) && opts.sheetNames.length) {
      nameSet = {};
      opts.sheetNames.forEach(function (n) { if (n) nameSet[String(n).trim().toLowerCase()] = true; });
    }

    var result = { updatedSheets: [], adjustments: [], warnings: [], allowanceFromSheet: null };

    await runExcel(async function (context) {
      var wb = context.workbook;
      wb.worksheets.load("items/id,items/name,items/visibility");
      await context.sync();

      var allSheets = wb.worksheets.items;
      var masterWs = allSheets.filter(function (w) { return w.name.toLowerCase() === MASTER.toLowerCase(); })[0];
      if (!masterWs) return;

      allSheets.forEach(function (ws) { ws.tables.load("items/name"); });
      await context.sync();

      var tblMat = masterWs.tables.items.filter(function (t) { return t.name === "tblMat"; })[0];
      if (!tblMat) return;

      var bomSheets = filterBomSheets(allSheets);
      if (idSet) {
        bomSheets = bomSheets.filter(function (ws) { return !!idSet[String(ws.id)]; });
      }
      if (nameSet) {
        bomSheets = bomSheets.filter(function (ws) { return !!nameSet[String(ws.name).trim().toLowerCase()]; });
      }
      if (!bomSheets.length) return;

      var matHdr = tblMat.getHeaderRowRange().load("values");
      var matBody = tblMat.getDataBodyRange().load("values");
      await context.sync();

      var master = parseMasterFromRanges(matHdr.values, matBody.values);
      var baseSpecs = buildSheetSpecs(master);
      var specEnd = Math.max(54, 4 + baseSpecs.length);

      var loads = bomSheets.map(function (ws) {
        var bomT = ws.tables.items.filter(function (t) { return t.name.indexOf("bom_") === 0; })[0];
        var plT = ws.tables.items.filter(function (t) { return t.name.indexOf("pl_") === 0; })[0];
        var plQtyCol = plT ? plT.columns.getItemOrNullObject("Qty (nos)") : null;
        return {
          ws: ws,
          bomT: bomT,
          plT: plT,
          bomVals: bomT ? bomT.getDataBodyRange().load("values") : null,
          plQtyRange: plQtyCol ? plQtyCol.getDataBodyRange().load(["formulas", "rowCount"]) : null,
          ad4: ws.getRange("AD4:AE4").load("values"),
          specs: ws.getRange("AH4:AL" + specEnd).load("values")
        };
      });
      await context.sync();

      var changedSheets = [];
      pauseExcel(context);
      loads.forEach(function (L) {
        if (!L.bomT || !L.bomVals) return;

        var sheetOpts = nOpts;
        var ad4Label = String((L.ad4.values[0] && L.ad4.values[0][0]) || "").trim();
        var ae4Val = L.ad4.values[0] ? L.ad4.values[0][1] : "";
        var ae4IsNum = typeof ae4Val === "number" && isFinite(ae4Val) && ae4Val >= 0;
        if (opts.readAllowanceFromSheet && ad4Label === "Area/Ring Extra Allowance:" && ae4IsNum) {
          var pctFromSheet = Math.round(ae4Val * 1000) / 10;
          sheetOpts = normalizeNestOpts({ nest2D: nOpts.nest2D, areaWastePct: pctFromSheet, kerfMm: nOpts.kerfMm });
          result.allowanceFromSheet = sheetOpts.areaWastePct;
        } else if (!opts.forceAllowance && ad4Label === "Area/Ring Extra Allowance:" && ae4IsNum) {
          var pctExisting = Math.round(ae4Val * 1000) / 10;
          sheetOpts = normalizeNestOpts({ nest2D: nOpts.nest2D, areaWastePct: pctExisting, kerfMm: nOpts.kerfMm });
        }

        var cutsByMat = extractKgm2CutsFromTableBody(L.bomVals.values, 6, master);
        var packMap = computePackMap(cutsByMat, master, sheetOpts);
        var sheetSpecs = buildSheetSpecs(master, packMap);

        Object.keys(packMap).forEach(function (k) {
          var pk = packMap[k];
          if (pk.oversizedWarnings && pk.oversizedWarnings.length) {
            pk.oversizedWarnings.forEach(function (w) { result.warnings.push(L.ws.name + ": " + w); });
          }
          if (pk.sheets > pk.rawWeightSheets) {
            result.adjustments.push({ sheet: L.ws.name, mat: pk.mat, from: pk.rawWeightSheets, to: pk.sheets });
          }
        });

        var hasPlQty = !!(L.plT && L.plQtyRange && !L.plQtyRange.isNullObject && L.plQtyRange.rowCount > 0);
        var curF = hasPlQty && L.plQtyRange.formulas[0] ? String(L.plQtyRange.formulas[0][0] || "") : "";
        var expectedSpecRef = "$AK$5:$AK$" + specEnd;
        var needFormulaUpgrade = hasPlQty && (curF.indexOf(expectedSpecRef) < 0 || curF.indexOf("$AE$4") < 0);

        var wantFrac = sheetOpts.areaWastePct / 100;
        var needAe4 = ad4Label !== "Area/Ring Extra Allowance:" || !ae4IsNum || Math.abs(ae4Val - wantFrac) > 1e-4;

        var oldBody = (L.specs.values || []).slice(1);
        var needSpecs = !specsEqual(oldBody, sheetSpecs);

        if (!needFormulaUpgrade && !needAe4 && !needSpecs) return;

        if (needAe4) {
          L.ws.getRange("AD4").copyFrom("AD1", "Formats");
          L.ws.getRange("AE4").copyFrom("AE1", "Formats");
          L.ws.getRange("AE4").format.fill.clear();
          L.ws.getRange("AD4:AE4").values = [["Area/Ring Extra Allowance:", wantFrac]];
          L.ws.getRange("AE4").numberFormat = [["0%"]];
        }

        if (needSpecs || needFormulaUpgrade) {
          L.ws.getRange("AH4:AL4").values = [["Sheet Material", "Sheet Size", "Sheet Weight (kg)", "Packed Min Sheets", "Initial Net Wt (kg)"]];
          if (sheetSpecs.length) {
            L.ws.getRange("AH5:AL" + (4 + sheetSpecs.length)).values = sheetSpecs;
          }
          if (4 + sheetSpecs.length < specEnd) {
            L.ws.getRange("AH" + (5 + sheetSpecs.length) + ":AL" + specEnd).clear("Contents");
          }
          L.ws.getRange("AH:AL").columnHidden = true;
        }

        if (needFormulaUpgrade) {
          var qFormula = livePlQtyFormula(L.bomT.name, L.plT.name, specEnd);
          var qRows = new Array(L.plQtyRange.rowCount);
          for (var qi = 0; qi < qRows.length; qi++) qRows[qi] = [qFormula];
          L.plQtyRange.formulas = qRows;
        }

        changedSheets.push(L.ws);
        result.updatedSheets.push(L.ws.name);
      });

      if (changedSheets.length) {
        await context.sync();
        try {
          changedSheets.forEach(function (ws) {
            if (typeof ws.calculate === "function") ws.calculate(true);
          });
          wb.application.calculate(Excel.CalculationType.full);
          await context.sync();
        } catch (eCalc) { /* ignore on older hosts */ }
      }
    });

    if (result.updatedSheets.length && !opts.silent) {
      log("Updated 2D sheet packing on " + result.updatedSheets.length + " BOM sheet(s): " + result.updatedSheets.join(", "));
      result.adjustments.forEach(function (a) {
        log(a.sheet + ": " + a.mat + " adjusted from " + a.from + " to " + a.to + " sheet(s).");
      });
      result.warnings.forEach(function (w) { log("WARNING: " + w); });
    }
    return result;
  }

  var api = {
    convertWorkbook: convertWorkbook,
    restoreAutomatedWorkbook: restoreAutomatedWorkbook,
    inspectWorkbook: inspectWorkbook,
    repairGrowingNames: repairGrowingNames,
    syncLiveSheetsPacking: syncLiveSheetsPacking,
    livePlQtyFormula: livePlQtyFormula,
    plFormulas: plFormulas,
    areaWeightFormula: areaWeightFormula,
    buildSheetSpecs: buildSheetSpecs,
    extractKgm2CutsFromTableBody: extractKgm2CutsFromTableBody,
    computePackMap: computePackMap,
    packMaterialSheets: packMaterialSheets,
    normalizeNestOpts: normalizeNestOpts,
    ab5Formula: ab5Formula,
    ae2Formula: ae2Formula,
    compileMaterials: compileMaterials,
    CAP: CAP,
    PL_LAST: PL_LAST
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.BomConvert = api;
})(typeof window !== "undefined" ? window : this);

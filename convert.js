/* convert.js — window.BomConvert
 * ----------------------------------------------------------------------------
 * Two-way conversion between automated BOM sheets and plain / print-ready Excel.
 *
 * NOTE on Office.js workbook binding:
 *   An Office task pane is permanently bound to the workbook it was opened in.
 *   Excel.createWorkbook(b64) opens a separate window that the current task pane
 *   cannot script. Therefore flatten() and restore() operate directly on the
 *   active workbook (use File > Save As first to keep an untouched original).
 *   openCopyInNewWindow() is still provided as a standalone helper.
 */
(function (root) {
  'use strict';

  var BS = null;
  function bs() { if (!BS) BS = root.BomSheets; return BS; }

  // ============================================================
  // HELPER: Open a copy in a new Excel window
  // ============================================================

  function getFileBase64() {
    return new Promise(function (resolve, reject) {
      if (!root.Office || !Office.context || !Office.context.document) {
        return reject(new Error('Office host not ready'));
      }
      Office.context.document.getFileAsync(Office.FileType.Compressed, { sliceSize: 4194304 }, function (asyn) {
        if (asyn.status !== Office.AsyncResultStatus.Succeeded) {
          return reject(new Error('getFileAsync failed: ' + (asyn.error && asyn.error.message)));
        }
        var file = asyn.value;
        var total = file.sliceCount;
        var slices = [];
        var idx = 0;

        function next() {
          file.getSliceAsync(idx, function (sr) {
            if (sr.status !== Office.AsyncResultStatus.Succeeded) {
              file.closeAsync();
              return reject(new Error('getSliceAsync ' + idx + ' failed'));
            }
            slices.push(sr.value.data);
            idx++;
            if (idx < total) return next();
            file.closeAsync();
            var bytes = concatU8(slices);
            resolve(bytesToBase64(bytes));
          });
        }
        next();
      });
    });
  }

  function concatU8(arrs) {
    var total = 0; arrs.forEach(function (a) { total += a.length; });
    var out = new Uint8Array(total); var off = 0;
    arrs.forEach(function (a) { out.set(a, off); off += a.length; });
    return out;
  }

  function bytesToBase64(bytes) {
    var bin = ''; var chunk = 0x8000;
    for (var i = 0; i < bytes.length; i += chunk) {
      bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    }
    return root.btoa(bin);
  }

  function openCopyInNewWindow() {
    return getFileBase64().then(function (b64) {
      return Excel.run(function (ctx) {
        Excel.createWorkbook(b64);
        return ctx.sync();
      });
    });
  }

  // ============================================================
  // FLATTEN FOR SHARING (runs on active workbook)
  // ============================================================

  function flatten(opts) {
    opts = opts || {};
    if (!opts.sheets || !opts.sheets.length) return Promise.reject(new Error('No sheets selected'));
    var pre = opts.preSaveProject
      ? (root.BomStore ? root.BomStore.exportProject().then(saveBlobJson).catch(function () {}) : Promise.resolve())
      : Promise.resolve();

    return pre.then(function () {
      return bs()._run({ heavy: true }, function (ctx) {
        return flattenSelected(ctx, opts).then(function () {
          if (opts.compiledPL) return buildCompiledPL(ctx, opts.sheets);
        });
      });
    });
  }

  function flattenSelected(ctx, opts) {
    var sheets = opts.sheets.slice();
    var chain = Promise.resolve();
    sheets.forEach(function (name) {
      chain = chain.then(function () { return flattenOne(ctx, name, opts); });
    });
    if (opts.full) {
      chain = chain.then(function () { return stripMasterAndTemplate(ctx); });
    } else {
      chain = chain.then(function () { return hideTemplateSheet(ctx); });
    }
    return chain;
  }

  function flattenOne(ctx, sheetName, opts) {
    var sh = ctx.workbook.worksheets.getItem(sheetName);
    if (opts.mode === 'fixed') {
      return flattenFixed(ctx, sh, sheetName);
    }
    return flattenAuto365(ctx, sh, sheetName);
  }

  // Auto-growing · Excel 365: replace M-column lookup formulas with a hidden
  // AC5:AC lookup table + XLOOKUP. AB5 spills unique BOM materials.
  function flattenAuto365(ctx, sh, sheetName) {
    var master = ctx.workbook.worksheets.getItemOrNullObject(bs().MASTER_SHEET);
    return ctx.sync().then(function () {
      var matNameRng = null;
      if (!master.isNullObject) {
        matNameRng = master.getRange('A5:A304').load('values');
      }
      return ctx.sync().then(function () {
        var lookupRows = [];
        if (matNameRng) {
          lookupRows = matNameRng.values
            .filter(function (r) { return r[0] !== '' && r[0] !== null && r[0] !== undefined; })
            .map(function (r) { return [r[0]]; });
        }
        var endRow = 4 + Math.max(lookupRows.length, 1);
        var acRange = sh.getRange('AC5:AC' + endRow);
        acRange.values = lookupRows.length ? lookupRows : [['']];
        sh.getRange('AC:AF').columnHidden = true;

        var M = [];
        for (var r = 6; r <= 65; r++) {
          M.push(['=IF(C' + r + '="","",IFERROR(XLOOKUP(C' + r + ',$AC$5:$AC$' + endRow + ',ROW($AC$5:$AC$' + endRow + ')-4),""))']);
        }
        sh.getRange('M6:M65').formulas = M;

        sh.getRange('AB5').formulas = [['=SORT(UNIQUE(FILTER(C6:C65,C6:C65<>"")))']];
        sh.getRange('AB:AB').columnHidden = true;

        var AB = [];
        for (var p = 6; p <= 48; p++) {
          AB.push(['=IFERROR(INDEX($AB$5#,ROW()-5),"")']);
        }
        sh.getRange('AB6:AB48').formulas = AB;

        sh.getRange('O2').formulas = [['=SUBSTITUTE($A$1,"Bill of Materials","Remaining Purchase List")&IF($A$2<>""," – "&$A$2,"")']];
        sh.getRange('M4').formulas = [['=IFNA(XMATCH(TRUE,(C6:C65<>"")+(B6:B65<>"")+(D6:D65<>"")+(G6:G65<>"")>0,0,-1)+5,5)']];
        sh.getRange('AB4').formulas = [['=IF(AB5="",0,ROWS($AB$5#))']];
        sh.getRange('AD2').formulas = [['=IF($M$4=5,"ℹ BOM is empty","✔ Flattened — purchase list auto-grows from BOM")']];
        sh.getRange('AL6').clear();

        return ctx.sync();
      });
    });
  }

  // Fixed · Print-Ready: replace formulas with static values, apply landscape print setup.
  function flattenFixed(ctx, sh, sheetName) {
    var ranges = ['A6:M65', 'O6:AB48', 'O2', 'M4', 'AB4', 'AD2', 'AL6'];
    var loads = ranges.map(function (addr) { return sh.getRange(addr).load('values'); });
    return ctx.sync().then(function () {
      loads.forEach(function (rng, i) {
        var addr = ranges[i];
        if (addr === 'AL6') {
          sh.getRange(addr).clear();
        } else {
          sh.getRange(addr).values = rng.values;
        }
      });

      var ab4Rng = sh.getRange('AB4').load('values');
      return ctx.sync().then(function () {
        var ab4 = Number(ab4Rng.values[0][0]) || 0;
        var totalRow = ab4 + 6, sigRow = ab4 + 8;
        if (totalRow >= 6 && totalRow <= 48) {
          sh.getRange('S' + totalRow).formulas = [['=SUM(S5:S' + (totalRow - 1) + ')']];
          sh.getRange('U' + totalRow).formulas = [['=SUM(U5:U' + (totalRow - 1) + ')']];
          sh.getRange('W' + totalRow).formulas = [['=IF(COUNT(W5:W' + (totalRow - 1) + ')=0,"",SUM(W5:W' + (totalRow - 1) + '))']];
          sh.getRange('Z' + totalRow).formulas = [['=IF(COUNT(Z5:Z' + (totalRow - 1) + ')=0,"",SUM(Z5:Z' + (totalRow - 1) + '))']];
          sh.getRange('P' + totalRow).values = [['Grand Total Weight in KG :']];
        }
        if (sigRow >= 6 && sigRow <= 48) {
          sh.getRange('P' + sigRow).values = [['Requested by:']];
          sh.getRange('Q' + sigRow).values = [['Procurement']];
          sh.getRange('T' + sigRow).values = [['Store Section:']];
          sh.getRange('W' + sigRow).values = [['Production']];
          sh.getRange('Z' + sigRow).values = [['Engineering']];
        }

        // Landscape print setup (ExcelApi 1.9+ pageLayout properties)
        var ps = sh.pageLayout;
        ps.orientation = 'Landscape';
        ps.fitToPagesTall = 1;
        ps.fitToPagesWide = 1;
        ps.printHeadings = false;
        ps.printGridlines = false;
        sh.showGridlines = true;
        return ctx.sync();
      });
    });
  }

  function stripMasterAndTemplate(ctx) {
    var ws = ctx.workbook.worksheets;
    var master = ws.getItemOrNullObject(bs().MASTER_SHEET);
    var tmpl = ws.getItemOrNullObject(bs().TEMPLATE_SHEET);
    return ctx.sync().then(function () {
      if (!master.isNullObject) master.delete();
      if (!tmpl.isNullObject) tmpl.delete();
      var names = ctx.workbook.names.load('name');
      return ctx.sync().then(function () {
        bs().NAMED_RANGES.forEach(function (n) {
          names.items.forEach(function (nm) {
            if (nm.name.toLowerCase() === n.name.toLowerCase()) {
              try { nm.delete(); } catch (e) {}
            }
          });
        });
        return ctx.sync();
      });
    });
  }

  function hideTemplateSheet(ctx) {
    var ws = ctx.workbook.worksheets;
    var tmpl = ws.getItemOrNullObject(bs().TEMPLATE_SHEET);
    return ctx.sync().then(function () {
      if (!tmpl.isNullObject) tmpl.visibility = 'Hidden';
      return ctx.sync();
    });
  }

  function buildCompiledPL(ctx, sheetNames) {
    var ws = ctx.workbook.worksheets;
    var existing = ws.getItemOrNullObject('Compiled Purchase List');
    return ctx.sync().then(function () {
      if (!existing.isNullObject) existing.delete();
      var compiled = ws.add('Compiled Purchase List');
      compiled.getRange('A1:E1').values = [['Material', 'Length (mm)', 'Qty (nos)', 'Consumable Wt. kg', 'Total Wt.']];
      compiled.getRange('A1:E1').format.font.bold = true;

      var loads = sheetNames.map(function (n) {
        var s = ws.getItem(n);
        var rng = s.getRange('P6:S48').load('values');
        return { name: n, rng: rng };
      });
      return ctx.sync().then(function () {
        var rows = [];
        loads.forEach(function (L) {
          L.rng.values.forEach(function (r) {
            var mat = r[0]; var cons = r[3];
            if (mat && typeof mat === 'string' && mat.indexOf('Grand Total') < 0 && mat.indexOf('Requested') < 0) {
              rows.push([mat, r[1] || '', r[2] || '', cons || 0, '']);
            }
          });
        });
        var byName = {};
        rows.forEach(function (r) {
          if (!byName[r[0]]) byName[r[0]] = { name: r[0], length: '', qty: '', cons: 0 };
          byName[r[0]].cons += Number(r[3]) || 0;
        });
        var out = Object.keys(byName).sort().map(function (k) {
          var v = byName[k];
          return [v.name, v.length, v.qty, v.cons, ''];
        });
        if (out.length) {
          compiled.getRange('A3:E' + (2 + out.length)).values = out;
        }
        var totalRow = 3 + out.length;
        compiled.getRange('C' + totalRow).values = [['Grand Total:']];
        compiled.getRange('C' + totalRow).format.font.bold = true;
        compiled.getRange('D' + totalRow).formulas = [['=SUM(D3:D' + Math.max(3, totalRow - 1) + ')']];
        return ctx.sync();
      });
    });
  }

  // ============================================================
  // RESTORE AUTOMATED (runs on active workbook)
  // ============================================================

  function detectFlattenedSheets() {
    return bs()._run(function (ctx) {
      var ws = ctx.workbook.worksheets.load('name');
      return ctx.sync().then(function () {
        var checks = ws.items.map(function (s) {
          var a5 = s.getRange('A5').load('values');
          var o5 = s.getRange('O5').load('values');
          var tbls = s.tables.load('name');
          return { sheet: s, a5: a5, o5: o5, tbls: tbls };
        });
        return ctx.sync().then(function () {
          var out = [];
          checks.forEach(function (c) {
            var a = c.a5.values[0][0];
            var o = c.o5.values[0][0];
            if (a === 'S.N.' && o === 'SN') {
              var names = c.tbls.items.map(function (t) { return t.name; });
              var hasBom = names.some(function (n) { return n.indexOf('bom_') === 0; });
              var hasPl = names.some(function (n) { return n.indexOf('pl_') === 0; });
              if (!(hasBom && hasPl)) out.push(c.sheet.name);
            }
          });
          return out;
        });
      });
    });
  }

  function detectBomProjectList() {
    return bs()._run(function (ctx) {
      var prop = ctx.workbook.properties.custom.getItemOrNullObject('BomProjectList');
      prop.load('value');
      return ctx.sync().then(function () {
        if (prop.isNullObject) return { hasProperty: false };
        return { hasProperty: true, value: prop.value };
      });
    });
  }

  function restore(opts) {
    opts = opts || {};
    if (!opts.sheets || !opts.sheets.length) return Promise.reject(new Error('No sheets selected'));

    return bs()._run({ heavy: true }, function (ctx) {
      return ensureMasterSheet(ctx).then(function () {
        return loadRestoreMaterials(opts).then(function (materials) {
          if (materials && materials.length) {
            return bs().writeMaterialsToMaster(ctx, materials);
          }
        });
      }).then(function () {
        return bs().recreateNamedRanges(ctx);
      }).then(function () {
        return bs().reapplyMasterDataValidation(ctx);
      }).then(function () {
        var chain = Promise.resolve();
        opts.sheets.forEach(function (name) {
          chain = chain.then(function () { return restoreOne(ctx, name); });
        });
        return chain;
      });
    });
  }

  function ensureMasterSheet(ctx) {
    var ws = ctx.workbook.worksheets;
    var master = ws.getItemOrNullObject(bs().MASTER_SHEET);
    return ctx.sync().then(function () {
      if (master.isNullObject) {
        if (!root.BOM_TEMPLATE_B64) {
          return Promise.reject(new Error('BOM_TEMPLATE_B64 missing'));
        }
        ctx.workbook.insertWorksheetsFromBase64(root.BOM_TEMPLATE_B64, {
          sheetNamesToInsert: [bs().MASTER_SHEET]
        });
        return ctx.sync();
      }
    });
  }

  function loadRestoreMaterials(opts) {
    if (opts.materialSource === 'global') {
      return root.BomStore.getMaster(null).then(function (m) { return m || []; });
    }
    if (opts.materialSource === 'saved') {
      return root.BomStore.getMaster(opts.savedProjectName).then(function (m) { return m || []; });
    }
    if (opts.materialSource === 'jsonfile') {
      var obj = opts.jsonFileData;
      if (typeof obj === 'string') obj = JSON.parse(obj);
      if (obj && obj.type === 'project' && Array.isArray(obj.materials)) return Promise.resolve(obj.materials);
      if (obj && obj.type === 'master' && Array.isArray(obj.materials)) return Promise.resolve(obj.materials);
      return Promise.reject(new Error('Invalid Project .json file'));
    }
    return Promise.resolve([]);
  }

  function restoreOne(ctx, sheetName) {
    var sh = ctx.workbook.worksheets.getItem(sheetName);
    var bomInputs = sh.getRange('B6:H65').load('values');
    var bomRemarks = sh.getRange('K6:K65').load('values');
    var plStock = sh.getRange('V6:V48').load('values');
    var plPoQty = sh.getRange('X6:Y48').load('values');
    var plRemarks = sh.getRange('AA6:AA48').load('values');
    var a1 = sh.getRange('A1').load('values');
    var a2 = sh.getRange('A2').load('values');
    var tables = sh.tables.load('name');

    return ctx.sync().then(function () {
      var names = tables.items.map(function (t) { return t.name; });
      var hasBom = names.some(function (n) { return n.indexOf('bom_') === 0; });
      var hasPl = names.some(function (n) { return n.indexOf('pl_') === 0; });
      if (!hasBom) sh.tables.add('A5:M65', true).name = 'bom_tmp_' + Math.floor(Math.random() * 99999);
      if (!hasPl) sh.tables.add('O5:AB48', true).name = 'pl_tmp_' + Math.floor(Math.random() * 99999);

      return ctx.sync().then(function () {
        return bs()._renameTablesOnSheet(ctx, sheetName);
      }).then(function () {
        return bs().injectFormulasIntoSheet(ctx, sheetName);
      }).then(function () {
        sh.getRange('B6:H65').values = bomInputs.values;
        sh.getRange('K6:K65').values = bomRemarks.values;
        sh.getRange('V6:V48').values = plStock.values;
        sh.getRange('X6:Y48').values = plPoQty.values;
        sh.getRange('AA6:AA48').values = plRemarks.values;
        sh.getRange('A1').values = a1.values;
        sh.getRange('A2').values = a2.values;
        return bs().reapplyDataValidation(ctx, sheetName);
      });
    });
  }

  // ============================================================
  // REPAIR PLAIN-SHEET NAMES (in place)
  // ============================================================

  function repairPlainSheetNames(sheetNames) {
    if (!sheetNames || !sheetNames.length) return Promise.reject(new Error('No sheets selected'));
    return bs()._run({ heavy: true }, function (ctx) {
      var chain = Promise.resolve();
      sheetNames.forEach(function (name) {
        chain = chain.then(function () { return upgradePlainSheet(ctx, name); });
      });
      return chain;
    });
  }

  function upgradePlainSheet(ctx, sheetName) {
    var sh = ctx.workbook.worksheets.getItem(sheetName);
    sh.getRange('AB5').formulas = [['=SORT(UNIQUE(FILTER(P6:P48,ISNUMBER(MATCH(P6:P48,Materials,0)))))']];
    sh.getRange('AB:AB').columnHidden = true;
    var AB = [];
    for (var r = 6; r <= 48; r++) {
      AB.push(['=IFERROR(INDEX($AB$5#,ROW()-5),"")']);
    }
    sh.getRange('AB6:AB48').formulas = AB;
    sh.getRange('AB4').formulas = [['=IF(AB5="",0,ROWS($AB$5#))']];
    return ctx.sync();
  }

  // ============================================================
  // helpers shared with app.js
  // ============================================================

  function saveBlobJson(obj) {
    try {
      var blob = new root.Blob([JSON.stringify(obj, null, 2)], { type: 'application/json' });
      var url = root.URL.createObjectURL(blob);
      var a = root.document.createElement('a');
      a.href = url; a.download = (obj.name || 'bom-project') + '.json';
      root.document.body.appendChild(a); a.click();
      root.document.body.removeChild(a);
      root.URL.revokeObjectURL(url);
    } catch (e) {}
  }

  // ============================================================
  // PUBLIC API
  // ============================================================
  root.BomConvert = {
    openCopyInNewWindow: openCopyInNewWindow,
    getFileBase64: getFileBase64,
    flatten: flatten,
    flattenOne: flattenOne,
    flattenAuto365: flattenAuto365,
    flattenFixed: flattenFixed,
    buildCompiledPL: buildCompiledPL,
    restore: restore,
    restoreOne: restoreOne,
    detectFlattenedSheets: detectFlattenedSheets,
    detectBomProjectList: detectBomProjectList,
    loadRestoreMaterials: loadRestoreMaterials,
    repairPlainSheetNames: repairPlainSheetNames,
    upgradePlainSheet: upgradePlainSheet,
    saveBlobJson: saveBlobJson
  };
})(typeof window !== 'undefined' ? window : this);

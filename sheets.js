/* sheets.js — window.BomSheets
 * ----------------------------------------------------------------------------
 * Template import, lag-free sheet creation, the canonical Excel 365 formula
 * engine, Materials CRUD with audit stamping, and per-sheet repair.
 *
 * Performance contract:
 *   - NEVER register Worksheet.onChanged listeners. Direct edits on Master are
 *     detected on-demand via snapshot diffing (readMaterials) when the user
 *     visits Materials, refreshes, saves, or exports.
 *   - Every Excel.run is wrapped with { delayForCellEdit: true }.
 *   - Heavy ops switch to Manual calculation and call
 *     suspendApiCalculationUntilNextSync() / suspendScreenUpdatingUntilNextSync()
 *     when supported; calculationMode is restored to Automatic afterward.
 *   - Writes are batched as 2D arrays via .values / .formulas.
 *   - freezePanes / pageLayout / showGridlines are NEVER called on live editing
 *     sheets after creation.
 */
(function (root) {
  'use strict';

  var META = (root.BOM_TEMPLATE_META) || {};
  var BOM_TABLE = (META.bomTable && META.bomTable.name) || 'bom_Take_off';
  var PL_TABLE  = (META.plTable  && META.plTable.name)  || 'pl_Take_off';
  var MAT_TABLE = (META.matTable && META.matTable.name) || 'tblMat';
  var MASTER_SHEET = 'Master Unique Materials';
  var TEMPLATE_SHEET = 'BOM Blank';

  var NAMED_RANGES = [
    { name: 'Materials', refersTo: MAT_TABLE + '[Material]' },
    { name: 'LinWt',     refersTo: MAT_TABLE + '[Linear Weight (kg/m)]' },
    { name: 'AreaWt',    refersTo: MAT_TABLE + '[Area Weight (kg/m²)]' },
    { name: 'PieceWt',   refersTo: MAT_TABLE + '[Piece Weight (kg/each)]' },
    { name: 'WtUnit',    refersTo: MAT_TABLE + '[Primary Unit]' },
    { name: 'SheetL',    refersTo: MAT_TABLE + '[Sheet Length (mm)]' },
    { name: 'SheetW',    refersTo: MAT_TABLE + '[Sheet Width (mm)]' }
  ];

  // Reserved Excel sheet names (case-insensitive)
  var RESERVED = /^(history|logo|print_area|print_titles|sheet1|sheet2|sheet3|sheets)$/i;

  function validateSheetName(name, existing) {
    if (!name) return 'Name is required';
    if (name.length > 31) return 'Max 31 characters';
    if (/[\\/?*[\]:]/.test(name)) return 'Cannot contain : \\ / ? * [ ]';
    if (name.length > 0 && name[0] === "'") return 'Cannot start with an apostrophe';
    if (name[name.length - 1] === "'") return 'Cannot end with an apostrophe';
    if (RESERVED.test(name)) return 'Reserved name';
    var ex = (existing || []).map(function (s) { return s.toLowerCase(); });
    if (ex.indexOf(name.toLowerCase()) >= 0) return 'A sheet with this name already exists';
    return null;
  }

  // ---- helpers ----
  function run(opts, body) {
    if (typeof opts === 'function') { body = opts; opts = {}; }
    opts = opts || {};
    var ctxOpts = { delayForCellEdit: true };
    return Excel.run(ctxOpts, function (ctx) {
      var app = ctx.workbook.application;
      var p = Promise.resolve();
      if (opts.heavy) {
        p = p.then(function () {
          app.calculationMode = 'Manual';
          if (typeof app.suspendApiCalculationUntilNextSync === 'function') {
            app.suspendApiCalculationUntilNextSync();
          }
          if (typeof app.suspendScreenUpdatingUntilNextSync === 'function') {
            app.suspendScreenUpdatingUntilNextSync();
          }
          return ctx.sync();
        });
      }
      return p.then(function () { return body(ctx); }).then(function (r) {
        if (opts.heavy) {
          app.calculationMode = 'Automatic';
        }
        return ctx.sync().then(function () { return r; });
      }, function (err) {
        if (opts.heavy) {
          try {
            app.calculationMode = 'Automatic';
            return ctx.sync().then(function () { throw err; }, function () { throw err; });
          } catch (e) {}
        }
        throw err;
      });
    });
  }

  function sheetExists(ctx, name) {
    var sh = ctx.workbook.worksheets.getItemOrNullObject(name);
    return ctx.sync().then(function () { return !sh.isNullObject; });
  }
  function listSheetNames(ctx) {
    var sh = ctx.workbook.worksheets.load('name');
    return ctx.sync().then(function () { return sh.items.map(function (s) { return s.name; }); });
  }
  function isBomSheetName(name) {
    return name !== MASTER_SHEET && name !== TEMPLATE_SHEET;
  }

  // ============================================================
  // TEMPLATE IMPORT
  // ============================================================

  function ensureTemplate() {
    return run({ heavy: true }, function (ctx) {
      var ws = ctx.workbook.worksheets;
      var bom = ws.getItemOrNullObject(TEMPLATE_SHEET);
      var mas = ws.getItemOrNullObject(MASTER_SHEET);
      return ctx.sync().then(function () {
        var missing = [];
        if (bom.isNullObject) missing.push(TEMPLATE_SHEET);
        if (mas.isNullObject) missing.push(MASTER_SHEET);
        if (missing.length) {
          return importTemplateIntoWorkbook(ctx, missing).then(function () {
            return { imported: true };
          });
        }
        return { imported: false };
      });
    });
  }

  // Inserts missing template sheets from window.BOM_TEMPLATE_B64 using
  // ctx.workbook.insertWorksheetsFromBase64, then injects Excel 365 formulas
  // and recreates named ranges.
  function importTemplateIntoWorkbook(ctx, sheetNamesToInsert) {
    var b64 = root.BOM_TEMPLATE_B64;
    if (!b64) return Promise.reject(new Error('BOM_TEMPLATE_B64 missing'));
    var toInsert = (sheetNamesToInsert && sheetNamesToInsert.length)
      ? sheetNamesToInsert
      : [TEMPLATE_SHEET, MASTER_SHEET];

    ctx.workbook.insertWorksheetsFromBase64(b64, {
      sheetNamesToInsert: toInsert
    });

    return ctx.sync().then(function () {
      var chain = Promise.resolve();
      if (toInsert.indexOf(MASTER_SHEET) >= 0) {
        chain = chain.then(function () { return recreateNamedRanges(ctx); })
          .then(function () { return reapplyMasterDataValidation(ctx); });
      }
      if (toInsert.indexOf(TEMPLATE_SHEET) >= 0) {
        chain = chain.then(function () { return injectFormulasIntoSheet(ctx, TEMPLATE_SHEET); })
          .then(function () { return reapplyDataValidation(ctx, TEMPLATE_SHEET); });
      }
      return chain;
    });
  }

  function importTemplate() { return ensureTemplate(); }

  // ============================================================
  // NAMED RANGES (workbook-scoped, A1 fallback)
  // ============================================================

  function recreateNamedRanges(ctx) {
    var wb = ctx.workbook;
    var ours = {};
    NAMED_RANGES.forEach(function (n) { ours[n.name.toLowerCase()] = true; });

    // Load workbook-scoped names and all worksheets to purge any shadowing names.
    var wbNames = wb.names.load('name,scope');
    var wsList = wb.worksheets.load('name');
    return ctx.sync().then(function () {
      wbNames.items.forEach(function (nm) {
        if (ours[nm.name.toLowerCase()]) {
          try { nm.delete(); } catch (e) {}
        }
      });
      var wsNameColls = wsList.items.map(function (ws) {
        return ws.names.load('name');
      });
      return ctx.sync().then(function () {
        wsNameColls.forEach(function (coll) {
          coll.items.forEach(function (nm) {
            if (ours[nm.name.toLowerCase()]) {
              try { nm.delete(); } catch (e) {}
            }
          });
        });
        return ctx.sync();
      });
    }).then(function () {
      // Add workbook-scoped names using formula syntax ('=tblMat[Col]').
      NAMED_RANGES.forEach(function (n) {
        wb.names.add(n.name, '=' + n.refersTo);
      });
      return ctx.sync().catch(function () {
        // Fallback: add using absolute A1 range on Master Unique Materials.
        NAMED_RANGES.forEach(function (n) {
          var fb = a1FallbackForNamedRange(n.name);
          if (fb) {
            wb.names.add(n.name, "='" + MASTER_SHEET + "'!" + fb);
          }
        });
        return ctx.sync();
      });
    });
  }

  function a1FallbackForNamedRange(name) {
    var map = {
      materials: 'A5:A999', linwt: 'D5:D999', areawt: 'E5:E999',
      piecewt: 'F5:F999', wtunit: 'C5:C999', sheetl: 'G5:G999', sheetw: 'H5:H999'
    };
    return map[name.toLowerCase()] || null;
  }

  function purgeVolatileNames(ctx) {
    var names = ctx.workbook.names.load('name');
    return ctx.sync().then(function () {
      names.items.forEach(function (nm) {
        var ln = nm.name.toLowerCase();
        if (ln === 'print_area' || ln === 'print_titles' ||
            ln.indexOf('!print_area') >= 0 || ln.indexOf('!print_titles') >= 0) {
          try { nm.delete(); } catch (e) {}
        }
      });
      return ctx.sync();
    });
  }

  // ============================================================
  // FORMULA ENGINE (canonical Excel 365 formulas)
  // ============================================================

  function bomFormulas(bomTableName) {
    var BT = bomTableName || BOM_TABLE;
    var out = [];
    for (var r = 6; r <= 65; r++) {
      var prev = r - 1;
      var A = '=IF(' + BT + '[@Materials]="","",MAX(A$5:A' + prev + ')+1)';
      var B = '', C = '', D = '', E = '', F = '', G = '', H = '';
      var I = '=IF(ROW()=$M$4+1,"Total:",IF(' + BT + '[@Mat Row]="","",LET(u,INDEX(WtUnit,' + BT + '[@Mat Row]),IF(u="kg/m",INDEX(LinWt,' + BT + '[@Mat Row]),""))))';
      var J = '=IF(ROW()=$M$4+1,SUM(J$5:J' + prev + '),IF(' + BT + '[@Mat Row]="","",LET(u,INDEX(WtUnit,' + BT + '[@Mat Row]),q,' + BT + '[@Qty],s,IF(' + BT + '[@Set]="",1,' + BT + '[@Set]),IF(u="kg/m",q*s*' + BT + '[@Length]/1000*INDEX(LinWt,' + BT + '[@Mat Row]),IF(u="kg/m²",q*s*' + BT + '[@Length]*' + BT + '[@Width]/10^6*INDEX(AreaWt,' + BT + '[@Mat Row]),q*s*INDEX(PieceWt,' + BT + '[@Mat Row]))))))';
      var K = '';
      var L = '=IF(OR(' + BT + '[@Mat Row]="",' + BT + '[@[Unit weight kg/m]]="",NOT(ISNUMBER(' + BT + '[@Length]))),"",' + BT + '[@Length]*' + BT + '[@Qty]*IF(' + BT + '[@Set]="",1,' + BT + '[@Set]))';
      var M = '=IFNA(XMATCH(' + BT + '[@Materials],Materials,0),"")';
      out.push([A, B, C, D, E, F, G, H, I, J, K, L, M]);
    }
    return out;
  }

  function plFormulas(bomTableName, plTableName) {
    var BT = bomTableName || BOM_TABLE;
    var PT = plTableName || PL_TABLE;
    var out = [];
    for (var r = 6; r <= 48; r++) {
      var prev = r - 1;
      var O = '=IF(' + PT + '[@Mat Row]="","",N(O' + prev + ')+1)';
      var P = '=IF(ROW()=$AB$4+6,"Grand Total Weight in KG :",IF(ROW()=$AB$4+8,"Requested by:",IF(' + PT + '[@Mat Row]="","",INDEX(Materials,' + PT + '[@Mat Row]))))';
      var Q = '=IF(ROW()=$AB$4+8,"Procurement",IF(' + PT + '[@Mat Row]="","",LET(u,INDEX(WtUnit,' + PT + '[@Mat Row]),IF(u="kg/m",$AE$1,IF(u="kg/m²",IFERROR(IF(INDEX(SheetL,' + PT + '[@Mat Row])*INDEX(SheetW,' + PT + '[@Mat Row])>0,INDEX(SheetL,' + PT + '[@Mat Row])&" x "&INDEX(SheetW,' + PT + '[@Mat Row]),"Add size in Master"),"Add size in Master"),"")))))';
      var R = '=IF(' + PT + '[@Mat Row]="","",LET(u,INDEX(WtUnit,' + PT + '[@Mat Row]),IF(u="kg/m",IFERROR(ROUNDUP(ROUND(SUMIF(' + BT + '[Materials],' + PT + '[@Materials],' + BT + '[Total Length mm])/' + PT + '[@[Length (mm)]],6),0),""),IF(u="kg/m²",IFERROR(ROUNDUP(ROUND(' + PT + '[@[Consumable Wt. kg]]/(INDEX(AreaWt,' + PT + '[@Mat Row])*INDEX(SheetL,' + PT + '[@Mat Row])*INDEX(SheetW,' + PT + '[@Mat Row])/10^6),6),0),""),IFERROR(ROUNDUP(ROUND(' + PT + '[@[Consumable Wt. kg]]/INDEX(PieceWt,' + PT + '[@Mat Row]),6),0),""))))';
      var S = '=IF(ROW()=$AB$4+6,SUM(S$5:S' + prev + '),IF(' + PT + '[@Mat Row]="","",SUMIF(' + BT + '[Materials],' + PT + '[@Materials],' + BT + '[Total Weight (kg)])))';
      var T = '=IF(ROW()=$AB$4+8,"Store Section:",IF(' + PT + '[@Mat Row]="","",IF(INDEX(WtUnit,' + PT + '[@Mat Row])="kg/m",INDEX(LinWt,' + PT + '[@Mat Row]),"")))';
      var U = '=IF(ROW()=$AB$4+6,SUM(U$5:U' + prev + '),IF(' + PT + '[@Mat Row]="","",LET(u,INDEX(WtUnit,' + PT + '[@Mat Row]),IFERROR(IF(u="kg/m",' + PT + '[@[Length (mm)]]/1000*' + PT + '[@[Qty (nos)]]*' + PT + '[@[Weight Kg/m]],IF(u="kg/m²",' + PT + '[@[Qty (nos)]]*INDEX(AreaWt,' + PT + '[@Mat Row])*INDEX(SheetL,' + PT + '[@Mat Row])*INDEX(SheetW,' + PT + '[@Mat Row])/10^6,' + PT + '[@[Qty (nos)]]*INDEX(PieceWt,' + PT + '[@Mat Row]))),' + PT + '[@[Consumable Wt. kg]]))))';
      var V = '';
      var W = '=IF(ROW()=$AB$4+6,IF(COUNT(W$5:W' + prev + ')=0,"",SUM(W$5:W' + prev + ')),IF(ROW()=$AB$4+8,"Production",""))';
      var X = '';
      var Y = '';
      var Z = '=IF(ROW()=$AB$4+6,IF(COUNT(Z$5:Z' + prev + ')=0,"",SUM(Z$5:Z' + prev + ')),IF(ROW()=$AB$4+8,"Engineering",IF(' + PT + '[@[PO Rate]]="","",' + PT + '[@[PO Weight]]*' + PT + '[@[PO Rate]])))';
      var AA = '';
      var AB = '=IFERROR(INDEX($AL$6#,ROW()-5),"")';
      out.push([O, P, Q, R, S, T, U, V, W, X, Y, Z, AA, AB]);
    }
    return out;
  }

  function standaloneFormulas(bomTableName) {
    var BT = bomTableName || BOM_TABLE;
    return {
      'O2':  '=SUBSTITUTE($A$1,"Bill of Materials","Remaining Purchase List")&IF($A$2<>""," – "&$A$2,"")',
      'M4':  '=IFNA(XMATCH(TRUE,(' + BT + '[Description]<>"")+(' + BT + '[Materials]<>"")+(' + BT + '[Length]<>"")+(' + BT + '[Qty]<>"")>0,0,-1)+5,5)',
      'AL6': '=LET(m,FILTER(' + BT + '[Mat Row],ISNUMBER(' + BT + '[Mat Row]),""),IF(INDEX(m,1)="","",SORT(UNIQUE(m))))',
      'AB4': '=IF(AL6="",0,ROWS($AL$6#))',
      'AD2': '=IF($M$4=5,"ℹ BOM is empty",IF(SUMPRODUCT((' + BT + '[Materials]<>"")*(' + BT + '[Mat Row]=""))>0,"⚠ "&SUMPRODUCT((' + BT + '[Materials]<>"")*(' + BT + '[Mat Row]=""))&" BOM row(s) use a material missing from Master",IF(COUNT(' + BT + '[Mat Row])>$AB$4,"⚠ "&(COUNT(' + BT + '[Mat Row])-$AB$4)&" material(s) missing from Purchase List","✔ Purchase list covers every BOM material")))'
    };
  }

  var STANDALONE_FORMULAS = standaloneFormulas(BOM_TABLE);

  // Inject every formula into a sheet, targeting that sheet's own bom_* / pl_* tables.
  function injectFormulasIntoSheet(ctx, sheetName) {
    var sh = ctx.workbook.worksheets.getItem(sheetName);
    var tables = sh.tables.load('name');
    return ctx.sync().then(function () {
      var bomName = BOM_TABLE;
      var plName = PL_TABLE;
      tables.items.forEach(function (t) {
        if (t.name.indexOf('bom_') === 0) bomName = t.name;
        if (t.name.indexOf('pl_') === 0) plName = t.name;
      });
      var rngBom = sh.getRange('A6:M65');
      var rngPl  = sh.getRange('O6:AB48');
      rngBom.formulas = bomFormulas(bomName);
      rngPl.formulas = plFormulas(bomName, plName);
      var sf = standaloneFormulas(bomName);
      Object.keys(sf).forEach(function (addr) {
        sh.getRange(addr).formulas = [[sf[addr]]];
      });
      sh.getRange('AL:AL').columnHidden = true;
      return ctx.sync();
    });
  }

  function injectFormulas(sheetName) {
    return run({ heavy: true }, function (ctx) {
      return injectFormulasIntoSheet(ctx, sheetName);
    });
  }

  // Reapply Data Validation on the active table ranges.
  function reapplyDataValidation(ctx, sheetName) {
    var sh = ctx.workbook.worksheets.getItem(sheetName);
    var bomMat = sh.getRange('C6:C65').dataValidation;
    bomMat.rule = { list: { inCellDropDown: true, source: '=Materials' } };
    bomMat.prompt = { showPrompt: true, title: 'Material', message: 'Pick a material from the Master Unique Materials sheet.' };
    bomMat.errorAlert = {
      showAlert: true,
      style: 'Stop',
      title: 'Not in the materials list',
      message: 'Pick a material from the dropdown (or add it to the Master Unique Materials sheet first).'
    };
    return ctx.sync();
  }

  function reapplyMasterDataValidation(ctx) {
    var sh = ctx.workbook.worksheets.getItem(MASTER_SHEET);
    var dv = sh.getRange('C5:C300').dataValidation;
    dv.rule = { list: { inCellDropDown: true, source: 'kg/m,kg/m²,kg/each' } };
    dv.prompt = {
      showPrompt: true,
      title: 'Primary Unit',
      message: 'kg/m = by length, kg/m² = by area, kg/each = per piece'
    };
    dv.errorAlert = {
      showAlert: true,
      style: 'Stop',
      title: 'Pick a unit',
      message: 'Choose kg/m, kg/m² or kg/each.'
    };
    return ctx.sync();
  }

  // ============================================================
  // SHEET CREATION
  // ============================================================

  function addSheet(name, opts) {
    opts = opts || {};
    return run({ heavy: true }, function (ctx) {
      var ws = ctx.workbook.worksheets;
      var bom = ws.getItemOrNullObject(TEMPLATE_SHEET);
      var mas = ws.getItemOrNullObject(MASTER_SHEET);
      return ctx.sync().then(function () {
        var missing = [];
        if (bom.isNullObject) missing.push(TEMPLATE_SHEET);
        if (mas.isNullObject) missing.push(MASTER_SHEET);
        if (missing.length) {
          return importTemplateIntoWorkbook(ctx, missing);
        }
      }).then(function () {
        var copyFrom = opts.copyFrom;
        var sourceSheet = (copyFrom && copyFrom !== '__blank__')
          ? ws.getItem(copyFrom)
          : ws.getItem(TEMPLATE_SHEET);

        var newSheet = sourceSheet.copy(Excel.WorksheetPositionType.after, ws.getActiveWorksheet());
        newSheet.name = name;
        newSheet.visibility = Excel.SheetVisibility.visible;

        return ctx.sync().then(function () {
          return renameTablesOnSheet(ctx, name);
        }).then(function () {
          return injectFormulasIntoSheet(ctx, name);
        }).then(function () {
          return reapplyDataValidation(ctx, name);
        }).then(function () {
          if (opts.projectTitle) {
            newSheet.getRange('A1').values = [[opts.projectTitle]];
          }
          newSheet.getRange('A2').values = [[name]];
          return ctx.sync();
        }).then(function () {
          if (opts.clearInputs) {
            return clearBomAndPoInputs(ctx, name);
          }
        }).then(function () {
          if (opts.preSync) {
            return preSyncMaster(ctx);
          }
        }).then(function () {
          newSheet.activate();
          return ctx.sync();
        });
      }).then(function () {
        return { name: name, created: true };
      });
    });
  }

  function renameTablesOnSheet(ctx, sheetName) {
    var sh = ctx.workbook.worksheets.getItem(sheetName);
    var tables = sh.tables.load('name');
    return ctx.sync().then(function () {
      var suffix = '_' + sanitizeName(sheetName).slice(0, 16);
      var chain = Promise.resolve();
      tables.items.forEach(function (t) {
        var n = t.name;
        if (n === BOM_TABLE || n.indexOf('bom_') === 0) {
          chain = chain.then(function () { return renameTableSafely(ctx, t, BOM_TABLE + suffix); });
        } else if (n === PL_TABLE || n.indexOf('pl_') === 0) {
          chain = chain.then(function () { return renameTableSafely(ctx, t, PL_TABLE + suffix); });
        }
      });
      return chain;
    });
  }

  function renameTableSafely(ctx, table, newName) {
    return new Promise(function (resolve) {
      try {
        table.name = newName;
        ctx.sync().then(resolve, function () {
          try {
            table.name = newName + '_' + Math.floor(Math.random() * 9999);
            ctx.sync().then(resolve, resolve);
          } catch (e) { resolve(); }
        });
      } catch (e) { resolve(); }
    });
  }

  function sanitizeName(s) { return String(s || '').replace(/[^A-Za-z0-9_]/g, '_') || 'Sheet'; }

  function clearBomAndPoInputs(ctx, sheetName) {
    var sh = ctx.workbook.worksheets.getItem(sheetName);
    sh.getRange('B6:H65').values = makeBlanks(60, 7);
    sh.getRange('K6:K65').values = makeBlanks(60, 1);
    sh.getRange('V6:V48').values = makeBlanks(43, 1);
    sh.getRange('X6:Y48').values = makeBlanks(43, 2);
    sh.getRange('AA6:AA48').values = makeBlanks(43, 1);
    return ctx.sync();
  }

  function makeBlanks(rows, cols) {
    var out = [];
    for (var i = 0; i < rows; i++) {
      var row = [];
      for (var j = 0; j < cols; j++) row.push('');
      out.push(row);
    }
    return out;
  }

  function preSyncMaster(ctx) {
    if (!root.BomStore) return Promise.resolve();
    return root.BomStore.getMaster().then(function (materials) {
      if (!materials || !materials.length) return;
      return writeMaterialsToMaster(ctx, materials).then(function () {
        return reapplyMasterDataValidation(ctx);
      });
    });
  }

  // ============================================================
  // MATERIALS READ / WRITE
  // ============================================================

  function rowToMat(row) {
    if (!row) return null;
    var name = row[0];
    if (name === '' || name === null || name === undefined) return null;
    return {
      name: String(name),
      category: row[1] || '',
      unit: row[2] || '',
      linear: num(row[3]), area: num(row[4]), piece: num(row[5]),
      sheetL: num(row[6]), sheetW: num(row[7]),
      remarks: row[10] || '',
      lastAction: row[11] || '',
      lastModified: row[12] || ''
    };
  }
  function num(v) { return (v === '' || v === null || v === undefined) ? null : Number(v); }
  function matToRow(m) {
    return [
      m.name || '', m.category || '', m.unit || '',
      m.linear === null ? null : m.linear,
      m.area === null ? null : m.area,
      m.piece === null ? null : m.piece,
      m.sheetL === null ? null : m.sheetL,
      m.sheetW === null ? null : m.sheetW,
      null, null,
      m.remarks || '', m.lastAction || '', m.lastModified || ''
    ];
  }

  function readMaterials() {
    return run(function (ctx) {
      var sh = ctx.workbook.worksheets.getItem(MASTER_SHEET);
      var rng = sh.getRange('A5:M304');
      rng.load('values');
      return ctx.sync().then(function () {
        var vals = rng.values;
        var out = [];
        for (var i = 0; i < vals.length; i++) {
          var m = rowToMat(vals[i]);
          if (m) out.push(m);
        }
        sh.getRange('A3').values = [['Last snapshot: ' + out.length + ' materials · ' + new Date().toLocaleString()]];
        return ctx.sync().then(function () { return out; });
      });
    });
  }

  function snapshotDiff() {
    return Promise.all([
      readMaterials(),
      root.BomStore ? root.BomStore.getMaster() : Promise.resolve([])
    ]).then(function (r) {
      var current = r[0] || [];
      var known = r[1] || [];
      var byNameCur = {}; current.forEach(function (m) { byNameCur[m.name] = m; });
      var byNameKn = {}; known.forEach(function (m) { byNameKn[m.name] = m; });
      var added = [], modified = [], removed = [];
      current.forEach(function (m) {
        if (!byNameKn[m.name]) added.push(m);
        else if (JSON.stringify(m) !== JSON.stringify(byNameKn[m.name])) modified.push(m);
      });
      known.forEach(function (m) {
        if (!byNameCur[m.name]) removed.push(m);
      });
      return { added: added, modified: modified, removed: removed, all: current };
    });
  }

  function writeMaterialsToMaster(ctx, materials) {
    var sh = ctx.workbook.worksheets.getItem(MASTER_SHEET);
    var tbl = sh.tables.getItem(MAT_TABLE);
    var rowCount = Math.max(materials.length, 1);
    var newRef = 'A4:M' + (4 + rowCount);
    tbl.resize(newRef);
    var rows = materials.map(matToRow);
    while (rows.length < rowCount) {
      rows.push(['', '', '', null, null, null, null, null, null, null, '', '', '']);
    }
    var dataRange = sh.getRange('A5:M' + (4 + rowCount));
    dataRange.values = rows;
    var formulas = [];
    for (var r = 0; r < rowCount; r++) {
      var rowNum = 5 + r;
      formulas.push([
        '=IF(AND(ISNUMBER(G' + rowNum + '),ISNUMBER(H' + rowNum + ')),G' + rowNum + '*H' + rowNum + '/10^6,"")',
        '=IF(AND(ISNUMBER(I' + rowNum + '),ISNUMBER(E' + rowNum + ')),I' + rowNum + '*E' + rowNum + ',"")'
      ]);
    }
    sh.getRange('I5:J' + (4 + rowCount)).formulas = formulas;
    sh.getRange('A3').values = [['Last saved: ' + materials.length + ' materials · ' + new Date().toLocaleString()]];
    return ctx.sync();
  }

  function writeMaterials(materials) {
    return run({ heavy: true }, function (ctx) {
      return writeMaterialsToMaster(ctx, materials).then(function () {
        return reapplyMasterDataValidation(ctx);
      });
    });
  }

  // ============================================================
  // MATERIALS CRUD + AUDIT STAMPING
  // ============================================================

  function addMaterial(mat) {
    return run({ heavy: true }, function (ctx) {
      return readMaterialsInto(ctx).then(function (cur) {
        var exists = cur.some(function (m) { return m.name.toLowerCase() === mat.name.toLowerCase(); });
        if (exists) throw new Error('A material named "' + mat.name + '" already exists');
        mat.lastAction = 'Added';
        mat.lastModified = new Date().toISOString();
        cur.push(mat);
        return writeMaterialsToMaster(ctx, cur).then(function () {
          stampAuditRow(ctx, cur.length, mat);
          return ctx.sync().then(function () {
            if (root.BomStore) root.BomStore.recordAudit({ action: 'Added', name: mat.name, at: mat.lastModified });
            if (root.BomStore) root.BomStore.saveMaster(cur);
            return mat;
          });
        });
      });
    });
  }

  function updateMaterial(name, mat) {
    return run({ heavy: true }, function (ctx) {
      return readMaterialsInto(ctx).then(function (cur) {
        var idx = cur.findIndex(function (m) { return m.name === name; });
        if (idx < 0) throw new Error('Material not found: ' + name);
        if (mat.name && mat.name.toLowerCase() !== name.toLowerCase()) {
          var clash = cur.some(function (m, i) { return i !== idx && m.name.toLowerCase() === mat.name.toLowerCase(); });
          if (clash) throw new Error('A material named "' + mat.name + '" already exists');
        }
        mat.lastAction = 'Modified';
        mat.lastModified = new Date().toISOString();
        cur[idx] = Object.assign({}, cur[idx], mat);
        return writeMaterialsToMaster(ctx, cur).then(function () {
          stampAuditRow(ctx, idx + 1, cur[idx]);
          return ctx.sync().then(function () {
            if (root.BomStore) root.BomStore.recordAudit({ action: 'Modified', name: cur[idx].name, at: cur[idx].lastModified });
            if (root.BomStore) root.BomStore.saveMaster(cur);
            return cur[idx];
          });
        });
      });
    });
  }

  function removeMaterial(name) {
    return run({ heavy: true }, function (ctx) {
      return readMaterialsInto(ctx).then(function (cur) {
        var idx = cur.findIndex(function (m) { return m.name === name; });
        if (idx < 0) throw new Error('Material not found: ' + name);
        var removed = cur.splice(idx, 1)[0];
        return writeMaterialsToMaster(ctx, cur).then(function () {
          return ctx.sync().then(function () {
            if (root.BomStore) root.BomStore.recordAudit({ action: 'Removed', name: removed.name, at: new Date().toISOString() });
            if (root.BomStore) root.BomStore.saveMaster(cur);
            return removed;
          });
        });
      });
    });
  }

  function stampAuditRow(ctx, dataIdx, mat) {
    var sh = ctx.workbook.worksheets.getItem(MASTER_SHEET);
    var rowNum = 4 + dataIdx;
    sh.getRange('L' + rowNum + ':M' + rowNum).values = [[mat.lastAction || '', mat.lastModified || '']];
    sh.getRange('A3').values = [['Last action: ' + mat.lastAction + ' "' + mat.name + '" · ' + new Date().toLocaleString()]];
  }

  function readMaterialsInto(ctx) {
    var sh = ctx.workbook.worksheets.getItem(MASTER_SHEET);
    var rng = sh.getRange('A5:M304');
    rng.load('values');
    return ctx.sync().then(function () {
      var out = [];
      rng.values.forEach(function (row) {
        var m = rowToMat(row);
        if (m) out.push(m);
      });
      return out;
    });
  }

  // ============================================================
  // WORKBOOK STATUS
  // ============================================================

  function getWorkbookStatus() {
    return run(function (ctx) {
      var ws = ctx.workbook.worksheets.load('name');
      var prop = ctx.workbook.properties.custom.getItemOrNullObject('BomProjectList');
      prop.load('value');
      return ctx.sync().then(function () {
        var names = ws.items.map(function (s) { return s.name; });
        var bomSheets = names.filter(function (n) {
          return n !== MASTER_SHEET && n !== TEMPLATE_SHEET;
        });
        var hasBomBlank = names.indexOf(TEMPLATE_SHEET) >= 0;
        var hasMaster = names.indexOf(MASTER_SHEET) >= 0;
        var bomProjectList = prop.isNullObject ? null : prop.value;
        return finishStatus(bomSheets, hasBomBlank, hasMaster, bomProjectList);
      });
    });
  }

  function finishStatus(bomSheets, hasBomBlank, hasMaster, bomProjectList) {
    var activeProject = root.BomStore ? root.BomStore.getActiveProject() : null;
    return {
      bomCount: bomSheets.length,
      bomSheets: bomSheets,
      hasBomBlank: hasBomBlank,
      hasMaster: hasMaster,
      needsImport: !hasBomBlank || !hasMaster,
      activeProject: activeProject,
      bomProjectList: bomProjectList,
      isProjectOnly: !!activeProject || !!bomProjectList
    };
  }

  // ============================================================
  // REPAIR (per-sheet)
  // ============================================================

  function repairSheet(sheetName) {
    return run({ heavy: true }, function (ctx) {
      return recreateNamedRanges(ctx).then(function () {
        if (sheetName === MASTER_SHEET) {
          return reapplyMasterDataValidation(ctx);
        }
        return reapplyDataValidation(ctx, sheetName).then(function () {
          return injectFormulasIntoSheet(ctx, sheetName);
        });
      }).then(function () {
        return purgeVolatileNames(ctx);
      }).then(function () {
        return { repaired: true, sheet: sheetName };
      });
    });
  }

  function repairAll(sheetNames) {
    var arr = sheetNames.slice();
    var chain = Promise.resolve();
    arr.forEach(function (n) {
      chain = chain.then(function () { return repairSheet(n); });
    });
    return chain;
  }

  // ============================================================
  // PUBLIC API
  // ============================================================
  root.BomSheets = {
    BOM_TABLE: BOM_TABLE, PL_TABLE: PL_TABLE, MAT_TABLE: MAT_TABLE,
    MASTER_SHEET: MASTER_SHEET, TEMPLATE_SHEET: TEMPLATE_SHEET,
    NAMED_RANGES: NAMED_RANGES, STANDALONE_FORMULAS: STANDALONE_FORMULAS,
    ensureTemplate: ensureTemplate,
    importTemplate: importTemplate,
    importTemplateIntoWorkbook: importTemplateIntoWorkbook,
    addSheet: addSheet,
    listSheetNames: listSheetNames,
    validateSheetName: validateSheetName,
    isBomSheetName: isBomSheetName,
    injectFormulas: injectFormulas,
    injectFormulasIntoSheet: injectFormulasIntoSheet,
    bomFormulas: bomFormulas,
    plFormulas: plFormulas,
    recreateNamedRanges: recreateNamedRanges,
    purgeVolatileNames: purgeVolatileNames,
    reapplyDataValidation: reapplyDataValidation,
    reapplyMasterDataValidation: reapplyMasterDataValidation,
    readMaterials: readMaterials,
    snapshotDiff: snapshotDiff,
    writeMaterials: writeMaterials,
    writeMaterialsToMaster: writeMaterialsToMaster,
    addMaterial: addMaterial,
    updateMaterial: updateMaterial,
    removeMaterial: removeMaterial,
    getWorkbookStatus: getWorkbookStatus,
    repairSheet: repairSheet,
    repairAll: repairAll,
    _run: run,
    _clearBomAndPoInputs: clearBomAndPoInputs,
    _renameTablesOnSheet: renameTablesOnSheet
  };
})(typeof window !== 'undefined' ? window : this);

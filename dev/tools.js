/* tools.js - "Add BOM sheet", "Materials" pages, and workbook repair helpers for BOM Tools.
 * Runs inside Excel (Office.js). Nothing leaves the workbook.
 */
(function (root) {
  "use strict";

  var MASTER = "Master Unique Materials";
  var BLANK = "BOM Blank";
  var TITLE_PREFIX = "Bill of Materials for ";
  var UNITS = ["kg/m", "kg/m²", "kg/each"];
  var BOM_INPUT = ["Description", "Materials", "Length", "Width", "Thickness", "Qty", "Set", "Remarks"];
  var PL_INPUT = ["Stock", "PO Weight", "PO Qty", "PO Rate", "Remarks"];

  var HEAD = {
    material: "Material",
    category: "Category",
    unit: "Primary Unit",
    lin: "Linear Weight",
    area: "Area Weight",
    piece: "Piece Weight",
    sl: "Sheet Length",
    sw: "Sheet Width",
    remarks: "Remarks",
    lastAction: "Last Action",
    lastModified: "Last Modified"
  };
  var EDITABLE = ["category", "unit", "lin", "area", "piece", "sl", "sw", "remarks"];

  /* Workbook-level named ranges mapped to their Master table column key */
  var MASTER_NAMES = [
    { name: "Materials", key: "material" },
    { name: "LinWt",     key: "lin" },
    { name: "AreaWt",    key: "area" },
    { name: "PieceWt",   key: "piece" },
    { name: "WtUnit",    key: "unit" },
    { name: "SheetL",    key: "sl" },
    { name: "SheetW",    key: "sw" }
  ];

  function isBlank(v) { return v === "" || v === null || v === undefined; }
  function isFormula(f) { return typeof f === "string" && f.charAt(0) === "="; }
  function lc(s) { return String(s).trim().toLowerCase(); }
  function noop() {}

  /* Uses ExcelApi 1.9 delayForCellEdit so background add-in calls never interrupt active cell typing. */
  function runExcel(fn) {
    try {
      if (typeof Office !== "undefined" && Office.context && Office.context.requirements &&
          Office.context.requirements.isSetSupported("ExcelApi", "1.9")) {
        return Excel.run({ delayForCellEdit: true }, fn);
      }
    } catch (e) { /* fall through */ }
    return Excel.run(fn);
  }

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

  /* ---------------- pure helpers (unit-tested in node) ---------------- */
  function safeId(s) {
    return String(s).trim().replace(/[^A-Za-z0-9_]+/g, "_").replace(/^_+|_+$/g, "") || "Sheet";
  }

  function checkSheetName(name, existing) {
    var n = String(name || "").trim();
    if (!n) return "Type a name for the new sheet.";
    if (n.length > 31) return "Sheet names can be 31 characters at most.";
    if (/[:\\\/\?\*\[\]]/.test(n)) return "Sheet names cannot contain : \\ / ? * [ ]";
    if (/^'|'$/.test(n)) return "A sheet name cannot start or end with an apostrophe.";
    if (n.toLowerCase() === "history") return "\"History\" is reserved by Excel.";
    if (existing.some(function (e) { return lc(e) === lc(n); })) return "A sheet with that name already exists.";
    return "";
  }

  function uniqueName(base, taken) {
    var set = {};
    taken.forEach(function (t) { set[String(t).toLowerCase()] = 1; });
    var n = base, i = 2;
    while (set[n.toLowerCase()]) n = base + "_" + (i++);
    return n;
  }

  function num(v) {
    if (v === null || v === undefined || v === "") return null;
    var n = Number(String(v).replace(/,/g, ""));
    return isFinite(n) ? n : NaN;
  }
  function pos(v) { return typeof v === "number" && isFinite(v) && v > 0; }

  function formatSheetTimestamp(iso) {
    var d = iso ? new Date(iso) : new Date();
    if (isNaN(d.getTime())) d = new Date();
    var p = function (n) { return (n < 10 ? "0" : "") + n; };
    return d.getFullYear() + "-" + p(d.getMonth() + 1) + "-" + p(d.getDate()) + " " +
      p(d.getHours()) + ":" + p(d.getMinutes()) + ":" + p(d.getSeconds());
  }

  function normalizeActionType(t) {
    var s = lc(t || "");
    if (s === "add" || s === "added") return "added";
    if (s === "edit" || s === "edited" || s === "mod" || s === "modified" || s === "updated") return "modified";
    if (s === "remove" || s === "removed" || s === "deleted") return "removed";
    return "";
  }

  function actionDisplay(t) {
    var k = normalizeActionType(t);
    if (k === "added") return "Added";
    if (k === "modified") return "Modified";
    if (k === "removed") return "Removed";
    return "";
  }

  var PROJECT_PROP = "BomProjectList";

  function parseProjectMeta(val) {
    var empty = { isProject: false, active: false, projectName: "", name: "", created: "" };
    if (!val) return empty;
    var s = String(val).trim();
    if (!s) return empty;
    if (s.charAt(0) === "{") {
      try {
        var obj = JSON.parse(s);
        if (obj && (obj.scope === "project" || obj.name)) {
          var nm = String(obj.name || "Project Custom Materials").trim() || "Project Custom Materials";
          return {
            isProject: true,
            active: true,
            projectName: nm,
            name: nm,
            created: String(obj.created || "")
          };
        }
      } catch (e) { /* ignore malformed metadata */ }
      return empty;
    }
    return { isProject: true, active: true, projectName: s, name: s, created: "" };
  }

  function serializeProjectMeta(projectName) {
    var cleanName = String(projectName || "").trim() || "Project Custom Materials";
    return JSON.stringify({
      scope: "project",
      name: cleanName,
      created: new Date().toISOString()
    });
  }

  function normalizeMaterial(raw) {
    var r = {
      material: String(raw.material || "").trim(),
      category: String(raw.category || "").trim(),
      unit: String(raw.unit || "").trim(),
      remarks: String(raw.remarks || "").trim(),
      lin: num(raw.lin), area: num(raw.area), piece: num(raw.piece), sl: num(raw.sl), sw: num(raw.sw),
      lastAction: normalizeActionType(raw.lastAction || ""),
      lastModified: raw.lastModified ? String(raw.lastModified).trim() : ""
    };
    // keep only the fields that belong to the chosen unit (the master list never mixes them)
    if (r.unit !== "kg/m") r.lin = null;
    if (r.unit !== "kg/m²") { r.area = null; r.sl = null; r.sw = null; }
    if (r.unit !== "kg/each") r.piece = null;
    return r;
  }

  function getMaterialValidationStatus(raw) {
    var r = normalizeMaterial(raw || {});
    var missing = [];
    if (!r.material) missing.push("Material Name");
    if (UNITS.indexOf(r.unit) < 0) {
      missing.push("Primary Unit");
    } else if (r.unit === "kg/m") {
      if (!pos(r.lin)) missing.push("Linear Weight");
    } else if (r.unit === "kg/each") {
      if (!pos(r.piece)) missing.push("Piece Weight");
    } else if (r.unit === "kg/m²") {
      if (!pos(r.area)) missing.push("Area Weight");
      if (!pos(r.sl) || !pos(r.sw)) missing.push("Sheet Size");
    }
    return { valid: missing.length === 0, missing: missing };
  }

  function validateMaterial(r, existingNames, mode) {
    var e = [];
    if (!r.material) e.push("Material name is required.");
    else if (r.material.charAt(0) === "=") e.push("Material name cannot start with \"=\".");
    else if (mode === "add" && existingNames.some(function (n) { return lc(n) === lc(r.material); }))
      e.push("\"" + r.material + "\" already exists in the master list.");
    if (UNITS.indexOf(r.unit) < 0) e.push("Pick a primary unit.");
    else if (r.unit === "kg/m" && !pos(r.lin)) e.push("Linear weight (kg/m) must be a number above 0.");
    else if (r.unit === "kg/each" && !pos(r.piece)) e.push("Piece weight (kg/each) must be a number above 0.");
    else if (r.unit === "kg/m²") {
      if (!pos(r.area)) e.push("Area weight (kg/m²) must be a number above 0.");
      if (!pos(r.sl) || !pos(r.sw)) e.push("Sheet length and width (mm) are needed for plates and sheets.");
    }
    return e;
  }

  /* ---------------- Excel helpers ---------------- */
  function firstTable(items, prefix) {
    for (var i = 0; i < items.length; i++) if (items[i].name.indexOf(prefix) === 0) return items[i];
    return null;
  }

  function replaceTableRef(formula, oldName, newName) {
    if (!isFormula(formula) || !oldName || oldName === newName) return formula;
    var esc = oldName.replace(/[.*+?^${}()|[\]\\]/g, "\\$&");
    return formula.replace(new RegExp("\\b" + esc + "\\[", "gi"), newName + "[");
  }

  function canonicalM4(bomName) {
    return '=IFERROR(LOOKUP(2,1/(((' + bomName + '[Description]<>"")+(' + bomName + '[Materials]<>"")+(' + bomName + '[Length]<>"")+(' + bomName + '[Qty]<>""))>0),ROW(' + bomName + '[Description])),5)';
  }
  function canonicalAB4(plName) {
    return '=COUNT(' + plName + '[Mat Row])';
  }
  function canonicalO2() {
    return '=SUBSTITUTE($A$1,"Bill of Materials","Remaining Purchase List")&IF($A$2<>""," – "&$A$2,"")';
  }
  function canonicalAD2(bomName, plName) {
    return '=IF($M$4=5,"✔ Purchase list covers every BOM material",LET(miss,IFERROR(INDEX(' + bomName + '[Materials],MATCH(1,INDEX((' + bomName + '[Materials]<>"")*(COUNTIF(' + plName + '[Materials],' + bomName + '[Materials])=0),0),0)),""),IF(miss<>"","⚠ Not on purchase list (not in Master, or list full): "&miss,IF(ABS(SUMIF(' + plName + '[Mat Row],">0",' + plName + '[Consumable Wt. kg])-SUMIF(' + bomName + '[Mat Row],">0",' + bomName + '[Total Weight (kg)]))>0.01,"⚠ Purchase list total does not match BOM total – check material names","✔ Purchase list covers every BOM material"))))';
  }
  function canonicalPoWeightFormula(rowNum) {
    var prev = rowNum - 1;
    return '=IF(ROW()=$AB$4+6,IF(COUNT(W$5:W' + prev + ')=0,"",SUM(W$5:W' + prev + ')),IF(ROW()=$AB$4+8,"Production",""))';
  }
  function canonicalTotalWtFormula(bomName, rowNum) {
    var prev = rowNum - 1;
    return '=IF(ROW()=$M$4+1,SUM(J$5:J' + prev + '),IF(' + bomName + '[[#This Row],[Mat Row]]="","",IF(INDEX(WtUnit,' + bomName + '[[#This Row],[Mat Row]])="kg/m",' + bomName + '[[#This Row],[Qty]]*IF(' + bomName + '[[#This Row],[Set]]="",1,' + bomName + '[[#This Row],[Set]])*' + bomName + '[[#This Row],[Length]]/1000*INDEX(LinWt,' + bomName + '[[#This Row],[Mat Row]]),IF(INDEX(WtUnit,' + bomName + '[[#This Row],[Mat Row]])="kg/m²",' + bomName + '[[#This Row],[Qty]]*IF(' + bomName + '[[#This Row],[Set]]="",1,' + bomName + '[[#This Row],[Set]])*IF(ISNUMBER(' + bomName + '[[#This Row],[Length]]),IF(ISNUMBER(' + bomName + '[[#This Row],[Width]]),' + bomName + '[[#This Row],[Length]]*' + bomName + '[[#This Row],[Width]]/10^6,' + bomName + '[[#This Row],[Length]]/10^6),0)*INDEX(AreaWt,' + bomName + '[[#This Row],[Mat Row]]),' + bomName + '[[#This Row],[Qty]]*IF(' + bomName + '[[#This Row],[Set]]="",1,' + bomName + '[[#This Row],[Set]])*INDEX(PieceWt,' + bomName + '[[#This Row],[Mat Row]])))))';
  }
  function canonicalPlQtyFormula(bomName, plName, specEnd) {
    if (root.BomConvert && typeof root.BomConvert.livePlQtyFormula === "function") {
      return root.BomConvert.livePlQtyFormula(bomName, plName, specEnd);
    }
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

  /* ---------------- Master table & Named Ranges + Validation ---------------- */
  async function openMaster(context) {
    var ws = context.workbook.worksheets.getItemOrNullObject(MASTER);
    await context.sync();
    if (ws.isNullObject) throw new Error("Sheet \"" + MASTER + "\" not found. Open the automated template or project workbook (not a converted one).");
    var t = ws.tables.getItemOrNullObject("tblMat");
    await context.sync();
    if (t.isNullObject) {
      ws.tables.load("items/name");
      await context.sync();
      if (ws.tables.items.length === 1) {
        t = ws.tables.items[0];
        try { t.name = "tblMat"; await context.sync(); } catch (e) { /* keep existing name */ }
      } else {
        throw new Error("Table \"tblMat\" not found on the Master sheet.");
      }
    }
    t.load("name");
    var hdr = t.getHeaderRowRange().load("values");
    await context.sync();
    var headers = hdr.values[0].map(function (s) { return String(s).trim(); });
    var idx = {};
    Object.keys(HEAD).forEach(function (k) {
      idx[k] = headers.findIndex(function (h) { return h.indexOf(HEAD[k]) === 0; });
    });
    ["material", "unit", "lin", "area", "piece", "sl", "sw"].forEach(function (k) {
      if (idx[k] < 0) throw new Error("Master table has no column starting with \"" + HEAD[k] + "\".");
    });
    return { ws: ws, t: t, tableName: t.name, headers: headers, idx: idx, ncols: headers.length };
  }

  function rowToObj(r, i, idx) {
    var g = function (k) { return idx[k] >= 0 ? r[idx[k]] : ""; };
    return {
      row: i,
      material: String(g("material")),
      category: String(g("category")),
      unit: String(g("unit")),
      lin: g("lin"),
      area: g("area"),
      piece: g("piece"),
      sl: g("sl"),
      sw: g("sw"),
      remarks: String(g("remarks")),
      lastAction: normalizeActionType(g("lastAction")),
      lastModified: String(g("lastModified") || "").trim()
    };
  }

  /* Ensures "Last Action" and "Last Modified" audit columns exist at the right of tblMat without affecting any named range. */
  async function ensureAuditColumns(context, m) {
    var needAction = m.idx.lastAction < 0;
    var needMod = m.idx.lastModified < 0;
    if (!needAction && !needMod) return m;
    try {
      if (needAction) m.t.columns.add(null, null, HEAD.lastAction);
      if (needMod) m.t.columns.add(null, null, HEAD.lastModified);
      await context.sync();
      var hdr = m.t.getHeaderRowRange().load("values");
      await context.sync();
      m.headers = hdr.values[0].map(function (s) { return String(s).trim(); });
      Object.keys(HEAD).forEach(function (k) {
        m.idx[k] = m.headers.findIndex(function (h) { return h.indexOf(HEAD[k]) === 0; });
      });
      m.ncols = m.headers.length;
      try {
        if (m.idx.lastAction >= 0) m.t.columns.getItem(m.headers[m.idx.lastAction]).getRange().format.columnWidth = 90;
        if (m.idx.lastModified >= 0) m.t.columns.getItem(m.headers[m.idx.lastModified]).getRange().format.columnWidth = 135;
        await context.sync();
      } catch (eW) { /* ignore column width errors */ }
    } catch (e) { /* non-fatal if sheet is protected */ }
    return m;
  }

  function buildBannerSummary(entries, stampText) {
    if (!entries || !entries.length) return "";
    if (entries.length === 1) {
      var e = entries[0];
      return "Last change: " + (actionDisplay(e.type) || "Modified") + " \"" + e.material + "\" · " + stampText;
    }
    var counts = { added: 0, modified: 0, removed: 0 };
    entries.forEach(function (e) {
      var k = normalizeActionType(e.type) || "modified";
      if (counts[k] !== undefined) counts[k]++;
    });
    var parts = [];
    if (counts.added) parts.push(counts.added + " added");
    if (counts.modified) parts.push(counts.modified + " modified");
    if (counts.removed) parts.push(counts.removed + " removed");
    var names = entries.slice(0, 3).map(function (e) { return e.material; }).join(", ");
    if (entries.length > 3) names += " +" + (entries.length - 3) + " more";
    return "Last change: " + parts.join(", ") + " (" + names + ") · " + stampText;
  }

  async function writeMasterBanner(context, ws, entries, timeIso) {
    var stamp = formatSheetTimestamp(timeIso);
    var text = buildBannerSummary(entries, stamp);
    if (!text) return;
    try {
      var cell = ws.getRange("A3");
      cell.values = [[text]];
      cell.format.font.size = 9;
      cell.format.font.italic = true;
      cell.format.font.color = "#4B5563";
      await context.sync();
    } catch (e) { /* non-fatal */ }
  }

  /* ---------------- Project-Only / One-Time Material Mode (Workbook Custom Property + A2 visual banner) ---------------- */
  async function readWorkbookProjectProp(context) {
    try {
      var item = context.workbook.properties.custom.getItemOrNullObject(PROJECT_PROP);
      item.load("value");
      await context.sync();
      if (!item.isNullObject && item.value) {
        return parseProjectMeta(item.value);
      }
    } catch (e) { /* ignore on hosts without custom properties */ }
    return { isProject: false, active: false, projectName: "", name: "", created: "" };
  }

  async function writeWorkbookProjectProp(context, projectNameOrNull) {
    try {
      var props = context.workbook.properties.custom;
      if (projectNameOrNull) {
        var payload = serializeProjectMeta(projectNameOrNull);
        // CustomPropertyCollection.add creates or updates reliably across Excel Desktop & Web (keep <=255 chars)
        if (payload.length > 250) payload = String(projectNameOrNull).trim().slice(0, 240);
        props.add(PROJECT_PROP, payload);
        await context.sync();
      } else {
        var item = props.getItemOrNullObject(PROJECT_PROP);
        item.load("key");
        await context.sync();
        if (!item.isNullObject) {
          item.delete();
          await context.sync();
        }
      }
    } catch (e) { /* non-fatal on older hosts */ }
  }

  async function readMasterMode(context, ws) {
    var fromProp = await readWorkbookProjectProp(context);
    if (fromProp.isProject) return fromProp;
    if (!ws) return fromProp;
    try {
      var z1 = ws.getRange("Z1").load("values");
      await context.sync();
      var fromZ1 = parseProjectMeta(z1.values[0][0]);
      if (fromZ1.isProject) {
        // Silently migrate v1.9 Z1 flag into workbook custom property so it survives Flattening
        await writeWorkbookProjectProp(context, fromZ1.projectName);
      }
      return fromZ1;
    } catch (e) {
      return { isProject: false, active: false, projectName: "", name: "", created: "" };
    }
  }

  /* Writes/clears visual banner on Master!A2 (leaving A3 exclusively for Last change audit banner) + Z1 mirror. */
  async function writeProjectBanner(context, ws, projectNameOrNull) {
    if (!ws) return;
    var z1 = ws.getRange("Z1");
    var a2 = ws.getRange("A2");
    if (projectNameOrNull) {
      var cleanName = String(projectNameOrNull).trim() || "Project Custom Materials";
      z1.values = [[serializeProjectMeta(cleanName)]];
      try { ws.getRange("Z:Z").columnHidden = true; } catch (e) { /* ignore */ }
      a2.values = [["PROJECT-ONLY MATERIALS: " + cleanName + " (Isolated — changes auto-save separately and do not modify Global Master)"]];
      try {
        a2.format.font.size = 10;
        a2.format.font.bold = true;
        a2.format.font.italic = true;
        a2.format.font.color = "#3730A3";
      } catch (e) { /* ignore */ }
    } else {
      z1.values = [[""]];
      a2.values = [[""]];
      try {
        a2.format.font.bold = false;
        a2.format.font.italic = false;
        a2.format.font.color = "#4B5563";
      } catch (e) { /* ignore */ }
    }
    await context.sync();
  }

  async function writeMasterMode(context, ws, projectNameOrNull) {
    var cleanName = projectNameOrNull ? (String(projectNameOrNull).trim() || "Project Custom Materials") : "";
    await writeWorkbookProjectProp(context, cleanName || null);
    if (ws) await writeProjectBanner(context, ws, cleanName || null);
    return {
      isProject: !!cleanName,
      active: !!cleanName,
      projectName: cleanName,
      name: cleanName
    };
  }

  async function getMasterMode() {
    var out = { isProject: false, active: false, projectName: "", name: "", created: "" };
    try {
      await runExcel(async function (context) {
        var ws = context.workbook.worksheets.getItemOrNullObject(MASTER);
        await context.sync();
        out = await readMasterMode(context, ws.isNullObject ? null : ws);
      });
    } catch (e) { /* ignore */ }
    return out;
  }

  async function setProjectMaterialMode(projectName) {
    var cleanName = String(projectName || "").trim() || "Project Custom Materials";
    var out = { isProject: true, active: true, projectName: cleanName, name: cleanName };
    await runExcel(async function (context) {
      var ws = context.workbook.worksheets.getItemOrNullObject(MASTER);
      await context.sync();
      out = await writeMasterMode(context, ws.isNullObject ? null : ws, cleanName);
    });
    return out;
  }

  async function exitProjectMaterialMode() {
    var out = { isProject: false, active: false, projectName: "", name: "" };
    await runExcel(async function (context) {
      var ws = context.workbook.worksheets.getItemOrNullObject(MASTER);
      await context.sync();
      out = await writeMasterMode(context, ws.isNullObject ? null : ws, null);
    });
    return out;
  }

  /* Converts this workbook's Master Unique Materials sheet into an isolated one-time Project Material list.
   * opts.source:
   *   "clone"    = copy all materials from current Master list
   *   "pick"     = keep only hand-picked materials in opts.keepNames (array of names)
   *   "usedOnly" = keep only materials currently used in this workbook's BOM sheets
   *   "blank"    = clear table to 1 blank row for purely custom project items
   */
  async function createProjectMaterialList(opts, log) {
    opts = opts || {};
    log = log || noop;
    var projectName = String(opts.projectName || "").trim() || "Project Custom Materials";
    var source = opts.source || "clone";
    var remaining = 0;

    await runExcel(async function (context) {
      var wb = context.workbook;
      var m = await openMaster(context);

      if (source === "blank") {
        log("Clearing table for a blank one-time project material list ...");
        var bodyB = m.t.getDataBodyRange().load("rowCount");
        await context.sync();
        for (var i = bodyB.rowCount - 1; i >= 1; i--) {
          m.t.rows.getItemAt(i).delete();
        }
        await context.sync();
        var single = m.t.getDataBodyRange().getRow(0);
        Object.keys(HEAD).forEach(function (k) {
          if (m.idx[k] >= 0) single.getCell(0, m.idx[k]).values = [[""]];
        });
        await context.sync();
        remaining = 0;
      } else if (source === "pick") {
        var keepArr = Array.isArray(opts.keepNames) ? opts.keepNames : [];
        var keepSet = {};
        keepArr.forEach(function (nm) { var k = lc(nm); if (k) keepSet[k] = true; });
        if (!Object.keys(keepSet).length) {
          throw new Error("Tick at least one material to include in the project list.");
        }
        log("Keeping " + Object.keys(keepSet).length + " selected material(s) for this project ...");
        var bodyP = m.t.getDataBodyRange().load(["values", "rowCount"]);
        await context.sync();
        var delP = [];
        var keptP = 0;
        bodyP.values.forEach(function (row, idx) {
          var nm = lc(row[m.idx.material] || "");
          if (nm && keepSet[nm]) keptP++;
          else delP.push(idx);
        });
        if (!keptP) {
          throw new Error("None of the selected materials were found in the Master table.");
        }
        for (var dp = delP.length - 1; dp >= 0; dp--) {
          m.t.rows.getItemAt(delP[dp]).delete();
        }
        if (delP.length) await context.sync();
        remaining = keptP;
      } else if (source === "usedOnly") {
        log("Scanning BOM sheets for materials currently in use ...");
        wb.worksheets.load("items/name");
        await context.sync();
        var sheets = wb.worksheets.items;
        sheets.forEach(function (ws) { ws.tables.load("items/name"); });
        await context.sync();
        var bomSheets = sheets.filter(function (ws) { return ws.name !== BLANK && !!firstTable(ws.tables.items, "bom_"); });
        var cRanges = bomSheets.map(function (ws) { return ws.getRange("C6:C305").load("values"); });
        var bodyU = m.t.getDataBodyRange().load(["values", "rowCount"]);
        await context.sync();

        var usedSet = {};
        cRanges.forEach(function (rng) {
          rng.values.forEach(function (r) {
            var v = lc(r[0] || "");
            if (v) usedSet[v] = true;
          });
        });

        var toDelete = [];
        bodyU.values.forEach(function (row, idx) {
          var nm = lc(row[m.idx.material] || "");
          if (!nm || !usedSet[nm]) toDelete.push(idx);
        });

        if (toDelete.length >= bodyU.rowCount) {
          for (var j = bodyU.rowCount - 1; j >= 1; j--) m.t.rows.getItemAt(j).delete();
          await context.sync();
          var r0 = m.t.getDataBodyRange().getRow(0);
          Object.keys(HEAD).forEach(function (k) {
            if (m.idx[k] >= 0) r0.getCell(0, m.idx[k]).values = [[""]];
          });
          await context.sync();
          remaining = 0;
        } else {
          for (var d = toDelete.length - 1; d >= 0; d--) {
            m.t.rows.getItemAt(toDelete[d]).delete();
          }
          await context.sync();
          remaining = bodyU.rowCount - toDelete.length;
        }
      } else {
        // "clone": keep existing materials as starting point
        var bodyC = m.t.getDataBodyRange().load("values");
        await context.sync();
        remaining = bodyC.values.filter(function (row) { return String(row[m.idx.material] || "").trim() !== ""; }).length;
      }

      await writeMasterMode(context, m.ws, projectName);
      var matInfo = await ensureMasterNames(context, wb, noop);
      await refreshAllBomDropdownsIfRangeBased(context, wb, matInfo);
      wb.application.calculate(Excel.CalculationType.full);
      await context.sync();
    });

    log("Created Project-Only list \"" + projectName + "\" (" + remaining + " material(s)). Global Master list will stay untouched.");
    return { projectName: projectName, remainingCount: remaining };
  }

  /* Stamps Last Action & Last Modified onto matching rows of tblMat + updates row 3 summary on Master Unique Materials. */
  async function stampMasterChanges(entries, timeIso) {
    if (!entries || !entries.length) return;
    var stamp = formatSheetTimestamp(timeIso);
    await runExcel(async function (context) {
      var m = await openMaster(context);
      var rowEntries = entries.filter(function (e) { return normalizeActionType(e.type) !== "removed" && e.material; });
      if (rowEntries.length) {
        await ensureAuditColumns(context, m);
        if (m.idx.lastAction >= 0 || m.idx.lastModified >= 0) {
          var body = m.t.getDataBodyRange().load("values");
          await context.sync();
          var rowMap = {};
          body.values.forEach(function (row, i) {
            var n = lc(row[m.idx.material] || "");
            if (n && rowMap[n] === undefined) rowMap[n] = i;
          });
          var touched = false;
          rowEntries.forEach(function (e) {
            var at = rowMap[lc(e.material)];
            if (at === undefined) return;
            var rStamp = e.time ? formatSheetTimestamp(e.time) : stamp;
            if (m.idx.lastAction >= 0) body.getCell(at, m.idx.lastAction).values = [[actionDisplay(e.type) || "Modified"]];
            if (m.idx.lastModified >= 0) body.getCell(at, m.idx.lastModified).values = [[rStamp]];
            touched = true;
          });
          if (touched) await context.sync();
        }
      }
      await writeMasterBanner(context, m.ws, entries, timeIso);
    });
  }

  /* Ensures all 7 workbook-level named ranges point cleanly to tblMat columns (no #REF!, no sheet-level shadows),
   * and ensures the Primary Unit dropdown on the Master sheet is intact.
   * Uses structured table references first, falling back to exact Range objects on Excel builds that reject structured refs in names.add.
   */
  async function ensureMasterNames(context, wb, log) {
    log = log || noop;
    var m = await openMaster(context);
    var nameSet = {};
    MASTER_NAMES.forEach(function (d) { nameSet[d.name.toLowerCase()] = true; });

    // 1. Delete any worksheet-scoped shadow names that insertWorksheetsFromBase64 may have created
    wb.worksheets.load("items/name");
    await context.sync();
    wb.worksheets.items.forEach(function (ws) { ws.names.load("items/name"); });
    await context.sync();
    var removedShadow = false;
    wb.worksheets.items.forEach(function (ws) {
      ws.names.items.forEach(function (nm) {
        if (nameSet[nm.name.toLowerCase()]) { nm.delete(); removedShadow = true; }
      });
    });
    if (removedShadow) await context.sync();

    // 2. Load current column body ranges and addresses from tblMat
    var colRanges = {};
    MASTER_NAMES.forEach(function (d) {
      var colHeader = m.headers[m.idx[d.key]];
      var rg = m.t.columns.getItem(colHeader).getDataBodyRange();
      rg.load(["address", "rowCount"]);
      colRanges[d.name] = { header: colHeader, range: rg };
    });
    wb.names.load("items/name,items/formula");
    await context.sync();

    var existing = {};
    wb.names.items.forEach(function (nm) { existing[nm.name.toLowerCase()] = nm; });

    // 3. Verify or recreate each of the 7 workbook-level named ranges (batched for speed)
    var usedRangeFallback = false;
    var toCreate = [];
    var deletedAny = false;
    for (var i = 0; i < MASTER_NAMES.length; i++) {
      var def = MASTER_NAMES[i];
      var info = colRanges[def.name];
      var structFormula = "=" + m.tableName + "[" + info.header + "]";
      var cur = existing[def.name.toLowerCase()];

      var needsCreate = true;
      if (cur) {
        var curF = String(cur.formula || "");
        var isBroken = !curF || curF.indexOf("#REF!") >= 0 || curF.indexOf("#NAME?") >= 0 || /\[\d+\]/.test(curF);
        var matchesStruct = lc(curF) === lc(structFormula);
        var matchesAddr = !isBroken && curF.indexOf("!") >= 0 && curF.replace(/\$/g, "").toLowerCase().indexOf(info.range.address.replace(/\$/g, "").toLowerCase()) >= 0;
        if (!isBroken && (matchesStruct || matchesAddr)) {
          needsCreate = false;
        } else {
          try { cur.delete(); deletedAny = true; } catch (e) { /* ignore */ }
        }
      }
      if (needsCreate) toCreate.push({ def: def, info: info, structFormula: structFormula });
    }
    if (deletedAny) {
      try { await context.sync(); } catch (e) { /* ignore */ }
    }

    if (toCreate.length) {
      var batchOk = false;
      try {
        toCreate.forEach(function (item) { wb.names.add(item.def.name, item.structFormula); });
        await context.sync();
        batchOk = true;
      } catch (eBatch) {
        batchOk = false;
      }

      if (batchOk) {
        // Verify none of the batch-added names became #REF! in a single sync
        try {
          var checks = toCreate.map(function (item) {
            return { item: item, nm: wb.names.getItem(item.def.name).load("formula") };
          });
          await context.sync();
          var bad = checks.filter(function (c) { return String(c.nm.formula || "").indexOf("#REF!") >= 0; });
          if (bad.length) {
            bad.forEach(function (c) { c.nm.delete(); });
            await context.sync();
            bad.forEach(function (c) { wb.names.add(c.item.def.name, c.item.info.range); });
            await context.sync();
            usedRangeFallback = true;
          }
        } catch (eChk) { /* ignore */ }
      } else {
        // Per-name fallback for Excel builds that reject structured refs in wb.names.add()
        for (var j = 0; j < toCreate.length; j++) {
          var it = toCreate[j];
          try {
            wb.names.add(it.def.name, it.info.range);
            await context.sync();
            usedRangeFallback = true;
          } catch (e2) {
            log("WARNING: could not create named range " + it.def.name + " (" + (e2.message || e2) + ").");
          }
        }
      }
    }

    // 4. Ensure Primary Unit dropdown validation on Master Unique Materials (clamped to C5:C300+)
    var matRows = colRanges.Materials.range.rowCount || 55;
    var dvEnd = Math.max(300, 4 + matRows + 20);
    try {
      var unitDv = m.ws.getRange("C5:C" + dvEnd).dataValidation;
      unitDv.clear();
      unitDv.rule = {
        list: {
          inCellDropDown: true,
          source: "kg/m,kg/m²,kg/each"
        }
      };
      unitDv.ignoreBlanks = true;
      unitDv.prompt = {
        showPrompt: true,
        title: "Primary Unit",
        message: "kg/m = by length, kg/m² = by area, kg/each = per piece"
      };
      unitDv.errorAlert = {
        showAlert: true,
        style: Excel.DataValidationAlertStyle.stop,
        title: "Pick a unit",
        message: "Choose kg/m, kg/m² or kg/each."
      };
      await context.sync();
    } catch (e) { /* non-fatal on older hosts */ }

    // 5. Clamp any legacy 2000-row Conditional Formatting bloat on Master Unique Materials down to row 300+
    try {
      var mProbe = m.ws.getRange("C" + (dvEnd + 1) + ":F" + (dvEnd + 1));
      mProbe.conditionalFormats.load("items/id");
      await context.sync();
      if (mProbe.conditionalFormats.items.length > 0) {
        m.ws.getRange().conditionalFormats.clearAll();
        var addMasterCf = function (addr, formula) {
          var cf = m.ws.getRange(addr).conditionalFormats.add("Custom");
          cf.custom.rule.formula = formula;
          cf.custom.format.font.color = "#9C0006";
          cf.custom.format.fill.color = "#FFC7CE";
          cf.stopIfTrue = false;
        };
        addMasterCf("C5:C" + dvEnd, '=AND($A5<>"",$C5="")');
        addMasterCf("D5:D" + dvEnd, '=AND($C5="kg/m",$D5="")');
        addMasterCf("E5:E" + dvEnd, '=AND($C5="kg/m²",$E5="")');
        addMasterCf("F5:F" + dvEnd, '=AND($C5="kg/each",$F5="")');
        await context.sync();
      }
    } catch (eCfM) { /* non-fatal */ }

    return {
      master: m,
      matRangeAddress: colRanges.Materials.range.address,
      usedRangeFallback: usedRangeFallback
    };
  }

  /* Explicitly sets the Materials dropdown strictly on the BOM table's Materials column body (falling back to C6:C305)
   * and clears any legacy C<endRow+1>:C2000 validation bloat. */
  async function applyBomDataValidation(context, ws, matInfo, log, maxRow, bomT) {
    log = log || noop;
    var endRow = Math.max(305, Number(maxRow) || 305);
    var target = null;
    if (bomT) {
      try {
        target = bomT.columns.getItem("Materials").getDataBodyRange();
      } catch (eCol) { target = null; }
    }
    if (!target) target = ws.getRange("C6:C" + endRow);

    var alertCfg = {
      showAlert: true,
      style: Excel.DataValidationAlertStyle.stop,
      title: "Not in the materials list",
      message: "Pick a material from the dropdown (or add it to the Master Unique Materials sheet first)."
    };

    try {
      if (endRow < 2000) {
        try { ws.getRange("C" + (endRow + 1) + ":C2000").dataValidation.clear(); } catch (eClr) { /* ignore */ }
      }
      target.dataValidation.clear();
      target.dataValidation.rule = {
        list: {
          inCellDropDown: true,
          source: "=Materials"
        }
      };
      target.dataValidation.ignoreBlanks = true;
      target.dataValidation.prompt = { showPrompt: false, title: "", message: "" };
      target.dataValidation.errorAlert = alertCfg;
      await context.sync();
      return;
    } catch (e1) {
      // Fallback: bind directly to the Master Unique Materials A1 range address
      try {
        var fallbackTarget = ws.getRange("C6:C" + endRow);
        fallbackTarget.dataValidation.clear();
        fallbackTarget.dataValidation.rule = {
          list: {
            inCellDropDown: true,
            source: "=" + matInfo.matRangeAddress
          }
        };
        fallbackTarget.dataValidation.ignoreBlanks = true;
        fallbackTarget.dataValidation.prompt = { showPrompt: false, title: "", message: "" };
        fallbackTarget.dataValidation.errorAlert = alertCfg;
        await context.sync();
      } catch (e2) {
        log("WARNING: could not set Materials dropdown on " + ws.name + " (" + (e2.message || e2) + ").");
      }
    }
  }

  /* Removes dynamic/volatile _xlnm.Print_Area (OFFSET / INDEX) and _xlnm.Print_Titles from live BOM sheets
   * so Excel never recalculates dynamic print pagination on every keystroke/cell repaint. */
  async function removeDynamicPrintArea(context, ws) {
    try {
      ws.names.load("items/name,items/formula");
      await context.sync();
      var removed = false;
      ws.names.items.forEach(function (nm) {
        var n = lc(nm.name || "");
        if (n === "_xlnm.print_area" || n === "print_area" || n === "_xlnm.print_titles" || n === "print_titles") {
          try { nm.delete(); removed = true; } catch (eDel) { /* ignore */ }
        }
      });
      if (removed) await context.sync();
    } catch (e) { /* non-fatal on hosts without sheet-scoped names */ }
  }

  /* Tightens legacy 2,000-row Conditional Formatting rules, restores missing CF if wiped, removes cross-sheet
   * INDEX(WtUnit,...) CF lookups, and consolidates the 13 ROW() border CF rules down to 4 clean rules safely. */
  async function trimBloatedBomCf(context, ws, tableEnd) {
    try {
      var probe = tableEnd < 2000 ? ws.getRange("A" + (tableEnd + 1) + ":L" + (tableEnd + 1)) : null;
      if (probe) probe.conditionalFormats.load("items/id");
      var d6Cf = ws.getRange("D6:D6").conditionalFormats;
      d6Cf.load("items/type");
      var bomCf = ws.getRange("A6:L" + tableEnd).conditionalFormats;
      bomCf.load("items/id");
      var allCf = ws.getRange().conditionalFormats;
      allCf.load("items/id");
      await context.sync();

      var hasBloat = !!(probe && probe.conditionalFormats.items.length > 0);
      var hasManyRowRules = bomCf.items.length > 10;
      var hasMissingCf = bomCf.items.length < 7;
      var hasCrossSheet = false;
      if (d6Cf.items.length) {
        var customRules = d6Cf.items.filter(function (it) { return it.type === "Custom"; });
        if (customRules.length) {
          customRules.forEach(function (it) { it.custom.rule.load("formula"); });
          await context.sync();
          hasCrossSheet = customRules.some(function (it) {
            return String((it.custom && it.custom.rule && it.custom.rule.formula) || "").toUpperCase().indexOf("INDEX(WTUNIT") >= 0;
          });
        }
      }

      if (!hasBloat && !hasCrossSheet && !hasManyRowRules && !hasMissingCf) return;

      var oldItems = (allCf && allCf.items) ? allCf.items.slice() : [];
      var borderRules = [];

      // Step 1: Add the 11 lean rules FIRST (never clear existing CF before new rules succeed!)
      var cfSec = ws.getRange("A6:L" + tableEnd).conditionalFormats.add("Custom");
      cfSec.custom.rule.formula = '=AND($C6="",$B6<>"")';
      cfSec.custom.format.font.bold = true;
      cfSec.stopIfTrue = false;

      var cfUnk = ws.getRange("C6:C" + tableEnd).conditionalFormats.add("Custom");
      cfUnk.custom.rule.formula = '=AND($C6<>"",$M6="")';
      cfUnk.custom.format.font.color = "#9C0006";
      cfUnk.custom.format.fill.color = "#FFC7CE";
      cfUnk.stopIfTrue = false;

      var cfAdOk = ws.getRange("AD2").conditionalFormats.add("Custom");
      cfAdOk.custom.rule.formula = '=LEFT($AD$2,1)="✔"';
      cfAdOk.custom.format.font.bold = true;
      cfAdOk.custom.format.font.color = "#006100";
      cfAdOk.stopIfTrue = false;

      var cfAdWarn = ws.getRange("AD2").conditionalFormats.add("Custom");
      cfAdWarn.custom.rule.formula = '=LEFT($AD$2,1)="⚠"';
      cfAdWarn.custom.format.font.bold = true;
      cfAdWarn.custom.format.font.color = "#C00000";
      cfAdWarn.stopIfTrue = false;

      var addReqCf = function (addr, formula) {
        var cf = ws.getRange(addr).conditionalFormats.add("Custom");
        cf.custom.rule.formula = formula;
        cf.custom.format.font.color = "#9C0006";
        cf.custom.format.fill.color = "#FFC7CE";
        cf.stopIfTrue = false;
        borderRules.push(cf);
      };
      // Pure same-sheet checks (zero cross-sheet INDEX(WtUnit,...) lookups!)
      addReqCf("D6:D" + tableEnd, '=AND(ISNUMBER($M6),$D6="",OR(ISNUMBER($I6),AND($I6="",$G6<>"",$J6=0)))');
      addReqCf("E6:E" + tableEnd, '=AND(ISNUMBER($M6),$I6="",$E6="",$G6<>"",$J6=0)');
      addReqCf("G6:G" + tableEnd, '=AND(ISNUMBER($M6),$G6="")');

      var addBorderCf = function (addr, formula, bold) {
        var cf = ws.getRange(addr).conditionalFormats.add("Custom");
        cf.custom.rule.formula = formula;
        if (bold) cf.custom.format.font.bold = true;
        cf.stopIfTrue = false;
        borderRules.push(cf);
      };
      // 4 consolidated ROW() border rules instead of 13 separate rules
      addBorderCf("A6:L" + tableEnd, '=ROW()<=$M$4', false);
      addBorderCf("A6:L" + tableEnd, '=ROW()=$M$4+1', true);
      addBorderCf("O6:AA33", '=ROW()<=$AB$4+5', false);
      addBorderCf("O6:AA33", '=ROW()=$AB$4+6', true);

      await context.sync();

      // Step 2: Delete old rules only after the new rules have been committed safely
      if (oldItems.length) {
        for (var oi = 0; oi < oldItems.length; oi++) {
          try { oldItems[oi].delete(); } catch (eDel) { /* ignore */ }
        }
        await context.sync();
      }

      // Step 3: Apply borders in an isolated sync so border quirks on older Excel hosts never drop CF rules
      if (borderRules.length) {
        try {
          borderRules.forEach(function (cf) {
            ["EdgeLeft", "EdgeRight", "EdgeTop", "EdgeBottom"].forEach(function (edge) {
              var b = cf.custom.format.borders.getItem(edge);
              b.color = "#000000";
              b.style = "Continuous";
            });
          });
          await context.sync();
        } catch (eBorders) { /* keep font/fill CF even if border API is unsupported */ }
      }
    } catch (e) { /* non-fatal */ }
  }

  /* Restores/verifies layout, hidden helper rows/cols, header formulas, O(1) SN formulas, and dropdown on a BOM sheet. */
  async function repairBomSheet(context, wb, ws, matInfo, opts, log) {
    opts = opts || {};
    log = log || noop;

    ws.tables.load("items/name");
    await context.sync();
    var bomT = firstTable(ws.tables.items, "bom_");
    var plT = firstTable(ws.tables.items, "pl_");
    if (!bomT) return;

    var bomName = bomT.name;
    var plName = plT ? plT.name : "";

    // 1. Load top-level formulas + table rowCount + A6/O6 SN probes + optional stale table bodies in ONE sync
    var rO2 = ws.getRange("O2").load("formulas");
    var rM4 = ws.getRange("M4").load("formulas");
    var rAB4 = ws.getRange("AB4").load("formulas");
    var rAD2 = ws.getRange("AD2").load("formulas");
    var rAE1 = ws.getRange("AE1").load("values");
    var rA6 = ws.getRange("A6").load("formulas");
    var rJ6 = ws.getRange("J6").load("formulas");
    var rO6 = plT ? ws.getRange("O6").load("formulas") : null;
    var rR6 = plT ? ws.getRange("R6").load("formulas") : null;
    var bomMeta = bomT.getDataBodyRange().load("rowCount");
    var plMeta = plT ? plT.getDataBodyRange().load("rowCount") : null;
    var bomBody = (opts.srcBomName && opts.srcBomName !== bomName) ? bomT.getDataBodyRange().load("formulas") : null;
    var plBody = (plT && ((opts.srcBomName && opts.srcBomName !== bomName) || (opts.srcPlName && opts.srcPlName !== plName)))
      ? plT.getDataBodyRange().load("formulas")
      : null;
    await context.sync();

    var bomRows = Math.max(300, bomMeta.rowCount || 300);
    var tableEnd = 5 + bomRows;

    var fO2 = String(rO2.formulas[0][0] || "");
    if (!isFormula(fO2) || fO2.indexOf("#REF!") >= 0) rO2.formulas = [[canonicalO2()]];

    var fM4 = String(rM4.formulas[0][0] || "");
    if (!isFormula(fM4) || fM4.indexOf(bomName + "[") < 0 || fM4.indexOf("#REF!") >= 0) {
      rM4.formulas = [[canonicalM4(bomName)]];
    }

    if (plName) {
      var fAB4 = String(rAB4.formulas[0][0] || "");
      if (!isFormula(fAB4) || fAB4.indexOf(plName + "[") < 0 || fAB4.indexOf("#REF!") >= 0) {
        rAB4.formulas = [[canonicalAB4(plName)]];
      }
      var fAD2 = String(rAD2.formulas[0][0] || "");
      if (!isFormula(fAD2) || fAD2.indexOf(bomName + "[") < 0 || fAD2.indexOf(plName + "[") < 0 ||
          fAD2.indexOf("#REF!") >= 0 || fAD2.indexOf("IF($M$4=5,") < 0 || fAD2.indexOf("LET(") < 0) {
        rAD2.formulas = [[canonicalAD2(bomName, plName)]];
      }
    }

    if (isBlank(rAE1.values[0][0])) {
      rAE1.values = [[6000]];
    }

    if (bomBody) {
      var bomChanged = false;
      var bomOut = bomBody.formulas.map(function (row) {
        return row.map(function (cell) {
          var fixed = replaceTableRef(cell, opts.srcBomName, bomName);
          if (fixed !== cell) bomChanged = true;
          return fixed;
        });
      });
      if (bomChanged) bomBody.formulas = bomOut;
    }
    if (plBody) {
      var plChanged = false;
      var plOut = plBody.formulas.map(function (row) {
        return row.map(function (cell) {
          var fixed = cell;
          if (opts.srcBomName && opts.srcBomName !== bomName) fixed = replaceTableRef(fixed, opts.srcBomName, bomName);
          if (opts.srcPlName && opts.srcPlName !== plName) fixed = replaceTableRef(fixed, opts.srcPlName, plName);
          if (fixed !== cell) plChanged = true;
          return fixed;
        });
      });
      if (plChanged) plBody.formulas = plOut;
    }

    // Upgrade legacy O(N^2) expanding COUNTA in S.N. columns to O(1) N(A5)+1 / N(O5)+1
    var fA6 = String(rA6.formulas[0][0] || "");
    if (fA6.toUpperCase().indexOf("COUNTA(") >= 0) {
      var snOut = new Array(bomRows);
      for (var snIdx = 0; snIdx < bomRows; snIdx++) {
        snOut[snIdx] = ['=IF([@Materials]="","",N(A' + (5 + snIdx) + ')+1)'];
      }
      ws.getRange("A6:A" + tableEnd).formulas = snOut;
    }
    // Upgrade legacy or v2.7.0 kg/m² Total Weight formula so combined/blank-Width Length cells represent Area (mm²)
    var fJ6 = String(rJ6.formulas[0][0] || "");
    if (isFormula(fJ6) && fJ6.indexOf("/10^6") >= 0 &&
        (fJ6.toUpperCase().indexOf("ISNUMBER(") < 0 || fJ6.indexOf("[[#This Row],[Length]]),0)") >= 0)) {
      var jOut = new Array(bomRows);
      for (var jIdx = 0; jIdx < bomRows; jIdx++) {
        jOut[jIdx] = [canonicalTotalWtFormula(bomName, 6 + jIdx)];
      }
      ws.getRange("J6:J" + tableEnd).formulas = jOut;
    }
    if (rO6 && plMeta) {
      var fO6 = String(rO6.formulas[0][0] || "");
      var plRows = plMeta.rowCount || 28;
      if (fO6.toUpperCase().indexOf("COUNTA(") >= 0 && plRows > 0) {
        var plSnOut = new Array(plRows);
        for (var pIdx = 0; pIdx < plRows; pIdx++) {
          plSnOut[pIdx] = ['=IF([@[Mat Row]]="","",N(O' + (5 + pIdx) + ')+1)'];
        }
        ws.getRange("O6:O" + (5 + plRows)).formulas = plSnOut;
      }
      if (rR6 && plName && plRows > 0) {
        var fR6 = String(rR6.formulas[0][0] || "");
        if (!isFormula(fR6) || fR6.indexOf("$AK$5:") < 0 || fR6.indexOf("$AE$4") < 0 ||
            fR6.indexOf(plName + "[") < 0 || fR6.indexOf(bomName + "[") < 0 || fR6.indexOf("#REF!") >= 0) {
          var liveR = canonicalPlQtyFormula(bomName, plName, 54);
          var plQtyOut = new Array(plRows);
          for (var rqIdx = 0; rqIdx < plRows; rqIdx++) plQtyOut[rqIdx] = [liveR];
          ws.getRange("R6:R" + (5 + plRows)).formulas = plQtyOut;
        }
      }
    }

    // 2. Enforce hidden table header row (row 5) and hidden helper cols (M & AB)
    try {
      ws.getRange("5:5").rowHidden = true;
      ws.getRange("M:M").columnHidden = true;
      ws.getRange("AB:AB").columnHidden = true;
      await context.sync();
    } catch (e) { /* non-fatal */ }

    // 3. Remove dynamic/volatile Print_Area & Print_Titles, and heal any legacy bloated/cross-sheet CF
    await removeDynamicPrintArea(context, ws);
    await trimBloatedBomCf(context, ws, tableEnd);

    // 4. Re-apply Materials dropdown tightly on bomT's Materials column body (fallback C6:C305)
    await applyBomDataValidation(context, ws, matInfo, log, tableEnd, bomT);

    // 5. NOTE: Do NOT apply ws.pageLayout.zoom (horizontalFitToPages) or setPrintTitleRows("3:4") on live BOM sheets
    //    (Excel Desktop recalculates dynamic fit-to-page pagination on every edit, stalling UI repaints).
    //    Print scaling & title rows are applied only when converting/flattening for print.

    // 6. Re-commit scalar BOM table formulas on Row 6 when requested so Excel's live formula engine binds cleanly
    if (opts.resyncFormulas) {
      await resyncBomFormulas(context, ws);
    }

    // 7. Apply window-view properties (showGridlines & freezeRows(4)) ONLY on a visible active sheet.
    if (!opts.skipFreezePanes) {
      var prevActiveName = "";
      var switchedActive = false;
      try {
        var isVisible = !!opts.isActive;
        if (!isVisible) {
          ws.load("visibility,name");
          var actWs = wb.worksheets.getActiveWorksheet();
          actWs.load("name");
          await context.sync();
          isVisible = ws.visibility === "Visible";
          prevActiveName = actWs.name || "";
          if (isVisible && lc(prevActiveName) !== lc(ws.name)) {
            ws.activate();
            await context.sync();
            switchedActive = true;
          }
        }
        if (isVisible) {
          ws.showGridlines = false;
          ws.freezePanes.unfreeze();
          await context.sync();
          ws.freezePanes.freezeRows(4);
          await context.sync();
        }
      } catch (e) { /* non-fatal */ } finally {
        if (switchedActive && opts.restoreActive !== false && prevActiveName) {
          try {
            var back = wb.worksheets.getItemOrNullObject(prevActiveName);
            await context.sync();
            if (!back.isNullObject) { back.activate(); await context.sync(); }
          } catch (eBack) { /* ignore */ }
        }
      }
    }
  }

  /* Re-commits scalar table formula cells on Row 6 so Excel Desktop binds the copied table's live formula engine
   * (equivalent to opening and closing a formula cell, preventing 1-character in-cell typing display lag on blank-created sheets). */
  async function resyncBomFormulas(context, ws) {
    try {
      var addrs = ["A6", "I6", "J6", "L6", "M6"];
      var ranges = addrs.map(function (a) { return ws.getRange(a).load("formulas"); });
      await context.sync();
      var touched = false;
      ranges.forEach(function (r) {
        var f = r.formulas && r.formulas[0] && r.formulas[0][0];
        if (isFormula(f)) {
          r.formulas = [[f]];
          touched = true;
        }
      });
      if (touched) await context.sync();
    } catch (e) { /* non-fatal */ }
  }

  /* Rebuilds Excel's dependency tree & calculation chain (fullRebuild with fallback to full) + worksheet-level calculate(true). */
  async function recalculateWorkbook(context, wb, ws) {
    try {
      if (ws && typeof ws.calculate === "function") ws.calculate(true);
    } catch (eWs) { /* ignore on older ExcelApi hosts */ }
    try {
      if (Excel.CalculationType && Excel.CalculationType.fullRebuild) {
        wb.application.calculate(Excel.CalculationType.fullRebuild);
      } else {
        wb.application.calculate(Excel.CalculationType.full);
      }
      await context.sync();
    } catch (eRb) {
      try {
        wb.application.calculate(Excel.CalculationType.full);
        await context.sync();
      } catch (eFull) { /* ignore */ }
    }
  }

  /* Runs in a standalone Excel.run AFTER all background add-in reads finish so Excel Desktop flushes its
   * Direct2D/Win32 sheet view & Formula Bar binding before the user starts typing in cell B6. */
  async function finalizeSheetView(sheetName) {
    if (!sheetName) return;
    try {
      await runExcel(async function (context) {
        var wb = context.workbook;
        wb.worksheets.load("items/name,items/visibility");
        await context.sync();
        var target = wb.worksheets.items.filter(function (w) { return lc(w.name) === lc(sheetName) && w.visibility === "Visible"; })[0];
        if (!target) return;

        // Toggle briefly to another visible sheet and back to force a clean Win32/Direct2D worksheet viewport repaint
        var other = wb.worksheets.items.filter(function (w) { return w.visibility === "Visible" && lc(w.name) !== lc(sheetName); })[0];
        if (other) {
          other.activate();
          await context.sync();
        }
        target.activate();
        await context.sync();

        // Bind & flush Formula Bar on a real formula cell (A6), recalculate sheet, then select B6 for immediate lag-free entry
        var rA6 = target.getRange("A6").load("formulas");
        await context.sync();
        var fA6 = rA6.formulas && rA6.formulas[0] && rA6.formulas[0][0];
        if (isFormula(fA6)) {
          rA6.select();
          await context.sync();
          rA6.formulas = [[fA6]];
          await context.sync();
        }
        try {
          if (typeof target.calculate === "function") {
            target.calculate(true);
            await context.sync();
          }
        } catch (eCalc) { /* ignore */ }

        target.getRange("B6").select();
        await context.sync();
      });
    } catch (e) { /* non-fatal */ }
  }

  /* Repairs named ranges, dropdowns, formatting, and formulas across selected (or all) BOM sheets. */
  async function repairWorkbook(log, opts) {
    log = log || noop;
    opts = opts || {};
    var selectedSet = null;
    if (Array.isArray(opts.sheets)) {
      if (!opts.sheets.length) throw new Error("Select at least one BOM sheet to repair.");
      selectedSet = {};
      opts.sheets.forEach(function (n) { selectedSet[lc(n)] = true; });
    }
    var count = 0;
    var lastVisibleSheet = "";
    var repairedNames = [];
    await runExcel(async function (context) {
      var wb = context.workbook;
      var prevCalcMode = null;
      try {
        wb.application.load("calculationMode");
        await context.sync();
        prevCalcMode = wb.application.calculationMode;
        if (prevCalcMode !== Excel.CalculationMode.manual) {
          wb.application.calculationMode = Excel.CalculationMode.manual;
          await context.sync();
        }
      } catch (e) { prevCalcMode = null; }

      try {
        pauseExcel(context);
        log("Checking Master sheet and workbook named ranges ...");
        var matInfo = await ensureMasterNames(context, wb, log);
        wb.worksheets.load("items/name,items/visibility");
        await context.sync();
        var sheets = wb.worksheets.items;
        sheets.forEach(function (ws) { ws.tables.load("items/name"); });
        await context.sync();

        for (var i = 0; i < sheets.length; i++) {
          var ws = sheets[i];
          if (!firstTable(ws.tables.items, "bom_")) continue;
          if (selectedSet && !selectedSet[lc(ws.name)]) continue;
          log("Verifying dropdowns, layout and formulas on \"" + ws.name + "\" ...");
          pauseExcel(context);
          await repairBomSheet(context, wb, ws, matInfo, { resyncFormulas: true }, log);
          if (ws.visibility === "Visible") lastVisibleSheet = ws.name;
          repairedNames.push(ws.name);
          count++;
        }
      } finally {
        try {
          if (prevCalcMode !== null) wb.application.calculationMode = prevCalcMode;
          await recalculateWorkbook(context, wb, null);
        } catch (e) { /* ignore */ }
      }
    });
    if (repairedNames.length && root.BomConvert && typeof root.BomConvert.syncLiveSheetsPacking === "function") {
      try {
        await root.BomConvert.syncLiveSheetsPacking(
          Object.assign({ sheetNames: repairedNames, forceAllowance: !!opts.forceAllowance }, opts.nestOpts || {}),
          log
        );
      } catch (ePack) { /* non-fatal */ }
    }
    log("Repaired " + count + " BOM sheet(s) and Master named ranges.");
    return { sheetsRepaired: count, lastVisibleSheet: lastVisibleSheet };
  }

  /* ================= Add BOM sheet ================= */
  async function inspectSheets() {
    var out = {
      bomSheets: [], allSheets: [], hasBlank: false, hasMaster: false,
      needsTemplate: false, project: "", masterMode: { isProject: false, active: false, projectName: "", name: "", created: "" }
    };
    await runExcel(async function (context) {
      var wb = context.workbook;
      wb.worksheets.load("items/name,items/visibility,items/position");
      await context.sync();
      var sheets = wb.worksheets.items;
      sheets.forEach(function (ws) { ws.tables.load("items/name"); });
      await context.sync();
      out.allSheets = sheets.map(function (ws) { return ws.name; });
      var masterWs = sheets.filter(function (ws) { return lc(ws.name) === lc(MASTER); })[0];
      out.hasMaster = !!masterWs;
      var bom = sheets.filter(function (ws) { return !!firstTable(ws.tables.items, "bom_"); });
      var a1 = bom.map(function (ws) { return ws.getRange("A1").load("values"); });
      await context.sync();
      out.masterMode = await readMasterMode(context, masterWs || null);
      bom.forEach(function (ws, i) {
        out.bomSheets.push({ name: ws.name, hidden: ws.visibility !== "Visible" });
        if (ws.name === BLANK) out.hasBlank = true;
        var t = String(a1[i].values[0][0] || "");
        if (!out.project && ws.name !== BLANK && t.indexOf(TITLE_PREFIX) === 0 && t.indexOf("[") < 0)
          out.project = t.substring(TITLE_PREFIX.length).trim();
      });
    });
    out.needsTemplate = !out.hasMaster && out.bomSheets.length === 0;
    return out;
  }

  async function clearInputs(context, table, names, isPlTable) {
    table.columns.load("items/name");
    await context.sync();
    var work = [];
    table.columns.items.forEach(function (c) {
      if (names.indexOf(c.name) >= 0) {
        var r = c.getDataBodyRange();
        r.load(["formulas", "rowIndex"]);
        work.push({ colName: c.name, range: r });
      }
    });
    await context.sync();
    work.forEach(function (item) {
      var r = item.range;
      var changed = false;
      var startRow1 = (r.rowIndex || 5) + 1; // 1-based Excel row index of first body row (row 6)
      var out = r.formulas.map(function (row, idx) {
        var v = row[0];
        if (isPlTable && item.colName === "PO Weight") {
          // Restore the Grand Total / Production footer formula that users overwrite when typing PO weights
          var f = canonicalPoWeightFormula(startRow1 + idx);
          if (v !== f) { changed = true; return [f]; }
          return [v];
        }
        if (!isFormula(v) && v !== "") { changed = true; return [""]; }
        return [v];
      });
      if (changed) r.formulas = out;
    });
    await context.sync();
  }

  async function addBomSheet(opts, log) {
    log = log || noop;
    var result = { name: "", warnings: [] };
    await runExcel(async function (context) {
      var wb = context.workbook;
      var prevCalcMode = null;
      try {
        wb.application.load("calculationMode");
        await context.sync();
        prevCalcMode = wb.application.calculationMode;
        if (prevCalcMode !== Excel.CalculationMode.manual) {
          wb.application.calculationMode = Excel.CalculationMode.manual;
          await context.sync();
        }
      } catch (e) { prevCalcMode = null; }

      var copy = null;
      var newName = String(opts.name || "").trim();
      var bomName = "";

      try {
        pauseExcel(context);
        var matInfo = await ensureMasterNames(context, wb, log);

        wb.worksheets.load("items/name,items/position,items/visibility");
        wb.tables.load("items/name");
        await context.sync();

        var err = checkSheetName(newName, wb.worksheets.items.map(function (w) { return w.name; }));
        if (err) throw new Error(err);

        var src = wb.worksheets.getItemOrNullObject(opts.source);
        await context.sync();
        if (src.isNullObject) throw new Error("Source sheet \"" + opts.source + "\" was not found.");

        wb.worksheets.items.forEach(function (ws) { ws.tables.load("items/name"); });
        await context.sync();
        var srcSheet = wb.worksheets.items.filter(function (w) { return w.name === opts.source; })[0];
        var srcBom = firstTable(srcSheet.tables.items, "bom_");
        var srcPl = firstTable(srcSheet.tables.items, "pl_");
        if (!srcBom) throw new Error("The source sheet has no BOM table (bom_...).");

        // put the new sheet after the last real BOM sheet (not after the hidden blank one)
        var rel = src, lastPos = -1;
        wb.worksheets.items.forEach(function (ws) {
          if (ws.name !== BLANK && firstTable(ws.tables.items, "bom_") && ws.position > lastPos) { rel = ws; lastPos = ws.position; }
        });

        var srcOrigVis = srcSheet.visibility;
        var srcWasHidden = srcOrigVis !== "Visible";
        log("Copying \"" + opts.source + "\" ...");

        // Temporarily unhide hidden BOM Blank before copying, heal legacy Print_Area/CF once, then restore visibility
        try {
          if (srcWasHidden) {
            pauseExcel(context);
            src.visibility = Excel.SheetVisibility.visible;
            await context.sync();
            src.activate();
            await context.sync();
            try {
              pauseExcel(context);
              await removeDynamicPrintArea(context, src);
              await trimBloatedBomCf(context, src, 305);
              src.showGridlines = false;
              src.freezePanes.unfreeze();
              await context.sync();
              src.freezePanes.freezeRows(4);
              await context.sync();
            } catch (eHeal) { /* non-fatal */ }
          }
          pauseExcel(context);
          copy = src.copy(Excel.WorksheetPositionType.after, rel);
          await context.sync();
          pauseExcel(context);
          copy.name = newName;
          copy.visibility = Excel.SheetVisibility.visible;
          copy.activate();
          copy.tables.load("items/name");
          await context.sync();
        } finally {
          if (srcWasHidden) {
            try {
              pauseExcel(context);
              src.visibility = srcOrigVis === "VeryHidden" ? Excel.SheetVisibility.veryHidden : Excel.SheetVisibility.hidden;
              await context.sync();
            } catch (eVis) { /* ignore */ }
          }
        }

        var bomT = firstTable(copy.tables.items, "bom_"), plT = firstTable(copy.tables.items, "pl_");
        if (!bomT) { copy.delete(); await context.sync(); throw new Error("The copy has no BOM table. It was removed."); }

        // tidy table names to the template convention (bom_<sheet>, pl_<sheet>)
        wb.tables.load("items/name");
        await context.sync();
        var taken = wb.tables.items.map(function (t) { return t.name; });
        var id = safeId(newName);
        bomName = uniqueName("bom_" + id, taken);
        var plName = uniqueName("pl_" + id, taken.concat([bomName]));
        log("Naming tables " + bomName + (plT ? " / " + plName : "") + " ...");
        pauseExcel(context);
        bomT.name = bomName;
        if (plT) plT.name = plName;
        await context.sync();

        pauseExcel(context);
        copy.getRange("A2").values = [[newName]];
        if (opts.project && String(opts.project).trim()) {
          copy.getRange("A1").values = [[TITLE_PREFIX + String(opts.project).trim()]];
        }
        await context.sync();

        if (opts.clear) {
          log("Clearing entered data ...");
          pauseExcel(context);
          await clearInputs(context, bomT, BOM_INPUT, false);
          if (plT) await clearInputs(context, plT, PL_INPUT, true);
        }

        // Activate the new visible sheet BEFORE applying window-view settings (showGridlines & freezePanes)
        copy.activate();
        await context.sync();

        // Ensure dropdowns, table formulas, O(1) SN, hidden helper row/cols, freeze panes, and clean CF are all set
        pauseExcel(context);
        await repairBomSheet(context, wb, copy, matInfo, {
          srcBomName: srcBom.name,
          srcPlName: srcPl ? srcPl.name : "",
          isActive: true,
          resyncFormulas: srcWasHidden || lc(opts.source) === lc(BLANK)
        }, log);
      } finally {
        try {
          if (prevCalcMode !== null) wb.application.calculationMode = prevCalcMode;
          await recalculateWorkbook(context, wb, copy);
        } catch (eRest) { /* ignore */ }
      }

      if (copy) {
        var f3 = copy.getRange("A6").load("formulas");
        var checkM4 = copy.getRange("M4").load("values");
        await context.sync();
        if (String(f3.formulas[0][0]).indexOf(bomName + "[") < 0 && String(f3.formulas[0][0]).indexOf("[@") < 0) {
          result.warnings.push("Could not confirm the S.N. formula follows the renamed table. Check column A on the new sheet.");
        }
        if (typeof checkM4.values[0][0] === "string" && checkM4.values[0][0].charAt(0) === "#") {
          result.warnings.push("Formula check cell M4 returned " + checkM4.values[0][0] + ". Try clicking Repair dropdowns & formulas.");
        }

        copy.activate();
        await context.sync();
        copy.getRange("B6").select();
        await context.sync();
        result.name = newName;
      }
    });
    if (result.name && root.BomConvert && typeof root.BomConvert.syncLiveSheetsPacking === "function") {
      try {
        await root.BomConvert.syncLiveSheetsPacking(
          Object.assign({ sheetNames: [result.name], forceAllowance: true, silent: true }, opts.nestOpts || {}),
          log
        );
      } catch (ePack) { /* non-fatal */ }
    }
    return result;
  }

  /* ================= Materials master ================= */
  async function listMaterials() {
    var out = { rows: [], categories: [], masterMode: { isProject: false, active: false, projectName: "", name: "", created: "" } };
    await runExcel(async function (context) {
      var m = await openMaster(context);
      var body = m.t.getDataBodyRange().load("values");
      await context.sync();
      out.masterMode = await readMasterMode(context, m.ws);
      var cats = {};
      body.values.forEach(function (r, i) {
        var o = rowToObj(r, i, m.idx);
        if (!o.material.trim()) return;
        out.rows.push(o);
        if (o.category) cats[o.category] = 1;
      });
      out.categories = Object.keys(cats).sort();
    });
    return out;
  }

  async function refreshAllBomDropdownsIfRangeBased(context, wb, matInfo) {
    if (!matInfo || !matInfo.usedRangeFallback) return;
    wb.worksheets.load("items/name");
    await context.sync();
    wb.worksheets.items.forEach(function (ws) { ws.tables.load("items/name"); });
    await context.sync();
    for (var i = 0; i < wb.worksheets.items.length; i++) {
      var ws = wb.worksheets.items[i];
      var bomT = firstTable(ws.tables.items, "bom_");
      if (bomT) {
        await applyBomDataValidation(context, ws, matInfo, noop, 305, bomT);
      }
    }
  }

  async function addMaterial(raw) {
    var r = normalizeMaterial(raw);
    var nowIso = new Date().toISOString();
    var stamp = formatSheetTimestamp(nowIso);
    r.lastAction = "added";
    r.lastModified = nowIso;
    await runExcel(async function (context) {
      var wb = context.workbook;
      var m = await openMaster(context);
      await ensureAuditColumns(context, m);
      var cur = m.t.getDataBodyRange().load("values");
      await context.sync();
      var names = cur.values.map(function (row) { return String(row[m.idx.material]); }).filter(function (s) { return s.trim() !== ""; });
      var errs = validateMaterial(r, names, "add");
      if (errs.length) throw new Error(errs.join(" "));

      m.t.rows.add();
      await context.sync();
      var body = m.t.getDataBodyRange().load("rowCount");
      await context.sync();
      var n = body.rowCount;
      var last = body.getRow(n - 1);
      var vals = {
        material: r.material, category: r.category, unit: r.unit,
        lin: r.lin, area: r.area, piece: r.piece, sl: r.sl, sw: r.sw,
        remarks: r.remarks, lastAction: "Added", lastModified: stamp
      };
      var inputIdx = {};
      Object.keys(vals).forEach(function (k) {
        if (m.idx[k] < 0) return;
        inputIdx[m.idx[k]] = 1;
        last.getCell(0, m.idx[k]).values = [[vals[k] === null ? "" : vals[k]]];
      });
      await context.sync();

      // make sure calculated columns (sheet area / weight) got their formulas; copy them from the row above if not
      if (n > 1) {
        var prev = body.getRow(n - 2);
        last.load("formulas"); prev.load("formulas");
        await context.sync();
        for (var c = 0; c < m.ncols; c++) {
          if (inputIdx[c]) continue;
          if (isFormula(prev.formulas[0][c]) && !isFormula(last.formulas[0][c]))
            last.getCell(0, c).copyFrom(prev.getCell(0, c), Excel.RangeCopyType.formulas);
        }
        await context.sync();
      }

      await writeMasterBanner(context, m.ws, [{ material: r.material, type: "added", time: nowIso }], nowIso);

      // Keep named ranges & dropdowns synced with the newly added row
      var matInfo = await ensureMasterNames(context, wb, noop);
      await refreshAllBomDropdownsIfRangeBased(context, wb, matInfo);
      wb.application.calculate(Excel.CalculationType.full);
      await context.sync();
    });
    return r;
  }

  async function updateMaterial(raw) {
    var r = normalizeMaterial(raw);
    var nowIso = new Date().toISOString();
    var stamp = formatSheetTimestamp(nowIso);
    r.lastAction = "modified";
    r.lastModified = nowIso;
    await runExcel(async function (context) {
      var wb = context.workbook;
      var m = await openMaster(context);
      await ensureAuditColumns(context, m);
      var body = m.t.getDataBodyRange().load("values");
      await context.sync();
      var at = -1;
      body.values.forEach(function (row, i) { if (at < 0 && lc(row[m.idx.material]) === lc(r.material)) at = i; });
      if (at < 0) throw new Error("\"" + r.material + "\" is no longer in the master list.");
      var errs = validateMaterial(r, [], "edit");
      if (errs.length) throw new Error(errs.join(" "));
      var row = body.getRow(at);
      EDITABLE.forEach(function (k) {
        if (m.idx[k] < 0) return;
        row.getCell(0, m.idx[k]).values = [[r[k] === null ? "" : r[k]]];
      });
      if (m.idx.lastAction >= 0) row.getCell(0, m.idx.lastAction).values = [["Modified"]];
      if (m.idx.lastModified >= 0) row.getCell(0, m.idx.lastModified).values = [[stamp]];
      await context.sync();
      await writeMasterBanner(context, m.ws, [{ material: r.material, type: "modified", time: nowIso }], nowIso);
      wb.application.calculate(Excel.CalculationType.full);
      await context.sync();
    });
    return r;
  }

  async function deleteMaterial(materialName) {
    var targetName = String(materialName || "").trim();
    if (!targetName) throw new Error("Choose a material to remove.");
    var nowIso = new Date().toISOString();
    await runExcel(async function (context) {
      var wb = context.workbook;
      var m = await openMaster(context);
      var body = m.t.getDataBodyRange().load(["values", "rowCount"]);
      await context.sync();
      var at = -1;
      body.values.forEach(function (row, i) {
        if (at < 0 && lc(row[m.idx.material]) === lc(targetName)) at = i;
      });
      if (at < 0) throw new Error("\"" + targetName + "\" was not found in the master list.");

      if (body.rowCount <= 1) {
        // Keep table valid by clearing the single remaining row instead of deleting the only row
        var row = body.getRow(0);
        Object.keys(HEAD).forEach(function (k) {
          if (m.idx[k] >= 0) row.getCell(0, m.idx[k]).values = [[""]];
        });
      } else {
        m.t.rows.getItemAt(at).delete();
      }
      await context.sync();

      await writeMasterBanner(context, m.ws, [{ material: targetName, type: "removed", time: nowIso }], nowIso);

      var matInfo = await ensureMasterNames(context, wb, noop);
      await refreshAllBomDropdownsIfRangeBased(context, wb, matInfo);
      wb.application.calculate(Excel.CalculationType.full);
      await context.sync();
    });
    return targetName;
  }

  var api = {
    UNITS: UNITS, BLANK: BLANK, MASTER: MASTER,
    _openMaster: openMaster, _rowToObj: rowToObj,
    _ensureAuditColumns: ensureAuditColumns,
    _writeMasterBanner: writeMasterBanner,
    _writeProjectBanner: writeProjectBanner,
    _readMasterMode: readMasterMode,
    _ensureMasterNames: ensureMasterNames,
    _applyBomDataValidation: applyBomDataValidation,
    _repairBomSheet: repairBomSheet,
    _resyncBomFormulas: resyncBomFormulas,
    _recalculateWorkbook: recalculateWorkbook,
    _refreshAllBomDropdownsIfRangeBased: refreshAllBomDropdownsIfRangeBased,
    _replaceTableRef: replaceTableRef,
    _canonical: { O2: canonicalO2, M4: canonicalM4, AB4: canonicalAB4, AD2: canonicalAD2, plQty: canonicalPlQtyFormula },
    inspectSheets: inspectSheets, addBomSheet: addBomSheet, repairWorkbook: repairWorkbook,
    finalizeSheetView: finalizeSheetView,
    listMaterials: listMaterials, addMaterial: addMaterial, updateMaterial: updateMaterial,
    deleteMaterial: deleteMaterial, stampMasterChanges: stampMasterChanges,
    getMasterMode: getMasterMode, setProjectMaterialMode: setProjectMaterialMode,
    createProjectMaterialList: createProjectMaterialList, exitProjectMaterialMode: exitProjectMaterialMode,
    PROJECT_PROP: PROJECT_PROP,
    // pure helpers & Excel runner
    runExcel: runExcel,
    checkSheetName: checkSheetName, safeId: safeId, uniqueName: uniqueName,
    normalizeMaterial: normalizeMaterial, validateMaterial: validateMaterial,
    getMaterialValidationStatus: getMaterialValidationStatus,
    formatSheetTimestamp: formatSheetTimestamp, actionDisplay: actionDisplay,
    parseProjectMeta: parseProjectMeta, serializeProjectMeta: serializeProjectMeta
  };
  if (typeof module !== "undefined" && module.exports) module.exports = api;
  else root.BomTools = api;
})(typeof window !== "undefined" ? window : this);

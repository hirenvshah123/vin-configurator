/*
 * VIN Configurator - shared core (no Excel / Google dependencies).
 * Input: the Catalog tab as a 2-D array of values (row 1 first). Output: plans of rows to write.
 * The Excel add-in (taskpane.js) and the Google Sheets Apps Script use this same file.
 */
var VinCore = (function () {
  // Catalog columns (0-based): A key, B bundle, C group, D group name, E min, F max, G option, H name,
  // I label, J price, K default, ... Z kind, X bundle names, AA standalone names
  var C = { bundle: 1, group: 2, groupName: 3, min: 4, max: 5, option: 6, name: 7, label: 8, price: 9, def: 10, kind: 25, bNames: 23, sNames: 26 };
  var HEADER_ROWS = 3;

  function truthy(v) { return v === true || String(v).toUpperCase() === "TRUE"; }

  function index(values) {
    var rows = [];
    for (var i = HEADER_ROWS; i < values.length; i++) {
      var v = values[i];
      if (!v[C.bundle]) continue;
      rows.push({
        bundle: String(v[C.bundle]), group: String(v[C.group]), groupName: String(v[C.groupName]),
        min: Number(v[C.min]) || 0, max: Number(v[C.max]) || 0, option: String(v[C.option]),
        name: String(v[C.name]), label: String(v[C.label]), price: Number(v[C.price]) || 0,
        isDefault: truthy(v[C.def]), kind: String(v[C.kind] || "")
      });
    }
    function list(col) {
      var out = [];
      for (var i = HEADER_ROWS; i < values.length; i++) if (values[i][col]) out.push(String(values[i][col]));
      return out;
    }
    return { rows: rows, bundleNames: list(C.bNames), standaloneNames: list(C.sNames) };
  }

  function rootByName(cat, name) {
    return cat.rows.filter(function (r) { return r.group === "ROOT" && r.name === name; })[0] || null;
  }
  function rootByCode(cat, code) {
    return cat.rows.filter(function (r) { return r.group === "ROOT" && r.bundle === code; })[0] || null;
  }
  function groupsOf(cat, code) {
    var seen = {}, out = [];
    cat.rows.forEach(function (r) {
      if (r.bundle === code && r.group !== "ROOT" && !seen[r.group]) {
        seen[r.group] = 1;
        out.push({ group: r.group, groupName: r.groupName, min: r.min, max: r.max });
      }
    });
    return out;
  }
  function optionsOf(cat, code, group) {
    return cat.rows.filter(function (r) { return r.bundle === code && r.group === group; });
  }
  function isBundle(cat, optionCode) { return groupsOf(cat, optionCode).length > 0; }

  // Rows for one bundle (or standalone) and its required groups' defaults, recursively.
  // Row: {template: ROOT|CHILD|NESTED, K, L, C, B, depth, parent (index in returned array or null)}
  function planBundle(cat, code, depth, asOption, parentIdx, out) {
    var root = rootByCode(cat, code);
    var me = out.length;
    if (asOption) {
      out.push({ template: isBundle(cat, code) ? "NESTED" : "CHILD", K: asOption.bundle, L: asOption.group,
                 C: asOption.label, B: indent(depth) + asOption.groupName, depth: depth, parent: parentIdx });
    } else {
      out.push({ template: "ROOT", K: code, L: "ROOT", C: root.label, B: root.name, depth: 0, parent: null });
    }
    groupsOf(cat, code).forEach(function (g) {
      if (g.min < 1) return;                                   // optional groups start empty
      var opts = optionsOf(cat, code, g.group);
      var pick = opts.filter(function (o) { return o.isDefault; })[0] || opts[0];
      planOption(cat, code, g, pick, depth + 1, me, out);
    });
    return out;
  }
  function planOption(cat, bundleCode, g, opt, depth, parentIdx, out) {
    var asOpt = { bundle: bundleCode, group: g.group, groupName: g.groupName, label: opt.label };
    if (isBundle(cat, opt.option)) return planBundle(cat, opt.option, depth, asOpt, parentIdx, out);
    out.push({ template: "CHILD", K: bundleCode, L: g.group, C: opt.label, B: indent(depth) + g.groupName,
               depth: depth, parent: parentIdx });
    return out;
  }
  function indent(depth) { return depth ? new Array(depth + 1).join("      ") + "└  " : ""; }

  // New top-level line from a name picked in the Item column.
  function planNewLine(cat, name) {
    var root = rootByName(cat, name);
    if (!root) return null;
    return planBundle(cat, root.bundle, 0, null, null, []);
  }

  // Optional choices for a bundle already on the quote: everything in groups with min 0 or max > 1
  // that is not already picked there, and only while the group is below its max.
  function optionalChoices(cat, bundleCode, picked /* {group: [optionCode,...]} */) {
    var out = [];
    groupsOf(cat, bundleCode).forEach(function (g) {
      if (!(g.min === 0 || g.max > 1)) return;
      var have = picked[g.group] || [];
      if (have.length >= g.max) return;
      optionsOf(cat, bundleCode, g.group).forEach(function (o) {
        if (have.indexOf(o.option) < 0) out.push({ group: g.group, groupName: g.groupName, option: o.option,
                                                   name: o.name, label: o.label, price: o.price });
      });
    });
    return out;
  }
  function planAddOption(cat, bundleCode, group, optionCode, depth) {
    var g = groupsOf(cat, bundleCode).filter(function (x) { return x.group === group; })[0];
    var opt = optionsOf(cat, bundleCode, group).filter(function (o) { return o.option === optionCode; })[0];
    return planOption(cat, bundleCode, g, opt, depth, -1, []);       // parent -1 = the existing bundle row
  }

  // Fill a template: {r} -> row, {p} -> parent row
  function fill(t, r, p) {
    var out = [];
    Object.keys(t).forEach(function (k) {
      out.push([k.replace("*", ""), t[k].split("{r}").join(String(r)).split("{p}").join(String(p || ""))]);
    });
    return out;
  }

  function money(n) { return "$" + Math.round(Math.abs(n)).toLocaleString("en-US"); }
  function signed(n) { return n === 0 ? "$0" : (n > 0 ? "+" : "-") + money(n); }
  var SEP = "   ·   ";
  function optByLabel(cat, bundle, group, label) {
    return cat.rows.filter(function (r) { return r.bundle === bundle && r.group === group && r.label === label; })[0] || null;
  }
  // "Other choices" text for an option row: every other option in its group, priced vs the current one
  function otherChoicesText(cat, bundle, group, currentLabel) {
    var cur = optByLabel(cat, bundle, group, currentLabel);
    if (!cur) return "";
    return optionsOf(cat, bundle, group).filter(function (o) { return o.option !== cur.option; })
      .map(function (o) { return o.name + " " + signed(o.price - cur.price); }).join(SEP);
  }
  // "Available" text for a bundle row: optional items not yet on the quote under it
  function availableText(cat, bundleCode, picked) {
    return optionalChoices(cat, bundleCode, picked).map(function (o) { return "+ " + o.name + " " + money(o.price); }).join(SEP);
  }

  // Build the Place Sales Transaction request from the Quote grid (values of columns A..V, row 1 first).
  // One QuoteLineItem per grid row, one QuoteLineRelationship per option row (linked to its own parent).
  // Returns {payload, lines, problems}. problems lists rule violations / missing data; do not send if non-empty.
  function buildPst(grid, r0, quoteId) {
    var c = function (L) { return L.charCodeAt(0) - 65; };
    var ref = function (k) { return "ref_" + String(k).replace(/[\/\-]/g, "_"); };
    var lines = [], rels = [], problems = [];
    for (var i = r0 - 1; i < grid.length; i++) {
      var v = grid[i], key = String(v[c("I")] || "");
      if (!key || !v[c("M")]) continue;
      var name = String(v[c("B")] || "").replace(/^[\s\u2514]+/, "") + " / " + String(v[c("C")] || "").split("  \u00b7")[0];
      if (v[c("V")]) problems.push("Row " + (i + 1) + " (" + name + "): " + v[c("V")]);
      if (!v[c("N")] || !v[c("O")]) problems.push("Row " + (i + 1) + " (" + name + "): not found in catalog");
      lines.push({ referenceId: ref(key), record: { attributes: { type: "QuoteLineItem", method: "POST" },
        QuoteId: "@{refQuote.id}", Product2Id: v[c("N")], PricebookEntryId: v[c("O")],
        Quantity: Number(v[c("D")]) || 1, UnitPrice: Number(v[c("E")]) || 0 } });
      var parent = String(v[c("J")] || "");
      if (parent) rels.push({ referenceId: "rel" + ref(key).slice(3), record: { attributes: { type: "QuoteLineRelationship", method: "POST" },
        MainQuoteLineId: "@{" + ref(parent) + ".id}", AssociatedQuoteLineId: "@{" + ref(key) + ".id}",
        ProductRelatedComponentId: v[c("P")], ProductRelationshipTypeId: v[c("Q")],
        AssociatedQuoteLinePricing: (v[c("R")] === true || v[c("R")] === 1 || String(v[c("R")]).toUpperCase() === "TRUE") ? "IncludedInBundlePrice" : "NotIncludedInBundlePrice",
        AssociatedQuantScaleMethod: "Proportional" } });
    }
    if (!lines.length) problems.push("The quote grid is empty.");
    var recs = [{ referenceId: "refQuote", record: { attributes: { type: "Quote", method: "PATCH", id: quoteId } } }].concat(lines, rels);
    return { lines: lines.length, problems: problems, payload: {
      pricingPref: "System", taxPref: "Skip",
      configurationPref: { configurationMethod: "Skip", configurationOptions: { validateProductCatalog: true,
        validateAmendRenewCancel: true, executeConfigurationRules: true, addDefaultConfiguration: false } },
      graph: { graphId: "vinExcelImport", records: recs } } };
  }

  // Dropdown labels for one group (option rows) or a bundle's own label (ROOT rows)
  function labelsOf(cat, bundle, group) {
    return cat.rows.filter(function (r) { return r.bundle === bundle && r.group === group; }).map(function (r) { return r.label; });
  }
  return { labelsOf: labelsOf, optionsOf: optionsOf, buildPst: buildPst, index: index, otherChoicesText: otherChoicesText, availableText: availableText, planNewLine: planNewLine, optionalChoices: optionalChoices, planAddOption: planAddOption,
           rootByName: rootByName, rootByCode: rootByCode, groupsOf: groupsOf, fill: fill };
})();
if (typeof module !== "undefined") module.exports = VinCore;

/*
 * VIN Sheets Service - Google Apps Script web app called ONLY by Salesforce (server to server).
 * Runs as the service account that owns the template; checks a shared key on every request.
 *   create : copy the master template for a quote, write the catalog Salesforce sent, return id + url
 *   read   : read the Quote grid and return the quote-line graph (built by Core.js, same as Excel)
 *   stamp  : write the Salesforce quote number at the top of the sheet
 *   ping   : health check
 */
var CONFIG = {
  KEY: "__SERVICE_KEY__",            // must match the key stored in Salesforce (VIN Sheets Config)
  TEMPLATE_ID: "__TEMPLATE_ID__",     // master template spreadsheet (holds the configurator script)
  FOLDER_ID: ""                       // optional Drive folder for quote sheets
};
var R0 = 6, REND = 400, REL_TYPE_DEFAULT = "";

function doPost(e) {
  var req;
  try { req = JSON.parse(e.postData.contents); } catch (x) { return out({ ok: false, error: "Bad JSON" }); }
  if (!req || req.key !== CONFIG.KEY) return out({ ok: false, error: "Unauthorized" });
  try {
    if (req.action === "ping") return out({ ok: true, at: new Date().toISOString() });
    if (req.action === "create") return out(createSheet(req));
    if (req.action === "read") return out(readLines(req));
    if (req.action === "stamp") return out(stamp(req));
    return out({ ok: false, error: "Unknown action " + req.action });
  } catch (x) {
    return out({ ok: false, error: String(x && x.message || x) });
  }
}
function doGet() { return out({ ok: true, service: "VIN Sheets Service" }); }
function out(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

// ---------- create: copy template, write header + catalog
function createSheet(req) {
  var tpl = DriveApp.getFileById(CONFIG.TEMPLATE_ID);
  var name = req.name || ("VIN Quote " + new Date().toISOString().slice(0, 16));
  var file = CONFIG.FOLDER_ID ? tpl.makeCopy(name, DriveApp.getFolderById(CONFIG.FOLDER_ID)) : tpl.makeCopy(name);
  file.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.EDIT);
  var ss = SpreadsheetApp.openById(file.getId());
  writeQuoteHeader(ss, req.catalog, req.source || "Salesforce", req.quoteName || "");
  var cat = writeCatalog(ss, req.catalog, req.source || "Salesforce");
  setItemListsFor(ss);
  return { ok: true, id: file.getId(), url: ss.getUrl(), bundles: cat.top, products: cat.rows };
}

function sheetNamed(ss, name, index) {
  var sh = ss.getSheetByName(name);
  if (!sh && name === "Quote" && ss.getSheets().length) { var first = ss.getSheets()[0]; if (first.getName() !== "Catalog") { first.setName("Quote"); sh = first; } }
  if (!sh) sh = ss.insertSheet(name, index);
  return sh;
}

// catalog = {bundles:[{code,name,price,id,pbe,psm,kind,groups:[{code,name,min,max,seq,options:[{code,name,price,
//            isDefault,qty,incl,seq,id,pbe,prc,relType}]}]}], top:[code], standalone:[code]}
function writeCatalog(ss, catalog, source) {
  var sh = sheetNamed(ss, "Catalog", 1);
  sh.clear();
  var head = ["Key", "Bundle code", "Group code", "Group", "Min", "Max", "Option key", "Option", "Dropdown label",
    "Unit price", "Default", "Product2 Id", "PricebookEntry Id", "ProductRelatedComponent Id",
    "ProductRelationshipType Id", "Price incl. in bundle", "Qty per bundle", "Seq", "Group seq",
    "Selling model Id", "On the quote?", "Group key", "Optional option?", "Bundles (Item list)", "Required-group marker", "Kind", "Standalone (Item list)"];
  var rows = [], r = 4;
  function crow(vals, kind) {
    var line = vals.slice(); while (line.length < 27) line.push("");
    line[0] = '=B' + r + '&"|"&C' + r + '&"|"&I' + r;
    line[8] = '=H' + r + '&"  ·  "&TEXT(J' + r + ',"$#,##0")';
    line[20] = '=IF(COUNTIFS(Quote!$K$' + R0 + ':$K$' + REND + ',B' + r + ',Quote!$M$' + R0 + ':$M$' + REND + ',G' + r + ')>0,"Yes - quote line","No")';
    line[21] = '=B' + r + '&"|"&C' + r;
    line[22] = '=AND(C' + r + '<>"ROOT",OR(E' + r + '=0,F' + r + '>1))';
    line[24] = '=IF(AND(C' + r + '<>"ROOT",E' + r + '>=1,COUNTIF(V$4:V' + r + ',V' + r + ')=1),1,0)';
    line[25] = kind || "";
    line[23] = ""; line[26] = "";
    rows.push(line); r++;
  }
  var byCode = {};
  catalog.bundles.forEach(function (b) { byCode[b.code] = b; });
  catalog.bundles.forEach(function (b) {
    crow(["", b.code, "ROOT", "Bundle", 1, 1, b.code, b.name, "", Number(b.price) || 0, true, b.id, b.pbe, "", "", false, 1, 0, 0, b.psm || ""],
         b.kind || "Bundle (nested)");
    (b.groups || []).slice().sort(function (x, y) { return x.seq - y.seq; }).forEach(function (g) {
      (g.options || []).slice().sort(function (x, y) { return x.seq - y.seq; }).forEach(function (o) {
        crow(["", b.code, g.code, g.name, Number(g.min) || 0, g.max == null ? 99 : Number(g.max), o.code, o.name, "", Number(o.price) || 0,
              !!o.isDefault, o.id, o.pbe, o.prc, o.relType || REL_TYPE_DEFAULT, !!o.incl, Number(o.qty) || 1, Number(o.seq) || 0, Number(g.seq) || 0, b.psm || ""]);
      });
    });
  });
  (catalog.top || []).forEach(function (code, i) { if (rows[i]) rows[i][23] = byCode[code].name; else { var l = new Array(27).fill(""); l[23] = byCode[code].name; rows.push(l); } });
  (catalog.standalone || []).forEach(function (code, i) { if (rows[i]) rows[i][26] = byCode[code].name; else { var l = new Array(27).fill(""); l[26] = byCode[code].name; rows.push(l); } });
  sh.getRange("A1").setValue("Catalog pulled live from " + source + " - " + new Date().toISOString().slice(0, 10)).setFontWeight("bold");
  sh.getRange("A2").setValue("One row per option, every bundle. Written by Salesforce; all Quote formulas and dropdowns read from here.").setFontStyle("italic").setFontColor("#7F7F7F");
  sh.getRange(3, 1, 1, 27).setValues([head]).setFontWeight("bold").setFontColor("#FFFFFF").setBackground("#1F3864");
  if (rows.length) sh.getRange(4, 1, rows.length, 27).setValues(rows);
  sh.getRange(4, 10, Math.max(rows.length, 1), 1).setNumberFormat('$#,##0;-$#,##0;"–"');
  sh.setFrozenRows(3);
  return { top: (catalog.top || []).length, rows: rows.length };
}

function writeQuoteHeader(ss, catalog, source, quoteName) {
  var sh = sheetNamed(ss, "Quote", 0);
  sh.getRange("A1").setValue("Quote — Bundle Configurator").setFontFamily("Arial").setFontSize(14).setFontWeight("bold").setFontColor("#1F3864");
  sh.getRange("A2").setValue("Catalog pulled live from " + source + ": " + (catalog.top || []).length + " bundles, " +
    (catalog.standalone || []).length + " single products. " + (quoteName ? "Salesforce quote: " + quoteName + "." : "")).setFontColor("#595959");
  sh.getRange("A3").setValue("Add: pick a product in Item (▼) on the first empty row. Change an option: pick in Selection (▼). Add optional items: ＋ on the bundle row.").setFontColor("#595959");
  sh.getRange("B4").setValue("Item list shows ▸").setFontWeight("bold").setFontColor("#1F3864").setHorizontalAlignment("right");
  sh.getRange("C4").setValue("Bundles").setBackground("#FFF2CC").setFontWeight("bold")
    .setDataValidation(SpreadsheetApp.newDataValidation().requireValueInList(["Bundles", "Standalone products"], true).setAllowInvalid(false).build());
  var qh = ["Line", "Item", "Selection", "Qty", "Unit price", "Line total", "Other choices (per unit vs. current) / add options",
    "Bundle total", "Line key", "Parent key", "Bundle code", "Group code", "Option key", "Product2 Id",
    "PricebookEntry Id", "ProductRelatedComponent Id", "ProductRelationshipType Id", "Price incl. in bundle",
    "Qty per bundle", "Selling model Id", "Group rule", "Check"];
  sh.getRange(5, 1, 1, 22).setValues([qh]).setFontWeight("bold").setFontColor("#FFFFFF").setBackground("#1F3864").setWrap(true).setVerticalAlignment("middle");
  sh.getRange(1, 1, Math.max(sh.getMaxRows(), 6), 22).setFontFamily("Arial");
  sh.setFrozenRows(5);
  [44, 230, 260, 46, 80, 90, 420, 95].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.setColumnWidth(22, 180);
  if (sh.getMaxRows() < REND) sh.insertRowsAfter(sh.getMaxRows(), REND - sh.getMaxRows());
  sh.hideColumns(9, 13);                       // I..U: keys and ids Salesforce needs, hidden from the user
}

function setItemListsFor(ss) {
  var cat = VinCore.index(ss.getSheetByName("Catalog").getDataRange().getValues());
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(cat.bundleNames, true).setAllowInvalid(true).build();
  ss.getSheetByName("Quote").getRange(R0, 2, REND - R0 + 1, 1).setDataValidation(rule);
}

// ---------- read: grid -> quote-line graph (same builder as the Excel panel)
function readLines(req) {
  var ss = SpreadsheetApp.openById(req.id), sh = ss.getSheetByName("Quote");
  SpreadsheetApp.flush();
  var last = Math.max(sh.getLastRow(), R0);
  var grid = sh.getRange(1, 1, last, 22).getValues();
  var built = VinCore.buildPst(grid, R0, req.quoteId || "QUOTE");
  var total = 0;
  for (var i = R0 - 1; i < grid.length; i++) if (grid[i][8]) total += Number(grid[i][5]) || 0;
  return { ok: true, lines: built.lines, problems: built.problems, total: total,
           records: built.payload.graph.records.map(function (x) { return { referenceId: x.referenceId, record: x.record }; }) };
}

// ---------- stamp: quote number back into the sheet
function stamp(req) {
  var sh = SpreadsheetApp.openById(req.id).getSheetByName("Quote");
  var text = "Salesforce Quote " + req.quoteNumber;
  sh.getRange("E1").setRichTextValue(SpreadsheetApp.newRichTextValue().setText(text).setLinkUrl(req.url || null).build())
    .setFontFamily("Arial").setFontSize(20).setFontWeight("bold").setFontColor("#1F3864");
  sh.setRowHeight(1, 34);
  sh.getRange("H1").setValue("Total $" + Math.round(Number(req.total) || 0).toLocaleString("en-US") + "  ·  " + req.lines + " lines  ·  sent " +
    Utilities.formatDate(new Date(), "America/Los_Angeles", "MMM d, h:mm a")).setFontColor("#375623").setFontSize(10);
  return { ok: true };
}

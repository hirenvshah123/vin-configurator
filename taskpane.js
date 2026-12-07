/*
 * VIN Configurator - Excel wrapper (Office.js). All product logic lives in core.js; formulas in templates.js.
 * Behaviour:
 *   1. Pick a product in Item (column B) on an empty row -> its row + required option rows (defaults) are inserted.
 *   2. Pick a different product on an existing top-level row -> that line is replaced.
 *   3. Clear Item on a top-level row -> that line and everything under it is removed.
 *   4. Select any row of a bundle -> the side panel lists optional items you can add with one click.
 */
var T = VIN_TEMPLATES, busy = false, catalog = null;
var COLS = { B: 2, I: 9, J: 10, K: 11, L: 12, M: 13 };

Office.onReady(function () {
  // open this panel automatically whenever this workbook is opened again
  Office.context.document.settings.set("Office.AutoShowTaskpaneWithDocument", true);
  Office.context.document.settings.saveAsync();
  document.getElementById("send").onclick = sendToSalesforce;
  Excel.run(function (ctx) {
    var q = ctx.workbook.worksheets.getItem("Quote");
    q.onChanged.add(onChanged);
    q.onSelectionChanged.add(onSelection);
    return ctx.sync();
  }).then(function () { return Excel.run(refreshChoices); })
    .then(function () { status("Ready. Pick a product in the Item column on the first empty row."); })
    .catch(fail);
});

function loadCatalog(ctx) {
  var r = ctx.workbook.worksheets.getItem("Catalog").getUsedRange();
  r.load("values");
  return ctx.sync().then(function () { catalog = VinCore.index(r.values); return catalog; });
}

function readGrid(ctx, q) {
  var used = q.getUsedRange(); used.load("rowCount");
  return ctx.sync().then(function () {
    var last = Math.max(used.rowCount, T.R0);
    var rng = q.getRange("A1:V" + last); rng.load("values");
    return ctx.sync().then(function () { return rng.values; });   // values[row-1][col-1]
  });
}

function onChanged(e) {
  if (busy || e.changeType !== "RangeEdited") return;
  var c = /^C(\d+)$/.exec(e.address);
  if (c && Number(c[1]) >= T.R0) { busy = true; Excel.run(refreshChoices).catch(fail).then(function () { busy = false; }); return; }
  var m = /^B(\d+)$/.exec(e.address);                     // single cell in column B
  if (!m) return;
  var row = Number(m[1]);
  if (row < T.R0) return;
  busy = true;
  Excel.run(function (ctx) {
    var q = ctx.workbook.worksheets.getItem("Quote");
    return loadCatalog(ctx).then(function () { return readGrid(ctx, q); }).then(function (g) {
      var v = g[row - 1], item = String(v[COLS.B - 1] || ""), key = String(v[COLS.I - 1] || ""),
          isTop = String(v[COLS.L - 1]) === "ROOT";
      if (key && !isTop) return;                                    // edits to option-row labels: ignore
      var p = removeLine(ctx, q, g, isTop ? key : null);
      return p.then(function () {
        if (!item) { status("Line removed."); return; }
        var plan = VinCore.planNewLine(catalog, item);
        if (!plan) { status('"' + item + '" is not in the catalog.'); return; }
        var n = nextLineNumber(g);
        return writePlan(ctx, q, row, plan, null, { top: "B" + n, insertBefore: plan.length - 1 })
          .then(function () { return refreshChoices(ctx); })
          .then(function () { status(item + " added with " + (plan.length - 1) + " option row(s). Change any option in Selection (▼)."); });
      });
    });
  }).catch(fail).then(function () { busy = false; });
}

// Write column G ("Other choices" / "available") as plain text for every grid row - works on every Excel version.
function refreshChoices(ctx) {
  var q = ctx.workbook.worksheets.getItem("Quote");
  return loadCatalog(ctx).then(function () { return readGrid(ctx, q); }).then(function (g) {
    var last = T.R0 - 1;
    for (var i = T.R0 - 1; i < g.length; i++) if (g[i][COLS.K - 1]) last = i + 1;
    if (last < T.R0) return;
    var out = [];
    for (var r = T.R0; r <= last; r++) {
      var v = g[r - 1], K = String(v[COLS.K - 1] || ""), L = String(v[COLS.L - 1] || ""), C = String(v[2] || ""),
          M = String(v[COLS.M - 1] || ""), key = String(v[COLS.I - 1] || ""), text = "";
      if (K) {
        if (VinCore.groupsOf(catalog, M).length) {                       // a bundle row: list what can still be added
          var picked = {};
          g.forEach(function (w) { if (String(w[COLS.J - 1]) === key) { var gk = String(w[COLS.L - 1]); (picked[gk] = picked[gk] || []).push(String(w[COLS.M - 1])); } });
          text = VinCore.availableText(catalog, M, picked);
        } else if (L !== "ROOT") {
          text = VinCore.otherChoicesText(catalog, K, L, C);
        }
      }
      out.push([text]);
    }
    q.getRange("G" + T.R0 + ":G" + last).values = out;
    return ctx.sync();
  });
}

// Remove the rows of a top-level line (its row stays, emptied, if it was edited in place).
function removeLine(ctx, q, g, key) {
  if (!key) return Promise.resolve();
  var rows = [], top = null;
  for (var i = T.R0 - 1; i < g.length; i++) {
    var k = String(g[i][COLS.I - 1] || "");
    if (k === key) top = i + 1;
    else if (k.indexOf(key + "/") === 0) rows.push(i + 1);
  }
  rows.sort(function (a, b) { return b - a; }).forEach(function (r) {
    q.getRange(r + ":" + r).delete(Excel.DeleteShiftDirection.up);
  });
  if (top) {
    q.getRange("C" + top + ":V" + top).clear(Excel.ClearApplyTo.contents);
    q.getRange("A" + top).clear(Excel.ClearApplyTo.contents);
    q.getRange("A" + top + ":V" + top).format.fill.clear();
  }
  return ctx.sync();
}

function nextLineNumber(g) {
  var n = 0;
  g.forEach(function (r) { var m = /^B(\d+)$/.exec(String(r[COLS.I - 1] || "")); if (m) n = Math.max(n, Number(m[1])); });
  return n + 1;
}

// Write planned rows starting at `start`. opts.insertBefore = how many new sheet rows to insert under `start`.
// parentRowForMinus1 = existing sheet row used when a plan row has parent -1 (adding an option to an existing bundle).
function writePlan(ctx, q, start, plan, parentRowForMinus1, opts) {
  if (opts.insertBefore > 0) {
    q.getRange((start + 1) + ":" + (start + opts.insertBefore)).insert(Excel.InsertShiftDirection.down);
  }
  var rowOf = [];
  plan.forEach(function (p, i) {
    var r = start + i; rowOf[i] = r;
    var parentRow = p.parent === -1 ? parentRowForMinus1 : (p.parent === null ? 0 : rowOf[p.parent]);
    VinCore.fill(T[p.template], r, parentRow).forEach(function (cf) {
      if (cf[0] === "G") return;                                   // column G is written as text by refreshChoices
      q.getRange(cf[0] + r).formulas = [[cf[1]]];
    });
    q.getRange("B" + r).values = [[p.B]];
    q.getRange("C" + r).values = [[p.C]];
    q.getRange("K" + r).values = [[p.K]];
    q.getRange("L" + r).values = [[p.L]];
    if (p.template === "ROOT") {
      q.getRange("D" + r).values = [[1]];
      q.getRange("I" + r).values = [[opts.top]];
      q.getRange("J" + r).values = [[""]];
    }
    style(q, r, p);
  });
  return ctx.sync();
}

function style(q, r, p) {
  var all = q.getRange("A" + r + ":V" + r), bundle = p.template !== "CHILD";
  all.format.font.name = "Arial"; all.format.font.size = 10; all.format.font.bold = bundle;
  all.format.fill.clear();
  if (p.template === "ROOT") all.format.fill.color = "#DDEBF7";
  else if (p.template === "NESTED") all.format.fill.color = "#EEF4FB";
  q.getRange("C" + r).format.fill.color = "#FFF2CC";
  if (p.template === "ROOT") q.getRange("D" + r).format.fill.color = "#FFF2CC";
  q.getRange("G" + r).format.font.color = "#375623";
  q.getRange("V" + r).format.font.color = "#C00000";
  ["E", "F", "H"].forEach(function (c) { q.getRange(c + r).numberFormat = [['$#,##0;-$#,##0;"–"']]; });
  ["A", "D"].forEach(function (c) { q.getRange(c + r).format.horizontalAlignment = "Center"; });
}

// ---------- side panel: optional items for the selected bundle
var selected = null;
function onSelection(e) {
  if (busy) return;
  var m = /^[A-Z]+(\d+)/.exec(e.address); if (!m) return;
  var row = Number(m[1]);
  Excel.run(function (ctx) {
    var q = ctx.workbook.worksheets.getItem("Quote");
    return loadCatalog(ctx).then(function () { return readGrid(ctx, q); }).then(function (g) {
      if (row < T.R0 || row > g.length) { render(null); return; }
      // walk up to the nearest bundle row (ROOT or a nested bundle) covering this row
      var r = row, b = null;
      while (r >= T.R0) {
        var v = g[r - 1], code = String(v[COLS.M - 1] || "");
        if (code && VinCore.groupsOf(catalog, code).length) { b = { row: r, code: code, key: String(v[COLS.I - 1]), name: String(v[COLS.B - 1]).replace(/^[\s└]+/, "") }; break; }
        if (String(v[COLS.L - 1]) === "ROOT") break;
        r--;
      }
      if (!b) { render(null); return; }
      var picked = {}, lastRow = b.row;
      g.forEach(function (v, i) {
        if (String(v[COLS.J - 1]) === b.key) { var gk = String(v[COLS.L - 1]); (picked[gk] = picked[gk] || []).push(String(v[COLS.M - 1])); }
        var k = String(v[COLS.I - 1] || ""); if (k.indexOf(b.key + "/") === 0) lastRow = Math.max(lastRow, i + 1);
      });
      selected = { bundle: b, lastRow: lastRow, depth: depthOf(g[b.row - 1]) };
      render(selected, VinCore.optionalChoices(catalog, b.code, picked));
    });
  }).catch(fail);
}
function depthOf(v) { var s = String(v[COLS.B - 1] || ""); var m = /^(\s*)/.exec(s); return Math.round(m[1].length / 6) + (s.indexOf("└") >= 0 ? 0 : 0); }

function addOptional(group, option) {
  if (!selected) return;
  busy = true;
  var s = selected;
  Excel.run(function (ctx) {
    var q = ctx.workbook.worksheets.getItem("Quote");
    return loadCatalog(ctx).then(function () {
      var plan = VinCore.planAddOption(catalog, s.bundle.code, group, option, s.depth + 1);
      var at = s.lastRow + 1;
      q.getRange(at + ":" + (at + plan.length - 1)).insert(Excel.InsertShiftDirection.down);
      return writePlan(ctx, q, at, plan, s.bundle.row, { insertBefore: 0 });
    }).then(function () { return refreshChoices(ctx); });
  }).then(function () { status("Added to " + s.bundle.name + "."); })
    .catch(fail).then(function () { busy = false; });
}

// ---------- UI helpers
function render(sel, choices) {
  var el = document.getElementById("options");
  if (!sel) { el.innerHTML = '<p class="hint">Select a row of a bundle to see optional items you can add.</p>'; return; }
  var html = "<h3>" + esc(sel.bundle.name) + "</h3>";
  if (!choices.length) html += '<p class="hint">Nothing optional left to add.</p>';
  var lastGroup = null;
  choices.forEach(function (c) {
    if (c.groupName !== lastGroup) { html += "<h4>" + esc(c.groupName) + "</h4>"; lastGroup = c.groupName; }
    html += '<button class="add" data-g="' + esc(c.group) + '" data-o="' + esc(c.option) + '">+ ' + esc(c.name) +
            ' <span>$' + c.price.toLocaleString() + "</span></button>";
  });
  el.innerHTML = html;
  Array.prototype.forEach.call(el.querySelectorAll("button.add"), function (b) {
    b.onclick = function () { addOptional(b.getAttribute("data-g"), b.getAttribute("data-o")); };
  });
}
function status(t) { document.getElementById("status").textContent = t; }
function fail(err) { status("Error: " + (err && err.message ? err.message : err)); console.error(err); busy = false; }
function esc(s) { return String(s).replace(/[&<>"]/g, function (c) { return { "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[c]; }); }

// ---------- Send to Salesforce (option A: the panel creates the quote, then shows its number in the sheet)
var SF = {
  login: "https://hsrlm.my.salesforce.com",
  clientId: "3MVG9Gm6vbdjgMWRZbFzmgIqqj6KzY0Sx134hAzsnXfq_D0c53eL16tyUQcTyKUyDaJIcS70cOH9yVThgSQ9j",
  redirect: "https://hirenvshah123.github.io/vin-configurator/auth.html",
  api: "/services/data/v66.0",
  opportunityId: "006a500000oMMTJAA4",      // POC: quotes are created on the "VIN Excel Configurator Test" opportunity
  pricebookId: "01sa50000009BIzAAM",
  token: null, instance: null
};

function b64url(bytes) {
  var s = ""; new Uint8Array(bytes).forEach(function (b) { s += String.fromCharCode(b); });
  return btoa(s).replace(/\+/g, "-").replace(/\//g, "_").replace(/=+$/, "");
}
function randomText(n) { var a = new Uint8Array(n); crypto.getRandomValues(a); return b64url(a); }

// Sign in once per Excel session (Salesforce login window; nothing is stored on disk).
function signIn() {
  if (SF.token) return Promise.resolve();
  var verifier = randomText(48), state = randomText(12);
  return crypto.subtle.digest("SHA-256", new TextEncoder().encode(verifier)).then(function (h) {
    var url = SF.redirect + "?start=1&login=" + encodeURIComponent(SF.login) + "&client_id=" + encodeURIComponent(SF.clientId) +
              "&challenge=" + b64url(h) + "&state=" + state;
    return new Promise(function (resolve, reject) {
      Office.context.ui.displayDialogAsync(url, { height: 70, width: 40 }, function (res) {
        if (res.status !== Office.AsyncResultStatus.Succeeded) { reject(new Error("Could not open the sign-in window: " + res.error.message)); return; }
        var dlg = res.value;
        dlg.addEventHandler(Office.EventType.DialogMessageReceived, function (arg) {
          dlg.close();
          var m = JSON.parse(arg.message);
          if (!m.code || m.state !== state) { reject(new Error("Sign-in cancelled or failed: " + (m.error_description || m.error || "no code"))); return; }
          resolve(m.code);
        });
        dlg.addEventHandler(Office.EventType.DialogEventReceived, function () { reject(new Error("Sign-in window closed.")); });
      });
    });
  }).then(function (code) {
    var body = new URLSearchParams({ grant_type: "authorization_code", code: code, client_id: SF.clientId,
                                     redirect_uri: SF.redirect, code_verifier: verifier });
    return fetch(SF.login + "/services/oauth2/token", { method: "POST", body: body,
      headers: { "Content-Type": "application/x-www-form-urlencoded" } });
  }).then(function (r) { return r.json(); }).then(function (t) {
    if (!t.access_token) throw new Error("Token request failed: " + (t.error_description || t.error || JSON.stringify(t)));
    SF.token = t.access_token; SF.instance = t.instance_url;
  });
}

function sf(path, method, body) {
  return fetch(SF.instance + SF.api + path, { method: method || "GET",
    headers: { "Authorization": "Bearer " + SF.token, "Content-Type": "application/json" },
    body: body ? JSON.stringify(body) : undefined
  }).then(function (r) {
    return r.text().then(function (t) {
      var j = t ? JSON.parse(t) : {};
      if (r.status === 401) { SF.token = null; throw new Error("Salesforce session expired - click Send again to sign in."); }
      if (!r.ok) throw new Error((Array.isArray(j) && j[0] ? j[0].message : JSON.stringify(j)));
      return j;
    });
  });
}
function soql(q) { return sf("/query?q=" + encodeURIComponent(q)); }
function wait(ms) { return new Promise(function (r) { setTimeout(r, ms); }); }

function sendToSalesforce() {
  if (busy) return;
  busy = true; setSendEnabled(false);
  var built, quoteId;
  Excel.run(function (ctx) {
    var q = ctx.workbook.worksheets.getItem("Quote");
    return readGrid(ctx, q).then(function (g) { built = VinCore.buildPst(g, T.R0, "PENDING"); });
  }).then(function () {
    if (built.problems.length) throw new Error("Fix these first:\n" + built.problems.join("\n"));
    status("Signing in to Salesforce…");
    return signIn();
  }).then(function () {
    status("Creating the quote…");
    var d = new Date(), stamp = d.toISOString().slice(0, 10) + " " + d.toTimeString().slice(0, 5);
    return sf("/sobjects/Quote", "POST", { Name: "Excel quote " + stamp, OpportunityId: SF.opportunityId, Pricebook2Id: SF.pricebookId });
  }).then(function (r) {
    quoteId = r.id;
    built.payload.graph.records[0].record.attributes.id = quoteId;
    status("Adding " + built.lines + " lines…");
    return sf("/connect/rev/sales-transaction/actions/place", "POST", built.payload);
  }).then(function (res) {
    if (!res || res.isSuccess === false || (res.errorResponse && res.errorResponse.length))
      throw new Error("Salesforce rejected the lines: " + JSON.stringify((res && res.errorResponse) || res));
    // the lines are written by Salesforce in the background; wait until they are all there (max ~40 s)
    var tries = 0;
    function poll() {
      return soql("SELECT COUNT() FROM QuoteLineItem WHERE QuoteId='" + quoteId + "'").then(function (c) {
        if (c.totalSize >= built.lines || ++tries > 20) return c.totalSize;
        return wait(2000).then(poll);
      });
    }
    return poll();
  }).then(function (count) {
    return soql("SELECT QuoteNumber, TotalPrice FROM Quote WHERE Id='" + quoteId + "'").then(function (r) {
      var rec = r.records[0];
      return showQuote(rec.QuoteNumber, quoteId, rec.TotalPrice, count, built.lines);
    });
  }).catch(fail).then(function () { busy = false; setSendEnabled(true); });
}

// Write the quote number big and bold at the top of the Quote sheet, linked to the Salesforce record.
function showQuote(number, id, total, count, expected) {
  var link = SF.instance.replace(".my.salesforce.com", ".lightning.force.com") + "/lightning/r/Quote/" + id + "/view";
  return Excel.run(function (ctx) {
    var q = ctx.workbook.worksheets.getItem("Quote");
    var big = q.getRange("E1");
    big.values = [["Salesforce Quote " + number]];
    big.hyperlink = { address: link, textToDisplay: "Salesforce Quote " + number };
    big.format.font.set({ name: "Arial", size: 20, bold: true, color: "#1F3864", underline: "None" });
    q.getRange("1:1").format.rowHeight = 30;
    var info = q.getRange("H1");
    info.values = [["Total $" + Number(total || 0).toLocaleString() + "  ·  " + count + " lines  ·  sent " + new Date().toLocaleTimeString()]];
    info.format.font.set({ name: "Arial", size: 10, bold: false, color: "#375623" });
    return ctx.sync();
  }).then(function () {
    var ok = count >= expected;
    document.getElementById("quote").innerHTML = '<div class="qnum">Quote ' + esc(number) + '</div>' +
      '<div>' + count + " of " + expected + " lines · total $" + Number(total || 0).toLocaleString() + "</div>" +
      '<a href="' + esc(link) + '" target="_blank">Open in Salesforce</a>';
    status(ok ? "Quote " + number + " created in Salesforce." : "Quote " + number + " created, but only " + count + " of " + expected + " lines arrived - check it in Salesforce.");
  });
}
function setSendEnabled(on) { var b = document.getElementById("send"); if (b) { b.disabled = !on; b.textContent = on ? "Send to Salesforce" : "Sending…"; } }

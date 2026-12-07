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

  return { index: index, otherChoicesText: otherChoicesText, availableText: availableText, planNewLine: planNewLine, optionalChoices: optionalChoices, planAddOption: planAddOption,
           rootByName: rootByName, rootByCode: rootByCode, groupsOf: groupsOf, fill: fill };
})();
if (typeof module !== "undefined") module.exports = VinCore;

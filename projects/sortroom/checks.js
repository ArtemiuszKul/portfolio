/*
 * The rules of the CRM. No interface code here:
 *   Checks.analyse(table)              errors inside one file
 *   Checks.verify(now, before, meta)   can this system export be trusted
 *   Checks.compare(rows, db)           client's file against the system
 */
(function () {
  "use strict";

  var VAT_RATES = [0, 5, 8, 23]; // Poland
  var BIG_JUMP = 0.5; // a price change above 50% is worth a question

  function empty(v) {
    return v === undefined || v === null || String(v).trim() === "";
  }
  function round2(n) {
    return Math.round(n * 100) / 100;
  }

  function eanDigit(twelve) {
    var sum = 0;
    for (var i = 0; i < 12; i++) sum += Number(twelve[i]) * (i % 2 ? 3 : 1);
    return (10 - (sum % 10)) % 10;
  }
  function eanOk(v) {
    var s = String(v).trim();
    return /^\d{13}$/.test(s) && eanDigit(s) === Number(s[12]);
  }

  // What a column holds, judged by its header (English, Polish, Russian).
  function kinds(columns) {
    var used = false;
    return columns.map(function (name) {
      var h = String(name).trim().toLowerCase();
      if (!used && /^(id|nr|no\.?|sku|index|indeks|kod|code|symbol|numer|№|номер|артикул|код)$/.test(h)) {
        used = true;
        return "id";
      }
      if (/ean|barcode|kod kreskowy|штрих/.test(h)) return "ean";
      if (/mail|почта/.test(h)) return "mail";
      if (/(vat|ндс).*%|vat rate|stawka|ставка/.test(h)) return "rate";
      if (/gross|brutto|брутто/.test(h)) return "gross";
      if (/price|cena|цена/.test(h)) return "price";
      if (/^(net|netto|нетто)( |,|$)/.test(h)) return "net";
      if (/^(vat|ндс)( |,|$)/.test(h)) return "vat";
      if (/(^|\s)id(\s|$)/.test(h)) return "ref";
      if (/date|data|дата/.test(h)) return "date";
      return "";
    });
  }

  function median(list) {
    var s = list.slice().sort(function (a, b) { return a - b; });
    return s.length ? s[Math.floor(s.length / 2)] : 0;
  }

  /* Every problem is { type, col, row, value }. row is an index in table.rows. */
  function analyse(table) {
    var found = [];
    var rows = table.rows;
    var kind = kinds(table.columns);
    function add(type, col, row, value) {
      found.push({ type: type, col: col, row: row, value: value });
    }

    table.columns.forEach(function (name, c) {
      var filled = 0;
      var numbers = [];
      rows.forEach(function (r) {
        if (empty(r[c])) return;
        filled++;
        if (typeof r[c] === "number") numbers.push(r[c]);
      });
      var mostlyFilled = filled / rows.length >= 0.7;
      var numeric = filled > 3 && numbers.length / filled >= 0.8 && kind[c] !== "id" && kind[c] !== "ref" && kind[c] !== "ean";
      var mid = numeric && numbers.length > 20 ? median(numbers) : 0;

      if (kind[c] === "id") {
        var seen = new Map();
        rows.forEach(function (r, i) {
          if (empty(r[c])) return;
          var key = String(r[c]).trim();
          if (!seen.has(key)) seen.set(key, []);
          seen.get(key).push(i);
        });
        seen.forEach(function (list) {
          if (list.length > 1) list.forEach(function (i) { add("dupId", c, i, rows[i][c]); });
        });
      }

      rows.forEach(function (r, i) {
        var v = r[c];
        if (empty(v)) {
          if (mostlyFilled) add("empty", c, i, "");
          return;
        }
        if (kind[c] === "ean" && !eanOk(v)) add("ean", c, i, v);
        if (kind[c] === "mail" && !/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(String(v).trim())) add("mail", c, i, v);
        if (kind[c] === "rate" && typeof v === "number" && VAT_RATES.indexOf(v > 0 && v < 1 ? round2(v * 100) : v) < 0) add("rate", c, i, v);
        if (numeric && typeof v === "string") add("text", c, i, v);
        if (kind[c] === "price" && typeof v === "number" && v <= 0) add("zero", c, i, v);
        else if (mid > 0 && kind[c] !== "rate" && typeof v === "number" && v > mid * 20) add("outlier", c, i, v);
        if (typeof v === "string") {
          if (/[ÃÄÅ][\u0080-\u00bf‚™„ž›œ³]|\ufffd/.test(v)) add("broken", c, i, v);
          else if (/^\s|\s$|\s{2,}/.test(v)) add("spaces", c, i, v);
        }
      });
    });

    var net = kind.indexOf("net"), vat = kind.indexOf("vat"), gross = kind.indexOf("gross");
    if (net >= 0 && vat >= 0 && gross >= 0) {
      rows.forEach(function (r, i) {
        if (typeof r[net] === "number" && typeof r[vat] === "number" && typeof r[gross] === "number" && Math.abs(r[net] + r[vat] - r[gross]) > 0.01) add("sum", gross, i, r[gross]);
      });
    }

    var lines = new Set();
    rows.forEach(function (r, i) {
      var key = JSON.stringify(r);
      if (lines.has(key)) add("dupRow", 0, i, r[0]);
      lines.add(key);
    });

    var groups = {};
    var bad = new Map(); // row -> problem types
    found.forEach(function (f) {
      (groups[f.type] = groups[f.type] || []).push(f);
      if (!bad.has(f.row)) bad.set(f.row, []);
      if (bad.get(f.row).indexOf(f.type) < 0) bad.get(f.row).push(f.type);
    });
    return {
      total: rows.length,
      columns: table.columns.length,
      found: found,
      bad: bad,
      groups: Object.keys(groups).map(function (type) { return { type: type, list: groups[type] }; })
        .sort(function (a, b) { return b.list.length - a.list.length; }),
    };
  }

  function sumOf(table, c) {
    return round2(table.rows.reduce(function (s, r) { return s + (typeof r[c] === "number" ? r[c] : 0); }, 0));
  }

  /* before = the previous export of the same table; meta = { hours, sumCol, total } */
  function verify(now, before, meta) {
    var report = analyse(now);
    var out = [];
    function put(key, status, data) {
      out.push({ key: key, status: status, data: data || {} });
    }
    function count(type) {
      var g = report.groups.filter(function (x) { return x.type === type; })[0];
      return g ? g.list.length : 0;
    }
    function byId(table) {
      var m = new Map();
      table.rows.forEach(function (r) { m.set(String(r[0]), r); });
      return m;
    }

    var missing = before.columns.filter(function (c) { return now.columns.indexOf(c) < 0; });
    put("columns", missing.length ? "fail" : "ok", { n: now.columns.length, missing: missing.join(", ") });

    var delta = (now.rows.length - before.rows.length) / before.rows.length;
    put("rows", Math.abs(delta) > 0.2 ? "fail" : Math.abs(delta) > 0.05 ? "warn" : "ok", { a: before.rows.length, b: now.rows.length, delta: delta });

    var total = sumOf(now, meta.sumCol);
    if (meta.total !== undefined) put("total", Math.abs(total - meta.total) > 0.01 ? "fail" : "ok", { a: meta.total, b: total, diff: round2(meta.total - total) });

    put("fresh", meta.hours > 24 ? "warn" : "ok", { hours: meta.hours });

    var ids = byId(now);
    var old = byId(before);
    var gone = [];
    old.forEach(function (r, id) { if (!ids.has(id)) gone.push(id); });
    put("gone", gone.length ? "warn" : "ok", { n: gone.length, ids: gone });

    put("unique", count("dupId") ? "warn" : "ok", { n: count("dupId") });

    if (meta.jumps) {
      var jumps = [];
      ids.forEach(function (r, id) {
        var p = old.get(id);
        var a = p && p[meta.sumCol], b = r[meta.sumCol];
        if (typeof a === "number" && typeof b === "number" && a > 0 && b > 0 && Math.abs(b - a) / a > BIG_JUMP) jumps.push({ id: id, a: a, b: b });
      });
      put("jumps", jumps.length ? "warn" : "ok", { n: jumps.length, list: jumps });
    }
    if (meta.sums) put("sums", count("sum") ? "warn" : "ok", { n: count("sum") });
    put("letters", count("broken") ? "warn" : "ok", { n: count("broken") });

    var fails = out.filter(function (x) { return x.status === "fail"; }).length;
    var warns = out.filter(function (x) { return x.status === "warn"; }).length;
    return { checks: out, fails: fails, warns: warns, verdict: fails ? "hold" : warns ? "notes" : "ok" };
  }

  /*
   * rows: [{ row, id, name, price, vat, ean }], db: Map id -> record of the same shape.
   * Result: list of decisions. use = put into the template, keep = leave the system value, ask = question for the client.
   */
  function compare(rows, db, same) {
    var out = [];
    var count = {};
    rows.forEach(function (r) { if (r.id) count[r.id] = (count[r.id] || 0) + 1; });

    rows.forEach(function (r) {
      function put(kind, reason, diffs, extra) {
        var item = { row: r.row, id: r.id, name: r.name, kind: kind, reason: reason, diffs: diffs, canUse: true, decision: kind === "ask" || kind === "new" ? "ask" : "use" };
        Object.keys(extra || {}).forEach(function (k) { item[k] = extra[k]; });
        item.key = r.row + "-" + (diffs[0] ? diffs[0].field : "row");
        out.push(item);
      }
      function diffsWith(sys) {
        return ["name", "price", "vat", "ean"].filter(function (f) { return !empty(r[f]) && !same(r[f], sys[f]); })
          .map(function (f) { return { field: f, from: sys[f], to: r[f] }; });
      }

      if (!r.id) {
        put("new", "new", ["price", "vat", "ean"].filter(function (f) { return !empty(r[f]); }).map(function (f) { return { field: f, from: "", to: r[f] }; }), { isNew: true });
        return;
      }
      var sys = db.get(r.id);
      if (!sys) {
        // Two swapped or mistyped digits, or the same barcode: suggest the closest record.
        var near = null;
        db.forEach(function (rec) { if (!near && !empty(r.ean) && rec.ean === r.ean) near = rec; });
        put("ask", "unknown", near ? diffsWith(near).filter(function (d) { return d.field !== "name"; }) : [], { near: near, canUse: !!near });
        return;
      }
      if (count[r.id] > 1) {
        put("ask", "twice", diffsWith(sys), { twin: r.id });
        return;
      }
      var before = out.length;
      diffsWith(sys).forEach(function (d) {
        if (d.field === "price" && Math.abs(d.to - d.from) / d.from > BIG_JUMP) put("ask", "jump", [d], { times: d.to / d.from });
        else if (d.field === "vat" && VAT_RATES.indexOf(d.to) < 0) put("ask", "rate", [d], { canUse: false });
        else if (d.field === "ean" && !eanOk(d.to)) put("ask", "ean", [d], { canUse: false });
        else put("change", "", [d]);
      });
      if (empty(r.vat)) put("ask", "noVat", [{ field: "vat", from: sys.vat, to: "" }], { canUse: false });
      if (out.length === before) put("same", "", []);
    });
    return out;
  }

  window.Checks = { analyse: analyse, verify: verify, compare: compare, eanDigit: eanDigit, eanOk: eanOk, VAT_RATES: VAT_RATES };
})();

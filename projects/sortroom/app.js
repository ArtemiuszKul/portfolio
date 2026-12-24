/*
 * Sortroom, the interface. State lives in S, every change calls render().
 * Rules are in checks.js, demo data in data.js, Excel files in xlsx.js.
 */
(function () {
  "use strict";

  const D = window.DATA;
  const C = window.Checks;
  const X = window.Xlsx;
  const $ = (s, root) => (root || document).querySelector(s);
  const $$ = (s, root) => Array.from((root || document).querySelectorAll(s));

  // ---- Text and numbers ------------------------------------------------------
  const LOCALE = { en: "en-GB", pl: "pl-PL", ru: "ru-RU" };
  const lang = () => window.i18n.lang;
  const fill = (s, v) => String(s).replace(/\{(\w+)\}/g, (m, k) => (v && k in v ? v[k] : m));
  const t = (key, v) => fill(window.i18n.t(key), v);
  const tr = (x) => (x && typeof x === "object" ? x[lang()] : x);
  const num = (n, min, max) => new Intl.NumberFormat(LOCALE[lang()], { minimumFractionDigits: min || 0, maximumFractionDigits: max === undefined ? min || 0 : max }).format(n);
  const money = (n) => num(n, 2);
  const many = (n, word) => {
    const forms = window.i18n.t("n." + word);
    return num(n) + " " + (forms[new Intl.PluralRules(LOCALE[lang()]).select(n)] || forms.other);
  };
  const dayFrom = (offset, opts) => {
    const d = new Date();
    d.setDate(d.getDate() + offset);
    return new Intl.DateTimeFormat(LOCALE[lang()], opts || { day: "numeric", month: "long" }).format(d);
  };
  const upper = (s) => s.charAt(0).toUpperCase() + s.slice(1);

  // Templates that escape every inserted value unless it is markup made by html`` itself.
  class Raw { constructor(s) { this.s = s; } }
  const esc = (s) => String(s).replace(/&/g, "&amp;").replace(/</g, "&lt;").replace(/>/g, "&gt;").replace(/"/g, "&quot;").replace(/'/g, "&#39;");
  const put = (v) => (v === null || v === undefined || v === false || v === true ? "" : Array.isArray(v) ? v.map(put).join("") : v instanceof Raw ? v.s : esc(v));
  const html = (parts, ...values) => new Raw(parts.reduce((out, p, i) => out + put(values[i - 1]) + p));
  const tHtml = (key, map) => String(window.i18n.t(key)).split(/(\{\w+\})/).map((p) => (/^\{\w+\}$/.test(p) ? map[p.slice(1, -1)] : p));

  const ICON = {
    today: '<path d="M4 11.5 12 5l8 6.5V19a1 1 0 0 1-1 1h-4.5v-5h-5v5H5a1 1 0 0 1-1-1z"/>',
    mail: '<rect x="3.5" y="5.5" width="17" height="13" rx="3"/><path d="m4.5 8 7.5 5.5L19.5 8"/>',
    tasks: '<rect x="4" y="4.5" width="6.5" height="15" rx="2"/><rect x="13.5" y="4.5" width="6.5" height="9" rx="2"/>',
    imports: '<path d="M12 4v10.5m0 0-4-4m4 4 4-4M5 16.5V18a2 2 0 0 0 2 2h10a2 2 0 0 0 2-2v-1.5"/>',
    templates: '<rect x="4" y="4.5" width="16" height="15" rx="3"/><path d="M4 9.5h16M4 14.5h16M9.5 4.5v15"/>',
    security: '<path d="M12 3.5 5 6v5.5c0 4.3 2.9 7.4 7 9 4.1-1.6 7-4.7 7-9V6z"/><path d="m9 11.8 2.2 2.2 3.9-4.2"/>',
    file: '<path d="M7 3.5h7L18.5 8v11a1.5 1.5 0 0 1-1.5 1.5H7A1.5 1.5 0 0 1 5.5 19V5A1.5 1.5 0 0 1 7 3.5z"/><path d="M14 3.5V8h4.5"/>',
    down: '<path d="M12 4.5v10m0 0-3.8-3.8M12 14.5l3.8-3.8M5.5 19h13"/>',
    check: '<path d="m5.5 12.5 4.2 4.2 8.8-9.2"/>',
    ask: '<path d="M8.4 8.6a3.7 3.7 0 1 1 5.5 3.2c-1.3.7-1.9 1.5-1.9 3"/><path d="M12 18.6h.01"/>',
    stop: '<path d="M7 7l10 10M17 7 7 17"/>',
    back: '<path d="M14.5 5.5 8 12l6.5 6.5"/>',
    arrow: '<path d="M5 12h13m-4.5-4.5L18 12l-4.5 4.5"/>',
    plus: '<path d="M12 5.5v13M5.5 12h13"/>',
    more: '<path d="M5 12h.01M12 12h.01M19 12h.01" stroke-width="3"/>',
    fold: '<path d="m7 10 5 5 5-5"/>',
    pin: '<path d="M12 8v4.5l3 1.8"/><circle cx="12" cy="12" r="8"/>',
  };
  const icon = (name) => new Raw('<svg viewBox="0 0 24 24" aria-hidden="true">' + ICON[name] + "</svg>");

  // ---- State -----------------------------------------------------------------
  const VIEWS = ["today", "mail", "tasks", "imports", "templates", "security"];
  const newTask = (m) => ({ id: m.id, client: m.client, type: m.sort, title: m.task, due: m.due, file: m.file, bill: m.bill, steps: (m.steps || []).map((s, i) => ({ text: s, done: i < (m.done || 0) })), finished: false, waiting: false, items: null, tab: "template" });

  const S = {
    view: "today", param: "",
    mails: D.mails.map((m) => Object.assign({}, m)),
    queue: D.queue.slice(),
    tasks: D.mails.map(newTask),
    mailFilter: "all", cmpFilter: "all",
    imports: [
      { id: "products", when: "todayAt", time: "08:12", hours: 1 },
      { id: "customers", when: "todayAt", time: "08:12", hours: 1 },
      { id: "invoices", when: "yesterdayAt", time: "06:40", hours: 26 },
    ],
    uploads: [], openGroup: null, hold: {}, version: 0, loading: false, reading: false,
    tpl: { price: [{ id: "20417", val: "14,20" }, { id: "41055", val: "225" }], vat: [], name: [], ean: [], archive: [] },
    route: { mail: false, ask: false, file: false },
    todos: loadTodos(), sheet: null, open: {}, col: null, flash: null, fileError: "", near: null, goRow: null, tplFix: false,
  };

  function loadTodos() {
    try {
      const saved = JSON.parse(localStorage.getItem("sortroom-todo"));
      if (Array.isArray(saved)) return saved;
    } catch (e) {}
    return D.todos.map((x) => Object.assign({}, x));
  }
  function saveTodos() {
    try {
      localStorage.setItem("sortroom-todo", JSON.stringify(S.todos));
    } catch (e) {}
  }

  const mailBy = (id) => S.mails.find((m) => m.id === id);
  const taskBy = (id) => S.tasks.find((x) => x.id === id);
  const client = (x) => D.clients[x.client];

  // ---- System data -----------------------------------------------------------
  const COLS = {
    products: { en: ["ID", "Name", "Client", "Net price", "VAT %", "EAN"], pl: ["ID", "Nazwa", "Klient", "Cena netto", "VAT %", "EAN"], ru: ["ID", "Название", "Клиент", "Цена нетто", "НДС %", "EAN"] },
    customers: { en: ["ID", "Name", "City", "E-mail", "Payment, days"], pl: ["ID", "Nazwa", "Miasto", "E-mail", "Płatność, dni"], ru: ["ID", "Название", "Город", "E-mail", "Оплата, дней"] },
    invoices: { en: ["ID", "Number", "Client ID", "Date", "Net", "VAT", "Gross"], pl: ["ID", "Numer", "ID klienta", "Data", "Netto", "VAT", "Brutto"], ru: ["ID", "Номер", "ID клиента", "Дата", "Нетто", "НДС", "Брутто"] },
  };
  const productRow = (p) => [p.id, tr(p.name), D.clients[p.client].name, p.price, p.vat, p.ean];
  const memo = new Map();
  function cached(key, make) {
    const full = [key, lang(), S.version].join("|");
    if (!memo.has(full)) memo.set(full, make());
    return memo.get(full);
  }
  function tableOf(id, before) {
    const up = S.uploads.find((u) => u.id === id);
    if (up) return up.table;
    return cached("table" + id + !!before, () => {
      const rows = D[id + (before ? "Before" : "")];
      return { columns: COLS[id][lang()], rows: id === "products" ? rows.map(productRow) : rows };
    });
  }
  const reportOf = (id) => {
    const up = S.uploads.find((u) => u.id === id);
    if (up) return up.report || (up.report = C.analyse(up.table));
    return cached("report" + id, () => C.analyse(tableOf(id)));
  };
  function verifyOf(imp) {
    return cached("verify" + imp.id, () => {
      const col = { products: 3, customers: 4, invoices: 4 }[imp.id];
      const now = tableOf(imp.id);
      const meta = { hours: imp.hours, sumCol: col, jumps: imp.id === "products", sums: imp.id === "invoices" };
      if (imp.id === "products") meta.total = Math.round(now.rows.reduce((s, r) => s + (typeof r[3] === "number" ? r[3] : 0), 0) * 100) / 100;
      if (imp.id === "invoices") meta.total = D.invoiceTotal;
      return C.verify(now, tableOf(imp.id, true), meta);
    });
  }
  function verdictOf(imp) {
    const v = verifyOf(imp).verdict;
    if (S.hold[imp.id] === "hold") return "hold";
    if (S.hold[imp.id] === "release" && v === "hold") return "notes";
    return v;
  }
  const importName = (imp) => (imp.name ? imp.name : t("imp." + imp.id));
  const importTime = (imp) => (imp.name ? t("imp.now") : imp.when === "now" ? t("imp.now") : t("imp." + imp.when, { t: imp.time }));

  const dbKey = () => (verdictOf(S.imports[0]) === "hold" ? "Before" : "");
  const dbs = {};
  function db() {
    const k = dbKey();
    return dbs[k] || (dbs[k] = new Map(D["products" + k].map((p) => [p.id, p])));
  }

  // ---- Comparing a client's table with the system ------------------------------
  const sameValue = (a, b) => a === b || (a && b && a.en !== undefined && a.en === b.en);
  function itemsOf(task) {
    if (!task.file) return [];
    if (!task.items || task.dbKey !== dbKey()) {
      task.items = C.compare(D.files[task.file].rows, db(), sameValue);
      task.dbKey = dbKey();
    }
    return task.items;
  }
  const countOf = (task) => {
    const list = itemsOf(task);
    const n = (f) => list.filter(f).length;
    return { ask: n((i) => i.kind !== "same" && i.decision === "ask"), use: n((i) => i.kind !== "same" && i.decision === "use"), keep: n((i) => i.kind === "same" || i.decision === "keep") };
  };
  const show = (field, v) => (v === "" || v === undefined || v === null ? t("cmp.empty") : field === "price" ? (typeof v === "number" ? money(v) : v) : field === "vat" ? v + "%" : tr(v));

  function reasonOf(item) {
    const d = item.diffs[0];
    if (item.reason === "jump") {
      const x = item.times;
      if (x >= 2) return t("cmp.jumpUp", { x: num(x, 0, 1) });
      if (x <= 0.5) return t("cmp.jumpDown", { x: num(1 / x, 0, 1) });
      return t("cmp.jumpPct", { x: (x > 1 ? "+" : "−") + num(Math.abs(x - 1) * 100) });
    }
    if (item.reason === "rate") return t("cmp.rate", { x: d.to });
    if (item.reason === "ean") return t("cmp.ean13");
    if (item.reason === "noVat") return t("cmp.noVat");
    if (item.reason === "twice") return t("cmp.twice");
    if (item.reason === "unknown") return item.near ? t("cmp.unknown", { near: item.near.id + " " + tr(item.near.name) }) : t("cmp.unknown0");
    if (item.reason === "new") return t("cmp.isNew");
    if (item.kind === "same") return t("cmp.sameText");
    return "";
  }

  function templateOf(task) {
    const byId = new Map();
    const fresh = [];
    itemsOf(task).forEach((i) => {
      if (i.kind === "same" || i.decision !== "use") return;
      const values = {};
      i.diffs.forEach((d) => { values[d.field] = d.to; });
      if (i.isNew) return fresh.push(Object.assign({ name: i.name }, values));
      const id = i.near ? i.near.id : i.id;
      byId.set(id, Object.assign(byId.get(id) || { id: id }, values));
    });
    return { changes: Array.from(byId.values()), fresh: fresh };
  }
  const tplHead = () => ["ID", t("cmp.name"), t("cmp.price"), t("cmp.vat") + " %", "EAN"];
  const tplLine = (r) => [r.id || "", r.name ? tr(r.name) : "", r.price === undefined ? "" : r.price, r.vat === undefined ? "" : r.vat, r.ean || ""];

  // One list of questions for the letter and for its counter. Two rows with one ID are one question.
  function questionsOf(task) {
    const points = [];
    const twins = {};
    itemsOf(task).forEach((i) => {
      if (i.kind === "same" || i.decision !== "ask") return;
      const add = (key, v) => points.push({ key: i.twin ? "twin" + i.twin : i.key, text: t("letter." + key, v) });
      const d = i.diffs[0] || {};
      const v = { name: tr(i.name), id: i.id, row: i.row, from: show(d.field, d.from), to: show(d.field, d.to) };
      if (i.reason === "twice") {
        if (twins[i.id]) return;
        twins[i.id] = true;
        const both = itemsOf(task).filter((x) => x.twin === i.twin).map((x) => money(x.diffs[0].to));
        return add("twice", Object.assign(v, { a: both[0], b: both[1] }));
      }
      if (i.reason === "unknown") return i.near ? add("unknown", Object.assign(v, { near: i.near.id + ", " + tr(i.near.name) })) : add("unknown0", v);
      if (i.reason) return add(i.reason, v);
      add("other", Object.assign(v, { field: t("cmp." + d.field).toLowerCase() }));
    });
    return points;
  }

  /* The letter is made of parts: greeting, one part per question, signature. What a person has edited stays,
     separately for each language; untouched parts follow the decisions in the table.
     draft.q[key] = { text, base }: base is the generated wording the edit was made from. */
  function draftOf(task) {
    const all = task.draft || (task.draft = {});
    return all[lang()] || (all[lang()] = { q: {} });
  }
  function letterParts(task) {
    const d = draftOf(task);
    const list = questionsOf(task);
    const head = { file: D.files[task.file].name, changes: many(countOf(task).use, "changes") };
    const auto = { intro: t(list.length ? "letter.start" : "letter.clear", head), end: t("letter.end") };
    const now = new Set(list.map((q) => q.key));
    return {
      auto: auto,
      intro: d.intro === undefined ? auto.intro : d.intro,
      end: d.end === undefined ? auto.end : d.end,
      list: list.map((q) => {
        const e = d.q[q.key];
        return { key: q.key, auto: q.text, text: e ? e.text : q.text, fresh: e && e.base !== q.text ? q.text : "" };
      }),
      out: Object.keys(d.q).filter((k) => !now.has(k)).map((k) => ({ key: k, text: d.q[k].text })),
    };
  }
  function letterText(task) {
    const p = letterParts(task);
    const points = p.list.filter((q) => q.text.trim()).map((q, n) => n + 1 + ". " + q.text.trim()).join("\n");
    return [p.intro.trim(), points, p.end.trim()].filter(Boolean).join("\n\n");
  }
  function editLetter(task, part, value) {
    const d = draftOf(task);
    const p = letterParts(task);
    if (part === "intro" || part === "end") {
      if (value === p.auto[part]) delete d[part];
      else d[part] = value;
      return;
    }
    const q = p.list.find((x) => x.key === part);
    if (!q) return;
    if (value === q.auto) delete d.q[part];
    else d.q[part] = { text: value, base: d.q[part] ? d.q[part].base : q.auto };
  }

  // ---- Answers of the client ---------------------------------------------------
  // After "Send" the task remembers which questions were asked. A question is closed as soon as its row has a decision.
  const rowsOfQuestion = (task, key) => itemsOf(task).filter((i) => i.key === key || "twin" + i.twin === key);
  const pendingOf = (task) => {
    const asked = task.sent || [];
    return questionsOf(task).filter((q) => asked.includes(q.key));
  };
  // The demo answer to a question: words, the row it is about and the decision it leads to.
  function replyOf(task) {
    if (!task.waiting || !task.reply) return null;
    const q = pendingOf(task).find((x) => x.key === task.reply);
    if (!q) return null;
    const rows = rowsOfQuestion(task, q.key);
    const i = rows[rows.length - 1]; // of two prices with one ID the last one is right
    const d = i.diffs[0] || {};
    const use = i.canUse && ["twice", "unknown", "new", ""].includes(i.reason || "");
    const text = t("reply." + (i.reason === "unknown" && !i.near ? "unknown0" : i.reason || "other"), { from: show(d.field, d.from), to: show(d.field, d.to), near: i.near ? i.near.id : "" });
    return { item: i, value: use ? "use" : "keep", text: text, label: t(use ? "cmp.use" : "cmp.keep") + (d.field && !i.isNew ? " " + show(d.field, use ? d.to : d.from) : "") };
  }
  function nextReply(task) {
    const left = pendingOf(task);
    task.reply = left.length ? left[0].key : null;
    if (task.waiting && task.sent && !left.length) {
      task.waiting = false;
      toast(t("reply.allIn"));
    }
  }

  function decide(task, key, value, sure) {
    const item = itemsOf(task).find((i) => i.key === key);
    if (!item || item.kind === "same" || (value === "use" && !item.canUse)) return;
    // The ID in the file is unknown: the value would go to another product, so ask first.
    if (value === "use" && item.near && item.decision !== "use" && !sure) {
      S.near = key;
      render();
      return $('[data-key="nearyes"]').focus();
    }
    S.near = null;
    item.decision = value;
    // Two rows with one ID: only one of them can win.
    if (item.twin && value === "use") itemsOf(task).forEach((i) => { if (i.twin === item.twin && i !== item) i.decision = "keep"; });
    S.route.ask = true;
    // Decided by hand while we were waiting: that question is closed, the others stay.
    if (task.waiting && task.sent && (!task.reply || !pendingOf(task).some((q) => q.key === task.reply))) {
      if (task.reply || !pendingOf(task).length) nextReply(task);
    }
    S.flash = item.near ? item.near.id : item.id;
    // The row may leave the current filter: the focus goes to the next one, or back to the filter.
    const at = $$(".cmp-row").findIndex((r) => r.dataset.row === key);
    const inRow = document.activeElement.closest(".cmp-row");
    render();
    if (!inRow || $('.cmp-row[data-row="' + key + '"]')) return;
    const rows = $$(".cmp-row");
    (rows[Math.min(at, rows.length - 1)] || $('[data-do="cmp-filter"][aria-pressed="true"]')).focus();
  }

  // ---- Small pieces ------------------------------------------------------------
  const KIND = { quick: "quickLong", long: "longLong", data: "dataLong" };
  const WHY = { table: "whyTable", bill: "whyBill", question: "whyQuestion", stages: "whyStages" };
  const chip = (type) => html`<span class="chip">${t("mail." + type)}</span>`;
  const seg = (action, value, options, label) => html`<div class="seg" role="group" aria-label="${label}">${options.map((o) => html`<button type="button" data-do="${action}" data-val="${o[0]}" data-key="${action + o[0]}" aria-pressed="${String(value === o[0])}">${o[1]}${o[2] !== undefined && html`<b>${o[2]}</b>`}</button>`)}</div>`;
  const dueText = (days) => (days <= 0 ? t("tasks.today") : days === 1 ? t("tasks.tomorrow") : t("tasks.till", { d: dayFrom(days) }));
  const mailTime = (m) => (m.day === 0 ? m.time : dayFrom(m.day, { day: "numeric", month: "short" }));

  const billCheck = (b) => {
    const sum = Math.round(b.lines.reduce((s, l) => s + l[1] * l[2], 0) * 100) / 100;
    return { sum: sum, ok: Math.abs(sum - b.net) < 0.01 };
  };

  /* opts.numbers: row numbers of the client's file; opts.marks: { row: [columns] } still in question;
     opts.tight: hide columns without a single value; opts.flash: ID that has just changed */
  function paperSheet(head, lines, opts) {
    const cols = head.map((h, c) => c).filter((c) => !opts.tight || c === 0 || lines.some((r) => r[c] !== ""));
    const marks = opts.marks || {};
    return html`<div class="paper sheet-paper ${opts.marks ? "has-marks" : ""}" data-scroll="${opts.key}" tabindex="0" role="region" aria-label="${opts.label}"><table>
      <thead><tr><td class="no"></td>${cols.map((c) => html`<th scope="col" class="${c === 2 || c === 3 ? "n" : ""}">${head[c]}</th>`)}</tr></thead>
      <tbody>${lines.map((r, i) => {
        const no = opts.numbers ? opts.numbers[i] : i + 2;
        const hits = marks[no];
        return html`<tr class="${hits ? "is-marked" : ""} ${opts.flash && opts.flash === r[0] ? "flash" : ""}"><td class="no ${hits ? "is-mark" : ""}">${no}</td>${cols.map((c) => html`<td class="${c === 2 || c === 3 ? "n" : ""} ${hits && hits.includes(c) ? "hit" : ""}">${typeof r[c] === "number" && c === 2 ? money(r[c]) : r[c] === "" && hits && hits.includes(c) ? t("cmp.empty") : r[c]}</td>`)}</tr>`;
      })}</tbody></table></div>`;
  }
  const COL = { name: 1, price: 2, vat: 3, ean: 4 };
  function marksOf(task) {
    const out = {};
    itemsOf(task).forEach((i) => {
      if (i.kind === "same" || i.decision !== "ask") return;
      const cols = i.reason === "unknown" || i.isNew ? [0] : i.diffs.map((d) => COL[d.field]);
      out[i.row] = (out[i.row] || []).concat(cols);
    });
    return out;
  }
  const pair = (a, b, labels) => html`<span class="pair"><span><small>${labels ? labels[0] : t("cmp.inSystem")}</small>${a}</span><span class="to"><small>${labels ? labels[1] : t("cmp.inFile")}</small>${b}</span></span>`;

  const todoItem = (x, place, del) => html`<li class="${x.done ? "is-done" : ""}">
        <label><input type="checkbox" data-todo="${x.id}" data-key="${place}todo${x.id}" ${x.done && new Raw("checked")} /><span class="tick">${icon("check")}</span><span class="txt">${tr(x.text)}</span></label>
        ${del && html`<button type="button" class="ghost-x" data-do="todo-del" data-id="${x.id}" aria-label="${t("todo.remove")}: ${tr(x.text)}">${icon("stop")}</button>`}</li>`;
  // A folded block that stays open or closed between renders
  const fold = (key, title, body) => html`<details class="fold" data-fold="${key}" ${S.open[key] && new Raw("open")}><summary data-key="fold${key}">${title}${icon("fold")}</summary>${body}</details>`;
  function todoHtml() {
    const active = S.todos.filter((x) => !x.done);
    const done = S.todos.filter((x) => x.done);
    return html`<form class="add" data-form="todo"><input name="text" data-key="sadd" maxlength="140" autocomplete="off" placeholder="${t("todo.place")}" aria-label="${t("todo.place")}" /><button type="submit" class="round" aria-label="${t("todo.add")}">${icon("plus")}</button></form>
      ${active.length ? html`<ul class="todo">${active.map((x) => todoItem(x, "s", true))}</ul>` : html`<p class="quiet">${t("todo.none")}</p>`}
      ${done.length > 0 && fold("done", t("todo.done", { n: done.length }), html`<ul class="todo">${done.map((x) => todoItem(x, "s", true))}</ul>`)}
      <p class="quiet small">${t("todo.saved")}</p>`;
  }

  // ---- Views -------------------------------------------------------------------
  const V = {};

  V.today = function () {
    const open = S.tasks.filter((x) => !x.finished && !x.waiting);
    const tables = open.filter((x) => x.type === "data");
    const asks = tables.reduce((s, x) => s + countOf(x).ask, 0);
    const mails = S.mails.filter((m) => m.day === 0).length;
    const link = (href, text) => html`<a href="${href}">${text}</a>`;
    const mailLink = link("#/mail", many(mails, "mails"));
    const wait = [];
    tables.forEach((x) => {
      const c = countOf(x);
      wait.push({ href: "#/tasks/" + x.id, title: tr(x.title), who: client(x).name, note: html`${c.ask > 0 && html`<b class="hot">${many(questionsOf(x).length, "questions")}</b>`} ${many(c.use, "changes")}`, go: t("today.check") });
    });
    open.filter((x) => x.bill && !billCheck(D.bills[x.bill]).ok).forEach((x) => {
      wait.push({ href: "#/mail/" + x.id, title: t("today.billBad", { no: D.bills[x.bill].no }), who: client(x).name, note: "", go: t("today.open") });
    });
    S.imports.filter((i) => verdictOf(i) === "hold").forEach((i) => {
      wait.push({ href: "#/security/" + i.id, title: t("today.importHold", { name: importName(i) }), who: t("nav.security"), note: "", go: t("today.look") });
    });
    const lead = leadOf(tables, open);
    const rest = wait.filter((w) => !lead || w.href !== lead.href);
    const todos = S.todos.filter((x) => !x.done);
    const away = S.tasks.filter((x) => x.waiting && !x.finished);
    return html`<div class="today">
      <p class="hello">${tables.length ? tHtml("today.line", { mails: mailLink, tables: link("#/tasks", many(tables.length, "tables")), questions: link("#/tasks", many(asks, "rows")) }) : tHtml("today.calm", { mails: mailLink })}</p>
      <div class="today-col">${lead && leadBox(lead)}
      <section class="win wait"><div class="win-head"><h2>${t(lead ? "today.also" : "today.wait")}</h2></div>
        ${rest.length ? html`<ul class="lines">${rest.map((w) => html`<li><a class="line" href="${w.href}" data-nav data-key="w${w.href}"><span class="line-main"><strong>${w.title}</strong><span class="quiet">${w.who}</span></span><span class="line-note">${w.note}</span><span class="go">${w.go}</span></a></li>`)}</ul>` : html`<p class="quiet pad">${t("today.waitNone")}</p>`}</section></div>
      <div class="today-col">${away.length > 0 && html`<section class="win away"><div class="win-head"><h2>${t("reply.title")}</h2></div><ul class="lines">${away.map((x) => {
        const r = replyOf(x);
        const left = x.sent ? pendingOf(x).length : 1;
        return html`<li class="line"><span class="line-main"><strong>${client(x).name}</strong><span class="quiet">${t("reply.sentAt", { t: x.sentAt, questions: many(left, "questions") })}</span>${r && html`<span class="said">${client(x).person}: ${r.text}</span>`}</span>
          ${r ? html`<button type="button" class="btn" data-do="to-row" data-id="${x.id}" data-val="${r.item.key}" data-key="row${x.id}">${t("reply.toRow", { n: r.item.row })}</button>` : x.sent ? html`<button type="button" class="btn" data-do="reply" data-id="${x.id}" data-key="rep${x.id}">${t("reply.show")}</button>` : html`<a class="go" href="#/mail/${x.id}">${t("today.open")}</a>`}</li>`;
      })}</ul></section>`}
      <section class="win data-win"><div class="win-head"><h2>${t("today.data")}</h2></div>
        <ul class="lines">${S.imports.map((i) => html`<li><a class="line slim" href="#/security/${i.id}"><span class="line-main"><strong>${importName(i)}</strong><span class="quiet">${importTime(i)}</span></span>${state(verdictOf(i))}</a></li>`)}</ul></section>
      <section class="win todo-win"><div class="win-head"><h2>${t("head.todo")}</h2></div><div class="pad">
        ${todos.length ? html`<ul class="todo">${todos.slice(0, 2).map((x) => todoItem(x, "t"))}</ul>` : html`<p class="quiet">${t("todo.none")}</p>`}
        <button type="button" class="link small" data-do="todo" data-key="todoall">${t("today.allTodo", { n: todos.length })}</button></div></section></div>
    </div>`;
  };

  // The line to start with: a doubtful value from a client's table, then a wrong invoice, then a stopped export.
  function leadOf(tables, open) {
    const x = tables.find((k) => (k.id === "m1" ? !S.route.file : countOf(k).ask));
    if (x) {
      const asks = itemsOf(x).filter((i) => i.kind !== "same" && i.decision === "ask");
      const item = asks.find((i) => i.reason === "jump") || asks.find((i) => i.diffs.length && !i.isNew);
      const demo = x.id === "m1";
      const clear = !asks.length; // every question is settled, only the download is left
      const steps = [["#/mail/" + x.id, t("today.r1"), clear || (demo ? S.route.mail : !mailBy(x.id).unread)], ["#/tasks/" + x.id, t("today.r2", { rows: many(D.files[x.file].rows.length, "rows") }), clear || (demo && S.route.ask)], ["#/tasks/" + x.id, t("today.r3"), false]];
      const d = item && item.diffs[0];
      return { href: "#/tasks/" + x.id, who: client(x).name, what: D.files[x.file].name, steps: steps, item: item && { no: item.row, name: tr(item.name), pair: pair(show(d.field, d.from), show(d.field, d.to)), long: d.field === "ean" || d.field === "name", why: reasonOf(item), fate: t("today.fate") } };
    }
    const b = open.find((k) => k.bill && !billCheck(D.bills[k.bill]).ok);
    if (b) {
      const bill = D.bills[b.bill];
      return { href: "#/mail/" + b.id, who: client(b).name, what: bill.name, steps: [["#/mail/" + b.id, t("today.open"), false]], item: { no: "", name: bill.no, pair: pair(money(billCheck(bill).sum), money(bill.net), [t("bill.byLines"), t("bill.onBill")]), why: t("bill.badHint") } };
    }
    return null;
  }
  function leadBox(l) {
    const at = l.steps.findIndex((s) => !s[2]);
    const tab = (i) => (i === 2 ? new Raw('data-tab="template"') : "");
    return html`<section class="win lead"><p class="lead-who"><strong>${l.who}</strong><span class="quiet">${l.what}</span></p>
      ${l.item && html`<div class="excerpt ${l.item.long ? "is-long" : ""}"><span class="no is-mark">${l.item.no}</span><h2>${l.item.name}</h2>${l.item.pair}</div><div class="lead-why"><p>${l.item.why}</p>${l.item.fate && html`<p>${l.item.fate}</p>`}</div>`}
      <div class="lead-steps"><a class="btn btn-hot" href="${l.steps[at][0]}" data-nav data-key="lead" ${tab(at)}>${l.steps[at][1]}</a>
        <ol>${l.steps.map((s, i) => i !== at && html`<li class="${s[2] ? "is-done" : ""}"><a href="${s[0]}" ${tab(i)}>${icon(s[2] ? "check" : "arrow")}${s[1]}</a></li>`)}</ol></div></section>`;
  }

  const state = (v) => html`<span class="state state-${v}">${icon(v === "hold" ? "stop" : v === "ok" ? "check" : "ask")}<span>${t(v === "hold" ? "sec.hold" : v === "ok" ? "sec.sOk" : "sec.sWarn")}</span></span>`;

  V.mail = function () {
    const list = S.mails.filter((m) => S.mailFilter === "all" || m.sort === S.mailFilter);
    const chosen = mailBy(S.param);
    const m = list.includes(chosen) ? chosen : list[0];
    const n = (k) => S.mails.filter((x) => x.sort === k).length;
    return html`<div class="split mail ${S.param ? "has-detail" : ""}">
      <section class="win list-win"><div class="win-head">${seg("mail-filter", S.mailFilter, [["all", t("mail.all")], ["quick", t("mail.quick"), n("quick")], ["long", t("mail.long"), n("long")], ["data", t("mail.data"), n("data")]], t("cmp.kinds"))}</div>
        <div class="win-body" data-scroll="mails"><ul class="mails">${list.map((x) => html`<li><a href="#/mail/${x.id}" data-nav data-open data-key="m${x.id}" class="${x === m ? "is-on" : ""} ${x.unread ? "is-new" : ""} ${taskBy(x.id).finished ? "is-done" : ""}" ${x === m && new Raw('aria-current="true"')}>
          <span class="who">${client(x).name}</span><time>${mailTime(x)}</time><span class="subj">${tr(x.subject)}</span>${x.sorting ? html`<span class="chip">${t("mail.reading")}</span>` : chip(x.sort)}</a></li>`)}</ul>
          ${!list.length && html`<p class="quiet pad">${t("mail.none")}</p>`}</div>
        <div class="win-foot"><button type="button" class="btn wide" data-do="check-mail" data-key="checkmail">${t("head.check")}<kbd>C</kbd></button></div></section>
      ${m ? mailDetail(m) : html`<section class="win "></section>`}
    </div>`;
  };

  function mailDetail(m) {
    const who = client(m);
    const task = taskBy(m.id);
    return html`<section class="win detail" aria-label="${tr(m.subject)}">
      <div class="win-body pad-l" data-scroll="mail-${m.id}">
        <a class="back" href="#/mail">${icon("back")}${t("head.back")}</a>
        <header class="msg-head"><h2>${tr(m.subject)}</h2><p><strong>${who.person}</strong>, ${who.name} <span class="quiet">${who.mail}</span></p><time class="quiet">${m.day === 0 ? m.time : dayFrom(m.day) + ", " + m.time}</time></header>
        <div class="msg-body">${tr(m.body).split("\n\n").map((p) => html`<p>${p}</p>`)}<p>${who.person}</p></div>
        ${m.file && fileBox(m)}${m.bill && billBox(m)}
        ${m.sorting ? html`<p class="sorted">${t("mail.reading")}</p>` : html`<div class="sorted"><span>${t("mail.sorted")}</span>
          ${m.sort === "data" || m.bill ? html`<strong>${t("mail." + KIND[m.sort])}</strong>` : seg("resort", m.sort, [["quick", t("mail.quickLong")], ["long", t("mail.longLong")]], t("mail.sorted"))}
          <span>${t("mail.why")}: ${t("mail." + WHY[m.why])}</span></div>`}
      </div>
      <div class="win-foot">${m.file ? html`<a class="btn btn-hot" href="#/tasks/${m.id}">${t("mail.compare")}</a>` : !m.bill && html`<button type="button" class="btn btn-hot" data-do="open-task" data-id="${m.id}">${t("mail.openTask")}</button>`}
        ${m.bill && !billCheck(D.bills[m.bill]).ok && html`<button type="button" class="btn btn-hot" data-do="bill-ask" data-id="${m.id}">${t("bill.ask")}</button>`}
        ${m.bill && html`<button type="button" class="btn ${billCheck(D.bills[m.bill]).ok ? "btn-hot" : ""}" data-do="bill-file" data-id="${m.id}">${t("bill.toExcel")}</button>`}
        <button type="button" class="btn" data-do="to-todo" data-id="${m.id}">${t("mail.toTodo")}</button>
        <button type="button" class="btn push" data-do="finish" data-id="${m.id}" data-key="finish">${task.finished ? t("mail.undone") : t("mail.done")}<kbd>E</kbd></button></div></section>`;
  }

  function fileBox(m) {
    const f = D.files[m.file];
    // Five lines of the file around the first one in question, with their own numbers
    const marks = marksOf(taskBy(m.id));
    const first = f.rows.findIndex((r) => marks[r.row]);
    const from = Math.max(0, Math.min(first - 2, f.rows.length - 5));
    const part = f.rows.slice(from, from + 5);
    return html`<section class="attach" aria-label="${t("mail.file")}"><p class="attach-name">${icon("file")}<strong>${f.name}</strong><span class="quiet">${t("mail.rowsOf", { a: part[0].row, b: part[part.length - 1].row, n: many(f.rows.length, "rows") })}</span><button type="button" class="link" data-do="file-get" data-id="${m.file}">${t("mail.download")}</button></p>
      ${paperSheet(tplHead(), part.map(tplLine), { key: "att" + m.id, label: f.name, numbers: part.map((r) => r.row), marks: marks })}</section>`;
  }

  function billBox(m) {
    const b = D.bills[m.bill];
    const c = billCheck(b);
    const date = (d) => dayFrom(d, { day: "2-digit", month: "2-digit", year: "numeric" });
    const fields = [[t("bill.invoice"), b.no], [t("bill.seller"), b.seller], [t("bill.issued"), date(b.days)], [t("bill.due"), date(b.due)], [t("bill.net"), money(b.net), !c.ok], [t("bill.vat"), money(b.vat)], [t("bill.gross"), money(b.gross)]];
    return html`<section class="attach" aria-label="${t("mail.file")}"><p class="attach-name">${icon("file")}<strong>${b.name}</strong></p><div class="bill">
      <div class="paper bill-paper"><p class="bill-no">${t("bill.invoice")} ${b.no}</p><p class="bill-who"><span>${t("bill.seller")}<br /><b>${b.seller}</b></span><span>${t("bill.buyer")}<br /><b>${client(m).name}</b></span></p>
        <table><thead><tr><th scope="col">${t("bill.item")}</th><th scope="col">${t("bill.qty")}</th><th scope="col">${t("bill.price")}</th><th scope="col">${t("bill.sum")}</th></tr></thead>
        <tbody>${b.lines.map((l) => html`<tr><td>${tr(l[0])}</td><td>${l[1]}</td><td>${money(l[2])}</td><td>${money(l[1] * l[2])}</td></tr>`)}</tbody>
        <tfoot><tr class="${c.ok ? "" : "is-bad"}"><td colspan="3">${t("bill.net")}</td><td>${money(b.net)}</td></tr><tr><td colspan="3">${t("bill.vat")}</td><td>${money(b.vat)}</td></tr><tr><td colspan="3"><b>${t("bill.gross")}</b></td><td><b>${money(b.gross)}</b></td></tr></tfoot></table></div>
      <div class="bill-read">${!c.ok && html`<div class="gap"><strong>${t("bill.gap", { d: money(Math.abs(c.sum - b.net)) })}</strong><span>${t("bill.bad", { a: money(c.sum), b: money(b.net) })}. ${t("bill.badHint")}</span></div>`}<h3>${t("bill.read")}</h3><dl>${fields.map((f) => html`<div class="${f[2] ? "is-bad is-mark" : ""}"><dt>${f[0]}</dt><dd>${f[1]}</dd></div>`)}</dl>
        ${c.ok && html`<p class="note note-ok">${icon("check")}<span>${t("bill.good")}</span></p>`}</div></div></section>`;
  }

  V.tasks = function () {
    const task = taskBy(S.param);
    if (task && task.type === "data") return compareView(task);
    const listOf = (type) => S.tasks.filter((x) => x.type === type && !x.finished);
    const openCol = S.col === null ? ["data", "quick", "long"].find((k) => listOf(k).length) : S.col;
    const col = (type) => {
      const list = listOf(type);
      const on = openCol === type;
      return html`<section class="win col col-${type} ${on ? "is-open" : ""}"><div class="win-head"><h2>${t("tasks." + type)}</h2><span class="tag">${list.length}</span><span class="quiet">${upper(t("tasks." + type + "Sub"))}</span>
          <button type="button" class="col-fold phone" data-do="col" data-val="${type}" data-key="col${type}" aria-expanded="${String(on)}">${t("tasks." + type)}<span class="quiet">${list.length}</span>${icon("fold")}</button></div>
        <div class="win-body cards" data-scroll="col${type}">${list.map(card)}${!list.length && html`<p class="quiet pad">${t("tasks.none")}</p>`}</div></section>`;
    };
    const closed = S.tasks.filter((x) => x.finished);
    return html`<div class="board">${col("data")}${col("quick")}${col("long")}</div>
      ${closed.length > 0 && html`<p class="closed"><span class="quiet">${t("tasks.done")}:</span> ${closed.map((x) => html`<button type="button" class="link" data-do="finish" data-id="${x.id}" title="${t("mail.undone")}">${tr(x.title)}</button>`)}</p>`}`;
  };

  function card(x) {
    const top = html`<span class="card-top"><span class="quiet">${client(x).name}</span><span class="due ${x.due <= 0 ? "hot" : ""}">${x.waiting ? t("tasks.waiting") : dueText(x.due)}</span></span><strong>${tr(x.title)}</strong>`;
    if (x.type === "data") {
      const c = countOf(x);
      const all = c.ask + c.use + c.keep;
      return html`<a class="card" href="#/tasks/${x.id}" data-nav data-key="c${x.id}">${top}<span class="bar" aria-hidden="true">${[["ask", c.ask], ["use", c.use], ["keep", c.keep]].filter((p) => p[1]).map((p) => html`<i class="b-${p[0]}" style="flex:${p[1] / all}"></i>`)}</span>
        <span class="legend">${["ask", "use", "keep"].map((k) => html`<span><i class="b-${k}"></i>${c[k]} ${t("tasks." + k)}</span>`)}</span></a>`;
    }
    const done = x.steps.filter((s) => s.done).length;
    const next = x.steps.find((s) => !s.done);
    return html`<button type="button" class="card" data-do="open-task" data-id="${x.id}" data-nav data-key="c${x.id}">${top}
      ${next && html`<span class="next">${t("tasks.steps", { a: done, b: x.steps.length })}. ${t("tasks.next", { s: tr(next.text) })}</span>`}</button>`;
  }

  function compareView(task) {
    const f = D.files[task.file];
    const all = itemsOf(task);
    const rank = { ask: 0, new: 1, change: 2, same: 3 };
    const groups = { all: all, ask: all.filter((i) => i.kind !== "same" && i.decision === "ask"), change: all.filter((i) => i.kind !== "same" && i.decision === "use"), same: all.filter((i) => i.kind === "same" || i.decision === "keep") };
    const list = groups[S.cmpFilter].slice().sort((a, b) => rank[a.kind] - rank[b.kind] || a.row - b.row);
    const c = countOf(task);
    const tpl = templateOf(task);
    const lines = tpl.changes.concat(tpl.fresh);
    const prod = S.imports[0];
    const questions = questionsOf(task).length;
    const reply = replyOf(task);
    const row = (i) => {
      const same = i.kind === "same";
      const ask = !same && i.decision === "ask";
      const btn = (v, label) => html`<button type="button" data-do="decide" data-id="${task.id}" data-row="${i.key}" data-val="${v}" data-key="${i.key + v}" tabindex="-1" aria-pressed="${String(i.decision === v)}" ${v === "use" && !i.canUse && new Raw("disabled")}>${label}</button>`;
      // Nothing is crossed out until there is a decision: then the value that loses is.
      const values = (d) => pair(i.decision === "use" ? html`<s>${show(d.field, d.from)}</s>` : show(d.field, d.from), i.decision === "keep" ? html`<s>${show(d.field, d.to)}</s>` : show(d.field, d.to), i.near && [t("cmp.maybe", { id: i.near.id }), t("cmp.inFile")]);
      const fresh = i.isNew && i.diffs.filter((d) => d.field !== "ean").map((d) => show(d.field, d.to)).join(", ");
      return html`<li class="cmp-row is-${same ? "same" : i.decision}" tabindex="0" data-nav data-row="${i.key}" data-key="r${i.key}" aria-label="${t("cmp.row", { n: i.row })}, ${tr(i.name)}">
        <span class="no ${ask ? "is-mark" : ""}">${i.row}</span>
        <span class="cmp-name"><strong>${tr(i.name)}</strong><span class="quiet">${[i.id || t("cmp.noId")].concat(i.isNew ? [] : i.diffs.map((d) => t("cmp." + d.field).toLowerCase().replace("vat", "VAT").replace("ндс", "НДС"))).join(", ")}</span></span>
        <span class="cmp-diff">${i.isNew ? pair("–", i.decision === "keep" ? html`<s>${fresh}</s>` : fresh) : i.diffs.map(values)}${reasonOf(i) && html`<span class="why">${reasonOf(i)}</span>`}</span>
        ${!same && html`<span class="seg seg-s" role="group" aria-label="${t("cmp.decision")}">${btn("use", t("cmp.use"))}${btn("keep", t("cmp.keep"))}${btn("ask", t("cmp.askBtn"))}</span>`}
        ${S.near === i.key && html`<div class="reply"><p>${t("cmp.nearAsk", { value: i.diffs.map((d) => show(d.field, d.to)).join(", "), near: i.near.id, id: i.id })}</p><button type="button" class="btn" data-do="near" data-id="${task.id}" data-row="${i.key}" data-val="use" data-key="nearyes">${t("cmp.nearYes", { near: i.near.id })}</button><button type="button" class="btn" data-do="near" data-id="${task.id}" data-row="${i.key}" data-val="">${t("cmp.nearNo")}</button></div>`}
        ${reply && reply.item === i && html`<div class="reply"><p><strong>${client(task).person}</strong> ${reply.text}</p><button type="button" class="btn" data-do="confirm" data-id="${task.id}" data-key="confirm">${reply.label}</button></div>`}</li>`;
    };
    return html`<div class="split cmp">
      <section class="win cmp-win"><div class="win-head tall"><a class="back show" href="#/tasks" aria-label="${t("head.back")}">${icon("back")}</a><div class="file-title"><h2>${f.name}</h2><p class="quiet">${client(task).name}. ${many(f.rows.length, "rows")}, ${many(all.length, "checks")}. ${t("cmp.with", { name: importName(prod), time: dbKey() ? t("cmp.prev") : importTime(prod) })}</p></div></div>
        <div class="jumps phone">${[["template", "cmp.toTemplate", lines.length], ["letter", "cmp.toLetter", questions]].map((j) => html`<button type="button" class="btn" data-do="cmp-jump" data-val="${j[0]}">${t(j[1], { n: j[2] })}</button>`)}</div>
        <div class="win-tools">${seg("cmp-filter", S.cmpFilter, [["all", t("cmp.all"), all.length], ["ask", t("cmp.ask"), groups.ask.length], ["change", t("cmp.change"), groups.change.length], ["same", t("cmp.same"), groups.same.length]], t("cmp.kinds"))}<span class="hints quiet" title="${t("cmp.hints")}"><kbd>A</kbd> <kbd>S</kbd> <kbd>D</kbd></span></div>
        <div class="win-body" data-scroll="cmp${task.id}"><ul class="cmp-list">${list.map(row)}</ul>${!list.length && html`<div class="none"><p>${t("cmp.nothing")}</p><button type="button" class="btn" data-do="cmp-filter" data-val="all">${t("cmp.showAll")}</button></div>`}</div></section>
      <section class="win result"><div class="win-head">${seg("cmp-tab", task.tab, [["template", t("cmp.template"), lines.length], ["letter", t("cmp.letter"), questions]], t("cmp.kinds"))}<button type="button" class="link phone push" data-do="cmp-back">${t("cmp.toRows")}</button></div>
        ${task.tab === "template" ? html`<div class="win-body pad grow" data-scroll="res${task.id}">${lines.length ? html`${paperSheet(tplHead(), lines.map(tplLine), { key: "tpl" + task.id, label: t("cmp.template"), tight: true, flash: S.flash })}<p class="quiet small">${t("cmp.templateHint")}</p>` : html`<p class="quiet">${t("cmp.templateNone")}</p>`}
          ${c.ask > 0 && html`<p class="held is-mark small">${task.waiting && task.sent ? t("reply.sentAt", { t: task.sentAt, questions: many(pendingOf(task).length, "questions") }) : t("cmp.held", { checks: many(c.ask, "checks"), questions: many(questions, "questions") })}</p>`}</div>
          <div class="win-foot"><button type="button" class="btn btn-hot" data-do="cmp-get" data-id="${task.id}" data-key="cmpget" ${!lines.length && new Raw("disabled")}>${icon("down")}${t("cmp.get")}</button><button type="button" class="btn push" data-do="finish" data-id="${task.id}" data-key="finish">${task.finished ? t("mail.undone") : t("cmp.finish")}<kbd>E</kbd></button></div>`
        : html`<div class="win-body pad grow" data-scroll="res${task.id}">${letterView(task)}</div>
          <div class="win-foot"><button type="button" class="btn btn-hot" data-do="send" data-id="${task.id}" data-key="send">${t("cmp.send")}</button><button type="button" class="btn" data-do="copy" data-key="copy">${t("cmp.copy")}</button></div>`}</section>
    </div>`;
  }

  const area = (part, text, label) => html`<textarea rows="1" data-part="${part}" data-key="part${part}" aria-label="${label}" spellcheck="false">${text}</textarea>`;
  function letterView(task) {
    const p = letterParts(task);
    let n = 0;
    return html`${task.waiting && task.sent && html`<p class="small">${t("reply.sentAt", { t: task.sentAt, questions: many(pendingOf(task).length, "questions") })} ${!replyOf(task) && html`<button type="button" class="link" data-do="reply" data-id="${task.id}">${t("reply.show")}</button>`}</p>`}
      <div class="paper letter-doc" id="letter">${area("intro", p.intro, t("letter.partIntro"))}
        ${p.list.length > 0 && html`<ol>${p.list.map((q) => html`<li><span class="no">${q.text.trim() ? ++n : ""}</span>${area(q.key, q.text, t("letter.partQ"))}
          ${q.fresh && html`<div class="fresh"><p>${t("letter.changed")} ${q.fresh}</p><button type="button" class="link" data-do="q-mine" data-val="${q.key}">${t("letter.mine")}</button><button type="button" class="link" data-do="q-new" data-val="${q.key}">${t("letter.take")}</button></div>`}</li>`)}</ol>`}
        ${area("end", p.end, t("letter.partEnd"))}</div>
      ${p.out.length > 0 && html`<section class="left-out"><h3 class="sub first">${t("letter.out")}</h3><ul>${p.out.map((q) => html`<li><span>${q.text}</span><button type="button" class="link" data-do="q-back" data-val="${q.key}">${t("letter.back")}</button></li>`)}</ul></section>`}`;
  }

  V.imports = function () {
    const files = S.uploads.concat(S.imports);
    const imp = files.find((i) => i.id === S.param) || files[0];
    const table = tableOf(imp.id);
    const r = reportOf(imp.id);
    const open = S.openGroup && r.groups.some((g) => g.type === S.openGroup) ? S.openGroup : r.groups[0] && r.groups[0].type;
    const noOf = (i) => (table.numbers ? table.numbers[i] : i + 2);
    const per = Math.ceil(r.total / 3000);
    return html`<div class="split imp">
      <section class="win list-win"><div class="win-body pad" data-scroll="files">
        ${S.fileError && html`<p class="file-err" role="alert">${t(S.fileError)}</p>`}<button type="button" class="drop" data-do="pick" data-key="pick" aria-busy="${String(S.reading)}" ${S.reading && new Raw("disabled")}>${icon("imports")}${S.reading ? html`<strong>${t("imp.reading")}</strong>` : html`<strong class="desk">${t("imp.drop")}</strong><strong class="phone">${t("imp.pick")}</strong><span class="desk">${t("imp.dropOr")}</span>`}</button>
        <p class="quiet small">${t("imp.dropNote")}</p><button type="button" class="link" data-do="sample">${t("imp.sample")}</button>
        <h2 class="sub">${t("imp.list")}</h2><ul class="lines bare">${files.map((i) => {
          const rep = reportOf(i.id);
          return html`<li><a class="line slim ${i === imp ? "is-on" : ""}" href="#/imports/${i.id}" data-nav data-open data-key="i${i.id}" ${i === imp && new Raw('aria-current="true"')}><span class="line-main"><strong>${importName(i)}</strong><span class="quiet">${importTime(i)}, ${many(rep.total, "rows")}</span></span><b class="tag ${rep.found.length ? "hot" : ""}">${rep.found.length ? num(rep.found.length) : icon("check")}</b></a></li>`;
        })}</ul></div></section>
      <section class="win detail"><div class="win-body pad-l" data-scroll="rep${imp.id}">
        <header class="rep-head"><h2>${importName(imp)}</h2><p class="rep-line">${r.found.length ? t("imp.bad", { a: num(r.bad.size), n: num(r.total) }) : t("imp.clean")}</p><p class="quiet">${r.found.length > r.bad.size ? t("imp.all", { problems: many(r.found.length, "problems") }) : t("imp.of", { rows: many(r.total, "rows"), columns: many(r.columns, "columns") })}</p></header>
        <p class="jumps phone"><button type="button" class="btn" data-do="to-files">${t("imp.toFiles", { n: files.length })}</button></p>
        <details class="map" data-fold="map" ${(S.open.map === undefined ? innerWidth > 980 : S.open.map) && new Raw("open")}><summary>${t("imp.mapShow")}</summary><figure><canvas id="map" data-id="${imp.id}" role="img" aria-label="${t("imp.mapLabel", { a: num(r.bad.size), b: num(r.total) })}"></canvas><figcaption class="quiet small">${per > 1 ? t("imp.mapMany", { n: per }) : t("imp.map")}</figcaption></figure></details>
        ${r.groups.map((g) => {
          const on = g.type === open;
          const text = window.i18n.t("err." + g.type);
          return html`<div class="grp ${on ? "is-on" : ""}"><button type="button" class="grp-head" data-do="group" data-val="${g.type}" data-key="g${g.type}" aria-expanded="${String(on)}"><b class="tag hot">${num(g.list.length)}</b><span><strong>${text[0]}</strong><span class="quiet">${text[1]}</span></span></button>
            ${on && html`<div class="grp-body"><table class="mini"><thead><tr><th scope="col">${t("imp.rowNo")}</th><th scope="col">${t("imp.what")}</th><th scope="col">${t("imp.where")}</th><th scope="col">${t("imp.value")}</th></tr></thead><tbody>${g.list.slice(0, 8).map((x) => html`<tr><td>${noOf(x.row)}</td><td>${table.rows[x.row][0]}</td><td>${table.columns[x.col]}</td><td class="hot">${x.value === "" ? t("cmp.empty") : typeof x.value === "string" ? "“" + x.value.slice(0, 60) + "”" : num(x.value, 0, 2)}</td></tr>`)}</tbody></table>${g.list.length > 8 && html`<p class="quiet small">${t("imp.first", { n: 8, m: num(g.list.length) })}</p>`}</div>`}</div>`;
        })}</div>
        <div class="win-foot">${r.found.length > 0 && html`<button type="button" class="btn btn-hot" data-do="report-get" data-id="${imp.id}">${icon("down")}${t("imp.save")}</button>`}${imp.name ? html`<button type="button" class="btn" data-do="upload-del" data-id="${imp.id}">${t("imp.remove")}</button>` : html`<a class="btn" href="#/security/${imp.id}">${t("imp.security")}</a>`}</div></section>
    </div>`;
  };

  // Templates by ID
  const TPL = ["price", "vat", "name", "ean", "archive"];
  function tplCheck(kind, row, rows) {
    const id = String(row.id || "").trim();
    const raw = String(row.val || "").trim();
    if (!id && !raw) return { state: "empty", note: "" };
    const rec = db().get(id);
    if (!rec) return { state: "bad", note: id ? t("tpl.unknown") : "" };
    const out = { rec: rec, state: "ok", note: "" };
    const bad = (key) => Object.assign(out, { state: "bad", note: t("tpl." + key) });
    if (rows.filter((r) => String(r.id).trim() === id).length > 1) return Object.assign(bad("twice"), { twice: true });
    if (kind === "archive") return Object.assign(out, { value: t("tpl.yes") });
    if (!raw) return Object.assign(bad("fill"), { state: "wait" });
    out.value = raw;
    if (kind === "price" || kind === "vat") {
      const n = Number(raw.replace(/[\s%]/g, "").replace(",", "."));
      if (!isFinite(n) || (kind === "price" && n <= 0)) return bad("badNum");
      if (kind === "vat" && C.VAT_RATES.indexOf(n) < 0) return bad("badRate");
      out.value = n;
    }
    if (kind === "ean" && !C.eanOk(raw)) return bad("badEan");
    if (out.value === (kind === "name" ? tr(rec.name) : rec[kind])) return Object.assign(out, { state: "same", note: t("tpl.same") });
    return out;
  }
  const tplNow = (kind, c) => (c.rec ? (kind === "archive" ? "" : show(kind, c.rec[kind])) : "");
  // 225 is shown as 225.00, but nothing is rounded silently: 14.205 stays as typed.
  const tplVal = (kind, r, c) => (kind === "price" && typeof c.value === "number" && Math.round(c.value * 100) / 100 === c.value ? c.value.toFixed(2).replace(".", lang() === "en" ? "." : ",") : r.val);
  // Empty lines do not count; a line equal to the system is skipped, a line with a mistake has to be fixed.
  function tplCount(kind) {
    const out = { filled: 0, ready: 0, same: 0, bad: [] };
    S.tpl[kind].forEach((r, i) => {
      const c = tplCheck(kind, r, S.tpl[kind]);
      if (c.state === "empty") return;
      out.filled++;
      if (c.state === "ok") out.ready++;
      else if (c.state === "same") out.same++;
      else out.bad.push({ i: i, note: c.note || t("tpl.noId"), cell: c.rec && !c.twice ? "val" : "id" });
    });
    return out;
  }
  function tplSum(n) {
    if (!n.filled) return t("tpl.start");
    return [n.ready ? t("tpl.goes", { a: n.ready, b: n.filled }) : t("tpl.nothing"), n.same ? t("tpl.skipped", { n: n.same }) : ""].filter(Boolean).join(" ");
  }
  function tplAct(kind, n) {
    const get = (label, hot) => html`<button type="button" class="btn ${hot ? "btn-hot" : ""}" data-do="tpl-get" data-id="${kind}" data-key="tplget" ${!n.ready && new Raw("disabled")}>${icon("down")}${label}</button>`;
    return html`${n.bad.length ? html`<button type="button" class="btn btn-hot" data-do="tpl-fix" data-key="tplfix" aria-expanded="${String(!!S.tplFix)}">${t("tpl.fix", { rows: many(n.bad.length, "rows") })}</button>${n.ready > 0 && get(t("tpl.onlyReady", { n: n.ready }), false)}` : get(t("cmp.get"), true)}
      <button type="button" class="btn push" data-do="tpl-clear" data-id="${kind}">${t("tpl.clear")}</button>
      ${n.bad.length > 0 && S.tplFix && html`<ul class="fixes">${n.bad.map((b) => html`<li><button type="button" class="link" data-do="tpl-cell" data-i="${b.i}" data-val="${b.cell}">${upper(t("cmp.row", { n: b.i + 2 }))}</button><span>${b.note}</span></li>`)}</ul>`}`;
  }
  const badCell = (c) => (c.state !== "bad" ? "" : !c.rec || c.twice ? "id" : "val");
  const tplRow = (kind, r, i) => {
    const c = tplCheck(kind, r, S.tpl[kind]);
    return html`<tr data-tr="${i}" class="is-${c.state}"><td class="no" aria-hidden="true">${i + 2}</td>
      <td><input data-tpl="id" data-i="${i}" data-key="ti${i}" inputmode="numeric" autocomplete="off" value="${r.id}" aria-label="${t("tpl.id")}, ${t("cmp.row", { n: i + 2 })}" aria-describedby="tn${i}" aria-invalid="${String(badCell(c) === "id")}" /></td><td class="p-name">${c.rec ? tr(c.rec.name) : ""}</td>
      ${kind !== "archive" && html`<td class="p-now">${tplNow(kind, c)}</td><td><input data-tpl="val" data-i="${i}" data-key="tv${i}" inputmode="${kind === "price" || kind === "vat" ? "decimal" : "text"}" autocomplete="off" value="${tplVal(kind, r, c)}" aria-label="${t("tpl.new")}, ${t("cmp.row", { n: i + 2 })}" aria-describedby="tn${i}" aria-invalid="${String(badCell(c) === "val")}" /></td>`}<td class="p-note" id="tn${i}">${c.note}</td></tr>`;
  };
  function tplPad(kind) {
    const rows = S.tpl[kind];
    while (rows.length < 7 || rows[rows.length - 1].id || rows[rows.length - 1].val) rows.push({ id: "", val: "" });
    return rows;
  }

  V.templates = function () {
    const kind = TPL.includes(S.param) ? S.param : "price";
    const rows = tplPad(kind);
    const count = tplCount(kind);
    const ready = S.tasks.filter((x) => x.type === "data" && !x.finished);
    const cols = [t("tpl.id"), t("tpl.product")].concat(kind === "archive" ? [] : [t("tpl.now"), t("tpl.new")], t("tpl.check"));
    return html`<div class="split tpl">
      <section class="win list-win"><div class="win-body pad" data-scroll="tpls"><h2 class="sub first">${t("tpl.list")}</h2>
        <ul class="lines bare">${TPL.map((k) => html`<li><a class="line slim ${k === kind ? "is-on" : ""}" href="#/templates/${k}" data-nav data-open data-key="k${k}" ${k === kind && new Raw('aria-current="true"')}><strong>${t("tpl." + k)}</strong></a></li>`)}</ul>
        <h2 class="sub">${t("tpl.ready")}</h2><p class="quiet small">${upper(t("tpl.readySub"))}</p>
        <ul class="lines bare">${ready.map((x) => html`<li><a class="line slim" href="#/tasks/${x.id}" data-tab="template"><span class="line-main"><strong>${client(x).name}</strong><span class="quiet">${D.files[x.file].name}</span></span><b class="tag">${templateOf(x).changes.length + templateOf(x).fresh.length}</b></a></li>`)}</ul></div></section>
      <section class="win detail"><div class="win-body pad-l" data-scroll="tpl${kind}"><header class="rep-head"><h2>${t("tpl." + kind)}</h2><p class="quiet">${t("tpl.hint")}</p></header>
        <p class="jumps phone"><button type="button" class="btn" data-do="to-files">${t("tpl.others")}</button></p>
        <div class="paper sheet-paper edit edit-${kind} ${kind === "price" || kind === "vat" ? "nums" : ""}"><table><thead><tr><td class="no"></td>${cols.map((c) => html`<th scope="col">${c}</th>`)}</tr></thead><tbody id="tpl-rows" data-kind="${kind}">${rows.map((r, i) => tplRow(kind, r, i))}</tbody></table></div></div>
        <p class="tpl-sum" id="tpl-sum" aria-live="polite">${tplSum(count)}</p><div class="win-foot" id="tpl-act">${tplAct(kind, count)}</div></section></div>`;
  };

  function checkText(c) {
    const d = c.data;
    const ok = c.status === "ok";
    switch (c.key) {
      case "columns": return ok ? t("sec.columnsOk", { n: d.n }) : t("sec.columnsBad", { x: d.missing });
      case "rows": return t("sec.rowsText", { a: num(d.a), b: num(d.b), d: (d.delta >= 0 ? "+" : "−") + num(Math.abs(d.delta) * 100, 1) });
      case "total": return ok ? t("sec.totalOk", { a: money(d.a) }) : t("sec.totalBad", { a: money(d.a), b: money(d.b), d: money(d.diff) });
      case "fresh": return ok ? t("sec.freshOk") : t("sec.freshBad");
      case "gone": return ok ? t("sec.goneOk") : t("sec.goneBad", { x: d.ids.slice(0, 5).join(", ") });
      case "unique": return ok ? t("sec.uniqueOk") : t("sec.uniqueBad", { n: d.n });
      case "jumps": return ok ? t("sec.jumpsOk") : d.list.slice(0, 3).map((j) => t("sec.jumpsBad", { id: j.id, a: money(j.a), b: money(j.b) })).join("; ");
      case "sums": return ok ? t("sec.sumsOk") : t("sec.sumsBad", { n: d.n });
      default: return ok ? t("sec.lettersOk") : t("sec.lettersBad", { n: d.n });
    }
  }

  V.security = function () {
    const imp = S.imports.find((i) => i.id === S.param) || S.imports[0];
    const v = verifyOf(imp);
    const verdict = verdictOf(imp);
    const short = v.checks.find((c) => c.key === "total" && c.status === "fail");
    const manual = S.hold[imp.id] === "hold" && v.verdict !== "hold";
    const released = S.hold[imp.id] === "release" && v.verdict === "hold";
    const effect = imp.id !== "products" ? "sec.other" : verdict === "hold" ? "sec.usePrev" : "sec.useThis";
    const by = (s) => v.checks.filter((c) => c.status === s);
    const list = (s) => html`<ul class="checks">${by(s).map((c) => html`<li class="is-${c.status}"><span class="state">${icon(c.status === "ok" ? "check" : c.status === "warn" ? "ask" : "stop")}${t(c.status === "ok" ? "sec.sOk" : c.status === "warn" ? "sec.sWarn" : "sec.sFail")}</span><strong>${t("sec." + c.key)}</strong><span class="val">${checkText(c)}</span></li>`)}</ul>`;
    return html`<div class="split sec">
      <section class="win list-win"><div class="win-body pad" data-scroll="secs"><h2 class="sub first">${t("sec.list")}</h2><ul class="lines bare">${S.imports.map((i) => html`<li><a class="line slim ${i === imp ? "is-on" : ""}" href="#/security/${i.id}" data-nav data-open data-key="s${i.id}" ${i === imp && new Raw('aria-current="true"')}><span class="line-main"><strong>${importName(i)}</strong><span class="quiet">${importTime(i)}</span></span>${state(verdictOf(i))}</a></li>`)}</ul></div></section>
      <section class="win detail"><div class="win-body pad-l" data-scroll="sec${imp.id}"><header class="verdict"><p class="quiet">${importName(imp)}, ${importTime(imp)}</p><h2>${verdict === "hold" ? t("sec.holdName." + imp.id) : t("sec." + verdict)}</h2>
          ${released && html`<p><span class="state state-notes">${icon("ask")}${t("sec.released")}</span></p>`}${short && html`<p class="short">${t("sec.short", { d: money(short.data.diff) })}</p>`}<p>${manual && t("sec.heldBy") + " "}${t(effect)}</p></header>
        ${by("fail").length > 0 && html`<h3 class="sub">${t("sec.reasons")}</h3>${list("fail")}`}${by("warn").length > 0 && html`<h3 class="sub">${t("sec.remarks")}</h3>${list("warn")}`}
        ${fold("ok" + imp.id, t("sec.passed", { n: by("ok").length }), list("ok"))}</div>
        <div class="win-foot">${v.verdict === "hold" && html`<button type="button" class="btn btn-hot" data-do="again" data-key="again" aria-busy="${String(S.loading)}" ${S.loading && new Raw("disabled")}>${S.loading ? t("sec.loading") : t("sec.again")}</button>`}<button type="button" class="btn" data-do="hold" data-id="${imp.id}" data-key="hold">${verdict === "hold" ? t("sec.release") : t("sec.put")}</button><a class="btn push" href="#/imports/${imp.id}">${t("sec.report")}</a></div></section></div>`;
  };

  // ---- Render --------------------------------------------------------------------
  function render() {
    const active = document.activeElement;
    const key = active && active.getAttribute && active.getAttribute("data-key");
    const inSheet = active && active.closest && active.closest("#sheet");
    const caret = key && "selectionStart" in active ? active.selectionStart : null;
    const scrolls = $$("#view [data-scroll]").map((e) => [e.getAttribute("data-scroll"), e.scrollTop, e.scrollLeft]);

    $("#app").dataset.view = S.view;
    drawTitle();
    const unread = S.mails.filter((m) => m.unread).length;
    const stopped = S.imports.some((x) => verdictOf(x) === "hold");
    $("#rail").innerHTML = put(VIEWS.map((v, i) => html`<a href="#/${v}" ${i > 3 && new Raw("data-late")} ${v === S.view && new Raw('aria-current="page"')} title="${t("head." + v)} (${i + 1})">${icon(v)}<span>${t("nav." + v)}</span>${v === "mail" && unread > 0 && html`<b class="count">${unread}</b>`}${v === "security" && stopped && html`<b class="count dot-only" aria-hidden="true"></b>`}</a>`))
      + put(html`<button type="button" class="phone" data-do="more" data-key="more" ${VIEWS.indexOf(S.view) > 3 && new Raw('aria-current="true"')}>${icon("more")}<span>${t("nav.more")}</span>${stopped && html`<b class="count dot-only" aria-hidden="true"></b>`}</button>`);
    $("#lang-pick").value = lang();
    $("#todo-count").textContent = S.todos.filter((x) => !x.done).length || "";

    const view = $("#view");
    view.innerHTML = put(V[S.view]());
    S.flash = null;
    scrolls.forEach((s) => {
      const e = $('#view [data-scroll="' + s[0] + '"]');
      if (e) { e.scrollTop = s[1]; e.scrollLeft = s[2]; }
    });
    if (S.sheet && S.sheet.type !== "search") drawSheet();
    if (key) {
      const again = $((inSheet ? "#sheet" : "#view") + ' [data-key="' + CSS.escape(key) + '"]');
      if (again) {
        again.focus({ preventScroll: true });
        if (caret !== null && again.setSelectionRange) try { again.setSelectionRange(caret, caret); } catch (e) {}
      }
    }
    $$("textarea[data-part]").forEach(grow);
    if (S.goRow) {
      const row = $('.cmp-row[data-row="' + S.goRow + '"]');
      S.goRow = null;
      if (row) {
        row.focus({ preventScroll: true });
        row.scrollIntoView({ block: "center" });
      }
    }
    drawMap();
  }
  // A text field as high as its text
  function grow(el) {
    el.style.height = "0";
    el.style.height = el.scrollHeight + "px";
  }

  // Long titles do not fit next to the buttons on a phone, so it gets the short ones.
  function drawTitle() {
    const small = innerWidth <= 640;
    $("#title").textContent = S.view === "today" ? upper(dayFrom(0, small ? { day: "numeric", month: "long" } : { weekday: "long", day: "numeric", month: "long" })) : t((small ? "nav." : "head.") + S.view);
  }

  function route(first) {
    const parts = location.hash.replace(/^#\/?/, "").split("/");
    S.view = VIEWS.includes(parts[0]) ? parts[0] : "today";
    S.param = decodeURIComponent(parts[1] || "");
    if (S.view === "mail" && mailBy(S.param)) {
      mailBy(S.param).unread = false;
      if (mailBy(S.param).sort !== S.mailFilter) S.mailFilter = "all"; // opened from another screen
      if (!first) S.route.mail = true;
    }
    const task = S.view === "tasks" && taskBy(S.param);
    if (task && task.type !== "data") {
      history.replaceState(null, "", "#/tasks");
      S.param = "";
    }
    if (S.lastTask !== S.param) S.cmpFilter = "all";
    S.near = null;
    S.lastTask = S.param;
    render();
    if (S.sheet) closeSheet();
    if (parts[0] === "todo") openSheet({ type: "todo" });
    if (task && task.type !== "data") openSheet({ type: "task", id: task.id });
    if (!first && innerWidth <= 980) scrollTo(0, 0);
    if (S.toResult && $(".result")) $(".result").scrollIntoView({ block: "start" });
    S.toResult = false;
  }
  const go = (view, param) => { location.hash = "#/" + view + (param ? "/" + param : ""); };

  // Map of a file: one square per row, orange where something is wrong.
  function drawMap() {
    const cv = $("#map");
    if (!cv) return;
    const r = reportOf(cv.dataset.id);
    const per = Math.ceil(r.total / 3000);
    const n = Math.ceil(r.total / per);
    const w = cv.parentNode.clientWidth;
    if (!w) return; // folded on a phone
    const css = getComputedStyle(document.documentElement);
    const ask = css.getPropertyValue("--ask");
    const line = css.getPropertyValue("--line");
    const step = Math.max(8, Math.min(20, Math.floor(Math.sqrt((w * 170) / n))));
    const cols = Math.floor((w + 2) / step);
    const lines = Math.ceil(n / cols);
    const ratio = window.devicePixelRatio || 1;
    cv.width = w * ratio;
    cv.height = lines * step * ratio;
    cv.style.height = lines * step + "px";
    const g = cv.getContext("2d");
    g.scale(ratio, ratio);
    for (let i = 0; i < n; i++) {
      let bad = false;
      for (let k = i * per; k < (i + 1) * per; k++) if (r.bad.has(k)) bad = true;
      g.fillStyle = bad ? ask : line;
      g.beginPath();
      g.roundRect((i % cols) * step, Math.floor(i / cols) * step, step - 2, step - 2, 1);
      g.fill();
    }
    cv.map = { step: step, cols: cols, per: per, n: n, r: r };
  }
  function mapHit(e) {
    const m = e.target.map;
    if (!m) return null;
    const box = e.target.getBoundingClientRect();
    const col = Math.floor((e.clientX - box.left) / m.step);
    const i = Math.floor((e.clientY - box.top) / m.step) * m.cols + col;
    if (col >= m.cols || i < 0 || i >= m.n) return null;
    for (let k = i * m.per; k < (i + 1) * m.per; k++) if (m.r.bad.has(k)) return { row: k, types: m.r.bad.get(k) };
    return { row: i * m.per, types: [] };
  }

  // ---- Windows on top --------------------------------------------------------------
  const sheet = $("#sheet");
  let opener = "";
  function openSheet(data) {
    if (!sheet.open) opener = document.activeElement.getAttribute("data-key");
    S.sheet = data;
    drawSheet();
    if (!sheet.open) sheet.showModal();
    const focus = $("[autofocus]", sheet);
    if (focus) focus.focus();
  }
  function closeSheet() {
    S.sheet = null;
    if (sheet.open) sheet.close();
  }
  // "close" arrives a moment later: by then another window may already be open.
  sheet.addEventListener("close", () => {
    if (sheet.open) return;
    S.sheet = null;
    if (location.hash === "#/todo") history.replaceState(null, "", "#/today");
    const back = opener && document.activeElement === document.body && $('[data-key="' + CSS.escape(opener) + '"]');
    if (back) back.focus({ preventScroll: true });
  });
  sheet.addEventListener("click", (e) => { if (e.target === sheet) closeSheet(); });

  const closeBtn = () => html`<button type="button" class="round x" data-do="close" aria-label="${t("head.close")}">${icon("stop")}</button>`;
  function drawSheet() {
    const s = S.sheet;
    sheet.className = "win sheet-" + s.type;
    if (s.type === "todo") sheet.innerHTML = put(html`<div class="win-head"><h2>${t("head.todo")} <span class="quiet">${S.todos.filter((x) => !x.done).length}</span></h2>${closeBtn()}</div><div class="win-body pad" data-scroll="todo">${todoHtml()}</div>`);
    if (s.type === "more") sheet.innerHTML = put(html`<div class="win-head"><h2>${t("nav.more")}</h2>${closeBtn()}</div><ul class="lines">${["templates", "security"].map((v) => html`<li><a class="line slim" href="#/${v}">${icon(v)}<strong>${t("head." + v)}</strong></a></li>`)}<li><button type="button" class="line slim wide" data-do="keys">${t("keys.title")}</button></li></ul>`);
    if (s.type === "keys") {
      const rows = [[["1", "6"], "go"], [["Ctrl K"], "search"], [["J", "K"], "move"], [["Enter"], "open"], [["A"], "use"], [["S"], "keep"], [["D"], "ask"], [["E"], "done"], [["C"], "check"], [["T"], "todo"], [["?"], "help"], [["Esc"], "close"]];
      sheet.innerHTML = put(html`<div class="win-head"><h2>${t("keys.title")}</h2>${closeBtn()}</div><dl class="keys">${rows.map((r) => html`<div><dt>${t("keys." + r[1])}</dt><dd>${r[0].map((k, i) => html`${i > 0 && (r[1] === "go" ? "–" : " ")}<kbd>${k}</kbd>`)}</dd></div>`)}</dl>`);
    }
    if (s.type === "task") {
      const x = taskBy(s.id);
      sheet.innerHTML = put(html`<div class="win-head"><div><p class="quiet">${client(x).name}, ${x.waiting ? t("tasks.waiting") : dueText(x.due)}</p><h2>${tr(x.title)}</h2></div>${closeBtn()}</div>
        <div class="win-body pad"><h3 class="sub first">${t("tasks.stepsTitle")}</h3><ul class="todo">${x.steps.map((p, i) => html`<li class="${p.done ? "is-done" : ""}"><label><input type="checkbox" data-step="${i}" data-id="${x.id}" data-key="step${i}" ${p.done && new Raw("checked")} /><span class="tick">${icon("check")}</span><span class="txt">${tr(p.text)}</span></label></li>`)}</ul>
        <p class="sheet-links"><button type="button" class="link" data-do="show-mail" data-id="${x.id}">${t("tasks.letter")}</button><button type="button" class="link" data-do="move" data-id="${x.id}">${t(x.type === "quick" ? "tasks.moveLong" : "tasks.moveQuick")}</button></p></div>
        <div class="win-foot"><button type="button" class="btn btn-hot" data-do="finish" data-id="${x.id}" data-key="finish">${x.finished ? t("mail.undone") : t("tasks.finish")}<kbd>E</kbd></button></div>`);
    }
    if (s.type === "reply") {
      const b = D.bills[taskBy(s.id).bill];
      const c = billCheck(b);
      sheet.innerHTML = put(html`<div class="win-head"><h2>${client(b).name}</h2>${closeBtn()}</div><div class="win-body pad"><textarea class="paper letter" id="letter" aria-label="${t("cmp.letter")}" spellcheck="false">${t("bill.letter", { no: b.no, a: money(c.sum), b: money(b.net), seller: b.seller })}</textarea></div>
        <div class="win-foot"><button type="button" class="btn btn-hot" data-do="send" data-id="${s.id}">${t("cmp.send")}</button><button type="button" class="btn" data-do="copy">${t("cmp.copy")}</button></div>`);
    }
    if (s.type === "search") {
      sheet.innerHTML = put(html`<div class="find"><svg viewBox="0 0 24 24" aria-hidden="true"><circle cx="11" cy="11" r="6.5"/><path d="m16 16 4.5 4.5"/></svg><input id="find" autofocus autocomplete="off" role="combobox" aria-expanded="true" aria-controls="found" placeholder="${t("pal.place")}" aria-label="${t("pal.place")}" /><kbd>Esc</kbd></div><div class="win-body" id="found" role="listbox" aria-label="${t("head.search")}"></div><p class="find-foot quiet small">${t("pal.hint")}</p>`);
      drawFound("");
    }
  }

  function findAll(q) {
    const s = q.trim().toLowerCase();
    const hit = (...words) => !s || words.some((w) => String(w).toLowerCase().includes(s));
    const out = [];
    const add = (group, title, sub, run) => out.push({ group: group, title: title, sub: sub, run: run });
    VIEWS.forEach((v, i) => { if (hit(t("head." + v), t("nav." + v))) add("go", t("head." + v), String(i + 1), () => go(v)); });
    [["head.check", "C", checkMail], ["head.todo", "T", () => openSheet({ type: "todo" })], ["pal.newPrice", "", () => go("templates", "price")], ["keys.title", "?", () => openSheet({ type: "keys" })]].forEach((a) => { if (hit(t(a[0]))) add("act", t(a[0]), a[1], a[2]); });
    if (s) {
      S.mails.filter((m) => hit(tr(m.subject), tr(m.task), client(m).name, client(m).person)).slice(0, 5).forEach((m) => add("mail", tr(m.subject), client(m).name, () => go("mail", m.id)));
      let n = 0;
      for (const p of db().values()) {
        if (n >= 6) break;
        if (p.id.startsWith(s) || (s.length > 1 && tr(p.name).toLowerCase().includes(s))) {
          n++;
          add("prod", tr(p.name), p.id + ", " + show("price", p.price), () => {
            const rows = S.tpl.price;
            if (!rows.some((r) => r.id === p.id)) {
              const free = rows.find((r) => !r.id && !r.val);
              if (free) free.id = p.id;
              else rows.push({ id: p.id, val: "" });
            }
            go("templates", "price");
          });
        }
      }
    }
    return out;
  }
  let found = [];
  let foundAt = 0;
  function drawFound(q) {
    found = findAll(q);
    foundAt = 0;
    let last = "";
    $("#found").innerHTML = put(found.length ? found.map((f, i) => {
      const head = f.group !== last && html`<p class="find-group" role="presentation">${t("pal." + f.group)}</p>`;
      last = f.group;
      return html`${head}<div class="find-item" role="option" id="f${i}" data-find="${i}" aria-selected="${String(i === 0)}"><span>${f.title}</span><span class="quiet">${f.sub}</span></div>`;
    }) : html`<p class="quiet pad">${t("pal.none")}</p>`);
    $("#find").setAttribute("aria-activedescendant", found.length ? "f0" : "");
  }
  function moveFound(d) {
    if (!found.length) return;
    foundAt = (foundAt + d + found.length) % found.length;
    $$(".find-item").forEach((e, i) => e.setAttribute("aria-selected", String(i === foundAt)));
    $("#f" + foundAt).scrollIntoView({ block: "nearest" });
    $("#find").setAttribute("aria-activedescendant", "f" + foundAt);
  }
  function runFound(i) {
    const f = found[i];
    if (!f) return;
    closeSheet();
    f.run();
  }

  let toastTimer;
  function toast(text) {
    const el = $("#toast");
    if (el.showPopover) {
      if (el.matches(":popover-open")) el.hidePopover();
      el.showPopover();
    }
    el.textContent = text;
    el.classList.add("is-on");
    clearTimeout(toastTimer);
    toastTimer = setTimeout(() => {
      el.classList.remove("is-on");
      if (el.hidePopover && el.matches(":popover-open")) el.hidePopover();
    }, 3400);
  }

  // ---- Actions -----------------------------------------------------------------------
  function save(name, sheets) {
    X.download(name, sheets);
    toast(t("cmp.saved", { name: name }));
  }

  function checkMail() {
    const m = S.queue.shift();
    if (!m) return toast(t("mail.noNew"));
    const now = new Date();
    const letter = Object.assign({}, m, { time: String(now.getHours()).padStart(2, "0") + ":" + String(now.getMinutes()).padStart(2, "0"), sorting: true });
    S.mails.unshift(letter);
    S.tasks.unshift(newTask(letter));
    S.mailFilter = "all";
    if (S.view !== "mail") go("mail");
    else render();
    setTimeout(() => {
      letter.sorting = false;
      toast(t("mail.got", { name: tr(letter.subject) }));
      render();
    }, 1500);
  }

  function finish(id) {
    const x = taskBy(id);
    x.finished = !x.finished;
    if (x.finished) {
      x.waiting = false;
      toast(t("mail.doneMsg", { name: tr(x.title) }));
    }
    if (S.sheet && S.sheet.type === "task") closeSheet();
    if (S.view === "tasks" && S.param && x.finished) go("tasks");
    else render();
  }

  async function takeFile(file) {
    S.reading = true;
    S.fileError = "";
    if (S.view === "imports") render();
    try {
      const table = await X.read(file);
      const id = "file-" + Date.now();
      S.uploads.unshift({ id: id, name: file.name, table: table });
      S.uploads.length = Math.min(S.uploads.length, 4);
      S.openGroup = null;
      S.reading = false;
      go("imports", id);
    } catch (e) {
      S.reading = false;
      S.fileError = { big: "imp.eBig", empty: "imp.eEmpty" }[e.code] || "imp.eFormat";
      if (S.view === "imports") render();
      else go("imports");
      if (innerWidth <= 980) $(".list-win") && $(".list-win").scrollIntoView({ block: "start" });
    }
  }

  function sampleFile() {
    const rows = D.products.slice(300, 344).map(productRow);
    rows[3][3] = "24,90 zł";
    rows[7][0] = rows[6][0];
    rows[12][4] = 32;
    rows[18][5] = "";
    rows[19][5] = "";
    rows[24][1] = " " + rows[24][1] + " ";
    rows[30][5] = rows[30][5].slice(0, 12) + ((Number(rows[30][5][12]) + 1) % 10);
    rows[36][3] = Math.round(rows[36][3] * 1000);
    rows[41] = rows[40].slice();
    return new File([X.write([{ name: t("imp.products"), rows: [COLS.products[lang()]].concat(rows) }])], t("imp.sampleName"));
  }

  const act = {
    keys: () => openSheet({ type: "keys" }),
    search: () => openSheet({ type: "search" }),
    todo: () => openSheet({ type: "todo" }),
    close: closeSheet,
    "check-mail": checkMail,
    more: () => openSheet({ type: "more" }),
    col: (el) => { S.col = el.getAttribute("aria-expanded") === "true" ? "" : el.dataset.val; render(); },
    "to-files": () => $(".list-win").scrollIntoView({ block: "start" }),
    "cmp-back": () => scrollTo(0, S.cmpY || 0),
    "cmp-jump": (el) => {
      S.cmpY = scrollY;
      taskBy(S.param).tab = el.dataset.val;
      render();
      $(".result").scrollIntoView({ block: "start" });
    },
    "mail-filter": (el) => {
      S.mailFilter = el.dataset.val;
      const m = mailBy(S.param);
      if (m && S.mailFilter !== "all" && m.sort !== S.mailFilter) {
        S.param = "";
        history.replaceState(null, "", "#/mail");
      }
      render();
    },
    "cmp-filter": (el) => { S.cmpFilter = el.dataset.val; render(); },
    "cmp-tab": (el) => { taskBy(S.param).tab = el.dataset.val; render(); },
    group: (el) => { S.openGroup = el.dataset.val; render(); },
    near: (el) => {
      if (el.dataset.val) decide(taskBy(el.dataset.id), el.dataset.row, "use", true);
      S.near = null;
      render();
      const row = $('.cmp-row[data-row="' + el.dataset.row + '"]');
      if (row) row.focus({ preventScroll: true });
    },
    decide: (el) => decide(taskBy(el.dataset.id), el.dataset.row, el.dataset.val),
    resort: (el) => {
      const m = mailBy(S.param) || S.mails.filter((x) => S.mailFilter === "all" || x.sort === S.mailFilter)[0];
      m.sort = taskBy(m.id).type = el.dataset.val;
      if (S.mailFilter !== "all") S.mailFilter = "all";
      render();
    },
    move: (el) => {
      const x = taskBy(el.dataset.id);
      x.type = mailBy(x.id).sort = x.type === "quick" ? "long" : "quick";
      closeSheet();
      toast(t("tasks.moved") + ": " + t("tasks." + x.type));
      render();
    },
    "open-task": (el) => openSheet({ type: "task", id: el.dataset.id }),
    "show-mail": (el) => { closeSheet(); go("mail", el.dataset.id); },
    finish: (el) => finish(el.dataset.id),
    "to-todo": (el) => {
      const x = taskBy(el.dataset.id);
      S.todos.unshift({ id: "x" + Date.now(), text: { en: x.title.en + ": " + client(x).name, pl: x.title.pl + ": " + client(x).name, ru: x.title.ru + ": " + client(x).name }, done: false });
      saveTodos();
      toast(t("mail.todoAdded"));
      render();
    },
    "todo-del": (el) => { S.todos = S.todos.filter((x) => x.id !== el.dataset.id); saveTodos(); render(); },
    "file-get": (el) => {
      const f = D.files[el.dataset.id];
      save(f.name, [{ name: t("imp.products"), rows: [tplHead()].concat(f.rows.map(tplLine)), widths: [10, 34, 14, 10, 18] }]);
    },
    "bill-ask": (el) => openSheet({ type: "reply", id: el.dataset.id }),
    "bill-file": (el) => {
      const b = D.bills[taskBy(el.dataset.id).bill];
      save(b.name.replace(".pdf", ".xlsx"), [{ name: t("bill.invoice"), rows: [[t("bill.invoice"), t("bill.seller"), t("bill.buyer"), t("bill.net"), t("bill.vat"), t("bill.gross")], [b.no, b.seller, client(b).name, b.net, b.vat, b.gross]], widths: [16, 24, 24, 12, 12, 12] }]);
    },
    "cmp-get": (el) => {
      const x = taskBy(el.dataset.id);
      const tpl = templateOf(x);
      const widths = [10, 34, 14, 10, 18];
      const sheets = [];
      if (tpl.changes.length) sheets.push({ name: t("cmp.sheetChanges"), rows: [tplHead()].concat(tpl.changes.map(tplLine)), widths: widths });
      if (tpl.fresh.length) sheets.push({ name: t("cmp.sheetNew"), rows: [tplHead()].concat(tpl.fresh.map(tplLine)), widths: widths });
      if (!sheets.length) return;
      S.route.file = true;
      save("import_" + D.files[x.file].name, sheets);
      render();
    },
    send: (el) => {
      const x = taskBy(el.dataset.id);
      const now = new Date();
      x.waiting = true;
      x.reply = null;
      x.sentAt = String(now.getHours()).padStart(2, "0") + ":" + String(now.getMinutes()).padStart(2, "0");
      if (x.file) {
        x.sent = questionsOf(x).map((q) => q.key);
        if (!x.sent.length) x.waiting = false; // nothing was asked, nothing to wait for
      }
      closeSheet();
      toast(t("cmp.sent"));
      render();
    },
    copy: () => {
      const text = S.sheet ? $("#letter", sheet).value : letterText(taskBy(S.param));
      const ok = () => toast(t("cmp.copied"));
      const byHand = () => {
        const box = document.createElement("textarea");
        box.value = text;
        (S.sheet ? sheet : document.body).appendChild(box);
        box.select();
        if (document.execCommand("copy")) ok();
        box.remove();
      };
      if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(text).then(ok, byHand);
      else byHand();
    },
    "q-mine": (el) => {
      const task = taskBy(S.param);
      draftOf(task).q[el.dataset.val].base = questionsOf(task).find((q) => q.key === el.dataset.val).text;
      render();
    },
    "q-new": (el) => { delete draftOf(taskBy(S.param)).q[el.dataset.val]; render(); },
    "q-back": (el) => {
      const task = taskBy(S.param);
      const rows = rowsOfQuestion(task, el.dataset.val);
      if (!rows.length) delete draftOf(task).q[el.dataset.val]; // the row no longer differs from the system
      rows.forEach((i) => { i.decision = "ask"; });
      render();
    },
    reply: (el) => {
      const x = taskBy(el.dataset.id);
      nextReply(x);
      if (S.view === "tasks" && replyOf(x)) S.goRow = replyOf(x).item.key;
      S.cmpFilter = "all";
      render();
    },
    "to-row": (el) => {
      S.goRow = el.dataset.val;
      S.cmpFilter = "all";
      go("tasks", el.dataset.id);
    },
    confirm: (el) => {
      const x = taskBy(el.dataset.id);
      const r = replyOf(x);
      decide(x, r.item.key, r.value, true); // the client has confirmed it
      const next = replyOf(x);
      if (next) S.goRow = next.item.key;
      render();
    },
    pick: () => $("#file").click(),
    sample: () => takeFile(sampleFile()),
    "upload-del": (el) => { S.uploads = S.uploads.filter((u) => u.id !== el.dataset.id); go("imports"); },
    "report-get": (el) => {
      const imp = S.uploads.concat(S.imports).find((i) => i.id === el.dataset.id);
      const table = tableOf(imp.id);
      const lines = reportOf(imp.id).found.map((x) => [table.numbers ? table.numbers[x.row] : x.row + 2, table.rows[x.row][0], table.columns[x.col], window.i18n.t("err." + x.type)[0], x.value]);
      const head = [t("imp.rowNo"), t("imp.what"), t("imp.where"), t("imp.report"), t("imp.value")];
      save((lang() === "en" ? "report" : lang() === "pl" ? "raport" : "otchet") + "_" + (imp.name ? imp.name.replace(/\.[^.]+$/, "") : imp.id) + ".xlsx", [{ name: t("imp.report"), rows: [head].concat(lines.sort((a, b) => a[0] - b[0])), widths: [8, 24, 18, 28, 30] }]);
    },
    "tpl-get": (el) => {
      const kind = el.dataset.id;
      const rows = S.tpl[kind].map((r) => tplCheck(kind, r, S.tpl[kind])).filter((c) => c.state === "ok").map((c) => [c.rec.id, c.value]);
      if (!rows.length) return;
      save("import_" + kind + ".xlsx", [{ name: t("tpl." + kind), rows: [["ID", kind === "archive" ? t("tpl.archiveCol") : t("cmp." + kind)]].concat(rows), widths: [12, 30] }]);
    },
    "tpl-fix": () => { S.tplFix = !S.tplFix; render(); },
    "tpl-cell": (el) => {
      const cell = $('[data-tpl="' + el.dataset.val + '"][data-i="' + el.dataset.i + '"]');
      cell.focus();
      cell.scrollIntoView({ block: "center", inline: "nearest" });
    },
    "tpl-clear": (el) => { S.tpl[el.dataset.id] = []; S.tplFix = false; render(); },
    hold: (el) => {
      const imp = S.imports.find((i) => i.id === el.dataset.id);
      const real = verifyOf(imp).verdict;
      if (verdictOf(imp) === "hold") S.hold[imp.id] = real === "hold" ? "release" : null;
      else S.hold[imp.id] = real === "hold" ? null : "hold";
      render();
    },
    again: () => {
      S.loading = true;
      render();
      setTimeout(() => {
        const imp = S.imports[2];
        D.invoices.push(["88487", "FV/0487", "7204", "2026-11-28", 1640, 377.2, 2017.2]);
        Object.assign(imp, { when: "now", hours: 0 });
        S.loading = false;
        S.hold.invoices = null;
        S.version++;
        toast(t("sec.loaded"));
        render();
      }, 1100);
    },
  };

  // ---- Events ------------------------------------------------------------------------
  document.addEventListener("click", (e) => {
    const item = e.target.closest("[data-find]");
    if (item) return runFound(Number(item.dataset.find));
    if (e.target.closest("#sheet a[href]")) closeSheet();
    const tab = e.target.closest("a[data-tab]");
    if (tab) {
      taskBy(tab.hash.split("/")[2]).tab = tab.dataset.tab;
      S.toResult = true;
    }
    const el = e.target.closest("[data-do]");
    if (el && act[el.dataset.do]) return act[el.dataset.do](el);
    if (e.target.id === "map") {
      const hit = mapHit(e);
      if (hit && hit.types.length) {
        S.openGroup = hit.types[0];
        render();
        $(".grp.is-on").scrollIntoView({ block: "nearest" });
      }
    }
  });

  document.addEventListener("change", (e) => {
    const el = e.target;
    if (el.id === "lang-pick") $('[data-set-lang="' + el.value + '"]').click();
    if (el.id === "file" && el.files[0]) {
      takeFile(el.files[0]);
      el.value = "";
    }
    if (el.dataset.tpl === "val") {
      const kind = $("#tpl-rows").dataset.kind;
      const r = S.tpl[kind][Number(el.dataset.i)];
      el.value = r.val = tplVal(kind, r, tplCheck(kind, r, S.tpl[kind]));
    }
    if (el.dataset.todo) {
      S.todos.find((x) => x.id === el.dataset.todo).done = el.checked;
      saveTodos();
      render();
    }
    if (el.dataset.step) {
      taskBy(el.dataset.id).steps[Number(el.dataset.step)].done = el.checked;
      render();
    }
  });

  document.addEventListener("toggle", (e) => {
    if (!e.target.dataset || !e.target.dataset.fold) return;
    S.open[e.target.dataset.fold] = e.target.open;
    if (e.target.open && e.target.dataset.fold === "map") drawMap();
  }, true);

  document.addEventListener("submit", (e) => {
    if (e.target.dataset.form !== "todo") return;
    e.preventDefault();
    const text = e.target.elements.text.value.trim();
    if (!text) return;
    S.todos.push({ id: "x" + Date.now(), text: text, done: false });
    saveTodos();
    e.target.elements.text.focus();
    render();
  });

  function patchTemplate() {
    const body = $("#tpl-rows");
    const kind = body.dataset.kind;
    const rows = S.tpl[kind];
    const had = rows.length;
    tplPad(kind);
    for (let i = had; i < rows.length; i++) body.insertAdjacentHTML("beforeend", put(tplRow(kind, rows[i], i)));
    rows.forEach((r, i) => {
      const line = $('[data-tr="' + i + '"]', body);
      const c = tplCheck(kind, r, rows);
      line.className = "is-" + c.state;
      $(".p-name", line).textContent = c.rec ? tr(c.rec.name) : "";
      if ($(".p-now", line)) $(".p-now", line).textContent = tplNow(kind, c);
      $(".p-note", line).textContent = c.note;
      $$("[data-tpl]", line).forEach((e) => e.setAttribute("aria-invalid", String(badCell(c) === e.dataset.tpl)));
    });
    const count = tplCount(kind);
    $("#tpl-sum").textContent = tplSum(count);
    $("#tpl-act").innerHTML = put(tplAct(kind, count));
  }
  document.addEventListener("input", (e) => {
    const el = e.target;
    if (el.id === "find") drawFound(el.value);
    if (el.dataset.part) {
      editLetter(taskBy(S.param), el.dataset.part, el.value);
      grow(el);
      // An emptied question leaves the numbering. No render here: it would take the focus away while typing.
      let n = 0;
      $$("#letter li").forEach((li) => { $(".no", li).textContent = $("textarea", li).value.trim() ? ++n : ""; });
    }
    if (el.dataset.tpl) {
      S.tpl[$("#tpl-rows").dataset.kind][Number(el.dataset.i)][el.dataset.tpl] = el.value;
      patchTemplate();
    }
  });
  // Paste two columns (or one) straight from Excel
  document.addEventListener("paste", (e) => {
    const el = e.target;
    if (!el.dataset || !el.dataset.tpl) return;
    const text = e.clipboardData.getData("text").replace(/\r?\n$/, "");
    if (!/[\t\n]/.test(text)) return;
    e.preventDefault();
    const rows = S.tpl[$("#tpl-rows").dataset.kind];
    text.split(/\r?\n/).slice(0, 500).forEach((line, k) => {
      const cells = line.split("\t");
      const i = Number(el.dataset.i) + k;
      while (rows.length <= i) rows.push({ id: "", val: "" });
      if (el.dataset.tpl === "id") {
        rows[i].id = cells[0].trim();
        if (cells.length > 1) rows[i].val = cells[cells.length - 1].trim();
      } else rows[i].val = cells[0].trim();
    });
    render();
  });

  // Files can be dropped anywhere on the page
  const hasFile = (e) => e.dataTransfer && Array.from(e.dataTransfer.types).includes("Files");
  document.addEventListener("dragover", (e) => {
    if (!hasFile(e)) return;
    e.preventDefault();
    document.body.classList.add("is-drag");
  });
  document.addEventListener("dragleave", (e) => { if (!e.relatedTarget) document.body.classList.remove("is-drag"); });
  document.addEventListener("drop", (e) => {
    if (!hasFile(e)) return;
    e.preventDefault();
    document.body.classList.remove("is-drag");
    if (e.dataTransfer.files[0]) takeFile(e.dataTransfer.files[0]);
  });

  const tip = document.createElement("div");
  tip.className = "tip";
  tip.hidden = true;
  document.body.appendChild(tip);
  document.addEventListener("pointermove", (e) => {
    const hit = e.target.id === "map" ? mapHit(e) : null;
    tip.hidden = !hit;
    if (!hit) return;
    const table = tableOf(e.target.dataset.id);
    e.target.style.cursor = hit.types.length ? "pointer" : "default";
    tip.textContent = upper(t("cmp.row", { n: table.numbers ? table.numbers[hit.row] : hit.row + 2 })) + (hit.types.length ? ": " + hit.types.map((x) => window.i18n.t("err." + x)[0].toLowerCase().replace(/\b(id|vat|ean)\b/g, (w) => w.toUpperCase())).join(", ") : "");
    tip.style.left = Math.min(e.clientX + 14, innerWidth - tip.offsetWidth - 10) + "px";
    tip.style.top = e.clientY + 16 + "px";
  });

  function step(d) {
    const list = $$("#view [data-nav]").filter((e) => e.offsetParent);
    if (!list.length) return;
    let at = list.findIndex((e) => e === document.activeElement || e.contains(document.activeElement));
    if (at < 0) at = list.findIndex((e) => e.classList.contains("is-on"));
    const next = list[at < 0 ? (d > 0 ? 0 : list.length - 1) : Math.max(0, Math.min(list.length - 1, at + d))];
    next.focus();
    next.scrollIntoView({ block: "nearest" });
    if (next.hasAttribute("data-open")) next.click();
  }

  // e.code is used on purpose: shortcuts work the same with a Polish or Russian layout.
  document.addEventListener("keydown", (e) => {
    if ((e.ctrlKey || e.metaKey) && e.code === "KeyK") {
      e.preventDefault();
      return openSheet({ type: "search" });
    }
    if (S.sheet && S.sheet.type === "search") {
      if (e.key === "ArrowDown" || e.key === "ArrowUp") {
        e.preventDefault();
        moveFound(e.key === "ArrowDown" ? 1 : -1);
      }
      if (e.key === "Enter") {
        e.preventDefault();
        runFound(foundAt);
      }
      return;
    }
    if (e.ctrlKey || e.metaKey || e.altKey || e.target.closest("input:not([type=checkbox]), textarea")) return;
    if (S.sheet) {
      if (e.code === "KeyE" && S.sheet.type === "task") finish(S.sheet.id);
      if (e.code === "KeyT" && S.sheet.type === "todo") closeSheet();
      return;
    }
    const digit = /^Digit([1-6])$/.exec(e.code);
    if (e.key === "?" || (e.code === "Slash" && e.shiftKey)) return act.keys();
    if (digit && !e.shiftKey) return go(VIEWS[digit[1] - 1]);
    if (e.code === "KeyJ" || (e.key === "ArrowDown" && document.activeElement.closest("[data-nav]"))) { e.preventDefault(); return step(1); }
    if (e.code === "KeyK" || (e.key === "ArrowUp" && document.activeElement.closest("[data-nav]"))) { e.preventDefault(); return step(-1); }
    if (e.code === "KeyT") { e.preventDefault(); return act.todo(); }
    if (e.code === "KeyC") return checkMail();
    if (e.code === "KeyE") {
      if (S.view === "tasks" && taskBy(S.param)) return finish(S.param);
      const on = S.view === "mail" && $(".mails .is-on");
      if (on) return finish(on.hash.split("/")[2]);
    }
    const choice = { KeyA: "use", KeyS: "keep", KeyD: "ask" }[e.code];
    const row = choice && document.activeElement.closest(".cmp-row");
    if (row) decide(taskBy(S.param), row.dataset.row, choice);
    else if (choice && $(".cmp-row")) step(1); // nothing chosen yet: go to the first row
  });

  if (/Mac|iPhone|iPad/.test(navigator.platform)) $("#search-key").textContent = "⌘ K";
  window.addEventListener("hashchange", () => route(false));
  let resizeTimer;
  window.addEventListener("resize", () => {
    clearTimeout(resizeTimer);
    resizeTimer = setTimeout(() => {
      drawTitle();
      drawMap();
      $$("textarea[data-part]").forEach(grow);
    }, 120);
  });
  let started = false;
  document.addEventListener("langchange", () => {
    if (S.sheet) closeSheet();
    if (started) return render();
    started = true;
    route(true);
  });
})();

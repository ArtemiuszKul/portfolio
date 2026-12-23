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
    todos: loadTodos(), todoOpen: false, sheet: null,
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
      task.letterEdit = null;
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

  function letterOf(task) {
    if (task.letterEdit) return task.letterEdit;
    const points = [];
    const twins = {};
    itemsOf(task).forEach((i) => {
      if (i.kind === "same" || i.decision !== "ask") return;
      const d = i.diffs[0] || {};
      const v = { name: tr(i.name), id: i.id, row: i.row, from: show(d.field, d.from), to: show(d.field, d.to) };
      if (i.reason === "twice") {
        if (twins[i.id]) return;
        twins[i.id] = true;
        const both = itemsOf(task).filter((x) => x.twin === i.twin).map((x) => money(x.diffs[0].to));
        return points.push(t("letter.twice", Object.assign(v, { a: both[0], b: both[1] })));
      }
      if (i.reason === "unknown") return points.push(i.near ? t("letter.unknown", Object.assign(v, { near: i.near.id + ", " + tr(i.near.name) })) : t("letter.unknown0", v));
      if (i.reason) return points.push(t("letter." + i.reason, v));
      points.push(t("letter.other", Object.assign(v, { field: t("cmp." + d.field).toLowerCase() })));
    });
    const head = { file: D.files[task.file].name, changes: many(countOf(task).use, "changes") };
    if (!points.length) return t("letter.clear", head) + "\n\n" + t("letter.end");
    return t("letter.start", head) + "\n\n" + points.map((p, n) => n + 1 + ". " + p).join("\n") + "\n\n" + t("letter.end");
  }

  function decide(task, key, value) {
    const item = itemsOf(task).find((i) => i.key === key);
    if (!item || item.kind === "same" || (value === "use" && !item.canUse)) return;
    item.decision = value;
    // Two rows with one ID: only one of them can win.
    if (item.twin && value === "use") itemsOf(task).forEach((i) => { if (i.twin === item.twin && i !== item) i.decision = "keep"; });
    task.letterEdit = null;
    S.route.ask = true;
    render();
  }

  // ---- Small pieces ------------------------------------------------------------
  const KIND = { quick: "quickLong", long: "longLong", data: "dataLong" };
  const WHY = { table: "whyTable", bill: "whyBill", question: "whyQuestion", stages: "whyStages" };
  const chip = (type) => html`<span class="chip chip-${type}">${t("mail." + type)}</span>`;
  const seg = (action, value, options, label) => html`<div class="seg" role="group" aria-label="${label}">${options.map((o) => html`<button type="button" data-do="${action}" data-val="${o[0]}" data-key="${action + o[0]}" aria-pressed="${String(value === o[0])}">${o[1]}${o[2] !== undefined && html`<b>${o[2]}</b>`}</button>`)}</div>`;
  const dueText = (days) => (days <= 0 ? t("tasks.today") : days === 1 ? t("tasks.tomorrow") : t("tasks.till", { d: dayFrom(days) }));
  const mailTime = (m) => (m.day === 0 ? m.time : dayFrom(m.day, { day: "numeric", month: "short" }));

  const billCheck = (b) => {
    const sum = Math.round(b.lines.reduce((s, l) => s + l[1] * l[2], 0) * 100) / 100;
    return { sum: sum, ok: Math.abs(sum - b.net) < 0.01 };
  };

  function paperSheet(head, lines, opts) {
    return html`<div class="paper sheet-paper" data-scroll="${opts.key}" tabindex="0" role="region" aria-label="${opts.label}"><table>
      <thead><tr class="abc" aria-hidden="true"><td></td>${head.map((h, i) => html`<td>${X.colName(i)}</td>`)}</tr>
      <tr><td class="no" aria-hidden="true">1</td>${head.map((h) => html`<th scope="col">${h}</th>`)}</tr></thead>
      <tbody>${lines.map((r, i) => html`<tr><td class="no" aria-hidden="true">${i + 2}</td>${r.map((v, c) => html`<td class="${typeof v === "number" ? "n" : ""}">${typeof v === "number" && c === 2 ? money(v) : v}</td>`)}</tr>`)}</tbody></table></div>`;
  }

  function todoHtml(place) {
    const left = S.todos.filter((x) => !x.done).length;
    return html`<ul class="todo">${S.todos.map((x) => html`<li class="${x.done ? "is-done" : ""}">
        <label><input type="checkbox" data-todo="${x.id}" data-key="${place}todo${x.id}" ${x.done && new Raw("checked")} /><span class="tick">${icon("check")}</span><span class="txt">${tr(x.text)}</span></label>
        <button type="button" class="ghost-x" data-do="todo-del" data-id="${x.id}" aria-label="${t("todo.remove")}: ${tr(x.text)}">${icon("stop")}</button></li>`)}</ul>
      ${!S.todos.length && html`<p class="quiet">${t("todo.none")}</p>`}
      <form class="add" data-form="todo"><input name="text" data-key="${place}add" maxlength="140" autocomplete="off" placeholder="${t("todo.place")}" aria-label="${t("todo.place")}" /><button type="submit" class="round" aria-label="${t("todo.add")}">${icon("plus")}</button></form>
      <p class="quiet small">${t("todo.count", { n: left })} ${t("todo.saved")}</p>`;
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
      wait.push({ href: "#/tasks/" + x.id, title: tr(x.title), who: client(x).name, note: html`${c.ask > 0 && html`<b class="hot">${many(c.ask, "questions")}</b>`} ${many(c.use, "changes")}`, go: t("today.check") });
    });
    open.filter((x) => x.bill && !billCheck(D.bills[x.bill]).ok).forEach((x) => {
      wait.push({ href: "#/mail/" + x.id, title: t("today.billBad", { no: D.bills[x.bill].no }), who: client(x).name, note: "", go: t("today.open") });
    });
    S.imports.filter((i) => verdictOf(i) === "hold").forEach((i) => {
      wait.push({ href: "#/security/" + i.id, title: t("today.importHold", { name: importName(i) }), who: t("nav.security"), note: "", go: t("today.look") });
    });
    const lead = tables.find((x) => !S.route.file || x.id !== "m1");
    const rest = wait.filter((w) => !lead || w.href !== "#/tasks/" + lead.id);
    const left = S.todos.filter((x) => !x.done).length;
    return html`<div class="today">
      <p class="hello">${tables.length ? tHtml("today.line", { mails: mailLink, tables: link("#/tasks", many(tables.length, "tables")), questions: link("#/tasks/" + tables[0].id, many(asks, "questions")) }) : tHtml("today.calm", { mails: mailLink })}</p>
      <div class="today-col">${lead && leadBox(lead)}
      <section class="win glass wait"><div class="win-head"><h2>${t(lead ? "today.also" : "today.wait")}</h2></div>
        <div class="win-body" data-scroll="wait">${rest.length ? html`<ul class="lines">${rest.map((w) => html`<li><a class="line" href="${w.href}" data-nav data-key="w${w.href}"><span class="line-main"><strong>${w.title}</strong><span class="quiet">${w.who}</span></span><span class="line-note">${w.note}</span><span class="go">${w.go}</span></a></li>`)}</ul>` : html`<p class="quiet pad">${t("today.waitNone")}</p>`}</div></section></div>
      <div class="today-col"><section class="win glass data-win"><div class="win-head"><h2>${t("today.data")}</h2></div>
        <ul class="lines">${S.imports.map((i) => html`<li><a class="line slim" href="#/security/${i.id}"><span class="line-main"><strong>${importName(i)}</strong><span class="quiet">${importTime(i)}</span></span>${state(verdictOf(i))}</a></li>`)}</ul></section>
      <section class="win glass todo-win ${S.todoOpen ? "is-open" : ""}"><button type="button" class="win-head fold" data-do="todo-fold" data-key="todofold" aria-expanded="${String(S.todoOpen)}"><h2>${t("head.todo")}</h2><b class="tag">${left}</b>${icon("fold")}</button>
        ${S.todoOpen && html`<div class="win-body pad" data-scroll="todo">${todoHtml("t")}</div>`}</section></div>
    </div>`;
  };

  // The one task to start with: the most doubtful value of the table and the next step.
  function leadBox(x) {
    const c = countOf(x);
    const asks = itemsOf(x).filter((i) => i.kind !== "same" && i.decision === "ask");
    const item = asks.find((i) => i.reason === "jump") || asks.find((i) => i.diffs.length && !i.isNew);
    const first = x.id === "m1";
    const seen = first ? S.route.mail : !mailBy(x.id).unread;
    const asked = first ? S.route.ask : !c.ask;
    const rows = many(D.files[x.file].rows.length, "rows");
    const steps = [["#/mail/" + x.id, t("today.r1"), seen], ["#/tasks/" + x.id, t("today.r2", { rows: rows }), asked], ["#/tasks/" + x.id, t("today.r3"), false]];
    const at = steps.findIndex((s) => !s[2]);
    const tab = (i) => (i === 2 ? new Raw('data-tab="template"') : "");
    return html`<section class="win glass lead"><p class="lead-who"><strong>${client(x).name}</strong><span class="quiet">${tr(x.title)}</span></p>
      ${item && html`<p class="lead-item">${tr(item.name)}${diffHtml(item.diffs[0])}</p><p class="lead-why">${reasonOf(item)}</p>`}
      <div class="lead-steps"><a class="btn btn-hot" href="${steps[at][0]}" data-nav data-key="lead" ${tab(at)}>${steps[at][1]}</a>
        <ol>${steps.map((s, i) => i !== at && html`<li class="${s[2] ? "is-done" : ""}"><a href="${s[0]}" ${tab(i)}>${icon(s[2] ? "check" : "arrow")}${s[1]}</a></li>`)}</ol></div></section>`;
  }
  const diffHtml = (d) => html`<span class="d"><small>${t("cmp." + d.field)}</small> <s>${show(d.field, d.from)}</s>${icon("arrow")}<em>${show(d.field, d.to)}</em></span>`;

  const state = (v) => html`<span class="state state-${v}">${icon(v === "hold" ? "stop" : v === "ok" ? "check" : "ask")}<span>${t(v === "hold" ? "sec.hold" : v === "ok" ? "sec.sOk" : "sec.sWarn")}</span></span>`;

  V.mail = function () {
    const list = S.mails.filter((m) => S.mailFilter === "all" || m.sort === S.mailFilter);
    const m = mailBy(S.param) || list[0];
    const n = (k) => S.mails.filter((x) => x.sort === k).length;
    return html`<div class="split mail ${S.param ? "has-detail" : ""}">
      <section class="win glass list-win"><div class="win-head">${seg("mail-filter", S.mailFilter, [["all", t("mail.all")], ["quick", t("mail.quick"), n("quick")], ["long", t("mail.long"), n("long")], ["data", t("mail.data"), n("data")]], t("cmp.kinds"))}</div>
        <div class="win-body" data-scroll="mails"><ul class="mails">${list.map((x) => html`<li><a href="#/mail/${x.id}" data-nav data-open data-key="m${x.id}" class="${x === m ? "is-on" : ""} ${x.unread ? "is-new" : ""} ${taskBy(x.id).finished ? "is-done" : ""}" ${x === m && new Raw('aria-current="true"')}>
          <span class="who">${client(x).name}</span><time>${mailTime(x)}</time><span class="subj">${tr(x.subject)}</span>${x.sorting ? html`<span class="chip chip-wait">${t("mail.reading")}</span>` : chip(x.sort)}</a></li>`)}</ul>
          ${!list.length && html`<p class="quiet pad">${t("mail.none")}</p>`}</div>
        <div class="win-foot"><button type="button" class="btn wide" data-do="check-mail" data-key="checkmail">${t("head.check")}<kbd>C</kbd></button></div></section>
      ${m ? mailDetail(m) : html`<section class="win glass"></section>`}
    </div>`;
  };

  function mailDetail(m) {
    const who = client(m);
    const task = taskBy(m.id);
    return html`<section class="win glass detail" aria-label="${tr(m.subject)}">
      <div class="win-body pad-l" data-scroll="mail-${m.id}">
        <a class="back" href="#/mail">${icon("back")}${t("head.back")}</a>
        <header class="msg-head"><h2>${tr(m.subject)}</h2><p><strong>${who.person}</strong>, ${who.name} <span class="quiet">${who.mail}</span></p><time class="quiet">${m.day === 0 ? m.time : dayFrom(m.day) + ", " + m.time}</time></header>
        ${m.sorting ? html`<p class="sorted"><span class="chip chip-wait">${t("mail.reading")}</span></p>` : html`<div class="sorted"><span class="quiet">${t("mail.sorted")}</span>
          ${m.sort === "data" || m.bill ? html`<strong>${t("mail." + KIND[m.sort])}</strong>` : seg("resort", m.sort, [["quick", t("mail.quickLong")], ["long", t("mail.longLong")]], t("mail.sorted"))}
          <span class="quiet">${t("mail.why")}: ${t("mail." + WHY[m.why])}</span></div>`}
        <div class="msg-body">${tr(m.body).split("\n\n").map((p) => html`<p>${p}</p>`)}<p>${who.person}</p></div>
        ${m.file && fileBox(m)}${m.bill && billBox(m)}
      </div>
      <div class="win-foot">${m.file ? html`<a class="btn btn-hot" href="#/tasks/${m.id}">${t("mail.compare")}</a>` : !m.bill && html`<button type="button" class="btn btn-hot" data-do="open-task" data-id="${m.id}">${t("mail.openTask")}</button>`}
        ${m.bill && !billCheck(D.bills[m.bill]).ok && html`<button type="button" class="btn btn-hot" data-do="bill-ask" data-id="${m.id}">${t("bill.ask")}</button>`}
        ${m.bill && html`<button type="button" class="btn ${billCheck(D.bills[m.bill]).ok ? "btn-hot" : ""}" data-do="bill-file" data-id="${m.id}">${t("bill.toExcel")}</button>`}
        <button type="button" class="btn" data-do="to-todo" data-id="${m.id}">${t("mail.toTodo")}</button>
        <button type="button" class="btn push" data-do="finish" data-id="${m.id}" data-key="finish">${task.finished ? t("mail.undone") : t("mail.done")}<kbd>E</kbd></button></div></section>`;
  }

  function fileBox(m) {
    const f = D.files[m.file];
    const lines = f.rows.map((r) => tplLine(r));
    return html`<section class="attach" aria-label="${t("mail.file")}"><p class="attach-name">${icon("file")}<strong>${f.name}</strong><span class="quiet">${many(f.rows.length, "rows")}</span><button type="button" class="link" data-do="file-get" data-id="${m.file}">${t("mail.download")}</button></p>
      ${paperSheet(tplHead(), lines.slice(0, 5), { key: "att" + m.id, label: f.name })}
      ${lines.length > 5 && html`<p class="quiet small">${t("mail.more", { n: many(lines.length - 5, "rows") })}</p>`}</section>`;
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
      <div class="bill-read">${!c.ok && html`<div class="gap"><strong>${t("bill.gap", { d: money(Math.abs(c.sum - b.net)) })}</strong><span>${t("bill.bad", { a: money(c.sum), b: money(b.net) })}. ${t("bill.badHint")}</span></div>`}<h3>${t("bill.read")}</h3><dl>${fields.map((f) => html`<div class="${f[2] ? "is-bad" : ""}"><dt>${f[0]}</dt><dd>${f[1]}</dd></div>`)}</dl>
        ${c.ok && html`<p class="note note-ok">${icon("check")}<span>${t("bill.good")}</span></p>`}</div></div></section>`;
  }

  V.tasks = function () {
    const task = taskBy(S.param);
    if (task && task.type === "data") return compareView(task);
    const col = (type) => {
      const list = S.tasks.filter((x) => x.type === type && !x.finished);
      return html`<section class="win glass col col-${type}"><div class="win-head"><h2>${t("tasks." + type)}</h2><span class="quiet">${upper(t("tasks." + type + "Sub"))}</span></div>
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
      <span class="dots"><span class="dots-row" aria-hidden="true">${x.steps.map((s) => html`<i class="${s.done ? "on" : ""}"></i>`)}</span><span class="quiet">${t("tasks.steps", { a: done, b: x.steps.length })}</span></span>
      ${next && html`<span class="next">${t("tasks.next", { s: tr(next.text) })}</span>`}</button>`;
  }

  function compareView(task) {
    const f = D.files[task.file];
    const all = itemsOf(task);
    const rank = { ask: 0, new: 1, change: 2, same: 3 };
    const groups = { all: all, ask: all.filter((i) => i.kind !== "same" && i.decision === "ask"), change: all.filter((i) => i.kind !== "same" && i.decision !== "ask"), same: all.filter((i) => i.kind === "same") };
    const list = groups[S.cmpFilter].slice().sort((a, b) => rank[a.kind] - rank[b.kind] || a.row - b.row);
    const c = countOf(task);
    const tpl = templateOf(task);
    const lines = tpl.changes.concat(tpl.fresh);
    const prod = S.imports[0];
    const row = (i) => {
      const same = i.kind === "same";
      const btn = (v, label) => html`<button type="button" data-do="decide" data-id="${task.id}" data-row="${i.key}" data-val="${v}" data-key="${i.key + v}" tabindex="-1" aria-pressed="${String(i.decision === v)}" ${v === "use" && !i.canUse && new Raw("disabled")}>${label}</button>`;
      return html`<li class="cmp-row is-${same ? "same" : i.decision}" tabindex="0" data-nav data-row="${i.key}" data-key="r${i.key}" aria-label="${t("cmp.row", { n: i.row })}, ${tr(i.name)}">
        <span class="cmp-no">${i.row}</span>
        <span class="cmp-name"><strong>${tr(i.name)}</strong><span class="quiet">${i.id || t("cmp.noId")}</span></span>
        <span class="cmp-diff">${i.isNew ? html`<span class="d"><em>${i.diffs.filter((d) => d.field !== "ean").map((d) => show(d.field, d.to)).join(", ")}</em></span>` : i.diffs.map(diffHtml)}${reasonOf(i) && html`<span class="why">${reasonOf(i)}</span>`}</span>
        ${same ? html`<span></span>` : html`<span class="seg seg-s" role="group" aria-label="${t("cmp.decision")}">${btn("use", t("cmp.use"))}${btn("keep", t("cmp.keep"))}${btn("ask", t("cmp.askBtn"))}</span>`}</li>`;
    };
    return html`<div class="split cmp">
      <section class="win glass"><div class="win-head tall"><a class="back show" href="#/tasks" aria-label="${t("head.back")}">${icon("back")}</a><div class="file-title"><h2>${f.name}</h2><p class="quiet">${client(task).name}. ${t("cmp.with", { name: importName(prod), time: dbKey() ? t("cmp.prev") : importTime(prod) })}</p></div></div>
        <div class="jumps">${[["template", "cmp.toTemplate", lines.length], ["letter", "cmp.toLetter", c.ask]].map((j) => html`<button type="button" class="btn" data-do="cmp-jump" data-val="${j[0]}">${t(j[1], { n: j[2] })}</button>`)}</div>
        <div class="win-tools">${seg("cmp-filter", S.cmpFilter, [["all", t("cmp.all"), all.length], ["ask", t("cmp.ask"), groups.ask.length], ["change", t("cmp.change"), groups.change.length], ["same", t("cmp.same"), groups.same.length]], t("cmp.kinds"))}<span class="hints quiet"><kbd>A</kbd><kbd>S</kbd><kbd>D</kbd> ${t("cmp.hints")}</span></div>
        <div class="win-body" data-scroll="cmp${task.id}"><ul class="cmp-list">${list.map(row)}</ul>${!list.length && html`<p class="quiet pad">${t("cmp.nothing")}</p>`}</div></section>
      <section class="win glass result"><div class="win-head">${seg("cmp-tab", task.tab, [["template", t("cmp.template"), lines.length], ["letter", t("cmp.letter"), c.ask]], t("cmp.kinds"))}</div>
        ${task.tab === "template" ? html`<div class="win-body pad grow">${lines.length ? html`${paperSheet(tplHead(), lines.map(tplLine), { key: "tpl" + task.id, label: t("cmp.template") })}<p class="quiet small">${t("cmp.templateHint")}</p>` : html`<p class="quiet">${t("cmp.templateNone")}</p>`}</div>
          <div class="win-foot"><button type="button" class="btn btn-hot" data-do="cmp-get" data-id="${task.id}" data-key="cmpget" ${!lines.length && new Raw("disabled")}>${icon("down")}${t("cmp.get")}</button><button type="button" class="btn push" data-do="finish" data-id="${task.id}" data-key="finish">${task.finished ? t("mail.undone") : t("cmp.finish")}<kbd>E</kbd></button></div>`
        : html`<div class="win-body pad grow"><textarea class="paper letter" id="letter" data-letter="${task.id}" data-key="letter" aria-label="${t("cmp.letter")}" spellcheck="false">${letterOf(task)}</textarea></div>
          <div class="win-foot"><button type="button" class="btn btn-hot" data-do="send" data-id="${task.id}" data-key="send">${t("cmp.send")}</button><button type="button" class="btn" data-do="copy" data-key="copy">${t("cmp.copy")}</button></div>`}</section>
    </div>`;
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
      <section class="win glass list-win"><div class="win-body pad" data-scroll="files">
        <button type="button" class="drop" data-do="pick" data-key="pick">${icon("imports")}<strong>${S.reading ? t("imp.reading") : t("imp.drop")}</strong><span>${t("imp.dropOr")}</span></button>
        <p class="quiet small">${t("imp.dropNote")}</p><button type="button" class="link" data-do="sample">${t("imp.sample")}</button>
        <h2 class="sub">${t("imp.list")}</h2><ul class="lines bare">${files.map((i) => {
          const rep = reportOf(i.id);
          return html`<li><a class="line slim ${i === imp ? "is-on" : ""}" href="#/imports/${i.id}" data-nav data-open data-key="i${i.id}" ${i === imp && new Raw('aria-current="true"')}><span class="line-main"><strong>${importName(i)}</strong><span class="quiet">${importTime(i)}, ${many(rep.total, "rows")}</span></span><b class="tag ${rep.found.length ? "hot" : ""}">${rep.found.length ? num(rep.found.length) : icon("check")}</b></a></li>`;
        })}</ul></div></section>
      <section class="win glass detail"><div class="win-body pad-l" data-scroll="rep${imp.id}">
        <header class="rep-head"><h2>${importName(imp)}</h2><p class="rep-line">${r.found.length ? t("imp.bad", { problems: many(r.found.length, "problems"), rows: many(r.bad.size, "rows") }) : t("imp.clean")}</p><p class="quiet">${t("imp.of", { rows: many(r.total, "rows"), columns: many(r.columns, "columns") })}</p></header>
        <figure class="map"><canvas id="map" data-id="${imp.id}" role="img" aria-label="${t("imp.mapLabel", { a: num(r.bad.size), b: num(r.total) })}"></canvas><figcaption class="quiet small">${per > 1 ? t("imp.mapMany", { n: per }) : t("imp.map")}</figcaption></figure>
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
    if (rows.filter((r) => String(r.id).trim() === id).length > 1) return bad("twice");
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
  const tplCount = (kind) => {
    const all = S.tpl[kind].map((r) => tplCheck(kind, r, S.tpl[kind]));
    return { a: all.filter((c) => c.state === "ok").length, b: all.filter((c) => c.state === "bad" || c.state === "wait").length };
  };
  const tplRow = (kind, r, i) => {
    const c = tplCheck(kind, r, S.tpl[kind]);
    return html`<tr data-tr="${i}" class="is-${c.state}"><td class="no" aria-hidden="true">${i + 2}</td>
      <td><input data-tpl="id" data-i="${i}" data-key="ti${i}" inputmode="numeric" autocomplete="off" value="${r.id}" aria-label="${t("tpl.id")}, ${t("cmp.row", { n: i + 2 })}" /></td><td class="p-name">${c.rec ? tr(c.rec.name) : ""}</td>
      ${kind !== "archive" && html`<td class="p-now">${tplNow(kind, c)}</td><td><input data-tpl="val" data-i="${i}" data-key="tv${i}" inputmode="${kind === "price" || kind === "vat" ? "decimal" : "text"}" autocomplete="off" value="${tplVal(kind, r, c)}" aria-label="${t("tpl.new")}, ${t("cmp.row", { n: i + 2 })}" /></td>`}<td class="p-note">${c.note}</td></tr>`;
  };
  function tplPad(kind) {
    const rows = S.tpl[kind];
    while (rows.length < 7 || rows[rows.length - 1].id || rows[rows.length - 1].val) rows.push({ id: "", val: "" });
    return rows;
  }

  V.templates = function () {
    const kind = TPL.includes(S.param) ? S.param : "price";
    const rows = tplPad(kind);
    const ready = S.tasks.filter((x) => x.type === "data" && !x.finished);
    const cols = [t("tpl.id"), t("tpl.product")].concat(kind === "archive" ? [""] : [t("tpl.now"), t("tpl.new"), ""]);
    return html`<div class="split tpl">
      <section class="win glass list-win"><div class="win-body pad" data-scroll="tpls"><h2 class="sub first">${t("tpl.list")}</h2>
        <ul class="lines bare">${TPL.map((k) => html`<li><a class="line slim ${k === kind ? "is-on" : ""}" href="#/templates/${k}" data-nav data-open data-key="k${k}" ${k === kind && new Raw('aria-current="true"')}><strong>${t("tpl." + k)}</strong></a></li>`)}</ul>
        <h2 class="sub">${t("tpl.ready")}</h2><p class="quiet small">${upper(t("tpl.readySub"))}</p>
        <ul class="lines bare">${ready.map((x) => html`<li><a class="line slim" href="#/tasks/${x.id}" data-tab="template"><span class="line-main"><strong>${client(x).name}</strong><span class="quiet">${D.files[x.file].name}</span></span><b class="tag">${templateOf(x).changes.length + templateOf(x).fresh.length}</b></a></li>`)}</ul></div></section>
      <section class="win glass detail"><div class="win-body pad-l" data-scroll="tpl${kind}"><header class="rep-head"><h2>${t("tpl." + kind)}</h2><p class="quiet">${t("tpl.hint")}</p></header>
        <div class="paper sheet-paper edit ${kind === "price" || kind === "vat" ? "nums" : ""}"><table><thead><tr class="abc" aria-hidden="true"><td></td>${cols.map((c, i) => html`<td>${c && X.colName(i)}</td>`)}</tr><tr><td class="no" aria-hidden="true">1</td>${cols.map((c) => (c ? html`<th scope="col">${c}</th>` : html`<td></td>`))}</tr></thead><tbody id="tpl-rows" data-kind="${kind}">${rows.map((r, i) => tplRow(kind, r, i))}</tbody></table></div></div>
        <div class="win-foot"><button type="button" class="btn btn-hot" data-do="tpl-get" data-id="${kind}" data-key="tplget">${icon("down")}${t("cmp.get")}</button><span class="quiet" id="tpl-count" aria-live="polite">${t("tpl.count", tplCount(kind))}</span><button type="button" class="btn push" data-do="tpl-clear" data-id="${kind}">${t("tpl.clear")}</button></div></section></div>`;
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
    const order = { fail: 0, warn: 1, ok: 2 };
    return html`<div class="split sec">
      <section class="win glass list-win"><div class="win-body pad" data-scroll="secs"><h2 class="sub first">${t("sec.list")}</h2><ul class="lines bare">${S.imports.map((i) => html`<li><a class="line slim ${i === imp ? "is-on" : ""}" href="#/security/${i.id}" data-nav data-open data-key="s${i.id}" ${i === imp && new Raw('aria-current="true"')}><span class="line-main"><strong>${importName(i)}</strong><span class="quiet">${importTime(i)}</span></span>${state(verdictOf(i))}</a></li>`)}</ul></div></section>
      <section class="win glass detail"><div class="win-body pad-l" data-scroll="sec${imp.id}"><header class="verdict verdict-${verdict}"><span class="seal">${icon(verdict === "hold" ? "stop" : "check")}</span><div><h2>${verdict === "hold" ? t("sec.holdName." + imp.id) : t("sec." + verdict)}</h2>${short && html`<p class="short">${t("sec.short", { d: money(short.data.diff) })}</p>`}<p>${t(manual ? "sec.heldBy" : "sec." + verdict + "Text")}</p></div></header>
        <h3 class="sub">${t("sec.checks")}</h3><ul class="checks">${v.checks.slice().sort((a, b) => order[a.status] - order[b.status]).map((c) => html`<li class="is-${c.status}"><span class="mk">${icon(c.status === "ok" ? "check" : c.status === "warn" ? "ask" : "stop")}</span><strong>${t("sec." + c.key)}</strong><span class="val">${checkText(c)}</span><span class="st">${t(c.status === "ok" ? "sec.sOk" : c.status === "warn" ? "sec.sWarn" : "sec.sFail")}</span></li>`)}</ul></div>
        <div class="win-foot">${v.verdict === "hold" && html`<button type="button" class="btn btn-hot" data-do="again" data-key="again" ${S.loading && new Raw("disabled")}>${S.loading ? t("sec.loading") : t("sec.again")}</button>`}<button type="button" class="btn" data-do="hold" data-id="${imp.id}" data-key="hold">${verdict === "hold" ? t("sec.release") : t("sec.put")}</button><a class="btn push" href="#/imports/${imp.id}">${t("sec.report")}</a></div></section></div>`;
  };

  // ---- Render --------------------------------------------------------------------
  function render(entering) {
    const active = document.activeElement;
    const key = active && active.getAttribute && active.getAttribute("data-key");
    const inSheet = active && active.closest && active.closest("#sheet");
    const caret = key && "selectionStart" in active ? active.selectionStart : null;
    const scrolls = $$("#view [data-scroll]").map((e) => [e.getAttribute("data-scroll"), e.scrollTop, e.scrollLeft]);

    $("#app").dataset.view = S.view;
    drawTitle();
    const unread = S.mails.filter((m) => m.unread).length;
    $("#rail").innerHTML = put(VIEWS.map((v, i) => html`<a href="#/${v}" ${v === S.view && new Raw('aria-current="page"')} title="${t("head." + v)} (${i + 1})">${icon(v)}<span>${t("nav." + v)}</span>${v === "mail" && unread > 0 && html`<b class="count">${unread}</b>`}${v === "security" && S.imports.some((x) => verdictOf(x) === "hold") && html`<b class="count dot-only" aria-hidden="true"></b>`}</a>`));
    $("#rail").style.setProperty("--at", VIEWS.indexOf(S.view));
    $("#todo-count").textContent = S.todos.filter((x) => !x.done).length || "";

    const view = $("#view");
    view.innerHTML = put(V[S.view]());
    view.classList.toggle("enter", !!entering);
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
    drawMap();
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
      if (!first) S.route.mail = true;
    }
    const task = S.view === "tasks" && taskBy(S.param);
    if (task && task.type !== "data") {
      history.replaceState(null, "", "#/tasks");
      S.param = "";
      openSheet({ type: "task", id: task.id });
    }
    if (S.lastTask !== S.param) S.cmpFilter = "all";
    S.lastTask = S.param;
    render(true);
    if (!first && innerWidth <= 980) scrollTo(0, 0);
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
      g.fillStyle = bad ? "#ff7a45" : "rgba(255,238,224,.17)";
      g.beginPath();
      g.roundRect((i % cols) * step, Math.floor(i / cols) * step, step - 2, step - 2, 2);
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
  function openSheet(data) {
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
  sheet.addEventListener("close", () => { if (!sheet.open) S.sheet = null; });
  sheet.addEventListener("click", (e) => { if (e.target === sheet) closeSheet(); });

  const closeBtn = () => html`<button type="button" class="round x" data-do="close" aria-label="${t("head.close")}">${icon("stop")}</button>`;
  function drawSheet() {
    const s = S.sheet;
    sheet.className = "glass sheet-" + s.type;
    if (s.type === "todo") sheet.innerHTML = put(html`<div class="win-head"><h2>${t("head.todo")}</h2>${closeBtn()}</div><div class="win-body pad">${todoHtml("s")}</div>`);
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
      if (S.view === "imports") render();
      toast(t({ big: "imp.eBig", empty: "imp.eEmpty" }[e.code] || "imp.eFormat"));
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
    "todo-fold": () => { S.todoOpen = !S.todoOpen; render(); },
    "cmp-jump": (el) => {
      taskBy(S.param).tab = el.dataset.val;
      render();
      $(".result").scrollIntoView({ block: "start", behavior: matchMedia("(prefers-reduced-motion: reduce)").matches ? "auto" : "smooth" });
    },
    "mail-filter": (el) => { S.mailFilter = el.dataset.val; render(); },
    "cmp-filter": (el) => { S.cmpFilter = el.dataset.val; render(); },
    "cmp-tab": (el) => { taskBy(S.param).tab = el.dataset.val; render(); },
    group: (el) => { S.openGroup = el.dataset.val; render(); },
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
      taskBy(el.dataset.id).waiting = true;
      closeSheet();
      toast(t("cmp.sent"));
      render();
    },
    copy: () => {
      const box = $("#letter", S.sheet ? sheet : document);
      const ok = () => toast(t("cmp.copied"));
      if (navigator.clipboard && window.isSecureContext) navigator.clipboard.writeText(box.value).then(ok, () => box.select());
      else {
        box.select();
        if (document.execCommand("copy")) ok();
      }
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
      if (!rows.length) return toast(t("tpl.none"));
      save("import_" + kind + ".xlsx", [{ name: t("tpl." + kind), rows: [["ID", kind === "archive" ? t("tpl.archiveCol") : t("cmp." + kind)]].concat(rows), widths: [12, 30] }]);
    },
    "tpl-clear": (el) => { S.tpl[el.dataset.id] = []; render(); },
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
    const tab = e.target.closest("a[data-tab]");
    if (tab) taskBy(tab.hash.split("/")[2]).tab = tab.dataset.tab;
    const el = e.target.closest("[data-do]");
    if (el && act[el.dataset.do]) return act[el.dataset.do](el);
    if (e.target.id === "map") {
      const hit = mapHit(e);
      if (hit && hit.types.length) {
        S.openGroup = hit.types[0];
        render();
        $(".grp.is-on").scrollIntoView({ block: "nearest", behavior: "smooth" });
      }
    }
  });

  document.addEventListener("change", (e) => {
    const el = e.target;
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
    });
    $("#tpl-count").textContent = t("tpl.count", tplCount(kind));
  }
  document.addEventListener("input", (e) => {
    const el = e.target;
    if (el.id === "find") drawFound(el.value);
    if (el.dataset.letter) taskBy(el.dataset.letter).letterEdit = el.value;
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
    }, 120);
  });
  let started = false;
  document.addEventListener("langchange", () => {
    if (S.sheet) closeSheet();
    S.tasks.forEach((x) => { x.letterEdit = null; });
    if (started) return render();
    started = true;
    route(true);
  });
})();

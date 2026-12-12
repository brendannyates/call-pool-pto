/* Call Pool PTO: pure logic, no Office.js. Used by the task pane and by the node tests.
   The PTO tab is a day grid: column A holds "Call Pool N" section heads and provider names, each section's
   second row holds the dates (Excel serials), and each provider row holds codes from the tab's legend:
   P = PTO, 1/2 Day P = half-day PTO, C = call out, L = leave (LOA), H = holiday. O / OFF (regular day off) is ignored. */
(function (root) {
  "use strict";
  const DAY = 86400000;
  const DOW = ["Sun", "Mon", "Tue", "Wed", "Thu", "Fri", "Sat"];

  /* ---- dates: Excel serials (1900 system) <-> ISO yyyy-mm-dd, all in UTC so time zones never shift a day ---- */
  const serialToUTC = s => Math.round((s - 25569) * DAY);
  const utcToSerial = ms => Math.round(ms / DAY) + 25569;
  const isoToSerial = iso => { const [y, m, d] = String(iso).split("-").map(Number); return utcToSerial(Date.UTC(y, m - 1, d)); };
  const serialToISO = s => new Date(serialToUTC(s)).toISOString().slice(0, 10);
  const dow = s => new Date(serialToUTC(s)).getUTCDay();
  const isWeekday = s => { const d = dow(s); return d >= 1 && d <= 5; };
  const md = s => { const d = new Date(serialToUTC(s)); return (d.getUTCMonth() + 1) + "/" + d.getUTCDate(); };
  const dayLabel = s => DOW[dow(s)] + " " + md(s);
  const mdy = s => md(s) + "/" + serialToISO(s).slice(0, 4);
  /* local calendar date of a JS Date as a serial (the pane's "today") */
  const localSerial = d => utcToSerial(Date.UTC(d.getFullYear(), d.getMonth(), d.getDate()));
  /* coverage weeks run Saturday to Friday; Settings stores the Monday */
  const satOfMonday = mon => mon - 2;
  const satOnOrBefore = s => s - ((dow(s) + 1) % 7);

  /* ---- codes ---- */
  const TYPES = {
    pto: { code: "P", label: "PTO", kind: "pto" },
    half: { code: "1/2 Day P", label: "½ day PTO", kind: "pto" },
    callout: { code: "C", label: "Call out", kind: "pto" },
    leave: { code: "L", label: "Leave", kind: "leave" }
  };
  const norm = v => String(v == null ? "" : v).trim().toUpperCase();
  function typeOf(v) {
    const n = norm(v);
    if (n === "") return "";
    if (n === "P") return "pto";
    if (n === "1/2 DAY P") return "half";
    if (n === "C") return "callout";
    if (n === "L") return "leave";
    if (n === "H") return "holiday";
    return "other";
  }
  const isOut = t => t === "pto" || t === "half" || t === "callout" || t === "leave";

  /* Excel TRIM: trims and collapses inner runs of spaces */
  const xtrim = v => String(v == null ? "" : v).replace(/ +/g, " ").trim();
  const lastName = s => { const t = xtrim(s); const i = t.lastIndexOf(" "); return (i < 0 ? t : t.slice(i + 1)).toLowerCase(); };
  const sameLast = (a, b) => !!xtrim(a) && !!xtrim(b) && lastName(a) === lastName(b);

  /* ---- PTO tab layout ---- */
  const isPoolHead = v => /^call pool \d+$/i.test(xtrim(v));
  /* colA: column A values for rows 1..n. Returns sections with 1-based rows. */
  function parseSections(colA) {
    const a = colA.map(xtrim), heads = [];
    a.forEach((t, i) => { if (isPoolHead(t)) heads.push(i + 1); });
    let lastUsed = 0; a.forEach((t, i) => { if (t) lastUsed = i + 1; });
    return heads.map((head, k) => {
      const end = k + 1 < heads.length ? heads[k + 1] - 1 : lastUsed;
      let first = head + 2;
      for (let r = head + 1; r <= end; r++) if (/^providers:?$/i.test(a[r - 1])) { first = r + 1; break; }
      const rows = [];
      for (let r = first; r <= end; r++) if (a[r - 1]) rows.push({ row: r, name: a[r - 1], placeholder: /^employee$/i.test(a[r - 1]) });
      const t = a[head - 1];
      return { pool: "Call Pool " + t.match(/\d+/)[0], num: +t.match(/\d+/)[0], head, dateRow: head + 1, first, last: Math.max(first, end), rows };
    });
  }
  const providers = sections => sections.flatMap(s => s.rows.filter(r => !r.placeholder).map(r => ({ ...r, pool: s.pool, num: s.num })));

  /* ---- week status (same rules as the sheet formulas) ---- */
  function runs(flags, days) {
    const out = [];
    for (let i = 0; i < flags.length; i++) {
      if (!flags[i] || (i > 0 && flags[i - 1])) continue;
      let j = i; while (j + 1 < flags.length && flags[j + 1]) j++;
      out.push(i === j ? md(days[i]) : md(days[i]) + " to " + md(days[j]));
    }
    return out.join(", ");
  }
  /* codes7: the 7 cells Saturday..Friday. Returns the PTO-column text, the Leave-column text and per-type day lists. */
  function weekStatus(codes7, sat) {
    const days = Array.from({ length: 7 }, (_, i) => sat + i), t = codes7.map(typeOf);
    const part = key => { const f = t.map(x => x === key); return f.some(Boolean) ? TYPES[key].label + " " + runs(f, days) : ""; };
    const lf = t.map(x => x === "leave");
    const items = [];
    ["pto", "half", "callout", "leave"].forEach(key => { const f = t.map(x => x === key); if (f.some(Boolean)) items.push({ type: key, label: TYPES[key].label, dates: runs(f, days) }); });
    return { pto: [part("pto"), part("half"), part("callout")].filter(Boolean).join("; "), leave: lf.some(Boolean) ? runs(lf, days) : "", items };
  }
  /* Dashboard "Covering" text for one pool: entries [{name, pto, leave}] in sheet order */
  function coveringText(entries, onCall) {
    return entries.map(e => {
      const info = e.pto + (e.pto && e.leave ? "; " : "") + (e.leave ? "Leave " + e.leave : "");
      return info ? (sameLast(e.name, onCall) ? "⚠ ON CALL: " : "") + xtrim(e.name) + " " + info : "";
    }).filter(Boolean).join(" & ");
  }

  /* ---- writing time off ---- */
  /* cells: [{serial, value}] for each day from..to. typeKey: pto | half | callout | leave | clear.
     Never overwrites holidays or O/OFF days; weekends are skipped unless weekdaysOnly is false. */
  function planWrite(cells, typeKey, opts) {
    const o = Object.assign({ weekdaysOnly: true }, opts), changes = [], skipped = [];
    const code = typeKey === "clear" ? "" : TYPES[typeKey].code;
    const values = cells.map(c => {
      const cur = c.value == null ? "" : c.value, t = typeOf(cur);
      if (typeKey === "clear") { if (isOut(t)) { changes.push({ serial: c.serial, from: cur, to: "" }); return ""; } return cur; }
      if (t === "holiday") { skipped.push({ serial: c.serial, why: "holiday" }); return cur; }
      if (t === "other") { skipped.push({ serial: c.serial, why: "day off (" + xtrim(cur) + ")" }); return cur; }
      if (o.weekdaysOnly && !isWeekday(c.serial)) { if (!t) skipped.push({ serial: c.serial, why: "weekend" }); return cur; }
      if (norm(cur) === norm(code)) return cur;
      changes.push({ serial: c.serial, from: cur, to: code });
      return code;
    });
    return { values, changes, skipped };
  }

  /* runs of time off in a row of cells [{serial, value}]: same type, joined across weekends, holidays and days off */
  function timeOffRuns(cells) {
    const out = []; let cur = null, gapWork = false;
    for (const c of cells) {
      const t = typeOf(c.value);
      if (isOut(t)) {
        if (cur && cur.type === t && !gapWork) { cur.end = c.serial; cur.days++; }
        else { cur = { type: t, label: TYPES[t].label, start: c.serial, end: c.serial, days: 1 }; out.push(cur); }
        gapWork = false;
      } else if (cur && t === "" && isWeekday(c.serial)) gapWork = true;
    }
    return out.map(r => ({ ...r, text: r.start === r.end ? dayLabel(r.start) : dayLabel(r.start) + " to " + dayLabel(r.end) }));
  }

  /* weeks this provider is on call in [from, to]. weeks [{label, mon}], assign {label: [name pool1..8]} */
  function onCallWeeks(name, num, from, to, weeks, assign) {
    return weeks.filter(w => { const sat = satOfMonday(w.mon); return sat <= to && sat + 6 >= from && sameLast((assign[w.label] || [])[num - 1], name); });
  }
  function weekForSerial(weeks, s) { return weeks.find(w => s >= satOfMonday(w.mon) && s <= satOfMonday(w.mon) + 6) || null; }

  /* ---- sheet formulas (tested in Excel; the pane installs them, Setup shows them for copying) ---- */
  const F_PTO = `=LET(
  wk, $B$2,
  mon, XLOOKUP(wk, {WKL}, {WKM}, ""),
  c, IFERROR(XMATCH(mon - 2, $D$4:$XFD$4), 0),
  IF(OR(TRIM($A{R}) = "", c = 0), "",
  LET(
    days, mon - 2 + SEQUENCE(1, 7, 0),
    code, UPPER(TRIM(INDEX($D{R}:$XFD{R}, 1, c):INDEX($D{R}:$XFD{R}, 1, c + 6) & "")),
    runs, LAMBDA(f, LET(
      s, FILTER(days, f * NOT(HSTACK(FALSE, TAKE(f, , 6)))),
      e, FILTER(days, f * NOT(HSTACK(DROP(f, , 1), FALSE))),
      TEXTJOIN(", ", TRUE, IF(s = e, TEXT(s, "m/d"), TEXT(s, "m/d") & " to " & TEXT(e, "m/d"))))),
    pick, LAMBDA(label, f, IF(OR(f), label & " " & runs(f), "")),
    TEXTJOIN("; ", TRUE,
      pick("PTO", code = "P"),
      pick("½ day PTO", code = "1/2 DAY P"),
      pick("Call out", code = "C"))
  )))`;
  const F_LEAVE = `=LET(
  wk, $B$2,
  mon, XLOOKUP(wk, {WKL}, {WKM}, ""),
  c, IFERROR(XMATCH(mon - 2, $D$4:$XFD$4), 0),
  IF(OR(TRIM($A{R}) = "", c = 0), "",
  LET(
    days, mon - 2 + SEQUENCE(1, 7, 0),
    f, UPPER(TRIM(INDEX($D{R}:$XFD{R}, 1, c):INDEX($D{R}:$XFD{R}, 1, c + 6) & "")) = "L",
    IF(NOT(OR(f)), "",
    LET(
      s, FILTER(days, f * NOT(HSTACK(FALSE, TAKE(f, , 6)))),
      e, FILTER(days, f * NOT(HSTACK(DROP(f, , 1), FALSE))),
      TEXTJOIN(", ", TRUE, IF(s = e, TEXT(s, "m/d"), TEXT(s, "m/d") & " to " & TEXT(e, "m/d")))))
  )))`;
  const F_COVERING = `=LET(
  pool, "Call Pool " & $B{R},
  nm, TRIM(PTO!$A$1:$A$300 & ""),
  sec, SCAN("", nm, LAMBDA(a, x, IF(LEFT(x, 10) = "Call Pool ", x, a))),
  pto, PTO!$B$1:$B$300 & "",
  lv, PTO!$C$1:$C$300 & "",
  last, LAMBDA(t, IFERROR(TEXTAFTER(TRIM(t), " ", -1), TRIM(t))),
  info, pto & IF((pto <> "") * (lv <> ""), "; ", "") & IF(lv <> "", "Leave " & lv, ""),
  txt, IF(info = "", "", IF(last(nm) = last($C{R}), "⚠ ON CALL: ", "") & nm & " " & info),
  keep, (sec = pool) * (nm <> pool) * (nm <> "Providers:") * (nm <> "") * (txt <> ""),
  TEXTJOIN(" & ", TRUE, FILTER(txt, keep, ""))
)`;
  /* dateRow: the PTO tab row that holds the dates (row 4 in the Call Pool workbook) */
  const withDateRow = (f, dateRow) => f.split("$D$4:$XFD$4").join("$D$" + dateRow + ":$XFD$" + dateRow);
  /* refs: where the coverage weeks are ({ label, mon } ranges found by header on Settings); default = the old tables */
  const TABLE_REFS = { label: "Cov_Wk_Range[Coverage Week Range]", mon: "Wk_Start_Date[Week Start Date (Mon)]" };
  const withWeeks = (f, refs) => { const r = refs || TABLE_REFS; return f.split("{WKL}").join(r.label).split("{WKM}").join(r.mon); };
  const FORMULAS = {
    pto: (row, dateRow = 4, refs) => withWeeks(withDateRow(F_PTO, dateRow), refs).split("{R}").join(String(row)),
    leave: (row, dateRow = 4, refs) => withWeeks(withDateRow(F_LEAVE, dateRow), refs).split("{R}").join(String(row)),
    covering: row => F_COVERING.split("{R}").join(String(row)),
    week: "=Dashboard!$B$3"
  };
  /* a formula cell "looks installed" when it carries our signature */
  const isOurs = (f, kind) => typeof f === "string" && (kind === "covering" ? f.includes("ON CALL") && f.includes("PTO!$B$1") : kind === "leave" ? f.includes(`= "L"`) && f.includes("XLOOKUP(wk,") : f.includes(`pick("PTO"`));

  /* Settings sheet values -> the coverage week columns, found by header: "Week Start Date" (Mondays) and "Coverage Week"
     (labels like 10/31-11/06). Returns { weeks: [{label, mon}], monCol, labelCol, first, last } (0-based in values) or null. */
  function findWeekColumns(values) {
    const v = values || [], isMon = x => /^week start date/i.test(xtrim(x)), isLab = x => /^coverage week/i.test(xtrim(x));
    let hr = -1, mc = -1, lc = -1;
    for (let i = 0; i < v.length && hr < 0; i++) { const j = v[i].findIndex(isMon); if (j >= 0) { hr = i; mc = j; lc = v[i].findIndex(isLab); } }
    if (hr < 0) return null;
    if (lc < 0) for (let i = 0; i < v.length && lc < 0; i++) { const j = v[i].findIndex(isLab); if (j >= 0) { if (i !== hr) return null; lc = j; } }
    if (lc < 0) return null;
    const weeks = []; let last = hr;
    for (let i = hr + 1; i < v.length; i++) {
      const mon = v[i][mc], label = xtrim(v[i][lc]);
      if (typeof mon === "number" && mon > 30000 && label) { weeks.push({ label, mon }); last = i; }
      else if (mon === "" && !label) { if (weeks.length) break; }
    }
    return weeks.length ? { weeks, monCol: mc, labelCol: lc, first: hr + 1, last } : null;
  }

  /* rough row height for wrapped text in the merged Covering cell */
  const rowHeightFor = (text, charsPerLine, min) => Math.max(min, Math.ceil(String(text || "").length / Math.max(10, charsPerLine)) * 16 + 8);

  /* ---- who's using the pane (the same model as the IVK Tracker) ----
     The people list lives in the workbook's add-in settings (cpUsers: [{ name, added }]), never on a sheet. This computer remembers,
     per workbook, who picked today and who has used it here before: { day: "2026-11-07", name: "Sam", used: ["Sam", "Ana"] }. */
  const txt = v => String(v == null ? "" : v).trim();
  const userKey = n => txt(n).toLowerCase();
  /* the name typed to join the list: usually a first name, a last initial when two people share one */
  const cleanName = s => txt(s).replace(/\s+/g, " ").slice(0, 30).trim();
  function userList(v) {
    const seen = new Set(), out = [];
    for (const u of Array.isArray(v) ? v : []) {
      const name = cleanName(u && typeof u === "object" ? u.name : u), k = userKey(name);
      if (!name || seen.has(k)) continue; seen.add(k); out.push({ name, added: txt(u && u.added) });
    }
    return out;
  }
  const addUser = (list, name, addedIso) => { const L = userList(list), n = cleanName(name); return !n || L.some(u => userKey(u.name) === userKey(n)) ? L : L.concat({ name: n, added: addedIso || "" }); };
  const removeUser = (list, name) => userList(list).filter(u => userKey(u.name) !== userKey(name));
  /* the picker's order: people who have used this computer on this workbook first (newest first), then everyone else A-Z */
  function pickOrder(users, here) {
    const H = (here || []).map(userKey), rank = u => { const i = H.indexOf(userKey(u.name)); return i < 0 ? Infinity : i; };
    return userList(users).map(u => Object.assign({}, u, { here: rank(u) !== Infinity }))
      .sort((a, b) => rank(a) - rank(b) || a.name.localeCompare(b.name, undefined, { sensitivity: "base" }));
  }
  /* a short key from the workbook's URL (or the id saved in it), so one workbook's pick never carries to another */
  function wbKeyOf(s) {
    let h = 0x811c9dc5; const t = String(s || "").trim().toLowerCase().replace(/[?#].*$/, "");
    for (let i = 0; i < t.length; i++) { h ^= t.charCodeAt(i); h = Math.imul(h, 0x01000193) >>> 0; }
    return t ? "w" + h.toString(36) : "";
  }
  function whoRec(json) { try { const o = JSON.parse(json || "{}"); return { day: txt(o.day), name: txt(o.name), used: Array.isArray(o.used) ? o.used.map(txt).filter(Boolean) : [] }; } catch (e) { return { day: "", name: "", used: [] }; } }
  const whoToday = (rec, dayIso) => rec && rec.day === dayIso ? rec.name : "";
  const whoPick = (rec, name, dayIso) => ({ day: dayIso, name, used: [name].concat(((rec && rec.used) || []).filter(n => userKey(n) !== userKey(name))).slice(0, 20) });

  /* ---- weekly on-call email (On-Call Guide: "Notifying Providers"; text from the Email Template sheet) ---- */
  const DAYNUM = { sun: 0, mon: 1, tue: 2, wed: 3, thu: 4, fri: 5, sat: 6 };
  /* "Mon,Fri" / "Tue, Thu" / "Mondays" -> [1, 5] */
  const parseDays = v => [...new Set((String(v == null ? "" : v).toLowerCase().match(/[a-z]+/g) || []).map(t => DAYNUM[t.slice(0, 3)]).filter(d => d !== undefined))];
  const TITLE = /^(dr|np|dnp|md|do|pa|pa-c|pmhnp|fnp|rn)\.?,?$/i;
  /* name without titles, lower case: "Dr. Irina  Filip" -> "irina filip" */
  const bareName = s => xtrim(s).split(" ").filter(w => !TITLE.test(w)).join(" ").toLowerCase();
  /* same full name, else the only one with that last name */
  function findPerson(list, name) {
    const b = bareName(name); if (!b) return null;
    const exact = list.find(x => bareName(x.name) === b); if (exact) return exact;
    const last = list.filter(x => sameLast(x.name, name));
    return last.length === 1 ? last[0] : null;
  }
  const NO_BUDDY = /^(n\/?a|none|tbd|pending|-+)?$/i;
  /* Provider Database sheet values (header row found by "Provider" + "Buddy") */
  function parseProviderDb(values) {
    const hi = (values || []).findIndex(r => r.some(v => /^provider$/i.test(xtrim(v))) && r.some(v => /^buddy$/i.test(xtrim(v))));
    if (hi < 0) return [];
    const h = values[hi].map(v => xtrim(v).toLowerCase()), col = re => h.findIndex(x => re.test(x));
    const c = { pool: col(/^call pool$/), clinic: col(/^clinics?$/), name: col(/^provider$/), off: col(/weekday.*off/), buddy: col(/^buddy$/), buddyDays: col(/buddy covers/), exempt: col(/exempt/) };
    const get = (r, k) => c[k] < 0 ? "" : r[c[k]];
    return values.slice(hi + 1).map(r => {
      const name = xtrim(get(r, "name")), buddy = xtrim(get(r, "buddy")), m = String(get(r, "pool")).match(/\d+/);
      return { name, num: m ? +m[0] : 0, clinic: xtrim(get(r, "clinic")), buddy: NO_BUDDY.test(buddy) ? "" : buddy,
        offDays: parseDays(get(r, "off")), buddyDays: parseDays(get(r, "buddyDays")), exempt: /^y/i.test(xtrim(get(r, "exempt"))) };
    }).filter(p => p.name && !/insert new rows/i.test(p.name));
  }

  /* Email Contacts table: Role | Name | Clinic | Call Pool | Email */
  const CONTACT_HEAD = ["Role", "Name", "Clinic", "Call Pool", "Email"];
  const roleKey = v => { const t = String(v == null ? "" : v).toLowerCase().replace(/[^a-z]/g, ""); return t === "pl" || t.startsWith("practicelead") ? "pl" : t.startsWith("provider") ? "provider" : t.startsWith("clinic") ? "clinic" : t; };
  const isEmail = v => /^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(xtrim(v));
  function parseContacts(values) {
    if (!values || !values.length) return [];
    const h = values[0].map(v => xtrim(v).toLowerCase()), col = n => h.indexOf(n.toLowerCase());
    const c = CONTACT_HEAD.map(col);
    return values.slice(1).map(r => {
      const v = i => c[i] < 0 ? "" : r[c[i]], pools = xtrim(v(3));
      return { role: roleKey(v(0)), name: xtrim(v(1)), clinics: xtrim(v(2)).split(/[,;]/).map(s => xtrim(s).toUpperCase()).filter(Boolean),
        pools: /all/i.test(pools) ? "all" : (pools.match(/\d+/g) || []).map(Number), email: xtrim(v(4)) };
    }).filter(x => x.role);
  }
  /* rows to add so every provider, clinic, Practice Lead and regional role has a line (existing rows are kept) */
  function contactSeed(db, ptoNames, existing) {
    const have = new Set((existing || []).flatMap(x => (x.role === "provider" ? [bareName(x.name)] : x.role === "clinic" || x.role === "pl" ? x.clinics : x.pools === "all" ? ["all"] : x.pools).map(k => x.role + "|" + k)));
    const out = [], add = (key, row) => { if (!have.has(key)) { have.add(key); out.push(row); } };
    const people = db.slice();
    (ptoNames || []).forEach(p => { if (!findPerson(people, p.name)) people.push({ name: p.name, num: p.num, clinic: "" }); });
    people.forEach(p => add("provider|" + bareName(p.name), ["Provider", p.name, p.clinic, p.num || "", ""]));
    const clinics = new Map(); db.forEach(p => { const k = p.clinic.toUpperCase(); if (k && !clinics.has(k)) clinics.set(k, p.num); });
    clinics.forEach((num, k) => add("clinic|" + k, ["Clinic", k + " clinic", k, num || "", ""]));
    clinics.forEach((num, k) => add("pl|" + k, ["Practice Lead", "", k, num || "", ""]));
    const pools = [...new Set(people.map(p => p.num).filter(Boolean))].sort((a, b) => a - b);
    ["RMD", "RVP", "RDNP"].forEach(r => { if ((existing || []).some(x => x.role === r.toLowerCase() && x.pools === "all")) return; pools.forEach(n => add(r.toLowerCase() + "|" + n, [r, "", "", n, ""])); });
    return out;
  }

  const DEFAULT_TEMPLATE = [
    "Hello,",
    "This message is to notify you that you are scheduled to be on call for the upcoming week, covering Saturday through Friday:",
    "The current PTO logged in Shifts for this period is as follows:",
    "***(Paste screen shot of filtered call pool and applicable PTO From SHIFTS)**",
    "Please note that any changes or urgent updates will be communicated directly to you. Blocks have also been added at the top of your schedule to reflect your on-call coverage. However, we ask that you regularly review Shifts throughout your on-call week to reference PTO, provider availability, and any out-of-office schedules. To clarify expectations: Messages or Tasks that come in over the weekend will be addressed on the following Monday by the covering provider. There is no expectation for routine weekend work as part of this on-call coverage. Please confirm receipt of this message at your earliest convenience."
  ];
  /* Email Template sheet values -> text lines, row by row */
  const templateLines = values => (values || []).map(r => r.map(xtrim).filter(Boolean).join(" ")).filter(Boolean);
  const listJoin = a => a.length < 2 ? a.join("") : a.slice(0, -1).join(", ") + " and " + a[a.length - 1];
  const OWN = { pto: "your PTO", half: "your ½ day PTO", callout: "your call out", leave: "your leave" };

  /* One email for one call pool and coverage week.
     o: { num, sat, onCall, rows: [{name, codes}] (codes = 7 cells Sat..Fri), db, contacts (null = no table), template (lines or null) } */
  function coverageEmail(o) {
    const sat = o.sat, wk = [2, 3, 4, 5, 6], db = o.db || [];
    const me = findPerson(db.filter(p => p.num === o.num), o.onCall) || findPerson(db, o.onCall);
    const mine = o.onCall ? findPerson(o.rows, o.onCall) : null;
    const myCodes = (mine ? mine.codes : []).map(typeOf);
    const others = o.rows.filter(r => r !== mine).map(r => {
      const t = (r.codes || []).map(typeOf), items = [];
      ["pto", "half", "callout", "leave"].forEach(k => {
        const idx = wk.filter(i => t[i] === k); if (!idx.length) return;
        const parts = []; let s = idx[0], p = idx[0];
        idx.slice(1).concat([null]).forEach(i => { if (i === p + 1) { p = i; return; } parts.push(s === p ? dayLabel(sat + s) : dayLabel(sat + s) + " to " + dayLabel(sat + p)); s = p = i; });
        items.push({ at: idx[0], text: TYPES[k].label + " " + parts.join(", ") });
      });
      return { name: xtrim(r.name), t, items: items.sort((a, b) => a.at - b.at).map(x => x.text) };
    }).filter(r => r.items.length);
    const covers = others.map(r => r.name + ": " + r.items.join("; "));

    const buddyRaw = me ? me.buddy : "", buddyP = buddyRaw ? findPerson(db, buddyRaw) : null, buddy = buddyP ? buddyP.name : buddyRaw;
    const offDays = me ? (me.buddyDays.length ? me.buddyDays : me.offDays) : [];
    const buddyDays = wk.map(i => {
      const reason = isOut(myCodes[i]) ? OWN[myCodes[i]] : offDays.includes(dow(sat + i)) ? "your day off" : "";
      return reason && others.some(r => isOut(r.t[i])) ? dayLabel(sat + i) + " (" + reason + ")" : "";
    }).filter(Boolean);
    const warnings = [];
    if (o.onCall && !me) warnings.push(xtrim(o.onCall) + " isn't in Provider Database, so buddy days and clinic aren't known.");
    const outMe = wk.filter(i => isOut(myCodes[i]));
    const meRuns = []; outMe.forEach(i => { const r = meRuns[meRuns.length - 1]; if (r && r.e === i - 1 && r.t === myCodes[i]) r.e = i; else meRuns.push({ s: i, e: i, t: myCodes[i] }); });
    if (outMe.length) warnings.push(xtrim(o.onCall) + " is on call but out " + listJoin(meRuns.map(r => dayLabel(sat + r.s) + (r.e > r.s ? " to " + dayLabel(sat + r.e) : "") + " (" + TYPES[r.t].label + ")")) + ". Check the Overrides tab.");
    if (buddyDays.length && !buddy) warnings.push("No buddy listed for " + xtrim(o.onCall) + ", who needs cover " + listJoin(buddyDays) + ".");
    const buddyLine = buddyDays.length && buddy ? "Your buddy, " + buddy + ", covers " + listJoin(buddyDays) + "." : "";

    /* recipients, per the On-Call Guide */
    const C = o.contacts, to = [], cc = [], missing = [];
    const mailOf = (role, label, pick) => { if (!C) return; const hit = C.filter(x => x.role === role && isEmail(x.email) && pick(x)); if (!hit.length) missing.push(label); return hit.map(x => x.email); };
    const person = name => { if (!C) return []; const pc = findPerson(C.filter(y => y.role === "provider"), name); if (!pc || !isEmail(pc.email)) { missing.push(xtrim(name)); return []; } return [pc.email]; };
    const clinicOf = name => { const p = findPerson(db, name); return p ? p.clinic.toUpperCase() : ""; };
    const clinic = (code, label) => code ? mailOf("clinic", label || code + " clinic email", x => x.clinics.includes(code)) : [];
    const push = (arr, list) => (list || []).forEach(e => { const k = e.toLowerCase(); if (!to.concat(cc).some(x => x.toLowerCase() === k)) arr.push(e); });
    if (o.onCall) push(to, person(o.onCall));
    if (buddy) push(cc, person(buddy));
    push(cc, clinic(me ? me.clinic.toUpperCase() : ""));
    others.forEach(r => {
      push(cc, person(r.name));
      const k = clinicOf(r.name);
      if (!k) { if (C) missing.push("clinic for " + r.name + " (not in Provider Database)"); return; }
      push(cc, mailOf("pl", "Practice Lead for " + k, x => x.clinics.includes(k)));
      push(cc, clinic(k));
    });
    ["rmd", "rvp", "rdnp"].forEach(r => push(cc, mailOf(r, r.toUpperCase() + " for Call Pool " + o.num, x => x.pools === "all" || x.pools.includes(o.num))));

    /* body: the Email Template text, with the coverage list where the screenshot used to go */
    const lines = o.template && o.template.length ? o.template : DEFAULT_TEMPLATE, blocks = [];
    const covBlock = () => { blocks.push(covers.length ? { list: covers } : { p: "No PTO or leave is logged for Call Pool " + o.num + " this week." }); if (buddyLine) blocks.push({ p: buddyLine }); };
    let placed = false;
    lines.forEach(l => {
      if (/^please copy|paste special|keep text only/i.test(l)) return;
      if (/screen ?shot/i.test(l)) { if (!placed) covBlock(); placed = true; return; }
      if (/saturday through friday/i.test(l)) { blocks.push({ p: l.replace(/:?\s*$/, ": ") + dayLabel(sat) + " to " + dayLabel(sat + 6) + "." }); return; }
      blocks.push({ p: l });
      if (!placed && /as follows:?\s*$/i.test(l)) { covBlock(); placed = true; }
    });
    if (!placed) { const last = blocks.pop(); covBlock(); if (last) blocks.push(last); }
    const text = blocks.map(b => b.list ? b.list.map(x => "• " + x).join("\n") : b.p).join("\n\n");
    const h = s => String(s).replace(/[&<>"]/g, ch => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;" }[ch]));
    const html = `<div style="font-family:Calibri,Arial,sans-serif;font-size:11pt">` + blocks.map(b => b.list ? `<ul>${b.list.map(x => `<li>${h(x)}</li>`).join("")}</ul>` : `<p>${h(b.p)}</p>`).join("") + `</div>`;
    return { to, cc, missing: [...new Set(missing)], warnings, covers, buddyLine, subject: "On-call coverage: Call Pool " + o.num + ", " + dayLabel(sat) + " to " + dayLabel(sat + 6), text, html };
  }
  /* Outlook draft link. client "web" = Outlook on the web, "app" = mailto (Outlook desktop) */
  function draftUrl(m, client) {
    const q = (k, v) => v ? k + "=" + encodeURIComponent(v) : "";
    if (client === "app") return "mailto:" + m.to.join(";") + "?" + [q("cc", m.cc.join(";")), q("subject", m.subject), q("body", m.text)].filter(Boolean).join("&");
    return "https://outlook.office.com/mail/deeplink/compose?" + [q("to", m.to.join(",")), q("cc", m.cc.join(",")), q("subject", m.subject), q("body", m.text)].filter(Boolean).join("&");
  }
  /* Dashboard "Email Sent" value, like "Yes 10.22.26" */
  const sentText = d => "Yes " + (d.getMonth() + 1) + "." + d.getDate() + "." + String(d.getFullYear()).slice(2);

  /* ---- coverage limits (Setup; saved in the workbook's add-in settings as cpLimits) ----
     pools[num] = { on, max }: flag a weekday when more than max providers in that pool are out.
     cover: flag a weekday when one provider covers more than this many people. */
  const DEFAULT_MAX = 2, DEFAULT_COVER = 2;
  function limitsOf(raw) {
    const r = raw && typeof raw === "object" ? raw : {}, pools = {};
    Object.keys(r.pools || {}).forEach(k => { const p = r.pools[k] || {}; pools[k] = { on: p.on !== false, max: Math.max(0, Math.round(+p.max)) || 0 }; });
    const cover = Math.round(+r.cover);
    return { cover: cover >= 1 ? cover : DEFAULT_COVER, pools };
  }
  const poolLimit = (L, num) => (L.pools[num] ? L.pools[num] : { on: true, max: DEFAULT_MAX });

  /* who covers one pool on one weekday. onCall: name; out: provider rows out that day; me: on-call's Provider Database row.
     The on-call provider covers everyone out. On their own day out or day off the buddy covers, including the on-call provider. */
  function coverFor(onCall, out, me, db, serial) {
    const ocOut = out.find(p => sameLast(p.name, onCall)), off = me && (me.buddyDays.length ? me.buddyDays : me.offDays).includes(dow(serial));
    if (!onCall) return { by: "", covered: out.map(p => p.name), reason: "no one on call" };
    if (!ocOut && !off) return { by: xtrim(onCall), covered: out.map(p => p.name), reason: "" };
    const raw = me ? me.buddy : "", bp = raw ? findPerson(db, raw) : null, buddy = bp ? bp.name : raw;
    const reason = ocOut ? xtrim(onCall) + " is out" : xtrim(onCall) + "'s day off";
    const bOut = buddy ? out.find(p => sameLast(p.name, buddy)) : null;
    const covered = out.filter(p => !(buddy && sameLast(p.name, buddy))).map(p => p.name);
    if (ocOut && !covered.some(n => sameLast(n, onCall))) covered.push(ocOut.name);
    if (!buddy || bOut) return { by: "", covered: covered.concat(bOut ? [bOut.name] : []), reason: reason + (buddy ? " and buddy " + buddy + " is out" : " and no buddy is listed"), noCover: covered.length > 0 || !!bOut };
    return { by: buddy, covered, reason, buddy: true };
  }

  /* Flags for weekdays from..to. o: { sections, from, to, codeAt(row, serial), onCallAt(serial, num), db, limits, rank(row, serial) }
     rank: lower = asked first (submitted time); used to say which requests push a pool over its limit. */
  function coverageFlags(o) {
    const L = limitsOf(o.limits), db = o.db || [], out = { conflict: [], over: [], support: [], nocover: [] };
    for (let s = o.from; s <= o.to; s++) {
      if (!isWeekday(s)) continue;
      o.sections.forEach(sec => {
        const provs = sec.rows.filter(r => !r.placeholder);
        const off = provs.map(p => ({ ...p, type: typeOf(o.codeAt(p.row, s)) })).filter(p => isOut(p.type));
        const onCall = xtrim(o.onCallAt(s, sec.num) || ""), base = { pool: sec.pool, num: sec.num, serial: s };
        const ocOut = onCall ? off.find(p => sameLast(p.name, onCall)) : null;
        if (ocOut) out.conflict.push({ ...base, name: ocOut.name, row: ocOut.row, type: ocOut.type, key: ocOut.name + "|" + ocOut.type });
        const lim = poolLimit(L, sec.num);
        if (lim.on && off.length > lim.max) {
          const order = off.slice().sort((a, b) => (o.rank ? o.rank(a.row, s) : 0) - (o.rank ? o.rank(b.row, s) : 0) || a.row - b.row);
          const extra = order.slice(lim.max);
          out.over.push({ ...base, count: off.length, max: lim.max, names: off.map(p => p.name), extra: extra.map(p => p.name), extraRows: extra.map(p => p.row), key: off.map(p => p.name).join("|") + "#" + extra.map(p => p.name).join("|") });
        }
        if (!off.length) return;
        const me = onCall ? findPerson(db.filter(p => p.num === sec.num), onCall) || findPerson(db, onCall) : null;
        const c = coverFor(onCall, off, me, db, s);
        if (c.noCover) out.nocover.push({ ...base, reason: c.reason, covered: c.covered, key: c.reason + "|" + c.covered.join("|") });
        else if (c.by && c.covered.length > L.cover) out.support.push({ ...base, by: c.by, covered: c.covered, max: L.cover, key: c.by + "|" + c.covered.join("|") });
      });
    }
    return out;
  }
  /* joins flags for the same pool and key on back-to-back weekdays: [{...first, start, end, text}] */
  function groupFlags(list) {
    const out = [];
    list.slice().sort((a, b) => a.num - b.num || String(a.key).localeCompare(String(b.key)) || a.serial - b.serial).forEach(f => {
      const g = out[out.length - 1], gap = g ? f.serial - g.end : 0;
      if (g && g.num === f.num && g.key === f.key && gap > 0 && [...Array(gap - 1)].every((_, i) => !isWeekday(g.end + 1 + i))) { g.end = f.serial; g.days++; return; }
      out.push({ ...f, start: f.serial, end: f.serial, days: 1 });
    });
    return out.map(g => ({ ...g, when: g.start === g.end ? dayLabel(g.start) : dayLabel(g.start) + " to " + dayLabel(g.end) })).sort((a, b) => a.start - b.start || a.num - b.num);
  }
  /* one plain sentence per grouped flag */
  function flagText(kind, g, withPool = true) {
    const t = flagLine(kind, g); return withPool ? g.pool + ": " + t : t.charAt(0).toUpperCase() + t.slice(1);
  }
  function flagLine(kind, g) {
    if (kind === "conflict") return `${g.name} is on call but out (${TYPES[g.type].label}) ${g.when}. Pick a cover on the Overrides tab.`;
    if (kind === "over") return `${g.count} out ${g.when} (limit ${g.max}): ${g.names.join(", ")}. Over the limit: ${g.extra.join(", ")}.`;
    if (kind === "support") return `${g.by} would cover ${g.covered.length} people ${g.when} (${g.covered.join(", ")}). Organize additional support.`;
    return `no one covering ${g.when}: ${g.reason}. Out: ${g.covered.join(", ")}.`;
  }

  /* ---- HR time-off export (CSV) ---- */
  function parseCsv(text) {
    const s = String(text || "").replace(/^﻿/, ""), rows = []; let row = [], f = "", q = false;
    for (let i = 0; i < s.length; i++) {
      const c = s[i];
      if (q) { if (c === '"') { if (s[i + 1] === '"') { f += '"'; i++; } else q = false; } else f += c; }
      else if (c === '"') q = true;
      else if (c === ",") { row.push(f); f = ""; }
      else if (c === "\n" || c === "\r") { if (c === "\r" && s[i + 1] === "\n") i++; row.push(f); rows.push(row); row = []; f = ""; }
      else f += c;
    }
    if (f !== "" || row.length) { row.push(f); rows.push(row); }
    return rows.filter(r => r.some(v => xtrim(v)));
  }
  const EXPORT_COLS = { name: /^(clinician|employee|employee name|name|full name|provider)$/, email: /^(work )?e-?mail$/, start: /start date$/, end: /end date$/,
    hours: /^(request )?hours$/, status: /status/, submitted: /^submitted/, label: /^request$/ };
  /* "2026-03-16", "3/16/2026" or an Excel serial -> serial */
  function toSerial(v) {
    const t = xtrim(v); let m;
    if ((m = t.match(/^(\d{4})-(\d{1,2})-(\d{1,2})/))) return utcToSerial(Date.UTC(+m[1], +m[2] - 1, +m[3]));
    if ((m = t.match(/^(\d{1,2})\/(\d{1,2})\/(\d{2,4})$/))) return utcToSerial(Date.UTC(+m[3] < 100 ? 2000 + +m[3] : +m[3], +m[1] - 1, +m[2]));
    if (/^\d{5}(\.\d+)?$/.test(t)) return Math.floor(+t);
    return NaN;
  }
  const statusOf = v => { const t = xtrim(v).toLowerCase(); return /^approv/.test(t) ? "approved" : /cancel|denied|declin|reject|withdrawn/.test(t) ? "canceled" : /pend|request|await/.test(t) ? "pending" : t || "approved"; };
  /* CSV text -> { requests, error }. Each request: { id, name, email, start, end, hours, status, submitted (ms or 0), label } */
  function readExport(text) {
    const rows = parseCsv(text); if (rows.length < 2) return { requests: [], error: "The file has no rows." };
    const h = rows[0].map(v => xtrim(v).toLowerCase()), col = {};
    Object.keys(EXPORT_COLS).forEach(k => { col[k] = h.findIndex(x => EXPORT_COLS[k].test(x)); });
    const need = ["name", "start", "end"].filter(k => col[k] < 0);
    if (need.length) return { requests: [], error: "Couldn't find the " + need.map(k => ({ name: "Clinician", start: "PTO start date", end: "PTO end date" }[k])).join(", ") + " column. Use the time-off export with one row per request." };
    const get = (r, k) => col[k] < 0 ? "" : r[col[k]];
    const requests = rows.slice(1).map((r, i) => {
      const start = toSerial(get(r, "start")), end = toSerial(get(r, "end") || get(r, "start")), sub = Date.parse(xtrim(get(r, "submitted")));
      return { id: i + 1, name: xtrim(get(r, "name")), email: xtrim(get(r, "email")).toLowerCase(), start, end: end >= start ? end : start,
        hours: parseFloat(get(r, "hours")), status: statusOf(get(r, "status")), submitted: isNaN(sub) ? 0 : sub, label: xtrim(get(r, "label")) };
    }).filter(q => q.name && isFinite(q.start));
    return { requests, error: requests.length ? "" : "No requests with a name and dates." };
  }
  /* whole days or half days: hours spread over the request's weekdays; under halfBelow hours a day = ½ day PTO */
  const HALF_BELOW = 6;
  function requestType(q, halfBelow = HALF_BELOW) {
    if (!isFinite(q.hours) || q.hours <= 0) return "pto";
    let n = 0; for (let s = q.start; s <= q.end; s++) if (isWeekday(s)) n++;
    return q.hours / (n || q.end - q.start + 1) < halfBelow ? "half" : "pto";
  }
  /* export name -> PTO tab provider rows. Same name (titles ignored), else same last name with a matching first name (Matt / Matthew, A. / Ada), else the
     Email Contacts row with that email. Never matches on last name alone (RNs and other staff share last names). */
  function matchProviders(provs, q, contacts) {
    const b = bareName(q.name), first = (b.split(" ")[0] || "").replace(/\./g, "");
    const firstOk = p => { const f = (bareName(p.name).split(" ")[0] || "").replace(/\./g, ""); return !!f && !!first && (f.startsWith(first) || first.startsWith(f)); };
    let hit = provs.filter(p => bareName(p.name) === b);
    if (!hit.length) hit = provs.filter(p => sameLast(p.name, q.name) && firstOk(p));
    if (!hit.length && q.email && contacts) {
      const c = contacts.find(x => x.role === "provider" && x.email.toLowerCase() === q.email);
      if (c) hit = provs.filter(p => bareName(p.name) === bareName(c.name));
    }
    return hit;
  }
  /* What the export changes on the PTO tab.
     o: { requests, provs, contacts, codeAt(row, serial), minDate, maxDate, halfBelow }
     Approved: writes P or 1/2 Day P on weekdays. Canceled: clears P / 1/2 Day P on days no approved request covers.
     Never touches holidays (H), days off (O, OFF), leave (L) or call outs (C). */
  function planImport(o) {
    const want = new Map(), cancel = new Map(), unmatched = new Map(), matched = [], pending = [];
    let outOfRange = 0;
    const put = (m, row, s, v) => { if (!m.has(row)) m.set(row, new Map()); m.get(row).set(s, v); };
    o.requests.forEach(q => {
      if (q.status !== "approved" && q.status !== "canceled") { pending.push(q); return; }
      const hit = matchProviders(o.provs, q, o.contacts);
      if (!hit.length) { const k = bareName(q.name), u = unmatched.get(k) || { name: q.name, email: q.email, count: 0 }; u.count++; unmatched.set(k, u); return; }
      const type = requestType(q, o.halfBelow);
      matched.push({ ...q, type, rows: hit.map(p => p.row), provider: hit[0].name });
      for (let s = q.start; s <= q.end; s++) {
        if (!isWeekday(s)) continue;
        if (s < o.minDate || s > o.maxDate) { outOfRange++; continue; }
        hit.forEach(p => {
          if (q.status === "canceled") { put(cancel, p.row, s, q); return; }
          const cur = want.get(p.row) && want.get(p.row).get(s);
          if (!cur || (cur.type === "half" && type === "pto") || (cur.type === type && q.submitted < cur.q.submitted)) put(want, p.row, s, { type, q });
        });
      }
    });
    const byRow = new Map(o.provs.map(p => [p.row, p])), changes = [], kept = [];
    want.forEach((days, row) => days.forEach((w, s) => {
      const cur = o.codeAt(row, s), t = typeOf(cur), code = TYPES[w.type].code;
      if (t === "holiday" || t === "other" || t === "leave" || t === "callout") { kept.push({ row, serial: s, name: byRow.get(row).name, value: xtrim(cur) }); return; }
      if (norm(cur) !== norm(code)) changes.push({ row, serial: s, from: cur, to: code, name: byRow.get(row).name, pool: byRow.get(row).pool, req: w.q.id });
    }));
    cancel.forEach((days, row) => days.forEach((q, s) => {
      if (want.get(row) && want.get(row).has(s)) return;
      const cur = o.codeAt(row, s), t = typeOf(cur);
      if (t === "pto" || t === "half") changes.push({ row, serial: s, from: cur, to: "", name: byRow.get(row).name, pool: byRow.get(row).pool, req: q.id });
    }));
    changes.sort((a, b) => a.row - b.row || a.serial - b.serial);
    /* submitted time of the approved request behind each day (for "who pushed the pool over") */
    const reqAt = new Map(); want.forEach((days, row) => days.forEach((w, s) => reqAt.set(row + "|" + s, w.q)));
    const rank = (row, s) => { const q = reqAt.get(row + "|" + s); return q ? q.submitted || 1 : 0; };
    return { changes, kept, matched, pending, outOfRange, unmatched: [...unmatched.values()].sort((a, b) => a.name.localeCompare(b.name)), reqAt, rank,
      marks: changes.filter(c => c.to).length, clears: changes.filter(c => !c.to).length };
  }
  /* { from, to, values } from one PTO read -> codeAt(row, serial), rows 1-based */
  const blockReader = b => (row, s) => (!b || s < b.from || s > b.to || !b.values[row - 1]) ? "" : b.values[row - 1][s - b.from];
  /* changes on one row grouped into runs of back-to-back days, for writing: [{row, start, values}] */
  function changeRuns(changes) {
    const out = [];
    changes.forEach(c => { const g = out[out.length - 1]; if (g && g.row === c.row && g.start + g.values.length === c.serial) g.values.push(c.to); else out.push({ row: c.row, start: c.serial, values: [c.to] }); });
    return out;
  }

  const CP = { DAY, DOW, mdy, serialToISO, isoToSerial, dow, isWeekday, md, dayLabel, localSerial, satOfMonday, satOnOrBefore, TYPES, typeOf, isOut, norm, xtrim, lastName, sameLast,
    isPoolHead, parseSections, providers, runs, weekStatus, coveringText, planWrite, timeOffRuns, onCallWeeks, weekForSerial, FORMULAS, TABLE_REFS, findWeekColumns, isOurs, rowHeightFor,
    parseDays, bareName, findPerson, parseProviderDb, CONTACT_HEAD, parseContacts, contactSeed, DEFAULT_TEMPLATE, templateLines, coverageEmail, draftUrl, sentText, isEmail,
    DEFAULT_MAX, DEFAULT_COVER, limitsOf, poolLimit, coverFor, coverageFlags, groupFlags, flagText,
    parseCsv, toSerial, readExport, HALF_BELOW, requestType, matchProviders, planImport, changeRuns, blockReader,
    userKey, cleanName, userList, addUser, removeUser, pickOrder, wbKeyOf, whoRec, whoToday, whoPick };
  if (typeof module === "object" && module.exports) module.exports = CP; else root.CP = CP;
})(typeof window !== "undefined" ? window : globalThis);

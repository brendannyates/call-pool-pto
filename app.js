/* Call Pool PTO: task pane UI. Five tabs: This week (who's out per call pool, on-call conflicts, coverage flags, send to Dashboard),
   Log (write codes into the PTO grid), Import (the HR time-off CSV export), Email (the weekly on-call email per pool, as an Outlook draft)
   and Setup (checks, coverage limits, install formulas, email contacts, copy formulas). */
(function () {
  "use strict";
  const $ = (s, el = document) => el.querySelector(s);
  const esc = s => String(s == null ? "" : s).replace(/[&<>"']/g, c => ({ "&": "&amp;", "<": "&lt;", ">": "&gt;", '"': "&quot;", "'": "&#39;" }[c]));
  const S = { view: "week", model: null, weekIdx: -1, weekRows: null, form: { row: "", type: "pto", from: "", to: "", weekdays: true }, preview: null, runs: null, pw: null, busy: false, error: "" };
  window.APP = S;

  /* ---- helpers ---- */
  let toastT;
  function toast(text) { const t = $("#toast"); t.textContent = text; t.classList.add("on"); clearTimeout(toastT); toastT = setTimeout(() => t.classList.remove("on"), 3800); }
  const time12 = d => d.toLocaleTimeString("en-US", { hour: "numeric", minute: "2-digit" });
  const todaySerial = () => CP.localSerial(new Date());
  const weekOf = i => S.model.weeks[i];
  const satOf = w => CP.satOfMonday(w.mon);
  const weekText = w => `${CP.dayLabel(satOf(w))} to ${CP.dayLabel(satOf(w) + 6)}`;
  const provList = () => CP.providers(S.model.sections);
  const provByRow = row => provList().find(p => p.row === +row);
  const chip = (type, label) => `<span class="chip ${type}">${esc(label)}</span>`;

  /* ---- coverage limits and flags ---- */
  const LIMITS_KEY = "cpLimits";
  const limits = () => { try { return CP.limitsOf(Office.context.document.settings.get(LIMITS_KEY)); } catch (e) { return CP.limitsOf(null); } };
  /* on call for a pool on a day: Dashboard column C for the Dashboard week (overrides included), else Tbl_Yr_Assignments */
  function onCallAt(s, num) {
    const m = S.model, w = CP.weekForSerial(m.weeks, s); if (!w) return "";
    const dr = m.dash && w.label === m.dash.week ? m.dash.rows.find(r => r.num === num) : null;
    return (dr && dr.onCall) || (m.assign[w.label] || [])[num - 1] || "";
  }
  const flagsFor = (from, to, codeAt, rank) => CP.coverageFlags({ sections: S.model.sections, from, to, codeAt, onCallAt, db: S.model.db, limits: limits(), rank });
  const FLAG_HEAD = { conflict: "On call but out", over: "Over the pool limit", support: "Additional support needed", nocover: "No one covering" };
  /* grouped flags of the given kinds, optionally one pool / only some days */
  const flagList = (fl, kinds, num, days) => kinds.flatMap(k => CP.groupFlags(fl[k].filter(f => (num == null || f.num === num) && (!days || days.has(f.serial)))).map(g => ({ kind: k, g })));
  const flagHtml = (x, withPool) => `<div class="conflict flag-${x.kind}"><b>${FLAG_HEAD[x.kind]}:</b> ${esc(CP.flagText(x.kind, x.g, withPool))}</div>`;
  /* "Mon 4/6 to Wed 4/8, Fri 4/10" for weekday serials */
  function dayList(serials) {
    const s = [...new Set(serials)].sort((a, b) => a - b), out = [];
    s.forEach(d => { const g = out[out.length - 1]; if (g && [...Array(d - g.e - 1)].every((_, i) => !CP.isWeekday(g.e + 1 + i))) g.e = d; else out.push({ s: d, e: d }); });
    return out.map(g => g.s === g.e ? CP.dayLabel(g.s) : CP.dayLabel(g.s) + " to " + CP.dayLabel(g.e)).join(", ");
  }

  /* password prompt (blurs the pane). Resolves to the password or null. Never stored beyond this pane session. */
  function askPassword(sheets, errText) {
    return new Promise(resolve => {
      const box = document.createElement("div"); box.className = "scrim";
      box.innerHTML = `<div class="modal" role="dialog" aria-modal="true" aria-labelledby="pwh"><h3 id="pwh">Unlock to save</h3>
        <p>${esc(sheets.join(" and "))} ${sheets.length > 1 ? "are" : "is"} protected. Type the sheet password. The add-in unlocks, saves, then locks again with the same settings. The password isn't saved or sent anywhere.</p>
        <input type="password" id="pwi" autocomplete="off" aria-label="Sheet password">
        <label class="check"><input type="checkbox" id="pwr"> Remember until I close this pane</label>
        ${errText ? `<div class="err">${esc(errText)}</div>` : ""}
        <div class="act"><button class="btn" data-x="cancel">Cancel</button><button class="btn primary" data-x="ok">Unlock and save</button></div></div>`;
      document.body.appendChild(box);
      const input = $("#pwi", box); setTimeout(() => input.focus(), 30);
      const done = v => { box.remove(); resolve(v); };
      box.addEventListener("click", e => { const x = e.target.closest("[data-x]"); if (!x) return; if (x.dataset.x === "cancel") done(null); else { if ($("#pwr", box).checked) S.remember = true; done(input.value); } });
      box.addEventListener("keydown", e => { if (e.key === "Escape") done(null); if (e.key === "Enter") { if ($("#pwr", box).checked) S.remember = true; done(input.value); } });
    });
  }
  /* runs a write; asks for the password when a sheet is protected, retries once per wrong password */
  async function guarded(fn) {
    let pw = S.pw, err = "", sheets = ["The sheet"];
    for (let i = 0; i < 4; i++) {
      try { const out = await fn(pw); if (S.remember && pw) S.pw = pw; return { ok: true, out }; }
      catch (e) {
        if (e instanceof XL.NeedPassword || e instanceof XL.BadPassword) {
          if (e.sheets) sheets = e.sheets;
          if (e instanceof XL.BadPassword) { S.pw = null; err = "That password didn't unlock the sheet. Try again."; }
          pw = await askPassword(sheets, err);
          if (pw == null) return { ok: false, cancelled: true };
          continue;
        }
        throw e;
      }
    }
    return { ok: false };
  }

  /* ---- data ---- */
  async function load(keepWeek) {
    S.error = "";
    try {
      S.model = await XL.readModel();
      const m = S.model;
      if (!keepWeek || S.weekIdx < 0) {
        let i = m.dash ? m.weeks.findIndex(w => w.label === m.dash.week) : -1;
        if (i < 0) { const w = CP.weekForSerial(m.weeks, todaySerial()); i = w ? m.weeks.indexOf(w) : 0; }
        S.weekIdx = i;
      }
      await loadWeek();
    } catch (e) { S.error = e.message || String(e); }
    render();
  }
  async function loadWeek() {
    const w = weekOf(S.weekIdx); S.weekRows = w ? await XL.readWeek(S.model, satOf(w)) : null;
  }
  function weekData() {
    const m = S.model, w = weekOf(S.weekIdx); if (!w || !S.weekRows) return null;
    const sat = satOf(w), onCall = m.assign[w.label] || [];
    return m.sections.map(s => {
      const out = [], entries = [];
      s.rows.forEach(p => {
        const st = CP.weekStatus(S.weekRows[p.row - 1] || [], sat);
        entries.push({ name: p.name, pto: st.pto, leave: st.leave });
        if (st.items.length) out.push({ ...p, items: st.items });
      });
      const dr = m.dash && w.label === m.dash.week ? m.dash.rows.find(r => r.num === s.num) : null;
      const oc = (dr && dr.onCall) || onCall[s.num - 1] || "";
      const conflict = out.find(p => CP.sameLast(p.name, oc));
      return { ...s, onCall: oc, out, conflict, covering: CP.coveringText(entries, oc) };
    });
  }

  /* ---- views ---- */
  function render() {
    const app = $("#app");
    if (S.error && !S.model) { app.innerHTML = `${frame()}<main><div class="msg bad">${esc(S.error)}</div><div class="act" style="margin-top:12px"><button class="btn" data-a="reload">Try again</button></div></main>`; return; }
    if (!S.model) { app.innerHTML = `<div class="landing"><h2>Call Pool PTO</h2><p class="muted">Loading…</p></div>`; return; }
    const body = S.view === "log" ? viewLog() : S.view === "setup" ? viewSetup() : S.view === "email" ? viewEmail() : S.view === "import" ? viewImport() : viewWeek();
    app.innerHTML = frame() + `<main class="stack">${S.error ? `<div class="msg bad">${esc(S.error)}</div>` : ""}${body}</main>`;
    if (S.view === "log") bindLog();
  }
  function frame() {
    const tab = (v, t) => `<button data-view="${v}" ${S.view === v ? 'aria-current="page"' : ""}>${t}</button>`;
    return `<header class="top"><div class="brand">Call Pool PTO <small>${S.model && S.model.dash && S.model.dash.week ? "Dashboard week " + esc(S.model.dash.week) : ""}</small></div><nav class="tabs">${tab("week", "This week")}${tab("log", "Log")}${tab("import", "Import")}${tab("email", "Email")}${tab("setup", "Setup")}</nav></header>`;
  }

  function viewWeek() {
    const m = S.model, w = weekOf(S.weekIdx);
    if (!m.weeks.length) return `<div class="msg warn">Couldn't read the coverage weeks. The Settings sheet needs a <b>Week Start Date</b> column and a <b>Coverage Week</b> column with headers in the same row.</div>`;
    const data = weekData();
    let html = weekBar();
    if (!data) return html + `<div class="msg warn">The PTO sheet has no dates for this week yet.</div>`;
    if (!m.installed.dash || !m.installed.pto) html += `<div class="msg warn"><b>Dashboard › Covering isn't linked yet.</b> Send to Dashboard installs live formulas, so Covering fills itself from the PTO tab every week.<div class="act"><button class="btn primary" data-a="install">Send to Dashboard</button></div></div>`;
    const total = data.reduce((n, s) => n + s.out.length, 0), conflicts = data.filter(s => s.conflict);
    if (conflicts.length) html += `<div class="msg bad"><b>${conflicts.length} on-call conflict${conflicts.length > 1 ? "s" : ""}.</b> ${conflicts.map(s => esc(s.pool)).join(", ")}: the provider on call is also out. Add an override on the Overrides tab.</div>`;
    const sat = satOf(w), fl = flagsFor(sat, sat + 6, (row, s) => (S.weekRows[row - 1] || [])[s - sat]);
    const need = ["nocover", "support", "over"].map(k => { const p = [...new Set(fl[k].map(f => f.pool))]; return p.length ? `<div><b>${FLAG_HEAD[k]}:</b> ${esc(p.join(", "))}</div>` : ""; }).filter(Boolean);
    if (need.length) html += `<div class="msg warn">${need.join("")}</div>`;
    html += `<p class="small muted" style="margin:10px 2px 0">${total ? `${total} provider${total > 1 ? "s" : ""} out this week.` : "No one is out this week."} Holidays and regular days off aren't listed.</p>`;
    html += data.map(s => `<section class="card pool"><div class="ph"><h2>${esc(s.pool)}</h2><span class="count" title="Out">${s.out.length}</span></div>
      <div class="oncall">On call: <b>${esc(s.onCall || "—")}</b></div>
      ${s.out.length ? `<ul>${s.out.map(p => `<li><span class="nm">${esc(p.name)}</span><span class="chips">${[...new Set(p.items.map(i => i.type))].map(t => chip(t, CP.TYPES[t].label)).join("")}</span>
        <span class="dt">${p.items.map(i => esc((i.type === "leave" ? "Leave " : i.label + " ") + i.dates)).join(" · ")}</span></li>`).join("")}</ul>` : `<p class="none">No one out</p>`}
      ${s.conflict ? `<div class="conflict"><b>On call but out:</b> ${esc(s.conflict.name)} (${esc(s.conflict.items.map(i => i.label + " " + i.dates).join("; "))}). Pick a cover on the Overrides tab.</div>` : ""}
      ${flagList(fl, ["nocover", "support", "over"], s.num).map(x => flagHtml(x, false)).join("")}
    </section>`).join("");
    if (m.installed.dash && m.installed.pto) html += `<div class="msg ok">Dashboard › Covering is live: it reads the PTO tab for the Dashboard week (${esc(m.dash ? m.dash.week : "")}).<div class="act"><button class="btn" data-a="fit">Resize Dashboard rows</button><button class="btn quiet" data-a="gotoDash">Open Dashboard</button></div></div>`;
    return html;
  }

  function weekBar() {
    const m = S.model, w = weekOf(S.weekIdx), isDash = m.dash && w && w.label === m.dash.week;
    const opts = m.weeks.map((x, i) => `<option value="${i}" ${i === S.weekIdx ? "selected" : ""}>${esc(x.label)}</option>`).join("");
    return `<div><div class="weekbar"><button class="arrow" data-a="prev" aria-label="Previous week" ${S.weekIdx <= 0 ? "disabled" : ""}>‹</button>
      <select id="wk" aria-label="Coverage week">${opts}</select>
      <button class="arrow" data-a="next" aria-label="Next week" ${S.weekIdx >= m.weeks.length - 1 ? "disabled" : ""}>›</button></div>
      <div class="weeksub">${w ? esc(weekText(w)) : ""}${isDash ? '<span class="tag">Dashboard week</span>' : ""}</div></div>`;
  }

  /* ---- weekly on-call email (one per call pool; the user reviews and sends it in Outlook) ---- */
  const mailClient = () => { try { return localStorage.getItem("cpMailClient") || "web"; } catch (e) { return "web"; } };
  function emails() {
    const m = S.model, w = weekOf(S.weekIdx), data = weekData(); if (!data) return null;
    return data.map(s => {
      const rows = s.rows.filter(r => !r.placeholder).map(r => ({ name: r.name, codes: S.weekRows[r.row - 1] || [] }));
      const dr = m.dash && w.label === m.dash.week ? m.dash.rows.find(r => r.num === s.num) : null;
      return { pool: s.pool, num: s.num, onCall: s.onCall, dashRow: dr, mail: s.onCall ? CP.coverageEmail({ num: s.num, sat: satOf(w), onCall: s.onCall, rows, db: m.db, contacts: m.contacts, template: m.template }) : null };
    });
  }
  function viewEmail() {
    const m = S.model, w = weekOf(S.weekIdx);
    let html = weekBar();
    const list = emails(); S.mails = list;
    if (!list) return html + `<div class="msg warn">The PTO sheet has no dates for this week yet.</div>`;
    const isDash = m.dash && w.label === m.dash.week;
    if (!m.contacts) html += `<div class="msg warn"><b>No email addresses yet.</b> Create the Email Contacts sheet, then fill in provider, clinic, Practice Lead and RMD / RVP / RDNP emails. Until then drafts open without addresses.<div class="act"><button class="btn primary" data-a="contacts">Create Email Contacts</button></div></div>`;
    if (!m.db.length) html += `<div class="msg warn">Couldn't read the <b>Provider Database</b> sheet, so buddy days and clinics are missing.</div>`;
    html += `<p class="small muted" style="margin:10px 2px 0">One email per call pool, sent Thursday afternoon before the week starts. Text comes from the ${m.template ? "Email Template sheet" : "built-in template (no Email Template sheet found)"}, with the PTO list in place of the screenshot.${isDash ? "" : " Mark sent is only for the Dashboard week."}</p>`;
    html += list.map((e, i) => {
      const x = e.mail, sent = e.dashRow && e.dashRow.sent;
      if (!x) return `<section class="card pool mail"><div class="ph"><h2>${esc(e.pool)}</h2></div><p class="none">No one on call this week.</p></section>`;
      const warn = x.warnings.concat(x.missing.length ? ["No email for: " + x.missing.join(", ") + "."] : []);
      return `<section class="card pool mail"><div class="ph"><h2>${esc(e.pool)}</h2>${sent ? `<span class="tag">${esc(sent)}</span>` : isDash ? '<span class="count">Not sent</span>' : ""}</div>
        <div class="oncall">To: <b>${esc(e.onCall)}</b>${x.cc.length ? ` · CC ${x.cc.length}` : ""}</div>
        ${x.covers.length ? `<ul>${x.covers.map(c => `<li><span class="cv">${esc(c)}</span></li>`).join("")}</ul>` : `<p class="none">No one out</p>`}
        ${x.buddyLine ? `<p class="small" style="margin:8px 0 0">${esc(x.buddyLine)}</p>` : ""}
        ${warn.length ? `<div class="conflict small">${warn.map(esc).join("<br>")}</div>` : ""}
        <div class="mailact"><button class="btn primary" data-a="draft" data-i="${i}">Open draft</button><button class="btn" data-a="copyMail" data-i="${i}">Copy email</button>${isDash && m.dash.sentCol ? `<button class="btn quiet" data-a="sent" data-i="${i}">${sent ? "Mark sent again" : "Mark sent"}</button>` : ""}</div>
        <details class="fx"><summary>Preview</summary><pre>To: ${esc(x.to.join("; ") || "(none)")}\nCC: ${esc(x.cc.join("; ") || "(none)")}\nSubject: ${esc(x.subject)}\n\n${esc(x.text)}</pre><button class="btn quiet" data-a="copyAddr" data-i="${i}">Copy To and CC</button></details>
      </section>`;
    }).join("");
    html += `<section class="card"><label class="f" for="mc">Open drafts in</label><select id="mc"><option value="web" ${mailClient() === "web" ? "selected" : ""}>Outlook on the web</option><option value="app" ${mailClient() === "app" ? "selected" : ""}>Outlook app (mailto)</option></select>
      <p class="small muted" style="margin:8px 0 0">Drafts are plain text. For bullets and formatting, use Copy email and paste over the draft body. Nothing is sent until you press Send in Outlook.</p>
      <div style="margin-top:10px;display:flex;gap:8px"><button class="btn" data-a="reload">Reload workbook</button>${m.contacts ? '<button class="btn quiet" data-a="gotoContacts">Open Email Contacts</button>' : ""}</div></section>`;
    return html;
  }
  function openUrl(u) {
    window.__lastUrl = u;
    if (/^mailto:/.test(u)) { const a = document.createElement("a"); a.href = u; a.target = "_blank"; a.rel = "noopener"; document.body.appendChild(a); a.click(); a.remove(); return; }
    try { if (Office.context.ui && Office.context.ui.openBrowserWindow) { Office.context.ui.openBrowserWindow(u); return; } } catch (e) { /* fall back */ }
    window.open(u, "_blank", "noopener");
  }
  async function copyRich(html, text) {
    try { if (window.ClipboardItem && navigator.clipboard && navigator.clipboard.write) { await navigator.clipboard.write([new ClipboardItem({ "text/html": new Blob([html], { type: "text/html" }), "text/plain": new Blob([text], { type: "text/plain" }) })]); return true; } } catch (e) { /* fall back */ }
    const d = document.createElement("div"); d.contentEditable = "true"; d.style.cssText = "position:fixed;left:-9999px;top:0"; d.innerHTML = html; document.body.appendChild(d);
    const r = document.createRange(); r.selectNodeContents(d); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
    let ok = false; try { ok = document.execCommand("copy"); } catch (e) { /* ignore */ }
    sel.removeAllRanges(); d.remove(); return ok;
  }
  async function markSent(e) {
    const m = S.model, text = CP.sentText(new Date());
    try {
      const r = await guarded(pw => XL.markSent(e.dashRow.row, m.dash.sentCol, text, pw));
      if (r.ok) { e.dashRow.sent = text; toast(`${e.pool}: Email Sent = ${text}`); }
    } catch (x) { S.error = "Couldn't mark it sent: " + (x.message || x); }
    render();
  }
  async function syncContacts() {
    S.busy = true;
    try {
      const n = await XL.syncContacts(S.model);
      toast(n ? `Email Contacts: added ${n} row${n > 1 ? "s" : ""}. Fill in the Email column.` : "Email Contacts is up to date");
      await load(true); XL.goTo(XL.CONTACTS_SHEET, "E2"); return;
    } catch (e) { S.error = "Couldn't set up Email Contacts: " + (e.message || e); }
    finally { S.busy = false; }
    render();
  }
  function setupEmail() {
    const m = S.model, c = m.contacts, withMail = c ? c.filter(x => CP.isEmail(x.email)).length : 0;
    const ok = (b, t, no) => `<li><span class="i ${b ? "ok" : "no"}">${b ? "✓" : "!"}</span><span>${b ? t : no || t}</span></li>`;
    return `<section class="card"><h3>Weekly email</h3><ul class="checks">
      ${ok(!!m.template, "Email Template sheet: its text is used for every draft", "No Email Template sheet: the built-in copy of it is used")}
      ${ok(m.db.length > 0, `Provider Database: ${m.db.length} providers (buddies, days off, clinics)`, "Provider Database not found: no buddy days or clinic CCs")}
      ${ok(!!c && withMail > 0, `Email Contacts: ${withMail} of ${c ? c.length : 0} rows have an email`, c ? `Email Contacts: no emails filled in yet (${c.length} rows)` : "Email Contacts sheet not created yet")}
      ${ok(!!(m.dash && m.dash.sentCol), `Dashboard › Email Sent column (${m.dash && m.dash.sentCol})`, "Dashboard › Email Sent column not found")}
    </ul>
    <button class="btn ${c ? "" : "primary"} wide" style="margin-top:12px" data-a="contacts">${c ? "Add missing contacts" : "Create Email Contacts"}</button>
    <p class="small muted">One row per provider, clinic, Practice Lead and RMD / RVP / RDNP. Call Pool can be a list (1, 2) or All; Clinic can be a list (SAC, FFD). Existing rows are never changed.</p></section>`;
  }

  /* ---- log time off ---- */
  function viewLog() {
    const f = S.form, m = S.model;
    const groups = m.sections.map(s => `<optgroup label="${esc(s.pool)}">${s.rows.filter(r => !r.placeholder).map(r => `<option value="${r.row}" ${+f.row === r.row ? "selected" : ""}>${esc(r.name)}</option>`).join("")}</optgroup>`).join("");
    const types = [["pto", "PTO"], ["half", "½ day PTO"], ["leave", "Leave"], ["callout", "Call out"], ["clear", "Clear"]];
    const p = S.preview;
    let prev = "";
    if (p && p.error) prev = `<div class="msg bad" style="margin-top:12px">${esc(p.error)}</div>`;
    else if (p) {
      const code = f.type === "clear" ? "" : CP.TYPES[f.type].code;
      prev = `<div class="preview" aria-live="polite">${p.changes.length ? `<b>${f.type === "clear" ? "Clears" : "Marks"} ${p.changes.length} day${p.changes.length > 1 ? "s" : ""}</b>${code ? ` as <b>${esc(code)}</b>` : ""}:
        <div class="days">${p.changes.map(c => `<span class="d ${CP.typeOf(c.from) ? "rep" : ""}" title="${c.from ? "was " + esc(c.from) : ""}">${esc(CP.dayLabel(c.serial))}${CP.typeOf(c.from) && f.type !== "clear" ? " (was " + esc(c.from) + ")" : ""}</span>`).join("")}</div>` : `<b>Nothing to change</b> in these dates.`}
        ${p.skipped.filter(x => x.why !== "weekend").length ? `<p class="muted">Left alone: ${p.skipped.filter(x => x.why !== "weekend").map(x => esc(CP.dayLabel(x.serial) + " " + x.why)).join(", ")}.</p>` : ""}
        ${p.onCall.length ? `<p><b style="color:var(--danger)">On call:</b> this provider is on call the week of ${p.onCall.map(w => esc(w.label)).join(", ")}. Pick a cover on the Overrides tab.</p>` : ""}
        ${(p.flags || []).map(x => flagHtml(x, true)).join("")}</div>`;
    }
    const runs = S.runs;
    return `<section class="card"><form id="lf" autocomplete="off">
      <label class="f" for="fp">Provider</label><select id="fp" required><option value="">Choose a provider…</option>${groups}</select>
      <label class="f">Type</label><div class="seg" role="group" aria-label="Type">${types.map(([k, t]) => `<button type="button" class="${k === "clear" ? "clear" : ""}" data-type="${k}" aria-pressed="${f.type === k}">${t}</button>`).join("")}</div>
      <div class="two"><div><label class="f" for="ff">From</label><input type="date" id="ff" value="${esc(f.from)}" required></div>
      <div><label class="f" for="ft">To</label><input type="date" id="ft" value="${esc(f.to)}" required></div></div>
      <label class="check"><input type="checkbox" id="fw" ${f.weekdays ? "checked" : ""}> Weekdays only</label>
      ${prev}
      <button class="btn primary wide" style="margin-top:14px" id="fs" ${p && !p.error && p.changes.length && !S.busy ? "" : "disabled"}>${f.type === "clear" ? "Clear these days" : "Save time off"}</button>
    </form></section>
    ${f.row ? `<section class="card"><h3>${esc((provByRow(f.row) || {}).name || "")}: upcoming</h3>${runs == null ? `<p class="muted small">Loading…</p>` : runs.length ? `<ul class="runs">${runs.map(r => `<li><span>${chip(r.type, r.label)} ${esc(r.text)}</span><button class="btn quiet" data-a="clearRun" data-s="${r.start}" data-e="${r.end}">Clear</button></li>`).join("")}</ul>` : `<p class="muted small">Nothing logged in the next 6 months.</p>`}</section>` : ""}
    <p class="small muted" style="margin:0 2px">Writes the PTO tab's own codes (P, 1/2 Day P, L, C). Holidays (H) and days off (O, OFF) are never overwritten.</p>`;
  }
  function bindLog() {
    const f = S.form;
    $("#fp").addEventListener("change", e => { f.row = e.target.value; S.runs = null; refreshPreview(); loadRuns(); });
    $("#ff").addEventListener("change", e => { f.from = e.target.value; if (!f.to || f.to < f.from) f.to = f.from; refreshPreview(); });
    $("#ft").addEventListener("change", e => { f.to = e.target.value; refreshPreview(); });
    $("#fw").addEventListener("change", e => { f.weekdays = e.target.checked; refreshPreview(); });
    $("#lf").addEventListener("submit", e => { e.preventDefault(); save(); });
  }
  let previewSeq = 0;
  async function refreshPreview() {
    const f = S.form, seq = ++previewSeq;
    if (!f.row || !f.from || !f.to) { S.preview = null; return render(); }
    const from = CP.isoToSerial(f.from), to = CP.isoToSerial(f.to);
    if (to < from) { S.preview = { error: "“To” is before “From”." }; return render(); }
    if (to - from > 366) { S.preview = { error: "Pick a range of a year or less." }; return render(); }
    try {
      const cells = await XL.readRow(S.model, +f.row, from, to);
      if (seq !== previewSeq) return;
      const plan = CP.planWrite(cells, f.type, { weekdaysOnly: f.weekdays }), p = provByRow(f.row);
      plan.onCall = f.type === "clear" ? [] : CP.onCallWeeks(p.name, p.num, from, to, S.model.weeks, S.model.assign);
      plan.flags = [];
      if (f.type !== "clear" && plan.changes.length) {
        /* the pool as it would be after saving; this request counts as the last one asked */
        const base = await XL.readBlock(S.model, from, to);
        if (seq !== previewSeq) return;
        const mine = new Map(cells.map((c, i) => [c.serial, plan.values[i]])), days = new Set(plan.changes.map(c => c.serial));
        const fl = flagsFor(from, to, (row, s) => row === p.row && mine.has(s) ? mine.get(s) : base(row, s), (row, s) => row === p.row && days.has(s) ? 9e15 : 0);
        fl.over = fl.over.filter(x => x.extra.includes(p.name));
        plan.flags = flagList(fl, ["over", "support", "nocover"], p.num, days);
      }
      plan.from = from; S.preview = plan;
    } catch (e) { if (seq === previewSeq) S.preview = { error: e.message || String(e) }; }
    render();
  }
  async function loadRuns() {
    const row = +S.form.row; if (!row) return;
    const from = Math.max(todaySerial(), S.model.minDate), to = Math.min(from + 182, S.model.maxDate);
    try { const cells = await XL.readRow(S.model, row, from, to); if (+S.form.row === row) { S.runs = CP.timeOffRuns(cells); render(); } }
    catch (e) { S.runs = []; render(); }
  }
  async function writePlan(row, from, values, doneText) {
    S.busy = true; render();
    try {
      const r = await guarded(pw => XL.writeRow(S.model, row, from, values, pw));
      if (r.ok) { toast(doneText + " · " + time12(new Date())); await loadWeek(); }
      return r.ok;
    } catch (e) { S.error = e.message || String(e); return false; }
    finally { S.busy = false; }
  }
  async function save() {
    const f = S.form, p = S.preview, prov = provByRow(f.row); if (!p || p.error || !p.changes.length) return;
    const n = p.changes.length, what = f.type === "clear" ? "Cleared" : "Saved " + CP.TYPES[f.type].label;
    const ok = await writePlan(+f.row, p.from, p.values, `${what}: ${n} day${n > 1 ? "s" : ""} for ${prov.name}`);
    if (ok) { S.preview = null; await refreshPreview(); await loadRuns(); } else render();
  }
  async function clearRun(start, end) {
    const prov = provByRow(S.form.row);
    const cells = await XL.readRow(S.model, prov.row, start, end), plan = CP.planWrite(cells, "clear", {});
    if (!plan.changes.length) return;
    if (await writePlan(prov.row, start, plan.values, `Cleared ${plan.changes.length} day${plan.changes.length > 1 ? "s" : ""} for ${prov.name}`)) { await loadRuns(); await refreshPreview(); } else render();
  }

  /* ---- import the HR time-off export (CSV). Read in the pane only; nothing leaves the workbook. ---- */
  async function analyzeImport() {
    const I = S.imp, m = S.model, q = I.requests.filter(x => x.status === "approved" || x.status === "canceled");
    if (!q.length) { I.plan = null; I.error = "No approved or canceled requests in this file."; return; }
    const from = Math.min(...q.map(x => x.start)), to = Math.max(...q.map(x => x.end));
    const codeAt = await XL.readBlock(m, from, to);
    const plan = CP.planImport({ requests: I.requests, provs: provList(), contacts: m.contacts, codeAt, minDate: m.minDate, maxDate: m.maxDate });
    const ch = new Map(plan.changes.map(c => [c.row + "|" + c.serial, c.to]));
    const after = (row, s) => ch.has(row + "|" + s) ? ch.get(row + "|" + s) : codeAt(row, s);
    /* flags from today to the last request (past weeks are history) */
    const f0 = Math.max(todaySerial(), m.minDate), f1 = Math.min(to, m.maxDate);
    const fl = f1 >= f0 ? flagsFor(f0, f1, after, plan.rank) : { conflict: [], over: [], support: [], nocover: [] };
    /* requests that push a pool over its limit: the latest-submitted ones beyond the limit */
    const overReq = new Map();
    fl.over.forEach(f => f.extraRows.forEach(row => {
      const r = plan.reqAt.get(row + "|" + f.serial); if (!r) return;
      const e = overReq.get(r.id) || { q: r, name: provList().find(p => p.row === row).name, pool: f.pool, days: [], max: f.max };
      e.days.push(f.serial); overReq.set(r.id, e);
    }));
    I.plan = plan; I.flags = fl; I.overReq = [...overReq.values()].sort((a, b) => a.days[0] - b.days[0]); I.error = "";
  }
  async function onImportFile(file) {
    if (!file) return;
    S.imp = { fileName: file.name, requests: [], busy: true }; render();
    try {
      const r = CP.readExport(await file.text());
      S.imp.requests = r.requests;
      if (r.error) S.imp.error = r.error; else await analyzeImport();
    } catch (e) { S.imp.error = "Couldn't read that file: " + (e.message || e); }
    S.imp.busy = false; render();
  }
  async function applyImport() {
    const I = S.imp; if (!I || !I.plan || !I.plan.changes.length) return;
    const n = I.plan.changes.length;
    S.busy = true; I.busy = true; render();
    try {
      const r = await guarded(pw => XL.writeRuns(S.model, CP.changeRuns(I.plan.changes), pw));
      if (r.ok) {
        S.model = await XL.readModel(); await loadWeek(); await analyzeImport();
        I.done = `Updated ${n} day${n > 1 ? "s" : ""} on the PTO tab · ${time12(new Date())}`; toast(I.done);
      }
    } catch (e) { I.error = "Couldn't update the PTO tab: " + (e.message || e); }
    finally { S.busy = false; I.busy = false; }
    render();
  }
  function viewImport() {
    const I = S.imp || {}, p = I.plan;
    let html = `<section class="card"><h3>Import time off</h3>
      <p class="small muted" style="margin:0 0 10px">Choose the time-off export (CSV, one row per request). The file is read here in the pane and isn't uploaded or kept.</p>
      <input type="file" id="impf" accept=".csv,text/csv" aria-label="Time-off export (CSV)">
      ${I.fileName ? `<p class="small" style="margin:8px 0 0">${esc(I.fileName)}: ${I.requests.length} request${I.requests.length === 1 ? "" : "s"}</p>` : ""}</section>`;
    if (I.busy) return html + `<p class="muted small" style="margin:0 2px">Reading the PTO tab…</p>`;
    if (I.error) html += `<div class="msg bad">${esc(I.error)}</div>`;
    if (!p) return html + `<p class="small muted" style="margin:0 2px">Approved requests become P, or 1/2 Day P when under ${CP.HALF_BELOW} hours a day. Canceled requests clear their P days unless another approved request covers them. Weekends, holidays (H), days off (O, OFF), leave (L) and call outs (C) are left alone.</p>`;
    const people = new Set(p.matched.map(x => x.provider)).size, un = p.unmatched;
    html += `<section class="card"><h3>What changes</h3><ul class="checks">
      <li><span class="i ok">✓</span><span>${p.matched.length} requests matched to ${people} provider${people === 1 ? "" : "s"} on the PTO tab</span></li>
      ${un.length ? `<li><span class="i no">!</span><span>${un.length} ${un.length === 1 ? "person isn't" : "people aren't"} on the PTO tab, so their ${un.reduce((n, u) => n + u.count, 0)} requests are skipped: ${esc(un.map(u => u.name).join(", "))}. Add them to a call pool, or ignore them if they aren't in one.</span></li>` : ""}
      ${p.pending.length ? `<li><span class="i no">!</span><span>${p.pending.length} request${p.pending.length > 1 ? "s aren't" : " isn't"} approved yet, so ${p.pending.length > 1 ? "they're" : "it's"} not written.</span></li>` : ""}
      ${p.outOfRange ? `<li><span class="i no">!</span><span>${p.outOfRange} weekday${p.outOfRange > 1 ? "s are" : " is"} outside the PTO tab's dates (${esc(CP.mdy(S.model.minDate))} to ${esc(CP.mdy(S.model.maxDate))}) and skipped.</span></li>` : ""}
      ${p.kept.length ? `<li><span class="i ok">✓</span><span>${p.kept.length} day${p.kept.length > 1 ? "s" : ""} left as they are (holiday, day off, leave or call out already there).</span></li>` : ""}
    </ul>
    ${p.changes.length ? `<p style="margin:12px 0 0"><b>Marks ${p.marks} day${p.marks === 1 ? "" : "s"}</b>${p.clears ? `, <b>clears ${p.clears}</b> (canceled)` : ""}.</p>
      <details class="fx"><summary>By provider</summary><ul class="runs">${[...new Set(p.changes.map(c => c.name))].map(n => { const cs = p.changes.filter(c => c.name === n), add = cs.filter(c => c.to), del = cs.filter(c => !c.to);
        return `<li><span><b>${esc(n)}</b><br><span class="small">${add.length ? esc("Mark " + dayList(add.map(c => c.serial))) : ""}${add.length && del.length ? "<br>" : ""}${del.length ? esc("Clear " + dayList(del.map(c => c.serial))) : ""}</span></span></li>`; }).join("")}</ul></details>
      <button class="btn primary wide" style="margin-top:12px" data-a="applyImport" ${S.busy ? "disabled" : ""}>Update PTO tab</button>`
      : `<div class="msg ok" style="margin-top:12px">${I.done ? esc(I.done) + ". " : ""}The PTO tab matches this export.</div>`}
    </section>`;
    html += importFlags(I);
    return html;
  }
  function importFlags(I) {
    const fl = I.flags, L = limits(), on = S.model.sections.filter(s => CP.poolLimit(L, s.num).on);
    const lists = ["conflict", "nocover", "support"].map(k => ({ k, items: flagList(fl, [k]) }));
    const card = (title, items, empty) => `<section class="card"><h3>${title}${items.length ? ` <span class="count">${items.length}</span>` : ""}</h3>${items.length ? items.join("") : `<p class="muted small" style="margin:0">${empty}</p>`}</section>`;
    let html = `<p class="small muted" style="margin:0 2px">Coverage checks run from today on, on the PTO tab as it ${I.plan.changes.length ? "would be after this update" : "is now"}. Limits are set per call pool in Setup.</p>`;
    html += card("On call but out", lists[0].items.map(x => flagHtml(x, true)), "No on-call provider is out.");
    html += card("Requests over the pool limit", I.overReq.map(e => `<div class="conflict flag-over"><b>${esc(e.name)}</b> (${esc(e.q.label || dayList([e.q.start, e.q.end]))}${e.q.submitted ? ", asked " + esc(CP.md(CP.localSerial(new Date(e.q.submitted)))) : ""}) puts ${esc(e.pool)} over its limit of ${e.max} on ${esc(dayList(e.days))}.</div>`),
      on.length ? "No request goes over a pool's limit." : "Every pool's limit is off (Setup).");
    html += card("Additional support needed", lists[2].items.concat(lists[1].items).map(x => flagHtml(x, true)), `No one covers more than ${L.cover} people on any day.`);
    return html;
  }

  /* ---- coverage limits (Setup) ---- */
  function setupLimits() {
    const L = limits();
    return `<section class="card"><h3>Coverage limits</h3>
      <p class="small muted" style="margin:0 0 8px">Flags a weekday when more providers in a pool are out than its limit, and names the latest requests over it. Turn a pool off to stop flagging it.</p>
      <table class="lim"><thead><tr><th>Pool</th><th>Flag</th><th>Most out at once</th></tr></thead><tbody>
      ${S.model.sections.map(s => { const x = CP.poolLimit(L, s.num); return `<tr><td>${esc(s.pool)}</td><td><input type="checkbox" data-lim-on="${s.num}" ${x.on ? "checked" : ""} aria-label="Flag ${esc(s.pool)}"></td><td><input type="number" min="0" max="20" step="1" data-lim-max="${s.num}" value="${x.max}" aria-label="${esc(s.pool)}: most out at once"></td></tr>`; }).join("")}
      </tbody></table>
      <label class="f" for="limcov">Additional support when one provider covers more than</label>
      <input type="number" id="limcov" min="1" max="20" step="1" value="${L.cover}"> <span class="small muted">people</span>
      <button class="btn primary wide" style="margin-top:12px" data-a="saveLimits">Save limits</button>
      <p class="small muted">Saved in this workbook, so everyone using it sees the same limits. Save the workbook to keep them.</p></section>`;
  }
  async function saveLimits() {
    const pools = {};
    document.querySelectorAll("[data-lim-on]").forEach(el => { const n = el.dataset.limOn, mx = $(`[data-lim-max="${n}"]`); pools[n] = { on: el.checked, max: Math.max(0, Math.round(+mx.value) || 0) }; });
    const cover = Math.max(1, Math.round(+$("#limcov").value) || CP.DEFAULT_COVER);
    try {
      const st = Office.context.document.settings; st.set(LIMITS_KEY, { pools, cover });
      const r = await new Promise(res => st.saveAsync(res));
      if (r && r.status === "failed") throw new Error((r.error && r.error.message) || "save failed");
      toast("Coverage limits saved");
      if (S.imp && S.imp.plan) await analyzeImport();
    } catch (e) { S.error = "Couldn't save the limits: " + (e.message || e); }
    render();
  }

  /* ---- setup ---- */
  function viewSetup() {
    const m = S.model, row = (m.sections[0] || {}).first || 6;
    const ok = (b, t, no) => `<li><span class="i ${b ? "ok" : "no"}">${b ? "✓" : "!"}</span><span>${b ? t : no || t}</span></li>`;
    const provs = provList().length;
    const typed = m.dash ? m.dash.rows.filter(r => r.covering && !r.formula.startsWith("=")) : [];
    return `<section class="card"><h3>Workbook</h3><ul class="checks">
      ${ok(true, `PTO sheet: ${m.sections.length} call pools, ${provs} providers`)}
      ${ok(isFinite(m.minDate), `Dates ${esc(CP.mdy(m.minDate))} to ${esc(CP.mdy(m.maxDate))} (row ${m.dateRow})`, "No dates found on the PTO sheet")}
      ${ok(m.tables.weeks, `${m.weeks.length} coverage weeks (Settings, ${m.tables.weeksBy === "headers" ? "found by the Week Start Date and Coverage Week headers" : "from the Wk_Start_Date and Cov_Wk_Range tables"})`, "Settings: no Week Start Date and Coverage Week columns found")}
      ${ok(m.tables.assign, "Weekly assignments table (Dashboard)", "Tbl_Yr_Assignments not found")}
      ${ok(!!m.dash, "Dashboard sheet", "No Dashboard sheet: only the PTO columns will be installed")}
      ${ok(m.installed.pto, "PTO tab: PTO and Leave columns (B:C) installed", "PTO tab: PTO and Leave columns (B:C) not installed yet")}
      ${ok(m.installed.dash, "Dashboard › Covering (D7:D14) is live", "Dashboard › Covering (D7:D14) not linked yet")}
      ${m.ptoProtected || (m.dash && m.dash.protected) ? ok(false, "", `Protected: ${[m.ptoProtected && "PTO", m.dash && m.dash.protected && "Dashboard"].filter(Boolean).join(" and ")}. You'll be asked for the sheet password when saving.`) : ""}
    </ul>
    ${typed.length ? `<div class="msg warn" style="margin-top:10px">Installing replaces the typed Covering notes in ${typed.map(r => "D" + r.row).join(", ")}. A copy is kept in this workbook's add-in settings.</div>` : ""}
    <button class="btn primary wide" style="margin-top:12px" data-a="install">${m.installed.pto && m.installed.dash ? "Repair formulas" : "Install formulas"}</button>
    <p class="small muted">Shows a PTO and a Leave column next to each name on the PTO tab for the Dashboard week, and fills Dashboard › Covering from them. Safe to run again.</p></section>
    ${setupLimits()}
    ${setupEmail()}
    <section class="card"><h3>Formulas</h3><p class="small muted" style="margin:0">The same formulas the add-in installs, for copying by hand. Row ${row} shown; change the row numbers for other rows.</p>
      ${fx("PTO!B2 (week shown)", CP.FORMULAS.week)}
      ${fx(`PTO!B${row} (PTO column)`, CP.FORMULAS.pto(row, m.dateRow, m.weekRefs))}
      ${fx(`PTO!C${row} (Leave column)`, CP.FORMULAS.leave(row, m.dateRow, m.weekRefs))}
      ${fx("Dashboard!D7 (Covering, copy down to D14)", CP.FORMULAS.covering(7))}
      ${fx("Dashboard!C7 (On call, already in the workbook)", '=INDEX(Tbl_Yr_Assignments[], MATCH($B$3, Tbl_Yr_Assignments[Week], 0), MATCH("Call Pool " & $B7, Tbl_Yr_Assignments[#Headers], 0))')}
    </section>
    <section class="card"><h3>How it reads the PTO tab</h3><p class="small" style="margin:0">Weeks run Saturday to Friday, like the rotation. P = PTO, 1/2 Day P = half-day PTO, C = call out, L = leave. Holidays (H) and regular days off (O, OFF) aren't listed. A provider on call who is also out is flagged ⚠.</p>
    <div class="act" style="margin-top:10px;display:flex;gap:8px"><button class="btn" data-a="reload">Reload workbook</button><button class="btn quiet" data-a="gotoPto">Open PTO tab</button></div></section>`;
  }
  const fx = (title, f) => `<details class="fx"><summary>${esc(title)}</summary><pre>${esc(f)}</pre><button class="btn quiet" data-a="copy" data-f="${esc(f)}">Copy</button></details>`;

  async function install() {
    const m = S.model;
    if (m.dash) {
      const typed = m.dash.rows.filter(r => r.covering && !r.formula.startsWith("="));
      if (typed.length) {
        try { const st = Office.context.document.settings; st.set("cpCoveringBackup", { at: new Date().toISOString(), week: m.dash.week, cells: typed.map(r => ({ cell: "D" + r.row, text: r.covering })) }); await new Promise(res => st.saveAsync(res)); } catch (e) { /* settings unavailable: carry on */ }
      }
    }
    S.busy = true;
    try {
      const r = await guarded(pw => XL.install(m, pw));
      if (r.ok) { toast("Formulas installed. Covering is live · " + time12(new Date())); await load(true); return; }
    } catch (e) { S.error = "Couldn't install the formulas: " + (e.message || e); }
    finally { S.busy = false; }
    render();
  }
  async function copyText(t) {
    try { await navigator.clipboard.writeText(t); }
    catch (e) { const ta = document.createElement("textarea"); ta.value = t; document.body.appendChild(ta); ta.select(); try { document.execCommand("copy"); } catch (x) { /* ignore */ } ta.remove(); }
    toast("Copied");
  }

  /* ---- events ---- */
  document.addEventListener("click", async e => {
    const v = e.target.closest("[data-view]"); if (v) { S.view = v.dataset.view; if (S.view === "log" && !S.form.from) { const t = CP.serialToISO(todaySerial()); S.form.from = t; S.form.to = t; } render(); return; }
    const t = e.target.closest("[data-type]"); if (t) { S.form.type = t.dataset.type; refreshPreview(); return; }
    const a = e.target.closest("[data-a]"); if (!a || a.disabled) return;
    const act = a.dataset.a;
    if (act === "prev" || act === "next") { S.weekIdx += act === "prev" ? -1 : 1; await loadWeek(); render(); }
    else if (act === "install") install();
    else if (act === "reload") { S.model = null; render(); load(true); }
    else if (act === "fit") { const r = await guarded(pw => XL.refreshDashboard(pw)); if (r.ok) toast("Dashboard rows resized"); }
    else if (act === "gotoDash") XL.goTo(XL.DASH, "D7");
    else if (act === "gotoPto") XL.goTo(XL.PTO, "B1");
    else if (act === "copy") copyText(a.dataset.f);
    else if (act === "clearRun") clearRun(+a.dataset.s, +a.dataset.e);
    else if (act === "contacts") syncContacts();
    else if (act === "applyImport") applyImport();
    else if (act === "saveLimits") saveLimits();
    else if (act === "gotoContacts") XL.goTo(XL.CONTACTS_SHEET, "A1");
    else if (["draft", "copyMail", "copyAddr", "sent"].includes(act)) {
      const e = (S.mails || [])[+a.dataset.i]; if (!e || !e.mail) return;
      if (act === "draft") openUrl(CP.draftUrl(e.mail, mailClient()));
      else if (act === "copyMail") toast((await copyRich(e.mail.html, e.mail.text)) ? "Email copied. Paste it into the Outlook draft." : "Couldn't copy. Use Preview and copy by hand.");
      else if (act === "copyAddr") copyText("To: " + e.mail.to.join("; ") + "\nCC: " + e.mail.cc.join("; "));
      else markSent(e);
    }
  });
  document.addEventListener("change", async e => { if (e.target.id === "impf") { onImportFile(e.target.files && e.target.files[0]); return; } if (e.target.id === "mc") { try { localStorage.setItem("cpMailClient", e.target.value); } catch (x) { /* ignore */ } return; } if (e.target.id === "wk") { S.weekIdx = +e.target.value; await loadWeek(); render(); } });

  window.reset = () => { S.view = "week"; S.form = { row: "", type: "pto", from: "", to: "", weekdays: true }; S.preview = null; S.runs = null; S.pw = null; S.remember = false; };
  window.show = v => { S.view = v; render(); };
  window.reload = () => load(false);
  Office.onReady(() => load(false));
})();

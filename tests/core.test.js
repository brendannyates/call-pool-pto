// node --test tests/*.test.js   (invented names only)
const test = require("node:test"), assert = require("node:assert/strict");
const CP = require("../core.js");
const S = iso => CP.isoToSerial(iso);

test("dates round-trip and weekday labels", () => {
  assert.equal(CP.serialToISO(S("2026-10-24")), "2026-10-24");
  assert.equal(S("2026-08-01"), 46235);
  assert.equal(CP.dayLabel(S("2026-10-26")), "Mon 10/26");
  assert.equal(CP.satOfMonday(S("2026-10-26")), S("2026-10-24"));
  assert.equal(CP.satOnOrBefore(S("2026-10-29")), S("2026-10-24"));
  assert.equal(CP.satOnOrBefore(S("2026-10-24")), S("2026-10-24"));
  assert.equal(CP.localSerial(new Date(2026, 10, 3, 23, 30)), S("2026-11-03"));
});

test("codes", () => {
  assert.equal(CP.typeOf("P"), "pto"); assert.equal(CP.typeOf(" p "), "pto");
  assert.equal(CP.typeOf("1/2 Day P"), "half"); assert.equal(CP.typeOf("L"), "leave");
  assert.equal(CP.typeOf("C"), "callout"); assert.equal(CP.typeOf("H"), "holiday");
  assert.equal(CP.typeOf("OFF"), "other"); assert.equal(CP.typeOf("O"), "other"); assert.equal(CP.typeOf(""), "");
});

const colA = ["PTO Log", "", "Call Pool 1", "", "Providers:", "Dr. Ada  Lark", "NP Bo Wren ", "Employee ", "", "Call Pool 2", "", "Providers:", "Dr. Cy Moss", "Employee", "", ""];
test("parseSections finds pools, provider rows and placeholders", () => {
  const s = CP.parseSections(colA);
  assert.equal(s.length, 2);
  assert.deepEqual([s[0].pool, s[0].head, s[0].dateRow, s[0].first, s[0].last], ["Call Pool 1", 3, 4, 6, 9]);
  assert.deepEqual(s[0].rows.map(r => [r.row, r.name, r.placeholder]), [[6, "Dr. Ada Lark", false], [7, "NP Bo Wren", false], [8, "Employee", true]]);
  assert.deepEqual([s[1].first, s[1].last], [13, 14]);
  assert.deepEqual(CP.providers(s).map(p => p.name), ["Dr. Ada Lark", "NP Bo Wren", "Dr. Cy Moss"]);
});

test("weekStatus: runs, half days, call outs, leave; holidays and days off ignored", () => {
  const sat = S("2026-10-24");
  let st = CP.weekStatus(["", "", "P", "P", "P", "P", "P"], sat);
  assert.equal(st.pto, "PTO 10/26 to 10/30"); assert.equal(st.leave, "");
  st = CP.weekStatus(["", "", "", "P", "", "P", "P"], sat);
  assert.equal(st.pto, "PTO 10/27, 10/29 to 10/30");
  st = CP.weekStatus(["", "", "P", "1/2 Day P", "C", "H", "O"], sat);
  assert.equal(st.pto, "PTO 10/26; ½ day PTO 10/27; Call out 10/28");
  st = CP.weekStatus(["", "", "L", "L", "OFF", "L", "L"], sat);
  assert.equal(st.leave, "10/26 to 10/27, 10/29 to 10/30"); assert.equal(st.pto, "");
  assert.deepEqual(st.items.map(i => i.type), ["leave"]);
  assert.equal(CP.weekStatus([], sat).pto, "");
});

test("coveringText matches the Dashboard formula, flags the on-call provider", () => {
  const e = [{ name: "Dr. Ada Lark", pto: "PTO 10/26", leave: "" }, { name: "NP Bo Wren", pto: "", leave: "" }, { name: "Dr. Cy Moss", pto: "PTO 10/26", leave: "10/27 to 10/30" }];
  assert.equal(CP.coveringText(e, "Dr. Bo Wren"), "Dr. Ada Lark PTO 10/26 & Dr. Cy Moss PTO 10/26; Leave 10/27 to 10/30");
  assert.equal(CP.coveringText(e, "Dr. Cy MOSS"), "Dr. Ada Lark PTO 10/26 & ⚠ ON CALL: Dr. Cy Moss PTO 10/26; Leave 10/27 to 10/30");
  assert.equal(CP.coveringText([], "x"), "");
  assert.ok(CP.sameLast("Dr. Josh Lark", "Dr. Joshua Lark ")); assert.ok(!CP.sameLast("", ""));
});

test("planWrite: weekdays only, never over holidays or days off, replaces other codes", () => {
  const from = S("2026-11-21"); // Sat
  const cells = ["", "", "", "L", "", "H", "H", "", ""].map((v, i) => ({ serial: from + i, value: v }));
  const p = CP.planWrite(cells, "pto", { weekdaysOnly: true });
  assert.deepEqual(p.values, ["", "", "P", "P", "P", "H", "H", "", ""]);
  assert.deepEqual(p.changes.map(c => [CP.dayLabel(c.serial), c.from, c.to]), [["Mon 11/23", "", "P"], ["Tue 11/24", "L", "P"], ["Wed 11/25", "", "P"]]);
  assert.deepEqual(p.skipped.map(s => s.why), ["weekend", "weekend", "holiday", "holiday", "weekend", "weekend"]);
  const all = CP.planWrite(cells, "leave", { weekdaysOnly: false });
  assert.equal(all.values[0], "L"); assert.equal(all.values[5], "H");
  const off = CP.planWrite([{ serial: S("2026-11-23"), value: "OFF" }], "pto", {});
  assert.deepEqual([off.values[0], off.skipped[0].why], ["OFF", "day off (OFF)"]);
  const half = CP.planWrite([{ serial: S("2026-11-23"), value: "" }], "half", {});
  assert.equal(half.values[0], "1/2 Day P");
  const same = CP.planWrite([{ serial: S("2026-11-23"), value: "p" }], "pto", {});
  assert.equal(same.changes.length, 0);
});

test("planWrite clear removes time off only", () => {
  const from = S("2026-11-23");
  const p = CP.planWrite(["P", "1/2 Day P", "H", "L", "OFF", "C"].map((v, i) => ({ serial: from + i, value: v })), "clear", {});
  assert.deepEqual(p.values, ["", "", "H", "", "OFF", ""]);
  assert.equal(p.changes.length, 4);
});

test("timeOffRuns joins across weekends and holidays, splits on a worked weekday or a new type", () => {
  const from = S("2026-11-19"); // Thu
  const v = ["P", "P", "", "", "P", "P", "P", "H", "H", "", "", "L", "L", "", "P"];
  const r = CP.timeOffRuns(v.map((x, i) => ({ serial: from + i, value: x })));
  assert.deepEqual(r.map(x => [x.type, x.text, x.days]), [["pto", "Thu 11/19 to Wed 11/25", 5], ["leave", "Mon 11/30 to Tue 12/1", 2], ["pto", "Thu 12/3", 1]]);
});

test("onCallWeeks and weekForSerial", () => {
  const weeks = [{ label: "10/24-10/30", mon: S("2026-10-26") }, { label: "10/31-11/06", mon: S("2026-11-02") }];
  const assign = { "10/24-10/30": ["NP Bo Wren", "x"], "10/31-11/06": ["Dr. Ada Lark"] };
  assert.deepEqual(CP.onCallWeeks("Dr. Ada Lark", 1, S("2026-10-30"), S("2026-11-03"), weeks, assign).map(w => w.label), ["10/31-11/06"]);
  assert.deepEqual(CP.onCallWeeks("Dr. Ada Lark", 2, S("2026-10-30"), S("2026-11-03"), weeks, assign), []);
  assert.equal(CP.weekForSerial(weeks, S("2026-10-31")).label, "10/31-11/06");
  assert.equal(CP.weekForSerial(weeks, S("2026-12-31")), null);
});

test("formulas: row numbers, date row, signatures", () => {
  const f = CP.FORMULAS.pto(19, 4);
  assert.ok(f.startsWith("=LET(") && f.includes("$D19:$XFD19") && f.includes("$D$4:$XFD$4") && !f.includes("{R}"));
  assert.ok(CP.FORMULAS.leave(6, 7).includes("$D$7:$XFD$7"));
  assert.ok(CP.FORMULAS.covering(9).includes('"Call Pool " & $B9') && CP.FORMULAS.covering(9).includes("last($C9)"));
  assert.ok(CP.isOurs(CP.FORMULAS.pto(6), "pto") && CP.isOurs(CP.FORMULAS.leave(6), "leave") && CP.isOurs(CP.FORMULAS.covering(7), "covering"));
  assert.ok(!CP.isOurs("=INDEX(x)", "covering") && !CP.isOurs("", "pto"));
  for (const x of [CP.FORMULAS.pto(6), CP.FORMULAS.leave(6), CP.FORMULAS.covering(7)]) assert.equal((x.match(/\(/g) || []).length, (x.match(/\)/g) || []).length);
});

test("people list: clean, dedupe, add, remove", () => {
  assert.deepEqual(CP.userList([{ name: "  Avery  " }, { name: "avery" }, "Jordan", null, { name: "" }]).map(u => u.name), ["Avery", "Jordan"]);
  assert.deepEqual(CP.userList("not a list"), []);
  assert.equal(CP.cleanName("  Sam   R  "), "Sam R");
  assert.equal(CP.cleanName("x".repeat(40)).length, 30);
  const L = CP.addUser([{ name: "Avery" }], "Jordan", "2026-11-07");
  assert.deepEqual(L, [{ name: "Avery", added: "" }, { name: "Jordan", added: "2026-11-07" }]);
  assert.equal(CP.addUser(L, "JORDAN").length, 2);
  assert.deepEqual(CP.removeUser(L, "avery").map(u => u.name), ["Jordan"]);
});

test("today's pick and picker order", () => {
  const rec = CP.whoRec(JSON.stringify(CP.whoPick(CP.whoRec(""), "Sam", "2026-11-07")));
  assert.equal(CP.whoToday(rec, "2026-11-07"), "Sam");
  assert.equal(CP.whoToday(rec, "2026-11-08"), "");
  assert.deepEqual(CP.whoRec("{bad json").used, []);
  const r2 = CP.whoPick(CP.whoPick(rec, "Ana", "2026-11-08"), "sam", "2026-11-09");
  assert.deepEqual(r2.used, ["sam", "Ana"]);
  const order = CP.pickOrder([{ name: "Zoe" }, { name: "Ana" }, { name: "Sam" }, { name: "beth" }], ["Sam"]);
  assert.deepEqual(order.map(u => u.name), ["Sam", "Ana", "beth", "Zoe"]);
  assert.deepEqual(order.map(u => u.here), [true, false, false, false]);
  assert.equal(CP.wbKeyOf("https://x/Call Pool.xlsx?web=1"), CP.wbKeyOf("HTTPS://X/call pool.xlsx"));
  assert.notEqual(CP.wbKeyOf("a.xlsx"), CP.wbKeyOf("b.xlsx"));
  assert.equal(CP.wbKeyOf(""), "");
});

test("rowHeightFor", () => {
  assert.equal(CP.rowHeightFor("", 50, 39.75), 39.75);
  assert.equal(CP.rowHeightFor("x".repeat(160), 50, 39.75), 72);
});

/* ---- weekly on-call email ---- */
const DB = [
  ["", "Provider Information"],
  ["Provider ID", "Call Pool", "Clinics", "Provider", "Working Days", "Weekday(s) Off", "Buddy", "Day(s) of the Week Provider Covers", "Day(s) of the Week Buddy Covers", "Coverage Exempt"],
  ["CP3-001", "Call Pool 3", "SAC", "Dr. Ada Lark", 4, "Fri", "Bo Wren", "Mon", "Fri", "No"],
  ["CP3-002", "Call Pool 3", "FFD", "NP Bo Wren", 4, "Mon", "Ada Lark", "Fri", "Mon", "No"],
  ["CP3-003", "Call Pool 3", "FFD", "Dr. Cy Moss", 3, "Mon,Fri", "N/A", "", "", "No"],
  ["CP3-004", "Call Pool 3", "ROS/SCB", "NP Di Fern", 5, "", "", "", "", "Yes"],
  ["", "Insert New Rows Above This One!"]
];
const CONTACTS = [CP.CONTACT_HEAD,
  ["Provider", "Dr. Ada Lark", "SAC", 3, "alark@example.org"], ["Provider", "NP Bo Wren", "FFD", 3, "bwren@example.org"], ["Provider", "Dr. Cy Moss", "FFD", 3, "cmoss@example.org"],
  ["Provider", "NP Di Fern", "ROS/SCB", 3, ""],
  ["Clinic", "SAC clinic", "SAC", 3, "sac@example.org"], ["Clinic", "FFD clinic", "FFD", 3, "ffd@example.org"],
  ["Practice Lead", "Pat Lead", "FFD, ROS/SCB", 3, "plead@example.org"],
  ["RMD", "Rae Md", "", "3, 4", "rmd@example.org"], ["RVP", "Vi Vp", "", "All", "rvp@example.org"], ["RDNP", "", "", 3, ""]
];
test("parseDays, bareName, findPerson", () => {
  assert.deepEqual(CP.parseDays("Mon,Fri"), [1, 5]); assert.deepEqual(CP.parseDays("Tue, Thursday"), [2, 4]); assert.deepEqual(CP.parseDays(""), []);
  assert.equal(CP.bareName(" Dr.  Ada Lark "), "ada lark"); assert.equal(CP.bareName("DNP Jo Marsh"), "jo marsh");
  const l = [{ name: "Dr. Ada Lark" }, { name: "NP Al Lark" }, { name: "Dr. Cy Moss" }];
  assert.equal(CP.findPerson(l, "Ada Lark").name, "Dr. Ada Lark");
  assert.equal(CP.findPerson(l, "Dr. Cyrus Moss").name, "Dr. Cy Moss");
  assert.equal(CP.findPerson(l, "Dr. Bo Lark"), null, "two Larks: no guess");
});
test("parseProviderDb reads the table under its header row", () => {
  const db = CP.parseProviderDb(DB);
  assert.equal(db.length, 4);
  assert.deepEqual([db[0].num, db[0].clinic, db[0].buddy, db[0].offDays, db[0].buddyDays], [3, "SAC", "Bo Wren", [5], [5]]);
  assert.equal(db[2].buddy, ""); assert.deepEqual(db[2].offDays, [1, 5]); assert.ok(db[3].exempt);
  assert.deepEqual(CP.parseProviderDb([["x"]]), []);
});
test("parseContacts and contactSeed", () => {
  const c = CP.parseContacts(CONTACTS);
  assert.deepEqual(c.find(x => x.role === "pl").clinics, ["FFD", "ROS/SCB"]);
  assert.deepEqual(c.find(x => x.role === "rmd").pools, [3, 4]); assert.equal(c.find(x => x.role === "rvp").pools, "all");
  const db = CP.parseProviderDb(DB);
  const seed = CP.contactSeed(db, [{ name: "Dr. New Hire", num: 3 }], []);
  assert.ok(seed.some(r => r[0] === "Provider" && r[1] === "Dr. New Hire"));
  assert.deepEqual(seed.filter(r => r[0] === "Clinic").map(r => r[2]), ["SAC", "FFD", "ROS/SCB"]);
  assert.equal(seed.filter(r => r[0] === "RMD").length, 1);
  const again = CP.contactSeed(db, [], c);
  assert.deepEqual(again.map(r => r[0] + " " + r[2]), ["Clinic ROS/SCB", "Practice Lead SAC"], "only the missing clinic and Practice Lead rows");
});
test("coverageEmail: covered list, buddy days, recipients, template", () => {
  const sat = S("2026-11-14"), db = CP.parseProviderDb(DB), contacts = CP.parseContacts(CONTACTS);
  const rows = [
    { name: "Dr. Ada Lark", codes: ["", "", "", "", "P", "", ""] },          // on call, out Wed
    { name: "NP Bo Wren", codes: ["", "", "L", "L", "L", "L", "L"] },
    { name: "Dr. Cy Moss", codes: ["P", "", "", "1/2 Day P", "", "", "P"] }, // Sat ignored
    { name: "NP Di Fern", codes: ["", "", "", "", "", "", "O"] }
  ];
  const tpl = ["Please Copy RMD, RVP and clinicians", "Copy template and right-click to \"Paste Special\" - \"Keep Text Only\"", "Hello,", "This message is to notify you that you are scheduled to be on call for the upcoming week, covering Saturday through Friday:", "The current PTO logged for this period is as follows:", "***(Paste screen shot of filtered call pool)**", "Please confirm receipt."];
  const m = CP.coverageEmail({ num: 3, sat, onCall: "Dr. Ada Lark", rows, db, contacts, template: tpl });
  assert.deepEqual(m.covers, ["NP Bo Wren: Leave Mon 11/16 to Fri 11/20", "Dr. Cy Moss: ½ day PTO Tue 11/17; PTO Fri 11/20"]);
  assert.equal(m.buddyLine, "Your buddy, NP Bo Wren, covers Wed 11/18 (your PTO) and Fri 11/20 (your day off).");
  assert.ok(m.warnings.some(w => w.includes("on call but out Wed 11/18 (PTO)")));
  assert.deepEqual(m.to, ["alark@example.org"]);
  assert.deepEqual(m.cc, ["bwren@example.org", "sac@example.org", "plead@example.org", "ffd@example.org", "cmoss@example.org", "rmd@example.org", "rvp@example.org"]);
  assert.deepEqual(m.missing, ["RDNP for Call Pool 3"]);
  assert.equal(m.subject, "On-call coverage: Call Pool 3, Sat 11/14 to Fri 11/20");
  assert.ok(!m.text.includes("Paste") && !m.text.includes("Please Copy"));
  assert.ok(m.text.includes("covering Saturday through Friday: Sat 11/14 to Fri 11/20."));
  assert.ok(m.text.includes("as follows:\n\n• NP Bo Wren: Leave Mon 11/16 to Fri 11/20\n• Dr. Cy Moss"));
  assert.ok(m.text.endsWith("Please confirm receipt."));
  assert.ok(m.html.includes("<li>NP Bo Wren: Leave Mon 11/16 to Fri 11/20</li>") && m.html.includes("<p>Hello,</p>"));
});
test("coverageEmail: nobody out, no contacts table, default template", () => {
  const sat = S("2026-11-14"), db = CP.parseProviderDb(DB);
  const m = CP.coverageEmail({ num: 3, sat, onCall: "NP Bo Wren", rows: [{ name: "NP Bo Wren", codes: [] }], db, contacts: null, template: null });
  assert.deepEqual([m.to, m.cc, m.missing, m.buddyLine], [[], [], [], ""]);
  assert.ok(m.text.includes("No PTO or leave is logged for Call Pool 3 this week."));
  assert.ok(m.text.includes("logged in Shifts for this period is as follows:\n\nNo PTO"));
  const u = CP.coverageEmail({ num: 3, sat, onCall: "Dr. Zed Unknown", rows: [{ name: "Dr. Cy Moss", codes: ["", "", "P"] }], db, contacts: CP.parseContacts(CONTACTS), template: null });
  assert.ok(u.warnings[0].includes("isn't in Provider Database") && u.missing.includes("Dr. Zed Unknown"));
});
test("draftUrl and sentText", () => {
  const m = { to: ["a@x.org"], cc: ["b@x.org", "c@x.org"], subject: "On-call coverage: Call Pool 3", text: "Hello,\n\n• A & B" };
  assert.equal(CP.draftUrl(m, "app"), "mailto:a@x.org?cc=b%40x.org%3Bc%40x.org&subject=On-call%20coverage%3A%20Call%20Pool%203&body=Hello%2C%0A%0A%E2%80%A2%20A%20%26%20B");
  assert.ok(CP.draftUrl(m, "web").startsWith("https://outlook.office.com/mail/deeplink/compose?to=a%40x.org&cc=b%40x.org%2Cc%40x.org&subject="));
  assert.equal(CP.sentText(new Date(2026, 10, 13)), "Yes 11.13.26");
});

/* ---- import, limits, coverage flags ---- */
const CSV = [
  '"Clinician","Work email","Job title","PTO start date","PTO end date","Request hours","Approval / cancellation status","Current hours before future requests","Submitted at","Request"',
  '"Ada Lark","alark@example.com","Physician","2026-11-02","2026-11-06","40.0","Approved","","2026-10-01T10:00:00Z","Nov 2-6 PTO"',
  '"Bo Wren","bwren@example.com","PMHNP","2026-11-04","2026-11-04","4.0","Approved","","2026-10-02T10:00:00Z","Nov 4 PTO"',
  '"Cy Moss","cmoss@example.com","Physician","2026-11-03","2026-11-04","16.0","Approved","","2026-10-05T10:00:00Z","Nov 3-4 PTO"',
  '"Cy Moss","cmoss@example.com","Physician","2026-11-09","2026-11-09","8.0","Canceled","","2026-10-05T11:00:00Z","Nov 9 PTO"',
  '"Zed Quill","zquill@example.com","RN","2026-11-02","2026-11-02","8.0","Approved","","2026-10-05T10:00:00Z","Nov 2 PTO"',
  '"Amy Lark","amylark@example.com","RN","2026-11-02","2026-11-02","8.0","Approved","","2026-10-05T10:00:00Z","Nov 2 PTO"'
].join("\r\n");

test("parseCsv handles quotes, commas and CRLF", () => {
  assert.deepEqual(CP.parseCsv('a,"b, c","d ""e"""\r\n1,2,3\r\n'), [["a", "b, c", 'd "e"'], ["1", "2", "3"]]);
});

test("readExport finds the columns and statuses", () => {
  const r = CP.readExport(CSV);
  assert.equal(r.error, "");
  assert.equal(r.requests.length, 6);
  const a = r.requests[0];
  assert.deepEqual([a.name, a.email, a.start, a.end, a.hours, a.status], ["Ada Lark", "alark@example.com", S("2026-11-02"), S("2026-11-06"), 40, "approved"]);
  assert.equal(r.requests[3].status, "canceled");
  assert.match(CP.readExport('"Who","When"\n"x","y"').error, /Clinician/);
});

test("requestType: under 6 hours a weekday is a half day", () => {
  assert.equal(CP.requestType({ start: S("2026-11-04"), end: S("2026-11-04"), hours: 4 }), "half");
  assert.equal(CP.requestType({ start: S("2026-11-04"), end: S("2026-11-04"), hours: 7 }), "pto");
  assert.equal(CP.requestType({ start: S("2026-11-02"), end: S("2026-11-06"), hours: 40 }), "pto");
  assert.equal(CP.requestType({ start: S("2026-11-02"), end: S("2026-11-03"), hours: 8 }), "half");
});

const SECS = CP.parseSections(["PTO Log", "", "Call Pool 1", "", "Providers:", "Dr. Ada Lark", "NP Bo Wren", "Dr. Cy Moss", "NP Di Fern", "Employee"]);
const PROVS = CP.providers(SECS);
const grid = init => { const g = new Map(Object.entries(init || {})); return { codeAt: (row, s) => g.get(row + "|" + s) || "", g }; };

test("matchProviders: full name, then last name + first-name prefix, never last name alone", () => {
  assert.deepEqual(CP.matchProviders(PROVS, { name: "Ada Lark" }).map(p => p.row), [6]);
  assert.deepEqual(CP.matchProviders(PROVS, { name: "A. Lark" }).map(p => p.row), [6]);
  assert.deepEqual(CP.matchProviders(PROVS, { name: "Adaline Lark" }).map(p => p.row), [6]);
  assert.deepEqual(CP.matchProviders(PROVS, { name: "Amy Lark" }), []);
  assert.deepEqual(CP.matchProviders(PROVS, { name: "Zed Lark" }), []);
  const contacts = [{ role: "provider", name: "NP Bo Wren", email: "bo@example.com", clinics: [], pools: [] }];
  assert.deepEqual(CP.matchProviders(PROVS, { name: "Robert Wrenfield", email: "bo@example.com" }, contacts).map(p => p.row), [7]);
});

test("planImport writes approved days, clears canceled ones, keeps H/O/L/C", () => {
  const r = CP.readExport(CSV);
  const { codeAt } = grid({ ["6|" + S("2026-11-05")]: "H", ["8|" + S("2026-11-09")]: "P", ["8|" + S("2026-11-04")]: "L" });
  const p = CP.planImport({ requests: r.requests.filter(q => q.name !== "Amy Lark"), provs: PROVS, codeAt, minDate: S("2026-08-01"), maxDate: S("2027-06-30") });
  const at = (row, iso) => (p.changes.find(c => c.row === row && c.serial === S(iso)) || {}).to;
  assert.equal(at(6, "2026-11-02"), "P"); assert.equal(at(6, "2026-11-05"), undefined); // holiday kept
  assert.equal(at(7, "2026-11-04"), "1/2 Day P");
  assert.equal(at(8, "2026-11-03"), "P"); assert.equal(at(8, "2026-11-04"), undefined); // leave kept
  assert.equal(at(8, "2026-11-09"), ""); // canceled request clears
  assert.equal(p.marks, 6); assert.equal(p.clears, 1); assert.equal(p.kept.length, 2);
  assert.deepEqual(p.unmatched.map(u => u.name), ["Zed Quill"]);
  assert.deepEqual(CP.changeRuns(p.changes.filter(c => c.row === 6)), [{ row: 6, start: S("2026-11-02"), values: ["P", "P", "P"] }, { row: 6, start: S("2026-11-06"), values: ["P"] }]);
  // an approved request on the same day as a canceled one wins
  const both = CP.planImport({ requests: [{ id: 1, name: "Cy Moss", start: S("2026-11-09"), end: S("2026-11-09"), hours: 8, status: "canceled", submitted: 1 }, { id: 2, name: "Cy Moss", start: S("2026-11-09"), end: S("2026-11-09"), hours: 8, status: "approved", submitted: 2 }], provs: PROVS, codeAt: () => "", minDate: 0, maxDate: 1e9 });
  assert.deepEqual(both.changes.map(c => c.to), ["P"]);
});

test("limits default to on, max 2, cover 2", () => {
  const L = CP.limitsOf(null);
  assert.deepEqual(CP.poolLimit(L, 3), { on: true, max: 2 }); assert.equal(L.cover, 2);
  const M = CP.limitsOf({ pools: { 1: { on: false, max: 1 } }, cover: 3 });
  assert.deepEqual(CP.poolLimit(M, 1), { on: false, max: 1 }); assert.equal(M.cover, 3);
});

test("coverageFlags: on-call conflict, over limit (latest asked), support > 2, no cover", () => {
  const mon = S("2026-11-02"), g = new Map();
  const set = (row, s, v) => g.set(row + "|" + s, v);
  // Mon: Bo, Cy, Di out (3 > 2); Ada on call covers 3
  [7, 8, 9].forEach(r => set(r, mon, "P"));
  // Tue: Ada (on call) out; buddy Bo covers Cy and Ada
  set(6, mon + 1, "P"); set(8, mon + 1, "P");
  // Wed: Ada and buddy Bo out -> no one covering
  set(6, mon + 2, "L"); set(7, mon + 2, "P");
  const db = [{ name: "Dr. Ada Lark", num: 1, clinic: "", buddy: "Bo Wren", offDays: [], buddyDays: [], exempt: false }];
  const rank = (row) => ({ 7: 3, 8: 1, 9: 2 }[row] || 0);
  const fl = CP.coverageFlags({ sections: SECS, from: mon, to: mon + 4, codeAt: (r, s) => g.get(r + "|" + s) || "", onCallAt: () => "Dr. Ada Lark", db, limits: null, rank });
  assert.equal(fl.over.length, 1); assert.deepEqual(fl.over[0].extra, ["NP Bo Wren"]);
  assert.equal(fl.support.length, 1); assert.equal(fl.support[0].by, "Dr. Ada Lark"); assert.equal(fl.support[0].covered.length, 3);
  assert.deepEqual(fl.conflict.map(c => c.serial), [mon + 1, mon + 2]);
  assert.equal(fl.nocover.length, 1); assert.equal(fl.nocover[0].serial, mon + 2);
  const off = CP.coverageFlags({ sections: SECS, from: mon, to: mon, codeAt: (r, s) => g.get(r + "|" + s) || "", onCallAt: () => "Dr. Ada Lark", db, limits: { pools: { 1: { on: false, max: 2 } }, cover: 3 } });
  assert.equal(off.over.length, 0); assert.equal(off.support.length, 0);
  const txt = CP.flagText("support", CP.groupFlags(fl.support)[0]);
  assert.match(txt, /^Call Pool 1: Dr\. Ada Lark would cover 3 people Mon 11\/2 .*additional support/);
});

test("groupFlags joins the same flag across a weekend", () => {
  const f = s => ({ pool: "Call Pool 1", num: 1, serial: s, key: "k" });
  const g = CP.groupFlags([f(S("2026-11-05")), f(S("2026-11-06")), f(S("2026-11-09")), f(S("2026-11-11"))]);
  assert.deepEqual(g.map(x => x.when), ["Thu 11/5 to Mon 11/9", "Wed 11/11"]);
});

test("findWeekColumns reads the weeks by header, anywhere on Settings", () => {
  const v = [["", "", "", ""], ["", "Notes", "Week Start Date (Mon)", "Coverage Week Range"], ["", "", S("2026-10-26"), "10/24-10/30"], ["", "", S("2026-11-02"), "10/31-11/06"], ["", "", "", ""], ["", "x", "", ""]];
  const f = CP.findWeekColumns(v);
  assert.deepEqual([f.monCol, f.labelCol, f.first, f.last], [2, 3, 2, 3]);
  assert.deepEqual(f.weeks, [{ label: "10/24-10/30", mon: S("2026-10-26") }, { label: "10/31-11/06", mon: S("2026-11-02") }]);
  assert.equal(CP.findWeekColumns([["Week Start Date"], [46000]]), null);
  const fx = CP.FORMULAS.pto(6, 4, { label: "Settings!$D$3:$D$4", mon: "Settings!$C$3:$C$4" });
  assert.ok(fx.includes('XLOOKUP(wk, Settings!$D$3:$D$4, Settings!$C$3:$C$4, "")') && !fx.includes("Cov_Wk_Range"));
  assert.ok(CP.isOurs(CP.FORMULAS.leave(6, 4, { label: "A", mon: "B" }), "leave"));
});

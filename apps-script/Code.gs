/* ===== UMass Fee Bridge: Google Sheet backend =====
 * Setup (once):
 *   1. In your Google Sheet: Extensions > Apps Script. Paste this whole file into Code.gs and save.
 *   2. Choose the function "setup" in the toolbar and click Run. Approve the permissions.
 *      This creates the tabs and a daily reminder job for committed sponsors.
 *      (Optional) Run "seedDemo" to add the fictional example data.
 *   3. Deploy > New deployment > type "Web app". Execute as: Me. Who has access: Anyone. Deploy.
 *   4. Copy the Web app URL (ends in /exec) into config.js on the website.
 * After you edit this file later: Deploy > Manage deployments > edit > Version: New version.
 * Only you can open the Sheet. The website only receives public fields (see pubApp in the shared rules).
 */
var SITE_URL = "https://kyatha.github.io/Fee_sponsorships/";
var PHOTO_FOLDER = "UMass Fee Bridge applicant photos";
var PROOF_FOLDER = "UMass Fee Bridge waiver proof (private)";
var SEND_EMAILS = true;   // set to false to stop all emails (they come from your Gmail; ~100/day limit on free accounts)

function setup() {
  var ss = SpreadsheetApp.getActive();
  Object.keys(TABLES).forEach(function (name) {
    var sh = ss.getSheetByName(name) || ss.insertSheet(name);
    sh.getRange(1, 1, 1, TABLES[name].length).setValues([TABLES[name]]).setFontWeight("bold");
    sh.setFrozenRows(1);
  });
  // Applications made before email verification existed count as verified.
  var apps = sheetDb().table("Applications");
  apps.all().forEach(function (o) { if (!o.verified) { o.verified = "true"; apps.save(o); } });
  var lg = ss.getSheetByName("Log") || ss.insertSheet("Log");
  lg.getRange(1, 1, 1, 4).setValues([["time", "appNo", "event", "detail"]]).setFontWeight("bold");
  lg.setFrozenRows(1);
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === "dailyReminders") ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("dailyReminders").timeBased().everyDays(1).atHour(9).create();
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === "expireTick") ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger("expireTick").timeBased().everyMinutes(10).create();
}

function seedDemo() {
  var db = sheetDb(), seed = seedData(Date.now());
  Object.keys(seed).forEach(function (name) { seed[name].forEach(function (o) { db.table(name).add(o); }); });
}

/* Runs every morning: releases expired holds and pools, and sends season reminders to committed sponsors. */
function dailyReminders() {
  var db = sheetDb();
  expireHolds(db);
  remind(db);
  var due = poolsToTopUp(db);
  if (due.length && SEND_EMAILS) {
    var lines = due.map(function (p) { return "- " + p.name + " (" + p.appNo + "), deadline " + p.deadline + ": $" + p.left + " left"; }).join("\n");
    try { MailApp.sendEmail(Session.getEffectiveUser().getEmail(), "Top up " + due.length + " pool" + (due.length > 1 ? "s" : "") + " from the general fund", "These pools haven't filled and their deadline is today or tomorrow:\n\n" + lines + "\n\nGeneral fund received so far: $" + fundTotal(db) + ". Ask the Foundation to cover what's left from the fund, then add a row in the Pledges tab for that applicant with sponsorName \"General fund\", the amount, and status paid."); } catch (e) {}
  }
}

/* Every 10 minutes: release pledges past their 24 hours and pools past 7 days. */
function expireTick() {
  var lock = LockService.getScriptLock(); lock.waitLock(30000);
  try { expireHolds(sheetDb()); CacheService.getScriptCache().remove("list"); } finally { lock.releaseLock(); }
}

/* Lookups don't change anything, so they skip the lock, and the public list is cached for a minute. */
var READ_ONLY = { list: 1, pledgeLookup: 1, track: 1, commitLookup: 1 };
function doPost(e) {
  var req, cache = CacheService.getScriptCache();
  try { req = JSON.parse(e.postData.contents); } catch (err) { return json({ ok: false, error: "Bad request." }); }
  delete req._ro;
  if (READ_ONLY[req.action]) {
    try {
      if (req.action === "list") {
        var hit = cache.get("list");
        if (hit) { var o = JSON.parse(hit); o.now = Date.now(); return json(o); }
      }
      req._ro = true;
      var out = Object.assign({ ok: true }, handle(req, sheetDb()));
      if (req.action === "list") { try { cache.put("list", JSON.stringify(out), 60); } catch (ce) {} }
      return json(out);
    } catch (err) { return json({ ok: false, error: String(err && err.message || err) }); }
  }
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try { return json(Object.assign({ ok: true }, handle(req, sheetDb()))); }
  catch (err) { return json({ ok: false, error: String(err && err.message || err) }); }
  finally { cache.remove("list"); lock.releaseLock(); }
}
function doGet() { return doPost({ postData: { contents: '{"action":"list"}' } }); }
function json(o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); }

function sheetDb() {
  var ss = SpreadsheetApp.getActive(), cache = {};
  // Everything is stored as plain text: typed text can't become a formula, and dates and IDs stay as typed.
  function safe(x) { var s = x === undefined || x === null ? "" : String(x); return s === "" ? "" : "'" + s; }
  function table(name) {
    if (cache[name]) return cache[name];
    var cols = TABLES[name], sh = ss.getSheetByName(name), v = sh.getDataRange().getDisplayValues(), h = v.shift();
    var list = v.map(function (r, i) { var o = { _row: i + 2 }; h.forEach(function (k, j) { o[k] = r[j]; }); return o; })
      .filter(function (o) { return o[cols[0]]; });
    function rowOf(o) { return cols.map(function (k) { return safe(o[k]); }); }
    return cache[name] = {
      all: function () { return list; },
      save: function (o) { sh.getRange(o._row, 1, 1, cols.length).setValues([rowOf(o)]); },
      add: function (o) { sh.appendRow(rowOf(o)); o._row = sh.getLastRow(); list.push(o); }
    };
  }
  return {
    table: table,
    now: function () { return Date.now(); },
    site: SITE_URL,
    log: function (no, ev, d) { ss.getSheetByName("Log").appendRow([new Date().toISOString(), safe(no), ev, safe(d)]); },
    /* Photos are saved to a Drive folder that only you own, shared view-only by link so the site can show them. */
    savePhoto: function (a, dataUrl) {
      var it = DriveApp.getFoldersByName(PHOTO_FOLDER), folder = it.hasNext() ? it.next() : DriveApp.createFolder(PHOTO_FOLDER);
      var f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(dataUrl.split(",")[1]), "image/jpeg", a.appNo + ".jpg"));
      try { f.setSharing(DriveApp.Access.ANYONE_WITH_LINK, DriveApp.Permission.VIEW); }
      catch (e) { ss.getSheetByName("Log").appendRow([new Date().toISOString(), safe(a.appNo), "photo sharing failed", safe(String(e))]); }
      try { if (SEND_EMAILS) MailApp.sendEmail(Session.getEffectiveUser().getEmail(), "Photo to review: " + a.name, a.name + " (" + a.appNo + ") added a photo: " + f.getUrl() + "\n\nTo show it on the site, type yes in the photoOk column of the Applications tab. To reject it, clear the photo cell."); } catch (e) {}
      return "https://lh3.googleusercontent.com/d/" + f.getId() + "=w400";
    },
    /* Decline emails stay private: not shared with anyone, only you can open them from the waiverProof column. */
    saveProof: function (a, p) {
      var it = DriveApp.getFoldersByName(PROOF_FOLDER), folder = it.hasNext() ? it.next() : DriveApp.createFolder(PROOF_FOLDER);
      var f = folder.createFile(Utilities.newBlob(Utilities.base64Decode(p.data.split(",")[1]), p.type, a.appNo + " waiver proof." + PROOF_TYPES[p.type]));
      return f.getUrl();
    },
    removePhoto: function (url) {
      var m = /(?:id=|\/d\/)([\w-]+)/.exec(url || ""); if (!m) return;
      try { DriveApp.getFileById(m[1]).setTrashed(true); } catch (e) {}
    },
    mail: function (to, subject, body) {
      if (!SEND_EMAILS || String(to).indexOf("@example.com") > 0) return;
      try { MailApp.sendEmail({ to: to, subject: subject, body: body + "\n\nUMass Fee Bridge (independent, not affiliated with UMass Amherst)", name: "UMass Fee Bridge" }); }
      catch (e) { ss.getSheetByName("Log").appendRow([new Date().toISOString(), "", "email failed", safe(to + " " + e)]); }
    }
  };
}

/* ===== Shared rules: the same code runs in Google Apps Script (Sheet mode) and in the browser (preview mode). ===== */
var MAX_WORDS = 200;           // longest statement allowed
var FEE = 90;                    // UMass Amherst graduate application fee, USD
var MIN_SHARE = 5;               // smallest pool contribution, USD
var HOLD_MS = 24 * 3600e3;       // time to pay once a fee is fully pledged
var CONFIRM_MS = 7 * 24 * 3600e3; // a paid fee counts as confirmed if the applicant hasn't confirmed within 7 days
var POOL_MS = 7 * 24 * 3600e3;   // time for a pool to fill before its pledges are released

var TABLES = {
  Applications: ["id", "appNo", "createdAt", "name", "email", "umassId", "country", "field", "program", "level", "deadline", "waiver", "statement", "status", "paidAt", "releases", "verified", "verifyCode", "confirmedAt", "payLink", "stage", "photo", "photoOk", "waiverRef", "waiverProof"],
  Pledges: ["code", "appId", "createdAt", "sponsorName", "sponsorEmail", "sponsorAnon", "amount", "status", "dueAt", "payMethod", "payRef", "paidAt"],
  Sponsors: ["code", "createdAt", "name", "email", "anon", "students", "cycles", "prefField", "prefCountry", "status", "reminded"]
};
/* Applicants from any country can apply. Sponsors can filter by region or country. */
var REGIONS = {"Africa": ["Algeria", "Angola", "Benin", "Botswana", "Burkina Faso", "Burundi", "Cabo Verde", "Cameroon", "Central African Republic", "Chad", "Comoros", "Democratic Republic of the Congo", "Republic of the Congo", "Côte d'Ivoire", "Djibouti", "Egypt", "Equatorial Guinea", "Eritrea", "Eswatini", "Ethiopia", "Gabon", "The Gambia", "Ghana", "Guinea", "Guinea-Bissau", "Kenya", "Lesotho", "Liberia", "Libya", "Madagascar", "Malawi", "Mali", "Mauritania", "Mauritius", "Morocco", "Mozambique", "Namibia", "Niger", "Nigeria", "Rwanda", "São Tomé and Príncipe", "Senegal", "Seychelles", "Sierra Leone", "Somalia", "South Africa", "South Sudan", "Sudan", "Tanzania", "Togo", "Tunisia", "Uganda", "Zambia", "Zimbabwe"], "Americas": ["Antigua and Barbuda", "Argentina", "Bahamas", "Barbados", "Belize", "Bolivia", "Brazil", "Canada", "Chile", "Colombia", "Costa Rica", "Cuba", "Dominica", "Dominican Republic", "Ecuador", "El Salvador", "Grenada", "Guatemala", "Guyana", "Haiti", "Honduras", "Jamaica", "Mexico", "Nicaragua", "Panama", "Paraguay", "Peru", "Puerto Rico", "Saint Kitts and Nevis", "Saint Lucia", "Saint Vincent and the Grenadines", "Suriname", "Trinidad and Tobago", "United States", "Uruguay", "Venezuela"], "Asia": ["Afghanistan", "Armenia", "Azerbaijan", "Bahrain", "Bangladesh", "Bhutan", "Brunei", "Cambodia", "China", "Cyprus", "Georgia", "Hong Kong", "India", "Indonesia", "Iran", "Iraq", "Israel", "Japan", "Jordan", "Kazakhstan", "Kuwait", "Kyrgyzstan", "Laos", "Lebanon", "Macau", "Malaysia", "Maldives", "Mongolia", "Myanmar", "Nepal", "North Korea", "Oman", "Pakistan", "Palestine", "Philippines", "Qatar", "Saudi Arabia", "Singapore", "South Korea", "Sri Lanka", "Syria", "Taiwan", "Tajikistan", "Thailand", "Timor-Leste", "Turkey", "Turkmenistan", "United Arab Emirates", "Uzbekistan", "Vietnam", "Yemen"], "Europe": ["Albania", "Andorra", "Austria", "Belarus", "Belgium", "Bosnia and Herzegovina", "Bulgaria", "Croatia", "Czechia", "Denmark", "Estonia", "Finland", "France", "Germany", "Greece", "Hungary", "Iceland", "Ireland", "Italy", "Kosovo", "Latvia", "Liechtenstein", "Lithuania", "Luxembourg", "Malta", "Moldova", "Monaco", "Montenegro", "Netherlands", "North Macedonia", "Norway", "Poland", "Portugal", "Romania", "Russia", "San Marino", "Serbia", "Slovakia", "Slovenia", "Spain", "Sweden", "Switzerland", "Ukraine", "United Kingdom", "Vatican City"], "Oceania": ["Australia", "Fiji", "Kiribati", "Marshall Islands", "Micronesia", "Nauru", "New Zealand", "Palau", "Papua New Guinea", "Samoa", "Solomon Islands", "Tonga", "Tuvalu", "Vanuatu"]};
var COUNTRIES = Object.keys(REGIONS).reduce(function (a, r) { return a.concat(REGIONS[r]); }, []).sort(function (a, b) { return a.localeCompare(b); });
function regionOf(c) { for (var r in REGIONS) if (REGIONS[r].indexOf(c) >= 0) return r; return ""; }
function prefMatches(pref, country) { return !!pref && (pref === country || pref === "region:" + regionOf(country)); }

var FUND_ID = "FUND";
var STAGES = { Undergraduate: ["First-year", "Transfer"], Graduate: ["Master's", "PhD", "MS/PhD"] };
var LEVELS = STAGES.Undergraduate.concat(STAGES.Graduate);
function stageOf(a) { return a.stage || "Graduate"; }
function levelLabel(a) { return stageOf(a) === "Undergraduate" ? a.level + " undergrad" : a.level; }
var ALPH = "ABCDEFGHJKLMNPQRSTUVWXYZ23456789";
function rnd(n) { var s = ""; for (var i = 0; i < n; i++) s += ALPH[Math.floor(Math.random() * ALPH.length)]; return s; }
function wordCount(t) { return (String(t || "").trim().match(/\S+/g) || []).length; }
function lc(s) { return String(s || "").trim().toLowerCase(); }
function fail(m) { throw new Error(m); }
function yes(v) { return String(v) === "true"; }
function num(v) { return Number(v) || 0; }
function sum(list, f) { return list.reduce(function (a, x) { return a + f(x); }, 0); }
function money(n) { return "$" + Number(n).toFixed(0); }

/* A cycle is one UMass application season, September to January, named by the fall it leads to.
   Sep 2026 – Jan 2027 is the "Fall 2027" cycle. Between February and August, the next cycle is the upcoming one. */
function cycleOf(t) { var d = new Date(t), m = d.getUTCMonth() + 1, y = d.getUTCFullYear(); return m >= 2 ? y + 1 : y; }
function inSeason(t) { var m = new Date(t).getUTCMonth() + 1; return m >= 9 || m === 1; }
function matchesCycle(s, c) { return s.status === "active" && (s.cycles === "every" || num(s.cycles) === c); }

function pledgesFor(db, appId) { return db.table("Pledges").all().filter(function (p) { return p.appId === appId && p.status !== "released"; }); }
function poolOf(db, app) {
  var ps = pledgesFor(db, app.id);
  var committed = sum(ps, function (p) { return num(p.amount); }), paid = sum(ps.filter(function (p) { return p.status === "paid"; }), function (p) { return num(p.amount); });
  var held = ps.filter(function (p) { return p.status === "held"; }), due = ps.filter(function (p) { return p.status === "due"; });
  var start = held.length ? Math.min.apply(null, held.map(function (p) { return num(p.createdAt); })) : 0;
  return {
    committed: committed, paid: paid, left: Math.max(0, FEE - committed),
    endsAt: start ? start + POOL_MS : 0,
    dueBy: due.length ? Math.min.apply(null, due.map(function (p) { return num(p.dueAt); })) : 0,
    contributors: ps.map(function (p) { return { name: yes(p.sponsorAnon) ? "" : p.sponsorName, amount: num(p.amount), status: p.status }; })
  };
}
function statusOf(pool) { return pool.paid >= FEE ? "paid" : pool.committed >= FEE ? "funding" : pool.committed > 0 ? "pooling" : "open"; }

/* What anyone can see. Emails, UMass applicant IDs, application numbers and codes never leave through here. */
function pubApp(db, a) {
  var pool = poolOf(db, a), st = statusOf(pool);
  if (st === "paid" && a.confirmedAt) st = "confirmed";
  return { id: a.id, name: a.name, country: a.country, field: a.field, program: a.program, level: a.level, stage: stageOf(a), levelLabel: levelLabel(a), photo: photoShown(a) ? photoUrl(a.photo) : "", deadline: a.deadline,
    waiver: a.waiver, statement: a.statement, region: regionOf(a.country), status: st, pool: pool, releases: num(a.releases), paidAt: num(a.paidAt) };
}
/* Applicants may paste the third-party payment link from their UMass portal. Only umass.edu links are accepted. */
function cleanLink(u) {
  u = String(u || "").trim(); if (!u) return "";
  if (u.length > 600 || !/^https:\/\/([a-z0-9-]+\.)*umass\.edu(\/|\?|$)/i.test(u)) fail("The payment link must be the one from your UMass application portal (it starts with https:// and is on umass.edu).");
  return u;
}
/* Thank-you wall: everyone who has paid, grouped by email. Only names leave here, never emails or who they paid for. */
function wallOf(pledges) {
  var by = {}, total = 0;
  pledges.filter(function (p) { return p.status === "paid"; }).forEach(function (p) {
    var k = lc(p.sponsorEmail) || p.code, d = by[k] || (by[k] = { name: "", first: num(p.paidAt) });
    if (!yes(p.sponsorAnon) && String(p.sponsorName || "").trim()) d.name = String(p.sponsorName).trim();
    d.first = Math.min(d.first || num(p.paidAt), num(p.paidAt)); total += num(p.amount);
  });
  var all = Object.keys(by).map(function (k) { return by[k]; });
  return { names: all.filter(function (d) { return d.name; }).sort(function (a, b) { return a.first - b.first; }).map(function (d) { return d.name; }),
    anon: all.filter(function (d) { return !d.name; }).length, sponsors: all.length, total: total };
}
/* Optional applicant photo: a small square JPEG made in the browser. On the live site it shows only after the organiser types "yes" in the photoOk column. */
function cleanPhoto(p) {
  p = String(p || ""); if (!p) return "";
  if (p.length > 120000 || !/^data:image\/jpeg;base64,[A-Za-z0-9+\/=]+$/.test(p)) fail("That photo didn't upload properly. Try another image.");
  return p;
}
/* Waiver proof (the decline email as a PDF or picture). Private: kept in the organiser's Drive, never shown on the site. */
var PROOF_TYPES = { "application/pdf": "pdf", "image/jpeg": "jpg", "image/png": "png" };
function cleanProof(p) {
  p = p || {}; var m = /^data:([\w\/.+-]+);base64,([A-Za-z0-9+\/=]+)$/.exec(String(p.data || ""));
  if (!m || !PROOF_TYPES[m[1]]) fail("Upload the decline email as a PDF, JPG or PNG file.");
  if (p.data.length > 5600000) fail("That file is too big. Keep it under 4 MB.");
  return { type: m[1], data: p.data, name: String(p.name || "proof").replace(/[^\w .()-]/g, "").slice(0, 80) || "proof" };
}
function waiverDeclined(w) { return /declined/i.test(String(w || "")); }
function photoUrl(u) { var m = /drive\.google\.com\/(?:thumbnail\?id=|file\/d\/|open\?id=|uc\?(?:export=view&)?id=)([\w-]+)/.exec(String(u)); return m ? "https://lh3.googleusercontent.com/d/" + m[1] + "=w400" : u; }
function photoShown(a) { return !!a.photo && /^(yes|y|ok|true)$/i.test(String(a.photoOk || "").trim()); }
function setPhoto(db, a, data) {
  var p = cleanPhoto(data);
  if (a.photo) db.removePhoto(a.photo);
  a.photo = p ? db.savePhoto(a, p) : ""; a.photoOk = p && db.demo ? "yes" : "";
  db.log(a.appNo, p ? "photo added, waiting for review" : "photo removed", "");
}
function isLive(a) { return yes(a.verified); }
function pledgeView(db, p) {
  var a = db.table("Applications").all().filter(function (x) { return x.id === p.appId; })[0];
  var v = { code: p.code, amount: num(p.amount), status: p.status, createdAt: num(p.createdAt), dueAt: num(p.dueAt),
    payMethod: p.payMethod, payRef: p.payRef, anon: yes(p.sponsorAnon), app: a ? pubApp(db, a) : null };
  if (a && (p.status === "due" || p.status === "paid") && num(p.amount) >= FEE) { v.appNo = a.appNo; v.umassId = a.umassId; if (a.payLink) v.payLink = a.payLink; }
  return v;
}
function usedThisCycle(db, email, c) {
  return sum(db.table("Pledges").all().filter(function (p) { return lc(p.sponsorEmail) === lc(email) && p.status !== "released" && cycleOf(num(p.createdAt)) === c; }),
    function (p) { return num(p.amount); }) / FEE;
}
function commitmentOf(db, email, c) {
  return db.table("Sponsors").all().filter(function (s) { return lc(s.email) === lc(email) && matchesCycle(s, c); })[0];
}
function sponsorView(db, s) {
  var c = cycleOf(db.now());
  return { code: s.code, name: s.name, anon: yes(s.anon), students: num(s.students), cycles: s.cycles, prefField: s.prefField, prefCountry: s.prefCountry,
    status: s.status, cycle: c, used: Math.round(usedThisCycle(db, s.email, c) * 10) / 10, countsThisCycle: matchesCycle(s, c) };
}

function trackView(db, a) { var v = pubApp(db, a); v.appNo = a.appNo; v.payLink = a.payLink || ""; v.photo = a.photo || ""; v.photoStatus = !a.photo ? "none" : photoShown(a) ? "shown" : "review"; v.verified = yes(a.verified); if (!v.verified) v.status = "unverified"; return v; }
function sendCode(db, a) {
  db.mail(a.email, "Your UMass Fee Bridge verification code: " + a.verifyCode,
    "Hi " + a.name.split(" ")[0] + ",\n\nYour verification code is " + a.verifyCode + ". Enter it on the site to put your request on the sponsor board.\n\nYour application number is " + a.appNo + ". Keep it private.\n\n" + db.site + "#track");
}
function syncApp(db, a) {
  var st = statusOf(poolOf(db, a));
  if (a.status !== st) { a.status = st; if (st === "paid") a.paidAt = db.now(); db.table("Applications").save(a); }
}
function releasePledge(db, p, why) {
  var a = db.table("Applications").all().filter(function (x) { return x.id === p.appId; })[0];
  db.log(a ? a.appNo : "", why, p.code + " " + money(p.amount));
  p.status = "released"; db.table("Pledges").save(p);
  if (a) { a.releases = num(a.releases) + 1; db.table("Applications").save(a); syncApp(db, a); }
}
function expireHolds(db) {
  var t = db.now(), P = db.table("Pledges");
  P.all().forEach(function (p) { if (p.status === "due" && t >= num(p.dueAt)) releasePledge(db, p, "released: not paid within 24 hours"); });
  db.table("Applications").all().forEach(function (a) {
    if (a.status === "paid" && !a.confirmedAt && num(a.paidAt) && t - num(a.paidAt) >= CONFIRM_MS) {
      a.confirmedAt = t; db.table("Applications").save(a); db.log(a.appNo, "confirmed automatically after 7 days", "");
    }
  });
  db.table("Applications").all().forEach(function (a) {
    var pool = poolOf(db, a), closeToDeadline = new Date(a.deadline + "T23:59:59Z").getTime() - t < 2 * 864e5;
    if (pool.endsAt && (t >= pool.endsAt || closeToDeadline)) {
      pledgesFor(db, a.id).filter(function (p) { return p.status === "held"; }).forEach(function (p) {
        releasePledge(db, p, "released: pool didn't fill in time");
        db.mail(p.sponsorEmail, "Your pledge for " + a.name + " was released",
          "The pool for " + a.name + "'s UMass Amherst application fee didn't fill in time, so your " + money(p.amount) + " pledge (" + p.code + ") was released. Nothing was charged.");
      });
    }
  });
}

function handle(req, db) {
  if (!req._ro) expireHolds(db);   // read-only lookups skip this; a 10-minute trigger keeps holds current
  var A = db.table("Applications"), P = db.table("Pledges"), S = db.table("Sponsors"), t = db.now(), act = req.action;
  function app(id) { var a = A.all().filter(function (x) { return x.id === id; })[0]; if (!a) fail("That applicant is no longer listed."); return a; }
  function appByNo() {
    var no = String(req.appNo || "").trim().toUpperCase();
    var x = A.all().filter(function (r) { return r.appNo === no && lc(r.email) === lc(req.email); })[0];
    if (!x) fail("No application matches that number and email.");
    return x;
  }
  function pledgeByCode() {
    var code = String(req.code || "").trim().toUpperCase();
    var p = P.all().filter(function (x) { return x.code === code && lc(x.sponsorEmail) === lc(req.email); })[0];
    if (!p) fail("No pledge matches that code and email.");
    return p;
  }
  function sponsorByCode() {
    var code = String(req.code || "").trim().toUpperCase();
    var s = S.all().filter(function (x) { return x.code === code && lc(x.email) === lc(req.email); })[0];
    if (!s) fail("No sponsor sign-up matches that code and email.");
    return s;
  }

  if (act === "list") {
    var c = cycleOf(t), gifts = P.all().filter(function (p) { return p.appId === FUND_ID && p.status === "paid"; });
    var promised = sum(S.all().filter(function (s) { return matchesCycle(s, c); }), function (s) { return Math.max(0, num(s.students) - usedThisCycle(db, s.email, c)); });
    return { students: A.all().filter(isLive).map(function (a) { return pubApp(db, a); }), promised: Math.floor(promised), cycle: c, inSeason: inSeason(t), now: t,
      wall: wallOf(P.all()),
      fund: { total: sum(gifts, function (p) { return num(p.amount); }), donors: gifts.sort(function (a, b) { return num(b.paidAt) - num(a.paidAt); }).slice(0, 12).map(function (p) { return { name: yes(p.sponsorAnon) ? "" : p.sponsorName, amount: num(p.amount) }; }) } };
  }
  if (act === "donate") {
    var dAmt = Math.round(num(req.amount));
    if (!(dAmt >= MIN_SHARE)) fail("The smallest donation is $" + MIN_SHARE + ".");
    if (dAmt > 5000) fail("For gifts over $5,000, please email us first.");
    if (String(req.email || "").indexOf("@") < 0) fail("Add your email so we can send your receipt.");
    if (!req.anon && !String(req.name || "").trim()) fail("Add your name, or choose to stay anonymous.");
    var g = { code: "DN-" + rnd(4), appId: FUND_ID, createdAt: t, sponsorName: String(req.name || "").trim().slice(0, 120), sponsorEmail: String(req.email).trim(),
      sponsorAnon: String(!!req.anon), amount: dAmt, status: "paid", dueAt: "", payMethod: String(req.method || "Credit card").slice(0, 40), payRef: "SIM-" + rnd(6), paidAt: t };
    P.add(g); db.log("FUND", "general fund donation (simulated)", g.code + " " + money(dAmt) + " " + g.payMethod);
    db.mail(g.sponsorEmail, "Thank you for your gift to the general fund", "Thank you for giving " + money(dAmt) + " to the UMass Fee Bridge general fund. Receipt " + g.payRef + ".\n\nWe use the fund to cover applicants who are still waiting for a sponsor, closest deadline first.\n\n" + db.site);
    return { fund: true, code: g.code, amount: dAmt, payRef: g.payRef, payMethod: g.payMethod };
  }

  if (act === "apply") {
    var d = req.data || {}, keys = ["name", "email", "umassId", "country", "field", "program", "level", "deadline", "waiver", "statement"];
    keys.forEach(function (k) { if (!String(d[k] || "").trim()) fail("Missing " + k + "."); });
    if (String(d.email).indexOf("@") < 0) fail("Check the email address.");
    var stg = String(d.stage || "").trim();
    if (!STAGES[stg]) fail("Choose undergraduate or graduate.");
    if (STAGES[stg].indexOf(String(d.level).trim()) < 0) fail(stg === "Undergraduate" ? "Choose first-year or transfer." : "Choose Master's, PhD or MS/PhD.");
    if (COUNTRIES.indexOf(String(d.country).trim()) < 0) fail("Choose your country from the list.");
    if (wordCount(d.statement) > MAX_WORDS) fail("The statement is over " + MAX_WORDS + " words.");
    if (/not applied|haven't applied|hasn't applied/i.test(String(d.waiver))) fail("Apply to UMass for a fee waiver first. If it's declined, come back and upload the decline email.");
    var proof = waiverDeclined(d.waiver) ? cleanProof(d.proof) : null;
    if (A.all().some(function (x) { return lc(x.email) === lc(d.email); })) fail("There's already an application with this email. One application per person: use Track my application to see it.");
    if (A.all().some(function (x) { return lc(x.umassId) === lc(d.umassId); })) fail("There's already an application with this UMass applicant ID. One application per person.");
    var max = A.all().reduce(function (m, r) { return Math.max(m, num(String(r.appNo).split("-")[2])); }, 4299);
    var o = { id: rnd(8), appNo: "FB-26-" + (max + 1), createdAt: t, status: "open", releases: 0, verified: "false", verifyCode: String(Math.floor(100000 + Math.random() * 900000)) };
    keys.forEach(function (k) { o[k] = String(d[k]).trim().slice(0, k === "statement" ? 2000 : 200); });
    o.payLink = cleanLink(d.payLink); o.stage = stg;
    o.waiverRef = String(d.waiverRef || "").trim().slice(0, 80);
    if (proof) o.waiverProof = db.saveProof(o, proof);
    if (d.photo) setPhoto(db, o, d.photo);
    A.add(o); db.log(o.appNo, "applied (not yet verified)", o.country + ", " + o.program);
    sendCode(db, o);
    var out = { appNo: o.appNo }; if (db.demo) out.demoCode = o.verifyCode;
    return out;
  }
  if (act === "resendCode") {
    var rc = appByNo(); if (yes(rc.verified)) fail("This email is already verified.");
    sendCode(db, rc); var r2 = {}; if (db.demo) r2.demoCode = rc.verifyCode; return r2;
  }
  if (act === "verify") {
    var va = appByNo();
    if (!yes(va.verified)) {
      if (String(req.code || "").trim() !== va.verifyCode) fail("That code doesn't match. Check the latest email from UMass Fee Bridge.");
      va.verified = "true"; A.save(va); db.log(va.appNo, "email verified", "");
      db.mail(va.email, "You're on the sponsor board", "Hi " + va.name.split(" ")[0] + ",\n\nYour email is verified and your request is now on the sponsor board. Keep your application number " + va.appNo + " private, and use it with this email to track your application.\n\n" + db.site + "#track");
      S.all().filter(function (s) { return matchesCycle(s, cycleOf(t)) && ((s.prefField && lc(va.field).indexOf(lc(s.prefField)) >= 0) || prefMatches(s.prefCountry, va.country)); })
        .forEach(function (s) { db.mail(s.email, "A new applicant matches what you asked for", va.name + " from " + va.country + " (" + levelLabel(va) + ", " + va.program + ") is looking for help with their $" + FEE + " UMass Amherst application fee.\n\n" + db.site); });
    }
    return trackView(db, va);
  }
  if (act === "setPhoto") {
    var pa = appByNo(); setPhoto(db, pa, req.photo); A.save(pa);
    return trackView(db, pa);
  }
  if (act === "setLink") {
    var la = appByNo(), st0 = pubApp(db, la).status;
    if (st0 === "paid" || st0 === "confirmed") fail("Your fee is already paid.");
    la.payLink = cleanLink(req.payLink); A.save(la); db.log(la.appNo, la.payLink ? "payment link added" : "payment link removed", "");
    return trackView(db, la);
  }
  if (act === "confirmPaid") {
    var ca = appByNo();
    if (pubApp(db, ca).status === "confirmed") return trackView(db, ca);
    if (pubApp(db, ca).status !== "paid") fail("Sponsors haven't finished paying this fee yet.");
    ca.confirmedAt = t; A.save(ca); db.log(ca.appNo, "applicant confirmed the fee was paid", "");
    return trackView(db, ca);
  }

  if (act === "pledge") {
    var a = app(req.id), pool = poolOf(db, a);
    if (!isLive(a)) fail("That applicant is no longer listed.");
    if (statusOf(pool) === "paid" || statusOf(pool) === "funding") fail("This fee is already fully pledged.");
    var amount = Math.round(num(req.amount));
    if (amount < MIN_SHARE && amount !== pool.left) fail("The smallest amount you can chip in is $" + MIN_SHARE + ".");
    if (amount > pool.left) fail("Only " + money(pool.left) + " is left on this fee.");
    if (String(req.email || "").indexOf("@") < 0) fail("Add your email so we can send your pledge code.");
    var anon = !!req.anon;
    if (!anon && !String(req.name || "").trim()) fail("Add your name, or choose to stay anonymous.");
    var mine = P.all().filter(function (p) { return lc(p.sponsorEmail) === lc(req.email) && (p.status === "held" || p.status === "due"); });
    if (mine.some(function (p) { return p.appId === a.id; })) fail("You already have a pledge on this applicant.");
    var commitment = commitmentOf(db, req.email, cycleOf(t)), limit = commitment ? Math.max(1, num(commitment.students)) : 1;
    if (mine.length >= limit) fail(limit === 1 ? "You already have a pledge open. Pay or release it first, or sign up as a committed sponsor to hold more." : "You already have " + limit + " pledges open, which is your limit this cycle.");
    var p = { code: "PL-" + rnd(4), appId: a.id, createdAt: t, sponsorName: String(req.name || "").trim().slice(0, 120), sponsorEmail: String(req.email).trim(),
      sponsorAnon: String(anon), amount: amount, status: "held", dueAt: "", payMethod: "", payRef: "", paidAt: "" };
    P.add(p); db.log(a.appNo, "pledged", p.code + " " + money(amount));
    db.mail(p.sponsorEmail, "Your pledge code: " + p.code, "Thank you for pledging " + money(amount) + " toward " + a.name + "'s UMass Amherst application fee.\n\nYour pledge code is " + p.code + ". Use it with this email address on the sponsor board to pay or release it.\n\n" + db.site);
    if (pool.committed + amount >= FEE) {
      pledgesFor(db, a.id).filter(function (x) { return x.status === "held"; }).forEach(function (x) {
        x.status = "due"; x.dueAt = t + HOLD_MS; P.save(x);
        db.mail(x.sponsorEmail, "Time to pay: " + a.name + "'s fee is fully pledged", "The " + money(FEE) + " fee for " + a.name + " is now fully pledged. Please pay your " + money(x.amount) + " share within 24 hours with pledge code " + x.code + ".\n\n" + db.site);
      });
      db.log(a.appNo, "fully pledged", "");
    } else {
      db.mail(a.email, "Someone chipped in toward your fee", "A sponsor pledged " + money(amount) + " toward your UMass Amherst application fee. " + money(FEE - pool.committed - amount) + " is still needed.");
    }
    syncApp(db, a);
    return pledgeView(db, p);
  }
  if (act === "pledgeLookup") return pledgeView(db, pledgeByCode());
  if (act === "pay") {
    var q = pledgeByCode();
    if (q.status === "released") fail("This pledge was released, so there's nothing to pay.");
    if (q.status === "due" || q.status === "held") {
      q.status = "paid"; q.payMethod = String(req.method || "Credit card").slice(0, 40); q.payRef = "SIM-" + rnd(6); q.paidAt = t; P.save(q);
      var qa = app(q.appId); db.log(qa.appNo, "share paid (simulated)", q.code + " " + money(q.amount) + " " + q.payMethod); syncApp(db, qa);
      if (qa.status === "paid") db.mail(qa.email, "Your UMass Amherst application fee is covered", "Good news: sponsors have covered your " + money(FEE) + " application fee. Application " + qa.appNo + ".");
    }
    return pledgeView(db, q);
  }
  if (act === "release") {
    var r = pledgeByCode();
    if (r.status === "paid") fail("This pledge is already paid.");
    if (r.status === "released") return {};
    releasePledge(db, r, "released by sponsor");
    return {};
  }
  if (act === "track") {
    return trackView(db, appByNo());
  }

  if (act === "commit") {
    var c2 = cycleOf(t), n = Math.round(num(req.students));
    if (n < 1 || n > 50) fail("Choose between 1 and 50 students.");
    if (["every", String(c2), String(c2 + 1)].indexOf(String(req.cycles)) < 0) fail("Choose a cycle.");
    if (String(req.email || "").indexOf("@") < 0) fail("Add your email so we can send reminders.");
    if (!req.anon && !String(req.name || "").trim()) fail("Add your name, or choose to stay anonymous.");
    if (S.all().some(function (s) { return lc(s.email) === lc(req.email) && s.status === "active"; })) fail("You're already signed up with this email. Use your sponsor code to make changes.");
    var s = { code: "SP-" + rnd(4), createdAt: t, name: String(req.name || "").trim().slice(0, 120), email: String(req.email).trim(), anon: String(!!req.anon),
      students: n, cycles: String(req.cycles), prefField: String(req.prefField || "").trim().slice(0, 80), prefCountry: (COUNTRIES.indexOf(req.prefCountry) >= 0 || /^region:/.test(req.prefCountry || "") && REGIONS[String(req.prefCountry).slice(7)]) ? req.prefCountry : "", status: "active", reminded: "" };
    S.add(s); db.log("", "sponsor signed up", s.code + " " + n + " students, cycle " + s.cycles);
    db.mail(s.email, "You're a committed sponsor: " + s.code, "Thank you for committing to cover " + n + " student" + (n > 1 ? "s'" : "'s") + " application fee" + (n > 1 ? "s" : "") + ". We'll remind you when the application season opens (September) and again in December.\n\nYour sponsor code is " + s.code + ". Use it with this email to change or stop your commitment at " + db.site + "#sponsor");
    return sponsorView(db, s);
  }
  if (act === "commitLookup") return sponsorView(db, sponsorByCode());
  if (act === "commitUpdate") {
    var u = sponsorByCode(), c3 = cycleOf(t);
    if (req.stop) { u.status = "stopped"; S.save(u); db.log("", "sponsor stopped", u.code); return sponsorView(db, u); }
    var n2 = Math.round(num(req.students));
    if (n2 < 1 || n2 > 50) fail("Choose between 1 and 50 students.");
    if (["every", String(c3), String(c3 + 1)].indexOf(String(req.cycles)) < 0) fail("Choose a cycle.");
    u.students = n2; u.cycles = String(req.cycles); u.status = "active"; S.save(u); db.log("", "sponsor updated", u.code + " " + n2 + " students, cycle " + u.cycles);
    return sponsorView(db, u);
  }
  fail("Unknown action.");
}

/* Reminder emails to committed sponsors. Runs daily in Sheet mode. */
/* Pools that still need money and whose deadline is today or tomorrow: the organisers top these up from the general fund. */
function poolsToTopUp(db) {
  var t = db.now(), day = 864e5;
  return db.table("Applications").all().filter(isLive).map(function (a) { return { a: a, v: pubApp(db, a) }; })
    .filter(function (x) { var due = new Date(x.a.deadline + "T23:59:59Z").getTime(); return x.v.status === "pooling" && due >= t && due - t <= 2 * day; })
    .map(function (x) { return { name: x.a.name, appNo: x.a.appNo, deadline: x.a.deadline, left: x.v.pool.left }; });
}
function fundTotal(db) { return db.table("Pledges").all().filter(function (p) { return p.appId === FUND_ID && p.status === "paid"; }).reduce(function (s, p) { return s + num(p.amount); }, 0); }
function remind(db) {
  var t = db.now(), c = cycleOf(t), m = new Date(t).getUTCMonth() + 1, S = db.table("Sponsors");
  if (!inSeason(t)) return 0;
  var open = db.table("Applications").all().filter(function (a) { var st = pubApp(db, a).status; return st === "open" || st === "pooling"; }).length, sent = 0;
  S.all().filter(function (s) { return matchesCycle(s, c); }).forEach(function (s) {
    var tags = String(s.reminded || "").split(",").filter(String), left = Math.max(0, num(s.students) - usedThisCycle(db, s.email, c));
    function send(tag, subject, body) { if (tags.indexOf(tag) >= 0 || left <= 0) return; db.mail(s.email, subject, body + "\n\nYour sponsor code is " + s.code + " if you want to change or stop your commitment: " + db.site + "#sponsor"); tags.push(tag); sent++; }
    send("open-" + c, "Fall " + c + " applications are open", "The UMass Amherst application season is here. You committed to cover " + num(s.students) + " student" + (num(s.students) > 1 ? "s" : "") + "' fees this cycle, and " + open + " applicants are waiting.\n\n" + db.site);
    if (m === 12 || m === 1) send("dec-" + c, "Many UMass deadlines are in December", "Most graduate and many undergraduate deadlines fall in December and early January. " + open + " applicants still need help, and you have " + Math.ceil(left) + " of your " + num(s.students) + " left this cycle.\n\n" + db.site);
    s.reminded = tags.join(","); S.save(s);
  });
  return sent;
}

/* Fictional example data. */
/* Sample photos for the example applicants in the preview. */
var SAMPLE_PHOTOS = {};  // preview-only sample photos live in index.html

function seedData(now) {
  var H = 3600e3, c = cycleOf(now);
  function fill(cols, o) { var r = {}; cols.forEach(function (k) { r[k] = o[k] === undefined ? "" : String(o[k]); }); return r; }
  var apps = [
    { id: "amina001", appNo: "FB-26-4127", createdAt: now - 90 * H, name: "Amina Okafor", email: "amina@example.com", umassId: "UMA-118204", country: "Nigeria", field: "Microbiology", program: "Microbiology", level: "PhD", deadline: "2026-12-01", waiver: "Doesn't qualify for a waiver", status: "open", releases: 0, verified: "true", payLink: "https://applygrad.umass.edu/register/pay?demo=amina",
      statement: "I want to understand how antibiotic resistance genes move between bacteria in hospital wastewater. During my master's at the University of Ibadan I sampled drains from three teaching hospitals in Oyo State and found resistance genes at levels well above what local guidelines assume. Very little of this monitoring happens in West Africa, so treatment choices are often made without local data.\n\nAt UMass Amherst I hope to join a lab that combines field sampling with genomic sequencing, and build a low-cost surveillance method a regional lab could run with basic equipment.\n\nThe application fee is the last step I cannot cover myself this cycle." },
    { id: "wanjiru1", appNo: "FB-26-4131", createdAt: now - 80 * H, name: "Wanjiru Kamau", email: "wanjiru@example.com", umassId: "UMA-118377", country: "Kenya", field: "Environmental conservation", program: "Environmental Conservation", level: "PhD", deadline: "2026-11-20", waiver: "Doesn't qualify for a waiver", status: "funding", releases: 1, verified: "true",
      statement: "I study how shifting rainfall in Kenya's Rift Valley changes which crops smallholder farmers can still grow. For two years I worked with a county extension office mapping maize failures against weather station records.\n\nAt UMass I want to model land use and rainfall together so extension officers can give advice a season ahead. I'm drawn to the department's work on working landscapes, where conservation and farming share the same ground.\n\nI grew up on one of these farms, and I want my research to reach the people making planting decisions." },
    { id: "kwame001", appNo: "FB-26-4102", createdAt: now - 120 * H, name: "Kwame Mensah", email: "kwame@example.com", umassId: "UMA-117950", country: "Ghana", field: "Machine learning", program: "Computer Science", level: "PhD", deadline: "2026-12-15", waiver: "Doesn't qualify for a waiver", status: "paid", paidAt: now - 49 * H, confirmedAt: now - 40 * H, releases: 0, verified: "true",
      statement: "Speech recognition works well in English and poorly in Twi, Ewe, Ga and most other Ghanaian languages. I want to build models that learn from small amounts of recorded speech, so a language with a few hundred hours of audio can still get a usable system.\n\nAt my current job in Accra I helped collect a Twi speech dataset with a nonprofit, and saw that good data mattered more than model size. At UMass I'd like to work on self-supervised learning and careful dataset design for low-resource languages, and release open models for health hotlines and farm advisory services." },
    { id: "fatou001", appNo: "FB-26-4140", createdAt: now - 70 * H, name: "Fatou Diallo", email: "fatou@example.com", umassId: "UMA-118512", country: "Senegal", field: "Public health", program: "Community Health Education: Public Health", level: "PhD", deadline: "2026-12-10", waiver: "Waiver request was declined", status: "pooling", releases: 0, verified: "true",
      statement: "In rural Senegal, many women give birth without a skilled attendant because the nearest clinic is hours away. I worked for two years as a field coordinator for a maternal health program in the Kolda region, tracking which women reached care and which did not.\n\nAt UMass I want to study how travel time, cost and trust in clinics combine to keep women from care, and design interventions the regional health authority can afford.\n\nI'm the first in my family to apply to a PhD." },
    { id: "tendai01", appNo: "FB-26-4144", createdAt: now - 60 * H, name: "Tendai Moyo", email: "tendai@example.com", umassId: "UMA-118640", country: "Zimbabwe", field: "Polymer science", program: "Polymer Science and Engineering", level: "MS/PhD", deadline: "2026-12-05", waiver: "Doesn't qualify for a waiver", status: "funding", releases: 0, verified: "true",
      statement: "I want to design polymer binders that make sodium-ion batteries last longer. Sodium is cheap and plentiful, which could make grid storage affordable in countries like Zimbabwe, where power cuts are a daily problem, but the electrodes crack and fade quickly.\n\nIn my undergraduate thesis at the University of Zimbabwe I tested three water-based binders and saw one roughly double the cycle life. UMass Amherst's polymer science program is where I most want to take this further.\n\nAfter the PhD I want to help build battery research capacity back home." },
    { id: "yonas001", appNo: "FB-26-4151", createdAt: now - 30 * H, name: "Yonas Bekele", email: "yonas@example.com", umassId: "UMA-118802", country: "Ethiopia", field: "Applied mathematics", program: "Mathematics", level: "PhD", deadline: "2026-12-12", waiver: "Doesn't qualify for a waiver", status: "open", releases: 0, verified: "true",
      statement: "I want to use mathematical models to plan where new health posts should go in rural Ethiopia, so that more people live within a two-hour walk of basic care.\n\nAs a lecturer at Bahir Dar University I built a small optimisation model for one zone, using road and population data, and the regional health bureau used it to argue for two new sites.\n\nAt UMass I hope to deepen my training in optimisation and probability, and to work on methods that handle missing and uncertain data, which is the normal situation where I work." },
    { id: "nadia001", appNo: "FB-26-4155", createdAt: now - 20 * H, name: "Nadia Benali", email: "nadia@example.com", umassId: "UMA-118870", country: "Morocco", field: "Linguistics", program: "Linguistics", level: "PhD", deadline: "2027-01-02", waiver: "Waiver request was declined", status: "pooling", releases: 0, verified: "true",
      statement: "Moroccan Darija and Tamazight are spoken by millions but are rarely written down or studied formally. I want to document how speakers switch between Darija, Tamazight and French in everyday conversation, and what that reveals about the grammar of each.\n\nFor my master's at Mohammed V University I recorded forty hours of conversation in Rabat markets and transcribed half of it. UMass Amherst's linguistics department is known for formal theory grounded in fieldwork, which is exactly the combination I want." },
    { id: "anil0001", appNo: "FB-26-4158", createdAt: now - 10 * H, name: "Anil Gurung", email: "anil@example.com", umassId: "UMA-118901", country: "Nepal", field: "Civil engineering", program: "Civil Engineering", level: "PhD", deadline: "2026-12-15", waiver: "Waiver request was declined", status: "open", releases: 0, verified: "true",
      statement: "Landslides close Nepal's mountain roads every monsoon, cutting villages off from markets and hospitals for weeks. I want to develop low-cost slope monitoring that district engineers can install and read themselves.\n\nAfter my bachelor's at Tribhuvan University I spent three years with a road maintenance team in Gandaki Province, logging every slope failure on a 90 km stretch. That data shows clear warning patterns that nobody has had time to model.\n\nAt UMass Amherst I hope to combine geotechnical engineering with simple sensor networks, and bring the results back to the teams who keep these roads open." },
    { id: "lucia001", appNo: "FB-26-4160", createdAt: now - 6 * H, name: "Lucía Ramírez", email: "lucia@example.com", umassId: "CA-2210457", country: "Guatemala", field: "Biology", program: "Biology", stage: "Undergraduate", level: "First-year", deadline: "2027-01-15", waiver: "Doesn't qualify for a waiver", status: "open", releases: 0, verified: "true",
      statement: "I grew up in Quetzaltenango, where my grandmother treats half the neighbourhood with plants from her garden. I want to study biology to understand why some of those remedies work and others don't.\n\nAt school I started a small project testing garden plant extracts against bacteria, with help from a teacher who lent me lab space after hours. It won our regional science fair.\n\nUMass Amherst is my first choice. International applicants can't get a fee waiver, and $90 is more than a week of my family's income." },
    { id: "jordan01", appNo: "FB-26-4162", createdAt: now - 3 * H, name: "Jordan Ellis", email: "jordan@example.com", umassId: "CA-2214881", country: "United States", field: "Nursing", program: "Nursing", stage: "Undergraduate", level: "Transfer", deadline: "2027-03-01", waiver: "Waiver request was declined", status: "open", releases: 0, verified: "true",
      statement: "I'm finishing my associate degree at Holyoke Community College while working nights as a nursing assistant. I want to transfer to UMass Amherst to complete a BS in Nursing and become a registered nurse in western Massachusetts, where rural clinics can't find enough staff.\n\nI'm the first in my family to go to college and I support my younger brother. My Common App fee waiver request didn't go through, and right now $90 is a week of groceries.\n\nA sponsor would help me take the next step." }
  ].map(function (o) { if (SAMPLE_PHOTOS[o.id]) { o.photo = SAMPLE_PHOTOS[o.id]; o.photoOk = "yes"; } return fill(TABLES.Applications, o); });
  var pledges = [
    { code: "DN-3JX9", appId: "FUND", createdAt: now - 70 * H, sponsorName: "Joseph Mwangi", sponsorEmail: "joseph@example.com", sponsorAnon: "false", amount: 50, status: "paid", payMethod: "Venmo", payRef: "SIM-9QX2LM", paidAt: now - 70 * H },
    { code: "DN-5KP1", appId: "FUND", createdAt: now - 66 * H, sponsorName: "Priya Sharma", sponsorEmail: "priya@example.com", sponsorAnon: "false", amount: 25, status: "paid", payMethod: "Credit card", payRef: "SIM-4LPZ8A", paidAt: now - 66 * H },
    { code: "DN-7RM4", appId: "FUND", createdAt: now - 60 * H, sponsorName: "", sponsorEmail: "anon2@example.com", sponsorAnon: "true", amount: 90, status: "paid", payMethod: "PayPal", payRef: "SIM-7TT3QE", paidAt: now - 60 * H },
    { code: "DN-2HB8", appId: "FUND", createdAt: now - 52 * H, sponsorName: "The Okoro family", sponsorEmail: "okoro@example.com", sponsorAnon: "false", amount: 180, status: "paid", payMethod: "Credit card", payRef: "SIM-2HH7WD", paidAt: now - 52 * H },
    { code: "DN-6VN3", appId: "FUND", createdAt: now - 44 * H, sponsorName: "Elena Ruiz", sponsorEmail: "elena@example.com", sponsorAnon: "false", amount: 10, status: "paid", payMethod: "Debit card", payRef: "SIM-6VB1KS", paidAt: now - 44 * H },
    { code: "DN-4CS7", appId: "FUND", createdAt: now - 36 * H, sponsorName: "Sam Carter", sponsorEmail: "sam@example.com", sponsorAnon: "false", amount: 30, status: "paid", payMethod: "Venmo", payRef: "SIM-4CC9NE", paidAt: now - 36 * H },
    { code: "DN-8QW2", appId: "FUND", createdAt: now - 40 * H, sponsorName: "Prof. Daniel Osei", sponsorEmail: "daniel@example.com", sponsorAnon: "false", amount: 100, status: "paid", payMethod: "Credit card", payRef: "SIM-2KD8PL", paidAt: now - 40 * H },
    { code: "PL-H7KQ", appId: "wanjiru1", createdAt: now - 17 * H, sponsorName: "Lena Brandt", sponsorEmail: "lena@example.com", sponsorAnon: "false", amount: 90, status: "due", dueAt: now + 7 * H },
    { code: "PL-R2MX", appId: "kwame001", createdAt: now - 50 * H, sponsorName: "", sponsorEmail: "anon@example.com", sponsorAnon: "true", amount: 90, status: "paid", dueAt: now - 26 * H, payMethod: "Credit card", payRef: "SIM-7F3K2Q", paidAt: now - 49 * H },
    { code: "PL-4MZT", appId: "fatou001", createdAt: now - 30 * H, sponsorName: "Grace Achieng", sponsorEmail: "grace@example.com", sponsorAnon: "false", amount: 50, status: "held" },
    { code: "PL-8XQD", appId: "fatou001", createdAt: now - 5 * H, sponsorName: "", sponsorEmail: "sam@example.com", sponsorAnon: "true", amount: 10, status: "held" },
    { code: "PL-9TWB", appId: "tendai01", createdAt: now - 40 * H, sponsorName: "", sponsorEmail: "kim@example.com", sponsorAnon: "true", amount: 40, status: "paid", dueAt: now + 1.5 * H, payMethod: "Venmo", payRef: "SIM-Q8D2LM", paidAt: now - 10 * H },
    { code: "PL-K3VR", appId: "tendai01", createdAt: now - 22.5 * H, sponsorName: "David Okello", sponsorEmail: "david@example.com", sponsorAnon: "false", amount: 50, status: "due", dueAt: now + 1.5 * H },
    { code: "PL-N5CE", appId: "nadia001", createdAt: now - 12 * H, sponsorName: "", sponsorEmail: "pat@example.com", sponsorAnon: "true", amount: 30, status: "held" }
  ].map(function (o) { return fill(TABLES.Pledges, o); });
  var sponsors = [
    { code: "SP-L3NA", createdAt: now - 200 * H, name: "Lena Brandt", email: "lena@example.com", anon: "false", students: 3, cycles: String(c), status: "active" },
    { code: "SP-W8OB", createdAt: now - 300 * H, name: "Kofi Owusu", email: "kofi@example.com", anon: "false", students: 2, cycles: "every", status: "active" },
    { code: "SP-T4XA", createdAt: now - 100 * H, name: "", email: "quiet@example.com", anon: "true", students: 1, cycles: String(c + 1), status: "active" }
  ].map(function (o) { return fill(TABLES.Sponsors, o); });
  return { Applications: apps, Pledges: pledges, Sponsors: sponsors };
}


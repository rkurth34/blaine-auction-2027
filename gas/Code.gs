/** @OnlyCurrentDoc */
/**
 * Blaine 2027 Auction Data: Apps Script backend.
 * Bound to the "Blaine 2027 Auction Data" sheet. The sheet is the source of truth;
 * the pages on Vercel read and write it through this web app.
 *
 * Every request is a POST with a text/plain JSON body that carries the team passcode
 * as key. The passcode lives in Script Properties (PASSCODE), never in the repo.
 *
 * Actions:
 *   read      { tabs: [name] }                 -> { tabs: { name: [rows] } }
 *   upsert    { tab, row }                     -> { row }        insert or replace by id
 *   patch     { tab, id, data }                -> { row }        merge fields into one row
 *   remove    { tab, id }                      -> { ok }
 *   claim     { tab, id, asker, by }           -> { row } or { taken: name }
 *   setting   { name, value }                  -> { ok }         Tracker settings tab
 *   saveOrg   { chart, base, baseHash }        -> { rev, hash }  Org chart JSON + readable tabs. base and baseHash are the
 *                                                               rev and hash the page last loaded or saved. If the chart has
 *                                                               changed since, nothing is written and the reply is
 *                                                               { error: 'stale', conflict: { chart, rev, hash } } so the page
 *                                                               can merge its edits into the newer chart and save again.
 *   readOrg   {}                               -> { chart, rev, hash }
 *   signup    { name, email, phone, help, note } -> { ok }        public: the committee sign-up form, no passcode
 *             Each sign-up is emailed to the addresses in Script Properties (NOTIFY_TO, comma separated).
 *   roster    {}                               -> { roles, rev }  public: committee roles and seats, first names only
 *   takeSeat  { seat, name, email, phone, note } -> { ok, seat } or { taken }   public: claim an open seat on /signup/
 *
 * The Calendar, Links and Signups tabs use read / upsert / remove like any other tab. Each is created
 * on first use, with every cell kept as plain text so dates and times come back as typed.
 */

var TABS = ['Contacts', 'Business donations', 'Sponsors', 'Family donations', 'Hosted events',
  'Class art', 'Tracker settings', 'Tools', 'Org chart', 'Timeline', 'Calendar', 'Links', 'Signups'];
var ORG_DATA = 'Org chart data';
var NEW_TABS = {
  Calendar: ['id', 'date', 'end', 'time', 'title', 'type', 'status', 'owner', 'note', 'source', 'updatedAt'],
  Links: ['id', 'name', 'url', 'group', 'note', 'order', 'updatedAt'],
  Signups: ['id', 'at', 'name', 'email', 'phone', 'help', 'note', 'status', 'updatedAt', 'seat']
};
var SIGNUPS_PER_DAY = 100;

function doGet() {
  return out({ ok: true, service: 'blaine-2027-auction' });
}

function doPost(e) {
  var res;
  try {
    var b = JSON.parse(e.postData.contents);
    if (b.action === 'signup') return out(locked(function () { return signup(b); }));
    if (b.action === 'roster') return out(roster());
    if (b.action === 'takeSeat') return out(locked(function () { return takeSeat(b, true); }));
    var pass = PropertiesService.getScriptProperties().getProperty('PASSCODE');
    if (!pass || String(b.key || '') !== pass) return out({ error: 'passcode' });
    res = handle(b);
  } catch (err) {
    res = { error: String(err && err.message || err) };
  }
  return out(res);
}

function out(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

function handle(b) {
  switch (b.action) {
    case 'read': return { tabs: readTabs(b.tabs || TABS) };
    case 'upsert': return locked(function () { return { row: upsert(b.tab, b.row) }; });
    case 'patch': return locked(function () { return { row: patch(b.tab, b.id, b.data) }; });
    case 'remove': return locked(function () { return { ok: remove(b.tab, b.id) }; });
    case 'claim': return locked(function () { return claim(b.tab, b.id, b.asker, b.by); });
    case 'setting': return locked(function () { setSetting(b.name, b.value); return { ok: true }; });
    case 'readOrg': return withHash(readOrg());
    case 'saveOrg': return locked(function () { return saveChecked(b); });
    default: return { error: 'unknown action' };
  }
}

function locked(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try { return fn(); } finally { lock.releaseLock(); }
}

function ss() { return SpreadsheetApp.getActiveSpreadsheet(); }

function sheet(name) {
  if (TABS.indexOf(name) === -1) throw new Error('unknown tab');
  var sh = ss().getSheetByName(name);
  if (!sh && NEW_TABS[name]) sh = newSheet(name);
  if (!sh) throw new Error('missing tab ' + name);
  return sh;
}

function cell(v) {
  if (v instanceof Date) return v.toISOString();
  return v;
}

// Keep text as text: a leading = + @ would otherwise become a formula.
function safe(v) {
  if (v === null || v === undefined) return '';
  if (typeof v === 'string' && /^[=+@]/.test(v)) return "'" + v;
  return v;
}

function table(name) {
  var sh = sheet(name);
  var values = sh.getDataRange().getValues();
  var headers = values[0].map(String);
  return { sh: sh, headers: headers, rows: values.slice(1) };
}

function toObj(headers, r) {
  var o = {};
  for (var i = 0; i < headers.length; i++) if (headers[i]) o[headers[i]] = cell(r[i]);
  return o;
}

function readTabs(names) {
  var res = {};
  names.forEach(function (n) {
    var t = table(n);
    res[n] = t.rows.filter(function (r) { return r.join('') !== ''; }).map(function (r) { return toObj(t.headers, r); });
  });
  return res;
}

function findRow(t, id) {
  var col = t.headers.indexOf('id');
  if (col === -1) throw new Error('no id column');
  for (var i = 0; i < t.rows.length; i++) if (String(t.rows[i][col]) === String(id)) return i;
  return -1;
}

function writeRow(t, i, obj) {
  var line = t.headers.map(function (h) { return safe(obj[h]); });
  t.sh.getRange(i + 2, 1, 1, line.length).setValues([line]);
}

function upsert(name, row) {
  var t = table(name);
  if (!row.id) row.id = 'u-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  var i = findRow(t, row.id);
  if (i === -1) {
    t.sh.appendRow(t.headers.map(function (h) { return safe(row[h]); }));
    return row;
  }
  writeRow(t, i, row);
  return row;
}

function patch(name, id, data) {
  var t = table(name);
  var i = findRow(t, id);
  if (i === -1) throw new Error('row not found');
  var obj = toObj(t.headers, t.rows[i]);
  for (var k in data) if (t.headers.indexOf(k) !== -1 && k !== 'id') obj[k] = data[k];
  writeRow(t, i, obj);
  return obj;
}

function remove(name, id) {
  var t = table(name);
  var i = findRow(t, id);
  if (i === -1) return false;
  t.sh.deleteRow(i + 2);
  return true;
}

function claim(name, id, asker, by) {
  var t = table(name);
  var i = findRow(t, id);
  if (i === -1) throw new Error('row not found');
  var obj = toObj(t.headers, t.rows[i]);
  if (obj.asker && obj.asker !== asker) return { taken: obj.asker, row: obj };
  obj.asker = asker;
  obj.updatedAt = new Date().toISOString();
  obj.updatedBy = by || asker;
  writeRow(t, i, obj);
  return { row: obj };
}

function setSetting(key, value) {
  if (!key) throw new Error('missing setting name');
  var t = table('Tracker settings');
  for (var i = 0; i < t.rows.length; i++) {
    if (String(t.rows[i][0]) === String(key)) {
      t.sh.getRange(i + 2, 2).setValue(safe(value));
      return;
    }
  }
  t.sh.appendRow([key, safe(value)]);
}

/* ---------- org chart: full JSON kept in a data tab, readable copy in Org chart + Timeline ---------- */

function orgSheet() {
  var sh = ss().getSheetByName(ORG_DATA);
  if (!sh) {
    sh = ss().insertSheet(ORG_DATA);
    sh.getRange(1, 1, 1, 2).setValues([['rev', 'json (split across cells, do not edit)']]);
  }
  return sh;
}

function readOrg() {
  var sh = orgSheet();
  var last = sh.getLastRow();
  if (last < 2) return { chart: null, rev: '' };
  var vals = sh.getRange(2, 1, last - 1, 2).getValues();
  var json = vals.map(function (r) { return r[1]; }).join('');
  return { chart: json ? JSON.parse(json) : null, rev: String(vals[0][0]) };
}

function saveOrg(chart) {
  var sh = orgSheet();
  var json = JSON.stringify(chart);
  var parts = [];
  for (var i = 0; i < json.length; i += 40000) parts.push(json.slice(i, i + 40000));
  var rev = new Date().toISOString();
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 2).clearContent();
  sh.getRange(2, 1, parts.length, 2).setValues(parts.map(function (p, n) { return [n === 0 ? rev : '', p]; }));
  sh.getRange(2, 2, parts.length, 1).setNumberFormat('@');
  writeOrgTabs(chart);
  return { rev: rev };
}

// Only save over the chart this page last saw. A tab left open with an older copy gets the newer
// chart back instead, so it can never wipe out edits made since it loaded (from another tab, a
// sign-up, or someone editing the sheet). The hash also catches edits that left the rev alone.
function saveChecked(b) {
  var cur = withHash(readOrg());
  var stale = String(b.base || '') !== cur.rev || (b.baseHash && cur.chart && b.baseHash !== cur.hash);
  if (stale) return { error: 'stale', conflict: cur };
  var saved = saveOrg(keepClaims(b.chart, b.base));
  saved.hash = orgHash(b.chart);
  return saved;
}

function withHash(o) {
  o.hash = o.chart ? orgHash(o.chart) : '';
  return o;
}

function orgHash(chart) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, JSON.stringify(chart), Utilities.Charset.UTF_8);
  return bytes.map(function (x) { return ('0' + (x & 255).toString(16)).slice(-2); }).join('');
}

function writeOrgTabs(c) {
  var rows = [];
  function seats(side, group, r) {
    (r.seats || []).forEach(function (s) {
      rows.push([side, group, r.id, r.name, s.id, s.n, s.s, s.e, s.note, r.owns, r.lots, r.flag, r.y25, r.notes, s.lead ? 'Lead' : '']);
    });
  }
  seats('Leadership', '', c.chairs);
  (c.branches || []).forEach(function (b) {
    (b.groups || []).forEach(function (g) { (g.roles || []).forEach(function (r) { seats(b.name, g.name, r); }); });
  });
  ((c.rail && c.rail.roles) || []).forEach(function (r) { seats(c.rail.name, '', r); });
  var head = sheet('Org chart').getRange(1, 15);
  if (head.getValue() === '') head.setValue('lead');
  replaceBody('Org chart', rows);
  replaceBody('Timeline', (c.steps || []).map(function (s) { return [s.id, s.when, s.title, s.text]; }));
}

function replaceBody(name, rows) {
  var sh = sheet(name);
  var width = sh.getLastColumn();
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, width).clearContent();
  if (rows.length) sh.getRange(2, 1, rows.length, rows[0].length).setValues(rows.map(function (r) { return r.map(safe); }));
}

function newSheet(name) {
  var headers = NEW_TABS[name];
  var sh = ss().insertSheet(name);
  sh.getRange(1, 1, sh.getMaxRows(), headers.length).setNumberFormat('@');
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold');
  sh.setFrozenRows(1);
  return sh;
}

/* ---------- committee sign-up: the one action open without the passcode ---------- */

function clip(v, n) { return String(v == null ? '' : v).replace(/\s+/g, ' ').trim().slice(0, n); }

function signup(b) {
  if (b.website) return { ok: true }; // honeypot field, left empty by people
  var row = {
    name: clip(b.name, 80), email: clip(b.email, 120), phone: clip(b.phone, 40),
    help: clip(b.help, 300), note: clip(b.note, 600)
  };
  if (!row.name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(row.email)) return { error: 'Please add your name and email.' };
  var t = table('Signups');
  var today = new Date().toISOString().slice(0, 10);
  var at = t.headers.indexOf('at');
  var n = t.rows.filter(function (r) { return String(r[at]).slice(0, 10) === today; }).length;
  if (n >= SIGNUPS_PER_DAY) return { error: 'Sign-ups are closed for today. Please try again tomorrow.' };
  row.id = 'su-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  row.at = new Date().toISOString();
  row.status = 'new';
  row.updatedAt = row.at;
  t.sh.appendRow(t.headers.map(function (h) { return safe(row[h]); }));
  notify(row);
  return { ok: true };
}

// Email the team about a new sign-up. A mail failure never loses the sign-up; the row is already saved.
function notify(row) {
  var to = String(PropertiesService.getScriptProperties().getProperty('NOTIFY_TO') || '').trim();
  if (!to) return;
  try {
    MailApp.sendEmail({
      to: to,
      replyTo: row.email,
      name: 'Blaine Auction sign-ups',
      subject: 'Committee sign-up: ' + row.name + (row.seat ? ', ' + row.help : ''),
      body: [
        row.name + (row.seat ? ' signed up for ' + row.help + '.' : ' signed up for the auction committee.'),
        '',
        'Email: ' + row.email,
        'Phone: ' + (row.phone || '-'),
        (row.seat ? 'Role: ' : 'Help with: ') + (row.help || '-'),
        'Note: ' + (row.note || '-'),
        '',
        row.seat ? 'They now show in the org chart: https://blaine-auction-2027.vercel.app/org/' : 'Add them to Contacts from Auction HQ: https://blaine-auction-2027.vercel.app/'
      ].join('\n')
    });
  } catch (e) {}
}

/* ---------- public roster: every committee seat, and claiming an open one ---------- */

// Committee roles in chart order. Leadership and the advisors panel are not on the roster.
function committeeRoles(c) {
  var out = [];
  (c.branches || []).forEach(function (b) {
    (b.groups || []).forEach(function (g) {
      (g.roles || []).forEach(function (r) { out.push({ side: b.name, group: g.name, role: r }); });
    });
  });
  return out;
}

function first(n) { return clip(n, 80).split(' ')[0]; }
function isOpenName(n) { var v = clip(n, 80).toLowerCase(); return !v || v === 'open seat'; }
// A seat anyone can take: open, or still held for a 2026 volunteer who hasn't said yes yet.
function takeable(s) { return s.s === 'open' || s.s === 'ask'; }

function roster() {
  var o = readOrg();
  if (!o.chart) return { roles: [], rev: o.rev };
  return {
    rev: o.rev,
    roles: committeeRoles(o.chart).map(function (x) {
      return {
        id: x.role.id, name: x.role.name, side: x.side, group: x.group, owns: clip(x.role.owns, 400),
        seats: (x.role.seats || []).map(function (s) {
          var open = takeable(s);
          return { id: s.id, open: open, name: open ? '' : first(s.n) }; // 2026 names stay off the public roster
        })
      };
    })
  };
}

function findSeatIn(c, id) {
  var list = committeeRoles(c);
  for (var i = 0; i < list.length; i++) {
    var seats = list[i].role.seats || [];
    for (var j = 0; j < seats.length; j++) if (String(seats[j].id) === String(id)) return { seat: seats[j], role: list[i].role };
  }
  return null;
}

function seatRow(t) {
  if (t.headers.indexOf('seat') === -1) {
    t.sh.getRange(1, t.headers.length + 1).setValue('seat').setFontWeight('bold');
    t.sh.getRange(1, t.headers.length + 1, t.sh.getMaxRows(), 1).setNumberFormat('@');
    t.headers.push('seat');
  }
  return t;
}

// Claim one seat. sendMail is false only in testRoster().
function takeSeat(b, sendMail) {
  if (b.website) return { ok: true };
  var row = { name: clip(b.name, 80), email: clip(b.email, 120), phone: clip(b.phone, 40), note: clip(b.note, 600) };
  if (!row.name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(row.email)) return { error: 'Please add your name and email.' };
  var o = readOrg();
  var f = o.chart && findSeatIn(o.chart, b.seat);
  if (!f) return { error: 'That spot is no longer on the list. Reload to see the latest.' };
  if (!takeable(f.seat)) return { taken: first(f.seat.n) };
  var t = seatRow(table('Signups'));
  var today = new Date().toISOString().slice(0, 10);
  var at = t.headers.indexOf('at');
  if (t.rows.filter(function (r) { return String(r[at]).slice(0, 10) === today; }).length >= SIGNUPS_PER_DAY) {
    return { error: 'Sign-ups are closed for today. Please try again tomorrow.' };
  }
  row.at = new Date().toISOString();
  var was = f.seat.s === 'ask' && !isOpenName(f.seat.n) ? f.seat.n : '';
  f.seat.n = row.name; f.seat.e = row.email; f.seat.s = 'set';
  f.seat.note = clip('Signed up ' + row.at.slice(0, 10) + (row.phone ? ', ' + row.phone : '') + (was && was !== row.name ? ', took ' + was + '\'s 2026 spot' : '') + (row.note ? '. ' + row.note : ''), 600);
  saveOrg(o.chart);
  row.id = 'su-' + Date.now().toString(36) + Math.random().toString(36).slice(2, 6);
  row.help = f.role.name;
  row.seat = f.seat.id;
  row.status = 'new';
  row.updatedAt = row.at;
  t.sh.appendRow(t.headers.map(function (h) { return safe(row[h]); }));
  if (sendMail) notify(row);
  return { ok: true, seat: f.seat.id, name: first(row.name), row: row.id };
}

// The org chart page saves the whole chart. Seats claimed on /signup/ after the rev that page loaded
// are put back, so a teammate's save never wipes out a sign-up they hadn't seen yet.
function keepClaims(chart, base) {
  if (!chart || !base) return chart;
  var t = table('Signups');
  var c = { seat: t.headers.indexOf('seat'), at: t.headers.indexOf('at'), name: t.headers.indexOf('name'), email: t.headers.indexOf('email') };
  if (c.seat === -1) return chart;
  t.rows.slice().reverse().forEach(function (r) { // newest first, so the latest claim of a seat wins
    if (!r[c.seat] || String(r[c.at]) <= String(base)) return;
    var f = findSeatIn(chart, r[c.seat]);
    if (!f || !takeable(f.seat)) return;
    f.seat.n = String(r[c.name]); f.seat.e = String(r[c.email]); f.seat.s = 'set';
    f.seat.note = 'Signed up ' + String(r[c.at]).slice(0, 10);
  });
  return chart;
}

// Run from the editor to check the roster without sending mail. Takes the first open seat,
// checks it, then puts the chart and the Signups tab back the way they were.
function testRoster() {
  var before = readOrg().chart;
  var r = roster();
  var open = null;
  r.roles.some(function (x) { return x.seats.some(function (s) { if (s.open) { open = s.id; return true; } }); });
  if (!open) throw new Error('no open seat to test with');
  var res = takeSeat({ seat: open, name: 'Roster Test', email: 'roster-test@example.com', note: 'automated test' }, false);
  var again = takeSeat({ seat: open, name: 'Second Test', email: 'second-test@example.com' }, false);
  var after = roster();
  var shown = null;
  after.roles.forEach(function (x) { x.seats.forEach(function (s) { if (s.id === open) shown = s; }); });
  var stale = keepClaims(JSON.parse(JSON.stringify(before)), r.rev);
  var kept = findSeatIn(stale, open).seat.n;
  saveOrg(before);
  var t = table('Signups');
  var idCol = t.headers.indexOf('id');
  for (var i = t.rows.length - 1; i >= 0; i--) if (String(t.rows[i][idCol]) === String(res.row)) t.sh.deleteRow(i + 2);
  var report = { took: res, second: again, shownAfter: shown, keptOnStaleSave: kept, restored: findSeatIn(readOrg().chart, open).seat.s };
  Logger.log(JSON.stringify(report));
  if (!res.ok || !again.taken || !shown || shown.open || shown.name !== 'Roster' || kept !== 'Roster Test') throw new Error('roster test failed: ' + JSON.stringify(report));
  return report;
}

function authorize() {
  return ss().getName();
}

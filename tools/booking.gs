// =============================================================================
// RÉSERVATIONS — Les Brasseurs de l'Océan pubs (free booking system)
//
// One Google Sheet per pub is its booking book (each Sheet has its own copy of this script):
//   Réglages   the pub's settings: seats per slot, table duration, group limits, cut-off…
//   Créneaux   booking times per pub and weekday (several rows per day allowed)
//   Fermetures dates or time ranges closed to online booking (privatisations, events, closures)
//   Résa <pub> every booking (web, phone, walk-in), one row each
// Confirmed bookings also go into the pub's Google Calendar.
//
// The pub websites (Cloudflare Workers) call this web app with a shared secret. Customers never
// talk to it directly. Staff use the site's /equipe page with the pub's PIN.
//
// SETUP (once per pub): see the instructions at the bottom of this file, above setupGoldenApple().
// =============================================================================

var TZ = 'Europe/Paris';
var SETTINGS = 'Réglages', SLOTS = 'Créneaux', CLOSED = 'Fermetures';
var BOOK_HEADERS = ['ID', 'Créée le', 'Source', 'Statut', 'Date', 'Heure', 'Pers.', 'Nom', 'Téléphone', 'E-mail',
  'Commentaire', 'Type', 'Langue', 'Jeton client', 'Jeton équipe', 'Événement agenda', 'Rappel envoyé', 'Traitée par', 'Note équipe'];
var C = {}; BOOK_HEADERS.forEach(function (h, i) { C[h] = i; });
// Statuses that take seats.
var HOLDS_SEATS = { 'Confirmée': true, 'Venue': true };
var DAYS = ['dimanche', 'lundi', 'mardi', 'mercredi', 'jeudi', 'vendredi', 'samedi'];

// Settings rows (label in column A, one column per pub key from row 1).
var SETTING_ROWS = [
  ['Clé du pub', 'key'],
  ['Nom du pub', 'name'],
  ['E-mail du pub (notifications)', 'email'],
  ['Copie des privatisations', 'privCc'],
  ['Places réservables par créneau', 'seats'],
  ['Durée de table (minutes)', 'hold'],
  ['Groupe max en confirmation automatique', 'autoMax'],
  ['Groupe max sur le formulaire', 'onlineMax'],
  ['Heure limite pour réserver le jour même', 'cutoff'],
  ['Délai minimum avant l\'heure (minutes)', 'lead'],
  ['Réservations ouvertes sur (jours)', 'daysAhead'],
  ['Intervalle des créneaux (minutes)', 'step'],
  ['ID de l\'agenda Google', 'calendarId'],
  ['Adresse du site', 'site'],
  ['Téléphone du pub', 'phone'],
  ['Adresse du pub', 'address'],
  ['Onglet des réservations', 'tab']
];

// ---------------------------------------------------------------------------
// Web app entry
// ---------------------------------------------------------------------------
// Opening the web app address in a browser: just says it's running.
// The sites talk to it by POST only.
function doGet() {
  return out_({ ok: true, service: 'reservations', note: 'POST only' });
}

function doPost(e) {
  var d;
  try { d = JSON.parse(e.postData.contents); } catch (err) { return out_({ ok: false, error: 'bad json' }); }
  var secret = PropertiesService.getScriptProperties().getProperty('BOOKING_SECRET');
  if (!secret || d.secret !== secret) return out_({ ok: false, error: 'forbidden' });
  var onlyPub = PropertiesService.getScriptProperties().getProperty('BOOKING_PUB');
  if (onlyPub && d.pub !== onlyPub) return out_({ ok: false, error: 'wrong pub' });
  try {
    var pub = loadPub_(d.pub);
    if (!pub) return out_({ ok: false, error: 'unknown pub' });
    switch (d.action) {
      case 'config': return out_(publicConfig_(pub));
      case 'slots': return out_(slots_(pub, d.date, +d.people || 2, d.type === 'privatisation'));
      case 'book': return out_(book_(pub, d));
      case 'lookup': return out_(lookup_(pub, d.token));
      case 'cancel': return out_(cancel_(pub, d.token));
      case 'decide': return out_(decide_(pub, d.token, d.decision));
      case 'staff': return out_(staff_(pub, d));
    }
    return out_({ ok: false, error: 'unknown action' });
  } catch (err) {
    console.error(err && err.stack || err);
    return out_({ ok: false, error: 'server error' });
  }
}

function out_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------------------
// Settings
// ---------------------------------------------------------------------------
function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('BOOKING_SHEET_ID');
  return id ? SpreadsheetApp.openById(id) : SpreadsheetApp.getActiveSpreadsheet();
}

function loadPub_(key) {
  var ss = ss_();
  var v = ss.getSheetByName(SETTINGS).getDataRange().getDisplayValues();
  var col = v[0].indexOf(key);
  if (col < 1) return null;
  var p = {};
  v.forEach(function (row) {
    var m = SETTING_ROWS.filter(function (s) { return s[0] === row[0]; })[0];
    if (m) p[m[1]] = String(row[col]).trim();
  });
  p.key = key;
  ['seats', 'hold', 'autoMax', 'onlineMax', 'lead', 'daysAhead', 'step'].forEach(function (k) { p[k] = parseInt(p[k], 10) || 0; });
  p.hold = p.hold || 120; p.step = p.step || 30; p.daysAhead = p.daysAhead || 60; p.onlineMax = p.onlineMax || 20;
  p.windows = readWindows_(ss, key);
  p.closures = readClosures_(ss, key);
  return p;
}

function readWindows_(ss, key) {
  var out = {};
  ss.getSheetByName(SLOTS).getDataRange().getDisplayValues().slice(1).forEach(function (r) {
    if (String(r[0]).trim() !== key) return;
    var day = String(r[1]).trim().toLowerCase();
    var a = toMin_(r[2]), b = toMin_(r[3]);
    if (DAYS.indexOf(day) < 0 || a == null || b == null) return;
    (out[day] = out[day] || []).push([a, b]);
  });
  return out;
}

function readClosures_(ss, key) {
  return ss.getSheetByName(CLOSED).getDataRange().getDisplayValues().slice(1).filter(function (r) {
    return String(r[0]).trim() === key && r[1];
  }).map(function (r) {
    return { date: normDate_(r[1]), from: toMin_(r[2]), to: toMin_(r[3]), reason: r[4] };
  });
}

function publicConfig_(p) {
  return { ok: true, name: p.name, autoMax: p.autoMax, onlineMax: p.onlineMax, daysAhead: p.daysAhead,
    today: todayStr_(), phone: p.phone };
}

// ---------------------------------------------------------------------------
// Availability (pure logic, also tested outside Apps Script)
// ---------------------------------------------------------------------------
function toMin_(s) {
  var m = String(s || '').trim().match(/^(\d{1,2})[:h.](\d{2})$/);
  return m ? (+m[1]) * 60 + (+m[2]) : null;
}
function fmtMin_(m) { return ('0' + Math.floor(m / 60)).slice(-2) + ':' + ('0' + (m % 60)).slice(-2); }
function normDate_(s) {
  s = String(s).trim();
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/); if (m) return s;
  m = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  return m ? m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2) : s;
}
function weekday_(date) { var p = date.split('-'); return DAYS[new Date(Date.UTC(+p[0], +p[1] - 1, +p[2])).getUTCDay()]; }

/**
 * Slots for one date. bookings: [{time:'19:00', people:4}] holding seats that day.
 * now: {date:'YYYY-MM-DD', min: minutes since midnight}. Returns [{time, left, mode}].
 */
function computeSlots(p, date, people, bookings, now, priv) {
  var res = { ok: true, date: date, slots: [], reason: '' };
  if (!priv && people > p.onlineMax) { res.reason = 'group'; return res; }
  if (date < now.date) { res.reason = 'past'; return res; }
  if (daysBetween_(now.date, date) > p.daysAhead) { res.reason = 'far'; return res; }
  var cut = toMin_(p.cutoff);
  if (date === now.date && cut != null && now.min >= cut) { res.reason = 'cutoff'; return res; }
  var wins = p.windows[weekday_(date)] || [];
  if (!wins.length) { res.reason = 'closed'; return res; }
  var closures = p.closures.filter(function (c) { return c.date === date; });
  if (closures.some(function (c) { return c.from == null && c.to == null; })) { res.reason = 'closed'; return res; }
  var request = priv || people > p.autoMax;
  var used = bookings.map(function (b) { return { t: toMin_(b.time), n: +b.people || 0 }; });
  wins.forEach(function (w) {
    for (var t = w[0]; t <= w[1]; t += p.step) {
      if (date === now.date && t < now.min + (p.lead || 0)) continue;
      if (closures.some(function (c) { return t >= (c.from == null ? 0 : c.from) && t < (c.to == null ? 1440 : c.to); })) continue;
      // seats taken by any booking whose table time overlaps [t, t + hold)
      var taken = 0;
      used.forEach(function (u) { if (u.t != null && u.t < t + p.hold && t < u.t + p.hold) taken += u.n; });
      var left = p.seats - taken;
      if (request) res.slots.push({ time: fmtMin_(t), left: left, mode: 'request' });
      else if (left >= people) res.slots.push({ time: fmtMin_(t), left: left, mode: 'auto' });
    }
  });
  res.slots.sort(function (a, b) { return a.time < b.time ? -1 : 1; });
  // de-duplicate if windows overlap
  res.slots = res.slots.filter(function (s, i, a) { return !i || a[i - 1].time !== s.time; });
  if (!res.slots.length) res.reason = 'full';
  return res;
}

function daysBetween_(a, b) {
  var pa = a.split('-'), pb = b.split('-');
  return Math.round((Date.UTC(+pb[0], +pb[1] - 1, +pb[2]) - Date.UTC(+pa[0], +pa[1] - 1, +pa[2])) / 86400000);
}

function now_() {
  var d = new Date();
  return { date: Utilities.formatDate(d, TZ, 'yyyy-MM-dd'), min: +Utilities.formatDate(d, TZ, 'H') * 60 + (+Utilities.formatDate(d, TZ, 'm')) };
}
function todayStr_() { return now_().date; }

// ---------------------------------------------------------------------------
// Bookings tab
// ---------------------------------------------------------------------------
function bookSheet_(p) {
  var ss = ss_(), name = p.tab || ('Résa ' + p.name);
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, BOOK_HEADERS.length).setValues([BOOK_HEADERS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange('E:F').setNumberFormat('@');
  }
  return sh;
}

function rows_(sh) {
  var v = sh.getDataRange().getDisplayValues();
  return v.slice(1).map(function (r, i) { return { row: i + 2, v: r }; });
}

function holdingOn_(sh, date) {
  return rows_(sh).filter(function (x) { return normDate_(x.v[C['Date']]) === date && HOLDS_SEATS[x.v[C['Statut']]]; })
    .map(function (x) { return { time: x.v[C['Heure']], people: x.v[C['Pers.']] }; });
}

function slots_(p, date, people, priv) {
  date = normDate_(date);
  return computeSlots(p, date, people, holdingOn_(bookSheet_(p), date), now_(), priv);
}

function token_() { return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '').slice(0, 8); }
function clean_(s, n) { return String(s == null ? '' : s).replace(/[\u0000-\u001f]/g, ' ').trim().slice(0, n || 200); }

function book_(p, d) {
  var date = normDate_(d.date), time = clean_(d.time, 5), people = parseInt(d.people, 10);
  var name = clean_(d.name, 80), phone = clean_(d.phone, 30), email = clean_(d.email, 120).toLowerCase();
  var lang = d.lang === 'en' ? 'en' : 'fr', type = d.type === 'privatisation' ? 'Privatisation' : 'Table';
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date) || toMin_(time) == null || !(people >= 1 && people <= 500) || !name || !phone || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(email)) {
    return { ok: false, error: 'invalid' };
  }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(15000)) return { ok: false, error: 'busy' };
  var rec;
  try {
    var sh = bookSheet_(p);
    var avail = computeSlots(p, date, people, holdingOn_(sh, date), now_(), type === 'Privatisation');
    var slot = avail.slots.filter(function (s) { return s.time === time; })[0];
    if (!slot) return { ok: false, error: 'unavailable', reason: avail.reason };
    var auto = slot.mode === 'auto' && type === 'Table';
    rec = {
      id: 'R' + Utilities.formatDate(new Date(), TZ, 'yyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 90 + 10),
      created: Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'), source: 'Site web',
      status: auto ? 'Confirmée' : 'Demande', date: date, time: time, people: people, name: name, phone: phone,
      email: email, comment: clean_(d.comment, 600), type: type, lang: lang, ct: token_(), st: token_()
    };
    sh.appendRow(toRow_(rec));
    SpreadsheetApp.flush();
  } finally { lock.releaseLock(); }

  if (rec.status === 'Confirmée') {
    setEvent_(p, rec);
    mailCustomer_(p, rec, 'confirmed');
    mailPub_(p, rec, 'new');
  } else {
    mailCustomer_(p, rec, 'received');
    mailPub_(p, rec, 'request');
  }
  return { ok: true, status: rec.status === 'Confirmée' ? 'confirmed' : 'request', id: rec.id };
}

function toRow_(r) {
  var row = new Array(BOOK_HEADERS.length).fill('');
  row[C['ID']] = r.id; row[C['Créée le']] = r.created; row[C['Source']] = r.source; row[C['Statut']] = r.status;
  row[C['Date']] = r.date; row[C['Heure']] = r.time; row[C['Pers.']] = r.people; row[C['Nom']] = r.name;
  row[C['Téléphone']] = "'" + r.phone; row[C['E-mail']] = r.email; row[C['Commentaire']] = r.comment;
  row[C['Type']] = r.type; row[C['Langue']] = r.lang; row[C['Jeton client']] = r.ct; row[C['Jeton équipe']] = r.st;
  row[C['Traitée par']] = r.by || ''; row[C['Note équipe']] = r.note || '';
  return row;
}

function fromRow_(x) {
  var v = x.v;
  return { row: x.row, id: v[C['ID']], created: v[C['Créée le']], source: v[C['Source']], status: v[C['Statut']],
    date: normDate_(v[C['Date']]), time: v[C['Heure']], people: +v[C['Pers.']] || 0, name: v[C['Nom']],
    phone: v[C['Téléphone']], email: v[C['E-mail']], comment: v[C['Commentaire']], type: v[C['Type']] || 'Table',
    lang: v[C['Langue']] || 'fr', ct: v[C['Jeton client']], st: v[C['Jeton équipe']], eventId: v[C['Événement agenda']],
    reminded: v[C['Rappel envoyé']], by: v[C['Traitée par']], note: v[C['Note équipe']] };
}

function findBy_(sh, col, value) {
  if (!value || String(value).length < 20) return null;
  var x = rows_(sh).filter(function (r) { return r.v[C[col]] === value; })[0];
  return x ? fromRow_(x) : null;
}

function setCell_(sh, rec, col, value) { sh.getRange(rec.row, C[col] + 1).setValue(value); }

// Customer looks up their booking from the link in their email.
function lookup_(p, token) {
  var r = findBy_(bookSheet_(p), 'Jeton client', token);
  if (!r) return { ok: false, error: 'not found' };
  return { ok: true, booking: { date: r.date, time: r.time, people: r.people, name: r.name, status: statusCode_(r.status),
    canCancel: (r.status === 'Confirmée' || r.status === 'Demande') && r.date >= todayStr_() } };
}

function statusCode_(s) {
  return { 'Confirmée': 'confirmed', 'Demande': 'request', 'Refusée': 'declined', 'Annulée': 'cancelled', 'Venue': 'confirmed', 'Non venue': 'confirmed' }[s] || 'request';
}

function cancel_(p, token) {
  var sh = bookSheet_(p);
  var lock = LockService.getScriptLock(); lock.waitLock(15000);
  var r;
  try {
    r = findBy_(sh, 'Jeton client', token);
    if (!r) return { ok: false, error: 'not found' };
    if (r.status === 'Annulée') return { ok: true, already: true };
    if (r.status !== 'Confirmée' && r.status !== 'Demande') return { ok: false, error: 'not cancellable' };
    setCell_(sh, r, 'Statut', 'Annulée');
    setCell_(sh, r, 'Traitée par', 'Client (lien) ' + Utilities.formatDate(new Date(), TZ, 'dd/MM HH:mm'));
  } finally { lock.releaseLock(); }
  deleteEvent_(p, r);
  mailCustomer_(p, r, 'cancelled');
  mailPub_(p, r, 'cancelled');
  return { ok: true };
}

// Staff accept / decline a request from the links in the notification email.
function decide_(p, token, decision) {
  var sh = bookSheet_(p);
  var r = findBy_(sh, 'Jeton équipe', token);
  if (!r) return { ok: false, error: 'not found' };
  if (!decision) return { ok: true, booking: staffView_(r, p) };
  if (r.status !== 'Demande') return { ok: true, already: true, booking: staffView_(r, p) };
  var stamp = 'Lien e-mail ' + Utilities.formatDate(new Date(), TZ, 'dd/MM HH:mm');
  if (decision === 'accept') {
    setCell_(sh, r, 'Statut', 'Confirmée'); setCell_(sh, r, 'Traitée par', stamp);
    r.status = 'Confirmée'; setEvent_(p, r); mailCustomer_(p, r, 'confirmed');
  } else if (decision === 'decline') {
    setCell_(sh, r, 'Statut', 'Refusée'); setCell_(sh, r, 'Traitée par', stamp);
    r.status = 'Refusée'; mailCustomer_(p, r, 'declined');
  } else return { ok: false, error: 'bad decision' };
  return { ok: true, booking: staffView_(r, p) };
}

function staffView_(r, p) {
  var load = 0;
  if (r.date) holdingOn_(bookSheet_(p), r.date).forEach(function (b) {
    var t = toMin_(b.time), u = toMin_(r.time);
    if (t != null && u != null && t < u + p.hold && u < t + p.hold) load += +b.people || 0;
  });
  return { id: r.id, status: r.status, date: r.date, time: r.time, people: r.people, name: r.name, phone: r.phone,
    email: r.email, comment: r.comment, type: r.type, source: r.source, note: r.note, seatsTaken: load, seats: p.seats, token: r.st };
}

// ---------------------------------------------------------------------------
// Staff page actions (PIN per pub in Script Properties: STAFF_PIN_<KEY>)
// ---------------------------------------------------------------------------
function staff_(p, d) {
  var pin = PropertiesService.getScriptProperties().getProperty('STAFF_PIN_' + p.key.toUpperCase().replace(/-/g, '_'));
  if (!pin || String(d.pin) !== pin) return { ok: false, error: 'pin' };
  var sh = bookSheet_(p), by = clean_(d.by, 40) || 'Équipe';
  switch (d.op) {
    case 'day': {
      var date = normDate_(d.date || todayStr_());
      var list = rows_(sh).map(fromRow_).filter(function (r) { return r.date === date; })
        .sort(function (a, b) { return a.time < b.time ? -1 : 1; }).map(function (r) { return staffView_(r, p); });
      var pending = rows_(sh).map(fromRow_).filter(function (r) { return r.status === 'Demande' && r.date >= todayStr_(); })
        .map(function (r) { return staffView_(r, p); });
      return { ok: true, date: date, bookings: list, pending: pending, seats: p.seats, hold: p.hold,
        closures: p.closures.filter(function (c) { return c.date === date; }).map(function (c) {
          return { from: c.from == null ? '' : fmtMin_(c.from), to: c.to == null ? '' : fmtMin_(c.to), reason: c.reason }; }) };
    }
    case 'range': {
      // Bookings for several days (week view), one entry per day.
      var from = normDate_(d.from || todayStr_()), n = Math.min(Math.max(parseInt(d.days, 10) || 7, 1), 31);
      var fp = from.split('-'), dates = [];
      for (var k = 0; k < n; k++) dates.push(Utilities.formatDate(new Date(Date.UTC(+fp[0], +fp[1] - 1, +fp[2] + k, 12)), 'UTC', 'yyyy-MM-dd'));
      var all = rows_(sh).map(fromRow_).filter(function (r) { return dates.indexOf(r.date) >= 0; });
      var closedAll = p.closures;
      return { ok: true, from: from, seats: p.seats, hold: p.hold, days: dates.map(function (dt) {
        var list = all.filter(function (r) { return r.date === dt; }).sort(function (a, b) { return a.time < b.time ? -1 : 1; })
          .map(function (r) { return { time: r.time, people: r.people, name: r.name, status: r.status, type: r.type, source: r.source,
            phone: r.phone, comment: r.comment, token: r.st }; });
        var held = list.filter(function (b) { return HOLDS_SEATS[b.status]; });
        return { date: dt, bookings: list, tables: held.length, covers: held.reduce(function (a, b) { return a + b.people; }, 0),
          pending: list.filter(function (b) { return b.status === 'Demande'; }).length,
          open: !!(p.windows[weekday_(dt)] || []).length,
          closed: closedAll.filter(function (c) { return c.date === dt; }).map(function (c) {
            return (c.from == null ? 'toute la journée' : fmtMin_(c.from) + '–' + (c.to == null ? 'fin' : fmtMin_(c.to))) + (c.reason ? ' (' + c.reason + ')' : ''); }) };
      }) };
    }
    case 'add': {
      var rec = {
        id: 'R' + Utilities.formatDate(new Date(), TZ, 'yyMMdd-HHmmss') + '-' + Math.floor(Math.random() * 90 + 10),
        created: Utilities.formatDate(new Date(), TZ, 'dd/MM/yyyy HH:mm'),
        source: d.source === 'walkin' ? 'Sur place' : 'Téléphone',
        status: d.source === 'walkin' ? 'Venue' : 'Confirmée',
        date: normDate_(d.date), time: clean_(d.time, 5), people: parseInt(d.people, 10) || 0, name: clean_(d.name, 80) || '—',
        phone: clean_(d.phone, 30), email: clean_(d.email, 120).toLowerCase(), comment: clean_(d.comment, 600),
        type: 'Table', lang: d.lang === 'en' ? 'en' : 'fr', ct: token_(), st: token_(), by: by
      };
      if (!/^\d{4}-\d{2}-\d{2}$/.test(rec.date) || toMin_(rec.time) == null || !rec.people) return { ok: false, error: 'invalid' };
      var lock = LockService.getScriptLock(); lock.waitLock(15000);
      try { sh.appendRow(toRow_(rec)); SpreadsheetApp.flush(); } finally { lock.releaseLock(); }
      if (rec.status === 'Confirmée') {
        setEvent_(p, findBy_(sh, 'Jeton équipe', rec.st));
        if (rec.email && d.sendEmail) mailCustomer_(p, rec, 'confirmed');
      }
      return { ok: true, id: rec.id };
    }
    case 'status': {
      var r = findBy_(sh, 'Jeton équipe', d.token);
      if (!r) return { ok: false, error: 'not found' };
      var allowed = ['Confirmée', 'Refusée', 'Annulée', 'Venue', 'Non venue'];
      if (allowed.indexOf(d.status) < 0) return { ok: false, error: 'bad status' };
      var before = r.status;
      setCell_(sh, r, 'Statut', d.status);
      setCell_(sh, r, 'Traitée par', by + ' ' + Utilities.formatDate(new Date(), TZ, 'dd/MM HH:mm'));
      r.status = d.status;
      if (d.status === 'Confirmée' && before === 'Demande') { setEvent_(p, r); mailCustomer_(p, r, 'confirmed'); }
      if (d.status === 'Refusée' && before === 'Demande') mailCustomer_(p, r, 'declined');
      if (d.status === 'Annulée') { deleteEvent_(p, r); if (d.notify) mailCustomer_(p, r, 'cancelledByPub'); }
      return { ok: true };
    }
    case 'close': {
      var cs = ss_().getSheetByName(CLOSED);
      cs.appendRow([p.key, normDate_(d.date), clean_(d.from, 5), clean_(d.to, 5), clean_(d.reason, 120),
        by + ' ' + Utilities.formatDate(new Date(), TZ, 'dd/MM HH:mm')]);
      return { ok: true };
    }
    case 'reopen': {
      var cs2 = ss_().getSheetByName(CLOSED), v = cs2.getDataRange().getDisplayValues();
      for (var i = v.length - 1; i >= 1; i--) {
        if (v[i][0] === p.key && normDate_(v[i][1]) === normDate_(d.date) && v[i][2] === (d.from || '') && v[i][3] === (d.to || '')) {
          // Keep a trace instead of deleting the row.
          cs2.getRange(i + 1, 1).setValue(p.key + ' (rouvert)');
          cs2.getRange(i + 1, 6).setValue(v[i][5] + ' · rouvert par ' + by);
          return { ok: true };
        }
      }
      return { ok: false, error: 'not found' };
    }
  }
  return { ok: false, error: 'bad op' };
}

// ---------------------------------------------------------------------------
// Calendar
// ---------------------------------------------------------------------------
function cal_(p) { return p.calendarId ? CalendarApp.getCalendarById(p.calendarId) : null; }

function setEvent_(p, r) {
  var cal = cal_(p); if (!cal || !r) return;
  try {
    var start = new Date(r.date + 'T' + r.time + ':00' + tzOffset_(r.date));
    var end = new Date(start.getTime() + p.hold * 60000);
    var title = (r.type === 'Privatisation' ? 'PRIVATISATION · ' : '') + r.people + ' pers. · ' + r.name;
    var desc = ['Tél : ' + r.phone, 'E-mail : ' + r.email, 'Source : ' + r.source, r.comment ? 'Commentaire : ' + r.comment : '', 'Réf. ' + r.id]
      .filter(String).join('\n');
    var ev = cal.createEvent(title, start, end, { description: desc });
    var sh = bookSheet_(p), x = findBy_(sh, 'Jeton équipe', r.st);
    if (x) setCell_(sh, x, 'Événement agenda', ev.getId());
  } catch (err) { console.error('calendar: ' + err); }
}

function deleteEvent_(p, r) {
  var cal = cal_(p); if (!cal || !r || !r.eventId) return;
  try { var ev = cal.getEventById(r.eventId); if (ev) ev.deleteEvent(); } catch (err) { console.error('calendar delete: ' + err); }
}

function tzOffset_(date) {
  var dp = date.split('-');
  var z = Utilities.formatDate(new Date(Date.UTC(+dp[0], +dp[1] - 1, +dp[2], 12)), TZ, 'Z'); // +0100
  return z.slice(0, 3) + ':' + z.slice(3);
}

// ---------------------------------------------------------------------------
// Emails
// ---------------------------------------------------------------------------
function longDate_(date, lang) {
  var dp = date.split('-'), d = new Date(Date.UTC(+dp[0], +dp[1] - 1, +dp[2], 12));
  if (lang === 'en') {
    var D = ['Sunday', 'Monday', 'Tuesday', 'Wednesday', 'Thursday', 'Friday', 'Saturday'];
    var M = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
    return D[d.getUTCDay()] + ' ' + d.getUTCDate() + ' ' + M[d.getUTCMonth()];
  }
  var Mf = ['janvier', 'février', 'mars', 'avril', 'mai', 'juin', 'juillet', 'août', 'septembre', 'octobre', 'novembre', 'décembre'];
  return DAYS[d.getUTCDay()] + ' ' + d.getUTCDate() + ' ' + Mf[d.getUTCMonth()];
}

function links_(p, r) {
  var base = String(p.site || '').replace(/\/$/, '');
  var en = r.lang === 'en' ? '/en' : '';
  return { manage: base + en + '/reservation/?t=' + r.ct, staff: base + '/equipe/decision/?t=' + r.st };
}

function mailCustomer_(p, r, kind) {
  if (!r.email) return;
  var en = r.lang === 'en', L = links_(p, r), when = longDate_(r.date, r.lang) + (en ? ' at ' : ' à ') + r.time.replace(':', 'h');
  var who = r.people + (en ? (r.people > 1 ? ' people' : ' person') : (r.people > 1 ? ' personnes' : ' personne'));
  var T = en ? {
    confirmed: ['Your table is booked — ' + p.name, 'Hello ' + r.name + ',\n\nYour table at ' + p.name + ' is confirmed:\n' + when + ', ' + who + '.\n\nWe hold the table for ' + p.hold / 60 + ' hours. If you are running late, please call us on ' + p.phone + '.\n\nCan\'t make it? Cancel here so the table goes to someone else:\n' + L.manage],
    received: ['Booking request received — ' + p.name, 'Hello ' + r.name + ',\n\nThanks for your request for ' + when + ', ' + who + (r.type === 'Privatisation' ? ' (private hire)' : '') + '.\nThe team will confirm by email shortly. Your booking is not confirmed until then.\n\nTo cancel your request:\n' + L.manage],
    declined: ['Your booking request — ' + p.name, 'Hello ' + r.name + ',\n\nSorry, we can\'t take your booking for ' + when + ', ' + who + '.\nCall us on ' + p.phone + ' and we will try to find another time.'],
    cancelled: ['Booking cancelled — ' + p.name, 'Hello ' + r.name + ',\n\nYour booking for ' + when + ', ' + who + ' is cancelled. See you another time!'],
    cancelledByPub: ['Your booking is cancelled — ' + p.name, 'Hello ' + r.name + ',\n\nWe are sorry: we had to cancel your booking for ' + when + ', ' + who + '.\nCall us on ' + p.phone + ' to find another time.'],
    reminder: ['See you tomorrow — ' + p.name, 'Hello ' + r.name + ',\n\nA reminder of your table tomorrow, ' + when + ', ' + who + '.\n' + p.address + '\n\nPlans changed? Please cancel so the table goes to someone else:\n' + L.manage]
  } : {
    confirmed: ['Votre table est réservée — ' + p.name, 'Bonjour ' + r.name + ',\n\nVotre table chez ' + p.name + ' est confirmée :\n' + when + ', ' + who + '.\n\nNous gardons la table ' + p.hold / 60 + ' h. En cas de retard, appelez-nous au ' + p.phone + '.\n\nUn empêchement ? Annulez ici pour libérer la table :\n' + L.manage],
    received: ['Demande de réservation reçue — ' + p.name, 'Bonjour ' + r.name + ',\n\nMerci pour votre demande pour ' + when + ', ' + who + (r.type === 'Privatisation' ? ' (privatisation)' : '') + '.\nL\'équipe vous confirme par e-mail rapidement. Votre réservation n\'est pas confirmée avant ce message.\n\nPour annuler votre demande :\n' + L.manage],
    declined: ['Votre demande de réservation — ' + p.name, 'Bonjour ' + r.name + ',\n\nDésolés, nous ne pouvons pas accepter votre réservation du ' + when + ', ' + who + '.\nAppelez-nous au ' + p.phone + ', nous chercherons un autre moment.'],
    cancelled: ['Réservation annulée — ' + p.name, 'Bonjour ' + r.name + ',\n\nVotre réservation du ' + when + ', ' + who + ' est bien annulée. À bientôt !'],
    cancelledByPub: ['Votre réservation est annulée — ' + p.name, 'Bonjour ' + r.name + ',\n\nNous sommes désolés : nous avons dû annuler votre réservation du ' + when + ', ' + who + '.\nAppelez-nous au ' + p.phone + ' pour trouver un autre moment.'],
    reminder: ['À demain — ' + p.name, 'Bonjour ' + r.name + ',\n\nPetit rappel de votre table demain, ' + when + ', ' + who + '.\n' + p.address + '\n\nUn changement de programme ? Merci d\'annuler pour libérer la table :\n' + L.manage]
  };
  var m = T[kind]; if (!m) return;
  MailApp.sendEmail({ to: r.email, replyTo: p.email, name: p.name, subject: m[0], body: m[1] + '\n\n' + p.name + '\n' + p.address + '\n' + p.phone });
}

function mailPub_(p, r, kind) {
  if (!p.email) return;
  var L = links_(p, r), when = longDate_(r.date, 'fr') + ' à ' + r.time.replace(':', 'h');
  var head = {
    new: 'Nouvelle réservation (confirmée automatiquement)',
    request: r.type === 'Privatisation' ? 'Demande de PRIVATISATION à accepter ou refuser' : 'Demande de réservation de groupe à accepter ou refuser',
    cancelled: 'Réservation ANNULÉE par le client'
  }[kind];
  var body = [head, '', when + ' · ' + r.people + ' pers.', 'Nom : ' + r.name, 'Téléphone : ' + r.phone, 'E-mail : ' + r.email,
    r.comment ? 'Commentaire : ' + r.comment : '', 'Réf. ' + r.id].filter(String);
  if (kind === 'request') body.push('', 'Accepter ou refuser en un clic :', L.staff,
    '(Le client reçoit un e-mail dans les deux cas.)');
  var subj = { new: 'Résa', request: r.type === 'Privatisation' ? 'PRIVATISATION à valider' : 'Groupe à valider', cancelled: 'ANNULATION' }[kind] +
    ' · ' + r.date.split('-').reverse().slice(0, 2).join('/') + ' ' + r.time + ' · ' + r.people + ' pers. · ' + r.name;
  MailApp.sendEmail({ to: p.email, cc: r.type === 'Privatisation' ? p.privCc : '', replyTo: r.email, name: p.name + ' — réservations',
    subject: subj, body: body.join('\n') });
}

// ---------------------------------------------------------------------------
// Daily reminder (time trigger)
// ---------------------------------------------------------------------------
function sendReminders() {
  var ss = ss_(), v = ss.getSheetByName(SETTINGS).getDataRange().getDisplayValues();
  var tomorrow = Utilities.formatDate(new Date(Date.now() + 86400000), TZ, 'yyyy-MM-dd');
  v[0].slice(1).forEach(function (key) {
    if (!key) return;
    var p = loadPub_(key); if (!p) return;
    var sh = bookSheet_(p);
    rows_(sh).map(fromRow_).forEach(function (r) {
      if (r.date === tomorrow && r.status === 'Confirmée' && r.email && !r.reminded) {
        try { mailCustomer_(p, r, 'reminder'); setCell_(sh, r, 'Rappel envoyé', Utilities.formatDate(new Date(), TZ, 'dd/MM HH:mm')); }
        catch (err) { console.error('reminder ' + r.id + ': ' + err); }
      }
    });
  });
}

// ---------------------------------------------------------------------------
// Setup — one Google Sheet per pub, each with its own copy of this script
// ---------------------------------------------------------------------------
// Starting values per pub (edit them afterwards in the Sheet, not here).
var PUB_SETUP = {
  'golden-apple': {
    name: 'The Golden Apple', email: 'goldenapplebx@gmail.com', privCc: '',
    seats: 30, hold: 120, autoMax: 8, onlineMax: 20, cutoff: '17:00', lead: 60, daysAhead: 60, step: 30,
    site: 'https://golden-apple.fr', phone: '05 56 79 03 85', address: '46 rue Borie, 33300 Bordeaux',
    // [day, first booking time, last booking time]
    slots: [['vendredi', '12:00', '14:00'], ['samedi', '12:00', '14:00'], ['dimanche', '12:00', '14:00'],
      ['lundi', '18:00', '21:30'], ['mardi', '18:00', '21:30'], ['mercredi', '18:00', '21:30'], ['jeudi', '18:00', '21:30'],
      ['vendredi', '18:00', '21:30'], ['samedi', '18:00', '21:30'], ['dimanche', '18:00', '21:30']]
  },
  'la-canaulaise': {
    name: 'Pub La Canaulaise', email: 'pub@lacanaulaise.fr', privCc: '',
    seats: 30, hold: 120, autoMax: 8, onlineMax: 20, cutoff: '17:00', lead: 60, daysAhead: 60, step: 30,
    site: 'https://lacanaulaise-pub.fr', phone: '05 40 43 00 16', address: '7-9 rue du Maréchal Leclerc, 33680 Lacanau',
    slots: [['lundi', '12:00', '14:00'], ['mardi', '12:00', '14:00'], ['mercredi', '12:00', '14:00'], ['jeudi', '12:00', '14:00'],
      ['vendredi', '12:00', '14:00'], ['samedi', '12:00', '14:00'], ['dimanche', '12:00', '14:00'],
      ['lundi', '19:00', '21:30'], ['mardi', '19:00', '21:30'], ['mercredi', '19:00', '21:30'], ['jeudi', '19:00', '21:30'],
      ['vendredi', '19:00', '21:30'], ['samedi', '19:00', '21:30'], ['dimanche', '19:00', '21:30']]
  }
};

/**
 * Run ONE of these once, in a new Google Sheet for that pub (Extensions > Apps Script, paste this file):
 *   setupGoldenApple()      → Sheet "Réservations The Golden Apple"
 *   setupPubLaCanaulaise()  → Sheet "Réservations Pub La Canaulaise"
 * It creates the tabs with the pub's starting values, a Google Calendar "Réservations <pub>" and the
 * daily reminder. It never overwrites a tab that already exists.
 * Then: Project Settings > Script properties:
 *   BOOKING_SECRET            a long random string (the same one goes into that pub's Cloudflare Worker)
 *   STAFF_PIN_GOLDEN_APPLE    or STAFF_PIN_LA_CANAULAISE: the PIN the team types on the /equipe page
 * Deploy > New deployment > Web app: Execute as "Me", Who has access "Anyone". Copy the /exec URL into
 * that pub's Worker as the secret BOOKING_URL.
 */
function setupGoldenApple() { setupPub_('golden-apple'); }
function setupPubLaCanaulaise() { setupPub_('la-canaulaise'); }

function setupPub_(key) {
  var v = PUB_SETUP[key];
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var props = PropertiesService.getScriptProperties();
  // Safety: the Sheet's name must be the pub's, and a Sheet already set up for one pub can't be
  // set up for another. Running the wrong setup stops here and changes nothing.
  var want = v.name.replace(/^(The|Pub)\s+/i, '').toLowerCase();
  if (ss.getName().toLowerCase().indexOf(want) < 0) {
    throw new Error('Ce tableur s\'appelle « ' + ss.getName() + ' » : lancez la mise en place de son propre pub. ' +
      'Pour ' + v.name + ', le nom du tableur doit contenir « ' + v.name.replace(/^(The|Pub)\s+/i, '') + ' ». Rien n\'a été modifié.');
  }
  var done = props.getProperty('BOOKING_PUB');
  if (done && done !== key) throw new Error('Ce tableur est déjà installé pour « ' + done + ' ». Rien n\'a été modifié.');
  props.setProperty('BOOKING_PUB', key);
  props.setProperty('BOOKING_SHEET_ID', ss.getId());
  if (!ss.getSheetByName(SETTINGS)) {
    var cal = CalendarApp.createCalendar('Réservations ' + v.name, { timeZone: TZ });
    var s = ss.insertSheet(SETTINGS);
    var vals = {};
    Object.keys(v).forEach(function (k) { vals[k] = v[k]; });
    vals.key = key; vals.calendarId = cal.getId(); vals.tab = 'Résa ' + v.name;
    s.getRange(1, 1, SETTING_ROWS.length, 2).setNumberFormat('@')
      .setValues(SETTING_ROWS.map(function (r) { return [r[0], vals[r[1]] == null ? '' : String(vals[r[1]])]; }));
    s.getRange('A:A').setFontWeight('bold'); s.setColumnWidth(1, 320); s.setColumnWidth(2, 300);
  }
  if (!ss.getSheetByName(SLOTS)) {
    var t = ss.insertSheet(SLOTS);
    var rows = [['Pub', 'Jour', 'Première heure de réservation', 'Dernière heure de réservation']]
      .concat(v.slots.map(function (x) { return [key, x[0], x[1], x[2]]; }));
    t.getRange(1, 1, rows.length, 4).setNumberFormat('@').setValues(rows);
    t.getRange(1, 1, 1, 4).setFontWeight('bold'); t.setFrozenRows(1);
  }
  if (!ss.getSheetByName(CLOSED)) {
    var f = ss.insertSheet(CLOSED);
    f.getRange(1, 1, 1, 6).setValues([['Pub', 'Date (AAAA-MM-JJ)', 'De (vide = toute la journée)', 'À', 'Motif', 'Ajouté par']]).setFontWeight('bold');
    f.getRange('B:D').setNumberFormat('@'); f.setFrozenRows(1);
  }
  bookSheet_(loadPub_(key));
  ScriptApp.getProjectTriggers().forEach(function (tr) { if (tr.getHandlerFunction() === 'sendReminders') ScriptApp.deleteTrigger(tr); });
  ScriptApp.newTrigger('sendReminders').timeBased().everyDays(1).atHour(10).inTimezone(TZ).create();
  MailApp.getRemainingDailyQuota();
}

// Export for local tests (ignored by Apps Script).
if (typeof module !== 'undefined') module.exports = { computeSlots: computeSlots, toMin_: toMin_, normDate_: normDate_, weekday_: weekday_ };

// OpenAgenda — publishes the pubs' public events (from each site's /api/events) to the group's own
// OpenAgenda agenda, so city and tourism agendas (Ville de Bordeaux, Bordeaux Métropole…) can pick them up.
//
// Lives in the "Fiches Google" Apps Script project, next to gbp.gs (uses its helpers and Sheet).
// Script Properties (set by James, never pasted in chat):
//   OPENAGENDA_KEY         secret key (oa_sk_…) from openagenda.com/settings/apiKey, with write rights
//   OPENAGENDA_AGENDA_UID  the numeric UID of the agenda to publish to
// One-off: oaSetup()  → creates the "OpenAgenda" tab, the venue location(s) and the hourly trigger.
// Hourly:  oaSyncEvents()
//
// Rules: events are created/updated by external id (never duplicated); an event removed from the site
// before its date is marked "Annulé" on OpenAgenda (status 6) — nothing is ever deleted.

var OA_API = 'https://api.openagenda.com/v2';
var OA_DAYS = 60;                         // publish events in the next 60 days
var OA_EXT = 'brasseurs';                 // external-id key used for our events and locations
// Match screenings aren't what city agendas publish; everything else goes out.
var OA_SKIP = /^(foot|rugby|nfl)$/;
var OA_SITES = [
  { site: 'https://golden-apple.fr', venue: 'The Golden Apple', loc: 'golden-apple',
    name: 'The Golden Apple', address: '46 rue Borie, 33300 Bordeaux' },
];
var OA_KEYWORDS = {
  concert: ['concert', 'musique live'], soiree: ['soirée'], special: ['soirée'], quiz: ['quiz'],
  tournoi: ['fléchettes', 'tournoi'], flechettes: ['fléchettes'], karaoke: ['karaoké'],
};
var OA_TAB = ['Clé', 'Événement', 'Date', 'OpenAgenda UID', 'Empreinte', 'Envoyé le', 'Statut', 'Données'];

function oaSetup() {
  var ss = gbpSheet_();
  var sh = ss.getSheetByName('OpenAgenda') || ss.insertSheet('OpenAgenda');
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, OA_TAB.length).setValues([OA_TAB]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  OA_SITES.forEach(function (s) { oaLocation_(s); });
  var has = ScriptApp.getProjectTriggers().some(function (t) { return t.getHandlerFunction() === 'oaSyncEvents'; });
  if (!has) ScriptApp.newTrigger('oaSyncEvents').timeBased().everyHours(1).create();
  gbpLog_('OpenAgenda', '', 'prêt : lieu(x) ' + OA_SITES.map(function (s) { return s.name; }).join(', ') + ', déclencheur horaire');
}

function oaSyncEvents() {
  var sh = gbpSheet_().getSheetByName('OpenAgenda');
  if (!sh) throw new Error('Lancez d\'abord oaSetup()');
  var rows = gbpRows_(sh);
  var agenda = oaAgenda_();
  OA_SITES.forEach(function (s) {
    try {
      var data = gbpFetchJson_(s.site + '/api/events');
      var events = data.events || [];
      var wanted = oaEvents_(events, s, oaLocation_(s), new Date());
      var byKey = {};
      rows.forEach(function (r) { if (r['Statut'] !== 'annulé') byKey[r['Clé']] = r; });
      var created = 0, updated = 0, cancelled = 0;
      wanted.forEach(function (w) {
        var r = byKey[w.key];
        if (r) r._seen = true;
        if (r && r['Empreinte'] === w.hash) return;
        try {
          var ev = oaPut_(agenda, w.ext, w.body);
          var cells = [w.key, w.title, w.date, ev.uid || '', w.hash, gbpNow_(), 'en ligne', JSON.stringify(w.body)];
          if (r) { sh.getRange(r._row, 1, 1, cells.length).setValues([cells]); updated++; }
          else { sh.appendRow(cells); created++; }
        } catch (err) {
          gbpLog_('OpenAgenda', s.name, 'ÉCHEC « ' + w.title + ' » ' + w.date + ' : ' + err.message);
        }
      });
      // Gone from the site before its date: mark it cancelled on OpenAgenda (never deleted).
      var today = Utilities.formatDate(new Date(), GBP_TZ, 'yyyy-MM-dd');
      if (events.length) rows.forEach(function (r) {
        var day = r['Date'] instanceof Date ? gbpDay_(r['Date']) : String(r['Date']);
        if (r._seen || r['Statut'] !== 'en ligne' || day < today || !r['Données']) return;
        if (String(r['Clé']).indexOf(s.loc + '|') !== 0) return;
        try {
          var body = JSON.parse(r['Données']); body.status = 6;
          oaPut_(agenda, oaExtValue_(r['Clé']), body);
          sh.getRange(r._row, 6, 1, 2).setValues([[gbpNow_(), 'annulé']]);
          cancelled++;
        } catch (err) { gbpLog_('OpenAgenda', s.name, 'ÉCHEC annulation « ' + r['Événement'] + ' » : ' + err.message); }
      });
      if (created || updated || cancelled)
        gbpLog_('OpenAgenda', s.name, created + ' créé(s), ' + updated + ' mis à jour, ' + cancelled + ' annulé(s)');
    } catch (err) {
      gbpLog_('OpenAgenda', s.name, 'ÉCHEC ' + err.message);
    }
  });
}

// Site events → OpenAgenda event bodies.
function oaEvents_(events, s, locationUid, now) {
  var limit = new Date(now.getTime() + OA_DAYS * 864e5);
  var out = [];
  events.forEach(function (e) {
    if (OA_SKIP.test(e.category || '')) return;
    var start = new Date(e.start);
    if (isNaN(start) || start > limit) return;
    var end = e.end ? new Date(e.end) : new Date(start.getTime() + 3 * 3600e3);
    if (e.allDay) { // whole day: 00:00 → 23:59 Paris time
      var d = Utilities.formatDate(start, GBP_TZ, 'yyyy-MM-dd');
      start = oaParis_(d, '00:00'); end = oaParis_(d, '23:59');
    }
    if (end <= start) end = new Date(start.getTime() + 3 * 3600e3);
    if (end - start > 24 * 3600e3) end = new Date(start.getTime() + 24 * 3600e3 - 60e3);
    if (end < now) return;
    var name = String(e.name || '').trim();
    if (!name) return;
    var date = Utilities.formatDate(start, GBP_TZ, 'yyyy-MM-dd');
    var when = e.allDay ? Utilities.formatDate(start, GBP_TZ, 'dd/MM')
      : Utilities.formatDate(start, GBP_TZ, "dd/MM 'à' HH'h'mm").replace('h00', 'h');
    var label = e.label && e.label !== name ? e.label + ' — ' : '';
    var short = gbpClip_(label + name + ', le ' + when + ' au ' + s.name + ', ' + s.address + '.', 200);
    var long = (e.description ? String(e.description).trim() + '\n\n' : '') + short +
      '\n\nEntrée libre. Programme complet : ' + s.site + '/#evenements';
    var body = {
      title: { fr: gbpClip_(name, 140) },
      description: { fr: short },
      longDescription: { fr: long },
      timings: [{ begin: oaIso_(start), end: oaIso_(end) }],
      locationUid: locationUid,
      attendanceMode: 1,
      status: 1,
    };
    if (OA_KEYWORDS[e.category]) body.keywords = { fr: OA_KEYWORDS[e.category] };
    if (e.ticket) body.registration = [e.ticket];
    // Same rule as the Google posts: only a photo that shows this event.
    var img = (/^\/api\/(ev|ig)-img\//.test(e.img || '') || GBP_EVENT_PHOTO_OK.test(e.category || '')) ? gbpEventImage_(e.img, s.site) : '';
    if (img) body.image = { url: img };
    var key = s.loc + '|' + date + '|' + (e.allDay ? '' : Utilities.formatDate(start, GBP_TZ, 'HH:mm')) + '|' + gbpNorm_(name);
    out.push({ key: key, ext: oaExtValue_(key), title: name, date: date, body: body, hash: gbpHash_(JSON.stringify(body)) });
  });
  return out;
}

// Create or update by external id; if OpenAgenda can't take the photo, send it without.
function oaPut_(agenda, extValue, body) {
  var url = OA_API + '/agendas/' + agenda + '/events/ext/' + OA_EXT + '/' + encodeURIComponent(extValue);
  try { return (oaFetch_(url, 'put', body).event || {}); }
  catch (err) {
    if (!body.image || !/HTTP 400/.test(err.message) || !/image|url\.|size\.|format\./.test(err.message)) throw err;
    var b = JSON.parse(JSON.stringify(body)); delete b.image;
    return (oaFetch_(url, 'put', b).event || {});
  }
}

function oaLocation_(s) {
  var props = PropertiesService.getScriptProperties();
  var k = 'OA_LOC_' + s.loc;
  var uid = props.getProperty(k);
  if (uid) return Number(uid);
  var res = oaFetch_(OA_API + '/agendas/' + oaAgenda_() + '/locations/ext/' + OA_EXT + '/' + s.loc, 'put',
    { name: s.name, address: s.address, countryCode: 'FR' });
  uid = (res.location || res).uid;
  if (!uid) throw new Error('lieu non créé : ' + JSON.stringify(res).slice(0, 300));
  props.setProperty(k, String(uid));
  return Number(uid);
}

function oaAgenda_() {
  var a = PropertiesService.getScriptProperties().getProperty('OPENAGENDA_AGENDA_UID');
  if (!a) throw new Error('Propriété OPENAGENDA_AGENDA_UID manquante');
  return a;
}

function oaToken_() {
  var cache = CacheService.getScriptCache();
  var t = cache.get('oa_token');
  if (t) return t;
  var key = PropertiesService.getScriptProperties().getProperty('OPENAGENDA_KEY');
  if (!key) throw new Error('Propriété OPENAGENDA_KEY manquante');
  var res = UrlFetchApp.fetch(OA_API + '/requestAccessToken', {
    method: 'post', contentType: 'application/json', payload: JSON.stringify({ code: key }), muteHttpExceptions: true,
  });
  if (res.getResponseCode() !== 200) throw new Error('jeton OpenAgenda refusé (HTTP ' + res.getResponseCode() + ')');
  var j = JSON.parse(res.getContentText());
  cache.put('oa_token', j.access_token, Math.max(60, Math.min(3000, (j.expires_in || 3600) - 300)));
  return j.access_token;
}

function oaFetch_(url, method, body) {
  var opt = { method: method, muteHttpExceptions: true, headers: { 'access-token': oaToken_() } };
  if (body) { opt.contentType = 'application/json'; opt.payload = JSON.stringify(body); }
  var res = UrlFetchApp.fetch(url, opt);
  var code = res.getResponseCode(), txt = res.getContentText();
  if (code >= 300) throw new Error('HTTP ' + code + ' ' + txt.slice(0, 800));
  return txt ? JSON.parse(txt) : {};
}

function oaExtValue_(key) { return String(key).replace(/[^a-z0-9]+/gi, '-').replace(/^-|-$/g, '').toLowerCase(); }
function oaIso_(d) { return Utilities.formatDate(d, GBP_TZ, "yyyy-MM-dd'T'HH:mm:ssXXX"); }
function oaParis_(day, hm) {
  // A Paris wall-clock time as a Date: try both offsets, keep the one that formats back to the same time.
  for (var off = 1; off <= 2; off++) {
    var d = new Date(day + 'T' + hm + ':00+0' + off + ':00');
    if (Utilities.formatDate(d, GBP_TZ, 'HH:mm') === hm) return d;
  }
  return new Date(day + 'T' + hm + ':00+01:00');
}

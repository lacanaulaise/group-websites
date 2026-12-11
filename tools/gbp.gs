// =============================================================================
// FICHES GOOGLE — keeps the Google Business Profile listings up to date
// Les Brasseurs de l'Océan — standalone Apps Script project ("Fiches Google")
// =============================================================================
// Google stays the source of truth for opening hours: this script never touches
// hours, special hours, address, phone or links. It only pushes what lives on
// our websites, and reads stats and reviews:
//
//   Events   every hour   website /api/events  → "Event" posts on the listing
//   Menu     every day    website /api/carte   → the listing's Menu section
//   Photos   every day    website /api/instagram → 1 new photo per listing max
//   Reviews  every day    new reviews → tab Avis (+ a suggested reply);
//                         a reply typed in "Réponse à publier" is posted
//   Report   Monday 8:00  views, calls, directions, website clicks, reviews
//                         per listing → tab Stats + email
//   Attributes (once)    gbpAuditAttributes() lists every attribute of every
//                         listing in tab Attributs; gbpApplyAttributes() sends
//                         the corrections written in column "Correction"
//
// Sheet "Fiches Google — Les Brasseurs" (created by gbpSetup):
//   Lieux    one row per listing: what to sync for it (oui/non) and its website
//   Posts    event posts created by this script (to update or remove them)
//   Photos   Instagram posts already sent
//   Avis, Stats, Attributs, Journal
//
// Rules:
//   - only posts and photos created by this script are ever changed or removed;
//     a post is removed only when its event disappears from the website before
//     it happens (cancelled). Past event posts are left (Google stops showing them).
//   - one listing failing never stops the others; errors go to the Journal and,
//     for the daily jobs, by email.
//
// Setup (once):
//   1. Project settings > Google Cloud project > Change project > number
//      618815602204 (brasseurs-business-profile, approved for the API).
//      If asked, configure the OAuth consent screen there first (type Internal).
//   2. Paste this file and appsscript.json (show it in Project settings).
//   3. Run gbpSetup(): creates the Sheet and the Lieux tab, then the triggers.
//   4. Check the Lieux tab (which listing gets what), then run gbpRunAll() once.
// Project time zone: Europe/Paris.
// =============================================================================

var GBP_TZ = 'Europe/Paris';
var GBP_PROP_SHEET = 'GBP_SHEET_ID';
var GBP_EVENT_DAYS = 21;       // publish events happening in the next 3 weeks
var GBP_EVENT_MAX = 12;        // at most this many event posts per listing at a time
var GBP_PHOTOS_PER_DAY = 1;    // new photos per listing per day

// Which listing is which website. Matched on the listing title; the Lieux tab can be edited after.
var GBP_SITES = [
  { match: /golden apple/i, site: 'https://golden-apple.fr', events: 'oui', menu: 'oui', photos: 'oui' },
  { match: /pub.*canaulaise|canaulaise.*pub/i, site: 'https://lacanaulaise-pub.fr', events: 'oui', menu: 'oui', photos: 'non' },
  { match: /brasserie|brasseurs de l.oc|canaulaise/i, site: 'https://lacanaulaise.fr', events: 'non', menu: 'non', photos: 'oui' },
];

var GBP_TABS = {
  Lieux: ['Fiche', 'Adresse', 'Compte', 'Fiche ID', 'Site', 'Événements', 'Carte', 'Photos', 'Avis', 'Stats'],
  Posts: ['Clé', 'Fiche ID', 'Post', 'Événement', 'Date', 'Empreinte', 'Créé le', 'Statut'],
  Photos: ['Instagram ID', 'Fiche ID', 'Média', 'Envoyée le'],
  Avis: ['Date', 'Fiche', 'Note', 'Auteur', 'Avis', 'Réponse en ligne', 'Suggestion', 'Réponse à publier', 'Statut', 'Avis ID'],
  Stats: ['Semaine du', 'Fiche', 'Vues', 'Appels', 'Itinéraires', 'Clics site', 'Avis reçus', 'Note moyenne (semaine)', 'Note globale'],
  Attributs: ['Fiche', 'Fiche ID', 'Attribut', 'Code', 'Type', 'Valeur actuelle', 'Valeurs possibles', 'Correction', 'Statut'],
  Journal: ['Quand', 'Tâche', 'Fiche', 'Résultat'],
};

// ---------------------------------------------------------------------------
// Setup
function gbpSetup() {
  var props = PropertiesService.getScriptProperties();
  var id = props.getProperty(GBP_PROP_SHEET);
  var ss = id ? SpreadsheetApp.openById(id) : SpreadsheetApp.create('Fiches Google — Les Brasseurs');
  props.setProperty(GBP_PROP_SHEET, ss.getId());
  Object.keys(GBP_TABS).forEach(function (n) {
    var sh = ss.getSheetByName(n) || ss.insertSheet(n);
    if (sh.getLastRow() === 0) {
      sh.getRange(1, 1, 1, GBP_TABS[n].length).setValues([GBP_TABS[n]]).setFontWeight('bold');
      sh.setFrozenRows(1);
    }
  });
  gbpRefreshLocations();
  gbpInstallTriggers();
  Logger.log('Tableur : ' + ss.getUrl());
}

function gbpInstallTriggers() {
  var want = { gbpSyncEvents: 'hour', gbpDaily: 'day', gbpWeeklyReport: 'week' };
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (want[t.getHandlerFunction()]) delete want[t.getHandlerFunction()]; // already there
  });
  if (want.gbpSyncEvents) ScriptApp.newTrigger('gbpSyncEvents').timeBased().everyHours(1).create();
  if (want.gbpDaily) ScriptApp.newTrigger('gbpDaily').timeBased().everyDays(1).atHour(7).inTimezone(GBP_TZ).create();
  if (want.gbpWeeklyReport) ScriptApp.newTrigger('gbpWeeklyReport').timeBased().onWeekDay(ScriptApp.WeekDay.MONDAY)
    .atHour(8).inTimezone(GBP_TZ).create();
}

function gbpRunAll() { gbpSyncEvents(); gbpDaily(); }

function gbpDaily() {
  var errors = [];
  [gbpSyncMenus, gbpSyncPhotos, gbpFetchReviews, gbpPublishReplies].forEach(function (f) {
    try { var e = f(); if (e && e.length) errors = errors.concat(e); }
    catch (err) { errors.push(f.name + ' : ' + err.message); gbpLog_(f.name, '', 'ÉCHEC ' + err.message); }
  });
  if (errors.length) {
    MailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Fiches Google — erreurs du jour',
      errors.join('\n') + '\n\nJournal : ' + gbpSheet_().getUrl());
  }
}

// ---------------------------------------------------------------------------
// Listings
function gbpRefreshLocations() {
  var sh = gbpSheet_().getSheetByName('Lieux');
  var known = {};
  gbpRows_(sh).forEach(function (r) { known[r['Fiche ID']] = true; });
  var accounts = gbpPaged_('https://mybusinessaccountmanagement.googleapis.com/v1/accounts', 'accounts');
  var added = 0;
  accounts.forEach(function (acc) {
    var locs = gbpPaged_('https://mybusinessbusinessinformation.googleapis.com/v1/' + acc.name +
      '/locations?readMask=name,title,storefrontAddress&pageSize=100', 'locations');
    locs.forEach(function (l) {
      if (known[l.name]) return;
      known[l.name] = true;
      var s = GBP_SITES.filter(function (x) { return x.match.test(l.title); })[0] || {};
      var a = l.storefrontAddress || {};
      sh.appendRow([l.title, [(a.addressLines || []).join(' '), a.postalCode, a.locality].join(' ').trim(), acc.name, l.name,
        s.site || '', s.events || 'non', s.menu || 'non', s.photos || 'non', 'oui', 'oui']);
      added++;
    });
  });
  gbpLog_('Fiches', '', added + ' fiche(s) ajoutée(s) à l\'onglet Lieux');
}

function gbpLocations_() {
  return gbpRows_(gbpSheet_().getSheetByName('Lieux')).filter(function (r) { return r['Fiche ID']; });
}
// v4 endpoints want accounts/{a}/locations/{l}
function gbpV4_(loc) { return loc['Compte'] + '/' + loc['Fiche ID']; }

// ---------------------------------------------------------------------------
// Events → event posts
function gbpSyncEvents() {
  var sh = gbpSheet_().getSheetByName('Posts');
  var rows = gbpRows_(sh);
  var errors = [];
  gbpLocations_().forEach(function (loc) {
    if (loc['Événements'] !== 'oui' || !loc['Site']) return;
    try {
      var data = gbpFetchJson_(loc['Site'] + '/api/events');
      var wanted = gbpEventPosts_(data.events || [], loc['Site'], loc['Fiche'], new Date());
      var mine = rows.filter(function (r) { return r['Fiche ID'] === loc['Fiche ID'] && r['Statut'] === 'en ligne'; });
      var byKey = {};
      mine.forEach(function (r) { byKey[r['Clé']] = r; });
      var created = 0, updated = 0, removed = 0;
      wanted.forEach(function (w) {
        var r = byKey[w.key];
        if (r) r._seen = true;
        try {
          if (!r) {
            var post = gbpPostWithFallback_(function (b) {
              return gbpFetch_('https://mybusiness.googleapis.com/v4/' + gbpV4_(loc) + '/localPosts', 'post', b);
            }, w.body);
            sh.appendRow([w.key, loc['Fiche ID'], post.name, w.title, w.date, w.hash, gbpNow_(), 'en ligne']);
            created++;
          } else if (r['Empreinte'] !== w.hash) {
            var pb = w.body.media ? w.body : Object.assign({ media: [] }, w.body); // clears an old unfitting photo
            gbpPostWithFallback_(function (b) {
              return gbpFetch_('https://mybusiness.googleapis.com/v4/' + r['Post'] +
                '?updateMask=summary,event,media,callToAction', 'patch', b);
            }, pb);
            sh.getRange(r._row, 6).setValue(w.hash);
            updated++;
          }
        } catch (err) {
          // One bad event must not stop the others; log it with the details Google gave.
          errors.push('Événement « ' + w.title + ' » (' + w.date + ') : ' + err.message);
          gbpLog_('Événements', loc['Fiche'], 'ÉCHEC « ' + w.title + ' » ' + w.date + ' : ' + err.message +
            ' | ' + JSON.stringify(w.body).slice(0, 600));
        }
      });
      // Removed from the website before it happened = cancelled: take its post down.
      var today = Utilities.formatDate(new Date(), GBP_TZ, 'yyyy-MM-dd');
      mine.forEach(function (r) {
        if (r._seen || String(r['Date']) < today) return;
        if (wanted.length === 0 && (data.events || []).length === 0) return; // empty feed: don't trust it
        gbpFetch_('https://mybusiness.googleapis.com/v4/' + r['Post'], 'delete');
        sh.getRange(r._row, 8).setValue('retiré (annulé sur le site) ' + gbpNow_());
        removed++;
      });
      if (created || updated || removed) gbpLog_('Événements', loc['Fiche'], created + ' créé(s), ' + updated + ' mis à jour, ' + removed + ' retiré(s)');
    } catch (err) {
      errors.push('Événements ' + loc['Fiche'] + ' : ' + err.message);
      gbpLog_('Événements', loc['Fiche'], 'ÉCHEC ' + err.message);
    }
  });
  return errors;
}

// One post per upcoming event (next GBP_EVENT_DAYS days, at most GBP_EVENT_MAX).
// Stock photos only fit these categories (band/singer, dartboard); otherwise only a matching Instagram post, or no photo.
var GBP_EVENT_PHOTO_OK = /^(concert|flechettes|tournoi)$/;

function gbpEventPosts_(events, site, venue, now) {
  venue = gbpVenue_(venue);
  var limit = new Date(now.getTime() + GBP_EVENT_DAYS * 864e5);
  var out = [];
  events.forEach(function (e) {
    var start = new Date(e.start);
    if (isNaN(start) || start > limit) return;
    var end = e.end ? new Date(e.end) : new Date(start.getTime() + (e.allDay ? 0 : 3 * 3600e3));
    if (end < now) return;
    var title = gbpClip_(String(e.name || '').trim(), 58);
    if (!title) return;
    var date = Utilities.formatDate(start, GBP_TZ, 'yyyy-MM-dd');
    var schedule = { startDate: gbpDate_(start), endDate: gbpDate_(e.allDay ? start : end) };
    // Google needs start < end: an event with no time is posted as the whole day (00:00–23:59).
    if (e.allDay) { schedule.startTime = { hours: 0, minutes: 0 }; schedule.endTime = { hours: 23, minutes: 59 }; }
    else { schedule.startTime = gbpTime_(start); schedule.endTime = gbpTime_(end); }
    var label = e.label ? e.label + ' — ' : '';
    var when = e.allDay ? Utilities.formatDate(start, GBP_TZ, 'dd/MM')
      : Utilities.formatDate(start, GBP_TZ, "dd/MM 'à' HH'h'mm").replace('h00', 'h');
    var summary = e.description ? String(e.description).trim()
      : label + String(e.name).trim() + ', le ' + when + ' au ' + venue + '. Toutes les infos et les autres événements sur notre site.';
    // Only a photo that shows this kind of event: its own (Facebook cover), a past Instagram post about it, or a category with a fitting stock photo.
    var img = (/^\/api\/(ev|ig)-img\//.test(e.img || '') || GBP_EVENT_PHOTO_OK.test(e.category || '')) ? gbpEventImage_(e.img, site) : '';
    var body = {
      languageCode: 'fr', topicType: 'EVENT', summary: gbpClip_(summary, 1400),
      event: { title: title, schedule: schedule },
      callToAction: { actionType: 'LEARN_MORE', url: e.ticket || (site + '/#evenements') },
    };
    if (img) body.media = [{ mediaFormat: 'PHOTO', sourceUrl: img }];
    var key = date + '|' + (e.allDay ? '' : gbpTime_(start).hours + ':' + gbpTime_(start).minutes) + '|' + gbpNorm_(e.name);
    out.push({ key: key, title: title, date: date, body: body, hash: gbpHash_(JSON.stringify(body)) });
  });
  out.sort(function (a, b) { return a.key < b.key ? -1 : 1; });
  return out.slice(0, GBP_EVENT_MAX);
}

// Google sometimes can't fetch an event photo (400): post it again without the photo.
function gbpPostWithFallback_(send, body) {
  try { return send(body); } catch (err) {
    if (!body.media || !/HTTP 400/.test(err.message)) throw err;
    var b = JSON.parse(JSON.stringify(body)); delete b.media;
    return send(b);
  }
}

// Calendar events use the site's WebP photos; Google only takes JPG/PNG (copies in /img/gbp/).
function gbpEventImage_(img, site) {
  if (!img) return '';
  var m = String(img).match(/^\/img\/photos\/([a-z0-9-]+?)(-card|-sq)?\.webp$/);
  if (m) return site + '/img/gbp/' + m[1] + '.jpg';
  if (/^\/api\/(ev|ig)-img\//.test(img)) return site + img; // Facebook cover or past Instagram post (JPEG)
  return /^https?:/.test(img) && /\.(jpe?g|png)(\?|$)/i.test(img) ? img : '';
}

// ---------------------------------------------------------------------------
// Menu → the listing's Menu section
function gbpSyncMenus() {
  var errors = [];
  gbpLocations_().forEach(function (loc) {
    if (loc['Carte'] !== 'oui' || !loc['Site']) return;
    try {
      var data = gbpFetchJson_(loc['Site'] + '/api/carte');
      var menus = gbpFoodMenus_(data.sections || []);
      if (!menus.length) { gbpLog_('Carte', loc['Fiche'], 'carte vide sur le site, rien envoyé'); return; }
      var hash = gbpHash_(JSON.stringify(menus));
      var props = PropertiesService.getScriptProperties();
      var k = 'MENU_' + loc['Fiche ID'].replace(/\W/g, '_');
      if (props.getProperty(k) === hash) return; // unchanged since last push
      gbpFetch_('https://mybusiness.googleapis.com/v4/' + gbpV4_(loc) + '/foodMenus?updateMask=menus', 'patch',
        { name: gbpV4_(loc) + '/foodMenus', menus: menus });
      props.setProperty(k, hash);
      var n = 0; menus.forEach(function (m) { m.sections.forEach(function (s) { n += s.items.length; }); });
      gbpLog_('Carte', loc['Fiche'], 'carte envoyée (' + n + ' articles)');
    } catch (err) {
      errors.push('Carte ' + loc['Fiche'] + ' : ' + err.message);
      gbpLog_('Carte', loc['Fiche'], 'ÉCHEC ' + err.message);
    }
  });
  return errors;
}

// Site menu (sections → items → prices by format) → Google FoodMenus: "À manger" and "À boire".
function gbpFoodMenus_(sections) {
  var price = function (p) {
    var cents = Math.round(Number(p) * 100);
    return { currencyCode: 'EUR', units: String(Math.floor(cents / 100)), nanos: (cents % 100) * 10000000 };
  };
  var label = function (name, desc) {
    var l = { displayName: gbpClip_(name, 140), languageCode: 'fr' };
    if (desc) l.description = gbpClip_(desc, 1000);
    return [l];
  };
  var build = function (food) {
    var secs = sections.filter(function (s) { return !!s.food === food; }).map(function (s) {
      var items = (s.items || []).filter(function (i) { return i.prices && i.prices.length; }).map(function (i) {
        var prices = i.prices.slice().sort(function (a, b) { return a.price - b.price; });
        var single = i.prices.length === 1 && i.prices[0].format;
        var item = { labels: label(single ? i.name + ' (' + i.prices[0].format + ')' : i.name, i.desc), attributes: { price: price(prices[0].price) } };
        if (i.prices.length > 1) {
          item.options = i.prices.map(function (p) {
            return { labels: [{ displayName: p.format || i.name, languageCode: 'fr' }], attributes: { price: price(p.price) } };
          });
        }
        return item;
      });
      return { labels: label(s.title), items: items };
    }).filter(function (s) { return s.items.length; });
    return secs.length ? { labels: label(food ? 'À manger' : 'À boire'), sections: secs } : null;
  };
  return [build(true), build(false)].filter(Boolean);
}

// ---------------------------------------------------------------------------
// Photos: newest Instagram posts → the listing (1 per day, never twice)
function gbpSyncPhotos() {
  var sh = gbpSheet_().getSheetByName('Photos');
  var sent = {};
  gbpRows_(sh).forEach(function (r) { sent[r['Fiche ID'] + '|' + r['Instagram ID']] = true; });
  var errors = [];
  gbpLocations_().forEach(function (loc) {
    if (loc['Photos'] !== 'oui' || !loc['Site']) return;
    try {
      var posts = (gbpFetchJson_(loc['Site'] + '/api/instagram').posts || [])
        .filter(function (p) { return !/#nosite/i.test(p.caption || '') && !sent[loc['Fiche ID'] + '|' + p.id]; })
        .sort(function (a, b) { return String(b.timestamp).localeCompare(String(a.timestamp)); });
      var firstRun = !gbpRows_(sh).some(function (r) { return r['Fiche ID'] === loc['Fiche ID']; });
      posts.slice(0, GBP_PHOTOS_PER_DAY).forEach(function (p) {
        var m = gbpFetch_('https://mybusiness.googleapis.com/v4/' + gbpV4_(loc) + '/media', 'post',
          { mediaFormat: 'PHOTO', locationAssociation: { category: 'ADDITIONAL' }, sourceUrl: loc['Site'] + p.img });
        sh.appendRow([p.id, loc['Fiche ID'], m.name || '', gbpNow_()]);
        gbpLog_('Photos', loc['Fiche'], 'photo Instagram ' + p.id + ' ajoutée');
      });
      // First run: mark the older posts as done, so only new Instagram posts go to Google from now on.
      if (firstRun) posts.slice(GBP_PHOTOS_PER_DAY).forEach(function (p) { sh.appendRow([p.id, loc['Fiche ID'], '(déjà publié avant)', gbpNow_()]); });
    } catch (err) {
      errors.push('Photos ' + loc['Fiche'] + ' : ' + err.message);
      gbpLog_('Photos', loc['Fiche'], 'ÉCHEC ' + err.message);
    }
  });
  return errors;
}

// ---------------------------------------------------------------------------
// Reviews
var GBP_STARS = { ONE: 1, TWO: 2, THREE: 3, FOUR: 4, FIVE: 5 };

function gbpFetchReviews() {
  var sh = gbpSheet_().getSheetByName('Avis');
  var known = {};
  gbpRows_(sh).forEach(function (r) { known[r['Avis ID']] = r; });
  var errors = [];
  gbpLocations_().forEach(function (loc) {
    if (loc['Avis'] !== 'oui') return;
    try {
      var res = gbpFetch_('https://mybusiness.googleapis.com/v4/' + gbpV4_(loc) + '/reviews?pageSize=50&orderBy=updateTime%20desc', 'get');
      (res.reviews || []).forEach(function (rv) {
        var reply = rv.reviewReply ? rv.reviewReply.comment : '';
        var r = known[rv.name];
        if (r) { if (reply && r['Réponse en ligne'] !== reply) sh.getRange(r._row, 6).setValue(reply); return; }
        var stars = GBP_STARS[rv.starRating] || '';
        var who = rv.reviewer && rv.reviewer.displayName || '';
        sh.appendRow([Utilities.formatDate(new Date(rv.createTime), GBP_TZ, 'dd/MM/yyyy'), loc['Fiche'], stars, who,
          rv.comment || '', reply, reply ? '' : gbpSuggest_(stars, who, rv.comment || '', loc['Fiche']), '', reply ? 'répondu' : '', rv.name]);
      });
    } catch (err) {
      errors.push('Avis ' + loc['Fiche'] + ' : ' + err.message);
      gbpLog_('Avis', loc['Fiche'], 'ÉCHEC ' + err.message);
    }
  });
  return errors;
}

// Posts what was typed in "Réponse à publier" (nothing is ever sent without it).
function gbpPublishReplies() {
  var sh = gbpSheet_().getSheetByName('Avis');
  var errors = [];
  gbpRows_(sh).forEach(function (r) {
    var txt = String(r['Réponse à publier'] || '').trim();
    if (!txt || /publiée/.test(r['Statut'])) return;
    try {
      gbpFetch_('https://mybusiness.googleapis.com/v4/' + r['Avis ID'] + '/reply', 'put', { comment: txt });
      sh.getRange(r._row, 6).setValue(txt);
      sh.getRange(r._row, 9).setValue('publiée ' + gbpNow_());
      gbpLog_('Avis', r['Fiche'], 'réponse publiée à ' + r['Auteur']);
    } catch (err) {
      errors.push('Réponse ' + r['Fiche'] + ' / ' + r['Auteur'] + ' : ' + err.message);
      sh.getRange(r._row, 9).setValue('ÉCHEC ' + err.message);
    }
  });
  return errors;
}

// A starting point for the reply, to edit before copying it into "Réponse à publier".
function gbpSuggest_(stars, who, text, venue) {
  venue = gbpVenue_(venue);
  var name = String(who).split(' ')[0];
  var en = /\b(the|and|great|was|were|very|staff|food|beer|nice|good)\b/i.test(text) && !/\b(le|la|très|était|bière)\b/i.test(text);
  if (en) {
    if (stars >= 4) return 'Thank you ' + name + ' for your kind review! We are delighted you enjoyed your time at ' + venue + ' and look forward to seeing you again soon.';
    if (stars === 3) return 'Thank you ' + name + ' for your feedback. We are glad parts of your visit went well and we take note of what could be better. Hope to see you again soon at ' + venue + '.';
    return 'Thank you ' + name + ' for taking the time to write. We are sorry your visit did not live up to expectations. Please get in touch with us directly so we can talk about it.';
  }
  if (stars >= 4) return 'Merci beaucoup ' + name + ' pour ce super avis ! Ravis que vous ayez passé un bon moment au ' + venue + ', à très bientôt !';
  if (stars === 3) return 'Merci ' + name + ' pour votre retour. Contents que certains points vous aient plu, et nous prenons note de ce qui peut être amélioré. Au plaisir de vous revoir au ' + venue + '.';
  return 'Merci ' + name + ' d\'avoir pris le temps de nous écrire. Nous sommes désolés que votre visite n\'ait pas été à la hauteur. N\'hésitez pas à nous contacter directement pour en parler.';
}

// ---------------------------------------------------------------------------
// Weekly report (last 7 complete days; Google's figures lag 2–3 days)
var GBP_METRICS = {
  views: ['BUSINESS_IMPRESSIONS_DESKTOP_MAPS', 'BUSINESS_IMPRESSIONS_DESKTOP_SEARCH', 'BUSINESS_IMPRESSIONS_MOBILE_MAPS', 'BUSINESS_IMPRESSIONS_MOBILE_SEARCH'],
  calls: ['CALL_CLICKS'], directions: ['BUSINESS_DIRECTION_REQUESTS'], web: ['WEBSITE_CLICKS'],
};

function gbpWeeklyReport() {
  var ss = gbpSheet_();
  var stats = ss.getSheetByName('Stats');
  var end = new Date(Date.now() - 864e5), start = new Date(end.getTime() - 6 * 864e5);
  var prevEnd = new Date(start.getTime() - 864e5), prevStart = new Date(prevEnd.getTime() - 6 * 864e5);
  var week = Utilities.formatDate(start, GBP_TZ, 'dd/MM/yyyy');
  var avis = gbpRows_(ss.getSheetByName('Avis'));
  var lines = [];
  gbpLocations_().forEach(function (loc) {
    if (loc['Stats'] !== 'oui') return;
    try {
      var cur = gbpMetrics_(loc['Fiche ID'], start, end), prev = gbpMetrics_(loc['Fiche ID'], prevStart, prevEnd);
      var mine = avis.filter(function (r) { return r['Fiche'] === loc['Fiche']; });
      var thisWeek = mine.filter(function (r) { var d = gbpParseFr_(r['Date']); return d >= gbpDay_(start) && d <= gbpDay_(end); });
      var avg = function (rs) { var n = rs.filter(function (r) { return r['Note']; }); return n.length ? Math.round(n.reduce(function (s, r) { return s + Number(r['Note']); }, 0) / n.length * 10) / 10 : ''; };
      stats.appendRow([week, loc['Fiche'], cur.views, cur.calls, cur.directions, cur.web, thisWeek.length, avg(thisWeek), avg(mine)]);
      lines.push({ loc: loc['Fiche'], cur: cur, prev: prev, reviews: thisWeek.length, avg: avg(thisWeek) });
    } catch (err) {
      gbpLog_('Stats', loc['Fiche'], 'ÉCHEC ' + err.message);
      lines.push({ loc: loc['Fiche'], error: err.message });
    }
  });
  var d = function (a, b) { if (!b) return ''; var p = Math.round((a - b) / b * 100); return ' <small style="color:' + (p >= 0 ? '#2e7d32' : '#c62828') + '">' + (p >= 0 ? '+' : '') + p + ' %</small>'; };
  var html = '<p>Fiches Google, semaine du ' + week + ' au ' + Utilities.formatDate(end, GBP_TZ, 'dd/MM') +
    ' (comparé à la semaine d\'avant).</p><table cellpadding="6" style="border-collapse:collapse;font-family:sans-serif;font-size:14px">' +
    '<tr style="background:#eee"><th align="left">Fiche</th><th>Vues</th><th>Appels</th><th>Itinéraires</th><th>Clics site</th><th>Nouveaux avis</th></tr>';
  lines.forEach(function (l) {
    if (l.error) { html += '<tr><td>' + l.loc + '</td><td colspan="5">erreur : ' + l.error + '</td></tr>'; return; }
    html += '<tr style="border-top:1px solid #ddd"><td>' + l.loc + '</td>' +
      ['views', 'calls', 'directions', 'web'].map(function (k) { return '<td align="center">' + l.cur[k] + d(l.cur[k], l.prev[k]) + '</td>'; }).join('') +
      '<td align="center">' + l.reviews + (l.avg ? ' (' + l.avg + '★)' : '') + '</td></tr>';
  });
  html += '</table><p>Détail et avis à traiter : <a href="' + ss.getUrl() + '">Fiches Google — Les Brasseurs</a></p>';
  MailApp.sendEmail({ to: Session.getEffectiveUser().getEmail(), subject: 'Fiches Google — semaine du ' + week, htmlBody: html });
}

function gbpMetrics_(locationId, start, end) {
  var all = [].concat(GBP_METRICS.views, GBP_METRICS.calls, GBP_METRICS.directions, GBP_METRICS.web);
  var q = all.map(function (m) { return 'dailyMetrics=' + m; }).join('&') +
    '&dailyRange.start_date.year=' + start.getFullYear() + '&dailyRange.start_date.month=' + (start.getMonth() + 1) + '&dailyRange.start_date.day=' + start.getDate() +
    '&dailyRange.end_date.year=' + end.getFullYear() + '&dailyRange.end_date.month=' + (end.getMonth() + 1) + '&dailyRange.end_date.day=' + end.getDate();
  var res = gbpFetch_('https://businessprofileperformance.googleapis.com/v1/' + locationId + ':fetchMultiDailyMetricsTimeSeries?' + q, 'get');
  var tot = {};
  (res.multiDailyMetricTimeSeries || []).forEach(function (g) {
    (g.dailyMetricTimeSeries || []).forEach(function (s) {
      tot[s.dailyMetric] = ((s.timeSeries || {}).datedValues || []).reduce(function (a, v) { return a + Number(v.value || 0); }, 0);
    });
  });
  var sum = function (list) { return list.reduce(function (a, m) { return a + (tot[m] || 0); }, 0); };
  return { views: sum(GBP_METRICS.views), calls: sum(GBP_METRICS.calls), directions: sum(GBP_METRICS.directions), web: sum(GBP_METRICS.web) };
}

// ---------------------------------------------------------------------------
// Attributes (one-off review)
function gbpAuditAttributes() {
  var sh = gbpSheet_().getSheetByName('Attributs');
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, GBP_TABS.Attributs.length).clearContent();
  var out = [];
  gbpLocations_().forEach(function (loc) {
    try {
      var current = {};
      var cur = gbpFetch_('https://mybusinessbusinessinformation.googleapis.com/v1/' + loc['Fiche ID'] + '/attributes', 'get');
      (cur.attributes || []).forEach(function (a) { current[a.name.replace(/^.*attributes\//, '')] = a; });
      var meta = gbpPaged_('https://mybusinessbusinessinformation.googleapis.com/v1/attributes?parent=' + loc['Fiche ID'] +
        '&pageSize=200', 'attributeMetadata');
      meta.forEach(function (m) {
        if (m.deprecated) return;
        var code = m.parent.replace(/^attributes\//, '');
        var a = current[code];
        var val = a ? (a.values || a.repeatedEnumValue || a.uriValues || '') : '';
        var possible = (m.valueMetadata || []).map(function (v) { return v.displayName + ' = ' + v.value; }).join(' ; ');
        out.push([loc['Fiche'], loc['Fiche ID'], m.displayName || code, code, m.valueType, a ? JSON.stringify(val) : '(non renseigné)', possible, '', '']);
      });
    } catch (err) {
      out.push([loc['Fiche'], loc['Fiche ID'], 'ERREUR', '', '', err.message, '', '', '']);
    }
  });
  if (out.length) sh.getRange(2, 1, out.length, out[0].length).setValues(out);
  gbpLog_('Attributs', '', out.length + ' ligne(s) listées');
}

// Sends the values typed in "Correction" (oui/non for yes/no attributes, or the value code).
function gbpApplyAttributes() {
  var sh = gbpSheet_().getSheetByName('Attributs');
  gbpRows_(sh).forEach(function (r) {
    var c = String(r['Correction'] || '').trim();
    if (!c || /envoyé/.test(r['Statut'])) return;
    try {
      var attr = { name: 'attributes/' + r['Code'], valueType: r['Type'] };
      if (r['Type'] === 'BOOL') attr.values = [/^(oui|yes|true|1)$/i.test(c)];
      else if (r['Type'] === 'ENUM') attr.values = [c];
      else throw new Error('type ' + r['Type'] + ' à modifier à la main');
      gbpFetch_('https://mybusinessbusinessinformation.googleapis.com/v1/' + r['Fiche ID'] + '/attributes?attributeMask=attributes/' + r['Code'],
        'patch', { name: r['Fiche ID'] + '/attributes', attributes: [attr] });
      sh.getRange(r._row, 9).setValue('envoyé ' + gbpNow_());
    } catch (err) {
      sh.getRange(r._row, 9).setValue('ÉCHEC ' + err.message);
    }
  });
}

// ---------------------------------------------------------------------------
// Helpers
function gbpSheet_() {
  var id = PropertiesService.getScriptProperties().getProperty(GBP_PROP_SHEET);
  if (!id) throw new Error('Lancez d\'abord gbpSetup()');
  return SpreadsheetApp.openById(id);
}
function gbpRows_(sh) {
  var v = sh.getDataRange().getValues();
  var head = v.shift() || [];
  return v.map(function (row, i) {
    var o = { _row: i + 2 };
    head.forEach(function (h, j) { o[h] = row[j]; });
    return o;
  });
}
function gbpFetch_(url, method, body) {
  var opt = { method: method, muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + ScriptApp.getOAuthToken() } };
  if (body) { opt.contentType = 'application/json'; opt.payload = JSON.stringify(body); }
  var res = UrlFetchApp.fetch(url, opt);
  var code = res.getResponseCode(), txt = res.getContentText();
  if (code >= 300) {
    var msg = txt;
    try {
      var e = JSON.parse(txt).error; msg = e.message;
      // Google puts the real reason (which field) in error.details.
      (e.details || []).forEach(function (d) {
        (d.fieldViolations || []).forEach(function (v) { msg += ' [' + v.field + ': ' + v.description + ']'; });
        if (d.reason) msg += ' [' + d.reason + ']';
        (d.errorDetails || []).forEach(function (x) { msg += ' [' + (x.field || '') + ' ' + (x.message || x.code || '') + ']'; });
      });
    } catch (e2) { /* keep raw */ }
    throw new Error('HTTP ' + code + ' ' + String(msg).slice(0, 800));
  }
  return txt ? JSON.parse(txt) : {};
}
function gbpPaged_(url, key) {
  var out = [], token = '';
  do {
    var res = gbpFetch_(url + (url.indexOf('?') >= 0 ? '&' : '?') + (token ? 'pageToken=' + encodeURIComponent(token) : ''), 'get');
    out = out.concat(res[key] || []);
    token = res.nextPageToken || '';
  } while (token);
  return out;
}
function gbpFetchJson_(url) {
  var res = UrlFetchApp.fetch(url, { muteHttpExceptions: true, headers: { 'User-Agent': 'FichesGoogle/1.0' } });
  if (res.getResponseCode() !== 200) throw new Error(url + ' → HTTP ' + res.getResponseCode());
  return JSON.parse(res.getContentText());
}
function gbpLog_(task, venue, msg) {
  try { gbpSheet_().getSheetByName('Journal').appendRow([gbpNow_(), task, venue, msg]); } catch (e) { Logger.log(task + ' ' + venue + ' ' + msg); }
}
function gbpNow_() { return Utilities.formatDate(new Date(), GBP_TZ, 'dd/MM/yyyy HH:mm'); }
function gbpDate_(d) {
  var s = Utilities.formatDate(d, GBP_TZ, 'yyyy-MM-dd').split('-');
  return { year: Number(s[0]), month: Number(s[1]), day: Number(s[2]) };
}
function gbpTime_(d) {
  var s = Utilities.formatDate(d, GBP_TZ, 'HH:mm').split(':');
  return { hours: Number(s[0]), minutes: Number(s[1]) };
}
function gbpDay_(d) { return Utilities.formatDate(d, GBP_TZ, 'yyyy-MM-dd'); }
function gbpParseFr_(s) {
  if (s instanceof Date) return gbpDay_(s);
  var m = String(s).match(/^(\d{2})\/(\d{2})\/(\d{4})/);
  return m ? m[3] + '-' + m[2] + '-' + m[1] : '';
}
// "The Golden Apple - Craft Beer House" → "Golden Apple" (reads well after "au").
function gbpVenue_(s) { return String(s || '').split(/\s[-–|]\s/)[0].replace(/^the\s+/i, '').trim(); }
function gbpClip_(s, n) { s = String(s || ''); return s.length > n ? s.slice(0, n - 1).trim() + '…' : s; }
function gbpNorm_(s) { return String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '').replace(/[^a-z0-9]+/g, ' ').trim(); }
function gbpHash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + (b & 255).toString(16)).slice(-2); }).join('');
}

if (typeof module !== 'undefined') module.exports = { gbpEventPosts_: gbpEventPosts_, gbpFoodMenus_: gbpFoodMenus_, gbpEventImage_: gbpEventImage_, gbpSuggest_: gbpSuggest_ };

// ---------------------------------------------------------------------------
// Checks what Google did with each post (LIVE, PROCESSING, REJECTED) → Posts column I.
function gbpCheckPosts() {
  var sh = gbpSheet_().getSheetByName('Posts');
  sh.getRange(1, 9, 1, 2).setValues([['État Google', 'Vérifié le']]);
  var n = { LIVE: 0 }, other = [];
  gbpRows_(sh).forEach(function (r) {
    if (r['Statut'] !== 'en ligne' || !r['Post']) return;
    var state;
    try { state = gbpFetch_('https://mybusiness.googleapis.com/v4/' + r['Post'], 'get').state || '?'; }
    catch (err) { state = 'ÉCHEC ' + err.message; }
    sh.getRange(r._row, 9, 1, 2).setValues([[state, gbpNow_()]]);
    n[state] = (n[state] || 0) + 1;
    if (state !== 'LIVE') other.push(r['Événement'] + ' ' + r['Date'] + ' : ' + state);
  });
  gbpLog_('Posts', '', JSON.stringify(n) + (other.length ? ' | ' + other.join(' ; ') : ''));
}

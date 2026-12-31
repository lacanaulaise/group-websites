// Pub La Canaulaise Worker: serves the static site, plus small JSON endpoints under /api/.
// /api/hours — opening, kitchen and happy-hour times read from the Google listing (Places API New),
// cached at the edge for 6 hours so Google is called only a few times a day.

// Google listing: found once by name and address (or set PLACE_ID in wrangler vars).
const PLACE_QUERY = 'Pub La Canaulaise, 7 rue du Maréchal Leclerc, 33680 Lacanau';
const VENUE = 'la-canaulaise';
const HOURS_TTL_SECONDS = 6 * 60 * 60;

export default {
  // Weekly: warn James before the Facebook token expires, and renew the Instagram Login token (valid 60 days) and keep it in KV.
  async scheduled(event, env, ctx) {
    ctx.waitUntil(refreshInstagramToken(env));
    ctx.waitUntil(warnMetaToken(env));
  },
  async fetch(request, env, ctx) {
    const url = new URL(request.url);
    // www and http → https on the bare domain, one address for Google
    const insecure = url.protocol === 'http:' && url.hostname === SITE_HOST;
    if (url.hostname === 'www.' + SITE_HOST || insecure) return Response.redirect('https://' + SITE_HOST + url.pathname + url.search, 301);
    if (url.pathname === '/robots.txt') return robots(url);
    const res = await route(request, env, ctx, url);
    // Preview addresses and private pages stay out of search engines.
    if (url.hostname !== SITE_HOST || PRIVATE_PATHS.some((p) => url.pathname.startsWith(p))) {
      const out = new Response(res.body, res);
      out.headers.set('X-Robots-Tag', 'noindex, nofollow');
      return out;
    }
    return res;
  },
};

const SITE_HOST = 'lacanaulaise-pub.fr';
const PRIVATE_PATHS = ['/equipe', '/reservation/', '/en/reservation/', '/api/'];

function robots(url) {
  const live = url.hostname === SITE_HOST;
  const body = live
    ? `User-agent: *\nDisallow: /equipe/\nDisallow: /reservation/\nDisallow: /en/reservation/\nDisallow: /api/\n\nSitemap: https://${SITE_HOST}/sitemap.xml\n`
    : 'User-agent: *\nDisallow: /\n';
  return new Response(body, { headers: { 'Content-Type': 'text/plain; charset=utf-8' } });
}

async function route(request, env, ctx, url) {
    if (url.pathname === '/api/hours') return hours(request, env, ctx);
    if (url.pathname === '/api/booking' && request.method === 'POST') return booking(request, env, ctx);
    if (url.pathname === '/api/privatisation' && request.method === 'POST') return privatisation(request, env);
    if (url.pathname === '/api/carte') return carte(request, env, ctx);
    if (url.pathname === '/api/instagram') return instagram(request, env, ctx);
    if (url.pathname === '/api/meta-token') return metaToken(request, env, ctx);
    if (url.pathname === '/api/events') return events(request, env, ctx);
    if (url.pathname.startsWith('/api/ev-img/')) return eventImage(request, env, ctx, url.pathname.slice(12));
    if (url.pathname.startsWith('/api/ig-img/')) return instagramImage(request, env, ctx, url.pathname.slice(12));
    if (url.pathname.startsWith('/api/beer-img/')) return beerImage(request, ctx, url.pathname.slice(14));
    if (url.pathname === '/api/newsletter' && request.method === 'POST') return newsletter(request, env);
    return page(request, env);
}

// Static files. Cloudflare sends /page to /page/ with a temporary redirect (307), which lets Google keep
// the address without the slash in its index. Make it permanent so only the canonical address is kept.
async function page(request, env) {
  const res = await env.ASSETS.fetch(request);
  if (res.status !== 307 || !res.headers.has('Location')) return res;
  return new Response(null, { status: 301, headers: res.headers });
}

// --- Privatisation requests -------------------------------------------------
// The form posts here; the Worker validates it and hands it to a small Google Apps Script
// (tools/form-relay.gs) that emails the pub and logs the request in a Sheet.
// The recipient is fixed here per venue, never taken from the form.
// Secrets (Cloudflare dashboard): FORM_RELAY_URL, FORM_RELAY_SECRET
const PRIVATISATION_TO = { 'la-canaulaise': 'pub@lacanaulaise.fr' };
// Copied on every privatisation request, all venues.
const PRIVATISATION_CC = ['james@lacanaulaise.fr', 'celine@lacanaulaise.fr'];

async function privatisation(request, env) {
  let form;
  try { form = await request.formData(); } catch { return json({ ok: false, error: 'bad form' }, 400); }
  const get = (k, max = 200) => String(form.get(k) || '').trim().slice(0, max);

  if (get('website')) return json({ ok: true }); // honeypot filled: quietly ignore bots
  const data = {
    venue: get('venue', 40),
    name: get('name'), email: get('email'), phone: get('phone', 40),
    date: get('date', 20), guests: get('guests', 10), type: get('type', 60),
    budget: get('budget'), message: get('message', 3000),
  };
  const to = PRIVATISATION_TO[data.venue];
  if (!to) return json({ ok: false, error: 'unknown venue' }, 400);
  if (!data.name || !/^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(data.email) || !data.date || !data.guests) {
    return json({ ok: false, error: 'missing fields' }, 400);
  }
  if (!env.FORM_RELAY_URL || !env.FORM_RELAY_SECRET) return json({ ok: false, error: 'relay not configured' }, 500);

  const res = await fetch(env.FORM_RELAY_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({ secret: env.FORM_RELAY_SECRET, kind: 'privatisation', to, cc: PRIVATISATION_CC.join(','), ...data }),
    redirect: 'follow',
  });
  const out = await res.json().catch(() => ({}));
  return out.ok ? json({ ok: true }) : json({ ok: false, error: 'relay failed' }, 502);
}

// --- Newsletter sign-ups -----------------------------------------------------
// With BREVO_API_KEY set: the address goes to the venue's Brevo list through a double opt-in
// (Brevo emails a confirmation link; the contact joins the list only once they click it).
// Every sign-up is still logged in the "Newsletter" tab of the relay Sheet, as a backup.
// Settings (vars): BREVO_LIST_ID, BREVO_DOI_TEMPLATE_FR, BREVO_DOI_TEMPLATE_EN (EN falls back to FR).
async function newsletter(request, env) {
  let form;
  try { form = await request.formData(); } catch { return json({ ok: false, error: 'bad form' }, 400); }
  if (String(form.get('website') || '')) return json({ ok: true }); // honeypot
  const email = String(form.get('email') || '').trim().slice(0, 200);
  if (!/^[^\s@]+@[^\s@]+\.[^\s@]+$/.test(email)) return json({ ok: false, error: 'email' }, 400);
  const lang = form.get('lang') === 'en' ? 'en' : 'fr';
  const [brevo, logged] = await Promise.all([brevoOptIn(request, env, email, lang), logSignup(env, email, lang)]);
  if (brevo) return json({ ok: true, confirm: true });
  return logged ? json({ ok: true }) : json({ ok: false, error: 'failed' }, 502);
}

// Brevo double opt-in. Returns true once Brevo has accepted it (confirmation email on its way).
async function brevoOptIn(request, env, email, lang) {
  const listId = Number(env.BREVO_LIST_ID);
  const templateId = Number((lang === 'en' && env.BREVO_DOI_TEMPLATE_EN) || env.BREVO_DOI_TEMPLATE_FR);
  if (!env.BREVO_API_KEY || !listId || !templateId) return false;
  const back = new URL(lang === 'en' ? '/en/' : '/', request.url);
  back.search = 'newsletter=ok';
  back.hash = 'newsletter';
  try {
    const res = await fetch('https://api.brevo.com/v3/contacts/doubleOptinConfirmation', {
      method: 'POST',
      headers: { 'api-key': env.BREVO_API_KEY, 'Content-Type': 'application/json', Accept: 'application/json' },
      body: JSON.stringify({ email, includeListIds: [listId], templateId, redirectionUrl: back.toString(), attributes: { LANGUE: lang } }),
    });
    if (!res.ok) console.log('brevo', res.status, await res.text());
    return res.ok;
  } catch (e) {
    console.log('brevo', String(e));
    return false;
  }
}

// Backup log in the "Demandes sites web" Sheet (tab Newsletter) through the form relay.
async function logSignup(env, email, lang) {
  if (!env.FORM_RELAY_URL || !env.FORM_RELAY_SECRET) return false;
  try {
    const res = await fetch(env.FORM_RELAY_URL, {
      method: 'POST',
      headers: { 'Content-Type': 'application/json' },
      body: JSON.stringify({ secret: env.FORM_RELAY_SECRET, kind: 'newsletter', venue: VENUE, email, lang }),
      redirect: 'follow',
    });
    const out = await res.json().catch(() => ({}));
    return !!out.ok;
  } catch {
    return false;
  }
}

// --- Beer images (EasyBeer product photos) -------------------------------------
// /api/beer-img/<EasyBeer product id>?u=<EasyBeer image uid>: fetched once, cached 30 days.
async function beerImage(request, ctx, id) {
  if (!/^\d+$/.test(id)) return new Response('Not found', { status: 404 });
  const u = new URL(request.url).searchParams.get('u') || '';
  if (!/^\d*$/.test(u)) return new Response('Not found', { status: 404 });
  const cache = caches.default;
  const cacheKey = new Request(new URL(`/api/beer-img/${id}?u=${u}`, request.url).toString());
  const cached = await cache.match(cacheKey);
  if (cached) return cached;
  const res = await fetch(`https://api.easybeer.fr/image/produit/${id}?uid=${u}&size=200`);
  const type = res.headers.get('content-type') || '';
  if (!res.ok || !type.startsWith('image/')) return new Response('Not found', { status: 404 });
  const out = new Response(res.body, { headers: { 'Content-Type': type, 'Cache-Control': 'public, max-age=2592000' } });
  ctx.waitUntil(cache.put(cacheKey, out.clone()));
  return out;
}

// Place ID from a one-off text search, cached 30 days at the edge.
async function findPlaceId(env) {
  const cache = caches.default;
  const key = new Request('https://cache.local/place-id?q=' + encodeURIComponent(PLACE_QUERY));
  const hit = await cache.match(key);
  if (hit) return hit.text();
  if (!env.GOOGLE_PLACES_KEY) return null;
  const res = await fetch('https://places.googleapis.com/v1/places:searchText', {
    method: 'POST',
    headers: { 'Content-Type': 'application/json', 'X-Goog-Api-Key': env.GOOGLE_PLACES_KEY, 'X-Goog-FieldMask': 'places.id' },
    body: JSON.stringify({ textQuery: PLACE_QUERY, languageCode: 'fr' }),
  });
  const d = await res.json().catch(() => ({}));
  const id = d.places && d.places[0] && d.places[0].id;
  if (id) await cache.put(key, new Response(id, { headers: { 'Cache-Control': 'public, max-age=2592000' } }));
  return id || null;
}

async function hours(request, env, ctx) {
  const cache = caches.default;
  const cacheKey = new Request(new URL('/api/hours?v=3', request.url).toString()); // bump v to force a refresh
  const cached = await cache.match(cacheKey);
  if (cached) return cached;

  if (!env.GOOGLE_PLACES_KEY) return json({ error: 'GOOGLE_PLACES_KEY secret is not set' }, 500);

  const placeId = env.PLACE_ID || await findPlaceId(env);
  if (!placeId) return json({ error: 'place not found' }, 502);
  const res = await fetch(`https://places.googleapis.com/v1/places/${placeId}?languageCode=fr`, {
    headers: {
      'X-Goog-Api-Key': env.GOOGLE_PLACES_KEY,
      'X-Goog-FieldMask': [
        'regularOpeningHours',
        'currentOpeningHours',
        'regularSecondaryOpeningHours',
        'currentSecondaryOpeningHours',
        'utcOffsetMinutes',
      ].join(','),
    },
  });
  if (!res.ok) return json({ error: 'Google Places request failed', status: res.status }, 502);
  const place = await res.json();

  const secondary = (type) =>
    (place.regularSecondaryOpeningHours || []).find((h) => h.secondaryHoursType === type) || null;

  const body = {
    fetchedAt: new Date().toISOString(),
    openNow: place.currentOpeningHours?.openNow ?? null,
    opening: place.regularOpeningHours?.weekdayDescriptions || [],
    // Includes holiday / special closures Google knows about for the coming days.
    thisWeek: place.currentOpeningHours?.weekdayDescriptions || [],
    kitchen: secondary('KITCHEN')?.weekdayDescriptions || [],
    happyHour: secondary('HAPPY_HOUR')?.weekdayDescriptions || [],
  };

  const response = json(body, 200, { 'Cache-Control': `public, max-age=${HOURS_TTL_SECONDS}` });
  ctx.waitUntil(cache.put(cacheKey, response.clone()));
  return response;
}

function json(data, status = 200, extra = {}) {
  return new Response(JSON.stringify(data, null, 2), {
    status,
    headers: { 'Content-Type': 'application/json; charset=utf-8', ...extra },
  });
}

// --- La carte ----------------------------------------------------------------
// Reads the "Carte site web" Sheet tab (published as CSV, URL in the CARTE_CSV_URL
// variable), written every morning from the Monora till by tools/monora_web_menu.gs.
// Keeps rows with Afficher = oui and Statut = actif, groups them by rubrique and merges
// the sizes of one drink (25 cl / 50 cl / 1,5 L) into a single line. Cached 1 hour.
const CARTE_TTL_SECONDS = 60 * 60;
const CARTE_ORDER = [
  'Formules', 'À partager', 'Burgers & plats', 'Desserts',
  'Bières à la pression', 'Bières en bouteille', 'Cocktails', 'Sans alcool', 'Apéritifs', 'Vins',
  'Spiritueux & long drinks', 'Digestifs', 'Softs', 'Boissons chaudes', 'À emporter',
];
const FOOD = new Set(['Formules', 'À partager', 'Burgers & plats', 'Desserts']);
const FORMAT_ORDER = ['25 cl', '33 cl', '50 cl', '75 cl', '1 L', '1,5 L'];

async function carte(request, env, ctx) {
  const cache = caches.default;
  const cacheKey = new Request(new URL('/api/carte?v=2', request.url).toString());
  const cached = await cache.match(cacheKey);
  if (cached) return cached;
  if (!env.CARTE_CSV_URL) return json({ error: 'CARTE_CSV_URL is not set' }, 500);

  // Last good copy, kept 30 days: if the Sheet is ever unreachable the site keeps its menu.
  const lastKey = new Request(new URL('/api/carte-last?v=1', request.url).toString());
  const res = await fetch(env.CARTE_CSV_URL, { redirect: 'follow' });
  if (!res.ok) {
    const last = await cache.match(lastKey);
    if (last) return new Response(last.body, { headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'public, max-age=300' } });
    return json({ error: 'menu sheet unavailable', status: res.status }, 502);
  }
  const rows = parseCsv(await res.text());
  const head = rows.shift() || [];
  const col = (name) => head.indexOf(name);
  const c = {
    rub: col('Rubrique'), price: col('Prix TTC'), hh: col('Prix happy hour'), fmt: col('Format'),
    name: col('Nom site'), desc: col('Description'), show: col('Afficher'), order: col('Ordre'), status: col('Statut'),
  };
  const num = (s) => {
    const n = parseFloat(String(s || '').replace(/[^\d,.-]/g, '').replace(',', '.'));
    return Number.isFinite(n) ? n : null;
  };

  const sections = new Map();
  for (const r of rows) {
    if ((r[c.show] || '').trim().toLowerCase() !== 'oui') continue;
    if ((r[c.status] || '').trim() !== 'actif') continue;
    const rub = (r[c.rub] || '').trim();
    const name = (r[c.name] || '').trim();
    const price = num(r[c.price]);
    if (!rub || !name || price == null) continue;
    if (!sections.has(rub)) sections.set(rub, new Map());
    const items = sections.get(rub);
    const item = items.get(name) || { name, desc: '', order: null, prices: [] };
    if (!item.desc && r[c.desc]) item.desc = r[c.desc].trim();
    const o = num(r[c.order]);
    if (o != null && (item.order == null || o < item.order)) item.order = o;
    const format = (r[c.fmt] || '').trim();
    // The till has a few duplicate articles (same name, size and price): show them once.
    if (!item.prices.some((p) => p.format === format && p.price === price)) {
      item.prices.push({ format, price, hh: num(r[c.hh]) });
    }
    items.set(name, item);
  }

  const out = [];
  const names = [...sections.keys()].sort((a, b) => rank(a) - rank(b) || a.localeCompare(b, 'fr'));
  for (const title of names) {
    const items = [...sections.get(title).values()].map((i) => ({
      ...i,
      prices: i.prices.sort((a, b) => FORMAT_ORDER.indexOf(a.format) - FORMAT_ORDER.indexOf(b.format)),
    }));
    items.sort((a, b) => (a.order ?? 999) - (b.order ?? 999) || a.name.localeCompare(b.name, 'fr'));
    out.push({ title, food: FOOD.has(title), items });
  }

  const response = json({ fetchedAt: new Date().toISOString(), sections: out }, 200,
    { 'Cache-Control': `public, max-age=${CARTE_TTL_SECONDS}` });
  ctx.waitUntil(cache.put(cacheKey, response.clone()));
  ctx.waitUntil(cache.put(lastKey, new Response(JSON.stringify({ fetchedAt: new Date().toISOString(), sections: out }), {
    headers: { 'Content-Type': 'application/json; charset=utf-8', 'Cache-Control': 'public, max-age=2592000' } })));
  return response;
}

function rank(title) {
  const i = CARTE_ORDER.indexOf(title);
  return i < 0 ? 99 : i;
}

// Minimal RFC 4180 CSV parser (quoted fields, doubled quotes, newlines inside quotes).
function parseCsv(text) {
  const rows = []; let row = []; let field = ''; let q = false;
  for (let i = 0; i < text.length; i++) {
    const ch = text[i];
    if (q) {
      if (ch === '"') { if (text[i + 1] === '"') { field += '"'; i++; } else q = false; }
      else field += ch;
    } else if (ch === '"') q = true;
    else if (ch === ',') { row.push(field); field = ''; }
    else if (ch === '\n') { row.push(field); rows.push(row); row = []; field = ''; }
    else if (ch !== '\r') field += ch;
  }
  if (field !== '' || row.length) { row.push(field); rows.push(row); }
  return rows;
}

// --- Instagram ------------------------------------------------------------------
// Latest posts of the pub's Instagram professional account, via the Instagram Graph API
// (account linked to the Facebook Page). Images are re-served from this site
// (/api/ig-img/<id>): Instagram CDN links expire and would load Meta trackers.
// A caption containing #nosite keeps a post off the website.
// Secret: IG_ACCESS_TOKEN (long-lived Page token) · Variable: IG_USER_ID
const IG_TTL_SECONDS = 60 * 60;
const IG_IMG_TTL_SECONDS = 7 * 24 * 60 * 60;
const IG_COUNT = 6;

async function instagramFeed(request, env, ctx) {
  const cache = caches.default;
  const cacheKey = new Request(new URL('/api/instagram-raw?v=1', request.url).toString());
  const cached = await cache.match(cacheKey);
  if (cached) return cached.json();
  const api = await igMediaApi(env, 24);
  if (!api) return { error: 'no Instagram token set' };
  let res = await fetch(api);
  // IG_LOGIN_TOKEN may not see this account: try the Facebook-linked route (META_TOKEN) as well.
  const backup = igBackupApi(env, 24);
  if (!res.ok && backup && api !== backup) res = await fetch(backup);
  if (!res.ok) {
    const e = await res.json().catch(() => ({}));
    return { error: 'instagram request failed', status: res.status, detail: e.error?.message };
  }
  const data = await res.json();
  const posts = (data.data || [])
    .filter((p) => !/#nosite\b/i.test(p.caption || ''))
    .map((p) => ({
      id: p.id,
      src: p.media_type === 'VIDEO' ? p.thumbnail_url : p.media_url,
      permalink: p.permalink,
      caption: (p.caption || '').split('\n')[0].slice(0, 140),
      timestamp: p.timestamp,
    }))
    .filter((p) => p.src)
    .slice(0, IG_COUNT);
  const out = { fetchedAt: new Date().toISOString(), posts };
  ctx.waitUntil(cache.put(cacheKey, new Response(JSON.stringify(out), {
    headers: { 'Content-Type': 'application/json', 'Cache-Control': `public, max-age=${IG_TTL_SECONDS}` },
  })));
  return out;
}

async function instagram(request, env, ctx) {
  const feed = await instagramFeed(request, env, ctx);
  if (feed.error) return json(feed, 502);
  return json({
    fetchedAt: feed.fetchedAt,
    posts: feed.posts.map(({ id, permalink, caption, timestamp }) =>
      ({ id, permalink, caption, timestamp, img: `/api/ig-img/${id}` })),
  }, 200, { 'Cache-Control': 'public, max-age=600' });
}

async function instagramImage(request, env, ctx, id) {
  if (!/^\d+$/.test(id)) return new Response('Not found', { status: 404 });
  const cache = caches.default;
  const cacheKey = new Request(new URL(`/api/ig-img/${id}?v=1`, request.url).toString());
  const cached = await cache.match(cacheKey);
  if (cached) return cached;

  const feed = await instagramFeed(request, env, ctx);
  let post = (feed.posts || []).find((p) => p.id === id);
  if (!post) post = ((await instagramArchive(request, env, ctx)).posts || []).find((p) => p.id === id);
  if (!post) return new Response('Not found', { status: 404 });
  const img = await fetch(post.src);
  if (!img.ok) return new Response('Image unavailable', { status: 502 });
  const response = new Response(img.body, {
    headers: {
      'Content-Type': img.headers.get('Content-Type') || 'image/jpeg',
      'Cache-Control': `public, max-age=${IG_IMG_TTL_SECONDS}`,
    },
  });
  ctx.waitUntil(cache.put(cacheKey, response.clone()));
  return response;
}

// --- Instagram archive → photos for events -----------------------------------------------------
// Up to ~300 past posts (cached 1 day). An event with no photo of its own gets the most recent
// past post whose caption matches it (karaoke, rugby/UBB, quiz, darts, the event's own words…).
const IG_ARCHIVE_TTL = 24 * 60 * 60;
const IG_ARCHIVE_PAGES = 3;
const EV_KEYWORDS = {
  karaoke: /karaok/, quiz: /quiz|blind ?test/, flechettes: /darts?\b|flechette/, tournoi: /darts?\b|flechette|tournoi/,
  rugby: /rugby|\bubb\b|top ?14|6 nations|six nations|xv de france|champions cup/,
  foot: /foot|ligue 1|\bpsg\b|\bom\b|girondins|champions league|ligue des champions|coupe du monde/,
  nfl: /\bnfl\b|super ?bowl/, concert: /concert|live music|en live|\blive\b|groupe/,
};
const EV_STOP = new Set(['match', 'soiree', 'night', 'nuit', 'pour', 'avec', 'dans', 'notre', 'votre', 'live', 'the', 'and', 'les', 'des', 'une', 'day', 'party', 'evening', 'special',
  'pint', 'pints', 'biere', 'bieres', 'beer', 'beers', 'pub', 'bar', 'golden', 'apple', 'canaulaise', 'contre',
  'concert', 'karaoke', 'quiz', 'tournoi', 'flechettes', 'rugby', 'foot', 'samedi', 'vendredi', 'dimanche']);
const EV_MONTHS = ['janv', 'fevr', 'mars', 'avri', 'mai', 'juin', 'juil', 'aout', 'sept', 'octo', 'nove', 'dece'];
const EV_DATE_RE = /\b(\d{1,2})(?:er)? (janv|fevr|mars|avri|mai|juin|juil|aout|sept|octo|nove|dece)[a-z]*/g;
const evNorm = (s) => String(s || '').toLowerCase().normalize('NFD').replace(/[̀-ͯ]/g, '');

const IG_FIELDS = 'id,caption,media_type,media_url,thumbnail_url,permalink,timestamp';

async function igMediaApi(env, limit) {
  const fields = IG_FIELDS;
  const igToken = await instagramToken(env);
  if (igToken && igToken.startsWith('EAA') && env.IG_USER_ID)
    return `https://graph.facebook.com/${env.IG_USER_ID}/media?fields=${fields}&limit=${limit}&access_token=${encodeURIComponent(igToken)}`;
  if (igToken && !igToken.startsWith('EAA'))
    return `https://graph.instagram.com/me/media?fields=${fields}&limit=${limit}&access_token=${encodeURIComponent(igToken)}`;
  return igBackupApi(env, limit);
}

// Facebook-linked route: the Meta user token that sees the Page linked to the Instagram account.
function igBackupApi(env, limit) {
  const t = cleanToken(env.META_TOKEN || env.IG_ACCESS_TOKEN || '');
  if (!t || !env.IG_USER_ID) return null;
  return `https://graph.facebook.com/${env.IG_USER_ID}/media?fields=${IG_FIELDS}&limit=${limit}&access_token=${encodeURIComponent(t)}`;
}

async function instagramArchive(request, env, ctx) {
  const cache = caches.default;
  const cacheKey = new Request(new URL('/api/instagram-archive?v=2', request.url).toString());
  const cached = await cache.match(cacheKey);
  if (cached) return cached.json();
  let url = await igMediaApi(env, 100);
  const backup = igBackupApi(env, 100);
  if (!url) url = backup;
  if (!url) return { posts: [] };
  const posts = [];
  for (let i = 0; i < IG_ARCHIVE_PAGES && url; i++) {
    let res = await fetch(url);
    if (!res.ok && i === 0 && backup && url !== backup) res = await fetch(url = backup); // Facebook-linked route as a second try
    if (!res.ok) break;
    const data = await res.json();
    for (const p of data.data || []) {
      const src = p.media_type === 'VIDEO' ? p.thumbnail_url : p.media_url;
      if (!src || /#nosite\b/i.test(p.caption || '')) continue;
      posts.push({ id: p.id, src, text: evNorm(p.caption), timestamp: p.timestamp });
    }
    url = data.paging && data.paging.next;
  }
  const out = { fetchedAt: new Date().toISOString(), posts };
  if (posts.length) ctx.waitUntil(cache.put(cacheKey, new Response(JSON.stringify(out), {
    headers: { 'Content-Type': 'application/json', 'Cache-Control': `public, max-age=${IG_ARCHIVE_TTL}` },
  })));
  return out;
}

// Best past post for an event: words of its name count double, its category's keywords once.
function igPhotoFor(ev, posts) {
  const words = (evNorm(ev.name).match(/[a-z0-9]{3,}/g) || []).filter((w) => !EV_STOP.has(w));
  const kw = EV_KEYWORDS[ev.category];
  const [, mm, dd] = String(ev.date || '').split('-');
  const evDay = +dd + '/' + +mm;
  let best = null, bestScore = 0;
  for (const p of posts) {
    // Skip weekly programme / agenda posts: they mention every kind of event.
    if (/program|planning|agenda|this week|cette semaine|de la semaine|du mois/.test(p.text)) continue;
    if (Object.values(EV_KEYWORDS).filter((re) => re.test(p.text)).length >= 3) continue;
    // A flyer announcing another date ("samedi 19 décembre") is only good for that date.
    const dates = [...p.text.matchAll(EV_DATE_RE)].map((m) => +m[1] + '/' + (EV_MONTHS.indexOf(m[2].slice(0, 4)) + 1));
    if (dates.length && !dates.includes(evDay)) continue;
    let score = words.filter((w) => new RegExp('\\b' + w + '\\b').test(p.text)).length * 2;
    if (kw && kw.test(p.text)) score += 1;
    if (score > bestScore) { best = p; bestScore = score; } // posts are newest first: ties keep the newest
  }
  if (!best) return null;
  // Named events (concerts, theme nights) need their own words in the caption; another band's flyer won't do.
  if (/^(concert|soiree|special)$/.test(ev.category || '') ? bestScore < 2 : !(bestScore >= 2 || (kw && kw.test(best.text)))) return null;
  return best;
}

// Events without their own photo (Facebook cover) get one from the Instagram archive.
async function withInstagramPhotos(list, request, env, ctx) {
  const need = list.filter((e) => !/^\/api\/ev-img\//.test(e.img || ''));
  if (!need.length) return list;
  const arch = await instagramArchive(request, env, ctx).catch(() => ({ posts: [] }));
  for (const e of need) {
    const p = igPhotoFor(e, arch.posts || []);
    if (p) { e.img = `/api/ig-img/${p.id}`; e.imgSource = 'instagram'; }
  }
  return list;
}

// --- Facebook events ------------------------------------------------------------------
// Upcoming events of the pub's Facebook Page. The Meta token (secret META_TOKEN, or the older
// IG_ACCESS_TOKEN) is a user token that can see the Page; the Page token is derived from it.
// Cover images are re-served from this site (/api/ev-img/<id>). Cached 1 hour.
const FB_PAGE_ID = '156975361826333'; // Bière et Pub La Canaulaise
const EV_TTL_SECONDS = 15 * 60;

async function eventsFeed(request, env, ctx) {
  const cache = caches.default;
  const cacheKey = new Request(new URL('/api/events-raw?v=1', request.url).toString());
  const cached = await cache.match(cacheKey);
  if (cached) return cached.json();
  const token = cleanToken(env.META_TOKEN || env.IG_ACCESS_TOKEN || '');
  if (!token) return { error: 'META_TOKEN not set' };

  // Page token for our Page (a user token lists the Pages it manages with their tokens).
  let pageToken = token;
  const acc = await (await fetch('https://graph.facebook.com/me/accounts?fields=id,access_token&limit=50&access_token=' +
    encodeURIComponent(token))).json();
  const mine = (acc.data || []).find((p) => p.id === FB_PAGE_ID);
  if (mine && mine.access_token) pageToken = mine.access_token;

  const fields = 'id,name,description,start_time,end_time,cover,ticket_uri,is_canceled';
  const res = await fetch(`https://graph.facebook.com/${FB_PAGE_ID}/events?time_filter=upcoming&fields=${fields}` +
    `&limit=25&access_token=${encodeURIComponent(pageToken)}`);
  const data = await res.json();
  if (data.error) return { error: String(data.error.message || 'facebook error').replace(/EAA[A-Za-z0-9]+/g, '[token]') };
  const list = (data.data || [])
    .filter((e) => !e.is_canceled)
    .map((e) => ({
      id: e.id, name: e.name, start: e.start_time, end: e.end_time || null,
      description: (e.description || '').slice(0, 400),
      cover: e.cover && e.cover.source ? e.cover.source : null,
      ticket: e.ticket_uri || null,
      url: 'https://www.facebook.com/events/' + e.id,
    }))
    .sort((a, b) => a.start.localeCompare(b.start));
  const out = { fetchedAt: new Date().toISOString(), events: list };
  ctx.waitUntil(cache.put(cacheKey, new Response(JSON.stringify(out), {
    headers: { 'Content-Type': 'application/json', 'Cache-Control': `public, max-age=${EV_TTL_SECONDS}` },
  })));
  return out;
}

// --- Events from the pub's calendar Sheet --------------------------------------------
// tools/web_events.gs flattens "CALENDRIER The Golden Apple" into the tab EVENEMENTS GOLDEN APPLE
// (Date, Heure, Début, Titre, Catégorie), published as CSV → EVENTS_CSV_URL.
// Each category gets a photo from the 2025 shoot (public/img/photos/<name>-card.webp).
const EV_PHOTO = {
  concert: 'band', karaoke: 'singer', soiree: 'singer', special: 'singer', quiz: 'garden-tables',
  flechettes: 'garden-tables', tournoi: 'garden-tables', rugby: 'pints-live', foot: 'pints-live', nfl: 'pints-live',
};
const EV_LABEL = {
  concert: 'Concert', karaoke: 'Karaoké', quiz: 'Quiz', flechettes: 'Fléchettes', tournoi: 'Tournoi',
  rugby: 'Rugby', foot: 'Foot', nfl: 'NFL', special: 'Soirée', soiree: 'Soirée',
};

async function calendarFeed(request, env, ctx) {
  const cache = caches.default;
  const cacheKey = new Request(new URL('/api/events-cal?v=1', request.url).toString());
  const lastKey = new Request(new URL('/api/events-cal-last?v=1', request.url).toString());
  const cached = await cache.match(cacheKey);
  if (cached) return cached.json();
  const res = await fetch(env.EVENTS_CSV_URL, { redirect: 'follow' });
  if (!res.ok) {
    const last = await cache.match(lastKey);
    return last ? last.json() : { error: 'events sheet unavailable', status: res.status };
  }
  const rows = parseCsv(await res.text());
  const head = rows.shift() || [];
  const col = (n) => head.indexOf(n);
  const c = { date: col('Date'), time: col('Heure'), start: col('Début'), title: col('Titre'), cat: col('Catégorie') };
  const list = rows.filter((r) => r[c.date] && r[c.title]).map((r, i) => {
    const title = r[c.title].trim();
    let cat = (r[c.cat] || 'special').trim();
    if (/nfl/i.test(title)) cat = 'nfl';
    else if (cat === 'special' && /tourn/i.test(title) && /dart|fl[eé]ch/i.test(title)) cat = 'tournoi';
    else if (cat === 'special' && /concert|blind|halloween|xmas|no[eë]l|new year|soir/i.test(title)) cat = 'soiree';
    return {
      id: 'cal' + i, name: title, date: r[c.date], time: r[c.time] || '',
      start: r[c.start] || r[c.date] + 'T12:00:00', allDay: !r[c.time],
      category: cat, label: EV_LABEL[cat] || 'Au pub',
      img: `/img/photos/${EV_PHOTO[cat] || 'singer'}-card.webp`,
    };
  });
  const out = { fetchedAt: new Date().toISOString(), source: 'calendar', events: list };
  const body = JSON.stringify(out);
  ctx.waitUntil(cache.put(cacheKey, new Response(body, { headers: { 'Content-Type': 'application/json', 'Cache-Control': `public, max-age=${EV_TTL_SECONDS}` } })));
  ctx.waitUntil(cache.put(lastKey, new Response(body, { headers: { 'Content-Type': 'application/json', 'Cache-Control': 'public, max-age=2592000' } })));
  return out;
}

async function events(request, env, ctx) {
  // Calendar Sheet (all public events, matches included) + Facebook Page events (photo, link).
  // A Facebook event on the same day as a calendar entry with a word in common enriches it;
  // other Facebook events are added. Either source alone is enough.
  const [cal, fb] = await Promise.all([
    env.EVENTS_CSV_URL ? calendarFeed(request, env, ctx) : { events: [] },
    (env.META_TOKEN || env.IG_ACCESS_TOKEN) ? eventsFeed(request, env, ctx).catch((e) => ({ error: String(e) })) : { events: [] },
  ]);
  if (cal.error && fb.error) return json({ error: cal.error, facebook: fb.error }, 502);
  const list = (cal.events || []).map((e) => ({ ...e }));
  const ymd = (iso) => new Date(iso).toLocaleDateString('en-CA', { timeZone: 'Europe/Paris' });
  const words = (s) => new Set(String(s).toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '').match(/[a-z0-9]{4,}/g) || []);
  for (const f of fb.events || []) {
    const day = ymd(f.start);
    const fw = words(f.name);
    const same = list.find((e) => e.date === day && [...words(e.name)].some((w) => fw.has(w)));
    const extra = { url: f.ticket || f.url, img: f.cover ? `/api/ev-img/${f.id}` : null };
    if (same) Object.assign(same, { url: extra.url, img: extra.img || same.img });
    else {
      const n = f.name.toUpperCase();
      const cat = /FOOT|LIGUE|PSG|OM\b/.test(n) ? 'foot' : /RUGBY|UBB|TOP 14|XV\b|NATIONS/.test(n) ? 'rugby'
        : /KARAOK/.test(n) ? 'karaoke' : /CONCERT|LIVE|SC[EÈ]NE|DJ\b/.test(n) ? 'concert' : 'soiree';
      const time = new Date(f.start).toLocaleTimeString('fr-FR', { timeZone: 'Europe/Paris', hour: '2-digit', minute: '2-digit' });
      list.push({ id: f.id, name: f.name, date: day, time, start: f.start, allDay: false,
        category: cat, label: EV_LABEL[cat], url: extra.url, img: extra.img || `/img/photos/${EV_PHOTO[cat]}-card.webp` });
    }
  }
  const now = Date.now();
  const upcoming = list
    .filter((e) => new Date(e.start).getTime() + (e.allDay ? 12 : 3) * 3600e3 > now)
    .sort((a, b) => (a.date + (a.time || '99')).localeCompare(b.date + (b.time || '99')));
  // facebook: how many upcoming Page events were read, or why not (no token value is ever returned).
  const facebook = fb.error ? { error: String(fb.error).replace(/EAA[A-Za-z0-9]+|IG[A-Za-z0-9]{20,}/g, '[token]').slice(0, 120) } : { events: (fb.events || []).length };
  const shown = await withInstagramPhotos(upcoming.slice(0, 40), request, env, ctx);
  return json({ fetchedAt: new Date().toISOString(), facebook, events: shown }, 200, { 'Cache-Control': 'public, max-age=300' });
}

async function eventImage(request, env, ctx, id) {
  if (!/^\d+$/.test(id)) return new Response('Not found', { status: 404 });
  const cache = caches.default;
  const cacheKey = new Request(new URL(`/api/ev-img/${id}?v=1`, request.url).toString());
  const cached = await cache.match(cacheKey);
  if (cached) return cached;
  const feed = await eventsFeed(request, env, ctx);
  const ev = (feed.events || []).find((e) => e.id === id);
  if (!ev || !ev.cover) return new Response('Not found', { status: 404 });
  const img = await fetch(ev.cover);
  if (!img.ok) return new Response('Image unavailable', { status: 502 });
  const response = new Response(img.body, {
    headers: { 'Content-Type': img.headers.get('Content-Type') || 'image/jpeg', 'Cache-Control': 'public, max-age=604800' },
  });
  ctx.waitUntil(cache.put(cacheKey, response.clone()));
  return response;
}

// --- Facebook token expiry ------------------------------------------------------------
// META_TOKEN is a user token that lasts about 60 days and cannot be renewed automatically.
// The weekly cron asks Meta for its end date and emails James (through tools/form-relay.gs, kind
// "demande") every week once it has 21 days or less to go, or has stopped working.
// /api/meta-token shows the date, never the token.
const TOKEN_ALERT_TO = 'james@lacanaulaise.fr';
const TOKEN_ALERT_DAYS = 21;

async function metaTokenStatus(env) {
  const token = cleanToken(env.META_TOKEN || env.IG_ACCESS_TOKEN || '');
  if (!token) return { state: 'missing' };
  const t = encodeURIComponent(token);
  const res = await fetch(`https://graph.facebook.com/debug_token?input_token=${t}&access_token=${t}`);
  const body = await res.json().catch(() => ({}));
  const d = body.data;
  // Code 190: the token has expired or was revoked. Any other error says nothing about the token.
  if (body.error?.code === 190 || (d && d.is_valid === false)) return { state: 'invalid' };
  if (!d || !d.is_valid) return { state: 'unknown', code: body.error?.code || res.status };
  // Two limits: the token itself and the app's access to the data. 0 or absent = no limit.
  const ends = [d.expires_at, d.data_access_expires_at].filter((x) => x > 0);
  if (!ends.length) return { state: 'valid', expires: null, daysLeft: null };
  const end = Math.min(...ends) * 1000;
  return { state: 'valid', expires: new Date(end).toISOString(), daysLeft: Math.floor((end - Date.now()) / 86400e3) };
}

async function metaToken(request, env, ctx) {
  const cache = caches.default;
  const cacheKey = new Request(new URL('/api/meta-token?v=1', request.url).toString());
  const cached = await cache.match(cacheKey);
  if (cached) return cached;
  const res = json({ checkedAt: new Date().toISOString(), ...(await metaTokenStatus(env)) }, 200, { 'Cache-Control': 'public, max-age=3600' });
  ctx.waitUntil(cache.put(cacheKey, res.clone()));
  return res;
}

async function warnMetaToken(env) {
  const s = await metaTokenStatus(env);
  if (s.state === 'unknown') { console.error('Facebook token: expiry date unavailable', s.code); return; }
  if (s.state === 'missing' || (s.state === 'valid' && (s.daysLeft === null || s.daysLeft > TOKEN_ALERT_DAYS))) return;
  const when = s.state === 'invalid' ? 'ne fonctionne plus'
    : `expire le ${new Date(s.expires).toLocaleDateString('fr-FR', { timeZone: 'Europe/Paris' })} (${s.daysLeft} j)`;
  if (!env.FORM_RELAY_URL || !env.FORM_RELAY_SECRET) { console.error('Facebook token: relay not configured'); return; }
  const res = await fetch(env.FORM_RELAY_URL, {
    method: 'POST',
    headers: { 'Content-Type': 'application/json' },
    body: JSON.stringify({
      secret: env.FORM_RELAY_SECRET, kind: 'demande', venue: VENUE, subject: 'Jeton Facebook à renouveler',
      to: TOKEN_ALERT_TO, name: SITE_HOST, email: TOKEN_ALERT_TO, lang: 'fr', details: [['Jeton', when]],
      message: `Message automatique du site ${SITE_HOST}. Sans nouveau jeton, le fil Instagram du site s'arrête. ` +
        'Créez un nouveau jeton Facebook longue durée, puis remplacez META_TOKEN dans Cloudflare pour les deux Workers : ' +
        'pub-lacanaulaise et brasserie-lacanaulaise.',
    }),
    redirect: 'follow',
  });
  const out = await res.json().catch(() => ({}));
  if (!out.ok) console.error('Facebook token: warning email failed', res.status, out.error);
}

// --- Instagram Login token ----------------------------------------------------------
// IG_LOGIN_TOKEN (secret) is the long-lived token generated in the Meta app dashboard
// ("API Instagram avec Connexion Instagram"). It lasts 60 days; the weekly cron renews it
// and stores the fresh one in the KV namespace bound as STATE (if bound).
async function instagramToken(env) {
  if (env.STATE) {
    const stored = await env.STATE.get('ig_login_token');
    if (stored) return stored;
  }
  return env.IG_LOGIN_TOKEN ? cleanToken(env.IG_LOGIN_TOKEN) : null;
}

// Copy/paste often brings spaces, line breaks or quotes along.
function cleanToken(t) {
  return String(t).trim().replace(/^["']|["']$/g, '').replace(/\s+/g, '');
}

async function refreshInstagramToken(env) {
  const current = await instagramToken(env);
  if (!current || !env.STATE || current.startsWith('EAA')) return; // system user tokens never expire
  const r = await fetch('https://graph.instagram.com/refresh_access_token?grant_type=ig_refresh_token&access_token=' +
    encodeURIComponent(current));
  const d = await r.json();
  if (d.access_token) {
    await env.STATE.put('ig_login_token', d.access_token);
    await env.STATE.put('ig_login_token_refreshed', new Date().toISOString());
  }
}

// --- Table bookings -------------------------------------------------------------
// The booking pages post here; the Worker adds the pub key and the shared secret and passes the
// call to the booking Apps Script (tools/booking.gs), which keeps the booking book in a Google Sheet.
// Secrets (Cloudflare dashboard): BOOKING_URL (the /exec URL), BOOKING_SECRET.
const BOOKING_PUB = 'la-canaulaise';
const BOOKING_ACTIONS = new Set(['config', 'slots', 'book', 'lookup', 'cancel', 'decide', 'staff']);
const BOOKING_FIELDS = ['action', 'date', 'time', 'people', 'name', 'phone', 'email', 'comment', 'type', 'lang',
  'token', 'decision', 'pin', 'op', 'by', 'source', 'status', 'from', 'to', 'reason', 'notify', 'sendEmail'];

async function booking(request, env, ctx) {
  if (!env.BOOKING_URL || !env.BOOKING_SECRET) return json({ ok: false, error: 'not configured' }, 503);
  let d;
  try { d = await request.json(); } catch { return json({ ok: false, error: 'bad request' }, 400); }
  if (!d || !BOOKING_ACTIONS.has(d.action)) return json({ ok: false, error: 'bad request' }, 400);
  if (d.website) return json({ ok: true, status: 'request' }); // honeypot: pretend it worked
  const body = { secret: env.BOOKING_SECRET, pub: BOOKING_PUB };
  for (const k of BOOKING_FIELDS) if (d[k] !== undefined && d[k] !== null) body[k] = typeof d[k] === 'string' ? d[k].slice(0, 800) : d[k];
  if (d.action === 'book') {
    const ok = /^\d{4}-\d{2}-\d{2}$/.test(body.date || '') && /^\d{2}:\d{2}$/.test(body.time || '')
      && body.name && body.phone && /^[^@\s]+@[^@\s]+\.[^@\s]+$/.test(body.email || '');
    if (!ok) return json({ ok: false, error: 'invalid' }, 400);
  }
  let res;
  try {
    // Apps Script answers with a redirect to googleusercontent.com; fetch follows it.
    res = await fetch(env.BOOKING_URL, { method: 'POST', headers: { 'Content-Type': 'application/json' }, body: JSON.stringify(body) });
  } catch { return json({ ok: false, error: 'unreachable' }, 502); }
  const data = await res.json().catch(() => null);
  if (!data) return json({ ok: false, error: 'bad gateway' }, 502);
  // Newsletter box ticked on a booking that went through: same double opt-in as the newsletter form.
  if (d.action === 'book' && d.newsletter === true && data.ok) {
    const lang = body.lang === 'en' ? 'en' : 'fr';
    ctx.waitUntil(Promise.all([brevoOptIn(request, env, body.email, lang), logSignup(env, body.email, lang)]));
  }
  return json(data, data.ok ? 200 : (data.error === 'pin' ? 401 : 200), { 'Cache-Control': 'no-store' });
}

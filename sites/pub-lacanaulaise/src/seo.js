// Search and AI-assistant metadata shared by every page (Base.astro):
// Open Graph share tags and schema.org JSON-LD describing the venue, built from site.json.
// Opening hours are left out on purpose: the Google Business listing is the source of truth.
import site from './data/site.json';
import legal from './data/legal.json';

const abs = (p) => (p && p.startsWith('/') ? site.url + p : p);
const localePath = (lang, p) => (lang === 'en' ? '/en' + (p === '/' ? '/' : p) : p);

export function ogTags({ title, description, lang, pathname, image }) {
  return {
    'og:type': 'website',
    'og:site_name': site.name,
    'og:title': title,
    'og:description': description,
    'og:url': site.url + pathname,
    'og:image': abs(image || '/img/og.jpg'),
    'og:image:width': image ? undefined : '1200',
    'og:image:height': image ? undefined : '630',
    'og:locale': lang === 'en' ? 'en_GB' : 'fr_FR',
    'og:locale:alternate': lang === 'en' ? 'fr_FR' : 'en_GB',
  };
}

export function jsonLd({ lang, description }) {
  const s = site.schema || {};
  const id = site.url + '/#venue';
  const venue = {
    '@type': s.type || 'LocalBusiness',
    '@id': id,
    name: site.name,
    description,
    url: site.url + localePath(lang, '/'),
    image: abs('/img/og.jpg'),
    logo: abs(s.logo),
    telephone: site.phoneIntl,
    email: site.email,
    address: {
      '@type': 'PostalAddress',
      streetAddress: s.streetAddress,
      postalCode: s.postalCode,
      addressLocality: s.locality,
      addressRegion: 'Gironde',
      addressCountry: 'FR',
    },
    hasMap: site.mapsUrl,
    foundingDate: s.founded,
    servesCuisine: s.cuisine,
    menu: s.menu ? site.url + localePath(lang, '/carte/') : undefined,
    acceptsReservations: s.booking ? site.url + localePath(lang, '/reserver/') : undefined,
    sameAs: [site.instagramUrl, site.facebookUrl].filter(Boolean),
    parentOrganization: { '@type': 'Organization', name: legal.company, legalName: `${legal.company} ${legal.form}`, vatID: legal.vat, sameAs: site.linkedinUrl || undefined },
  };
  const website = {
    '@type': 'WebSite',
    '@id': site.url + '/#website',
    url: site.url + '/',
    name: site.name,
    inLanguage: ['fr-FR', 'en-GB'],
    publisher: { '@id': id },
  };
  return JSON.stringify({ '@context': 'https://schema.org', '@graph': [venue, website] });
}

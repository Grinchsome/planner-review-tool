import { addDay, clean, norm } from './workbook.mjs';

const postcodePattern = /\b(?:GIR\s*0AA|[A-PR-UWYZ][A-HK-Y]?\d[\dA-Z]?\s*\d[ABD-HJLNP-UW-Z]{2})\b/gi;
export const postcodes = text => [...new Set((clean(text).match(postcodePattern) || [])
  .map(value => value.toUpperCase().replace(/\s/g, '').replace(/(.{3})$/, ' $1')))];
export const postcode = text => {
  const exact = clean(text).toUpperCase().replace(/\s/g, '').replace(/(.{3})$/, ' $1');
  return postcodes(exact)[0] === exact ? exact : '';
};
export const colour = x => /^#[a-f\d]{6}$/i.test(x);
export const defaults = [
  { name: 'QS Admin', keyword: 'QS Admin', colour: '#80ff80' },
  { name: 'Annual Leave', keyword: 'Annual Leave', colour: '#d9c2f0' },
  { name: 'Travel', keyword: 'Travel', colour: '#fff2ac' },
  { name: 'Tentative / TBC', keyword: 'TBC', colour: '#f9cb9c' },
  { name: 'Missing postcode', keyword: 'Postcode needed', colour: '#f4cccc' },
];

const withoutPostcode = text => clean(text.replace(postcodePattern, ' ').replace(/\(\s*\)/g, '').replace(/[\s–-]+$/, ''));
const jobKey = text => norm(withoutPostcode(text)
  .replace(/\b(?:confirmed|unconfirmed|tentative|tbc)\b/gi, ' ')
  .replace(/\s*\((?:experience|uncosted)\)\s*$/i, '')
  .replace(/[^a-z0-9]+/gi, ' '));
const nonVenue = /^(?:annual leave|leave|qs admin|eqs duties|admin|adhoc\/admin|bank holiday|sick|day off|home working|work from home|wfh|travel|tbc)(?:\b|$)/i;
const generic = text => nonVenue.test(text) || /^(?:office|training|meeting)(?:\b|$)/i.test(text);
export function venueFor(text) {
  return clean(withoutPostcode(text).replace(/\([^)]*\)/g, '').replace(/\b\d{4,6}\b/g, '')
    .replace(/\b[A-Z]{3,5}\d{1,3}\b\s*[-–]?\s*/gi, ''))
    .replace(/^[\s–,/-]+|[\s–,/-]+$/g, '').split(/\s+-\s+/)[0] || clean(text);
}
const reference = text => withoutPostcode(text).match(/\b(?:[A-Z]{2,6}[- ]?\d{2,6}|\d{5,7})\b/i)?.[0]?.replace(/[ -]/g, '').toLowerCase();
function sameJob(a, b) {
  if (generic(a) || generic(b)) return false;
  const aCodes = postcodes(a), bCodes = postcodes(b);
  if (aCodes.length && bCodes.length && !aCodes.some(code => bCodes.includes(code))) return false;
  if (jobKey(a) && jobKey(a) === jobKey(b)) return true;
  const aRef = reference(a), bRef = reference(b);
  const aVenue = jobKey(venueFor(a)), bVenue = jobKey(venueFor(b));
  if (aRef && bRef && aRef !== bRef) return false;
  if (aVenue.length >= 5 && aVenue === bVenue && (aRef || aCodes.some(p => bCodes.includes(p)))) return true;
  return Boolean(aRef && aRef === bRef && aVenue.length >= 7 &&
    (bVenue.startsWith(aVenue + ' ') || (bVenue.length >= 7 && aVenue.startsWith(bVenue + ' '))));
}
export const routeKey = (from, to) => from + ' → ' + to;
export const returnRouteKey = (from, to) => [from, to].sort().join(' → ');
const round = number => Math.round(number * 10) / 10;

function miles(from, to, settings) {
  if (!from || !to) return null;
  if (from === to) return { miles: 0, kind: 'Road' };
  const savedReturn = settings.returnRoutes[returnRouteKey(from, to)];
  if (savedReturn !== undefined) return { miles: round(savedReturn), kind: 'Road' };
  const out = settings.routes[routeKey(from, to)], back = settings.routes[routeKey(to, from)];
  if (out !== undefined && back !== undefined) return { miles: round(out + back), kind: 'Road' };
  const a = settings.coordinates[from], b = settings.coordinates[to];
  if (!a || !b) return null;
  const radians = x => x * Math.PI / 180;
  const h = Math.sin(radians(b[0] - a[0]) / 2) ** 2 +
    Math.cos(radians(a[0])) * Math.cos(radians(b[0])) * Math.sin(radians(b[1] - a[1]) / 2) ** 2;
  return { miles: round(4 * 3958.76 * Math.asin(Math.sqrt(Math.min(1, h)))), kind: 'Straight-line' };
}

export function review(book, person, from, to, settings) {
  const output = [], problems = [];
  const coverage = book.coverage.get(person);
  for (let date = from; date <= to; date = addDay(date)) {
    if (!coverage?.has(date)) problems.push(date);
    const jobs = book.jobs.get(date);
    const title = jobs?.get(person);
    if (!title) continue;
    const found = postcodes(title), venue = venueFor(title);
    const savedVenue = [norm(title), norm(withoutPostcode(title)), norm(venue)].find(key => Object.hasOwn(settings.venues, key));
    const venueKey = found.length || nonVenue.test(title) ? '' : (savedVenue || norm(venue));
    const code = found.join(' / ') || (savedVenue ? settings.venues[savedVenue] : '');
    const missing = !code && !nonVenue.test(title);
    const colleagues = [...jobs].filter(([other, otherTitle]) => other !== person && sameJob(title, otherTitle))
      .map(([other]) => book.people.get(other)).sort((a, b) => a.localeCompare(b, 'en-GB'));
    const rule = settings.rules.find(r => norm(r.keyword) &&
      norm(title + (missing ? ' Postcode needed' : '')).includes(norm(r.keyword)));
    const travel = miles(postcode(settings.origin), postcode(code), settings);
    const signature = JSON.stringify([norm(title), code, rule?.colour, travel]);
    const prior = output.at(-1);
    if (prior?.signature === signature && prior.end === date) {
      prior.end = addDay(date);
      prior.colleagues = [...new Set([...prior.colleagues, ...colleagues])].sort((a, b) => a.localeCompare(b, 'en-GB'));
    } else {
      const location = missing || nonVenue.test(title) ? '' : [venue, code].filter(Boolean).join(' ');
      output.push({ date, end: addDay(date), title, venue, venueKey, code, location, missing, colleagues, travel, colour: rule?.colour || '', signature });
    }
  }
  for (const entry of output) {
    const days = (Date.parse(entry.end) - Date.parse(entry.date)) / 86400000;
    const mileage = entry.travel
      ? entry.travel.kind + ' mileage: ' + entry.travel.miles + ' mi return per day' +
        (days > 1 ? ' (' + round(entry.travel.miles * days) + ' mi across ' + days + ' days)' : '')
      : '';
    entry.description = [
      entry.colleagues.length ? 'Working With: ' + entry.colleagues.join(', ') : '',
      entry.code ? 'Postcode: ' + entry.code : '',
      mileage,
    ].filter(Boolean).join('\n');
  }
  return { output, problems };
}

export function sanitise(value = {}) {
  if (!value || typeof value !== 'object' || Array.isArray(value)) throw Error('Expected a settings object.');
  const map = (source, convert) => Object.fromEntries(Object.entries(source || {}).map(convert).filter(Boolean));
  const venues = map(value.venues, ([key, code]) => norm(key) && postcode(code) ? [norm(key), postcode(code)] : null);
  const distances = (source, makeKey) => map(source, ([key, mi]) => {
    const points = key.split(' → ').map(postcode);
    return points.length === 2 && points.every(Boolean) && typeof mi === 'number' && Number.isFinite(mi) && mi >= 0
      ? [makeKey(...points), mi] : null;
  });
  const coordinates = map(value.coordinates, ([key, point]) => postcode(key) && Array.isArray(point) && point.length === 2 &&
    point.every(n => typeof n === 'number' && Number.isFinite(n)) && Math.abs(point[0]) <= 90 && Math.abs(point[1]) <= 180
    ? [postcode(key), point] : null);
  const rules = Array.isArray(value.rules) ? value.rules.filter(r => r && norm(r.keyword) && colour(r.colour))
    .map(r => ({ name: clean(r.name), keyword: clean(r.keyword), colour: r.colour.toLowerCase() })) : structuredClone(defaults);
  return { venues, routes: distances(value.routes, routeKey), returnRoutes: distances(value.returnRoutes, returnRouteKey),
    coordinates, rules, person: clean(value.person), origin: postcode(value.origin),
    google: clean(value.google), microsoft: clean(value.microsoft), tenant: clean(value.tenant) || 'common',
    outlookColours: Boolean(value.outlookColours) };
}

export function reconcile(desired, fetched, from, through) {
  const end = addDay(through), result = { create: [], update: [], remove: [], same: [], blocked: [] };
  const owned = fetched.filter(x => x.date < end && x.end > from);
  const protectedEvents = owned.filter(x => x.date < from || x.end > end || !x.safe);
  result.blocked.push(...protectedEvents);
  const candidates = owned.filter(x => !protectedEvents.includes(x));
  for (const entry of desired) {
    if (protectedEvents.some(x => x.date < entry.end && x.end > entry.date)) continue;
    const existing = candidates.find(x => x.date === entry.date);
    if (!existing) { result.create.push(entry); continue; }
    candidates.splice(candidates.indexOf(existing), 1);
    if (existing.matches(entry)) result.same.push(entry);
    else result.update.push({ existing, entry });
  }
  result.remove = candidates.filter(x => !protectedEvents.some(y => y.date < x.end && y.end > x.date));
  return result;
}

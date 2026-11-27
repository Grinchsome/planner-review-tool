import { postcode } from './model.mjs';

const points = new Map();
const routeClock = 'planner-review-routing-request';
let lastRequest = 0;

async function getJson(url, failure) {
  let response;
  try {
    response = await fetch(url, {
      credentials: 'omit', referrerPolicy: 'strict-origin',
      redirect: 'error', signal: AbortSignal.timeout(12000),
    });
  } catch {
    throw Error('The mileage service could not be reached. Try again shortly.');
  }
  if (!response.ok) throw Error(response.status === 404 ? failure : 'The mileage service is temporarily unavailable.');
  return response.json();
}

async function location(code) {
  if (points.has(code)) return points.get(code);
  const url = 'https://api.postcodes.io/postcodes/' + encodeURIComponent(code.replace(' ', ''));
  const data = await getJson(url, 'Could not find ' + code + '. Check the postcode and try again.');
  const { longitude, latitude } = data.result || {};
  if (!Number.isFinite(longitude) || !Number.isFinite(latitude) ||
      Math.abs(longitude) > 180 || Math.abs(latitude) > 90) throw Error('No map location was found for ' + code + '.');
  const point = longitude + ',' + latitude;
  points.set(code, point);
  return point;
}

async function requestRoute(url) {
  async function queued() {
    let shared = 0;
    try { shared = Number(globalThis.localStorage?.getItem(routeClock)) || 0; }
    catch { /* In-memory throttling is still available. */ }
    const pause = Math.min(1100, Math.max(0, 1100 - (Date.now() - Math.max(lastRequest, shared))));
    if (pause) await new Promise(resolve => setTimeout(resolve, pause));
    lastRequest = Date.now();
    try { globalThis.localStorage?.setItem(routeClock, String(lastRequest)); }
    catch { /* Route lookup can still proceed. */ }
    return getJson(url, 'The mileage service did not find a driving route.');
  }
  return globalThis.navigator?.locks ? navigator.locks.request(routeClock, queued) : queued();
}

export async function lookupReturnMiles(from, to) {
  const start = postcode(from), end = postcode(to);
  if (!start || !end) throw Error('Enter a valid starting postcode and venue postcode.');
  if (start === end) return 0;
  const [a, b] = await Promise.all([location(start), location(end)]);
  const data = await requestRoute('https://routing.openstreetmap.de/routed-car/route/v1/driving/' +
    [a, b, a].join(';') + '?overview=false&steps=false&continue_straight=false');
  const legs = data.routes?.[0]?.legs;
  if (data.code !== 'Ok' || legs?.length !== 2 || legs.some(leg => !Number.isFinite(leg.distance) || leg.distance < 0)) {
    throw Error('The mileage service did not find a driving route in both directions.');
  }
  return Math.round((legs[0].distance + legs[1].distance) / 1609.344 * 10) / 10;
}

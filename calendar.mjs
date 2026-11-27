import { addDay, norm } from './workbook.mjs';

const googleBase = 'https://www.googleapis.com/calendar/v3/';
const graphBase = 'https://graph.microsoft.com/v1.0/';
const marker = 'plannerReviewBrowser';
const graphMarker = 'String {43928f15-aa20-45d5-bd2c-f62d98bf3e33} Name PlannerReviewBrowser';
const googleScope = 'https://www.googleapis.com/auth/calendar.calendarlist.readonly https://www.googleapis.com/auth/calendar.events';
const microsoftScope = 'https://graph.microsoft.com/Calendars.ReadWrite';
const categoryScope = 'https://graph.microsoft.com/MailboxSettings.ReadWrite';
const enc = encodeURIComponent;
const plus = (path, params) => path + '?' + new URLSearchParams(params);
const buffer64 = bytes => btoa(String.fromCharCode(...new Uint8Array(bytes))).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
const random = () => buffer64(crypto.getRandomValues(new Uint8Array(32)));
const hash = async text => buffer64(await crypto.subtle.digest('SHA-256', new TextEncoder().encode(text)));
export const ownerFor = person => hash('planner-review-browser:v1:' + person);
export const callbackUrl = () => new URL('outlook-callback.html', import.meta.url).href;

let googleLibrary;
function loadGoogle() {
  if (globalThis.google?.accounts?.oauth2) return Promise.resolve();
  return googleLibrary ??= new Promise((resolve, reject) => {
    const script = document.createElement('script');
    script.src = 'https://accounts.google.com/gsi/client';
    script.onload = resolve;
    script.onerror = () => { script.remove(); googleLibrary = undefined; reject(Error('Google sign-in could not load.')); };
    document.head.append(script);
  });
}

async function googleToken(settings) {
  if (!/^[\w.-]+\.apps\.googleusercontent\.com$/.test(settings.google)) throw Error('Enter a Google Cloud Web application client ID in Settings.');
  await loadGoogle();
  return new Promise((resolve, reject) => {
    const timeout = setTimeout(() => reject(Error('Google sign-in timed out. Connect again to retry.')), 300000);
    function finish(error, response) {
      clearTimeout(timeout);
      if (error) reject(error); else resolve(response);
    }
    try {
      const client = google.accounts.oauth2.initTokenClient({
        client_id: settings.google, scope: googleScope, include_granted_scopes: false,
        callback: response => {
          if (response.error || !response.access_token) { finish(Error(response.error_description || response.error || 'Google did not return a token.')); return; }
          if (!google.accounts.oauth2.hasGrantedAllScopes(response, ...googleScope.split(' '))) { finish(Error('Allow both requested Calendar permissions.')); return; }
          finish(null, response);
        },
        error_callback: error => finish(Error('Google sign-in: ' + error.type + '. Allow the popup and try again.')),
      });
      client.requestAccessToken({ prompt: 'select_account consent' });
    } catch (error) { finish(error); }
  });
}

async function microsoftToken(settings) {
  const guid = /^[0-9a-f]{8}(?:-[0-9a-f]{4}){3}-[0-9a-f]{12}$/i;
  if (!guid.test(settings.microsoft)) throw Error('Enter a Microsoft Entra application (client) ID in Settings.');
  if (!guid.test(settings.tenant) && !['common', 'organizations', 'consumers'].includes(settings.tenant)) throw Error('Enter a tenant ID or common, organizations or consumers.');
  const popup = window.open('about:blank', '_blank', 'popup,width=540,height=720');
  if (!popup) throw Error('Allow the Microsoft sign-in popup and try again.');
  try {
    const root = 'https://login.microsoftonline.com/' + settings.tenant + '/oauth2/v2.0/';
    const state = random(), verifier = random(), redirect = callbackUrl();
    const scope = microsoftScope + (settings.outlookColours ? ' ' + categoryScope : '');
    const params = {
      client_id: settings.microsoft, response_type: 'code', redirect_uri: redirect,
      response_mode: 'query', scope, state, code_challenge: await hash(verifier),
      code_challenge_method: 'S256', prompt: 'select_account',
    };
    const code = await new Promise((resolve, reject) => {
      function finish(error, value) {
        window.removeEventListener('message', receive);
        clearInterval(interval);
        if (error) reject(error); else resolve(value);
      }
      function receive(event) {
        if (event.origin !== location.origin || event.source !== popup || event.data?.type !== 'planner-outlook-oauth') return;
        if (event.data.state !== state) finish(Error('Microsoft sign-in state did not match.'));
        else if (!event.data.code) finish(Error(event.data.error || 'Microsoft sign-in was cancelled.'));
        else finish(null, event.data.code);
      }
      const expires = Date.now() + 300000;
      const interval = setInterval(() => {
        if (popup.closed || Date.now() > expires) finish(Error('Microsoft sign-in was closed or timed out.'));
      }, 350);
      window.addEventListener('message', receive);
      popup.location.replace(plus(root + 'authorize', params));
    });
    const response = await fetch(root + 'token', {
      method: 'POST', body: new URLSearchParams({
        client_id: settings.microsoft, scope, code, redirect_uri: redirect,
        code_verifier: verifier, grant_type: 'authorization_code',
      }),
    });
    const token = await response.json();
    if (!response.ok || !token.access_token) throw Error(token.error_description || 'Microsoft could not complete sign-in.');
    if (!token.scope?.split(' ').some(s => s.toLowerCase().endsWith('calendars.readwrite'))) throw Error('Allow Microsoft Calendar read/write access.');
    if (settings.outlookColours && !token.scope.split(' ').some(s => s.toLowerCase().endsWith('mailboxsettings.readwrite'))) throw Error('Allow MailboxSettings.ReadWrite, or turn off Outlook colours in Settings.');
    return token;
  } finally {
    popup.close();
  }
}

function api(base, token) {
  const expires = Date.now() + (Number(token.expires_in) || 3600) * 1000;
  return async (path, { method = 'GET', body, etag, prefer } = {}) => {
    if (Date.now() >= expires - 15000) throw Error('Your calendar session expired. Reconnect and preview the changes again.');
    const url = new URL(path, base);
    if (!url.href.startsWith(base)) throw Error('Unexpected calendar pagination URL.');
    const headers = { Authorization: 'Bearer ' + token.access_token };
    if (body !== undefined) headers['Content-Type'] = 'application/json';
    if (etag) headers['If-Match'] = etag;
    if (prefer) headers.Prefer = prefer;
    const response = await fetch(url, { method, headers, body: body === undefined ? undefined : JSON.stringify(body),
      cache: 'no-store', redirect: 'error', signal: AbortSignal.timeout(30000) });
    if (!response.ok) {
      const error = await response.json().catch(() => ({}));
      const failure = Error('Calendar request failed (' + response.status + '). ' + (error.error?.message || 'Reconnect or preview the changes again.'));
      failure.status = response.status;
      throw failure;
    }
    return response.status === 204 ? null : response.json();
  };
}

async function googlePages(request, path, query) {
  const all = [], seen = new Set();
  let page = '';
  do {
    if (seen.has(page)) throw Error('Repeated Google Calendar page.');
    seen.add(page);
    const result = await request(plus(path, page ? { ...query, pageToken: page } : query));
    all.push(...(result.items || []));
    page = result.nextPageToken;
  } while (page);
  return all;
}

async function graphPages(request, path, prefer) {
  const all = [], seen = new Set();
  while (path) {
    if (seen.has(path)) throw Error('Repeated Outlook Calendar page.');
    seen.add(path);
    const result = await request(path, { prefer });
    if (!Array.isArray(result.value)) throw Error('Unexpected Outlook Calendar response.');
    all.push(...result.value);
    path = result['@odata.nextLink'];
  }
  return all;
}

function closest(colour, palette) {
  const rgb = hex => hex.replace('#', '').match(/../g).map(x => parseInt(x, 16));
  if (!colour || !palette.length) return '';
  const wanted = rgb(colour);
  return palette.map(([key, hex]) => [key, rgb(hex).reduce((sum, n, i) => sum + (n - wanted[i]) ** 2, 0)])
    .sort((a, b) => a[1] - b[1])[0][0];
}

const outlookPalette = ['e74856', 'ff8c00', 'ffba00', 'fff100', '47d041', '30c6cc', '73aa33', '00b4ff', '886ce4', 'e3008c',
  '69797e', 'a0aeb2', '004b50', 'b1b8b9', '101313', 'a4262c', 'ca5010', '986f0b', '8c6b01', '0b6a0b',
  '038387', '498205', '0078d4', '5c2e91', '9b0062'].map((hex, i) => ['preset' + i, hex]);
const categoryName = entry => entry.colour ? 'Planner Review ' + entry.colour.toUpperCase() : '';
const categoryPattern = /^Planner Review #[\dA-F]{6}$/;
const hasAttendees = event => (event.attendees?.length || event.attendeesOmitted);

export function googleCalendar(request, palette) {
  const eventPath = calendar => 'calendars/' + enc(calendar) + '/events';
  const payload = (entry, owner) => ({
    summary: entry.title, description: entry.description, location: entry.location,
    start: { date: entry.date }, end: { date: entry.end },
    colorId: closest(entry.colour, palette) || null,
    extendedProperties: { private: { [marker]: owner } },
  });
  return {
    list: async () => (await googlePages(request, 'users/me/calendarList', { minAccessRole: 'writer', maxResults: 250 }))
      .filter(c => ['owner', 'writer'].includes(c.accessRole) && !c.deleted)
      .map(c => ({ id: c.id, name: c.summaryOverride || c.summary || c.id })),
    async events(calendar, owner, from, to, person) {
      const range = { showDeleted: false, maxResults: 2500,
        timeMin: addDay(from, -1) + 'T00:00:00Z', timeMax: addDay(to, 2) + 'T00:00:00Z',
      };
      const [values, desktop] = await Promise.all([
        googlePages(request, eventPath(calendar), { ...range, privateExtendedProperty: marker + '=' + owner }),
        googlePages(request, eventPath(calendar), { ...range, privateExtendedProperty: 'plannerReviewTool=1' }),
      ]);
      const tracked = values.filter(e => e.extendedProperties?.private?.[marker] === owner && e.status !== 'cancelled')
        .map(e => ({
          id: e.id, etag: e.etag, title: e.summary, date: e.start?.date || e.start?.dateTime?.slice(0, 10) || '',
          end: e.end?.date || (e.end?.dateTime ? addDay(e.end.dateTime.slice(0, 10)) : ''),
          safe: Boolean(e.id && e.etag && e.start?.date && e.end?.date && !hasAttendees(e) && !e.recurrence && !e.recurringEventId),
          matches: entry => e.summary === entry.title && (e.description || '') === entry.description &&
            (e.location || '') === entry.location && e.end.date === entry.end && (e.colorId || '') === closest(entry.colour, palette),
        }));
      return [...tracked, ...desktop.filter(e => e.status !== 'cancelled' &&
        e.extendedProperties?.private?.plannerReviewTool === '1' &&
        norm(e.extendedProperties?.private?.plannerPerson) === person &&
        e.extendedProperties.private[marker] !== owner).map(e => ({
        id: e.id, title: e.summary, date: e.start?.date || e.start?.dateTime?.slice(0, 10) || '',
        end: e.end?.date || (e.end?.dateTime ? addDay(e.end.dateTime.slice(0, 10)) : ''),
        safe: false, legacy: true,
      }))];
    },
    prepare: async () => {},
    write(calendar, owner, method, entry, existing) {
      const path = eventPath(calendar) + (existing ? '/' + enc(existing.id) : '');
      const body = entry ? payload(entry, owner) : undefined;
      if (method === 'POST' && body.colorId === null) delete body.colorId;
      return request(plus(path, { sendUpdates: 'none' }), { method, body, etag: existing?.etag });
    },
  };
}

export function outlookCalendar(request, useColours) {
  const prefer = 'outlook.timezone="GMT Standard Time", outlook.body-content-type="text"';
  const createZone = 'GMT Standard Time';
  const eventPath = calendar => 'me/calendars/' + enc(calendar) + '/events';
  const markerValue = owner => [{ id: graphMarker, value: owner }];
  const desiredCategory = entry => useColours ? categoryName(entry) : '';
  return {
    list: async () => (await graphPages(request, plus('me/calendars', { $select: 'id,name,canEdit,owner' })))
      .filter(c => c.canEdit === true).map(c => ({ id: c.id, name: c.name, owner: c.owner?.address })),
    async events(calendar, owner) {
      const predicate = "id eq '" + graphMarker + "'";
      const expand = { $expand: "singleValueExtendedProperties($filter=" + predicate + ")" };
      const query = {
        $filter: "singleValueExtendedProperties/any(ep:ep/" + predicate + " and ep/value eq '" + owner + "')",
        $select: 'id,subject,body,location,start,end,isAllDay,type,attendees,categories,changeKey,isOnlineMeeting',
        $top: '100',
      };
      const path = eventPath(calendar);
      let values;
      try { values = await graphPages(request, plus(path, { ...query, ...expand }), prefer); }
      catch (error) {
        if (![400, 501].includes(error.status)) throw error;
        values = await graphPages(request, plus(path, query), prefer);
      }
      for (const event of values) {
        if (Array.isArray(event.singleValueExtendedProperties)) continue;
        if (!event.id) throw Error('Outlook returned an event without an ID.');
        const fetched = await request(plus(path + '/' + enc(event.id), expand), { prefer });
        if (!Array.isArray(fetched.singleValueExtendedProperties)) throw Error('Outlook did not return event ownership metadata.');
        Object.assign(event, fetched);
      }
      return values.filter(e => e.singleValueExtendedProperties?.some(p => p.id.toLowerCase() === graphMarker.toLowerCase() && p.value === owner))
        .map(e => ({
          id: e.id, etag: e['@odata.etag'], title: e.subject, date: e.start?.dateTime?.slice(0, 10) || '',
          end: e.end?.dateTime && (e.isAllDay ? e.end.dateTime.slice(0, 10) : addDay(e.end.dateTime.slice(0, 10))),
          safe: Boolean(e.id && e['@odata.etag'] && e.isAllDay && e.type === 'singleInstance' && !e.isOnlineMeeting && !hasAttendees(e)),
          categories: e.categories || [],
          matches: entry => e.subject === entry.title &&
            (e.body?.content || '').replace(/\r\n/g, '\n').trim() === entry.description &&
            (e.location?.displayName || '') === entry.location && e.end.dateTime.slice(0, 10) === entry.end &&
            (!useColours || (e.categories || []).filter(c => categoryPattern.test(c)).join('') === desiredCategory(entry)),
        }));
    },
    async prepare(entries) {
      const required = new Map(entries.filter(e => desiredCategory(e)).map(e => [desiredCategory(e), closest(e.colour, outlookPalette)]));
      if (!required.size) return;
      const list = () => graphPages(request, 'me/outlook/masterCategories');
      const existing = await list();
      for (const [displayName, color] of required) {
        if (!existing.some(c => c.displayName === displayName)) {
          try { await request('me/outlook/masterCategories', { method: 'POST', body: { displayName, color } }); }
          catch (error) { if (!(await list()).some(c => c.displayName === displayName)) throw error; }
        }
      }
    },
    write(calendar, owner, method, entry, existing) {
      const path = eventPath(calendar) + (existing ? '/' + enc(existing.id) : '');
      let body;
      if (entry) {
        const date = value => ({ dateTime: value + 'T00:00:00', timeZone: createZone });
        body = {
          subject: entry.title, body: { contentType: 'text', content: entry.description },
          location: { displayName: entry.location }, isAllDay: true, start: date(entry.date), end: date(entry.end),
        };
        if (useColours) body.categories = [...(existing?.categories || []).filter(c => !categoryPattern.test(c)), desiredCategory(entry)].filter(Boolean);
        if (method === 'POST') {
          body.singleValueExtendedProperties = markerValue(owner);
          body.transactionId = crypto.randomUUID();
        }
      }
      return request(path, { method, body, etag: existing?.etag });
    },
  };
}

export async function connect(provider, settings) {
  if (provider === 'google') {
    const request = api(googleBase, await googleToken(settings));
    const { event } = await request('colors');
    return googleCalendar(request, Object.entries(event).map(([id, value]) => [id, value.background]));
  }
  return outlookCalendar(api(graphBase, await microsoftToken(settings)), settings.outlookColours);
}

import { addDay, clean, norm, parseWorkbook } from './workbook.mjs';
import { postcode, reconcile, returnRouteKey, review, routeKey, sanitise } from './model.mjs';
import { callbackUrl, connect, ownerFor } from './calendar.mjs';
import { lookupReturnMiles } from './mileage.mjs';

const $ = id => document.getElementById(id);
const storageKey = 'planner-review-browser/v1:' + location.pathname.replace(/index\.html$/, '');
// Store picker exclusions as fingerprints to keep staff names out of the public source.
const excludedPeople = new Set([
  '8421f10305d2369ccf8f14822e02b0827f25a205189032759fef249a77c2b0b2',
  'ea0741769659ec89913eb6dbfe64b6fab45dfa140eeb7d6c5adc39291484bd02',
  'b586d651e8c7b74f71da1afbe692000febe4a0dd79dee52d7a2dc5ab9335edb7',
  '1c24676a99aed1fef2b9120c48cbe653b2de9f4ffeacca743eb9051fd5ae1818',
]);
const nameEncoder = new TextEncoder();
let settings = sanitise();
let book, view, session, pending, busy = false, loading = false, workbookError;
try { settings = sanitise(JSON.parse(localStorage.getItem(storageKey) || '{}')); }
catch { $('settings-status').textContent = 'Saved settings could not be read. You can import a backup below.'; }

const dateFormat = new Intl.DateTimeFormat('en-GB', { day: 'numeric', month: 'short', year: 'numeric', timeZone: 'UTC' });
const dateLabel = (start, end) => {
  const label = dateFormat.format(new Date(start));
  return end && addDay(start) !== end ? label + ' to ' + dateFormat.format(new Date(addDay(end, -1))) : label;
};
function node(tag, text, name) {
  const el = document.createElement(tag);
  if (text !== undefined) el.textContent = text;
  if (name) el.className = name;
  return el;
}
function status(id, message = '', error = false) {
  $(id).textContent = message;
  $(id).classList.toggle('error', error);
}
function save(next) {
  const safe = sanitise(next);
  localStorage.setItem(storageKey, JSON.stringify(safe));
  settings = safe;
}
function invalidate() {
  pending = undefined;
  $('plan').hidden = true;
  $('remove').checked = false;
  status('sync-status');
}
function controls() {
  const blocked = busy || loading;
  $('workbook').disabled = busy;
  for (const id of ['person', 'from', 'through']) $(id).disabled = blocked || !book;
  for (const id of ['google', 'microsoft', 'disconnect', 'calendar', 'import']) $(id).disabled = blocked;
  $('preview').disabled = blocked || !session || !$('calendar').value || !view || Boolean(view.problems.length);
  $('apply').disabled = blocked || !pending || Boolean(pending.plan.remove.length && !$('remove').checked);
  $('remove').disabled = blocked;
  $('settings-form').querySelectorAll('input,textarea,button').forEach(el => { el.disabled = blocked; });
  $('schedule').querySelectorAll('input,button').forEach(el => { el.disabled = blocked; });
}

function splitLine(id, row) {
  const divider = row.lastIndexOf('|');
  return (id === 'venues' && divider >= 0 ? [row.slice(0, divider), row.slice(divider + 1)] : row.split('|')).map(clean);
}

function rememberLine(id, key, line, readKey) {
  const target = $(id);
  const rows = target.value.split(/\r?\n/).filter(row => row.trim());
  target.value = [...rows.filter(row => readKey(splitLine(id, row)) !== key), line].join('\n');
}

async function saveJourney(item, destination, origin, rememberVenue = false) {
  const parts = [];
  const savedOrigin = settings.origin;
  if (rememberVenue) {
    const venue = item.venueKey;
    save({ ...settings, venues: { ...settings.venues, [venue]: destination }, origin: origin || savedOrigin });
    rememberLine('venues', venue, venue + ' | ' + destination, ([name]) => norm(name));
    parts.push('Venue postcode saved.');
  } else if (origin && origin !== savedOrigin) {
    save({ ...settings, origin });
    parts.push('Starting postcode saved.');
  }
  if (origin && origin !== savedOrigin) $('base-postcode').value = origin;
  if (!origin) {
    refresh();
    status('row-status', parts.join(' ') + ' Add your starting postcode to calculate mileage.');
    $('row-status').focus({ preventScroll: true });
    return;
  }
  const key = returnRouteKey(origin, destination);
  const outbound = settings.routes[routeKey(origin, destination)], inbound = settings.routes[routeKey(destination, origin)];
  let distance = origin === destination ? 0 : settings.returnRoutes[key];
  if (distance === undefined && outbound !== undefined && inbound !== undefined) distance = Math.round((outbound + inbound) * 10) / 10;
  if (distance !== undefined) {
    refresh();
    status('row-status', [...parts, distance.toFixed(1) + ' return miles per day.'].join(' '));
    $('row-status').focus({ preventScroll: true });
    return;
  }
  busy = true;
  refresh();
  status('row-status', [...parts, 'Calculating driving mileage…'].join(' '));
  try {
    distance = await lookupReturnMiles(origin, destination);
    save({ ...settings, returnRoutes: { ...settings.returnRoutes, [key]: distance } });
    rememberLine('return-routes', key, origin + ' | ' + destination + ' | ' + distance,
      ([a, b]) => returnRouteKey(postcode(a), postcode(b)));
    status('row-status', [...parts, distance.toFixed(1) + ' return miles per day. Mileage saved.'].join(' '));
  } catch (error) {
    status('row-status', [...parts, error.message].join(' '), true);
  } finally {
    busy = false;
    refresh();
    $('row-status').focus({ preventScroll: true });
  }
}

function journeyButton(cell, item, destination) {
  const button = node('button', destination ? (settings.origin ? 'Calculate driving mileage' : 'Set starting postcode') :
    (item.code ? 'Edit saved postcode' : 'Remember postcode'), 'link-button');
  button.type = 'button';
  button.addEventListener('click', () => {
    if (busy || loading) return;
    if (destination && settings.origin) {
      void saveJourney(item, destination, settings.origin);
      return;
    }
    const editor = node('form', undefined, 'row-editor');
    const postcodeField = (label, required) => {
      const wrapper = node('label', label), input = node('input');
      input.required = required;
      input.autocomplete = 'off';
      input.spellcheck = false;
      input.maxLength = 12;
      wrapper.append(input);
      editor.append(wrapper);
      return input;
    };
    const venueField = destination ? null : postcodeField('Venue postcode', true);
    if (venueField) venueField.value = item.code;
    const originField = settings.origin ? null : postcodeField(venueField ? 'Starting postcode (optional)' : 'Starting postcode', !venueField);
    const message = node('p', '', 'error');
    message.setAttribute('role', 'status');
    const actions = node('div', undefined, 'actions');
    const submit = node('button', destination ? 'Save and calculate' : 'Save postcode', 'primary');
    submit.type = 'submit';
    const cancel = node('button', 'Cancel', 'quiet');
    cancel.type = 'button';
    actions.append(submit, cancel);
    editor.append(actions, message);
    button.hidden = true;
    cell.append(editor);
    (venueField || originField).focus();
    cancel.addEventListener('click', () => {
      editor.remove();
      button.hidden = false;
      button.focus();
    });
    editor.addEventListener('submit', async event => {
      event.preventDefault();
      if (busy || loading) return;
      const code = destination || postcode(venueField.value);
      const origin = originField ? postcode(originField.value) : settings.origin;
      if (!code || (originField && (destination || clean(originField.value)) && !origin)) {
        message.textContent = 'Enter a valid UK ' + (code ? 'starting' : 'venue') + ' postcode.';
        (code ? originField : venueField).focus();
        return;
      }
      try { await saveJourney(item, code, origin, Boolean(venueField)); }
      catch (error) { message.textContent = error.message; }
    });
  });
  cell.append(button);
}

function refresh() {
  invalidate();
  view = undefined;
  $('count').textContent = '';
  $('schedule-wrap').hidden = true;
  $('route-credit').hidden = true;
  $('schedule').replaceChildren();
  const person = $('person').value, from = $('from').value, through = $('through').value;
  if (!book || !person || !from || !through || from > through) {
    status('review-status', book ? 'Choose a person and a valid date range.' : 'Choose a planner to see the schedule.', Boolean(book));
    controls();
    return;
  }
  if (![from, through].every(date => date.slice(0, 4) === String(book.year))) {
    status('review-status', 'Choose dates in the workbook year (' + book.year + ').', true);
    controls();
    return;
  }
  view = { person, from, through, ...review(book, person, from, through, settings) };
  $('count').textContent = view.output.length + (view.output.length === 1 ? ' entry' : ' entries');
  const omitted = view.problems.length;
  const conflicts = book.warnings.filter(w => w.person !== person && w.date >= from && w.date <= through).length;
  const message = omitted
    ? omitted + ' date' + (omitted === 1 ? '' : 's') + ' have no reliable planner coverage for this person. Sync is disabled for this range.'
    : (!view.output.length ? 'No jobs appear in this range.' : '');
  status('review-status', message + (conflicts ? ' Some colleague cells could not be read reliably.' : ''), Boolean(omitted));
  for (const item of view.output) {
    const tr = node('tr');
    const title = node('span', undefined, 'job-title');
    if (item.colour) {
      const chip = node('span', undefined, 'chip');
      chip.style.backgroundColor = item.colour;
      chip.setAttribute('aria-label', 'Rule colour ' + item.colour);
      title.append(chip);
    }
    title.append(document.createTextNode(item.title));
    const td = node('td');
    td.append(title);
    const location = node('td', item.code || (item.missing ? 'Postcode needed' : '—'));
    if (item.venueKey) journeyButton(location, item, '');
    const mileage = item.travel ? item.travel.miles.toFixed(1) + (item.travel.kind === 'Road' ? '' : ' straight-line') : '—';
    const mileageCell = node('td', mileage);
    const destination = postcode(item.code);
    if (destination && item.travel?.kind !== 'Road') journeyButton(mileageCell, item, destination);
    tr.append(node('td', dateLabel(item.date, item.end)), td, node('td', item.colleagues.join(', ') || '—'), location, mileageCell);
    $('schedule').append(tr);
  }
  $('schedule-wrap').hidden = !view.output.length;
  $('route-credit').hidden = !view.output.some(item => item.missing || postcode(item.code));
  controls();
}

export async function peopleForPicker(people) {
  const choices = await Promise.all([...people].map(async entry => {
    const key = norm(entry[0]).replace(/\s*[-–—‐‑]\s*/g, '-');
    const bytes = await crypto.subtle.digest('SHA-256', nameEncoder.encode('planner-person-picker/v1:' + key));
    const digest = Array.from(new Uint8Array(bytes), byte => byte.toString(16).padStart(2, '0')).join('');
    return excludedPeople.has(digest) ? null : entry;
  }));
  return choices.filter(Boolean).sort((a, b) => a[1].localeCompare(b[1], 'en-GB'));
}

let loadId = 0;
$('workbook').addEventListener('change', async event => {
  const id = ++loadId, file = event.target.files[0];
  book = undefined;
  workbookError = undefined;
  status('row-status');
  $('person').replaceChildren(node('option', 'Choose a workbook first'));
  loading = Boolean(file);
  refresh();
  if (!file) return;
  status('file-status', 'Reading the workbook locally…');
  try {
    if (file.size > 30_000_000) throw Error('Choose a planner under 30 MB.');
    const parsed = await parseWorkbook(await file.arrayBuffer());
    const people = await peopleForPicker(parsed.people);
    if (id !== loadId) return;
    book = parsed;
    $('person').replaceChildren(...people.map(([key, name]) => new Option(name, key)));
    if (people.some(([key]) => key === norm(settings.person))) $('person').value = norm(settings.person);
    else {
      const prompt = new Option(people.length ? 'Choose a person' : 'No selectable people in this workbook', '');
      prompt.disabled = true;
      $('person').prepend(prompt);
      $('person').value = '';
    }
    const today = new Intl.DateTimeFormat('en-CA', { timeZone: 'Europe/London', year: 'numeric', month: '2-digit', day: '2-digit' })
      .formatToParts(new Date());
    const local = Object.fromEntries(today.map(({ type, value }) => [type, value]));
    const month = +local.year === book.year && book.months.includes(+local.month - 1) ? +local.month - 1 : book.months[0];
    const start = book.year + '-' + String(month + 1).padStart(2, '0') + '-01';
    const end = new Date(Date.UTC(book.year, month + 1, 0)).toISOString().slice(0, 10);
    for (const field of [$('from'), $('through')]) {
      field.min = book.year + '-01-01';
      field.max = book.year + '-12-31';
    }
    $('from').value = start;
    $('through').value = end;
    const corrected = book.dateRepairs.map(x => x.cell + ' read as ' + dateLabel(x.date));
    status('file-status', 'Loaded ' + file.name + ' · ' + book.months.length + ' month tabs · ' + people.length + ' people' +
      (corrected.length ? '. Date corrections from neighbouring columns: ' + corrected.join(', ') + '.' : ''));
  } catch (error) {
    if (id !== loadId) return;
    workbookError = error;
    status('file-status', error.message, true);
  } finally {
    if (id === loadId) { loading = false; refresh(); }
  }
});
for (const id of ['person', 'from', 'through']) $(id).addEventListener('change', () => {
  status('row-status');
  if (id === 'person') {
    try { save({ ...settings, person: book.people.get($('person').value) }); }
    catch { status('settings-status', 'This browser could not save the selected person.', true); }
  }
  refresh();
});

function addRule(rule = { name: '', keyword: '', colour: '#b7e1cd' }) {
  const row = node('div', undefined, 'rule');
  for (const [key, label, type] of [['name', 'Name', 'text'], ['keyword', 'Keyword', 'text'], ['colour', 'Colour', 'color']]) {
    const wrapper = node('label', label), input = node('input');
    input.type = type;
    input.dataset.field = key;
    input.value = rule[key];
    input.required = key === 'keyword';
    wrapper.append(input);
    row.append(wrapper);
  }
  const remove = node('button', 'Remove', 'quiet');
  remove.type = 'button';
  remove.addEventListener('click', () => row.remove());
  row.append(remove);
  $('rules').append(row);
}
function settingsForm() {
  $('google-id').value = settings.google;
  $('microsoft-id').value = settings.microsoft;
  $('tenant').value = settings.tenant;
  $('outlook-colours').checked = settings.outlookColours;
  $('base-postcode').value = settings.origin;
  const format = (entries, toLine) => Object.entries(entries).sort(([a], [b]) => a.localeCompare(b)).map(toLine).join('\n');
  $('venues').value = format(settings.venues, ([name, code]) => name + ' | ' + code);
  $('routes').value = format(settings.routes, ([key, value]) => key.replace(' → ', ' | ') + ' | ' + value);
  $('return-routes').value = format(settings.returnRoutes, ([key, value]) => key.replace(' → ', ' | ') + ' | ' + value);
  $('coordinates').value = format(settings.coordinates, ([key, coords]) => [key, ...coords].join(' | '));
  $('rules').replaceChildren();
  settings.rules.forEach(addRule);
}
function lines(id, length, convert) {
  const output = [];
  $('' + id).value.split(/\r?\n/).forEach((line, i) => {
    if (!line.trim()) return;
    const cells = splitLine(id, line);
    const result = cells.length === length && cells.every(Boolean) && convert(cells);
    if (!result) throw Error('Check ' + id + ' on line ' + (i + 1) + '.');
    output.push(result);
  });
  return Object.fromEntries(output);
}
function setSettings(next) {
  const before = JSON.stringify([settings.google, settings.microsoft, settings.tenant, settings.outlookColours]);
  save(next);
  const after = JSON.stringify([settings.google, settings.microsoft, settings.tenant, settings.outlookColours]);
  if (before !== after && session) disconnect('Calendar settings changed. Reconnect to continue.');
  if (book && Array.from($('person').options).some(option => option.value && option.value === norm(settings.person))) {
    $('person').value = norm(settings.person);
  }
  settingsForm();
  refresh();
}
$('add-rule').addEventListener('click', () => addRule());
$('settings-form').addEventListener('submit', event => {
  event.preventDefault();
  if (busy) return;
  try {
    const origin = $('base-postcode').value;
    if (clean(origin) && !postcode(origin)) throw Error('Enter a valid starting postcode.');
    const venues = lines('venues', 2, ([name, code]) => postcode(code) && [norm(name), postcode(code)]);
    const routes = lines('routes', 3, ([a, b, mi]) => postcode(a) && postcode(b) && Number.isFinite(+mi) && +mi >= 0 &&
      [routeKey(postcode(a), postcode(b)), +mi]);
    const returnRoutes = lines('return-routes', 3, ([a, b, mi]) => postcode(a) && postcode(b) && Number.isFinite(+mi) && +mi >= 0 &&
      [returnRouteKey(postcode(a), postcode(b)), +mi]);
    const coordinates = lines('coordinates', 3, ([code, lat, lon]) => postcode(code) && Math.abs(+lat) <= 90 && Math.abs(+lon) <= 180 &&
      [postcode(code), [+lat, +lon]]);
    const rules = [...$('rules').children].map(row => Object.fromEntries([...row.querySelectorAll('input')].map(input => [input.dataset.field, clean(input.value)])));
    if (rules.some(rule => !rule.keyword)) throw Error('Enter a keyword for each colour rule.');
    setSettings({ ...settings, origin, venues, routes, returnRoutes, coordinates, rules, google: $('google-id').value,
      microsoft: $('microsoft-id').value, tenant: $('tenant').value, outlookColours: $('outlook-colours').checked });
    status('settings-status', 'Settings saved in this browser.');
  } catch (error) { status('settings-status', error.message, true); }
});

$('import').addEventListener('change', async event => {
  const files = [...event.target.files];
  if (!files.length || busy) return;
  busy = true;
  controls();
  try {
    const next = structuredClone(settings);
    for (const file of files) {
      const name = file.name.toLowerCase();
      if (!['venues.json', 'colour_rules.json', 'settings.json', 'planner-review-settings.json'].includes(name)) {
        throw Error('Select desktop settings files or a Planner Review browser backup.');
      }
      if (file.size > 5_000_000) throw Error('The settings file is too large.');
      const data = JSON.parse((await file.text()).replace(/^\uFEFF/, ''));
      if (name === 'colour_rules.json') {
        if (!Array.isArray(data) || sanitise({ rules: data }).rules.length !== data.length) throw Error('Check the desktop colour rules.');
        next.rules = data;
      } else if (name === 'venues.json') {
        if (!data || Array.isArray(data) || typeof data !== 'object' || !Object.values(data).every(postcode)) throw Error('Check the desktop venues file.');
        next.venues = { ...next.venues, ...data };
      } else if (data?.plannerReviewSettings === 1 && data.settings) {
        const imported = sanitise(data.settings);
        Object.assign(next, { ...imported, venues: { ...next.venues, ...imported.venues },
          routes: { ...next.routes, ...imported.routes }, returnRoutes: { ...next.returnRoutes, ...imported.returnRoutes },
          coordinates: { ...next.coordinates, ...imported.coordinates } });
      } else if (name === 'settings.json' && (typeof data?.person === 'string' || typeof data?.origin === 'string')) {
        if (data.person) next.person = data.person;
        if (data.origin && postcode(data.origin)) next.origin = data.origin;
      } else throw Error('This file is not a Planner Review settings file.');
    }
    setSettings(next);
    status('settings-status', 'Settings imported and saved. Review the postcode and rules above.');
  } catch (error) { status('settings-status', error.message, true); }
  finally { event.target.value = ''; busy = false; controls(); }
});

$('backup').addEventListener('click', () => {
  const blob = new Blob([JSON.stringify({ plannerReviewSettings: 1, settings }, null, 2)], { type: 'application/json' });
  const url = URL.createObjectURL(blob), link = node('a');
  link.href = url;
  link.download = 'planner-review-settings.json';
  link.click();
  setTimeout(() => URL.revokeObjectURL(url), 1000);
});

function disconnect(message = 'Disconnected. Connect to list your writable calendars.') {
  session = undefined;
  $('calendar-controls').hidden = true;
  $('disconnect').hidden = true;
  $('calendar').replaceChildren();
  invalidate();
  status('connection-status', message);
  controls();
}
for (const provider of ['google', 'microsoft']) $(provider).addEventListener('click', async () => {
  disconnect('Opening calendar sign-in…');
  busy = true;
  controls();
  try {
    const adapter = await connect(provider, settings);
    const calendars = await adapter.list();
    if (!calendars.length) throw Error('This account has no writable calendars.');
    session = { provider, adapter };
    $('calendar').replaceChildren(new Option('Choose destination', ''), ...calendars.map(c =>
      new Option(c.name + (c.owner ? ' (' + c.owner + ')' : ''), c.id)));
    $('calendar-controls').hidden = false;
    $('disconnect').hidden = false;
    status('connection-status', provider === 'google' ? 'Google Calendar connected.' : 'Outlook Calendar connected.');
  } catch (error) { status('connection-status', error.message, true); }
  finally { busy = false; controls(); }
});
$('disconnect').addEventListener('click', () => disconnect());
$('calendar').addEventListener('change', () => { invalidate(); controls(); });
$('remove').addEventListener('change', controls);

function showPlan(snapshot) {
  const { plan } = snapshot;
  const summary = [plan.create.length + ' new', plan.update.length + ' changed', plan.remove.length + ' to remove',
    plan.same.length + ' unchanged', plan.blocked.length + ' protected'].join(' · ');
  $('plan-summary').textContent = snapshot.name + ' · ' + summary;
  const items = [];
  const addItem = (label, item) => items.push(node('li', label + ' · ' + dateLabel(item.date, item.end) + ' · ' + (item.title || 'Untitled event')));
  plan.create.forEach(item => addItem('Add', item));
  plan.update.forEach(({ entry }) => addItem('Update', entry));
  plan.remove.forEach(item => addItem('Remove', item));
  plan.blocked.forEach(item => addItem(item.legacy ? 'Protected desktop event' : 'Protected event', item));
  $('plan-changes').replaceChildren(...items);
  $('remove-control').hidden = !plan.remove.length;
  $('apply').hidden = !(plan.create.length || plan.update.length || plan.remove.length);
  $('plan').hidden = false;
  if (plan.blocked.length) status('sync-status', 'Overlapping entries are protected. For a desktop event, use a separate calendar. For an event crossing the date range, widen the range and preview again.');
}
const identity = plan => JSON.stringify([
  plan.create.map(e => e.date), plan.same.map(e => e.date),
  plan.update.map(({ existing, entry }) => [existing.id, existing.etag, entry.date]),
  plan.remove.map(e => [e.id, e.etag]).sort(),
  plan.blocked.map(e => [e.id, e.date, e.end, e.title]).sort(),
]);
const getPlan = async snapshot => reconcile(snapshot.output,
  await snapshot.adapter.events(snapshot.calendar, snapshot.owner, snapshot.from, snapshot.through, snapshot.person),
  snapshot.from, snapshot.through);

$('preview').addEventListener('click', async () => {
  if (workbookError || !view || view.problems.length || !session || busy) return;
  invalidate();
  busy = true;
  controls();
  status('sync-status', 'Reading the destination calendar…');
  try {
    const snapshot = { ...view, ...session, calendar: $('calendar').value, name: $('calendar').selectedOptions[0].text };
    snapshot.owner = await ownerFor(view.person);
    snapshot.plan = await getPlan(snapshot);
    pending = snapshot;
    status('sync-status');
    showPlan(snapshot);
  } catch (error) { status('sync-status', error.message, true); }
  finally { busy = false; controls(); }
});

$('apply').addEventListener('click', async () => {
  if (!pending || busy || (pending.plan.remove.length && !$('remove').checked)) return;
  const snapshot = pending;
  let completed = 0;
  const total = snapshot.plan.create.length + snapshot.plan.update.length + snapshot.plan.remove.length;
  busy = true;
  invalidate();
  controls();
  status('sync-status', 'Checking that the calendar still matches your preview…');
  async function apply() {
    const fresh = await getPlan(snapshot);
    if (identity(fresh) !== identity(snapshot.plan)) throw Error('The destination changed since the preview. Preview again before applying.');
    await snapshot.adapter.prepare([...fresh.create, ...fresh.update.map(x => x.entry)]);
    async function write(method, entry, existing) {
      await snapshot.adapter.write(snapshot.calendar, snapshot.owner, method, entry, existing);
      status('sync-status', 'Applied ' + ++completed + ' of ' + total + ' changes…');
    }
    for (const { existing, entry } of fresh.update) await write('PATCH', entry, existing);
    for (const entry of fresh.create) await write('POST', entry);
    for (const existing of fresh.remove) await write('DELETE', undefined, existing);
  }
  try {
    if (!navigator.locks) throw Error('Calendar sync needs a current browser with Web Locks, such as Edge or Chrome.');
    await navigator.locks.request('planner-sync:' + snapshot.provider + ':' + snapshot.calendar, apply);
    status('sync-status', 'Applied ' + completed + (completed === 1 ? ' calendar change.' : ' calendar changes.'));
  } catch (error) {
    status('sync-status', completed + ' of ' + total + ' changes confirmed. ' + error.message + ' Preview again before retrying.', true);
  } finally { busy = false; controls(); }
});

$('origin-url').textContent = location.origin;
$('callback-url').textContent = callbackUrl();
settingsForm();
controls();

// Read the XLSX parts needed by the original monthly planner. No network or external scripts.
async function unzip(buffer) {
  const v = new DataView(buffer), bytes = new Uint8Array(buffer), decoder = new TextDecoder();
  let end = v.byteLength - 22;
  while (end >= 0 && end >= v.byteLength - 65557) {
    if (v.getUint32(end, true) === 0x06054b50 && end + 22 + v.getUint16(end + 20, true) === v.byteLength) break;
    end--;
  }
  if (end < 0 || end < v.byteLength - 65557) throw Error('Choose an unencrypted .xlsx workbook.');
  const files = new Map();
  let pos = v.getUint32(end + 16, true);
  for (let i = 0; i < v.getUint16(end + 10, true); i++) {
    if (v.getUint32(pos, true) !== 0x02014b50) throw Error('Invalid Excel archive.');
    const length = v.getUint16(pos + 28, true);
    const name = decoder.decode(bytes.subarray(pos + 46, pos + 46 + length));
    files.set(name, {
      method: v.getUint16(pos + 10, true), compressed: v.getUint32(pos + 20, true),
      size: v.getUint32(pos + 24, true), offset: v.getUint32(pos + 42, true),
      encrypted: v.getUint16(pos + 8, true) & 1,
    });
    pos += 46 + length + v.getUint16(pos + 30, true) + v.getUint16(pos + 32, true);
  }
  return async (name, optional = false) => {
    const file = files.get(name);
    if (!file && optional) return null;
    if (!file || file.encrypted || file.size > 20_000_000 || ![0, 8].includes(file.method)) {
      throw Error('Unsupported or oversized Excel part: ' + name);
    }
    const p = file.offset;
    if (v.getUint32(p, true) !== 0x04034b50) throw Error('Invalid Excel part.');
    const start = p + 30 + v.getUint16(p + 26, true) + v.getUint16(p + 28, true);
    const content = bytes.subarray(start, start + file.compressed);
    if (file.method === 0) return decoder.decode(content);
    const reader = new Blob([content]).stream().pipeThrough(new DecompressionStream('deflate-raw')).getReader();
    const parts = [];
    let size = 0;
    for (let chunk = await reader.read(); !chunk.done; chunk = await reader.read()) {
      size += chunk.value.length;
      if (size > file.size) { await reader.cancel(); throw Error('Invalid Excel part size.'); }
      parts.push(chunk.value);
    }
    if (size !== file.size) throw Error('Incomplete Excel part.');
    return new Blob(parts).text();
  };
}

const elements = (node, name) => Array.from(node.getElementsByTagNameNS('*', name));
function xml(text) {
  const document = new DOMParser().parseFromString(text, 'application/xml');
  if (elements(document, 'parsererror').length) throw Error('Excel contains invalid XML.');
  return document;
}
const richText = node => elements(node, 't').filter(t => t.parentNode.localName !== 'rPh').map(t => t.textContent).join('');
const months = 'January February March April May June July August September October November December'.split(' ');
const weekdays = 'Sunday Monday Tuesday Wednesday Thursday Friday Saturday'.split(' ');
const dayMillis = 86400000;
const colNumber = col => [...col].reduce((value, char) => value * 26 + char.charCodeAt(0) - 64, 0);
const serialDate = (serial, mac) => new Date(Date.UTC(mac ? 1904 : 1899, mac ? 0 : 11, mac ? 1 : 30) + Math.floor(serial) * dayMillis);
export const clean = value => String(value ?? '').trim().replace(/\s+/g, ' ');
export const norm = value => clean(value).toLowerCase();
export const addDay = (iso, n = 1) => new Date(Date.parse(iso) + n * dayMillis).toISOString().slice(0, 10);
const iso = date => date.toISOString().slice(0, 10);

function dateCell(value, mac) {
  if (/^\d{5,6}(?:\.\d+)?$/.test(value)) return serialDate(Number(value), mac);
  if (/^\d{4}-\d\d-\d\d(?:T.*)?$/.test(value)) return new Date(value.slice(0, 10) + 'T00:00:00Z');
  const match = value.match(/^(\d{1,2})[/.\-](\d{1,2})[/.\-](\d{4})$/);
  return match ? new Date(Date.UTC(+match[3], +match[2] - 1, +match[1])) : null;
}

export async function parseWorkbook(buffer) {
  const part = await unzip(buffer);
  const workbook = xml(await part('xl/workbook.xml'));
  const rels = new Map(elements(xml(await part('xl/_rels/workbook.xml.rels')), 'Relationship')
    .filter(r => r.getAttribute('TargetMode') !== 'External')
    .map(r => [r.getAttribute('Id'), r.getAttribute('Target')]));
  const stringsPart = await part('xl/sharedStrings.xml', true);
  const strings = stringsPart ? elements(xml(stringsPart), 'si').map(richText) : [];
  const mac = ['1', 'true'].includes(elements(workbook, 'workbookPr')[0]?.getAttribute('date1904'));
  const people = new Map(), jobs = new Map(), coverage = new Map(), warnings = [], dateRepairs = [], seenMonths = new Set();
  const years = new Set();
  for (const sheet of elements(workbook, 'sheet')) {
    const name = clean(sheet.getAttribute('name'));
    const month = months.findIndex(m => norm(m) === norm(name));
    if (month < 0) continue;
    if (seenMonths.has(month)) throw Error('Duplicate month tab: ' + name);
    seenMonths.add(month);
    const target = rels.get(sheet.getAttribute('r:id') || Array.from(sheet.attributes).find(a => a.localName === 'id')?.value);
    if (!target) throw Error('Missing worksheet: ' + name);
    const path = new URL(target, 'https://planner.invalid/xl/workbook.xml').pathname.slice(1);
    const document = xml(await part(path));
    const rows = new Map();
    for (const row of elements(document, 'row')) {
      const cells = new Map();
      for (const cell of elements(row, 'c')) {
        const ref = cell.getAttribute('r') || '', col = ref.match(/^[A-Z]+/)?.[0];
        const type = cell.getAttribute('t'), raw = elements(cell, 'v')[0]?.textContent;
        const value = type === 's' ? strings[Number(raw)] : type === 'inlineStr' ? richText(cell) : raw;
        const unsafe = type === 'e' || (value === undefined && (type === 's' || elements(cell, 'f').length > 0));
        if (col && (value !== undefined || unsafe)) {
          cells.set(col, { value: clean(value), unsafe });
        }
      }
      rows.set(Number(row.getAttribute('r')), cells);
    }
    const header = rows.get(5);
    if (norm(header?.get('B')?.value) !== 'name') throw Error(name + ' does not have Name in cell B5.');
    const headings = [];
    for (const [col, cell] of header) {
      const weekday = norm(rows.get(6)?.get(col)?.value);
      if (!weekdays.some(w => norm(w) === weekday)) continue;
      const date = dateCell(cell.value, mac);
      const valid = !cell.unsafe && date && Number.isFinite(+date) && date.getUTCMonth() === month &&
        norm(weekdays[date.getUTCDay()]) === weekday;
      headings.push({ col, weekday, date: valid ? iso(date) : '' });
    }
    headings.sort((a, b) => colNumber(a.col) - colNumber(b.col));
    const days = new Map();
    const dates = new Set();
    for (const [i, heading] of headings.entries()) {
      const { col, weekday } = heading;
      let date = heading.date;
      if (!date) {
        const prev = headings[i - 1], next = headings[i + 1];
        if (prev?.date && next?.date && colNumber(col) - colNumber(prev.col) === 1 &&
            colNumber(next.col) - colNumber(col) === 1 && addDay(prev.date, 2) === next.date) {
          const expected = addDay(prev.date);
          if (norm(weekdays[new Date(expected).getUTCDay()]) === weekday) {
            date = expected;
            dateRepairs.push({ cell: name + '!' + col + '5', date });
          }
        }
      }
      if (!date) continue;
      if (dates.has(date)) throw Error('Duplicate date in ' + name + '!' + col + '5.');
      dates.add(date);
      years.add(Number(date.slice(0, 4)));
      days.set(col, date);
    }
    if (!days.size) throw Error('No date columns recognised in ' + name + '.');
    const claimed = new Map();
    for (const [number, cells] of rows) {
      if (number < 7) continue;
      const display = cells.get('B')?.value;
      if (!display || display.length > 60 || /\b(?:total|confirmed|unconfirmed)\b/i.test(display) || cells.get('B')?.unsafe) continue;
      const person = norm(display);
      if (claimed.has(person)) {
        claimed.get(person).push(cells);
      } else {
        claimed.set(person, [cells]);
        if (!people.has(person)) people.set(person, display);
      }
    }
    // A merged cell is stored only at its upper-left coordinate.
    for (const merge of elements(document, 'mergeCell')) {
      const m = merge.getAttribute('ref').match(/^([A-Z]+)(\d+):([A-Z]+)\2$/);
      if (!m || +m[2] < 7 || !days.has(m[1]) || !days.has(m[3])) continue;
      const row = rows.get(+m[2]), start = row?.get(m[1]);
      if (!start) continue;
      const cols = [...days.keys()].sort((a, b) => days.get(a).localeCompare(days.get(b)));
      for (const col of cols.slice(cols.indexOf(m[1]) + 1, cols.indexOf(m[3]) + 1)) if (!row.has(col)) row.set(col, start);
    }
    for (const [person, personRows] of claimed) {
      for (const [col, date] of days) {
        const cells = personRows.map(row => row.get(col)).filter(Boolean);
        const titles = [...new Set(cells.map(c => c.value).filter(Boolean))];
        if (cells.some(c => c.unsafe) || new Set(titles.map(norm)).size > 1) {
          warnings.push({ person, date });
          continue;
        }
        if (!coverage.has(person)) coverage.set(person, new Set());
        coverage.get(person).add(date);
        if (titles.length) {
          if (!jobs.has(date)) jobs.set(date, new Map());
          jobs.get(date).set(person, titles[0]);
        }
      }
    }
  }
  if (!people.size || years.size !== 1) throw Error('Expected one year of monthly planner tabs with names and dates.');
  return { people, jobs, coverage, warnings, dateRepairs, year: [...years][0], months: [...seenMonths].sort((a, b) => a - b) };
}

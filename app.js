// HH Notes & Works: notes, works, routines and schedules kept in one Excel file in OneDrive.
// Works offline; changes wait on the device and are merged into the latest copy of the file.
'use strict';
const APP_VERSION = '1.5.5';
const $ = id => document.getElementById(id);
const utf8 = new TextEncoder();
const decoder = new TextDecoder();
const excelType = 'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet';
const status = message => { $('status').textContent = message; };
// Warnings (a change that could not be applied) stay on screen until dismissed.
function warn(message) {
  const lines = [...$('alertText').textContent.split('\n').filter(Boolean), message].slice(-5);
  $('alertText').textContent = lines.join('\n');
  $('alert').hidden = false;
}
const unsupported = message => { throw new Error(message); };

// ---------------------------------------------------------------------------
// The Excel file: sheets and columns
// ---------------------------------------------------------------------------
const C = (field, header, width, kind = 'text') => ({field, header, width, kind});
const KEY = C('key', 'Key (do not change)', 12, 'key');
const WORK_COLUMNS = [C('id', 'Work ID', 9), C('enteredOn', 'Entered on', 13, 'date'), C('enteredBy', 'Entered by', 14),
  C('type', 'Work type', 16), C('location', 'Location', 16), C('description', 'Description', 40, 'wrap'),
  C('status', 'Present status', 18), C('priority', 'Priority', 10), C('assignedTo', 'Assigned to', 16),
  C('phone', 'Phone', 14), C('estCost', 'Est. cost (₹)', 12, 'num'), C('due', 'Due date', 13, 'date'),
  C('repeats', 'Repeats', 15), C('updates', 'Updates log', 50, 'wrap')];
const SHEETS = [
  {name: 'Notes', prefix: 'N', cols: [C('id', 'Note ID', 9), C('date', 'Date', 13, 'date'), C('category', 'Category', 16),
    C('title', 'Title', 30), C('details', 'Details', 60, 'wrap'), C('by', 'Written by', 16), C('pinned', 'Pinned', 8),
    C('expires', 'Hide after', 13, 'date'), KEY]},
  {name: 'Works', prefix: 'W', cols: [...WORK_COLUMNS, KEY]},
  {name: 'Completed', prefix: 'W', cols: [...WORK_COLUMNS.filter(c => c.field !== 'status'),
    C('completedOn', 'Completed on', 13, 'date'), C('doneBy', 'Done by', 16), C('actualCost', 'Actual cost (₹)', 12, 'num'),
    C('finalRemark', 'Final remark', 40, 'wrap'), KEY]},
  {name: 'Routines', prefix: 'R', cols: [C('id', 'Routine ID', 10), C('task', 'Task', 30), C('type', 'Type', 12),
    C('repeats', 'Repeats', 15), C('nextDue', 'Next due', 13, 'date'), C('remind', 'Remind days before', 10, 'int'),
    C('assignedTo', 'Assigned to', 16), C('lastDone', 'Last done', 13, 'date'), C('lastAmount', 'Last amount (₹)', 12, 'num'),
    C('notes', 'Notes', 40, 'wrap'), C('active', 'Active', 8), KEY]},
  {name: 'Routine log', cols: [C('date', 'Date', 13, 'date'), C('routineId', 'Routine ID', 10), C('task', 'Task', 30),
    C('by', 'Done by', 16), C('amount', 'Amount (₹)', 12, 'num'), C('note', 'Note', 40, 'wrap'), KEY]},
  {name: 'Schedules', prefix: 'S', cols: [C('id', 'Schedule ID', 10), C('start', 'Date', 13, 'date'), C('time', 'Time', 9),
    C('end', 'End or arrival date', 13, 'date'), C('type', 'Type', 14), C('title', 'Title', 32), C('people', 'People', 18),
    C('place', 'Place', 16), C('details', 'Details', 40, 'wrap'), C('status', 'Status', 15), C('by', 'Added by', 14), KEY]},
  // Personal notes, works, routines and schedules: each row is locked (AES-GCM) with its owner's password.
  // Only the owner's name is readable; even the kind of item is inside the lock.
  {name: 'Private notes', cols: [C('owner', 'Owner', 16), C('data', 'Locked note (only the owner’s password opens it)', 60), KEY]},
  {name: 'History', cols: [C('when', 'When', 17), C('who', 'Who', 16), C('action', 'Action', 22), C('sheet', 'Sheet', 12),
    C('id', 'ID', 10), C('details', 'Details', 70, 'wrap'), C('change', 'Change ID', 12, 'key')]},
];
const sheetDef = name => SHEETS.find(sheet => sheet.name === name);
const LISTS = [
  ['Work types', ['Electrical', 'Plumbing', 'Civil / Repair', 'Painting', 'Carpentry / Furniture', 'Sound / AV',
    'Water tank / RO', 'Garden', 'Cleaning', 'Vehicle', 'Other']],
  ['Locations', ['Meditation Hall', 'Kitchen / Bhandara', 'Rooms', 'Office', 'Terrace', 'Parking', 'Gate', 'Garden', 'Other']],
  ['Work status', ['New', 'Inspecting', 'Waiting for material', 'In progress']],
  ['Note categories', ['Important', 'Phone numbers', 'Events', 'Instructions', 'General']],
  ['Schedule types', ['Baba Milan', 'Program', 'Class', 'Retreat', 'Travel', 'Guest visit', 'Festival', 'Other']],
  ['Routine types', ['Bill', 'Cleaning', 'Service', 'Reminder']],
  ['People', []],
];
// Which columns use each list, so renaming a choice also renames it where it is already used.
const LIST_FIELDS = {'Work types': [['Works', 'type'], ['Completed', 'type']], 'Locations': [['Works', 'location'], ['Completed', 'location']],
  'Work status': [['Works', 'status']], 'Note categories': [['Notes', 'category']], 'Schedule types': [['Schedules', 'type']],
  'Routine types': [['Routines', 'type']]};
const LIST_HELP = {
  'Work types': 'Used for “Work type” in Works.',
  'Locations': 'Used for “Location” in Works.',
  'Work status': 'Used for “Present status” in Works. The first one is given to new works.',
  'Note categories': 'Used for “Category” in Notes and for the buttons at the top of Notes.',
  'Schedule types': 'Used for “Type” in Schedules.',
  'Routine types': 'Used for “Type” in Routines. A routine of type “Bill” gets a “Mark paid” button.',
  'People': 'Names suggested when typing “Assigned to” or “Done by”.',
};
// Words already used by the filter buttons.
const RESERVED = {'Note categories': ['All', 'Hidden'], 'Work types': ['All', 'Urgent', 'Overdue'], 'Routine types': ['All']};
const PRIORITIES = ['Urgent', 'Normal', 'Later'];
const REPEATS = ['No', 'Every week', 'Every 2 weeks', 'Every month', 'Every 2 months', 'Every 3 months', 'Every 6 months', 'Every year'];
const SCHEDULE_STATUS = ['Confirmed', 'To be confirmed', 'Cancelled'];
const HISTORY_LIMIT = 5000;
const PRIVATE = 'Private notes';
const SHEET_ORDER = ['Notes', 'Works', 'Completed', 'Routines', 'Routine log', 'Schedules', PRIVATE, 'Lists', 'History'];

// ---------------------------------------------------------------------------
// Dates (kept as YYYY-MM-DD text inside the app)
// ---------------------------------------------------------------------------
const MONTHS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const MONTHS_LONG = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
const DAYS = ['Sun', 'Mon', 'Tue', 'Wed', 'Thu', 'Fri', 'Sat'];
const pad = n => String(n).padStart(2, '0');
const utc = iso => Date.UTC(+iso.slice(0, 4), +iso.slice(5, 7) - 1, +iso.slice(8, 10));
const fromUtc = time => new Date(time).toISOString().slice(0, 10);
// A real date as YYYY-MM-DD. Years outside 1900-2199 are not taken as dates: a date box that was
// cleared or half typed on some phones holds values such as 0001-01-01.
function isIso(text) {
  if (!/^(19|20|21)\d{2}-\d{2}-\d{2}$/.test(text || '')) return false;
  const time = utc(text);
  return Number.isFinite(time) && fromUtc(time) === text;
}
function todayIso() {
  const now = new Date();
  return now.getFullYear() + '-' + pad(now.getMonth() + 1) + '-' + pad(now.getDate());
}
const addDays = (iso, days) => fromUtc(utc(iso) + days * 86400000);
function addMonths(iso, months) {
  const year = +iso.slice(0, 4), month = +iso.slice(5, 7) - 1, day = +iso.slice(8, 10);
  const total = month + months;
  const newYear = year + Math.floor(total / 12), newMonth = ((total % 12) + 12) % 12;
  const last = new Date(Date.UTC(newYear, newMonth + 1, 0)).getUTCDate();
  return newYear + '-' + pad(newMonth + 1) + '-' + pad(Math.min(day, last));
}
const daysBetween = (from, to) => Math.round((utc(to) - utc(from)) / 86400000);
const STEPS = {'Every week': [7, 0], 'Every 2 weeks': [14, 0], 'Every month': [0, 1], 'Every 2 months': [0, 2],
  'Every 3 months': [0, 3], 'Every 6 months': [0, 6], 'Every year': [0, 12]};
function advance(iso, repeats) {
  const step = STEPS[repeats];
  if (!step || !isIso(iso)) return '';
  return step[0] ? addDays(iso, step[0]) : addMonths(iso, step[1]);
}
// The next due date after `after`, stepping from `from` (a missed month is skipped, not stacked up).
function nextAfter(from, repeats, after) {
  if (!STEPS[repeats]) return '';
  let next = advance(isIso(from) ? from : after, repeats);
  for (let guard = 0; next && next <= after && guard < 1000; guard++) next = advance(next, repeats);
  return next;
}
function parseDateText(text) {
  const value = String(text ?? '').trim();
  let match = /^(\d{4})-(\d{1,2})-(\d{1,2})/.exec(value);
  let iso = '';
  if (match) iso = match[1] + '-' + pad(match[2]) + '-' + pad(match[3]);
  else if ((match = /^(\d{1,2})[-/.](\d{1,2})[-/.](\d{2}|\d{4})$/.exec(value))) {
    // Day first, as written in India: 10-12-26 is 10 December 2026.
    iso = (match[3].length === 2 ? '20' + match[3] : match[3]) + '-' + pad(match[2]) + '-' + pad(match[1]);
  } else if ((match = /^(\d{1,2})[\s-]+([A-Za-z]{3})[A-Za-z]*[\s,-]+(\d{4})$/.exec(value))) {
    const month = MONTHS.findIndex(name => name.toLowerCase() === match[2].toLowerCase());
    if (month >= 0) iso = match[3] + '-' + pad(month + 1) + '-' + pad(match[1]);
  }
  // Written like a date but not a real one (such as 0001-01-01 or 31-02-2026): treat it as no date.
  return isIso(iso) ? iso : match ? '' : value;
}
const EPOCH = {false: Date.UTC(1899, 11, 30), true: Date.UTC(1904, 0, 1)};
const isoFromSerial = (serial, date1904) => fromUtc(EPOCH[Boolean(date1904)] + Math.floor(serial) * 86400000);
const serialFromIso = (iso, date1904) => (utc(iso) - EPOCH[Boolean(date1904)]) / 86400000;
function showDate(iso, options = {}) {
  if (!isIso(iso)) return /^\d{1,4}-\d{1,2}-\d{1,2}$/.test(iso || '') ? '' : iso || '';
  const day = new Date(utc(iso));
  let text = day.getUTCDate() + ' ' + MONTHS[day.getUTCMonth()];
  if (options.weekday) text = DAYS[day.getUTCDay()] + ' ' + text;
  if (options.year !== false && (options.year || day.getUTCFullYear() !== new Date().getFullYear())) text += ' ' + day.getUTCFullYear();
  return text;
}
function showTime(time) {
  const match = /^(\d{1,2}):(\d{2})/.exec(time || '');
  if (!match) return time || '';
  const hours = +match[1];
  return (hours % 12 || 12) + '.' + match[2] + ' ' + (hours < 12 ? 'am' : 'pm');
}
const monthKey = iso => iso.slice(0, 7);
const monthName = key => MONTHS_LONG[+key.slice(5, 7) - 1] + ' ' + key.slice(0, 4);
function stamp(isoTime) {
  const time = new Date(isoTime || Date.now());
  return time.getFullYear() + '-' + pad(time.getMonth() + 1) + '-' + pad(time.getDate()) + ' ' + pad(time.getHours()) + ':' + pad(time.getMinutes());
}
const money = value => (typeof value === 'number' ? '₹ ' + value.toLocaleString('en-IN', {maximumFractionDigits: 2}) : '');

// ---------------------------------------------------------------------------
// Reading and writing .xlsx files (a ZIP of XML parts) without libraries
// ---------------------------------------------------------------------------
const crcTable = Array.from({length: 256}, (_, byte) => {
  for (let bit = 0; bit < 8; bit++) byte = (byte >>> 1) ^ ((byte & 1) ? 0xedb88320 : 0);
  return byte;
});
const toBuffer = bytes => bytes instanceof ArrayBuffer ? bytes : bytes.buffer.slice(bytes.byteOffset, bytes.byteOffset + bytes.byteLength);
async function fingerprint(bytes) {
  return Array.from(new Uint8Array(await crypto.subtle.digest('SHA-256', toBuffer(bytes))), byte => byte.toString(16).padStart(2, '0')).join('');
}
function readZip(buffer) {
  const bytes = new Uint8Array(buffer);
  const view = new DataView(buffer);
  const parts = new Map();
  let end = bytes.length - 22;
  while (end >= Math.max(0, bytes.length - 65557) && view.getUint32(end, true) !== 0x06054b50) end--;
  if (end < 0 || view.getUint32(end, true) !== 0x06054b50) unsupported('The file is not a valid Excel (.xlsx) file.');
  const count = view.getUint16(end + 10, true);
  let offset = view.getUint32(end + 16, true);
  for (let index = 0; index < count; index++) {
    if (view.getUint32(offset, true) !== 0x02014b50) unsupported('The Excel file has an unsupported ZIP format.');
    if (view.getUint16(offset + 8, true) & 1) unsupported('The Excel file is encrypted.');
    const method = view.getUint16(offset + 10, true);
    const length = view.getUint32(offset + 20, true);
    const nameLength = view.getUint16(offset + 28, true);
    const extra = view.getUint16(offset + 30, true);
    const comment = view.getUint16(offset + 32, true);
    const position = view.getUint32(offset + 42, true);
    const name = decoder.decode(bytes.subarray(offset + 46, offset + 46 + nameLength));
    if (view.getUint32(position, true) !== 0x04034b50) unsupported('The Excel file has a damaged ZIP entry.');
    const start = position + 30 + view.getUint16(position + 26, true) + view.getUint16(position + 28, true);
    parts.set(name, {method, bytes: bytes.subarray(start, start + length)});
    offset += 46 + nameLength + extra + comment;
  }
  return parts;
}
async function readPart(parts, name) {
  const part = parts.get(name);
  if (!part) return null;
  if (part.method === 0) return part.bytes;
  if (part.method !== 8) unsupported('The Excel file uses an unsupported compression format.');
  if (typeof DecompressionStream === 'undefined') unsupported('Open the app in a current version of your browser.');
  const stream = new Blob([part.bytes]).stream().pipeThrough(new DecompressionStream('deflate-raw'));
  return new Uint8Array(await new Response(stream).arrayBuffer());
}
function storedPart(bytes) {
  let crc = 0xffffffff;
  for (const byte of bytes) crc = (crc >>> 8) ^ crcTable[(crc ^ byte) & 255];
  return {crc: (crc ^ 0xffffffff) >>> 0, bytes};
}
function zip(files) {
  const chunks = [], directory = [];
  let position = 0, directorySize = 0;
  const header = length => new DataView(new ArrayBuffer(length));
  const u16 = (view, offset, value) => view.setUint16(offset, value, true);
  const u32 = (view, offset, value) => view.setUint32(offset, value, true);
  for (const [path, text] of files) {
    const part = storedPart(utf8.encode(text));
    const name = utf8.encode(path);
    const record = header(30);
    u32(record, 0, 0x04034b50); u16(record, 4, 20); u16(record, 6, 0x800); u16(record, 12, 33);
    u32(record, 14, part.crc); u32(record, 18, part.bytes.length); u32(record, 22, part.bytes.length); u16(record, 26, name.length);
    chunks.push(record.buffer, name, part.bytes);
    const central = header(46);
    u32(central, 0, 0x02014b50); u16(central, 4, 20); u16(central, 6, 20); u16(central, 8, 0x800); u16(central, 14, 33);
    u32(central, 16, part.crc); u32(central, 20, part.bytes.length); u32(central, 24, part.bytes.length);
    u16(central, 28, name.length); u32(central, 42, position);
    directory.push(central.buffer, name);
    directorySize += 46 + name.length;
    position += 30 + name.length + part.bytes.length;
  }
  const end = header(22);
  u32(end, 0, 0x06054b50); u16(end, 8, files.length); u16(end, 10, files.length);
  u32(end, 12, directorySize); u32(end, 16, position);
  return new Blob([...chunks, ...directory, end.buffer], {type: excelType});
}
const children = (node, name) => Array.from(node.children).filter(child => child.localName === name);
const descendants = (node, name) => Array.from(node.getElementsByTagNameNS('*', name));
function xml(bytes) {
  const document = new DOMParser().parseFromString(decoder.decode(bytes), 'application/xml');
  if (document.getElementsByTagName('parsererror').length) unsupported('A part of the Excel file could not be read.');
  return document;
}
const columnNumber = letters => [...letters].reduce((total, letter) => total * 26 + letter.charCodeAt(0) - 64, 0) - 1;
function columnLetters(index) {
  let letters = '';
  for (index += 1; index > 0; index = Math.floor((index - 1) / 26)) letters = String.fromCharCode(65 + (index - 1) % 26) + letters;
  return letters;
}
const normal = text => String(text ?? '').toLowerCase().replace(/[^a-z0-9]/g, '');
function hash(text) {
  let value = 0x811c9dc5;
  for (let i = 0; i < text.length; i++) value = Math.imul(value ^ text.charCodeAt(i), 0x01000193) >>> 0;
  return value.toString(36);
}
function emptyBook() {
  const data = {};
  for (const sheet of SHEETS) data[sheet.name] = [];
  return {data, extra: {}, lists: Object.fromEntries(LISTS.map(([name, values]) => [name, [...values]])), date1904: false, found: new Set()};
}
async function parseWorkbook(bytes) {
  const parts = readZip(toBuffer(bytes));
  const workbookXml = await readPart(parts, 'xl/workbook.xml');
  if (!workbookXml) unsupported('The Excel file has no workbook part.');
  const book = emptyBook();
  const workbook = xml(workbookXml);
  const properties = descendants(workbook, 'workbookPr')[0];
  book.date1904 = ['1', 'true'].includes(properties?.getAttribute('date1904') ?? '');
  const relations = new Map();
  const relationsXml = await readPart(parts, 'xl/_rels/workbook.xml.rels');
  let stringsPath = 'xl/sharedStrings.xml';
  if (relationsXml) {
    for (const relation of descendants(xml(relationsXml), 'Relationship')) {
      const target = relation.getAttribute('Target') || '';
      const path = target.startsWith('/') ? target.slice(1) : 'xl/' + target.replace(/^\.\//, '');
      relations.set(relation.getAttribute('Id'), path);
      if ((relation.getAttribute('Type') || '').endsWith('/sharedStrings')) stringsPath = path;
    }
  }
  const strings = [];
  const stringsXml = await readPart(parts, stringsPath);
  if (stringsXml) {
    for (const item of descendants(xml(stringsXml), 'si')) {
      strings.push(descendants(item, 't').filter(text => text.parentNode.localName !== 'rPh').map(text => text.textContent).join(''));
    }
  }
  for (const sheet of descendants(workbook, 'sheet')) {
    const name = sheet.getAttribute('name') || '';
    const known = SHEET_ORDER.find(item => normal(item) === normal(name));
    if (!known) continue;
    const id = sheet.getAttributeNS('http://schemas.openxmlformats.org/officeDocument/2006/relationships', 'id') || sheet.getAttribute('r:id');
    const sheetXml = await readPart(parts, relations.get(id) || '');
    if (!sheetXml) continue;
    const grid = readGrid(xml(sheetXml), strings);
    book.found.add(known);
    if (known === 'Lists') readLists(book, grid);
    else readRecords(book, known, grid);
  }
  assignMissingIds(book);
  return book;
}
function readGrid(sheet, strings) {
  const grid = [];
  let rowIndex = -1;
  for (const row of descendants(sheet, 'row')) {
    const number = Number(row.getAttribute('r'));
    rowIndex = number > 0 ? number - 1 : rowIndex + 1;
    const values = [];
    let column = -1;
    for (const cell of children(row, 'c')) {
      const reference = /^([A-Z]+)/.exec(cell.getAttribute('r') || '');
      column = reference ? columnNumber(reference[1]) : column + 1;
      const type = cell.getAttribute('t');
      const raw = children(cell, 'v')[0]?.textContent ?? '';
      let value;
      if (type === 's') value = strings[Number(raw)] ?? '';
      else if (type === 'inlineStr') value = descendants(cell, 't').filter(text => text.parentNode.localName !== 'rPh').map(text => text.textContent).join('');
      else if (type === 'b') value = raw === '1' ? 'Yes' : 'No';
      else if (type === 'str' || type === 'e' || type === 'd') value = raw;
      else value = raw === '' ? '' : (Number.isFinite(Number(raw)) ? Number(raw) : raw);
      values[column] = value;
    }
    grid[rowIndex] = values;
  }
  return grid;
}
const isBlank = value => value === undefined || value === null || (typeof value === 'string' && value.trim() === '');
function readLists(book, grid) {
  const header = grid[0] || [];
  header.forEach((title, column) => {
    const name = LISTS.find(([listName]) => normal(listName) === normal(title))?.[0];
    if (!name) return;
    const values = [];
    for (let row = 1; row < grid.length; row++) {
      const value = grid[row]?.[column];
      if (!isBlank(value)) values.push(String(value).trim());
    }
    book.lists[name] = [...new Set(values)];
  });
}
function convert(value, kind, date1904) {
  if (isBlank(value)) return '';
  if (kind === 'date') {
    if (typeof value !== 'number') return parseDateText(value);
    const iso = value >= 1 ? isoFromSerial(value, date1904) : '';
    return isIso(iso) ? iso : '';
  }
  if (kind === 'num' || kind === 'int') {
    if (typeof value === 'number') return value;
    const number = Number(String(value).replace(/[,₹\s]/g, ''));
    return String(value).trim() !== '' && Number.isFinite(number) ? number : String(value);
  }
  return typeof value === 'number' ? String(value) : String(value).replace(/\r\n/g, '\n');
}
function readRecords(book, name, grid) {
  const definition = sheetDef(name);
  const header = grid[0] || [];
  const map = [], extras = [];
  header.forEach((title, column) => {
    if (isBlank(title)) return;
    const key = normal(title);
    const col = definition.cols.find(item => normal(item.header) === key || normal(item.field) === key ||
      (item.field === 'key' && key.startsWith('key')));
    if (col && !map.some(entry => entry?.col === col)) map[column] = {col};
    else { map[column] = {extra: String(title)}; extras.push(String(title)); }
  });
  book.extra[name] = extras;
  for (let row = 1; row < grid.length; row++) {
    const values = grid[row];
    if (!values || values.every(isBlank)) continue;
    const record = {};
    values.forEach((value, column) => {
      const target = map[column];
      if (!target || isBlank(value)) return;
      if (target.col) record[target.col.field] = convert(value, target.col.kind, book.date1904);
      else (record.extra ||= {})[target.extra] = typeof value === 'string' ? value : value;
    });
    if (definition.cols.some(col => col.field === 'key')) {
      record.key = String(record.key || '').trim() || 'm' + hash(name + '|' + row + '|' + JSON.stringify(values));
    }
    book.data[name].push(record);
  }
}
function idNumber(id, prefix) {
  const match = new RegExp('^' + prefix + '-?(\\d+)$', 'i').exec(String(id || '').trim());
  return match ? Number(match[1]) : 0;
}
function nextId(book, prefix) {
  let highest = 0;
  for (const sheet of SHEETS.filter(item => item.prefix === prefix)) {
    for (const record of book.data[sheet.name]) highest = Math.max(highest, idNumber(record.id, prefix));
  }
  return prefix + '-' + String(highest + 1).padStart(4, '0');
}
function assignMissingIds(book) {
  // Rows typed straight into Excel get an ID; every device numbers them the same way.
  for (const sheet of SHEETS.filter(item => item.prefix)) {
    for (const record of book.data[sheet.name]) if (!String(record.id || '').trim()) record.id = nextId(book, sheet.prefix);
  }
}
const escapeXml = text => String(text).replace(/[\u0000-\u0008\u000b\u000c\u000e-\u001f\ufffe\uffff]/g, '')
  .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
function textCell(reference, text, style) {
  return '<c r="' + reference + '" t="inlineStr" s="' + style + '"><is><t xml:space="preserve">' +
    escapeXml(String(text).slice(0, 32000)) + '</t></is></c>';
}
function cellXml(reference, value, kind, date1904) {
  if (isBlank(value)) return '';
  if (kind === 'date' && isIso(value)) return '<c r="' + reference + '" s="2"><v>' + serialFromIso(value, date1904) + '</v></c>';
  if ((kind === 'num' || kind === 'int') && typeof value === 'number' && Number.isFinite(value)) {
    return '<c r="' + reference + '" s="' + (kind === 'int' ? 5 : 4) + '"><v>' + value + '</v></c>';
  }
  if (kind === 'extra' && typeof value === 'number' && Number.isFinite(value)) return '<c r="' + reference + '"><v>' + value + '</v></c>';
  return textCell(reference, value, kind === 'wrap' ? 3 : 0);
}
function worksheetXml(columns, rows, date1904) {
  const lastColumn = columnLetters(Math.max(columns.length, 1) - 1);
  const widths = columns.map((col, index) => '<col min="' + (index + 1) + '" max="' + (index + 1) + '" width="' + col.width +
    '" customWidth="1"' + (col.kind === 'key' ? ' hidden="1"' : '') + '/>').join('');
  const header = '<row r="1">' + columns.map((col, index) => textCell(columnLetters(index) + '1', col.header, 1)).join('') + '</row>';
  const body = rows.map((values, rowIndex) => '<row r="' + (rowIndex + 2) + '">' +
    values.map((value, index) => cellXml(columnLetters(index) + (rowIndex + 2), value, columns[index].kind, date1904)).join('') + '</row>').join('');
  return '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<worksheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<sheetViews><sheetView workbookViewId="0"><pane ySplit="1" topLeftCell="A2" activePane="bottomLeft" state="frozen"/></sheetView></sheetViews>' +
    '<sheetFormatPr defaultRowHeight="15"/>' + (widths ? '<cols>' + widths + '</cols>' : '') +
    '<sheetData>' + header + body + '</sheetData>' +
    (rows.length ? '<autoFilter ref="A1:' + lastColumn + (rows.length + 1) + '"/>' : '') +
    '<pageMargins left="0.5" right="0.5" top="0.75" bottom="0.75" header="0.3" footer="0.3"/></worksheet>';
}
const STYLES = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
  '<styleSheet xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main">' +
  '<numFmts count="1"><numFmt numFmtId="164" formatCode="d mmm yyyy"/></numFmts>' +
  '<fonts count="2"><font><sz val="11"/><name val="Calibri"/><family val="2"/></font>' +
  '<font><b/><sz val="11"/><color rgb="FF174F4A"/><name val="Calibri"/><family val="2"/></font></fonts>' +
  '<fills count="3"><fill><patternFill patternType="none"/></fill><fill><patternFill patternType="gray125"/></fill>' +
  '<fill><patternFill patternType="solid"><fgColor rgb="FFE3EFEC"/><bgColor indexed="64"/></patternFill></fill></fills>' +
  '<borders count="1"><border><left/><right/><top/><bottom/><diagonal/></border></borders>' +
  '<cellStyleXfs count="1"><xf numFmtId="0" fontId="0" fillId="0" borderId="0"/></cellStyleXfs>' +
  '<cellXfs count="6">' +
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top"/></xf>' +
  '<xf numFmtId="0" fontId="1" fillId="2" borderId="0" xfId="0" applyFont="1" applyFill="1" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
  '<xf numFmtId="164" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left" vertical="top"/></xf>' +
  '<xf numFmtId="0" fontId="0" fillId="0" borderId="0" xfId="0" applyAlignment="1"><alignment vertical="top" wrapText="1"/></xf>' +
  '<xf numFmtId="4" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment vertical="top"/></xf>' +
  '<xf numFmtId="1" fontId="0" fillId="0" borderId="0" xfId="0" applyNumberFormat="1" applyAlignment="1"><alignment horizontal="left" vertical="top"/></xf>' +
  '</cellXfs><cellStyles count="1"><cellStyle name="Normal" xfId="0" builtinId="0"/></cellStyles></styleSheet>';
async function writeWorkbook(book) {
  const sheets = [];
  for (const name of SHEET_ORDER) {
    if (name === 'Lists') {
      const columns = LISTS.map(([title]) => C(title, title, 24));
      const longest = Math.max(0, ...LISTS.map(([title]) => (book.lists[title] || []).length));
      const rows = Array.from({length: longest}, (_, row) => LISTS.map(([title]) => book.lists[title]?.[row] ?? ''));
      sheets.push({name, xml: worksheetXml(columns, rows, book.date1904), rows: rows.length, columns: columns.length});
      continue;
    }
    const definition = sheetDef(name);
    const extras = book.extra[name] || [];
    const columns = [...definition.cols.filter(col => col.field !== 'key'), ...extras.map(title => C(null, title, 16, 'extra')),
      ...definition.cols.filter(col => col.field === 'key')];
    const rows = book.data[name].map(record => columns.map(col => col.field ? record[col.field] : record.extra?.[col.header]));
    sheets.push({name, xml: worksheetXml(columns, rows, book.date1904), rows: rows.length, columns: columns.length});
  }
  const files = [];
  files.push(['[Content_Types].xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types">' +
    '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>' +
    '<Default Extension="xml" ContentType="application/xml"/>' +
    '<Override PartName="/xl/workbook.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.sheet.main+xml"/>' +
    '<Override PartName="/xl/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.styles+xml"/>' +
    sheets.map((_, index) => '<Override PartName="/xl/worksheets/sheet' + (index + 1) +
      '.xml" ContentType="application/vnd.openxmlformats-officedocument.spreadsheetml.worksheet+xml"/>').join('') + '</Types>']);
  files.push(['_rels/.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    '<Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="xl/workbook.xml"/>' +
    '</Relationships>']);
  const filters = sheets.map((sheet, index) => sheet.rows ? '<definedName name="_xlnm._FilterDatabase" localSheetId="' + index +
    '" hidden="1">\'' + escapeXml(sheet.name) + '\'!$A$1:$' + columnLetters(sheet.columns - 1) + '$' + (sheet.rows + 1) + '</definedName>' : '').join('');
  files.push(['xl/workbook.xml', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<workbook xmlns="http://schemas.openxmlformats.org/spreadsheetml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">' +
    '<workbookPr' + (book.date1904 ? ' date1904="1"' : '') + '/><bookViews><workbookView activeTab="0"/></bookViews><sheets>' +
    sheets.map((sheet, index) => '<sheet name="' + escapeXml(sheet.name) + '" sheetId="' + (index + 1) + '" r:id="rId' + (index + 1) + '"/>').join('') +
    '</sheets>' + (filters ? '<definedNames>' + filters + '</definedNames>' : '') + '</workbook>']);
  files.push(['xl/_rels/workbook.xml.rels', '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n' +
    '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">' +
    sheets.map((_, index) => '<Relationship Id="rId' + (index + 1) +
      '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/worksheet" Target="worksheets/sheet' + (index + 1) + '.xml"/>').join('') +
    '<Relationship Id="rId' + (sheets.length + 1) + '" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/styles" Target="styles.xml"/>' +
    '</Relationships>']);
  files.push(['xl/styles.xml', STYLES]);
  sheets.forEach((sheet, index) => files.push(['xl/worksheets/sheet' + (index + 1) + '.xml', sheet.xml]));
  return new Uint8Array(await zip(files).arrayBuffer());
}

// ---------------------------------------------------------------------------
// Changes. Each change made on this device is kept until it is in OneDrive's copy.
// When another device saved first, the changes are applied again to its copy.
// ---------------------------------------------------------------------------
const ALREADY_DONE = Symbol('already done');
const conflict = message => Object.assign(new Error(message || 'it was changed or removed on another device'), {conflict: true});
const same = (a, b) => String(a ?? '') === String(b ?? '');
const findIn = (book, sheet, key) => book.data[sheet].find(record => record.key === key);
const FIELD_NAMES = Object.fromEntries(SHEETS.flatMap(sheet => sheet.cols.map(col => [sheet.name + '.' + col.field, col.header])));
FIELD_NAMES[PRIVATE + '.data'] = 'this personal item';
// Every change that reaches the file leaves its ID in the History sheet. A change whose ID is
// already there is never applied a second time, whichever device saved it.
function savedChanges(book) {
  if (!book.changeIds) book.changeIds = new Set(book.data.History.map(row => row.change).filter(Boolean));
  return book.changeIds;
}
function remember(book, change, action, sheet, id, details) {
  const history = book.data.History;
  history.push({when: stamp(change.at), who: change.by || '', action, sheet, id: id || '', details: details || '', change: change.id || ''});
  savedChanges(book).add(change.id);
  if (history.length > HISTORY_LIMIT) history.splice(0, history.length - HISTORY_LIMIT);
}
function summary(record) {
  return record.title || record.description || record.task || '';
}
function applyChange(book, change) {
  const {type, sheet, key} = change;
  if (change.id && savedChanges(book).has(change.id)) return ALREADY_DONE;
  if (type === 'add') {
    if (findIn(book, sheet, change.record.key) || (sheet === 'Works' && findIn(book, 'Completed', change.record.key))) return ALREADY_DONE;
    const record = {...change.record};
    const definition = sheetDef(sheet);
    if (definition.prefix) record.id = nextId(book, definition.prefix);
    book.data[sheet].push(record);
    remember(book, change, 'Added', sheet, record.id, summary(record));
    return record;
  }
  if (type === 'edit') {
    const record = findIn(book, sheet, key);
    if (!record) throw conflict(sheet === 'Works' && findIn(book, 'Completed', key) ? 'the work was completed on another device' : undefined);
    // Field by field: a field someone else changed meanwhile keeps their value and is reported;
    // the other fields of this change still go in.
    const clashes = Object.keys(change.set).filter(field => !same(record[field], change.set[field]) && !same(record[field], change.before[field]));
    for (const field of clashes) {
      (change.clashes ||= []).push(FIELD_NAMES[sheet + '.' + field] || field);
      delete change.set[field];
      delete change.before[field];
    }
    const changed = Object.entries(change.set).filter(([field, value]) => !same(record[field], value));
    if (!changed.length) {
      if (clashes.length) { delete change.clashes; throw conflict('someone else changed ' + clashes.map(field => FIELD_NAMES[sheet + '.' + field] || field).join(', ') + ' at the same time'); }
      return ALREADY_DONE;
    }
    for (const [field, value] of changed) record[field] = value;
    remember(book, change, 'Edited', sheet, record.id, sheet === PRIVATE ? 'Locked item changed' : changed.map(([field, value]) =>
      (FIELD_NAMES[sheet + '.' + field] || field) + ': ' + (value === '' ? '(empty)' : value)).join('; '));
    return record;
  }
  if (type === 'update') {
    const record = findIn(book, 'Works', key);
    if (!record) throw conflict(findIn(book, 'Completed', key) ? 'the work was completed on another device' : undefined);
    const lines = String(record.updates || '').split('\n');
    if (lines.includes(change.line)) return ALREADY_DONE;
    record.updates = record.updates ? record.updates + '\n' + change.line : change.line;
    remember(book, change, 'Update added', 'Works', record.id, change.line);
    return record;
  }
  if (type === 'complete') {
    if (findIn(book, 'Completed', key)) throw conflict('it was already marked complete on another device');
    const works = book.data.Works;
    const index = works.findIndex(record => record.key === key);
    if (index < 0) throw conflict();
    const [work] = works.splice(index, 1);
    const {status: _status, ...rest} = work;
    const done = {...rest, completedOn: change.completedOn, doneBy: change.doneBy, actualCost: change.actualCost, finalRemark: change.finalRemark};
    book.data.Completed.push(done);
    remember(book, change, 'Completed', 'Completed', done.id, summary(done));
    if (STEPS[work.repeats] && change.nextKey && change.nextDue && !findIn(book, 'Works', change.nextKey) && !findIn(book, 'Completed', change.nextKey)) {
      const next = {key: change.nextKey, id: nextId(book, 'W'), enteredOn: change.completedOn, enteredBy: change.by,
        type: work.type, location: work.location, description: work.description, status: change.nextStatus || 'New',
        priority: work.priority, assignedTo: work.assignedTo, phone: work.phone, estCost: work.estCost,
        due: change.nextDue, repeats: work.repeats, updates: ''};
      works.push(next);
      remember(book, change, 'Added (repeats)', 'Works', next.id, summary(next) + ', due ' + next.due);
    }
    return done;
  }
  if (type === 'reopen') {
    if (findIn(book, 'Works', key)) throw conflict('it was already reopened on another device');
    const completed = book.data.Completed;
    const index = completed.findIndex(record => record.key === key);
    if (index < 0) throw conflict();
    const [done] = completed.splice(index, 1);
    const {completedOn: _1, doneBy: _2, actualCost: _3, finalRemark: _4, ...work} = done;
    work.status = change.status;
    work.updates = work.updates ? work.updates + '\n' + change.line : change.line;
    book.data.Works.push(work);
    remember(book, change, 'Reopened', 'Works', work.id, summary(work));
    return work;
  }
  if (type === 'delete') {
    const list = book.data[sheet];
    const index = list.findIndex(record => record.key === key);
    if (index < 0) return ALREADY_DONE;
    const [record] = list.splice(index, 1);
    const definition = sheetDef(sheet);
    remember(book, change, 'Deleted', sheet, record.id, sheet === PRIVATE ? 'Locked item deleted' : definition.cols.filter(col => col.field !== 'key' && col.field !== 'id' && !isBlank(record[col.field]))
      .map(col => col.header + ': ' + record[col.field]).join('; '));
    return record;
  }
  if (type === 'routineDone') {
    if (findIn(book, 'Routine log', change.logKey)) return ALREADY_DONE;
    const routine = findIn(book, 'Routines', key);
    if (!routine) throw conflict();
    if (!same(routine.nextDue, change.dueBefore)) throw conflict('it was already marked done on another device');
    book.data['Routine log'].push({key: change.logKey, date: change.date, routineId: routine.id, task: routine.task,
      by: change.doneBy, amount: change.amount, note: change.note});
    routine.lastDone = change.date;
    if (change.amount !== '') routine.lastAmount = change.amount;
    routine.nextDue = change.nextDue;
    remember(book, change, 'Marked done', 'Routines', routine.id, routine.task + (change.amount !== '' ? ', ' + money(change.amount) : ''));
    return routine;
  }
  if (type === 'restorePrivate') {
    // An older version of the app saved the file without the Private notes sheet: put the rows back.
    const rows = book.data[PRIVATE];
    const missing = change.records.filter(record => !rows.some(row => row.key === record.key));
    if (!missing.length) return ALREADY_DONE;
    rows.push(...missing.map(record => ({...record})));
    remember(book, change, 'Personal notes put back', PRIVATE, '', missing.length + ' locked note' + (missing.length === 1 ? '' : 's') +
      ' put back after an older version of the app left them out of the file');
    return rows;
  }
  if (type === 'list') {
    // Dropdown choices, edited in Settings. Kept in the Lists sheet.
    const items = book.lists[change.list];
    if (!items) throw conflict('the list is not in the file');
    const at = text => items.findIndex(item => item.toLowerCase() === String(text).trim().toLowerCase());
    const where = at(change.value);
    if (change.op === 'add') {
      if (where >= 0) return ALREADY_DONE;
      items.push(change.value);
      remember(book, change, 'List choice added', 'Lists', change.list, change.value);
    } else if (change.op === 'rename') {
      const taken = at(change.to);
      if (where < 0) {
        if (taken >= 0) return ALREADY_DONE;
        throw conflict('it was renamed or removed on another device');
      }
      if (taken >= 0 && taken !== where) throw conflict('“' + change.to + '” is already in the list');
      if (items[where] === change.to) return ALREADY_DONE;
      const old = items[where];
      items[where] = change.to;
      // Items that use the old name get the new one, so filters and lists stay together.
      let count = 0;
      for (const [sheet, field] of LIST_FIELDS[change.list] || []) {
        for (const record of book.data[sheet]) if (record[field] === old) { record[field] = change.to; count++; }
      }
      remember(book, change, 'List choice renamed', 'Lists', change.list, old + ' → ' + change.to +
        (count ? ' (' + count + ' item' + (count === 1 ? '' : 's') + ' updated)' : ''));
    } else if (change.op === 'delete') {
      if (where < 0) return ALREADY_DONE;
      items.splice(where, 1);
      remember(book, change, 'List choice removed', 'Lists', change.list, change.value);
    } else if (change.op === 'move') {
      if (where < 0) return ALREADY_DONE;
      const target = Math.max(0, Math.min(change.index, items.length - 1));
      if (target === where) return ALREADY_DONE;
      items.splice(target, 0, ...items.splice(where, 1));
      remember(book, change, 'List order changed', 'Lists', change.list, items[target] + ' moved to place ' + (target + 1));
    } else unsupported('Unknown list change.');
    return items;
  }
  unsupported('Unknown change.');
}

// ---------------------------------------------------------------------------
// Device storage
// ---------------------------------------------------------------------------
function store(mode, key, value) {
  return new Promise((resolve, reject) => {
    const request = indexedDB.open('hh-notes-works', 1);
    request.onupgradeneeded = () => request.result.createObjectStore('state');
    request.onerror = () => reject(request.error);
    request.onblocked = () => reject(new Error('Storage on this device is busy.'));
    request.onsuccess = () => {
      const database = request.result;
      try {
        const transaction = database.transaction('state', mode);
        const objects = transaction.objectStore('state');
        const result = mode === 'readonly' ? objects.get(key) : value === undefined ? objects.delete(key) : objects.put(value, key);
        transaction.oncomplete = () => { database.close(); resolve(result.result); };
        transaction.onabort = () => { database.close(); reject(transaction.error); };
      } catch (error) { database.close(); reject(error); }
    };
  });
}
const NAME_KEY = 'hhnw-name', VIEW_KEY = 'hhnw-view', SEEN_KEY = 'hhnw-seen-notes';
const myName = () => (localStorage.getItem(NAME_KEY) || '').trim();
let book = null, base = null, pending = [], busyRebuilding = false;
function savePending() {
  return store('readwrite', 'pending', pending).catch(() => {
    status('Could not keep your changes on this device. Keep the app open until they reach OneDrive.');
  });
}
async function rebuild(bytes, changes) {
  const opened = bytes ? await parseWorkbook(bytes) : emptyBook();
  // This version always writes the Private notes sheet. A copy without it was saved by an older
  // version of the app, which leaves out sheets it does not know: keep the personal notes.
  const before = book?.data[PRIVATE] || [];
  if (bytes && !opened.found.has(PRIVATE) && before.length) {
    changes = [...changes, {type: 'restorePrivate', id: newKey(), at: new Date().toISOString(), by: myName(),
      records: before.map(record => ({...record})), label: 'Putting back personal notes'}];
  }
  const kept = [], skipped = [];
  for (const change of changes) {
    // A change that is already in this copy is finished: drop it.
    try { if (applyChange(opened, change) !== ALREADY_DONE) kept.push(change); }
    catch (error) { skipped.push((change.label || 'A change') + ' (' + error.message.replace(/\.$/, '') + ')'); }
    if (change.clashes?.length) {
      skipped.push((change.label || 'A change') + ': ' + change.clashes.join(', ') + ' kept as changed by someone else at the same time');
      delete change.clashes;
    }
  }
  book = opened;
  render();
  return {kept, skipped};
}
let queued = [];
async function withRebuildLock(task) {
  busyRebuilding = true;
  try { return await task(); } finally {
    busyRebuilding = false;
    // Changes made while the file was being refreshed are applied now, on top of the fresh copy.
    const waiting = queued;
    queued = [];
    for (const change of waiting) applyUserChange(change);
  }
}
const newKey = () => Array.from(crypto.getRandomValues(new Uint8Array(10)), byte => (byte % 36).toString(36)).join('');
function userChange(change) {
  Object.assign(change, {id: newKey(), at: new Date().toISOString(), by: myName()});
  if (busyRebuilding) { queued.push(change); return true; }
  return applyUserChange(change);
}
function applyUserChange(change) {
  if (!book) book = emptyBook();
  try { applyChange(book, change); }
  catch (error) { warn('Not saved: ' + (change.label ? change.label + ': ' : '') + error.message + '.'); render(); return false; }
  if (change.clashes?.length) {
    warn((change.label || 'Change') + ': ' + change.clashes.join(', ') + ' was changed by someone else meanwhile, so their value is kept.');
    delete change.clashes;
  }
  pending.push(change);
  savePending();
  render();
  scheduleSync(1500);
  return true;
}

// ---------------------------------------------------------------------------
// Personal notes. Each note is locked on this device with a key made from the owner's password
// (PBKDF2, then AES-GCM) before it goes into the Excel file. The password and the opened notes are
// never saved anywhere; they stay in memory until the notes are locked again.
// A locked note is: v1.<salt>.<check>.<iv>.<locked text>. The salt and check let the app find which
// notes a password opens; the check cannot be turned back into the password.
// ---------------------------------------------------------------------------
const LOCK_KEY = 'hhnw-my-lock', NOTE_MODE_KEY = 'hhnw-note-mode', MODE_KEY = 'hhnw-modes';
const PBKDF2_ROUNDS = 250000, MAX_LOCKED = 32000;
function b64(bytes) {
  let text = '';
  for (let i = 0; i < bytes.length; i += 8192) text += String.fromCharCode(...bytes.subarray(i, i + 8192));
  return btoa(text).replace(/\+/g, '-').replace(/\//g, '_').replace(/=+$/, '');
}
const unb64 = text => Uint8Array.from(atob(text.replace(/-/g, '+').replace(/_/g, '/')), char => char.charCodeAt(0));
function lockedParts(data) {
  const [version, salt, check, iv, body] = String(data || '').split('.');
  return version === 'v1' && salt && check && iv && body ? {salt, check, iv, body} : null;
}
async function deriveLock(password, salt) {
  const material = await crypto.subtle.importKey('raw', utf8.encode(password.normalize('NFC')), 'PBKDF2', false, ['deriveBits']);
  const bits = new Uint8Array(await crypto.subtle.deriveBits({name: 'PBKDF2', hash: 'SHA-256', salt: unb64(salt), iterations: PBKDF2_ROUNDS}, material, 512));
  const key = await crypto.subtle.importKey('raw', bits.slice(0, 32), 'AES-GCM', false, ['encrypt', 'decrypt']);
  const check = b64(new Uint8Array(await crypto.subtle.digest('SHA-256', bits.slice(32))).slice(0, 16));
  bits.fill(0);
  return {salt, check, key};
}
let vault = null;                 // {locks: Map(salt -> lock), primary: lock} while my notes are open
const openedNotes = new Map();    // locked text -> opened note, while my notes are open
// Every password lock that is in use: the one this device last used, and the ones on saved notes.
function knownLocks() {
  const locks = new Map();
  const [salt, check] = (localStorage.getItem(LOCK_KEY) || '').split('.');
  if (salt && check) locks.set(salt, check);
  for (const row of book?.data[PRIVATE] || []) {
    const parts = lockedParts(row.data);
    if (parts && !locks.has(parts.salt)) locks.set(parts.salt, parts.check);
  }
  return locks;
}
// Once opened, personal items stay open on this device until midnight (or until Lock), even when the app
// is closed: the keys are kept in this device's storage as keys that cannot be read out, never the password.
let vaultUntil = 0;
const midnight = () => { const date = new Date(); date.setHours(24, 0, 0, 0); return date.getTime(); };
function openVault(locks, primary) {
  vault = {locks: new Map(locks.map(lock => [lock.salt, lock])), primary};
  vaultUntil = midnight();
  localStorage.setItem(LOCK_KEY, primary.salt + '.' + primary.check);
  store('readwrite', 'vault', {until: vaultUntil, primary: primary.salt, locks}).catch(() => {});
}
async function restoreVault() {
  try {
    const saved = await store('readonly', 'vault');
    if (!saved) return;
    if (!(saved.until > Date.now()) || !saved.locks?.length) { await store('readwrite', 'vault', undefined); return; }
    vault = {locks: new Map(saved.locks.map(lock => [lock.salt, lock])), primary: saved.locks.find(lock => lock.salt === saved.primary) || saved.locks[0]};
    vaultUntil = saved.until;
  } catch { /* stays locked */ }
}
function lockIfLate() {
  if (vault && Date.now() >= vaultUntil) lockNotes();
}
// Opens every lock this password fits (the same password set up on two phones makes two locks).
async function unlockNotes(password) {
  const tried = await Promise.all([...knownLocks()].map(async ([salt, check]) => {
    const lock = await deriveLock(password, salt);
    return lock.check === check ? lock : null;
  }));
  const fits = tried.filter(Boolean);
  if (!fits.length) return false;
  const last = localStorage.getItem(LOCK_KEY) || '';
  openVault(fits, fits.find(lock => lock.salt + '.' + lock.check === last) || fits[0]);
  return true;
}
async function startNotes(password) {
  if (await unlockNotes(password)) return;
  const lock = await deriveLock(password, b64(crypto.getRandomValues(new Uint8Array(16))));
  openVault([lock], lock);
}
// Takes opened personal items off the page, not just out of sight.
const clearLists = (within = document) => within.querySelectorAll('[data-part=list],[data-part=summary],[data-part=today]')
  .forEach(element => element.replaceChildren());
function lockNotes() {
  vault = null;
  vaultUntil = 0;
  store('readwrite', 'vault', undefined).catch(() => {});
  openedNotes.clear();
  clearLists();
  lockPrepared = false;
  for (const dialog of document.querySelectorAll('dialog')) if (dialog.open && editingMineItem(dialog)) dialog.close();
  $('lockPassword').value = '';
  $('lockRepeat').value = '';
  if (book) render();
}
// The row's key goes in as extra data, so a locked note copied onto another row does not open.
async function lockNote(rowKey, note) {
  const lock = vault.primary;
  const iv = crypto.getRandomValues(new Uint8Array(12));
  const body = new Uint8Array(await crypto.subtle.encrypt({name: 'AES-GCM', iv, additionalData: utf8.encode(rowKey)}, lock.key,
    utf8.encode(JSON.stringify(note))));
  return ['v1', lock.salt, lock.check, b64(iv), b64(body)].join('.');
}
// null: not one of mine. {broken: true}: mine, but it was changed outside the app and cannot be opened.
async function openLocked(row) {
  const parts = lockedParts(row.data);
  const lock = parts && vault?.locks.get(parts.salt);
  if (!lock || lock.check !== parts.check) return null;
  const cacheKey = row.key + '|' + row.data;
  if (openedNotes.has(cacheKey)) return openedNotes.get(cacheKey);
  let note;
  try {
    const plain = await crypto.subtle.decrypt({name: 'AES-GCM', iv: unb64(parts.iv), additionalData: utf8.encode(row.key)}, lock.key, unb64(parts.body));
    note = JSON.parse(decoder.decode(plain));
  } catch { note = {broken: true}; }
  if (vault) openedNotes.set(cacheKey, note);
  return note;
}
// The personal items that are open, of one kind: note, work, routine or schedule (a note has no kind
// inside, as notes were made before the other kinds). The screens draw from what is already open and
// redraw once the rest is opened.
let opening = null, stillOpening = false;
const myRow = row => {
  const parts = lockedParts(row.data), lock = parts && vault?.locks.get(parts.salt);
  return Boolean(lock && lock.check === parts.check);
};
function myItems(kind) {
  if (!vault || !book) return [];
  const found = [];
  let waiting = false;
  for (const row of book.data[PRIVATE]) {
    if (!myRow(row)) continue;
    const item = openedNotes.get(row.key + '|' + row.data);
    if (!item) waiting = true;
    else if ((item.k || 'note') === kind) found.push({row, item});
  }
  stillOpening = waiting;
  if (waiting && !opening) {
    const rows = [...book.data[PRIVATE]];
    opening = (async () => { for (const row of rows) await openLocked(row); })().catch(() => {}).finally(() => { opening = null; render(); });
  }
  return found;
}
// Personal works, routines and schedules look like shared records, so the same cards and forms draw them.
// `mine` keeps the locked row and the opened item, for saving.
const myRecords = kind => myItems(kind).map(({row, item}) => ({...item, key: row.key, id: '', mine: {row, item}}));
const MINE_NOUN = {note: 'note', work: 'work', routine: 'routine', schedule: 'schedule entry'};
// Saves a personal item: true when saved, false when the change was refused (the reason is shown),
// or a message for the form.
async function saveMine(kind, old, values) {
  if (!vault) return 'Your personal items were locked. Open them again, then save.';
  const now = new Date().toISOString();
  const key = old ? old.row.key : newKey();
  const item = {...(old?.item || {}), ...values, c: old?.item.c || now, u: now};
  if (kind !== 'note') item.k = kind;
  const data = await lockNote(key, item);
  if (data.length > MAX_LOCKED) return 'This is too long for one Excel cell. Make the text shorter.';
  openedNotes.set(key + '|' + data, item);
  return old
    ? userChange({type: 'edit', sheet: PRIVATE, key, set: {data}, before: {data: old.row.data}, label: 'Edit of a personal ' + MINE_NOUN[kind]})
    : userChange({type: 'add', sheet: PRIVATE, record: {key, owner: myName(), data}, label: 'New personal ' + MINE_NOUN[kind]});
}
function deleteMine(dialog, old, kind) {
  if (!old || !confirm('Delete this personal ' + MINE_NOUN[kind] + '? It cannot be brought back.')) return;
  if (userChange({type: 'delete', sheet: PRIVATE, key: old.row.key, label: 'Deleting a personal ' + MINE_NOUN[kind]})) dialog.close();
}

// ---------------------------------------------------------------------------
// Drawing the screens
// ---------------------------------------------------------------------------
const SVG = 'http://www.w3.org/2000/svg';
const ICONS = {
  search: ['M20 20l-4-4', 'C11 11 7'],
  note: ['M7 3h7l5 5v13H7z', 'M14 3v5h5', 'M10 13h6M10 17h6'],
  wrench: ['M14.7 6.3a4 4 0 0 0-5.4 5.4L3 18l3 3 6.3-6.3a4 4 0 0 0 5.4-5.4l-2.5 2.5-2.4-.6-.6-2.4z'],
  repeat: ['M20 11a8 8 0 0 0-14.9-4', 'M4 3v4h4', 'M4 13a8 8 0 0 0 14.9 4', 'M20 21v-4h-4'],
  calendar: ['M4 10h16M9 3v4M15 3v4', 'R4 5 16 16'],
  plus: ['M12 5v14M5 12h14'],
  gear: ['C12 12 3', 'M19.4 15a1.7 1.7 0 0 0 .3 1.8l.1.1a2 2 0 1 1-2.8 2.8l-.1-.1a1.7 1.7 0 0 0-1.8-.3 1.7 1.7 0 0 0-1 1.5V21a2 2 0 0 1-4 0v-.1a1.7 1.7 0 0 0-1.1-1.5 1.7 1.7 0 0 0-1.8.3l-.1.1a2 2 0 1 1-2.8-2.8l.1-.1a1.7 1.7 0 0 0 .3-1.8 1.7 1.7 0 0 0-1.5-1H3a2 2 0 0 1 0-4h.1a1.7 1.7 0 0 0 1.5-1.1 1.7 1.7 0 0 0-.3-1.8l-.1-.1a2 2 0 1 1 2.8-2.8l.1.1a1.7 1.7 0 0 0 1.8.3H9a1.7 1.7 0 0 0 1-1.5V3a2 2 0 0 1 4 0v.1a1.7 1.7 0 0 0 1 1.5 1.7 1.7 0 0 0 1.8-.3l.1-.1a2 2 0 1 1 2.8 2.8l-.1.1a1.7 1.7 0 0 0-.3 1.8V9a1.7 1.7 0 0 0 1.5 1H21a2 2 0 0 1 0 4h-.1a1.7 1.7 0 0 0-1.5 1z'],
  pin: ['M9 3h6l-1 6 3 3H7l3-3z', 'M12 12v9'],
  lock: ['R5 11 14 10', 'M8 11V7a4 4 0 0 1 8 0v4'],
  unlock: ['R5 11 14 10', 'M8 11V7a4 4 0 0 1 7.7-1.5'],
  check: ['M5 12l5 5 9-10'],
  done: ['C12 12 9', 'M8 12l3 3 5-6'],
  bell: ['M6 8a6 6 0 0 1 12 0c0 7 3 8 3 8H3s3-1 3-8', 'M10 20a2 2 0 0 0 4 0'],
  up: ['M12 19V5', 'M6 11l6-6 6 6'],
  down: ['M12 5v14', 'M6 13l6 6 6-6'],
  edit: ['M4 20h4L19 9l-4-4L4 16z', 'M13 7l4 4'],
  close: ['M6 6l12 12M18 6L6 18'],
  trash: ['M4 7h16', 'M10 11v6M14 11v6', 'M6 7l1 13h10l1-13', 'M9 7V4h6v3'],
};
function icon(name, size = 22, label) {
  const svg = document.createElementNS(SVG, 'svg');
  for (const [attribute, value] of Object.entries({width: size, height: size, viewBox: '0 0 24 24', fill: 'none', stroke: 'currentColor',
    'stroke-width': 2, 'stroke-linecap': 'round', 'stroke-linejoin': 'round'})) svg.setAttribute(attribute, value);
  if (label) { svg.setAttribute('role', 'img'); svg.setAttribute('aria-label', label); } else svg.setAttribute('aria-hidden', 'true');
  for (const shape of ICONS[name]) {
    let element;
    if (shape[0] === 'C') {
      const [cx, cy, r] = shape.slice(1).trim().split(' ');
      element = document.createElementNS(SVG, 'circle');
      element.setAttribute('cx', cx); element.setAttribute('cy', cy); element.setAttribute('r', r);
    } else if (shape[0] === 'R') {
      const [x, y, width, height] = shape.slice(1).trim().split(' ');
      element = document.createElementNS(SVG, 'rect');
      Object.entries({x, y, width, height, rx: 2}).forEach(([k, v]) => element.setAttribute(k, v));
    } else { element = document.createElementNS(SVG, 'path'); element.setAttribute('d', shape); }
    svg.append(element);
  }
  return svg;
}
function h(tag, props, ...kids) {
  const element = document.createElement(tag);
  for (const [name, value] of Object.entries(props || {})) {
    if (value === null || value === undefined || value === false) continue;
    if (name === 'class') element.className = value;
    else if (name.startsWith('on')) element.addEventListener(name.slice(2), value);
    else element.setAttribute(name, value === true ? '' : value);
  }
  for (const kid of kids.flat()) if (kid !== null && kid !== undefined && kid !== false) element.append(kid instanceof Node ? kid : String(kid));
  return element;
}
const PALETTE = [['#FDEBD9', '#8A3505'], ['#E0E9FB', '#1E40AF'], ['#EEE8FB', '#5B34B0'], ['#E3EFEC', '#1F6F68'],
  ['#FBF0D5', '#7A4F00'], ['#E2F1E6', '#1E6B3A'], ['#ECE8DF', '#4A524E'], ['#FBE4EE', '#8E2457']];
const FIXED_COLORS = {'New': 1, 'Inspecting': 2, 'Waiting for material': 4, 'In progress': 3, 'Important': 0, 'Phone numbers': 1,
  'Events': 2, 'Instructions': 3, 'General': 6, 'Bill': 0, 'Cleaning': 3, 'Service': 2, 'Reminder': 1, 'Travel': 1, 'Baba Milan': 2};
function tag(text, colorIndex) {
  const [background, color] = PALETTE[colorIndex ?? FIXED_COLORS[text] ?? (parseInt(hash(String(text)), 36) % PALETTE.length)];
  return h('span', {class: 'tag', style: 'background:' + background + ';color:' + color}, text);
}
function card(open, ...content) {
  // The whole card opens the item; its title is a button so it can be reached with the keyboard.
  const element = h('article', {class: 'card'}, ...content);
  element.addEventListener('click', event => {
    const control = event.target.closest('button,a,input,select,textarea');
    if (control && !control.classList.contains('title-btn')) return;
    open();
  });
  return element;
}
const titleButton = (text, ...more) => h('button', {type: 'button', class: 'title-btn'}, text, ...more);
function chips(container, options, selected, choose) {
  container.replaceChildren(...options.map(option => h('button', {type: 'button', class: 'chip',
    'aria-pressed': String(option === selected), onclick: () => choose(option)}, option)));
}
const ui = {view: localStorage.getItem(VIEW_KEY) || 'notes', mode: savedModes(), panes: {}, freshNotes: new Set(),
  fresh: {works: new Map(), routines: new Map(), schedules: new Map()}};
// Each list (shared and mine, in every tab) keeps its own filter, Pending/Completed choice and "earlier months".
const paneState = (tab, mode) => (ui.panes[tab + '.' + mode] ||= {filter: 'All', list: 'pending', earlier: false});
// Shared or My, for each tab. Older versions kept only the Notes choice.
function savedModes() {
  let modes = {};
  try { modes = JSON.parse(localStorage.getItem(MODE_KEY) || '{}') || {}; } catch { /* start again */ }
  if (!modes.notes && localStorage.getItem(NOTE_MODE_KEY) === 'mine') modes.notes = 'mine';
  return modes;
}
// Each device can hide the My list of any tab (Settings). Nothing is deleted; the tab then shows only the shared list.
const HIDE_MINE_KEY = 'hhnw-hide-mine';
function hiddenMine() {
  try { return new Set(JSON.parse(localStorage.getItem(HIDE_MINE_KEY) || '[]')); } catch { return new Set(); }
}
const mineShown = tab => !hiddenMine().has(tab);
const isMineMode = tab => ui.mode[tab] === 'mine' && mineShown(tab);
function setMode(tab, mode) {
  ui.mode[tab] = mode;
  localStorage.setItem(MODE_KEY, JSON.stringify(ui.mode));
  localStorage.removeItem(NOTE_MODE_KEY);
  render();
}
const setNoteMode = mode => setMode('notes', mode);
// Each tab has two lists: shared and mine. Phones show the one chosen with the Shared / My switch;
// wider screens show both side by side (see the CSS). The lock form sits in the My list while locked.
const paneOf = (tab, mode) => $('view-' + tab).querySelector('[data-pane=' + mode + ']');
const part = (pane, name) => pane.querySelector('[data-part=' + name + ']');
const listIn = (tab, mode = isMineMode(tab) ? 'mine' : 'shared') => part(paneOf(tab, mode), 'list');
const isWide = () => matchMedia('(min-width:760px)').matches;
const tapPlus = () => isWide() ? 'Use Add' : 'Tap +';
function showMode(tab) {
  const view = $('view-' + tab), mine = isMineMode(tab), minePane = paneOf(tab, 'mine');
  view.classList.toggle('no-mine', !mineShown(tab));
  for (const button of view.querySelectorAll('.mode-seg button')) button.setAttribute('aria-pressed', String((button.dataset.mode === 'mine') === mine));
  for (const pane of view.querySelectorAll('.pane')) pane.classList.toggle('active', (pane.dataset.pane === 'mine') === mine);
  view.classList.toggle('mine-mode', mine);
  minePane.querySelector('.mine-bar').hidden = !vault;
  minePane.querySelector('.pane-note').hidden = !vault;
  minePane.querySelector('.pane-body').hidden = !vault;
  minePane.querySelector('.pane-add').hidden = !vault;
  const form = $('lockForm');
  if (!mineShown(tab)) {
    clearLists(minePane);
    if (form.parentElement === minePane) form.hidden = true;
  } else if (!vault) {
    clearLists(minePane);
    if (form.parentElement !== minePane) minePane.querySelector('.pane-body').before(form);
    // A new-password form turns into the open form once this person's items arrive from another phone.
    if (!lockPrepared || (lockIsNew && !lockChosenNew && knownLocks().size)) prepareLock();
    form.hidden = false;
  } else if (form.parentElement === minePane) form.hidden = true;
}
const emptyMine = text => stillOpening ? h('p', {class: 'empty'}, 'Opening…') : h('p', {class: 'empty'}, text);
const listOf = name => book?.lists[name] ?? LISTS.find(([title]) => title === name)?.[1] ?? [];
const matches = (record, query, fields) => !query || fields.some(field => String(record[field] ?? '').toLowerCase().includes(query));

function seenNotes() {
  try { return new Set(JSON.parse(localStorage.getItem(SEEN_KEY) || 'null') || []); } catch { return new Set(); }
}
function unseenNotes() {
  if (!book || localStorage.getItem(SEEN_KEY) === null) return [];
  const seen = seenNotes(), today = todayIso();
  return book.data.Notes.filter(note => !seen.has(note.key) && note.by !== myName() && !(isIso(note.expires) && note.expires < today));
}
function markNotesSeen() {
  if (!book) return;
  localStorage.setItem(SEEN_KEY, JSON.stringify(book.data.Notes.map(note => note.key)));
}

// What others did in Works, Routines and Schedules since this phone last showed that tab,
// read from the History sheet (each row there has the change's ID and who made it).
const ACTIVITY_KEY = 'hhnw-seen-activity';
const ACTIVITY_SHEETS = {works: ['Works', 'Completed'], routines: ['Routines'], schedules: ['Schedules']};
function seenActivity() {
  try { return JSON.parse(localStorage.getItem(ACTIVITY_KEY) || 'null'); } catch { return null; }
}
const activityRows = tab => (book?.data.History || []).filter(row => ACTIVITY_SHEETS[tab].includes(row.sheet) && row.change);
// Item ID -> {label: 'Added', 'Updated', 'Completed' or 'Done', who}, for items that are still there.
function activity(tab) {
  const seen = seenActivity();
  const found = new Map();
  if (!book || !seen) return found;
  const done = new Set(seen[tab] || []), me = myName();
  for (const row of activityRows(tab)) {
    if (done.has(row.change) || (me && same(row.who, me)) || !row.id || /^Deleted/.test(row.action)) continue;
    const label = /^Added/.test(row.action) ? 'Added' : row.action === 'Completed' ? 'Completed' : row.action === 'Marked done' ? 'Done' : 'Updated';
    if (found.get(row.id)?.label !== 'Added') found.set(row.id, {label, who: row.who});
  }
  const ids = new Set(ACTIVITY_SHEETS[tab].flatMap(sheet => book.data[sheet].map(record => record.id)));
  for (const id of [...found.keys()]) if (!ids.has(id)) found.delete(id);
  return found;
}
function markActivitySeen(tab) {
  if (!book) return;
  const seen = seenActivity() || {};
  for (const name of tab ? [tab] : Object.keys(ACTIVITY_SHEETS)) seen[name] = activityRows(name).map(row => row.change);
  localStorage.setItem(ACTIVITY_KEY, JSON.stringify(seen));
}
const freshTag = (tab, id) => {
  const fresh = ui.fresh[tab]?.get(id);
  return fresh ? h('span', {class: 'new'}, fresh.label + (fresh.who ? ' by ' + fresh.who : '')) : null;
};

function renderNotes() {
  showMode('notes');
  drawNotes(paneOf('notes', 'shared'), paneState('notes', 'shared'));
  if (vault && mineShown('notes')) renderMyNotes(paneOf('notes', 'mine'));
}
// When each shared note was last added or changed, and by whom, from the History sheet
// (one row per change, oldest first, time as YYYY-MM-DD HH:MM on the device that saved it).
function noteTimes() {
  const times = new Map();
  for (const row of book.data.History) {
    if (row.sheet === 'Notes' && row.id && /^(Added|Edited)/.test(row.action) && /^\d{4}-\d{2}-\d{2} \d{2}:\d{2}/.test(String(row.when ?? ''))) {
      times.set(row.id, {when: String(row.when), who: row.who});
    }
  }
  return times;
}
const lastUpdated = (time, writer) => time ? 'Last updated ' + showStamp(time.when) + (time.who && String(time.who).trim().toLowerCase() !== String(writer ?? '').trim().toLowerCase() ? ' by ' + time.who : '') : '';
const showStamp = when => showDate(when.slice(0, 10)) + ', ' + showTime(when.slice(11, 16));
const localStamp = iso => { const date = new Date(iso); return Number.isNaN(date.getTime()) ? '' : stamp(iso); };
function drawNotes(pane, st) {
  const today = todayIso(), times = noteTimes();
  const query = part(pane, 'search').value.trim().toLowerCase();
  const categories = [...new Set([...listOf('Note categories'), ...book.data.Notes.map(note => note.category).filter(Boolean)])];
  const options = ['All', ...categories, 'Hidden'];
  if (!options.includes(st.filter)) st.filter = 'All';
  chips(part(pane, 'chips'), options, st.filter, option => { st.filter = option; renderNotes(); });
  const hidden = note => isIso(note.expires) && note.expires < today;
  const notes = book.data.Notes.filter(note => (st.filter === 'Hidden' ? hidden(note) : !hidden(note) &&
    (st.filter === 'All' || note.category === st.filter)) && matches(note, query, ['title', 'details', 'category', 'by']))
    .sort((a, b) => (b.pinned === 'Yes') - (a.pinned === 'Yes') || String(b.date || '').localeCompare(String(a.date || '')) ||
      idNumber(b.id, 'N') - idNumber(a.id, 'N'));
  const list = part(pane, 'list');
  if (!notes.length) {
    list.replaceChildren(h('p', {class: 'empty'}, query ? 'No notes match your search.' :
      st.filter === 'Hidden' ? 'Notes past their “Hide after” date show here.' : 'No notes yet. ' + tapPlus() + ' to write one.'));
    return;
  }
  const noteCard = note => card(() => openNote(note),
    h('div', {class: 'row'}, note.category ? tag(note.category) : null, ui.freshNotes.has(note.key) ? h('span', {class: 'new'}, 'New') : null,
      note.pinned === 'Yes' ? h('span', {class: 'end'}, icon('pin', 18, 'Pinned')) : null),
    titleButton(note.title || '(No title)', note.by ? h('span', {class: 'by'}, ' (' + note.by + ')') : null),
    h('p', {class: 'meta'}, [showDate(note.date), lastUpdated(times.get(note.id), note.by), hidden(note) ? 'hidden after ' + showDate(note.expires) : '']
      .filter(Boolean).join(' · ')),
    note.details ? h('p', {class: 'body note-text'}, note.details) : null);
  const pinned = notes.filter(note => note.pinned === 'Yes');
  const rest = notes.filter(note => note.pinned !== 'Yes');
  // replaceChildren writes null as the text "null", so leave empty sections out.
  list.replaceChildren(...[
    pinned.length ? h('h2', {class: 'sec'}, 'Pinned') : null,
    pinned.length ? h('div', {class: 'list'}, pinned.map(noteCard)) : null,
    pinned.length && rest.length ? h('h2', {class: 'sec'}, 'Recent') : null,
    rest.length ? h('div', {class: 'list'}, rest.map(noteCard)) : null].filter(Boolean));
}

let lockPrepared = false, lockIsNew = false;
let lockChosenNew = false;
function prepareLock(startNew) {
  lockPrepared = true;
  lockChosenNew = startNew === true;
  lockIsNew = startNew ?? knownLocks().size === 0;
  $('lockH').textContent = lockIsNew ? 'Set a password for your personal items' : 'Your personal items are locked';
  $('lockRepeatBox').hidden = !lockIsNew;
  $('lockWarning').hidden = !lockIsNew;
  $('lockStartNew').hidden = true;
  $('lockSubmit').textContent = lockIsNew ? 'Start' : 'Open';
  $('lockPassword').setAttribute('autocomplete', lockIsNew ? 'new-password' : 'current-password');
  $('lockError').textContent = '';
  $('lockRepeat').value = '';
}
// A personal note: t title, d details, p pinned, g category, x hide after (YYYY-MM-DD), c/u created/changed.
function renderMyNotes(pane) {
  const st = paneState('notes', 'mine'), today = todayIso();
  const query = part(pane, 'search').value.trim().toLowerCase();
  const notes = myItems('note').map(({row, item}) => ({row, note: item}));
  const hidden = note => isIso(note.x) && note.x < today;
  const categories = [...new Set([...listOf('Note categories'), ...notes.map(({note}) => note.g).filter(Boolean)])];
  const options = ['All', ...categories, 'Hidden'];
  if (!options.includes(st.filter)) st.filter = 'All';
  part(pane, 'chips').hidden = false;
  chips(part(pane, 'chips'), options, st.filter, option => { st.filter = option; renderNotes(); });
  const shown = notes.filter(({note}) => note.broken || ((st.filter === 'Hidden' ? hidden(note) : !hidden(note) && (st.filter === 'All' || note.g === st.filter)) &&
    (!query || [note.t, note.d, note.g].some(text => String(text || '').toLowerCase().includes(query)))))
    .sort((a, b) => Boolean(b.note.p) - Boolean(a.note.p) || String(b.note.u || '').localeCompare(String(a.note.u || '')));
  const list = part(pane, 'list');
  if (!shown.length) {
    const why = query ? 'None of your notes match your search.' : st.filter === 'Hidden' ? 'Notes past their “Hide after” date show here.' :
      !notes.length ? '' : st.filter === 'All' ? 'Your notes are past their “Hide after” date. Tap Hidden to see them.' : 'None of your notes are in this category.';
    list.replaceChildren(why ? h('p', {class: 'empty'}, why) : emptyMine('No personal notes yet. ' + tapPlus() + ' to write one. Only you can read them.'));
    return;
  }
  const mineCard = ({row, note}) => note.broken
    ? h('article', {class: 'card'}, h('p', {class: 'body'}, 'This note cannot be opened. It was changed outside the app.'))
    : card(() => openMine(row, note),
      note.g || note.p ? h('div', {class: 'row'}, note.g ? tag(note.g) : null, note.p ? h('span', {class: 'end'}, icon('pin', 18, 'Pinned')) : null) : null,
      titleButton(note.t || '(No title)'),
      h('p', {class: 'meta'}, [localStamp(note.u) ? 'Last updated ' + showStamp(localStamp(note.u)) : '', hidden(note) ? 'hidden after ' + showDate(note.x) :
        isIso(note.x) ? 'hides after ' + showDate(note.x) : ''].filter(Boolean).join(' · ')),
      note.d ? h('p', {class: 'body note-text'}, note.d) : null);
  const pinned = shown.filter(item => item.note.p), rest = shown.filter(item => !item.note.p);
  list.replaceChildren(...[
    pinned.length ? h('h2', {class: 'sec'}, 'Pinned') : null,
    pinned.length ? h('div', {class: 'list'}, pinned.map(mineCard)) : null,
    pinned.length && rest.length ? h('h2', {class: 'sec'}, 'Recent') : null,
    rest.length ? h('div', {class: 'list'}, rest.map(mineCard)) : null].filter(Boolean));
}

const priorityRank = record => ({Urgent: 0, Normal: 1, Later: 2})[record.priority] ?? 1;
const lastLine = text => String(text || '').trim().split('\n').filter(Boolean).pop() || '';
function workCard(work) {
  const today = todayIso();
  const overdue = isIso(work.due) && work.due < today;
  return card(() => openWork(work),
    h('div', {class: 'row'}, work.id ? h('span', {class: 'id'}, work.id) : null, freshTag('works', work.id),
      work.priority === 'Urgent' ? h('span', {class: 'tag solid'}, 'Urgent') : work.priority === 'Later' ? tag('Later', 6) : null,
      work.status ? h('span', {class: 'end'}, tag(work.status)) : null),
    titleButton(work.description || '(No description)'),
    h('p', {class: 'meta'}, [work.type, work.location].filter(Boolean).join(' · '),
      work.due ? (overdue ? h('span', {class: 'red'}, '· Overdue since ' + showDate(work.due)) : '· Due ' + showDate(work.due)) : null,
      STEPS[work.repeats] ? h('span', {class: 'meta'}, '·', icon('repeat', 14), work.repeats) : null),
    lastLine(work.updates) ? h('p', {class: 'upd'}, lastLine(work.updates)) : null,
    h('div', {class: 'act'}, h('p', {class: 'meta'}, work.assignedTo ? 'Assigned: ' + work.assignedTo + (work.phone ? ' · ' + work.phone : '') : work.mine ? '' : 'Not assigned yet'),
      h('button', {type: 'button', class: 'btn out', onclick: () => openComplete(work)}, icon('check', 16), 'Complete')));
}
function myWorks() {
  const works = myRecords('work');
  return {pending: works.filter(work => !work.completedOn), completed: works.filter(work => work.completedOn)};
}
function renderWorks() {
  showMode('works');
  drawWorks(paneOf('works', 'shared'), false);
  if (vault && mineShown('works')) drawWorks(paneOf('works', 'mine'), true);
}
function drawWorks(pane, mine) {
  const st = paneState('works', mine ? 'mine' : 'shared');
  const query = part(pane, 'search').value.trim().toLowerCase();
  const fields = ['id', 'description', 'type', 'location', 'status', 'assignedTo', 'updates', 'finalRemark', 'doneBy'];
  const personal = mine ? myWorks() : null;
  const pendingWorks = mine ? personal.pending : book.data.Works, completed = mine ? personal.completed : book.data.Completed;
  const pendingButton = part(pane, 'seg').querySelector('[data-list=pending]'), completedButton = part(pane, 'seg').querySelector('[data-list=completed]');
  pendingButton.textContent = 'Pending · ' + pendingWorks.length;
  completedButton.textContent = 'Completed · ' + completed.length;
  pendingButton.setAttribute('aria-pressed', String(st.list === 'pending'));
  completedButton.setAttribute('aria-pressed', String(st.list === 'completed'));
  const list = part(pane, 'list');
  if (st.list === 'pending') {
    const today = todayIso();
    const types = [...new Set(pendingWorks.map(work => work.type).filter(Boolean))];
    const options = ['All', 'Urgent', 'Overdue', ...types];
    if (!options.includes(st.filter)) st.filter = 'All';
    part(pane, 'chips').hidden = false;
    chips(part(pane, 'chips'), options, st.filter, option => { st.filter = option; renderWorks(); });
    const works = pendingWorks.filter(work => matches(work, query, fields) && (st.filter === 'All' ||
      (st.filter === 'Urgent' && work.priority === 'Urgent') || (st.filter === 'Overdue' && isIso(work.due) && work.due < today) ||
      work.type === st.filter))
      .sort((a, b) => priorityRank(a) - priorityRank(b) || (isIso(a.due) && a.due < today ? 0 : 1) - (isIso(b.due) && b.due < today ? 0 : 1) ||
        (isIso(a.due) ? a.due : '9999').localeCompare(isIso(b.due) ? b.due : '9999') || idNumber(a.id, 'W') - idNumber(b.id, 'W'));
    list.replaceChildren(works.length ? h('div', {class: 'list'}, works.map(workCard)) : query || st.filter !== 'All' ?
      h('p', {class: 'empty'}, 'No pending works match.') : mine ? emptyMine('No personal works pending. ' + tapPlus() + ' to add one. Only you can see them.') :
      h('p', {class: 'empty'}, 'No pending works. ' + tapPlus() + ' to add one.'));
    return;
  }
  part(pane, 'chips').hidden = true;
  const done = completed.filter(work => matches(work, query, fields))
    .sort((a, b) => String(b.completedOn || '').localeCompare(String(a.completedOn || '')) || idNumber(b.id, 'W') - idNumber(a.id, 'W'));
  if (!done.length) { list.replaceChildren(h('p', {class: 'empty'}, query ? 'No completed works match.' : 'Completed works show here.')); return; }
  const groups = new Map();
  for (const work of done) {
    const key = isIso(work.completedOn) ? monthKey(work.completedOn) : 'other';
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(work);
  }
  list.replaceChildren(...[...groups].flatMap(([key, works]) => {
    const total = works.reduce((sum, work) => sum + (typeof work.actualCost === 'number' ? work.actualCost : 0), 0);
    return [h('h2', {class: 'month-head'}, key === 'other' ? 'Date not given' : monthName(key),
      h('span', {}, works.length + ' completed' + (total ? ' · spent ' + money(total) : ''))),
    h('div', {class: 'list'}, works.map(work => h('article', {class: 'card'},
      h('div', {class: 'row'}, work.id ? h('span', {class: 'id'}, work.id) : null, freshTag('works', work.id), h('span', {class: 'end'}, tag('Completed ' + showDate(work.completedOn), 5))),
      h('h3', {class: 'title-btn'}, work.description || '(No description)'),
      h('p', {class: 'meta'}, [work.type, work.location, work.doneBy ? 'Done by ' + work.doneBy : '', money(work.actualCost)].filter(Boolean).join(' · ')),
      work.finalRemark ? h('p', {class: 'upd'}, work.finalRemark) : null,
      h('div', {class: 'act'}, h('span'), h('button', {type: 'button', class: 'btn', onclick: () => reopenWork(work)}, 'Reopen')))))];
  }));
}

function routineState(routine, today) {
  if (routine.active === 'No') return 'paused';
  if (!isIso(routine.nextDue)) return 'later';
  if (routine.nextDue < today) return 'overdue';
  const remind = typeof routine.remind === 'number' ? routine.remind : 3;
  return daysBetween(today, routine.nextDue) <= remind ? 'soon' : 'later';
}
function dueText(routine, today) {
  if (!isIso(routine.nextDue)) return routine.nextDue ? 'Due ' + routine.nextDue : 'No due date';
  const days = daysBetween(today, routine.nextDue);
  if (days < 0) return 'Was due ' + showDate(routine.nextDue, {weekday: true});
  if (days === 0) return 'Due today';
  if (days === 1) return 'Due tomorrow';
  return 'Due ' + showDate(routine.nextDue, {weekday: true}) + (days <= 14 ? ' · in ' + days + ' days' : '');
}
// Shared routines due, and my own while they are open.
function routinesDue() {
  if (!book) return 0;
  const today = todayIso();
  return [...book.data.Routines, ...(mineShown('routines') ? myRecords('routine') : [])].filter(routine => ['overdue', 'soon'].includes(routineState(routine, today))).length;
}
// A personal routine keeps its own done log inside its lock.
const ROUTINE_LOG_LIMIT = 36;
function renderRoutines() {
  showMode('routines');
  drawRoutines(paneOf('routines', 'shared'), false);
  if (vault && mineShown('routines')) drawRoutines(paneOf('routines', 'mine'), true);
}
function drawRoutines(pane, mine) {
  const st = paneState('routines', mine ? 'mine' : 'shared');
  const today = todayIso(), month = monthKey(today);
  const routines = mine ? myRecords('routine') : book.data.Routines;
  const log = mine ? routines.flatMap(routine => (routine.log || []).map(entry => ({...entry, task: routine.task, type: routine.type}))) : book.data['Routine log'];
  const typeOf = entry => entry.type ?? routines.find(routine => routine.id === entry.routineId)?.type;
  const types = [...new Set([...listOf('Routine types'), ...routines.map(routine => routine.type).filter(Boolean)])];
  const options = ['All', ...types];
  if (!options.includes(st.filter)) st.filter = 'All';
  chips(part(pane, 'chips'), options, st.filter, option => { st.filter = option; renderRoutines(); });
  const shown = routines.filter(routine => st.filter === 'All' || routine.type === st.filter);
  const doneThisMonth = log.filter(entry => isIso(entry.date) && monthKey(entry.date) === month &&
    (st.filter === 'All' || typeOf(entry) === st.filter))
    .sort((a, b) => b.date.localeCompare(a.date));
  const groups = {overdue: [], soon: [], later: [], paused: []};
  for (const routine of shown) groups[routineState(routine, today)].push(routine);
  for (const list of Object.values(groups)) list.sort((a, b) => String(a.nextDue || '9999').localeCompare(String(b.nextDue || '9999')));
  const toDo = groups.overdue.length + groups.soon.length;
  const share = doneThisMonth.length + toDo ? Math.round(100 * doneThisMonth.length / (doneThisMonth.length + toDo)) : 0;
  part(pane, 'summary').replaceChildren(h('p', {}, monthName(month) + ' · ', h('b', {}, doneThisMonth.length + ' done'), ' · ', h('b', {}, toDo + ' to do')),
    h('div', {class: 'bar', 'aria-hidden': 'true'}, h('i', {style: 'width:' + share + '%'})));
  const routineCard = routine => {
    const state = routineState(routine, today);
    return card(() => openRoutine(routine),
      h('div', {class: 'row'}, routine.type ? tag(routine.type) : null, freshTag('routines', routine.id),
        h('span', {class: 'due end' + (state === 'overdue' ? ' red' : '')}, state === 'paused' ? 'Paused' : dueText(routine, today))),
      titleButton(routine.task || '(No task)'),
      h('p', {class: 'meta'}, icon('repeat', 14), [routine.repeats, routine.assignedTo].filter(Boolean).join(' · ') || 'Repeats not set'),
      state === 'soon' || state === 'overdue' ? h('p', {class: 'meta'}, icon('bell', 14), 'Reminder ' +
        (typeof routine.remind === 'number' ? routine.remind : 3) + ' days before' + (routine.lastDone ? ' · last done ' + showDate(routine.lastDone) : '')) : null,
      routine.notes ? h('p', {class: 'body'}, routine.notes) : null,
      state === 'paused' ? null : h('div', {class: 'act'}, h('span'),
        h('button', {type: 'button', class: 'btn out', onclick: () => openDone(routine)}, icon('check', 16), routine.type === 'Bill' ? 'Mark paid' : 'Mark done')));
  };
  const section = (title, items, red) => items.length ? [h('h2', {class: 'sec' + (red ? ' red' : '')}, title), h('div', {class: 'list'}, items.map(routineCard))] : [];
  const content = [...section('Overdue', groups.overdue, true), ...section('Due soon', groups.soon), ...section('Coming up', groups.later),
    ...section('Paused', groups.paused)];
  if (doneThisMonth.length) {
    content.push(h('h2', {class: 'sec'}, 'Done this month'), h('div', {class: 'list'}, doneThisMonth.map(entry => h('div', {class: 'done-row'},
      h('span', {style: 'color:#1E6B3A;display:flex'}, icon('done', 22, 'Done')),
      h('div', {}, h('p', {}, entry.task || entry.routineId), h('p', {}, ['Done ' + showDate(entry.date), entry.by ? 'by ' + entry.by : '', money(entry.amount)]
        .filter(Boolean).join(' · ')))))));
  }
  part(pane, 'list').replaceChildren(...(content.length ? content : [st.filter !== 'All' ? h('p', {class: 'empty'}, 'No routines of this type.') :
    mine ? emptyMine('No personal routines yet. ' + tapPlus() + ' to add your own bills or reminders that repeat. Only you can see them.') :
    h('p', {class: 'empty'}, 'No routines yet. ' + tapPlus() + ' to add bills, cleaning or reminders that repeat.')]));
}

const scheduleEnd = entry => isIso(entry.end) && entry.end > entry.start ? entry.end : entry.start;
function renderSchedules() {
  showMode('schedules');
  drawSchedules(paneOf('schedules', 'shared'), false);
  if (vault && mineShown('schedules')) drawSchedules(paneOf('schedules', 'mine'), true);
}
function drawSchedules(pane, mine) {
  const st = paneState('schedules', mine ? 'mine' : 'shared');
  const today = todayIso(), thisMonth = monthKey(today);
  const all = mine ? myRecords('schedule') : book.data.Schedules;
  const entries = all.filter(entry => isIso(entry.start)).sort((a, b) => a.start.localeCompare(b.start) ||
    String(a.time || '').localeCompare(String(b.time || '')));
  const undated = all.filter(entry => !isIso(entry.start));
  const todays = entries.filter(entry => entry.start <= today && scheduleEnd(entry) >= today && entry.status !== 'Cancelled');
  part(pane, 'today').replaceChildren(h('b', {}, 'Today, ' + showDate(today, {weekday: true}) + ': '),
    todays.length ? todays.map(entry => entry.title).join(', ') : 'nothing scheduled.');
  const earlier = entries.filter(entry => monthKey(entry.start) < thisMonth && scheduleEnd(entry) < today);
  part(pane, 'earlier').hidden = !earlier.length;
  part(pane, 'earlier').textContent = st.earlier ? 'Hide earlier months' : 'Show earlier months (' + earlier.length + ')';
  const shown = entries.filter(entry => st.earlier || !earlier.includes(entry));
  const groups = new Map();
  for (const entry of shown) {
    const key = monthKey(entry.start);
    if (!groups.has(key)) groups.set(key, []);
    groups.get(key).push(entry);
  }
  const scheduleCard = entry => {
    const past = scheduleEnd(entry) < today;
    const days = daysBetween(today, entry.start);
    const date = new Date(utc(entry.start));
    const countdown = past ? null : days <= 0 ? 'Today' : days === 1 ? 'Tomorrow' : days <= 60 ? 'In ' + days + ' days' : null;
    const element = card(() => openSchedule(entry),
      h('div', {class: 'dateblock', 'aria-hidden': 'true'}, h('b', {}, date.getUTCDate()), h('span', {}, DAYS[date.getUTCDay()])),
      h('div', {class: 'grow'},
        h('div', {class: 'row'}, entry.type ? tag(entry.type) : null, freshTag('schedules', entry.id),
          entry.status === 'To be confirmed' ? tag('To be confirmed', 0) : entry.status === 'Cancelled' ? tag('Cancelled', 6) : null,
          past ? tag('Past', 6) : null, countdown ? h('span', {class: 'due end'}, countdown) : null),
        titleButton(entry.title || '(No title)'),
        entry.time || scheduleEnd(entry) !== entry.start ? h('div', {class: 'legs'},
          h('p', {}, h('b', {}, 'Starts '), showDate(entry.start, {weekday: true}) + (entry.time ? ', ' + showTime(entry.time) : '')),
          scheduleEnd(entry) !== entry.start ? h('p', {}, h('b', {}, entry.type === 'Travel' ? 'Arrives ' : 'Until '), showDate(entry.end, {weekday: true})) : null) : null,
        entry.people || entry.place ? h('p', {class: 'meta'}, [entry.people, entry.place].filter(Boolean).join(' · ')) : null,
        entry.details ? h('p', {class: 'body'}, entry.details) : null,
        past || entry.status === 'Cancelled' ? null : h('div', {}, h('button', {type: 'button', class: 'btn small', onclick: () => scheduleCalendar(entry)},
          icon('calendar', 16), 'Add to my calendar'))));
    element.classList.add('sched');
    if (past) element.classList.add('past');
    return element;
  };
  const content = [...groups].flatMap(([key, items]) => [h('h2', {class: 'month-head'}, monthName(key)), h('div', {class: 'list'}, items.map(scheduleCard))]);
  if (undated.length) content.push(h('h2', {class: 'month-head'}, 'Date not clear'), h('div', {class: 'list'}, undated.map(entry =>
    card(() => openSchedule(entry), titleButton(entry.title || '(No title)'), h('p', {class: 'meta'}, 'Date in Excel: ' + (entry.start || 'empty'))))));
  part(pane, 'list').replaceChildren(...(content.length ? content : [mine ? emptyMine('No personal schedules yet. ' + tapPlus() + ' to add one. Only you can see them.') :
    h('p', {class: 'empty'}, 'No programs or events yet. ' + tapPlus() + ' to add one.')]));
}

// Orange: new or changed by others since you last looked. Grey: works pending, routines due.
function renderBadges() {
  const fresh = {notes: unseenNotes().length, works: activity('works').size, routines: activity('routines').size, schedules: activity('schedules').size};
  const other = {works: book ? book.data.Works.length + (mineShown('works') ? myWorks().pending.length : 0) : 0, routines: routinesDue()};
  for (const button of document.querySelectorAll('[data-tab]')) {
    const tab = button.dataset.tab;
    button.setAttribute('aria-current', tab === ui.view ? 'page' : 'false');
    const pill = button.querySelector('.pill');
    pill.querySelector('.count')?.remove();
    if (fresh[tab]) pill.append(h('span', {class: 'count', 'aria-label': fresh[tab] + (tab === 'notes' ? ' new' : ' new or changed')}, fresh[tab]));
    else if (other[tab]) pill.append(h('span', {class: 'count calm', 'aria-label': other[tab] + (tab === 'routines' ? ' due' : ' pending')}, other[tab]));
  }
}
function render() {
  const ready = Boolean(book);
  if (ready && $('listDialog').open) renderListEditor();
  if ($('settingsDialog').open) renderListButtons();
  $('welcome').hidden = ready;
  $('tabs').hidden = !ready;
  $('fab').hidden = !ready;
  for (const view of document.querySelectorAll('.view')) view.hidden = !ready || view.id !== 'view-' + ui.view;
  if (!ready) return;
  if (localStorage.getItem(SEEN_KEY) === null) markNotesSeen();
  if (seenActivity() === null) markActivitySeen();
  ({notes: renderNotes, works: renderWorks, routines: renderRoutines, schedules: renderSchedules})[ui.view]();
  const mineView = isMineMode(ui.view);
  $('fab').setAttribute('aria-label', (mineView ? {notes: 'Add a personal note', works: 'Add a personal work', routines: 'Add a personal routine', schedules: 'Add a personal schedule'}
    : {notes: 'Add a note', works: 'Add a work', routines: 'Add a routine', schedules: 'Add a schedule'})[ui.view]);
  $('fab').hidden = mineView && !vault;
  $('fab').title = $('fab').getAttribute('aria-label');
  renderBadges();
  showLockToggle();
  const people = new Set([...listOf('People'), myName(), ...book.data.Works.map(work => work.assignedTo),
    ...book.data.Completed.map(work => work.doneBy)].filter(Boolean));
  $('people').replaceChildren(...[...people].sort().map(name => h('option', {value: name})));
}
let seenTimer = 0;
// What is new stays marked on the cards while the tab is open; the tab's count clears after a few seconds.
function markFresh(view) {
  if (view === 'notes') ui.freshNotes = new Set(unseenNotes().map(note => note.key));
  else ui.fresh[view] = activity(view);
  clearTimeout(seenTimer);
  seenTimer = setTimeout(() => {
    if (ui.view !== view) return;
    if (view === 'notes') markNotesSeen(); else markActivitySeen(view);
    renderBadges();
  }, 4000);
}
function showView(view) {
  if (ui.view !== view) {
    if (ui.view === 'notes') { markNotesSeen(); ui.freshNotes = new Set(); }
    else if (ACTIVITY_SHEETS[ui.view]) { markActivitySeen(ui.view); ui.fresh[ui.view] = new Map(); }
  }
  ui.view = view;
  localStorage.setItem(VIEW_KEY, view);
  markFresh(view);
  render();
  scrollTo({top: 0});
}

// ---------------------------------------------------------------------------
// Forms
// ---------------------------------------------------------------------------
function fillSelect(select, options, value) {
  const all = [...options];
  if (value && !all.includes(value)) all.push(value);
  select.replaceChildren(...all.map(option => h('option', {value: option}, option)));
  select.value = value || all[0] || '';
}
const numberValue = input => input.value.trim() === '' ? '' : Number(input.value);
const textValue = input => input.value.trim();
function needName() {
  if (myName()) return false;
  openSettings(true);
  return true;
}
function openDialog(dialog) {
  dialog.querySelector('.error').textContent = '';
  dialog.showModal();
  dialog.querySelector('h2').focus();
}
function differences(record, values) {
  const set = {}, before = {};
  for (const [field, value] of Object.entries(values)) {
    if (!same(record[field], value)) { set[field] = value; before[field] = record[field] ?? ''; }
  }
  return Object.keys(set).length ? {set, before} : null;
}
function saveRecord(dialog, sheet, editing, values, label) {
  if (editing) {
    const diff = differences(editing, values);
    if (diff && !userChange({type: 'edit', sheet, key: editing.key, ...diff, label: 'Edit of “' + label + '”'})) return false;
  } else if (!userChange({type: 'add', sheet, record: {key: newKey(), ...values}, label: 'New ' + sheet.toLowerCase().replace(/s$/, '') + ' “' + label + '”'})) return false;
  dialog.close();
  return true;
}
function deleteRecord(dialog, sheet, record, label) {
  if (!confirm('Delete “' + label + '”? It is removed from the Excel file for everyone. The History sheet keeps a copy of its details.')) return;
  if (userChange({type: 'delete', sheet, key: record.key, label: 'Deleting “' + label + '”'})) dialog.close();
}

let editingNote = null;
function openNote(note = null) {
  if (needName()) return;
  editingNote = note;
  $('noteH').textContent = note ? 'Note ' + (note.id || '') : 'New note';
  $('nTitle').value = note?.title ?? '';
  $('nDetails').value = note?.details ?? '';
  fillSelect($('nCategory'), listOf('Note categories'), note?.category ?? (!['All', 'Hidden'].includes(paneState('notes', 'shared').filter) ? paneState('notes', 'shared').filter : ''));
  $('nDate').value = isIso(note?.date) ? note.date : note ? '' : todayIso();
  $('nBy').value = note ? note.by ?? '' : myName();
  $('nExpires').value = isIso(note?.expires) ? note.expires : '';
  $('nPinned').checked = note?.pinned === 'Yes';
  $('noteDelete').hidden = !note;
  openDialog($('noteDialog'));
}
// Checked before every form's own save: a date box that holds something other than a real date
// (some phones leave 0001-01-01 after a date is cleared) stops the save and says which box.
document.addEventListener('submit', event => {
  const form = event.target;
  const bad = [...form.querySelectorAll('input[type=date]')].find(input => !input.closest('[hidden]') && input.value && !isIso(input.value));
  if (!bad) return;
  event.preventDefault();
  event.stopPropagation();
  const name = bad.closest('label')?.firstChild?.textContent?.trim() || 'date';
  const error = form.querySelector('.error');
  if (error) error.textContent = 'The “' + name + '” is not a real date. Pick the date again, or clear it.';
  bad.focus();
}, true);
$('noteForm').addEventListener('submit', event => {
  event.preventDefault();
  const values = {title: textValue($('nTitle')), details: $('nDetails').value.trim(), category: $('nCategory').value,
    date: $('nDate').value, by: textValue($('nBy')),
    expires: $('nExpires').value, pinned: $('nPinned').checked ? 'Yes' : ''};
  if (!values.title && !values.details) { $('noteError').textContent = 'Write a title or some details.'; return; }
  if (editingNote && !isIso(editingNote.date) && !$('nDate').value) values.date = editingNote.date ?? '';
  if (editingNote && !isIso(editingNote.expires) && !$('nExpires').value) values.expires = editingNote.expires ?? '';
  saveRecord($('noteDialog'), 'Notes', editingNote, values, values.title || values.details.slice(0, 40));
});
$('noteDelete').onclick = () => deleteRecord($('noteDialog'), 'Notes', editingNote, editingNote.title || 'this note');

let editingMine = null;
function openMine(row = null, note = null) {
  if (!vault) return;
  editingMine = row ? {row, note} : null;
  $('mineH').textContent = row ? 'My note' : 'New personal note';
  $('mTitle').value = note?.t ?? '';
  $('mDetails').value = note?.d ?? '';
  $('mPinned').checked = Boolean(note?.p);
  // Personal notes may have no category (notes made before categories were added have none).
  const filter = paneState('notes', 'mine').filter;
  fillSelect($('mCategory'), listOf('Note categories'), note ? note.g : !['All', 'Hidden'].includes(filter) ? filter : '');
  $('mCategory').prepend(h('option', {value: ''}, 'No category'));
  $('mCategory').value = note ? note.g || '' : !['All', 'Hidden'].includes(filter) ? filter : '';
  $('mExpires').value = isIso(note?.x) ? note.x : '';
  $('mineDelete').hidden = !row;
  openDialog($('mineDialog'));
}
$('mineForm').addEventListener('submit', async event => {
  event.preventDefault();
  const error = $('mineError');
  const title = textValue($('mTitle')), details = $('mDetails').value.trim(), pinned = $('mPinned').checked;
  const category = $('mCategory').value, hideAfter = $('mExpires').value;
  if (!title && !details) { error.textContent = 'Write a title or some details.'; return; }
  const old = editingMine;
  if (old && old.note.t === title && old.note.d === details && Boolean(old.note.p) === pinned &&
    (old.note.g || '') === category && (old.note.x || '') === hideAfter) { $('mineDialog').close(); return; }
  const saved = await saveMine('note', old && {row: old.row, item: old.note}, {t: title, d: details, p: pinned, g: category, x: hideAfter});
  if (typeof saved === 'string') error.textContent = saved;
  else if (saved) $('mineDialog').close();
});
$('mineDelete').onclick = () => {
  if (editingMine) deleteMine($('mineDialog'), {row: editingMine.row, item: editingMine.note}, 'note');
};
$('mineDialog').addEventListener('close', () => { editingMine = null; $('mTitle').value = ''; $('mDetails').value = ''; });
$('lockForm').addEventListener('submit', async event => {
  event.preventDefault();
  const error = $('lockError');
  const password = $('lockPassword').value;
  error.textContent = '';
  if (!password) { error.textContent = 'Type your password.'; return; }
  if (lockIsNew && password.length < 6) { error.textContent = 'Use at least 6 letters or numbers.'; return; }
  if (lockIsNew && password !== $('lockRepeat').value) { error.textContent = 'The two passwords are not the same.'; return; }
  const button = $('lockSubmit'), label = button.textContent;
  button.disabled = true;
  button.textContent = 'Opening…';
  try {
    if (lockIsNew) await startNotes(password);
    else if (!await unlockNotes(password)) {
      error.textContent = 'Nothing opens with this password. Check it and try again. ' +
        'If you have never made personal items, tap “Start new personal items”.';
      $('lockStartNew').hidden = false;
      return;
    }
    $('lockPassword').value = '';
    $('lockRepeat').value = '';
    render();
  } catch (problem) {
    error.textContent = 'Could not open your personal items. ' + problem.message;
  } finally {
    button.disabled = false;
    button.textContent = label;
  }
});
$('lockStartNew').onclick = () => { prepareLock(true); $('lockRepeat').focus(); };
// Personal items lock themselves at midnight.
document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'visible') lockIfLate(); });
setInterval(lockIfLate, 60000);

let editingWork = null, workMine = false;
// Which open form is changing a personal item (closed when the items are locked).
const editingMineItem = dialog => ({mineDialog: true, workDialog: workMine, completeDialog: Boolean(completing?.mine),
  routineDialog: routineMine, doneDialog: Boolean(doing?.mine), scheduleDialog: scheduleMine})[dialog.id] || false;
function openWork(work = null, mine = work ? Boolean(work.mine) : isMineMode('works')) {
  if (needName()) return;
  if (mine && !vault) return;
  editingWork = work;
  workMine = mine;
  $('wMine').hidden = !mine;
  $('workH').textContent = mine ? (work ? 'My work' : 'Add a personal work') : work ? 'Work ' + (work.id || '') : 'Add a work';
  fillSelect($('wType'), listOf('Work types'), work?.type);
  fillSelect($('wLocation'), listOf('Locations'), work?.location);
  $('wDesc').value = work?.description ?? '';
  fillSelect($('wStatus'), listOf('Work status'), work?.status);
  fillSelect($('wPriority'), PRIORITIES, work?.priority ?? 'Normal');
  $('wAssigned').value = work?.assignedTo ?? '';
  $('wPhone').value = work?.phone ?? '';
  $('wCost').value = typeof work?.estCost === 'number' ? work.estCost : '';
  $('wDue').value = isIso(work?.due) ? work.due : '';
  fillSelect($('wRepeats'), REPEATS, work?.repeats || 'No');
  $('wLogBox').hidden = !work?.updates;
  $('wLog').textContent = work?.updates ?? '';
  $('wUpdate').value = '';
  $('wEntered').textContent = work ? ['Entered', work.enteredOn ? 'on ' + showDate(work.enteredOn, {year: true}) : '', work.enteredBy ? 'by ' + work.enteredBy : '']
    .filter(Boolean).join(' ') : '';
  $('workDelete').hidden = !work;
  $('workComplete').hidden = !work;
  openDialog($('workDialog'));
}
const updateLine = text => showDate(todayIso(), {year: true}) + ' (' + myName() + '): ' + text.replace(/\s*\n\s*/g, ' ');
$('workForm').addEventListener('submit', async event => {
  event.preventDefault();
  const values = {type: $('wType').value, location: $('wLocation').value, description: $('wDesc').value.trim(),
    status: $('wStatus').value, priority: $('wPriority').value, assignedTo: textValue($('wAssigned')), phone: textValue($('wPhone')),
    estCost: numberValue($('wCost')), due: $('wDue').value, repeats: $('wRepeats').value};
  if (!values.description) { $('workError').textContent = 'Write what needs doing.'; return; }
  if (values.estCost !== '' && !(values.estCost >= 0)) { $('workError').textContent = 'Enter the estimated cost as a number.'; return; }
  if (values.repeats !== 'No' && !values.due) { $('workError').textContent = 'A work that repeats needs a due date.'; return; }
  const update = $('wUpdate').value.trim();
  const label = values.description.slice(0, 50);
  if (workMine) {
    const old = editingWork?.mine;
    if (!old) values.enteredOn = todayIso();
    if (update) values.updates = [old?.item.updates, updateLine(update)].filter(Boolean).join('\n');
    if (old && !differences(old.item, values)) { $('workDialog').close(); return; }
    const saved = await saveMine('work', old, values);
    if (typeof saved === 'string') $('workError').textContent = saved;
    else if (saved) $('workDialog').close();
    return;
  }
  if (editingWork) {
    if (!isIso(editingWork.due) && !values.due) values.due = editingWork.due ?? '';
    const diff = differences(editingWork, values);
    if (diff && !userChange({type: 'edit', sheet: 'Works', key: editingWork.key, ...diff, label: 'Edit of “' + label + '”'})) return;
    if (update && !userChange({type: 'update', key: editingWork.key, line: updateLine(update), label: 'Update on “' + label + '”'})) return;
    $('workDialog').close();
  } else {
    saveRecord($('workDialog'), 'Works', null, {...values, enteredOn: todayIso(), enteredBy: myName(),
      updates: update ? updateLine(update) : ''}, label);
  }
});
$('workDelete').onclick = () => workMine ? deleteMine($('workDialog'), editingWork.mine, 'work') :
  deleteRecord($('workDialog'), 'Works', editingWork, editingWork.description?.slice(0, 50) || 'this work');
$('workComplete').onclick = () => { const work = editingWork; $('workDialog').close(); openComplete(work); };

let completing = null;
function completionNextDue(work, completedOn) {
  if (!STEPS[work.repeats]) return '';
  return nextAfter(isIso(work.due) ? work.due : completedOn, work.repeats, completedOn);
}
function openComplete(work) {
  if (needName()) return;
  completing = work;
  $('completeH').textContent = work.id ? 'Mark ' + work.id + ' complete' : 'Mark complete';
  $('completeSub').textContent = [work.description, work.type, work.location].filter(Boolean).join(' · ');
  $('cDate').value = todayIso();
  $('cCost').value = '';
  $('cBy').value = work.assignedTo || '';
  $('cRemark').value = '';
  showCompleteNote();
  openDialog($('completeDialog'));
}
function showCompleteNote() {
  const next = completionNextDue(completing, $('cDate').value || todayIso());
  $('cNote').textContent = (completing.mine ? 'This moves the work to your Completed list. It can be reopened later.' :
    'This moves the work to the Completed list and to the Completed sheet in Excel. It can be reopened later.') +
    (next ? ' Because it repeats (' + completing.repeats.toLowerCase() + '), a new work is added, due ' + showDate(next, {year: true}) + '.' : '');
}
$('cDate').addEventListener('change', showCompleteNote);
$('completeForm').addEventListener('submit', async event => {
  event.preventDefault();
  const completedOn = $('cDate').value;
  const actualCost = numberValue($('cCost'));
  if (!completedOn) { $('completeError').textContent = 'Enter the date it was completed.'; return; }
  if (actualCost !== '' && !(actualCost >= 0)) { $('completeError').textContent = 'Enter the cost as a number.'; return; }
  const work = completing;
  const nextDue = completionNextDue(work, completedOn);
  if (work.mine) {
    const saved = await saveMine('work', work.mine, {completedOn, actualCost, doneBy: textValue($('cBy')), finalRemark: $('cRemark').value.trim()});
    if (typeof saved === 'string') { $('completeError').textContent = saved; return; }
    if (!saved) return;
    if (nextDue) {
      const {type, location, description, priority, assignedTo, phone, estCost, repeats} = work.mine.item;
      await saveMine('work', null, {type, location, description, status: listOf('Work status')[0] || 'New', priority, assignedTo, phone, estCost,
        due: nextDue, repeats, updates: '', enteredOn: completedOn});
    }
    $('completeDialog').close();
    status('Moved to your Completed list.' + (nextDue ? ' The next one is due ' + showDate(nextDue, {year: true}) + '.' : ''));
    return;
  }
  if (userChange({type: 'complete', key: work.key, completedOn, actualCost, doneBy: textValue($('cBy')), finalRemark: $('cRemark').value.trim(),
    nextKey: nextDue ? newKey() : '', nextDue, nextStatus: listOf('Work status')[0] || 'New',
    label: 'Completing “' + String(work.description || work.id).slice(0, 50) + '”'})) {
    $('completeDialog').close();
    status(work.id + ' moved to Completed.' + (nextDue ? ' The next one is due ' + showDate(nextDue, {year: true}) + '.' : ''));
  }
});
async function reopenWork(work) {
  if (needName()) return;
  if (!confirm('Reopen ' + (work.id || 'this work') + ' and move it back to Pending?')) return;
  const statuses = listOf('Work status');
  if (work.mine) {
    const saved = await saveMine('work', work.mine, {completedOn: '', doneBy: '', actualCost: '', finalRemark: '',
      status: statuses.includes('In progress') ? 'In progress' : statuses[0] || 'New',
      updates: [work.mine.item.updates, updateLine('Reopened')].filter(Boolean).join('\n')});
    if (typeof saved === 'string') warn(saved);
    return;
  }
  userChange({type: 'reopen', key: work.key, status: statuses.includes('In progress') ? 'In progress' : statuses[0] || 'New',
    line: updateLine('Reopened'), label: 'Reopening “' + String(work.description || work.id).slice(0, 50) + '”'});
}

let editingRoutine = null, routineMine = false;
function openRoutine(routine = null, mine = routine ? Boolean(routine.mine) : isMineMode('routines')) {
  if (needName()) return;
  if (mine && !vault) return;
  editingRoutine = routine;
  routineMine = mine;
  $('rMine').hidden = !mine;
  $('routineH').textContent = mine ? (routine ? 'My routine' : 'Add a personal routine') : routine ? 'Routine ' + (routine.id || '') : 'Add a routine';
  $('rTask').value = routine?.task ?? '';
  fillSelect($('rType'), listOf('Routine types'), routine?.type ?? (paneState('routines', mine ? 'mine' : 'shared').filter !== 'All' ? paneState('routines', mine ? 'mine' : 'shared').filter : ''));
  fillSelect($('rRepeats'), REPEATS.filter(option => option !== 'No'), routine?.repeats || 'Every month');
  $('rDue').value = isIso(routine?.nextDue) ? routine.nextDue : '';
  $('rRemind').value = typeof routine?.remind === 'number' ? routine.remind : 3;
  $('rAssigned').value = routine?.assignedTo ?? '';
  $('rNotes').value = routine?.notes ?? '';
  $('rPaused').checked = routine?.active === 'No';
  $('routineDelete').hidden = !routine;
  $('routineCalendar').hidden = !routine || !isIso(routine.nextDue);
  openDialog($('routineDialog'));
}
$('routineForm').addEventListener('submit', async event => {
  event.preventDefault();
  const values = {task: textValue($('rTask')), type: $('rType').value, repeats: $('rRepeats').value, nextDue: $('rDue').value,
    remind: numberValue($('rRemind')), assignedTo: textValue($('rAssigned')), notes: $('rNotes').value.trim(),
    active: $('rPaused').checked ? 'No' : 'Yes'};
  if (!values.task) { $('routineError').textContent = 'Write the task.'; return; }
  if (!values.nextDue) { $('routineError').textContent = 'Choose when it is next due.'; return; }
  if (values.remind !== '' && !(values.remind >= 0)) { $('routineError').textContent = 'Enter the reminder days as a number.'; return; }
  if (editingRoutine && editingRoutine.active !== 'No' && !editingRoutine.active) values.active = $('rPaused').checked ? 'No' : '';
  if (routineMine) {
    const old = editingRoutine?.mine;
    if (old && !differences(old.item, values)) { $('routineDialog').close(); return; }
    const saved = await saveMine('routine', old, values);
    if (typeof saved === 'string') $('routineError').textContent = saved;
    else if (saved) $('routineDialog').close();
    return;
  }
  saveRecord($('routineDialog'), 'Routines', editingRoutine, values, values.task);
});
$('routineDelete').onclick = () => routineMine ? deleteMine($('routineDialog'), editingRoutine.mine, 'routine') :
  deleteRecord($('routineDialog'), 'Routines', editingRoutine, editingRoutine.task || 'this routine');
$('routineCalendar').onclick = () => routineCalendar(editingRoutine);

let doing = null;
function openDone(routine) {
  if (needName()) return;
  doing = routine;
  const bill = routine.type === 'Bill';
  $('doneH').textContent = (bill ? 'Mark paid: ' : 'Mark done: ') + (routine.task || routine.id);
  $('doneSubmit').textContent = bill ? 'Mark paid' : 'Mark done';
  $('dAmountLabel').textContent = bill ? 'Amount paid (₹)' : 'Cost (₹), if any';
  $('dDate').value = todayIso();
  $('dAmount').value = '';
  $('dBy').value = myName();
  $('dNote').value = '';
  $('dNext').value = nextAfter(routine.nextDue, routine.repeats, todayIso());
  openDialog($('doneDialog'));
}
$('dDate').addEventListener('change', () => {
  if ($('dDate').value) $('dNext').value = nextAfter(doing.nextDue, doing.repeats, $('dDate').value);
});
$('doneForm').addEventListener('submit', async event => {
  event.preventDefault();
  const date = $('dDate').value, amount = numberValue($('dAmount')), nextDue = $('dNext').value;
  if (!date) { $('doneError').textContent = 'Enter the date it was done.'; return; }
  if (amount !== '' && !(amount >= 0)) { $('doneError').textContent = 'Enter the amount as a number.'; return; }
  if (!nextDue) { $('doneError').textContent = 'Choose when it is next due.'; return; }
  const routine = doing;
  if (routine.mine) {
    const item = routine.mine.item, by = textValue($('dBy')), note = $('dNote').value.trim();
    const values = {lastDone: date, nextDue, log: [...(item.log || []), {date, amount, by, note}].slice(-ROUTINE_LOG_LIMIT)};
    if (amount !== '') values.lastAmount = amount;
    const saved = await saveMine('routine', routine.mine, values);
    if (typeof saved === 'string') { $('doneError').textContent = saved; return; }
    if (!saved) return;
    $('doneDialog').close();
    status('“' + routine.task + '” marked done. Next due ' + showDate(nextDue, {year: true}) + '.');
    return;
  }
  if (userChange({type: 'routineDone', key: routine.key, logKey: newKey(), date, amount, doneBy: textValue($('dBy')),
    note: $('dNote').value.trim(), nextDue, dueBefore: routine.nextDue ?? '', label: 'Marking “' + (routine.task || routine.id) + '” done'})) {
    $('doneDialog').close();
    status('“' + routine.task + '” marked done. Next due ' + showDate(nextDue, {year: true}) + '.');
  }
});

let editingSchedule = null, scheduleMine = false;
function openSchedule(entry = null, mine = entry ? Boolean(entry.mine) : isMineMode('schedules')) {
  if (needName()) return;
  if (mine && !vault) return;
  editingSchedule = entry;
  scheduleMine = mine;
  $('sMine').hidden = !mine;
  $('scheduleH').textContent = mine ? (entry ? 'My schedule' : 'Add a personal schedule') : entry ? 'Schedule ' + (entry.id || '') : 'Add a schedule';
  $('sTitle').value = entry?.title ?? '';
  fillSelect($('sType'), listOf('Schedule types'), entry?.type);
  fillSelect($('sStatus'), SCHEDULE_STATUS, entry?.status || 'Confirmed');
  $('sStart').value = isIso(entry?.start) ? entry.start : '';
  $('sTime').value = /^\d{2}:\d{2}$/.test(entry?.time || '') ? entry.time : '';
  $('sEnd').value = isIso(entry?.end) ? entry.end : '';
  $('sPlace').value = entry?.place ?? '';
  $('sPeople').value = entry?.people ?? '';
  $('sDetails').value = entry?.details ?? '';
  $('scheduleDelete').hidden = !entry;
  openDialog($('scheduleDialog'));
}
$('scheduleForm').addEventListener('submit', async event => {
  event.preventDefault();
  const values = {title: textValue($('sTitle')), type: $('sType').value, status: $('sStatus').value, start: $('sStart').value,
    time: $('sTime').value, end: $('sEnd').value, place: textValue($('sPlace')), people: textValue($('sPeople')), details: $('sDetails').value.trim()};
  if (!values.title) { $('scheduleError').textContent = 'Write a title.'; return; }
  if (!values.start && !(editingSchedule && editingSchedule.start)) { $('scheduleError').textContent = 'Choose the date.'; return; }
  if (values.end && values.start && values.end < values.start) { $('scheduleError').textContent = 'The end date is before the start date.'; return; }
  if (editingSchedule) {
    if (!values.start) values.start = editingSchedule.start;
    if (!values.time && editingSchedule.time && !/^\d{2}:\d{2}$/.test(editingSchedule.time)) values.time = editingSchedule.time;
    if (!values.end && editingSchedule.end && !isIso(editingSchedule.end)) values.end = editingSchedule.end;
  } else if (!scheduleMine) values.by = myName();
  if (scheduleMine) {
    const old = editingSchedule?.mine;
    if (old && !differences(old.item, values)) { $('scheduleDialog').close(); return; }
    const saved = await saveMine('schedule', old, values);
    if (typeof saved === 'string') $('scheduleError').textContent = saved;
    else if (saved) $('scheduleDialog').close();
    return;
  }
  saveRecord($('scheduleDialog'), 'Schedules', editingSchedule, values, values.title);
});
$('scheduleDelete').onclick = () => scheduleMine ? deleteMine($('scheduleDialog'), editingSchedule.mine, 'schedule') :
  deleteRecord($('scheduleDialog'), 'Schedules', editingSchedule, editingSchedule.title || 'this schedule');

// Calendar files (.ics): the phone's own calendar then reminds, even when the app is closed.
const icsText = text => String(text || '').replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\r?\n/g, '\\n');
const icsDate = iso => iso.replace(/-/g, '');
function downloadIcs(name, lines) {
  const body = ['BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//HH Notes and Works//EN', 'CALSCALE:GREGORIAN', 'BEGIN:VEVENT',
    'DTSTAMP:' + new Date().toISOString().replace(/[-:]/g, '').replace(/\.\d+/, ''), ...lines, 'END:VEVENT', 'END:VCALENDAR'].join('\r\n');
  const link = h('a', {href: URL.createObjectURL(new Blob([body], {type: 'text/calendar'})),
    download: (name.replace(/[^\w\s-]/g, '').trim().slice(0, 40) || 'event') + '.ics'});
  document.body.append(link);
  link.click();
  setTimeout(() => { URL.revokeObjectURL(link.href); link.remove(); }, 1000);
}
function scheduleCalendar(entry) {
  const lines = ['UID:' + entry.key + '@hh-notes-works', 'SUMMARY:' + icsText(entry.title)];
  if (/^\d{2}:\d{2}$/.test(entry.time || '')) {
    const start = icsDate(entry.start) + 'T' + entry.time.replace(':', '') + '00';
    lines.push('DTSTART:' + start, 'DTEND:' + (isIso(entry.end) && entry.end > entry.start ? icsDate(entry.end) + 'T' + entry.time.replace(':', '') + '00' :
      icsDate(entry.start) + 'T' + pad(Math.min(23, +entry.time.slice(0, 2) + 1)) + entry.time.slice(3) + '00'));
  } else {
    lines.push('DTSTART;VALUE=DATE:' + icsDate(entry.start), 'DTEND;VALUE=DATE:' + icsDate(addDays(scheduleEnd(entry), 1)));
  }
  if (entry.place) lines.push('LOCATION:' + icsText(entry.place));
  const details = [entry.people, entry.details].filter(Boolean).join('\n');
  if (details) lines.push('DESCRIPTION:' + icsText(details));
  lines.push('BEGIN:VALARM', 'ACTION:DISPLAY', 'DESCRIPTION:' + icsText(entry.title), 'TRIGGER:-P1D', 'END:VALARM');
  downloadIcs(entry.title, lines);
}
const RRULES = {'Every week': 'FREQ=WEEKLY', 'Every 2 weeks': 'FREQ=WEEKLY;INTERVAL=2', 'Every month': 'FREQ=MONTHLY',
  'Every 2 months': 'FREQ=MONTHLY;INTERVAL=2', 'Every 3 months': 'FREQ=MONTHLY;INTERVAL=3', 'Every 6 months': 'FREQ=MONTHLY;INTERVAL=6', 'Every year': 'FREQ=YEARLY'};
function routineCalendar(routine) {
  const remind = typeof routine.remind === 'number' ? routine.remind : 3;
  const lines = ['UID:' + routine.key + '@hh-notes-works', 'SUMMARY:' + icsText(routine.task),
    'DTSTART;VALUE=DATE:' + icsDate(routine.nextDue), 'DTEND;VALUE=DATE:' + icsDate(addDays(routine.nextDue, 1))];
  if (RRULES[routine.repeats]) lines.push('RRULE:' + RRULES[routine.repeats]);
  if (routine.notes) lines.push('DESCRIPTION:' + icsText(routine.notes));
  lines.push('BEGIN:VALARM', 'ACTION:DISPLAY', 'DESCRIPTION:' + icsText(routine.task), 'TRIGGER:-P' + remind + 'D', 'END:VALARM');
  downloadIcs(routine.task, lines);
}
$('shareSchedules').onclick = async () => {
  const today = todayIso();
  const upcoming = book.data.Schedules.filter(entry => isIso(entry.start) && scheduleEnd(entry) >= today && entry.status !== 'Cancelled')
    .sort((a, b) => a.start.localeCompare(b.start));
  if (!upcoming.length) { status('There are no upcoming schedules to share.'); return; }
  const lines = ['HH Schedules'];
  let month = '';
  for (const entry of upcoming) {
    if (monthKey(entry.start) !== month) { month = monthKey(entry.start); lines.push('', '*' + monthName(month) + '*'); }
    lines.push('• ' + showDate(entry.start, {weekday: true}) + (entry.time ? ', ' + showTime(entry.time) : '') + ': ' + entry.title +
      (scheduleEnd(entry) !== entry.start ? ' (until ' + showDate(entry.end) + ')' : '') +
      (entry.status === 'To be confirmed' ? ' (to be confirmed)' : '') + (entry.details ? ' – ' + entry.details.replace(/\s*\n\s*/g, ' ') : ''));
  }
  const text = lines.join('\n');
  if (navigator.share) {
    try { await navigator.share({text}); return; } catch (error) { if (error.name === 'AbortError') return; }
  }
  open('https://wa.me/?text=' + encodeURIComponent(text), '_blank', 'noopener');
};

function openSettings(askName = false) {
  $('settingsIntro').hidden = !askName;
  $('setName').value = myName();
  $('settingsClose').hidden = askName && !myName();
  showAccount();
  $('appVersion').textContent = 'App version ' + APP_VERSION + '.';
  showPush();
  const hidden = hiddenMine();
  for (const input of $('mineShow').querySelectorAll('input')) input.checked = !hidden.has(input.value);
  $('settingsError').textContent = '';
  renderListButtons();
  if (!$('settingsDialog').open) $('settingsDialog').showModal();
  (askName ? $('setName') : $('settingsH')).focus();
}
function showAccount() {
  const signedIn = Boolean(CONFIG.CLIENT_ID) && !needsSignIn;
  $('accountText').textContent = !CONFIG.CLIENT_ID ? 'Not connected to Microsoft yet: CLIENT_ID in config.js is empty (see SETUP.md).' :
    signedIn ? 'Signed in. Last synced ' + (lastSyncedAt ? new Date(lastSyncedAt).toLocaleString([], {dateStyle: 'medium', timeStyle: 'short'}) : 'not yet') + '.' :
    'Not signed in. Changes made here wait on this device until you sign in.';
  $('signIn').hidden = !CONFIG.CLIENT_ID || signedIn;
  $('signOut').hidden = !signedIn;
  $('syncNow').hidden = !signedIn;
  $('fileInfo').textContent = 'Excel file: OneDrive › ' + String(CONFIG.FILE_PATH || '').split('/').filter(Boolean).join(' › ');
  $('openExcel').hidden = !base?.webUrl;
  if (base?.webUrl && /^https:\/\//.test(base.webUrl)) $('openExcel').href = base.webUrl;
}
// ---------------------------------------------------------------------------
// Phone notifications. Each phone that turns them on registers with the relay (worker/relay.js).
// After this phone saves changes to OneDrive, it sends a short description of them to the relay,
// which passes it on to the other registered phones. Personal notes and list edits send nothing.
// ---------------------------------------------------------------------------
const PUSH_KEY = 'hhnw-push', PUSH_TOPICS = ['notes', 'works', 'routines', 'schedules'];
const pushConfigured = () => Boolean(CONFIG.PUSH_URL && CONFIG.VAPID_PUBLIC_KEY);
const pushSupported = () => 'serviceWorker' in navigator && 'PushManager' in window && 'Notification' in window;
function pushSettings() {
  try { return JSON.parse(localStorage.getItem(PUSH_KEY) || 'null'); } catch { return null; }
}
async function relay(path, body) {
  const response = await fetch(CONFIG.PUSH_URL.replace(/\/$/, '') + path, {method: 'POST',
    headers: {'Content-Type': 'application/json', Authorization: 'Bearer ' + await accessToken()}, body: JSON.stringify(body)});
  const answer = await response.json().catch(() => ({}));
  if (!response.ok) throw new Error(answer.error || 'The notification service answered ' + response.status + '.');
  return answer;
}
async function pushRegistration() {
  const registration = await Promise.race([navigator.serviceWorker.ready, new Promise(resolve => setTimeout(resolve, 8000))]);
  if (!registration) throw new Error('This browser cannot get notifications for the app. Install the app on the home screen, open it from there, and try again.');
  return registration;
}
async function pushSubscribe(topics, ask = true) {
  if (Notification.permission !== 'granted' && (!ask || await Notification.requestPermission() !== 'granted')) {
    throw new Error('Notifications are not allowed for this app. Allow them in the phone’s settings for this app or browser, then try again.');
  }
  const registration = await pushRegistration();
  let subscription = await registration.pushManager.getSubscription();
  const key = subscription?.options?.applicationServerKey;
  if (subscription && key && b64(new Uint8Array(key)) !== CONFIG.VAPID_PUBLIC_KEY) { await subscription.unsubscribe(); subscription = null; }
  subscription ||= await registration.pushManager.subscribe({userVisibleOnly: true, applicationServerKey: unb64(CONFIG.VAPID_PUBLIC_KEY)});
  await relay('/subscribe', {subscription: subscription.toJSON(), topics, name: myName()});
  localStorage.setItem(PUSH_KEY, JSON.stringify({topics, endpoint: subscription.endpoint, at: Date.now()}));
}
async function pushUnsubscribe() {
  const settings = pushSettings();
  localStorage.removeItem(PUSH_KEY);
  const registration = await Promise.race([navigator.serviceWorker.ready, new Promise(resolve => setTimeout(resolve, 3000))]);
  const subscription = await registration?.pushManager.getSubscription();
  const endpoint = subscription?.endpoint || settings?.endpoint;
  if (endpoint) await relay('/unsubscribe', {endpoint}).catch(() => {});
  await subscription?.unsubscribe().catch(() => {});
}
// The relay may forget a phone (or the phone may get a new address): register again every few days.
async function refreshPush() {
  const settings = pushSettings();
  if (!settings || !pushConfigured() || !pushSupported() || Date.now() - (settings.at || 0) < 3 * 86400000) return;
  try { await pushSubscribe(settings.topics, false); } catch {}
}
function showPush() {
  $('pushBox').hidden = !pushConfigured();
  if (!pushConfigured()) return;
  const settings = pushSettings();
  const usable = pushSupported() && !needsSignIn;
  $('pushOn').checked = Boolean(settings);
  $('pushOn').disabled = !usable;
  const topics = settings?.topics || PUSH_TOPICS;
  for (const input of $('pushTopics').querySelectorAll('input')) { input.checked = topics.includes(input.value); input.disabled = !settings || !usable; }
  $('pushState').textContent = !pushSupported() ? 'This browser cannot get notifications for the app. On iPhone, add the app to the Home Screen first and open it from there.' :
    needsSignIn ? 'Sign in first.' : Notification.permission === 'denied' ? 'Notifications are blocked for this app in the phone’s settings.' :
    settings ? 'On for this phone.' : 'Off for this phone.';
}
async function changePush(task, busyText) {
  for (const input of $('pushBox').querySelectorAll('input')) input.disabled = true;
  $('pushState').textContent = busyText;
  try { await task(); showPush(); }
  catch (error) { showPush(); $('pushState').textContent = error.message; }
}
$('pushOn').onchange = () => changePush(() => $('pushOn').checked ? pushSubscribe(pushSettings()?.topics || PUSH_TOPICS) : pushUnsubscribe(),
  $('pushOn').checked ? 'Turning on…' : 'Turning off…');
$('mineShow').onchange = () => {
  const hide = [...$('mineShow').querySelectorAll('input:not(:checked)')].map(input => input.value);
  localStorage.setItem(HIDE_MINE_KEY, JSON.stringify(hide));
  if (book) render();
};
$('pushTopics').onchange = () => {
  const topics = [...$('pushTopics').querySelectorAll('input:checked')].map(input => input.value);
  if (!topics.length) { showPush(); $('pushState').textContent = 'Keep at least one ticked, or turn notifications off.'; return; }
  changePush(() => pushSubscribe(topics), 'Saving…');
};
// What a saved change says in the other phones' notifications.
const PUSH_TOPIC_OF = {Notes: 'notes', Works: 'works', Completed: 'works', Routines: 'routines', Schedules: 'schedules'};
const PUSH_NOUN = {Notes: 'a note', Works: 'a work', Completed: 'a completed work', Routines: 'a routine', Schedules: 'a schedule entry'};
function pushMessage(change) {
  const who = change.by || 'Someone';
  const topic = PUSH_TOPIC_OF[change.sheet] || ({update: 'works', complete: 'works', reopen: 'works', routineDone: 'routines'})[change.type];
  if (!topic || !book) return null;
  const find = sheet => book.data[sheet].find(record => record.key === change.key);
  const when = iso => isIso(iso) ? showDate(iso) : '';
  const quoted = String(change.label || '').match(/“(.*)”/)?.[1] || '';
  const tag = topic + '-' + (change.key || change.record?.key || '');
  const message = (title, body) => ({topic, title, body: body || '', tag});
  if (change.type === 'add') {
    const r = change.record;
    if (change.sheet === 'Notes') return message(who + ' added a note', r.title || r.details);
    if (change.sheet === 'Works') return message(who + ' added a work', [r.description, r.location, r.due ? 'due ' + when(r.due) : ''].filter(Boolean).join(' · '));
    if (change.sheet === 'Routines') return message(who + ' added a routine', [r.task, r.nextDue ? 'due ' + when(r.nextDue) : ''].filter(Boolean).join(' · '));
    if (change.sheet === 'Schedules') return message(who + ' added to Schedules', [r.title, when(r.start), r.time ? showTime(r.time) : ''].filter(Boolean).join(' · '));
    return null;
  }
  if (change.type === 'edit') {
    const fields = Object.keys(change.set || {}).map(field => FIELD_NAMES[change.sheet + '.' + field] || field);
    if (!fields.length) return null;
    return message(who + ' changed ' + PUSH_NOUN[change.sheet], (summary(find(change.sheet) || {}) || quoted) + ' (' + fields.join(', ') + ')');
  }
  if (change.type === 'delete') return message(who + ' deleted ' + PUSH_NOUN[change.sheet], quoted);
  if (change.type === 'update') {
    const work = find('Works');
    return message(who + ' added a work update', (work?.description ? work.description + ': ' : '') + String(change.line || '').replace(/^.*?\):\s*/, ''));
  }
  if (change.type === 'complete') return message(who + ' completed a work', find('Completed')?.description || quoted);
  if (change.type === 'reopen') return message(who + ' reopened a work', find('Works')?.description || quoted);
  if (change.type === 'routineDone') {
    const routine = find('Routines');
    return message(who + (routine?.type === 'Bill' ? ' marked a bill paid' : ' marked a routine done'), [routine?.task || quoted, money(change.amount)].filter(Boolean).join(' · '));
  }
  return null;
}
async function notifyOthers(changes) {
  if (!pushConfigured()) return;
  const messages = changes.map(change => { try { return pushMessage(change); } catch { return null; } }).filter(Boolean);
  if (!messages.length) return;
  try { await relay('/notify', {from: pushSettings()?.endpoint || '', messages}); } catch {}
}

$('settingsForm').addEventListener('submit', event => {
  event.preventDefault();
  const name = textValue($('setName'));
  if (!name) { $('settingsError').textContent = 'Enter your name.'; return; }
  localStorage.setItem(NAME_KEY, name);
  $('settingsDialog').close();
  render();
});
$('settingsDialog').addEventListener('cancel', event => { if (!myName()) event.preventDefault(); });

// Dropdown lists: add, rename, delete and reorder choices. Each edit is a change like any other,
// so it reaches every device and is merged safely when several people edit at the same time.
function renderListButtons() {
  $('listsBox').hidden = !book;
  if (!book) return;
  $('listButtons').replaceChildren(...LISTS.map(([name]) => h('button', {type: 'button', class: 'btn small',
    onclick: () => openListEditor(name)}, name + ' · ' + listOf(name).length)));
}
let editingList = '', renaming = null;
function openListEditor(name) {
  if (!myName()) { $('settingsError').textContent = 'Enter your name and tap Save first.'; $('setName').focus(); return; }
  editingList = name;
  renaming = null;
  $('listH').textContent = name;
  $('listHint').textContent = LIST_HELP[name] + ' Removing a choice does not change items that already use it.';
  $('listNew').value = '';
  $('listError').textContent = '';
  renderListEditor();
  $('listDialog').showModal();
  $('listH').focus();
}
function listChange(change, label) {
  $('listError').textContent = '';
  const ok = userChange({type: 'list', list: editingList, ...change, label});
  if (!ok) $('listError').textContent = $('alertText').textContent.split('\n').pop() || 'Not saved.';
  return ok;
}
function checkChoice(text, except) {
  const value = text.trim().replace(/\s+/g, ' ');
  if (!value) return [null, 'Type a name.'];
  if ((RESERVED[editingList] || []).some(word => word.toLowerCase() === value.toLowerCase())) return [null, '“' + value + '” is already used by a filter button. Choose another name.'];
  if (listOf(editingList).some(item => item.toLowerCase() === value.toLowerCase() && item !== except)) return [null, '“' + value + '” is already in the list.'];
  return [value, ''];
}
function renderListEditor() {
  const items = listOf(editingList);
  const mini = (name, label, onclick, extra = {}) => h('button', {type: 'button', class: 'mini' + (name === 'trash' ? ' red' : ''),
    'aria-label': label, title: label, onclick, ...extra}, icon(name, 18));
  const focused = document.activeElement?.dataset?.choice;
  $('listItems').replaceChildren(...items.map((item, index) => {
    if (renaming && renaming.from === item) {
      const input = h('input', {value: renaming.text, maxlength: 60, 'aria-label': 'New name for ' + item});
      input.addEventListener('input', () => { renaming.text = input.value; });
      const save = () => {
        const [value, error] = checkChoice(input.value, item);
        if (!value) { $('listError').textContent = error; input.focus(); return; }
        renaming = null;
        if (value !== item) listChange({op: 'rename', value: item, to: value}, 'Renaming “' + item + '” in ' + editingList);
        renderListEditor();
      };
      input.addEventListener('keydown', event => {
        if (event.key === 'Enter') { event.preventDefault(); save(); }
        if (event.key === 'Escape') { event.preventDefault(); event.stopPropagation(); renaming = null; renderListEditor(); }
      });
      setTimeout(() => input.focus(), 0);
      return h('li', {}, input, h('button', {type: 'button', class: 'btn small primary', onclick: save}, 'Save'),
        mini('close', 'Cancel renaming', () => { renaming = null; $('listError').textContent = ''; renderListEditor(); }));
    }
    return h('li', {}, h('span', {}, item),
      mini('up', 'Move ' + item + ' up', () => listChange({op: 'move', value: item, index: index - 1}, 'Moving “' + item + '”'),
        {disabled: index === 0, 'data-choice': item + '|up'}),
      mini('down', 'Move ' + item + ' down', () => listChange({op: 'move', value: item, index: index + 1}, 'Moving “' + item + '”'),
        {disabled: index === items.length - 1, 'data-choice': item + '|down'}),
      mini('edit', 'Rename ' + item, () => { renaming = {from: item, text: item}; $('listError').textContent = ''; renderListEditor(); }),
      mini('trash', 'Remove ' + item, () => {
        if (confirm('Remove “' + item + '” from ' + editingList + '? Items that already use it keep it.')) {
          listChange({op: 'delete', value: item}, 'Removing “' + item + '” from ' + editingList);
        }
      }));
  }));
  if (!items.length) $('listItems').append(h('li', {class: 'empty-choice'}, 'No choices yet. Add one below.'));
  // Keep the keyboard on the arrow that was just used.
  if (focused) $('listItems').querySelector('[data-choice="' + CSS.escape(focused) + '"]:not(:disabled)')?.focus();
}
$('listForm').addEventListener('submit', event => {
  event.preventDefault();
  const [value, error] = checkChoice($('listNew').value);
  if (!value) { $('listError').textContent = error; $('listNew').focus(); return; }
  if (listChange({op: 'add', value}, 'Adding “' + value + '” to ' + editingList)) {
    $('listNew').value = '';
    $('listNew').focus();
    $('listItems').lastElementChild?.scrollIntoView({block: 'nearest'});
  }
});
$('listDialog').addEventListener('close', () => { renaming = null; renderListButtons(); });
$('settingsBtn').append(icon('gear', 20));
$('settingsBtn').onclick = () => openSettings();
for (const dialog of document.querySelectorAll('dialog')) {
  dialog.querySelectorAll('[data-close]').forEach(button => button.addEventListener('click', () => dialog.close()));
}
// The My list of each tab starts as a copy of the shared one.
for (const view of document.querySelectorAll('.view')) {
  const shared = view.querySelector('[data-pane=shared] .pane-body'), mine = view.querySelector('[data-pane=mine] .pane-body');
  mine.replaceChildren(...[...shared.children].map(child => child.cloneNode(true)));
  for (const input of mine.querySelectorAll('input[type=search]')) {
    input.placeholder = input.placeholder.replace('Search ', 'Search my ');
    input.setAttribute('aria-label', input.placeholder);
  }
}
for (const holder of document.querySelectorAll('[data-icon]')) holder.prepend(icon(holder.dataset.icon, holder.dataset.icon === 'search' ? 18 : 22));
$('fab').append(icon('plus', 26));
for (const group of document.querySelectorAll('.mode-seg')) {
  for (const button of group.querySelectorAll('button')) button.onclick = () => setMode(group.dataset.modeTab, button.dataset.mode);
  group.querySelector('[data-mode=mine]').prepend(icon('lock', 16));
}
for (const bar of document.querySelectorAll('.mine-bar')) bar.prepend(icon('lock', 16));
// The small padlock at the top: open (tap to lock) or locked (tap to type the password).
function showLockToggle() {
  const button = $('lockToggle'), tabs = ['notes', 'works', 'routines', 'schedules'].filter(mineShown);
  button.hidden = !book || !tabs.length;
  const label = vault ? 'Personal items are open until midnight. Tap to lock them.' : 'Personal items are locked. Tap to open them.';
  if (button.dataset.open === String(Boolean(vault)) && button.firstChild) return;
  button.dataset.open = String(Boolean(vault));
  button.classList.toggle('open', Boolean(vault));
  button.replaceChildren(icon(vault ? 'unlock' : 'lock', 20));
  button.setAttribute('aria-label', label);
  button.title = label;
}
$('lockToggle').onclick = () => {
  if (vault) { lockNotes(); status('Personal items locked.'); return; }
  const tab = mineShown(ui.view) ? ui.view : ['notes', 'works', 'routines', 'schedules'].find(mineShown);
  if (!tab) return;
  if (ui.view !== tab) showView(tab);
  setMode(tab, 'mine');
  $('lockForm').scrollIntoView({block: 'center'});
  $('lockPassword').focus();
};
function addItem(tab, mine) {
  if (mine && !vault) { $('lockPassword').focus(); return; }
  ({notes: () => mine ? openMine() : openNote(), works: () => openWork(null, mine), routines: () => openRoutine(null, mine),
    schedules: () => openSchedule(null, mine)})[tab]();
}
$('fab').onclick = () => addItem(ui.view, isMineMode(ui.view));
const RENDER = {notes: () => renderNotes(), works: () => renderWorks(), routines: () => renderRoutines(), schedules: () => renderSchedules()};
for (const pane of document.querySelectorAll('.pane')) {
  const tab = pane.closest('.view').id.replace('view-', ''), mode = pane.dataset.pane;
  part(pane, 'search')?.addEventListener('input', () => RENDER[tab]());
  for (const button of pane.querySelectorAll('[data-list]')) button.onclick = () => { paneState(tab, mode).list = button.dataset.list; renderWorks(); };
  const earlier = part(pane, 'earlier');
  if (earlier) earlier.onclick = () => { const st = paneState(tab, mode); st.earlier = !st.earlier; renderSchedules(); };
  const add = pane.querySelector('.pane-add');
  add.prepend(icon('plus', 16));
  add.onclick = () => addItem(tab, mode === 'mine');
  if (mode === 'mine') pane.querySelector('.pane-head h2').prepend(icon('lock', 16));
}
// Wide or narrow decides what the empty lists say (Tap + or Use Add).
matchMedia('(min-width:760px)').addEventListener('change', () => { if (book) render(); });
document.querySelectorAll('[data-tab]').forEach(button => button.addEventListener('click', () => showView(button.dataset.tab)));

// ---------------------------------------------------------------------------
// Microsoft sign-in (authorization code flow with PKCE; no passwords or secrets are kept in this app)
// ---------------------------------------------------------------------------
const AUTH_KEY = 'hhnw-auth', PKCE_KEY = 'hhnw-pkce', ACCOUNT_KEY = 'hhnw-account', SILENT_KEY = 'hhnw-silent-renewal';
const SCOPES = 'Files.ReadWrite offline_access';
const SIGN_IN_LIFETIME = 23 * 3600000;
class SignInNeeded extends Error {}
class Offline extends Error {}
const redirectUri = () => location.origin + location.pathname.replace(/index\.html$/, '');
const base64url = buffer => btoa(String.fromCharCode(...new Uint8Array(buffer))).replaceAll('+', '-').replaceAll('/', '_').replace(/=+$/, '');
const randomText = length => base64url(crypto.getRandomValues(new Uint8Array(length)));
async function net(url, options) {
  try { return await fetch(url, options); }
  catch { throw new Offline('No connection to OneDrive.'); }
}
async function signIn(prompt) {
  const verifier = randomText(48), state = randomText(16);
  localStorage.setItem(PKCE_KEY, JSON.stringify({verifier, state, silent: prompt === 'none'}));
  const challenge = base64url(await crypto.subtle.digest('SHA-256', utf8.encode(verifier)));
  const query = new URLSearchParams({client_id: CONFIG.CLIENT_ID, response_type: 'code', redirect_uri: redirectUri(),
    response_mode: 'query', scope: SCOPES, state, code_challenge: challenge, code_challenge_method: 'S256'});
  if (prompt) query.set('prompt', prompt);
  location.assign(CONFIG.AUTHORITY + '/authorize?' + query);
}
// Microsoft limits sign-ins for web apps to 24 hours. After that the app renews the sign-in without
// asking if the browser is still signed in to Microsoft (prompt=none); otherwise it shows Sign in.
async function renewSignInSilently() {
  if (!localStorage.getItem(ACCOUNT_KEY) || !navigator.onLine) return false;
  const tokens = JSON.parse(localStorage.getItem(AUTH_KEY) || 'null');
  if (tokens && Date.now() - (tokens.signedInAt ?? 0) < SIGN_IN_LIFETIME) return false;
  if (Date.now() - Number(localStorage.getItem(SILENT_KEY) || 0) < 10 * 60000) return false;
  try { await fetch(CONFIG.AUTHORITY + '/authorize', {mode: 'no-cors', cache: 'no-store', signal: AbortSignal.timeout(5000)}); }
  catch { return false; }
  localStorage.setItem(SILENT_KEY, String(Date.now()));
  await signIn('none');
  return true;
}
async function finishSignIn() {
  const query = new URLSearchParams(location.search);
  if (!query.has('code') && !query.has('error')) return;
  history.replaceState(null, '', redirectUri());
  const saved = JSON.parse(localStorage.getItem(PKCE_KEY) || 'null');
  localStorage.removeItem(PKCE_KEY);
  if (query.has('error') && saved?.silent) throw new Error('Sign in again to sync with OneDrive. Your changes are kept on this device.');
  if (query.has('error')) throw new Error('Sign-in was not completed. ' + (query.get('error_description') || query.get('error')));
  if (!saved || saved.state !== query.get('state')) throw new Error('Sign-in could not be verified. Please sign in again.');
  await tokenRequest({grant_type: 'authorization_code', code: query.get('code'), redirect_uri: redirectUri(), code_verifier: saved.verifier});
}
async function tokenRequest(fields) {
  const response = await net(CONFIG.AUTHORITY + '/token', {method: 'POST', headers: {'Content-Type': 'application/x-www-form-urlencoded'},
    body: new URLSearchParams({client_id: CONFIG.CLIENT_ID, scope: SCOPES, ...fields})});
  const data = await response.json().catch(() => ({}));
  if (!response.ok) throw Object.assign(new Error(data.error_description || 'Microsoft sign-in failed.'), {code: data.error});
  const previous = JSON.parse(localStorage.getItem(AUTH_KEY) || 'null');
  const tokens = {access: data.access_token, expires: Date.now() + (Number(data.expires_in) - 120) * 1000,
    refresh: data.refresh_token ?? fields.refresh_token,
    signedInAt: fields.grant_type === 'authorization_code' ? Date.now() : previous?.signedInAt ?? 0};
  localStorage.setItem(AUTH_KEY, JSON.stringify(tokens));
  localStorage.setItem(ACCOUNT_KEY, '1');
  return tokens;
}
async function accessToken() {
  const tokens = JSON.parse(localStorage.getItem(AUTH_KEY) || 'null');
  if (!tokens) throw new SignInNeeded('Sign in to sync with OneDrive.');
  if (tokens.access && tokens.expires > Date.now()) return tokens.access;
  if (!tokens.refresh) throw new SignInNeeded('Sign in again to sync with OneDrive.');
  try { return (await tokenRequest({grant_type: 'refresh_token', refresh_token: tokens.refresh})).access; }
  catch (error) {
    if (error instanceof Offline) throw error;
    localStorage.removeItem(AUTH_KEY);
    throw new SignInNeeded('Your Microsoft sign-in has expired. Sign in again to sync.');
  }
}

// ---------------------------------------------------------------------------
// OneDrive (Microsoft Graph)
// ---------------------------------------------------------------------------
async function graph(path, options = {}, retry = true) {
  const token = await accessToken();
  const response = await net(CONFIG.GRAPH + path, {...options, headers: {...options.headers, Authorization: 'Bearer ' + token}});
  if (response.status === 401 && retry) {
    const tokens = JSON.parse(localStorage.getItem(AUTH_KEY) || 'null');
    if (tokens) localStorage.setItem(AUTH_KEY, JSON.stringify({...tokens, access: null}));
    return graph(path, options, false);
  }
  return response;
}
async function graphError(response) {
  const data = await response.json().catch(() => ({}));
  return Object.assign(new Error(data.error?.message || 'OneDrive answered with error ' + response.status + '.'), {status: response.status});
}
const filePath = () => String(CONFIG.FILE_PATH || '').split('/').filter(Boolean).map(encodeURIComponent).join('/');
async function remoteItem() {
  // Returns null when the file doesn't exist yet.
  if (base?.itemId) {
    const response = await graph('/me/drive/items/' + encodeURIComponent(base.itemId));
    if (response.ok) return response.json();
    if (response.status !== 404) throw await graphError(response);
  }
  const response = await graph('/me/drive/root:/' + filePath());
  if (response.status === 404) return null;
  if (!response.ok) throw await graphError(response);
  return response.json();
}
async function createFile() {
  const bytes = await writeWorkbook(emptyBook());
  const response = await graph('/me/drive/root:/' + filePath() + ':/content?@microsoft.graph.conflictBehavior=fail',
    {method: 'PUT', headers: {'Content-Type': excelType}, body: bytes});
  if (!response.ok && response.status !== 409) throw await graphError(response);
}
async function download(item) {
  const url = item['@microsoft.graph.downloadUrl'];
  const response = url ? await net(url) : await graph('/me/drive/items/' + encodeURIComponent(item.id) + '/content');
  if (!response.ok) throw await graphError(response);
  return response.arrayBuffer();
}
let backupWarning = '';
async function dailyBackup(item) {
  // Before the first save of each day, keep a copy of the file as it was.
  const day = todayIso();
  const folder = item.parentReference?.id;
  if (base.backupDay === day || !folder || !CONFIG.BACKUP_FOLDER) return;
  try {
    const created = await graph('/me/drive/items/' + encodeURIComponent(folder) + '/children', {method: 'POST',
      headers: {'Content-Type': 'application/json'},
      body: JSON.stringify({name: CONFIG.BACKUP_FOLDER, folder: {}, '@microsoft.graph.conflictBehavior': 'fail'})});
    if (!created.ok && created.status !== 409) throw await graphError(created);
    const name = base.name.replace(/\.xlsx$/i, '') + ' - Backup ' + day + '.xlsx';
    const saved = await graph('/me/drive/items/' + encodeURIComponent(folder) + ':/' + encodeURIComponent(CONFIG.BACKUP_FOLDER) + '/' +
      encodeURIComponent(name) + ':/content?@microsoft.graph.conflictBehavior=fail',
      {method: 'PUT', headers: {'Content-Type': excelType}, body: base.bytes});
    if (!saved.ok && saved.status !== 409) throw await graphError(saved);
    base.backupDay = day;
    backupWarning = '';
  } catch (error) {
    if (error instanceof Offline || error instanceof SignInNeeded) throw error;
    backupWarning = ' Today’s backup copy could not be made: ' + error.message;
  }
}

// ---------------------------------------------------------------------------
// Sync: get the latest copy, apply this device's changes, save with a check that
// nobody else saved in between (If-Match), and repeat if they did.
// ---------------------------------------------------------------------------
let syncing = false, syncAgain = false, syncTimer = 0, lastSync = 0, lastSyncedAt = 0;
let needsSignIn = true, offline = false, syncProblem = '';
function scheduleSync(delay = 0) {
  clearTimeout(syncTimer);
  syncTimer = setTimeout(sync, delay);
}
async function sync() {
  if (!CONFIG.CLIENT_ID || needsSignIn) { showSyncState(); return; }
  if (syncing) { syncAgain = true; return; }
  syncing = true; syncAgain = false;
  showSyncState();
  const skipped = [];
  let saved = false, refreshed = false, opened = false, created = false;
  try {
    // An upload whose answer never arrived (connection lost, app closed): see below.
    let unconfirmed = await store('readonly', 'unconfirmed').catch(() => null);
    for (let attempt = 0; ; attempt++) {
      let item = await remoteItem();
      offline = false;
      if (!item) {
        if (base) unsupported('The Excel file is no longer at OneDrive › ' + CONFIG.FILE_PATH + '. If it was moved or renamed, put it back, or change FILE_PATH in config.js.');
        if (attempt > 3) unsupported('Could not create the Excel file in OneDrive.');
        status('Creating ' + CONFIG.FILE_PATH + ' in OneDrive…');
        await createFile();
        created = true;
        continue;
      }
      if (unconfirmed && base && item.id === base.itemId && item.cTag === base.cTag) {
        // OneDrive's copy is unchanged, so that upload never arrived. The changes are still waiting.
        unconfirmed = null;
        await store('readwrite', 'unconfirmed', undefined).catch(() => {});
      }
      if (!base || item.id !== base.itemId || item.cTag !== base.cTag) {
        if (!base) status('Opening ' + item.name + ' from OneDrive…');
        const bytes = await download(item);
        if (unconfirmed) {
          // If OneDrive's copy is exactly what this device uploaded, that upload did succeed:
          // its changes are already in the file, so they must not be applied a second time.
          if (await fingerprint(bytes) === unconfirmed.hash) {
            pending = pending.slice(unconfirmed.count);
            saved = true;
            await savePending();
          }
          unconfirmed = null;
          await store('readwrite', 'unconfirmed', undefined).catch(() => {});
        }
        await withRebuildLock(async () => {
          const previous = base;
          opened = !previous; refreshed = Boolean(previous);
          base = {itemId: item.id, name: item.name, eTag: item.eTag, cTag: item.cTag, webUrl: item.webUrl, bytes, backupDay: previous?.backupDay};
          try {
            const result = await rebuild(bytes, pending);
            pending = result.kept;
            skipped.push(...result.skipped);
          } catch (error) {
            base = previous;
            throw error;
          }
          await store('readwrite', 'base', base);
          await savePending();
        });
      } else if (item.eTag !== base.eTag) {
        base.eTag = item.eTag;
        await store('readwrite', 'base', base);
      }
      if (!pending.length) break;
      status('Saving to OneDrive…');
      let bytes, count;
      await withRebuildLock(async () => {
        bytes = await writeWorkbook(book);
        count = pending.length;
      });
      await dailyBackup(item);
      // Remember what is being uploaded, in case the upload arrives but OneDrive's answer doesn't.
      unconfirmed = {hash: await fingerprint(bytes), count};
      await store('readwrite', 'unconfirmed', unconfirmed).catch(() => {});
      const response = await graph('/me/drive/items/' + encodeURIComponent(base.itemId) + '/content',
        {method: 'PUT', headers: {'If-Match': base.eTag, 'Content-Type': excelType}, body: bytes});
      if (response.status === 412 || !response.ok) {
        // OneDrive answered and did not take the file, so nothing was saved.
        unconfirmed = null;
        await store('readwrite', 'unconfirmed', undefined).catch(() => {});
      }
      // 412: another device saved first. Get its copy, apply these changes again, retry
      // after a short random wait, so devices saving at the same moment take turns.
      if (response.status === 412 && attempt < 8) {
        await new Promise(resolve => setTimeout(resolve, 300 + Math.random() * (400 + attempt * 400)));
        continue;
      }
      if (response.status === 412) throw Object.assign(new Error('Several people are saving at the same moment.'), {busy: true});
      if (!response.ok) throw await graphError(response);
      const result = await response.json();
      base = {...base, eTag: result.eTag, cTag: result.cTag, webUrl: result.webUrl || base.webUrl, bytes: toBuffer(bytes)};
      const uploaded = pending.slice(0, count);
      pending = pending.slice(count);
      notifyOthers(uploaded);
      saved = true;
      await store('readwrite', 'base', base);
      await savePending();
      unconfirmed = null;
      await store('readwrite', 'unconfirmed', undefined).catch(() => {});
      if (!pending.length) break;
    }
    syncProblem = '';
    lastSyncedAt = Date.now();
    refreshPush();
    const time = new Date().toLocaleTimeString([], {hour: '2-digit', minute: '2-digit'});
    if (skipped.length) warn('Not applied, because of a change on another device: ' + skipped.join('; ') + '.');
    if (created) status('Created ' + CONFIG.FILE_PATH + ' in OneDrive.' + backupWarning);
    else if (opened) status('Opened ' + base.name + ' from OneDrive.' + backupWarning);
    else if (saved) status('Saved to OneDrive at ' + time + '.' + backupWarning);
    else if (refreshed) status('Updated with changes from another device at ' + time + '.');
  } catch (error) {
    if (error instanceof SignInNeeded) {
      needsSignIn = true;
      status(error.message + (pending.length ? ' Your changes are kept on this device.' : ''));
    } else if (error instanceof Offline) {
      offline = true;
      status(pending.length ? 'Offline. Your changes are kept on this device and will be saved to OneDrive when you are back online.' :
        base ? 'Offline. Showing the copy kept on this device.' : 'Offline. Connect to the internet to open the file the first time.');
    } else if (error.status === 423) {
      syncProblem = 'locked';
      status('OneDrive says the Excel file is locked, probably because it is open in Excel. Close it there; the app will try again.');
      syncAgain = true;
    } else if (error.busy) {
      syncProblem = 'busy';
      status('Several people are saving at the same moment. Your changes are kept and will be saved in a few seconds.');
      setTimeout(() => scheduleSync(0), 3000 + Math.random() * 7000);
    } else {
      syncProblem = error.message;
      status('Could not sync with OneDrive. ' + error.message + (pending.length ? ' Your changes are kept on this device.' : ''));
    }
  } finally {
    syncing = false;
    lastSync = Date.now();
    showSyncState();
    if (syncAgain) scheduleSync(syncProblem === 'locked' ? 20000 : 500);
  }
}
function showSyncState() {
  const badge = $('fileState');
  const count = pending.length;
  const waiting = count + ' change' + (count === 1 ? '' : 's');
  let state = '', text = '';
  if (!CONFIG.CLIENT_ID) [state, text] = ['error', 'Setup needed'];
  else if (syncing) [state, text] = ['saving', 'Syncing…'];
  else if (needsSignIn) [state, text] = ['signin', count ? waiting + ' not synced' : 'Not signed in'];
  else if (offline) [state, text] = ['offline', 'Offline' + (count ? ' · ' + waiting + ' waiting' : '')];
  else if (syncProblem) [state, text] = ['error', count ? waiting + ' not synced' : 'Sync problem'];
  else if (count) [state, text] = ['pending', waiting + ' not synced'];
  else if (base) [state, text] = ['updated', 'Synced'];
  badge.dataset.state = state;
  badge.hidden = !state;
  badge.textContent = text;
  badge.title = needsSignIn ? 'Sign in' : 'Sync now';
  if ($('settingsDialog').open) showAccount();
}
$('fileState').onclick = () => {
  if (!CONFIG.CLIENT_ID) openSettings();
  else if (needsSignIn) signIn('select_account').catch(error => status('Could not start sign-in. ' + error.message));
  else sync();
};
$('syncNow').onclick = () => sync();
$('alertClose').onclick = () => { $('alert').hidden = true; $('alertText').textContent = ''; };
$('signIn').onclick = $('welcomeSignIn').onclick = () => {
  if (!CONFIG.CLIENT_ID) { status('This app is not connected to Microsoft yet. Add the Application (client) ID to config.js; see SETUP.md.'); return; }
  signIn('select_account').catch(error => status('Could not start sign-in. ' + error.message));
};
$('signOut').onclick = async () => {
  const count = pending.length;
  if (count && !confirm(count + ' change' + (count === 1 ? ' has' : 's have') + ' not reached OneDrive yet. ' +
    'They stay on this device and are saved after you sign in again. Sign out?')) return;
  localStorage.removeItem(AUTH_KEY);
  localStorage.removeItem(ACCOUNT_KEY);
  needsSignIn = true;
  lockNotes();
  if (pushSettings()) await pushUnsubscribe().catch(() => {});
  if (!count) {
    // Nothing is waiting, so remove the copy of the file from this device too.
    await store('readwrite', 'base', undefined).catch(() => {});
    base = null; book = null;
    for (const dialog of document.querySelectorAll('dialog')) if (dialog.open && dialog.id !== 'settingsDialog') dialog.close();
    render();
  }
  showSyncState();
  status(count ? 'Signed out. Your unsynced changes are kept on this device.' : 'Signed out. The copy of the file was removed from this device.');
};
addEventListener('online', () => { offline = false; scheduleSync(0); });
addEventListener('offline', () => { offline = true; showSyncState(); });
document.addEventListener('visibilitychange', () => {
  if (document.visibilityState === 'visible' && Date.now() - lastSync > 30000) scheduleSync(0);
});
setInterval(() => {
  // Others' notes and works show up within about a minute while the app is open.
  if (document.visibilityState !== 'visible' || syncing || needsSignIn) return;
  if (pending.length || Date.now() - lastSync > 55000) sync();
}, 20000);
async function start() {
  if ('serviceWorker' in navigator && location.protocol.startsWith('http')) {
    navigator.serviceWorker.register('sw.js').catch(() => {});
    navigator.serviceWorker.addEventListener('message', event => {
      if (event.data?.type === 'push') scheduleSync(0);
      if (event.data?.type === 'open' && book && ['notes', 'works', 'routines', 'schedules'].includes(event.data.view)) showView(event.data.view);
    });
  }
  const askedView = new URLSearchParams(location.search).get('view');
  if (askedView) {
    ui.view = askedView;
    history.replaceState(null, '', location.pathname);
  }
  if (!['notes', 'works', 'routines', 'schedules'].includes(ui.view)) ui.view = 'notes';
  let signInMessage = '';
  if (CONFIG.CLIENT_ID) {
    try { await finishSignIn(); } catch (error) { signInMessage = error.message; }
    if (!signInMessage && await renewSignInSilently()) { status('Renewing your Microsoft sign-in…'); return; }
  }
  needsSignIn = !localStorage.getItem(AUTH_KEY);
  if (!needsSignIn) await restoreVault();
  try {
    base = await store('readonly', 'base') ?? null;
    pending = await store('readonly', 'pending') ?? [];
  } catch {}
  if (base || pending.length) {
    try {
      const result = await withRebuildLock(() => rebuild(base?.bytes, pending));
      pending = result.kept;
      if (result.skipped.length) warn('Some changes kept on this device could not be applied: ' + result.skipped.join('; ') + '.');
      status(pending.length ? 'Opened the copy kept on this device with ' + pending.length + ' unsynced change' + (pending.length === 1 ? '' : 's') + '.' : '');
    } catch (error) {
      base = null;
      status('The copy kept on this device could not be opened. ' + error.message);
    }
  } else if (!CONFIG.CLIENT_ID) {
    status('');
    $('welcomeText').textContent = 'This app is not connected to Microsoft yet. Add the Application (client) ID to config.js; see SETUP.md.';
  } else status(needsSignIn ? '' : 'Connecting to OneDrive…');
  markFresh(ui.view);
  render();
  if (signInMessage) status(signInMessage);
  showSyncState();
  if (!myName() && (book || !needsSignIn)) openSettings(true);
  if (!needsSignIn) sync();
}
// Everything above ran: the page and this script belong together (see the check in index.html).
window.hhStarted = true;
start();

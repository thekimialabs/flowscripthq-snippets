/** @OnlyCurrentDoc */
const SOURCE_SHEET = 'Data';
const SPLIT_COLUMN_HEADER = 'Region';
const TAB_PREFIX = '';              // e.g. 'Split - ' to namespace the tabs
const DELETE_STALE_TABS = false;    // true: delete script-made tabs whose value vanished
const REGISTRY_KEY = 'splitSheetTabNames';

function splitSheetByColumn() {
  const lock = LockService.getDocumentLock() || LockService.getScriptLock();
  if (!lock.tryLock(30000)) {
    throw new Error('Another split run is already in progress. Try again in a minute.');
  }
  try {
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    const source = ss.getSheetByName(SOURCE_SHEET);
    if (!source) throw new Error('Source tab not found: ' + SOURCE_SHEET);

    const sourceRange = source.getDataRange();
    const values = sourceRange.getValues();
    const formats = sourceRange.getNumberFormats();
    if (values.length < 2) throw new Error('The source tab has a header but no data rows.');
    const header = values[0];

    const splitIndex = header.findIndex(function (h) {
      return String(h).trim().toLowerCase() === SPLIT_COLUMN_HEADER.trim().toLowerCase();
    });
    if (splitIndex === -1) {
      throw new Error('Split column header not found: ' + SPLIT_COLUMN_HEADER);
    }

    // Group rows by the split column value.
    const groups = new Map(); // normalised key -> {label, rows}
    for (let r = 1; r < values.length; r++) {
      const row = values[r];
      if (row.every(function (cell) { return cell === '' || cell === null; })) continue;
      const raw = row[splitIndex];
      const label = labelFor_(raw, ss);
      const isBlank = raw === '' || raw === null || raw === undefined ||
        (typeof raw === 'string' && raw.trim() === '');
      const key = isBlank ? '\u0000blank'
        : (raw instanceof Date ? 'date:' : typeof raw + ':') + label.toLowerCase();
      if (!groups.has(key)) {
        groups.set(key, { label: label, rows: [header], formats: [formats[0]] });
      }
      groups.get(key).rows.push(row);
      groups.get(key).formats.push(formats[r]);
    }

    if (groups.size === 0) throw new Error('No non-blank data rows found on the source tab.');

    const widths = header.map(function (_, i) { return source.getColumnWidth(i + 1); });
    const props = PropertiesService.getDocumentProperties();
    const owned = new Set(JSON.parse(props.getProperty(REGISTRY_KEY) || '[]'));
    const ownedLower = new Set(Array.from(owned, function (n) { return n.toLowerCase(); }));
    const existingByLower = new Map(ss.getSheets().map(function (s) {
      return [s.getName().toLowerCase(), s];
    }));
    const usedNames = new Set([SOURCE_SHEET.toLowerCase()]);
    const written = [];
    const plan = [];

    groups.forEach(function (group) {
      const tabName = uniqueTabName_(TAB_PREFIX + group.label, usedNames);
      usedNames.add(tabName.toLowerCase());
      const target = existingByLower.get(tabName.toLowerCase()) || null;
      if (target && !ownedLower.has(tabName.toLowerCase())) {
        throw new Error('Tab "' + target.getName() + '" already exists and was not created by ' +
          'this script, so it was not overwritten. Rename that tab, or set TAB_PREFIX.');
      }
      plan.push({ group: group, tabName: tabName, target: target });
    });

    const plannedRegistry = JSON.stringify(Array.from(new Set(
      [].concat(Array.from(owned), plan.map(function (i) { return i.tabName; })))));
    if (plannedRegistry.length > 8000) {
      throw new Error('Too many distinct values to track safely. Reduce the value set, ' +
        'or split into separate files per value instead.');
    }

    plan.forEach(function (item) {
      const group = item.group;
      const tabName = item.tabName;
      let target = item.target;
      if (!target) target = ss.insertSheet(tabName);

      target.clear();
      const outRange = target.getRange(1, 1, group.rows.length, header.length);
      outRange.setNumberFormats(group.formats);
      outRange.setValues(group.rows.map(function (row) {
        return row.map(function (cell) {
          return (typeof cell === 'string' && /^[=+\-@]/.test(cell)) ? "'" + cell : cell;
        });
      }));
      source.getRange(1, 1, 1, header.length)
        .copyTo(target.getRange(1, 1), { formatOnly: true });
      target.setFrozenRows(1);
      for (let c = 1; c <= header.length; c++) {
        target.setColumnWidth(c, widths[c - 1]);
      }
      written.push(tabName);
      props.setProperty(REGISTRY_KEY, JSON.stringify(Array.from(new Set(
        [].concat(Array.from(owned), written)))));
      Logger.log('%s: %s rows', tabName, group.rows.length - 1);
    });

    if (DELETE_STALE_TABS) {
      owned.forEach(function (name) {
        if (written.indexOf(name) === -1) {
          const stale = ss.getSheetByName(name);
          if (stale) ss.deleteSheet(stale);
        }
      });
    }
    props.setProperty(REGISTRY_KEY, JSON.stringify(DELETE_STALE_TABS
      ? written
      : Array.from(new Set([].concat(Array.from(owned), written)))));
    Logger.log('Split complete: %s tabs written.', written.length);
  } finally {
    lock.releaseLock();
  }
}

function labelFor_(value, ss) {
  if (value === '' || value === null || value === undefined) return '(blank)';
  if (value instanceof Date) {
    return Utilities.formatDate(value, ss.getSpreadsheetTimeZone(), 'yyyy-MM-dd');
  }
  const text = String(value).trim();
  return text === '' ? '(blank)' : text;
}

function uniqueTabName_(rawName, usedNames) {
  let base = rawName.replace(/[\/\\?\*\[\]:]/g, '-').trim();
  if (base === '') base = '(blank)';
  if (Array.from(base).length > 100) base = Array.from(base).slice(0, 100).join('').trim();
  let name = base;
  let n = 2;
  while (usedNames.has(name.toLowerCase())) {
    const suffix = ' (' + n + ')';
    name = Array.from(base).slice(0, 100 - suffix.length).join('').trim() + suffix;
    n++;
  }
  return name;
}

function onOpen() {
  SpreadsheetApp.getUi()
    .createMenu('Split tools')
    .addItem('Split by ' + SPLIT_COLUMN_HEADER, 'splitSheetByColumn')
    .addToUi();
}

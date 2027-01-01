const KEY = 'change-this-to-your-own-password';
const TAB = ''; // Optional: exact tab name, only if the app says several tabs match

function doPost(e) {
  const lock = LockService.getScriptLock();
  try {
    const body = JSON.parse(e.postData.contents);
    if (body.key !== KEY) return reply({ error: 'Wrong password' });
    lock.waitLock(20000);
    const results = (body.entries || []).map(function (x) {
      try { addEntry(x); return { id: x.id, ok: true }; }
      catch (err) { return { id: x.id, ok: false, error: err.message }; }
    });
    return reply({ results: results, options: readOptions() });
  } catch (err) {
    return reply({ error: err.message });
  } finally {
    lock.releaseLock();
  }
}

function reply(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

// Finds the month title (e.g. "JANUARY 6000") and the Date header under it
function findBlock(year, month) {
  const name = ['JANUARY','FEBRUARY','MARCH','APRIL','MAY','JUNE','JULY','AUGUST','SEPTEMBER','OCTOBER','NOVEMBER','DECEMBER'][month - 1];
  const found = [];
  SpreadsheetApp.getActive().getSheets().forEach(function (sheet) {
    if (TAB && sheet.getName() !== TAB) return;
    const v = sheet.getDataRange().getDisplayValues();
    for (let r = 0; r < v.length; r++) {
      for (let c = 0; c < v[r].length; c++) {
        if (v[r][c].trim().toUpperCase().split(/\s+/)[0] !== name) continue;
        for (let h = r + 1; h <= r + 4 && h < v.length; h++) {
          if (v[h][c].trim().toLowerCase() === 'date' && /^item/i.test((v[h][c + 1] || '').trim())) {
            found.push({ sheet: sheet, values: v, row: h, col: c });
            return;
          }
        }
      }
    }
  });
  const sameYear = found.filter(function (b) { return b.sheet.getName().indexOf(String(year)) > -1; });
  const list = sameYear.length ? sameYear : found;
  if (!list.length) throw new Error('No ' + name + ' table found in the sheet');
  if (list.length > 1) throw new Error('Several tabs have ' + name + '. Set TAB in the script');
  return list[0];
}

function addEntry(x) {
  const p = x.date.split('-').map(Number);
  const b = findBlock(p[0], p[1]);
  const first = b.row + 1; // zero-based
  const tag = 'app:' + x.id;
  const count = b.values.length - first;
  if (count > 0) {
    const notes = b.sheet.getRange(first + 1, b.col + 1, count, 1).getNotes();
    if (notes.some(function (n) { return n[0] === tag; })) return; // already added
  }
  let r = first;
  while (r < b.values.length && (b.values[r][b.col + 1] || b.values[r][b.col + 2])) r++;
  if (r + 1 > b.sheet.getMaxRows()) b.sheet.insertRowAfter(b.sheet.getMaxRows());
  const d = p[2];
  const suffix = (d > 3 && d < 21) ? 'th' : ['th', 'st', 'nd', 'rd'][d % 10] || 'th';
  const item = /^[=+\-@]/.test(x.item) ? "'" + x.item : x.item;
  b.sheet.getRange(r + 1, b.col + 1, 1, 5).setValues([[d + suffix, item, Number(x.amount), x.from, x.category]]);
  b.sheet.getRange(r + 1, b.col + 1).setNote(tag);
}

// Reads your dropdown choices so the app matches the sheet
function readOptions() {
  try {
    const now = new Date();
    const b = findBlock(now.getFullYear(), now.getMonth() + 1);
    const list = function (col) {
      const rule = b.sheet.getRange(b.row + 2, col).getDataValidation();
      if (!rule) return [];
      const type = rule.getCriteriaType();
      const v = rule.getCriteriaValues()[0];
      if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_LIST) return v;
      if (type === SpreadsheetApp.DataValidationCriteria.VALUE_IN_RANGE)
        return v.getDisplayValues().map(function (r) { return r[0]; }).filter(String);
      return [];
    };
    return { from: list(b.col + 4), category: list(b.col + 5) };
  } catch (err) {
    return null;
  }
}

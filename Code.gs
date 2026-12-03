/**
 * Habit Garden: saves each month's ticks, intention and notes,
 * and brings them back when you change the Month or Year dropdown.
 * Paste this whole file into Extensions > Apps Script, then press Save.
 *
 * - A tick writes only the cell you changed.
 * - Switching months saves the month that was on screen (so nothing is ever
 *   lost, even if a tick's save was skipped), then loads the new month.
 * - Months you only look at (no ticks or notes) are not saved.
 * - Every month is saved in one block of 12 rows at the top of the Data tab,
 *   overwritten in place, so the Year overview always finds it.
 */
var TRACKER = 'Tracker';
var DATA = 'Data';
var MONTHS = ['January','February','March','April','May','June',
              'July','August','September','October','November','December'];

// Tracker layout (1-based rows / columns)
var MONTH_ROW = 3, MONTH_C1 = 23, MONTH_C2 = 27;   // W3:AA3
var YEAR_C1 = 31, YEAR_C2 = 33;                     // AE3:AG3
var STATE_ROW = 4, STATE_COL = 41;                  // AO4: month shown on screen ("2026-11")
var GRID_R1 = 15, GRID_C1 = 5;                      // E15
var HABITS = 10, DAYS = 31;                         // E15:AI24
var TEXT_ROW = 38, INT_COL = 23, NOTES_COL = 33;    // W38 (intention), AG38 (notes)
var BLOCK = HABITS + 2;                             // 10 habits + intention + notes
var WIDTH = 3 + DAYS;                               // Year, Month, Habit, 31 days

function onEdit(e) {
  if (!e || !e.range) return;
  var r = e.range;
  var sh = r.getSheet();
  if (sh.getName() !== TRACKER) return;

  var r1 = r.getRow(), r2 = r.getLastRow(), c1 = r.getColumn(), c2 = r.getLastColumn();
  var monthHit = hit_(r1, r2, c1, c2, MONTH_ROW, MONTH_ROW, MONTH_C1, MONTH_C2);
  var yearHit = hit_(r1, r2, c1, c2, MONTH_ROW, MONTH_ROW, YEAR_C1, YEAR_C2);
  var gridHit = hit_(r1, r2, c1, c2, GRID_R1, GRID_R1 + HABITS - 1, GRID_C1, GRID_C1 + DAYS - 1);
  var textHit = hit_(r1, r2, c1, c2, TEXT_ROW, TEXT_ROW, INT_COL, INT_COL) ||
                hit_(r1, r2, c1, c2, TEXT_ROW, TEXT_ROW, NOTES_COL, NOTES_COL);
  if (!monthHit && !yearHit && !gridHit && !textHit) return;

  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(25000)) return;
  try {
    // One read: Month (W3), Year (AE3) and the month on screen (AO4).
    var top = sh.getRange(MONTH_ROW, MONTH_C1, 2, STATE_COL - MONTH_C1 + 1).getValues();
    var m = monthNum_(top[0][0]);
    var y = Number(top[0][YEAR_C1 - MONTH_C1]);
    var shown = parseKey_(top[1][STATE_COL - MONTH_C1]);
    var d = SpreadsheetApp.getActive().getSheetByName(DATA);
    var info = readData_(d);

    if (monthHit || yearHit) {
      // Work out which month was on screen before this change.
      var old = shown;
      if (!old && e.oldValue !== undefined) {
        old = { y: yearHit ? Number(e.oldValue) : y, m: monthHit ? monthNum_(e.oldValue) : m };
      }
      // Save it from the screen, so its ticks are always complete.
      if (old && old.y && old.m && !(old.y === y && old.m === m)) {
        saveAll_(sh, d, info, old.y, old.m, true);
        info = readData_(d);
      }
      if (m && y) {
        load_(sh, d, info, y, m);
        sh.getRange(STATE_ROW, STATE_COL).setValue(key_(y, m));
      }
      return;
    }

    if (!m || !y) return;
    if (!shown || shown.y !== y || shown.m !== m) {
      sh.getRange(STATE_ROW, STATE_COL).setValue(key_(y, m));
    }
    var start = findBlock_(info.keys, y, m);
    if (!start) { saveAll_(sh, d, info, y, m); return; }

    if (gridHit) {
      // Write only the part of the grid that changed.
      var gr1 = Math.max(r1, GRID_R1), gr2 = Math.min(r2, GRID_R1 + HABITS - 1);
      var gc1 = Math.max(c1, GRID_C1), gc2 = Math.min(c2, GRID_C1 + DAYS - 1);
      var vals;
      if (r1 === r2 && c1 === c2 && e.value !== undefined) {
        vals = [[String(e.value).toUpperCase() === 'TRUE']];
      } else {
        vals = sh.getRange(gr1, gc1, gr2 - gr1 + 1, gc2 - gc1 + 1).getValues()
          .map(function (row) { return row.map(function (v) { return v === true; }); });
      }
      d.getRange(start + (gr1 - GRID_R1), 4 + (gc1 - GRID_C1), vals.length, vals[0].length).setValues(vals);
    }
    if (textHit) {
      var t = sh.getRange(TEXT_ROW, INT_COL, 1, NOTES_COL - INT_COL + 1).getValues()[0];
      d.getRange(start + HABITS, 4, 2, 1).setValues([[t[0]], [t[NOTES_COL - INT_COL]]]);
    }
  } finally {
    lock.releaseLock();
  }
}

/** Run once from the editor if you want to save the month on screen right now. */
function saveCurrentMonth() {
  var ss = SpreadsheetApp.getActive();
  var sh = ss.getSheetByName(TRACKER), d = ss.getSheetByName(DATA);
  var top = sh.getRange(MONTH_ROW, MONTH_C1, 1, YEAR_C1 - MONTH_C1 + 1).getValues()[0];
  var m = monthNum_(top[0]), y = Number(top[YEAR_C1 - MONTH_C1]);
  if (m && y) {
    saveAll_(sh, d, readData_(d), y, m);
    sh.getRange(STATE_ROW, STATE_COL).setValue(key_(y, m));
  }
}

function hit_(r1, r2, c1, c2, a1, a2, b1, b2) {
  return r1 <= a2 && a1 <= r2 && c1 <= b2 && b1 <= c2;
}

function monthNum_(v) {
  var i = MONTHS.indexOf(String(v).trim());
  return i < 0 ? 0 : i + 1;
}

function key_(y, m) { return y + '-' + m; }

function parseKey_(v) {
  var p = String(v || '').split('-');
  var y = Number(p[0]), m = Number(p[1]);
  return (y > 1900 && m >= 1 && m <= 12) ? { y: y, m: m } : null;
}

/**
 * Year / Month keys of every Data row, plus the last row that holds data.
 * Reads column A:B only, so the Done formula in column AI can't confuse it.
 */
function readData_(d) {
  var max = d.getMaxRows();
  if (max < 2) return { keys: [], last: 1 };
  var keys = d.getRange(2, 1, max - 1, 2).getValues();
  var last = 1;
  for (var i = keys.length - 1; i >= 0; i--) {
    if (keys[i][0] !== '' && keys[i][0] !== null) { last = i + 2; break; }
  }
  return { keys: keys.slice(0, last - 1), last: last };
}

/** First Data row of this month's 12-row block, if it is saved and in one piece. */
function findBlock_(keys, y, m) {
  for (var i = 0; i < keys.length; i++) {
    if (Number(keys[i][0]) === y && Number(keys[i][1]) === m) {
      for (var k = 0; k < BLOCK; k++) {
        var row = keys[i + k];
        if (!row || Number(row[0]) !== y || Number(row[1]) !== m) return null;
      }
      return i + 2;
    }
  }
  return null;
}

/** Saves the whole month on screen as one 12-row block. */
function saveAll_(sh, d, info, y, m, skipIfEmpty) {
  var grid = sh.getRange(GRID_R1, GRID_C1, HABITS, DAYS).getValues();
  var t = sh.getRange(TEXT_ROW, INT_COL, 1, NOTES_COL - INT_COL + 1).getValues()[0];
  var start = findBlock_(info.keys, y, m);
  // Don't create a saved month for one you only looked at (no ticks, no notes).
  if (skipIfEmpty && !start && String(t[0]) === '' && String(t[NOTES_COL - INT_COL]) === '' &&
      !grid.some(function (row) { return row.some(function (v) { return v === true; }); })) return;
  var rows = [];
  for (var h = 0; h < HABITS; h++) {
    rows.push([y, m, h + 1].concat(grid[h].map(function (v) { return v === true; })));
  }
  var blank = [];
  for (var k = 0; k < DAYS - 1; k++) blank.push('');
  rows.push([y, m, 'intention', t[0]].concat(blank));
  rows.push([y, m, 'notes', t[NOTES_COL - INT_COL]].concat(blank));

  if (start) {                      // overwrite in place
    d.getRange(start, 1, BLOCK, WIDTH).setValues(rows);
    return;
  }
  // Remove any broken pieces of this month, then add it right after the last saved row.
  var removed = 0;
  for (var i = info.keys.length - 1; i >= 0; i--) {
    if (Number(info.keys[i][0]) === y && Number(info.keys[i][1]) === m) { d.deleteRow(i + 2); removed++; }
  }
  var at = info.last - removed + 1;
  if (at + BLOCK - 1 > d.getMaxRows()) d.insertRowsAfter(d.getMaxRows(), 120);
  d.getRange(at, 1, BLOCK, WIDTH).setValues(rows);
}

/** Puts a saved month back on the Tracker, or a clean month if nothing is saved. */
function load_(sh, d, info, y, m) {
  var grid = [], intention = '', notes = '';
  for (var h = 0; h < HABITS; h++) {
    var row = [];
    for (var c = 0; c < DAYS; c++) row.push(false);
    grid.push(row);
  }
  var start = findBlock_(info.keys, y, m);
  if (start) {
    var vals = d.getRange(start, 1, BLOCK, WIDTH).getValues();
    for (var i = 0; i < vals.length; i++) {
      var v = vals[i];
      if (v[2] === 'intention') intention = v[3];
      else if (v[2] === 'notes') notes = v[3];
      else if (v[2] >= 1 && v[2] <= HABITS) {
        grid[v[2] - 1] = v.slice(3, WIDTH).map(function (x) { return x === true; });
      }
    }
  }
  sh.getRange(GRID_R1, GRID_C1, HABITS, DAYS).setValues(grid);
  sh.getRange(TEXT_ROW, INT_COL).setValue(intention);
  sh.getRange(TEXT_ROW, NOTES_COL).setValue(notes);
}

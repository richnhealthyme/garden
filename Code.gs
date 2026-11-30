/**
 * Habit Garden: saves each month's ticks, intention and notes,
 * and brings them back when you change the Month or Year dropdown.
 * Paste this whole file into Extensions > Apps Script, then press Save.
 *
 * Fast version: a tick writes only the cell you changed, and switching
 * months does a single read of the saved data and a single write of the grid.
 */
var TRACKER = 'Tracker';
var DATA = 'Data';
var MONTHS = ['January','February','March','April','May','June',
              'July','August','September','October','November','December'];

// Tracker layout (1-based rows / columns)
var MONTH_ROW = 3, MONTH_C1 = 23, MONTH_C2 = 27;   // W3:AA3
var YEAR_ROW = 3,  YEAR_C1 = 31,  YEAR_C2 = 33;    // AE3:AG3
var GRID_R1 = 15, GRID_C1 = 5;                      // E15
var HABITS = 10, DAYS = 31;                         // E15:AI24
var INTENTION = 'W38', NOTES = 'AG38';
var INT_ROW = 38, INT_COL = 23, NOTES_COL = 33;
var BLOCK = HABITS + 2;                             // 10 habits + intention + notes
var WIDTH = 3 + DAYS;                               // Year, Month, Habit, 31 days

function onEdit(e) {
  if (!e || !e.range) return;
  var r = e.range;
  var sh = r.getSheet();
  if (sh.getName() !== TRACKER) return;

  var r1 = r.getRow(), r2 = r.getLastRow(), c1 = r.getColumn(), c2 = r.getLastColumn();
  var monthHit = hit_(r1, r2, c1, c2, MONTH_ROW, MONTH_ROW, MONTH_C1, MONTH_C2);
  var yearHit = hit_(r1, r2, c1, c2, YEAR_ROW, YEAR_ROW, YEAR_C1, YEAR_C2);
  var gridHit = hit_(r1, r2, c1, c2, GRID_R1, GRID_R1 + HABITS - 1, GRID_C1, GRID_C1 + DAYS - 1);
  var textHit = hit_(r1, r2, c1, c2, INT_ROW, INT_ROW, INT_COL, INT_COL) ||
                hit_(r1, r2, c1, c2, INT_ROW, INT_ROW, NOTES_COL, NOTES_COL);
  if (!monthHit && !yearHit && !gridHit && !textHit) return;

  var lock = LockService.getDocumentLock();
  if (!lock.tryLock(10000)) return;
  try {
    // One read for both dropdowns (W3 .. AE3).
    var top = sh.getRange(MONTH_ROW, MONTH_C1, 1, YEAR_C1 - MONTH_C1 + 1).getValues()[0];
    var m = monthNum_(top[0]);
    var y = Number(top[YEAR_C1 - MONTH_C1]);
    var d = SpreadsheetApp.getActive().getSheetByName(DATA);
    var keys = readKeys_(d);

    if (monthHit || yearHit) {
      // Ticks are saved the moment you make them, so only rescue a month that
      // was never saved (for example, ticks made before this script was added).
      if (e.oldValue !== undefined) {
        var oldM = monthHit ? monthNum_(e.oldValue) : m;
        var oldY = yearHit ? Number(e.oldValue) : y;
        if (oldM && oldY && !findBlock_(keys, oldY, oldM)) {
          saveAll_(sh, d, keys, oldY, oldM);
          keys = readKeys_(d);
        }
      }
      if (m && y) load_(sh, d, keys, y, m);
      return;
    }

    if (!m || !y) return;
    var b = findBlock_(keys, y, m);
    if (!b) { saveAll_(sh, d, keys, y, m); return; }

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
      d.getRange(b.start + (gr1 - GRID_R1), 4 + (gc1 - GRID_C1), vals.length, vals[0].length).setValues(vals);
    }
    if (textHit) {
      d.getRange(b.start + HABITS, 4).setValue(sh.getRange(INTENTION).getValue());
      d.getRange(b.start + HABITS + 1, 4).setValue(sh.getRange(NOTES).getValue());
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
  if (m && y) saveAll_(sh, d, readKeys_(d), y, m);
}

function hit_(r1, r2, c1, c2, a1, a2, b1, b2) {
  return r1 <= a2 && a1 <= r2 && c1 <= b2 && b1 <= c2;
}

function monthNum_(v) {
  var i = MONTHS.indexOf(String(v).trim());
  return i < 0 ? 0 : i + 1;
}

/** Year / Month columns of every saved row, read in one call. */
function readKeys_(d) {
  var last = d.getLastRow();
  if (last < 2) return [];
  return d.getRange(2, 1, last - 1, 2).getValues();
}

/** First Data row of this month's 12-row block, if it is saved and in one piece. */
function findBlock_(keys, y, m) {
  for (var i = 0; i < keys.length; i++) {
    if (Number(keys[i][0]) === y && Number(keys[i][1]) === m) {
      for (var k = 0; k < BLOCK; k++) {
        var row = keys[i + k];
        if (!row || Number(row[0]) !== y || Number(row[1]) !== m) return null;
      }
      return {start: i + 2};
    }
  }
  return null;
}

/** Saves the whole month on screen as one 12-row block. */
function saveAll_(sh, d, keys, y, m) {
  var grid = sh.getRange(GRID_R1, GRID_C1, HABITS, DAYS).getValues();
  var intention = sh.getRange(INTENTION).getValue();
  var notes = sh.getRange(NOTES).getValue();
  var rows = [];
  for (var h = 0; h < HABITS; h++) {
    rows.push([y, m, h + 1].concat(grid[h].map(function (v) { return v === true; })));
  }
  var blank = [];
  for (var k = 0; k < DAYS - 1; k++) blank.push('');
  rows.push([y, m, 'intention', intention].concat(blank));
  rows.push([y, m, 'notes', notes].concat(blank));

  // Remove any broken pieces of this month first.
  for (var i = keys.length - 1; i >= 0; i--) {
    if (Number(keys[i][0]) === y && Number(keys[i][1]) === m) d.deleteRow(i + 2);
  }
  var at = d.getLastRow() + 1;
  if (at + BLOCK - 1 > d.getMaxRows()) d.insertRowsAfter(d.getMaxRows(), 200);
  d.getRange(at, 1, BLOCK, WIDTH).setValues(rows);
}

/** Puts a saved month back on the Tracker, or a clean month if nothing is saved. */
function load_(sh, d, keys, y, m) {
  var grid = [], intention = '', notes = '';
  for (var h = 0; h < HABITS; h++) {
    var row = [];
    for (var c = 0; c < DAYS; c++) row.push(false);
    grid.push(row);
  }
  var b = findBlock_(keys, y, m);
  if (b) {
    var vals = d.getRange(b.start, 1, BLOCK, WIDTH).getValues();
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
  sh.getRange(INTENTION).setValue(intention);
  sh.getRange(NOTES).setValue(notes);
}

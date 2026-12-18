/**
 * Last week for the Stock Count page.
 *
 * The page calls  <web app URL>?before=YYYY-MM-DD  and expects the newest "Stock dd-mm-yyyy" tab
 * dated before that day. Without this, the script only answers {ok:true, ready:true} and
 * "Update last week" can't get any numbers.
 *
 * How to install:
 *  1. Open BV Stock_Count_Owner > Extensions > Apps Script.
 *  2. Replace your existing doGet function with everything below (keep your doPost as it is).
 *  3. Deploy > Manage deployments > edit (pencil) the current web app > Version: "New version" > Deploy.
 *     (Editing the existing deployment keeps the same URL, so the page needs no change.)
 *
 * Columns are found by their header text (Cans, Bottles, Boxes, Bags, Grams, Pieces), so it works
 * wherever those columns sit in the tab.
 */
function doGet(e) {
  var before = e && e.parameter && e.parameter.before;
  if (!before) return stockJson_({ ok: true, ready: true });
  if (!/^\d{4}-\d{2}-\d{2}$/.test(before)) return stockJson_({ ok: false, error: 'bad date' });
  try {
    return stockJson_(stockLastWeek_(SpreadsheetApp.getActiveSpreadsheet(), before));
  } catch (err) {
    return stockJson_({ ok: false, error: String(err && err.message || err) });
  }
}

// The page reads these letters: D Cans, E Bottles, F Boxes, G Bags, H Grams, I Pieces.
var STOCK_UNIT_LETTER_ = { cans: 'D', bottles: 'E', boxes: 'F', bags: 'G', grams: 'H', pieces: 'I' };

function stockLastWeek_(ss, before) {
  // newest "Stock dd-mm-yyyy" tab strictly before the count date
  var best = null, bestDate = '';
  ss.getSheets().forEach(function (sh) {
    var m = /^\s*Stock\s+(\d{1,2})-(\d{1,2})-(\d{4})\s*$/i.exec(sh.getName());
    if (!m) return;
    var d = m[3] + '-' + ('0' + m[2]).slice(-2) + '-' + ('0' + m[1]).slice(-2);
    if (d < before && d > bestDate) { best = sh; bestDate = d; }
  });
  if (!best) return { ok: true, tab: null };

  var values = best.getDataRange().getValues();
  // header row: the first row that has a "Cans" cell
  var hr = -1;
  for (var r = 0; r < values.length && hr < 0; r++) {
    for (var c = 0; c < values[r].length; c++) {
      if (stockLabel_(values[r][c]) === 'cans') { hr = r; break; }
    }
  }
  if (hr < 0) return { ok: false, error: 'no "Cans" header in ' + best.getName() };

  var head = values[hr].map(stockLabel_);
  var unitCol = {}, nameCol = -1, packCol = -1;
  head.forEach(function (h, c) {
    if (STOCK_UNIT_LETTER_[h] && !(h in unitCol)) unitCol[h] = c;          // first of each unit only
    if (nameCol < 0 && /^(item|items|item name|name)$/.test(h)) nameCol = c;
    if (packCol < 0 && /pack|full/.test(h)) packCol = c;
  });
  var firstUnit = Math.min.apply(null, Object.keys(unitCol).map(function (k) { return unitCol[k]; }));

  var items = {}, packs = {};
  for (var i = hr + 1; i < values.length; i++) {
    var row = values[i], name = '';
    if (nameCol >= 0) name = String(row[nameCol]).trim();
    else for (var k = 0; k < firstUnit && !name; k++) if (typeof row[k] === 'string') name = row[k].trim();
    if (!name || stockLabel_(name) === 'cans') continue;                   // blank rows, repeated headers
    var out = {};
    for (var u in unitCol) {
      var v = row[unitCol[u]];
      if (typeof v === 'number' && isFinite(v)) out[STOCK_UNIT_LETTER_[u]] = v;
    }
    if (!(name in items)) items[name] = out;
    if (packCol >= 0 && typeof row[packCol] === 'number' && row[packCol] > 0) packs[name] = row[packCol];
  }
  return { ok: true, tab: best.getName(), date: bestDate, items: items, packs: packs };
}

function stockLabel_(v) { return String(v == null ? '' : v).trim().toLowerCase(); }

function stockJson_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

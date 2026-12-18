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
// header text -> unit, also accepting singular forms ("Can", "Gram")
var STOCK_UNIT_ALIAS_ = { can: 'cans', bottle: 'bottles', box: 'boxes', bag: 'bags', gram: 'grams', g: 'grams', piece: 'pieces', pcs: 'pieces' };
function stockUnit_(h) { return STOCK_UNIT_LETTER_[h] ? h : (STOCK_UNIT_ALIAS_[h] || ''); }
// a cell as a number: real numbers, or text like "12" / " 3.5 "; anything else is blank
function stockNum_(v) {
  if (typeof v === 'number') return isFinite(v) ? v : null;
  var t = String(v == null ? '' : v).trim();
  if (!t || !/^-?\d+(\.\d+)?$/.test(t)) return null;
  return Number(t);
}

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
      if (stockUnit_(stockLabel_(values[r][c])) === 'cans') { hr = r; break; }
    }
  }
  if (hr < 0) return { ok: false, error: 'no "Cans" header in ' + best.getName() };

  var head = values[hr].map(stockLabel_);
  var unitCol = {}, nameCol = -1, packCol = -1;
  head.forEach(function (h, c) {
    var u = stockUnit_(h);
    if (u && !(u in unitCol)) unitCol[u] = c;                              // first of each unit only
    if (nameCol < 0 && /^(item|items|item name|name)$/.test(h)) nameCol = c;
    if (packCol < 0 && /pack/.test(h) && !/last|used|week/.test(h)) packCol = c;
  });
  var firstUnit = Math.min.apply(null, Object.keys(unitCol).map(function (k) { return unitCol[k]; }));

  var items = {}, packs = {};
  for (var i = hr + 1; i < values.length; i++) {
    var row = values[i], name = '';
    if (nameCol >= 0) name = String(row[nameCol] == null ? '' : row[nameCol]).trim();
    else for (var k = 0; k < firstUnit && !name; k++) if (typeof row[k] === 'string') name = row[k].trim();
    var lab = stockLabel_(name);
    if (!name || stockUnit_(lab) || /^(item|items|item name|name)$/.test(lab)) continue;   // blank rows, repeated headers
    var out = {};
    for (var u in unitCol) {
      var v = stockNum_(row[unitCol[u]]);
      if (v !== null) out[STOCK_UNIT_LETTER_[u]] = v;
    }
    // duplicate names: keep the first row that has numbers
    if (!(name in items) || (!Object.keys(items[name]).length && Object.keys(out).length)) items[name] = out;
    var pk = packCol >= 0 ? stockNum_(row[packCol]) : null;
    if (pk && pk > 0 && !(name in packs)) packs[name] = pk;
  }
  return { ok: true, tab: best.getName(), date: bestDate, items: items, packs: packs };
}

function stockLabel_(v) { return String(v == null ? '' : v).trim().toLowerCase(); }

function stockJson_(o) {
  return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON);
}

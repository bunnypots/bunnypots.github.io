/* ============================================================ sacks → per-kilo stock */
/* When a per-kilo item is down to 1 kg or less (or negative) and a sack is on record, one sack is taken
 * off stock and its kilos are added to the per-kilo item at the same cost, as a zero-total expense in
 * QuickBooks (the same entry staff used to make by hand).
 * "Sacks" tab: the list and the on/off tick box (B1). "Sack log" tab: every sack opened.
 * Separate from the order code: nothing here changes orders or invoices. */

var SACK_TAB = 'Sacks', SACK_LOG = 'Sack log', SACK_FIRST = 4;       // the list starts on row 4
var SACK_LOW_KG = 1;                                               // open a sack at this many kilos or less
var SACK_ACCOUNT = '29', SACK_PAYEE = '1184', SACK_PAYMETHOD = '5';  // "Cash and cash equivalents", "Bunnypot's Pet Shop", as in the manual entries
var SACK_MAX = 15;                                                 // most sacks opened in one check
var SACK_COLS = ['Per-kilo item', 'Sack', 'Kilos per sack', 'Use', 'Open 1 now', 'Status', 'Per-kilo ID', 'Sack ID'];
var SACK_LOG_COLS = ['Date', 'Per-kilo item', 'Sack', 'Kilos added', 'Kilos before', 'Kilos after', 'Sacks left', 'How', 'QuickBooks ID', 'Sack cost'];
var SACK_KG = { 'Beefpro Adult 22.73kg': 22.5, 'Beefpro Puppy 22.73kg': 22.5 };   // kilos used when different from the name
var SACK_SPECIAL = {                                               // names that do not match by themselves
  'Powercat Adult 1kg': ['Powercat Adult-Tuna 8kg', 'Powercat Adult-Fish 8kg'],
  'Nutrichunks Adult Maintenance 1kg': ['Nutrichunks Adult M 10kg', 'Nutrichunks Adult M 20kg'],
  'Aozi Cat for All Ages - Organic 1kg': ['Aozi Cat for All Ages 20kg'],
  'Cuties Catz Tuna and Shrimp 1kg': ['Cuties Catz Tuna Shrimp 22kg'],
  'Integra 3000': ['Integra 3000 50kg']
};

function sackItems_() {
  var items = [], start = 1, page;
  do {
    page = qboQuery_("select * from Item where Type = 'Inventory' startposition " + start + ' maxresults 1000').Item || [];
    items = items.concat(page); start += 1000;
  } while (page.length === 1000);
  return items;
}

/** Matches every per-kilo food item with its sacks: [per-kilo item, sack item, kilos]. */
function sackPairs_(items) {
  var clean = function (s) { return String(s).trim().replace(/\s+/g, ' '); }, byName = {}, pairs = [];
  items.forEach(function (i) { byName[clean(i.Name)] = i; });
  var kg = function (n) { var m = clean(n).match(/(\d+(?:\.\d+)?)\s?kg$/i); return m ? Number(m[1]) : 0; };
  var base = function (n) { return clean(n).replace(/\s*\d+(?:\.\d+)?\s?kg$/i, '').replace(/\s+bag$/i, '').toLowerCase(); };
  items.forEach(function (k) {
    var name = clean(k.Name), special = SACK_SPECIAL[name];
    if (!special && !(kg(name) === 1 && (/dry food/i.test(k.FullyQualifiedName || '') || /^african mix/i.test(name)))) return;
    var sacks = special ? special.map(function (n) { return byName[n]; }).filter(Boolean)
      : items.filter(function (s) { return kg(s.Name) > 1 && base(s.Name) === base(name); });
    sacks.sort(function (a, b) { return kg(a.Name) - kg(b.Name); }).forEach(function (s) { pairs.push([k, s, SACK_KG[clean(s.Name)] || kg(s.Name)]); });
  });
  return pairs.sort(function (a, b) { return clean(a[0].Name).localeCompare(clean(b[0].Name)) || a[2] - b[2]; });
}

/** Run once from the editor. Makes the two tabs and the schedule. Opening sacks stays OFF until B1 is ticked. */
function sacksSetup() {
  var ss = ss_(), sh = ss.getSheetByName(SACK_TAB);
  if (!sh) {
    var pairs = sackPairs_(sackItems_());
    sh = ss.insertSheet(SACK_TAB);
    sh.getRange('A1:C1').setValues([['Open sacks automatically', false, 'Tick to turn on. Opens 1 sack when the per-kilo item is down to ' + SACK_LOW_KG + ' kg or less. Untick to stop.']]);
    sh.getRange('A1:B1').setFontWeight('bold').setBackground('#fff5e6');
    sh.getRange('B1').insertCheckboxes();
    sh.getRange('A2').setValue('Last check');
    sh.getRange(SACK_FIRST - 1, 1, 1, SACK_COLS.length).setValues([SACK_COLS]).setFontWeight('bold').setBackground('#fff5e6');
    if (pairs.length) {
      sh.getRange(SACK_FIRST, 1, pairs.length, SACK_COLS.length).setValues(pairs.map(function (p) { return [p[0].Name, p[1].Name, p[2], true, false, '', String(p[0].Id), String(p[1].Id)]; }));
      sh.getRange(SACK_FIRST, 4, pairs.length, 2).insertCheckboxes();
    }
    sh.setFrozenRows(SACK_FIRST - 1);
    [270, 250, 100, 60, 90, 330, 80, 80].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  }
  if (!ss.getSheetByName(SACK_LOG)) makeSheet_(ss, SACK_LOG, SACK_LOG_COLS, [150, 260, 240, 90, 90, 90, 80, 90, 170]);
  ScriptApp.getProjectTriggers().forEach(function (t) { if (/^(sacksCheck|onSackEdit)$/.test(t.getHandlerFunction())) ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('sacksCheck').timeBased().everyMinutes(30).create();
  ScriptApp.newTrigger('onSackEdit').forSpreadsheet(SHEET_ID).onEdit().create();
  return sacksCheck();
}

function sackRows_(sh) {
  var n = sh.getLastRow() - SACK_FIRST + 1;
  return n < 1 ? [] : sh.getRange(SACK_FIRST, 1, n, SACK_COLS.length).getValues().map(function (r, i) {
    return { row: SACK_FIRST + i, kilo: String(r[0]), sack: String(r[1]), kg: Number(r[2]), use: r[3] === true, kid: String(r[6]), sid: String(r[7]) };
  }).filter(function (r) { return r.kid && r.sid && r.kg > 0; });
}

function sackQty_(id) { return Math.round(Number(qboGet_('item/' + id).Item.QtyOnHand) * 1000) / 1000; }

/** What each item is worth in QuickBooks now: { item ID: { qty, value } }, from the Inventory Valuation Summary. */
function sackCosts_() {
  var rep = qboGet_('reports/InventoryValuationSummary?report_date=' + Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd')), out = {};
  var titles = rep.Columns.Column.map(function (c) { return String(c.ColTitle).toLowerCase(); });
  var q = titles.indexOf('qty'), v = titles.indexOf('asset value');
  if (q < 0 || v < 0) throw new Error('The QuickBooks valuation report has changed. Nothing was opened.');
  (function walk(rows) {
    (rows || []).forEach(function (r) {
      if (r.ColData && r.ColData[0].id) out[r.ColData[0].id] = { qty: num_(r.ColData[q].value), value: num_(r.ColData[v].value) };
      if (r.Rows) walk(r.Rows.Row);
    });
  })((rep.Rows || {}).Row);
  return out;
}

/** Opens one sack in QuickBooks. Stock is read again right before, so a sack is never opened twice by mistake.
 *  The kilos go in at exactly the cost of the sack taken out, so inventory value and cost of sales do not change. */
function openSack_(r, how, costs) {
  var k = sackQty_(r.kid), item = qboGet_('item/' + r.sid).Item, s = Number(item.QtyOnHand);
  if (!(s >= 1) || (how === 'Automatic' && k > SACK_LOW_KG)) return null;
  var c = costs[r.sid], cost = c && c.qty > 0 ? Math.round(c.value / c.qty * 100) / 100 : 0, listed = Number(item.PurchaseCost) || 0;
  if (!(cost > 0) || (listed && Math.abs(cost - listed) > listed * 0.5)) throw new Error('sack cost looks wrong (' + cost + '). Not opened.');
  var line = function (id, name, qty, rate, amount) {
    return { Description: name, Amount: amount, DetailType: 'ItemBasedExpenseLineDetail',
             ItemBasedExpenseLineDetail: { ItemRef: { value: id }, Qty: qty, UnitPrice: rate, BillableStatus: 'NotBillable', TaxCodeRef: { value: 'NON' } } };
  };
  var now = new Date();
  var p = qboCall_('post', 'purchase', {
    PaymentType: 'Cash', AccountRef: { value: SACK_ACCOUNT }, PaymentMethodRef: { value: SACK_PAYMETHOD }, EntityRef: { value: SACK_PAYEE, type: 'Vendor' },
    TxnDate: Utilities.formatDate(now, TZ, 'yyyy-MM-dd'), DocNumber: 'SACK-' + Utilities.formatDate(now, TZ, 'yyMMdd-HHmmss'), PrivateNote: 'Opened 1 sack - ' + r.sack,
    Line: [line(r.sid, r.sack, -1, cost, -cost), line(r.kid, r.kilo, r.kg, Math.round(cost / r.kg * 1e7) / 1e7, cost)]
  }).Purchase;
  c.value -= cost; c.qty -= 1;
  var after = Math.round((k + r.kg) * 1000) / 1000, log = ss_().getSheetByName(SACK_LOG);
  if (!log.getRange(1, 10).getValue()) log.getRange(1, 9, 1, 2).setValues([['QuickBooks ID', 'Sack cost']]).setFontWeight('bold').setBackground('#fff5e6');
  log.appendRow([nowText_(), r.kilo, r.sack, r.kg, k, after, s - 1, how, String(p.Id), cost]);
  return { kilos: after, sacks: s - 1 };
}

/** Every 30 minutes: updates the Status column, and opens sacks when the tick box in B1 is on. */
function sacksCheck() {
  var lock = LockService.getUserLock();                              // own lock, so orders never wait for this
  if (!lock.tryLock(1000)) return 'busy';
  try {
    var sh = ss_().getSheetByName(SACK_TAB);
    if (!sh || !qboConnected_()) return 'not ready';
    var on = sh.getRange('B1').getValue() === true, rows = sackRows_(sh), qty = {}, opened = 0, errors = 0, failed = {}, costs = null;
    sackItems_().forEach(function (i) { qty[i.Id] = Number(i.QtyOnHand); });
    if (on) {
      for (var i = 0; i < rows.length && opened < SACK_MAX; i++) {
        var r = rows[i];
        while (r.use && opened < SACK_MAX && qty[r.kid] <= SACK_LOW_KG && qty[r.sid] >= 1) {
          try {
            costs = costs || sackCosts_();
            var res = openSack_(r, 'Automatic', costs);
            if (!res) { qty[r.kid] = sackQty_(r.kid); qty[r.sid] = sackQty_(r.sid); break; }
            qty[r.kid] = res.kilos; qty[r.sid] = res.sacks; opened++;
          } catch (e) { failed[r.row] = 'Error: ' + (e.message || e); errors++; break; }
        }
      }
    }
    var sacksOf = {};
    rows.forEach(function (r) { if (r.use && qty[r.sid] >= 1) sacksOf[r.kid] = true; });
    rows.forEach(function (r) {
      var k = qty[r.kid], s = qty[r.sid], msg;
      if (failed[r.row]) msg = failed[r.row];
      else if (k === undefined || s === undefined) msg = 'Item not found in QuickBooks';
      else {
        msg = Math.round(k * 1000) / 1000 + ' kg, ' + s + (s === 1 ? ' sack' : ' sacks');
        if (!r.use) msg += ' - not used';
        else if (s < 0) msg += ' - CHECK: sack stock is negative';
        else if (k <= SACK_LOW_KG && s >= 1) msg += on ? ' - next check' : ' - WILL OPEN when turned on';
        else if (k < 0 && !sacksOf[r.kid]) msg += ' - CHECK: negative, no sack on record';
      }
      r.msg = msg;
    });
    if (rows.length) {
      var last = rows[rows.length - 1].row, col = sh.getRange(SACK_FIRST, 6, last - SACK_FIRST + 1, 1), v = col.getValues();
      rows.forEach(function (r) { v[r.row - SACK_FIRST][0] = r.msg; });
      col.setValues(v);
    }
    var out = nowText_() + ' - ' + (on ? opened + ' sack(s) opened' : 'automatic is off') + (errors ? ', ' + errors + ' error(s), see Status' : '');
    sh.getRange('B2').setValue(out);
    return out;
  } finally { lock.releaseLock(); }
}

/** Tick boxes in the Sacks tab: B1 turns it on (and checks right away); "Open 1 now" opens one sack. */
function onSackEdit(e) {
  if (!e || !e.range || e.range.getSheet().getName() !== SACK_TAB || e.range.getValue() !== true) return;
  var row = e.range.getRow(), col = e.range.getColumn(), sh = e.range.getSheet();
  if (row === 1 && col === 2) { sacksCheck(); return; }
  if (row < SACK_FIRST || col !== 5 || e.range.getNumRows() > 1) return;
  var lock = LockService.getUserLock();
  lock.waitLock(60000);
  try {
    var r = sackRows_(sh).filter(function (x) { return x.row === row; })[0];
    var res = r && openSack_(r, 'Manual', sackCosts_());
    sh.getRange(row, 6).setValue(res ? res.kilos + ' kg, ' + res.sacks + ' sack(s) - opened ' + nowText_() : 'No sack on record. Nothing was changed.');
  } catch (err) {
    sh.getRange(row, 6).setValue('Error: ' + (err.message || err));
  } finally { e.range.setValue(false); lock.releaseLock(); }
}

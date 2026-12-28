/* ============================================================ dashboard */
/* "Dashboard" tab: one place for the buttons (tick boxes), the on/off switch and the current status.
 * Pointing the mouse at a button shows what it does (cell note). Every button runs the same function
 * as the tick box in Settings or Sacks, so both places keep working.
 * Run dashboardSetup once from the editor; run it again to rebuild the tab. */

var DASH = 'Dashboard', DASH_PICK = 'Sack to open', DASH_AUTO = 'Open sacks automatically';

/* Buttons: [name, what it does, function that returns the result]. */
function dashButtons_() {
  return [
    ['Update stock and customers', 'Gets the prices and stock straight from QuickBooks and puts them on the shop right away. Press after changing a price. Customers come from the daily QuickBooks email.', function () {
      return dashLocked_(function () {
        if (!qboConnected_()) return 'QuickBooks is not connected. Press "Check QuickBooks connection".';
        var r = checkMail(), s = stockFromQbo_();
        return 'Shop updated: ' + s.prices.length + ' price(s) and ' + s.qty + ' stock count(s) changed, ' + s.added + ' new item(s).' +
          (s.prices.length ? ' Prices: ' + s.prices.slice(0, 10).join('; ') + (s.prices.length > 10 ? '; and more' : '') + '.' : '') + ' Customers: ' + r.customers + '.';
      });
    }],
    ['Sync photos', 'Sends new QuickBooks product photos to the shop. Ready in about 2 minutes. Runs by itself daily at 6 AM.', function () {
      var r = syncPhotos();
      return r === 'busy' ? 'Busy. Please try again in a minute.' : r;
    }],
    ['Retry unsaved orders', 'Saves failed orders as invoices again. First checks QuickBooks for an invoice already made, to avoid doubles.', function () {
      return dashLocked_(function () {
        if (!qboConnected_()) return 'QuickBooks is not connected.';
        var before = dashUnsaved_();
        if (!before) return 'No unsaved orders.';
        saveOrdersToQuickBooks(true);
        SpreadsheetApp.flush();
        var left = dashUnsaved_();
        return (before - left) + ' order(s) saved' + (left ? ', ' + left + ' need attention. See the Orders tab.' : '.');
      });
    }],
    ['Check sacks', 'Updates the Sacks tab. If automatic opening is on, also opens sacks for items at 5 kg or less (1 kg or less for sacks of 5 kg and below). Runs by itself every 30 minutes.', function () {
      var r = sacksCheck();
      return r === 'busy' ? 'Busy. Please try again in a minute.' : r;
    }],
    ['Check QuickBooks connection', 'Checks if QuickBooks is connected. If not, a link appears beside it. Click the link to connect again.', function (out) {
      try {
        qboGet_('companyinfo/' + qboProps_().getProperty('QBO_REALM'));
        setting_('QuickBooks connection', 'Connected (checked ' + nowText_() + ')');
        return 'Connected and working.';
      } catch (e) {
        out.setFormula('=HYPERLINK("' + qboAuthUrl_() + '","Not connected. Click here to connect (link works for 1 hour)")');
        return null;
      }
    }],
    ['Mark Ready orders as imported', 'Rarely needed. Press only after importing the Import tab into QuickBooks by hand. It clears the Import tab.', function () {
      return dashLocked_(function () { markImported(); return setting_('Last message'); });
    }],
    ['Open 1 sack', 'Choose a sack in the box below first. Takes 1 sack off QuickBooks stock and adds its kilos to the per-kilo item.', function () {
      return dashOpenSack_();
    }]
  ];
}

/** Reads all active items from QuickBooks and updates prices and stock in the Products tab (the shop reads that tab).
 *  New items are added; items made inactive or renamed get 0 stock. If anything looks wrong, nothing is written. */
function stockFromQbo_() {
  var all = [], start = 1, page;
  do {
    page = qboQuery_('select * from Item where Active = true startposition ' + start + ' maxresults 1000').Item || [];
    all = all.concat(page); start += 1000;
  } while (page.length === 1000);
  if (all.length < 300) throw new Error('QuickBooks returned only ' + all.length + ' items. Nothing was changed.');
  var sh = ss_().getSheetByName('Products'), rows = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 6).getValues();
  var key = function (x) { return String(x).trim().replace(/\s+/g, ' ').toLowerCase(); }, by = {}, seen = {}, prices = [], qty = 0, gone = 0;
  all.forEach(function (i) { by[key(i.FullyQualifiedName)] = i; });
  rows.forEach(function (r) {
    if (!r[0]) return;
    var i = by[key(r[0])];
    if (!i) { gone++; if (/inventory/i.test(r[2]) && Number(r[5])) { r[5] = 0; qty++; } return; }
    seen[i.Id] = true;
    var p = Number(i.UnitPrice) || 0, q = i.Type === 'Inventory' ? Number(i.QtyOnHand) || 0 : r[5];
    if (Number(r[4]) !== p) { prices.push(r[1] + ' ' + r[4] + ' to ' + p); r[4] = p; }
    if (Number(r[5]) !== Number(q)) { r[5] = q; qty++; }
  });
  if (gone > 50) throw new Error(gone + ' products did not match QuickBooks. Nothing was changed.');
  var add = all.filter(function (i) { return i.Type === 'Inventory' && !seen[i.Id]; }).map(function (i) {
    return [i.FullyQualifiedName, i.Name, 'Inventory', i.Description || '', Number(i.UnitPrice) || 0, Number(i.QtyOnHand) || 0];
  });
  rows = rows.concat(add);
  sh.getRange(2, 1, rows.length, 6).setValues(rows);
  setting_('Stock updated', nowText_());
  CacheService.getScriptCache().remove('feed');
  return { prices: prices, qty: qty, added: add.length };
}

function dashLocked_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) return 'Busy. Please try again in a minute.';
  try { return fn(); } finally { lock.releaseLock(); }
}

/** Orders that failed and are waiting for a retry. */
function dashUnsaved_() {
  var sh = ss_().getSheetByName('Orders'), last = sh.getLastRow();
  return last < 2 ? 0 : sh.getRange(2, 1, last - 1, 7).getValues().filter(function (r) { return r[0] && r[1] && RETRY_STATUS.test(String(r[6])); }).length;
}

/** The row of a label in column B (0 when missing). */
function dashRow_(sh, label) {
  return sh.getRange(1, 2, sh.getLastRow(), 1).getValues().map(function (r) { return r[0]; }).indexOf(label) + 1;
}

function dashOpenSack_() {
  var pick = ss_().getSheetByName(DASH).getRange(dashRow_(ss_().getSheetByName(DASH), DASH_PICK), 4), name = String(pick.getValue());
  if (!name) return 'Choose a sack in the box below first.';
  pick.clearContent();                                               // so a second press never opens the same sack again
  var lock = LockService.getUserLock();
  lock.waitLock(60000);
  try {
    var sacks = ss_().getSheetByName(SACK_TAB), r = sackRows_(sacks).filter(function (x) { return x.sack === name; })[0];
    if (!r) return name + ' is not in the Sacks tab.';
    var res = openSack_(r, 'Manual', sackCosts_());
    if (!res) return name + ': no sack on record. Nothing was changed.';
    sacks.getRange(r.row, 6).setValue(res.kilos + (isPack_(r) ? ' pcs, ' : ' kg, ') + res.sacks + (isPack_(r) ? ' pack(s)' : ' sack(s)') + ' - opened ' + nowText_());
    return name + ' opened. ' + r.kilo + ' is now ' + res.kilos + (isPack_(r) ? ' pcs, ' : ' kg, ') + res.sacks + (isPack_(r) ? ' pack(s)' : ' sack(s)') + ' left.';
  } finally { lock.releaseLock(); }
}

/** Installable edit trigger: runs the ticked button and unticks it. */
function onDashEdit(e) {
  if (!e || !e.range || e.range.getNumRows() > 1 || e.range.getNumColumns() > 1) return;
  var sh = e.range.getSheet(), name = sh.getName(), row = e.range.getRow(), col = e.range.getColumn();
  if (name === SACK_TAB && row === 1 && col === 2) {                 // switched in the Sacks tab: show the same here
    var d = ss_().getSheetByName(DASH);
    if (d) d.getRange(dashRow_(d, DASH_AUTO), 3).setValue(e.range.getValue() === true);
    return;
  }
  if (name !== DASH || col !== 3) return;
  var label = sh.getRange(row, 2).getValue(), out = sh.getRange(row, 4), on = e.range.getValue() === true;
  if (label === DASH_AUTO) {
    ss_().getSheetByName(SACK_TAB).getRange('B1').setValue(on);
    out.setValue(on ? 'Turning on...' : 'Off since ' + nowText_());
    if (on) out.setValue('On since ' + nowText_() + '. ' + String(sacksCheck()).replace(/^.* - /, ''));
    return;
  }
  var b = dashButtons_().filter(function (x) { return x[0] === label; })[0];
  if (!b || !on) return;
  try {
    out.setValue('Running, please wait...');
    SpreadsheetApp.flush();
    var msg = b[2](out);
    if (msg !== null) out.setValue(/\d:\d\d [AP]M/.test(msg) ? msg : msg + ' (' + nowText_() + ')');
  } catch (err) {
    out.setValue('Error: ' + (err.message || err));
  } finally { e.range.setValue(false); }
}

/** Builds the Dashboard tab and its trigger. */
function dashboardSetup() {
  var ss = ss_(), old = ss.getSheetByName(DASH), sh = old || ss.insertSheet(DASH, 0);
  if (old) { sh.clear(); sh.clearNotes(); sh.getDataRange().clearDataValidations(); sh.clearConditionalFormatRules(); }
  var gold = '#8a5a12', cream = '#fff5e6', btn = '#f6c667', r = 1;
  sh.setHiddenGridlines(true);
  [24, 270, 70, 560].forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  sh.getRange('A1:D40').setFontFamily('Arial').setFontSize(11).setVerticalAlignment('middle');
  sh.getRange('B1').setValue("Bunnypot's Dashboard").setFontSize(18).setFontWeight('bold').setFontColor(gold);
  sh.getRange('B2').setValue('Tick the box to press a button. Point the mouse at a button to see what it does.').setFontColor('#666666');
  var head = function (row, a, b, c) { sh.getRange(row, 2, 1, 3).setValues([[a, b, c]]).setFontWeight('bold').setFontColor('#ffffff').setBackground(gold); sh.getRange(row, 3).setHorizontalAlignment('center'); };
  var line = function (row) { sh.getRange(row, 2, 1, 3).setBorder(null, null, true, null, null, null, '#e6d3b0', SpreadsheetApp.BorderStyle.SOLID); sh.setRowHeight(row, 32); };
  var button = function (row, label, note, color) {
    sh.getRange(row, 2).setValue(label).setFontWeight('bold').setBackground(color).setNote(note);
    sh.getRange(row, 3).insertCheckboxes().setBackground(color).setHorizontalAlignment('center').setFontSize(16).setNote(note);
    sh.getRange(row, 4).setFontColor('#444444').setWrap(true);
    line(row);
  };

  r = 4; head(r++, 'Buttons', 'Press', 'Result');
  dashButtons_().forEach(function (b) { button(r++, b[0], b[1], btn); });
  var pickNote = 'Choose the sack here, then press "Open 1 sack".';
  sh.getRange(r, 2).setValue(DASH_PICK).setHorizontalAlignment('right').setFontColor('#666666').setNote(pickNote);
  sh.getRange(r, 4).setBackground(cream).setNote(pickNote).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(ss.getSheetByName(SACK_TAB).getRange('B' + SACK_FIRST + ':B'), true).setAllowInvalid(false).build());
  line(r++);

  r++; head(r++, 'On / off', 'On', '');
  var on = ss.getSheetByName(SACK_TAB).getRange('B1').getValue() === true;
  button(r, DASH_AUTO, 'Ticked = on. Opens a sack in QuickBooks when a per-kilo item is down to 5 kg or less (1 kg or less for sacks of 5 kg and below). Untick to stop.', '#cfe8cf');
  sh.getRange(r, 3).setValue(on); sh.getRange(r, 4).setValue(on ? 'On' : 'Off'); r++;

  r++; head(r++, 'Status', '', '');
  var set = function (label) { return '=IFERROR(VLOOKUP("' + label + '",Settings!A:B,2,FALSE),"")'; }, first = r;
  [['Orders to fix', '=COUNTIF(Orders!G2:G,"Needs fixing*")+COUNTIF(Orders!G2:G,"QuickBooks error*")+COUNTIF(Orders!G2:G,"Check first*")+COUNTIF(Orders!G2:G,"Make invoice*")', 'Orders not saved in QuickBooks. Read column H in the Orders tab.'],
   ['Sacks to check', '=COUNTIF(Sacks!F4:F,"*CHECK*")+COUNTIF(Sacks!F4:F,"Error*")', 'Sacks with a problem, such as negative stock. See the Status column in the Sacks tab.'],
   ['Invoices to print', "=COUNTIF('Print queue'!E2:E,\"Waiting\")", 'Invoices still marked Waiting in the Print queue tab.'],
   ['Stock updated', set('Stock updated'), 'Time of the latest stock update: the QuickBooks email (4 times a day) or the Update stock button.'],
   ['Customers updated', set('Customers updated'), 'Time of the latest customer list from QuickBooks (daily, 7 AM).'],
   ['Last sack check', '=Sacks!B2', 'Result of the last sack check (every 30 minutes).'],
   ['Last message', set('Last message'), 'Result of the last order, photo or email update.']
  ].forEach(function (x) {
    sh.getRange(r, 2).setValue(x[0]).setBackground(cream).setNote(x[2]);
    sh.getRange(r, 4).setFormula(x[1]).setHorizontalAlignment('left').setNumberFormat(r < first + 3 ? '0' : 'd mmm yyyy, h:mm AM/PM');
    line(r++);
  });
  sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground('#ffd9cc').setBold(true).setRanges([sh.getRange(first, 4, 2, 1)]).build()]);

  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'onDashEdit') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onDashEdit').forSpreadsheet(SHEET_ID).onEdit().create();
  return 'Dashboard ready';
}

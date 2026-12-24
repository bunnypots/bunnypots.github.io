/* ============================================================ dashboard */
/* "Dashboard" tab: one place for the buttons (tick boxes), the on/off switch and the current status.
 * Pointing the mouse at a button shows what it does (cell note). Every button runs the same function
 * as the tick box in Settings or Sacks, so both places keep working.
 * Run dashboardSetup once from the editor; run it again to rebuild the tab. */

var DASH = 'Dashboard', DASH_PICK = 'Sack to open', DASH_AUTO = 'Open sacks automatically';

/* Buttons: [name, what it does, function that returns the result]. */
function dashButtons_() {
  return [
    ['Update stock and customers', 'Loads the newest stock and customer list from the QuickBooks emails, then updates the shop.\n\nNormally runs by itself every 10 minutes.', function () {
      return dashLocked_(function () { var r = checkMail(); return 'Stock: ' + r.stock + ' | Customers: ' + r.customers; });
    }],
    ['Sync photos', 'Sends new or changed product photos from QuickBooks to the shop.\n\nTakes about 30 seconds, then 1-2 minutes to show on the shop. Normally runs by itself every day around 6 AM.', function () {
      var r = syncPhotos();
      return r === 'busy' ? 'Busy. Please try again in a minute.' : r;
    }],
    ['Retry unsaved orders', 'Tries again to save orders marked "Needs fixing" or "QuickBooks error" as invoices.\n\nIf you already made the invoice by hand, change its Status in the Orders tab to "Saved" first, or it will be invoiced twice.', function () {
      return dashLocked_(function () {
        if (!qboConnected_()) return 'QuickBooks is not connected.';
        var before = dashUnsaved_();
        if (!before) return 'No unsaved orders.';
        saveOrdersToQuickBooks();
        SpreadsheetApp.flush();
        var left = dashUnsaved_();
        return (before - left) + ' order(s) saved' + (left ? ', ' + left + ' still need fixing. See the Orders tab.' : '.');
      });
    }],
    ['Check sacks', 'Updates the Sacks tab and, if automatic opening is on, opens a sack for each per-kilo item that is down to 1 kg or less.\n\nNormally runs by itself every 30 minutes.', function () {
      var r = sacksCheck();
      return r === 'busy' ? 'Busy. Please try again in a minute.' : r;
    }],
    ['Check QuickBooks connection', 'Checks if QuickBooks is connected and working.\n\nIf not, a link will appear here. Click it and approve to connect again.', function (out) {
      try {
        qboGet_('companyinfo/' + qboProps_().getProperty('QBO_REALM'));
        setting_('QuickBooks connection', 'Connected (checked ' + nowText_() + ')');
        return 'Connected and working.';
      } catch (e) {
        out.setFormula('=HYPERLINK("' + qboAuthUrl_() + '","Not connected. Click here to connect (link works for 1 hour)")');
        return null;
      }
    }],
    ['Mark Ready orders as imported', 'Only for days when QuickBooks was not connected and orders were imported using the Import tab.\n\nPress after the import is done. Ready orders become Imported and the Import tab is cleared.', function () {
      return dashLocked_(function () { markImported(); return setting_('Last message'); });
    }],
    ['Open 1 sack', 'Opens one sack right away: takes 1 sack off the stock in QuickBooks and adds its kilos to the per-kilo item.\n\nChoose the sack in the box below first.', function () {
      return dashOpenSack_();
    }]
  ];
}

function dashLocked_(fn) {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) return 'Busy. Please try again in a minute.';
  try { return fn(); } finally { lock.releaseLock(); }
}

/** Orders that are not saved, imported or ready yet. */
function dashUnsaved_() {
  var sh = ss_().getSheetByName('Orders'), last = sh.getLastRow();
  return last < 2 ? 0 : sh.getRange(2, 1, last - 1, 7).getValues().filter(function (r) { return r[0] && r[1] && !/^(Ready|Imported|Saved)/.test(String(r[6])); }).length;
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
    sacks.getRange(r.row, 6).setValue(res.kilos + ' kg, ' + res.sacks + ' sack(s) - opened ' + nowText_());
    return name + ' opened. ' + r.kilo + ' is now ' + res.kilos + ' kg, ' + res.sacks + ' sack(s) left.';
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
  var free = [];

  r = 4; head(r++, 'Buttons', 'Press', 'Result');
  dashButtons_().forEach(function (b) { button(r, b[0], b[1], btn); free.push(sh.getRange(r++, 3)); });
  var pickNote = 'Choose the sack here, then press "Open 1 sack".';
  sh.getRange(r, 2).setValue(DASH_PICK).setHorizontalAlignment('right').setFontColor('#666666').setNote(pickNote);
  sh.getRange(r, 4).setBackground(cream).setNote(pickNote).setDataValidation(SpreadsheetApp.newDataValidation()
    .requireValueInRange(ss.getSheetByName(SACK_TAB).getRange('B' + SACK_FIRST + ':B'), true).setAllowInvalid(false).build());
  line(r); free.push(sh.getRange(r++, 4));

  r++; head(r++, 'On / off', 'On', '');
  var on = ss.getSheetByName(SACK_TAB).getRange('B1').getValue() === true;
  button(r, DASH_AUTO, 'Ticked = on. When a per-kilo item is down to 1 kg or less, one sack is opened in QuickBooks. Checked every 30 minutes.\n\nUntick to stop.', '#cfe8cf');
  sh.getRange(r, 3).setValue(on); sh.getRange(r, 4).setValue(on ? 'On' : 'Off'); free.push(sh.getRange(r++, 3));

  r++; head(r++, 'Status', '', '');
  var set = function (label) { return '=IFERROR(VLOOKUP("' + label + '",Settings!A:B,2,FALSE),"")'; }, first = r;
  [['Orders to fix', '=COUNTIF(Orders!G2:G,"Needs fixing*")+COUNTIF(Orders!G2:G,"QuickBooks error*")', 'Orders not saved in QuickBooks. Read column H in the Orders tab.'],
   ['Sacks to check', '=COUNTIF(Sacks!F4:F,"*CHECK*")+COUNTIF(Sacks!F4:F,"Error*")', 'Sacks with a problem, such as negative stock. See the Status column in the Sacks tab.'],
   ['Invoices to print', "=COUNTIF('Print queue'!E2:E,\"Waiting\")", 'Invoices still marked Waiting in the Print queue tab.'],
   ['Stock updated', set('Stock updated'), 'Time of the latest stock email from QuickBooks (4 times a day).'],
   ['Customers updated', set('Customers updated'), 'Time of the latest customer list from QuickBooks (daily, 7 AM).'],
   ['Last sack check', '=Sacks!B2', 'Result of the last sack check (every 30 minutes).'],
   ['Last message', set('Last message'), 'Result of the last order, photo or email update.']
  ].forEach(function (x) {
    sh.getRange(r, 2).setValue(x[0]).setBackground(cream).setNote(x[2]);
    sh.getRange(r, 4).setFormula(x[1]).setHorizontalAlignment('left').setNumberFormat(r < first + 3 ? '0' : 'd mmm yyyy, h:mm AM/PM');
    line(r++);
  });
  sh.setConditionalFormatRules([SpreadsheetApp.newConditionalFormatRule().whenNumberGreaterThan(0).setBackground('#ffd9cc').setBold(true).setRanges([sh.getRange(first, 4, 2, 1)]).build()]);

  sh.getProtections(SpreadsheetApp.ProtectionType.SHEET).forEach(function (p) { p.remove(); });
  sh.protect().setDescription('Dashboard layout').setWarningOnly(true).setUnprotectedRanges(free);   // a warning only, so the layout is not changed by mistake
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'onDashEdit') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onDashEdit').forSpreadsheet(SHEET_ID).onEdit().create();
  return 'Dashboard ready';
}

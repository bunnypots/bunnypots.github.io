/**
 * Bunnypot's Online Orders — free automation (no QuickBooks API, no Claude).
 *
 * 1. STOCK: QuickBooks emails the "Shop Stock Feed" report (CSV, subject BP-STOCK-FEED) to this Gmail
 *    4x a day. checkMail() (runs every 10 min) copies it into the "Products" sheet. The shop page reads
 *    in-stock products from this script's web app address (…/exec?feed=products).
 * 2. CUSTOMERS: QuickBooks emails "Online Order Customer List" (CSV, subject BP-CUSTOMER-LIST) daily.
 *    It goes into the private "Customers" sheet and is only used to match Messenger names. Never shared.
 * 3. ORDERS → INVOICE IMPORT: paste the Messenger name (col A) and order (col B) in "Orders"; the row is
 *    prepared automatically. Ready orders are listed in the "Import" sheet. Download it as CSV and import
 *    it in QuickBooks (Settings > Import data > Invoices). Then tick "Mark Ready orders as imported" in Settings.
 *
 * This is a standalone script (Google's multiple-account sign-in blocks the sheet's own script editor),
 * so it uses installable triggers instead of a menu. Run setup() once from the editor.
 */

var SHEET_ID = '1HzmADDTKmVWzZTJIgAWiBUSN6JA94ESl9EhlD9S7neI';
var TZ = 'Asia/Manila';
var STOCK_SUBJECT = 'BP-STOCK-FEED';
var CUSTOMER_SUBJECT = 'BP-CUSTOMER-LIST';
var REVIEW_CUSTOMER = 'Online Order - For Review';
var TERMS = 'Due on receipt';
var DISCOUNT_ACCOUNT = '94';                                       // QuickBooks account "Sales Discounts"
var NOTE_PICKUP = 'Please pay upon pick-up.';
var NOTE_DELIVERY = 'Please pay once delivery is completed.';
// Closed every Sunday and on these dates (first day, last day). Keep the same as CLOSED in the shop page (index.html).
var CLOSED_DATES = [['2026-12-25', '2026-12-27'], ['2027-01-01', '2027-01-03']];
var EXCLUDED_ITEMS = [/neuter\s*\/\s*spay reservation fee/i];

var ORDER_COLS = ['Messenger name', 'Order message (paste here)', 'Order no.', 'QuickBooks customer',
                  'Invoice no.', 'Total', 'Status', 'Issue / notes'];
var IMPORT_COLS = ['Invoice no.', 'Customer', 'Invoice date', 'Due date', 'Terms', 'Product/Service',
                   'Description', 'Qty', 'Rate', 'Amount', 'Memo'];

/* ============================================================ setup & controls */

/** Run once from the Apps Script editor (select "setup" and click Run). */
function setup() {
  var ss = SpreadsheetApp.openById(SHEET_ID);
  makeSheet_(ss, 'Orders', ORDER_COLS, [200, 380, 150, 220, 130, 90, 120, 340]);
  makeSheet_(ss, 'Import', IMPORT_COLS, [120, 220, 100, 100, 110, 300, 260, 50, 70, 80, 420]);
  makeSheet_(ss, 'Products', ['Full name (with category)', 'Name', 'Type', 'Description', 'Sales price', 'Qty on hand'], [320, 260, 90, 260, 90, 90]);
  makeSheet_(ss, 'Customers', ['Customer full name', 'Phone', 'Email', 'Bill address'], [260, 140, 200, 300]);
  var st = makeSheet_(ss, 'Settings', ['Setting', 'Value', 'Notes'], [260, 200, 520]);
  if (st.getLastRow() < 2) {
    st.getRange(2, 1, 7, 3).setValues([
      ['Last invoice no. used today', '', 'Before pasting the first online order of the day, type the last invoice no. already made in QuickBooks today (e.g. 20261219-012). Leave blank if none yet today.'],
      ['Mark Ready orders as imported', false, 'Tick AFTER QuickBooks imported the Import sheet. Ready orders become Imported and the Import sheet is cleared.'],
      ['Check QuickBooks emails now', false, 'Tick to load the newest stock and customer emails right away (normally every 10 minutes).'],
      ['Stock updated', '', 'Filled in automatically from the latest BP-STOCK-FEED email.'],
      ['Customers updated', '', 'Filled in automatically from the latest BP-CUSTOMER-LIST email.'],
      ['Last message', '', 'Results of the last action.'],
      ['Shop feed address', '', 'Web app address + ?feed=products (filled in after deployment).']
    ]);
    st.getRange('B3:B4').insertCheckboxes();
  }
  var orders = ss.getSheetByName('Orders');
  orders.getRange('F:F').setNumberFormat('#,##0.00');
  orders.getRange('B:B').setWrap(true);
  orders.getRange('H:H').setWrap(true);
  var sheet1 = ss.getSheetByName('Sheet1');
  if (sheet1 && ss.getSheets().length > 1 && sheet1.getLastRow() === 0) ss.deleteSheet(sheet1);

  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('checkMail').timeBased().everyMinutes(10).create();
  ScriptApp.newTrigger('onSheetEdit').forSpreadsheet(SHEET_ID).onEdit().create();
  checkMail();
  return 'Setup done';
}

/** Installable edit trigger: prepares pasted orders and handles the Settings tick boxes. */
function onSheetEdit(e) {
  if (!e || !e.range) return;
  var sh = e.range.getSheet(), name = sh.getName();
  // "Sync photos now" is handled before the lock below, because syncPhotos takes that same lock itself.
  if (name === 'Settings' && e.range.getColumn() === 2 && sh.getRange(e.range.getRow(), 1).getValue() === 'Sync photos now') {
    if (e.range.getValue() !== true) return;
    try {
      setting_('Last message', 'Photo sync: running, please wait');
      if (syncPhotos() === 'busy') setting_('Last message', 'Photo sync: busy, please try again in a minute');
    } catch (err) {
      setting_('Last message', 'Photo sync error: ' + (err.message || err));
    } finally {
      e.range.setValue(false);
    }
    return;
  }
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(30000)) return;
  try {
    if (name === 'Print queue') {
      onPrintQueueEdit_(e.range);
    } else if (name === 'Orders' && e.range.getColumn() <= 2 && e.range.getRow() >= 2) {
      if (qboConnected_()) saveOrdersToQuickBooks(); else prepareInvoices();
    } else if (name === 'Settings' && e.range.getColumn() === 2) {
      var label = sh.getRange(e.range.getRow(), 1).getValue();
      if (e.range.getValue() !== true) return;
      if (label === 'Mark Ready orders as imported') markImported();
      if (label === 'Connect QuickBooks') {
        var url = qboAuthUrl_();
        setting_('QuickBooks connection', '=HYPERLINK("' + url + '","Click here to connect QuickBooks (link works for 1 hour)")');
      }
      if (label === 'Check QuickBooks emails now') {
        var r = checkMail();
        setting_('Last message', 'Stock: ' + r.stock + ' | Customers: ' + r.customers);
      }
      e.range.setValue(false);
    }
  } catch (err) {
    setting_('Last message', 'Error: ' + (err.message || err));
  } finally {
    lock.releaseLock();
  }
}

function makeSheet_(ss, name, headers, widths) {
  var sh = ss.getSheetByName(name) || ss.insertSheet(name);
  sh.getRange(1, 1, 1, headers.length).setValues([headers]).setFontWeight('bold').setBackground('#fff5e6');
  sh.setFrozenRows(1);
  (widths || []).forEach(function (w, i) { sh.setColumnWidth(i + 1, w); });
  return sh;
}

function ss_() {
  return SpreadsheetApp.openById(SHEET_ID);
}

function setting_(label, value) {
  var sh = ss_().getSheetByName('Settings');
  var vals = sh.getRange(2, 1, Math.max(sh.getLastRow() - 1, 1), 2).getValues();
  for (var i = 0; i < vals.length; i++) {
    if (vals[i][0] === label) {
      if (value === undefined) return vals[i][1];
      sh.getRange(i + 2, 2).setValue(value);
      return value;
    }
  }
  return '';
}

/* ============================================================ QuickBooks emails → sheets */

/** Runs every 10 minutes. Loads the newest stock and customer emails if they are new. */
function checkMail() {
  var r = {
    stock: loadLatest_(STOCK_SUBJECT, 'LAST_STOCK_MSG', loadStockCsv_),
    customers: loadLatest_(CUSTOMER_SUBJECT, 'LAST_CUSTOMER_MSG', loadCustomerCsv_)
  };
  try { r.links = learnLinks_(); } catch (e) { r.links = 'error: ' + e.message; }
  try { r.tidy = tidyFeedEmails_(); } catch (e) { r.tidy = 'error: ' + e.message; }
  return r;
}

var FEED_LABEL = 'Shop feeds';
var FEED_KEEP_DAYS = 7;

/** Keeps the inbox clean: QuickBooks report emails (stock feed and customer list) get the
 *  "Shop feeds" label and leave the inbox once read by this script; copies older than 7 days go
 *  to Trash (Gmail empties Trash after 30 days). Only emails with these report subjects and a CSV
 *  attachment are touched; nothing else in the mailbox is changed. */
function tidyFeedEmails_() {
  var label = GmailApp.getUserLabelByName(FEED_LABEL) || GmailApp.createLabel(FEED_LABEL);
  var q = '(subject:"' + STOCK_SUBJECT + '" OR subject:"' + CUSTOMER_SUBJECT + '") has:attachment';
  var archived = 0, trashed = 0;
  var inbox = GmailApp.search(q + ' in:inbox', 0, 100);
  if (inbox.length) {
    label.addToThreads(inbox);
    GmailApp.moveThreadsToArchive(inbox);
    archived = inbox.length;
  }
  var cutoff = Date.now() - FEED_KEEP_DAYS * 864e5;
  GmailApp.search(q + ' older_than:' + FEED_KEEP_DAYS + 'd', 0, 100).forEach(function (t) {
    t.getMessages().forEach(function (m) {
      var subj = m.getSubject();
      if (m.isInTrash() || m.getDate().getTime() > cutoff) return;
      if (subj.indexOf(STOCK_SUBJECT) === -1 && subj.indexOf(CUSTOMER_SUBJECT) === -1) return;
      m.moveToTrash();
      trashed++;
    });
  });
  return archived + ' archived, ' + trashed + ' old trashed';
}

function loadLatest_(subject, propKey, loader) {
  var threads = GmailApp.search('subject:"' + subject + '" has:attachment newer_than:3d', 0, 5);
  var newest = null;
  threads.forEach(function (t) {
    t.getMessages().forEach(function (m) {
      if (m.getSubject().indexOf(subject) === -1) return;
      if (!newest || m.getDate() > newest.getDate()) newest = m;
    });
  });
  if (!newest) return 'no email yet';
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty(propKey) === newest.getId()) return 'already up to date';
  var csv = newest.getAttachments().filter(function (a) {
    return /\.csv$/i.test(a.getName()) || /csv/i.test(a.getContentType());
  })[0];
  if (!csv) return 'email has no CSV attachment';
  var rows = Utilities.parseCsv(csv.getDataAsString('UTF-8'));
  var n = loader(rows, newest.getDate());
  props.setProperty(propKey, newest.getId());
  return n + ' rows loaded';
}

function num_(s) {
  var t = String(s == null ? '' : s).replace(/[^\d.\-]/g, '');
  return t === '' || t === '-' ? 0 : Number(t);
}

function headerIndex_(rows, mustHave) {
  for (var i = 0; i < Math.min(rows.length, 15); i++) {
    var low = rows[i].map(function (c) { return String(c).trim().toLowerCase(); });
    if (mustHave.every(function (h) { return low.some(function (c) { return c.indexOf(h) >= 0; }); })) return i;
  }
  throw new Error('Could not find the report header row (' + mustHave.join(', ') + ').');
}

function col_(header, name) {
  var low = header.map(function (c) { return String(c).trim().toLowerCase(); });
  for (var i = 0; i < low.length; i++) if (low[i].indexOf(name) >= 0) return i;
  return -1;
}

function loadStockCsv_(rows, when) {
  var h = headerIndex_(rows, ['product/service', 'quantity on hand']);
  var head = rows[h];
  var cName = col_(head, 'product/service'), cType = col_(head, 'type'),
      cDesc = col_(head, 'description'), cPrice = col_(head, 'sales price'), cQty = col_(head, 'quantity on hand');
  var out = [];
  rows.slice(h + 1).forEach(function (r) {
    var full = String(r[cName] || '').trim();
    if (!full || /^total/i.test(full)) return;
    var name = full.split(':').pop().trim();
    out.push([full, name, cType >= 0 ? r[cType] : '', cDesc >= 0 ? r[cDesc] : '', num_(r[cPrice]), num_(r[cQty])]);
  });
  if (out.length < 50) throw new Error('Stock report looks too short (' + out.length + ' rows); not loaded.');
  var sh = ss_().getSheetByName('Products');
  sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), 6).clearContent();
  sh.getRange(2, 1, out.length, 6).setValues(out);
  setting_('Stock updated', Utilities.formatDate(when, TZ, 'd MMM yyyy, h:mm a'));
  CacheService.getScriptCache().remove('feed');
  return out.length;
}

function loadCustomerCsv_(rows, when) {
  var h = headerIndex_(rows, ['customer']);
  var head = rows[h];
  var cName = col_(head, 'customer'), cPhone = col_(head, 'phone'), cEmail = col_(head, 'email'), cBill = col_(head, 'bill');
  var out = [];
  rows.slice(h + 1).forEach(function (r) {
    var n = String(r[cName] || '').trim();
    if (!n || /^total/i.test(n)) return;
    out.push([n, cPhone >= 0 ? r[cPhone] : '', cEmail >= 0 ? r[cEmail] : '', cBill >= 0 ? r[cBill] : '']);
  });
  if (out.length < 10) throw new Error('Customer report looks too short; not loaded.');
  var sh = ss_().getSheetByName('Customers');
  sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), 4).clearContent();
  sh.getRange(2, 1, out.length, 4).setValues(out);
  setting_('Customers updated', Utilities.formatDate(when, TZ, 'd MMM yyyy, h:mm a'));
  return out.length;
}

/* ============================================================ public stock feed (web app) */

/** <web app URL>?feed=products → {"updated": "...", "items": [[name, price, qty], ...]}. Products only. */
function doGet(e) {
  if (e && e.parameter && (e.parameter.code || e.parameter.error) && e.parameter.state) return qboCallback(e);
  if (e && e.parameter && e.parameter.print) return printApi_(e.parameter);
  if (e && e.parameter && e.parameter.feed === 'products') {
    return ContentService.createTextOutput(buildFeed_()).setMimeType(ContentService.MimeType.JSON);
  }
  return ContentService.createTextOutput("Bunnypot's stock feed. Add ?feed=products to the address.");
}

function buildFeed_() {
  var cache = CacheService.getScriptCache();
  var hit = cache.get('feed');
  if (hit) return hit;
  var sh = ss_().getSheetByName('Products');
  var last = sh.getLastRow();
  var vals = last > 1 ? sh.getRange(2, 1, last - 1, 6).getValues() : [];
  var items = [];
  vals.forEach(function (r) {
    var name = String(r[1]), type = String(r[2]), price = Number(r[4]), qty = Number(r[5]);
    if (!name || !(price > 0) || !(qty >= 0.5)) return;   // the shop page sells per-kilo items by 0.5 kg
    if (type && !/inventory/i.test(type)) return;
    if (EXCLUDED_ITEMS.some(function (x) { return x.test(name); })) return;
    items.push([name, price, qty]);
  });
  items.sort(function (a, b) { return a[1] - b[1] || a[0].localeCompare(b[0]); });
  var feed = JSON.stringify({ updated: String(setting_('Stock updated') || ''), items: items });
  if (feed.length < 90000) cache.put('feed', feed, 600);
  return feed;
}

/* ============================================================ orders → QuickBooks import rows */

function parseOrder_(text) {
  var t = String(text || '').replace(/\r/g, '');
  var order = { orderNo: '', items: [], subtotal: null, discount: 0, payment: '', how: '', notes: '' };
  var m = t.match(/NEW ORDER\s+(BP-\d+)/i);
  if (m) order.orderNo = m[1];
  t.split('\n').forEach(function (raw) {
    var ln = raw.trim();
    var it = ln.match(/^[•\-\*·]\s*(\d+(?:\.\d+)?)\s*[x×]\s*(.+?)\s*@\s*₱?\s*([\d,]+(?:\.\d+)?)/i);
    if (it) { order.items.push({ qty: Number(it[1]), name: it[2].trim(), price: num_(it[3]) }); return; }
    var off = ln.match(/^Discount\s*:\s*-?\s*₱?\s*([\d,]+(?:\.\d+)?)/i);
    if (off) { order.discount = num_(off[1]); return; }
    var kv = ln.match(/^(Subtotal|Mode of payment|Pick-up or delivery|Notes)\s*:\s*(.*)$/i);
    if (!kv) return;
    var key = kv[1].toLowerCase(), val = kv[2].trim();
    if (key === 'subtotal') order.subtotal = num_(val);
    else if (key === 'mode of payment') order.payment = val;
    else if (key === 'pick-up or delivery') order.how = /deliver/i.test(val) ? 'Delivery' : 'Pick-up';
    else if (key === 'notes') order.notes = /^none$/i.test(val) ? '' : val;
  });
  return order;
}

/** True when the shop is closed that day: every Sunday and the dates in CLOSED_DATES. */
function closedOn_(d) {
  var ymd = Utilities.formatDate(d, TZ, 'yyyy-MM-dd');
  return Utilities.formatDate(d, TZ, 'u') === '7' ||
    CLOSED_DATES.some(function (r) { return ymd >= r[0] && ymd <= r[1]; });
}

/** Invoice date for an order received now. Normally today. The next open day when the shop is closed today,
 *  or when it is closed tomorrow and today is over: deliveries from 7:00 PM, everything from 9:30 PM.
 *  These times match waitUntil() in the shop page (index.html). */
function invoiceDay_(now, how) {
  var day = 24 * 60 * 60 * 1000, d = new Date(now.getTime() + day);
  var last = how === 'Delivery' ? '19:00' : '21:30';
  if (!closedOn_(now) && (Utilities.formatDate(now, TZ, 'HH:mm') < last || !closedOn_(d))) return now;
  for (var i = 0; i < 60 && closedOn_(d); i++) d = new Date(d.getTime() + day);
  return d;
}

/** Line total. Half-kilo quantities are rounded up to the next whole peso, the same as on the shop page. */
function lineAmount_(qty, price) {
  var a = Math.round(qty * price * 100) / 100;
  return qty % 1 ? Math.ceil(a) : a;
}

/** Discount for an order, in pesos. lines: [{ name, qty, amount }]. Returns { off, why, base }.
 *  By total: 10 for every full 1,000. By quantity: raw food 5 kg up 5 per kg, 10 kg up 10 per kg; 10 per 10 kg of the
 *  same dry food; 5 per 5 cans from 10 cans; cat litter 10 for 2 and 10 more for each one after; 20 for 2 or more
 *  NexGard/Heartgard; 25 per 25 pcs Sausage Treats 15g; 24 per 12 pouches
 *  of the same brand (Whiskas, Sheba, Cuties Catz, Freya, Top Breed; not B1T1), 12 per 12 Pedigree pouches. The higher of the two is given, never both.
 *  Whole bags, diaper and pad packs and fees are not counted. The shop page (index.html) has the same function: change both. */
function orderDiscount_(lines) {
  var base = 0, meat = 0, cans = 0, litter = 0, tabs = 0, sticks = 0, pouch = {}, off = [], add = function (n, why) { if (n > 0) off.push([n, why]); };
  lines.forEach(function (l) {
    var n = l.name.trim().replace(/\s+/g, ' '), kg = n.match(/(?:^|[^\d.\-])(\d+(?:\.\d+)?) ?kg$/i);
    if (/ - Pack of \d+$/i.test(n) || /delivery fee|convenience fee|shipping/i.test(n) || (kg && Number(kg[1]) > 1)) return;   // packs, fees and whole bags
    base += l.amount;
    if (/^(raw meats|sawdust)\b/i.test(n)) meat += l.qty * Number((n.match(/(\d+(?:\.\d+)?) ?kg/i) || [0, 1])[1]);
    else if (/\bin can\b/i.test(n)) cans += l.qty;
    else if (/cat litter|litter sand/i.test(n) && /\d ?L\b/.test(n)) litter += l.qty;
    else if (/^(nexgard (tablet|spectra)|heartgard)\b/i.test(n)) tabs += l.qty;
    else if (/^sausage treats 15g\b/i.test(n)) sticks += l.qty;
    else if (/^(whiskas|sheba|cuties catz|freya|top breed|pedigree)\b.*( in pouch | cat food 80g| 130g - )/i.test(n) && !/B1T1/i.test(n)) {               // boxes of 12, same brand
      var brand = n.match(/^(whiskas|sheba|cuties catz|freya|top breed|pedigree)/i)[0]; pouch[brand] = (pouch[brand] || 0) + l.qty;
    }
    else if (/^integra 3000$/i.test(n) || (kg && !/litter|dextrovet|thunderbird/i.test(n))) add(Math.floor(l.qty / 10) * 10, n.replace(/ 1kg$/i, '') + ' ' + l.qty + ' kg');
  });
  if (meat >= 5) add(Math.floor(meat) * (meat >= 10 ? 10 : 5), 'Raw food ' + meat + ' kg');
  if (cans >= 10) add(Math.floor(cans / 5) * 5, cans + ' cans');
  if (litter >= 2) add((litter - 1) * 10, litter + ' cat litter');
  if (tabs >= 2) add(20, tabs + ' NexGard or Heartgard');
  if (sticks >= 25) add(Math.floor(sticks / 25) * 25, sticks + ' sausage treats');
  Object.keys(pouch).forEach(function (b) { if (pouch[b] >= 12) add(Math.floor(pouch[b] / 12) * (/pedigree/i.test(b) ? 12 : 24), pouch[b] + ' ' + b + ' pouches'); });
  var byQty = off.reduce(function (s, x) { return s + x[0]; }, 0), byTotal = Math.floor(base / 1000) * 10;
  return byTotal > byQty ? { off: byTotal, why: 'Order discount', base: base }
                         : { off: byQty, why: off.map(function (x) { return x[1]; }).join(', '), base: base };
}

/** Rate for the invoice line. QuickBooks needs quantity x rate = amount, so a rounded line gets a matching rate. */
function lineRate_(qty, price) {
  var a = lineAmount_(qty, price);
  return a === Math.round(qty * price * 100) / 100 ? price : Math.round(a / qty * 1e7) / 1e7;
}

function peso_(n) {
  var fixed = Math.round(n * 100) / 100;
  var parts = (fixed % 1 ? fixed.toFixed(2) : String(fixed)).split('.');
  parts[0] = parts[0].replace(/\B(?=(\d{3})+(?!\d))/g, ',');
  return '₱' + parts.join('.');
}

function paymentLine_(payment, total) {
  var p = String(payment || '').trim();
  if (!p) return 'Payment: (not stated)';
  if (/^cash/i.test(p)) {
    if (/exact/i.test(p)) return 'Payment: Cash – Exact amount';
    var amt = p.match(/pay with\s*₱?\s*([\d,]+(?:\.\d+)?)/i);
    if (amt) {
      var a = num_(amt[1]);
      return 'Payment: Cash – ' + peso_(a) + ' (Change: ' + peso_(Math.max(0, a - (total || 0))) + ')';
    }
    return 'Payment: Cash';
  }
  return 'Payment: ' + p.replace(/\s*–.*$/, '');
}

function norm_(s) {
  return String(s || '').toLowerCase().normalize('NFKD').replace(/[\u0300-\u036f]/g, '')
    .replace(/&/g, ' and ').replace(/[^a-z0-9]+/g, '');
}

/** Exact name match; "Name" + "Name - 1" (or the same name twice) counts as duplicate. */
function matchCustomer_(name, customers) {
  var n = norm_(name);
  if (!n) return { status: 'nomatch', candidates: [] };
  var hits = customers.filter(function (c) {
    var cn = norm_(c);
    return cn === n || (cn.indexOf(n) === 0 && /^\s*-\s*\d+\s*$/.test(String(c).slice(String(name).trim().length)));
  });
  if (hits.length === 1 && norm_(hits[0]) === n) return { status: 'match', customer: hits[0], candidates: hits };
  if (hits.length >= 2) return { status: 'duplicate', candidates: hits };
  return { status: 'nomatch', candidates: [] };
}

/** Next invoice no.: continues from Settings "Last invoice no. used today", else today-001. */
function nextDocNumber_(prefix, last) {
  var m = String(last || '').match(/^(\d{8})-(\d+)$/);
  var n = m && m[1] === prefix ? Number(m[2]) : 0;
  return prefix + '-' + ('00' + (n + 1)).slice(-3);
}

/** Pure builder (tested): returns import rows + summary for one order. */
function buildImportRows_(ctx) {
  var order = ctx.order, problems = [], rows = [], total = 0;
  if (!order.items.length) problems.push('No items found in the order message.');
  var lines = order.items.map(function (oi) {
    var p = ctx.productsByNorm[norm_(oi.name)];
    if (!p) { problems.push('Item not found in Products: "' + oi.name + '"'); return null; }
    var amount = lineAmount_(oi.qty, oi.price);
    total += amount;
    return { full: p.full, desc: p.desc || p.name, qty: oi.qty, rate: lineRate_(oi.qty, oi.price), amount: amount, name: p.name };
  }).filter(Boolean);
  var disc = orderDiscount_(lines);
  total = Math.round((total - disc.off) * 100) / 100;
  var issue = '', customer;
  if (ctx.match.status === 'match') customer = ctx.match.customer;
  else {
    customer = REVIEW_CUSTOMER;
    issue = ctx.match.status === 'duplicate'
      ? 'Duplicate name: "' + ctx.messengerName + '" matches ' + ctx.match.candidates.length + ' customers (' + ctx.match.candidates.join(', ') + '). Please select the correct customer.'
      : 'No Match on record: Messenger name "' + ctx.messengerName + '" not found in Customer list. Please verify the customer and update the invoice.';
  }
  if (disc.off) issue = [issue, 'Discount ' + peso_(disc.off) + ' (' + disc.why + '): add it to the invoice by hand.'].filter(String).join(' ');
  var memo = [paymentLine_(order.payment, total),
              order.how === 'Delivery' ? NOTE_DELIVERY : NOTE_PICKUP,
              'Online order ' + (order.orderNo || '(no order no.)') + ' | ' + (order.how || 'Pick-up or delivery not stated') + ' | Notes: ' + (order.notes || 'None')]
             .concat(issue ? [issue] : []).join(' | ');
  lines.forEach(function (l, i) {
    rows.push([ctx.docNumber, customer, ctx.dateText, ctx.dateText, TERMS, l.full, l.desc, l.qty, l.rate, l.amount, memo]);
  });
  return { rows: rows, total: total, customer: customer, issue: issue, problems: problems };
}

/** Menu: turns every new order row into import rows (status Ready) and rebuilds the Import sheet. */
function prepareInvoices() {
  var ss = ss_();
  var orders = ss.getSheetByName('Orders');
  var last = orders.getLastRow();
  if (last < 2) return;
  var now = new Date();
  var lastNo = String(setting_('Last invoice no. used today') || '');

  var products = {};
  var pv = ss.getSheetByName('Products');
  if (pv.getLastRow() > 1) pv.getRange(2, 1, pv.getLastRow() - 1, 6).getValues().forEach(function (r) {
    if (r[1]) products[norm_(r[1])] = { full: String(r[0]), name: String(r[1]), desc: String(r[3] || r[1]) };
  });
  var cv = ss.getSheetByName('Customers');
  var customers = cv.getLastRow() > 1 ? cv.getRange(2, 1, cv.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }).filter(String) : [];
  if (!Object.keys(products).length || !customers.length) {
    setting_('Last message', 'Products or Customers are empty. Wait for the QuickBooks emails or tick "Check QuickBooks emails now".');
    return;
  }

  var data = orders.getRange(2, 1, last - 1, ORDER_COLS.length).getValues();
  var made = 0, fix = 0;
  data.forEach(function (r, i) {
    var name = String(r[0]).trim(), text = String(r[1]), status = String(r[6]);
    if (!name || !text || /^(Ready|Imported)/.test(status)) return;
    var order = parseOrder_(text);
    var invDay = invoiceDay_(now, order.how);
    var prefix = Utilities.formatDate(invDay, TZ, 'yyyyMMdd'), dateText = Utilities.formatDate(invDay, TZ, 'MM/dd/yyyy');
    var docNumber = nextDocNumber_(prefix, lastNo);
    var built = buildImportRows_({ messengerName: name, order: order, match: matchCustomer_(name, customers),
                                   productsByNorm: products, docNumber: docNumber, dateText: dateText });
    var notes = built.problems.concat(built.issue ? [built.issue] : []).join('\n');
    var rowNo = i + 2;
    if (built.problems.length) {
      orders.getRange(rowNo, 3, 1, 6).setValues([[order.orderNo, built.customer, '', built.total, 'Needs fixing', notes]]);
      fix++;
      return;
    }
    lastNo = docNumber;
    orders.getRange(rowNo, 3, 1, 6).setValues([[order.orderNo, built.customer, docNumber, built.total, 'Ready', notes]]);
    PropertiesService.getScriptProperties().setProperty('ROWS_' + docNumber, JSON.stringify(built.rows));
    made++;
  });
  if (made) setting_('Last invoice no. used today', lastNo);
  rebuildImport_();
  if (made || fix) setting_('Last message', made + ' invoice(s) ready in the Import sheet' + (fix ? '; ' + fix + ' order(s) need fixing (see column H)' : '') + ' — ' + Utilities.formatDate(new Date(), TZ, 'h:mm a'));
}

/** Rebuilds the Import sheet from all orders with status Ready. */
function rebuildImport_() {
  var ss = ss_();
  var orders = ss.getSheetByName('Orders');
  var imp = ss.getSheetByName('Import');
  imp.getRange(2, 1, Math.max(imp.getMaxRows() - 1, 1), IMPORT_COLS.length).clearContent();
  var last = orders.getLastRow();
  if (last < 2) return 0;
  var props = PropertiesService.getScriptProperties();
  var rows = [];
  orders.getRange(2, 1, last - 1, ORDER_COLS.length).getValues().forEach(function (r) {
    if (String(r[6]) !== 'Ready') return;
    var saved = props.getProperty('ROWS_' + r[4]);
    if (saved) rows = rows.concat(JSON.parse(saved));
  });
  if (rows.length) imp.getRange(2, 1, rows.length, IMPORT_COLS.length).setValues(rows);
  return rows.length;
}

/** Menu: after importing the CSV in QuickBooks, marks those orders Imported and clears the Import sheet. */
function markImported() {
  var ss = ss_();
  var orders = ss.getSheetByName('Orders');
  var last = orders.getLastRow();
  var props = PropertiesService.getScriptProperties();
  var stamp = Utilities.formatDate(new Date(), TZ, 'MMM d, h:mm a');
  var n = 0;
  if (last > 1) orders.getRange(2, 1, last - 1, ORDER_COLS.length).getValues().forEach(function (row, i) {
    if (String(row[6]) !== 'Ready') return;
    orders.getRange(i + 2, 7).setValue('Imported ' + stamp);
    props.deleteProperty('ROWS_' + row[4]);
    n++;
  });
  rebuildImport_();
  setting_('Last message', n + ' order(s) marked as imported — ' + stamp);
}

/* ============================================================ QuickBooks API (saves invoices automatically)
 * One-time setup:
 *  1. Apps Script > Project Settings > Script properties: add QBO_CLIENT_ID and QBO_CLIENT_SECRET
 *     (from developer.intuit.com > Keys and credentials > Production).
 *  2. In the sheet's Settings tab tick "Connect QuickBooks", click the link that appears and approve.
 */
var QBO_DISCOVERY = 'https://developer.api.intuit.com/.well-known/openid_configuration';
var QBO_API = 'https://quickbooks.api.intuit.com/v3/company/';
var QBO_MINOR = '75';

function qboProps_() { return PropertiesService.getScriptProperties(); }
/* Intuit returns to the public web-app address (works whichever Google account is signed in). */
var WEB_APP_URL = 'https://script.google.com/macros/s/AKfycbyFfu1S3gsnQNmEPgPckdfYFWtl4PAL9B9AVMU-hTBlryW4Bpy0ITJ140_ijgck_eWT/exec';
function qboRedirect_() { return WEB_APP_URL; }

function qboDiscovery_() {
  var c = CacheService.getScriptCache(), hit = c.get('qbo_disc');
  if (hit) return JSON.parse(hit);
  var d = JSON.parse(UrlFetchApp.fetch(QBO_DISCOVERY).getContentText());
  c.put('qbo_disc', JSON.stringify(d), 21600);
  return d;
}

function qboConnected_() {
  var p = qboProps_();
  return !!(p.getProperty('QBO_REFRESH') && p.getProperty('QBO_REALM'));
}

/** Builds the "Connect QuickBooks" link (shown in Settings). */
function qboAuthUrl_() {
  var p = qboProps_(), id = p.getProperty('QBO_CLIENT_ID');
  if (!id || !p.getProperty('QBO_CLIENT_SECRET')) throw new Error('Add QBO_CLIENT_ID and QBO_CLIENT_SECRET in Apps Script > Project Settings > Script properties first.');
  var state = Utilities.getUuid();
  p.setProperty('QBO_STATE', state + '|' + (Date.now() + 3600 * 1000));
  return qboDiscovery_().authorization_endpoint + '?client_id=' + encodeURIComponent(id) +
    '&response_type=code&scope=' + encodeURIComponent('com.intuit.quickbooks.accounting') +
    '&redirect_uri=' + encodeURIComponent(qboRedirect_()) + '&state=' + encodeURIComponent(state);
}

/** Intuit sends the browser back here after you approve the connection. */
function qboCallback(request) {
  var code = request.parameter.code, realm = request.parameter.realmId;
  var saved = String(qboProps_().getProperty('QBO_STATE') || '').split('|');
  if (!request.parameter.state || request.parameter.state !== saved[0] || Date.now() > Number(saved[1] || 0))
    return HtmlService.createHtmlOutput('<h3 style="font-family:sans-serif">This connection link has expired.</h3><p style="font-family:sans-serif">Tick "Connect QuickBooks" in the sheet again for a new link.</p>');
  qboProps_().deleteProperty('QBO_STATE');
  if (!code || !realm) return HtmlService.createHtmlOutput('<h3>QuickBooks was not connected.</h3><p>' + (request.parameter.error || 'No approval code received.') + '</p>');
  var tok = qboToken_({ grant_type: 'authorization_code', code: code, redirect_uri: qboRedirect_() });
  qboProps_().setProperty('QBO_REALM', realm);
  var info = '';
  try { info = qboGet_('companyinfo/' + realm).CompanyInfo.CompanyName; } catch (e) {}
  setting_('QuickBooks connection', 'Connected' + (info ? ' to ' + info : '') + ' — ' + Utilities.formatDate(new Date(), TZ, 'd MMM yyyy, h:mm a'));
  return HtmlService.createHtmlOutput('<h2 style="font-family:sans-serif">QuickBooks connected' + (info ? ' to ' + info : '') + '.</h2><p style="font-family:sans-serif">You can close this tab. New online orders will now be saved as invoices automatically.</p>');
}

function qboToken_(form) {
  var p = qboProps_();
  var basic = Utilities.base64Encode(p.getProperty('QBO_CLIENT_ID') + ':' + p.getProperty('QBO_CLIENT_SECRET'));
  var res = UrlFetchApp.fetch(qboDiscovery_().token_endpoint, {
    method: 'post', payload: form, muteHttpExceptions: true,
    headers: { Authorization: 'Basic ' + basic, Accept: 'application/json' }
  });
  var body = JSON.parse(res.getContentText() || '{}');
  if (res.getResponseCode() !== 200) {
    if (body.error === 'invalid_grant') {
      p.deleteProperty('QBO_REFRESH');
      setting_('QuickBooks connection', 'DISCONNECTED — tick "Connect QuickBooks" to reconnect.');
    }
    throw new Error('QuickBooks sign-in failed: ' + (body.error_description || body.error || res.getResponseCode()));
  }
  p.setProperties({ QBO_ACCESS: body.access_token, QBO_REFRESH: body.refresh_token,
                    QBO_EXPIRES: String(Date.now() + (body.expires_in - 120) * 1000) });
  return body.access_token;
}

function qboAccess_() {
  var p = qboProps_();
  if (p.getProperty('QBO_ACCESS') && Number(p.getProperty('QBO_EXPIRES')) > Date.now()) return p.getProperty('QBO_ACCESS');
  if (!p.getProperty('QBO_REFRESH')) throw new Error('QuickBooks is not connected.');
  return qboToken_({ grant_type: 'refresh_token', refresh_token: p.getProperty('QBO_REFRESH') });
}

function qboCall_(method, path, body) {
  var url = QBO_API + qboProps_().getProperty('QBO_REALM') + '/' + path + (path.indexOf('?') >= 0 ? '&' : '?') + 'minorversion=' + QBO_MINOR;
  var opt = { method: method, muteHttpExceptions: true, contentType: 'application/json',
              headers: { Authorization: 'Bearer ' + qboAccess_(), Accept: 'application/json' } };
  if (body) opt.payload = JSON.stringify(body);
  var res = UrlFetchApp.fetch(url, opt);
  var code = res.getResponseCode(), text = res.getContentText();
  if (code === 401) { qboProps_().deleteProperty('QBO_EXPIRES'); opt.headers.Authorization = 'Bearer ' + qboAccess_(); res = UrlFetchApp.fetch(url, opt); code = res.getResponseCode(); text = res.getContentText(); }
  if (code >= 300) {
    var tid = (res.getAllHeaders() || {})['intuit_tid'] || '';
    var msg = text;
    try { var f = JSON.parse(text).Fault.Error[0]; msg = f.Message + (f.Detail ? ': ' + f.Detail : ''); } catch (e) {}
    throw new Error('QuickBooks error ' + code + ' — ' + msg + (tid ? ' (intuit_tid ' + tid + ')' : ''));
  }
  return JSON.parse(text);
}
function qboGet_(path) { return qboCall_('get', path); }
function qboQuery_(sql) { return (qboGet_('query?query=' + encodeURIComponent(sql)).QueryResponse) || {}; }
function qboEsc_(s) { return String(s).replace(/\\/g, '\\\\').replace(/'/g, "\\'"); }

function qboCustomer_(displayName) {
  var r = qboQuery_("select * from Customer where DisplayName = '" + qboEsc_(displayName) + "'");
  return (r.Customer || [])[0] || null;
}

function qboItem_(fullName, leafName) {
  var c = CacheService.getScriptCache(), key = 'item_' + Utilities.base64EncodeWebSafe(fullName).slice(0, 200);
  var hit = c.get(key);
  if (hit) return JSON.parse(hit);
  var items = qboQuery_("select Id, Name, FullyQualifiedName from Item where Name = '" + qboEsc_(leafName) + "'").Item || [];
  var it = items.filter(function (x) { return x.FullyQualifiedName === fullName; })[0] || (items.length === 1 ? items[0] : null);
  if (it) c.put(key, JSON.stringify({ Id: it.Id, Name: it.Name }), 21600);
  return it;
}

function qboTermId_() {
  var c = CacheService.getScriptCache(), hit = c.get('term_due');
  if (hit) return hit;
  var t = (qboQuery_("select Id from Term where Name = '" + qboEsc_(TERMS) + "'").Term || [])[0];
  if (t) c.put('term_due', t.Id, 21600);
  return t ? t.Id : null;
}

/** Next YYYYMMDD-NNN number. Uses the highest of: today's invoices in QuickBooks and the last
 *  number this script handed out today (QuickBooks search can lag a few seconds after saving),
 *  then skips any number QuickBooks already has. */
function qboNextDocNumber_(dateIso, prefix) {
  var props = qboProps_(), max = 0;
  var inv = qboQuery_("select DocNumber from Invoice where TxnDate = '" + dateIso + "' maxresults 1000").Invoice || [];
  inv.forEach(function (x) {
    var m = String(x.DocNumber || '').match(new RegExp('^' + prefix + '-(\\d+)$'));
    if (m) max = Math.max(max, Number(m[1]));
  });
  max = Math.max(max, Number(props.getProperty('LASTDOC_' + prefix) || 0));
  for (var n = max + 1; n < max + 50; n++) {
    var doc = prefix + '-' + ('00' + n).slice(-3);
    if (!(qboQuery_("select Id from Invoice where DocNumber = '" + doc + "'").Invoice || []).length) {
      props.setProperty('LASTDOC_' + prefix, String(n));
      return doc;
    }
  }
  throw new Error('Could not find a free invoice number for ' + prefix);
}

/** Customer names to match against: the Customers sheet plus a live QuickBooks lookup, so
 *  customers added today (before the next customer-list email) still match. */
function customerCandidates_(name, sheetList) {
  var list = sheetList.slice();
  try {
    var first = String(name).trim().split(/\s+/)[0] || '';
    if (first) {
      var r = qboQuery_("select DisplayName from Customer where DisplayName like '" + qboEsc_(first) + "%' maxresults 1000").Customer || [];
      r.forEach(function (c) { if (list.indexOf(c.DisplayName) < 0) list.push(c.DisplayName); });
    }
  } catch (e) { /* fall back to the sheet list */ }
  return list;
}

function addrLines_(c, name) {
  var lines = [name];
  var a = c && c.BillAddr;
  if (a) {
    ['Line1', 'Line2', 'Line3', 'Line4'].forEach(function (k) { if (a[k] && a[k] !== name) lines.push(a[k]); });
    var cityLine = [a.City, a.CountrySubDivisionCode, a.PostalCode].filter(Boolean).join(' ');
    if (cityLine) lines.push(cityLine);
  }
  return lines;
}

/** Orders that failed before. They are tried again only with the "Retry unsaved orders" button. */
var RETRY_STATUS = /^(Needs fixing|QuickBooks error|Check first|Make invoice)/i;

/** When an order was made, from its number (BP-yymmddhhmmss in UTC; no seconds before 24 Dec 2026). Three days ago when it has no such number. */
function orderTime_(orderNo) {
  var m = String(orderNo || '').match(/^BP-(\d\d)(\d\d)(\d\d)(\d\d)(\d\d)(\d\d)?/);
  return m ? new Date(Date.UTC(2000 + Number(m[1]), m[2] - 1, Number(m[3]), Number(m[4]), Number(m[5]), Number(m[6] || 0))) : new Date(Date.now() - 3 * 864e5);
}

/** The invoice number when this order was already saved for the same customer, or ''. The same customer means the
 *  same Messenger ID, or the same name when an ID is missing. Two customers may have the same order number.
 *  The same order sent again within 5 minutes under a new number also counts (checking out twice by mistake).
 *  rows: the Orders rows (columns A to H), psids: their Messenger IDs, i: this order. */
function savedBefore_(order, rows, psids, i) {
  var who = function (n) { return norm_(n) || String(n).trim(); };
  var name = who(rows[i][0]), props = qboProps_(), no = order.orderNo;
  var same = function (k) { return psids[i] && psids[k] ? psids[i] === psids[k] : who(rows[k][0]) === name; };
  var body = function (t) { return String(t).replace(/BP-\d+/, '').replace(/\s+/g, ' ').trim(); };
  if (no) {
    var key = props.getProperty('DONE_' + no + '_' + (psids[i] || name));
    if (key) return key;
  }
  var others = [];
  for (var k = 0; k < rows.length; k++) {
    if (k === i || !/^Saved/.test(String(rows[k][6]))) continue;
    var o = parseOrder_(rows[k][1]);
    if (no && o.orderNo === no) { if (same(k)) return String(rows[k][4] || 'Saved'); others.push(k); }
    else if (no && o.orderNo && same(k) && body(rows[k][1]) === body(rows[i][1]) && Math.abs(orderTime_(o.orderNo) - orderTime_(no)) <= 5 * 60000) return String(rows[k][4] || 'Saved');
  }
  var old = no && props.getProperty('DONE_' + no);                    // orders saved before customers were checked
  return old && !others.length ? old : '';
}

/** Remembers that this customer's order is saved. */
function markSaved_(orderNo, name, psid, docNumber) {
  if (!orderNo) return;
  qboProps_().setProperty('DONE_' + orderNo + '_' + (psid || norm_(name) || String(name).trim()), docNumber);
}

/** Before a failed order is tried again: looks for an invoice already in QuickBooks for it.
 *  Returns { saved: invoice } when this script already made it, { check: [invoices] } when an invoice made by
 *  hand after the order has the same items, the same total, or the same customer and one of the items. */
function findInvoice_(order, name, custId, total, lines) {
  var since = Utilities.formatDate(new Date(orderTime_(order.orderNo).getTime() - 10 * 60000), TZ, "yyyy-MM-dd'T'HH:mm:ssXXX");
  var all = [], page, start = 1;
  do {
    page = qboQuery_("select * from Invoice where MetaData.CreateTime >= '" + since + "' orderby MetaData.CreateTime startposition " + start + ' maxresults 500').Invoice || [];
    all = all.concat(page); start += 500;
  } while (page.length === 500);
  var items = function (ls) {
    var q = {};
    ls.forEach(function (l) { var d = l.SalesItemLineDetail; if (d && d.ItemRef && l.DetailType === 'SalesItemLineDetail') q[d.ItemRef.value] = (q[d.ItemRef.value] || 0) + Number(d.Qty || 0); });
    return q;
  };
  var key = function (q) { return Object.keys(q).sort().map(function (k) { return k + 'x' + q[k]; }).join(); };
  var mine = items(lines), saved = null, check = [];
  all.forEach(function (v) {
    var memo = String(v.PrivateNote || '');
    if (/^Online order /.test(memo)) {
      if (order.orderNo && memo.indexOf('Online order ' + order.orderNo + ' |') === 0 && memo.indexOf('Messenger name: ' + name) > 0) saved = v;
      return;
    }
    var q = items(v.Line || []), shared = Object.keys(q).some(function (k) { return mine[k]; });
    if (key(q) === key(mine) || Math.abs(Number(v.TotalAmt) - total) < 0.005 || (shared && v.CustomerRef.value === custId)) check.push(v);
  });
  return { saved: saved, check: check };
}

/** Saves every new order row in the Orders sheet as a QuickBooks invoice. Orders that failed before are
 *  skipped unless retry is true (the button), so an order staff invoiced by hand is not invoiced again. */
function saveOrdersToQuickBooks(retry) {
  var ss = ss_(), orders = ss.getSheetByName('Orders'), last = orders.getLastRow();
  if (last < 2) return 0;
  var products = {};
  var pv = ss.getSheetByName('Products');
  if (pv.getLastRow() > 1) pv.getRange(2, 1, pv.getLastRow() - 1, 6).getValues().forEach(function (r) {
    if (r[1]) products[norm_(r[1])] = { full: String(r[0]), name: String(r[1]), desc: String(r[3] || r[1]) };
  });
  var cv = ss.getSheetByName('Customers');
  var customers = cv.getLastRow() > 1 ? cv.getRange(2, 1, cv.getLastRow() - 1, 1).getValues().map(function (r) { return String(r[0]); }).filter(String) : [];
  var psids = orders.getRange(2, 9, last - 1, 1).getValues().map(function (r) { return String(r[0] || '').trim(); });
  var links = readLinks_();
  var props = qboProps_(), now = new Date();
  var saved = 0, fix = 0;
  var rows = orders.getRange(2, 1, last - 1, ORDER_COLS.length).getValues();
  rows.forEach(function (r, i) {
    var rowNo = i + 2, name = String(r[0]).trim(), text = String(r[1]), status = String(r[6]);
    if (!name || !text || (status.trim() && !(retry === true && RETRY_STATUS.test(status)))) return;
    var order = parseOrder_(text);
    var before = savedBefore_(order, rows, psids, i);
    if (before) {
      orders.getRange(rowNo, 3, 1, 6).setValues([[order.orderNo, '', before, '', 'Saved (duplicate message ignored)', '']]);
      return;
    }
    var problems = [];
    if (!order.items.length) problems.push('No items found in the order message.');
    var lines = [], total = 0, sold = [];
    order.items.forEach(function (oi) {
      var p = products[norm_(oi.name)];
      if (!p) { problems.push('Item not found in Products: "' + oi.name + '"'); return; }
      var it = qboItem_(p.full, p.name);
      if (!it) { problems.push('Item not found in QuickBooks: "' + p.full + '"'); return; }
      var amount = lineAmount_(oi.qty, oi.price);
      total += amount;
      sold.push({ name: p.name, qty: oi.qty, amount: amount });
      lines.push({ DetailType: 'SalesItemLineDetail', Amount: amount, Description: p.desc || p.name,
                   SalesItemLineDetail: { ItemRef: { value: it.Id }, Qty: oi.qty, UnitPrice: lineRate_(oi.qty, oi.price) } });
    });
    var disc = orderDiscount_(sold), discNote = '';
    total = Math.round((total - disc.off) * 100) / 100;
    if (disc.off) lines.push({ DetailType: 'DiscountLineDetail', Amount: disc.off, DiscountLineDetail: { PercentBased: false, DiscountAccountRef: { value: DISCOUNT_ACCOUNT } } });
    if (order.discount && order.discount !== disc.off) discNote = 'Discount in the message was ' + peso_(order.discount) + '; the invoice has ' + peso_(disc.off) + '. Please check.';
    var psid = psids[i], link = psid ? links[psid] : null, linkedCust = null, nameNote = '';
    if (link && link.id) {
      try { linkedCust = qboGet_('customer/' + link.id).Customer; } catch (e) { linkedCust = null; }
      if (linkedCust && linkedCust.Active === false) linkedCust = null;
    }
    var match, custName, issue = '';
    if (linkedCust) {
      match = { status: 'match', customer: linkedCust.DisplayName, linked: true };
      if (link.name && norm_(link.name) !== norm_(name)) nameNote = 'Messenger name changed (was "' + link.name + '"); matched by Messenger ID';
    } else {
      match = matchCustomer_(name, customerCandidates_(name, customers));
    }
    if (match.status === 'match') custName = match.customer;
    else {
      custName = REVIEW_CUSTOMER;
      issue = match.status === 'duplicate'
        ? 'Duplicate name: "' + name + '" matches ' + match.candidates.length + ' customers (' + match.candidates.join(', ') + '). Please select the correct customer.'
        : 'No Match on record: Messenger name "' + name + '" not found in Customer list. Please verify the customer and update the invoice.';
    }
    var cust = null;
    if (!problems.length) {
      cust = linkedCust || qboCustomer_(custName);
      if (!cust) problems.push('Customer "' + custName + '" not found in QuickBooks.');
    }
    if (problems.length) {
      orders.getRange(rowNo, 3, 1, 6).setValues([[order.orderNo, custName, '', total, 'Needs fixing', problems.concat(issue ? [issue] : []).join('\n')]]);
      fix++;
      return;
    }
    try {
      if (status.trim()) {
        var found = findInvoice_(order, name, cust.Id, total, lines);
        if (found.saved) {
          markSaved_(order.orderNo, name, psid, found.saved.DocNumber);
          r[4] = found.saved.DocNumber; r[6] = 'Saved in QuickBooks';
          orders.getRange(rowNo, 3, 1, 6).setValues([[order.orderNo, found.saved.CustomerRef.name, found.saved.DocNumber, Number(found.saved.TotalAmt), 'Saved in QuickBooks', 'Invoice was already in QuickBooks.']]);
          saved++;
          return;
        }
        if (found.check.length && !/^Make invoice/i.test(status)) {
          orders.getRange(rowNo, 3, 1, 6).setValues([[order.orderNo, custName, '', total, 'Check first', 'May already be invoiced: ' +
            found.check.slice(0, 3).map(function (v) { return v.DocNumber + ' ' + v.CustomerRef.name + ' ' + peso_(Number(v.TotalAmt)); }).join('; ') +
            '. If it is this order, type Saved in Status. If not, type Make invoice, then press Retry unsaved orders.']]);
          fix++;
          return;
        }
      }
      var invDay = invoiceDay_(now, order.how);
      var dateIso = Utilities.formatDate(invDay, TZ, 'yyyy-MM-dd'), prefix = Utilities.formatDate(invDay, TZ, 'yyyyMMdd');
      var docNumber = qboNextDocNumber_(dateIso, prefix);
      var bill = addrLines_(match.status === 'match' ? cust : null, match.status === 'match' ? (cust.FullyQualifiedName || cust.DisplayName) : REVIEW_CUSTOMER);
      bill = bill.slice(0, 4).concat([paymentLine_(order.payment, total)]);
      var billAddr = {};
      bill.forEach(function (l, k) { billAddr['Line' + (k + 1)] = String(l).slice(0, 500); });
      var inv = {
        CustomerRef: { value: cust.Id }, DocNumber: docNumber, TxnDate: dateIso, DueDate: dateIso, PrintStatus: 'NeedToPrint',
        Line: lines, BillAddr: billAddr,
        CustomerMemo: { value: order.how === 'Delivery' ? NOTE_DELIVERY : NOTE_PICKUP },
        PrivateNote: ['Online order ' + (order.orderNo || '(no order no.)'), order.how || 'Pick-up or delivery not stated',
                      'Notes: ' + (order.notes || 'None'), 'Messenger name: ' + name].concat(disc.off ? ['Discount: ' + disc.why] : []).concat(nameNote ? [nameNote] : []).concat(issue ? [issue] : []).join(' | ').slice(0, 4000)
      };
      var term = qboTermId_();
      if (term) inv.SalesTermRef = { value: term };
      var res = qboCall_('post', 'invoice', inv).Invoice;
      markSaved_(order.orderNo, name, psid, res.DocNumber);
      r[4] = res.DocNumber; r[6] = 'Saved in QuickBooks';          // so the same order lower in the list is seen as a duplicate
      if (psid) {
        if (match.status === 'match') {
          saveLink_(psid, name, cust.Id, cust.DisplayName, match.linked ? null : 'Matched by name');
          addToCustomerTab_(cust.DisplayName);
        } else {
          props.setProperty('PEND_' + res.Id, JSON.stringify({ psid: psid, name: name, doc: res.DocNumber }));
        }
      }
      orders.getRange(rowNo, 3, 1, 6).setValues([[order.orderNo, custName, res.DocNumber, Number(res.TotalAmt), 'Saved in QuickBooks', [nameNote, discNote, issue].filter(String).join('\n')]]);
      saved++;
      try { queuePrint_(res.Id, res.DocNumber, custName); } catch (pe) { /* printing must never block saving */ }
    } catch (err) {
      orders.getRange(rowNo, 3, 1, 6).setValues([[order.orderNo, custName, '', total, 'QuickBooks error', String(err.message || err)]]);
      fix++;
    }
  });
  if (saved || fix) setting_('Last message', saved + ' invoice(s) saved in QuickBooks' + (fix ? '; ' + fix + ' order(s) need attention (see column H)' : '') + ' — ' + Utilities.formatDate(new Date(), TZ, 'h:mm a'));
  return saved;
}

/* ============================================================ print queue (A6, 1 copy, printed by the shop computer) */
/* Automatic printing is ON HOLD (Dec 2026): the print agent is not installed. The tab works as a
 * printed-invoice tracker: open the invoice from the link, print it from QuickBooks, set Status to
 * Printed. The agent API below is kept so automatic printing can be switched back on later. */
/* Every invoice saved by this script is added to the "Print queue" tab as Waiting. The print agent on
 * the shop computer asks this web app for the next Waiting invoice, receives QuickBooks' own invoice
 * PDF (your QuickBooks invoice template, exactly as "Print or download" gives it), prints it on A6,
 * 1 copy, and reports back, and the row becomes Printed. While that computer is off, invoices simply
 * wait in the queue and print in order when it is switched on. To reprint, set a row's Status back
 * to "Waiting". */

var PRINT_COLS = ['Invoice no.', 'QuickBooks invoice ID', 'Customer', 'Queued', 'Status', 'Printed', 'Notes', 'Open in QuickBooks'];
var PRINT_RETRY_MIN = 10;                    // a job handed out but not confirmed is offered again after this

function printSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('Print queue');
  if (!sh) {
    sh = ss.insertSheet('Print queue');
    sh.getRange(1, 1, 1, PRINT_COLS.length).setValues([PRINT_COLS]).setFontWeight('bold').setBackground('#fdf1dc');
    sh.setFrozenRows(1);
    [120, 150, 220, 150, 90, 150, 300, 160].forEach(function (w, k) { sh.setColumnWidth(k + 1, w); });
    sh.getRange('B:B').setNumberFormat('@');
  }
  return sh;
}

function qboInvoiceLink_(invoiceId) {
  return '=HYPERLINK("https://qbo.intuit.com/app/invoice?txnId=' + invoiceId + '","Open invoice")';
}

/** Run once: turns the Print queue tab into a printed-invoice tracker (Status dropdown, QuickBooks
 *  links). Staff print from QuickBooks, then set Status to Printed; the time is filled in automatically. */
function setupPrintTracking() {
  var sh = printSheet_();
  sh.getRange(1, 1, 1, PRINT_COLS.length).setValues([PRINT_COLS]).setFontWeight('bold').setBackground('#fdf1dc');
  sh.setColumnWidth(8, 160);
  var rule = SpreadsheetApp.newDataValidation().requireValueInList(['Waiting', 'Printed'], true).setAllowInvalid(true).build();
  sh.getRange(2, 5, sh.getMaxRows() - 1, 1).setDataValidation(rule);
  var last = sh.getLastRow();
  if (last >= 2) {
    var ids = sh.getRange(2, 2, last - 1, 1).getValues();
    sh.getRange(2, 8, last - 1, 1).setFormulas(ids.map(function (r) { return [r[0] ? qboInvoiceLink_(r[0]) : '']; }));
  }
  return 'Print tracking ready';
}

/** Runs every 10 minutes: marks Waiting rows as Printed once QuickBooks shows the invoice as printed
 *  (Print status = Print complete, set when it is printed from QuickBooks). */
function syncPrintedFromQbo_() {
  if (!qboConnected_()) return 0;
  var sh = printSheet_(), last = sh.getLastRow();
  if (last < 2) return 0;
  var rows = sh.getRange(2, 1, last - 1, 5).getValues(), waiting = {};
  rows.forEach(function (r, i) { if (/^(Waiting|Sending)$/.test(String(r[4])) && r[1]) waiting[String(r[1])] = i + 2; });
  var ids = Object.keys(waiting), marked = 0;
  for (var k = 0; k < ids.length; k += 50) {
    var chunk = ids.slice(k, k + 50).map(function (id) { return "'" + qboEsc_(id) + "'"; }).join(',');
    var inv = qboQuery_('select Id, PrintStatus from Invoice where Id in (' + chunk + ')').Invoice || [];
    inv.forEach(function (x) {
      if (x.PrintStatus === 'PrintComplete' && waiting[String(x.Id)]) {
        var row = waiting[String(x.Id)];
        sh.getRange(row, 5, 1, 3).setValues([['Printed', nowText_(), 'Printed in QuickBooks']]);
        marked++;
      }
    });
  }
  return marked;
}

/** Runs every minute (own trigger): quick exit when nothing is Waiting. */
function syncPrinted() { return syncPrintedFromQbo_(); }

/** Run once from the editor: checks QuickBooks for printed invoices every minute. */
function setupPrintSync() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'syncPrinted') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('syncPrinted').timeBased().everyMinutes(1).create();
  return 'Print check runs every minute';
}

/** Print queue edits: Status → Printed stamps the time; back to Waiting clears it. */
function onPrintQueueEdit_(range) {
  if (range.getColumn() !== 5 || range.getRow() < 2) return;
  var sh = range.getSheet();
  for (var r = range.getRow(); r < range.getRow() + range.getNumRows(); r++) {
    var v = String(sh.getRange(r, 5).getValue());
    if (v === 'Printed' && !sh.getRange(r, 6).getValue()) sh.getRange(r, 6).setValue(nowText_());
    if (v === 'Waiting') sh.getRange(r, 6).setValue('');
  }
}

function printKey_() {
  var p = qboProps_(), k = p.getProperty('PRINT_KEY');
  if (!k) { k = Utilities.getUuid().replace(/-/g, ''); p.setProperty('PRINT_KEY', k); }
  return k;
}

function nowText_() { return Utilities.formatDate(new Date(), TZ, 'd MMM yyyy, h:mm a'); }

function queuePrint_(invoiceId, docNumber, customer) {
  var sh = printSheet_();
  sh.appendRow([docNumber, String(invoiceId), customer || '', nowText_(), 'Waiting', '', '']);
  sh.getRange(sh.getLastRow(), 8).setFormula(qboInvoiceLink_(invoiceId));
}

/** Web API used by the print agent: ?print=next | done | fail &key=PRINT_KEY [&row=&doc=&msg=] */
function printApi_(q) {
  var out = function (o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); };
  if (!q.key || q.key !== qboProps_().getProperty('PRINT_KEY')) return out({ ok: false, error: 'bad key' });
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(20000)) return out({ ok: false, error: 'busy, try again' });
  try {
    var sh = printSheet_(), last = sh.getLastRow();
    if (q.print === 'next') {
      if (last < 2) return out({ ok: true, none: true });
      var rows = sh.getRange(2, 1, last - 1, PRINT_COLS.length).getValues(), now = Date.now();
      for (var i = 0; i < rows.length; i++) {
        var st = String(rows[i][4]), sentAt = Number(qboProps_().getProperty('PRINTSENT_' + (i + 2)) || 0);
        var due = st === 'Waiting' || (st === 'Sending' && now - sentAt > PRINT_RETRY_MIN * 60000);
        if (!due) continue;
        var rowNo = i + 2, doc = String(rows[i][0]);
        var pdf = qboInvoicePdf_(rows[i][1], doc);
        sh.getRange(rowNo, 5).setValue('Sending');
        qboProps_().setProperty('PRINTSENT_' + rowNo, String(now));
        return out({ ok: true, row: rowNo, doc: doc, file: 'Invoice ' + doc + '.pdf', pdf: Utilities.base64Encode(pdf.getBytes()) });
      }
      return out({ ok: true, none: true });
    }
    var r = Number(q.row);
    if (!(r >= 2 && r <= last) || String(sh.getRange(r, 1).getValue()) !== String(q.doc)) return out({ ok: false, error: 'row not found' });
    qboProps_().deleteProperty('PRINTSENT_' + r);
    if (q.print === 'done') {
      sh.getRange(r, 5, 1, 3).setValues([['Printed', nowText_(), q.printer ? 'Printer: ' + q.printer : '']]);
      return out({ ok: true });
    }
    if (q.print === 'fail') {
      sh.getRange(r, 5, 1, 3).setValues([['Waiting', '', 'Last try failed ' + nowText_() + ': ' + String(q.msg || '').slice(0, 300)]]);
      return out({ ok: true });
    }
    return out({ ok: false, error: 'unknown action' });
  } catch (err) {
    return out({ ok: false, error: String(err.message || err) });
  } finally { lock.releaseLock(); }
}

/** QuickBooks' own PDF of the invoice (same as Print or download in QuickBooks). */
function qboInvoicePdf_(invoiceId, docNumber) {
  var url = QBO_API + qboProps_().getProperty('QBO_REALM') + '/invoice/' + invoiceId + '/pdf?minorversion=' + QBO_MINOR;
  var opt = { method: 'get', muteHttpExceptions: true, headers: { Authorization: 'Bearer ' + qboAccess_(), Accept: 'application/pdf' } };
  var res = UrlFetchApp.fetch(url, opt);
  if (res.getResponseCode() === 401) {
    qboProps_().deleteProperty('QBO_EXPIRES');
    opt.headers.Authorization = 'Bearer ' + qboAccess_();
    res = UrlFetchApp.fetch(url, opt);
  }
  if (res.getResponseCode() >= 300) throw new Error('QuickBooks PDF error ' + res.getResponseCode() + ': ' + res.getContentText().slice(0, 200));
  return res.getBlob().setName('Invoice ' + (docNumber || invoiceId) + '.pdf');
}

/** Run once from the editor after this update: creates the Print queue tab and shows the Printer key
 *  in Settings. */
function setupPrinting() {
  printSheet_();
  var st = ss_().getSheetByName('Settings');
  var have = st.getRange(2, 1, Math.max(st.getLastRow() - 1, 1), 1).getValues().map(function (r) { return r[0]; });
  if (have.indexOf('Printer key') < 0) st.appendRow(['Printer key', '', 'Secret for the print agent on the shop computer (paste into its config file). Do not share.']);
  setting_('Printer key', printKey_());
  return 'Printing ready';
}

/** Editor helper: emails QuickBooks' PDF of the latest invoice to this account, to check it without printing. */
function emailSamplePrint() {
  var sh = printSheet_(), inv;
  if (sh.getLastRow() >= 2) inv = qboGet_('invoice/' + sh.getRange(sh.getLastRow(), 2).getValue()).Invoice;
  else inv = (qboQuery_('select * from Invoice orderby MetaData.CreateTime desc maxresults 1').Invoice || [])[0];
  if (!inv) throw new Error('No invoice found.');
  var pdf = qboInvoicePdf_(inv.Id, inv.DocNumber);
  GmailApp.sendEmail(Session.getEffectiveUser().getEmail(), 'Print sample (QuickBooks invoice)', 'QuickBooks PDF of invoice ' + inv.DocNumber + '.', { attachments: [pdf] });
  return 'Sample emailed';
}

/* ============================================================ product photo sync (QuickBooks → shop) */
/* Once a day: finds QuickBooks products whose photo is new or changed and hands their download links
 * to the shop's GitHub repo (photos/import/qbo-*.json). The GitHub photo step downloads them into
 * photos/ (named after the product, replacing older photos) and makes the framed shop tiles.
 * Needs Script property GITHUB_TOKEN: a fine-grained GitHub token for repo bunnypots/bunnypots.github.io
 * with "Contents: Read and write". Progress is listed in the "Photo sync" tab. */

var GH_REPO = 'bunnypots/bunnypots.github.io', GH_BRANCH = 'main';
var PHOTO_BASELINE = '2026-12-19T00:00:00+08:00';   // photos were copied from QuickBooks on this date
var PHOTO_MAX_PER_RUN = 60;
var PHOTO_EXTS = /\.(jpe?g|png|webp)$/i;

function photoKey_(name) {
  return String(name || '').toLowerCase().normalize('NFD').replace(/[\u0300-\u036f]/g, '')
    .replace(/&/g, 'and').replace(/[^a-z0-9]/g, '');
}

function photoSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('Photo sync');
  if (!sh) {
    sh = ss.insertSheet('Photo sync');
    sh.getRange(1, 1, 1, 5).setValues([['QuickBooks item ID', 'Product', 'Photo file', 'QuickBooks photo updated', 'Sent to shop']])
      .setFontWeight('bold').setBackground('#fdf1dc');
    sh.setFrozenRows(1);
    [130, 300, 320, 190, 190].forEach(function (w, k) { sh.setColumnWidth(k + 1, w); });
    sh.getRange('A:A').setNumberFormat('@');
  }
  return sh;
}

function gh_(method, path, body) {
  var token = qboProps_().getProperty('GITHUB_TOKEN');
  if (!token) throw new Error('GITHUB_TOKEN is not set in Script properties.');
  var opt = { method: method, muteHttpExceptions: true, contentType: 'application/json',
              headers: { Authorization: 'Bearer ' + token, Accept: 'application/vnd.github+json', 'X-GitHub-Api-Version': '2022-11-28' } };
  if (body) opt.payload = JSON.stringify(body);
  var res, url = 'https://api.github.com/repos/' + GH_REPO + path;
  for (var tries = 0; ; tries++) {
    try { res = UrlFetchApp.fetch(url, opt); if (res.getResponseCode() < 500) break; } catch (e) { if (tries >= 3) throw e; }
    if (tries >= 3) break;
    Utilities.sleep(3000 * (tries + 1));           // brief network hiccups: try again
  }
  var code = res.getResponseCode();
  if (code >= 300) throw new Error('GitHub ' + code + ' on ' + path + ': ' + res.getContentText().slice(0, 300));
  return code === 204 ? {} : JSON.parse(res.getContentText());
}

/** QuickBooks product photos: one per item (the newest), with item name and update time. */
function qboItemPhotos_() {
  var names = {}, start = 1, page;
  do {
    page = qboQuery_('select Id, Name from Item startposition ' + start + ' maxresults 1000').Item || [];
    page.forEach(function (it) { names[it.Id] = it.Name; });
    start += 1000;
  } while (page.length === 1000);
  var photos = {};
  start = 1;
  do {
    page = qboQuery_('select * from Attachable startposition ' + start + ' maxresults 1000').Attachable || [];
    page.forEach(function (a) {
      if (!a.FileName || !PHOTO_EXTS.test(a.FileName) && !/^image\//i.test(a.ContentType || '')) return;
      (a.AttachableRef || []).forEach(function (r) {
        var ref = r.EntityRef || {};
        if (ref.type !== 'Item' || !names[ref.value]) return;
        var upd = (a.MetaData && a.MetaData.LastUpdatedTime) || '';
        var cur = photos[ref.value];
        if (!cur || upd > cur.updated) photos[ref.value] = { itemId: ref.value, name: names[ref.value], attId: a.Id, fileName: a.FileName, updated: upd };
      });
    });
    start += 1000;
  } while (page.length === 1000);
  return photos;
}

/** Daily job (and editor button): sends new/changed QuickBooks product photos to the shop. */
function syncPhotos() {
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(60000)) return 'busy';
  try {
    var sh = photoSheet_(), last = sh.getLastRow(), done = {};
    if (last >= 2) sh.getRange(2, 1, last - 1, 5).getValues().forEach(function (r, i) {
      done[String(r[0])] = { row: i + 2, updated: String(r[3]) };
    });
    var photos = qboItemPhotos_();
    // What the shop already has, by product key
    var listing = gh_('get', '/contents/photos?ref=' + GH_BRANCH), have = {};
    (Array.isArray(listing) ? listing : []).forEach(function (f) {
      if (f.type === 'file' && PHOTO_EXTS.test(f.name)) {
        var k = photoKey_(f.name.replace(PHOTO_EXTS, ''));
        (have[k] = have[k] || []).push(f.path);
      }
    });
    var todo = Object.keys(photos).map(function (id) { return photos[id]; }).filter(function (p) {
      var d = done[p.itemId];
      if (d) return p.updated > d.updated;
      return !have[photoKey_(p.name)] || p.updated > PHOTO_BASELINE;   // first time: missing, or changed since the copy
    });
    // Record items that are already in the shop and unchanged, so they are not checked again
    var now = nowText_(), newRows = [];
    Object.keys(photos).forEach(function (id) {
      var p = photos[id];
      if (!done[id] && todo.indexOf(p) < 0) newRows.push([id, p.name, '(already in shop)', p.updated, now]);
    });
    if (newRows.length) sh.getRange(sh.getLastRow() + 1, 1, newRows.length, 5).setValues(newRows);
    if (!todo.length) { setting_('Last message', 'Photo sync: no new photos — ' + Utilities.formatDate(new Date(), TZ, 'h:mm a')); return 'no new photos'; }

    // QuickBooks' temporary photo links are too long for Apps Script to download, so the links are
    // handed to GitHub in a small queue file; the GitHub photo step downloads them (links last 15 min).
    var batch = todo.slice(0, PHOTO_MAX_PER_RUN), queue = [], sent = [];
    batch.forEach(function (p) {
      try {
        var att = qboGet_('attachable/' + p.attId).Attachable;
        if (!att.TempDownloadUri) throw new Error('no download link');
        var ext = ((p.fileName.match(PHOTO_EXTS) || ['.jpg'])[0]).toLowerCase();
        if (ext === '.jpeg') ext = '.jpg';
        var safe = String(p.name).replace(/[\\/:*?"<>|#%]+/g, ' ').replace(/\s+/g, ' ').trim();
        queue.push({ name: safe, url: att.TempDownloadUri, ext: ext });
        sent.push({ p: p, path: 'photos/' + safe + ext });
      } catch (e) {
        sent.push({ p: p, error: String(e.message || e) });
      }
    });
    var ok = sent.filter(function (x) { return !x.error; });
    if (queue.length) {
      var qname = 'photos/import/qbo-' + Utilities.formatDate(new Date(), TZ, 'yyyyMMdd-HHmmss') + '.json';
      gh_('put', '/contents/' + qname.split('/').map(encodeURIComponent).join('/'), {
        message: 'Product photos from QuickBooks (' + queue.length + ')',
        content: Utilities.base64Encode(JSON.stringify(queue), Utilities.Charset.UTF_8),
        branch: GH_BRANCH
      });
    }
    sent.forEach(function (x) {
      var d = done[x.p.itemId];
      var row = [x.p.itemId, x.p.name, x.error ? 'Not sent: ' + x.error : x.path.replace('photos/', ''), x.error ? (d ? d.updated : '') : x.p.updated, now];
      if (d) sh.getRange(d.row, 1, 1, 5).setValues([row]); else sh.appendRow(row);
    });
    var more = todo.length - batch.length;
    var msg = 'Photo sync: ' + ok.length + ' photo(s) sent to the shop' + (sent.length - ok.length ? ', ' + (sent.length - ok.length) + ' failed' : '') + (more > 0 ? ', ' + more + ' more next run' : '');
    setting_('Last message', msg + ' — ' + Utilities.formatDate(new Date(), TZ, 'h:mm a'));
    return msg;
  } finally { lock.releaseLock(); }
}

/** Editor helper: shows what the next sync would send, without sending anything. */
function previewPhotoSync() {
  var photos = qboItemPhotos_(), ids = Object.keys(photos);
  var after = ids.filter(function (id) { return photos[id].updated > PHOTO_BASELINE; });
  Logger.log('Products with a photo in QuickBooks: ' + ids.length + ' | changed since ' + PHOTO_BASELINE + ': ' + after.length);
  after.slice(0, 30).forEach(function (id) { Logger.log(photos[id].name + '  (' + photos[id].updated + ')'); });
  return ids.length + ' with photos, ' + after.length + ' changed';
}

/** Run once: daily photo sync at about 6 AM. */
function setupPhotoSync() {
  ScriptApp.getProjectTriggers().forEach(function (t) { if (t.getHandlerFunction() === 'syncPhotos') ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('syncPhotos').timeBased().everyDays(1).atHour(6).create();
  photoSheet_();
  return 'Photo sync runs daily around 6 AM';
}

/* ============================================================ Messenger ID ↔ QuickBooks customer links */
/* Each Messenger account has a permanent ID that stays the same when the person changes their
 * Messenger name. Once a customer is known (matched by name, or you fix a "For Review" invoice in
 * QuickBooks), the ID is linked to that QuickBooks customer and later orders follow the link. */

function linksSheet_() {
  var ss = ss_(), sh = ss.getSheetByName('Customer links');
  if (!sh) {
    sh = ss.insertSheet('Customer links');
    sh.getRange(1, 1, 1, 6).setValues([['Messenger ID', 'Latest Messenger name', 'QuickBooks customer', 'QuickBooks customer ID', 'How linked', 'Last updated']])
      .setFontWeight('bold').setBackground('#fdf1dc');
    sh.setFrozenRows(1);
    [170, 220, 240, 120, 300, 150].forEach(function (w, k) { sh.setColumnWidth(k + 1, w); });
    sh.getRange('A:A').setNumberFormat('@');
  }
  return sh;
}

function readLinks_() {
  var sh = linksSheet_(), out = {};
  if (sh.getLastRow() > 1) sh.getRange(2, 1, sh.getLastRow() - 1, 4).getValues().forEach(function (r, k) {
    var id = String(r[0] || '').trim();
    if (id) out[id] = { row: k + 2, name: String(r[1]), cust: String(r[2]), id: String(r[3] || '') };
  });
  return out;
}

/** Adds or updates one link. how = null keeps the existing "How linked" text. */
function saveLink_(psid, name, custId, custName, how) {
  var sh = linksSheet_(), links = readLinks_(), when = Utilities.formatDate(new Date(), TZ, 'd MMM yyyy, h:mm a');
  var l = links[psid];
  if (l) {
    sh.getRange(l.row, 2, 1, 3).setValues([[name, custName, String(custId)]]);
    if (how) sh.getRange(l.row, 5).setValue(how);
    sh.getRange(l.row, 6).setValue(when);
  } else {
    sh.appendRow([psid, name, custName, String(custId), how || 'Linked', when]);
  }
}

function addToCustomerTab_(displayName) {
  var cv = ss_().getSheetByName('Customers');
  var have = cv.getLastRow() > 1 ? cv.getRange(2, 1, cv.getLastRow() - 1, 1).getValues().map(function (r) { return norm_(r[0]); }) : [];
  if (have.indexOf(norm_(displayName)) < 0) cv.appendRow([displayName, '', '', '']);
}

/** Runs every 10 minutes: when a "For Review" invoice has been changed to a real customer in
 *  QuickBooks, remember that customer for the Messenger account that placed the order. */
function learnLinks_() {
  if (!qboConnected_()) return 0;
  var props = qboProps_(), all = props.getProperties(), learned = 0;
  Object.keys(all).forEach(function (k) {
    if (k.indexOf('PEND_') !== 0) return;
    var info = JSON.parse(all[k]), inv = null;
    try { inv = qboGet_('invoice/' + k.slice(5)).Invoice; } catch (e) {
      if (/not found|Object Not Found|6240|610/i.test(String(e.message))) props.deleteProperty(k);
      return;
    }
    if (!inv) return;
    var ref = inv.CustomerRef || {};
    if (ref.name && ref.name !== REVIEW_CUSTOMER) {
      saveLink_(info.psid, info.name, ref.value, ref.name, 'Learned from corrected invoice ' + (inv.DocNumber || info.doc));
      addToCustomerTab_(ref.name);
      props.deleteProperty(k);
      learned++;
    }
  });
  return learned;
}

/* ============================================================ orders from Messenger (via the Netlify relay) */

/** The relay posts {key, name, text, mid} here for each new "NEW ORDER" message. */
function doPost(e) {
  var out = function (o) { return ContentService.createTextOutput(JSON.stringify(o)).setMimeType(ContentService.MimeType.JSON); };
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { return out({ ok: false, error: 'bad json' }); }
  if (!body.key || body.key !== qboProps_().getProperty('RELAY_KEY')) return out({ ok: false, error: 'bad key' });
  var name = String(body.name || '').trim(), text = String(body.text || '');
  var psid = String(body.psid || '');
  if (body.staff) { arStaff_(psid); return out({ ok: true, staff: true }); }          // staff replied in Business Suite
  if (!/NEW ORDER/i.test(text)) return out({ ok: true, typed: arTyped_(name, text, psid) });
  var lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    if (body.mid) {
      if (qboProps_().getProperty('MID_' + body.mid)) return out({ ok: true, skipped: 'duplicate' });
      qboProps_().setProperty('MID_' + body.mid, '1');
    }
    var pre = arBeforeSave_(text);                                                    // stock check (only when Auto-reply is ticked)
    var ord = ss_().getSheetByName('Orders');
    ord.appendRow([name || '(unknown Messenger name)', text, '', '', '', '', pre && pre.hold ? AR_HOLD : '', pre ? pre.note : '', psid]);
    var rowNo = ord.getLastRow();
    if (ord.getRange(1, 9).getValue() !== 'Messenger ID') ord.getRange(1, 9).setValue('Messenger ID').setFontWeight('bold');
    var n = qboConnected_() ? saveOrdersToQuickBooks() : (prepareInvoices(), 0);
    arAfterSave_(name, psid, text, rowNo, pre);
    return out({ ok: true, saved: n });
  } finally { lock.releaseLock(); }
}

/** Adds the QuickBooks/relay rows to Settings (safe to run again). Run once after updating the code. */
function setupQuickBooks() {
  var st = ss_().getSheetByName('Settings');
  var have = st.getRange(2, 1, Math.max(st.getLastRow() - 1, 1), 1).getValues().map(function (r) { return r[0]; });
  var add = [
    ['Connect QuickBooks', false, 'Tick to get the QuickBooks connection link (needs QBO_CLIENT_ID and QBO_CLIENT_SECRET in Script properties).'],
    ['QuickBooks connection', 'Not connected', 'When connected, new orders are saved as QuickBooks invoices automatically (no CSV import needed).'],
    ['Relay key', '', 'Secret for the Netlify relay (copy into Netlify as APPS_SCRIPT_KEY). Do not share.']
  ].filter(function (r) { return have.indexOf(r[0]) < 0; });
  if (add.length) {
    var start = st.getLastRow() + 1;
    st.getRange(start, 1, add.length, 3).setValues(add);
    add.forEach(function (r, k) { if (r[1] === false) st.getRange(start + k, 2).insertCheckboxes(); });
  }
  var p = qboProps_();
  if (!p.getProperty('RELAY_KEY')) p.setProperty('RELAY_KEY', Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, ''));
  setting_('Relay key', p.getProperty('RELAY_KEY'));
  if (qboConnected_()) setting_('QuickBooks connection', 'Connected');
  UrlFetchApp.fetch(QBO_DISCOVERY);  // asks for permission to connect to outside services
  return 'QuickBooks settings added';
}

/**
 * Expense tracker: Google Sheet as the database, this script as the server.
 * Paste into the Apps Script project that belongs to the sheet (Extensions > Apps Script).
 */
var EXPENSES = 'Expenses';
var SETTINGS = 'Settings';
var HEAD = ['ID', 'Date', 'Amount', 'Category', 'Note', 'Location', 'Saved at', 'Trip', 'Kind', 'Person'];
/* Kind is empty for spending. The rest are kept out of what you spent. */
/* 'saved' is no longer used: rows of that kind stay in the sheet, and the page leaves them out. */
var KINDS = ['', 'income', 'saved', 'loan', 'work'];
var DEFAULTS = {
  current: 'Mumbai',
  locations: ['Mumbai'],
  categories: ['Food', 'Commute', 'Groceries', 'Rent', 'Bills', 'Flights', 'Shopping', 'Personal care', 'Health', 'Fun', 'Gifts', 'Deposit', 'Other'],
  budgets: {},
  rentTill: '',
  trips: [],
  products: [],
  reminders: [],
  skips: {}
};
/* A payment is an expense in this category, with the product's name as its note. */
var REPAY = 'Loan repayment';
var REPEATS = ['once', 'week', 'month', 'quarter', 'half', 'year'];

/**
 * Picks a category from the words in a note. The first match wins.
 * The page uses the same list to suggest a category while you type.
 */
var RULES = [
  ['Loan repayment', '\\bemi\\b|loan repay'],
  ['Flights', 'flight|airport'],
  ['Rent', '\\brent\\b|verification|documentation'],
  ['Deposit', 'deposit'],
  ['Bills', 'electric|wi-?fi|recharge|internet|\\bbill\\b|\\bgas\\b'],
  ['Health', 'protein|medicine|pharmacy|doctor'],
  ['Groceries', 'grocer|dmart|supermarket'],
  ['Food', '\\btea\\b|chai|coffee|lunch|dinner|breakfast|snack|cake|ice ?cre|juice|banana|milk|^water|momo|fruit|dosa|idly|idli|sweets|chicken|puri\\b|manchurian|popeyes|vada|biri?yani|cookies|munch|lassi|limca|chaas|rabdi|sides|cooking'],
  ['Fun', 'movie|sunset ride|sgnp|concert'],
  ['Commute', '\\bauto\\b|\\bcab\\b|\\bbike\\b|train|\\bbus\\b|metro|taxi|uber|\\bola\\b|rapido|petrol'],
  ['Personal care', '\\biron|laundry|washing|haircut|nail cutter|shampoo|body wash|massage|tissue|soap'],
  ['Gifts', 'gift|engagement|wedding|birthday|secret santa'],
  ['Shopping', '\\bbag\\b|pillow|bedsheet|\\bcap\\b|clips|glass|earplugs|shoes|shirt|clothes']
];

/* The phone app. PAGE is where it is installed from, DATA is the link it reads and writes through. */
var PHONE = { page: '', data: '' };

/** Only the owner gets the page. The phone app uses doPost with its key instead. */
function doGet() {
  if (!isOwner_()) return ContentService.createTextOutput('Nothing to see here.');
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Expenses')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

/* ---------- called from the page, by the owner only ---------- */

function load() { owner_(); return load_(); }
function saveExpense(e) { owner_(); return saveExpense_(e); }
function deleteExpenses(ids) { owner_(); return deleteExpenses_(ids); }
function saveSettings(patch) { owner_(); return saveSettings_(patch); }
function backup(again) { owner_(); return backup_(again); }
function importPreview(url) { owner_(); return importPreview_(url); }
function importRows(opts) { owner_(); return importRows_(opts); }

/** The link that sets up a phone, as text and as a QR code. renew: makes a new key, so older phones stop working. */
function phoneLink(renew) {
  owner_();
  if (!PHONE.page || !PHONE.data) throw new Error('The phone app is not set up yet.');
  var props = PropertiesService.getScriptProperties();
  var key = props.getProperty('PHONE_KEY');
  if (!key || renew) {
    key = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '');
    props.setProperty('PHONE_KEY', key);
  }
  var link = PHONE.page + '#' + PHONE.data.replace(/^.*\/s\/|\/exec$/g, '') + '.' + key;
  return { link: link, svg: QR_.svg(link) };
}

function isOwner_() {
  var who = Session.getActiveUser().getEmail();
  return !!who && who === Session.getEffectiveUser().getEmail();
}

function owner_() {
  if (!isOwner_()) throw new Error('Open this with the Google account that owns the sheet.');
}

/* ---------- called from the phone app, with the key ---------- */

/** Body: {key, name, arg} as text. Importing is left out, because it can open other sheets. */
function doPost(e) {
  var out;
  try {
    var ask = JSON.parse(e.postData.contents);
    var key = PropertiesService.getScriptProperties().getProperty('PHONE_KEY');
    if (!key || typeof ask.key !== 'string' || hash_(ask.key) !== hash_(key)) {
      out = { denied: true };
    } else {
      var can = { load: load_, saveExpense: saveExpense_, deleteExpenses: deleteExpenses_, saveSettings: saveSettings_, backup: backup_ };
      if (!Object.prototype.hasOwnProperty.call(can, ask.name)) throw new Error('The phone app cannot do that.');
      out = { ok: can[ask.name](ask.arg) };
    }
  } catch (err) {
    out = { error: String(err && err.message || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out)).setMimeType(ContentService.MimeType.JSON);
}

/* ---------- the work itself ---------- */

function load_() {
  return { settings: readSettings_(), rules: RULES, expenses: readExpenses_(), sheetUrl: book_().getUrl(), backup: lastBackup_() };
}

/** Adds the expense, or replaces the one with the same id. Safe to retry. */
function saveExpense_(e) {
  return locked_(function () {
    var clean = check_(e);
    var sh = expenses_();
    var row = findRow_(sh, clean.id);
    writeRows_(sh, row || sh.getLastRow() + 1, [clean]);
    return clean;
  });
}

function deleteExpenses_(ids) {
  return locked_(function () {
    var sh = expenses_();
    var n = sh.getLastRow() - 1;
    if (n < 1) return 0;
    var want = {};
    ids.forEach(function (id) { want[id] = true; });
    var col = sh.getRange(2, 1, n, 1).getValues();
    var gone = 0;
    for (var i = n - 1; i >= 0; i--) {
      var end = i;
      while (i >= 0 && want[String(col[i][0])]) i--;
      if (end > i) { sh.deleteRows(i + 3, end - i); gone += end - i; }
    }
    return gone;
  });
}

/** Saves only the settings that are passed in. */
function saveSettings_(patch) {
  return locked_(function () {
    var all = readSettings_();
    Object.keys(DEFAULTS).forEach(function (k) {
      if (patch[k] === undefined) return;
      if (k === 'trips') { var was = all.trips; all.trips = trips_(patch.trips); moveTrips_(was, all.trips); return; }
      if (k === 'products') { var had = all.products; all.products = products_(patch.products); moveProducts_(had, all.products); return; }
      if (k === 'reminders') { all.reminders = reminders_(patch.reminders); return; }
      if (Array.isArray(DEFAULTS[k])) {
        var seen = {};
        all[k] = patch[k].map(function (v) { return String(v).trim().slice(0, 40); })
          .filter(function (v) {
            var low = v.toLowerCase();
            if (!v || seen[low]) return false;
            return (seen[low] = true);
          });
        if (!all[k].length) throw new Error('Keep at least one in the list.');
      } else if (typeof DEFAULTS[k] === 'object') {
        all[k] = {};
        Object.keys(patch[k]).forEach(function (c) { if (Number(patch[k][c]) > 0) all[k][c] = Number(patch[k][c]); });
      } else {
        all[k] = String(patch[k]).trim().slice(0, 40);
      }
    });
    if (all.locations.indexOf(all.current) < 0) all.locations.push(all.current);
    var sh = tab_(SETTINGS, ['Setting', 'Value']);
    var rows = Object.keys(DEFAULTS).map(function (k) { return [k, JSON.stringify(all[k])]; });
    sh.getRange(2, 1, rows.length, 2).setNumberFormat('@').setValues(rows);
    return all;
  });
}

/** Checks the list of trips: {id, name, from, to, place}. */
function trips_(list) {
  var seen = {};
  return list.map(function (t) {
    var name = String(t.name || '').trim().slice(0, 60), low = name.toLowerCase(), day = /^\d{4}-\d{2}-\d{2}$/;
    if (!name) throw new Error('Give the trip a name.');
    if (seen[low]) throw new Error('You already have a trip called ' + name + '.');
    if (!day.test(t.from) || !day.test(t.to) || t.to < t.from) throw new Error('Check the dates of ' + name + '.');
    seen[low] = true;
    return { id: String(t.id).slice(0, 40), name: name, from: t.from, to: t.to, place: String(t.place || '').trim().slice(0, 40) };
  });
}

/** Expenses carry the trip's name, so a renamed trip is renamed there too, and a deleted one is cleared. */
function moveTrips_(was, now) {
  var to = {}, any = false;
  was.forEach(function (t) {
    var same = now.filter(function (x) { return x.id === t.id; })[0];
    if (!same || same.name !== t.name) { to['=' + t.name] = same ? same.name : ''; any = true; }
  });
  if (!any) return;
  var sh = expenses_(), n = sh.getLastRow() - 1;
  if (n < 1) return;
  var cells = sh.getRange(2, 8, n, 1);
  cells.setValues(cells.getValues().map(function (r) {
    var name = unguard_(r[0]);
    return [guard_(('=' + name) in to ? to['=' + name] : name)];
  }));
}

/** Things bought on EMI. before: what was paid before the first payment entered here, which no month counts.
    each: the monthly amount. start: the day of the first payment. */
function products_(list) {
  var seen = {};
  return list.map(function (p) {
    var name = cap_(String(p.name || '').trim().slice(0, 60)), low = name.toLowerCase(), before = Math.round(Number(p.before || 0) * 100) / 100, count = Number(p.count || 0), each = Math.round(Number(p.each || 0) * 100) / 100, start = String(p.start || '');
    if (!name) throw new Error('Enter what you bought.');
    if (seen[low]) throw new Error('You already have ' + name + '.');
    if (!(before >= 0) || before > 1e9) throw new Error('Check the amount already paid for ' + name + '.');
    if (count % 1 || count < 0 || count > 600) throw new Error('Check the number of instalments of ' + name + '.');
    if (!(each >= 0) || each > 1e9) throw new Error('Check the monthly amount of ' + name + '.');
    if (start && !/^\d{4}-\d{2}-\d{2}$/.test(start)) throw new Error('Check the first payment date of ' + name + '.');
    seen[low] = true;
    return { id: String(p.id).slice(0, 40), name: name, before: before, count: count, each: each, start: start };
  });
}

/** A renamed product is renamed in its payments too. */
function moveProducts_(was, now) {
  var to = {}, any = false;
  was.forEach(function (p) {
    var same = now.filter(function (x) { return x.id === p.id; })[0];
    if (same && same.name !== p.name) { to['=' + p.name.toLowerCase()] = same.name; any = true; }
  });
  if (!any) return;
  var sh = expenses_(), n = sh.getLastRow() - 1;
  if (n < 1) return;
  var rows = sh.getRange(2, 4, n, 2).getValues();
  sh.getRange(2, 5, n, 1).setValues(rows.map(function (r) {
    var note = unguard_(r[1]), key = '=' + note.toLowerCase();
    return [guard_(unguard_(r[0]) === REPAY && key in to ? to[key] : note)];
  }));
}

/** A reminder: {id, name, amount, every, from, days, done}. days holds dates for 'month' and weekdays (0 is Sunday) for 'week'. done: handled up to this day. */
function reminders_(list) {
  var day = /^\d{4}-\d{2}-\d{2}$/;
  return list.map(function (r) {
    var name = cap_(String(r.name || '').trim().slice(0, 60)), amount = Math.round(Number(r.amount || 0) * 100) / 100;
    if (!name) throw new Error('Enter what the reminder is for.');
    if (!(amount >= 0) || amount > 1e9) throw new Error('Check the amount of ' + name + '.');
    if (REPEATS.indexOf(r.every) < 0 || !day.test(r.from)) throw new Error('Choose when to be reminded of ' + name + '.');
    var low = r.every === 'week' ? 0 : 1, high = r.every === 'week' ? 6 : 31, picks = r.every === 'week' || r.every === 'month';
    var days = picks ? (r.days || []).map(Number).filter(function (d, i, a) { return d % 1 === 0 && d >= low && d <= high && a.indexOf(d) === i; }).sort(function (a, b) { return a - b; }) : [];
    if (picks && !days.length) throw new Error('Choose the days for ' + name + '.');
    return { id: String(r.id).slice(0, 40), name: name, amount: amount, every: r.every, from: r.from, days: days, done: day.test(r.done) ? r.done : '' };
  });
}

/* ---------- the backup: one file, with a tab for each day kept ---------- */

function lastBackup_() {
  var props = PropertiesService.getScriptProperties(), id = props.getProperty('BACKUP_ID');
  return { day: props.getProperty('BACKUP_DAY') || '', url: id ? 'https://docs.google.com/spreadsheets/d/' + id + '/edit' : '' };
}

/** Copies the expenses and settings into the backup file, once a day. again: replaces today's copy. */
function backup_(again) {
  return locked_(function () {
    var props = PropertiesService.getScriptProperties(), tz = book_().getSpreadsheetTimeZone(), now = new Date();
    var day = Utilities.formatDate(now, tz, 'yyyy-MM-dd'), name = Utilities.formatDate(now, tz, 'd MMM yyyy');
    if (!again && props.getProperty('BACKUP_DAY') === day) return lastBackup_();
    if (!readExpenses_().length) throw new Error('There are no expenses to back up.');
    var id = props.getProperty('BACKUP_ID'), file, blank;
    if (id) {
      try { file = SpreadsheetApp.openById(id); }
      catch (err) { throw new Error('The backup file could not be opened. If you deleted it, restore it from the bin in Google Drive.'); }
    } else {
      file = SpreadsheetApp.create('Expense tracker backup');
      file.setSpreadsheetTimeZone(tz);
      blank = file.getSheets()[0];
      props.setProperty('BACKUP_ID', file.getId());
    }
    var copy = expenses_().copyTo(file), was = file.getSheetByName(name);
    if (was) file.deleteSheet(was);
    if (blank) file.deleteSheet(blank);
    copy.setName(name);
    /* The settings sit to the right of the expenses, after an empty column. */
    var all = readSettings_(), rows = [['Setting', 'Value']].concat(Object.keys(all).map(function (k) { return [k, JSON.stringify(all[k])]; }));
    var need = HEAD.length + 3 - copy.getMaxColumns();
    if (need > 0) copy.insertColumnsAfter(copy.getMaxColumns(), need);
    copy.getRange(1, HEAD.length + 2, rows.length, 2).setNumberFormat('@').setValues(rows);
    file.setActiveSheet(copy);
    file.moveActiveSheet(1);
    tidyBackup_(file, tz);
    props.setProperty('BACKUP_DAY', day);
    return lastBackup_();
  });
}

/** Keeps the last 7 copies, and the last copy of each month for two years. Tabs that are not copies stay. */
function tidyBackup_(file, tz) {
  var months = {}, n = 0;
  file.getSheets().map(function (sh) { return { sh: sh, day: toDay_(sh.getName(), tz) }; })
    .filter(function (x) { return x.day; })
    .sort(function (a, b) { return a.day < b.day ? 1 : -1; })
    .forEach(function (x, i) {
      var m = x.day.slice(0, 7), first = !months[m];
      if (first) { months[m] = true; n++; }
      if (i >= 7 && !(first && n <= 24)) file.deleteSheet(x.sh);
    });
}

/** Lists the expense tables found in another sheet, with a count and total to check against. */
function importPreview_(url) {
  return readTables_(openByUrl_(url), '').map(function (t) {
    return {
      key: t.key, name: t.name, tab: t.tab, count: t.list.length, skipped: t.skipped,
      total: Math.round(t.list.reduce(function (n, e) { return n + e.amount * 100; }, 0)) / 100
    };
  });
}

/** opts: {url, keys: [tables to bring in], place}. Rows that were imported before are skipped. */
function importRows_(opts) {
  var found = [], skipped = 0;
  readTables_(openByUrl_(opts.url), opts.place).forEach(function (t) {
    if (opts.keys.indexOf(t.key) < 0) return;
    found = found.concat(t.list.map(check_));
    skipped += t.skipped;
  });
  return locked_(function () {
    var sh = expenses_();
    var have = {};
    readExpenses_().forEach(function (e) { have[e.id] = true; });
    var fresh = found.filter(function (e) { return !have[e.id]; });
    if (fresh.length) writeRows_(sh, sh.getLastRow() + 1, fresh);
    return {
      added: fresh.map(function (e) { return e.id; }),
      already: found.length - fresh.length,
      skipped: skipped,
      data: load_()
    };
  });
}

/* ---------- sheet access ---------- */

function book_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  if (!ss) throw new Error('Open this script from the sheet: Extensions > Apps Script.');
  return ss;
}

function tab_(name, head) {
  var ss = book_();
  var sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.getRange(1, 1, 1, head.length).setValues([head]).setFontWeight('bold');
    sh.setFrozenRows(1);
  }
  return sh;
}

function expenses_() {
  var sh = tab_(EXPENSES, HEAD);
  var head = sh.getRange(1, 1, 1, HEAD.length).getValues()[0];
  /* A sheet from an earlier version has fewer columns, so the new ones are added on the right. */
  var n = head.length;
  while (n && head[n - 1] === '') n--;
  if (n >= 7 && n < HEAD.length && head.slice(0, n).join('|') === HEAD.slice(0, n).join('|')) {
    sh.getRange(1, n + 1, 1, HEAD.length - n).setValues([HEAD.slice(n)]).setFontWeight('bold');
    head = HEAD;
  }
  if (head.join('|') !== HEAD.join('|')) {
    throw new Error('The "Expenses" tab has different columns from the ones this app uses. ' +
      'Rename that tab, reload, then bring it in with Import.');
  }
  return sh;
}

function readExpenses_() {
  var sh = expenses_();
  var n = sh.getLastRow() - 1;
  if (n < 1) return [];
  var tz = book_().getSpreadsheetTimeZone();
  return sh.getRange(2, 1, n, HEAD.length).getValues().map(function (r) {
    return {
      id: String(r[0]), date: toDay_(r[1], tz), amount: toAmount_(r[2]),
      category: unguard_(r[3]) || 'Other', note: unguard_(r[4]),
      location: repay_(unguard_(r[3]), r[7], r[8]) ? '' : unguard_(r[5]) || DEFAULTS.current, trip: unguard_(r[7]),
      kind: unguard_(r[8]), person: unguard_(r[9])
    };
  }).filter(function (e) { return e.id && e.date && e.amount; });
}

function writeRows_(sh, row, list) {
  var tz = book_().getSpreadsheetTimeZone();
  var now = new Date();
  var last = row + list.length - 1;
  if (last > sh.getMaxRows()) sh.insertRowsAfter(sh.getMaxRows(), last - sh.getMaxRows());
  var values = list.map(function (e) {
    return [e.id, Utilities.parseDate(e.date, tz, 'yyyy-MM-dd'), e.amount,
      guard_(e.category), guard_(e.note), guard_(e.location), now, guard_(e.trip || ''), guard_(e.kind || ''), guard_(e.person || '')];
  });
  sh.getRange(row, 1, list.length, 1).setNumberFormat('@');
  sh.getRange(row, 2, list.length, 1).setNumberFormat('dd mmm yyyy');
  sh.getRange(row, 3, list.length, 1).setNumberFormat('#,##0.00');
  sh.getRange(row, 4, list.length, 3).setNumberFormat('@');
  sh.getRange(row, 7, list.length, 1).setNumberFormat('dd mmm yyyy hh:mm');
  sh.getRange(row, 8, list.length, 3).setNumberFormat('@');
  sh.getRange(row, 1, list.length, HEAD.length).setValues(values);
}

function findRow_(sh, id) {
  var n = sh.getLastRow() - 1;
  if (n < 1) return 0;
  var col = sh.getRange(2, 1, n, 1).getValues();
  for (var i = 0; i < n; i++) if (String(col[i][0]) === id) return i + 2;
  return 0;
}

function readSettings_() {
  var out = JSON.parse(JSON.stringify(DEFAULTS));
  var sh = tab_(SETTINGS, ['Setting', 'Value']);
  var n = sh.getLastRow() - 1;
  if (n < 1) return out;
  sh.getRange(2, 1, n, 2).getValues().forEach(function (r) {
    if (!(r[0] in DEFAULTS)) return;
    try {
      var v = JSON.parse(r[1]);
      var d = DEFAULTS[r[0]];
      if (typeof v === typeof d && Array.isArray(v) === Array.isArray(d) && v !== null) out[r[0]] = v;
    } catch (err) { /* a cell edited by hand: keep the default */ }
  });
  return out;
}

function locked_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    var out = fn();
    SpreadsheetApp.flush();
    return out;
  } finally { lock.releaseLock(); }
}

/* ---------- checking and converting ---------- */

/** Names and notes start with a capital letter. */
function cap_(s) { return s.charAt(0).toUpperCase() + s.slice(1); }

/** A loan repayment belongs to no location. */
function repay_(category, trip, kind) { return category === REPAY && !trip && !kind; }

function check_(e) {
  var amount = Math.round(Number(e.amount) * 100) / 100;
  if (!amount || Math.abs(amount) > 1e9) throw new Error('Enter an amount.');
  if (KINDS.indexOf(e.kind || '') < 0) throw new Error('This entry has an unknown kind.');
  if (e.kind === 'loan' && !String(e.person || '').trim()) throw new Error('Enter who it was with.');
  if (!/^\d{4}-\d{2}-\d{2}$/.test(e.date)) throw new Error('Choose a date.');
  if (!/^[\w-]{4,64}$/.test(e.id)) throw new Error('This expense has no valid id.');
  var text = function (v, max) { return String(v || '').trim().slice(0, max); };
  var free = repay_(text(e.category, 40), text(e.trip, 60), e.kind);
  if (!free && !text(e.location, 40)) throw new Error('Choose a location.');
  return {
    id: e.id, date: e.date, amount: amount, category: text(e.category, 40) || 'Other',
    note: cap_(text(e.note, 200)), location: free ? '' : text(e.location, 40), trip: text(e.trip, 60),
    kind: e.kind || '', person: cap_(text(e.person, 60))
  };
}

/** Stops typed text such as "=A1" from becoming a formula. */
function guard_(s) { return /^[=+\-@']/.test(s) ? "'" + s : s; }
function unguard_(v) { return String(v).replace(/^'(?=[=+\-@'])/, ''); }

function toDay_(v, tz) {
  if (Object.prototype.toString.call(v) === '[object Date]') {
    return isNaN(v) ? '' : Utilities.formatDate(v, tz, 'yyyy-MM-dd');
  }
  var s = String(v).trim(), y, m, d, p;
  if ((p = s.match(/^(\d{4})[-\/.](\d{1,2})[-\/.](\d{1,2})/))) { y = +p[1]; m = +p[2]; d = +p[3]; }
  else if ((p = s.match(/^(\d{1,2})[-\/.](\d{1,2})[-\/.](\d{2,4})/))) { d = +p[1]; m = +p[2]; y = +p[3]; }
  else if ((p = s.match(/^(\d{1,2})[\s-]+([A-Za-z]{3})[A-Za-z]*[\s,-]+(\d{2,4})/))) {
    d = +p[1]; y = +p[3];
    m = 'janfebmaraprmayjunjulaugsepoctnovdec'.indexOf(p[2].toLowerCase()) / 3 + 1;
  } else return '';
  if (y < 100) y += 2000;
  if (m % 1 || m < 1 || m > 12 || d < 1 || d > new Date(y, m, 0).getDate()) return '';
  return y + '-' + ('0' + m).slice(-2) + '-' + ('0' + d).slice(-2);
}

function toAmount_(v) {
  if (typeof v === 'number') return v;
  var s = String(v).replace(/(₹|rs\.?|inr|,|\s|\/-)/gi, '');
  return /^-?\d*\.?\d+$/.test(s) ? Number(s) : NaN;
}

function openByUrl_(url) {
  if (!/^https:\/\/docs\.google\.com\/spreadsheets\//.test(url)) {
    throw new Error('Paste the full link of a Google Sheet.');
  }
  try { return SpreadsheetApp.openByUrl(url); }
  catch (err) { throw new Error('That sheet could not be opened. Share it with this Google account first.'); }
}

/**
 * Finds every expense table in a sheet:
 *  - tables with headings, side by side, each starting at a "date" column
 *  - small tables with no date heading: a column of dates with amounts right next to it
 * A blank date takes the date above it, so a day can be written once for many rows.
 */
function readTables_(src, place) {
  var tz = src.getSpreadsheetTimeZone(), out = [], count = {};
  var isDate = function (v) { return Object.prototype.toString.call(v) === '[object Date]' && !isNaN(v); };
  var text = function (v) { return typeof v === 'string' ? v.trim() : ''; };

  src.getSheets().forEach(function (sh) {
    if (sh.getLastRow() < 2) return;
    var all = sh.getDataRange().getValues(), used = {};

    var add = function (name, from, c) {
      var t = { key: sh.getName() + '|' + c.date, name: name, tab: sh.getName(), list: [], skipped: 0 }, day = '';
      for (var i = from; i < all.length; i++) {
        var r = all[i], own = toDay_(r[c.date], tz), raw = r[c.amount];
        var note = c.note === undefined ? c.fixed : String(r[c.note]).trim();
        if (own) day = own;
        if (raw === '' && (!note || c.fixed)) continue;
        var amount = Math.round(toAmount_(raw) * 100) / 100, stray = !own && String(r[c.date]).trim() !== '';
        if (!day || stray || !(amount > 0) || (c.fixed && !own)) { t.skipped++; continue; }
        var category = c.category === undefined ? '' : String(r[c.category]).trim();
        if (!category) category = suggest_(note);
        if (category === 'Other') category = suggest_(name);
        var key = [src.getId(), day, amount, note].join('|');
        count[key] = (count[key] || 0) + 1;
        t.list.push({
          id: 'imp-' + hash_(key + '|' + count[key]), date: day, amount: amount, category: category, note: cap_(note),
          location: (c.location === undefined ? '' : String(r[c.location]).trim()) || place
        });
      }
      if (t.list.length) out.push(t);
    };

    for (var h = 0; h < Math.min(15, all.length); h++) {
      var heads = all[h].map(text), starts = [];
      heads.forEach(function (v, i) { if (/\b(date|day|when)\b/i.test(v) && !isDate(all[h][i])) starts.push(i); });
      var before = out.length;
      starts.forEach(function (s, n) {
        var end = n + 1 < starts.length ? starts[n + 1] : heads.length;
        var pick = function (re) { for (var i = s + 1; i < end; i++) if (re.test(heads[i])) return i; };
        var c = {
          date: s, amount: pick(/^(amount|cost|price|spent|spend|debit)\b|₹/i), note: pick(/^(note|desc|detail|item|particular|remark|expense)/i),
          category: pick(/^(categor|type)/i), location: pick(/^(location|city|place)/i)
        };
        if (c.amount === undefined) return;
        for (var i = s; i <= Math.max(c.amount, c.note || 0); i++) used[i] = true;
        add(heads[s].replace(/\b(date|day|when)\b/i, '').trim() || 'Main list', h + 1, c);
      });
      if (out.length > before) break;
    }

    for (var d = 0; d + 1 < all[0].length; d++) {
      if (used[d] || used[d + 1]) continue;
      var first = -1;
      for (var i = 0; i < all.length && first < 0; i++) if (isDate(all[i][d]) && all[i][d + 1] > 0) first = i;
      if (first < 1) continue;
      var title = text(all[first - 1][d + 1]) || text(all[first - 1][d]) || 'Untitled table';
      add(title, first, { date: d, amount: d + 1, fixed: title.replace(/s$/, '') });
    }
  });
  return out;
}

function suggest_(note) {
  for (var i = 0; i < RULES.length; i++) if (new RegExp(RULES[i][1], 'i').test(note)) return RULES[i][0];
  return 'Other';
}

function hash_(s) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.MD5, s, Utilities.Charset.UTF_8)
    .map(function (b) { return ('0' + ((b + 256) % 256).toString(16)).slice(-2); }).join('');
}

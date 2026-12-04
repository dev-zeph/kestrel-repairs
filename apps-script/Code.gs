/**
 * Kestrel repairs: Google Sheet + Apps Script web app.
 *
 * Tabs:
 *   Requests  Kofi's own sheet (his columns kept, new columns added on the right)
 *   Tenants   Linda's weekly export, pasted in as-is
 *   Log       every update sent, form submitted and Gus reply (built automatically)
 *   Settings  office phone, on-call phone, demo email redirect
 *
 * Web app pages (one link, ?page=...): home, report, track, gus, marie, kofi
 */

var TZ = 'America/Halifax';
var SHEETS = { requests: 'Requests', tenants: 'Tenants', log: 'Log', settings: 'Settings' };

// Columns added to Kofi's sheet. His own columns are left exactly as they are.
var NEW_COLS = ['how_to_reach', 'contact', 'pet_entry', 'tell_tenant', 'tenant_told', 'flags', 'triage', 'triage_why'];

var REACH = ['Text', 'Email', 'Text + email', 'Family email', 'Phone call (landline)'];
var TELL = ['We\'ve got it', 'Already have it', 'Visit booked', 'Visit moved', 'Waiting on owner', 'Fixed, is it OK?'];

// Kofi's four emergencies (from his one-on-one). Used only to FLAG a row for him to look at.
// The tool never sets or changes the priority column.
// The tenant's own "URGENT" is never used: 26 of the 36 requests marked urgent were not emergencies.
var EMERGENCY_WORDS = [
  [/(water|rain)( is| 's)? (coming|pouring|leaking|dripping|gushing) (in|through|down)|(pouring|coming|leaking|dripping) (in|through) (the |my )?(ceiling|window|wall|light)|through (my |the )?ceiling|from upstairs|flood|burst|water (all )?(over|across) the floor/i, 'water coming in'],
  [/no heat|furnace (is |'s )?(out|off|dead|broken|not working|died|stopped)|heat('s| is| has been)? (off|out|not working|gone)|freezing in|pas de chauffage/i, 'no heat'],
  [/no power|power('s| is| has been)? (out|off|gone)|no electricity|lost power|pas d'?\s?(électricité|electricite|courant)/i, 'no power'],
  [/locked (myself )?out|lock(ed)? broke|can'?t get in(to)? (my|the) (unit|apartment|place)|keys? (inside|on the counter|locked in)/i, 'lockout'],
  [/smell(s|ing)? (of )?gas|gas smell|gas leak|spark|smoke|fire|burning smell|smells? burn|carbon monoxide|co alarm/i, 'safety: gas, fire or sparks'],
  [/sewage|sewer (is )?back/i, 'sewage backing up']
];

/* ------------------------------------------------------------------ */
/* Spreadsheet helpers                                                 */
/* ------------------------------------------------------------------ */

function ss_() {
  var id = PropertiesService.getScriptProperties().getProperty('SHEET_ID');
  if (id) return SpreadsheetApp.openById(id);
  return SpreadsheetApp.getActiveSpreadsheet();
}

/** Finds a tab by name, ignoring capitals and extra spaces ("requests " finds "Requests"). */
function tab_(ss, name) {
  var sh = ss.getSheetByName(name);
  if (sh) return sh;
  var want = String(name).trim().toLowerCase();
  return ss.getSheets().filter(function (t) { return t.getName().trim().toLowerCase() === want; })[0] || null;
}

function sheet_(name) {
  var sh = tab_(ss_(), name);
  if (!sh) throw new Error('Missing tab: ' + name);
  return sh;
}

/** Map of header name -> 0-based column index. */
function cols_(sh) {
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var map = {};
  head.forEach(function (h, i) { map[String(h).trim()] = i; });
  return map;
}

/** All rows of a tab as objects keyed by header, plus _row (1-based sheet row). */
function rows_(name) {
  var sh = sheet_(name);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var vals = sh.getRange(2, 1, last - 1, head.length).getValues();
  return vals.map(function (r, i) {
    var o = { _row: i + 2 };
    head.forEach(function (h, j) { o[String(h).trim()] = r[j]; });
    return o;
  }).filter(function (o) { return String(o[head[0]]).trim() !== ''; });
}

function setCell_(name, row, header, value) {
  var sh = sheet_(name);
  var c = cols_(sh)[header];
  if (c === undefined) throw new Error('Missing column ' + header + ' in ' + name);
  sh.getRange(row, c + 1).setValue(value);
}

function settings_() {
  var out = { OFFICE_PHONE: '902-555-0100', ON_CALL_PHONE: '902-555-0110', DEMO_EMAIL: '', GUS_EMAIL: '',
    OFFICE_EMAIL: '', CHECK_INBOX: 'yes', AI_SORTING: 'yes', AI_MODEL: 'gemini-flash-latest' };
  var sh = tab_(ss_(), SHEETS.settings);
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2, 1, sh.getLastRow() - 1, 2).getValues().forEach(function (r) {
    if (r[0]) out[String(r[0]).trim()] = String(r[1]).trim();
  });
  return out;
}

/* ------------------------------------------------------------------ */
/* Dates                                                               */
/* ------------------------------------------------------------------ */

/** Accepts a Date, "2026-12-04 11:00", "2026-12-04" or ""; returns Date or null. */
function toDate_(v) {
  if (!v) return null;
  if (Object.prototype.toString.call(v) === '[object Date]') return isNaN(v) ? null : v;
  var m = String(v).trim().match(/^(\d{4})-(\d{2})-(\d{2})(?:[ T](\d{1,2}):(\d{2}))?/);
  if (!m) return null;
  return new Date(+m[1], +m[2] - 1, +m[3], m[4] ? +m[4] : 0, m[5] ? +m[5] : 0);
}

function hasTime_(v) {
  if (!v) return false;
  if (Object.prototype.toString.call(v) === '[object Date]') return v.getHours() !== 0 || v.getMinutes() !== 0;
  return /\d{1,2}:\d{2}/.test(String(v));
}

function fmt_(d, pattern) { return d ? Utilities.formatDate(d, TZ, pattern) : ''; }
function dayKey_(d) { return fmt_(d, 'yyyy-MM-dd'); }
function niceDay_(d) { return fmt_(d, 'EEE, MMM d'); }
function niceTime_(d) { return fmt_(d, 'h:mm a'); }
function daysBetween_(a, b) { return Math.floor((b - a) / 86400000); }

/** "08-05" style dates in Kofi's text columns, anchored to the year of a reference date. */
function mmdd_(s, ref) {
  var m = String(s).match(/(\d{2})-(\d{2})/);
  if (!m) return null;
  var y = (ref || new Date()).getFullYear();
  var d = new Date(y, +m[1] - 1, +m[2]);
  if (ref && d < new Date(ref.getFullYear(), ref.getMonth(), ref.getDate())) d = new Date(y + 1, +m[1] - 1, +m[2]);
  return d;
}

/* ------------------------------------------------------------------ */
/* Setup (run once from the Kestrel menu)                              */
/* ------------------------------------------------------------------ */

function onOpen() {
  SpreadsheetApp.getUi().createMenu('Kestrel')
    .addItem('Today\'s calls (landline tenants)', 'showCalls')
    .addItem('Email Gus his list for tomorrow', 'emailGusTomorrow')
    .addItem('Check the office inbox now', 'checkInboxNow')
    .addItem('Open the web app', 'showWebAppLink')
    .addSeparator()
    .addItem('Refresh flags and how-to-reach', 'refreshAll')
    .addItem('Set the AI key (Gemini, free)', 'setAiKey')
    .addItem('Test the sorting (writes a Sorting test tab)', 'testSorting')
    .addItem('Set up (run once, or again after an update)', 'setup')
    .addSeparator()
    .addItem('Demo: clean up test data and save as the starting point', 'saveDemoStart')
    .addItem('Demo: reset to the starting point', 'resetDemo')
    .addToUi();
}

function setup() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  PropertiesService.getScriptProperties().setProperty('SHEET_ID', ss.getId());
  ss.setSpreadsheetTimeZone(TZ);

  var req = tab_(ss, SHEETS.requests);
  var ten = tab_(ss, SHEETS.tenants);
  if (!req || !ten) {
    SpreadsheetApp.getUi().alert('Import Kofi\'s sheet into a tab named "Requests" and Linda\'s tenant list into a tab named "Tenants" first.');
    return;
  }

  // Add the new columns on the right, once.
  var map = cols_(req);
  NEW_COLS.forEach(function (h) {
    if (map[h] === undefined) {
      var c = req.getLastColumn() + 1;
      req.getRange(1, c).setValue(h).setBackground('#e6f4ea').setFontColor('#137333').setFontWeight('bold');
      map[h] = c - 1;
    }
  });

  // Dropdowns.
  var n = Math.max(req.getMaxRows() - 1, 1);
  req.getRange(2, map.how_to_reach + 1, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(REACH, true).setAllowInvalid(true).build());
  req.getRange(2, map.tell_tenant + 1, n, 1).setDataValidation(
    SpreadsheetApp.newDataValidation().requireValueInList(TELL, true).setAllowInvalid(false).build());
  req.setFrozenRows(1);

  // Log tab.
  if (!tab_(ss, SHEETS.log)) {
    var log = ss.insertSheet(SHEETS.log);
    log.appendRow(['when', 'req', 'building', 'unit', 'who', 'what', 'how', 'message']);
    log.setFrozenRows(1);
    log.getRange(1, 1, 1, 8).setFontWeight('bold');
  }

  // Settings tab (adds any missing settings, keeps the values already there).
  ensureSettings_(ss);

  // Triggers: edits in the sheet send updates; the office inbox is checked every 5 minutes.
  ScriptApp.getProjectTriggers().forEach(function (t) {
    if (['onEditInstalled', 'checkInbox'].indexOf(t.getHandlerFunction()) >= 0) ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('onEditInstalled').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('checkInbox').timeBased().everyMinutes(5).create();

  refreshAll();
  colourRows_(req);
  SpreadsheetApp.getUi().alert('Kestrel is set up. Next: Deploy > New deployment > Web app (Execute as: me, Who has access: Anyone).');
}

/** Fill how_to_reach/contact where blank and recompute flags for every row. */
function refreshAll() {
  var tenants = tenantIndex_();
  var all = rows_(SHEETS.requests);
  var sh = sheet_(SHEETS.requests);
  var map = cols_(sh);
  var openByUnit = {};
  all.forEach(function (r) {
    if (!r.done) {
      var k = unitKey_(r.building, r.unit);
      (openByUnit[k] = openByUnit[k] || []).push({ req: r.req, what: r.what_they_said });
    }
  });
  var reach = [], contact = [], flags = [], tri = [], why = [];
  all.forEach(function (r) {
    var t = tenants[unitKey_(r.building, r.unit)];
    var auto = autoReach_(t);
    reach.push([r.how_to_reach || auto.reach]);
    contact.push([r.contact || auto.contact]);
    flags.push([flagsFor_(r, openByUnit)]);
    // Old rows get the word check only (no AI calls for the backlog). New rows get both.
    if (LEVELS.indexOf(String(r.triage)) >= 0) { tri.push([r.triage]); why.push([r.triage_why]); }
    else { var w = wordTriage_(r.what_they_said); tri.push([w.level]); why.push([w.why]); }
  });
  if (!all.length) return;
  var first = all[0]._row;
  sh.getRange(first, map.how_to_reach + 1, all.length, 1).setValues(reach);
  sh.getRange(first, map.contact + 1, all.length, 1).setValues(contact);
  sh.getRange(first, map.flags + 1, all.length, 1).setValues(flags);
  if (map.triage !== undefined) {
    sh.getRange(first, map.triage + 1, all.length, 1).setValues(tri);
    sh.getRange(first, map.triage_why + 1, all.length, 1).setValues(why);
  }
}

function unitKey_(building, unit) {
  return String(building).trim().toLowerCase() + '#' + String(unit).trim();
}

function tenantIndex_() {
  var idx = {};
  rows_(SHEETS.tenants).forEach(function (t) { idx[unitKey_(t.building, t.unit)] = t; });
  return idx;
}

function autoReach_(t) {
  if (!t || !t.tenant) return { reach: '', contact: '' };
  var mobile = String(t.phone_type).toLowerCase() === 'mobile';
  var email = String(t.email || '').trim();
  if (mobile && email) return { reach: 'Text + email', contact: t.phone + ' / ' + email };
  if (mobile) return { reach: 'Text', contact: t.phone };
  if (email) return { reach: 'Email', contact: email };
  return { reach: 'Phone call (landline)', contact: t.phone };
}

function emergencyHint_(text) {
  for (var i = 0; i < EMERGENCY_WORDS.length; i++) {
    if (EMERGENCY_WORDS[i][0].test(String(text))) return EMERGENCY_WORDS[i][1];
  }
  return '';
}

function flagsFor_(r, openByUnit) {
  var out = [];
  if (!r.done && !String(r.building || '').trim()) out.push('Who is this? Match the unit');
  if (!r.done) {
    var same = !String(r.building || '').trim() ? [] : (openByUnit[unitKey_(r.building, r.unit)] || []).filter(function (o) { return String(o.req) !== String(r.req); });
    var earlier = same.filter(function (o) { return +o.req < +r.req; });
    var parent = earlier.filter(function (o) { return sameProblem_(o.what, r.what_they_said); })[0];
    if (parent) out.push('Follow-up to #' + parent.req);
    else if (earlier.length) out.push('Same unit as #' + earlier[0].req + ', different problem?');
    if (/no one home|not expecting|dog/i.test(String(r.gus_visits)) && !r.next_visit) out.push('Rebook');
  }
  return out.join(' · ');
}

/* ------------------------------------------------------------------ */
/* Kofi edits a row                                                    */
/* ------------------------------------------------------------------ */

/**
 * Same job reported again? Kofi: "a phone call, then an email, then a voicemail a week later,
 * and each one lands as a new row." Same unit plus the same thing broken, or a chase-up that
 * doesn't name a new problem ("still waiting", "nobody's come").
 */
var PROBLEM_GROUPS = [
  /sink|tap|faucet|drip|leak/i, /toilet/i, /tub|bath|shower|drain/i, /fan\b/i, /heat|heater|furnace|radiator|thermostat|cold|chauffage/i,
  /fridge|freezer|refrigerator/i, /stove|oven|burner|range hood|hood/i, /door|lock|latch|key/i, /window|draft|blind/i,
  /light|outlet|switch|power|breaker|spark/i, /mou?ld|black spots/i, /ceiling|water coming|through the ceiling/i,
  /closet/i, /dishwasher/i, /washer|dryer|laundry/i, /mice|mouse|\bants\b|pest|cockroach|bugs/i, /smoke|alarm/i
];
function sameProblem_(a, b) {
  a = String(a || ''); b = String(b || '');
  var chase = /still|again|nobody'?s? (has )?come|no one (has )?come|any update|waiting|following up|second time|third time/i;
  var groupsA = PROBLEM_GROUPS.filter(function (g) { return g.test(a); });
  var groupsB = PROBLEM_GROUPS.filter(function (g) { return g.test(b); });
  if (!groupsB.length && chase.test(b)) return true;           // "still waiting, nobody's come"
  return groupsA.some(function (g) { return groupsB.indexOf(g) >= 0; });
}

function onEditInstalled(e) {
  if (!e || !e.range) return;
  var sh = e.range.getSheet();
  if (sh.getName() !== SHEETS.requests || e.range.getRow() < 2) return;
  var map = cols_(sh);
  var col = e.range.getColumn() - 1;
  var row = e.range.getRow();

  if (col === map.tell_tenant && e.range.getNumRows() === 1) {
    var v = String(e.range.getValue()).trim();
    if (v) {
      var res = sendUpdate_(row, v, 'Kofi');
      if (!res.ok) e.range.setNote(res.error); else e.range.clearNote();
    }
    return;
  }
  if (col === map.building || col === map.unit) {
    var r = rowObj_(row);
    if (!r.how_to_reach) {
      var auto = autoReach_(tenantIndex_()[unitKey_(r.building, r.unit)]);
      setCell_(SHEETS.requests, row, 'how_to_reach', auto.reach);
      setCell_(SHEETS.requests, row, 'contact', auto.contact);
    }
    refreshFlags_();
  }
}

function rowObj_(row) {
  var sh = sheet_(SHEETS.requests);
  var head = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var vals = sh.getRange(row, 1, 1, head.length).getValues()[0];
  var o = { _row: row };
  head.forEach(function (h, j) { o[String(h).trim()] = vals[j]; });
  return o;
}

function refreshFlags_() {
  var all = rows_(SHEETS.requests);
  if (!all.length) return;
  var openByUnit = {};
  all.forEach(function (r) {
    if (!r.done) (openByUnit[unitKey_(r.building, r.unit)] = openByUnit[unitKey_(r.building, r.unit)] || []).push({ req: r.req, what: r.what_they_said });
  });
  var sh = sheet_(SHEETS.requests);
  sh.getRange(all[0]._row, cols_(sh).flags + 1, all.length, 1)
    .setValues(all.map(function (r) { return [flagsFor_(r, openByUnit)]; }));
}

/* ------------------------------------------------------------------ */
/* Tenant updates                                                      */
/* ------------------------------------------------------------------ */

function address_(r) { return r.building + ', Unit ' + r.unit; }
function firstName_(r) {
  var n = String(r.tenant || '').replace(/\(.*?\)/g, '').trim();
  return n ? n.split(/\s+/)[0] : 'there';
}

/**
 * The public /exec link. Inside the web app, Google gives the right link; from a sheet
 * trigger it can give a different one, so the web app saves its own link the first time
 * it opens and everything else reuses it.
 */
function webUrl_() {
  var saved = PropertiesService.getScriptProperties().getProperty('WEB_URL');
  if (saved) return saved;
  try { return ScriptApp.getService().getUrl() || ''; } catch (err) { return ''; }
}

function rememberWebUrl_() {
  try {
    var url = ScriptApp.getService().getUrl() || '';
    var props = PropertiesService.getScriptProperties();
    if (/\/exec$/.test(url) && props.getProperty('WEB_URL') !== url) props.setProperty('WEB_URL', url);
  } catch (err) { /* not fatal */ }
}

/** Builds the message for one of the five updates. Returns {subject, body} or {error}. */
function message_(r, kind) {
  var s = settings_();
  var hi = 'Hi ' + firstName_(r) + ',\n\n';
  var what = String(r.what_they_said || 'your repair').replace(/^(urgent!*:?|URGENT)\s*/i, '');
  var about = 'your request about "' + what + '" at ' + address_(r);
  var sign = '\n\nKofi, Kestrel Property Management\nOffice: ' + s.OFFICE_PHONE + ' (Mon to Fri, 9 to 5)' +
    '\nFor repairs, reply to this message, call the office, or use the report link. Please don\'t text Gus directly.';
  var track = webUrl_() ? '\nCheck where it stands any time: ' + webUrl_() + '?page=track' : '';
  var visit = toDate_(r.next_visit);

  if (kind === 'We\'ve got it') {
    return { subject: 'We\'ve got your repair request (#' + r.req + ')',
      body: hi + 'We\'ve got ' + about + '. It\'s request #' + r.req + '.\n\nWe\'ll let you know when Gus is booked, at least a day ahead.' +
        '\nIf water is coming in, you have no heat or no power, or you\'re locked out, call the on-call line now: ' + s.ON_CALL_PHONE + '.' + track + sign };
  }
  if (kind === 'Visit booked' || kind === 'Visit moved') {
    if (!visit) return { error: 'Put a date and time in next_visit first, then choose ' + kind + '.' };
    var when = niceDay_(visit) + (hasTime_(r.next_visit) ? ' at ' + niceTime_(visit) : '');
    var lead = kind === 'Visit moved' ? 'Gus\'s visit has moved. ' : '';
    return { subject: (kind === 'Visit moved' ? 'New time: ' : 'Notice: ') + 'Gus is coming ' + when + ' (#' + r.req + ')',
      body: hi + lead + 'This is written notice that Gus Pottie, Kestrel\'s maintenance lead, will come to ' + address_(r) +
        ' on ' + when + ' to look at: ' + what + '.\n\n' +
        'Two quick questions, please reply:\n  1. Is there a pet in the unit? If so, can it be shut in a room?\n  2. If you\'re out, is it OK for Gus to go in?\n\n' +
        'Can\'t make that time? Reply to this message or call ' + s.OFFICE_PHONE + ' and we\'ll find another.' + track + sign };
  }
  if (kind === 'Already have it') {
    var p = r._parent || {};
    var pv = toDate_(p.next_visit);
    var status = pv ? 'Gus is booked for ' + niceDay_(pv) + (hasTime_(p.next_visit) ? ' at ' + niceTime_(pv) : '') + '.'
      : (p.quote && !/OK/i.test(String(p.landlord_ok)) ? 'It\'s waiting on the owner\'s OK, and we\'re following up.' : 'Gus isn\'t booked yet. We\'ll tell you at least a day before he comes.');
    return { subject: 'We already have this as request #' + p.req + ' (#' + r.req + ')',
      body: hi + 'Thanks for letting us know again. We already have this as request #' + p.req + ', first reported ' +
        niceDay_(toDate_(p.reported)) + ', so you don\'t need to report it again.\n\nWhere it stands: ' + status +
        '\n\nIf it has got worse (water coming in, no heat, no power, or you\'re locked out), call the on-call line now: ' + s.ON_CALL_PHONE + '.' + track + sign };
  }
  if (kind === 'Waiting on owner') {
    return { subject: 'Update on your repair (#' + r.req + '): waiting on the owner',
      body: hi + 'An update on ' + about + '.\n\nGus has looked at it and the repair needs the owner\'s OK before parts can be ordered. We\'ve asked them and we\'re following up. We\'ll tell you the visit date as soon as we have it.' + track + sign };
  }
  if (kind === 'Fixed, is it OK?') {
    return { subject: 'Your repair is marked fixed (#' + r.req + ')',
      body: hi + 'Gus has marked ' + about + ' as fixed.\n\nIf it isn\'t, or it comes back, just reply to this message and we\'ll come back.' + sign };
  }
  return { error: 'Unknown update: ' + kind };
}

/**
 * Sends one of the five updates for a request row, the way that tenant can get it.
 * Email goes by Gmail (or to DEMO_EMAIL while testing). Text is logged as a preview
 * (texting needs a paid service Marie has to approve). Landline goes on Kofi's call list.
 */
function sendUpdate_(row, kind, who) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var r = rowObj_(row);
    if (kind === 'Already have it') {
      var pr = (String(r.flags).match(/Follow-up to #(\d+)/) || [])[1];
      r._parent = rows_(SHEETS.requests).filter(function (x) { return String(x.req) === pr; })[0];
      if (!r._parent) kind = 'We\'ve got it';
    }
    var msg = message_(r, kind);
    if (msg.error) {
      setCell_(SHEETS.requests, row, 'tenant_told', 'Not sent: ' + msg.error);
      return { ok: false, error: msg.error };
    }
    var s = settings_();
    var reach = String(r.how_to_reach || '');
    var contact = String(r.contact || '');
    var emailTo = (contact.match(/[^\s\/,]+@[^\s\/,]+/) || [''])[0];
    var how = [];

    if (/email/i.test(reach) && emailTo) {
      deliverEmail_(emailTo, msg.subject, msg.body, s);
      how.push(/family/i.test(reach) ? 'family email' : 'email');
    }
    if (/text/i.test(reach)) how.push('text');
    var phoneCall = /phone call/i.test(reach) || (!how.length);

    var now = new Date();
    var told = phoneCall ? 'On call list' : '✓ ' + fmt_(now, 'MMM d, h:mm a') + ' · ' + how.join(' + ');
    setCell_(SHEETS.requests, row, 'tenant_told', told);
    if (kind === 'Visit booked' || kind === 'Visit moved') {
      if (!phoneCall) setCell_(SHEETS.requests, row, 'notice_sent', fmt_(now, 'yyyy-MM-dd HH:mm'));
    }
    log_(r, who || 'Kofi', kind, phoneCall ? 'call list' : how.join(' + '), msg.body);
    return { ok: true, told: told };
  } finally {
    lock.releaseLock();
  }
}

function deliverEmail_(to, subject, body, s) {
  var live = String(s.LIVE_SEND).toLowerCase() === 'yes';
  // Replies go to the office inbox, where checkInbox() files them against the request number.
  var opts = { name: 'Kestrel Property Management' };
  if (s.OFFICE_EMAIL) opts.replyTo = s.OFFICE_EMAIL;
  if (live) { MailApp.sendEmail(to, subject, body, opts); return; }
  if (s.DEMO_EMAIL) MailApp.sendEmail(s.DEMO_EMAIL, '[demo, for ' + to + '] ' + subject, body, opts);
  // Otherwise: log only, nothing leaves the sheet.
}

function log_(r, who, what, how, message) {
  sheet_(SHEETS.log).appendRow([fmt_(new Date(), 'yyyy-MM-dd HH:mm'), r.req, r.building, r.unit, who, what, how, message || '']);
}

/* ------------------------------------------------------------------ */
/* Kofi's call list (sidebar)                                          */
/* ------------------------------------------------------------------ */

function showCalls() {
  var html = HtmlService.createTemplateFromFile('Calls').evaluate().setTitle('Today\'s calls');
  SpreadsheetApp.getUi().showSidebar(html);
}

function getCallList() {
  return rows_(SHEETS.requests)
    .filter(function (r) { return String(r.tenant_told) === 'On call list'; })
    .map(function (r) {
      var visit = toDate_(r.next_visit);
      var kind = String(r.tell_tenant);
      var say;
      if (kind === 'Visit booked' || kind === 'Visit moved') {
        say = 'Hi ' + firstName_(r) + ', it\'s Kofi from Kestrel. Gus is coming ' + niceDay_(visit) +
          (hasTime_(r.next_visit) ? ' at ' + niceTime_(visit) : '') + ' about your repair: "' + r.what_they_said +
          '". Does that time work? Is there a pet, and is it OK for Gus to go in if you\'re out?';
      } else if (kind === 'Waiting on owner') {
        say = 'Hi ' + firstName_(r) + ', it\'s Kofi from Kestrel. Your repair ("' + r.what_they_said + '") is still waiting on the owner\'s OK. We\'re following up and will call you with a date.';
      } else if (kind === 'Fixed, is it OK?') {
        say = 'Hi ' + firstName_(r) + ', it\'s Kofi from Kestrel. Gus has marked your repair ("' + r.what_they_said + '") as fixed. Is everything OK?';
      } else {
        say = 'Hi ' + firstName_(r) + ', it\'s Kofi from Kestrel. We\'ve got your request ("' + r.what_they_said + '") and we\'ll call you when Gus is booked.';
      }
      return { row: r._row, req: r.req, name: r.tenant, unit: address_(r), phone: r.contact, kind: kind, say: say,
        needsWritten: kind === 'Visit booked' || kind === 'Visit moved' };
    });
}

/** result: 'told' | 'no answer' | 'new time' */
function markCall(row, result) {
  var r = rowObj_(row);
  var now = new Date();
  if (result === 'told') {
    setCell_(SHEETS.requests, row, 'tenant_told', '✓ ' + fmt_(now, 'MMM d, h:mm a') + ' · phone call (written notice to deliver)');
    if (r.tell_tenant === 'Visit booked' || r.tell_tenant === 'Visit moved') {
      setCell_(SHEETS.requests, row, 'notice_sent', fmt_(now, 'yyyy-MM-dd HH:mm'));
    }
  } else if (result === 'new time') {
    setCell_(SHEETS.requests, row, 'tenant_told', 'Needs new time (' + fmt_(now, 'MMM d') + ')');
    setCell_(SHEETS.requests, row, 'next_visit', '');
  } else {
    setCell_(SHEETS.requests, row, 'tenant_told', 'On call list');
  }
  log_(r, 'Kofi', 'Phone call: ' + result, 'phone', '');
  return getCallList();
}

/* ------------------------------------------------------------------ */
/* Web app                                                             */
/* ------------------------------------------------------------------ */

function doGet(e) {
  var page = (e && e.parameter && e.parameter.page) || 'home';
  var pages = { home: 'Home', report: 'Report', track: 'Track', gus: 'Gus', marie: 'Marie', kofi: 'Kofi' };
  var file = pages[page] || 'Home';
  rememberWebUrl_();
  var t = HtmlService.createTemplateFromFile(file);
  t.base = webUrl_();
  t.params = JSON.stringify((e && e.parameter) || {});
  return t.evaluate()
    .setTitle('Kestrel repairs')
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}

function include(name) { return HtmlService.createHtmlOutputFromFile(name).getContent(); }

function showWebAppLink() {
  var url = webUrl_();
  SpreadsheetApp.getUi().alert(url ? 'Web app: ' + url : 'Deploy the web app first: Deploy > New deployment > Web app.');
}

/* ---------- tenant: report a problem ---------- */

function getBuildings() {
  var b = {};
  rows_(SHEETS.tenants).forEach(function (t) {
    if (String(t.status).toLowerCase() === 'occupied') (b[t.building] = b[t.building] || []).push(String(t.unit));
  });
  return Object.keys(b).sort().map(function (k) {
    return { building: k, units: b[k].sort(function (x, y) { return +x - +y; }) };
  });
}

function submitReport(f) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var row, rObj;
  try {
    var t = tenantIndex_()[unitKey_(f.building, f.unit)];
    if (!t) throw new Error('We couldn\'t find that unit. Check the building and unit number.');
    var sh = sheet_(SHEETS.requests);
    var map = cols_(sh);
    var all = rows_(SHEETS.requests);
    var nextReq = all.reduce(function (m, r) { return Math.max(m, +r.req || 0); }, 0) + 1;

    var reach = { text: 'Text', email: 'Email', phone: 'Phone call (landline)', family: 'Family email' }[f.reach] || autoReach_(t).reach;
    var contact = String(f.contact || '').trim() || autoReach_(t).contact;
    var pet = f.pet === 'yes' ? ('Pet: ' + (String(f.petNote || '').trim() || 'yes')) : 'No pet';
    var entry = f.entry === 'yes' ? 'OK to enter if out' : 'Tenant must be home';
    var urgentWord = f.emergency === 'yes' || /urgent|asap|emergency/i.test(f.what) ? 'yes' : '';
    var who = String(f.name || '').trim() || t.tenant;
    if (f.writingFor === 'yes') who = String(f.name).trim() + ' (for ' + t.tenant + ')';

    var values = new Array(sh.getLastColumn()).fill('');
    function put(h, v) { if (map[h] !== undefined) values[map[h]] = v; }
    put('req', nextReq);
    put('reported', fmt_(new Date(), 'yyyy-MM-dd HH:mm'));
    put('channel', 'form');
    put('building', t.building);
    put('unit', t.unit);
    put('tenant', who);
    put('what_they_said', String(f.what).trim());
    put('tenant_said_urgent', urgentWord);
    put('landlord', t.owner);
    put('how_to_reach', reach);
    put('contact', contact);
    put('pet_entry', pet + ' · ' + entry);
    var tr = triageOne_(String(f.what));
    put('triage', tr.level);
    put('triage_why', tr.why);
    sh.appendRow(values);
    row = sh.getLastRow();
    rObj = rowObj_(row);
    log_(rObj, who, 'Reported', 'form', String(f.what).trim());
  } finally {
    lock.releaseLock();
  }
  var follow = ackNewRequest_(row);
  var s = settings_();
  return { req: rObj.req, address: address_(rObj), emergency: f.emergency === 'yes', onCall: s.ON_CALL_PHONE, office: s.OFFICE_PHONE, followUpOf: follow };
}

/** After a new request lands: work out flags, then send "We've got it", or "we already have this" for a follow-up. */
function ackNewRequest_(row) {
  refreshFlags_();
  var r = rowObj_(row);
  var follow = (String(r.flags).match(/Follow-up to #(\d+)/) || [])[1] || '';
  if (follow) sendUpdate_(row, 'Already have it', 'Automatic');
  else { setCell_(SHEETS.requests, row, 'tell_tenant', 'We\'ve got it'); sendUpdate_(row, 'We\'ve got it', 'Automatic'); }
  return follow;
}

/* ---------- tenant: track my repair ---------- */

function trackRepair(building, unit, last4) {
  var t = tenantIndex_()[unitKey_(building, unit)];
  if (!t || String(t.phone).replace(/\D/g, '').slice(-4) !== String(last4).replace(/\D/g, '')) {
    return { error: 'That doesn\'t match our records. Check the unit and the last 4 digits of the phone number we have for you.' };
  }
  var open = rows_(SHEETS.requests).filter(function (r) {
    return unitKey_(r.building, r.unit) === unitKey_(building, unit) && !r.done;
  });
  // Group repeat reports of the same job under the first one.
  var firsts = open.filter(function (r) { return !/Follow-up to/.test(String(r.flags)); });
  var list = (firsts.length ? firsts : open).map(function (r) {
    var visit = toDate_(r.next_visit);
    var waiting = r.quote && !/OK/i.test(String(r.landlord_ok));
    var steps = [
      { label: 'We got it', done: true, note: niceDay_(toDate_(r.reported)) },
      { label: waiting ? 'Waiting on the owner\'s OK' : 'Gus booked', done: !!visit, active: waiting || !visit,
        note: visit ? niceDay_(visit) + (hasTime_(r.next_visit) ? ', ' + niceTime_(visit) : '') : (waiting ? 'We\'re following up with the owner' : 'Not booked yet. We\'ll tell you at least a day ahead.') },
      { label: 'Fixed', done: false }
    ];
    return { req: r.req, what: r.what_they_said, steps: steps };
  });
  return { address: t.building + ', Unit ' + t.unit, list: list, office: settings_().OFFICE_PHONE };
}

/* ---------- Gus: his day ---------- */

function getGusDay(dayStr) {
  var day = toDate_(dayStr) || new Date();
  var key = dayKey_(day);
  var jobs = [], held = [];
  rows_(SHEETS.requests).forEach(function (r) {
    var visit = toDate_(r.next_visit);
    if (!visit || dayKey_(visit) !== key || r.done) return;
    var notice = toDate_(r.notice_sent);
    var emergency = String(r.priority).toLowerCase() === 'emergency';
    // Historical notices are date-only; treat a date-only notice as sent at end of that day.
    if (notice && !hasTime_(r.notice_sent)) notice = new Date(notice.getTime() + 86399000);
    var ok = emergency || (notice && (visit - notice) >= 24 * 3600 * 1000);
    var item = {
      row: r._row, req: r.req, time: hasTime_(r.next_visit) ? niceTime_(visit) : 'any time',
      sort: visit.getTime(), address: r.building, unit: r.unit, what: r.what_they_said,
      tenant: firstName_(r), phone: String(r.contact || '').split('/')[0].trim(),
      petEntry: String(r.pet_entry || ''), notice: notice ? fmt_(toDate_(r.notice_sent), hasTime_(r.notice_sent) ? 'MMM d, h:mm a' : 'MMM d') : '',
      emergency: emergency, visits: String(r.gus_visits || '')
    };
    (ok ? jobs : held).push(item);
  });
  jobs.sort(function (a, b) { return a.sort - b.sort; });
  held.sort(function (a, b) { return a.sort - b.sort; });

  var text = 'Morning Gus. ' + fmt_(day, 'EEE MMM d') + ', ' + jobs.length + ' job' + (jobs.length === 1 ? '' : 's') + '. All tenants have had notice.\n';
  jobs.forEach(function (j, i) {
    text += '\n' + (i + 1) + ') ' + j.time.replace(' AM', '').replace(' PM', '') + ' ' + j.address + ' #' + j.unit +
      '\n' + j.what + '\n' + j.tenant + ' ' + j.phone + (j.petEntry ? '\n' + j.petEntry : '') + '\n';
  });
  text += '\nDone or can\'t get in? Reply the number + D or N, e.g. 1D or 3N';
  return { day: key, label: fmt_(day, 'EEEE, MMMM d'), jobs: jobs, held: held, text: text };
}

/** outcome: 'fixed' | 'no one home' | 'dog' */
function gusMark(row, outcome) {
  var cache = CacheService.getScriptCache();
  if (cache.get('gus_' + row)) return { ok: true, skipped: true };
  cache.put('gus_' + row, '1', 120);
  var r = rowObj_(row);
  var today = new Date();
  var entry = fmt_(today, 'MM-dd') + ' ' + outcome;
  setCell_(SHEETS.requests, row, 'gus_visits', r.gus_visits ? r.gus_visits + '; ' + entry : entry);
  log_(r, 'Gus', 'Visit: ' + outcome, 'Gus\'s list', '');
  if (outcome === 'fixed') {
    setCell_(SHEETS.requests, row, 'done', fmt_(today, 'yyyy-MM-dd'));
    setCell_(SHEETS.requests, row, 'tell_tenant', 'Fixed, is it OK?');
    sendUpdate_(row, 'Fixed, is it OK?', 'Automatic');
  } else {
    setCell_(SHEETS.requests, row, 'next_visit', '');
    setCell_(SHEETS.requests, row, 'tell_tenant', '');
    setCell_(SHEETS.requests, row, 'tenant_told', 'Rebook: ' + outcome + ' ' + fmt_(today, 'MMM d'));
  }
  refreshFlags_();
  return { ok: true };
}

function emailGusTomorrow() {
  var t = new Date(); t.setDate(t.getDate() + 1);
  var d = getGusDay(dayKey_(t));
  var s = settings_();
  var to = s.GUS_EMAIL || s.DEMO_EMAIL;
  if (!to) { SpreadsheetApp.getUi().alert('Add GUS_EMAIL (or DEMO_EMAIL) in the Settings tab first.\n\n' + d.text); return; }
  MailApp.sendEmail(to, 'Gus: ' + d.label, d.text + '\n\nList: ' + webUrl_() + '?page=gus&day=' + d.day);
  SpreadsheetApp.getUi().alert('Sent to ' + to + ':\n\n' + d.text);
}

/* ---------- Marie: unit history + waiting on landlords ---------- */

function getUnits() {
  return rows_(SHEETS.tenants)
    .filter(function (t) { return String(t.status).toLowerCase() === 'occupied'; })
    .map(function (t) { return { key: t.building + '|' + t.unit, label: t.building + ', Unit ' + t.unit + ' · ' + t.tenant }; })
    .sort(function (a, b) { return a.label < b.label ? -1 : 1; });
}

function getUnitHistory(key) {
  var parts = String(key).split('|');
  var building = parts[0], unit = parts[1];
  var t = tenantIndex_()[unitKey_(building, unit)] || {};
  var reqs = rows_(SHEETS.requests).filter(function (r) { return unitKey_(r.building, r.unit) === unitKey_(building, unit); });
  var reqIds = reqs.map(function (r) { return String(r.req); });
  var logs = rows_(SHEETS.log).filter(function (l) { return reqIds.indexOf(String(l.req)) >= 0; });
  var ev = [];
  function add(d, what, who, how) { if (d) ev.push({ t: d.getTime(), date: fmt_(d, 'EEE MMM d, yyyy'), what: what, who: who, how: how }); }

  var visits = 0, inCount = 0, outCount = 0, now = new Date();
  var openSince = null, waitingSince = null;
  reqs.forEach(function (r) {
    var rep = toDate_(r.reported);
    add(rep, 'Reported: ' + r.what_they_said + ' (req #' + r.req + ')', r.tenant, r.channel);
    inCount++;
    if (!r.done && rep && (!openSince || rep < openSince)) openSince = rep;
    String(r.gus_visits || '').split(';').forEach(function (v) {
      v = v.trim(); if (!v) return;
      var d = mmdd_(v, rep);
      visits++;
      add(d, 'Gus visit: ' + v.replace(/^\d{2}-\d{2}\s*/, ''), 'Gus', 'Visit');
    });
    var lo = String(r.landlord_ok || '');
    var asked = lo.match(/asked (\d{2}-\d{2})/);
    if (asked) {
      var ad = mmdd_(asked[1], rep);
      add(ad, 'Owner asked to approve' + (r.quote ? ' $' + r.quote : ''), 'Kofi', 'Email');
      if (!/OK/i.test(lo) && !r.done && (!waitingSince || ad < waitingSince)) waitingSince = ad;
    }
    (lo.match(/chased ([\d\-, ]+)/) || ['', ''])[1].split(',').forEach(function (c) {
      if (c.trim()) add(mmdd_(c.trim(), rep), 'Owner chased, no reply', 'Kofi', 'Email');
    });
    var ok = lo.match(/OK (\d{2}-\d{2})/);
    if (ok) add(mmdd_(ok[1], rep), 'Owner approved', r.landlord, 'Email');
    var hasLoggedNotice = logs.some(function (l) { return String(l.req) === String(r.req) && /Visit booked|Visit moved/.test(l.what); });
    if (r.notice_sent && !hasLoggedNotice) { add(toDate_(r.notice_sent), 'Tenant told Gus is coming', 'Kofi', ''); outCount++; }
    var merged = String(r.notes || '').match(/Merged into #(\d+)/);
    if (r.done) add(toDate_(r.done), merged ? 'Same job as #' + merged[1] + ', merged by Kofi (req #' + r.req + ')' : 'Fixed (req #' + r.req + ')', merged ? 'Kofi' : 'Gus', '');
  });
  logs.forEach(function (l) {
    if (/^Reported$|^Visit:/.test(l.what)) return; // already shown from the row
    add(toDate_(l.when), /Phone call|^Merged into/.test(l.what) ? l.what : 'Tenant told: ' + l.what, l.who, l.how);
    if (!/no answer/.test(l.what)) outCount++;
  });
  ev.sort(function (a, b) { return a.t - b.t; });

  return {
    title: building + ', Unit ' + unit, tenant: t.tenant || '', owner: t.owner || '',
    openDays: openSince ? daysBetween_(openSince, now) : null,
    waitingDays: waitingSince ? daysBetween_(waitingSince, now) : null,
    visits: visits, inCount: inCount, outCount: outCount, events: ev,
    printed: fmt_(now, 'MMM d, yyyy h:mm a')
  };
}

function getWaitingOnOwners() {
  var now = new Date();
  return rows_(SHEETS.requests)
    .filter(function (r) { return r.quote && !r.done && !/OK/i.test(String(r.landlord_ok)); })
    .map(function (r) {
      var asked = String(r.landlord_ok || '').match(/asked (\d{2}-\d{2})/);
      var d = asked ? mmdd_(asked[1], toDate_(r.reported)) : null;
      return { owner: r.landlord, unit: r.building + ' #' + r.unit, what: r.what_they_said, amount: r.quote,
        asked: d ? fmt_(d, 'MMM d') : 'not asked yet', days: d ? daysBetween_(d, now) : 0,
        key: r.building + '|' + r.unit };
    })
    .sort(function (a, b) { return b.days - a.days; });
}

/* ---------- Kofi on the web (fallback for anyone who can't open the sheet) ---------- */

/**
 * Kofi's open requests with everything his page needs. The page shows them newest first, and
 * "Sort by urgency" groups them: Urgent, Medium, Not urgent, Unsure. Follow-ups sit under the
 * request they repeat. The sorter's level is a suggestion; the priority column is always Kofi's.
 */
function getOpenRequests() {
  var now = new Date();
  return rows_(SHEETS.requests).filter(function (r) { return !r.done; }).map(function (r) {
    var v = toDate_(r.next_visit), rep = toDate_(r.reported);
    var level = LEVELS.indexOf(String(r.triage)) >= 0 ? String(r.triage) : wordTriage_(r.what_they_said).level;
    var parent = (String(r.flags).match(/Follow-up to #(\d+)/) || [])[1] || '';
    return { row: r._row, req: r.req, reported: fmt_(rep, 'MMM d'), reportedAt: rep ? rep.getTime() : 0,
      unit: r.building ? r.building + ' #' + r.unit : '(unit not known)',
      tenant: r.tenant, what: r.what_they_said, urgent: r.tenant_said_urgent, priority: r.priority,
      nextVisit: v ? fmt_(v, "yyyy-MM-dd'T'HH:mm") : '', reach: r.how_to_reach, petEntry: r.pet_entry,
      tell: r.tell_tenant, told: r.tenant_told, flags: r.flags, landlordOk: r.landlord_ok,
      level: level, why: r.triage_why, channel: r.channel, parent: parent,
      daysOld: rep ? daysBetween_(rep, now) : '', tooSoon: tooSoon_(r) };
  }).sort(function (a, b) { return b.reportedAt - a.reportedAt; });
}

/** True when a visit is booked less than 24 hours after notice could go out (or went out). */
function tooSoon_(r) {
  var v = toDate_(r.next_visit);
  if (!v || String(r.priority).toLowerCase() === 'emergency') return false;
  var sent = toDate_(r.notice_sent);
  var from = sent || new Date();
  return (v - from) < 24 * 3600 * 1000;
}

function kofiSave(row, fields) {
  if (fields.merge) {
    var child = rowObj_(row);
    var into = (String(child.flags).match(/Follow-up to #(\d+)/) || [])[1];
    var parentRow = into && rows_(SHEETS.requests).filter(function (x) { return String(x.req) === into; })[0];
    if (!parentRow) return { ok: false, error: 'Couldn\'t find the request to merge into.' };
    var day = fmt_(new Date(), 'yyyy-MM-dd');
    setCell_(SHEETS.requests, row, 'done', day);
    setCell_(SHEETS.requests, row, 'notes', (child.notes ? child.notes + ' | ' : '') + 'Merged into #' + into + ' (same job)');
    setCell_(SHEETS.requests, parentRow._row, 'notes', (parentRow.notes ? parentRow.notes + ' | ' : '') +
      'Also reported ' + fmt_(toDate_(child.reported), 'MMM d') + ' by ' + (child.channel || '?') + ' (#' + child.req + '): ' + String(child.what_they_said).slice(0, 120));
    log_(child, 'Kofi', 'Merged into #' + into, '', '');
    refreshFlags_();
    return { ok: true, merged: into, rows: getOpenRequests() };
  }
  if (fields.unitKey) {
    var parts = String(fields.unitKey).split('|');
    var t = tenantIndex_()[unitKey_(parts[0], parts[1])];
    if (t) {
      setCell_(SHEETS.requests, row, 'building', t.building);
      setCell_(SHEETS.requests, row, 'unit', t.unit);
      setCell_(SHEETS.requests, row, 'landlord', t.owner);
    }
  }
  if (fields.nextVisit !== undefined) {
    setCell_(SHEETS.requests, row, 'next_visit', fields.nextVisit ? fields.nextVisit.replace('T', ' ') : '');
  }
  if (fields.priority !== undefined) setCell_(SHEETS.requests, row, 'priority', fields.priority);
  var skipped = false;
  if (fields.tell) {
    // Guard against a double click or a slow page sending the same update twice.
    var cache = CacheService.getScriptCache();
    var key = 'sent_' + row + '_' + fields.tell;
    if (cache.get(key)) {
      skipped = true;
    } else {
      setCell_(SHEETS.requests, row, 'tell_tenant', fields.tell);
      var res = sendUpdate_(row, fields.tell, 'Kofi');
      if (!res.ok) return { ok: false, error: res.error };
      cache.put(key, '1', 120);
    }
  }
  refreshFlags_();
  var warn = tooSoon_(rowObj_(row)) ? 'Too soon for 24 hours\' notice. Gus won\'t see this job on his list. Pick a later time, or set priority to emergency if it can\'t wait.' : '';
  return { ok: true, skipped: skipped, warn: warn, rows: getOpenRequests() };
}

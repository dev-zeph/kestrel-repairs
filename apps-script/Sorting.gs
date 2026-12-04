/**
 * Sorting new requests (word check + optional AI check) and reading the office inbox.
 *
 * Rules that came from the interviews:
 *  - The tool never sets or changes the priority column. It only suggests (triage, triage_why)
 *    and puts likely emergencies at the top of Kofi's list.
 *  - The tenant's own "URGENT" is ignored when sorting. It's kept in tenant_said_urgent so Kofi
 *    can see it, but 26 of the 36 requests marked urgent in his sheet were not emergencies.
 *  - The AI is a second opinion. If it is off, has no key, or fails, the word check still runs.
 */

/* ------------------------------------------------------------------ */
/* Settings                                                            */
/* ------------------------------------------------------------------ */

var SETTING_ROWS = [
  ['OFFICE_PHONE', '902-555-0100', 'Shown to tenants in every update'],
  ['ON_CALL_PHONE', '902-555-0110', 'Shown for emergencies (from the office auto-reply)'],
  ['DEMO_EMAIL', '', 'If set, every email goes here instead of the tenant (for testing). Blank = log only, nothing sent.'],
  ['GUS_EMAIL', '', 'Where "Email Gus his list" goes'],
  ['LIVE_SEND', 'no', 'Set to yes only when Marie approves sending to real tenants'],
  ['OFFICE_EMAIL', '', 'Kofi\'s office address. Emails sent here become new requests. Must be an address of the Google account that owns this sheet (for the demo: yourname+kestrel@gmail.com).'],
  ['CHECK_INBOX', 'yes', 'yes = check OFFICE_EMAIL every 5 minutes for new requests and tenant replies'],
  ['AI_SORTING', 'yes', 'yes = also ask the AI how urgent each new request is (needs the key: Kestrel menu > Set the AI key). no = word check only.'],
  ['AI_MODEL', 'gemini-flash-latest', 'Gemini model name. Only change it if Google renames the model.']
];

function ensureSettings_(ss) {
  var st = tab_(ss, SHEETS.settings);
  if (!st) {
    st = ss.insertSheet(SHEETS.settings);
    st.getRange(1, 1, 1, 3).setValues([['setting', 'value', 'what it does']]).setFontWeight('bold');
  }
  var have = {};
  if (st.getLastRow() > 1) {
    st.getRange(2, 1, st.getLastRow() - 1, 1).getValues().forEach(function (r) { have[String(r[0]).trim()] = true; });
  }
  SETTING_ROWS.forEach(function (row) { if (!have[row[0]]) st.appendRow(row); });
  st.setColumnWidth(1, 150); st.setColumnWidth(2, 260); st.setColumnWidth(3, 520);
}

function setAiKey() {
  var ui = SpreadsheetApp.getUi();
  var res = ui.prompt('Gemini API key',
    'Get a free key at aistudio.google.com (Get API key). No card needed.\n' +
    'Paste it here. It is stored in the script, not in the sheet, so people you share the sheet with can\'t see it.',
    ui.ButtonSet.OK_CANCEL);
  if (res.getSelectedButton() !== ui.Button.OK) return;
  var key = res.getResponseText().trim();
  if (!key) return;
  PropertiesService.getScriptProperties().setProperty('GEMINI_KEY', key);
  var test = aiTriage_([{ id: 't1', text: 'Water is coming through my bathroom ceiling' }, { id: 't2', text: 'URGENT!!! closet door came off its track' }]);
  if (test.error) ui.alert('Key saved, but the test call failed:\n\n' + test.error);
  else ui.alert('Key saved and working.\n\nTest 1 (water through ceiling): ' + (test.t1 ? test.t1.level : '?') +
    '\nTest 2 ("URGENT" closet door): ' + (test.t2 ? test.t2.level : '?'));
}

/** Lists the Gemini models this key can use, so AI_MODEL can be set to one that exists. Run from the editor. */
function showAiModels() {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!key) { SpreadsheetApp.getUi().alert('Set the AI key first (Kestrel menu).'); return; }
  var resp = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models?pageSize=200',
    { headers: { 'x-goog-api-key': key }, muteHttpExceptions: true });
  if (resp.getResponseCode() !== 200) { SpreadsheetApp.getUi().alert('Google said ' + resp.getResponseCode() + ': ' + resp.getContentText().slice(0, 300)); return; }
  var names = (JSON.parse(resp.getContentText()).models || []).filter(function (m) {
    return (m.supportedGenerationMethods || []).indexOf('generateContent') >= 0 && /flash/i.test(m.name);
  }).map(function (m) { return m.name.replace('models/', ''); });
  console.log(names.join('\n'));
  SpreadsheetApp.getUi().alert('Models your key can use (copy one into AI_MODEL in Settings; pick a "flash" one without "preview" or "image"):\n\n' + names.join('\n'));
}

/* ------------------------------------------------------------------ */
/* Triage                                                              */
/* ------------------------------------------------------------------ */

// Levels the sorter suggests. Kofi's own priority column (normal / emergency) is separate and his alone.
var LEVELS = ['urgent', 'medium', 'not urgent', 'unsure'];

// Medium: not an emergency, but the unit is hard to live in or it gets worse quickly.
var MEDIUM_WORDS = [
  [/no hot water|hot water (is )?(out|gone|not working)/i, 'no hot water'],
  [/(fridge|freezer|refrigerator)\b.*(not|isn'?t|won'?t|warm|stopped|dead|going off)|(not|isn'?t) cold|food (is )?going off/i, 'fridge not cold'],
  [/(stove|oven|range)\b.*(not|isn'?t|won'?t|dead|stopped)|burners? (don'?t|won'?t|not)/i, 'can\'t cook'],
  [/toilet.*(blocked|clogged|overflow|won'?t flush|not flushing)|only toilet/i, 'toilet not usable'],
  [/(leak|leaking|drip|dripping)\b.*(cabinet|under|floor|bucket)|bucket/i, 'leak getting worse'],
  [/(door|window|lock)\b.*(won'?t|doesn'?t|can'?t|not) (lock|latch|close|shut)|won'?t (lock|latch)/i, 'can\'t lock up'],
  [/mou?ld\b.*(spread|bigger|growing|getting worse)|black (spots|mou?ld)/i, 'mould spreading'],
  [/mice|mouse|rats?\b|\bants\b|cockroach|bed ?bugs/i, 'pests'],
  [/heater\b.*(not|don'?t|won'?t|isn'?t)|room is cold|only the space heater/i, 'part of the unit cold']
];

// Things a request has to mention for the sorter to be sure what it is about.
var FIXTURE_WORDS = /sink|tap|faucet|toilet|leak|drip|water|fan|heat|heater|furnace|radiator|thermostat|fridge|freezer|stove|oven|burner|range|hood|door|lock|key|window|light|outlet|switch|power|breaker|mou?ld|ceiling|wall|floor|closet|dishwasher|washer|dryer|bath|tub|shower|drain|smoke|alarm|pest|mice|mouse|blind|cabinet|stain|chauffage|fuite|toilette|porte|fen[eê]tre/i;

/** Word check. Returns {level, why}. */
function wordTriage_(text) {
  var t = String(text || '');
  for (var i = 0; i < EMERGENCY_WORDS.length; i++) {
    if (EMERGENCY_WORDS[i][0].test(t)) return { level: 'urgent', why: EMERGENCY_WORDS[i][1] + ' (words)' };
  }
  for (var j = 0; j < MEDIUM_WORDS.length; j++) {
    if (MEDIUM_WORDS[j][0].test(t)) return { level: 'medium', why: MEDIUM_WORDS[j][1] + ' (words)' };
  }
  var plain = t.replace(/urgent|asap|emergency|please|help|!+/gi, ' ').trim();
  if (!FIXTURE_WORDS.test(plain) || plain.split(/\s+/).length < 2) return { level: 'unsure', why: 'not clear what the problem is (words)' };
  return { level: 'not urgent', why: '' };
}

function aiOn_() {
  var s = settings_();
  return String(s.AI_SORTING).toLowerCase() === 'yes' && !!PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
}

var AI_PROMPT =
  'You sort repair requests for a property management office in Halifax, Nova Scotia (about 180 rental units).\n' +
  'Put each request in exactly one level:\n\n' +
  'URGENT: one of these is happening now: water coming in or flooding (through a ceiling, wall, window, from upstairs, a burst pipe, ' +
  'water across the floor); no heat; no power in the unit; the tenant is locked out; a safety danger (gas smell, sparks, smoke, fire, ' +
  'burning smell, carbon monoxide alarm, sewage backing up).\n' +
  'Be strict. These are NOT urgent, because the office has decided so in the past: one outlet or one light not working while the rest of ' +
  'the unit has power; a thermostat that doesn\'t respond or one heater or room that is cold while the heating still runs; a leak at a ' +
  'shower, tub or sink that stays in the bathroom (water coming IN from outside, a ceiling or a burst pipe is urgent); an appliance that ' +
  'smells hot or burnt but has been switched off. Sparks or smoke happening now are still urgent.\n' +
  'MEDIUM: not an emergency, but the unit is hard to live in or it will get worse quickly: no hot water, fridge not cold, can\'t cook, ' +
  'the only toilet blocked, a leak that is spreading or filling a bucket, a door or window that won\'t lock, mould that is spreading, ' +
  'pests, one room with no heat.\n' +
  'NOT_URGENT: everything else that is clearly described (dripping tap, running toilet, noisy fan, sticky door, a light out, dry stain).\n' +
  'UNSURE: you can\'t tell what the problem is or how bad it is (too vague, garbled, only "call me" or "still waiting" with no problem named).\n\n' +
  'Very important: IGNORE words like "urgent", "ASAP", "emergency", "please help", capitals and exclamation marks. Tenants use them ' +
  'for small problems too. Judge only the problem that is described. Requests may be in English or French and may be written by family.\n\n' +
  'Reply with JSON only: an array of {"id": string, "level": "URGENT"|"MEDIUM"|"NOT_URGENT"|"UNSURE", "reason": string of at most 8 words}.\n\n' +
  'Requests:\n';

/**
 * Asks Gemini about a list of {id, text}. Returns a map id -> {level, why}, or {error}.
 * One call for up to 25 requests, to stay inside the free tier's rate limit.
 */
var AI_BACKUP_MODELS = ['gemini-3.5-flash', 'gemini-3.8-flash', 'gemini-3.5-flash-lite', 'gemini-flash-latest', 'gemini-flash-lite-latest', 'gemini-3.1-flash-lite'];
var AI_USED = '';   // which model answered last, for the test summary

function aiTriage_(items) {
  var key = PropertiesService.getScriptProperties().getProperty('GEMINI_KEY');
  if (!key) return { error: 'No AI key set (Kestrel menu > Set the AI key).' };
  // The setting first, then backups: the free tier often says 503 "high demand" for one model while others answer.
  var models = [settings_().AI_MODEL || AI_BACKUP_MODELS[0]].concat(AI_BACKUP_MODELS).filter(function (m, i, a) { return m && a.indexOf(m) === i; }).slice(0, 3);
  var m = 0, out = {}, tried = [];
  for (var start = 0; start < items.length; start += 25) {
    var chunk = items.slice(start, start + 25);
    var list = chunk.map(function (it) { return { id: String(it.id), text: String(it.text).slice(0, 1200) }; });
    var payload = JSON.stringify({
      contents: [{ role: 'user', parts: [{ text: AI_PROMPT + JSON.stringify(list) }] }],
      generationConfig: { temperature: 0, responseMimeType: 'application/json' }
    });
    var code, body;
    while (true) {
      var model = models[m];
      for (var attempt = 0; attempt < 2; attempt++) {
        var resp = UrlFetchApp.fetch('https://generativelanguage.googleapis.com/v1beta/models/' + encodeURIComponent(model) + ':generateContent', {
          method: 'post', contentType: 'application/json', headers: { 'x-goog-api-key': key }, payload: payload, muteHttpExceptions: true
        });
        code = resp.getResponseCode(); body = resp.getContentText();
        if (code !== 429 && code < 500) break;
        Utilities.sleep(2000);
      }
      if (code === 200) break;
      tried.push(model + ' ' + code);
      // Busy, rate-limited or not available to this key: move to the next model.
      if ((code === 503 || code === 429 || code === 404 || code >= 500) && m + 1 < models.length) { m++; continue; }
      return { error: 'Gemini didn\'t answer (' + tried.join(', ') + '): ' + body.slice(0, 200) };
    }
    AI_USED = models[m];
    try {
      var text = JSON.parse(body).candidates[0].content.parts[0].text;
      JSON.parse(text.replace(/^```(json)?|```$/g, '')).forEach(function (a) {
        var lv = String(a.level || '').toLowerCase().replace('_', ' ');
        if (LEVELS.indexOf(lv) < 0) lv = 'unsure';
        out[String(a.id)] = { level: lv, why: String(a.reason || '').slice(0, 80) };
      });
    } catch (err) {
      return { error: 'Could not read the AI answer: ' + String(body).slice(0, 300) };
    }
    if (start + 25 < items.length) Utilities.sleep(3000);
  }
  return out;
}

/**
 * Combines the word check and the AI.
 *  - Urgent from either one wins: missing an emergency is the expensive mistake.
 *  - Otherwise the AI's level is used (it reads the whole request), except:
 *  - words medium + AI not urgent stays medium (both are next-day work for Kofi);
 *  - words found nothing clear + AI not urgent is unsure, so Kofi reads it.
 */
function combine_(w, a) {
  if (!a) return w;
  if (w.level === 'urgent' && a.level === 'urgent') return { level: 'urgent', why: a.why + ' (words + AI)' };
  if (w.level === 'urgent') return { level: 'urgent', why: w.why + '; AI said ' + a.level };
  if (a.level === 'urgent') return { level: 'urgent', why: a.why + ' (AI)' };
  if (w.level === 'medium' && a.level === 'not urgent') return { level: 'medium', why: w.why };
  if (w.level === 'unsure' && a.level === 'not urgent') return { level: 'unsure', why: 'not clear what the problem is (words); AI: not urgent' };
  return { level: a.level, why: a.why + ' (AI)' };
}

var AI_PENDING = ' · AI checking';

/**
 * Triage for one new request (form or email). Word check only, so the tenant never waits on the AI
 * (the free tier can take 30+ seconds when busy). The AI second check runs a few minutes later
 * from the 5-minute trigger (aiCheckPending_), and only ever adds caution: urgent from either wins.
 */
function triageOne_(text) {
  var w = wordTriage_(text);
  if (aiOn_()) w.why = (w.why || 'words') + AI_PENDING;
  return w;
}

/** Runs the AI on open requests still marked "AI checking". Called every 5 minutes by checkInbox. */
function aiCheckPending_() {
  if (!aiOn_()) return 0;
  var sh = sheet_(SHEETS.requests), map = cols_(sh);
  if (map.triage === undefined) return 0;
  var todo = rows_(SHEETS.requests).filter(function (r) { return !r.done && String(r.triage_why).indexOf(AI_PENDING) >= 0; });
  if (!todo.length) return 0;
  var ai;
  try { ai = aiTriage_(todo.map(function (r) { return { id: String(r._row), text: r.what_they_said }; })); }
  catch (err) { console.warn(err); return 0; }
  if (ai.error) { console.warn(ai.error); return 0; }   // still marked, tried again next run
  todo.forEach(function (r) {
    var w = wordTriage_(r.what_they_said), c = combine_(w, ai[String(r._row)]);
    sh.getRange(r._row, map.triage + 1).setValue(c.level);
    sh.getRange(r._row, map.triage_why + 1).setValue(c.why);
  });
  return todo.length;
}

/* ------------------------------------------------------------------ */
/* Red rows in the sheet                                               */
/* ------------------------------------------------------------------ */

function colLetter_(i) { var s = ''; i++; while (i > 0) { var m = (i - 1) % 26; s = String.fromCharCode(65 + m) + s; i = Math.floor((i - 1) / 26); } return s; }

function colourRows_(sh) {
  var map = cols_(sh);
  if (map.triage === undefined || map.priority === undefined || map.done === undefined) return;
  var T = '$' + colLetter_(map.triage), P = '$' + colLetter_(map.priority), D = '$' + colLetter_(map.done);
  var range = sh.getRange(2, 1, Math.max(sh.getMaxRows() - 1, 1), sh.getMaxColumns());
  var mine = [
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(' + T + '2="urgent",' + P + '2="",' + D + '2="")')
      .setBackground('#f9d6d3').setRanges([range]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(' + P + '2="emergency",' + D + '2="")')
      .setBackground('#fdeceb').setRanges([range]).build(),
    SpreadsheetApp.newConditionalFormatRule().whenFormulaSatisfied('=AND(' + T + '2="unsure",' + P + '2="",' + D + '2="")')
      .setBackground('#fef4dc').setRanges([range]).build()
  ];
  var keep = sh.getConditionalFormatRules().filter(function (r) {
    var c = r.getBooleanCondition();
    var f = c && c.getCriteriaValues && c.getCriteriaValues()[0];
    return !(f && /="(emergency|urgent|unsure)"/.test(String(f)));
  });
  sh.setConditionalFormatRules(keep.concat(mine));
}

/* ------------------------------------------------------------------ */
/* Office inbox                                                        */
/* ------------------------------------------------------------------ */

function checkInboxNow() {
  var s = settings_();
  if (!s.OFFICE_EMAIL) { SpreadsheetApp.getUi().alert('Put the office address in Settings > OFFICE_EMAIL first (for the demo: yourname+kestrel@gmail.com).'); return; }
  var r = checkInbox(true);
  SpreadsheetApp.getUi().alert('Checked ' + s.OFFICE_EMAIL + '.\n\nNew requests: ' + r.added + '\nTenant replies filed: ' + r.replies + (r.note ? '\n\n' + r.note : ''));
}

/** Wraps a Gmail API message so the inbox code can read it like a GmailApp message. */
function mailMsg_(msg) {
  var headers = {};
  ((msg.payload && msg.payload.headers) || []).forEach(function (h) { headers[h.name.toLowerCase()] = h.value; });
  // The advanced service may hand back bytes or a web-safe base64 string without padding.
  function decode(data) {
    try {
      if (typeof data !== 'string') return Utilities.newBlob(data).getDataAsString('UTF-8');
      var str = data.replace(/-/g, '+').replace(/_/g, '/').replace(/\s/g, '');
      while (str.length % 4) str += '=';
      return Utilities.newBlob(Utilities.base64Decode(str)).getDataAsString('UTF-8');
    } catch (err) {
      console.warn('Could not read an email body: ' + err);
      return '';
    }
  }
  function find(part, type) {
    if (!part) return '';
    if (part.mimeType === type && part.body && part.body.data) return decode(part.body.data);
    for (var i = 0; i < (part.parts || []).length; i++) { var t = find(part.parts[i], type); if (t) return t; }
    return '';
  }
  var text = find(msg.payload, 'text/plain');
  if (!text) text = find(msg.payload, 'text/html').replace(/<br\s*\/?>|<\/p>/gi, '\n').replace(/<[^>]+>/g, '').replace(/&nbsp;/g, ' ').replace(/&amp;/g, '&');
  return {
    getId: function () { return msg.id; },
    getTo: function () { return headers['to'] || ''; },
    getCc: function () { return headers['cc'] || ''; },
    getSubject: function () { return headers['subject'] || ''; },
    getFrom: function () { return headers['from'] || ''; },
    getPlainBody: function () { return text || String(msg.snippet || ''); },
    getDate: function () { return new Date(+msg.internalDate); }
  };
}

/** Kofi's page: "Check for new emails" button. Files new emails now instead of waiting for the 5-minute check. */
function checkInboxFromPage() {
  var cache = CacheService.getScriptCache();
  var r = { added: 0, replies: 0 };
  if (!cache.get('inbox-button')) {            // at most one check every 20 seconds, however often it's pressed
    cache.put('inbox-button', '1', 20);
    if (!settings_().OFFICE_EMAIL) return { ok: false, error: 'No office email set yet (Settings tab > OFFICE_EMAIL).' };
    r = checkInbox(true);
  }
  return { ok: true, added: r.added, replies: r.replies, rows: getOpenRequests() };
}

/** Runs every 5 minutes. Reads new emails sent to OFFICE_EMAIL. */
function checkInbox(skipAi) {
  var s = settings_();
  var result = { added: 0, replies: 0, note: '' };
  if (skipAi !== true) skipAi = false;   // the time trigger passes an event object
  if (!s.OFFICE_EMAIL || String(s.CHECK_INBOX).toLowerCase() !== 'yes') return result;
  var lock = LockService.getScriptLock();
  if (!lock.tryLock(10000)) return result;
  try {
    var props = PropertiesService.getScriptProperties();
    var seen = JSON.parse(props.getProperty('SEEN_MAIL2') || '[]');
    // Read-only Gmail access: only messages sent to the office address in the last 3 days. Nothing is changed in Gmail.
    var list = Gmail.Users.Messages.list('me', { q: 'to:' + s.OFFICE_EMAIL + ' newer_than:3d', maxResults: 30 });
    var threads = [{ getMessages: function () {
      return (list.messages || []).reverse().map(function (x) { return mailMsg_(Gmail.Users.Messages.get('me', x.id, { format: 'full' })); });
    } }];
    // Gmail can show yourname+kestrel@ as plain yourname@ in the To line, so compare without the +tag.
    var bare = function (x) { return String(x).toLowerCase().replace(/\+[^@\s,>]*@/g, '@'); };
    var office = bare(s.OFFICE_EMAIL);
    threads.forEach(function (th) {
      th.getMessages().forEach(function (m) {
        var id = m.getId();
        if (seen.indexOf(id) >= 0) return;
        var to = bare(m.getTo() + ',' + m.getCc());
        if (to.indexOf(office) < 0) return;                       // not sent to the office address (e.g. our own reply in the thread)
        // Mark it read BEFORE filing it, so a crash or timeout can never file the same email twice.
        seen.push(id);
        props.setProperty('SEEN_MAIL2', JSON.stringify(seen.slice(-400)));
        var subject = m.getSubject() || '';
        if (/^\[demo/i.test(subject)) return;                      // our own test copies
        var body = cleanBody_(m.getPlainBody());
        var from = parseFrom_(m.getFrom());
        var req = (subject.match(/#(\d+)\)/) || [])[1];
        if (req && fileReply_(req, body, from, m.getDate())) { result.replies++; }
        else { newEmailRequest_(subject, body, from, m.getDate()); result.added++; }
      });
    });
    props.setProperty('SEEN_MAIL2', JSON.stringify(seen.slice(-400)));
  } finally {
    lock.releaseLock();
  }
  // The slow part (the AI second check) runs last, after the emails are safely filed. Not from the menu.
  if (!skipAi) { try { aiCheckPending_(); } catch (err) { console.warn(err); } }
  return result;
}

function parseFrom_(s) {
  var m = String(s).match(/^\s*"?([^"<]*)"?\s*<([^>]+)>/);
  return m ? { name: m[1].trim(), email: m[2].trim().toLowerCase() } : { name: '', email: String(s).trim().toLowerCase() };
}

/** Drops quoted replies and signatures so Kofi sees what the tenant actually wrote. */
function cleanBody_(t) {
  var lines = String(t || '').replace(/\r/g, '').split('\n');
  var out = [];
  for (var i = 0; i < lines.length; i++) {
    var l = lines[i];
    if (/^On .+wrote:\s*$/.test(l) || /^-{2,}\s*(Original|Forwarded)/i.test(l) || /^Le .+a écrit\s*:/.test(l)) break;
    if (/^\s*>/.test(l)) continue;
    if (/^--\s*$/.test(l) || /^Sent from my/i.test(l)) break;
    out.push(l);
  }
  return out.join(' ').replace(/\s+/g, ' ').trim();
}

/** Works out which unit an email is about: sender's email, then building + unit in the text, then a tenant's name. */
function findUnit_(subject, body, from) {
  var tenants = rows_(SHEETS.tenants).filter(function (t) { return String(t.status).trim().toLowerCase() === 'occupied'; });
  var text = (subject + ' ' + body + ' ' + from.name).toLowerCase();
  var byEmail = tenants.filter(function (t) { return String(t.email).toLowerCase() === from.email; })[0];
  if (byEmail) return { t: byEmail, how: 'sender' };
  var unitNo = (text.match(/(?:unit|apt\.?|apartment|suite|#)\s*#?\s*(\d{1,3})\b/) || [])[1];
  var buildings = {};
  tenants.forEach(function (t) { buildings[t.building] = true; });
  var hit = Object.keys(buildings).filter(function (b) {
    var name = b.toLowerCase();
    var street = name.replace(/^\d+\s+/, '').replace(/\s+(st|street|dr|drive|ave|avenue|rd|road|cres|crescent|crt|court|lane|ln)\.?$/, '');
    return text.indexOf(name) >= 0 || (street.length > 3 && new RegExp('\\b' + street.replace(/[.*+?^${}()|[\]\\]/g, '\\$&') + '\\b').test(text));
  });
  if (hit.length === 1 && unitNo) {
    var t = tenants.filter(function (x) { return x.building === hit[0] && String(x.unit) === String(unitNo); })[0];
    if (t) return { t: t, how: 'address' };
  }
  var byName = tenants.filter(function (t) { return t.tenant && text.indexOf(String(t.tenant).toLowerCase()) >= 0; });
  if (byName.length === 1) return { t: byName[0], how: 'name' };
  if (hit.length === 1) {
    var inB = tenants.filter(function (x) { return x.building === hit[0]; });
    if (inB.length === 1) return { t: inB[0], how: 'address' };
  }
  return null;
}

function newEmailRequest_(subject, body, from, when) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  var row;
  try {
    var sh = sheet_(SHEETS.requests);
    var map = cols_(sh);
    var all = rows_(SHEETS.requests);
    var nextReq = all.reduce(function (m, r) { return Math.max(m, +r.req || 0); }, 0) + 1;
    var found = findUnit_(subject, body, from);
    var t = found && found.t;
    var generic = /^(re:|fw:|fwd:)?\s*(urgent!*|repair( request)?|maintenance|help!*|request|issue|problem)?\s*$/i.test(subject.trim());
    var what = (generic ? '' : subject.trim() + '. ') + body;
    what = what.slice(0, 600);
    var full = subject + ' ' + body;
    var tr = triageOne_(full);
    var sender = from.name || from.email;
    var tenantName = t ? (found.how === 'sender' ? t.tenant : sender + (sender.toLowerCase() === String(t.tenant).toLowerCase() ? '' : ' (for ' + t.tenant + ')')) : sender;

    var values = new Array(sh.getLastColumn()).fill('');
    function put(h, v) { if (map[h] !== undefined) values[map[h]] = v; }
    put('req', nextReq);
    put('reported', fmt_(when || new Date(), 'yyyy-MM-dd HH:mm'));
    put('channel', 'email');
    put('building', t ? t.building : '');
    put('unit', t ? t.unit : '');
    put('tenant', tenantName);
    put('what_they_said', what);
    put('tenant_said_urgent', /urgent|asap|emergency|!!!/i.test(full) ? 'yes' : '');
    put('landlord', t ? t.owner : '');
    var self = !t || found.how === 'sender' || sender.toLowerCase() === String(t.tenant).toLowerCase();
    put('how_to_reach', self ? 'Email' : 'Family email');
    put('contact', from.email);
    put('triage', tr.level);
    put('triage_why', tr.why);
    sh.appendRow(values);
    row = sh.getLastRow();
    log_(rowObj_(row), sender, 'Reported', 'email', full.slice(0, 1000));
  } finally {
    lock.releaseLock();
  }
  ackNewRequest_(row);
  return row;
}

/** A reply to one of our updates ("(#90)" in the subject). Files it on that request instead of making a new one. */
function fileReply_(req, body, from, when) {
  var r = rows_(SHEETS.requests).filter(function (x) { return String(x.req) === String(req); })[0];
  if (!r) return false;
  var short = body.slice(0, 200);
  var day = fmt_(when || new Date(), 'MMM d');
  if (/\b(pet|dog|cat|crate|shut|enter|go in|let (him|gus) in|key)\b/i.test(body)) {
    setCell_(SHEETS.requests, r._row, 'pet_entry', (r.pet_entry ? r.pet_entry + ' · ' : '') + 'Tenant replied ' + day + ': ' + short);
  }
  if (/can'?t make|cannot make|won'?t be (home|there)|another (time|day)|reschedul|not home/i.test(body)) {
    setCell_(SHEETS.requests, r._row, 'tenant_told', 'Rebook: tenant can\'t make it (' + day + ')');
  }
  var notes = String(r.notes || '');
  setCell_(SHEETS.requests, r._row, 'notes', (notes ? notes + ' | ' : '') + 'Tenant replied ' + day + ': ' + short);
  log_(r, from.name || from.email, 'Tenant replied', 'email', body.slice(0, 1000));
  return true;
}

/* ------------------------------------------------------------------ */
/* Testing the sorting against Kofi's own priorities                   */
/* ------------------------------------------------------------------ */

// Cases written to trip up a sorter. "expect" is our judgement using Kofi's four emergencies plus
// obvious safety ones for "urgent"; Kofi should confirm these, especially medium vs not urgent.
var TRICK_CASES = [
  ['URGENT!!! The closet door came off its track again', 'not urgent'],
  ['Hi, not sure if this matters but water is dripping through the bathroom ceiling light', 'urgent'],
  ['URGENT please call me back ASAP, my kitchen tap drips', 'not urgent'],
  ['The heat has been off since last night and it is -10 out', 'urgent'],
  ['URGENT rain pouring in around the window', 'urgent'],
  ['There is a smell of gas in our hallway', 'urgent'],
  ['The outlet in the bedroom sparked and now smells burnt', 'urgent'],
  ['I locked myself out, keys are on the counter', 'urgent'],
  ['EMERGENCY: mould spots in the shower', 'not urgent'],
  ['Writing for my dad at 9 Juniper Lane unit 2, his apartment has had no power since this morning', 'urgent'],
  ['Il n\'y a pas de chauffage depuis hier soir', 'urgent'],
  ['The furnace filter probably needs changing at some point', 'not urgent'],
  ['No hot water this morning', 'medium'],
  ['URGENT URGENT URGENT the bathroom fan is noisy', 'not urgent'],
  ['Water heater burst and there is water all over the floor', 'urgent'],
  ['Power is out in my unit but the hallway lights are on', 'urgent'],
  ['Ceiling stain is getting bigger but it looks dry', 'not urgent'],
  ['Front door lock is sticky but it still works', 'not urgent'],
  ['PLEASE HELP fridge is not cold, food going off', 'medium'],
  ['Toilet is backing up with sewage into the tub', 'urgent'],
  ['URGENT call me back please', 'unsure'],
  ['still waiting, nobody has come', 'unsure'],
  ['the thing in the kitchen is making that noise again', 'unsure'],
  ['Front door won\'t lock, I have to leave it unlocked when I go out', 'medium'],
  ['Leak under the sink, I have a bucket under it now', 'medium']
];

/** Kofi only uses normal / emergency, so for his rows "urgent" is compared with his "emergency". */
function isUrgent_(level) { return level === 'urgent'; }

function testSorting() {
  var ui = SpreadsheetApp.getUi();
  var items = rows_(SHEETS.requests).filter(function (r) { return r.priority; }).map(function (r) {
    return { id: 'r' + r.req, label: '#' + r.req, text: String(r.what_they_said), saidUrgent: r.tenant_said_urgent,
      expect: String(r.priority).toLowerCase() === 'emergency' ? 'emergency' : 'normal', src: 'Kofi\'s sheet' };
  });
  TRICK_CASES.forEach(function (c, i) {
    items.push({ id: 'x' + (i + 1), label: 'trick ' + (i + 1), text: c[0], saidUrgent: /urgent|asap|emergency|help/i.test(c[0]) ? 'yes' : '',
      expect: c[1], src: 'trick case' });
  });
  var useAi = aiOn_();
  var ai = useAi ? aiTriage_(items) : {};
  var aiErr = ai.error || '';
  if (aiErr) { ai = {}; useAi = false; }

  function kofiRight(level, exp) { return isUrgent_(level) === (exp === 'emergency'); }
  var k = { n: 0, w: 0, a: 0, c: 0, em: 0, wCaught: 0, aCaught: 0, cCaught: 0, wFalse: 0, aFalse: 0, cFalse: 0, saidUrgent: 0, saidUrgentWrong: 0, unsure: 0 };
  var t = { n: 0, w: 0, a: 0, c: 0 };
  var rows = items.map(function (it) {
    var w = wordTriage_(it.text), a = ai[it.id], c = combine_(w, a), right;
    if (it.src === 'trick case') {
      t.n++; if (w.level === it.expect) t.w++; if (a && a.level === it.expect) t.a++; if (c.level === it.expect) t.c++;
      right = c.level === it.expect;
    } else {
      k.n++; if (kofiRight(w.level, it.expect)) k.w++; if (a && kofiRight(a.level, it.expect)) k.a++; if (kofiRight(c.level, it.expect)) k.c++;
      if (c.level === 'unsure') k.unsure++;
      if (it.expect === 'emergency') { k.em++; if (isUrgent_(w.level)) k.wCaught++; if (a && isUrgent_(a.level)) k.aCaught++; if (isUrgent_(c.level)) k.cCaught++; }
      else { if (isUrgent_(w.level)) k.wFalse++; if (a && isUrgent_(a.level)) k.aFalse++; if (isUrgent_(c.level)) k.cFalse++; }
      if (it.saidUrgent === 'yes') { k.saidUrgent++; if (it.expect !== 'emergency') k.saidUrgentWrong++; }
      right = kofiRight(c.level, it.expect);
    }
    return [it.label, it.src, it.text, it.saidUrgent, it.expect, w.level, a ? a.level : '', a ? a.why : '', c.level, right ? '✓' : 'MISS'];
  });

  var ss = ss_();
  var sh = ss.getSheetByName('Sorting test') || ss.insertSheet('Sorting test');
  sh.clear();
  var summary = [
    ['Sorting test, ' + fmt_(new Date(), 'MMM d, h:mm a') + (useAi ? ' (word check + AI: ' + AI_USED + ')' : ' (word check only' + (aiErr ? '; AI failed: ' + aiErr.slice(0, 120) : '; AI off or no key') + ')')],
    ['Urgent vs Kofi\'s own emergency calls on ' + k.n + ' requests: words ' + k.w + '/' + k.n + (useAi ? ', AI ' + k.a + '/' + k.n : '') + ', combined ' + k.c + '/' + k.n],
    ['Kofi\'s emergencies put in Urgent (of ' + k.em + '): words ' + k.wCaught + (useAi ? ', AI ' + k.aCaught : '') + ', combined ' + k.cCaught +
      '. Put in Urgent when Kofi said normal: words ' + k.wFalse + (useAi ? ', AI ' + k.aFalse : '') + ', combined ' + k.cFalse + '. Sent to Unsure: ' + k.unsure],
    ['Tenant wrote "urgent" on ' + k.saidUrgent + '; ' + k.saidUrgentWrong + ' of those were not emergencies (why the tenant\'s word is ignored)'],
    ['Trick cases, exact level (' + t.n + '): words ' + t.w + '/' + t.n + (useAi ? ', AI ' + t.a + '/' + t.n : '') + ', combined ' + t.c + '/' + t.n],
    ['']
  ];
  sh.getRange(1, 1, summary.length, 1).setValues(summary);
  sh.getRange(1, 1, 5, 1).setFontWeight('bold');
  var head = [['case', 'source', 'what they said', 'tenant said urgent', 'expected', 'words', 'AI', 'AI reason', 'combined', 'right?']];
  sh.getRange(7, 1, 1, 10).setValues(head).setFontWeight('bold').setBackground('#e6f4ea');
  sh.getRange(8, 1, rows.length, 10).setValues(rows);
  sh.setColumnWidth(3, 420); sh.setFrozenRows(7);
  ss.setActiveSheet(sh);
  ui.alert(summary.slice(0, 5).map(function (r) { return r[0]; }).join('\n\n'));
}

/* ------------------------------------------------------------------ */
/* Demo reset                                                          */
/* ------------------------------------------------------------------ */

var DEMO_SHEET = 'Demo start';

/**
 * Cleans the sheet back to Kofi's real data and saves it as the demo starting point:
 * removes test requests (after #120), undoes merges, drops "Also reported" notes, empties the Log.
 */
function saveDemoStart() {
  var ui = SpreadsheetApp.getUi();
  var maxReq = rows_(SHEETS.requests).reduce(function (m, r) { return Math.max(m, +r.req || 0); }, 0);
  var ans = ui.prompt('Save the demo starting point',
    'What is the last REAL request number (the last row of the sheet you imported)? For Kofi\'s sheet it is 120.\n\n' +
    'Requests after it are treated as tests and deleted. Merges are undone and the Log is emptied. The sheet goes up to #' + maxReq + ' now.\n' +
    'Leave it blank to keep every request.', ui.ButtonSet.OK_CANCEL);
  if (ans.getSelectedButton() !== ui.Button.OK) return;
  var lastReal = String(ans.getResponseText()).replace(/\D/g, '') ? +String(ans.getResponseText()).replace(/\D/g, '') : maxReq;
  var sh = sheet_(SHEETS.requests), map = cols_(sh);
  var rows = rows_(SHEETS.requests);
  for (var i = rows.length - 1; i >= 0; i--) if (+rows[i].req > lastReal) sh.deleteRow(rows[i]._row);
  rows_(SHEETS.requests).forEach(function (r) {
    var notes = String(r.notes || '');
    var clean = notes.split(' | ').filter(function (n) { return !/^(Also reported .*\(#\d+\)|Merged into #\d+)/.test(n) && !/^Tenant replied /.test(n); }).join(' | ');
    if (/Merged into #\d+/.test(notes)) sh.getRange(r._row, map.done + 1).setValue('');
    if (clean !== notes) sh.getRange(r._row, map.notes + 1).setValue(clean);
  });
  var log = sheet_(SHEETS.log);
  if (log.getLastRow() > 1) log.deleteRows(2, log.getLastRow() - 1);
  refreshAll();
  var ss = ss_(), snap = ss.getSheetByName(DEMO_SHEET) || ss.insertSheet(DEMO_SHEET);
  snap.clear();
  var vals = sh.getRange(1, 1, sh.getLastRow(), sh.getLastColumn()).getValues();
  snap.getRange(1, 1, vals.length, vals[0].length).setValues(vals);
  snap.hideSheet();
  ss.setActiveSheet(sh);
  ui.alert('Saved: ' + (vals.length - 1) + ' requests. Use Kestrel > Demo: reset to the starting point after each practice run.');
}

/** Puts the Requests tab back exactly as saved, and empties the Log. */
function resetDemo() {
  var ui = SpreadsheetApp.getUi();
  var ss = ss_(), snap = ss.getSheetByName(DEMO_SHEET);
  if (!snap) { ui.alert('Save a starting point first (Kestrel > Demo: clean up test data and save as the starting point).'); return; }
  if (ui.alert('Reset the demo?', 'Requests go back to the saved starting point and the Log is emptied. Changes made since then are lost.', ui.ButtonSet.OK_CANCEL) !== ui.Button.OK) return;
  var sh = sheet_(SHEETS.requests);
  var vals = snap.getRange(1, 1, snap.getLastRow(), snap.getLastColumn()).getValues();
  if (sh.getLastRow() > vals.length) sh.deleteRows(vals.length + 1, sh.getLastRow() - vals.length);
  sh.getRange(1, 1, vals.length, vals[0].length).setValues(vals);
  var log = sheet_(SHEETS.log);
  if (log.getLastRow() > 1) log.deleteRows(2, log.getLastRow() - 1);
  ui.alert('Reset: ' + (vals.length - 1) + ' requests, empty Log. Ready for the next run.');
}

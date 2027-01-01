/**
 * Timesheet — Google Sheet as the database, Apps Script as the API.
 *
 * Deploy:  Deploy > New deployment > Web app
 *            Execute as:      Me
 *            Who has access:  Anyone
 *
 * "Execute as: Me" is the whole point: the script always runs as you, the
 * owner, whoever calls it. So the Sheet is never shared with anybody. Your
 * people only ever see the web app URL — never the Sheet, never each other.
 *
 * Nobody can call this usefully without a token, and tokens are UUIDs handed
 * out one per person in their invite link. The web app URL alone gets you
 * nothing but an error.
 */

var SHEETS = {
  people:  ['id', 'name', 'email', 'rate', 'role', 'token', 'active',
            'salt', 'hash', 'mustChange', 'tempExpires'],
  entries: ['email', 'day', 'in', 'out', 'note', 'updatedAt'],
  periods: ['email', 'month', 'paid', 'paidAt', 'rate'],
  adjust:  ['id', 'email', 'month', 'label', 'amount', 'addedAt', 'by'],
  log:     ['at', 'who', 'action', 'target', 'detail']
};

/* ------------------------------------------------------------- plumbing */

function doGet(e)  { return handle(e, (e && e.parameter) || {}); }

function doPost(e) {
  var body = {};
  try { body = JSON.parse(e.postData.contents); } catch (err) { body = {}; }
  // Query parameters still win for callback, so JSONP works either way.
  var p = e.parameter || {};
  for (var k in p) if (!(k in body)) body[k] = p[k];
  return handle(e, body);
}

function handle(e, p) {
  var out;
  try {
    out = route(p);
  } catch (err) {
    out = { error: String(err && err.message ? err.message : err) };
  }
  var json = JSON.stringify(out);

  // JSONP when a callback is asked for, plain JSON otherwise. JSONP is the
  // fallback for browsers that will not read a cross-origin JSON response.
  if (p.callback) {
    return ContentService
      .createTextOutput(p.callback + '(' + json + ');')
      .setMimeType(ContentService.MimeType.JAVASCRIPT);
  }
  return ContentService
    .createTextOutput(json)
    .setMimeType(ContentService.MimeType.JSON);
}

function route(p) {
  var action = p.action || 'ping';
  if (action === 'ping')   return { ok: true, ready: hasBook() };
  if (action === 'setup')  return setup(p);
  if (action === 'login')  return login(p);
  if (action === 'forgot') return forgot(p);

  var who = auth(p.token);
  switch (action) {
    case 'me':        return { ok: true, me: publicPerson(who) };
    case 'month':     return getMonth(who, p);
    case 'save':      return saveEntry(who, p);
    case 'dashboard': return dashboard(who, p);
    case 'people':    return { ok: true, people: listPeople(who) };
    case 'addPerson': return addPerson(who, p);
    case 'setPerson': return setPerson(who, p);
    case 'paid':      return setPaid(who, p);
    case 'logs':      return { ok: true, rows: readLogs(who, p) };
    case 'summary':      return summary(who, p);
    case 'setPassword':  return setPassword(who, p);
    case 'resetPassword':return resetPassword(who, p);
    case 'emailInvite':  return emailInvite(who, p);
    case 'deletePerson': return deletePerson(who, p);
    case 'adjustments':  return { ok: true, rows: listAdjust(who, p) };
    case 'addAdjust':    return addAdjust(who, p);
    case 'removeAdjust': return removeAdjust(who, p);
    default: throw new Error('Unknown action: ' + action);
  }
}

/* --------------------------------------------------------------- sheets */

function book() { return SpreadsheetApp.getActiveSpreadsheet(); }
function hasBook() {
  var s = book().getSheetByName('people');
  return !!(s && s.getLastRow() > 1);
}

function tab(name) {
  var ss = book(), sh = ss.getSheetByName(name);
  if (sh) {
    // a sheet made by an older version may be short a column
    var have = sh.getLastColumn();
    if (have < SHEETS[name].length) {
      sh.getRange(1, have + 1, 1, SHEETS[name].length - have)
        .setValues([SHEETS[name].slice(have)]).setFontWeight('bold');
    }
    return sh;
  }
  if (!sh) {
    sh = ss.insertSheet(name);
    sh.appendRow(SHEETS[name]);
    sh.setFrozenRows(1);
    sh.getRange(1, 1, 1, SHEETS[name].length).setFontWeight('bold');
    // stop Sheets turning 2026-12-01 into a date and 09:00 into a time
    if (name === 'entries') sh.getRange('B:E').setNumberFormat('@');
    if (name === 'periods') sh.getRange('B:B').setNumberFormat('@');
  }
  return sh;
}

/** Every row of a tab as objects keyed by the header. */
function rows(name) {
  var sh = tab(name), last = sh.getLastRow();
  if (last < 2) return [];
  var head = SHEETS[name];
  var values = sh.getRange(2, 1, last - 1, head.length).getValues();
  return values.map(function (r, i) {
    var o = { _row: i + 2 };
    head.forEach(function (h, c) { o[h] = r[c]; });
    return o;
  });
}

function writeRow(name, rowIndex, obj) {
  var head = SHEETS[name];
  tab(name).getRange(rowIndex, 1, 1, head.length)
    .setValues([head.map(function (h) { return obj[h] === undefined ? '' : obj[h]; })]);
}

function appendRow(name, obj) {
  var head = SHEETS[name];
  tab(name).appendRow(head.map(function (h) { return obj[h] === undefined ? '' : obj[h]; }));
}

function note(who, action, target, detail) {
  appendRow('log', {
    at: new Date(), who: who ? who.email : 'anonymous',
    action: action, target: target || '', detail: detail || ''
  });
}

/* ------------------------------------------------------------ passwords

   A bare SHA-256 of a password is a poor way to store one: it is built to
   be fast, so anyone holding the Sheet could try billions of guesses an
   hour. Same hash, used properly instead — a random salt per person and
   the digest fed through itself ITERATIONS times, so each guess costs the
   attacker what it costs us, and two people with the same password still
   store different values.
   ------------------------------------------------------------------- */

var ITERATIONS = 4096;

function newSalt() { return Utilities.getUuid().replace(/-/g, ''); }

/** The page tells us its own address so emails can link back to it. */
function rememberPageUrl(url) {
  url = String(url || '');
  if (url.indexOf('http') !== 0) return;
  PropertiesService.getScriptProperties().setProperty('pageUrl', url);
}
function pageUrl() {
  return PropertiesService.getScriptProperties().getProperty('pageUrl') || '';
}

function hashPw(pw, salt) {
  var key = Utilities.base64Decode(Utilities.base64Encode(String(salt)));   // salt as bytes
  var bytes = Utilities.computeHmacSha256Signature(String(pw), String(salt));
  for (var i = 1; i < ITERATIONS; i++) bytes = Utilities.computeHmacSha256Signature(bytes, key);
  return Utilities.base64Encode(bytes);
}

/** Compares without leaking where the first difference is. */
function sameHash(a, b) {
  a = String(a || ''); b = String(b || '');
  if (a.length !== b.length) return false;
  var diff = 0;
  for (var i = 0; i < a.length; i++) diff |= a.charCodeAt(i) ^ b.charCodeAt(i);
  return diff === 0;
}

/** Readable, unambiguous, and not worth guessing: 10 chars from a 32-letter set. */
function tempPassword() {
  var ALPHA = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789';   // no I, O, 0, 1
  var out = '';
  for (var i = 0; i < 10; i++) out += ALPHA.charAt(Math.floor(Math.random() * ALPHA.length));
  return out.slice(0, 5) + '-' + out.slice(5);
}

function findByEmail(email) {
  email = String(email || '').trim().toLowerCase();
  if (!email) return null;
  return rows('people').filter(function (x) {
    return String(x.email).trim().toLowerCase() === email;
  })[0] || null;
}

/** Email and password, in exchange for the same token an invite link carries. */
function login(p) {
  var who = findByEmail(p.email);
  var bad = { error: 'That email and password do not match.' };
  if (!who || !who.hash) return bad;
  if (who.active === false || who.active === 'FALSE')
    return { error: 'That account has been turned off.' };

  if (!sameHash(hashPw(p.password, who.salt), who.hash)) {
    note({ email: p.email }, 'LOGIN_FAILED', String(p.email), 'wrong password');
    return bad;
  }
  var must = who.mustChange === true || who.mustChange === 'TRUE';
  if (must && who.tempExpires && new Date(who.tempExpires).getTime() < Date.now())
    return { error: 'That temporary password has expired. Ask for another.' };

  note(who, 'LOGIN', '', must ? 'with a temporary password' : '');
  return { ok: true, token: who.token, mustChange: must };
}

/** Sets or changes a password. Clears the temporary flag. */
function setPassword(who, p) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var pw = String(p.password || '');
    if (pw.length < 8) throw new Error('Use at least 8 characters.');
    var row = findByEmail(who.email);
    row.salt = newSalt();
    row.hash = hashPw(pw, row.salt);
    row.mustChange = false;
    row.tempExpires = '';
    writeRow('people', row._row, row);
    note(who, 'PASSWORD_SET', who.email, '');
    return { ok: true };
  } finally { lock.releaseLock(); }
}

/** Anyone may ask; only the mailbox owner gets anything. */
function forgot(p) {
  rememberPageUrl(p.pageUrl);
  var quiet = { ok: true, sent: true };        // never say whether an address is registered
  var who = findByEmail(p.email);
  if (!who || who.active === false || who.active === 'FALSE') return quiet;
  issueTemp(who, who, 'asked for a new password');
  return quiet;
}

/** Makes a temporary password, stores it hashed, and emails it. */
function issueTemp(actor, row, why) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var pw = tempPassword();
    row.salt = newSalt();
    row.hash = hashPw(pw, row.salt);
    row.mustChange = true;
    row.tempExpires = new Date(Date.now() + 60 * 60 * 1000);   // one hour
    writeRow('people', row._row, row);

    MailApp.sendEmail({
      to: String(row.email),
      subject: 'Your temporary timesheet password',
      body: 'Hello ' + row.name + ',\n\n' +
            'Here is a temporary password for the timesheet:\n\n    ' + pw + '\n\n' +
            'It works for one hour, and you will be asked to choose your own password ' +
            'as soon as you sign in.\n\n' +
            (pageUrl() ? 'Sign in at: ' + pageUrl() : 'Sign in at the timesheet page') +
            '\n\nIf you did not ask for this, you can ignore it — your old password still works.\n'
    });
    note(actor, 'TEMP_PASSWORD', String(row.email), why + '; expires in 1 hour');
    return true;
  } finally { lock.releaseLock(); }
}

function resetPassword(who, p) {
  needAdmin(who);
  rememberPageUrl(p.pageUrl);
  var row = findByEmail(p.who);
  if (!row) throw new Error('No such person.');
  if (!String(row.email)) throw new Error(row.name + ' has no email address to send it to.');
  issueTemp(who, row, 'reset by ' + who.email);
  return { ok: true, sentTo: String(row.email) };
}

/** Emails somebody their invite link. */
function emailInvite(who, p) {
  needAdmin(who);
  var row = findByEmail(p.who);
  if (!row) throw new Error('No such person.');
  if (!String(row.email)) throw new Error(row.name + ' has no email address.');
  var link = String(p.link || '');
  if (link.indexOf('http') !== 0) throw new Error('A link is needed.');

  MailApp.sendEmail({
    to: String(row.email),
    subject: 'Your timesheet',
    body: 'Hello ' + row.name + ',\n\n' +
          'Here is your own link to the timesheet. Open it on your phone or computer and ' +
          'it will keep you signed in there:\n\n' + link + '\n\n' +
          'You will see your own month and nothing else. You can set a password once you are in, ' +
          'so you can sign in with your email address from anywhere.\n\n' +
          'Keep the link to yourself — it is your sign-in.\n'
  });
  note(who, 'INVITE_EMAILED', String(row.email), '');
  return { ok: true, sentTo: String(row.email) };
}

/* ----------------------------------------------------------------- auth */

function auth(token) {
  if (!token) throw new Error('Not signed in.');
  var found = rows('people').filter(function (p) {
    return String(p.token) === String(token);
  })[0];
  if (!found) throw new Error('That link is not valid any more. Ask for a new one.');
  if (found.active === false || found.active === 'FALSE')
    throw new Error('That account has been turned off.');
  return found;
}

function isAdmin(p) { return String(p.role).toUpperCase() === 'ADMIN'; }
function needAdmin(p) {
  if (!isAdmin(p)) throw new Error('Administrators only.');
  return p;
}

/** Never hand the token of one person to another. */
function publicPerson(p) {
  return { id: p.id, name: p.name, email: p.email, rate: Number(p.rate) || 0,
           role: p.role, active: p.active !== false && p.active !== 'FALSE',
           hasPassword: !!p.hash,
           mustChange: p.mustChange === true || p.mustChange === 'TRUE' };
}

/* ---------------------------------------------------------------- setup */

/** Runs once, and only while the book is empty, so it cannot be used to add a second admin. */
function setup(p) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (hasBook()) throw new Error('This timesheet is already set up.');
    if (!p.name)  throw new Error('A name is needed.');
    rememberPageUrl(p.pageUrl);
    var token = Utilities.getUuid();
    appendRow('people', {
      id: Utilities.getUuid().slice(0, 8), name: p.name, email: p.email || '',
      rate: Number(p.rate) || 0, role: 'ADMIN', token: token, active: true
    });
    ['entries', 'periods', 'log'].forEach(tab);
    note({ email: p.email || p.name }, 'SETUP', p.name, 'first administrator');
    return { ok: true, token: token, me: { name: p.name, email: p.email || '', role: 'ADMIN' } };
  } finally {
    lock.releaseLock();
  }
}

/* ----------------------------------------------------------------- read */

function getMonth(who, p) {
  var m = String(p.month || '');
  var email = p.who && isAdmin(who) ? String(p.who) : who.email;
  if (email !== who.email && !isAdmin(who)) throw new Error('That is not your timesheet.');

  var target = email === who.email ? who :
    rows('people').filter(function (x) { return x.email === email; })[0];
  if (!target) throw new Error('No such person.');

  var mine = rows('entries').filter(function (r) {
    return r.email === email && dayKey(r.day).indexOf(m) === 0;
  });
  var days = {};
  mine.forEach(function (r) {
    days[dayKey(r.day)] = { in: timeKey(r.in), out: timeKey(r.out), note: String(r.note == null ? '' : r.note) };
  });

  var per = rows('periods').filter(function (r) {
    return r.email === email && monthKey(r.month) === m;
  })[0] || { paid: false, paidAt: '' };

  var myAdjust = rows('adjust')
    .filter(function (r) { return String(r.email) === email && monthKey(r.month) === m; })
    .map(function (r) { return { label: String(r.label), amount: Number(r.amount) || 0 }; });

  return { ok: true, who: publicPerson(target), month: m, days: days, adjust: myAdjust,
           paid: per.paid === true || per.paid === 'TRUE',
           paidAt: per.paidAt ? String(per.paidAt) : '',
           months: knownMonths() };
}

function knownMonths() {
  var seen = {};
  rows('entries').forEach(function (r) { seen[dayKey(r.day).slice(0, 7)] = 1; });
  rows('periods').forEach(function (r) { seen[monthKey(r.month)] = 1; });
  var now = new Date();
  for (var k = -1; k <= 1; k++) {
    var d = new Date(now.getFullYear(), now.getMonth() + k, 1);
    seen[d.getFullYear() + '-' + ('0' + (d.getMonth() + 1)).slice(-2)] = 1;
  }
  return Object.keys(seen).filter(function (m) { return /^\d{4}-\d{2}$/.test(m); }).sort().reverse();
}

/* ---------------------------------------------------------------- write */

function saveEntry(who, p) {
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var day = String(p.day || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(day)) throw new Error('Bad date.');
    var email = p.who && isAdmin(who) ? String(p.who) : who.email;
    if (email !== who.email && !isAdmin(who)) throw new Error('That is not your timesheet.');

    var m = day.slice(0, 7);
    var per = rows('periods').filter(function (r) { return r.email === email && monthKey(r.month) === m; })[0];
    if (per && (per.paid === true || per.paid === 'TRUE') && !isAdmin(who))
      throw new Error(m + ' has been marked paid and can no longer be edited.');

    var all = rows('entries');
    var existing = all.filter(function (r) { return r.email === email && dayKey(r.day) === day; })[0];
    var before = existing ? hours(existing.in, existing.out) : 0;
    var rec = { email: email, day: day, in: p.in || '', out: p.out || '',
                note: p.note || '', updatedAt: new Date() };

    if (existing) writeRow('entries', existing._row, rec);
    else appendRow('entries', rec);

    var after = hours(rec.in, rec.out);
    if (before !== after)
      note(who, 'TIME_CHANGED', email,
           day + '  ' + (rec.in || '—') + '–' + (rec.out || '—') +
           '  ' + after.toFixed(2) + ' h (was ' + before.toFixed(2) + ' h)');

    return { ok: true, hours: after, monthHours: monthHours(email, m) };
  } finally {
    lock.releaseLock();
  }
}

function setPaid(who, p) {
  needAdmin(who);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var email = String(p.who || ''), m = String(p.month || '');
    var paid = p.paid === true || p.paid === 'true';
    var all = rows('periods');
    var existing = all.filter(function (r) { return r.email === email && monthKey(r.month) === m; })[0];
    // Freeze the rate being paid. Without this, changing someone's rate later
    // would silently restate what you already paid them.
    var person = rows('people').filter(function (x) { return String(x.email) === email; })[0];
    var rec = { email: email, month: m, paid: paid, paidAt: paid ? new Date() : '',
                rate: paid ? (Number(person && person.rate) || 0) : '' };
    if (existing) writeRow('periods', existing._row, rec);
    else appendRow('periods', rec);
    note(who, paid ? 'MARKED_PAID' : 'MARKED_UNPAID', email,
         m + (paid ? ' at ' + (Number(person && person.rate) || 0) : ''));
    return { ok: true, paid: paid };
  } finally {
    lock.releaseLock();
  }
}

/* ---------------------------------------------------------------- admin */

function listPeople(who) {
  needAdmin(who);
  return rows('people').map(publicPerson);
}

function addPerson(who, p) {
  needAdmin(who);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    if (!p.name) throw new Error('A name is needed.');
    var email = String(p.email || '').trim();
    if (email && rows('people').some(function (x) {
      return String(x.email).toLowerCase() === email.toLowerCase();
    })) throw new Error('Somebody already uses that address.');

    var token = Utilities.getUuid();
    appendRow('people', {
      id: Utilities.getUuid().slice(0, 8), name: p.name, email: email,
      rate: Number(p.rate) || 0, role: (p.role === 'ADMIN' ? 'ADMIN' : 'RESOURCE'),
      token: token, active: true
    });
    note(who, 'PERSON_ADDED', email || p.name, 'rate ' + (Number(p.rate) || 0));
    return { ok: true, token: token, name: p.name, email: email };
  } finally {
    lock.releaseLock();
  }
}

function setPerson(who, p) {
  needAdmin(who);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var email = String(p.who || '');
    var found = rows('people').filter(function (x) { return String(x.email) === email; })[0];
    if (!found) throw new Error('No such person.');

    var was = [];
    if (p.rate !== undefined && p.rate !== '') {
      was.push('rate ' + found.rate + ' -> ' + Number(p.rate));
      found.rate = Number(p.rate) || 0;
    }
    if (p.role) { was.push('role ' + found.role + ' -> ' + p.role); found.role = p.role; }
    if (p.active !== undefined) {
      var on = p.active === true || p.active === 'true';
      was.push(on ? 'active' : 'inactive');
      found.active = on;
    }
    if (p.reissue === 'true' || p.reissue === true) {
      found.token = Utilities.getUuid();
      was.push('new invite link issued, the old one stopped working');
    }
    writeRow('people', found._row, found);
    note(who, 'PERSON_UPDATED', email, was.join('; '));
    return { ok: true, person: publicPerson(found),
             token: (p.reissue === 'true' || p.reissue === true) ? found.token : undefined };
  } finally {
    lock.releaseLock();
  }
}

/**
 * Removes somebody and everything of theirs. There is no undo here, so the
 * page asks twice; the Sheet's own version history is the only way back.
 */
function deletePerson(who, p) {
  needAdmin(who);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var row = findByEmail(p.who);
    if (!row) throw new Error('No such person.');
    if (String(row.email).toLowerCase() === String(who.email).toLowerCase())
      throw new Error('You cannot delete yourself.');
    if (String(row.role).toUpperCase() === 'ADMIN' && adminCount() <= 2)
      throw new Error('Make somebody else an administrator first.');

    var email = String(row.email);
    var counts = { entries: 0, periods: 0, adjust: 0 };
    ['entries', 'periods', 'adjust'].forEach(function (name) {
      var sh = tab(name), all = rows(name);
      // delete from the bottom up so earlier row numbers stay valid
      all.filter(function (r) { return String(r.email) === email; })
         .sort(function (a, b) { return b._row - a._row; })
         .forEach(function (r) { sh.deleteRow(r._row); counts[name]++; });
    });
    tab('people').deleteRow(row._row);

    note(who, 'PERSON_DELETED', email,
         row.name + ' — ' + counts.entries + ' day(s), ' + counts.periods +
         ' month(s), ' + counts.adjust + ' adjustment(s) removed');
    return { ok: true, removed: counts };
  } finally { lock.releaseLock(); }
}

function adminCount() {
  return rows('people').filter(function (x) {
    return String(x.role).toUpperCase() === 'ADMIN' &&
           x.active !== false && x.active !== 'FALSE';
  }).length;
}

/* ----------------------------------------------------- pay adjustments */

function listAdjust(who, p) {
  var m = String(p.month || '');
  var email = p.who && isAdmin(who) ? String(p.who) : who.email;
  if (email !== who.email && !isAdmin(who)) throw new Error('That is not your timesheet.');
  return rows('adjust')
    .filter(function (r) { return String(r.email) === email && monthKey(r.month) === m; })
    .map(function (r) {
      return { id: String(r.id), email: String(r.email), month: m, label: String(r.label),
               amount: Number(r.amount) || 0, addedAt: fmt(r.addedAt), by: String(r.by) };
    });
}

/** A named line on top of hours x rate: a bonus, expenses, an advance taken back. */
function addAdjust(who, p) {
  needAdmin(who);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var email = String(p.who || ''), m = String(p.month || '');
    if (!findByEmail(email)) throw new Error('No such person.');
    if (!/^\d{4}-\d{2}$/.test(m)) throw new Error('Bad month.');
    var label = String(p.label || '').trim();
    var amount = Number(p.amount);
    if (!label) throw new Error('Give the line a name, so the payslip explains itself.');
    if (!isFinite(amount) || amount === 0) throw new Error('Give an amount — negative to deduct.');

    var per = rows('periods').filter(function (r) {
      return r.email === email && monthKey(r.month) === m; })[0];
    if (per && (per.paid === true || per.paid === 'TRUE'))
      throw new Error(m + ' is already marked paid. Mark it unpaid first.');

    var id = Utilities.getUuid().slice(0, 8);
    appendRow('adjust', { id: id, email: email, month: m, label: label,
                          amount: amount, addedAt: new Date(), by: who.email });
    note(who, 'ADJUSTMENT_ADDED', email, m + '  ' + label + '  ' + amount);
    return { ok: true, id: id };
  } finally { lock.releaseLock(); }
}

function removeAdjust(who, p) {
  needAdmin(who);
  var lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    var id = String(p.id || '');
    var row = rows('adjust').filter(function (r) { return String(r.id) === id; })[0];
    if (!row) throw new Error('That line is already gone.');
    tab('adjust').deleteRow(row._row);
    note(who, 'ADJUSTMENT_REMOVED', String(row.email),
         monthKey(row.month) + '  ' + row.label + '  ' + row.amount);
    return { ok: true };
  } finally { lock.releaseLock(); }
}

function dashboard(who, p) {
  needAdmin(who);
  var m = String(p.month || '');
  var people = rows('people');
  var periods = rows('periods');

  var totals = {};
  rows('entries').forEach(function (r) {
    if (dayKey(r.day).indexOf(m) !== 0) return;
    totals[r.email] = (totals[r.email] || 0) + hours(r.in, r.out);
  });

  var extra = {}, extraLines = {};
  rows('adjust').forEach(function (r) {
    if (monthKey(r.month) !== m) return;
    var em = String(r.email);
    extra[em] = Math.round(((extra[em] || 0) + (Number(r.amount) || 0)) * 100) / 100;
    (extraLines[em] = extraLines[em] || []).push(
      { id: String(r.id), label: String(r.label), amount: Number(r.amount) || 0 });
  });

  var out = people.map(function (x) {
    var h = Math.round((totals[x.email] || 0) * 100) / 100;
    var per = periods.filter(function (q) { return q.email === x.email && monthKey(q.month) === m; })[0];
    var paid = per ? (per.paid === true || per.paid === 'TRUE') : false;
    var current = Number(x.rate) || 0;
    var usedRate = paid && per && per.rate !== '' && per.rate != null
                 ? Number(per.rate) || 0 : current;
    var earned = Math.round(h * usedRate * 100) / 100;
    var adj = extra[String(x.email)] || 0;
    return {
      name: x.name, email: x.email, rate: usedRate, currentRate: current, role: x.role,
      active: x.active !== false && x.active !== 'FALSE',
      hasPassword: !!x.hash,
      hours: h, earned: earned,
      adjust: adj, adjustLines: extraLines[String(x.email)] || [],
      amount: Math.round((earned + adj) * 100) / 100,
      paid: paid, paidAt: per && per.paidAt ? fmt(per.paidAt) : '',
      rateFrozen: paid && usedRate !== current,
      status: paid ? 'PAID' : (h > 0 || adj !== 0) ? 'DUE' : 'NO HOURS'
    };
  });

  var owedH = 0, owedA = 0, unpaid = 0;
  out.forEach(function (r) {
    if (!r.paid) { owedH += r.hours; owedA += r.amount; if (r.hours > 0 || r.adjust !== 0) unpaid++; }
  });

  return { ok: true, month: m, rows: out, months: knownMonths(),
           activeResources: out.filter(function (r) { return r.active; }).length,
           unpaid: unpaid,
           owedHours: Math.round(owedH * 100) / 100,
           owedAmount: Math.round(owedA * 100) / 100 };
}

/**
 * Hours per person per month. An administrator gets everybody; anybody else
 * gets only themselves, so this cannot be used to read round other people.
 */
function summary(who, p) {
  var mine = !isAdmin(who);
  var people = rows('people').filter(function (x) {
    return mine ? String(x.email) === who.email : true;
  });
  var wanted = {};
  people.forEach(function (x) { wanted[String(x.email)] = true; });

  var byPerson = {}, monthSet = {};
  rows('entries').forEach(function (r) {
    var em = String(r.email);
    if (!wanted[em]) return;
    var m = dayKey(r.day).slice(0, 7);
    if (!/^\d{4}-\d{2}$/.test(m)) return;
    monthSet[m] = true;
    byPerson[em] = byPerson[em] || {};
    byPerson[em][m] = Math.round(((byPerson[em][m] || 0) + hours(r.in, r.out)) * 100) / 100;
  });

  var paidSet = {};
  rows('periods').forEach(function (r) {
    if (!wanted[String(r.email)]) return;
    if (r.paid === true || r.paid === 'TRUE')
      paidSet[String(r.email) + '|' + monthKey(r.month)] = true;
  });

  var months = Object.keys(monthSet).sort();
  return {
    ok: true, mine: mine, months: months,
    people: people.map(function (x) {
      return { name: x.name, email: String(x.email), rate: Number(x.rate) || 0,
               active: x.active !== false && x.active !== 'FALSE',
               byMonth: byPerson[String(x.email)] || {} };
    }),
    paid: paidSet
  };
}

function readLogs(who, p) {
  needAdmin(who);
  var all = rows('log').reverse();
  var q = String(p.q || '').toLowerCase();
  if (q) all = all.filter(function (r) {
    return JSON.stringify(r).toLowerCase().indexOf(q) >= 0;
  });
  return all.slice(0, Number(p.limit) || 300).map(function (r) {
    return { at: fmt(r.at), who: String(r.who), action: String(r.action),
             target: String(r.target), detail: String(r.detail) };
  });
}

/* ------------------------------------------------- reading cells back

   Sheets coerces what it thinks are dates and times: the text 2026-12-01
   is stored as a Date, 09:00 as a time. Read back raw, those no longer
   match the strings they were written as, so every lookup silently misses.
   Everything that comes out of a cell goes through these.
   ------------------------------------------------------------------ */

function dayKey(v) {
  if (Object.prototype.toString.call(v) === '[object Date]')
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
  return String(v == null ? '' : v).trim();
}

function monthKey(v) {
  if (Object.prototype.toString.call(v) === '[object Date]')
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM');
  return String(v == null ? '' : v).trim();
}

function timeKey(v) {
  if (Object.prototype.toString.call(v) === '[object Date]')
    return Utilities.formatDate(v, Session.getScriptTimeZone(), 'HH:mm');
  return String(v == null ? '' : v).trim();
}

/* ---------------------------------------------------------------- maths */

/** Minutes past midnight, or null. Accepts 9:00, 09:00, 9:00 AM, 930. */
function mins(t) {
  if (t === null || t === undefined) return null;
  var s = String(t).trim().toLowerCase();
  if (!s || s === 'off' || s === '-') return null;

  // A Sheet cell typed as a time comes back as a Date.
  if (Object.prototype.toString.call(t) === '[object Date]')
    return t.getHours() * 60 + t.getMinutes();

  var pm = /p\.?m\.?/.test(s), am = /a\.?m\.?/.test(s);
  s = s.replace(/[ap]\.?m\.?/g, '').trim();
  var h, m;
  if (s.indexOf(':') >= 0) { var parts = s.split(':'); h = parseInt(parts[0], 10); m = parseInt(parts[1], 10); }
  else if (/^\d{3,4}$/.test(s)) { h = parseInt(s.slice(0, s.length - 2), 10); m = parseInt(s.slice(-2), 10); }
  else if (/^\d{1,2}$/.test(s)) { h = parseInt(s, 10); m = 0; }
  else return null;
  if (isNaN(h) || isNaN(m) || m < 0 || m > 59 || h < 0 || h > 23) return null;
  if (pm && h < 12) h += 12;
  if (am && h === 12) h = 0;
  return h * 60 + m;
}

/** An out time earlier than the in time is a night shift. */
function hours(a, b) {
  var x = mins(a), y = mins(b);
  if (x === null || y === null) return 0;
  var d = y - x;
  if (d < 0) d += 24 * 60;
  return Math.round((d / 60) * 100) / 100;
}

function monthHours(email, m) {
  var total = 0;
  rows('entries').forEach(function (r) {
    if (r.email === email && dayKey(r.day).indexOf(m) === 0) total += hours(r.in, r.out);
  });
  return Math.round(total * 100) / 100;
}

function fmt(d) {
  if (!d) return '';
  if (Object.prototype.toString.call(d) !== '[object Date]') return String(d);
  return Utilities.formatDate(d, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm:ss');
}

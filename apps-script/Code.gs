/**
 * Finance After Hours (Volopay): registration backend.
 * Lives inside the Google Sheet "Volopay Wine & Dine 2026: Registrations".
 * Deploy as a web app (Execute as: Me, Who has access: Anyone).
 * After pasting, run setup() once from the editor.
 */

var TZ = 'Asia/Kolkata';
var TAB = { guests: 'Guests', invites: 'Invites', settings: 'Settings', log: 'Email log' };

/* ---------------------------------------------------------------- setup */

function setup() {
  var ss = SpreadsheetApp.getActive();
  ScriptApp.getProjectTriggers().forEach(function (t) { ScriptApp.deleteTrigger(t); });
  ScriptApp.newTrigger('onStatusEdit').forSpreadsheet(ss).onEdit().create();
  ScriptApp.newTrigger('runScheduledEmails').timeBased().everyHours(1).create();
  Logger.log('Triggers installed. Sender: ' + Session.getActiveUser().getEmail());
}

/* ------------------------------------------------------------- helpers */

function sheet_(name) { return SpreadsheetApp.getActive().getSheetByName(name); }

function headers_(sh) {
  var h = sh.getRange(1, 1, 1, sh.getLastColumn()).getValues()[0];
  var map = {};
  h.forEach(function (name, i) { map[String(name).trim()] = i; });
  return { list: h, map: map };
}

function rows_(sh) {
  var hd = headers_(sh);
  var last = sh.getLastRow();
  if (last < 2) return [];
  var data = sh.getRange(2, 1, last - 1, hd.list.length).getValues();
  return data.map(function (r, i) {
    var o = { _row: i + 2 };
    hd.list.forEach(function (name, c) { o[name] = r[c]; });
    return o;
  });
}

function setCell_(sh, row, header, value) {
  var hd = headers_(sh);
  if (!(header in hd.map)) throw new Error('Missing column: ' + header);
  sh.getRange(row, hd.map[header] + 1).setValue(value);
}

function appendObj_(sh, obj) {
  var hd = headers_(sh);
  var row = hd.list.map(function (name) { return name in obj ? obj[name] : ''; });
  sh.appendRow(row);
  return sh.getLastRow();
}

function settings_() {
  var vals = sheet_(TAB.settings).getRange('A2:B40').getValues();
  var s = {};
  vals.forEach(function (r) { if (r[0]) s[String(r[0]).trim()] = r[1]; });
  return s;
}

function code_(len) {
  var chars = 'abcdefghjkmnpqrstuvwxyz23456789';
  var out = '';
  for (var i = 0; i < (len || 12); i++) out += chars.charAt(Math.floor(Math.random() * chars.length));
  return out;
}

function nextId_(sh, header, prefix) {
  var n = 0;
  rows_(sh).forEach(function (r) {
    var m = String(r[header] || '').match(/(\d+)$/);
    if (m) n = Math.max(n, parseInt(m[1], 10));
  });
  return prefix + ('000' + (n + 1)).slice(-3);
}

/** Stops text that starts with = + - @ from being read as a formula. */
function safe_(v) {
  v = String(v == null ? '' : v).replace(/[\u0000-\u001F\u007F]+/g, ' ').trim().slice(0, 500);
  return /^[=+\-@]/.test(v) ? "'" + v : v;
}

/** Counts events in a time window; returns false once the limit is reached. */
function throttle_(key, limit, seconds) {
  var cache = CacheService.getScriptCache();
  var n = Number(cache.get('t_' + key) || 0);
  if (n >= limit) return false;
  cache.put('t_' + key, String(n + 1), seconds);
  return true;
}

function sameText_(a, b) {
  a = String(a); b = String(b);
  var diff = a.length ^ b.length;
  for (var i = 0; i < Math.max(a.length, b.length); i++) diff |= (a.charCodeAt(i) || 0) ^ (b.charCodeAt(i) || 0);
  return diff === 0;
}

function token_() {
  return Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
}

function esc_(v) {
  return String(v == null ? '' : v)
    .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
}

function firstName_(full) {
  var f = String(full || '').trim().split(/\s+/)[0] || '';
  return f ? f.charAt(0).toUpperCase() + f.slice(1) : 'Guest';
}

function validEmail_(e) { return /^[^\s@]+@[^\s@]+\.[^\s@]{2,}$/.test(String(e || '').trim()); }

function now_() { return Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd HH:mm'); }

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function site_(s) { return String(s['Website address'] || '').replace(/\/+$/, ''); }

function findBy_(sh, header, value) {
  value = String(value || '').trim().toLowerCase();
  if (!value) return null;
  var list = rows_(sh);
  for (var i = 0; i < list.length; i++) {
    if (String(list[i][header] || '').trim().toLowerCase() === value) return list[i];
  }
  return null;
}

/* ----------------------------------------------------------------- API */

function doGet(e) {
  var p = (e && e.parameter) || {};
  try {
    var s = settings_();
    switch (p.action) {
      case 'status':
        return json_({ ok: true, open: s['Registrations open'] === true });

      case 'guest': {
        var g = findBy_(sheet_(TAB.guests), 'Guest link code', p.code);
        if (!g) return json_({ ok: false, error: 'not_found' });
        return json_({ ok: true, firstName: firstName_(g['Full name']), fullName: String(g['Full name']), status: g['Status'],
          invitesLeft: Number(g['Invites left']) || 0 });
      }

      case 'invite': {
        var inv = findBy_(sheet_(TAB.invites), 'Invite link code', p.code);
        if (!inv) return json_({ ok: false, error: 'not_found' });
        return json_({ ok: true, status: inv['Status'],
          inviteeName: inv['Invitee name'], inviteeEmail: inv['Invitee email'],
          inviteeCompany: inv['Invitee company'], inviteeTitle: inv['Invitee title'],
          inviterName: inv['Inviter name'], inviterCompany: inv['Inviter company'],
          inviterTitle: inv['Inviter title'], note: inv['Note'] });
      }

      case 'declineInvite': {
        var ish = sheet_(TAB.invites);
        var di = findBy_(ish, 'Invite link code', p.code);
        if (!di) return json_({ ok: false, error: 'not_found' });
        if (di['Status'] === 'Sent' || di['Status'] === 'Queued') setCell_(ish, di._row, 'Status', 'Declined');
        return json_({ ok: true });
      }

      case 'reconfirm': {
        var gsh = sheet_(TAB.guests);
        var rg = findBy_(gsh, 'Guest link code', p.code);
        if (!rg) return json_({ ok: false, error: 'not_found' });
        var answer = p.answer === 'yes' ? 'Yes' : p.answer === 'no' ? 'No' : '';
        if (!answer) return json_({ ok: false, error: 'bad_answer' });
        setCell_(gsh, rg._row, 'Reconfirmed', answer);
        return json_({ ok: true, answer: answer, firstName: firstName_(rg['Full name']) });
      }
    }
    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: 'server', detail: String(err) });
  }
}

function doPost(e) {
  var lock = LockService.getScriptLock();
  try {
    lock.waitLock(20000);
    var body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    if (body.website) return json_({ ok: true }); // honeypot field filled by bots
    if (body.action === 'register') return json_(register_(body));
    if (body.action === 'invite') return json_(invite_(body));
    if (body.action === 'admin') return json_(admin_(body));
    return json_({ ok: false, error: 'unknown_action' });
  } catch (err) {
    return json_({ ok: false, error: 'server', detail: String(err) });
  } finally {
    lock.releaseLock();
  }
}

function register_(b) {
  var s = settings_();
  if (!throttle_('reg_global', 40, 600)) return { ok: false, error: 'busy' };
  if (b.rsvp === 'decline') return decline_(b, s);
  if (s['Registrations open'] !== true) return { ok: false, error: 'closed' };

  var required = ['name', 'email', 'phone', 'company', 'title', 'food'];
  if (!b.drinks) b.drinks = 'Non alcoholic';
  for (var i = 0; i < required.length; i++) {
    if (!String(b[required[i]] || '').trim()) return { ok: false, error: 'missing', field: required[i] };
  }
  if (!validEmail_(b.email)) return { ok: false, error: 'bad_email' };
  if (b.privacy !== true) return { ok: false, error: 'privacy' };
  var foods = ['Veg', 'Non veg', 'Jain'];
  var drinks = ['Alcoholic', 'Non alcoholic', 'Prefer not to say'];
  if (foods.indexOf(b.food) < 0 || drinks.indexOf(b.drinks) < 0) return { ok: false, error: 'bad_choice' };

  var gsh = sheet_(TAB.guests);
  if (findBy_(gsh, 'Work email', b.email)) return { ok: false, error: 'duplicate' };

  var invitedBy = safe_(b.invitedBy);
  var inviteId = '';
  var ish = sheet_(TAB.invites);
  var inv = b.inviteCode ? findBy_(ish, 'Invite link code', b.inviteCode) : null;
  if (inv) { invitedBy = inv['Inviter name']; inviteId = inv['Invite ID']; }

  var id = nextId_(gsh, 'Guest ID', 'G');
  var code = code_(12);
  appendObj_(gsh, {
    'Guest ID': id,
    'Registered at': now_(),
    'Full name': safe_(b.name),
    'Work email': safe_(b.email).toLowerCase(),
    'Mobile': "'" + String(b.phone).replace(/[^\d+ ]/g, '').trim(),
    'Company': safe_(b.company),
    'Job title': safe_(b.title),
    'Food': b.food,
    'Drinks': b.drinks,
    'Allergies or notes': safe_(b.notes),
    'Invited by': invitedBy,
    'Invite ID': inviteId,
    'Source': safe_(b.source),
    'Show on guest list': b.showOnList === true ? 'Yes' : 'No',
    'Email updates': b.updates === true ? 'Yes' : 'No',
    'Privacy consent': 'Yes',
    'Status': 'Pending',
    'Invites left': Number(s['Invites per guest']) || 2,
    'Guest link code': code
  });

  if (inv) {
    setCell_(ish, inv._row, 'Status', 'Registered');
    setCell_(ish, inv._row, 'Registered guest ID', id);
  }

  sendTemplate_('registered', { 'Guest ID': id, 'Full name': b.name, 'Work email': b.email, 'Guest link code': code }, s);
  return { ok: true, code: code, firstName: firstName_(b.name) };
}

function decline_(b, s) {
  var required = ['name', 'email', 'company', 'title'];
  for (var i = 0; i < required.length; i++) {
    if (!String(b[required[i]] || '').trim()) return { ok: false, error: 'missing', field: required[i] };
  }
  if (!validEmail_(b.email)) return { ok: false, error: 'bad_email' };
  if (b.privacy !== true) return { ok: false, error: 'privacy' };
  var gsh = sheet_(TAB.guests);
  if (findBy_(gsh, 'Work email', b.email)) return { ok: false, error: 'duplicate' };
  var ish = sheet_(TAB.invites);
  var inv = b.inviteCode ? findBy_(ish, 'Invite link code', b.inviteCode) : null;
  var id = nextId_(gsh, 'Guest ID', 'G');
  appendObj_(gsh, {
    'Guest ID': id,
    'Registered at': now_(),
    'Full name': safe_(b.name),
    'Work email': safe_(b.email).toLowerCase(),
    'Company': safe_(b.company),
    'Job title': safe_(b.title),
    'Invited by': inv ? inv['Inviter name'] : '',
    'Invite ID': inv ? inv['Invite ID'] : '',
    'Source': safe_(b.source),
    'Show on guest list': 'No',
    'Email updates': 'No',
    'Privacy consent': 'Yes',
    'Status': 'Not attending',
    'Invites left': 0,
    'Guest link code': code_(12)
  });
  if (inv && (inv['Status'] === 'Sent' || inv['Status'] === 'Queued')) setCell_(ish, inv._row, 'Status', 'Declined');
  sendTemplate_('regret', { 'Guest ID': id, 'Full name': b.name, 'Work email': b.email, 'Guest link code': '' }, s);
  return { ok: true, declined: true };
}

function invite_(b) {
  var s = settings_();
  var gsh = sheet_(TAB.guests);
  var g = findBy_(gsh, 'Guest link code', b.code);
  if (!g) return { ok: false, error: 'not_found' };
  var left = Number(g['Invites left']) || 0;
  if (left <= 0) return { ok: false, error: 'no_invites_left' };
  if (!String(b.name || '').trim()) return { ok: false, error: 'missing', field: 'name' };
  if (!validEmail_(b.email)) return { ok: false, error: 'bad_email' };
  if (b.consent !== true) return { ok: false, error: 'consent' };
  var relations = ['Colleague at my company', 'Finance peer at another company', 'Friend', 'Other'];
  var relationship = relations.indexOf(b.relationship) >= 0 ? b.relationship : '';
  if (!throttle_('inv_' + g['Guest ID'], 8, 3600)) return { ok: false, error: 'busy' };
  if (/(https?:\/\/|www\.|\.(com|in|co|net|org|io|xyz|link|ly)\b)/i.test(String(b.note || '') + ' ' + String(b.name || ''))) return { ok: false, error: 'no_links' };

  var ish = sheet_(TAB.invites);
  if (findBy_(gsh, 'Work email', b.email) || findBy_(ish, 'Invitee email', b.email)) return { ok: false, error: 'cannot_invite' };
  var approved = g['Status'] === 'Approved';

  var id = nextId_(ish, 'Invite ID', 'I');
  var code = code_(12);
  var inv = {
    'Invite ID': id,
    'Sent at': now_(),
    'Inviter guest ID': g['Guest ID'],
    'Inviter name': g['Full name'],
    'Inviter company': g['Company'],
    'Inviter title': g['Job title'],
    'Invitee name': safe_(b.name),
    'Invitee email': safe_(b.email).toLowerCase(),
    'Invitee company': safe_(b.company),
    'Invitee title': safe_(b.title),
    'Note': safe_(String(b.note || '').slice(0, 280)),
    'Invite link code': code,
    'Status': approved ? 'Sent' : 'Queued',
    'Relationship': relationship
  };
  appendObj_(ish, inv);
  setCell_(gsh, g._row, 'Invites left', left - 1);

  if (approved) sendInvite_(inv, s);
  return { ok: true, invitesLeft: left - 1, queued: !approved };
}

/* --------------------------------------------------------------- admin */

function adminLogin_(password) {
  var cache = CacheService.getScriptCache();
  var fails = Number(cache.get('admin_fails') || 0);
  if (fails >= 10) return { ok: false, error: 'locked' };
  var real = String(settings_()['Admin password'] || '');
  if (real.length < 12) return { ok: false, error: 'not_set' };
  if (!sameText_(String(password || ''), real)) {
    cache.put('admin_fails', String(fails + 1), 900);
    return { ok: false, error: 'bad_password' };
  }
  var t = token_();
  cache.put('adm_' + t, '1', 21600); // signed in for 6 hours
  return { ok: true, token: t };
}

function adminSession_(token) {
  return !!token && /^[a-f0-9]{64}$/.test(String(token)) && CacheService.getScriptCache().get('adm_' + token) === '1';
}

function admin_(b) {
  if (b.op === 'login') return adminLogin_(b.password);
  if (b.op === 'logout') { if (adminSession_(b.token)) CacheService.getScriptCache().remove('adm_' + b.token); return { ok: true }; }
  if (!adminSession_(b.token)) return { ok: false, error: 'session' };
  var gsh = sheet_(TAB.guests);
  var s = settings_();

  if (b.op === 'setStatus') {
    var allowed = ['Pending', 'Approved', 'Waitlist', 'Declined', 'Not attending'];
    if (allowed.indexOf(b.status) < 0) return { ok: false, error: 'bad_status' };
    var g = findBy_(gsh, 'Guest ID', b.guestId);
    if (!g) return { ok: false, error: 'not_found' };
    setCell_(gsh, g._row, 'Status', b.status);
    var emailed = false;
    if (b.status === 'Approved' && !g['Confirmation sent']) {
      g['Status'] = 'Approved';
      if (sendTemplate_('approved', g, s, [calendarInvite_(s)])) { setCell_(gsh, g._row, 'Confirmation sent', now_()); emailed = true; }
      else return { ok: false, error: 'email_failed' };
    }
    if (b.status === 'Approved') sendQueuedInvites_(g['Guest ID'], s);
    return { ok: true, emailed: emailed };
  }

  if (b.op === 'setNote') {
    var gn = findBy_(gsh, 'Guest ID', b.guestId);
    if (!gn) return { ok: false, error: 'not_found' };
    setCell_(gsh, gn._row, 'Admin notes', safe_(b.note));
    return { ok: true };
  }

  if (b.op === 'list') {
    var guests = rows_(gsh).filter(function (r) { return r['Guest ID']; }).map(function (r) {
      return { id: r['Guest ID'], at: String(r['Registered at']), name: r['Full name'], email: r['Work email'],
        phone: String(r['Mobile']), company: r['Company'], title: r['Job title'], food: r['Food'], drinks: r['Drinks'],
        notes: r['Allergies or notes'], invitedBy: r['Invited by'], source: r['Source'], showOnList: r['Show on guest list'],
        status: r['Status'], confirmed: String(r['Confirmation sent'] || ''), reconfirmed: r['Reconfirmed'],
        invitesLeft: r['Invites left'], adminNotes: r['Admin notes'] };
    });
    var invites = rows_(sheet_(TAB.invites)).filter(function (r) { return r['Invite ID']; }).map(function (r) {
      return { id: r['Invite ID'], at: String(r['Sent at']), inviter: r['Inviter name'], invitee: r['Invitee name'],
        email: r['Invitee email'], company: r['Invitee company'], title: r['Invitee title'], status: r['Status'], relationship: r['Relationship'] || '' };
    });
    return { ok: true, guests: guests, invites: invites,
      settings: { seatLimit: Number(s['Seat limit']) || 50, open: s['Registrations open'] === true, eventName: s['Event name'] } };
  }
  return { ok: false, error: 'unknown_op' };
}

/* --------------------------------------------------------- approvals */

/** Sends invites a guest made before their seat was confirmed. */
function sendQueuedInvites_(guestId, s) {
  var ish = sheet_(TAB.invites);
  rows_(ish).forEach(function (r) {
    if (r['Inviter guest ID'] === guestId && r['Status'] === 'Queued') {
      if (sendInvite_(r, s)) { setCell_(ish, r._row, 'Status', 'Sent'); setCell_(ish, r._row, 'Sent at', now_()); }
    }
  });
}

function onStatusEdit(e) {
  if (!e || !e.range) return;
  var sh = e.range.getSheet();
  if (sh.getName() !== TAB.guests) return;
  var hd = headers_(sh);
  var statusCol = hd.map['Status'] + 1;
  if (e.range.getColumn() > statusCol || e.range.getLastColumn() < statusCol) return;

  var s = settings_();
  for (var r = e.range.getRow(); r <= e.range.getLastRow(); r++) {
    if (r < 2) continue;
    var vals = sh.getRange(r, 1, 1, hd.list.length).getValues()[0];
    var g = {};
    hd.list.forEach(function (name, i) { g[name] = vals[i]; });
    g._row = r;
    if (g['Status'] === 'Approved' && !g['Confirmation sent']) {
      var ok = sendTemplate_('approved', g, s, [calendarInvite_(s)]);
      if (ok) setCell_(sh, r, 'Confirmation sent', now_());
      sendQueuedInvites_(g['Guest ID'], s);
    }
  }
}

/** Run this by hand if a confirmation email failed and you want to retry everyone missing one. */
function sendMissingConfirmations() {
  var s = settings_();
  var sh = sheet_(TAB.guests);
  rows_(sh).forEach(function (g) {
    if (g['Status'] === 'Approved' && !g['Confirmation sent']) {
      if (sendTemplate_('approved', g, s, [calendarInvite_(s)])) setCell_(sh, g._row, 'Confirmation sent', now_());
    }
  });
}

/* ---------------------------------------------------- scheduled emails */

function eventStart_(s) {
  var p = String(s['Start date and time']).split(/[-T:]/).map(Number); // yyyy-mm-ddThh:mm
  return { y: p[0], m: p[1], d: p[2], hh: p[3] || 0, mm: p[4] || 0 };
}

function dayKey_(y, m, d, offset) {
  var dt = new Date(Date.UTC(y, m - 1, d + offset));
  return Utilities.formatDate(dt, 'UTC', 'yyyy-MM-dd');
}

function runScheduledEmails() {
  var s = settings_();
  if (s['Send scheduled emails'] !== true) return;
  var st = eventStart_(s);
  var today = Utilities.formatDate(new Date(), TZ, 'yyyy-MM-dd');
  var hour = Number(Utilities.formatDate(new Date(), TZ, 'H'));

  var plan = [
    { type: 'venue', day: dayKey_(st.y, st.m, st.d, -3), from: 10 },
    { type: 'reconfirm', day: dayKey_(st.y, st.m, st.d, -2), from: 10 },
    { type: 'dayof', day: dayKey_(st.y, st.m, st.d, 0), from: 10 },
    { type: 'thanks', day: dayKey_(st.y, st.m, st.d, 1), from: 11 }
  ];
  plan.forEach(function (p) {
    if (today === p.day && hour >= p.from) sendBatch_(p.type, s);
  });
}

function alreadySent_() {
  var set = {};
  rows_(sheet_(TAB.log)).forEach(function (r) {
    if (String(r['Result']) === 'Sent') set[r['Guest ID'] + '|' + r['Email type']] = true;
  });
  return set;
}

function sendBatch_(type, s) {
  if ((type === 'venue' || type === 'dayof') && !String(s['Venue name'] || '').trim()) {
    logEmail_('', '', type, '', 'Skipped: venue not filled in Settings');
    return;
  }
  var sent = alreadySent_();
  rows_(sheet_(TAB.guests)).forEach(function (g) {
    if (g['Status'] !== 'Approved') return;
    if (g['Reconfirmed'] === 'No') return;
    if (type === 'reconfirm' && g['Reconfirmed'] === 'Yes') return;
    if (sent[g['Guest ID'] + '|' + type]) return;
    if (MailApp.getRemainingDailyQuota() < 5) return;
    sendTemplate_(type, g, s);
  });
}

/* Manual test: sends every template to you, using the first guest row's details. */
function sendTestEmailsToMe() {
  var s = settings_();
  var me = Session.getActiveUser().getEmail();
  var g = { 'Guest ID': 'TEST', 'Full name': 'Test Guest', 'Work email': me, 'Guest link code': 'test' };
  ['registered', 'approved', 'venue', 'reconfirm', 'dayof', 'thanks'].forEach(function (t) {
    sendTemplate_(t, g, s, t === 'approved' ? [calendarInvite_(s)] : null);
  });
  sendInvite_({ 'Invite ID': 'TEST', 'Inviter name': 'Ananya Rao', 'Inviter title': 'CFO', 'Inviter company': 'Example Co',
    'Invitee name': 'Test Guest', 'Invitee email': me, 'Note': 'This is a test note.', 'Invite link code': 'test' }, s);
}

/* --------------------------------------------------------- templates */

function button_(href, label, secondary) {
  var bg = secondary ? '#FFFFFF' : '#C9A96E';
  var fg = secondary ? '#14130F' : '#17130C';
  var border = secondary ? '1px solid #D8CFC0' : '1px solid #C9A96E';
  return '<a href="' + esc_(href) + '" style="display:inline-block;padding:12px 24px;margin:4px 8px 4px 0;border-radius:999px;' +
    'background:' + bg + ';color:' + fg + ';border:' + border + ';text-decoration:none;font-weight:600">' + esc_(label) + '</a>';
}

function wrap_(inner, s) {
  return '<div style="background:#F4F1EA;padding:24px 12px;font-family:Arial,Helvetica,sans-serif;color:#14152B">' +
    '<div style="max-width:560px;margin:0 auto;background:#FFFFFF;border:1px solid #E6E0D4;border-radius:4px;overflow:hidden">' +
    '<div style="background:#0B0C10;padding:22px 24px;border-bottom:2px solid #C9A96E">' +
    '<div style="color:#C9A96E;font-size:11px;letter-spacing:4px;text-transform:uppercase">Presented by Volopay</div>' +
    '<div style="color:#F3EEE4;font-family:Georgia,serif;font-size:24px;margin-top:6px">' + esc_(s['Event name'] || 'Finance After Hours') + '</div></div>' +
    '<div style="padding:24px;font-size:15px;line-height:1.6">' + inner + '</div></div></div>';
}

function details_(rows) {
  return '<table style="border-collapse:collapse;margin:8px 0 16px">' + rows.filter(function (r) { return r[1]; }).map(function (r) {
    return '<tr><td style="padding:4px 16px 4px 0;color:#5A6272;vertical-align:top">' + esc_(r[0]) + '</td><td style="padding:4px 0">' + r[1] + '</td></tr>';
  }).join('') + '</table>';
}

function signoff_(s) {
  var name = String(s['Sender name'] || '').trim();
  return '<p style="margin-top:28px">Warm regards,<br>' + (name ? esc_(name) + '<br>Volopay' : 'Team Volopay') + '</p>';
}

function eventRows_(s, withDress) {
  var venue = [s['Venue name'], s['Venue address']].filter(String).join(', ');
  var rows = [['Date', esc_(s['Event date'])], ['Time', '7:30 PM onwards'],
    ['Location', venue ? esc_(venue) : 'Whitefield, ' + esc_(s['City'] || 'Bengaluru')]];
  if (withDress) rows.push(['Dress', 'Smart casual']);
  return details_(rows);
}

function buildTemplate_(type, g, s) {
  var first = esc_(firstName_(g['Full name']));
  var site = site_(s);
  var guestLink = site + '/confirmed?g=' + encodeURIComponent(g['Guest link code']);
  var map = s['Map link'] ? '<a href="' + esc_(s['Map link']) + '">Open in Google Maps</a>' : '';
  var venue = [esc_(s['Venue name']), esc_(s['Venue address'])].filter(String).join(', ');
  var date = esc_(s['Event date']);
  var city = esc_(s['City'] || 'Bengaluru');
  var ev = esc_(s['Event name'] || 'Finance After Hours');
  var subject, html;

  switch (type) {
    case 'registered':
      subject = 'Thank you for registering: ' + (s['Event name'] || 'Finance After Hours');
      html = '<p>Dear ' + first + ',</p>' +
        '<p>Thank you for registering for ' + ev + ', a private evening for finance leaders hosted by Volopay.</p>' +
        '<p>We have received your details, and our team will be in touch shortly to confirm your seat.</p>' +
        eventRows_(s, false);
      break;

    case 'approved':
      subject = 'Your seat is confirmed: ' + (s['Event name'] || 'Finance After Hours') + ', ' + shortDate_(s);
      html = '<p>Dear ' + first + ',</p>' +
        '<p>We are pleased to confirm your seat at ' + ev + '.</p>' +
        eventRows_(s, true) +
        (venue ? '' : '<p>We will share the full venue address with you closer to the date.</p>') +
        '<p>A calendar invitation is attached for your convenience.</p>' +
        '<p>If you know a finance leader who would enjoy the evening, you are welcome to invite them using the link below.</p>' +
        button_(guestLink, 'Invite a peer') +
        '<p style="margin-top:20px">We look forward to welcoming you.</p>';
      break;

    case 'venue':
      subject = 'Venue details for ' + (s['Event name'] || 'Finance After Hours') + ' on Friday';
      html = '<p>Dear ' + first + ',</p><p>Here are the details for Friday evening.</p>' +
        details_([['Venue', venue], ['Map', map], ['Parking', esc_(s['Parking notes'])], ['Arrival', '7:30 PM, a short toast at 8:00 PM, dinner at 8:30 PM'], ['Dress', 'Smart casual']]);
      break;

    case 'reconfirm':
      subject = 'Are you still joining us on Friday?';
      html = '<p>Dear ' + first + ',</p><p>We\'re finalising the tables and the menu for ' + ev + ' on ' + date + '. Please confirm with one click:</p>' +
        '<p>' + button_(site + '/reconfirm?g=' + encodeURIComponent(g['Guest link code']) + '&a=yes', "Yes, I'm coming") +
        button_(site + '/reconfirm?g=' + encodeURIComponent(g['Guest link code']) + '&a=no', "I can't make it", true) + '</p>' +
        '<p>If your plans have changed, letting us know means someone on the waitlist can take your seat.</p>';
      break;

    case 'dayof':
      subject = 'See you tonight at 7:30 PM';
      var contact = s['Contact name'] && s['Contact phone'] ? '<p>If you need help finding us, call ' + esc_(s['Contact name']) + ' on ' + esc_(s['Contact phone']) + '.</p>' : '';
      html = '<p>Dear ' + first + ',</p><p>A quick reminder that ' + ev + ' is tonight. We look forward to welcoming you.</p>' +
        details_([['Venue', venue], ['Time', '7:30 PM onwards'], ['Dress', 'Smart casual']]) +
        (s['Map link'] ? '<p>' + button_(s['Map link'], 'Get directions to the venue') + '</p>' : '') + contact;
      break;

    case 'regret':
      subject = 'Thank you for letting us know';
      html = '<p>Dear ' + first + ',</p><p>Thank you for replying to our invitation to ' + ev + '. We\'re sorry you can\'t make it this time.</p>' +
        '<p>We\'ll keep you in mind for the next Volopay evening.</p>';
      break;

    case 'thanks':
      subject = 'Thank you for joining us last night';
      var fb = s['Feedback form link'] ? '<p>We\'d value two minutes of your feedback so the next evening is even better.</p>' + button_(s['Feedback form link'], 'Share feedback') : '';
      html = '<p>Dear ' + first + ',</p><p>Thank you for joining ' + ev + '. It was good to have you at the table.</p>' + fb;
      break;
  }
  return { subject: subject, html: wrap_(html + signoff_(s), s) };
}

function shortDate_(s) {
  var st = eventStart_(s);
  var months = ['January', 'February', 'March', 'April', 'May', 'June', 'July', 'August', 'September', 'October', 'November', 'December'];
  return st.d + ' ' + months[st.m - 1];
}

function sendTemplate_(type, g, s, attachments) {
  var t = buildTemplate_(type, g, s);
  return send_(g['Work email'], t.subject, t.html, g['Guest ID'], type, s, attachments);
}

function sendInvite_(inv, s) {
  var site = site_(s);
  var who = esc_(inv['Inviter name']) + (inv['Inviter title'] || inv['Inviter company'] ?
    ', ' + esc_([inv['Inviter title'], inv['Inviter company']].filter(String).join(' at ')) + ',' : '');
  var note = inv['Note'] ? '<p style="margin:16px 0 4px;color:#6B655B">A note from ' + esc_(firstName_(inv['Inviter name'])) + ':</p>' +
    '<blockquote style="margin:0 0 16px;padding:12px 16px;border-left:2px solid #C9A96E;background:#FAF7F0;font-family:Georgia,serif;font-style:italic">"' + esc_(inv['Note']) + '"</blockquote>' : '';
  var html = '<p>Dear ' + esc_(firstName_(inv['Invitee name'])) + ',</p>' +
    '<p>' + who + ' has invited you to join ' + esc_(s['Event name'] || 'Finance After Hours') +
    ', a private evening for finance leaders in ' + esc_(s['City'] || 'Bengaluru') + ', hosted by Volopay.</p>' + note +
    eventRows_(s, true) +
    '<p>Please use the link below to view your invitation and let us know if you can join.</p>' +
    button_(site + '/invite?i=' + encodeURIComponent(inv['Invite link code']), 'View your invitation');
  var subject = inv['Inviter name'] + ' has invited you to ' + (s['Event name'] || 'Finance After Hours');
  return send_(inv['Invitee email'], subject, wrap_(html + signoff_(s), s), inv['Invite ID'], 'invite', s);
}

function calendarInvite_(s) {
  var st = eventStart_(s);
  var en = String(s['End date and time']).split(/[-T:]/).map(Number);
  function stamp(p) { return p[0] + pad_(p[1]) + pad_(p[2]) + 'T' + pad_(p[3] || 0) + pad_(p[4] || 0) + '00'; }
  var loc = [s['Venue name'], s['Venue address']].filter(String).join(', ') || (s['City'] || 'Bengaluru');
  var ics = [
    'BEGIN:VCALENDAR', 'VERSION:2.0', 'PRODID:-//Volopay//Finance After Hours//EN', 'METHOD:PUBLISH', 'CALSCALE:GREGORIAN',
    'BEGIN:VTIMEZONE', 'TZID:Asia/Kolkata', 'BEGIN:STANDARD', 'DTSTART:19700101T000000', 'TZOFFSETFROM:+0530', 'TZOFFSETTO:+0530', 'TZNAME:IST', 'END:STANDARD', 'END:VTIMEZONE',
    'BEGIN:VEVENT',
    'UID:volopay-finance-after-hours-' + st.y + pad_(st.m) + pad_(st.d) + '@volopay.co',
    'DTSTAMP:' + Utilities.formatDate(new Date(), 'UTC', "yyyyMMdd'T'HHmmss'Z'"),
    'DTSTART;TZID=Asia/Kolkata:' + stamp([st.y, st.m, st.d, st.hh, st.mm]),
    'DTEND;TZID=Asia/Kolkata:' + stamp(en),
    'SUMMARY:' + icsText_(s['Event name'] || 'Finance After Hours'),
    'LOCATION:' + icsText_(loc),
    'DESCRIPTION:' + icsText_('A private evening for finance leaders, presented by Volopay. Dress: smart casual.'),
    'BEGIN:VALARM', 'TRIGGER:-PT3H', 'ACTION:DISPLAY', 'DESCRIPTION:Reminder', 'END:VALARM',
    'END:VEVENT', 'END:VCALENDAR'
  ].join('\r\n');
  return Utilities.newBlob(ics, 'text/calendar', 'finance-after-hours.ics');
}

function pad_(n) { return ('0' + n).slice(-2); }
function icsText_(t) { return String(t).replace(/\\/g, '\\\\').replace(/;/g, '\\;').replace(/,/g, '\\,').replace(/\n/g, '\\n'); }

function send_(to, subject, html, id, type, s, attachments) {
  try {
    var opts = { htmlBody: html, name: String(s['Sender name'] || 'Volopay') };
    if (s['Reply to email']) opts.replyTo = String(s['Reply to email']);
    if (attachments && attachments.length) opts.attachments = attachments;
    var plain = html.replace(/<br\s*\/?>/g, '\n').replace(/<\/p>/g, '\n\n').replace(/<[^>]+>/g, '').replace(/&amp;/g, '&');
    MailApp.sendEmail(String(to).trim(), subject, plain, opts);
    logEmail_(to, id, type, subject, 'Sent');
    return true;
  } catch (err) {
    logEmail_(to, id, type, subject, 'Failed: ' + err);
    return false;
  }
}

function logEmail_(to, id, type, subject, result) {
  appendObj_(sheet_(TAB.log), { 'Sent at': now_(), 'To': to, 'Guest ID': id, 'Email type': type, 'Subject': subject, 'Result': result });
}

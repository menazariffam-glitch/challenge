/**
 * Shift ros
/**
 * Shift roster - assignment sync.
 * Bound to the shift workbook. Deploy as a web app:
 * Deploy > New deployment > Web app > Execute as: Me > Who has access: Anyone.
 *
 * Accounts are kept in the script's own properties, never in the spreadsheet,
 * because the spreadsheet is readable by anyone who has the link.
 * Only the accounts listed in the property grid_editors may change a cell of a
 * month tab; every such change is written to the Edits tab with name and time.
 * Everyone signs in with their own name and password: there is no shared password,
 * and every read needs a live session. There are three roles: a manager does
 * everything, a floor manager only fills in Table 1 and Table 2 on the Day screen,
 * and a user reads. Managers live in the grid_editors property, floor managers in
 * floor_managers. A manager sets both from the app's Team screen, and the last
 * manager can never be turned off. The same accounts post to the Alerts feed.
 * A post goes either to every account or to the accounts the poster picks; a
 * reader sees the posts sent to everyone plus the ones sent to them. Posts are kept in the
 * script's own properties, never in the spreadsheet, and only the newest few
 * are kept so the properties quota is never at risk.
 * Run manage() from the editor to list accounts or to change one.
 *
 * Leave requests: any signed-in account asks for one or more days off, and the
 * request waits as pending in the script's own properties, never in the sheet.
 * A manager answers it from the app's Leave screen, oldest first, with that
 * person's balance on screen; accepting writes V into that person's cell in the
 * month tab and notes it in the Edits tab. The balance is the days a year a
 * manager sets, minus the V days already in that year's month tabs and the
 * accepted requests that are not in a tab yet; a day in both counts once.
 */
var SCHEMA = '4';
var TAB_NAME = 'Assignments';

/* ---------- venues ----------
   One workbook per venue. The Venues sheet lives in this (the original) workbook and
   holds the two codes of every venue with their own end dates. Nothing here is ever
   sent to a phone: the app only ever holds a token that names its venue. */
var VENUES_TAB = 'Venues';
var VENUE_COLS = ['venue_id', 'name', 'admin_code', 'admin_until', 'staff_code', 'staff_until', 'workbook_id', 'active'];
var CUR = { name: '', venue: 'v1', role: '', until: '', workbookId: '' };

function ss_() {
  var id = String(CUR.workbookId || '');
  var venue = String((CUR && CUR.venue) || 'v1');
  /* only venue 1 may use the workbook this script is bound to, and only when it has
     no id of its own. every other venue must open its own file or stop here. */
  if (!id) {
    if (venue === 'v1') return SpreadsheetApp.getActiveSpreadsheet();
    throw new Error('the workbook for this venue is not set');
  }
  try { return SpreadsheetApp.openById(id); }
  catch (err) { throw new Error('the workbook for this venue is missing - tell the admin'); }
}

function pad2_(n) { var t = String(n); return t.length < 2 ? '0' + t : t; }

/* a date out of a sheet cell or a form: a real Date, 2027-12-31, 31/12/2027 or 12/31/2027.
   A slash date that could be either day-first or month-first is refused, never guessed. */
function dateStr_(v) {
  if (v === null || v === undefined || v === '') return '';
  if (Object.prototype.toString.call(v) === '[object Date]') {
    try { return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd'); } catch (e0) { return ''; }
  }
  var t = String(v).trim();
  var m = t.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return m[1] + '-' + m[2] + '-' + m[3];
  m = t.match(/^(\d{1,2})[\/\-.](\d{1,2})[\/\-.](\d{4})$/);
  if (m) {
    var a = parseInt(m[1], 10), b = parseInt(m[2], 10), y = m[3];
    if (a > 12 && b <= 12) return y + '-' + pad2_(b) + '-' + pad2_(a);
    if (b > 12 && a <= 12) return y + '-' + pad2_(a) + '-' + pad2_(b);
    return '';
  }
  return '';
}

function today_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/* every account belongs to one venue: the property key carries the venue, so an
   account made in venue A simply does not exist in venue B */
function acctKey_(name, venue) {
  return 'acct_' + String(venue || (CUR && CUR.venue) || 'v1') + '__' + String(name);
}
function saltKey_(name, venue) {
  return 'hsalt_' + String(venue || (CUR && CUR.venue) || 'v1') + '__' + String(name);
}
function offKey_(name, venue) {
  return 'off_' + String(venue || (CUR && CUR.venue) || 'v1') + '__' + String(name);
}
function acctRead_(props, name, venue) {
  var v = String(venue || (CUR && CUR.venue) || 'v1');
  var val = props.getProperty(acctKey_(name, v));
  if (val === null || val === undefined) {
    if (v === 'v1') { var legacy = props.getProperty('acct_' + name); if (legacy !== null && legacy !== undefined) return legacy; }
    return null;
  }
  return val;
}
function saltRead_(props, name, venue) {
  var v = String(venue || (CUR && CUR.venue) || 'v1');
  var val = props.getProperty(saltKey_(name, v));
  if (val === null || val === undefined) {
    if (v === 'v1') { var legacy = props.getProperty('hsalt_' + name); if (legacy !== null && legacy !== undefined) return legacy; }
    return null;
  }
  return val;
}
/* the venue admin code is the only thing that may touch accounts, roles and
   subscriptions; a manager runs the shift grid but not the people */
function isVenueAdmin_() { return !!(CUR && CUR.role === 'admin'); }
function gKey_(key) { return String(key) + '_' + String((CUR && CUR.venue) || 'v1'); }
function subKey_(name, venue) {
  return 'sub_' + String(venue || (CUR && CUR.venue) || 'v1') + '__' + String(name);
}
/* a training subscription is a date; nothing set means training is not paid for */
function subRead_(name, venue) {
  try { return dateStr_(PropertiesService.getScriptProperties().getProperty(subKey_(name, venue))); } catch (e0) { return ''; }
}
/* the same date found through a key written with different capitals: an account
   made as "Mina" and a key saved as "mina" are the same person */
function subReadLoose_(name, venue) {
  var direct = subRead_(name, venue);
  if (direct) return direct;
  try {
    var props = PropertiesService.getScriptProperties();
    var want = ('sub_' + String(venue || (CUR && CUR.venue) || 'v1') + '__' + String(name)).toLowerCase();
    var keys = props.getKeys();
    for (var i = 0; i < keys.length; i++) {
      if (String(keys[i]).toLowerCase() === want) return dateStr_(props.getProperty(keys[i]));
    }
  } catch (e0) {}
  return '';
}
function subOk_(name, venue) {
  var d = subReadLoose_(name, venue);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) return false;
  return today_() <= d;
}
/* a new account starts with the venue's training date when the venue is active:
   otherwise every account added after the upgrade would be locked out of training */
function venueSubDate_() {
  var v = venueById_(CUR.venue);
  if (!v) return '';
  if (String(v.active || '').toLowerCase() === 'no') return '';
  var d = dateStr_(v.staff_until || v.admin_until || '');
  return /^\d{4}-\d{2}-\d{2}$/.test(d) ? d : '';
}
function inheritSub_(name) {
  if (!name) return '';
  var have = subRead_(name);
  if (have) return have;
  var d = venueSubDate_();
  if (!d) return '';
  try { PropertiesService.getScriptProperties().setProperty(subKey_(name), d); } catch (e0) {}
  return d;
}

function accountOff_(name, venue) {
  try {
    var v = String(venue || (CUR && CUR.venue) || 'v1');
    var raw = String(PropertiesService.getScriptProperties().getProperty(offKey_(name, v)) || '');
    return raw === '1';
  } catch (e0) { return false; }
}

function venuesTab_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(VENUES_TAB);
  if (!sh) {
    sh = ss.insertSheet(VENUES_TAB);
    sh.getRange(1, 1, 1, VENUE_COLS.length).setValues([VENUE_COLS]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
    /* venue 1 is the workbook this script already runs on: it keeps working with no setup */
    sh.getRange(2, 1, 1, VENUE_COLS.length).setValues([['v1', 'Main', '', '', '', '', '', 'yes']]);
  }
  return sh;
}

function venues_() {
  var cached = null;
  try { cached = CacheService.getScriptCache().get('venues_json'); } catch (e0) {}
  if (cached) { try { return JSON.parse(cached); } catch (e1) {} }
  var sh = venuesTab_();
  var last = sh.getLastRow();
  var out = [];
  if (last >= 2) {
    var vals = sh.getRange(2, 1, last - 1, VENUE_COLS.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      var r = vals[i];
      if (!String(r[0] || '').trim()) continue;
      out.push({
        venue: String(r[0]).trim(), name: String(r[1] || '').trim(),
        admin_code: String(r[2] || '').trim(), admin_until: dateStr_(r[3]),
        staff_code: String(r[4] || '').trim(), staff_until: dateStr_(r[5]),
        workbook_id: String(r[6] || '').trim(), active: String(r[7] || 'yes').trim()
      });
    }
  }
  try { CacheService.getScriptCache().put('venues_json', JSON.stringify(out), 60); } catch (e2) {}
  return out;
}

function vcodeKey_(venue, role) {
  return 'vcode_' + String(venue) + '_' + String(role === 'staff' ? 'staff' : 'admin');
}
function vcodeGet_(venue, role) {
  try { return String(PropertiesService.getScriptProperties().getProperty(vcodeKey_(venue, role)) || ''); } catch (e0) { return ''; }
}
function vcodeSet_(venue, role, code) {
  PropertiesService.getScriptProperties().setProperty(vcodeKey_(venue, role), String(code || '').toUpperCase());
}
function newCode_() {
  var A = 'ABCDEFGHJKLMNPQRSTUVWXYZ23456789', s = '', i;
  for (i = 0; i < 8; i++) s += A.charAt(Math.floor(Math.random() * A.length));
  return s;
}

function venueById_(id) {
  var list = venues_(), want = String(id || 'v1').toLowerCase();
  for (var i = 0; i < list.length; i++) if (list[i].venue.toLowerCase() === want) return list[i];
  return null;
}

function venueByCode_(code) {
  var c = String(code || '').trim().toUpperCase();
  if (!c) return null;
  var list = venues_();
  for (var i = 0; i < list.length; i++) {
    var v = list[i];
    if (String(vcodeGet_(v.venue, 'admin')).toUpperCase() === c) return { venue: v.venue, name: v.name, role: 'admin', until: v.admin_until, admin_until: v.admin_until, workbook_id: v.workbook_id, active: v.active };
    if (String(vcodeGet_(v.venue, 'staff')).toUpperCase() === c) return { venue: v.venue, name: v.name, role: 'staff', until: v.staff_until, admin_until: v.admin_until, workbook_id: v.workbook_id, active: v.active };
  }
  return null;
}

function venueClosed_(v) {
  if (!v) return false;
  if (String(v.active || 'yes').toLowerCase() === 'no') return true;
  if (v.admin_until && today_() > v.admin_until) return true;
  return false;
}

/* a Firebase custom token that names the venue: the room rules read auth.token.venue,
   so a phone cannot reach another venue's rooms whatever the screen shows */
function fbCustom_(venue, role, name) {
  var raw = '';
  try { raw = String(PropertiesService.getScriptProperties().getProperty('FIREBASE_KEY') || ''); } catch (e0) {}
  if (!raw) {
    Logger.log('fbCustom_: FIREBASE_KEY is not set, so no room key can be minted - rooms stay refused');
    return '';
  }
  var key;
  try { key = JSON.parse(raw); } catch (e1) {
    Logger.log('fbCustom_: FIREBASE_KEY is not valid JSON');
    return '';
  }
  if (!key || !key.private_key || !key.client_email) {
    Logger.log('fbCustom_: FIREBASE_KEY needs private_key and client_email');
    return '';
  }
  var now = Math.floor(new Date().getTime() / 1000);
  var header = { alg: 'RS256', typ: 'JWT' };
  var claim = {
    iss: key.client_email, sub: key.client_email,
    aud: 'https://identitytoolkit.googleapis.com/google.identity.identitytoolkit.v1.IdentityToolkit',
    iat: now, exp: now + 3600,
    uid: 'v_' + String(venue) + '_' + String(name || '').replace(/[^\w]/g, '').slice(0, 20),
    claims: { venue: String(venue), role: String(role || 'staff'), name: String(name || '') }
  };
  var b64 = function (o) { return Utilities.base64EncodeWebSafe(JSON.stringify(o)).replace(/=+$/, ''); };
  var unsigned = b64(header) + '.' + b64(claim);
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeRsaSha256Signature(unsigned, key.private_key)).replace(/=+$/, '');
  return unsigned + '.' + sig;
}

var HEADER = ['Date', 'Shift', 'Role', 'Name', 'Table 1', 'Table 2', 'Updated by', 'Updated at'];
var OLD_TAB = 'Assigners';
var TOKEN_DAYS = 180;
var ACCOUNT_COUNT = 10;
/* who may change the month grid: script property grid_editors, names comma separated.
   Everyone else, signed in or not, only reads. */
var TZ_ = 'Africa/Cairo';
var GRID_EDITORS_KEY = 'grid_editors';
var FLOOR_KEY = 'floor_managers';
/* the one account that may change the month grid: a setting, not a role */
var GRID_ACCOUNT_KEY = 'grid_account';
/* the employee number a manager imports, kept next to the account */
var EMP_PREFIX = 'emp_';
var EDITS_TAB = 'Edits';
var EDITS_HEAD = ['Timestamp', 'Account', 'Month', 'Person', 'Day', 'Old code', 'New code'];
/* the locked feed: only grid_editors may post. Any signed-in account reads the
   posts sent to everyone; it also sees the ones sent to it.
   Posts live in the script's own properties, never in the spreadsheet, newest first
   and capped, so the properties quota is never at risk. */
var ALERTS_TAB = 'Alerts';        // only used once, to clear the old readable tab
var ALERTS_KEY = 'alerts_feed';
var ALERTS_KEEP = 40;             // newest posts kept
var ALERTS_CHARS = 8000;          // under the 9 KB limit for one property value
var ALERT_MAX = 500;              // longest single post

/* ---- leave requests, also kept in the script's own properties ---- */
var LEAVE_KEY = 'leave_requests';
var LEAVE_KEEP = 4000;            // newest requests kept: a year at six a day is 2,190
var LEAVE_CHARS = 8000;           // under the 9 KB limit for one property value
/* one property value holds about 8 KB, and a year of requests needs far more,
   so the list is split over numbered values and joined again on the way in */
var LEAVE_PART = 'leave_part_';
var LEAVE_PARTS_MAX = 60;         // 60 x 7 KB: room for a year and then some
var LEAVE_TOTAL_CHARS = 400000;   // well inside the 500 KB the properties allow
var LEAVE_MAX_DAYS = 31;          // days one request may hold
var LEAVE_NOTE = 300;             // longest note on a request
var LEAVE_CODE = 'V';             // what an accepted request writes into the month tab
var LEAVE_ENT_KEY = 'leave_days';   // name -> days a year, one JSON property
var LEAVE_ENT_DEFAULT = 21;       // days a year for anyone a manager has not set
var MONTH_SHORT = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun',
  'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];

/* ---- edit these two lines, then run manage() to change an account ---- */
var TODO = 'list';        // 'list' | 'add' | 'set' | 'remove' | 'rename'
var TODO_NAME = '';       // which account, e.g. 'User 4'
var TODO_VALUE = '';      // new password for 'set', new name for 'rename'
var TODO_VENUE = 'v1';    // which venue manage() works on, e.g. 'v2'

function doGet(e) {
  var p = (e && e.parameter) || {};
  var cb = String(p.callback || '').replace(/[^\w.$]/g, '');
  var out;
  try {
    out = route_(p);
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  var body = cb ? cb + '(' + JSON.stringify(out) + ');' : JSON.stringify(out);
  return ContentService.createTextOutput(body)
    .setMimeType(cb ? ContentService.MimeType.JAVASCRIPT : ContentService.MimeType.JSON);
}

function route_(p) {
  var action = String(p.action || 'ping');
  /* read-only: the day's tables, for a signed-in account only.
     Handled before ensure_() so this path never writes anything. */
  if (action === 'day') {
    if (!who_(p.token)) return { ok: false, error: 'signed out' };
    var dDate = clean_(p.date), dShift = clean_(p.shift);
    if (!/^\d{4}-\d{2}-\d{2}$/.test(dDate)) return { ok: false, error: 'bad date' };
    if (!dShift) return { ok: false, error: 'bad shift' };
    return { ok: true, rows: list_(dDate, dShift, tabRead_()), open: true };
  }
  /* read-only: the alerts this reader may see, for a signed-in account only.
     Runs before ensure_() so it never writes. */
  if (action === 'alerts') {
    var aName = who_(p.token);
    if (!aName) return { ok: false, error: 'signed out' };
    return { ok: true, rows: listAlerts_(aName), people: feedPeople_(aName) };
  }
  /* read-only: the sound of one alert, and only for a reader who may see that alert */
  if (action === 'voice') {
    var vName = who_(p.token);
    if (!vName) return { ok: false, error: 'signed out' };
    var vRow = findAlert_(clean_(p.id));
    if (!vRow || !vRow.audio) return { ok: false, error: 'no voice note' };
    if (!seenBy_(vRow, String(vName || '').toLowerCase())) return { ok: false, error: 'no voice note' };
    var vBlob = DriveApp.getFileById(vRow.audio.id).getBlob();
    return {
      ok: true,
      mime: vRow.audio.mime || vBlob.getContentType(),
      secs: vRow.audio.secs || 0,
      data: Utilities.base64Encode(vBlob.getBytes())
    };
  }
  ensure_();
  try { migrateSubs_(); } catch (eMig) {}
  try { migrateCodes_(); } catch (eCod) {}
  if (action === 'ping') {
    var sh0 = tab_();
    return { ok: true, v: 17, tab: sh0.getName(), rows: Math.max(0, sh0.getLastRow() - 1) };
  }
  if (action === 'names') {
    if (!who_(p.token)) return { ok: false, error: 'signed out' };
    var all = accounts_(), out = [];
    for (var i = 0; i < all.length; i++) out.push(all[i].name);
    return { ok: true, names: out };
  }
  if (action === 'login') return login_(p.name, p.pass, p.code);

  /* the challenge page and its admin page keep their own accounts and their own
     keys: they never touch a staff session, so they answer before that check */
  if (action === 'chadmin') return chAdminOk_(p.pass) ? { ok: true, key: chNewKey_() } : { ok: false, error: 'wrong admin password' };
  if (action === 'chlist') return chKeyOk_(p.key) ? { ok: true, accounts: chListAll_() } : { ok: false, error: 'the admin session ended, sign in again' };
  if (action === 'chadd') return chAdd_(p, p.key);
  if (action === 'chdel') return chDel_(p, p.key);
  if (action === 'chsetpass') return chSetPass_(p, p.key);
  if (action === 'chsub') return chSub_(p, p.key);
  if (action === 'chlogin') return chLogin_(p);
  if (action === 'chwhoami') return chWho_(p);
  if (action === 'chlogout') return chLogout_(p);
  if (action === 'chfree') return chFree_(p, p.key);
  if (action === 'chping') return chWho_(p);
  if (action === 'chtrainer') return chTrainer_(p);

  var who = who_(p.token);
  if (!who) return { ok: false, error: 'signed out' };
  if (!active_(who)) return { ok: false, error: 'signed out' };

  if (action === 'me') return me_(who);
  if (action === 'whoami') {
    return {
      ok: true, name: who,
      grid: isGridEditor_(who),
      floor: isFloorManager_(who),
      edit: canEditGrid_(who),
      owner: gridAccount_(),
      sub: subRead_(who),
      subOk: subOk_(who),
      assign: canAssignDay_(who)
    };
  }
  if (action === 'alert') {
    var alock = LockService.getScriptLock();
    if (!alock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return alert_(p, who);
    } finally {
      alock.releaseLock();
    }
  }
  if (action === 'alertdel') {
    var adlock = LockService.getScriptLock();
    if (!adlock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return alertDel_(p, who);
    } finally {
      adlock.releaseLock();
    }
  }
  if (action === 'team') return team_(who);
  if (action === 'staffadd') {
    var saLock = LockService.getScriptLock();
    if (!saLock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return staffAdd_(p, who);
    } finally {
      saLock.releaseLock();
    }
  }
  if (action === 'subset') {
    var ssLock = LockService.getScriptLock();
    if (!ssLock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return subSet_(p, who);
    } finally {
      ssLock.releaseLock();
    }
  }
  if (action === 'importcheck') {
    /* the page reads the file back before it writes anything */
    if (!isVenueAdmin_()) return { ok: false, error: 'only the venue admin can import a schedule' };
    return importTarget_(clean_(p.job), clean_(p.month), who);
  }
  if (action === 'importsheet') {
    var impLock = LockService.getScriptLock();
    if (!impLock.tryLock(30000)) return { ok: false, error: 'busy, try again' };
    try {
      return importWrite_(p, who);
    } finally {
      impLock.releaseLock();
    }
  }
  if (action === 'fbkey') {
    /* why rooms are refused: no key in the properties means no room token at all */
    if (!isVenueAdmin_()) return { ok: false, error: 'only the venue admin can check this' };
    var kRaw = '';
    try { kRaw = String(PropertiesService.getScriptProperties().getProperty('FIREBASE_KEY') || ''); } catch (eK) {}
    return { ok: true, key: !!kRaw, minted: !!fbCustom_(CUR.venue, 'admin', who) };
  }
  if (action === 'vcode') {
    /* only the venue admin ever sees the two codes of his own venue */
    if (!isVenueAdmin_()) return { ok: false, error: 'only the venue admin can see the codes' };
    return { ok: true, venue: CUR.venue, admin: vcodeGet_(CUR.venue, 'admin'), staff: vcodeGet_(CUR.venue, 'staff') };
  }
  if (action === 'vcodenew') {
    if (!isVenueAdmin_()) return { ok: false, error: 'only the venue admin can change a code' };
    var which = String(clean_(p.role) || 'admin').toLowerCase() === 'staff' ? 'staff' : 'admin';
    var fresh = newCode_();
    vcodeSet_(CUR.venue, which, fresh);
    dropTokens_('');
    return { ok: true, venue: CUR.venue, role: which, code: fresh };
  }
  if (action === 'trainer') {
    /* the app asks before it opens the trainer: the answer comes from the server */
    var tOk = subOk_(who);
    return { ok: true, subOk: tOk, sub: subRead_(who), fb: tOk ? fbCustom_(CUR.venue, (CUR.role === 'admin' ? 'admin' : 'staff'), who) : '' };
  }
  if (action === 'staffoff') {
    var soLock = LockService.getScriptLock();
    if (!soLock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return staffOff_(p, who);
    } finally {
      soLock.releaseLock();
    }
  }
  if (action === 'role' || action === 'manager') {
    var glock = LockService.getScriptLock();
    if (!glock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return action === 'role' ? setRole_(p, who) : manager_(p, who);
    } finally {
      glock.releaseLock();
    }
  }
  if (action === 'cell') {
    var clock = LockService.getScriptLock();
    if (!clock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return cell_(p, who);
    } finally {
      clock.releaseLock();
    }
  }
  /* leave requests: everyone asks and reads their own; only a manager answers */
  if (action === 'import') {
    var ilock = LockService.getScriptLock();
    if (!ilock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      var impOut = importAccounts_(p, who);
      try { dropSheetNames_(); } catch (errDrop) {}
      return impOut;
    } finally {
      ilock.releaseLock();
    }
  }
  if (action === 'gridacct') {
    var galock = LockService.getScriptLock();
    if (!galock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return setGridAcct_(p, who);
    } finally {
      galock.releaseLock();
    }
  }
  if (action === 'acctedit') {
    var aelock = LockService.getScriptLock();
    if (!aelock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return setAccount_(p, who);
    } finally {
      aelock.releaseLock();
    }
  }
  if (action === 'acctlink') {
    var allock = LockService.getScriptLock();
    if (!allock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return setLink_(p, who);
    } finally {
      allock.releaseLock();
    }
  }
  if (action === 'acctdel') {
    var adlock = LockService.getScriptLock();
    if (!adlock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return delAccount_(p, who);
    } finally {
      adlock.releaseLock();
    }
  }
  if (action === 'leave') return leaveList_(who);
  if (action === 'leavehide') {
    var lhl = LockService.getScriptLock();
    if (!lhl.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return leaveHide_(p, who);
    } finally {
      lhl.releaseLock();
    }
  }
  if (action === 'leavecancel') {
    var lclock = LockService.getScriptLock();
    if (!lclock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return leaveCancel_(p, who);
    } finally {
      lclock.releaseLock();
    }
  }
  if (action === 'leavewrite') {
    var lwlock = LockService.getScriptLock();
    if (!lwlock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return leaveWrite_(who);
    } finally {
      lwlock.releaseLock();
    }
  }
  if (action === 'leavebal') return leaveBal_(p, who);
  if (action === 'leaveask' || action === 'leavedecide' || action === 'leaveset') {
    var lvlock = LockService.getScriptLock();
    if (!lvlock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      if (action === 'leaveask') return leaveAsk_(p, who);
      if (action === 'leavedecide') return leaveDecide_(p, who);
      return leaveSet_(p, who);
    } finally {
      lvlock.releaseLock();
    }
  }

  var date = clean_(p.date), shift = clean_(p.shift);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(date)) return { ok: false, error: 'bad date' };
  if (!shift) return { ok: false, error: 'bad shift' };
  if (action === 'list') return { ok: true, rows: list_(date, shift), me: who, grid: isGridEditor_(who) };
  if (action === 'set') {
    if (!canAssignDay_(who)) return { ok: false, error: 'this account cannot change the assignments' };
    var lock = LockService.getScriptLock();
    if (!lock.tryLock(25000)) return { ok: false, error: 'busy, try again' };
    try {
      return { ok: true, row: set_(date, shift, p.role, p.name, p.t1, p.t2, who) };
    } finally {
      lock.releaseLock();
    }
  }
  return { ok: false, error: 'unknown action' };
}

function clean_(v) {
  return String(v === null || v === undefined ? '' : v).replace(/\s+/g, ' ').replace(/^ /, '').replace(/ $/, '');
}

function secret_(v) {
  return String(v === null || v === undefined ? '' : v).replace(/^\s+/, '').replace(/\s+$/, '');
}

function role_(v) {
  var s = clean_(v).toLowerCase();
  if (s === 'supervisor' || s === 'sup' || s === 'inspector') return 'Supervisor';
  if (s === 'dealer' || s === 'deal') return 'Dealer';
  return '';
}

function dateKey_(v) {
  if (v instanceof Date) return Utilities.formatDate(v, TZ_, 'yyyy-MM-dd');
  return clean_(v);
}

/* ---------- accounts, kept in the script's own properties ---------- */
function newPass_() {
  var abc = 'abcdefghjkmnpqrstuvwxyz23456789', out = '', i;
  for (i = 0; i < 6; i++) out += abc.charAt(Math.floor(Math.random() * abc.length));
  return out;
}

function accounts_() {
  var props = PropertiesService.getScriptProperties();
  var v = String((CUR && CUR.venue) || 'v1');
  var pre = 'acct_' + v + '__';
  var keys = props.getKeys(), seen = {}, out = [];
  for (var i = 0; i < keys.length; i++) {
    var k = keys[i], name = '';
    if (k.indexOf(pre) === 0) name = k.slice(pre.length);
    else if (v === 'v1' && k.indexOf('acct_') === 0 && k.indexOf('__') === -1) name = k.slice(5);
    if (!name || seen[name.toLowerCase()]) continue;
    seen[name.toLowerCase()] = 1;
    out.push({ name: name, pass: String(acctRead_(props, name, v) || '') });
  }
  out.sort(function (a, b) { return a.name.localeCompare(b.name, 'en', { numeric: true }); });
  return out;
}

function dropTokens_(name) {
  var props = PropertiesService.getScriptProperties();
  var keys = props.getKeys();
  for (var i = 0; i < keys.length; i++) {
    if (keys[i].indexOf('tok_') !== 0) continue;
    var held = String(props.getProperty(keys[i]) || '');
    var bits = held.split('|');
    var tokVenue = String(bits[3] || 'v1');
    if (tokVenue !== String((CUR && CUR.venue) || 'v1')) continue;
    if (!name || bits[0] === name) props.deleteProperty(keys[i]);
  }
}

/* first run: drop the old readable tab and make the accounts.
   Passwords are never kept as they were typed: what is stored is the same
   fingerprint a session uses, so a copy of the store gives nothing away.
   An older store is converted in place, so nobody has to sign in again. */
function ensure_() {
  moveAlertsTab_();
  var props = PropertiesService.getScriptProperties();
  var have = props.getProperty('schema');
  if (have === SCHEMA) return;
  var ss = ss_();
  var old = ss.getSheetByName(OLD_TAB);
  if (old) ss.deleteSheet(old);
  if (have) {
    var keys = props.getKeys();
    for (var i = 0; i < keys.length; i++) {
      if (keys[i].indexOf('acct_') !== 0) continue;
      var nm = keys[i].slice(5);
      var held = String(props.getProperty(keys[i]) || '');
      if (!held || /^[0-9a-f]{64}$/.test(held)) continue;
      props.setProperty(keys[i], fp_(nm, held));
    }
    props.setProperty('schema', SCHEMA);
    return;
  }
  var lines = [];
  for (var n = 1; n <= ACCOUNT_COUNT; n++) {
    var name = 'User ' + n, pass = newPass_();
    props.setProperty(acctKey_(name), fp_(name, pass));
    lines.push(name + '   ' + pass);
  }
  props.setProperty('schema', SCHEMA);
  Logger.log('Fresh accounts (write these down and hand them out):\n' + lines.join('\n'));
}

/* run me from the editor: list accounts, or set a password / rename one */
function manage(venue, action, name, value) {
  ensure_();
  var wantVenue = String(venue || TODO_VENUE || 'v1');
  var vRow = venueById_(wantVenue);
  CUR = { name: '', venue: wantVenue, role: '', until: '', workbookId: (vRow && vRow.workbook_id) || '' };
  if (action) TODO = String(action);
  if (name) TODO_NAME = String(name);
  if (value) TODO_VALUE = String(value);
  var props = PropertiesService.getScriptProperties();
  var action = String(TODO || 'list').toLowerCase();
  var name = clean_(TODO_NAME), value = clean_(TODO_VALUE);
  if (action === 'add') {
    if (!name) { Logger.log('Set TODO_NAME first.'); return; }
    if (acctRead_(props, name) !== null) {
      Logger.log('"' + name + '" already exists. Use TODO = \'set\' to change its password.');
      return;
    }
    var fresh = value || newPass_();
    props.setProperty(acctKey_(name), fp_(name, fresh));
    var subNew = inheritSub_(name);
    Logger.log('Added "' + name + '" with password: ' + fresh + (subNew ? ' | training until ' + subNew : ''));
    return;
  }
  if (action === 'set') {
    if (!name || !value) { Logger.log('Set TODO_NAME and TODO_VALUE first.'); return; }
    props.setProperty(acctKey_(name), fp_(name, value));
    dropTokens_(name);
    Logger.log('Password for "' + name + '" is now: ' + value);
    return;
  }
  if (action === 'remove') {
    if (!name) { Logger.log('Set TODO_NAME first.'); return; }
    if (acctRead_(props, name) === null) { Logger.log('No account called "' + name + '".'); return; }
    props.deleteProperty(acctKey_(name));
    dropTokens_(name);
    Logger.log('Removed "' + name + '". Their old assignments in the sheet keep their name.');
    return;
  }
  if (action === 'editors') {
    if (!value) { Logger.log('Set TODO_VALUE to the names that may edit the grid, comma separated, e.g. Mina fam, User 2'); return; }
    props.setProperty(gKey_(GRID_EDITORS_KEY), value);
    Logger.log('Grid editors are now: ' + value);
    return;
  }
  if (action === 'rename') {
    var from = name, to = value;
    if (!from || !to) { Logger.log('Set TODO_NAME (old) and TODO_VALUE (new) first.'); return; }
    var held = acctRead_(props, from);
    if (held === null) { Logger.log('No account called "' + from + '".'); return; }
    props.setProperty(acctKey_(to), held);
    props.deleteProperty(acctKey_(from));
    dropTokens_(from);
    Logger.log('"' + from + '" is now "' + to + '". Password unchanged.');
    return;
  }
  var rows = accounts_(), out = [];
  for (var i = 0; i < rows.length; i++) {
    out.push((i + 1) + '. ' + rows[i].name +
      (empOf_(rows[i].name) ? '   #' + empOf_(rows[i].name) : '') +
      '   ' + roleOf_(rows[i].name));
  }
  Logger.log(out.length ? ('Accounts:\n' + out.join('\n')) : 'No accounts yet.');
  Logger.log('Passwords are kept only as fingerprints, so they cannot be printed. To give someone a new one, set TODO = \'set\' with TODO_NAME and TODO_VALUE.');
  Logger.log('Grid editors: ' + (props.getProperty(GRID_EDITORS_KEY) || '(nobody yet)'));
}

/* ---------- sign in ---------- */
function login_(name, pass, code) {
  var nm = clean_(name), pw = secret_(pass);
  if (!nm || !pw) return { ok: false, error: 'type your name and password' };
  /* the venue code decides which workbook this session may read and write */
  var vcode = String(code || '').trim();
  var v = null, role = '', until = '';
  if (vcode) {
    var byCode = venueByCode_(vcode);
    if (!byCode) return { ok: false, error: 'wrong venue code' };
    if (venueClosed_(byCode)) return { ok: false, error: 'this venue is closed' };
    if (byCode.until && today_() > byCode.until) return { ok: false, error: 'this venue code has expired' };
    v = byCode; role = byCode.role; until = byCode.until || '';
    CUR = { name: '', venue: v.venue, role: role, until: until, workbookId: v.workbook_id || '' };
  } else {
    /* no code at all: refused. The code is what says which workbook the session
       may read and write, so there is nothing safe to fall back to */
    return { ok: false, error: 'type the venue code' };
  }
  var rows = accounts_(), hit = null;
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].name.toLowerCase() !== nm.toLowerCase()) continue;
    var hsalt = String(saltRead_(PropertiesService.getScriptProperties(), rows[i].name) || rows[i].name);
    if (rows[i].pass === fp_(hsalt, pw)) { hit = rows[i]; break; }
  }
  if (!hit) return { ok: false, error: 'wrong name or password' };
  if (accountOff_(hit.name, CUR.venue)) return { ok: false, error: 'this account is stopped' };
  var token = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  dropTokens_(hit.name);
  var lprops = PropertiesService.getScriptProperties();
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  try {
    lprops.setProperty('prevlogin_' + hit.name, String(lprops.getProperty('lastin_' + hit.name) || ''));
    lprops.setProperty('lastin_' + hit.name, stamp);
  } catch (lErr) {}
  lprops.setProperty('tok_' + token,
    hit.name + '|' + new Date().getTime() + '|' + String(hit.pass) + '|' + CUR.venue + '|' + (role || '') + '|' + (until || ''));
  var isAdmin = (role === 'admin') || isGridEditor_(hit.name) || isFloorManager_(hit.name);
  return {
    ok: true, name: hit.name, token: token,
    grid: isGridEditor_(hit.name),
    floor: isFloorManager_(hit.name),
    edit: canEditGrid_(hit.name),
    owner: gridAccount_(),
    venue: CUR.venue,
    venueName: (v && v.name) || '',
    role: isAdmin ? 'admin' : (role || 'staff'),
    until: until || '',
    sub: subRead_(hit.name),
    subOk: subOk_(hit.name),
    fb: subOk_(hit.name) ? fbCustom_(CUR.venue, isAdmin ? 'admin' : (role || 'staff'), hit.name) : ''
  };
}

/* a fingerprint of the password an account had when a token was minted.
   A changed password, or a removed account, stops matching and the session ends. */
function fp_(name, pass) {
  var bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256,
    String(name) + '\u0001' + String(pass), Utilities.Charset.UTF_8);
  var out = '', i, b;
  for (i = 0; i < bytes.length; i++) {
    b = (bytes[i] < 0 ? bytes[i] + 256 : bytes[i]).toString(16);
    out += (b.length < 2 ? '0' : '') + b;
  }
  return out;
}

function who_(token) {
  var t = String(token || '').replace(/[^\w]/g, '');
  if (!t) return '';
  var props = PropertiesService.getScriptProperties();
  var held = String(props.getProperty('tok_' + t) || '');
  if (!held) return '';
  var parts = held.split('|');
  var name = parts[0], when = parseInt(parts[1], 10), print = String(parts[2] || '');
  var venue = String(parts[3] || 'v1'), role = String(parts[4] || ''), until = String(parts[5] || '');
  if (!name || !when || !print) return '';
  if (new Date().getTime() - when > TOKEN_DAYS * 86400000) return '';
  /* the account must still exist and still hold the password the token was minted with */
  var now = acctRead_(props, name, venue);
  if (now === null || now === undefined) return '';
  if (String(now) !== print) return '';
  /* the venue's own end date closes everything inside it; the code's own date closes
     only the person who signed in with that code */
  var v = venueById_(venue);
  if (venueClosed_(v)) return '';
  if (until && today_() > until) return '';
  CUR = { name: name, venue: venue, role: role, until: until, workbookId: (v && v.workbook_id) || '' };
  return name;
}

/* a name that was removed or renamed loses its session at once */
function active_(name) {
  var rows = accounts_(), low = String(name).toLowerCase();
  for (var i = 0; i < rows.length; i++) if (rows[i].name.toLowerCase() === low) return true;
  return false;
}

/* ---------- sheets ---------- */
function tab_() {
  var ss = ss_();
  var sh = ss.getSheetByName(TAB_NAME);
  if (!sh) {
    sh = ss.insertSheet(TAB_NAME);
    sh.getRange(1, 1, 1, HEADER.length).setValues([HEADER]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
    for (var c = 1; c <= HEADER.length; c++) sh.setColumnWidth(c, c === 4 ? 170 : 120);
  }
  return sh;
}

/* the Assignments tab, or null when it does not exist yet - never creates it */
function tabRead_() {
  return ss_().getSheetByName(TAB_NAME) || null;
}

function rows_(sh) {
  var last = sh.getLastRow();
  if (last < 2) return [];
  return sh.getRange(2, 1, last - 1, HEADER.length).getValues();
}

/* the rows of one date, and where they sit in the tab. Reading the whole tab
   for one day was the cost of opening the Day screen: with 6,975 written codes
   that is 55,800 cells every time. Column A says where the date's rows are, and
   only that block is read. */
function dateBlock_(sh, date) {
  var last = sh.getLastRow();
  if (last < 2) return { first: 0, rows: [] };
  var col = sh.getRange(2, 1, last - 1, 1).getValues();
  var hits = [], i;
  for (i = 0; i < col.length; i++) if (dateKey_(col[i][0]) === date) hits.push(i);
  if (!hits.length) return { first: 0, rows: [] };
  var from = hits[0], to = hits[hits.length - 1];
  var out = sh.getRange(from + 2, 1, to - from + 1, HEADER.length).getValues();
  return { first: from + 2, rows: out };
}

function list_(date, shift, sh) {
  var out = [];
  sh = sh || tab_();
  if (!sh) return out;
  var rows = dateBlock_(sh, date).rows;
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (dateKey_(r[0]) !== date) continue;
    if (clean_(r[1]) !== shift) continue;
    out.push({
      role: clean_(r[2]),
      name: clean_(r[3]),
      t1: clean_(r[4]),
      t2: clean_(r[5]),
      by: clean_(r[6]),
      at: clean_(r[7])
    });
  }
  return out;
}

function set_(date, shift, role, name, t1, t2, by) {
  var rl = role_(role), nm = clean_(name);
  if (!rl) throw new Error('bad role');
  if (!nm) throw new Error('bad name');
  var sh = tab_();
  var block = dateBlock_(sh, date);
  var rows = block.rows;
  var target = 0;
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (dateKey_(r[0]) !== date) continue;
    if (clean_(r[1]) !== shift) continue;
    if (clean_(r[2]).toLowerCase() !== rl.toLowerCase()) continue;
    if (clean_(r[3]).toLowerCase() !== nm.toLowerCase()) continue;
    target = i + block.first;
    break;
  }
  var stamp = Utilities.formatDate(new Date(), TZ_, 'yyyy-MM-dd HH:mm');
  var v1 = clean_(t1), v2 = clean_(t2);
  if (target && !v1 && !v2) {
    sh.deleteRow(target);
    return { role: rl, name: nm, t1: '', t2: '', by: clean_(by), at: stamp, deleted: true };
  }
  var vals = [[date, shift, rl, nm, v1, v2, clean_(by), stamp]];
  if (!target) target = sh.getLastRow() + 1;
  sh.getRange(target, 1, 1, HEADER.length).setNumberFormat('@').setValues(vals);
  return { role: rl, name: nm, t1: v1, t2: v2, by: clean_(by), at: stamp };
}

/* ---------- editing one cell of a month tab (a few named accounts only) ---------- */
function gridEditors_() {
  var propsG = PropertiesService.getScriptProperties();
  var raw = String(propsG.getProperty(gKey_(GRID_EDITORS_KEY)) || '');
  if (!raw && String((CUR && CUR.venue) || 'v1') === 'v1') raw = String(propsG.getProperty(GRID_EDITORS_KEY) || '');
  var parts = raw.split(','), out = [];
  for (var i = 0; i < parts.length; i++) {
    var n = clean_(parts[i]);
    if (n) out.push(n.toLowerCase());
  }
  return out;
}

function isGridEditor_(name) {
  /* whoever came in with the venue's admin code runs that venue like a manager */
  if (CUR && CUR.role === 'admin') return true;
  var low = String(name || '').toLowerCase(), list = gridEditors_();
  for (var i = 0; i < list.length; i++) if (list[i] === low) return true;
  return false;
}

/* ---------- who is a manager, who is a floor manager ---------- */
function floorManagers_() {
  var propsF = PropertiesService.getScriptProperties();
  var raw = String(propsF.getProperty(gKey_(FLOOR_KEY)) || '');
  if (!raw && String((CUR && CUR.venue) || 'v1') === 'v1') raw = String(propsF.getProperty(FLOOR_KEY) || '');
  var parts = raw.split(','), out = [];
  for (var i = 0; i < parts.length; i++) {
    var n = clean_(parts[i]);
    if (n) out.push(n.toLowerCase());
  }
  return out;
}

function isFloorManager_(name) {
  var low = String(name || '').toLowerCase(), list = floorManagers_();
  for (var i = 0; i < list.length; i++) if (list[i] === low) return true;
  return false;
}

/* the account name as it is written on the account, whatever case was given */
function realName_(name) {
  var rows = accounts_(), low = String(name || '').toLowerCase(), i;
  for (i = 0; i < rows.length; i++) if (rows[i].name.toLowerCase() === low) return rows[i].name;
  return '';
}

/* the one account that may change the month grid. It is a setting, not a role:
   every other manager reads the grid like everyone else. Until a manager picks
   one on the Team screen, the first manager stands in. */
function gridAccount_() {
  var props = PropertiesService.getScriptProperties();
  var want = clean_(String(props.getProperty(GRID_ACCOUNT_KEY) || ''));
  var mgrs = gridEditors_(), i;
  if (want) {
    for (i = 0; i < mgrs.length; i++) {
      if (mgrs[i] === want.toLowerCase()) return realName_(want) || want;
    }
  }
  if (!mgrs.length) return '';
  return realName_(mgrs[0]) || mgrs[0];
}

/* the month grid: the one grid account only */
function canEditGrid_(name) {
  var low = String(name || '').toLowerCase();
  var grid = gridAccount_().toLowerCase();
  return !!low && low === grid;
}

/* Table 1 and Table 2 on the Day screen: managers and floor managers */
function canAssignDay_(name) {
  return isGridEditor_(name) || isFloorManager_(name);
}

/* the role an account has right now: manager, floor or user */
function roleOf_(name) {
  if (isGridEditor_(name)) return 'manager';
  if (isFloorManager_(name)) return 'floor';
  return 'user';
}

/* the managers screen: every account with its role */
function staffAdd_(p, who) {
  if (!isVenueAdmin_()) return { ok: false, error: 'only the venue admin can add an account' };
  var name = clean_(p.name);
  var pass = String(p.pass === null || p.pass === undefined ? '' : p.pass);
  if (!name) return { ok: false, error: 'type the name' };
  if (name.indexOf(',') >= 0) return { ok: false, error: 'the name cannot have a comma in it' };
  if (name.length > 40) return { ok: false, error: 'that name is too long' };
  if (pass.length < 6) return { ok: false, error: 'the password is shorter than 6' };
  var rows = accounts_(), i;
  for (i = 0; i < rows.length; i++) {
    if (rows[i].name.toLowerCase() === name.toLowerCase()) return { ok: false, error: 'there is already an account called ' + name };
  }
  var props = PropertiesService.getScriptProperties();
  var salt = Utilities.getUuid();
  /* the password itself is never stored: the salt and the fingerprint are */
  props.setProperty(saltKey_(name), salt);
  props.setProperty(acctKey_(name), fp_(salt, secret_(pass)));
  var sub = inheritSub_(name);
  return { ok: true, name: name, venue: CUR.venue, sub: sub };
}

/* one time only, the first request after this version is deployed: every account that
   already exists gets the venue's staff date, or a far date when the venue has none.
   Accounts added later start with nothing, so training stays off until a manager sets it.
   A date a manager has already typed is never overwritten. */
/* one time: any venue code still sitting in the sheet moves into the script
   properties and the cell is emptied, so the shared workbook stops holding them */
function migrateCodes_() {
  var props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('vcode_migrated') || '') === '1') return;
  var sh = venuesTab_();
  var last = sh.getLastRow();
  if (last >= 2) {
    var vals = sh.getRange(2, 1, last - 1, VENUE_COLS.length).getValues();
    for (var i = 0; i < vals.length; i++) {
      var id = String(vals[i][0] || '').trim();
      if (!id) continue;
      var ac = String(vals[i][2] || '').trim(), sc = String(vals[i][4] || '').trim();
      if (ac && !vcodeGet_(id, 'admin')) vcodeSet_(id, 'admin', ac);
      if (sc && !vcodeGet_(id, 'staff')) vcodeSet_(id, 'staff', sc);
      if (ac || sc) {
        sh.getRange(2 + i, 3, 1, 1).setValue('');
        sh.getRange(2 + i, 5, 1, 1).setValue('');
      }
    }
    sh.getRange(1, 3, 1, 1).setValue('admin code: in script properties');
    sh.getRange(1, 5, 1, 1).setValue('staff code: in script properties');
  }
  props.setProperty('vcode_migrated', '1');
}

function migrateSubs_() {
  var props = PropertiesService.getScriptProperties();
  if (String(props.getProperty('sub_migrated') || '') === '1') return;
  var list = venues_(), i, j;
  for (i = 0; i < list.length; i++) {
    var v = list[i];
    var until = String(v.staff_until || v.admin_until || '') || '2027-12-31';
    if (!/^\d{4}-\d{2}-\d{2}$/.test(until)) until = '2027-12-31';
    var held = CUR;
    CUR = { name: '', venue: v.venue, role: '', until: '', workbookId: v.workbook_id || '' };
    try {
      var rows = accounts_();
      for (j = 0; j < rows.length; j++) {
        if (!props.getProperty(subKey_(rows[j].name))) props.setProperty(subKey_(rows[j].name), until);
      }
    } catch (e0) {}
    CUR = held;
  }
  props.setProperty('sub_migrated', '1');
}

/* run me from the editor: writes every script property to a JSON file in Drive and
   logs only the file name, the id and how many keys it holds - never a value */
function exportProps() {
  var props = PropertiesService.getScriptProperties();
  var keys = props.getKeys(), all = {}, i;
  for (i = 0; i < keys.length; i++) all[keys[i]] = props.getProperty(keys[i]);
  var stamp = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd-HHmm');
  var name = 'roster-props-' + stamp + '.json';
  var file = DriveApp.createFile(name, JSON.stringify(all, null, 1), 'application/json');
  Logger.log('backup saved: ' + name + ' | id ' + file.getId() + ' | ' + keys.length + ' keys');
  return file.getId();
}

/* run me from the editor with the id exportProps printed: puts every property back */
function importProps(fileId) {
  var id = String(fileId || '').trim();
  if (!id) { Logger.log('importProps needs the file id that exportProps printed'); return; }
  var text = DriveApp.getFileById(id).getBlob().getDataAsString();
  var all = JSON.parse(text), props = PropertiesService.getScriptProperties(), n = 0, k;
  for (k in all) {
    if (!all.hasOwnProperty(k)) continue;
    props.setProperty(k, String(all[k]));
    n++;
  }
  try { CacheService.getScriptCache().remove('venues_json'); } catch (e0) {}
  Logger.log('restored ' + n + ' keys from ' + id);
}

/* run me from the editor once a week, or after any release: one line in the log */
function backupReminder() {
  var last = '';
  try { last = String(PropertiesService.getScriptProperties().getProperty('last_backup') || ''); } catch (e0) {}
  if (!last) { Logger.log('no backup has been taken yet - run exportProps()'); return; }
  Logger.log('last backup: ' + last);
}

/* run me from the editor to open a new venue:
   newVenue('v2', 'Acme', 'ADMCODE2', 'STAFFCODE2', '2027-12-31', 'firstpass123')
   It adds (or updates) the row in the Venues sheet, makes the venue's first manager
   account, and gives that manager a training date. The password is only ever a
   parameter: it is stored as a salt and a fingerprint and never logged. */
function newVenue(venueId, name, adminCode, staffCode, untilDate, password, workbookId) {
  var id = String(venueId || '').trim();
  var nm = String(name || '').trim();
  var ac = String(adminCode || '').trim().toUpperCase();
  var sc = String(staffCode || '').trim().toUpperCase();
  var un = String(untilDate || '').trim();
  var pw = String(password || '');
  if (!id || !/^[\w-]{1,24}$/.test(id)) { Logger.log('newVenue: give a venue id like v2'); return; }
  if (!ac) { Logger.log('newVenue: the admin code is required'); return; }
  if (String(adminCode).toUpperCase() === String(staffCode).toUpperCase()) { Logger.log('newVenue: the two codes must differ'); return; }
  var sh = venuesTab_();
  var last = sh.getLastRow();
  var rows = last >= 2 ? sh.getRange(2, 1, last - 1, VENUE_COLS.length).getValues() : [];
  var at = -1, i;
  for (i = 0; i < rows.length; i++) if (String(rows[i][0] || '').trim().toLowerCase() === id.toLowerCase()) { at = i + 2; break; }
  /* every venue gets its own workbook: the one passed in, or a fresh one */
  var wid = String(workbookId || '').trim();
  if (!wid) {
    var existing = venueById_(id);
    wid = existing && existing.workbook_id ? existing.workbook_id : '';
  }
  if (!wid) {
    try {
      /* owned by whoever runs this, not shared: the app reads it with the script's
         own authority, so no one else needs access unless the admin wants to look */
      wid = SpreadsheetApp.create('Roster - ' + (nm || id) + ' (' + id + ')').getId();
    }
    catch (eW) { Logger.log('newVenue: could not create a workbook: ' + String(eW && eW.message || eW)); return; }
  }
  /* the codes never go in the sheet: they live in the script properties */
  var row = [id, nm || id, '', dateStr_(un), '', dateStr_(un), wid, 'yes'];
  if (at > 0) sh.getRange(at, 1, 1, VENUE_COLS.length).setValues([row]);
  else sh.getRange(2 + rows.length, 1, 1, VENUE_COLS.length).setValues([row]);
  vcodeSet_(id, 'admin', ac);
  Logger.log('newVenue: workbook ' + wid + ' - https://docs.google.com/spreadsheets/d/' + wid + '/edit');
  if (sc) vcodeSet_(id, 'staff', sc);
  try { CacheService.getScriptCache().remove('venues_json'); } catch (e0) {}
  var out = ['venue ' + id + (at > 0 ? ' updated' : ' created'), 'admin code ' + ac + (sc ? ', staff code ' + sc : '')];
  if (nm) {
    if (!pw) { Logger.log(out.concat(['no account made: pass a password as the last argument']).join(' | ')); return; }
    var held = CUR;
    /* the editor runs as the venue's admin while it makes its first account */
    CUR = { name: nm, venue: id, role: 'admin', until: '', workbookId: wid };
    var made = staffAdd_({ name: nm, pass: pw }, nm);
    if (made && made.ok) {
      var props = PropertiesService.getScriptProperties();
      props.setProperty(subKey_(nm), dateStr_(un) || '2027-12-31');
      out.push('manager account ' + nm + ' with training until ' + (dateStr_(un) || '2027-12-31'));
    } else {
      out.push('account not made: ' + String((made && made.error) || 'unknown'));
    }
    CUR = held;
  }
  Logger.log(out.join(' | '));
}

/* run me from the editor once: grantAll('v1', '2027-03-31') gives every account in
   that venue the same training date, so nobody is locked out by the upgrade */
function grantAll(venueId, until) {
  var v = String(venueId || 'v1');
  until = dateStr_(until);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(String(until || ''))) { Logger.log('grantAll needs a date like 2027-03-31'); return; }
  var held = CUR;
  CUR = { name: '', venue: v, role: '', until: '', workbookId: '' };
  var props = PropertiesService.getScriptProperties();
  var rows = accounts_(), i;
  for (i = 0; i < rows.length; i++) props.setProperty(subKey_(rows[i].name), String(until));
  Logger.log('Training until ' + until + ' for ' + rows.length + ' accounts in ' + v);
  CUR = held;
}

function subSet_(p, who) {
  if (!isVenueAdmin_()) return { ok: false, error: 'only the venue admin can change a subscription' };
  var nm = clean_(p.name);
  if (!nm) return { ok: false, error: 'name missing' };
  var rows = accounts_(), hit = null, i;
  for (i = 0; i < rows.length; i++) {
    if (rows[i].name.toLowerCase() === nm.toLowerCase()) { hit = rows[i]; break; }
  }
  if (!hit) return { ok: false, error: 'no such account in this venue' };
  var raw = String(p.until === null || p.until === undefined ? '' : p.until).trim();
  var props = PropertiesService.getScriptProperties();
  if (!raw) { props.deleteProperty(subKey_(hit.name)); return { ok: true, name: hit.name, sub: '', subOk: false }; }
  var until = dateStr_(p.until);
  if (!/^\d{4}-\d{2}-\d{2}$/.test(until)) return { ok: false, error: 'the date must look like 2027-12-31 or 31/12/2027' };
  props.setProperty(subKey_(hit.name), until);
  return { ok: true, name: hit.name, sub: until, subOk: subOk_(hit.name) };
}

function staffOff_(p, who) {
  if (!isVenueAdmin_()) return { ok: false, error: 'only the venue admin can stop an account' };
  var nm = clean_(p.name);
  if (!nm) return { ok: false, error: 'name missing' };
  var rows = accounts_(), hit = null;
  for (var i = 0; i < rows.length; i++) {
    if (rows[i].name.toLowerCase() === nm.toLowerCase()) { hit = rows[i]; break; }
  }
  if (!hit) return { ok: false, error: 'no such account in this venue' };
  if (String(hit.name).toLowerCase() === String(who || '').toLowerCase()) return { ok: false, error: 'you cannot stop your own account' };
  var props = PropertiesService.getScriptProperties();
  var off = String(p.off === undefined ? '1' : p.off) === '1';
  if (off) { props.setProperty(offKey_(hit.name), '1'); dropTokens_(hit.name); }
  else props.deleteProperty(offKey_(hit.name));
  return { ok: true, name: hit.name, off: off };
}

function team_(who) {
  if (!isGridEditor_(who)) return { ok: false, error: 'only the managers can see this' };
  var rows = accounts_(), out = [];
  /* everything the screen needs is read once, then each account is answered
     from these maps: asking the properties per account made this the slowest
     call in the app (627 ms for 301 accounts) */
  var props = PropertiesService.getScriptProperties();
  var ge = gridEditors_(), fm = floorManagers_(), ent = entMap_();
  var sheetList = sheetNames_(), sheetBy = {}, si;
  for (si = 0; si < sheetList.length; si++) sheetBy[String(sheetList[si]).toLowerCase()] = sheetList[si];
  var grid = gridAccount_();
  var i;
  for (i = 0; i < rows.length; i++) {
    var nm = rows[i].name, low = nm.toLowerCase();
    var r = ge.indexOf(low) >= 0 ? 'manager' : (fm.indexOf(low) >= 0 ? 'floor' : 'user');
    var link = clean_(String(props.getProperty(LINK_PREFIX + nm) || ''));
    var person = '';
    if (link) person = sheetBy[link.toLowerCase()] || link;
    else person = sheetBy[low] || '';
    var days = LEAVE_ENT_DEFAULT, k;
    for (k in ent) {
      if (!ent.hasOwnProperty(k)) continue;
      if (String(k).toLowerCase() !== low) continue;
      var n = parseInt(ent[k], 10);
      if (isFinite(n) && n >= 0 && n <= 366) days = n;
      break;
    }
    out.push({
      name: nm, role: r, manager: r === 'manager', off: accountOff_(nm),
      /* the card that belongs to whoever is reading shows the date that really
         applies to them, so it is never blank on their own card */
      sub: (String(nm).toLowerCase() === String(who).toLowerCase()
        ? (subReadLoose_(nm) || dateStr_((venueById_(CUR.venue) || {}).admin_until || '') || '')
        : subRead_(nm)),
      days: days, emp: String(props.getProperty(EMP_PREFIX + nm) || ''),
      link: link, person: person || nm,
      gridAcct: r === 'manager' && nm === grid
    });
  }
  return { ok: true, me: who, people: out, year: thisYear_(), gridAccount: gridAccount_(),
    sheetNames: sheetNames_() };
}

/* pick the one account that changes the month grid. Managers only. */
function setGridAcct_(p, who) {
  if (!isGridEditor_(who)) return { ok: false, error: 'only a manager can change this' };
  var want = clean_(p.name);
  var real = realName_(want);
  if (!real) return { ok: false, error: 'there is no account called ' + (want || '(none)') };
  if (!isGridEditor_(real)) return { ok: false, error: 'make ' + real + ' a manager first' };
  PropertiesService.getScriptProperties().setProperty(GRID_ACCOUNT_KEY, real);
  return { ok: true, grid: real, owner: gridAccount_(), edit: canEditGrid_(who) };
}

/* set one account's role. grid_editors holds the managers, floor_managers the floor. */
function setRole_(p, who) {
  if (!isVenueAdmin_()) return { ok: false, error: 'only the venue admin can change a role' };
  var want = clean_(p.name);
  var wantRole = clean_(p.role).toLowerCase();
  if (wantRole === 'floor manager' || wantRole === 'floor_manager') wantRole = 'floor';
  if (wantRole !== 'manager' && wantRole !== 'floor' && wantRole !== 'user') {
    return { ok: false, error: 'pick manager, floor or user' };
  }
  if (!want) return { ok: false, error: 'pick an account' };
  var rows = accounts_(), real = '', i, j;
  for (i = 0; i < rows.length; i++) {
    if (rows[i].name.toLowerCase() === want.toLowerCase()) { real = rows[i].name; break; }
  }
  if (!real) return { ok: false, error: 'there is no account called ' + want };
  var mlow = gridEditors_(), flow = floorManagers_(), mgrs = [], flr = [];
  for (j = 0; j < rows.length; j++) {
    var nm = rows[j].name, low = nm.toLowerCase();
    if (mlow.indexOf(low) >= 0) mgrs.push(nm);
    else if (flow.indexOf(low) >= 0) flr.push(nm);
  }
  var wasManager = mgrs.indexOf(real) >= 0;
  if (wantRole !== 'manager' && wasManager && mgrs.length <= 1) {
    return { ok: false, error: 'there has to be at least one manager' };
  }
  mgrs = mgrs.filter(function (n) { return n !== real; });
  flr = flr.filter(function (n) { return n !== real; });
  if (wantRole === 'manager') mgrs.push(real);
  if (wantRole === 'floor') flr.push(real);
  var props = PropertiesService.getScriptProperties();
  props.setProperty(gKey_(GRID_EDITORS_KEY), mgrs.join(', '));
  props.setProperty(gKey_(FLOOR_KEY), flr.join(', '));
  /* the grid account has to stay a manager: if it was just demoted, the first
     remaining manager takes the grid over */
  var held = clean_(String(props.getProperty(GRID_ACCOUNT_KEY) || ''));
  var keeps = false;
  for (j = 0; j < mgrs.length; j++) if (mgrs[j].toLowerCase() === held.toLowerCase()) keeps = true;
  if (!keeps) props.setProperty(GRID_ACCOUNT_KEY, mgrs.length ? mgrs[0] : '');
  return {
    ok: true,
    name: real,
    role: wantRole,
    managers: mgrs,
    floor: flr,
    gridAccount: gridAccount_(),
    grid: isGridEditor_(who),
    myFloor: isFloorManager_(who)
  };
}

/* the old two way switch still works: on means manager, off means user */
function manager_(p, who) {
  var on = String(p.on) === '1' || String(p.on) === 'true';
  return setRole_({ name: p.name, role: on ? 'manager' : 'user' }, who);
}


/* the code the grid may write: 1-4 letters or digits, or empty to clear the cell */
function code_(v) {
  var s = clean_(v);
  if (!s) return '';
  if (!/^[A-Za-z0-9]{1,4}$/.test(s)) return null;
  return s;
}

/* which block a row sits in, by the nearest "Supervisors" / "Dealers" label above it */
function blockAt_(grid, row) {
  for (var i = row; i >= 0; i--) {
    var a = clean_(grid[i] && grid[i][0]).toLowerCase();
    if (a === 'supervisor' || a === 'supervisors') return 'Supervisor';
    if (a === 'dealer' || a === 'dealers') return 'Dealer';
  }
  return '';
}

function nameRows_(grid, name, role) {
  var low = String(name).toLowerCase(), out = [];
  for (var r = 0; r < grid.length; r++) {
    var a = clean_(grid[r] && grid[r][0]);
    if (!a || a.toLowerCase() !== low) continue;
    var blk = blockAt_(grid, r);
    if (role && blk && blk !== role) continue;
    out.push(r);
  }
  return out;
}

/* the row holding the day numbers: the nearest one at or above the person's row */
function dayRowFor_(grid, row) {
  var best = null;
  for (var r = 0; r < grid.length; r++) {
    var line = grid[r] || [], cols = {}, n = 0;
    for (var c = 1; c < line.length; c++) {
      var v = line[c];
      var num = (typeof v === 'number') ? v : (/^\d{1,2}$/.test(clean_(v)) ? parseInt(clean_(v), 10) : NaN);
      if (num >= 1 && num <= 31 && Math.floor(num) === num) {
        if (!cols[num]) cols[num] = c;
        n++;
      }
    }
    if (n < 20) continue;
    var hit = { row: r, cols: cols };
    if (r <= row) best = hit;
    else if (!best) return hit;
  }
  return best;
}

/* append one line to the Edits tab, making it when it is missing */
function edits_(who, month, name, day, oldCode, newCode, stamp) {
  var ss = ss_();
  var sh = ss.getSheetByName(EDITS_TAB);
  if (!sh) {
    sh = ss.insertSheet(EDITS_TAB);
    sh.getRange(1, 1, 1, EDITS_HEAD.length).setValues([EDITS_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
    sh.setColumnWidth(1, 150);
    sh.setColumnWidth(3, 110);
    sh.setColumnWidth(4, 150);
  }
  sh.appendRow([stamp, who, month, name, day, oldCode, newCode]);
}

/* write one code into one person's cell in a month tab and note it in Edits.
   Shared by the month grid and by an accepted leave request. */
function putCell_(month, name, day, code, role, by) {
  if (!month) return { ok: false, error: 'bad month' };
  if (!name) return { ok: false, error: 'bad name' };
  if (!(day >= 1 && day <= 31)) return { ok: false, error: 'bad day' };
  var sh = ss_().getSheetByName(month);
  if (!sh) return { ok: false, error: 'no tab called ' + month };
  var grid = sh.getDataRange().getValues();
  var hits = nameRows_(grid, name, role);
  if (!hits.length) return { ok: false, error: 'no row for ' + name + ' in ' + month };
  if (hits.length > 1) return { ok: false, error: name + ' has more than one row in ' + month + ', so nothing was written' };
  var row = hits[0];
  var dayRow = dayRowFor_(grid, row);
  if (!dayRow) return { ok: false, error: 'could not find the day numbers in ' + month };
  var col = dayRow.cols[day];
  if (col === undefined || col === null) return { ok: false, error: 'no column for day ' + day + ' in ' + month };
  var target = sh.getRange(row + 1, col + 1);
  var old = clean_(target.getValue());
  target.setNumberFormat('@').setValue(code);
  var now = new Date();
  var stamp = Utilities.formatDate(now, TZ_, 'yyyy-MM-dd HH:mm:ss');
  var hhmm = Utilities.formatDate(now, TZ_, 'HH:mm');
  edits_(by, month, name, day, old, code, stamp);
  return { ok: true, month: month, name: name, day: day, old: old, code: code, by: by, at: hhmm, stamp: stamp };
}

/* the month grid: the one grid account only */
function cell_(p, who) {
  if (!canEditGrid_(who)) return { ok: false, error: 'this account cannot edit the grid' };
  var code = code_(p.code);
  if (code === null) return { ok: false, error: 'bad code' };
  var res = putCell_(clean_(p.month), clean_(p.name), parseInt(clean_(p.day), 10), code, role_(p.role), who);
  if (!res.ok) return res;
  res.grid = true;
  return res;
}

/* ---------- importing a month schedule from a file ----------
   The bytes arrive by POST because a workbook is far too big for a query string.
   They are read here and kept under a job id only long enough to be previewed and
   then written: nothing of the file is stored anywhere. */
var IMP_PREFIX = 'imp_';
var IMP_MAX_BYTES = 400000;
var IMP_MINUTES = 30;
var IMP_DAYS_MAX = 31;

function impKey_(job) { return IMP_PREFIX + String(job || '').replace(/[^\w]/g, ''); }

function importFile_(p) {
  var who = who_(p.token);
  if (!who) return { ok: false, error: 'signed out' };
  /* the whole import is the venue admin's: nobody else may even read a file into it */
  if (!isVenueAdmin_()) return { ok: false, error: 'only the venue admin can import a schedule', code: 'only_admin' };
  var job = String(p.job || '').replace(/[^\w]/g, '');
  if (job.length < 8) return { ok: false, error: 'bad import id' };
  var raw = String(p.file || '');
  var cut = raw.indexOf('base64,');
  if (cut >= 0) raw = raw.slice(cut + 7);
  raw = raw.replace(/[^A-Za-z0-9+\/=]/g, '');
  if (!raw) return { ok: false, error: 'the file is empty', code: 'empty' };
  var bytes = Utilities.base64Decode(raw);
  if (bytes.length > IMP_MAX_BYTES) return { ok: false, error: 'the file is too big', code: 'too_big' };
  var name = String(p.name || 'file');
  var out;
  try {
    out = importRead_(name, bytes);
  } catch (e) {
    out = { ok: false, error: 'could not read the file', code: 'not_read' };
    Logger.log('import: ' + String((e && e.message) || e));
  }
  out.by = who;
  out.at = new Date().getTime();
  out.name = name;
  var props = PropertiesService.getScriptProperties();
  props.setProperty(impKey_(job), JSON.stringify(out));
  sweepImports_(props);
  return { ok: true, job: job };
}

/* the old jobs are dropped: a preview is only useful for a few minutes */
function sweepImports_(props) {
  var keys = props.getKeys(), now = new Date().getTime(), i;
  for (i = 0; i < keys.length; i++) {
    if (String(keys[i]).indexOf(IMP_PREFIX) !== 0) continue;
    var rec;
    try { rec = JSON.parse(String(props.getProperty(keys[i]) || '{}')); } catch (e) { rec = null; }
    if (!rec || !rec.at || (now - rec.at) > IMP_MINUTES * 60000) props.deleteProperty(keys[i]);
  }
}

function xmlText_(el) {
  var out = '', kids = el.getAllContent(), i;
  for (i = 0; i < kids.length; i++) {
    if (kids[i].getType && kids[i].getType() === XmlService.ContentTypes.TEXT) out += kids[i].getValue();
    else if (kids[i].getChildren) out += xmlText_(kids[i]);
  }
  return out;
}

function colOfRef_(ref) {
  var m = String(ref || '').match(/^([A-Z]+)/);
  if (!m) return 0;
  var n = 0, i;
  for (i = 0; i < m[1].length; i++) n = n * 26 + (m[1].charCodeAt(i) - 64);
  return n - 1;
}

/* an xlsx is a zip of xml: unzip it here and read the first sheet */
function xlsxGrid_(bytes) {
  var files = Utilities.unzip(Utilities.newBlob(bytes, 'application/zip', 'book.xlsx'));
  var byName = {}, i;
  for (i = 0; i < files.length; i++) byName[files[i].getName()] = files[i];
  var shared = [];
  if (byName['xl/sharedStrings.xml']) {
    var sdoc = XmlService.parse(byName['xl/sharedStrings.xml'].getDataAsString());
    var sis = sdoc.getRootElement().getChildren('si');
    for (i = 0; i < sis.length; i++) shared.push(xmlText_(sis[i]));
  }
  var sheet = byName['xl/worksheets/sheet1.xml'];
  if (!sheet) {
    for (var k in byName) if (byName.hasOwnProperty(k) && k.indexOf('xl/worksheets/') === 0) { sheet = byName[k]; break; }
  }
  if (!sheet) throw new Error('no sheet in the workbook');
  var doc = XmlService.parse(sheet.getDataAsString());
  var data = doc.getRootElement().getChild('sheetData');
  if (!data) return [];
  var rowsEl = data.getChildren('row'), out = [], r, c;
  for (r = 0; r < rowsEl.length; r++) {
    var cells = rowsEl[r].getChildren('c'), line = [];
    for (c = 0; c < cells.length; c++) {
      var cell = cells[c], at = colOfRef_(cell.getAttribute('r') ? cell.getAttribute('r').getValue() : '');
      var type = cell.getAttribute('t') ? cell.getAttribute('t').getValue() : '';
      var val = '', v = cell.getChild('v');
      if (type === 's') {
        var idx = v ? parseInt(v.getText(), 10) : -1;
        val = (idx >= 0 && shared[idx] !== undefined) ? shared[idx] : '';
      } else if (type === 'inlineStr') {
        val = xmlText_(cell);
      } else if (v) {
        val = v.getText();
      }
      line[at] = String(val === null || val === undefined ? '' : val);
    }
    out.push(line);
  }
  return out;
}

/* a csv read into the same shape: comma or semicolon, quotes respected */
function csvGrid_(text) {
  var t = String(text || '').replace(/^\uFEFF/, '').replace(/\r\n/g, '\n').replace(/\r/g, '\n');
  var sep = ',';
  var head = t.split('\n')[0] || '';
  if ((head.split(';').length - 1) > (head.split(',').length - 1)) sep = ';';
  var rows = [], row = [], cell = '', quote = false, i, ch;
  for (i = 0; i < t.length; i++) {
    ch = t.charAt(i);
    if (quote) {
      if (ch === '"') {
        if (t.charAt(i + 1) === '"') { cell += '"'; i++; } else quote = false;
      } else cell += ch;
      continue;
    }
    if (ch === '"') { quote = true; continue; }
    if (ch === sep) { row.push(cell); cell = ''; continue; }
    if (ch === '\n') { row.push(cell); rows.push(row); row = []; cell = ''; continue; }
    cell += ch;
  }
  row.push(cell);
  rows.push(row);
  return rows;
}

/* the file, read into: a month name, the people and their day codes */
function importRead_(name, bytes) {
  var low = String(name || '').toLowerCase();
  var grid;
  if (/\.xlsx$/.test(low)) {
    grid = xlsxGrid_(bytes);
  } else if (/\.(csv|txt)$/.test(low)) {
    grid = csvGrid_(Utilities.newBlob(bytes).getDataAsString());
  } else {
    return { ok: false, error: 'the file must be an Excel workbook (.xlsx) or a .csv', code: 'file_type' };
  }
  return importGrid_(grid);
}

/* which row carries the day numbers, which column carries the names */
function importGrid_(grid) {
  if (!grid || !grid.length) return { ok: false, error: 'the file is empty', code: 'empty' };
  var best = null, bestN = 0, r, c;
  for (r = 0; r < grid.length; r++) {
    var line = grid[r] || [], cols = {}, n = 0;
    for (c = 0; c < line.length; c++) {
      var num = importDay_(line[c]);
      if (num) { if (!cols[num]) cols[num] = c; n++; }
    }
    if (n > bestN) { bestN = n; best = { row: r, cols: cols }; }
  }
  if (!best || bestN < 8) return { ok: false, error: 'no row of day numbers was found: the first row of the table must carry the days', code: 'no_days' };
  var days = [];
  for (var d in best.cols) if (best.cols.hasOwnProperty(d)) days.push(parseInt(d, 10));
  days.sort(function (a, b) { return a - b; });
  var people = [], bad = [], seen = {};
  for (r = best.row + 1; r < grid.length; r++) {
    var row = grid[r] || [], nm = '', i;
    for (i = 0; i < Math.min(row.length, 3); i++) {
      var cellTxt = clean_(row[i]);
      if (cellTxt && !importDay_(cellTxt)) { nm = cellTxt; break; }
    }
    if (!nm) continue;
    if (importSection_(nm)) continue;
    var low = nm.toLowerCase();
    if (seen[low]) { bad.push({ name: nm, why: 'this name is in the file more than once' }); continue; }
    seen[low] = 1;
    var codes = {}, badCells = [];
    for (i = 0; i < days.length; i++) {
      var day = days[i], col = best.cols[day];
      var raw = clean_(row[col]);
      if (!raw) continue;
      var code = code_(raw);
      if (code === null) badCells.push(day + ': ' + raw);
      else codes[day] = code;
    }
    if (!Object.keys(codes).length) {
      bad.push({ name: nm, why: badCells.length ? 'no code in this row could be read' : 'this row has no codes' });
      continue;
    }
    if (badCells.length) bad.push({ name: nm, why: 'these cells are not shift codes: ' + badCells.slice(0, 6).join(', ') });
    people.push({ name: nm, codes: codes, n: Object.keys(codes).length });
  }
  if (!people.length) return { ok: false, error: 'no employee row could be read from the file', code: 'no_people' };
  return {
    ok: true, days: days, first: days[0], last: days[days.length - 1],
    people: people, bad: bad, count: people.length, cells: people.reduce(function (n, p) { return n + p.n; }, 0)
  };
}

/* a day number out of a cell: 7 or "7" or a real date */
function importDay_(v) {
  if (v === null || v === undefined || v === '') return 0;
  if (Object.prototype.toString.call(v) === '[object Date]') {
    var dd = v.getDate();
    return (dd >= 1 && dd <= 31) ? dd : 0;
  }
  var t = clean_(v);
  if (/^\d{1,2}$/.test(t)) {
    var n = parseInt(t, 10);
    return (n >= 1 && n <= IMP_DAYS_MAX) ? n : 0;
  }
  /* an Excel date cell arrives as a serial number: 1899-12-30 is day zero */
  if (/^\d{5}(\.\d+)?$/.test(t)) {
    var serial = Math.floor(parseFloat(t));
    if (serial > 20000 && serial < 80000) {
      var when = new Date(Date.UTC(1899, 11, 30) + serial * 86400000);
      return when.getUTCDate();
    }
  }
  var m = t.match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (m) return parseInt(m[3], 10);
  m = t.match(/^(\d{1,2})[\/.\-](\d{1,2})[\/.\-](\d{4})$/);
  if (m) return parseInt(m[1], 10);
  return 0;
}

function importSection_(nm) {
  var low = String(nm || '').toLowerCase();
  return low === 'supervisor' || low === 'supervisors' || low === 'dealer' || low === 'dealers'
    || low === 'name' || low === 'names' || low === 'employee' || low === 'employees';
}

/* what the admin is shown before anything is written */
function importPreview_(job, who) {
  if (!isVenueAdmin_()) return { ok: false, error: 'only the venue admin can import a schedule', code: 'only_admin' };
  var raw = '';
  try { raw = String(PropertiesService.getScriptProperties().getProperty(impKey_(job)) || ''); } catch (e0) {}
  if (!raw) return { ok: false, error: 'the file was not read: try it again', code: 'not_read' };
  var rec;
  try { rec = JSON.parse(raw); } catch (e1) { return { ok: false, error: 'the file was not read: try it again', code: 'not_read' }; }
  if (String(rec.by || '').toLowerCase() !== String(who || '').toLowerCase()) return { ok: false, error: 'that file belongs to another account', code: 'other_account' };
  if (!rec.ok) return { ok: false, error: rec.error || 'the file could not be read', code: rec.code || 'not_read' };
  return {
    ok: true, name: rec.name, days: rec.days, first: rec.first, last: rec.last,
    count: rec.count, cells: rec.cells, bad: rec.bad,
    people: rec.people.map(function (p) { return { name: p.name, n: p.n }; })
  };
}

/* the month tab as it is now: which of the file's names it knows, and whether it
   already holds codes, so the page can say so before anything is written */
function importTarget_(job, month, who) {
  var pre = importPreview_(job, who);
  if (!pre.ok) return pre;
  var sh = ss_().getSheetByName(String(month || ''));
  if (!sh) return { ok: false, error: 'no tab called ' + month, code: 'no_tab' };
  var grid = sh.getDataRange().getValues();
  var dayRow = dayRowFor_(grid, 0);
  var known = [], missing = [], filled = 0, r, c;
  for (var i = 0; i < pre.people.length; i++) {
    var nm = pre.people[i].name;
    if (nameRows_(grid, nm, '').length) known.push(nm); else missing.push(nm);
  }
  if (dayRow) {
    for (r = 0; r < grid.length; r++) {
      for (var d in dayRow.cols) {
        if (!dayRow.cols.hasOwnProperty(d)) continue;
        if (clean_(grid[r][dayRow.cols[d]])) filled++;
      }
    }
  }
  pre.month = month;
  pre.known = known;
  pre.missing = missing;
  pre.filled = filled;
  return pre;
}

/* append many edit lines in one write */
function editsMany_(who, month, entries, stamp) {
  if (!entries || !entries.length) return;
  var sh = ss_().getSheetByName(EDITS_TAB);
  if (!sh) {
    sh = ss_().insertSheet(EDITS_TAB);
    sh.getRange(1, 1, 1, EDITS_HEAD.length).setValues([EDITS_HEAD]).setFontWeight('bold');
    sh.setFrozenRows(1);
    sh.getRange(1, 1, sh.getMaxRows(), 1).setNumberFormat('@');
  }
  var rows = [], i;
  for (i = 0; i < entries.length; i++) {
    var e = entries[i];
    rows.push([stamp, who, month, e.name, e.day, e.old, e.code]);
  }
  sh.getRange(sh.getLastRow() + 1, 1, rows.length, EDITS_HEAD.length).setValues(rows);
}

/* write the file into the month tab. Nothing is touched unless the admin asked
   for the write, and a month that already holds codes needs overwrite=1. */
function importWrite_(p, who) {
  if (!isVenueAdmin_()) return { ok: false, error: 'only the venue admin can import a schedule', code: 'only_admin' };
  var job = String(clean_(p.job) || '');
  var month = String(clean_(p.month) || '');
  var overwrite = String(clean_(p.overwrite) || '') === '1';
  var pre = importTarget_(job, month, who);
  if (!pre.ok) return pre;
  if (pre.filled > 0 && !overwrite) {
    return { ok: false, error: 'that month already has codes in it: say yes to overwrite them', code: 'has_data' };
  }
  var rec;
  try { rec = JSON.parse(String(PropertiesService.getScriptProperties().getProperty(impKey_(job)) || '{}')); } catch (e0) { rec = null; }
  if (!rec || !rec.ok) return { ok: false, error: 'the file was not read: try it again', code: 'not_read' };
  var sh = ss_().getSheetByName(month);
  var grid = sh.getDataRange().getValues();
  var dayRow = dayRowFor_(grid, 0);
  if (!dayRow) return { ok: false, error: 'could not find the day numbers in ' + month, code: 'no_days' };
  var cols = Object.keys(dayRow.cols).map(function (k) { return dayRow.cols[k]; });
  var minCol = Math.min.apply(null, cols), maxCol = Math.max.apply(null, cols);
  var stamp = Utilities.formatDate(new Date(), TZ_, 'yyyy-MM-dd HH:mm:ss');
  var edits = [], skipped = [], i, j;
  for (i = 0; i < rec.people.length; i++) {
    var person = rec.people[i];
    var hits = nameRows_(grid, person.name, '');
    if (hits.length !== 1) {
      skipped.push({ name: person.name, why: hits.length ? 'this name has more than one row in ' + month : 'no row for this name in ' + month });
      continue;
    }
    var rowAt = hits[0];
    var line = [], c;
    for (c = minCol; c <= maxCol; c++) line.push(grid[rowAt][c] === undefined ? '' : grid[rowAt][c]);
    var changed = false;
    for (var day in person.codes) {
      if (!person.codes.hasOwnProperty(day)) continue;
      var col = dayRow.cols[day];
      if (col === undefined) { skipped.push({ name: person.name, why: 'no column for day ' + day }); continue; }
      var before = clean_(grid[rowAt][col]);
      if (before === person.codes[day]) continue;
      edits.push({ name: person.name, day: parseInt(day, 10), old: before, code: person.codes[day] });
      line[col - minCol] = person.codes[day];
      changed = true;
    }
    if (!changed) continue;
    var target = sh.getRange(rowAt + 1, minCol + 1, 1, maxCol - minCol + 1);
    target.setNumberFormat('@');
    target.setValues([line]);
  }
  /* the edits that belong to this run, not the running total */
  var mine = edits.slice(0);
  editsMany_(who, month, mine, stamp);
  return { ok: true, month: month, written: mine.length, people: rec.people.length, skipped: skipped, at: stamp };
}

/* ---------- the alerts feed ---------- */
/* A post is text, a voice note, or both. The sound is a private file in the
   owner's Drive: no sharing is ever set on it, and it is only handed out by the
   voice action to a reader who may see that post. The feed itself keeps just the
   file id and length, so the properties store stays small. */
var ALERT_SECS = 120;             /* longest clip the page records: two minutes */
var ALERT_AUDIO = 300000;         /* bytes of sound per clip; 2 min at 16 kbps fits easily */
var ALERT_MIMES = ['audio/webm', 'audio/ogg', 'audio/mp4', 'audio/mpeg', 'audio/aac', 'audio/3gpp'];
var AUDIO_FOLDER = 'Shift roster alerts (private)';
var UPLOAD_PREFIX = 'up_';
var UPLOAD_MINUTES = 30;

/* the page posts the clip here: a clip is far too big for a query string */
function doPost(e) {
  var p = (e && e.parameter) || {};
  var out;
  try {
    out = post_(p);
  } catch (err) {
    out = { ok: false, error: String((err && err.message) || err) };
  }
  return ContentService.createTextOutput(JSON.stringify(out))
    .setMimeType(ContentService.MimeType.JSON);
}

function post_(p) {
  if (String(p.action || '') === 'importfile') return importFile_(p);
  if (String(p.action || '') !== 'upload') return { ok: false, error: 'unknown action' };
  var who = who_(p.token);
  if (!who) return { ok: false, error: 'signed out' };
  if (!isGridEditor_(who)) return { ok: false, error: 'this account cannot post alerts' };
  var key = String(p.up || '').replace(/[^\w]/g, '');
  if (key.length < 8) return { ok: false, error: 'bad upload id' };
  var mime = String(p.mime || '').split(';')[0].toLowerCase();
  if (ALERT_MIMES.indexOf(mime) < 0) return { ok: false, error: 'that sound type is not supported' };
  var secs = Math.min(ALERT_SECS, Math.max(0, Math.round(Number(p.secs) || 0)));
  var raw = String(p.audio || '');
  var cut = raw.indexOf('base64,');
  if (cut >= 0) raw = raw.slice(cut + 7);
  raw = raw.replace(/[^A-Za-z0-9+\/=]/g, '');
  if (!raw) return { ok: false, error: 'the recording is empty' };
  var bytes = Utilities.base64Decode(raw);
  if (bytes.length > ALERT_AUDIO) return { ok: false, error: 'that clip is too long' };
  var file = audioFolder_().createFile(Utilities.newBlob(bytes, mime, 'alert-' + key + '.' + extFor_(mime)));
  var props = PropertiesService.getScriptProperties();
  props.setProperty(UPLOAD_PREFIX + key, JSON.stringify({
    id: file.getId(), mime: mime, secs: secs, by: who, at: new Date().getTime()
  }));
  sweepUploads_(props);
  return { ok: true, ready: true };
}

/* the private folder the clips live in. Nothing is ever shared from it. */
function audioFolder_() {
  var props = PropertiesService.getScriptProperties();
  var id = String(props.getProperty('alerts_audio_folder') || '');
  if (id) {
    try {
      return DriveApp.getFolderById(id);
    } catch (err) {
      /* the folder was deleted: make a fresh one */
    }
  }
  var folder = DriveApp.createFolder(AUDIO_FOLDER);
  props.setProperty('alerts_audio_folder', folder.getId());
  return folder;
}

function extFor_(mime) {
  if (mime === 'audio/ogg') return 'ogg';
  if (mime === 'audio/mp4') return 'm4a';
  if (mime === 'audio/mpeg') return 'mp3';
  if (mime === 'audio/aac') return 'aac';
  if (mime === 'audio/3gpp') return '3gp';
  return 'webm';
}

/* uploads that were never posted expire on their own */
function sweepUploads_(props) {
  var keys = props.getKeys(), now = new Date().getTime(), i;
  for (i = 0; i < keys.length; i++) {
    if (keys[i].indexOf(UPLOAD_PREFIX) !== 0) continue;
    var info = null;
    try {
      info = JSON.parse(String(props.getProperty(keys[i]) || ''));
    } catch (err) {
      info = null;
    }
    if (!info || !info.id || now - Number(info.at) > UPLOAD_MINUTES * 60000) {
      if (info && info.id) dropAudio_(info.id);
      props.deleteProperty(keys[i]);
    }
  }
}

/* a clip that is no longer attached to a post is deleted from Drive */
function dropAudio_(fileId) {
  try {
    DriveApp.getFileById(String(fileId)).setTrashed(true);
  } catch (err) {
    /* already gone */
  }
}

/* one time: the first build kept posts in an Alerts tab of the spreadsheet, which
   anyone holding the sheet link can read. Move those posts into the private store
   and delete the tab. Runs once, then never again. */
function moveAlertsTab_() {
  var props = PropertiesService.getScriptProperties();
  if (props.getProperty('alerts_moved') === '1') return;
  var ss = ss_();
  var sh = ss.getSheetByName(ALERTS_TAB);
  if (sh) {
    var last = sh.getLastRow();
    if (last >= 2) {
      var vals = sh.getRange(2, 1, last - 1, 3).getValues();
      var before = readFeed_(), feed = before.slice();
      for (var i = vals.length - 1; i >= 0; i--) {
        var text = alertText_(vals[i][2]);
        if (!text) continue;
        feed.push({
          id: 'm' + (i + 1),
          at: clean_(vals[i][0]),
          by: clean_(vals[i][1]) || 'Manager',
          to: 'all',
          text: text,
          audio: null
        });
      }
      saveFeed_(feed, before);
    }
    ss.deleteSheet(sh);
  }
  props.setProperty('alerts_moved', '1');
}

/* line breaks stay, runs of spaces do not */
function alertText_(v) {
  return String(v === null || v === undefined ? '' : v)
    .replace(/\r\n?/g, '\n')
    .replace(/[ \t]+/g, ' ')
    .replace(/\n{3,}/g, '\n\n')
    .replace(/^\s+/, '')
    .replace(/\s+$/, '');
}

/* one time, one shape: a short Cairo stamp whatever the stored value looks like */
function alertAt_(v) {
  if (v === null || v === undefined || v === '') return '';
  var s = String(v).replace(/\s+/g, ' ').replace(/^ | $/g, '');
  if (/^\d{4}-\d{2}-\d{2} \d{2}:\d{2}/.test(s)) return s.slice(0, 16);
  var d = null;
  if (v instanceof Date) d = v;
  else {
    var t = Date.parse(s);
    if (!isNaN(t)) d = new Date(t);
  }
  if (!d) return s;
  return Utilities.formatDate(d, TZ_, 'yyyy-MM-dd HH:mm');
}

/* the private feed, newest first */
function readFeed_() {
  var raw = String(PropertiesService.getScriptProperties().getProperty(ALERTS_KEY) || '');
  if (!raw) return [];
  var rows;
  try {
    rows = JSON.parse(raw);
  } catch (err) {
    return [];
  }
  if (!rows || !rows.length) return [];
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (!r) continue;
    var text = alertText_(r.text);
    var audio = null;
    if (r.audio && r.audio.id) {
      audio = { id: String(r.audio.id), mime: String(r.audio.mime || ''), secs: Number(r.audio.secs) || 0 };
    }
    if (!text && !audio) continue;
    out.push({
      id: String(r.id || ''),
      at: alertAt_(r.at),
      by: clean_(r.by) || 'Manager',
      to: (r.to && r.to !== 'all' && r.to.length) ? r.to : 'all',
      text: text,
      audio: audio
    });
  }
  return out;
}

/* bytes a stored value really takes: anything above plain ASCII counts double */
function feedBytes_(raw) {
  var n = raw.length, i;
  for (i = 0; i < raw.length; i++) {
    if (raw.charCodeAt(i) > 127) n += 2;
  }
  return n;
}

/* newest first, capped by count and by size so the store can never fill up */
function trimFeed_(list, cap) {
  var max = cap || ALERTS_KEEP;
  var out = list.slice(0, max);
  var raw = JSON.stringify(out);
  while (out.length > 1 && feedBytes_(raw) > ALERTS_CHARS) {
    out.pop();
    raw = JSON.stringify(out);
  }
  return out;
}

function saveFeed_(list, before) {
  var props = PropertiesService.getScriptProperties();
  var tries = [ALERTS_KEEP, 12, 4], i, saved = null;
  for (i = 0; i < tries.length; i++) {
    try {
      saved = trimFeed_(list, tries[i]);
      props.setProperty(ALERTS_KEY, JSON.stringify(saved));
      break;
    } catch (err) {
      saved = null;
    }
  }
  if (!saved) return false;
  sweepClips_(before || [], saved);
  return true;
}

/* clips whose post fell off the feed go too, so the folder cannot grow for ever */
function sweepClips_(before, after) {
  var keep = {}, i;
  for (i = 0; i < after.length; i++) if (after[i].audio) keep[after[i].audio.id] = 1;
  for (i = 0; i < before.length; i++) {
    var a = before[i].audio;
    if (a && a.id && !keep[a.id]) dropAudio_(a.id);
  }
}

/* an alert addressed to everyone, to this account, or written by this account */
function seenBy_(row, low) {
  var to = row.to;
  if (!to || to === 'all') return true;
  if (!low) return false;
  if (String(row.by || '').toLowerCase() === low) return true;
  for (var i = 0; i < to.length; i++) {
    if (String(to[i]).toLowerCase() === low) return true;
  }
  return false;
}

function findAlert_(id) {
  if (!id) return null;
  var feed = readFeed_();
  for (var i = 0; i < feed.length; i++) if (feed[i].id === id) return feed[i];
  return null;
}

/* the newest 100 posts this reader may see, newest first */
function listAlerts_(name) {
  var feed = readFeed_(), out = [], low = String(name || '').toLowerCase();
  for (var i = 0; i < feed.length && out.length < 100; i++) {
    var r = feed[i];
    if (!seenBy_(r, low)) continue;
    out.push({ id: r.id, at: r.at, by: r.by, to: r.to, text: r.text, audio: r.audio });
  }
  return out;
}

/* who a poster may pick from: only the managers get the list */
function feedPeople_(name) {
  if (!name || !isGridEditor_(name)) return [];
  var rows = accounts_(), out = [];
  for (var i = 0; i < rows.length; i++) out.push(rows[i].name);
  return out;
}

/* 'all', or the named accounts that really exist. null means a name we do not have. */
function audience_(v) {
  var raw = String(v === null || v === undefined ? '' : v);
  if (!raw || raw === 'all') return 'all';
  var want = raw.split(','), rows = accounts_(), out = [], i, j;
  for (i = 0; i < want.length; i++) {
    var name = clean_(want[i]).toLowerCase();
    if (!name) continue;
    for (j = 0; j < rows.length; j++) {
      if (rows[j].name.toLowerCase() === name) {
        if (out.indexOf(rows[j].name) < 0) out.push(rows[j].name);
        break;
      }
    }
    if (j >= rows.length) return null;
  }
  return out.length ? out : 'all';
}

/* the clip the page uploaded a moment ago; the post keeps only its file id */
function takeAudio_(token, who) {
  var key = String(token || '').replace(/[^\w]/g, '');
  if (!key) return { audio: null };
  var props = PropertiesService.getScriptProperties();
  var info = null;
  try {
    info = JSON.parse(String(props.getProperty(UPLOAD_PREFIX + key) || ''));
  } catch (err) {
    info = null;
  }
  if (!info || !info.id) return { error: 'the voice note did not arrive, try again' };
  if (String(info.by) !== String(who)) return { error: 'that voice note is not yours' };
  if (new Date().getTime() - Number(info.at) > UPLOAD_MINUTES * 60000) {
    dropAudio_(info.id);
    props.deleteProperty(UPLOAD_PREFIX + key);
    return { error: 'the voice note expired, record it again' };
  }
  props.deleteProperty(UPLOAD_PREFIX + key);
  return { audio: { id: String(info.id), mime: String(info.mime || ''), secs: Number(info.secs) || 0 } };
}

function alert_(p, who) {
  if (!isGridEditor_(who)) return { ok: false, error: 'this account cannot post alerts' };
  var text = alertText_(p.text);
  if (text.length > ALERT_MAX) text = text.slice(0, ALERT_MAX);
  var sound = takeAudio_(p.audio_token, who);
  if (sound.error) return { ok: false, error: sound.error };
  var audio = sound.audio;
  if (!text && !audio) return { ok: false, error: 'type the alert or record a voice note first' };
  var to = audience_(p.to);
  if (to === null) {
    if (audio) dropAudio_(audio.id);
    return { ok: false, error: 'that name is not an account any more, pick again' };
  }
  var now = new Date();
  var stamp = Utilities.formatDate(now, TZ_, 'yyyy-MM-dd HH:mm');
  var hhmm = Utilities.formatDate(now, TZ_, 'HH:mm');
  var row = {
    id: 'a' + now.getTime().toString(36) + Math.random().toString(36).slice(2, 6),
    at: stamp, by: who, to: to, text: text, audio: audio
  };
  var before = readFeed_();
  var feed = [row].concat(before);
  if (!saveFeed_(feed, before)) {
    if (audio) dropAudio_(audio.id);
    return { ok: false, error: 'the alerts store is full, try again' };
  }
  return { ok: true, id: row.id, at: hhmm, stamp: stamp, by: who, to: to, text: text, audio: audio };
}

/* a manager takes an alert down for good: it leaves the feed, so it is gone for
   every reader and never comes back on the next open */
function alertDel_(p, who) {
  if (!isGridEditor_(who)) return { ok: false, error: 'this account cannot delete alerts' };
  var id = clean_(p.id);
  if (!id) return { ok: false, error: 'bad alert' };
  var before = readFeed_(), out = [], hit = false, i;
  for (i = 0; i < before.length; i++) {
    if (String(before[i].id) === id) { hit = true; continue; }
    out.push(before[i]);
  }
  if (!hit) return { ok: true, removed: 0, left: before.length };
  if (!saveFeed_(out, before)) return { ok: false, error: 'the alerts store is full, try again' };
  return { ok: true, removed: 1, left: out.length };
}

/* ---------- leave requests ----------
   Any signed-in account asks for one or more days off. The request waits as
   pending in the script's own properties, never in the spreadsheet, and the
   scheduler answers it from the app: the oldest first, each requested day on
   its own, so some days can be accepted and the rest refused. Accepting writes
   the vacation code into that person's cell in the month tab; a day whose month
   tab does not exist yet is recorded as accepted and written as soon as that
   tab appears. The balance is the days a year a manager sets, minus the V days
   already in that year's month tabs and the accepted days that are not in a tab
   yet; a day in both counts once. */

function pad2_(n) {
  return (n < 10 ? '0' : '') + n;
}

function thisYear_() {
  return parseInt(Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy'), 10);
}

function todayKey_() {
  return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd');
}

/* the days a year belong to each account: one JSON property, name -> days */
function entMap_() {
  var raw = String(PropertiesService.getScriptProperties().getProperty(LEAVE_ENT_KEY) || '');
  if (!raw) return {};
  var o;
  try {
    o = JSON.parse(raw);
  } catch (err) {
    return {};
  }
  return (o && typeof o === 'object') ? o : {};
}

function leaveEnt_(name) {
  var map = entMap_(), low = String(name || '').toLowerCase(), k;
  for (k in map) {
    if (!map.hasOwnProperty(k)) continue;
    if (String(k).toLowerCase() !== low) continue;
    var n = parseInt(map[k], 10);
    if (isFinite(n) && n >= 0 && n <= 366) return n;
  }
  return LEAVE_ENT_DEFAULT;
}

function leaveEntSet_(name, days) {
  var map = entMap_(), k;
  for (k in map) {
    if (!map.hasOwnProperty(k)) continue;
    if (String(k).toLowerCase() === String(name).toLowerCase()) delete map[k];
  }
  map[name] = days;
  PropertiesService.getScriptProperties().setProperty(LEAVE_ENT_KEY, JSON.stringify(map));
}

/* 'yyyy-mm-dd' when that is a real day, otherwise '' */
function dayOk_(v) {
  var s = String(v === null || v === undefined ? '' : v).replace(/\s+/g, '');
  var m = s.match(/^(\d{4})-(\d{2})-(\d{2})$/);
  if (!m) return '';
  var y = parseInt(m[1], 10), mo = parseInt(m[2], 10), d = parseInt(m[3], 10);
  if (mo < 1 || mo > 12 || d < 1 || d > 31) return '';
  var t = new Date(y, mo - 1, d);
  if (t.getFullYear() !== y || t.getMonth() !== mo - 1 || t.getDate() !== d) return '';
  return s;
}

/* the days a request asks for, sorted and without repeats; null when one is not a date */
function leaveDays_(v) {
  var raw = String(v === null || v === undefined ? '' : v).split(',');
  var seen = {}, out = [], i;
  for (i = 0; i < raw.length; i++) {
    var s = String(raw[i]).replace(/\s+/g, '');
    if (!s) continue;
    var d = dayOk_(s);
    if (!d) return null;
    if (seen[d]) continue;
    seen[d] = 1;
    out.push(d);
  }
  out.sort();
  return out;
}

/* the answer given to each day: 'ok', 'no', or '' while it is still waiting */
function leaveDone_(v, days) {
  var out = {}, i, d;
  if (v && typeof v === 'object') {
    for (i = 0; i < days.length; i++) {
      d = days[i];
      if (v[d] === 'ok' || v[d] === 'no' || v[d] === 'cancel') out[d] = v[d];
    }
  }
  return out;
}

/* which accepted days are already written into a month tab */
function leaveWrote_(v, days) {
  var out = {}, i;
  if (v && typeof v === 'object') {
    for (i = 0; i < days.length; i++) if (v[days[i]] === '1') out[days[i]] = '1';
  }
  return out;
}

/* the one word that sums a request up: pending, approved, rejected or partly */
function leaveStatus_(days, done) {
  var ok = 0, no = 0, cx = 0, pend = 0, i;
  for (i = 0; i < days.length; i++) {
    if (done[days[i]] === 'ok') ok++;
    else if (done[days[i]] === 'no') no++;
    else if (done[days[i]] === 'cancel') cx++;
    else pend++;
  }
  /* a day still waiting keeps the request waiting, whatever happened to the others */
  if (pend) return (ok || no) ? 'partly' : 'pending';
  if (ok && !no && !cx) return 'approved';
  if (cx && !ok && !no) return 'cancelled';
  if (!ok && no && !cx) return 'rejected';
  return 'partly';
}

/* one request as a short array: a year of them has to fit in the properties,
   and the long form costs about three times the room */
function leavePack_(r) {
  var a = [
    String(r.id || ''), String(r.name || ''), String(r.person || ''),
    (r.days || []).join(','), String(r.note || ''), String(r.at || ''), Number(r.ts) || 0,
    JSON.stringify(r.done || {}), JSON.stringify(r.wrote || {}),
    String(r.filed || ''), String(r.by || ''), String(r.decided || '')
  ];
  while (a.length > 4 && (a[a.length - 1] === '' || a[a.length - 1] === 0 || a[a.length - 1] === '{}')) a.pop();
  return a;
}
function leaveUnpack_(a) {
  function obj(v) {
    try { return JSON.parse(String(v || '{}')) || {}; } catch (e) { return {}; }
  }
  return {
    id: String(a[0] || ''), name: String(a[1] || ''), person: String(a[2] || ''),
    days: String(a[3] || ''), note: String(a[4] || ''), at: String(a[5] || ''),
    ts: Number(a[6]) || 0, done: obj(a[7]), wrote: obj(a[8]),
    filed: String(a[9] || ''), by: String(a[10] || ''), decided: String(a[11] || '')
  };
}

function readLeave_() {
  var raw = readLeaveRaw_();
  if (!raw) return [];
  var rows;
  try {
    rows = JSON.parse(raw);
  } catch (err) {
    return [];
  }
  /* a request is either the short array (this build) or the long object */
  if (rows && rows.length && rows[0] && rows[0].constructor === Array) {
    var packed = rows;
    rows = [];
    for (var q = 0; q < packed.length; q++) rows.push(leaveUnpack_(packed[q]));
  }
  if (!rows || !rows.length) return [];
  var out = [];
  for (var i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (!r || !r.id) continue;
    var days = leaveDays_(r.days);
    if (!days || !days.length) continue;
    var done = leaveDone_(r.done, days);
    var wrote = leaveWrote_(r.wrote, days);
    /* a request written by an older build carries one word for the whole thing */
    if (!Object.keys(done).length && r.status && r.status !== 'pending') {
      var all = r.status === 'approved' ? 'ok' : (r.status === 'rejected' ? 'no' : '');
      if (all) for (var j = 0; j < days.length; j++) done[days[j]] = all;
    }
    out.push({
      id: String(r.id),
      name: clean_(r.name),
      person: clean_(r.person) || clean_(r.name),
      days: days,
      note: alertText_(r.note),
      status: leaveStatus_(days, done),
      done: done,
      wrote: wrote,
      at: clean_(r.at),
      ts: Number(r.ts) || 0,
      filed: clean_(r.filed),
      by: clean_(r.by),
      decided: clean_(r.decided)
    });
  }
  return out;
}

function leaveView_(r) {
  return {
    id: r.id, name: r.name, person: r.person || r.name, days: r.days, note: r.note,
    status: r.status, at: r.at, ts: r.ts || 0, by: r.by, decided: r.decided,
    filed: r.filed || '', n: r.days.length,
    done: r.done || {}, wrote: r.wrote || {}
  };
}

/* the stored list, joined back from its parts. An older build kept it in one
   value, which is still read when no part is there */
function readLeaveRaw_() {
  var props = PropertiesService.getScriptProperties();
  var parts = [], i;
  for (i = 1; i <= LEAVE_PARTS_MAX; i++) {
    var p = props.getProperty(LEAVE_PART + i);
    if (p === null || p === undefined) break;
    parts.push(p);
  }
  if (parts.length) return parts.join('');
  return String(props.getProperty(LEAVE_KEY) || '');
}

function writeLeaveRaw_(raw) {
  var props = PropertiesService.getScriptProperties();
  var size = 7000, chunks = [], i;
  for (i = 0; i < raw.length; i += size) chunks.push(raw.slice(i, i + size));
  if (chunks.length > LEAVE_PARTS_MAX) return false;
  for (i = 0; i < chunks.length; i++) props.setProperty(LEAVE_PART + (i + 1), chunks[i]);
  /* a shorter list leaves old parts behind: clear them */
  for (i = chunks.length + 1; i <= LEAVE_PARTS_MAX; i++) {
    if (props.getProperty(LEAVE_PART + i) === null) break;
    props.deleteProperty(LEAVE_PART + i);
  }
  props.setProperty(LEAVE_KEY, '');
  return true;
}

/* newest first, capped by count and by size so the store can never fill up */
function saveLeave_(list) {
  var tries = [LEAVE_KEEP, 1500, 400, 60, 20], i;
  for (i = 0; i < tries.length; i++) {
    var out = list.slice(0, tries[i]).map(leavePack_);
    var raw = JSON.stringify(out);
    while (out.length > 1 && feedBytes_(raw) > LEAVE_TOTAL_CHARS) {
      out.pop();
      raw = JSON.stringify(out);
    }
    try {
      if (writeLeaveRaw_(raw)) return true;
    } catch (err) {
      /* the properties refused the write: try again with fewer */
    }
  }
  return false;
}

function countOf_(o) {
  var n = 0, k;
  for (k in o) if (o.hasOwnProperty(k)) n++;
  return n;
}

/* the V days this person already has in one year's month tabs */
function gridVDays_(name, year) {
  var ss = ss_();
  var out = {}, skipped = [], m;
  for (m = 1; m <= 12; m++) {
    var label = MONTH_SHORT[m - 1] + ' ' + year;
    var sh = ss.getSheetByName(label);
    if (!sh) continue;
    var grid = sh.getDataRange().getValues();
    var hits = nameRows_(grid, name, '');
    if (hits.length !== 1) { skipped.push(label); continue; }
    var row = hits[0];
    var dayRow = dayRowFor_(grid, row);
    if (!dayRow) { skipped.push(label); continue; }
    for (var d = 1; d <= 31; d++) {
      var col = dayRow.cols[d];
      if (col === undefined || col === null) continue;
      if (clean_(grid[row][col]).toUpperCase() !== LEAVE_CODE) continue;
      out[year + '-' + pad2_(m) + '-' + pad2_(d)] = 1;
    }
  }
  return { days: out, skipped: skipped };
}

/* what this person has taken this year and what is left. The days a year come
   from the account that asked, because that is where a manager sets them. */
function leaveBalance_(name, year, entName) {
  var rows = readLeave_(), low = String(name).toLowerCase();
  var app = {}, pending = {}, i, j, d;
  for (i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (String(r.name).toLowerCase() !== low && String(r.person || '').toLowerCase() !== low) continue;
    for (j = 0; j < r.days.length; j++) {
      d = r.days[j];
      if (d.slice(0, 4) !== String(year)) continue;
      if (r.done[d] === 'ok') app[d] = 1;
      else if (!r.done[d]) pending[d] = 1;
    }
  }
  var g = gridVDays_(name, year);
  var all = {}, k;
  for (k in g.days) if (g.days.hasOwnProperty(k)) all[k] = 1;
  for (k in app) if (app.hasOwnProperty(k)) all[k] = 1;
  var list = [];
  for (k in all) if (all.hasOwnProperty(k)) list.push(k);
  list.sort();
  var ent = leaveEnt_(entName || name);
  return {
    name: name, account: entName || name, year: year, entitlement: ent,
    taken: list.length, left: ent - list.length,
    fromGrid: countOf_(g.days), fromApp: countOf_(app), pending: countOf_(pending),
    days: list, skipped: g.skipped
  };
}

/* who may see the queue and answer it: the one designated scheduler, the same
   account that changes the month grid. No other manager and no floor manager. */
function isScheduler_(name) {
  return canEditGrid_(name);
}

/* the Leave screen: my own requests, and for the scheduler the ones still waiting.
   Priority means the oldest request first: by the moment it was sent, and for
   two sent in the same millisecond, by the order they were stored. */
/* the days a person cleared off his own card. They stay cleared on every
   device and after every refresh, so a card he tidied never fills up again */
var LEAVE_HIDE_KEY = 'leave_hidden';
var LEAVE_HIDE_MAX = 400;
function leaveHidden_(who) {
  var raw = String(PropertiesService.getScriptProperties().getProperty(LEAVE_HIDE_KEY) || '');
  if (!raw) return [];
  var all;
  try { all = JSON.parse(raw); } catch (err) { return []; }
  var mine = all && all[String(who || '').toLowerCase()];
  return (mine && mine.length) ? mine.slice(0) : [];
}
function leaveHide_(p, who) {
  var keys = String(p.keys === null || p.keys === undefined ? '' : p.keys).split(',');
  var props = PropertiesService.getScriptProperties();
  var all = {};
  try { all = JSON.parse(String(props.getProperty(LEAVE_HIDE_KEY) || '{}')) || {}; } catch (err) { all = {}; }
  var low = String(who || '').toLowerCase();
  var mine = (all[low] && all[low].length) ? all[low].slice(0) : [];
  for (var i = 0; i < keys.length; i++) {
    var k = String(keys[i]).replace(/^\s+|\s+$/g, '');
    if (k && mine.indexOf(k) < 0) mine.push(k);
  }
  while (mine.length > LEAVE_HIDE_MAX) mine.shift();
  all[low] = mine;
  var raw = JSON.stringify(all);
  if (feedBytes_(raw) > 8000) return { ok: false, error: 'the cleared list is full, try again' };
  props.setProperty(LEAVE_HIDE_KEY, raw);
  return { ok: true, hidden: mine };
}

function leaveList_(who) {
  if (isScheduler_(who)) {
    /* an accepted day whose month tab has appeared since is written now */
    var lk = LockService.getScriptLock();
    if (lk.tryLock(20000)) {
      try { sweepWrites_(who); } finally { lk.releaseLock(); }
    }
  }
  var rows = readLeave_(), low = String(who).toLowerCase();
  var meP = String(personOf_(who) || who).toLowerCase();
  var mine = [], wait = [];
  for (var i = 0; i < rows.length; i++) {
    if (String(rows[i].name).toLowerCase() === low || String(rows[i].person || '').toLowerCase() === meP) mine.push(leaveView_(rows[i]));
    if (rows[i].status === 'pending') wait.push(leaveView_(rows[i]));
  }
  wait.sort(function (a, b) {
    return (a.ts - b.ts) || String(a.at).localeCompare(String(b.at));
  });
  var sched = isScheduler_(who);
  /* the days already given, whether or not their month tab has been written yet:
     the month screen shows these so a day off is visible while the schedule is
     being built, even for a month whose tab does not exist */
  var appr = [];
  if (sched) {
    for (var k = 0; k < rows.length; k++) {
      var r2 = rows[k], ok2 = [];
      for (var q2 = 0; q2 < r2.days.length; q2++) if (r2.done[r2.days[q2]] === 'ok') ok2.push(r2.days[q2]);
      if (!ok2.length) continue;
      appr.push({
        id: r2.id, name: r2.name, person: r2.person || r2.name, days: ok2,
        wrote: r2.wrote || {}, at: r2.at, decided: r2.decided
      });
    }
  }
  return {
    ok: true, me: who, manager: sched, scheduler: sched, entitlement: leaveEnt_(who),
    year: thisYear_(), mine: mine, pending: sched ? wait : [], approved: appr,
    hidden: leaveHidden_(who)
  };
}

/* one account asks for days off */
function leaveAsk_(p, who) {
  var days = leaveDays_(p.days);
  if (days === null) return { ok: false, error: 'one of those days is not a date' };
  if (!days.length) return { ok: false, error: 'pick the day you want off' };
  if (days.length > LEAVE_MAX_DAYS) {
    return { ok: false, error: 'a request can hold up to ' + LEAVE_MAX_DAYS + ' days' };
  }
  var today = todayKey_(), i, j;
  for (i = 0; i < days.length; i++) {
    if (days[i] < today) return { ok: false, error: 'that day has already passed' };
  }
  var rows = readLeave_(), low = String(who).toLowerCase(), taken = [];
  for (i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (String(r.name).toLowerCase() !== low) continue;
    for (j = 0; j < days.length; j++) {
      /* a day already waiting or already given cannot be asked for again;
         a refused day can */
      var st = r.done[days[j]];
      if (r.days.indexOf(days[j]) >= 0 && st !== 'no' && st !== 'cancel' && taken.indexOf(days[j]) < 0) {
        taken.push(days[j]);
      }
    }
  }
  if (taken.length) return { ok: false, error: 'you already asked for ' + taken.join(', ') };
  /* a request is for the signed-in account by default. A manager may file for
     someone else, but a normal user cannot: any other name is refused. */
  var own = personOf_(who) || who;
  var asked = clean_(p.person);
  var person = own;
  if (asked && asked.toLowerCase() !== String(own).toLowerCase()) {
    if (!isGridEditor_(who)) return { ok: false, error: 'only a manager can file a request for someone else' };
    var real = realPerson_(asked);
    if (!real) return { ok: false, error: 'there is no one called ' + asked + ' in the month sheets' };
    person = real;
  }
  if (!person) return { ok: false, error: 'this account has no name in the month sheet' };
  /* the name must be a row in a month sheet: an accepted day is written there, and a
     request that could never be written would still take the balance */
  if (!realPerson_(person) && !realPersonWalk_(person)) {
    return { ok: false, error: 'اسمك مش متسجل في شيت الشهر لسه — كلّم الأدمن يضيفك' };
  }
  /* every month the request touches must have its own row for this person: an
     approved day is written into that month tab, and a request that could never be
     written would still take the balance and leave the day hanging */
  var noMonth = leaveMissingMonth_(person, days);
  if (noMonth) {
    return { ok: false, error: 'اسمك مش متسجل في شيت شهر ' + noMonth + ' — كلّم الأدمن يضيفك قبل ما تطلب' };
  }
  var now = new Date();
  var row = {
    id: 'l' + now.getTime().toString(36) + Math.random().toString(36).slice(2, 6),
    name: who,
    person: person,
    days: days,
    note: alertText_(p.note).slice(0, LEAVE_NOTE),
    done: {},
    wrote: {},
    at: Utilities.formatDate(now, TZ_, 'yyyy-MM-dd HH:mm'),
    ts: now.getTime(),
    filed: String(person).toLowerCase() === String(who).toLowerCase() ? '' : who,
    by: '',
    decided: ''
  };
  if (!saveLeave_([row].concat(rows))) return { ok: false, error: 'the leave store is full, try again' };
  return { ok: true, id: row.id, at: row.at, request: leaveView_(readLeave_()[0]) };
}


/* the first month tab this request touches that has no single row for the person.
   An empty string means every month that already exists can take the days. */
function leaveMissingMonth_(person, days) {
  var seen = {}, i;
  for (i = 0; i < days.length; i++) {
    var d = String(days[i] || '');
    if (!/^\d{4}-\d{2}-\d{2}$/.test(d)) continue;
    var label = MONTH_SHORT[parseInt(d.slice(5, 7), 10) - 1] + ' ' + d.slice(0, 4);
    if (seen[label]) continue;
    seen[label] = 1;
    var sh = null;
    try { sh = ss_().getSheetByName(label); } catch (e0) { sh = null; }
    if (!sh) continue;
    var grid = sh.getDataRange().getValues();
    if (nameRows_(grid, person, '').length !== 1) return label;
  }
  return '';
}

/* what each requested day already holds in its month tab */
function leaveClash_(person, days) {
  var codes = [], trouble = [], cache = {}, i;
  for (i = 0; i < days.length; i++) {
    var d = days[i];
    var label = MONTH_SHORT[parseInt(d.slice(5, 7), 10) - 1] + ' ' + d.slice(0, 4);
    var day = parseInt(d.slice(8, 10), 10);
    if (!cache.hasOwnProperty(label)) {
      var sh = ss_().getSheetByName(label);
      cache[label] = sh ? sh.getDataRange().getValues() : null;
    }
    var grid = cache[label];
    if (!grid) { trouble.push({ date: d, why: 'no ' + label + ' tab' }); continue; }
    var hits = nameRows_(grid, person, '');
    if (hits.length !== 1) {
      trouble.push({ date: d, why: 'no single row for ' + person + ' in ' + label });
      continue;
    }
    var dr = dayRowFor_(grid, hits[0]);
    var col = dr ? dr.cols[day] : undefined;
    if (col === undefined || col === null) {
      trouble.push({ date: d, why: 'no day ' + day + ' column in ' + label });
      continue;
    }
    var now = clean_(grid[hits[0]][col]);
    if (now) codes.push({ date: d, code: now });
  }
  return { codes: codes, trouble: trouble };
}

/* the years where these days would take more than the person has left */
function leaveOver_(row, days) {
  var person = row.person || row.name;
  var byYear = {}, out = [], i, y;
  for (i = 0; i < days.length; i++) {
    y = days[i].slice(0, 4);
    if (!byYear[y]) byYear[y] = [];
    byYear[y].push(days[i]);
  }
  for (y in byYear) {
    if (!byYear.hasOwnProperty(y)) continue;
    var b = leaveBalance_(person, parseInt(y, 10), row.name);
    var add = 0;
    for (i = 0; i < byYear[y].length; i++) {
      if (b.days.indexOf(byYear[y][i]) < 0) add++;
    }
    if (b.left - add < 0) {
      out.push({ year: parseInt(y, 10), left: b.left, asking: add, entitlement: b.entitlement });
    }
  }
  return out;
}

/* write the accepted days that have a month tab, and leave the rest for later.
   Each day is written once: a day already marked as written is never written
   again, so a second press cannot spend it twice. */
function writeLeaveDays_(row, days, who) {
  var written = [], later = [], failed = [], i, d, res, label;
  for (i = 0; i < days.length; i++) {
    d = days[i];
    if (row.wrote[d] === '1') { written.push(d); continue; }
    label = MONTH_SHORT[parseInt(d.slice(5, 7), 10) - 1] + ' ' + d.slice(0, 4);
    if (!ss_().getSheetByName(label)) { later.push(d); continue; }
    res = putCell_(label, row.person || row.name, parseInt(d.slice(8, 10), 10), LEAVE_CODE, '', who);
    if (res.ok) {
      row.wrote[d] = '1';
      written.push(d);
    } else {
      failed.push({ date: d, why: res.error });
    }
  }
  return { written: written, later: later, failed: failed };
}

/* an accepted day whose month tab has appeared since is written now */
function sweepWrites_(who) {
  var rows = readLeave_(), changed = false, total = 0, i, j, d;
  for (i = 0; i < rows.length; i++) {
    var row = rows[i];
    var todo = [];
    for (j = 0; j < row.days.length; j++) {
      d = row.days[j];
      if (row.done[d] === 'ok' && row.wrote[d] !== '1') todo.push(d);
    }
    if (!todo.length) continue;
    var res = writeLeaveDays_(row, todo, who);
    if (res.written.length) {
      rows[i] = row;
      changed = true;
      total += res.written.length;
    }
  }
  if (changed) saveLeave_(rows);
  return { written: total };
}

/* the scheduler answers one waiting request, day by day */
function leaveDecide_(p, who) {
  /* answering a request is the venue admin's call; a manager only writes the day codes */
  if (!isVenueAdmin_()) return { ok: false, error: 'only the venue admin can answer a leave request' };
  var id = clean_(p.id);
  var rows = readLeave_(), at = -1, i, j;
  for (i = 0; i < rows.length; i++) if (rows[i].id === id) { at = i; break; }
  if (at < 0) return { ok: false, error: 'that request is no longer there' };
  var row = rows[at];
  if (row.status !== 'pending') return { ok: false, error: 'that request was already answered' };
  var now = new Date();
  var stamp = Utilities.formatDate(now, Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  var yes = String(p.ok) === '1' || String(p.ok) === 'true';

  if (!yes) {
    /* a refused request leaves the store: nothing was ever written for it, so the
       row is dropped and it never comes back in the person's own list */
    var goneR = leaveView_(row);
    rows.splice(at, 1);
    if (!saveLeave_(rows)) return { ok: false, error: 'the leave store is full, try again' };
    return { ok: true, status: 'rejected', request: goneR, at: stamp, refused: goneR.days.slice(), removed: true };
  }

  /* which days the scheduler ticked. A page that sends no list at all is an
     older page and means every day; an empty list means nothing was ticked. */
  var hasList = p.days !== undefined && p.days !== null;
  var want = leaveDays_(p.days);
  if (want === null) return { ok: false, error: 'one of those days is not a date' };
  var take = [];
  if (!hasList) take = row.days.slice();
  else if (!want.length) return { ok: false, error: 'tick at least one day to accept' };
  else {
    for (j = 0; j < row.days.length; j++) if (want.indexOf(row.days[j]) >= 0) take.push(row.days[j]);
    if (!take.length) return { ok: false, error: 'tick at least one day to accept' };
  }
  var leave = [];
  for (j = 0; j < row.days.length; j++) if (take.indexOf(row.days[j]) < 0) leave.push(row.days[j]);

  /* a day another request of the same person already holds cannot be given again */
  var given = [], i2, k, o;
  for (i2 = 0; i2 < rows.length; i2++) {
    o = rows[i2];
    if (o.id === row.id) continue;
    if (String(o.person || o.name).toLowerCase() !== String(row.person || row.name).toLowerCase()) continue;
    for (k = 0; k < take.length; k++) {
      if (o.done[take[k]] === 'ok' && given.indexOf(take[k]) < 0) given.push(take[k]);
    }
  }
  if (given.length) {
    return {
      ok: false,
      error: (row.person || row.name) + ' already has ' + given.join(', ') + ' as leave'
    };
  }

  var over = leaveOver_(row, take);
  var clash = leaveClash_(row.person || row.name, take);
  var force = String(p.force) === '1';
  if ((clash.codes.length || over.length) && !force) {
    return {
      ok: true, confirm: true, conflicts: clash.codes, trouble: clash.trouble,
      over: over, request: leaveView_(row)
    };
  }

  var res = writeLeaveDays_(row, take, who);
  for (j = 0; j < take.length; j++) row.done[take[j]] = 'ok';
  for (j = 0; j < leave.length; j++) row.done[leave[j]] = 'no';
  row.status = leaveStatus_(row.days, row.done);
  row.by = who;
  row.decided = stamp;
  rows[at] = row;
  if (!saveLeave_(rows)) return { ok: false, error: 'the leave store is full, try again' };
  return {
    ok: true, status: row.status, request: leaveView_(row), at: stamp,
    approved: take, refused: leave, written: res.written, later: res.later, failed: res.failed
  };
}


/* every year that has something for this person: a month tab, or a day they
   asked for. An accepted day in a year with no tab at all still counts. */
function leaveYears_(name, entName) {
  var out = {}, i, j;
  var shs = [];
  try {
    shs = ss_().getSheets();
  } catch (err) {
    shs = [];
  }
  for (i = 0; i < shs.length; i++) {
    var m = String(shs[i].getName()).match(/(\d{4})\s*$/);
    if (m) out[m[1]] = 1;
  }
  var rows = readLeave_(), low = String(name).toLowerCase();
  for (i = 0; i < rows.length; i++) {
    var r = rows[i];
    if (String(r.name).toLowerCase() !== low && String(r.person || '').toLowerCase() !== low) continue;
    for (j = 0; j < r.days.length; j++) out[r.days[j].slice(0, 4)] = 1;
  }
  var list = [], y, n;
  for (y in out) {
    if (!out.hasOwnProperty(y)) continue;
    n = parseInt(y, 10);
    if (isFinite(n) && n >= 2000 && n <= 2100) list.push(n);
  }
  list.sort();
  return list;
}

/* one person's balance: a manager may read anyone's, a user their own */
function leaveBal_(p, who) {
  var person = clean_(p.person) || clean_(p.name) || who;
  /* the account's own balance follows its link; another person's is asked for by name */
  if (String(person).toLowerCase() === String(who).toLowerCase()) person = personOf_(who) || person;
  var rows = readLeave_(), low = String(person).toLowerCase(), own = false, i;
  for (i = 0; i < rows.length; i++) {
    if (String(rows[i].name).toLowerCase() !== String(who).toLowerCase()) continue;
    if (String(rows[i].person || rows[i].name).toLowerCase() === low) own = true;
  }
  if (String(person).toLowerCase() === String(who).toLowerCase()) own = true;
  if (!isGridEditor_(who) && !own) {
    return { ok: false, error: 'only a manager can see another account leave balance' };
  }
  var year = parseInt(clean_(p.year), 10);
  if (!isFinite(year) || year < 2000 || year > 2100) year = thisYear_();
  var account = isGridEditor_(who) ? (clean_(p.account) || person) : who;
  /* every year that has a tab or a request of theirs, so a day accepted for a
     month with no tab is counted in the year it belongs to */
  var years = leaveYears_(person, account), i, b0 = null, out = [];
  if (years.indexOf(year) < 0) years.push(year);
  years.sort();
  for (i = 0; i < years.length; i++) {
    var b = leaveBalance_(person, years[i], account);
    b.ok = true;
    out.push(b);
    if (years[i] === year) b0 = b;
  }
  if (!b0) b0 = out[0];
  return {
    ok: true, name: b0.name, account: b0.account, year: b0.year,
    entitlement: b0.entitlement, taken: b0.taken, left: b0.left,
    fromGrid: b0.fromGrid, fromApp: b0.fromApp, pending: b0.pending,
    days: b0.days, skipped: b0.skipped, years: out
  };
}

/* the days a year for one account, set by a manager on the Team screen */
function leaveSet_(p, who) {
  if (!isGridEditor_(who)) return { ok: false, error: 'only a manager can change this' };
  var name = clean_(p.name);
  var n = parseInt(clean_(p.days), 10);
  if (!isFinite(n) || n < 0 || n > 366) return { ok: false, error: 'give a number of days from 0 to 366' };
  var rows = accounts_(), real = '', i;
  for (i = 0; i < rows.length; i++) {
    if (rows[i].name.toLowerCase() === name.toLowerCase()) { real = rows[i].name; break; }
  }
  if (!real) return { ok: false, error: 'there is no account called ' + (name || '(none)') };
  leaveEntSet_(real, n);
  return { ok: true, name: real, days: n };
}

/* the scheduler asks for the waiting V to be written now, for the months whose
   tab has appeared since the request was answered */
function leaveWrite_(who) {
  if (!isScheduler_(who)) return { ok: false, error: 'only the scheduler can write the month grid' };
  var res = sweepWrites_(who);
  return { ok: true, written: res.written };
}

/* the person takes back a request that is still waiting; once a day is accepted
   only the scheduler can cancel it, and the V it wrote is cleared from the sheet */
function leaveCancel_(p, who) {
  var id = clean_(p.id);
  var rows = readLeave_(), at = -1, i, j;
  for (i = 0; i < rows.length; i++) if (rows[i].id === id) { at = i; break; }
  if (at < 0) return { ok: false, error: 'that request is no longer there' };
  var row = rows[at];
  var sched = isVenueAdmin_();
  var owner = String(row.name).toLowerCase() === String(who).toLowerCase();
  if (row.status === 'cancelled') return { ok: false, error: 'that request was already cancelled' };
  if (!owner && !sched) return { ok: false, error: 'that is not your request' };
  /* one day can be cancelled on its own: the rest of the request is left as it was */
  var want = String(p.days === null || p.days === undefined ? '' : p.days).split(',');
  var only = {}, oneDay = false, w;
  for (w = 0; w < want.length; w++) {
    var dd = String(want[w]).replace(/\s+/g, '');
    if (!dd) continue;
    only[dd] = 1;
    oneDay = true;
  }
  var now = new Date();
  var stamp = Utilities.formatDate(now, TZ_, 'yyyy-MM-dd HH:mm');
  var cleared = [], kept = [], failed = [];
  for (j = 0; j < row.days.length; j++) {
    var d = row.days[j];
    if (oneDay && !only[d]) continue;
    if (row.done[d] === 'cancel') continue;
    if (row.done[d] === 'ok') {
      /* an accepted day goes back: the V is cleared from its month tab, and the
         day is cancelled whether or not the sheet took the change */
      var label = MONTH_SHORT[parseInt(d.slice(5, 7), 10) - 1] + ' ' + d.slice(0, 4);
      if (ss_().getSheetByName(label)) {
        var res = putCell_(label, row.person || row.name, parseInt(d.slice(8, 10), 10), '', '', who);
        if (res.ok) { cleared.push(d); delete row.wrote[d]; }
        else failed.push({ date: d, why: res.error });
      } else {
        delete row.wrote[d];
      }
      row.done[d] = 'cancel';
    } else if (row.done[d] === 'no') {
      kept.push(d);
    } else if (row.done[d] !== 'cancel') {
      row.done[d] = 'cancel';
    }
  }
  row.status = leaveStatus_(row.days, row.done);
  if (!oneDay && row.status !== 'cancelled' && !cleared.length && !kept.length) row.status = 'cancelled';
  row.by = who;
  row.decided = stamp;
  /* a cancelled request leaves the store as well: its days were put back above, so
     nothing points at a V that is no longer there */
  if (row.status === 'cancelled') {
    var goneC = leaveView_(row);
    rows.splice(at, 1);
    if (!saveLeave_(rows)) return { ok: false, error: 'the leave store is full, try again' };
    return { ok: true, status: 'cancelled', request: goneC, at: stamp, cleared: cleared, failed: failed, removed: true };
  }
  rows[at] = row;
  if (!saveLeave_(rows)) return { ok: false, error: 'the leave store is full, try again' };
  return { ok: true, status: row.status, request: leaveView_(row), at: stamp, cleared: cleared, failed: failed };
}

/* One-off tidy, run once from the Apps Script editor: a refused or cancelled
   request is not kept, and the test requests asked on 15 and 16 December go too.
   Any day that had been written for a dropped request has its V taken out of the
   month tab first, so the grid and the store never disagree. Returns what it did. */
function leavePurge() {
  var rows = readLeave_(), who = 'leavePurge', keep = [], dropped = [], unwritten = [], failed = [], i, j;
  for (i = 0; i < rows.length; i++) {
    var r = rows[i];
    var day = String(r.at || '').slice(0, 10);
    var test = (day === '2026-12-15' || day === '2026-12-16');
    if (!test && r.status !== 'rejected' && r.status !== 'cancelled') { keep.push(r); continue; }
    for (j = 0; j < r.days.length; j++) {
      var d = r.days[j];
      if (r.done[d] !== 'ok') continue;
      var label = MONTH_SHORT[parseInt(d.slice(5, 7), 10) - 1] + ' ' + d.slice(0, 4);
      if (!ss_().getSheetByName(label)) continue;
      var res = putCell_(label, r.person || r.name, parseInt(d.slice(8, 10), 10), '', '', who);
      if (res.ok) unwritten.push((r.person || r.name) + ' ' + d); else failed.push((r.person || r.name) + ' ' + d + ': ' + res.error);
    }
    dropped.push(r.id + ' | ' + (r.person || r.name) + ' | ' + r.status + ' | asked ' + day);
  }
  if (dropped.length && !saveLeave_(keep)) return { ok: false, error: 'the leave store is full, nothing was dropped' };
  return { ok: true, dropped: dropped, unwritten: unwritten, failed: failed, left: keep.length };
}


/* ------------------------------------------------------------ challenge accounts
   The standalone Challenge page has its own accounts, kept in their own place: no
   staff row, no roster row, nothing shared. A password is stored only as a
   fingerprint with its own salt, the same way the staff ones are. The admin page
   proves itself with one password, whose fingerprint (and nothing else) lives here. */
var CH_ADMIN_SALT = 'afc207a1ffe193daf8c8661ccb35d495';
var CH_ADMIN_FP = 'e6039ffba05e8107db781ec1e92817906c0514aa70f16597d9ad73aedc94a985';
var CH_KEY_MS = 2 * 60 * 60 * 1000;      /* an admin key lives two hours */
var CH_SESS_MS = 30 * 24 * 60 * 60 * 1000; /* a challenge sign-in lives thirty days */

function chProps_() { return PropertiesService.getScriptProperties(); }
function chKeyOf_(name) { return 'chacct_' + String(name || '').toLowerCase(); }
function chNameOk_(name) {
  var nm = clean_(name);
  if (!nm) return '';
  if (nm.length > 40) return '';
  if (nm.indexOf(',') >= 0) return '';
  return nm;
}
function chAdminOk_(pass) {
  return fp_(CH_ADMIN_SALT, secret_(pass)) === CH_ADMIN_FP;
}
function chNewKey_() {
  var t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  chProps_().setProperty('chakey_' + t, String(new Date().getTime() + CH_KEY_MS));
  return t;
}
function chKeyOk_(key) {
  var k = String(key || '');
  if (!k) return false;
  var until = Number(chProps_().getProperty('chakey_' + k) || 0);
  if (!until || until < new Date().getTime()) return false;
  return true;
}
function chRead_(name) {
  var raw = chProps_().getProperty(chKeyOf_(name));
  if (!raw) return null;
  try { return JSON.parse(raw); } catch (e) { return null; }
}
function chListAll_() {
  var props = chProps_(), keys = props.getKeys(), out = [], seen = {};
  for (var i = 0; i < keys.length; i++) {
    if (keys[i].indexOf('chacct_') !== 0) continue;
    var raw = String(props.getProperty(keys[i]) || '');
    var o = null;
    try { o = JSON.parse(raw); } catch (e) { o = null; }
    if (!o || !o.name) continue;
    var low = String(o.name).toLowerCase();
    if (seen[low]) continue;
    seen[low] = 1;
    var sub = chSubOf_(o);
    out.push({ name: o.name, at: o.at || '', open: o.dev ? true : false, openAt: o.devAt || '', start: sub.start, plan: sub.plan, end: sub.end, left: sub.left });
  }
  out.sort(function (a, b) { return String(a.name).localeCompare(String(b.name), 'en', { numeric: true }); });
  return out;
}
/* ------------------------------------------------------------ subscriptions
   An account has a start day and a plan: one month, or one year. The end day is
   worked out from those two, so the admin never types two dates. An account with
   no start day has no end day and stays open, the way every account was before
   this was added. */
function chPlanOk_(plan) { return String(plan || '') === 'y' ? 'y' : 'm'; }
function chDateOk_(s) {
  var t = String(s || '').trim();
  if (!t) return '';
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(t);
  if (!m) return '';
  var y = Number(m[1]), mo = Number(m[2]), d = Number(m[3]);
  var dt = new Date(Date.UTC(y, mo - 1, d));
  if (dt.getUTCFullYear() !== y || dt.getUTCMonth() !== mo - 1 || dt.getUTCDate() !== d) return '';
  return t;
}
/* the same day n months on; a 31st becomes the last day of a shorter month */
function chAddMonths_(ymd, n) {
  var m = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(ymd || ''));
  if (!m) return '';
  var y = Number(m[1]), mo = Number(m[2]) - 1, d = Number(m[3]);
  var last = new Date(Date.UTC(y, mo + n + 1, 0)).getUTCDate();
  var dt = new Date(Date.UTC(y, mo + n, Math.min(d, last)));
  return Utilities.formatDate(dt, 'UTC', 'yyyy-MM-dd');
}
function chToday_() { return Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd'); }
function chDays_(from, to) {
  var a = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(from || ''));
  var b = /^(\d{4})-(\d{2})-(\d{2})$/.exec(String(to || ''));
  if (!a || !b) return 0;
  return Math.round((Date.UTC(Number(b[1]), Number(b[2]) - 1, Number(b[3])) - Date.UTC(Number(a[1]), Number(a[2]) - 1, Number(a[3]))) / 86400000);
}
/* start, plan, end and the days left, as the admin list shows them */
function chSubOf_(o) {
  var start = chDateOk_(o && o.start);
  var plan = start ? chPlanOk_(o && o.plan) : '';
  var end = start ? chAddMonths_(start, plan === 'y' ? 12 : 1) : '';
  var left = end ? chDays_(chToday_(), end) : null;
  return { start: start, plan: plan, end: end, left: left };
}

function chAdd_(p, key) {
  if (!chKeyOk_(key)) return { ok: false, error: 'the admin session ended, sign in again' };
  var name = chNameOk_(p.name), pass = secret_(p.pass);
  if (!name) return { ok: false, error: 'type a name' };
  if (pass.length < 4) return { ok: false, error: 'the password is shorter than 4' };
  if (chRead_(name)) return { ok: false, error: 'there is already an account called ' + name };
  var salt = Utilities.getUuid();
  var start = chDateOk_(p.start) || chToday_();
  var plan = chPlanOk_(p.plan);
  chProps_().setProperty(chKeyOf_(name), JSON.stringify({
    name: name, salt: salt, fp: fp_(salt, pass),
    start: start, plan: plan,
    at: Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm')
  }));
  return { ok: true, name: name, accounts: chListAll_() };
}
function chDel_(p, key) {
  if (!chKeyOk_(key)) return { ok: false, error: 'the admin session ended, sign in again' };
  var name = chNameOk_(p.name);
  if (!name) return { ok: false, error: 'type a name' };
  var gone = chRead_(name);
  if (!gone) return { ok: false, error: 'there is no account called ' + name };
  /* every sign-in of that name goes, not just the last device: a phone that signed
     in earlier keeps its own token and would otherwise stay in after the delete */
  var props2 = chProps_(), keys2 = props2.getKeys(), i2, raw2, o2;
  for (i2 = 0; i2 < keys2.length; i2++) {
    if (keys2[i2].indexOf('chtok_') !== 0) continue;
    raw2 = String(props2.getProperty(keys2[i2]) || '');
    o2 = null;
    try { o2 = JSON.parse(raw2); } catch (e0) { o2 = null; }
    if (o2 && o2.name && String(o2.name).toLowerCase() === String(name).toLowerCase()) {
      try { props2.deleteProperty(keys2[i2]); } catch (e2) {}
    }
  }
  chProps_().deleteProperty(chKeyOf_(name));
  return { ok: true, name: name, accounts: chListAll_() };
}
function chSetPass_(p, key) {
  if (!chKeyOk_(key)) return { ok: false, error: 'the admin session ended, sign in again' };
  var name = chNameOk_(p.name), pass = secret_(p.pass);
  var held = chRead_(name);
  if (!held) return { ok: false, error: 'there is no account called ' + name };
  if (pass.length < 4) return { ok: false, error: 'the password is shorter than 4' };
  var salt = Utilities.getUuid();
  held.salt = salt; held.fp = fp_(salt, pass);
  held.at = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
  chProps_().setProperty(chKeyOf_(name), JSON.stringify(held));
  return { ok: true, name: name, accounts: chListAll_() };
}
/* the admin sets an account's subscription: a start day and a month or a year.
   An empty start clears the end day, so the account stays open with no expiry. */
function chSub_(p, key) {
  if (!chKeyOk_(key)) return { ok: false, error: 'the admin session ended, sign in again' };
  var name = chNameOk_(p.name);
  var held = chRead_(name);
  if (!held) return { ok: false, error: 'there is no account called ' + name };
  var raw = String(p.start || '').trim();
  if (raw) {
    var start = chDateOk_(raw);
    if (!start) return { ok: false, error: 'the start date is not a date' };
    held.start = start;
    held.plan = chPlanOk_(p.plan);
  } else {
    held.start = '';
    held.plan = '';
  }
  chProps_().setProperty(chKeyOf_(name), JSON.stringify(held));
  return { ok: true, name: name, accounts: chListAll_() };
}
function chLogin_(p) {
  var name = chNameOk_(p.name), pass = secret_(p.pass);
  if (!name || !pass) return { ok: false, error: 'type your name and password' };
  var held = chRead_(name);
  if (!held || fp_(held.salt, pass) !== held.fp) return { ok: false, error: 'wrong name or password' };
  var sub = chSubOf_(held);
  if (sub.end && chDays_(sub.end, chToday_()) > 0) return { ok: false, error: 'account expired', end: sub.end };
  /* one device at a time: the account stays on the device that signed in first.
     Only a sign-out from that device, or the admin page, lets another one in. */
  var dev = String(p.dev || '').slice(0, 64);
  if (dev && held.dev && held.dev !== dev) return { ok: false, error: 'account is open on another device' };
  try { chSweepTokens_(); } catch (eSw) {}
  var t = Utilities.getUuid().replace(/-/g, '') + Utilities.getUuid().replace(/-/g, '');
  chProps_().setProperty('chtok_' + t, JSON.stringify({ name: held.name, dev: dev, until: new Date().getTime() + CH_SESS_MS }));
  if (dev) {
    held.dev = dev;
    held.dtok = t;
    held.devAt = Utilities.formatDate(new Date(), Session.getScriptTimeZone(), 'yyyy-MM-dd HH:mm');
    try { chProps_().setProperty(chKeyOf_(name), JSON.stringify(held)); } catch (eD) {}
  }
  return { ok: true, token: t, name: held.name };
}
/* expired sign-ins are dropped on the way in, so the property store never fills up */
function chSweepTokens_() {
  var props = chProps_(), keys = props.getKeys(), now = new Date().getTime(), i, raw, o;
  for (i = 0; i < keys.length; i++) {
    if (keys[i].indexOf('chtok_') !== 0) continue;
    raw = String(props.getProperty(keys[i]) || '');
    o = null;
    try { o = JSON.parse(raw); } catch (e) { o = null; }
    if (!o || Number(o.until || 0) < now) { try { props.deleteProperty(keys[i]); } catch (e2) {} }
  }
}
/* signing out of the app frees the account for another device */
function chLogout_(p) {
  var t = String(p.token || '');
  if (!t) return { ok: true };
  var raw = chProps_().getProperty('chtok_' + t), o = null;
  try { o = JSON.parse(raw || 'null'); } catch (e) { o = null; }
  try { chProps_().deleteProperty('chtok_' + t); } catch (e1) {}
  var nm = o && o.name ? o.name : '';
  if (nm) {
    var held = chRead_(nm);
    if (held && held.dtok === t) {
      held.dev = ''; held.dtok = ''; held.devAt = '';
      try { chProps_().setProperty(chKeyOf_(nm), JSON.stringify(held)); } catch (e2) {}
    }
  }
  return { ok: true };
}
/* the admin's safety valve: let go of a device that is lost or gone */
function chFree_(p, key) {
  if (!chKeyOk_(key)) return { ok: false, error: 'the admin session ended, sign in again' };
  var name = chNameOk_(p.name);
  var held = chRead_(name);
  if (!held) return { ok: false, error: 'there is no account called ' + name };
  if (held.dtok) { try { chProps_().deleteProperty('chtok_' + held.dtok); } catch (e1) {} }
  held.dev = ''; held.dtok = ''; held.devAt = '';
  chProps_().setProperty(chKeyOf_(name), JSON.stringify(held));
  return { ok: true, name: name, accounts: chListAll_() };
}
/* the rooms' door: a signed-in Challenge account gets a Firebase room key, minted
   here so the page itself never holds the Firebase credentials */
function chTrainer_(p) {
  var who = chWho_(p);
  if (!who || !who.ok) return who;
  var key = '';
  try { key = fbCustom_('challenge', 'staff', who.name); } catch (e) { key = ''; }
  if (!key) return { ok: false, error: 'rooms are not set up yet' };
  return { ok: true, name: who.name, key: key, fb: key };
}
function chWho_(p) {
  var t = String(p.token || '');
  if (!t) return { ok: false, error: 'signed out' };
  var raw = chProps_().getProperty('chtok_' + t);
  if (!raw) return { ok: false, error: 'signed out' };
  var o = null;
  try { o = JSON.parse(raw); } catch (e) { o = null; }
  if (!o || Number(o.until || 0) < new Date().getTime()) {
    try { chProps_().deleteProperty('chtok_' + t); } catch (e2) {}
    return { ok: false, error: 'signed out' };
  }
  var wdev = String(p.dev || '').slice(0, 64);
  var wheld = chRead_(o.name);
  if (!wheld) {
    /* the account is gone: its sign-in goes with it, on whatever device it sits */
    try { chProps_().deleteProperty('chtok_' + t); } catch (e4) {}
    return { ok: false, error: 'signed out' };
  }
  var wsub = chSubOf_(wheld);
  if (wsub.end && chDays_(wsub.end, chToday_()) > 0) {
    try { chProps_().deleteProperty('chtok_' + t); } catch (e3) {}
    return { ok: false, error: 'account expired', end: wsub.end };
  }
  if (wdev && wheld.dev && wheld.dev !== wdev) return { ok: false, error: 'account is open on another device' };
  return { ok: true, name: o.name };
}

/* the signed-in person's own details, for the panel at the top of the app:
   their name in the month sheet, employee number, role, section, and the leave
   balance for every year that has anything, from the same numbers the Leave tab uses */
function me_(who) {
  var meP = personOf_(who) || who;
  var out = {
    ok: true, name: who, person: meP, linked: !!sheetLink_(who), emp: empOf_(meP), role: roleOf_(who),
    grid: isGridEditor_(who), floor: isFloorManager_(who), scheduler: isScheduler_(who),
    section: '', years: []
  };
  var shs = [];
  try {
    shs = ss_().getSheets();
  } catch (err) {
    shs = [];
  }
  var i;
  for (i = shs.length - 1; i >= 0 && !out.section; i--) {
    var nm = String(shs[i].getName());
    if (!/(\d{4})\s*$/.test(nm)) continue;
    var grid = shs[i].getDataRange().getValues();
    var hits = nameRows_(grid, meP, '');
    if (hits.length !== 1) continue;
    if (!out.linked) out.person = clean_(grid[hits[0]][0]) || who;
    out.section = blockAt_(grid, hits[0]);
  }
  var years = leaveYears_(out.person, who), j;
  for (j = 0; j < years.length; j++) out.years.push(leaveBalance_(out.person, years[j], who));
  /* a manager may file a request for anyone in the month sheets */
  if (isGridEditor_(who)) {
    var names = [], seen = {};
    for (i = 0; i < shs.length; i++) {
      if (!/(\d{4})\s*$/.test(String(shs[i].getName()))) continue;
      var g2 = shs[i].getDataRange().getValues();
      for (var r2 = 0; r2 < g2.length; r2++) {
        var nm2 = clean_(g2[r2] && g2[r2][0]);
        if (!nm2 || nm2.toLowerCase() === 'name') continue;
        if (blockAt_(g2, r2) === '' && !nameRows_(g2, nm2, '').length) continue;
        if (seen[nm2.toLowerCase()]) continue;
        seen[nm2.toLowerCase()] = 1;
        names.push(nm2);
      }
    }
    names.sort(function (a, b) { return a.localeCompare(b, 'en'); });
    out.people = names;
  }
  /* their own requests, and the days off still ahead of them */
  var rows = readLeave_(), low = String(who).toLowerCase(), plow = String(out.person || who).toLowerCase();
  var waiting = 0, accepted = 0, upcoming = [], k, d;
  var today = todayKey_();
  for (j = 0; j < rows.length; j++) {
    var r = rows[j];
    var mine = String(r.person || r.name).toLowerCase() === plow;
    if (!mine) continue;
    if (r.status === 'pending') waiting++;
    /* an accepted request counts only while it still holds a day that is today or ahead:
       once its days have gone by, or every one of them was cancelled, it stops counting */
    if (r.status === 'approved' || r.status === 'partly') {
      var alive = false;
      for (k = 0; k < r.days.length; k++) {
        var ad = r.days[k];
        if (r.done[ad] === 'ok' && ad >= today) { alive = true; break; }
      }
      if (alive) accepted++;
    }
    for (k = 0; k < r.days.length; k++) {
      d = r.days[k];
      if (r.done[d] !== 'ok' || d < today) continue;
      upcoming.push({ date: d, wrote: r.wrote[d] === '1' });
    }
  }
  upcoming.sort(function (a, b) { return a.date < b.date ? -1 : (a.date > b.date ? 1 : 0); });
  var mineRows = [];
  for (j = 0; j < rows.length; j++) {
    var rr = rows[j];
    if (String(rr.person || rr.name).toLowerCase() === plow) mineRows.push(leaveView_(rr));
  }
  mineRows.sort(function (a, b) { return (b.ts || 0) - (a.ts || 0); });
  out.mine = mineRows;
  out.waiting = waiting;
  out.accepted = accepted;
  out.upcoming = upcoming;
  var lp = PropertiesService.getScriptProperties();
  out.last = String(lp.getProperty('prevlogin_' + who) || '');
  out.since = String(lp.getProperty('lastin_' + who) || '');
  return out;
}

/* the name this account uses in the month sheets: the newest tab that has a row
   for it. A request is always filed for this name, whatever the page sends. */
function personOf_(who) {
  var link = sheetLink_(who);
  if (link) {
    var linked = realPerson_(link);
    return linked || link;
  }
  return realPerson_(who);
}

function personOfWalk_(who) {
  var shs = [];
  try {
    shs = ss_().getSheets();
  } catch (err) {
    shs = [];
  }
  for (var i = shs.length - 1; i >= 0; i--) {
    var nm = String(shs[i].getName());
    if (!/(\d{4})\s*$/.test(nm)) continue;
    var grid = shs[i].getDataRange().getValues();
    var hits = nameRows_(grid, who, '');
    if (hits.length === 1) return clean_(grid[hits[0]][0]) || who;
  }
  return '';
}

/* a name that exists in one of the month sheets, spelled the way the sheet has it */
function realPerson_(name) {
  var want = String(name || '').toLowerCase();
  if (!want) return '';
  var list = sheetNames_(), li;
  for (li = 0; li < list.length; li++) {
    if (String(list[li]).toLowerCase() === want) return list[li];
  }
  return '';
}

function realPersonWalk_(name) {
  var want = String(name || '').toLowerCase();
  if (!want) return '';
  var shs = [];
  try {
    shs = ss_().getSheets();
  } catch (err) {
    shs = [];
  }
  for (var i = shs.length - 1; i >= 0; i--) {
    if (!/(\d{4})\s*$/.test(String(shs[i].getName()))) continue;
    var grid = shs[i].getDataRange().getValues();
    for (var r = 0; r < grid.length; r++) {
      var n = clean_(grid[r] && grid[r][0]);
      if (n && n.toLowerCase() === want) return n;
    }
  }
  return '';
}

/* ---------- importing accounts from a file ----------
   The rows arrive already read on the page: the file itself never reaches the
   spreadsheet, the properties or anywhere else. Each row makes one account; the
   password is turned into the same fingerprint a session uses, so what is kept
   can never be read back. Nothing in the answer ever contains a password. */

function empOf_(name) {
  return String(PropertiesService.getScriptProperties().getProperty(EMP_PREFIX + name) || '');
}

/* the managers and the floor managers, with their names as they are written */
function roleLists_() {
  var rows = accounts_(), mlow = gridEditors_(), flow = floorManagers_();
  var mgrs = [], flr = [], i;
  for (i = 0; i < rows.length; i++) {
    var nm = rows[i].name, low = nm.toLowerCase();
    if (mlow.indexOf(low) >= 0) mgrs.push(nm);
    else if (flow.indexOf(low) >= 0) flr.push(nm);
  }
  return { mgrs: mgrs, flr: flr };
}

/* put one account in exactly one role list, and keep a manager on the grid */
function putRole_(name, role) {
  var rows = accounts_(), low = String(name).toLowerCase(), real = '', i, j;
  for (i = 0; i < rows.length; i++) {
    if (rows[i].name.toLowerCase() === low) { real = rows[i].name; break; }
  }
  if (!real) return false;
  var lists = roleLists_();
  var mgrs = lists.mgrs.filter(function (n) { return n !== real; });
  var flr = lists.flr.filter(function (n) { return n !== real; });
  if (role === 'manager') mgrs.push(real);
  if (role === 'floor') flr.push(real);
  var props = PropertiesService.getScriptProperties();
  props.setProperty(gKey_(GRID_EDITORS_KEY), mgrs.join(', '));
  props.setProperty(gKey_(FLOOR_KEY), flr.join(', '));
  var held = clean_(String(props.getProperty(GRID_ACCOUNT_KEY) || ''));
  var keeps = false;
  for (j = 0; j < mgrs.length; j++) {
    if (mgrs[j].toLowerCase() === held.toLowerCase()) keeps = true;
  }
  if (!keeps) props.setProperty(GRID_ACCOUNT_KEY, mgrs.length ? mgrs[0] : '');
  return true;
}

/* one row's role, or '' when it is not a role we know */
function importRole_(v) {
  var s = clean_(v).toLowerCase();
  if (!s || s === 'user' || s === 'employee' || s === 'staff' || s === 'normal') return 'user';
  if (s === 'manager' || s === 'mgr' || s === 'admin') return 'manager';
  if (s === 'floor' || s === 'floor manager' || s === 'floor_manager' || s === 'supervisor' || s === 'sup') return 'floor';
  return '';
}

function importAccounts_(p, who) {
  if (!canEditGrid_(who)) {
    return { ok: false, error: 'only the designated account can import accounts' };
  }
  var raw = String(p.rows === null || p.rows === undefined ? '' : p.rows);
  if (!raw) return { ok: false, error: 'nothing to import' };
  var rows;
  try {
    rows = JSON.parse(raw);
  } catch (err) {
    return { ok: false, error: 'the rows did not arrive in one piece' };
  }
  if (!rows || !rows.length) return { ok: false, error: 'nothing to import' };
  if (rows.length > 200) return { ok: false, error: 'up to 200 rows at a time' };

  var props = PropertiesService.getScriptProperties();
  var seen = {}, out = [], made = 0, skipped = 0, refused = 0, i;
  var existing = accounts_();
  for (i = 0; i < existing.length; i++) seen[existing[i].name.toLowerCase()] = 1;

  function no(line, name, why) {
    refused++;
    out.push({ line: line, name: name, what: 'refused', why: why });
  }

  for (i = 0; i < rows.length; i++) {
    var r = rows[i] || {};
    var line = i + 2;
    var name = clean_(r.name).slice(0, 40);
    var pass = String(r.pass === null || r.pass === undefined ? '' : r.pass).replace(/^\s+/, '').replace(/\s+$/, '');
    var emp = clean_(r.emp).slice(0, 20);
    var daysRaw = clean_(r.days);
    if (!name) { no(line, '', 'no name'); continue; }
    if (name.indexOf(',') >= 0) { no(line, name, 'the name has a comma in it'); continue; }
    /* a name that is already there is skipped whatever else the row says */
    if (seen[name.toLowerCase()]) {
      skipped++;
      out.push({ line: line, name: name, what: 'skipped', why: 'that account is already there' });
      continue;
    }
    if (!pass) { no(line, name, 'no password'); continue; }
    if (pass.length < 6) { no(line, name, 'the password is shorter than 6'); continue; }
    var role = importRole_(r.role);
    if (!role) { no(line, name, 'unknown role: ' + clean_(r.role)); continue; }
    var cap = null;
    if (daysRaw !== '') {
      cap = parseInt(daysRaw, 10);
      if (!isFinite(cap) || cap < 0 || cap > 366) {
        no(line, name, 'leave days must be a number from 0 to 366');
        continue;
      }
    }
    props.setProperty(acctKey_(name), fp_(name, pass));
    inheritSub_(name);
    if (emp) props.setProperty(EMP_PREFIX + name, emp);
    if (cap !== null) leaveEntSet_(name, cap);
    putRole_(name, role);
    seen[name.toLowerCase()] = 1;
    made++;
    out.push({
      line: line, name: name, what: 'created',
      why: role === 'manager' ? 'Manager' : (role === 'floor' ? 'Floor manager' : 'User')
    });
  }
  return { ok: true, made: made, skipped: skipped, refused: refused, rows: out };
}

/* v18: editing an account from the Team tab. Rename and/or set a new password.
   The password is stored as a fingerprint, never echoed, and every session of the
   old name ends. Deleting is not here yet. */
function setAccount_(p, who) {
  if (!isGridEditor_(who)) return { ok: false, error: 'only a manager can change an account' };
  var name = clean_(p.name);
  var rows = accounts_(), hit = null, i;
  for (i = 0; i < rows.length; i++) {
    if (rows[i].name.toLowerCase() === name.toLowerCase()) { hit = rows[i]; break; }
  }
  if (!hit) return { ok: false, error: 'there is no account called ' + (name || '(none)') };
  var real = hit.name;
  var newName = clean_(p.newname);
  var pass = String(p.pass === null || p.pass === undefined ? '' : p.pass);
  if (!newName && !pass) return { ok: false, error: 'nothing to change' };
  if (pass && pass.length < 6) return { ok: false, error: 'the password is shorter than 6' };
  var props = PropertiesService.getScriptProperties();
  var out = { ok: true, name: real, renamed: false, pass: false };

  if (newName && newName !== real) {
    if (newName.indexOf(',') >= 0) return { ok: false, error: 'the name cannot have a comma in it' };
    if (newName.length > 40) return { ok: false, error: 'that name is too long' };
    for (i = 0; i < rows.length; i++) {
      if (rows[i].name.toLowerCase() === newName.toLowerCase()) {
        return { ok: false, error: 'there is already an account called ' + newName };
      }
    }
    /* the account, its employee number and its leave days move with the name */
    props.setProperty(acctKey_(newName), hit.pass);
    var emp = String(props.getProperty(EMP_PREFIX + real) || '');
    if (emp) {
      props.setProperty(EMP_PREFIX + newName, emp);
      props.deleteProperty(EMP_PREFIX + real);
    }
    var caps = entMap_(), hadCap = false, capVal = null;
    for (var k in caps) {
      if (!caps.hasOwnProperty(k)) continue;
      if (String(k).toLowerCase() === real.toLowerCase()) { hadCap = true; capVal = caps[k]; delete caps[k]; }
    }
    if (hadCap) {
      caps[newName] = capVal;
      props.setProperty(LEAVE_ENT_KEY, JSON.stringify(caps));
    }
    /* the role lists and the grid account follow the rename */
    var mlow = gridEditors_().slice(), flow = floorManagers_().slice();
    var keepM = [], keepF = [], j;
    for (j = 0; j < mlow.length; j++) keepM.push(String(mlow[j]).toLowerCase() === real.toLowerCase() ? newName : mlow[j]);
    for (j = 0; j < flow.length; j++) keepF.push(String(flow[j]).toLowerCase() === real.toLowerCase() ? newName : flow[j]);
    props.setProperty(gKey_(GRID_EDITORS_KEY), keepM.join(', '));
    props.setProperty(gKey_(FLOOR_KEY), keepF.join(', '));
    if (String(gridAccount_() || '').toLowerCase() === real.toLowerCase()) {
      props.setProperty(GRID_ACCOUNT_KEY, newName);
    }
    /* the leave store remembers the account name, not the sheet name */
    var lrows = readLeave_(), changed = false;
    for (j = 0; j < lrows.length; j++) {
      if (String(lrows[j].name).toLowerCase() === real.toLowerCase()) {
        lrows[j].name = newName;
        changed = true;
      }
    }
    if (changed) saveLeave_(lrows);
    /* the password hash is salted with the name it was made with: keep that salt
       so the same password still works under the new name */
    var salt = String(saltRead_(props, real) || real);
    props.setProperty(saltKey_(newName), salt);
    props.deleteProperty(saltKey_(real));
    props.deleteProperty('hsalt_' + real);
    /* the linked sheet name belongs to the account, so it moves with the rename */
    var lk = String(props.getProperty('link_' + real) || '');
    if (lk) { props.setProperty('link_' + newName, lk); props.deleteProperty('link_' + real); }
    /* the old name stops working, and its sessions end */
    dropTokens_(real);
    props.deleteProperty(acctKey_(real));
    out.name = newName;
    out.renamed = true;
  }

  if (pass) {
    props.setProperty(acctKey_(out.name), fp_(out.name, pass));
    props.setProperty(saltKey_(out.name), out.name);
    dropTokens_(out.name);
    out.pass = true;
  }
  if (!out.renamed && !out.pass) return { ok: false, error: 'nothing to change' };
  return out;
}

/* ---------------------------------------------------------------- linked sheet name
   An account and a name in the month sheets are not always spelled the same. The
   link is a setting per account: the linked name is what the app reads for that
   person's details, balance, requests and the V on their row. With no link the
   account keeps matching by its own name, as it did before. */
var LINK_PREFIX = 'link_';

function sheetLink_(name) {
  var nm = realName_(name) || String(name || '');
  if (!nm) return '';
  return clean_(String(PropertiesService.getScriptProperties().getProperty(LINK_PREFIX + nm) || ''));
}

/* every name written in the month sheets, for the picker on the Team tab.
   Reading every tab on every team open is what made the call time out, so the
   list is built from column A only and kept in script properties. It is rebuilt
   when the set of month tabs changes, when it is older than the ttl, or when a
   change that can add a name (an import) drops it. */
var SHEET_NAMES_KEY = 'sheet_names_v1';
var SHEET_NAMES_TTL = 6 * 60 * 60 * 1000;
var __sheetNames = null;

function monthTabs_() {
  var shs = [], out = [], i;
  try { shs = ss_().getSheets(); } catch (err) { shs = []; }
  for (i = 0; i < shs.length; i++) {
    var nm = String(shs[i].getName());
    if (/(\d{4})\s*$/.test(nm)) out.push(nm);
  }
  return out;
}

function sheetNamesNow_() {
  var shs = [], out = [], seen = {}, i, r;
  try { shs = ss_().getSheets(); } catch (err) { shs = []; }
  for (i = 0; i < shs.length; i++) {
    if (!/(\d{4})\s*$/.test(String(shs[i].getName()))) continue;
    var last = 0;
    try { last = shs[i].getLastRow(); } catch (err) { last = 0; }
    if (!last) continue;
    /* column A only: the names live there, and the grid beside it is what made
       the whole-range read slow */
    var col = shs[i].getRange(1, 1, last, 1).getValues();
    for (r = 0; r < col.length; r++) {
      var n = clean_(col[r] && col[r][0]);
      if (!n || n.toLowerCase() === 'name' || seen[n.toLowerCase()]) continue;
      seen[n.toLowerCase()] = 1;
      out.push(n);
    }
  }
  out.sort(function (a, b) { return String(a).toLowerCase() < String(b).toLowerCase() ? -1 : 1; });
  return out;
}

function sheetNames_(fresh) {
  if (!fresh && __sheetNames) return __sheetNames;
  var props = PropertiesService.getScriptProperties();
  var tabs = monthTabs_().join('|');
  if (!fresh) {
    var raw = String(props.getProperty(SHEET_NAMES_KEY) || '');
    if (raw) {
      try {
        var c = JSON.parse(raw);
        if (c && c.tabs === tabs && c.names && c.names.length && (new Date().getTime() - (c.at || 0)) < SHEET_NAMES_TTL) {
          __sheetNames = c.names;
          return __sheetNames;
        }
      } catch (err) {}
    }
  }
  __sheetNames = sheetNamesNow_();
  try {
    props.setProperty(SHEET_NAMES_KEY, JSON.stringify({ at: new Date().getTime(), tabs: tabs, names: __sheetNames }));
  } catch (err) {}
  return __sheetNames;
}

/* a change that can add a name (an import, a new month tab) drops the list */
function dropSheetNames_() {
  __sheetNames = null;
  try { PropertiesService.getScriptProperties().deleteProperty(SHEET_NAMES_KEY); } catch (err) {}
}

/* link one account to one sheet name, or clear the link. Managers only. */
function setLink_(p, who) {
  if (!isGridEditor_(who)) return { ok: false, error: 'only a manager can change this' };
  var nm = realName_(clean_(p.name));
  if (!nm) return { ok: false, error: 'there is no account called ' + (clean_(p.name) || '(none)') };
  var props = PropertiesService.getScriptProperties();
  var want = clean_(p.sheet);
  if (!want) {
    props.deleteProperty(LINK_PREFIX + nm);
    return { ok: true, name: nm, link: '', person: personOf_(nm) || nm };
  }
  var real = realPerson_(want);
  if (!real) return { ok: false, error: 'there is no one called ' + want + ' in the month sheets' };
  props.setProperty(LINK_PREFIX + nm, real);
  return { ok: true, name: nm, link: real, person: personOf_(nm) || nm };
}

/* delete one account. The account in the current session cannot be deleted, and
   the last manager cannot be deleted, so the app is never left with nobody who
   can manage accounts. Everything the account owned goes with it. */
function delAccount_(p, who) {
  if (!isGridEditor_(who)) return { ok: false, error: 'only a manager can delete an account' };
  var nm = realName_(clean_(p.name));
  if (!nm) return { ok: false, error: 'there is no account called ' + (clean_(p.name) || '(none)') };
  var low = nm.toLowerCase();
  if (low === String(who).toLowerCase()) {
    return { ok: false, error: 'the account you are signed in with cannot be deleted' };
  }
  var mgrs = gridEditors_(), others = [], i;
  for (i = 0; i < mgrs.length; i++) if (mgrs[i] !== low) others.push(mgrs[i]);
  if (mgrs.indexOf(low) >= 0 && !others.length) {
    return { ok: false, error: 'the last manager cannot be deleted' };
  }
  var props = PropertiesService.getScriptProperties();
  if (String(gridAccount_()).toLowerCase() === low) props.deleteProperty(GRID_ACCOUNT_KEY);
  props.deleteProperty(acctKey_(nm));
  props.deleteProperty('acct_' + nm);
  props.deleteProperty(EMP_PREFIX + nm);
  props.deleteProperty(saltKey_(nm));
  props.deleteProperty('hsalt_' + nm);
  props.deleteProperty(LINK_PREFIX + nm);
  props.deleteProperty('lastin_' + nm);
  props.deleteProperty('prevlogin_' + nm);
  dropTokens_(nm);
  var map = entMap_(), k;
  for (k in map) {
    if (map.hasOwnProperty(k) && String(k).toLowerCase() === low) delete map[k];
  }
  props.setProperty(LEAVE_ENT_KEY, JSON.stringify(map));
  var fl = floorManagers_(), mOut = [], fOut = [], j;
  for (j = 0; j < mgrs.length; j++) if (mgrs[j] !== low) mOut.push(mgrs[j]);
  for (j = 0; j < fl.length; j++) if (fl[j] !== low) fOut.push(fl[j]);
  props.setProperty(gKey_(GRID_EDITORS_KEY), mOut.join(','));
  props.setProperty(gKey_(FLOOR_KEY), fOut.join(','));
  return { ok: true, name: nm, owner: gridAccount_(), managers: gridEditors_() };
}

/* an import can bring new people into the month sheets */
function afterImport_() {
  dropSheetNames_();
}

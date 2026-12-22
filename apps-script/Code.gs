/**
 * Google Apps Script for Contacts Manager web app.
 *
 * Deploy:
 * 1. Open the spreadsheet → Extensions → Apps Script.
 * 2. Replace Code.gs with this file (keep your APP_PASSWORD if you already have one).
 * 3. Add header in row 1 column I: "Expiration Date" (optional but recommended).
 * 4. Deploy → New deployment → Web app → Execute as: Me → Who has access: Anyone.
 * 5. Paste the new /exec URL into index.html scriptURL if it changes.
 *
 * Column layout (sheet tab "data"):
 * A Username | B Password | C Email | D Phone | E Server/PANEL | F AutoPay | G Notes | H Helper (legacy) | I Expiration
 *
 * App users are stored in Script Properties (hashed), not in the spreadsheet.
 * The ActivityLog sheet is append-only. The web app has no edit or delete for it.
 * The first admin is username "Admin" with password DEFAULT_ADMIN_PASSWORD
 * (the same unlock password already used by the web app) until an admin changes it.
 */

const SHEET_NAME = 'data';
const ACTIVITY_SHEET_NAME = 'ActivityLog';
const USERS_PROP = 'APP_USERS_V1';
/** Must match the password the web app sends as the script gate (index.html APP_GATE_PASSWORD). */
const APP_PASSWORD = 'REPLACE_WITH_YOUR_APP_PASSWORD';
/** Initial Admin account password. Matches the existing unlock password in index.html. */
const DEFAULT_ADMIN_PASSWORD = 'Google#2020';
const ACTIVITY_TZ = 'America/Chicago';

function doPost(e) {
  try {
    const p = (e && e.parameter) ? e.parameter : {};
    if (String(p.password || '') !== APP_PASSWORD) {
      return textOut('Unauthorized');
    }

    const action = String(p.action || '').toLowerCase();

    if (action === 'login') return jsonOut(loginUser_(p));
    if (action === 'listusers') return jsonOut(listUsers_(p));
    if (action === 'adduser') return jsonOut(addUser_(p));
    if (action === 'deleteuser') return jsonOut(deleteUser_(p));
    if (action === 'setpassword') return jsonOut(setUserPassword_(p));
    if (action === 'log') return jsonOut(logClientActivity_(p));
    if (action === 'listactivity') return jsonOut(listActivity_(p));
    if (action === 'exportbackup') return jsonOut(exportBackup_(p));
    if (action === 'analyticsdata') return jsonOut(getAnalyticsData_(p));
    if (action === 'editactivity' || action === 'deleteactivity' || action === 'clearactivity') {
      return jsonOut({ ok: false, error: 'Activity records cannot be edited or deleted.' });
    }

    const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SHEET_NAME);
    if (!sh) return textOut('Error: sheet not found');

    if (action === 'add') {
      var addExtendPeriod = String(p.extendPeriod || '').trim().toLowerCase();
      if (addExtendPeriod) {
        var addCalc = calculateExtendedExpiration_(p.baseExpirationDate, addExtendPeriod);
        if (!addCalc.ok) return jsonOut(addCalc);
        sh.appendRow(buildRow_(sh, p, null, addCalc.expirationDate));
        return jsonOut({
          ok: true,
          expirationDate: addCalc.expirationDate,
          status: addCalc.status,
          previousExpiration: addCalc.previousExpiration,
          previousStatus: addCalc.previousStatus,
          baseDate: addCalc.baseDate
        });
      }
      sh.appendRow(buildRow_(sh, p, null));
      return textOut('OK');
    }

    if (action === 'edit') {
      const row = Number(p.row);
      if (!isFinite(row) || row < 2) return textOut('Error: invalid row');
      var editExtendPeriod = String(p.extendPeriod || '').trim().toLowerCase();
      if (editExtendPeriod) {
        if (row > sh.getLastRow()) return jsonOut({ ok: false, error: 'Error: invalid row' });
        var existingRow = sh.getRange(row, 1, 1, 9).getValues()[0];
        var editCalc = calculateExtendedExpiration_(existingRow[8], editExtendPeriod);
        if (!editCalc.ok) return jsonOut(editCalc);
        var extendedOut = buildRow_(sh, p, row, editCalc.expirationDate, existingRow);
        sh.getRange(row, 1, 1, extendedOut.length).setValues([extendedOut]);
        return jsonOut({
          ok: true,
          row: row,
          expirationDate: editCalc.expirationDate,
          status: editCalc.status,
          previousExpiration: editCalc.previousExpiration,
          previousStatus: editCalc.previousStatus,
          baseDate: editCalc.baseDate
        });
      }
      const out = buildRow_(sh, p, row);
      sh.getRange(row, 1, 1, out.length).setValues([out]);
      return textOut('OK');
    }

    if (action === 'extend') {
      const row = Number(p.row);
      if (!isFinite(row) || row < 2 || row > sh.getLastRow()) {
        return jsonOut({ ok: false, error: 'Error: invalid row' });
      }
      var period = String(p.extendPeriod || p.period || '').trim().toLowerCase();
      var currentExp = sh.getRange(row, 9).getValue();
      var calc = calculateExtendedExpiration_(currentExp, period);
      if (!calc.ok) return jsonOut(calc);
      sh.getRange(row, 9).setValue(calc.expirationDate);
      return jsonOut({
        ok: true,
        row: row,
        expirationDate: calc.expirationDate,
        status: calc.status,
        previousExpiration: calc.previousExpiration,
        previousStatus: calc.previousStatus,
        baseDate: calc.baseDate
      });
    }

    if (action === 'delete') {
      const row = Number(p.row);
      if (!isFinite(row) || row < 2) return textOut('Error: invalid row');
      sh.deleteRow(row);
      return textOut('OK');
    }

    return textOut('Error: unknown action');
  } catch (err) {
    return textOut('Error: ' + err);
  }
}

function buildRow_(sh, p, existingRowNum, expirationOverride, existingRowValues) {
  var helper = '';
  if (existingRowNum) {
    var prev = existingRowValues || sh.getRange(existingRowNum, 1, 1, 9).getValues()[0];
    helper = prev[7] != null ? String(prev[7]) : '';
  }

  var expirationVal = expirationOverride !== undefined
    ? normalizeExpiration_(expirationOverride)
    : normalizeExpiration_(p.expirationDate);

  return [
    String(p.username || ''),
    String(p.passwordField || ''),
    String(p.email || ''),
    String(p.phone || ''),
    String(p.server || ''),
    String(p.autoPay || ''),
    String(p.notes || ''),
    helper,
    expirationVal
  ];
}

function getExpirationTz_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss && ss.getSpreadsheetTimeZone) {
      var sheetTz = ss.getSpreadsheetTimeZone();
      if (sheetTz) return sheetTz;
    }
  } catch (err) {}
  return Session.getScriptTimeZone() || ACTIVITY_TZ;
}

function isValidYmd_(year, month, day) {
  if (!isFinite(year) || !isFinite(month) || !isFinite(day)) return false;
  if (month < 1 || month > 12 || day < 1 || day > 31) return false;
  var dt = new Date(Date.UTC(year, month - 1, day));
  return (
    dt.getUTCFullYear() === year &&
    dt.getUTCMonth() + 1 === month &&
    dt.getUTCDate() === day
  );
}

function parseYmdParts_(val) {
  if (val == null || val === '') return null;
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return null;
    var formatted = Utilities.formatDate(val, getExpirationTz_(), 'yyyy-MM-dd');
    return parseYmdParts_(formatted);
  }
  if (typeof val === 'number' && isFinite(val) && val >= 20000 && val <= 60000) {
    var serialDate = new Date(Math.round((val - 25569) * 86400 * 1000));
    return {
      year: serialDate.getUTCFullYear(),
      month: serialDate.getUTCMonth() + 1,
      day: serialDate.getUTCDate()
    };
  }
  var s = String(val).trim();
  if (!s) return null;

  var iso = s.match(/^(\d{4})-(\d{1,2})-(\d{1,2})(?:$|[T\s])/);
  if (iso) {
    var y = Number(iso[1]);
    var m = Number(iso[2]);
    var d = Number(iso[3]);
    return isValidYmd_(y, m, d) ? { year: y, month: m, day: d } : null;
  }

  var slash = s.match(/^(\d{1,2})\/(\d{1,2})\/(\d{4})$/);
  if (slash) {
    var sm = Number(slash[1]);
    var sd = Number(slash[2]);
    var sy = Number(slash[3]);
    return isValidYmd_(sy, sm, sd) ? { year: sy, month: sm, day: sd } : null;
  }

  var parsed = new Date(s);
  if (isNaN(parsed.getTime())) return null;
  return parseYmdParts_(Utilities.formatDate(parsed, getExpirationTz_(), 'yyyy-MM-dd'));
}

function formatYmd_(parts) {
  if (!parts) return '';
  var y = String(parts.year);
  var m = (parts.month < 10 ? '0' : '') + parts.month;
  var d = (parts.day < 10 ? '0' : '') + parts.day;
  return y + '-' + m + '-' + d;
}

function todayYmdParts_() {
  return parseYmdParts_(Utilities.formatDate(new Date(), getExpirationTz_(), 'yyyy-MM-dd'));
}

function compareYmd_(a, b) {
  if (a.year !== b.year) return a.year - b.year;
  if (a.month !== b.month) return a.month - b.month;
  return a.day - b.day;
}

function isValidExtensionPeriod_(code) {
  return (
    code === '24h' ||
    code === '48h' ||
    code === '1w' ||
    code === '2w' ||
    code === '1m' ||
    code === '3m' ||
    code === '6m' ||
    code === '1y'
  );
}

function addCalendarDays_(parts, days) {
  var dt = new Date(Date.UTC(parts.year, parts.month - 1, parts.day + days));
  return {
    year: dt.getUTCFullYear(),
    month: dt.getUTCMonth() + 1,
    day: dt.getUTCDate()
  };
}

function addCalendarMonths_(parts, months) {
  var totalMonths = parts.year * 12 + (parts.month - 1) + months;
  var targetYear = Math.floor(totalMonths / 12);
  var targetMonthIndex = ((totalMonths % 12) + 12) % 12;
  var daysInTargetMonth = new Date(Date.UTC(targetYear, targetMonthIndex + 1, 0)).getUTCDate();
  var targetDay = Math.min(parts.day, daysInTargetMonth);
  return {
    year: targetYear,
    month: targetMonthIndex + 1,
    day: targetDay
  };
}

function addExtensionPeriod_(baseParts, code) {
  switch (code) {
    case '24h': return addCalendarDays_(baseParts, 1);
    case '48h': return addCalendarDays_(baseParts, 2);
    case '1w':  return addCalendarDays_(baseParts, 7);
    case '2w':  return addCalendarDays_(baseParts, 14);
    case '1m':  return addCalendarMonths_(baseParts, 1);
    case '3m':  return addCalendarMonths_(baseParts, 3);
    case '6m':  return addCalendarMonths_(baseParts, 6);
    case '1y':  return addCalendarMonths_(baseParts, 12);
    default:    return null;
  }
}

function calculateExtendedExpiration_(existingExpirationVal, periodCode, nowParts) {
  var code = String(periodCode || '').trim().toLowerCase();
  if (!isValidExtensionPeriod_(code)) {
    return { ok: false, error: 'Invalid extension period: ' + code };
  }
  var today = nowParts || todayYmdParts_();
  var existing = parseYmdParts_(existingExpirationVal);
  var isActive = !!(existing && compareYmd_(existing, today) >= 0);
  var baseParts = isActive ? existing : today;
  var nextParts = addExtensionPeriod_(baseParts, code);
  if (!nextParts) {
    return { ok: false, error: 'Invalid extension period: ' + code };
  }
  var nextYmd = formatYmd_(nextParts);
  var nextStatus = compareYmd_(nextParts, today) >= 0 ? 'Active' : 'Expired';
  return {
    ok: true,
    previousExpiration: existing ? formatYmd_(existing) : '',
    previousStatus: existing ? (isActive ? 'Active' : 'Expired') : 'None',
    baseDate: formatYmd_(baseParts),
    expirationDate: nextYmd,
    status: nextStatus
  };
}

function normalizeExpiration_(val) {
  if (val == null || String(val).trim() === '') return '';
  var parts = parseYmdParts_(val);
  if (parts) return formatYmd_(parts);
  return String(val).trim();
}

function textOut(msg) {
  return ContentService.createTextOutput(msg).setMimeType(ContentService.MimeType.TEXT);
}

function jsonOut(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj)).setMimeType(ContentService.MimeType.JSON);
}

function hashPassword_(password, salt) {
  var bytes = Utilities.computeDigest(
    Utilities.DigestAlgorithm.SHA_256,
    String(salt) + ':' + String(password),
    Utilities.Charset.UTF_8
  );
  return Utilities.base64Encode(bytes);
}

function withUserLock_(fn) {
  var lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    return fn();
  } finally {
    lock.releaseLock();
  }
}

function readUserRecords_() {
  var raw = PropertiesService.getScriptProperties().getProperty(USERS_PROP);
  if (!raw) return [];
  try {
    var list = JSON.parse(raw);
    return Array.isArray(list) ? list : [];
  } catch (err) {
    return [];
  }
}

function writeUserRecords_(list) {
  PropertiesService.getScriptProperties().setProperty(USERS_PROP, JSON.stringify(list));
}

function ensureAdminUser_() {
  return withUserLock_(function () {
    var list = readUserRecords_();
    var hasAdmin = false;
    for (var i = 0; i < list.length; i++) {
      if (list[i] && String(list[i].role) === 'admin') hasAdmin = true;
    }
    if (!hasAdmin) {
      var salt = Utilities.getUuid();
      list.push({
        username: 'Admin',
        salt: salt,
        hash: hashPassword_(DEFAULT_ADMIN_PASSWORD, salt),
        role: 'admin'
      });
      writeUserRecords_(list);
    }
    return list;
  });
}

function findUser_(list, username) {
  var key = String(username || '').trim().toLowerCase();
  if (!key) return -1;
  for (var i = 0; i < list.length; i++) {
    if (list[i] && String(list[i].username || '').trim().toLowerCase() === key) return i;
  }
  return -1;
}

function signToken_(username, role) {
  var exp = Date.now() + 14 * 24 * 60 * 60 * 1000;
  var payload = String(username) + '\n' + String(role) + '\n' + exp;
  var body = Utilities.base64EncodeWebSafe(payload);
  var sig = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, APP_PASSWORD));
  return body + '.' + sig;
}

function verifyToken_(token) {
  var raw = String(token || '');
  var dot = raw.indexOf('.');
  if (dot < 1) return null;
  var body = raw.slice(0, dot);
  var sig = raw.slice(dot + 1);
  var payload = Utilities.newBlob(Utilities.base64DecodeWebSafe(body)).getDataAsString();
  var expected = Utilities.base64EncodeWebSafe(Utilities.computeHmacSha256Signature(payload, APP_PASSWORD));
  if (expected !== sig) return null;
  var bits = payload.split('\n');
  if (bits.length < 3) return null;
  if (Number(bits[2]) < Date.now()) return null;
  if (bits[1] !== 'admin' && bits[1] !== 'user') return null;
  return { username: bits[0], role: bits[1] };
}

function requireSession_(p) {
  return verifyToken_(p.token);
}

function requireAdmin_(p) {
  var session = verifyToken_(p.token);
  if (!session || session.role !== 'admin') return null;
  return session;
}

function cleanActivityLine_(line, maxLen) {
  return String(line || '').replace(/[\r\n]+/g, ' ').replace(/\s+/g, ' ').trim().slice(0, maxLen || 400);
}

function parseActivityDetail_(detail) {
  var rawLines = String(detail || '').split(/\r?\n/);
  var summary = '';
  var changes = [];
  for (var i = 0; i < rawLines.length; i++) {
    var cleaned = cleanActivityLine_(rawLines[i], 400);
    if (!cleaned) continue;
    if (!summary) {
      summary = cleaned.slice(0, 300);
    } else {
      changes.push(cleaned.replace(/^[-•]\s*/, ''));
    }
  }
  return { summary: summary, changes: changes };
}

function formatActivityWhen_(date) {
  var datePart = Utilities.formatDate(date, ACTIVITY_TZ, 'MMMM d, yyyy');
  var timePart = Utilities.formatDate(date, ACTIVITY_TZ, 'h:mm:ss a');
  return datePart + ', at ' + timePart;
}

function getActivitySheet_() {
  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var sh = ss.getSheetByName(ACTIVITY_SHEET_NAME);
  if (!sh) {
    sh = ss.insertSheet(ACTIVITY_SHEET_NAME);
  }
  if (sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, 3).setValues([['Timestamp', 'Actor', 'Activity']]);
    sh.setFrozenRows(1);
  }
  protectActivitySheet_(sh);
  return sh;
}

function protectActivitySheet_(sh) {
  try {
    var protections = sh.getProtections(SpreadsheetApp.ProtectionType.SHEET);
    if (protections && protections.length) return;
    var p = sh.protect();
    p.setDescription('Activity records cannot be edited or deleted in the app');
    p.setWarningOnly(false);
    if (p.canDomainEdit()) p.setDomainEdit(false);
    var me = Session.getEffectiveUser();
    p.addEditor(me);
    var editors = p.getEditors();
    for (var i = 0; i < editors.length; i++) {
      var email = editors[i].getEmail();
      if (email && me.getEmail() && email !== me.getEmail()) p.removeEditor(editors[i]);
    }
  } catch (err) {
    // Protection is extra. The web app still has no edit or delete action.
  }
}

function appendActivity_(actor, detail, extraChanges) {
  var parsed = parseActivityDetail_(detail);
  var summary = parsed.summary;
  if (!summary) return;
  var changes = parsed.changes.slice();
  if (Array.isArray(extraChanges)) {
    for (var i = 0; i < extraChanges.length; i++) {
      var item = cleanActivityLine_(extraChanges[i], 400).replace(/^[-•]\s*/, '');
      if (item) changes.push(item);
    }
  }
  var who = cleanActivityLine_(actor, 80) || 'Unknown';
  var when = new Date();
  var header = who + ' ' + summary + ' on ' + formatActivityWhen_(when) + (changes.length ? ':' : '.');
  var sentence = changes.length ? (header + '\n- ' + changes.join('\n- ')) : header;
  if (sentence.length > 4000) sentence = sentence.slice(0, 3997) + '...';
  var sh = getActivitySheet_();
  sh.appendRow([when.getTime(), who, sentence]);
}

function loginUser_(p) {
  var username = String(p.username || '').trim();
  var userPassword = String(p.userPassword || '');
  if (!username || !userPassword) {
    return { ok: false, error: 'Enter your username and password.' };
  }
  var list = ensureAdminUser_();
  var idx = findUser_(list, username);
  if (idx === -1) return { ok: false, error: 'Incorrect username or password' };
  var user = list[idx];
  if (hashPassword_(userPassword, user.salt) !== user.hash) {
    return { ok: false, error: 'Incorrect username or password' };
  }
  var role = user.role === 'admin' ? 'admin' : 'user';
  appendActivity_(user.username, 'logged in', [
    'Role: ' + (role === 'admin' ? 'Admin' : 'User') + '.'
  ]);
  return {
    ok: true,
    username: user.username,
    role: role,
    token: signToken_(user.username, role)
  };
}

function listUsers_(p) {
  if (!requireAdmin_(p)) return { ok: false, error: 'Only the Admin can view users.' };
  var list = ensureAdminUser_();
  var users = [];
  for (var i = 0; i < list.length; i++) {
    if (!list[i] || !list[i].username) continue;
    users.push({
      username: list[i].username,
      role: list[i].role === 'admin' ? 'admin' : 'user'
    });
  }
  return { ok: true, users: users };
}

function validNewUsername_(username) {
  var name = String(username || '').trim();
  if (!name) return 'Username is required.';
  if (name.length > 80) return 'Username is too long.';
  if (/[\r\n]/.test(name)) return 'Username cannot contain line breaks.';
  return '';
}

function addUser_(p) {
  var admin = requireAdmin_(p);
  if (!admin) return { ok: false, error: 'Only the Admin can add users.' };
  var username = String(p.username || '').trim();
  var userPassword = String(p.userPassword || '');
  var nameError = validNewUsername_(username);
  if (nameError) return { ok: false, error: nameError };
  if (!userPassword) return { ok: false, error: 'Password is required.' };
  if (username.toLowerCase() === 'admin') return { ok: false, error: 'That username is reserved.' };

  var created = withUserLock_(function () {
    var list = readUserRecords_();
    if (findUser_(list, username) !== -1) return { ok: false, error: 'That username already exists.' };
    var salt = Utilities.getUuid();
    list.push({
      username: username,
      salt: salt,
      hash: hashPassword_(userPassword, salt),
      role: 'user'
    });
    writeUserRecords_(list);
    return { ok: true };
  });
  if (created.ok) {
    appendActivity_(admin.username, 'created app user ' + username, [
      'Username: Added as ' + username + '.',
      'Role: Set to User.',
      'Password: Set (hidden).'
    ]);
  }
  return created;
}

function deleteUser_(p) {
  var admin = requireAdmin_(p);
  if (!admin) return { ok: false, error: 'Only the Admin can delete users.' };
  var username = String(p.username || '').trim();
  if (!username) return { ok: false, error: 'Username is required.' };

  var removed = withUserLock_(function () {
    var list = readUserRecords_();
    var idx = findUser_(list, username);
    if (idx === -1) return { ok: false, error: 'User not found.' };
    if (list[idx].role === 'admin') return { ok: false, error: 'The Admin account cannot be deleted.' };
    var removedName = list[idx].username;
    list.splice(idx, 1);
    writeUserRecords_(list);
    return { ok: true, username: removedName };
  });
  if (removed.ok) {
    appendActivity_(admin.username, 'deleted app user ' + removed.username, [
      'Username: Removed ' + removed.username + '.',
      'Role: Was User.'
    ]);
  }
  return removed;
}

function setUserPassword_(p) {
  var admin = requireAdmin_(p);
  if (!admin) return { ok: false, error: 'Only the Admin can change passwords.' };
  var username = String(p.username || '').trim();
  var userPassword = String(p.userPassword || '');
  if (!username) return { ok: false, error: 'Username is required.' };
  if (!userPassword) return { ok: false, error: 'Password is required.' };

  var changed = withUserLock_(function () {
    var list = readUserRecords_();
    var idx = findUser_(list, username);
    if (idx === -1) return { ok: false, error: 'User not found.' };
    var salt = Utilities.getUuid();
    list[idx].salt = salt;
    list[idx].hash = hashPassword_(userPassword, salt);
    writeUserRecords_(list);
    return { ok: true, username: list[idx].username };
  });
  if (changed.ok) {
    appendActivity_(admin.username, 'updated app user ' + changed.username, [
      'Password: Updated.'
    ]);
  }
  return changed;
}

function logClientActivity_(p) {
  var session = requireSession_(p);
  if (!session) return { ok: false, error: 'Not signed in.' };
  var parsed = parseActivityDetail_(p.detail);
  if (!parsed.summary) return { ok: false, error: 'Nothing to record.' };
  appendActivity_(session.username, parsed.summary, parsed.changes);
  return { ok: true };
}

function listActivity_(p) {
  if (!requireAdmin_(p)) return { ok: false, error: 'Only the Admin can view activity.' };
  var sh = getActivitySheet_();
  var last = sh.getLastRow();
  if (last < 2) return { ok: true, entries: [] };
  var start = Math.max(2, last - 499);
  var count = last - start + 1;
  var values = sh.getRange(start, 1, count, 3).getValues();
  var entries = [];
  for (var i = values.length - 1; i >= 0; i--) {
    var sentence = String(values[i][2] || '').trim();
    if (sentence) entries.push(sentence);
  }
  return { ok: true, entries: entries };
}

function getBackupTz_() {
  try {
    var ss = SpreadsheetApp.getActiveSpreadsheet();
    if (ss && ss.getSpreadsheetTimeZone) {
      var sheetTz = ss.getSpreadsheetTimeZone();
      if (sheetTz) return sheetTz;
    }
  } catch (err) {}
  return Session.getScriptTimeZone() || ACTIVITY_TZ;
}

function serializeCell_(val, colIndex) {
  if (val == null || val === '') return '';
  if (colIndex === 8) return normalizeExpiration_(val);
  if (val instanceof Date) {
    if (isNaN(val.getTime())) return '';
    return Utilities.formatDate(val, getBackupTz_(), 'yyyy-MM-dd HH:mm:ss');
  }
  return String(val);
}

function exportBackup_(p) {
  var admin = requireAdmin_(p);
  if (!admin) return { ok: false, error: 'Only the Admin can export backups.' };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dataSheet = ss.getSheetByName(SHEET_NAME);
  var dataHeaders = [];
  var dataRows = [];

  if (dataSheet) {
    var lastRow = dataSheet.getLastRow();
    var lastCol = Math.max(9, dataSheet.getLastColumn());
    if (lastRow >= 1) {
      var raw = dataSheet.getRange(1, 1, lastRow, lastCol).getValues();
      for (var c = 0; c < raw[0].length; c++) {
        dataHeaders.push(String(raw[0][c] || ''));
      }
      for (var r = 1; r < raw.length; r++) {
        var rowOut = [];
        for (var j = 0; j < raw[r].length; j++) {
          rowOut.push(serializeCell_(raw[r][j], j));
        }
        dataRows.push({ sheetRow: r + 1, values: rowOut });
      }
    }
  }

  var activityEntries = [];
  var actSheet = ss.getSheetByName(ACTIVITY_SHEET_NAME);
  if (actSheet) {
    var actLast = actSheet.getLastRow();
    if (actLast >= 2) {
      var actVals = actSheet.getRange(2, 1, actLast - 1, 3).getValues();
      for (var a = actVals.length - 1; a >= 0; a--) {
        var ts = Number(actVals[a][0]);
        var actor = String(actVals[a][1] || '').trim();
        var sentence = String(actVals[a][2] || '').trim();
        if (sentence || actor) {
          activityEntries.push({
            timestamp: isFinite(ts) && ts > 0 ? ts : null,
            actor: actor,
            activity: sentence
          });
        }
      }
    }
  }

  var rawUsers = readUserRecords_();
  var users = [];
  var hasAdmin = false;
  for (var u = 0; u < rawUsers.length; u++) {
    if (!rawUsers[u] || !rawUsers[u].username) continue;
    var role = rawUsers[u].role === 'admin' ? 'admin' : 'user';
    if (role === 'admin') hasAdmin = true;
    users.push({ username: String(rawUsers[u].username), role: role });
  }
  if (!hasAdmin) {
    users.unshift({ username: 'Admin', role: 'admin' });
  }

  var additionalSheets = [];
  var allSheets = ss.getSheets();
  for (var s = 0; s < allSheets.length; s++) {
    var sheet = allSheets[s];
    var name = sheet.getName();
    if (name === SHEET_NAME || name === ACTIVITY_SHEET_NAME) continue;
    var sLastRow = sheet.getLastRow();
    var sLastCol = sheet.getLastColumn();
    if (sLastRow < 1 || sLastCol < 1) {
      additionalSheets.push({ name: name, headers: [], rows: [] });
      continue;
    }
    var disp = sheet.getRange(1, 1, sLastRow, sLastCol).getDisplayValues();
    additionalSheets.push({
      name: name,
      headers: disp[0] || [],
      rows: disp.slice(1)
    });
  }

  return {
    ok: true,
    meta: {
      spreadsheetName: ss.getName(),
      timezone: getBackupTz_(),
      activityTimezone: ACTIVITY_TZ,
      sheetName: SHEET_NAME,
      activitySheetName: ACTIVITY_SHEET_NAME,
      exportedBy: admin.username,
      exportedAt: new Date().toISOString()
    },
    dataHeaders: dataHeaders,
    dataRows: dataRows,
    users: users,
    activityLog: activityEntries,
    additionalSheets: additionalSheets
  };
}

function getAnalyticsData_(p) {
  var admin = requireAdmin_(p);
  if (!admin) return { ok: false, error: 'Only the Admin can access Analytics.' };

  var ss = SpreadsheetApp.getActiveSpreadsheet();
  var dataSheet = ss.getSheetByName(SHEET_NAME);
  var dataRows = [];

  if (dataSheet) {
    var lastRow = dataSheet.getLastRow();
    var lastCol = Math.max(9, dataSheet.getLastColumn());
    if (lastRow >= 2) {
      var raw = dataSheet.getRange(2, 1, lastRow - 1, lastCol).getValues();
      for (var r = 0; r < raw.length; r++) {
        var rowOut = [];
        for (var j = 0; j < 9; j++) {
          rowOut.push(serializeCell_(raw[r][j], j));
        }
        dataRows.push({ sheetRow: r + 2, values: rowOut });
      }
    }
  }

  var activityEntries = [];
  var actSheet = ss.getSheetByName(ACTIVITY_SHEET_NAME);
  if (actSheet) {
    var actLast = actSheet.getLastRow();
    if (actLast >= 2) {
      var actVals = actSheet.getRange(2, 1, actLast - 1, 3).getValues();
      for (var a = 0; a < actVals.length; a++) {
        var ts = Number(actVals[a][0]);
        var actor = String(actVals[a][1] || '').trim();
        var sentence = String(actVals[a][2] || '').trim();
        if (sentence || actor) {
          activityEntries.push({
            timestamp: isFinite(ts) && ts > 0 ? ts : null,
            actor: actor,
            activity: sentence
          });
        }
      }
    }
  }

  var rawUsers = readUserRecords_();
  var users = [];
  var hasAdmin = false;
  for (var u = 0; u < rawUsers.length; u++) {
    if (!rawUsers[u] || !rawUsers[u].username) continue;
    var role = rawUsers[u].role === 'admin' ? 'admin' : 'user';
    if (role === 'admin') hasAdmin = true;
    users.push({ username: String(rawUsers[u].username), role: role });
  }
  if (!hasAdmin) {
    users.unshift({ username: 'Admin', role: 'admin' });
  }

  return {
    ok: true,
    meta: {
      spreadsheetName: ss.getName(),
      timezone: getBackupTz_(),
      activityTimezone: ACTIVITY_TZ,
      generatedBy: admin.username,
      generatedAt: new Date().toISOString()
    },
    dataRows: dataRows,
    users: users,
    activityLog: activityEntries
  };
}

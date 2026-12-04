// ═══════════════════════════════════════════════════════════════════
//  SERVICE CHARGE COLLECTION — Apps Script backend
//
//  • Admin picks any open month in the page ("October 2026", "November 2026" …) and enters into it.
//    Normal users are fixed to the newest open month — the server enforces it, not just the page.
//    Every read and every payment goes to the month's own sheet.
//  • Only sheets named exactly "<Month> <Year>" are offered.
//    A sheet renamed to "September 2026 Locked" (or anything else) is
//    LOCKED: it disappears from the picker and the server refuses writes to it.
//  • The incharge only has to give the first columns of a new month sheet (header row 1):
//      SL | Project | Service Charge | Previous Due | Others
//    Previous Due is entered manually by the admin and is not carried forward automatically.
//    Everything else is added by this script, when the first payment of the month is entered:
//  • 1st payment  → new columns "Paid Amount" + "User" + "Total" (to the right of the incharge's columns)
//    2nd payment  → new columns "Paid Amount 2" + "User 2" (added before Total)
//    3rd payment  → "Paid Amount 3" + "User 3" … and so on.
//  • Total = sum of all Paid Amount columns.
//  • The User cell of every payment holds   Name | date time | remarks   — the remarks sit with the person who gave them.
//    (Older sheets that still have a "Remarks" column keep it; it is only read, never written.)
// ═══════════════════════════════════════════════════════════════════

// ── CONFIGURATION ──────────────────────────────────────────────────
const USERS_LIST_SHEET = 'Users';      // column A = name, column "User ID" = the login code
const USER_ID_HEADER   = 'User ID';    // header of the login-code column in the Users sheet
const FIRST_ROW        = 2;            // first project row
const MAX_PAYMENTS     = 8;            // max payments per project (= payment column pairs)
const MAX_AMOUNT       = 10000000;     // sanity limit for one payment
const SESSION_SECS     = 6 * 60 * 60;  // login lasts 6 hours (CacheService maximum)
const MAX_FAILS        = 5;            // wrong User IDs from one device before it is locked
const LOCK_SECS        = 5 * 60;       // lock length: 5 minutes
const GLOBAL_MAX_FAILS = 100;          // safety net: wrong IDs from ALL devices within 10 minutes
const TIME_FORMAT      = 'dd-MMM-yyyy hh:mm a';
const SPARE_PARTS_SHEET = 'Spare Parts';
const LOGIN_LOG_SHEET  = 'Login Log';   // every sign-in is written here (sheet is created automatically)
const LOG_TZ           = 'Asia/Dhaka';  // Bangladesh Standard Time (UTC+6): used for the login log AND the time written next to every payment

const MONTHS = ['january','february','march','april','may','june','july',
                'august','september','october','november','december'];

// ── ENTRY POINT ────────────────────────────────────────────────────
//  The page (index.html) is hosted on GitHub Pages and talks to this script through doPost (a JSON API).
//  doGet is kept as a fallback: if an "index" HTML file exists in this project it is still served;
//  otherwise it just answers "API is running" (also used by the page's connection check: ?ping=1).

/** The ONLY functions the web page may call. Admin helpers (fillUserIds, resetUserId, checkSetup) are NOT here. */
const API_FUNCTIONS = {
  login: login,
  logout: logout,
  getProjects: getProjects,
  getStatus: getStatus,
  submitPayment: submitPayment,
  submitSpareBill: submitSpareBill,
  getAdminData: getAdminData,
  getAdminMonth: getAdminMonth,
  getTeamDashboard: getTeamDashboard,
  getCashLedger: getCashLedger,
  saveCashEntry: saveCashEntry,
  saveBankDeposit: saveBankDeposit
};

function json_(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj === undefined ? { success: true } : obj)).setMimeType(ContentService.MimeType.JSON);
}

function doPost(e) {
  try {
    const body = JSON.parse((e && e.postData && e.postData.contents) || '{}');
    const fn = Object.prototype.hasOwnProperty.call(API_FUNCTIONS, body.fn) ? API_FUNCTIONS[body.fn] : null;
    if (!fn) return json_({ success: false, message: 'Unknown request.' });
    const args = Array.isArray(body.args) ? body.args : [];
    return json_(fn.apply(null, args));
  } catch (err) {
    return json_({ success: false, message: 'Server error. Please try again.' });
  }
}

function doGet(e) {
  if (e && e.parameter && e.parameter.ping) return json_({ ok: true, app: 'service-collection' });
  try {
    return HtmlService.createHtmlOutputFromFile('index')
      .setTitle('After Sales Service Bill Collection')
      .addMetaTag('viewport', 'width=device-width, initial-scale=1, viewport-fit=cover')
      .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL);
  } catch (err) {
    return json_({ ok: true, app: 'service-collection', note: 'API is running. Open the website link, not this one.' });
  }
}

// ═══════════════════════════════════════════════════════════════════
//  AUTHENTICATION  (sessions live in CacheService — fast, no sheet needed)
// ═══════════════════════════════════════════════════════════════════
/**
 * The User ID is both the username and the password, so a failed attempt cannot be tied to a person.
 * Failed attempts are therefore counted per DEVICE (deviceId is a random code the page keeps in the browser):
 * 5 wrong IDs from one device → that device is locked for 5 minutes.
 */
function login(userId, deviceId, userAgent) {
  const id    = normId_(userId);
  const dev   = String(deviceId == null ? '' : deviceId).replace(/[^A-Za-z0-9]/g, '').slice(0, 40) || 'unknown';
  const ua    = String(userAgent == null ? '' : userAgent).slice(0, 150);
  const cache = CacheService.getScriptCache();
  const lockKey = 'lock_' + dev, failKey = 'fail_' + dev, allKey = 'fail_all';

  const until = Number(cache.get(lockKey) || 0);
  if (until > Date.now()) return { success: false, message: lockedMsg_(until) };
  if (Number(cache.get(allKey) || 0) >= GLOBAL_MAX_FAILS)
    return { success: false, message: 'Too many wrong attempts. Try again in 10 minutes.' };
  if (!id) return { success: false, message: 'Enter your User ID.' };

  let users;
  try { users = readUsers_(); } catch (e) { return { success: false, message: e.message }; }
  const hits = users.filter(function (u) { return u.id === id; });

  if (hits.length > 1)
    return { success: false, message: 'This User ID is used by more than one person. Ask the admin to fix it.' };

  if (hits.length === 1) {
    cache.remove(failKey);
    const token = Utilities.getUuid();
    const isAdmin = hits[0].role === 'admin';
    cache.put('s_' + token, JSON.stringify({ userId: id, displayName: hits[0].name, isAdmin: isAdmin, role: hits[0].role || '' }), SESSION_SECS);
    logLogin_(hits[0].name, 'Success', isAdmin ? 'Admin' : (hits[0].role || 'User'), dev, ua);
    return { success: true, token: token, displayName: hits[0].name, userId: id, isAdmin: isAdmin, role: hits[0].role || '' };
  }

  // wrong ID
  cache.put(allKey, String(Number(cache.get(allKey) || 0) + 1), 10 * 60);
  const n = Number(cache.get(failKey) || 0) + 1;
  logLogin_('—', n >= MAX_FAILS ? 'Wrong User ID (device locked 5 min)' : 'Wrong User ID', '', dev, ua);
  if (n >= MAX_FAILS) {
    const until2 = Date.now() + LOCK_SECS * 1000;
    cache.put(lockKey, String(until2), LOCK_SECS);
    cache.remove(failKey);
    return { success: false, message: lockedMsg_(until2) };
  }
  cache.put(failKey, String(n), LOCK_SECS);
  const left = MAX_FAILS - n;
  return { success: false, message: 'User ID not found. ' + left + (left === 1 ? ' attempt' : ' attempts') + ' left.' };
}

/**
 * Writes one row to the "Login Log" sheet (created on first use), time in Bangladesh Standard Time.
 * The typed User ID is never stored (it is the password). A logging problem never blocks a sign-in.
 */
function logLogin_(name, result, role, dev, ua) {
  let lock = null;
  try {
    lock = LockService.getScriptLock();
    if (!lock.tryLock(8000)) { lock = null; return; }
    const ss = SpreadsheetApp.getActiveSpreadsheet();
    let ws = ss.getSheetByName(LOGIN_LOG_SHEET);
    if (!ws) {
      ws = ss.insertSheet(LOGIN_LOG_SHEET);
      ws.getRange(1, 1, 1, 6).setValues([['Date & Time (BST)', 'Name', 'Result', 'Role', 'Device', 'Browser / phone']])
        .setFontWeight('bold').setBackground('#e8f0fe');
      ws.getRange('A:A').setNumberFormat('@');                    // keep the time as plain text
      ws.setFrozenRows(1);
      ws.setColumnWidth(1, 170); ws.setColumnWidth(2, 160); ws.setColumnWidth(3, 230);
      ws.setColumnWidth(5, 90);  ws.setColumnWidth(6, 420);
    }
    const safe = function (v) { v = String(v == null ? '' : v); return /^[=+\-@]/.test(v) ? "'" + v : v; };
    ws.appendRow([Utilities.formatDate(new Date(), LOG_TZ, 'dd-MMM-yyyy hh:mm:ss a'),
                  safe(name), result, role, String(dev).slice(0, 8), safe(ua)]);
  } catch (e) { /* ignore */ }
  finally { if (lock) { try { lock.releaseLock(); } catch (e2) {} } }
}

function lockedMsg_(until) {
  const mins = Math.max(1, Math.ceil((until - Date.now()) / 60000));
  return 'Too many wrong attempts. Try again in ' + mins + (mins === 1 ? ' minute.' : ' minutes.');
}

function normId_(v) { return String(v == null ? '' : v).trim().toLowerCase(); }

/** Reads the Users sheet → [{name, id, row}]. Names in column A; IDs in the column headed "User ID". */
function readUsers_() {
  const ws = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(USERS_LIST_SHEET);
  if (!ws) throw new Error('Sheet "' + USERS_LIST_SHEET + '" not found.');
  const data = ws.getDataRange().getValues();
  const idCol = userIdCol_(data[0] || []), roleCol = headerCol_(data[0] || [], 'Role');
  if (idCol < 0) throw new Error('The Users sheet has no "' + USER_ID_HEADER + '" column. Admin: run fillUserIds().');
  const out = [];
  for (let i = 1; i < data.length; i++) {
    const name = String(data[i][0]).trim(), id = normId_(data[i][idCol]);
    if (name && id) out.push({ name: name, id: id, row: i + 1,
                               role: roleCol < 0 ? '' : String(data[i][roleCol]).trim().toLowerCase() });
  }
  return out;
}

/** 0-based index of the "User ID" column in a header row, or -1. */
function userIdCol_(head) {
  for (let c = 0; c < head.length; c++)
    if (String(head[c]).trim().toLowerCase() === USER_ID_HEADER.toLowerCase()) return c;
  return -1;
}

function logout(token) {
  CacheService.getScriptCache().remove('s_' + token);
}

function getSession_(token) {
  if (!token) return null;
  const raw = CacheService.getScriptCache().get('s_' + token);
  return raw ? JSON.parse(raw) : null;
}

function expired_() {
  return { success: false, expired: true, message: 'Session expired. Please sign in again.' };
}
function fail_(msg, extra) {
  const r = { success: false, message: msg };
  if (extra) Object.keys(extra).forEach(function (k) { r[k] = extra[k]; });
  return r;
}

// ═══════════════════════════════════════════════════════════════════
//  SHEET DISCOVERY
// ═══════════════════════════════════════════════════════════════════

/** All OPEN month sheets (name exactly "<Month> <Year>"), newest first. Locked sheets never match. */
function monthSheets_() {
  const out = [];
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function (sh) {
    const m = /^([A-Za-z]+)\s+(\d{4})$/.exec(sh.getName().trim());
    if (!m) return;
    const mi = MONTHS.indexOf(m[1].toLowerCase());
    if (mi < 0) return;
    out.push({ name: sh.getName(), key: Number(m[2]) * 12 + mi, sh: sh });
  });
  out.sort(function (a, b) { return b.key - a.key; });
  return out;
}

/**
 * Finds the sheet the page asked for.
 *   no name given        → the newest open month
 *   name given and open  → that sheet
 *   name given, locked / renamed / deleted → { gone: true }
 * Always returns the current list of open months so the picker stays up to date.
 */
function resolveSheet_(sheetName) {
  const all = monthSheets_();
  const months = all.map(function (x) { return x.name; });
  if (!all.length) throw new Error('No month sheet found (a sheet named like "October 2026").');
  if (!sheetName) return { ws: all[0].sh, months: months };
  const hit = all.filter(function (x) { return x.name === String(sheetName); });
  return hit.length ? { ws: hit[0].sh, months: months } : { gone: true, months: months };
}

/**
 * Who may use which month:
 *   admin        → any open month he asks for
 *   normal user  → ONLY the newest open month (whatever month name the page sends)
 * Locked sheets are never offered to anyone. A normal user who asks for another month gets { gone: true }.
 */
function resolveFor_(s, sheetName) {
  if (s.isAdmin) return resolveSheet_(sheetName);
  const R = resolveSheet_('');
  const only = [R.months[0]];
  if (sheetName && String(sheetName) !== R.months[0]) return { gone: true, months: only };
  return { ws: R.ws, months: only };
}

/** The newest open month sheet (used by checkSetup). */
function activeSheet_() { return resolveSheet_('').ws; }

/** Reads header row 1 and returns the column numbers (1-based) we need. */
function layout_(ws) {
  const lastCol = ws.getLastColumn();
  const head = ws.getRange(1, 1, 1, lastCol).getValues()[0];
  const L = { lastCol: lastCol, pairs: [], hdrLast: 0 };
  const amt = [], usr = [];

  head.forEach(function (h, i) {
    const t = String(h).trim().toLowerCase(), col = i + 1;
    if (t) L.hdrLast = col;
    if (t === 'others') L.code = col;
    else if (t === 'sl') L.sl = col;
    else if (t === 'project') L.project = col;
    else if (/^service charge/.test(t)) L.charge = col;
    else if (t === 'previous due') L.previousDue = col;
    else if (t === 'cst name') L.cstName = col;
    else if (t === 'cse name') L.cseName = col;
    else if (/^paid amount( \d+)?$/.test(t)) amt.push(col);
    else if (/^user( \d+)?$/.test(t)) usr.push(col);
    else if (t === 'total') L.total = col;
    else if (t === 'remarks') L.remarks = col;
  });

  const need = { code: 'Others', project: 'Project', charge: 'Service Charge' };   // the only columns the incharge must provide
  Object.keys(need).forEach(function (k) {
    if (!L[k]) throw new Error('Header "' + need[k] + '" not found in row 1 of "' + ws.getName() + '".');
  });
  if (amt.length !== usr.length)
    throw new Error('Row 1 of "' + ws.getName() + '" needs matching "Paid Amount" and "User" columns.');
  amt.forEach(function (a, i) { L.pairs.push({ amt: a, usr: usr[i] }); });
  return L;
}

function rowState_(vals, L) {
  const pays = [];
  let t = 0;
  L.pairs.forEach(function (p) {
    const a = vals[p.amt - 1];
    if (a === '' || a === null) return;
    const n = Number(a);
    if (isFinite(n)) t += n;
    pays.push([isFinite(n) ? n : String(a), String(vals[p.usr - 1] || '')]);
  });
  return { t: round2_(t), pays: pays, m: L.remarks ? String(vals[L.remarks - 1] || '') : '', pd: L.previousDue ? (Number(vals[L.previousDue - 1]) || 0) : 0 };   // m = old-style Remarks column (read only)
}

/** Match account display names to the monthly assignment columns. Optional Users.Role can be cst/cse. */
function normName_(v) { return String(v == null ? '' : v).trim().replace(/\s+/g, ' ').toLowerCase(); }
function userTeamScope_(s, L, data) {
  if (s.isAdmin) return null;
  const role = String(s.role || '').trim().toLowerCase();
  if (role === 'cst' || role === 'cse') return { role: role, name: s.displayName };
  const me = normName_(s.displayName);
  if (!me) return { role: 'none', name: s.displayName };
  let cse = false, cst = false;
  (data || []).forEach(function (v) {
    if (L.cseName && normName_(v[L.cseName - 1]) === me) cse = true;
    if (L.cstName && normName_(v[L.cstName - 1]) === me) cst = true;
  });
  if (cse) return { role: 'cse', name: s.displayName };
  if (cst) return { role: 'cst', name: s.displayName };
  return { role: 'none', name: s.displayName };
}
function teamRowAllowed_(scope, vals, L) {
  if (!scope) return true;
  if (scope.role === 'cse') return !!L.cseName && normName_(vals[L.cseName - 1]) === normName_(scope.name);
  if (scope.role === 'cst') return !!L.cstName && normName_(vals[L.cstName - 1]) === normName_(scope.name);
  return false;
}

// ═══════════════════════════════════════════════════════════════════
//  READ
// ═══════════════════════════════════════════════════════════════════

/**
 * Called right after login, on "Reload" and when the month is changed.
 * sheetName empty → newest open month. The data is read from the sheet at that moment.
 * Returns { success, sheet, months, rows }  or  { success, gone:true, months } if that month is locked now.
 */
function getProjects(token, sheetName) {
  const s = getSession_(token);
  if (!s) return expired_();
  try {
    const R = resolveFor_(s, sheetName);
    if (R.gone) return { success: true, gone: true, months: R.months };
    const ws = R.ws, L = layout_(ws);
    const last = ws.getLastRow();
    const rows = [];
    if (last >= FIRST_ROW) {
      const data = ws.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, L.lastCol).getValues();
      // All authenticated users can view projects and enter payments for any project.
      // CST/CSE assignment restrictions remain only in getTeamDashboard().
      data.forEach(function (v, i) {
        const code = String(v[L.code - 1]).trim();
        const proj = String(v[L.project - 1]).trim();
        if (!code && !proj) return;
        const st = rowState_(v, L);
        rows.push({ r: i + FIRST_ROW, c: code, p: proj,
                    sc: v[L.charge - 1], pd: st.pd, t: st.t, pays: st.pays, m: st.m });
      });
    }
    return { success: true, sheet: ws.getName(), months: R.months, rows: rows, spareProjects: spareProjectOptions_() };
  } catch (e) { return fail_(e.message); }
}

/** Light refresh (every ~30 s): payments + remarks per row of the chosen month, plus the open-month list. */
function getStatus(token, sheetName) {
  const s = getSession_(token);
  if (!s) return expired_();
  try {
    const R = resolveFor_(s, sheetName);
    if (R.gone) return { success: true, gone: true, months: R.months };
    const ws = R.ws, L = layout_(ws);
    const last = ws.getLastRow();
    const state = {};
    if (last >= FIRST_ROW) {
      const data = ws.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, L.lastCol).getValues();
      // Refresh payment status for every project because all users can enter payments anywhere.
      data.forEach(function (v, i) {
        const st = rowState_(v, L);
        if (st.pays.length || st.m || st.pd) state[i + FIRST_ROW] = st;
      });
    }
    return { success: true, sheet: ws.getName(), months: R.months, state: state };
  } catch (e) { return fail_(e.message); }
}

// ═══════════════════════════════════════════════════════════════════
//  WRITE — one payment
// ═══════════════════════════════════════════════════════════════════

/**
 * Adds one payment to a project in the chosen month's sheet.
 * sheetName             : the month the person picked (must still be open, otherwise nothing is written)
 * rowIndex/code/project : the row as the page saw it (checked again here for safety)
 * reqId                 : unique id per entry, so a retry can never add the payment twice
 */
function submitPayment(sheetName, rowIndex, code, project, amount, remarks, reqId, token) {
  const s = getSession_(token);
  if (!s) return expired_();

  if (!String(sheetName || '').trim()) return fail_('Choose a month first.', { stale: true });

  const plain = String(amount == null ? '' : amount).replace(/,/g, '').trim();
  if (!/^\d+(\.\d{1,2})?$/.test(plain) || Number(plain) <= 0 || Number(plain) > MAX_AMOUNT)
    return fail_('Enter a valid amount (numbers only, more than 0).');
  const paid = round2_(Number(plain));

  const rem = String(remarks == null ? '' : remarks).replace(/\s+/g, ' ').trim();
  if (rem.length > 200) return fail_('Remarks are too long (200 characters max).');

  const lock = LockService.getScriptLock();
  try { lock.waitLock(25000); }
  catch (e) { return fail_('Server is busy. Please tap Retry.'); }

  try {
    const cache  = CacheService.getScriptCache();
    const dupKey = reqId ? 'req_' + String(reqId).slice(0, 64) : null;
    if (dupKey) {
      const seen = cache.get(dupKey);
      if (seen) return JSON.parse(seen);               // already saved → same answer, no second entry
    }

    const R = resolveFor_(s, sheetName);
    if (R.gone)
      return fail_(s.isAdmin
        ? '"' + sheetName + '" is locked or no longer available. Reloading.'
        : 'Only the current month (' + R.months[0] + ') can be entered. Reloading.', { stale: true });
    const ws  = R.ws;
    let L     = layout_(ws);
    const row = Number(rowIndex);
    if (!Number.isInteger(row) || row < FIRST_ROW || row > ws.getLastRow())
      return fail_('Invalid row.', { stale: true });

    const vals = ws.getRange(row, 1, 1, L.lastCol).getValues()[0];
    // Any authenticated non-admin user may enter a payment for any project.
    // CST/CSE assignment columns are used only for dashboard visibility, not payment permission.
    if (!String(vals[L.code - 1]).trim() && !String(vals[L.project - 1]).trim())
      return fail_('That row has no project.', { stale: true });          // spare rows can't take payments
    if (String(vals[L.code - 1]).trim() !== String(code).trim() ||
        String(vals[L.project - 1]).trim() !== String(project).trim())
      return fail_('The sheet has changed since it was loaded. Reloading — please check and enter again.',
                   { stale: true });

    const before = rowState_(vals, L);

    // first payment pair that is still empty for this project
    let k = -1;
    for (let i = 0; i < L.pairs.length; i++) {
      if (String(vals[L.pairs[i].amt - 1]) === '') { k = i; break; }
    }
    if (k === -1) {
      if (L.pairs.length >= MAX_PAYMENTS)
        return fail_('This project already has ' + MAX_PAYMENTS + ' payments. Ask the admin.');
      if (!L.pairs.length) addFirstColumns_(ws, L);     // brand-new month sheet: "Paid Amount" + "User" + "Total"
      else addPair_(ws, L);                             // new "Paid Amount N" + "User N"
      L = layout_(ws);
      k = L.pairs.length - 1;
    } else if (!L.total) {                              // payment columns exist but no Total yet
      addTotalColumn_(ws, L);
      L = layout_(ws);
    }

    // the person, the time (always Bangladesh time, whatever the sheet's own time zone is) and the remarks, together
    const when = Utilities.formatDate(new Date(), LOG_TZ, TIME_FORMAT);
    const who  = s.displayName + ' | ' + when + (rem ? ' | ' + rem : '');
    const p    = L.pairs[k];
    if (/^[=+\-@]/.test(who)) ws.getRange(row, p.usr).setNumberFormat('@');   // keep it as plain text
    if (p.usr === p.amt + 1) ws.getRange(row, p.amt, 1, 2).setValues([[paid, who]]);
    else { ws.getRange(row, p.amt).setValue(paid); ws.getRange(row, p.usr).setValue(who); }

    const result = {
      success: true, row: row, sheet: ws.getName(),
      state: { t: round2_(before.t + paid), pays: before.pays.concat([[paid, who]]), m: before.m, pd: before.pd }
    };
    if (dupKey) cache.put(dupKey, JSON.stringify(result), SESSION_SECS);
    return result;
  } catch (e) {
    return fail_('Could not save: ' + e.message);
  } finally {
    lock.releaseLock();
  }
}

/** Copies the look (header + cells) of one column onto another. */
function copyColLook_(ws, fromCol, toCol, rowsN) {
  ws.getRange(1, fromCol, rowsN, 1).copyTo(ws.getRange(1, toCol, rowsN, 1), SpreadsheetApp.CopyPasteType.PASTE_FORMAT, false);
}

/** Look of a User column: text, left aligned, wrapped (it holds name | time | remarks). */
function styleUserCol_(ws, col, rowsN) {
  ws.getRange(2, col, Math.max(rowsN - 1, 1), 1).setNumberFormat('@').setHorizontalAlignment('left').setWrap(true);
}

/**
 * New month sheet that only has the incharge's columns: adds "Paid Amount", "User" and "Total" to the right
 * of them, styled like the "Service Charge" column, and fills the Total formulas.
 */
function addFirstColumns_(ws, L) {
  const rowsN = ws.getMaxRows();
  let newAmt, newTot;
  if (L.total) {                                        // the sheet already has a Total: put the pair just before it
    newAmt = L.total; ws.insertColumnsBefore(L.total, 2); newTot = L.total + 2;
  } else {
    newAmt = L.hdrLast + 1; ws.insertColumnsAfter(L.hdrLast, 3); newTot = newAmt + 2;
  }
  const newUsr = newAmt + 1;
  const wCharge = Math.max(ws.getColumnWidth(L.charge), 105);

  copyColLook_(ws, L.charge, newAmt, rowsN);
  copyColLook_(ws, L.charge, newUsr, rowsN);
  if (!L.total) copyColLook_(ws, L.charge, newTot, rowsN);
  styleUserCol_(ws, newUsr, rowsN);
  ws.setColumnWidth(newAmt, wCharge);
  ws.setColumnWidth(newUsr, 280);
  if (!L.total) ws.setColumnWidth(newTot, wCharge);

  ws.getRange(1, newAmt).setValue('Paid Amount');
  ws.getRange(1, newUsr).setValue('User');
  if (!L.total) ws.getRange(1, newTot).setValue('Total');
  rewriteTotals_(ws, L, [newAmt], newTot);
}

/** Payment columns exist but there is no Total: add it at the far right and fill it. */
function addTotalColumn_(ws, L) {
  const rowsN = ws.getMaxRows(), last = Math.max(L.hdrLast, L.pairs[L.pairs.length - 1].usr);
  const col = last + 1;
  ws.insertColumnsAfter(last, 1);
  copyColLook_(ws, L.charge, col, rowsN);
  ws.setColumnWidth(col, Math.max(ws.getColumnWidth(L.charge), 105));
  ws.getRange(1, col).setValue('Total');
  rewriteTotals_(ws, L, L.pairs.map(function (p) { return p.amt; }), col);
}

/** Inserts "Paid Amount N" + "User N" just before Total and rebuilds every Total formula. */
function addPair_(ws, L) {
  const n    = L.pairs.length + 1;
  const prev = L.pairs[L.pairs.length - 1];
  const newAmt = L.total, newUsr = L.total + 1;         // Total (and Remarks) move 2 to the right
  const rowsN  = ws.getMaxRows();

  ws.insertColumnsBefore(L.total, 2);

  const PASTE_FORMAT = SpreadsheetApp.CopyPasteType.PASTE_FORMAT;
  ws.getRange(1, prev.amt, rowsN, 1).copyTo(ws.getRange(1, newAmt, rowsN, 1), PASTE_FORMAT, false);
  ws.getRange(1, prev.usr, rowsN, 1).copyTo(ws.getRange(1, newUsr, rowsN, 1), PASTE_FORMAT, false);
  ws.setColumnWidth(newAmt, ws.getColumnWidth(prev.amt));
  ws.setColumnWidth(newUsr, ws.getColumnWidth(prev.usr));
  ws.getRange(1, newAmt).setValue('Paid Amount ' + n);
  ws.getRange(1, newUsr).setValue('User ' + n);

  const amtCols = L.pairs.map(function (p) { return p.amt; }).concat([newAmt]);
  rewriteTotals_(ws, L, amtCols, L.total + 2);
}

/** Total = SUM of all Paid Amount cells in that row (only rows that have a project). */
function rewriteTotals_(ws, L, amtCols, totalCol) {
  const last = ws.getLastRow();
  if (last < FIRST_ROW) return;
  const n    = last - FIRST_ROW + 1;
  const ids  = ws.getRange(FIRST_ROW, 1, n, Math.max(L.code, L.project)).getValues();
  const rng  = ws.getRange(FIRST_ROW, totalCol, n, 1);
  const old  = rng.getFormulas();
  const out  = [];
  for (let i = 0; i < n; i++) {
    const hasProject = String(ids[i][L.code - 1]).trim() || String(ids[i][L.project - 1]).trim();
    const r = i + FIRST_ROW;
    out.push([hasProject
      ? '=SUM(' + amtCols.map(function (c) { return colLetter_(c) + r; }).join(',') + ')'
      : old[i][0]]);
  }
  rng.setFormulas(out);
}

// ═══════════════════════════════════════════════════════════════════
//  UTILITIES
// ═══════════════════════════════════════════════════════════════════
function round2_(x) { return Math.round(x * 100) / 100; }

function colLetter_(n) {
  let s = '';
  while (n > 0) { const m = (n - 1) % 26; s = String.fromCharCode(65 + m) + s; n = Math.floor((n - 1) / 26); }
  return s;
}

/** Random 8-character code, no look-alike characters (0/o, 1/l/i). */
function randomId_() {
  const alphabet = 'abcdefghjkmnpqrstuvwxyz23456789';
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, Utilities.getUuid() + Date.now());
  let out = '';
  for (let i = 0; i < 8; i++) out += alphabet.charAt((bytes[i] & 0xff) % alphabet.length);
  return out;
}

// ═══════════════════════════════════════════════════════════════════
//  ADMIN FUNCTIONS — run these from the Apps Script editor (▶ Run)
// ═══════════════════════════════════════════════════════════════════

/**
 * Run whenever you add people. Makes sure the Users sheet has a "User ID" column (next to the names)
 * and gives every person who has no ID yet a random one. Existing IDs are never changed.
 */
function fillUserIds() {
  const ws = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(USERS_LIST_SHEET);
  if (!ws) throw new Error('Sheet "' + USERS_LIST_SHEET + '" not found.');
  let idCol = userIdCol_(ws.getRange(1, 1, 1, Math.max(ws.getLastColumn(), 1)).getValues()[0]);
  if (idCol < 0) { idCol = 1; ws.getRange(1, 2).setValue(USER_ID_HEADER); }     // column B
  const n = Math.max(ws.getLastRow() - 1, 0);
  if (!n) return;
  const names = ws.getRange(2, 1, n, 1).getValues();
  const ids   = ws.getRange(2, idCol + 1, n, 1).getValues();
  const used = {};
  ids.forEach(function (r) { const v = normId_(r[0]); if (v) used[v] = true; });
  const lines = [];
  for (let i = 0; i < n; i++) {
    if (!String(names[i][0]).trim() || normId_(ids[i][0])) continue;
    let id; do { id = randomId_(); } while (used[id]);
    used[id] = true; ids[i][0] = id;
    lines.push(id + '    (' + String(names[i][0]).trim() + ')');
  }
  ws.getRange(2, idCol + 1, n, 1).setNumberFormat('@').setValues(ids);        // text, so 00123 stays 00123
  Logger.log(lines.length ? 'New User IDs:\n\n' + lines.join('\n') : 'Nobody needed a new User ID.');
}

/** resetUserId('Alam Mia') → issues a fresh random ID for that person (use if an ID leaked). */
function resetUserId(name) {
  const ws = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(USERS_LIST_SHEET);
  const data = ws.getDataRange().getValues(), idCol = userIdCol_(data[0]);
  if (idCol < 0) throw new Error('Run fillUserIds() first.');
  const used = {};
  for (let i = 1; i < data.length; i++) used[normId_(data[i][idCol])] = true;
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][0]).trim().toLowerCase() === String(name).trim().toLowerCase()) {
      let id; do { id = randomId_(); } while (used[id]);
      ws.getRange(i + 1, idCol + 1).setNumberFormat('@').setValue(id);
      CacheService.getScriptCache().remove('fail_all');
      Logger.log(id + '    (' + data[i][0] + ')');
      return;
    }
  }
  Logger.log('✗ Name not found: ' + name);
}

/** Quick health check: lists the open months and the columns found in the newest one. */
function checkSetup() {
  try {
    const users = readUsers_(), seen = {}, dup = [], weak = [];
    users.forEach(function (u) {
      if (seen[u.id]) dup.push(u.id);
      seen[u.id] = true;
      if (u.id.length < 6 || /^\d+$/.test(u.id)) weak.push(u.name);
    });
    Logger.log('Users with a User ID: ' + users.length +
      (dup.length ? '\n⚠ DUPLICATE IDs (those people cannot log in): ' + dup.join(', ') : '') +
      (weak.length ? '\n⚠ Easy-to-guess IDs (shorter than 6, or only digits): ' + weak.join(', ') : ''));
  } catch (e) { Logger.log('⚠ ' + e.message); }
  const months = monthSheets_().map(function (x) { return x.name; });
  Logger.log('Open months (shown in the picker, newest first): ' + (months.join(', ') || 'none'));
  monthSheets_().forEach(function (x) {
    try {
      const L = layout_(x.sh);
      Logger.log(x.name + ' → Payment pairs: ' + L.pairs.length +
        ' | Others:' + colLetter_(L.code) + ' Project:' + colLetter_(L.project) +
        ' Charge:' + colLetter_(L.charge) + ' Previous Due:' + (L.previousDue ? colLetter_(L.previousDue) : '(not set)') + ' Total:' + (L.total ? colLetter_(L.total) : '(added with the first payment)') +
        (L.remarks ? ' | old Remarks column:' + colLetter_(L.remarks) : ''));
    } catch (e) { Logger.log('⚠ ' + x.name + ': ' + e.message); }
  });
}

// ═══════════════════════════════════════════════════════════════════
//  CST / CSE DUE DASHBOARD — access is filtered on the server
//  Month sheet needs "CST Name" and "CSE Name" headers.
// ═══════════════════════════════════════════════════════════════════
function getTeamDashboard(token, sheetName) {
  const s = getSession_(token);
  if (!s) return expired_();
  if (s.isAdmin) return fail_('Admin should use the Admin dashboard.');
  try {
    const R = resolveFor_(s, sheetName || '');
    if (R.gone) return { success: true, gone: true, months: R.months };
    const sh = R.ws, L = layout_(sh);
    if (!L.cstName || !L.cseName) return fail_('Add "CST Name" and "CSE Name" headers to the month sheet first.');
    const last = sh.getLastRow(), data = last >= FIRST_ROW
      ? sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, L.lastCol).getValues() : [];
    const scope = userTeamScope_(s, L, data);
    if (!scope || scope.role === 'none') return fail_('Your account name was not found in the CST Name or CSE Name column. Check spelling in the month sheet.');
    const rows = [], byCst = {};
    data.forEach(function (v, i) {
      if (!teamRowAllowed_(scope, v, L)) return;
      const code = String(v[L.code - 1] || '').trim(), project = String(v[L.project - 1] || '').trim();
      if (!code && !project) return;
      const charge = Number(v[L.charge - 1]) || 0;
      const previousDue = L.previousDue ? (Number(v[L.previousDue - 1]) || 0) : 0;
      const paid = rowState_(v, L).t;
      const due = round2_(Math.max(0, charge + previousDue - paid));
      if (due <= 0) return;
      const cst = String(v[L.cstName - 1] || '').trim(), cse = String(v[L.cseName - 1] || '').trim();
      rows.push({ row: i + FIRST_ROW, code: code, project: project, cst: cst, cse: cse,
        serviceCharge: charge, previousDue: previousDue, paid: paid, due: due });
      const key = cst || '(CST not assigned)';
      const g = byCst[key] || (byCst[key] = { cst: key, projects: 0, due: 0 });
      g.projects++; g.due = round2_(g.due + due);
    });
    rows.sort(function (a, b) { return a.project.localeCompare(b.project); });
    const groups = Object.keys(byCst).map(function (k) { return byCst[k]; }).sort(function (a, b) { return b.due - a.due; });
    return { success: true, sheet: sh.getName(), role: scope.role, name: scope.name,
      totalDue: round2_(rows.reduce(function (a, x) { return a + x.due; }, 0)),
      projectCount: rows.length, groups: groups, rows: rows };
  } catch (e) { return fail_(e.message); }
}

// ═══════════════════════════════════════════════════════════════════
//  MASTER ADMIN DASHBOARD
//  Who is an admin: in the Users sheet add a column headed "Role" and type  admin  next to that person.
//  Admins see every month sheet (locked ones too). The check is done here on the server.
// ═══════════════════════════════════════════════════════════════════

/** 0-based index of a column by its header text, or -1. */
function headerCol_(head, name) {
  for (let c = 0; c < head.length; c++)
    if (String(head[c]).trim().toLowerCase() === name.toLowerCase()) return c;
  return -1;
}

function adminCheck_(token) {
  const s = getSession_(token);
  if (!s) return expired_();
  if (!s.isAdmin) return fail_('Admin access only.');
  return null;
}

/** Every month sheet, open AND locked ("October 2026", "September 2026 Locked"), oldest first. */
function allMonthSheets_() {
  const out = [];
  SpreadsheetApp.getActiveSpreadsheet().getSheets().forEach(function (sh) {
    const m = /^([A-Za-z]+)\s+(\d{4})(?:\s+(.+))?$/.exec(sh.getName().trim());
    if (!m) return;
    const mi = MONTHS.indexOf(m[1].toLowerCase());
    if (mi < 0) return;
    const suffix = m[3] || '';
    if (suffix && !/lock/i.test(suffix)) return;
    out.push({ name: sh.getName(), key: Number(m[2]) * 12 + mi, sh: sh, locked: !!suffix });
  });
  out.sort(function (a, b) { return a.key - b.key; });
  return out;
}

/** "Alam Mia | 01-Nov-2026 10:30 AM" → "Alam Mia" */
function payerOf_(cell) { return String(cell || '').split(' | ')[0].trim() || '(unknown)'; }

/** "Name | 02-Nov-2026 09:00 AM | any remarks" → { who, when, remark } (a remark may itself contain " | "). */
function parseWho_(cell) {
  const parts = String(cell || '').split(' | ');
  return { who: parts[0].trim() || '(unknown)', when: (parts[1] || '').trim(), remark: parts.slice(2).join(' | ').trim() };
}

/** Totals for one month sheet + what each CSE collected in it. */
function summarizeSheet_(x) {
  const S = { name: x.name, locked: x.locked, projects: 0, expected: 0, collected: 0, due: 0, previousDue: 0, runningDue: 0, spareCollected: 0, spareDue: 0, totalCollection: 0,
              full: 0, partial: 0, unpaid: 0, pays: 0, cse: {} };
  try {
    const sh = x.sh, L = layout_(sh), last = sh.getLastRow();
    if (last >= FIRST_ROW) {
      sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, L.lastCol).getValues().forEach(function (v) {
        if (!String(v[L.code - 1]).trim() && !String(v[L.project - 1]).trim()) return;
        const sc = Number(v[L.charge - 1]) || 0;
        const pd = L.previousDue ? (Number(v[L.previousDue - 1]) || 0) : 0;
        const totalDue = sc + pd;
        let paid = 0;
        L.pairs.forEach(function (p) {
          const a = v[p.amt - 1];
          if (a === '' || a === null) return;
          const n = Number(a);
          if (!isFinite(n)) return;
          paid += n; S.pays++;
          const who = payerOf_(v[p.usr - 1]);
          const c = S.cse[who] || (S.cse[who] = { amt: 0, n: 0 });
          c.amt += n; c.n++;
        });
        S.projects++; S.expected += totalDue; S.collected += paid;
        const previousDueRemaining = Math.max(0, pd - paid);
        const runningDueRemaining = Math.max(0, sc - Math.max(0, paid - pd));
        S.previousDue = (S.previousDue || 0) + previousDueRemaining;
        S.runningDue = (S.runningDue || 0) + runningDueRemaining;
        if (totalDue > paid) S.due += totalDue - paid;
        if (paid <= 0) S.unpaid++; else if (totalDue > 0 && paid < totalDue) S.partial++; else S.full++;
      });
    }
    const sp = spareTotalsForMonth_(x.name);
    S.spareCollected = sp.paid; S.spareDue = sp.due; S.totalCollection = round2_(S.collected + S.spareCollected); S.totalDue = round2_(S.due + S.spareDue);
    ['expected', 'collected', 'due', 'previousDue', 'runningDue', 'spareCollected', 'spareDue', 'totalCollection', 'totalDue'].forEach(function (k) { S[k] = round2_(S[k]); });
    Object.keys(S.cse).forEach(function (k) { S.cse[k].amt = round2_(S.cse[k].amt); });
  } catch (e) { S.error = e.message; }
  return S;
}

/** Dashboard numbers for every month sheet in the workbook. */
function getAdminData(token) {
  const bad = adminCheck_(token); if (bad) return bad;
  try {
    return { success: true, months: allMonthSheets_().filter(function (x) { return !x.locked; }).map(summarizeSheet_) };   // locked sheets are not shown
  } catch (e) { return fail_(e.message); }
}

/** Project-by-project rows of one month (open or locked): [row, code, (unused), project, charge, paid, payments, lastBy, remarks, history[[amount, who, when, remark]]] */
function getAdminMonth(token, sheetName) {
  const bad = adminCheck_(token); if (bad) return bad;
  try {
    const hit = allMonthSheets_().filter(function (x) { return x.name === String(sheetName); })[0];
    if (!hit) return fail_('Sheet "' + sheetName + '" not found.');
    const sh = hit.sh, L = layout_(sh), last = sh.getLastRow(), rows = [];
    if (last >= FIRST_ROW) {
      sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, L.lastCol).getValues().forEach(function (v, i) {
        const code = String(v[L.code - 1]).trim(), proj = String(v[L.project - 1]).trim();
        if (!code && !proj) return;
        let paid = 0, n = 0, by = '';
        const hist = [];                                   // payment history: [amount, who, when, remark]
        L.pairs.forEach(function (p) {
          const a = v[p.amt - 1];
          if (a === '' || a === null || !isFinite(Number(a))) return;
          paid += Number(a); n++; by = payerOf_(v[p.usr - 1]);
          const w = parseWho_(v[p.usr - 1]);
          hist.push([Number(a), w.who, w.when, w.remark]);
        });
        rows.push([i + FIRST_ROW, code, '', proj, Number(v[L.charge - 1]) || 0,
                   round2_(paid), n, by, L.remarks ? String(v[L.remarks - 1] || '') : '', hist,
                   L.previousDue ? (Number(v[L.previousDue - 1]) || 0) : 0]);
      });
    }
    return { success: true, sheet: hit.name, rows: rows };
  } catch (e) { return fail_(e.message); }
}

// ═══════════════════════════════════════════════════════════════════
//  ADMIN CASH RECEIVED & PROJECT-WISE BANK DEPOSIT LEDGER
//  Separate ledger: does not modify monthly bill/payment sheets.
// ═══════════════════════════════════════════════════════════════════
const CASH_LEDGER_SHEET = 'Cash Ledger';

function cashLedgerSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(CASH_LEDGER_SHEET);
  if (!sh) {
    sh = ss.insertSheet(CASH_LEDGER_SHEET);
    sh.getRange(1, 1, 1, 8).setValues([[
      'Date & Time (BST)', 'Type', 'Project Code', 'Project', 'Amount',
      'Received From', 'Recorded By', 'Remarks'
    ]]).setFontWeight('bold').setBackground('#e8f0fe');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('@');
    sh.getRange('E:E').setNumberFormat('#,##0.00');
    sh.setColumnWidth(1, 170); sh.setColumnWidth(2, 130);
    sh.setColumnWidth(3, 110); sh.setColumnWidth(4, 260);
    sh.setColumnWidth(5, 130); sh.setColumnWidth(6, 170);
    sh.setColumnWidth(7, 170); sh.setColumnWidth(8, 260);
  }
  return sh;
}

function bankDepositSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName('Bank Deposit');
  if (!sh) {
    sh = ss.insertSheet('Bank Deposit');
    sh.getRange(1, 1, 1, 3).setValues([['Project Name', 'Depositor Name', 'Amount']])
      .setFontWeight('bold').setBackground('#e8f0fe');
    sh.setFrozenRows(1);
    sh.setColumnWidth(1, 280); sh.setColumnWidth(2, 190); sh.setColumnWidth(3, 140);
    sh.getRange('C:C').setNumberFormat('#,##0.00');
  }
  return sh;
}

const PROJECT_RECEIVER_DEFAULTS = {
  'Mr. Mustafizur Rahman': 'Sohag Mahmud',
  'Walton Plaza': 'Mujahid',
  'Heed Bangladesh Ltd.-Mirpur': 'Mujahid',
  'Md. Akter Hossain Zillu-Kafrul': 'Arafat',
  'Shah Alom Howlader-Vatara': 'Minhaz',
  'Abdul Alim Khan': 'Sohag Mahmud'
};

function getCashLedger(token) {
  const bad = adminCheck_(token); if (bad) return bad;
  try {
    const projectsByKey = {};
    allMonthSheets_().forEach(function (m) {
      try {
        const L = layout_(m.sh), last = m.sh.getLastRow();
        if (last < FIRST_ROW) return;
        m.sh.getRange(FIRST_ROW, 1, last - FIRST_ROW + 1, L.lastCol).getValues().forEach(function (v) {
          const code = String(v[L.code - 1] || '').trim();
          const name = String(v[L.project - 1] || '').trim();
          if (!code && !name) return;
          const key = code + '|' + name;
          if (!projectsByKey[key]) projectsByKey[key] = { code: code, project: name,
            defaultReceiver: PROJECT_RECEIVER_DEFAULTS[name] || '' };
        });
      } catch (ignore) {}
    });
    const cashSh = cashLedgerSheet_(), cashLast = cashSh.getLastRow(), entries = [], totals = {};
    function addTotal(code, project, type, amount) {
      const key = project;
      const t = totals[key] || (totals[key] = { code: code, project: project, received: 0, deposit: 0, balance: 0 });
      if (!t.code && code) t.code = code;
      if (type === 'Received') t.received += amount;
      if (type === 'Bank Deposit') t.deposit += amount;
    }
    if (cashLast >= 2) {
      cashSh.getRange(2, 1, cashLast - 1, 8).getValues().forEach(function (v, idx) {
        const type = String(v[1] || ''), code = String(v[2] || ''), project = String(v[3] || '');
        const amount = Number(v[4]) || 0;
        if (!type || !project || amount <= 0) return;
        // Keep historical deposits readable, but all new deposits go to the separate Bank Deposit sheet.
        if (type === 'Received' || type === 'Bank Deposit') addTotal(code, project, type, amount);
        entries.push({ row: idx + 2, date: String(v[0] || ''), type: type, code: code,
          project: project, amount: amount, receivedFrom: String(v[5] || ''),
          recordedBy: String(v[6] || ''), remarks: String(v[7] || '') });
      });
    }
    const depSh = bankDepositSheet_(), depLast = depSh.getLastRow();
    if (depLast >= 2) {
      depSh.getRange(2, 1, depLast - 1, 3).getValues().forEach(function (v, idx) {
        const project = String(v[0] || '').trim(), depositor = String(v[1] || '').trim(), amount = Number(v[2]) || 0;
        if (!project || amount <= 0) return;
        addTotal('', project, 'Bank Deposit', amount);
        entries.push({ row: idx + 2, date: '', type: 'Bank Deposit', code: '', project: project,
          amount: amount, receivedFrom: depositor, recordedBy: '', remarks: 'Bank Deposit sheet' });
      });
    }
    const rows = Object.keys(totals).map(function (k) {
      const x = totals[k]; x.received = round2_(x.received); x.deposit = round2_(x.deposit);
      x.balance = round2_(x.received - x.deposit); return x;
    }).sort(function (a, b) { return a.project.localeCompare(b.project); });
    entries.reverse();
    const sum = rows.reduce(function (a, x) {
      a.received += x.received; a.deposit += x.deposit; a.balance += x.balance; return a;
    }, { received: 0, deposit: 0, balance: 0 });
    Object.keys(sum).forEach(function (k) { sum[k] = round2_(sum[k]); });
    return { success: true, projects: Object.keys(projectsByKey).map(function (k) { return projectsByKey[k]; })
      .sort(function (a, b) { return a.project.localeCompare(b.project); }),
      rows: rows, entries: entries, totals: sum };
  } catch (e) { return fail_(e.message); }
}

function saveCashEntry(token, type, projectCode, projectName, amount, receivedFrom, remarks) {
  const bad = adminCheck_(token); if (bad) return bad;
  const t = String(type || '').trim(), code = String(projectCode || '').trim();
  const project = String(projectName || '').trim();
  const plain = String(amount == null ? '' : amount).replace(/,/g, '').trim();
  const from = String(receivedFrom || '').trim(), rem = String(remarks || '').trim();
  if (t !== 'Received') return fail_('Only Cash Received entries are accepted here.');
  if (!project) return fail_('Select a project.');
  if (!/^\d+(\.\d{1,2})?$/.test(plain) || Number(plain) <= 0 || Number(plain) > MAX_AMOUNT)
    return fail_('Enter a valid amount.');
  if (!from) return fail_('Select who handed over the cash.');
  if (from.length > 120 || rem.length > 250) return fail_('Text is too long.');
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { return fail_('Server is busy. Try again.'); }
  try {
    const s = getSession_(token);
    if (!s || !s.isAdmin) return expired_();
    const sh = cashLedgerSheet_();
    sh.appendRow([Utilities.formatDate(new Date(), LOG_TZ, TIME_FORMAT), 'Received', code, project,
      round2_(Number(plain)), from, s.displayName, rem]);
    return { success: true };
  } catch (e) { return fail_('Could not save entry: ' + e.message); }
  finally { lock.releaseLock(); }
}

function saveBankDeposit(token, projectName, depositorName, amount) {
  const bad = adminCheck_(token); if (bad) return bad;
  const project = String(projectName || '').trim(), depositor = String(depositorName || '').trim();
  const plain = String(amount == null ? '' : amount).replace(/,/g, '').trim();
  if (!project) return fail_('Select a project.');
  if (!depositor) return fail_('Enter depositor name.');
  if (!/^\d+(\.\d{1,2})?$/.test(plain) || Number(plain) <= 0 || Number(plain) > MAX_AMOUNT)
    return fail_('Enter a valid amount.');
  const lock = LockService.getScriptLock();
  try { lock.waitLock(20000); } catch (e) { return fail_('Server is busy. Try again.'); }
  try {
    const s = getSession_(token);
    if (!s || !s.isAdmin) return expired_();
    bankDepositSheet_().appendRow([project, depositor, round2_(Number(plain))]);
    return { success: true };
  } catch (e) { return fail_('Could not save bank deposit: ' + e.message); }
  finally { lock.releaseLock(); }
}

// ═══════════════════════════════════════════════════════════════════
//  SPARE PARTS — one date-wise ledger; one payment per bill
// ═══════════════════════════════════════════════════════════════════
function sparePartsSheet_() {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(SPARE_PARTS_SHEET);
  if (!sh) {
    sh = ss.insertSheet(SPARE_PARTS_SHEET);
    sh.getRange(1, 1, 1, 9).setValues([['Date', 'Project Code', 'Project Name', 'Bill Amount', 'Paid Amount', 'Due Amount', 'Entry User', 'Remarks', 'Timestamp']])
      .setFontWeight('bold').setBackground('#e8f0fe');
    sh.setFrozenRows(1);
    sh.getRange('A:A').setNumberFormat('dd-mmm-yyyy');
    sh.getRange('D:F').setNumberFormat('#,##0.00');
  }
  return sh;
}
function spareMonthKey_(v) {
  let d = v instanceof Date ? v : null;
  if (!d) {
    const z = String(v || '').trim();
    let m = /^(\d{4})-(\d{1,2})-(\d{1,2})$/.exec(z);
    if (m) d = new Date(Number(m[1]), Number(m[2])-1, Number(m[3]));
    else {
      m = /^(\d{1,2})[\/.-](\d{1,2})[\/.-](\d{4})$/.exec(z);
      if (m) d = new Date(Number(m[3]), Number(m[2])-1, Number(m[1]));
    }
  }
  return d && !isNaN(d.getTime()) ? Utilities.formatDate(d, LOG_TZ, 'MMMM yyyy') : '';
}
function spareProjectOptions_() {
  const R = resolveSheet_('');
  const L = layout_(R.ws), last = R.ws.getLastRow(), out = [];
  if (last >= FIRST_ROW) R.ws.getRange(FIRST_ROW, 1, last-FIRST_ROW+1, L.lastCol).getValues().forEach(function(v) {
    const code=String(v[L.code-1]||'').trim(), project=String(v[L.project-1]||'').trim();
    if (code || project) out.push({code:code, project:project});
  });
  return out;
}
function spareTotalsForMonth_(monthName) {
  const sh = SpreadsheetApp.getActiveSpreadsheet().getSheetByName(SPARE_PARTS_SHEET);
  const out = {bill:0, paid:0, due:0};
  if (!sh || sh.getLastRow() < 2) return out;
  sh.getRange(2,1,sh.getLastRow()-1,9).getValues().forEach(function(v) {
    if (spareMonthKey_(v[0]) !== monthName) return;
    out.bill += Number(v[3])||0; out.paid += Number(v[4])||0; out.due += Number(v[5])||0;
  });
  out.bill=round2_(out.bill); out.paid=round2_(out.paid); out.due=round2_(out.due);
  return out;
}
function submitSpareBill(dateValue, code, project, billAmount, paidAmount, remarks, reqId, token) {
  const s = getSession_(token); if (!s) return expired_();
  const bill=Number(billAmount), paid=Number(paidAmount);
  if (!dateValue || !spareMonthKey_(dateValue)) return fail_('Enter a valid bill date.');
  if (!String(project||'').trim()) return fail_('Select a project.');
  if (!isFinite(bill) || bill<=0 || bill>MAX_AMOUNT) return fail_('Enter a valid Bill Amount.');
  if (!isFinite(paid) || paid<0 || paid>bill) return fail_('Paid Amount must be between 0 and Bill Amount.');
  const cache=CacheService.getScriptCache(), key='spare_'+String(reqId||'').replace(/[^A-Za-z0-9_-]/g,'').slice(0,80);
  if (reqId && cache.get(key)) return {success:true, duplicate:true};
  const lock=LockService.getScriptLock(); lock.waitLock(15000);
  try {
    if (reqId && cache.get(key)) return {success:true, duplicate:true};
    const sh=sparePartsSheet_(), d=new Date(String(dateValue)+'T12:00:00');
    sh.appendRow([d, String(code||''), String(project).trim(), round2_(bill), round2_(paid), round2_(bill-paid),
      s.displayName, String(remarks||'').slice(0,250), Utilities.formatDate(new Date(),LOG_TZ,TIME_FORMAT)]);
    if (reqId) cache.put(key,'1',21600);
    return {success:true, bill:round2_(bill), paid:round2_(paid), due:round2_(bill-paid)};
  } catch(e) { return fail_(e.message); }
  finally { lock.releaseLock(); }
}

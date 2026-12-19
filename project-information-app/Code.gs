const SPREADSHEET_ID = '1jTG-UZ2A9n86XUKrXpIFChUG6YCitg7FQKQ66jID5I8';
const DATA_SHEET_NAME = 'Sheet1';
const USERS_SHEET_NAME = 'Users';
const HEADERS = ['SL','Project name','Party Code','CST','Others Code','Unit','Lift ID','Capacity (kg)','Stops','Address','Division','District','Area','private / CSD','Contact','Handover Date','Free Service','AMC Date','Service Charge','Personal Remark','Motor Type','Handover Status','Map Link'];

// Users sheet columns: A=Name, B=User ID, C=Password, D=Role
function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Walton Lift | Project Information')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function db_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }
function getUsersSheet_() {
  const sh = db_().getSheetByName(USERS_SHEET_NAME);
  if (!sh) throw new Error('Google Sheet-এ "Users" নামে tab পাওয়া যায়নি।');
  return sh;
}
function userRows_() {
  const values = getUsersSheet_().getDataRange().getValues();
  return values.slice(1).map((r, i) => ({
    row: i + 2,
    name: String(r[0] || '').trim(),
    userId: String(r[1] || '').trim(),
    password: String(r[2] || ''),
    role: String(r[3] || '').trim()
  })).filter(u => u.userId && u.password);
}
function login(userId, password) {
  const id = String(userId || '').trim();
  const pass = String(password || '');
  const user = userRows_().find(u => u.userId.toLowerCase() === id.toLowerCase() && u.password === pass);
  if (!user) throw new Error('User ID অথবা Password সঠিক নয়।');
  const role = user.role.toUpperCase();
  if (!['ADMIN','CSE','CST'].includes(role)) throw new Error('আপনার User Role সঠিকভাবে সেট করা নেই। Admin-এর সঙ্গে যোগাযোগ করুন।');
  const token = Utilities.getUuid() + Utilities.getUuid();
  const profile = { userId: user.userId, name: user.name, role: role === 'ADMIN' ? 'Admin' : role };
  CacheService.getScriptCache().put('session_' + token, JSON.stringify(profile), 21600);
  return { token: token, profile: profile };
}
function session_(token) {
  if (!token) throw new Error('Session expired. Please login again.');
  const raw = CacheService.getScriptCache().get('session_' + token);
  if (!raw) throw new Error('Session expired. Please login again.');
  return JSON.parse(raw);
}
function requireAdmin_(token) {
  const u = session_(token);
  if (u.role !== 'Admin') throw new Error('এই কাজটি শুধু Admin করতে পারবেন।');
  return u;
}
function logout(token) {
  if (token) CacheService.getScriptCache().remove('session_' + token);
  return true;
}
function getAppData(token) {
  const user = session_(token);
  const sh = db_().getSheetByName(DATA_SHEET_NAME);
  if (!sh) throw new Error('Data sheet "' + DATA_SHEET_NAME + '" পাওয়া যায়নি।');
  const values = sh.getDataRange().getValues();
  const rows = values.slice(1).map((r, i) => ({
    row: i + 2,
    values: r.slice(0, HEADERS.length).map(v => {
      if (v instanceof Date) return Utilities.formatDate(v, Session.getScriptTimeZone(), 'yyyy-MM-dd');
      return v === null || v === undefined ? '' : String(v);
    })
  })).filter(x => x.values.some(v => v !== ''));
  return { user: user, headers: HEADERS, projects: rows };
}
function saveProject(token, payload) {
  requireAdmin_(token);
  if (!payload || !Array.isArray(payload.values) || payload.values.length !== HEADERS.length) throw new Error('Project data format is invalid.');
  const sh = db_().getSheetByName(DATA_SHEET_NAME);
  if (!sh) throw new Error('Data sheet not found.');
  const values = payload.values.map((v, i) => {
    if ((i === 15 || i === 17) && v) return new Date(v + 'T00:00:00');
    return v === null || v === undefined ? '' : String(v).trim();
  });
  if (payload.row) {
    const row = Number(payload.row);
    if (row < 2 || row > sh.getLastRow()) throw new Error('Invalid row.');
    sh.getRange(row, 1, 1, HEADERS.length).setValues([values]);
  } else {
    const last = sh.getLastRow();
    const existing = last > 1 ? sh.getRange(2, 1, last - 1, 1).getValues().flat() : [];
    const nextSl = Math.max(0, ...existing.map(Number).filter(Number.isFinite)) + 1;
    values[0] = values[0] || String(nextSl);
    sh.appendRow(values);
  }
  return true;
}
function deleteProject(token, row) {
  requireAdmin_(token);
  const sh = db_().getSheetByName(DATA_SHEET_NAME), n = Number(row);
  if (n < 2 || n > sh.getLastRow()) throw new Error('Invalid row.');
  sh.deleteRow(n);
  return true;
}
function getAppUsers(token) {
  requireAdmin_(token);
  return userRows_().map(u => ({userId:u.userId, name:u.name, role:u.role, active:true}));
}
function saveAppUser(token, data) {
  requireAdmin_(token);
  if (!data || !String(data.userId || '').trim() || !String(data.name || '').trim()) throw new Error('User ID and Name are required.');
  const role = String(data.role || '').toUpperCase();
  if (!['ADMIN','CSE','CST'].includes(role)) throw new Error('Role must be Admin, CSE or CST.');
  const sh = getUsersSheet_(), rows = userRows_();
  const id = String(data.userId).trim();
  const found = rows.find(u => u.userId.toLowerCase() === id.toLowerCase());
  if (found) {
    const password = data.password ? String(data.password) : found.password;
    sh.getRange(found.row, 1, 1, 4).setValues([[String(data.name).trim(), found.userId, password, role === 'ADMIN' ? 'Admin' : role]]);
  } else {
    if (!data.password) throw new Error('নতুন User-এর Password দিতে হবে।');
    sh.appendRow([String(data.name).trim(), id, String(data.password), role === 'ADMIN' ? 'Admin' : role]);
  }
  return true;
}
function deleteAppUser(token, userId) {
  const admin = requireAdmin_(token);
  if (String(admin.userId).toLowerCase() === String(userId).toLowerCase()) throw new Error('নিজের Admin account delete করা যাবে না।');
  const found = userRows_().find(u => u.userId.toLowerCase() === String(userId).toLowerCase());
  if (!found) throw new Error('User পাওয়া যায়নি।');
  getUsersSheet_().deleteRow(found.row);
  return true;
}

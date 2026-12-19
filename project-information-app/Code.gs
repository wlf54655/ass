const SPREADSHEET_ID = '1jTG-UZ2A9n86XUKrXpIFChUG6YCitg7FQKQ66jID5I8';
const DATA_SHEET_NAME = 'Sheet1';
const USERS_SHEET_NAME = 'AppUsers';
const HEADERS = ['SL','Project name','Party Code','CST','Others Code','Unit','Lift ID','Capacity (kg)','Stops','Address','Division','District','Area','private / CSD','Contact','Handover Date','Free Service','AMC Date','Service Charge','Personal Remark','Motor Type','Handover Status','Map Link'];

function doGet() {
  return HtmlService.createHtmlOutputFromFile('Index')
    .setTitle('Walton Lift | Project Information')
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.ALLOWALL)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1');
}
function db_() { return SpreadsheetApp.openById(SPREADSHEET_ID); }
function setupInitialAdmin() {
  const props = PropertiesService.getScriptProperties();
  const id = props.getProperty('INITIAL_ADMIN_ID');
  const password = props.getProperty('INITIAL_ADMIN_PASSWORD');
  if (!id || !password) throw new Error('Set INITIAL_ADMIN_ID and INITIAL_ADMIN_PASSWORD in Project Settings > Script Properties first.');
  const sh = getUsersSheet_();
  if (sh.getLastRow() > 1) throw new Error('AppUsers already contains users. Initial setup is blocked.');
  let salt = props.getProperty('APP_PASSWORD_SALT');
  if (!salt) { salt = Utilities.getUuid() + Utilities.getUuid(); props.setProperty('APP_PASSWORD_SALT', salt); }
  sh.appendRow([id, 'Administrator', 'Admin', hashPassword_(password, salt), true, new Date()]);
  props.deleteProperty('INITIAL_ADMIN_ID');
  props.deleteProperty('INITIAL_ADMIN_PASSWORD');
  return 'Initial Admin created. Remove or securely store your setup notes.';
}
function getUsersSheet_() {
  const ss = db_();
  let sh = ss.getSheetByName(USERS_SHEET_NAME);
  if (!sh) { sh = ss.insertSheet(USERS_SHEET_NAME); sh.appendRow(['User ID','Name','Role','Password Hash','Active','Created At']); }
  return sh;
}
function hashPassword_(password, salt) {
  return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + String(password), Utilities.Charset.UTF_8)
    .map(b => ('0' + ((b + 256) % 256).toString(16)).slice(-2)).join('');
}
function login(userId, password) {
  const sh = getUsersSheet_(), rows = sh.getDataRange().getValues();
  const user = rows.slice(1).find(r => String(r[0]).toLowerCase() === String(userId).trim().toLowerCase() && r[4] === true);
  const salt = PropertiesService.getScriptProperties().getProperty('APP_PASSWORD_SALT');
  if (!user || !salt || hashPassword_(password, salt) !== user[3]) throw new Error('User ID অথবা Password সঠিক নয়।');
  const token = Utilities.getUuid() + Utilities.getUuid();
  const profile = { userId: String(user[0]), name: String(user[1]), role: String(user[2]) };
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
    values: r.slice(0, HEADERS.length).map((v, j) => {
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
  const values = payload.values.map((v, i) => {
    if ((i === 15 || i === 17) && v) return new Date(v + 'T00:00:00');
    return v === null || v === undefined ? '' : String(v).trim();
  });
  if (payload.row) {
    const row = Number(payload.row);
    if (row < 2 || row > sh.getLastRow()) throw new Error('Invalid row.');
    sh.getRange(row, 1, 1, HEADERS.length).setValues([values]);
  } else {
    const nextSl = Math.max(0, ...sh.getRange(2, 1, Math.max(sh.getLastRow()-1,1), 1).getValues().flat().map(Number).filter(Number.isFinite)) + 1;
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
  const rows = getUsersSheet_().getDataRange().getValues().slice(1);
  return rows.map(r => ({userId:String(r[0]), name:String(r[1]), role:String(r[2]), active:r[4] === true}));
}
function saveAppUser(token, data) {
  requireAdmin_(token);
  if (!data || !String(data.userId || '').trim() || !String(data.name || '').trim()) throw new Error('User ID and Name are required.');
  if (!['Admin','User'].includes(data.role)) throw new Error('Role must be Admin or User.');
  const sh = getUsersSheet_(), rows = sh.getDataRange().getValues();
  const idx = rows.findIndex((r,i) => i > 0 && String(r[0]).toLowerCase() === String(data.userId).trim().toLowerCase());
  const salt = PropertiesService.getScriptProperties().getProperty('APP_PASSWORD_SALT');
  if (idx > 0) {
    const old = rows[idx], passwordHash = data.password ? hashPassword_(data.password, salt) : old[3];
    sh.getRange(idx+1,1,1,6).setValues([[old[0],String(data.name).trim(),data.role,passwordHash,data.active !== false,old[5]]]);
  } else {
    if (!data.password || String(data.password).length < 8) throw new Error('নতুন User-এর Password কমপক্ষে ৮ অক্ষরের হতে হবে।');
    sh.appendRow([String(data.userId).trim(),String(data.name).trim(),data.role,hashPassword_(data.password,salt),data.active !== false,new Date()]);
  }
  return true;
}
function deleteAppUser(token, userId) {
  const admin = requireAdmin_(token);
  if (String(admin.userId).toLowerCase() === String(userId).toLowerCase()) throw new Error('নিজের Admin account delete করা যাবে না।');
  const sh = getUsersSheet_(), rows = sh.getDataRange().getValues();
  const idx = rows.findIndex((r,i) => i > 0 && String(r[0]).toLowerCase() === String(userId).toLowerCase());
  if (idx < 1) throw new Error('User পাওয়া যায়নি।');
  sh.deleteRow(idx+1);
  return true;
}
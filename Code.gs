/**
 * MMS Headcount, Attrition & House List — Google Apps Script Backend
 * Deploy as a Web App: Execute as: Me | Who has access: Anyone
 */

const SHEET_ROSTER = 'Active_Roster';
const SHEET_EXITS = 'Exits_Log';
const SHEET_ATTRITION = 'Attrition_2027';
const SHEET_CLIENTS = 'Settings_Clients';
const SHEET_RECRUITERS = 'Settings_Recruiters';
const SHEET_ADMINS = 'Admin_Users';
const SHEET_AUDIT = 'Audit_Log';

const ROSTER_HEADERS = [
  'Record_ID', 'Employee_No', 'Full_Name', 'ID_Passport', 'Contact_No',
  'Email_Address', 'Client', 'Position', 'Supervisor', 'CEO_COO',
  'Account_Manager', 'Work_Address', 'Start_Date', 'End_Date', 'Pay_Type',
  'Hourly_Rate', 'Monthly_Salary', 'Status', 'Last_Updated'
];
const EXITS_HEADERS = [
  'Exit_ID', 'Source_Record_ID', 'Employee_No', 'Full_Name', 'ID_Passport',
  'Contact_No', 'Email_Address', 'Client_Site', 'Position', 'Supervisor',
  'Pay_Type', 'Hourly_Rate', 'Monthly_Salary', 'Start_Date', 'End_Date',
  'Days_Worked', 'Left_Within_90_Days', 'Exit_Category', 'Exit_Bucket',
  'Main_Exit_Reason', 'Exit_Interview_Done', 'Redeployment_Offered',
  'Regretted_Loss', 'Recruiter', 'Notes', 'Logged_At'
];
const ATTRITION_HEADERS = ['Month_Key', 'Month_Label', 'New_Starts', 'Comments'];
const CLIENT_HEADERS = ['Client_ID', 'Client_Name', 'Active'];
const RECRUITER_HEADERS = ['Recruiter_ID', 'Recruiter_Name', 'Active'];
const ADMIN_HEADERS = ['Admin_ID', 'Username', 'Password_Hash', 'Salt', 'Active', 'Created_At'];
const AUDIT_HEADERS = ['Timestamp', 'Admin_User', 'Action', 'Target_Tab', 'Record_ID', 'Details'];

const EXIT_CATEGORIES = [
  'Contract / assignment ended',
  'Resignation',
  'Dismissal – misconduct',
  'Dismissal – poor performance',
  'Dismissal – incapacity / ill health',
  'Dismissal – operational requirements',
  'Absconded / desertion',
  'Retirement'
];
const EXIT_BUCKETS = {
  'Contract / assignment ended': 'Contract / Assignment Ended',
  'Resignation': 'Resignations',
  'Dismissal – misconduct': 'Dismissals',
  'Dismissal – poor performance': 'Dismissals',
  'Dismissal – incapacity / ill health': 'Dismissals',
  'Dismissal – operational requirements': 'Dismissals',
  'Absconded / desertion': 'Other Exits',
  'Retirement': 'Other Exits'
};
const BUCKET_ORDER = ['Contract / Assignment Ended', 'Resignations', 'Dismissals', 'Other Exits'];
const MONTH_LABELS = ['Jan', 'Feb', 'Mar', 'Apr', 'May', 'Jun', 'Jul', 'Aug', 'Sep', 'Oct', 'Nov', 'Dec'];
const YEAR = 2027;
const WORK_HOURS_MONTH = 176; // 22 days * 8 hours

// ---------------------------------------------------------------------------
// Setup & Helpers
// ---------------------------------------------------------------------------

function getSheet(name) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let sh = ss.getSheetByName(name);
  if (!sh) {
    sh = ss.insertSheet(name);
  }
  return sh;
}

function getValues(name) {
  const sh = getSheet(name);
  const data = sh.getDataRange().getValues();
  return data;
}

function writeHeaders(sh, headers) {
  const existing = sh.getRange(1, 1, 1, Math.max(headers.length, 1)).getValues()[0];
  const needsWrite = headers.some((h, i) => existing[i] !== h);
  if (needsWrite || sh.getLastRow() === 0) {
    sh.getRange(1, 1, 1, headers.length).setValues([headers]);
    sh.getRange(1, 1, 1, headers.length).setFontWeight('bold').setBackground('#1f2937').setFontColor('#ffffff');
    sh.setFrozenRows(1);
  }
}

function ensureHeaders(name, headers) {
  const sh = getSheet(name);
  writeHeaders(sh, headers);
  return sh;
}

function uuid() {
  return Utilities.getUuid();
}

function todaySast() {
  return Utilities.formatDate(new Date(), 'Africa/Johannesburg', 'yyyy-MM-dd');
}

function nowIso() {
  return new Date().toISOString();
}

function hash(salt, value) {
  const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, salt + '|' + value);
  return bytes.map(function(b) {
    const v = (b < 0 ? b + 256 : b).toString(16);
    return (v.length === 1 ? '0' : '') + v;
  }).join('');
}

function getProp(key, def) {
  const v = PropertiesService.getScriptProperties().getProperty(key);
  return v === null || v === undefined ? def : v;
}

// ---------------------------------------------------------------------------
// Auth / Sessions
// ---------------------------------------------------------------------------

function adminSheet() {
  const sh = ensureHeaders(SHEET_ADMINS, ADMIN_HEADERS);
  // Auto-seed a default admin if the table has no users yet, so login always works.
  if (sh.getLastRow() <= 1) {
    const salt = Utilities.getUuid().slice(0, 16);
    sh.appendRow([uuid(), 'admin', hash(salt, 'admin123'), salt, true, nowIso()]);
  }
  return sh;
}

function setupAdminPassword(password, username) {
  // One-time helper: run in the Apps Script editor to set/reset a password.
  const uname = (username || 'admin').trim().toLowerCase();
  const sh = adminSheet();
  const data = sh.getDataRange().getValues();
  const salt = Utilities.getUuid().slice(0, 16);
  for (let i = 1; i < data.length; i++) {
    if (String(data[i][1]).toLowerCase() === uname) {
      data[i][2] = hash(salt, password);
      data[i][3] = salt;
      sh.getRange(i + 1, 1, 1, ADMIN_HEADERS.length).setValues([data[i]]);
      return 'Password updated for ' + uname;
    }
  }
  sh.appendRow([uuid(), uname, hash(salt, password), salt, true, nowIso()]);
  return 'Admin user created: ' + uname;
}

function login(payload) {
  const username = (payload.username || 'admin').trim().toLowerCase();
  const password = payload.password || '';
  const data = adminSheet().getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    const active = row[4] === true || row[4] === 'TRUE' || row[4] === 'true';
    if (String(row[1]).toLowerCase() === username && active) {
      if (hash(String(row[3]), password) === String(row[2])) {
        const token = uuid();
        CacheService.getScriptCache().put('sess:' + token, username, 60 * 60 * 8); // 8 hours
        return json({ ok: true, token: token, expiresIn: 28800, user: username });
      }
      return json({ ok: false, error: 'Invalid credentials' });
    }
  }
  return json({ ok: false, error: 'Invalid credentials' });
}

function requireAuth(token) {
  if (!token) return false;
  return CacheService.getScriptCache().get('sess:' + token) !== null;
}

function audit(action, tab, recordId, details) {
  const sh = ensureHeaders(SHEET_AUDIT, AUDIT_HEADERS);
  sh.appendRow([nowIso(), 'admin', action, tab, recordId || '', details || '']);
}

function json(obj) {
  return ContentService.createTextOutput(JSON.stringify(obj))
    .setMimeType(ContentService.MimeType.JSON);
}

// ---------------------------------------------------------------------------
// Database Setup
// ---------------------------------------------------------------------------

function setupDatabase() {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    ensureHeaders(SHEET_ROSTER, ROSTER_HEADERS);
    ensureHeaders(SHEET_EXITS, EXITS_HEADERS);
    ensureHeaders(SHEET_CLIENTS, CLIENT_HEADERS);
    ensureHeaders(SHEET_RECRUITERS, RECRUITER_HEADERS);
    ensureHeaders(SHEET_ADMINS, ADMIN_HEADERS);
    ensureHeaders(SHEET_AUDIT, AUDIT_HEADERS);

    // Attrition tab has a config row + 12 month rows.
    const attr = ensureHeaders(SHEET_ATTRITION, ATTRITION_HEADERS);
    const attrData = attr.getDataRange().getValues();
    if (attrData.length <= 1) {
      attr.appendRow(['Opening_Headcount_Jan_1_2027', '2027-01-01', 0, 'Opening headcount on 1 Jan 2027']);
      for (let m = 1; m <= 12; m++) {
        const key = YEAR + '-' + String(m).padStart(2, '0');
        attr.appendRow([key, MONTH_LABELS[m - 1] + ' ' + YEAR, 0, '']);
      }
    }

    // Seed default settings if empty.
    const clients = getValues(SHEET_CLIENTS);
    if (clients.length <= 1) {
      [['Client_A', 'Example Client (edit me)']].forEach(function(c) {
        getSheet(SHEET_CLIENTS).appendRow([uuid(), c[1], true]);
      });
    }
    const recs = getValues(SHEET_RECRUITERS);
    if (recs.length <= 1) {
      getSheet(SHEET_RECRUITERS).appendRow([uuid(), 'Recruiter (edit me)', true]);
    }

    // Seed default admin user if the Admin_Users tab is empty.
    adminSheet();

    // Properties defaults.
    const props = PropertiesService.getScriptProperties();
    if (!props.getProperty('ALERT_RECIPIENTS')) {
      props.setProperty('ALERT_RECIPIENTS', '');
    }
    return 'Database setup complete.';
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------
// Web App entry point — POST routing with token auth
// ---------------------------------------------------------------------------

function doPost(e) {
  try {
    let body = {};
    if (e && e.postData && e.postData.contents) {
      body = JSON.parse(e.postData.contents);
    } else if (e && e.parameter && e.parameter.payload) {
      body = JSON.parse(e.parameter.payload);
    }
    return routeAction(body);
  } catch (err) {
    return json({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

// GET entry point: browsers convert POST->GET when following the /exec 302
// redirect, dropping the body. The frontend therefore sends the JSON payload
// as a ?payload= query parameter, which survives the redirect.
function doGet(e) {
  try {
    let body = {};
    if (e && e.parameter) {
      if (e.parameter.payload) {
        body = JSON.parse(e.parameter.payload);
      } else {
        body = e.parameter;
      }
    }
    return routeAction(body);
  } catch (err) {
    return json({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

function routeAction(body) {
  try {
    const action = body.action || '';

    // Login is the only unauthenticated route.
    if (action === 'login') return login(body);

    if (!requireAuth(body.token)) {
      return json({ ok: false, error: 'Unauthorized', code: 401 });
    }

    switch (action) {
      case 'logout':
        CacheService.getScriptCache().remove('sess:' + body.token);
        return json({ ok: true });
      case 'getMeta': return handleGetMeta();
      case 'getRoster': return handleGetRoster();
      case 'saveEmployee': return handleSaveEmployee(body);
      case 'deleteEmployee': return handleDeleteEmployee(body);
      case 'extendContract': return handleExtendContract(body);
      case 'logExit': return handleLogExit(body);
      case 'getExits': return handleGetExits();
      case 'deleteExit': return handleDeleteExit(body);
      case 'getAttrition': return handleGetAttrition();
      case 'saveAttrition': return handleSaveAttrition(body);
      case 'getHouseList': return handleGetHouseList();
      case 'listClients': return handleListSettings(SHEET_CLIENTS, CLIENT_HEADERS, 'Client_Name');
      case 'listRecruiters': return handleListSettings(SHEET_RECRUITERS, RECRUITER_HEADERS, 'Recruiter_Name');
      case 'saveClient': return handleSaveSetting(body, SHEET_CLIENTS, CLIENT_HEADERS, 'Client_Name', 'Client_ID');
      case 'saveRecruiter': return handleSaveSetting(body, SHEET_RECRUITERS, RECRUITER_HEADERS, 'Recruiter_Name', 'Recruiter_ID');
      case 'toggleSetting': return handleToggleSetting(body);
      case 'deleteSetting': return handleDeleteSetting(body);
      case 'listAdmins': return handleListAdmins();
      case 'saveAdmin': return handleSaveAdmin(body);
      case 'toggleAdmin': return handleToggleAdmin(body);
      case 'deleteAdmin': return handleDeleteAdmin(body);
      case 'exportData': return handleExport(body);
      default:
        return json({ ok: false, error: 'Unknown action: ' + action });
    }
  } catch (err) {
    return json({ ok: false, error: String(err && err.message ? err.message : err) });
  }
}

// ---------------------------------------------------------------------------
// Meta / shared data
// ---------------------------------------------------------------------------

function handleGetMeta() {
  const clients = getValues(SHEET_CLIENTS).slice(1)
    .filter(function(r) { return r[2] === true || r[2] === 'TRUE' || r[2] === 'true'; })
    .map(function(r) { return r[1]; });
  const recruiters = getValues(SHEET_RECRUITERS).slice(1)
    .filter(function(r) { return r[2] === true || r[2] === 'TRUE' || r[2] === 'true'; })
    .map(function(r) { return r[1]; });
  return json({
    ok: true,
    today: todaySast(),
    exitCategories: EXIT_CATEGORIES,
    clients: clients,
    recruiters: recruiters
  });
}

function readTable(name, headers) {
  ensureHeaders(name, headers);
  const data = getValues(name).slice(1);
  return data.map(function(row) {
    const obj = {};
    headers.forEach(function(h, i) { obj[h] = row[i]; });
    return obj;
  });
}

// ---------------------------------------------------------------------------
// Salary helpers
// ---------------------------------------------------------------------------

function computeSalary(payType, hourlyRate, monthlySalary) {
  hourlyRate = parseFloat(hourlyRate) || 0;
  monthlySalary = parseFloat(monthlySalary) || 0;
  if (payType === 'Hourly') {
    return {
      hourlyRate: hourlyRate,
      monthlySalary: Math.round(hourlyRate * 8 * 22 * 100) / 100
    };
  }
  return {
    hourlyRate: Math.round((monthlySalary / WORK_HOURS_MONTH) * 100) / 100,
    monthlySalary: monthlySalary
  };
}

// ---------------------------------------------------------------------------
// Roster
// ---------------------------------------------------------------------------

function handleGetRoster() {
  const rows = readTable(SHEET_ROSTER, ROSTER_HEADERS);
  return json({ ok: true, rows: rows });
}

function handleSaveEmployee(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const p = body.payload || {};
    if (!p.Full_Name) return json({ ok: false, error: 'Full_Name is required' });
    const sal = computeSalary(p.Pay_Type, p.Hourly_Rate, p.Monthly_Salary);
    const sh = ensureHeaders(SHEET_ROSTER, ROSTER_HEADERS);
    const data = sh.getDataRange().getValues();
    const row = [
      p.Record_ID || uuid(),
      p.Employee_No || '', p.Full_Name || '', p.ID_Passport || '',
      p.Contact_No || '', p.Email_Address || '', p.Client || '',
      p.Position || '', p.Supervisor || '', p.CEO_COO || '',
      p.Account_Manager || '', p.Work_Address || '',
      p.Start_Date || '', p.End_Date || '',
      p.Pay_Type === 'Hourly' ? 'Hourly' : 'Monthly',
      sal.hourlyRate, sal.monthlySalary,
      p.Status === 'Exited' ? 'Exited' : 'Active',
      nowIso()
    ];
    const id = row[0];
    let found = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) { found = i + 1; break; }
    }
    if (found > 0) {
      sh.getRange(found, 1, 1, ROSTER_HEADERS.length).setValues([row]);
      audit('UPDATE', SHEET_ROSTER, id, 'Updated employee ' + p.Full_Name);
    } else {
      sh.appendRow(row);
      audit('CREATE', SHEET_ROSTER, id, 'Created employee ' + p.Full_Name);
    }
    return json({ ok: true, recordId: id });
  } finally {
    lock.releaseLock();
  }
}

function handleDeleteEmployee(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const id = body.recordId;
    const sh = getSheet(SHEET_ROSTER);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        sh.deleteRow(i + 1);
        audit('DELETE', SHEET_ROSTER, id, 'Deleted employee record');
        return json({ ok: true });
      }
    }
    return json({ ok: false, error: 'Record not found' });
  } finally {
    lock.releaseLock();
  }
}

function handleExtendContract(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const p = body.payload || {};
    const sh = getSheet(SHEET_ROSTER);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === p.Record_ID) {
        data[i][13] = p.End_Date || data[i][13]; // End_Date
        data[i][18] = nowIso(); // Last_Updated
        sh.getRange(i + 1, 1, 1, ROSTER_HEADERS.length).setValues([data[i]]);
        audit('EXTEND', SHEET_ROSTER, p.Record_ID, 'End date extended to ' + data[i][13]);
        return json({ ok: true });
      }
    }
    return json({ ok: false, error: 'Record not found' });
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------
// Exits
// ---------------------------------------------------------------------------

function computeExitDerived(startDate, endDate) {
  const s = new Date(String(startDate).slice(0, 10) + 'T00:00:00Z').getTime();
  const e = new Date(String(endDate).slice(0, 10) + 'T00:00:00Z').getTime();
  if (isNaN(s) || isNaN(e)) return { days: 0, within90: 'N/A' };
  const days = Math.max(0, Math.floor((e - s) / 86400000));
  return { days: days, within90: days <= 90 ? 'Yes' : 'No' };
}

function buildExitRow(p, sourceRecordId) {
  const cat = p.Exit_Category || '';
  if (EXIT_CATEGORIES.indexOf(cat) === -1) {
    throw new Error('Invalid Exit_Category');
  }
  const derived = computeExitDerived(p.Start_Date, p.End_Date);
  const sal = computeSalary(p.Pay_Type, p.Hourly_Rate, p.Monthly_Salary);
  return [
    p.Exit_ID || uuid(),
    sourceRecordId || p.Source_Record_ID || '',
    p.Employee_No || '', p.Full_Name || '', p.ID_Passport || '',
    p.Contact_No || '', p.Email_Address || '', p.Client_Site || '',
    p.Position || '', p.Supervisor || '',
    p.Pay_Type === 'Hourly' ? 'Hourly' : 'Monthly',
    sal.hourlyRate, sal.monthlySalary,
    p.Start_Date || '', p.End_Date || '',
    derived.days, derived.within90,
    cat, EXIT_BUCKETS[cat],
    p.Main_Exit_Reason || '',
    p.Exit_Interview_Done || 'N/A',
    p.Redeployment_Offered || 'N/A',
    p.Regretted_Loss || 'N/A',
    p.Recruiter || '', p.Notes || '',
    nowIso()
  ];
}

function appendExit(p, sourceRecordId) {
  const sh = ensureHeaders(SHEET_EXITS, EXITS_HEADERS);
  const row = buildExitRow(p, sourceRecordId);
  sh.appendRow(row);
  return row[0];
}

function handleLogExit(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const p = body.payload || {};
    if (!p.Full_Name || !p.Exit_Category) {
      return json({ ok: false, error: 'Full_Name and Exit_Category are required' });
    }
    let exitId;
    let rosterId = p.Source_Record_ID || null;
    if (rosterId) {
      // Terminate from roster: update roster status then write exit row.
      const rsh = getSheet(SHEET_ROSTER);
      const rdata = rsh.getDataRange().getValues();
      for (let i = 1; i < rdata.length; i++) {
        if (rdata[i][0] === rosterId) {
          rdata[i][13] = p.End_Date || rdata[i][13];
          rdata[i][17] = 'Exited';
          rdata[i][18] = nowIso();
          rsh.getRange(i + 1, 1, 1, ROSTER_HEADERS.length).setValues([rdata[i]]);
          break;
        }
      }
      exitId = appendExit(p, rosterId);
      audit('TERMINATE', SHEET_ROSTER, rosterId, 'Logged exit ' + exitId + ' for ' + p.Full_Name);
    } else {
      exitId = appendExit(p, '');
      audit('LOG_EXIT', SHEET_EXITS, exitId, 'Standalone exit for ' + p.Full_Name);
    }
    audit('CREATE', SHEET_EXITS, exitId, 'Exit logged: ' + p.Exit_Category);
    return json({ ok: true, exitId: exitId });
  } finally {
    lock.releaseLock();
  }
}

function handleGetExits() {
  const rows = readTable(SHEET_EXITS, EXITS_HEADERS);
  return json({ ok: true, rows: rows });
}

function handleDeleteExit(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const id = body.exitId || body.recordId;
    const sh = getSheet(SHEET_EXITS);
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === id) {
        sh.deleteRow(i + 1);
        audit('DELETE', SHEET_EXITS, id, 'Deleted exit record');
        return json({ ok: true });
      }
    }
    return json({ ok: false, error: 'Record not found' });
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------
// Attrition 2027 — server-side aggregation
// ---------------------------------------------------------------------------

function readAttritionInputs() {
  const data = getValues(SHEET_ATTRITION);
  let opening = 0;
  const months = [];
  for (let i = 1; i < data.length; i++) {
    const row = data[i];
    if (!row[0]) continue;
    if (String(row[0]).indexOf('Opening_Headcount') === 0) {
      opening = parseInt(row[2], 10) || 0;
    } else if (String(row[0]).indexOf(YEAR + '-') === 0) {
      months.push({
        monthKey: String(row[0]),
        monthLabel: String(row[1] || ''),
        newStarts: parseInt(row[2], 10) || 0,
        comments: String(row[3] || '')
      });
    }
  }
  months.sort(function(a, b) { return a.monthKey < b.monthKey ? -1 : 1; });
  // Auto-seed the 12 monthly rows if the tab was never initialized.
  if (months.length === 0) {
    const sh = ensureHeaders(SHEET_ATTRITION, ATTRITION_HEADERS);
    if (opening === 0 && sh.getLastRow() <= 1) {
      sh.appendRow(['Opening_Headcount_Jan_1_2027', '2027-01-01', 0, 'Opening headcount on 1 Jan 2027']);
    }
    for (let m = 1; m <= 12; m++) {
      const key = YEAR + '-' + String(m).padStart(2, '0');
      sh.appendRow([key, MONTH_LABELS[m - 1] + ' ' + YEAR, 0, '']);
      months.push({ monthKey: key, monthLabel: MONTH_LABELS[m - 1] + ' ' + YEAR, newStarts: 0, comments: '' });
    }
  }
  return { opening: opening, months: months };
}

function computeAttrition(exitsRows) {
  const inputs = readAttritionInputs();
  // Bucket counts per month.
  const byMonth = {};
  exitsRows.forEach(function(r) {
    const end = String(r.End_Date || '');
    if (end.length < 7 || end.indexOf(YEAR + '-') !== 0) return;
    const key = end.slice(0, 7);
    if (!byMonth[key]) {
      byMonth[key] = { buckets: {}, within90: 0, total: 0 };
    }
    const b = r.Exit_Bucket || 'Other Exits';
    byMonth[key].buckets[b] = (byMonth[key].buckets[b] || 0) + 1;
    byMonth[key].total += 1;
    if (String(r.Left_Within_90_Days) === 'Yes') byMonth[key].within90 += 1;
  });

  let openingHC = inputs.opening;
  const table = inputs.months.map(function(m) {
    const counts = byMonth[m.monthKey] || { buckets: {}, within90: 0, total: 0 };
    const totalExits = counts.total;
    const b = counts.buckets || {};
    const closingHC = openingHC + m.newStarts - totalExits;
    const avgHC = (openingHC + closingHC) / 2;
    const row = {
      monthKey: m.monthKey,
      monthLabel: m.monthLabel,
      openingHC: openingHC,
      newStarts: m.newStarts,
      contractEnded: b['Contract / Assignment Ended'] || 0,
      resignations: b['Resignations'] || 0,
      dismissals: b['Dismissals'] || 0,
      otherExits: b['Other Exits'] || 0,
      totalExits: totalExits,
      closingHC: closingHC,
      netChange: m.newStarts - totalExits,
      avgHC: Math.round(avgHC * 100) / 100,
      attritionPct: avgHC > 0 ? Math.round((totalExits / avgHC) * 10000) / 100 : 0,
      resignationPct: avgHC > 0 ? Math.round(((b['Resignations'] || 0) / avgHC) * 10000) / 100 : 0,
      leftWithin90: counts.within90,
      comments: m.comments
    };
    openingHC = closingHC;
    return row;
  });

  const totals = table.reduce(function(acc, r) {
    acc.newStarts += r.newStarts;
    acc.totalExits += r.totalExits;
    acc.leftWithin90 += r.leftWithin90;
    acc.contractEnded += r.contractEnded;
    acc.resignations += r.resignations;
    acc.dismissals += r.dismissals;
    acc.otherExits += r.otherExits;
    return acc;
  }, { newStarts: 0, totalExits: 0, leftWithin90: 0, contractEnded: 0, resignations: 0, dismissals: 0, otherExits: 0 });

  const headcountNow = inputs.opening + totals.newStarts - totals.totalExits;
  const avgBase = (inputs.opening + headcountNow) / 2;
  return {
    ok: true,
    openingHeadcount: inputs.opening,
    months: table,
    totals: totals,
    ytd: {
      openingHeadcount: inputs.opening,
      newStartsYTD: totals.newStarts,
      exitsYTD: totals.totalExits,
      headcountNow: headcountNow,
      netGrowthYTD: totals.newStarts - totals.totalExits,
      attritionRateYTD: avgBase > 0 ? Math.round((totals.totalExits / avgBase) * 10000) / 100 : 0,
      exitsPctOfStarts: totals.newStarts > 0 ? Math.round((totals.totalExits / totals.newStarts) * 10000) / 100 : 0
    }
  };
}

function handleGetAttrition() {
  const exits = readTable(SHEET_EXITS, EXITS_HEADERS);
  return json(computeAttrition(exits));
}

function handleSaveAttrition(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const p = body.payload || {};
    const sh = getSheet(SHEET_ATTRITION);
    const data = sh.getDataRange().getValues();
    if (p.Opening_Headcount_Jan_1_2027 !== undefined) {
      for (let i = 1; i < data.length; i++) {
        if (String(data[i][0]).indexOf('Opening_Headcount') === 0) {
          data[i][2] = parseInt(p.Opening_Headcount_Jan_1_2027, 10) || 0;
          sh.getRange(i + 1, 3).setValue(data[i][2]);
          break;
        }
      }
      audit('UPDATE', SHEET_ATTRITION, 'config', 'Opening headcount set to ' + data[1][2]);
    }
    (p.months || []).forEach(function(m) {
      for (let i = 1; i < data.length; i++) {
        if (data[i][0] === m.Month_Key) {
          if (m.New_Starts !== undefined) sh.getRange(i + 1, 3).setValue(parseInt(m.New_Starts, 10) || 0);
          if (m.Comments !== undefined) sh.getRange(i + 1, 4).setValue(m.Comments);
          break;
        }
      }
    });
    audit('UPDATE', SHEET_ATTRITION, 'months', 'Updated ' + (p.months || []).length + ' month rows');
    const exits = readTable(SHEET_EXITS, EXITS_HEADERS);
    return json(computeAttrition(exits));
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------
// House List
// ---------------------------------------------------------------------------

function daysRemaining(endDateStr) {
  const end = new Date(String(endDateStr).slice(0, 10) + 'T00:00:00Z').getTime();
  const today = new Date(todaySast() + 'T00:00:00Z').getTime();
  if (isNaN(end)) return null;
  return Math.floor((end - today) / 86400000);
}

function handleGetHouseList() {
  const roster = readTable(SHEET_ROSTER, ROSTER_HEADERS);
  const exits = readTable(SHEET_EXITS, EXITS_HEADERS);
  const today = todaySast();

  const byClient = {};
  function bucket(client) {
    const key = client || 'Unassigned';
    if (!byClient[key]) {
      byClient[key] = {
        client: key, active: 0, exp60: 0, exp30: 0, exp15: 0, exp1: 0,
        payroll: 0, exits: 0, contractEnded: 0, resignations: 0,
        dismissals: 0, otherExits: 0, left90: 0
      };
    }
    return byClient[key];
  }

  roster.forEach(function(r) {
    if (r.Status !== 'Active') return;
    const c = bucket(r.Client);
    c.active += 1;
    c.payroll += parseFloat(r.Monthly_Salary) || 0;
    if (r.End_Date) {
      const d = daysRemaining(r.End_Date);
      if (d !== null) {
        if (d <= 0) c.exp1 += 1;
        else if (d <= 15) c.exp15 += 1;
        if (d <= 30) c.exp30 += 1;
        if (d <= 60) c.exp60 += 1;
      }
    }
  });

  exits.forEach(function(r) {
    const c = bucket(r.Client_Site);
    c.exits += 1;
    const b = r.Exit_Bucket;
    if (b === 'Contract / Assignment Ended') c.contractEnded += 1;
    else if (b === 'Resignations') c.resignations += 1;
    else if (b === 'Dismissals') c.dismissals += 1;
    else c.otherExits += 1;
    if (r.Left_Within_90_Days === 'Yes') c.left90 += 1;
  });

  const clients = Object.keys(byClient).map(function(k) {
    const c = byClient[k];
    const base = c.active + c.exits;
    c.payroll = Math.round(c.payroll * 100) / 100;
    c.attritionPct = base > 0 ? Math.round((c.exits / base) * 10000) / 100 : 0;
    return c;
  }).sort(function(a, b) { return a.client < b.client ? -1 : 1; });

  return json({ ok: true, today: today, clients: clients });
}

// ---------------------------------------------------------------------------
// Settings (Clients / Recruiters)
// ---------------------------------------------------------------------------

function handleListSettings(sheetName, headers, nameField) {
  const sh = ensureHeaders(sheetName, headers);
  const data = sh.getDataRange().getValues().slice(1);
  const rows = data.filter(function(r) { return r[1]; }).map(function(r) {
    return { id: r[0], name: r[1], active: r[2] === true || r[2] === 'TRUE' || r[2] === 'true' };
  });
  return json({ ok: true, rows: rows });
}

function handleSaveSetting(body, sheetName, headers, nameField, idField) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const p = body.payload || {};
    if (!p.name) return json({ ok: false, error: 'Name is required' });
    const sh = ensureHeaders(sheetName, headers);
    const data = sh.getDataRange().getValues();
    const row = [p.id || uuid(), p.name, p.active !== false];
    let found = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === row[0]) { found = i + 1; break; }
    }
    if (found > 0) {
      sh.getRange(found, 1, 1, headers.length).setValues([row]);
    } else {
      sh.appendRow(row);
    }
    audit('SAVE', sheetName, row[0], 'Saved ' + nameField + ': ' + p.name);
    return json({ ok: true, id: row[0] });
  } finally {
    lock.releaseLock();
  }
}

function handleToggleSetting(body) {
  const sheetName = body.sheet === 'recruiters' ? SHEET_RECRUITERS : SHEET_CLIENTS;
  const headers = sheetName === SHEET_RECRUITERS ? RECRUITER_HEADERS : CLIENT_HEADERS;
  const sh = getSheet(sheetName);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === body.id) {
      const cur = data[i][2] === true || data[i][2] === 'TRUE' || data[i][2] === 'true';
      sh.getRange(i + 1, 3).setValue(!cur);
      audit('TOGGLE', sheetName, body.id, 'Active set to ' + (!cur));
      return json({ ok: true, active: !cur });
    }
  }
  return json({ ok: false, error: 'Not found' });
}

function handleDeleteSetting(body) {
  const sheetName = body.sheet === 'recruiters' ? SHEET_RECRUITERS : SHEET_CLIENTS;
  const sh = getSheet(sheetName);
  const data = sh.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === body.id) {
      sh.deleteRow(i + 1);
      audit('DELETE', sheetName, body.id, 'Deleted setting');
      return json({ ok: true });
    }
  }
  return json({ ok: false, error: 'Not found' });
}

// ---------------------------------------------------------------------------
// Admin Users (Admin_Users tab)
// ---------------------------------------------------------------------------

function handleListAdmins() {
  const data = adminSheet().getDataRange().getValues().slice(1);
  const rows = data.filter(function(r) { return r[1]; }).map(function(r) {
    return {
      id: r[0],
      username: r[1],
      active: r[4] === true || r[4] === 'TRUE' || r[4] === 'true',
      createdAt: r[5]
    };
  });
  return json({ ok: true, rows: rows });
}

function handleSaveAdmin(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const p = body.payload || {};
    const username = String(p.Username || p.username || '').trim().toLowerCase();
    if (!username) return json({ ok: false, error: 'Username is required' });
    const sh = adminSheet();
    const data = sh.getDataRange().getValues();
    let found = -1;
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === p.Admin_ID || String(data[i][1]).toLowerCase() === username) {
        if (data[i][0] === p.Admin_ID || !p.Admin_ID) { found = i + 1; break; }
      }
    }
    if (found > 0) {
      // Update: keep existing hash unless a new password was supplied.
      if (p.Password) {
        const salt = Utilities.getUuid().slice(0, 16);
        data[found - 1][2] = hash(salt, p.Password);
        data[found - 1][3] = salt;
      }
      if (p.Active !== undefined) {
        data[found - 1][4] = p.Active === true || p.Active === 'true' || p.Active === 'TRUE';
      }
      sh.getRange(found, 1, 1, ADMIN_HEADERS.length).setValues([data[found - 1]]);
      audit('SAVE', SHEET_ADMINS, data[found - 1][0], 'Updated admin ' + username);
      return json({ ok: true, id: data[found - 1][0] });
    }
    if (!p.Password) return json({ ok: false, error: 'Password is required for new users' });
    const salt = Utilities.getUuid().slice(0, 16);
    const id = uuid();
    sh.appendRow([id, username, hash(salt, p.Password), salt, true, nowIso()]);
    audit('CREATE', SHEET_ADMINS, id, 'Created admin ' + username);
    return json({ ok: true, id: id });
  } finally {
    lock.releaseLock();
  }
}

function handleToggleAdmin(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = adminSheet();
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === body.id) {
        const cur = data[i][4] === true || data[i][4] === 'TRUE' || data[i][4] === 'true';
        sh.getRange(i + 1, 5).setValue(!cur);
        audit('TOGGLE', SHEET_ADMINS, body.id, 'Admin active set to ' + (!cur));
        return json({ ok: true, active: !cur });
      }
    }
    return json({ ok: false, error: 'Not found' });
  } finally {
    lock.releaseLock();
  }
}

function handleDeleteAdmin(body) {
  const lock = LockService.getScriptLock();
  lock.waitLock(30000);
  try {
    const sh = adminSheet();
    const data = sh.getDataRange().getValues();
    for (let i = 1; i < data.length; i++) {
      if (data[i][0] === body.id) {
        sh.deleteRow(i + 1);
        audit('DELETE', SHEET_ADMINS, body.id, 'Deleted admin user');
        return json({ ok: true });
      }
    }
    return json({ ok: false, error: 'Not found' });
  } finally {
    lock.releaseLock();
  }
}

// ---------------------------------------------------------------------------
// CSV Export
// ---------------------------------------------------------------------------

function handleExport(body) {
  const which = body.which || 'roster';
  let headers, rows;
  if (which === 'roster') {
    headers = ROSTER_HEADERS;
    rows = readTable(SHEET_ROSTER, ROSTER_HEADERS);
  } else if (which === 'exits') {
    headers = EXITS_HEADERS;
    rows = readTable(SHEET_EXITS, EXITS_HEADERS);
  } else if (which === 'attrition') {
    const res = computeAttrition(readTable(SHEET_EXITS, EXITS_HEADERS));
    headers = ['Month_Key', 'Month_Label', 'Opening_HC', 'New_Starts', 'Contract_Ended', 'Resignations', 'Dismissals', 'Other_Exits', 'Total_Exits', 'Closing_HC', 'Net_Change', 'Avg_Monthly_HC', 'Attrition_Pct', 'Resignation_Pct', 'Left_Within_90', 'Comments'];
    rows = res.months.map(function(m) {
      return { Month_Key: m.monthKey, Month_Label: m.monthLabel, Opening_HC: m.openingHC, New_Starts: m.newStarts, Contract_Ended: m.contractEnded, Resignations: m.resignations, Dismissals: m.dismissals, Other_Exits: m.otherExits, Total_Exits: m.totalExits, Closing_HC: m.closingHC, Net_Change: m.netChange, Avg_Monthly_HC: m.avgHC, Attrition_Pct: m.attritionPct, Resignation_Pct: m.resignationPct, Left_Within_90: m.leftWithin90, Comments: m.comments };
    });
  } else if (which === 'houselist') {
    const hl = JSON.parse(handleGetHouseList().getContent());
    headers = ['Client', 'Active', 'Exp60', 'Exp30', 'Exp15', 'Exp1', 'Payroll', 'Total_Exits', 'Contract_Ended', 'Resignations', 'Dismissals', 'Other_Exits', 'Left90', 'Attrition_Pct'];
    rows = hl.clients.map(function(c) {
      return { Client: c.client, Active: c.active, Exp60: c.exp60, Exp30: c.exp30, Exp15: c.exp15, Exp1: c.exp1, Payroll: c.payroll, Total_Exits: c.exits, Contract_Ended: c.contractEnded, Resignations: c.resignations, Dismissals: c.dismissals, Other_Exits: c.otherExits, Left90: c.left90, Attrition_Pct: c.attritionPct };
    });
  }
  const esc = function(v) {
    const s = String(v === null || v === undefined ? '' : v);
    return /[",\n]/.test(s) ? '"' + s.replace(/"/g, '""') + '"' : s;
  };
  const csv = [headers.join(',')].concat(rows.map(function(r) {
    return headers.map(function(h) { return esc(r[h]); }).join(',');
  })).join('\n');
  return json({ ok: true, filename: which + '.csv', csv: csv });
}

// ---------------------------------------------------------------------------
// Daily expiry digest email
// ---------------------------------------------------------------------------

function sendContractExpiryDigest() {
  const recipients = getProp('ALERT_RECIPIENTS', '');
  if (!recipients) {
    Logger.log('ALERT_RECIPIENTS not set — skipping digest.');
    return;
  }
  const roster = readTable(SHEET_ROSTER, ROSTER_HEADERS);
  const tiers = { '60': [], '30': [], '15': [], '1': [], 'Past Due': [] };
  const today = todaySast();
  roster.forEach(function(r) {
    if (r.Status !== 'Active' || !r.End_Date) return;
    const d = daysRemaining(r.End_Date);
    if (d === null || d > 60) return;
    if (d <= 0) tiers['Past Due'].push({ r: r, d: d });
    else if (d === 1) tiers['1'].push({ r: r, d: d });
    else if (d <= 15) tiers['15'].push({ r: r, d: d });
    else if (d <= 30) tiers['30'].push({ r: r, d: d });
    else tiers['60'].push({ r: r, d: d });
  });
  const total = Object.keys(tiers).reduce(function(a, k) { return a + tiers[k].length; }, 0);
  if (total === 0) {
    Logger.log('No contracts expiring within 60 days.');
    return;
  }
  const order = ['Past Due', '1', '15', '30', '60'];
  const labels = { 'Past Due': 'Past Due / Expired', '1': '1 Day Left', '15': '15 Days Left', '30': '30 Days Left', '60': '60 Days Left' };
  let html = '<h2>MMS Contract Expiry Digest — ' + today + '</h2>';
  order.forEach(function(k) {
    if (!tiers[k].length) return;
    html += '<h3>' + labels[k] + ' (' + tiers[k].length + ')</h3><ul>';
    tiers[k].forEach(function(item) {
      html += '<li><b>' + item.r.Full_Name + '</b> — ' + (item.r.Client || '') +
        ' | AM: ' + (item.r.Account_Manager || '—') +
        ' | Ends: ' + String(item.r.End_Date).slice(0, 10) +
        ' (' + item.d + 'd)</li>';
    });
    html += '</ul>';
  });
  MailApp.sendEmail({
    to: recipients,
    subject: 'MMS Contract Expiry Digest — ' + total + ' contract(s) within 60 days',
    htmlBody: html
  });
}

function installDailyTrigger() {
  // Run once in the editor to create the daily 07:30 SAST trigger.
  ScriptApp.getProjectTriggers().forEach(function(t) {
    if (t.getHandlerFunction() === 'sendContractExpiryDigest') ScriptApp.deleteTrigger(t);
  });
  ScriptApp.newTrigger('sendContractExpiryDigest')
    .timeBased()
    .atHour(7).nearMinute(30)
    .everyDays(1)
    .inTimezone('Africa/Johannesburg')
    .create();
  return 'Daily trigger installed.';
}

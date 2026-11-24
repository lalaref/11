/**
 * LaLaRef 工作人員管理系統 — Google Apps Script Backend
 * 
 * 設置步驟 SETUP INSTRUCTIONS:
 * 1. 開啟預訂管理頁使用的 Google Sheets 試算表
 * 2. 到 Extensions > Apps Script，貼上此代碼
 * 3. 部署為 Web App：Deploy > New deployment > Web app > Anyone can access
 * 4. 複製部署 URL，在 staff.html 的「Google Apps Script 網址」欄位貼上
 * 5. 密碼輸入「camby」並登入
 * 
 * 備註：此後端同時支援預訂管理頁（booking-admin.html）及工作人員管理頁（staff.html）
 */

const SHEET_ID = SpreadsheetApp.getActiveSpreadsheet().getId();

function doGet(e) {
  return handleRequest(e);
}

function doPost(e) {
  // Try to parse JSON body for staff API
  let jsonData = null;
  try {
    if (e.postData && e.postData.type === 'application/json') {
      jsonData = JSON.parse(e.postData.contents);
    }
  } catch (err) {
    // Ignore parse errors, fall back to URL params
  }
  
  // Route staff actions to staffHandleRequest
  if (jsonData && jsonData.action && jsonData.action.startsWith('staff')) {
    return staffHandleRequest(jsonData);
  }
  
  return handleRequest(e);
}

function handleRequest(e) {
  const params = e.parameter;
  const action = params.action;
  
  try {
    let result;
    switch(action) {
      case 'login': result = login(params.username, params.password); break;
      case 'getMatches': result = getMatches(params.username); break;
      case 'getMatch': result = getMatch(params.matchId); break;
      case 'addMatch': result = addMatch(JSON.parse(params.data)); break;
      case 'updateMatch': result = updateMatch(params.matchId, JSON.parse(params.data)); break;
      case 'deleteMatch': result = deleteMatch(params.matchId); break;
      case 'getReferees': result = getReferees(); break;
      case 'addReferee': result = addReferee(JSON.parse(params.data)); break;
      case 'updateReferee': result = updateReferee(JSON.parse(params.data)); break;
      case 'getAssignments': result = getAssignments(params.matchId); break;
      case 'assignReferee': result = assignReferee(JSON.parse(params.data)); break;
      case 'removeAssignment': result = removeAssignment(params.assignmentId); break;
      case 'getMySchedule': result = getMySchedule(params.username); break;
      case 'getTodayMatches': result = getTodayMatches(params.username); break;
      case 'updateAssignmentStatus': result = updateAssignmentStatus(params.assignmentId, params.status); break;
      case 'getMonthlySummary': result = getMonthlySummary(params.year, params.month, params.refereeUsername || '', params.adminUsername || ''); break;
      case 'setHourlyRate': result = setHourlyRate(params.refereeUsername, params.rate); break;
      case 'registerUser': result = registerUser(JSON.parse(params.data)); break;
      case 'changePassword': result = changePassword(params.username, params.oldPassword, params.newPassword); break;
      default: result = { success: false, message: 'Unknown action' };
    }
    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
  } catch(err) {
    return ContentService.createTextOutput(JSON.stringify({ success: false, message: err.toString() })).setMimeType(ContentService.MimeType.JSON);
  }
}

// ============ AUTH ============
function login(username, password) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === username && data[i][1] === password && data[i][5] === true) {
      return { success: true, user: { username: data[i][0], name: data[i][2], phone: data[i][3], role: data[i][4] }};
    }
  }
  return { success: false, message: '用戶名或密碼錯誤' };
}

function registerUser(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const rows = sheet.getDataRange().getValues();
  // Check if username already exists
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.username) {
      return { success: false, message: '用戶名已存在，請選擇其他用戶名' };
    }
  }
  // Referee accounts are active immediately; Admin accounts need approval (active=false)
  const isActive = data.role === 'referee' ? true : false;
  sheet.appendRow([data.username, data.password, data.name, data.phone, data.role, isActive]);
  if (data.role === 'referee') {
    return { success: true, message: '球證帳戶已建立' };
  } else {
    return { success: true, message: 'Admin 帳戶申請已提交，待審批' };
  }
}

function changePassword(username, oldPassword, newPassword) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === username) {
      if (rows[i][1] !== oldPassword) {
        return { success: false, message: '舊密碼不正確' };
      }
      sheet.getRange(i+1, 2).setValue(newPassword);
      return { success: true, message: '密碼已更新' };
    }
  }
  return { success: false, message: '找不到用戶' };
}

// ============ REFEREES ============
function getReferees() {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const data = sheet.getDataRange().getValues();
  const referees = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][4] === 'referee' && data[i][5] === true) {
      referees.push({ username: data[i][0], name: data[i][2], phone: data[i][3] });
    }
  }
  return { success: true, referees };
}

function addReferee(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  sheet.appendRow([data.username, data.password, data.name, data.phone, 'referee', true]);
  return { success: true, message: '球證已新增' };
}

function updateReferee(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === data.username) {
      if (data.name) sheet.getRange(i+1, 3).setValue(data.name);
      if (data.phone) sheet.getRange(i+1, 4).setValue(data.phone);
      if (data.password) sheet.getRange(i+1, 2).setValue(data.password);
      return { success: true, message: '球證資料已更新' };
    }
  }
  return { success: false, message: '找不到球證' };
}

// ============ MATCHES ============
function getMatches(username) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Matches');
  const aSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Assignments');
  const uSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const data = sheet.getDataRange().getValues();
  const aData = aSheet.getDataRange().getValues();
  const uData = uSheet.getDataRange().getValues();
  
  const userMap = {};
  for (let i = 1; i < uData.length; i++) userMap[uData[i][0]] = { name: uData[i][2], phone: uData[i][3] };
  
  const matches = [];
  for (let i = 1; i < data.length; i++) {
    if (data[i][9] !== 'deleted' && data[i][10] === username) {
      const matchId = data[i][0];
      const refs = [];
      for (let j = 1; j < aData.length; j++) {
        if (aData[j][1] === matchId && aData[j][4] !== 'removed') {
          const u = userMap[aData[j][2]] || {};
          refs.push({ name: u.name || aData[j][2], phone: u.phone || '', status: aData[j][4], role: aData[j][3], assignmentId: aData[j][0] });
        }
      }
      matches.push({
        id: matchId, date: data[i][1], timeStart: data[i][2], timeEnd: data[i][3],
        venue: data[i][4], venueDetails: data[i][5], format: data[i][6],
        orgName: data[i][7], refCount: data[i][8], status: data[i][9],
        createdBy: data[i][10], createdAt: data[i][11], referees: refs
      });
    }
  }
  matches.sort((a, b) => new Date(b.date) - new Date(a.date));
  return { success: true, matches };
}

function getMatch(matchId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Matches');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === matchId) {
      return { success: true, match: {
        id: data[i][0], date: data[i][1], timeStart: data[i][2], timeEnd: data[i][3],
        venue: data[i][4], venueDetails: data[i][5], format: data[i][6],
        orgName: data[i][7], refCount: data[i][8], status: data[i][9]
      }};
    }
  }
  return { success: false, message: '找不到比賽' };
}

function addMatch(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Matches');
  const id = 'M' + Date.now();
  sheet.appendRow([id, data.date, data.timeStart, data.timeEnd, data.venue, data.venueDetails || '', data.format, data.orgName || '', data.refCount || 2, 'confirmed', data.createdBy || 'admin', new Date().toISOString()]);
  return { success: true, matchId: id, message: '比賽已新增' };
}

function updateMatch(matchId, data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Matches');
  const rows = sheet.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (rows[i][0] === matchId) {
      if (data.date) sheet.getRange(i+1, 2).setValue(data.date);
      if (data.timeStart) sheet.getRange(i+1, 3).setValue(data.timeStart);
      if (data.timeEnd) sheet.getRange(i+1, 4).setValue(data.timeEnd);
      if (data.venue) sheet.getRange(i+1, 5).setValue(data.venue);
      if (data.venueDetails !== undefined) sheet.getRange(i+1, 6).setValue(data.venueDetails);
      if (data.format) sheet.getRange(i+1, 7).setValue(data.format);
      if (data.orgName !== undefined) sheet.getRange(i+1, 8).setValue(data.orgName);
      if (data.refCount) sheet.getRange(i+1, 9).setValue(data.refCount);
      if (data.status) sheet.getRange(i+1, 10).setValue(data.status);
      return { success: true, message: '比賽已更新' };
    }
  }
  return { success: false, message: '找不到比賽' };
}

function deleteMatch(matchId) {
  return updateMatch(matchId, { status: 'deleted' });
}

// ============ ASSIGNMENTS ============
function getAssignments(matchId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Assignments');
  const users = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users').getDataRange().getValues();
  const data = sheet.getDataRange().getValues();
  const assignments = [];
  
  const userMap = {};
  for (let i = 1; i < users.length; i++) {
    userMap[users[i][0]] = { name: users[i][2], phone: users[i][3] };
  }
  
  for (let i = 1; i < data.length; i++) {
    if (data[i][1] === matchId && data[i][4] !== 'removed') {
      const ref = userMap[data[i][2]] || {};
      assignments.push({
        id: data[i][0], matchId: data[i][1], refereeUsername: data[i][2],
        role: data[i][3], status: data[i][4], notified: data[i][5],
        refereeName: ref.name || data[i][2], refereePhone: ref.phone || ''
      });
    }
  }
  return { success: true, assignments };
}

function assignReferee(data) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Assignments');
  const id = 'A' + Date.now();
  sheet.appendRow([id, data.matchId, data.refereeUsername, data.role || '球證', 'assigned', false, '']);
  return { success: true, assignmentId: id, message: '球證已分配' };
}

function removeAssignment(assignmentId) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Assignments');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === assignmentId) {
      sheet.getRange(i+1, 5).setValue('removed');
      return { success: true, message: '已移除分配' };
    }
  }
  return { success: false, message: '找不到分配記錄' };
}

function updateAssignmentStatus(assignmentId, status) {
  const sheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Assignments');
  const data = sheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === assignmentId) {
      sheet.getRange(i+1, 5).setValue(status);
      if (status === 'notified') {
        sheet.getRange(i+1, 6).setValue(true);
        sheet.getRange(i+1, 7).setValue(new Date().toISOString());
      }
      return { success: true, message: '狀態已更新' };
    }
  }
  return { success: false, message: '找不到分配記錄' };
}

// ============ SCHEDULE ============
function getMySchedule(username) {
  const aSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Assignments');
  const mSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Matches');
  const uSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const aData = aSheet.getDataRange().getValues();
  const mData = mSheet.getDataRange().getValues();
  const uData = uSheet.getDataRange().getValues();
  
  // Build user map for admin names (league names)
  const userMap = {};
  for (let i = 1; i < uData.length; i++) {
    userMap[uData[i][0]] = { name: uData[i][2], role: uData[i][4] };
  }
  
  const matchMap = {};
  for (let i = 1; i < mData.length; i++) {
    const createdBy = mData[i][10] || '';
    const creator = userMap[createdBy] || {};
    matchMap[mData[i][0]] = {
      id: mData[i][0], date: mData[i][1], timeStart: mData[i][2], timeEnd: mData[i][3],
      venue: mData[i][4], venueDetails: mData[i][5], format: mData[i][6],
      orgName: mData[i][7], status: mData[i][9], createdBy: createdBy,
      leagueName: creator.role === 'admin' ? creator.name : ''
    };
  }
  
  const schedule = [];
  for (let i = 1; i < aData.length; i++) {
    if (aData[i][2] === username && aData[i][4] !== 'removed') {
      const match = matchMap[aData[i][1]];
      if (match && match.status !== 'deleted') {
        schedule.push({ ...match, assignmentId: aData[i][0], role: aData[i][3], assignmentStatus: aData[i][4] });
      }
    }
  }
  schedule.sort((a, b) => new Date(a.date) - new Date(b.date));
  return { success: true, schedule };
}

function getTodayMatches(username) {
  const today = Utilities.formatDate(new Date(), 'Asia/Hong_Kong', 'yyyy-MM-dd');
  const mSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Matches');
  const aSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Assignments');
  const uSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const mData = mSheet.getDataRange().getValues();
  const aData = aSheet.getDataRange().getValues();
  const uData = uSheet.getDataRange().getValues();
  
  const userMap = {};
  for (let i = 1; i < uData.length; i++) userMap[uData[i][0]] = { name: uData[i][2], phone: uData[i][3] };
  
  const todayMatches = [];
  for (let i = 1; i < mData.length; i++) {
    const matchDate = Utilities.formatDate(new Date(mData[i][1]), 'Asia/Hong_Kong', 'yyyy-MM-dd');
    if (matchDate === today && mData[i][9] !== 'deleted' && mData[i][10] === username) {
      const matchId = mData[i][0];
      const refs = [];
      for (let j = 1; j < aData.length; j++) {
        if (aData[j][1] === matchId && aData[j][4] !== 'removed') {
          const u = userMap[aData[j][2]] || {};
          refs.push({ name: u.name || aData[j][2], phone: u.phone || '', status: aData[j][4], assignmentId: aData[j][0] });
        }
      }
      todayMatches.push({
        id: matchId, date: mData[i][1], timeStart: mData[i][2], timeEnd: mData[i][3],
        venue: mData[i][4], format: mData[i][6], orgName: mData[i][7], referees: refs
      });
    }
  }
  return { success: true, matches: todayMatches };
}

// ============ MONTHLY SUMMARY ============
function getMonthlySummary(year, month, refereeUsername, adminUsername) {
  const mSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Matches');
  const aSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Assignments');
  const uSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Users');
  const rSheet = SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Rates');
  const mData = mSheet.getDataRange().getValues();
  const aData = aSheet.getDataRange().getValues();
  const uData = uSheet.getDataRange().getValues();
  
  // Build user map
  const userMap = {};
  for (let i = 1; i < uData.length; i++) userMap[uData[i][0]] = { name: uData[i][2], phone: uData[i][3] };
  
  // Build rates map (referee -> hourlyRate)
  const ratesMap = {};
  if (rSheet) {
    const rData = rSheet.getDataRange().getValues();
    for (let i = 1; i < rData.length; i++) {
      ratesMap[rData[i][0]] = parseFloat(rData[i][1]) || 0;
    }
  }
  
  // Build match map
  const matchMap = {};
  for (let i = 1; i < mData.length; i++) {
    if (mData[i][9] === 'deleted') continue;
    // Filter by admin if provided
    if (adminUsername && mData[i][10] !== adminUsername) continue;
    const d = new Date(mData[i][1]);
    const mYear = d.getFullYear();
    const mMonth = d.getMonth() + 1;
    if (mYear == year && mMonth == month) {
      matchMap[mData[i][0]] = {
        id: mData[i][0], date: Utilities.formatDate(d, 'Asia/Hong_Kong', 'yyyy-MM-dd'),
        timeStart: mData[i][2], timeEnd: mData[i][3], venue: mData[i][4], format: mData[i][6]
      };
    }
  }
  
  // Group assignments by referee for the month
  const refSummary = {};
  for (let i = 1; i < aData.length; i++) {
    if (aData[i][4] === 'removed') continue;
    const matchId = aData[i][1];
    const match = matchMap[matchId];
    if (!match) continue;
    
    const refUser = aData[i][2];
    // If filtering by referee
    if (refereeUsername && refUser !== refereeUsername) continue;
    
    if (!refSummary[refUser]) {
      const u = userMap[refUser] || {};
      refSummary[refUser] = { username: refUser, name: u.name || refUser, phone: u.phone || '', hourlyRate: ratesMap[refUser] || 0, matches: [], totalHours: 0, totalPay: 0 };
    }
    
    // Calculate hours
    let hours = 2; // default
    try {
      const [sh, sm] = match.timeStart.split(':').map(Number);
      const [eh, em] = match.timeEnd.split(':').map(Number);
      hours = (eh + em/60) - (sh + sm/60);
      if (hours < 0) hours += 24;
    } catch(e) {}
    
    refSummary[refUser].matches.push({ ...match, role: aData[i][3], hours: Math.round(hours * 100) / 100 });
    refSummary[refUser].totalHours += hours;
  }
  
  // Calculate totals
  const summaries = Object.values(refSummary).map(s => {
    s.totalHours = Math.round(s.totalHours * 100) / 100;
    s.totalPay = Math.round(s.totalHours * s.hourlyRate * 100) / 100;
    s.matches.sort((a, b) => a.date.localeCompare(b.date));
    return s;
  });
  
  return { success: true, summaries, year: parseInt(year), month: parseInt(month) };
}

function setHourlyRate(refereeUsername, rate) {
  const ss = SpreadsheetApp.getActiveSpreadsheet();
  let rSheet = ss.getSheetByName('Rates');
  if (!rSheet) {
    rSheet = ss.insertSheet('Rates');
    rSheet.appendRow(['username', 'hourlyRate']);
  }
  const data = rSheet.getDataRange().getValues();
  for (let i = 1; i < data.length; i++) {
    if (data[i][0] === refereeUsername) {
      rSheet.getRange(i+1, 2).setValue(parseFloat(rate));
      return { success: true, message: '時薪已更新' };
    }
  }
  rSheet.appendRow([refereeUsername, parseFloat(rate)]);
  return { success: true, message: '時薪已設定' };
}

// ============ STAFF CLOUD STORAGE ============
// This section handles staff management cloud storage (staff.html)
// Password is hardcoded as "camby" for simplicity

function staffHandleRequest(request) {
  return LaLaRefStaffPrivate_.handle(request);
}

var LaLaRefStaffPrivate_ = (function () {
  const SHEET_NAME = '_LaLaRefStaffPrivate';
  const PREFIX = 'LaLaRefStaff:';
  const LIMIT = { records: 5000, rowChars: 45000, snapshotChars: 2000000, rate: 10000000 };
  const UUID = /^[0-9a-f]{8}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{4}-[0-9a-f]{12}$/i;
  const MESSAGES = {
    SETUP_REQUIRED: 'Staff storage or administrator password is not configured.',
    UNAUTHORIZED: 'Administrator authentication is required.',
    RATE_LIMITED: 'Too many login attempts. Try again in five minutes.',
    CONFLICT: 'Staff data changed. Reload before saving.',
    INVALID_STATE: 'The staff data or save request is invalid or exceeds storage limits.',
    BUSY: 'Staff storage is busy. Please retry.',
    SERVER_ERROR: 'Staff storage is temporarily unavailable.'
  };

  function fail(code) {
    const error = new Error(MESSAGES[code]);
    error.staffCode = code;
    throw error;
  }

  function requireValid(condition) {
    if (!condition) fail('INVALID_STATE');
  }

  function digest(value) {
    return Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, value, Utilities.Charset.UTF_8)
      .map(function (byte) { return ('0' + (byte & 255).toString(16)).slice(-2); }).join('');
  }

  function equalDigest(left, right) {
    if (typeof left !== 'string' || typeof right !== 'string' || left.length !== 64 || right.length !== 64) return false;
    let difference = 0;
    for (let i = 0; i < 64; i++) difference |= left.charCodeAt(i) ^ right.charCodeAt(i);
    return difference === 0;
  }

  function login(request, passwordDigest, cache) {
    const key = PREFIX + 'loginFailures';
    const now = Date.now();
    const saved = cache.get(key);
    let failures = saved ? JSON.parse(saved) : null;
    if (!failures || failures.resetAt <= now) failures = { count: 0, resetAt: now + 300000 };
    if (failures.count >= 10) fail('RATE_LIMITED');
    const valid = typeof request.password === 'string' && request.password.length > 0 &&
      equalDigest(digest(PREFIX + 'password:' + request.password), passwordDigest);
    if (!valid) {
      failures.count++;
      cache.put(key, JSON.stringify(failures), Math.max(1, Math.ceil((failures.resetAt - now) / 1000)));
      fail(failures.count >= 10 ? 'RATE_LIMITED' : 'UNAUTHORIZED');
    }
    cache.remove(key);
    const token = (Utilities.getUuid() + Utilities.getUuid()).replace(/-/g, '').toLowerCase();
    cache.put(PREFIX + 'session:' + digest(token), JSON.stringify({ passwordDigest: passwordDigest, expiresAt: now + 3600000 }), 3600);
    return { success: true, token: token };
  }

  function authenticate(token, passwordDigest, cache) {
    if (typeof token !== 'string' || !/^[0-9a-f]{64}$/.test(token)) fail('UNAUTHORIZED');
    const key = PREFIX + 'session:' + digest(token);
    const saved = cache.get(key);
    if (!saved) fail('UNAUTHORIZED');
    const session = JSON.parse(saved);
    if (!session || !Number.isFinite(session.expiresAt) || session.expiresAt <= Date.now() ||
        !equalDigest(session.passwordDigest, passwordDigest)) {
      cache.remove(key);
      fail('UNAUTHORIZED');
    }
    return key;
  }

  function object(value) {
    return value !== null && typeof value === 'object' && !Array.isArray(value);
  }

  function fields(value, required, optional) {
    requireValid(object(value));
    const allowed = required.concat(optional || []);
    requireValid(required.every(function (key) { return Object.prototype.hasOwnProperty.call(value, key); }) &&
      Object.keys(value).every(function (key) { return allowed.indexOf(key) !== -1; }));
  }

  function text(value, maximum, allowEmpty) {
    return typeof value === 'string' && value.length <= maximum && (allowEmpty || value.trim().length > 0);
  }

  function integer(value, maximum) {
    return Number.isSafeInteger(value) && value >= 0 && value <= maximum;
  }

  function date(value) {
    if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}$/.test(value)) return false;
    const parsed = Date.parse(value + 'T00:00:00Z');
    return Number.isFinite(parsed) && new Date(parsed).toISOString().slice(0, 10) === value;
  }

  function time(value) {
    if (typeof value !== 'string' || !/^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}$/.test(value) ||
        !date(value.slice(0, 10)) || Number(value.slice(11, 13)) > 23 || Number(value.slice(14, 16)) > 59) return NaN;
    return Date.parse(value + '+08:00');
  }

  function timestamp(value) {
    return typeof value === 'string' && /^\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:[0-5]\d(?:\.\d{3})?Z$/.test(value) &&
      Number.isFinite(time(value.slice(0, 16)));
  }

  function duration(record) {
    const minutes = (time(record.end) - time(record.start)) / 60000;
    requireValid(Number.isSafeInteger(minutes) && minutes > 0);
    return minutes;
  }

  function validateState(state) {
    fields(state, ['staff', 'projects', 'assignments', 'counter']);
    requireValid(Array.isArray(state.staff) && Array.isArray(state.projects) && Array.isArray(state.assignments) &&
      integer(state.counter, Number.MAX_SAFE_INTEGER) &&
      state.staff.length + state.projects.length + state.assignments.length <= LIMIT.records);
    const ids = new Set();
    function id(record, prefix) {
      requireValid(typeof record.id === 'string' && new RegExp('^' + prefix + '(?:0|[1-9]\\d*)$').test(record.id));
      const number = Number(record.id.slice(1));
      requireValid(integer(number, state.counter) && !ids.has(record.id));
      ids.add(record.id);
    }
    state.staff.forEach(function (record) {
      fields(record, ['id', 'name', 'phone', 'role', 'rate', 'active', 'note']);
      id(record, 's');
      requireValid(text(record.name, 200) && text(record.phone, 16) && /^\+[1-9]\d{6,14}$/.test(record.phone) &&
        text(record.role, 100) && integer(record.rate, LIMIT.rate) && typeof record.active === 'boolean' && text(record.note, 10000, true));
    });
    state.projects.forEach(function (record) {
      fields(record, ['id', 'name', 'venue', 'start', 'end', 'refs', 'table'],
        ['matchType', 'createdAt', 'bookingCode', 'bookingSource', 'bookingSync', 'bookingAttempted', 'bookingSyncMessage', 'bookingStatus']);
      id(record, 'p');
      requireValid(text(record.name, 200) && text(record.venue, 500) && integer(record.refs, 99) && integer(record.table, 99));
      duration(record);
      if ('matchType' in record) requireValid(['5x5', '3x3'].indexOf(record.matchType) !== -1);
      if ('createdAt' in record) requireValid(timestamp(record.createdAt));
      if ('bookingCode' in record) requireValid(text(record.bookingCode, 128));
      if ('bookingSource' in record) requireValid(text(record.bookingSource, 2048, true));
      if ('bookingSync' in record) requireValid(['pending', 'sending', 'failed', 'uncertain', 'synced'].indexOf(record.bookingSync) !== -1);
      if ('bookingAttempted' in record) requireValid(typeof record.bookingAttempted === 'boolean');
      if ('bookingSyncMessage' in record) requireValid(text(record.bookingSyncMessage, 2000, true));
      if ('bookingStatus' in record) requireValid(text(record.bookingStatus, 64, true));
    });
    const staffIds = new Set(state.staff.map(function (record) { return record.id; }));
    const projectIds = new Set(state.projects.map(function (record) { return record.id; }));
    let total = 0;
    state.assignments.forEach(function (record) {
      fields(record, ['id', 'staff', 'project', 'role', 'start', 'end', 'breakMinutes', 'rate', 'status', 'verified', 'payment']);
      id(record, 'a');
      const minutes = duration(record);
      requireValid(staffIds.has(record.staff) && projectIds.has(record.project) && text(record.role, 100) &&
        integer(record.breakMinutes, minutes - 1) && integer(record.rate, LIMIT.rate) &&
        ['pending', 'confirmed', 'declined'].indexOf(record.status) !== -1 && typeof record.verified === 'boolean' &&
        (!record.verified || record.status === 'confirmed'));
      const product = (minutes - record.breakMinutes) * record.rate;
      requireValid(Number.isSafeInteger(product));
      total += record.status === 'declined' ? 0 : Math.round(product / 60);
      requireValid(Number.isSafeInteger(total));
      if (record.payment !== null) {
        fields(record.payment, ['date', 'method', 'reference']);
        requireValid(date(record.payment.date) && record.payment.date >= record.end.slice(0, 10) &&
          text(record.payment.method, 100) && text(record.payment.reference, 500, true));
      }
    });
    requireValid(JSON.stringify(state).length <= LIMIT.snapshotChars);
    return state;
  }

  function validateChanges(previous, next) {
    requireValid(next.counter >= previous.counter);
    const assignments = new Map(next.assignments.map(function (record) { return [record.id, record]; }));
    previous.assignments.forEach(function (record) {
      if (!record.verified && record.payment === null) return;
      const replacement = assignments.get(record.id);
      requireValid(!!replacement && ['staff', 'project', 'role', 'start', 'end', 'breakMinutes', 'rate', 'status', 'verified']
        .every(function (key) { return record[key] === replacement[key]; }));
      if (record.payment !== null && replacement.payment !== null) {
        requireValid(['date', 'method', 'reference'].every(function (key) {
          return record.payment[key] === replacement.payment[key];
        }));
      }
    });
  }

  function readStore() {
    const spreadsheet = SpreadsheetApp.getActiveSpreadsheet();
    if (!spreadsheet) fail('SETUP_REQUIRED');
    const sheet = spreadsheet.getSheetByName(SHEET_NAME);
    const rowCount = sheet ? sheet.getLastRow() : 0;
    const store = {
      spreadsheet: spreadsheet, sheet: sheet, rowCount: rowCount,
      state: { staff: [], projects: [], assignments: [], counter: 0 },
      revision: 0, updatedAt: null, mutationIds: []
    };
    if (!rowCount) return store;
    if (rowCount > LIMIT.records + 1) fail('SERVER_ERROR');
    try {
      const rows = sheet.getRange(1, 1, rowCount, 2).getValues();
      let size = 0;
      rows.forEach(function (row, index) {
        requireValid(typeof row[1] === 'string' && row[1].charAt(0) === '{' && row[1].length <= LIMIT.rowChars);
        size += row[1].length;
        requireValid(size <= LIMIT.snapshotChars);
        const record = JSON.parse(row[1]);
        if (index === 0) {
          requireValid(row[0] === 'meta');
          fields(record, ['revision', 'counter', 'mutationIds', 'updatedAt']);
          requireValid(integer(record.revision, Number.MAX_SAFE_INTEGER) && integer(record.counter, Number.MAX_SAFE_INTEGER) &&
            Array.isArray(record.mutationIds) && record.mutationIds.length <= 32 &&
            record.mutationIds.every(function (value) { return typeof value === 'string' && UUID.test(value) && value === value.toLowerCase(); }) &&
            new Set(record.mutationIds).size === record.mutationIds.length &&
            (record.revision === 0 ? record.updatedAt === null : timestamp(record.updatedAt)));
          store.revision = record.revision;
          store.updatedAt = record.updatedAt;
          store.mutationIds = record.mutationIds;
          store.state.counter = record.counter;
        } else {
          requireValid(['staff', 'project', 'assignment'].indexOf(row[0]) !== -1);
          store.state[row[0] === 'staff' ? 'staff' : row[0] + 's'].push(record);
        }
      });
      validateState(store.state);
      return store;
    } catch (error) {
      fail('SERVER_ERROR');
    }
  }

  function snapshot(store, mutationId) {
    const result = { success: true, state: store.state, revision: store.revision, updatedAt: store.updatedAt };
    if (mutationId !== undefined) result.mutationId = mutationId;
    return result;
  }

  function save(request, store) {
    requireValid(integer(request.baseRevision, Number.MAX_SAFE_INTEGER) && typeof request.mutationId === 'string' && UUID.test(request.mutationId));
    const mutationId = request.mutationId.toLowerCase();
    if (store.mutationIds.indexOf(mutationId) !== -1) return snapshot(store, request.mutationId);
    if (request.baseRevision !== store.revision) {
      return { success: false, code: 'CONFLICT', message: MESSAGES.CONFLICT, revision: store.revision };
    }
    const state = validateState(request.state);
    validateChanges(store.state, state);
    if (store.revision === Number.MAX_SAFE_INTEGER) fail('SERVER_ERROR');
    const meta = {
      revision: store.revision + 1, counter: state.counter,
      mutationIds: store.mutationIds.concat(mutationId).slice(-32), updatedAt: new Date().toISOString()
    };
    const rows = [];
    let size = 0;
    function append(type, record) {
      const json = JSON.stringify(record);
      size += json.length;
      requireValid(json.charAt(0) === '{' && json.length <= LIMIT.rowChars && size <= LIMIT.snapshotChars);
      rows.push([type, json]);
    }
    append('meta', meta);
    state.staff.forEach(function (record) { append('staff', record); });
    state.projects.forEach(function (record) { append('project', record); });
    state.assignments.forEach(function (record) { append('assignment', record); });
    while (rows.length < store.rowCount) rows.push(['', '']);
    const sheet = store.sheet || store.spreadsheet.insertSheet(SHEET_NAME);
    if (sheet.getMaxRows() < rows.length) sheet.insertRowsAfter(sheet.getMaxRows(), rows.length - sheet.getMaxRows());
    if (sheet.getMaxColumns() < 2) sheet.insertColumnsAfter(sheet.getMaxColumns(), 2 - sheet.getMaxColumns());
    sheet.getRange(1, 1, rows.length, 2).setValues(rows);
    SpreadsheetApp.flush();
    return snapshot({ state: state, revision: meta.revision, updatedAt: meta.updatedAt }, request.mutationId);
  }

  function handle(request) {
    let lock;
    let locked = false;
    let result;
    try {
      if (!object(request) || ['staffLogin', 'staffLoad', 'staffSave', 'staffLogout'].indexOf(request.action) === -1) fail('UNAUTHORIZED');
      lock = LockService.getScriptLock();
      locked = lock.tryLock(5000);
      if (!locked) fail('BUSY');
      const password = 'camby';
      const passwordDigest = digest(PREFIX + 'password:' + password);
      const cache = CacheService.getScriptCache();
      if (request.action === 'staffLogin') {
        result = login(request, passwordDigest, cache);
      } else {
        const sessionKey = authenticate(request.token, passwordDigest, cache);
        if (request.action === 'staffLogout') {
          cache.remove(sessionKey);
          result = { success: true };
        } else {
          const store = readStore();
          result = request.action === 'staffLoad' ? snapshot(store) : save(request, store);
        }
      }
    } catch (error) {
      const code = error && Object.prototype.hasOwnProperty.call(MESSAGES, error.staffCode) ? error.staffCode : 'SERVER_ERROR';
      result = { success: false, code: code, message: MESSAGES[code] };
    } finally {
      if (locked) {
        try { lock.releaseLock(); } catch (error) { /* The acquired lock also expires when execution ends. */ }
      }
    }
    return ContentService.createTextOutput(JSON.stringify(result)).setMimeType(ContentService.MimeType.JSON);
  }

  return { handle: handle };
})();

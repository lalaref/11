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
    const valid = typeof request.password === 'string' && request.password.length >= 20 &&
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
      // Persisted flags govern the lock; payment itself stays toggleable so the payroll checkbox works both ways.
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
      const password = PropertiesService.getScriptProperties().getProperty('STAFF_ADMIN_PASSWORD');
      if (typeof password !== 'string' || password.length < 20) fail('SETUP_REQUIRED');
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

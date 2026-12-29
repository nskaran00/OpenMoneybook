/*
 * OpenMoneybook — Browser-Side Google Sheets API v4 Bridge (PWA Mode)
 * =========================================================================
 * Implements a spec-compatible `window.google.script.run` bridge directly
 * against the user's own Google Sheet via Google Identity Services (OAuth 2.0)
 * + Google Sheets API v4 + Google Drive API v3.
 *
 * When running inside native Google Apps Script (`script.google.com`), this
 * file detects native `google.script.run` and exits immediately with zero
 * side effects.
 */
(function (global) {
  'use strict';

  if (
    typeof global.google !== 'undefined' &&
    global.google.script &&
    global.google.script.run &&
    !global.google.script.run.__isPwaBridge
  ) {
    return;
  }

  const STORAGE_KEYS = {
    CLIENT_ID: 'omb_pwa_client_id',
    SHEET_ID: 'omb_pwa_sheet_id',
    EMAIL: 'omb_pwa_user_email',
    SHEET_TITLE: 'omb_pwa_sheet_title'
  };

  const DEFAULT_HEADERS = {
    Transactions: [
      'TransactionID', 'Date', 'Type', 'Category', 'SourceAccount',
      'DestinationAccount', 'PaymentMode', 'Tags', 'Amount', 'Notes',
      'LinkedSplitID', 'LinkedLiabilityID', 'UpdatedAt'
    ],
    Accounts: [
      'AccountID', 'AccountName', 'AccountType', 'InitialBalance', 'IsLiquid', 'UpdatedAt'
    ],
    Liabilities: [
      'LiabilityID', 'LiabilityName', 'PrincipalAmount', 'InterestRate',
      'TenureMonths', 'LinkedCategory', 'StartDate', 'OpeningBalance', 'AsOfDate', 'ContractualEMI', 'UpdatedAt'
    ],
    Investments: [
      'InvestmentID', 'Name', 'Exchange', 'Stock Symbol', 'Category',
      'Currency', 'PurchaseFxRate', 'Quantity', 'Avg Price', 'Invested Value', 'Last Close',
      'Current Invested Value', 'Profit/Loss', '52W Low', '52W High', 'Daily Change', 'UpdatedAt'
    ],
    Splits: [
      'SplitID', 'LinkedTxnID', 'Date', 'GroupName', 'PaidBy',
      'TotalAmount', 'SplitType', 'ParticipantsJSON', 'YourShare',
      'Category', 'Status', 'Notes', 'SettlementsJSON', 'UpdatedAt'
    ],
    Goals: [
      'GoalID', 'Name', 'TargetAmount', 'CurrentAmount', 'TargetDate', 'Priority', 'UpdatedAt'
    ],
    PendingReview: [
      'EntryID', 'Date', 'Type', 'Category', 'SourceAccount',
      'DestinationAccount', 'PaymentMode', 'Tags', 'Amount', 'Notes', 'Status', 'UpdatedAt'
    ],
    History: [
      'HistoryID', 'DeletedAt', 'SourceSheet', 'RecordID', 'Summary', 'RawJSON'
    ],
    Config: [
      'SettingKey', 'SettingValue'
    ]
  };

  const ID_COL_BY_SHEET = {
    Transactions: 'TransactionID',
    Accounts: 'AccountID',
    Liabilities: 'LiabilityID',
    Investments: 'InvestmentID',
    Splits: 'SplitID',
    Goals: 'GoalID',
    PendingReview: 'EntryID',
    History: 'HistoryID',
    Config: 'SettingKey'
  };

  const FORMULA_INJECTION_RE = /^[\s]*[=+\-@\t\r]/;
  const PLAIN_NUMBER_RE = /^\s*-?\d+(?:\.\d+)?\s*$/;

  function sanitizeCell(val) {
    if (val === null || val === undefined) return '';
    if (typeof val === 'number' || typeof val === 'boolean') return val;
    const s = String(val);
    if (PLAIN_NUMBER_RE.test(s)) return s.trim();
    if (FORMULA_INJECTION_RE.test(s)) return "'" + s;
    return s;
  }

  function colIndexToLetter(idx) {
    let n = idx + 1;
    let out = '';
    while (n > 0) {
      const rem = (n - 1) % 26;
      out = String.fromCharCode(65 + rem) + out;
      n = Math.floor((n - 1) / 26);
    }
    return out;
  }

  function extractSpreadsheetId(raw) {
    const s = String(raw || '').trim();
    if (!s) return '';
    const m = s.match(/\/spreadsheets\/d\/([a-zA-Z0-9_-]{15,})/);
    if (m) return m[1];
    if (/^[a-zA-Z0-9_-]{15,}$/.test(s)) return s;
    return '';
  }

  const state = {
    accessToken: '',
    tokenExpiresAt: 0,
    tokenClient: null,
    gisLoaded: false,
    email: (typeof localStorage !== 'undefined' && localStorage.getItem(STORAGE_KEYS.EMAIL)) || '',
    spreadsheetId: (typeof localStorage !== 'undefined' && localStorage.getItem(STORAGE_KEYS.SHEET_ID)) || '',
    spreadsheetTitle: (typeof localStorage !== 'undefined' && localStorage.getItem(STORAGE_KEYS.SHEET_TITLE)) || '',
    writeQueue: Promise.resolve(),
    sheetIdMap: {}
  };

  function getConfig() {
    return global.OPENMONEYBOOK_PWA_CONFIG || {
      GOOGLE_CLIENT_ID: '',
      DEFAULT_SPREADSHEET_NAME: 'OpenMoneybook Ledger',
      SCOPES: 'https://www.googleapis.com/auth/spreadsheets https://www.googleapis.com/auth/drive.file openid email profile',
      APP_VERSION: '1.37'
    };
  }

  function getClientId() {
    const override = (typeof localStorage !== 'undefined' && localStorage.getItem(STORAGE_KEYS.CLIENT_ID)) || '';
    if (override.trim()) return override.trim();
    return String(getConfig().GOOGLE_CLIENT_ID || '').trim();
  }

  function setClientId(id) {
    const clean = String(id || '').trim();
    if (typeof localStorage !== 'undefined') {
      if (clean) localStorage.setItem(STORAGE_KEYS.CLIENT_ID, clean);
      else localStorage.removeItem(STORAGE_KEYS.CLIENT_ID);
    }
    state.tokenClient = null;
  }

  function setSpreadsheetId(id, title) {
    state.spreadsheetId = String(id || '').trim();
    if (title !== undefined) state.spreadsheetTitle = String(title || '');
    if (typeof localStorage !== 'undefined') {
      if (state.spreadsheetId) localStorage.setItem(STORAGE_KEYS.SHEET_ID, state.spreadsheetId);
      else localStorage.removeItem(STORAGE_KEYS.SHEET_ID);
      if (state.spreadsheetTitle) localStorage.setItem(STORAGE_KEYS.SHEET_TITLE, state.spreadsheetTitle);
      else localStorage.removeItem(STORAGE_KEYS.SHEET_TITLE);
    }
  }

  function loadGisScript() {
    if (state.gisLoaded && global.google && global.google.accounts && global.google.accounts.oauth2) {
      return Promise.resolve();
    }
    return new Promise((resolve, reject) => {
      if (global.google && global.google.accounts && global.google.accounts.oauth2) {
        state.gisLoaded = true;
        resolve();
        return;
      }
      const existing = document.querySelector('script[src="https://accounts.google.com/gsi/client"]');
      if (existing) {
        existing.addEventListener('load', () => { state.gisLoaded = true; resolve(); });
        existing.addEventListener('error', () => reject(new Error('Failed to load Google Sign-In library. Check your internet connection.')));
        return;
      }
      const s = document.createElement('script');
      s.src = 'https://accounts.google.com/gsi/client';
      s.async = true;
      s.defer = true;
      s.onload = () => { state.gisLoaded = true; resolve(); };
      s.onerror = () => reject(new Error('Failed to load Google Sign-In library. Check your internet connection.'));
      document.head.appendChild(s);
    });
  }

  async function requestAccessToken(interactive) {
    if (state.accessToken && Date.now() < state.tokenExpiresAt - 60000) {
      return state.accessToken;
    }
    const clientId = getClientId();
    if (!clientId) {
      throw new Error('Google Cloud OAuth Client ID is not configured yet. Set GOOGLE_CLIENT_ID in pwa-config.js or Settings.');
    }
    await loadGisScript();
    return new Promise((resolve, reject) => {
      const cfg = getConfig();
      state.tokenClient = global.google.accounts.oauth2.initTokenClient({
        client_id: clientId,
        scope: cfg.SCOPES,
        callback: (resp) => {
          if (resp && resp.error) {
            reject(new Error('Google Sign-In failed: ' + (resp.error_description || resp.error)));
            return;
          }
          if (!resp || !resp.access_token) {
            reject(new Error('Google Sign-In did not return an access token.'));
            return;
          }
          state.accessToken = resp.access_token;
          state.tokenExpiresAt = Date.now() + (Number(resp.expires_in || 3600) * 1000);
          resolve(state.accessToken);
        },
        error_callback: (err) => {
          reject(new Error('Google Sign-In popup blocked or closed: ' + (err && err.type ? err.type : 'cancelled')));
        }
      });
      state.tokenClient.requestAccessToken({ prompt: interactive ? 'select_account' : '' });
    });
  }

  async function apiFetch(url, opts) {
    const token = await requestAccessToken(false);
    const headers = Object.assign({}, (opts && opts.headers) || {}, {
      Authorization: 'Bearer ' + token
    });
    if (opts && opts.body && !headers['Content-Type']) {
      headers['Content-Type'] = 'application/json';
    }
    const res = await fetch(url, Object.assign({}, opts || {}, { headers }));
    if (res.status === 401) {
      state.accessToken = '';
      state.tokenExpiresAt = 0;
      throw new Error('Google session expired. Please tap "Reconnect Google Sheets" in Settings.');
    }
    const text = await res.text();
    let json = null;
    try { json = text ? JSON.parse(text) : {}; } catch (e) { json = { raw: text }; }
    if (!res.ok) {
      const msg = (json && json.error && json.error.message) ? json.error.message : ('HTTP ' + res.status);
      throw new Error('Google API error: ' + msg);
    }
    return json;
  }

  async function fetchUserEmail() {
    try {
      const info = await apiFetch('https://www.googleapis.com/oauth2/v3/userinfo', { method: 'GET' });
      if (info && info.email) {
        state.email = info.email;
        if (typeof localStorage !== 'undefined') localStorage.setItem(STORAGE_KEYS.EMAIL, info.email);
      }
    } catch (e) {}
    return state.email;
  }

  async function findOrCreateSpreadsheet() {
    if (state.spreadsheetId) {
      try {
        const meta = await apiFetch(
          'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(state.spreadsheetId) + '?fields=spreadsheetId,properties(title,timeZone),sheets(properties(sheetId,title))',
          { method: 'GET' }
        );
        updateSheetIdMap(meta);
        setSpreadsheetId(meta.spreadsheetId, meta.properties && meta.properties.title);
        await ensureAllSheets(meta);
        return meta;
      } catch (e) {
        // Saved spreadsheet inaccessible or deleted; fall through to search/create
      }
    }

    const targetName = getConfig().DEFAULT_SPREADSHEET_NAME || 'OpenMoneybook Ledger';
    const q = encodeURIComponent("name='" + targetName.replace(/'/g, "\\'") + "' and mimeType='application/vnd.google-apps.spreadsheet' and trashed=false");
    const list = await apiFetch(
      'https://www.googleapis.com/drive/v3/files?q=' + q + '&fields=files(id,name)&orderBy=modifiedTime%20desc&pageSize=5',
      { method: 'GET' }
    );
    if (list && Array.isArray(list.files) && list.files.length > 0) {
      const foundId = list.files[0].id;
      const meta = await apiFetch(
        'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(foundId) + '?fields=spreadsheetId,properties(title,timeZone),sheets(properties(sheetId,title))',
        { method: 'GET' }
      );
      updateSheetIdMap(meta);
      setSpreadsheetId(meta.spreadsheetId, meta.properties && meta.properties.title);
      await ensureAllSheets(meta);
      return meta;
    }

    // Create brand-new 9-sheet spreadsheet in user's own Google Drive
    const sheetDefs = Object.keys(DEFAULT_HEADERS).map((title) => ({
      properties: { title }
    }));
    const created = await apiFetch('https://sheets.googleapis.com/v4/spreadsheets', {
      method: 'POST',
      body: JSON.stringify({
        properties: { title: targetName },
        sheets: sheetDefs
      })
    });
    updateSheetIdMap(created);
    setSpreadsheetId(created.spreadsheetId, targetName);
    const valueData = Object.keys(DEFAULT_HEADERS).map((name) => ({
      range: "'" + name + "'!A1:" + colIndexToLetter(DEFAULT_HEADERS[name].length - 1) + '1',
      values: [DEFAULT_HEADERS[name]]
    }));
    await apiFetch(
      'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(created.spreadsheetId) + '/values:batchUpdate',
      {
        method: 'POST',
        body: JSON.stringify({ valueInputOption: 'RAW', data: valueData })
      }
    );
    return created;
  }

  function updateSheetIdMap(meta) {
    state.sheetIdMap = {};
    if (meta && Array.isArray(meta.sheets)) {
      meta.sheets.forEach((s) => {
        if (s.properties && s.properties.title) {
          state.sheetIdMap[s.properties.title] = s.properties.sheetId;
        }
      });
    }
  }

  async function ensureAllSheets(meta) {
    const existing = new Set((meta.sheets || []).map((s) => s.properties && s.properties.title));
    const missing = Object.keys(DEFAULT_HEADERS).filter((name) => !existing.has(name));
    if (missing.length > 0) {
      const addReqs = missing.map((title) => ({ addSheet: { properties: { title } } }));
      const batchRes = await apiFetch(
        'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(state.spreadsheetId) + ':batchUpdate',
        { method: 'POST', body: JSON.stringify({ requests: addReqs }) }
      );
      if (batchRes && Array.isArray(batchRes.replies)) {
        batchRes.replies.forEach((r) => {
          if (r && r.addSheet && r.addSheet.properties) {
            state.sheetIdMap[r.addSheet.properties.title] = r.addSheet.properties.sheetId;
          }
        });
      }
      const valueData = missing.map((name) => ({
        range: "'" + name + "'!A1:" + colIndexToLetter(DEFAULT_HEADERS[name].length - 1) + '1',
        values: [DEFAULT_HEADERS[name]]
      }));
      await apiFetch(
        'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(state.spreadsheetId) + '/values:batchUpdate',
        { method: 'POST', body: JSON.stringify({ valueInputOption: 'RAW', data: valueData }) }
      );
    }
  }

  async function readSheetRaw(sheetName) {
    const range = encodeURIComponent("'" + sheetName + "'!A1:ZZ");
    const res = await apiFetch(
      'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(state.spreadsheetId) + '/values/' + range + '?valueRenderOption=UNFORMATTED_VALUE',
      { method: 'GET' }
    );
    const values = Array.isArray(res.values) ? res.values : [];
    const expected = DEFAULT_HEADERS[sheetName];
    if (values.length === 0 && expected) {
      await writeSheetRaw(sheetName, [expected]);
      return { headers: expected.slice(), rows: [] };
    }
    let headers = (values[0] || []).map((h) => String(h || '').trim());
    let rows = values.slice(1).map((r) => {
      const padded = r.slice();
      while (padded.length < headers.length) padded.push('');
      return padded;
    });
    // Auto-add missing schema columns (e.g. ContractualEMI, UpdatedAt) cleanly
    if (expected) {
      const missingCols = expected.filter((h) => !headers.includes(h));
      if (missingCols.length > 0) {
        const startIdx = headers.length;
        const nowIso = new Date().toISOString();
        headers = headers.concat(missingCols);
        rows = rows.map((r) => {
          const next = r.slice();
          missingCols.forEach((mc) => {
            next.push(mc === 'UpdatedAt' ? nowIso : '');
          });
          return next;
        });
        await writeSheetRaw(sheetName, [headers].concat(rows));
      }
    }
    return { headers, rows };
  }

  async function writeSheetRaw(sheetName, matrix) {
    const clearRange = encodeURIComponent("'" + sheetName + "'!A1:ZZ");
    await apiFetch(
      'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(state.spreadsheetId) + '/values/' + clearRange + ':clear',
      { method: 'POST', body: JSON.stringify({}) }
    );
    if (!matrix || matrix.length === 0) return;
    const maxCols = matrix.reduce((m, r) => Math.max(m, r.length), 1);
    const sanitized = matrix.map((r, ri) => {
      const out = [];
      for (let c = 0; c < maxCols; c++) {
        const v = c < r.length ? r[c] : '';
        out.push(ri === 0 ? String(v === undefined || v === null ? '' : v) : sanitizeCell(v));
      }
      return out;
    });
    const putRange = encodeURIComponent("'" + sheetName + "'!A1:" + colIndexToLetter(maxCols - 1) + sanitized.length);
    await apiFetch(
      'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(state.spreadsheetId) + '/values/' + putRange + '?valueInputOption=RAW',
      { method: 'PUT', body: JSON.stringify({ range: "'" + sheetName + "'!A1", values: sanitized }) }
    );
  }

  async function appendRowsRaw(sheetName, rowsMatrix) {
    if (!rowsMatrix || rowsMatrix.length === 0) return;
    const sanitized = rowsMatrix.map((r) => r.map((v) => sanitizeCell(v)));
    const range = encodeURIComponent("'" + sheetName + "'!A1");
    await apiFetch(
      'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(state.spreadsheetId) + '/values/' + range + ':append?valueInputOption=RAW&insertDataOption=INSERT_ROWS',
      { method: 'POST', body: JSON.stringify({ values: sanitized }) }
    );
  }

  function rowToObj(headers, row) {
    const o = {};
    for (let i = 0; i < headers.length; i++) o[headers[i]] = i < row.length ? row[i] : '';
    return o;
  }

  function objToRow(headers, obj) {
    return headers.map((h) => (obj[h] !== undefined && obj[h] !== null ? obj[h] : ''));
  }

  function enqueue(fn) {
    const next = state.writeQueue.then(fn, fn);
    state.writeQueue = next.catch(() => {});
    return next;
  }

  // =========================================================================
  // RPC Implementations (100% Parity with Code.gs)
  // =========================================================================
  const rpc = {
    async getApplicationState() {
      const meta = await findOrCreateSpreadsheet();
      const sheetNames = Object.keys(DEFAULT_HEADERS);
      const rangesParam = sheetNames.map((n) => 'ranges=' + encodeURIComponent("'" + n + "'!A1:ZZ")).join('&');
      const batch = await apiFetch(
        'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(state.spreadsheetId) + '/values:batchGet?' + rangesParam + '&valueRenderOption=UNFORMATTED_VALUE',
        { method: 'GET' }
      );
      const archivedYears = (meta.sheets || [])
        .map((s) => s.properties && s.properties.title)
        .filter((t) => /^Transactions_\d{4}$/.test(String(t || '')))
        .map((t) => Number(t.replace('Transactions_', '')))
        .sort((a, b) => b - a);

      const cfg = getConfig();
      const payload = {
        _compact: true,
        _appName: (typeof global.DEFAULT_APP_NAME === 'string' && global.DEFAULT_APP_NAME) || 'OpenMoneybook',
        _appSubtitle: (typeof global.DEFAULT_APP_SUBTITLE === 'string' && global.DEFAULT_APP_SUBTITLE) || 'Personal Finance & Freedom',
        _appVersion: cfg.APP_VERSION || '1.37',
        _schemaVersion: '2.21',
        _sysInfo: {
          dbUrl: 'https://docs.google.com/spreadsheets/d/' + state.spreadsheetId + '/edit',
          syncedAt: new Date().toISOString(),
          deploymentAccessWarning: false,
          activeEmailPresent: Boolean(state.email),
          strictRequireActiveEmail: false,
          spreadsheetBound: false,
          pwaMode: true,
          userEmail: state.email || '',
          spreadsheetId: state.spreadsheetId,
          spreadsheetTitle: state.spreadsheetTitle || 'OpenMoneybook Ledger',
          archivedYears,
          sheetTimeZone: (meta.properties && meta.properties.timeZone) || Intl.DateTimeFormat().resolvedOptions().timeZone || 'UTC',
          pendingArchiveOp: null,
          pendingOps: []
        }
      };

      const valueRanges = (batch && batch.valueRanges) || [];
      sheetNames.forEach((name, idx) => {
        const vals = (valueRanges[idx] && Array.isArray(valueRanges[idx].values)) ? valueRanges[idx].values : [];
        if (vals.length === 0) {
          payload[name] = [DEFAULT_HEADERS[name]];
        } else {
          const hdrs = vals[0].map((h) => String(h || '').trim());
          const normRows = [hdrs];
          for (let r = 1; r < vals.length; r++) {
            const row = vals[r].slice();
            while (row.length < hdrs.length) row.push('');
            normRows.push(row);
          }
          payload[name] = normRows;
        }
      });

      return JSON.stringify(payload);
    },

    async insertRecord(sheetName, jsonPayload) {
      return enqueue(async () => {
        const obj = typeof jsonPayload === 'string' ? JSON.parse(jsonPayload) : Object.assign({}, jsonPayload);
        const { headers } = await readSheetRaw(sheetName);
        const nowIso = new Date().toISOString();
        if (headers.includes('UpdatedAt')) obj.UpdatedAt = nowIso;
        await appendRowsRaw(sheetName, [objToRow(headers, obj)]);
        return JSON.stringify({ status: 'ok', updatedAt: nowIso });
      });
    },

    async insertBatchRecords(sheetName, jsonArrayPayload) {
      return enqueue(async () => {
        const arr = typeof jsonArrayPayload === 'string' ? JSON.parse(jsonArrayPayload) : jsonArrayPayload;
        if (!Array.isArray(arr) || arr.length === 0) return JSON.stringify({ status: 'ok', count: 0 });
        const { headers } = await readSheetRaw(sheetName);
        const nowIso = new Date().toISOString();
        const matrix = arr.map((item) => {
          const copy = Object.assign({}, item);
          if (headers.includes('UpdatedAt')) copy.UpdatedAt = nowIso;
          return objToRow(headers, copy);
        });
        await appendRowsRaw(sheetName, matrix);
        return JSON.stringify({ status: 'ok', count: matrix.length, updatedAt: nowIso });
      });
    },

    async updateRecord(sheetName, idColumnName, recordId, jsonPayload) {
      return enqueue(async () => {
        const obj = typeof jsonPayload === 'string' ? JSON.parse(jsonPayload) : Object.assign({}, jsonPayload);
        const { headers, rows } = await readSheetRaw(sheetName);
        const idIdx = headers.indexOf(idColumnName);
        const updIdx = headers.indexOf('UpdatedAt');
        if (idIdx < 0) throw new Error('Column not found: ' + idColumnName);
        const target = String(recordId);
        const rowIdx = rows.findIndex((r) => String(r[idIdx]) === target);
        if (rowIdx < 0) throw new Error('Record not found: ' + target);
        const expected = obj._expectedUpdatedAt;
        if (expected && updIdx >= 0 && String(rows[rowIdx][updIdx] || '') && String(rows[rowIdx][updIdx]) !== String(expected)) {
          throw new Error('STALE_WRITE: Record was modified on another device.');
        }
        delete obj._expectedUpdatedAt;
        const nowIso = new Date().toISOString();
        const existingObj = rowToObj(headers, rows[rowIdx]);
        const merged = Object.assign({}, existingObj, obj);
        if (updIdx >= 0) merged.UpdatedAt = nowIso;
        rows[rowIdx] = objToRow(headers, merged);
        await writeSheetRaw(sheetName, [headers].concat(rows));
        return JSON.stringify({ status: 'ok', updatedAt: nowIso });
      });
    },

    async deleteRecord(sheetName, idColumnName, recordId, expectedUpdatedAt) {
      return enqueue(async () => {
        const { headers, rows } = await readSheetRaw(sheetName);
        const idIdx = headers.indexOf(idColumnName);
        const updIdx = headers.indexOf('UpdatedAt');
        const target = String(recordId);
        const rowIdx = rows.findIndex((r) => String(r[idIdx]) === target);
        if (rowIdx < 0) return JSON.stringify({ status: 'ok', deleted: false });
        if (expectedUpdatedAt && updIdx >= 0 && String(rows[rowIdx][updIdx] || '') && String(rows[rowIdx][updIdx]) !== String(expectedUpdatedAt)) {
          throw new Error('STALE_WRITE: Record was modified on another device.');
        }
        rows.splice(rowIdx, 1);
        await writeSheetRaw(sheetName, [headers].concat(rows));
        return JSON.stringify({ status: 'ok', deleted: true });
      });
    },

    async deleteToHistory(sheetName, idColumnName, recordId, expectedUpdatedAt, summaryText) {
      return enqueue(async () => {
        const { headers, rows } = await readSheetRaw(sheetName);
        const idIdx = headers.indexOf(idColumnName);
        const updIdx = headers.indexOf('UpdatedAt');
        const target = String(recordId);
        const rowIdx = rows.findIndex((r) => String(r[idIdx]) === target);
        if (rowIdx < 0) return JSON.stringify({ status: 'ok', deleted: false });
        if (expectedUpdatedAt && updIdx >= 0 && String(rows[rowIdx][updIdx] || '') && String(rows[rowIdx][updIdx]) !== String(expectedUpdatedAt)) {
          throw new Error('STALE_WRITE: Record was modified on another device.');
        }
        const recObj = rowToObj(headers, rows[rowIdx]);
        const histEntry = {
          HistoryID: 'HIST-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
          DeletedAt: new Date().toISOString(),
          SourceSheet: sheetName,
          RecordID: target,
          Summary: String(summaryText || (sheetName + ': ' + target)),
          RawJSON: JSON.stringify(recObj)
        };
        const histSheet = await readSheetRaw('History');
        await appendRowsRaw('History', [objToRow(histSheet.headers, histEntry)]);
        rows.splice(rowIdx, 1);
        await writeSheetRaw(sheetName, [headers].concat(rows));
        return JSON.stringify({ status: 'ok', historyId: histEntry.HistoryID });
      });
    },

    async unlinkAndDeleteToHistory(sheetName, idColumnName, recordId, expectedUpdatedAt, counterpartExpectedUpdatedAt, summaryText) {
      return enqueue(async () => {
        const { headers, rows } = await readSheetRaw(sheetName);
        const idIdx = headers.indexOf(idColumnName);
        const target = String(recordId);
        const rowIdx = rows.findIndex((r) => String(r[idIdx]) === target);
        if (rowIdx < 0) return JSON.stringify({ status: 'ok', deleted: false });
        const recObj = rowToObj(headers, rows[rowIdx]);
        if (sheetName === 'Transactions' && recObj.LinkedSplitID) {
          const sp = await readSheetRaw('Splits');
          const spIdIdx = sp.headers.indexOf('SplitID');
          const lTxnIdx = sp.headers.indexOf('LinkedTxnID');
          const spRowIdx = sp.rows.findIndex((r) => String(r[spIdIdx]) === String(recObj.LinkedSplitID));
          if (spRowIdx >= 0 && lTxnIdx >= 0) {
            sp.rows[spRowIdx][lTxnIdx] = '';
            const spUpdIdx = sp.headers.indexOf('UpdatedAt');
            if (spUpdIdx >= 0) sp.rows[spRowIdx][spUpdIdx] = new Date().toISOString();
            await writeSheetRaw('Splits', [sp.headers].concat(sp.rows));
          }
        } else if (sheetName === 'Splits' && recObj.LinkedTxnID) {
          const tx = await readSheetRaw('Transactions');
          const txIdIdx = tx.headers.indexOf('TransactionID');
          const lSpIdx = tx.headers.indexOf('LinkedSplitID');
          const txRowIdx = tx.rows.findIndex((r) => String(r[txIdIdx]) === String(recObj.LinkedTxnID));
          if (txRowIdx >= 0 && lSpIdx >= 0) {
            tx.rows[txRowIdx][lSpIdx] = '';
            const txUpdIdx = tx.headers.indexOf('UpdatedAt');
            if (txUpdIdx >= 0) tx.rows[txRowIdx][txUpdIdx] = new Date().toISOString();
            await writeSheetRaw('Transactions', [tx.headers].concat(tx.rows));
          }
        }
        const histSheet = await readSheetRaw('History');
        await appendRowsRaw('History', [objToRow(histSheet.headers, {
          HistoryID: 'HIST-' + Date.now() + '-' + Math.floor(Math.random() * 1000),
          DeletedAt: new Date().toISOString(),
          SourceSheet: sheetName,
          RecordID: target,
          Summary: String(summaryText || (sheetName + ': ' + target)),
          RawJSON: JSON.stringify(recObj)
        })]);
        rows.splice(rowIdx, 1);
        await writeSheetRaw(sheetName, [headers].concat(rows));
        return JSON.stringify({ status: 'ok' });
      });
    },

    async deleteLinkedPairToHistory(splitId, expectedSplitUpdatedAt, txnId, expectedTxnUpdatedAt, summaryText) {
      await rpc.deleteToHistory('Splits', 'SplitID', splitId, expectedSplitUpdatedAt, summaryText);
      if (txnId) await rpc.deleteToHistory('Transactions', 'TransactionID', txnId, expectedTxnUpdatedAt, summaryText);
      return JSON.stringify({ status: 'ok' });
    },

    async deleteBatchRecords(sheetName, idColumnName, idsJson) {
      return enqueue(async () => {
        const ids = new Set((typeof idsJson === 'string' ? JSON.parse(idsJson) : idsJson).map(String));
        const { headers, rows } = await readSheetRaw(sheetName);
        const idIdx = headers.indexOf(idColumnName);
        const kept = rows.filter((r) => !ids.has(String(r[idIdx])));
        await writeSheetRaw(sheetName, [headers].concat(kept));
        return JSON.stringify({ status: 'ok', deletedCount: rows.length - kept.length });
      });
    },

    async renameFieldValuesBatch(opsJson) {
      return enqueue(async () => {
        const ops = typeof opsJson === 'string' ? JSON.parse(opsJson) : opsJson;
        const bySheet = {};
        (ops || []).forEach((op) => {
          if (!op || !op.sheet) return;
          if (!bySheet[op.sheet]) bySheet[op.sheet] = [];
          bySheet[op.sheet].push(op);
        });
        const nowIso = new Date().toISOString();
        for (const sheetName of Object.keys(bySheet)) {
          const { headers, rows } = await readSheetRaw(sheetName);
          const updIdx = headers.indexOf('UpdatedAt');
          let changed = false;
          bySheet[sheetName].forEach((op) => {
            const colIdx = headers.indexOf(op.column);
            if (colIdx < 0) return;
            rows.forEach((r) => {
              if (String(r[colIdx]) === String(op.oldVal)) {
                r[colIdx] = op.newVal;
                if (updIdx >= 0) r[updIdx] = nowIso;
                changed = true;
              }
            });
          });
          if (changed) await writeSheetRaw(sheetName, [headers].concat(rows));
        }
        return JSON.stringify({ status: 'ok' });
      });
    },

    async renameAccountAndReferences(accountId, payloadJson) {
      return enqueue(async () => {
        const payload = typeof payloadJson === 'string' ? JSON.parse(payloadJson) : payloadJson;
        const acc = await readSheetRaw('Accounts');
        const idIdx = acc.headers.indexOf('AccountID');
        const nameIdx = acc.headers.indexOf('AccountName');
        const rowIdx = acc.rows.findIndex((r) => String(r[idIdx]) === String(accountId));
        if (rowIdx < 0) throw new Error('Account not found: ' + accountId);
        const oldName = String(acc.rows[rowIdx][nameIdx] || '');
        const newName = String(payload.AccountName || oldName);
        const nowIso = new Date().toISOString();
        const merged = Object.assign({}, rowToObj(acc.headers, acc.rows[rowIdx]), payload, { UpdatedAt: nowIso });
        delete merged._expectedUpdatedAt;
        acc.rows[rowIdx] = objToRow(acc.headers, merged);
        await writeSheetRaw('Accounts', [acc.headers].concat(acc.rows));
        if (oldName && oldName !== newName) {
          for (const sh of ['Transactions', 'PendingReview']) {
            const t = await readSheetRaw(sh);
            const sIdx = t.headers.indexOf('SourceAccount');
            const dIdx = t.headers.indexOf('DestinationAccount');
            const uIdx = t.headers.indexOf('UpdatedAt');
            let changed = false;
            t.rows.forEach((r) => {
              if (sIdx >= 0 && String(r[sIdx]) === oldName) { r[sIdx] = newName; changed = true; if (uIdx >= 0) r[uIdx] = nowIso; }
              if (dIdx >= 0 && String(r[dIdx]) === oldName) { r[dIdx] = newName; changed = true; if (uIdx >= 0) r[uIdx] = nowIso; }
            });
            if (changed) await writeSheetRaw(sh, [t.headers].concat(t.rows));
          }
        }
        return JSON.stringify({ status: 'ok', updatedAt: nowIso });
      });
    },

    async createSplitWithOptionalTransaction(splitJson, txnJson) {
      return enqueue(async () => {
        const nowIso = new Date().toISOString();
        if (txnJson) {
          const txnObj = typeof txnJson === 'string' ? JSON.parse(txnJson) : Object.assign({}, txnJson);
          const tx = await readSheetRaw('Transactions');
          if (tx.headers.includes('UpdatedAt')) txnObj.UpdatedAt = nowIso;
          await appendRowsRaw('Transactions', [objToRow(tx.headers, txnObj)]);
        }
        const spObj = typeof splitJson === 'string' ? JSON.parse(splitJson) : Object.assign({}, splitJson);
        const sp = await readSheetRaw('Splits');
        if (sp.headers.includes('UpdatedAt')) spObj.UpdatedAt = nowIso;
        await appendRowsRaw('Splits', [objToRow(sp.headers, spObj)]);
        return JSON.stringify({ status: 'ok', updatedAt: nowIso });
      });
    },

    async recordSplitSettlement(splitId, settlementJson, txnJson, expectedSplitUpdatedAt) {
      return enqueue(async () => {
        const nowIso = new Date().toISOString();
        const sp = await readSheetRaw('Splits');
        const idIdx = sp.headers.indexOf('SplitID');
        const updIdx = sp.headers.indexOf('UpdatedAt');
        const rowIdx = sp.rows.findIndex((r) => String(r[idIdx]) === String(splitId));
        if (rowIdx < 0) throw new Error('Split not found: ' + splitId);
        if (expectedSplitUpdatedAt && updIdx >= 0 && String(sp.rows[rowIdx][updIdx] || '') && String(sp.rows[rowIdx][updIdx]) !== String(expectedSplitUpdatedAt)) {
          throw new Error('STALE_WRITE: Split was modified on another device.');
        }
        if (txnJson) {
          const txnObj = typeof txnJson === 'string' ? JSON.parse(txnJson) : Object.assign({}, txnJson);
          const tx = await readSheetRaw('Transactions');
          if (tx.headers.includes('UpdatedAt')) txnObj.UpdatedAt = nowIso;
          await appendRowsRaw('Transactions', [objToRow(tx.headers, txnObj)]);
        }
        const patch = typeof settlementJson === 'string' ? JSON.parse(settlementJson) : settlementJson;
        const merged = Object.assign({}, rowToObj(sp.headers, sp.rows[rowIdx]), patch);
        if (updIdx >= 0) merged.UpdatedAt = nowIso;
        sp.rows[rowIdx] = objToRow(sp.headers, merged);
        await writeSheetRaw('Splits', [sp.headers].concat(sp.rows));
        return JSON.stringify({ status: 'ok', updatedAt: nowIso });
      });
    },

    async recordBulkSplitSettlement(allocationsJson, txnJson) {
      return enqueue(async () => {
        const nowIso = new Date().toISOString();
        const allocs = typeof allocationsJson === 'string' ? JSON.parse(allocationsJson) : allocationsJson;
        if (txnJson) {
          const txnObj = typeof txnJson === 'string' ? JSON.parse(txnJson) : Object.assign({}, txnJson);
          const tx = await readSheetRaw('Transactions');
          if (tx.headers.includes('UpdatedAt')) txnObj.UpdatedAt = nowIso;
          await appendRowsRaw('Transactions', [objToRow(tx.headers, txnObj)]);
        }
        const sp = await readSheetRaw('Splits');
        const idIdx = sp.headers.indexOf('SplitID');
        const updIdx = sp.headers.indexOf('UpdatedAt');
        (allocs || []).forEach((al) => {
          const idx = sp.rows.findIndex((r) => String(r[idIdx]) === String(al.splitId));
          if (idx >= 0) {
            const merged = Object.assign({}, rowToObj(sp.headers, sp.rows[idx]), {
              SettlementsJSON: typeof al.settlementsJson === 'string' ? al.settlementsJson : JSON.stringify(al.settlementsJson || []),
              Status: al.status
            });
            if (updIdx >= 0) merged.UpdatedAt = nowIso;
            sp.rows[idx] = objToRow(sp.headers, merged);
          }
        });
        await writeSheetRaw('Splits', [sp.headers].concat(sp.rows));
        return JSON.stringify({ status: 'ok', updatedAt: nowIso });
      });
    },

    async revertSplitSettlement(txnId, splitIdsJson, settlementId) {
      return enqueue(async () => {
        const nowIso = new Date().toISOString();
        const splitIds = new Set((typeof splitIdsJson === 'string' ? JSON.parse(splitIdsJson) : splitIdsJson).map(String));
        const sp = await readSheetRaw('Splits');
        const idIdx = sp.headers.indexOf('SplitID');
        const setIdx = sp.headers.indexOf('SettlementsJSON');
        const stIdx = sp.headers.indexOf('Status');
        const totIdx = sp.headers.indexOf('TotalAmount');
        const ysIdx = sp.headers.indexOf('YourShare');
        const pbIdx = sp.headers.indexOf('PaidBy');
        const updIdx = sp.headers.indexOf('UpdatedAt');

        sp.rows.forEach((r) => {
          if (!splitIds.has(String(r[idIdx]))) return;
          let arr = [];
          try { arr = JSON.parse(r[setIdx] || '[]'); } catch (e) { arr = []; }
          const filtered = arr.filter((s) => {
            if (settlementId && s.id && String(s.id) === String(settlementId)) return false;
            if (txnId && s.txnId && String(s.txnId) === String(txnId)) return false;
            return true;
          });
          r[setIdx] = JSON.stringify(filtered);
          const settledSum = filtered.reduce((sum, s) => sum + (Number(s.amount) || 0), 0);
          const total = Number(r[totIdx]) || 0;
          const yourShare = Number(r[ysIdx]) || 0;
          const paidByYou = String(r[pbIdx] || 'You').toLowerCase() === 'you';
          const expectedDue = paidByYou ? Math.max(0, total - yourShare) : yourShare;
          r[stIdx] = settledSum <= 0.005 ? 'Pending' : (settledSum >= expectedDue - 0.01 ? 'Settled' : 'Partial');
          if (updIdx >= 0) r[updIdx] = nowIso;
        });
        await writeSheetRaw('Splits', [sp.headers].concat(sp.rows));

        if (txnId) {
          const tx = await readSheetRaw('Transactions');
          const txIdIdx = tx.headers.indexOf('TransactionID');
          const kept = tx.rows.filter((r) => String(r[txIdIdx]) !== String(txnId));
          if (kept.length !== tx.rows.length) {
            await writeSheetRaw('Transactions', [tx.headers].concat(kept));
          }
        }
        return JSON.stringify({ status: 'ok', updatedAt: nowIso });
      });
    },

    async resumePendingOperations() {
      return JSON.stringify({ status: 'ok', resumed: 0 });
    },

    async archiveTransactionsBeforeYear(cutoffYear, updatedBalancesJson, updatedLoansJson) {
      return enqueue(async () => {
        const yrCut = Number(cutoffYear);
        const tx = await readSheetRaw('Transactions');
        const dateIdx = tx.headers.indexOf('Date');
        const byYear = {};
        const kept = [];
        tx.rows.forEach((r) => {
          const dStr = String(r[dateIdx] || '');
          const m = dStr.match(/^(\d{4})/);
          const y = m ? Number(m[1]) : yrCut;
          if (y < yrCut) {
            if (!byYear[y]) byYear[y] = [];
            byYear[y].push(r);
          } else {
            kept.push(r);
          }
        });
        const meta = await apiFetch(
          'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(state.spreadsheetId) + '?fields=sheets(properties(sheetId,title))',
          { method: 'GET' }
        );
        const existingTitles = new Set((meta.sheets || []).map((s) => s.properties && s.properties.title));
        for (const yKey of Object.keys(byYear)) {
          const shName = 'Transactions_' + yKey;
          if (!existingTitles.has(shName)) {
            await apiFetch(
              'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(state.spreadsheetId) + ':batchUpdate',
              { method: 'POST', body: JSON.stringify({ requests: [{ addSheet: { properties: { title: shName } } }] }) }
            );
            await writeSheetRaw(shName, [tx.headers].concat(byYear[yKey]));
          } else {
            await appendRowsRaw(shName, byYear[yKey]);
          }
        }
        await writeSheetRaw('Transactions', [tx.headers].concat(kept));

        if (updatedBalancesJson) {
          const balMap = JSON.parse(updatedBalancesJson);
          const acc = await readSheetRaw('Accounts');
          const idIdx = acc.headers.indexOf('AccountID');
          const balIdx = acc.headers.indexOf('InitialBalance');
          const updIdx = acc.headers.indexOf('UpdatedAt');
          const nowIso = new Date().toISOString();
          acc.rows.forEach((r) => {
            const id = String(r[idIdx]);
            if (balMap[id] !== undefined) {
              r[balIdx] = balMap[id];
              if (updIdx >= 0) r[updIdx] = nowIso;
            }
          });
          await writeSheetRaw('Accounts', [acc.headers].concat(acc.rows));
        }
        if (updatedLoansJson) {
          const loanMap = JSON.parse(updatedLoansJson);
          const liab = await readSheetRaw('Liabilities');
          const idIdx = liab.headers.indexOf('LiabilityID');
          const obIdx = liab.headers.indexOf('OpeningBalance');
          const asIdx = liab.headers.indexOf('AsOfDate');
          const updIdx = liab.headers.indexOf('UpdatedAt');
          const nowIso = new Date().toISOString();
          liab.rows.forEach((r) => {
            const id = String(r[idIdx]);
            if (loanMap[id]) {
              if (obIdx >= 0) r[obIdx] = loanMap[id].OpeningBalance;
              if (asIdx >= 0) r[asIdx] = loanMap[id].AsOfDate;
              if (updIdx >= 0) r[updIdx] = nowIso;
            }
          });
          await writeSheetRaw('Liabilities', [liab.headers].concat(liab.rows));
        }
        return JSON.stringify({ status: 'ok' });
      });
    },

    async getArchivedTransactionsForYear(year) {
      const shName = 'Transactions_' + Number(year);
      try {
        const range = encodeURIComponent("'" + shName + "'!A1:ZZ");
        const res = await apiFetch(
          'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(state.spreadsheetId) + '/values/' + range + '?valueRenderOption=UNFORMATTED_VALUE',
          { method: 'GET' }
        );
        return JSON.stringify({ _compact: true, rows: Array.isArray(res.values) ? res.values : [] });
      } catch (e) {
        return JSON.stringify({ _compact: true, rows: [] });
      }
    },

    async approvePendingRecord(recordId, txnPayload) {
      const ins = JSON.parse(await rpc.insertRecord('Transactions', txnPayload));
      await rpc.deleteRecord('PendingReview', 'EntryID', recordId);
      return JSON.stringify({ status: 'ok', updatedAt: ins.updatedAt || new Date().toISOString() });
    },

    async approveAllPendingRecords(recordsJson, entryIdsToDeleteJson) {
      await rpc.insertBatchRecords('Transactions', recordsJson);
      await rpc.deleteBatchRecords('PendingReview', 'EntryID', entryIdsToDeleteJson);
      return JSON.stringify({ status: 'ok' });
    },

    async clearAllPendingRecords() {
      return enqueue(async () => {
        await writeSheetRaw('PendingReview', [DEFAULT_HEADERS.PendingReview]);
        return JSON.stringify({ status: 'ok' });
      });
    },

    async patchConfiguration(partialPayload) {
      return enqueue(async () => {
        const patch = typeof partialPayload === 'string' ? JSON.parse(partialPayload) : partialPayload;
        const cfg = await readSheetRaw('Config');
        const map = {};
        cfg.rows.forEach((r) => { if (r[0]) map[String(r[0])] = r[1]; });
        Object.keys(patch || {}).forEach((k) => { map[k] = patch[k]; });
        const outRows = Object.keys(map).map((k) => [k, map[k]]);
        await writeSheetRaw('Config', [DEFAULT_HEADERS.Config].concat(outRows));
        return JSON.stringify({ status: 'ok' });
      });
    },

    async updateConfiguration(configPayload) {
      return rpc.patchConfiguration(configPayload);
    },

    async recordPrivacyCoverAttempt(isSuccess) {
      return enqueue(async () => {
        const cfg = await readSheetRaw('Config');
        const map = {};
        cfg.rows.forEach((r) => { if (r[0]) map[String(r[0])] = r[1]; });
        let failCount = Number(map.PrivacyCoverFailCount || 0);
        let lockUntil = Number(map.PrivacyCoverLockUntil || 0);
        if (isSuccess) {
          failCount = 0;
          lockUntil = 0;
        } else {
          failCount += 1;
          if (failCount >= 5) {
            const penalty = Math.min(300, 30 * Math.pow(2, failCount - 5));
            lockUntil = Date.now() + penalty * 1000;
          }
        }
        map.PrivacyCoverFailCount = String(failCount);
        map.PrivacyCoverLockUntil = String(lockUntil);
        const outRows = Object.keys(map).map((k) => [k, map[k]]);
        await writeSheetRaw('Config', [DEFAULT_HEADERS.Config].concat(outRows));
        return JSON.stringify({ failCount, lockUntil });
      });
    },

    async overrideBaseCurrency(newCurrencyLocale, confirmCode) {
      if (String(confirmCode || '').trim() !== 'CHANGE_CURRENCY') {
        throw new Error('Invalid confirmation code.');
      }
      return rpc.patchConfiguration({ CurrencyLocale: String(newCurrencyLocale || 'en-IN|INR|₹') });
    },

    async appendHistoryEntry(entryJson) {
      return rpc.insertRecord('History', entryJson);
    },

    async restoreHistoryRecord(histId) {
      return enqueue(async () => {
        const hist = await readSheetRaw('History');
        const idIdx = hist.headers.indexOf('HistoryID');
        const rowIdx = hist.rows.findIndex((r) => String(r[idIdx]) === String(histId));
        if (rowIdx < 0) throw new Error('History record not found.');
        const entry = rowToObj(hist.headers, hist.rows[rowIdx]);
        const targetSheet = entry.SourceSheet;
        const rawObj = JSON.parse(entry.RawJSON || '{}');
        const target = await readSheetRaw(targetSheet);
        if (target.headers.includes('UpdatedAt')) rawObj.UpdatedAt = new Date().toISOString();
        await appendRowsRaw(targetSheet, [objToRow(target.headers, rawObj)]);
        hist.rows.splice(rowIdx, 1);
        await writeSheetRaw('History', [hist.headers].concat(hist.rows));
        return JSON.stringify({ status: 'ok', sheet: targetSheet });
      });
    },

    async deleteHistoryRecords(idsJson) {
      return rpc.deleteBatchRecords('History', 'HistoryID', idsJson);
    },

    async clearAllHistoryRecords() {
      return enqueue(async () => {
        await writeSheetRaw('History', [DEFAULT_HEADERS.History]);
        return JSON.stringify({ status: 'ok' });
      });
    }
  };

  function createRunner(successCb, failureCb) {
    const runner = {
      __isPwaBridge: true,
      withSuccessHandler(fn) { return createRunner(fn, failureCb); },
      withFailureHandler(fn) { return createRunner(successCb, fn); }
    };
    Object.keys(rpc).forEach((name) => {
      runner[name] = function (...args) {
        Promise.resolve()
          .then(() => rpc[name].apply(null, args))
          .then((res) => { if (typeof successCb === 'function') successCb(res); })
          .catch((err) => {
            if (typeof failureCb === 'function') failureCb(err);
            else console.error('[OpenMoneybook PWA RPC Error]', name, err);
          });
      };
    });
    return runner;
  }

  function installBridge() {
    global.google = global.google || {};
    global.google.script = global.google.script || {};
    global.google.script.run = createRunner(null, null);
  }

  function uninstallBridge() {
    if (global.google && global.google.script && global.google.script.run && global.google.script.run.__isPwaBridge) {
      delete global.google.script.run;
    }
  }

  global.OpenMoneybookPWA = {
    isPwaMode: () => true,
    isConnected: () => Boolean(state.accessToken && state.spreadsheetId && global.google && global.google.script && global.google.script.run && global.google.script.run.__isPwaBridge),
    getClientId,
    setClientId,
    extractSpreadsheetId,
    getAuthStatus: () => ({
      connected: Boolean(state.accessToken && state.spreadsheetId),
      email: state.email || '',
      spreadsheetId: state.spreadsheetId || '',
      spreadsheetTitle: state.spreadsheetTitle || '',
      spreadsheetUrl: state.spreadsheetId ? ('https://docs.google.com/spreadsheets/d/' + state.spreadsheetId + '/edit') : '',
      clientIdConfigured: Boolean(getClientId())
    }),
    async signIn(interactive = true) {
      await requestAccessToken(interactive);
      await fetchUserEmail();
      await findOrCreateSpreadsheet();
      installBridge();
      return global.OpenMoneybookPWA.getAuthStatus();
    },
    async linkSpreadsheetById(rawInput) {
      const id = extractSpreadsheetId(rawInput);
      if (!id) throw new Error('Please enter a valid Google Sheets URL or Spreadsheet ID.');
      if (!state.accessToken) await requestAccessToken(true);
      const meta = await apiFetch(
        'https://sheets.googleapis.com/v4/spreadsheets/' + encodeURIComponent(id) + '?fields=spreadsheetId,properties(title,timeZone),sheets(properties(sheetId,title))',
        { method: 'GET' }
      );
      setSpreadsheetId(meta.spreadsheetId, meta.properties && meta.properties.title);
      updateSheetIdMap(meta);
      await ensureAllSheets(meta);
      installBridge();
      return global.OpenMoneybookPWA.getAuthStatus();
    },
    signOut() {
      const tok = state.accessToken;
      state.accessToken = '';
      state.tokenExpiresAt = 0;
      uninstallBridge();
      if (tok && global.google && global.google.accounts && global.google.accounts.oauth2) {
        try { global.google.accounts.oauth2.revoke(tok, () => {}); } catch (e) {}
      }
      return global.OpenMoneybookPWA.getAuthStatus();
    }
  };
})(typeof window !== 'undefined' ? window : globalThis);

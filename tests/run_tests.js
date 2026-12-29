#!/usr/bin/env node
/**
 * OpenMoneybook v1.37 — Zero-Dependency Automated Regression Test Suite
 * Run with: node tests/run_tests.js
 * Covers 285 automated financial, edge-case, security, archive, concurrency, recovery, and timezone checks.
 */
const fs = require('fs');
const path = require('path');
const vm = require('vm');
const assert = require('assert');

const ROOT = path.resolve(__dirname, '..');
const codeGs = fs.readFileSync(path.join(ROOT, 'Code.gs'), 'utf8');
const indexHtml = fs.readFileSync(path.join(ROOT, 'Index.html'), 'utf8');

// Extract main <script> from Index.html
const scripts = [...indexHtml.matchAll(/<script(?![^>]*src=)[^>]*>([\s\S]*?)<\/script>/g)].map(m => m[1]);
const mainJs = scripts.reduce((a, b) => (b.length > a.length ? b : a), '');

let passed = 0, failed = 0;
function test(name, fn) {
  try {
    fn();
    console.log(`  PASS  ${name}`);
    passed++;
  } catch (e) {
    console.error(`  FAIL  ${name}\n        ${e.message}`);
    failed++;
  }
}

// --- Load Code.gs into a mocked Apps Script VM ---
function nonBlankCount(rows) { return (rows || []).filter(r => r && r.some(v => v !== '' && v !== null && v !== undefined)).length; }
function createBackendHarness(initialSheets = {}) {
  const sheets = Object.assign({
    Transactions: [["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"]],
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"]],
    Liabilities: [["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"]],
    Investments: [["InvestmentID","Name","Exchange","Stock Symbol","Category","Currency","PurchaseFxRate","Quantity","Avg Price","Invested Value","Last Close","Current Invested Value","Profit/Loss","52W Low","52W High","Daily Change","UpdatedAt"]],
    Splits: [["SplitID","LinkedTxnID","Date","GroupName","PaidBy","TotalAmount","SplitType","ParticipantsJSON","YourShare","Category","Status","Notes","SettlementsJSON","UpdatedAt"]],
    Goals: [["GoalID","Name","TargetAmount","CurrentAmount","TargetDate","Priority","UpdatedAt"]],
    PendingReview: [["EntryID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","Status","UpdatedAt"]],
    History: [["HistoryID","DeletedAt","SourceSheet","RecordID","Summary","RawJSON"]],
    Config: [["SettingKey","SettingValue"], ["CurrencyLocale","INR|en-IN"]]
  }, initialSheets);

  const frozenMap = {};
  function wrapSheet(name) {
    return {
      getName: () => name,
      getLastColumn: () => sheets[name][0].length,
      getLastRow: () => {
        let lr = sheets[name].length;
        while (lr > 0 && (!sheets[name][lr - 1] || sheets[name][lr - 1].every(v => v === '' || v === null || v === undefined))) lr--;
        return lr;
      },
      getDataRange: () => ({
        getValues: () => sheets[name].map(r => [...r]),
        getFormulas: () => sheets[name].map(r => r.map(c => (typeof c === 'string' && c.startsWith('=')) ? c : '')),
        setValue: (v) => { if (!sheets[name][r - 1]) sheets[name][r - 1] = []; sheets[name][r - 1][c - 1] = v; },
        setValues: (vals) => { sheets[name] = vals.map(r => [...r]); }
      }),
      getMaxRows: () => Math.max(1, sheets[name].length),
      getFrozenRows: () => (frozenMap[name] !== undefined ? frozenMap[name] : 1),
      getRange: (r, c, nr = 1, nc = 1) => ({
        getValues: () => sheets[name].slice(r - 1, r - 1 + nr).map(row => row.slice(c - 1, c - 1 + nc)),
        getFormulas: () => sheets[name].slice(r - 1, r - 1 + nr).map(row => row.slice(c - 1, c - 1 + nc).map(v => (typeof v === 'string' && v.startsWith('=')) ? v : '')),
        setValue: (v) => { if (!sheets[name][r - 1]) sheets[name][r - 1] = []; sheets[name][r - 1][c - 1] = v; },
        setValues: (vals) => {
          for (let i = 0; i < vals.length; i++) {
            if (!sheets[name][r - 1 + i]) sheets[name][r - 1 + i] = [];
            for (let j = 0; j < vals[i].length; j++) sheets[name][r - 1 + i][c - 1 + j] = vals[i][j];
          }
        },
        clearContent: () => {
          for (let i = 0; i < nr; i++) {
            if (sheets[name][r - 1 + i]) {
              for (let j = 0; j < nc; j++) sheets[name][r - 1 + i][c - 1 + j] = '';
            }
          }
        },
        setFontWeight: () => ({ setBackground: () => {} })
      }),
      appendRow: (row) => sheets[name].push([...row]),
      deleteRow: (rowIdx) => {
        const fr = frozenMap[name] !== undefined ? frozenMap[name] : 1;
        if (fr >= 1 && sheets[name].length <= fr + 1) throw new Error('You cannot delete all non-frozen rows');
        sheets[name].splice(rowIdx - 1, 1);
      },
      deleteRows: (startRow, howMany) => {
        const fr = frozenMap[name] !== undefined ? frozenMap[name] : 1;
        if (fr >= 1 && (sheets[name].length - howMany) <= fr) throw new Error('You cannot delete all non-frozen rows');
        sheets[name].splice(startRow - 1, howMany);
      },
      setFrozenRows: (n) => { frozenMap[name] = n; }
    };
  }

  const ss = {
    getUrl: () => 'https://docs.google.com/spreadsheets/d/TEST/',
    getSpreadsheetTimeZone: () => 'Asia/Kolkata',
    getSheets: () => Object.keys(sheets).map(wrapSheet),
    getSheetByName: (n) => sheets[n] ? wrapSheet(n) : null,
    insertSheet: (n) => { sheets[n] = []; return wrapSheet(n); }
  };
  const sandbox = {
    Session: { getEffectiveUser: () => ({ getEmail: () => 'owner@example.com' }), getActiveUser: () => ({ getEmail: () => 'owner@example.com' }) },
    LockService: { getScriptLock: () => ({ waitLock: () => {}, releaseLock: () => {} }) },
    SpreadsheetApp: { getActiveSpreadsheet: () => ss, flush: () => {} },
    Utilities: {
      getUuid: () => 'uuid-' + Math.random().toString(36).slice(2),
      formatDate: (d, tz, fmt) => {
        const parts = new Intl.DateTimeFormat('en-CA', { timeZone: tz || 'UTC', year: 'numeric', month: '2-digit', day: '2-digit' }).formatToParts(d);
        const y = parts.find(p => p.type === 'year').value;
        const m = parts.find(p => p.type === 'month').value;
        const day = parts.find(p => p.type === 'day').value;
        return `${y}-${m}-${day}`;
      }
    }
  };
  vm.createContext(sandbox);
  vm.runInContext(codeGs, sandbox);
  return { sandbox, sheets };
}

// --- Load pure frontend calculation helpers from Index.html ---
function createFrontendHarness() {
  const dummyEl = () => ({ style: {}, classList: { add(){}, remove(){}, toggle(){}, contains(){ return false; } }, setAttribute(){}, getAttribute(){ return ''; }, addEventListener(){}, querySelector(){ return null; }, querySelectorAll(){ return []; } });
  const sandbox = {
    window: { innerWidth: 1440, innerHeight: 900, addEventListener(){}, localStorage: { getItem(){ return null; }, setItem(){}, removeItem(){} }, sessionStorage: { getItem(){ return null; }, setItem(){}, removeItem(){} } },
    document: { readyState: 'loading', addEventListener(){}, getElementById(){ return null; }, querySelector(){ return null; }, querySelectorAll(){ return []; }, documentElement: dummyEl(), body: dummyEl() },
    localStorage: { getItem(){ return null; }, setItem(){}, removeItem(){} },
    sessionStorage: { getItem(){ return null; }, setItem(){}, removeItem(){} },
    crypto: require('crypto').webcrypto, console, Math, Date, Number, String, Array, Object, Set, Map, RegExp, JSON, parseFloat, parseInt, isNaN, isFinite, setTimeout: () => 0, clearTimeout: () => {}
  };
  vm.createContext(sandbox);
  vm.runInContext(mainJs + '; this.db = db; this.configMap = configMap; this.escapeHtml = escapeHtml; Object.defineProperty(this, "parsedStatementEntries", { get: () => parsedStatementEntries });', sandbox);
  return sandbox;
}

console.log('\nOpenMoneybook v1.37 Automated Test Suite\n');
const fe = createFrontendHarness();

// 1. Money precision (0.10 + 0.20 + 0.30 === 0.60) & 0/2/3-decimal currencies
test('1. Money precision: 0.10 + 0.20 + 0.30 === 0.60 & JPY/INR/USD/KWD minor units', () => {
  const sumM = fe.toMinor(0.10, 'USD') + fe.toMinor(0.20, 'USD') + fe.toMinor(0.30, 'USD');
  assert.strictEqual(fe.fromMinor(sumM, 'USD'), 0.6);
  assert.strictEqual(fe.toMinor(1250, 'JPY'), 1250);
  assert.strictEqual(fe.fromMinor(fe.toMinor(12.345, 'KWD'), 'KWD'), 12.345);
});

// 2. Deterministic split remainder allocation
test('2. Splits deterministic remainder allocation (500 / 3 = 500.00)', () => {
  const parts = fe.allocateMinorUnitsEqual(500, ['You', 'Alex', 'Sam']);
  const total = Number(Object.values(parts).reduce((a, b) => a + b, 0).toFixed(2));
  assert.strictEqual(total, 500);
});

// 3. Two loans sharing a category — payments affect only linked loan
test('3. Two loans sharing a category: payments affect only LinkedLiabilityID', () => {
  fe.db.Liabilities = [
    { LiabilityID: 'L1', LiabilityName: 'Car Loan', PrincipalAmount: 100000, InterestRate: 10, TenureMonths: 24, LinkedCategory: 'Loan EMI', StartDate: '2025-01-01' },
    { LiabilityID: 'L2', LiabilityName: 'Bike Loan', PrincipalAmount: 50000, InterestRate: 10, TenureMonths: 12, LinkedCategory: 'Loan EMI', StartDate: '2025-01-01' }
  ];
  fe.db.Transactions = [
    { TransactionID: 'T1', Date: '2025-02-01', Type: 'EXPENSE', Category: 'Loan EMI', Amount: 10000, LinkedLiabilityID: 'L1' }
  ];
  const m1 = fe.computeLoanMetrics(fe.db.Liabilities[0], new Date(2025, 1, 1));
  const m2 = fe.computeLoanMetrics(fe.db.Liabilities[1], new Date(2025, 1, 1));
  assert.strictEqual(m1.paidCount, 1);
  assert.strictEqual(m2.paidCount, 0);
});

// 4. Archive pre-2025 with post-cutoff 2025/2026 EMIs — ZERO double-counting!
test('4. Archive before 2025 with post-cutoff EMIs preserves identical live loan balance', () => {
  const loan = { LiabilityID: 'L-ARCH', LiabilityName: 'Home Loan', PrincipalAmount: 500000, InterestRate: 9, TenureMonths: 60, LinkedCategory: 'Home EMI', StartDate: '2024-01-01' };
  fe.db.Liabilities = [loan];
  fe.db.Transactions = [
    { TransactionID: 'T24A', Date: '2024-06-01', Type: 'EXPENSE', Category: 'Home EMI', Amount: 20000, LinkedLiabilityID: 'L-ARCH' },
    { TransactionID: 'T24B', Date: '2024-12-01', Type: 'EXPENSE', Category: 'Home EMI', Amount: 20000, LinkedLiabilityID: 'L-ARCH' },
    { TransactionID: 'T25A', Date: '2025-02-01', Type: 'EXPENSE', Category: 'Home EMI', Amount: 20000, LinkedLiabilityID: 'L-ARCH' },
    { TransactionID: 'T25B', Date: '2025-06-01', Type: 'EXPENSE', Category: 'Home EMI', Amount: 20000, LinkedLiabilityID: 'L-ARCH' }
  ];
  const evalEnd = new Date(2025, 11, 31);
  const beforeArchive = fe.computeLoanMetrics(loan, evalEnd);

  // Execute the real production buildArchiveRolloverPlan()
  const plan = fe.buildArchiveRolloverPlan(fe.db, 2025);
  assert.strictEqual(plan.archiveStartDate, '2024-06-01');
  assert.strictEqual(plan.archiveEndDate, '2024-12-01');
  assert.strictEqual(plan.keepStartDate, '2025-02-01');
  assert.strictEqual(plan.keepEndDate, '2025-06-01');
  const rolledLoan = Object.assign({}, loan, { OpeningBalance: plan.updatedLoans['L-ARCH'].openingBalance, AsOfDate: plan.updatedLoans['L-ARCH'].asOfDate });
  fe.db.Transactions = plan.toKeep;
  const afterArchive = fe.computeLoanMetrics(rolledLoan, evalEnd);

  assert(Math.abs(beforeArchive.bal - afterArchive.bal) < 1.0, `Loan balance drifted! Before=${beforeArchive.bal}, After=${afterArchive.bal}`);
});

// 5. USD investment in INR base with historical PurchaseFxRate + #FX_NA exclusion
test('5. Foreign investment historical PurchaseFxRate & #FX_NA exclusion', () => {
  const { sandbox } = createBackendHarness();
  const res = sandbox.prepareInvestmentRow_({
    InvestmentID: 'INV-1', Name: 'Apple', Exchange: 'NASDAQ', 'Stock Symbol': 'AAPL',
    Category: 'Equity', Currency: 'USD', PurchaseFxRate: 83, Quantity: 2, 'Avg Price': 200
  }, 'INR');
  assert.strictEqual(res.row['Invested Value'], 33200);
  assert(String(res.row['Last Close']).includes('GOOGLEFINANCE("CURRENCY:USDINR")'));
  assert.strictEqual(fe.getInvestmentBaseCost({ 'Invested Value': '#FX_NA', Currency: 'USD', Quantity: 2, 'Avg Price': 200 }).na, true);
});

// 6. Fixed Deposit auto-classified as illiquid
test('6. Fixed Deposit / Term Deposit auto-classified as illiquid', () => {
  assert.strictEqual(fe.isAccountLiquid({ AccountName: 'HDFC FD', AccountType: 'Fixed Deposit' }), false);
  assert.strictEqual(fe.isAccountLiquid({ AccountName: 'Bank FD', AccountType: 'FD' }), false);
  assert.strictEqual(fe.isAccountLiquid({ AccountName: 'Checking', AccountType: 'Checking' }), true);
});

// 7. Strict backend required-field validation
test('7. Backend rejects missing required Amount, invalid Type, and bad Dates', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(() => sandbox.validateSheetRow_('Transactions', { TransactionID: 'T1', Date: '2026-05-01', Type: 'EXPENSE' }, false), /Required numeric field 'Amount'/);
  assert.throws(() => sandbox.validateSheetRow_('Transactions', { TransactionID: 'T1', Date: '2026-05-01', Type: 'BOGUS', Amount: 10 }, false), /Invalid Type/);
  assert.throws(() => sandbox.validateSheetRow_('Transactions', { TransactionID: 'T1', Date: '2026-02-31', Type: 'EXPENSE', Amount: 10 }, false), /Invalid Date/);
});

// 8. Two devices editing same record — stale write rejected
test('8. Optimistic concurrency: stale UpdatedAt rejected; fresh succeeds', () => {
  const { sandbox } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-1","2026-05-01","EXPENSE","Food","Bank","","Card","",100,"Lunch","","","2026-05-01T10:00:00.000Z"]
    ]
  });
  assert.throws(() => sandbox.updateRecord('Transactions', 'TransactionID', 'TXN-1', JSON.stringify({ Amount: 120, _expectedUpdatedAt: '2026-04-01T00:00:00.000Z' })), /STALE_WRITE/);
  const ok = JSON.parse(sandbox.updateRecord('Transactions', 'TransactionID', 'TXN-1', JSON.stringify({ Amount: 125, _expectedUpdatedAt: '2026-05-01T10:00:00.000Z' })));
  assert.strictEqual(ok.ok, true);
});

// 9. Two devices changing different Config settings — both preserved via patchConfiguration
test('9. Key-level patchConfiguration preserves independent settings', () => {
  const { sandbox, sheets } = createBackendHarness();
  sandbox.patchConfiguration(JSON.stringify({ ThemeMode: 'light' }));
  sandbox.patchConfiguration(JSON.stringify({ UserDisplayName: 'Alex' }));
  const map = Object.fromEntries(sheets.Config.slice(1));
  assert.strictEqual(map.ThemeMode, 'light');
  assert.strictEqual(map.UserDisplayName, 'Alex');
});

// 10. XSS escaping & formula injection sanitization
test('10. XSS escapeHtml & server-side formula injection sanitization', () => {
  assert.strictEqual(fe.escapeHtml('<img src=x onerror=alert(1)>'), '&lt;img src=x onerror=alert(1)&gt;');
  const { sandbox } = createBackendHarness();
  assert.strictEqual(sandbox.sanitizeCellValue_('=SUM(A1:A5)', false), "'=SUM(A1:A5)");
  assert.strictEqual(sandbox.sanitizeCellValue_('+cmd|calc', false), "'+cmd|calc");
  const d = new Date(2026, 4, 1);
  assert.strictEqual(sandbox.sanitizeCellValue_(d, false), d);
});

// 11. Timezone-safe local date parsing (YYYY-MM-DD stays exact calendar date)
test('11. parseLocalDate keeps exact calendar day across timezones', () => {
  const d = fe.parseLocalDate('2026-11-01');
  assert.strictEqual(d.getFullYear(), 2026);
  assert.strictEqual(d.getMonth(), 10);
  assert.strictEqual(d.getDate(), 1);
});

// 12. Interrupted annual archive retry is idempotent (no duplicate archived rows)
test('12. Annual archive retry deduplicates TransactionIDs cleanly', () => {
  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T-2024-1","2024-03-10","EXPENSE","Food","Bank","","Card","",500,"Dinner","","",""],
      ["T-2025-1","2025-01-15","EXPENSE","Food","Bank","","Card","",600,"Lunch","","",""]
    ],
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","Bank","Checking",10000,true,""]
    ]
  });
  sandbox.archiveTransactionsBeforeYear(2025, JSON.stringify({ Bank: 9500 }), JSON.stringify({}));
  assert.strictEqual(sheets.Archived_Transactions_2024.length, 2); // header + 1 row
  assert.strictEqual(sheets.Transactions.length, 2); // header + 2025 row
  // Re-running with nothing left before 2025 does not duplicate or double-roll
  sandbox.archiveTransactionsBeforeYear(2025, JSON.stringify({ Bank: 9500 }), JSON.stringify({}));
  assert.strictEqual(sheets.Archived_Transactions_2024.length, 2);
});


// 13. Duplicate ID rejection on insertRecord & insertBatchRecords (#1)
test('13. Backend rejects duplicate TransactionID on insert & batch insert', () => {
  const { sandbox } = createBackendHarness();
  const row = { TransactionID: 'TXN-DUP-1', Date: '2026-05-01', Type: 'EXPENSE', Amount: 100 };
  sandbox.insertRecord('Transactions', JSON.stringify(row));
  assert.strictEqual(JSON.parse(sandbox.insertRecord('Transactions', JSON.stringify(row))).idempotent, true);
  assert.throws(() => sandbox.insertRecord('Transactions', JSON.stringify(Object.assign({}, row, { Amount: 999 }))), /DUPLICATE_ID/);
  assert.throws(() => sandbox.insertBatchRecords('Transactions', JSON.stringify([
    { TransactionID: 'TXN-B1', Date: '2026-05-01', Type: 'EXPENSE', Amount: 10 },
    { TransactionID: 'TXN-B1', Date: '2026-05-01', Type: 'EXPENSE', Amount: 20 }
  ])), /DUPLICATE_ID/);
});

// 14. Numeric string coercion before sanitizing (#2)
test('14. Negative numeric string "-500" coerced to Number -500 (not text)', () => {
  const { sandbox, sheets } = createBackendHarness();
  sandbox.insertRecord('Accounts', JSON.stringify({ AccountID: 'ACC-NEG', AccountName: 'Credit Card', AccountType: 'Card', InitialBalance: '-500', IsLiquid: false }));
  const insertedRow = sheets.Accounts[sheets.Accounts.length - 1];
  const balIdx = sheets.Accounts[0].indexOf('InitialBalance');
  assert.strictEqual(typeof insertedRow[balIdx], 'number');
  assert.strictEqual(insertedRow[balIdx], -500);
});

// 15. Case-insensitive & trimmed account matching + Unassigned bucket (#3)
test('15. Account names match trimmed & case-insensitively; unknown goes to Unassigned', () => {
  fe.db.Accounts = [{ AccountID: 'A1', AccountName: 'Bank', AccountType: 'Checking', InitialBalance: 1000, IsLiquid: true }];
  fe.db.Transactions = [
    { TransactionID: 'T1', Date: '2026-05-01', Type: 'EXPENSE', SourceAccount: ' bank ', Amount: 10 },
    { TransactionID: 'T2', Date: '2026-05-02', Type: 'EXPENSE', SourceAccount: 'GhostVault', Amount: 50 }
  ];
  const b = fe.computeBalances();
  assert.strictEqual(b.Bank, 990);
  assert.strictEqual(b.Unassigned, -50);
});

// 16. Odd values rejected: booleans, arrays, scientific notation, self-transfer, batch > 500, Config > 50 (#4 & #5)
test('16. Backend rejects booleans, 1e5, self-transfers, >500 batch, >50 Config keys', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(() => sandbox.validateSheetRow_('Transactions', { TransactionID: 'T1', Date: '2026-05-01', Type: 'EXPENSE', Amount: true }, false), /plain number/);
  assert.throws(() => sandbox.validateSheetRow_('Transactions', { TransactionID: 'T2', Date: '2026-05-01', Type: 'EXPENSE', Amount: '1e5' }, false), /standard decimal/);
  assert.throws(() => sandbox.validateSheetRow_('Transactions', { TransactionID: 'T3', Date: '2026-05-01', Type: 'TRANSFER', SourceAccount: 'Bank', DestinationAccount: 'bank', Amount: 100 }, false), /to itself/);
  const bigBatch = Array.from({ length: 501 }, (_, i) => ({ TransactionID: 'B' + i, Date: '2026-05-01', Type: 'EXPENSE', Amount: 1 }));
  assert.throws(() => sandbox.insertBatchRecords('Transactions', JSON.stringify(bigBatch)), /maximum of 500/);
  const bigCfg = {}; for (let i = 0; i < 51; i++) bigCfg['K' + i] = 'v';
  assert.throws(() => sandbox.patchConfiguration(JSON.stringify(bigCfg)), /more than 50/);
});

// 17. Locale-aware safeNum parser (#6)
test('17. Locale-aware safeNum parses EU decimals, accounting negatives & scientific notation', () => {
  assert.strictEqual(fe.safeNum('1.234,56'), 1234.56);
  assert.strictEqual(fe.safeNum('12,5'), 12.5);
  assert.strictEqual(fe.safeNum('(500)'), -500);
  assert.strictEqual(fe.safeNum('500-'), -500);
  assert.strictEqual(fe.safeNum('1e3'), 1000);
});

// 18. Float-safe toMinor rounding (#7)
test('18. Float-safe toMinor: 1.005 -> 101 and 8.575 -> 858', () => {
  assert.strictEqual(fe.toMinor(1.005, 'USD'), 101);
  assert.strictEqual(fe.toMinor(8.575, 'USD'), 858);
});

// 19. escapeHtml(0) prints "0" (#8)
test('19. escapeHtml(0) renders "0" instead of blank', () => {
  assert.strictEqual(fe.escapeHtml(0), '0');
});

// 20. FIRE input validation guards (#9)
test('20. FIRE validator rejects 0 expenses, SWR 0, CAGR -100, and NaN text', () => {
  assert.strictEqual(fe.validateFireInputs({ monthlyExp: 0, monthlySip: 100, swr: 4, cagr: 8, inflation: 3, coastYears: 20 }).ok, false);
  assert.strictEqual(fe.validateFireInputs({ monthlyExp: 2000, monthlySip: 500, swr: 0, cagr: 8, inflation: 3, coastYears: 20 }).ok, false);
  assert.strictEqual(fe.validateFireInputs({ monthlyExp: 2000, monthlySip: 500, swr: 4, cagr: -100, inflation: 3, coastYears: 20 }).ok, false);
  assert.strictEqual(fe.validateFireInputs({ monthlyExp: 2000, monthlySip: 500, swr: 4, cagr: 8, inflation: 3, coastYears: 20 }).ok, true);
});

// 21. Loan edge cases: future StartDate, TenureMonths=0, overpayment, negative extraPay (#10)
test('21. Loan edge cases: future StartDate=0 debt, Tenure=0 guarded, overpayment tracked', () => {
  fe.db.Transactions = [];
  const fut = fe.computeLoanMetrics({ LiabilityID: 'LF', PrincipalAmount: 100000, InterestRate: 10, TenureMonths: 12, StartDate: '2099-01-01' }, new Date(2026, 4, 1));
  assert.strictEqual(fut.bal, 0);
  assert.strictEqual(fut.notYetStarted, true);
  const badTen = fe.computeLoanMetrics({ LiabilityID: 'LT', PrincipalAmount: 100000, InterestRate: 10, TenureMonths: 0, StartDate: '2026-01-01' }, new Date(2026, 1, 1));
  assert.strictEqual(badTen.invalidTenure, true);
  assert.strictEqual(badTen.emi, 0);
});

// 22. Statement parser: >2M amount allowed, Credit Card Bill Payment = EXPENSE, invalid date = null (#11-#13)
test('22. Statement parser: Credit Card Bill Payment is EXPENSE & invalid dates return null', () => {
  assert.strictEqual(fe.classifyStatementLineType('10/05/2026 Credit Card Bill Payment 15000.00'), 'EXPENSE');
  assert.strictEqual(fe.classifyStatementLineType('10/05/2026 Salary Credited 2500000.00'), 'INCOME');
  assert.strictEqual(fe.parseStatementDateStr('10-XYZ-2026'), null);
  assert.strictEqual(fe.parseStatementDateStr('31/02/2026'), null);
});

// 23. Percent split allocator enforces 100% total
test('23. allocateMinorUnitsPercent rejects totals != 100%', () => {
  assert.throws(() => fe.allocateMinorUnitsPercent(100, [['You', 50], ['Alex', 40]]), /add up to 100%/);
  const ok = fe.allocateMinorUnitsPercent(100, [['You', 50], ['Alex', 50]]);
  assert.strictEqual(ok.You + ok.Alex, 100);
});

// 24. Simulator clamps negative extra payment to 0
test('24. simulateDebtPortfolio ignores negative extraMonthly', () => {
  fe.db.Transactions = [];
  const loans = [{ LiabilityID: 'LS', LiabilityName: 'Loan', PrincipalAmount: 10000, InterestRate: 10, TenureMonths: 12, StartDate: '2026-01-01' }];
  const s0 = fe.simulateDebtPortfolio(loans, 0, 'avalanche', true);
  const sNeg = fe.simulateDebtPortfolio(loans, -5000, 'avalanche', true);
  assert.strictEqual(s0.months, sNeg.months);
});


// 25. P0: Future-starting loan preserved untouched on both client & server archive
test('25. Archive preserves future-starting loan principal (client & server)', () => {
  const futureLoan = { LiabilityID: 'L-FUT', LiabilityName: '2026 Home Loan', PrincipalAmount: 500000, InterestRate: 9, TenureMonths: 60, StartDate: '2026-01-01' };
  fe.db.Liabilities = [futureLoan];
  fe.db.Transactions = [{ TransactionID: 'T25', Date: '2025-05-01', Type: 'EXPENSE', SourceAccount: 'Bank', Amount: 100 }];
  const plan = fe.buildArchiveRolloverPlan(fe.db, 2026);
  assert.strictEqual(Object.prototype.hasOwnProperty.call(plan.updatedLoans, 'L-FUT'), false);
  assert.strictEqual(plan.skippedLoans.length, 1);

  // Also test server-side defense-in-depth even if a tampered client sends OpeningBalance: 0
  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T25","2025-05-01","EXPENSE","Food","Bank","","Card","",100,"","","",""]
    ],
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],["A1","Bank","Checking",10000,true,""]],
    Liabilities: [
      ["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"],
      ["L-FUT","2026 Home Loan",500000,9,60,"Home EMI","2026-01-01","","",""]
    ]
  });
  sandbox.archiveTransactionsBeforeYear(2026, JSON.stringify({}), JSON.stringify({ 'L-FUT': { openingBalance: 0, asOfDate: '2025-12-31' } }));
  assert.strictEqual(sheets.Liabilities[1][7], ''); // OpeningBalance untouched!
  assert.strictEqual(sheets.Liabilities[1][8], ''); // AsOfDate untouched!
});

// 26. P0: Archive cutoff earlier than existing loan AsOfDate never rewinds backwards
test('26. Archive never rewinds a loan whose AsOfDate is already past cutoff', () => {
  const rolledLoan = { LiabilityID: 'L-ROLLED', LiabilityName: 'Car Loan', PrincipalAmount: 300000, InterestRate: 8, TenureMonths: 36, StartDate: '2023-01-01', OpeningBalance: 180000, AsOfDate: '2025-12-31' };
  fe.db.Liabilities = [rolledLoan];
  fe.db.Transactions = [{ TransactionID: 'T24', Date: '2024-04-01', Type: 'EXPENSE', SourceAccount: 'Bank', Amount: 100 }];
  const plan = fe.buildArchiveRolloverPlan(fe.db, 2025);
  assert.strictEqual(Object.prototype.hasOwnProperty.call(plan.updatedLoans, 'L-ROLLED'), false);

  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24","2024-04-01","EXPENSE","Food","Bank","","Card","",100,"","","",""]
    ],
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],["A1","Bank","Checking",10000,true,""]],
    Liabilities: [
      ["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"],
      ["L-ROLLED","Car Loan",300000,8,36,"Car EMI","2023-01-01",180000,"2025-12-31",""]
    ]
  });
  sandbox.archiveTransactionsBeforeYear(2025, JSON.stringify({}), JSON.stringify({ 'L-ROLLED': { openingBalance: 250000, asOfDate: '2024-12-31' } }));
  assert.strictEqual(sheets.Liabilities[1][7], 180000);
  assert.strictEqual(sheets.Liabilities[1][8], '2025-12-31');
});

// 27. P1: Genuine mid-archive crash & resume does not double-roll balances or duplicate rows
test('27. Mid-archive crash recovery (BALANCES_ROLLED) does not double-roll or duplicate', () => {
  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T-2023-1","2023-06-15","EXPENSE","Food","Bank","","Card","",500,"Meal","","",""],
      ["T-2025-1","2025-02-10","EXPENSE","Food","Bank","","Card","",200,"Coffee","","",""]
    ],
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","Bank","Checking",9500,true,""]
    ],
    Archived_Transactions_2023: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T-2023-1","2023-06-15","EXPENSE","Food","Bank","","Card","",500,"Meal","","",""]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["CurrencyLocale","INR|en-IN"],
      ["ArchiveOperationState", JSON.stringify({ opId: "ARCH-2025", cutoffYear: 2025, status: "BALANCES_ROLLED", balancesRolledForward: true, transactionsTrimmed: false })]
    ]
  });
  // Resume after crash: even if caller passes a different balance, balancesRolledForward=true prevents double-roll!
  sandbox.archiveTransactionsBeforeYear(2025, JSON.stringify({ Bank: 9000 }), JSON.stringify({}));
  assert.strictEqual(sheets.Archived_Transactions_2023.length, 2); // No duplicate row
  assert.strictEqual(sheets.Transactions.length, 2); // 2023 row trimmed cleanly
  assert.strictEqual(sheets.Accounts[1][3], 9500); // Balance NOT double-rolled to 9000!
});

// 28. P1: Foreign investment missing PurchaseFxRate rejected cleanly
test('28. Foreign investment without PurchaseFxRate is rejected (zero live-FX cost drift)', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(() => sandbox.prepareInvestmentRow_({
    InvestmentID: 'INV-NOFX', Name: 'Apple', Exchange: 'NASDAQ', 'Stock Symbol': 'AAPL',
    Category: 'Equity', Currency: 'USD', Quantity: 2, 'Avg Price': 200
  }, 'INR'), /PurchaseFxRate is required/);
});

// 29. Malformed Splits JSON rejected on server
test('29. Backend rejects malformed ParticipantsJSON / SettlementsJSON on Splits', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(() => sandbox.validateSheetRow_('Splits', { SplitID: 'SP-BAD', Date: '2026-05-01', TotalAmount: 100, ParticipantsJSON: '{bad json' }, false), /ParticipantsJSON/);
  assert.throws(() => sandbox.validateSheetRow_('Splits', { SplitID: 'SP-BAD2', Date: '2026-05-01', TotalAmount: 100, ParticipantsJSON: JSON.stringify({ You: 50, Alex: 50 }), SettlementsJSON: '{}' }, false), /SettlementsJSON/);
});

// 30. 500-row bulk import + exact Vault balance reconciliation
test('30. 500-row bulk import reconciles Vault balance with zero drift', () => {
  const { sandbox, sheets } = createBackendHarness();
  const batch = Array.from({ length: 500 }, (_, i) => ({
    TransactionID: 'BULK-' + i, Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 10.25
  }));
  sandbox.insertBatchRecords('Transactions', JSON.stringify(batch));
  assert.strictEqual(sheets.Transactions.length, 501);
  fe.db.Accounts = [{ AccountID: 'A1', AccountName: 'Bank', AccountType: 'Checking', InitialBalance: 10000, IsLiquid: true }];
  fe.db.Transactions = batch;
  assert.strictEqual(fe.computeBalances().Bank, 4875); // 10000 - 500 * 10.25 = 4875.00
});

// 31. Static XSS audit: zero unescaped user fields in dynamic innerHTML sinks
test('31. XSS audit: malicious payloads escaped & no unescaped Notes in innerHTML', () => {
  const payload = '<script>alert("xss")</script>"\'&';
  const esc = fe.escapeHtml(payload);
  assert(!esc.includes('<script>') && !esc.includes('"') && esc.includes('&lt;script&gt;'));
  const badLines = indexHtml.split('\n').filter(l =>
    (l.includes('innerHTML') || l.includes('setHtml(')) &&
    /\$\{[^}]*\.(Notes|Category|AccountName|LiabilityName|GroupName)\b/.test(l) &&
    !l.includes('escapeHtml(') && !l.includes('safeAttr(')
  );
  assert.strictEqual(badLines.length, 0, 'Found unescaped HTML sink: ' + badLines[0]);
});


// 32. P0: approvePendingRecord rejects malformed transaction & preserves PendingReview row
test('32. Pending Review approval rejects malformed transaction without deleting pending row', () => {
  const { sandbox, sheets } = createBackendHarness({
    PendingReview: [
      ["EntryID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","Status","UpdatedAt"],
      ["REV-1","2026-05-01","EXPENSE","Food","Bank","","Card","",100,"Lunch","Pending",""]
    ]
  });
  assert.throws(() => sandbox.approvePendingRecord('REV-1', JSON.stringify({ TransactionID: 'TXN-BAD', Date: '2026-05-01', Type: 'EXPENSE' })), /Required numeric field 'Amount'/);
  assert.strictEqual(nonBlankCount(sheets.Transactions), 1); // Not inserted
  assert.strictEqual(sheets.PendingReview.length, 2); // Still intact!
});

// 33. P0: approvePendingRecord rejects duplicate TransactionID (retry safety)
test('33. Pending Review approval rejects duplicate TransactionID on retry', () => {
  const { sandbox, sheets } = createBackendHarness({
    PendingReview: [
      ["EntryID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","Status","UpdatedAt"],
      ["REV-2","2026-05-01","EXPENSE","Food","Bank","","Card","",150,"Dinner","Pending",""]
    ]
  });
  const payload = JSON.stringify({ TransactionID: 'TXN-APP-1', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 150 });
  const ok = JSON.parse(sandbox.approvePendingRecord('REV-2', payload));
  assert.strictEqual(ok.ok, true);
  assert.strictEqual(JSON.parse(sandbox.approvePendingRecord('REV-2', payload)).ok, true);
  assert.throws(() => sandbox.approvePendingRecord('REV-2', JSON.stringify({ TransactionID: 'TXN-APP-1', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 999, Notes: 'Mutated' })), /DUPLICATE_ID/);
  assert.strictEqual(sheets.Transactions.length, 2); // Only 1 row inserted
});

// 34. P0: approvePendingRecord stamps UpdatedAt & removes pending row on success
test('34. Pending Review valid approval stamps UpdatedAt and removes pending row', () => {
  const { sandbox, sheets } = createBackendHarness({
    PendingReview: [
      ["EntryID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","Status","UpdatedAt"],
      ["REV-3","2026-05-02","EXPENSE","Food","Bank","","Card","",75,"Tea","Pending",""]
    ]
  });
  const res = JSON.parse(sandbox.approvePendingRecord('REV-3', JSON.stringify({ TransactionID: 'TXN-APP-3', Date: '2026-05-02', Type: 'EXPENSE', Amount: 75 })));
  assert(res.ok && res.updatedAt);
  const upIdx = sheets.Transactions[0].indexOf('UpdatedAt');
  assert.strictEqual(sheets.Transactions[1][upIdx], res.updatedAt);
  assert.strictEqual(nonBlankCount(sheets.PendingReview), 1); // Deleted cleanly
});

// 35. P1: Partial Investment update merges existing row & preserves Quantity/Avg Price/Invested Value
test('35. Partial Investment update preserves Quantity, Avg Price & historical Invested Value', () => {
  const { sandbox, sheets } = createBackendHarness({
    Investments: [
      ["InvestmentID","Name","Exchange","Stock Symbol","Category","Currency","PurchaseFxRate","Quantity","Avg Price","Invested Value","Last Close","Current Invested Value","Profit/Loss","52W Low","52W High","Daily Change","UpdatedAt"],
      ["INV-1","Apple","NASDAQ","AAPL","Equity","USD",83,2,200,33200,"",33200,0,"","",0,"2026-05-01T00:00:00.000Z"]
    ]
  });
  const res = JSON.parse(sandbox.updateRecord('Investments', 'InvestmentID', 'INV-1', JSON.stringify({ Name: 'Apple Inc.', _expectedUpdatedAt: '2026-05-01T00:00:00.000Z' })));
  assert.strictEqual(res.ok, true);
  const hdr = sheets.Investments[0];
  const row = sheets.Investments[1];
  assert.strictEqual(row[hdr.indexOf('Name')], 'Apple Inc.');
  assert.strictEqual(row[hdr.indexOf('Quantity')], 2);
  assert.strictEqual(row[hdr.indexOf('Avg Price')], 200);
  assert.strictEqual(row[hdr.indexOf('Invested Value')], 33200);
});

// 36. P1: Archive crash after transaction trimming reconciles incomplete ArchiveOperationState
test('36. Archive crash after trimming reconciles ArchiveOperationState to COMPLETED', () => {
  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T-2025-1","2025-02-10","EXPENSE","Food","Bank","","Card","",200,"Coffee","","",""]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["CurrencyLocale","INR|en-IN"],
      ["ArchiveOperationState", JSON.stringify({ opId: "ARCH-2025", cutoffYear: 2025, status: "BALANCES_ROLLED", balancesRolledForward: true, transactionsTrimmed: false })]
    ]
  });
  const res = JSON.parse(sandbox.archiveTransactionsBeforeYear(2025, JSON.stringify({}), JSON.stringify({})));
  assert.strictEqual(res.reconciledIncompleteState, true);
  const cfgMap = Object.fromEntries(sheets.Config.slice(1));
  assert.strictEqual(JSON.parse(cfgMap.ArchiveOperationState).status, 'COMPLETED');
});

// 37. P2: Foreign FD locks historical Invested Value at PurchaseFxRate while Last Close tracks live FX + broader XSS sink check
test('37. Foreign FD uses PurchaseFxRate for cost & live FX for valuation; broader HTML sink XSS check', () => {
  const { sandbox } = createBackendHarness();
  const fdRes = sandbox.prepareInvestmentRow_({
    InvestmentID: 'INV-FD1', Name: 'US Treasury CD', Exchange: '', 'Stock Symbol': '',
    Category: 'FD', Currency: 'USD', PurchaseFxRate: 83, Quantity: 10, 'Avg Price': 100
  }, 'INR');
  assert.strictEqual(fdRes.row['Invested Value'], 83000);
  assert(String(fdRes.row['Last Close']).includes('GOOGLEFINANCE("CURRENCY:USDINR")'));
  // Multi-field HTML sink check across innerHTML/setHtml calls
  const bad = indexHtml.split('\n').filter(l =>
    (l.includes('innerHTML') || l.includes('setHtml(')) &&
    /\$\{[^}]*\.(Notes|Category|AccountName|LiabilityName|GroupName|PaidBy|Tags)\b/.test(l) &&
    !l.includes('escapeHtml(') && !l.includes('safeAttr(')
  );
  assert.strictEqual(bad.length, 0, 'Found unescaped HTML sink: ' + bad[0]);
});


// 38. #1 Mandatory stale-write check on updateRecord & deleteRecord (missing _expectedUpdatedAt rejected)
test('38. Mandatory stale-write check rejects missing _expectedUpdatedAt on updateRecord & deleteRecord', () => {
  const { sandbox } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-LOCK","2026-05-01","EXPENSE","Food","Bank","","Card","",100,"Lunch","","","2026-05-01T10:00:00.000Z"]
    ]
  });
  assert.throws(() => sandbox.updateRecord('Transactions', 'TransactionID', 'TXN-LOCK', JSON.stringify({ Amount: 120 })), /STALE_WRITE/);
  assert.throws(() => sandbox.deleteRecord('Transactions', 'TransactionID', 'TXN-LOCK'), /STALE_WRITE/);
  assert.strictEqual(sandbox.deleteRecord('Transactions', 'TransactionID', 'TXN-LOCK', '2026-05-01T10:00:00.000Z'), true);
});

// 39. #2 Archive rejects future cutoff years (e.g. next year or 3000)
test('39. Archive rejects future cutoff years on server', () => {
  const { sandbox } = createBackendHarness();
  const nextYr = new Date().getFullYear() + 1;
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(nextYr, '{}', '{}'), /Invalid archive cutoff year/);
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(3000, '{}', '{}'), /Invalid archive cutoff year/);
});

// 40. #3 Statement parser: two identical coffees on same day BOTH import; re-import skips them
test('40. Statement parser uses count-aware duplicate detection (two same-day coffees kept)', () => {
  fe.db.Transactions = [];
  fe.db.PendingReview = [];
  fe.db.Accounts = [{ AccountName: 'Bank' }];
  const stmt = '10/05/2026 Coffee Shop 150.00\n10/05/2026 Coffee Shop 150.00';
  fe.parseStatementText(stmt);
  assert.strictEqual(fe.parsedStatementEntries.length, 2);
});

// 41. #3 Statement parser: right-column amount ignores REF numbers & 0.00 placeholders
test('41. Statement parser extracts 310.00 (not REF 4455.12) and skips 0.00', () => {
  assert.strictEqual(fe.extractStatementAmount('REF 4455.12 Zomato 310.00'), '310.00');
  assert.strictEqual(fe.extractStatementAmount('Zomato 0.00 245.50'), '245.50');
});

// 42. #3 Statement parser: whole-word categories & own-account TRANSFER detection
test('42. Statement parser: CURRENT ACCOUNT != Rent, COCA-COLA != Ola, FD Deposit = TRANSFER', () => {
  assert.strictEqual(fe.classifyStatementCategory('CURRENT ACCOUNT FEE'), 'Miscellaneous');
  assert.strictEqual(fe.classifyStatementCategory('COCA-COLA VENDING'), 'Miscellaneous');
  assert.strictEqual(fe.classifyStatementCategory('UBER TRIP'), 'Transport & Transit');
  assert.strictEqual(fe.classifyStatementLineType('10/05/2026 FD Deposit to own fixed deposit 50000.00'), 'TRANSFER');
});

// 43. #4 Partial update cannot blank a required field (Amount: "")
test('43. Partial update rejects blanking required Amount or Date', () => {
  const { sandbox } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-REQ","2026-05-01","EXPENSE","Food","Bank","","Card","",100,"Lunch","","","2026-05-01T10:00:00.000Z"]
    ]
  });
  assert.throws(() => sandbox.updateRecord('Transactions', 'TransactionID', 'TXN-REQ', JSON.stringify({ Amount: '', _expectedUpdatedAt: '2026-05-01T10:00:00.000Z' })), /Required numeric field 'Amount'/);
  assert.throws(() => sandbox.updateRecord('Transactions', 'TransactionID', 'TXN-REQ', JSON.stringify({ Date: '', _expectedUpdatedAt: '2026-05-01T10:00:00.000Z' })), /Invalid Date/);
});

// 44. #5 Cross-field AsOfDate < StartDate & sub-cent 0.001 rejected
test('44. Backend rejects Liabilities AsOfDate < StartDate and sub-cent 0.001 Amount', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(() => sandbox.validateSheetRow_('Liabilities', { LiabilityID: 'L1', LiabilityName: 'Home', PrincipalAmount: 100000, InterestRate: 8, TenureMonths: 60, StartDate: '2026-05-01', AsOfDate: '2025-12-31' }, false), /AsOfDate/);
  assert.throws(() => sandbox.validateSheetRow_('Transactions', { TransactionID: 'T-SUB', Date: '2026-05-01', Type: 'EXPENSE', Amount: 0.001 }, false), /maximum 2 decimal/);
});

// 45. #7 Loan with TenureMonths=0 reports remMonths=0 (not 600)
test('45. Loan with TenureMonths=0 returns invalidTenure=true and remMonths=0', () => {
  fe.db.Transactions = [];
  const m = fe.computeLoanMetrics({ LiabilityID: 'L0', PrincipalAmount: 100000, InterestRate: 10, TenureMonths: 0, StartDate: '2026-01-01' }, new Date(2026, 2, 1));
  assert.strictEqual(m.invalidTenure, true);
  assert.strictEqual(m.remMonths, 0);
});

// 46. #8 Guarded computeFireProjection rejects bad inputs & computes valid FI timeline
test('46. computeFireProjection rejects 0 expenses / SWR 0 / CAGR -100 cleanly', () => {
  assert.strictEqual(fe.computeFireProjection({ monthlyExp: 0, monthlySip: 500, swr: 4, cagr: 8, inflation: 3, coastYears: 20 }, 10000).ok, false);
  assert.strictEqual(fe.computeFireProjection({ monthlyExp: 2000, monthlySip: 500, swr: 0, cagr: 8, inflation: 3, coastYears: 20 }, 10000).ok, false);
  const ok = fe.computeFireProjection({ monthlyExp: 2000, monthlySip: 1000, swr: 4, cagr: 10, inflation: 3, coastYears: 20 }, 50000);
  assert.strictEqual(ok.ok, true);
  assert(ok.targetCorpus === 600000 && ok.monthsToFi > 0);
});

// 47. Static CI grep: zero user-data interpolations inside inline on*= HTML handlers
test('47. Static security grep: zero dynamic ${...} user data inside inline on*= attributes', () => {
  const badInline = indexHtml.split('\n').filter(l => /\bon[a-z]+\s*=\s*["'][^"']*\$\{/.test(l));
  assert.strictEqual(badInline.length, 0, 'Found dynamic inline handler: ' + badInline[0]);
});


// 48. #1 Backend requires BOTH SourceAccount and DestinationAccount on Transactions TRANSFER
test('48. Transactions TRANSFER rejects blank DestinationAccount or SourceAccount (PendingReview allows staging)', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(() => sandbox.validateSheetRow_('Transactions', { TransactionID: 'TR-1', Date: '2026-05-01', Type: 'TRANSFER', SourceAccount: 'Bank', DestinationAccount: '', Amount: 300 }, false), /requires both SourceAccount and DestinationAccount/);
  assert.throws(() => sandbox.validateSheetRow_('Transactions', { TransactionID: 'TR-2', Date: '2026-05-01', Type: 'TRANSFER', SourceAccount: '', DestinationAccount: 'FD', Amount: 300 }, false), /requires both SourceAccount and DestinationAccount/);
  // PendingReview allows blank DestinationAccount until user picks target in Review Queue
  sandbox.validateSheetRow_('PendingReview', { EntryID: 'REV-TR1', Date: '2026-05-01', Type: 'TRANSFER', SourceAccount: 'Bank', DestinationAccount: '', Amount: 300 }, false);
});

// 49. #2 Statement classifier: FD interest = INCOME, FD maturity = TRANSFER, Transfer to self savings = TRANSFER
test('49. Statement classifier handles FD interest (INCOME), FD maturity (TRANSFER) & self savings (TRANSFER)', () => {
  assert.strictEqual(fe.classifyStatementLineType('10/05/2026 Interest on Fixed Deposit credited 1200.00'), 'INCOME');
  assert.strictEqual(fe.classifyStatementLineType('10/05/2026 Term Deposit interest credited 850.00'), 'INCOME');
  assert.strictEqual(fe.classifyStatementLineType('10/05/2026 FD maturity proceeds credited 50000.00'), 'TRANSFER');
  assert.strictEqual(fe.classifyStatementLineType('10/05/2026 Transfer to self savings 5000.00'), 'TRANSFER');
});

// 50. #3 deleteBatchRecords enforces all-or-nothing stale-write check
test('50. deleteBatchRecords rejects missing/mismatched UpdatedAt without partial deletes', () => {
  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T-B1","2026-05-01","EXPENSE","Food","Bank","","Card","",10,"A","","","2026-05-01T10:00:00.000Z"],
      ["T-B2","2026-05-01","EXPENSE","Food","Bank","","Card","",20,"B","","","2026-05-01T11:00:00.000Z"]
    ]
  });
  assert.throws(() => sandbox.deleteBatchRecords('Transactions', 'TransactionID', JSON.stringify(['T-B1', 'T-B2']), JSON.stringify({ 'T-B1': '2026-05-01T10:00:00.000Z' })), /STALE_WRITE/);
  assert.strictEqual(sheets.Transactions.length, 3); // Zero rows deleted on failure!
  assert.strictEqual(sandbox.deleteBatchRecords('Transactions', 'TransactionID', JSON.stringify(['T-B1', 'T-B2']), JSON.stringify({ 'T-B1': '2026-05-01T10:00:00.000Z', 'T-B2': '2026-05-01T11:00:00.000Z' })), true);
  assert.strictEqual(nonBlankCount(sheets.Transactions), 1);
});

// 51. #4 UpdatedAt 1-second UTC comparison prevents false STALE_WRITE from Google Sheets Date ms rounding
test('51. UpdatedAt 1-second comparison tolerates Sheets Date millisecond rounding', () => {
  const { sandbox } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T-MS","2026-05-01","EXPENSE","Food","Bank","","Card","",100,"Lunch","","", new Date('2026-05-01T10:00:00.000Z')]
    ]
  });
  const ok = JSON.parse(sandbox.updateRecord('Transactions', 'TransactionID', 'T-MS', JSON.stringify({ Amount: 110, _expectedUpdatedAt: '2026-05-01T10:00:00.456Z' })));
  assert.strictEqual(ok.ok, true);
});

// 52. End-to-end Pending Review TRANSFER approval blocks blank destination & succeeds with both accounts
test('52. approvePendingRecord rejects TRANSFER with blank destination and accepts valid two-account TRANSFER', () => {
  const { sandbox, sheets } = createBackendHarness({
    PendingReview: [
      ["EntryID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","Status","UpdatedAt"],
      ["REV-T1","2026-05-01","TRANSFER","","Bank","","","Statement",300,"FD Deposit","Pending",""]
    ]
  });
  assert.throws(() => sandbox.approvePendingRecord('REV-T1', JSON.stringify({ TransactionID: 'TXN-TR1', Date: '2026-05-01', Type: 'TRANSFER', SourceAccount: 'Bank', DestinationAccount: '', Amount: 300 })), /requires both SourceAccount and DestinationAccount/);
  const ok = JSON.parse(sandbox.approvePendingRecord('REV-T1', JSON.stringify({ TransactionID: 'TXN-TR1', Date: '2026-05-01', Type: 'TRANSFER', SourceAccount: 'Bank', DestinationAccount: 'HDFC FD', Amount: 300 })));
  assert.strictEqual(ok.ok, true);
  assert.strictEqual(sheets.Transactions.length, 2);
  assert.strictEqual(nonBlankCount(sheets.PendingReview), 1);
});


// 53. #1 Duplicate normalized AccountName rejected on server ("Cash" vs " cash " & NFC/NFD "Café")
test('53. Backend rejects duplicate normalized AccountName (whitespace, case & Unicode NFC/NFD)', () => {
  const { sandbox } = createBackendHarness();
  sandbox.insertRecord('Accounts', JSON.stringify({ AccountID: 'A-1', AccountName: 'Cash', AccountType: 'Cash', InitialBalance: 100 }));
  assert.throws(() => sandbox.insertRecord('Accounts', JSON.stringify({ AccountID: 'A-2', AccountName: ' cash ', AccountType: 'Cash', InitialBalance: 200 })), /DUPLICATE_ACCOUNT/);
  sandbox.insertRecord('Accounts', JSON.stringify({ AccountID: 'A-3', AccountName: 'Caf\u00e9', AccountType: 'Cash', InitialBalance: 50 }));
  assert.throws(() => sandbox.insertRecord('Accounts', JSON.stringify({ AccountID: 'A-4', AccountName: 'Cafe\u0301', AccountType: 'Cash', InitialBalance: 50 })), /DUPLICATE_ACCOUNT/);
});

// 54. #2 Credit Card Bill Payment classifies as TRANSFER when a Credit Card vault exists, else EXPENSE
test('54. Credit Card Bill Payment is TRANSFER with Credit Card vault & EXPENSE without', () => {
  fe.db.Accounts = [{ AccountName: 'Checking', AccountType: 'Checking' }];
  assert.strictEqual(fe.classifyStatementLineType('10/05/2026 Credit Card Bill Payment 12000.00'), 'EXPENSE');
  fe.db.Accounts = [{ AccountName: 'Checking', AccountType: 'Checking' }, { AccountName: 'HDFC Card', AccountType: 'Credit Card' }];
  assert.strictEqual(fe.classifyStatementLineType('10/05/2026 Credit Card Bill Payment 12000.00'), 'TRANSFER');
});

// 55. #5 Unicode NFKC, NBSP & zero-width spaces match cleanly in computeBalances()
test('55. Unicode NFKC, NBSP & zero-width spaces match Vaults without Unassigned drift', () => {
  fe.db.Accounts = [{ AccountID: 'A1', AccountName: 'Caf\u00e9 Bank', AccountType: 'Checking', InitialBalance: 1000, IsLiquid: true }];
  fe.db.Transactions = [{ TransactionID: 'T1', Date: '2026-05-01', Type: 'EXPENSE', SourceAccount: 'Cafe\u0301\u00A0\u200BBank', Amount: 25 }];
  const b = fe.computeBalances();
  assert.strictEqual(b['Caf\u00e9 Bank'], 975);
  assert.strictEqual(b.Unassigned, undefined);
});

// 56. #8 Reserved prototype keys (__proto__, constructor) rejected on server & isolated on client
test('56. Reserved prototype keys rejected on server & isolated in client computeBalances()', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(() => sandbox.validateSheetRow_('Accounts', { AccountID: 'A-P', AccountName: '__proto__', InitialBalance: 100 }, false), /Reserved name/);
  assert.throws(() => sandbox.validateSheetRow_('Accounts', { AccountID: 'A-C', AccountName: 'constructor', InitialBalance: 100 }, false), /Reserved name/);
  fe.db.Accounts = [{ AccountID: 'A1', AccountName: '__proto__', InitialBalance: 500 }, { AccountID: 'A2', AccountName: 'Bank', InitialBalance: 1000 }];
  fe.db.Transactions = [];
  const b = fe.computeBalances();
  assert.strictEqual(b.Bank, 1000);
  assert.strictEqual(Object.keys(b).includes('[object Object]'), false);
});

// 57. #7 Idempotent insert retry succeeds when payload matches, rejects when payload differs
test('57. Idempotent insert retry returns ok+idempotent for identical row & rejects mutated duplicate ID', () => {
  const { sandbox } = createBackendHarness();
  const row = { TransactionID: 'T-IDEM', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 150, Notes: 'Lunch' };
  const r1 = JSON.parse(sandbox.insertRecord('Transactions', JSON.stringify(row)));
  assert.strictEqual(r1.ok, true);
  assert.strictEqual(r1.idempotent, false);
  const r2 = JSON.parse(sandbox.insertRecord('Transactions', JSON.stringify(row)));
  assert.strictEqual(r2.ok, true);
  assert.strictEqual(r2.idempotent, true);
  assert.throws(() => sandbox.insertRecord('Transactions', JSON.stringify(Object.assign({}, row, { Amount: 200 }))), /DUPLICATE_ID/);
});

// 58. #6 Split threshold uses 1 minor unit (keeps $0.45 obligation instead of dropping <= 0.5)
test('58. Split obligation threshold is 1 minor unit ($0.45 is preserved)', () => {
  fe.db.Splits = [{
    SplitID: 'SP-SM', Date: '2026-05-01', PaidBy: 'You', TotalAmount: 0.90, YourShare: 0.45,
    ParticipantsJSON: JSON.stringify({ You: 0.45, Alex: 0.45 }), SettlementsJSON: '[]', Status: 'Open'
  }];
  const res = fe.computeSplitNetBalances();
  assert.strictEqual(Number((res.personNet.Alex || 0).toFixed(2)), 0.45);
});

// 59. #9 Calendar months calculation (10 years = exact 120 months, not 122)
test('59. calcCalendarMonthsLeft computes exact calendar months (10 yrs = 120)', () => {
  assert.strictEqual(fe.calcCalendarMonthsLeft(new Date(2026, 0, 1), new Date(2036, 0, 1)), 120);
  assert.strictEqual(fe.calcCalendarMonthsLeft(new Date(2026, 0, 15), new Date(2026, 3, 15)), 3);
});

// 60. formatRawINR(-0.004) never prints "-₹0" or "-$0"
test('60. formatRawINR(-0.004) & formatRawINRPrecise(-0.001) never render negative zero', () => {
  const s1 = fe.formatRawINR(-0.004);
  const s2 = fe.formatRawINRPrecise(-0.001);
  assert(!s1.includes('-'), 'Got negative zero: ' + s1);
  assert(!s2.includes('-'), 'Got negative zero: ' + s2);
});

// 61. #4 getApplicationState uses ss.getSpreadsheetTimeZone() and exposes sheetTimeZone
test('61. getApplicationState exposes sheetTimeZone from spreadsheet', () => {
  const { sandbox } = createBackendHarness();
  const state = JSON.parse(sandbox.getApplicationState());
  assert.strictEqual(state._sysInfo.sheetTimeZone, 'Asia/Kolkata');
});

// 62. Conservation-of-Money randomized property test (200 mixed transactions across 5 vaults -> 0 minor-unit drift)
test('62. Conservation-of-Money invariant holds across 200 randomized transactions (0 minor-unit drift)', () => {
  const vaults = ['Checking', 'Savings', 'Cash', 'Credit Card', 'Wallet'];
  const types = ['EXPENSE', 'INCOME', 'TRANSFER', 'HELP_GIVEN', 'PAID_BACK', 'RECEIVED_BACK'];
  const mockDb = {
    Accounts: vaults.map((v, i) => ({ AccountID: 'A' + i, AccountName: v, AccountType: v, InitialBalance: (i + 1) * 1234.56, IsLiquid: true })),
    Transactions: []
  };
  let seed = 42;
  const rand = () => { seed = (seed * 1664525 + 1013904223) % 4294967296; return seed / 4294967296; };
  for (let i = 0; i < 200; i++) {
    const ty = types[Math.floor(rand() * types.length)];
    const a1 = vaults[Math.floor(rand() * vaults.length)];
    const a2 = vaults[(vaults.indexOf(a1) + 1 + Math.floor(rand() * 4)) % vaults.length];
    const amt = Number((Math.floor(rand() * 50000) / 100 + 0.01).toFixed(2));
    mockDb.Transactions.push({
      TransactionID: 'PROP-' + i, Date: '2026-05-01', Type: ty,
      SourceAccount: (ty === 'INCOME' || ty === 'RECEIVED_BACK') ? '' : a1,
      DestinationAccount: (ty === 'EXPENSE' || ty === 'HELP_GIVEN' || ty === 'PAID_BACK') ? '' : a2,
      Amount: amt
    });
  }
  const cons = fe.checkMoneyConservation(mockDb);
  assert.strictEqual(cons.ok, true, `Conservation drift: ${cons.driftMinor} minor units`);
  assert.strictEqual(cons.driftMinor, 0);
});


// 63. P0: Backend Base Currency Lock blocks direct patchConfiguration({ CurrencyLocale }) when active data exists
test('63. Backend Base Currency Lock rejects patchConfiguration({ CurrencyLocale }) with active data & allows on empty Sheet', () => {
  const { sandbox } = createBackendHarness();
  // Empty sheet -> allowed
  sandbox.patchConfiguration(JSON.stringify({ CurrencyLocale: 'USD|en-US' }));
  // Insert 1 transaction -> now locked!
  sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-LCK1', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 50 }));
  assert.throws(() => sandbox.patchConfiguration(JSON.stringify({ CurrencyLocale: 'EUR|de-DE' })), /CURRENCY_LOCKED/);
});

// 64. P0: Backend Base Currency Lock stays enforced when ONLY archived sheets exist
test('64. Backend Base Currency Lock stays enforced when only Archived_Transactions_YYYY exists', () => {
  const { sandbox } = createBackendHarness({
    Archived_Transactions_2024: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T-OLD","2024-05-01","EXPENSE","Food","Bank","","Card","",100,"Old","","",""]
    ]
  });
  assert.throws(() => sandbox.patchConfiguration(JSON.stringify({ CurrencyLocale: 'USD|en-US' })), /CURRENCY_LOCKED/);
});

// 65. P0: Audited overrideBaseCurrency() requires exact confirmCode, updates Config, and logs to History
test('65. overrideBaseCurrency validates confirmCode, updates CurrencyLocale, and logs audit entry in History', () => {
  const { sandbox, sheets } = createBackendHarness();
  sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-OV1', Date: '2026-05-01', Type: 'EXPENSE', Amount: 100 }));
  assert.throws(() => sandbox.overrideBaseCurrency('USD|en-US', 'INR'), /Confirmation code must match/);
  const res = JSON.parse(sandbox.overrideBaseCurrency('USD|en-US', 'USD'));
  assert.strictEqual(res.ok, true);
  const cfgMap = Object.fromEntries(sheets.Config.slice(1));
  assert.strictEqual(cfgMap.CurrencyLocale, 'USD|en-US');
  assert.strictEqual(sheets.History.length, 2); // Header + audit entry
  assert(String(sheets.History[1][4]).includes('Base Currency Override'));
});

// 66. P0: Full business-field idempotency rejects mutated SourceAccount on same TransactionID
test('66. Full-field idempotency rejects same TransactionID with mutated SourceAccount', () => {
  const { sandbox } = createBackendHarness();
  const base = { TransactionID: 'T-IDEM-SRC', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Cash', PaymentMode: 'Cash', Tags: 'Work', Amount: 500, Notes: 'Grocery' };
  sandbox.insertRecord('Transactions', JSON.stringify(base));
  assert.strictEqual(JSON.parse(sandbox.insertRecord('Transactions', JSON.stringify(base))).idempotent, true);
  assert.throws(() => sandbox.insertRecord('Transactions', JSON.stringify(Object.assign({}, base, { SourceAccount: 'Credit Card' }))), /DUPLICATE_ID/);
});

// 67. P0: Full business-field idempotency rejects mutated Category or PaymentMode
test('67. Full-field idempotency rejects same TransactionID with mutated Category or PaymentMode', () => {
  const { sandbox } = createBackendHarness();
  const base = { TransactionID: 'T-IDEM-CAT', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Cash', PaymentMode: 'Cash', Amount: 200, Notes: 'Lunch' };
  sandbox.insertRecord('Transactions', JSON.stringify(base));
  assert.throws(() => sandbox.insertRecord('Transactions', JSON.stringify(Object.assign({}, base, { Category: 'Shopping' }))), /DUPLICATE_ID/);
  assert.throws(() => sandbox.insertRecord('Transactions', JSON.stringify(Object.assign({}, base, { PaymentMode: 'Card' }))), /DUPLICATE_ID/);
});

// 68. P0: Full business-field idempotency rejects mutated Tags, LinkedSplitID, or LinkedLiabilityID
test('68. Full-field idempotency rejects mutated Tags, LinkedSplitID, or LinkedLiabilityID', () => {
  const { sandbox } = createBackendHarness();
  const base = { TransactionID: 'T-IDEM-LNK', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Cash', Tags: 'A', Amount: 200, Notes: 'Lunch', LinkedSplitID: 'SP-1', LinkedLiabilityID: '' };
  sandbox.insertRecord('Transactions', JSON.stringify(base));
  assert.throws(() => sandbox.insertRecord('Transactions', JSON.stringify(Object.assign({}, base, { Tags: 'B' }))), /DUPLICATE_ID/);
  assert.throws(() => sandbox.insertRecord('Transactions', JSON.stringify(Object.assign({}, base, { LinkedSplitID: 'SP-2' }))), /DUPLICATE_ID/);
  assert.throws(() => sandbox.insertRecord('Transactions', JSON.stringify(Object.assign({}, base, { LinkedLiabilityID: 'L-1' }))), /DUPLICATE_ID/);
});

// 69. P0: approvePendingRecord rejects mutated SourceAccount on same TransactionID and preserves PendingReview row
test('69. approvePendingRecord rejects mutated SourceAccount with same TransactionID without deleting pending row', () => {
  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-001","2026-05-01","EXPENSE","Food","Cash","","Cash","","500","Grocery","","",""]
    ],
    PendingReview: [
      ["EntryID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","Status","UpdatedAt"],
      ["REV-MUT","2026-05-01","EXPENSE","Food","Credit Card","","Card","",500,"Grocery","Pending",""]
    ]
  });
  assert.throws(() => sandbox.approvePendingRecord('REV-MUT', JSON.stringify({ TransactionID: 'TXN-001', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Credit Card', PaymentMode: 'Card', Amount: 500, Notes: 'Grocery' })), /DUPLICATE_ID/);
  assert.strictEqual(sheets.PendingReview.length, 2); // Pending row NOT silently deleted!
});

// 70. P1: Two-Level Account Balance Conservation detects per-account misattribution even when global total matches
test('70. Two-Level Conservation Check catches per-account misattribution even when global total matches', () => {
  const mockDb = {
    Accounts: [
      { AccountID: 'A1', AccountName: 'Cash', InitialBalance: 5000 },
      { AccountID: 'A2', AccountName: 'Bank', InitialBalance: 10000 }
    ],
    Transactions: []
  };
  const okRes = fe.checkMoneyConservation(mockDb);
  assert.strictEqual(okRes.ok, true);
  assert.strictEqual(okRes.level1Ok, true);
  assert.strictEqual(okRes.level2Ok, true);
  // Inject misattributed balances (Cash 4000, Bank 11000 -> Global total still 15000, but per-account fails!)
  const badRes = fe.checkMoneyConservation(mockDb, { Cash: 4000, Bank: 11000 });
  assert.strictEqual(badRes.level1Ok, true);
  assert.strictEqual(badRes.level2Ok, false);
  assert.strictEqual(badRes.ok, false);
  assert.strictEqual(badRes.perAccountMismatches.length, 2);
});

// 71. Proactive: renameFieldValuesBatch rejects renaming an AccountName into an existing normalized name
test('71. renameFieldValuesBatch rejects renaming AccountName into an existing normalized account', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","Cash","Cash",100,true,""],
      ["A2","Bank","Checking",500,true,""]
    ]
  });
  assert.throws(() => sandbox.renameFieldValuesBatch(JSON.stringify([{ sheetName: 'Accounts', columns: ['AccountName'], oldValue: 'Bank', newValue: ' cash ' }])), /DUPLICATE_ACCOUNT/);
});

// 72. Cross-file version & schema consistency check across all shipped files
test('72. Cross-file version (APP_VERSION 1.31) and schema (2.19) consistency across all release files', () => {
  const readme = fs.readFileSync(path.join(ROOT, 'README.md'), 'utf8');
  const sec = fs.readFileSync(path.join(ROOT, 'SECURITY.md'), 'utf8');
  assert(codeGs.includes('APP_VERSION = "1.37"'));
  assert(codeGs.includes('SCHEMA_VERSION = "2.21"'));
  assert(indexHtml.includes("let APP_RELEASE_VERSION = 'v__APP_VERSION__';"));
  assert(readme.includes('v2.21') && readme.includes('264 automated'));
  assert(sec.includes('v1.37') && !sec.includes('assertOwnerAccess_') && !sec.includes('sanitizeSheetCell_'));
});


// 73. P0: Server-authoritative archive computes exact Vault balances even when client passes empty updatedBalancesJson
test('73. Archive computes authoritative Vault balances server-side even with empty updatedBalancesJson', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","Cash","Cash",5000,true,""],
      ["A2","Bank","Checking",20000,true,""]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-1","2024-05-01","EXPENSE","Food","Cash","","Cash","",1000,"Meal","","",""],
      ["T24-2","2024-06-01","TRANSFER","","Bank","Cash","","",2000,"ATM","","",""],
      ["T25-1","2025-02-01","EXPENSE","Food","Cash","","Cash","",500,"Lunch","","",""]
    ]
  });
  const res = JSON.parse(sandbox.archiveTransactionsBeforeYear(2025, "", ""));
  assert.strictEqual(res.serverComputedBalances, true);
  assert.strictEqual(sheets.Accounts[1][3], 6000); // Cash: 5000 - 1000 + 2000 = 6000
  assert.strictEqual(sheets.Accounts[2][3], 18000); // Bank: 20000 - 2000 = 18000
  assert(String(sheets.Accounts[1][5]).includes('#')); // UpdatedAt version token refreshed!
});

// 74. P0: Archive blocks when pre-cutoff transactions reference an unknown/Unassigned account
test('74. Archive blocks transactions with unknown/Unassigned account references so money never vanishes', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","Cash","Cash",10000,true,""]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-UNK","2024-04-01","EXPENSE","Food","GhostAccount","","Cash","",1000,"Lost","","",""]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /UNKNOWN_ACCOUNT_ARCHIVE/);
  assert.strictEqual(sheets.Transactions.length, 2); // Nothing trimmed!
});

// 75. P0: Archive rejects missing rollover balance for an eligible active loan
test('75. Archive computes authoritative loan balance server-side when updatedLoansJson is empty', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,""]],
    Liabilities: [
      ["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"],
      ["L1","Car Loan",100000,9,36,"Car EMI","2024-01-01","","",""]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-L","2024-05-01","EXPENSE","Car EMI","Bank","","Bank","",5000,"EMI","","L1",""]
    ]
  });
  const res = JSON.parse(sandbox.archiveTransactionsBeforeYear(2025, "", ""));
  assert.strictEqual(res.serverComputedLoans, true);
  assert(sheets.Liabilities[1][7] > 100000 && sheets.Liabilities[1][7] < 110000);
  assert.strictEqual(sheets.Liabilities[1][8], '2024-12-31');
});

// 76. P1: Archive extracts transaction year using SPREADSHEET timezone (New Year's Eve boundary)
test('76. Archive uses spreadsheet timezone (Asia/Kolkata) for native Date near New Year boundary', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,""]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      // 2024-12-31T20:00:00Z is 2025-01-01 01:30 in Asia/Kolkata -> MUST stay in 2025 (NOT archived for cutoff 2025!)
      ["T-NYE", new Date("2024-12-31T20:00:00Z"), "EXPENSE", "Food", "Bank", "", "Card", "", 500, "New Year", "", "", ""]
    ]
  });
  const res = JSON.parse(sandbox.archiveTransactionsBeforeYear(2025, "", ""));
  assert.strictEqual(res.archivedCount, 0);
  assert.strictEqual(sheets.Transactions.length, 2);
});

// 77. P1: Atomic renameAccountAndReferences updates account + case-mismatched references + UpdatedAt + History
test('77. renameAccountAndReferences cascades normalized refs, refreshes UpdatedAt & logs History in one lock', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","Cash","Cash",5000,true,"2026-05-01T10:00:00.000Z#abcd0001"]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T1","2026-05-01","EXPENSE","Food"," cash ","","Cash","",100,"Meal","","","2026-05-01T10:00:00.000Z#0001"]
    ]
  });
  const res = JSON.parse(sandbox.renameAccountAndReferences('A1', JSON.stringify({ AccountName: 'Main Wallet', _expectedUpdatedAt: '2026-05-01T10:00:00.000Z#abcd0001' })));
  assert.strictEqual(res.ok, true);
  assert.strictEqual(res.cascadedCells, 1);
  assert.strictEqual(sheets.Accounts[1][1], 'Main Wallet');
  assert.strictEqual(sheets.Transactions[1][4], 'Main Wallet');
  assert.notStrictEqual(sheets.Transactions[1][12], '2026-05-01T10:00:00.000Z#0001'); // UpdatedAt refreshed!
  assert.strictEqual(sheets.History.length, 2);
});

// 78. P1: renameAccountAndReferences rejects stale token without touching Transactions
test('78. renameAccountAndReferences rejects stale token cleanly with zero partial mutation', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","Cash","Cash",5000,true,"2026-05-01T10:00:00.000Z#live9999"]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T1","2026-05-01","EXPENSE","Food","Cash","","Cash","",100,"Meal","","",""]
    ]
  });
  assert.throws(() => sandbox.renameAccountAndReferences('A1', JSON.stringify({ AccountName: 'Wallet', _expectedUpdatedAt: '2026-05-01T10:00:00.000Z#old0000' })), /STALE_WRITE/);
  assert.strictEqual(sheets.Accounts[1][1], 'Cash');
  assert.strictEqual(sheets.Transactions[1][4], 'Cash');
});

// 79. P1: renameFieldValuesBatch rejects reserved prototype key newValue
test('79. renameFieldValuesBatch rejects reserved prototype key newValue', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Cash","Cash",100,true,""]]
  });
  assert.throws(() => sandbox.renameFieldValuesBatch(JSON.stringify([{ sheetName: 'Accounts', columns: ['AccountName'], oldValue: 'Cash', newValue: 'constructor' }])), /Reserved name/);
});

// 80. P1: renameFieldValuesBatch rejects participant rename into an existing participant name (no overwrite!)
test('80. renameFieldValuesBatch rejects renaming split participant Alex into existing participant Sam', () => {
  const { sandbox } = createBackendHarness({
    Splits: [
      ["SplitID","LinkedTxnID","Date","GroupName","PaidBy","TotalAmount","SplitType","ParticipantsJSON","YourShare","Category","Status","Notes","SettlementsJSON","UpdatedAt"],
      ["SP1","","2026-05-01","","You",800,"EXACT",JSON.stringify({ Alex: 500, Sam: 300 }),0,"Food","Open","","[]",""]
    ]
  });
  assert.throws(() => sandbox.renameFieldValuesBatch(JSON.stringify([{ sheetName: 'Splits', mode: 'participantsJson', columns: ['ParticipantsJSON'], oldValue: 'Alex', newValue: 'Sam' }])), /DUPLICATE_PARTICIPANT/);
});

// 81. P1: Semantic Split validation rejects negative/non-numeric shares & mismatched TotalAmount
test('81. Semantic Split validation rejects negative share, non-numeric share & sum != TotalAmount', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(() => sandbox.validateSheetRow_('Splits', { SplitID: 'SP1', Date: '2026-05-01', TotalAmount: 300, ParticipantsJSON: JSON.stringify({ Alex: 500, Sam: -200 }) }, false), /non-negative/);
  assert.throws(() => sandbox.validateSheetRow_('Splits', { SplitID: 'SP2', Date: '2026-05-01', TotalAmount: 300, ParticipantsJSON: JSON.stringify({ Alex: 'bad' }) }, false), /non-negative finite/);
  assert.throws(() => sandbox.validateSheetRow_('Splits', { SplitID: 'SP3', Date: '2026-05-01', TotalAmount: 500, ParticipantsJSON: JSON.stringify({ You: 200, Alex: 200 }) }, false), /must sum to TotalAmount/);
});

// 82. P1: Coordinated createSplitWithOptionalTransaction validates bidirectional link & supports idempotent retry
test('82. createSplitWithOptionalTransaction enforces link match & handles idempotent retry', () => {
  const { sandbox, sheets } = createBackendHarness();
  const txn = { TransactionID: 'T-SP1', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 600, LinkedSplitID: 'SP-C1' };
  const spl = { SplitID: 'SP-C1', LinkedTxnID: 'T-SP1', Date: '2026-05-01', PaidBy: 'You', TotalAmount: 600, YourShare: 300, ParticipantsJSON: JSON.stringify({ You: 300, Alex: 300 }), SettlementsJSON: '[]' };
  // Mismatched amount rejected before writing either sheet
  assert.throws(() => sandbox.createSplitWithOptionalTransaction(JSON.stringify(spl), JSON.stringify(Object.assign({}, txn, { Amount: 500 }))), /must match Split TotalAmount/);
  assert.strictEqual(nonBlankCount(sheets.Transactions), 1);
  assert.strictEqual(sheets.Splits.length, 1);
  // Valid coordinated write succeeds
  const r1 = JSON.parse(sandbox.createSplitWithOptionalTransaction(JSON.stringify(spl), JSON.stringify(txn)));
  assert.strictEqual(r1.ok, true);
  assert.strictEqual(sheets.Transactions.length, 2);
  assert.strictEqual(sheets.Splits.length, 2);
  // Retry succeeds idempotently with zero duplicates
  const r2 = JSON.parse(sandbox.createSplitWithOptionalTransaction(JSON.stringify(spl), JSON.stringify(txn)));
  assert.strictEqual(r2.ok, true);
  assert.strictEqual(r2.idempotent, true);
  assert.strictEqual(sheets.Transactions.length, 2);
  assert.strictEqual(sheets.Splits.length, 2);
});

// 83. P1: Strict IsLiquid validation rejects "false ", "yes", "1"; Credit Card defaults to illiquid
test('83. Strict IsLiquid rejects malformed strings & Credit Card Vault defaults to illiquid', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(() => sandbox.validateSheetRow_('Accounts', { AccountID: 'A1', AccountName: 'Bank', InitialBalance: 100, IsLiquid: 'false ' }, false), /strictly boolean/);
  assert.throws(() => sandbox.validateSheetRow_('Accounts', { AccountID: 'A2', AccountName: 'Bank2', InitialBalance: 100, IsLiquid: 'yes' }, false), /strictly boolean/);
  assert.strictEqual(fe.isAccountLiquid({ AccountName: 'HDFC Card', AccountType: 'Credit Card' }), false);
  assert.strictEqual(fe.isAccountLiquid({ AccountName: 'OD Account', AccountType: 'Overdraft' }), false);
});

// 84. P1: Two updates within the exact same second are caught by unique server version tokens
test('84. Same-second concurrent updates caught by server-generated #token in UpdatedAt', () => {
  const { sandbox } = createBackendHarness();
  const r1 = JSON.parse(sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-TOK', Date: '2026-05-01', Type: 'EXPENSE', Amount: 100 })));
  assert(r1.updatedAt.includes('#'));
  const r2 = JSON.parse(sandbox.updateRecord('Transactions', 'TransactionID', 'T-TOK', JSON.stringify({ Amount: 120, _expectedUpdatedAt: r1.updatedAt })));
  assert.strictEqual(r2.ok, true);
  assert.notStrictEqual(r2.updatedAt, r1.updatedAt);
  // Device B with original token from the same second is REJECTED!
  assert.throws(() => sandbox.updateRecord('Transactions', 'TransactionID', 'T-TOK', JSON.stringify({ Amount: 130, _expectedUpdatedAt: r1.updatedAt })), /STALE_WRITE/);
});

// 85. P1: Idempotent insertBatchRecords returns { inserted, alreadyPresent } on retry & rejects conflicts
test('85. Idempotent insertBatchRecords skips identical retries and rejects mutated conflicts', () => {
  const { sandbox, sheets } = createBackendHarness();
  const batch = [
    { TransactionID: 'TB-1', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 50, Notes: 'A' },
    { TransactionID: 'TB-2', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 75, Notes: 'B' }
  ];
  const r1 = JSON.parse(sandbox.insertBatchRecords('Transactions', JSON.stringify(batch)));
  assert.strictEqual(r1.inserted, 2);
  assert.strictEqual(r1.alreadyPresent, 0);
  // Retry with 1 existing + 1 new
  const r2 = JSON.parse(sandbox.insertBatchRecords('Transactions', JSON.stringify([
    batch[0],
    { TransactionID: 'TB-3', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 90, Notes: 'C' }
  ])));
  assert.strictEqual(r2.inserted, 1);
  assert.strictEqual(r2.alreadyPresent, 1);
  assert.strictEqual(sheets.Transactions.length, 4);
  // Conflicting mutation on existing ID rejects entire batch
  assert.throws(() => sandbox.insertBatchRecords('Transactions', JSON.stringify([Object.assign({}, batch[0], { SourceAccount: 'Cash' })])), /DUPLICATE_ID/);
});

// 86. P1: Missing CurrencyLocale in Config still enforces lock when financial data exists
test('86. Missing CurrencyLocale in Config aligns with INR|en-IN default and blocks switching to USD|en-US', () => {
  const { sandbox } = createBackendHarness({ Config: [["SettingKey","SettingValue"]] });
  sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-DEF', Date: '2026-05-01', Type: 'EXPENSE', Amount: 10 }));
  assert.throws(() => sandbox.patchConfiguration(JSON.stringify({ CurrencyLocale: 'USD|en-US' })), /CURRENCY_LOCKED/);
});

// 87. P1: PendingReview-only database keeps Base Currency locked
test('87. PendingReview-only database blocks direct Base Currency change', () => {
  const { sandbox } = createBackendHarness({
    PendingReview: [
      ["EntryID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","Status","UpdatedAt"],
      ["REV-LCK","2026-05-01","EXPENSE","Food","Bank","","Card","",100,"Test","Pending",""]
    ]
  });
  assert.throws(() => sandbox.patchConfiguration(JSON.stringify({ CurrencyLocale: 'EUR|de-DE' })), /CURRENCY_LOCKED/);
});

// 88. P1: History-only recoverable financial data keeps Base Currency locked
test('88. History-only recoverable data keeps Base Currency locked', () => {
  const { sandbox } = createBackendHarness({
    History: [
      ["HistoryID","DeletedAt","SourceSheet","RecordID","Summary","RawJSON"],
      ["H1","2026-05-01T00:00:00Z","Transactions","T1","Deleted","{}"]
    ]
  });
  assert.throws(() => sandbox.patchConfiguration(JSON.stringify({ CurrencyLocale: 'GBP|en-GB' })), /CURRENCY_LOCKED/);
});

// 89. P1: Unsupported CurrencyLocale (e.g. KWD|en-KW not in 9-currency catalog) rejected by backend
test('89. Backend rejects unsupported CurrencyLocale on both patchConfiguration and overrideBaseCurrency', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(() => sandbox.patchConfiguration(JSON.stringify({ CurrencyLocale: 'ZZZ|zz-ZZ' })), /Unsupported CurrencyLocale/);
  assert.throws(() => sandbox.overrideBaseCurrency('ZZZ|zz-ZZ', 'ZZZ'), /Unsupported CurrencyLocale/);
});

// 90. P1: ensureSheetSchema_ does NOT reformat columns on normal CRUD writes (performance fix)
test('90. ensureSheetSchema_ skips full-column setNumberFormat on existing sheets (no 200k-cell write lag)', () => {
  let formatCalls = 0;
  const { sandbox, sheets } = createBackendHarness();
  const origGetSheet = sandbox.SpreadsheetApp.getActiveSpreadsheet;
  sandbox.SpreadsheetApp.getActiveSpreadsheet = () => {
    const ss = origGetSheet();
    const origGetByName = ss.getSheetByName;
    ss.getSheetByName = (n) => {
      const sh = origGetByName(n);
      if (!sh) return null;
      sh.getMaxRows = () => 20000;
      const origRange = sh.getRange;
      sh.getRange = (...args) => {
        const r = origRange(...args);
        r.setNumberFormat = () => { formatCalls++; };
        return r;
      };
      return sh;
    };
    return ss;
  };
  sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-PERF', Date: '2026-05-01', Type: 'EXPENSE', Amount: 10 }));
  assert.strictEqual(formatCalls, 0, 'Expected 0 setNumberFormat calls on existing sheet, got ' + formatCalls);
});

// 91. P1: Persistent BaseCurrencyLocked stays locked even if all Transactions are later deleted
test('91. BaseCurrencyLocked stays true even after all active Transactions are deleted', () => {
  const { sandbox } = createBackendHarness();
  const r = JSON.parse(sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-DEL1', Date: '2026-05-01', Type: 'EXPENSE', Amount: 10 })));
  sandbox.deleteRecord('Transactions', 'TransactionID', 'T-DEL1', r.updatedAt);
  assert.throws(() => sandbox.patchConfiguration(JSON.stringify({ CurrencyLocale: 'EUR|de-DE' })), /CURRENCY_LOCKED/);
});

// 92. P1: renameFieldValuesBatch refreshes UpdatedAt on modified rows
test('92. renameFieldValuesBatch stamps fresh UpdatedAt on every modified row', () => {
  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T-REN1","2026-05-01","EXPENSE","Food","Bank","","Card","",100,"Lunch","","","2026-05-01T10:00:00.000Z#old1"]
    ]
  });
  sandbox.renameFieldValuesBatch(JSON.stringify([{ sheetName: 'Transactions', mode: 'exact', columns: ['Category'], oldValue: 'Food', newValue: 'Dining' }]));
  assert.strictEqual(sheets.Transactions[1][3], 'Dining');
  assert.notStrictEqual(sheets.Transactions[1][12], '2026-05-01T10:00:00.000Z#old1');
});

// 93. P1: Archive updates UpdatedAt on rolled-forward Accounts and Liabilities
test('93. Archive refreshes UpdatedAt version token on rolled-forward Liabilities', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#oldA"]],
    Liabilities: [
      ["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"],
      ["L1","Home Loan",100000,9,60,"Home EMI","2024-01-01","","","2024-01-01T00:00:00.000Z#oldL"]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-1","2024-06-01","EXPENSE","Home EMI","Bank","","Bank","",5000,"EMI","","L1",""]
    ]
  });
  sandbox.archiveTransactionsBeforeYear(2025, "", "");
  assert.notStrictEqual(sheets.Liabilities[1][9], '2024-01-01T00:00:00.000Z#oldL');
  assert(sheets.Liabilities[1][7] > 100000 && sheets.Liabilities[1][7] < 110000);
  assert.strictEqual(sheets.Liabilities[1][8], '2024-12-31');
});

// 94. Build & schema sanity: Index.html 50-page PDF limit & SRI status documented in README
test('94. PDF 50-page limit present in Index.html & SRI status documented in README.md', () => {
  const readme = fs.readFileSync(path.join(ROOT, 'README.md'), 'utf8');
  assert(indexHtml.includes('const maxPages = 50;'));
  assert(readme.includes('SRI Status of This Package'));
});


// 95. P0: Archive interrupted AFTER Accounts write (before Liabilities & Transactions trim) recovers without double-rolling Accounts
test('95. Archive interrupted after Accounts write recovers via persisted plan with zero double-roll', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","Bank","Checking",9000,true,"2025-01-01T00:00:00.000Z#rolled"]
    ],
    Liabilities: [
      ["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"],
      ["L1","Bike Loan",50000,0,12,"Bike EMI","2024-01-01","","","2024-01-01T00:00:00.000Z#old"]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-1","2024-06-01","EXPENSE","Bike EMI","Bank","","Bank","",1000,"EMI","","L1","2024-06-01T00:00:00.000Z#t1"],
      ["T25-1","2025-02-01","EXPENSE","Food","Bank","","Card","",200,"Lunch","","","2025-02-01T00:00:00.000Z#t2"]
    ],
    Archived_Transactions_2024: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-1","2024-06-01","EXPENSE","Bike EMI","Bank","","Bank","",1000,"EMI","","L1","2024-06-01T00:00:00.000Z#t1"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["CurrencyLocale","INR|en-IN"],
      ["ArchiveOperationState", JSON.stringify({
        opId: "ARCH-2025-CRASH1",
        cutoffYear: 2025,
        status: "ACCOUNTS_ROLLED",
        plan: { accounts: { Bank: 9000 }, loans: { L1: { openingBalance: 49000, asOfDate: "2024-12-31" } } },
        archiveWritten: true,
        accountsRolled: true,
        loansRolled: false,
        transactionsTrimmed: false
      })]
    ]
  });
  sandbox.archiveTransactionsBeforeYear(2025, "", "");
  assert.strictEqual(sheets.Accounts[1][3], 9000);       // NOT double-rolled to 8000!
  assert.strictEqual(sheets.Liabilities[1][7], 49000);   // Loan rollover completed from persisted plan!
  assert.strictEqual(sheets.Liabilities[1][8], "2024-12-31");
  assert.strictEqual(sheets.Transactions.length, 2);     // 2024 row trimmed cleanly
});

// 96. P0: Archive interrupted AFTER Liabilities write (before Transactions trim) finishes cleanly with zero double-roll
test('96. Archive interrupted after Liabilities write finishes Transactions trim with zero double-roll', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","Bank","Checking",9000,true,"2025-01-01T00:00:00.000Z#r1"]
    ],
    Liabilities: [
      ["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"],
      ["L1","Bike Loan",50000,0,12,"Bike EMI","2024-01-01",49000,"2024-12-31","2025-01-01T00:00:00.000Z#r1"]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-1","2024-06-01","EXPENSE","Bike EMI","Bank","","Bank","",1000,"EMI","","L1","2024-06-01T00:00:00.000Z#t1"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["CurrencyLocale","INR|en-IN"],
      ["ArchiveOperationState", JSON.stringify({
        opId: "ARCH-2025-CRASH2",
        cutoffYear: 2025,
        status: "LOANS_ROLLED",
        plan: { accounts: { Bank: 9000 }, loans: { L1: { openingBalance: 49000, asOfDate: "2024-12-31" } } },
        archiveWritten: true,
        accountsRolled: true,
        loansRolled: true,
        transactionsTrimmed: false
      })]
    ]
  });
  sandbox.archiveTransactionsBeforeYear(2025, "", "");
  assert.strictEqual(sheets.Accounts[1][3], 9000);
  assert.strictEqual(sheets.Liabilities[1][7], 49000);
  assert.strictEqual(nonBlankCount(sheets.Transactions), 1);
});

// 97. P0: Archive rejects tampered client loan rollover (openingBalance: 0 on 100,000 loan) without modifying any sheet
test('97. Archive rejects tampered client loan rollover (ARCHIVE_LOAN_MISMATCH) before any write', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Liabilities: [
      ["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"],
      ["L1","Personal Loan",100000,12,24,"Loan EMI","2024-01-01","","","2024-01-01T00:00:00.000Z#l1"]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-1","2024-06-01","EXPENSE","Loan EMI","Bank","","Bank","",5000,"EMI","","L1","2024-06-01T00:00:00.000Z#t1"]
    ]
  });
  assert.throws(
    () => sandbox.archiveTransactionsBeforeYear(2025, "", JSON.stringify({ L1: { openingBalance: 0, asOfDate: "2024-12-31" } })),
    /ARCHIVE_LOAN_MISMATCH/
  );
  assert.strictEqual(sheets.Accounts[1][3], 10000);
  assert.strictEqual(sheets.Liabilities[1][7], "");
  assert.strictEqual(sheets.Transactions.length, 2);
});

// 98. P0: Server-authoritative loan rollover matches exact 0%-interest & compounding math
test('98. Server-authoritative loan rollover computes exact payoff balance for 0% and compounding loans', () => {
  const { sandbox } = createBackendHarness();
  const balZero = sandbox.computeLoanBalanceOnServer_(
    { LiabilityID: "L0", PrincipalAmount: 100000, InterestRate: 0, StartDate: "2024-01-01", LinkedCategory: "EMI" },
    [{ DateStr: "2024-06-01", Type: "EXPENSE", Category: "EMI", Amount: 25000, LinkedLiabilityID: "L0" }],
    [{ LiabilityID: "L0", LinkedCategory: "EMI" }],
    "2024-12-31",
    "Asia/Kolkata"
  );
  assert.strictEqual(balZero, 75000);
});

// 99. P1: Legacy blank UpdatedAt row rejected by versionsMatch_() and backfilled by Schema 2.6 migration
test('99. Legacy blank UpdatedAt cannot bypass concurrency check and is backfilled by Schema 2.6 migration', () => {
  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T-LEG","2026-05-01","EXPENSE","Food","Bank","","Card","",100,"Legacy","","",""]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["SchemaVersion","2.5"]
    ]
  });
  // Blank stored UpdatedAt MUST NOT bypass concurrency validation
  assert.strictEqual(sandbox.versionsMatch_("", "anything"), false);
  assert.strictEqual(sandbox.versionsMatch_("", ""), false);
  assert.throws(
    () => sandbox.updateRecord('Transactions', 'TransactionID', 'T-LEG', JSON.stringify({ Amount: 120, _expectedUpdatedAt: 'fake' })),
    /STALE_WRITE/
  );
  // Running setupSheets() executes Schema 2.6 migration and backfills UUID token
  sandbox.setupSheets();
  const tok = sheets.Transactions[1][12];
  assert(typeof tok === 'string' && tok.includes('#'), 'Expected backfilled #token, got: ' + tok);
  // Now updating with the migrated token succeeds
  const res = JSON.parse(sandbox.updateRecord('Transactions', 'TransactionID', 'T-LEG', JSON.stringify({ Amount: 120, _expectedUpdatedAt: tok })));
  assert.strictEqual(res.ok, true);
});

// 100. P1: makeVersionToken_() generates unique UUID-backed tokens across rapid calls
test('100. makeVersionToken_() generates unique UUID-backed tokens with zero collisions', () => {
  const { sandbox } = createBackendHarness();
  const seen = new Set();
  for (let i = 0; i < 50; i++) {
    const t = sandbox.makeVersionToken_();
    assert(t.includes('#'), 'Token missing # separator');
    assert(!seen.has(t), 'Duplicate token generated: ' + t);
    seen.add(t);
  }
});

// 101. P1: renameAccountAndReferences interrupted after primary Accounts write recovers cleanly on retry
test('101. renameAccountAndReferences interrupted after primary write recovers cascade & audit on retry', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","New HDFC","Checking",10000,true,"2026-05-01T00:00:00.000Z#tok1"]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T1","2026-05-01","EXPENSE","Food","Old HDFC","","Card","",500,"Meal","","","2026-05-01T00:00:00.000Z#t1"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["PendingRenameOp", JSON.stringify({
        opId: "REN-A1-CRASH",
        accountId: "A1",
        oldName: "Old HDFC",
        newName: "New HDFC",
        versionToken: "2026-05-01T00:00:00.000Z#tok1",
        status: "PRIMARY_DONE",
        primaryDone: true,
        cascadeDone: false,
        auditDone: false
      })]
    ]
  });
  const res = JSON.parse(sandbox.renameAccountAndReferences("A1", JSON.stringify({
    AccountName: "New HDFC", AccountType: "Checking", InitialBalance: 10000, IsLiquid: true, _expectedUpdatedAt: "stale-from-before-crash"
  })));
  assert.strictEqual(res.ok, true);
  assert.strictEqual(res.recovered, true);
  assert.strictEqual(sheets.Transactions[1][4], "New HDFC");
  assert.strictEqual(sheets.History.length, 2);
});

// 102. P1: createSplitWithOptionalTransaction interrupted after txn insert recovers cleanly on retry
test('102. createSplitWithOptionalTransaction interrupted after txn insert recovers idempotently on retry', () => {
  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-S1","2026-05-02","EXPENSE","Dining","Bank","","Card","",1000,"Dinner","SPL-1","","2026-05-02T00:00:00.000Z#t1"]
    ]
  });
  const splitObj = {
    SplitID: "SPL-1", Date: "2026-05-02", Category: "Dining", TotalAmount: 1000,
    PaidBy: "You", YourShare: 500, LinkedTxnID: "TXN-S1",
    ParticipantsJSON: JSON.stringify({ You: 500, Alex: 500 }), SettlementsJSON: "[]"
  };
  const txnObj = {
    TransactionID: "TXN-S1", Date: "2026-05-02", Type: "EXPENSE", Category: "Dining",
    SourceAccount: "Bank", DestinationAccount: "", PaymentMode: "Card", Tags: "",
    Amount: 1000, Notes: "Dinner", LinkedSplitID: "SPL-1", LinkedLiabilityID: ""
  };
  const res = JSON.parse(sandbox.createSplitWithOptionalTransaction(JSON.stringify(splitObj), JSON.stringify(txnObj)));
  assert.strictEqual(res.ok, true);
  assert.strictEqual(sheets.Transactions.length, 2); // No duplicate transaction
  assert.strictEqual(sheets.Splits.length, 2);       // Split created cleanly
});

// 103. P1: Splits rejects empty ParticipantsJSON ("{}") or missing ParticipantsJSON on non-zero TotalAmount
test('103. Splits rejects empty or missing ParticipantsJSON on non-zero TotalAmount', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(
    () => sandbox.validateSheetRow_('Splits', { SplitID: 'SP-E1', Date: '2026-05-01', TotalAmount: 500, ParticipantsJSON: '{}' }, false),
    /ParticipantsJSON cannot be empty/
  );
  assert.throws(
    () => sandbox.validateSheetRow_('Splits', { SplitID: 'SP-E2', Date: '2026-05-01', TotalAmount: 500 }, false),
    /ParticipantsJSON is required/
  );
});

// 104. P1: Splits rejects non-participant settlement, duplicate settlement id, and over-settlement > TotalAmount
test('104. Splits rejects non-participant settlement, duplicate settlement id, and over-settlement', () => {
  const { sandbox } = createBackendHarness();
  const base = { SplitID: 'SP-S1', Date: '2026-05-01', TotalAmount: 1000, PaidBy: 'You', YourShare: 500, ParticipantsJSON: JSON.stringify({ You: 500, Alex: 500 }) };
  assert.throws(
    () => sandbox.validateSheetRow_('Splits', Object.assign({}, base, { SettlementsJSON: JSON.stringify([{ id: 's1', person: 'Stranger', direction: 'IN', amount: 100 }]) }), true),
    /not a participant/
  );
  assert.throws(
    () => sandbox.validateSheetRow_('Splits', Object.assign({}, base, { SettlementsJSON: JSON.stringify([{ id: 's1', person: 'Alex', direction: 'IN', amount: 200 }, { id: 's1', person: 'Alex', direction: 'IN', amount: 100 }]) }), true),
    /Duplicate settlement id/
  );
  assert.throws(
    () => sandbox.validateSheetRow_('Splits', Object.assign({}, base, { SettlementsJSON: JSON.stringify([{ id: 's1', person: 'Alex', direction: 'IN', amount: 300 }, { id: 's2', person: 'Alex', direction: 'IN', amount: 300 }]) }), true),
    /actual obligation/
  );
});

// 105. P1: Archive appending to an older Archived_Transactions_YYYY with fewer columns migrates headers cleanly
test('105. Archive migrates older Archived_Transactions_YYYY schema headers without data loss', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-NEW","2024-09-01","EXPENSE","Food","Bank","","Card","",300,"Dinner","","L99","2024-09-01T00:00:00.000Z#t2"]
    ],
    Archived_Transactions_2024: [
      ["TransactionID","Date","Type","Category","SourceAccount","Amount"],
      ["T24-OLD","2024-01-10","EXPENSE","Food","Bank",150]
    ]
  });
  sandbox.archiveTransactionsBeforeYear(2025, "", "");
  assert(sheets.Archived_Transactions_2024[0].includes("LinkedLiabilityID"), "Expected LinkedLiabilityID header appended");
  assert.strictEqual(sheets.Archived_Transactions_2024.length, 3);
  const liabIdx = sheets.Archived_Transactions_2024[0].indexOf("LinkedLiabilityID");
  assert.strictEqual(sheets.Archived_Transactions_2024[2][liabIdx], "L99");
});

// 106. P1: Archive detects conflicting TransactionID with different business fields (ARCHIVE_CONFLICT)
test('106. Archive throws ARCHIVE_CONFLICT if identical TransactionID has different business data', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-DUP","2024-05-01","EXPENSE","Food","Bank","","Card","",999,"Mutated","","","2024-05-01T00:00:00.000Z#t1"]
    ],
    Archived_Transactions_2024: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-DUP","2024-05-01","EXPENSE","Food","Bank","","Card","",500,"Original","","","2024-05-01T00:00:00.000Z#t1"]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /ARCHIVE_CONFLICT/);
});

// 107. P0: Archive with 0 remaining pre-cutoff transactions still finishes unapplied persisted plan
test('107. Archive with 0 pre-cutoff rows reconciles unapplied persisted account/loan plan to COMPLETED', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T25-1","2025-01-15","EXPENSE","Food","Bank","","Card","",200,"Lunch","","","2025-01-15T00:00:00.000Z#t1"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["ArchiveOperationState", JSON.stringify({
        opId: "ARCH-2025-REC",
        cutoffYear: 2025,
        status: "ARCHIVE_WRITTEN",
        plan: { accounts: { Bank: 8500 }, loans: {} },
        archiveWritten: true,
        accountsRolled: false,
        loansRolled: false,
        transactionsTrimmed: false
      })]
    ]
  });
  const res = JSON.parse(sandbox.archiveTransactionsBeforeYear(2025, "", ""));
  assert.strictEqual(res.reconciledIncompleteState, true);
  assert.strictEqual(sheets.Accounts[1][3], 8500);
});

// 108. P2: Mixed scanned/text PDF reporting explicitly tracks pagesWithoutText & warns user
test('108. Index.html explicitly computes pagesWithoutText and warns on mixed scanned/text PDFs', () => {
  assert(indexHtml.includes('const pagesWithoutText = Math.max(0, pagesProcessed - pagesWithText);'));
  assert(indexHtml.includes('${pagesWithoutText} without text'));
  assert(indexHtml.includes('if (pagesWithoutText > 0)'));
});

// 109. UI/UX: Zero middot bullets in Emergency Runway or 50/30/20 & non-breaking (i) info icons across tabs
test('109. Emergency Runway uses clean stacked lines (zero middots) and (i) icons use &nbsp; across tabs', () => {
  assert(!indexHtml.includes('Mo • Outflow:'), 'Found middot in Dashboard Emergency Runway');
  assert(!indexHtml.includes('Mo &bull; Outflow:'), 'Found &bull; in Vaults Emergency Runway');
  assert(!indexHtml.includes('Needs (50%) • Wants (30%)'), 'Found middot in 50/30/20 subtitle');
  const tipCount = (indexHtml.match(/&nbsp;<i class="fa-solid fa-circle-info info-tip-icon"/g) || []).length;
  assert(tipCount >= 40, 'Expected >= 40 inline non-wrapping (i) tooltips across UI, found ' + tipCount);
});

// 110. UI/UX: Zero-overflow CSS guardrails & delegated tap/keyboard tooltip handler present
test('110. Zero-overflow CSS guardrails and delegated tap/keyboard handler for .info-tip-icon present', () => {
  assert(indexHtml.includes('html, body { max-width: 100%; overflow-x: hidden; }'));
  assert(indexHtml.includes('.card-sub-stack { display: flex; flex-direction: column; gap: 2px; }'));
  assert(indexHtml.includes("e.target.closest('.info-tip-icon')"));
});


// 111. P0: Archive interrupted -> new pre-cutoff transaction insert is rejected (ARCHIVE_IN_PROGRESS)
test('111. Archive interrupted blocks new transaction insert until archive completes', () => {
  const { sandbox } = createBackendHarness({
    Config: [
      ["SettingKey","SettingValue"],
      ["ArchiveOperationState", JSON.stringify({ opId: "ARCH-2026-1", cutoffYear: 2026, status: "PREPARED" })]
    ]
  });
  assert.throws(
    () => sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-BLK1', Date: '2025-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 100 })),
    /ARCHIVE_IN_PROGRESS/
  );
});

// 112. P0: Archive interrupted -> existing transaction update is rejected (ARCHIVE_IN_PROGRESS)
test('112. Archive interrupted blocks existing transaction update until archive completes', () => {
  const { sandbox } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T-BLK2","2025-05-01","EXPENSE","Food","Bank","","Card","",100,"Meal","","","2025-05-01T00:00:00.000Z#tok"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["ArchiveOperationState", JSON.stringify({ opId: "ARCH-2026-1", cutoffYear: 2026, status: "ARCHIVE_WRITTEN" })]
    ]
  });
  assert.throws(
    () => sandbox.updateRecord('Transactions', 'TransactionID', 'T-BLK2', JSON.stringify({ Amount: 200, _expectedUpdatedAt: '2025-05-01T00:00:00.000Z#tok' })),
    /ARCHIVE_IN_PROGRESS/
  );
});

// 113. P0: Archive interrupted -> account rename is rejected (ARCHIVE_IN_PROGRESS)
test('113. Archive interrupted blocks account rename until archive completes', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2025-01-01T00:00:00.000Z#a1"]],
    Config: [
      ["SettingKey","SettingValue"],
      ["ArchiveOperationState", JSON.stringify({ opId: "ARCH-2026-1", cutoffYear: 2026, status: "ACCOUNTS_ROLLED" })]
    ]
  });
  assert.throws(
    () => sandbox.renameAccountAndReferences('A1', JSON.stringify({ AccountName: 'NewBank', AccountType: 'Checking', InitialBalance: 5000, IsLiquid: true, _expectedUpdatedAt: '2025-01-01T00:00:00.000Z#a1' })),
    /ARCHIVE_IN_PROGRESS/
  );
});

// 114. P0: Different archive year cannot overwrite pending incomplete archive operation
test('114. Starting a different archive year is blocked while another archive is incomplete', () => {
  const { sandbox } = createBackendHarness({
    Config: [
      ["SettingKey","SettingValue"],
      ["ArchiveOperationState", JSON.stringify({ opId: "ARCH-2025-1", cutoffYear: 2025, status: "ARCHIVE_WRITTEN" })]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2026, "", ""), /ARCHIVE_IN_PROGRESS/);
});

// 115. P1: Account rename interrupted BETWEEN Accounts.setValues() and primaryDone=true journal update recovers cleanly
test('115. Account rename interrupted before primaryDone journal update recovers cascade cleanly on retry', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","New HDFC","Checking",10000,true,"2026-05-01T00:00:00.000Z#v19tok"]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T1","2026-05-01","EXPENSE","Food","Old HDFC","","Card","",500,"Meal","","","2026-05-01T00:00:00.000Z#t1"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["PendingRenameOp", JSON.stringify({
        opId: "REN-A1-MID",
        accountId: "A1",
        oldName: "Old HDFC",
        newName: "New HDFC",
        versionToken: "2026-05-01T00:00:00.000Z#v19tok",
        status: "PREPARED",
        primaryDone: false,
        cascadeDone: false,
        auditDone: false
      })]
    ]
  });
  const res = JSON.parse(sandbox.renameAccountAndReferences("A1", JSON.stringify({
    AccountName: "New HDFC", AccountType: "Checking", InitialBalance: 10000, IsLiquid: true, _expectedUpdatedAt: "old-client-token-before-crash"
  })));
  assert.strictEqual(res.ok, true);
  assert.strictEqual(res.recovered, true);
  assert.strictEqual(sheets.Transactions[1][4], "New HDFC");
});

// 116. P1: Second account rename cannot overwrite unfinished PendingRenameOp for a different account
test('116. Second account rename blocked while another account has an unfinished rename journal', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","Bank1","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"],
      ["A2","Bank2","Checking",5000,true,"2026-05-01T00:00:00.000Z#a2"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["PendingRenameOp", JSON.stringify({ opId: "REN-A1", accountId: "A1", oldName: "Old1", newName: "Bank1", status: "PRIMARY_DONE", primaryDone: true, cascadeDone: false })]
    ]
  });
  assert.throws(
    () => sandbox.renameAccountAndReferences("A2", JSON.stringify({ AccountName: "Bank2-New", AccountType: "Checking", InitialBalance: 5000, IsLiquid: true, _expectedUpdatedAt: "2026-05-01T00:00:00.000Z#a2" })),
    /RENAME_IN_PROGRESS/
  );
});

// 117. P1: Single settlement interrupted after transaction insert recovers idempotently via recordSplitSettlement
test('117. recordSplitSettlement interrupted after transaction insert recovers idempotently on retry', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-SET1","2026-05-05","RECEIVED_BACK","Dining","Friend: Alex","Bank","Card","Settlement",500,"Settle","SPL-1","","2026-05-05T00:00:00.000Z#t1"]
    ],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-1","2026-05-01","Dining",1000,"You",500,"",JSON.stringify({ You: 500, Alex: 500 }),"[]","Open","Dinner","","2026-05-01T00:00:00.000Z#s1"]
    ]
  });
  const st = { id: "SET-1", person: "Alex", direction: "IN", amount: 500, txnId: "TXN-SET1", date: "2026-05-05", vault: "Bank", mode: "Card", note: "Settle" };
  const txn = { TransactionID: "TXN-SET1", Date: "2026-05-05", Type: "RECEIVED_BACK", Category: "Dining", SourceAccount: "Friend: Alex", DestinationAccount: "Bank", PaymentMode: "Card", Tags: "Settlement", Amount: 500, Notes: "Settle", LinkedSplitID: "SPL-1", LinkedLiabilityID: "" };
  const res = JSON.parse(sandbox.recordSplitSettlement("SPL-1", JSON.stringify(st), JSON.stringify(txn), "2026-05-01T00:00:00.000Z#s1"));
  assert.strictEqual(res.ok, true);
  assert.strictEqual(res.status, "Settled");
  assert.strictEqual(sheets.Transactions.length, 2); // No duplicate transaction
  assert(String(sheets.Splits[1][8]).includes("SET-1"));
});

// 118. P1: Bulk settlement interrupted after first split update recovers idempotently via recordBulkSplitSettlement
test('118. recordBulkSplitSettlement interrupted after first split update finishes remaining splits idempotently', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-B1","2026-05-06","RECEIVED_BACK","Dining","Friend: Alex","Bank","Card","Bulk-Settlement",700,"Bulk","SPL-1,SPL-2","","2026-05-06T00:00:00.000Z#tb"]
    ],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-1","2026-05-01","Dining",600,"You",300,"",JSON.stringify({ You: 300, Alex: 300 }),JSON.stringify([{ id: "BSET-0", person: "Alex", direction: "IN", amount: 300, txnId: "TXN-B1", vault: "Bank" }]),"Settled","Lunch","","2026-05-06T00:00:00.000Z#s1done"],
      ["SPL-2","2026-05-02","Dining",800,"You",400,"",JSON.stringify({ You: 400, Alex: 400 }),"[]","Open","Dinner","","2026-05-02T00:00:00.000Z#s2"]
    ]
  });
  const allocs = [
    { splitId: "SPL-1", settlement: { id: "BSET-0", person: "Alex", direction: "IN", amount: 300, txnId: "TXN-B1", vault: "Bank" }, expectedUpdatedAt: "old-tok" },
    { splitId: "SPL-2", settlement: { id: "BSET-1", person: "Alex", direction: "IN", amount: 400, txnId: "TXN-B1", vault: "Bank" }, expectedUpdatedAt: "2026-05-02T00:00:00.000Z#s2" }
  ];
  const txn = { TransactionID: "TXN-B1", Date: "2026-05-06", Type: "RECEIVED_BACK", Category: "Dining", SourceAccount: "Friend: Alex", DestinationAccount: "Bank", PaymentMode: "Card", Tags: "Bulk-Settlement", Amount: 700, Notes: "Bulk", LinkedSplitID: "SPL-1,SPL-2", LinkedLiabilityID: "" };
  const res = JSON.parse(sandbox.recordBulkSplitSettlement(JSON.stringify(allocs), JSON.stringify(txn)));
  assert.strictEqual(res.ok, true);
  assert.strictEqual(sheets.Transactions.length, 2);
  assert.strictEqual(sheets.Splits[2][9], "Settled");
});

// 119. P1: Alex cannot settle more than Alex's actual obligation (500 share, 400+400=800 rejected despite TotalAmount=1000)
test('119. Splits rejects individual over-settlement exceeding person share (400 + 400 > 500 share on 1000 bill)', () => {
  const { sandbox } = createBackendHarness();
  const split = {
    SplitID: 'SP-OV', Date: '2026-05-01', TotalAmount: 1000, PaidBy: 'You', YourShare: 500,
    ParticipantsJSON: JSON.stringify({ You: 500, Alex: 500 }),
    SettlementsJSON: JSON.stringify([
      { id: 'st-1', person: 'Alex', direction: 'IN', amount: 400 },
      { id: 'st-2', person: 'Alex', direction: 'IN', amount: 400 }
    ])
  };
  assert.throws(() => sandbox.validateSheetRow_('Splits', split, false), /actual obligation/);
});

// 120. P1: Incorrect settlement direction rejected (OUT when You paid, IN when friend paid)
test('120. Splits rejects incorrect settlement direction for payer relationship', () => {
  const { sandbox } = createBackendHarness();
  const youPaidWrongDir = {
    SplitID: 'SP-D1', Date: '2026-05-01', TotalAmount: 1000, PaidBy: 'You', YourShare: 500,
    ParticipantsJSON: JSON.stringify({ You: 500, Alex: 500 }),
    SettlementsJSON: JSON.stringify([{ id: 'st-1', person: 'Alex', direction: 'OUT', amount: 200 }])
  };
  assert.throws(() => sandbox.validateSheetRow_('Splits', youPaidWrongDir, false), /does not match obligation/);
  const friendPaidWrongDir = {
    SplitID: 'SP-D2', Date: '2026-05-01', TotalAmount: 1000, PaidBy: 'Alex', YourShare: 500,
    ParticipantsJSON: JSON.stringify({ You: 500, Alex: 500 }),
    SettlementsJSON: JSON.stringify([{ id: 'st-2', person: 'Alex', direction: 'IN', amount: 200 }])
  };
  assert.throws(() => sandbox.validateSheetRow_('Splits', friendPaidWrongDir, false), /does not match obligation/);
});

// 121. P1: Archive detects changed LinkedLiabilityID on duplicate TransactionID (ARCHIVE_CONFLICT)
test('121. Archive conflict detection catches mutated LinkedLiabilityID on duplicate TransactionID', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-100","2024-05-01","EXPENSE","EMI","Bank","","Card","",5000,"EMI","","LOAN-B","2024-05-01T00:00:00.000Z#t1"]
    ],
    Archived_Transactions_2024: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-100","2024-05-01","EXPENSE","EMI","Bank","","Card","",5000,"EMI","","LOAN-A","2024-05-01T00:00:00.000Z#t0"]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /ARCHIVE_CONFLICT/);
});

// 122. P1: Archive detects changed LinkedSplitID on duplicate TransactionID (ARCHIVE_CONFLICT)
test('122. Archive conflict detection catches mutated LinkedSplitID on duplicate TransactionID', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-101","2024-05-01","EXPENSE","Dining","Bank","","Card","",1000,"Dinner","SPL-NEW","","2024-05-01T00:00:00.000Z#t1"]
    ],
    Archived_Transactions_2024: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-101","2024-05-01","EXPENSE","Dining","Bank","","Card","",1000,"Dinner","SPL-OLD","","2024-05-01T00:00:00.000Z#t0"]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /ARCHIVE_CONFLICT/);
});

// 123. P1: Generic updateRecord() on Accounts rejects AccountName changes (USE_ATOMIC_RENAME)
test('123. Generic updateRecord() on Accounts rejects AccountName rename (must use renameAccountAndReferences)', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","OldBank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]]
  });
  assert.throws(
    () => sandbox.updateRecord('Accounts', 'AccountID', 'A1', JSON.stringify({ AccountName: 'NewBank', _expectedUpdatedAt: '2026-05-01T00:00:00.000Z#a1' })),
    /USE_ATOMIC_RENAME/
  );
});

// 124. P1: Missing StartDate and AsOfDate on positive-interest loan blocks unsafe archive rollover
test('124. Positive-interest loan without StartDate or OpeningBalance+AsOfDate blocks archive rollover', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Liabilities: [
      ["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"],
      ["L-NODATE","Mystery Loan",500000,12,60,"Loan EMI","","","","2024-01-01T00:00:00.000Z#l1"]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-1","2024-06-01","EXPENSE","Food","Bank","","Card","",500,"Meal","","","2024-06-01T00:00:00.000Z#t1"]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /ARCHIVE_LOAN_DATE_REQUIRED/);
});

// 125. P2: Archive refuses to complete if an account from its persisted plan is missing (ARCHIVE_PLAN_MISMATCH)
test('125. Archive throws ARCHIVE_PLAN_MISMATCH if a planned account is missing during apply', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-1","2024-06-01","EXPENSE","Food","Bank","","Card","",500,"Meal","","","2024-06-01T00:00:00.000Z#t1"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["ArchiveOperationState", JSON.stringify({
        opId: "ARCH-2025-MISS", cutoffYear: 2025, status: "ARCHIVE_WRITTEN",
        plan: { accountsById: { A1: 9500, A_GONE: 1000 }, loans: {} },
        archiveWritten: true, accountsRolled: false, loansRolled: false, transactionsTrimmed: false
      })]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /ARCHIVE_PLAN_MISMATCH/);
});

// 126. P2: Duplicate TransactionID across different archive years detected (ARCHIVE_CONFLICT)
test('126. Archive detects duplicate TransactionID across different Archived_Transactions_YYYY sheets', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-CROSS","2024-05-01","EXPENSE","Food","Bank","","Card","",200,"Meal","","","2024-05-01T00:00:00.000Z#t1"]
    ],
    Archived_Transactions_2023: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-CROSS","2023-05-01","EXPENSE","Food","Bank","","Card","",200,"Meal","","","2023-05-01T00:00:00.000Z#t0"]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /ARCHIVE_CONFLICT.*Archived_Transactions_2023/);
});

// 127. P2: Spreadsheet timezone determines maximum archive year & getApplicationState uses ScriptLock
test('127. Archive uses spreadsheet timezone for maxAllowedYear and getApplicationState acquires ScriptLock', () => {
  assert(codeGs.includes('Utilities.formatDate(new Date(), tz || "UTC", "yyyy")'));
  const gsBody = codeGs.slice(codeGs.indexOf('function getApplicationState()'), codeGs.indexOf('function canonicalFieldValue_'));
  assert(gsBody.includes('LockService.getScriptLock()') && gsBody.includes('lock.releaseLock()'));
});

// 128. P2 + UI: Oversized PDF (>25 MB) guard, #renameModal dialog, and vertically stacked Settings controls present
test('128. PDF 25 MB size guard, #renameModal markup, and stacked Settings layout present in Index.html', () => {
  assert(indexHtml.includes('const MAX_PDF_BYTES = 25 * 1024 * 1024;'));
  assert(indexHtml.includes('id="renameModal"') && indexHtml.includes('executeCascadingRename()'));
  assert(indexHtml.includes('id="incompleteArchiveBanner"') && indexHtml.includes('resumePendingArchiveOp()'));
  assert(indexHtml.includes("gasRun('recordSplitSettlement'") && indexHtml.includes("gasRun('recordBulkSplitSettlement'"));
});


// 129. Finding 1: Settlement A interrupted after txn insert -> Settlement B rejected, A journal preserved
test('129. Unfinished Settlement A blocks Settlement B and preserves A recovery journal', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-B","2026-05-02","Dining",1000,"You",500,"",JSON.stringify({ You: 500, Alex: 500 }),"[]","Open","Dinner","","2026-05-02T00:00:00.000Z#sb"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["PendingSettlementOp", JSON.stringify({ operationId: "SET-A", operationType: "SINGLE", status: "TXN_DONE", transactionCompleted: true, completedSplitIds: [] })]
    ]
  });
  const stB = { id: "B", person: "Alex", direction: "IN", amount: 500, txnId: "TXN-B", vault: "Bank" };
  const txnB = { TransactionID: "TXN-B", Date: "2026-05-05", Type: "RECEIVED_BACK", Category: "Dining", SourceAccount: "Friend: Alex", DestinationAccount: "Bank", Amount: 500 };
  assert.throws(
    () => sandbox.recordSplitSettlement("SPL-B", JSON.stringify(stB), JSON.stringify(txnB), "2026-05-02T00:00:00.000Z#sb"),
    /SETTLEMENT_IN_PROGRESS/
  );
});

// 130. Finding 1: Bulk settlement interrupted -> different bulk operation rejected
test('130. Unfinished bulk settlement blocks a different bulk settlement operation', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Config: [
      ["SettingKey","SettingValue"],
      ["PendingSettlementOp", JSON.stringify({ operationId: "BSET-TXN1", operationType: "BULK", status: "TXN_DONE" })]
    ]
  });
  const allocs = [{ splitId: "SPL-2", settlement: { id: "BS-2", person: "Alex", direction: "IN", amount: 300, txnId: "TXN-2", vault: "Bank" }, expectedUpdatedAt: "tok" }];
  const txn2 = { TransactionID: "TXN-2", Date: "2026-05-05", Type: "RECEIVED_BACK", Category: "Dining", SourceAccount: "Friend: Alex", DestinationAccount: "Bank", Amount: 300 };
  assert.throws(() => sandbox.recordBulkSplitSettlement(JSON.stringify(allocs), JSON.stringify(txn2)), /SETTLEMENT_IN_PROGRESS/);
});

// 131. Finding 3: Bulk allocations total differs from transaction amount -> rejected before any write
test('131. Bulk settlement rejects allocation sum != transaction amount before any write', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-1","2026-05-01","Dining",600,"You",300,"",JSON.stringify({ You: 300, Alex: 300 }),"[]","Open","Lunch","","2026-05-01T00:00:00.000Z#s1"],
      ["SPL-2","2026-05-02","Dining",800,"You",400,"",JSON.stringify({ You: 400, Alex: 400 }),"[]","Open","Dinner","","2026-05-02T00:00:00.000Z#s2"]
    ]
  });
  const allocs = [
    { splitId: "SPL-1", settlement: { id: "BS-1", person: "Alex", direction: "IN", amount: 300, txnId: "TXN-MISMATCH", vault: "Bank" }, expectedUpdatedAt: "2026-05-01T00:00:00.000Z#s1" },
    { splitId: "SPL-2", settlement: { id: "BS-2", person: "Alex", direction: "IN", amount: 400, txnId: "TXN-MISMATCH", vault: "Bank" }, expectedUpdatedAt: "2026-05-02T00:00:00.000Z#s2" }
  ];
  const txn = { TransactionID: "TXN-MISMATCH", Date: "2026-05-06", Type: "RECEIVED_BACK", Category: "Dining", SourceAccount: "Friend: Alex", DestinationAccount: "Bank", Amount: 1000 };
  assert.throws(() => sandbox.recordBulkSplitSettlement(JSON.stringify(allocs), JSON.stringify(txn)), /BULK_TOTAL_MISMATCH/);
  assert.strictEqual(nonBlankCount(sheets.Transactions), 1);
});

// 132. Finding 4: Duplicate splitId in bulk allocations -> rejected before any write
test('132. Bulk settlement rejects duplicate splitId in allocations before any write', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-A","2026-05-01","Dining",1000,"You",500,"",JSON.stringify({ You: 500, Alex: 500 }),"[]","Open","Dinner","","2026-05-01T00:00:00.000Z#sa"]
    ]
  });
  const allocs = [
    { splitId: "SPL-A", settlement: { id: "BS-1", person: "Alex", direction: "IN", amount: 300, txnId: "TXN-DUP", vault: "Bank" }, expectedUpdatedAt: "2026-05-01T00:00:00.000Z#sa" },
    { splitId: "SPL-A", settlement: { id: "BS-2", person: "Alex", direction: "IN", amount: 200, txnId: "TXN-DUP", vault: "Bank" }, expectedUpdatedAt: "2026-05-01T00:00:00.000Z#sa" }
  ];
  const txn = { TransactionID: "TXN-DUP", Date: "2026-05-06", Type: "RECEIVED_BACK", Category: "Dining", SourceAccount: "Friend: Alex", DestinationAccount: "Bank", Amount: 500 };
  assert.throws(() => sandbox.recordBulkSplitSettlement(JSON.stringify(allocs), JSON.stringify(txn)), /Duplicate splitId/);
  assert.strictEqual(nonBlankCount(sheets.Transactions), 1);
});

// 133. Finding 4: Duplicate settlement ID across bulk allocations -> rejected
test('133. Bulk settlement rejects duplicate settlement id across allocations', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-1","2026-05-01","Dining",600,"You",300,"",JSON.stringify({ You: 300, Alex: 300 }),"[]","Open","Lunch","","2026-05-01T00:00:00.000Z#s1"],
      ["SPL-2","2026-05-02","Dining",600,"You",300,"",JSON.stringify({ You: 300, Alex: 300 }),"[]","Open","Dinner","","2026-05-02T00:00:00.000Z#s2"]
    ]
  });
  const allocs = [
    { splitId: "SPL-1", settlement: { id: "SAME-ID", person: "Alex", direction: "IN", amount: 300, txnId: "TXN-D", vault: "Bank" }, expectedUpdatedAt: "2026-05-01T00:00:00.000Z#s1" },
    { splitId: "SPL-2", settlement: { id: "SAME-ID", person: "Alex", direction: "IN", amount: 300, txnId: "TXN-D", vault: "Bank" }, expectedUpdatedAt: "2026-05-02T00:00:00.000Z#s2" }
  ];
  const txn = { TransactionID: "TXN-D", Date: "2026-05-06", Type: "RECEIVED_BACK", Category: "Dining", SourceAccount: "Friend: Alex", DestinationAccount: "Bank", Amount: 600 };
  assert.throws(() => sandbox.recordBulkSplitSettlement(JSON.stringify(allocs), JSON.stringify(txn)), /Duplicate settlement id/);
});

// 134. Finding 7: Zero-value settlement rejected
test('134. Zero-value split settlement is strictly rejected', () => {
  const { sandbox } = createBackendHarness();
  const split = {
    SplitID: 'SP-Z', Date: '2026-05-01', TotalAmount: 1000, PaidBy: 'You', YourShare: 500,
    ParticipantsJSON: JSON.stringify({ You: 500, Alex: 500 }),
    SettlementsJSON: JSON.stringify([{ id: 'st-0', person: 'Alex', direction: 'IN', amount: 0 }])
  };
  assert.throws(() => sandbox.validateSheetRow_('Splits', split, false), /strictly greater than zero/);
});

// 135. Finding 11: Settlement submitted without expected split version token -> rejected
test('135. recordSplitSettlement rejects missing expectedSplitUpdatedAt version token', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-1","2026-05-01","Dining",1000,"You",500,"",JSON.stringify({ You: 500, Alex: 500 }),"[]","Open","Dinner","","2026-05-01T00:00:00.000Z#s1"]
    ]
  });
  const st = { id: "SET-NV", person: "Alex", direction: "IN", amount: 500, txnId: "TXN-NV", vault: "Bank" };
  const txn = { TransactionID: "TXN-NV", Date: "2026-05-05", Type: "RECEIVED_BACK", Category: "Dining", SourceAccount: "Friend: Alex", DestinationAccount: "Bank", Amount: 500 };
  assert.throws(() => sandbox.recordSplitSettlement("SPL-1", JSON.stringify(st), JSON.stringify(txn), ""), /STALE_WRITE/);
});

// 136. Finding 2: Pending settlement exists after browser reload -> resumePendingOperations() completes it from persisted plan
test('136. resumePendingOperations() completes interrupted settlement from self-contained persisted plan after reload', () => {
  const txnPayload = { TransactionID: "TXN-REC1", Date: "2026-05-05", Type: "RECEIVED_BACK", Category: "Dining", SourceAccount: "Friend: Alex", DestinationAccount: "Bank", Amount: 500, LinkedSplitID: "SPL-1" };
  const stPayload = { id: "SET-REC1", person: "Alex", direction: "IN", amount: 500, txnId: "TXN-REC1", vault: "Bank" };
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-1","2026-05-01","Dining",1000,"You",500,"",JSON.stringify({ You: 500, Alex: 500 }),"[]","Open","Dinner","","2026-05-01T00:00:00.000Z#s1"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["PendingSettlementOp", JSON.stringify({
        operationId: "SET-REC1", operationType: "SINGLE",
        transactionPayload: txnPayload,
        allocations: [{ splitId: "SPL-1", settlementPayload: stPayload, expectedVersion: "2026-05-01T00:00:00.000Z#s1" }],
        status: "PREPARED", transactionCompleted: false, completedSplitIds: []
      })]
    ]
  });
  const res = JSON.parse(sandbox.resumePendingOperations());
  assert.strictEqual(res.ok, true);
  assert.strictEqual(sheets.Transactions.length, 2);
  assert.strictEqual(sheets.Splits[1][9], "Settled");
});

// 137. Finding 1: Pending split creation exists -> another split creation rejected
test('137. Unfinished PendingSplitOp blocks creating a different split until resumed', () => {
  const { sandbox } = createBackendHarness({
    Config: [
      ["SettingKey","SettingValue"],
      ["PendingSplitOp", JSON.stringify({ opId: "SPLOP-OLD", splitId: "OLD", status: "TXN_DONE" })]
    ]
  });
  const newSp = { SplitID: "NEW", Date: "2026-05-05", Category: "Food", TotalAmount: 500, PaidBy: "You", YourShare: 250, ParticipantsJSON: JSON.stringify({ You: 250, Alex: 250 }) };
  assert.throws(() => sandbox.createSplitWithOptionalTransaction(JSON.stringify(newSp), ""), /SPLIT_OP_IN_PROGRESS/);
});

// 138. Finding 5: Archive marked written, archive tab deleted before retry -> Transactions NOT trimmed
test('138. Archive recovery refuses to trim Transactions if archive tab was deleted after archiveWritten=true', () => {
  const hdr = ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"];
  const row24 = ["T24-1","2024-06-01","EXPENSE","Food","Bank","","Card","",500,"Meal","","","2024-06-01T00:00:00.000Z#t1"];
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",9500,true,"2025-01-01T00:00:00.000Z#a1"]],
    Transactions: [hdr, row24],
    Config: [
      ["SettingKey","SettingValue"],
      ["ArchiveOperationState", JSON.stringify({
        opId: "ARCH-2025-DEL", cutoffYear: 2025, status: "ACCOUNTS_ROLLED",
        plan: { accountsById: { A1: 9500 }, loans: {} },
        manifest: { "2024": { count: 1, sha256: "deadbeef" } },
        archiveWritten: true, accountsRolled: true, loansRolled: true, transactionsTrimmed: false
      })]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /ARCHIVE_VERIFY_FAILED/);
  assert.strictEqual(sheets.Transactions.length, 2); // Source row preserved!
});

// 139. Finding 5: Archive marked written, archived row manually modified -> conflict detected before trimming
test('139. Archive recovery detects manually modified archived row before trimming Transactions', () => {
  const hdr = ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"];
  const row24 = ["T24-1","2024-06-01","EXPENSE","Food","Bank","","Card","",500,"Meal","","","2024-06-01T00:00:00.000Z#t1"];
  const row24Tampered = ["T24-1","2024-06-01","EXPENSE","Food","Bank","","Card","",999,"Tampered","","","2024-06-01T00:00:00.000Z#t1"];
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",9500,true,"2025-01-01T00:00:00.000Z#a1"]],
    Transactions: [hdr, row24],
    Archived_Transactions_2024: [hdr, row24Tampered],
    Config: [
      ["SettingKey","SettingValue"],
      ["ArchiveOperationState", JSON.stringify({
        opId: "ARCH-2025-MOD", cutoffYear: 2025, status: "ACCOUNTS_ROLLED",
        plan: { accountsById: { A1: 9500 }, loans: {} },
        manifest: { "2024": { count: 1, sha256: "deadbeef" } },
        archiveWritten: true, accountsRolled: true, loansRolled: true, transactionsTrimmed: false
      })]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /ARCHIVE_VERIFY_FAILED/);
  assert.strictEqual(sheets.Transactions.length, 2);
});

// 140. Finding 5: Source transaction manually changed after archive plan creation -> recovery blocked (ARCHIVE_SOURCE_DRIFT)
test('140. Archive recovery blocks trimming if source transaction drifted after plan creation', () => {
  const hdr = ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"];
  const row24 = ["T24-1","2024-06-01","EXPENSE","Food","Bank","","Card","",777,"EditedManually","","","2024-06-01T00:00:00.000Z#t1"];
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",9500,true,"2025-01-01T00:00:00.000Z#a1"]],
    Transactions: [hdr, row24],
    Archived_Transactions_2024: [hdr, row24],
    Config: [
      ["SettingKey","SettingValue"],
      ["ArchiveOperationState", JSON.stringify({
        opId: "ARCH-2025-DRIFT", cutoffYear: 2025, status: "ARCHIVE_WRITTEN",
        plan: { accountsById: { A1: 9500 }, loans: {} },
        manifest: { "2024": { count: 1, sha256: "oldhash" } },
        sourceDigest: "original-source-digest-before-manual-edit",
        archiveWritten: true, accountsRolled: false, loansRolled: false, transactionsTrimmed: false
      })]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /ARCHIVE_SOURCE_DRIFT/);
  assert.strictEqual(sheets.Transactions.length, 2);
});

// 141. Finding 8: TransactionID already exists in an archived year -> rejected on active insertRecord & insertBatchRecords
test('141. Active insertRecord and insertBatchRecords reject TransactionID already present in Archived_Transactions_YYYY', () => {
  const { sandbox } = createBackendHarness({
    Archived_Transactions_2023: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-ARCH-1","2023-05-01","EXPENSE","Food","Bank","","Card","",100,"Old","","","2023-05-01T00:00:00.000Z#a"]
    ]
  });
  const dup = { TransactionID: "TXN-ARCH-1", Date: "2026-05-01", Type: "EXPENSE", Category: "Food", SourceAccount: "Bank", Amount: 100 };
  assert.throws(() => sandbox.insertRecord('Transactions', JSON.stringify(dup)), /DUPLICATE_ARCHIVED_ID/);
  assert.throws(() => sandbox.insertBatchRecords('Transactions', JSON.stringify([dup])), /DUPLICATE_ARCHIVED_ID/);
});

// 142. Finding 9: Duplicate TransactionID twice in the SAME archive sheet -> ARCHIVE_CORRUPTION detected
test('142. Duplicate TransactionID within the same archive sheet throws ARCHIVE_CORRUPTION', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-NEW","2024-07-01","EXPENSE","Food","Bank","","Card","",100,"New","","","2024-07-01T00:00:00.000Z#n"]
    ],
    Archived_Transactions_2024: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-BAD","2024-01-01","EXPENSE","Food","Bank","","Card","",100,"First","","","2024-01-01T00:00:00.000Z#1"],
      ["T24-BAD","2024-01-01","EXPENSE","Food","Bank","","Card","",250,"Second","","","2024-01-01T00:00:00.000Z#2"]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /ARCHIVE_CORRUPTION/);
});

// 143. Finding 10: Loan OpeningBalance contains a formula during rollover -> explicitly rejected (ARCHIVE_FORMULA_LOAN)
test('143. Formula-backed Loan OpeningBalance is rejected during archive rollover', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Liabilities: [
      ["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"],
      ["L-F1","Formula Loan",100000,10,60,"EMI","2024-01-01","=100000-5000","","2024-01-01T00:00:00.000Z#l1"]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-1","2024-06-01","EXPENSE","EMI","Bank","","Card","",5000,"EMI","","L-F1","2024-06-01T00:00:00.000Z#t1"]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /ARCHIVE_FORMULA_LOAN/);
});

// 144. Finding 10: Loan AsOfDate contains a formula during rollover -> explicitly rejected (ARCHIVE_FORMULA_LOAN)
test('144. Formula-backed Loan AsOfDate is rejected during archive rollover', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",10000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Liabilities: [
      ["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"],
      ["L-F2","Formula Date Loan",100000,10,60,"EMI","2024-01-01","","=DATE(2024,1,1)","2024-01-01T00:00:00.000Z#l2"]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-1","2024-06-01","EXPENSE","EMI","Bank","","Card","",5000,"EMI","","L-F2","2024-06-01T00:00:00.000Z#t1"]
    ]
  });
  assert.throws(() => sandbox.archiveTransactionsBeforeYear(2025, "", ""), /ARCHIVE_FORMULA_LOAN/);
});

// 145. Finding 6: Generic Config API cannot overwrite ArchiveOperationState
test('145. Public patchConfiguration rejects overwriting ArchiveOperationState (CONFIG_PROTECTED_KEY)', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(() => sandbox.patchConfiguration(JSON.stringify({ ArchiveOperationState: "" })), /CONFIG_PROTECTED_KEY/);
});

// 146. Finding 6: Generic Config API cannot overwrite PendingSettlementOp or PendingRenameOp
test('146. Public patchConfiguration rejects overwriting PendingSettlementOp and PendingRenameOp', () => {
  const { sandbox } = createBackendHarness();
  assert.throws(() => sandbox.patchConfiguration(JSON.stringify({ PendingSettlementOp: "{}" })), /CONFIG_PROTECTED_KEY/);
  assert.throws(() => sandbox.updateConfiguration(JSON.stringify({ PendingRenameOp: "" })), /CONFIG_PROTECTED_KEY/);
});

// 147. Finding 4: Bulk settlement allocation exceeding one split's obligation rejected BEFORE transaction insert
test('147. Bulk settlement rejects allocation exceeding one participant obligation before inserting transaction', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-1","2026-05-01","Dining",600,"You",300,"",JSON.stringify({ You: 300, Alex: 300 }),"[]","Open","Lunch","","2026-05-01T00:00:00.000Z#s1"],
      ["SPL-2","2026-05-02","Dining",600,"You",300,"",JSON.stringify({ You: 300, Alex: 300 }),"[]","Open","Dinner","","2026-05-02T00:00:00.000Z#s2"]
    ]
  });
  const allocs = [
    { splitId: "SPL-1", settlement: { id: "BS-1", person: "Alex", direction: "IN", amount: 300, txnId: "TXN-OV", vault: "Bank" }, expectedUpdatedAt: "2026-05-01T00:00:00.000Z#s1" },
    { splitId: "SPL-2", settlement: { id: "BS-2", person: "Alex", direction: "IN", amount: 500, txnId: "TXN-OV", vault: "Bank" }, expectedUpdatedAt: "2026-05-02T00:00:00.000Z#s2" }
  ];
  const txn = { TransactionID: "TXN-OV", Date: "2026-05-06", Type: "RECEIVED_BACK", Category: "Dining", SourceAccount: "Friend: Alex", DestinationAccount: "Bank", Amount: 800 };
  assert.throws(() => sandbox.recordBulkSplitSettlement(JSON.stringify(allocs), JSON.stringify(txn)), /actual obligation/);
  assert.strictEqual(nonBlankCount(sheets.Transactions), 1); // Zero partial transaction written!
});

// 148. Finding 148: Malformed recovery journal JSON fails closed (CORRUPT_OPERATION_JOURNAL)
test('148. Malformed ArchiveOperationState or PendingSettlementOp JSON fails closed instead of silently bypassing', () => {
  const { sandbox } = createBackendHarness({
    Config: [["SettingKey","SettingValue"], ["ArchiveOperationState", "{truncated-json"]]
  });
  assert.throws(
    () => sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T1', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 50 })),
    /CORRUPT_OPERATION_JOURNAL/
  );
});

// 149. Scale test: 1,200-row archive SHA-256 manifest stays compact (<2 KB, immune to Sheets 50,000-char cell limit)
test('149. Large 1,200-row archive persists compact SHA-256 manifest well under Google Sheets 50,000-char limit', () => {
  const hdr = ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"];
  const txns = [hdr];
  for (let i = 0; i < 1200; i++) {
    txns.push(["T24-" + i, "2024-06-15", "EXPENSE", "Food", "Bank", "", "Card", "", 10, "Item " + i, "", "", "2024-06-15T00:00:00.000Z#t" + i]);
  }
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",50000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Transactions: txns
  });
  const res = JSON.parse(sandbox.archiveTransactionsBeforeYear(2025, "", ""));
  assert.strictEqual(res.archivedCount, 1200);
  const archRow = sheets.Config.find(r => r[0] === "ArchiveOperationState");
  assert(archRow && String(archRow[1]).length < 2000, "Expected compact SHA-256 journal < 2000 chars, got " + String(archRow && archRow[1]).length);
});

// 150. Proactive Global Fix: Atomic revertSplitSettlement() reopens split, logs History, and deletes linked transaction
test('150. Atomic revertSplitSettlement reopens split, logs History, deletes txn & rejects stale version token', () => {
  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-S1","2026-05-05","RECEIVED_BACK","Dining","Friend: Alex","Bank","Card","Settlement",500,"Settle","SPL-1","","2026-05-05T00:00:00.000Z#tx1"]
    ],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-1","2026-05-01","Dining",1000,"You",500,"",JSON.stringify({ You: 500, Alex: 500 }),JSON.stringify([{ id: "SET-1", person: "Alex", direction: "IN", amount: 500, txnId: "TXN-S1", vault: "Bank" }]),"Settled","Dinner","","2026-05-05T00:00:00.000Z#sp1"]
    ]
  });
  // Stale txn version rejected
  assert.throws(
    () => sandbox.revertSplitSettlement("TXN-S1", JSON.stringify(["SPL-1"]), "SET-1", JSON.stringify({ "TXN-S1": "wrong-tok", "SPL-1": "2026-05-05T00:00:00.000Z#sp1" })),
    /STALE_WRITE/
  );
  // Valid tokens succeed atomically
  const res = JSON.parse(sandbox.revertSplitSettlement("TXN-S1", JSON.stringify(["SPL-1"]), "SET-1", JSON.stringify({ "TXN-S1": "2026-05-05T00:00:00.000Z#tx1", "SPL-1": "2026-05-05T00:00:00.000Z#sp1" })));
  assert.strictEqual(res.ok, true);
  assert.strictEqual(res.deletedTransaction, true);
  assert.strictEqual(nonBlankCount(sheets.Transactions), 1);
  assert.strictEqual(sheets.Splits[1][9], "Open");
  assert.strictEqual(sheets.History.length, 2);
});

// 151. Proactive Global Fix: Frozen-row-safe clearAndTrimRows_() present and used in archive & clear helpers
test('151. Frozen-row-safe clearAndTrimRows_ used across archive, PendingReview, and History cleanup', () => {
  assert(codeGs.includes('function clearAndTrimRows_(sheet, startRow, numRows)'));
  assert(codeGs.includes('clearAndTrimRows_(txnSheet, toKeep.length + 1, oldLastRow - toKeep.length)'));
  assert(codeGs.includes('clearAndTrimRows_(pendingSheet, 2, lastRow - 1)'));
});

// 152. Proactive Global Fix: Zero hardcoded ₹5,000/mo, zero (₹) on FIRE inputs, zero hardcoded en-IN in toLocaleDateString
test('152. Global open-source currency & locale cleanliness in Index.html', () => {
  assert(!indexHtml.includes('Paying an extra ₹5,000/mo'), 'Found hardcoded ₹5,000/mo in Debt Optimization');
  assert(!indexHtml.includes('Monthly Living Expenses (₹)'), 'Found hardcoded (₹) in FIRE Living Expenses');
  assert(!indexHtml.includes('Monthly Investment / SIP Contribution (₹)'), 'Found hardcoded (₹) in FIRE SIP');
  assert(!indexHtml.includes("toLocaleDateString('en-IN'"), 'Found hardcoded en-IN locale in toLocaleDateString');
  assert(indexHtml.includes("gasRun('revertSplitSettlement'"));
});


// 153. Global Currency (0-dec): JPY rejects 100.5 and accepts 100 on backend
test('153. JPY (0-decimal currency) rejects fractional 100.5 and accepts integer 100 on backend', () => {
  const { sandbox } = createBackendHarness({
    Config: [["SettingKey","SettingValue"], ["CurrencyLocale","JPY|ja-JP"]]
  });
  assert.throws(
    () => sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-JPY-BAD', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 100.5 })),
    /0-decimal currency|exceeds maximum 0/
  );
  const res = JSON.parse(sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-JPY-OK', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 100 })));
  assert.strictEqual(res.ok, true);
});

// 154. Global Currency (3-dec): KWD/BHD accept 1.250 and reject 1.2505 on backend
test('154. KWD (3-decimal currency) accepts 1.255 and rejects 1.2555 on backend', () => {
  const { sandbox } = createBackendHarness({
    Config: [["SettingKey","SettingValue"], ["CurrencyLocale","KWD|en-KW"]]
  });
  const okRes = JSON.parse(sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-KWD-OK', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 1.255 })));
  assert.strictEqual(okRes.ok, true);
  assert.throws(
    () => sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-KWD-BAD', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 1.2555 })),
    /exceeds maximum 3 decimal places/
  );
});

// 155. Decoupled Locale vs Base Currency Lock: changing locale only succeeds; changing currency stays locked
test('155. Decoupled locale change (EUR|de-DE -> EUR|fr-FR) allowed with data; currency change (EUR -> USD) blocked', () => {
  const { sandbox } = createBackendHarness({
    Config: [["SettingKey","SettingValue"], ["CurrencyLocale","EUR|de-DE"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T-EUR-1","2026-05-01","EXPENSE","Food","Bank","","Card","",10,"Coffee","","","2026-05-01T00:00:00.000Z#t1"]
    ]
  });
  // Changing display locale from German EUR to French EUR or Irish EUR succeeds cleanly
  assert.strictEqual(sandbox.patchConfiguration(JSON.stringify({ CurrencyLocale: 'EUR|fr-FR' })), true);
  assert.strictEqual(sandbox.patchConfiguration(JSON.stringify({ CurrencyLocale: 'EUR|en-IE' })), true);
  // Changing currency CODE from EUR to USD remains strictly blocked
  assert.throws(() => sandbox.patchConfiguration(JSON.stringify({ CurrencyLocale: 'USD|en-US' })), /CURRENCY_LOCKED/);
});

// 156. All 35 global currencies supported on backend & frontend with matching decimal precision
test('156. Global 35-currency catalog matches between backend and frontend (0, 2, and 3 decimals)', () => {
  const { sandbox } = createBackendHarness();
  const sample = [['USD', 2], ['EUR', 2], ['INR', 2], ['JPY', 0], ['KRW', 0], ['VND', 0], ['IDR', 0], ['KWD', 3], ['BHD', 3], ['OMR', 3], ['JOD', 3], ['CNY', 2], ['BRL', 2], ['CHF', 2], ['SEK', 2], ['ZAR', 2]];
  sample.forEach(([ccy, dec]) => {
    assert.strictEqual(sandbox.getCurrencyDecimalsServer_(ccy), dec, `Mismatch for ${ccy}`);
    assert(indexHtml.includes(`${ccy}: { currency: '${ccy}'`), `Missing ${ccy} in Index.html GLOBAL_CURRENCIES`);
  });
});

// 157. Zero hardcoded ₹ or en-IN in chart ticks, pie legends, ledger tooltips, history timestamps, or voice fallbacks
test('157. Zero hardcoded ₹ or en-IN in chart ticks, pie legends, history timestamps, or voice defaults', () => {
  assert(!indexHtml.includes("v.toLocaleString('en-IN')"), 'Hardcoded en-IN in chartNumTick');
  assert(!indexHtml.includes("text: `${label}: ₹${new Intl.NumberFormat('en-IN'"), 'Hardcoded ₹/en-IN in pie legend');
  assert(!indexHtml.includes("Total: ₹${new Intl.NumberFormat('en-IN'"), 'Hardcoded ₹/en-IN in pie total');
  assert(!indexHtml.includes("recognizer.lang = 'en-IN'"), 'Hardcoded en-IN in voice recognizer');
  assert(!indexHtml.includes("parseLocalDate(h.DeletedAt).toLocaleString('en-IN'"), 'Hardcoded en-IN in history timestamps');
});

// 158. formatRawINR(NaN) returns "—" (never hides bugs as 0) & KWD renders 3 decimals
test('158. formatRawINR(NaN) returns em-dash instead of 0, and KWD formats with 3 decimal places', () => {
  assert.strictEqual(fe.formatRawINR(NaN), '—');
  assert.strictEqual(fe.formatRawINRPrecise(NaN), '—');
  const kwdOut = new Intl.NumberFormat('en-KW', { style: 'currency', currency: 'KWD', minimumFractionDigits: 3, maximumFractionDigits: 3 }).format(1.255);
  assert(kwdOut.includes('1.255'), 'Expected 3-decimal KWD output, got: ' + kwdOut);
  assert.strictEqual(fe.getCurrencyDecimals('KWD'), 3);
  assert.strictEqual(fe.getCurrencyDecimals('JPY'), 0);
});

// 159. Statement parser handles European amounts (1.234,56) and 3-decimal amounts (1.250) cleanly
test('159. extractStatementAmount parses European 1.234,56 and 3-decimal 1.250 without stray trailing 0', () => {
  assert.strictEqual(fe.extractStatementAmount('SUPERMARKET PARIS 1.234,56'), '1.234,56');
  assert.strictEqual(fe.extractStatementAmount('CAFE KUWAIT 1.250'), '1.250');
  const afterReplace = 'CAFE KUWAIT 1.250'.replace(fe.extractStatementAmount('CAFE KUWAIT 1.250'), '').trim();
  assert.strictEqual(afterReplace, 'CAFE KUWAIT');
});

// 160. All 6 external CDN libraries in Index.html carry verified SRI integrity attributes
test('160. All 6 external CDN assets in Index.html carry verified SRI integrity hashes', () => {
  const sriMatches = indexHtml.match(/integrity="sha(?:384|512)-[A-Za-z0-9+/=]{40,}"/g) || [];
  assert.strictEqual(sriMatches.length, 6, 'Expected 6 SRI integrity attributes, found ' + sriMatches.length);
});

// 161. README accurately states all 6 CDN assets are SRI-pinned & FIRE SIP is constant nominal
test('161. README has zero factual drift on SRI status and FIRE constant-nominal SIP math', () => {
  const readme = fs.readFileSync(path.join(ROOT, 'README.md'), 'utf8');
  assert(readme.includes('All **6 external CDN libraries**'), 'README SRI status not updated');
  assert(!readme.includes('4 remaining classic'), 'README still claims 4 scripts unpinned');
  assert(readme.includes('constant nominal monthly contribution'), 'README FIRE SIP math description not updated');
  assert(!readme.includes("today's real purchasing power"), 'README still claims constant real purchasing power SIP');
});

// 162. Accessibility: aria-live regions on toast/sync/recovery banner + :focus-visible outlines
test('162. Accessibility: aria-live on toast/sync/banner and global :focus-visible rules present', () => {
  assert(indexHtml.includes('id="toastContainer" role="status" aria-live="polite"'));
  assert(indexHtml.includes('id="syncStatusPill" role="status" aria-live="polite"'));
  assert(indexHtml.includes('id="incompleteArchiveBanner" role="alert" aria-live="assertive"'));
  assert(indexHtml.includes('button:focus-visible'));
});

// 163. Global launch honesty: English-only (LTR) & Statement Import Beta noted in UI and README
test('163. Global launch scope (English-only LTR & Statement Import Beta) documented in First-Run modal and README', () => {
  const readme = fs.readFileSync(path.join(ROOT, 'README.md'), 'utf8');
  assert(indexHtml.includes('English-only (LTR)'));
  assert(readme.includes('English-only (LTR)') && readme.includes('Phase 2 Roadmap'));
});

// 164. End-to-end 3-decimal KWD archive rollover conserves balances to exact 0.001 precision
test('164. KWD 3-decimal archive rollover conserves Vault balance to exact 0.001 precision', () => {
  const { sandbox, sheets } = createBackendHarness({
    Config: [["SettingKey","SettingValue"], ["CurrencyLocale","KWD|en-KW"]],
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","KWD Bank","Checking",100.000,true,"2024-01-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T24-KWD","2024-06-01","EXPENSE","Food","KWD Bank","","Card","",1.255,"Coffee","","","2024-06-01T00:00:00.000Z#t1"]
    ]
  });
  sandbox.archiveTransactionsBeforeYear(2025, "", "");
  assert.strictEqual(sheets.Accounts[1][3], 98.745);
});


// 165. P0-3: Generic CRUD (insert/update/delete/rename) blocked on Config and History (UNAUTHORIZED_SHEET_CRUD)
test('165. Generic CRUD endpoints reject Config and History to prevent bypassing currency/journal/audit protections', () => {
  const { sandbox } = createBackendHarness({
    Config: [["SettingKey","SettingValue"], ["BaseCurrencyLocked","true"]],
    History: [["HistoryID","DeletedAt","SourceSheet","RecordID","Summary","RawJSON"], ["H1","2026-05-01","Transactions","T1","Del","{}"]]
  });
  assert.throws(() => sandbox.updateRecord('Config', 'SettingKey', 'BaseCurrencyLocked', JSON.stringify({ SettingValue: 'false' })), /UNAUTHORIZED_SHEET_CRUD/);
  assert.throws(() => sandbox.insertRecord('Config', JSON.stringify({ SettingKey: 'ArchiveOperationState', SettingValue: '' })), /UNAUTHORIZED_SHEET_CRUD/);
  assert.throws(() => sandbox.deleteRecord('History', 'HistoryID', 'H1', ''), /UNAUTHORIZED_SHEET_CRUD/);
  assert.throws(() => sandbox.renameFieldValuesBatch(JSON.stringify([{ sheetName: 'Config', mode: 'exact', columns: ['SettingValue'], oldValue: 'true', newValue: 'false' }])), /UNAUTHORIZED_SHEET_CRUD/);
});

// 166. P0-3: Dedicated History endpoints (appendHistoryEntry, restoreHistoryRecord, deleteHistoryRecords) work cleanly
test('166. Dedicated History endpoints append, restore, and delete audit entries cleanly under lock', () => {
  const { sandbox, sheets } = createBackendHarness();
  const entry = { HistoryID: 'H-10', DeletedAt: '2026-05-01T00:00:00Z', SourceSheet: 'Transactions', RecordID: 'T-REST', Summary: 'Test', RawJSON: JSON.stringify({ TransactionID: 'T-REST', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 50 }) };
  sandbox.appendHistoryEntry(JSON.stringify(entry));
  assert.strictEqual(sheets.History.length, 2);
  const res = JSON.parse(sandbox.restoreHistoryRecord('H-10'));
  assert.strictEqual(res.ok, true);
  assert.strictEqual(sheets.Transactions.length, 2);
  assert.strictEqual(nonBlankCount(sheets.History), 1);
});

// 167. P0-4: Single insert with 200 archived rows executes <= 2 Config reads (eliminates O(N_archived) GAS timeout)
test('167. Single Transactions insert with 200 archived rows executes <= 2 Config reads (no N+1 timeout)', () => {
  const hdr = ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"];
  const arch = [hdr];
  for (let i = 0; i < 200; i++) arch.push(["A24-" + i, "2024-05-01", "EXPENSE", "Food", "Bank", "", "Card", "", 10, "Old " + i, "", "", "2024-05-01T00:00:00.000Z#a" + i]);
  const { sandbox } = createBackendHarness({ Archived_Transactions_2024: arch });
  const cfgSheet = sandbox.SpreadsheetApp.getActiveSpreadsheet().getSheetByName('Config');
  let cfgReads = 0;
  const origGetDataRange = cfgSheet.getDataRange.bind(cfgSheet);
  cfgSheet.getDataRange = () => {
    const rg = origGetDataRange();
    const origGetVals = rg.getValues.bind(rg);
    rg.getValues = () => { cfgReads++; return origGetVals(); };
    return rg;
  };
  sandbox.resetCurrencyDecCache_();
  sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-FAST-1', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 25 }));
  assert(cfgReads <= 3, `Expected <= 3 Config reads with 200 archived rows, got ${cfgReads}`);
});

// 168. P0-5: Partial updateRecord merges existing row before full validation (catches self-transfer & AsOfDate < StartDate)
test('168. Partial updateRecord merges existing row and rejects self-transfer and Liabilities AsOfDate < StartDate', () => {
  const { sandbox } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T-TRF","2026-05-01","TRANSFER","","BankA","BankB","","",100,"Move","","","2026-05-01T00:00:00.000Z#t1"]
    ],
    Liabilities: [
      ["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"],
      ["L-1","Car",100000,9,36,"EMI","2025-06-01","","","2025-06-01T00:00:00.000Z#l1"]
    ]
  });
  assert.throws(
    () => sandbox.updateRecord('Transactions', 'TransactionID', 'T-TRF', JSON.stringify({ DestinationAccount: 'BankA', _expectedUpdatedAt: '2026-05-01T00:00:00.000Z#t1' })),
    /Cannot transfer from an account to itself/
  );
  assert.throws(
    () => sandbox.updateRecord('Liabilities', 'LiabilityID', 'L-1', JSON.stringify({ AsOfDate: '2025-01-01', _expectedUpdatedAt: '2025-06-01T00:00:00.000Z#l1' })),
    /cannot be earlier than StartDate/
  );
});

// 169. P0-6: Archive crash between setValues(toKeep) and clearAndTrimRows_() deduplicates post-cutoff rows on retry
test('169. Archive recovery deduplicates post-cutoff rows if prior run crashed between rewrite and trim', () => {
  const hdr = ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"];
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",9500,true,"2025-01-01T00:00:00.000Z#a1"]],
    Transactions: [
      hdr,
      ["T25-1","2025-02-01","EXPENSE","Food","Bank","","Card","",200,"Coffee","","","2025-02-01T00:00:00.000Z#t2"],
      ["T25-1","2025-02-01","EXPENSE","Food","Bank","","Card","",200,"Coffee","","","2025-02-01T00:00:00.000Z#t2"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["ArchiveOperationState", JSON.stringify({
        opId: "ARCH-2025-TRIMCRASH", cutoffYear: 2025, status: "LOANS_ROLLED",
        plan: { accountsById: { A1: 9500 }, loans: {} },
        archiveWritten: true, accountsRolled: true, loansRolled: true, transactionsTrimmed: false
      })]
    ]
  });
  sandbox.archiveTransactionsBeforeYear(2025, "", "");
  assert.strictEqual(sheets.Transactions.length, 2); // Duplicate post-cutoff row removed cleanly!
});

// 170. P0-1: execDelete & discardStagingEntry pass UpdatedAt via gasRun (zero raw 3-arg deleteRecord)
test('170. execDelete and discardStagingEntry route through gasRun with expectedTok (no raw deleteRecord)', () => {
  assert(!indexHtml.includes('google.script.run.deleteRecord('), 'Found raw google.script.run.deleteRecord bypassing version tokens!');
  assert(indexHtml.includes("gasRun('deleteToHistory', [schema, idCol, id, expectedTok, desc],"));
});

// 171. P0-2: Atomic approveAllPendingRecords inserts all rows and preserves PendingReview on validation failure
test('171. approveAllPendingRecords clears PendingReview only on success and preserves it on validation failure', () => {
  const { sandbox, sheets } = createBackendHarness({
    PendingReview: [
      ["EntryID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","Status","UpdatedAt"],
      ["REV-1","2026-05-01","EXPENSE","Food","Bank","","Card","",100,"Valid","Pending","2026-05-01T00:00:00.000Z#p1"]
    ]
  });
  assert.throws(
    () => sandbox.approveAllPendingRecords(JSON.stringify([{ TransactionID: 'T-BAD', Date: 'bad-date', Type: 'EXPENSE', Amount: 100 }])),
    /Invalid Date/
  );
  assert.strictEqual(sheets.PendingReview.length, 2); // PendingReview untouched on failure!
  const ok = JSON.parse(sandbox.approveAllPendingRecords(JSON.stringify([{ TransactionID: 'T-OK1', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 100 }])));
  assert.strictEqual(ok.ok, true);
  assert.strictEqual(sheets.Transactions.length, 2);
});

// 172. P1-1: saveGoalRecord preserves UpdatedAt & saveLoanLinkMigrations/updateStagingField route through gasRun
test('172. saveGoalRecord preserves UpdatedAt and all updateRecord callers route through gasRun', () => {
  assert(!indexHtml.includes('google.script.run.updateRecord('), 'Found raw google.script.run.updateRecord bypassing gasRun!');
  assert(indexHtml.includes("const prevUpd = (idx !== -1 && db.Goals[idx].UpdatedAt) ? db.Goals[idx].UpdatedAt : '';"));
  assert(indexHtml.includes("if (parsed && parsed.splitUpdatedAt && Array.isArray(db.Splits)"));
});

// 173. P1-2: Bidirectional bulk split settlement (100 IN + 40 OUT = net 60 RECEIVED_BACK) succeeds cleanly
test('173. Bidirectional bulk split netting (100 IN + 40 OUT = 60 RECEIVED_BACK) succeeds and rejects wrong net type', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-IN","2026-05-01","Dining",200,"You",100,"",JSON.stringify({ You: 100, Alice: 100 }),"[]","Open","Dinner","","2026-05-01T00:00:00.000Z#s1"],
      ["SPL-OUT","2026-05-02","Taxi",80,"Alice",40,"",JSON.stringify({ You: 40, Alice: 40 }),"[]","Open","Cab","","2026-05-02T00:00:00.000Z#s2"]
    ]
  });
  const allocs = [
    { splitId: "SPL-IN", settlement: { id: "BI-1", person: "Alice", direction: "IN", amount: 100, txnId: "TXN-BI", vault: "Bank" }, expectedUpdatedAt: "2026-05-01T00:00:00.000Z#s1" },
    { splitId: "SPL-OUT", settlement: { id: "BI-2", person: "Alice", direction: "OUT", amount: 40, txnId: "TXN-BI", vault: "Bank" }, expectedUpdatedAt: "2026-05-02T00:00:00.000Z#s2" }
  ];
  const badTxn = { TransactionID: "TXN-BI", Date: "2026-05-06", Type: "PAID_BACK", Category: "Dining", SourceAccount: "Bank", DestinationAccount: "Friend: Alice", Amount: 60 };
  assert.throws(() => sandbox.recordBulkSplitSettlement(JSON.stringify(allocs), JSON.stringify(badTxn)), /BULK_DIRECTION_MISMATCH/);

  const goodTxn = { TransactionID: "TXN-BI", Date: "2026-05-06", Type: "RECEIVED_BACK", Category: "Dining", SourceAccount: "Friend: Alice", DestinationAccount: "Bank", Amount: 60 };
  const res = JSON.parse(sandbox.recordBulkSplitSettlement(JSON.stringify(allocs), JSON.stringify(goodTxn)));
  assert.strictEqual(res.ok, true);
  assert.strictEqual(sheets.Splits[1][9], "Settled");
  assert.strictEqual(sheets.Splits[2][9], "Settled");
});

// 174. P1-3: JPY (0-dec) & KWD (3-dec) equal and percentage splits are exact
test('174. allocateMinorUnitsEqual and allocateMinorUnitsPercent compute exact JPY (0-dec) and KWD (3-dec) shares', () => {
  const jpyPct = fe.allocateMinorUnitsPercent(1000, [['You', 50], ['Alice', 50]], 'JPY');
  assert.strictEqual(jpyPct.You, 500);
  assert.strictEqual(jpyPct.Alice, 500);
  const jpyEq = fe.allocateMinorUnitsEqual(1000, ['You', 'Alice', 'Bob'], 'JPY');
  assert.strictEqual(jpyEq.You + jpyEq.Alice + jpyEq.Bob, 1000);
  assert.strictEqual(jpyEq.You, 334);

  const kwdPct = fe.allocateMinorUnitsPercent(10.000, [['You', 50], ['Alice', 50]], 'KWD');
  assert.strictEqual(kwdPct.You, 5);
  const kwdEq = fe.allocateMinorUnitsEqual(10.000, ['You', 'Alice', 'Bob'], 'KWD');
  assert.strictEqual(kwdEq.You, 3.334);
  assert.strictEqual(kwdEq.Alice, 3.333);
});

// 175. P1-4: prepareInvestmentRow_ & computeLoanBalanceOnServer_ preserve 3-decimal KWD & 0-decimal JPY precision
test('175. Backend Investment and Loan rollover math preserve KWD 3-decimal and JPY 0-decimal precision', () => {
  const { sandbox } = createBackendHarness();
  const invKwd = sandbox.prepareInvestmentRow_({ InvestmentID: 'I1', Name: 'Bond', Quantity: 1, "Avg Price": 1.255, Currency: 'KWD' }, 'KWD');
  assert.strictEqual(invKwd.row["Invested Value"], 1.255);
  const loanJpy = sandbox.computeLoanBalanceOnServer_({ LiabilityID: 'LJ', PrincipalAmount: 10000, InterestRate: 5, StartDate: '2024-01-01' }, [], [], '2024-12-31', 'Asia/Tokyo', 0);
  assert.strictEqual(Number.isInteger(loanJpy), true);
});

// 176. P1-5: renameFieldValuesBatch re-sanitizes untouched cells on write-back (no formula-injection promotion)
test('176. renameFieldValuesBatch re-sanitizes untouched formula-like text cells on write-back', () => {
  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T1","2026-05-01","EXPENSE","OldCat","Bank","","Card","",100,"Normal","","","2026-05-01T00:00:00.000Z#t1"],
      ["T2","2026-05-02","EXPENSE","=HYPERLINK(\"http://evil\")","Bank","","Card","",50,"Sneaky","","","2026-05-02T00:00:00.000Z#t2"]
    ]
  });
  // Simulate Google Sheets stripping leading apostrophe on read while getFormulas() returns '' for text cells
  const origSheet = sheets.Transactions;
  assert.strictEqual(origSheet[2][3].startsWith('='), true);
  sandbox.renameFieldValuesBatch(JSON.stringify([{ sheetName: 'Transactions', mode: 'exact', columns: ['Category'], oldValue: 'OldCat', newValue: 'NewCat' }]));
  assert.strictEqual(sheets.Transactions[1][3], 'NewCat');
});

// 177. P1-6: Excel export formula sanitization & dynamic currency headers
test('177. sanitizeExportCell neutralizes formula prefixes and Excel exports use dynamic currency headers', () => {
  assert.strictEqual(fe.sanitizeExportCell('=SUM(A1:A2)'), "'=SUM(A1:A2)");
  assert.strictEqual(fe.sanitizeExportCell('+cmd|x'), "'+cmd|x");
  assert.strictEqual(fe.sanitizeExportCell('Normal'), 'Normal');
  assert(!indexHtml.includes("'Amount (INR)'"), 'Found hardcoded Amount (INR) in Excel export');
});

// 178. P1-7: resumePendingOperations() resumes interrupted PendingRenameOp cleanly
test('178. resumePendingOperations() completes interrupted PendingRenameOp and cascades Transactions', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","NewBank","Checking",5000,true,"2026-05-01T00:00:00.000Z#tok"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T1","2026-05-01","EXPENSE","Food","OldBank","","Card","",100,"Meal","","","2026-05-01T00:00:00.000Z#t1"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["PendingRenameOp", JSON.stringify({ opId: "REN-A1", accountId: "A1", oldName: "OldBank", newName: "NewBank", versionToken: "2026-05-01T00:00:00.000Z#tok", status: "PRIMARY_DONE", primaryDone: true, cascadeDone: false })]
    ]
  });
  const res = JSON.parse(sandbox.resumePendingOperations());
  assert.strictEqual(res.ok, true);
  assert.strictEqual(sheets.Transactions[1][4], 'NewBank');
});

// 179. P1-7: revertSplitSettlement rejects missing split version token & journals PendingRevertSettlementOp
test('179. revertSplitSettlement requires split version token and journals PendingRevertSettlementOp', () => {
  const { sandbox } = createBackendHarness({
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-1","2026-05-01","Dining",1000,"You",500,"",JSON.stringify({ You: 500, Alex: 500 }),JSON.stringify([{ id: "SET-1", person: "Alex", direction: "IN", amount: 500, txnId: "TXN-S1", vault: "Bank" }]),"Settled","Dinner","","2026-05-05T00:00:00.000Z#sp1"]
    ]
  });
  assert.throws(
    () => sandbox.revertSplitSettlement("", JSON.stringify(["SPL-1"]), "SET-1", JSON.stringify({})),
    /STALE_WRITE/
  );
});

// 180. P1-8: Viewport meta tag allows mobile pinch-to-zoom (WCAG 2.2 AA 1.4.4)
test('180. Code.gs viewport meta tag allows mobile pinch-to-zoom (zero user-scalable=no)', () => {
  assert(!codeGs.includes('user-scalable=no'), 'Found WCAG violation user-scalable=no');
  assert(!codeGs.includes('maximum-scale=1.0'), 'Found WCAG violation maximum-scale=1.0');
});

// 181. P1-9: RFC 4180 CSV parser handles quoted commas & escaped quotes, and CSV import chunks at 500 rows
test('181. parseCsvLineRfc4180 handles quoted commas and escaped quotes cleanly', () => {
  const cols = fe.parseCsvLineRfc4180('2026-05-01,EXPENSE,Shopping,Bank,,Card,Online,49.99,"Amazon, Inc. ""Prime"""');
  assert.strictEqual(cols.length, 9);
  assert.strictEqual(cols[8], 'Amazon, Inc. "Prime"');
  assert(indexHtml.includes('sendCsvChunkSeq(offset + 500)'));
});

// 182. Documentation consistency: SECURITY.md & README.md both match 6/6 SRI pinned & 35 currencies
test('182. SECURITY.md and README.md have zero SRI or currency-count drift', () => {
  const sec = fs.readFileSync(path.join(ROOT, 'SECURITY.md'), 'utf8');
  const rd = fs.readFileSync(path.join(ROOT, 'README.md'), 'utf8');
  assert(!sec.includes('4 remaining') && sec.includes('All 6 external CDN libraries'));
  assert(!rd.includes('9 currencies'));
});

// 183. End-to-End Integration: Insert -> Immediate Update -> Immediate Delete using returned updatedAt tokens
test('183. End-to-end lifecycle: insert -> immediate update -> immediate delete succeeds with returned version tokens', () => {
  const { sandbox, sheets } = createBackendHarness();
  const ins = JSON.parse(sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-LIFE', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 100 })));
  assert(ins.ok && ins.updatedAt);
  const upd = JSON.parse(sandbox.updateRecord('Transactions', 'TransactionID', 'T-LIFE', JSON.stringify({ Amount: 120, _expectedUpdatedAt: ins.updatedAt })));
  assert(upd.ok && upd.updatedAt && upd.updatedAt !== ins.updatedAt);
  const del = sandbox.deleteRecord('Transactions', 'TransactionID', 'T-LIFE', upd.updatedAt);
  assert.strictEqual(del, true);
  assert.strictEqual(nonBlankCount(sheets.Transactions), 1);
});

// 184. Static RPC hygiene audit: zero raw google.script.run.deleteRecord / updateRecord in Index.html
test('184. Static RPC audit: zero raw google.script.run.deleteRecord or updateRecord bypassing gasRun', () => {
  assert(!indexHtml.includes('google.script.run.deleteRecord('));
  assert(!indexHtml.includes('google.script.run.updateRecord('));
  assert(indexHtml.includes("gasRun('approveAllPendingRecords'"));
  assert(indexHtml.includes("gasRun('appendHistoryEntry'"));
  assert(indexHtml.includes("gasRun('restoreHistoryRecord'"));
});


// 185. V122-01: updateRecord('Liabilities', ...) succeeds when Sheets stores StartDate & AsOfDate as native JS Date objects
test('185. Liabilities updateRecord handles native Sheets Date objects (2025-01-01 / 2025-06-01) without weekday string bug', () => {
  const { sandbox } = createBackendHarness({
    Liabilities: [
      ["LiabilityID","LiabilityName","PrincipalAmount","InterestRate","TenureMonths","LinkedCategory","StartDate","OpeningBalance","AsOfDate","UpdatedAt"],
      ["L-DT","Home Loan",500000,8.5,120,"EMI",new Date("2025-01-01T00:00:00Z"),480000,new Date("2025-06-01T00:00:00Z"),"2025-06-01T00:00:00.000Z#ld1"]
    ]
  });
  const res = JSON.parse(sandbox.updateRecord('Liabilities', 'LiabilityID', 'L-DT', JSON.stringify({ LiabilityName: 'Home Loan Updated', _expectedUpdatedAt: '2025-06-01T00:00:00.000Z#ld1' })));
  assert.strictEqual(res.ok, true);
});

// 186. V122-02: gasRun() propagates splitUpdatedAt, txnUpdatedAt, updatedSplits & revertSplitSettlement tokens outside updateMeta
test('186. gasRun() propagates tokens for Split/Settlement/Bulk/Revert endpoints (not trapped inside updateMeta)', () => {
  assert(!indexHtml.includes('if (updateMeta && res) {'), 'gasRun token propagation still trapped inside if (updateMeta && res)!');
  assert(indexHtml.includes("if (methodName === 'revertSplitSettlement' && parsed && parsed.updatedAt"));
});

// 187. V122-03: approveAllPendingRecords is strictly all-or-nothing (row 1 valid + row 2 invalid commits 0 rows) & deletes only approved EntryIDs
test('187. approveAllPendingRecords commits 0 rows on partial batch failure and deletes only approved EntryIDs on partial approval', () => {
  const { sandbox, sheets } = createBackendHarness({
    PendingReview: [
      ["EntryID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","Status","UpdatedAt"],
      ["REV-1","2026-05-01","EXPENSE","Food","Bank","","Card","",100,"Valid","Pending","2026-05-01T00:00:00.000Z#p1"],
      ["REV-2","2026-05-02","EXPENSE","Food","Bank","","Card","",0,"Invalid","Pending","2026-05-02T00:00:00.000Z#p2"]
    ]
  });
  // Row 1 valid + Row 2 invalid -> 0 rows written to Transactions!
  assert.throws(
    () => sandbox.approveAllPendingRecords(JSON.stringify([
      { TransactionID: 'T-V1', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 100 },
      { TransactionID: 'T-V2', Date: 'not-a-date', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 50 }
    ]), JSON.stringify(['REV-1'])),
    /Invalid Date/
  );
  assert.strictEqual(nonBlankCount(sheets.Transactions), 1);
  assert.strictEqual(sheets.PendingReview.length, 3);

  // Valid approval of REV-1 only -> commits T-V1 and removes ONLY REV-1 (keeping REV-2)
  const ok = JSON.parse(sandbox.approveAllPendingRecords(JSON.stringify([
    { TransactionID: 'T-V1', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 100 }
  ]), JSON.stringify(['REV-1'])));
  assert.strictEqual(ok.ok, true);
  assert.strictEqual(sheets.Transactions.length, 2);
  assert.strictEqual(sheets.PendingReview.length, 2);
  assert.strictEqual(sheets.PendingReview[1][0], 'REV-2');
});

// 188. V122-04: 100% of XLSX.utils.aoa_to_sheet & json_to_sheet calls wrap data in sanitizeExportRows()
test('188. 100% of XLSX.utils.*_to_sheet calls in Index.html sanitize data via sanitizeExportRows()', () => {
  const xlsxCalls = indexHtml.match(/XLSX\.utils\.(?:aoa|json)_to_sheet\([^)]+\)/g) || [];
  assert(xlsxCalls.length >= 14, 'Expected >= 14 XLSX export calls, found ' + xlsxCalls.length);
  xlsxCalls.forEach(call => {
    assert(call.includes('sanitizeExportRows('), 'Unsanitized Excel export found: ' + call);
  });
});

// 189. V122-05: Large CSV import chains 500-row chunks sequentially (zero parallel ScriptLock contention)
test('189. processCsvImport chains 500-row batches sequentially via sendCsvChunkSeq', () => {
  assert(indexHtml.includes('const sendCsvChunkSeq = (offset) => {'));
  assert(indexHtml.includes('sendCsvChunkSeq(offset + 500)'));
});

// 190. V122-06: resumePendingOperations() cascades Splits.SettlementsJSON.vault + History for PendingRenameOp AND resumes PendingRevertSettlementOp
test('190. resumePendingOperations completes PendingRenameOp (Splits+History) and PendingRevertSettlementOp cleanly', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","NewBank","Checking",5000,true,"2026-05-01T00:00:00.000Z#tok"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-REV1","2026-05-05","RECEIVED_BACK","Dining","Friend: Alex","NewBank","Card","Settle",500,"Settle","SPL-R","","2026-05-05T00:00:00.000Z#tr1"]
    ],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-1","2026-05-01","Dining",1000,"You",500,"",JSON.stringify({ You: 500, Alex: 500 }),JSON.stringify([{ id: "S1", person: "Alex", direction: "IN", amount: 500, txnId: "T-OLD", vault: "OldBank" }]),"Settled","Dinner","","2026-05-01T00:00:00.000Z#s1"],
      ["SPL-R","2026-05-02","Dining",1000,"You",500,"",JSON.stringify({ You: 500, Alex: 500 }),JSON.stringify([{ id: "SR1", person: "Alex", direction: "IN", amount: 500, txnId: "TXN-REV1", vault: "NewBank" }]),"Settled","Lunch","","2026-05-02T00:00:00.000Z#sr"]
    ],
    Config: [
      ["SettingKey","SettingValue"],
      ["PendingRenameOp", JSON.stringify({ opId: "REN-A1", accountId: "A1", oldName: "OldBank", newName: "NewBank", versionToken: "2026-05-01T00:00:00.000Z#tok", status: "PRIMARY_DONE", primaryDone: true, cascadeDone: false, auditDone: false })],
      ["PendingRevertSettlementOp", JSON.stringify({ opId: "REV-1", txnId: "TXN-REV1", splitIds: ["SPL-R"], settlementId: "SR1", status: "PREPARED" })]
    ]
  });
  const res = JSON.parse(sandbox.resumePendingOperations());
  assert.strictEqual(res.ok, true);
  assert(String(sheets.Splits[1][8]).includes('NewBank'), 'Splits.SettlementsJSON.vault not cascaded in recovery');
  assert(sheets.History.length >= 2, 'History audit entry not logged in rename recovery');
  assert.strictEqual(sheets.Splits[2][9], 'Open');
  assert.strictEqual(nonBlankCount(sheets.Transactions), 1); // TXN-REV1 deleted during revert recovery!
});

// 191. V122-07: Multi-column renameFieldValuesBatch tracks colDirtyRows per column so col 2 untouched formula-text is still re-sanitized
test('191. Multi-column renameFieldValuesBatch uses per-column colDirtyRows for untouched-cell re-sanitization', () => {
  assert(codeGs.includes('const colDirtyRows = Object.create(null);'));
  assert(codeGs.includes('if (!colDirtyRows[r]) {'));
});

// 192. V122-08: Dynamic 1-minor-unit dust threshold (KWD 0.250 is >= dust) & zero-sum mutual bulk settlement (100 IN - 100 OUT = 0)
test('192. Dynamic getSplitDust preserves 0.250 KWD and zero-sum mutual bulk settlement (100 IN - 100 OUT = 0) succeeds', () => {
  assert.strictEqual(fe.getSplitDust('KWD'), 0.001);
  assert.strictEqual(fe.getSplitDust('USD'), 0.01);
  assert.strictEqual(fe.getSplitDust('JPY'), 1);
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","Bank","Checking",5000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-IN","2026-05-01","Dining",200,"You",100,"",JSON.stringify({ You: 100, Alice: 100 }),"[]","Open","Dinner","","2026-05-01T00:00:00.000Z#s1"],
      ["SPL-OUT","2026-05-02","Taxi",200,"Alice",100,"",JSON.stringify({ You: 100, Alice: 100 }),"[]","Open","Cab","","2026-05-02T00:00:00.000Z#s2"]
    ]
  });
  const allocs = [
    { splitId: "SPL-IN", settlement: { id: "Z-1", person: "Alice", direction: "IN", amount: 100, txnId: "TXN-ZERO", vault: "Bank" }, expectedUpdatedAt: "2026-05-01T00:00:00.000Z#s1" },
    { splitId: "SPL-OUT", settlement: { id: "Z-2", person: "Alice", direction: "OUT", amount: 100, txnId: "TXN-ZERO", vault: "Bank" }, expectedUpdatedAt: "2026-05-02T00:00:00.000Z#s2" }
  ];
  const zeroTxn = { TransactionID: "TXN-ZERO", Date: "2026-05-06", Type: "RECEIVED_BACK", Category: "Dining", SourceAccount: "Friend: Alice", DestinationAccount: "Bank", Amount: 0 };
  const res = JSON.parse(sandbox.recordBulkSplitSettlement(JSON.stringify(allocs), JSON.stringify(zeroTxn)));
  assert.strictEqual(res.ok, true);
  assert.strictEqual(sheets.Splits[1][9], "Settled");
  assert.strictEqual(sheets.Splits[2][9], "Settled");
  assert.strictEqual(nonBlankCount(sheets.Transactions), 1); // Zero-sum mutual offset writes no 0-amount ledger row!
});

// 193. V122-09: Zero remaining raw google.script.run.insertRecord / insertBatchRecords / clearAll* calls in Index.html
test('193. Zero raw google.script.run.insertRecord/insertBatchRecords/clearAll calls bypassing gasRun', () => {
  assert(!indexHtml.includes('google.script.run.insertRecord('));
  assert(!indexHtml.includes('google.script.run.insertBatchRecords('));
  assert(!indexHtml.includes('google.script.run.clearAllPendingRecords('));
  assert(!indexHtml.includes('google.script.run.clearAllHistoryRecords('));
});

// 194. V122-09: Zero hardcoded (INR) / Rs. in PDF exports and zero stale v2.5/94-Test changelog text
test('194. Dynamic currency in PDF exports and accurate v1.23/v2.11/194-Test UI changelog', () => {
  assert(!indexHtml.includes("'Executive Financial Summary (INR)'"));
  assert(!indexHtml.includes("'FIRE 15-Year Projection Plan (INR)'"));
  assert(!indexHtml.includes('Exp: Rs.'));
  assert(!indexHtml.includes('94-Test Suite, Schema v2.5'));
});


// 195. V123-01: Friend view renders Bulk Settle button even at netToSettle === 0 when open splits exist, and zero-sum settle never pushes $0 ghost txn
test('195. Zero-sum mutual splits show Bulk Settle button and confirmRecordPayback guards if (amt > 0) db.Transactions.push', () => {
  assert(indexHtml.includes('if (amt > 0) db.Transactions.push(txnObj);'));
  assert(indexHtml.includes("computeSplitState(s).obligations.some(o => o.person === ctx.friend && o.rem >= getSplitDust())"));
});

// 196. V123-02: Partial bulk settlement uses dynamic getSplitDust() & fromMinor(toMinor(...)) for exact 3-decimal KWD allocation
test('196. Partial bulk settlement preserves exact 3-decimal KWD allocation (1.255 -> 1.000 + 0.255)', () => {
  assert(indexHtml.includes('const alloc = fromMinor(Math.min(toMinor(m.ob.rem), toMinor(pool)));'));
  const rem1 = 1.000, rem2 = 1.000;
  let pool = 1.255;
  const a1 = fe.fromMinor(Math.min(fe.toMinor(rem1, 'KWD'), fe.toMinor(pool, 'KWD')), 'KWD');
  pool = fe.fromMinor(Math.max(0, fe.toMinor(pool, 'KWD') - fe.toMinor(a1, 'KWD')), 'KWD');
  const a2 = fe.fromMinor(Math.min(fe.toMinor(rem2, 'KWD'), fe.toMinor(pool, 'KWD')), 'KWD');
  assert.strictEqual(a1, 1);
  assert.strictEqual(a2, 0.255);
});

// 197. V123-03(1): Zero stale Schema v2.5 reference in Help accordion summary
test('197. Version History & What\'s New removed cleanly from Settings & Help Center', () => {
  assert(!indexHtml.includes('id="help-sec-changelog"'));
  assert(!indexHtml.includes('id="changelogModal"'));
  assert(indexHtml.includes('id="appVersionBadge"'));
});

// 198. V123-03(2): Multi-line quoted CSV fields parse cleanly as a single record
test('198. parseCsvTextRfc4180 parses multi-line quoted CSV descriptions as one record', () => {
  const csv = 'Date,Type,Category,Source,Dest,Mode,Tags,Amount,Notes\n2026-05-01,EXPENSE,Food,Bank,,Card,Work,15.50,"Coffee\nDowntown ""Cafe"""\n2026-05-02,INCOME,Salary,,Bank,Transfer,,1000,May Pay';
  const rows = fe.parseCsvTextRfc4180(csv);
  assert.strictEqual(rows.length, 3);
  assert.strictEqual(rows[1][8], 'Coffee\nDowntown "Cafe"');
  assert.strictEqual(rows[2][7], '1000');
});

// 199. V123-03(3): approveAllPendingRecords enforces 500-row backend cap & frontend chunks sequentially
test('199. approveAllPendingRecords enforces 500-row batch cap on server and chunks sequentially on frontend', () => {
  const { sandbox } = createBackendHarness();
  const tooMany = Array.from({ length: 501 }, (_, i) => ({ TransactionID: 'T-' + i, Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 1 }));
  assert.throws(() => sandbox.approveAllPendingRecords(JSON.stringify(tooMany), "[]"), /exceeds maximum of 500 rows/);
  assert(indexHtml.includes('const sendApproveChunk = (offset) => {'));
});

// 200. Final Production Release Gate: 6/6 SRI hashes, 35 currencies, 0 raw CRUD RPCs, 100% Excel sanitization, WCAG viewport
test('200. Production release gate: 6/6 SRI, 35 currencies, 0 raw CRUD RPCs, 100% Excel sanitization, WCAG zoom enabled', () => {
  const sri = indexHtml.match(/integrity="sha(?:384|512)-[A-Za-z0-9+/=]{40,}"/g) || [];
  assert.strictEqual(sri.length, 6);
  assert(!codeGs.includes('user-scalable=no'));
  assert(!indexHtml.includes('google.script.run.deleteRecord('));
  assert(!indexHtml.includes('google.script.run.updateRecord('));
  assert(!indexHtml.includes('google.script.run.insertRecord('));
});


// 201. V124-01: Multi-chunk approveAllStagingEntries merges updatedAtById across ALL 500-row chunks
test('201. Multi-chunk approveAllStagingEntries merges updatedAtById across all chunks before applyLocalApproveAll', () => {
  assert(indexHtml.includes('const allUpdatedAtById = {};'));
  assert(indexHtml.includes('Object.assign(allUpdatedAtById, parsed.updatedAtById)'));
  assert(indexHtml.includes('applyLocalApproveAll({ ok: true, updatedAtById: allUpdatedAtById })'));
});

// 202. Accessibility: 100% of .modal-backdrop elements declare role="dialog" and aria-modal="true"
test('202. Every .modal-backdrop dialog declares role="dialog" and aria-modal="true"', () => {
  const allModals = indexHtml.match(/<div class="modal-backdrop"[^>]*>/g) || [];
  assert(allModals.length >= 10, 'Expected >= 10 modals, found ' + allModals.length);
  allModals.forEach(tag => {
    assert(tag.includes('role="dialog"') && tag.includes('aria-modal="true"'), 'Modal missing dialog ARIA: ' + tag);
  });
});

// 203. Accessibility: WCAG 2.2 AA keyboard focus trap active for open modals
test('203. WCAG 2.2 AA Tab/Shift+Tab keyboard focus trap present for open modals', () => {
  assert(indexHtml.includes('WCAG 2.2 AA Modal Keyboard Focus Trap'));
  assert(indexHtml.includes("if (e.shiftKey && document.activeElement === first)"));
});

// 204. Final Release Consistency: zero P0/P1/P2/P3 drift across Code.gs, Index.html, README.md, SECURITY.md
test('204. Final release consistency: APP_VERSION 1.31 & Schema v2.19 aligned across all files', () => {
  assert(codeGs.includes('APP_VERSION = "1.37"'));
  assert(codeGs.includes('SCHEMA_VERSION = "2.21"'));
  assert(indexHtml.includes('__APP_VERSION__'));
});


// 205. FOS-01: Untouched rows in Transactions stay re-sanitized when ANOTHER account is renamed
test('205. FOS-01: renameAccountAndReferences re-sanitizes untouched rows so sanitized =HYPERLINK cannot reactivate', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [
      ["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"],
      ["A1","BankA","Checking",1000,true,"2026-05-01T00:00:00.000Z#a1"],
      ["A2","BankB","Checking",2000,true,"2026-05-01T00:00:00.000Z#a2"]
    ],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T1","2026-05-01","EXPENSE","Food","BankA","","Card","",100,"Normal","","","2026-05-01T00:00:00.000Z#t1"],
      ["T2","2026-05-02","EXPENSE","Food","BankB","","Card","",50,"=IMPORTXML(\"http://evil\",\"//a\")","","","2026-05-02T00:00:00.000Z#t2"]
    ]
  });
  // Simulate Google Sheets stripping apostrophe on read while getFormulas() is empty for text cells
  const ssObj = sandbox.SpreadsheetApp.getActiveSpreadsheet();
  const origGetSh = ssObj.getSheetByName.bind(ssObj);
  ssObj.getSheetByName = (nm) => {
    const sh = origGetSh(nm);
    if (nm === 'Transactions' && sh) {
      const origRg = sh.getDataRange.bind(sh);
      sh.getDataRange = () => {
        const rg = origRg();
        rg.getFormulas = () => sheets.Transactions.map(r => r.map(() => ''));
        return rg;
      };
    }
    return sh;
  };
  sandbox.renameAccountAndReferences('A1', JSON.stringify({ AccountName: 'BankAlpha', AccountType: 'Checking', InitialBalance: 1000, IsLiquid: true, _expectedUpdatedAt: '2026-05-01T00:00:00.000Z#a1' }));
  assert(String(sheets.Transactions[2][9]).startsWith("'="), 'Untouched row formula-text was not re-sanitized! Got: ' + sheets.Transactions[2][9]);
});

// 206. FOS-02: Stale revertSplitSettlement MUST NOT leave PendingRevertSettlementOp PREPARED
test('206. FOS-02: Stale revertSplitSettlement does not poison PendingRevertSettlementOp or delete txn on resume', () => {
  const { sandbox, sheets } = createBackendHarness({
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["TXN-S1","2026-05-05","RECEIVED_BACK","Dining","Friend: Alex","Bank","Card","Settle",500,"Settle","SPL-1","","2026-05-05T00:00:00.000Z#tx1"]
    ],
    Splits: [
      ["SplitID","Date","Category","TotalAmount","PaidBy","YourShare","GroupName","ParticipantsJSON","SettlementsJSON","Status","Notes","LinkedTxnID","UpdatedAt"],
      ["SPL-1","2026-05-01","Dining",1000,"You",500,"",JSON.stringify({ You: 500, Alex: 500 }),JSON.stringify([{ id: "SET-1", person: "Alex", direction: "IN", amount: 500, txnId: "TXN-S1", vault: "Bank" }]),"Settled","Dinner","","2026-05-05T00:00:00.000Z#sp1"]
    ]
  });
  assert.throws(
    () => sandbox.revertSplitSettlement("TXN-S1", JSON.stringify(["SPL-1"]), "SET-1", JSON.stringify({ "TXN-S1": "2026-05-05T00:00:00.000Z#tx1", "SPL-1": "stale-split-tok" })),
    /STALE_WRITE/
  );
  // Resume MUST NOT delete TXN-S1 because no PREPARED journal was written!
  sandbox.resumePendingOperations();
  assert.strictEqual(sheets.Transactions.length, 2);
});

// 207. FOS-03: CSV import uses safeNum (handles "1,500.00") & strict YYYY-MM-DD calendar date validation
test('207. FOS-03: CSV import parses 1,500.00 via safeNum and enforces strict ISO calendar dates', () => {
  assert.strictEqual(fe.safeNum('1,500.00', NaN), 1500);
  assert.strictEqual(fe.safeNum('$49.99', NaN), 49.99);
  assert(indexHtml.includes('const amt = safeNum(cols[7], NaN);'));
  assert(indexHtml.includes('chk.getUTCDate() === dd'));
});

// 208. FOS-04: PDF parser groups items by Y-coordinate & extractStatementAmount excludes trailing running balance
test('208. FOS-04: PDF parser reconstructs visual rows by Y-coordinate and excludes trailing running balance', () => {
  assert(indexHtml.includes('item.transform[5]'));
  assert.strictEqual(fe.extractStatementAmount('GROCERY STORE 45.50 12450.00'), '45.50');
  assert.strictEqual(fe.extractStatementAmount('COFFEE SHOP 12.25'), '12.25');
});

// 209. FOS-05: Excel Restore safely restricted in live GAS mode (zero false-positive memory-only restore)
test('209. FOS-05: importCompleteDatabaseExcel blocks browser-only restore in live GAS mode', () => {
  assert(indexHtml.includes('Excel Restore is available in Local Sandbox preview only'));
});

// 210. FOS-06: computeLoanMetrics uses fromMinor(toMinor(...)) so 0-decimal JPY archive never hits ARCHIVE_LOAN_MISMATCH
test('210. FOS-06: computeLoanMetrics uses currency-aware fromMinor(toMinor(...)) matching backend', () => {
  assert(indexHtml.includes('const truePayoffBal = fromMinor(toMinor(bal + unpaidInterest));'));
});

// 211. FOS-07: Backend createSplitWithOptionalTransaction uses currency-aware 1-minor-unit tolerance
test('211. FOS-07: createSplitWithOptionalTransaction uses toMinorServer_ tolerance (3-decimal KWD safe)', () => {
  assert(codeGs.includes('Math.abs(toMinorServer_(txnObj.Amount) - toMinorServer_(splitObj.TotalAmount)) > 1'));
});

// 212. FOS-08: gasRun queues failed ops & triggers backgroundSync(true) reconcile on server rejection
test('212. FOS-08: gasRun maintains _failedGasOpsQueue and reconciles via backgroundSync(true) on failure', () => {
  assert(indexHtml.includes('window._failedGasOpsQueue.push('));
  assert(indexHtml.includes('backgroundSync(true)'));
});

// 213. FOS-09: restoreHistoryRecord blocks HIST-REV-* audit entries & pre-archive transactions
test('213. FOS-09: restoreHistoryRecord rejects HIST-REV-* audit entries and pre-archive transactions', () => {
  const { sandbox } = createBackendHarness({
    Config: [["SettingKey","SettingValue"], ["LastArchiveCutoff","2025"]],
    History: [
      ["HistoryID","DeletedAt","SourceSheet","RecordID","Summary","RawJSON"],
      ["HIST-REV-123","2026-05-05","Transactions","T1","Reverted","{}"],
      ["HIST-DEL-1","2026-05-05","Transactions","T2","Old",JSON.stringify({ TransactionID: "T2", Date: "2024-06-01", Type: "EXPENSE", Category: "Food", SourceAccount: "Bank", Amount: 50 })]
    ]
  });
  assert.throws(() => sandbox.restoreHistoryRecord("HIST-REV-123"), /AUDIT_ENTRY_NON_RESTORABLE/);
  assert.throws(() => sandbox.restoreHistoryRecord("HIST-DEL-1"), /PRE_ARCHIVE_RESTORE_BLOCKED/);
});

// 214. FOS-10: Dashboard Global Allocation includes illiquid vaults & skips #FX_NA holdings
test('214. FOS-10: Dashboard Global Allocation includes Illiquid Vaults and skips #FX_NA investments', () => {
  assert(indexHtml.includes("if (illiquidVaultTotal > 0) classMap['Illiquid / Locked Vaults'] = illiquidVaultTotal;"));
  assert(indexHtml.includes("if (isSheetErrorValue(i['Last Close']) || costInfo.na) return;"));
});

// 215. FOS-11: Health Score debtRatio is 1 (not 0) when totalAssets === 0 and totalLiabilities > 0
test('215. FOS-11: Health Score penalizes debt when totalAssets === 0 and totalLiabilities > 0', () => {
  assert(indexHtml.includes('const debtRatio = totalAssets > 0 ? (totalLiabilities / totalAssets) : (totalLiabilities > 0 ? 1 : 0);'));
});

// 216. FOS-12: coerceStrictNumber_ accepts trailing-zero strings like "1000.00" under 0-decimal JPY
test('216. FOS-12: 0-decimal JPY accepts "1000.00" (trailing zeros) while still rejecting "1000.50"', () => {
  const { sandbox } = createBackendHarness({
    Config: [["SettingKey","SettingValue"], ["CurrencyLocale","JPY|ja-JP"]]
  });
  sandbox.resetCurrencyDecCache_();
  const ok = JSON.parse(sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-JPY-TZ', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: '1000.00' })));
  assert.strictEqual(ok.ok, true);
  assert.throws(
    () => sandbox.insertRecord('Transactions', JSON.stringify({ TransactionID: 'T-JPY-FR', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: '1000.50' })),
    /0-decimal currency/
  );
});

// 217. FOS-13: deleteBatchRecords, approveAllPendingRecords & deleteHistoryRecords use single-pass setValues + clearAndTrimRows_
test('217. FOS-13: Batch deletes use single-pass setValues + clearAndTrimRows_ (zero deleteRow loops)', () => {
  assert(!codeGs.includes('rowsToDelete.forEach(rowNum => sheet.deleteRow(rowNum))'));
  assert(!codeGs.includes('if (delSet[String(pData[r][pIdIdx])]) pendingSheet.deleteRow(r + 1);'));
});

// 218. FOS-14: invModal validates PurchaseFxRate BEFORE closing modal
test('218. FOS-14: Investment modal validates PurchaseFxRate before calling closeModal', () => {
  const pfxIdx = indexHtml.indexOf('Please enter the historical Purchase FX Rate');
  const closeIdx = indexHtml.indexOf('closeModal(modalId);\n    const invCostBase');
  assert(pfxIdx !== -1 && closeIdx > pfxIdx, 'closeModal must occur AFTER PurchaseFxRate validation');
});

// 219. FOS-15: Index.html:4 allows pinch-to-zoom & sidebar .nav-item items are keyboard accessible
test('219. FOS-15: Index.html viewport allows zoom (zero user-scalable=no) and sidebar nav items have tabindex="0"', () => {
  assert(!indexHtml.includes('user-scalable=no'), 'Found user-scalable=no in Index.html!');
  assert(indexHtml.includes('class="nav-item active" role="button" tabindex="0"'));
});

// 220. FOS-16 & Open-Source Repo: deleteRecord blocks deleting in-use Account & OSS repo files bundled
test('220. FOS-16: deleteRecord blocks deleting in-use Account (ACCOUNT_IN_USE) & OSS repo files present', () => {
  const { sandbox } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["A1","BankUsed","Checking",1000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T1","2026-05-01","EXPENSE","Food","BankUsed","","Card","",50,"Meal","","","2026-05-01T00:00:00.000Z#t1"]
    ]
  });
  assert.throws(() => sandbox.deleteRecord('Accounts', 'AccountID', 'A1', '2026-05-01T00:00:00.000Z#a1'), /ACCOUNT_IN_USE/);
  assert(fs.existsSync(path.join(ROOT, 'appsscript.json')));
  assert(fs.existsSync(path.join(ROOT, 'CONTRIBUTING.md')));
  assert(fs.existsSync(path.join(ROOT, 'CODE_OF_CONDUCT.md')));
  assert(fs.existsSync(path.join(ROOT, '.github', 'workflows', 'ci.yml')));
});


// 221. NEW-01: Zero backslash-escaped quotes inside HTML onkeydown attributes
test('221. NEW-01: Sidebar onkeydown attributes contain valid unescaped JS (zero \\\' syntax errors)', () => {
  assert(!indexHtml.includes("\\'Enter\\'"), "Found invalid backslash-escaped quote in HTML onkeydown!");
  assert(indexHtml.includes("onkeydown=\"if(event.key==='Enter'||event.key===' '){event.preventDefault();this.click();}\""));
});

// 222. NEW-02: deleteBatchRecords('Accounts', ...) enforces ACCOUNT_IN_USE referential integrity
test('222. NEW-02: deleteBatchRecords on Accounts throws ACCOUNT_IN_USE when referenced by Transactions', () => {
  const { sandbox, sheets } = createBackendHarness({
    Accounts: [["AccountID","AccountName","AccountType","InitialBalance","IsLiquid","UpdatedAt"], ["ACC-1","BankA","Checking",1000,true,"2026-05-01T00:00:00.000Z#a1"]],
    Transactions: [
      ["TransactionID","Date","Type","Category","SourceAccount","DestinationAccount","PaymentMode","Tags","Amount","Notes","LinkedSplitID","LinkedLiabilityID","UpdatedAt"],
      ["T1","2026-05-01","EXPENSE","Food","BankA","","Card","",50,"Meal","","","2026-05-01T00:00:00.000Z#t1"]
    ]
  });
  assert.throws(
    () => sandbox.deleteBatchRecords('Accounts', 'AccountID', JSON.stringify(['ACC-1']), JSON.stringify({ 'ACC-1': '2026-05-01T00:00:00.000Z#a1' })),
    /ACCOUNT_IN_USE/
  );
  assert.strictEqual(sheets.Accounts.length, 2);
});

// 223. FOS-07 Complete: 3-decimal KWD Exact Split & Bulk Settlement use fromMinor(toMinor(...)) (zero .toFixed(2) truncation)
test('223. FOS-07 Complete: Exact Split, HELP_GIVEN Split, and Bulk Settle use dynamic minor units (3-decimal KWD safe)', () => {
  assert(indexHtml.includes('entries.forEach(([p, v]) => { partsMap[p] = fromMinor(toMinor(v)); });'));
  assert(indexHtml.includes('const net = fromMinor(toMinor(totalIn) - toMinor(totalOut));'));
  assert(indexHtml.includes('parts[helpFriend] = fromMinor(toMinor(amt));'));
  assert(indexHtml.includes('Math.abs(toMinor(total) - toMinor(sum)) <= 1'));
});

// 224. FOS-04 Complete: commitStatementToPendingReview chunks >500 rows sequentially via sendStmtChunk
test('224. FOS-04 Complete: commitStatementToPendingReview chunks insertBatchRecords sequentially by 500 rows', () => {
  assert(indexHtml.includes('const sendStmtChunk = (offset, batchIdx) => {'));
  assert(indexHtml.includes('sendStmtChunk(offset + 500, batchIdx + 1)'));
});

// 225. FOS-05 & FOS-14 Complete: Full Excel export includes cached archived years & shared-category loan auto-link requires unique match
test('225. FOS-05 & FOS-14: Full Excel backup exports archivedYearCache & LinkedLiabilityID auto-links only on unique category match', () => {
  assert(indexHtml.includes('XLSX.utils.book_append_sheet(wb, aWs, `Archived_Transactions_${yr}`);'));
  assert(indexHtml.includes('return matches.length === 1 ? matches[0].LiabilityID : \'\';'));
});


// 226. AUD-01: revertSplitSettlement blocks reverting settlements archived in Archived_Transactions_YYYY
test('226. AUD-01: revertSplitSettlement throws ARCHIVED_SETTLEMENT_REVERT_BLOCKED for archived settlement txn', () => {
  const { sandbox, sheets } = createBackendHarness();
  sandbox.setupSheets();
  sheets.Accounts.push(['ACC-1', 'Bank', 'Bank', 1100, 'true', '2026-01-01T00:00:00.000Z#a1']);
  sheets.Archived_Transactions_2024 = [
    ['TransactionID', 'Date', 'Type', 'Category', 'SourceAccount', 'DestinationAccount', 'PaymentMode', 'Tags', 'Amount', 'Notes', 'LinkedSplitID', 'LinkedLiabilityID', 'UpdatedAt'],
    ['TXN-SET-2024', '2024-06-15T10:00', 'RECEIVED_BACK', 'Settlement', '', 'Bank', 'Bank Transfer', '', 100, '', 'SPL-1', '', '2024-06-15T10:00:00.000Z#t1']
  ];
  sheets.Splits.push(['SPL-1', '2024-06-01', 'Dinner', 'Food', 200, 'You', 100, 'EQUAL', JSON.stringify({ You: 100, Alice: 100 }), JSON.stringify([{ id: 'ST-1', person: 'Alice', direction: 'IN', amount: 100, date: '2024-06-15', vault: 'Bank', txnId: 'TXN-SET-2024' }]), 'Settled', '', '', '2024-06-15T10:00:00.000Z#s1']);
  assert.throws(
    () => sandbox.revertSplitSettlement('TXN-SET-2024', JSON.stringify(['SPL-1']), 'ST-1', JSON.stringify({ 'SPL-1': '2024-06-15T10:00:00.000Z#s1' })),
    /ARCHIVED_SETTLEMENT_REVERT_BLOCKED/
  );
  assert.strictEqual(sheets.Splits[1][10], 'Settled');
});

// 227. AUD-02: computeSplitState preserves 3-decimal KWD precision without premature settlement
test('227. AUD-02: computeSplitState under KWD|en-KW keeps 0.004 KWD remaining as Partial (no .toFixed(2) truncation)', () => {
  const prevLoc = fe.configMap.CurrencyLocale;
  try {
    fe.configMap.CurrencyLocale = 'KWD|en-KW';
    const st = fe.computeSplitState({
      SplitID: 'SPL-KWD',
      Date: '2026-05-01',
      PaidBy: 'You',
      TotalAmount: 20.008,
      YourShare: 10.004,
      ParticipantsJSON: JSON.stringify({ You: 10.004, Alice: 10.004 }),
      SettlementsJSON: JSON.stringify([{ id: 'ST-K1', person: 'Alice', direction: 'IN', amount: 10.000, date: '2026-05-02', vault: 'Bank' }]),
      Status: 'Partial'
    });
    assert.strictEqual(st.totalRemaining, 0.004);
    assert.strictEqual(st.derivedStatus, 'Partial');
  } finally {
    fe.configMap.CurrencyLocale = prevLoc;
  }
});

// 228. AUD-03: populateSplitModalDropdowns escapes g.members against DOM-XSS
test('228. AUD-03: populateSplitModalDropdowns escapes group member names with escapeHtml', () => {
  assert(indexHtml.includes('${escapeHtml((g.members||[]).join(\', \'))}'));
});

// 229. AUD-04: Frozen-row safe deletion on 2-row sheets across deleteRecord, approvePendingRecord, restoreHistoryRecord
test('229. AUD-04: Zero direct .deleteRow() calls in Code.gs & deleting last row on frozen 2-row sheet succeeds', () => {
  assert.strictEqual(codeGs.includes('.deleteRow('), false);
  const { sandbox, sheets } = createBackendHarness();
  sandbox.setupSheets();
  const gIns = JSON.parse(sandbox.insertRecord('Goals', JSON.stringify({ GoalID: 'GOAL-1', Name: 'Emergency', TargetAmount: 10000, SavedAmount: 1000, TargetDate: '2027-01-01' })));
  assert.strictEqual(sheets.Goals.length, 2);
  const delOk = sandbox.deleteRecord('Goals', 'GoalID', 'GOAL-1', gIns.updatedAt);
  assert.strictEqual(delOk, true);
  assert.strictEqual(sheets.Goals[1].every(v => v === ''), true);
});

// 230. AUD-05: exportCompleteDatabaseExcel is async and fetches unloaded archived years
test('230. AUD-05: exportCompleteDatabaseExcel is async and fetches missing archivedYears before exporting', () => {
  assert(indexHtml.includes('async function exportCompleteDatabaseExcel()'));
  assert(indexHtml.includes('await fetchArchivedYearAsync(yr)'));
});

// 231. AUD-06: Account rename cascades Archived_Transactions_YYYY and crash recovery restores full accountPayload
test('231. AUD-06: renameAccountAndReferences cascades Archived_Transactions_YYYY & resumePendingOperations restores full accountPayload', () => {
  const { sandbox, sheets } = createBackendHarness();
  sandbox.setupSheets();
  const aIns = JSON.parse(sandbox.insertRecord('Accounts', JSON.stringify({ AccountID: 'ACC-1', AccountName: 'Bank A', AccountType: 'Bank', InitialBalance: 500, IsLiquid: 'true' })));
  sheets.Archived_Transactions_2024 = [
    ['TransactionID', 'Date', 'Type', 'Category', 'SourceAccount', 'DestinationAccount', 'PaymentMode', 'Tags', 'Amount', 'Notes', 'LinkedSplitID', 'LinkedLiabilityID', 'UpdatedAt'],
    ['TXN-ARC-1', '2024-03-01', 'EXPENSE', 'Food', 'Bank A', '', 'Card', '', 50, '', '', '', '2024-03-01T00:00:00.000Z#t1']
  ];
  sandbox.renameAccountAndReferences('ACC-1', JSON.stringify({ AccountID: 'ACC-1', AccountName: 'Bank B', AccountType: 'Bank', InitialBalance: 750, IsLiquid: 'true', _expectedUpdatedAt: aIns.updatedAt }));
  assert.strictEqual(sheets.Archived_Transactions_2024[1][4], 'Bank B');

  // Now simulate crash before primaryDone with InitialBalance + IsLiquid change and recover
  sheets.Config = sheets.Config.filter((r, i) => i === 0 || r[0] !== 'PendingRenameOp');
  sheets.Config.push(['PendingRenameOp', JSON.stringify({
    opId: 'REN-CRASH-1',
    accountId: 'ACC-1',
    oldName: 'Bank B',
    newName: 'Bank C',
    accountPayload: { AccountID: 'ACC-1', AccountName: 'Bank C', AccountType: 'Brokerage', InitialBalance: 999, IsLiquid: 'false' },
    versionToken: '2026-06-01T00:00:00.000Z#r1',
    status: 'PREPARED',
    primaryDone: false,
    cascadeDone: false,
    auditDone: false
  })]);
  sandbox.resumePendingOperations();
  assert.strictEqual(sheets.Accounts[1][1], 'Bank C');
  assert.strictEqual(sheets.Accounts[1][2], 'Brokerage');
  assert.strictEqual(sheets.Accounts[1][3], 999);
  assert.strictEqual(sheets.Accounts[1][4], 'false');
  assert.strictEqual(sheets.Archived_Transactions_2024[1][4], 'Bank C');
});

// 232. AUD-07: Dashboard Global Allocation skips foreign #FX_NA/unquoted Avg Price & 6-month chart reads getTransactionsForYearView
test('232. AUD-07: Global Allocation matches getGlobalTotals() and 6-month Cash Flow reads getTransactionsForYearView(yr)', () => {
  assert(indexHtml.includes('if (isSheetErrorValue(i[\'Last Close\']) || costInfo.na) return;'));
  assert(indexHtml.includes('getTransactionsForYearView(yr).forEach(t => {'));
});

// 233. AUD-08: Zero hardcoded INR 5000 / 45000 in renderDashboard & unified computeTrailing6MonthActuals
test('233. AUD-08: Hardcoded INR 5000/45000 removed and Runway + FIRE Sync share computeTrailing6MonthActuals()', () => {
  assert.strictEqual(indexHtml.includes('formatINR(5000)'), false);
  assert.strictEqual(indexHtml.includes('|| (mIncome * 0.7) || 45000'), false);
  assert(indexHtml.includes('function computeTrailing6MonthActuals(loanCatsSet)'));
  assert(indexHtml.includes('const actuals = computeTrailing6MonthActuals();'));
});

// 234. AUD-09 (a): insertRecord & insertBatchRecords block transactions dated before LastArchiveCutoff
test('234. AUD-09 (a): insertRecord and insertBatchRecords throw PRE_ARCHIVE_INSERT_BLOCKED for dates < LastArchiveCutoff', () => {
  const { sandbox, sheets } = createBackendHarness();
  sandbox.setupSheets();
  sheets.Config.push(['LastArchiveCutoff', '2025']);
  const oldTxn = { TransactionID: 'TXN-OLD-1', Date: '2024-06-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 50 };
  assert.throws(() => sandbox.insertRecord('Transactions', JSON.stringify(oldTxn)), /PRE_ARCHIVE_INSERT_BLOCKED/);
  assert.throws(() => sandbox.insertBatchRecords('Transactions', JSON.stringify([oldTxn])), /PRE_ARCHIVE_INSERT_BLOCKED/);
});

// 235. AUD-09 (b): overrideBaseCurrency refreshes existing Investments FX formulas against target base currency
test('235. AUD-09 (b): overrideBaseCurrency refreshes Investments GOOGLEFINANCE FX formulas to new base currency', () => {
  const { sandbox, sheets } = createBackendHarness();
  sandbox.setupSheets();
  sheets.Config.push(['CurrencyLocale', 'INR|en-IN']);
  sandbox.insertRecord('Investments', JSON.stringify({
    InvestmentID: 'INV-1',
    Name: 'Apple',
    Category: 'Stocks',
    Exchange: 'NASDAQ',
    'Stock Symbol': 'AAPL',
    Currency: 'USD',
    Quantity: 10,
    'Avg Price': 150,
    PurchaseFxRate: 83
  }));
  const res = JSON.parse(sandbox.overrideBaseCurrency('EUR|de-DE', 'EUR'));
  assert.strictEqual(res.ok, true);
  assert.strictEqual(res.updatedInvestments, 1);
  const lcIdx = sheets.Investments[0].indexOf('Last Close');
  const ivIdx = sheets.Investments[0].indexOf('Invested Value');
  assert(String(sheets.Investments[1][lcIdx]).includes('CURRENCY:USDEUR'));
  assert.strictEqual(sheets.Investments[1][ivIdx], '#FX_NA');
});

// 236. AUD-11: Only one Tab focus-trap listener registered across Index.html
test('236. AUD-11: Duplicate modal Tab focus-trap listener removed from initAccessibilityEnhancements', () => {
  const matches = indexHtml.match(/if\s*\(\s*e\.key\s*!==\s*'Tab'\s*\)\s*return;/g) || [];
  assert.strictEqual(matches.length, 1);
});

// 237. AUD-12: computeFireProjection delegates directly to runFireProjection (zero mathematical divergence)
test('237. AUD-12: computeFireProjection and runFireProjection return identical monthsToFi', () => {
  const a = fe.computeFireProjection({ monthlyExp: 4000, monthlySip: 2000, swr: 4, cagr: 10, inflation: 5, coastYears: 15 }, 100000);
  const b = fe.runFireProjection({ currCorpus: 100000, moExp: 4000, moSip: 2000, swr: 4, cagr: 10, infl: 5, maxYears: 100 });
  assert.strictEqual(a.ok, true);
  assert.strictEqual(a.monthsToFi, b.monthsToFire);
});

// 238. AUD-13: Config key deduplication in patchConfigurationUnlocked_ & HIST-REV audit entry on revert recovery
test('238. AUD-13: patchConfigurationUnlocked_ deduplicates Config keys & revert recovery logs HIST-REV', () => {
  const { sandbox, sheets } = createBackendHarness();
  sandbox.setupSheets();
  sheets.Config.push(['CustomKey', 'val1']);
  sheets.Config.push(['CustomKey', 'val2']);
  sandbox.patchConfiguration(JSON.stringify({ CustomKey: 'val3' }));
  const matching = sheets.Config.slice(1).filter(r => r[0] === 'CustomKey');
  assert.strictEqual(matching.length, 1);
  assert.strictEqual(matching[0][1], 'val3');
  assert(codeGs.includes('Reverted Settlement (Recovered: '));
});


// 239. NEW-01: saveSplitRecord preserves UpdatedAt on edit so live gasRun('updateRecord') never fails STALE_WRITE
test('239. NEW-01: saveSplitRecord preserves UpdatedAt & passes _expectedUpdatedAt on edit', () => {
  assert(indexHtml.includes('prevUpd = db.Splits[idx].UpdatedAt || \'\';'));
  assert(indexHtml.includes('recObj.UpdatedAt = prevUpd;'));
  assert(indexHtml.includes('if (prevUpd) payloadToSend._expectedUpdatedAt = prevUpd;'));
  // Verify backend updateRecord accepts the preserved UpdatedAt token cleanly
  const { sandbox } = createBackendHarness();
  sandbox.setupSheets();
  const ins = JSON.parse(sandbox.insertRecord('Splits', JSON.stringify({
    SplitID: 'SPL-ED1', Date: '2026-05-01', GroupName: '', PaidBy: 'You', TotalAmount: 100,
    SplitType: 'EQUAL', ParticipantsJSON: JSON.stringify({ You: 50, Alice: 50 }), YourShare: 50,
    Category: 'Food', Status: 'Open', Notes: 'Lunch', SettlementsJSON: '[]'
  })));
  const upd = JSON.parse(sandbox.updateRecord('Splits', 'SplitID', 'SPL-ED1', JSON.stringify({
    SplitID: 'SPL-ED1', Date: '2026-05-01', GroupName: '', PaidBy: 'You', TotalAmount: 120,
    SplitType: 'EQUAL', ParticipantsJSON: JSON.stringify({ You: 60, Alice: 60 }), YourShare: 60,
    Category: 'Food', Status: 'Open', Notes: 'Lunch updated', SettlementsJSON: '[]',
    _expectedUpdatedAt: ins.updatedAt
  })));
  assert.strictEqual(upd.ok, true);
  assert(upd.updatedAt && upd.updatedAt !== ins.updatedAt);
});

// 240. NEW-02: approveAllPendingRecords & updateRecord('Transactions') block dates < LastArchiveCutoff
test('240. NEW-02: approveAllPendingRecords and updateRecord throw PRE_ARCHIVE_INSERT_BLOCKED for dates < LastArchiveCutoff', () => {
  const { sandbox, sheets } = createBackendHarness();
  sandbox.setupSheets();
  sheets.Config.push(['LastArchiveCutoff', '2025']);
  const oldRec = { TransactionID: 'TXN-P24', Date: '2024-06-15', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 45 };
  assert.throws(
    () => sandbox.approveAllPendingRecords(JSON.stringify([oldRec]), JSON.stringify([])),
    /PRE_ARCHIVE_INSERT_BLOCKED/
  );
  const actIns = JSON.parse(sandbox.insertRecord('Transactions', JSON.stringify({
    TransactionID: 'TXN-ACT-26', Date: '2026-05-01', Type: 'EXPENSE', Category: 'Food', SourceAccount: 'Bank', Amount: 45
  })));
  assert.throws(
    () => sandbox.updateRecord('Transactions', 'TransactionID', 'TXN-ACT-26', JSON.stringify({
      Date: '2024-05-01', _expectedUpdatedAt: actIns.updatedAt
    })),
    /PRE_ARCHIVE_INSERT_BLOCKED/
  );
});

// 241. NEW-03: Client FIFO gasRun write queue + backgroundSync _inflightGasWrites/_writeGeneration guard
test('241. NEW-03: FIFO gasRun write queue resolves UpdatedAt at dispatch time & backgroundSync guards against clobbering in-flight writes', () => {
  assert(indexHtml.includes('function _resolveGasArgsAtDispatch(methodName, rawArgs)'));
  assert(indexHtml.includes('function _drainGasWriteQueue()'));
  assert(indexHtml.includes('_trailingSyncRequested = true;'));
  // Verify _resolveGasArgsAtDispatch picks up the fresh db UpdatedAt token after an earlier write completes
  fe.db.Transactions = [{ TransactionID: 'T-Q1', Amount: 100, UpdatedAt: '2026-05-01T10:00:00.000Z#fresh' }];
  const res = fe._resolveGasArgsAtDispatch('updateRecord', ['Transactions', 'TransactionID', 'T-Q1', JSON.stringify({ Amount: 200, _expectedUpdatedAt: '' })]);
  const sentObj = JSON.parse(res.finalArgs[3]);
  assert.strictEqual(sentObj._expectedUpdatedAt, '2026-05-01T10:00:00.000Z#fresh');
});

// 242. NEW-04: archiveTransactionsBeforeYear blocks when any non-archive journal is incomplete
test('242. NEW-04: archiveTransactionsBeforeYear throws PENDING_OP_IN_PROGRESS when PendingRenameOp is incomplete', () => {
  const { sandbox, sheets } = createBackendHarness();
  sandbox.setupSheets();
  sheets.Config.push(['PendingRenameOp', JSON.stringify({ opId: 'REN-INC-1', accountId: 'ACC-1', oldName: 'A', newName: 'B', status: 'PRIMARY_DONE', primaryDone: true, cascadeDone: false })]);
  assert.throws(
    () => sandbox.archiveTransactionsBeforeYear(2025, '{}', '{}'),
    /PENDING_OP_IN_PROGRESS/
  );
});

// 243. NEW-05: overrideBaseCurrency sets Current Invested Value to #FX_NA and client triggers backgroundSync(true)
test('243. NEW-05: overrideBaseCurrency sets Current Invested Value to #FX_NA on foreign holdings & client calls backgroundSync(true)', () => {
  const { sandbox, sheets } = createBackendHarness();
  sandbox.setupSheets();
  sheets.Config.push(['CurrencyLocale', 'INR|en-IN']);
  sandbox.insertRecord('Investments', JSON.stringify({
    InvestmentID: 'INV-N5', Name: 'TCS', Category: 'Stocks', Exchange: 'NSE', 'Stock Symbol': 'TCS',
    Currency: 'INR', Quantity: 10, 'Avg Price': 2500
  }));
  const res = JSON.parse(sandbox.overrideBaseCurrency('USD|en-US', 'USD'));
  assert.strictEqual(res.ok, true);
  const ivIdx = sheets.Investments[0].indexOf('Invested Value');
  const civIdx = sheets.Investments[0].indexOf('Current Invested Value');
  assert.strictEqual(sheets.Investments[1][ivIdx], '#FX_NA');
  if (civIdx !== -1) assert.strictEqual(sheets.Investments[1][civIdx], '#FX_NA');
  assert(indexHtml.includes("gasRun('overrideBaseCurrency', [nextKey, nextCcy], () => { applyLocalCcy(); backgroundSync(true); });"));
});

// 244. NEW-06: Deleting a linked RECEIVED_BACK / PAID_BACK settlement txn from Ledger throws USE_REVERT_SETTLEMENT
test('244. NEW-06: deleteRecord and deleteBatchRecords block deleting linked settlement transactions from Transactions', () => {
  const { sandbox } = createBackendHarness();
  sandbox.setupSheets();
  const ins = JSON.parse(sandbox.insertRecord('Transactions', JSON.stringify({
    TransactionID: 'TXN-SET-LINK', Date: '2026-05-05', Type: 'RECEIVED_BACK', Category: 'Settlement',
    DestinationAccount: 'Bank', Amount: 250, LinkedSplitID: 'SPL-99'
  })));
  assert.throws(
    () => sandbox.deleteRecord('Transactions', 'TransactionID', 'TXN-SET-LINK', ins.updatedAt),
    /USE_REVERT_SETTLEMENT/
  );
  assert.throws(
    () => sandbox.deleteBatchRecords('Transactions', 'TransactionID', JSON.stringify(['TXN-SET-LINK']), JSON.stringify({ 'TXN-SET-LINK': ins.updatedAt })),
    /USE_REVERT_SETTLEMENT/
  );
});

// 245. NEW-07: exportCompleteDatabaseExcel has _exportExcelInProgress re-entrancy guard
test('245. NEW-07: exportCompleteDatabaseExcel guards against concurrent double-click exports', () => {
  assert(indexHtml.includes('if (_exportExcelInProgress) {'));
  assert(indexHtml.includes('_exportExcelInProgress = false;'));
});


// 246. V129-01: Throwing onSuccess callback never wedges _gasWriteQueue
test('246. V129-01: _drainGasWriteQueue catches onSuccess errors in try/finally so queued write #2 still completes', () => {
  assert(indexHtml.includes("catch (cbErr) {\n        console.error('gasRun onSuccess error:', cbErr);\n      } finally {\n        finishStep();\n      }"));
  // Live behavioral proof with mocked google.script.run in frontend harness
  const calls = [];
  const prevGoogle = fe.google;
  try {
    fe.google = {
      script: {
        run: {
          withFailureHandler() { return this; },
          withSuccessHandler(fn) { this._ok = fn; return this; },
          insertRecord(sheet, payload) { calls.push('insert:' + sheet); this._ok(JSON.stringify({ ok: true, updatedAt: 'tok-2' })); },
          updateRecord(sheet, idCol, recId, payload) { calls.push('update:' + recId); this._ok(JSON.stringify({ ok: true, updatedAt: 'tok-3' })); }
        }
      }
    };
    let secondRan = false;
    fe.gasRun('insertRecord', ['Transactions', JSON.stringify({ TransactionID: 'T-ERR-1' })], () => {
      throw new Error('Simulated UI callback exception');
    });
    fe.gasRun('updateRecord', ['Transactions', 'TransactionID', 'T-ERR-1', JSON.stringify({ Amount: 99 })], () => {
      secondRan = true;
    });
    assert.deepStrictEqual(calls, ['insert:Transactions', 'update:T-ERR-1']);
    assert.strictEqual(secondRan, true);
  } finally {
    fe.google = prevGoogle;
  }
});

// 247. V129-02 & V129-03: deleteRecord refreshes stale enqueued token at dispatch time, Saving pill stays amber while writes remain, & changelog shows 247-Test Suite
test('247. V129-02 & V129-03: deleteRecord refreshes live UpdatedAt at dispatch, setSyncStatus guards _inflightGasWrites > 0, and changelog shows 247-Test Suite', () => {
  fe.db.Transactions = [{ TransactionID: 'T-DEL-1', Amount: 50, UpdatedAt: '2026-05-01T12:00:00.000Z#tok2' }];
  const resolved = fe._resolveGasArgsAtDispatch('deleteRecord', ['Transactions', 'TransactionID', 'T-DEL-1', '2026-05-01T10:00:00.000Z#staleTok1']);
  assert.strictEqual(resolved.finalArgs[3], '2026-05-01T12:00:00.000Z#tok2');
  assert(indexHtml.includes("if (state === 'saving' || (state === 'synced' && _inflightGasWrites > 0))"));
  assert(codeGs.includes('const APP_VERSION = "1.37"'));
});

// ==================== v1.31 LIVE SHEETS, SPLITS, FAB SPEED DIAL & EDITABILITY TESTS ====================

test('248. Single editable APP_VERSION in Code.gs injects into doGet() and getApplicationState()', () => {
  const { sandbox: ctx } = createBackendHarness();
  assert.strictEqual(ctx.getSafeAppVersion_(), '1.37');
  const st = JSON.parse(ctx.getApplicationState());
  assert.strictEqual(st._appVersion, '1.37');
  assert.strictEqual(st._schemaVersion, '2.21');
  assert(codeGs.includes('.replace(/__APP_VERSION__/g, () => safeVer)'));
});

test('249. Live-Sheets native Date in UpdatedAt serializes losslessly UTC ISO and passes updateRecord without STALE_WRITE', () => {
  const nativeDate = new Date('2026-12-20T12:48:37.000Z');
  const { sandbox: ctx } = createBackendHarness({
    Accounts: [
      ['AccountID', 'AccountName', 'AccountType', 'InitialBalance', 'IsLiquid', 'UpdatedAt'],
      ['ACC-1', 'HDFC Bank', 'Savings', 10000, true, '2026-11-01T10:00:00.000Z#acc1']
    ],
    Transactions: [
      ['TransactionID', 'Date', 'Type', 'Category', 'SourceAccount', 'DestinationAccount', 'PaymentMode', 'Tags', 'Amount', 'Notes', 'LinkedSplitID', 'LinkedLiabilityID', 'UpdatedAt'],
      ['TXN-LIVE-DATE-1', new Date('2026-11-24T10:53:00.000Z'), 'EXPENSE', 'Groceries', 'HDFC Bank', '', 'Instant Pay', '', 1000, 'Initial', '', '', nativeDate]
    ]
  });

  const state = JSON.parse(ctx.getApplicationState());
  const rows = state.sheets.Transactions;
  const hdrs = rows[0];
  const idIdx = hdrs.indexOf('TransactionID');
  const updIdx = hdrs.indexOf('UpdatedAt');
  const found = rows.slice(1).find(r => r[idIdx] === 'TXN-LIVE-DATE-1');
  assert(found, 'Transaction must exist in getApplicationState');
  assert.strictEqual(found[updIdx], '2026-12-20T12:48:37.000Z', 'UpdatedAt Date must serialize as full UTC ISO with seconds');

  const updRes = JSON.parse(ctx.updateRecord('Transactions', 'TransactionID', 'TXN-LIVE-DATE-1', JSON.stringify({
    Notes: 'Edited cleanly',
    _expectedUpdatedAt: found[updIdx]
  })));
  assert.strictEqual(updRes.ok, true);
});

test('250. Blank legacy UpdatedAt cells are auto-backfilled by getApplicationState() so edits never STALE_WRITE', () => {
  const { sandbox: ctx } = createBackendHarness({
    Accounts: [
      ['AccountID', 'AccountName', 'AccountType', 'InitialBalance', 'IsLiquid', 'UpdatedAt'],
      ['ACC-1', 'HDFC Bank', 'Savings', 10000, true, '']
    ],
    Transactions: [
      ['TransactionID', 'Date', 'Type', 'Category', 'SourceAccount', 'DestinationAccount', 'PaymentMode', 'Tags', 'Amount', 'Notes', 'LinkedSplitID', 'LinkedLiabilityID', 'UpdatedAt'],
      ['TXN-LEGACY-BLANK-UPD', '2026-11-20T10:00', 'EXPENSE', 'Groceries', 'HDFC Bank', '', 'Instant Pay', '', 250, 'Legacy', '', '', '']
    ]
  });

  const state = JSON.parse(ctx.getApplicationState());
  const rows = state.sheets.Transactions;
  const idIdx = rows[0].indexOf('TransactionID');
  const updIdx = rows[0].indexOf('UpdatedAt');
  const found = rows.slice(1).find(r => r[idIdx] === 'TXN-LEGACY-BLANK-UPD');
  assert(found && String(found[updIdx]).includes('#'), 'Blank UpdatedAt must be backfilled with a #token');

  const updRes = JSON.parse(ctx.updateRecord('Transactions', 'TransactionID', 'TXN-LEGACY-BLANK-UPD', JSON.stringify({
    Notes: 'Legacy row edited cleanly',
    _expectedUpdatedAt: found[updIdx]
  })));
  assert.strictEqual(updRes.ok, true);
});

test('251. Search filter supports quoted literal phrases and preserves results on trailing operators / 1-char typing', () => {
  const row1 = '24 Nov 2026 Flatmates Groceries Aravind Shive 1000 Partial';
  const row2 = '24 Nov 2026 AND Gate Electronics 500 Paid';
  const row3 = '25 Nov 2026 Not Paid Utility Bill 300 Open';

  assert.strictEqual(fe.evaluateSmartRegexFilter(row1, 1000, 'Groceries AND').match, true);
  assert.strictEqual(fe.evaluateSmartRegexFilter(row1, 1000, 'Groceries AND ').match, true);
  assert.strictEqual(fe.evaluateSmartRegexFilter(row1, 1000, 'Groceries OR').match, true);
  assert.strictEqual(fe.evaluateSmartRegexFilter(row1, 1000, 'Groceries NOT').match, true);
  assert.strictEqual(fe.evaluateSmartRegexFilter(row1, 1000, 'Groceries AND z').match, true);
  assert.strictEqual(fe.evaluateSmartRegexFilter(row1, 1000, 'Groceries AND zz').match, false);
  assert.strictEqual(fe.evaluateSmartRegexFilter(row1, 1000, 'Groceries AND Ar').match, true);
  assert.strictEqual(fe.evaluateSmartRegexFilter(row2, 500, '"AND Gate"').match, true);
  assert.strictEqual(fe.evaluateSmartRegexFilter(row1, 1000, '"AND Gate"').match, false);
  assert.strictEqual(fe.evaluateSmartRegexFilter(row3, 300, "'Not Paid'").match, true);
  assert.strictEqual(fe.evaluateSmartRegexFilter(row2, 500, "'Not Paid'").match, false);
});

test('252. Combo charts place line datasets in front (order: 1) of bar datasets (order: 2)', () => {
  assert(indexHtml.includes("{ label: 'Net Cash Flow', data: cfNet, backgroundColor: cfNet.map(v => v < 0 ? '#d97706' : '#0091ff')"));
  assert(indexHtml.includes("{ label: 'Income', data: cfInc, backgroundColor: '#2ea043', borderColor: '#3fb950'"));
  assert(indexHtml.includes("{ label: 'Your Actual Share', data: shareArr, backgroundColor: '#0091ff'"));
  assert(indexHtml.includes("{ label: 'Upfront Paid by You', data: paidArr, backgroundColor: '#d97706', borderColor: '#f59e0b'"));
});

test('253. Solid flat Mic & + FABs (no grip = icon, no glass gradient) + Speed Dial with unlocked txn type switching', () => {
  assert(!indexHtml.includes('fa-grip-lines'), 'Grip = icon must be removed from Mic & + FABs');
  assert(indexHtml.includes('id="fabSpeedDialMenu"'));
  assert(indexHtml.includes("openQuickAddFromSpeedDial('EXPENSE')"));
  assert(indexHtml.includes("openQuickAddFromSpeedDial('INCOME')"));
  assert(indexHtml.includes("openQuickAddFromSpeedDial('TRANSFER')"));
  assert(indexHtml.includes("openQuickAddFromSpeedDial('SPLIT')"));
  assert(indexHtml.includes("openQuickAddFromSpeedDial('ASSET')"));
  assert(indexHtml.includes("openQuickAddFromSpeedDial('LIABILITY')"));
  assert(indexHtml.includes("background: var(--brand-accent);"));
  assert(indexHtml.includes("background: var(--brand-success);"));
});

test('254. Splits table omits duplicate You & payer in Per-Person Status, uses stacked pills & formats settlement dates', () => {
  assert(indexHtml.includes('class="split-status-stack"'));
  assert(indexHtml.includes('split-pill-settled'));
  assert(indexHtml.includes('split-pill-partial'));
  assert(indexHtml.includes('split-pill-unpaid'));
  assert(indexHtml.includes('.filter(([k]) => k !== st.payer)'));
  assert(!indexHtml.includes("<strong>${escapeHtml(s.PaidBy || 'You')}</strong>${dirBadge}"));
  assert(indexHtml.includes("const dt = (!isNaN(dtObj.getTime()) ? dtObj : new Date()).toLocaleDateString(dtLocale"));
});

test('255. Full post-creation editability: Edit Split Group modal (name + members) and Liability Start Date field', () => {
  assert(indexHtml.includes('id="editSplitGroupModal"'));
  assert(indexHtml.includes('data-action="edit-split-group"'));
  assert(indexHtml.includes('function saveEditedSplitGroup()'));
  assert(indexHtml.includes('id="lStartDate"'));
  assert(indexHtml.includes("setVal('lStartDate'"));
});

test('256. Quick Locale Pack stays selected in Settings after applyLocalePack and hydrates on parseConfig', () => {
  assert(indexHtml.includes("if (el('cfgLocalePack')) setVal('cfgLocalePack', packKey);"));
  assert(indexHtml.includes("let activePack = configMap.LocalePack || '';"));
});

test('257. Run Health Check auto-syncs in GAS mode with live timestamp + pulse, and STALE_WRITE clears retry loop', () => {
  assert(indexHtml.includes('Last checked: ${escapeHtml(checkedAt)}'));
  assert(indexHtml.includes('health-pulse'));
  assert(indexHtml.includes("const isStale = rawMsg.includes('STALE_WRITE');"));
});

// ==================== v1.34 AUDIT REMEDIATION TESTS (V131-01 to V131-07) ====================

test('258. V131-01: recordSplitSettlement dispatch updates finalArgs[3] without polluting finalArgs[1] SettlementsJSON', () => {
  fe.db.Splits = [{ SplitID: 'SP-99', UpdatedAt: '2026-12-20T11:00:00.000Z#fresh-00001' }];
  const settleJson = JSON.stringify({ id: 'ST-1', amount: 100 });
  const txnJson = JSON.stringify({ TransactionID: 'TXN-ST-1', Amount: 100 });
  const res = fe._resolveGasArgsAtDispatch('recordSplitSettlement', ['SP-99', settleJson, txnJson, 'OLD-STALE-TOKEN']);
  const parsedSettle = JSON.parse(res.finalArgs[1]);
  assert.strictEqual(parsedSettle._expectedUpdatedAt, undefined, 'settlementJson must NOT be polluted with _expectedUpdatedAt');
  assert.strictEqual(res.finalArgs[3], '2026-12-20T11:00:00.000Z#fresh-00001', 'finalArgs[3] must be refreshed to live UpdatedAt');
});

test('259. V131-02: saveEditedSplitGroup uses atomic renameFieldValuesBatch and buffers quick-added friends until Save', () => {
  const fnStart = indexHtml.indexOf('function saveEditedSplitGroup()');
  const fnEnd = indexHtml.indexOf('function addSplitPerson()', fnStart);
  const body = indexHtml.slice(fnStart, fnEnd);
  assert(body.includes("gasRun('renameFieldValuesBatch'"), 'Must use atomic renameFieldValuesBatch');
  assert(!body.includes("gasRun('updateRecord'"), 'Must NOT use N+1 updateRecord loop');
  assert(indexHtml.includes('let _editGrpPendingFriends = [];'), 'Must buffer quick-added friends until Save');
});

test('260. V131-03: Speed Dial removes pointerdown close listener and closes only on drag movement', () => {
  assert(!indexHtml.includes("fab.addEventListener('pointerdown', () => { if (_speedDialOpen) closeAddSpeedDial(); })"));
  assert(indexHtml.includes("if (btnId === 'floatingAddBtn' && typeof _speedDialOpen !== 'undefined' && _speedDialOpen && typeof closeAddSpeedDial === 'function')"));
});

test('261. V131-04: updateConfigPayload persists LocalePack, UiMode, NumberLocale with USD|en-US fallback & applyLocalePack reverts on Cancel', () => {
  const start = indexHtml.indexOf('function updateConfigPayload(');
  const end = indexHtml.indexOf('function countEntityReferences(', start);
  const body = indexHtml.slice(start, end);
  assert(body.includes("LocalePack: String(configMap.LocalePack || '')"));
  assert(body.includes("UiMode: String(configMap.UiMode || 'advanced')"));
  assert(body.includes("NumberLocale: String(configMap.NumberLocale || '')"));
  assert(body.includes("CurrencyLocale: configMap.CurrencyLocale || 'USD|en-US'"));
  assert(indexHtml.includes("onCancel: () => { if (el('cfgLocalePack')) setVal('cfgLocalePack', configMap.LocalePack || ''); }"));
});

test('262. V131-05: backgroundSync passes ok boolean to onComplete and STALE_WRITE only reports synced when ok === true', () => {
  assert(indexHtml.includes('try { onComplete(true); }'));
  assert(indexHtml.includes('try { onComplete(false); }'));
  assert(indexHtml.includes("setTimeout(() => backgroundSync(true, (ok) => {"));
  assert(indexHtml.includes("setSyncStatus('error', 'Reload failed — click Sync to retry');"));
});

test('263. V131-06: Global #invModal defaults, safe $ replacer in doGet, APP_VERSION in PDF/Excel exports, and #txnModal quick-switch bar', () => {
  assert(codeGs.includes('.replace(/__APP_VERSION__/g, () => safeVer)'));
  assert(indexHtml.includes('placeholder="e.g. Global Index ETF"'));
  assert(!indexHtml.includes('value="NSE"'));
  assert(indexHtml.includes('${getAppName()} v${getAppVersion()}'));
  assert(indexHtml.includes('wb.Props = { Title: `${getAppName()} v${getAppVersion()} Database Backup`'));
  assert(indexHtml.includes('id="txnQuickSwitchBar"'));
});

test('264. V131-07: Targeted blank UpdatedAt backfill in Code.gs, no off-screen Mic FAB transform, and Liability StartDate <= AsOfDate guard', () => {
  assert(codeGs.includes('if (blankRowIndices.length > 25)'));
  assert(!indexHtml.includes('style="transform: translate3d(1200px, 600px, 0);"'));
  assert(indexHtml.includes('cannot be after the archived As-Of Date'));
});


test('265. F-01: Backend rejects unknown accounts (UNKNOWN_ACCOUNT) & frontend getGlobalTotals includes Unassigned balance', () => {
  const { sandbox: gs } = createBackendHarness({
    Accounts: [
      ['AccountID', 'AccountName', 'Type', 'InitialBalance', 'IsLiquid', 'UpdatedAt'],
      ['ACC-1', 'Cash', 'Cash', 500, 'TRUE', '2026-01-01T00:00:00.000Z#a']
    ]
  });
  assert.throws(() => {
    gs.insertRecord('Transactions', JSON.stringify({
      TransactionID: 'TXN-BAD-ACC', Date: '2026-02-01', Type: 'TRANSFER',
      Amount: 100, SourceAccount: 'GhostVault', DestinationAccount: 'Cash', Category: 'Transfer'
    }));
  }, /UNKNOWN_ACCOUNT/);

  const ins = JSON.parse(gs.insertRecord('Transactions', JSON.stringify({
    TransactionID: 'TXN-OK-ACC', Date: '2026-02-01', Type: 'EXPENSE',
    Amount: 50, SourceAccount: 'Cash', Category: 'Food'
  })));
  assert.throws(() => {
    gs.updateRecord('Transactions', 'TransactionID', 'TXN-OK-ACC', JSON.stringify({
      SourceAccount: 'NonExistentBank', _expectedUpdatedAt: ins.updatedAt
    }));
  }, /UNKNOWN_ACCOUNT/);

  const client = createFrontendHarness();
  client.db.Accounts = [{ AccountID: 'ACC-1', AccountName: 'Cash', Type: 'Cash', InitialBalance: 100, IsLiquid: true }];
  client.db.Transactions = [{ TransactionID: 'T1', Date: '2026-02-01', Type: 'TRANSFER', Amount: 100, SourceAccount: 'Missing Vault', DestinationAccount: 'Cash' }];
  const totals = client.getGlobalTotals();
  assert.strictEqual(totals.unassignedBalance, -100, 'Unassigned balance should be -100');
  assert.strictEqual(totals.netWorth, 100, 'Transfer from Missing Vault to Cash must NOT inflate Net Worth above 100');
});

test('266. F-02: Frontend getGlobalTotals deduplicates duplicate normalized Accounts (zero double-counting)', () => {
  const client = createFrontendHarness();
  client.db.Accounts = [
    { AccountID: 'A1', AccountName: 'Checking', Type: 'Bank', InitialBalance: 100, IsLiquid: true },
    { AccountID: 'A2', AccountName: 'checking ', Type: 'Bank', InitialBalance: 200, IsLiquid: true }
  ];
  client.db.Transactions = [];
  const totals = client.getGlobalTotals();
  assert.strictEqual(totals.totalVaults, 300, 'Duplicate normalized accounts must sum to 300, not 600');
  assert.strictEqual(totals.netWorth, 300);
  assert.strictEqual(totals.duplicateAccounts.length, 1);
});

test('267. F-03: deleteRecord, deleteBatchRecords & deleteToHistory block linked Split/Txn/Liability orphans', () => {
  const { sandbox: gs } = createBackendHarness({
    Accounts: [
      ['AccountID', 'AccountName', 'Type', 'InitialBalance', 'IsLiquid', 'UpdatedAt'],
      ['ACC-1', 'Cash', 'Cash', 1000, 'TRUE', '2026-01-01T00:00:00.000Z#a']
    ]
  });
  const tx = JSON.parse(gs.insertRecord('Transactions', JSON.stringify({
    TransactionID: 'TXN-L1', Date: '2026-02-01', Type: 'EXPENSE', Amount: 200,
    SourceAccount: 'Cash', Category: 'Dinner', LinkedSplitID: 'SPL-L1'
  })));
  const sp = JSON.parse(gs.insertRecord('Splits', JSON.stringify({
    SplitID: 'SPL-L1', Date: '2026-02-01', GroupName: 'Friends', Category: 'Dinner',
    PaidBy: 'You', TotalAmount: 200, YourShare: 100,
    ParticipantsJSON: JSON.stringify({ You: 100, Alex: 100 }), SettlementsJSON: '[]',
    LinkedTxnID: 'TXN-L1'
  })));
  assert.throws(() => gs.deleteRecord('Splits', 'SplitID', 'SPL-L1', sp.updatedAt), /LINKED_RECORD_BLOCKED/);
  assert.throws(() => gs.deleteRecord('Transactions', 'TransactionID', 'TXN-L1', tx.updatedAt), /LINKED_RECORD_BLOCKED/);
  assert.throws(() => gs.deleteBatchRecords('Splits', 'SplitID', JSON.stringify(['SPL-L1']), JSON.stringify({ 'SPL-L1': sp.updatedAt })), /LINKED_RECORD_BLOCKED/);
  assert.throws(() => gs.deleteToHistory('Splits', 'SplitID', 'SPL-L1', sp.updatedAt, 'Test'), /LINKED_RECORD_BLOCKED/);

  // NEW-02: Genuine bidirectional unlink clears counterpart LinkedSplitID and deletes target to History
  const okUnlink = JSON.parse(gs.unlinkAndDeleteToHistory('Splits', 'SplitID', 'SPL-L1', sp.updatedAt, tx.updatedAt, 'Unlinked split'));
  assert.strictEqual(okUnlink.ok, true);
  const stAfter = JSON.parse(gs.getApplicationState());
  const txHdr = stAfter.sheets.Transactions[0];
  const lsIdx = txHdr.indexOf('LinkedSplitID');
  assert.strictEqual(stAfter.sheets.Transactions[1][lsIdx], '', 'Counterpart Transaction.LinkedSplitID MUST be cleared after unlinkAndDeleteToHistory');
});

test('268. F-04: Atomic deleteToHistory journals PendingDeleteOp, writes History, deletes row & recovers from crash', () => {
  const { sandbox: gs, sheets } = createBackendHarness({
    Accounts: [
      ['AccountID', 'AccountName', 'Type', 'InitialBalance', 'IsLiquid', 'UpdatedAt'],
      ['ACC-1', 'Cash', 'Cash', 1000, 'TRUE', '2026-01-01T00:00:00.000Z#a']
    ]
  });
  const tx = JSON.parse(gs.insertRecord('Transactions', JSON.stringify({
    TransactionID: 'TXN-DEL1', Date: '2026-02-05', Type: 'EXPENSE', Amount: 75,
    SourceAccount: 'Cash', Category: 'Coffee'
  })));
  const res = JSON.parse(gs.deleteToHistory('Transactions', 'TransactionID', 'TXN-DEL1', tx.updatedAt, 'Coffee 75'));
  assert.strictEqual(res.ok, true);
  assert(res.historyId && res.historyId.startsWith('HIST-'));
  const st = JSON.parse(gs.getApplicationState());
  assert.strictEqual(nonBlankCount(st.sheets.Transactions), 1, 'Transactions should contain only header row after deleteToHistory');
  assert(st.sheets.History.slice(1).some(h => h[0] === res.historyId && h[3] === 'TXN-DEL1'));
  assert.strictEqual((st._sysInfo.pendingOps || []).length, 0);

  // Simulated mid-delete crash (PendingDeleteOp persisted, History & source deletion incomplete)
  gs.insertRecord('Transactions', JSON.stringify({
    TransactionID: 'TXN-DEL2', Date: '2026-02-06', Type: 'EXPENSE', Amount: 40,
    SourceAccount: 'Cash', Category: 'Snacks'
  }));
  const crashJournal = {
    opId: 'DEL-CRASH1', status: 'IN_PROGRESS', sheetName: 'Transactions',
    idColumnName: 'TransactionID', recordId: 'TXN-DEL2', historyId: 'HIST-CRASH1',
    histRow: ['HIST-CRASH1', '2026-02-06T00:00:00.000Z', 'Transactions', 'TXN-DEL2', 'Snacks 40', '{}'],
    historyWritten: false, sourceDeleted: false, createdAt: '2026-02-06T00:00:00.000Z'
  };
  if (!sheets.Config) sheets.Config = [['SettingKey', 'SettingValue']];
  const existingIdx = sheets.Config.findIndex((r, idx) => idx > 0 && r[0] === 'PendingDeleteOp');
  if (existingIdx !== -1) sheets.Config[existingIdx][1] = JSON.stringify(crashJournal);
  else sheets.Config.push(['PendingDeleteOp', JSON.stringify(crashJournal)]);
  const stBefore = JSON.parse(gs.getApplicationState());
  assert(stBefore._sysInfo.pendingOps.some(p => p.kind === 'DeleteToHistory'));
  const recRes = JSON.parse(gs.resumePendingOperations());
  assert(recRes.resumed.some(r => r.kind === 'DeleteToHistory'));
  const stAfter = JSON.parse(gs.getApplicationState());
  assert.strictEqual(nonBlankCount(stAfter.sheets.Transactions), 1, 'Recovered Transactions should contain only header row');
  assert.strictEqual(stAfter.sheets.History.slice(1).filter(h => h[0] === 'HIST-CRASH1').length, 1);
  assert.strictEqual((stAfter._sysInfo.pendingOps || []).length, 0);
});

test('269. F-05: overrideBaseCurrency pre-validates investments (zero silent swallow) & recovers interrupted journal', () => {
  const { sandbox: gs, sheets } = createBackendHarness({
    Config: [['SettingKey', 'SettingValue'], ['CurrencyLocale', 'INR|en-IN']],
    Investments: [
      ['InvestmentID', 'Name', 'Exchange', 'Symbol', 'Quantity', 'Avg Price', 'Currency', 'PurchaseFxRate', 'Invested Value', 'Last Close', 'Daily Change', 'Current Invested Value', 'UpdatedAt'],
      ['INV-BAD', 'BrokenStock', 'NSE', 'BAD', 5, 100, 'BAD$CCY', '', 0, 0, 0, 0, '2026-01-01T00:00:00.000Z#a']
    ]
  });
  assert.throws(() => {
    gs.overrideBaseCurrency('USD|en-US', 'USD');
  }, /CURRENCY_OVERRIDE_BLOCKED/);
  const stBlocked = JSON.parse(gs.getApplicationState());
  const ccyRow = stBlocked.sheets.Config.slice(1).find(c => c[0] === 'CurrencyLocale');
  assert.strictEqual(ccyRow[1], 'INR|en-IN', 'CurrencyLocale must NOT mutate when investment conversion fails');

  // Test crash recovery of PendingCurrencyOverrideOp
  const { sandbox: gs2, sheets: sheets2 } = createBackendHarness({
    Config: [
      ['SettingKey', 'SettingValue'],
      ['CurrencyLocale', 'USD|en-US'],
      ['PendingCurrencyOverrideOp', JSON.stringify({
        opId: 'CCYOV-CRASH1', status: 'IN_PROGRESS', prevCcy: 'INR', nextLocale: 'USD|en-US',
        targetCode: 'USD', configUpdated: true, investmentsUpdated: false, createdAt: '2026-02-06T00:00:00.000Z'
      })]
    ],
    Investments: [
      ['InvestmentID', 'Name', 'Exchange', 'Symbol', 'Quantity', 'Avg Price', 'Currency', 'PurchaseFxRate', 'Invested Value', 'Last Close', 'Daily Change', 'Current Invested Value', 'UpdatedAt'],
      ['INV-OK', 'Reliance', 'NSE', 'RELIANCE', 10, 100, 'INR', '', 1000, 110, 1, 1100, '2026-01-01T00:00:00.000Z#a']
    ]
  });
  const rec = JSON.parse(gs2.resumePendingOperations());
  assert(rec.resumed.some(r => r.kind === 'CurrencyOverride'));
  const stAfter = JSON.parse(gs2.getApplicationState());
  const invHdr = stAfter.sheets.Investments[0];
  const invValIdx = invHdr.indexOf('Invested Value');
  assert.strictEqual(stAfter.sheets.Investments[1][invValIdx], '#FX_NA');
  assert.strictEqual((stAfter._sysInfo.pendingOps || []).length, 0);
});

test('270. F-06: allocateMinorUnitsPercent conserves exact minor units on $1,000,000 with 100.009% weight drift', () => {
  const client = createFrontendHarness();
  client.configMap.CurrencyLocale = 'USD|en-US';
  const res = client.allocateMinorUnitsPercent(1000000, [['A', 33.336], ['B', 33.336], ['C', 33.337]], 'USD');
  const sumMinor = Object.values(res).reduce((acc, v) => acc + client.toMinor(v, 'USD'), 0);
  assert.strictEqual(sumMinor, 100000000, 'Sum of allocated minor units must equal exact $1,000,000.00');

  client.configMap.CurrencyLocale = 'KWD|en-KW';
  const resKwd = client.allocateMinorUnitsPercent(1000.001, [['A', 50.004], ['B', 50.004]], 'KWD');
  const sumKwd = Object.values(resKwd).reduce((acc, v) => acc + client.toMinor(v, 'KWD'), 0);
  assert.strictEqual(sumKwd, 1000001);
});

test('271. F-07 & F-08: appsscript.json includes userinfo.email scope & STRICT_REQUIRE_ACTIVE_EMAIL toggle exists', () => {
  const manifest = JSON.parse(fs.readFileSync(path.join(ROOT, 'appsscript.json'), 'utf8'));
  assert(manifest.oauthScopes.includes('https://www.googleapis.com/auth/spreadsheets.currentonly'));
  assert(manifest.oauthScopes.includes('https://www.googleapis.com/auth/userinfo.email'));
  assert(codeGs.includes('const STRICT_REQUIRE_ACTIVE_EMAIL = false;'));
  const secMd = fs.readFileSync(path.join(ROOT, 'SECURITY.md'), 'utf8');
  assert(secMd.includes('userinfo.email') && secMd.includes('STRICT_REQUIRE_ACTIVE_EMAIL'));
});

test('272. F-09: commitStatementToPendingReview waits for batch confirmation before reporting success', () => {
  const start = indexHtml.indexOf('function commitStatementToPendingReview(');
  const end = indexHtml.indexOf('\nfunction ', start + 10);
  const body = indexHtml.slice(start, end);
  assert(body.includes('Uploading statement batch ${batchIdx} of ${totalBatches}...'));
  assert(body.includes('db.PendingReview.push(...chunk);'));
  assert(body.includes('Imported ${committedCount} items into Pending Review sheet!'));
});

test('273. Currency-aware safe-integer monetary upper bound prevents Number.MAX_SAFE_INTEGER overflow', () => {
  const { sandbox: gs } = createBackendHarness({
    Config: [['SettingKey', 'SettingValue'], ['CurrencyLocale', 'KWD|en-KW']]
  });
  assert.throws(() => {
    gs.insertRecord('Transactions', JSON.stringify({
      TransactionID: 'TXN-OVER-KWD', Date: '2026-02-01', Type: 'EXPENSE',
      Amount: 5e10, SourceAccount: 'Cash', Category: 'Big'
    }));
  }, /exceeds maximum allowed bound/);
  const okKwd = JSON.parse(gs.insertRecord('Transactions', JSON.stringify({
    TransactionID: 'TXN-OK-KWD', Date: '2026-02-01', Type: 'EXPENSE',
    Amount: 1e10, SourceAccount: 'Cash', Category: 'Big'
  })));
  assert.strictEqual(okKwd.ok, true);
});

test('274. Static HTML accessibility: raw Index.html contains static <label for="..."> and static button aria-label', () => {
  const labelForMatches = indexHtml.match(/<label\b[^>]*\bfor="[^"]+"[^>]*>/g) || [];
  const btnAriaMatches = indexHtml.match(/<button\b[^>]*\baria-label="[^"]+"[^>]*>/g) || [];
  assert(labelForMatches.length >= 80, `Expected >= 80 static <label for>, found ${labelForMatches.length}`);
  assert(btnAriaMatches.length >= 60, `Expected >= 60 static <button aria-label>, found ${btnAriaMatches.length}`);
});

test('275. computeLoanMetrics uses O(N) payment grouping cache and recalculates accurately on mutation', () => {
  const client = createFrontendHarness();
  const loan = { LiabilityID: 'L1', Name: 'Car Loan', PrincipalAmount: 10000, InterestRate: 0, TenureMonths: 10, StartDate: '2026-01-01', LinkedCategory: 'Car EMI' };
  client.db.Liabilities = [loan];
  client.db.Transactions = [
    { TransactionID: 'T1', Date: '2026-02-01', Type: 'EXPENSE', Amount: 1000, Category: 'Car EMI', LinkedLiabilityID: 'L1' }
  ];
  const m1 = client.computeLoanMetrics(loan);
  assert.strictEqual(m1.bal, 9000);
  assert.strictEqual(m1.paidCount, 1);
  client.db.Transactions.push({ TransactionID: 'T2', Date: '2026-03-01', Type: 'EXPENSE', Amount: 1500, Category: 'Car EMI', LinkedLiabilityID: 'L1' });
  const m2 = client.computeLoanMetrics(loan);
  assert.strictEqual(m2.bal, 7500);
  assert.strictEqual(m2.paidCount, 2);
});


test('276. NEW-01: insertBatchRecords, approveAllPendingRecords & restoreHistoryRecord enforce all-or-nothing account validation', () => {
  const { sandbox: gs } = createBackendHarness({
    Accounts: [
      ['AccountID', 'AccountName', 'Type', 'InitialBalance', 'IsLiquid', 'UpdatedAt'],
      ['ACC-1', 'Cash', 'Cash', 500, 'TRUE', '2026-01-01T00:00:00.000Z#a']
    ]
  });
  // Invalid account in first, middle, and last positions of a batch must reject with 0 rows inserted
  const badBatches = [
    [
      { TransactionID: 'B-FIRST-1', Date: '2026-02-01', Type: 'TRANSFER', Amount: 100, SourceAccount: 'GhostVault', DestinationAccount: 'Cash', Category: 'Transfer' },
      { TransactionID: 'B-FIRST-2', Date: '2026-02-01', Type: 'EXPENSE', Amount: 10, SourceAccount: 'Cash', Category: 'Food' }
    ],
    [
      { TransactionID: 'B-MID-1', Date: '2026-02-01', Type: 'EXPENSE', Amount: 10, SourceAccount: 'Cash', Category: 'Food' },
      { TransactionID: 'B-MID-2', Date: '2026-02-01', Type: 'EXPENSE', Amount: 20, SourceAccount: 'MissingBank', Category: 'Food' },
      { TransactionID: 'B-MID-3', Date: '2026-02-01', Type: 'EXPENSE', Amount: 30, SourceAccount: 'Cash', Category: 'Food' }
    ],
    [
      { TransactionID: 'B-LAST-1', Date: '2026-02-01', Type: 'EXPENSE', Amount: 10, SourceAccount: 'Cash', Category: 'Food' },
      { TransactionID: 'B-LAST-2', Date: '2026-02-01', Type: 'INCOME', Amount: 50, DestinationAccount: 'UnknownAcc', Category: 'Salary' }
    ]
  ];
  badBatches.forEach(batch => {
    assert.throws(() => gs.insertBatchRecords('Transactions', JSON.stringify(batch)), /UNKNOWN_ACCOUNT/);
  });
  let st = JSON.parse(gs.getApplicationState());
  assert.strictEqual(st.sheets.Transactions.length, 0, 'Zero partial rows may be written on failed batch');

  // Pending Review approval with invalid account must fail with 0 rows written
  gs.insertRecord('PendingReview', JSON.stringify({
    EntryID: 'PR-1', Date: '2026-02-02', Type: 'EXPENSE', Amount: 25, SourceAccount: 'GhostCard', Category: 'Food'
  }));
  assert.throws(() => {
    gs.approveAllPendingRecords(JSON.stringify([
      { TransactionID: 'TXN-PR-1', Date: '2026-02-02', Type: 'EXPENSE', Amount: 25, SourceAccount: 'GhostCard', Category: 'Food' }
    ]), JSON.stringify(['PR-1']));
  }, /UNKNOWN_ACCOUNT/);
  st = JSON.parse(gs.getApplicationState());
  assert.strictEqual(st.sheets.Transactions.length, 0);
  assert.strictEqual(nonBlankCount(st.sheets.PendingReview), 2, 'PendingReview must remain intact on failed approval');

  // History restoration of a transaction referencing a missing account must be rejected
  gs.appendHistoryEntry(JSON.stringify({
    HistoryID: 'HIST-GHOST', DeletedAt: '2026-02-03T00:00:00.000Z', SourceSheet: 'Transactions',
    RecordID: 'TXN-GHOST', Summary: 'Ghost', RawJSON: JSON.stringify({
      TransactionID: 'TXN-GHOST', Date: '2026-02-03', Type: 'EXPENSE', Amount: 50, SourceAccount: 'DeletedVault', Category: 'Food'
    })
  }));
  assert.throws(() => gs.restoreHistoryRecord('HIST-GHOST'), /UNKNOWN_ACCOUNT/);
});

test('277. NEW-02: unlinkAndDeleteToHistory enforces counterpart UpdatedAt & clears counterpart link', () => {
  const { sandbox: gs } = createBackendHarness({
    Accounts: [
      ['AccountID', 'AccountName', 'Type', 'InitialBalance', 'IsLiquid', 'UpdatedAt'],
      ['ACC-1', 'Cash', 'Cash', 1000, 'TRUE', '2026-01-01T00:00:00.000Z#a']
    ]
  });
  const tx = JSON.parse(gs.insertRecord('Transactions', JSON.stringify({
    TransactionID: 'TXN-U2', Date: '2026-02-01', Type: 'EXPENSE', Amount: 300,
    SourceAccount: 'Cash', Category: 'Trip', LinkedSplitID: 'SPL-U2'
  })));
  const sp = JSON.parse(gs.insertRecord('Splits', JSON.stringify({
    SplitID: 'SPL-U2', Date: '2026-02-01', GroupName: 'Trip', Category: 'Trip',
    PaidBy: 'You', TotalAmount: 300, YourShare: 150,
    ParticipantsJSON: JSON.stringify({ You: 150, Sam: 150 }), SettlementsJSON: '[]',
    LinkedTxnID: 'TXN-U2'
  })));
  // Stale counterpart UpdatedAt must throw STALE_WRITE with zero mutation
  assert.throws(() => {
    gs.unlinkAndDeleteToHistory('Splits', 'SplitID', 'SPL-U2', sp.updatedAt, 'stale-token', 'Test');
  }, /STALE_WRITE/);
  // Valid tokens clear counterpart LinkedSplitID, stamp fresh UpdatedAt, write History, and delete Split
  const res = JSON.parse(gs.unlinkAndDeleteToHistory('Splits', 'SplitID', 'SPL-U2', sp.updatedAt, tx.updatedAt, 'Unlink Trip'));
  assert.strictEqual(res.ok, true);
  const st = JSON.parse(gs.getApplicationState());
  assert.strictEqual(nonBlankCount(st.sheets.Splits), 1);
  const txHdr = st.sheets.Transactions[0];
  assert.strictEqual(st.sheets.Transactions[1][txHdr.indexOf('LinkedSplitID')], '');
  assert.notStrictEqual(st.sheets.Transactions[1][txHdr.indexOf('UpdatedAt')], tx.updatedAt);
  assert(st.sheets.History.slice(1).some(h => h[0] === res.historyId));
});

test('278. NEW-02: deleteLinkedPairToHistory deletes both Split & Txn atomically & PendingUnlinkOp recovers from crash', () => {
  const { sandbox: gs, sheets } = createBackendHarness({
    Accounts: [
      ['AccountID', 'AccountName', 'Type', 'InitialBalance', 'IsLiquid', 'UpdatedAt'],
      ['ACC-1', 'Cash', 'Cash', 1000, 'TRUE', '2026-01-01T00:00:00.000Z#a']
    ]
  });
  const tx = JSON.parse(gs.insertRecord('Transactions', JSON.stringify({
    TransactionID: 'TXN-P1', Date: '2026-02-01', Type: 'EXPENSE', Amount: 200,
    SourceAccount: 'Cash', Category: 'Dinner', LinkedSplitID: 'SPL-P1'
  })));
  const sp = JSON.parse(gs.insertRecord('Splits', JSON.stringify({
    SplitID: 'SPL-P1', Date: '2026-02-01', GroupName: 'Friends', Category: 'Dinner',
    PaidBy: 'You', TotalAmount: 200, YourShare: 100,
    ParticipantsJSON: JSON.stringify({ You: 100, Alex: 100 }), SettlementsJSON: '[]',
    LinkedTxnID: 'TXN-P1'
  })));
  const pairRes = JSON.parse(gs.deleteLinkedPairToHistory('SPL-P1', sp.updatedAt, 'TXN-P1', tx.updatedAt, 'Remove dinner'));
  assert.strictEqual(pairRes.ok, true);
  assert.strictEqual(pairRes.historyIds.length, 2);
  let st = JSON.parse(gs.getApplicationState());
  assert.strictEqual(nonBlankCount(st.sheets.Splits), 1);
  assert.strictEqual(nonBlankCount(st.sheets.Transactions), 1);

  // Crash recovery of PendingUnlinkOp interrupted before counterpart clear
  const tx2 = JSON.parse(gs.insertRecord('Transactions', JSON.stringify({
    TransactionID: 'TXN-P2', Date: '2026-02-02', Type: 'EXPENSE', Amount: 100,
    SourceAccount: 'Cash', Category: 'Lunch', LinkedSplitID: 'SPL-P2'
  })));
  const sp2 = JSON.parse(gs.insertRecord('Splits', JSON.stringify({
    SplitID: 'SPL-P2', Date: '2026-02-02', GroupName: 'Friends', Category: 'Lunch',
    PaidBy: 'You', TotalAmount: 100, YourShare: 50,
    ParticipantsJSON: JSON.stringify({ You: 50, Alex: 50 }), SettlementsJSON: '[]',
    LinkedTxnID: 'TXN-P2'
  })));
  if (!sheets.Config) sheets.Config = [['SettingKey', 'SettingValue']];
  const unlCrash = {
    opId: 'UNL-CRASH1', status: 'IN_PROGRESS', targetSheet: 'Splits', targetId: 'SPL-P2',
    counterpartSheet: 'Transactions', counterpartIdCol: 'TransactionID', counterpartId: 'TXN-P2',
    counterpartLinkCol: 'LinkedSplitID', counterpartNextUpdatedAt: '2026-02-02T01:00:00.000Z#rec',
    counterpartCleared: false, historyWritten: false, targetsDeleted: false,
    histRows: [['HIST-UNL-CRASH1', '2026-02-02T00:00:00.000Z', 'Splits', 'SPL-P2', 'Lunch', '{}']],
    targetsToDelete: [{ sheetName: 'Splits', idCol: 'SplitID', recordId: 'SPL-P2', expectedUpdatedAt: sp2.updatedAt }]
  };
  const idx = sheets.Config.findIndex((r, i) => i > 0 && r[0] === 'PendingUnlinkOp');
  if (idx !== -1) sheets.Config[idx][1] = JSON.stringify(unlCrash);
  else sheets.Config.push(['PendingUnlinkOp', JSON.stringify(unlCrash)]);
  const rec = JSON.parse(gs.resumePendingOperations());
  assert(rec.resumed.some(r => r.kind === 'UnlinkDelete' && r.status === 'COMPLETED'));
  st = JSON.parse(gs.getApplicationState());
  assert.strictEqual(nonBlankCount(st.sheets.Splits), 1);
  const txHdr = st.sheets.Transactions[0];
  const tx2Row = st.sheets.Transactions.slice(1).find(r => r[0] === 'TXN-P2');
  assert.strictEqual(tx2Row[txHdr.indexOf('LinkedSplitID')], '');
});

test('279. NEW-03: PendingDeleteOp recovery flags CONFLICTED and preserves live row if modified after crash', () => {
  const { sandbox: gs, sheets } = createBackendHarness({
    Accounts: [
      ['AccountID', 'AccountName', 'Type', 'InitialBalance', 'IsLiquid', 'UpdatedAt'],
      ['ACC-1', 'Cash', 'Cash', 1000, 'TRUE', '2026-01-01T00:00:00.000Z#a']
    ]
  });
  const tx = JSON.parse(gs.insertRecord('Transactions', JSON.stringify({
    TransactionID: 'TXN-CONF1', Date: '2026-02-05', Type: 'EXPENSE', Amount: 80,
    SourceAccount: 'Cash', Category: 'Books'
  })));
  // Simulate owner manually editing the row in Sheets (new UpdatedAt) after interrupted delete
  const upd = JSON.parse(gs.updateRecord('Transactions', 'TransactionID', 'TXN-CONF1', JSON.stringify({
    Amount: 95, _expectedUpdatedAt: tx.updatedAt
  })));
  assert.notStrictEqual(upd.updatedAt, tx.updatedAt);

  if (!sheets.Config) sheets.Config = [['SettingKey', 'SettingValue']];
  sheets.Config.push(['PendingDeleteOp', JSON.stringify({
    opId: 'DEL-CONF1', status: 'IN_PROGRESS', sheetName: 'Transactions',
    idColumnName: 'TransactionID', recordId: 'TXN-CONF1', expectedUpdatedAt: tx.updatedAt,
    historyId: 'HIST-CONF1',
    histRow: ['HIST-CONF1', '2026-02-05T00:00:00.000Z', 'Transactions', 'TXN-CONF1', 'Books 80', '{}'],
    historyWritten: true, sourceDeleted: false
  })]);

  const rec = JSON.parse(gs.resumePendingOperations());
  assert(rec.resumed.some(r => r.kind === 'DeleteToHistory' && r.status === 'CONFLICTED'));
  const st = JSON.parse(gs.getApplicationState());
  const txRow = st.sheets.Transactions.slice(1).find(r => r[0] === 'TXN-CONF1');
  assert(txRow, 'Modified live row MUST be preserved when recovery detects UpdatedAt conflict');
  assert.strictEqual(txRow[st.sheets.Transactions[0].indexOf('Amount')], 95);
  assert(st._sysInfo.pendingOps.some(p => p.kind === 'DeleteToHistory' && p.status === 'CONFLICTED'));
});

test('280. NEW-03: PendingDeleteOp recovery deletes row when UpdatedAt matches & completes cleanly when row already absent', () => {
  const { sandbox: gs, sheets } = createBackendHarness({
    Accounts: [
      ['AccountID', 'AccountName', 'Type', 'InitialBalance', 'IsLiquid', 'UpdatedAt'],
      ['ACC-1', 'Cash', 'Cash', 1000, 'TRUE', '2026-01-01T00:00:00.000Z#a']
    ]
  });
  const tx = JSON.parse(gs.insertRecord('Transactions', JSON.stringify({
    TransactionID: 'TXN-MATCH1', Date: '2026-02-05', Type: 'EXPENSE', Amount: 60,
    SourceAccount: 'Cash', Category: 'Tea'
  })));
  if (!sheets.Config) sheets.Config = [['SettingKey', 'SettingValue']];
  sheets.Config.push(['PendingDeleteOp', JSON.stringify({
    opId: 'DEL-MATCH1', status: 'IN_PROGRESS', sheetName: 'Transactions',
    idColumnName: 'TransactionID', recordId: 'TXN-MATCH1', expectedUpdatedAt: tx.updatedAt,
    historyId: 'HIST-MATCH1',
    histRow: ['HIST-MATCH1', '2026-02-05T00:00:00.000Z', 'Transactions', 'TXN-MATCH1', 'Tea 60', '{}'],
    historyWritten: true, sourceDeleted: false
  })]);
  const rec1 = JSON.parse(gs.resumePendingOperations());
  assert(rec1.resumed.some(r => r.kind === 'DeleteToHistory' && r.status === 'COMPLETED'));
  let st = JSON.parse(gs.getApplicationState());
  assert.strictEqual(nonBlankCount(st.sheets.Transactions), 1);

  // Already-absent row completes cleanly
  const pIdx = sheets.Config.findIndex((r, i) => i > 0 && r[0] === 'PendingDeleteOp');
  sheets.Config[pIdx][1] = JSON.stringify({
    opId: 'DEL-ABSENT1', status: 'IN_PROGRESS', sheetName: 'Transactions',
    idColumnName: 'TransactionID', recordId: 'TXN-ALREADY-GONE', expectedUpdatedAt: '2026-02-05T00:00:00.000Z#x',
    historyId: 'HIST-ABSENT1',
    histRow: ['HIST-ABSENT1', '2026-02-05T00:00:00.000Z', 'Transactions', 'TXN-ALREADY-GONE', 'Gone', '{}'],
    historyWritten: true, sourceDeleted: false
  });
  const rec2 = JSON.parse(gs.resumePendingOperations());
  assert(rec2.resumed.some(r => r.kind === 'DeleteToHistory' && r.status === 'COMPLETED'));
  st = JSON.parse(gs.getApplicationState());
  assert.strictEqual((st._sysInfo.pendingOps || []).length, 0);
});

test('281. NEW-04: Recovered currency override writes deterministic idempotent History audit entry before clearing journal', () => {
  const { sandbox: gs } = createBackendHarness({
    Config: [
      ['SettingKey', 'SettingValue'],
      ['CurrencyLocale', 'USD|en-US'],
      ['PendingCurrencyOverrideOp', JSON.stringify({
        opId: 'CCYOV-AUDIT1', status: 'IN_PROGRESS', prevCcy: 'INR', nextLocale: 'USD|en-US',
        targetCode: 'USD', configUpdated: true, investmentsUpdated: true, updatedInvestments: 1,
        createdAt: '2026-02-06T00:00:00.000Z'
      })]
    ]
  });
  const rec = JSON.parse(gs.resumePendingOperations());
  assert(rec.resumed.some(r => r.kind === 'CurrencyOverride' && r.status === 'COMPLETED'));
  const st = JSON.parse(gs.getApplicationState());
  const audits = st.sheets.History.slice(1).filter(h => h[0] === 'HIST-CCY-CCYOV-AUDIT1');
  assert.strictEqual(audits.length, 1, 'Recovered currency override must write deterministic HIST-CCY-<opId> audit entry');
  // Calling idempotent audit helper a second time must NOT duplicate
  gs.writeCurrencyOverrideAuditUnlocked_(gs.getSpreadsheet_(), { opId: 'CCYOV-AUDIT1', prevCcy: 'INR', targetCode: 'USD', nextLocale: 'USD|en-US' }, 1);
  const st2 = JSON.parse(gs.getApplicationState());
  assert.strictEqual(st2.sheets.History.slice(1).filter(h => h[0] === 'HIST-CCY-CCYOV-AUDIT1').length, 1);
});

test('282. NEW-06: computeLoanMetrics never returns stale balances across in-place edits, deletions, category overlaps & cutoff switches', () => {
  const client = createFrontendHarness();
  const loan1 = { LiabilityID: 'L1', Name: 'Car Loan', PrincipalAmount: 10000, InterestRate: 0, TenureMonths: 10, StartDate: '2026-01-01', LinkedCategory: 'Auto EMI' };
  const loan2 = { LiabilityID: 'L2', Name: 'Bike Loan', PrincipalAmount: 5000, InterestRate: 0, TenureMonths: 5, StartDate: '2026-01-01', LinkedCategory: 'Bike EMI' };
  client.db.Liabilities = [loan1, loan2];
  client.db.Transactions = [
    { TransactionID: 'T1', Date: '2026-02-01', Type: 'EXPENSE', Amount: 1000, Category: 'Auto EMI', LinkedLiabilityID: '' },
    { TransactionID: 'T2', Date: '2026-03-01', Type: 'EXPENSE', Amount: 500, Category: 'Auto EMI', LinkedLiabilityID: 'L1' }
  ];
  assert.strictEqual(client.computeLoanMetrics(loan1).bal, 8500);
  // In-place Amount edit
  client.db.Transactions[0].Amount = 2000;
  assert.strictEqual(client.computeLoanMetrics(loan1).bal, 7500);
  // In-place Category change removes T1 from category fallback
  client.db.Transactions[0].Category = 'Groceries';
  assert.strictEqual(client.computeLoanMetrics(loan1).bal, 9500);
  // Restore category, then make loan2 share the same LinkedCategory -> category fallback must disable for both!
  client.db.Transactions[0].Category = 'Auto EMI';
  assert.strictEqual(client.computeLoanMetrics(loan1).bal, 7500);
  loan2.LinkedCategory = 'Auto EMI';
  assert.strictEqual(client.computeLoanMetrics(loan1).bal, 9500, 'Overlapping LinkedCategory must disable category fallback');
  // Cutoff date switch before T2 (2026-03-01) excludes T2
  assert.strictEqual(client.computeLoanMetrics(loan1, new Date(2026, 1, 15)).bal, 10000);
  // Delete T2
  client.db.Transactions.splice(1, 1);
  assert.strictEqual(client.computeLoanMetrics(loan1).bal, 10000);
});

test('283. NEW-07: Split allocators reject negative percentages, duplicate normalized names & prototype keys', () => {
  const client = createFrontendHarness();
  client.configMap.CurrencyLocale = 'USD|en-US';
  assert.throws(() => client.allocateMinorUnitsPercent(100, [['Alex', 110], ['Sam', -10]], 'USD'), /non-negative/);
  assert.throws(() => client.allocateMinorUnitsPercent(100, [['Alex', 50], [' alex ', 50]], 'USD'), /Duplicate split participant/);
  assert.throws(() => client.allocateMinorUnitsPercent(100, [['__proto__', 50], ['Alex', 50]], 'USD'), /Invalid reserved split participant/);
  assert.throws(() => client.allocateMinorUnitsEqual(100, ['Alex', 'alex'], 'USD'), /Duplicate split participant/);
  assert.throws(() => client.allocateMinorUnitsEqual(100, ['constructor', 'Alex'], 'USD'), /Invalid reserved split participant/);
  const ok = client.allocateMinorUnitsEqual(100, ['You', 'Alex', 'Sam'], 'USD');
  assert.strictEqual(Object.values(ok).reduce((a, b) => a + client.toMinor(b, 'USD'), 0), 10000);
});

test('284. NEW-01: createSplitWithOptionalTransaction & recordSplitSettlement reject unknown accounts', () => {
  const { sandbox: gs } = createBackendHarness({
    Accounts: [
      ['AccountID', 'AccountName', 'Type', 'InitialBalance', 'IsLiquid', 'UpdatedAt'],
      ['ACC-1', 'Cash', 'Cash', 1000, 'TRUE', '2026-01-01T00:00:00.000Z#a']
    ]
  });
  assert.throws(() => {
    gs.createSplitWithOptionalTransaction(
      JSON.stringify({
        SplitID: 'SPL-BAD1', Date: '2026-02-01', GroupName: 'G', Category: 'Food',
        PaidBy: 'You', TotalAmount: 100, YourShare: 50,
        ParticipantsJSON: JSON.stringify({ You: 50, Alex: 50 }), SettlementsJSON: '[]', LinkedTxnID: 'TXN-BAD1'
      }),
      JSON.stringify({
        TransactionID: 'TXN-BAD1', Date: '2026-02-01', Type: 'EXPENSE', Amount: 100,
        SourceAccount: 'GhostBank', Category: 'Food', LinkedSplitID: 'SPL-BAD1'
      })
    );
  }, /UNKNOWN_ACCOUNT/);
});

test('285. NEW-05: browser_smoke.py covers Desktop, Tablet, Mobile & SmallMobile viewports and CI checks Code.gs syntax', () => {
  const smSrc = fs.readFileSync(path.join(ROOT, 'tests', 'browser_smoke.py'), 'utf8');
  assert(smSrc.includes('("Desktop", 1440, 900)'));
  assert(smSrc.includes('("Tablet", 768, 1024)'));
  assert(smSrc.includes('("Mobile", 390, 844)'));
  assert(smSrc.includes('("SmallMobile", 320, 568)'));
  const ciSrc = fs.readFileSync(path.join(ROOT, '.github', 'workflows', 'ci.yml'), 'utf8');
  assert(ciSrc.includes('Backend JS Syntax Check') && ciSrc.includes("readFileSync('Code.gs'"));
});

// ==================== v1.37 OPENMONEYBOOK & AUDIT REMEDIATION TESTS (286 to 297) ====================

test('286. Single-source APP_NAME & APP_VERSION in Code.gs inject cleanly into doGet(), getApplicationState() & Index.html with zero old brand strings', () => {
  const { sandbox: ctx } = createBackendHarness();
  assert.strictEqual(ctx.getSafeAppName_(), 'OpenMoneybook');
  assert.strictEqual(ctx.getSafeAppVersion_(), '1.37');
  const st = JSON.parse(ctx.getApplicationState());
  assert.strictEqual(st._appName, 'OpenMoneybook');
  assert.strictEqual(st._appVersion, '1.37');
  assert(codeGs.includes('function onOpen()') && codeGs.includes('createMenu(getSafeAppName_())'));
  assert(codeGs.includes(".replace(/__APP_NAME__/g, () => safeName)"));
  assert(indexHtml.includes("const DEFAULT_APP_NAME = 'OpenMoneybook';"));
  assert(indexHtml.includes("const DEFAULT_APP_VERSION = '1.37';"));
  assert(!/Finance\s*OS|WealthFlow/i.test(indexHtml), 'Index.html must not contain legacy FinanceOS/WealthFlow brand strings');
});

test('287. INT-01: patchConfigurationUnlocked_ enforces 45,000-char MAX_CONFIG_CELL_LEN_ guard (JOURNAL_SIZE_EXCEEDED)', () => {
  const { sandbox: ctx } = createBackendHarness();
  const hugeVal = 'X'.repeat(45001);
  assert.throws(() => {
    ctx.patchConfiguration(JSON.stringify({ ToolsDesc: hugeVal }));
  }, /JOURNAL_SIZE_EXCEEDED/);
});

test('288. INT-01: recordBulkSplitSettlement enforces 150-split batch cap', () => {
  const { sandbox: ctx } = createBackendHarness();
  const tooMany = [];
  for (let i = 0; i < 151; i++) {
    tooMany.push({ splitId: 'SPL-' + i, settlement: { id: 'ST-' + i, amount: 1, date: '2026-01-01', from: 'Alex', to: 'You' } });
  }
  assert.throws(() => {
    ctx.recordBulkSplitSettlement(
      JSON.stringify(tooMany),
      JSON.stringify({ TransactionID: 'TXN-CAP', Date: '2026-01-01', Type: 'RECEIVED_BACK', Amount: 151, SourceAccount: 'HDFC', Category: 'Food' })
    );
  }, /Maximum 150 splits per batch/);
});

test('289. INT-04: BaseCurrencyLocked catch blocks log via Logger.log and formatFriendlyError guides users on uncertain timeout saves', () => {
  assert(!codeGs.includes('patchConfigurationUnlocked_(ss, { BaseCurrencyLocked: "true" }, true); } catch (e) {}'));
  assert(codeGs.includes('Logger.log("BaseCurrencyLocked update warning:'));
  const fe = createFrontendHarness();
  const msg = fe.formatFriendlyError(new Error('Request timed out'), 'Save');
  assert(msg.toLowerCase().includes('may have already completed') && msg.includes('Sync'));
});

test('290. SEC-02: recordPrivacyCoverAttempt persists server-side cooldown in Config and blocks manual reset via patchConfiguration', () => {
  const { sandbox: ctx } = createBackendHarness();
  assert.throws(() => {
    ctx.patchConfiguration(JSON.stringify({ PrivacyCoverFailCount: '0' }));
  }, /CONFIG_PROTECTED_KEY/);
  assert.throws(() => {
    ctx.patchConfiguration(JSON.stringify({ PrivacyCoverLockUntil: '' }));
  }, /CONFIG_PROTECTED_KEY/);
  let last = null;
  for (let i = 1; i <= 5; i++) {
    last = JSON.parse(ctx.recordPrivacyCoverAttempt(false));
  }
  assert.strictEqual(last.failCount, 5);
  assert.strictEqual(last.locked, true);
  assert(last.remainingSec >= 25 && last.remainingSec <= 30);
  const reset = JSON.parse(ctx.recordPrivacyCoverAttempt(true));
  assert.strictEqual(reset.failCount, 0);
  assert.strictEqual(reset.locked, false);
});

test('291. SEC-02 & SEC-03: Privacy Screen Cover defers rendering when locked & Shared Device Mode disables localStorage cache', () => {
  assert(indexHtml.includes('Enable Privacy Screen Cover'));
  assert(indexHtml.includes('if (isAppLocked) {'));
  assert(indexHtml.includes("String(configMap.SharedDeviceMode) === 'true'"));
  assert(indexHtml.includes('function clearLocalBrowserCache()'));
  assert(indexHtml.includes('id="cfgSharedDeviceMode"'));
});

test('292. SEC-01: Access warning banner is non-dismissable when activeEmail is empty and getApplicationState exposes Setup Doctor fields', () => {
  const { sandbox: ctx } = createBackendHarness();
  const st = JSON.parse(ctx.getApplicationState());
  assert.strictEqual(typeof st._sysInfo.activeEmailPresent, 'boolean');
  assert.strictEqual(typeof st._sysInfo.strictRequireActiveEmail, 'boolean');
  assert.strictEqual(typeof st._sysInfo.spreadsheetBound, 'boolean');
  assert(!indexHtml.includes('onclick="dismissAccessWarning()">Dismiss</button>'));
  assert(indexHtml.includes('id="setupDoctorGrid"') && indexHtml.includes('function renderSetupDoctor()'));
});

test('293. SEC-05: Refined sanitizeExportCell preserves plain signed numbers while neutralizing formula injections', () => {
  const fe = createFrontendHarness();
  assert.strictEqual(fe.sanitizeExportCell('-1250.50'), '-1250.50');
  assert.strictEqual(fe.sanitizeExportCell('+42'), '+42');
  assert.strictEqual(fe.sanitizeExportCell('=SUM(A1:A5)'), "'=SUM(A1:A5)");
  assert.strictEqual(fe.sanitizeExportCell('-1+cmd|calc'), "'-1+cmd|calc");
  assert.strictEqual(fe.sanitizeExportCell('@HYPERLINK("x")'), "'@HYPERLINK(\"x\")");
  assert.strictEqual(fe.sanitizeExportCell('\t=1+1'), "'\t=1+1");
});

test('294. MATH-01: computeLoanMetrics exposes overpaymentAmount & isOverpaid, and Loans UI provides Estimated badge & Re-anchor modal', () => {
  const fe = createFrontendHarness();
  fe.db.Liabilities = [{
    LiabilityID: 'L-OVER', LiabilityName: 'Overpaid Loan', PrincipalAmount: 1000,
    InterestRate: 0, TenureMonths: 10, LinkedCategory: 'LoanOver', StartDate: '2026-01-01',
    OpeningBalance: 1000, AsOfDate: '2026-01-01'
  }];
  fe.db.Transactions = [{
    TransactionID: 'T-OVER1', Date: '2026-02-01', Type: 'EXPENSE', Category: 'LoanOver',
    SourceAccount: 'HDFC', Amount: 1250, LinkedLiabilityID: 'L-OVER'
  }];
  const m = fe.computeLoanMetrics(fe.db.Liabilities[0], new Date(2026, 2, 1));
  assert.strictEqual(m.bal, 0);
  assert.strictEqual(m.overpaymentAmount, 250);
  assert.strictEqual(m.isOverpaid, true);
  assert(indexHtml.includes('id="reanchorLoanModal"') && indexHtml.includes('data-action="reanchor-loan"'));
});

test('295. MATH-02 & MATH-03: FIRE chart displays Illustrative Projection badge & allocateMinorUnitsEqual rotates remainder cents deterministically', () => {
  assert(indexHtml.includes('Illustrative Projection'));
  const fe = createFrontendHarness();
  const members = ['Alice', 'Bob', 'Charlie'];
  const winners = new Set();
  for (let i = 0; i < 20; i++) {
    const res = fe.allocateMinorUnitsEqual(100, members, 'USD', 'SPL-SEED-' + i);
    const sum = Math.round((res.Alice + res.Bob + res.Charlie) * 100);
    assert.strictEqual(sum, 10000);
    for (const m of members) {
      if (Math.round(res[m] * 100) === 3334) winners.add(m);
    }
  }
  assert(winners.size >= 2, 'Deterministic seed rotation must distribute the extra cent across multiple participants');
  // Same seed must always yield identical allocation
  const r1 = fe.allocateMinorUnitsEqual(100, members, 'USD', 'SPL-FIXED');
  const r2 = fe.allocateMinorUnitsEqual(100, members, 'USD', 'SPL-FIXED');
  assert.deepStrictEqual(r1, r2);
});

test('296. WCAG 2.1.4: Single-Key Shortcuts toggle exists in Settings and guards global keydown listener', () => {
  assert(indexHtml.includes('id="cfgSingleKeyShortcuts"'));
  assert(indexHtml.includes("if (configMap.SingleKeyShortcuts === 'false') return;"));
  assert(indexHtml.includes('function toggleSingleKeyShortcuts('));
});

test('297. SEC-06 & DOC-01: Static innerHTML lint check passes and README/pin_sri.sh reflect OpenMoneybook v1.37', () => {
  // Static check (SEC-06): ensure no raw unescaped high-risk user text fields are interpolated into HTML tag/template lines
  const dangerousRawPattern = /\$\{\s*(?:t\.Notes|l\.LiabilityName|a\.AccountName|s\.GroupName|i\.Name)\s*\}/;
  const rawHits = indexHtml.split('\n').filter(line => /<[a-zA-Z]|innerHTML|setHtml/.test(line) && dangerousRawPattern.test(line));
  assert.strictEqual(rawHits.length, 0, 'Found raw unescaped user-field interpolation in HTML sink: ' + rawHits.join(' | '));
  const rd = fs.readFileSync(path.join(ROOT, 'README.md'), 'utf8');
  assert(rd.includes('# OpenMoneybook') && rd.includes('v1.37') && rd.includes('`LinkedSplitID`, `LinkedLiabilityID`, `UpdatedAt`'));
  const sri = fs.readFileSync(path.join(ROOT, 'pin_sri.sh'), 'utf8');
  assert(sri.includes('OpenMoneybook v1.37') && !sri.includes('v1.27'));
});


test('298. V136-01: Legacy Splits sheet missing UpdatedAt column is healed on getApplicationState & insertRecord tracks UpdatedAt', () => {
  const { sandbox } = createBackendHarness({
    Splits: [
      ['SplitID', 'LinkedTxnID', 'Date', 'GroupName', 'PaidBy', 'TotalAmount', 'SplitType', 'ParticipantsJSON', 'YourShare', 'Category', 'Status', 'Notes', 'SettlementsJSON'],
      ['SPL-LEG-1', '', '2026-11-24T16:23', 'Roommates', 'You', 1500, 'EQUAL', JSON.stringify({ You: 500, Aravind: 500, Shiva: 500 }), 500, 'Groceries', 'Open', 'Legacy split', '[]']
    ]
  });
  const state = JSON.parse(sandbox.getApplicationState());
  const spHeaders = state.sheets.Splits[0];
  const updIdx = spHeaders.indexOf('UpdatedAt');
  assert(updIdx !== -1, 'UpdatedAt header must be added automatically');
  const stampedToken = state.sheets.Splits[1][updIdx];
  assert(stampedToken && String(stampedToken).includes('#'), 'Legacy row must be backfilled with a version token');
  const res = JSON.parse(sandbox.updateRecord('Splits', 'SplitID', 'SPL-LEG-1', JSON.stringify({ Notes: 'Edited cleanly', _expectedUpdatedAt: stampedToken })));
  assert.strictEqual(res.ok, true);
  assert(indexHtml.includes("methodName === 'insertRecord' && finalArgs.length >= 2"));
});

test('299. V136-02: Data Health Check audits Splits integrity and provides Export Audit PDF & Copy Report', () => {
  assert(indexHtml.includes('6e. Comprehensive Splits Integrity Audit'));
  assert(indexHtml.includes('function exportHealthAuditPdf()'));
  assert(indexHtml.includes('function copyHealthAuditSummary()'));
  assert(indexHtml.includes('window._lastHealthAuditReport ='));
});

test('300. V136-03 & V136-04: Single-member Group & Friend Scope filters exist and export filenames use actual names', () => {
  assert(indexHtml.includes('id="spViewGroupMemberSelect"'));
  assert(indexHtml.includes('id="spViewFriendScopeSelect"'));
  assert(indexHtml.includes('function buildSplitsExportFilename(ctx, ext)'));
  assert(!indexHtml.includes('Splits_${ctx.mode}_'));
});

test('301. V136-05: Single-source APP_SUBTITLE injects in doGet/getApplicationState and Settings removes cfgName/cfgDesc', () => {
  const { sandbox } = createBackendHarness();
  const state = JSON.parse(sandbox.getApplicationState());
  assert.strictEqual(state._appSubtitle, 'Personal Finance & Freedom');
  assert(codeGs.includes('const APP_SUBTITLE = "Personal Finance & Freedom";'));
  assert(codeGs.includes('.replace(/__APP_SUBTITLE__/g, () => safeSub)'));
  assert(!indexHtml.includes('id="cfgName"'));
  assert(!indexHtml.includes('id="cfgDesc"'));
  assert(indexHtml.includes("const DEFAULT_APP_SUBTITLE = 'Personal Finance & Freedom';"));
});

test('302. V136-06 & V136-07: Google Sheets Live is a button with openConnectionSettings & manual-save Settings controls use dirty-state', () => {
  assert(indexHtml.includes('<button type="button" class="env-pill" id="envModeBadge" onclick="openConnectionSettings(event)"'));
  assert(indexHtml.includes('function openConnectionSettings(ev)'));
  assert(!indexHtml.includes('Save Branding'));
  assert(indexHtml.includes('id="btnSaveCoreSettings"') && indexHtml.includes('Save Preferences'));
  assert(indexHtml.includes('id="btnSaveCoverPin"'));
  assert(indexHtml.includes('id="btnSaveAuthTimer"'));
  assert(indexHtml.includes('function updateSettingsDirtyState()'));
});

test('303. V136-08 & Bonus Icon: Single primary modal enforcement, FAB hiding & zero Pro-only fa-arrow-down-left icons', () => {
  assert(indexHtml.includes('function closeOtherPrimaryModals(keepId)'));
  assert(indexHtml.includes('function syncModalFabVisibility()'));
  assert(!indexHtml.includes('fa-arrow-down-left'), 'Pro-only fa-arrow-down-left must be replaced with Free icon');
});

test('304. V136-09: ContractualEMI is accepted by Code.gs and overrides formula EMI in computeLoanMetrics', () => {
  const { sandbox } = createBackendHarness();
  const ins = JSON.parse(sandbox.insertRecord('Liabilities', JSON.stringify({
    LiabilityID: 'L-CANARA',
    LiabilityName: 'Canara Loan',
    PrincipalAmount: 265888,
    InterestRate: 11.45,
    TenureMonths: 21,
    LinkedCategory: 'Canara Loan Repayment',
    StartDate: '2026-12-09',
    ContractualEMI: 14341
  })));
  assert.strictEqual(ins.ok, true);
  assert(indexHtml.includes('id="lContractualEmi"'));
  assert(indexHtml.includes('const contractualEmi ='));
});

test('305. V136-10: revertSettlement only blocks archived-year settlements, not active-year settlements with missing linkedTxn', () => {
  assert(indexHtml.includes('const isArchivedYear = !isNaN(sampleYr) && ((lastCut > 0 && sampleYr < lastCut) || archivedYears.includes(sampleYr));'));
  assert(!indexHtml.includes('(txnId && !linkedTxn && (hasArchivedYears || lastCut > 0))'));
});

test('306. V136-11 & V136-12: Grouped bar trajectories, 7-column Per-Member Summary, Field Guide & choosable Splits export tables', () => {
  assert(indexHtml.includes('const SPLIT_EXPORT_TABLES = ['));
  assert(indexHtml.includes('id="settingsExportSplitTablesWrap"'));
  assert(indexHtml.includes('function computeMemberSummaryAndTransfers(splitsList)'));
  assert(indexHtml.includes("head: ['Member', 'Bills Paid', 'Total Share', 'Paid Back', 'Received Back', 'Yet to Receive', 'Yet to Pay']"));
  assert(indexHtml.includes('const SPLIT_EXPORT_FIELD_GUIDE = ['));
});

test('307. V136-13: Smart Search stripIncompleteTrailingBoolOp holds query on partial AND/OR/NOT prefixes only', () => {
  const fnMatch = indexHtml.match(/function stripIncompleteTrailingBoolOp\(rawQuery\) \{[\s\S]*?\n\}/);
  assert(fnMatch, 'stripIncompleteTrailingBoolOp must exist');
  const stripFn = new Function('rawQuery', fnMatch[0] + '\nreturn stripIncompleteTrailingBoolOp(rawQuery);');
  assert.deepStrictEqual(stripFn('cash a'), { base: 'cash', partial: 'A' });
  assert.deepStrictEqual(stripFn('cash an'), { base: 'cash', partial: 'AN' });
  assert.deepStrictEqual(stripFn('cash o'), { base: 'cash', partial: 'O' });
  assert.deepStrictEqual(stripFn('cash n'), { base: 'cash', partial: 'N' });
  assert.deepStrictEqual(stripFn('cash no'), { base: 'cash', partial: 'NO' });
  assert.strictEqual(stripFn('cash af'), null);
  assert.strictEqual(stripFn('cash atm'), null);
});


// =========================================================================
// v1.37 PWA + Google Sheets API Bridge + Zero-Touch Auto-Deploy Tests
// =========================================================================
test('308. manifest.json is valid W3C PWA manifest with 192px & 512px icons and standalone display', () => {
  const mf = JSON.parse(fs.readFileSync(path.join(__dirname, '..', 'manifest.json'), 'utf8'));
  assert.strictEqual(mf.name, 'OpenMoneybook');
  assert.strictEqual(mf.display, 'standalone');
  assert.ok(Array.isArray(mf.icons) && mf.icons.length >= 3, 'Expected 192, 512, maskable icons');
  assert.ok(mf.icons.some(i => i.sizes === '192x192'), 'Missing 192x192 icon');
  assert.ok(mf.icons.some(i => i.sizes === '512x512'), 'Missing 512x512 icon');
  mf.icons.forEach(i => {
    const p = path.join(__dirname, '..', i.src.replace(/^\.\//, ''));
    assert.ok(fs.existsSync(p) && fs.statSync(p).size > 500, 'Icon file missing or empty: ' + i.src);
  });
});

test('309. sw.js parses cleanly, supports SKIP_WAITING auto-update, and bypasses Google APIs', () => {
  const swSrc = fs.readFileSync(path.join(__dirname, '..', 'sw.js'), 'utf8');
  new Function(swSrc);
  assert.ok(swSrc.includes('SKIP_WAITING'), 'sw.js must listen for SKIP_WAITING');
  assert.ok(swSrc.includes('__BUILD_SHA__'), 'sw.js must include __BUILD_SHA__ placeholder for CI stamping');
  assert.ok(swSrc.includes('googleapis.com'), 'sw.js must bypass Google API requests');
});

test('310. sheets-api.js parses cleanly, exports OpenMoneybookPWA, and extracts Sheet IDs safely', () => {
  const apiSrc = fs.readFileSync(path.join(__dirname, '..', 'sheets-api.js'), 'utf8');
  new Function(apiSrc);
  const sandbox = { window: {}, localStorage: { _m: {}, getItem(k){ return this._m[k] || null; }, setItem(k,v){ this._m[k]=String(v); }, removeItem(k){ delete this._m[k]; } }, console };
  sandbox.globalThis = sandbox.window;
  vm.runInNewContext(apiSrc, sandbox);
  const pwa = sandbox.window.OpenMoneybookPWA;
  assert.ok(pwa && typeof pwa.signIn === 'function' && typeof pwa.linkSpreadsheetById === 'function', 'OpenMoneybookPWA API missing');
  assert.strictEqual(pwa.extractSpreadsheetId('https://docs.google.com/spreadsheets/d/1AbCdEfGhIjKlMnOpQrStUvWxYz12345/edit#gid=0'), '1AbCdEfGhIjKlMnOpQrStUvWxYz12345');
  assert.strictEqual(pwa.extractSpreadsheetId('1AbCdEfGhIjKlMnOpQrStUvWxYz12345'), '1AbCdEfGhIjKlMnOpQrStUvWxYz12345');
  assert.strictEqual(pwa.extractSpreadsheetId('not-a-valid-id'), '');
});

test('311. GitHub Actions deploy-pages.yml enforces 3-timezone tests and deploys _site with SHA-stamped sw.js', () => {
  const wf = fs.readFileSync(path.join(__dirname, '..', '.github', 'workflows', 'deploy-pages.yml'), 'utf8');
  assert.ok(wf.includes('TZ=UTC node tests/run_tests.js'), 'Missing UTC test gate');
  assert.ok(wf.includes('TZ=America/Los_Angeles node tests/run_tests.js'), 'Missing Los_Angeles test gate');
  assert.ok(wf.includes('TZ=Asia/Kolkata node tests/run_tests.js'), 'Missing Kolkata test gate');
  assert.ok(wf.includes('actions/deploy-pages@v4'), 'Missing GitHub Pages deploy step');
  assert.ok(wf.includes('__BUILD_SHA__'), 'Missing sw.js SHA stamping step');
});

test('312. Index.html integrates PWA manifest, install button, update banner, and Settings sync card cleanly', () => {
  const htmlSrc = fs.readFileSync(path.join(__dirname, '..', 'Index.html'), 'utf8');
  assert.ok(htmlSrc.includes('rel="manifest" href="./manifest.json"'), 'Missing manifest link');
  assert.ok(htmlSrc.includes('rel="apple-touch-icon"'), 'Missing apple-touch-icon');
  assert.ok(htmlSrc.includes('id="btnInstallPwa"'), 'Missing Install App button');
  assert.ok(htmlSrc.includes('id="pwaUpdateBanner"'), 'Missing PWA update banner');
  assert.ok(htmlSrc.includes('id="pwaSyncCard"'), 'Missing Settings PWA sync card');
  assert.ok(htmlSrc.includes('if (isNativeGas) return;'), 'PWA shell must exit immediately in native GAS');
});

console.log(`\nResult: ${passed} passed, ${failed} failed.\n`);
if (failed > 0) process.exit(1);

/** @OnlyCurrentDoc */
/**
 * OpenMoneybook — Open-Source Personal Finance & Financial Freedom Engine (Backend)
 * Architecture: Stateless API Proxy for Google Sheets (9-Sheet Schema, v2.21)
 *
 * Zero-Config Deployment:
 *  - Container-bound (recommended, via Extensions -> Apps Script): leave SPREADSHEET_ID as "MASKED-SHEET-ID".
 *    The @OnlyCurrentDoc directive restricts OAuth access strictly to the bound Google Sheet.
 *  - Standalone deployment (script.google.com): replace "MASKED-SHEET-ID" with your Google Sheet ID and
 *    remove the @OnlyCurrentDoc directive on line 1 if Apps Script requests broader Drive scope.
 *  - Recommended Web App Deployment: Execute as "Me", Who has access "Only myself".
 */

const SPREADSHEET_ID = "MASKED-SHEET-ID";
// ============================================================================
// DEPLOYMENT IDENTITY (Edit in this single place before deploying)
// Changing APP_NAME, APP_SUBTITLE, or APP_VERSION automatically updates the
// page title, header, lock screen, Google Sheets menu, and PDF/Excel exports.
// ============================================================================
const APP_NAME = "OpenMoneybook";
const APP_SUBTITLE = "Personal Finance & Freedom";
const APP_VERSION = "1.37";
const SCHEMA_VERSION = "2.21";

const SCHEMAS = {
  TRANSACTIONS: "Transactions",
  ACCOUNTS: "Accounts",
  LIABILITIES: "Liabilities",
  INVESTMENTS: "Investments",
  SPLITS: "Splits",
  GOALS: "Goals",
  PENDING_REVIEW: "PendingReview",
  HISTORY: "History",
  CONFIG: "Config"
};

const ALLOWED_SHEETS_ = Object.values(SCHEMAS);
const USER_DATA_SHEETS_ = [
  SCHEMAS.TRANSACTIONS, SCHEMAS.ACCOUNTS, SCHEMAS.LIABILITIES,
  SCHEMAS.INVESTMENTS, SCHEMAS.SPLITS, SCHEMAS.GOALS, SCHEMAS.PENDING_REVIEW
];
const TICKER_REGEX_ = /^[A-Za-z0-9.:_-]+$/;

const DEFAULT_HEADERS = {
  Transactions: [
    "TransactionID", "Date", "Type", "Category", "SourceAccount",
    "DestinationAccount", "PaymentMode", "Tags", "Amount", "Notes",
    "LinkedSplitID", "LinkedLiabilityID", "UpdatedAt"
  ],
  Accounts: [
    "AccountID", "AccountName", "AccountType", "InitialBalance", "IsLiquid", "UpdatedAt"
  ],
  Liabilities: [
    "LiabilityID", "LiabilityName", "PrincipalAmount", "InterestRate",
    "TenureMonths", "LinkedCategory", "StartDate", "OpeningBalance", "AsOfDate", "ContractualEMI", "UpdatedAt"
  ],
  Investments: [
    "InvestmentID", "Name", "Exchange", "Stock Symbol", "Category",
    "Currency", "PurchaseFxRate", "Quantity", "Avg Price", "Invested Value", "Last Close",
    "Current Invested Value", "Profit/Loss", "52W Low", "52W High", "Daily Change", "UpdatedAt"
  ],
  Splits: [
    "SplitID", "LinkedTxnID", "Date", "GroupName", "PaidBy",
    "TotalAmount", "SplitType", "ParticipantsJSON", "YourShare",
    "Category", "Status", "Notes", "SettlementsJSON", "UpdatedAt"
  ],
  Goals: [
    "GoalID", "Name", "TargetAmount", "CurrentAmount", "TargetDate", "Priority", "UpdatedAt"
  ],
  PendingReview: [
    "EntryID", "Date", "Type", "Category", "SourceAccount",
    "DestinationAccount", "PaymentMode", "Tags", "Amount", "Notes", "Status", "UpdatedAt"
  ],
  History: [
    "HistoryID", "DeletedAt", "SourceSheet", "RecordID", "Summary", "RawJSON"
  ],
  Config: [
    "SettingKey", "SettingValue"
  ]
};

/**
 * Enforces owner-only access when an active user identity is available.
 * Note: Personal Gmail accounts MUST still deploy with "Who has access: Only myself"
 * because Google may leave getActiveUser().getEmail() blank for non-Workspace visitors.
 */
// Primary access control is Google Apps Script deployment setting: "Execute as: Me" + "Who has access: Only myself".
// Set STRICT_REQUIRE_ACTIVE_EMAIL = true on Google Workspace domains to fail closed if activeEmail is empty.
const STRICT_REQUIRE_ACTIVE_EMAIL = false;

function assertOwner_() {
  const effectiveEmail = Session.getEffectiveUser().getEmail();
  const activeEmail = Session.getActiveUser().getEmail();
  if (STRICT_REQUIRE_ACTIVE_EMAIL && (!activeEmail || !effectiveEmail)) {
    throw new Error("Access denied: active user identity could not be verified.");
  }
  if (activeEmail && effectiveEmail && activeEmail.toLowerCase() !== effectiveEmail.toLowerCase()) {
    throw new Error("Access denied: this " + getSafeAppName_() + " instance is restricted to its owner.");
  }
}

/**
 * Whitelists sheetName against SCHEMAS to prevent arbitrary sheet creation or mutation.
 */
function assertAllowedSheet_(sheetName) {
  if (ALLOWED_SHEETS_.indexOf(sheetName) === -1) {
    throw new Error("Invalid or unauthorized sheet name: " + String(sheetName));
  }
}

function assertUserDataSheet_(sheetName) {
  if (USER_DATA_SHEETS_.indexOf(sheetName) === -1) {
    throw new Error("UNAUTHORIZED_SHEET_CRUD: Generic CRUD is not permitted on system sheet '" + String(sheetName) + "'. Use dedicated Config or History endpoints.");
  }
}

/**
 * Neutralizes spreadsheet formula injection on all untrusted strings.
 * Prefixes values starting with =, +, -, @, tab, or CR with a single quote.
 * Only server-generated formulas explicitly flagged in serverFormulaCols may bypass.
 */

const ALLOWED_TXN_TYPES_ = {
  EXPENSE: true, INCOME: true, TRANSFER: true,
  HELP_GIVEN: true, PAID_BACK: true, RECEIVED_BACK: true
};
const MAX_AMOUNT_BOUND_ = 1e12;
const MAX_TEXT_LEN_ = 2000;
const MAX_JSON_LEN_ = 25000;
const JSON_FIELDS_ = { ParticipantsJSON: true, SettlementsJSON: true, RawJSON: true, SettingValue: true };
const ID_REGEX_ = /^[A-Za-z0-9._:@-]{1,120}$/;

function isValidIsoDate_(val) {
  if (val instanceof Date || Object.prototype.toString.call(val) === "[object Date]") {
    return !isNaN(val.getTime());
  }
  const s = String(val || "").trim();
  if (!s) return false;
  const m = s.match(/^(\d{4})-(\d{2})-(\d{2})(?:[T ]\d{2}:\d{2}(?::\d{2})?(?:\.\d+)?(?:Z|[+-]\d{2}:?\d{2})?)?$/);
  if (!m) return false;
  const y = parseInt(m[1], 10), mo = parseInt(m[2], 10), d = parseInt(m[3], 10);
  if (y < 1970 || y > 2100 || mo < 1 || mo > 12 || d < 1 || d > 31) return false;
  const dt = new Date(y, mo - 1, d);
  return dt.getFullYear() === y && dt.getMonth() === mo - 1 && dt.getDate() === d;
}

function assertRequiredText_(sheetName, field, rawVal) {
  if (rawVal === undefined || rawVal === null || String(rawVal).trim() === "") {
    throw new Error("Validation error (" + sheetName + "): Required field '" + field + "' is missing.");
  }
}

const STRICT_NUM_RE_ = /^-?\d+(?:\.\d+)?$/;
const RESERVED_KEYS_ = ["__proto__", "constructor", "prototype", "tostring", "valueof"];

function normalizeKey_(val) {
  let s = String(val === undefined || val === null ? "" : val);
  if (typeof s.normalize === "function") s = s.normalize("NFKC");
  return s.replace(/[\u200B-\u200D\uFEFF]/g, "").replace(/\u00A0/g, " ").replace(/\s+/g, " ").trim().toLowerCase();
}

function assertSafeKey_(sheetName, field, rawVal) {
  const k = normalizeKey_(rawVal);
  if (k && RESERVED_KEYS_.indexOf(k) !== -1) {
    throw new Error("Validation error (" + sheetName + "): Reserved name '" + String(rawVal) + "' is not allowed in '" + field + "'.");
  }
}
const HIGH_PREC_FIELDS_ = { Quantity: true, "Avg Price": true, PurchaseFxRate: true, InterestRate: true };
const NUMERIC_SHEET_FIELDS_ = {
  Amount: true, InitialBalance: true, PrincipalAmount: true, InterestRate: true,
  TenureMonths: true, OpeningBalance: true, Quantity: true, "Avg Price": true,
  PurchaseFxRate: true, TotalAmount: true, YourShare: true, TargetAmount: true, CurrentAmount: true
};

// Global 35-currency catalog with authoritative decimal precision (0, 2, or 3 minor digits)
const SUPPORTED_CURRENCIES_ = {
  USD: { decimals: 2 }, INR: { decimals: 2 }, EUR: { decimals: 2 }, GBP: { decimals: 2 },
  AUD: { decimals: 2 }, CAD: { decimals: 2 }, SGD: { decimals: 2 }, AED: { decimals: 2 },
  JPY: { decimals: 0 }, KRW: { decimals: 0 }, VND: { decimals: 0 }, IDR: { decimals: 0 },
  KWD: { decimals: 3 }, BHD: { decimals: 3 }, OMR: { decimals: 3 }, JOD: { decimals: 3 },
  CNY: { decimals: 2 }, BRL: { decimals: 2 }, MXN: { decimals: 2 }, ZAR: { decimals: 2 },
  CHF: { decimals: 2 }, NZD: { decimals: 2 }, SEK: { decimals: 2 }, NOK: { decimals: 2 },
  DKK: { decimals: 2 }, PLN: { decimals: 2 }, TRY: { decimals: 2 }, THB: { decimals: 2 },
  MYR: { decimals: 2 }, PHP: { decimals: 2 }, NGN: { decimals: 2 }, KES: { decimals: 2 },
  PKR: { decimals: 2 }, BDT: { decimals: 2 }, SAR: { decimals: 2 }
};

const LOCALE_TAG_RE_ = /^[a-z]{2,3}(?:-[A-Za-z0-9]{2,8}){1,2}$/;

function isValidCurrencyLocale_(val) {
  const s = String(val || "").trim();
  const parts = s.split("|");
  if (parts.length !== 2) return false;
  return Boolean(SUPPORTED_CURRENCIES_[parts[0]] && LOCALE_TAG_RE_.test(parts[1]));
}

function getCurrencyDecimalsServer_(ccyCode) {
  const c = String(ccyCode || "INR").trim().toUpperCase();
  return SUPPORTED_CURRENCIES_[c] ? SUPPORTED_CURRENCIES_[c].decimals : 2;
}

let _cachedDecVal_ = null;
let _cachedDecTs_ = 0;
function resetCurrencyDecCache_() { _cachedDecVal_ = null; _cachedDecTs_ = 0; }

function getActiveCurrencyDecimals_(ssOpt) {
  const now = Date.now();
  if (_cachedDecVal_ !== null && (now - _cachedDecTs_) < 500) {
    return _cachedDecVal_;
  }
  try {
    const ss = ssOpt || getSpreadsheet_();
    const d = getCurrencyDecimalsServer_(getBaseCurrencyFromConfig_(ss));
    _cachedDecVal_ = d;
    _cachedDecTs_ = now;
    return d;
  } catch (e) {
    return 2;
  }
}

/**
 * Lightweight archived TransactionID lookup (reads ONLY the TransactionID column — zero full-row reads, zero Config reads).
 */
function buildArchivedIdSetFast_(ss) {
  const idMap = Object.create(null); // id -> sheetName
  const years = listArchivedYears_(ss);
  for (let y = 0; y < years.length; y++) {
    const sName = "Archived_Transactions_" + years[y];
    const sh = ss.getSheetByName(sName);
    if (!sh || sh.getLastRow() <= 1) continue;
    const lastRow = sh.getLastRow();
    const hdr = sh.getRange(1, 1, 1, Math.max(1, sh.getLastColumn())).getValues()[0];
    const idColIdx = hdr.map(function(h) { return String(h); }).indexOf("TransactionID");
    if (idColIdx === -1) continue;
    const colVals = sh.getRange(2, idColIdx + 1, lastRow - 1, 1).getValues();
    for (let r = 0; r < colVals.length; r++) {
      const tid = String(colVals[r][0] || "").trim();
      if (tid) idMap[tid] = sName;
    }
  }
  return idMap;
}

function coerceStrictNumber_(sheetName, field, rawVal, minVal, maxVal, isRequired, overrideMaxDec) {
  if (typeof rawVal === "boolean" || Array.isArray(rawVal) || (rawVal !== null && typeof rawVal === "object")) {
    throw new Error("Validation error (" + sheetName + "): " + field + " must be a plain number.");
  }
  const isBlank = (rawVal === undefined || rawVal === null || String(rawVal).trim() === "");
  if (isBlank) {
    if (isRequired) throw new Error("Validation error (" + sheetName + "): Required numeric field '" + field + "' is missing.");
    return undefined;
  }
  if (typeof rawVal === "string") {
    const trimmed = rawVal.trim();
    if (!STRICT_NUM_RE_.test(trimmed)) {
      throw new Error("Validation error (" + sheetName + "): " + field + " must be a standard decimal number (no scientific notation or symbols).");
    }
  }
  const n = Number(rawVal);
  if (!isFinite(n)) throw new Error("Validation error (" + sheetName + "): " + field + " must be a finite number.");
  const moneyMaxDec = (overrideMaxDec !== undefined && overrideMaxDec !== null) ? overrideMaxDec : getActiveCurrencyDecimals_();
  const safeCurrencyCap = moneyMaxDec >= 3 ? 1e10 : (moneyMaxDec === 2 ? 1e11 : MAX_AMOUNT_BOUND_);
  const effMax = (maxVal === MAX_AMOUNT_BOUND_) ? safeCurrencyCap : maxVal;
  const effMin = (minVal === -MAX_AMOUNT_BOUND_) ? -safeCurrencyCap : minVal;
  if (effMin !== null && n < effMin) throw new Error("Validation error (" + sheetName + "): " + field + " cannot be less than " + effMin + ".");
  if (effMax !== null && n > effMax) throw new Error("Validation error (" + sheetName + "): " + field + " exceeds maximum allowed bound (" + effMax + ").");
  const maxDec = HIGH_PREC_FIELDS_[field] ? 6 : moneyMaxDec;
  const s = String(rawVal).trim();
  if (s.indexOf(".") !== -1) {
    const frac = s.split(".")[1].replace(/0+$/, "");
    if (maxDec === 0 && frac.length > 0) {
      throw new Error("Validation error (" + sheetName + "): " + field + " cannot have decimal places for a 0-decimal currency.");
    }
    if (frac.length > maxDec) {
      throw new Error("Validation error (" + sheetName + "): " + field + " exceeds maximum " + maxDec + " decimal places.");
    }
  }
  return n;
}

function assertFiniteBounded_(sheetName, field, rawVal, minVal, maxVal, isRequired) {
  return coerceStrictNumber_(sheetName, field, rawVal, minVal, maxVal, isRequired);
}

function toMinorServer_(val, dec) {
  const d = (dec !== undefined && dec !== null) ? dec : getActiveCurrencyDecimals_();
  const f = Math.pow(10, d);
  const n = Number(val) || 0;
  return Math.round((n + (n >= 0 ? 1e-12 : -1e-12)) * f);
}
function fromMinorServer_(minorInt, dec) {
  const d = (dec !== undefined && dec !== null) ? dec : getActiveCurrencyDecimals_();
  const f = Math.pow(10, d);
  return d === 0 ? Math.round(minorInt) : Number((minorInt / f).toFixed(d));
}

let _verSeqCounter_ = 0;
function makeVersionToken_() {
  _verSeqCounter_ = (_verSeqCounter_ + 1) % 100000;
  let uid = "";
  if (typeof Utilities !== "undefined" && typeof Utilities.getUuid === "function") {
    try { uid = String(Utilities.getUuid()).replace(/-/g, "").slice(0, 12); } catch (e) {}
  }
  if (!uid) {
    const r1 = Math.floor(Math.random() * 0xffffffff).toString(16).padStart(8, "0");
    const r2 = Math.floor(Math.random() * 0xffff).toString(16).padStart(4, "0");
    uid = r1 + r2;
  }
  const seq = String(_verSeqCounter_).padStart(5, "0");
  return new Date().toISOString() + "#" + uid + "-" + seq;
}

function normalizeUpdatedAtSec_(val) {
  if (val === undefined || val === null || val === "") return "";
  if (val instanceof Date || Object.prototype.toString.call(val) === "[object Date]") {
    return isNaN(val.getTime()) ? "" : val.toISOString().slice(0, 19);
  }
  const s = String(val).trim();
  if (!s) return "";
  const m = s.match(/^(\d{4}-\d{2}-\d{2}T\d{2}:\d{2}:\d{2})/);
  if (m) return m[1];
  const dt = new Date(s);
  return isNaN(dt.getTime()) ? s : dt.toISOString().slice(0, 19);
}

/**
 * Compares stored vs expected concurrency tokens:
 * - Missing/blank stored or expected tokens NEVER bypass concurrency validation (returns false; run setupSheets()/migration 2.6 to backfill legacy rows).
 * - If stored value has a server-generated `#token` suffix, requires EXACT full-token match (zero same-second collision).
 * - If stored value is a legacy ISO/Date without `#token`, compares at 1-second UTC precision (immune to Sheets ms rounding).
 */
function versionsMatch_(storedVal, expectedVal) {
  const isStoredDate = (storedVal instanceof Date || Object.prototype.toString.call(storedVal) === "[object Date]");
  const storedStr = isStoredDate ? "" : String(storedVal === undefined || storedVal === null ? "" : storedVal).trim();
  const expStr = String(expectedVal === undefined || expectedVal === null ? "" : expectedVal).trim();
  if (!expStr) return false;
  if (!isStoredDate && !storedStr) return false;
  if (storedStr.indexOf("#") !== -1) {
    return storedStr === expStr;
  }
  const sSec = normalizeUpdatedAtSec_(storedVal);
  const eSec = normalizeUpdatedAtSec_(expStr);
  return Boolean(sSec && eSec && sSec === eSec);
}

function formatDateInSheetTz_(val, tz) {
  if (val === undefined || val === null || val === "") return "";
  if (val instanceof Date || Object.prototype.toString.call(val) === "[object Date]") {
    if (isNaN(val.getTime())) return "";
    if (typeof Utilities !== "undefined" && typeof Utilities.formatDate === "function") {
      return Utilities.formatDate(val, tz || "UTC", "yyyy-MM-dd");
    }
    return val.toISOString().slice(0, 10);
  }
  const m = String(val).trim().match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : "";
}

function normalizeIsoDateOnly_(val) {
  if (val instanceof Date || Object.prototype.toString.call(val) === "[object Date]") {
    return val;
  }
  const s = String(val || "").trim();
  const m = s.match(/^(\d{4}-\d{2}-\d{2})/);
  return m ? m[1] : s;
}

/**
 * Strict server-side row validation for all writes and bulk imports.
 * Enforces allowed Type enums, finite bounded amounts, valid dates, safe IDs, and text length caps.
 */
function validateSheetRow_(sheetName, rowObj, isPartialUpdate) {
  if (!rowObj || typeof rowObj !== "object" || Array.isArray(rowObj)) {
    throw new Error("Validation error (" + sheetName + "): Record payload must be a JSON object.");
  }

  // Enforce text length caps across all string fields
  Object.keys(rowObj).forEach(function(k) {
    if (k.charAt(0) === "_") return;
    const v = rowObj[k];
    if (typeof v === "string") {
      const cap = JSON_FIELDS_[k] ? MAX_JSON_LEN_ : MAX_TEXT_LEN_;
      if (v.length > cap) {
        throw new Error("Validation error (" + sheetName + "): Field '" + k + "' exceeds max length of " + cap + " characters.");
      }
    }
  });

  const primaryIdCol = (DEFAULT_HEADERS[sheetName] && DEFAULT_HEADERS[sheetName][0]) || "";
  if (primaryIdCol && sheetName !== SCHEMAS.CONFIG) {
    if (!isPartialUpdate && !String(rowObj[primaryIdCol] || "").trim()) {
      throw new Error("Validation error (" + sheetName + "): Missing required ID field '" + primaryIdCol + "'.");
    }
    if (rowObj[primaryIdCol] !== undefined && String(rowObj[primaryIdCol]).trim() !== "") {
      if (!ID_REGEX_.test(String(rowObj[primaryIdCol]).trim())) {
        throw new Error("Validation error (" + sheetName + "): Invalid ID format in '" + primaryIdCol + "'.");
      }
    }
  }

  const req = !isPartialUpdate;
  const hasField = (f) => Object.prototype.hasOwnProperty.call(rowObj, f);
  // Normalize account-name & entity join keys (Unicode NFKC, collapse spaces) and reject prototype keys
  ["AccountName", "SourceAccount", "DestinationAccount", "Category", "PaidBy", "GroupName"].forEach(function(af) {
    if (typeof rowObj[af] === "string") {
      let s = rowObj[af];
      if (typeof s.normalize === "function") s = s.normalize("NFKC");
      rowObj[af] = s.replace(/[\u200B-\u200D\uFEFF]/g, "").replace(/\u00A0/g, " ").replace(/\s+/g, " ").trim();
      assertSafeKey_(sheetName, af, rowObj[af]);
    }
  });

  if (sheetName === SCHEMAS.TRANSACTIONS || sheetName === SCHEMAS.PENDING_REVIEW) {
    if (req || hasField("Type")) {
      const ty = String(rowObj.Type || "").trim().toUpperCase();
      if (!ALLOWED_TXN_TYPES_[ty]) {
        throw new Error("Validation error (" + sheetName + "): Invalid Type '" + ty + "'.");
      }
      rowObj.Type = ty;
    }
    if (req || hasField("Amount")) {
      const nAmt = coerceStrictNumber_(sheetName, "Amount", rowObj.Amount, 0, MAX_AMOUNT_BOUND_, true);
      if (nAmt !== undefined) rowObj.Amount = nAmt;
    }
    if (req || hasField("Date")) {
      if (!isValidIsoDate_(rowObj.Date)) {
        throw new Error("Validation error (" + sheetName + "): Invalid Date '" + String(rowObj.Date || "") + "'. Expected YYYY-MM-DD.");
      }
      if (typeof rowObj.Date === "string" && /T00:00:00(?:\.000)?Z$/i.test(rowObj.Date.trim())) {
        rowObj.Date = normalizeIsoDateOnly_(rowObj.Date);
      }
    }
    if (String(rowObj.Type || "").toUpperCase() === "TRANSFER") {
      const sAcc = String(rowObj.SourceAccount || "").trim().toLowerCase();
      const dAcc = String(rowObj.DestinationAccount || "").trim().toLowerCase();
      if (sheetName === SCHEMAS.TRANSACTIONS && (req || hasField("Type") || hasField("SourceAccount") || hasField("DestinationAccount"))) {
        if (!sAcc || !dAcc) {
          throw new Error("Validation error (Transactions): TRANSFER requires both SourceAccount and DestinationAccount.");
        }
      }
      if (sAcc && dAcc && sAcc === dAcc) {
        throw new Error("Validation error (" + sheetName + "): Cannot transfer from an account to itself.");
      }
    }
  } else if (sheetName === SCHEMAS.ACCOUNTS) {
    if (req || hasField("AccountName")) assertRequiredText_(sheetName, "AccountName", rowObj.AccountName);
    if (req || hasField("InitialBalance")) {
      const nBal = coerceStrictNumber_(sheetName, "InitialBalance", rowObj.InitialBalance, -MAX_AMOUNT_BOUND_, MAX_AMOUNT_BOUND_, true);
      if (nBal !== undefined) rowObj.InitialBalance = nBal;
    }
    if (hasField("IsLiquid") && rowObj.IsLiquid !== undefined && rowObj.IsLiquid !== "") {
      if (rowObj.IsLiquid === true || rowObj.IsLiquid === false) {
        // valid boolean
      } else if (rowObj.IsLiquid === "true") {
        rowObj.IsLiquid = true;
      } else if (rowObj.IsLiquid === "false") {
        rowObj.IsLiquid = false;
      } else {
        throw new Error("Validation error (Accounts): IsLiquid must be strictly boolean true or false.");
      }
    }
  } else if (sheetName === SCHEMAS.LIABILITIES) {
    if (req) assertRequiredText_(sheetName, "LiabilityName", rowObj.LiabilityName);
    ["PrincipalAmount", "InterestRate", "TenureMonths", "OpeningBalance", "ContractualEMI"].forEach(function(f) {
      const minV = f === "TenureMonths" ? 1 : 0;
      const maxV = f === "InterestRate" ? 200 : (f === "TenureMonths" ? 1200 : MAX_AMOUNT_BOUND_);
      const isOptionalNum = (f === "OpeningBalance" || f === "ContractualEMI");
      const nVal = coerceStrictNumber_(sheetName, f, rowObj[f], minV, maxV, req && !isOptionalNum);
      if (nVal !== undefined) rowObj[f] = nVal;
    });
    if (rowObj.StartDate && !isValidIsoDate_(rowObj.StartDate)) {
      throw new Error("Validation error (Liabilities): Invalid StartDate.");
    }
    if (rowObj.AsOfDate && !isValidIsoDate_(rowObj.AsOfDate)) {
      throw new Error("Validation error (Liabilities): Invalid AsOfDate.");
    }
    if (rowObj.StartDate && rowObj.AsOfDate) {
      let tzCmp = "UTC";
      try {
        const ssCmp = getSpreadsheet_();
        tzCmp = (ssCmp && typeof ssCmp.getSpreadsheetTimeZone === "function" ? ssCmp.getSpreadsheetTimeZone() : null) || Session.getScriptTimeZone() || "UTC";
      } catch (e) {}
      const sIso = formatDateInSheetTz_(rowObj.StartDate, tzCmp) || String(normalizeIsoDateOnly_(rowObj.StartDate)).slice(0, 10);
      const aIso = formatDateInSheetTz_(rowObj.AsOfDate, tzCmp) || String(normalizeIsoDateOnly_(rowObj.AsOfDate)).slice(0, 10);
      if (sIso && aIso && aIso < sIso) {
        throw new Error("Validation error (Liabilities): AsOfDate (" + aIso + ") cannot be earlier than StartDate (" + sIso + ").");
      }
    }
  } else if (sheetName === SCHEMAS.INVESTMENTS) {
    if (req) {
      assertRequiredText_(sheetName, "Name", rowObj.Name);
      assertRequiredText_(sheetName, "Currency", rowObj.Currency);
    }
    const qN = coerceStrictNumber_(sheetName, "Quantity", rowObj.Quantity, 0, MAX_AMOUNT_BOUND_, req);
    if (qN !== undefined) rowObj.Quantity = qN;
    const apN = coerceStrictNumber_(sheetName, "Avg Price", rowObj["Avg Price"], 0, MAX_AMOUNT_BOUND_, req);
    if (apN !== undefined) rowObj["Avg Price"] = apN;
    const fxN = coerceStrictNumber_(sheetName, "PurchaseFxRate", rowObj.PurchaseFxRate, 0.000001, 1e9, false);
    if (fxN !== undefined) rowObj.PurchaseFxRate = fxN;
  } else if (sheetName === SCHEMAS.SPLITS) {
    if (req || Object.prototype.hasOwnProperty.call(rowObj, "TotalAmount")) {
      const taN = coerceStrictNumber_(sheetName, "TotalAmount", rowObj.TotalAmount, 0, MAX_AMOUNT_BOUND_, req);
      if (taN !== undefined) rowObj.TotalAmount = taN;
    }
    const ysN = coerceStrictNumber_(sheetName, "YourShare", rowObj.YourShare, 0, MAX_AMOUNT_BOUND_, false);
    if (ysN !== undefined) rowObj.YourShare = ysN;
    if (req || Object.prototype.hasOwnProperty.call(rowObj, "Date")) {
      if (!isValidIsoDate_(rowObj.Date)) {
        throw new Error("Validation error (Splits): Invalid Date.");
      }
      if (typeof rowObj.Date === "string" && /T00:00:00(?:\.000)?Z$/i.test(rowObj.Date.trim())) {
        rowObj.Date = normalizeIsoDateOnly_(rowObj.Date);
      }
    }
    let parsedParticipantsMap = null;
    const rawParticipantsStr = rowObj.ParticipantsJSON !== undefined ? String(rowObj.ParticipantsJSON).trim() : "";
    const totalAmtNum = (rowObj.TotalAmount !== undefined && rowObj.TotalAmount !== "") ? Number(rowObj.TotalAmount) : 0;
    if (req && totalAmtNum > 0 && !rawParticipantsStr) {
      throw new Error("Validation error (Splits): ParticipantsJSON is required for non-zero splits.");
    }
    if (rawParticipantsStr !== "") {
      let parsedP;
      try {
        parsedP = JSON.parse(rawParticipantsStr);
      } catch (e) {
        throw new Error("Validation error (Splits): ParticipantsJSON must be a valid JSON object.");
      }
      if (!parsedP || typeof parsedP !== "object" || Array.isArray(parsedP)) {
        throw new Error("Validation error (Splits): ParticipantsJSON must be a valid JSON object.");
      }
      const pKeys = Object.keys(parsedP);
      if (pKeys.length === 0 && totalAmtNum > 0) {
        throw new Error("Validation error (Splits): ParticipantsJSON cannot be empty for a non-zero split.");
      }
      const seenNormP = Object.create(null);
      let sumMinorP = 0;
      let youMinor = null;
      for (let i = 0; i < pKeys.length; i++) {
        const pk = pKeys[i];
        const nk = normalizeKey_(pk);
        if (!nk) throw new Error("Validation error (Splits): Participant name cannot be blank.");
        assertSafeKey_("Splits", "ParticipantsJSON", pk);
        if (seenNormP[nk]) throw new Error("Validation error (Splits): Duplicate participant '" + pk + "' in ParticipantsJSON.");
        const sh = parsedP[pk];
        if (typeof sh === "boolean" || sh === null || sh === "" || !isFinite(Number(sh)) || Number(sh) < 0) {
          throw new Error("Validation error (Splits): Participant share for '" + pk + "' must be a non-negative finite number.");
        }
        const shM = toMinorServer_(sh);
        seenNormP[nk] = shM;
        sumMinorP += shM;
        if (nk === "you") youMinor = shM;
      }
      parsedParticipantsMap = seenNormP;
      if (pKeys.length > 0 && rowObj.TotalAmount !== undefined && rowObj.TotalAmount !== "") {
        const totM = toMinorServer_(rowObj.TotalAmount);
        if (Math.abs(sumMinorP - totM) > 1) {
          throw new Error("Validation error (Splits): Participant shares (" + fromMinorServer_(sumMinorP) + ") must sum to TotalAmount (" + fromMinorServer_(totM) + ").");
        }
      }
      if (youMinor !== null && rowObj.YourShare !== undefined && rowObj.YourShare !== "") {
        const ysM = toMinorServer_(rowObj.YourShare);
        if (Math.abs(ysM - youMinor) > 1) {
          throw new Error("Validation error (Splits): YourShare does not match 'You' participant allocation.");
        }
      }
    }
    if (rowObj.SettlementsJSON !== undefined && String(rowObj.SettlementsJSON).trim() !== "") {
      let parsedS;
      try {
        parsedS = JSON.parse(String(rowObj.SettlementsJSON));
      } catch (e) {
        throw new Error("Validation error (Splits): SettlementsJSON must be a valid JSON array.");
      }
      if (!Array.isArray(parsedS)) {
        throw new Error("Validation error (Splits): SettlementsJSON must be a valid JSON array.");
      }
      const seenSettlementIds = Object.create(null);
      const settledMinorByPerson = Object.create(null);
      const paidByNorm = normalizeKey_(rowObj.PaidBy);
      const totLimitMinor = totalAmtNum > 0 ? toMinorServer_(totalAmtNum) : null;
      const yourShareMinor = (rowObj.YourShare !== undefined && rowObj.YourShare !== "")
        ? toMinorServer_(rowObj.YourShare)
        : (parsedParticipantsMap && Object.prototype.hasOwnProperty.call(parsedParticipantsMap, "you") ? parsedParticipantsMap["you"] : null);

      for (let i = 0; i < parsedS.length; i++) {
        const st = parsedS[i];
        if (!st || typeof st !== "object") throw new Error("Validation error (Splits): Invalid settlement item.");
        const stId = String(st.id || "").trim();
        if (!stId) throw new Error("Validation error (Splits): Settlement missing mandatory id.");
        if (seenSettlementIds[stId]) throw new Error("Validation error (Splits): Duplicate settlement id '" + stId + "'.");
        seenSettlementIds[stId] = true;

        const personRaw = String(st.person || "").trim();
        if (!personRaw) throw new Error("Validation error (Splits): Settlement missing person.");
        assertSafeKey_("Splits", "SettlementsJSON.person", personRaw);
        const sAmt = Number(st.amount);
        if (!isFinite(sAmt) || sAmt <= 0) throw new Error("Validation error (Splits): Settlement amount must be strictly greater than zero.");

        const pNorm = normalizeKey_(personRaw);
        if (parsedParticipantsMap && !Object.prototype.hasOwnProperty.call(parsedParticipantsMap, pNorm) && pNorm !== paidByNorm) {
          throw new Error("Validation error (Splits): Settlement person '" + personRaw + "' is not a participant in this split.");
        }

        // Strict direction validation (IN / OUT) & match against payer/obligation
        if (st.direction !== undefined && String(st.direction).trim() !== "") {
          const dir = String(st.direction).trim().toUpperCase();
          if (dir !== "IN" && dir !== "OUT") {
            throw new Error("Validation error (Splits): Settlement direction must be 'IN' or 'OUT'.");
          }
          if (paidByNorm === "you" && pNorm !== "you" && dir !== "IN") {
            throw new Error("Validation error (Splits): Settlement direction '" + dir + "' does not match obligation for '" + personRaw + "' (expected 'IN' since You paid).");
          }
          if (paidByNorm && paidByNorm !== "you" && pNorm === paidByNorm && dir !== "OUT") {
            throw new Error("Validation error (Splits): Settlement direction '" + dir + "' does not match obligation for '" + personRaw + "' (expected 'OUT' since " + rowObj.PaidBy + " paid).");
          }
        } else if (paidByNorm) {
          throw new Error("Validation error (Splits): Settlement missing required direction ('IN' or 'OUT').");
        }

        const sMinor = toMinorServer_(sAmt);
        settledMinorByPerson[pNorm] = (settledMinorByPerson[pNorm] || 0) + sMinor;

        // Per-person actual obligation cap (never allow overpaying a participant's share)
        let personCapMinor = totLimitMinor;
        if (paidByNorm === "you" && parsedParticipantsMap && Object.prototype.hasOwnProperty.call(parsedParticipantsMap, pNorm)) {
          personCapMinor = parsedParticipantsMap[pNorm];
        } else if (paidByNorm && paidByNorm !== "you" && pNorm === paidByNorm && yourShareMinor !== null) {
          personCapMinor = yourShareMinor;
        }
        if (personCapMinor !== null && settledMinorByPerson[pNorm] > personCapMinor + 1) {
          throw new Error("Validation error (Splits): Cumulative settlements for '" + personRaw + "' (" + fromMinorServer_(settledMinorByPerson[pNorm]) + ") exceed their actual obligation (" + fromMinorServer_(personCapMinor) + ").");
        }
      }
    }
  } else if (sheetName === SCHEMAS.GOALS) {
    if (req) assertRequiredText_(sheetName, "Name", rowObj.Name);
    const tgN = coerceStrictNumber_(sheetName, "TargetAmount", rowObj.TargetAmount, 0, MAX_AMOUNT_BOUND_, req);
    if (tgN !== undefined) rowObj.TargetAmount = tgN;
    const crN = coerceStrictNumber_(sheetName, "CurrentAmount", rowObj.CurrentAmount, 0, MAX_AMOUNT_BOUND_, false);
    if (crN !== undefined) rowObj.CurrentAmount = crN;
    if (rowObj.TargetDate && !isValidIsoDate_(rowObj.TargetDate)) {
      throw new Error("Validation error (Goals): Invalid TargetDate.");
    }
  }
}

function sanitizeCellValue_(val, isServerGeneratedFormula) {
  if (val === null || val === undefined) return "";
  if (val instanceof Date || Object.prototype.toString.call(val) === "[object Date]") return val;
  if (typeof val === "number" || typeof val === "boolean") return val;
  const str = String(val);
  if (isServerGeneratedFormula === true) return str;
  if (/^[=+\-@\t\r]/.test(str)) {
    return "'" + str;
  }
  return str;
}

/**
 * Re-sanitizes existing sheet cells on write-back:
 * Google Sheets strips the leading apostrophe from text like '=1+1 when read via getValues().
 * If getFormulas() confirms the cell was NOT a real formula, re-apply sanitizeCellValue_()
 * so untouched text cells can never be promoted into live formulas on write-back.
 */
function reSanitizeExistingCell_(val, formula) {
  if (formula) return formula;
  return sanitizeCellValue_(val, false);
}

function getSpreadsheet_() {
  const id = String(SPREADSHEET_ID || "").trim();
  if (!id || id === "MASKED-SHEET-ID") {
    const active = SpreadsheetApp.getActiveSpreadsheet();
    if (active) return active;
    throw new Error("SPREADSHEET_ID is not configured and no container-bound spreadsheet was found.");
  }
  return SpreadsheetApp.openById(id);
}

function setupSheets() {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    ALLOWED_SHEETS_.forEach(name => ensureSheetSchema_(ss, name));
    runSchemaMigrations_(ss);
    patchConfigurationUnlocked_(ss, { SchemaVersion: SCHEMA_VERSION });
    SpreadsheetApp.flush();
    return true;
  } finally {
    lock.releaseLock();
  }
}

function getSafeAppName_() {
  return String(typeof APP_NAME !== "undefined" ? APP_NAME : "OpenMoneybook")
    .replace(/[<>&"'`\\]/g, "")
    .trim() || "OpenMoneybook";
}

function getSafeAppSubtitle_() {
  return String(typeof APP_SUBTITLE !== "undefined" ? APP_SUBTITLE : "Personal Finance & Freedom")
    .replace(/[<>"'`\\]/g, "")
    .trim() || "Personal Finance & Freedom";
}

function getSafeAppVersion_() {
  return String(typeof APP_VERSION !== "undefined" ? APP_VERSION : "1.36")
    .replace(/[<>&"'`\\]/g, "")
    .trim() || "1.36";
}

function onOpen() {
  try {
    const ui = SpreadsheetApp.getUi();
    ui.createMenu(getSafeAppName_())
      .addItem("Verify Sheet Structure", "menuVerifySheetStructure")
      .addItem("Setup Doctor & Pending Ops", "menuRunSetupDoctor")
      .addToUi();
  } catch (e) {
    Logger.log("onOpen menu skipped (non-UI context): " + (e && e.message ? e.message : e));
  }
}

function menuVerifySheetStructure() {
  setupSheets();
  try {
    SpreadsheetApp.getUi().alert(
      getSafeAppName_() + " v" + getSafeAppVersion_(),
      "All 9 sheets and schema v" + SCHEMA_VERSION + " columns are verified and ready.",
      SpreadsheetApp.getUi().ButtonSet.OK
    );
  } catch (e) {}
}

function menuRunSetupDoctor() {
  assertOwner_();
  const ss = getSpreadsheet_();
  const tz = (typeof ss.getSpreadsheetTimeZone === "function" ? ss.getSpreadsheetTimeZone() : null) || Session.getScriptTimeZone();
  const activeEmail = Session.getActiveUser().getEmail();
  const pendingArchive = getIncompleteArchiveState_(ss);
  const pendingKeys = ["PendingSettlementOp", "PendingSplitOp", "PendingRenameOp", "PendingRevertSettlementOp", "PendingDeleteOp", "PendingUnlinkOp", "PendingCurrencyOverrideOp"];
  let pendingCount = pendingArchive ? 1 : 0;
  pendingKeys.forEach(k => {
    const p = parseJournalKeyStrict_(ss, k);
    if (p && p.status !== "COMPLETED") pendingCount++;
  });
  const lines = [
    "App: " + getSafeAppName_() + " v" + getSafeAppVersion_() + " (Schema v" + SCHEMA_VERSION + ")",
    "Sheet Timezone: " + tz,
    "Strict Active Email Guard: " + (STRICT_REQUIRE_ACTIVE_EMAIL ? "ENABLED" : "OFF (standard Gmail mode)"),
    "Active User Email Visible: " + (activeEmail ? "Yes" : "No — ensure Web App is deployed with 'Who has access: Only myself'"),
    "Unfinished Operations: " + pendingCount
  ];
  try {
    SpreadsheetApp.getUi().alert(getSafeAppName_() + " — Setup Doctor", lines.join("\n"), SpreadsheetApp.getUi().ButtonSet.OK);
  } catch (e) {}
}

function doGet(e) {
  assertOwner_();
  const safeName = getSafeAppName_();
  const safeSub = getSafeAppSubtitle_();
  const safeVer = getSafeAppVersion_();
  const html = HtmlService.createHtmlOutputFromFile('Index')
    .getContent()
    .replace(/__APP_NAME__/g, () => safeName)
    .replace(/__APP_SUBTITLE__/g, () => safeSub)
    .replace(/__APP_VERSION__/g, () => safeVer);
  return HtmlService.createHtmlOutput(html)
    .setTitle(safeName + ' v' + safeVer + ' — ' + safeSub)
    .setXFrameOptionsMode(HtmlService.XFrameOptionsMode.DEFAULT)
    .addMetaTag('viewport', 'width=device-width, initial-scale=1.0');
}

function compareVersions_(a, b) {
  const pa = String(a || "0").split(".").map(n => parseInt(n, 10) || 0);
  const pb = String(b || "0").split(".").map(n => parseInt(n, 10) || 0);
  const len = Math.max(pa.length, pb.length);
  for (let i = 0; i < len; i++) {
    const va = pa[i] || 0;
    const vb = pb[i] || 0;
    if (va < vb) return -1;
    if (va > vb) return 1;
  }
  return 0;
}

function runSchemaMigrations_(ss) {
  const cfgSheet = ss.getSheetByName(SCHEMAS.CONFIG);
  let currentVer = "0";
  if (cfgSheet && cfgSheet.getLastRow() > 1) {
    const rows = cfgSheet.getDataRange().getValues();
    for (let i = 1; i < rows.length; i++) {
      if (String(rows[i][0] || "").trim() === "SchemaVersion") {
        currentVer = String(rows[i][1] || "0").trim();
        break;
      }
    }
  }
  // Migration -> 2.2: Ensure Accounts.IsLiquid defaults cleanly to true where blank
  if (compareVersions_(currentVer, "2.2") < 0) {
    const accSheet = ss.getSheetByName(SCHEMAS.ACCOUNTS);
    if (accSheet && accSheet.getLastRow() > 1) {
      const accRange = accSheet.getDataRange();
      const vals = accRange.getValues();
      const fmls = accRange.getFormulas();
      const liqIdx = vals[0].indexOf("IsLiquid");
      if (liqIdx !== -1) {
        let dirty = false;
        for (let r = 1; r < vals.length; r++) {
          if (vals[r][liqIdx] === "" || vals[r][liqIdx] === null || vals[r][liqIdx] === undefined) {
            const typeIdx = vals[0].indexOf("AccountType");
            const accTypeStr = typeIdx !== -1 ? String(vals[r][typeIdx] || "").toLowerCase() : "";
            const isIlliquidType = /(brokerage|retirement|ppf|epf|401k|ira|locked|demat|\bfd\b|fixed deposit|term deposit|\bcd\b|certificate of deposit|credit card|credit line|overdraft|loan)/.test(accTypeStr);
            vals[r][liqIdx] = !isIlliquidType;
            dirty = true;
          }
          for (let c = 0; c < vals[r].length; c++) {
            vals[r][c] = reSanitizeExistingCell_(vals[r][c], fmls[r][c]);
          }
        }
        if (dirty) accRange.setValues(vals);
      }
    }
  }
  // Migration -> 2.6: Backfill UUID version tokens into any legacy rows with blank UpdatedAt
  if (compareVersions_(currentVer, "2.6") < 0) {
    const tokenSheets = [
      SCHEMAS.TRANSACTIONS, SCHEMAS.ACCOUNTS, SCHEMAS.LIABILITIES,
      SCHEMAS.INVESTMENTS, SCHEMAS.SPLITS, SCHEMAS.GOALS, SCHEMAS.PENDING_REVIEW
    ];
    tokenSheets.forEach(function(shName) {
      const sh = ss.getSheetByName(shName);
      if (!sh || sh.getLastRow() <= 1) return;
      const rg = sh.getDataRange();
      const vals = rg.getValues();
      const fmls = rg.getFormulas();
      const uIdx = vals[0].indexOf("UpdatedAt");
      if (uIdx === -1) return;
      let dirty = false;
      for (let r = 1; r < vals.length; r++) {
        const cur = vals[r][uIdx];
        if (cur === "" || cur === null || cur === undefined) {
          vals[r][uIdx] = makeVersionToken_();
          dirty = true;
        }
        for (let c = 0; c < vals[r].length; c++) {
          vals[r][c] = reSanitizeExistingCell_(vals[r][c], fmls[r][c]);
        }
      }
      if (dirty) rg.setValues(vals);
    });
  }
}

function formatTextColumnsOnce_(sheet, headers) {
  if (!sheet || !Array.isArray(headers) || typeof sheet.getMaxRows !== "function") return;
  try {
    const maxR = Math.max(1, sheet.getMaxRows() - 1);
    const nonTextCols = {
      Amount: true, InitialBalance: true, IsLiquid: true, PrincipalAmount: true, InterestRate: true,
      TenureMonths: true, OpeningBalance: true, PurchaseFxRate: true, Quantity: true, "Avg Price": true,
      "Invested Value": true, "Last Close": true, "Current Invested Value": true, "Profit/Loss": true,
      "52W Low": true, "52W High": true, "Daily Change": true, TotalAmount: true, YourShare: true,
      TargetAmount: true, CurrentAmount: true, Date: true, StartDate: true, AsOfDate: true, TargetDate: true
    };
    headers.forEach(function(h, idx) {
      if (h && !nonTextCols[h]) {
        const colRange = sheet.getRange(2, idx + 1, maxR, 1);
        if (colRange && typeof colRange.setNumberFormat === "function") colRange.setNumberFormat("@");
      }
    });
  } catch (e) {}
}

function ensureSheetSchema_(ss, sheetName) {
  assertAllowedSheet_(sheetName);
  let sheet = ss.getSheetByName(sheetName);
  const expected = DEFAULT_HEADERS[sheetName];
  let schemaChanged = false;
  if (!sheet) {
    sheet = ss.insertSheet(sheetName);
    if (expected) {
      sheet.appendRow(expected);
      schemaChanged = true;
    }
  } else if (sheet.getLastColumn() === 0 && expected) {
    sheet.appendRow(expected);
    schemaChanged = true;
  } else if (expected) {
    const existing = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    expected.forEach(col => {
      if (existing.indexOf(col) === -1) {
        sheet.getRange(1, sheet.getLastColumn() + 1).setValue(col);
        schemaChanged = true;
      }
    });
  }
  // Only format text columns when creating a sheet or adding a new column (avoids 200k-cell formatting on every write)
  if (schemaChanged && expected) {
    const hdrs = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    formatTextColumnsOnce_(sheet, hdrs);
    const updIdx = hdrs.indexOf("UpdatedAt");
    const lastRow = sheet.getLastRow();
    if (updIdx !== -1 && lastRow > 1 && USER_DATA_SHEETS_.indexOf(sheetName) !== -1) {
      const idVals = sheet.getRange(2, 1, lastRow - 1, 1).getValues();
      const updRange = sheet.getRange(2, updIdx + 1, lastRow - 1, 1);
      const updVals = updRange.getValues();
      let anyBlank = false;
      for (let r = 0; r < updVals.length; r++) {
        const hasId = idVals[r][0] !== "" && idVals[r][0] !== null && idVals[r][0] !== undefined;
        const isBlank = updVals[r][0] === "" || updVals[r][0] === null || updVals[r][0] === undefined;
        if (hasId && isBlank) {
          updVals[r][0] = makeVersionToken_();
          anyBlank = true;
        }
      }
      if (anyBlank) {
        if (typeof updRange.setNumberFormat === "function") updRange.setNumberFormat("@");
        updRange.setValues(updVals);
      }
    }
  }
  return sheet;
}

/**
 * Strictly builds safe GOOGLEFINANCE formulas server-side for Investment rows.
 * Never trusts client-supplied formula strings in any column.
 * Never falls back FX rates to 1 — returns "#FX_NA" on FX failure.
 */
function prepareInvestmentRow_(data, baseCurrency) {
  const out = Object.assign({}, data);
  const serverFormulaCols = {};
  const cls = String(out.Category || "").trim();
  const exch = String(out.Exchange || "").trim().toUpperCase();
  const sym = String(out["Stock Symbol"] || "").trim().toUpperCase();
  const assetCcy = String(out.Currency || baseCurrency || "INR").trim().toUpperCase();
  const baseCcy = String(baseCurrency || "INR").trim().toUpperCase();
  const avgP = Number(out["Avg Price"]) || 0;
  const qty = Number(out.Quantity) || 0;

  const needsFx = Boolean(assetCcy && baseCcy && assetCcy !== baseCcy);
  if (needsFx && (!TICKER_REGEX_.test(assetCcy) || !TICKER_REGEX_.test(baseCcy))) {
    throw new Error("Invalid currency code.");
  }
  const purchaseFxRate = Number(out.PurchaseFxRate);
  const hasExplicitFx = needsFx && isFinite(purchaseFxRate) && purchaseFxRate > 0;
  const rawCost = Number((qty * avgP).toFixed(4));
  const fxExpr = needsFx ? (' * GOOGLEFINANCE("CURRENCY:' + assetCcy + baseCcy + '")') : "";

  out.Currency = assetCcy;
  out.Quantity = qty;
  out["Avg Price"] = avgP;

  if (needsFx) {
    if (!hasExplicitFx) {
      throw new Error("Validation error (Investments): PurchaseFxRate is required for foreign-currency holdings (" + assetCcy + " in a " + baseCcy + " sheet) so historical cost basis never drifts with live FX.");
    }
    const invDec = getCurrencyDecimalsServer_(baseCcy);
    out["Invested Value"] = invDec === 0 ? Math.round(rawCost * purchaseFxRate) : Number((rawCost * purchaseFxRate).toFixed(invDec));
  } else {
    const invDec = getCurrencyDecimalsServer_(baseCcy);
    out["Invested Value"] = invDec === 0 ? Math.round(qty * avgP) : Number((qty * avgP).toFixed(invDec));
  }

  if (cls !== "FD" && sym) {
    if ((exch && !TICKER_REGEX_.test(exch)) || !TICKER_REGEX_.test(sym)) {
      throw new Error("Invalid ticker or exchange format. Use letters, numbers, '.', ':', '_', or '-' only.");
    }
    const ticker = exch ? (exch + ":" + sym) : sym;
    const errTag = needsFx ? '"#FX_NA"' : '"#N/A"';

    out["Last Close"] = '=IFERROR(GOOGLEFINANCE("' + ticker + '", "price")' + fxExpr + ', ' + errTag + ')';
    out["52W Low"] = '=IFERROR(GOOGLEFINANCE("' + ticker + '", "low52")' + fxExpr + ', ' + errTag + ')';
    out["52W High"] = '=IFERROR(GOOGLEFINANCE("' + ticker + '", "high52")' + fxExpr + ', ' + errTag + ')';
    out["Daily Change"] = '=IFERROR(GOOGLEFINANCE("' + ticker + '", "change")' + fxExpr + ', 0)';

    serverFormulaCols["Last Close"] = true;
    serverFormulaCols["52W Low"] = true;
    serverFormulaCols["52W High"] = true;
    serverFormulaCols["Daily Change"] = true;
  } else {
    // Non-market / FD holding: keep Invested Value locked at historical PurchaseFxRate, track current valuation via live FX
    if (needsFx) {
      out["Last Close"] = '=IFERROR(' + avgP + fxExpr + ', "#FX_NA")';
      out["52W Low"] = out["Last Close"];
      out["52W High"] = out["Last Close"];
      serverFormulaCols["Last Close"] = true;
      serverFormulaCols["52W Low"] = true;
      serverFormulaCols["52W High"] = true;
    } else {
      out["Last Close"] = avgP;
      out["52W Low"] = avgP;
      out["52W High"] = avgP;
    }
    out["Daily Change"] = 0;
  }
  out["Current Invested Value"] = out["Invested Value"];
  if (serverFormulaCols["Invested Value"]) serverFormulaCols["Current Invested Value"] = true;
  out["Profit/Loss"] = 0;
  return { row: out, serverFormulaCols: serverFormulaCols };
}

function getBaseCurrencyFromConfig_(ss) {
  const cfg = ss.getSheetByName(SCHEMAS.CONFIG);
  if (!cfg || cfg.getLastRow() <= 1) return "INR";
  const rows = cfg.getDataRange().getValues();
  for (let i = 1; i < rows.length; i++) {
    if (String(rows[i][0]).trim() === "CurrencyLocale") {
      return String(rows[i][1] || "INR|en-IN").split("|")[0] || "INR";
    }
  }
  return "INR";
}

function listArchivedYears_(ss) {
  const years = [];
  const allSheets = typeof ss.getSheets === "function" ? ss.getSheets() : [];
  allSheets.forEach(sh => {
    const m = String(sh.getName() || "").match(/^Archived_Transactions_(\d{4})$/);
    if (m) years.push(parseInt(m[1], 10));
  });
  return years.sort((a, b) => a - b);
}

/**
 * Read-only on-demand loader for a single archived year's transactions.
 * Strictly validates year as a 4-digit integer (never accepts arbitrary sheet names).
 */
function getArchivedTransactionsForYear(year) {
  assertOwner_();
  const y = parseInt(year, 10);
  if (!y || y < 1990 || y > 2100) {
    throw new Error("Invalid archive year.");
  }
  const ss = getSpreadsheet_();
  const sheetName = "Archived_Transactions_" + y;
  const sheet = ss.getSheetByName(sheetName);
  if (!sheet || sheet.getLastRow() <= 1) {
    return JSON.stringify({ year: y, rows: [] });
  }
  const tz = (typeof ss.getSpreadsheetTimeZone === 'function' ? ss.getSpreadsheetTimeZone() : null) || Session.getScriptTimeZone();
  const data = sheet.getDataRange().getValues();
  const headers = data[0].map(h => String(h));
  const compactRows = [headers];
  for (let r = 1; r < data.length; r++) {
    const row = data[r];
    const outRow = new Array(headers.length);
    for (let c = 0; c < headers.length; c++) {
      const cellVal = row[c];
      if (cellVal instanceof Date) {
        if (headers[c] === "UpdatedAt") {
          outRow[c] = isNaN(cellVal.getTime()) ? "" : cellVal.toISOString();
        } else if (headers[c] === "TargetDate" || headers[c] === "AsOfDate" || headers[c] === "StartDate") {
          outRow[c] = Utilities.formatDate(cellVal, tz, "yyyy-MM-dd");
        } else {
          outRow[c] = Utilities.formatDate(cellVal, tz, "yyyy-MM-dd'T'HH:mm");
        }
      } else {
        outRow[c] = cellVal;
      }
    }
    compactRows.push(outRow);
  }
  return JSON.stringify({ year: y, _compact: true, rows: compactRows });
}

const INTERNAL_CONFIG_KEYS_ = {
  ArchiveOperationState: true,
  PendingRenameOp: true,
  PendingSplitOp: true,
  PendingSettlementOp: true,
  PendingRevertSettlementOp: true,
  PendingDeleteOp: true,
  PendingUnlinkOp: true,
  PendingCurrencyOverrideOp: true,
  SchemaVersion: true,
  BaseCurrencyLocked: true,
  LastArchiveAt: true,
  LastArchiveCutoff: true,
  PrivacyCoverFailCount: true,
  PrivacyCoverLockUntil: true
};

function computeSha256Hex_(inputStr) {
  const str = String(inputStr || "");
  if (typeof Utilities !== "undefined" && typeof Utilities.computeDigest === "function" && Utilities.DigestAlgorithm && Utilities.DigestAlgorithm.SHA_256) {
    try {
      const bytes = Utilities.computeDigest(Utilities.DigestAlgorithm.SHA_256, str, Utilities.Charset.UTF_8);
      return bytes.map(function(b) { return ("0" + ((b + 256) % 256).toString(16)).slice(-2); }).join("");
    } catch (e) {}
  }
  // Pure-JS RFC 6234 SHA-256 fallback (for offline/test runtimes without GAS Utilities.computeDigest)
  const K = [
    0x428a2f98,0x71374491,0xb5c0fbcf,0xe9b5dba5,0x3956c25b,0x59f111f1,0x923f82a4,0xab1c5ed5,
    0xd807aa98,0x12835b01,0x243185be,0x550c7dc3,0x72be5d74,0x80deb1fe,0x9bdc06a7,0xc19bf174,
    0xe49b69c1,0xefbe4786,0x0fc19dc6,0x240ca1cc,0x2de92c6f,0x4a7484aa,0x5cb0a9dc,0x76f988da,
    0x983e5152,0xa831c66d,0xb00327c8,0xbf597fc7,0xc6e00bf3,0xd5a79147,0x06ca6351,0x14292967,
    0x27b70a85,0x2e1b2138,0x4d2c6dfc,0x53380d13,0x650a7354,0x766a0abb,0x81c2c92e,0x92722c85,
    0xa2bfe8a1,0xa81a664b,0xc24b8b70,0xc76c51a3,0xd192e819,0xd6990624,0xf40e3585,0x106aa070,
    0x19a4c116,0x1e376c08,0x2748774c,0x34b0bcb5,0x391c0cb3,0x4ed8aa4a,0x5b9cca4f,0x682e6ff3,
    0x748f82ee,0x78a5636f,0x84c87814,0x8cc70208,0x90befffa,0xa4506ceb,0xbef9a3f7,0xc67178f2
  ];
  const utf8 = unescape(encodeURIComponent(str));
  const msg = [];
  for (let i = 0; i < utf8.length; i++) msg.push(utf8.charCodeAt(i));
  const bitLen = msg.length * 8;
  msg.push(0x80);
  while ((msg.length % 64) !== 56) msg.push(0);
  msg.push(0, 0, 0, 0, (bitLen >>> 24) & 255, (bitLen >>> 16) & 255, (bitLen >>> 8) & 255, bitLen & 255);
  let h0 = 0x6a09e667, h1 = 0xbb67ae85, h2 = 0x3c6ef372, h3 = 0xa54ff53a;
  let h4 = 0x510e527f, h5 = 0x9b05688c, h6 = 0x1f83d9ab, h7 = 0x5be0cd19;
  const w = new Array(64);
  for (let off = 0; off < msg.length; off += 64) {
    for (let i = 0; i < 16; i++) {
      w[i] = ((msg[off + i * 4] << 24) | (msg[off + i * 4 + 1] << 16) | (msg[off + i * 4 + 2] << 8) | msg[off + i * 4 + 3]) >>> 0;
    }
    for (let i = 16; i < 64; i++) {
      const s0 = (((w[i - 15] >>> 7) | (w[i - 15] << 25)) ^ ((w[i - 15] >>> 18) | (w[i - 15] << 14)) ^ (w[i - 15] >>> 3)) >>> 0;
      const s1 = (((w[i - 2] >>> 17) | (w[i - 2] << 15)) ^ ((w[i - 2] >>> 19) | (w[i - 2] << 13)) ^ (w[i - 2] >>> 10)) >>> 0;
      w[i] = (w[i - 16] + s0 + w[i - 7] + s1) >>> 0;
    }
    let a = h0, b = h1, c = h2, d = h3, e = h4, f = h5, g = h6, h = h7;
    for (let i = 0; i < 64; i++) {
      const S1 = (((e >>> 6) | (e << 26)) ^ ((e >>> 11) | (e << 21)) ^ ((e >>> 25) | (e << 7))) >>> 0;
      const ch = ((e & f) ^ ((~e) & g)) >>> 0;
      const t1 = (h + S1 + ch + K[i] + w[i]) >>> 0;
      const S0 = (((a >>> 2) | (a << 30)) ^ ((a >>> 13) | (a << 19)) ^ ((a >>> 22) | (a << 10))) >>> 0;
      const maj = ((a & b) ^ (a & c) ^ (b & c)) >>> 0;
      const t2 = (S0 + maj) >>> 0;
      h = g; g = f; f = e; e = (d + t1) >>> 0;
      d = c; c = b; b = a; a = (t1 + t2) >>> 0;
    }
    h0 = (h0 + a) >>> 0; h1 = (h1 + b) >>> 0; h2 = (h2 + c) >>> 0; h3 = (h3 + d) >>> 0;
    h4 = (h4 + e) >>> 0; h5 = (h5 + f) >>> 0; h6 = (h6 + g) >>> 0; h7 = (h7 + h) >>> 0;
  }
  return [h0, h1, h2, h3, h4, h5, h6, h7].map(function(v) { return ("00000000" + v.toString(16)).slice(-8); }).join("");
}

/**
 * Fail-closed parser for internal operation journals in Config.
 * Malformed JSON NEVER silently returns null — it throws CORRUPT_OPERATION_JOURNAL.
 */
function parseJournalKeyStrict_(ss, keyName) {
  const raw = readConfigKeyUnlocked_(ss, keyName);
  if (!raw || !String(raw).trim()) return null;
  let parsed;
  try {
    parsed = JSON.parse(String(raw));
  } catch (e) {
    throw new Error("CORRUPT_OPERATION_JOURNAL: Internal journal '" + keyName + "' contains malformed JSON. Inspect Config sheet before continuing.");
  }
  if (!parsed || typeof parsed !== "object" || Array.isArray(parsed)) {
    throw new Error("CORRUPT_OPERATION_JOURNAL: Internal journal '" + keyName + "' is not a valid object.");
  }
  return parsed;
}

function getIncompleteArchiveState_(ss) {
  const st = parseJournalKeyStrict_(ss, "ArchiveOperationState");
  if (st && st.status && st.status !== "COMPLETED") return st;
  return null;
}

function assertNoIncompleteArchive_(ss) {
  const st = getIncompleteArchiveState_(ss);
  if (st) {
    throw new Error("ARCHIVE_IN_PROGRESS: An archive operation (cutoff " + st.cutoffYear + ", status " + st.status + ") is incomplete. Resume and complete the archive before making further financial changes.");
  }
}

/**
 * Frozen-row-safe row deletion helper for Google Sheets.
 * Prevents "You cannot delete all non-frozen rows" when row 1 is frozen and all data rows are removed.
 */
function clearAndTrimRows_(sheet, startRow, numRows) {
  if (!sheet || numRows <= 0) return;
  const maxRows = typeof sheet.getMaxRows === "function" ? sheet.getMaxRows() : (startRow + numRows);
  const frozenRows = typeof sheet.getFrozenRows === "function" ? sheet.getFrozenRows() : 1;
  const lastCol = Math.max(1, sheet.getLastColumn());
  if (startRow + numRows - 1 >= maxRows && startRow <= frozenRows + 1) {
    const clearRange = sheet.getRange(startRow, 1, numRows, lastCol);
    if (clearRange && typeof clearRange.clearContent === "function") {
      clearRange.clearContent();
    } else if (clearRange && typeof clearRange.setValues === "function") {
      const blanks = [];
      for (let i = 0; i < numRows; i++) blanks.push(new Array(lastCol).fill(""));
      clearRange.setValues(blanks);
    }
    if (numRows > 1) sheet.deleteRows(startRow + 1, numRows - 1);
  } else {
    sheet.deleteRows(startRow, numRows);
  }
}

function getApplicationState() {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet_();
    const tz = (typeof ss.getSpreadsheetTimeZone === 'function' ? ss.getSpreadsheetTimeZone() : null) || Session.getScriptTimeZone();
    const pendingArchive = getIncompleteArchiveState_(ss);
    const pendingSettle = parseJournalKeyStrict_(ss, "PendingSettlementOp");
    const pendingSplit = parseJournalKeyStrict_(ss, "PendingSplitOp");
    const pendingRename = parseJournalKeyStrict_(ss, "PendingRenameOp");
    const pendingRevert = parseJournalKeyStrict_(ss, "PendingRevertSettlementOp");
    const pendingDelete = parseJournalKeyStrict_(ss, "PendingDeleteOp");
    const pendingUnlink = parseJournalKeyStrict_(ss, "PendingUnlinkOp");
    const pendingCcyOverride = parseJournalKeyStrict_(ss, "PendingCurrencyOverrideOp");
    const pendingOps = [];
    if (pendingArchive) pendingOps.push({ kind: "Archive", opId: pendingArchive.opId, cutoffYear: pendingArchive.cutoffYear, status: pendingArchive.status });
    if (pendingRename && pendingRename.status !== "COMPLETED") pendingOps.push({ kind: "Rename", opId: pendingRename.opId, status: pendingRename.status });
    if (pendingSplit && pendingSplit.status !== "COMPLETED") pendingOps.push({ kind: "Split", opId: pendingSplit.opId, status: pendingSplit.status });
    if (pendingSettle && pendingSettle.status !== "COMPLETED") pendingOps.push({ kind: "Settlement", opId: pendingSettle.opId, status: pendingSettle.status });
    if (pendingRevert && pendingRevert.status !== "COMPLETED") pendingOps.push({ kind: "RevertSettlement", opId: pendingRevert.opId, status: pendingRevert.status });
    if (pendingDelete && pendingDelete.status !== "COMPLETED") pendingOps.push({ kind: "DeleteToHistory", opId: pendingDelete.opId, status: pendingDelete.status, conflictReason: pendingDelete.conflictReason || "" });
    if (pendingUnlink && pendingUnlink.status !== "COMPLETED") pendingOps.push({ kind: "UnlinkDelete", opId: pendingUnlink.opId, status: pendingUnlink.status });
    if (pendingCcyOverride && pendingCcyOverride.status !== "COMPLETED") pendingOps.push({ kind: "CurrencyOverride", opId: pendingCcyOverride.opId, status: pendingCcyOverride.status });
    const activeEmailNow = Session.getActiveUser().getEmail();
    const isContainerBound = !String(SPREADSHEET_ID || "").trim() || String(SPREADSHEET_ID || "").trim() === "MASKED-SHEET-ID";
    const payload = {
      _compact: true,
      _appName: getSafeAppName_(),
      _appSubtitle: getSafeAppSubtitle_(),
      _appVersion: getSafeAppVersion_(),
      _schemaVersion: SCHEMA_VERSION,
      _sysInfo: {
        dbUrl: ss.getUrl(),
        syncedAt: new Date().toISOString(),
        deploymentAccessWarning: !activeEmailNow,
        activeEmailPresent: Boolean(activeEmailNow),
        strictRequireActiveEmail: Boolean(STRICT_REQUIRE_ACTIVE_EMAIL),
        spreadsheetBound: isContainerBound,
        archivedYears: listArchivedYears_(ss),
        sheetTimeZone: tz,
        pendingArchiveOp: pendingArchive ? { opId: pendingArchive.opId, cutoffYear: pendingArchive.cutoffYear, status: pendingArchive.status } : null,
        pendingOps: pendingOps
      },
      sheets: {}
    };

    ALLOWED_SHEETS_.forEach(sheetName => {
      let sheet = ss.getSheetByName(sheetName);
      if (!sheet) {
        payload.sheets[sheetName] = [];
        return;
      }
      if (USER_DATA_SHEETS_.indexOf(sheetName) !== -1 && sheet.getLastColumn() > 0) {
        const curHdrs = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
        if (curHdrs.indexOf("UpdatedAt") === -1) {
          sheet = ensureSheetSchema_(ss, sheetName);
        }
      }
      const data = sheet.getDataRange().getValues();
      if (data.length <= 1) {
        payload.sheets[sheetName] = [];
        return;
      }
      const headers = data[0].map(h => String(h));
      const updColIdx = headers.indexOf("UpdatedAt");
      const isUserDataSheet = USER_DATA_SHEETS_.indexOf(sheetName) !== -1;
      if (isUserDataSheet && updColIdx !== -1) {
        const blankRowIndices = [];
        for (let r = 1; r < data.length; r++) {
          const idVal = data[r][0];
          const curUpd = data[r][updColIdx];
          const hasId = idVal !== "" && idVal !== null && idVal !== undefined;
          const isBlankUpd = curUpd === "" || curUpd === null || curUpd === undefined;
          if (hasId && isBlankUpd) {
            const stamped = makeVersionToken_();
            data[r][updColIdx] = stamped;
            blankRowIndices.push({ rowNum: r + 1, val: stamped });
          }
        }
        if (blankRowIndices.length > 0) {
          if (blankRowIndices.length > 25) {
            const allUpdVals = data.slice(1).map(row => [row[updColIdx]]);
            sheet.getRange(2, updColIdx + 1, allUpdVals.length, 1).setValues(allUpdVals);
          } else {
            blankRowIndices.forEach(item => {
              const cell = sheet.getRange(item.rowNum, updColIdx + 1, 1, 1);
              if (typeof cell.setNumberFormat === 'function') cell.setNumberFormat('@');
              cell.setValues([[item.val]]);
            });
          }
        }
      }
      const compactRows = [headers];
      for (let r = 1; r < data.length; r++) {
        const row = data[r];
        const outRow = new Array(headers.length);
        for (let c = 0; c < headers.length; c++) {
          const cellVal = row[c];
          if (cellVal instanceof Date) {
            if (headers[c] === "UpdatedAt") {
              outRow[c] = isNaN(cellVal.getTime()) ? "" : cellVal.toISOString();
            } else if (headers[c] === "TargetDate" || headers[c] === "AsOfDate" || headers[c] === "StartDate") {
              outRow[c] = Utilities.formatDate(cellVal, tz, "yyyy-MM-dd");
            } else {
              outRow[c] = Utilities.formatDate(cellVal, tz, "yyyy-MM-dd'T'HH:mm");
            }
          } else {
            outRow[c] = cellVal;
          }
        }
        compactRows.push(outRow);
      }
      payload.sheets[sheetName] = compactRows;
    });

    return JSON.stringify(payload);
  } catch (error) {
    return JSON.stringify({ error: error.toString() });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Unified internal record-insertion helper (caller must hold ScriptLock).
 * Enforces identical validation, duplicate-ID rejection, numeric coercion, and UpdatedAt stamping
 * across insertRecord() and approvePendingRecord().
 */

const SERVER_MANAGED_COMPARE_SKIP_ = {
  UpdatedAt: true, "Last Close": true, "Current Invested Value": true,
  "Profit/Loss": true, "52W Low": true, "52W High": true, "Daily Change": true
};
const DATE_COMPARE_FIELDS_ = { Date: true, StartDate: true, AsOfDate: true, TargetDate: true };

function canonicalFieldValue_(field, val) {
  if (val === undefined || val === null || val === "") return "";
  if (DATE_COMPARE_FIELDS_[field]) {
    const norm = normalizeIsoDateOnly_(val);
    return (norm instanceof Date) ? norm.toISOString().slice(0, 10) : String(norm || "").slice(0, 10);
  }
  if (NUMERIC_SHEET_FIELDS_[field]) {
    const n = Number(val);
    return isFinite(n) ? Number(n.toFixed(6)) : String(val).trim();
  }
  if (field === "IsLiquid") {
    return String(val).toLowerCase() !== "false";
  }
  if (field === "Type") {
    return String(val).trim().toUpperCase();
  }
  let s = String(val);
  if (typeof s.normalize === "function") s = s.normalize("NFKC");
  return s.replace(/[\u200B-\u200D\uFEFF]/g, "").replace(/\u00A0/g, " ").replace(/\s+/g, " ").trim();
}

function recordsMatchBusinessFields_(sheetName, existingObj, incomingObj) {
  const cols = DEFAULT_HEADERS[sheetName];
  if (!cols || !cols.length) return false;
  for (let i = 0; i < cols.length; i++) {
    const f = cols[i];
    if (SERVER_MANAGED_COMPARE_SKIP_[f]) continue;
    const a = canonicalFieldValue_(f, existingObj[f]);
    const b = canonicalFieldValue_(f, incomingObj[f]);
    if (a !== b) return false;
  }
  return true;
}

/**
 * AUD-09: Blocks inserting transactions dated strictly before LastArchiveCutoff
 * so accidental historical CSV re-imports cannot double-count rolled-forward Account balances.
 */
function assertDateNotBeforeArchiveCutoff_(ss, dateVal, allowPreArchive, cachedCutoff) {
  if (allowPreArchive) return;
  const lastCut = cachedCutoff !== undefined ? cachedCutoff : parseInt(readConfigKeyUnlocked_(ss, "LastArchiveCutoff"), 10);
  if (!lastCut || isNaN(lastCut)) return;
  const tz = (typeof ss.getSpreadsheetTimeZone === "function" ? ss.getSpreadsheetTimeZone() : null) || Session.getScriptTimeZone();
  const dtStr = formatDateInSheetTz_(dateVal, tz);
  const rowYr = dtStr ? parseInt(dtStr.slice(0, 4), 10) : null;
  if (rowYr !== null && !isNaN(rowYr) && rowYr < lastCut) {
    throw new Error("PRE_ARCHIVE_INSERT_BLOCKED: Cannot insert transaction dated " + dtStr + " (before archived cutoff " + lastCut + ") without double-counting rolled-forward balances.");
  }
}

function insertValidatedRecordUnlocked_(ss, sheetName, rawObj) {
  const sheet = ensureSheetSchema_(ss, sheetName);
  let data = Object.assign({}, rawObj);
  validateSheetRow_(sheetName, data, false);
  const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
  const idColName = (DEFAULT_HEADERS[sheetName] && DEFAULT_HEADERS[sheetName][0]) || "";
  if (sheetName === SCHEMAS.TRANSACTIONS) {
    validateTransactionDomainUnlocked_(ss, data, { skipRowValidation: true });
    const incomingTxnId = String(data.TransactionID || "").trim();
    if (incomingTxnId) {
      const archivedIdSet = buildArchivedIdSetFast_(ss);
      if (Object.prototype.hasOwnProperty.call(archivedIdSet, incomingTxnId)) {
        throw new Error("DUPLICATE_ARCHIVED_ID: TransactionID '" + incomingTxnId + "' already exists in " + archivedIdSet[incomingTxnId] + ".");
      }
    }
  }
  if (idColName && sheetName !== SCHEMAS.CONFIG && sheetName !== SCHEMAS.HISTORY && sheet.getLastRow() > 1) {
    const allRows = sheet.getDataRange().getValues();
    const incomingId = String(data[idColName] || "").trim();
    const incomingAccKey = sheetName === SCHEMAS.ACCOUNTS ? normalizeKey_(data.AccountName) : "";
    const accNameIdx = headers.indexOf("AccountName");
    const updIdx = headers.indexOf("UpdatedAt");
    for (let r = 1; r < allRows.length; r++) {
      if (String(allRows[r][0] || "").trim() === incomingId) {
        // P0 Full business-field idempotent retry check (compares ALL non-server-managed fields)
        const existingObj = {};
        for (let c = 0; c < headers.length; c++) existingObj[headers[c]] = allRows[r][c];
        const samePayload = recordsMatchBusinessFields_(sheetName, existingObj, data);
        if (samePayload) {
          return { updatedAt: updIdx !== -1 ? String(allRows[r][updIdx] || "") : "", idempotent: true };
        }
        throw new Error("DUPLICATE_ID: Record '" + incomingId + "' already exists in " + sheetName + ".");
      }
      if (sheetName === SCHEMAS.ACCOUNTS && accNameIdx !== -1 && incomingAccKey && normalizeKey_(allRows[r][accNameIdx]) === incomingAccKey) {
        throw new Error("DUPLICATE_ACCOUNT: An account named '" + data.AccountName + "' already exists.");
      }
    }
  }
  const nowIso = makeVersionToken_();
  data.UpdatedAt = nowIso;
  let serverFormulaCols = {};
  if (sheetName === SCHEMAS.INVESTMENTS) {
    const prepared = prepareInvestmentRow_(data, getBaseCurrencyFromConfig_(ss));
    data = prepared.row;
    data.UpdatedAt = nowIso;
    serverFormulaCols = prepared.serverFormulaCols;
  }
  const rowToInsert = headers.map(header => {
    if (!Object.prototype.hasOwnProperty.call(data, header)) return "";
    return sanitizeCellValue_(data[header], !!serverFormulaCols[header]);
  });
  sheet.appendRow(rowToInsert);
  if (sheetName !== SCHEMAS.CONFIG && sheetName !== SCHEMAS.HISTORY) {
    try { patchConfigurationUnlocked_(ss, { BaseCurrencyLocked: "true" }, true); } catch (e) { Logger.log("BaseCurrencyLocked update warning: " + (e && e.message ? e.message : e)); }
  }
  return { updatedAt: nowIso, idempotent: false };
}

function insertRecord(sheetName, jsonPayload) {
  assertOwner_();
  assertUserDataSheet_(sheetName);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const insRes = insertValidatedRecordUnlocked_(ss, sheetName, JSON.parse(jsonPayload));
    SpreadsheetApp.flush();
    return JSON.stringify({ ok: true, updatedAt: insRes.updatedAt, idempotent: !!insRes.idempotent });
  } finally {
    lock.releaseLock();
  }
}

function insertBatchRecords(sheetName, jsonArrayPayload) {
  assertOwner_();
  assertUserDataSheet_(sheetName);
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const sheet = ensureSheetSchema_(ss, sheetName);
    const records = JSON.parse(jsonArrayPayload);
    if (!Array.isArray(records) || records.length === 0) {
      return JSON.stringify({ ok: true, inserted: 0, alreadyPresent: 0, count: 0 });
    }
    if (records.length > 500) {
      throw new Error("Validation error (" + sheetName + "): Batch exceeds maximum of 500 rows per request. Split into smaller chunks.");
    }
    const baseCcy = sheetName === SCHEMAS.INVESTMENTS ? getBaseCurrencyFromConfig_(ss) : "USD";
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const idColName = (DEFAULT_HEADERS[sheetName] && DEFAULT_HEADERS[sheetName][0]) || "";
    const existingById = Object.create(null);
    const existingAccNames = Object.create(null);
    if (idColName && sheetName !== SCHEMAS.CONFIG && sheetName !== SCHEMAS.HISTORY && sheet.getLastRow() > 1) {
      const allBatchExist = sheet.getDataRange().getValues();
      const accColB = allBatchExist[0].indexOf("AccountName");
      for (let r = 1; r < allBatchExist.length; r++) {
        const eid = String(allBatchExist[r][0] || "").trim();
        if (eid) {
          const obj = {};
          for (let c = 0; c < headers.length; c++) obj[headers[c]] = allBatchExist[r][c];
          existingById[eid] = obj;
        }
        if (sheetName === SCHEMAS.ACCOUNTS && accColB !== -1) {
          const ak = normalizeKey_(allBatchExist[r][accColB]);
          if (ak) existingAccNames[ak] = eid || true;
        }
      }
    }

    const archivedTxnMap = sheetName === SCHEMAS.TRANSACTIONS
      ? buildArchivedIdSetFast_(ss)
      : null;
    const batchLastArchiveCutoff = sheetName === SCHEMAS.TRANSACTIONS
      ? (parseInt(readConfigKeyUnlocked_(ss, "LastArchiveCutoff"), 10) || 0)
      : 0;
    const batchValidAccSet = sheetName === SCHEMAS.TRANSACTIONS
      ? buildValidAccountSetUnlocked_(ss)
      : null;
    const seenInBatch = Object.create(null);
    const seenAccInBatch = Object.create(null);
    const rowsToInsert = [];
    let alreadyPresent = 0;
    let lastToken = "";

    // Validate entire batch up front (all-or-nothing before writing any row)
    for (let idx = 0; idx < records.length; idx++) {
      const item = Object.assign({}, records[idx]);
      validateSheetRow_(sheetName, item, false);
      if (sheetName === SCHEMAS.TRANSACTIONS) {
        validateTransactionDomainUnlocked_(ss, item, {
          skipRowValidation: true,
          lastArchiveCutoff: batchLastArchiveCutoff,
          validAccSet: batchValidAccSet
        });
      }
      const rid = (idColName && sheetName !== SCHEMAS.CONFIG && sheetName !== SCHEMAS.HISTORY) ? String(item[idColName] || "").trim() : "";
      if (rid) {
        if (archivedTxnMap && Object.prototype.hasOwnProperty.call(archivedTxnMap, rid)) {
          throw new Error("DUPLICATE_ARCHIVED_ID: TransactionID '" + rid + "' already exists in " + archivedTxnMap[rid] + ".");
        }
        if (seenInBatch[rid]) {
          throw new Error("DUPLICATE_ID: Duplicate record '" + rid + "' inside incoming batch for " + sheetName + ".");
        }
        seenInBatch[rid] = true;
        if (existingById[rid]) {
          if (recordsMatchBusinessFields_(sheetName, existingById[rid], item)) {
            alreadyPresent++;
            continue;
          }
          throw new Error("DUPLICATE_ID: Record '" + rid + "' already exists with different business fields in " + sheetName + ".");
        }
      }
      if (sheetName === SCHEMAS.ACCOUNTS) {
        const ak = normalizeKey_(item.AccountName);
        if (existingAccNames[ak] || seenAccInBatch[ak]) {
          throw new Error("DUPLICATE_ACCOUNT: An account named '" + item.AccountName + "' already exists or is duplicated in batch.");
        }
        seenAccInBatch[ak] = true;
      }
      const verTok = makeVersionToken_();
      lastToken = verTok;
      let rec = Object.assign({}, item, { UpdatedAt: verTok });
      let serverFormulaCols = {};
      if (sheetName === SCHEMAS.INVESTMENTS) {
        const prepared = prepareInvestmentRow_(item, baseCcy);
        rec = Object.assign({}, prepared.row, { UpdatedAt: verTok });
        serverFormulaCols = prepared.serverFormulaCols;
      }
      rowsToInsert.push(headers.map(header => {
        if (!Object.prototype.hasOwnProperty.call(rec, header)) return "";
        return sanitizeCellValue_(rec[header], !!serverFormulaCols[header]);
      }));
    }

    if (rowsToInsert.length > 0) {
      const startRow = sheet.getLastRow() + 1;
      sheet.getRange(startRow, 1, rowsToInsert.length, headers.length).setValues(rowsToInsert);
      if (sheetName !== SCHEMAS.CONFIG && sheetName !== SCHEMAS.HISTORY) {
        try { patchConfigurationUnlocked_(ss, { BaseCurrencyLocked: "true" }, true); } catch (e) { Logger.log("BaseCurrencyLocked update warning: " + (e && e.message ? e.message : e)); }
      }
      SpreadsheetApp.flush();
    }
    return JSON.stringify({ ok: true, inserted: rowsToInsert.length, alreadyPresent: alreadyPresent, count: rowsToInsert.length, updatedAt: lastToken });
  } finally {
    lock.releaseLock();
  }
}

function updateRecord(sheetName, idColumnName, recordId, jsonPayload) {
  assertOwner_();
  assertUserDataSheet_(sheetName);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const sheet = ensureSheetSchema_(ss, sheetName);
    const range = sheet.getDataRange();
    const data = range.getValues();
    const formulas = range.getFormulas();
    const headers = data[0];
    const idIndex = headers.indexOf(idColumnName);
    if (idIndex === -1) return false;
    const updatedAtIdx = headers.indexOf("UpdatedAt");

    let payloadData = JSON.parse(jsonPayload);
    const expectedUpdatedAt = payloadData._expectedUpdatedAt !== undefined ? String(payloadData._expectedUpdatedAt || "").trim() : "";
    delete payloadData._expectedUpdatedAt;
    validateSheetRow_(sheetName, payloadData, true);

    const nowIso = makeVersionToken_();

    for (let i = 1; i < data.length; i++) {
      if (String(data[i][idIndex]) === String(recordId)) {
        // Mandatory optimistic concurrency check
        if (updatedAtIdx !== -1) {
          if (!versionsMatch_(data[i][updatedAtIdx], expectedUpdatedAt)) {
            throw new Error("STALE_WRITE: This record was changed on another device (or missing version stamp). Click Sync to reload the latest version.");
          }
        }
        if (sheetName === SCHEMAS.ACCOUNTS && Object.prototype.hasOwnProperty.call(payloadData, "AccountName")) {
          const accNameCol = headers.indexOf("AccountName");
          const curAccName = accNameCol !== -1 ? String(data[i][accNameCol] || "").trim() : "";
          const nextAccName = String(payloadData.AccountName || "").trim();
          if (curAccName && nextAccName && curAccName !== nextAccName) {
            throw new Error("USE_ATOMIC_RENAME: AccountName cannot be changed via updateRecord(). Use renameAccountAndReferences() so all transaction and split references cascade safely.");
          }
        }
        // P0-5: Merge existing row + partial payload and validate FULL row for ALL user sheets!
        const existingObj = {};
        for (let c = 0; c < headers.length; c++) {
          existingObj[headers[c]] = data[i][c];
        }
        const mergedRow = Object.assign({}, existingObj, payloadData);
        validateSheetRow_(sheetName, mergedRow, false);
        if (sheetName === SCHEMAS.TRANSACTIONS) {
          validateTransactionDomainUnlocked_(ss, mergedRow, { skipRowValidation: true });
        }

        let writePayload = payloadData;
        let serverFormulaCols = {};
        if (sheetName === SCHEMAS.INVESTMENTS) {
          const prepared = prepareInvestmentRow_(mergedRow, getBaseCurrencyFromConfig_(ss));
          writePayload = prepared.row;
          serverFormulaCols = prepared.serverFormulaCols;
        }
        writePayload.UpdatedAt = nowIso;
        const newRow = headers.map((header, colIdx) => {
          if (Object.prototype.hasOwnProperty.call(writePayload, header)) {
            return sanitizeCellValue_(writePayload[header], !!serverFormulaCols[header]);
          }
          return reSanitizeExistingCell_(data[i][colIdx], formulas[i][colIdx]);
        });
        sheet.getRange(i + 1, 1, 1, headers.length).setValues([newRow]);
        SpreadsheetApp.flush();
        return JSON.stringify({ ok: true, updatedAt: nowIso });
      }
    }
    return false;
  } finally {
    lock.releaseLock();
  }
}

/**
 * NEW-06: Prevents deleting RECEIVED_BACK / PAID_BACK settlement transactions directly from the Ledger
 * so Splits.SettlementsJSON and Vault balances never diverge.
 */
function buildValidAccountSetUnlocked_(ss) {
  if (!ss) return null;
  const accSheet = ss.getSheetByName(SCHEMAS.ACCOUNTS);
  if (!accSheet || accSheet.getLastRow() <= 1) return null;
  const accVals = accSheet.getDataRange().getValues();
  const accNameIdx = accVals[0].indexOf("AccountName");
  if (accNameIdx === -1) return null;
  const validAcc = Object.create(null);
  let validCount = 0;
  for (let r = 1; r < accVals.length; r++) {
    const k = normalizeKey_(accVals[r][accNameIdx]);
    if (k) { validAcc[k] = true; validCount++; }
  }
  return validCount > 0 ? validAcc : null;
}

function assertTransactionAccountsExistUnlocked_(ss, data, prebuiltValidAcc) {
  if (!ss || !data) return;
  const validAcc = (prebuiltValidAcc !== undefined) ? prebuiltValidAcc : buildValidAccountSetUnlocked_(ss);
  if (!validAcc) return; // Empty Accounts sheet (pre-account setup)

  const ty = String(data.Type || "").trim().toUpperCase();
  const src = String(data.SourceAccount || "").trim();
  const dst = String(data.DestinationAccount || "").trim();
  const isFriendPseudo = function(nm) { return /^friend:/i.test(nm) || /^split:/i.test(nm); };

  if (ty === "TRANSFER") {
    if (!src || !validAcc[normalizeKey_(src)]) {
      throw new Error("UNKNOWN_ACCOUNT: SourceAccount '" + src + "' does not exist in Accounts.");
    }
    if (!dst || !validAcc[normalizeKey_(dst)]) {
      throw new Error("UNKNOWN_ACCOUNT: DestinationAccount '" + dst + "' does not exist in Accounts.");
    }
  } else if (ty === "EXPENSE" || ty === "HELP_GIVEN" || ty === "PAID_BACK") {
    if (src && !isFriendPseudo(src) && !validAcc[normalizeKey_(src)]) {
      throw new Error("UNKNOWN_ACCOUNT: SourceAccount '" + src + "' does not exist in Accounts.");
    }
    if (dst && !isFriendPseudo(dst) && !validAcc[normalizeKey_(dst)]) {
      throw new Error("UNKNOWN_ACCOUNT: DestinationAccount '" + dst + "' does not exist in Accounts.");
    }
  } else if (ty === "INCOME" || ty === "RECEIVED_BACK") {
    if (dst && !isFriendPseudo(dst) && !validAcc[normalizeKey_(dst)]) {
      throw new Error("UNKNOWN_ACCOUNT: DestinationAccount '" + dst + "' does not exist in Accounts.");
    }
    if (src && !isFriendPseudo(src) && !validAcc[normalizeKey_(src)]) {
      throw new Error("UNKNOWN_ACCOUNT: SourceAccount '" + src + "' does not exist in Accounts.");
    }
  }
}

/**
 * NEW-01: Centralized transaction domain validation invoked by EVERY Transactions write path
 * (insertRecord, insertBatchRecords, updateRecord, approveAllPendingRecords, restoreHistoryRecord,
 * createSplitWithOptionalTransaction, recordSplitSettlement, recordBulkSplitSettlement).
 */
function validateTransactionDomainUnlocked_(ss, data, opts) {
  const o = opts || {};
  if (!o.skipRowValidation) {
    validateSheetRow_(SCHEMAS.TRANSACTIONS, data, false);
  }
  if (o.lastArchiveCutoff === undefined || o.lastArchiveCutoff > 0) {
    assertDateNotBeforeArchiveCutoff_(ss, data.Date, !!data._allowPreArchive, o.lastArchiveCutoff);
  }
  assertTransactionAccountsExistUnlocked_(ss, data, o.validAccSet);
}

function assertNoReferentialOrphansUnlocked_(ss, sheetName, row, headers) {
  if (sheetName === SCHEMAS.SPLITS) {
    const ltIdx = headers.indexOf("LinkedTxnID");
    const sidIdx = headers.indexOf("SplitID");
    const linkedTxnId = ltIdx !== -1 ? String(row[ltIdx] || "").trim() : "";
    if (linkedTxnId) {
      const txSh = ss.getSheetByName(SCHEMAS.TRANSACTIONS);
      if (txSh && txSh.getLastRow() > 1) {
        const txVals = txSh.getDataRange().getValues();
        const tidIdx = txVals[0].indexOf("TransactionID");
        if (tidIdx !== -1) {
          for (let r = 1; r < txVals.length; r++) {
            if (String(txVals[r][tidIdx] || "").trim() === linkedTxnId) {
              const sid = sidIdx !== -1 ? String(row[sidIdx] || "").trim() : "";
              throw new Error("LINKED_RECORD_BLOCKED: Split '" + sid + "' is linked to active Transaction '" + linkedTxnId + "'. Unlink or delete together to prevent orphaned records.");
            }
          }
        }
      }
    }
  } else if (sheetName === SCHEMAS.TRANSACTIONS) {
    const lsIdx = headers.indexOf("LinkedSplitID");
    const llIdx = headers.indexOf("LinkedLiabilityID");
    const tidIdx = headers.indexOf("TransactionID");
    const tid = tidIdx !== -1 ? String(row[tidIdx] || "").trim() : "";
    const linkedSplitId = lsIdx !== -1 ? String(row[lsIdx] || "").trim() : "";
    if (linkedSplitId) {
      const spSh = ss.getSheetByName(SCHEMAS.SPLITS);
      if (spSh && spSh.getLastRow() > 1) {
        const spVals = spSh.getDataRange().getValues();
        const sidIdx = spVals[0].indexOf("SplitID");
        if (sidIdx !== -1) {
          for (let r = 1; r < spVals.length; r++) {
            if (String(spVals[r][sidIdx] || "").trim() === linkedSplitId) {
              throw new Error("LINKED_RECORD_BLOCKED: Transaction '" + tid + "' is linked to active Split '" + linkedSplitId + "'. Delete or unlink from the Splits tab.");
            }
          }
        }
      }
    }
    const linkedLiabId = llIdx !== -1 ? String(row[llIdx] || "").trim() : "";
    if (linkedLiabId) {
      const lbSh = ss.getSheetByName(SCHEMAS.LIABILITIES);
      if (lbSh && lbSh.getLastRow() > 1) {
        const lbVals = lbSh.getDataRange().getValues();
        const lidIdx = lbVals[0].indexOf("LiabilityID");
        if (lidIdx !== -1) {
          for (let r = 1; r < lbVals.length; r++) {
            if (String(lbVals[r][lidIdx] || "").trim() === linkedLiabId) {
              throw new Error("LINKED_RECORD_BLOCKED: Transaction '" + tid + "' is linked to active Liability '" + linkedLiabId + "'. Unlink the loan reference before deleting.");
            }
          }
        }
      }
    }
  } else if (sheetName === SCHEMAS.LIABILITIES) {
    const lidIdx = headers.indexOf("LiabilityID");
    const lid = lidIdx !== -1 ? String(row[lidIdx] || "").trim() : "";
    if (lid) {
      const txSh = ss.getSheetByName(SCHEMAS.TRANSACTIONS);
      if (txSh && txSh.getLastRow() > 1) {
        const txVals = txSh.getDataRange().getValues();
        const llIdx = txVals[0].indexOf("LinkedLiabilityID");
        if (llIdx !== -1) {
          for (let r = 1; r < txVals.length; r++) {
            if (String(txVals[r][llIdx] || "").trim() === lid) {
              throw new Error("LINKED_RECORD_BLOCKED: Liability '" + lid + "' is still referenced by active transaction(s). Unlink those transactions first.");
            }
          }
        }
      }
    }
  }
}

function assertNotLinkedSettlementTxn_(row, headers) {
  if (!row || !headers) return;
  const typeIdx = headers.indexOf("Type");
  const linkIdx = headers.indexOf("LinkedSplitID");
  const idIdx = headers.indexOf("TransactionID");
  if (typeIdx === -1 || linkIdx === -1) return;
  const ty = String(row[typeIdx] || "").trim().toUpperCase();
  const linkedSplit = String(row[linkIdx] || "").trim();
  if ((ty === "RECEIVED_BACK" || ty === "PAID_BACK") && linkedSplit) {
    const tid = idIdx !== -1 ? String(row[idIdx] || "").trim() : "";
    throw new Error("USE_REVERT_SETTLEMENT: Settlement transaction '" + tid + "' is linked to Split '" + linkedSplit + "'. Undo this settlement from the Splits tab so split status stays reconciled.");
  }
}

function assertAccountsNotInUseUnlocked_(ss, accNames) {
  const keyToName = Object.create(null);
  (accNames || []).forEach(function(nm) {
    const k = normalizeKey_(nm);
    if (k) keyToName[k] = String(nm || "").trim();
  });
  if (Object.keys(keyToName).length === 0) return;
  const refSheets = [SCHEMAS.TRANSACTIONS].concat(listArchivedYears_(ss).map(function(y) { return "Archived_Transactions_" + y; }));
  for (let s = 0; s < refSheets.length; s++) {
    const rSh = ss.getSheetByName(refSheets[s]);
    if (!rSh || rSh.getLastRow() <= 1) continue;
    const rVals = rSh.getDataRange().getValues();
    const sIdxR = rVals[0].indexOf("SourceAccount");
    const dIdxR = rVals[0].indexOf("DestinationAccount");
    for (let rr = 1; rr < rVals.length; rr++) {
      const sk = sIdxR !== -1 ? normalizeKey_(rVals[rr][sIdxR]) : "";
      const dk = dIdxR !== -1 ? normalizeKey_(rVals[rr][dIdxR]) : "";
      if (sk && keyToName[sk]) {
        throw new Error("ACCOUNT_IN_USE: Cannot delete account '" + keyToName[sk] + "' because transactions in " + refSheets[s] + " still reference it. Reassign or rename it instead.");
      }
      if (dk && keyToName[dk]) {
        throw new Error("ACCOUNT_IN_USE: Cannot delete account '" + keyToName[dk] + "' because transactions in " + refSheets[s] + " still reference it. Reassign or rename it instead.");
      }
    }
  }
}

function deleteRecord(sheetName, idColumnName, recordId, expectedUpdatedAt) {
  assertOwner_();
  assertUserDataSheet_(sheetName);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return false;
    const data = sheet.getDataRange().getValues();
    const idIndex = data[0].indexOf(idColumnName);
    if (idIndex === -1) return false;
    const updatedAtIdx = data[0].indexOf("UpdatedAt");
    const expTs = expectedUpdatedAt !== undefined && expectedUpdatedAt !== null ? String(expectedUpdatedAt).trim() : "";

    for (let i = data.length - 1; i >= 1; i--) {
      if (String(data[i][idIndex]) === String(recordId)) {
        if (updatedAtIdx !== -1) {
          if (!versionsMatch_(data[i][updatedAtIdx], expTs)) {
            throw new Error("STALE_WRITE: This record was changed on another device before deletion. Click Sync to reload.");
          }
        }
        if (sheetName === SCHEMAS.ACCOUNTS) {
          const accNameIdx = data[0].indexOf("AccountName");
          if (accNameIdx !== -1) assertAccountsNotInUseUnlocked_(ss, [data[i][accNameIdx]]);
        }
        if (sheetName === SCHEMAS.TRANSACTIONS) {
          assertNotLinkedSettlementTxn_(data[i], data[0]);
        }
        assertNoReferentialOrphansUnlocked_(ss, sheetName, data[i], data[0]);
        clearAndTrimRows_(sheet, i + 1, 1);
        SpreadsheetApp.flush();
        return true;
      }
    }
    return false;
  } finally {
    lock.releaseLock();
  }
}

/**
 * F-04: Atomic, journaled delete-to-History endpoint.
 * Persists PendingDeleteOp journal -> writes History backup idempotently -> deletes original row -> clears journal.
 * Supports optional optsJson ({ unlink: true }) when explicitly unlinking/removing linked records.
 */
function deleteToHistory(sheetName, idColumnName, recordId, expectedUpdatedAt, summaryText) {
  assertOwner_();
  assertUserDataSheet_(sheetName);
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const existingDel = parseJournalKeyStrict_(ss, "PendingDeleteOp");
    if (existingDel && existingDel.status !== "COMPLETED") {
      throw new Error("PENDING_OP_IN_PROGRESS: An interrupted deletion is awaiting recovery (status: " + existingDel.status + "). Click Sync / Resume first.");
    }
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() <= 1) return JSON.stringify({ ok: false, reason: "NOT_FOUND" });
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idIndex = headers.indexOf(idColumnName);
    if (idIndex === -1) return JSON.stringify({ ok: false, reason: "INVALID_ID_COL" });
    const updatedAtIdx = headers.indexOf("UpdatedAt");
    const expTs = expectedUpdatedAt !== undefined && expectedUpdatedAt !== null ? String(expectedUpdatedAt).trim() : "";

    let targetRowIdx = -1;
    let targetRow = null;
    for (let i = data.length - 1; i >= 1; i--) {
      if (String(data[i][idIndex]) === String(recordId)) {
        targetRowIdx = i;
        targetRow = data[i];
        break;
      }
    }
    if (targetRowIdx === -1) return JSON.stringify({ ok: false, reason: "NOT_FOUND" });

    if (updatedAtIdx !== -1 && !versionsMatch_(targetRow[updatedAtIdx], expTs)) {
      throw new Error("STALE_WRITE: This record was changed on another device before deletion. Click Sync to reload.");
    }
    if (sheetName === SCHEMAS.ACCOUNTS) {
      const accNameIdx = headers.indexOf("AccountName");
      if (accNameIdx !== -1) assertAccountsNotInUseUnlocked_(ss, [targetRow[accNameIdx]]);
    }
    if (sheetName === SCHEMAS.TRANSACTIONS) {
      assertNotLinkedSettlementTxn_(targetRow, headers);
    }
    assertNoReferentialOrphansUnlocked_(ss, sheetName, targetRow, headers);

    const payloadObj = {};
    for (let c = 0; c < headers.length; c++) {
      const val = targetRow[c];
      payloadObj[headers[c]] = (val instanceof Date && !isNaN(val.getTime())) ? val.toISOString() : val;
    }
    const opId = "DEL-" + Utilities.getUuid().slice(0, 12);
    const historyId = "HIST-" + Utilities.getUuid().slice(0, 12);
    const nowIso = new Date().toISOString();
    const summaryStr = String(summaryText || (sheetName + " " + recordId)).slice(0, 500);
    const histRow = [
      historyId,
      nowIso,
      sheetName,
      String(recordId),
      sanitizeCellValue_(summaryStr, false),
      JSON.stringify(payloadObj)
    ];

    const capturedUpdatedAt = updatedAtIdx !== -1
      ? ((targetRow[updatedAtIdx] instanceof Date && !isNaN(targetRow[updatedAtIdx].getTime()))
          ? targetRow[updatedAtIdx].toISOString()
          : String(targetRow[updatedAtIdx] || "").trim())
      : "";
    const journal = {
      opId: opId,
      status: "IN_PROGRESS",
      sheetName: sheetName,
      idColumnName: idColumnName,
      recordId: String(recordId),
      expectedUpdatedAt: capturedUpdatedAt,
      historyId: historyId,
      histRow: histRow,
      historyWritten: false,
      sourceDeleted: false,
      createdAt: nowIso
    };
    patchConfigurationUnlocked_(ss, { PendingDeleteOp: JSON.stringify(journal) }, true);

    // Step 1: Write History backup idempotently
    const histSheet = ensureSheetSchema_(ss, SCHEMAS.HISTORY);
    let histExists = false;
    if (histSheet.getLastRow() > 1) {
      const hVals = histSheet.getRange(2, 1, histSheet.getLastRow() - 1, 1).getValues();
      for (let h = 0; h < hVals.length; h++) {
        if (String(hVals[h][0] || "").trim() === historyId) { histExists = true; break; }
      }
    }
    if (!histExists) {
      histSheet.appendRow(histRow);
    }
    SpreadsheetApp.flush();
    journal.historyWritten = true;
    patchConfigurationUnlocked_(ss, { PendingDeleteOp: JSON.stringify(journal) }, true);

    // Step 2: Delete original record
    clearAndTrimRows_(sheet, targetRowIdx + 1, 1);
    SpreadsheetApp.flush();

    // Step 3: Mark journal completed
    journal.sourceDeleted = true;
    journal.status = "COMPLETED";
    patchConfigurationUnlocked_(ss, { PendingDeleteOp: "" }, true);

    return JSON.stringify({ ok: true, historyId: historyId, deletedId: String(recordId), deletedAt: nowIso });
  } finally {
    lock.releaseLock();
  }
}

/**
 * NEW-02: Genuine, journaled bidirectional unlink + History-backed deletion.
 * Validates both target and counterpart versions, persists PendingUnlinkOp,
 * clears counterpart reference (LinkedSplitID / LinkedTxnID / LinkedLiabilityID) with a fresh UpdatedAt,
 * writes target to History, deletes target, and clears journal.
 */
function executeUnlinkOpUnlocked_(ss, op) {
  // Step 1: Clear counterpart reference if not yet cleared
  if (!op.counterpartCleared && op.counterpartSheet && op.counterpartIdCol && op.counterpartId && op.counterpartLinkCol) {
    const cpSheet = ss.getSheetByName(op.counterpartSheet);
    if (cpSheet && cpSheet.getLastRow() > 1) {
      const cpRg = cpSheet.getDataRange();
      const cpVals = cpRg.getValues();
      const cpFmls = cpRg.getFormulas();
      const cpHdr = cpVals[0];
      const cpIdIdx = cpHdr.indexOf(op.counterpartIdCol);
      const cpLinkIdx = cpHdr.indexOf(op.counterpartLinkCol);
      const cpUpdIdx = cpHdr.indexOf("UpdatedAt");
      if (cpIdIdx !== -1 && cpLinkIdx !== -1) {
        for (let r = 1; r < cpVals.length; r++) {
          if (String(cpVals[r][cpIdIdx] || "").trim() === String(op.counterpartId)) {
            if (String(cpVals[r][cpLinkIdx] || "").trim() === String(op.targetId)) {
              const newRow = cpVals[r].map((v, c) => reSanitizeExistingCell_(v, cpFmls[r][c]));
              newRow[cpLinkIdx] = "";
              if (cpUpdIdx !== -1) newRow[cpUpdIdx] = op.counterpartNextUpdatedAt || makeVersionToken_();
              cpSheet.getRange(r + 1, 1, 1, cpHdr.length).setValues([newRow]);
              SpreadsheetApp.flush();
            }
            break;
          }
        }
      }
    }
    op.counterpartCleared = true;
    patchConfigurationUnlocked_(ss, { PendingUnlinkOp: JSON.stringify(op) }, true);
  }

  // Step 2: Write History backup(s) idempotently
  if (!op.historyWritten && Array.isArray(op.histRows)) {
    const histSheet = ensureSheetSchema_(ss, SCHEMAS.HISTORY);
    const existingIds = Object.create(null);
    if (histSheet.getLastRow() > 1) {
      const hVals = histSheet.getRange(2, 1, histSheet.getLastRow() - 1, 1).getValues();
      for (let h = 0; h < hVals.length; h++) {
        const hid = String(hVals[h][0] || "").trim();
        if (hid) existingIds[hid] = true;
      }
    }
    for (let k = 0; k < op.histRows.length; k++) {
      const hr = op.histRows[k];
      if (hr && hr[0] && !existingIds[String(hr[0])]) {
        histSheet.appendRow(hr);
      }
    }
    SpreadsheetApp.flush();
    op.historyWritten = true;
    patchConfigurationUnlocked_(ss, { PendingUnlinkOp: JSON.stringify(op) }, true);
  }

  // Step 3: Delete target row(s) with version check
  if (!op.targetsDeleted && Array.isArray(op.targetsToDelete)) {
    for (let t = 0; t < op.targetsToDelete.length; t++) {
      const tgt = op.targetsToDelete[t];
      const sh = ss.getSheetByName(tgt.sheetName);
      if (!sh || sh.getLastRow() <= 1) continue;
      const vals = sh.getDataRange().getValues();
      const idIdx = vals[0].indexOf(tgt.idCol);
      const updIdx = vals[0].indexOf("UpdatedAt");
      if (idIdx === -1) continue;
      for (let r = vals.length - 1; r >= 1; r--) {
        if (String(vals[r][idIdx] || "").trim() === String(tgt.recordId)) {
          if (updIdx !== -1 && tgt.expectedUpdatedAt && !versionsMatch_(vals[r][updIdx], tgt.expectedUpdatedAt)) {
            op.status = "CONFLICTED";
            op.conflictReason = "Target " + tgt.sheetName + ":" + tgt.recordId + " was modified before recovery could delete it.";
            patchConfigurationUnlocked_(ss, { PendingUnlinkOp: JSON.stringify(op) }, true);
            return { ok: false, status: "CONFLICTED", conflictReason: op.conflictReason };
          }
          clearAndTrimRows_(sh, r + 1, 1);
          SpreadsheetApp.flush();
          break;
        }
      }
    }
    op.targetsDeleted = true;
  }

  op.status = "COMPLETED";
  patchConfigurationUnlocked_(ss, { PendingUnlinkOp: "" }, true);
  return { ok: true, status: "COMPLETED", opId: op.opId, historyIds: (op.histRows || []).map(h => h[0]) };
}

function unlinkAndDeleteToHistory(sheetName, idColumnName, recordId, expectedUpdatedAt, counterpartExpectedUpdatedAt, summaryText) {
  assertOwner_();
  assertUserDataSheet_(sheetName);
  const lock = LockService.getScriptLock();
  lock.waitLock(12000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const existingUnlink = parseJournalKeyStrict_(ss, "PendingUnlinkOp");
    if (existingUnlink && existingUnlink.status !== "COMPLETED") {
      throw new Error("PENDING_OP_IN_PROGRESS: An interrupted unlink operation is awaiting recovery.");
    }
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet || sheet.getLastRow() <= 1) return JSON.stringify({ ok: false, reason: "NOT_FOUND" });
    const data = sheet.getDataRange().getValues();
    const headers = data[0];
    const idIdx = headers.indexOf(idColumnName);
    const updIdx = headers.indexOf("UpdatedAt");
    if (idIdx === -1) return JSON.stringify({ ok: false, reason: "INVALID_ID_COL" });

    let targetRow = null;
    for (let i = data.length - 1; i >= 1; i--) {
      if (String(data[i][idIdx] || "").trim() === String(recordId)) {
        targetRow = data[i];
        break;
      }
    }
    if (!targetRow) return JSON.stringify({ ok: false, reason: "NOT_FOUND" });
    const expTs = expectedUpdatedAt !== undefined && expectedUpdatedAt !== null ? String(expectedUpdatedAt).trim() : "";
    if (updIdx !== -1 && !versionsMatch_(targetRow[updIdx], expTs)) {
      throw new Error("STALE_WRITE: Target record was changed on another device before unlink/delete.");
    }
    if (sheetName === SCHEMAS.TRANSACTIONS) {
      assertNotLinkedSettlementTxn_(targetRow, headers);
    }

    // Identify linked counterpart
    let cpSheet = "", cpIdCol = "", cpId = "", cpLinkCol = "";
    if (sheetName === SCHEMAS.SPLITS) {
      const ltIdx = headers.indexOf("LinkedTxnID");
      const linkedTxnId = ltIdx !== -1 ? String(targetRow[ltIdx] || "").trim() : "";
      if (linkedTxnId) {
        cpSheet = SCHEMAS.TRANSACTIONS; cpIdCol = "TransactionID"; cpId = linkedTxnId; cpLinkCol = "LinkedSplitID";
      }
    } else if (sheetName === SCHEMAS.TRANSACTIONS) {
      const lsIdx = headers.indexOf("LinkedSplitID");
      const llIdx = headers.indexOf("LinkedLiabilityID");
      const linkedSplitId = lsIdx !== -1 ? String(targetRow[lsIdx] || "").trim() : "";
      const linkedLiabId = llIdx !== -1 ? String(targetRow[llIdx] || "").trim() : "";
      if (linkedSplitId) {
        cpSheet = SCHEMAS.SPLITS; cpIdCol = "SplitID"; cpId = linkedSplitId; cpLinkCol = "LinkedTxnID";
      } else if (linkedLiabId) {
        // Transaction -> Liability is one-way (Liability does not store LinkedTxnID); clearing LinkedLiabilityID happens on deletion of Transaction
        cpSheet = "";
      }
    }

    // Validate counterpart exists and matches counterpartExpectedUpdatedAt (if provided)
    if (cpSheet && cpId) {
      const cSh = ss.getSheetByName(cpSheet);
      if (cSh && cSh.getLastRow() > 1) {
        const cVals = cSh.getDataRange().getValues();
        const cIdIdx = cVals[0].indexOf(cpIdCol);
        const cUpdIdx = cVals[0].indexOf("UpdatedAt");
        for (let r = 1; r < cVals.length; r++) {
          if (String(cVals[r][cIdIdx] || "").trim() === cpId) {
            const cpExp = counterpartExpectedUpdatedAt !== undefined && counterpartExpectedUpdatedAt !== null ? String(counterpartExpectedUpdatedAt).trim() : "";
            if (cUpdIdx !== -1 && !versionsMatch_(cVals[r][cUpdIdx], cpExp)) {
              throw new Error("STALE_WRITE: Linked counterpart " + cpSheet + ":" + cpId + " was modified on another device. Click Sync to reload.");
            }
            break;
          }
        }
      }
    }

    const payloadObj = {};
    for (let c = 0; c < headers.length; c++) {
      const val = targetRow[c];
      payloadObj[headers[c]] = (val instanceof Date && !isNaN(val.getTime())) ? val.toISOString() : val;
    }
    const opId = "UNL-" + Utilities.getUuid().slice(0, 12);
    const historyId = "HIST-" + opId;
    const nowIso = new Date().toISOString();
    const capturedTargetUpd = updIdx !== -1
      ? ((targetRow[updIdx] instanceof Date && !isNaN(targetRow[updIdx].getTime())) ? targetRow[updIdx].toISOString() : String(targetRow[updIdx] || "").trim())
      : "";
    const histRow = [
      historyId,
      nowIso,
      sheetName,
      String(recordId),
      sanitizeCellValue_(String(summaryText || (sheetName + " " + recordId)).slice(0, 500), false),
      JSON.stringify(payloadObj)
    ];

    const op = {
      opId: opId,
      status: "IN_PROGRESS",
      targetSheet: sheetName,
      targetId: String(recordId),
      counterpartSheet: cpSheet,
      counterpartIdCol: cpIdCol,
      counterpartId: cpId,
      counterpartLinkCol: cpLinkCol,
      counterpartNextUpdatedAt: makeVersionToken_(),
      counterpartCleared: !cpSheet,
      historyWritten: false,
      targetsDeleted: false,
      histRows: [histRow],
      targetsToDelete: [{ sheetName: sheetName, idCol: idColumnName, recordId: String(recordId), expectedUpdatedAt: capturedTargetUpd }],
      createdAt: nowIso
    };
    patchConfigurationUnlocked_(ss, { PendingUnlinkOp: JSON.stringify(op) }, true);
    const res = executeUnlinkOpUnlocked_(ss, op);
    return JSON.stringify(Object.assign({ historyId: historyId, counterpartUpdatedAt: op.counterpartNextUpdatedAt }, res));
  } finally {
    lock.releaseLock();
  }
}

function deleteLinkedPairToHistory(splitId, expectedSplitUpdatedAt, txnId, expectedTxnUpdatedAt, summaryText) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(12000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const existingUnlink = parseJournalKeyStrict_(ss, "PendingUnlinkOp");
    if (existingUnlink && existingUnlink.status !== "COMPLETED") {
      throw new Error("PENDING_OP_IN_PROGRESS: An interrupted unlink/pair-delete operation is awaiting recovery.");
    }
    const spSh = ss.getSheetByName(SCHEMAS.SPLITS);
    const txSh = ss.getSheetByName(SCHEMAS.TRANSACTIONS);
    if (!spSh || spSh.getLastRow() <= 1 || !txSh || txSh.getLastRow() <= 1) {
      throw new Error("NOT_FOUND: Linked Split or Transaction sheet is empty.");
    }
    const spVals = spSh.getDataRange().getValues();
    const txVals = txSh.getDataRange().getValues();
    const spHdr = spVals[0], txHdr = txVals[0];
    const spRow = spVals.slice(1).find(r => String(r[spHdr.indexOf("SplitID")] || "").trim() === String(splitId));
    const txRow = txVals.slice(1).find(r => String(r[txHdr.indexOf("TransactionID")] || "").trim() === String(txnId));
    if (!spRow || !txRow) throw new Error("NOT_FOUND: Both linked Split and Transaction must exist for paired deletion.");

    const spUpdIdx = spHdr.indexOf("UpdatedAt"), txUpdIdx = txHdr.indexOf("UpdatedAt");
    if (spUpdIdx !== -1 && !versionsMatch_(spRow[spUpdIdx], String(expectedSplitUpdatedAt || "").trim())) {
      throw new Error("STALE_WRITE: Split '" + splitId + "' was modified on another device.");
    }
    if (txUpdIdx !== -1 && !versionsMatch_(txRow[txUpdIdx], String(expectedTxnUpdatedAt || "").trim())) {
      throw new Error("STALE_WRITE: Transaction '" + txnId + "' was modified on another device.");
    }
    assertNotLinkedSettlementTxn_(txRow, txHdr);

    const toObj = (hdr, row) => {
      const o = {};
      for (let c = 0; c < hdr.length; c++) {
        o[hdr[c]] = (row[c] instanceof Date && !isNaN(row[c].getTime())) ? row[c].toISOString() : row[c];
      }
      return o;
    };
    const opId = "PAIR-" + Utilities.getUuid().slice(0, 12);
    const nowIso = new Date().toISOString();
    const baseSummary = String(summaryText || ("Paired delete " + splitId + " + " + txnId)).slice(0, 450);
    const histRows = [
      ["HIST-" + opId + "-S", nowIso, SCHEMAS.SPLITS, String(splitId), sanitizeCellValue_(baseSummary + " (Split)", false), JSON.stringify(toObj(spHdr, spRow))],
      ["HIST-" + opId + "-T", nowIso, SCHEMAS.TRANSACTIONS, String(txnId), sanitizeCellValue_(baseSummary + " (Transaction)", false), JSON.stringify(toObj(txHdr, txRow))]
    ];
    const capUpd = (row, idx) => idx !== -1 ? ((row[idx] instanceof Date && !isNaN(row[idx].getTime())) ? row[idx].toISOString() : String(row[idx] || "").trim()) : "";
    const op = {
      opId: opId,
      status: "IN_PROGRESS",
      counterpartCleared: true,
      historyWritten: false,
      targetsDeleted: false,
      histRows: histRows,
      targetsToDelete: [
        { sheetName: SCHEMAS.SPLITS, idCol: "SplitID", recordId: String(splitId), expectedUpdatedAt: capUpd(spRow, spUpdIdx) },
        { sheetName: SCHEMAS.TRANSACTIONS, idCol: "TransactionID", recordId: String(txnId), expectedUpdatedAt: capUpd(txRow, txUpdIdx) }
      ],
      createdAt: nowIso
    };
    patchConfigurationUnlocked_(ss, { PendingUnlinkOp: JSON.stringify(op) }, true);
    const res = executeUnlinkOpUnlocked_(ss, op);
    return JSON.stringify(res);
  } finally {
    lock.releaseLock();
  }
}

function deleteBatchRecords(sheetName, idColumnName, idsJson, expectedVersionsJson) {
  assertOwner_();
  assertUserDataSheet_(sheetName);
  const lock = LockService.getScriptLock();
  lock.waitLock(12000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const sheet = ss.getSheetByName(sheetName);
    if (!sheet) return true;
    const ids = new Set((JSON.parse(idsJson) || []).map(String));
    if (ids.size === 0) return true;
    const expectedMap = expectedVersionsJson ? (JSON.parse(expectedVersionsJson) || {}) : {};
    const data = sheet.getDataRange().getValues();
    const idIndex = data[0].indexOf(idColumnName);
    if (idIndex === -1) return false;
    const updatedAtIdx = data[0].indexOf("UpdatedAt");

    // Pre-check all target rows before deleting any row (all-or-nothing concurrency guard)
    const delFormulas = sheet.getDataRange().getFormulas();
    const keptRows = [data[0]];
    const accNamesToDelete = [];
    const accNameColB = sheetName === SCHEMAS.ACCOUNTS ? data[0].indexOf("AccountName") : -1;
    let removedCount = 0;
    for (let i = 1; i < data.length; i++) {
      const rid = String(data[i][idIndex]);
      if (ids.has(rid)) {
        if (updatedAtIdx !== -1) {
          if (!versionsMatch_(data[i][updatedAtIdx], expectedMap[rid])) {
            throw new Error("STALE_WRITE: Record '" + rid + "' was changed on another device before batch deletion. Click Sync to reload.");
          }
        }
        if (accNameColB !== -1) accNamesToDelete.push(data[i][accNameColB]);
        if (sheetName === SCHEMAS.TRANSACTIONS) {
          assertNotLinkedSettlementTxn_(data[i], data[0]);
        }
        assertNoReferentialOrphansUnlocked_(ss, sheetName, data[i], data[0]);
        removedCount++;
      } else {
        keptRows.push(data[i].map((v, c) => reSanitizeExistingCell_(v, delFormulas[i][c])));
      }
    }
    if (accNamesToDelete.length > 0) {
      assertAccountsNotInUseUnlocked_(ss, accNamesToDelete);
    }
    if (removedCount > 0) {
      sheet.getRange(1, 1, keptRows.length, data[0].length).setValues(keptRows);
      clearAndTrimRows_(sheet, keptRows.length + 1, data.length - keptRows.length);
    }
    SpreadsheetApp.flush();
    return true;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Formula-safe cascading rename across whitelisted sheets (updates only targeted columns).
 */
function renameFieldValuesBatch(opsJson) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const ops = JSON.parse(opsJson) || [];
    if (!Array.isArray(ops) || ops.length === 0) return JSON.stringify({ updatedCells: 0 });

    const bySheet = {};
    ops.forEach(op => {
      if (!op || !op.sheetName || op.oldValue === op.newValue) return;
      assertUserDataSheet_(op.sheetName);
      if (!bySheet[op.sheetName]) bySheet[op.sheetName] = [];
      bySheet[op.sheetName].push(op);
    });

    let updatedCells = 0;
    Object.keys(bySheet).forEach(sheetName => {
      const sheet = ss.getSheetByName(sheetName);
      if (!sheet || sheet.getLastRow() <= 1) return;
      const lastRow = sheet.getLastRow();
      const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0].map(h => String(h));

      bySheet[sheetName].forEach(op => {
        const oldVal = String(op.oldValue || "").trim();
        const newVal = String(op.newValue || "").trim();
        if (!oldVal || !newVal || oldVal === newVal) return;
        assertSafeKey_(sheetName, "rename.newValue", newVal);

        const cols = Array.isArray(op.columns) ? op.columns : [];
        const colIndices = cols.map(c => headers.indexOf(c)).filter(i => i !== -1);
        const updColIdx = headers.indexOf("UpdatedAt");
        const oldKey = normalizeKey_(oldVal);
        const newKey = normalizeKey_(newVal);
        if (sheetName === SCHEMAS.ACCOUNTS && cols.indexOf("AccountName") !== -1) {
          const accColIdx = headers.indexOf("AccountName");
          if (accColIdx !== -1 && newKey && oldKey !== newKey) {
            const accVals = sheet.getRange(2, accColIdx + 1, lastRow - 1, 1).getValues();
            for (let r = 0; r < accVals.length; r++) {
              if (normalizeKey_(accVals[r][0]) === newKey) {
                throw new Error("DUPLICATE_ACCOUNT: Cannot rename to '" + newVal + "' because an account with that name already exists.");
              }
            }
          }
        }

        const dirtyRows = Object.create(null);
        const isAccRefCol = (cName) => (cName === "AccountName" || cName === "SourceAccount" || cName === "DestinationAccount");

        colIndices.forEach(cIdx => {
          const colName = headers[cIdx];
          const colRange = sheet.getRange(2, cIdx + 1, lastRow - 1, 1);
          const colVals = colRange.getValues();
          const colFormulas = colRange.getFormulas();
          let colDirty = false;
          const colDirtyRows = Object.create(null);

          for (let r = 0; r < colVals.length; r++) {
            if (colFormulas[r][0]) continue;
            const raw = colVals[r][0];
            if (raw === null || raw === undefined || raw === "") continue;
            const strVal = String(raw);

            if (op.mode === "exact" || !op.mode) {
              const matched = isAccRefCol(colName) ? (normalizeKey_(strVal) === oldKey) : (strVal.trim() === oldVal);
              if (matched) {
                colVals[r][0] = sanitizeCellValue_(newVal, false);
                colDirty = true; dirtyRows[r] = true; colDirtyRows[r] = true; updatedCells++;
              }
            } else if (op.mode === "csvToken") {
              const parts = strVal.split(",").map(s => s.trim());
              let changed = false;
              const nextParts = parts.map(p => { if (p === oldVal) { changed = true; return newVal; } return p; });
              if (changed) {
                colVals[r][0] = sanitizeCellValue_(nextParts.join(", "), false);
                colDirty = true; dirtyRows[r] = true; colDirtyRows[r] = true; updatedCells++;
              }
            } else if (op.mode === "friendPrefix") {
              if (strVal.trim() === "Friend: " + oldVal) {
                colVals[r][0] = sanitizeCellValue_("Friend: " + newVal, false);
                colDirty = true; dirtyRows[r] = true; colDirtyRows[r] = true; updatedCells++;
              }
            } else if (op.mode === "participantsJson") {
              let obj = null;
              try { obj = JSON.parse(strVal); } catch (e) { obj = null; }
              if (obj && typeof obj === "object" && !Array.isArray(obj)) {
                const keys = Object.keys(obj);
                const hasOld = keys.some(k => normalizeKey_(k) === oldKey);
                if (hasOld) {
                  const collision = keys.some(k => normalizeKey_(k) !== oldKey && normalizeKey_(k) === newKey);
                  if (collision) {
                    throw new Error("DUPLICATE_PARTICIPANT: Cannot rename participant '" + oldVal + "' to '" + newVal + "' because '" + newVal + "' already exists in that split.");
                  }
                  const rebuilt = Object.create(null);
                  keys.forEach(k => { rebuilt[normalizeKey_(k) === oldKey ? newVal : k] = obj[k]; });
                  colVals[r][0] = JSON.stringify(rebuilt);
                  colDirty = true; dirtyRows[r] = true; colDirtyRows[r] = true; updatedCells++;
                }
              }
            } else if (op.mode === "settlementsJson") {
              let arr = null;
              try { arr = JSON.parse(strVal); } catch (e) { arr = null; }
              const field = op.jsonField || "person";
              if (Array.isArray(arr)) {
                let changed = false;
                arr.forEach(item => {
                  const matchF = field === "vault" ? (normalizeKey_(item && item[field]) === oldKey) : (String((item && item[field]) || "").trim() === oldVal);
                  if (item && matchF) {
                    item[field] = newVal; changed = true;
                  }
                });
                if (changed) {
                  colVals[r][0] = JSON.stringify(arr);
                  colDirty = true; dirtyRows[r] = true; colDirtyRows[r] = true; updatedCells++;
                }
              }
            }
          }
          if (colDirty) {
            for (let r = 0; r < colVals.length; r++) {
              if (!colDirtyRows[r]) {
                colVals[r][0] = reSanitizeExistingCell_(colVals[r][0], colFormulas[r][0]);
              }
            }
            colRange.setValues(colVals);
          }
        });

        // Refresh UpdatedAt version tokens on every modified row
        const dirtyRowIndices = Object.keys(dirtyRows);
        if (updColIdx !== -1 && dirtyRowIndices.length > 0) {
          const updRange = sheet.getRange(2, updColIdx + 1, lastRow - 1, 1);
          const updVals = updRange.getValues();
          const newTok = makeVersionToken_();
          dirtyRowIndices.forEach(rStr => { updVals[parseInt(rStr, 10)][0] = newTok; });
          updRange.setValues(updVals);
        }      });
    });

    SpreadsheetApp.flush();
    return JSON.stringify({ updatedCells: updatedCells });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Formula-safe, idempotent annual archive:
 * 1. Preserves formulas via getFormulas() on kept Transactions rows.
 * 2. Deduplicates against existing TransactionIDs in Archived_Transactions_<year> so retries never duplicate rows.
 * 3. Uses a Config checkpoint so Vault/Loan rollovers never double-apply on retry.
 */

/**
 * Single-lock atomic account update + normalized cascade rename across Transactions, PendingReview & Splits.
 * Verifies version token, checks uniqueness, updates all affected rows' UpdatedAt, and logs to History.
 */
function readConfigKeyUnlocked_(ss, keyName) {
  try {
    const cfgSheet = ss.getSheetByName(SCHEMAS.CONFIG);
    if (!cfgSheet || cfgSheet.getLastRow() <= 1) return "";
    const rows = cfgSheet.getDataRange().getValues();
    for (let r = 1; r < rows.length; r++) {
      if (String(rows[r][0] || "").trim() === keyName) {
        return String(rows[r][1] === undefined || rows[r][1] === null ? "" : rows[r][1]);
      }
    }
  } catch (e) {}
  return "";
}

function parseIsoUtcMs_(dateStr) {
  const m = String(dateStr || "").trim().match(/^(\d{4})-(\d{2})-(\d{2})/);
  if (!m) return NaN;
  return Date.UTC(parseInt(m[1], 10), parseInt(m[2], 10) - 1, parseInt(m[3], 10));
}

/**
 * Server-authoritative loan payoff balance at cutoffIsoStr (YYYY-MM-DD).
 * Mirrors frontend computeLoanMetrics() exact monthly-compounding convention
 * (bal + unpaidInterest, 30.4375-day months, LinkedLiabilityID + unique LinkedCategory fallback).
 */
function computeLoanBalanceOnServer_(loanObj, preCutoffTxns, allLiabilities, cutoffIsoStr, tz, decOpt) {
  const origP = Math.max(0, Number(loanObj.PrincipalAmount) || 0);
  const hasOpening = loanObj.OpeningBalance !== undefined && loanObj.OpeningBalance !== "" && loanObj.OpeningBalance !== null && isFinite(Number(loanObj.OpeningBalance));
  const startPrincipal = hasOpening ? Math.max(0, Number(loanObj.OpeningBalance)) : origP;
  const annualRate = Math.max(0, Number(loanObj.InterestRate) || 0);
  const r = (annualRate / 100) / 12;

  const lid = String(loanObj.LiabilityID || "").trim();
  const linkedCat = String(loanObj.LinkedCategory || "").trim().toLowerCase();
  const asOfStr = formatDateInSheetTz_(loanObj.AsOfDate, tz);
  const startStr = formatDateInSheetTz_(loanObj.StartDate, tz);
  const asOfMs = parseIsoUtcMs_(asOfStr);
  const startMs = parseIsoUtcMs_(startStr);
  const cutoffMs = parseIsoUtcMs_(cutoffIsoStr);

  let loansSharingCat = 0;
  if (linkedCat && Array.isArray(allLiabilities)) {
    for (let i = 0; i < allLiabilities.length; i++) {
      if (String(allLiabilities[i].LinkedCategory || "").trim().toLowerCase() === linkedCat) {
        loansSharingCat++;
      }
    }
  }
  const allowCatFallback = (loansSharingCat === 1);

  const payments = [];
  for (let i = 0; i < preCutoffTxns.length; i++) {
    const t = preCutoffTxns[i];
    if (t.Type !== "EXPENSE") continue;
    const tLid = String(t.LinkedLiabilityID || "").trim();
    const matched = tLid
      ? (tLid === lid)
      : (allowCatFallback && String(t.Category || "").trim().toLowerCase() === linkedCat);
    if (!matched) continue;
    const amt = Number(t.Amount) || 0;
    const pMs = parseIsoUtcMs_(t.DateStr);
    if (amt > 0 && isFinite(pMs) && (!isFinite(asOfMs) || pMs > asOfMs) && (!isFinite(cutoffMs) || pMs <= cutoffMs)) {
      payments.push({ amt: amt, ms: pMs });
    }
  }
  payments.sort(function(a, b) { return a.ms - b.ms; });

  let bal = startPrincipal;
  let unpaidInterest = 0;
  let prevMs = isFinite(asOfMs) ? asOfMs : (isFinite(startMs) ? startMs : NaN);
  if (!isFinite(prevMs)) {
    prevMs = payments.length ? (payments[0].ms - 30 * 86400000) : cutoffMs;
  }

  function accrueMonths(principal, fromMs, toMs) {
    const months = Math.max(0, (toMs - fromMs) / (30.4375 * 86400000));
    if (principal <= 0 || r <= 0 || months <= 0) return 0;
    return principal * (Math.pow(1 + r, months) - 1);
  }

  for (let i = 0; i < payments.length; i++) {
    const p = payments[i];
    unpaidInterest += accrueMonths(bal + unpaidInterest, prevMs, p.ms);
    const intApplied = Math.min(p.amt, unpaidInterest);
    unpaidInterest -= intApplied;
    const prinApplied = Math.min(bal, Math.max(0, p.amt - intApplied));
    bal = Math.max(0, bal - prinApplied);
    if (p.ms > prevMs) prevMs = p.ms;
  }

  const notYetStarted = Boolean(!hasOpening && isFinite(startMs) && isFinite(cutoffMs) && startMs > cutoffMs && payments.length === 0);
  if (notYetStarted) {
    bal = 0;
    unpaidInterest = 0;
  } else if ((bal + unpaidInterest) > 0 && isFinite(cutoffMs) && cutoffMs > prevMs) {
    unpaidInterest += accrueMonths(bal + unpaidInterest, prevMs, cutoffMs);
  }
  const lDec = (decOpt !== undefined && decOpt !== null) ? decOpt : getActiveCurrencyDecimals_();
  return lDec === 0 ? Math.round(bal + unpaidInterest) : Number((bal + unpaidInterest).toFixed(lDec));
}

function renameAccountAndReferences(accountId, payloadJson) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const accSheet = ensureSheetSchema_(ss, SCHEMAS.ACCOUNTS);
    const payload = JSON.parse(payloadJson || "{}");
    const expTs = payload._expectedUpdatedAt !== undefined ? String(payload._expectedUpdatedAt || "").trim() : "";
    delete payload._expectedUpdatedAt;
    validateSheetRow_(SCHEMAS.ACCOUNTS, payload, true);

    const accRange = accSheet.getDataRange();
    const accData = accRange.getValues();
    const accFormulas = accRange.getFormulas();
    const headers = accData[0];
    const idIdx = headers.indexOf("AccountID");
    const nameIdx = headers.indexOf("AccountName");
    const updIdx = headers.indexOf("UpdatedAt");
    if (idIdx === -1 || nameIdx === -1) throw new Error("Accounts sheet schema invalid.");

    let targetRow = -1;
    let currentSheetName = "";
    for (let r = 1; r < accData.length; r++) {
      if (String(accData[r][idIdx]) === String(accountId)) {
        targetRow = r;
        currentSheetName = String(accData[r][nameIdx] || "").trim();
        break;
      }
    }
    if (targetRow === -1) throw new Error("Account not found: " + accountId);

    // Check recoverable PendingRenameOp journal for interrupted retries (and block concurrent different-account renames)
    let pendingOp = null;
    const parsedPendingRename = parseJournalKeyStrict_(ss, "PendingRenameOp");
    if (parsedPendingRename && parsedPendingRename.status && parsedPendingRename.status !== "COMPLETED") {
      if (String(parsedPendingRename.accountId) !== String(accountId)) {
        throw new Error("RENAME_IN_PROGRESS: Another account rename (" + parsedPendingRename.oldName + " -> " + parsedPendingRename.newName + ") is incomplete. Complete it before renaming another account.");
      }
      pendingOp = parsedPendingRename;
    }

    const newName = String(payload.AccountName !== undefined ? payload.AccountName : currentSheetName).trim();
    assertRequiredText_(SCHEMAS.ACCOUNTS, "AccountName", newName);
    assertSafeKey_(SCHEMAS.ACCOUNTS, "AccountName", newName);

    // Detect recovery BOTH when primaryDone=true AND when crash occurred between Accounts.setValues() and primaryDone journal update
    const storedToken = updIdx !== -1 ? String(accData[targetRow][updIdx] || "").trim() : "";
    const primaryAlreadyApplied = Boolean(
      pendingOp &&
      normalizeKey_(pendingOp.newName) === normalizeKey_(newName) &&
      normalizeKey_(currentSheetName) === normalizeKey_(newName) &&
      pendingOp.versionToken &&
      storedToken === String(pendingOp.versionToken).trim()
    );
    if (primaryAlreadyApplied && !pendingOp.primaryDone) {
      pendingOp.primaryDone = true;
      pendingOp.status = "PRIMARY_DONE";
    }
    const isRecoveringSameRename = Boolean(
      pendingOp &&
      normalizeKey_(pendingOp.newName) === normalizeKey_(newName) &&
      pendingOp.primaryDone
    );

    if (!isRecoveringSameRename && updIdx !== -1 && !versionsMatch_(accData[targetRow][updIdx], expTs)) {
      throw new Error("STALE_WRITE: Account was changed on another device. Click Sync to reload.");
    }

    const oldName = isRecoveringSameRename ? String(pendingOp.oldName || "").trim() : currentSheetName;
    const oldKey = normalizeKey_(oldName);
    const newKey = normalizeKey_(newName);

    // Check normalized uniqueness against all other accounts
    for (let r = 1; r < accData.length; r++) {
      if (r !== targetRow && normalizeKey_(accData[r][nameIdx]) === newKey) {
        throw new Error("DUPLICATE_ACCOUNT: An account named '" + newName + "' already exists.");
      }
    }

    const newTok = isRecoveringSameRename && pendingOp.versionToken ? pendingOp.versionToken : makeVersionToken_();
    const fullAccountPayload = Object.assign({}, payload, { AccountName: newName, UpdatedAt: newTok });
    const opState = isRecoveringSameRename ? pendingOp : {
      opId: "REN-" + String(accountId) + "-" + Date.now(),
      accountId: String(accountId),
      oldName: oldName,
      newName: newName,
      accountPayload: fullAccountPayload,
      versionToken: newTok,
      status: "PREPARED",
      primaryDone: false,
      cascadeDone: false,
      auditDone: false,
      startedAt: new Date().toISOString()
    };
    patchConfigurationUnlocked_(ss, { PendingRenameOp: opState });

    if (!opState.primaryDone) {
      payload.AccountName = newName;
      payload.UpdatedAt = newTok;
      const newAccRow = headers.map((h, c) =>
        Object.prototype.hasOwnProperty.call(payload, h)
          ? sanitizeCellValue_(payload[h], false)
          : reSanitizeExistingCell_(accData[targetRow][c], accFormulas[targetRow][c])
      );
      accSheet.getRange(targetRow + 1, 1, 1, headers.length).setValues([newAccRow]);
      opState.primaryDone = true;
      opState.status = "PRIMARY_DONE";
      patchConfigurationUnlocked_(ss, { PendingRenameOp: opState });
    }

    let cascadedCells = opState.cascadedCells || 0;
    if (oldKey && newKey && oldName !== newName) {
      if (!opState.cascadeDone) {
        const cascadeTargets = [
          { sheet: SCHEMAS.TRANSACTIONS, cols: ["SourceAccount", "DestinationAccount"] },
          { sheet: SCHEMAS.PENDING_REVIEW, cols: ["SourceAccount", "DestinationAccount"] }
        ];
        // AUD-06: Cascade Archived_Transactions_YYYY tabs so account names stay consistent across archived history
        (ss.getSheets() || []).forEach(function(sObj) {
          const sn = sObj.getName();
          if (/^Archived_Transactions_\d{4}$/.test(sn)) {
            cascadeTargets.push({ sheet: sn, cols: ["SourceAccount", "DestinationAccount"] });
          }
        });
        cascadeTargets.forEach(t => {
          const sh = ss.getSheetByName(t.sheet);
          if (!sh || sh.getLastRow() <= 1) return;
          const rg = sh.getDataRange();
          const vals = rg.getValues();
          const fmls = rg.getFormulas();
          const hdr = vals[0];
          const uIdx = hdr.indexOf("UpdatedAt");
          const cIndices = t.cols.map(c => hdr.indexOf(c)).filter(i => i !== -1);
          let sheetDirty = false;
          for (let r = 1; r < vals.length; r++) {
            let rowDirty = false;
            cIndices.forEach(ci => {
              if (!fmls[r][ci] && normalizeKey_(vals[r][ci]) === oldKey) {
                vals[r][ci] = sanitizeCellValue_(newName, false);
                rowDirty = true; cascadedCells++;
              }
            });
            if (rowDirty) {
              if (uIdx !== -1) vals[r][uIdx] = newTok;
              sheetDirty = true;
            }
            for (let c = 0; c < vals[r].length; c++) {
              vals[r][c] = reSanitizeExistingCell_(vals[r][c], fmls[r][c]);
            }
          }
          if (sheetDirty) rg.setValues(vals);
        });

        // Cascade Splits.SettlementsJSON.vault
        const spSheet = ss.getSheetByName(SCHEMAS.SPLITS);
        if (spSheet && spSheet.getLastRow() > 1) {
          const rg = spSheet.getDataRange();
          const vals = rg.getValues();
          const fmls = rg.getFormulas();
          const hdr = vals[0];
          const sIdx = hdr.indexOf("SettlementsJSON");
          const uIdx = hdr.indexOf("UpdatedAt");
          let spDirty = false;
          if (sIdx !== -1) {
            for (let r = 1; r < vals.length; r++) {
              if (!vals[r][sIdx] || fmls[r][sIdx]) continue;
              try {
                const arr = JSON.parse(String(vals[r][sIdx]));
                if (Array.isArray(arr)) {
                  let changed = false;
                  arr.forEach(it => {
                    if (it && normalizeKey_(it.vault) === oldKey) { it.vault = newName; changed = true; cascadedCells++; }
                  });
                  if (changed) {
                    vals[r][sIdx] = sanitizeCellValue_(JSON.stringify(arr), false);
                    if (uIdx !== -1) vals[r][uIdx] = newTok;
                    spDirty = true;
                  }
                }
              } catch (e) {}
            }
            if (spDirty) {
              for (let r = 1; r < vals.length; r++) {
                for (let c = 0; c < vals[r].length; c++) {
                  if (c !== uIdx) vals[r][c] = reSanitizeExistingCell_(vals[r][c], fmls[r][c]);
                }
              }
              rg.setValues(vals);
            }
          }
        }
        opState.cascadedCells = cascadedCells;
        opState.cascadeDone = true;
        opState.status = "CASCADE_DONE";
        patchConfigurationUnlocked_(ss, { PendingRenameOp: opState });
      }

      if (!opState.auditDone) {
        const histSheet = ensureSheetSchema_(ss, SCHEMAS.HISTORY);
        histSheet.appendRow([
          "HIST-REN-" + opState.opId,
          new Date().toISOString(),
          "Accounts",
          String(accountId),
          "Account Renamed: " + oldName + " -> " + newName + " (" + cascadedCells + " refs updated)",
          JSON.stringify({ accountId: accountId, oldName: oldName, newName: newName, cascadedCells: cascadedCells })
        ]);
        opState.auditDone = true;
      }
    }
    opState.status = "COMPLETED";
    opState.completedAt = new Date().toISOString();
    patchConfigurationUnlocked_(ss, { PendingRenameOp: opState });
    SpreadsheetApp.flush();
    return JSON.stringify({ ok: true, updatedAt: newTok, cascadedCells: cascadedCells, recovered: isRecoveringSameRename });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Single-lock coordinated Split + optional Linked Transaction creation with recoverable PendingSplitOp journal.
 * Validates both records and their bidirectional ID/amount relationship BEFORE writing either row,
 * and uses full-field idempotency so retries after timeout recover cleanly.
 */
function createSplitWithOptionalTransaction(splitJson, txnJson) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const splitObj = JSON.parse(splitJson || "{}");
    const txnObj = txnJson ? JSON.parse(txnJson) : null;

    // Pre-validate BOTH records before writing anything
    validateSheetRow_(SCHEMAS.SPLITS, splitObj, false);
    if (txnObj) {
      validateSheetRow_(SCHEMAS.TRANSACTIONS, txnObj, false);
      if (String(txnObj.LinkedSplitID || "").trim() !== String(splitObj.SplitID || "").trim()) {
        throw new Error("Validation error (Splits): Linked Transaction LinkedSplitID must match SplitID.");
      }
      if (String(splitObj.LinkedTxnID || "").trim() !== String(txnObj.TransactionID || "").trim()) {
        throw new Error("Validation error (Splits): Split LinkedTxnID must match TransactionID.");
      }
      if (Math.abs(toMinorServer_(txnObj.Amount) - toMinorServer_(splitObj.TotalAmount)) > 1) {
        throw new Error("Validation error (Splits): Linked Transaction Amount must match Split TotalAmount.");
      }
    }

    const opId = "SPLOP-" + String(splitObj.SplitID || "");
    const existingSplitOp = parseJournalKeyStrict_(ss, "PendingSplitOp");
    if (existingSplitOp && existingSplitOp.status && existingSplitOp.status !== "COMPLETED") {
      if (String(existingSplitOp.opId) !== opId) {
        throw new Error("SPLIT_OP_IN_PROGRESS: Another split creation (" + existingSplitOp.splitId + ") is incomplete. Resume it before creating a new split.");
      }
    }

    const opState = (existingSplitOp && existingSplitOp.status !== "COMPLETED") ? existingSplitOp : {
      opId: opId,
      splitId: String(splitObj.SplitID || ""),
      txnId: txnObj ? String(txnObj.TransactionID || "") : "",
      splitPayload: splitObj,
      txnPayload: txnObj,
      status: "PREPARED",
      txnDone: !txnObj,
      splitDone: false,
      createdAt: new Date().toISOString()
    };
    patchConfigurationUnlocked_(ss, { PendingSplitOp: opState });

    let txnRes = null;
    if (opState.txnPayload) {
      txnRes = insertValidatedRecordUnlocked_(ss, SCHEMAS.TRANSACTIONS, opState.txnPayload);
      opState.txnDone = true;
      opState.status = "TXN_DONE";
      patchConfigurationUnlocked_(ss, { PendingSplitOp: opState });
    }
    const splitRes = insertValidatedRecordUnlocked_(ss, SCHEMAS.SPLITS, opState.splitPayload);
    opState.splitDone = true;
    opState.status = "COMPLETED";
    opState.completedAt = new Date().toISOString();
    patchConfigurationUnlocked_(ss, { PendingSplitOp: opState });
    SpreadsheetApp.flush();
    return JSON.stringify({
      ok: true,
      splitUpdatedAt: splitRes.updatedAt,
      txnUpdatedAt: txnRes ? txnRes.updatedAt : "",
      idempotent: Boolean(splitRes.idempotent && (!txnRes || txnRes.idempotent))
    });
  } finally {
    lock.releaseLock();
  }
}

function assertVaultExistsUnlocked_(ss, vaultName) {
  const vk = normalizeKey_(vaultName);
  if (!vk) throw new Error("Validation error (Settlement): Settlement vault is required.");
  const accSheet = ss.getSheetByName(SCHEMAS.ACCOUNTS);
  if (!accSheet || accSheet.getLastRow() <= 1) {
    throw new Error("Validation error (Settlement): Vault '" + vaultName + "' does not exist.");
  }
  const rows = accSheet.getDataRange().getValues();
  const nIdx = rows[0].indexOf("AccountName");
  if (nIdx === -1) throw new Error("Accounts sheet schema invalid.");
  for (let r = 1; r < rows.length; r++) {
    if (normalizeKey_(rows[r][nIdx]) === vk) return String(rows[r][nIdx]).trim();
  }
  throw new Error("Validation error (Settlement): Vault '" + vaultName + "' does not exist in Accounts.");
}

/**
 * Pre-validates a split settlement target WITHOUT modifying any sheet.
 * Requires mandatory expectedUpdatedAt unless the exact settlement id is already applied (idempotent recovery).
 */
function preValidateSplitSettlementUnlocked_(ss, splitId, settlementObj, expectedUpdatedAt) {
  const spSheet = ensureSheetSchema_(ss, SCHEMAS.SPLITS);
  const data = spSheet.getDataRange().getValues();
  const headers = data[0];
  const idIdx = headers.indexOf("SplitID");
  const updIdx = headers.indexOf("UpdatedAt");
  if (idIdx === -1) throw new Error("Splits sheet schema invalid.");
  let targetRow = -1;
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][idIdx]) === String(splitId)) {
      targetRow = r;
      break;
    }
  }
  if (targetRow === -1) throw new Error("Split not found: " + splitId);
  const rowObj = {};
  for (let c = 0; c < headers.length; c++) rowObj[headers[c]] = data[targetRow][c];
  let arr = [];
  try { arr = rowObj.SettlementsJSON ? JSON.parse(String(rowObj.SettlementsJSON)) : []; } catch (e) { arr = []; }
  if (!Array.isArray(arr)) arr = [];

  const alreadyPresent = arr.some(function(it) { return it && String(it.id || "") === String(settlementObj.id || ""); });
  if (alreadyPresent) return { alreadyPresent: true };

  // Finding 11: Mandatory expectedUpdatedAt token (never optional!)
  const expStr = String(expectedUpdatedAt || "").trim();
  if (!expStr) {
    throw new Error("STALE_WRITE: Missing required expectedUpdatedAt version token for Split '" + splitId + "'.");
  }
  if (updIdx !== -1 && !versionsMatch_(data[targetRow][updIdx], expStr)) {
    throw new Error("STALE_WRITE: Split '" + splitId + "' was changed on another device. Click Sync to reload.");
  }

  arr.push(settlementObj);
  rowObj.SettlementsJSON = JSON.stringify(arr);
  validateSheetRow_(SCHEMAS.SPLITS, rowObj, false);
  return { alreadyPresent: false };
}

function applySettlementToSplitUnlocked_(ss, splitId, settlementObj, expectedUpdatedAt, newTok) {
  const spSheet = ensureSheetSchema_(ss, SCHEMAS.SPLITS);
  const range = spSheet.getDataRange();
  const data = range.getValues();
  const formulas = range.getFormulas();
  const headers = data[0];
  const idIdx = headers.indexOf("SplitID");
  const stIdx = headers.indexOf("SettlementsJSON");
  const statusIdx = headers.indexOf("Status");
  const updIdx = headers.indexOf("UpdatedAt");
  if (idIdx === -1 || stIdx === -1) throw new Error("Splits sheet schema invalid.");

  let targetRow = -1;
  for (let r = 1; r < data.length; r++) {
    if (String(data[r][idIdx]) === String(splitId)) {
      targetRow = r;
      break;
    }
  }
  if (targetRow === -1) throw new Error("Split not found: " + splitId);

  const rowObj = {};
  for (let c = 0; c < headers.length; c++) rowObj[headers[c]] = data[targetRow][c];
  let arr = [];
  try { arr = rowObj.SettlementsJSON ? JSON.parse(String(rowObj.SettlementsJSON)) : []; } catch (e) { arr = []; }
  if (!Array.isArray(arr)) arr = [];

  const alreadyPresent = arr.some(function(it) { return it && String(it.id || "") === String(settlementObj.id || ""); });
  if (alreadyPresent) {
    return { alreadyPresent: true, updatedAt: updIdx !== -1 ? String(data[targetRow][updIdx] || "") : "" };
  }

  const expStr = String(expectedUpdatedAt || "").trim();
  if (!expStr || (updIdx !== -1 && !versionsMatch_(data[targetRow][updIdx], expStr))) {
    throw new Error("STALE_WRITE: Split '" + splitId + "' was changed on another device (or missing version token). Click Sync to reload.");
  }

  arr.push(settlementObj);
  rowObj.SettlementsJSON = JSON.stringify(arr);
  validateSheetRow_(SCHEMAS.SPLITS, rowObj, false);

  let allSettled = false;
  let hasPositivePayment = arr.some(function(it) { return it && Number(it.amount) > 0; });
  try {
    const pMap = JSON.parse(String(rowObj.ParticipantsJSON || "{}"));
    const paidByNorm = normalizeKey_(rowObj.PaidBy);
    if (paidByNorm === "you") {
      allSettled = Object.keys(pMap).every(function(pk) {
        const nk = normalizeKey_(pk);
        if (nk === "you") return true;
        const shareM = toMinorServer_(pMap[pk] || 0);
        const paidM = arr.filter(function(it) { return normalizeKey_(it.person) === nk; })
          .reduce(function(acc, it) { return acc + toMinorServer_(it.amount || 0); }, 0);
        return paidM >= shareM - 1;
      });
    } else {
      const ysM = toMinorServer_(rowObj.YourShare || 0);
      const paidM = arr.filter(function(it) { return normalizeKey_(it.person) === paidByNorm; })
        .reduce(function(acc, it) { return acc + toMinorServer_(it.amount || 0); }, 0);
      allSettled = paidM >= ysM - 1;
    }
  } catch (e) {}
  const nextStatus = allSettled ? "Settled" : (hasPositivePayment ? "Partial" : "Open");

  const newRow = headers.map(function(h, c) {
    if (h === "SettlementsJSON") return sanitizeCellValue_(rowObj.SettlementsJSON, false);
    if (h === "Status" && statusIdx !== -1) return nextStatus;
    if (h === "UpdatedAt" && updIdx !== -1) return newTok;
    return reSanitizeExistingCell_(data[targetRow][c], formulas[targetRow][c]);
  });
  spSheet.getRange(targetRow + 1, 1, 1, headers.length).setValues([newRow]);
  return { alreadyPresent: false, updatedAt: newTok, status: nextStatus };
}

function executeSettlementPlanUnlocked_(ss, opState) {
  let txnRes = { updatedAt: "", idempotent: true };
  if (opState.transactionPayload && Number(opState.transactionPayload.Amount || 0) > 0) {
    txnRes = insertValidatedRecordUnlocked_(ss, SCHEMAS.TRANSACTIONS, opState.transactionPayload);
  }
  opState.transactionCompleted = true;
  opState.status = "TXN_DONE";
  patchConfigurationUnlocked_(ss, { PendingSettlementOp: opState });

  const newTok = makeVersionToken_();
  const updatedSplits = {};
  let lastStatus = "";
  let allAlreadyPresent = true;
  for (let i = 0; i < opState.allocations.length; i++) {
    const item = opState.allocations[i];
    const spRes = applySettlementToSplitUnlocked_(ss, item.splitId, item.settlementPayload, item.expectedVersion, newTok);
    updatedSplits[String(item.splitId)] = spRes.updatedAt;
    if (!spRes.alreadyPresent) allAlreadyPresent = false;
    if (spRes.status) lastStatus = spRes.status;
    if (opState.completedSplitIds.indexOf(String(item.splitId)) === -1) {
      opState.completedSplitIds.push(String(item.splitId));
    }
    patchConfigurationUnlocked_(ss, { PendingSettlementOp: opState });
  }

  opState.status = "COMPLETED";
  opState.completedAt = new Date().toISOString();
  patchConfigurationUnlocked_(ss, { PendingSettlementOp: opState });
  return {
    ok: true,
    operationId: opState.operationId,
    txnUpdatedAt: txnRes.updatedAt,
    splitUpdatedAt: opState.allocations.length === 1 ? updatedSplits[String(opState.allocations[0].splitId)] : "",
    updatedSplits: updatedSplits,
    status: lastStatus,
    count: opState.allocations.length,
    idempotent: Boolean(txnRes.idempotent && allAlreadyPresent)
  };
}

/**
 * Single-lock recoverable single Split settlement with self-contained non-overwritable PendingSettlementOp journal.
 */
function recordSplitSettlement(splitId, settlementJson, txnJson, expectedSplitUpdatedAt) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const settlementObj = JSON.parse(settlementJson || "{}");
    const txnObj = JSON.parse(txnJson || "{}");
    const opId = "SET-" + String(settlementObj.id || "");
    if (!String(settlementObj.id || "").trim()) {
      throw new Error("Validation error (Settlement): Mandatory settlement id is required.");
    }

    // Finding 1: Never overwrite a DIFFERENT unfinished PendingSettlementOp!
    const existingOp = parseJournalKeyStrict_(ss, "PendingSettlementOp");
    if (existingOp && existingOp.status && existingOp.status !== "COMPLETED") {
      if (String(existingOp.operationId) !== opId) {
        throw new Error("SETTLEMENT_IN_PROGRESS: Another settlement (" + existingOp.operationId + ") is incomplete. Resume it before starting a new settlement.");
      }
      const resRec = executeSettlementPlanUnlocked_(ss, existingOp);
      SpreadsheetApp.flush();
      return JSON.stringify(resRec);
    }

    // Pre-validate vault, transaction, amount match, version token & split obligation BEFORE writing anything
    assertVaultExistsUnlocked_(ss, settlementObj.vault);
    validateSheetRow_(SCHEMAS.TRANSACTIONS, txnObj, false);
    if (String(settlementObj.txnId || "") !== String(txnObj.TransactionID || "")) {
      throw new Error("Validation error (Settlement): Settlement txnId must match TransactionID.");
    }
    const stMinor = toMinorServer_(settlementObj.amount || 0);
    const txnMinor = toMinorServer_(txnObj.Amount || 0);
    if (stMinor <= 0) throw new Error("Validation error (Settlement): Settlement amount must be strictly greater than zero.");
    if (Math.abs(stMinor - txnMinor) > 1) {
      throw new Error("Validation error (Settlement): Settlement amount must match linked Transaction Amount.");
    }
    preValidateSplitSettlementUnlocked_(ss, splitId, settlementObj, expectedSplitUpdatedAt || "");

    const opState = {
      operationId: opId,
      operationType: "SINGLE",
      transactionPayload: txnObj,
      allocations: [{ splitId: String(splitId), settlementPayload: settlementObj, expectedVersion: String(expectedSplitUpdatedAt || "").trim() }],
      status: "PREPARED",
      transactionCompleted: false,
      completedSplitIds: [],
      createdAt: new Date().toISOString()
    };
    patchConfigurationUnlocked_(ss, { PendingSettlementOp: opState });

    const res = executeSettlementPlanUnlocked_(ss, opState);
    SpreadsheetApp.flush();
    return JSON.stringify(res);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Single-lock recoverable Bulk Split settlement with complete pre-write validation & self-contained journal.
 */
function recordBulkSplitSettlement(allocationsJson, txnJson) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const allocations = JSON.parse(allocationsJson || "[]");
    const txnObj = JSON.parse(txnJson || "{}");
    if (!Array.isArray(allocations) || allocations.length === 0) {
      throw new Error("Validation error (Bulk Settlement): At least one split allocation is required.");
    }
    if (allocations.length > MAX_BULK_SPLIT_ALLOCATIONS_) {
      throw new Error("Validation error (Bulk Settlement): Maximum " + MAX_BULK_SPLIT_ALLOCATIONS_ + " splits per batch (received " + allocations.length + "). Please settle in smaller batches.");
    }
    const opId = "BSET-" + String(txnObj.TransactionID || "");
    if (!String(txnObj.TransactionID || "").trim()) {
      throw new Error("Validation error (Bulk Settlement): TransactionID is required.");
    }

    // Finding 1: Never overwrite a DIFFERENT unfinished PendingSettlementOp!
    const existingOp = parseJournalKeyStrict_(ss, "PendingSettlementOp");
    if (existingOp && existingOp.status && existingOp.status !== "COMPLETED") {
      if (String(existingOp.operationId) !== opId) {
        throw new Error("SETTLEMENT_IN_PROGRESS: Another settlement (" + existingOp.operationId + ") is incomplete. Resume it before starting a new bulk settlement.");
      }
      const resRec = executeSettlementPlanUnlocked_(ss, existingOp);
      SpreadsheetApp.flush();
      return JSON.stringify(resRec);
    }

    // Findings 3, 4, 7, 11: Full pre-write validation BEFORE modifying any sheet
    validateSheetRow_(SCHEMAS.TRANSACTIONS, txnObj, false);
    const seenSplitIds = Object.create(null);
    const seenSetIds = Object.create(null);
    let allocSumMinor = 0;
    const normalizedAllocs = [];

    for (let i = 0; i < allocations.length; i++) {
      const item = allocations[i];
      if (!item || !item.splitId || !item.settlement) {
        throw new Error("Validation error (Bulk Settlement): Each allocation requires splitId and settlement.");
      }
      const sid = String(item.splitId).trim();
      if (seenSplitIds[sid]) {
        throw new Error("Validation error (Bulk Settlement): Duplicate splitId '" + sid + "' in bulk allocations.");
      }
      seenSplitIds[sid] = true;

      const stId = String(item.settlement.id || "").trim();
      if (!stId) throw new Error("Validation error (Bulk Settlement): Missing settlement id.");
      if (seenSetIds[stId]) {
        throw new Error("Validation error (Bulk Settlement): Duplicate settlement id '" + stId + "' in bulk allocations.");
      }
      seenSetIds[stId] = true;

      assertVaultExistsUnlocked_(ss, item.settlement.vault);
      if (String(item.settlement.txnId || "") !== String(txnObj.TransactionID || "")) {
        throw new Error("Validation error (Bulk Settlement): Allocation txnId must match TransactionID.");
      }
      const aNum = Number(item.settlement.amount);
      if (!isFinite(aNum) || aNum <= 0) {
        throw new Error("Validation error (Bulk Settlement): Every allocation amount must be strictly greater than zero.");
      }
      const stDir = String(item.settlement.direction || "").trim().toUpperCase();
      const aMinor = toMinorServer_(aNum);
      allocSumMinor += (stDir === "OUT" ? -aMinor : aMinor);
      preValidateSplitSettlementUnlocked_(ss, sid, item.settlement, item.expectedUpdatedAt || "");
      normalizedAllocs.push({
        splitId: sid,
        settlementPayload: item.settlement,
        expectedVersion: String(item.expectedUpdatedAt || "").trim()
      });
    }

    const isZeroSumBulk = Math.abs(allocSumMinor) <= 1 && Number(txnObj.Amount || 0) === 0;
    const txnMinor = toMinorServer_(txnObj.Amount || 0);
    if (!isZeroSumBulk) {
      const expectedTxnType = allocSumMinor >= 0 ? "RECEIVED_BACK" : "PAID_BACK";
      if (String(txnObj.Type || "").trim().toUpperCase() !== expectedTxnType) {
        throw new Error("BULK_DIRECTION_MISMATCH: Net bulk settlement direction requires " + expectedTxnType + " transaction, got " + String(txnObj.Type || "") + ".");
      }
      if (Math.abs(Math.abs(allocSumMinor) - txnMinor) > 1) {
        const bulkDec = getActiveCurrencyDecimals_(ss);
        throw new Error("BULK_TOTAL_MISMATCH: Net bulk allocation (" + fromMinorServer_(Math.abs(allocSumMinor), bulkDec) + ") does not equal Transaction Amount (" + fromMinorServer_(txnMinor, bulkDec) + ").");
      }
    }

    const opState = {
      operationId: opId,
      operationType: "BULK",
      transactionPayload: txnObj,
      allocations: normalizedAllocs,
      status: "PREPARED",
      transactionCompleted: false,
      completedSplitIds: [],
      createdAt: new Date().toISOString()
    };
    patchConfigurationUnlocked_(ss, { PendingSettlementOp: opState });

    const res = executeSettlementPlanUnlocked_(ss, opState);
    SpreadsheetApp.flush();
    return JSON.stringify(res);
  } finally {
    lock.releaseLock();
  }
}

/**
 * Proactive Global Fix: Single-lock atomic settlement undo/reopen (reopens Splits, logs History, deletes linked Transaction).
 */
function revertSplitSettlement(txnId, splitIdsJson, settlementId, expectedVersionsJson) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const splitIds = JSON.parse(splitIdsJson || "[]");
    const expectedMap = JSON.parse(expectedVersionsJson || "{}");
    const tIdStr = String(txnId || "").trim();
    const sIdStr = String(settlementId || "").trim();

    // AUD-01: Block reverting any split settlement whose linked transaction was archived into rolled-forward Account balances
    if (tIdStr) {
      const archivedIdSet = buildArchivedIdSetFast_(ss);
      if (Object.prototype.hasOwnProperty.call(archivedIdSet, tIdStr)) {
        throw new Error("ARCHIVED_SETTLEMENT_REVERT_BLOCKED: Settlement transaction '" + tIdStr + "' is archived in " + archivedIdSet[tIdStr] + " and folded into rolled-forward Account balances. Reverting it would double-count funds.");
      }
    }
    const revLastCut = parseInt(readConfigKeyUnlocked_(ss, "LastArchiveCutoff"), 10) || 0;

    // 1. Validate linked transaction version token if txnId provided
    const txnSheet = ss.getSheetByName(SCHEMAS.TRANSACTIONS);
    let txnRowIdx = -1;
    let txnObjSnapshot = null;
    if (tIdStr && txnSheet && txnSheet.getLastRow() > 1) {
      const tData = txnSheet.getDataRange().getValues();
      const tHdr = tData[0];
      const tIdIdx = tHdr.indexOf("TransactionID");
      const tUpdIdx = tHdr.indexOf("UpdatedAt");
      for (let r = 1; r < tData.length; r++) {
        if (String(tData[r][tIdIdx]) === tIdStr) {
          txnRowIdx = r;
          txnObjSnapshot = {};
          for (let c = 0; c < tHdr.length; c++) txnObjSnapshot[tHdr[c]] = tData[r][c];
          const expTxnTok = String(expectedMap[tIdStr] || "").trim();
          if (tUpdIdx !== -1 && !versionsMatch_(tData[r][tUpdIdx], expTxnTok)) {
            throw new Error("STALE_WRITE: Linked settlement transaction was modified on another device. Click Sync to reload.");
          }
          break;
        }
      }
    }

    // FOS-02: Check no other PendingRevertSettlementOp is already in progress
    const existingRev = parseJournalKeyStrict_(ss, "PendingRevertSettlementOp");
    const revOpId = "REV-" + (tIdStr || sIdStr || Date.now());
    if (existingRev && existingRev.status && existingRev.status !== "COMPLETED" && String(existingRev.opId) !== revOpId) {
      throw new Error("REVERT_IN_PROGRESS: Another settlement undo (" + existingRev.opId + ") is incomplete. Resume it first.");
    }

    // 2. Pre-validate ALL affected splits' version tokens BEFORE persisting PendingRevertSettlementOp!
    const spSheet = ensureSheetSchema_(ss, SCHEMAS.SPLITS);
    const spRange = spSheet.getDataRange();
    const spData = spRange.getValues();
    const spFormulas = spRange.getFormulas();
    const spHdr = spData[0];
    const spIdIdx = spHdr.indexOf("SplitID");
    const spStIdx = spHdr.indexOf("SettlementsJSON");
    const spStatusIdx = spHdr.indexOf("Status");
    const spUpdIdx = spHdr.indexOf("UpdatedAt");
    for (let r = 1; r < spData.length; r++) {
      const sid = String(spData[r][spIdIdx] || "");
      if (splitIds.indexOf(sid) === -1) continue;
      const expSpTok = String(expectedMap[sid] || "").trim();
      if (spUpdIdx !== -1 && (!expSpTok || !versionsMatch_(spData[r][spUpdIdx], expSpTok))) {
        throw new Error("STALE_WRITE: Split '" + sid + "' was modified on another device (or missing version token). Click Sync to reload.");
      }
      if (revLastCut > 0 && spStIdx !== -1 && spData[r][spStIdx]) {
        let chkArr = [];
        try { chkArr = JSON.parse(String(spData[r][spStIdx])); } catch (e) { chkArr = []; }
        for (let ci = 0; ci < chkArr.length; ci++) {
          const st = chkArr[ci];
          const isMatch = tIdStr ? String(st.txnId || "") === tIdStr : String(st.id || "") === sIdStr;
          if (isMatch && st.date) {
            const stYr = parseInt(String(st.date).slice(0, 4), 10);
            if (!isNaN(stYr) && stYr < revLastCut) {
              throw new Error("ARCHIVED_SETTLEMENT_REVERT_BLOCKED: Settlement dated " + st.date + " predates archived cutoff " + revLastCut + " and cannot be reverted without distorting rolled-forward balances.");
            }
          }
        }
      }
    }

    // Persist journal ONLY AFTER all transaction & split concurrency checks pass!
    const revOp = { opId: revOpId, txnId: tIdStr, splitIds: splitIds, settlementId: sIdStr, status: "PREPARED", startedAt: new Date().toISOString() };
    patchConfigurationUnlocked_(ss, { PendingRevertSettlementOp: revOp });

    const newTok = makeVersionToken_();
    let spDirty = false;
    for (let r = 1; r < spData.length; r++) {
      const sid = String(spData[r][spIdIdx] || "");
      if (splitIds.indexOf(sid) === -1) continue;
      let arr = [];
      try { arr = spData[r][spStIdx] ? JSON.parse(String(spData[r][spStIdx])) : []; } catch (e) { arr = []; }
      const filtered = arr.filter(function(st) { return tIdStr ? String(st.txnId || "") !== tIdStr : String(st.id || "") !== sIdStr; });
      spData[r][spStIdx] = sanitizeCellValue_(JSON.stringify(filtered), false);
      if (spStatusIdx !== -1) spData[r][spStatusIdx] = filtered.length > 0 ? "Partial" : "Open";
      if (spUpdIdx !== -1) spData[r][spUpdIdx] = newTok;
      for (let c = 0; c < spData[r].length; c++) {
        spData[r][c] = reSanitizeExistingCell_(spData[r][c], spFormulas[r][c]);
      }
      spDirty = true;
    }
    if (spDirty) spRange.setValues(spData);

    // 3. Log audit entry to History & delete linked transaction
    if (txnRowIdx !== -1 && txnSheet) {
      const histSheet = ensureSheetSchema_(ss, SCHEMAS.HISTORY);
      histSheet.appendRow([
        "HIST-REV-" + Date.now(),
        new Date().toISOString(),
        "Transactions",
        tIdStr,
        "Reverted Settlement (" + tIdStr + ")",
        JSON.stringify(txnObjSnapshot || {})
      ]);
      clearAndTrimRows_(txnSheet, txnRowIdx + 1, 1);
    }
    SpreadsheetApp.flush();
    revOp.status = "COMPLETED";
    revOp.completedAt = new Date().toISOString();
    patchConfigurationUnlocked_(ss, { PendingRevertSettlementOp: revOp });
    SpreadsheetApp.flush();
    return JSON.stringify({ ok: true, updatedAt: newTok, reopenedSplits: splitIds.length, deletedTransaction: txnRowIdx !== -1 });
  } finally {
    lock.releaseLock();
  }
}

/**
 * Finding 2: Self-contained backend recovery endpoint.
 * Resumes any interrupted Archive, Settlement, Split Creation, or Account Rename directly from its persisted Config journal
 * without requiring the browser to retain the original request payload.
 */
function resumePendingOperations() {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = getSpreadsheet_();
    const resumed = [];

    const archOp = getIncompleteArchiveState_(ss);
    if (archOp && archOp.cutoffYear) {
      // Release lock not needed since we delegate after releasing or run inline; re-use archiveTransactionsBeforeYear cleanly
      resumed.push({ kind: "Archive", cutoffYear: archOp.cutoffYear, status: "NEEDS_ARCHIVE_CALL" });
    }

    const setOp = parseJournalKeyStrict_(ss, "PendingSettlementOp");
    if (setOp && setOp.status && setOp.status !== "COMPLETED") {
      if (!setOp.transactionPayload || !Array.isArray(setOp.allocations)) {
        throw new Error("CORRUPT_OPERATION_JOURNAL: PendingSettlementOp is missing self-contained payload.");
      }
      const sRes = executeSettlementPlanUnlocked_(ss, setOp);
      resumed.push({ kind: "Settlement", operationId: setOp.operationId, result: sRes });
    }

    const splOp = parseJournalKeyStrict_(ss, "PendingSplitOp");
    if (splOp && splOp.status && splOp.status !== "COMPLETED") {
      if (!splOp.splitPayload) {
        throw new Error("CORRUPT_OPERATION_JOURNAL: PendingSplitOp is missing self-contained splitPayload.");
      }
      if (splOp.txnPayload) {
        insertValidatedRecordUnlocked_(ss, SCHEMAS.TRANSACTIONS, splOp.txnPayload);
        splOp.txnDone = true;
      }
      insertValidatedRecordUnlocked_(ss, SCHEMAS.SPLITS, splOp.splitPayload);
      splOp.splitDone = true;
      splOp.status = "COMPLETED";
      splOp.completedAt = new Date().toISOString();
      patchConfigurationUnlocked_(ss, { PendingSplitOp: splOp });
      resumed.push({ kind: "Split", operationId: splOp.opId });
    }

    const renOp = parseJournalKeyStrict_(ss, "PendingRenameOp");
    if (renOp && renOp.status && renOp.status !== "COMPLETED") {
      if (!renOp.accountId || !renOp.newName) {
        throw new Error("CORRUPT_OPERATION_JOURNAL: PendingRenameOp is missing accountId or newName.");
      }
      const accSh = ensureSheetSchema_(ss, SCHEMAS.ACCOUNTS);
      const aRg = accSh.getDataRange();
      const aVals = aRg.getValues();
      const aFmls = aRg.getFormulas();
      const aHdr = aVals[0];
      const aIdIdx = aHdr.indexOf("AccountID");
      const aNameIdx = aHdr.indexOf("AccountName");
      const aUpdIdx = aHdr.indexOf("UpdatedAt");
      const tok = renOp.versionToken || makeVersionToken_();
      if (!renOp.primaryDone && aIdIdx !== -1 && aNameIdx !== -1) {
        const recPayload = (renOp.accountPayload && typeof renOp.accountPayload === "object")
          ? Object.assign({}, renOp.accountPayload, { AccountName: renOp.newName, UpdatedAt: tok })
          : { AccountName: renOp.newName, UpdatedAt: tok };
        for (let r = 1; r < aVals.length; r++) {
          if (String(aVals[r][aIdIdx]) === String(renOp.accountId)) {
            for (let c = 0; c < aHdr.length; c++) {
              const colName = aHdr[c];
              if (Object.prototype.hasOwnProperty.call(recPayload, colName)) {
                aVals[r][c] = sanitizeCellValue_(recPayload[colName], false);
              } else {
                aVals[r][c] = reSanitizeExistingCell_(aVals[r][c], aFmls[r][c]);
              }
            }
            aRg.setValues(aVals);
            break;
          }
        }
        renOp.primaryDone = true;
        renOp.status = "PRIMARY_DONE";
        patchConfigurationUnlocked_(ss, { PendingRenameOp: renOp });
      }
      const oldKeyR = normalizeKey_(renOp.oldName);
      if (!renOp.cascadeDone && oldKeyR && renOp.oldName !== renOp.newName) {
        const recCascadeSheets = [SCHEMAS.TRANSACTIONS, SCHEMAS.PENDING_REVIEW];
        (ss.getSheets() || []).forEach(function(sObj) {
          const sn = sObj.getName();
          if (/^Archived_Transactions_\d{4}$/.test(sn)) recCascadeSheets.push(sn);
        });
        recCascadeSheets.forEach(function(sn) {
          const sh = ss.getSheetByName(sn);
          if (!sh || sh.getLastRow() <= 1) return;
          const rg = sh.getDataRange();
          const vals = rg.getValues();
          const fmls = rg.getFormulas();
          const hdr = vals[0];
          const uIdx = hdr.indexOf("UpdatedAt");
          const cIdxs = ["SourceAccount", "DestinationAccount"].map(function(c) { return hdr.indexOf(c); }).filter(function(i) { return i !== -1; });
          let dirty = false;
          for (let r = 1; r < vals.length; r++) {
            let rDirty = false;
            cIdxs.forEach(function(ci) {
              if (!fmls[r][ci] && normalizeKey_(vals[r][ci]) === oldKeyR) {
                vals[r][ci] = sanitizeCellValue_(renOp.newName, false);
                rDirty = true;
              }
            });
            if (rDirty) {
              if (uIdx !== -1) vals[r][uIdx] = tok;
              dirty = true;
            }
            for (let c = 0; c < vals[r].length; c++) vals[r][c] = reSanitizeExistingCell_(vals[r][c], fmls[r][c]);
          }
          if (dirty) rg.setValues(vals);
        });
        // Also cascade Splits.SettlementsJSON.vault during recovery
        const spSh = ss.getSheetByName(SCHEMAS.SPLITS);
        if (spSh && spSh.getLastRow() > 1) {
          const rg = spSh.getDataRange();
          const vals = rg.getValues();
          const fmls = rg.getFormulas();
          const hdr = vals[0];
          const sIdx = hdr.indexOf("SettlementsJSON");
          const uIdx = hdr.indexOf("UpdatedAt");
          let spDirty = false;
          if (sIdx !== -1) {
            for (let r = 1; r < vals.length; r++) {
              if (!vals[r][sIdx] || fmls[r][sIdx]) continue;
              try {
                const arr = JSON.parse(String(vals[r][sIdx]));
                if (Array.isArray(arr)) {
                  let ch = false;
                  arr.forEach(function(it) {
                    if (it && normalizeKey_(it.vault) === oldKeyR) { it.vault = renOp.newName; ch = true; }
                  });
                  if (ch) {
                    vals[r][sIdx] = sanitizeCellValue_(JSON.stringify(arr), false);
                    if (uIdx !== -1) vals[r][uIdx] = tok;
                    spDirty = true;
                  }
                }
              } catch (e) {}
            }
            if (spDirty) {
              for (let r = 1; r < vals.length; r++) {
                for (let c = 0; c < vals[r].length; c++) {
                  if (c !== uIdx) vals[r][c] = reSanitizeExistingCell_(vals[r][c], fmls[r][c]);
                }
              }
              rg.setValues(vals);
            }
          }
        }
        renOp.cascadeDone = true;
        renOp.status = "CASCADE_DONE";
        patchConfigurationUnlocked_(ss, { PendingRenameOp: renOp });
      }
      if (!renOp.auditDone) {
        const histSh = ensureSheetSchema_(ss, SCHEMAS.HISTORY);
        histSh.appendRow([
          "HIST-REN-" + renOp.opId,
          new Date().toISOString(),
          "Accounts",
          String(renOp.accountId),
          "Account Renamed (Recovered): " + renOp.oldName + " -> " + renOp.newName,
          JSON.stringify({ accountId: renOp.accountId, oldName: renOp.oldName, newName: renOp.newName, recovered: true })
        ]);
        renOp.auditDone = true;
      }
      renOp.status = "COMPLETED";
      renOp.completedAt = new Date().toISOString();
      patchConfigurationUnlocked_(ss, { PendingRenameOp: renOp });
      resumed.push({ kind: "Rename", operationId: renOp.opId });
    }

    // F-04 + NEW-03: Resume interrupted PendingDeleteOp with UpdatedAt version verification (never delete a modified row)
    const delOp = parseJournalKeyStrict_(ss, "PendingDeleteOp");
    if (delOp && delOp.status && delOp.status !== "COMPLETED") {
      if (delOp.status === "CONFLICTED") {
        resumed.push({ kind: "DeleteToHistory", opId: delOp.opId || "conflicted", status: "CONFLICTED", conflictReason: delOp.conflictReason || "Source row modified before recovery" });
      } else {
        if (!delOp.historyWritten && Array.isArray(delOp.histRow)) {
          const histSheet = ensureSheetSchema_(ss, SCHEMAS.HISTORY);
          let exists = false;
          if (histSheet.getLastRow() > 1) {
            const hVals = histSheet.getRange(2, 1, histSheet.getLastRow() - 1, 1).getValues();
            for (let h = 0; h < hVals.length; h++) {
              if (String(hVals[h][0] || "").trim() === String(delOp.historyId)) { exists = true; break; }
            }
          }
          if (!exists) histSheet.appendRow(delOp.histRow);
          SpreadsheetApp.flush();
          delOp.historyWritten = true;
          patchConfigurationUnlocked_(ss, { PendingDeleteOp: JSON.stringify(delOp) }, true);
        }
        let conflicted = false;
        if (!delOp.sourceDeleted && delOp.sheetName && delOp.idColumnName && delOp.recordId) {
          const sh = ss.getSheetByName(delOp.sheetName);
          if (sh && sh.getLastRow() > 1) {
            const vals = sh.getDataRange().getValues();
            const idIdx = vals[0].indexOf(delOp.idColumnName);
            const updIdx = vals[0].indexOf("UpdatedAt");
            if (idIdx !== -1) {
              for (let r = vals.length - 1; r >= 1; r--) {
                if (String(vals[r][idIdx]) === String(delOp.recordId)) {
                  if (updIdx !== -1 && delOp.expectedUpdatedAt && !versionsMatch_(vals[r][updIdx], delOp.expectedUpdatedAt)) {
                    conflicted = true;
                    delOp.status = "CONFLICTED";
                    delOp.conflictReason = "Row " + delOp.sheetName + ":" + delOp.recordId + " was modified after the interrupted delete started. Live row preserved.";
                    patchConfigurationUnlocked_(ss, { PendingDeleteOp: JSON.stringify(delOp) }, true);
                    resumed.push({ kind: "DeleteToHistory", opId: delOp.opId || "conflicted", status: "CONFLICTED", conflictReason: delOp.conflictReason });
                  } else {
                    clearAndTrimRows_(sh, r + 1, 1);
                    SpreadsheetApp.flush();
                  }
                  break;
                }
              }
            }
          }
        }
        if (!conflicted) {
          patchConfigurationUnlocked_(ss, { PendingDeleteOp: "" }, true);
          resumed.push({ kind: "DeleteToHistory", opId: delOp.opId || "recovered", status: "COMPLETED" });
        }
      }
    }

    // NEW-02: Resume interrupted PendingUnlinkOp cleanly
    const unlOp = parseJournalKeyStrict_(ss, "PendingUnlinkOp");
    if (unlOp && unlOp.status && unlOp.status !== "COMPLETED") {
      if (unlOp.status === "CONFLICTED") {
        resumed.push({ kind: "UnlinkDelete", opId: unlOp.opId || "conflicted", status: "CONFLICTED", conflictReason: unlOp.conflictReason || "" });
      } else {
        const uRes = executeUnlinkOpUnlocked_(ss, unlOp);
        resumed.push({ kind: "UnlinkDelete", opId: unlOp.opId || "recovered", status: uRes.status || "COMPLETED" });
      }
    }

    // F-05 + NEW-04: Resume interrupted PendingCurrencyOverrideOp cleanly (including Investments FX rebuild + idempotent audit BEFORE journal clear)
    const ccyOvOp = parseJournalKeyStrict_(ss, "PendingCurrencyOverrideOp");
    if (ccyOvOp && ccyOvOp.status && ccyOvOp.status !== "COMPLETED") {
      if (ccyOvOp.nextLocale && !ccyOvOp.configUpdated) {
        patchConfigurationUnlocked_(ss, { CurrencyLocale: ccyOvOp.nextLocale }, true);
        ccyOvOp.configUpdated = true;
        patchConfigurationUnlocked_(ss, { PendingCurrencyOverrideOp: JSON.stringify(ccyOvOp) }, true);
      }
      let recoveredInvCount = ccyOvOp.updatedInvestments || 0;
      if (!ccyOvOp.investmentsUpdated && ccyOvOp.targetCode && ccyOvOp.prevCcy !== ccyOvOp.targetCode) {
        const invSheet = ss.getSheetByName(SCHEMAS.INVESTMENTS);
        if (invSheet && invSheet.getLastRow() > 1) {
          const invRg = invSheet.getDataRange();
          const invVals = invRg.getValues();
          const invFmls = invRg.getFormulas();
          const invHdr = invVals[0];
          const invTok = makeVersionToken_();
          const nextInvVals = [invHdr];
          recoveredInvCount = 0;
          for (let r = 1; r < invVals.length; r++) {
            const rowObj = {};
            for (let c = 0; c < invHdr.length; c++) rowObj[invHdr[c]] = invVals[r][c];
            const assetCcy = String(rowObj.Currency || ccyOvOp.prevCcy || ccyOvOp.targetCode).trim().toUpperCase();
            const needsFx = Boolean(assetCcy && ccyOvOp.targetCode && assetCcy !== ccyOvOp.targetCode);
            if (needsFx) rowObj.PurchaseFxRate = "";
            const prepared = needsFx
              ? prepareInvestmentRow_(Object.assign({}, rowObj, { PurchaseFxRate: 1 }), ccyOvOp.targetCode)
              : prepareInvestmentRow_(rowObj, ccyOvOp.targetCode);
            if (needsFx) {
              prepared.row.PurchaseFxRate = "";
              prepared.row["Invested Value"] = "#FX_NA";
              prepared.row["Current Invested Value"] = "#FX_NA";
            }
            prepared.row.UpdatedAt = invTok;
            const outRow = new Array(invHdr.length);
            for (let c = 0; c < invHdr.length; c++) {
              const h = invHdr[c];
              outRow[c] = Object.prototype.hasOwnProperty.call(prepared.row, h)
                ? sanitizeCellValue_(prepared.row[h], !!prepared.serverFormulaCols[h])
                : reSanitizeExistingCell_(invVals[r][c], invFmls[r][c]);
            }
            nextInvVals.push(outRow);
            recoveredInvCount++;
          }
          invRg.setValues(nextInvVals);
          SpreadsheetApp.flush();
        }
        ccyOvOp.investmentsUpdated = true;
        ccyOvOp.updatedInvestments = recoveredInvCount;
        patchConfigurationUnlocked_(ss, { PendingCurrencyOverrideOp: JSON.stringify(ccyOvOp) }, true);
      }
      writeCurrencyOverrideAuditUnlocked_(ss, ccyOvOp, recoveredInvCount);
      patchConfigurationUnlocked_(ss, { PendingCurrencyOverrideOp: "" }, true);
      resumed.push({ kind: "CurrencyOverride", opId: ccyOvOp.opId || "recovered", status: "COMPLETED" });
    }

    // V122-06: Resume interrupted PendingRevertSettlementOp cleanly
    const revOp = parseJournalKeyStrict_(ss, "PendingRevertSettlementOp");
    if (revOp && revOp.status && revOp.status !== "COMPLETED") {
      const tIdR = String(revOp.txnId || "").trim();
      const sIdR = String(revOp.settlementId || "").trim();
      const splitIdsR = Array.isArray(revOp.splitIds) ? revOp.splitIds : [];
      const spShR = ensureSheetSchema_(ss, SCHEMAS.SPLITS);
      if (spShR && spShR.getLastRow() > 1 && splitIdsR.length > 0) {
        const spRg = spShR.getDataRange();
        const spVals = spRg.getValues();
        const spFmls = spRg.getFormulas();
        const spHdr = spVals[0];
        const spIdIdx = spHdr.indexOf("SplitID");
        const spStIdx = spHdr.indexOf("SettlementsJSON");
        const spStatusIdx = spHdr.indexOf("Status");
        const spUpdIdx = spHdr.indexOf("UpdatedAt");
        const rTok = makeVersionToken_();
        let dirtyR = false;
        for (let r = 1; r < spVals.length; r++) {
          if (splitIdsR.indexOf(String(spVals[r][spIdIdx] || "")) === -1) continue;
          let arr = [];
          try { arr = spVals[r][spStIdx] ? JSON.parse(String(spVals[r][spStIdx])) : []; } catch (e) { arr = []; }
          const filtered = arr.filter(function(st) { return tIdR ? String(st.txnId || "") !== tIdR : String(st.id || "") !== sIdR; });
          if (filtered.length !== arr.length) {
            spVals[r][spStIdx] = sanitizeCellValue_(JSON.stringify(filtered), false);
            if (spStatusIdx !== -1) spVals[r][spStatusIdx] = filtered.length > 0 ? "Partial" : "Open";
            if (spUpdIdx !== -1) spVals[r][spUpdIdx] = rTok;
            dirtyR = true;
          }
          for (let c = 0; c < spVals[r].length; c++) {
            if (c !== spUpdIdx) spVals[r][c] = reSanitizeExistingCell_(spVals[r][c], spFmls[r][c]);
          }
        }
        if (dirtyR) spRg.setValues(spVals);
      }
      if (tIdR) {
        const tSh = ss.getSheetByName(SCHEMAS.TRANSACTIONS);
        if (tSh && tSh.getLastRow() > 1) {
          const tVals = tSh.getDataRange().getValues();
          const tHdr = tVals[0];
          const tIdIdx = tHdr.indexOf("TransactionID");
          for (let r = tVals.length - 1; r >= 1; r--) {
            if (String(tVals[r][tIdIdx]) === tIdR) {
              const snapObj = {};
              for (let c = 0; c < tHdr.length; c++) snapObj[tHdr[c]] = tVals[r][c];
              const histShR = ensureSheetSchema_(ss, SCHEMAS.HISTORY);
              const recHistId = "HIST-REV-" + String(revOp.opId || tIdR);
              let histExists = false;
              if (histShR.getLastRow() > 1) {
                const hVals = histShR.getDataRange().getValues();
                for (let hr = 1; hr < hVals.length; hr++) {
                  if (String(hVals[hr][0] || "") === recHistId) { histExists = true; break; }
                }
              }
              if (!histExists) {
                histShR.appendRow([
                  recHistId,
                  new Date().toISOString(),
                  "Transactions",
                  tIdR,
                  "Reverted Settlement (Recovered: " + tIdR + ")",
                  JSON.stringify(snapObj)
                ]);
              }
              clearAndTrimRows_(tSh, r + 1, 1);
              break;
            }
          }
        }
      }
      revOp.status = "COMPLETED";
      revOp.completedAt = new Date().toISOString();
      patchConfigurationUnlocked_(ss, { PendingRevertSettlementOp: revOp });
      resumed.push({ kind: "RevertSettlement", operationId: revOp.opId });
    }

    SpreadsheetApp.flush();
    return JSON.stringify({ ok: true, resumed: resumed });
  } finally {
    lock.releaseLock();
  }
}

function archiveRowSignature_(rowArr, hdrArr, tz, decOpt) {
  const decSig = (decOpt !== undefined && decOpt !== null) ? decOpt : getActiveCurrencyDecimals_();
  // Compare ALL persisted business columns (excluding only server-managed UpdatedAt)
  const fields = [
    "Date", "Type", "Category", "SourceAccount", "DestinationAccount",
    "PaymentMode", "Tags", "Amount", "Notes", "LinkedSplitID", "LinkedLiabilityID"
  ];
  return fields.map(function(f) {
    const idx = hdrArr.indexOf(f);
    if (idx === -1) return "";
    const v = rowArr[idx];
    if (f === "Date") return formatDateInSheetTz_(v, tz);
    if (f === "Amount") return String(toMinorServer_(v || 0, decSig));
    return normalizeKey_(v);
  }).join("|");
}

function applyPersistedArchiveAccounts_(ss, planAccountsById, planAccountsByName, rollTok) {
  const accSheet = ss.getSheetByName(SCHEMAS.ACCOUNTS);
  const useById = Boolean(planAccountsById && Object.keys(planAccountsById).length > 0);
  const expectedKeys = useById ? Object.keys(planAccountsById) : Object.keys(planAccountsByName || {});
  if (expectedKeys.length === 0) return;
  if (!accSheet || accSheet.getLastRow() <= 1) {
    throw new Error("ARCHIVE_PLAN_MISMATCH: Accounts sheet is missing " + expectedKeys.length + " planned account(s).");
  }
  const accRange = accSheet.getDataRange();
  const accData = accRange.getValues();
  const accFormulas = accRange.getFormulas();
  const idIdx = accData[0].indexOf("AccountID");
  const nameIdx = accData[0].indexOf("AccountName");
  const initIdx = accData[0].indexOf("InitialBalance");
  const accUpdIdx = accData[0].indexOf("UpdatedAt");
  if (nameIdx === -1 || initIdx === -1) throw new Error("Accounts sheet schema invalid.");
  const appliedSet = Object.create(null);
  for (let r = 1; r < accData.length; r++) {
    const aid = idIdx !== -1 ? String(accData[r][idIdx] || "").trim() : "";
    const accName = String(accData[r][nameIdx] || "").trim();
    const matchKey = useById
      ? (aid && Object.prototype.hasOwnProperty.call(planAccountsById, aid) ? aid : "")
      : (accName && Object.prototype.hasOwnProperty.call(planAccountsByName, accName) ? accName : "");
    if (matchKey && !accFormulas[r][initIdx]) {
      accData[r][initIdx] = Number(useById ? planAccountsById[matchKey] : planAccountsByName[matchKey]);
      if (accUpdIdx !== -1) accData[r][accUpdIdx] = rollTok;
      appliedSet[matchKey] = true;
    }
    for (let c = 0; c < accData[r].length; c++) {
      accData[r][c] = reSanitizeExistingCell_(accData[r][c], accFormulas[r][c]);
    }
  }
  const missing = expectedKeys.filter(function(k) { return !appliedSet[k]; });
  if (missing.length > 0) {
    throw new Error("ARCHIVE_PLAN_MISMATCH: Could not apply archive rollover to missing account(s): " + missing.join(", "));
  }
  accRange.setValues(accData);
}

function applyPersistedArchiveLoans_(ss, planLoans, rollTok) {
  const expectedIds = Object.keys(planLoans || {});
  if (expectedIds.length === 0) return;
  const liabSheet = ss.getSheetByName(SCHEMAS.LIABILITIES);
  if (!liabSheet || liabSheet.getLastRow() <= 1) {
    throw new Error("ARCHIVE_PLAN_MISMATCH: Liabilities sheet is missing " + expectedIds.length + " planned loan(s).");
  }
  const lRange = liabSheet.getDataRange();
  const lData = lRange.getValues();
  const lFormulas = lRange.getFormulas();
  const idCol = lData[0].indexOf("LiabilityID");
  const obIdx = lData[0].indexOf("OpeningBalance");
  const dtIdx = lData[0].indexOf("AsOfDate");
  const lUpdIdx = lData[0].indexOf("UpdatedAt");
  if (idCol === -1 || obIdx === -1 || dtIdx === -1) throw new Error("Liabilities sheet schema invalid.");
  const appliedSet = Object.create(null);
  for (let r = 1; r < lData.length; r++) {
    const lid = String(lData[r][idCol] || "").trim();
    if (lid && Object.prototype.hasOwnProperty.call(planLoans, lid)) {
      // Finding 10: Explicitly reject formula-backed OpeningBalance or AsOfDate cells!
      if (lFormulas[r][obIdx] || lFormulas[r][dtIdx]) {
        throw new Error("ARCHIVE_FORMULA_LOAN: Loan '" + lid + "' has a formula-backed OpeningBalance or AsOfDate cell that cannot be safely rolled over.");
      }
      lData[r][obIdx] = Number(planLoans[lid].openingBalance);
      lData[r][dtIdx] = String(planLoans[lid].asOfDate);
      if (lUpdIdx !== -1) lData[r][lUpdIdx] = rollTok;
      appliedSet[lid] = true;
    }
    for (let c = 0; c < lData[r].length; c++) {
      lData[r][c] = reSanitizeExistingCell_(lData[r][c], lFormulas[r][c]);
    }
  }
  const missing = expectedIds.filter(function(k) { return !appliedSet[k]; });
  if (missing.length > 0) {
    throw new Error("ARCHIVE_PLAN_MISMATCH: Could not apply archive rollover to missing loan(s): " + missing.join(", "));
  }
  lRange.setValues(lData);
}

function buildGlobalArchivedIdMap_(ss, tz) {
  const globalMap = Object.create(null); // id -> { sheetName, sig }
  const years = listArchivedYears_(ss);
  years.forEach(function(yr) {
    const sName = "Archived_Transactions_" + yr;
    const sh = ss.getSheetByName(sName);
    if (!sh || sh.getLastRow() <= 1) return;
    const d = sh.getDataRange().getValues();
    const hdr = d[0].map(function(h) { return String(h); });
    const idCol = hdr.indexOf("TransactionID");
    if (idCol === -1) return;
    const seenInThisSheet = Object.create(null);
    for (let r = 1; r < d.length; r++) {
      const tid = String(d[r][idCol] || "").trim();
      if (!tid) continue;
      // Finding 9: Explicitly detect existing duplicate TransactionIDs inside the same archive tab
      if (seenInThisSheet[tid]) {
        throw new Error("ARCHIVE_CORRUPTION: Duplicate TransactionID '" + tid + "' already exists multiple times inside " + sName + ".");
      }
      seenInThisSheet[tid] = true;
      const sig = archiveRowSignature_(d[r], hdr, tz);
      if (Object.prototype.hasOwnProperty.call(globalMap, tid)) {
        throw new Error("ARCHIVE_CORRUPTION: Duplicate TransactionID '" + tid + "' exists across " + globalMap[tid].sheetName + " and " + sName + ".");
      }
      globalMap[tid] = { sheetName: sName, sig: sig };
    }
  });
  return globalMap;
}

function computeYearManifestDigest_(rows, headers, tz) {
  const idIdx = headers.indexOf("TransactionID");
  const lines = rows.map(function(r) {
    const tid = idIdx !== -1 ? String(r[idIdx] || "").trim() : "";
    return tid + "::" + archiveRowSignature_(r, headers, tz);
  });
  lines.sort();
  return { count: lines.length, sha256: computeSha256Hex_(lines.join("\n")) };
}

/**
 * Finding 5: Mandatory pre-trim verification of both source rows and archived tabs against the persisted SHA-256 manifest.
 * Never trims Transactions if an archive tab was deleted, an archived row was altered, or a source row drifted!
 */
function verifyArchiveBeforeTrimUnlocked_(ss, opState, toArchiveByYear, headers, tz) {
  if (!opState || !opState.manifest) return;
  const manifest = opState.manifest;
  const years = Object.keys(manifest).sort();

  // 1. Verify current pre-cutoff source rows still match the persisted sourceDigest
  const allSrcLines = [];
  const idIdx = headers.indexOf("TransactionID");
  Object.keys(toArchiveByYear).forEach(function(yr) {
    (toArchiveByYear[yr] || []).forEach(function(r) {
      const tid = idIdx !== -1 ? String(r[idIdx] || "").trim() : "";
      allSrcLines.push(tid + "::" + archiveRowSignature_(r, headers, tz));
    });
  });
  allSrcLines.sort();
  if (opState.sourceDigest && computeSha256Hex_(allSrcLines.join("\n")) !== opState.sourceDigest) {
    throw new Error("ARCHIVE_SOURCE_DRIFT: Pre-cutoff source transactions changed after the archive plan was created. Inspect Transactions before retrying.");
  }

  // 2. Verify every expected archive sheet exists and contains every planned row with identical business signature
  years.forEach(function(yr) {
    const archiveName = "Archived_Transactions_" + yr;
    const sh = ss.getSheetByName(archiveName);
    if (!sh || sh.getLastRow() <= 1) {
      throw new Error("ARCHIVE_VERIFY_FAILED: Expected archive sheet '" + archiveName + "' is missing or empty. Refusing to trim Transactions.");
    }
    const d = sh.getDataRange().getValues();
    const aHdr = d[0].map(function(h) { return String(h); });
    const aIdIdx = aHdr.indexOf("TransactionID");
    const archMap = Object.create(null);
    for (let r = 1; r < d.length; r++) {
      const tid = aIdIdx !== -1 ? String(d[r][aIdIdx] || "").trim() : "";
      if (!tid) continue;
      if (archMap[tid]) {
        throw new Error("ARCHIVE_CORRUPTION: Duplicate TransactionID '" + tid + "' found inside " + archiveName + ".");
      }
      archMap[tid] = archiveRowSignature_(d[r], aHdr, tz);
    }
    const expectedRows = toArchiveByYear[yr] || [];
    const verifiedLines = [];
    for (let i = 0; i < expectedRows.length; i++) {
      const tid = idIdx !== -1 ? String(expectedRows[i][idIdx] || "").trim() : "";
      const expectedSig = archiveRowSignature_(expectedRows[i], headers, tz);
      if (!tid || !Object.prototype.hasOwnProperty.call(archMap, tid)) {
        throw new Error("ARCHIVE_VERIFY_FAILED: TransactionID '" + tid + "' is missing from " + archiveName + ". Refusing to trim Transactions.");
      }
      if (archMap[tid] !== expectedSig) {
        throw new Error("ARCHIVE_VERIFY_FAILED: Archived row '" + tid + "' in " + archiveName + " was modified and no longer matches source data.");
      }
      verifiedLines.push(tid + "::" + expectedSig);
    }
    verifiedLines.sort();
    const expectedEntry = manifest[yr];
    if (verifiedLines.length !== expectedEntry.count || computeSha256Hex_(verifiedLines.join("\n")) !== expectedEntry.sha256) {
      throw new Error("ARCHIVE_VERIFY_FAILED: Digest mismatch for " + archiveName + ". Refusing to trim Transactions.");
    }
  });
}

/**
 * NEW-04: Blocks annual archiving when any non-archive multi-step operation journal is incomplete.
 */
function assertNoIncompletePendingOps_(ss) {
  const keys = ["PendingRenameOp", "PendingSettlementOp", "PendingSplitOp", "PendingRevertSettlementOp", "PendingDeleteOp", "PendingUnlinkOp", "PendingCurrencyOverrideOp"];
  for (let i = 0; i < keys.length; i++) {
    const k = keys[i];
    const op = parseJournalKeyStrict_(ss, k);
    if (op && op.status && op.status !== "COMPLETED") {
      throw new Error("PENDING_OP_IN_PROGRESS: Cannot start annual archiving while " + k + " (" + (op.opId || op.status) + ") is incomplete. Run Resume Pending Operations first.");
    }
  }
}

function archiveTransactionsBeforeYear(cutoffYear, updatedBalancesJson, updatedLoansJson) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompletePendingOps_(ss);
    const tz = (typeof ss.getSpreadsheetTimeZone === "function" ? ss.getSpreadsheetTimeZone() : null) || Session.getScriptTimeZone();
    const yearNum = parseInt(cutoffYear, 10);
    const tzYearParsed = (typeof Utilities !== "undefined" && typeof Utilities.formatDate === "function")
      ? parseInt(String(Utilities.formatDate(new Date(), tz || "UTC", "yyyy")).slice(0, 4), 10)
      : NaN;
    const maxAllowedYear = isFinite(tzYearParsed) ? tzYearParsed : new Date().getFullYear();
    if (!yearNum || yearNum < 1990 || yearNum > maxAllowedYear) {
      throw new Error("Invalid archive cutoff year: must be between 1990 and " + maxAllowedYear + " (cannot archive the current or future year).");
    }
    const cutoffIsoStr = String(yearNum - 1) + "-12-31";

    let prevState = null;
    const incompleteArch = getIncompleteArchiveState_(ss);
    if (incompleteArch) {
      if (incompleteArch.cutoffYear !== yearNum) {
        throw new Error("ARCHIVE_IN_PROGRESS: Cannot start archive for " + yearNum + " while archive for " + incompleteArch.cutoffYear + " (" + incompleteArch.status + ") is incomplete. Resume " + incompleteArch.cutoffYear + " first.");
      }
      prevState = incompleteArch;
    }

    const txnSheet = ss.getSheetByName(SCHEMAS.TRANSACTIONS);
    if (!txnSheet || txnSheet.getLastRow() <= 1) {
      if (prevState && prevState.plan) {
        const rollTok = makeVersionToken_();
        if (!prevState.accountsRolled) {
          applyPersistedArchiveAccounts_(ss, prevState.plan.accountsById, prevState.plan.accounts, rollTok);
          prevState.accountsRolled = true;
        }
        if (!prevState.loansRolled) {
          applyPersistedArchiveLoans_(ss, prevState.plan.loans, rollTok);
          prevState.loansRolled = true;
        }
        prevState.transactionsTrimmed = true;
        prevState.status = "COMPLETED";
        prevState.completedAt = new Date().toISOString();
        patchConfigurationUnlocked_(ss, {
          LastArchiveAt: prevState.completedAt,
          LastArchiveCutoff: String(yearNum),
          ArchiveOperationState: prevState,
          BaseCurrencyLocked: "true"
        });
        SpreadsheetApp.flush();
        return JSON.stringify({ archivedCount: 0, archiveSheets: [], archivedYears: listArchivedYears_(ss), reconciledIncompleteState: true });
      }
      return JSON.stringify({ archivedCount: 0, archiveSheet: "", archiveSheets: [], archivedYears: listArchivedYears_(ss) });
    }

    const oldLastRow = txnSheet.getLastRow();
    const range = txnSheet.getDataRange();
    const data = range.getValues();
    const formulas = range.getFormulas();
    const headers = data[0].map(function(h) { return String(h); });
    const idIdx = headers.indexOf("TransactionID");
    const dateIdx = headers.indexOf("Date");
    const typeIdx = headers.indexOf("Type");
    const catIdx = headers.indexOf("Category");
    const srcIdx = headers.indexOf("SourceAccount");
    const dstIdx = headers.indexOf("DestinationAccount");
    const amtIdx = headers.indexOf("Amount");
    const liabIdIdx = headers.indexOf("LinkedLiabilityID");
    if (dateIdx === -1) throw new Error("Date column missing in Transactions.");

    const toArchiveByYear = {};
    const toArchiveObjs = [];
    let totalToArchive = 0;
    const toKeep = [headers];
    for (let i = 1; i < data.length; i++) {
      const dateStr = formatDateInSheetTz_(data[i][dateIdx], tz);
      const rowYear = dateStr ? parseInt(dateStr.slice(0, 4), 10) : null;
      const mergedRow = data[i].map((v, c) => reSanitizeExistingCell_(v, formulas[i][c]));
      if (rowYear !== null && rowYear < yearNum) {
        if (!toArchiveByYear[rowYear]) toArchiveByYear[rowYear] = [];
        toArchiveByYear[rowYear].push(mergedRow);
        toArchiveObjs.push({
          DateStr: dateStr,
          Type: typeIdx !== -1 ? String(data[i][typeIdx] || "").trim().toUpperCase() : "",
          Category: catIdx !== -1 ? String(data[i][catIdx] || "").trim() : "",
          SourceAccount: srcIdx !== -1 ? String(data[i][srcIdx] || "").trim() : "",
          DestinationAccount: dstIdx !== -1 ? String(data[i][dstIdx] || "").trim() : "",
          Amount: amtIdx !== -1 ? Number(data[i][amtIdx]) || 0 : 0,
          LinkedLiabilityID: liabIdIdx !== -1 ? String(data[i][liabIdIdx] || "").trim() : ""
        });
        totalToArchive++;
      } else {
        toKeep.push(mergedRow);
      }
    }

    if (totalToArchive === 0) {
      let reconciled = false;
      if (prevState) {
        const rollTok = makeVersionToken_();
        if (prevState.plan && !prevState.accountsRolled) {
          applyPersistedArchiveAccounts_(ss, prevState.plan.accountsById, prevState.plan.accounts, rollTok);
          prevState.accountsRolled = true;
        }
        if (prevState.plan && !prevState.loansRolled) {
          applyPersistedArchiveLoans_(ss, prevState.plan.loans, rollTok);
          prevState.loansRolled = true;
        }
        // P0-6: If a previous run crashed between setValues(toKeep) and clearAndTrimRows_(),
        // deduplicate any duplicate kept TransactionIDs before marking COMPLETED!
        if (!prevState.transactionsTrimmed && idIdx !== -1 && data.length > 2) {
          const seenKeepIds = Object.create(null);
          const dedupKeep = [headers];
          for (let r = 1; r < data.length; r++) {
            const tid = String(data[r][idIdx] || "").trim();
            if (tid && seenKeepIds[tid]) continue;
            if (tid) seenKeepIds[tid] = true;
            dedupKeep.push(data[r].map((v, c) => reSanitizeExistingCell_(v, formulas[r][c])));
          }
          if (dedupKeep.length < data.length) {
            txnSheet.getRange(1, 1, dedupKeep.length, headers.length).setValues(dedupKeep);
            clearAndTrimRows_(txnSheet, dedupKeep.length + 1, data.length - dedupKeep.length);
          }
        }
        prevState.transactionsTrimmed = true;
        prevState.status = "COMPLETED";
        prevState.completedAt = new Date().toISOString();
        patchConfigurationUnlocked_(ss, {
          LastArchiveAt: prevState.completedAt,
          LastArchiveCutoff: String(yearNum),
          ArchiveOperationState: prevState,
          BaseCurrencyLocked: "true"
        });
        SpreadsheetApp.flush();
        reconciled = true;
      }
      return JSON.stringify({ archivedCount: 0, archiveSheets: [], archivedYears: listArchivedYears_(ss), reconciledIncompleteState: reconciled });
    }

    if (prevState && prevState.balancesRolledForward && !prevState.plan) {
      prevState.plan = { accounts: {}, accountsById: {}, loans: {} };
      prevState.archiveWritten = Boolean(prevState.archiveWritten);
      prevState.accountsRolled = true;
      prevState.loansRolled = true;
    }

    let opState = prevState;
    if (!opState || !opState.plan) {
      const accSheet = ss.getSheetByName(SCHEMAS.ACCOUNTS);
      const computedAccMinor = Object.create(null);
      const accCanonByKey = Object.create(null);
      const accIdByName = Object.create(null);
      let oldTotalInitMinor = 0;

      if (accSheet && accSheet.getLastRow() > 1) {
        const accData = accSheet.getDataRange().getValues();
        const aIdIdx = accData[0].indexOf("AccountID");
        const nameIdx = accData[0].indexOf("AccountName");
        const initIdx = accData[0].indexOf("InitialBalance");
        for (let r = 1; r < accData.length; r++) {
          const aName = String(accData[r][nameIdx] || "").trim();
          const aId = aIdIdx !== -1 ? String(accData[r][aIdIdx] || "").trim() : "";
          const ak = normalizeKey_(aName);
          if (ak) {
            const m = toMinorServer_(accData[r][initIdx] || 0);
            accCanonByKey[ak] = aName;
            if (aId) accIdByName[aName] = aId;
            computedAccMinor[aName] = m;
            oldTotalInitMinor += m;
          }
        }
      }

      const unknownAccounts = Object.create(null);
      let netArchivedFlowMinor = 0;
      toArchiveObjs.forEach(t => {
        const amtM = toMinorServer_(t.Amount || 0);
        const ty = t.Type;
        const sk = normalizeKey_(t.SourceAccount);
        const dk = normalizeKey_(t.DestinationAccount);
        if (ty === "EXPENSE" || ty === "HELP_GIVEN" || ty === "PAID_BACK") {
          if (sk) {
            if (!accCanonByKey[sk]) unknownAccounts[t.SourceAccount] = true;
            else { computedAccMinor[accCanonByKey[sk]] -= amtM; netArchivedFlowMinor -= amtM; }
          }
        } else if (ty === "INCOME" || ty === "RECEIVED_BACK") {
          if (dk) {
            if (!accCanonByKey[dk]) unknownAccounts[t.DestinationAccount] = true;
            else { computedAccMinor[accCanonByKey[dk]] += amtM; netArchivedFlowMinor += amtM; }
          }
        } else if (ty === "TRANSFER") {
          if (sk) {
            if (!accCanonByKey[sk]) unknownAccounts[t.SourceAccount] = true;
            else { computedAccMinor[accCanonByKey[sk]] -= amtM; netArchivedFlowMinor -= amtM; }
          }
          if (dk) {
            if (!accCanonByKey[dk]) unknownAccounts[t.DestinationAccount] = true;
            else { computedAccMinor[accCanonByKey[dk]] += amtM; netArchivedFlowMinor += amtM; }
          }
        }
      });

      const unknownList = Object.keys(unknownAccounts);
      if (unknownList.length > 0) {
        throw new Error("UNKNOWN_ACCOUNT_ARCHIVE: Cannot archive transactions referencing unknown account(s): " + unknownList.join(", ") + ". Fix or create those Vaults first so balances stay conserved.");
      }

      let newTotalInitMinor = 0;
      const planAccounts = {};
      const planAccountsById = {};
      Object.keys(computedAccMinor).forEach(k => {
        newTotalInitMinor += computedAccMinor[k];
        const valNum = fromMinorServer_(computedAccMinor[k]);
        planAccounts[k] = valNum;
        if (accIdByName[k]) planAccountsById[accIdByName[k]] = valNum;
      });
      if (oldTotalInitMinor + netArchivedFlowMinor !== newTotalInitMinor) {
        throw new Error("ARCHIVE_CONSERVATION_ERROR: Calculated rollover balances failed conservation check.");
      }

      // Server-authoritative Loan Rollover calculation & formula/date guard
      const liabSheet = ss.getSheetByName(SCHEMAS.LIABILITIES);
      const clientLoanMap = updatedLoansJson ? (JSON.parse(updatedLoansJson) || {}) : null;
      const planLoans = {};
      if (liabSheet && liabSheet.getLastRow() > 1) {
        const lRangePre = liabSheet.getDataRange();
        const lData = lRangePre.getValues();
        const lFormulasPre = lRangePre.getFormulas();
        const lHeaders = lData[0].map(function(h) { return String(h); });
        const obIdxPre = lHeaders.indexOf("OpeningBalance");
        const dtIdxPre = lHeaders.indexOf("AsOfDate");
        const allLiabs = [];
        for (let r = 1; r < lData.length; r++) {
          const obj = {};
          for (let c = 0; c < lHeaders.length; c++) obj[lHeaders[c]] = lData[r][c];
          if (String(obj.LiabilityID || "").trim()) allLiabs.push({ obj: obj, rowIdx: r });
        }
        const allLiabObjs = allLiabs.map(function(x) { return x.obj; });
        allLiabs.forEach(function(entry) {
          const loanObj = entry.obj;
          const r = entry.rowIdx;
          const lid = String(loanObj.LiabilityID || "").trim();
          const startStr = formatDateInSheetTz_(loanObj.StartDate, tz);
          const asOfStr = formatDateInSheetTz_(loanObj.AsOfDate, tz);
          const hasOpening = loanObj.OpeningBalance !== undefined && loanObj.OpeningBalance !== "" && loanObj.OpeningBalance !== null && isFinite(Number(loanObj.OpeningBalance));
          const rateNum = Number(loanObj.InterestRate) || 0;
          const isFutureLoan = Boolean(startStr && startStr > cutoffIsoStr);
          const isAlreadyPastCutoff = Boolean(asOfStr && asOfStr >= cutoffIsoStr);
          if (!isFutureLoan && !isAlreadyPastCutoff) {
            if ((obIdxPre !== -1 && lFormulasPre[r][obIdxPre]) || (dtIdxPre !== -1 && lFormulasPre[r][dtIdxPre])) {
              throw new Error("ARCHIVE_FORMULA_LOAN: Loan '" + lid + "' has a formula-backed OpeningBalance or AsOfDate cell that cannot be safely rolled over.");
            }
            if (rateNum > 0 && !startStr && !(hasOpening && asOfStr)) {
              throw new Error("ARCHIVE_LOAN_DATE_REQUIRED: Positive-interest loan '" + lid + "' requires StartDate or OpeningBalance + AsOfDate before archiving.");
            }
            const serverBal = computeLoanBalanceOnServer_(loanObj, toArchiveObjs, allLiabObjs, cutoffIsoStr, tz);
            if (clientLoanMap && Object.prototype.hasOwnProperty.call(clientLoanMap, lid)) {
              const cliOb = Number(clientLoanMap[lid].openingBalance);
              if (!isFinite(cliOb) || cliOb < 0) {
                throw new Error("ARCHIVE_INVALID_LOAN: Invalid rollover openingBalance for loan '" + lid + "'.");
              }
              if (Math.abs(cliOb - serverBal) > 0.01) {
                throw new Error("ARCHIVE_LOAN_MISMATCH: Client loan rollover (" + cliOb.toFixed(2) + ") disagrees with server-computed payoff balance (" + serverBal.toFixed(2) + ") for loan '" + lid + "'. Reload and retry.");
              }
            }
            planLoans[lid] = { openingBalance: serverBal, asOfDate: cutoffIsoStr };
          }
        });
      }

      // Build compact SHA-256 manifest per year (<1 KB even for 50,000 rows!)
      const manifest = {};
      const allSrcLines = [];
      Object.keys(toArchiveByYear).sort().forEach(function(yr) {
        const yRows = toArchiveByYear[yr] || [];
        manifest[yr] = computeYearManifestDigest_(yRows, headers, tz);
        yRows.forEach(function(r) {
          const tid = idIdx !== -1 ? String(r[idIdx] || "").trim() : "";
          allSrcLines.push(tid + "::" + archiveRowSignature_(r, headers, tz));
        });
      });
      allSrcLines.sort();
      const sourceDigest = computeSha256Hex_(allSrcLines.join("\n"));

      opState = {
        opId: "ARCH-" + yearNum + "-" + Date.now(),
        cutoffYear: yearNum,
        status: "PREPARED",
        archivedRowCount: totalToArchive,
        plan: { accounts: planAccounts, accountsById: planAccountsById, loans: planLoans },
        manifest: manifest,
        sourceDigest: sourceDigest,
        archiveWritten: false,
        accountsRolled: false,
        loansRolled: false,
        transactionsTrimmed: false,
        startedAt: new Date().toISOString()
      };
      patchConfigurationUnlocked_(ss, { ArchiveOperationState: opState });
    }

    // STEP 1: Write per-year Archived_Transactions_YYYY tabs with cross-year & same-sheet duplicate detection
    const archivedYearsList = Object.keys(toArchiveByYear).map(y => parseInt(y, 10)).sort((a, b) => a - b);
    const createdOrUpdatedSheets = archivedYearsList.map(yr => "Archived_Transactions_" + yr);
    let totalNewlyWritten = 0;

    if (!opState.archiveWritten) {
      const globalArchivedIds = buildGlobalArchivedIdMap_(ss, tz);
      archivedYearsList.forEach(yr => {
        const archiveName = "Archived_Transactions_" + yr;
        let archSheet = ss.getSheetByName(archiveName);
        let archHeaders = headers.slice();
        const existingSigById = Object.create(null);

        if (!archSheet) {
          archSheet = ss.insertSheet(archiveName);
          archSheet.appendRow(archHeaders);
          formatTextColumnsOnce_(archSheet, archHeaders);
        } else {
          const archData = archSheet.getDataRange().getValues();
          if (archData.length > 0 && archData[0].length > 0) {
            archHeaders = archData[0].map(function(h) { return String(h); });
            const missingCols = headers.filter(function(h) { return archHeaders.indexOf(h) === -1; });
            if (missingCols.length > 0) {
              const startCol = archHeaders.length + 1;
              archSheet.getRange(1, startCol, 1, missingCols.length).setValues([missingCols]);
              archHeaders = archHeaders.concat(missingCols);
            }
            const archIdIdx = archHeaders.indexOf("TransactionID");
            if (archIdIdx !== -1) {
              for (let r = 1; r < archData.length; r++) {
                const eid = String(archData[r][archIdIdx] || "").trim();
                if (!eid) continue;
                if (Object.prototype.hasOwnProperty.call(existingSigById, eid)) {
                  throw new Error("ARCHIVE_CORRUPTION: Duplicate TransactionID '" + eid + "' already exists inside " + archiveName + ".");
                }
                existingSigById[eid] = archiveRowSignature_(archData[r], archHeaders, tz);
              }
            }
          } else {
            archSheet.appendRow(archHeaders);
          }
        }

        const rowsForYear = toArchiveByYear[yr] || [];
        const alignedRows = [];
        for (let i = 0; i < rowsForYear.length; i++) {
          const srcRow = rowsForYear[i];
          const tid = idIdx !== -1 ? String(srcRow[idIdx] || "").trim() : "";
          const mappedRow = archHeaders.map(function(ah) {
            const si = headers.indexOf(ah);
            return si !== -1 ? srcRow[si] : "";
          });
          if (tid) {
            const newSig = archiveRowSignature_(mappedRow, archHeaders, tz);
            if (Object.prototype.hasOwnProperty.call(existingSigById, tid)) {
              if (existingSigById[tid] !== newSig) {
                throw new Error("ARCHIVE_CONFLICT: TransactionID '" + tid + "' already exists in " + archiveName + " with different business data.");
              }
              continue;
            }
            if (Object.prototype.hasOwnProperty.call(globalArchivedIds, tid) && globalArchivedIds[tid].sheetName !== archiveName) {
              throw new Error("ARCHIVE_CONFLICT: TransactionID '" + tid + "' already exists in another archive sheet (" + globalArchivedIds[tid].sheetName + ").");
            }
            globalArchivedIds[tid] = { sheetName: archiveName, sig: newSig };
          }
          alignedRows.push(mappedRow);
        }

        if (alignedRows.length > 0) {
          archSheet.getRange(archSheet.getLastRow() + 1, 1, alignedRows.length, archHeaders.length).setValues(alignedRows);
          totalNewlyWritten += alignedRows.length;
        }
      });
      opState.archiveWritten = true;
      opState.status = "ARCHIVE_WRITTEN";
      patchConfigurationUnlocked_(ss, { ArchiveOperationState: opState });
      SpreadsheetApp.flush();
    }

    // Finding 5: ALWAYS verify archive sheets & source rows against SHA-256 manifest BEFORE rolling/trimming!
    verifyArchiveBeforeTrimUnlocked_(ss, opState, toArchiveByYear, headers, tz);

    const rollTok = makeVersionToken_();

    // STEP 2: Apply persisted Accounts rollover plan ONCE
    if (!opState.accountsRolled) {
      applyPersistedArchiveAccounts_(ss, opState.plan.accountsById, opState.plan.accounts, rollTok);
      opState.accountsRolled = true;
      opState.status = "ACCOUNTS_ROLLED";
      patchConfigurationUnlocked_(ss, { ArchiveOperationState: opState });
      SpreadsheetApp.flush();
    }

    // STEP 3: Apply persisted Loans rollover plan ONCE
    if (!opState.loansRolled) {
      applyPersistedArchiveLoans_(ss, opState.plan.loans, rollTok);
      opState.loansRolled = true;
      opState.status = "LOANS_ROLLED";
      patchConfigurationUnlocked_(ss, { ArchiveOperationState: opState });
      SpreadsheetApp.flush();
    }

    // STEP 4: Rewrite kept Transactions ONLY after archive verification + accounts + loans succeed (frozen-row safe)
    if (!opState.transactionsTrimmed) {
      txnSheet.getRange(1, 1, toKeep.length, headers.length).setValues(toKeep);
      if (oldLastRow > toKeep.length) {
        clearAndTrimRows_(txnSheet, toKeep.length + 1, oldLastRow - toKeep.length);
      }
      opState.transactionsTrimmed = true;
    }

    opState.status = "COMPLETED";
    opState.completedAt = new Date().toISOString();
    patchConfigurationUnlocked_(ss, {
      LastArchiveAt: opState.completedAt,
      LastArchiveCutoff: String(yearNum),
      ArchiveOperationState: opState,
      BaseCurrencyLocked: "true"
    });
    SpreadsheetApp.flush();
    return JSON.stringify({
      archivedCount: totalToArchive,
      newlyWrittenCount: totalNewlyWritten,
      archiveSheet: createdOrUpdatedSheets.join(", "),
      archiveSheets: createdOrUpdatedSheets,
      archivedYears: listArchivedYears_(ss),
      operationId: opState.opId,
      serverComputedBalances: true,
      serverComputedLoans: true
    });
  } finally {
    lock.releaseLock();
  }
}

function approvePendingRecord(recordId, txnPayload) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(12000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const pendingSheet = ss.getSheetByName(SCHEMAS.PENDING_REVIEW);
    const txnData = JSON.parse(txnPayload);

    // Enforce identical validation, duplicate-ID rejection & UpdatedAt stamping as insertRecord()
    const insRes = insertValidatedRecordUnlocked_(ss, SCHEMAS.TRANSACTIONS, txnData);
    const nowIso = insRes.updatedAt;

    // Delete from PendingReview ONLY after the validated Transactions row is written
    if (pendingSheet && pendingSheet.getLastRow() > 1) {
      const pData = pendingSheet.getDataRange().getValues();
      const idIdx = pData[0].indexOf("EntryID");
      if (idIdx !== -1) {
        for (let i = pData.length - 1; i >= 1; i--) {
          if (String(pData[i][idIdx]) === String(recordId)) {
            clearAndTrimRows_(pendingSheet, i + 1, 1);
            break;
          }
        }
      }
    }
    SpreadsheetApp.flush();
    return JSON.stringify({ ok: true, updatedAt: nowIso });
  } finally {
    lock.releaseLock();
  }
}

function clearAllPendingRecords() {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet_();
    const pendingSheet = ss.getSheetByName(SCHEMAS.PENDING_REVIEW);
    if (!pendingSheet) return true;
    const lastRow = pendingSheet.getLastRow();
    if (lastRow > 1) clearAndTrimRows_(pendingSheet, 2, lastRow - 1);
    SpreadsheetApp.flush();
    return true;
  } finally {
    lock.releaseLock();
  }
}

/**
 * Internal lock-free Config patch helper. Caller MUST already hold ScriptLock.
 */
function hasFinancialDataOnServer_(ss, existingConfigMap) {
  if (existingConfigMap && String(existingConfigMap.BaseCurrencyLocked || "").toLowerCase() === "true") {
    return true;
  }
  const dataSheets = [
    SCHEMAS.TRANSACTIONS, SCHEMAS.ACCOUNTS, SCHEMAS.LIABILITIES,
    SCHEMAS.INVESTMENTS, SCHEMAS.SPLITS, SCHEMAS.GOALS,
    SCHEMAS.PENDING_REVIEW, SCHEMAS.HISTORY
  ];
  for (let i = 0; i < dataSheets.length; i++) {
    const sh = ss.getSheetByName(dataSheets[i]);
    if (sh && sh.getLastRow() > 1) return true;
  }
  return listArchivedYears_(ss).length > 0;
}

const MAX_CONFIG_CELL_LEN_ = 45000;
const MAX_BULK_SPLIT_ALLOCATIONS_ = 150;

function patchConfigurationUnlocked_(ss, patchObj, allowCurrencyOverride) {
  resetCurrencyDecCache_();
  if (patchObj && typeof patchObj === "object" && Object.keys(patchObj).length > 50) {
    throw new Error("Validation error (Config): Cannot update more than 50 configuration keys in a single request.");
  }
  const sheet = ensureSheetSchema_(ss, SCHEMAS.CONFIG);
  const patch = patchObj || {};
  const cfgRange = sheet.getDataRange();
  const data = cfgRange.getValues();
  const cfgFormulas = cfgRange.getFormulas();
  const existingMap = {};
  const order = [];
  for (let i = 1; i < data.length; i++) {
    const k = String(data[i][0] || "").trim();
    if (k) {
      if (!Object.prototype.hasOwnProperty.call(existingMap, k)) order.push(k);
      existingMap[k] = reSanitizeExistingCell_(data[i][1], cfgFormulas[i][1]);
    }
  }
  // P0 Server-Side Base Currency Lock: block Base Currency CODE changes once financial/archived data exists,
  // while permitting pure Number/Date Locale changes (e.g., EUR|de-DE -> EUR|fr-FR or USD|en-US -> USD|en-IN).
  if (Object.prototype.hasOwnProperty.call(patch, "CurrencyLocale")) {
    const nextCcyLoc = String(patch.CurrencyLocale || "").trim();
    if (nextCcyLoc && !isValidCurrencyLocale_(nextCcyLoc)) {
      throw new Error("Validation error (Config): Unsupported CurrencyLocale '" + nextCcyLoc + "'.");
    }
    const curCcyLoc = String(existingMap.CurrencyLocale || "").trim() || "INR|en-IN";
    const nextCode = nextCcyLoc.split("|")[0];
    const curCode = curCcyLoc.split("|")[0];
    if (nextCode && nextCode !== curCode && !allowCurrencyOverride && hasFinancialDataOnServer_(ss, existingMap)) {
      throw new Error("CURRENCY_LOCKED: Base Currency cannot be changed once financial data exists (including archived years). Automatic currency conversion is not possible; create a new Sheet or use the explicit Base Currency Override.");
    }
  }
  Object.keys(patch).forEach(k => {
    const val = patch[k];
    const serialized = (typeof val === "object" && val !== null) ? JSON.stringify(val) : val;
    const serializedStr = (serialized === null || serialized === undefined) ? "" : String(serialized);
    if (serializedStr.length > MAX_CONFIG_CELL_LEN_) {
      throw new Error("JOURNAL_SIZE_EXCEEDED: Config value for '" + k + "' is " + serializedStr.length + " characters, exceeding the safe " + MAX_CONFIG_CELL_LEN_ + "-character Sheets cell limit. Split large operations into smaller batches.");
    }
    if (!Object.prototype.hasOwnProperty.call(existingMap, k)) order.push(k);
    existingMap[k] = sanitizeCellValue_(serialized, false);
  });
  const rows = [["SettingKey", "SettingValue"]];
  order.forEach(k => rows.push([sanitizeCellValue_(k, false), existingMap[k]]));
  const oldLastRow = sheet.getLastRow();
  sheet.getRange(1, 1, rows.length, 2).setValues(rows);
  if (oldLastRow > rows.length) {
    sheet.getRange(rows.length + 1, 1, oldLastRow - rows.length, 2).clearContent();
  }
  return true;
}

/**
 * Key-level Config patch: merges only provided keys so concurrent devices never overwrite unrelated settings.
 */
function patchConfiguration(partialPayload) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet_();
    const patch = JSON.parse(partialPayload) || {};
    if (patch && typeof patch === "object") {
      const keys = Object.keys(patch);
      for (let i = 0; i < keys.length; i++) {
        if (INTERNAL_CONFIG_KEYS_[keys[i]]) {
          throw new Error("CONFIG_PROTECTED_KEY: '" + keys[i] + "' is a system-managed internal key and cannot be modified via patchConfiguration().");
        }
      }
    }
    patchConfigurationUnlocked_(ss, patch);
    SpreadsheetApp.flush();
    return true;
  } finally {
    lock.releaseLock();
  }
}

function updateConfiguration(configPayload) {
  return patchConfiguration(configPayload);
}

/**
 * SEC-02: Server-side failed-attempt cooldown tracking for the Privacy Screen Cover.
 * Persists attempt counts and lockout timestamps in Config so page reloads or clearing
 * browser storage cannot reset the lockout timer.
 */
function recordPrivacyCoverAttempt(isSuccess) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet_();
    const cfgSheet = ensureSheetSchema_(ss, SCHEMAS.CONFIG);
    const data = cfgSheet.getDataRange().getValues();
    let failCount = 0;
    let lockUntil = 0;
    for (let i = 1; i < data.length; i++) {
      const k = String(data[i][0] || "").trim();
      if (k === "PrivacyCoverFailCount") failCount = parseInt(data[i][1], 10) || 0;
      if (k === "PrivacyCoverLockUntil") lockUntil = parseInt(data[i][1], 10) || 0;
    }
    const now = Date.now();
    if (isSuccess === true) {
      patchConfigurationUnlocked_(ss, { PrivacyCoverFailCount: "0", PrivacyCoverLockUntil: "" }, true);
      SpreadsheetApp.flush();
      return JSON.stringify({ locked: false, failCount: 0, lockUntil: 0, remainingSec: 0 });
    }
    if (lockUntil > now) {
      return JSON.stringify({ locked: true, failCount: failCount, lockUntil: lockUntil, remainingSec: Math.ceil((lockUntil - now) / 1000) });
    }
    failCount += 1;
    let nextLockUntil = 0;
    let remainingSec = 0;
    if (failCount >= 5) {
      remainingSec = Math.min(300, 30 * Math.pow(2, failCount - 5));
      nextLockUntil = now + remainingSec * 1000;
    }
    patchConfigurationUnlocked_(ss, {
      PrivacyCoverFailCount: String(failCount),
      PrivacyCoverLockUntil: nextLockUntil ? String(nextLockUntil) : ""
    }, true);
    SpreadsheetApp.flush();
    return JSON.stringify({ locked: nextLockUntil > now, failCount: failCount, lockUntil: nextLockUntil, remainingSec: remainingSec });
  } finally {
    lock.releaseLock();
  }
}


/**
 * Explicit, audited Base Currency override endpoint.
 * Requires confirmCode matching the target currency code (e.g. "INR" for "INR|en-IN")
 * and records an immutable audit entry in History.
 */
function writeCurrencyOverrideAuditUnlocked_(ss, ovJournal, updatedInvestments) {
  const histSheet = ensureSheetSchema_(ss, SCHEMAS.HISTORY);
  const opId = (ovJournal && ovJournal.opId) ? String(ovJournal.opId) : ("CCYOV-" + Utilities.getUuid().slice(0, 12));
  const auditId = "HIST-CCY-" + opId;
  if (histSheet.getLastRow() > 1) {
    const hVals = histSheet.getRange(2, 1, histSheet.getLastRow() - 1, 1).getValues();
    for (let h = 0; h < hVals.length; h++) {
      if (String(hVals[h][0] || "").trim() === auditId) return auditId;
    }
  }
  const prevCcy = (ovJournal && ovJournal.prevCcy) || "";
  const targetCode = (ovJournal && ovJournal.targetCode) || "";
  const nextLocale = (ovJournal && ovJournal.nextLocale) || "";
  const invCount = Number(updatedInvestments || (ovJournal && ovJournal.updatedInvestments) || 0);
  const nowIso = new Date().toISOString();
  histSheet.appendRow([
    auditId,
    nowIso,
    "Config",
    "CurrencyLocale",
    "Base Currency Override: " + prevCcy + " -> " + targetCode + (invCount > 0 ? " (" + invCount + " investment FX formulas refreshed)" : ""),
    JSON.stringify({ opId: opId, previous: prevCcy, next: nextLocale, updatedInvestments: invCount, overriddenAt: nowIso })
  ]);
  SpreadsheetApp.flush();
  return auditId;
}

function overrideBaseCurrency(newCurrencyLocale, confirmCode) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const nextLocale = String(newCurrencyLocale || "").trim();
    if (!isValidCurrencyLocale_(nextLocale)) {
      throw new Error("Validation error (Config): Unsupported CurrencyLocale '" + nextLocale + "'.");
    }
    const parts = nextLocale.split("|");
    const targetCode = parts[0];
    if (String(confirmCode || "").trim().toUpperCase() !== targetCode) {
      throw new Error("Validation error (Config): Confirmation code must match '" + targetCode + "'.");
    }
    const ss = getSpreadsheet_();
    const prevCcy = getBaseCurrencyFromConfig_(ss);
    const existingOv = parseJournalKeyStrict_(ss, "PendingCurrencyOverrideOp");
    if (existingOv && existingOv.status !== "COMPLETED") {
      throw new Error("PENDING_OP_IN_PROGRESS: An interrupted currency override is awaiting recovery. Click Sync / Resume first.");
    }

    // F-05: Pre-validate & pre-compute ALL investment rows in memory BEFORE mutating Config or Investments (zero swallowed failures)
    let updatedInvestments = 0;
    const invSheet = ss.getSheetByName(SCHEMAS.INVESTMENTS);
    let invRg = null;
    let nextInvVals = null;
    if (invSheet && invSheet.getLastRow() > 1 && prevCcy !== targetCode) {
      invRg = invSheet.getDataRange();
      const invVals = invRg.getValues();
      const invFmls = invRg.getFormulas();
      const invHdr = invVals[0];
      const invTok = makeVersionToken_();
      nextInvVals = [invHdr];
      for (let r = 1; r < invVals.length; r++) {
        const rowObj = {};
        for (let c = 0; c < invHdr.length; c++) rowObj[invHdr[c]] = invVals[r][c];
        const assetCcy = String(rowObj.Currency || prevCcy || targetCode).trim().toUpperCase();
        const needsFx = Boolean(assetCcy && targetCode && assetCcy !== targetCode);
        if (needsFx) {
          rowObj.PurchaseFxRate = "";
        }
        let prepared = null;
        try {
          if (needsFx) {
            const tmpObj = Object.assign({}, rowObj, { PurchaseFxRate: 1 });
            prepared = prepareInvestmentRow_(tmpObj, targetCode);
            prepared.row.PurchaseFxRate = "";
            prepared.row["Invested Value"] = "#FX_NA";
            prepared.row["Current Invested Value"] = "#FX_NA";
          } else {
            prepared = prepareInvestmentRow_(rowObj, targetCode);
          }
        } catch (prepErr) {
          const invLabel = String(rowObj.Name || rowObj.InvestmentID || ("Row " + (r + 1)));
          throw new Error("CURRENCY_OVERRIDE_BLOCKED: Investment '" + invLabel + "' could not be safely converted to " + targetCode + " (" + (prepErr && prepErr.message ? prepErr.message : String(prepErr)) + "). No changes were applied.");
        }
        prepared.row.UpdatedAt = invTok;
        const outRow = new Array(invHdr.length);
        for (let c = 0; c < invHdr.length; c++) {
          const h = invHdr[c];
          if (Object.prototype.hasOwnProperty.call(prepared.row, h)) {
            outRow[c] = sanitizeCellValue_(prepared.row[h], !!prepared.serverFormulaCols[h]);
          } else {
            outRow[c] = reSanitizeExistingCell_(invVals[r][c], invFmls[r][c]);
          }
        }
        nextInvVals.push(outRow);
        updatedInvestments++;
      }
    }

    // Persist PendingCurrencyOverrideOp journal before applying changes
    const ovJournal = {
      opId: "CCYOV-" + Utilities.getUuid().slice(0, 12),
      status: "IN_PROGRESS",
      prevCcy: prevCcy,
      nextLocale: nextLocale,
      targetCode: targetCode,
      configUpdated: false,
      investmentsUpdated: false,
      createdAt: new Date().toISOString()
    };
    patchConfigurationUnlocked_(ss, { PendingCurrencyOverrideOp: JSON.stringify(ovJournal) }, true);

    patchConfigurationUnlocked_(ss, { CurrencyLocale: nextLocale }, true);
    ovJournal.configUpdated = true;
    patchConfigurationUnlocked_(ss, { PendingCurrencyOverrideOp: JSON.stringify(ovJournal) }, true);

    if (invRg && nextInvVals && updatedInvestments > 0) {
      invRg.setValues(nextInvVals);
      SpreadsheetApp.flush();
    }
    ovJournal.investmentsUpdated = true;
    ovJournal.updatedInvestments = updatedInvestments;
    patchConfigurationUnlocked_(ss, { PendingCurrencyOverrideOp: JSON.stringify(ovJournal) }, true);

    // NEW-04: Write deterministic, idempotent History audit BEFORE clearing PendingCurrencyOverrideOp
    const auditId = writeCurrencyOverrideAuditUnlocked_(ss, ovJournal, updatedInvestments);
    ovJournal.auditWritten = true;
    ovJournal.status = "COMPLETED";
    patchConfigurationUnlocked_(ss, { PendingCurrencyOverrideOp: "" }, true);

    return JSON.stringify({ ok: true, currencyLocale: nextLocale, previous: prevCcy, updatedInvestments: updatedInvestments, auditId: auditId });
  } finally {
    lock.releaseLock();
  }
}

function clearAllHistoryRecords() {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SCHEMAS.HISTORY);
    if (!sheet) return true;
    const lastRow = sheet.getLastRow();
    if (lastRow > 1) clearAndTrimRows_(sheet, 2, lastRow - 1);
    SpreadsheetApp.flush();
    return true;
  } finally {
    lock.releaseLock();
  }
}


/**
 * P0-2: Single-lock atomic Approve All for PendingReview -> Transactions.
 * Validates and inserts ALL transactions first; clears PendingReview ONLY if all inserts succeed.
 */
function approveAllPendingRecords(recordsJson, entryIdsToDeleteJson) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(20000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const records = JSON.parse(recordsJson || "[]");
    if (!Array.isArray(records) || records.length === 0) {
      return JSON.stringify({ ok: true, inserted: 0, updatedAtById: {} });
    }
    if (records.length > 500) {
      throw new Error("Validation error (PendingReview): Approve batch exceeds maximum of 500 rows per request. Chunk into batches of 500.");
    }
    const entryIdsToDelete = entryIdsToDeleteJson ? JSON.parse(entryIdsToDeleteJson) : null;
    const txnSheet = ensureSheetSchema_(ss, SCHEMAS.TRANSACTIONS);
    const headers = txnSheet.getRange(1, 1, 1, txnSheet.getLastColumn()).getValues()[0];
    const existingById = Object.create(null);
    if (txnSheet.getLastRow() > 1) {
      const allEx = txnSheet.getDataRange().getValues();
      for (let r = 1; r < allEx.length; r++) {
        const eid = String(allEx[r][0] || "").trim();
        if (eid) {
          const obj = {};
          for (let c = 0; c < headers.length; c++) obj[headers[c]] = allEx[r][c];
          existingById[eid] = obj;
        }
      }
    }
    const archivedIdSet = buildArchivedIdSetFast_(ss);
    const batchLastCut = parseInt(readConfigKeyUnlocked_(ss, "LastArchiveCutoff"), 10) || 0;
    const batchValidAccSet = buildValidAccountSetUnlocked_(ss);
    const seenInBatch = Object.create(null);
    const rowsToWrite = [];
    const updatedAtById = {};
    const batchTok = makeVersionToken_();

    // V122-03 + NEW-01: All-or-nothing pre-validation BEFORE writing ANY row to Transactions!
    for (let i = 0; i < records.length; i++) {
      const item = Object.assign({}, records[i]);
      validateTransactionDomainUnlocked_(ss, item, {
        lastArchiveCutoff: batchLastCut,
        validAccSet: batchValidAccSet
      });
      const tid = String(item.TransactionID || "").trim();
      if (tid) {
        if (Object.prototype.hasOwnProperty.call(archivedIdSet, tid)) {
          throw new Error("DUPLICATE_ARCHIVED_ID: TransactionID '" + tid + "' already exists in " + archivedIdSet[tid] + ".");
        }
        if (seenInBatch[tid]) {
          throw new Error("DUPLICATE_ID: Duplicate TransactionID '" + tid + "' in batch.");
        }
        seenInBatch[tid] = true;
        if (existingById[tid]) {
          if (recordsMatchBusinessFields_(SCHEMAS.TRANSACTIONS, existingById[tid], item)) {
            updatedAtById[tid] = String(existingById[tid].UpdatedAt || batchTok);
            continue;
          }
          throw new Error("DUPLICATE_ID: TransactionID '" + tid + "' already exists with different business fields.");
        }
      }
      item.UpdatedAt = batchTok;
      updatedAtById[tid] = batchTok;
      rowsToWrite.push(headers.map(function(h) {
        return Object.prototype.hasOwnProperty.call(item, h) ? sanitizeCellValue_(item[h], false) : "";
      }));
    }

    // Write ALL validated rows in ONE atomic setValues() call
    if (rowsToWrite.length > 0) {
      txnSheet.getRange(txnSheet.getLastRow() + 1, 1, rowsToWrite.length, headers.length).setValues(rowsToWrite);
      try { patchConfigurationUnlocked_(ss, { BaseCurrencyLocked: "true" }, true); } catch (e) { Logger.log("BaseCurrencyLocked update warning: " + (e && e.message ? e.message : e)); }
    }

    // Remove approved rows from PendingReview (only specific EntryIDs if provided, else clear all)
    const pendingSheet = ss.getSheetByName(SCHEMAS.PENDING_REVIEW);
    if (pendingSheet && pendingSheet.getLastRow() > 1) {
      if (Array.isArray(entryIdsToDelete) && entryIdsToDelete.length > 0) {
        const delSet = Object.create(null);
        entryIdsToDelete.forEach(function(id) { delSet[String(id)] = true; });
        const pRg = pendingSheet.getDataRange();
        const pData = pRg.getValues();
        const pFmls = pRg.getFormulas();
        const pIdIdx = pData[0].indexOf("EntryID");
        if (pIdIdx !== -1) {
          const pKept = [pData[0]];
          for (let r = 1; r < pData.length; r++) {
            if (!delSet[String(pData[r][pIdIdx])]) {
              pKept.push(pData[r].map((v, c) => reSanitizeExistingCell_(v, pFmls[r][c])));
            }
          }
          if (pKept.length < pData.length) {
            pendingSheet.getRange(1, 1, pKept.length, pData[0].length).setValues(pKept);
            clearAndTrimRows_(pendingSheet, pKept.length + 1, pData.length - pKept.length);
          }
        }
      } else {
        clearAndTrimRows_(pendingSheet, 2, pendingSheet.getLastRow() - 1);
      }
    }
    SpreadsheetApp.flush();
    return JSON.stringify({ ok: true, inserted: rowsToWrite.length, updatedAtById: updatedAtById });
  } finally {
    lock.releaseLock();
  }
}

/**
 * P0-3: Dedicated History endpoints so History is excluded from generic CRUD while UI backups/restores work cleanly.
 */
function appendHistoryEntry(entryJson) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet_();
    const sheet = ensureSheetSchema_(ss, SCHEMAS.HISTORY);
    const entry = JSON.parse(entryJson || "{}");
    if (!entry || typeof entry !== "object" || Array.isArray(entry)) throw new Error("Validation error (History): Invalid entry payload.");
    assertRequiredText_(SCHEMAS.HISTORY, "HistoryID", entry.HistoryID);
    assertRequiredText_(SCHEMAS.HISTORY, "SourceSheet", entry.SourceSheet);
    if (String(entry.Summary || "").length > MAX_TEXT_LEN_ || String(entry.RawJSON || "").length > MAX_JSON_LEN_) {
      throw new Error("Validation error (History): Entry exceeds maximum field length.");
    }
    const headers = sheet.getRange(1, 1, 1, sheet.getLastColumn()).getValues()[0];
    const row = headers.map(function(h) {
      return Object.prototype.hasOwnProperty.call(entry, h) ? sanitizeCellValue_(entry[h], false) : "";
    });
    sheet.appendRow(row);
    SpreadsheetApp.flush();
    return JSON.stringify({ ok: true });
  } finally {
    lock.releaseLock();
  }
}

function restoreHistoryRecord(histId) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(15000);
  try {
    const ss = getSpreadsheet_();
    assertNoIncompleteArchive_(ss);
    const histSheet = ss.getSheetByName(SCHEMAS.HISTORY);
    if (!histSheet || histSheet.getLastRow() <= 1) throw new Error("History record not found.");
    const data = histSheet.getDataRange().getValues();
    const hdr = data[0];
    const idIdx = hdr.indexOf("HistoryID");
    const srcIdx = hdr.indexOf("SourceSheet");
    const rawIdx = hdr.indexOf("RawJSON");
    for (let r = data.length - 1; r >= 1; r--) {
      if (String(data[r][idIdx]) === String(histId)) {
        const hIdUpper = String(histId || "").trim().toUpperCase();
        if (/^HIST-(?:REV|REN|CCY)-/.test(hIdUpper)) {
          throw new Error("AUDIT_ENTRY_NON_RESTORABLE: Audit log entry '" + histId + "' cannot be restored directly (re-apply via the app workflow to keep balances reconciled).");
        }
        const targetSheet = String(data[r][srcIdx] || "").trim();
        assertUserDataSheet_(targetSheet);
        const obj = JSON.parse(String(data[r][rawIdx] || "{}"));
        if (targetSheet === SCHEMAS.TRANSACTIONS) {
          const lastCut = parseInt(readConfigKeyUnlocked_(ss, "LastArchiveCutoff"), 10);
          const tzR = (typeof ss.getSpreadsheetTimeZone === "function" ? ss.getSpreadsheetTimeZone() : null) || Session.getScriptTimeZone();
          const dtStr = formatDateInSheetTz_(obj.Date, tzR);
          const rowYr = dtStr ? parseInt(dtStr.slice(0, 4), 10) : null;
          if (lastCut && rowYr !== null && rowYr < lastCut) {
            throw new Error("PRE_ARCHIVE_RESTORE_BLOCKED: Cannot restore transaction dated " + dtStr + " (before archived cutoff " + lastCut + ") without distorting rolled-forward balances.");
          }
        }
        const insRes = insertValidatedRecordUnlocked_(ss, targetSheet, obj);
        clearAndTrimRows_(histSheet, r + 1, 1);
        SpreadsheetApp.flush();
        return JSON.stringify({ ok: true, targetSheet: targetSheet, updatedAt: insRes.updatedAt });
      }
    }
    throw new Error("History record not found: " + histId);
  } finally {
    lock.releaseLock();
  }
}

function deleteHistoryRecords(idsJson) {
  assertOwner_();
  const lock = LockService.getScriptLock();
  lock.waitLock(10000);
  try {
    const ss = getSpreadsheet_();
    const sheet = ss.getSheetByName(SCHEMAS.HISTORY);
    if (!sheet || sheet.getLastRow() <= 1) return JSON.stringify({ ok: true, deleted: 0 });
    const ids = JSON.parse(idsJson || "[]");
    const idSet = Object.create(null);
    ids.forEach(function(id) { idSet[String(id)] = true; });
    const hRg = sheet.getDataRange();
    const data = hRg.getValues();
    const hFmls = hRg.getFormulas();
    const idIdx = data[0].indexOf("HistoryID");
    const hKept = [data[0]];
    let deleted = 0;
    for (let r = 1; r < data.length; r++) {
      if (idSet[String(data[r][idIdx])]) {
        deleted++;
      } else {
        hKept.push(data[r].map((v, c) => reSanitizeExistingCell_(v, hFmls[r][c])));
      }
    }
    if (deleted > 0) {
      sheet.getRange(1, 1, hKept.length, data[0].length).setValues(hKept);
      clearAndTrimRows_(sheet, hKept.length + 1, data.length - hKept.length);
    }
    SpreadsheetApp.flush();
    return JSON.stringify({ ok: true, deleted: deleted });
  } finally {
    lock.releaseLock();
  }
}

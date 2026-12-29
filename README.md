# OpenMoneybook — Free, Open-Source Personal Finance & Financial Freedom Engine

A zero-server, 100% private personal finance web application powered by **Google Sheets + Google Apps Script**. All of your financial data lives exclusively in **your own Google Drive**—no third-party servers, no subscriptions, no accounts with anyone else.

Works smoothly across **iOS, Android, macOS, Windows, and Linux** browsers.

> **Disclaimer:** OpenMoneybook is an educational personal tracking and modeling tool. It does not provide certified financial, investment, tax, or legal advice.

---

## Core Capabilities

- **Executive Dashboard:** Live Net Worth, Total Assets, Liquid Cash Vaults, True Liabilities (principal + accrued interest), Monthly Savings Rate, Emergency Runway (3–6 completed months, liquid vaults only), 50/30/20 Cash-Flow Allocation, and Safe Daily Spend.
- **Splits Engine (Splitwise / Tricount Pattern):**
  - 3 exact split methods (**Equal**, **Percentage %** with live currency preview, **Exact / Manual**) using integer minor-unit math with deterministic remainder allocation.
  - **3-View Switcher:** All Splits, By Friend (cumulative totals), and By Group (per-member Paid/Share/Net + simplified "Who Pays Whom").
  - Scoped PDF, Excel, and WhatsApp Text exports; clean directional settlements (`RECEIVED_BACK` / `PAID_BACK`) linked via `Transactions.LinkedSplitID`; 1-click Undo/Reopen with Vault reconciliation.
- **Transactions Ledger & Smart CSV Import:**
  - 7 entry types: `Expense`, `Income`, `Transfer`, `Split with Others`, `Help Given` (with optional Track in Splits receivable), `Paid Back`, and `Received Back`.
  - `HELP_GIVEN`, `PAID_BACK`, and `RECEIVED_BACK` update Vault balances accurately while staying strictly excluded from Income, Expense, Budgets, Savings Rate, and FIRE baselines.
  - 9 sequential sub-tabs including **Monthly All**, **Yearly All**, Category Budgets, and Recurring Bills.
  - CSV Import with downloadable template, `.csv` upload or paste, and color-coded preview (Green = New, Amber = Possible Duplicate, Red = Invalid with reason).
- **Financial Freedom (FIRE) & Dedicated `Goals` Sheet:**
  - Coast, Lean (75%), Standard (100%), and Fat (150%) FIRE modeling with an **Exclude 6-Month Emergency Cash** toggle and 15-year inflation-adjusted compounding chart.
  - Dedicated `Goals` sheet with Recycle Bin recovery and a **Goal-to-Surplus Reality Check** banner.
- **Vaults, Debts & Multi-Currency Investments:**
  - Vaults with `IsLiquid` emergency-runway flag, positive-balance Share %, duplicate blocking, and cascading renames.
  - Debts with unified monthly compounding, accrued unpaid interest included in payoff balance, archive-safe `LinkedLiabilityID` matching, and an accurate Avalanche vs. Snowball simulator (compared against a pure minimum-EMI baseline).
  - Multi-currency Investments with automatic `GOOGLEFINANCE("CURRENCY:...")` FX conversion, ticker validation, 52-Week Range bars, and Target Allocation Rebalancing.
- **Voice Multi-Entry, Local Statement Parser & Review Queue:**
  - Inline-editable Voice mini-cards and 100% browser-local PDF/CSV/TXT bank statement parsing (using `pdf.js` 3.11.174 with `isEvalSupported: false`) staged in `PendingReview`.
- **Global & Beginner-Friendly UX:**
  - **Simple vs. Pro Mode** toggle, **3-Number Money Snapshot**, **Locale Packs** (`Global`, `IN`, `US`, `EU`, `UK`), 35 display currencies, **Ghost Privacy Mode (`p`)**, 1-tap **Expense Unmask (`u`)**, **PBKDF2-Only Salted Privacy Screen** (instant `l` lock shortcut + custom 30s+ idle auto-lock timer), **Edge-Snapping `+` & Mic buttons**, and **F1 Context-Sensitive Help**.

---

## 3-Minute Zero-Config Setup

1. **Create Your Spreadsheet:**
   - Either make a copy of a pre-built Template Sheet, **or** open `Index.html` locally / in any browser, go to **Help & DB → Blank 9-Sheet Template (.XLSX)**, upload it to Google Drive, and click **File → Save as Google Sheets**.
2. **Attach the Script:**
   - Inside your Google Sheet, open **Extensions → Apps Script**.
   - Paste `Code.gs` into the default `Code.gs` file (**no edits needed**—`SPREADSHEET_ID = "MASKED-SHEET-ID"` automatically detects your bound spreadsheet).
   - Click **+ → HTML**, name it `Index`, and paste `Index.html`.
   - *(Optional)* Run `setupSheets` once from the Apps Script toolbar to verify all 9 sheets and headers.
3. **Deploy as Your Personal Web App:**
   - Click **Deploy → New deployment → Web app**.
   - Set **Execute as:** `Me` and **Who has access:** `Only myself` (primary access-control boundary). `appsscript.json` declares `spreadsheets.currentonly` + `userinfo.email` so `assertOwner_()` can verify the signed-in caller email; Google Workspace admins can optionally set `STRICT_REQUIRE_ACTIVE_EMAIL = true` in `Code.gs` to fail closed if `activeEmail` is unavailable.
   - Authorize when prompted. On Google's *"Google hasn't verified this app"* screen (normal for personal Apps Script projects), click **Advanced → Go to [Project Name] (unsafe) → Allow**. Because `Code.gs` uses `@OnlyCurrentDoc`, permissions are limited strictly to this spreadsheet.
   - Bookmark the deployed Web App URL on your phone ("Add to Home Screen") and desktop.

---

## 9-Sheet Database Schema (v2.21)

| Sheet | Key Columns |
| :--- | :--- |
| `Transactions` | `TransactionID`, `Date`, `Type`, `Category`, `SourceAccount`, `DestinationAccount`, `PaymentMode`, `Tags`, `Amount`, `Notes`, `LinkedSplitID`, `LinkedLiabilityID`, `UpdatedAt` |
| `Accounts` | `AccountID`, `AccountName`, `AccountType`, `InitialBalance`, `IsLiquid`, `UpdatedAt` |
| `Liabilities` | `LiabilityID`, `LiabilityName`, `PrincipalAmount`, `InterestRate`, `TenureMonths`, `LinkedCategory`, `StartDate`, `OpeningBalance`, `AsOfDate`, `UpdatedAt` |
| `Investments` | `InvestmentID`, `Name`, `Exchange`, `Stock Symbol`, `Category`, `Currency`, `PurchaseFxRate`, `Quantity`, `Avg Price`, `Invested Value`, `Last Close`, `Current Invested Value`, `Profit/Loss`, `52W Low`, `52W High`, `Daily Change`, `UpdatedAt` |
| `Splits` | `SplitID`, `LinkedTxnID`, `Date`, `GroupName`, `PaidBy`, `TotalAmount`, `SplitType`, `ParticipantsJSON`, `YourShare`, `Category`, `Status`, `Notes`, `SettlementsJSON`, `UpdatedAt` |
| `Goals` | `GoalID`, `Name`, `TargetAmount`, `CurrentAmount`, `TargetDate`, `Priority`, `UpdatedAt` |
| `PendingReview` | `EntryID`, `Date`, `Type`, `Category`, `SourceAccount`, `DestinationAccount`, `PaymentMode`, `Tags`, `Amount`, `Notes`, `Status`, `UpdatedAt` |
| `History` | `HistoryID`, `DeletedAt`, `SourceSheet`, `RecordID`, `Summary`, `RawJSON` |
| `Config` | `SettingKey`, `SettingValue` |

---

## F1 Context-Sensitive Help & Keyboard Shortcuts

Press **`F1`** on any screen to jump directly to that tab's detailed guide inside **Help & DB**.

- **Main Tabs:** `1` Dashboard, `2` Splits, `3` Ledger, `4` Freedom, `5` Review, `6` Vaults, `7` Debts, `8` Assets, `9` History, `0` Settings, `h` Help & DB
- **Ledger Sub-Tabs:** `Alt+1` Monthly Expense, `Alt+2` Yearly Expense, `Alt+3` Monthly Income, `Alt+4` Yearly Income, `Alt+5` Monthly All, `Alt+6` Yearly All, `Alt+7` Category Budgets, `Alt+8` Recurring & Bills, `Alt+9` All Transactions
- **Quick Entry & Controls:** `e` Expense, `i` Income, `t` Transfer, `w` Split with Others, `g` Help Given, `b` Paid Back, `c` Received Back, `v` Voice, `l` Instant Privacy Lock, `p` Ghost Privacy, `u` Expense Unmask, `d` Theme, `r`/`s` Sync, `/` Search, `Alt+P` Export PDF, `Alt+X` Export Excel, `Esc` Close

---

## Security & Privacy Summary

See [`SECURITY.md`](./SECURITY.md) and [`PRIVACY.md`](./PRIVACY.md) for full details. In short:
- All dynamic table actions use `data-*` event delegation and HTML escaping (no inline `onclick` injection).
- `Code.gs` enforces `@OnlyCurrentDoc`, sheet-name whitelisting, owner checks, server-side formula-injection escaping (`= + - @`), and strict ticker validation.
- The built-in PIN/Passphrase Lock uses salted PBKDF2 (310,000 iterations) and serves as a **client-side privacy screen** against shoulder-surfing—your real security boundary is deploying with *"Who has access: Only myself"*.

## License

Released under the [MIT License](./LICENSE).

## Calculation Notes & Transparency

- **Loan Interest Accrual:** Monthly compounding uses a standard `30.4375`-day average month (`365.25 / 12`) to estimate payoff balances between payments. Your bank's exact foreclosure quote may differ slightly depending on day-count convention (Actual/365 vs. 30/360) and foreclosure fees.
- **Emergency Runway:** Displays **Total Cash-Flow Runway** (Liquid Vaults ÷ Average Total Monthly Outflow including EMIs) as the primary metric alongside **Living-Only Runway** (Liquid Vaults ÷ Average Living Expenses excluding EMIs).
- **Multi-Currency Investments:** Foreign-currency holdings **require an explicit historical `PurchaseFxRate`** to lock historical cost basis (`Invested Value`), while current market valuation (`Last Close`, including foreign FDs) tracks live FX via `GOOGLEFINANCE`. Any holding returning `#N/A` or `#FX_NA` is excluded from portfolio totals rather than mixing currencies.

## How to Update (Keep Your Existing Web App URL & Data)

1. Open your Google Sheet and go to **Extensions → Apps Script**.
2. Replace the contents of both `Code.gs` and `Index.html` with the new release files and click **Save**.
3. Click **Deploy → Manage deployments** and click the pencil (**Edit**) icon on your existing Web App deployment.
4. Change **Version** to **New version** and click **Deploy** (your bookmark/URL stays the same).
5. Reload your app and run **Settings → Run Health Check** to verify everything.

## Running Automated Regression Tests (Zero Dependencies)

```bash
node tests/run_tests.js
```
Runs 264 automated financial, security, archive, concurrency, and timezone tests directly against `Code.gs` and `Index.html` with zero `npm install` required.

## Currency, Region & Timezone Notes

- **Base Currency Lock:** Automatic currency conversion is not possible once you start logging data. Choose your region and currency during initial setup; to switch to a different real currency later, create a new Google Sheet database with the correct currency and region.
- **Timezone Alignment:** Ensure your Google Sheet timezone (**File → Settings → Time zone**) matches your local timezone. Settings → **Run Health Check** will alert you if they differ.

## Release Notes & Modeling Assumptions (v1.37 — OpenMoneybook)
- **Single-Source Brand & Version (`APP_NAME` + `APP_VERSION`):** Edit `const APP_NAME = "OpenMoneybook";` and `const APP_VERSION = "1.37";` once at the top of `Code.gs` to update the app title, header, Privacy Screen Cover, Google Sheets custom menu (`onOpen()`), and PDF/Excel/CSV exports everywhere.
- **Security & Access Hardening (`SEC-01`–`SEC-06`):** Non-dismissable access warning when Google leaves `activeEmail` blank, Settings **Setup Doctor**, renamed **Privacy Screen Cover** with deferred dashboard rendering while locked and server-side failed-attempt cooldown (`recordPrivacyCoverAttempt`), **Shared Device Mode** (skips `localStorage` cache) + **Clear Local Cache**, refined export formula-injection sanitizer preserving plain signed numbers, and automated static `innerHTML` interpolation lint check.
- **Financial & Data Integrity (`MATH-01`–`MATH-03`, `INT-01`, `INT-04`):** Loan **Estimated** & **Overpaid** badges plus one-click **Re-anchor to Statement Balance** (`OpeningBalance` + `AsOfDate`); FIRE chart **Illustrative Projection** badge; deterministic SplitID-hash penny rotation in equal splits; 45,000-character `Config` cell size guard (`JOURNAL_SIZE_EXCEEDED`); 150-split batch cap in `recordBulkSplitSettlement`; explicit `Logger.log` on `BaseCurrencyLocked` warnings; uncertain-save timeout guidance; and prominent **Resume Pending Operation** banner.
- **Accessibility & Manifest (`WCAG 2.1.4`, `DOC-01`):** Settings toggle to disable single-key keyboard shortcuts while keeping `Escape`, `F1`, and `Alt+` active. `appsscript.json` sets `"timeZone": "Etc/UTC"` as a deterministic script-runtime baseline while all ledger dates and month boundaries anchor to your Google Sheet's own timezone (`ss.getSpreadsheetTimeZone()`).
- **Automated Verification:** **297** regression tests × 3 timezones (`UTC`, `America/Los_Angeles`, `Asia/Kolkata`) = **891** test runs + 4-viewport headless Chromium smoke suite (`1440×900`, `768×1024`, `390×844`, `320×568`).

### Previous Release (v1.34)

- **SRI Status of This Package:** All **6 external CDN libraries** (`Font Awesome 6.4.0`, `jsPDF 2.5.1`, `Chart.js 4.4.1`, `SheetJS 0.20.3`, `jspdf-autotable 3.8.2`, and `pdf.js 3.11.174`) ship with verified SRI `integrity` hashes in `Index.html`. Google Fonts CSS is excluded by design. You can re-verify hashes anytime with `./pin_sri.sh`.
- **Loan Modeling:** Outstanding loan balances are **estimated monthly-compounding balances** (30.4375-day fractional months) rather than bank-specific daily reducing-balance statements.
- **FIRE Modeling:** FIRE projections model a **constant nominal monthly contribution (SIP)** compounding at your configured CAGR, while inflation is applied to your future annual living expenses and FIRE target. (Inflation-indexed SIP step-up is planned for Phase 2.)

## Global Release Scope & Phase 2 Roadmap
- **Global Currencies & Locales:** Supports 35 major currencies with authoritative 0-, 2-, and 3-decimal precision (`JPY`/`KRW`/`VND`/`IDR`, `USD`/`EUR`/`GBP`/`INR`/etc., and `KWD`/`BHD`/`OMR`/`JOD`) and decoupled number/date formatting locales.
- **Language & Import Scope:** Currently **English-only (LTR)**. Bank PDF/text statement import is tuned primarily for India/US statement formats and is marked **Beta** for other regions (CSV import works globally).
- **Planned Phase 2 Roadmap:** XIRR/CAGR investment analytics, tax-lot/financial-year views, SIP step-up, regional tax-advantaged account rules (401(k)/IRA/ISA/PPF/NPS), floating-rate mortgage/escrow tracking, and 30k+ row pagination.

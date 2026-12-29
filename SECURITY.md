# Security Policy — OpenMoneybook (v1.37)

OpenMoneybook is a self-hosted, open-source personal finance web app running on your own Google Sheet and Google Apps Script project (`Code.gs` + `Index.html`). There is no central server, no telemetry, and no third-party database.

## 1. Deployment Access Boundary (Most Important)

When deploying `Code.gs` + `Index.html` as a Google Apps Script Web App:
- **Execute as:** `Me`
- **Who has access:** `Only myself`

Every callable backend function in `Code.gs` verifies the caller via `assertOwner_()` and acquires a non-reentrant `ScriptLock` on writes. On personal `@gmail.com` accounts, Google Apps Script does not expose `Session.getActiveUser().getEmail()` when a Web App is deployed to **Anyone**, so `assertOwner_()` cannot distinguish external callers in that misconfigured state. `appsscript.json` declares both `spreadsheets.currentonly` and `userinfo.email`, and Google Workspace deployments may enable `STRICT_REQUIRE_ACTIVE_EMAIL = true` in `Code.gs` to fail closed whenever `activeEmail` is empty.

**In-App Safety Net (v1.37):** If the backend detects an empty active-user email (`deploymentAccessWarning: true`), OpenMoneybook displays a prominent amber security banner (`#accessWarningBanner`) at the top of the app reminding you to switch **Who has access** back to **Only myself**.

## 2. Privacy Lock (PIN / Passphrase)

- Uses Web Crypto **PBKDF2-SHA256 at 310,000 iterations** with a random per-user 16-byte salt and constant-time digest comparison (`timingSafeEqualHex`).
- Enforces a **5-attempt exponential lockout cooldown** to slow local guessing.
- **Threat model:** This lock protects against casual shoulder-surfing or someone briefly picking up an unlocked browser tab. Anyone with direct access to your Google Drive / Google Sheet can view the underlying sheet or disable `AuthEnabled` in the `Config` tab (which is also the built-in recovery path if you forget your PIN).

## 3. Injection, Validation & Concurrency Defenses

- **Strict Server-Side Validation (`validateSheetRow_`):** Every create, update, and bulk import in `Code.gs` validates allowed `Type` enums, finite bounded amounts, ISO `YYYY-MM-DD` dates, ID formats, and field length caps.
- **Per-Record Optimistic Concurrency (`UpdatedAt`):** Core sheets include a server-stamped `UpdatedAt` timestamp; stale edits from another device are rejected with a clear reload prompt instead of silently overwriting newer data.

- **XSS Prevention:** All dynamic UI elements escape user text (`escapeHtml`, `safeAttr`) and use delegated `data-action` event listeners with zero dynamic inline JavaScript handlers.
- **Spreadsheet Formula Injection:** `sanitizeCellValue_()` prefixes leading `=`, `+`, `-`, `@`, `\t`, and `\r` characters with a single quote on write, and `reSanitizeExistingCell_()` re-sanitizes existing rows on write-back while preserving native Google Sheets `Date` objects intact.
- **ReDoS Guard:** User regex search expressions pass through `compileSafeRegex()` which caps pattern length and rejects nested quantifiers.
- **Scoped Access:** `Code.gs` declares `@OnlyCurrentDoc` so the script can only access the single Google Sheet it is bound to.

## 4. Client-Side Statement Parser (`pdf.js 3.11.174`)

- Bank statement PDFs and CSVs are parsed **100% locally in your browser**; raw files are never uploaded to any third-party server.
- OpenMoneybook intentionally uses classic UMD **`pdf.js 3.11.174`** because `pdf.js 4.x` ES modules fail to load cleanly inside Google Apps Script's `HtmlService` sandbox.
- **CVE-2024-4367 Mitigation:** `pdfjsLib.getDocument({ data: arrayBuffer, isEvalSupported: false })` explicitly disables `eval` / `Function` font execution, which is the official mitigation for CVE-2024-4367.
- **Apps Script Comment-Stripper Workaround:** The worker URL in `Index.html` constructs `//` via `String.fromCharCode(47, 47)` solely to avoid Google Apps Script's server-side `HtmlService` comment-stripper bug (Issue #156139610), which otherwise truncates `https://...` inside inline `<script>` blocks.

## 5. Supply Chain & Subresource Integrity (SRI)

`Index.html` loads 6 public CDN assets (Font Awesome, jsPDF, Chart.js, SheetJS, jspdf-autotable, pdf.js):
- **Pinned out of the box (6/6):** All 6 external CDN libraries (`Font Awesome 6.4.0`, `jsPDF 2.5.1`, `Chart.js 4.4.1`, `SheetJS 0.20.3`, `jspdf-autotable 3.8.2`, and `pdf.js 3.11.174`) ship with verified SHA-384/SHA-512 `integrity="..."` attributes and `crossorigin="anonymous"` directly in `Index.html` (re-verifiable anytime via `./pin_sri.sh`).

- **Why Google Fonts & `pdf.worker.min.js` do not carry SRI:** Google Fonts (`Inter`) serves user-agent-specific CSS that varies by browser (pinning one hash breaks other browsers), and the Web Worker specification does not support `integrity` attributes on `workerSrc`.

## 6. Reporting Security Issues

If you discover a vulnerability, please report it privately to the maintainer before opening a public issue so a fix can be prepared and verified first.

## v1.37 Security Enhancements
- **Privacy Screen Cover:** Visual screen-privacy cover defers rendering of sensitive dashboard views until unlocked and enforces exponential failed-attempt cooldowns server-side in `Config` (`recordPrivacyCoverAttempt`).
- **Shared Device Mode:** Disables `localStorage` caching and provides one-click **Clear Local Cache** in Settings.
- **Non-Dismissable Access Warning & Setup Doctor:** When deployed with blank `activeEmail`, the amber access warning stays visible and Settings **Setup Doctor** surfaces live deployment status.

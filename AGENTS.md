# OpenMoneybook — Engineering & Agent Rules (for Google Antigravity Web / CLI / IDE)

## Architecture Overview
- **Dual-Mode Hybrid App**:
  1. **Google Apps Script Mode**: `Code.gs` + `Index.html` deployed inside a user's Google Sheet (`google.script.run` native backend).
  2. **Installable PWA Mode (GitHub Pages)**: `Index.html` (published as `index.html`) + `manifest.json` + `sw.js` + `pwa-config.js` + `sheets-api.js` (browser-side Google Sheets API v4 + Drive API v3 polyfill implementing `window.google.script.run`).
- **Privacy Guarantee**: User financial data must ALWAYS remain in the user's own Google Sheet (or local browser storage in Local Mode). Never introduce a third-party backend database or analytics/telemetry tracker.

## Non-Negotiable Coding Invariants
1. **Single-Source Branding & Versioning**:
   - `APP_NAME`, `APP_SUBTITLE`, and `APP_VERSION` live at the top of `Code.gs` (with standalone defaults `DEFAULT_APP_NAME`, `DEFAULT_APP_SUBTITLE`, `DEFAULT_APP_VERSION` in `Index.html` and `APP_VERSION` in `pwa-config.js` / `sw.js`). Never hardcode version strings elsewhere.
   - Keep `SCHEMA_VERSION` (`"2.21"`) independent of `APP_VERSION`; only increment `SCHEMA_VERSION` when sheet column schemas break compatibility.
2. **Dual-Mode Compatibility**:
   - Any new RPC added to `Code.gs` MUST also be implemented in `sheets-api.js` so PWA users on Android/iOS have 100% feature parity with Apps Script users.
   - Never make unconditional relative network fetches inside `Index.html` when running inside Google Apps Script (`isGasEnv()`).
3. **Wording & UI Guardrails**:
   - Never use the standalone word `AI` (`\bAI\b`) or `UPI` anywhere in UI text, defaults, comments, or docs.
   - Never use `#` as a serial-number table header; always use `S.No`.
   - Never use native `window.alert()` or `window.prompt()` in `Index.html`.
   - Never append `[SplitID: ...]` tags to user-visible Notes.
   - Keep all 6 CDN `<script>`/`<link>` tags SRI-pinned (`integrity="sha384-..."`).
4. **Security & Data Integrity**:
   - Sanitize all cell values against spreadsheet formula injection (`=`, `+`, `-`, `@`, `\t`, `\r`) while preserving plain signed numbers.
   - Preserve optimistic concurrency checks via `UpdatedAt` on all mutations.

## Mandatory Verification Before Every Commit / PR
Run these commands in the terminal and confirm 0 failures:
```bash
node -e 'const fs=require("fs"); ["Code.gs","pwa-config.js","sheets-api.js","sw.js"].forEach(f=>{ new Function(fs.readFileSync(f,"utf8")); });'
bash -n pin_sri.sh
TZ=UTC node tests/run_tests.js
TZ=America/Los_Angeles node tests/run_tests.js
TZ=Asia/Kolkata node tests/run_tests.js
python3 tests/browser_smoke.py
```

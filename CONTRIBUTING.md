# Contributing to OpenMoneybook

Thank you for contributing to OpenMoneybook!

## Local Verification Gate (Required for All PRs)
1. Run syntax checks on `Code.gs` and inline scripts in `Index.html`.
2. Run the automated test suite across all three timezones:
   - `TZ=UTC node tests/run_tests.js`
   - `TZ=America/Los_Angeles node tests/run_tests.js`
   - `TZ=Asia/Kolkata node tests/run_tests.js`
3. Verify `bash -n pin_sri.sh` and `python3 tests/browser_smoke.py` (when Chromium + Selenium are available).
4. Never introduce `<script type="module">`, ES2020 `import(`, or unescaped `//` inside JS string literals (Google Apps Script `HtmlService` constraint).

# Privacy Policy & Data Disclosure

## 1. Zero-Server Personal Ownership
OpenMoneybook runs 100% inside your browser and your own Google Apps Script deployment.
- **No developer server:** Zero transactions, balances, loans, goals, or personal notes are ever sent to or stored by the project authors.
- **Full ownership:** Every record resides exclusively in your private Google Sheet inside your own Google Drive.

## 2. External Network Requests
When you open the web app, your browser makes requests only to:
1. **Your own Google Apps Script Web App & Google Sheet** (reading/writing your data under `@OnlyCurrentDoc`).
2. **Public CDNs** for static UI/export libraries (`Chart.js`, `jsPDF`, `jsPDF-AutoTable`, `SheetJS`, `PDF.js`, `Font Awesome`, and `Google Fonts`).
3. **Google Sheets `GOOGLEFINANCE()`** (executed by Google's servers inside your spreadsheet when you track stock/ETF tickers or foreign currencies).

## 3. Local Browser Storage
- When **Privacy Screen (PBKDF2 PIN Lock)** is disabled, the app caches the latest synced snapshot in `localStorage` for instant startup and stores UI preferences (sidebar pin, edge-snapped button positions).
- Enabling the Privacy Screen or clicking **Lock Now (`l`)** immediately clears the local cache.

## 4. Educational Disclaimer
OpenMoneybook is an educational personal tracking and modeling tool—not certified financial, investment, tax, or legal advice.

## 5. Voice Entry (`SpeechRecognition` API)
- Optional Voice Dictation uses your browser's built-in `SpeechRecognition` API. Depending on your browser and operating system (for example, Chrome or Safari), voice audio may be processed by the browser vendor's remote speech-to-text service rather than purely on-device. If you prefer strictly offline entry, type or paste into the transcript box instead of using the microphone.

## Shared Device Mode & Local Cache Control
- Enable **Shared Device Mode** in Settings to prevent storing synced Sheet state in browser `localStorage`, or click **Clear Local Cache** at any time to wipe cached data on the current device.

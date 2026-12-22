# Perspectiva — Personal Wealth & Periodic Snapshot Ledger

A zero-build, single-file (`index.html`), mobile-first dark-mode personal finance web application designed for long-term net worth tracking via periodic **Snapshots** (every ~4 months) rather than daily transaction logging.

- **Frontend:** Single self-contained [`index.html`](index.html) (Vanilla HTML + CSS + ES6 JavaScript + inline SVG charts & emblems — zero dependencies, zero build step).
- **Backend:** Zero-cost Google Sheets + Google Apps Script ([`gas/Code.gs`](gas/Code.gs)) with automated ECB Frankfurter FX rates and World Bank CPI inflation adjustments (zero API keys required).

---

## Quick Start

Simply open [`index.html`](index.html) directly in any browser, host it on GitHub Pages, or serve it with any static server:

```bash
python3 -m http.server 8000
```

The app starts in **Demo Mode** out of the box with realistic multi-currency (`PLN` / `EUR`) snapshots, goals, and pending forecasts stored locally in `localStorage`. Switch to your live Google Sheets backend anytime under **Settings → General & API**.

---

## Deploying the Google Apps Script Backend (`gas/Code.gs`)

### 1. Create the Google Sheet & Script
1. Create a new Google Sheet (e.g. `Perspectiva Ledger`).
2. Open **Extensions → Apps Script**.
3. Paste the full contents of [`gas/Code.gs`](gas/Code.gs) into `Code.gs` and save.

### 2. Initialize the 5-Tab Schema
1. Select **`initializeSheets`** in the Apps Script function dropdown and click **Run**.
2. Authorize the script when prompted.
3. Verify your spreadsheet has all 5 tabs and headers (`Config`, `Accounts`, `Snapshots`, `Goals`, `Pending`).

### 3. Schedule the Monthly Inflation Trigger
- **One-click:** Run **`setupMonthlyInflationTrigger`** once in the Apps Script editor (schedules `updateInflationFactor()` on the 1st of every month at 06:00).
- **Manual:** Go to **Triggers** (clock icon) → **+ Add Trigger** → Function: `updateInflationFactor`, Event source: `Time-driven`, Type: `Month timer`.

### 4. Deploy as a Web App
1. Click **Deploy → New deployment** → select type **Web app**.
2. Set **Execute as:** `Me` and **Who has access:** `Anyone`.
3. Click **Deploy** and copy the Web App URL (`https://script.google.com/macros/s/.../exec`).

### 5. Connect the Frontend
1. Open **Perspectiva** (`index.html`) and click the **Settings** (gear) icon.
2. Under **General & API**, uncheck **Demo Mode**.
3. Paste your Web App URL, click **Test Connection**, and click **Save Connection**.

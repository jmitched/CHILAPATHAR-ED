# CHILAPATHAR ED

A standalone Streamlit version of the tabbed dashboard. This folder is self-contained:
it does not need the Flask dashboard on port 8766.

## Files

- `streamlit_app.py` — Streamlit entry point
- `backend.py` — Drive/Sheet discovery and parsing (Flask removed)
- `index.html` — the existing dashboard UI, embedded with data injected
- `progress_shim.js` — shared fetch-progress bar injected into the embedded UI
- `apps_script/` — bound Google Apps Script that writes the high-units table to the `UPDATED DATA` tab
- `dashboard_snapshot.json.gz` — compressed prebuilt data snapshot (~1.7 MB); app loads from this instantly
- `requirements.txt` — Python dependencies
- `cache/` — created automatically on a live refresh; not committed to GitHub

A progress bar is injected into the embedded dashboard and stays visible. While
data loads or ↻ Refresh checks Google Drive it shows the stage, a live percentage
and estimated time remaining, then settles at `Dashboard ready · 100% · done`
instead of fading away.

On PC, the bar is pinned to the top of the embedded panel; the header and tabs
are pushed below it by their measured heights, so nothing overlaps. The panel
auto-fits the browser viewport. Streamlit sidebar, header and Manage App menus
stay hidden until Admin login.

After admin login (password `40007735`), the **Metric Sources & Formulas**
table lists the source folder/sheet and calculation for every metric in all
four tabs. Viewers without admin login cannot see it.

## Run locally

```bat
pip install -r requirements.txt
streamlit run streamlit_app.py
```

Open the URL Streamlit prints (normally `http://localhost:8501`).

To allow access from another device on the same network:

```bat
streamlit run streamlit_app.py --server.address 0.0.0.0
```

Then open `http://<this-computer-ip>:8501` from the other device.

## Run from anywhere / Android

Deploy this folder to Streamlit Cloud:

1. Push this folder as a GitHub repository.
2. In Streamlit Cloud, create a new app.
3. Set **Main file** to `streamlit_app.py`.
4. Deploy. Open the generated public URL on any device, including Android.

**Important:** upload `backend.py` together with `streamlit_app.py`. If an old
`backend.py` is left on the server, refresh shows a warning and falls back to
the slow full rebuild.

No port forwarding is needed. The app loads instantly from the bundled
`dashboard_snapshot.json.gz` — it does **not** contact Google Drive on startup.
Only the header **↻ Refresh** button (immediately to the right of Admin) checks
all public Google Drive sources and the Google Sheet. If nothing changed, it
returns in about 15 seconds; if files changed, only those files are parsed again
using a local parsed-result cache. It rewrites the snapshot and stops after 4
minutes, keeping the existing data if Google is unreachable.

## Behaviour

- Four tabs: Daily, Revenue, Billing, Outstanding.
- Billing → separate **PROBABLE HIGH UNITS BILLED — CHILAPATHAR** and **PROBABLE HIGH UNITS BILLED — JONAI** sections. The default rule is `UNIB ÷ Connected Load ≥ 300`, `Current Demand ≥ 3000`, `Bill Type = NOR` and `No. LOf Days ≤ 31`. After Admin login, the **⚙ High-units rule conditions** panel appears in the **Billing tab just above the PROBABLE HIGH UNITS BILLED — CHILAPATHAR section** and can change these thresholds and recalculate both tables; **Reset default** restores the standard rule. The Admin area at the bottom also has **⚙ High-units rule conditions → Edit in Billing →**, which jumps straight to the panel. The per-table `Rule: …` line is hidden from viewers and is shown only after Admin login. The editable candidate pool covers `UNIB ÷ Connected Load ≥ 100` and `Current Demand ≥ 1000`, so lower values need a fresh Drive read to add new rows. Each table lists Consumer No, Category, Connected Load, UNIB, Current Demand, Corrected Current Demand and Bill Type. Both follow the Year/Month filters and have their own search plus CSV export. Rows can be tagged **Rectified** or **Correct / No Change**, which highlights them light green. Once an action is chosen the row is locked; only Admin login can edit it again (Admin also gets an **Unlock** button). The corrected demand is editable and, for Rectified rows, is refreshed from the latest Google Drive workbook on each refresh.
- **05 Data** tab: enter the password `CHED` and press **PENDING SERVICE CONNECTION** (Enter also works). It shows the pending service connection records from the Drive folder `1k-Yz4H9wCTYrfv9aEu1epnn9G6cyDHIg` (CHILAPATHAR and JONAI), grouped status-wise with bordered tables and coloured headers. **Export XLS** (shown after unlocking) downloads two separate files, `pending_service_connection_CHILAPATHAR.xls` and `pending_service_connection_JONAI.xls`. Each has one worksheet per status plus an `ALL STATUS` sheet. Consumer No is stored as a number with no decimals. The password gate is UI-only; the Drive folder is read like the other sources, and the APK shows the data bundled in its snapshot.
- Outstanding → Consumer-wise no-payment details shows **Phone No** immediately after Consumer Name (from the source `Mobile No` column); search and CSV include it.
- Daily has independent ED and NLEC date checkbox dropdowns; latest date is selected by default.
- NLEC falls back to the latest date when no dates are checked.
- The **↩ Current Date** button resets both selectors to the latest available date.
- The header **📱 Mobile View / 🖥️ PC View** toggle switches layout. Mobile view stacks controls/KPI cards, uses single-column tables with horizontal scrolling, swipeable tabs and larger touch targets. It is selected automatically on narrow screens and remembered in the browser.
- Admin password `40007735` reveals sources, formulas, and the Sources & References table.
- Normal startup is fast: data comes from the bundled compressed snapshot, no network.
- The header **↻ Refresh** button sits immediately to the right of Admin. It checks all Drive/Sheet sources, including every daily CSV token, so same-day file replacements are downloaded. Unchanged data returns in about 15 seconds, and changed files reuse parsed-result caching. It updates the snapshot and has a 4-minute safety timeout. Data is cached in memory for 15 minutes.
- **Upload `dashboard_snapshot.json.gz` to GitHub along with the source files.** If you omit it, the app still works but the first load will be slow while it pulls from Google.
- The embedded payload is gzip-compressed before being base64-encoded into the component (about **2.6 MB** in the HTML instead of 24.8 MB of raw JSON). It is decompressed in the browser with `DecompressionStream`; use a current Chrome/Edge/Firefox/Safari.
- Only the active tab is rendered and long tables are paged at 250 rows with a **Show more** button; CSV export still contains all rows.
- **Missing High-units rule conditions panel?** It is Admin-only and sits in the **Billing** tab just above the **PROBABLE HIGH UNITS BILLED — CHILAPATHAR** section. Log in until the header shows **🔓 Admin**, open Billing, and scroll to the high-units area. The Admin area at the bottom links to it with **Edit in Billing →**. If it is still absent, you are on an older cached page or older APK: hard-refresh (Ctrl+F5 / clear site data) or install the latest APK. The Flask server now sends `Cache-Control: no-store` for the dashboard HTML so updates are picked up immediately.

The UI is embedded in a scrollable Streamlit component; use the sidebar slider to adjust its height.

## High-units Google Sheet sync

The high-units sections have a **↻ Refresh & Save** button. It rebuilds the
high-units table from the current dashboard data, writes the current
per-division table to the **CHILAPATHAR** and **JONAI** tabs, appends the full
table (with batch, date and time) to the **UPDATED DATA** tab of
<https://docs.google.com/spreadsheets/d/1psJSCY8pRN1XI3gzrgKYnYomYrqZ3qjPGjRRsdxruZc>,
then reads the newest batch back and renders exactly what the sheet returned.

Google Sheets cannot be written anonymously, so writes go through a small bound
Apps Script web app (no credentials are shipped in the dashboard or APK):

1. Open the spreadsheet → **Extensions → Apps Script**.
2. Replace `Code.gs` with `apps_script/Code.gs` (JavaScript only) and, if you
   use the manifest, put `apps_script/appsscript.json` in the separate
   `appsscript.json` file — never inside `Code.gs`.
3. Run `setup` once and approve the permissions. All three tabs must then show
   a header row (`CHILAPATHAR`, `JONAI`, `UPDATED DATA`).
4. **Deploy → New deployment → Web app**: *Execute as* **Me**, *Who has access*
   **Anyone**. Copy the `/exec` URL (not `/dev`).
5. If you changed the code after an earlier deployment: **Manage deployments →
   edit (pencil) → Version: New version → Deploy**. Saving the file alone does
   not update an existing `/exec` URL.
6. In the dashboard: **Admin login → Google Sheet sync**, paste the `/exec` URL
   and press **Save URL**, then **Test & Load**.
7. Open Billing → **↻ Refresh & Save**. The status must read
   `Updated · 1169 rows · <date/time>`; only then has the sheet been written.
   If it says `Saved on this device`, the URL is not set in that browser. If it
   says `read-back pending`, the POST did not reach the script (wrong URL,
   `/dev` URL, or access not set to **Anyone**).

Every press of **↻ Refresh & Save** appends a new timestamped batch; the
dashboard reads only the newest batch, so earlier batches stay in the tab as a
permanent history. Without a URL — or in the offline APK, which has no
`INTERNET` permission — the button saves the same snapshot in `localStorage`
on the device instead, and rows saved earlier are still displayed.

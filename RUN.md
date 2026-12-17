# Running M365 Lake (OUTLAWS)

Local-first Microsoft 365 warehouse — pulls your own M365 data into a local
SQLite + blob store via Playwright DOM scraping, browsable in a bundled viewer.
No Graph API, no OAuth app. Everything stays on this machine.

All commands run from the project root:
`C:\ZkStatTion\Scrapers\Outlook Scraper\V2`

Replace `acme` with your company/account label. You can keep several side by side
(each is isolated by its label).

---

## 1. One-time setup

```powershell
py -3.11 -m venv .venv
.\.venv\Scripts\Activate.ps1
pip install -e .
playwright install chromium
```

- Requires **Python 3.11+**.
- `pip install -e .` installs deps (aiohttp, playwright) and the `m365-lake`
  command. After this you can type `m365-lake ...` instead of `python -m m365_lake ...`.
- `playwright install chromium` downloads the browser the scrapers drive.

Re-activate the venv in each new terminal with `.\.venv\Scripts\Activate.ps1`.

---

## 2. Sign in (once per company, interactive)

Opens a real browser window — sign in to your Microsoft account, wait until the
page fully loads, then close the window. The session is saved and reused.

```powershell
python -m m365_lake login acme --personal
```

- `--personal` for a consumer account (@outlook / @hotmail / @live.com).
- `--work` (or omit) for a work/school (Entra) account.
- Tick **"Stay signed in"** so the session persists. Password sign-in is fine —
  if a passkey/Windows Hello screen appears, pick **"Sign-in options"** to skip it.

---

## 3. Scrape your data

```powershell
# Everything (all sources), full re-pull
python -m m365_lake scrape acme --full

# Incremental (only what's new since last time) — drop --full
python -m m365_lake scrape acme

# A single source
python -m m365_lake scrape acme --source copilot --full

# Cap how many items per source (quick test)
python -m m365_lake scrape acme --source outlook --max-items 20
```

**Sources** (`--source`): `outlook`, `onedrive`, `teams-chat`, `contacts`,
`calendar`, `lists`, `todo`, `copilot`, `sharepoint`, `teams-channels`,
`forms`, `bookings`, `planner`, or `all` (default).

Notes:
- Personal accounts auto-skip work-only sources (SharePoint, Teams channels,
  Forms, Bookings, Planner).
- **Teams chat** briefly opens a visible window (its PWA needs one) — leave it be.
- **To Do / Calendar / Lists / Copilot** run headless on the saved session.

---

## 4. Browse the data (viewer)

```powershell
python -m m365_lake viewer
```

Opens the OUTLAWS viewer at **http://127.0.0.1:8765/** — dashboard, per-source
tabs, folders, search (`/` to focus, `all sources` toggle), and a reading pane
(Copilot transcripts, To Do tasks, emails, attachments). `j`/`k` move between items.

---

## 5. Housekeeping

```powershell
# List configured companies + item counts
python -m m365_lake accounts

# Run the ingest server in the foreground (viewer + scrape talk to it)
python -m m365_lake serve

# Stop the background ingest server
python -m m365_lake stop

# Delete a company's scraped data (keeps the login)
python -m m365_lake reset acme --yes

# Install an OS scheduled task (cron expression required)
python -m m365_lake schedule acme --cron "0 7 * * *"
```

---

## Where things live

- **Database + blobs:** `C:\Users\<you>\.m365-lake\` (`lake.db`, `blobs\`, `logs\`)
- **Saved logins:** per-company session state under the same folder
- **Viewer files:** `viewer\` (served by the ingest server)

The ingest server starts automatically when you `scrape` or open the `viewer`;
it keeps running in the background so later commands reuse it.

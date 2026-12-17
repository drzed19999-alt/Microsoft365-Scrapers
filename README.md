# M365 Lake

A local-first tool for pulling your own Microsoft 365 data into a SQLite + blob
warehouse you can search and browse, with per-company isolation.

**Entirely Playwright/DOM-based.** No Azure app registration, no Graph API, no
OAuth scopes, no admin consent — the scrapers drive a headless browser signed in
with your own cookies. Everything binds to `127.0.0.1` and lives under
`~/.m365-lake/`.

| Source | Mechanism |
| --- | --- |
| Outlook mail + attachments | Playwright DOM against outlook.office.com/mail |
| OneDrive files | Playwright DOM against the OneDrive web UI |
| Teams 1:1 + group chats | Playwright DOM against teams.microsoft.com |
| Contacts | Playwright DOM against outlook.office.com/people |
| SharePoint document libraries | Playwright DOM |
| Teams channel messages | Playwright DOM |

Because the scrapers use your signed-in session, there is nothing for an admin
to approve or block and no scope prompt — the scrapers only ever see data your
own account can already see in a browser.

## Install

```powershell
python -m pip install -e .
python -m playwright install chromium
```

Python 3.11+.

## Add a company (one-time)

```powershell
m365-lake login acme
```

A Chromium window opens on <https://www.microsoft365.com/>. Sign in, then open
Outlook, OneDrive, Teams and SharePoint at least once each (so every surface's
cookies get captured). Close the window when you're done; the session state is
saved to `~/.m365-lake/profiles/acme/storage_state.json`.

## Pull data

```powershell
m365-lake scrape acme
```

This runs every scraper headlessly, pushing items to the local ingest server on
`http://127.0.0.1:8765`. File attachments are downloaded through the UI's
download button and deduplicated by SHA-256 under `~/.m365-lake/blobs/`.

To pull a single source only:

```powershell
m365-lake scrape acme --source outlook
m365-lake scrape acme --source onedrive
m365-lake scrape acme --source teams-chat
m365-lake scrape acme --source contacts
m365-lake scrape acme --source sharepoint
m365-lake scrape acme --source teams-channels
```

Debug a selector issue with `--show` (visible browser) and `--max-items 5` to
keep the loop short.

## Browse

```powershell
m365-lake viewer
```

Starts the ingest server if needed and opens the viewer. A dropdown picks the
company, tabs pick the source, folders live in the left pane, items in the
middle, the reading pane on the right.

## Add another company

```powershell
m365-lake login beta-llc
m365-lake scrape beta-llc
```

Everything about `acme` is untouched: separate storage state, separate rows in
SQLite (filtered by `account_id`), separate blob set inside the same deduped
store.

## Schedule

Daily background pulls at 03:00 local:

```powershell
m365-lake schedule acme --cron "0 3 * * *"
```

On Windows this installs a `schtasks` daily task named `M365Lake-acme`. On
macOS/Linux it edits `crontab -l`.

## When cookies expire

Microsoft rotates session cookies every 1–14 days under strict Conditional
Access. When the scraper gets redirected to a sign-in page it reports
`cookies_expired`; re-run `m365-lake login <company>` to refresh.

## Where things live

```
~/.m365-lake/
  lake.db                       # SQLite warehouse
  blobs/<sha[0:2]>/<sha>.bin    # downloaded attachments / files
  profiles/<account>/
    storage_state.json          # Playwright session cookies
    downloads/                  # scratch area for in-flight downloads
    profile.json                # display name
```

Delete `lake.db` to reset everything. Delete an individual blob and re-run
`m365-lake scrape` to re-download it (ingest is idempotent, keyed on
`seen_ids`).

## Non-goals

- No Graph API, no OAuth, no MSAL, no token cache.
- No cloud storage, no multi-user server, no auth beyond loopback binding.
- No real-time sync; scraping is batch, incremental via `seen_ids`.
- Read-only: nothing writes back to Microsoft.
- No attempt to defeat Microsoft's anti-automation beyond Playwright defaults —
  if a tenant blocks headless Chromium, try `--show` and keep the window on
  screen during scraping.

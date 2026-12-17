# Deploying M365 Lake to a Windows machine (RDP)

This tool is **local-first and self-contained**: pure Python + Playwright, data
in `~/.m365-lake`, and a loopback-only ingest server (`127.0.0.1:8765`). Nothing
listens on a public port, so no inbound firewall rules are needed. That makes it
easy to stand up the same way on any number of RDP boxes.

---

## Recommended approach

The repeatable pattern is: **get the code onto the machine → run `setup.ps1` →
sign in interactively once.** Pick one way to move the code.

### Option A — Git (best when you'll update across several machines)
One-time, on your dev machine (this folder is not yet a git repo):

```powershell
git init
git add .
git commit -m "M365 Lake"
git remote add origin <your-private-repo-url>
git push -u origin main
```

> Keep the repo **private** — it's your tooling. `.gitignore` already excludes
> the data lake, cookies, and the venv, so no secrets or scraped data are
> committed.

On each RDP box:
```powershell
git clone <your-private-repo-url> m365-lake
cd m365-lake
powershell -ExecutionPolicy Bypass -File .\setup.ps1
```
Updating later: `git pull; powershell -ExecutionPolicy Bypass -File .\setup.ps1`

### Option B — Copy a bundle (no git needed)
Zip the project **without** the heavy/throwaway dirs, copy it over (RDP
clipboard, drive redirection, or any cloud drive), unzip, then run `setup.ps1`.

```powershell
# on your machine, from the project root:
$ex = @(".venv","__pycache__",".git","*.egg-info")
Compress-Archive -Path (Get-ChildItem -Force -Exclude $ex) -DestinationPath m365-lake.zip -Force
```
On the RDP box: unzip, `cd` in, run `setup.ps1` as above.

---

## Per-machine checklist (every new RDP)

1. **Install Python 3.11+** if missing — `setup.ps1` tells you the exact winget
   command and stops; re-run it after installing.
2. **Run `setup.ps1`** — creates `.venv`, installs the package, downloads
   Chromium. Idempotent (safe to re-run).
3. **Sign in** — `m365-lake login acme --personal`. A Chromium window opens; you
   type the credentials yourself. This writes that machine's own
   `storage_state.json` cookies. **Do this per machine** (see cookies note).
4. **Scrape** — `m365-lake scrape acme --full` (first run), then plain
   `m365-lake scrape acme` for incremental pulls.
5. **View** — `m365-lake viewer` (opens the local viewer on `127.0.0.1:8765`).

---

## Things that bite on RDP (read these)

- **Cookies are per-machine. Sign in on each box.** `storage_state.json` is tied
  to the browser profile and your account's device/session checks. Copying it
  between machines *can* work but is fragile — a new IP (each RDP) can trip a
  re-auth or conditional-access prompt. Cleanest is a fresh interactive
  `login` per machine. (Cookies also expire; re-run `login` when a scrape
  reports `cookies_expired`.)

- **Login and Teams need an interactive desktop.** `login` opens a *visible*
  browser, and the Teams chat scraper auto-opens a visible browser too
  (`teams.live.com` won't boot headless). Those steps only work while you're
  actually connected over RDP with the desktop unlocked. Every other source
  runs headless and is fine unattended.

- **Disconnecting RDP locks the session** — headed browser windows stop
  rendering, so a *scheduled* run that includes Teams (or a token refresh that
  needs a visible browser) will fail while you're disconnected. For unattended,
  always-on scraping, either exclude Teams (`--source` the headless ones) or
  keep a console session alive (e.g. log off cleanly vs. disconnect, or use
  `tscon` to redirect the session to the console).

- **One data lake per machine.** The store is SQLite + a blob folder. Don't put
  `~/.m365-lake` on a network share or sync it live across machines — SQLite
  corrupts under concurrent/remote access. If you want to consolidate later,
  copy the DBs offline and merge, or scrape each account under a distinct
  `account_id`. To relocate the lake on one box (e.g. onto a data drive), set
  `M365_LAKE_HOME` before running any command:
  ```powershell
  $env:M365_LAKE_HOME = "D:\m365-lake"
  ```

- **Multiple accounts / companies** are already isolated by `account_id`. On a
  shared RDP you can keep several side by side:
  `m365-lake login contoso --personal`, `m365-lake scrape contoso`, etc.

- **Scheduling** — `m365-lake schedule acme --cron ...` sets up a recurring
  scrape. Good on an always-on box, but keep login cookies fresh and remember
  the Teams/visible-browser caveat above for unattended runs.

---

## Security notes

- Don't commit `~/.m365-lake` or any `storage_state.json` — `.gitignore` guards
  this, but double-check before pushing.
- The RDP Administrator password should be rotated if it has ever been shared in
  plaintext (chat, tickets, screenshots).
- The ingest server and viewer bind to `127.0.0.1` only — they're reachable from
  that machine's desktop, not the network. To view from elsewhere, RDP in and
  open the browser there; don't expose the port.

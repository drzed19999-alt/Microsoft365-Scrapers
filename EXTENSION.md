# M365 Lake - Session Bridge (Edge extension)

Hands the Microsoft 365 session **already signed in to your Edge** over to the
scraper, so `m365-lake` never needs its own login.

This exists because Edge 136+ disabled remote debugging on the default profile
(both `--remote-debugging-port` and `--remote-debugging-pipe`), which makes it
impossible for Playwright to attach to or drive your real, signed-in profile.
An extension runs *inside* that profile, so it reaches the session directly.

Nothing leaves your machine: the cookies are posted to `127.0.0.1:8765`, which
only listens on loopback.

---

## Install (one time, per machine)

1. **Start the local server** (any of these will do it):
   ```powershell
   m365-lake serve
   ```

2. Open **`edge://extensions`**.

3. Turn on **Developer mode** (toggle, bottom-left).

4. Click **Load unpacked**, and select the `extension` folder inside this project:
   ```
   %USERPROFILE%\Microsoft365-Scrapers\extension
   ```

5. Pin it to the toolbar so it's one click (optional).

> On a managed device, extension installs can be blocked by Edge policy
> (`ExtensionInstallBlocklist` / `BlockExternalExtensions`). If "Load unpacked"
> is missing or the extension is disabled, that's the cause.

---

## Use it

1. Sign in to Outlook / office.com in Edge **as you normally would**.
2. Click the extension icon.
3. Enter the **company / account id** (e.g. `biodesix`), pick **Work** or **Personal**.
4. Click **Send session to M365 Lake**.

You should see something like:

```
Sent 48 cookies across 6 hosts.
Now run:  m365-lake scrape biodesix --work
```

5. Scrape as usual - no login step:
   ```powershell
   m365-lake scrape biodesix --work
   ```

Re-send whenever a scrape reports expired cookies. That's the only maintenance.

---

## How it works

| Step | What happens |
|---|---|
| Collect | `chrome.cookies.getAll()` over the Microsoft host families (`office.com`, `microsoftonline.com`, `sharepoint.com`, `cloud.microsoft`, ...). Subdomains are included, so `outlook.office.com`, `<tenant>.sharepoint.com` and `outlook.cloud.microsoft` are all covered. |
| Convert | The server maps Chrome's cookie records to Playwright's `storage_state` format - `sameSite` normalised, session cookies given `expires: -1`, and `SameSite=None` without `Secure` downgraded to `Lax` (browsers and Playwright both reject that combination). |
| Store | Written atomically to `~/.m365-lake/profiles/<account>/storage_state.json` - the same file `m365-lake login` would have produced. |
| Scrape | Unchanged. The scrapers load that storage_state and run headless as always. |

Endpoint: `POST http://127.0.0.1:8765/session/import`
with `{account_id, account_type, cookies[]}`.

---

## Troubleshooting

**"Could not reach the scraper at 127.0.0.1:8765"**
The server isn't running. Start it with `m365-lake serve`.

**"No Microsoft cookies found"**
You're not signed in to Microsoft 365 in *this* Edge profile. Open
`https://outlook.office.com/mail/`, sign in, then try again.

**Scrape still says cookies expired**
Microsoft rotated the session. Click the extension again to re-send.

**Multiple accounts / machines**
One account id per profile. If you run several RDPs each with their own
Microsoft account, install the extension on each and use that box's own
account id - sessions are stored per account and never mix.

"use strict";

// Every host family that mints auth cookies for the surfaces we scrape.
// chrome.cookies.getAll({domain}) also matches subdomains, so these cover
// outlook.office.com, <tenant>.sharepoint.com, outlook.cloud.microsoft, etc.
const DOMAINS = [
  // --- Microsoft 365 ---
  "microsoft.com",
  "microsoftonline.com",
  "office.com",
  "office365.com",
  "live.com",
  "sharepoint.com",
  "onedrive.com",
  "cloud.microsoft",
  "microsoft365.com",
  "onenote.com",
  "msauth.net",
  "msftauth.net",
  // --- Salesforce (reached via SSO from the M365 app launcher) ---
  // The Lightning app runs on *.lightning.force.com and the org on
  // *.my.salesforce.com; both roll up under these two suffixes, and the
  // session (sid) cookie lives on them. content.force.com serves files.
  "salesforce.com",
  "force.com",
];

const SERVER = "http://127.0.0.1:8765";

const $account = document.getElementById("account");
const $send = document.getElementById("send");
const $status = document.getElementById("status");

function say(msg, cls) {
  $status.textContent = msg;
  $status.className = cls || "muted";
}

function accountType() {
  const el = document.querySelector('input[name="atype"]:checked');
  return el ? el.value : "work";
}

// Remember the last account id + type so repeat sends are one click.
chrome.storage.local.get(["account_id", "account_type"]).then((s) => {
  if (s.account_id) $account.value = s.account_id;
  if (s.account_type) {
    const el = document.querySelector(`input[name="atype"][value="${s.account_type}"]`);
    if (el) el.checked = true;
  }
});

async function collectCookies() {
  const seen = new Map();
  for (const domain of DOMAINS) {
    let list;
    try {
      list = await chrome.cookies.getAll({ domain });
    } catch (e) {
      continue; // a domain we have no permission for, or none stored
    }
    for (const c of list) {
      // domain+path+name is a cookie's real identity; dedupe across overlapping queries
      seen.set(`${c.domain}|${c.path}|${c.name}`, c);
    }
  }
  return [...seen.values()];
}

$send.addEventListener("click", async () => {
  const accountId = $account.value.trim();
  if (!accountId) {
    say("Enter the company / account id first.", "err");
    $account.focus();
    return;
  }

  $send.disabled = true;
  say("Collecting cookies...", "muted");

  let cookies;
  try {
    cookies = await collectCookies();
  } catch (e) {
    say(`Could not read cookies: ${e.message}`, "err");
    $send.disabled = false;
    return;
  }

  if (!cookies.length) {
    say(
      "No Microsoft cookies found.\nSign in to Outlook or office.com in this browser, then try again.",
      "err"
    );
    $send.disabled = false;
    return;
  }

  say(`Sending ${cookies.length} cookies...`, "muted");

  try {
    const res = await fetch(`${SERVER}/session/import`, {
      method: "POST",
      headers: { "Content-Type": "application/json" },
      body: JSON.stringify({
        account_id: accountId,
        account_type: accountType(),
        cookies,
      }),
    });

    const data = await res.json().catch(() => ({}));

    if (!res.ok) {
      say(`Server rejected it: ${data.error || res.status}`, "err");
      $send.disabled = false;
      return;
    }

    await chrome.storage.local.set({
      account_id: accountId,
      account_type: accountType(),
    });

    const hosts = (data.hosts || []).length;
    say(
      `Sent ${data.cookies} cookies across ${hosts} hosts.\n` +
        `Now run:  m365-lake scrape ${accountId} --${accountType()}`,
      "ok"
    );
  } catch (e) {
    // Nothing listening on 8765 is by far the most common cause.
    say(
      `Could not reach the scraper at ${SERVER}.\n` +
        `Start it first:  m365-lake serve\n\n(${e.message})`,
      "err"
    );
  } finally {
    $send.disabled = false;
  }
});

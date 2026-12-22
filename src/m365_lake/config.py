"""Paths and constants. One root, one layout, per-account partitioning.

Playwright-only: no Graph client, no MSAL, no OAuth scopes. Each company signs
in once through the Playwright browser and the session state is reused on
subsequent scrapes.
"""
from __future__ import annotations

import json
import os
import re
from dataclasses import dataclass
from pathlib import Path
from urllib.parse import unquote

INGEST_HOST = "127.0.0.1"
INGEST_PORT = 8765
INGEST_URL = f"http://{INGEST_HOST}:{INGEST_PORT}"

# Force every Playwright browser context to this locale so Microsoft serves its
# UI in English regardless of the machine's system language (e.g. a French RDP).
# This keeps menus/buttons in English, which also keeps the scrapers' selectors
# predictable. Sets navigator.language + the Accept-Language header.
BROWSER_LOCALE = "en-US"

# Which browser Playwright drives. "msedge" uses the Microsoft Edge that ships
# preinstalled on every Windows box (Chromium-based) — no separate ~150 MB
# Chromium download, and Microsoft 365 sites tend to behave best in Microsoft's
# own browser. "chrome" uses installed Google Chrome; "" / "chromium" uses
# Playwright's bundled Chromium. Override with M365_LAKE_BROWSER_CHANNEL. The
# browser layer falls back to bundled Chromium if the chosen channel is missing.
BROWSER_CHANNEL = os.environ.get("M365_LAKE_BROWSER_CHANNEL", "msedge").strip()
if BROWSER_CHANNEL.lower() in ("", "chromium", "bundled", "default"):
    BROWSER_CHANNEL = ""

# Account types: "work" = Entra ID (M365 Business/Enterprise, @company.com),
# "personal" = consumer Microsoft Account (@outlook.com, @hotmail.com, @live.com).
# Personal accounts have no SharePoint and no Teams channels; those scrapers
# are skipped.
ACCOUNT_TYPES = ("work", "personal")
DEFAULT_ACCOUNT_TYPE = "work"

URLS = {
    "work": {
        "login":      "https://www.microsoft365.com/?auth=2",
        "outlook":    "https://outlook.office.com/mail/",
        "people":     "https://outlook.office.com/people/",
        "onedrive":   "https://www.office.com/launch/onedrive?auth=2",
        "teams":      "https://teams.microsoft.com/",
        "sharepoint": "https://www.office.com/launch/sharepoint?auth=2",
        "calendar":   "https://outlook.office.com/calendar/view/week",
        "lists":      "https://www.office.com/launch/lists?auth=2",
        "todo":       "https://to-do.office.com/tasks/",
        "copilot":    "https://m365.cloud.microsoft/chat/",
        "onenote":    "https://www.onenote.com/notebooks",
        # work-only surfaces (unverified routing, like sharepoint)
        "forms":      "https://forms.office.com/",
        "bookings":   "https://outlook.office.com/bookings/",
        "planner":    "https://planner.cloud.microsoft/ui/web",
    },
    "personal": {
        # login.live.com lands directly on the Microsoft account sign-in form.
        # (account.microsoft.com throws HTTP2/connection-reset under automated
        # Chromium; outlook.live.com/mail bounces a signed-OUT session to the
        # Outlook marketing page instead of a sign-in form.) After signing in
        # here, the tour's outlook.live.com surfaces load the real mailbox.
        "login":      "https://login.live.com/",
        "outlook":    "https://outlook.live.com/mail/",
        "people":     "https://outlook.live.com/people/",
        # ?v=browse forces the file-browser app; without it, onedrive.live.com's
        # JS redirect sends anyone without host-specific cookies to the marketing
        # page at www.microsoft.com/onedrive/online-cloud-storage.
        "onedrive":   "https://onedrive.live.com/?v=browse",
        "teams":      "https://teams.live.com/",
        "sharepoint": None,  # not available for personal MSA
        "calendar":   "https://outlook.live.com/calendar/view/week",
        "lists":      "https://lists.live.com/",
        # Consumer To Do lives at to-do.LIVE.com (rides the live.com session);
        # to-do.OFFICE.com is the work surface and shows a marketing page for
        # personal accounts.
        "todo":       "https://to-do.live.com/tasks/",
        "copilot":    "https://copilot.microsoft.com/",
        # Consumer OneNote: www.onenote.com/notebooks redirects to
        # onenote.cloud.microsoft/notebooks and rides the live.com session.
        "onenote":    "https://www.onenote.com/notebooks",
        # not available for personal MSA (Entra/work-school only)
        "forms":      None,
        "bookings":   None,
        "planner":    None,
    },
}

# Scrapers that only exist for work accounts (auto-skipped for personal MSA).
# salesforce is SSO'd from a work/school M365 account, so it belongs here too.
WORK_ONLY_SOURCES = {"sharepoint", "teams_channels", "forms", "bookings", "planner", "salesforce"}

# Work-only stub surfaces whose DOM selectors are not yet pinned; skipped on
# `--source all` so full scrapes don't fail with stub errors, while still
# runnable explicitly via `--source <name>` to dump DOM for pinning.
# salesforce came off this list once its selectors were pinned and verified
# against the real org (open Shadow DOM rows + list-view picker): leaving it here
# meant a "Full pull" silently skipped it.
UNPINNED_WORK_SOURCES = {"forms", "bookings", "planner"}

LOGIN_REDIRECT_HOSTS = (
    "login.microsoftonline.com",
    "login.live.com",
    "login.microsoft.com",  # also serves the FIDO/passkey (Windows Hello) prompt
)


def data_root() -> Path:
    env = os.environ.get("M365_LAKE_HOME")
    if env:
        return Path(env).expanduser().resolve()
    return (Path.home() / ".m365-lake").resolve()


@dataclass(frozen=True)
class Paths:
    root: Path

    @property
    def db(self) -> Path:
        return self.root / "lake.db"

    @property
    def config_json(self) -> Path:
        return self.root / "config.json"

    @property
    def profiles(self) -> Path:
        return self.root / "profiles"

    @property
    def blobs(self) -> Path:
        return self.root / "blobs"

    @property
    def logs(self) -> Path:
        return self.root / "logs"

    def profile(self, account_id: str) -> Path:
        return self.profiles / account_id

    def storage_state(self, account_id: str) -> Path:
        return self.profile(account_id) / "storage_state.json"

    def downloads(self, account_id: str) -> Path:
        return self.profile(account_id) / "downloads"

    def profile_json(self, account_id: str) -> Path:
        return self.profile(account_id) / "profile.json"

    def ensure(self) -> None:
        for p in (self.root, self.profiles, self.blobs, self.logs):
            p.mkdir(parents=True, exist_ok=True)


def paths() -> Paths:
    p = Paths(root=data_root())
    p.ensure()
    return p


def load_profile(account_id: str) -> dict:
    p = paths().profile_json(account_id)
    if not p.is_file():
        return {}
    try:
        import json
        return json.loads(p.read_text())
    except Exception:
        return {}


def save_profile(account_id: str, **fields) -> None:
    import json
    p = paths().profile_json(account_id)
    p.parent.mkdir(parents=True, exist_ok=True)
    data = load_profile(account_id)
    data.update(fields)
    data.setdefault("account_id", account_id)
    data.setdefault("account_type", DEFAULT_ACCOUNT_TYPE)
    p.write_text(json.dumps(data, indent=2))


def account_type(account_id: str) -> str:
    return load_profile(account_id).get("account_type") or DEFAULT_ACCOUNT_TYPE


def surface_url(account_id: str, surface: str) -> str | None:
    """Return the correct landing URL for one surface for this account type."""
    return URLS[account_type(account_id)].get(surface)


# "contoso.sharepoint.com" / "contoso-my.sharepoint.com", with or without the
# leading dot cookies usually carry. Tenant is non-greedy so "-my" wins the
# split rather than being swallowed into the tenant name.
_SP_HOST_RE = re.compile(
    r"^\.?(?P<tenant>[a-z0-9][a-z0-9-]*?)(?P<my>-my)?\.sharepoint\.com$", re.I
)


def tenant_hosts(account_id: str) -> dict[str, str]:
    """Discover this tenant's SharePoint / OneDrive hosts from the saved session.

    Signing in (or importing cookies through the Edge session-bridge extension)
    leaves cookies on the tenant's own hosts, e.g. contoso.sharepoint.com and
    contoso-my.sharepoint.com. Reading the tenant name off those cookies beats
    hardcoding it, and beats the office.com/launch/* redirector: Microsoft has
    repointed those at *.cloud.microsoft, where /launch/onedrive can fail
    sign-in outright and /launch/sharepoint lands on Copilot instead.

    Returns {"sharepoint": host, "onedrive": host}; empty if nothing is known.
    """
    out: dict[str, str] = {}
    p = paths().storage_state(account_id)
    if not p.is_file():
        return out
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return out

    tenant: str | None = None
    for c in data.get("cookies") or []:
        m = _SP_HOST_RE.match(str(c.get("domain") or "").strip().lower())
        if not m:
            continue
        name = m.group("tenant")
        if m.group("my"):
            out.setdefault("onedrive", f"{name}-my.sharepoint.com")
        else:
            out.setdefault("sharepoint", f"{name}.sharepoint.com")
        tenant = tenant or name

    # One host implies the other: they share a tenant prefix.
    if tenant:
        out.setdefault("sharepoint", f"{tenant}.sharepoint.com")
        out.setdefault("onedrive", f"{tenant}-my.sharepoint.com")
    return out


def surface_urls(account_id: str, surface: str) -> list[str]:
    """Candidate landing URLs for one surface, best first.

    Work OneDrive/SharePoint go tenant-direct when the session reveals the
    tenant hosts; the static office.com/launch/* URL is kept as a last resort
    so nothing regresses on a tenant where the redirector still works.
    """
    static = surface_url(account_id, surface)
    if account_type(account_id) != "work" or surface not in ("onedrive", "sharepoint"):
        return [static] if static else []

    host = tenant_hosts(account_id).get(surface)
    direct: list[str] = []
    if host and surface == "onedrive":
        # MySiteRedirect resolves to the signed-in user's own document library
        # without needing to know their /personal/<user>_<tenant>_com slug.
        direct = [
            f"https://{host}/_layouts/15/MySite.aspx?MySiteRedirect=AllDocuments",
            f"https://{host}/",
        ]
    elif host and surface == "sharepoint":
        # The SharePoint start page lists followed/frequent sites; the root site
        # is the fallback when the start page is unavailable.
        direct = [
            f"https://{host}/_layouts/15/sharepoint.aspx",
            f"https://{host}/",
        ]

    fallback = [static] if static else []
    # Measured against a real tenant, the two launcher routes differ:
    #   launch/onedrive   DOES still redirect a scraper session correctly onto
    #                     <tenant>-my.sharepoint.com, so it leads and the
    #                     tenant hosts are the safety net.
    #   launch/sharepoint lands on Copilot instead of SharePoint, so the
    #                     tenant host has to lead there.
    if surface == "onedrive":
        return fallback + direct
    return direct + fallback


# --- Salesforce -----------------------------------------------------------
# Salesforce is a separate product reached through SSO from the M365 app
# launcher, not an M365 surface, so it has no entry in URLS. Its session (sid)
# cookie rides in the same storage_state the bridge imports, on the org's own
# hosts: <org>.my.salesforce.com (the org) and <org>.lightning.force.com (the
# Lightning app). We discover the org host from those cookies rather than
# hardcode it, exactly as we do for the SharePoint tenant.
_SF_LIGHTNING_SUFFIX = ".lightning.force.com"
_SF_MYDOMAIN_SUFFIX = ".my.salesforce.com"


def salesforce_cookie_domains(account_id: str) -> list[str]:
    """Every Salesforce / Force.com cookie domain in the saved session, deduped.

    Returned for diagnostics as much as for host-building: seeing which domains
    actually carried over is how we confirm the user opened Salesforce in the
    bridged browser before sending.
    """
    p = paths().storage_state(account_id)
    if not p.is_file():
        return []
    try:
        data = json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return []
    found = set()
    for c in data.get("cookies") or []:
        dom = str(c.get("domain") or "").strip().lower().lstrip(".")
        if dom.endswith("salesforce.com") or dom.endswith("force.com"):
            found.add(dom)
    return sorted(found)


def salesforce_landings(account_id: str) -> list[str]:
    """Candidate Lightning landing URLs discovered from the session, best first.

    We try more than one because which host actually carries the authenticated
    `sid` varies by org: on some it's <org>.lightning.force.com, on others only
    <org>.my.salesforce.com (confirmed on the biodesix tenant). The scraper
    walks these until one lands in the org instead of a sign-in page.

    Each suffix carries a leading dot, so a match guarantees a concrete org
    label in front of it (biodesix.my.salesforce.com), never a bare suffix
    cookie (.force.com) that can't name the org.
    """
    domains = salesforce_cookie_domains(account_id)

    def first_with(suffix: str) -> str | None:
        return next((d for d in domains if d.endswith(suffix)), None)

    out: list[str] = []
    lightning = first_with(_SF_LIGHTNING_SUFFIX)
    if lightning:
        out.append(f"https://{lightning}/lightning/page/home")
    mydomain = first_with(_SF_MYDOMAIN_SUFFIX)
    if mydomain:
        # <org>.my.salesforce.com serves Lightning directly or redirects to it.
        out.append(f"https://{mydomain}/lightning/page/home")
        out.append(f"https://{mydomain}/")
    if not out:
        other = first_with(".salesforce.com") or first_with(".force.com")
        if other:
            out.append(f"https://{other}/")
    return out


PROXY_BYPASS = "127.0.0.1,localhost,::1"
_DIRECT_TOKENS = {"", "none", "direct", "off", "clear", "false"}


def parse_proxy(raw: str) -> dict[str, str]:
    """Parse common proxy formats into a Playwright ProxySettings dict.

    Accepted formats:
      - http://user:pass@host:port  (or https://, socks5://, socks4://)
      - http://host:port
      - user:pass@host:port         (assumes http://)
      - host:port:user:pass         (assumes http://)
      - user:pass:host:port         (assumes http://)
      - host:port                   (assumes http://)
    """
    s = (raw or "").strip()
    if not s:
        raise ValueError("empty proxy string")

    scheme = "http"
    rest = s
    if "://" in s:
        scheme_part, rest = s.split("://", 1)
        scheme = scheme_part.strip().lower()
        if scheme == "socks":
            scheme = "socks5"
        if scheme not in ("http", "https", "socks5", "socks4"):
            raise ValueError(
                f"unsupported proxy scheme {scheme!r} (expected http, https, socks5, or socks4)"
            )

    # Strip any trailing slash/path pasted from a URL.
    rest = rest.split("/", 1)[0].strip()
    if not rest:
        raise ValueError(f"missing proxy host:port in {raw!r}")

    username: str | None = None
    password: str | None = None

    if "@" in rest:
        # rsplit on the LAST '@' so raw passwords containing '@' still parse cleanly.
        userinfo, hostport = rest.rsplit("@", 1)
        if ":" in userinfo:
            u, pw = userinfo.split(":", 1)
            username, password = unquote(u), unquote(pw)
        else:
            username, password = unquote(userinfo), ""
    else:
        # Check 4-part colon formats (no IPv6 brackets):
        #   - host:port:user:pass  (2nd segment is numeric port and 1st looks like host/IP)
        #   - user:pass:host:port  (last segment is numeric port and 3rd-from-right is host/IP)
        if not rest.startswith("[") and rest.count(":") >= 3:
            h1, p1, u1, pw1 = rest.split(":", 3)
            userinfo2, h2, p2 = rest.rsplit(":", 2)
            is_host_first = (
                p1.isdigit()
                and 1 <= int(p1) <= 65535
                and ("." in h1 or h1.lower() == "localhost")
            )
            is_host_last = (
                p2.isdigit()
                and 1 <= int(p2) <= 65535
                and ":" in userinfo2
                and ("." in h2 or h2.lower() == "localhost")
            )
            if is_host_first and not (is_host_last and not ("." in h1)):
                hostport = f"{h1}:{p1}"
                username, password = u1, pw1
            elif is_host_last:
                u2, pw2 = userinfo2.split(":", 1)
                hostport = f"{h2}:{p2}"
                username, password = u2, pw2
            elif p1.isdigit() and 1 <= int(p1) <= 65535:
                hostport = f"{h1}:{p1}"
                username, password = u1, pw1
            else:
                raise ValueError(
                    f"invalid proxy format {raw!r} "
                    f"(expected http://user:pass@host:port, host:port:user:pass, or user:pass:host:port)"
                )
        else:
            hostport = rest

    # Split host and port (supporting bracketed IPv6 like [::1]:8080).
    if hostport.startswith("["):
        if "]:" not in hostport:
            raise ValueError(f"missing port in proxy {raw!r} (expected [ipv6]:port)")
        host_inner, port_str = hostport[1:].split("]:", 1)
        host = f"[{host_inner}]"
    else:
        if ":" not in hostport:
            raise ValueError(f"missing port in proxy {raw!r} (expected host:port)")
        host, port_str = hostport.rsplit(":", 1)

    host = host.strip()
    port_str = port_str.strip()
    if not host:
        raise ValueError(f"missing host in proxy {raw!r}")
    if not port_str.isdigit() or not (1 <= int(port_str) <= 65535):
        raise ValueError(f"invalid port {port_str!r} in proxy {raw!r} (expected 1..65535)")

    out: dict[str, str] = {
        "server": f"{scheme}://{host}:{int(port_str)}",
        "bypass": PROXY_BYPASS,
    }
    if username is not None and username != "":
        out["username"] = username
        out["password"] = password or ""
    return out


def mask_proxy(proxy: dict | None) -> str:
    """Format a Playwright proxy dict for logs/UI without exposing the password."""
    if not proxy or not proxy.get("server"):
        return "none (direct)"
    srv = proxy["server"]
    user = proxy.get("username")
    if not user:
        return srv
    if "://" in srv:
        scheme, rest = srv.split("://", 1)
        return f"{scheme}://{user}:***@{rest}"
    return f"{user}:***@{srv}"


def load_global_config() -> dict:
    p = paths().config_json
    if not p.is_file():
        return {}
    try:
        return json.loads(p.read_text(encoding="utf-8"))
    except Exception:
        return {}


def save_global_config(**fields) -> dict:
    p = paths().config_json
    p.parent.mkdir(parents=True, exist_ok=True)
    data = load_global_config()
    for k, v in fields.items():
        if v is None:
            data.pop(k, None)
        else:
            data[k] = v
    p.write_text(json.dumps(data, indent=2), encoding="utf-8")
    return data


def save_machine_proxy(raw: str | None) -> dict[str, str] | None:
    """Validate and save (or clear) the machine-wide proxy in config.json."""
    if raw is None or raw.strip().lower() in _DIRECT_TOKENS:
        save_global_config(proxy=None)
        return None
    parsed = parse_proxy(raw)
    save_global_config(proxy=parsed)
    return parsed


def resolve_proxy(account_id: str | None = None, *, override: str | None = None) -> dict[str, str] | None:
    """Resolve active Playwright proxy settings.

    Precedence:
      1. Explicit `override` ("none"/"direct" disables proxy for this run)
      2. M365_LAKE_PROXY environment variable
      3. Per-account profile.json["proxy"] (string or dict)
      4. Machine-wide config.json["proxy"] (string or dict)
    """
    if override is not None:
        if override.strip().lower() in _DIRECT_TOKENS:
            return None
        return parse_proxy(override)

    env_val = os.environ.get("M365_LAKE_PROXY")
    if env_val is not None and env_val.strip():
        if env_val.strip().lower() in _DIRECT_TOKENS:
            return None
        return parse_proxy(env_val)

    if account_id:
        prof_proxy = load_profile(account_id).get("proxy")
        if isinstance(prof_proxy, dict) and prof_proxy.get("server"):
            return prof_proxy
        if isinstance(prof_proxy, str) and prof_proxy.strip():
            if prof_proxy.strip().lower() not in _DIRECT_TOKENS:
                return parse_proxy(prof_proxy)

    glob_proxy = load_global_config().get("proxy")
    if isinstance(glob_proxy, dict) and glob_proxy.get("server"):
        return glob_proxy
    if isinstance(glob_proxy, str) and glob_proxy.strip():
        if glob_proxy.strip().lower() not in _DIRECT_TOKENS:
            return parse_proxy(glob_proxy)

    return None

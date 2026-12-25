"""
SEO Toolkit Pro - GSC Audit Module
Handles Google OAuth, GSC API data, screenshots, and 5 PPTX report formats.
"""

import os
import re
import sys
import json
import time
import hashlib
import tempfile
import threading
import urllib.request
import urllib.error

# One lock per browser-session profile directory. Chrome locks a --user-data-dir, so two
# GSC screenshot captures on the SAME account/session must serialize - but captures on
# DIFFERENT accounts run fully in parallel (different profile dirs -> different locks).
_PROFILE_LOCKS = {}
_PROFILE_LOCKS_GUARD = threading.Lock()

def _profile_lock(profile_dir):
    key = os.path.abspath(profile_dir)
    with _PROFILE_LOCKS_GUARD:
        lk = _PROFILE_LOCKS.get(key)
        if lk is None:
            lk = threading.Lock()
            _PROFILE_LOCKS[key] = lk
        return lk
import urllib.parse
from datetime import datetime, timedelta
from io import BytesIO

BUNDLE_DIR = os.path.dirname(os.path.abspath(__file__))

def _gsc_auth_file():
    script_dir = BUNDLE_DIR
    pf = os.environ.get("ProgramFiles", "C:\\Program Files").lower()
    pfx86 = os.environ.get("ProgramFiles(x86)", "C:\\Program Files (x86)").lower()
    if script_dir.lower().startswith(pf) or script_dir.lower().startswith(pfx86):
        appdata = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "SEO Toolkit Pro")
        os.makedirs(appdata, exist_ok=True)
        return os.path.join(appdata, ".gsc_accounts")
    return os.path.join(script_dir, ".gsc_accounts")

GSC_AUTH_FILE = _gsc_auth_file()

OAUTH_AUTH_URL = "https://accounts.google.com/o/oauth2/v2/auth"
OAUTH_TOKEN_URL = "https://oauth2.googleapis.com/token"
USERINFO_URL = "https://www.googleapis.com/oauth2/v3/userinfo"
# analytics.readonly added for the Performance Report's Google Analytics (GA4)
# section - already-connected accounts need one re-authorize click to pick up
# this new scope (a stored refresh_token only carries the scopes it was
# originally granted; the token refresh endpoint doesn't add new ones).
SCOPES = ("https://www.googleapis.com/auth/webmasters "
          "https://www.googleapis.com/auth/userinfo.email "
          "https://www.googleapis.com/auth/analytics.readonly")

GSC_API_BASE = "https://www.googleapis.com/webmasters/v3"
SEARCH_ANALYTICS_URL = "https://searchconsole.googleapis.com/webmasters/v3"
GA4_ADMIN_URL = "https://analyticsadmin.googleapis.com/v1beta"
GA4_DATA_URL = "https://analyticsdata.googleapis.com/v1beta"
URL_INSPECTION_URL = "https://searchconsole.googleapis.com/v1/urlInspection/index:inspect"

# ---------------------------------------------------------------------------
# Account storage
# ---------------------------------------------------------------------------

def _load_accounts():
    try:
        if os.path.exists(GSC_AUTH_FILE):
            with open(GSC_AUTH_FILE, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return {}


def _save_accounts(accounts):
    try:
        with open(GSC_AUTH_FILE, "w", encoding="utf-8") as f:
            json.dump(accounts, f, indent=2)
    except Exception:
        pass


def list_accounts():
    accs = _load_accounts()
    return [{"email": k, "has_refresh": bool(v.get("refresh_token"))}
            for k, v in accs.items()]


def remove_account(email):
    accs = _load_accounts()
    accs.pop(email.lower(), None)
    _save_accounts(accs)


# ---------------------------------------------------------------------------
# OAuth via Selenium popup
# ---------------------------------------------------------------------------

def get_oauth_url(client_id, redirect_uri="urn:ietf:wg:oauth:2.0:oob"):
    params = urllib.parse.urlencode({
        "client_id": client_id,
        "redirect_uri": redirect_uri,
        "response_type": "code",
        "scope": SCOPES,
        "access_type": "offline",
        "prompt": "consent",
    })
    return f"{OAUTH_AUTH_URL}?{params}"


def oauth_login_selenium(driver, client_id, client_secret, log_fn=None, login_hint=None):
    """Open Google OAuth in the Selenium browser and wait for the user to authorize.
    Returns the email of the connected account."""
    if log_fn is None:
        log_fn = print

    redirect_uri = "http://localhost:19876/oauth_callback"
    param_dict = {
        "client_id": client_id,
        "redirect_uri": redirect_uri,
        "response_type": "code",
        "scope": SCOPES,
        "access_type": "offline",
        "prompt": "consent",
    }
    if login_hint:
        # Prefills the account picker with this email - used when the caller
        # already knows which specific account a domain needs (e.g. its Owner
        # per GSC_Config), so the user doesn't have to hunt for the right one
        # among however many Google accounts they're signed into.
        param_dict["login_hint"] = login_hint
    params = urllib.parse.urlencode(param_dict)
    auth_url = f"{OAUTH_AUTH_URL}?{params}"

    # Navigate the SAME window directly rather than opening a popup via
    # window.open() - the popup was never actually needed (this is a classic
    # server-side "response_type=code" flow; Google's authorization endpoint
    # redirects to redirect_uri identically whether rendered in a popup or a
    # normal tab) and confirmed live as a real UX bug: clicking "Connect
    # Account" visibly opened two separate browser windows.
    driver.get(auth_url)
    # A natively-launched browser window doesn't always take focus on its
    # own, especially spawned from a background app process - confirmed
    # live: the login window opened off to the side/behind the app instead
    # of in front, so the user never noticed it was there to log into at
    # all. Snapped to half the screen (not full-screen) so the login is
    # clearly visible without covering everything else.
    import engine as _engine
    _engine.snap_browser_half_screen_and_front(driver)

    import time as _t
    log_fn("  Waiting for Google authorization (log in and click Allow)...")

    code = None
    for _ in range(300):  # 5 minutes max
        _t.sleep(1)
        try:
            handles = driver.window_handles
        except Exception:
            # The browser process itself is gone, not just one tab -
            # nothing left to poll.
            break
        if not handles:
            break
        # Google's account-chooser/consent flow can open a SEPARATE window
        # partway through (confirmed live: the redirect the user actually
        # sees lands in a window Selenium's single tracked "current" handle
        # no longer points at, especially now the browser is attached via
        # CDP - see engine._spawn_and_attach - rather than freshly launched
        # single-window, which made this far more likely to happen than
        # before). Check every open window for the callback URL instead of
        # trusting driver.current_url alone, and don't let one window that's
        # mid-navigation (a transient error reading its URL) abort the
        # entire 5-minute wait - only move on to the next handle.
        found_handle = None
        for h in handles:
            try:
                driver.switch_to.window(h)
                current_url = driver.current_url
            except Exception:
                continue
            if "oauth_callback" not in current_url or "code=" not in current_url:
                # driver.current_url (a WebDriver-level property, backed by
                # CDP under the hood) doesn't reliably reflect a FAILED
                # navigation's URL on every Chrome/Edge build - confirmed
                # real case: a real ERR_CONNECTION_REFUSED page visibly
                # showing the correct oauth_callback?...code=... URL in the
                # actual address bar left the login stuck for the full
                # 5-minute wait, on an app version that already had the
                # multi-window-polling fix. window.location.href is the
                # page's OWN JS-level view of its URL, which Chromium
                # preserves accurately on its internal error pages
                # regardless of how the WebDriver property behaves - a
                # second, independent way to read the same address bar.
                try:
                    js_url = driver.execute_script("return window.location.href;") or ""
                except Exception:
                    js_url = ""
                if "oauth_callback" in js_url and "code=" in js_url:
                    current_url = js_url
            if "oauth_callback" in current_url and "code=" in current_url:
                parsed = urllib.parse.urlparse(current_url)
                qs = urllib.parse.parse_qs(parsed.query)
                code = qs.get("code", [None])[0]
                found_handle = h
                break
            if "approval_code" in current_url or "/oauthchooseaccount" not in current_url:
                # Check if the page shows an authorization code
                try:
                    page_text = driver.find_element("tag name", "body").text
                    if "4/" in page_text:
                        for line in page_text.split("\n"):
                            line = line.strip()
                            if line.startswith("4/"):
                                code = line
                                found_handle = h
                                break
                except Exception:
                    pass
            if code:
                break
        if found_handle:
            break

    if not code:
        raise Exception("OAuth authorization failed - no code received. Please try again.")

    # Exchange code for tokens
    tokens = _exchange_code(code, client_id, client_secret, redirect_uri)
    email = _get_user_email(tokens["access_token"])

    accs = _load_accounts()
    accs[email] = {
        "email": email,
        "refresh_token": tokens.get("refresh_token", ""),
        "access_token": tokens["access_token"],
        "expires_at": time.time() + tokens.get("expires_in", 3600) - 60,
    }
    _save_accounts(accs)
    log_fn(f"  Connected: {email}")
    return email


def _exchange_code(code, client_id, client_secret, redirect_uri):
    data = urllib.parse.urlencode({
        "code": code,
        "client_id": client_id,
        "client_secret": client_secret,
        "redirect_uri": redirect_uri,
        "grant_type": "authorization_code",
    }).encode()
    req = urllib.request.Request(OAUTH_TOKEN_URL, data=data,
                                headers={"Content-Type": "application/x-www-form-urlencoded"})
    with urllib.request.urlopen(req, timeout=15) as r:
        tokens = json.loads(r.read().decode())
    if "error" in tokens:
        raise Exception(f"Token exchange failed: {tokens.get('error_description', tokens['error'])}")
    return tokens


def _get_user_email(access_token):
    req = urllib.request.Request(USERINFO_URL,
                                headers={"Authorization": f"Bearer {access_token}"})
    with urllib.request.urlopen(req, timeout=10) as r:
        info = json.loads(r.read().decode())
    return info.get("email", "").lower()


def _refresh_token(email):
    """Refresh an expired access token. Returns the new access_token."""
    accs = _load_accounts()
    acc = accs.get(email)
    if not acc or not acc.get("refresh_token"):
        raise Exception(f"No refresh token for {email}. Please reconnect the account.")

    config = _load_gsc_config()
    data = urllib.parse.urlencode({
        "client_id": config.get("gsc_client_id", config.get("client_id", "")),
        "client_secret": config.get("gsc_client_secret", config.get("client_secret", "")),
        "refresh_token": acc["refresh_token"],
        "grant_type": "refresh_token",
    }).encode()
    req = urllib.request.Request(OAUTH_TOKEN_URL, data=data,
                                headers={"Content-Type": "application/x-www-form-urlencoded"})
    try:
        with urllib.request.urlopen(req, timeout=15) as r:
            tokens = json.loads(r.read().decode())
    except urllib.error.HTTPError as e:
        # Google's OAuth token endpoint returns the real error (e.g.
        # invalid_grant - the refresh token was revoked, most commonly by an
        # account password change, which silently kills every refresh token
        # ever issued to that account across every app) as a 4xx HTTP status
        # WITH a JSON error body, not a 200 with {"error": ...} inside it -
        # urlopen() raises HTTPError for that BEFORE this function ever gets
        # to read the body, so without this except the caller only ever saw
        # a bare "HTTP Error 400: Bad Request" with no indication of what
        # actually failed or that reconnecting would fix it.
        try:
            body = json.loads(e.read().decode())
            reason = body.get("error_description") or body.get("error") or str(e)
        except Exception:
            reason = str(e)
        remove_account(email)
        raise Exception(f"Session expired for {email} ({reason}). Please reconnect the account.")
    if "error" in tokens:
        remove_account(email)
        raise Exception(f"Session expired for {email} ({tokens.get('error')}). Please reconnect.")

    acc["access_token"] = tokens["access_token"]
    acc["expires_at"] = time.time() + tokens.get("expires_in", 3600) - 60
    accs[email] = acc
    _save_accounts(accs)
    return tokens["access_token"]


def get_access_token(email):
    """Get a valid access token, refreshing if needed."""
    accs = _load_accounts()
    acc = accs.get(email.lower())
    if not acc:
        raise Exception(f"Account {email} not connected.")
    if acc.get("access_token") and acc.get("expires_at", 0) > time.time():
        return acc["access_token"]
    return _refresh_token(email.lower())


def _load_gsc_config():
    script_dir = os.path.dirname(os.path.abspath(__file__))
    pf = os.environ.get("ProgramFiles", "C:\\Program Files").lower()
    pfx86 = os.environ.get("ProgramFiles(x86)", "C:\\Program Files (x86)").lower()
    if script_dir.lower().startswith(pf) or script_dir.lower().startswith(pfx86):
        cfg_path = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
                                "SEO Toolkit Pro", "config.json")
    else:
        cfg_path = os.path.join(script_dir, "config.json")
    try:
        if os.path.exists(cfg_path):
            with open(cfg_path, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return {}


# ---------------------------------------------------------------------------
# GSC Browser Sessions - persistent Chrome user-data-dirs per Google account
# ---------------------------------------------------------------------------

def _sessions_dir():
    appdata = os.path.join(
        os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
        "SEO Toolkit Pro", "gsc_sessions")
    os.makedirs(appdata, exist_ok=True)
    return appdata


def _session_meta_path(session_id):
    return os.path.join(_sessions_dir(), session_id, "meta.json")


def _load_session_meta(session_id):
    p = _session_meta_path(session_id)
    try:
        if os.path.exists(p):
            with open(p, "r", encoding="utf-8") as f:
                return json.load(f)
    except Exception:
        pass
    return {}


def _save_session_meta(session_id, meta):
    p = _session_meta_path(session_id)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "w", encoding="utf-8") as f:
        json.dump(meta, f, indent=2)


def list_sessions():
    sdir = _sessions_dir()
    sessions = []
    if not os.path.isdir(sdir):
        return sessions
    for name in sorted(os.listdir(sdir)):
        meta_path = os.path.join(sdir, name, "meta.json")
        if os.path.isfile(meta_path):
            try:
                with open(meta_path, "r", encoding="utf-8") as f:
                    meta = json.load(f)
                meta["id"] = name
                meta["profile_dir"] = os.path.join(sdir, name, "chrome_profile")
                sessions.append(meta)
            except Exception:
                pass
    return sessions


def create_session(label=None):
    sid = f"s{int(time.time()*1000)}"
    profile_dir = os.path.join(_sessions_dir(), sid, "chrome_profile")
    os.makedirs(profile_dir, exist_ok=True)
    meta = {
        "label": label or f"Session {sid[-4:]}",
        "accounts": [],
        "created": datetime.now().isoformat(),
        "last_login": None,
    }
    _save_session_meta(sid, meta)
    return {"id": sid, **meta, "profile_dir": profile_dir}


def remove_session(session_id):
    import shutil
    sdir = os.path.join(_sessions_dir(), session_id)
    if os.path.isdir(sdir):
        shutil.rmtree(sdir, ignore_errors=True)
        return True
    return False


def set_session_account(session_id, email):
    """Tag a browser session with the Google account it's logged into (so the
    Manual Action / Security capture can find it by email)."""
    meta = _load_session_meta(session_id)
    meta["accounts"] = [email]
    meta["label"] = email
    meta["last_login"] = datetime.now().isoformat()
    _save_session_meta(session_id, meta)


def launch_session_browser(session_id, browser_pref="edge", log_fn=None):
    """Launch Chrome/Edge with the session's user-data-dir so the user can
    log into Google accounts.  Returns the driver (caller must quit it)."""
    if log_fn is None:
        log_fn = print
    import engine
    profile_dir = os.path.join(_sessions_dir(), session_id, "chrome_profile")
    os.makedirs(profile_dir, exist_ok=True)
    driver = engine.build_driver(
        profile_dir, proxy=None, headless=False,
        country="us", extra_extensions=[],
        logger=log_fn, browser_pref=browser_pref,
        use_spawn_and_attach=False,
    )
    driver.get("https://accounts.google.com/")
    # See oauth_login_selenium()'s matching comment - half-screen and
    # brought to front so the login is clearly visible.
    engine.snap_browser_half_screen_and_front(driver)
    return driver


def scan_session_cookies(session_id, driver=None, log_fn=None):
    """Scan cookies in the session browser to detect logged-in Google accounts.
    If driver is provided, reads cookies from it; otherwise reads the cookie
    file from the profile dir."""
    if log_fn is None:
        log_fn = print
    accounts = []
    if driver:
        try:
            driver.get("https://myaccount.google.com/")
            time.sleep(3)
            cookies = driver.get_cookies()
            google_cookies = [c for c in cookies if ".google.com" in c.get("domain", "")]
            emails = set()
            for c in google_cookies:
                if c.get("name") == "SAPISID" or c.get("name") == "SID":
                    pass
            try:
                page_text = driver.find_element("tag name", "body").text
                import re
                found = re.findall(r'[\w.+-]+@[\w-]+\.[\w.]+', page_text)
                for e in found:
                    if e.endswith(('.com', '.org', '.net', '.in', '.io', '.co')):
                        emails.add(e.lower())
            except Exception:
                pass
            accounts = list(emails)
        except Exception as e:
            log_fn(f"  Cookie scan error: {e}")
    meta = _load_session_meta(session_id)
    if accounts:
        meta["accounts"] = accounts
        meta["last_login"] = datetime.now().isoformat()
    _save_session_meta(session_id, meta)
    return {"accounts": accounts, "session_id": session_id}


def check_session_valid(session_id, driver=None):
    """Quick check if a session's Google cookies are still valid.
    Returns True if we can load a Google page without hitting the login screen."""
    if driver is None:
        return False
    try:
        driver.get("https://search.google.com/search-console")
        time.sleep(4)
        url = driver.current_url
        if "accounts.google.com" in url or "signin" in url.lower():
            return False
        return True
    except Exception:
        return False


def find_session_for_email(email):
    """Find a session that has this Google account logged in."""
    email = email.lower().strip()
    for s in list_sessions():
        if email in [a.lower() for a in s.get("accounts", [])]:
            return s
    return None


def _trim_session_cache(profile_dir):
    """Delete a session profile's browser CACHE (not cookies/login), so each
    per-account session stays small on disk - the login (cookies) is only a few MB;
    the bulk is cache we don't need to keep."""
    import shutil
    cache_dirs = ["Cache", "Code Cache", "GPUCache", "DawnCache", "DawnGraphiteCache",
                  "GrShaderCache", "ShaderCache", "Service Worker/CacheStorage",
                  "Service Worker/ScriptCache", "Service Worker/Database"]
    for base in (profile_dir, os.path.join(profile_dir, "Default")):
        for c in cache_dirs:
            p = os.path.join(base, *c.split("/"))
            try:
                if os.path.isdir(p):
                    shutil.rmtree(p, ignore_errors=True)
            except Exception:
                pass


def capture_gsc_with_session(session_id, property_url, email, out_dir,
                              pages=None, browser_pref="edge", log_fn=None):
    """Launch the GSC-login session browser and capture GSC screenshots from it.
    Uses the exact profile where the user logged into Google Search Console. Google
    often bounces a HEADLESS relaunch of a logged-in profile to the sign-in page, so
    if the headless attempt is bounced we retry once in a VISIBLE window (matching how
    the session was created) - that keeps the login alive and the screenshots real."""
    if log_fn is None:
        log_fn = print
    import engine
    profile_dir = os.path.join(_sessions_dir(), session_id, "chrome_profile")

    def _attempt(headless):
        driver = None
        try:
            driver = engine.build_driver(
                profile_dir, proxy=None, headless=headless,
                country="us", extra_extensions=[],
                logger=log_fn, browser_pref=browser_pref,
                use_spawn_and_attach=False,
            )
            driver.get("https://search.google.com/search-console")
            time.sleep(3)
            cur = (driver.current_url or "").lower()
            if "accounts.google.com" in cur or "/signin" in cur or "servicelogin" in cur:
                return {"error": "session_expired", "session_id": session_id}
            return capture_gsc_screenshots(driver, property_url, email, out_dir,
                                            pages=pages, log_fn=log_fn)
        except Exception as e:
            log_fn(f"  Session capture error ({'headless' if headless else 'visible'}): {e}")
            return {"error": str(e)}
        finally:
            if driver:
                try:
                    driver.quit()
                except Exception:
                    pass

    # Serialize captures that share this session's profile (Chrome locks the profile
    # dir); captures for other accounts hold different locks and run in parallel.
    lock = _profile_lock(profile_dir)
    acquired = lock.acquire(timeout=180)
    if not acquired:
        log_fn("  Another capture is using this Google session - timed out waiting.")
        return {"error": "session_busy", "session_id": session_id}
    try:
        result = _attempt(headless=True)
        if isinstance(result, dict) and result.get("error") == "session_expired":
            log_fn("  Headless GSC session bounced to login - retrying in a visible window...")
            result = _attempt(headless=False)
        _trim_session_cache(profile_dir)  # keep the session small: drop cache, keep the login
        return result
    finally:
        lock.release()


def verify_session_login(session_id, browser_pref="edge", log_fn=None):
    """Quick pre-flight check: is this session's Google login actually still
    valid? Same headless-then-visible-retry bounce check capture_gsc_with_session
    uses per-screenshot, but standalone and cheap (no screenshot capture) so a
    caller can fail fast BEFORE running a full audit, instead of discovering a
    dead session only after ~70s of API/inspection work plus 5 separate
    "bounced to sign-in" screenshot attempts (confirmed real case, 2026-09-23:
    every one of sitemap/manual/perf/security/removals bounced individually
    for the same expired session, each one re-confirming the same fact).
    Returns True if logged in, False if the session needs re-login."""
    if log_fn is None:
        log_fn = print
    import engine
    profile_dir = os.path.join(_sessions_dir(), session_id, "chrome_profile")

    def _check(headless):
        driver = None
        try:
            driver = engine.build_driver(
                profile_dir, proxy=None, headless=headless,
                country="us", extra_extensions=[],
                logger=log_fn, browser_pref=browser_pref,
                use_spawn_and_attach=False,
            )
            driver.get("https://search.google.com/search-console")
            time.sleep(3)
            cur = (driver.current_url or "").lower()
            return not ("accounts.google.com" in cur or "/signin" in cur or "servicelogin" in cur)
        except Exception as e:
            log_fn(f"  Session verify error ({'headless' if headless else 'visible'}): {e}")
            return False
        finally:
            if driver:
                try:
                    driver.quit()
                except Exception:
                    pass

    lock = _profile_lock(profile_dir)
    if not lock.acquire(timeout=60):
        # Another capture/refresh is actively using this exact profile right
        # now - treat as "can't verify, but don't block the run over it"
        # rather than falsely reporting a dead session.
        log_fn("  Could not verify session (busy with another capture) - proceeding anyway.")
        return True
    try:
        if _check(headless=True):
            return True
        log_fn("  Headless session check bounced to login - retrying in a visible window...")
        return _check(headless=False)
    finally:
        lock.release()


# ---------------------------------------------------------------------------
# Index Coverage report - the Page Indexing report's per-reason URL lists
# aren't exposed by the official Search Console API at all (a real,
# documented gap - not something worked around here by choice), so this
# drives the same already-authenticated GSC session browser every other GSC
# tool in this app uses, navigates to the Pages report, and uses GSC's OWN
# native Export button per reason rather than scraping a virtualized table -
# far more reliable than trying to scroll/paginate a live-rendered list, and
# gets every affected URL GSC has, not just however many happened to be
# rendered in the DOM at once.
#
# UNVERIFIED against a live GSC account as of when this was written - GSC's
# Pages report is a Material/Angular SPA whose class names are obfuscated
# and change across Google's own UI updates, so exact selectors here are a
# best-effort first pass (text/aria-label-based, matching how every other
# GSC/GA4 scraper in this app is written), not confirmed-working. Logs
# clearly at each step so a failed run is diagnosable, and degrades
# gracefully (returns whatever reasons it DID manage to export, never raises
# out and loses everything already collected).
# ---------------------------------------------------------------------------
def _robust_click(driver, element):
    """Scroll into view, try a native click, fall back to a JS click - a raw
    .click() is prone to ElementNotInteractableException/ElementClickIntercepted
    on GSC's dynamic UI, same reason generate_performance_report.py has its
    own copy of this exact helper for GSC/GA4."""
    try:
        driver.execute_script("arguments[0].scrollIntoView({block:'center'});", element)
    except Exception:
        pass
    time.sleep(0.3)
    try:
        element.click()
    except Exception:
        try:
            driver.execute_script("arguments[0].click();", element)
        except Exception:
            pass


def _find_downloaded_export(download_dir, before_files, timeout=20):
    """Poll download_dir for a NEW .csv OR .zip file (one not present before
    the export click). Confirmed live: GSC's own Export control on both the
    summary AND a per-reason drilldown page carries
    data-export-csv-as-zip="true" - "Download CSV" always produces a ZIP,
    never a bare .csv, so both extensions are watched for defensively rather
    than assuming one or the other."""
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            now_files = set(os.listdir(download_dir))
        except Exception:
            now_files = set()
        new_files = [f for f in (now_files - before_files) if f.lower().endswith((".csv", ".zip"))]
        if new_files and not any(f.endswith(".crdownload") for f in now_files):
            return os.path.join(download_dir, new_files[0])
        time.sleep(0.5)
    return None


def _urls_from_export_file(path):
    """URLs from a downloaded export - transparently handles both the plain
    .csv case and the ZIP case (confirmed live: GSC's own Export always
    zips, even for a single reason's drilldown - the zip can contain more
    than one CSV member, e.g. split by the page's current pages= filter, so
    every member is parsed and merged/deduped rather than assuming exactly
    one file inside)."""
    if path.lower().endswith(".zip"):
        import zipfile
        urls = []
        try:
            with zipfile.ZipFile(path) as zf:
                for name in zf.namelist():
                    if not name.lower().endswith(".csv"):
                        continue
                    tmp_path = path + "." + os.path.basename(name)
                    try:
                        with zf.open(name) as member, open(tmp_path, "wb") as out:
                            out.write(member.read())
                        urls.extend(_parse_url_csv(tmp_path))
                    finally:
                        try:
                            os.remove(tmp_path)
                        except Exception:
                            pass
        except Exception as e:
            print(f"  [warn] could not read zip {path}: {type(e).__name__}: {e}")
        return list(dict.fromkeys(urls))   # dedupe, keep order
    return _parse_url_csv(path)


def _parse_url_csv(csv_path):
    """Every URL found in the CSV, from whichever column actually looks like
    URLs - GSC's exact export column name/position isn't hardcoded here since
    it isn't confirmed live; scans every column and picks the one where most
    non-empty cells parse as http(s) URLs, rather than assuming a fixed
    header like "URL" or "Address"."""
    import csv as _csv
    try:
        with open(csv_path, "r", encoding="utf-8-sig", newline="") as f:
            rows = list(_csv.reader(f))
    except Exception:
        return []
    if not rows:
        return []
    header, data = rows[0], rows[1:]
    if not data:
        return []
    best_col, best_count = None, 0
    for i in range(len(header)):
        count = sum(1 for r in data if i < len(r) and r[i].strip().startswith(("http://", "https://")))
        if count > best_count:
            best_col, best_count = i, count
    if best_col is None:
        return []
    return [r[best_col].strip() for r in data if best_col < len(r) and r[best_col].strip().startswith(("http://", "https://"))]


def _click_not_indexed_scorecard(driver, log_fn):
    """Click the "Not indexed" scorecard chip - confirmed live, the
    per-reason breakdown table only renders after this click; landing on the
    summary page alone shows just the Indexed/Not-indexed totals, not the
    individual reason rows. Confirmed markup: a div with title="Not indexed"
    inside a clickable role="button" ancestor (the OK/Indexed chip sits right
    next to it with the same structure, title="Indexed" - matched on text so
    only the Not-indexed one gets clicked)."""
    from selenium.webdriver.common.by import By
    try:
        candidates = driver.find_elements(
            By.XPATH, "//*[@title='Not indexed']/ancestor::*[@role='button'][1]")
        if not candidates:
            # Fallback: any element whose visible text is exactly "Not indexed".
            candidates = driver.find_elements(
                By.XPATH, "//*[normalize-space(text())='Not indexed']/ancestor::*[@role='button'][1]")
        if candidates:
            _robust_click(driver, candidates[0])
            time.sleep(2.5)
            return True
        log_fn("  [warn] Could not find the 'Not indexed' scorecard to click - "
               "GSC's UI may have changed, or every page is indexed.")
    except Exception as e:
        log_fn(f"  [warn] Could not click 'Not indexed' scorecard: {e}")
    return False




def _index_coverage_debug_dir():
    d = os.path.join(_sessions_dir(), "..", "index_coverage_debug")
    d = os.path.normpath(d)
    os.makedirs(d, exist_ok=True)
    return d


def _save_debug_artifacts(driver, label, log_fn):
    """Screenshot + full page HTML, saved on a real failure - confirmed live
    (the summary export succeeds with these exact same selectors/click
    sequence, but every per-reason drilldown export times out with no file
    ever appearing), so the next failure needs real evidence of what's
    actually on screen instead of another guess at the selectors. Never
    raises - a debug save failing shouldn't also kill the real run."""
    try:
        safe_label = re.sub(r"[^\w\-]+", "_", label)[:60]
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        base = os.path.join(_index_coverage_debug_dir(), f"{safe_label}_{ts}")
        driver.save_screenshot(base + ".png")
        with open(base + ".html", "w", encoding="utf-8") as f:
            f.write(driver.page_source or "")
        log_fn(f"    [debug] Saved {os.path.basename(base)}.png/.html for diagnosis "
               f"(folder: {_index_coverage_debug_dir()})")
    except Exception as e:
        log_fn(f"    [warn] Could not save debug artifacts: {e}")


def _wait_for_drilldown_export_scope(driver, timeout=10):
    """Poll until the Export control's OWN data-export-url attribute reads
    "index/drilldown" (not the stale "index/summary" it briefly carries
    right after navigating to a reason's page) - confirmed live via a real
    failure's saved debug HTML: the page's visible content (heading,
    breadcrumb, affected-page count) all update immediately, but this
    specific attribute lags behind, so a fixed post-navigation sleep isn't
    a reliable enough signal that Export is actually scoped to the reason
    yet. Returns True once it flips, False if it never does within timeout
    (never raises)."""
    from selenium.webdriver.common.by import By
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            wrappers = driver.find_elements(By.CSS_SELECTOR, "[data-export-url]")
            if any(w.get_attribute("data-export-url") == "index/drilldown" for w in wrappers):
                return True
        except Exception:
            pass
        time.sleep(0.5)
    return False


def _click_export_download_csv(driver, download_dir, log_fn, timeout=25, debug_label=None, expected_scope=None):
    """Click GSC's own Export control and "Download CSV" - confirmed live
    (both on the summary page and a per-reason drilldown page) via the exact
    jsname/aria-label GSC itself uses:
      <div jsname="Kl7ZDb" aria-label="EXPORT" role="button" ...>
        ...<span aria-label="Download CSV" role="menuitem">...
    Falls back to a looser text-based match if those exact attributes ever
    change, same resilience pattern the rest of this app's GSC/GA4 scrapers
    use. Returns the downloaded ZIP's path, or None. Every GSC export is a
    ZIP (data-export-csv-as-zip="true" - confirmed on both the summary AND
    drilldown export controls), never a bare .csv.

    expected_scope (optional, e.g. "index/drilldown"): confirmed live via a
    real failure's saved HTML - GSC can leave TWO Export buttons in the DOM
    simultaneously right after an SPA route change, one still bound to the
    PREVIOUS page's data-export-url (stale, e.g. "index/summary" on an
    already-navigated drilldown page) and one correctly bound to the new
    scope. Blindly clicking whichever export_btns[0] happened to be first in
    DOM order silently clicked the stale one every time - this walks each
    candidate button up to its own ancestor [data-export-url] wrapper and
    picks the one actually matching the expected scope."""
    from selenium.webdriver.common.by import By
    from selenium.common.exceptions import StaleElementReferenceException

    def _find_scoped_export_btn():
        """A FRESH query every call - confirmed live (the first reason in a
        run succeeds, every one after it fails identically) that reusing an
        element reference found even a second earlier can go stale once GSC's
        SPA re-renders the header again, and both _robust_click()'s native
        and JS-click fallbacks silently swallow StaleElementReferenceException
        rather than surfacing it - looked exactly like "the click did
        nothing" with zero error. Re-querying right before each click
        minimizes that window instead of trusting one lookup for the whole
        multi-step sequence."""
        btns = driver.find_elements(By.CSS_SELECTOR, "[jsname='Kl7ZDb'][aria-label='EXPORT']")
        if not btns:
            btns = driver.find_elements(
                By.XPATH, "//*[contains(translate(@aria-label,'EXPORT','export'),'export')]")
        if not btns:
            return None
        if not expected_scope:
            return btns[0]
        for btn in btns:
            try:
                wrapper = btn.find_element(By.XPATH, "./ancestor::*[@data-export-url][1]")
                if wrapper.get_attribute("data-export-url") == expected_scope:
                    return btn
            except Exception:
                continue
        return btns[0]

    before = set(os.listdir(download_dir))
    last_stale = False
    for attempt in range(3):
        try:
            target_btn = _find_scoped_export_btn()
            if target_btn is None:
                log_fn("    [warn] No Export control found.")
                if debug_label:
                    _save_debug_artifacts(driver, f"{debug_label}_no_export_btn", log_fn)
                return None
            target_btn.click()
        except StaleElementReferenceException:
            last_stale = True
            log_fn(f"    [warn] Export button went stale mid-click (attempt {attempt + 1}/3) - retrying...")
            time.sleep(0.5)
            continue
        except Exception:
            try:
                driver.execute_script("arguments[0].scrollIntoView({block:'center'});", target_btn)
                driver.execute_script("arguments[0].click();", target_btn)
            except StaleElementReferenceException:
                last_stale = True
                log_fn(f"    [warn] Export button went stale mid-click (attempt {attempt + 1}/3) - retrying...")
                time.sleep(0.5)
                continue
            except Exception:
                pass
        last_stale = False
        break
    if last_stale:
        log_fn("    [warn] Export button stayed stale across every retry.")
        if debug_label:
            _save_debug_artifacts(driver, f"{debug_label}_stale_export_btn", log_fn)
        return None

    time.sleep(1)
    csv_opts = None
    for attempt in range(3):
        try:
            opts = driver.find_elements(By.CSS_SELECTOR, "[aria-label='Download CSV']")
            if not opts:
                opts = driver.find_elements(By.XPATH, "//*[contains(text(), 'Download CSV')]")
            if not opts:
                break
            opts[0].click()
            csv_opts = opts
            break
        except StaleElementReferenceException:
            log_fn(f"    [warn] 'Download CSV' item went stale mid-click (attempt {attempt + 1}/3) - retrying...")
            time.sleep(0.5)
            continue
        except Exception:
            try:
                driver.execute_script("arguments[0].click();", opts[0])
                csv_opts = opts
                break
            except Exception:
                break
    if not csv_opts:
        log_fn("    [warn] No 'Download CSV' menu item found (or stayed stale).")
        if debug_label:
            _save_debug_artifacts(driver, f"{debug_label}_no_csv_item", log_fn)
        return None
    result = _find_downloaded_export(download_dir, before, timeout=timeout)
    if not result and debug_label:
        log_fn(f"    [warn] Clicked Export -> Download CSV but no file appeared within {timeout}s.")
        _save_debug_artifacts(driver, f"{debug_label}_no_file", log_fn)
    return result


def _read_summary_reasons(zip_path, log_fn):
    """{reason_name: stated_count} from the summary export's own
    "Critical issues.csv" + "Non-critical issues.csv" - confirmed live these
    are the REAL reason list with real per-reason counts (columns:
    Reason,Source,Validation,Pages), the authoritative source instead of
    trying to scrape/guess reason names out of the rendered page. A reason
    with 0 pages is skipped - nothing to check."""
    import csv as _csv, zipfile
    reasons = {}
    try:
        with zipfile.ZipFile(zip_path) as zf:
            for member in ("Critical issues.csv", "Non-critical issues.csv"):
                if member not in zf.namelist():
                    continue
                content = zf.read(member).decode("utf-8-sig", errors="replace")
                rows = list(_csv.reader(content.splitlines()))
                if not rows:
                    continue
                header, data = rows[0], rows[1:]
                header_l = [h.strip().lower() for h in header]
                reason_col = header_l.index("reason") if "reason" in header_l else 0
                pages_col = header_l.index("pages") if "pages" in header_l else len(header) - 1
                for r in data:
                    if reason_col >= len(r) or pages_col >= len(r):
                        continue
                    reason = r[reason_col].strip()
                    try:
                        count = int(r[pages_col].strip().replace(",", "") or 0)
                    except ValueError:
                        count = 0
                    if reason and count > 0:
                        reasons[reason] = count
    except Exception as e:
        log_fn(f"  [warn] Could not read summary export: {type(e).__name__}: {e}")
    return reasons


def _read_drilldown_urls(zip_path, log_fn):
    """URLs from a per-reason drilldown export's own "Table.csv" (confirmed
    live columns: URL,Last crawled) - falls back to scanning every member
    generically if the exact filename/columns ever change."""
    import zipfile
    try:
        with zipfile.ZipFile(zip_path) as zf:
            names = zf.namelist()
            member = "Table.csv" if "Table.csv" in names else None
            if member:
                tmp_path = zip_path + ".table.csv"
                with zf.open(member) as m, open(tmp_path, "wb") as out:
                    out.write(m.read())
                try:
                    urls = _parse_url_csv(tmp_path)
                finally:
                    try:
                        os.remove(tmp_path)
                    except Exception:
                        pass
                if urls:
                    return urls
    except Exception as e:
        log_fn(f"  [warn] Could not read drilldown export: {type(e).__name__}: {e}")
    # Fallback: scan every CSV member for URL-looking columns.
    return _urls_from_export_file(zip_path)


def read_drilldown_reason_name(zip_path, log_fn=None):
    """The reason name a drilldown export is FOR, from its own "Metadata.csv"
    (confirmed live: "Property,Value" rows including "Issue,<reason name>")
    - lets an uploaded drilldown zip self-identify which reason it belongs
    to instead of requiring the user to label/name each file themselves."""
    log_fn = log_fn or print
    import csv as _csv, zipfile
    try:
        with zipfile.ZipFile(zip_path) as zf:
            if "Metadata.csv" not in zf.namelist():
                return None
            content = zf.read("Metadata.csv").decode("utf-8-sig", errors="replace")
            for row in _csv.reader(content.splitlines()):
                if len(row) >= 2 and row[0].strip().lower() == "issue":
                    return row[1].strip()
    except Exception as e:
        log_fn(f"  [warn] Could not read {os.path.basename(zip_path)}'s Metadata.csv: "
               f"{type(e).__name__}: {e}")
    return None


def _find_reason_row(driver, reason_name):
    """The clickable row for a SPECIFIC, already-known reason name (from
    _read_summary_reasons - the authoritative source), matched by substring
    rather than guessing an unknown label+count text format - far more
    reliable than the earlier label-regex approach since the reason name is
    already known exactly."""
    from selenium.webdriver.common.by import By
    try:
        rows = driver.find_elements(By.CSS_SELECTOR, "tr, [role='row']")
    except Exception:
        rows = []
    for row in rows:
        try:
            text = (row.text or "").strip()
        except Exception:
            continue
        if reason_name in text:
            return row
    return None


def _wait_for_drilldown_table(driver, timeout=10):
    """Poll until the per-URL table (header column data-name="URL") is in
    the DOM - confirmed live this table lags a moment behind the heading/
    breadcrumb after a reason-row click, same SPA-render lag already
    confirmed on the Export control's own data-export-url attribute."""
    from selenium.webdriver.common.by import By
    deadline = time.time() + timeout
    while time.time() < deadline:
        try:
            if driver.find_elements(By.CSS_SELECTOR, "th[data-name='URL']"):
                return True
        except Exception:
            pass
        time.sleep(0.5)
    return False


def _scrape_drilldown_urls(driver, log_fn, debug_label=None, max_pages=20):
    """Read the per-reason URL list DIRECTLY off the rendered drilldown
    table, instead of GSC's Export -> Download CSV mechanism.

    Confirmed live (4 live-debugging rounds against a real GSC account) that
    the Export mechanism is unreliable for repeated exports within one
    browser session: the summary export and the FIRST drilldown export in a
    run succeed every time, but every drilldown export attempted after that
    silently times out with zero error from GSC's own UI - while GSC's
    notification bell (visible in a saved debug screenshot) quietly
    accumulated 70+ "your export is ready" jobs never delivered to this
    browser tab. That points to GSC's export being an async, rate-limited
    job queue past the first request per session, not an instant per-click
    download - no amount of "click it more correctly" fixes that.

    The on-screen table has no such limit: GSC's own "Rows per page"
    control goes up to 500, and its Next-page button is a plain, synchronous,
    unthrottled click - confirmed live via a real drilldown page's saved
    HTML (real <tr data-rowid> rows, each with a
    <td data-string-value="<url>">, plus a <span data-paginate="next">
    button with aria-disabled reflecting whether there's another page)."""
    from selenium.webdriver.common.by import By
    from selenium.common.exceptions import StaleElementReferenceException

    if not _wait_for_drilldown_table(driver, timeout=10):
        log_fn("    [warn] URL table never appeared for this reason.")
        if debug_label:
            _save_debug_artifacts(driver, f"{debug_label}_no_table", log_fn)
        return []

    def _url_table():
        """Confirmed live (a real drilldown page's saved HTML) that GSC
        leaves TWO other tables mounted in the DOM at the same time as the
        real URL table - leftover "Reason/Source/Validation" summary tables
        from earlier in the page. All three use the exact same
        tr[data-rowid]/td[data-string-value] row markup, so an unscoped
        query silently pulled in rows from ALL of them (confirmed live: every
        reason came back with the exact same +12 extra rows over GSC's own
        stated count). Scope everything to the table under the real "URL"
        column header, re-queried fresh each time since it can go stale
        across a pagination click same as everything else in this SPA."""
        try:
            return driver.find_element(By.XPATH, "//th[@data-name='URL']/ancestor::table[1]")
        except Exception:
            return None

    # Bump "Rows per page" to GSC's own max (500) so most reasons finish in
    # a single page - best-effort, falls back to whatever's already set.
    # Scoped to the control nearest (in document order) to the URL table,
    # same reasoning as _url_table() above - the other two leftover tables
    # each carry their own "Rows per page"/pagination controls too.
    try:
        table_el = _url_table()
        if table_el is not None:
            listbox = table_el.find_element(
                By.XPATH, "following::*[@jsname='S4nex' and @aria-label='Number of rows per page'][1]")
            _robust_click(driver, listbox)
            time.sleep(0.5)
            opt500 = driver.find_elements(By.CSS_SELECTOR, "[data-value='500']")
            if opt500:
                _robust_click(driver, opt500[0])
                time.sleep(1.5)
    except Exception:
        pass

    items = []
    seen = set()
    for _page in range(max_pages):
        page_items = []
        for attempt in range(3):
            try:
                table_el = _url_table()
                if table_el is None:
                    break
                page_items = []
                for row in table_el.find_elements(By.CSS_SELECTOR, "tr[data-rowid]"):
                    try:
                        url_val = row.find_element(
                            By.CSS_SELECTOR, "td[data-string-value]").get_attribute("data-string-value")
                    except Exception:
                        continue
                    if not url_val:
                        continue
                    last_crawled = ""
                    try:
                        # The "Last crawled" cell (the URL table's own 2nd
                        # column) carries its value on data-numeric-value as
                        # a raw epoch-ms timestamp AND shows a human date
                        # ("Jul 31, 2026") as its visible text - confirmed
                        # live the visible TEXT is only populated for
                        # whatever's currently scrolled into view (the first
                        # ~10 rows right after selecting "500 rows per page",
                        # since nothing scrolls the long table afterward),
                        # silently leaving every row past that with an empty
                        # Last Crawled column. The data-numeric-value
                        # ATTRIBUTE has no such rendering dependency - read
                        # and format that instead of the rendered text.
                        raw_ms = row.find_element(
                            By.CSS_SELECTOR, "td[data-numeric-value]").get_attribute("data-numeric-value")
                        if raw_ms:
                            last_crawled = datetime.fromtimestamp(int(raw_ms) / 1000).strftime("%b %d, %Y")
                    except Exception:
                        pass
                    page_items.append({"url": url_val, "last_crawled": last_crawled})
                break
            except StaleElementReferenceException:
                time.sleep(0.5)
                continue
        if not page_items:
            break
        new_count = 0
        for item in page_items:
            if item["url"] not in seen:
                seen.add(item["url"])
                items.append(item)
                new_count += 1
        try:
            table_el = _url_table()
            if table_el is None:
                break
            next_btns = table_el.find_elements(
                By.XPATH, "following::*[@data-paginate='next'][1]")
            if not next_btns or next_btns[0].get_attribute("aria-disabled") == "true":
                break
            _robust_click(driver, next_btns[0])
            time.sleep(1.5)
        except StaleElementReferenceException:
            break
        except Exception:
            break
        if new_count == 0:
            # Paginated but got the exact same rows back - stop rather than loop forever.
            break
    return items


def capture_index_coverage_urls(session_id, property_url, email, browser_pref="edge", log_fn=None):
    """{reason_name: [url, ...], ...} for EVERY reason currently showing in
    this property's Page Indexing report - see the module docstring above
    for why this has to be browser-driven rather than an API call, and the
    caveats on exact GSC selectors not being live-confirmed yet.

    Google's 1000-rows-per-reason UI limit is GSC's own limit (same one the
    official Search Console UI itself enforces), not something this adds -
    a reason with more affected pages than that comes back with the first
    1000 GSC's own export gives, same shape as the SE Ranking PDF's own
    100-row cap this app already surfaces honestly elsewhere."""
    if log_fn is None:
        log_fn = print
    import engine
    profile_dir = os.path.join(_sessions_dir(), session_id, "chrome_profile")
    download_dir = tempfile.mkdtemp(prefix="gsc_index_coverage_")

    def _attempt(headless):
        driver = None
        try:
            driver = engine.build_driver(
                profile_dir, proxy=None, headless=headless,
                country="us", extra_extensions=[],
                logger=log_fn, browser_pref=browser_pref,
                use_spawn_and_attach=False,
            )
            # Override the download-block every driver this app builds has by
            # default (engine._block_downloads) - only for this session, only
            # to this fresh temp dir, so GSC's own Export -> CSV can land somewhere.
            try:
                driver.execute_cdp_cmd("Browser.setDownloadBehavior",
                                       {"behavior": "allow", "downloadPath": download_dir})
            except Exception as e:
                log_fn(f"  [warn] could not enable downloads for this session: {e}")

            driver.get("https://search.google.com/search-console")
            time.sleep(3)
            if _looks_like_signin(driver):
                return {"error": "session_expired", "session_id": session_id}

            url = build_gsc_url("index", property_url, email)
            log_fn(f"  Opening Pages (Index Coverage) report: {url}")
            driver.get(url)
            time.sleep(6)
            if _looks_like_signin(driver):
                return {"error": "session_expired", "session_id": session_id}
            if _looks_like_no_access(driver):
                log_fn(f"  [warn] {email} does not have access to {property_url} - skipping.")
                return {"error": "no_access", "session_id": session_id}

            # Step 1: export the SUMMARY - its own "Critical/Non-critical
            # issues.csv" is the authoritative reason list + real per-reason
            # counts (confirmed live), far more reliable than scraping/
            # guessing reason names out of the rendered scorecard/table.
            log_fn("  Exporting the summary (reason list + counts)...")
            summary_zip = _click_export_download_csv(driver, download_dir, log_fn, debug_label="summary",
                                                      expected_scope="index/summary")
            if not summary_zip:
                log_fn("  [warn] Could not export the summary - GSC's UI may have changed.")
                return {"error": "export_failed", "session_id": session_id}
            stated_counts = _read_summary_reasons(summary_zip, log_fn)
            try:
                os.remove(summary_zip)
            except Exception:
                pass
            log_fn(f"  {len(stated_counts)} reason(s) with affected pages: {stated_counts}")
            if not stated_counts:
                log_fn("  [warn] No reasons with affected pages found - either every page is "
                       "healthy/indexed, or GSC's export format changed.")
                return {"reason_urls": {}, "stated_counts": {}, "session_id": session_id}

            # Step 2: reveal the per-reason breakdown table (only rendered
            # after clicking the "Not indexed" scorecard - confirmed live),
            # then click into each KNOWN reason (from step 1) and read its
            # own drilldown table's URL list directly off the page.
            _click_not_indexed_scorecard(driver, log_fn)

            reason_urls = {}
            for reason_name, stated_count in stated_counts.items():
                log_fn(f"  Reading '{reason_name}' ({stated_count} affected page(s))...")
                try:
                    row = _find_reason_row(driver, reason_name)
                    if not row:
                        log_fn(f"    [warn] Could not find a clickable row for '{reason_name}' - skipping.")
                        continue
                    _robust_click(driver, row)
                    time.sleep(3)
                    if _looks_like_signin(driver):
                        log_fn(f"    [warn] bounced to sign-in opening '{reason_name}' - skipping.")
                        continue
                    # Confirm the click actually navigated to this reason's own
                    # drilldown page (breadcrumb heading = the reason name) -
                    # a stale/unmatched heading means the click didn't actually
                    # navigate anywhere, still showing the previous page.
                    try:
                        heading = driver.find_element(
                            "xpath", "//span[@role='heading' and @aria-level='1']").text.strip()
                    except Exception:
                        heading = None
                    if heading and heading != reason_name:
                        log_fn(f"    [warn] Clicking '{reason_name}' didn't navigate to its own page "
                               f"(still showing '{heading}') - skipping.")
                        _save_debug_artifacts(driver, f"{reason_name}_no_navigation", log_fn)
                        continue
                    # Read the URL list DIRECTLY off the rendered table rather
                    # than GSC's Export -> Download CSV mechanism - confirmed
                    # live across 4 debugging rounds that the export mechanism
                    # only reliably delivers the summary export plus the FIRST
                    # drilldown export per browser session; every one after
                    # that silently times out while GSC's own notification
                    # bell quietly piles up "export ready" jobs never
                    # delivered to this tab (an async, rate-limited queue,
                    # not an instant per-click download). The on-screen table
                    # has no such limit - see _scrape_drilldown_urls().
                    urls = _scrape_drilldown_urls(driver, log_fn, debug_label=reason_name)
                    if not urls:
                        log_fn(f"    [warn] No URLs read from the table for '{reason_name}'.")
                        continue
                    log_fn(f"    {len(urls)}/{stated_count} URL(s) read for '{reason_name}'"
                           + ("" if len(urls) >= stated_count else " - GSC's own export didn't "
                              "return them all (its own 1000-row cap, or a smaller partial export)."))
                    if urls:
                        reason_urls[reason_name] = urls
                except Exception as e:
                    log_fn(f"    [warn] '{reason_name}' export failed: {type(e).__name__}: {e}")
                finally:
                    # Back to the summary, re-expand the breakdown table, for the next reason.
                    try:
                        driver.get(url)
                        time.sleep(4)
                        _click_not_indexed_scorecard(driver, log_fn)
                    except Exception:
                        pass

            # Step 3: the "Indexed pages" list itself - real, Google-confirmed-
            # live URLs, used as an EXTRA candidate pool (alongside the
            # sitemap) for 404/broken-URL redirect suggestions. Same click-
            # then-scrape mechanism as a regular reason, just off the
            # "Indexed" scorecard instead of "Not indexed" - not required for
            # the report itself, so a failure here just means redirect
            # suggestions fall back to sitemap-only, same as before this
            # existed.
            indexed_urls = []
            try:
                # A real, direct link GSC's own "View data about indexed
                # pages" button points to (confirmed live via a saved debug
                # HTML dump) - clicking the "Indexed" scorecard chip itself
                # does NOT navigate anywhere (unlike "Not indexed", which
                # reveals an inline breakdown table on the same page); this
                # URL is the actual way to reach the Indexed-pages drilldown,
                # so navigate straight to it instead of clicking anything.
                indexed_url = build_gsc_url("index/drilldown", property_url) + "&pages=ALL_URLS"
                driver.get(indexed_url)
                time.sleep(4)
                if not _looks_like_signin(driver):
                    indexed_urls = _scrape_drilldown_urls(driver, log_fn, debug_label="Indexed pages")
                    log_fn(f"  {len(indexed_urls)} indexed page URL(s) read (extra redirect-target "
                           f"candidates alongside the sitemap).")
            except Exception as e:
                log_fn(f"  [warn] Could not read the Indexed pages list: {e} "
                       f"(redirect suggestions will use the sitemap only).")

            return {"reason_urls": reason_urls, "stated_counts": stated_counts,
                    "indexed_urls": indexed_urls, "session_id": session_id}
        except Exception as e:
            log_fn(f"  Index coverage capture error ({'headless' if headless else 'visible'}): {e}")
            return {"error": str(e)}
        finally:
            if driver:
                try:
                    driver.quit()
                except Exception:
                    pass
            try:
                import shutil
                shutil.rmtree(download_dir, ignore_errors=True)
            except Exception:
                pass

    lock = _profile_lock(profile_dir)
    acquired = lock.acquire(timeout=180)
    if not acquired:
        log_fn("  Another capture is using this Google session - timed out waiting.")
        return {"error": "session_busy", "session_id": session_id}
    try:
        result = _attempt(headless=True)
        if isinstance(result, dict) and result.get("error") == "session_expired":
            log_fn("  Headless GSC session bounced to login - retrying in a visible window...")
            result = _attempt(headless=False)
        _trim_session_cache(profile_dir)
        return result
    finally:
        lock.release()


# ---------------------------------------------------------------------------
# Submit for Indexing - browser-based fallback for once a user's shared-pool
# daily cap (see the VPS indexing_service) is used up. Google's real Search
# Console UI has its own unofficial ~10-15/day "Request Indexing" limit per
# property, so this is tracked here PER DOMAIN (matching how Google actually
# throttles it) and reset daily. Uses the exact same GSC Browser Session
# mechanism as Manual Actions/Security Issues capture above - a real, visible,
# Selenium-launched browser where the user does their own Google login; no
# automation of Google's login/credential entry, only navigating pages after
# the human is already signed in.
# ---------------------------------------------------------------------------
FALLBACK_DAILY_CAP_PER_DOMAIN = 10

# "Test Live URL" turns out to have its own, separate, much higher daily
# limit from "Request Indexing" - NOT the same quota (corrected after
# initially, wrongly, assuming they were shared - see
# test_live_url_via_session's docstring). Community-reported figure
# (Search Central Community / r/TechSEO), not an official Google number,
# so kept conservative rather than pushed to the reported ceiling.
LIVE_TEST_DAILY_CAP_PER_DOMAIN = 50


def _usage_state_path(filename):
    return os.path.join(os.path.dirname(_sessions_dir()), filename)


def _load_usage_state(filename):
    p = _usage_state_path(filename)
    today = datetime.now().strftime("%Y-%m-%d")
    try:
        if os.path.exists(p):
            with open(p, "r", encoding="utf-8") as f:
                state = json.load(f)
            if state.get("date") == today:
                return state
    except Exception:
        pass
    return {"date": today, "accounts": {}}


def _save_usage_state(filename, state):
    p = _usage_state_path(filename)
    os.makedirs(os.path.dirname(p), exist_ok=True)
    with open(p, "w", encoding="utf-8") as f:
        json.dump(state, f, indent=2)


def _indexing_fallback_state_path():
    return _usage_state_path("indexing_fallback_usage.json")


def _load_indexing_fallback_state():
    return _load_usage_state("indexing_fallback_usage.json")


def _save_indexing_fallback_state(state):
    _save_usage_state("indexing_fallback_usage.json", state)


def indexing_fallback_remaining(domain):
    """How many more Request-Indexing clicks this DOMAIN has left today
    (Google throttles the URL Inspection 'Request Indexing' per property)."""
    state = _load_indexing_fallback_state()
    used = state.get("accounts", {}).get((domain or "").lower(), 0)
    return max(0, FALLBACK_DAILY_CAP_PER_DOMAIN - used)


def _record_indexing_fallback_use(domain, n=1):
    state = _load_indexing_fallback_state()
    key = (domain or "").lower()
    accounts = state.setdefault("accounts", {})
    accounts[key] = accounts.get(key, 0) + n
    _save_indexing_fallback_state(state)


def live_test_remaining(domain):
    """How many more "Test Live URL" clicks this DOMAIN has left today -
    tracked independently of Request Indexing's own allowance (separate
    Google-side quota, see LIVE_TEST_DAILY_CAP_PER_DOMAIN above)."""
    state = _load_usage_state("live_test_usage.json")
    used = state.get("accounts", {}).get((domain or "").lower(), 0)
    return max(0, LIVE_TEST_DAILY_CAP_PER_DOMAIN - used)


def _record_live_test_use(domain, n=1):
    state = _load_usage_state("live_test_usage.json")
    key = (domain or "").lower()
    accounts = state.setdefault("accounts", {})
    accounts[key] = accounts.get(key, 0) + n
    _save_usage_state("live_test_usage.json", state)


_INDEXING_QUOTA_MARKERS = (
    "exceeded your quota", "reached your quota", "quota for url",
    "try again in 24 hours", "try again later",
)
_INDEXING_SUCCESS_MARKERS = (
    # "url is on google" removed (2026-10-08, confirmed real bug) - that text
    # is the PRE-EXISTING URL Inspection result card's own wording, which
    # stays on screen unchanged throughout the "Testing if live URL can be
    # indexed" modal regardless of the new request's actual outcome - not
    # something that only appears once a fresh request genuinely succeeds.
    "indexing request", "already indexed", "request received", "we'll let you know",
)


def request_indexing_via_session(session_id, property_url, email, urls,
                                  domain=None, browser_pref="edge", log_fn=None,
                                  screenshot_dir=None, on_result=None, stop_event=None):
    """Click "Request Indexing" in the real GSC URL Inspection UI for each
    URL, via an already-logged-in GSC Browser Session. Stops early (without
    burning the rest of the day's clicks) if either this domain's own
    local 10/day tracker or Google's own quota message is hit. Returns a
    list of {"url", "ok", "message"} dicts, one per URL passed in (URLs
    beyond whichever cap is hit first are marked, not silently dropped) -
    each dict also gets a "screenshot" key (local PNG path) when
    screenshot_dir is given and that URL's request actually succeeded, a
    real capture of GSC's own "Indexing requested" confirmation as proof the
    submission genuinely went through.

    Deliberately never routes through a proxy - this drives an already
    logged-in, local Google account session, and suddenly changing its exit
    IP via proxy risks tripping Google's own "unusual activity" challenges
    rather than helping anything (confirmed team call: no proxy makes sense
    here, unlike the unauthenticated Wayback submission path)."""
    if log_fn is None:
        log_fn = print
    # Cap is per DOMAIN (how Google throttles it); fall back to the account
    # email as the key only if no domain was supplied, to stay backward safe.
    track_key = (domain or email or "")
    results = []
    remaining = indexing_fallback_remaining(track_key)
    if remaining <= 0:
        log_fn(f"  {domain or email}: today's Request Indexing allowance (10/day per domain) is already used.")
        return [{"url": u, "ok": False, "message": "domain_daily_cap_reached"} for u in urls]

    to_attempt = urls[:remaining]
    skipped = urls[remaining:]

    import engine
    from selenium.webdriver.common.by import By
    from selenium.webdriver.common.keys import Keys
    profile_dir = os.path.join(_sessions_dir(), session_id, "chrome_profile")
    lock = _profile_lock(profile_dir)
    acquired = lock.acquire(timeout=180)
    if not acquired:
        log_fn("  Another capture is using this Google session - timed out waiting.")
        return [{"url": u, "ok": False, "message": "session_busy"} for u in urls]

    driver = None
    quota_hit = False
    try:
        driver = engine.build_driver(
            profile_dir, proxy=None, headless=False,
            country="us", extra_extensions=[],
            logger=log_fn, browser_pref=browser_pref,
            use_spawn_and_attach=False,
        )
        driver.get("https://search.google.com/search-console")
        time.sleep(3)
        cur = (driver.current_url or "").lower()
        if "accounts.google.com" in cur or "/signin" in cur or "servicelogin" in cur:
            log_fn(f"  {email}: session needs re-login in GSC Browser Sessions.")
            return [{"url": u, "ok": False, "message": "session_expired"} for u in urls] \
                + [{"url": u, "ok": False, "message": "skipped_daily_cap"} for u in skipped]

        base_inspect_url = build_gsc_url("inspect", property_url)

        def _find_inspect_searchbox():
            """The 'Inspect any URL in...' search box in GSC's own persistent
            header - confirmed live this is the ONLY real way to reach a
            specific URL's inspection page. The "id" query param on
            /search-console/inspect?...&id=<value> is an OPAQUE INTERNAL
            TOKEN Google generates server-side once an inspection actually
            runs (e.g. id=LjS6-O7Wd4wMCl205YeevA) - NOT the target URL.
            Directly building &id=<url-encoded target URL> (what this used
            to do) 404s immediately, confirmed live via a real user report
            with the exact broken URL and Google's own 404 page - meaning
            every Request Indexing fallback attempt was silently failing at
            the very first navigation, before any of the polling/quota
            detection below ever had a chance to run."""
            try:
                return driver.execute_script(
                    "var els=document.querySelectorAll('input');"
                    "for(var i=0;i<els.length;i++){"
                    "var ph=(els[i].getAttribute('placeholder')||'').toLowerCase();"
                    "var al=(els[i].getAttribute('aria-label')||'').toLowerCase();"
                    "if(ph.indexOf('inspect any url')>-1||al.indexOf('inspect any url')>-1){return els[i];}}"
                    "return null;")
            except Exception:
                return None

        for url in to_attempt:
            if stop_event and stop_event.is_set():
                results.append({"url": url, "ok": False, "message": "stopped"})
                if on_result:
                    on_result(results[-1])
                continue
            if quota_hit:
                results.append({"url": url, "ok": False, "message": "google_quota_exceeded"})
                if on_result:
                    on_result(results[-1])
                continue
            try:
                driver.get(base_inspect_url)
                box = None
                for _ in range(8):
                    box = _find_inspect_searchbox()
                    if box:
                        break
                    time.sleep(1)
                if not box:
                    results.append({"url": url, "ok": False, "message":
                        "Could not find GSC's own 'Inspect any URL' search box - Google may have "
                        "changed the page layout, or the session needs re-login."})
                    if on_result: on_result(results[-1])
                    continue
                try:
                    box.click()
                    box.send_keys(Keys.CONTROL, "a")
                    box.send_keys(url)
                    box.send_keys(Keys.RETURN)
                except Exception as e:
                    results.append({"url": url, "ok": False, "message": f"could not type into search box: {e}"})
                    if on_result: on_result(results[-1])
                    continue
                # URL Inspection pulls live data from the Google index (routinely
                # 10-30s); the "Request indexing" control only renders once that
                # finishes. Poll up to ~48s instead of a fixed 6s sleep, bailing early
                # on quota / no-access / URL-not-on-property. The old fixed sleep +
                # exact-text-node XPath was why the button read as "not found" even
                # when the account genuinely had access to the property.
                _FIND_BTN_JS = ("var els=document.querySelectorAll("
                                "'span[role=\"button\"],div[role=\"button\"],button,a');"
                                "for(var i=0;i<els.length;i++){var t=(els[i].innerText||'')"
                                ".trim().toLowerCase();"
                                "if(t.indexOf('request indexing')>-1 && t.length<=30){return els[i];}}"
                                "return null;")
                btn = None
                state = None   # quota | no_access | not_on_property
                body_text = ""
                waited = 0
                while waited < 48:
                    time.sleep(3); waited += 3
                    try:
                        body_text = driver.find_element(By.TAG_NAME, "body").text.lower()
                    except Exception:
                        body_text = ""
                    if any(m in body_text for m in _INDEXING_QUOTA_MARKERS):
                        state = "quota"; break
                    if ("not on property" in body_text or "not on the property" in body_text
                            or "url is not part of" in body_text or "isn't on this property" in body_text):
                        state = "not_on_property"; break
                    if ("verify ownership" in body_text or "you don't have access" in body_text
                            or "you do not have access" in body_text
                            or "choose a property" in body_text
                            or "select a property to continue" in body_text):
                        state = "no_access"; break
                    try:
                        btn = driver.execute_script(_FIND_BTN_JS)
                    except Exception:
                        btn = None
                    if btn:
                        break
                if state == "quota":
                    log_fn(f"  {email}: Google's own daily Request Indexing quota is exhausted.")
                    results.append({"url": url, "ok": False, "message": "google_quota_exceeded"})
                    if on_result: on_result(results[-1])
                    quota_hit = True
                    continue
                if state == "not_on_property":
                    results.append({"url": url, "ok": False, "message":
                        "URL is not on the chosen property - the account's property is a different "
                        "variant (non-www vs www, http vs https, or sc-domain vs URL-prefix). Pick or "
                        "verify the exact property that covers this URL."})
                    if on_result: on_result(results[-1])
                    continue
                if state == "no_access":
                    results.append({"url": url, "ok": False, "message":
                        "This account is not a verified user of this property in Search Console - "
                        "Request Indexing only works for properties the account has access to."})
                    if on_result: on_result(results[-1])
                    continue
                if not btn:
                    results.append({"url": url, "ok": False, "message":
                        "Request Indexing control did not appear within 48s - URL Inspection may still "
                        "have been loading, the session may need re-login (Google Accounts tab), or "
                        "Google changed the button layout."})
                    if on_result: on_result(results[-1])
                    continue
                try:
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
                except Exception:
                    pass
                try:
                    btn.click()
                except Exception:
                    try:
                        driver.execute_script("arguments[0].click();", btn)
                    except Exception:
                        pass
                _record_indexing_fallback_use(track_key)
                # The request runs a live indexability test (~30-90s) before confirming;
                # poll for the confirmation / quota text rather than a fixed 5s sleep
                # that reported "unconfirmed" for requests that did go through.
                # Confirmed live: GSC's own "Testing if live URL can be indexed"
                # modal explicitly says "this might take a minute or two" (up to
                # ~120s) - the old 90s cap could time out just short of a real
                # confirmation, wrongly falling back to "submitted, not
                # confirmed" for a request that was actually still succeeding.
                #
                # Confirmed real bug (2026-10-08, caught via a user screenshot):
                # one of the success markers ("url is on google") is ALSO the
                # text shown in the PRE-EXISTING URL Inspection result card,
                # which stays visible on screen right alongside the "Testing if
                # live URL can be indexed" modal - not something that only
                # appears once the NEW request actually finishes. The very
                # first poll (~5s in) was matching that leftover text and
                # declaring success while the real test was still running in
                # the background, moving to the next URL far too early. Now
                # requires the "Testing..." modal to have actually CLOSED
                # before trusting any success/quota marker at all.
                TESTING_MODAL_TEXT = "testing if live url can be indexed"
                done = False
                cwaited = 0
                while cwaited < 150:
                    time.sleep(5); cwaited += 5
                    try:
                        confirm_text = driver.find_element(By.TAG_NAME, "body").text.lower()
                    except Exception:
                        confirm_text = ""
                    if TESTING_MODAL_TEXT in confirm_text:
                        continue   # still running - ignore any text on the page until this closes
                    if any(m in confirm_text for m in _INDEXING_QUOTA_MARKERS):
                        log_fn(f"  {email}: Google's own daily Request Indexing quota is exhausted.")
                        results.append({"url": url, "ok": False, "message": "google_quota_exceeded"})
                        if on_result: on_result(results[-1])
                        quota_hit = True; done = True; break
                    if any(m in confirm_text for m in _INDEXING_SUCCESS_MARKERS):
                        entry = {"url": url, "ok": True, "message": "requested"}
                        if screenshot_dir:
                            try:
                                os.makedirs(screenshot_dir, exist_ok=True)
                                safe_url = re.sub(r"[^a-zA-Z0-9]+", "_", url)[:80].strip("_")
                                ss_path = os.path.join(
                                    screenshot_dir,
                                    f"{(domain or email or 'indexing')}_requestindexing_{safe_url}_"
                                    f"{datetime.now().strftime('%Y%m%d_%H%M%S')}.png")
                                driver.save_screenshot(ss_path)
                                entry["screenshot"] = ss_path
                            except Exception as e:
                                log_fn(f"  [warn] could not capture confirmation screenshot: {e}")
                        results.append(entry)
                        if on_result: on_result(results[-1])
                        done = True; break
                if not done:
                    results.append({"url": url, "ok": True, "message":
                        "requested (submitted - confirmation not detected, verify manually)"})
                    if on_result: on_result(results[-1])
            except Exception as e:
                results.append({"url": url, "ok": False, "message": str(e)[:200]})
                if on_result: on_result(results[-1])
        _trim_session_cache(profile_dir)
    except Exception as e:
        log_fn(f"  Indexing fallback error: {e}")
        for url in to_attempt[len(results):]:
            results.append({"url": url, "ok": False, "message": str(e)[:200]})
    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass
        lock.release()

    for url in skipped:
        results.append({"url": url, "ok": False, "message": "skipped_daily_cap"})
    return results


_LIVE_TEST_INDEXABLE_MARKER = "url is available to google"
_LIVE_TEST_NOT_INDEXABLE_MARKER = "url is not available to google"
# Checked in this order (first match wins) against the live-test result
# panel's text, so the surfaced "reason" is Google's own wording for why a
# page can't be indexed rather than a vague generic failure.
_LIVE_TEST_REASON_MARKERS = (
    "blocked by robots.txt", "blocked due to unauthorized request (401)",
    "blocked due to access forbidden (403)", "blocked due to other 4xx issue",
    "server error (5xx)", "redirect error", "page with redirect",
    "not found (404)", "soft 404", "crawl anomaly", "crawled - currently not indexed",
    "discovered - currently not indexed", "duplicate without user-selected canonical",
    "duplicate, google chose different canonical than user",
    "alternate page with proper canonical tag", "excluded by 'noindex' tag",
    "excluded by noindex tag", "blocked by page removal tool",
)


def test_live_url_via_session(session_id, property_url, email, urls,
                               domain=None, browser_pref="edge", log_fn=None,
                               screenshot_dir=None, stop_event=None, on_result=None):
    """Click "Test Live URL" (NOT "Request Indexing") in the real GSC URL
    Inspection UI for each URL, via an already-logged-in GSC Browser
    Session - a separate action from request_indexing_via_session, kept
    distinct per the team's own request: a way to batch-check real
    indexability/errors (robots.txt blocks, 404s, 5xx, redirects, noindex,
    etc.) without submitting anything for indexing.

    "Test Live URL" has its OWN daily quota, separate from and much higher
    than "Request Indexing"'s (community-reported ~50/day vs ~10-12/day per
    property) - tracked here via live_test_remaining/_record_live_test_use,
    its own counter independent of request_indexing_via_session's.

    Returns a list of {"url", "ok", "indexable", "reason", "message"} dicts,
    one per URL passed in - "ok" means the tool itself ran without error,
    "indexable" is True/False/None (None = live test ran but the verdict
    text wasn't recognized - check the screenshot), "reason" is Google's own
    wording for why a page isn't indexable (empty when indexable or
    unknown). Each dict also gets a "screenshot" key (local PNG path) when
    screenshot_dir is given, captured for EVERY attempt (not just
    failures/successes) since the result panel's exact wording can vary and
    a screenshot is the reliable fallback to actually see what GSC said.

    stop_event: an optional threading.Event - checked before each URL and
    periodically inside the 48s/150s wait loops, so a caller running this in
    a background thread can actually cancel a run in progress instead of
    just not seeing the final results (a batch of 20 URLs at up to ~2min
    each can run 40+ minutes with nothing else to interrupt it).
    on_result: optional callback(result_dict) invoked right after each URL's
    result is finalized, so a caller can mirror live per-URL progress into
    its own UI-facing state instead of only getting the full list at the
    end."""
    if log_fn is None:
        log_fn = print

    def _emit(d):
        results.append(d)
        if on_result:
            try:
                on_result(d)
            except Exception:
                pass
        return d

    track_key = (domain or email or "")
    results = []
    remaining = live_test_remaining(track_key)
    if remaining <= 0:
        log_fn(f"  {domain or email}: today's Test Live URL allowance "
               f"({LIVE_TEST_DAILY_CAP_PER_DOMAIN}/day per domain) is already used.")
        return [{"url": u, "ok": False, "indexable": None, "reason": "",
                 "message": "domain_daily_cap_reached"} for u in urls]

    to_attempt = urls[:remaining]
    skipped = urls[remaining:]

    import engine
    from selenium.webdriver.common.by import By
    from selenium.webdriver.common.keys import Keys
    profile_dir = os.path.join(_sessions_dir(), session_id, "chrome_profile")
    lock = _profile_lock(profile_dir)
    acquired = lock.acquire(timeout=180)
    if not acquired:
        log_fn("  Another capture is using this Google session - timed out waiting.")
        return [{"url": u, "ok": False, "indexable": None, "reason": "",
                 "message": "session_busy"} for u in urls]

    driver = None
    quota_hit = False
    try:
        driver = engine.build_driver(
            profile_dir, proxy=None, headless=False,
            country="us", extra_extensions=[],
            logger=log_fn, browser_pref=browser_pref,
            use_spawn_and_attach=False,
        )
        driver.get("https://search.google.com/search-console")
        time.sleep(3)
        cur = (driver.current_url or "").lower()
        if "accounts.google.com" in cur or "/signin" in cur or "servicelogin" in cur:
            log_fn(f"  {email}: session needs re-login in GSC Browser Sessions.")
            return [{"url": u, "ok": False, "indexable": None, "reason": "",
                     "message": "session_expired"} for u in urls] \
                + [{"url": u, "ok": False, "indexable": None, "reason": "",
                    "message": "skipped_daily_cap"} for u in skipped]

        base_inspect_url = build_gsc_url("inspect", property_url)

        def _find_inspect_searchbox():
            try:
                return driver.execute_script(
                    "var els=document.querySelectorAll('input');"
                    "for(var i=0;i<els.length;i++){"
                    "var ph=(els[i].getAttribute('placeholder')||'').toLowerCase();"
                    "var al=(els[i].getAttribute('aria-label')||'').toLowerCase();"
                    "if(ph.indexOf('inspect any url')>-1||al.indexOf('inspect any url')>-1){return els[i];}}"
                    "return null;")
            except Exception:
                return None

        def _find_test_live_url_button():
            try:
                return driver.execute_script(
                    "var els=document.querySelectorAll("
                    "'span[role=\"button\"],div[role=\"button\"],button,a');"
                    "for(var i=0;i<els.length;i++){var t=(els[i].innerText||'')"
                    ".trim().toLowerCase();"
                    "if(t.indexOf('test live url')>-1 && t.length<=25){return els[i];}}"
                    "return null;")
            except Exception:
                return None

        def _screenshot(url, tag):
            if not screenshot_dir:
                return None
            try:
                os.makedirs(screenshot_dir, exist_ok=True)
                safe_url = re.sub(r"[^a-zA-Z0-9]+", "_", url)[:80].strip("_")
                ss_path = os.path.join(
                    screenshot_dir,
                    f"{(domain or email or 'livetest')}_livetest_{tag}_{safe_url}_"
                    f"{datetime.now().strftime('%Y%m%d_%H%M%S')}.png")
                driver.save_screenshot(ss_path)
                return ss_path
            except Exception as e:
                log_fn(f"  [warn] could not capture live-test screenshot: {e}")
                return None

        for url in to_attempt:
            if stop_event is not None and stop_event.is_set():
                break
            if quota_hit:
                _emit({"url": url, "ok": False, "indexable": None, "reason": "",
                                 "message": "google_quota_exceeded"})
                continue
            try:
                driver.get(base_inspect_url)
                box = None
                for _ in range(8):
                    box = _find_inspect_searchbox()
                    if box:
                        break
                    time.sleep(1)
                if not box:
                    _emit({"url": url, "ok": False, "indexable": None, "reason": "",
                        "message": "Could not find GSC's own 'Inspect any URL' search box - Google may have "
                        "changed the page layout, or the session needs re-login."})
                    continue
                try:
                    box.click()
                    box.send_keys(Keys.CONTROL, "a")
                    box.send_keys(url)
                    box.send_keys(Keys.RETURN)
                except Exception as e:
                    _emit({"url": url, "ok": False, "indexable": None, "reason": "",
                                     "message": f"could not type into search box: {e}"})
                    continue

                # Same reasoning as request_indexing_via_session: the "Test Live
                # URL" control only renders once URL Inspection's initial
                # (cached) lookup finishes, so poll instead of a fixed sleep.
                btn = None
                state = None
                body_text = ""
                waited = 0
                while waited < 48:
                    if stop_event is not None and stop_event.is_set():
                        break
                    time.sleep(3); waited += 3
                    try:
                        body_text = driver.find_element(By.TAG_NAME, "body").text.lower()
                    except Exception:
                        body_text = ""
                    if any(m in body_text for m in _INDEXING_QUOTA_MARKERS):
                        state = "quota"; break
                    if ("not on property" in body_text or "not on the property" in body_text
                            or "url is not part of" in body_text or "isn't on this property" in body_text):
                        state = "not_on_property"; break
                    if ("verify ownership" in body_text or "you don't have access" in body_text
                            or "you do not have access" in body_text
                            or "choose a property" in body_text
                            or "select a property to continue" in body_text):
                        state = "no_access"; break
                    try:
                        btn = _find_test_live_url_button()
                    except Exception:
                        btn = None
                    if btn:
                        break
                if stop_event is not None and stop_event.is_set():
                    break
                if state == "quota":
                    log_fn(f"  {email}: Google's own daily URL Inspection quota is exhausted.")
                    _emit({"url": url, "ok": False, "indexable": None, "reason": "",
                                     "message": "google_quota_exceeded"})
                    quota_hit = True
                    continue
                if state == "not_on_property":
                    _emit({"url": url, "ok": False, "indexable": None, "reason": "",
                        "message": "URL is not on the chosen property - the account's property is a different "
                        "variant (non-www vs www, http vs https, or sc-domain vs URL-prefix). Pick or "
                        "verify the exact property that covers this URL."})
                    continue
                if state == "no_access":
                    _emit({"url": url, "ok": False, "indexable": None, "reason": "",
                        "message": "This account is not a verified user of this property in Search Console - "
                        "Test Live URL only works for properties the account has access to."})
                    continue
                if not btn:
                    _emit({"url": url, "ok": False, "indexable": None, "reason": "",
                        "message": "Test Live URL control did not appear within 48s - URL Inspection may still "
                        "have been loading, the session may need re-login (Google Accounts tab), or "
                        "Google changed the button layout."})
                    continue
                try:
                    driver.execute_script("arguments[0].scrollIntoView({block:'center'});", btn)
                except Exception:
                    pass
                try:
                    btn.click()
                except Exception:
                    try:
                        driver.execute_script("arguments[0].click();", btn)
                    except Exception:
                        pass
                _record_live_test_use(track_key)

                # Same "Testing..." modal request_indexing_via_session waits on -
                # Google runs the live fetch/render behind this same modal for
                # both actions, so the same "don't trust stale leftover text
                # until it closes" guard applies here.
                TESTING_MODAL_TEXT = "testing if live url can be indexed"
                done = False
                stopped = False
                cwaited = 0
                verdict_text = ""
                while cwaited < 150:
                    if stop_event is not None and stop_event.is_set():
                        stopped = True
                        break
                    time.sleep(5); cwaited += 5
                    try:
                        verdict_text = driver.find_element(By.TAG_NAME, "body").text.lower()
                    except Exception:
                        verdict_text = ""
                    if TESTING_MODAL_TEXT in verdict_text:
                        continue
                    if any(m in verdict_text for m in _INDEXING_QUOTA_MARKERS):
                        log_fn(f"  {email}: Google's own daily URL Inspection quota is exhausted.")
                        _emit({"url": url, "ok": False, "indexable": None, "reason": "",
                                         "message": "google_quota_exceeded"})
                        quota_hit = True; done = True; break
                    if (_LIVE_TEST_INDEXABLE_MARKER in verdict_text
                            or _LIVE_TEST_NOT_INDEXABLE_MARKER in verdict_text):
                        done = True
                        break
                if stopped:
                    # The click already happened (counted against quota) -
                    # still record it, with a screenshot, rather than
                    # silently dropping a result the user already paid
                    # quota for.
                    _emit({"url": url, "ok": True, "indexable": None, "reason": "",
                        "message": "stopped by user before the verdict was confirmed - check screenshot",
                        "screenshot": _screenshot(url, "stopped")})
                    break
                if not done:
                    # Verdict text never showed up in 150s - still record what
                    # ran, with a screenshot as the fallback evidence.
                    _emit({"url": url, "ok": True, "indexable": None, "reason": "",
                        "message": "live test ran - verdict text not detected within 150s, check screenshot",
                        "screenshot": _screenshot(url, "unknown")})
                    continue
                if quota_hit:
                    continue
                indexable = _LIVE_TEST_INDEXABLE_MARKER in verdict_text and \
                    _LIVE_TEST_NOT_INDEXABLE_MARKER not in verdict_text
                reason = ""
                if not indexable:
                    reason = next((m for m in _LIVE_TEST_REASON_MARKERS if m in verdict_text), "")
                _emit({
                    "url": url, "ok": True, "indexable": indexable,
                    "reason": reason,
                    "message": "indexable" if indexable else (reason or "not indexable - see screenshot"),
                    "screenshot": _screenshot(url, "ok" if indexable else "error"),
                })
            except Exception as e:
                _emit({"url": url, "ok": False, "indexable": None, "reason": "",
                                 "message": str(e)[:200]})
        _trim_session_cache(profile_dir)
    except Exception as e:
        log_fn(f"  Live test error: {e}")
        for url in to_attempt[len(results):]:
            _emit({"url": url, "ok": False, "indexable": None, "reason": "",
                             "message": str(e)[:200]})
    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass
        lock.release()

    for url in skipped:
        _emit({"url": url, "ok": False, "indexable": None, "reason": "",
                         "message": "skipped_daily_cap"})
    return results


# ---------------------------------------------------------------------------
# Bulk-add a new user (typically an Indexing API pool service account) as
# Owner across many properties, via a GSC Browser Session already logged in
# as an account that's ALREADY an Owner on those properties - Google only
# lets an existing Owner grant Owner access to someone else, there's no way
# around that. Superadmin-only in the desktop app (see web_app_batch.py) -
# granting Owner access is a materially more consequential action than
# submitting a URL for indexing.
#
# NOTE: the exact click targets on GSC's real Users & Permissions page are
# best-effort text-matching (same resilient pattern as
# request_indexing_via_session above), not verified against the live page
# from here - the first real run may need one round of selector adjustment
# if Google's UI text doesn't match what's guessed below.
# ---------------------------------------------------------------------------
def add_owner_to_property(driver, property_url, new_user_email, log_fn=None):
    """Add new_user_email as Owner on property_url, using the driver's
    current (already GSC-logged-in) session. Returns (ok, message)."""
    from selenium.webdriver.common.by import By
    from selenium.webdriver.common.keys import Keys
    if log_fn is None:
        log_fn = print
    try:
        driver.get(build_gsc_url("users", property_url))
        time.sleep(4)
        body_text = driver.find_element(By.TAG_NAME, "body").text.lower()
        if "accounts.google.com" in (driver.current_url or "").lower():
            return False, "session_expired"
        if new_user_email.lower() in body_text:
            return True, "already_a_user"

        add_btn = None
        for el in driver.find_elements(
            By.XPATH,
            "//*[normalize-space(text())='Add user' or normalize-space(text())='ADD USER' "
            "or normalize-space(text())='Add User']"
        ):
            add_btn = el
            break
        if not add_btn:
            return False, "add_user_button_not_found"
        add_btn.click()
        time.sleep(1.5)

        email_field = None
        for el in driver.find_elements(By.CSS_SELECTOR, "input[type='email'], input[type='text']"):
            try:
                if el.is_displayed():
                    email_field = el
                    break
            except Exception:
                continue
        if not email_field:
            return False, "email_field_not_found"
        email_field.click()
        email_field.send_keys(new_user_email)
        time.sleep(0.5)

        owner_radio = None
        for el in driver.find_elements(
            By.XPATH, "//*[normalize-space(text())='Owner' or normalize-space(text())='Full']"
        ):
            if el.text.strip().lower() == "owner":
                owner_radio = el
                break
        if owner_radio:
            try:
                owner_radio.click()
            except Exception:
                pass
        time.sleep(0.5)

        submit_btn = None
        for el in driver.find_elements(
            By.XPATH, "//*[normalize-space(text())='Add' or normalize-space(text())='ADD']"
        ):
            submit_btn = el
            break
        if submit_btn:
            submit_btn.click()
        else:
            email_field.send_keys(Keys.ENTER)
        time.sleep(3)

        confirm_text = driver.find_element(By.TAG_NAME, "body").text.lower()
        if new_user_email.lower() in confirm_text:
            return True, "added"
        return True, "added (unconfirmed - check manually)"
    except Exception as e:
        return False, str(e)[:200]


def bulk_add_owner(session_id, property_urls, new_user_email, browser_pref="edge", log_fn=None):
    """add_owner_to_property() for many properties, reusing ONE browser
    session/launch. Returns a list of {"property", "ok", "message"} dicts."""
    if log_fn is None:
        log_fn = print
    results = []
    profile_dir = os.path.join(_sessions_dir(), session_id, "chrome_profile")
    lock = _profile_lock(profile_dir)
    acquired = lock.acquire(timeout=180)
    if not acquired:
        log_fn("  Another capture is using this Google session - timed out waiting.")
        return [{"property": p, "ok": False, "message": "session_busy"} for p in property_urls]

    import engine
    driver = None
    try:
        driver = engine.build_driver(
            profile_dir, proxy=None, headless=False,
            country="us", extra_extensions=[],
            logger=log_fn, browser_pref=browser_pref,
            use_spawn_and_attach=False,
        )
        driver.get("https://search.google.com/search-console")
        time.sleep(3)
        cur = (driver.current_url or "").lower()
        if "accounts.google.com" in cur or "/signin" in cur or "servicelogin" in cur:
            log_fn("  Session needs re-login in GSC Browser Sessions.")
            return [{"property": p, "ok": False, "message": "session_expired"} for p in property_urls]

        for prop in property_urls:
            log_fn(f"  Adding {new_user_email} as Owner on {prop}...")
            ok, message = add_owner_to_property(driver, prop, new_user_email, log_fn)
            results.append({"property": prop, "ok": ok, "message": message})
            time.sleep(2)
        _trim_session_cache(profile_dir)
    except Exception as e:
        log_fn(f"  Bulk add-owner error: {e}")
        for prop in property_urls[len(results):]:
            results.append({"property": prop, "ok": False, "message": str(e)[:200]})
    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass
        lock.release()
    return results


# ---------------------------------------------------------------------------
# GSC API helpers
# ---------------------------------------------------------------------------

def _raise_with_api_detail(e, url):
    """urllib's default HTTPError message is just 'HTTP Error 403: Forbidden' -
    it never reads the response body, which is where Google's API actually
    explains WHY (wrong scope, no permission on this property, API not
    enabled, etc.) - that detail is essential for diagnosing a 403/404 that
    only affects one domain/account, not a generic unhelpful message."""
    try:
        body = e.read().decode("utf-8", "ignore")
        detail = json.loads(body).get("error", {})
        reason = detail.get("message") or body[:300]
    except Exception:
        reason = str(e)
    raise Exception(f"GSC API {e.code} on {url.split('?')[0]}: {reason}") from e


def _api_get(url, token, timeout=15):
    req = urllib.request.Request(url, headers={
        "Authorization": f"Bearer {token}",
        "User-Agent": "SEOToolkitPro-GSC/1.0",
    })
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return json.loads(r.read().decode())
    except urllib.error.HTTPError as e:
        _raise_with_api_detail(e, url)


def _fmt_date(val):
    """Format an ISO datetime to just the date part. '2026-06-25T12:31:13.883Z' → '2026-06-25'."""
    if not val or val == "N/A":
        return val or "N/A"
    s = str(val)
    if "T" in s:
        return s.split("T")[0]
    return s


def _detect_sitemap_type(sm):
    """Detect sitemap type - 'Index' for sitemap indexes, otherwise the API type."""
    api_type = sm.get("type", "")
    path = sm.get("path", "").lower()
    if api_type and api_type.lower() not in ("", "sitemap"):
        return api_type
    if "index" in path or path.endswith("sitemap_index.xml"):
        return "Index Sitemap"
    if api_type:
        return api_type
    return "Sitemap"


def _api_post(url, token, body, timeout=30):
    data = json.dumps(body).encode()
    req = urllib.request.Request(url, data=data, headers={
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
        "User-Agent": "SEOToolkitPro-GSC/1.0",
    })
    try:
        with urllib.request.urlopen(req, timeout=timeout) as r:
            return json.loads(r.read().decode())
    except urllib.error.HTTPError as e:
        _raise_with_api_detail(e, url)


def list_properties(token):
    """List all GSC properties accessible by this token."""
    resp = _api_get(f"{GSC_API_BASE}/sites", token)
    return resp.get("siteEntry", [])


_property_cache = {}  # domain -> (siteUrl, expires_at) - a token's property list is
                      # essentially static minute to minute, but resolve_property() was
                      # called with a live sites.list API request on every single call
                      # (e.g. every Health Audit run re-resolving the same domain).
_PROPERTY_CACHE_TTL = 600  # seconds


def resolve_property(token, domain):
    """Find the best GSC property URL for a domain. Cached per domain for 10 minutes
    so repeat lookups (e.g. Health Audit re-resolving a domain GSC Audit already
    resolved this session) skip the live sites.list API call entirely."""
    domain_clean = domain.lower().replace("www.", "").strip("/")
    cached = _property_cache.get(domain_clean)
    if cached and cached[1] > time.time():
        return cached[0]

    props = list_properties(token)
    # Prefer domain property, then URL prefix
    result = None
    for p in props:
        url = p.get("siteUrl", "")
        if url == f"sc-domain:{domain_clean}":
            result = url
            break
    if not result:
        for p in props:
            url = p.get("siteUrl", "")
            if domain_clean in url.lower():
                result = url
                break
    # No exact or substring match in this account's properties - do NOT fall
    # back to props[0] (the account's first property, whatever domain it
    # happens to be). Confirmed live: this silently returned a completely
    # unrelated domain's property (checking myplacebar.com.au's indexing
    # status actually queried freebounty.io's GSC data) whenever the caller's
    # chosen account didn't have this specific domain - wrong data with zero
    # indication anything was off. Raising here surfaces it as a normal "no
    # GSC access" note instead of a silently incorrect report.
    if not result:
        raise Exception(f"No GSC property found for '{domain}'. Make sure the domain is added to Google Search Console.")
    _property_cache[domain_clean] = (result, time.time() + _PROPERTY_CACHE_TTL)
    return result


def fetch_sitemaps(token, property_url):
    encoded = urllib.parse.quote(property_url, safe="")
    resp = _api_get(f"{GSC_API_BASE}/sites/{encoded}/sitemaps", token, timeout=20)
    return resp.get("sitemap", [])


def submit_sitemap(token, property_url, feedpath):
    """Submit (or resubmit) a sitemap to a GSC property - Search Console API's
    sitemaps.submit, a PUT with an empty body. Requires the 'webmasters' scope
    (already requested, see SCOPES above), not the readonly variant."""
    encoded_site = urllib.parse.quote(property_url, safe="")
    encoded_feed = urllib.parse.quote(feedpath, safe="")
    url = f"{GSC_API_BASE}/sites/{encoded_site}/sitemaps/{encoded_feed}"
    req = urllib.request.Request(url, data=b"", method="PUT", headers={
        "Authorization": f"Bearer {token}",
        "Content-Type": "application/json",
        "User-Agent": "SEOToolkitPro-GSC/1.0",
    })
    try:
        with urllib.request.urlopen(req, timeout=20) as r:
            # sitemaps.submit returns 200 with an empty body on success.
            return True
    except urllib.error.HTTPError as e:
        _raise_with_api_detail(e, url)


def fetch_search_analytics(token, property_url, start_date, end_date, dimensions=None, row_limit=25):
    encoded = urllib.parse.quote(property_url, safe="")
    body = {
        "startDate": start_date,
        "endDate": end_date,
        "dimensions": dimensions or ["query"],
        "rowLimit": row_limit,
    }
    resp = _api_post(
        f"{SEARCH_ANALYTICS_URL}/sites/{encoded}/searchAnalytics/query",
        token, body, timeout=30
    )
    return resp.get("rows", [])


def fetch_performance_daily(token, property_url, start_date, end_date):
    return fetch_search_analytics(token, property_url, start_date, end_date,
                                  dimensions=["date"], row_limit=100)


def fetch_top_queries(token, property_url, start_date, end_date, limit=25):
    return fetch_search_analytics(token, property_url, start_date, end_date,
                                  dimensions=["query"], row_limit=limit)


def fetch_top_pages(token, property_url, start_date, end_date, limit=25):
    return fetch_search_analytics(token, property_url, start_date, end_date,
                                  dimensions=["page"], row_limit=limit)


def fetch_top_countries(token, property_url, start_date, end_date, limit=25):
    return fetch_search_analytics(token, property_url, start_date, end_date,
                                  dimensions=["country"], row_limit=limit)


def fetch_image_perf(token, property_url, start_date, end_date, limit=10):
    encoded = urllib.parse.quote(property_url, safe="")
    body = {
        "startDate": start_date,
        "endDate": end_date,
        "dimensions": ["query"],
        "rowLimit": limit,
        "searchType": "image",
    }
    resp = _api_post(
        f"{SEARCH_ANALYTICS_URL}/sites/{encoded}/searchAnalytics/query",
        token, body, timeout=30
    )
    return resp.get("rows", [])


# --------------------------------------------------------------------------- #
# GA4 (Google Analytics Data/Admin API) - for the standalone Performance
# Report tool. Reuses the same OAuth token/refresh plumbing as GSC above (the
# analytics.readonly scope added to SCOPES) and the same _api_get/_api_post
# helpers - GA4's REST APIs take a plain Bearer token exactly like GSC's do.
# --------------------------------------------------------------------------- #
def list_ga4_properties(token):
    """Every GA4 property this account can see, across all its GA accounts -
    flattened for a simple "pick one" dropdown rather than a nested tree,
    since a user picking a property for a specific domain doesn't care which
    GA account it happens to live under."""
    resp = _api_get(f"{GA4_ADMIN_URL}/accountSummaries?pageSize=200", token)
    out = []
    for acct in resp.get("accountSummaries", []):
        acct_name = acct.get("displayName", "")
        for prop in acct.get("propertySummaries", []):
            out.append({
                "property": prop.get("property", ""),  # "properties/123456789"
                "displayName": prop.get("displayName", ""),
                "accountName": acct_name,
            })
    return out


def run_ga4_report(token, property_name, start_date, end_date, dimensions, metrics, limit=100):
    """dimensions/metrics are plain name lists, e.g. dimensions=["date"],
    metrics=["activeUsers","sessions"] - property_name is the "properties/123..."
    resource name from list_ga4_properties(), not a bare numeric ID."""
    body = {
        "dateRanges": [{"startDate": start_date, "endDate": end_date}],
        "dimensions": [{"name": d} for d in dimensions],
        "metrics": [{"name": m} for m in metrics],
        "limit": limit,
    }
    resp = _api_post(f"{GA4_DATA_URL}/{property_name}:runReport", token, body, timeout=30)
    dim_names = [d["name"] for d in resp.get("dimensionHeaders", [])]
    met_names = [m["name"] for m in resp.get("metricHeaders", [])]
    rows = []
    for row in resp.get("rows", []):
        entry = {}
        for i, dv in enumerate(row.get("dimensionValues", [])):
            entry[dim_names[i]] = dv.get("value", "")
        for i, mv in enumerate(row.get("metricValues", [])):
            entry[met_names[i]] = mv.get("value", "")
        rows.append(entry)
    return rows


def inspect_url(token, property_url, url_to_inspect):
    body = {
        "inspectionUrl": url_to_inspect,
        "siteUrl": property_url,
    }
    resp = _api_post(URL_INSPECTION_URL, token, body, timeout=30)
    result = resp.get("inspectionResult", {})
    return {
        "indexStatusResult": result.get("indexStatusResult", {}),
        "richResultsResult": result.get("richResultsResult", {}),
    }


def fetch_all_api_data(token, property_url, start_date, end_date, log_fn=None):
    if log_fn is None:
        log_fn = print
    data = {}
    log_fn("  Fetching sitemaps...")
    data["sitemaps"] = fetch_sitemaps(token, property_url)
    log_fn("  Fetching performance data...")
    data["perfDaily"] = fetch_performance_daily(token, property_url, start_date, end_date)
    log_fn("  Fetching top queries...")
    data["topQueries"] = fetch_top_queries(token, property_url, start_date, end_date)
    log_fn("  Fetching top pages...")
    data["topPages"] = fetch_top_pages(token, property_url, start_date, end_date)
    log_fn("  Fetching image performance...")
    data["imagePerf"] = fetch_image_perf(token, property_url, start_date, end_date)
    return data


def run_inspections(token, property_url, top_pages, log_fn=None):
    if log_fn is None:
        log_fn = print
    urls = []
    for p in top_pages[:10]:
        keys = p.get("keys", [])
        if keys:
            urls.append(keys[0])
    if not urls and property_url.startswith("http"):
        urls = [property_url.rstrip("/") + "/"]
    elif not urls and property_url.startswith("sc-domain:"):
        urls = [f"https://{property_url.replace('sc-domain:', '')}/"]

    inspections = []
    for i, url in enumerate(urls):
        log_fn(f"  Inspecting URL {i+1}/{len(urls)}: {url[:60]}...")
        try:
            result = inspect_url(token, property_url, url)
            inspections.append({"url": url, **result})
        except Exception as e:
            inspections.append({"url": url, "error": str(e)})
    return inspections


# ---------------------------------------------------------------------------
# GSC page screenshots via Selenium
# ---------------------------------------------------------------------------

def build_gsc_url(page, property_url, email=None):
    """Build a GSC console URL for a specific page."""
    resource_id = property_url
    base = "https://search.google.com/search-console"
    qs = f"resource_id={urllib.parse.quote(resource_id, safe='')}"
    return f"{base}/{page}?{qs}"


def _detect_page_status(driver, key):
    """Read page text to detect status for manual actions, security issues, removals."""
    try:
        body = driver.find_element("tag name", "body").text.lower()
        if key == "manual":
            if "no issues detected" in body or "no manual actions" in body:
                return "No Issues Detected"
            if "manual action" in body and ("issue" in body or "action" in body):
                return "Issue Found"
        elif key == "security":
            if "no issues detected" in body or "no security issues" in body:
                return "No Issues Detected"
            if "security issue" in body or "malware" in body or "hacked" in body:
                return "Issue Found"
        elif key == "removals":
            # Only real table-row status values mean there ARE removals. The
            # page's chrome/help text always contains the words "removal" and
            # "request", and every empty tab renders "no requests submitted", so
            # check the positive row markers FIRST, then the empty state.
            if ("temporarily removed" in body or "request canceled" in body
                    or "request denied" in body or "request approved" in body):
                return "Removals Found"
            if ("no requests submitted" in body or "no items" in body
                    or "no removals" in body or "nothing here" in body):
                return "No Removals Found"
            return "No Removals Found"
    except Exception:
        pass
    return ""


def _extract_removals_detail(driver):
    """Rich, per-URL breakdown of active GSC removal requests (URL / Type /
    Requested date / Status), scraped from the Removals page's rendered text -
    ported from the gsc-audit-studio extension's innerText-parsing strategy
    (D:\\Working Extensions\\gsc-audit-studio\\dashboard.js), which produced the
    detailed alert emails this is meant to restore. Returns None if nothing
    found (caller falls back to the short _detect_page_status string)."""
    try:
        text = driver.find_element("tag name", "body").text
    except Exception:
        return None
    if not text:
        return None
    lower = text.lower()

    url_matches = re.findall(r"https?://\S+", text)
    removal_urls = [u for u in url_matches
                    if "google.com" not in u and "support." not in u and "goo.gl" not in u]
    has_active = bool(re.search(r"processing request|temporarily remove|clear cached|outdated|filtered", lower))
    if not removal_urls or not has_active:
        return None

    lines = []
    for url in removal_urls[:5]:
        idx = text.find(url)
        context = text[idx:idx + 200]
        status_m = re.search(r"(Processing request|Active|Approved|Expired|"
                              r"Temporarily remove URL|Clear cached URL)", context, re.I)
        date_m = re.search(r"(Jan|Feb|Mar|Apr|May|Jun|Jul|Aug|Sep|Oct|Nov|Dec) \d+, \d{4}", context, re.I)
        type_m = re.search(r"(Temporarily remove URL|Clear cached URL)", context, re.I)
        line = f"  • {url}"
        if type_m:
            line += f"\n    Type: {type_m.group(0)}"
        if date_m:
            line += f"  | Requested: {date_m.group(0)}"
        if status_m:
            line += f"  | Status: {status_m.group(0)}"
        lines.append(line)

    return ("Active removal request(s) found in GSC Removals tool:\n\n"
            + "\n".join(lines) + "\n\nReview and confirm these removals are intentional.")


# Robots.txt analysis - ported from gsc-audit-studio's analyseRobotsTxt(), a
# pure HTTP fetch + parse (no DOM/Selenium needed), same rule set: flags a
# hard block of the whole site, an inaccessible/erroring robots.txt (Google
# treats that as a full crawl block too), and short/suspicious Disallow
# patterns that block important paths (search, tag, author pages etc.) while
# staying quiet about common, safe blocks (wp-admin, login, checkout...).
_ROBOTS_SAFE_DISALLOWS = ("/wp-admin", "/wp-includes", "/cgi-bin", "/admin", "/login",
                          "/cart", "/checkout", "/account", "/my-account", "/wp-json", "/xmlrpc.php")


def _analyse_robots_txt(text):
    issues = []
    if not text or not text.strip():
        return issues
    lines = [l.replace("\r", "").strip() for l in text.split("\n")]
    blocks = []
    current = None
    for line in lines:
        if not line or line.startswith("#"):
            continue
        lc = line.lower()
        if lc.startswith("user-agent:"):
            agent = line.split(":", 1)[1].strip().lower()
            # Per the real robots.txt spec, consecutive User-agent lines only
            # share ONE rule group when NO directive of any kind has appeared
            # between them yet - once ANY directive (Allow, Disallow,
            # Crawl-delay, Content-Signal, whatever) appears, that group is
            # closed and the next User-agent line starts a fresh one.
            # Confirmed real false-positive: this used to only track
            # "disallow:" lines, so "User-agent: *\nAllow: /" (a real,
            # intentional 'allow everything' rule with zero disallows) still
            # looked empty to this check - the NEXT block, "User-agent:
            # Amazonbot\nDisallow: /", got wrongly merged into the SAME
            # group as "*", reporting "Disallow: / for all crawlers (*)"
            # even though the wildcard rule actually said Allow: / and only
            # a specific AI-scraper bot was ever disallowed.
            if current is None:
                current = {"agents": [agent], "disallows": [], "has_directive": False}
            elif not current["has_directive"]:
                current["agents"].append(agent)
            else:
                blocks.append(current)
                current = {"agents": [agent], "disallows": [], "has_directive": False}
        elif current is not None:
            current["has_directive"] = True
            if lc.startswith("disallow:"):
                current["disallows"].append(line.split(":", 1)[1].strip())
    if current is not None:
        blocks.append(current)

    for block in blocks:
        applies_all = "*" in block["agents"]
        applies_google = any(a in ("googlebot", "googlebot-news", "googlebot-image") for a in block["agents"])
        if not applies_all and not applies_google:
            continue
        agent_label = "all crawlers (*)" if applies_all else ", ".join(block["agents"])
        for disallow in block["disallows"]:
            if disallow == "/":
                issues.append({"type": "Robots.txt Blocks All Crawling",
                               "detail": f'robots.txt has "Disallow: /" for {agent_label}. This blocks Google '
                                         f'from crawling ALL pages on the site. This is a critical SEO issue.'})
            elif disallow and not any(disallow.startswith(s) for s in _ROBOTS_SAFE_DISALLOWS) and len(disallow) <= 3:
                issues.append({"type": "Robots.txt Suspicious Block",
                               "detail": f'robots.txt has "Disallow: {disallow}" for {agent_label}. This may be '
                                         f'blocking important pages from being crawled.'})
    return issues


def check_robots_txt(property_url, log_fn=None):
    """Fetch and analyse this property's robots.txt. Never raises - a network
    failure just yields no issues rather than breaking the whole audit."""
    if log_fn is None:
        log_fn = print
    try:
        base = ("https://" + property_url.replace("sc-domain:", "")
                 if property_url.startswith("sc-domain:")
                 else (property_url if property_url.endswith("/") else property_url + "/"))
        robots_url = urllib.parse.urljoin(base, "/robots.txt")
        req = urllib.request.Request(robots_url, headers={"User-Agent": "SEOToolkitPro-GSC/1.0"})
        with urllib.request.urlopen(req, timeout=15) as r:
            code = r.getcode()
            body = r.read().decode("utf-8", "ignore")
    except urllib.error.HTTPError as e:
        code = e.code
        body = ""
    except Exception as e:
        log_fn(f"  [warn] robots.txt check failed: {e}")
        return []

    if code == 404:
        return []   # missing robots.txt = fully open, that's fine
    if code in (401, 403):
        return [{"type": "Robots.txt Access Denied",
                 "detail": f"robots.txt returned HTTP {code}. Google treats this as a complete block "
                           f"and will not crawl ANY page on the site until robots.txt is accessible."}]
    if code >= 500:
        return [{"type": "Robots.txt Server Error",
                 "detail": f"robots.txt returned HTTP {code} (server error). Google may temporarily "
                           f"stop crawling until the server error is resolved."}]
    if code >= 400:
        return [{"type": "Robots.txt Error",
                 "detail": f"robots.txt returned HTTP {code}. Google may have trouble reading crawl "
                           f"rules for this site."}]
    return _analyse_robots_txt(body)


def _looks_like_signin(driver):
    """True if the current page is a Google sign-in / account-chooser screen
    rather than real GSC content. The browser can pass the ONE upfront login
    check (in capture_gsc_with_session) and still bounce to sign-in on a
    LATER page - e.g. when the active Google account in a multi-login
    profile isn't the one with access to this specific property. Without
    this check that sign-in screenshot gets saved and reported as a normal
    capture, which is exactly the "screenshots not captured correctly" bug."""
    try:
        cur = (driver.current_url or "").lower()
        if "accounts.google.com" in cur or "/signin" in cur or "servicelogin" in cur:
            return True
        body = driver.find_element("tag name", "body").text.lower()
        if "sign in" in body and ("to continue to google search console" in body
                                   or "choose an account" in body):
            return True
    except Exception:
        pass
    return False


def _looks_like_no_access(driver):
    """True if the current page is GSC's own "Oops, you don't have access to
    this property" error screen - shown when the signed-in Google account is
    a REAL, logged-in account (not a sign-in wall - _looks_like_signin
    doesn't catch this case), just not one with access to the property being
    checked. Without this check, that error page gets screenshotted and
    saved into the report exactly like a real capture, and its missing
    status silently defaults to "Not found" - reading as "checked, nothing
    found" when the truth is "couldn't check at all" (confirmed real case: a
    Health Audit report showed a Manual Actions screenshot signed in as an
    unrelated account with "Status - Not found", for a domain GSC genuinely
    wasn't connected for at all)."""
    try:
        body = driver.find_element("tag name", "body").text.lower()
        if "don't have access to this property" in body:
            return True
    except Exception:
        pass
    return False


def capture_gsc_screenshots(driver, property_url, email, out_dir, pages=None, log_fn=None):
    """Capture GSC page screenshots using the existing Selenium browser.
    The browser must already be logged into a Google account with GSC access.
    Returns dict with screenshot paths and status info."""
    if log_fn is None:
        log_fn = print
    if pages is None:
        pages = [
            {"key": "sitemap",  "page": "sitemaps",                     "wait": 8},
            {"key": "manual",   "page": "manual-actions",               "wait": 12},
            {"key": "perf",     "page": "performance/search-analytics", "wait": 15},
            {"key": "security", "page": "security-issues",              "wait": 8},
            {"key": "removals", "page": "removals",                     "wait": 8},
        ]

    os.makedirs(out_dir, exist_ok=True)
    screenshots = {}
    statuses = {}

    def _wait_network_idle(max_wait):
        """Poll for network activity to go idle instead of always sleeping the full
        max_wait. GSC's pages are a React SPA whose charts/tables load via
        fetch/XHR after the base HTML is 'complete', so resource-count stability
        (no new network requests for ~1s) is a much safer 'actually done loading'
        signal than DOM text length here - and it's capped at the same max_wait as
        before, so a shot can only finish SOONER than the old fixed sleep, never
        later, which is what keeps this from risking a blank/partial capture."""
        last_count, stable, elapsed, step = -1, 0, 0.0, 0.5
        while elapsed < max_wait:
            try:
                count = driver.execute_script(
                    "return performance.getEntriesByType('resource').length")
            except Exception:
                break
            if count == last_count:
                stable += 1
                if stable >= 2:                        # idle for ~1s -> settled
                    return
            else:
                stable = 0
            last_count = count
            time.sleep(step)
            elapsed += step

    for p in pages:
        url = build_gsc_url(p["page"], property_url, email)
        log_fn(f"  Capturing {p['key']}...")
        try:
            driver.get(url)
            _wait_network_idle(p["wait"])
            if _looks_like_signin(driver):
                log_fn(f"  [warn] {p['key']} bounced to sign-in mid-capture - "
                       f"skipping (would be a misleading screenshot).")
                # Without an explicit status here, the report silently fell back to
                # its generic static checkpoint text (which reads as a genuine clean
                # result, e.g. "Status - Not found") even though this check never
                # actually completed - same class of false-positive as the no-access
                # branch right below, which already sets one.
                statuses[p["key"]] = "Could not check - session was signed out mid-capture, please check manually"
                continue
            if _looks_like_no_access(driver):
                log_fn(f"  [warn] {p['key']} - the signed-in account doesn't have access to "
                       f"this property, skipping (would be a misleading screenshot).")
                statuses[p["key"]] = "Could not check - GSC account not connected/no access to this property"
                continue
            # Normalise the health-audit key names ("manual_action"/"security_issues")
            # to the status detector's base keys ("manual"/"security").
            status_key = {"manual_action": "manual",
                          "security_issues": "security"}.get(p["key"], p["key"])
            if status_key in ("manual", "security", "removals"):
                status = _detect_page_status(driver, status_key)
                if status:
                    statuses[p["key"]] = status
                    log_fn(f"  {p['key']} status: {status}")
                    if status_key == "removals" and status.lower() not in ("no removals found", ""):
                        # Rich per-URL breakdown for the alert email only - the
                        # short `status` above stays as-is for the PPTX slide's
                        # single-line "Status: ..." text.
                        detail = _extract_removals_detail(driver)
                        if detail:
                            statuses["removals_detail"] = detail
            ss_path = os.path.join(out_dir, f"gsc_{p['key']}.png")
            driver.save_screenshot(ss_path)
            screenshots[p["key"]] = ss_path
            log_fn(f"  {p['key']} captured.")
        except Exception as e:
            log_fn(f"  {p['key']} capture failed: {e}")

    screenshots["_statuses"] = statuses
    return screenshots


# ---------------------------------------------------------------------------
# PPTX Report Builders
# ---------------------------------------------------------------------------

def _init_pptx():
    """Import python-pptx and return the module."""
    from pptx import Presentation
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN, MSO_ANCHOR
    return Presentation, Inches, Pt, Emu, RGBColor, PP_ALIGN, MSO_ANCHOR


def _add_image_slide(prs, img_path, Inches, Pt, RGBColor, PP_ALIGN,
                     slide_w=13.33, slide_h=7.5,
                     img_x=0.5, img_y=1.8, img_w=12.33, img_h=5.1):
    """Add an image to a slide, fitting within the given bounds (contain sizing)."""
    from pptx.util import Emu
    slide = prs.slides.add_slide(prs.slide_layouts[6])  # blank

    if img_path and os.path.exists(img_path):
        from PIL import Image
        with Image.open(img_path) as im:
            iw, ih = im.size
        aspect = iw / ih
        target_w = Inches(img_w)
        target_h = Inches(img_h)
        if aspect > (img_w / img_h):
            final_w = target_w
            final_h = int(target_w / aspect)
        else:
            final_h = target_h
            final_w = int(target_h * aspect)
        cx = Inches(img_x) + (target_w - final_w) // 2
        cy = Inches(img_y) + (target_h - final_h) // 2
        slide.shapes.add_picture(img_path, cx, cy, final_w, final_h)

    return slide


def _text(slide, text_str, x, y, w, h, font_size, font_name, color, bold=False,
          align=None, char_spacing=None, italic=False):
    """Add a text box to a slide."""
    from pptx.util import Inches, Pt, Emu
    from pptx.dml.color import RGBColor
    from pptx.enum.text import PP_ALIGN

    txBox = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
    tf = txBox.text_frame
    tf.word_wrap = True
    p = tf.paragraphs[0]
    p.text = str(text_str)
    run = p.runs[0] if p.runs else p.add_run()
    run.text = str(text_str)
    run.font.size = Pt(font_size)
    run.font.name = font_name
    if isinstance(color, str):
        color = RGBColor(int(color[1:3], 16), int(color[3:5], 16), int(color[5:7], 16))
    run.font.color.rgb = color
    run.font.bold = bold
    if italic:
        run.font.italic = True
    if align:
        p.alignment = align
    if char_spacing is not None:
        run.font.spacing = Pt(char_spacing)
    return txBox


def _rect(slide, x, y, w, h, color):
    """Add a rectangle shape."""
    from pptx.util import Inches
    from pptx.dml.color import RGBColor

    shape = slide.shapes.add_shape(
        1,  # MSO_SHAPE.RECTANGLE
        Inches(x), Inches(y), Inches(w), Inches(h)
    )
    if isinstance(color, str):
        color = RGBColor(int(color[1:3], 16), int(color[3:5], 16), int(color[5:7], 16))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def _rect_emu(slide, x_emu, y_emu, w_emu, h_emu, color):
    """Like _rect, but takes raw EMU values (e.g. already-computed Inches()
    results) instead of float inches - for framing a dynamically-sized image."""
    from pptx.dml.color import RGBColor

    shape = slide.shapes.add_shape(1, x_emu, y_emu, w_emu, h_emu)  # MSO_SHAPE.RECTANGLE
    if isinstance(color, str):
        color = RGBColor(int(color[1:3], 16), int(color[3:5], 16), int(color[5:7], 16))
    shape.fill.solid()
    shape.fill.fore_color.rgb = color
    shape.line.fill.background()
    return shape


def _fmt_num(n):
    if n is None:
        return "0"
    if isinstance(n, float) and n < 1:
        return f"{n:.1%}"
    if isinstance(n, float):
        return f"{n:.1f}"
    return f"{n:,}" if isinstance(n, int) else str(n)


def _totals(rows):
    clicks = sum(r.get("clicks", 0) for r in rows)
    impressions = sum(r.get("impressions", 0) for r in rows)
    ctr = clicks / impressions if impressions else 0
    positions = [r.get("position", 0) for r in rows if r.get("position")]
    avg_pos = sum(positions) / len(positions) if positions else 0
    return clicks, impressions, ctr, avg_pos


# --- James Full (19 slides) ---

def build_james_full(data, out_path, log_fn=None):
    if log_fn is None:
        log_fn = print
    Presentation, Inches, Pt, Emu, RGBColor, PP_ALIGN, MSO_ANCHOR = _init_pptx()

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    C = lambda h: RGBColor(int(h[1:3],16), int(h[3:5],16), int(h[5:7],16))
    TEAL_BG = C("#165060"); TEAL_HDR = C("#0D3D4A"); GOLD = C("#C9A84C")
    WHITE = RGBColor(0xFF,0xFF,0xFF); OFF_WHITE = C("#E8F4F6")
    CARD_BG = C("#EEF6FA"); CARD_BG2 = C("#F5F8FA")
    TEXT_DARK = C("#1A1A2E"); TEXT_SOFT = C("#5A6B7A")
    KPI_ORANGE = C("#E8A020"); KPI_BLUE = C("#2980B9")
    KPI_GREEN = C("#27AE60"); KPI_PURPLE = C("#8E44AD")
    STATUS_OK = C("#27AE60"); STATUS_WARN = C("#E8A020"); STATUS_ERR = C("#C0392B")

    domain = data.get("domain", "")
    property_url = data.get("propertyUrl", data.get("property_url", ""))
    start_date = data.get("startDate", data.get("start_date", ""))
    end_date = data.get("endDate", data.get("end_date", ""))
    sitemaps = data.get("sitemaps", [])
    top_queries = data.get("topQueries", data.get("top_queries", []))
    top_pages = data.get("topPages", data.get("top_pages", []))
    perf_daily = data.get("perfDaily", data.get("perf_daily", []))
    image_perf = data.get("imagePerf", data.get("image_perf", []))
    inspections = data.get("inspections", [])
    screenshots = data.get("screenshots", {})

    def header_slide(title, desc="", status_text="", status_ok=True):
        slide = prs.slides.add_slide(prs.slide_layouts[6])
        _rect(slide, 0, 0, 13.33, 1.0, "#0D3D4A")
        _rect(slide, 0, 1.0, 13.33, 0.08, "#C9A84C")
        _text(slide, title, 0.5, 0.15, 12.3, 0.55, 26, "Trebuchet MS", WHITE, bold=True)
        if desc:
            _text(slide, desc, 0.5, 0.62, 12.3, 0.3, 14, "Calibri", OFF_WHITE)
        if status_text:
            # Green when the check passes, red when it flags an issue - turns each data
            # slide from a raw table into an audit verdict the reader can scan.
            _text(slide, status_text, 0.5, 1.18, 12.3, 0.3, 14, "Calibri",
                  C("#2E7D32") if status_ok else C("#C62828"), bold=True)
        return slide

    def _verdict_ok(text):
        return (text, True)

    def _verdict_bad(text):
        return (text, False)

    def add_table(slide, headers, rows, col_widths, start_y=1.8):
        from pptx.util import Inches as I, Pt as P
        total_w = sum(col_widths)
        tbl_shape = slide.shapes.add_table(
            len(rows) + 1, len(headers), I(0.5), I(start_y), I(total_w), I(0.4 * (len(rows) + 1))
        )
        table = tbl_shape.table
        for i, w in enumerate(col_widths):
            table.columns[i].width = I(w)
        for i, h in enumerate(headers):
            cell = table.cell(0, i)
            cell.text = h
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = P(11)
                    r.font.bold = True
                    r.font.color.rgb = WHITE
                    r.font.name = "Calibri"
            cell.fill.solid()
            cell.fill.fore_color.rgb = TEAL_HDR
        for ri, row in enumerate(rows):
            for ci, val in enumerate(row):
                cell = table.cell(ri + 1, ci)
                cell.text = str(val)
                cell.text_frame.word_wrap = True   # wrap long URLs instead of truncating
                for p in cell.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = P(10)
                        r.font.name = "Calibri"
                        r.font.color.rgb = TEXT_DARK

    def kpi_cards(slide, values, y=2.4):
        """values = list of (label, value, color_hex)"""
        from pptx.util import Inches as I, Pt as P
        start_x = 0.5
        card_w = 2.95
        card_h = 2.2
        gap = 0.25
        for i, (label, val, clr) in enumerate(values[:4]):
            cx = start_x + i * (card_w + gap)
            _rect(slide, cx, y, card_w, card_h, "#EEF6FA")
            _rect(slide, cx, y, card_w, 0.12, clr)
            _text(slide, _fmt_num(val), cx, y + 0.5, card_w, 0.6, 30, "Calibri",
                  C(clr), bold=True, align=PP_ALIGN.CENTER)
            _text(slide, label, cx, y + 1.3, card_w, 0.4, 12, "Calibri",
                  TEXT_SOFT, align=PP_ALIGN.CENTER)

    # --- Slide 1: Title ---
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#165060")
    _rect(s, 0, 0, 0.4, 7.5, "#C9A84C")
    _text(s, "GSC AUDIT REPORT", 1.2, 2.3, 11, 0.8, 36, "Calibri", WHITE, bold=True)
    _rect(s, 1.2, 3.4, 5, 0.06, "#C9A84C")
    _text(s, domain, 1.2, 3.6, 11, 0.5, 22, "Calibri", GOLD)
    if data.get("generatedDate"):
        _text(s, data.get("generatedDate", ""), 1.2, 4.25, 11, 0.4, 16, "Calibri", OFF_WHITE)

    # --- Slide 2: Introduction ---
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#F5F8FA")
    _rect(s, 0, 0, 13.33, 1.0, "#0D3D4A")
    _rect(s, 0, 1.0, 13.33, 0.08, "#C9A84C")
    _text(s, "INTRODUCTION", 0.5, 0.15, 12.3, 0.55, 26, "Trebuchet MS", WHITE, bold=True)
    _text(s, f"This report presents a full Google Search Console audit for {domain} across key areas: "
             "Sitemap Health, Indexing & Canonicalisation, Rich Results, Image Search, and Search Performance.",
          0.5, 1.2, 12.3, 0.8, 14, "Calibri", C("#5A6B7A"))
    boxes = [
        ("Property", property_url),
        ("Pages Inspected", f"{len(inspections)} URLs (homepage + top by clicks)"),
        ("Sections Covered", "Sitemap, Indexing, Rich Results, Image, Performance, Manual Action, Security"),
    ]
    for i, (label, val) in enumerate(boxes):
        bx = 0.47 + i * 4.2
        _rect(s, bx, 2.5, 4.0, 2.3, "#FFFFFF")
        _text(s, label, bx + 0.3, 2.7, 3.4, 0.4, 14, "Calibri", TEXT_SOFT, bold=True)
        _text(s, val, bx + 0.3, 3.2, 3.4, 1.0, 12, "Calibri", TEXT_DARK)

    # --- Slide 3: Sitemap Status ---
    _sm_err = sum(int(sm.get("errors", 0) or 0) for sm in sitemaps)
    _sm_warn = sum(int(sm.get("warnings", 0) or 0) for sm in sitemaps)
    if not sitemaps:
        _sv, _sok = "Issue found - no sitemaps submitted", False
    elif _sm_err:
        _sv, _sok = f"Issue found - {_sm_err} error(s) across sitemaps", False
    elif _sm_warn:
        _sv, _sok = f"{_sm_warn} warning(s) found", False
    else:
        _sv, _sok = "No issues found", True
    s = header_slide("SITEMAP SUBMITTED & STATUS",
        "Checks whether sitemaps are submitted to GSC, whether they are active (not pending), "
        "and reports any errors or warnings on each sitemap.", status_text=_sv, status_ok=_sok)
    sitemap_rows = []
    for sm in sitemaps:
        path = sm.get("path", "")
        sm_type = _detect_sitemap_type(sm)
        errors = str(sm.get("errors", 0))
        warnings = str(sm.get("warnings", 0))
        pending = "Yes" if sm.get("isPending") else "No"
        processed = "Yes" if not sm.get("isPending") else "No"
        sitemap_rows.append([path, sm_type, processed, pending, errors, warnings])
    add_table(s, ["Sitemap", "Type", "Processed", "Pending", "Errors", "Warnings"],
              sitemap_rows or [["No sitemaps found", "", "", "", "", ""]],
              [5.3, 1.7, 1.5, 1.4, 1.2, 1.2])

    # --- Slide 4: Sitemap Last Read ---
    s = header_slide("SITEMAP LAST READ & URLS DISCOVERED",
        "Reports the last date Google downloaded each sitemap and how many URLs were discovered. "
        "A fresh read date indicates healthy crawl activity.")
    lr_rows = []
    for sm in sitemaps:
        contents = sm.get("contents", [])
        submitted = contents[0].get("submitted", "N/A") if contents else "N/A"
        lr_rows.append([sm.get("path", ""), _fmt_date(sm.get("lastSubmitted", "N/A")),
                        _fmt_date(sm.get("lastDownloaded", "N/A")), submitted])
    add_table(s, ["Sitemap URL", "Last Submitted", "Last Downloaded", "URLs Submitted"],
              lr_rows or [["N/A", "N/A", "N/A", "N/A"]],
              [5.5, 2.3, 2.3, 2.2])

    # --- Slides 5-10: Inspection-based slides ---
    insp_valid = [i for i in inspections if not i.get("error")]
    # URLs whose inspection FAILED - never hidden. They show as ERROR rows on each slide
    # and are folded into the verdicts (a URL we couldn't check is not a pass).
    _err = len(inspections) - len(insp_valid)

    # Slide 5: URL Indexing
    _tot = len(insp_valid)
    _not_idx = sum(1 for ins in insp_valid
                   if (ins.get("indexStatusResult", {}).get("verdict", "") or "").upper() != "PASS")
    if len(inspections) == 0:
        _iv, _iok = "No inspection data available", False
    elif _not_idx or _err:
        _p = []
        if _not_idx: _p.append(f"{_not_idx} not indexed")
        if _err: _p.append(f"{_err} could not be inspected")
        _iv, _iok = f"Issue found - {', '.join(_p)} of {len(inspections)} URL(s)", False
    else:
        _iv, _iok = f"All {_tot} URL(s) indexed", True
    s = header_slide("URL INDEXING CHECK",
        "Verifies whether each inspected URL is indexed by Google and confirms its coverage state "
        "directly from the GSC URL Inspection API.", status_text=_iv, status_ok=_iok)
    idx_rows = []
    for ins in inspections:
        if ins.get("error"):
            idx_rows.append([ins.get("url", ""), "ERROR", str(ins.get("error", ""))[:40], ""])
            continue
        isr = ins.get("indexStatusResult", {})
        idx_rows.append([ins["url"], isr.get("verdict", "N/A"),
                         isr.get("coverageState", "N/A"), isr.get("indexingState", "N/A")])
    add_table(s, ["URL", "Verdict", "Coverage", "Indexing State"],
              idx_rows or [["No inspection data", "", "", ""]],
              [5.5, 1.5, 2.8, 2.5])

    # Slide 6: Canonical Check
    _mm = 0
    for ins in insp_valid:
        isr = ins.get("indexStatusResult", {})
        if isr.get("userCanonical", "N/A") != isr.get("googleCanonical", "N/A"):
            _mm += 1
    if not insp_valid:
        _cv, _cok = "No inspection data available", False
    elif _mm:
        _cv, _cok = f"Issue found - {_mm} canonical mismatch(es)", False
    else:
        _cv, _cok = "No mismatches found", True
    s = header_slide("CANONICAL CHECK",
        "Compares the user-declared canonical URL against the canonical URL Google has chosen. "
        "A mismatch means Google is indexing a different version than intended.", status_text=_cv, status_ok=_cok)
    canon_rows = []
    for ins in inspections:
        if ins.get("error"):
            canon_rows.append([ins.get("url", "")[:35], "ERROR", "", ""])
            continue
        isr = ins.get("indexStatusResult", {})
        user_c = isr.get("userCanonical", "N/A")
        google_c = isr.get("googleCanonical", "N/A")
        match = "Yes" if user_c == google_c else "No"
        canon_rows.append([ins["url"][:35], user_c[:35] if user_c else "N/A",
                           google_c[:35] if google_c else "N/A", match])
    add_table(s, ["URL", "User Canonical", "Google Canonical", "Match"],
              canon_rows or [["No data", "", "", ""]],
              [3.8, 4.0, 4.0, 0.5])

    # Slide 7: Robots.txt
    _blocked = sum(1 for ins in insp_valid
                   if "BLOCK" in (ins.get("indexStatusResult", {}).get("robotsTxtState", "") or "").upper())
    if not insp_valid:
        _rv, _rok = "No inspection data available", False
    elif _blocked:
        _rv, _rok = f"Issue found - {_blocked} URL(s) blocked by robots.txt", False
    else:
        _rv, _rok = "No URLs blocked", True
    s = header_slide("ROBOTS.TXT BLOCKING",
        "Checks whether Google's crawler is allowed to access each inspected URL. "
        "BLOCKED means the page cannot be crawled, which prevents indexing.", status_text=_rv, status_ok=_rok)
    robot_rows = []
    for ins in inspections:
        if ins.get("error"):
            robot_rows.append([ins.get("url", "")[:70], "ERROR"])
            continue
        isr = ins.get("indexStatusResult", {})
        robot_rows.append([ins["url"][:70], isr.get("robotsTxtState", "N/A")])
    add_table(s, ["URL", "Robots.txt State"],
              robot_rows or [["No data", ""]],
              [9.3, 3.0])

    # Slide 8: Fetchability
    _badfetch = 0
    for ins in insp_valid:
        st = (ins.get("indexStatusResult", {}).get("pageFetchState", "") or "").upper()
        if st and not st.startswith("SUCCESS"):
            _badfetch += 1
    if not insp_valid:
        _fv, _fok = "No inspection data available", False
    elif _badfetch:
        _fv, _fok = f"Issue found - {_badfetch} page(s) not fetchable", False
    else:
        _fv, _fok = "All pages fetchable", True
    s = header_slide("PAGE FETCHABILITY & LAST CRAWLED",
        "Confirms Google can successfully fetch each page and reports when Google last crawled it. "
        "Pages not crawled in 90+ days may signal crawl budget or discovery issues.", status_text=_fv, status_ok=_fok)
    fetch_rows = []
    for ins in inspections:
        if ins.get("error"):
            fetch_rows.append([ins.get("url", ""), "ERROR", ""])
            continue
        isr = ins.get("indexStatusResult", {})
        fetch_rows.append([ins["url"], isr.get("pageFetchState", "N/A"),
                           isr.get("lastCrawlTime", "N/A")[:19]])
    add_table(s, ["URL", "Fetch State", "Last Crawl"],
              fetch_rows or [["No data", "", ""]],
              [7.5, 2.5, 2.3])

    # Slide 9: Crawl Type
    _desktop = sum(1 for ins in insp_valid
                   if "DESKTOP" in (ins.get("indexStatusResult", {}).get("crawledAs", "") or "").upper())
    if not insp_valid:
        _dv, _dok = "No inspection data available", False
    elif _desktop:
        _dv, _dok = f"Issue found - {_desktop} page(s) crawled as desktop", False
    else:
        _dv, _dok = "Mobile-first (all pages)", True
    s = header_slide("CRAWL TYPE - MOBILE-FIRST CHECK",
        "Google uses mobile-first indexing. All inspected pages should show MOBILE as the crawl type. "
        "DESKTOP crawl is a flag that the page may not be mobile-optimised.", status_text=_dv, status_ok=_dok)
    crawl_rows = []
    for ins in inspections:
        if ins.get("error"):
            crawl_rows.append([ins.get("url", "")[:70], "ERROR"])
            continue
        isr = ins.get("indexStatusResult", {})
        crawl_rows.append([ins["url"][:70], isr.get("crawledAs", "N/A")])
    add_table(s, ["URL", "Crawled As"],
              crawl_rows or [["No data", ""]],
              [9.3, 3.0])

    # Slide 10: Rich Results
    _rich = sum(1 for ins in insp_valid if ins.get("richResultsResult", {}).get("detectedItems"))
    if not insp_valid:
        _rrv, _rrok = "No inspection data available", False
    elif _rich:
        _rrv, _rrok = f"{_rich} page(s) with rich results detected", True
    else:
        _rrv, _rrok = "No rich results detected", True
    s = header_slide("ACTIVE RICH RESULTS & SEARCH APPEARANCE",
        "Identifies rich result types detected in page markup via URL inspection. "
        "Rich results improve SERP visibility and CTR.", status_text=_rrv, status_ok=_rrok)
    rich_rows = []
    for ins in inspections:
        if ins.get("error"):
            rich_rows.append([ins.get("url", ""), "N/A", "ERROR"])
            continue
        rr = ins.get("richResultsResult", {})
        verdict = rr.get("verdict", "N/A")
        items = rr.get("detectedItems", [])
        item_str = ", ".join(i.get("richResultType", "") for i in items) if items else "None"
        rich_rows.append([ins["url"], item_str, verdict])
    add_table(s, ["URL", "Detected Items", "Verdict"],
              rich_rows or [["No data", "", ""]],
              [6.0, 4.3, 2.0])

    # --- Slide 11: Image Search Performance ---
    s = header_slide("IMAGE SEARCH PERFORMANCE")
    img_clicks, img_impr, img_ctr, img_pos = _totals(image_perf)
    kpi_cards(s, [
        ("Total Clicks", img_clicks, "#E8A020"),
        ("Total Impressions", img_impr, "#2980B9"),
        ("Avg CTR", img_ctr, "#27AE60"),
        ("Avg Position", round(img_pos, 1) if img_pos else 0, "#8E44AD"),
    ])
    img_rows = []
    for q in image_perf[:5]:
        keys = q.get("keys", [""])
        img_rows.append([keys[0], _fmt_num(q.get("clicks", 0)), _fmt_num(q.get("impressions", 0)),
                         f"{q.get('ctr', 0):.1%}", f"{q.get('position', 0):.1f}"])
    if img_rows:
        add_table(s, ["Top Image Query", "Clicks", "Impressions", "CTR", "Position"],
                  img_rows,
                  [5.8, 1.4, 1.8, 1.4, 1.9], start_y=5.0)

    # --- Slide 12: Performance Overview ---
    s = header_slide("PERFORMANCE OVERVIEW", f"Web search performance totals for the period: {start_date} to {end_date}")
    total_clicks, total_impr, total_ctr, avg_pos = _totals(perf_daily)
    kpi_cards(s, [
        ("Total Clicks", total_clicks, "#E8A020"),
        ("Total Impressions", total_impr, "#2980B9"),
        ("Avg CTR", total_ctr, "#27AE60"),
        ("Avg Position", round(avg_pos, 1) if avg_pos else 0, "#8E44AD"),
    ])

    # --- Slide 13: Top Queries ---
    s = header_slide("TOP QUERIES",
        "Top 10 queries driving impressions and clicks. Flag = below position benchmark "
        "(pos 4-10 should achieve >3% CTR). Several high-impression queries with low CTR "
        "represent optimisation opportunities.")
    q_rows = []
    for i, q in enumerate(top_queries[:10]):
        keys = q.get("keys", [""])
        q_rows.append([str(i+1), keys[0], _fmt_num(q.get("clicks", 0)),
                       _fmt_num(q.get("impressions", 0)),
                       f"{q.get('ctr', 0):.1%}", f"{q.get('position', 0):.1f}"])
    add_table(s, ["#", "Query", "Clicks", "Impressions", "CTR", "Position"],
              q_rows or [["", "No data", "", "", "", ""]],
              [0.5, 5.8, 1.4, 1.8, 1.4, 1.4])

    # --- Slide 14: Top Pages ---
    s = header_slide("TOP PAGES", "Top 10 pages by clicks during the period.")
    p_rows = []
    for i, pg in enumerate(top_pages[:10]):
        keys = pg.get("keys", [""])
        p_rows.append([str(i+1), keys[0], _fmt_num(pg.get("clicks", 0)),
                       _fmt_num(pg.get("impressions", 0)),
                       f"{pg.get('ctr', 0):.1%}", f"{pg.get('position', 0):.1f}"])
    add_table(s, ["#", "Page", "Clicks", "Impressions", "CTR", "Position"],
              p_rows or [["", "No data", "", "", "", ""]],
              [0.5, 5.8, 1.4, 1.8, 1.4, 1.4])

    # --- Slide 15: Keyword Opportunities ---
    s = header_slide("KEYWORD OPPORTUNITIES",
        "Queries with high impression volume but low CTR represent immediate optimisation opportunities. "
        "Improving title tags and meta descriptions for these terms can unlock clicks without new rankings.")
    opps = sorted([q for q in top_queries
                   if q.get("impressions", 0) >= 30 and q.get("ctr", 0) < 0.03],
                  key=lambda x: x.get("impressions", 0), reverse=True)[:10]
    opp_rows = []
    for q in opps:
        keys = q.get("keys", [""])
        pos = q.get("position", 0)
        if pos <= 5:
            opp = "High - Title/Meta tune"
        elif pos <= 15:
            opp = "Medium - Content boost"
        else:
            opp = "Long-term"
        opp_rows.append([keys[0], _fmt_num(q.get("impressions", 0)),
                         f"{q.get('ctr', 0):.1%}", f"{pos:.1f}", opp])
    add_table(s, ["Query", "Impressions", "CTR", "Position", "Opportunity"],
              opp_rows or [["No clear opportunities in the top queries - CTR looks healthy.", "", "", "", ""]],
              [4.5, 1.7, 1.4, 1.4, 3.3])

    # --- Screenshot slides with definitions (matches extension format) ---
    gsc_statuses = screenshots.get("_statuses", {})
    SHOT_SLIDES = [
        ("manual", "MANUAL ACTION",
         "Google issues a manual action against a site when a human reviewer at Google has determined "
         "that pages on the site are not compliant with Google's webmaster quality guidelines."),
        ("security", "SECURITY ISSUES",
         "If a Google evaluation determines that a site was hacked, or exhibits behaviour that could "
         "harm visitors, the Security Issues report will show Google's findings."),
        ("removals", "REMOVALS",
         "Checks for active temporary removal requests, outdated content removals, or SafeSearch "
         "filtering applied to this property."),
    ]
    for shot_key, title, desc in SHOT_SLIDES:
        img_path = screenshots.get(shot_key, "")
        status_text = gsc_statuses.get(shot_key, "")
        # Always emit the Manual Action / Security / Removals slide - never skip it. If a
        # screenshot couldn't be captured, show a "please check this manually" note instead
        # of silently dropping the section (Google's most-looked-at checks must appear).
        s = header_slide(title, desc)
        if status_text:
            color = C("#2E7D32") if "no issue" in status_text.lower() or "no removal" in status_text.lower() else C("#C62828")
            _text(s, f"Status: {status_text}", 0.5, 1.65, 12.3, 0.4, 16, "Calibri", color, bold=True)
        if img_path and os.path.exists(img_path):
            from PIL import Image
            with Image.open(img_path) as im:
                iw, ih = im.size
            aspect = iw / ih
            img_top = 2.4 if status_text else 2.2
            img_h_avail = 4.4 if status_text else 4.6
            target_w = Inches(12.33)
            target_h = Inches(img_h_avail)
            if aspect > (12.33 / img_h_avail):
                fw = target_w; fh = int(target_w / aspect)
            else:
                fh = target_h; fw = int(target_h * aspect)
            cx = Inches(0.5) + (target_w - fw) // 2
            cy = Inches(img_top) + (target_h - fh) // 2
            _EMU = 914400
            _rect(s, cx / _EMU - 0.03, cy / _EMU - 0.03, fw / _EMU + 0.06, fh / _EMU + 0.06, "#000000")
            s.shapes.add_picture(img_path, cx, cy, fw, fh)
        else:
            _text(s, "Please check this manually in Google Search Console.",
                  0.5, 4.0, 12.33, 0.6, 20, "Calibri", C("#C62828"), bold=True,
                  align=PP_ALIGN.CENTER)

    # --- Slide 19: Thank You ---
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#165060")
    _rect(s, 0, 0, 0.4, 7.5, "#C9A84C")
    _text(s, "THANK YOU", 1.2, 2.8, 10, 1.0, 48, "Trebuchet MS", WHITE, bold=True)
    _rect(s, 1.2, 4.0, 4, 0.06, "#C9A84C")
    _text(s, f"GSC Audit Report - {domain}", 1.2, 4.3, 10, 0.5, 18, "Calibri", GOLD)

    prs.save(out_path)
    log_fn(f"  James Full report saved: {os.path.basename(out_path)}")
    return out_path


# --- James Short (8 slides) ---

def build_james_short(data, out_path, log_fn=None):
    if log_fn is None:
        log_fn = print
    Presentation, Inches, Pt, Emu, RGBColor, PP_ALIGN, MSO_ANCHOR = _init_pptx()

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    C = lambda h: RGBColor(int(h[1:3],16), int(h[3:5],16), int(h[5:7],16))
    BG = C("#00292E"); PANEL = C("#054854"); CARD = C("#107082")
    TEAL_MD = C("#64B2C1"); BEIGE = C("#F0CDA1")
    WHITE = RGBColor(0xFF,0xFF,0xFF); YELLOW = C("#FFFF00")

    domain = data.get("domain", "")
    screenshots = data.get("screenshots", {})

    def screenshot_slide(title, desc, shot_key, status_text=""):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        _rect(s, 0, 0, 13.33, 7.5, "#00292E")
        _rect(s, 11.5, 0, 1.83, 0.28, "#F0CDA1")
        _text(s, title, 0.689, 0.25, 12.0, 0.70, 32, "Calibri", WHITE, bold=True)
        _rect(s, 0.689, 0.87, 5.5, 0.05, "#F0CDA1")
        if desc:
            _text(s, desc, 0.622, 1.06, 12.0, 0.4, 20, "Calibri", TEAL_MD)
        if status_text:
            txb = _text(s, "Status: ", 0.622, 1.96, 2.0, 0.3, 16, "Calibri", WHITE)
            _text(s, status_text, 2.5, 1.96, 5.0, 0.3, 16, "Calibri", YELLOW, bold=True)

        # Screenshot frame
        _rect(s, 0.38, 2.55, 12.57, 4.65, "#F0CDA1")
        _rect(s, 0.42, 2.59, 12.49, 4.57, "#00292E")

        img_path = screenshots.get(shot_key, "")
        if img_path and os.path.exists(img_path):
            from PIL import Image
            with Image.open(img_path) as im:
                iw, ih = im.size
            aspect = iw / ih
            target_w = Inches(12.33); target_h = Inches(4.4)
            if aspect > (12.33/4.4):
                fw = target_w; fh = int(target_w / aspect)
            else:
                fh = target_h; fw = int(target_h * aspect)
            cx = Inches(0.5) + (target_w - fw) // 2
            cy = Inches(2.7) + (target_h - fh) // 2
            _EMU = 914400
            _rect(s, cx / _EMU - 0.03, cy / _EMU - 0.03, fw / _EMU + 0.06, fh / _EMU + 0.06, "#000000")
            s.shapes.add_picture(img_path, cx, cy, fw, fh)
        else:
            _text(s, "Please check this manually", 3, 4.5, 7, 0.5, 18, "Calibri",
                  TEAL_MD, align=PP_ALIGN.CENTER)
        return s

    # Slide 1: Title
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#00292E")
    _rect(s, 0, 0, 3.2, 7.5, "#054854")
    _rect(s, 3.2, 0, 0.06, 7.5, "#F0CDA1")
    _text(s, "GOOGLE SEARCH CONSOLE", 4.0, 2.5, 9.0, 0.85, 38, "Calibri", WHITE, bold=True)
    _rect(s, 4.0, 3.43, 4.5, 0.06, "#F0CDA1")
    _text(s, "AUDIT REPORT", 4.0, 3.5, 9.0, 0.85, 38, "Calibri", WHITE, bold=True)
    _rect(s, 4.0, 4.72, 7.0, 0.65, "#107082")
    _text(s, domain, 4.1, 4.72, 6.8, 0.65, 18, "Calibri", BEIGE, bold=True, italic=True)
    _rect(s, 4.0, 5.42, 3.2, 0.05, "#F0CDA1")

    # Slide 2: Introduction
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#00292E")
    _rect(s, 8.35, 0, 4.98, 7.5, "#054854")
    _rect(s, 7.0, 1.75, 1.1, 1.1, "#F0CDA1")
    _rect(s, 7.15, 1.9, 0.85, 0.85, "#107082")
    _rect(s, 1.255, 2.988, 7.549, 3.838, "#054854")
    _text(s, "INTRODUCTION", 3.089, 3.498, 5.015, 0.818, 44, "Calibri", WHITE, bold=True)
    _rect(s, 1.961, 4.738, 4.488, 0.05, "#F0CDA1")
    _text(s, "Reviewing the search console for the website is one of the major aspects of our work as we "
             "check the webmaster for all the important parameters like traffic, manual action, security issue, "
             "etc. to check if all are performing well or not so that we can take steps if required. "
             "This 3rd phase report is just for acknowledgment!",
          1.34, 4.88, 7.2, 1.82, 13, "Calibri", WHITE)
    _rect(s, 1.717, 6.457, 6.625, 0.05, "#F0CDA1")

    # Slides 3-7: Screenshots
    gsc_statuses = screenshots.get("_statuses", {})
    screenshot_slide("SITEMAP",
        "A sitemap is a file on your site that tells Google which pages we should know about.",
        "sitemap")
    screenshot_slide("PERFORMANCE",
        "The Performance report shows clicks, impressions, CTR, and average position from Google Search.",
        "perf")
    screenshot_slide("MANUAL ACTION",
        "Google issues a manual action against a site when a human reviewer at Google has determined "
        "that pages on the site are not compliant with Google's webmaster quality guidelines.",
        "manual", status_text=gsc_statuses.get("manual", ""))
    screenshot_slide("SECURITY ISSUE",
        "If a Google evaluation determines that a site was hacked, or exhibits behaviour that could "
        "harm visitors, the Security Issues report will show Google's finding.",
        "security", status_text=gsc_statuses.get("security", ""))
    screenshot_slide("CHECK ANY PAGE FOUND IN REMOVAL",
        "Checks for any pages that have been temporarily or permanently removed from Google Search results.",
        "removals", status_text=gsc_statuses.get("removals", ""))

    # Slide 8: Thank You
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#00292E")
    _rect(s, 9.8, 0, 3.53, 7.5, "#054854")
    _rect(s, 9.8, 0, 0.06, 7.5, "#64B2C1")
    _text(s, "THANK YOU", 0.9, 2.6, 9.3, 1.4, 60, "Calibri", WHITE, bold=True)
    _rect(s, 1.317, 4.147, 3.796, 0.05, "#F0CDA1")

    prs.save(out_path)
    log_fn(f"  James Short report saved: {os.path.basename(out_path)}")
    return out_path


# --- Sigma (10 slides) ---

def build_sigma(data, out_path, log_fn=None):
    if log_fn is None:
        log_fn = print
    Presentation, Inches, Pt, Emu, RGBColor, PP_ALIGN, MSO_ANCHOR = _init_pptx()

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    C = lambda h: RGBColor(int(h[1:3],16), int(h[3:5],16), int(h[5:7],16))
    CREAM = C("#EFEDE3"); INK = C("#191B0E"); INK_SOFT = C("#6B6A5C")
    GOLD = C("#E6C069"); GOLD_DK = C("#B8923B"); GREEN = C("#00B050"); RED = C("#C00000")
    WHITE = RGBColor(0xFF,0xFF,0xFF); ROW_ALT = C("#F6F2E8")

    domain = data.get("domain", "")
    property_url = data.get("propertyUrl", data.get("property_url", ""))
    screenshots = data.get("screenshots", {})
    top_queries = data.get("topQueries", data.get("top_queries", []))
    top_pages = data.get("topPages", data.get("top_pages", []))
    generated = data.get("generatedDate", datetime.now().strftime("%B %d, %Y"))

    def header_slide(title, desc=""):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        _rect(s, 0, 0, 13.33, 7.5, "#EFEDE3")
        _rect(s, 11.5, 0, 1.83, 0.28, "#E6C069")
        _text(s, title, 0.689, 0.25, 12.0, 0.6, 32, "Calibri", INK, bold=True)
        _rect(s, 0.689, 0.95, 5.5, 0.05, "#E6C069")
        if desc:
            _text(s, desc, 0.689, 1.1, 12.0, 0.4, 16, "Calibri", INK_SOFT)
        return s

    def screenshot_slide(title, shot_key, desc="", status_text=""):
        s = header_slide(title, desc)
        if status_text:
            color = GREEN if "no issue" in status_text.lower() or "no removal" in status_text.lower() else RED
            _text(s, f"Status: {status_text}", 0.689, 1.65, 12.0, 0.4, 16, "Calibri", color, bold=True)
        _rect(s, 0.38, 2.55, 12.57, 4.65, "#E6C069")
        _rect(s, 0.42, 2.59, 12.49, 4.57, "#EFEDE3")
        img_path = screenshots.get(shot_key, "")
        if img_path and os.path.exists(img_path):
            from PIL import Image
            with Image.open(img_path) as im:
                iw, ih = im.size
            aspect = iw / ih
            tw = Inches(12.33); th = Inches(4.4)
            if aspect > (12.33/4.4): fw = tw; fh = int(tw / aspect)
            else: fh = th; fw = int(th * aspect)
            cx = Inches(0.5) + (tw - fw) // 2
            cy = Inches(2.7) + (th - fh) // 2
            s.shapes.add_picture(img_path, cx, cy, fw, fh)
        else:
            _text(s, "Please check this manually", 3, 4.5, 7, 0.5, 18, "Calibri",
                  INK_SOFT, align=PP_ALIGN.CENTER)
        return s

    def data_table(slide, headers, rows, col_widths, y=2.1):
        from pptx.util import Inches as I, Pt as P
        total_w = sum(col_widths)
        tbl_shape = slide.shapes.add_table(
            len(rows) + 1, len(headers), I(0.5), I(y), I(total_w), I(0.35 * (len(rows) + 1))
        )
        table = tbl_shape.table
        for i, w in enumerate(col_widths):
            table.columns[i].width = I(w)
        for i, h in enumerate(headers):
            cell = table.cell(0, i)
            cell.text = h
            for p in cell.text_frame.paragraphs:
                for r in p.runs:
                    r.font.size = P(11); r.font.bold = True; r.font.name = "Calibri"
                    r.font.color.rgb = INK
            cell.fill.solid()
            cell.fill.fore_color.rgb = GOLD
        for ri, row in enumerate(rows):
            for ci, val in enumerate(row):
                cell = table.cell(ri+1, ci)
                cell.text = str(val)
                for p in cell.text_frame.paragraphs:
                    for r in p.runs:
                        r.font.size = P(10); r.font.name = "Calibri"; r.font.color.rgb = INK
                if ri % 2 == 1:
                    cell.fill.solid()
                    cell.fill.fore_color.rgb = ROW_ALT

    # Slide 1: Title
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#EFEDE3")
    _rect(s, 0, 0, 13.33, 0.35, "#E6C069")
    _rect(s, 0, 7.15, 13.33, 0.35, "#E6C069")
    _text(s, "WEBMASTER AUDIT REPORT", 0, 2.8, 13.33, 0.9, 44, "Calibri", INK,
          bold=True, align=PP_ALIGN.CENTER)
    _text(s, domain, 0, 4.0, 13.33, 0.5, 22, "Calibri", GREEN, align=PP_ALIGN.CENTER)
    _text(s, f"Generated: {generated}", 0, 4.7, 13.33, 0.4, 14, "Calibri",
          INK_SOFT, align=PP_ALIGN.CENTER)

    # Slide 2: Introduction
    s = header_slide("INTRODUCTION")
    _rect(s, 0.689, 1.5, 0.12, 4.5, "#E6C069")
    _text(s, "Reviewing the Search Console for the website is one of the major aspects of our work. "
             "We check the webmaster for all the important parameters - traffic & performance, "
             "sitemaps, manual actions, security issues and removals - to confirm everything is "
             "performing well, so corrective steps can be taken if required. "
             "This report is shared for acknowledgement of the website's current Search Console health.",
          1.0, 1.6, 11.5, 3.0, 18, "Calibri", INK)

    # Slide 3: Performance screenshot
    screenshot_slide("PERFORMANCE", "perf",
        "The Performance report shows clicks, impressions, CTR and average position from Google Search over the reporting period.")

    # Slide 4: Top Queries table
    s = header_slide("TOP QUERIES", f"The top search queries driving impressions and clicks during the reporting period.")
    q_rows = []
    for q in top_queries:
        keys = q.get("keys", [""])
        q_rows.append([keys[0], _fmt_num(q.get("clicks", 0)),
                       _fmt_num(q.get("impressions", 0)),
                       f"{q.get('ctr', 0):.1%}", f"{q.get('position', 0):.1f}"])
    data_table(s, ["Query", "Clicks", "Impressions", "CTR", "Position"],
               q_rows or [["No query data available", "-", "-", "-", "-"]],
               [6.05, 1.4, 1.8, 1.3, 1.4])

    # Slide 5: Top Pages table
    s = header_slide("TOP PAGES", "The top pages by clicks during the reporting period.")
    pg_rows = []
    for pg in top_pages:
        keys = pg.get("keys", [""])
        pg_rows.append([keys[0][:50], _fmt_num(pg.get("clicks", 0)),
                        _fmt_num(pg.get("impressions", 0)),
                        f"{pg.get('ctr', 0):.1%}", f"{pg.get('position', 0):.1f}"])
    data_table(s, ["Page", "Clicks", "Impressions", "CTR", "Position"],
               pg_rows or [["No page data available", "-", "-", "-", "-"]],
               [6.05, 1.4, 1.8, 1.3, 1.4])

    # Slides 6-9: Screenshots
    gsc_statuses = screenshots.get("_statuses", {})
    screenshot_slide("SITEMAP", "sitemap",
        "A sitemap is a file on your site that tells Google which pages we should know about.")
    screenshot_slide("MANUAL ACTION", "manual",
        "Google issues a manual action against a site when a human reviewer at Google has determined "
        "that pages on the site are not compliant with Google's webmaster quality guidelines.",
        status_text=gsc_statuses.get("manual", ""))
    screenshot_slide("SECURITY ISSUE", "security",
        "If a Google evaluation determines that a site was hacked, or exhibits behaviour that could "
        "harm visitors or their computer, the Security Issues report will show Google's finding.",
        status_text=gsc_statuses.get("security", ""))
    screenshot_slide("CHECK ANY PAGE FOUND IN REMOVAL", "removals",
        "Checks for any pages that have been temporarily or permanently removed from Google Search results.",
        status_text=gsc_statuses.get("removals", ""))

    # Slide 10: Thank You
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#EFEDE3")
    _rect(s, 0, 0, 13.33, 0.35, "#E6C069")
    _rect(s, 0, 7.15, 13.33, 0.35, "#E6C069")
    _text(s, "THANK YOU", 0, 3.0, 13.33, 1.0, 60, "Calibri", INK,
          bold=True, align=PP_ALIGN.CENTER)
    _rect(s, 4.66, 4.3, 4.0, 0.06, "#E6C069")

    prs.save(out_path)
    log_fn(f"  Sigma report saved: {os.path.basename(out_path)}")
    return out_path


# --- Omega (8 slides) ---

def build_omega(data, out_path, log_fn=None):
    if log_fn is None:
        log_fn = print
    Presentation, Inches, Pt, Emu, RGBColor, PP_ALIGN, MSO_ANCHOR = _init_pptx()

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    C = lambda h: RGBColor(int(h[1:3],16), int(h[3:5],16), int(h[5:7],16))
    NAVY = C("#1B2A41"); NAVY_DARK = C("#0F1A2C"); BRONZE = C("#B08D57")
    BRONZE_SOFT = C("#D4B891"); OFF_WHITE = C("#F8F7F4")
    TEXT_DARK = C("#2C2C2C"); TEXT_SOFT = C("#6B7280"); BORDER = C("#E5E0D5")
    STATUS_OK = C("#4A7C59")
    WHITE = RGBColor(0xFF,0xFF,0xFF)

    domain = data.get("domain", "")
    screenshots = data.get("screenshots", {})

    def header_slide(title, desc=""):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        _rect(s, 0, 0, 13.33, 7.5, "#F8F7F4")
        _rect(s, 0, 0, 13.33, 1.2, "#1B2A41")
        _rect(s, 0, 1.2, 13.33, 0.06, "#B08D57")
        _rect(s, 0, 7.1, 13.33, 0.4, "#1B2A41")
        _text(s, title.upper(), 0.5, 0.3, 12.3, 0.6, 28, "Georgia", OFF_WHITE,
              bold=True, char_spacing=2)
        if desc:
            _text(s, desc, 0.5, 1.5, 12.3, 0.4, 14, "Calibri", TEXT_SOFT, italic=True)
        return s

    def screenshot_slide(title, shot_key, desc="", status_text=""):
        s = header_slide(title, desc)
        if status_text:
            color = STATUS_OK if "no issue" in status_text.lower() or "no removal" in status_text.lower() else C("#C62828")
            _text(s, f"Status: {status_text}", 0.5, 1.85, 12.3, 0.35, 16, "Calibri", color, bold=True)
        # White card frame
        _rect(s, 0.7, 2.15, 11.93, 4.85, "#FFFFFF")
        img_path = screenshots.get(shot_key, "")
        if img_path and os.path.exists(img_path):
            from PIL import Image
            with Image.open(img_path) as im:
                iw, ih = im.size
            aspect = iw / ih
            tw = Inches(11.73); th = Inches(4.65)
            if aspect > (11.73/4.65): fw = tw; fh = int(tw / aspect)
            else: fh = th; fw = int(th * aspect)
            cx = Inches(0.8) + (tw - fw) // 2
            cy = Inches(2.25) + (th - fh) // 2
            # Thin blue frame behind the screenshot (matches the reference report
            # format, which borders every embedded screenshot).
            border = Inches(0.02)
            _rect_emu(s, cx - border, cy - border, fw + 2 * border, fh + 2 * border, "#1B6FD6")
            s.shapes.add_picture(img_path, cx, cy, fw, fh)
        else:
            _text(s, "Please check this manually", 3, 4.5, 7, 0.5, 18, "Calibri",
                  TEXT_SOFT, align=PP_ALIGN.CENTER)
        return s

    # Slide 1: Title
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#F8F7F4")
    _rect(s, 0, 0, 13.33, 0.5, "#B08D57")
    _rect(s, 0, 7.0, 13.33, 0.5, "#1B2A41")
    _text(s, "WEBMASTER AUDIT REPORT", 0, 2.8, 13.33, 0.8, 40, "Georgia", TEXT_DARK,
          bold=True, align=PP_ALIGN.CENTER)
    _rect(s, 5.66, 3.8, 2.0, 0.06, "#B08D57")
    _text(s, domain, 0, 4.2, 13.33, 0.5, 24, "Calibri", TEXT_DARK,
          italic=True, align=PP_ALIGN.CENTER)

    # Slide 2: Introduction
    s = header_slide("Introduction")
    _text(s, "Reviewing the search console for the website is one of the major aspects of our work. "
             "We check the webmaster for all the important parameters, including sitemap health, "
             "manual actions, performance, and security issues, to confirm that the website is "
             "functioning correctly and free of errors.",
          0.5, 2.0, 12.3, 2.0, 16, "Calibri", TEXT_DARK)
    _text(s, f"Domain: {domain}", 0.5, 4.5, 12.3, 0.5, 18, "Calibri", NAVY, bold=True)

    # Slides 3-6: Screenshots
    gsc_statuses = screenshots.get("_statuses", {})
    screenshot_slide("Check Error in Sitemap", "sitemap",
        "A sitemap is a record on your site that uncovers to Google which pages we should consider.")
    screenshot_slide("Check Manual Action", "manual",
        "Manual action is a penalty imposed by Google for not following the webmaster guidelines.",
        status_text=gsc_statuses.get("manual", ""))
    screenshot_slide("Check Performance Issue", "perf",
        "The Performance Report shows important metrics about how your site performs in Google Search Results.")
    screenshot_slide("Check Security Issue", "security",
        "The Security Issues report in Search Console alerts webmasters about malicious behaviour on their websites.",
        status_text=gsc_statuses.get("security", ""))

    # Slide 7: Other Issues
    s = header_slide("Check Other Issue if in Webmaster",
        "Reviewed the Removals report and any additional Search Console alerts for the property.")
    removals_status = gsc_statuses.get("removals", "")
    if removals_status:
        color = STATUS_OK if "no removal" in removals_status.lower() else C("#C62828")
        _text(s, f"Status: {removals_status}", 0.5, 1.85, 12.3, 0.35, 16, "Calibri", color, bold=True)
    img_path = screenshots.get("removals", "")
    if img_path and os.path.exists(img_path):
        # Image ends at ~6.35 so the caption below (y=6.5) never overlaps it.
        _rect(s, 0.7, 2.15, 11.93, 4.2, "#FFFFFF")
        from PIL import Image
        with Image.open(img_path) as im:
            iw, ih = im.size
        aspect = iw / ih
        tw = Inches(11.73); th = Inches(4.0)
        if aspect > (11.73/4.0): fw = tw; fh = int(tw / aspect)
        else: fh = th; fw = int(th * aspect)
        cx = Inches(0.8) + (tw - fw) // 2
        cy = Inches(2.25) + (th - fh) // 2
        s.shapes.add_picture(img_path, cx, cy, fw, fh)
    else:
        _rect(s, 3.5, 3.3, 6.3, 1.2, "#FFFFFF")
        _text(s, "Not Found", 3.5, 3.3, 6.3, 1.2, 32, "Georgia", STATUS_OK,
              bold=True, align=PP_ALIGN.CENTER)
    _text(s, "No additional issues detected in the Search Console webmaster reports for this property.",
          0.5, 6.5, 12.3, 0.45, 12, "Calibri", TEXT_DARK, align=PP_ALIGN.CENTER)

    # Slide 8: Thank You
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#1B2A41")
    _rect(s, 0, 3.4, 13.33, 0.04, "#B08D57")
    _text(s, "THANK YOU", 1.5, 2.5, 10.3, 1.0, 56, "Georgia", BRONZE_SOFT,
          bold=True, align=PP_ALIGN.CENTER, char_spacing=8)
    _text(s, domain, 1.5, 3.7, 10.3, 0.5, 18, "Calibri", WHITE, align=PP_ALIGN.CENTER)

    prs.save(out_path)
    log_fn(f"  Omega report saved: {os.path.basename(out_path)}")
    return out_path


# --- Neon (8 slides) ---

def build_neon(data, out_path, log_fn=None):
    if log_fn is None:
        log_fn = print
    Presentation, Inches, Pt, Emu, RGBColor, PP_ALIGN, MSO_ANCHOR = _init_pptx()

    prs = Presentation()
    prs.slide_width = Inches(13.33)
    prs.slide_height = Inches(7.5)

    C = lambda h: RGBColor(int(h[1:3],16), int(h[3:5],16), int(h[5:7],16))
    DARK = C("#0F1F2E"); DARK_MID = C("#162D40"); OFF_WHITE = C("#F4F7FA")
    TEAL = C("#B0BEC5"); TEAL_SOFT = C("#CFD8DC"); TEAL_DIM = C("#78909C")
    GOLD_N = C("#FFC100"); GOLD_SOFT = C("#FFD44D")
    TEXT_DARK = C("#1A2E3D"); TEXT_MID = C("#2D4A62")
    TEXT_SOFT = C("#5A7A8F"); TEXT_LIGHT = C("#C8D8E4"); BORDER_N = C("#D8E6F0")
    WHITE = RGBColor(0xFF,0xFF,0xFF)

    domain = data.get("domain", "")
    screenshots = data.get("screenshots", {})

    accent_colors = {"sitemap": TEAL, "manual": GOLD_N, "perf": TEAL_SOFT, "security": GOLD_SOFT}

    def header_slide(title, desc=""):
        s = prs.slides.add_slide(prs.slide_layouts[6])
        _rect(s, 0, 0, 13.33, 7.5, "#F4F7FA")
        _rect(s, 0, 0, 13.33, 1.3, "#0F1F2E")
        _rect(s, 0, 0, 0.18, 1.3, "#B0BEC5")
        _rect(s, 0, 1.25, 13.33, 0.05, "#FFC100")
        _rect(s, 0, 7.2, 13.33, 0.3, "#0F1F2E")
        _rect(s, 0, 7.2, 0.18, 0.3, "#FFC100")
        _text(s, title.upper(), 0.5, 0.35, 12.3, 0.6, 28, "Trebuchet MS", WHITE,
              bold=True, char_spacing=3)
        if desc:
            _text(s, desc, 0.5, 1.45, 12.3, 0.4, 13, "Calibri", TEXT_SOFT, italic=True)
        return s

    def screenshot_slide(title, shot_key, desc="", accent_hex="#B0BEC5", status_text=""):
        s = header_slide(title, desc)
        if status_text:
            color = C("#2E7D32") if "no issue" in status_text.lower() or "no removal" in status_text.lower() else C("#C62828")
            _text(s, f"Status: {status_text}", 0.5, 1.85, 12.3, 0.35, 16, "Calibri", color, bold=True)
        # Frame
        _rect(s, 0.5, 2.1, 12.33, 4.85, "#FFFFFF")
        _rect(s, 0.5, 2.1, 12.33, 0.1, accent_hex)
        img_path = screenshots.get(shot_key, "")
        if img_path and os.path.exists(img_path):
            from PIL import Image
            with Image.open(img_path) as im:
                iw, ih = im.size
            aspect = iw / ih
            tw = Inches(12.21); th = Inches(4.65)
            if aspect > (12.21/4.65): fw = tw; fh = int(tw / aspect)
            else: fh = th; fw = int(th * aspect)
            cx = Inches(0.56) + (tw - fw) // 2
            cy = Inches(2.25) + (th - fh) // 2
            s.shapes.add_picture(img_path, cx, cy, fw, fh)
        else:
            _text(s, "Please check this manually", 3, 4.5, 7, 0.5, 18, "Calibri",
                  TEXT_SOFT, align=PP_ALIGN.CENTER)
        return s

    # Slide 1: Title
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#0F1F2E")
    _rect(s, 0, 0, 0.18, 7.5, "#B0BEC5")
    # Gold top-right L
    _rect(s, 12.0, 0, 1.33, 0.15, "#FFC100")
    _rect(s, 13.18, 0, 0.15, 1.5, "#FFC100")
    # Teal bottom-left
    _rect(s, 0, 7.0, 1.5, 0.15, "#B0BEC5")
    _text(s, "WEBMASTER", 1.0, 2.3, 11.0, 1.0, 54, "Trebuchet MS", TEXT_LIGHT, bold=True)
    _text(s, "AUDIT REPORT", 1.0, 3.3, 11.0, 1.0, 54, "Trebuchet MS", TEAL, bold=True)
    _rect(s, 1.0, 4.6, 4.5, 0.06, "#FFC100")
    _text(s, domain, 1.0, 5.0, 11.0, 0.5, 26, "Trebuchet MS", GOLD_SOFT)

    # Slide 2: Introduction
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#F4F7FA")
    _rect(s, 0, 0, 13.33, 1.3, "#0F1F2E")
    _rect(s, 0, 0, 0.18, 1.3, "#B0BEC5")
    _rect(s, 0, 1.25, 13.33, 0.05, "#FFC100")
    _text(s, "INTRODUCTION", 0.5, 0.35, 12.3, 0.6, 28, "Trebuchet MS", WHITE,
          bold=True, char_spacing=3)
    _text(s, "Reviewing the Search Console for the website is one of the major aspects of our work. "
             "We check the webmaster for all important parameters, including sitemap health, manual actions, "
             "performance issues, and security issues, to confirm the website is functioning correctly "
             "and is free of errors.",
          0.7, 1.6, 11.9, 1.8, 16, "Calibri", TEXT_MID)
    # Domain card
    _rect(s, 0.5, 3.5, 12.33, 0.8, "#0F1F2E")
    _rect(s, 0.5, 3.5, 0.12, 0.8, "#B0BEC5")
    _text(s, f"Domain: {domain}", 0.8, 3.55, 11.8, 0.7, 16, "Calibri", WHITE)
    # Section preview boxes
    sections = [("Sitemap", "#B0BEC5"), ("Manual Action", "#FFC100"),
                ("Performance", "#CFD8DC"), ("Security", "#FFD44D")]
    for i, (label, clr) in enumerate(sections):
        bx = 0.5 + i * 3.1
        _rect(s, bx, 4.8, 2.9, 1.5, "#FFFFFF")
        _rect(s, bx, 4.8, 2.9, 0.08, clr)
        _text(s, label, bx + 0.2, 5.1, 2.5, 0.4, 13, "Calibri", TEXT_MID, bold=True)

    # Slides 3-6: Screenshots
    gsc_statuses = screenshots.get("_statuses", {})
    screenshot_slide("Sitemap Check", "sitemap",
        "A sitemap guides Google on which pages to crawl and index. We review it for errors or missing URLs.",
        "#B0BEC5")
    screenshot_slide("Manual Action Check", "manual",
        "A manual action is a Google penalty for violating webmaster guidelines. This should always be clean.",
        "#FFC100", status_text=gsc_statuses.get("manual", ""))
    screenshot_slide("Performance Check", "perf",
        "The Performance report shows clicks, impressions, CTR, and average position from Google Search.",
        "#CFD8DC")
    screenshot_slide("Security Issues Check", "security",
        "Security issues alert about hacked content, malware, or deceptive pages that may harm users.",
        "#FFD44D", status_text=gsc_statuses.get("security", ""))

    # Slide 7: Other Webmaster Checks
    s = header_slide("Other Webmaster Checks",
        "Reviewed the Removals report and any additional Search Console alerts for this property.")
    removals_status = gsc_statuses.get("removals", "")
    if removals_status:
        color = C("#2E7D32") if "no removal" in removals_status.lower() else C("#C62828")
        _text(s, f"Status: {removals_status}", 0.5, 1.85, 12.3, 0.35, 16, "Calibri", color, bold=True)
    img_path = screenshots.get("removals", "")
    if img_path and os.path.exists(img_path):
        # Image ends at ~6.3 so the caption below (y=6.5) never overlaps it.
        _rect(s, 0.5, 2.1, 12.33, 4.2, "#FFFFFF")
        _rect(s, 0.5, 2.1, 12.33, 0.1, "#B0BEC5")
        from PIL import Image
        with Image.open(img_path) as im:
            iw, ih = im.size
        aspect = iw / ih
        tw = Inches(12.21); th = Inches(4.0)
        if aspect > (12.21/4.0): fw = tw; fh = int(tw / aspect)
        else: fh = th; fw = int(th * aspect)
        cx = Inches(0.56) + (tw - fw) // 2
        cy = Inches(2.2) + (th - fh) // 2
        s.shapes.add_picture(img_path, cx, cy, fw, fh)
    else:
        _rect(s, 4.16, 3.0, 5.0, 1.7, "#0F1F2E")
        _rect(s, 4.16, 3.0, 5.0, 0.08, "#B0BEC5")
        _rect(s, 4.16, 4.62, 5.0, 0.08, "#FFC100")
        _text(s, "NOT FOUND", 4.16, 3.0, 5.0, 1.7, 40, "Trebuchet MS", TEAL,
              align=PP_ALIGN.CENTER, char_spacing=8)
    _text(s, "No additional issues detected in Search Console for this property.",
          0.7, 6.5, 11.9, 0.45, 12, "Calibri", TEXT_MID, align=PP_ALIGN.CENTER)

    # Slide 8: Thank You
    s = prs.slides.add_slide(prs.slide_layouts[6])
    _rect(s, 0, 0, 13.33, 7.5, "#0F1F2E")
    _rect(s, 13.15, 0, 0.18, 7.5, "#B0BEC5")
    # Gold top-left L
    _rect(s, 0, 0, 1.5, 0.15, "#FFC100")
    _rect(s, 0, 0, 0.15, 1.5, "#FFC100")
    _text(s, "THANK", 0.55, 1.8, 12.5, 1.2, 72, "Trebuchet MS", TEXT_LIGHT, bold=True,
          align=PP_ALIGN.CENTER)
    _text(s, "YOU", 0.55, 2.9, 12.5, 1.2, 72, "Trebuchet MS", TEAL, bold=True,
          align=PP_ALIGN.CENTER)
    _rect(s, 5.16, 4.3, 3.0, 0.05, "#FFC100")
    _text(s, domain, 0.55, 4.5, 12.5, 0.55, 20, "Calibri", GOLD_SOFT,
          align=PP_ALIGN.CENTER)

    prs.save(out_path)
    log_fn(f"  Neon report saved: {os.path.basename(out_path)}")
    return out_path


# --- Xenon K (8 slides) ---
# Portrait A4 deck cloned from the "Xenon K" client reference
# (D:\Report Formats\GSC Audit Report\Xenon K\Webmaster Audit Report Format.pptx).
# Unlike the other 8-slide formats above (landscape 13.33x7.5), this reference is
# a portrait A4 page (8.27x11.69in) with a dark-navy page background (#1F3864),
# a medium-blue header bar (#2E75B6) on every content slide, and pill/oval status
# badges. The reference's tiny badge icons (info / eye / check) are custom PNG
# artwork; those are approximated here with a small white circle + a centered
# glyph rather than bundling new binary image assets - matching this codebase's
# existing convention (see brief_analysis.py's icon_circle()) of drawing every
# report element with plain pptx shapes/text instead of embedded icon images.

def build_xenonk(data, out_path, log_fn=None):
    if log_fn is None:
        log_fn = print
    Presentation, Inches, Pt, Emu, RGBColor, PP_ALIGN, MSO_ANCHOR = _init_pptx()
    from pptx.enum.shapes import MSO_SHAPE

    prs = Presentation()
    prs.slide_width = Inches(8.27)
    prs.slide_height = Inches(11.69)

    C = lambda h: RGBColor(int(h[1:3],16), int(h[3:5],16), int(h[5:7],16))
    BG = C("#1F3864"); BANNER = C("#14264A"); BLUE = C("#2E75B6")
    LIGHT_BLUE = C("#A9C7E8"); WHITE = RGBColor(0xFF,0xFF,0xFF)

    domain = data.get("domain", "")
    screenshots = data.get("screenshots", {})
    gsc_statuses = screenshots.get("_statuses", {})
    perf_daily = data.get("perfDaily", data.get("perf_daily", []))
    generated = data.get("endDate") or datetime.now().strftime("%Y-%m-%d")

    def _oval(slide, x, y, w, h, color):
        shape = slide.shapes.add_shape(MSO_SHAPE.OVAL, Inches(x), Inches(y), Inches(w), Inches(h))
        shape.fill.solid()
        shape.fill.fore_color.rgb = C(color) if isinstance(color, str) else color
        shape.line.fill.background()
        return shape

    def _rrect(slide, x, y, w, h, color):
        shape = slide.shapes.add_shape(MSO_SHAPE.ROUNDED_RECTANGLE, Inches(x), Inches(y), Inches(w), Inches(h))
        shape.fill.solid()
        shape.fill.fore_color.rgb = C(color) if isinstance(color, str) else color
        shape.line.fill.background()
        return shape

    def _parallelogram(slide, x, y, w, h, color):
        shape = slide.shapes.add_shape(MSO_SHAPE.PARALLELOGRAM, Inches(x), Inches(y), Inches(w), Inches(h))
        shape.fill.solid()
        shape.fill.fore_color.rgb = C(color) if isinstance(color, str) else color
        shape.line.fill.background()
        return shape

    def _brand_mark(slide, x, y, w, h, two_tone=True):
        """4 diagonal slashes standing in for the reference's decorative logo mark."""
        n = 4
        slash_w = w / (n * 1.6)
        gap = (w - n * slash_w) / (n - 1) if n > 1 else 0
        colors = ["#2E75B6", "#A9C7E8", "#2E75B6", "#A9C7E8"]
        for i in range(n):
            sx = x + i * (slash_w + gap)
            _parallelogram(slide, sx, y, slash_w, h, colors[i % len(colors)])

    def _icon_badge(slide, cx, cy, d, glyph, glyph_color="#2E75B6", glyph_size=None):
        """White circle with a centered glyph - stand-in for the reference's
        custom info/eye/check icon artwork (see module note above)."""
        r = d / 2.0
        _oval(slide, cx - r, cy - r, d, d, "#FFFFFF")
        if glyph_size is None:
            glyph_size = max(8, int(d * 44))
        tb = _text(slide, glyph, cx - r, cy - r, d, d, glyph_size, "Calibri",
                   glyph_color, bold=True, align=PP_ALIGN.CENTER)
        tb.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        tb.text_frame.word_wrap = False
        return tb

    def _two_run_text(slide, x, y, w, h, label, value, size=13,
                      label_color="#A9C7E8", value_color="#FFFFFF"):
        txBox = slide.shapes.add_textbox(Inches(x), Inches(y), Inches(w), Inches(h))
        tf = txBox.text_frame
        tf.word_wrap = True
        tf.vertical_anchor = MSO_ANCHOR.MIDDLE
        p = tf.paragraphs[0]
        r1 = p.add_run()
        r1.text = label
        r1.font.size = Pt(size); r1.font.name = "Calibri"; r1.font.bold = True
        r1.font.color.rgb = C(label_color)
        r2 = p.add_run()
        r2.text = value
        r2.font.size = Pt(size); r2.font.name = "Calibri"; r2.font.bold = True
        r2.font.color.rgb = C(value_color)
        return txBox

    def bg_slide():
        s = prs.slides.add_slide(prs.slide_layouts[6])
        _rect(s, 0, 0, 8.27, 11.69, "#1F3864")
        return s

    def cover_footer(s):
        _rect(s, 0, 9.90, 8.27, 1.79, "#FFFFFF")
        _text(s, domain or "Website Name", 0.60, 10.35, 6.00, 0.70, 24,
              "Bookman Old Style", BG, bold=True)
        _brand_mark(s, 2.72, 9.72, 2.63, 0.29)

    def header_slide(title):
        s = bg_slide()
        _rect(s, 0, 0, 8.27, 0.62, "#2E75B6")
        hdr = _text(s, "Webmaster Audit Report", 0, 0, 8.27, 0.62, 13,
                    "Bookman Old Style", WHITE, bold=True, align=PP_ALIGN.CENTER)
        hdr.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
        _text(s, title, 0.60, 0.90, 7.07, 1.00, 27, "Bookman Old Style", WHITE, bold=True)
        _rect(s, 0, 11.02, 8.27, 0.67, "#FFFFFF")
        _brand_mark(s, 2.72, 10.85, 2.63, 0.29)
        return s

    def status_pill(s, label, value, w=3.26):
        _rrect(s, 0.60, 3.55, w, 0.60, "#2E75B6")
        _icon_badge(s, 1.03, 3.85, 0.30, "✓", "#2E75B6")
        _two_run_text(s, 1.32, 3.55, w - 0.44, 0.60, label, value)

    def screenshot_frame(s, shot_key, x, y, w, h, pad=0.12):
        _rrect(s, x, y, w, h, "#FFFFFF")
        img_path = screenshots.get(shot_key, "")
        ix, iy, iw, ih = x + pad, y + pad, w - 2 * pad, h - 2 * pad
        if img_path and os.path.exists(img_path):
            from PIL import Image
            with Image.open(img_path) as im:
                pw, ph = im.size
            aspect = pw / ph
            target_w = Inches(iw); target_h = Inches(ih)
            if aspect > (iw / ih):
                fw = target_w; fh = int(target_w / aspect)
            else:
                fh = target_h; fw = int(target_h * aspect)
            cx = Inches(ix) + (target_w - fw) // 2
            cy = Inches(iy) + (target_h - fh) // 2
            s.shapes.add_picture(img_path, cx, cy, fw, fh)
        else:
            _text(s, "Please check this manually", x, y + h / 2 - 0.25, w, 0.5, 16,
                  "Calibri", BG, align=PP_ALIGN.CENTER)

    # Slide 1: Cover
    s = bg_slide()
    _rect(s, 0, 0, 3.90, 0.62, "#14264A")
    gen1 = _text(s, f"Generated: {generated}", 0.50, 0.0, 3.30, 0.62, 12.5,
                "Calibri", WHITE, bold=True)
    gen1.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    _brand_mark(s, 4.20, 0.20, 4.07, 0.55)
    _text(s, "GOOGLE SEARCH CONSOLE", 0.60, 3.90, 7.07, 0.50, 18, "Calibri", LIGHT_BLUE, bold=True)
    _text(s, "AUDIT", 0.60, 4.50, 7.07, 1.10, 52, "Bookman Old Style", WHITE, bold=True)
    _text(s, "REPORT", 0.60, 5.65, 7.07, 1.10, 52, "Bookman Old Style", WHITE, bold=True)
    cover_footer(s)

    # Slide 2: Introduction
    s = header_slide("Introduction")
    _text(s,
          "Reviewing the Search Console for the website is one of the major aspects of our work. "
          "We check the webmaster for all the important parameters - like traffic, manual actions, "
          "security issues, and more - to confirm everything is performing well, so we can take "
          "corrective steps if required.",
          0.60, 2.10, 7.07, 1.90, 15, "Calibri", WHITE)
    _text(s, "This 3rd-phase report is shared for your acknowledgment.",
          0.60, 4.10, 7.07, 0.50, 15, "Calibri", WHITE)
    _oval(s, 2.63, 6.60, 3.00, 3.00, "#2E75B6")
    _icon_badge(s, 4.13, 8.10, 1.50, "i", "#2E75B6", glyph_size=66)

    # Slide 3: Sitemap
    s = header_slide("Sitemap")
    _text(s,
          "A sitemap is a file on your site that tells Google which pages we want it to know about. "
          "It helps search engines discover and crawl your important pages efficiently.",
          0.60, 2.00, 7.07, 1.50, 14.5, "Calibri", WHITE)
    _rrect(s, 0.60, 3.55, 2.87, 0.60, "#2E75B6")
    _icon_badge(s, 1.03, 3.85, 0.30, "\U0001F441", "#2E75B6", glyph_size=13)
    _two_run_text(s, 1.32, 3.55, 2.43, 0.60, "Status:  ", "See Screenshot")
    screenshot_frame(s, "sitemap", 0.60, 5.41, 7.07, 3.09)

    # Slide 4: Performance
    s = header_slide("Performance")
    _text(s,
          "The Performance report shows clicks, impressions, CTR, and average position from Google "
          "Search over the selected period.",
          0.60, 2.00, 7.07, 1.10, 14.5, "Calibri", WHITE)
    total_clicks, total_impr, total_ctr, avg_pos = _totals(perf_daily)
    stat_cards = [
        (_fmt_num(total_clicks), "Total Clicks"),
        (_fmt_num(total_impr), "Impressions"),
        (f"{total_ctr:.1%}", "Avg. CTR"),
        (f"{avg_pos:.1f}" if avg_pos else "0.0", "Avg. Position"),
    ]
    for i, (val, label) in enumerate(stat_cards):
        cx = 0.60 + i * 1.82
        _rect(s, cx, 3.20, 1.62, 1.15, "#14264A")
        _text(s, val, cx, 3.30, 1.62, 0.55, 20, "Bookman Old Style", WHITE, bold=True, align=PP_ALIGN.CENTER)
        _text(s, label, cx, 3.85, 1.62, 0.40, 11, "Calibri", LIGHT_BLUE, align=PP_ALIGN.CENTER)
    screenshot_frame(s, "perf", 0.60, 5.93, 7.07, 3.44)

    # Slide 5: Manual Action
    s = header_slide("Manual Action")
    _text(s,
          "Google issues a manual action against a site when a human reviewer determines that pages "
          "are not compliant with Google's webmaster quality guidelines.",
          0.60, 2.00, 7.07, 1.50, 14.5, "Calibri", WHITE)
    status_pill(s, "Status:  ", gsc_statuses.get("manual", "No Issues Detected"))
    screenshot_frame(s, "manual", 0.60, 5.68, 7.07, 1.84)

    # Slide 6: Security Issue
    s = header_slide("Security Issue")
    _text(s,
          "If a Google evaluation determines that a site was hacked, or exhibits behaviour that could "
          "harm visitors, the Security Issues report will show Google's findings.",
          0.60, 2.00, 7.07, 1.50, 14.5, "Calibri", WHITE)
    status_pill(s, "Status:  ", gsc_statuses.get("security", "No Issues Detected"))
    screenshot_frame(s, "security", 0.60, 5.68, 7.07, 1.84)

    # Slide 7: Check Any Page Found in Removal
    s = header_slide("Check Any Page Found in Removal")
    _text(s,
          "Checks for any pages that have been temporarily or permanently removed from Google Search "
          "results, so nothing important is unintentionally hidden.",
          0.60, 2.00, 7.07, 1.50, 14.5, "Calibri", WHITE)
    status_pill(s, "Status:  ", gsc_statuses.get("removals", "No Active Removals"))
    screenshot_frame(s, "removals", 0.60, 5.41, 7.07, 3.09)

    # Slide 8: Thank You
    s = bg_slide()
    _rect(s, 0, 0, 3.90, 0.62, "#14264A")
    gen8 = _text(s, f"Generated: {generated}", 0.50, 0.0, 3.30, 0.62, 12.5,
                "Calibri", WHITE, bold=True)
    gen8.text_frame.vertical_anchor = MSO_ANCHOR.MIDDLE
    _brand_mark(s, 4.20, 0.20, 4.07, 0.55)
    _text(s, "THANK", 0.60, 4.30, 7.07, 1.10, 52, "Bookman Old Style", WHITE, bold=True)
    _text(s, "YOU!", 0.60, 5.45, 7.07, 1.10, 52, "Bookman Old Style", WHITE, bold=True)
    cover_footer(s)

    prs.save(out_path)
    log_fn(f"  Xenon K report saved: {os.path.basename(out_path)}")
    return out_path


# ---------------------------------------------------------------------------
# Format registry & main entry point
# ---------------------------------------------------------------------------

GSC_FORMATS = {
    "james":       {"label": "James New (Full, 19 slides)", "builder": build_james_full},
    "james_short": {"label": "James Short (8 slides)",      "builder": build_james_short},
    "sigma":       {"label": "Sigma (10 slides)",           "builder": build_sigma},
    "omega":       {"label": "Omega (8 slides)",            "builder": build_omega},
    "neon":        {"label": "Neon (8 slides)",             "builder": build_neon},
    "xenonk":      {"label": "Xenon K (8 slides)",          "builder": build_xenonk},
}

# Status strings that mean "no problem" - everything else from
# _detect_page_status counts as a real issue worth emailing about.
_GSC_STATUS_OK = {"no issues detected", "no removals found", ""}
_GSC_STATUS_LABELS = {
    "manual": "Manual Action",
    "security": "Security Issue",
    "removals": "Removals",
}


def _send_gsc_alert(webapp_url, domain, statuses, email, log_fn=None,
                    extra_issues=None, access_level=None):
    """POST the Apps Script's send_alert action for any real GSC issue found
    (manual action, security issue, removals, robots.txt) - handleSendAlert
    already exists and works server-side, it just had no caller."""
    if log_fn is None:
        log_fn = print
    issues = []
    for key, label in _GSC_STATUS_LABELS.items():
        if key == "removals":
            # Prefer the rich per-URL breakdown (statuses["removals_detail"])
            # over the short "Removals Found" status used for the PPTX slide.
            status = (statuses.get("removals_detail") or statuses.get(key) or "").strip()
        else:
            status = (statuses.get(key) or "").strip()
        # "Could not check ..." (session signed out mid-capture, or the
        # account has no access to this property) is the AUDIT SYSTEM
        # failing to verify something - not a real GSC finding. Confirmed
        # real false-positive: two separate alert emails for amplusac.com,
        # each claiming "3 issue(s) require attention" that were all just
        # "Could not check - GSC account not connected/no access to this
        # property" for every single check, three times in a row - not one
        # of them a genuine manual action, security issue, or removal. This
        # was already excluded from the PPTX report's own findings (which
        # shows the honest "please check manually" note); it should never
        # have been treated as an actionable alert-worthy issue either.
        if status and status.lower() not in _GSC_STATUS_OK and not status.lower().startswith("could not check"):
            issues.append({"type": label, "detail": status})
    issues.extend(extra_issues or [])
    if not issues:
        return
    payload = {
        "action": "send_alert",
        "domain": domain,
        "issues": issues,
        "timestamp": datetime.now().isoformat(),
        "accountEmail": email or "",
        "accessLevel": access_level or "",
    }
    try:
        req = urllib.request.Request(
            webapp_url, data=json.dumps(payload).encode("utf-8"),
            headers={"Content-Type": "text/plain;charset=utf-8"})
        with urllib.request.urlopen(req, timeout=30) as r:
            result = json.loads(r.read().decode())
        if result.get("sent"):
            log_fn(f"  Alert email sent for {domain} ({len(issues)} issue(s)).")
        else:
            log_fn(f"  Alert email not sent: {result.get('error') or result.get('reason')}")
    except Exception as e:
        log_fn(f"  [warn] Alert email failed: {e}")


def run_gsc_audit(domain, email, fmt="james", out_dir=None, driver=None,
                  period_days=28, end_offset=3, log_fn=None, webapp_url=None,
                  access_level=None):
    """Run a complete GSC audit: fetch data, capture screenshots, build PPTX."""
    if log_fn is None:
        log_fn = print
    # Normalize to a bare host so it's safe in the report filename (a full URL
    # like https://x.com/ produces an invalid filename).
    domain = re.sub(r'^\s*https?://', '', str(domain or '')).strip().strip('/').split('/')[0] or str(domain)

    # Build EXACTLY the selected format - fail loudly rather than silently building
    # a different one after doing all the API/screenshot work.
    fmt = str(fmt or "").strip().lower()
    if fmt not in GSC_FORMATS:
        raise ValueError(f"Unknown GSC audit format '{fmt}'. "
                         f"Available: {', '.join(sorted(GSC_FORMATS))}")

    if out_dir is None:
        out_dir = tempfile.mkdtemp(prefix="gsc_audit_")
    os.makedirs(out_dir, exist_ok=True)

    token = get_access_token(email)
    log_fn(f"  Account: {email}")

    # Resolve property
    log_fn("  Resolving GSC property...")
    property_url = resolve_property(token, domain)
    log_fn(f"  Property: {property_url}")

    # Date range
    end_date = (datetime.now() - timedelta(days=end_offset)).strftime("%Y-%m-%d")
    start_date = (datetime.now() - timedelta(days=end_offset + period_days - 1)).strftime("%Y-%m-%d")
    log_fn(f"  Period: {start_date} to {end_date}")

    report_data = {
        "domain": domain,
        "propertyUrl": property_url,
        "startDate": start_date,
        "endDate": end_date,
        "periodDays": period_days,
        "generatedDate": datetime.now().strftime("%d-%B-%Y"),
    }

    # Fetch API data for James Full, Sigma, and Xenon K (Xenon K's Performance
    # slide shows real Total Clicks / Impressions / CTR / Position stat cards,
    # not just the raw GSC screenshot, so it needs perfDaily too).
    if fmt in ("james", "sigma", "xenonk"):
        log_fn("  Fetching GSC API data...")
        api_data = fetch_all_api_data(token, property_url, start_date, end_date, log_fn)
        report_data.update(api_data)

        if fmt == "james":
            log_fn("  Running URL inspections...")
            inspections = run_inspections(token, property_url,
                                          api_data.get("topPages", []), log_fn)
            report_data["inspections"] = inspections

    # Capture screenshots from the per-account LOGGED-IN browser session - NOT a shared
    # profile. The shared profile isn't signed into the account, so it would screenshot
    # the Google sign-in page instead of the real GSC data (Manual Actions / Security /
    # Removals). capture_gsc_with_session verifies the login and retries in a visible
    # window if Google bounces the headless relaunch. If no session works we leave the
    # screenshots empty so the report shows a clear "please check manually" note rather
    # than a misleading sign-in page.
    screenshots = {}
    ss_dir = os.path.join(out_dir, "gsc_screenshots")
    sessions = list_sessions()

    def _match(s):
        return bool(email) and email.lower() in [a.lower() for a in s.get("accounts", [])]
    ordered = [s for s in sessions if _match(s)] + [s for s in sessions if not _match(s)]

    for sess in ordered:
        tag = "matched" if _match(sess) else "untagged"
        log_fn(f"  Capturing GSC screenshots via session {sess.get('label', sess['id'])} ({tag})...")
        ss = capture_gsc_with_session(sess["id"], property_url, email, ss_dir, log_fn=log_fn)
        if isinstance(ss, dict) and "error" not in ss:
            screenshots = ss
            break
        if isinstance(ss, dict) and ss.get("error") == "session_expired":
            log_fn(f"  Session {sess.get('label', sess['id'])} needs re-login (GSC Audit > Browser Sessions).")
    if not screenshots:
        if not sessions:
            log_fn("  No GSC browser session found - connect the account in GSC Audit > Browser Sessions.")
        else:
            log_fn("  Could not capture from any session - slides will show a 'check manually' note.")
    log_fn(f"  {len(screenshots)} screenshot(s) captured.")
    report_data["screenshots"] = screenshots

    # Email the admin when a real issue is found (manual action, security
    # issue, removals, or robots.txt) - the Apps Script's handleSendAlert
    # already builds and sends this email, but nothing was ever calling it,
    # so these alerts never went out.
    if webapp_url:
        robots_issues = check_robots_txt(property_url, log_fn)
        _send_gsc_alert(webapp_url, domain, screenshots.get("_statuses", {}), email, log_fn,
                        extra_issues=robots_issues, access_level=access_level)

    # Build PPTX
    format_info = GSC_FORMATS[fmt]   # validated above - build the selected format
    timestamp = datetime.now().strftime("%d-%B-%Y")
    out_file = os.path.join(out_dir, f"GSC_Audit_{domain}_{timestamp}.pptx")

    log_fn(f"  Building {format_info['label']} report...")
    format_info["builder"](report_data, out_file, log_fn)

    return out_file

"""
SEO Toolkit Pro v3.2 - Merged edition
======================================
Combines v3 hardened engine (engine.py) with v2.3 features:
  - Country-specific Google domains + typed search + continuous scroll (v3)
  - Block recovery ladder: backoff -> proxy -> identity -> Buster -> manual (v3)
  - Browser bring-to-front on CAPTCHA (v2.3)
  - CSV export with domain name in filename (v2.3)
  - Profile 24h auto-wipe instead of fresh-every-launch (v2.3)
  - Neutral site visits between keywords (v2.3)
  - Search modes: stop_on_found / scan_all (v2.3)
  - VPN method dropdown with all options (v2.3)
  - PWA installable + dark mode (v3)
  - Config.json for proxy pool / settings (v3)
  - Autosave results (v3)
"""

import os
import sys
import io
import csv
import json
import time
import random
import shutil
import logging
import threading
import webbrowser
import subprocess
import tempfile
from datetime import datetime, timezone

from flask import (Flask, render_template, request, jsonify, send_file,
                   Response, send_from_directory)

sys.path.insert(0, os.path.dirname(os.path.abspath(__file__)))

import engine
from engine import (BrowserClosedError, ProxyPool, clean_domain, match_domain,
                    extract_organic, find_domain_in_page, classify_page, human_search, warm_up,
                    load_more_results, is_alive, page_source, safe_get,
                    human_pause, google_domain, bring_browser_to_front,
                    human_visit_neutral, human_visit_neutral_bg,
                    check_ip_location, set_geolocation)
from da_checker import check_da_pa
import health_audit
import gsc_audit
import auth
import updater
import requests as http_requests
import brief_analysis
import google_ads_keywords
import reddit_research
import site_audit
# site_audit's own import above already puts SCRIPTS_DIR on sys.path, so this
# resolves fine despite living in scripts/ - imported as a module (not run via
# subprocess like the SEranking Audit tool's own upload-driven flow) since the
# Site Audit report is built in-process straight from sa_state["results"],
# with no intermediate file to hand a subprocess.
import generate_seranking_audit
import generate_index_coverage_report as index_coverage
import generate_geo_report as georpt
import generate_reddit_faq_report as reddit_faq

logging.getLogger("werkzeug").setLevel(logging.ERROR)
logging.basicConfig(level=logging.INFO, format="%(message)s")

APP_VERSION = "4.23.34"
# auth.py has its own APP_VERSION constant (used for the version it reports to the
# central login sheet's App_Version column) - keep it in sync with the real running
# version here instead of maintaining two separately-bumped copies, which is exactly
# how that constant went stale at "4.0" for a long stretch of real releases while this
# one kept climbing through 4.9.x/4.10.x/4.11.x.
auth.APP_VERSION = APP_VERSION

# --------------------------------------------------------------------------- #
# Paths
# --------------------------------------------------------------------------- #
def _bundle_dir():
    return getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))

def _data_dir():
    script_dir = os.path.dirname(os.path.abspath(__file__))
    # If installed in Program Files (read-only), use AppData for writable data
    if script_dir.lower().startswith(os.environ.get("ProgramFiles", "C:\\Program Files").lower()) or \
       script_dir.lower().startswith(os.environ.get("ProgramFiles(x86)", "C:\\Program Files (x86)").lower()):
        appdata = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")), "SEO Toolkit Pro")
        os.makedirs(appdata, exist_ok=True)
        return appdata
    return script_dir

BUNDLE_DIR    = _bundle_dir()
DATA_DIR      = _data_dir()
UPLOADS_DIR   = os.path.join(DATA_DIR, "uploads")
_DEFAULT_DOWNLOADS = os.path.join(os.path.expanduser("~"), "Downloads")
DOWNLOADS_DIR = _DEFAULT_DOWNLOADS
TEMPLATE_DIR  = os.path.join(BUNDLE_DIR, "templates")
STATIC_DIR    = os.path.join(BUNDLE_DIR, "static")
PROFILES_DIR  = os.path.join(DATA_DIR, "profiles")
AUTOSAVE_FILE = os.path.join(DATA_DIR, "autosave_results.json")
CONFIG_FILE   = os.path.join(DATA_DIR, "config.json")
BUSTER_DIR    = os.path.join(BUNDLE_DIR, "extensions", "buster")
URBANVPN_DIR  = os.path.join(BUNDLE_DIR, "extensions", "urbanvpn")
WINDSCRIBE_DIR = os.path.join(BUNDLE_DIR, "extensions", "windscribe")
SERPCOUNTER_DIR = os.path.join(BUNDLE_DIR, "extensions", "serpcounter")

SCREENSHOTS_DIR = os.path.join(DATA_DIR, "screenshots")
# A durable copy of each report's output, kept OUTSIDE the user-facing Downloads
# folder - so "Download Report"/"Download ZIP" keeps working even if the user
# deletes/moves the folder those reports were saved into. Only the latest report per
# (category, domain) is kept - each new run overwrites the last, no manual cleanup
# needed.
REPORT_BACKUPS_DIR = os.path.join(DATA_DIR, "report_backups")

PROFILE_POOL_SIZE = 5
PROFILE_MAX_AGE_H = 168   # 7 days - keep (Google) cookies for human-like sessions; only wipe truly stale profiles

for d in (UPLOADS_DIR, DOWNLOADS_DIR, SCREENSHOTS_DIR, PROFILES_DIR, REPORT_BACKUPS_DIR):
    os.makedirs(d, exist_ok=True)


def _clear_profile_cache(profile_dir):
    """Remove cache but keep cookies, preferences, and extension state."""
    import shutil
    for sub in ("Cache", "Code Cache", "GPUCache", "Service Worker",
                "ShaderCache", "GrShaderCache", "blob_storage"):
        p = os.path.join(profile_dir, sub)
        if os.path.isdir(p):
            shutil.rmtree(p, ignore_errors=True)
        p2 = os.path.join(profile_dir, "Default", sub)
        if os.path.isdir(p2):
            shutil.rmtree(p2, ignore_errors=True)


def _prune_cookies_keep_google(profile_dir):
    """Keep Google's cookies (so the profile looks like a returning human and
    avoids CAPTCHAs/blocks) but delete every OTHER site's cookies. This keeps
    profiles small and stops visited/third-party site cookies from personalising
    and skewing the rank results. GSC logins live in a separate gsc_sessions
    folder and are never touched."""
    import sqlite3
    for rel in (os.path.join("Default", "Network", "Cookies"),
                os.path.join("Default", "Cookies"),
                os.path.join("Network", "Cookies"),
                "Cookies"):
        db = os.path.join(profile_dir, rel)
        if not os.path.isfile(db):
            continue
        con = None
        try:
            con = sqlite3.connect(db, timeout=2)
            con.execute("DELETE FROM cookies WHERE host_key NOT LIKE '%google%'")
            con.commit()
            con.execute("VACUUM")
        except Exception:
            pass
        finally:
            try:
                if con is not None:
                    con.close()
            except Exception:
                pass


def _profile_pool_init():
    """Ensure pool has PROFILE_POOL_SIZE profiles. Wipe stale ones, create missing."""
    import shutil
    for i in range(1, PROFILE_POOL_SIZE + 1):
        p = os.path.join(PROFILES_DIR, f"profile_{i}")
        if os.path.isdir(p):
            try:
                mtime = os.path.getmtime(p)
                age_h = (time.time() - mtime) / 3600
                if age_h > PROFILE_MAX_AGE_H:
                    shutil.rmtree(p, ignore_errors=True)
                    os.makedirs(p, exist_ok=True)
                else:
                    _clear_profile_cache(p)
                    _prune_cookies_keep_google(p)
            except Exception:
                pass
        else:
            os.makedirs(p, exist_ok=True)


def pick_profile():
    """Pick a random profile from the pool."""
    import random as _r
    profiles = [os.path.join(PROFILES_DIR, f"profile_{i}")
                for i in range(1, PROFILE_POOL_SIZE + 1)]
    chosen = _r.choice(profiles)
    os.makedirs(chosen, exist_ok=True)
    return chosen


def mode_profile(profile_key):
    """Return a DEDICATED browser profile for one tool (ranking/index/count/backlink).

    Each tool gets its own profile directory so the four tools can run in parallel —
    Chrome locks a --user-data-dir, so two tools sharing one profile would fail to
    launch the second browser. A dedicated profile per tool also keeps each tool's
    Google cookies/session separate. Falls back to a pooled profile for unknown keys."""
    if not profile_key or profile_key not in BATCH_MODES:
        return pick_profile()
    p = os.path.join(PROFILES_DIR, f"profile_{profile_key}")
    try:
        if os.path.isdir(p):
            age_h = (time.time() - os.path.getmtime(p)) / 3600
            if age_h > PROFILE_MAX_AGE_H:
                shutil.rmtree(p, ignore_errors=True)
                os.makedirs(p, exist_ok=True)
            else:
                _clear_profile_cache(p)
                _prune_cookies_keep_google(p)
        else:
            os.makedirs(p, exist_ok=True)
    except Exception:
        os.makedirs(p, exist_ok=True)
    return p


_profile_pool_init()
# Migrate old single profile if it exists
_old_profile = os.path.join(DATA_DIR, "chrome_profile")
if os.path.isdir(_old_profile):
    import shutil
    _dest = os.path.join(PROFILES_DIR, "profile_1")
    if not os.listdir(_dest):
        try:
            shutil.rmtree(_dest, ignore_errors=True)
            shutil.move(_old_profile, _dest)
        except Exception:
            pass
    else:
        shutil.rmtree(_old_profile, ignore_errors=True)

# For backward compat - PROFILE_DIR points to a random profile each launch
PROFILE_DIR = pick_profile()
print(f"[GRC v{APP_VERSION}] Profile pool: {PROFILES_DIR} ({PROFILE_POOL_SIZE} profiles)")
print(f"[GRC v{APP_VERSION}] Selected: {os.path.basename(PROFILE_DIR)}")

app = Flask(__name__, template_folder=TEMPLATE_DIR, static_folder=STATIC_DIR)
app.secret_key = "grc-v3-secret"
app.config["TEMPLATES_AUTO_RELOAD"] = True
app.jinja_env.auto_reload = True

# --------------------------------------------------------------------------- #
# Config
# --------------------------------------------------------------------------- #
DEFAULT_CONFIG = {
    "proxies": [],
    "use_buster": True,
    "manual_fallback": True,
    "max_block_retries": 3,
    # Bumped from 5 (2026-09-09, real case: a rank-check run without a
    # proxy/VPN hit Google's flat per-IP rate-limit 403 - "Your client does
    # not have permission..." - consistently around keyword #12, every
    # keyword having hit Google from the exact same exit IP). This alone
    # doesn't remove the risk of a single-IP run getting rate-limited on a
    # long batch - see the "connect a VPN" log hint added alongside this.
    "min_keyword_delay": 7,
    "default_country": "us",
    "default_pages": 5,
}

def load_config():
    cfg = dict(DEFAULT_CONFIG)
    try:
        if os.path.exists(CONFIG_FILE):
            with open(CONFIG_FILE, "r", encoding="utf-8") as f:
                cfg.update(json.load(f) or {})
    except Exception as e:
        print(f"[config] load failed, using defaults: {e}")
    return cfg

def save_config(cfg):
    try:
        with open(CONFIG_FILE, "w", encoding="utf-8") as f:
            json.dump(cfg, f, indent=2)
        return True
    except Exception as e:
        print(f"[config] save failed: {e}")
        return False

CONFIG = load_config()


def _ai_key_env():
    """Base subprocess env plus ANTHROPIC_API_KEY/GEMINI_API_KEY/GROQ_API_KEY/
    OPENROUTER_API_KEY/OPENAI_API_KEY, whichever are configured centrally (Admin
    -> Sync API Keys) - shared by every report generator that calls
    generate_seo_onpage_phase2._ai_suggest()'s fallback chain (On-Page, GEO,
    SEranking), so a key added once reaches all of them."""
    # Without this, these subprocesses' own stdout defaults to the Windows
    # console's codepage (cp1252/"charmap") rather than UTF-8, since they're
    # piped (not a real console) - confirmed real crash: a scraped page title
    # containing a fullwidth char (e.g. U+FF08 "(") raised UnicodeEncodeError
    # from inside the child's own print()/log(), killing the whole report run.
    env = {**os.environ, "PYTHONDONTWRITEBYTECODE": "1", "PYTHONIOENCODING": "utf-8"}
    for cfg_key, env_key in (("anthropic_api_key", "ANTHROPIC_API_KEY"),
                              ("gemini_api_key", "GEMINI_API_KEY"),
                              ("groq_api_key", "GROQ_API_KEY"),
                              ("openrouter_api_key", "OPENROUTER_API_KEY"),
                              ("openai_api_key", "OPENAI_API_KEY"),
                              ("firecrawl_api_key", "FIRECRAWL_API_KEY")):
        val = CONFIG.get(cfg_key, "").strip()
        if val:
            env[env_key] = val
    # Firecrawl numbered keys: firecrawl_api_key1, key2, key3, ... (any count)
    for _n in range(1, 100):
        _val = CONFIG.get(f"firecrawl_api_key{_n}", "").strip()
        if not _val:
            break
        env[f"FIRECRAWL_API_KEY_{_n}"] = _val
    return env


# Load custom cities into engine dicts so they survive restarts
for _disp, _canon in CONFIG.get("custom_cities", {}).items():
    engine.CITY_CANONICAL[_disp] = _canon
    # Coordinates are stored separately if present
    _cc = CONFIG.get("custom_city_coords", {}).get(_disp)
    if _cc and isinstance(_cc, (list, tuple)) and len(_cc) == 2:
        try:
            engine.CITY_COORDS[_disp] = (float(_cc[0]), float(_cc[1]))
        except (ValueError, TypeError):
            pass

# Allow config to override downloads folder
if CONFIG.get("downloads_folder") and os.path.isdir(CONFIG["downloads_folder"]):
    DOWNLOADS_DIR = CONFIG["downloads_folder"]
SCREENSHOTS_DIR = DOWNLOADS_DIR


def _domain_folder(domain, mode="ranking"):
    """Create and return a domain-specific subfolder inside DOWNLOADS_DIR."""
    slug = domain.lower().replace("https://", "").replace("http://", "").replace("www.", "").strip("/").replace("/", "_")
    if not slug:
        slug = "unknown"
    suffix = {"ranking": "ranking", "index": "index_check", "backlink": "backlink_check"}.get(mode, mode)
    folder_name = f"{slug} {suffix}"
    folder = os.path.join(DOWNLOADS_DIR, folder_name)
    os.makedirs(folder, exist_ok=True)
    return folder


def _backup_report_path(category, domain, ext=".zip"):
    """Where a durable backup copy of a report lives (outside the user-facing
    Downloads folder) - see REPORT_BACKUPS_DIR."""
    import re as _re
    slug = _re.sub(r"[^a-z0-9._-]+", "_", (domain or "unknown").lower())
    folder = os.path.join(REPORT_BACKUPS_DIR, category)
    os.makedirs(folder, exist_ok=True)
    return os.path.join(folder, f"{slug}{ext}")


def _backup_report(category, domain, src_path):
    """Copy a finished report into REPORT_BACKUPS_DIR so 'Download' keeps working
    even if the user deletes/moves the folder it was originally saved into. Best
    effort - a failed backup never breaks the actual report generation."""
    try:
        dest = _backup_report_path(category, domain, os.path.splitext(src_path)[1] or ".zip")
        shutil.copy2(src_path, dest)
        return dest
    except Exception:
        return None


# --------------------------------------------------------------------------- #
# Domain / URL input normalization
# --------------------------------------------------------------------------- #
_NORM_UA = ("Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
            "(KHTML, like Gecko) Chrome/124.0.0.0 Safari/537.36")

def to_domain(value):
    """Reduce a URL (or already-bare domain) to just its host, keeping any subdomain
    exactly as entered. Strips scheme, path, query and fragment so a user pasting a full
    URL into a domain field (ranking, backlink, GSC, health, brief) becomes the plain
    domain/subdomain the tool expects. e.g. https://blog.example.com/a/b?x=1 -> blog.example.com"""
    import re as _r
    v = str(value or "").strip()
    v = _r.sub(r'^\s*[a-zA-Z][a-zA-Z0-9+.\-]*://', '', v)   # drop scheme
    v = v.split('/')[0].split('?')[0].split('#')[0]         # host only
    v = v.split('@')[-1]                                    # drop any user:pass@
    v = v.strip().strip('.').lower()
    return v

def resolve_working_url(value, log=None):
    """Given a domain OR a URL, follow the full redirect chain to the version that
    actually serves content (HTTP 200), and return (final_url, host). Tries the entered
    value first, then https/http x www/non-www variants. Used for URL-based tools
    (on-page) so the report is generated for the version that really works - e.g. a site
    that redirects http/non-www to https://www.x/ resolves to https://www.x. Returns
    (None, host) if nothing responds."""
    import re as _r
    import urllib.request as _u, urllib.error as _ue
    from urllib.parse import urlparse as _uparse
    raw = str(value or "").strip()
    host = to_domain(raw)
    if not host:
        return None, ""
    bare = host[4:] if host.startswith("www.") else host
    candidates = []
    if _r.match(r'^[a-zA-Z][a-zA-Z0-9+.\-]*://', raw):
        candidates.append(raw)                       # honour exactly what the user typed first
    for h in (host, f"www.{bare}", bare):
        for scheme in ("https", "http"):
            candidates.append(f"{scheme}://{h}/")
    seen = set()
    for url in candidates:
        if url in seen:
            continue
        seen.add(url)
        try:
            req = _u.Request(url, headers={"User-Agent": _NORM_UA})
            with _u.urlopen(req, timeout=12) as r:
                final = (r.geturl() or url).rstrip("/")
                if r.status == 200:
                    fh = _uparse(final).netloc
                    if log:
                        log(f"Working version detected: {final}")
                    return final, fh
        except Exception:
            continue
    if log:
        log(f"Could not reach any version of {host} - proceeding with {host} as entered.")
    return None, host

# --------------------------------------------------------------------------- #
# Per-mode run state (parallel jobs)
# --------------------------------------------------------------------------- #
# The four browser tools (ranking / index / count / backlink) each drive their own
# Chrome and used to share ONE global state + ONE stop/pause event + ONE browser, so
# only one could run at a time and starting a second clobbered the first. Each now has
# its own independent Job (state, events, lock, browser profile). The module-level
# `state`, `stop_event`, `pause_event`, `state_lock` names below are thread-aware
# proxies that transparently resolve to the CURRENT thread's job - so every existing
# `state[...]` / `stop_event.set()` call keeps working unchanged while operating on the
# right job. A worker thread pins its mode at the top of run_*(); Flask request handlers
# pin the mode from the request. See _ctx / _set_mode / _current_job below.
BATCH_MODES = ("ranking", "index", "count", "backlink")

def _fresh_state(mode):
    return {"status": "idle", "current_keyword": "", "current_index": 0, "total": 0,
            "results": [], "serp_lists": [], "captcha_msg": "", "error_msg": "", "log": [],
            "driver": None, "mode": mode, "domain": "", "start_time": None, "elapsed_at_end": None}

class _Job:
    def __init__(self, mode):
        self.mode = mode
        self.state = _fresh_state(mode)
        self.pause = threading.Event(); self.pause.set()
        self.stop  = threading.Event()
        self.lock  = threading.RLock()   # re-entrant: safe even if a helper re-acquires

JOBS = {m: _Job(m) for m in BATCH_MODES}

_ctx = threading.local()

def _set_mode(mode):
    """Pin the mode for the current thread (worker thread or Flask request thread)."""
    _ctx.mode = mode if mode in JOBS else "ranking"

def _current_job():
    return JOBS.get(getattr(_ctx, "mode", None), JOBS["ranking"])

class _StateProxy:
    """Dict-like view of the current thread's job state (supports dict(state))."""
    def __getitem__(self, k):        return _current_job().state[k]
    def __setitem__(self, k, v):     _current_job().state[k] = v
    def __delitem__(self, k):        del _current_job().state[k]
    def __contains__(self, k):       return k in _current_job().state
    def __iter__(self):              return iter(_current_job().state)
    def __len__(self):               return len(_current_job().state)
    def get(self, k, d=None):        return _current_job().state.get(k, d)
    def update(self, *a, **kw):      _current_job().state.update(*a, **kw)
    def setdefault(self, k, d=None): return _current_job().state.setdefault(k, d)
    def pop(self, k, *a):            return _current_job().state.pop(k, *a)
    def keys(self):                  return _current_job().state.keys()
    def values(self):                return _current_job().state.values()
    def items(self):                 return _current_job().state.items()

class _EventProxy:
    def __init__(self, attr):        self._attr = attr
    def _e(self):                    return getattr(_current_job(), self._attr)
    def set(self):                   self._e().set()
    def clear(self):                 self._e().clear()
    def is_set(self):                return self._e().is_set()
    def wait(self, timeout=None):    return self._e().wait(timeout)

class _LockProxy:
    # __enter__ and __exit__ both resolve _current_job() in the SAME thread, so they
    # always acquire/release the same RLock. Never store the lock on the shared proxy —
    # that would race across threads.
    def __enter__(self):             _current_job().lock.acquire(); return _current_job().lock
    def __exit__(self, *a):          _current_job().lock.release(); return False
    def acquire(self, *a, **kw):     return _current_job().lock.acquire(*a, **kw)
    def release(self):               return _current_job().lock.release()

state       = _StateProxy()
pause_event = _EventProxy("pause")
stop_event  = _EventProxy("stop")
state_lock  = _LockProxy()

def add_log(msg, to_activity=False):
    ts = datetime.now().strftime("%H:%M:%S")
    line = f"[{ts}] {msg}"
    with state_lock:
        state["log"].append(line)
        if len(state["log"]) > 240:
            state["log"] = state["log"][-140:]
    print(line)
    if to_activity:
        activity(msg)

# --------------------------------------------------------------------------- #
# Auto-save
# --------------------------------------------------------------------------- #
def _autosave_file(mode=None):
    # Per-mode autosave so parallel tools don't overwrite each other's results.
    mode = mode or _current_job().mode
    return os.path.join(DATA_DIR, f"autosave_{mode}.json")

def _csv_fields_for_mode(mode, results):
    """Column list for a batch-checker CSV - shared between the on-demand
    Export CSV download and autosave's own live-updating snapshot (below),
    so both always agree on the exact same shape instead of two copies of
    this logic silently drifting apart."""
    if mode == "ranking":
        # Collect all column names across all rows (handles multiple matches)
        has_targets = any(r.get("target_page") for r in results)
        base = ["keyword", "target_page", "status", "position", "serp_url"] if has_targets else ["keyword", "status", "position", "serp_url"]
        extra = set()
        for r in results:
            for k in r:
                if k not in base and k not in extra:
                    extra.add(k)
        # Sort extra columns: position_2, serp_url_2, position_3, ...; screenshot
        # columns fixed at the end (filename then its shareable URL) instead of
        # relying on set-iteration order, which isn't deterministic.
        def _col_sort(c):
            for i, prefix in enumerate(["position_", "serp_url_"]):
                if c.startswith(prefix):
                    num = c[len(prefix):]
                    return (int(num) if num.isdigit() else 99, i)
            if c == "screenshot":
                return (100, 0)
            if c == "screenshot_url":
                return (100, 1)
            return (99, 99)
        return base + sorted(extra, key=_col_sort)
    if mode == "backlink":
        return ["url", "domain_found", "meta_robots", "link_type", "da", "dr", "pa", "da_source", "link_url", "status", "checked_at"]
    if mode == "count":
        return ["keyword", "results_count", "screenshot", "screenshot_url"]
    return ["url", "indexed", "found_url", "status", "screenshot", "screenshot_url", "checked_at"]


def _build_csv_text(mode, results):
    """BOM-prefixed CSV text for a batch checker's results - shared by the
    Export CSV download route and autosave's live-updating snapshot. The BOM
    prefix is required for Excel to open a UTF-8 CSV as UTF-8 instead of the
    system ANSI codepage (otherwise any non-ASCII character mojibakes)."""
    out = io.StringIO()
    fields = _csv_fields_for_mode(mode, results)
    w = csv.DictWriter(out, fieldnames=fields, extrasaction="ignore")
    w.writeheader(); w.writerows(results); out.seek(0)
    return "﻿" + out.getvalue()


def _csv_report_name(mode, domain, ts):
    _dslug = (domain or "report").lower().replace("https://", "").replace("http://", "").replace("www.", "").strip("/").split("/")[0].replace(":", "_") or "report"
    if mode == "ranking":
        return f"{_dslug}_rankings_{ts}.csv"
    if mode == "backlink":
        return f"{_dslug}_backlink_check_{ts}.csv"
    if mode == "count":
        return f"search_results_{ts}.csv"
    return f"index_check_{ts}.csv"


def autosave():
    try:
        with state_lock:
            mode = state.get("mode", "ranking")
            results = list(state["results"])
            domain = state.get("domain", "")
            data = {"mode": mode,
                    "results": results,
                    "serp_lists": list(state.get("serp_lists", [])),
                    "saved_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")}
            # A STABLE filename for this run, generated once and reused for
            # every autosave write during it, so the CSV in Downloads updates
            # IN PLACE as the run progresses - a real, always-current,
            # directly downloadable report the user can grab even if the
            # app/system shuts down mid-run - instead of a new timestamped
            # file piling up on every save (confirmed real complaint: wanted
            # ONE report for one task, not scattered per-item artifacts).
            run_name = state.get("csv_run_name")
            if not run_name and mode in ("ranking", "backlink", "count", "index"):
                run_name = _csv_report_name(mode, domain, datetime.now().strftime("%Y%m%d_%H%M%S"))
                state["csv_run_name"] = run_name
        with open(_autosave_file(mode), "w", encoding="utf-8") as f:
            json.dump(data, f)   # compact (no indent) - this file is only ever read back by
                                  # load_autosave(), never by a human, and it's rewritten on
                                  # every item in a run so skipping pretty-printing keeps that
                                  # per-item write cheap without changing what's saved
        if run_name and results:
            try:
                folder = _domain_folder(domain, mode)
                with open(os.path.join(folder, run_name), "w", encoding="utf-8", newline="") as f:
                    f.write(_build_csv_text(mode, results))
            except Exception:
                pass
    except Exception:
        pass

def load_autosave():
    try:
        f = _autosave_file()
        if os.path.exists(f):
            with open(f, "r", encoding="utf-8") as fh:
                return json.load(fh)
        # Fall back to the legacy single-file autosave (pre-parallel builds)
        if os.path.exists(AUTOSAVE_FILE):
            with open(AUTOSAVE_FILE, "r", encoding="utf-8") as fh:
                return json.load(fh)
    except Exception:
        pass
    return None

def clear_autosave():
    for f in (_autosave_file(), AUTOSAVE_FILE):
        try:
            if os.path.exists(f):
                os.remove(f)
        except Exception:
            pass

# --------------------------------------------------------------------------- #
# Buster captcha solver
# --------------------------------------------------------------------------- #
def _recaptcha_status(driver):
    from selenium.webdriver.common.by import By
    if not is_alive(driver):
        return "DEAD"
    try:
        for fr in driver.find_elements(By.CSS_SELECTOR, "iframe[src*='recaptcha']"):
            driver.switch_to.frame(fr)
            try:
                a = driver.find_element(By.ID, "recaptcha-anchor")
                cls = a.get_attribute("class") or ""
                driver.switch_to.default_content()
                return "CHECKED" if "recaptcha-checkbox-checked" in cls else "UNCHECKED"
            except Exception:
                driver.switch_to.default_content()
        return "NONE"
    except Exception:
        try:
            driver.switch_to.default_content()
        except Exception:
            pass
        return "DEAD" if not is_alive(driver) else "ERROR"

def _click_checkbox(driver):
    from selenium.webdriver.common.by import By
    try:
        for fr in driver.find_elements(By.CSS_SELECTOR, "iframe[src*='recaptcha']"):
            driver.switch_to.frame(fr)
            try:
                a = driver.find_element(By.ID, "recaptcha-anchor")
                driver.execute_script("arguments[0].click();", a)
                driver.switch_to.default_content()
                return True
            except Exception:
                driver.switch_to.default_content()
        return False
    except Exception:
        try:
            driver.switch_to.default_content()
        except Exception:
            pass
        return False

def _click_in_bframe(driver, selectors):
    from selenium.webdriver.common.by import By
    try:
        driver.switch_to.default_content()
        # Find the bframe (challenge iframe, not the anchor/checkbox iframe)
        fr = driver.find_elements(By.CSS_SELECTOR,
            "iframe[title*='recaptcha challenge']")
        if not fr:
            fr = driver.find_elements(By.CSS_SELECTOR,
                "iframe[src*='bframe']")
        if not fr:
            fr = [f for f in driver.find_elements(By.CSS_SELECTOR, "iframe[src*='recaptcha']")
                  if 'anchor' not in (f.get_attribute('src') or '')
                  and 'bframe' in (f.get_attribute('src') or '')]
        if not fr:
            add_log(f"bframe not found. iframes on page: "
                    f"{len(driver.find_elements(By.TAG_NAME, 'iframe'))}")
            return False
        add_log(f"Switching to bframe: {fr[0].get_attribute('src')[:60]}...")
        driver.switch_to.frame(fr[0])
        ok = False
        for sel in selectors:
            els = driver.find_elements(By.CSS_SELECTOR, sel)
            if els:
                add_log(f"Found {len(els)} elements for '{sel}'")
            for el in els:
                try:
                    el.click(); ok = True; break
                except Exception:
                    try:
                        driver.execute_script("arguments[0].click();", el); ok = True; break
                    except Exception:
                        continue
            if ok:
                break
        if not ok:
            add_log("No Buster button found inside bframe")
        driver.switch_to.default_content()
        return ok
    except Exception:
        try:
            driver.switch_to.default_content()
        except Exception:
            pass
        return False

def _click_buster_button(driver):
    """Find and click Buster's solver button - it may be outside the iframe."""
    from selenium.webdriver.common.by import By
    try:
        driver.switch_to.default_content()
    except Exception:
        pass
    # Buster adds its button outside iframes, on the main page
    buster_selectors = [
        "button[title*='Buster']", "button[title*='buster']",
        "button[title*='solver']", "button[title*='Solver']",
        "#solver-button", ".solver-button",
        "[id*='solver']", "[class*='solver-button']",
    ]
    for sel in buster_selectors:
        try:
            els = driver.find_elements(By.CSS_SELECTOR, sel)
            for el in els:
                try:
                    el.click()
                    return True
                except Exception:
                    try:
                        driver.execute_script("arguments[0].click();", el)
                        return True
                    except Exception:
                        continue
        except Exception:
            continue
    # Also try inside the bframe
    return _click_in_bframe(driver, ["#solver-button", ".help-button-holder button",
                                     "[id*='solver']", "[class*='solver']"])

def _cdp_click_solver_button(driver):
    """Click Buster's real #solver-button inside its CLOSED shadow DOM via CDP
    piercing.

    Surrounding DOM (confirmed live via DevTools, current Google markup, for
    reference next time this needs debugging): the challenge's button row
    div.rc-buttons contains, left to right: .reload-button-holder (refresh
    icon), .audio-button-holder (headphones), .image-button-holder (eye),
    .liveness-button-holder (hidden), .help-button-holder (THIS one -
    contains Buster's closed shadow root with button#solver-button, title
    "Solve the challenge" - the button this function targets),
    .undo-button-holder, .verify-button-holder (the VERIFY button). A real
    physical mouse click directly on the help-button-holder's icon is the
    only way to manually test this by hand - a scripted .click() typed into
    DevTools console is isTrusted:false too, same as the bug this function
    exists to work around (see its Input.dispatchMouseEvent below). This is the only way to reach Buster's actual button - a plain
    Selenium/ActionChains click on div.help-button-holder (the host element)
    hits Google's own generic "need help" container, not the button Buster
    injects inside it, and can silently look like a successful click in the
    logs without ever invoking Buster's solve. Returns True only if a real
    #solver-button node was found and clicked.

    Clicks via CDP's Input domain (a real mouse event dispatched at the
    button's own screen coordinates), NOT a scripted element.click() call.
    Confirmed live (button now renders correctly after the script.js anchor
    fix, yet still never solved): Buster's own click handler gates on
    `event.isTrusted` - `r.isTrusted&&!e&&(...)` in script.js - and Chrome
    always reports a Runtime.callFunctionOn-invoked .click() as
    isTrusted:false, so that call silently did nothing even though it
    "succeeded" with no error. Input.dispatchMouseEvent simulates real
    OS-level input through Chrome's actual input pipeline, which Chrome
    does report as isTrusted:true - the only way to pass Buster's guard.

    Finding the node: confirmed live via real screenshots that the button IS
    genuinely rendered (both on the audio AND image challenge states) every
    time this function still reported "did not render" - so the bug was
    never rendering, it was THIS LOOKUP, twice over. First: DOM.getDocument's
    pierce:true makes the returned tree STRUCTURE include iframe content
    documents and shadow roots, but DOM.querySelectorAll does not search
    across an iframe boundary into its content document from the parent
    document's root nodeId - fixed by explicitly resolving the bframe
    iframe's contentDocument node first and querying from THAT document's
    own root instead. Second (confirmed live via the diagnostic log itself -
    ".help-button-holder via resolved root: 1 node(s)" alongside
    "#solver-button via resolved root: 0 node(s)", at the exact moment a
    real screenshot showed the button rendered): #solver-button is NOT a
    plain descendant of .help-button-holder in the regular DOM - Buster's
    own script attaches it with `.attachShadow({mode:"closed"})` and appends
    the button INSIDE that shadow root. DOM.querySelectorAll never recurses
    into an element's shadow root (open or closed) from an ancestor nodeId -
    that's a second, completely separate boundary from the iframe one above,
    and has to be pierced the same way: resolve .help-button-holder's own
    node, describe it with pierce:true to get its shadowRoots, then query
    #solver-button from THAT shadow root's own nodeId."""
    from selenium.webdriver.common.by import By
    diag = []
    try:
        driver.switch_to.default_content()
        doc = driver.execute_cdp_cmd("DOM.getDocument", {"depth": -1, "pierce": True})
        top_root = doc["root"]["nodeId"]

        search_root = top_root
        fr_ids = []
        content_doc = None
        try:
            fr_result = driver.execute_cdp_cmd("DOM.querySelectorAll", {
                "nodeId": top_root,
                "selector": "iframe[title*='recaptcha challenge'], iframe[src*='bframe']"
            })
            fr_ids = fr_result.get("nodeIds", [])
            if fr_ids:
                described = driver.execute_cdp_cmd("DOM.describeNode", {
                    "nodeId": fr_ids[0], "depth": -1, "pierce": True
                })
                content_doc = described.get("node", {}).get("contentDocument")
                if content_doc and content_doc.get("nodeId"):
                    search_root = content_doc["nodeId"]
        except Exception as e:
            diag.append(f"iframe-lookup error: {e}")
        diag.append(f"iframes found: {len(fr_ids)}, contentDocument resolved: "
                     f"{bool(content_doc and content_doc.get('nodeId'))}")

        # #solver-button lives inside .help-button-holder's own CLOSED shadow
        # root, not the light DOM - resolve that shadow root's nodeId first
        # (DOM.describeNode with pierce:true exposes it even though it's
        # closed, since CDP has elevated access page JS doesn't) and query
        # from there instead of from search_root directly.
        found_ids = []
        holder_ids = []
        shadow_root_id = None
        try:
            holder_result = driver.execute_cdp_cmd("DOM.querySelectorAll", {
                "nodeId": search_root, "selector": ".help-button-holder"
            })
            holder_ids = holder_result.get("nodeIds", [])
            if holder_ids:
                holder_described = driver.execute_cdp_cmd("DOM.describeNode", {
                    "nodeId": holder_ids[0], "depth": -1, "pierce": True
                })
                shadow_roots = holder_described.get("node", {}).get("shadowRoots") or []
                if shadow_roots:
                    shadow_root_id = shadow_roots[0]["nodeId"]
                    sr_result = driver.execute_cdp_cmd("DOM.querySelectorAll", {
                        "nodeId": shadow_root_id, "selector": "#solver-button"
                    })
                    found_ids = sr_result.get("nodeIds", [])
        except Exception as e:
            diag.append(f"shadow-root lookup error: {e}")
        diag.append(f".help-button-holder found: {len(holder_ids)}, shadow root resolved: "
                     f"{bool(shadow_root_id)}, #solver-button via shadow root: {len(found_ids)} node(s)")
        if not found_ids:
            add_log("Buster button lookup diagnostic: " + " | ".join(diag))
        for nid in found_ids:
            try:
                box = driver.execute_cdp_cmd("DOM.getBoxModel", {"nodeId": nid})
                quad = box["model"]["content"]
                cx = (quad[0] + quad[2] + quad[4] + quad[6]) / 4
                cy = (quad[1] + quad[3] + quad[5] + quad[7]) / 4
                driver.execute_cdp_cmd("Input.dispatchMouseEvent", {
                    "type": "mouseMoved", "x": cx, "y": cy
                })
                driver.execute_cdp_cmd("Input.dispatchMouseEvent", {
                    "type": "mousePressed", "x": cx, "y": cy,
                    "button": "left", "clickCount": 1
                })
                driver.execute_cdp_cmd("Input.dispatchMouseEvent", {
                    "type": "mouseReleased", "x": cx, "y": cy,
                    "button": "left", "clickCount": 1
                })
                driver.switch_to.default_content()
                return True
            except Exception:
                continue
        driver.switch_to.default_content()
        return False
    except Exception:
        try: driver.switch_to.default_content()
        except Exception: pass
        return False


def _click_audio_and_buster(driver, skip_image_reload=False):
    """Recovery when Buster/audio keeps failing: FIRST toggle to the IMAGE challenge
    (the image / 'eye' button) and reload it a couple of times - this clears the audio
    'automated queries' rate-limit - THEN switch to a fresh AUDIO challenge and click
    Buster (which solves audio). Image-reload -> audio -> Buster is what gets it unstuck.

    skip_image_reload=True skips step 1 and goes straight to switching to audio -
    used for the first, direct attempt (see solve_with_buster), since the image-
    reload dance is itself extra interaction with Google's challenge system (2
    reloads + a challenge-type switch) on every single CAPTCHA if always run
    unconditionally - reserved as a fallback for when a direct audio attempt
    genuinely needs the rate-limit reset, not spent on every CAPTCHA regardless."""
    from selenium.webdriver.common.by import By
    from selenium.webdriver.common.action_chains import ActionChains
    try:
        driver.switch_to.default_content()
        fr = driver.find_elements(By.CSS_SELECTOR,
            "iframe[title*='recaptcha challenge'], iframe[src*='bframe']")
        if not fr:
            return False
        driver.switch_to.frame(fr[0])

        def _click(selectors, label=None):
            for sel in selectors:
                els = driver.find_elements(By.CSS_SELECTOR, sel)
                if not els:
                    continue
                try:
                    els[0].click()
                except Exception:
                    try:
                        ActionChains(driver).move_to_element(els[0]).click().perform()
                    except Exception:
                        continue
                if label:
                    add_log(label)
                return True
            return False

        if not skip_image_reload:
            _click(["#recaptcha-image-button", "button[id*='image']", "button[title*='image']"],
                   "Switched to the image challenge (eye)")
            time.sleep(2.5)
            for _ in range(random.randint(1, 2)):
                if _click(["#recaptcha-reload-button", ".reload-button-holder button",
                           "button[id*='reload']", "#recaptcha-verify-button",
                           "button[id*='verify']", "button[id*='skip']"], "Reloaded the challenge"):
                    time.sleep(2.5)

        _click(["#recaptcha-audio-button", "button[id*='audio']", "button[title*='audio']"],
               "Switched to a fresh audio challenge")
        time.sleep(4.5)

        clicked = False
        for _ in range(4):
            if _cdp_click_solver_button(driver):
                add_log("Buster #solver-button clicked via CDP on the audio challenge")
                clicked = True
                break
            time.sleep(0.75)
            try:
                driver.switch_to.default_content()
                fr2 = driver.find_elements(By.CSS_SELECTOR,
                    "iframe[title*='recaptcha challenge'], iframe[src*='bframe']")
                if fr2:
                    driver.switch_to.frame(fr2[0])
            except Exception:
                pass
        if not clicked:
            add_log("Buster's solver button did not render into this challenge "
                    "(extension may not have activated for it) - skipping the fake "
                    "click and retrying detection instead.")
        driver.switch_to.default_content()
        return clicked
    except Exception:
        try: driver.switch_to.default_content()
        except Exception: pass
        return False


def _buster_service_worker_present(driver):
    """Quiet (non-logging) check for whether Buster's extension CURRENTLY has
    an active service worker target in this browser. Only used once, right
    after launch, by _verify_buster_loaded - NOT a reliable live signal of
    whether Buster is loaded at any later point: Manifest V3 suspends an
    idle extension service worker after ~30s, at which point it simply stops
    appearing in Target.getTargets even though the extension is still fully
    there and wakes back up on its own when needed. solve_with_buster used
    to re-check this per CAPTCHA and treat a (normal, expected) suspended
    worker as "not loaded", skipping Buster entirely on real blocks that
    happened more than ~30s into a run - see solve_with_buster's own
    comment for the confirmed live case."""
    try:
        targets = driver.execute_cdp_cmd("Target.getTargets", {}).get("targetInfos", [])
        return any(t.get("type") == "service_worker" and "chrome-extension://" in (t.get("url") or "")
                   for t in targets)
    except Exception:
        return False


def _verify_buster_loaded(driver):
    """Confirm Buster actually registered a service worker target, instead of
    just trusting that --load-extension was passed on the command line (see
    _ensure_developer_mode's docstring for why that assumption was wrong)."""
    if _buster_service_worker_present(driver):
        add_log("Buster CAPTCHA solver confirmed loaded.")
        return True
    add_log("WARNING: Buster did NOT load into this browser profile (Developer mode "
            "was probably off until just now) - CAPTCHA recovery will need manual "
            "solving this run. It should load normally on the next run.")
    return False


BUSTER_EXT_ID = "mpbjkejclgfgadiemmefgebjfooflfhl"


def _configure_buster_google_speech(driver):
    """Configure Buster to use Google Cloud Speech-to-Text by writing
    directly to its service worker's storage via WebSocket CDP.
    driver.get(chrome-extension://) fails with ERR_BLOCKED_BY_CLIENT in
    Chrome for Testing's automation mode, so we bypass navigation entirely:
    connect to the service worker's DevTools WebSocket and call
    chrome.storage.local.set() inside the extension's own JS context."""
    api_key = (CONFIG.get("gemini_api_key") or "").strip()
    if not api_key:
        return
    try:
        import requests as _req
        import websocket as _ws
        import json as _json

        debug_addr = (driver.capabilities.get("goog:chromeOptions", {})
                      .get("debuggerAddress", ""))
        if not debug_addr:
            return

        targets = _req.get(f"http://{debug_addr}/json/list", timeout=3).json()
        buster_sw = next(
            (t for t in targets
             if BUSTER_EXT_ID in t.get("url", "")
             and t.get("type") == "service_worker"),
            None
        )
        if not buster_sw or not buster_sw.get("webSocketDebuggerUrl"):
            add_log("Buster service worker not found for speech config - skipping")
            return

        ws = _ws.create_connection(buster_sw["webSocketDebuggerUrl"], timeout=5)
        ws.send(_json.dumps({
            "id": 1,
            "method": "Runtime.evaluate",
            "params": {
                "expression": (
                    "chrome.storage.local.set({"
                    "speechService:'googleSpeechApi',"
                    f"googleSpeechApiKey:{repr(api_key)}"
                    "})"
                ),
                "awaitPromise": False,
            },
        }))
        ws.recv()
        ws.close()
        add_log("Buster configured: Google Cloud Speech-to-Text")
    except Exception as e:
        add_log(f"Buster speech config skipped: {e}")



_whisper_install_lock = threading.Lock()
_whisper_installed = False


def _ensure_whisper_installed():
    """Install openai-whisper (and pre-load base model) in a background thread.
    Called at app startup and after each OTA update so Whisper is ready before
    any CAPTCHA appears - never during a live CAPTCHA solve."""
    global _whisper_installed
    with _whisper_install_lock:
        if _whisper_installed:
            return
    def _worker():
        global _whisper_installed
        try:
            import whisper  # already installed?
        except ImportError:
            try:
                import subprocess, sys
                print("[Whisper] openai-whisper not found - installing in background...")
                subprocess.check_call(
                    [sys.executable, "-m", "pip", "install", "openai-whisper", "--quiet"],
                    timeout=300)
                import whisper
                print("[Whisper] Installed successfully.")
            except Exception as e:
                print(f"[Whisper] Install failed: {e}")
                return
        try:
            print("[Whisper] Pre-loading base model...")
            whisper.load_model("base")
            print("[Whisper] Base model ready.")
        except Exception as e:
            print(f"[Whisper] Model pre-load failed: {e}")
            return
        with _whisper_install_lock:
            _whisper_installed = True
    threading.Thread(target=_worker, daemon=True).start()


def solve_with_buster(driver, max_attempts=1):
    """PRIMARY: click Buster's own #solver-button (inside its closed shadow
    DOM, via CDP piercing) to solve the audio challenge - Buster does its own
    speech recognition (Wit.ai, keys bundled in the extension itself) so this
    needs no Gemini/API key of ours. Buster's button-creation code used to go
    dark because Google removed the #recaptcha-help-button anchor element it
    required - fixed directly at the source in
    extensions/buster/src/base/script.js (now anchors on the still-present
    .help-button-holder instead), so the button renders again and this can
    click it like before.

    FALLBACK: only if Buster exhausts every attempt above (extension missing
    from this profile, or it still can't get a clean sample), fall through to
    engine.solve_recaptcha_audio_directly - drives Google's own audio widget
    and transcribes the clip with Gemini. No-op (silently skipped) if no
    Gemini key is configured, same as if this fallback didn't exist."""
    from selenium.webdriver.common.by import By
    add_log("Trying Buster CAPTCHA solver...")
    found = False
    for _ in range(12):
        if not is_alive(driver):
            return False
        if driver.find_elements(By.CSS_SELECTOR, "iframe[src*='recaptcha']"):
            found = True
            break
        time.sleep(1)
    if not found:
        add_log("No reCAPTCHA iframe (text-only block).")
        return False

    # NOT checking _buster_service_worker_present() here anymore. Confirmed live
    # (real Rank Checker run, 3 real CAPTCHAs): Buster's extension was verified
    # loaded right after launch ("Buster CAPTCHA solver confirmed loaded."), yet
    # this per-CAPTCHA re-check reported "no service worker" on EVERY single one
    # of the 3 blocks that followed, even though nothing restarted the browser
    # in between. Root cause: Manifest V3 suspends an extension's background
    # service worker after ~30s of inactivity to save resources - it goes
    # dormant, not gone, and wakes back up on its own when its content script
    # needs it (e.g. a real click). Target.getTargets simply stops listing a
    # suspended service worker's target, so this check was a false negative on
    # a perfectly fine extension almost every time a search took >30s before
    # hitting a block - which skipped the entire Buster-button attempt (the
    # `if not buster_loaded: break` below) despite Buster genuinely being
    # available. Session.start() already confirms Buster loaded ONCE via
    # _verify_buster_loaded() right after launch - that's the real signal;
    # just always attempt the button dance below instead of re-deciding this
    # per CAPTCHA. If the button genuinely never renders (missing anchor, a
    # different block-page template, whatever), the existing retry loop
    # already logs that honestly and falls through on its own.

    for attempt in range(1, max_attempts + 1):
        if stop_event.is_set() or not is_alive(driver):
            return False
        add_log(f"Buster attempt {attempt}/{max_attempts}")
        if _recaptcha_status(driver) == "CHECKED":
            return True
        _click_checkbox(driver)
        time.sleep(3)
        if _recaptcha_status(driver) == "CHECKED":
            add_log("Solved by checkbox.")
            return True

        # Click Buster's button directly in whatever challenge is showing.
        # Buster switches to audio internally when clicked from an image
        # challenge - no need to switch first. Fall back to the explicit
        # audio-first dance only when the button isn't found in the current
        # challenge frame.
        _buster_direct = _cdp_click_solver_button(driver)
        if _buster_direct:
            add_log("Buster #solver-button clicked directly in challenge")
        if _buster_direct or _click_audio_and_buster(driver, skip_image_reload=False):
            # Give Buster up to 8s: extra time when started from an image
            # challenge since it has to switch to audio before solving.
            for _c in range(4):
                time.sleep(2)
                if not is_alive(driver):
                    return False
                if _recaptcha_status(driver) == "CHECKED":
                    add_log("CAPTCHA solved by Buster!")
                    return True
                try:
                    if classify_page(page_source(driver)) == "ok":
                        add_log("CAPTCHA solved manually!")
                        return True
                except Exception:
                    pass
            # Buster didn't solve in 8s. Try Python-side audio transcription
            # (Gemini / Whisper) immediately.
            add_log("Buster stalled - trying direct audio transcription (Gemini/Whisper)...")
            try:
                driver.switch_to.default_content()
                fr = driver.find_elements(By.CSS_SELECTOR,
                    "iframe[title*='recaptcha challenge'], iframe[src*='bframe']")
                if fr:
                    driver.switch_to.frame(fr[0])
                    if engine.solve_recaptcha_audio_directly(driver, logger=add_log):
                        driver.switch_to.default_content()
                        add_log("CAPTCHA solved via direct audio transcription!")
                        return True
                driver.switch_to.default_content()
            except Exception as _e:
                add_log(f"Direct audio transcription failed: {_e}")
                try: driver.switch_to.default_content()
                except Exception: pass

        clicked = False
        for _w in range(6):
            time.sleep(1.5)
            try:
                driver.switch_to.default_content()
                if _cdp_click_solver_button(driver):
                    add_log("Buster #solver-button clicked via CDP")
                    clicked = True
                    break
                fr = driver.find_elements(By.CSS_SELECTOR,
                    "iframe[title*='recaptcha challenge'], iframe[src*='bframe']")
                if fr:
                    driver.switch_to.frame(fr[0])
                driver.switch_to.default_content()
            except Exception:
                try: driver.switch_to.default_content()
                except Exception: pass
            if clicked:
                break
        if clicked:
            add_log("Buster button clicked, waiting up to 20s... (solve manually if you can)")
        else:
            add_log("Buster button not found - waiting for manual solve...")
        for _ in range(10):
            time.sleep(2)
            if not is_alive(driver):
                return False
            if _recaptcha_status(driver) == "CHECKED":
                add_log("CAPTCHA solved by Buster!")
                return True
            try:
                if classify_page(page_source(driver)) == "ok":
                    add_log("CAPTCHA solved manually!")
                    return True
            except Exception:
                pass

        reload_tries = random.randint(1, 3)
        for reload_try in range(reload_tries):
            if stop_event.is_set() or not is_alive(driver):
                return False
            add_log(f"Reloading CAPTCHA (retry {reload_try + 1}/{reload_tries})...")
            reloaded = False
            try:
                driver.switch_to.default_content()
                fr = driver.find_elements(By.CSS_SELECTOR,
                    "iframe[title*='recaptcha challenge'], iframe[src*='bframe']")
                if fr:
                    driver.switch_to.frame(fr[0])
                    reload_btn = driver.find_elements(By.CSS_SELECTOR,
                        "#recaptcha-reload-button, .reload-button-holder button, "
                        "button[id*='reload']")
                    if reload_btn:
                        reload_btn[0].click()
                        reloaded = True
                        add_log("Clicked CAPTCHA reload button")
                    driver.switch_to.default_content()
            except Exception:
                try: driver.switch_to.default_content()
                except Exception: pass
            if not reloaded:
                for _ in range(10):
                    time.sleep(2)
                    if not is_alive(driver):
                        return False
                    try:
                        if classify_page(page_source(driver)) == "ok":
                            add_log("CAPTCHA solved manually!")
                            return True
                    except Exception:
                        pass
                break
            time.sleep(3)
            if _recaptcha_status(driver) == "CHECKED":
                add_log("CAPTCHA solved after reload!")
                return True
            clicked2 = _click_audio_and_buster(driver)
            if clicked2:
                for _ in range(10):
                    time.sleep(2)
                    if not is_alive(driver):
                        return False
                    if _recaptcha_status(driver) == "CHECKED":
                        add_log("CAPTCHA solved by Buster after reload!")
                        return True
                    try:
                        if classify_page(page_source(driver)) == "ok":
                            add_log("CAPTCHA solved manually!")
                            return True
                    except Exception:
                        pass

    if is_alive(driver) and not stop_event.is_set() and _click_audio_and_buster(driver):
        for _ in range(12):
            time.sleep(2)
            if not is_alive(driver):
                return False
            if _recaptcha_status(driver) == "CHECKED":
                add_log("CAPTCHA solved by Buster on the audio challenge!")
                return True
            try:
                if classify_page(page_source(driver)) == "ok":
                    add_log("CAPTCHA solved!")
                    return True
            except Exception:
                pass

    # Last resort: Buster itself (checkbox + button-click + reload dance above)
    # exhausted every attempt - try driving Google's own audio widget directly
    # and transcribing the clip with Gemini, same as a human listening to it.
    # Only runs if a Gemini key is configured; otherwise it's a no-op and this
    # just reports the plain "could not solve" below like before.
    if is_alive(driver) and not stop_event.is_set():
        add_log("Buster exhausted its attempts - trying direct audio transcription as a fallback...")
        solved_directly = False
        try:
            driver.switch_to.default_content()
            fr = driver.find_elements(By.CSS_SELECTOR,
                "iframe[title*='recaptcha challenge'], iframe[src*='bframe']")
            if fr:
                driver.switch_to.frame(fr[0])
                solved_directly = engine.solve_recaptcha_audio_directly(driver, logger=add_log)
            driver.switch_to.default_content()
        except Exception as e:
            add_log(f"Direct audio fallback failed: {e}")
            try:
                driver.switch_to.default_content()
            except Exception:
                pass
        if solved_directly:
            for _ in range(8):
                time.sleep(2)
                if not is_alive(driver):
                    return False
                if _recaptcha_status(driver) == "CHECKED":
                    add_log("CAPTCHA solved (fallback audio transcription)!")
                    return True
                try:
                    if classify_page(page_source(driver)) == "ok":
                        add_log("CAPTCHA solved!")
                        return True
                except Exception:
                    pass

    add_log("Buster could not solve.")
    return False

def _kill_stale_profile_processes(profile_dir):
    """Kill any msedge.exe/msedgedriver.exe/chrome.exe/chromedriver.exe process
    already running against this exact profile directory before launching a new
    one. Chromium's SingletonLock means a new launch against a profile that's
    still held open by an orphaned process (one that never reached driver.quit()
    - e.g. a crashed run, or the app being force-closed mid-session) silently
    ATTACHES to that existing process/window instead of starting fresh, which
    means brand new command-line flags (like --proxy-server pointing at the
    local auth relay) are never actually applied - the stale window just keeps
    using whatever it was originally launched with. Matches on the profile path
    specifically (not a blanket kill of every browser process), so this can't
    touch the user's own separate, unrelated browser windows."""
    try:
        norm = os.path.normpath(profile_dir).replace("'", "''")
        ps = (
            "Get-CimInstance Win32_Process -Filter \"Name='msedge.exe' or Name='msedgedriver.exe' "
            "or Name='chrome.exe' or Name='chromedriver.exe'\" | "
            f"Where-Object {{ $_.CommandLine -like '*{norm}*' }} | "
            "ForEach-Object { Stop-Process -Id $_.ProcessId -Force -ErrorAction SilentlyContinue }"
        )
        subprocess.run(["powershell", "-NoProfile", "-Command", ps],
                        capture_output=True, timeout=15)
    except Exception:
        pass


def _deep_reset_profile(profile_dir):
    """Fully wipe a browser profile directory - not just cache/cookies (those
    already get cleared via CDP on every single launch regardless, see
    Session.start()'s Network.clearBrowserCookies call) but everything else
    that survives that: IndexedDB, Local Storage, and critically Chrome's own
    "Local State" file, which carries a stable per-profile installation ID
    that Chrome sends to Google as the X-Client-Data header on every request -
    a signal Google specifically designed to survive cookie-clearing, so it
    can still catch automation that clears cookies to evade detection. A
    profile that keeps getting soft-blocked despite an already-clean cookie
    jar can still be carrying a burned identity through this file alone.
    Used by _recover() so a genuinely fresh identity - not just a fresh
    cache - happens automatically, without a user ever having to manually
    delete a profile folder themselves."""
    import shutil
    try:
        shutil.rmtree(profile_dir, ignore_errors=True)
    except Exception:
        pass
    try:
        os.makedirs(profile_dir, exist_ok=True)
    except Exception:
        pass


def _clear_stale_proxy_preference(profile_dir):
    """Strip any leftover "proxy" key from this profile's saved Preferences (and
    Secure Preferences) files before launch.

    Root cause found live: the OLD proxy-auth extension (replaced by
    start_local_proxy_relay) called chrome.proxy.settings.set({..., scope:
    "regular"}), which Chromium writes PERMANENTLY into the profile's own
    Preferences file - not just for that one session. That setting survives
    forever afterward, regardless of what --proxy-server flag (or lack of one)
    a later launch passes, and is completely untouched by clearing cache/
    cookies (that's browsing data, not saved preferences) or by any app/OTA
    update (profile directories are local browser data, never something an
    update touches). Confirmed as the actual cause of a proxy login popup
    persisting on RUNS THAT PASSED NO PROXY AT ALL - live process-inspection
    proved the launched browser's command line had no --proxy-server flag,
    yet the popup still appeared, which only a preference baked into the
    profile itself (from an EARLIER session, back when the old extension
    was still in use) can explain. Confirmed happening across multiple
    users' machines, consistent with everyone who ran a Rank Checker session
    during that older code's lifetime having it silently written into their
    own local profile - something no code update could ever retroactively
    clear on its own."""
    for fname in ("Preferences", "Secure Preferences"):
        path = os.path.join(profile_dir, "Default", fname)
        if not os.path.exists(path):
            continue
        try:
            with open(path, "r", encoding="utf-8") as f:
                prefs = json.load(f)
            if "proxy" in prefs:
                del prefs["proxy"]
                with open(path, "w", encoding="utf-8") as f:
                    json.dump(prefs, f)
        except Exception:
            pass


def _ensure_developer_mode(profile_dir):
    """Force 'Developer mode' on in this profile's own Preferences before launch.

    Root cause found live (profile_ranking, confirmed via the real installed
    app's Chrome Preferences file): modern Chrome silently ignores
    --load-extension entirely - no error, no warning bar, nothing - unless
    Developer mode is already toggled on for that specific profile. Every
    "Buster CAPTCHA solver loaded" / "Buster clicked on the audio challenge"
    log line this app ever produced was fiction for any profile that never
    had this flag set - the code it was clicking was Google's own generic
    .help-button-holder "need help" element inside the audio challenge
    (coincidentally the same div Buster injects its real #solver-button
    into), never Buster's actual button, since Buster had never loaded into
    the browser at all. Confirmed on profile_ranking: zero entries existed
    under extensions.settings in its Preferences file - not merely
    disabled, never even attempted. Chrome's normal UI path for this is a
    one-time manual toggle in chrome://extensions, which obviously can't
    happen on an unattended automated profile - so it's set directly here
    instead, every launch, before Chrome's extension system initializes."""
    path = os.path.join(profile_dir, "Default", "Preferences")
    try:
        os.makedirs(os.path.dirname(path), exist_ok=True)
        prefs = {}
        if os.path.exists(path):
            with open(path, "r", encoding="utf-8") as f:
                prefs = json.load(f)
        ext = prefs.setdefault("extensions", {})
        ui = ext.setdefault("ui", {})
        if ui.get("developer_mode") is not True:
            ui["developer_mode"] = True
            with open(path, "w", encoding="utf-8") as f:
                json.dump(prefs, f)
    except Exception:
        pass


# --------------------------------------------------------------------------- #
# Session holder (driver + identity rotation)
# --------------------------------------------------------------------------- #
class Session:
    def __init__(self, headless, country, proxy_pool, browser_pref="auto", vpn_method="none",
                 latitude=None, longitude=None, lang="en", profile_key=None):
        self.headless = headless
        self.country = country
        self.pool = proxy_pool
        self.browser_pref = browser_pref
        self.vpn_method = vpn_method
        self.latitude = latitude
        self.longitude = longitude
        self.lang = lang
        # Dedicated per-tool browser profile so the four tools can run in parallel.
        self.profile_key = profile_key
        self.driver = None

    def _extensions(self):
        exts = []
        if self.headless:
            return exts
        if CONFIG.get("use_buster", True) and os.path.isdir(BUSTER_DIR):
            exts.append(BUSTER_DIR)
            # NOT confirmation it actually loaded - --load-extension is silently a
            # no-op on Chrome profiles without Developer mode enabled (see
            # _ensure_developer_mode). Real confirmation happens after launch via
            # _verify_buster_loaded().
            add_log("Buster CAPTCHA solver requested (verifying after launch...)")
        if self.vpn_method in ("windscribe",) and os.path.isdir(WINDSCRIBE_DIR):
            exts.append(WINDSCRIBE_DIR)
            add_log("Windscribe VPN loaded -- sign in once to activate")
        # "system" and "pause" rely on the user's OS-level VPN (Urban VPN desktop app,
        # ProtonVPN, Windscribe app, etc.) - no extension needed. Loading the Urban VPN
        # browser extension causes a registration error because it gets a different ID
        # when loaded as unpacked vs installed from the Chrome Web Store.
        if os.path.isdir(SERPCOUNTER_DIR):
            exts.append(SERPCOUNTER_DIR)
            add_log("SERP Counter loaded - results will show position numbers")
        return exts

    def start(self, rotate=False, force_no_proxy=False, deep_reset=False):
        self.quit()
        self.profile = mode_profile(self.profile_key) if self.profile_key else pick_profile()
        # Must kill any process still holding this profile's files BEFORE a
        # deep_reset wipe - self.quit() only closes THIS session's own
        # driver handle; a still-running orphaned browser process from an
        # earlier crashed/killed run keeps the profile's files locked on
        # Windows regardless. A wipe attempted while anything still holds
        # those locks silently fails (rmtree(ignore_errors=True) swallows
        # the failure) and leaves the "burned" identity fully intact -
        # confirmed live: an earlier version of this deep-reset ran before
        # this kill step and visibly made no difference across retries.
        _kill_stale_profile_processes(self.profile)
        if deep_reset:
            _deep_reset_profile(self.profile)
        _clear_stale_proxy_preference(self.profile)
        _ensure_developer_mode(self.profile)
        add_log(f"Using profile: {os.path.basename(self.profile)}"
                + (" (fully reset - fresh identity)" if deep_reset else ""))

        # Every install is based in India - if the system's own current exit IP is
        # already OUTSIDE India, the user has their own VPN connected. Proxies are a
        # limited shared resource (rate-limited, finite pool), so there's no reason
        # to also spend one when a VPN is already providing a different location -
        # for ranking specifically, the system's own IP/location doesn't matter at
        # all (the target country/city is set via Google's gl= param and a
        # geolocation override, not by where the request physically comes from).
        vpn_loc = None
        if not force_no_proxy and self.pool:
            try:
                vpn_loc = check_ip_location(logger=lambda *a: None)
            except Exception:
                vpn_loc = None
            if not (vpn_loc and vpn_loc.get("country") and vpn_loc.get("country") != "IN"):
                vpn_loc = None

        if force_no_proxy:
            proxy = None
            add_log("Proxy skipped for this attempt (going direct) - the configured "
                    "proxy pool kept failing to even connect.")
        elif vpn_loc:
            proxy = None
            add_log(f"System IP is already outside India ({vpn_loc.get('location', '')}) - "
                    f"a VPN looks connected, so the shared proxy pool is being skipped for "
                    f"this run (proxies are a limited resource - no need to spend one when a "
                    f"VPN is already giving a different exit location).")
        else:
            proxy = self.pool.next() if rotate else self.pool.current()
            if proxy is None and self.pool:
                proxy = self.pool.next()
            if proxy:
                # Validate the proxy at the system level (same raw requests-through-proxy
                # check "Check All Proxies" uses) BEFORE the browser ever launches or
                # touches Google - a dead/blocked proxy would otherwise only be discovered
                # after Google has already served a CAPTCHA to it. Rotates through the
                # pool on failure instead of handing a known-bad proxy to the browser.
                check = _check_one_proxy(proxy)
                tries = 1
                while check.get("status") != "working" and tries < len(self.pool.proxies):
                    add_log(f"Proxy {proxy.get('host')}:{proxy.get('port')} failed pre-flight "
                            f"check ({check.get('error') or 'no response'}) - trying next proxy in pool...")
                    proxy = self.pool.next()
                    check = _check_one_proxy(proxy)
                    tries += 1
                if check.get("status") == "working":
                    add_log(f"Using proxy {proxy.get('host')}:{proxy.get('port')} "
                            f"(verified working, exit IP {check.get('exit_ip')})")
                else:
                    # Every proxy in the pool failed pre-flight - confirmed real case: handing
                    # the browser a proxy already PROVEN dead here reliably produced a fully
                    # broken session (blank/unloadable Google pages, 0 results on every
                    # keyword) rather than the hoped-for "browser may still succeed" recovery.
                    # A direct connection has a real chance of working; a proxy we just
                    # verified can't even complete a plain HTTP request has none.
                    add_log(f"Entire proxy pool failed pre-flight checks (last: "
                            f"{proxy.get('host')}:{proxy.get('port')} - {check.get('error') or 'no response'}) "
                            f"- going direct for this run instead of using a known-dead proxy.")
                    proxy = None
        self.driver = engine.build_driver(
            self.profile, proxy=proxy, headless=self.headless,
            country=self.country, extra_extensions=self._extensions(),
            logger=add_log, browser_pref=self.browser_pref,
            latitude=self.latitude, longitude=self.longitude, lang=self.lang)
        with state_lock:
            state["driver"] = self.driver
        if CONFIG.get("use_buster", True) and os.path.isdir(BUSTER_DIR) and not self.headless:
            _verify_buster_loaded(self.driver)
            _configure_buster_google_speech(self.driver)
        # Always fetch FRESH rankings: a rank check must reflect the live SERP, never a
        # page served from disk cache or personalised by a prior session's cookies.
        # Disable the HTTP cache for the whole session and wipe any saved cache + cookies
        # before warm_up (which re-does Google's consent). Keeps results current.
        try:
            self.driver.execute_cdp_cmd("Network.setCacheDisabled", {"cacheDisabled": True})
            self.driver.execute_cdp_cmd("Network.clearBrowserCache", {})
            self.driver.execute_cdp_cmd("Network.clearBrowserCookies", {})
            add_log("Cleared cache & cookies - fetching fresh results")
        except Exception:
            pass
        try:
            warm_up(self.driver, self.country, add_log, lang=self.lang)
        except Exception as e:
            err_text = str(e)
            # A proxy that PASSED its own pre-flight HTTP check moments earlier can
            # still fail to actually carry browser traffic (upstream proxy dropped
            # between the check and first use, or the local unauthenticated relay
            # itself failed to bind/connect) - confirmed live: ERR_PROXY_CONNECTION_FAILED
            # on the very first warm-up navigation killed the entire run as an
            # unrecoverable "Fatal error" with zero retry, even though a plain direct
            # connection had a real chance of working (same principle already applied
            # to the pre-flight check above - a proxy just proven dead is worse than no
            # proxy). Retry this session once without the proxy before giving up,
            # rather than ending the whole batch over one bad connection.
            if proxy and any(m in err_text for m in (
                    "ERR_PROXY_CONNECTION_FAILED", "ERR_TUNNEL_CONNECTION_FAILED",
                    "ERR_CONNECTION_REFUSED", "ERR_CONNECTION_RESET",
                    "ERR_CONNECTION_TIMED_OUT", "ERR_SOCKS_CONNECTION_FAILED")):
                add_log(f"Proxy connection failed on warm-up ({e}) - retrying this "
                        f"session without a proxy instead of ending the run.")
                return self.start(rotate=True, force_no_proxy=True)
            # The browser hanging on its very first navigation is the exact symptom of
            # an unanswered proxy login prompt (a native browser dialog, not a web page
            # - there's nothing in the DOM for Selenium to click or fill, and no
            # credentials for a regular user to type even if they could see it). Give a
            # concrete, actionable message here instead of a generic timeout, since this
            # specific failure otherwise leaves someone staring at a login box they
            # have no way to complete.
            if proxy and proxy.get("user") and proxy.get("pass"):
                add_log(f"First page load failed ({e}) - if the browser window shows a "
                        f"proxy login prompt, the auto-fill didn't work this time. Don't "
                        f"enter anything there (you don't have the password) - stop this "
                        f"run and let your admin check the proxy setup instead.")
            raise
        return self.driver

    def quit(self):
        # A driver from engine._spawn_and_attach() is ATTACHED (via CDP's
        # debuggerAddress) to a browser process this app spawned by hand, not
        # one launched through Selenium/undetected-chromedriver's own launch
        # call - driver.quit() alone doesn't reliably kill a process it never
        # owned in the first place, so the real OS process (stashed as
        # driver._spawned_proc) needs its own explicit terminate().
        proc = getattr(self.driver, "_spawned_proc", None)
        try:
            if self.driver and is_alive(self.driver):
                self.driver.quit()
        except Exception:
            pass
        if proc is not None:
            try:
                if proc.poll() is None:
                    proc.terminate()
            except Exception:
                pass
        self.driver = None
        with state_lock:
            state["driver"] = None

# --------------------------------------------------------------------------- #
# Block recovery
# --------------------------------------------------------------------------- #
def _recover(sess, kind):
    add_log(f"Block detected ({kind}). Starting recovery...")

    if kind == "captcha" and not sess.headless:
        # Try Buster a few times before falling back to manual - randomized
        # (1-3) instead of always exactly 3, so recovery doesn't retry in the
        # same fixed count every single block (an easy pattern to fingerprint).
        if CONFIG.get("use_buster", True):
            if solve_with_buster(sess.driver, random.randint(1, 3)):
                return True

        # Buster exhausted all 3 attempts. A STALE profile is a confirmed real
        # cause of Buster silently failing to load at all into later challenges
        # (not just failing to solve one) - live inspection of a long-lived
        # profile's own Preferences file showed extensions.settings completely
        # empty (Buster, Windscribe, SERP Counter - none of them had ever
        # registered), while a brand-new profile loaded Buster's service worker
        # fine on the very first launch. deep_reset wipes the profile back to
        # that same clean state (also clears cookies/IndexedDB/Local State, so
        # it doubles as a fresh identity if an endlessly-regenerating audio
        # challenge was really about a distrusted exit IP rather than Buster).
        # Always do this before deciding what's next.
        add_log("Buster could not clear the CAPTCHA after 3 attempts - resetting to a "
                "fresh browser profile (a stale profile is a known cause of Buster "
                "silently failing to load at all, not just failing to solve)...")
        try:
            sess.start(rotate=bool(sess.pool), deep_reset=True)
        except Exception as e:
            add_log(f"Profile reset failed: {e}")
        else:
            # If a proxy pool was in play, the reset also rotated to a different
            # exit IP. If not (VPN/direct), the exit IP is unchanged - a captcha
            # genuinely caused by a distrusted IP may reappear - but Buster itself
            # should now actually be able to load into it instead of silently
            # failing, so it's worth letting the caller's own retry (re-search,
            # reload page, etc.) hit it with a working solver first. Either way
            # there's no captcha left on screen here to solve directly.
            return True

        # Reset itself failed - fall back to whatever manual recovery fits.
        if sess.vpn_method in ("system", "pause") and not sess.headless:
            bring_browser_to_front()
            return _manual_pause(
                "Buster could not clear the CAPTCHA after 3 attempts - this VPN exit IP "
                "is likely flagged by Google. Switch to a different VPN server/location "
                "in your VPN app, then click Resume"
            )

        bring_browser_to_front()
        return _captcha_manual_wait(sess.driver)

    # When using a VPN (system/pause), the current VPN IP is likely hard-blocked by Google.
    # Cooling down on the same IP won't help - ask the user to switch VPN server instead.
    if sess.vpn_method in ("system", "pause") and not sess.headless:
        bring_browser_to_front()
        return _manual_pause(
            "Google has blocked this VPN IP. Switch to a different VPN server/location "
            "in your VPN app, then click Resume"
        )

    # For non-captcha blocks (soft_block, http_403), try cooldown + restart
    retries = CONFIG.get("max_block_retries", 3)
    for i in range(1, retries + 1):
        if stop_event.is_set():
            return False
        backoff = min(120, 15 * (2 ** (i - 1))) + random.uniform(0, 8)
        # network_error is the "browser couldn't even connect" symptom - most likely
        # the proxy itself, not Google blocking this IP (that's soft_block/http_403,
        # where the proxy is the one thing actually protecting the real office IP, so
        # dropping it there would be counterproductive). Give the proxy pool one honest
        # retry first (rotates to a different entry, in case it was transient), then
        # fall back to a direct connection for the rest - confirmed live: a small/bad
        # pool can keep rotating back to the same failing proxy and never recover on
        # its own otherwise.
        skip_proxy = kind == "network_error" and i >= 2 and bool(sess.pool)
        add_log(f"Recovery {i}/{retries}: cooldown {backoff:.0f}s"
                + (" + trying a direct connection (no proxy)" if skip_proxy
                   else " + rotating proxy/identity" if sess.pool else " + fresh identity"))
        slept = 0
        while slept < backoff and not stop_event.is_set():
            time.sleep(1); slept += 1
        if stop_event.is_set():
            return False
        # soft_block/http_403 mean Google itself is flagging this specific
        # identity, not just a transient hiccup - the cache/cookie clear
        # start() already does on every launch isn't enough (Chrome's own
        # Local State file carries a stable per-profile ID that survives
        # that and keeps getting sent to Google regardless). Ask start()
        # for a genuine deep_reset (AFTER it kills any stale process still
        # holding the profile's files locked) so "fresh identity" is
        # actually fresh, not just fresh-looking.
        deep_reset = kind in ("soft_block", "http_403")
        try:
            sess.start(rotate=bool(sess.pool), force_no_proxy=skip_proxy, deep_reset=deep_reset)
        except BrowserClosedError:
            raise
        except Exception as e:
            add_log(f"Restart failed: {e}")
            continue
        try:
            kind2 = classify_page(page_source(sess.driver))
            if kind2 in ("ok", "empty", "consent"):
                add_log("Recovery looks clear.")
                return True
        except BrowserClosedError:
            raise
        except Exception:
            pass

    # All retries failed - last resort manual pause
    if CONFIG.get("manual_fallback", True) and not sess.headless:
        bring_browser_to_front()
        # soft_block/http_403 with no proxy configured means every retry above
        # (rotate/deep_reset) still went out on the SAME real exit IP - a
        # confirmed real case (2026-09-09): a rank-check run with no
        # proxy/VPN hit Google's flat per-IP rate-limit 403 consistently
        # around keyword #12. Automatic retries alone can't fix that (there's
        # no different IP to rotate to without one); a VPN is the one thing
        # that actually changes the exit IP without needing a proxy pool.
        if kind in ("soft_block", "http_403") and not sess.pool:
            return _manual_pause(
                f"Google is rate-limiting/blocking this connection ({kind}) after "
                f"automatic retries - every retry went out on the same real IP "
                f"since no proxy/VPN is set for this run. Connect a VPN (or set a "
                f"proxy in this tool's Proxy field) and click Resume - a different "
                f"exit IP is the actual fix here, not another retry."
            )
        return _manual_pause("Automatic recovery failed")
    return False


def _reanchor_locale(sess, country, lang):
    """After a CAPTCHA/block is cleared, explicitly re-navigate to the Google
    homepage with the ORIGINAL hl=lang&gl=country - solving a CAPTCHA challenge
    (or a soft-block interstitial) can leave Google's session cookies drifted
    toward whatever locale that challenge page itself was served in (which
    follows the exit IP's GeoIP, not our hl/gl params) - so a keyword restart
    after recovery shouldn't just resume typing into whatever page state we're
    now on; it should re-establish the exact same starting conditions (language,
    country) as the very first attempt for that keyword."""
    try:
        if is_alive(sess.driver):
            dom = google_domain(country)
            safe_get(sess.driver, f"https://www.{dom}/?gl={country}&hl={lang}")
            human_pause(1.5, 2.5)
    except BrowserClosedError:
        raise
    except Exception:
        pass


def _recover_page(sess, page_num):
    """A pagination page came back with 0 organic links.

    That is almost always a block (CAPTCHA / soft-block) or a transient empty
    render - NOT the true end of results. Previously the loop trusted the empty
    page, found no 'Next' button on it, and reported the keyword as "not found",
    producing false negatives whenever the site actually ranked deeper.

    Try to clear the page *in place* (no browser restart, so we keep our spot in
    the pagination) and re-extract. Returns (links, reason):
        (links, "ok")      recovered - links found
        ([],    "empty")   page is genuinely empty (real end of results)
        ([],    "blocked") a block persisted and could not be cleared (incomplete)
    """
    reason = "empty"
    retries = CONFIG.get("max_block_retries", 3)
    for attempt in range(1, retries + 1):
        if stop_event.is_set():
            return [], reason
        try:
            kind = classify_page(page_source(sess.driver))
        except BrowserClosedError:
            raise
        except Exception:
            kind = "empty"

        if kind == "signin_wall":
            # Google requires a login to show deeper results - no point retrying,
            # the wall won't clear without an authenticated session.
            add_log(f"Page {page_num}: Google sign-in wall - can't check further without login (results incomplete)")
            return [], "blocked"
        if kind == "captcha":
            reason = "blocked"
            add_log(f"CAPTCHA on page {page_num} - recovering (attempt {attempt}/{retries})...")
            cur = None
            try:
                cur = sess.driver.current_url
            except Exception:
                pass
            if not _recover(sess, kind):
                add_log(f"Could not clear CAPTCHA on page {page_num} - stopping (results incomplete)")
                return [], "blocked"
            # Cool down before reloading - reloading immediately after a solve usually just
            # re-serves the challenge (Google is rate-limiting this IP). A short backoff
            # gives it a moment; the durable fix for repeated page-2 blocks is a proxy/VPN.
            backoff = min(45.0, 8.0 * attempt) + random.uniform(0, 4)
            slept = 0.0
            while slept < backoff and not stop_event.is_set():
                time.sleep(1); slept += 1
            # Reload the page we were on so its results render after the solve.
            try:
                if cur and is_alive(sess.driver):
                    safe_get(sess.driver, cur)
                    human_pause(1.5, 2.5)
            except BrowserClosedError:
                raise
            except Exception:
                pass
        elif kind in ("soft_block", "http_403", "network_error"):
            reason = "blocked"
            add_log(f"Block ({kind}) on page {page_num} - cooling down and reloading "
                    f"(attempt {attempt}/{retries})...")
            # A hard soft_block/http_403 means Google is flagging this specific
            # IP/identity, not a transient render glitch - just refreshing the
            # SAME page on the SAME IP can never clear that (confirmed live:
            # 3 refreshes in a row, still 403, even with a 25-entry proxy pool
            # configured and sitting unused). _recover() already knows how to
            # actually fix this (cooldown + proxy rotation + deep profile
            # reset via sess.start(rotate=...)) - it was only ever wired up at
            # the per-keyword level, never here for a block mid-pagination.
            # sess.start() launches a brand new session with no memory of
            # where we were, so capture the exact URL first and navigate back
            # to it after recovery succeeds, same pattern as the captcha
            # branch above - that's what keeps our place in the pagination
            # instead of restarting the keyword from page 1.
            cur = None
            try:
                cur = sess.driver.current_url
            except Exception:
                pass
            if not _recover(sess, kind):
                add_log(f"Could not clear block on page {page_num} - stopping (results incomplete)")
                return [], "blocked"
            try:
                if cur and is_alive(sess.driver):
                    safe_get(sess.driver, cur)
                    human_pause(1.5, 2.5)
            except BrowserClosedError:
                raise
            except Exception:
                pass
        elif kind == "consent":
            add_log(f"Consent wall on page {page_num} - accepting and reloading...")
            try:
                engine.accept_consent(sess.driver, add_log)
                engine.accept_google_consent(sess.driver, add_log)
                human_pause(1.0, 2.0)
            except BrowserClosedError:
                raise
            except Exception:
                pass
        else:
            # Not a detected block - likely a slow/partial render. Reload once.
            add_log(f"Page {page_num}: 0 links ({kind}) - reloading (attempt {attempt}/{retries})...")
            human_pause(2.5, 4.5)
            try:
                if is_alive(sess.driver):
                    sess.driver.refresh()
                    human_pause(1.5, 2.5)
            except BrowserClosedError:
                raise
            except Exception:
                pass

        try:
            links = extract_organic(sess.driver)
        except BrowserClosedError:
            raise
        except Exception:
            links = []
        if links:
            return links, "ok"

    return [], reason


def _captcha_manual_wait(driver):
    """Show manual CAPTCHA prompt and auto-resume once the CAPTCHA clears —
    no Resume button click needed. Also resumes if user clicks Resume manually."""
    msg = ("CAPTCHA detected - solve it in the browser window. "
           "The tool will continue automatically once solved.")
    add_log(msg)
    with state_lock:
        state["captcha_msg"] = msg
        state["status"] = "paused"
    pause_event.clear()

    # Poll every 2 seconds - resume as soon as CAPTCHA disappears from the page
    while not stop_event.is_set() and not pause_event.is_set():
        time.sleep(2)
        try:
            src = page_source(driver)
            kind = classify_page(src)
            if kind in ("ok", "empty", "consent"):
                add_log("CAPTCHA solved - resuming automatically.")
                break
        except Exception:
            pass

    with state_lock:
        state["captcha_msg"] = ""
        if not stop_event.is_set():
            state["status"] = "running"
    # The auto-detect break above only exits THIS polling loop - it never set
    # pause_event, which is the actual gate every caller downstream blocks on
    # (rank_one's retry loop, the between-keywords wait, etc.). Without this,
    # an auto-cleared CAPTCHA left the UI saying "running" while the run sat
    # hung forever on a pause_event.wait() nobody had released - confirmed
    # real case: log showed "resuming automatically" and then nothing.
    pause_event.set()
    return not stop_event.is_set()


def _manual_pause(reason):
    add_log(f"{reason}. Pausing for manual solve - solve in the browser, then Resume.")
    bring_browser_to_front()
    with state_lock:
        state["captcha_msg"] = (f"{reason}. The browser window has been brought to the "
                                f"front - solve the CAPTCHA there, then click Resume.")
        state["status"] = "paused"
    pause_event.clear()
    pause_event.wait()
    with state_lock:
        state["captcha_msg"] = ""
        if not stop_event.is_set():
            state["status"] = "running"
    return not stop_event.is_set()

def _browser_closed_pause(sess):
    """Browser window was closed (by the user or a crash) mid-run. Instead of ending
    the whole run with an error, pause the same way a manual CAPTCHA solve does -
    already-checked items stay in the results (nothing is lost) - and on Resume,
    reopen a fresh browser so the caller can retry whatever item was in progress
    from the start. Returns False if the user stopped the run instead of resuming."""
    add_log("Browser window was closed. Click Resume to reopen it and continue - "
            "already-checked results are kept; the current item will be re-checked "
            "from the start.")
    with state_lock:
        state["captcha_msg"] = ("The browser window was closed. Click Resume to reopen it "
                                "and continue. Already-checked results are safe.")
        state["status"] = "paused"
    pause_event.clear()
    pause_event.wait()
    if stop_event.is_set():
        return False
    try:
        sess.start(rotate=bool(sess.pool))
        add_log("Browser reopened - resuming.")
    except Exception as e:
        add_log(f"Could not reopen browser: {e}")
        with state_lock:
            state["captcha_msg"] = ""
        return False
    with state_lock:
        state["captcha_msg"] = ""
        state["status"] = "running"
    return True


def _highlight_domain_in_serp(driver, domain_clean, first_only=False):
    """Highlight the target domain's organic result(s) in the LIVE SERP before the
    screenshot - like the SERP Highlighter extension: an orange outline, a soft
    background and a 'YOUR SITE' badge - so the client's position is obvious in the
    captured image.

    Matching is on the result's URL (the title link's href), NOT the title text.
    first_only=True highlights just the first match (for 'stop when domain found');
    otherwise every occurrence on the page is highlighted ('Scan All Pages').
    Returns how many results were highlighted."""
    js = r"""
    var dom = arguments[0], firstOnly = arguments[1];
    var count = 0;
    var anchors = document.querySelectorAll('a');
    for (var i = 0; i < anchors.length; i++) {
        if (firstOnly && count >= 1) break;
        var a = anchors[i];
        if (!a.querySelector || !a.querySelector('h3')) continue;   // organic title links
        // Match the result's HOST (or subdomain), NOT the title text or the domain
        // merely appearing in another site's URL path (e.g. trustpilot.com/review/
        // exactprint.co.uk must not highlight for exactprint.co.uk).
        var host = (a.hostname || '').toLowerCase().replace(/^www\./, '');
        var hostMatches = host === dom || (host.length > dom.length && host.slice(-(dom.length + 1)) === '.' + dom);
        if (!hostMatches) {
            // Google now routes many organic results through an opaque
            // /goto?url=<encoded blob> redirect, so a.hostname resolves to
            // google.com for those - not the real destination - exactly the
            // same gap extract_organic() hit. The <cite> under the title
            // still shows the real visible domain; check that too before
            // giving up on this result.
            var box0 = a.closest('.yuRUbf') || a.closest('[data-hveid]') || a.parentElement;
            var cite = box0 ? box0.querySelector('cite') : null;
            if (!cite) continue;
            var t = cite.textContent.trim().replace(/^https?:\/\//i, '');
            t = t.split(/[›»\/\s]/)[0].trim().toLowerCase();
            hostMatches = t === dom || (t.length > dom.length && t.slice(-(dom.length + 1)) === '.' + dom);
            if (!hostMatches) continue;
        }
        var box = a.closest('[data-hveid]') || a.closest('.g') || a.closest('.MjjYud') || a.parentElement;
        if (!box || box.getAttribute('data-stp-hl')) continue;
        box.setAttribute('data-stp-hl', '1');
        box.style.outline = '4px solid #ff5a00';
        box.style.outlineOffset = '3px';
        box.style.background = 'rgba(255,206,130,0.32)';
        box.style.borderRadius = '10px';
        box.style.position = 'relative';
        var badge = document.createElement('span');
        badge.textContent = '★ YOUR SITE';
        badge.style.cssText = 'display:inline-block;background:#ff5a00;color:#fff;' +
            'font:bold 12px Arial,sans-serif;padding:2px 9px;border-radius:6px;margin:0 0 6px 0;';
        box.insertBefore(badge, box.firstChild);
        count++;
    }
    return count;
    """
    try:
        n = driver.execute_script(js, domain_clean, bool(first_only))
        return int(n) if n else 0
    except Exception:
        return 0


def _save_full_page_screenshot(driver, path):
    """Capture a full-page screenshot via CDP (entire scrollable page, not just viewport)."""
    import base64 as b64
    try:
        metrics = driver.execute_cdp_cmd("Page.getLayoutMetrics", {})
        content = metrics.get("contentSize", metrics.get("cssContentSize", {}))
        width = int(content.get("width", 1280))
        height = int(content.get("height", 3000))
        height = min(height, 15000)
        driver.execute_cdp_cmd("Emulation.setDeviceMetricsOverride", {
            "mobile": False, "width": width, "height": height, "deviceScaleFactor": 1
        })
        result = driver.execute_cdp_cmd("Page.captureScreenshot", {
            "format": "png", "captureBeyondViewport": True
        })
        driver.execute_cdp_cmd("Emulation.clearDeviceMetricsOverride", {})
        with open(path, "wb") as f:
            f.write(b64.b64decode(result["data"]))
    except Exception:
        driver.save_screenshot(path)


def _upload_ranking_screenshot(path):
    """Upload a ranking SERP screenshot somewhere public so the exported CSV/sheet
    can carry a real shareable URL instead of the /api/screenshot/<file> link,
    which only resolves while this app's local server is running.

    ImgBB (real, purpose-built image host) is tried FIRST when a key is configured
    (Admin -> Sync API Keys) - it's the only option confirmed reliable, and checking
    it first avoids burning 30+ seconds per screenshot on dead hosts before reaching
    it. Pixeldrain is the fallback whenever ImgBB doesn't come back with a URL -
    no key configured, OR a configured key hit an error (rate limit, timeout, etc.):
    previously a configured-but-failing ImgBB key returned "" immediately without
    ever trying Pixeldrain, silently losing the shareable screenshot link for that
    row - confirmed real case: "Screenshot upload (ImgBB) failed: Rate limit
    reached." Dropped entirely: catbox.moe/0x0.st (unreachable/uploads disabled),
    transfer.sh (connection actively refused - service appears dead), storage.to
    (Cloudflare bot-challenge page instead of an upload response - can never work
    via a plain HTTP request, on any network) - all confirmed on a real machine,
    not just this sandbox."""
    # Supports multiple keys in the same config field (comma or newline separated) -
    # tried in order so a rate-limited key falls through to the next one instead of
    # dropping straight to Pixeldrain.
    imgbb_keys = [k.strip() for k in _re.split(r"[,\n]+", CONFIG.get("imgbb_api_key", "")) if k.strip()]
    for i, imgbb_key in enumerate(imgbb_keys):
        try:
            with open(path, "rb") as f:
                r = http_requests.post("https://api.imgbb.com/1/upload",
                                        params={"key": imgbb_key},
                                        files={"image": f}, timeout=10)
            data = r.json()
            url = (data.get("data") or {}).get("url", "")
            if r.status_code == 200 and data.get("success") and url:
                return url
            err = data.get("error", {}).get("message", r.text[:120])
            # IP-level ban: "forbidden" in the error means every key on this IP
            # will get the same response - no point trying the other keys.
            if "forbidden" in str(err).lower():
                add_log(f"Screenshot upload (ImgBB) failed: {err} - IP banned, skipping remaining keys, trying Pixeldrain instead.")
                break
            if i < len(imgbb_keys) - 1:
                add_log(f"Screenshot upload (ImgBB key {i+1}/{len(imgbb_keys)}) failed: {err} - trying next key.")
            else:
                add_log(f"Screenshot upload (ImgBB) failed: {err} - trying Pixeldrain instead.")
        except http_requests.exceptions.RequestException as e:
            # A network-level failure (timeout/connection error/DNS/etc.) means
            # api.imgbb.com ITSELF is unreachable right now - that's true no
            # matter which key is used, so burning through the other 19 keys
            # (each with its own timeout) was pure wasted time. Confirmed real
            # case: 20 keys x 25s timeout = ~8 minutes lost on a SINGLE
            # screenshot upload, every keyword, during an ImgBB outage - a
            # per-key API error (e.g. "Rate limit reached", a real JSON
            # response) is genuinely worth rotating keys for, but a raw
            # connection/timeout exception isn't, so stop at the first one
            # and go straight to Pixeldrain instead of grinding through the
            # rest of the pool for an identical failure every time.
            add_log(f"Screenshot upload (ImgBB) failed: {type(e).__name__}: {e} - looks like a "
                    f"service-wide outage, not a per-key issue - skipping the other "
                    f"{len(imgbb_keys) - i - 1} key(s) and trying Pixeldrain instead.")
            break
        except Exception as e:
            # Non-network exception (e.g. malformed JSON response) could
            # still be specific to this one key/response, so keep the
            # existing key-rotation behavior for this case.
            if i < len(imgbb_keys) - 1:
                add_log(f"Screenshot upload (ImgBB key {i+1}/{len(imgbb_keys)}) failed: {type(e).__name__}: {e} - trying next key.")
            else:
                add_log(f"Screenshot upload (ImgBB) failed: {type(e).__name__}: {e} - trying Pixeldrain instead.")

    # Pixeldrain fallback - either no ImgBB key was configured, or ImgBB itself
    # just failed above (shorter timeout since this is a fallback of last
    # resort, not worth a long wait if it's blocked on this network too).
    try:
        with open(path, "rb") as f:
            r = http_requests.post("https://pixeldrain.com/api/file", files={"file": f}, timeout=10)
        data = r.json()
        if r.status_code in (200, 201) and data.get("success") and data.get("id"):
            return "https://pixeldrain.com/u/" + data["id"]
        add_log(f"Screenshot upload (Pixeldrain) failed: {data.get('message', r.text[:120])}")
    except Exception as e:
        add_log(f"Screenshot upload (Pixeldrain) failed: {type(e).__name__}: {e}")
    return ""


# --------------------------------------------------------------------------- #
# Keyword ranking - hardened
# --------------------------------------------------------------------------- #
def rank_one(sess, keyword, domain, country, max_pages, search_mode="stop_on_found", city=None, lang="en"):
    domain_clean = clean_domain(domain)
    target = max_pages * 10

    for _try in range(CONFIG.get("max_block_retries", 3) + 1):
        if stop_event.is_set():
            return {"status": "stopped", "matches": []}
        pause_event.wait()
        if not is_alive(sess.driver):
            add_log("Browser lost - restarting for retry...")
            try:
                sess.start(rotate=bool(sess.pool))
            except Exception:
                raise BrowserClosedError("Browser closed and could not restart")

        human_search(sess.driver, keyword, country, add_log, city=city, lang=lang)

        src = page_source(sess.driver)
        kind = classify_page(src)

        if kind == "consent":
            add_log("Consent page detected - accepting...")
            engine.accept_consent(sess.driver, add_log)
            engine.accept_google_consent(sess.driver, add_log)
            human_search(sess.driver, keyword, country, add_log, city=city, lang=lang)
            src = page_source(sess.driver)
            kind = classify_page(src)

        if kind in ("captcha", "soft_block", "http_403", "network_error"):
            if not _recover(sess, kind):
                return {"status": "captcha", "matches": match_domain([], domain_clean)}
            # Google's own captcha/"sorry" page redirects back to the EXACT
            # search URL that triggered it once solved (confirmed live:
            # /sorry/index?continue=<the exact original search URL>&...) -
            # the real results are already loaded at this point for a
            # same-session captcha solve (Buster or manual), so re-anchoring
            # to the homepage and re-typing/resubmitting the identical query
            # was pure waste, discarding a page already solved for. Worse,
            # it's exactly the kind of repeated-automated-resubmission
            # traffic pattern that makes Google MORE likely to serve another
            # CAPTCHA right back - so this isn't just slower, it was actively
            # counterproductive. soft_block/http_403/network_error still
            # restart the browser via _recover() above, so locale can
            # genuinely drift for those - only skip the restart for a
            # same-session captcha solve that already left us on real results.
            if kind == "captcha" and classify_page(page_source(sess.driver)) == "ok":
                pass
            else:
                _reanchor_locale(sess, country, lang)
                continue

        # Poll the SAME already-loaded page for organic links to appear, instead of
        # gambling on a fixed sleep duration then giving up. A fixed wait (tried at
        # 1s, then 2.5s+2.5s+4s) still produced false "0 links" reads live, on a
        # page later screenshotted showing real, fully-rendered results - render
        # time after a CAPTCHA-solve-and-resubmit cycle specifically varies too
        # much to guess correctly with a static sleep. Polling adapts to however
        # long THIS page actually takes, up to a generous ceiling, and - critically
        # - never retypes/resubmits the query while polling, unlike the retry
        # path below: repeatedly resubmitting the same search in quick succession
        # is exactly the kind of traffic pattern that makes Google MORE likely to
        # flag the session with a CAPTCHA, so avoiding that here (not just here for
        # speed) directly reduces CAPTCHA risk rather than adding to it.
        links_page1, dbg = extract_organic(sess.driver, debug=True)
        poll_deadline = time.time() + 12.0
        consent_tried = False
        while not links_page1 and time.time() < poll_deadline:
            time.sleep(1.5)
            if not consent_tried:
                engine.accept_consent(sess.driver, add_log)
                engine.accept_google_consent(sess.driver, add_log)
                consent_tried = True
            links_page1, dbg = extract_organic(sess.driver, debug=True)
        # A page-1 load that STILL comes back with zero organic links after a full
        # 12-second poll means classify_page() likely mis-called this "ok" on a
        # weak/generic marker (e.g. a bare id="search" div present on non-SERP
        # variants too), even though the real results container (#rso) never
        # rendered - confirmed live case: h3=0 jsname=0 zReHs=0 rso=False, yet
        # classify_page still returned "ok" and this search was reported as a
        # confident "not found" when Google never actually served real results at
        # all. Restart the whole keyword from scratch first (same as a recognized
        # block/captcha does) rather than trusting a page that produced nothing.
        if not links_page1 and _try < CONFIG.get("max_block_retries", 3):
            add_log(f"'{keyword}': page 1 still has 0 organic links after retry - "
                    f"restarting keyword from page 1 (retry {_try + 1}/{CONFIG.get('max_block_retries', 3)})")
            # Just re-navigating in the SAME session/proxy was a no-op retry whenever
            # the real cause was a dead proxy connection (confirmed live: a proxy that
            # failed its own pre-flight check produced 0 links on every retry, since
            # the browser could never actually reach Google through it in the first
            # place) - route through the same recovery path a recognized block uses,
            # which does a full restart with cooldown + a rotated/fresh proxy, giving
            # this an actual chance to succeed instead of repeating a doomed attempt.
            if not _recover(sess, "soft_block"):
                return {"status": "captcha", "matches": match_domain([], domain_clean)}
            _reanchor_locale(sess, country, lang)
            continue
        if links_page1:
            add_log(f"Page 1: {len(links_page1)} organic links:")
            for idx, l in enumerate(links_page1[:20], 1):
                try:
                    domain_part = l.split('//')[1].split('/')[0].replace('www.', '')
                except Exception:
                    domain_part = l[:50]
                add_log(f"  #{idx}: {domain_part}")
        else:
            add_log(f"Page 1: 0 links - URL={dbg.get('url','?')[:80]} "
                    f"h3={dbg.get('h3count','?')} jsname={dbg.get('jsname_count','?')} "
                    f"zReHs={dbg.get('zReHs_count','?')} rso={dbg.get('rso','?')}")
            if (dbg.get("h3count") or 0) > 0:
                # Real content rendered (headings present) but every extraction
                # strategy still came up empty - a genuine parsing gap (e.g. a
                # Sitelinks-enriched branded-query layout), not a block or a
                # truly empty page. Save the raw HTML so a report like this one
                # is diagnosable from real evidence next time, not just a log line.
                try:
                    safe_kw = "".join(c if c.isalnum() or c in (' ', '-', '_') else '_' for c in keyword)[:50]
                    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                    debug_path = os.path.join(_domain_folder(domain, "ranking"), f"{safe_kw}_{ts}_debug.html")
                    with open(debug_path, "w", encoding="utf-8") as f:
                        f.write(page_source(sess.driver))
                    add_log(f"Saved raw page source for debugging: {os.path.basename(debug_path)}")
                except Exception as e:
                    add_log(f"Could not save debug HTML: {e}")

        # Every organic URL seen on every page actually checked for this keyword,
        # in ranked order - not just the target domain's own matches. Powers the
        # "SERPs per keyword" CSV export (api_export_serps_csv), which lists what
        # was really showing in the top N pages for each keyword, not just where
        # the tracked domain landed.
        all_serp_urls = list(links_page1)

        # Ctrl+F search on page 1
        all_matches = find_domain_in_page(sess.driver, domain_clean, page_offset=0)
        if len(all_matches) > 1:
            # More than one listing on the same page - report the best (lowest)
            # position, but log every position found so a case where the wrong
            # one gets reported is diagnosable from the log alone.
            add_log(f"  {domain_clean} appears {len(all_matches)}x on this page: "
                    f"positions {[m['position'] for m in all_matches]} - using best (#{all_matches[0]['position']})")

        # Capture a HIGHLIGHTED screenshot of every page where the domain is found.
        # stop_on_found -> highlight just the first match; Scan All Pages -> every
        # occurrence. Captured per-page (before pagination navigates away) so a
        # Scan-All run shows the domain wherever it ranks, not just the last page.
        _first_only = (search_mode == "stop_on_found")

        def _shot_serp_page(page_matches):
            if not page_matches or not is_alive(sess.driver):
                return
            try:
                hl = _highlight_domain_in_serp(sess.driver, domain_clean, first_only=_first_only)
                if hl:
                    add_log(f"Highlighted {hl} result(s) for {domain_clean}")
                    time.sleep(0.3)
                safe_kw = "".join(c if c.isalnum() or c in (' ', '-', '_') else '_' for c in keyword)[:50]
                ts = datetime.now().strftime("%Y%m%d_%H%M%S")
                # Leading "_" - Report History's own scan already skips
                # "_"-prefixed files by convention (see _HISTORY_SKIP_PREFIXES)
                # for exactly this reason: a per-keyword screenshot is
                # supporting evidence for the one CSV report, not itself a
                # separate report entry to clutter that list with.
                ss_name = f"_{safe_kw}_{ts}.png"
                ss_path = os.path.join(_domain_folder(domain, "ranking"), ss_name)
                _save_full_page_screenshot(sess.driver, ss_path)
                ss_url = _upload_ranking_screenshot(ss_path)
                # Keep the local copy either way now - the leading "_" already
                # excludes it from Report History's own listing (see
                # _HISTORY_SKIP_PREFIXES), so keeping it doesn't reintroduce
                # the per-keyword-PNG clutter that prefix was added to fix; it
                # just means the evidence is available locally too, not only
                # via the (sometimes rate-limited/down) external host.
                if ss_url:
                    add_log(f"Screenshot URL: {ss_url}")
                else:
                    add_log(f"SERP screenshot saved locally: {ss_name} (ImgBB upload failed - kept as fallback)")
                for m in page_matches:
                    m["screenshot"] = ss_name
                    m["screenshot_url"] = ss_url if ss_url else f"/api/screenshot/{ss_name}"
            except Exception as e:
                add_log(f"Screenshot failed: {e}")

        if all_matches:
            _shot_serp_page(all_matches)

        # Paginate through ALL selected pages (respects max_pages regardless of search_mode)
        page_num = 1
        total_links = len(links_page1)
        blocked_incomplete = False
        incomplete_reason = "block"
        from selenium.webdriver.common.by import By
        from selenium.common.exceptions import TimeoutException

        # stop_on_found: stop as soon as domain is found on any page
        # check_all / multiple: keep going through all pages to find every occurrence
        keep_going = (not all_matches) if search_mode == "stop_on_found" else True

        if max_pages > 1 and keep_going:
            add_log(f"Checking up to {max_pages} pages...")
            _NEXT_SELECTORS = (
                "#pnnext, a[id='pnnext'], "
                "a[aria-label='Next page'], a[aria-label='Pagina successiva'], "
                "a[aria-label='Siguiente'], a[aria-label='Próxima página'], "
                "a[aria-label='Nächste Seite'], a[aria-label='Page suivante'], "
                "td.navend a"
            )
            while page_num < max_pages:
                try:
                    nxt = sess.driver.find_elements(By.CSS_SELECTOR, _NEXT_SELECTORS)
                    if not nxt:
                        add_log(f"No 'Next' button on page {page_num} - stopping")
                        break
                    # Human-like paging: scroll to the Next button and pause before AND after
                    # the click. Rapid back-to-back page clicks from one IP are what trip
                    # Google's CAPTCHA on page 2+; slowing this down reduces (does not
                    # eliminate) blocks. The real fix for deep pagination is a proxy/VPN.
                    try:
                        sess.driver.execute_script(
                            "arguments[0].scrollIntoView({block:'center'});", nxt[0])
                    except Exception:
                        pass
                    # Deeper pages are where Google's CAPTCHA triggers most - scale the
                    # pause up with page depth instead of using the same fixed window
                    # every time, so a long pagination run doesn't keep hammering at
                    # the same cadence that just got it flagged. Growth is capped at
                    # depth_mult=2.5 (was unbounded) - the anti-block benefit doesn't
                    # need to keep growing forever, and an uncapped multiplier made a
                    # full 9-10 page scan (keyword not found) take 3+ minutes, mostly
                    # from ~30s pauses on pages 6+ alone. Shallow pages (1-3), which
                    # were never the slow part, keep essentially the same pacing.
                    depth_mult = min(2.5, 1.0 + 0.22 * page_num)
                    human_pause(1.2 * depth_mult, 2.4 * depth_mult)
                    nxt[0].click()
                    human_pause(2.8 * depth_mult, 5.5 * depth_mult)
                    page_num += 1
                    # Check for sign-in wall immediately after navigation - no point
                    # calling extract_organic or attempting recovery if login is required.
                    if classify_page(page_source(sess.driver)) == "signin_wall":
                        add_log(f"Page {page_num}: Google sign-in wall - can't check further without login (results incomplete)")
                        blocked_incomplete = True
                        incomplete_reason = "signin_wall"
                        break
                    page_links = extract_organic(sess.driver)
                    if not page_links:
                        # 0 links is almost always a block or a transient empty render,
                        # NOT the end of results - try to clear it before trusting it.
                        page_links, reason = _recover_page(sess, page_num)
                        if not page_links:
                            if reason == "blocked":
                                add_log(f"Page {page_num}: blocked and could not recover - "
                                        f"stopping (results may be incomplete)")
                                blocked_incomplete = True
                            else:
                                add_log(f"Page {page_num}: 0 links - reached end of results")
                            break
                    total_links += len(page_links)
                    all_serp_urls.extend(page_links)
                    add_log(f"Page {page_num}: {len(page_links)} links")
                    # Rank = standard Google page position (page 2 always starts at 11,
                    # page 3 at 21, etc.) - the client-facing convention every rank tracker
                    # reports against, regardless of how many organic slots a given page
                    # actually rendered (local pack/AI overview/etc. can take some of a
                    # page's 10 slots without shifting what "page 2" means to a reader
                    # comparing this report against Google itself or another tool).
                    page_matches = find_domain_in_page(sess.driver, domain_clean,
                                                        page_offset=(page_num - 1) * 10)
                    if page_matches:
                        all_matches.extend(page_matches)
                        add_log(f"  Found at position {page_matches[0]['position']}")
                        _shot_serp_page(page_matches)   # highlight + screenshot this page
                    # stop_on_found: exit pagination as soon as domain appears
                    if search_mode == "stop_on_found" and all_matches:
                        break
                except BrowserClosedError:
                    raise
                except TimeoutException:
                    # Google occasionally serves a SERP (deep pagination
                    # especially) whose renderer never finishes painting -
                    # confirmed live via Edge's own "This page is having a
                    # problem / Error code: 39" page. Previously this was an
                    # unqualified "Pagination error" -> break, which reported
                    # a false "not found" even when the domain ranked on a
                    # page that was never actually reached. Cancel the hung
                    # load and try to recover in place (same machinery as a
                    # blocked/empty page) before giving up on this keyword.
                    add_log(f"Page {page_num + 1}: renderer hang (timeout) - attempting recovery...")
                    try:
                        sess.driver.execute_script("window.stop();")
                    except Exception:
                        pass
                    if not is_alive(sess.driver):
                        raise BrowserClosedError("Browser was closed")
                    time.sleep(2)
                    page_links, reason = _recover_page(sess, page_num + 1)
                    if page_links:
                        page_num += 1
                        total_links += len(page_links)
                        all_serp_urls.extend(page_links)
                        add_log(f"Page {page_num}: {len(page_links)} links (recovered after timeout)")
                        # Standard Google page position - see the matching comment above.
                        page_matches = find_domain_in_page(sess.driver, domain_clean,
                                                            page_offset=(page_num - 1) * 10)
                        if page_matches:
                            all_matches.extend(page_matches)
                            add_log(f"  Found at position {page_matches[0]['position']}")
                            _shot_serp_page(page_matches)
                        if search_mode == "stop_on_found" and all_matches:
                            break
                        continue
                    add_log(f"Page {page_num + 1}: could not recover after renderer timeout - "
                            f"stopping (results may be incomplete)")
                    blocked_incomplete = True
                    incomplete_reason = "timeout"
                    break
                except Exception as e:
                    add_log(f"Pagination error: {e}")
                    break

        matches = all_matches
        if matches:
            if search_mode == "stop_on_found":
                matches = matches[:1]
            # Screenshots were already captured per page (with the domain
            # highlighted) in _shot_serp_page, so no end-of-run capture is needed.
            # serp_url is already the exact URL shown in the SERP result (captured
            # straight from the page source in find_domain_in_page) - no extra page
            # load needed, and none is done, so the driver stays on the SERP page.
            add_log(f"'{keyword}': found at #{matches[0]['position']} "
                    f"({total_links} results across {page_num} pages)")
            return {"status": "found", "matches": matches, "pages": page_num, "all_serp_urls": all_serp_urls}
        if blocked_incomplete:
            # Sign-in wall: no retry - Google won't show results without login
            if incomplete_reason == "signin_wall":
                add_log(f"'{keyword}': Google sign-in wall at page {page_num} - "
                        f"not retrying (login required). Showing {(page_num - 1) * 10}+ in report.")
                return {"status": f"not_found (sign-in wall at page {page_num})",
                        "matches": [], "pages": page_num - 1, "incomplete": True, "all_serp_urls": all_serp_urls}
            reason_txt = "a block" if incomplete_reason == "block" else "a renderer timeout"
            max_retries = CONFIG.get("max_block_retries", 3)
            if _try < max_retries:
                add_log(f"'{keyword}': search cut short by {reason_txt} at page {page_num} - "
                        f"restarting keyword from page 1 (retry {_try + 1}/{max_retries})")
                _reanchor_locale(sess, country, lang)
                continue
            add_log(f"'{keyword}': search cut short by {reason_txt} at page {page_num} - "
                    f"ranking may exist deeper ({total_links} results seen)")
            return {"status": f"not_found (incomplete - {incomplete_reason} at page {page_num})",
                    "matches": [], "pages": page_num, "incomplete": True, "all_serp_urls": all_serp_urls}
        if page_num == 1 and total_links == 0:
            # Every retry (including the whole-keyword restarts above) still came
            # back with zero organic links on page 1 - Google never actually
            # served a real, parseable SERP for this keyword, so "not found" would
            # be reporting a search that never genuinely happened as if it were a
            # confident negative. Flag it the same way an unrecoverable block does.
            add_log(f"'{keyword}': page 1 never returned real results after all retries - "
                    f"reporting as inconclusive, not a confident not-found")
            return {"status": "not_found (incomplete - page 1 never loaded real results)",
                    "matches": [], "pages": page_num, "incomplete": True, "all_serp_urls": all_serp_urls}
        add_log(f"'{keyword}': not in top {page_num} pages ({total_links} results)")
        return {"status": f"not_found in {page_num} pages", "matches": [], "pages": page_num,
                "all_serp_urls": all_serp_urls}

    return {"status": f"not_found in {max_pages} pages", "matches": [], "all_serp_urls": []}

def _vpn_pause_at_start(vpn_method, driver=None, expected_country=None):
    # Check through the browser (proxy-aware) when a driver is already running,
    # so this reflects the real exit IP of the session - not the machine's raw
    # system IP, which stays the same regardless of which proxy is configured.
    add_log("Checking your IP location...")
    loc = check_ip_location(driver=driver, logger=add_log, use_browser=bool(driver and is_alive(driver)))

    msgs = {
        "windscribe": "Windscribe is loaded. Click its icon in the browser toolbar, "
                      "sign in (free), connect to your target country, then click Resume.",
        "edge_secure": "Turn on Edge Secure Network: click the shield icon in Edge's "
                       "address bar and enable it, then click Resume.",
        "system": "Connect your VPN app (Urban VPN / ProtonVPN etc.) to the target "
                  "country now, then click Resume.",
        "pause": "Connect your VPN now (Windscribe/Urban VPN/any), then click Resume.",
    }

    # If a target country is set and the current IP already matches, skip the pause.
    # If it doesn't match, pause even if vpn_method is "none" - wrong geo = wrong results.
    current_country = (loc or {}).get("country", "").upper()
    target = (expected_country or "").upper()
    country_ok = not target or current_country == target

    msg = msgs.get(vpn_method)
    if country_ok and not msg:
        return True

    while True:
        if stop_event.is_set():
            return False
        if not country_ok:
            pause_msg = (
                f"VPN required: your IP is {current_country or 'unknown'} but target is {target}. "
                f"Connect a {target} VPN server then click Resume."
            )
        else:
            pause_msg = msg
        add_log("Paused for VPN setup.")
        with state_lock:
            state["captcha_msg"] = pause_msg
            state["status"] = "paused"
        pause_event.clear()
        pause_event.wait()
        with state_lock:
            state["captcha_msg"] = ""
            if not stop_event.is_set():
                state["status"] = "running"
        if stop_event.is_set():
            return False
        add_log("Checking IP after VPN connect (via browser)...")
        loc = check_ip_location(driver=driver, logger=add_log, use_browser=True)
        if loc:
            with state_lock:
                state["vpn_location"] = loc.get("location", "")
        current_country = (loc or {}).get("country", "").upper()
        country_ok = not target or current_country == target
        if country_ok:
            break
        add_log(f"IP is still {current_country}, expected {target} - please switch VPN server.")
    return True


def _vpn_disconnect_pause(vpn_method, driver=None):
    """After results are done, pause to let user disconnect VPN before browser closes."""
    if vpn_method in ("none", "proxy"):
        return
    loc = check_ip_location(driver=driver, logger=add_log, use_browser=bool(driver and is_alive(driver)))
    loc_str = loc.get("location", "VPN") if loc else "VPN"
    if driver and is_alive(driver):
        add_log(f"Analysis complete. VPN still connected ({loc_str}). Pausing to disconnect...")
        bring_browser_to_front()
        with state_lock:
            state["captcha_msg"] = (
                f"Analysis complete! Your VPN is still connected ({loc_str}).\n\n"
                f"Please disconnect your VPN now, then click Resume to close the browser.")
            state["status"] = "paused"
        pause_event.clear()
        pause_event.wait()
        with state_lock:
            state["captcha_msg"] = ""
    else:
        add_log("Reminder: Disconnect your VPN if it is still running.")

def run_rank_analysis(keywords, domain, country, delay, max_pages, headless, proxies,
                      browser_pref="auto", search_mode="stop_on_found", vpn_method="none",
                      latitude=None, longitude=None, city=None, lang="en", target_pages=None):
    _set_mode("ranking")
    sess = Session(headless, country, ProxyPool(proxies), browser_pref, vpn_method,
                   latitude, longitude, lang=lang, profile_key="ranking")
    try:
        with state_lock:
            state["status"] = "starting"
            state["domain"] = domain
        add_log("Launching hardened browser...")
        sess.start(rotate=bool(sess.pool))
        if not _vpn_pause_at_start(vpn_method, sess.driver, expected_country=country):
            return
        with state_lock:
            state["status"] = "running"

        last_ip_check = time.time()
        initial_ip = None
        with state_lock:
            initial_ip = state.get("vpn_location", "")

        # Keywords whose search was cut short by a CAPTCHA/block - retried at the end.
        incomplete = []   # list of (kw, kw_domain, kw_target, result_row_index)

        def _make_row(kw, kw_target, result):
            matches = result.get("matches", [])
            if matches:
                row = {"keyword": kw, "status": "found"}
                if kw_target:
                    row["target_page"] = kw_target
                for idx, m in enumerate(matches):
                    suffix = "" if idx == 0 else f"_{idx+1}"
                    row[f"position{suffix}"] = m["position"]
                    row[f"serp_url{suffix}"] = m["serp_url"]
                if matches[0].get("screenshot"):
                    row["screenshot"] = matches[0]["screenshot"]
                if matches[0].get("screenshot_url"):
                    row["screenshot_url"] = matches[0]["screenshot_url"]
                return row
            pages_checked = result.get("pages", 0)
            position_display = f"{pages_checked * 10}+" if result.get("incomplete") and pages_checked else "-"
            row = {"keyword": kw, "position": position_display, "serp_url": "",
                   "status": result.get("status", "not_found")}
            if kw_target:
                row["target_page"] = kw_target
            if result.get("incomplete"):
                row["incomplete"] = True
            return row

        for i, kw in enumerate(keywords):
            if stop_event.is_set():
                break
            pause_event.wait()
            if stop_event.is_set():
                break
            if not is_alive(sess.driver):
                if not _browser_closed_pause(sess):
                    raise BrowserClosedError("Browser closed and the run was stopped")

            # Check VPN location every 10 keywords to detect drift
            if vpn_method not in ("none", "proxy") and i > 0 and i % 10 == 0:
                if time.time() - last_ip_check > 120:
                    loc = check_ip_location(logger=add_log)
                    last_ip_check = time.time()
                    if loc:
                        cur_loc = loc.get("location", "")
                        with state_lock:
                            state["vpn_location"] = cur_loc
                        if initial_ip and cur_loc != initial_ip:
                            add_log(f"[warn] VPN location changed: {initial_ip} -> {cur_loc}")

            with state_lock:
                state["current_keyword"] = kw
                state["current_index"] = i + 1
                state["status"] = "running"
            add_log(f"Checking '{kw}' ({i+1}/{len(keywords)})")

            # Auto-recover if browser died between keywords
            if not is_alive(sess.driver):
                if not _browser_closed_pause(sess):
                    raise BrowserClosedError("Browser closed and the run was stopped")

            # With a real multi-proxy pool, restart on a freshly rotated IP for
            # EVERY keyword instead of running the whole batch on one IP and
            # only rotating reactively after a block. Confirmed live tonight:
            # hammering one IP with dozens of automated searches gets it
            # flagged regardless of how clean each individual request looks -
            # spreading load thin across many distinct IPs (one per search,
            # the same principle a dedicated traffic tool uses) is the
            # actual mitigation, not anything about a single request's own
            # stealth. Only kicks in with >1 proxy - a single manually-typed
            # proxy has nothing to rotate to, so restarting on it every
            # keyword would just add launch overhead for no benefit. Skips
            # keyword 0 - the initial sess.start() before this loop already
            # rotated onto a proxy, so restarting again here would just be a
            # redundant extra launch for the very first keyword.
            if i > 0 and len(sess.pool.proxies) > 1:
                sess.start(rotate=True)

            if not target_pages:
                target_pages = {}
            kw_target = target_pages.get(kw, "")
            kw_domain = domain
            if kw_target:
                from urllib.parse import urlparse as _up2
                _parsed = _up2(kw_target if "://" in kw_target else "https://" + kw_target)
                kw_domain = _parsed.netloc.replace("www.", "") or domain

            # If the browser dies mid-check (not just between keywords), pause and
            # retry the SAME keyword from scratch once it's reopened, rather than
            # losing the whole run - everything checked before this point is safe
            # in state["results"] already.
            from selenium.common.exceptions import TimeoutException as _TimeoutException
            _timeout_retries = 0
            while True:
                try:
                    result = rank_one(sess, kw, kw_domain, country, max_pages, search_mode, city=city, lang=lang)
                    break
                except BrowserClosedError:
                    if not _browser_closed_pause(sess):
                        raise BrowserClosedError("Browser closed and the run was stopped")
                    add_log(f"Retrying '{kw}' from the start after the browser reopened...")
                except _TimeoutException:
                    # A renderer-hang timeout that leaked past safe_get's own
                    # retry (some other unguarded Selenium call, e.g. a click
                    # that triggers navigation) - don't let one hung page
                    # crash the whole batch run (confirmed live: this used to
                    # surface as an unrecoverable "Fatal error", killing every
                    # remaining keyword). Retry the same keyword once if the
                    # browser is still alive; only escalate to the browser-
                    # closed recovery flow if it genuinely isn't.
                    _timeout_retries += 1
                    if _timeout_retries > 2:
                        raise
                    if is_alive(sess.driver):
                        add_log(f"Renderer timeout on '{kw}' - retrying (attempt {_timeout_retries}/2)...")
                        time.sleep(3)
                    elif not _browser_closed_pause(sess):
                        raise BrowserClosedError("Browser closed and the run was stopped")

            with state_lock:
                row = _make_row(kw, kw_target, result)
                state["results"].append(row)
                # Parallel to state["results"] (same index) - every organic URL seen
                # across all pages checked for this keyword, not just where the
                # tracked domain landed. Powers the separate "SERPs per keyword" CSV.
                state["serp_lists"].append({"keyword": kw, "urls": result.get("all_serp_urls", [])})
                if result.get("incomplete"):
                    incomplete.append((kw, kw_domain, kw_target, len(state["results"]) - 1))
            autosave()

            if i < len(keywords) - 1 and not stop_event.is_set():
                pause_event.wait()
                if not stop_event.is_set():
                    t0 = time.time()
                    # Quick neutral visit in a background tab (opens, loads, closes ~2s)
                    human_visit_neutral_bg(sess.driver, domain, add_log)
                    elapsed = time.time() - t0
                    # Hard 7s floor (bumped from 5, 2026-09-09 - see
                    # DEFAULT_CONFIG's min_keyword_delay comment) so the gap
                    # holds even on installs whose saved config.json still
                    # carries an older (lower) min_keyword_delay; a higher
                    # admin-configured value or UI delay still wins.
                    wait = max(0, max(CONFIG.get("min_keyword_delay", 7), delay, 7) + random.uniform(0.5, 2.5) - elapsed)
                    if wait > 0:
                        add_log(f"Waiting {wait:.0f}s before next keyword...")
                        t = 0
                        while t < wait and not stop_event.is_set():
                            time.sleep(1); t += 1

        # Retry pass: re-check keywords whose search was cut short by a CAPTCHA/block.
        # A fresh session (new profile, rotated proxy if a pool is set) resets the IP /
        # challenge state, giving the best chance to complete them - so a site that DOES
        # rank isn't left as a false "not found (incomplete)".
        if incomplete and not stop_event.is_set():
            add_log(f"Re-checking {len(incomplete)} keyword(s) that a block cut short...",
                    to_activity=True)
            for kw, kw_domain, kw_target, ridx in incomplete:
                if stop_event.is_set():
                    break
                pause_event.wait()
                if stop_event.is_set():
                    break
                try:
                    sess.start(rotate=True)   # fresh profile + rotate proxy for a clean IP
                except BrowserClosedError:
                    raise
                except Exception as re_err:
                    add_log(f"Could not restart browser for retry: {re_err}")
                    break
                cool = random.uniform(6, 12)
                t = 0
                while t < cool and not stop_event.is_set():
                    time.sleep(1); t += 1
                with state_lock:
                    state["current_keyword"] = f"{kw} (retry)"
                    state["status"] = "running"
                add_log(f"Re-checking '{kw}' (was cut short by a block)...")
                result = rank_one(sess, kw, kw_domain, country, max_pages, search_mode,
                                  city=city, lang=lang)
                with state_lock:
                    new_row = _make_row(kw, kw_target, result)
                    new_serp_entry = {"keyword": kw, "urls": result.get("all_serp_urls", [])}
                    if 0 <= ridx < len(state["results"]):
                        state["results"][ridx] = new_row   # replace the incomplete row
                        if ridx < len(state["serp_lists"]):
                            state["serp_lists"][ridx] = new_serp_entry
                        else:
                            state["serp_lists"].append(new_serp_entry)
                    else:
                        state["results"].append(new_row)
                        state["serp_lists"].append(new_serp_entry)
                if result.get("matches"):
                    add_log(f"'{kw}': retry found at #{result['matches'][0]['position']}",
                            to_activity=True)
                else:
                    add_log(f"'{kw}': retry -> {result.get('status', 'not_found')}")
                autosave()

        with state_lock:
            state["status"] = "stopped" if stop_event.is_set() else "completed"
        add_log("Rank analysis finished.", to_activity=True)
        autosave()
        _vpn_disconnect_pause(vpn_method, sess.driver)
    except BrowserClosedError as e:
        add_log(f"Browser closed: {e}")
        autosave()
        with state_lock:
            state["status"] = "error"
            state["error_msg"] = "Browser was closed. Results saved - Export CSV to download."
    except Exception as e:
        import traceback; traceback.print_exc()
        add_log(f"Fatal error: {e}")
        autosave()
        with state_lock:
            state["status"] = "error"; state["error_msg"] = str(e)
    finally:
        with state_lock:
            if state.get("start_time"):
                state["elapsed_at_end"] = time.time() - state["start_time"]
        sess.quit()

# --------------------------------------------------------------------------- #
# Index checker - hardened
# --------------------------------------------------------------------------- #
def _shot_index_or_count(driver, folder_domain, folder_mode, name_seed):
    """Screenshot the current SERP for the Indexing Checker / Results Count tools -
    same capture+upload pipeline as ranking's SERP screenshots (team-requested:
    a screenshot alongside the status helps verify the result). Returns
    (local_filename, public_url) - either can be empty on failure, never raises."""
    try:
        if not is_alive(driver):
            return "", ""
        safe = "".join(c if c.isalnum() or c in (' ', '-', '_') else '_' for c in name_seed)[:60]
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        # Leading "_" - excluded from Report History's own listing by
        # convention (_HISTORY_SKIP_PREFIXES), same reasoning as the Rank
        # Checker's own screenshots: supporting evidence, not itself a report.
        ss_name = f"_{safe}_{ts}.png"
        ss_path = os.path.join(_domain_folder(folder_domain, folder_mode), ss_name)
        _save_full_page_screenshot(driver, ss_path)
        ss_url = _upload_ranking_screenshot(ss_path)
        # Keep the local copy either way - the leading "_" already excludes
        # it from Report History's own listing, so it's available locally
        # too, not only via the (sometimes rate-limited/down) external host.
        if ss_url:
            add_log(f"Screenshot URL: {ss_url}")
        return ss_name, ss_url
    except Exception as e:
        add_log(f"Screenshot failed: {e}")
        return "", ""


def _looks_like_homepage(link, netloc):
    """True if `link`'s host matches `netloc` (www-insensitive) AND its path is
    root - used so a homepage check's domain-wide site: query only counts the
    HOMEPAGE ITSELF as indexed, not just any inner page of the domain showing
    up in the same results."""
    from urllib.parse import urlparse
    try:
        lp = urlparse(link if "//" in str(link) else "http://" + str(link))
    except Exception:
        return False
    host = lp.netloc.replace("www.", "").lower()
    target = netloc.replace("www.", "").lower()
    return host == target and lp.path.rstrip("/") in ("", "/")


def index_one(sess, raw_url, country, city=None, lang="en"):
    from urllib.parse import urlparse
    url = raw_url.strip()
    if not url.startswith("http"):
        url = "https://" + url
    p = urlparse(url)
    path_clean = p.path.rstrip("/")
    q = "site:" + p.netloc.replace("www.", "") + path_clean
    # A homepage URL's path becomes "" after rstrip - the query above then
    # naturally becomes a DOMAIN-WIDE "site:domain.com" (no path), which
    # returns every indexed page on the site, not just the homepage. Track
    # this so the verdict below only counts the homepage ITSELF as indexed,
    # not any inner page that happened to show up in the same results.
    is_homepage = path_clean in ("", "/")

    for _try in range(CONFIG.get("max_block_retries", 3) + 1):
        if stop_event.is_set():
            return {"status": "stopped", "indexed": "Unknown", "found_url": ""}
        human_search(sess.driver, q, country, add_log, city=city, lang=lang)
        src = page_source(sess.driver)
        kind = classify_page(src)
        if kind in ("captcha", "soft_block", "http_403", "network_error"):
            if not _recover(sess, kind):
                return {"status": "captcha", "indexed": "Unknown", "found_url": ""}
            _reanchor_locale(sess, country, lang)
            continue
        if "did not match any documents" in src.lower():
            ss_name, ss_url = _shot_index_or_count(sess.driver, p.netloc, "index", raw_url)
            return {"status": "ok", "indexed": "No", "found_url": "", "screenshot": ss_name, "screenshot_url": ss_url}
        links = extract_organic(sess.driver)
        ss_name, ss_url = _shot_index_or_count(sess.driver, p.netloc, "index", raw_url)
        if is_homepage:
            match = next((l for l in links if _looks_like_homepage(l, p.netloc)), None)
            if match:
                return {"status": "ok", "indexed": "Yes", "found_url": match, "screenshot": ss_name, "screenshot_url": ss_url}
            return {"status": "ok", "indexed": "No", "found_url": "", "screenshot": ss_name, "screenshot_url": ss_url}
        if links:
            return {"status": "ok", "indexed": "Yes", "found_url": links[0], "screenshot": ss_name, "screenshot_url": ss_url}
        return {"status": "ok", "indexed": "No", "found_url": "", "screenshot": ss_name, "screenshot_url": ss_url}
    return {"status": "ok", "indexed": "Unknown", "found_url": ""}

def run_index_analysis(urls, delay, headless, country, proxies,
                       browser_pref="auto", vpn_method="none",
                       latitude=None, longitude=None, city=None, lang="en"):
    _set_mode("index")
    sess = Session(headless, country, ProxyPool(proxies), browser_pref, vpn_method,
                   latitude, longitude, lang=lang, profile_key="index")
    try:
        with state_lock:
            state["status"] = "starting"
        add_log("Launching hardened browser...")
        sess.start(rotate=bool(sess.pool))
        if not _vpn_pause_at_start(vpn_method, sess.driver, expected_country=country):
            return
        with state_lock:
            state["status"] = "running"

        for i, url in enumerate(urls):
            if stop_event.is_set():
                break
            pause_event.wait()
            if stop_event.is_set():
                break
            if not is_alive(sess.driver):
                if not _browser_closed_pause(sess):
                    raise BrowserClosedError("Browser closed and the run was stopped")
            with state_lock:
                state["current_keyword"] = url
                state["current_index"] = i + 1
                state["status"] = "running"
            add_log(f"Index check '{url}' ({i+1}/{len(urls)})")
            while True:
                try:
                    result = index_one(sess, url, country, city=city, lang=lang)
                    break
                except BrowserClosedError:
                    if not _browser_closed_pause(sess):
                        raise BrowserClosedError("Browser closed and the run was stopped")
                    add_log(f"Retrying '{url}' from the start after the browser reopened...")
            with state_lock:
                state["results"].append({
                    "url": url, "indexed": result.get("indexed", "Unknown"),
                    "found_url": result.get("found_url", ""),
                    "status": result.get("status", "unknown"),
                    "screenshot": result.get("screenshot", ""),
                    "screenshot_url": result.get("screenshot_url", ""),
                    "checked_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
            autosave()
            if i < len(urls) - 1 and not stop_event.is_set():
                pause_event.wait()
                if not stop_event.is_set():
                    t0 = time.time()
                    human_visit_neutral_bg(sess.driver, None, add_log)
                    elapsed = time.time() - t0
                    wait = max(0, max(CONFIG.get("min_keyword_delay", 2), delay) + random.uniform(1, 3) - elapsed)
                    if wait > 0:
                        add_log(f"Waiting {wait:.0f}s before next URL...")
                        t = 0
                        while t < wait and not stop_event.is_set():
                            time.sleep(1); t += 1

        with state_lock:
            state["status"] = "stopped" if stop_event.is_set() else "completed"
        add_log("Index check finished.", to_activity=True)
        autosave()
        _vpn_disconnect_pause(vpn_method, sess.driver)
    except BrowserClosedError as e:
        add_log(f"Browser closed: {e}")
        autosave()
        with state_lock:
            state["status"] = "error"
            state["error_msg"] = "Browser closed. Results saved - Export CSV to download."
    except Exception as e:
        import traceback; traceback.print_exc()
        add_log(f"Fatal error: {e}")
        autosave()
        with state_lock:
            state["status"] = "error"; state["error_msg"] = str(e)
    finally:
        with state_lock:
            if state.get("start_time"):
                state["elapsed_at_end"] = time.time() - state["start_time"]
        sess.quit()

# --------------------------------------------------------------------------- #
# Search-results count - searches each keyword and reads Google's "About N results"
# --------------------------------------------------------------------------- #
def _capture_result_count(driver):
    """Read Google's 'About N results' total from the current SERP. Returns the
    number exactly as Google groups it (e.g. '16,500' or the Indian '20,20,00,000'),
    or '' if the page has no result-stats element."""
    import re as _rc
    def _extract(text):
        if not text:
            return ""
        # First number-like run (digits + grouping separators). Language-agnostic —
        # doesn't depend on the words "About"/"results", which are localised.
        m = _rc.search(r'\d[\d.,   ]*\d|\d', text)
        return m.group(0).strip("   ") if m else ""
    # 1) The count lives in #result-stats: "About 16,500 results (0.18 seconds)"
    try:
        from selenium.webdriver.common.by import By
        els = driver.find_elements(By.ID, "result-stats")
        if els:
            c = _extract(els[0].text or "")
            if c:
                return c
    except Exception:
        pass
    # 2) Fallback: pull #result-stats out of the page source and strip its tags
    try:
        src = page_source(driver) or ""
        m = _rc.search(r'id="result-stats"[^>]*>(.*?)</div>', src, _rc.S)
        if m:
            plain = _rc.sub(r'<[^>]+>', ' ', m.group(1))
            c = _extract(plain)
            if c:
                return c
        m = _rc.search(r'About\s+([\d.,   ]+?)\s+results', src)
        if m:
            return m.group(1).strip("   ")
    except Exception:
        pass
    return ""


def count_one(sess, keyword, country, city=None, lang="en"):
    """Search Google for the keyword and return its total 'About N results' count."""
    for _try in range(CONFIG.get("max_block_retries", 3) + 1):
        if stop_event.is_set():
            return {"status": "stopped", "results_count": ""}
        pause_event.wait()
        if not is_alive(sess.driver):
            raise BrowserClosedError("Browser closed before search")
        human_search(sess.driver, keyword, country, add_log, city=city, lang=lang)
        src = page_source(sess.driver)
        kind = classify_page(src)
        if kind == "consent":
            engine.accept_consent(sess.driver, add_log)
            engine.accept_google_consent(sess.driver, add_log)
            human_search(sess.driver, keyword, country, add_log, city=city, lang=lang)
            src = page_source(sess.driver)
            kind = classify_page(src)
        if kind in ("captcha", "soft_block", "http_403", "network_error"):
            if not _recover(sess, kind):
                return {"status": "captcha", "results_count": ""}
            _reanchor_locale(sess, country, lang)
            continue
        time.sleep(0.8)
        count = _capture_result_count(sess.driver)
        if count:
            add_log(f"'{keyword}': about {count} results")
            ss_name, ss_url = _shot_index_or_count(sess.driver, "results_count", "count", keyword)
            return {"status": "ok", "results_count": count, "screenshot": ss_name, "screenshot_url": ss_url}
        low = src.lower()
        if "did not match any documents" in low or "no results found" in low:
            add_log(f"'{keyword}': 0 results")
            ss_name, ss_url = _shot_index_or_count(sess.driver, "results_count", "count", keyword)
            return {"status": "ok", "results_count": "0", "screenshot": ss_name, "screenshot_url": ss_url}
        return {"status": "ok", "results_count": "N/A"}
    return {"status": "ok", "results_count": "N/A"}


def run_count_analysis(keywords, delay, headless, country, proxies,
                       browser_pref="auto", vpn_method="none",
                       latitude=None, longitude=None, city=None, lang="en"):
    _set_mode("count")
    sess = Session(headless, country, ProxyPool(proxies), browser_pref, vpn_method,
                   latitude, longitude, lang=lang, profile_key="count")
    try:
        with state_lock:
            state["status"] = "starting"
        add_log("Launching hardened browser...")
        sess.start(rotate=bool(sess.pool))
        if not _vpn_pause_at_start(vpn_method, sess.driver, expected_country=country):
            return
        with state_lock:
            state["status"] = "running"

        for i, kw in enumerate(keywords):
            if stop_event.is_set():
                break
            pause_event.wait()
            if stop_event.is_set():
                break
            if not is_alive(sess.driver):
                if not _browser_closed_pause(sess):
                    raise BrowserClosedError("Browser closed and the run was stopped")
            with state_lock:
                state["current_keyword"] = kw
                state["current_index"] = i + 1
                state["status"] = "running"
            add_log(f"Search results count '{kw}' ({i+1}/{len(keywords)})")
            while True:
                try:
                    result = count_one(sess, kw, country, city=city, lang=lang)
                    break
                except BrowserClosedError:
                    if not _browser_closed_pause(sess):
                        raise BrowserClosedError("Browser closed and the run was stopped")
                    add_log(f"Retrying '{kw}' from the start after the browser reopened...")
            with state_lock:
                state["results"].append({
                    "keyword": kw,
                    "results_count": result.get("results_count", ""),
                    "status": result.get("status", "unknown"),
                    "screenshot": result.get("screenshot", ""),
                    "screenshot_url": result.get("screenshot_url", ""),
                    "checked_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
            autosave()
            if i < len(keywords) - 1 and not stop_event.is_set():
                pause_event.wait()
                if not stop_event.is_set():
                    t0 = time.time()
                    human_visit_neutral_bg(sess.driver, None, add_log)
                    elapsed = time.time() - t0
                    wait = max(0, max(CONFIG.get("min_keyword_delay", 2), delay) + random.uniform(1, 3) - elapsed)
                    if wait > 0:
                        add_log(f"Waiting {wait:.0f}s before next keyword...")
                        t = 0
                        while t < wait and not stop_event.is_set():
                            time.sleep(1); t += 1

        with state_lock:
            state["status"] = "stopped" if stop_event.is_set() else "completed"
        add_log("Search results count finished.", to_activity=True)
        autosave()
        _vpn_disconnect_pause(vpn_method, sess.driver)
    except BrowserClosedError as e:
        add_log(f"Browser closed: {e}")
        autosave()
        with state_lock:
            state["status"] = "error"
            state["error_msg"] = "Browser closed. Results saved - Export CSV to download."
    except Exception as e:
        import traceback; traceback.print_exc()
        add_log(f"Fatal error: {e}")
        autosave()
        with state_lock:
            state["status"] = "error"; state["error_msg"] = str(e)
    finally:
        with state_lock:
            if state.get("start_time"):
                state["elapsed_at_end"] = time.time() - state["start_time"]
        sess.quit()

# --------------------------------------------------------------------------- #
# Backlink checker - visits each backlink URL, finds domain link, checks meta
# --------------------------------------------------------------------------- #
def _wait_page_ready(driver, timeout=10):
    """Block until the browser reports the document has finished loading, so anchors
    are actually present in the DOM before we scan for the backlink."""
    end = time.time() + timeout
    while time.time() < end:
        try:
            if driver.execute_script("return document.readyState") == "complete":
                return
        except Exception:
            return
        time.sleep(0.4)


def _page_blocked_or_empty(src):
    """True when the fetched page is a transient challenge / rate-limit / empty shell
    rather than the real content. On such pages the backlink would falsely read as
    'not found', so we retry once - this is what caused the '404 first, Ok on retry'
    inconsistency."""
    if not src or len(src) < 800:
        return True
    low = src.lower()
    markers = ("just a moment", "checking your browser", "enable javascript and cookies",
               "access denied", "attention required", "429 too many requests",
               "too many requests", "rate limited", "request blocked",
               "you have been blocked", "captcha-delivery", "cf-error-details")
    return any(m in low for m in markers)


def backlink_one(sess, backlink_url, target_domain, check_da=True):
    from urllib.parse import urlparse
    import re as _re
    url = backlink_url.strip()
    if not url.startswith("http"):
        url = "https://" + url
    target_clean = target_domain.lower().replace("www.", "").strip("/")

    # Load the page, waiting for it to finish and retrying ONCE if the first response
    # is a transient block / empty shell. Without this a slow or rate-limited first
    # load made the link read as missing ("404"), then present ("Ok") on a re-check.
    src = ""
    for attempt in range(2):
        try:
            safe_get(sess.driver, url)
        except Exception as e:
            if attempt == 0:
                human_pause(2, 4)
                continue
            return {"status": "error", "domain_found": "Error", "meta_robots": "N/A",
                    "link_type": "N/A", "link_url": "", "error": str(e)}
        if not is_alive(sess.driver):
            return {"status": "error", "domain_found": "Error", "meta_robots": "N/A",
                    "link_type": "N/A", "link_url": ""}
        _wait_page_ready(sess.driver, timeout=10)
        human_pause(2, 4)
        src = page_source(sess.driver)
        if not _page_blocked_or_empty(src):
            break
        if attempt == 0:
            human_pause(3, 6)  # settle, then one clean retry

    if not is_alive(sess.driver):
        return {"status": "error", "domain_found": "Error", "meta_robots": "N/A",
                "link_type": "N/A", "link_url": ""}

    # Capture final URL after any redirects
    try:
        final_url = sess.driver.current_url
    except Exception:
        final_url = url

    # Check meta robots
    meta_robots = "index"
    meta_match = _re.search(r'<meta\s[^>]*name=["\']robots["\'][^>]*content=["\']([^"\']+)["\']',
                            src, _re.IGNORECASE)
    if not meta_match:
        meta_match = _re.search(r'<meta\s[^>]*content=["\']([^"\']+)["\'][^>]*name=["\']robots["\']',
                                src, _re.IGNORECASE)
    if meta_match:
        content = meta_match.group(1).lower()
        if "noindex" in content:
            meta_robots = "noindex"
        else:
            meta_robots = "index"

    # Find target domain links. Profile/directory sites usually wrap the outbound
    # website link in a redirect/tracking URL (e.g. href="/outbound?url=https%3A%2F%2F
    # target.com" or a l.php?u=... wrapper), so the anchor's NETLOC is the host site, not
    # the target - matching only the netloc misses a link that's genuinely there. We match
    # the target anywhere in the DECODED href, and fall back to scanning the rendered HTML.
    from urllib.parse import unquote as _unquote
    domain_found = "No"
    link_url = ""
    link_type = "N/A"

    def _host_is_target(host):
        host = (host or "").lower().replace("www.", "").strip("/")
        return bool(host) and (host == target_clean
                               or host.endswith("." + target_clean)
                               or target_clean.endswith("." + host))

    try:
        from selenium.webdriver.common.by import By
        anchors = sess.driver.find_elements(By.TAG_NAME, "a")
        for a in anchors:
            try:
                href = (a.get_attribute("href") or "").strip()
                if not href or href.startswith(("javascript:", "#", "mailto:", "tel:")):
                    continue
                parsed = urlparse(href)
                decoded = _unquote(href).lower()
                if _host_is_target(parsed.netloc) or target_clean in decoded:
                    domain_found = "Yes"
                    link_url = href
                    rel = (a.get_attribute("rel") or "").lower()
                    link_type = "nofollow" if "nofollow" in rel else "dofollow"
                    break
            except Exception:
                continue
    except Exception:
        pass

    # Fallback: some sites inject the website link via JS or nest it in a way the anchor
    # scan misses. Look for the target inside any href in the rendered HTML.
    if domain_found == "No" and target_clean:
        try:
            m = _re.search(r'href=["\']([^"\']*' + _re.escape(target_clean) + r'[^"\']*)["\']',
                           src, _re.IGNORECASE)
            if m:
                domain_found = "Yes"
                link_url = m.group(1)
                seg = src[max(0, m.start() - 220): m.end() + 60]
                link_type = "nofollow" if _re.search(r'rel=["\'][^"\']*nofollow', seg, _re.IGNORECASE) else "dofollow"
        except Exception:
            pass

    da_val, dr_val, pa_val, da_src = "N/A", "N/A", "N/A", "N/A"
    if check_da:
        bl_domain = urlparse(url).netloc.replace("www.", "").lower()
        da_result = check_da_pa(sess.driver, bl_domain, log_fn=add_log)
        da_val = da_result.get("da", "N/A")
        dr_val = da_result.get("dr", "N/A")
        pa_val = da_result.get("pa", "N/A")
        da_src = da_result.get("source", "N/A")

    return {"status": "ok", "domain_found": domain_found, "meta_robots": meta_robots,
            "link_type": link_type, "link_url": link_url, "final_url": final_url,
            "da": da_val, "dr": dr_val, "pa": pa_val, "da_source": da_src}


def run_backlink_analysis(urls, domain, delay, headless, country, proxies,
                          browser_pref="auto", vpn_method="none", check_da=True,
                          latitude=None, longitude=None):
    _set_mode("backlink")
    sess = Session(headless, country, ProxyPool(proxies), browser_pref, vpn_method,
                   latitude, longitude, profile_key="backlink")
    try:
        with state_lock:
            state["status"] = "starting"
        add_log("Launching browser for backlink check...")
        sess.start(rotate=bool(sess.pool))
        if not _vpn_pause_at_start(vpn_method, sess.driver, expected_country=country):
            return
        with state_lock:
            state["status"] = "running"

        for i, url in enumerate(urls):
            if stop_event.is_set():
                break
            pause_event.wait()
            if stop_event.is_set():
                break
            if not is_alive(sess.driver):
                if not _browser_closed_pause(sess):
                    raise BrowserClosedError("Browser closed and the run was stopped")
            with state_lock:
                state["current_keyword"] = url
                state["current_index"] = i + 1
                state["status"] = "running"
            add_log(f"Checking backlink '{url}' ({i+1}/{len(urls)})")
            while True:
                try:
                    result = backlink_one(sess, url, domain, check_da=check_da)
                    break
                except BrowserClosedError:
                    if not _browser_closed_pause(sess):
                        raise BrowserClosedError("Browser closed and the run was stopped")
                    add_log(f"Retrying '{url}' from the start after the browser reopened...")
            add_log(f"  domain {'found' if result['domain_found']=='Yes' else 'not found'}, "
                    f"meta: {result['meta_robots']}, link: {result['link_type']}")
            with state_lock:
                state["results"].append({
                    "url": url, "domain_found": result.get("domain_found", "No"),
                    "meta_robots": result.get("meta_robots", "N/A"),
                    "link_type": result.get("link_type", "N/A"),
                    "link_url": result.get("link_url", ""),
                    "da": result.get("da", "N/A"), "pa": result.get("pa", "N/A"),
                    "dr": result.get("dr", "N/A"),
                    "da_source": result.get("da_source", "N/A"),
                    "status": result.get("status", "unknown"),
                    "checked_at": datetime.now().strftime("%Y-%m-%d %H:%M:%S")})
            autosave()
            if i < len(urls) - 1 and not stop_event.is_set():
                pause_event.wait()
                if not stop_event.is_set():
                    wait = max(2, delay) + random.uniform(1, 3)
                    t = 0
                    while t < wait and not stop_event.is_set():
                        time.sleep(1); t += 1

        with state_lock:
            state["status"] = "stopped" if stop_event.is_set() else "completed"
        add_log("Backlink check finished.", to_activity=True)
        autosave()
        _vpn_disconnect_pause(vpn_method, sess.driver)
    except BrowserClosedError as e:
        add_log(f"Browser closed: {e}")
        autosave()
        with state_lock:
            state["status"] = "error"
            state["error_msg"] = "Browser closed. Results saved - Export CSV to download."
    except Exception as e:
        import traceback; traceback.print_exc()
        add_log(f"Fatal error: {e}")
        autosave()
        with state_lock:
            state["status"] = "error"; state["error_msg"] = str(e)
    finally:
        with state_lock:
            if state.get("start_time"):
                state["elapsed_at_end"] = time.time() - state["start_time"]
        sess.quit()

# --------------------------------------------------------------------------- #
# Shared proxy pool (central sheet, admin-managed) - fetched server-side only,
# never returned to the browser. Used as an OCCASIONAL fallback so the office
# network's own IP doesn't take all the CAPTCHA heat - see _proxies_from_request.
# --------------------------------------------------------------------------- #
_shared_proxies_cache = {"data": [], "ts": 0}
_shared_proxies_lock = threading.Lock()
SHARED_PROXIES_TTL = 600
SHARED_PROXY_USE_CHANCE = 0.2         # baseline chance - no proxy in the pool matches the search's target country
SHARED_PROXY_USE_CHANCE_MATCHED = 0.7  # much higher chance when a pool proxy actually matches the target country -
                                        # this is the ideal case (an office-IP-hiding proxy that's ALSO geo-consistent
                                        # with the search), so use it far more often than the blind/random fallback.

# Common aliases so a human-entered "Region" value (e.g. "United Kingdom", "USA")
# still matches the 2-letter country codes the app uses internally (engine.GOOGLE_DOMAINS).
_REGION_COUNTRY_ALIASES = {
    "uk": "gb", "united kingdom": "gb", "great britain": "gb", "britain": "gb",
    "usa": "us", "united states": "us", "united states of america": "us", "america": "us",
    "australia": "au", "canada": "ca", "india": "in", "germany": "de", "france": "fr",
    "spain": "es", "italy": "it", "netherlands": "nl", "brazil": "br", "mexico": "mx",
    "japan": "jp", "korea": "kr", "south korea": "kr", "russia": "ru",
}


def _region_matches_country(region, country):
    """True if a proxy's free-text Region field (admin-entered) refers to the
    same country as the search's target `country` code. Tolerant of common
    naming variants (2-letter code, full name, "USA"/"UK") since Region isn't
    a validated/constrained field."""
    if not region or not country:
        return False
    r = region.strip().lower()
    c = country.strip().lower()
    if r == c:
        return True
    if _REGION_COUNTRY_ALIASES.get(r) == c:
        return True
    # Datacenter-proxy-style naming: "us-east", "us1", "US - New York"
    import re as _re_local
    if _re_local.match(rf"^{_re_local.escape(c)}([^a-z]|$)", r):
        return True
    return False


def _fetch_shared_proxies_now():
    email, password = auth.get_any_credentials()
    if not email:
        return
    try:
        result = auth._api_call({"action": "proxies_list", "email": email, "password": password})
        rows = result.get("proxies")
        if isinstance(rows, list):
            with _shared_proxies_lock:
                _shared_proxies_cache["data"] = [r for r in rows if r.get("active", True)
                                                  and r.get("host") and r.get("port")]
                _shared_proxies_cache["ts"] = time.time()
    except Exception:
        pass


def _shared_proxies():
    with _shared_proxies_lock:
        fresh = _shared_proxies_cache["data"] and (time.time() - _shared_proxies_cache["ts"] < SHARED_PROXIES_TTL)
        data = list(_shared_proxies_cache["data"])
    if not fresh:
        _fetch_shared_proxies_now()
        with _shared_proxies_lock:
            data = list(_shared_proxies_cache["data"])
    return data


# --------------------------------------------------------------------------- #
# Runtime API keys (central sheet, admin-managed; optional per-building
# overrides) - synced automatically in the background for every user, mirroring
# the shared-proxy pool above, instead of requiring a manual admin button press.
# --------------------------------------------------------------------------- #
RUNTIME_KEYS_TTL = 900


def _fetch_runtime_keys_now():
    """Merge central-sheet keys with this user's building override, if any, and
    write straight into CONFIG. Central keys come from the auth-gated
    runtime_keys action on the central gateway; the per-building override (if the
    building's own GSC-tracker sheet has a "Keys" tab) comes from that building's
    own GSC script - each building's admin manages their own override there
    without needing any central-sheet access.

    Returns True if BOTH fetch attempts succeeded (even if nothing changed),
    False if either failed - previously both failures were silently swallowed,
    so a transient hiccup right after app launch left CONFIG's keys empty for
    up to RUNTIME_KEYS_TTL (15 min) with zero indication anywhere that a sync
    had failed (confirmed real case: a GEO report run in that window fell back
    to placeholder FAQs even though the central Keys sheet had real values).
    _runtime_keys_sync_loop uses this to retry sooner instead of waiting the
    full interval after a failure."""
    global CONFIG
    email, password = auth.get_any_credentials()
    if not email:
        return False
    keys = {}
    ok = True
    try:
        result = auth._api_call({"action": "runtime_keys", "email": email, "password": password})
        if result.get("success"):
            keys.update({k: v for k, v in result.get("keys", {}).items() if v})
        else:
            ok = False
    except Exception as e:
        ok = False
        logging.warning(f"Runtime keys sync: central gateway fetch failed: {e}")
    try:
        webapp_url = _gsc_webapp_url()
        if webapp_url:
            resp = http_requests.post(webapp_url, json={"action": "get_keys"}, timeout=15)
            data = resp.json()
            if data.get("success"):
                keys.update({k: v for k, v in data.get("keys", {}).items() if v})
            else:
                ok = False
    except Exception as e:
        ok = False
        logging.warning(f"Runtime keys sync: per-building fetch failed: {e}")
    if keys:
        changed = any(CONFIG.get(k) != v for k, v in keys.items())
        for k, v in keys.items():
            CONFIG[k] = v.strip() if isinstance(v, str) else v
        if changed:
            save_config(CONFIG)
    return ok


RUNTIME_KEYS_RETRY_TTL = 60  # short retry after a failed sync, instead of waiting the full 15 min


BACKGROUND_UPDATE_CHECK_TTL = 1800  # 30 min


def _background_update_loop():
    """Pulls OTA updates on a timer for the life of the backend process, not just
    once when a page happens to load - the backend keeps running even after the
    browser window is closed (nothing kills it on window-close), so without this
    an update sits unfetched until someone next opens the app long enough for the
    in-page auto-check to fire. The in-page version-chip comparison already
    handles surfacing "restart to apply" correctly regardless of which check
    actually downloaded the files, since it just compares the running process's
    baked-in APP_VERSION against the manifest's version on every page poll."""
    while True:
        time.sleep(BACKGROUND_UPDATE_CHECK_TTL)
        try:
            result = updater.check_and_update(log_fn=lambda _m: None)
            if result.get("updated"):
                n = len(result.get("updated_files", []))
                print(f"[GRC] Background update check: {n} file(s) updated to v{result.get('remote_version')}")
                _ensure_whisper_installed()
        except Exception as e:
            print(f"[GRC] Background update check failed: {e}")


def _runtime_keys_sync_loop():
    """Waits for a logged-in user, fetches/merges runtime keys in the background,
    then refreshes every RUNTIME_KEYS_TTL seconds for the life of the app - so a
    key added centrally (or overridden per-building) reaches every machine
    automatically, without anyone needing to click 'Sync Keys'. On a failed
    sync (e.g. a transient network hiccup right after app launch), retries
    again in RUNTIME_KEYS_RETRY_TTL seconds instead of leaving CONFIG's keys
    stale/empty for the full 15-minute interval.

    Repeated failures only ever went to logging.warning() (a server-side log
    file no one actually looks at) - confirmed real case: one install's
    CONFIG silently held a wrong google_ads_customer_id for days with zero
    visible indication that its background sync might be failing. Surface it
    in-app (the same activity() log "Sync Keys" already uses) once it's
    clearly not transient, so a stuck sync gets noticed instead of quietly
    leaving stale credentials in place indefinitely."""
    consecutive_failures = 0
    warned = False
    while True:
        email, _pw = auth.get_any_credentials()
        if email:
            ok = _fetch_runtime_keys_now()
            if ok:
                if warned:
                    activity("API key sync recovered - keys are up to date again.")
                consecutive_failures = 0
                warned = False
            else:
                consecutive_failures += 1
                # 5 failures at the 60s retry interval = ~5 min of real
                # trouble, not a one-off network blip - worth surfacing once,
                # then again every ~15 failures so it doesn't spam the log.
                if consecutive_failures == 5 or (consecutive_failures % 15 == 0):
                    activity(f"API key sync has failed {consecutive_failures} time(s) in a row - "
                             f"this install's API keys may be stale until it recovers. Check your "
                             f"network, or use Admin > Sync Keys to retry manually.", "error")
                    warned = True
            time.sleep(RUNTIME_KEYS_TTL if ok else RUNTIME_KEYS_RETRY_TTL)
        else:
            time.sleep(15)


# --------------------------------------------------------------------------- #
# Helpers for request parsing
# --------------------------------------------------------------------------- #
def _least_recently_used(candidates):
    """Pick among the candidates that have gone longest without being used,
    with light randomization across the tied-oldest group instead of a single
    deterministic winner - the shared proxies cache only refreshes every
    SHARED_PROXIES_TTL seconds, so many independent local apps could otherwise
    all read the exact same 'last_used' snapshot and stampede onto the same
    'most idle' proxy at once. A proxy with no last_used value yet (never
    used, or the sheet predates the column) sorts first."""
    def _key(p):
        ts = (p.get("last_used") or "").strip()
        if not ts:
            return ""
        return ts
    ranked = sorted(candidates, key=_key)
    oldest_ts = _key(ranked[0])
    tied = [p for p in ranked if _key(p) == oldest_ts]
    return random.choice(tied)


def _mark_proxy_used_async(pick):
    """Fire-and-forget: tell the central sheet this proxy was just picked, so
    other users' independent local apps prefer a different one next time.
    Runs in a background thread with a short timeout - a slow/failed write
    here must never delay the actual run that's about to use this proxy."""
    def _do():
        try:
            email, password = auth.get_any_credentials()
            if not email:
                return
            auth._api_call({"action": "proxies_mark_used", "email": email, "password": password,
                            "host": pick.get("host", ""), "port": pick.get("port", "")}, timeout=8)
        except Exception:
            pass
    threading.Thread(target=_do, daemon=True).start()


def _proxies_from_request(data, country=None):
    proxies = []
    ph = (data.get("proxy_host") or "").strip()
    pp = (data.get("proxy_port") or "").strip()
    if ph and pp:
        proxies.insert(0, {
            "type": data.get("proxy_type", "http"), "host": ph, "port": pp,
            "user": (data.get("proxy_user") or "").strip(),
            "pass": (data.get("proxy_pass") or "").strip()})
    # Every automatic/silent proxy source is disabled for now, per explicit
    # instruction - a proxy should only ever be used when someone explicitly
    # types one into a tool's own Proxy/VPN field for that specific run.
    # Previously this ALSO silently included CONFIG["proxies"] (a persistent
    # admin-set list) unconditionally on every request - confirmed live: a run
    # used a real proxy even with the tool's own Proxy/VPN field completely
    # empty, traced back to this line, not the (already-disabled) shared-pool
    # auto-pick. Explicitly configuring a proxy in a tool's own field, per run,
    # is still fully supported and works correctly (verified live: pre-flight
    # check, local auth relay, and the real proxied search all worked with no
    # login popup) - only silent/automatic sources are off.
    return proxies

# --------------------------------------------------------------------------- #
# Flask routes - Auth
# --------------------------------------------------------------------------- #
@app.route("/api/auth/check")
def api_auth_check():
    """Check if user is authenticated (saved token)."""
    result = auth.check_saved_auth()
    if result.get("status") == "approved":
        result["accounts"] = auth.list_logged_in()
        result["api_configured"] = bool(auth._get_api_url())
    elif not auth._get_api_url():
        result = {"status": "no_api_url", "message": "User Auth URL not configured. Ask your admin to add it in Admin Settings."}
    return jsonify(result)

@app.route("/api/auth/login", methods=["POST"])
def api_auth_login():
    data = request.get_json(force=True) or {}
    email = (data.get("email") or "").strip()
    password = (data.get("password") or "").strip()
    if not email or not password:
        return jsonify({"status": "error", "message": "Email and password required."}), 400
    result = auth.login(email, password)
    return jsonify(result)

@app.route("/api/auth/logout", methods=["POST"])
def api_auth_logout():
    data = request.get_json(silent=True) or {}
    email = (data.get("email") or "").strip() or None
    return jsonify(auth.logout(email))

@app.route("/api/auth/accounts")
def api_auth_accounts():
    """List all logged-in accounts on this device."""
    return jsonify({"accounts": auth.list_logged_in()})

@app.route("/api/auth/version")
def api_auth_version():
    return jsonify(auth.check_version())

@app.route("/api/auth/change-password", methods=["POST"])
def api_change_password():
    data = request.get_json(silent=True) or {}
    old_pw = (data.get("old_password") or "").strip()
    new_pw = (data.get("new_password") or "").strip()
    if not old_pw or not new_pw:
        return jsonify({"status": "error", "message": "Current and new password are required."}), 400
    if len(new_pw) < 6:
        return jsonify({"status": "error", "message": "New password must be at least 6 characters."}), 400
    logged = auth.list_logged_in()
    if not logged:
        return jsonify({"status": "error", "message": "Not logged in."}), 401
    return jsonify(auth.change_password(logged[0]["email"], old_pw, new_pw))

@app.route("/api/auth/update-name", methods=["POST"])
def api_update_name():
    data = request.get_json(silent=True) or {}
    name = (data.get("name") or "").strip()
    if not name:
        return jsonify({"status": "error", "message": "Name cannot be empty."}), 400
    logged = auth.list_logged_in()
    if not logged:
        return jsonify({"status": "error", "message": "Not logged in."}), 401
    return jsonify(auth.update_name(logged[0]["email"], name))

@app.route("/api/auth/mac")
def api_auth_mac():
    """Return MAC address for display to user (token for admin)."""
    return jsonify({"mac": auth.get_mac_address()})

@app.route("/api/auth/formats")
def api_auth_formats():
    """Return allowed report formats for the current user."""
    fmts = auth.get_allowed_formats()
    return jsonify({"formats": fmts})

@app.route("/api/auth/tools")
def api_auth_tools():
    """Return allowed tools for the current user."""
    return jsonify({"tools": auth.get_allowed_tools()})

# --------------------------------------------------------------------------- #
# Flask routes - API
# --------------------------------------------------------------------------- #
@app.route("/")
def index():
    return render_template("index.html", version=APP_VERSION)

def _parse_keywords(raw_text):
    """Parse keywords textarea. Supports plain list or tab/comma-separated with headers.
    If first line headers contain 'keyword' and 'page', parse as keyword+target pairs.
    Returns (keywords_list, target_pages_dict).
    """
    import re
    lines = [l for l in raw_text.splitlines() if l.strip()]
    if not lines:
        return [], {}

    header = lines[0].lower()
    has_header = "keyword" in header and "page" in header
    if has_header and len(lines) > 1:
        sep = "\t" if "\t" in lines[0] else ","
        cols = [c.strip().lower() for c in lines[0].split(sep)]
        kw_idx = next((i for i, c in enumerate(cols) if "keyword" in c), None)
        pg_idx = next((i for i, c in enumerate(cols) if "page" in c), None)
        if kw_idx is not None:
            keywords = []
            target_pages = {}
            seen = set()
            for line in lines[1:]:
                parts = line.split(sep)
                kw = parts[kw_idx].strip() if kw_idx < len(parts) else ""
                pg = parts[pg_idx].strip() if pg_idx is not None and pg_idx < len(parts) else ""
                if not kw or kw.lower() in seen:
                    continue
                seen.add(kw.lower())
                keywords.append(kw)
                if pg:
                    if not re.match(r'https?://', pg, re.I):
                        pg = "https://" + pg
                    target_pages[kw] = pg
            return keywords[:100], target_pages
    keywords = list(dict.fromkeys(k.strip() for k in lines if k.strip()))[:100]
    return keywords, {}

@app.route("/api/start", methods=["POST"])
def api_start():
    data = request.get_json(silent=True) or {}
    mode = data.get("mode", "ranking")
    if not _require_tool(mode):
        return jsonify({"error": f"You don't have access to the {mode.title()} tool."}), 403
    # Pin this request to the requested tool's job so all state below is per-mode.
    _set_mode(mode)
    with state_lock:
        if state["status"] in ("running", "paused", "starting"):
            return jsonify({"error": f"{mode.title()} is already running. Stop or wait first."}), 400

    # Domain-based tools: if the user pasted a full URL into the domain field
    # (ranking domain, backlink "your domain to find"), trim it to just the host.
    domain = to_domain(data.get("domain") or "")
    keywords, target_pages = _parse_keywords(data.get("keywords") or "")
    if not domain and target_pages:
        from urllib.parse import urlparse as _up
        first_url = next(iter(target_pages.values()))
        domain = _up(first_url).netloc.replace("www.", "") or first_url
    country = (data.get("country") or CONFIG.get("default_country", "us")).strip().lower()
    delay = max(1, int(data.get("delay", 3)))
    max_pages = max(1, min(10, int(data.get("max_pages", CONFIG.get("default_pages", 5)))))
    headless = bool(data.get("headless", False))
    browser_pref = (data.get("browser", "auto") or "auto").strip().lower()
    search_mode = (data.get("search_mode", "stop_on_found") or "stop_on_found").strip()
    vpn_method = (data.get("vpn_method", "none") or "none").strip()
    city = (data.get("city") or "").strip() or None
    lang = (data.get("lang") or "en").strip().lower() or "en"
    latitude = None
    longitude = None
    if city and city in engine.CITY_COORDS:
        latitude, longitude = engine.CITY_COORDS[city]
    proxies = _proxies_from_request(data, country=country)

    # "proxy" (old, ambiguous single option - 2026-09-19 request: split into two
    # EXPLICIT choices so a team member always knows which one they picked
    # instead of one option silently meaning different things depending on
    # whether they happened to fill in the sidebar's manual Proxy/VPN fields):
    #   - proxy_your:  use exactly what's filled in under the sidebar's own
    #     Proxy/VPN section - if it's empty, that's a real user mistake, not
    #     something to silently paper over by grabbing an admin proxy instead.
    #   - proxy_admin: ALWAYS use the admin-configured shared pool, ignoring
    #     the manual fields entirely even if something's filled in there -
    #     falls back to scraping free public proxies only if the admin
    #     hasn't added any yet. Old installs still on the plain "proxy"
    #     value (pre-update) get this same admin-first behavior too.
    if vpn_method == "proxy_your":
        if not proxies:
            return jsonify({"error": "\"Your Proxy\" is selected but nothing is filled in under "
                                      "Proxy / VPN in the sidebar - enter one there, or switch the "
                                      "VPN method to \"Admin Proxy\"."}), 400
    elif vpn_method in ("proxy_admin", "proxy"):
        # Explicit instruction: stop relying on any paid/shared proxy pool -
        # go straight to free public proxies instead, with the user's own
        # system VPN (vpn_method "system"/"pause", untouched by this) as the
        # manual fallback when even that isn't enough. _shared_proxies() (the
        # central admin-managed sheet) is intentionally no longer consulted
        # here.
        add_log(f"Fetching free proxies for {country.upper()}...")
        proxies = engine.fetch_free_proxy_pool(country, count=15, logger=add_log)

    if mode == "ranking" and (not domain or not keywords):
        return jsonify({"error": "Domain and at least one keyword required."}), 400
    if mode == "index" and not keywords:
        return jsonify({"error": "At least one URL required."}), 400
    if mode == "backlink" and (not domain or not keywords):
        return jsonify({"error": "Domain and at least one backlink URL required."}), 400
    if mode == "count" and not keywords:
        return jsonify({"error": "At least one keyword required."}), 400

    with state_lock:
        state.update({"status": "starting", "current_keyword": "", "current_index": 0,
                      "total": len(keywords), "results": [], "serp_lists": [], "captcha_msg": "",
                      "error_msg": "", "mode": mode, "log": [], "domain": domain,
                      "start_time": time.time(), "csv_run_name": None})
    pause_event.set(); stop_event.clear(); clear_autosave()

    if city and latitude is not None:
        add_log(f"City: {city} - Geolocation sensor: {latitude}, {longitude}")

    if mode == "ranking":
        t = threading.Thread(target=run_rank_analysis,
                             args=(keywords, domain, country, delay, max_pages, headless,
                                   proxies, browser_pref, search_mode, vpn_method,
                                   latitude, longitude, city, lang, target_pages),
                             daemon=True)
    elif mode == "backlink":
        check_da = bool(data.get("check_da", True))
        t = threading.Thread(target=run_backlink_analysis,
                             args=(keywords, domain, delay, headless, country, proxies,
                                   browser_pref, vpn_method, check_da,
                                   latitude, longitude),
                             daemon=True)
    elif mode == "count":
        t = threading.Thread(target=run_count_analysis,
                             args=(keywords, delay, headless, country, proxies,
                                   browser_pref, vpn_method,
                                   latitude, longitude, city, lang),
                             daemon=True)
    else:
        t = threading.Thread(target=run_index_analysis,
                             args=(keywords, delay, headless, country, proxies,
                                   browser_pref, vpn_method,
                                   latitude, longitude, city, lang),
                             daemon=True)
    t.start()
    activity(f"{mode.title()} started - {domain or 'multi-target'} ({len(keywords)} keywords)")
    return jsonify({"status": "started", "total": len(keywords), "mode": mode})

def _pin_request_mode():
    """Pin the current request to a specific tool's job. Mode comes from JSON body or
    ?mode= query; defaults to ranking for backward compatibility."""
    m = None
    data = request.get_json(silent=True) or {}
    m = data.get("mode") or request.args.get("mode")
    _set_mode(m or "ranking")
    return getattr(_ctx, "mode")

@app.route("/api/pause", methods=["POST"])
def api_pause():
    _pin_request_mode()
    with state_lock:
        if state["status"] == "running":
            state["status"] = "paused"
    pause_event.clear()
    return jsonify({"status": "paused"})

@app.route("/api/resume", methods=["POST"])
def api_resume():
    _pin_request_mode()
    with state_lock:
        if state["status"] == "paused":
            state["status"] = "running"; state["captcha_msg"] = ""
    pause_event.set()
    return jsonify({"status": "running"})

@app.route("/api/stop", methods=["POST"])
def api_stop():
    _pin_request_mode()
    stop_event.set(); pause_event.set(); autosave()
    with state_lock:
        state["status"] = "stopped"
    return jsonify({"status": "stopped"})

@app.route("/api/reset", methods=["POST"])
def api_reset():
    _pin_request_mode()
    stop_event.set(); pause_event.set()
    with state_lock:
        state.update({"status": "idle", "current_keyword": "", "current_index": 0,
                      "total": 0, "results": [], "serp_lists": [], "captcha_msg": "", "error_msg": "",
                      "log": [], "domain": ""})
    stop_event.clear(); clear_autosave()
    return jsonify({"status": "idle"})

@app.route("/api/cities")
def api_cities():
    cities = [{"name": k} for k in engine.CITY_CANONICAL]
    # Merge custom cities from CONFIG
    custom = CONFIG.get("custom_cities", {})
    custom_names = set()
    for display_name in custom:
        custom_names.add(display_name)
        if display_name not in engine.CITY_CANONICAL:
            cities.append({"name": display_name})
    return jsonify(cities)

# --------------------------------------------------------------------------- #
# Admin - City Management
# --------------------------------------------------------------------------- #
@app.route("/api/admin/cities")
def api_admin_cities():
    custom = CONFIG.get("custom_cities", {})
    builtin = list(engine.CITY_CANONICAL.keys())
    return jsonify({"custom": custom, "builtin": builtin})

@app.route("/api/admin/add_city", methods=["POST"])
def api_admin_add_city():
    data = request.get_json(silent=True) or {}
    display = data.get("display", "").strip()
    canonical = data.get("canonical", "").strip()
    lat = data.get("lat")
    lng = data.get("lng")
    if not display or not canonical:
        return jsonify({"error": "Display name and canonical name are required"})
    custom = CONFIG.setdefault("custom_cities", {})
    # Never silently overwrite an existing location (built-in or custom) - a
    # re-add with different coordinates would corrupt the lat/lng already
    # in use for that city.
    existing = next((k for k in list(custom.keys()) + list(engine.CITY_CANONICAL.keys())
                     if k.strip().lower() == display.lower()), None)
    if existing:
        return jsonify({"error": f'"{existing}" is already added - skipped to avoid overwriting its coordinates.'})
    custom[display] = canonical
    # Register in engine dicts so ranking/UULE work immediately
    engine.CITY_CANONICAL[display] = canonical
    if lat is not None and lng is not None:
        try:
            lat_f, lng_f = float(lat), float(lng)
            engine.CITY_COORDS[display] = (lat_f, lng_f)
            CONFIG.setdefault("custom_city_coords", {})[display] = [lat_f, lng_f]
        except (ValueError, TypeError):
            pass
    save_config(CONFIG)
    return jsonify({"ok": True, "display": display})

@app.route("/api/admin/remove_city", methods=["POST"])
def api_admin_remove_city():
    data = request.get_json(silent=True) or {}
    display = data.get("display", "").strip()
    if not display:
        return jsonify({"error": "Display name required"})
    custom = CONFIG.get("custom_cities", {})
    if display in custom:
        del custom[display]
        coords = CONFIG.get("custom_city_coords", {})
        coords.pop(display, None)
        engine.CITY_CANONICAL.pop(display, None)
        engine.CITY_COORDS.pop(display, None)
        save_config(CONFIG)
    return jsonify({"ok": True})

@app.route("/api/admin/upload_cities", methods=["POST"])
def api_admin_upload_cities():
    """Bulk-add cities from CSV text.  Expected columns:
       City, Country, Latitude, Longitude [, Canonical]
    Canonical is optional - when omitted it is generated as "City,Country".
    Display name is built as "City, CC" (e.g. "Perth, AU")."""
    import csv, io
    data = request.get_json(silent=True) or {}
    csv_text = data.get("csv", "").strip()
    if not csv_text:
        return jsonify({"error": "No CSV data provided"})
    reader = csv.DictReader(io.StringIO(csv_text))
    # Normalise header names to lowercase for flexible matching
    if not reader.fieldnames:
        return jsonify({"error": "CSV appears empty or has no header row"})
    header_map = {h.strip().lower(): h for h in reader.fieldnames}
    city_col = header_map.get("city")
    country_col = header_map.get("country")
    lat_col = header_map.get("latitude") or header_map.get("lat")
    lng_col = header_map.get("longitude") or header_map.get("lng") or header_map.get("lon")
    canonical_col = header_map.get("canonical")
    if not city_col or not country_col:
        return jsonify({"error": "CSV must have at least 'City' and 'Country' columns"})
    custom = CONFIG.setdefault("custom_cities", {})
    added = []
    skipped = []
    for i, row in enumerate(reader, start=2):
        city_name = (row.get(city_col) or "").strip()
        country = (row.get(country_col) or "").strip()
        if not city_name or not country:
            skipped.append(f"Row {i}: missing city or country")
            continue
        display = f"{city_name}, {country}"
        # Canonical: use provided value or generate "City,Country"
        canonical = ""
        if canonical_col:
            canonical = (row.get(canonical_col) or "").strip()
        if not canonical:
            canonical = f"{city_name},{country}"
        custom[display] = canonical
        engine.CITY_CANONICAL[display] = canonical
        # Coordinates (optional)
        if lat_col and lng_col:
            lat_s = (row.get(lat_col) or "").strip()
            lng_s = (row.get(lng_col) or "").strip()
            if lat_s and lng_s:
                try:
                    lat_f, lng_f = float(lat_s), float(lng_s)
                    engine.CITY_COORDS[display] = (lat_f, lng_f)
                    CONFIG.setdefault("custom_city_coords", {})[display] = [lat_f, lng_f]
                except (ValueError, TypeError):
                    pass
        added.append(display)
    save_config(CONFIG)
    return jsonify({"ok": True, "added": added, "added_count": len(added),
                    "skipped": skipped, "skipped_count": len(skipped)})

@app.route("/api/admin/sample_cities_csv")
def api_admin_sample_cities_csv():
    """Return a sample CSV file for bulk city upload."""
    sample = (
        "﻿City,Country,Latitude,Longitude,Canonical\r\n"
        "Perth,AU,-31.9505,115.8605,\"Perth,Western Australia,Australia\"\r\n"
        "Sydney,AU,-33.8688,151.2093,\"Sydney,New South Wales,Australia\"\r\n"
        "Melbourne,AU,-37.8136,144.9631,\"Melbourne,Victoria,Australia\"\r\n"
        "Toronto,CA,43.6532,-79.3832,\"Toronto,Ontario,Canada\"\r\n"
        "Vancouver,CA,49.2827,-123.1207,\"Vancouver,British Columbia,Canada\"\r\n"
    )
    return Response(sample, mimetype="text/csv",
                    headers={"Content-Disposition": "attachment; filename=sample_cities.csv"})

@app.route("/api/screenshot/<path:filename>")
def api_screenshot(filename):
    safe = os.path.basename(filename)
    # Search in domain subfolders
    for root, dirs, files in os.walk(DOWNLOADS_DIR):
        if safe in files:
            return send_from_directory(root, safe)
    return send_from_directory(SCREENSHOTS_DIR, safe)

@app.route("/api/status")
def api_status():
    _pin_request_mode()
    with state_lock:
        snap = dict(state)
    snap.pop("driver", None)
    st = snap.get("start_time")
    if snap.get("status") in ("starting", "running", "paused") and st:
        snap["elapsed_seconds"] = time.time() - st
    else:
        snap["elapsed_seconds"] = snap.get("elapsed_at_end") or 0
    return jsonify(snap)

@app.route("/api/load-autosave")
def api_load_autosave():
    _pin_request_mode()
    data = load_autosave()
    if data and data.get("results"):
        with state_lock:
            state["results"] = data["results"]
            state["serp_lists"] = data.get("serp_lists", [])
            state["mode"] = data.get("mode", "ranking")
            state["status"] = "completed"
        return jsonify({"loaded": True, "count": len(data["results"]),
                        "saved_at": data.get("saved_at", "")})
    return jsonify({"loaded": False, "count": 0})

@app.route("/api/config", methods=["GET", "POST"])
def api_config():
    global CONFIG
    if request.method == "POST":
        global DOWNLOADS_DIR, SCREENSHOTS_DIR
        data = request.get_json(silent=True) or {}
        for k in DEFAULT_CONFIG:
            if k in data:
                CONFIG[k] = data[k]
        if "downloads_folder" in data:
            folder = (data["downloads_folder"] or "").strip()
            if folder and os.path.isdir(folder):
                CONFIG["downloads_folder"] = folder
                DOWNLOADS_DIR = folder
                SCREENSHOTS_DIR = folder
            elif not folder:
                CONFIG.pop("downloads_folder", None)
                DOWNLOADS_DIR = _DEFAULT_DOWNLOADS
                SCREENSHOTS_DIR = _DEFAULT_DOWNLOADS
        save_config(CONFIG)
        safe = {k: v for k, v in CONFIG.items() if k not in SENSITIVE_KEYS}
        return jsonify({"saved": True, "config": safe})
    cfg = {k: v for k, v in CONFIG.items() if k not in SENSITIVE_KEYS}
    cfg["downloads_folder"] = DOWNLOADS_DIR
    cfg["auth_api_url"] = CONFIG.get("auth_api_url", "")
    cfg["user_auth_url"] = CONFIG.get("user_auth_url", "")
    # indexing_api_url is just an endpoint (like auth_api_url above), safe to
    # show back for editing. indexing_api_key is a real bearer secret used to
    # authorize against the shared VPS pool - deliberately NOT re-exposed here
    # (this endpoint has no admin-only gate), only ever shown masked via
    # /api/admin/keys_status like every other API key, and write-only from
    # the Admin UI (typing a new value overwrites it; the old value is never
    # sent back to the browser).
    cfg["indexing_api_url"] = CONFIG.get("indexing_api_url", "")
    return jsonify(cfg)

@app.route("/api/export/csv")
def api_export_csv():
    _pin_request_mode()
    with state_lock:
        results = list(state["results"]); m = state.get("mode", "ranking")
        domain = state.get("domain", "")
        # Reuse the SAME filename autosave() has already been writing to
        # during this run (if any), instead of stamping a fresh timestamp on
        # every manual Export CSV click - one task should read as one report
        # file, not one autosave copy plus N separate manual-export copies.
        name = state.get("csv_run_name")
        if not name:
            name = _csv_report_name(m, domain, datetime.now().strftime("%Y%m%d_%H%M%S"))
            state["csv_run_name"] = name
    csv_data = _build_csv_text(m, results)
    try:
        folder = _domain_folder(domain, m)
        with open(os.path.join(folder, name), "w", encoding="utf-8", newline="") as f:
            f.write(csv_data)
    except Exception:
        pass
    return Response(csv_data, mimetype="text/csv",
                    headers={"Content-Disposition": f"attachment; filename={name}"})

@app.route("/api/export/serps-csv")
def api_export_serps_csv():
    """Every organic URL seen on every page actually checked, for every keyword -
    not just where the tracked domain landed (that's the regular Export CSV above).
    Layout: each keyword gets its own header row, followed by one row per SERP
    URL found for it (position + URL), so scrolling down one CSV shows exactly
    what was really showing in the top N pages for each keyword in turn."""
    _pin_request_mode()
    with state_lock:
        serp_lists = list(state.get("serp_lists", []))
        domain = state.get("domain", "")
    out = io.StringIO()
    w = csv.writer(out)
    w.writerow(["Keyword", "Position", "SERP URL"])
    for entry in serp_lists:
        kw = entry.get("keyword", "")
        urls = entry.get("urls") or []
        w.writerow([kw, "", ""])
        for pos, url in enumerate(urls, 1):
            w.writerow(["", pos, url])
    out.seek(0)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    _dslug = (domain or "report").lower().replace("https://", "").replace("http://", "").replace("www.", "").strip("/").split("/")[0].replace(":", "_") or "report"
    name = f"{_dslug}_serps_by_keyword_{ts}.csv"
    csv_data = "﻿" + out.getvalue()
    try:
        folder = _domain_folder(domain, "ranking")
        with open(os.path.join(folder, name), "w", encoding="utf-8", newline="") as f:
            f.write(csv_data)
    except Exception:
        pass
    return Response(csv_data, mimetype="text/csv",
                    headers={"Content-Disposition": f"attachment; filename={name}"})

@app.route("/api/health")
def api_health():
    return jsonify({"ok": True, "version": APP_VERSION})


# --------------------------------------------------------------------------- #
# Report History - not a database, just a listing of files every report tool
# already writes to its own "<domain slug> <tool suffix>" subfolder of
# DOWNLOADS_DIR (see _domain_folder above). Team ask: "no way to view a
# report generated yesterday without regenerating it" - every report tool
# already keeps the file on disk, this just surfaces what's already there.
# --------------------------------------------------------------------------- #
_HISTORY_SKIP_PREFIXES = ("_", "~$")   # internal temp/screenshot files, Office lock files


@app.route("/api/report-history")
def api_report_history():
    entries = []
    try:
        for folder_name in os.listdir(DOWNLOADS_DIR):
            folder_path = os.path.join(DOWNLOADS_DIR, folder_name)
            if not os.path.isdir(folder_path):
                continue
            # Convention: "<domain slug> <tool suffix>" (see _domain_folder) -
            # a folder with no space isn't one of ours, skip it rather than
            # guessing at a domain/tool split.
            if " " not in folder_name:
                continue
            domain_slug, suffix = folder_name.rsplit(" ", 1)
            try:
                filenames = os.listdir(folder_path)
            except Exception:
                continue
            for fname in filenames:
                if fname.startswith(_HISTORY_SKIP_PREFIXES):
                    continue
                fpath = os.path.join(folder_path, fname)
                if not os.path.isfile(fpath):
                    continue
                try:
                    stat = os.stat(fpath)
                except Exception:
                    continue
                entries.append({
                    "tool": suffix,
                    "domain": domain_slug,
                    "filename": fname,
                    "path": fpath,
                    "modified": stat.st_mtime,
                    "size": stat.st_size,
                })
    except Exception as e:
        logging.warning(f"Report history scan failed: {e}")
    entries.sort(key=lambda e: e["modified"], reverse=True)
    return jsonify(entries[:1000])


@app.route("/api/report-history/download")
def api_report_history_download():
    """Download a file the listing above pointed at - path is trusted only
    if it resolves inside DOWNLOADS_DIR, so this can't be used to read
    arbitrary files elsewhere on disk."""
    raw_path = request.args.get("path", "")
    real_downloads = os.path.realpath(DOWNLOADS_DIR)
    real_path = os.path.realpath(raw_path)
    if not (real_path == real_downloads or real_path.startswith(real_downloads + os.sep)) or not os.path.isfile(real_path):
        return jsonify({"error": "Invalid path"}), 400
    return send_file(real_path, as_attachment=True, download_name=os.path.basename(real_path))


@app.route("/api/check-updates", methods=["POST"])
def api_check_updates():
    """Run the OTA updater on demand - used by the Settings 'Check for updates'
    button and the auto-check on open, so users never touch the command line.
    Downloads any changed files to disk; a relaunch applies backend changes."""
    try:
        result = updater.check_and_update(log_fn=lambda _m: None)
    except Exception as e:
        return jsonify({"updated": False, "updated_files": [], "failed": [], "reason": str(e)})
    return jsonify(result)


@app.route("/api/restart", methods=["POST"])
def api_restart():
    """Relaunch the app from a button: start a fresh launcher, which kills this server
    and opens a new window. The current window closes itself client-side."""
    try:
        vbs = os.path.join(BUNDLE_DIR, "Start Tool.vbs")
        if os.path.exists(vbs):
            subprocess.Popen(["wscript.exe", vbs], cwd=BUNDLE_DIR,
                             creationflags=getattr(subprocess, "DETACHED_PROCESS", 0))
            return jsonify({"ok": True})
        return jsonify({"ok": False, "error": "launcher not found"})
    except Exception as e:
        return jsonify({"ok": False, "error": str(e)})

# --------------------------------------------------------------------------- #
# SEO On-Page Report - runs phase2 script as subprocess
# --------------------------------------------------------------------------- #
onpage_state = {
    "status": "idle",  # idle, running, completed, error
    "log": [],
    "domain": "",
    "output_zip": "",
    "error_msg": "",
    "progress": "",
}
onpage_lock = threading.Lock()
onpage_stop = threading.Event()

SCRIPTS_DIR = os.path.join(os.path.dirname(os.path.abspath(__file__)), "scripts")


# --------------------------------------------------------------------------- #
# On-page "target pages & keywords" parsing - order-agnostic (paste + Excel)
# --------------------------------------------------------------------------- #
import re as _re


def _looks_like_url(tok):
    """True if this token looks like a page URL/path rather than a keyword."""
    t = (tok or "").strip().lower()
    if not t:
        return False
    if t.startswith(("http://", "https://", "www.")):
        return True
    # A real URL/path never contains a raw space (a browser/server would see
    # it as %20 or a hyphen) - confirmed live a page TITLE, "24/7 Black Car
    # Service Tampa", was misidentified as a relative path purely because the
    # phrase "24/7" happens to contain a "/" - producing a bogus crawled URL
    # (domain + "/24/7 Black Car Service Tampa") that 404s and pollutes the
    # report. Reject anything with whitespace before the "/" check below.
    if " " in t:
        return False
    if "/" in t:                                  # relative path e.g. 'gold-coast/'
        return True
    return bool(_re.match(r"^[a-z0-9-]+(\.[a-z0-9-]+)+$", t))   # bare domain


def _split_keyword_rank(tok):
    """'keyword:12' -> ('keyword', '12'); 'keyword' -> ('keyword', None). Only splits
    on the LAST ':' when what follows looks like a ranking value (a number, or a
    not-ranked marker like 'NR'/'Not Found'), so a keyword that happens to contain a
    colon isn't misparsed."""
    t = (tok or "").strip()
    if ":" not in t:
        return t, None
    kw, _, rank = t.rpartition(":")
    kw, rank = kw.strip(), rank.strip()
    if not kw:
        return t, None
    if _re.match(r"^\d+(\.\d+)?$", rank) or rank.lower() in ("nr", "not found", "n/a"):
        return kw, (rank or None)
    return t, None


def _looks_like_rank(tok):
    """True if this token, on its own, looks like a ranking value rather than a
    keyword (used when a Ranking column lands in its own field, e.g. from Excel)."""
    t = (tok or "").strip().lower()
    return bool(t) and (bool(_re.match(r"^\d+(\.\d+)?$", t)) or t in ("nr", "not found", "n/a"))


def _parse_target_line(line):
    """Parse one row into (page, [keywords], {keyword: rank}).

    URL and keyword(s) may appear in EITHER column order, separated by a tab
    (Excel paste), a '|' (documented manual format), or 2+ spaces. Keywords may be
    comma-separated, each optionally suffixed 'keyword:12' with its ranking (from an
    optional Ranking column in the team's sheet). Relative paths are kept as-is (the
    phase-2 script resolves them against the domain via normalize_url)."""
    s = (line or "").strip()
    if not s:
        return None, [], {}
    if "\t" in s:
        parts = s.split("\t")
    elif "|" in s:
        parts = s.split("|")
    elif _re.search(r"\s{2,}", s):
        parts = _re.split(r"\s{2,}", s)
    else:
        parts = [s]
    parts = [p.strip() for p in parts if p.strip()]
    if not parts:
        return None, [], {}

    page = None
    kw_fields = []
    for tok in parts:
        if page is None and _looks_like_url(tok):
            page = tok
        else:
            kw_fields.append(tok)
    if page is None:                              # nothing url-like -> first field is the page
        # ...UNLESS that first field itself contains a space, which means
        # it's a page TITLE/description that just happens to have no real
        # URL anywhere on this line, not a bare relative path with no
        # leading slash - accepting it as "the page" would fabricate a
        # bogus URL (domain + "/" + the literal title text) that 404s.
        # Skip the whole line rather than crawl garbage.
        if " " in parts[0]:
            return None, [], {}
        page, kw_fields = parts[0], parts[1:]

    # A trailing lone field that's purely a ranking value (e.g. a separate Ranking
    # column, not a "keyword:12" suffix) applies to the single preceding keyword
    # field - but when that preceding field is ALREADY a comma-joined list of
    # several keywords, there's no single keyword to attribute one rank value to,
    # so just discard it (pop without reattaching) rather than leave it in
    # kw_fields, where it would otherwise fall through the loop below and get
    # parsed as its own bogus keyword - confirmed live: a row with keywords
    # "Jobs In Australia, Casual Aged Care Jobs Australia" plus a trailing
    # Ranking-column "0" produced a fake third keyword literally named "0".
    if len(kw_fields) >= 2 and _looks_like_rank(kw_fields[-1]):
        rank_tok = kw_fields.pop()
        if "," not in kw_fields[-1]:
            kw_fields[-1] = f"{kw_fields[-1]}:{rank_tok}"

    keywords, ranks = [], {}
    for kf in kw_fields:
        for k in kf.split(","):
            kw, rank = _split_keyword_rank(k)
            if kw and kw not in keywords:
                keywords.append(kw)
                if rank is not None:
                    ranks[kw] = rank
    return page, keywords, ranks


def _looks_like_header_row(line):
    """A pasted row that's just column LABELS ("Keywords", "Target Page",
    "URL", ...) rather than real data, e.g. a header row copy-pasted along
    with the data underneath it (the Excel-upload path already skips its own
    header row - see _lines_from_excel - but raw pasted text had no such
    check). Confirmed live: without this, a pasted "Keywords<TAB>Target
    Page" header line was silently parsed as if "Keywords" were itself a
    real (relative) target page - neither token looks like a URL, so
    _parse_target_line's "nothing url-like -> first field is the page"
    fallback made the header's own label the page - then normalized into a
    bogus https://<domain>/Keywords and reported as "missing from sitemap"
    despite never being an intended target page at all."""
    low = (line or "").strip().lower()
    if not low:
        return False
    return ("keyword" in low or "target" in low) and ("page" in low or "url" in low) \
        and "http" not in low and "/" not in low


def _parse_onpage_targets(raw_text):
    """Pasted text -> flat [{"keyword":k, "page":url, "rank":r}] rows. This is the
    phase-2 loader's native form, which (unlike the grouped form) correctly keeps
    URL-only pages that have no keyword. De-duplicated, first-seen order."""
    rows, seen = [], set()
    for line in (raw_text or "").splitlines():
        if _looks_like_header_row(line):
            continue
        page, kws, ranks = _parse_target_line(line)
        if not page:
            continue
        for k in (kws or [""]):
            key = (page, k)
            if key not in seen:
                seen.add(key)
                rows.append({"keyword": k, "page": page, "rank": ranks.get(k)})
    return rows


def _targets_to_lines(rows):
    """Flat rows -> 'URL | kw1, kw2:12' textarea lines (grouped by page), carrying
    each keyword's ranking (if any) as a 'keyword:rank' suffix."""
    grouped, order = {}, []
    for r in rows:
        p = r["page"]
        if p not in grouped:
            grouped[p] = []
            order.append(p)
        kw = r["keyword"]
        disp = f"{kw}:{r['rank']}" if kw and r.get("rank") not in (None, "") else kw
        if kw and disp not in grouped[p]:
            grouped[p].append(disp)
    return [f"{p} | {', '.join(grouped[p])}" if grouped[p] else p for p in order]


def _lines_from_excel(file_storage):
    """Read an uploaded .xlsx into 'URL | kw1, kw2:rank' lines, reusing the same
    order-agnostic parsing as pasted text (header row / either column order; an
    optional Ranking column is matched by header name, not fixed position)."""
    import openpyxl
    wb = openpyxl.load_workbook(io.BytesIO(file_storage.read()), data_only=True, read_only=True)
    raw_lines = []
    for ws in wb.worksheets:
        for row in ws.iter_rows(values_only=True):
            if not row:
                continue
            cells = [("" if c is None else str(c).strip()) for c in row]
            nonempty = [c for c in cells if c]
            if not nonempty:
                continue
            low = " ".join(nonempty).lower()
            # skip a header row (labels only, no link/path in it)
            if ("keyword" in low or "target" in low) and ("page" in low or "url" in low) \
               and not any(("http" in c or "/" in c) for c in nonempty):
                continue
            raw_lines.append("\t".join(nonempty))
    return _targets_to_lines(_parse_onpage_targets("\n".join(raw_lines)))


def _run_onpage_report(domain, targets_json, fmt, no_capture):
    """Run the on-page phase2 script as a subprocess, stream logs."""
    with onpage_lock:
        onpage_state.update({"status": "running", "log": [], "domain": to_domain(domain),
                             "output_zip": "", "output_zip_backup": "", "error_msg": "",
                             "progress": "Checking working version..."})
    onpage_stop.clear()
    activity(f"SEO On-Page report started for {to_domain(domain)} ({fmt})")

    def _log0(msg):
        with onpage_lock:
            onpage_state["log"].append(msg)
            onpage_state["progress"] = msg

    # On-page takes a Website URL: before generating, find which version actually works
    # (follow the redirect chain to the live HTTP 200 version) and build the report for
    # THAT version - e.g. an entry of example.com that redirects to https://www.example.com/
    # produces a report for www.example.com, not a dead non-www host.
    _log0("Checking which website version is running...")
    final_url, host = resolve_working_url(domain, log=_log0)
    # Pass the canonical HOST to the script (it builds https://<host>); keep the working
    # subdomain (www or not) so the report reflects the version that actually serves.
    domain = to_domain(host or domain)
    with onpage_lock:
        onpage_state["domain"] = domain
        onpage_state["progress"] = "Starting..."

    # Save into the user's configured Downloads folder (per-domain), same as every
    # other tool - not a hidden "onpage_output" folder inside the install dir.
    out_dir = _domain_folder(domain, "onpage")
    os.makedirs(out_dir, exist_ok=True)

    targets_file = None
    if targets_json:
        targets_file = os.path.join(out_dir, f"_targets_{domain}.json")
        with open(targets_file, "w", encoding="utf-8") as f:
            json.dump(targets_json, f, ensure_ascii=False)

    python_exe = os.path.join(os.path.dirname(os.path.abspath(__file__)), "python", "python.exe")
    script = os.path.join(SCRIPTS_DIR, "generate_seo_onpage_phase2.py")

    cmd = [python_exe, "-u", script, domain, "--out", out_dir, "--format", fmt]
    if targets_file:
        cmd.extend(["--targets", targets_file])
    if no_capture:
        cmd.append("--no-capture")
    # Without this, the script picks an arbitrary connected GSC account (confirmed
    # live: it silently returned a completely unrelated domain's GSC data - "no
    # match" was falling back to that account's first property instead of
    # reporting "not found"). Resolve the account that actually manages this
    # domain via the same cached mapping GSC Audit/Health Audit already use.
    gsc_account = (_gsc_mapping().get(domain.strip().lower()) or {}).get("email", "")
    if gsc_account:
        cmd.extend(["--account", gsc_account])

    def _log(msg):
        with onpage_lock:
            onpage_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            if msg.startswith("["):
                onpage_state["progress"] = msg

    _log(f"Running: {domain} (format={fmt})")
    _log(f"Output dir: {out_dir}")

    try:
        # GEMINI_API_KEY/GROQ_API_KEY/OPENROUTER_API_KEY are synced centrally (Admin
        # -> Sync API Keys, same as the PSI key) into CONFIG, not machine env vars -
        # pass them through to the subprocess so _ai_suggest()'s fallback chain
        # (Gemini -> Groq -> OpenRouter) works team-wide without per-machine setup.
        proc_env = _ai_key_env()
        proc = subprocess.Popen(
            cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, bufsize=1, cwd=SCRIPTS_DIR,
            env=proc_env
        )

        for line in proc.stdout:
            if onpage_stop.is_set():
                proc.kill()
                _log("Stopped by user.")
                with onpage_lock:
                    onpage_state["status"] = "stopped"
                return
            _log(line.rstrip())

        proc.wait()

        if proc.returncode != 0:
            _log(f"Script exited with code {proc.returncode}")
            with onpage_lock:
                onpage_state["status"] = "error"
                onpage_state["error_msg"] = f"Script failed (exit code {proc.returncode})"
            return

        # Find the output ZIP
        import glob
        zips = sorted(glob.glob(os.path.join(out_dir, f"*{domain}*.zip")),
                      key=os.path.getmtime, reverse=True)
        if not zips:
            zips = sorted(glob.glob(os.path.join(out_dir, "*.zip")),
                          key=os.path.getmtime, reverse=True)

        if zips:
            backup_path = _backup_report("onpage", domain, zips[0])
            with onpage_lock:
                onpage_state["status"] = "completed"
                onpage_state["output_zip"] = zips[0]
                onpage_state["output_zip_backup"] = backup_path or ""
                onpage_state["progress"] = "Report ready for download"
            _log(f"Report generated: {os.path.basename(zips[0])}")
        else:
            with onpage_lock:
                onpage_state["status"] = "error"
                onpage_state["error_msg"] = "No ZIP file found in output"
            _log("No output ZIP found")

    except Exception as e:
        _log(f"Error: {e}")
        with onpage_lock:
            onpage_state["status"] = "error"
            onpage_state["error_msg"] = str(e)

    finally:
        if targets_file and os.path.exists(targets_file):
            try:
                os.remove(targets_file)
            except Exception:
                pass


@app.route("/api/onpage/start", methods=["POST"])
def api_onpage_start():
    if not _require_tool("onpage"):
        return jsonify({"error": "You don't have access to the On-Page report tool."}), 403
    with onpage_lock:
        if onpage_state["status"] == "running":
            return jsonify({"error": "On-page report already running."}), 400

    data = request.get_json(silent=True) or {}
    domain = (data.get("domain") or "").strip()
    if not domain:
        return jsonify({"error": "Domain is required."}), 400

    fmt = data.get("format", "james")
    no_capture = bool(data.get("no_capture", False))

    targets = None
    targets_raw = (data.get("targets") or "").strip()
    if targets_raw:
        try:
            parsed = json.loads(targets_raw)
            targets = parsed if isinstance(parsed, list) else None
        except json.JSONDecodeError:
            targets = None
        if targets is None:
            # Parse pasted "URL | kw", "URL <tab> kw" or "kw <tab> URL" rows
            # (either column order) into the flat form the phase-2 loader reads.
            targets = _parse_onpage_targets(targets_raw)

    def _op_status():
        with onpage_lock:
            return onpage_state.get("status"), onpage_state.get("error_msg")
    t = threading.Thread(target=_instrument_report_run,
                         args=("onpage", domain, fmt, _run_onpage_report,
                              (domain, targets, fmt, no_capture), _op_status), daemon=True)
    t.start()
    return jsonify({"status": "started", "domain": domain})


@app.route("/api/onpage/status")
def api_onpage_status():
    with onpage_lock:
        return jsonify({
            "status": onpage_state["status"],
            "log": onpage_state["log"][-200:],
            "domain": onpage_state["domain"],
            "progress": onpage_state["progress"],
            "error_msg": onpage_state["error_msg"],
            "has_zip": bool(onpage_state["output_zip"]),
        })


@app.route("/api/onpage/stop", methods=["POST"])
def api_onpage_stop():
    onpage_stop.set()
    return jsonify({"status": "stopping"})


@app.route("/api/onpage/download")
def api_onpage_download():
    with onpage_lock:
        zip_path = onpage_state.get("output_zip", "")
        backup_path = onpage_state.get("output_zip_backup", "")
        domain = onpage_state.get("domain", "")
    if not zip_path or not os.path.exists(zip_path):
        # Falls back to the durable backup copy (REPORT_BACKUPS_DIR) if the user
        # deleted/moved the folder the report was originally saved into.
        zip_path = backup_path if backup_path and os.path.exists(backup_path) else ""
        if not zip_path and domain:
            candidate = _backup_report_path("onpage", domain)
            if os.path.exists(candidate):
                zip_path = candidate
    if not zip_path:
        return jsonify({"error": "No report available for download."}), 404
    resp = send_file(zip_path, as_attachment=True,
                     download_name=os.path.basename(zip_path))
    resp.headers["Cache-Control"] = "no-store"
    return resp


# --------------------------------------------------------------------------- #
# Wayback Machine Submitter - standalone tool. Pure HTTP (no Selenium session
# needed), so it's a lightweight background job like Brief Analysis rather than
# a full checker Session.
# --------------------------------------------------------------------------- #
wayback_state = {"status": "idle", "log": [], "results": [], "error_msg": "", "progress": ""}
wayback_lock = threading.Lock()
wayback_stop = threading.Event()
# Wayback runs on its own entirely separate state machine from the shared
# Rank Checker-family `state`/`pause_event` globals - "Stop" already has its
# own dedicated /api/wayback/stop route for exactly this reason, but "Pause"
# never got the same treatment (confirmed real case, 2026-10-06): clicking
# Pause called the generic /api/pause, which only touches the UNRELATED
# shared pause_event that nothing in _run_wayback_submit ever reads, so the
# submission loop kept running untouched while the UI misleadingly showed
# "paused" anyway. Set (not cleared) by default = running, matching the
# shared pause_event's own convention.
wayback_pause_event = threading.Event()
wayback_pause_event.set()


def _wayback_proxy_url(p):
    auth = f"{p['user']}:{p['pass']}@" if p.get("user") else ""
    return f"{p.get('type', 'http')}://{auth}{p['host']}:{p['port']}"


def _submit_wayback_url(url, max_tries=3, timeout=45, extra_proxy=None, logger=None):
    """Submit `url` to the Wayback Machine's Save Page Now. Capped at
    max_tries so a slow/blocked archive.org can never hang the job - returns
    None on exhausted retries.

    Goes DIRECT (no proxy) by default (2026-10-06 - previously auto-pulled
    CONFIG["proxies"] + the admin's shared pool unconditionally, which was
    confirmed broken wholesale - 407 Proxy Authentication Required on every
    proxy sampled - and silently blocked every submission even though
    archive.org's anonymous endpoint works fine with no proxy at all).

    extra_proxy: a one-off proxy from the sidebar Proxy/VPN fields for THIS
    run specifically, if the user explicitly typed one in - tried first,
    then direct for the remaining attempts so a bad one-off proxy doesn't
    fail the whole submission when going direct would have worked.

    Uses the authenticated SPN2 API (POST + Authorization: LOW key:secret) when
    an archive.org S3 API key is configured (Admin -> API Keys -
    archive.org account -> Settings -> "S3 API Keys", free) - the anonymous GET
    endpoint this falls back to without a key frequently hands back an EXISTING
    snapshot instead of making a fresh capture (confirmed live: a same-day
    resubmission returned an 11-hour-old snapshot). SPN2 is far more reliable
    about actually capturing fresh. Either way, the caller already only ever
    trusts the snapshot timestamp Wayback's own response embeds - see
    _parse_wayback_snapshot_time - never assumes success means "fresh"."""
    import re as _re
    def _log(msg):
        if logger:
            try:
                logger(msg)
            except Exception:
                pass
    access_key = CONFIG.get("archive_org_access_key", "").strip()
    secret_key = CONFIG.get("archive_org_secret_key", "").strip()
    # No longer auto-pulls CONFIG["proxies"] + _shared_proxies() by default
    # (2026-10-06, explicit request) - the admin's shared pool was confirmed
    # broken wholesale (407 Proxy Authentication Required on every proxy
    # sampled, not just one bad entry), which silently blocked every
    # submission even though archive.org's anonymous endpoint works fine
    # with a direct connection (confirmed live). Wayback now goes direct by
    # default; a proxy is only used if the caller explicitly provides one
    # (the sidebar's own Proxy/VPN fields for this specific run).
    proxies_pool = []
    # A caller-provided proxy is tried first, then direct for the remaining
    # attempts - so a bad one-off proxy doesn't fail the whole submission
    # when going direct would have worked.
    attempts = (([extra_proxy] if extra_proxy else []) + [None] * max_tries)[:max_tries]

    if access_key and secret_key:
        # Accept: application/json was missing entirely (confirmed real bug,
        # 2026-10-06, found by comparing against archive.org's own documented
        # example request) - SPN2 falls back to serving its normal HTML page
        # for a request that doesn't explicitly ask for JSON, EVEN with a
        # valid key, which looks identical (200 OK) to an actually-invalid
        # key - this alone may have been misdiagnosed as a bad key.
        auth_headers = {"User-Agent": "Mozilla/5.0 SEOToolkitPro",
                         "Accept": "application/json",
                         "Authorization": f"LOW {access_key}:{secret_key}"}
        auth_got_job = False
        for proxy in attempts:
            try:
                kwargs = {}
                if proxy:
                    pu = _wayback_proxy_url(proxy)
                    kwargs["proxies"] = {"http": pu, "https": pu}
                r = http_requests.post(
                    "https://web.archive.org/save/", data={"url": url, "capture_all": "1"},
                    headers=auth_headers, timeout=timeout, **kwargs)
                if r.status_code == 429:
                    time.sleep(5)
                    continue
                # SPN2's authenticated endpoint is ASYNC: it responds 200 with a
                # JSON job id, not a redirect/Content-Location header (that only
                # exists on the anonymous GET endpoint below). Poll the job status
                # until it resolves instead of checking a header SPN2 never sets.
                try:
                    job = r.json()
                except Exception:
                    job = {}
                job_id = job.get("job_id")
                if not job_id:
                    # Confirmed real case (2026-10-06): without an explicit
                    # Accept: application/json header (missing until this same
                    # fix), SPN2 silently served its normal public HTML page
                    # (200 OK, text/html) for ANY request it didn't like,
                    # authenticated or not - indistinguishable from a
                    # transient hiccup. With that header added, a real
                    # invalid/expired key now comes back as a proper JSON
                    # error (e.g. 401 "You need to be logged in to use Save
                    # Page Now.") - surface it directly instead of just
                    # "no job_id back".
                    err_detail = job.get("message") or job.get("error") or ""
                    _log(f"  SPN2 authenticated request got no job_id back "
                         f"(HTTP {r.status_code}"
                         + (f": {err_detail}" if err_detail else
                            f", content-type: {r.headers.get('content-type', '?')}")
                         + ") - the archive.org API key may be invalid/expired.")
                    continue
                auth_got_job = True
                status_url = f"https://web.archive.org/save/status/{job_id}"
                # ~60s max wait (was ~30s) - confirmed real case, 2026-10-07: a
                # job's own actual completion timestamp (per archive.org) landed
                # BEFORE we gave up polling it, meaning the capture had already
                # succeeded (or was about to) right around when the old 30s
                # window cut off - giving up here throws away a real result and
                # falls through to a slower/less certain fallback for no reason.
                for _ in range(30):
                    time.sleep(2)
                    try:
                        sr = http_requests.get(status_url, headers=auth_headers, timeout=timeout, **kwargs)
                        sj = sr.json()
                    except Exception:
                        continue
                    st = sj.get("status")
                    if st == "success":
                        ts = sj.get("timestamp")
                        original = sj.get("original_url", url)
                        if ts:
                            return f"https://web.archive.org/web/{ts}/{original}"
                        break
                    if st == "error":
                        # Confirmed real case (2026-10-06): a job that got a real
                        # job_id (so auth itself is fine) can still fail or never
                        # resolve within the poll window - this used to be
                        # completely silent AND skipped the anonymous fallback
                        # below (a bug: reaching this point at all means no job
                        # ever actually succeeded, since success returns
                        # immediately above - there was never a real reason to
                        # withhold the fallback once a job_id was obtained).
                        _log(f"  SPN2 job {job_id} failed: {sj.get('status_ext') or sj.get('message') or 'error'}")
                        break
                    # st == "pending" -> keep polling
                else:
                    _log(f"  SPN2 job {job_id} still pending after ~60s - giving up on this attempt.")
            except Exception:
                continue
        # No job ever reached "success" (that returns immediately above) -
        # fall back to the anonymous endpoint rather than giving up outright,
        # regardless of whether a job_id was ever obtained. Confirmed live
        # (2026-10-06) the anonymous endpoint works fine and returns a
        # genuine fresh capture, just without SPN2's "definitely fresh,
        # never an existing snapshot" guarantee.
        if not auth_got_job:
            _log("  Authenticated SPN2 never returned a job_id on any attempt - "
                 "falling back to the anonymous endpoint (check the archive.org "
                 "API key in Settings if this keeps happening).")
        else:
            _log("  Authenticated SPN2 got a job but it never succeeded - "
                 "falling back to the anonymous endpoint.")

    # Confirmed real root cause via live testing, 2026-10-08: HTTPS (port 443)
    # to web.archive.org's own IP gets intermittently refused at the TCP
    # level (WinError 10061 / ECONNREFUSED, ~3.3s consistent delay before the
    # refusal - too slow for a local firewall synthesizing it, too fast/
    # consistent for a real remote timeout) - reproduced identically from TWO
    # completely separate environments/networks, so it's not specific to any
    # one machine. Plain HTTP (port 80) to the exact SAME IP, at the exact
    # same moment HTTPS was still being refused, connected instantly and got
    # a real response (a 302 redirect to the archived snapshot, exactly the
    # success path this code already expects via allow_redirects=True) -
    # archive.org's /save/ endpoint accepts plain HTTP and redirects through
    # to the same result, so routing this ANONYMOUS, no-credentials request
    # over HTTP entirely sidesteps the intermittent HTTPS-specific refusal.
    save_url = "http://web.archive.org/save/" + url
    for i, proxy in enumerate(attempts):
        proxy_label = f"{proxy.get('host')}:{proxy.get('port')}" if proxy else "direct connection"
        try:
            kwargs = {}
            if proxy:
                pu = _wayback_proxy_url(proxy)
                kwargs["proxies"] = {"http": pu, "https": pu}
            r = http_requests.get(save_url, headers={"User-Agent": "Mozilla/5.0 SEOToolkitPro"},
                                  timeout=timeout, allow_redirects=True, **kwargs)
            # archive.org rate-limits per IP - this fallback (no API key) endpoint
            # never checked for it, unlike the authenticated SPN2 path just above,
            # so a 429 silently fell through to the "no match found" case with zero
            # indication of why, indistinguishable from a genuine parsing failure.
            # A short backoff before the NEXT (different) proxy gives archive.org's
            # limiter a moment to reset instead of hammering straight through it.
            if r.status_code == 429:
                _log(f"  Wayback attempt {i+1}/{len(attempts)} via {proxy_label}: "
                     f"rate limited (429) - backing off")
                time.sleep(4)
                continue
            if r.status_code != 200:
                _log(f"  Wayback attempt {i+1}/{len(attempts)} via {proxy_label}: "
                     f"HTTP {r.status_code}")
                continue
            # requests' allow_redirects=True already followed the save endpoint's
            # redirect all the way to the archived snapshot itself, so r.url IS the
            # answer directly - archive.org confirmed live to no longer set
            # Content-Location on this response at all (the header check below is
            # now dead for current archive.org, kept only in case that varies), and
            # the HTML-body regex fallback was scanning the ARCHIVED PAGE'S OWN
            # rewritten content (since r.text at this point is the snapshot, not a
            # "submission successful" listing page) for a self-referencing link
            # that was never actually part of that content - a 200 OK, fully
            # successful submission was being reported as "failed" 100% of the
            # time on this endpoint until this was added.
            if r.url and _re.search(r"/web/\d{10,}/https?://", r.url):
                # The submission request itself now goes out over HTTP (see
                # save_url above), so a redirect chain that never hops to
                # HTTPS would hand back an http:// result here - normalize to
                # https:// for the final link shown to the user, since
                # archive.org's actual viewing site works fine over HTTPS
                # regardless of which scheme the submission used internally.
                return _re.sub(r"^http://", "https://", r.url)

            # Content-Location is Wayback's own redirect header for exactly the page
            # just requested - authoritative, prefer it over scraping the HTML.
            loc = r.headers.get("Content-Location", "")
            if loc and _re.search(r"/web/\d{10,}/https?://", loc):
                return "https://web.archive.org" + loc

            # Fallback: the results page's "Visit page: <a href=...>" line, NOT the
            # resource listing further down (a page pulls in dozens of images/CSS/JS,
            # each with its own /web/.../ link in that list - grabbing the first match
            # anywhere in the page picked up a random embedded image instead of the
            # page itself). Require the archived URL to actually match what was
            # submitted, not just look like a Wayback link.
            for m in _re.finditer(r'/web/\d{10,}/(https?://[^\s"\'<>]+)', r.text):
                archived_target = m.group(1).rstrip("/")
                if archived_target == url.rstrip("/"):
                    return "https://web.archive.org" + m.group(0)
            _log(f"  Wayback attempt {i+1}/{len(attempts)} via {proxy_label}: "
                 f"200 OK but no archived-URL match found in the response")
        except Exception as e:
            _log(f"  Wayback attempt {i+1}/{len(attempts)} via {proxy_label}: "
                 f"{type(e).__name__}: {e}")
            # Confirmed real pattern (2026-10-06/07): a direct connection to
            # web.archive.org gets a TCP-level refusal (WinError 10061,
            # "actively refused") for a window that's varied from under a
            # minute to over 2 minutes before clearing on its own -
            # consistent with a per-IP cooldown rather than a real outage,
            # but not a fixed duration. Escalating backoff instead of a flat
            # one (explicit request, 2026-10-07): 30s before the 2nd attempt,
            # 60s before the 3rd - only actually waited when a retry is
            # genuinely needed, so a quick success never pays this cost.
            if i < len(attempts) - 1:
                time.sleep(30 if i == 0 else 60)
            continue
    return None


def _parse_wayback_snapshot_time(archived_url):
    """Extract the real capture timestamp Wayback embeds in its own URL
    (/web/YYYYMMDDHHMMSS/...) - this is the authoritative date of whatever
    snapshot was actually returned, which is NOT always "just now": if
    archive.org already has a recent-enough capture of this URL, Save Page Now
    returns that EXISTING snapshot instead of making a fresh one - confirmed
    live (a snapshot from the previous day came back for a URL submitted
    today). There's no other signal that a "successful" submission didn't
    actually create a new capture."""
    import re as _re
    m = _re.search(r"/web/(\d{14})/", archived_url or "")
    if not m:
        return None
    try:
        return datetime.strptime(m.group(1), "%Y%m%d%H%M%S")
    except Exception:
        return None


def _run_wayback_submit(urls, extra_proxy=None):
    import concurrent.futures
    with wayback_lock:
        wayback_state.update({"status": "running", "log": [], "results": [], "error_msg": "",
                              "progress": "Starting..."})
    wayback_stop.clear()
    wayback_pause_event.set()  # a prior run's Pause shouldn't carry over and freeze this new one
    activity(f"Wayback submission started for {len(urls)} URL(s)")

    def _wblog(msg):
        wayback_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
        if msg.startswith("["):
            wayback_state["progress"] = msg

    def _attempt_one(u, label, result_idx=None):
        """Submit one URL and record/update its result. result_idx: if given,
        UPDATES that existing results[] entry in place (used by the retry
        pass below) instead of appending a new one. Returns the final status."""
        with wayback_lock:
            _wblog(f"{label} Submitting {u}...")
        archived = _submit_wayback_url(u, extra_proxy=extra_proxy, logger=_wblog)
        now = datetime.now()
        snapshot_time_utc = _parse_wayback_snapshot_time(archived) if archived else None
        # Confirmed real bug, 2026-10-07: Wayback's own URL timestamp is
        # always UTC (naive, no tzinfo), but `now` above is naive LOCAL time
        # (IST here, UTC+5:30) - comparing them directly inflated every
        # freshness check by the local UTC offset, so a snapshot made at the
        # EXACT instant of submission could still read as ~5.5 hours old and
        # get wrongly reported as "existing" instead of a fresh capture.
        # Convert to local time (via an aware round-trip through UTC) before
        # comparing OR displaying, so both the freshness check and the
        # "snapshot_at" shown to the user agree with every other timestamp in
        # this log, which is already local.
        snapshot_time = None
        if snapshot_time_utc:
            snapshot_time = (snapshot_time_utc.replace(tzinfo=timezone.utc)
                             .astimezone().replace(tzinfo=None))
        # Within 5 min of the request = a genuinely fresh capture; anything
        # older means archive.org handed back an existing snapshot instead of
        # making a new one - report that honestly rather than as "submitted".
        is_fresh = bool(snapshot_time and (now - snapshot_time).total_seconds() < 300)
        if archived and is_fresh:
            status = "submitted"
        elif archived:
            status = "existing"
        else:
            status = "failed"
        result = {"url": u, "archived_url": archived or "", "status": status,
                 "snapshot_at": snapshot_time.strftime("%Y-%m-%d %H:%M:%S") if snapshot_time else "",
                 "checked_at": now.strftime("%Y-%m-%d %H:%M:%S")}
        with wayback_lock:
            if result_idx is None:
                wayback_state["results"].append(result)
            else:
                wayback_state["results"][result_idx] = result
            if status == "existing":
                _wblog(
                    f"  -> Existing snapshot reused (archive.org already had one from "
                    f"{snapshot_time.strftime('%Y-%m-%d %H:%M')}, no new capture made): {archived}")
            elif status == "submitted":
                _wblog(f"  -> Archived (new capture): {archived}")
            else:
                _wblog("  -> Failed after retries")
        return status

    # Explicit request, 2026-10-08: process multiple URLs concurrently instead
    # of one at a time. A single URL that needs its full escalating backoff
    # (60s SPN2 wait + 30s + 60s connection-refused retries) can take several
    # minutes on its own - running them strictly sequentially meant one slow
    # URL blocked the entire rest of the batch, confirmed real case: a 20-URL
    # batch with several multi-minute URLs was projected to take 40-60+
    # minutes. Concurrency keeps every one of those same reliability fixes
    # intact per URL, it just stops one slow URL from stalling the others.
    WAYBACK_WORKERS = 4
    # Stagger when each NEW URL's submission actually starts (even across
    # workers) rather than firing all of them the instant a worker is free -
    # real spacing toward SPN2's 7/min account-wide cap, which concurrency
    # would otherwise defeat if every worker hit archive.org at once.
    WAYBACK_STAGGER = 5

    def _wait_if_paused():
        """Returns False if the run should stop entirely."""
        if not wayback_pause_event.is_set():
            with wayback_lock:
                wayback_state["status"] = "paused"
            wayback_pause_event.wait()
            if wayback_stop.is_set():
                return False
            with wayback_lock:
                wayback_state["status"] = "running"
        return True

    def _run_batch(items, label_fmt):
        """items: list of (result_idx, url). Submits each to the pool,
        staggering launch starts, and waits for them all to finish."""
        with concurrent.futures.ThreadPoolExecutor(max_workers=WAYBACK_WORKERS) as ex:
            futures = []
            for n, (idx, u) in enumerate(items):
                if wayback_stop.is_set():
                    break
                if not _wait_if_paused():
                    break
                futures.append(ex.submit(_attempt_one, u, label_fmt(n, idx), idx))
                if n < len(items) - 1:
                    slept = 0.0
                    while slept < WAYBACK_STAGGER and not wayback_stop.is_set():
                        time.sleep(min(1.0, WAYBACK_STAGGER - slept))
                        slept += 1.0
            concurrent.futures.wait(futures)

    # Pre-allocate a result slot per URL, in input order, before any worker
    # starts - so the results table shows every URL immediately (as
    # "pending") and fills in as workers finish, regardless of completion
    # order, and so _attempt_one's result_idx always lands in the right row.
    with wayback_lock:
        wayback_state["results"] = [
            {"url": u, "archived_url": "", "status": "pending", "snapshot_at": "", "checked_at": ""}
            for u in urls
        ]
    _run_batch(list(enumerate(urls)), lambda n, idx: f"[{idx+1}/{len(urls)}]")

    if wayback_stop.is_set():
        with wayback_lock:
            _wblog("Stopped by user.")
            wayback_state["status"] = "stopped"
        return

    # Retry pass: direct connections to web.archive.org have been confirmed
    # (2026-10-06/07) to hit a WinError 10061 "actively refused" window
    # lasting anywhere from ~30s to several minutes, then clear on their own
    # - a real run lost 5/11 URLs purely to landing inside that window, with
    # OTHER URLs submitted minutes later in the SAME run succeeding fine. By
    # the time the whole batch finishes, several minutes have usually already
    # passed - giving failed URLs one more attempt here recovers exactly the
    # ones that failed only because of bad timing, not a real/permanent issue.
    failed = [(i, r["url"]) for i, r in enumerate(wayback_state["results"]) if r["status"] == "failed"]
    if failed and not wayback_stop.is_set():
        with wayback_lock:
            _wblog(f"Retrying {len(failed)} failed URL(s) now that some time has passed...")
        _run_batch(failed, lambda n, idx: f"[retry {n+1}/{len(failed)}]")

    if wayback_stop.is_set():
        with wayback_lock:
            _wblog("Stopped by user.")
            wayback_state["status"] = "stopped"
        return

    with wayback_lock:
        results = wayback_state["results"]
        fresh = sum(1 for r in results if r["status"] == "submitted")
        existing = sum(1 for r in results if r["status"] == "existing")
        failed = sum(1 for r in results if r["status"] == "failed")
        # "existing" (archive.org already had a recent-enough snapshot, so no
        # new capture was made) was being lumped in with real failures here -
        # confirmed real case, 2026-10-06: a run where 5/6 URLs succeeded via
        # existing-snapshot reuse and only 1 genuinely failed still reported
        # "0 ok, 6 error(s)", making a mostly-successful run look like a
        # total failure.
        _wblog(f"Completed -- {fresh} fresh capture(s), {existing} existing snapshot(s) reused, "
               f"{failed} failed.")
        wayback_state["status"] = "completed"


@app.route("/api/wayback/start", methods=["POST"])
def api_wayback_start():
    if not _require_tool("wayback"):
        return jsonify({"error": "You don't have access to the Wayback Submitter tool."}), 403
    with wayback_lock:
        if wayback_state["status"] == "running":
            return jsonify({"error": "Wayback submission already running."}), 400
    data = request.get_json(silent=True) or {}
    raw = (data.get("urls") or "").strip()
    seen = set()
    urls = []
    for u in raw.splitlines():
        u = u.strip()
        if not u:
            continue
        key = u.rstrip("/").lower()
        if key not in seen:
            seen.add(key)
            urls.append(u)
    if not urls:
        return jsonify({"error": "At least one URL required."}), 400
    if len(urls) > 20:
        return jsonify({"error": "Max 20 URLs per batch - archive.org blocks bulk submissions. "
                                  "Split into smaller batches."}), 400
    # The frontend already sends the sidebar Proxy/VPN fields for every tool
    # (proxyPayload(), included in doStart()'s shared `p` object) - this
    # route just never read them before, so a proxy typed in for this run
    # specifically was silently ignored.
    proxy_pool = _proxies_from_request(data)
    extra_proxy = proxy_pool[0] if proxy_pool else None
    t = threading.Thread(target=_run_wayback_submit, args=(urls,), kwargs={"extra_proxy": extra_proxy}, daemon=True)
    t.start()
    return jsonify({"status": "started", "count": len(urls)})


@app.route("/api/wayback/status")
def api_wayback_status():
    with wayback_lock:
        return jsonify({
            "status": wayback_state["status"],
            "log": wayback_state["log"][-200:],
            "results": wayback_state["results"],
            "error_msg": wayback_state["error_msg"],
            "progress": wayback_state["progress"],
        })


@app.route("/api/wayback/stop", methods=["POST"])
def api_wayback_stop():
    wayback_stop.set()
    wayback_pause_event.set()  # unblock a paused run's wait() so it can see the stop
    return jsonify({"status": "stopping"})


@app.route("/api/wayback/pause", methods=["POST"])
def api_wayback_pause():
    wayback_pause_event.clear()
    with wayback_lock:
        if wayback_state["status"] == "running":
            wayback_state["status"] = "paused"
    return jsonify({"status": "paused"})


@app.route("/api/wayback/resume", methods=["POST"])
def api_wayback_resume():
    with wayback_lock:
        if wayback_state["status"] == "paused":
            wayback_state["status"] = "running"
    wayback_pause_event.set()
    return jsonify({"status": "running"})


@app.route("/api/wayback/export")
def api_wayback_export():
    with wayback_lock:
        results = list(wayback_state["results"])
    out = io.StringIO()
    w = csv.DictWriter(out, fieldnames=["url", "archived_url", "status", "snapshot_at", "checked_at"])
    w.writeheader(); w.writerows(results)
    ts = datetime.now().strftime("%Y%m%d_%H%M%S")
    name = f"wayback_submissions_{ts}.csv"
    # Same convention as the batch tools' CSV export - also save a copy into
    # the user's configured Downloads folder, not just stream a browser
    # download, so it's there automatically once a run completes. No single
    # domain to scope a subfolder to here (one Wayback run can cover many
    # unrelated URLs), so this goes straight into DOWNLOADS_DIR itself.
    csv_data = "﻿" + out.getvalue()
    try:
        os.makedirs(DOWNLOADS_DIR, exist_ok=True)
        with open(os.path.join(DOWNLOADS_DIR, name), "w", encoding="utf-8", newline="") as f:
            f.write(csv_data)
    except Exception:
        pass
    return Response(csv_data, mimetype="text/csv",
                    headers={"Content-Disposition": f"attachment; filename={name}"})


# --------------------------------------------------------------------------- #
# SEranking Audit - turns an uploaded SEranking Site Audit .xlsx export into a
# suggestion-filled final workbook (subprocess, same pattern as On-Page).
# --------------------------------------------------------------------------- #
sr_state = {"status": "idle", "log": [], "output_file": "", "output_file_backup": "", "error_msg": "", "progress": ""}
sr_lock = threading.Lock()
sr_stop = threading.Event()


def _run_seranking_audit(in_path, pdf_path, brand, zip_path=None):
    with sr_lock:
        sr_state.update({"status": "running", "log": [], "output_file": "",
                         "output_file_backup": "", "error_msg": "", "progress": "Starting..."})
    sr_stop.clear()
    src_name = os.path.basename(in_path or zip_path or pdf_path)
    activity(f"SEranking audit started ({src_name})")

    def _log(msg):
        with sr_lock:
            sr_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            if msg.startswith("["):
                sr_state["progress"] = msg

    slug = os.path.splitext(src_name)[0]
    # Saved straight into the user's configured Downloads folder (same as
    # On-Page/Health/GSC Audit already do via _domain_folder) instead of an
    # internal uploads folder the user would never see without clicking
    # Download - previously this report only reached DOWNLOADS_DIR if/when
    # the user manually clicked download in the browser.
    out_dir = _domain_folder(slug, "seranking")
    out_path = os.path.join(out_dir, f"Final Audit - {slug}.xlsx")

    python_exe = os.path.join(os.path.dirname(os.path.abspath(__file__)), "python", "python.exe")
    script = os.path.join(SCRIPTS_DIR, "generate_seranking_audit.py")
    cmd = [python_exe, "-u", script, "--out", out_path, "--brand", brand]
    if in_path:
        cmd += ["--in", in_path]
    if pdf_path:
        cmd += ["--pdf", pdf_path]
    if zip_path:
        cmd += ["--zip", zip_path]

    # Nothing appeared in this tool's log while the status still said
    # "Starting..." - the first _log() call was inside the stdout-read loop
    # below, so there was zero visibility into what was even running until
    # the script's own first print (which can take a while if the uploaded
    # zip/PDF needs slow one-time setup first, e.g. installing pdfminer/xlrd).
    _log(f"Starting: {src_name}")
    try:
        proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                text=True, bufsize=1, cwd=SCRIPTS_DIR,
                                env={**os.environ, "PYTHONDONTWRITEBYTECODE": "1", "PYTHONIOENCODING": "utf-8"})
        for line in proc.stdout:
            if sr_stop.is_set():
                proc.kill()
                _log("Stopped by user.")
                with sr_lock:
                    sr_state["status"] = "stopped"
                return
            _log(line.rstrip())
        proc.wait()
        if proc.returncode != 0 or not os.path.exists(out_path):
            with sr_lock:
                sr_state["status"] = "error"
                sr_state["error_msg"] = f"Script failed (exit code {proc.returncode})"
            _log(f"Script exited with code {proc.returncode}")
            return
        backup_path = _backup_report("seranking", slug, out_path)
        with sr_lock:
            sr_state["status"] = "completed"
            sr_state["output_file"] = out_path
            sr_state["output_file_backup"] = backup_path or ""
        _log("Done.")
    except Exception as e:
        _log(f"Error: {e}")
        with sr_lock:
            sr_state["status"] = "error"
            sr_state["error_msg"] = str(e)
    finally:
        for _p in (in_path, pdf_path, zip_path):
            if _p:
                try:
                    os.remove(_p)
                except Exception:
                    pass


@app.route("/api/seranking/start", methods=["POST"])
def api_seranking_start():
    if not _require_tool("seranking"):
        return jsonify({"error": "You don't have access to the SEranking Audit tool."}), 403
    with sr_lock:
        if sr_state["status"] == "running":
            return jsonify({"error": "SEranking audit already running."}), 400
    xf = request.files.get("file")
    pf = request.files.get("pdf")
    zf = request.files.get("zip")
    if (not xf or not xf.filename) and (not pf or not pf.filename) and (not zf or not zf.filename):
        return jsonify({"error": "Upload a SEranking .xlsx export, a PDF audit export, "
                                  "and/or a zip of per-issue .xls exports."}), 400
    if xf and xf.filename and not xf.filename.lower().endswith((".xlsx", ".xls")):
        return jsonify({"error": "The Excel file must be .xlsx/.xls."}), 400
    if pf and pf.filename and not pf.filename.lower().endswith(".pdf"):
        return jsonify({"error": "The PDF file must be .pdf."}), 400
    if zf and zf.filename and not zf.filename.lower().endswith(".zip"):
        return jsonify({"error": "The zip file must be .zip."}), 400
    brand = (request.form.get("brand") or "").strip()
    os.makedirs(UPLOADS_DIR, exist_ok=True)
    ts = int(time.time())
    in_path = None
    pdf_path = None
    zip_path = None
    if xf and xf.filename:
        in_path = os.path.join(UPLOADS_DIR, f"seranking_{ts}_{os.path.basename(xf.filename)}")
        xf.save(in_path)
    if pf and pf.filename:
        pdf_path = os.path.join(UPLOADS_DIR, f"seranking_{ts}_{os.path.basename(pf.filename)}")
        pf.save(pdf_path)
    if zf and zf.filename:
        zip_path = os.path.join(UPLOADS_DIR, f"seranking_{ts}_{os.path.basename(zf.filename)}")
        zf.save(zip_path)
    def _sr_status():
        with sr_lock:
            return sr_state.get("status"), sr_state.get("error_msg")
    t = threading.Thread(target=_instrument_report_run,
                         args=("seranking", brand, "", _run_seranking_audit,
                              (in_path, pdf_path, brand, zip_path), _sr_status), daemon=True)
    t.start()
    return jsonify({"status": "started"})


@app.route("/api/seranking/status")
def api_seranking_status():
    with sr_lock:
        return jsonify({
            "status": sr_state["status"],
            "log": sr_state["log"][-200:],
            "error_msg": sr_state["error_msg"],
            "has_file": bool(sr_state["output_file"]),
            "progress": sr_state["progress"],
        })


@app.route("/api/seranking/stop", methods=["POST"])
def api_seranking_stop():
    sr_stop.set()
    return jsonify({"status": "stopping"})


@app.route("/api/seranking/download")
def api_seranking_download():
    with sr_lock:
        out_path = sr_state.get("output_file", "")
        backup_path = sr_state.get("output_file_backup", "")
    if not out_path or not os.path.exists(out_path):
        out_path = backup_path if backup_path and os.path.exists(backup_path) else ""
    if not out_path:
        return jsonify({"error": "No report available for download."}), 404
    resp = send_file(out_path, as_attachment=True, download_name=os.path.basename(out_path))
    resp.headers["Cache-Control"] = "no-store"
    return resp


# --------------------------------------------------------------------------- #
# GEO / AI Optimization - runs generate_geo_report.py (subprocess, same pattern
# as SEranking above). Access is controlled the same way as every other tool -
# purely via each user's Allowed Tools list in the admin panel, no separate
# server-side role gate.
# --------------------------------------------------------------------------- #


geo_state = {"status": "idle", "log": [], "domain": "", "output_file": "", "error_msg": "", "progress": ""}
geo_lock = threading.Lock()
geo_stop = threading.Event()


def _geo_safe_domain(domain):
    """Mirrors generate_seo_onpage_phase2.safe_domain() exactly (strip scheme,
    lowercase, strip a leading www., strip path) - generate_geo_report.py
    normalizes the domain this same way before naming its output zip, so this
    MUST match or the completion check below looks for a filename that was
    never created (confirmed live: entering "https://kidscover.be/" produced
    a working "GEO Report - kidscover.be.zip", but the check looked for the
    literal "GEO Report - https://kidscover.be/.zip" and reported the run as
    failed even though it succeeded - exit code 0, but marked "Script Failed
    (Exit Code 0)" anyway)."""
    d = (domain or "").strip().lower()
    import re as _re
    d = _re.sub(r"^https?://", "", d).rstrip("/")
    d = _re.sub(r"^www\.", "", d)
    return d.split("/")[0]


def _run_geo_report(domain, targets_path, check_visibility, keywords, pages, faqs_per_page=5):
    with geo_lock:
        geo_state.update({"status": "running", "log": [], "domain": domain,
                          "output_file": "", "error_msg": "", "progress": "Starting..."})
    geo_stop.clear()
    activity(f"GEO report started ({domain})")

    def _log(msg):
        with geo_lock:
            geo_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            if msg.startswith("["):
                geo_state["progress"] = msg

    # Saved straight into the user's configured Downloads folder (same as
    # On-Page/Health/GSC Audit already do via _domain_folder) instead of an
    # internal uploads folder the user would never see without clicking
    # Download.
    out_dir = _domain_folder(domain, "geo")

    python_exe = os.path.join(os.path.dirname(os.path.abspath(__file__)), "python", "python.exe")
    script = os.path.join(SCRIPTS_DIR, "generate_geo_report.py")
    cmd = [python_exe, "-u", script, domain, "--out", out_dir, "--faqs-per-page", str(faqs_per_page)]
    if targets_path:
        cmd += ["--targets", targets_path]
    elif pages:
        cmd += ["--pages", pages]
    if not check_visibility:
        cmd += ["--no-visibility-check"]
    if keywords:
        cmd += ["--keywords", keywords]

    try:
        proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                text=True, bufsize=1, cwd=SCRIPTS_DIR,
                                env=_ai_key_env())
        for line in proc.stdout:
            if geo_stop.is_set():
                proc.kill()
                _log("Stopped by user.")
                with geo_lock:
                    geo_state["status"] = "stopped"
                return
            _log(line.rstrip())
        proc.wait()
        out_path = os.path.join(out_dir, f"GEO Report - {_geo_safe_domain(domain)}.zip")
        if proc.returncode != 0 or not os.path.exists(out_path):
            with geo_lock:
                geo_state["status"] = "error"
                geo_state["error_msg"] = f"Script failed (exit code {proc.returncode})"
            _log(f"Script exited with code {proc.returncode}")
            return
        with geo_lock:
            geo_state["status"] = "completed"
            geo_state["output_file"] = out_path
        _log("Done.")
    except Exception as e:
        _log(f"Error: {e}")
        with geo_lock:
            geo_state["status"] = "error"
            geo_state["error_msg"] = str(e)
    finally:
        if targets_path:
            try:
                os.remove(targets_path)
            except Exception:
                pass


@app.route("/api/geo/start", methods=["POST"])
def api_geo_start():
    if not _require_tool("geo"):
        return jsonify({"error": "You don't have access to the GEO / AI Optimization tool."}), 403
    with geo_lock:
        if geo_state["status"] == "running":
            return jsonify({"error": "GEO report already running."}), 400
    domain = (request.form.get("domain") or "").strip()
    if not domain:
        return jsonify({"error": "Domain is required."}), 400
    check_visibility = request.form.get("check_visibility", "1") != "0"
    keywords = (request.form.get("keywords") or "").strip() or None
    pages = (request.form.get("pages") or "").strip() or None
    try:
        faqs_per_page = int(request.form.get("faqs_per_page", "5"))
    except ValueError:
        faqs_per_page = 5
    faqs_per_page = max(1, min(20, faqs_per_page))
    tf = request.files.get("targets")
    # GEO's work is done per-page, not just per-domain (team builds FAQs/schema/
    # etc for actual pages) - require at least one page URL or a targets file,
    # never silently auto-discover pages the team never specified. Checked here
    # too, not just client-side, since a hidden/disabled button doesn't stop a
    # direct API call.
    if not pages and not (tf and tf.filename):
        return jsonify({"error": "At least one target page is required - enter the homepage URL "
                                  "(or more pages) below, or upload a targets file."}), 400
    targets_path = None
    if tf and tf.filename:
        os.makedirs(UPLOADS_DIR, exist_ok=True)
        targets_path = os.path.join(UPLOADS_DIR, f"geo_{int(time.time())}_{os.path.basename(tf.filename)}")
        tf.save(targets_path)
    def _geo_status():
        with geo_lock:
            return geo_state.get("status"), geo_state.get("error_msg")
    t = threading.Thread(target=_instrument_report_run,
                         args=("geo", domain, "", _run_geo_report,
                              (domain, targets_path, check_visibility, keywords, pages, faqs_per_page),
                              _geo_status), daemon=True)
    t.start()
    return jsonify({"status": "started"})


@app.route("/api/geo/status")
def api_geo_status():
    with geo_lock:
        return jsonify({
            "status": geo_state["status"],
            "log": geo_state["log"][-200:],
            "error_msg": geo_state["error_msg"],
            "has_file": bool(geo_state["output_file"]),
            "progress": geo_state["progress"],
        })


@app.route("/api/geo/stop", methods=["POST"])
def api_geo_stop():
    geo_stop.set()
    return jsonify({"status": "stopping"})


@app.route("/api/geo/download")
def api_geo_download():
    with geo_lock:
        out_path = geo_state.get("output_file", "")
    if not out_path or not os.path.exists(out_path):
        return jsonify({"error": "No report available for download."}), 404
    resp = send_file(out_path, as_attachment=True, download_name=os.path.basename(out_path))
    resp.headers["Cache-Control"] = "no-store"
    return resp


# --------------------------------------------------------------------------- #
# Performance Report - standalone monthly deck built from real GSC + GA4 data.
# Deliberately its own tool, not folded into GSC Audit or any other report.
# --------------------------------------------------------------------------- #
perf_state = {"status": "idle", "log": [], "domain": "", "output_file": "", "error_msg": "", "progress": ""}
perf_lock = threading.Lock()
perf_stop = threading.Event()


def _run_performance_report(domain, gsc_account, ga4_account, ga4_property, days):
    with perf_lock:
        perf_state.update({"status": "running", "log": [], "domain": domain,
                           "output_file": "", "error_msg": "", "progress": "Starting..."})
    perf_stop.clear()
    activity(f"Performance Report started ({domain})")

    def _log(msg):
        with perf_lock:
            perf_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            if msg.startswith("["):
                perf_state["progress"] = msg

    out_dir = _domain_folder(domain, "performance")
    out_path = os.path.join(out_dir, f"Performance Report - {_geo_safe_domain(domain)}.pptx")

    python_exe = os.path.join(os.path.dirname(os.path.abspath(__file__)), "python", "python.exe")
    script = os.path.join(SCRIPTS_DIR, "generate_performance_report.py")
    cmd = [python_exe, "-u", script, domain, "--out", out_path, "--days", str(days)]
    if gsc_account:
        cmd += ["--gsc-account", gsc_account]
        # A "session" (logged-in browser profile - see gsc_audit.py) is a
        # SEPARATE thing from the OAuth token used for the API calls above -
        # only needed for real dashboard screenshots. Skipped gracefully
        # (native charts only) if this account has never had one created
        # (GSC Audit tab's "Connect via Session" flow, used for its own
        # screenshot capture).
        session = gsc_audit.find_session_for_email(gsc_account)
        if session:
            cmd += ["--session-id", session["id"]]
        else:
            _log(f"No browser session for {gsc_account} - report will use native charts "
                f"instead of real dashboard screenshots (create one in GSC Audit for screenshots).")
    if ga4_property:
        cmd += ["--ga4-property", ga4_property]
        # GA4 can be a genuinely different Google account than GSC (client
        # granted Search Console and Analytics access separately) - pass its
        # own account/session so GA4 API calls and screenshot capture use
        # the account that actually owns the GA4 property, not GSC's.
        if ga4_account and ga4_account != gsc_account:
            cmd += ["--ga4-account", ga4_account]
            ga4_session = gsc_audit.find_session_for_email(ga4_account)
            if ga4_session:
                cmd += ["--ga4-session-id", ga4_session["id"]]
            else:
                _log(f"No browser session for {ga4_account} - GA4 screenshots will be skipped "
                    f"(native charts only) unless one is created in GSC Audit.")

    try:
        proc = subprocess.Popen(cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
                                text=True, bufsize=1, cwd=SCRIPTS_DIR,
                                env={**os.environ, "PYTHONDONTWRITEBYTECODE": "1", "PYTHONIOENCODING": "utf-8"})
        for line in proc.stdout:
            if perf_stop.is_set():
                proc.kill()
                _log("Stopped by user.")
                with perf_lock:
                    perf_state["status"] = "stopped"
                return
            _log(line.rstrip())
        proc.wait()
        if proc.returncode != 0 or not os.path.exists(out_path):
            with perf_lock:
                perf_state["status"] = "error"
                perf_state["error_msg"] = f"Script failed (exit code {proc.returncode})"
            _log(f"Script exited with code {proc.returncode}")
            return
        with perf_lock:
            perf_state["status"] = "completed"
            perf_state["output_file"] = out_path
        _log("Done.")
    except Exception as e:
        _log(f"Error: {e}")
        with perf_lock:
            perf_state["status"] = "error"
            perf_state["error_msg"] = str(e)


@app.route("/api/performance/ga4-properties")
def api_performance_ga4_properties():
    email = (request.args.get("account") or "").strip()
    if not email:
        return jsonify({"error": "account is required"}), 400
    try:
        token = gsc_audit.get_access_token(email)
        props = gsc_audit.list_ga4_properties(token)
        return jsonify({"properties": props})
    except Exception as e:
        # This account was connected before analytics.readonly was added to
        # SCOPES - its stored refresh_token only carries whatever scopes it
        # was originally granted, so a GA4 call 403s with "insufficient
        # authentication scopes" until it's reconnected. Flagged separately
        # so the frontend can offer a one-click Reconnect instead of just
        # showing a raw error string.
        needs_reauth = "insufficient authentication scopes" in str(e).lower()
        return jsonify({"error": str(e), "needs_reauth": needs_reauth}), 400


@app.route("/api/performance/start", methods=["POST"])
def api_performance_start():
    if not _require_tool("performance"):
        return jsonify({"error": "You don't have access to the Performance Report tool."}), 403
    with perf_lock:
        if perf_state["status"] == "running":
            return jsonify({"error": "Performance Report already running."}), 400
    data = request.get_json(silent=True) or {}
    domain = (data.get("domain") or "").strip()
    if not domain:
        return jsonify({"error": "Domain is required."}), 400
    gsc_account = (data.get("gsc_account") or "").strip() or None
    # GA4 Account defaults to the GSC account when not given separately - GSC
    # and GA4 are usually the same account, but a client may have granted
    # them to different Google accounts, so the frontend now lets this be
    # picked independently.
    ga4_account = (data.get("ga4_account") or "").strip() or gsc_account
    ga4_property = (data.get("ga4_property") or "").strip() or None
    if not gsc_account and not ga4_property:
        return jsonify({"error": "Connect a GSC account and/or pick a GA4 property first."}), 400
    try:
        days = max(7, min(90, int(data.get("days", 28))))
    except (TypeError, ValueError):
        days = 28
    def _perf_status():
        with perf_lock:
            return perf_state.get("status"), perf_state.get("error_msg")
    t = threading.Thread(target=_instrument_report_run,
                         args=("performance", domain, "", _run_performance_report,
                              (domain, gsc_account, ga4_account, ga4_property, days), _perf_status), daemon=True)
    t.start()
    return jsonify({"status": "started"})


@app.route("/api/performance/status")
def api_performance_status():
    with perf_lock:
        return jsonify({
            "status": perf_state["status"],
            "log": perf_state["log"][-200:],
            "error_msg": perf_state["error_msg"],
            "has_file": bool(perf_state["output_file"]),
            "progress": perf_state["progress"],
        })


@app.route("/api/performance/stop", methods=["POST"])
def api_performance_stop():
    perf_stop.set()
    return jsonify({"status": "stopping"})


@app.route("/api/performance/download")
def api_performance_download():
    with perf_lock:
        out_path = perf_state.get("output_file", "")
    if not out_path or not os.path.exists(out_path):
        return jsonify({"error": "No report available for download."}), 404
    resp = send_file(out_path, as_attachment=True, download_name=os.path.basename(out_path))
    resp.headers["Cache-Control"] = "no-store"
    return resp


# --------------------------------------------------------------------------- #
# Keyword Search Volume - real Google Ads / Keyword Planner data via REST
# (google_ads_keywords.py). Access is controlled the same way as every other
# tool - purely via each user's Allowed Tools list in the admin panel, no
# separate server-side role gate. Google Ads calls are fast (a few seconds),
# so unlike GEO/On-Page this runs synchronously in the request instead of a
# background job + polling.
#
# Capped (50/request, 500/day/user) since this shares one Google Ads
# developer token + manager account across every installed copy of the app -
# a single heavy user could otherwise burn through Google's dynamic rate
# limiting and degrade/lock the account for everyone else.
# --------------------------------------------------------------------------- #
MAX_KEYWORDS_PER_SEARCH = 50
KEYWORDVOLUME_DAILY_LIMIT = 500
KEYWORDVOLUME_USAGE_FILE = os.path.join(DATA_DIR, "keywordvolume_usage.json")
_kwvol_usage_lock = threading.Lock()


def _keywordvolume_check_and_reserve(user, n):
    """Enforces the per-user daily cap. Tracked locally (not server-side,
    unlike Submit for Indexing's VPS-backed quota) since there's no shared
    backend for this tool - just a small JSON file keyed by user email +
    today's date, reset automatically once the date rolls over. Returns
    (ok, used, remaining) - only actually increments the counter when ok is
    True, so a rejected request never costs quota."""
    today = datetime.now().strftime("%Y-%m-%d")
    with _kwvol_usage_lock:
        try:
            with open(KEYWORDVOLUME_USAGE_FILE, "r", encoding="utf-8") as f:
                usage = json.load(f)
        except Exception:
            usage = {}
        entry = usage.get(user) or {}
        if entry.get("date") != today:
            entry = {"date": today, "count": 0}
        used = entry.get("count", 0)
        if used + n > KEYWORDVOLUME_DAILY_LIMIT:
            return False, used, max(0, KEYWORDVOLUME_DAILY_LIMIT - used)
        entry["count"] = used + n
        usage[user] = entry
        try:
            with open(KEYWORDVOLUME_USAGE_FILE, "w", encoding="utf-8") as f:
                json.dump(usage, f)
        except Exception:
            pass
        return True, entry["count"], KEYWORDVOLUME_DAILY_LIMIT - entry["count"]


def _keywordvolume_refund(user, n):
    """Gives back reserved quota when the actual API call fails after
    reservation (bad config, network error, etc.) - a failed lookup
    shouldn't cost the user part of their daily allowance."""
    today = datetime.now().strftime("%Y-%m-%d")
    with _kwvol_usage_lock:
        try:
            with open(KEYWORDVOLUME_USAGE_FILE, "r", encoding="utf-8") as f:
                usage = json.load(f)
        except Exception:
            return
        entry = usage.get(user) or {}
        if entry.get("date") != today:
            return
        entry["count"] = max(0, entry.get("count", 0) - n)
        usage[user] = entry
        try:
            with open(KEYWORDVOLUME_USAGE_FILE, "w", encoding="utf-8") as f:
                json.dump(usage, f)
        except Exception:
            pass


@app.route("/api/keywordvolume/languages")
def api_keywordvolume_languages():
    return jsonify({"languages": list(google_ads_keywords.LANGUAGE_CONSTANTS.keys())})


@app.route("/api/keywordvolume/suggest_geo")
def api_keywordvolume_suggest_geo():
    query = (request.args.get("q") or "").strip()
    if not query:
        return jsonify({"error": "Enter a location to search for."}), 400
    try:
        config = google_ads_keywords.build_config(CONFIG.get)
        suggestions = google_ads_keywords.suggest_geo_target(query, config)
        return jsonify({"suggestions": suggestions})
    except google_ads_keywords.GoogleAdsConfigError as e:
        return jsonify({"error": str(e)}), 400
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/keywordvolume/search", methods=["POST"])
def api_keywordvolume_search():
    # 'keywordvolume' isn't in the Admin Panel's ALL_TOOLS yet (its tab is
    # still hard-hidden in the main app pending Google Ads Developer Token
    # access) - not a per-user-manageable permission yet, so no _require_tool
    # gate here. Add one when the tab is un-hidden and the admin panel's
    # ALL_TOOLS is updated to include it (see that file's comment).
    data = request.get_json(silent=True) or {}
    keywords = [k.strip() for k in (data.get("keywords") or []) if k and k.strip()]
    keywords = list(dict.fromkeys(keywords))  # dedupe, preserve order
    if not keywords:
        return jsonify({"error": "Enter at least one keyword."}), 400
    if len(keywords) > MAX_KEYWORDS_PER_SEARCH:
        return jsonify({"error": f"Maximum {MAX_KEYWORDS_PER_SEARCH} keywords at a time "
                                  f"({len(keywords)} given)."}), 400
    # Accept the richer {resource_name, name} shape (needed to tag each
    # result with a real location name); fall back to the older
    # geo_target_resource_names-only shape (bare resource names, no display
    # name available) for back-compat with any not-yet-updated client.
    locations = data.get("locations") or []
    if not locations:
        locations = [{"resource_name": r, "name": r}
                     for r in (data.get("geo_target_resource_names") or [])]
    if not locations:
        return jsonify({"error": "Choose at least one location."}), 400
    language_name = data.get("language") or "English"
    language_resource = google_ads_keywords.LANGUAGE_CONSTANTS.get(
        language_name, google_ads_keywords.LANGUAGE_CONSTANTS["English"])
    auth_result = auth.check_saved_auth()
    user = (auth_result.get("email") or "").strip().lower()
    if not user:
        return jsonify({"error": "Not logged in - log in to the app first."}), 400
    # One real API call per keyword-chunk PER location now (see
    # get_keyword_historical_metrics' docstring) - the daily quota has to
    # reflect that real cost, not just the keyword count.
    ok, used, remaining = _keywordvolume_check_and_reserve(user, len(keywords) * len(locations))
    if not ok:
        return jsonify({"error": f"Daily limit reached ({KEYWORDVOLUME_DAILY_LIMIT} keywords/day) - "
                                  f"{remaining} left today. Resets at midnight. ({len(locations)} "
                                  f"location(s) selected multiplies the cost per keyword.)"}), 429
    try:
        config = google_ads_keywords.build_config(CONFIG.get)
        results = google_ads_keywords.get_keyword_historical_metrics(
            keywords, locations, language_resource, config)
        loc_names = ", ".join(loc.get("name") or loc.get("resource_name", "") for loc in locations)
        activity(f"Keyword search volume checked ({len(keywords)} keyword(s) in "
                 f"{loc_names}, {remaining} left today)")
        return jsonify({"results": results, "daily_remaining": remaining})
    except google_ads_keywords.GoogleAdsConfigError as e:
        _keywordvolume_refund(user, len(keywords) * len(locations))
        return jsonify({"error": str(e)}), 400
    except Exception as e:
        _keywordvolume_refund(user, len(keywords) * len(locations))
        return jsonify({"error": str(e)}), 500


# --------------------------------------------------------------------------- #
# Reddit Research - search posts/comments via Arctic Shift (free, no API key)
# --------------------------------------------------------------------------- #
@app.route("/api/reddit/suggest_subreddit")
def api_reddit_suggest_subreddit():
    if not _require_tool("reddit"):
        return jsonify({"error": "You don't have access to the Reddit Research tool."}), 403
    q = (request.args.get("q") or "").strip()
    if not q:
        return jsonify({"error": "Enter a subreddit name to search for."}), 400
    try:
        return jsonify({"suggestions": reddit_research.suggest_subreddit(q)})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/reddit/search", methods=["POST"])
def api_reddit_search():
    if not _require_tool("reddit"):
        return jsonify({"error": "You don't have access to the Reddit Research tool."}), 403
    data = request.get_json(silent=True) or {}
    keyword = (data.get("keyword") or "").strip()
    subreddit = (data.get("subreddit") or "").strip()
    if not subreddit:
        return jsonify({"error": "Enter a subreddit - this free Reddit API can't search site-wide."}), 400
    time_filter = (data.get("time_filter") or "all").strip()
    try:
        limit = min(max(int(data.get("limit") or 25), 1), 100)
    except (TypeError, ValueError):
        limit = 25
    try:
        comments_per_post = min(max(int(data.get("comments_per_post") or 0), 0), 20)
    except (TypeError, ValueError):
        comments_per_post = 0
    try:
        results = reddit_research.scrape_topic(
            keyword=keyword or None, subreddit=subreddit or None,
            time_filter=time_filter, limit=limit, comments_per_post=comments_per_post)
        activity(f"Reddit Research searched ({keyword or subreddit!r}, {len(results)} post(s))")
        return jsonify({"results": results})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/reddit/faq-report", methods=["POST"])
def api_reddit_faq_report():
    # Builds the FAQ DOCX straight from results the browser already has (the
    # last search's response) instead of re-searching server-side - keeps the
    # report in sync with exactly what's on screen, and avoids a second round
    # of Arctic Shift calls/rate limiting for something already fetched once.
    if not _require_tool("reddit"):
        return jsonify({"error": "You don't have access to the Reddit Research tool."}), 403
    data = request.get_json(silent=True) or {}
    results = data.get("results") or []
    subreddit = (data.get("subreddit") or "").strip()
    keyword = (data.get("keyword") or "").strip()
    if not results:
        return jsonify({"error": "No search results to build a report from - run a search first."}), 400
    if not subreddit:
        return jsonify({"error": "Missing subreddit."}), 400
    try:
        out_dir = _domain_folder(subreddit, "reddit_faq")
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        fname = f"reddit_faq_r-{subreddit}_{ts}.docx"
        out_path = os.path.join(out_dir, fname)
        api_keys = {
            "claude": CONFIG.get("anthropic_api_key", "").strip(),
            "gemini": CONFIG.get("gemini_api_key", "").strip(),
            "groq": CONFIG.get("groq_api_key", "").strip(),
            "openrouter": CONFIG.get("openrouter_api_key", "").strip(),
            "openai": CONFIG.get("openai_api_key", "").strip(),
        }
        reddit_faq.build_faq_docx(results, out_path, subreddit=subreddit, keyword=keyword or None,
                                   api_keys=api_keys)
        activity(f"Reddit FAQ report built for r/{subreddit}")
        return send_file(out_path, as_attachment=True, download_name=fname)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


# --------------------------------------------------------------------------- #
# Health Audit - runs checks + optional Selenium screenshots, builds report
# --------------------------------------------------------------------------- #
ha_state = {
    "status": "idle",  # idle, running, completed, error
    "log": [],
    "domain": "",
    "output_file": "",
    "error_msg": "",
    "progress": "",
}
ha_lock = threading.Lock()
ha_stop = threading.Event()


def _run_health_audit(domain, fmt, target_pages, no_capture, headless, browser_name, psi_api_key=None):
    with ha_lock:
        ha_state.update({"status": "running", "log": [], "domain": domain,
                         "output_file": "", "error_msg": "", "progress": "Starting..."})
    ha_stop.clear()

    def _log(msg):
        with ha_lock:
            ha_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            if msg.startswith("["):
                ha_state["progress"] = msg

    out_folder = _domain_folder(domain, "health_audit")
    driver = None

    try:
        import concurrent.futures
        slow_executor = concurrent.futures.ThreadPoolExecutor(max_workers=2)
        if psi_api_key:
            _log("Starting Sucuri & PageSpeed in background...")
            fut_psi = slow_executor.submit(health_audit.check_pagespeed, domain, psi_api_key)
        else:
            _log("Starting Sucuri in background (PageSpeed skipped)...")
            fut_psi = None
        fut_sucuri = slow_executor.submit(health_audit.check_sucuri, domain)

        _log("[0/3] Launching browser for Google checks" + (" & screenshots..." if not no_capture else "..."))
        profile = pick_profile()
        driver = engine.build_driver(
            profile, proxy=None, headless=headless,
            country="us", extra_extensions=[],
            logger=_log, browser_pref=browser_name,
        )

        path = health_audit.run_health_audit(
            domain, fmt=fmt, target_pages=target_pages,
            out_dir=out_folder, driver=driver, no_capture=no_capture,
            log_fn=_log, psi_api_key=psi_api_key,
            prefetched_futures={"sucuri": fut_sucuri, **({"psi": fut_psi} if fut_psi else {})},
        )

        with ha_lock:
            ha_state["status"] = "completed"
            ha_state["output_file"] = path
            ha_state["progress"] = "Report ready for download"
        _log(f"Report saved: {os.path.basename(path)}")

    except Exception as e:
        _log(f"Error: {e}")
        with ha_lock:
            ha_state["status"] = "error"
            ha_state["error_msg"] = str(e)
    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass


@app.route("/api/health-audit/start", methods=["POST"])
def api_ha_start():
    if not _require_tool("health"):
        return jsonify({"error": "You don't have access to the Health Audit tool."}), 403
    with ha_lock:
        if ha_state["status"] == "running":
            return jsonify({"error": "Health audit already running."}), 400

    data = request.get_json(silent=True) or {}
    # Health audit is domain-based (it does its own www/non-www version detection),
    # so trim a pasted URL down to the bare domain.
    domain = to_domain(data.get("domain") or "")
    if not domain:
        return jsonify({"error": "Domain is required."}), 400

    fmt = data.get("format", "james")
    no_capture = bool(data.get("no_capture", False))
    headless = data.get("headless", True)
    browser_name = data.get("browser", "edge")

    target_pages = []
    targets_raw = (data.get("targets") or "").strip()
    if targets_raw:
        seen_pages = set()
        for l in targets_raw.splitlines():
            page = l.strip()
            if page and page not in seen_pages:
                seen_pages.add(page)
                target_pages.append(page)

    include_psi = bool(data.get("include_psi", False))
    psi_key = CONFIG.get("psi_api_key", "").strip() or None
    if not include_psi:
        psi_key = None
    def _ha_status():
        with ha_lock:
            return ha_state.get("status"), ha_state.get("error_msg")
    t = threading.Thread(target=_instrument_report_run,
                         args=("health", domain, fmt, _run_health_audit,
                              (domain, fmt, target_pages, no_capture, headless, browser_name, psi_key),
                              _ha_status), daemon=True)
    t.start()
    activity(f"Health audit started - {domain} ({fmt})")
    return jsonify({"status": "started", "domain": domain})


@app.route("/api/health-audit/status")
def api_ha_status():
    with ha_lock:
        return jsonify({
            "status": ha_state["status"],
            "log": ha_state["log"][-200:],
            "domain": ha_state["domain"],
            "progress": ha_state["progress"],
            "error_msg": ha_state["error_msg"],
            "has_file": bool(ha_state["output_file"]),
        })


@app.route("/api/health-audit/stop", methods=["POST"])
def api_ha_stop():
    ha_stop.set()
    return jsonify({"status": "stopping"})


@app.route("/api/health-audit/download")
def api_ha_download():
    with ha_lock:
        fpath = ha_state.get("output_file", "")
    if not fpath or not os.path.exists(fpath):
        return jsonify({"error": "No report available."}), 404
    return send_file(fpath, as_attachment=True,
                     download_name=os.path.basename(fpath))


@app.route("/api/health-audit/formats")
def api_ha_formats():
    return jsonify([{"value": k, "label": v["label"], "ext": v["ext"]}
                    for k, v in health_audit.FORMAT_INFO.items()])


# --------------------------------------------------------------------------- #
# Site Audit - domain-only technical/on-page crawl audit (no manual page list,
# no SE Ranking account). Mirrors the Health Audit start/status/stop pattern.
# --------------------------------------------------------------------------- #
sa_state = {
    "status": "idle",  # idle, running, completed, error, stopped
    "log": [],
    "domain": "",
    "results": None,
    "error_msg": "",
    "progress": "",
}
sa_lock = threading.Lock()
sa_stop = threading.Event()


def _run_site_audit(domain, cap):
    with sa_lock:
        sa_state.update({"status": "running", "log": [], "domain": domain,
                         "results": None, "error_msg": "", "progress": "Starting..."})
    sa_stop.clear()

    def _log(msg):
        with sa_lock:
            sa_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            if msg.startswith("["):
                sa_state["progress"] = msg

    try:
        results = site_audit.run_site_audit(domain, cap=cap, log_fn=_log, stop_event=sa_stop)
        with sa_lock:
            if sa_stop.is_set():
                sa_state["status"] = "stopped"
                sa_state["progress"] = "Stopped"
            else:
                sa_state["status"] = "completed"
                sa_state["results"] = results
                sa_state["progress"] = "Audit complete"
        _log("Site audit finished.")
    except Exception as e:
        _log(f"Error: {e}")
        with sa_lock:
            sa_state["status"] = "error"
            sa_state["error_msg"] = str(e)


@app.route("/api/site-audit/start", methods=["POST"])
def api_sa_start():
    if not _require_tool("siteaudit"):
        return jsonify({"error": "You don't have access to the Site Audit tool."}), 403
    with sa_lock:
        if sa_state["status"] == "running":
            return jsonify({"error": "Site audit already running."}), 400

    data = request.get_json(silent=True) or {}
    domain = to_domain(data.get("domain") or "")
    if not domain:
        return jsonify({"error": "Domain is required."}), 400

    try:
        cap = int(data.get("cap") or 100)
    except (TypeError, ValueError):
        cap = 100
    cap = max(10, min(cap, 300))

    t = threading.Thread(target=_run_site_audit, args=(domain, cap), daemon=True)
    t.start()
    activity(f"Site audit started - {domain} (up to {cap} pages)")
    return jsonify({"status": "started", "domain": domain})


@app.route("/api/site-audit/status")
def api_sa_status():
    with sa_lock:
        return jsonify({
            "status": sa_state["status"],
            "log": sa_state["log"][-200:],
            "domain": sa_state["domain"],
            "progress": sa_state["progress"],
            "error_msg": sa_state["error_msg"],
            "results": sa_state["results"],
        })


@app.route("/api/site-audit/stop", methods=["POST"])
def api_sa_stop():
    sa_stop.set()
    return jsonify({"status": "stopping"})


# --------------------------------------------------------------------------- #
# Site Audit downloadable report - the same polished, suggestion-filled .xlsx
# the SEranking Audit tool produces, built straight from the completed run's
# sa_state["results"] (generate_seranking_audit.build_report_from_site_audit),
# not a re-run of the crawl. Own state dict + start/status/download routes,
# same background-thread pattern as every other report-generating tool here -
# generating suggestions calls out to AI/heuristic logic per flagged page, so
# it's not always fast enough for a single synchronous request/response.
# --------------------------------------------------------------------------- #
sar_state = {"status": "idle", "output_file": "", "error_msg": "", "domain": ""}
sar_lock = threading.Lock()


def _run_sa_report(domain, results, brand):
    with sar_lock:
        sar_state.update({"status": "running", "output_file": "", "error_msg": "", "domain": domain})
    try:
        out_dir = _domain_folder(domain, "site_audit")
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        out_path = os.path.join(out_dir, f"Site Audit Report - {domain} - {ts}.xlsx")
        generate_seranking_audit.build_report_from_site_audit(results, out_path, brand=brand)
        with sar_lock:
            sar_state["status"] = "completed"
            sar_state["output_file"] = out_path
        activity(f"Site audit report generated - {domain}")
    except Exception as e:
        with sar_lock:
            sar_state["status"] = "error"
            sar_state["error_msg"] = str(e)


@app.route("/api/site-audit/report/start", methods=["POST"])
def api_sa_report_start():
    if not _require_tool("siteaudit"):
        return jsonify({"error": "You don't have access to the Site Audit tool."}), 403
    with sa_lock:
        if sa_state["status"] != "completed" or not sa_state["results"]:
            return jsonify({"error": "Run a site audit to completion first."}), 400
        results = sa_state["results"]
        domain = sa_state["domain"]
    with sar_lock:
        if sar_state["status"] == "running":
            return jsonify({"error": "Report generation already running."}), 400
    data = request.get_json(silent=True) or {}
    brand = (data.get("brand") or domain or "").strip()
    def _sar_status():
        with sar_lock:
            return sar_state.get("status"), sar_state.get("error_msg")
    t = threading.Thread(target=_instrument_report_run,
                         args=("siteaudit", domain, "", _run_sa_report,
                              (domain, results, brand), _sar_status), daemon=True)
    t.start()
    return jsonify({"status": "started"})


@app.route("/api/site-audit/report/status")
def api_sa_report_status():
    with sar_lock:
        return jsonify({
            "status": sar_state["status"],
            "error_msg": sar_state["error_msg"],
            "has_file": bool(sar_state["output_file"]),
        })


@app.route("/api/site-audit/report/download")
def api_sa_report_download():
    with sar_lock:
        out_path = sar_state.get("output_file", "")
    if not out_path or not os.path.exists(out_path):
        return jsonify({"error": "No report available for download."}), 404
    resp = send_file(out_path, as_attachment=True, download_name=os.path.basename(out_path))
    resp.headers["Cache-Control"] = "no-store"
    return resp


# --------------------------------------------------------------------------- #
# GSC Audit
# --------------------------------------------------------------------------- #
gsc_state = {
    "status": "idle",
    "log": [],
    "domain": "",
    "output_file": "",
    "error_msg": "",
    "progress": "",
}
gsc_lock = threading.Lock()
gsc_stop = threading.Event()

GSC_PROFILE_DIR = os.path.join(DATA_DIR, "gsc_profile")
os.makedirs(GSC_PROFILE_DIR, exist_ok=True)


def _gsc_webapp_url():
    """GSC / Crawl endpoint. Prefers the logged-in user's BUILDING GSC script (returned
    by the gateway at login) so a teammate only ever reaches their own building's GSC
    accounts. Falls back to the configured default (PTP) for super admins / if unset."""
    try:
        u = auth.get_gsc_url()
        if u:
            return u
    except Exception:
        pass
    return CONFIG.get("auth_api_url", "").strip()


_gsc_mapping_cache = {"data": {}, "ts": 0, "url": None}
_gsc_mapping_lock = threading.Lock()
GSC_MAPPING_TTL = 3600  # background refresh interval - keeps the cache warm so GSC
                        # Audit / Health Audit's domain lookup never waits on a live
                        # Sheets read, without hammering the sheet every few minutes


def _fetch_gsc_mapping_now(webapp_url):
    try:
        resp = http_requests.get(webapp_url, params={"action": "get_config"}, timeout=20)
        data = resp.json()
        if data.get("success"):
            with _gsc_mapping_lock:
                _gsc_mapping_cache["data"] = data.get("mapping", {})
                _gsc_mapping_cache["ts"] = time.time()
                _gsc_mapping_cache["url"] = webapp_url
            return True
    except Exception:
        pass
    return False


def _gsc_mapping():
    """Cached domain -> GSC-account mapping. Kept warm by _gsc_mapping_prefetch_loop
    (started at app launch); only makes a live Apps Script call itself if the
    background loop hasn't populated the cache for this user's building yet."""
    webapp_url = _gsc_webapp_url()
    if not webapp_url:
        return {}
    with _gsc_mapping_lock:
        have_current = _gsc_mapping_cache["url"] == webapp_url and _gsc_mapping_cache["data"]
        data = dict(_gsc_mapping_cache["data"]) if have_current else {}
    if not have_current:
        _fetch_gsc_mapping_now(webapp_url)
        with _gsc_mapping_lock:
            data = dict(_gsc_mapping_cache["data"]) if _gsc_mapping_cache["url"] == webapp_url else {}
    return data


def _gsc_mapping_prefetch_loop():
    """Waits for the logged-in user's building GSC URL to become available (a few
    seconds to a couple minutes after login), fetches the domain->account mapping in
    the background, then refreshes it every GSC_MAPPING_TTL seconds for the life of
    the app - so GSC Audit / Health Audit's domain lookup is instant by the time
    someone actually opens those tabs."""
    while True:
        webapp_url = _gsc_webapp_url()
        if webapp_url:
            _fetch_gsc_mapping_now(webapp_url)
            time.sleep(GSC_MAPPING_TTL)
        else:
            time.sleep(15)


def _run_gsc_audit(domain, email, fmt, headless, browser_name):
    with gsc_lock:
        gsc_state.update({"status": "running", "log": [], "domain": domain,
                          "output_file": "", "error_msg": "", "progress": "Starting..."})
    gsc_stop.clear()

    def _log(msg):
        with gsc_lock:
            gsc_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            if msg.startswith("[") or msg.startswith("  "):
                gsc_state["progress"] = msg

    out_folder = _domain_folder(domain, "gsc_audit")

    try:
        # Screenshots are captured from the per-account logged-in session inside
        # run_gsc_audit (each session opens its own browser), so we no longer launch a
        # shared-profile browser here - that shared profile isn't signed in and was
        # screenshotting the Google sign-in page instead of real GSC data.
        _log("[1/2] Running GSC audit (API data + session screenshots)...")
        # Same normalization getConfigForExtension() uses for its mapping keys
        # (domain.toString().trim().toLowerCase()) - just for the alert email's
        # "Access Level" display, not anything access-critical.
        access_level = (_gsc_mapping().get(domain.strip().lower()) or {}).get("accessLevel", "")
        path = gsc_audit.run_gsc_audit(
            domain, email, fmt=fmt, out_dir=out_folder, log_fn=_log,
            webapp_url=_gsc_webapp_url(), access_level=access_level,
        )

        with gsc_lock:
            gsc_state["status"] = "completed"
            gsc_state["output_file"] = path
            gsc_state["progress"] = "Report ready for download"
        _log(f"[2/2] Report saved: {os.path.basename(path)}")

    except Exception as e:
        _log(f"Error: {e}")
        with gsc_lock:
            gsc_state["status"] = "error"
            gsc_state["error_msg"] = str(e)


@app.route("/api/gsc/accounts")
def api_gsc_accounts():
    return jsonify(gsc_audit.list_accounts())


@app.route("/api/gsc/connect", methods=["POST"])
def api_gsc_connect():
    """Launch OAuth in a Selenium popup for the user to connect a Google account."""
    data = request.get_json(silent=True) or {}
    headless = data.get("headless", False)
    browser_name = data.get("browser", "edge")
    email_hint = (data.get("email_hint") or "").strip()

    config = gsc_audit._load_gsc_config()
    client_id = config.get("gsc_client_id", "").strip()
    client_secret = config.get("gsc_client_secret", "").strip()
    if not client_id or not client_secret:
        return jsonify({"error": "GSC OAuth Client ID and Secret not configured. Set them in Settings."}), 400

    # Run OAuth inside a per-account browser SESSION profile so the very same
    # signed-in browser is saved for the Manual Action / Security screenshot
    # capture - one login covers both the API token AND the screenshots. Using a
    # fresh profile per account also avoids Google's ~10-accounts-per-browser cap.
    session = gsc_audit.create_session(label="Connecting...")
    driver = None
    try:
        driver = engine.build_driver(
            session["profile_dir"], proxy=None, headless=headless,
            country="us", extra_extensions=[],
            browser_pref=browser_name,
            use_spawn_and_attach=False,
        )
        email = gsc_audit.oauth_login_selenium(driver, client_id, client_secret, login_hint=email_hint or None)
        # Tag this session with the account, and drop any older session for the
        # same email so sessions don't pile up on reconnect.
        for s in gsc_audit.list_sessions():
            if s["id"] != session["id"] and email.lower() in [a.lower() for a in s.get("accounts", [])]:
                gsc_audit.remove_session(s["id"])
        gsc_audit.set_session_account(session["id"], email)
        return jsonify({"status": "connected", "email": email})
    except Exception as e:
        gsc_audit.remove_session(session["id"])  # clean up the empty session on failure
        return jsonify({"error": str(e)}), 500
    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass


@app.route("/api/gsc/disconnect", methods=["POST"])
def api_gsc_disconnect():
    data = request.get_json(silent=True) or {}
    email = (data.get("email") or "").strip()
    if email:
        gsc_audit.remove_account(email)
    return jsonify({"status": "removed"})


@app.route("/api/gsc/properties")
def api_gsc_properties():
    email = request.args.get("email", "").strip()
    if not email:
        return jsonify({"error": "Email required"}), 400
    try:
        token = gsc_audit.get_access_token(email)
        props = gsc_audit.list_properties(token)
        return jsonify(props)
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/gsc/sitemap/submit", methods=["POST"])
def api_gsc_sitemap_submit():
    """Submit a sitemap to Google via the Search Console API - the option the
    old tool (Search Ops Studio) offered during Webmaster report generation."""
    data = request.get_json(silent=True) or {}
    domain = to_domain(data.get("domain") or "")
    email = (data.get("email") or "").strip()
    feedpath = (data.get("feedpath") or "").strip()
    if not domain:
        return jsonify({"error": "Domain is required."}), 400
    if not feedpath:
        feedpath = f"https://{domain}/sitemap.xml"
    try:
        if email:
            token = gsc_audit.get_access_token(email)
            property_url = gsc_audit.resolve_property(token, domain)
        else:
            # No account specified - auto-pick whichever locally-connected
            # account owns this domain (same auto-selection GSC Audit uses).
            token = property_url = None
            for acct in [a for a in gsc_audit.list_accounts() if a.get("has_refresh")]:
                try:
                    t = gsc_audit.get_access_token(acct["email"])
                    p = gsc_audit.resolve_property(t, domain)
                    token, property_url = t, p
                    break
                except Exception:
                    continue
            if not token:
                return jsonify({"error": f"No connected Google account has GSC access to {domain}."}), 400
        gsc_audit.submit_sitemap(token, property_url, feedpath)
        return jsonify({"status": "submitted", "domain": domain, "feedpath": feedpath})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/gsc/start", methods=["POST"])
def api_gsc_start():
    if not _require_tool("gsc"):
        return jsonify({"error": "You don't have access to the GSC Audit tool."}), 403
    with gsc_lock:
        if gsc_state["status"] == "running":
            return jsonify({"error": "GSC audit already running."}), 400

    data = request.get_json(silent=True) or {}
    # GSC audit is domain/property-based - trim a pasted URL to the bare domain.
    domain = to_domain(data.get("domain") or "")
    email = (data.get("email") or "").strip()
    if not domain:
        return jsonify({"error": "Domain is required."}), 400
    if not email:
        return jsonify({"error": "Please connect a Google account first."}), 400

    fmt = data.get("format", "james")
    headless = data.get("headless", True)
    browser_name = data.get("browser", "edge")

    # Fail fast with a clear, actionable error if this account's browser
    # session isn't actually logged in, instead of running the full ~70s of
    # API/inspection work first and only then discovering it via 5 separate
    # buried "bounced to sign-in" log warnings during screenshot capture
    # (confirmed real case, 2026-09-23, explicit request: "should show error
    # for session login if not connected before starting the report").
    session = gsc_audit.find_session_for_email(email)
    if not session:
        return jsonify({"error": f"No browser session found for {email} - connect it in the "
                                  f"Google Accounts tab first (Login), then try again."}), 400
    if not gsc_audit.verify_session_login(session["id"], browser_pref=browser_name):
        return jsonify({"error": f"The browser session for {email} is signed out - go to the "
                                  f"Google Accounts tab and click Login/Refresh on it, then try again. "
                                  f"(The audit's API data doesn't need this, but the Manual Actions/"
                                  f"Security/Sitemap screenshots do.)"}), 400

    def _gsc_status():
        with gsc_lock:
            return gsc_state.get("status"), gsc_state.get("error_msg")
    t = threading.Thread(target=_instrument_report_run,
                         args=("gsc", domain, fmt, _run_gsc_audit,
                              (domain, email, fmt, headless, browser_name), _gsc_status), daemon=True)
    t.start()
    return jsonify({"status": "started", "domain": domain})


@app.route("/api/gsc/status")
def api_gsc_status():
    with gsc_lock:
        return jsonify({
            "status": gsc_state["status"],
            "log": gsc_state["log"][-200:],
            "domain": gsc_state["domain"],
            "progress": gsc_state["progress"],
            "error_msg": gsc_state["error_msg"],
            "has_file": bool(gsc_state["output_file"]),
        })


@app.route("/api/gsc/stop", methods=["POST"])
def api_gsc_stop():
    gsc_stop.set()
    return jsonify({"status": "stopping"})


@app.route("/api/gsc/download")
def api_gsc_download():
    with gsc_lock:
        fpath = gsc_state.get("output_file", "")
    if not fpath or not os.path.exists(fpath):
        return jsonify({"error": "No report available."}), 404
    return send_file(fpath, as_attachment=True,
                     download_name=os.path.basename(fpath))


@app.route("/api/gsc/formats")
def api_gsc_formats():
    return jsonify([{"value": k, "label": v["label"]}
                    for k, v in gsc_audit.GSC_FORMATS.items()])


# --------------------------------------------------------------------------- #
# Index Coverage report - GSC's Page Indexing report (per-reason URL lists),
# scraped via the same already-authenticated GSC session every other GSC tool
# uses (gsc_audit.capture_index_coverage_urls - see its docstring for why the
# official API can't do this), then live-checked and turned into the
# suggestion-filled workbook via generate_index_coverage_report.py - same
# in-process pattern site_audit.py's report uses, no subprocess/JSON hop.
# --------------------------------------------------------------------------- #
ic_state = {"status": "idle", "log": [], "output_file": "", "output_file_backup": "",
           "error_msg": "", "progress": "", "domain": ""}
ic_lock = threading.Lock()
ic_stop = threading.Event()


def _run_index_coverage(domain, email):
    with ic_lock:
        ic_state.update({"status": "running", "log": [], "output_file": "",
                         "output_file_backup": "", "error_msg": "", "progress": "Starting...",
                         "domain": domain})
    ic_stop.clear()
    activity(f"Index Coverage report started ({domain})")

    def _log(msg):
        with ic_lock:
            # Tagged with the tool name (this function is shared reasoning
            # for two entry points - auto-fetch and upload - and the same
            # underlying gsc_audit/get_access_token code path other tools
            # like GSC Audit also call) so a pasted log line is unambiguous
            # about which tool it came from, without relying on which tab
            # happened to be open when it was copied.
            ic_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] [Index Coverage Report] {msg}")
            if msg.startswith("[") or msg.startswith("  "):
                ic_state["progress"] = msg

    try:
        _log(f"Account: {email}")
        token = gsc_audit.get_access_token(email)
        _log("Resolving GSC property...")
        property_url = gsc_audit.resolve_property(token, domain)
        _log(f"Property: {property_url}")

        session = gsc_audit.find_session_for_email(email)
        if not session:
            raise RuntimeError(f"No browser session found for {email} - create/refresh its "
                               f"browser session in the Google Accounts tab first.")

        _log("[1/3] Exporting the Pages report from Search Console...")
        result = gsc_audit.capture_index_coverage_urls(session["id"], property_url, email, log_fn=_log)
        if result.get("error") == "session_expired":
            raise RuntimeError(f"The browser session for {email} was signed out mid-fetch - "
                               f"refresh its login in the Google Accounts tab and try again.")
        if result.get("error") == "no_access":
            raise RuntimeError(f"{email} doesn't have access to {property_url} in Search Console.")
        if result.get("error"):
            raise RuntimeError(result["error"])
        reason_urls = result.get("reason_urls") or {}
        stated_counts = result.get("stated_counts") or {}
        # _scrape_drilldown_urls() returns {"url", "last_crawled"} dicts (same
        # shape used for every reason's URL list) - reason_urls' consumer
        # (process_reason) already unwraps that shape, but the sitemap merge
        # just below treats its pool as plain URL strings and feeds it
        # straight into dict.fromkeys() for deduping. Dicts aren't hashable,
        # so unwrapping here (confirmed root cause of a real "unhashable
        # type: 'dict'" crash right at that merge) is required before this
        # list can be combined with sitemap_urls.
        indexed_urls_raw = result.get("indexed_urls") or []
        indexed_urls = [item.get("url") if isinstance(item, dict) else item
                        for item in indexed_urls_raw]
        indexed_urls = [u for u in indexed_urls if u]
        if not reason_urls:
            raise RuntimeError("No page-indexing reasons were found to export - either every page is "
                               "healthy/indexed, or GSC's UI structure didn't match this tool's "
                               "selectors (Search Console updates its UI periodically). Check the log "
                               "above for details.")
        if ic_stop.is_set():
            with ic_lock:
                ic_state["status"] = "stopped"
            return

        _log(f"[2/3] Checking live status for every URL across {len(reason_urls)} reason(s)...")
        sitemap_urls = georpt.get_sitemap_urls(domain, cap=2000)
        _log(f"  {len(sitemap_urls)} sitemap URL(s) found for redirect suggestions.")
        if indexed_urls:
            # Combined pool, deduped - the sitemap and GSC's own "Indexed
            # pages" list rarely match exactly (a sitemap can omit real
            # indexed pages, or list ones no longer live), so redirect
            # suggestions get to pick the best-matching page from BOTH real
            # sources instead of only ever falling back to the homepage when
            # the sitemap alone doesn't have a good slug match.
            before = len(sitemap_urls)
            sitemap_urls = list(dict.fromkeys(sitemap_urls + indexed_urls))
            _log(f"  +{len(sitemap_urls) - before} more from GSC's own Indexed pages list "
                 f"({len(sitemap_urls)} total redirect-target candidates).")
        homepage_url = f"https://{index_coverage.onpage2.safe_domain(domain)}/"
        index_coverage.onpage2.set_run_scale(sum(len(v) for v in reason_urls.values()))

        reason_rows = {}
        for reason, urls in reason_urls.items():
            if ic_stop.is_set():
                break
            _log(f"  '{reason}' ({len(urls)} URL(s))...")
            reason_rows[reason] = index_coverage.process_reason(
                reason, urls, domain, sitemap_urls, homepage_url,
                stated_count=stated_counts.get(reason),
                api_token=token, api_property_url=property_url)
        if ic_stop.is_set():
            with ic_lock:
                ic_state["status"] = "stopped"
            return

        _log("[3/3] Building the report...")
        out_dir = _domain_folder(domain, "index_coverage")
        out_path = os.path.join(out_dir, f"Index Coverage Report - {domain}.xlsx")
        index_coverage.build_report(domain, reason_rows, out_path)
        backup_path = _backup_report("index_coverage", domain, out_path)

        with ic_lock:
            ic_state["status"] = "completed"
            ic_state["output_file"] = out_path
            ic_state["output_file_backup"] = backup_path or ""
            ic_state["progress"] = "Report ready for download"
        _log("Done.")
    except Exception as e:
        _log(f"Error: {e}")
        with ic_lock:
            ic_state["status"] = "error"
            ic_state["error_msg"] = str(e)


def _run_index_coverage_from_uploads(domain, summary_path, drilldown_paths, brand):
    """Same report as _run_index_coverage, but sourced from GSC export files
    the user downloaded manually (Export -> Download CSV, on the summary
    page and on each reason's own drilldown page) and uploaded here - no
    live browser automation involved, so this works today regardless of how
    reliable the automated scraper turns out to be against GSC's real UI.
    Each drilldown zip self-identifies which reason it's for via its own
    Metadata.csv (gsc_audit.read_drilldown_reason_name) - the user never has
    to label/name the files themselves."""
    with ic_lock:
        ic_state.update({"status": "running", "log": [], "output_file": "",
                         "output_file_backup": "", "error_msg": "", "progress": "Starting...",
                         "domain": domain})
    ic_stop.clear()
    activity(f"Index Coverage report started from uploads ({domain})")

    def _log(msg):
        with ic_lock:
            # Tagged with the tool name (this function is shared reasoning
            # for two entry points - auto-fetch and upload - and the same
            # underlying gsc_audit/get_access_token code path other tools
            # like GSC Audit also call) so a pasted log line is unambiguous
            # about which tool it came from, without relying on which tab
            # happened to be open when it was copied.
            ic_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] [Index Coverage Report] {msg}")
            if msg.startswith("[") or msg.startswith("  "):
                ic_state["progress"] = msg

    try:
        _log("[1/3] Reading the summary export (reason list + real counts)...")
        stated_counts = gsc_audit._read_summary_reasons(summary_path, _log)
        if not stated_counts:
            raise RuntimeError("No reasons with affected pages found in the summary export - "
                               "make sure the uploaded file is the Coverage export's ZIP "
                               "(GSC's Pages report -> Export -> Download CSV).")
        _log(f"  {len(stated_counts)} reason(s): {list(stated_counts.keys())}")

        _log(f"[2/3] Reading {len(drilldown_paths)} drilldown export(s)...")
        reason_urls = {}
        for path in drilldown_paths:
            reason = gsc_audit.read_drilldown_reason_name(path, _log)
            if not reason:
                _log(f"  [warn] Could not identify which reason '{os.path.basename(path)}' is for - skipping.")
                continue
            urls = gsc_audit._read_drilldown_urls(path, _log)
            _log(f"  '{reason}': {len(urls)} URL(s)")
            if urls:
                reason_urls[reason] = urls
        if not reason_urls:
            raise RuntimeError("None of the uploaded drilldown exports could be read - make sure "
                               "each one is a Coverage-Drilldown export's ZIP (open the reason's own "
                               "page in GSC, then Export -> Download CSV).")
        if ic_stop.is_set():
            with ic_lock:
                ic_state["status"] = "stopped"
            return

        _log(f"  Checking live status for every URL across {len(reason_urls)} reason(s)...")
        sitemap_urls = georpt.get_sitemap_urls(domain, cap=2000)
        _log(f"  {len(sitemap_urls)} sitemap URL(s) found for redirect suggestions.")
        homepage_url = f"https://{index_coverage.onpage2.safe_domain(domain)}/"
        index_coverage.onpage2.set_run_scale(sum(len(v) for v in reason_urls.values()))

        reason_rows = {}
        for reason, urls in reason_urls.items():
            if ic_stop.is_set():
                break
            _log(f"  '{reason}' ({len(urls)} URL(s))...")
            reason_rows[reason] = index_coverage.process_reason(
                reason, urls, domain, sitemap_urls, homepage_url,
                stated_count=stated_counts.get(reason))
        if ic_stop.is_set():
            with ic_lock:
                ic_state["status"] = "stopped"
            return

        _log("[3/3] Building the report...")
        out_dir = _domain_folder(domain, "index_coverage")
        out_path = os.path.join(out_dir, f"Index Coverage Report - {domain}.xlsx")
        index_coverage.build_report(domain, reason_rows, out_path)
        backup_path = _backup_report("index_coverage", domain, out_path)

        with ic_lock:
            ic_state["status"] = "completed"
            ic_state["output_file"] = out_path
            ic_state["output_file_backup"] = backup_path or ""
            ic_state["progress"] = "Report ready for download"
        _log("Done.")
    except Exception as e:
        _log(f"Error: {e}")
        with ic_lock:
            ic_state["status"] = "error"
            ic_state["error_msg"] = str(e)
    finally:
        for p in ([summary_path] + list(drilldown_paths)):
            if p:
                try:
                    os.remove(p)
                except Exception:
                    pass


@app.route("/api/index-coverage/upload-start", methods=["POST"])
def api_index_coverage_upload_start():
    if not _require_tool("indexcoverage"):
        return jsonify({"error": "You don't have access to the Index Coverage Report tool."}), 403
    with ic_lock:
        if ic_state["status"] == "running":
            return jsonify({"error": "Index Coverage report already running."}), 400
    domain = to_domain(request.form.get("domain") or "")
    brand = (request.form.get("brand") or "").strip()
    if not domain:
        return jsonify({"error": "Domain is required."}), 400
    summary_file = request.files.get("summary")
    drilldown_files = request.files.getlist("drilldowns")
    if not summary_file or not summary_file.filename:
        return jsonify({"error": "Upload the Coverage (summary) export's ZIP - GSC's Pages report -> "
                                  "Export -> Download CSV."}), 400
    if not drilldown_files or not any(f.filename for f in drilldown_files):
        return jsonify({"error": "Upload at least one Coverage-Drilldown export's ZIP - open a "
                                  "reason's own page in GSC, then Export -> Download CSV."}), 400
    os.makedirs(UPLOADS_DIR, exist_ok=True)
    ts = int(time.time())
    summary_path = os.path.join(UPLOADS_DIR, f"ic_{ts}_summary_{os.path.basename(summary_file.filename)}")
    summary_file.save(summary_path)
    drilldown_paths = []
    for i, f in enumerate(drilldown_files):
        if not f.filename:
            continue
        p = os.path.join(UPLOADS_DIR, f"ic_{ts}_drilldown_{i}_{os.path.basename(f.filename)}")
        f.save(p)
        drilldown_paths.append(p)
    def _ic_status():
        with ic_lock:
            return ic_state.get("status"), ic_state.get("error_msg")
    t = threading.Thread(target=_instrument_report_run,
                         args=("indexcoverage", domain, "", _run_index_coverage_from_uploads,
                              (domain, summary_path, drilldown_paths, brand), _ic_status), daemon=True)
    t.start()
    return jsonify({"status": "started", "domain": domain})


@app.route("/api/index-coverage/start", methods=["POST"])
def api_index_coverage_start():
    if not _require_tool("indexcoverage"):
        return jsonify({"error": "You don't have access to the Index Coverage Report tool."}), 403
    with ic_lock:
        if ic_state["status"] == "running":
            return jsonify({"error": "Index Coverage report already running."}), 400
    data = request.get_json(silent=True) or {}
    domain = to_domain(data.get("domain") or "")
    email = (data.get("email") or "").strip()
    if not domain:
        return jsonify({"error": "Domain is required."}), 400
    if not email:
        return jsonify({"error": "Please connect a Google account first."}), 400
    def _ic_status2():
        with ic_lock:
            return ic_state.get("status"), ic_state.get("error_msg")
    t = threading.Thread(target=_instrument_report_run,
                         args=("indexcoverage", domain, "", _run_index_coverage,
                              (domain, email), _ic_status2), daemon=True)
    t.start()
    return jsonify({"status": "started", "domain": domain})


@app.route("/api/index-coverage/status")
def api_index_coverage_status():
    with ic_lock:
        return jsonify({
            "status": ic_state["status"],
            "log": ic_state["log"][-200:],
            "domain": ic_state["domain"],
            "progress": ic_state["progress"],
            "error_msg": ic_state["error_msg"],
            "has_file": bool(ic_state["output_file"]),
        })


@app.route("/api/index-coverage/stop", methods=["POST"])
def api_index_coverage_stop():
    ic_stop.set()
    return jsonify({"status": "stopping"})


@app.route("/api/index-coverage/download")
def api_index_coverage_download():
    with ic_lock:
        fpath = ic_state.get("output_file", "")
    if not fpath or not os.path.exists(fpath):
        return jsonify({"error": "No report available."}), 404
    return send_file(fpath, as_attachment=True,
                     download_name=os.path.basename(fpath))


# --------------------------------------------------------------------------- #
# GSC Browser Sessions
# --------------------------------------------------------------------------- #

_session_drivers = {}

@app.route("/api/gsc/sessions")
def api_gsc_sessions():
    return jsonify(gsc_audit.list_sessions())


@app.route("/api/gsc/sessions/create", methods=["POST"])
def api_gsc_session_create():
    data = request.get_json(silent=True) or {}
    label = (data.get("label") or "").strip() or None
    s = gsc_audit.create_session(label)
    return jsonify(s)


@app.route("/api/gsc/sessions/<sid>/launch", methods=["POST"])
def api_gsc_session_launch(sid):
    data = request.get_json(silent=True) or {}
    browser_name = data.get("browser", "edge")
    if sid in _session_drivers:
        try:
            _session_drivers[sid].current_url
            return jsonify({"status": "already_open", "session_id": sid})
        except Exception:
            _session_drivers.pop(sid, None)
    try:
        driver = gsc_audit.launch_session_browser(sid, browser_pref=browser_name)
        _session_drivers[sid] = driver
        return jsonify({"status": "launched", "session_id": sid,
                        "message": "Browser opened - log into your Google accounts, then click 'Done' when finished."})
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/gsc/sessions/<sid>/done", methods=["POST"])
def api_gsc_session_done(sid):
    driver = _session_drivers.pop(sid, None)
    if not driver:
        return jsonify({"error": "No open browser for this session."}), 400
    try:
        result = gsc_audit.scan_session_cookies(sid, driver=driver)
        return jsonify({"status": "scanned", **result})
    except Exception as e:
        return jsonify({"error": str(e)}), 500
    finally:
        try:
            driver.quit()
        except Exception:
            pass


@app.route("/api/gsc/sessions/<sid>/remove", methods=["POST"])
def api_gsc_session_remove(sid):
    driver = _session_drivers.pop(sid, None)
    if driver:
        try:
            driver.quit()
        except Exception:
            pass
    gsc_audit.remove_session(sid)
    return jsonify({"status": "removed"})


@app.route("/api/gsc/sessions/<sid>/refresh", methods=["POST"])
def api_gsc_session_refresh(sid):
    """Re-scan cookies: launch headless, check myaccount page, detect emails."""
    data = request.get_json(silent=True) or {}
    browser_name = data.get("browser", "edge")
    driver = None
    profile_dir = os.path.join(gsc_audit._sessions_dir(), sid, "chrome_profile")
    # Share the per-session profile lock so this can't collide with a screenshot capture
    # that's using the same Google session's Chrome profile.
    lock = gsc_audit._profile_lock(profile_dir)
    if not lock.acquire(timeout=180):
        return jsonify({"error": "session_busy"}), 409
    try:
        import engine as _eng
        driver = _eng.build_driver(
            profile_dir, proxy=None, headless=True,
            country="us", extra_extensions=[],
            browser_pref=browser_name,
            use_spawn_and_attach=False,
        )
        result = gsc_audit.scan_session_cookies(sid, driver=driver)
        return jsonify({"status": "refreshed", **result})
    except Exception as e:
        return jsonify({"error": str(e)}), 500
    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass
        lock.release()


# --------------------------------------------------------------------------- #
# PWA routes
# --------------------------------------------------------------------------- #
@app.route("/manifest.webmanifest")
def manifest():
    return send_from_directory(STATIC_DIR, "manifest.webmanifest",
                               mimetype="application/manifest+json")

@app.route("/sw.js")
def service_worker():
    resp = send_from_directory(STATIC_DIR, "sw.js", mimetype="application/javascript")
    resp.headers["Service-Worker-Allowed"] = "/"
    resp.headers["Cache-Control"] = "no-cache"
    return resp

@app.route("/favicon.ico")
def favicon():
    return send_from_directory(os.path.join(STATIC_DIR, "icons"), "favicon.ico")

@app.route("/offline.html")
def offline():
    return send_from_directory(STATIC_DIR, "offline.html")

@app.errorhandler(500)
def err500(e):
    return jsonify({"error": "Internal server error", "detail": str(e)}), 500

# --------------------------------------------------------------------------- #
# Activity log
# --------------------------------------------------------------------------- #
_activity_log = []
_activity_lock = threading.Lock()
def activity(msg, level="info"):
    ts = datetime.now().strftime("%Y-%m-%d %H:%M:%S")
    entry = {"ts": ts, "msg": msg, "level": level}
    with _activity_lock:
        _activity_log.append(entry)
        if len(_activity_log) > 500:
            _activity_log[:] = _activity_log[-500:]

@app.route("/api/activity-log")
def api_activity_log():
    with _activity_lock:
        return jsonify(list(_activity_log))

# --------------------------------------------------------------------------- #
# Report Log - centralized (via the central login gateway's own Report_Log
# sheet, same backend auth.py already talks to for login) so a superadmin can
# see which user generated which report, for which domain, in what format,
# and whether it completed - across every teammate's OWN separate desktop
# install, not just whichever machine happens to be running right now. The
# existing in-memory _activity_log above is per-machine and resets on
# restart; this is the persistent, cross-machine version of that same idea.
# --------------------------------------------------------------------------- #
def _log_report_event(tool, domain, format_="", status="started", error=None, duration_sec=None):
    """Fire-and-forget - runs its own network call in a background thread so
    a gateway hiccup (or the gateway being unreachable at all) can NEVER
    delay or interrupt an actual report run. "who" is the app's own
    currently logged-in operator (auth.check_saved_auth(), no email arg ->
    whichever saved account is currently valid on this machine) - NOT a
    tool's own GSC-account parameter, which is a different "email" (whose
    Google account the tool used to fetch data, not who ran the tool)."""
    def _send():
        try:
            auth_result = auth.check_saved_auth()
            email = auth_result.get("email") if isinstance(auth_result, dict) else None
            if not email:
                return
            payload = {"action": "log_report_event", "email": email, "tool": tool,
                      "domain": domain or "", "format": format_ or "", "status": status}
            if duration_sec is not None:
                payload["duration_sec"] = round(duration_sec, 1)
            if error:
                payload["error"] = str(error)[:500]
            auth._api_call(payload, timeout=10)
        except Exception:
            pass
    threading.Thread(target=_send, daemon=True).start()


def _instrument_report_run(tool_key, domain, format_, fn, args, status_getter):
    """Wraps a report-generation thread's target function: times it, then
    logs ONE row - 'completed' or 'failed', with elapsed time - once it's
    actually done, based on status_getter() - a small per-tool callback
    returning (final_status, error_message_or_None) read from that tool's
    OWN state dict under its own lock. That's the only reliable
    success/failure signal here: every one of these _run_* functions already
    converts its internal exceptions into its own state['status']='error'
    rather than letting them propagate, so "did fn() raise" alone would miss
    almost every real failure. A 'stopped' status (user cancelled) is
    deliberately NOT logged as a failure - it isn't one."""
    t0 = time.time()
    try:
        fn(*args)
    except Exception as e:
        _log_report_event(tool_key, domain, format_, status="failed", error=str(e),
                          duration_sec=time.time() - t0)
        raise
    try:
        final_status, err = status_getter()
    except Exception:
        final_status, err = None, None
    dur = time.time() - t0
    if final_status == "completed":
        _log_report_event(tool_key, domain, format_, status="completed", duration_sec=dur)
    elif final_status == "stopped":
        pass
    else:
        _log_report_event(tool_key, domain, format_, status="failed", error=err, duration_sec=dur)

# --------------------------------------------------------------------------- #
# Auth - is_admin
# --------------------------------------------------------------------------- #
@app.route("/api/auth/is_admin")
def api_auth_is_admin():
    email = request.args.get("email", "").strip()
    accounts = auth.list_logged_in()
    if not accounts:
        return jsonify({"is_admin": False})
    if not email:
        email = accounts[0]["email"]
    result = auth._api_call({"action": "is_admin", "email": email})
    is_admin = result.get("is_admin", False)
    role = result.get("role", "")
    building = result.get("building", "")
    name = result.get("name", "")
    if is_admin:
        accts = auth._load_accounts()
        if email in accts:
            accts[email]["is_admin"] = True
            auth._save_accounts(accts)
    elif result.get("error"):
        accts = auth._load_accounts()
        is_admin = accts.get(email, {}).get("is_admin", False)
    if not name:
        name = auth._load_accounts().get(email, {}).get("name", "")
    return jsonify({"is_admin": is_admin, "role": role, "building": building, "email": email, "name": name})

# --------------------------------------------------------------------------- #
# Admin config (Apps Script URL, API key sync)
# --------------------------------------------------------------------------- #
SENSITIVE_KEYS = {"psi_api_key", "anthropic_api_key", "gemini_api_key", "groq_api_key", "openrouter_api_key",
                  "openai_api_key", "imgbb_api_key", "archive_org_access_key",
                  "archive_org_secret_key", "firecrawl_api_key",
                  "gsc_client_id",
                  "gsc_client_secret", "auth_api_url", "user_auth_url", "gsc_projects",
                  "indexing_api_url", "indexing_api_key"}
# Any firecrawl_api_key<n> is also sensitive (supports unlimited numbered keys)
SENSITIVE_KEYS |= {f"firecrawl_api_key{n}" for n in range(1, 100)}

@app.route("/api/admin/save_config", methods=["POST"])
def api_admin_save_config():
    global CONFIG
    data = request.get_json(silent=True) or {}
    if "auth_api_url" in data:
        CONFIG["auth_api_url"] = data["auth_api_url"].strip()
    if "user_auth_url" in data:
        CONFIG["user_auth_url"] = data["user_auth_url"].strip()
    if "indexing_api_url" in data:
        CONFIG["indexing_api_url"] = data["indexing_api_url"].strip().rstrip("/")
    if "indexing_api_key" in data:
        CONFIG["indexing_api_key"] = data["indexing_api_key"].strip()
    save_config(CONFIG)
    return jsonify({"saved": True})

@app.route("/api/admin/sync_keys", methods=["POST"])
def api_admin_sync_keys():
    """Manual trigger for the same central+per-building merge the background
    loop (_runtime_keys_sync_loop) already does automatically every
    RUNTIME_KEYS_TTL seconds - useful right after adding/changing a key in a
    sheet, so an admin doesn't have to wait for the next scheduled sync."""
    try:
        before = dict(CONFIG)
        synced_ok = _fetch_runtime_keys_now()
        changed_keys = {k: v for k, v in CONFIG.items() if k in SENSITIVE_KEYS and v and before.get(k) != v}
        masked_keys = {k: ("****" + v[-4:] if isinstance(v, str) and len(v) > 4 else "****")
                        for k, v in CONFIG.items() if k in SENSITIVE_KEYS and v}
        if not synced_ok:
            activity("API key sync failed to reach the central sheet and/or building sheet "
                     "(network issue) - showing whatever keys were already cached locally.", "error")
            return jsonify({"ok": False, "error": "Could not reach the central and/or building Keys "
                                                    "sheet - check your network connection and try again.",
                            "keys": masked_keys})
        activity(f"API keys synced: {', '.join(masked_keys.keys())}")
        return jsonify({"ok": True, "keys": masked_keys, "changed": list(changed_keys.keys())})
    except Exception as e:
        activity(f"Key sync error: {e}", "error")
        return jsonify({"ok": False, "error": str(e)})

@app.route("/api/admin/keys_status")
def api_admin_keys_status():
    key_names = {"psi_api_key": "PageSpeed API Key",
                "anthropic_api_key": "Anthropic (Claude) API Key (tried first, bulk-gated paid tier)",
                "gemini_api_key": "Gemini API Key",
                "groq_api_key": "Groq API Key", "openrouter_api_key": "OpenRouter API Key",
                "openai_api_key": "OpenAI API Key (bulk-gated paid tier)",
                "imgbb_api_key": "ImgBB API Key (ranking screenshot URLs)",
                "archive_org_access_key": "Archive.org S3 Access Key (Wayback fresh captures)",
                "archive_org_secret_key": "Archive.org S3 Secret Key (Wayback fresh captures)",
                "firecrawl_api_key1": "Firecrawl API Key 1 (primary, whole-site llms.txt for GEO)",
                **{f"firecrawl_api_key{n}": f"Firecrawl API Key {n} (fallback if Key {n-1} runs out of credits)"
                   for n in range(2, 100) if f"firecrawl_api_key{n}" in CONFIG},
                "indexing_api_url": "Submit for Indexing - VPS Service URL",
                "indexing_api_key": "Submit for Indexing - Shared API Key"}
    status = {}
    for k, label in key_names.items():
        val = CONFIG.get(k, "")
        if val:
            status[label] = "****" + val[-4:] if len(val) > 4 else "****"
        else:
            status[label] = ""
    projects = CONFIG.get("gsc_projects", [])
    proj_display = []
    for p in projects:
        name = p.get("name", "?")
        cid = p.get("client_id", "")
        masked_id = "****" + cid[-4:] if len(cid) > 4 else "****" if cid else ""
        proj_display.append({"name": name, "client_id": masked_id,
                             "properties": p.get("properties", "")})
    return jsonify({"keys": status, "gsc_projects": proj_display})

# --------------------------------------------------------------------------- #
# Submit for Indexing - proxies to the VPS-hosted service-account pool
# (vps_tools/indexing_service). The service account private keys never
# leave the VPS; this app only ever holds the shared secret used to call it.
# See vps_tools/indexing_service/README.md for what's actually running there.
# --------------------------------------------------------------------------- #
def _indexing_creds():
    url = (CONFIG.get("indexing_api_url") or "").strip().rstrip("/")
    key = (CONFIG.get("indexing_api_key") or "").strip()
    # The per-user daily quota is tracked against whoever is actually logged
    # into the app - no separate "enter your name" step, since the app
    # already knows who's using it.
    auth_result = auth.check_saved_auth()
    user = (auth_result.get("email") or "").strip().lower()
    return url, key, user

INDEXING_MAX_PER_REQUEST = 10
LIVE_TEST_MAX_PER_REQUEST = 20

def _check_url_live(u, timeout=10):
    """A dead/broken URL still costs one submission out of the shared daily
    quota if we send it anyway - confirm it actually returns 200 first.

    Sends a real browser User-Agent (_NORM_UA) - the default python-requests
    UA gets blocked outright (403) by some sites' bot protection (Cloudflare
    etc.), confirmed live on a real domain where EVERY url falsely skipped
    as "not 200" actually returns a real 200 to a normal GET.

    Falls back from HEAD to a real GET on ANY non-200 HEAD response, not just
    404/405 - a HEAD-specific block (403, or anything else) must not be
    trusted as "the URL is dead" when GET is the thing that actually
    determines indexability. The extra GET only costs something on a URL
    that's genuinely not live, which is the one case it's fine to spend it."""
    headers = {"User-Agent": _NORM_UA}
    try:
        r = http_requests.head(u, timeout=timeout, allow_redirects=True, headers=headers)
        if r.status_code != 200:
            r = http_requests.get(u, timeout=timeout, allow_redirects=True, stream=True, headers=headers)
        return r.status_code == 200
    except Exception:
        return False

def _prep_indexing_urls(raw_urls, max_per_request=INDEXING_MAX_PER_REQUEST):
    """Dedupe (order-preserving), cap to max_per_request, and drop
    anything that doesn't return a real 200 - each of those three things
    protects the shared daily quota from being wasted. Returns
    (urls_to_submit, skipped) where skipped is a list of {"url","message"}."""
    seen = set()
    deduped = []
    for u in raw_urls:
        if u not in seen:
            seen.add(u)
            deduped.append(u)
    dropped_dupes = len(raw_urls) - len(deduped)

    capped = deduped[:max_per_request]
    over_limit = deduped[max_per_request:]

    skipped = [{"url": u, "message": f"over_{max_per_request}_per_request_limit"} for u in over_limit]
    to_submit = []
    for u in capped:
        if _check_url_live(u):
            to_submit.append(u)
        else:
            skipped.append({"url": u, "message": "not_200_ok - skipped to avoid wasting quota"})
    return to_submit, skipped, dropped_dupes

@app.route("/api/indexing/status")
def api_indexing_status():
    url, key, user = _indexing_creds()
    if not url or not key:
        return jsonify({"error": "Submit for Indexing isn't configured yet - "
                                  "an admin needs to set the VPS URL/key in Admin Panel."}), 400
    if not user:
        return jsonify({"error": "Not logged in - log in to the app first."}), 400
    try:
        r = http_requests.get(f"{url}/status", params={"user": user},
                              headers={"X-Api-Key": key}, timeout=15)
        r.raise_for_status()
        return jsonify(r.json())
    except Exception as e:
        return jsonify({"error": f"Could not reach the indexing service: {e}"}), 502

def _submit_via_appscript(urls):
    """Middle-tier fallback: submit through the team's Apps Script (a separate
    OAuth-authorized project pool, never gsc-for-claude/gsc-tracker-2 - those
    already back the 86 GSC accounts' logins). Google's own infrastructure,
    not a VPS box, so it stays up even when the VPS is briefly unreachable.
    Returns a VPS-shaped {"success", "results", "submitted"} dict, or None if
    this tier isn't configured/reachable (caller falls through further)."""
    webapp_url = _gsc_webapp_url()
    appscript_key = (CONFIG.get("indexing_appscript_key") or "").strip()
    if not webapp_url or not appscript_key:
        return None
    try:
        r = http_requests.post(webapp_url, json={"action": "submit_indexing", "key": appscript_key, "urls": urls}, timeout=60)
        r.raise_for_status()
        data = r.json()
        if not data.get("success"):
            return None
        results = data.get("results") or []
        return {"success": True, "results": results, "submitted": sum(1 for x in results if x.get("ok"))}
    except Exception as e:
        logging.warning(f"Indexing Apps Script fallback failed: {e}")
        return None

def _log_indexing_results(user, tier, results):
    """Fire-and-forget audit log to the "IndexingLog" sheet tab - one row per
    URL, across all three tiers (VPS pool, Apps Script fallback, browser
    fallback), same pattern as the existing CrawlHistory log. Never blocks or
    fails the actual submit response - runs in a background thread."""
    def _send():
        try:
            webapp_url = _gsc_webapp_url()
            if not webapp_url or not results:
                return
            http_requests.post(webapp_url, json={"action": "log_indexing", "user": user, "tier": tier, "results": results}, timeout=15)
        except Exception as e:
            logging.warning(f"Indexing log sync failed (non-fatal): {e}")
    threading.Thread(target=_send, daemon=True).start()

@app.route("/api/indexing/check-domain")
def api_indexing_check_domain():
    """Instant (no network call) Owner-access hint for one or more domains,
    from the already-cached _gsc_mapping() (GSC_Config) - same local cache
    GSC Audit/Health Audit/the Request-Indexing fallback dropdown already
    use, refreshed in the background every GSC_MAPPING_TTL. Lets the
    frontend show "will this domain even work" immediately, in parallel with
    the slower per-URL liveness checks + the VPS/Apps Script submit round
    trip (which can take up to 120s) - instead of only finding out there's
    no Owner access after waiting through all of that.

    This mirrors the VPS indexing service's own get_domain_owner_map() rule
    exactly (Access Level must START WITH "owner" - "Full"/other levels
    don't count, confirmed in vps_tools/indexing_service/indexing_service.py)
    so the hint stays consistent with what actually happens when the real
    submission runs. It's advisory only, never blocks submission - GSC_Config
    not listing an Owner account doesn't rule out the VPS pool's own
    dedicated service accounts already having access some other way."""
    domains_param = (request.args.get("domains") or request.args.get("domain") or "").strip()
    raw_domains = [d.strip() for d in domains_param.split(",") if d.strip()]
    if not raw_domains:
        raw_domains = request.args.getlist("urls") or []
    domains = sorted({to_domain(d) for d in raw_domains if d})
    mapping = _gsc_mapping()
    out = {}
    for dom in domains:
        entry = mapping.get(dom.strip().lower()) or {}
        access_level = (entry.get("accessLevel") or "")
        out[dom] = {
            "has_owner_access": access_level.lower().startswith("owner"),
            "account": entry.get("email") or None,
            "access_level": access_level or None,
        }
    return jsonify({"domains": out})


@app.route("/api/indexing/submit", methods=["POST"])
def api_indexing_submit():
    if not _require_tool("indexing"):
        return jsonify({"error": "You don't have access to Submit for Indexing."}), 403
    url, key, user = _indexing_creds()
    if not user:
        return jsonify({"error": "Not logged in - log in to the app first."}), 400
    data = request.get_json(silent=True) or {}
    raw_urls = [u.strip() for u in (data.get("urls") or []) if u.strip()]
    if not raw_urls:
        return jsonify({"error": "No URLs provided."}), 400
    urls, skipped, dropped_dupes = _prep_indexing_urls(raw_urls)
    if not urls:
        return jsonify({"error": "None of the submitted URLs are usable.",
                        "results": skipped, "submitted": 0, "dropped_duplicates": dropped_dupes}), 200

    result, tier = None, None
    if url and key:
        try:
            # 120s, not 60s - the VPS's no-owner-access retry loop can cycle
            # through several pool accounts per URL before finding one with
            # access, and a 10-URL batch can legitimately take longer than
            # 60s. A spurious client-side timeout here (while the VPS is
            # actually still working, or already finished) falls through to
            # the Apps Script tier and re-submits the SAME URLs a second
            # time, wasting real Indexing API quota on both pools for
            # nothing - confirmed live in IndexingLog (a 10-URL batch that
            # succeeded via VPS was resubmitted via Apps Script ~30s later).
            r = http_requests.post(f"{url}/submit", json={"user": user, "urls": urls},
                                   headers={"X-Api-Key": key}, timeout=120)
            r.raise_for_status()
            result = r.json()
            tier = "vps"
        except Exception as e:
            logging.warning(f"Indexing VPS submit failed, trying Apps Script fallback: {e}")

    if result is None:
        result = _submit_via_appscript(urls)
        tier = "appscript" if result is not None else None

    if result is None:
        return jsonify({"error": "Could not reach the indexing service (VPS or Apps Script fallback)."}), 502

    result["results"] = skipped + (result.get("results") or [])
    result["dropped_duplicates"] = dropped_dupes
    activity(f"Submitted {result.get('submitted', 0)}/{len(raw_urls)} URL(s) for indexing "
             f"(user: {user}, {len(skipped)} skipped, {dropped_dupes} duplicate(s) dropped)")
    _log_indexing_results(user, tier, result["results"])
    return jsonify(result)

@app.route("/api/indexing/fallback-accounts")
def api_indexing_fallback_accounts():
    """Every email with a browser session, since this fallback only ever
    clicks the real Search Console UI's Request Indexing button in that live
    browser session - OAuth/API connection (has_refresh) is irrelevant here,
    unlike the GSC Audit routes that need it. If a ?domain= is supplied, also
    returns that domain's remaining Request-Indexing allowance for today
    (~10/day PER DOMAIN, tracked locally).

    Previously this filtered candidates down to OAuth-connected accounts
    FIRST, then checked for a session - confirmed real case:
    gorilla.organic's real access (GSC_Config: Full/domain, "Correct") is on
    searchconsoleanalyticsaccess9@gmail.com, which has a real active browser
    session but was never separately OAuth-connected (has_refresh=False) -
    so it was silently excluded from the dropdown entirely, which then
    defaulted to a different, OAuth-connected-but-no-real-access account and
    failed with "No property found". Also previously listed every connected
    account with a session in arbitrary order, with no signal for which one
    actually has GSC access to the target domain - confirmed real case:
    pestwildlifecontrolcompany.com failed the same way because the account
    picked in the dropdown (...access5@gmail.com) has no access to that
    domain at all, while another connected account (...access4@gmail.com)
    does, per GSC_Config's Access Level column. Now cross-references the
    same domain -> best-access-account mapping GSC Audit/Health Audit
    already use (_gsc_mapping(), backed by GSC_Config) and sorts/flags the
    one with real access to the front, so it's what the dropdown
    pre-selects."""
    try:
        sessions = gsc_audit.list_sessions()
        out = []
        seen = set()
        for s in sessions:
            for email in s.get("accounts", []):
                key = email.lower()
                if key in seen:
                    continue
                seen.add(key)
                out.append({"email": email, "session_id": s["id"]})
        resp = {"accounts": out}
        domain = to_domain(request.args.get("domain") or "")
        if domain:
            resp["domain"] = domain
            resp["domain_remaining"] = gsc_audit.indexing_fallback_remaining(domain)
            resp["live_test_remaining"] = gsc_audit.live_test_remaining(domain)
            best = (_gsc_mapping().get(domain.strip().lower()) or {})
            best_email = (best.get("email") or "").strip().lower()
            if best_email:
                match = next((x for x in out if x["email"].lower() == best_email), None)
                if match:
                    match["recommended"] = True
                    out.remove(match)
                    out.insert(0, match)
                else:
                    # The account GSC_Config says actually has access isn't
                    # connected with a browser session here yet - surface that
                    # instead of silently defaulting to an account with no access.
                    resp["recommended_missing"] = {"email": best.get("email"), "accessLevel": best.get("accessLevel")}
        return jsonify(resp)
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/indexing/fallback-submit", methods=["POST"])
def api_indexing_fallback_submit():
    """Submit leftover URLs via the real GSC UI's Request Indexing button,
    for whichever domain/account the caller picked (see
    /api/indexing/fallback-accounts for the available accounts)."""
    if not _require_tool("indexing"):
        return jsonify({"error": "You don't have access to Submit for Indexing."}), 403
    data = request.get_json(silent=True) or {}
    email = (data.get("email") or "").strip()
    session_id = (data.get("session_id") or "").strip()
    domain = to_domain(data.get("domain") or "")
    raw_urls = [u.strip() for u in (data.get("urls") or []) if u.strip()]
    if not (email and session_id and domain and raw_urls):
        return jsonify({"error": "email, session_id, domain and urls are all required."}), 400
    urls, skipped, dropped_dupes = _prep_indexing_urls(raw_urls)
    if not urls:
        return jsonify({"results": skipped, "submitted": 0, "dropped_duplicates": dropped_dupes})
    try:
        token = gsc_audit.get_access_token(email)
        property_url = gsc_audit.resolve_property(token, domain)
    except Exception as e:
        # This account may only have a browser session, never separately
        # OAuth-connected (get_access_token needs a real refresh token) -
        # confirmed real case: GSC_Config/_gsc_mapping() already says this
        # exact account has real "Full (domain)" access to this domain, but
        # the live sites.list API call above can't even run without OAuth.
        # A domain-property's property string is deterministic -
        # "sc-domain:<domain>", always, no ambiguity - so it can be derived
        # straight from GSC_Config instead of requiring OAuth just to look
        # up something already known. URL-prefix properties aren't handled
        # here (scheme/www variant isn't knowable without the live API), so
        # those still hit the original error.
        mapping = _gsc_mapping().get(domain.strip().lower()) or {}
        access_level = (mapping.get("accessLevel") or "")
        if mapping.get("email", "").lower() == email.lower() and "(domain)" in access_level:
            property_url = f"sc-domain:{domain}"
        else:
            return jsonify({"error": f"Could not resolve a GSC property for {domain} on {email}: {e}"}), 400

    def _log(msg):
        activity(f"[indexing fallback] {msg}")

    # Screenshots land under the same DOWNLOADS_DIR api_screenshot() already
    # searches by basename, so no new serving logic is needed - just build
    # the /api/screenshot/<name> URL from each capture's basename below.
    screenshot_dir = _domain_folder(domain, "indexing")
    results = gsc_audit.request_indexing_via_session(
        session_id, property_url, email, urls, domain=domain, log_fn=_log,
        screenshot_dir=screenshot_dir)
    for r in results:
        if r.get("screenshot"):
            r["screenshot_url"] = f"/api/screenshot/{os.path.basename(r['screenshot'])}"
            del r["screenshot"]
    results = skipped + results
    submitted = sum(1 for r in results if r["ok"])
    activity(f"GSC Request-Indexing fallback: {submitted}/{len(raw_urls)} submitted via {email} "
             f"({len(skipped)} skipped, {dropped_dupes} duplicate(s) dropped)")
    # Log against the actual logged-in app user, not the GSC account email
    # used to submit - that's what "which team member did this" means here.
    app_user = (auth.check_saved_auth().get("email") or "").strip().lower()
    _log_indexing_results(app_user or email, "browser", results)
    return jsonify({"results": results, "submitted": submitted, "dropped_duplicates": dropped_dupes})


# Async (background-thread) versions of the fallback submit - mirrors the
# Live Test start/status/stop pattern so the UI can show each URL result as
# it finishes rather than blocking until all URLs are done.

fallback_submit_state = {"status": "idle", "log": [], "results": [], "error_msg": "", "progress": "",
                          "domain": "", "email": "", "submitted": 0}
fallback_submit_lock = threading.Lock()
fallback_submit_stop = threading.Event()


def _run_fallback_submit(domain, email, session_id, property_url, urls, skipped, dropped_dupes, raw_count):
    """Background runner for GSC browser fallback submission - mirrors _run_live_test
    so the UI can poll real progress (each URL updates in place) instead of blocking
    on one long synchronous request with no feedback until everything finishes."""
    skipped_rows = [dict(**s) for s in skipped]
    with fallback_submit_lock:
        fallback_submit_state.update({
            "status": "running", "log": [], "error_msg": "",
            "progress": "Opening browser...", "domain": domain, "email": email, "submitted": 0,
            "results": skipped_rows + [
                {"url": u, "ok": None, "message": "pending"} for u in urls]})
    fallback_submit_stop.clear()
    activity(f"GSC Request-Indexing fallback started for {domain} ({len(urls)} URL(s), {len(skipped)} skipped)")

    def _log(msg):
        with fallback_submit_lock:
            fallback_submit_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            fallback_submit_state["progress"] = msg

    done_count = [0]

    def _on_result(r):
        if r.get("screenshot"):
            r["screenshot_url"] = f"/api/screenshot/{os.path.basename(r['screenshot'])}"
            del r["screenshot"]
        done_count[0] += 1
        with fallback_submit_lock:
            for row in fallback_submit_state["results"]:
                if row["url"] == r["url"] and row.get("message") == "pending":
                    row.update(r)
                    break
            else:
                fallback_submit_state["results"].append(r)
            if r.get("ok"):
                fallback_submit_state["submitted"] += 1
            fallback_submit_state["progress"] = f"Submitted {fallback_submit_state['submitted']}/{len(urls)}: {r['url']}"
        status_txt = "Submitted" if r.get("ok") else r.get("message", "failed")
        _log(f"  [{done_count[0]}/{len(urls)}] {r['url']} -> {status_txt}")

    screenshot_dir = _domain_folder(domain, "indexing")
    try:
        gsc_audit.request_indexing_via_session(
            session_id, property_url, email, urls, domain=domain, log_fn=_log,
            screenshot_dir=screenshot_dir, on_result=_on_result,
            stop_event=fallback_submit_stop)
    except Exception as e:
        with fallback_submit_lock:
            fallback_submit_state["error_msg"] = str(e)
        _log(f"Fallback submission error: {e}")

    with fallback_submit_lock:
        results = fallback_submit_state["results"]
        submitted = fallback_submit_state["submitted"]
        stopped = fallback_submit_stop.is_set()
        fallback_submit_state["status"] = "stopped" if stopped else "completed"
    app_user = (auth.check_saved_auth().get("email") or "").strip().lower()
    _log_indexing_results(app_user or email, "browser", results)
    activity(f"GSC Request-Indexing fallback: {submitted}/{raw_count} submitted via {email} "
             f"({len(skipped)} skipped, {dropped_dupes} duplicate(s) dropped)")
    if stopped:
        _log("Stopped by user.")
    else:
        _log(f"Completed -- {submitted}/{raw_count} submitted "
             f"({len(skipped)} skipped, {dropped_dupes} duplicate(s) dropped).")


@app.route("/api/indexing/fallback-submit/start", methods=["POST"])
def api_indexing_fallback_submit_start():
    """Async version of the GSC browser fallback submit - starts a background
    thread and returns immediately; poll /status for live per-URL updates."""
    if not _require_tool("indexing"):
        return jsonify({"error": "You don't have access to Submit for Indexing."}), 403
    with fallback_submit_lock:
        if fallback_submit_state["status"] == "running":
            return jsonify({"error": "A fallback submission is already in progress."}), 400
    data = request.get_json(silent=True) or {}
    email = (data.get("email") or "").strip()
    session_id = (data.get("session_id") or "").strip()
    domain = to_domain(data.get("domain") or "")
    raw_urls = [u.strip() for u in (data.get("urls") or []) if u.strip()]
    if not (email and session_id and domain and raw_urls):
        return jsonify({"error": "email, session_id, domain and urls are all required."}), 400
    urls, skipped, dropped_dupes = _prep_indexing_urls(raw_urls)
    if not urls:
        with fallback_submit_lock:
            fallback_submit_state.update({"status": "completed", "log": [], "error_msg": "",
                                           "progress": "", "domain": domain, "email": email,
                                           "submitted": 0, "results": skipped})
        return jsonify({"status": "started", "count": 0})
    try:
        token = gsc_audit.get_access_token(email)
        property_url = gsc_audit.resolve_property(token, domain)
    except Exception as e:
        mapping = _gsc_mapping().get(domain.strip().lower()) or {}
        access_level = (mapping.get("accessLevel") or "")
        if mapping.get("email", "").lower() == email.lower() and "(domain)" in access_level:
            property_url = f"sc-domain:{domain}"
        else:
            return jsonify({"error": f"Could not resolve a GSC property for {domain} on {email}: {e}"}), 400
    t = threading.Thread(target=_run_fallback_submit,
                          args=(domain, email, session_id, property_url, urls, skipped,
                                dropped_dupes, len(raw_urls)),
                          daemon=True)
    t.start()
    return jsonify({"status": "started", "count": len(urls)})


@app.route("/api/indexing/fallback-submit/status")
def api_indexing_fallback_submit_status():
    with fallback_submit_lock:
        results = fallback_submit_state["results"]
        return jsonify({
            "status": fallback_submit_state["status"],
            "log": fallback_submit_state["log"][-200:],
            "results": results,
            "submitted": fallback_submit_state["submitted"],
            "error_msg": fallback_submit_state["error_msg"],
            "progress": fallback_submit_state["progress"],
        })


@app.route("/api/indexing/fallback-submit/stop", methods=["POST"])
def api_indexing_fallback_submit_stop():
    fallback_submit_stop.set()
    return jsonify({"status": "stopping"})


livetest_state = {"status": "idle", "log": [], "results": [], "error_msg": "", "progress": "",
                   "domain": "", "email": ""}
livetest_lock = threading.Lock()
livetest_stop = threading.Event()


def _run_live_test(domain, email, session_id, property_url, urls, skipped, dropped_dupes, raw_count):
    """Background runner for Live Test - mirrors _run_wayback_submit's
    state/log/results pattern so the UI can poll real progress (and Stop a
    run in progress) instead of blocking on one long synchronous request
    with no feedback until everything finishes."""
    # skipped entries (from _prep_indexing_urls - over the per-request cap,
    # or failed the real 200 OK check) are already-finalized result dicts;
    # only the URLs actually about to be attempted get a "pending" row.
    skipped_rows = [dict(ok=False, indexable=None, reason="", **s) for s in skipped]
    with livetest_lock:
        livetest_state.update({"status": "running", "log": [], "error_msg": "",
                               "progress": "Starting...", "domain": domain, "email": email,
                               "results": skipped_rows + [
                                   {"url": u, "ok": None, "indexable": None, "reason": "",
                                    "message": "pending"} for u in urls]})
    livetest_stop.clear()
    activity(f"GSC Live Test started for {domain} ({len(urls)} URL(s), {len(skipped)} skipped up front)")

    def _log(msg):
        with livetest_lock:
            livetest_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            livetest_state["progress"] = msg

    tested = [0]

    def _on_result(r):
        if r.get("screenshot"):
            r["screenshot_url"] = f"/api/screenshot/{os.path.basename(r['screenshot'])}"
            del r["screenshot"]
        tested[0] += 1
        with livetest_lock:
            # Match by URL against the pre-allocated "pending" row so the
            # table updates in place instead of growing a second list.
            for row in livetest_state["results"]:
                if row["url"] == r["url"] and row["message"] == "pending":
                    row.update(r)
                    break
            else:
                livetest_state["results"].append(r)
            livetest_state["progress"] = f"Tested {tested[0]}/{len(urls)}: {r['url']}"
        verdict = "indexable" if r.get("indexable") is True else \
            (f"not indexable ({r.get('reason') or r.get('message')})" if r.get("indexable") is False
             else r.get("message", ""))
        _log(f"  [{tested[0]}/{len(urls)}] {r['url']} -> {verdict}")

    screenshot_dir = _domain_folder(domain, "livetest")
    try:
        gsc_audit.test_live_url_via_session(
            session_id, property_url, email, urls, domain=domain, log_fn=_log,
            screenshot_dir=screenshot_dir, stop_event=livetest_stop, on_result=_on_result)
    except Exception as e:
        with livetest_lock:
            livetest_state["error_msg"] = str(e)
        _log(f"Live test error: {e}")

    with livetest_lock:
        results = livetest_state["results"]
        indexable = sum(1 for r in results if r.get("indexable") is True)
        stopped = livetest_stop.is_set()
        livetest_state["status"] = "stopped" if stopped else "completed"
    # _log() acquires livetest_lock itself (it's also called from inside
    # gsc_audit.test_live_url_via_session, which doesn't hold the lock) - so
    # it must run AFTER the block above releases it, not inside it, or this
    # thread deadlocks trying to re-acquire a non-reentrant Lock it already
    # holds (confirmed live: a real run hung forever right here).
    if stopped:
        _log("Stopped by user.")
    else:
        _log(f"Completed -- {indexable}/{raw_count} indexable "
             f"({len(skipped)} skipped, {dropped_dupes} duplicate(s) dropped).")
    activity(f"GSC Live Test: {indexable}/{raw_count} indexable via {email} "
             f"({len(skipped)} skipped, {dropped_dupes} duplicate(s) dropped)")


@app.route("/api/indexing/live-test/start", methods=["POST"])
def api_indexing_live_test_start():
    """Click the real GSC UI's "Test Live URL" button for each URL - a
    separate action from Request Indexing: reports which pages are
    currently indexable and, for the ones that aren't, Google's own reason
    (blocked by robots.txt, 404, 5xx, redirect, noindex, etc.) instead of
    submitting anything for indexing. Uses the same GSC Browser Session /
    account-picker (/api/indexing/fallback-accounts) as the Request
    Indexing fallback above. Runs in a background thread (see
    /api/indexing/live-test/status and /stop) rather than blocking the
    request - a 20-URL batch at up to ~2min/URL can take 40+ minutes, and
    the old synchronous version gave no progress and no way to cancel."""
    if not _require_tool("indexing"):
        return jsonify({"error": "You don't have access to Submit for Indexing."}), 403
    with livetest_lock:
        if livetest_state["status"] == "running":
            return jsonify({"error": "A Live Test run is already in progress."}), 400
    data = request.get_json(silent=True) or {}
    email = (data.get("email") or "").strip()
    session_id = (data.get("session_id") or "").strip()
    domain = to_domain(data.get("domain") or "")
    raw_urls = [u.strip() for u in (data.get("urls") or []) if u.strip()]
    if not (email and session_id and domain and raw_urls):
        return jsonify({"error": "email, session_id, domain and urls are all required."}), 400
    urls, skipped, dropped_dupes = _prep_indexing_urls(raw_urls, max_per_request=LIVE_TEST_MAX_PER_REQUEST)
    if not urls:
        with livetest_lock:
            livetest_state.update({"status": "completed", "log": [], "error_msg": "", "progress": "",
                                   "domain": domain, "email": email, "results": skipped})
        return jsonify({"status": "started", "count": 0})
    try:
        token = gsc_audit.get_access_token(email)
        property_url = gsc_audit.resolve_property(token, domain)
    except Exception as e:
        mapping = _gsc_mapping().get(domain.strip().lower()) or {}
        access_level = (mapping.get("accessLevel") or "")
        if mapping.get("email", "").lower() == email.lower() and "(domain)" in access_level:
            property_url = f"sc-domain:{domain}"
        else:
            return jsonify({"error": f"Could not resolve a GSC property for {domain} on {email}: {e}"}), 400

    t = threading.Thread(target=_run_live_test,
                          args=(domain, email, session_id, property_url, urls, skipped,
                                dropped_dupes, len(raw_urls)),
                          daemon=True)
    t.start()
    return jsonify({"status": "started", "count": len(urls)})


@app.route("/api/indexing/live-test/status")
def api_indexing_live_test_status():
    with livetest_lock:
        results = livetest_state["results"]
        return jsonify({
            "status": livetest_state["status"],
            "log": livetest_state["log"][-200:],
            "results": results,
            "indexable": sum(1 for r in results if r.get("indexable") is True),
            "error_msg": livetest_state["error_msg"],
            "progress": livetest_state["progress"],
        })


@app.route("/api/indexing/live-test/stop", methods=["POST"])
def api_indexing_live_test_stop():
    livetest_stop.set()
    return jsonify({"status": "stopping"})

# --------------------------------------------------------------------------- #
# Bulk add-owner - superadmin only. Adds a new user (typically one of the
# Indexing API pool's service accounts) as Owner across every domain an
# existing agency account already has Owner access to - the only case this
# can work at all, since Google requires the granting account to already be
# an Owner. Kept separate from the regular Submit for Indexing tool (which
# stays available to the whole team) since granting Owner access is a
# materially more consequential, harder-to-reverse action.
# --------------------------------------------------------------------------- #
def _require_superadmin():
    auth_result = auth.check_saved_auth()
    return auth_result.get("role") == "superadmin"


def _require_tool(key):
    """Server-side enforcement of the Admin Panel's per-user Allowed Tools
    list - mirrors templates/index.html's applyToolFilter(), which only
    hides the sidebar tab client-side. UI hiding alone is cosmetic: a
    restricted user could still call the route directly (devtools/curl), so
    routes for tools that can be individually disabled per-user must also
    check this. Superadmin always passes, same as the frontend's
    admIsSuper() bypass."""
    auth_result = auth.check_saved_auth()
    if auth_result.get("role") == "superadmin":
        return True
    allowed = auth.get_allowed_tools()
    if not allowed:
        return True   # None/empty = all tools allowed
    if isinstance(allowed, str):
        allowed = allowed.split(",")
    allowed = [str(x).strip().lower() for x in allowed if str(x).strip()]
    return not allowed or "all" in allowed or key in allowed

@app.route("/api/admin/bulk-add-owner-preview")
def api_admin_bulk_add_owner_preview():
    if not _require_superadmin():
        return jsonify({"error": "Superadmin only."}), 403
    mapping = _gsc_mapping()
    owner_domains = sorted(
        d for d, info in mapping.items() if (info.get("accessLevel") or "").lower().startswith("owner")
    )
    return jsonify({"domains": owner_domains, "total": len(owner_domains)})

@app.route("/api/admin/bulk-add-owner", methods=["POST"])
def api_admin_bulk_add_owner():
    if not _require_superadmin():
        return jsonify({"error": "Superadmin only."}), 403
    data = request.get_json(silent=True) or {}
    new_user_email = (data.get("new_user_email") or "").strip()
    if not new_user_email:
        return jsonify({"error": "new_user_email is required."}), 400
    requested = data.get("domains")
    requested_set = {str(d).strip().lower() for d in requested} if requested else None

    mapping = _gsc_mapping()
    owner_domains = {
        d: info for d, info in mapping.items()
        if (info.get("accessLevel") or "").lower().startswith("owner")
        and (requested_set is None or d in requested_set)
    }
    if not owner_domains:
        return jsonify({"error": "No domains with an existing Owner-access account found."}), 400

    by_email = {}
    for d, info in owner_domains.items():
        by_email.setdefault(info.get("email", ""), []).append(d)

    sessions = gsc_audit.list_sessions()
    all_results = []

    def _log(msg):
        activity(f"[bulk add-owner] {msg}")

    for email, domains in by_email.items():
        sess = next((s for s in sessions if email.lower() in [a.lower() for a in s.get("accounts", [])]), None)
        if not sess:
            for d in domains:
                all_results.append({"domain": d, "ok": False, "message": f"no_browser_session_for_{email}"})
            continue
        try:
            token = gsc_audit.get_access_token(email)
        except Exception as e:
            for d in domains:
                all_results.append({"domain": d, "ok": False, "message": str(e)[:200]})
            continue
        property_urls, prop_to_domain = [], {}
        for d in domains:
            try:
                prop = gsc_audit.resolve_property(token, d)
                property_urls.append(prop)
                prop_to_domain[prop] = d
            except Exception as e:
                all_results.append({"domain": d, "ok": False, "message": str(e)[:200]})
        if not property_urls:
            continue
        results = gsc_audit.bulk_add_owner(sess["id"], property_urls, new_user_email, log_fn=_log)
        for r in results:
            all_results.append({"domain": prop_to_domain.get(r["property"], r["property"]),
                                "ok": r["ok"], "message": r["message"]})

    submitted = sum(1 for r in all_results if r["ok"])
    activity(f"Bulk add-owner: {submitted}/{len(all_results)} propert{'y' if len(all_results)==1 else 'ies'} "
             f"got {new_user_email} added")
    return jsonify({"results": all_results, "submitted": submitted, "total": len(all_results)})

# --------------------------------------------------------------------------- #
# Admin user management - proxies to central_gateway_apps_script.js (the live
# multi-tenant backend: a central "users" sheet for super admins + one users sheet
# per building, roles user/admin/superadmin). Every call is authorized as WHOEVER
# IS ALREADY LOGGED INTO THE EXE AS AN ADMIN, using their own email+password
# (already saved locally for periodic re-validation). No shared admin_key - a
# single bypass secret shared across every admin is a materially weaker model
# than per-account credentials, and this app's admin_key had already leaked once.
# --------------------------------------------------------------------------- #
def _admin_auth_params():
    """{'admin_email':..., 'admin_password':...} for the locally-logged-in admin,
    or None if no admin is logged in on this device."""
    email, password = auth.get_admin_credentials()
    if email:
        return {"admin_email": email, "admin_password": password}
    return None

def _admin_call(action, **params):
    auth_params = _admin_auth_params()
    if auth_params is None:
        return {"error": "You're not logged in as an approved admin on this device."}
    return auth._api_call({"action": action, **auth_params, **params})

@app.route("/api/admin/users")
def api_admin_users():
    return jsonify(_admin_call("admin_list"))

@app.route("/api/admin/report-log")
def api_admin_report_log():
    """Superadmin-only view of every desktop install's report-generation
    activity - who ran which report, for which domain, in what format,
    completed or failed, how long it took. _require_superadmin() gates this
    route itself (same as every other admin_* route); the gateway's own
    get_report_log action ALSO checks role === 'superadmin' server-side
    (never trust a client-side-only gate for another user's data)."""
    if not _require_superadmin():
        return jsonify({"error": "Superadmin only."}), 403
    return jsonify(_admin_call(
        "get_report_log",
        limit=request.args.get("limit", "500"),
        filter_email=request.args.get("email", ""),
        filter_tool=request.args.get("tool", ""),
        filter_domain=request.args.get("domain", ""),
        filter_status=request.args.get("status", ""),
    ))

@app.route("/api/admin/buildings")
def api_admin_buildings():
    return jsonify(_admin_call("buildings_list"))

@app.route("/api/admin/proxies")
def api_admin_proxies():
    """Admin/superadmin-only viewer for the shared proxy pool. This is the ONLY
    place in the exe's UI that ever renders these passwords - regular users never
    reach this route (no menu entry, and the backend still gates it via admin
    credentials regardless)."""
    return jsonify(_admin_call("proxies_list"))

@app.route("/api/admin/save_proxy", methods=["POST"])
def api_admin_save_proxy():
    data = request.get_json(silent=True) or {}
    result = _admin_call(
        "proxies_upsert",
        type=(data.get("type") or "http").strip(),
        host=(data.get("host") or "").strip(),
        port=(data.get("port") or "").strip(),
        user=(data.get("user") or "").strip(),
        **{"pass": (data.get("pass") or "").strip()},
        region=(data.get("region") or "").strip(),
        active=data.get("active", True),
        notes=(data.get("notes") or "").strip(),
        orig_host=(data.get("orig_host") or "").strip(),
        orig_port=(data.get("orig_port") or "").strip(),
    )
    if result.get("success"):
        activity(f"Admin saved shared proxy: {data.get('host')}:{data.get('port')}")
        with _shared_proxies_lock:
            _shared_proxies_cache["ts"] = 0   # force a fresh fetch next use
    return jsonify(result)

@app.route("/api/admin/delete_proxy", methods=["POST"])
def api_admin_delete_proxy():
    data = request.get_json(silent=True) or {}
    result = _admin_call("proxies_delete", host=(data.get("host") or "").strip(),
                          port=(data.get("port") or "").strip())
    if result.get("success"):
        activity(f"Admin removed shared proxy: {data.get('host')}:{data.get('port')}")
        with _shared_proxies_lock:
            _shared_proxies_cache["ts"] = 0
    return jsonify(result)

@app.route("/api/admin/bulk_save_proxies", methods=["POST"])
def api_admin_bulk_save_proxies():
    """Bulk-paste add path: one upsert call per proxy line, all sharing the same
    Title/Region + Type entered once above the textarea. Reuses the existing
    single-proxy `proxies_upsert` gateway action (no gateway change needed) -
    just calls it N times server-side so the browser only makes one round trip."""
    if _admin_auth_params() is None:
        return jsonify({"error": "You're not logged in as an approved admin on this device."})
    data = request.get_json(silent=True) or {}
    proxies = data.get("proxies") or []
    if not isinstance(proxies, list) or not proxies:
        return jsonify({"error": "No proxies provided"})
    if len(proxies) > 500:
        return jsonify({"error": "Too many proxies in one paste (max 500) - split into smaller batches"})
    created = 0
    updated = 0
    errors = []
    for p in proxies:
        host = (p.get("host") or "").strip()
        port = (p.get("port") or "").strip()
        if not host or not port:
            errors.append({"line": p.get("_line", ""), "error": "Missing host or port"})
            continue
        result = _admin_call(
            "proxies_upsert",
            type=(p.get("type") or "http").strip(),
            host=host,
            port=port,
            user=(p.get("user") or "").strip(),
            **{"pass": (p.get("pass") or "").strip()},
            region=(p.get("region") or "").strip(),
            active=p.get("active", True),
            notes=(p.get("notes") or "").strip(),
        )
        if result.get("error"):
            errors.append({"line": p.get("_line", f"{host}:{port}"), "error": result["error"]})
        elif result.get("mode") == "updated":
            updated += 1
        else:
            created += 1
    if created or updated:
        activity(f"Admin bulk-added shared proxies: {created} created, {updated} updated"
                  + (f", {len(errors)} failed" if errors else ""))
        with _shared_proxies_lock:
            _shared_proxies_cache["ts"] = 0
    return jsonify({"success": True, "created": created, "updated": updated,
                     "failed": len(errors), "errors": errors})

def _check_one_proxy(p):
    """Live health-check for a single proxy: routes a real HTTPS request through it
    to an IP-echo endpoint, proving it actually forwards traffic (not just that the
    port is open) and revealing the exit IP so a mismatch can be spotted."""
    from urllib.parse import quote as _quote
    proxy_type = (p.get("type") or "http").strip().lower()
    host = (p.get("host") or "").strip()
    port = str(p.get("port") or "").strip()
    user = p.get("user") or ""
    pw = p.get("pass") or ""
    out = {"host": host, "port": port, "user": user, "type": proxy_type,
           "status": "failed", "response_ms": None, "exit_ip": None, "error": None}
    if not host or not port:
        out["error"] = "Missing host/port"
        return out
    # socks5h resolves the target hostname on the proxy side (not locally), which is
    # the correct behavior for a real proxy check - matches how engine.ProxyPool's
    # proxies are actually used for outbound requests elsewhere in this app.
    scheme = "socks5h" if proxy_type == "socks5" else "http"
    auth_part = f"{_quote(user, safe='')}:{_quote(pw, safe='')}@" if (user or pw) else ""
    proxy_url = f"{scheme}://{auth_part}{host}:{port}"
    proxies = {"http": proxy_url, "https": proxy_url}
    start = time.time()
    try:
        resp = http_requests.get("https://api.ipify.org?format=json", proxies=proxies,
                                  timeout=12, headers={"User-Agent": "Mozilla/5.0"})
        elapsed_ms = int((time.time() - start) * 1000)
        if resp.status_code == 200:
            try:
                exit_ip = resp.json().get("ip")
            except Exception:
                exit_ip = (resp.text or "").strip()[:64]
            out.update(status="working", response_ms=elapsed_ms, exit_ip=exit_ip or None)
        else:
            out.update(status="failed", response_ms=elapsed_ms, error=f"HTTP {resp.status_code} from target")
    except http_requests.exceptions.ProxyError as e:
        out["error"] = "Proxy error: " + str(e)[:180]
    except http_requests.exceptions.ConnectTimeout:
        out["error"] = "Connection to proxy timed out"
    except http_requests.exceptions.ReadTimeout:
        out["error"] = "Proxy accepted connection but response timed out"
    except http_requests.exceptions.ConnectionError as e:
        out["error"] = "Connection failed: " + str(e)[:180]
    except Exception as e:
        out["error"] = str(e)[:180]
    return out

@app.route("/api/admin/check_proxies", methods=["POST"])
def api_admin_check_proxies():
    """Live health-check for a region group (or any list of proxies the caller sends).
    Admin/superadmin only - same gate as the other admin proxy routes. Each proxy is
    tested concurrently via a real outbound request (see _check_one_proxy)."""
    if _admin_auth_params() is None:
        return jsonify({"error": "You're not logged in as an approved admin on this device."})
    data = request.get_json(silent=True) or {}
    proxies = data.get("proxies") or []
    if not isinstance(proxies, list) or not proxies:
        return jsonify({"error": "No proxies provided"})
    proxies = proxies[:100]  # sane cap on one check batch
    import concurrent.futures
    results = []
    with concurrent.futures.ThreadPoolExecutor(max_workers=min(10, len(proxies))) as pool:
        for r in pool.map(_check_one_proxy, proxies):
            results.append(r)
    working = sum(1 for r in results if r["status"] == "working")
    total = len(results)
    times = [r["response_ms"] for r in results if r.get("response_ms") is not None]
    activity(f"Admin checked {total} shared prox{'y' if total == 1 else 'ies'}: "
             f"{working} working, {total - working} failed")
    return jsonify({
        "results": results,
        "total": total,
        "working": working,
        "failed": total - working,
        "success_rate": round(working / total * 100, 1) if total else 0,
        "avg_response_ms": int(sum(times) / len(times)) if times else None,
    })

@app.route("/api/admin/save_building", methods=["POST"])
def api_admin_save_building():
    data = request.get_json(silent=True) or {}
    result = _admin_call(
        "buildings_upsert",
        building=(data.get("building") or "").strip(),
        building_sheet_id=(data.get("building_sheet_id") or "").strip(),
        gsc_script_url=(data.get("gsc_script_url") or "").strip(),
        allowed_ips=(data.get("allowed_ips") or "").strip(),
        admin_emails=(data.get("admin_emails") or "").strip(),
    )
    if result.get("success"):
        activity(f"Admin saved building: {data.get('building')}")
    return jsonify(result)

@app.route("/api/admin/office_ips")
def api_admin_office_ips():
    """Read the allowed office IPs for the logged-in admin's building (a superadmin
    may pass ?building= to target any). A login from one of these IPs skips the
    device-ID check for that building (the account must still be Approved)."""
    return jsonify(_admin_call("building_ips_get",
                               building=(request.args.get("building") or "").strip()))

@app.route("/api/admin/save_office_ips", methods=["POST"])
def api_admin_save_office_ips():
    data = request.get_json(silent=True) or {}
    result = _admin_call("building_ips_set",
                         allowed_ips=(data.get("allowed_ips") or "").strip(),
                         building=(data.get("building") or "").strip())
    if result.get("success"):
        activity(f"Admin saved office IPs for building: {result.get('building', '')}")
    return jsonify(result)

@app.route("/api/admin/bulk_add_users", methods=["POST"])
def api_admin_bulk_add_users():
    """Add many users at once (one 'admin_upsert' call per row) - each row is
    {email, password, name, mac, role, building, notes}. Building-admin callers are
    always forced into their own building by the backend regardless of what's sent,
    same as the single-user path; a superadmin can target any building per row."""
    data = request.get_json(silent=True) or {}
    rows = data.get("rows") or []
    if not isinstance(rows, list) or not rows:
        return jsonify({"error": "No rows provided"})
    results = []
    for row in rows:
        email = (row.get("email") or "").strip()
        if not email:
            results.append({"email": "", "error": "Missing email"})
            continue
        upsert_params = {
            "email": email,
            "name": (row.get("name") or "").strip(),
            "role": (row.get("role") or "").strip(),
            "building": (row.get("building") or "").strip(),
            "approved": bool(row.get("approved", True)),
        }
        if row.get("password"):
            upsert_params["password"] = row["password"]
        if row.get("mac"):
            upsert_params["device"] = row["mac"]
        if row.get("notes"):
            upsert_params["notes"] = row["notes"]
        r = _admin_call("admin_upsert", **upsert_params)
        r["email"] = email
        results.append(r)
    ok_count = sum(1 for r in results if r.get("success"))
    activity(f"Admin bulk-added {ok_count}/{len(rows)} user(s)")
    return jsonify({"results": results, "ok_count": ok_count, "total": len(rows)})

@app.route("/api/admin/add_user", methods=["POST"])
def api_admin_add_user():
    """Create OR edit a user (admin_upsert decides by whether the email already
    exists) - matches the reference admin panel's single save-user action."""
    data = request.get_json(silent=True) or {}
    upsert_params = {
        "email": (data.get("email") or "").strip(),
        "name": (data.get("name") or "").strip(),
        "notes": (data.get("notes") or "").strip(),
        "device": (data.get("mac") or data.get("device") or "").strip(),
        "role": (data.get("role") or "").strip(),
        "building": (data.get("building") or "").strip(),
        "approved": bool(data.get("approved", True)),
    }
    if data.get("password"):
        upsert_params["password"] = data["password"]
    if data.get("clear_mac"):
        upsert_params["clear_mac"] = True
    if "formats" in data:
        upsert_params["formats"] = data.get("formats") or ""
    if "tools" in data:
        upsert_params["tools"] = data.get("tools") or ""
    result = _admin_call("admin_upsert", **upsert_params)
    if result.get("success"):
        activity(f"Admin {result.get('mode', 'saved')} user: {upsert_params['email']}")
    return jsonify(result)

@app.route("/api/admin/approve_user", methods=["POST"])
def api_admin_approve_user():
    data = request.get_json(silent=True) or {}
    email = (data.get("email") or "").strip()
    result = _admin_call("admin_approve", email=email)
    if result.get("success") or result.get("status") == "approved":
        activity(f"Admin approved user: {email}")
    return jsonify(result)

@app.route("/api/admin/reject_user", methods=["POST"])
def api_admin_reject_user():
    data = request.get_json(silent=True) or {}
    email = (data.get("email") or "").strip()
    result = _admin_call("admin_reject", email=email)
    if result.get("success") or result.get("status") == "rejected":
        activity(f"Admin rejected user: {email}")
    return jsonify(result)

@app.route("/api/admin/change_password", methods=["POST"])
def api_admin_change_password():
    """No separate admin_change_password action on the live backend - folded into
    admin_upsert (only the password field changes, every other field is preserved
    when omitted)."""
    data = request.get_json(silent=True) or {}
    email = (data.get("email") or "").strip()
    result = _admin_call("admin_upsert", email=email, password=data.get("new_password") or "")
    if result.get("success"):
        activity(f"Admin changed password for: {email}")
    return jsonify(result)

@app.route("/api/admin/update_mac", methods=["POST"])
def api_admin_update_mac():
    """Same fold-into-upsert approach as change_password above."""
    data = request.get_json(silent=True) or {}
    email = (data.get("email") or "").strip()
    mac = (data.get("mac") or "").strip()
    kwargs = {"clear_mac": True} if not mac else {"device": mac}
    result = _admin_call("admin_upsert", email=email, **kwargs)
    if result.get("success"):
        activity(f"Admin updated Device ID for: {email}")
    return jsonify(result)

@app.route("/api/admin/remove_user", methods=["POST"])
def api_admin_remove_user():
    data = request.get_json(silent=True) or {}
    email = (data.get("email") or "").strip()
    result = _admin_call("admin_delete", email=email)
    if result.get("success") or result.get("status") == "deleted":
        activity(f"Admin removed user: {email}")
    return jsonify(result)

@app.route("/api/gsc/projects")
def api_gsc_projects():
    projects = CONFIG.get("gsc_projects", [])
    return jsonify([{"name": p.get("name", ""), "properties": p.get("properties", "")}
                    for p in projects])

_gsc_account_props_cache = {}
GSC_ACCOUNT_PROPS_TTL = 300   # a connected account's property list rarely changes
                               # mid-session - avoids a live token refresh + API call
                               # per connected account on every domain checked in the UI


def _gsc_account_properties(email):
    cached = _gsc_account_props_cache.get(email)
    if cached and (time.time() - cached[0]) < GSC_ACCOUNT_PROPS_TTL:
        return cached[1]
    token = gsc_audit.get_access_token(email)
    props = gsc_audit.list_properties(token)
    _gsc_account_props_cache[email] = (time.time(), props)
    return props


@app.route("/api/gsc/check-for-domain")
def api_gsc_check_for_domain():
    """Check if GSC is connected locally for a domain; if not, check sheet mapping."""
    domain = request.args.get("domain", "").strip().lower().replace("www.", "")
    if not domain:
        return jsonify({"error": "No domain"})
    accounts = gsc_audit.list_accounts()
    connected = [a for a in accounts if a.get("has_refresh")]
    for acct in connected:
        try:
            props = _gsc_account_properties(acct["email"])
            for p in props:
                site = (p.get("siteUrl") or "").lower()
                if domain in site:
                    return jsonify({"connected": True, "email": acct["email"],
                                    "property": p.get("siteUrl"),
                                    "permission": p.get("permissionLevel", "")})
        except Exception:
            continue
    webapp_url = _gsc_webapp_url()
    if webapp_url:
        try:
            mapping = _gsc_mapping()
            info = mapping.get(domain)
            if info:
                return jsonify({"connected": False,
                    "available": True,
                    "email": info.get("email", ""),
                    "accountKey": info.get("accountKey", ""),
                    "accessLevel": info.get("accessLevel", ""),
                    "message": f"Domain found in GSC account {info.get('email', '')}. "
                               f"Connect this account to include GSC screenshots in reports."})
        except Exception:
            pass
    return jsonify({"connected": False, "available": False,
                    "message": "No GSC account found for this domain. Connect a Google account with GSC access to include screenshots."})


@app.route("/api/gsc/domain-check")
def api_gsc_domain_check():
    """Check which GSC account owns a domain via the cached Apps Script mapping."""
    domain = request.args.get("domain", "").strip().lower().replace("www.", "")
    if not domain:
        return jsonify({"error": "No domain"})
    webapp_url = _gsc_webapp_url()
    if not webapp_url:
        return jsonify({"found": False, "reason": "Apps Script URL not configured"})
    try:
        mapping = _gsc_mapping()
        info = mapping.get(domain)
        if info:
            return jsonify({
                "found": True,
                "domain": domain,
                "email": info.get("email", ""),
                "accountKey": info.get("accountKey", ""),
                "accessLevel": info.get("accessLevel", ""),
                "connected": True
            })
        return jsonify({"found": False, "domain": domain, "reason": "Domain not in GSC config"})
    except Exception as e:
        return jsonify({"found": False, "error": str(e)})

# --------------------------------------------------------------------------- #
# GSC URL Inspect Report
# --------------------------------------------------------------------------- #
_gsc_inspect_jobs = {}   # job_id -> {"status", "log", "result", "thread"}

def _gsc_inspect_worker(job_id, session_id, property_url, email, urls, out_dir, browser_pref):
    import threading
    import scripts.gsc_url_inspect_report as _ir
    _gsc_inspect_jobs[job_id]["status"] = "running"
    log_lines = _gsc_inspect_jobs[job_id]["log"]
    def _log(msg):
        log_lines.append(str(msg))
    try:
        result = _ir.run_gsc_url_inspect(
            session_id=session_id,
            property_url=property_url,
            email=email,
            urls=urls,
            out_dir=out_dir,
            browser_pref=browser_pref,
            log_fn=_log,
        )
        _gsc_inspect_jobs[job_id]["result"] = result
        _gsc_inspect_jobs[job_id]["status"] = "done"
    except Exception as e:
        _gsc_inspect_jobs[job_id]["result"] = {"error": str(e)}
        _gsc_inspect_jobs[job_id]["status"] = "error"

@app.route("/api/gsc/url-inspect/start", methods=["POST"])
def api_gsc_url_inspect_start():
    import threading, uuid, re as _re2, urllib.parse
    data = request.get_json(force=True) or {}
    raw_urls = data.get("urls", "")
    browser_pref = data.get("browser_pref", CONFIG.get("browser_pref", "edge"))
    if isinstance(raw_urls, str):
        urls = [u.strip() for u in _re2.split(r"[\r\n]+", raw_urls) if u.strip().startswith("http")]
    else:
        urls = [u for u in raw_urls if isinstance(u, str) and u.strip()]
    if not urls:
        return jsonify({"error": "Paste at least one URL"})

    # Auto-detect property + session from the first URL's domain via GSC mapping
    first_domain = urllib.parse.urlparse(urls[0]).netloc.lower().replace("www.", "")
    mapping_entry = _gsc_mapping().get(first_domain) or {}
    email = mapping_entry.get("email", "")
    property_url = mapping_entry.get("property_url", "") or f"https://{first_domain}/"

    # Allow manual overrides from request (if caller supplies them)
    session_id = data.get("session_id", "").strip()
    if data.get("property_url", "").strip():
        property_url = data["property_url"].strip()
    if data.get("email", "").strip():
        email = data["email"].strip()

    # Resolve session from email if not supplied
    if not session_id and email:
        session = gsc_audit.find_session_for_email(email)
        if session:
            session_id = session["id"]
    if not session_id:
        return jsonify({"error": f"No GSC browser session found for this domain ({first_domain}). "
                                  f"Go to Google Accounts tab, connect the account that owns this property, then try again."})

    job_id = str(uuid.uuid4())[:8]
    out_dir = os.path.join(DOWNLOADS_DIR, f"gsc_inspect_{job_id}")
    os.makedirs(out_dir, exist_ok=True)
    _gsc_inspect_jobs[job_id] = {"status": "starting", "log": [], "result": None,
                                  "session_id": session_id, "property_url": property_url, "email": email}
    t = threading.Thread(
        target=_gsc_inspect_worker,
        args=(job_id, session_id, property_url, email, urls, out_dir, browser_pref),
        daemon=True,
    )
    t.start()
    _gsc_inspect_jobs[job_id]["thread"] = t
    return jsonify({"job_id": job_id, "email": email, "property_url": property_url})

@app.route("/api/gsc/url-inspect/status")
def api_gsc_url_inspect_status():
    job_id = request.args.get("job_id", "")
    job = _gsc_inspect_jobs.get(job_id)
    if not job:
        return jsonify({"error": "unknown job"})
    result = job.get("result") or {}
    return jsonify({
        "status": job["status"],
        "log": job["log"][-30:],
        "results": result.get("results", []),
        "has_zip": bool(result.get("zip_path")),
        "has_docx": bool(result.get("docx_path")),
        "error": result.get("error"),
    })

@app.route("/api/gsc/url-inspect/download")
def api_gsc_url_inspect_download():
    job_id = request.args.get("job_id", "")
    fmt = request.args.get("fmt", "docx")
    job = _gsc_inspect_jobs.get(job_id)
    if not job or job["status"] != "done":
        return jsonify({"error": "not ready"})
    result = job.get("result") or {}
    if fmt == "zip":
        path = result.get("zip_path")
        mime = "application/zip"
        name = "gsc_url_inspect_screenshots.zip"
    else:
        path = result.get("docx_path")
        mime = "application/vnd.openxmlformats-officedocument.wordprocessingml.document"
        name = "gsc_url_inspect_report.docx"
    if not path or not os.path.exists(path):
        return jsonify({"error": "file not found"})
    return send_file(path, as_attachment=True, download_name=name, mimetype=mime)

# --------------------------------------------------------------------------- #
# Crawl Tracker - proxy to Apps Script Web App
# --------------------------------------------------------------------------- #
def _looks_like_quota_or_auth_error(msg):
    """True for the shared Apps Script account's daily UrlFetchApp quota
    running out, or its OAuth access failing - both cases where a domain the
    account genuinely has access to can still be checked via a DIFFERENT
    route (this app's own locally-connected GSC account), rather than a
    permanent reason like the domain not being in the master list at all."""
    m = (msg or "").lower()
    return ("too many times for one day" in m) or ("not authorised" in m) or ("not authorized" in m)


def _crawl_inspect_via_local_gsc(url, domain):
    """Falls back to a DIRECT Search Console API call using one of THIS APP's
    own locally-connected GSC accounts (the same OAuth connection GSC Audit/
    Health Audit use) - completely separate from the shared Apps Script's
    account-key system and its daily UrlFetchApp quota. So a domain doesn't
    have to fail outright just because the shared quota ran out, as long as
    the current user has connected a GSC account with access to it (GSC
    Audit tab -> Connect Google Account). Returns None if no locally-
    connected account has access to this domain - caller then shows a clear
    "connect a GSC account" message instead of a raw Apps Script error."""
    if not domain:
        return None
    try:
        accounts = gsc_audit.list_accounts()
    except Exception:
        return None
    for acct in [a for a in accounts if a.get("has_refresh")]:
        try:
            token = gsc_audit.get_access_token(acct["email"])
            property_url = gsc_audit.resolve_property(token, domain)
            result = gsc_audit.inspect_url(token, property_url, url)
            idx = result.get("indexStatusResult", {})
            crawl_time = idx.get("lastCrawlTime")
            coverage = idx.get("coverageState")
            verdict = idx.get("verdict")
            if not crawl_time:
                last_crawl_date = "Never Crawled"
                index_status = coverage or (f"verdict {verdict}" if verdict else "no crawl data")
            else:
                last_crawl_date = datetime.fromisoformat(crawl_time.replace("Z", "+00:00")).strftime("%d %b %Y")
                index_status = coverage or "Unknown"
            return {"success": True, "url": url, "domain": domain, "accountKey": "",
                    "lastCrawlDate": last_crawl_date, "indexStatus": index_status,
                    "property": property_url, "via": "local_gsc"}
        except Exception:
            continue  # this locally-connected account doesn't have access to this domain - try the next one
    return None


def _crawl_apps_script_post(webapp_url, payload, timeout=180, retries=1):
    """POST to the Apps Script web app the same way the known-working
    last-gsc-crawl-date-check frontend does: Content-Type: text/plain
    (requests.post(json=...) sends application/json instead, which some
    doPost(e) handlers branch on) and a generous timeout - that frontend
    uses no timeout at all, since the URL Inspection API can genuinely take
    well over 30-60s per URL. One retry on Timeout OR ConnectionError
    (SSLError is a ConnectionError subclass in requests) - confirmed live:
    script.googleusercontent.com (the Apps Script Web App response proxy)
    can drop the connection mid-response with an SSLEOFError, which is a
    transient gateway hiccup, not a hard failure, same as a plain timeout."""
    import json as _json
    body = _json.dumps(payload).encode("utf-8")
    headers = {"Content-Type": "text/plain;charset=utf-8"}
    last_err = None
    for attempt in range(retries + 1):
        try:
            return http_requests.post(webapp_url, data=body, headers=headers, timeout=timeout)
        except (http_requests.exceptions.Timeout, http_requests.exceptions.ConnectionError) as e:
            last_err = e
            continue
        except Exception as e:
            last_err = e
            break
    raise last_err


def _parse_apps_script_json(resp):
    """Parses a response from the GSC Apps Script backend, turning the real
    failure modes we've actually hit into a message someone can act on,
    instead of the raw resp.json() JSONDecodeError ("Expecting value: line 1
    column 1 (char 0)") that tells a user nothing - confirmed real case: the
    script lost its OAuth authorization after an edit added/changed a scope,
    and every call got an HTML "needs your permission"/login-wall page back
    (HTTP 403) instead of JSON, with no indication anywhere of what to do."""
    try:
        return resp.json()
    except ValueError:
        pass
    snippet = (resp.text or "")[:800]
    low = snippet.lower()
    if "review permissions" in low or "needs your permission" in low or "accounts.google.com" in low:
        raise RuntimeError(
            "The GSC backend (Google Apps Script) needs to be re-authorized by its owner "
            "account before this will work. Open the Web app URL directly in a browser "
            "while logged in as the script's owner account, click 'Review Permissions' -> "
            "'Advanced' -> 'Go to ... (unsafe)' -> 'Allow', then try again here."
        )
    if "<html" in low or "<!doctype html" in low:
        raise RuntimeError(
            f"The GSC backend returned a web page instead of real data (HTTP {resp.status_code}) "
            "- it may be temporarily down, or the Apps Script deployment/URL has changed."
        )
    raise RuntimeError(f"The GSC backend returned an unreadable response (HTTP {resp.status_code}): {snippet[:200]!r}")


@app.route("/api/crawl/validate", methods=["POST"])
def api_crawl_validate():
    if not _require_tool("crawl"):
        return jsonify({"error": "You don't have access to the Crawl Tracker tool."}), 403
    webapp_url = _gsc_webapp_url()
    if not webapp_url:
        return jsonify({"error": "GSC accounts not configured. Set Apps Script URL in Admin."}), 400
    data = request.get_json(silent=True) or {}
    user = (auth.check_saved_auth().get("email") or "").strip().lower()
    try:
        resp = _crawl_apps_script_post(webapp_url, {"action": "validate_batch", "urls": data.get("urls", []), "user": user})
        result = _parse_apps_script_json(resp)
        # An item marked not-ready here because the shared account's quota/
        # auth failed (not a permanent reason like "domain not in master
        # list") still deserves a real attempt, not an instant "Skipped" -
        # flip it back to ready so the frontend sends it to /api/crawl/
        # inspect, which will retry via this app's own locally-connected GSC
        # account if one has access to the domain (falls straight back to
        # the original error there if not).
        for item in (result.get("items") or []):
            if not item.get("ready") and _looks_like_quota_or_auth_error(item.get("error", "")):
                item["ready"] = True
                item["quotaFallbackPending"] = True
        if result.get("items"):
            result["readyCount"] = sum(1 for i in result["items"] if i.get("ready"))
        return jsonify(result)
    except http_requests.exceptions.Timeout:
        return jsonify({"error": "The Google Sheet is taking too long to respond. Please try again."}), 504
    except Exception as e:
        return jsonify({"error": str(e)}), 500

@app.route("/api/crawl/inspect", methods=["POST"])
def api_crawl_inspect():
    webapp_url = _gsc_webapp_url()
    if not webapp_url:
        return jsonify({"error": "GSC accounts not configured. Set Apps Script URL in Admin."}), 400
    data = request.get_json(silent=True) or {}
    url = data.get("url", "")
    domain = data.get("domain", "")
    try:
        resp = _crawl_apps_script_post(webapp_url, {
            "action": "inspect_single",
            "url": url,
            "domain": domain,
            "accountKey": data.get("accountKey", ""),
            "batchId": data.get("batchId", "")
        })
        result = _parse_apps_script_json(resp)
        if not result.get("success") and _looks_like_quota_or_auth_error(result.get("error", "")):
            fallback = _crawl_inspect_via_local_gsc(url, domain)
            if fallback is not None:
                return jsonify(fallback)
            result["error"] = (
                (result.get("error", "") or "Shared GSC connection unavailable") +
                " - the shared account's daily API quota is exhausted for today. To keep checking "
                f"this domain now, connect the Google Search Console account for {domain or 'it'} "
                "once in the GSC Audit section."
            )
        return jsonify(result)
    except http_requests.exceptions.Timeout:
        return jsonify({"error": "URL Inspection API is taking too long to respond. Please try again."}), 504
    except Exception as e:
        return jsonify({"error": str(e)}), 500


@app.route("/api/crawl/save", methods=["POST"])
def api_crawl_save():
    """Persists a finished Crawl Tracker CSV into the user's configured
    Downloads folder - same convention as every other tool's export, called
    automatically once a crawl run completes instead of only saving via the
    browser's own download mechanism when the user clicks Download CSV."""
    data = request.get_json(silent=True) or {}
    rows = data.get("rows") or []
    if not rows:
        return jsonify({"saved": False})
    try:
        out = io.StringIO()
        w = csv.writer(out)
        w.writerow(["URL", "Domain", "Last Crawl Date", "Index Status", "GSC Property"])
        w.writerows(rows)
        ts = datetime.now().strftime("%Y%m%d_%H%M%S")
        # If every row is the same domain, name the file after it instead of a
        # bare timestamp - makes a single-domain export identifiable at a glance
        # (e.g. in a Downloads folder full of these) without opening it.
        import re as _crawl_re
        domains = {(r[1] or "").strip() for r in rows if len(r) > 1 and r[1]}
        safe_domain = _crawl_re.sub(r"[^A-Za-z0-9.\-]", "_", next(iter(domains))) if len(domains) == 1 else None
        name = f"gsc_crawl_dates_{safe_domain}_{ts}.csv" if safe_domain else f"gsc_crawl_dates_{ts}.csv"
        os.makedirs(DOWNLOADS_DIR, exist_ok=True)
        with open(os.path.join(DOWNLOADS_DIR, name), "w", encoding="utf-8", newline="") as f:
            f.write("﻿" + out.getvalue())
        return jsonify({"saved": True, "name": name})
    except Exception as e:
        return jsonify({"saved": False, "error": str(e)})


# --------------------------------------------------------------------------- #
# Brief Analysis
# --------------------------------------------------------------------------- #
_brief_state = {"running": False, "progress": 0, "status": "idle", "result": None, "error": None, "error_msg": None, "stop": False, "log": []}
_brief_lock = threading.Lock()

@app.route("/api/brief/start", methods=["POST"])
def api_brief_start():
    if not _require_tool("brief"):
        return jsonify({"error": "You don't have access to the Brief Analysis tool."}), 403
    with _brief_lock:
        if _brief_state["running"]:
            return jsonify({"error": "Brief analysis already running"}), 400
        _brief_state.update({"running": True, "progress": 0, "status": "starting", "result": None, "error": None, "error_msg": None, "stop": False, "log": []})
    data = request.get_json(silent=True) or {}
    # Brief analysis is domain-based - trim a pasted URL to the bare domain.
    domain = to_domain(data.get("domain") or "")
    if not domain:
        with _brief_lock:
            _brief_state["running"] = False
        return jsonify({"error": "Domain required"}), 400
    # Share the rank checker's Buster CAPTCHA solver + extension with the brief
    # report's indexing query, so the Google "site:" count can beat a CAPTCHA
    # (escalates to a visible browser) instead of coming back N/A.
    try:
        brief_analysis.configure_indexing(
            extensions=[BUSTER_DIR] if (CONFIG.get("use_buster", True) and os.path.isdir(BUSTER_DIR)) else None,
            solve_captcha=solve_with_buster)
    except Exception:
        pass
    # Honour the selected report format + optional target pages (one path per line).
    # Pass the format through as-is; the generator builds exactly it or errors.
    fmt = (data.get("format") or "james").strip().lower()
    _targets_raw = (data.get("targets") or "").strip()
    _seen_pages = set()
    target_pages = []
    for ln in _targets_raw.splitlines():
        page = ln.strip()
        if page and page not in _seen_pages:
            _seen_pages.add(page)
            target_pages.append(page)
    target_pages = target_pages or None
    def _run():
        try:
            def prog(msg):
                with _brief_lock:
                    _brief_state["status"] = str(msg)
                    _brief_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            # Saved straight into the user's configured Downloads folder (same
            # as On-Page/Health/GSC Audit) instead of a throwaway temp
            # directory - previously this only reached DOWNLOADS_DIR if/when
            # the user manually clicked download in the browser.
            out_file = brief_analysis.run_brief_analysis(
                domain, fmt=fmt, target_pages=target_pages, log_fn=prog,
                out_dir=_domain_folder(domain, "brief"))
            with _brief_lock:
                _brief_state["result"] = {"file": out_file}
                _brief_state["status"] = "completed"
                _brief_state["progress"] = 100
        except Exception as e:
            import traceback
            tb = traceback.format_exc()
            print(f"[Brief Analysis ERROR] {tb}")
            with _brief_lock:
                _brief_state["error_msg"] = str(e)
                _brief_state["log"].append(f"ERROR: {e}")
                _brief_state["status"] = "error"
        finally:
            with _brief_lock:
                _brief_state["running"] = False
    def _brief_status():
        with _brief_lock:
            return _brief_state.get("status"), _brief_state.get("error_msg") or _brief_state.get("error")
    t = threading.Thread(target=_instrument_report_run,
                         args=("brief", domain, fmt, _run, (), _brief_status), daemon=True)
    t.start()
    activity(f"Brief analysis started for {domain}")
    return jsonify({"started": True})

@app.route("/api/brief/status")
def api_brief_status():
    with _brief_lock:
        return jsonify(dict(_brief_state))

@app.route("/api/brief/stop", methods=["POST"])
def api_brief_stop():
    with _brief_lock:
        _brief_state["stop"] = True
    return jsonify({"stopped": True})

@app.route("/api/brief/download")
def api_brief_download():
    with _brief_lock:
        result = _brief_state.get("result")
    if not result or not result.get("file"):
        return jsonify({"error": "No report available"}), 404
    fpath = result["file"]
    if not os.path.exists(fpath):
        return jsonify({"error": "Report file not found"}), 404
    return send_file(fpath, as_attachment=True, download_name=os.path.basename(fpath))

@app.route("/api/brief/formats")
def api_brief_formats():
    return jsonify([{"value": "pptx", "label": "PowerPoint (.pptx)"}])

# --------------------------------------------------------------------------- #
# Blog Optimization Suggestions - single blog URL in, a .docx matching the
# "james" reference format out. Runs generate_blog_optimization_suggestions.py
# as a subprocess (same convention as the On-Page report below), streaming
# its stdout as live progress.
# --------------------------------------------------------------------------- #
blogopt_state = {"status": "idle", "log": [], "url": "", "output_file": "", "output_file_backup": "", "error_msg": "", "progress": ""}
blogopt_lock = threading.Lock()
blogopt_stop = threading.Event()


def _run_blogopt_report(url, targets_data, no_capture, provided_images=None, platform="auto",
                        content_doc=None):
    with blogopt_lock:
        blogopt_state.update({"status": "running", "log": [], "url": url,
                              "output_file": "", "error_msg": "", "progress": "Starting..."})
    blogopt_stop.clear()
    activity(f"Blog Optimization Suggestions started for {url}")

    def _log(msg):
        with blogopt_lock:
            blogopt_state["log"].append(f"[{datetime.now().strftime('%H:%M:%S')}] {msg}")
            if msg.startswith("["):
                blogopt_state["progress"] = msg

    out_dir = _domain_folder(to_domain(url), "blogopt")
    os.makedirs(out_dir, exist_ok=True)

    targets_file = None
    merged_targets = dict(targets_data or {})
    if provided_images:
        merged_targets["provided_images"] = provided_images
    if any(merged_targets.get(k) for k in ("target_pages", "target_keywords", "provided_images",
                                           "provided_image_url", "image_location", "target_pairs")):
        targets_file = os.path.join(out_dir, "_targets.json")
        with open(targets_file, "w", encoding="utf-8") as f:
            json.dump(merged_targets, f, ensure_ascii=False)

    python_exe = os.path.join(os.path.dirname(os.path.abspath(__file__)), "python", "python.exe")
    script = os.path.join(SCRIPTS_DIR, "generate_blog_optimization_suggestions.py")
    cmd = [python_exe, "-u", script, url, "--out", out_dir, "--format", "james", "--platform", platform]
    if targets_file:
        cmd.extend(["--targets", targets_file])
    if no_capture:
        cmd.append("--no-capture")
    if content_doc:
        cmd.extend(["--content-doc", content_doc])

    _log(f"Running: {url}")

    try:
        # Same centrally-synced key set as On-Page/GEO/SEranking - OpenAI is
        # tried FIRST for this tool (a per-team decision, since it's a single
        # URL, not a bulk run, so cost stays small and the paid tier is worth
        # it for quality) - see ai_chain() in the script itself.
        proc_env = _ai_key_env()
        proc = subprocess.Popen(
            cmd, stdout=subprocess.PIPE, stderr=subprocess.STDOUT,
            text=True, bufsize=1, cwd=SCRIPTS_DIR, env=proc_env
        )
        for line in proc.stdout:
            if blogopt_stop.is_set():
                proc.kill()
                _log("Stopped by user.")
                with blogopt_lock:
                    blogopt_state["status"] = "stopped"
                return
            _log(line.rstrip())
        proc.wait()

        if proc.returncode != 0:
            _log(f"Script exited with code {proc.returncode}")
            with blogopt_lock:
                blogopt_state["status"] = "error"
                blogopt_state["error_msg"] = f"Script failed (exit code {proc.returncode})"
            return

        import glob
        docs = sorted(glob.glob(os.path.join(out_dir, "*.docx")), key=os.path.getmtime, reverse=True)
        if docs:
            backup_path = _backup_report("blogopt", to_domain(url), docs[0])
            with blogopt_lock:
                blogopt_state["status"] = "completed"
                blogopt_state["output_file"] = docs[0]
                blogopt_state["output_file_backup"] = backup_path or ""
                blogopt_state["progress"] = "Report ready for download"
            _log(f"Report generated: {os.path.basename(docs[0])}")
        else:
            with blogopt_lock:
                blogopt_state["status"] = "error"
                blogopt_state["error_msg"] = "No .docx file found in output"
            _log("No output .docx found")

    except Exception as e:
        _log(f"Error: {e}")
        with blogopt_lock:
            blogopt_state["status"] = "error"
            blogopt_state["error_msg"] = str(e)


def _parse_blogopt_targets_sheet(file_storage):
    """Reads a team sheet of target keywords and/or pages. Any cell holding
    a URL is a target page; any other text cell is a keyword (header words
    are ignored). A keyword and a URL on the same row are returned as a pair.
    Returns (pairs, pages, keywords)."""
    name = (file_storage.filename or "").lower()
    rows = []
    if name.endswith(".csv"):
        text = file_storage.read().decode("utf-8-sig", "replace")
        rows = list(csv.reader(io.StringIO(text)))
    elif name.endswith((".xlsx", ".xlsm")):
        import openpyxl
        wb = openpyxl.load_workbook(io.BytesIO(file_storage.read()), read_only=True, data_only=True)
        for ws in wb.worksheets:
            rows.extend(list(r) for r in ws.iter_rows(values_only=True))
    else:
        raise ValueError("use a .xlsx or .csv file")
    header_words = {"keyword", "keywords", "target keyword", "target keywords", "url", "urls", "page",
                    "pages", "target page", "target pages", "target url", "landing page", "link",
                    "s.no", "sr no", "sr. no.", "no", "#"}
    pairs, pages, kws = [], [], []
    for row in rows:
        cells = [str(c).strip() for c in row if c is not None and str(c).strip()]
        if any(c.lower() in header_words for c in cells):
            continue  # a header row: none of its cells are keywords
        urls = [c for c in cells if _re.match(r"^https?://", c, _re.I)]
        words = [c for c in cells if c not in urls and c.lower() not in header_words
                 and not _re.fullmatch(r"[\d.,%\s-]+", c) and len(c) <= 80]
        pages.extend(urls)
        kws.extend(words)
        if urls and words:
            pairs.append({"keyword": words[0], "url": urls[0]})
    return pairs, list(dict.fromkeys(pages)), list(dict.fromkeys(kws))


@app.route("/api/blogopt/start", methods=["POST"])
def api_blogopt_start():
    if not _require_tool("blogopt"):
        return jsonify({"error": "You don't have access to Blog Optimization Suggestions."}), 403
    with blogopt_lock:
        if blogopt_state["status"] == "running":
            return jsonify({"error": "Already running"}), 400
    is_multipart = request.content_type and "multipart/form-data" in request.content_type
    data = request.form if is_multipart else (request.get_json(silent=True) or {})
    url = (data.get("url") or "").strip()
    if not url:
        return jsonify({"error": "Blog URL required"}), 400
    if not _re.match(r"^https?://", url, _re.I):
        url = "https://" + url
    target_pages = [ln.strip() for ln in (data.get("target_pages") or "").splitlines() if ln.strip()]
    target_keywords = [k.strip() for k in (data.get("target_keywords") or "").split(",") if k.strip()]
    # Screenshots are opt-in ("Include placement screenshots"); older callers
    # that still send no_capture keep working.
    if "include_capture" in data:
        no_capture = not data.get("include_capture")
    else:
        no_capture = bool(data.get("no_capture"))
    platform = (data.get("platform") or "auto").strip().lower()
    if platform not in ("auto", "wordpress", "shopify", "opencart"):
        platform = "auto"
    image_urls = [u.strip() for u in _re.split(r"[\n,]+", data.get("image_url") or "") if u.strip()]
    if any(not _re.match(r"^https?://", u, _re.I) for u in image_urls):
        return jsonify({"error": "Every image URL must start with http:// or https://"}), 400
    image_url = "\n".join(image_urls)
    image_location = (data.get("image_location") or "").strip()[:500]

    # Team-supplied image(s) to embed directly - real uploaded files, never a
    # fabricated/placeholder image. Saved into the same per-domain output
    # folder the report itself writes into.
    provided_images, content_doc = [], None
    if is_multipart:
        out_dir = _domain_folder(to_domain(url), "blogopt")
        os.makedirs(out_dir, exist_ok=True)
        # Blog content document for a post that isn't published yet - the
        # report is then built from this text instead of the live page.
        doc_file = request.files.get("content_doc")
        if doc_file and doc_file.filename:
            if not doc_file.filename.lower().endswith(".docx"):
                return jsonify({"error": "The blog content document must be a .docx file"}), 400
            content_doc = os.path.join(out_dir, "_content_doc.docx")
            doc_file.save(content_doc)
        allowed_ext = {".png", ".jpg", ".jpeg", ".gif", ".webp"}
        for i, f in enumerate(request.files.getlist("images")):
            if not f or not f.filename:
                continue
            ext = os.path.splitext(f.filename)[1].lower()
            if ext not in allowed_ext:
                continue
            dest = os.path.join(out_dir, f"_provided_image_{i}{ext}")
            f.save(dest)
            provided_images.append(dest)
    if content_doc and not (provided_images or image_url):
        return jsonify({"error": "For a post that is not published yet, add the image file(s) or an image URL to insert in the post."}), 400

    # Optional sheet of target keywords / pages (.xlsx or .csv). A row with
    # both a keyword and a URL is kept as a pair (that keyword -> that page).
    target_pairs = []
    sheet = request.files.get("targets_sheet") if is_multipart else None
    if sheet and sheet.filename:
        try:
            pairs, pages, kws = _parse_blogopt_targets_sheet(sheet)
        except Exception as e:
            return jsonify({"error": f"Could not read the targets sheet: {e}"}), 400
        target_pairs = pairs
        target_pages = list(dict.fromkeys(target_pages + pages))
        target_keywords = list(dict.fromkeys(target_keywords + kws))

    def _bo_status():
        with blogopt_lock:
            return blogopt_state.get("status"), blogopt_state.get("error_msg")
    t = threading.Thread(target=_instrument_report_run,
                         args=("blogopt", url, "", _run_blogopt_report,
                              (url, {"target_pages": target_pages, "target_keywords": target_keywords,
                                     "provided_image_url": image_url, "image_location": image_location,
                                     "target_pairs": target_pairs},
                               no_capture, provided_images, platform, content_doc),
                              _bo_status), daemon=True)
    t.start()
    return jsonify({"started": True})


@app.route("/api/blogopt/status")
def api_blogopt_status():
    with blogopt_lock:
        return jsonify(dict(blogopt_state))


@app.route("/api/blogopt/stop", methods=["POST"])
def api_blogopt_stop():
    blogopt_stop.set()
    return jsonify({"stopped": True})


@app.route("/api/blogopt/download")
def api_blogopt_download():
    with blogopt_lock:
        fpath = blogopt_state.get("output_file", "")
        backup_path = blogopt_state.get("output_file_backup", "")
        url = blogopt_state.get("url", "")
    if not fpath or not os.path.exists(fpath):
        # Falls back to the durable backup copy (REPORT_BACKUPS_DIR) if the user
        # deleted/moved the folder the report was originally saved into.
        fpath = backup_path if backup_path and os.path.exists(backup_path) else ""
        if not fpath and url:
            candidate = _backup_report_path("blogopt", to_domain(url), ".docx")
            if os.path.exists(candidate):
                fpath = candidate
    if not fpath:
        return jsonify({"error": "No report available"}), 404
    return send_file(fpath, as_attachment=True, download_name=os.path.basename(fpath))


# --------------------------------------------------------------------------- #
# On-Page parse targets
# --------------------------------------------------------------------------- #
@app.route("/api/onpage/parse-targets", methods=["POST"])
def api_onpage_parse_targets():
    # Excel upload (multipart) -> parse the sheet into "URL | kw1, kw2" lines.
    f = request.files.get("file")
    if f is not None and f.filename:
        try:
            lines = _lines_from_excel(f)
        except Exception as e:
            return jsonify({"error": f"Failed to parse Excel file: {e}"}), 400
        if not lines:
            return jsonify({"error": "No target pages found in the Excel file."}), 400
        return jsonify({"lines": lines, "count": len(lines)})
    # Text fallback (JSON body of pasted rows) -> same grouped lines.
    data = request.get_json(silent=True) or {}
    raw = data.get("urls", "") or data.get("targets", "")
    lines = _targets_to_lines(_parse_onpage_targets(raw))
    return jsonify({"lines": lines, "urls": lines, "count": len(lines)})

# --------------------------------------------------------------------------- #
# Entry point
# --------------------------------------------------------------------------- #
def _kill_previous():
    """Kill any previous GRC python processes on our port range."""
    import subprocess
    try:
        out = subprocess.check_output(
            'netstat -ano | findstr "507[0-9].*LISTENING"',
            shell=True, text=True, stderr=subprocess.DEVNULL)
        my_pid = os.getpid()
        killed = set()
        for line in out.strip().splitlines():
            parts = line.split()
            if len(parts) >= 5:
                pid = int(parts[-1])
                if pid != my_pid and pid not in killed:
                    try:
                        subprocess.call(f'taskkill /F /PID {pid}', shell=True,
                                        stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
                        killed.add(pid)
                    except Exception:
                        pass
        if killed:
            print(f"[GRC] Stopped previous instance(s): {killed}")
            import time as _t; _t.sleep(2)
    except Exception:
        pass

def main():
    # No update check here, ever - it used to run synchronously before the server
    # started/browser opened for any launch path that didn't set GRC_NO_BROWSER (i.e.
    # anything other than Start Tool.vbs), and a slow/blocked network call there could
    # delay or outright prevent the app from loading. Start Tool.vbs now starts the
    # server first regardless, and the in-page auto-check (setTimeout(autoCheckUpdates,
    # 3500) in index.html) runs the real update check AFTER the page has already
    # loaded, for every launch path - a blocking check here is fully redundant.

    port = int(os.environ.get("GRC_PORT", "5070"))
    url = f"http://127.0.0.1:{port}"

    _kill_previous()

    # Use fixed port since we killed previous instances
    import socket
    try:
        s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
        s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        s.bind(("127.0.0.1", port))
        s.close()
    except OSError:
        # Port still stuck, find a free one
        for try_port in range(port + 1, port + 20):
            try:
                s = socket.socket(socket.AF_INET, socket.SOCK_STREAM)
                s.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 0)
                s.bind(("127.0.0.1", try_port))
                s.close()
                print(f"[GRC] Port {port} busy, using {try_port}")
                port = try_port
                break
            except OSError:
                continue
    url = f"http://127.0.0.1:{port}"

    # Write port file (used when launched via external script)
    port_file = os.environ.get("GRC_PORT_FILE", os.path.join(BUNDLE_DIR, ".grc_port"))
    with open(port_file, "w") as f:
        f.write(str(port))

    # Open browser unless suppressed by launcher
    if not os.environ.get("GRC_NO_BROWSER"):
        _open_app_window(url)

    # Warm the GSC domain-mapping cache in the background so GSC Audit / Health
    # Audit's domain lookup is instant by the time someone opens those tabs,
    # instead of a live Sheets read on first use.
    threading.Thread(target=_gsc_mapping_prefetch_loop, daemon=True).start()

    # Keep runtime API keys (ImgBB, PSI, Gemini, etc.) synced for every user
    # automatically - see _runtime_keys_sync_loop for the central+per-building merge.
    threading.Thread(target=_runtime_keys_sync_loop, daemon=True).start()

    # Keep pulling OTA updates on a timer even while the browser window is closed -
    # see _background_update_loop.
    threading.Thread(target=_background_update_loop, daemon=True).start()

    # Install openai-whisper (CAPTCHA audio fallback) in the background at
    # startup so it's ready before any rank check - never during a live CAPTCHA.
    _ensure_whisper_installed()

    try:
        from werkzeug.serving import make_server
        srv = make_server("127.0.0.1", port, app, threaded=True)
        srv.socket.setsockopt(socket.SOL_SOCKET, socket.SO_REUSEADDR, 1)
        srv.serve_forever()
    except OSError as e:
        pass


def _open_app_window(url):
    """Open the app in Edge app-mode window. Falls back to default browser."""
    import time as _t
    _t.sleep(1)
    edge_paths = [
        r"C:\Program Files (x86)\Microsoft\Edge\Application\msedge.exe",
        r"C:\Program Files\Microsoft\Edge\Application\msedge.exe",
    ]
    edge = next((p for p in edge_paths if os.path.exists(p)), None)
    if edge:
        profile = os.path.join(
            os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
            "SEO Toolkit Pro", "edge_app"
        )
        import glob as _glob
        for _p in _glob.glob(os.path.join(profile, "Default", "Favicons*")):
            try: os.remove(_p)
            except OSError: pass
        # Wipe the whole "Web Applications" tree, not just the nested Icons
        # subfolder - Chromium writes the actual .ico file the Windows shell reads
        # for the taskbar icon somewhere else in this tree (not just the raw source
        # images), and only clearing Icons/ left that stale generated file behind,
        # so the taskbar kept showing Edge's own icon instead of ours. This folder
        # is entirely inside our own dedicated edge_app profile (never the user's
        # real browsing profile), so it's safe to remove wholesale - Chromium just
        # regenerates it fresh from the manifest/favicon on next launch.
        _webapps_dir = os.path.join(profile, "Default", "Web Applications")
        if os.path.isdir(_webapps_dir):
            import shutil
            shutil.rmtree(_webapps_dir, ignore_errors=True)
        icon_path = os.path.join(BUNDLE_DIR, "rank-checker-search-bars.ico")
        cmd = [edge, f"--app={url}",
               f"--user-data-dir={profile}",
               "--window-size=1100,820"]
        if os.path.exists(icon_path):
            cmd.append(f"--app-icon={icon_path}")
        subprocess.Popen(cmd, stdout=subprocess.DEVNULL, stderr=subprocess.DEVNULL)
    else:
        import webbrowser
        webbrowser.open(url)

if __name__ == "__main__":
    try:
        main()
    except Exception as _e:
        import traceback, ctypes
        _log = os.path.join(os.environ.get("LOCALAPPDATA", os.path.expanduser("~")),
                            "SEO Toolkit Pro", "crash.log")
        os.makedirs(os.path.dirname(_log), exist_ok=True)
        with open(_log, "w") as _f:
            traceback.print_exc(file=_f)
        ctypes.windll.user32.MessageBoxW(
            0,
            f"SEO Toolkit Pro crashed.\n\nDetails saved to:\n{_log}\n\nSend this file to support.",
            "SEO Toolkit Pro - Error", 0x10
        )

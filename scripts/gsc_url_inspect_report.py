"""GSC URL Inspect Report - screenshot the URL Inspection result for a list of URLs.

Uses an existing GSC browser session (same profile as the audit / crawl-date tools).
For each URL it types it into GSC's own "Inspect any URL" search box, waits for the
result, expands the "Page indexing" section, then takes a full-page screenshot.
Output: ZIP of PNGs + DOCX with every screenshot embedded.
"""

import io
import os
import re
import sys
import time
import zipfile
import datetime

from pathlib import Path


# ---------------------------------------------------------------------------
# Helpers
# ---------------------------------------------------------------------------

def _slug(url: str, maxlen: int = 60) -> str:
    """Turn a URL into a safe filename fragment."""
    s = re.sub(r"https?://", "", url).strip("/")
    s = re.sub(r"[^\w\-]", "_", s)
    return s[:maxlen] or "url"


def _safe_text(driver) -> str:
    try:
        return driver.find_element("tag name", "body").text.lower()
    except Exception:
        return ""


def _find_inspect_searchbox(driver):
    try:
        return driver.execute_script(
            "var els=document.querySelectorAll('input');"
            "for(var i=0;i<els.length;i++){"
            "var ph=(els[i].getAttribute('placeholder')||'').toLowerCase();"
            "var al=(els[i].getAttribute('aria-label')||'').toLowerCase();"
            "if(ph.indexOf('inspect any url')>-1||al.indexOf('inspect any url')>-1){return els[i];}}"
            "return null;"
        )
    except Exception:
        return None


def _expand_page_indexing(driver) -> bool:
    """Click the Page indexing row to expand it. Returns True if expansion succeeded."""
    try:
        # Look for the row containing "Page indexing" text that also has a collapsed state
        expanded = driver.execute_script("""
            var rows = document.querySelectorAll('[role="row"], [role="listitem"], .VfPpkd-WsjYwc, tr');
            for (var i = 0; i < rows.length; i++) {
                var t = (rows[i].innerText || '').toLowerCase();
                if (t.indexOf('page indexing') > -1) {
                    var btn = rows[i].querySelector('[role="button"], button, [aria-expanded]');
                    if (!btn) btn = rows[i];
                    btn.click();
                    return true;
                }
            }
            return false;
        """)
        if expanded:
            time.sleep(2)
            return True
        # Fallback: find any button/element with "page indexing" text
        expanded2 = driver.execute_script("""
            var all = document.querySelectorAll('*');
            for (var i = 0; i < all.length; i++) {
                var el = all[i];
                var own = '';
                for (var j = 0; j < el.childNodes.length; j++) {
                    if (el.childNodes[j].nodeType === 3) own += el.childNodes[j].nodeValue;
                }
                if (own.trim().toLowerCase() === 'page indexing') {
                    var p = el.closest('[role="row"],[role="listitem"],tr') || el.parentElement;
                    if (p) { p.click(); return true; }
                }
            }
            return false;
        """)
        if expanded2:
            time.sleep(2)
        return bool(expanded2)
    except Exception:
        return False


def _extract_inspect_data(driver, url: str = "") -> dict:
    """Extract key fields from the loaded URL inspection page."""
    result = {"url": url}
    try:
        body = driver.find_element("tag name", "body").text
        lower = body.lower()
        # Overall status
        if "url is on google" in lower:
            result["status"] = "URL is on Google"
        elif "url is not on google" in lower:
            result["status"] = "URL is not on Google"
        elif "url cannot be indexed" in lower:
            result["status"] = "URL cannot be indexed"
        elif "url is not indexed" in lower:
            result["status"] = "URL is not indexed"
        elif "not found" in lower or "404" in lower:
            result["status"] = "Not found (404)"
        else:
            result["status"] = "Unknown"
        # Last crawl - look for date patterns near "Last crawl"
        m = re.search(r"(?:last crawl|last crawled)[^\n]*\n([^\n]+)", body, re.IGNORECASE)
        if m:
            result["last_crawl"] = m.group(1).strip()
        # Crawled as
        m = re.search(r"(?:crawled as)[^\n]*\n([^\n]+)", body, re.IGNORECASE)
        if m:
            result["crawled_as"] = m.group(1).strip()
        # Page fetch
        m = re.search(r"(?:page fetch)[^\n]*\n([^\n]+)", body, re.IGNORECASE)
        if m:
            result["page_fetch"] = m.group(1).strip()
        # Canonical - look up to 3 lines after the label; skip icon-only lines (≤2 chars)
        m = re.search(r"(?:google-selected canonical)[^\n]*\n((?:[^\n]{0,2}\n)*?)([^\n]{3,})", body, re.IGNORECASE)
        if m:
            canonical_val = m.group(2).strip()
            # "Inspected URL" means Google chose the inspected URL itself as canonical
            if canonical_val.lower() == "inspected url":
                canonical_val = result.get("url", canonical_val)
            result["canonical"] = canonical_val
        elif re.search(r"(?:user-declared canonical)[^\n]*\n([^\n]+)", body, re.IGNORECASE):
            m2 = re.search(r"(?:user-declared canonical)[^\n]*\n([^\n]+)", body, re.IGNORECASE)
            result["canonical"] = m2.group(1).strip() + " (user-declared)"
        # Indexing allowed
        m = re.search(r"(?:indexing allowed)[^\n]*\n([^\n]+)", body, re.IGNORECASE)
        if m:
            result["indexing_allowed"] = m.group(1).strip()
    except Exception as e:
        result["parse_error"] = str(e)
    return result


def _full_page_screenshot(driver, path: str):
    """Resize window to full page height, screenshot, then restore."""
    try:
        orig_size = driver.get_window_size()
        # GSC uses inner scroll containers, not body — check multiple sources
        total_h = driver.execute_script("""
            var heights = [
                document.body ? document.body.scrollHeight : 0,
                document.documentElement ? document.documentElement.scrollHeight : 0
            ];
            var containers = document.querySelectorAll('div[jsname], main, .VfPpkd-WsjYwc, [role="main"]');
            for (var i = 0; i < containers.length; i++) {
                heights.push(containers[i].scrollHeight);
            }
            return Math.max.apply(null, heights);
        """) or 1080
        total_h = min(int(total_h) + 200, 8000)  # add padding, safety cap
        driver.set_window_size(1280, total_h)
        time.sleep(1)
        driver.execute_script("window.scrollTo(0, 0);")
        time.sleep(0.3)
        driver.save_screenshot(path)
        driver.set_window_size(orig_size["width"], orig_size["height"])
    except Exception:
        try:
            driver.save_screenshot(path)
        except Exception:
            pass


# ---------------------------------------------------------------------------
# Core runner
# ---------------------------------------------------------------------------

def run_gsc_url_inspect(session_id: str, property_url: str, email: str,
                         urls: list, out_dir: str,
                         browser_pref: str = "edge", log_fn=None) -> dict:
    """
    Inspect each URL in the GSC UI and capture a screenshot of the expanded
    Page indexing section.

    Returns:
        {
            "results": [{url, status, last_crawl, ..., screenshot_path, error}],
            "zip_path": str | None,
            "docx_path": str | None,
        }
    """
    if log_fn is None:
        log_fn = print

    sys.path.insert(0, os.path.dirname(os.path.dirname(__file__)))
    import engine
    import gsc_audit

    out_dir = Path(out_dir)
    out_dir.mkdir(parents=True, exist_ok=True)
    ss_dir = out_dir / "screenshots"
    ss_dir.mkdir(exist_ok=True)

    profile_dir = os.path.join(gsc_audit._sessions_dir(), session_id, "chrome_profile")
    lock = gsc_audit._profile_lock(profile_dir)
    log_fn("Waiting for browser session lock...")
    acquired = lock.acquire(timeout=180)
    if not acquired:
        return {"error": "session_busy", "results": [], "zip_path": None, "docx_path": None}

    results = []
    driver = None
    try:
        log_fn("Starting browser (headless)...")
        driver = engine.build_driver(
            profile_dir, proxy=None, headless=True,
            country="us", extra_extensions=[],
            logger=log_fn, browser_pref=browser_pref,
            use_spawn_and_attach=False,
        )
        driver.set_window_size(1280, 900)

        # Quick login check
        log_fn("Checking GSC login...")
        driver.get("https://search.google.com/search-console")
        time.sleep(3)
        cur = (driver.current_url or "").lower()
        if "accounts.google.com" in cur or "/signin" in cur or "servicelogin" in cur:
            log_fn("Session needs login — retrying with visible browser...")
            driver.quit()
            driver = engine.build_driver(
                profile_dir, proxy=None, headless=False,
                country="us", extra_extensions=[],
                logger=log_fn, browser_pref=browser_pref,
                use_spawn_and_attach=False,
            )
            driver.set_window_size(1280, 900)
            driver.get("https://search.google.com/search-console")
            time.sleep(3)
            cur = (driver.current_url or "").lower()
            if "accounts.google.com" in cur or "/signin" in cur or "servicelogin" in cur:
                return {"error": "session_expired", "results": [], "zip_path": None, "docx_path": None}
        log_fn("GSC login OK — starting URL inspection...")

        base_inspect_url = gsc_audit.build_gsc_url("inspect", property_url)
        log_fn(f"  Inspect URL: {base_inspect_url}")
        from selenium.webdriver.common.keys import Keys

        # Pre-check: load inspect page once and confirm search box is reachable
        driver.get(base_inspect_url)
        log_fn("  Waiting for GSC inspect search box...")
        _pre_box = None
        for _ in range(20):
            _pre_box = _find_inspect_searchbox(driver)
            if _pre_box:
                break
            time.sleep(1)
        if not _pre_box:
            log_fn(f"  [error] GSC inspect search box not found. Current URL: {driver.current_url}")
            for url in urls:
                results.append({"url": url, "status": None, "screenshot_path": None,
                                "error": "Could not find GSC inspect search box — check that the GSC session is logged in and the property URL is correct"})
            return {"results": results, "zip_path": None, "docx_path": None}

        for i, url in enumerate(urls):
            log_fn(f"  Inspecting URL {i+1}/{len(urls)}: {url[:80]}...")
            entry = {"url": url, "status": None, "screenshot_path": None, "error": None}
            try:
                driver.get(base_inspect_url)
                box = None
                for _ in range(15):
                    box = _find_inspect_searchbox(driver)
                    if box:
                        break
                    time.sleep(1)
                if not box:
                    entry["error"] = "Search box disappeared — page may have reloaded unexpectedly"
                    results.append(entry)
                    continue

                try:
                    box.click()
                    box.send_keys(Keys.CONTROL, "a")
                    box.send_keys(url)
                    box.send_keys(Keys.RETURN)
                except Exception as e:
                    entry["error"] = f"Could not type URL into search box: {e}"
                    results.append(entry)
                    continue

                # Wait for inspection result (up to 60s)
                _STATUS_MARKERS = [
                    "url is on google", "url is not on google",
                    "url cannot be indexed", "url is not indexed",
                    "not found (404)", "not found",
                ]
                _ERROR_MARKERS = [
                    "not on property", "not on the property",
                    "url is not part of", "isn't on this property",
                    "verify ownership", "you don't have access",
                    "choose a property", "select a property",
                ]
                waited = 0
                found = False
                error_state = None
                while waited < 60:
                    time.sleep(3)
                    waited += 3
                    body_lower = _safe_text(driver)
                    if any(m in body_lower for m in _ERROR_MARKERS):
                        error_state = "not_on_property_or_no_access"
                        break
                    if any(m in body_lower for m in _STATUS_MARKERS):
                        found = True
                        break

                if error_state:
                    entry["error"] = "URL not on this GSC property or account has no access"
                    results.append(entry)
                    continue

                if not found:
                    entry["error"] = "Inspection result did not load within 60s"
                    results.append(entry)
                    continue

                # Expand Page indexing section first so Last Crawl is visible
                _expand_page_indexing(driver)
                time.sleep(1)

                # Extract data after expanding (Last Crawl is inside the expanded section)
                data = _extract_inspect_data(driver, url)
                entry.update(data)

                # Grow window tall so all content renders before measuring
                try:
                    driver.set_window_size(1280, 2400)
                    time.sleep(0.5)
                except Exception:
                    pass

                # Scroll to top so screenshot captures from the beginning
                try:
                    driver.execute_script("window.scrollTo(0, 0);")
                    time.sleep(0.3)
                except Exception:
                    pass

                # Full-page screenshot
                ss_name = f"{i+1:03d}_{_slug(url)}.png"
                ss_path = str(ss_dir / ss_name)
                _full_page_screenshot(driver, ss_path)
                entry["screenshot_path"] = ss_path
                log_fn(f"    -> {data.get('status', '?')} | screenshot saved")

            except Exception as e:
                entry["error"] = f"{type(e).__name__}: {e}"
                log_fn(f"    [warn] {entry['error']}")
            results.append(entry)

    except Exception as e:
        log_fn(f"  [error] GSC inspect session failed: {e}")
        return {"error": str(e), "results": results, "zip_path": None, "docx_path": None}
    finally:
        if driver:
            try:
                driver.quit()
            except Exception:
                pass
        lock.release()

    zip_path = _build_zip(results, out_dir)
    docx_path = _build_docx(results, out_dir, property_url)

    return {
        "results": results,
        "zip_path": zip_path,
        "docx_path": docx_path,
    }


# ---------------------------------------------------------------------------
# Output builders
# ---------------------------------------------------------------------------

def _build_zip(results: list, out_dir: Path) -> str | None:
    screenshots = [r["screenshot_path"] for r in results if r.get("screenshot_path")]
    if not screenshots:
        return None
    zip_path = str(out_dir / "gsc_url_inspect_screenshots.zip")
    with zipfile.ZipFile(zip_path, "w", zipfile.ZIP_DEFLATED) as zf:
        for ss in screenshots:
            zf.write(ss, os.path.basename(ss))
    return zip_path


def _build_docx(results: list, out_dir: Path, property_url: str) -> str | None:
    try:
        from docx import Document
        from docx.shared import Inches, Pt, RGBColor
        from docx.enum.text import WD_ALIGN_PARAGRAPH
    except ImportError:
        return None

    doc = Document()
    # Page layout: wider margins so screenshots fit
    for section in doc.sections:
        section.left_margin = Inches(0.75)
        section.right_margin = Inches(0.75)
        section.top_margin = Inches(0.75)
        section.bottom_margin = Inches(0.75)

    date_str = datetime.date.today().strftime("%B %d, %Y")
    title = doc.add_heading("GSC URL Inspection Report", 0)
    title.alignment = WD_ALIGN_PARAGRAPH.CENTER

    sub = doc.add_paragraph(f"Property: {property_url}  |  Date: {date_str}")
    sub.alignment = WD_ALIGN_PARAGRAPH.CENTER
    sub.runs[0].font.size = Pt(10)
    sub.runs[0].font.color.rgb = RGBColor(0x55, 0x55, 0x55)

    doc.add_paragraph()

    for i, r in enumerate(results):
        url = r.get("url", "")
        # Section heading
        h = doc.add_heading(f"{i+1}. {url}", level=2)
        h.runs[0].font.size = Pt(11)

        # Status line
        status = r.get("status") or ("Error: " + r.get("error", "unknown"))
        sp = doc.add_paragraph()
        run = sp.add_run(f"Status: {status}")
        run.bold = True
        is_indexed = "on google" in (status or "").lower()
        run.font.color.rgb = RGBColor(0x0F, 0x7B, 0x0F) if is_indexed else RGBColor(0xC0, 0x00, 0x00)

        # Last crawl line
        if r.get("last_crawl"):
            lc = doc.add_paragraph()
            lc_run = lc.add_run(f"Last Crawl: {r['last_crawl']}")
            lc_run.font.size = Pt(10)
            lc_run.font.color.rgb = RGBColor(0x44, 0x44, 0x44)

        # Details table
        fields = [
            ("Last Crawl", r.get("last_crawl")),
            ("Crawled As", r.get("crawled_as")),
            ("Page Fetch", r.get("page_fetch")),
            ("Google-Selected Canonical", r.get("canonical")),
            ("Indexing Allowed", r.get("indexing_allowed")),
        ]
        rows = [(k, v) for k, v in fields if v]
        if rows:
            tbl = doc.add_table(rows=len(rows), cols=2)
            tbl.style = "Table Grid"
            for ri, (k, v) in enumerate(rows):
                tbl.rows[ri].cells[0].text = k
                tbl.rows[ri].cells[1].text = v
                tbl.rows[ri].cells[0].paragraphs[0].runs[0].bold = True
                for cell in tbl.rows[ri].cells:
                    cell.paragraphs[0].runs[0].font.size = Pt(9)
            doc.add_paragraph()

        if r.get("error") and not r.get("screenshot_path"):
            ep = doc.add_paragraph(f"Error: {r['error']}")
            ep.runs[0].font.color.rgb = RGBColor(0xC0, 0x00, 0x00)
            ep.runs[0].font.size = Pt(9)

        # Screenshot
        ss = r.get("screenshot_path")
        if ss and os.path.exists(ss):
            try:
                doc.add_picture(ss, width=Inches(6.5))
                last_para = doc.paragraphs[-1]
                last_para.alignment = WD_ALIGN_PARAGRAPH.CENTER
            except Exception as e:
                doc.add_paragraph(f"[Screenshot error: {e}]")

        doc.add_paragraph()
        if i < len(results) - 1:
            doc.add_page_break()

    docx_path = str(out_dir / "gsc_url_inspect_report.docx")
    doc.save(docx_path)
    return docx_path

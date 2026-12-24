"""
tap.az tracker (English + Tkinter GUI + CLI support).

USAGE
  python tapaz_gui.py                         # open Tkinter GUI
  python tapaz_gui.py full -c all             # list + removed + details for all active ads
  python tapaz_gui.py full -c all --no-details
  python tapaz_gui.py details -c all          # details only (resume interrupted full run)
  python tapaz_gui.py excel -c electronics    # export current DB state to Excel

Cloudflare helpers:
  pip install curl_cffi                        (recommended; used automatically if installed)
  pip install playwright && playwright install chrome   (for automatic cookie refresh)
Do not run 2 write modes simultaneously; the database may lock.
"""
import argparse
import base64
import gzip
import http.client
import json
import os
import queue
import re
import sqlite3
import sys
import threading
import time
import traceback
import urllib.error
import urllib.parse
import urllib.request
from collections import Counter
from concurrent.futures import ThreadPoolExecutor, as_completed
from datetime import datetime
from html import unescape
from html.parser import HTMLParser

try:
    import tkinter as tk
    from tkinter import filedialog, messagebox, ttk
    from tkinter.scrolledtext import ScrolledText
    HAS_TK = True
except ImportError:
    HAS_TK = False

try:
    from curl_cffi import requests as cffi   # Chrome TLS fingerprint (for Cloudflare)
    HAS_CFFI = True
except ImportError:
    cffi = None
    HAS_CFFI = False

# ---------------- SETTINGS ----------------
PAGE_SIZE = 100            # ads per page (auto-adjusts if server enforces a lower cap)
WORKERS = 3                # concurrent requests for listing pages
DELAY = 0.5                # delay between requests per worker (seconds)
DETAIL_WORKERS = 5         # concurrent requests for detail pages (lower on 429/403)
MAX_RETRY = 3

DETAILS = True             # fetch detail pages and check changes during full runs

REMOVE_AFTER_MISSES = 2    # consecutive FULL runs missing before marking as removed
VERIFY_404 = True          # immediately mark as removed if detail page returns 404 / gone
VERIFY_MAX = 20000         # max 404 checks per run
MAX_MISSING_RATIO = 0.5    # skip removal if more than this ratio disappeared (likely server error)

# Files are kept next to the script (or the .exe), not in the current folder.
APP_DIR = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))
DB_FILE = os.path.join(APP_DIR, "tapaz.db")

# Browser-sourced Cloudflare cookie. cf_clearance expires over time and is tied
# to User-Agent + IP. Refresh from browser if 403 persists.
COOKIE = (
    "cf_clearance=SzJyxO4cX1ag464OJj.5FQM3BTcZs7zUUt_VyqkDWK4-1793167856-1.2.1.1-"
    ".flOfX0j3EhPrNxzN6SBw8_btqGkQ3gtmai6VaE5HOGYCVNLjPnd.m6QynSn472ynaEHww.WlacaIxLezLqC7nKNp_VisgvjihhKhB2lMp_W3lOIbnfAgLH_L_xz9vEyB8GGezLdFo58dbf1MnfEtENhmKquk6PSWZ0cuVDd06DOWkLlGOsi7eqosYNP6RUBxatar7J7IZexe24njzguCNU5nDclP7tITJ56kFZtoprCtGdf1J3WHWAqNzMEKlA_SnFxix.t7FgdqnVjKSN7maqideS9A3LjG80MSd6VyMUJ4.DP7r0Lm4ffzR.8Ou7YXX62CHX4KpZGxSAfmCDcU9BCW_hLUh4lrIfZrNMwIIRtCdk9pvteqbcA7pzGycnCTHltDzhtshRmCdNVDAvrVC4.3AS2sZpfZFaZBzrvprH5gKt2Kphwpk6xjt4SZlyvotnF7chLFKXeXrndSOWMf3rMLDcAS_4yFuavJwDfOgWBf8DVSUl7ieMr6ROuGjD4SOoLN3FLrKp67WObwUSFmg"
)

AUTO_COOKIE = True                     # open browser to refresh cookie on 403
BROWSER_PROFILE = os.path.join(APP_DIR, "tapaz_browser_profile")
COOKIE_FILE = os.path.join(APP_DIR, "tapaz_cookie.json")
REFRESH_WAIT = 120                     # max seconds to wait for browser challenge pass
HEADLESS = False                       # False recommended: headless browsers trigger CF faster
# ------------------------------------------

URL = "https://tap.az/graphql"
BASE = "https://tap.az"
CATEGORIES = {
    "ev-ve-bag-ucun": "Z2lkOi8vdGFwL0NhdGVnb3J5LzU5Mw",
    "elektronika": "Z2lkOi8vdGFwL0NhdGVnb3J5LzYyMQ",
    "neqliyyat": "Z2lkOi8vdGFwL0NhdGVnb3J5LzU4Nw",
    "hobbi-ve-asude": "Z2lkOi8vdGFwL0NhdGVnb3J5LzYyOQ",
    "usaqlar-ucun": "Z2lkOi8vdGFwL0NhdGVnb3J5LzY0OA",
}

QUERY = """fragment AdBaseFields on Ad {
  id title price updatedAt region path kinds legacyResourceId isBookmarked
  features { adFeatures { hasLabel label __typename } __typename }
  shop { id __typename }
  photo { url __typename }
  desktopPhoto: photo(source: DESKTOP) { url __typename }
  status __typename
}
query GetAdSearch($adKind: AdKindEnum, $orderType: AdOrderEnum, $keywords: String, $first: Int, $after: String, $source: SourceEnum!, $filters: AdFilterInput, $keywordsSource: KeywordSourceEnum, $sourceLink: String, $transitionSourceBlock: AdSearchStatTransitionSourceBlockEnum) {
  adSearch(adKind: $adKind orderType: $orderType keywords: $keywords source: $source filters: $filters keywordsSource: $keywordsSource sourceLink: $sourceLink transitionSourceBlock: $transitionSourceBlock) {
    ads(first: $first, after: $after) {
      nodes { ...AdBaseFields __typename }
      pageInfo { endCursor hasNextPage __typename }
      __typename
    }
    __typename
  }
}"""

UA = (
    "Mozilla/5.0 (Windows NT 10.0; Win64; x64) AppleWebKit/537.36 "
    "(KHTML, like Gecko) Chrome/156.0.0.0 Safari/537.36"
)
SEC_CH = {
    "sec-ch-ua": '"Not:A-Brand";v="8", "Chromium";v="156", "Google Chrome";v="156"',
    "sec-ch-ua-mobile": "?0",
    "sec-ch-ua-platform": '"Windows"',
}

HEADERS = {
    "Content-Type": "application/json",
    "Accept": "*/*",
    "Accept-Language": "en-US,en;q=0.9,az;q=0.8,tr;q=0.7",
    "Origin": "https://tap.az",
    "Referer": BASE + "/elanlar",
    "User-Agent": UA,
    "sec-fetch-dest": "empty",
    "sec-fetch-mode": "cors",
    "sec-fetch-site": "same-origin",
    **SEC_CH,
}
if COOKIE:
    HEADERS["Cookie"] = COOKIE


# ======================= LOGGING & STOP CONTROL =======================
_log_sink = None
_stop_event = threading.Event()


def log(msg):
    if _log_sink is not None:
        _log_sink(str(msg))
    else:
        print(msg, flush=True)


def set_log_sink(fn):
    global _log_sink
    _log_sink = fn


def is_stopped():
    return _stop_event.is_set()


def request_stop():
    _stop_event.set()


def reset_stop():
    _stop_event.clear()


# ======================= COOKIE AUTO-REFRESH =======================
_cookie_lock = threading.Lock()
_cookie_gen = {"n": 0, "fails": 0}


def is_challenge(status, text):
    """Detect Cloudflare challenge: 403 or 503 with 'Just a moment'."""
    return status == 403 or (status == 503 and "Just a moment" in (text or ""))


def cf_ts(cookie):
    m = re.search(r"cf_clearance=[^;]*?-(\d{10})-", cookie or "")
    return int(m.group(1)) if m else 0


def apply_session(cookie, ua=None):
    global COOKIE, UA
    COOKIE = cookie
    HEADERS["Cookie"] = cookie
    if ua:
        UA = ua
        HEADERS["User-Agent"] = ua
        m = re.search(r"Chrome/(\d+)", ua)
        if m:
            v = m.group(1)
            SEC_CH["sec-ch-ua"] = f'"Not:A-Brand";v="8", "Chromium";v="{v}", "Google Chrome";v="{v}"'
            HEADERS["sec-ch-ua"] = SEC_CH["sec-ch-ua"]


def load_saved_session():
    """Use saved cookie if newer than the hardcoded one."""
    try:
        with open(COOKIE_FILE, encoding="utf-8") as f:
            d = json.load(f)
    except (OSError, ValueError):
        return
    if d.get("cookie") and cf_ts(d["cookie"]) > cf_ts(COOKIE):
        apply_session(d["cookie"], d.get("ua"))
        log(f"Loaded newer saved cookie from {COOKIE_FILE}")


def _browser_refresh():
    try:
        from playwright.sync_api import sync_playwright
    except ImportError:
        log("Auto-refresh requires: pip install playwright && playwright install chrome")
        return False
    log("Cloudflare cookie expired. Launching browser to solve challenge (do not close it)...")
    try:
        with sync_playwright() as pw:
            kw = dict(
                user_data_dir=BROWSER_PROFILE,
                headless=HEADLESS,
                no_viewport=True,
                args=["--disable-blink-features=AutomationControlled"],
            )
            try:
                ctx = pw.chromium.launch_persistent_context(channel="chrome", **kw)
            except Exception:
                ctx = pw.chromium.launch_persistent_context(**kw)
            try:
                page = ctx.pages[0] if ctx.pages else ctx.new_page()
                page.goto(BASE + "/elanlar", wait_until="domcontentloaded", timeout=60000)
                deadline = time.time() + REFRESH_WAIT
                cf = None
                while time.time() < deadline and not is_stopped():
                    cf = next((c for c in ctx.cookies(BASE) if c["name"] == "cf_clearance"), None)
                    try:
                        title = page.title().lower()
                    except Exception:
                        title = ""
                    if cf and "moment" not in title:
                        break
                    cf = None
                    time.sleep(1)
                if not cf:
                    log("Challenge was not solved in time (manual checkbox may be required).")
                    return False
                ua = page.evaluate("navigator.userAgent")
            finally:
                ctx.close()
    except Exception as e:
        log(f"Browser refresh failed: {e!r}")
        return False
    cookie = f"cf_clearance={cf['value']}"
    apply_session(cookie, ua)
    try:
        with open(COOKIE_FILE, "w", encoding="utf-8") as f:
            json.dump({"cookie": cookie, "ua": ua, "saved_at": now_iso()}, f)
    except OSError:
        pass
    log("Cookie refreshed.")
    return True


def refresh_session(seen_gen):
    """Only one thread launches the browser at a time."""
    if not AUTO_COOKIE:
        return False
    with _cookie_lock:
        if _cookie_gen["n"] != seen_gen:
            return True
        if _cookie_gen["fails"] >= 2:
            return False
        if _browser_refresh():
            _cookie_gen["n"] += 1
            return True
        _cookie_gen["fails"] += 1
        return False


# ======================= HELPERS =======================
def now_iso():
    return datetime.now().astimezone().isoformat(timespec="seconds")


def to_float(x):
    try:
        return float(x)
    except (TypeError, ValueError):
        return None


_SEP = r"(?:/|%2F|\\/)"


def _photo_re(kind=r"\w+"):
    return re.compile(
        rf"uploads/{kind}{_SEP}(\d{{4}}){_SEP}(\d\d){_SEP}(\d\d){_SEP}(\d\d){_SEP}(\d\d){_SEP}(\d\d){_SEP}",
        re.I,
    )


LIST_PHOTO_RE = _photo_re()
FULL_PHOTO_RE = _photo_re("full")


def _fmt_photo(m):
    return f"{m[1]}-{m[2]}-{m[3]}T{m[4]}:{m[5]}:{m[6]}"


def photo_date(url):
    m = LIST_PHOTO_RE.search(url or "")
    return _fmt_photo(m) if m else None


def earliest_photo_date(page):
    cut = page.find("Oxşar")
    if cut > 0:
        page = page[:cut]
    dates = {_fmt_photo(m) for m in FULL_PHOTO_RE.finditer(page)}
    return min(dates) if dates else None


# ======================= REQUESTS =======================
def build_body(category_id, link, after, size, order=None):
    variables = {
        "first": size,
        "filters": {
            "categoryId": category_id,
            "price": {"from": None, "to": None},
            "regionId": None,
            "propertyOptions": {"collection": [], "boolean": [], "range": [], "string": []},
            "isShop": None,
        },
        "sourceLink": link,
        "source": "DESKTOP",
    }
    if after:
        variables["after"] = after
    if order:
        variables["orderType"] = order
    return {"operationName": "GetAdSearch", "variables": variables, "query": QUERY}


def post_json(link, body):
    headers = {**HEADERS, "Referer": link}
    if HAS_CFFI:
        r = cffi.post(URL, data=body, headers=headers, impersonate="chrome", timeout=30)
        return r.status_code, r.text
    req = urllib.request.Request(URL, data=body, headers=headers, method="POST")
    try:
        with urllib.request.urlopen(req, timeout=30) as r:
            return r.status, r.read().decode("utf-8", "ignore")
    except urllib.error.HTTPError as e:
        return e.code, e.read().decode("utf-8", "ignore")


def fetch_page(category_id, link, after, size=24, retries=MAX_RETRY, quiet=False, order=None):
    body = json.dumps(build_body(category_id, link, after, size, order)).encode("utf-8")
    err = "?"
    for attempt in range(1, retries + 1):
        if is_stopped():
            return None
        gen = _cookie_gen["n"]
        try:
            status, text = post_json(link, body)
            if status != 200:
                err = f"HTTP {status}: {text[:200]!r}"
                if is_challenge(status, text) and refresh_session(gen):
                    continue
                if status in (401, 403):
                    err += " -> Cloudflare/cookie issue: refresh cf_clearance or install curl_cffi"
                elif status == 429:
                    err += " -> rate limited, increase DELAY"
            else:
                data = json.loads(text)
                if data.get("errors"):
                    raise RuntimeError("GraphQL error: " + str(data["errors"][0].get("message")))
                return data["data"]["adSearch"]["ads"]
        except (json.JSONDecodeError, KeyError, TypeError) as e:
            err = f"Failed to parse response: {e!r}"
        except Exception as e:
            err = str(e) or type(e).__name__
        if not quiet:
            log(f"   attempt {attempt}/{retries} failed: {err}")
        if attempt < retries:
            time.sleep(2 * attempt)
    return None


def cursor(offset):
    return base64.b64encode(str(offset).encode()).decode().rstrip("=") if offset else None


def fetch_at(cid, link, offset, size):
    ads = fetch_page(cid, link, cursor(offset), size)
    time.sleep(DELAY)
    return offset, ads


ID_RE = re.compile(r"Z2lkOi8vdGFwL0NhdGVnb3J5[A-Za-z0-9_-]+")


def detect_category_id(slug):
    link = f"{BASE}/elanlar/{slug}"
    html, err = http_get(link)
    if html is None:
        log(f"   Failed to open page ({link}): {err}")
        return None
    best, best_n = None, 0
    for cid in list(dict.fromkeys(ID_RE.findall(html)))[:20]:
        ads = fetch_page(cid, link, None, 24, retries=1, quiet=True)
        if not ads or not ads["nodes"]:
            continue
        paths = [n.get("path") or "" for n in ads["nodes"]]
        if not all(p.startswith(f"/elanlar/{slug}/") for p in paths):
            continue
        subs = {p.split("/")[3] for p in paths if len(p.split("/")) >= 5}
        if len(subs) > best_n:
            best, best_n = cid, len(subs)
    return best


def get_cid(slug):
    cid = CATEGORIES.get(slug) or detect_category_id(slug)
    if not cid:
        log("Category ID not found. Inspect DevTools -> Network -> GetAdSearch -> filters.categoryId.")
        return None
    CATEGORIES[slug] = cid
    return cid


# ======================= DATABASE =======================
def init_db(db):
    db.execute(
        """CREATE TABLE IF NOT EXISTS ads (
            ad_id INTEGER PRIMARY KEY,
            title TEXT, price REAL, region TEXT, path TEXT, shop_id TEXT,
            updated_at TEXT, fetched_at TEXT, url TEXT, category TEXT,
            baxis_sayi INTEGER, details_at TEXT,
            first_seen_at TEXT, last_seen_at TEXT, last_run_id INTEGER,
            is_active INTEGER DEFAULT 1, miss_count INTEGER DEFAULT 0, removed_at TEXT,
            photo_at TEXT
        )"""
    )
    cols = {r[1] for r in db.execute("PRAGMA table_info(ads)")}
    for c, t in (
        ("url", "TEXT"), ("category", "TEXT"), ("baxis_sayi", "INTEGER"), ("details_at", "TEXT"),
        ("first_seen_at", "TEXT"), ("last_seen_at", "TEXT"), ("last_run_id", "INTEGER"),
        ("is_active", "INTEGER DEFAULT 1"), ("miss_count", "INTEGER DEFAULT 0"), ("removed_at", "TEXT"),
        ("photo_at", "TEXT"),
    ):
        if c not in cols:
            db.execute(f"ALTER TABLE ads ADD COLUMN {c} {t}")
    db.execute(
        "UPDATE ads SET first_seen_at=COALESCE(first_seen_at, fetched_at), "
        "last_seen_at=COALESCE(last_seen_at, fetched_at) "
        "WHERE first_seen_at IS NULL OR last_seen_at IS NULL"
    )
    db.execute(
        """CREATE TABLE IF NOT EXISTS runs (
            run_id INTEGER PRIMARY KEY AUTOINCREMENT,
            category TEXT, started_at TEXT, finished_at TEXT,
            complete INTEGER DEFAULT 0, ads_seen INTEGER DEFAULT 0, mode TEXT
        )"""
    )
    if "mode" not in {r[1] for r in db.execute("PRAGMA table_info(runs)")}:
        db.execute("ALTER TABLE runs ADD COLUMN mode TEXT")
    db.execute(
        """CREATE TABLE IF NOT EXISTS snapshots (
            run_id INTEGER NOT NULL, ad_id INTEGER NOT NULL, seen_at TEXT NOT NULL,
            price REAL, updated_at TEXT, baxis_sayi INTEGER,
            PRIMARY KEY (run_id, ad_id)
        ) WITHOUT ROWID"""
    )
    db.execute(
        """CREATE TABLE IF NOT EXISTS events (
            id INTEGER PRIMARY KEY AUTOINCREMENT,
            ad_id INTEGER NOT NULL, run_id INTEGER, event_at TEXT NOT NULL,
            event_type TEXT NOT NULL, old_value TEXT, new_value TEXT
        )"""
    )
    db.execute("CREATE INDEX IF NOT EXISTS idx_snap_ad ON snapshots(ad_id, seen_at)")
    db.execute("CREATE INDEX IF NOT EXISTS idx_events_ad ON events(ad_id, event_at)")
    db.execute("CREATE INDEX IF NOT EXISTS idx_events_type ON events(event_type, event_at)")
    db.execute("CREATE INDEX IF NOT EXISTS idx_ads_cat ON ads(category, is_active)")
    db.execute("CREATE INDEX IF NOT EXISTS idx_ads_details ON ads(is_active, details_at)")
    db.execute(
        """CREATE VIEW IF NOT EXISTS ad_history AS
           SELECT s.ad_id, a.title, a.category, s.run_id, s.seen_at, s.price, s.updated_at, s.baxis_sayi
           FROM snapshots s JOIN ads a USING (ad_id)"""
    )
    db.commit()


def start_run(db, slug, mode):
    cur = db.execute("INSERT INTO runs (category, started_at, mode) VALUES (?, ?, ?)", (slug, now_iso(), mode))
    db.commit()
    return cur.lastrowid


def finish_run(db, run_id, complete, ads_seen):
    db.execute(
        "UPDATE runs SET finished_at=?, complete=?, ads_seen=? WHERE run_id=?",
        (now_iso(), 1 if complete else 0, ads_seen, run_id),
    )
    db.commit()


_PHOTO_MIN_SQL = (
    "CASE WHEN {new} IS NOT NULL AND (photo_at IS NULL OR {new} < photo_at) "
    "THEN {new} ELSE photo_at END"
)


def save(db, nodes, slug, run_id):
    now = now_iso()
    uniq = {int(n["legacyResourceId"]): n for n in nodes}
    ids = list(uniq)

    existing = {}
    for i in range(0, len(ids), 500):
        chunk = ids[i:i + 500]
        q = "SELECT ad_id, price, updated_at, is_active FROM ads WHERE ad_id IN (%s)" % ",".join("?" * len(chunk))
        for r in db.execute(q, chunk):
            existing[r[0]] = r[1:]

    upserts, touches, snaps, events, statuses = [], [], [], [], []
    for aid, n in uniq.items():
        price = to_float(n.get("price"))
        upd = n.get("updatedAt")
        url = BASE + (n.get("path") or "")
        pdate = photo_date((n.get("photo") or {}).get("url"))
        old = existing.get(aid)
        if old is None:
            status = "new"
            events.append((aid, run_id, now, "new", None, None))
        else:
            old_price, old_upd, old_active = old
            changed = False
            if old_active == 0:
                events.append((aid, run_id, now, "reappeared", None, None))
                changed = True
            if old_price != price:
                events.append((
                    aid, run_id, now, "price_change",
                    None if old_price is None else str(old_price),
                    None if price is None else str(price),
                ))
                changed = True
            if old_upd is not None and upd is not None and old_upd != upd:
                events.append((aid, run_id, now, "renewed", old_upd, upd))
                changed = True
            status = "changed" if changed else "same"
        statuses.append((aid, status))
        if status == "same":
            touches.append((now, run_id, pdate, pdate, pdate, aid))
        else:
            upserts.append((
                aid, (n.get("title") or "").strip(), price, n.get("region"), n.get("path"), url, slug,
                (n.get("shop") or {}).get("id"), upd, now, now, now, run_id, pdate,
            ))
            snaps.append((run_id, aid, now, price, upd))

    if upserts:
        db.executemany(
            """INSERT INTO ads (ad_id, title, price, region, path, url, category, shop_id, updated_at,
                                fetched_at, first_seen_at, last_seen_at, last_run_id, is_active, miss_count,
                                photo_at)
               VALUES (?,?,?,?,?,?,?,?,?,?,?,?,?,1,0,?)
               ON CONFLICT(ad_id) DO UPDATE SET
                 title=excluded.title, price=excluded.price, region=excluded.region,
                 path=excluded.path, url=excluded.url, category=excluded.category,
                 shop_id=excluded.shop_id, updated_at=excluded.updated_at,
                 fetched_at=excluded.fetched_at,
                 first_seen_at=COALESCE(first_seen_at, excluded.first_seen_at),
                 last_seen_at=excluded.last_seen_at, last_run_id=excluded.last_run_id,
                 photo_at=""" + _PHOTO_MIN_SQL.format(new="excluded.photo_at") + """,
                 is_active=1, miss_count=0, removed_at=NULL""",
            upserts,
        )
        db.executemany(
            """INSERT INTO snapshots (run_id, ad_id, seen_at, price, updated_at) VALUES (?,?,?,?,?)
               ON CONFLICT(run_id, ad_id) DO UPDATE SET
                 seen_at=excluded.seen_at, price=excluded.price, updated_at=excluded.updated_at""",
            snaps,
        )
    if touches:
        db.executemany(
            "UPDATE ads SET last_seen_at=?, last_run_id=?, miss_count=0, photo_at="
            + _PHOTO_MIN_SQL.format(new="?") + " WHERE ad_id=?",
            touches,
        )
    if events:
        db.executemany(
            "INSERT INTO events (ad_id, run_id, event_at, event_type, old_value, new_value) VALUES (?,?,?,?,?,?)",
            events,
        )
    db.commit()
    return statuses


def check_404(rows):
    def one(r):
        if is_stopped():
            return None
        page, err = http_get(r[1])
        if page is None:
            return r[0] if err == "HTTP 404" else None
        props, views = parse_detail(page)
        return r[0] if is_gone(page, props, views) else None

    with ThreadPoolExecutor(DETAIL_WORKERS) as pool:
        return {a for a in pool.map(one, rows) if a is not None}


def mark_missing(db, slug, run_id, started_at, seen):
    where = "category=? AND is_active=1 AND COALESCE(last_seen_at,'') < ?"
    missing = db.execute(f"SELECT COUNT(*) FROM ads WHERE {where}", (slug, started_at)).fetchone()[0]
    if missing == 0:
        return 0
    if missing > 50 and missing > MAX_MISSING_RATIO * (missing + seen):
        log(f"Warning: {missing} ads missing (seen: {seen}). Skipping removals (possible server error).")
        return 0

    db.execute(f"UPDATE ads SET miss_count=COALESCE(miss_count,0)+1 WHERE {where}", (slug, started_at))
    rows = db.execute(f"SELECT ad_id, url, miss_count, last_seen_at FROM ads WHERE {where}", (slug, started_at)).fetchall()
    gone = {r[0]: r[3] for r in rows if r[2] >= REMOVE_AFTER_MISSES}
    if VERIFY_404 and not is_stopped():
        pend = [r for r in rows if r[0] not in gone][:VERIFY_MAX]
        if pend:
            log(f"Checking {len(pend)} candidate ads for 404/gone...")
            last = {r[0]: r[3] for r in pend}
            for a in check_404(pend):
                gone[a] = last[a]
    if gone:
        now = now_iso()
        db.executemany(
            "INSERT INTO events (ad_id, run_id, event_at, event_type, old_value) VALUES (?,?,?,'removed',?)",
            [(a, run_id, now, last) for a, last in gone.items()],
        )
        db.executemany("UPDATE ads SET is_active=0, removed_at=? WHERE ad_id=?", [(now, a) for a in gone])
    db.commit()
    return len(gone)


# ======================= DETAIL PAGES =======================
RESERVED = {
    "ad_id", "title", "price", "region", "path", "url", "category",
    "shop_id", "updated_at", "fetched_at", "baxis_sayi", "details_at",
    "first_seen_at", "last_seen_at", "last_run_id", "is_active", "miss_count", "removed_at",
    "photo_at",
}


class PropParser(HTMLParser):
    def __init__(self):
        super().__init__()
        self.props = {}
        self._key = None
        self._tag = None
        self._buf = []

    def handle_starttag(self, tag, attrs):
        t = dict(attrs).get("data-testid") or ""
        if t.startswith("properties-item-value-") and self._key is None:
            self._key = t[len("properties-item-value-"):]
            self._tag = tag
            self._buf = []

    def handle_data(self, data):
        if self._key is not None:
            self._buf.append(data)

    def handle_endtag(self, tag):
        if self._key is not None and tag == self._tag:
            self.props[self._key] = " ".join("".join(self._buf).split())
            self._key = None


PROP_MARK = "properties-item-value-"
VIEW_RE = re.compile(r"Baxış\s+sayı\s*:?\s*(?:<[^>]*>\s*)*(\d[\d.,]*(?:[ \u00a0]\d{3})*)")


def find_views(page):
    pos = 0
    for _ in range(300):
        i = page.find("Bax", pos)
        if i == -1:
            return None
        pos = i + 3
        tail = unescape(page[i:i + 250]).replace("\\u0131", "ı").replace("\\u015f", "ş")
        v = VIEW_RE.search(tail)
        if v:
            return int(re.sub(r"\D", "", v.group(1)))
    return None


_dbg = {"n": 0}
_dbg_lock = threading.Lock()


def debug_dump(url, page):
    with _dbg_lock:
        if _dbg["n"] >= 2:
            return
        _dbg["n"] += 1
        n = _dbg["n"]
    fname = os.path.join(APP_DIR, f"debug_views_{n}.html")
    with open(fname, "w", encoding="utf-8") as f:
        f.write(page)
    log(f"   View count not found: {url} (saved to '{fname}')")


def parse_detail(page):
    props = {}
    first = page.find(PROP_MARK)
    if first != -1:
        last = page.rfind(PROP_MARK)
        start = max(page.rfind("<", 0, first), 0)
        p = PropParser()
        p.feed(page[start:last + 3000])
        props = p.props
    return props, find_views(page)


GONE_RE = re.compile(r"elan\s+mövcud\s+deyil", re.I)


def is_gone(page, props, views):
    return views is None and not props and bool(GONE_RE.search(unescape(page)))


_local = threading.local()


def _get_urllib(url, headers):
    redirects = 0
    cur = url
    while True:
        parts = urllib.parse.urlsplit(cur)
        conns = getattr(_local, "conns", None)
        if conns is None:
            conns = _local.conns = {}
        key = (parts.scheme, parts.netloc)
        conn = conns.get(key)
        if conn is None:
            cls = http.client.HTTPSConnection if parts.scheme == "https" else http.client.HTTPConnection
            conn = conns[key] = cls(parts.netloc, timeout=20)
        path = parts.path + ("?" + parts.query if parts.query else "")
        try:
            conn.request("GET", path, headers=headers)
            r = conn.getresponse()
            body = r.read()
        except Exception:
            conn.close()
            conns.pop(key, None)
            raise
        if r.status in (301, 302, 307, 308) and redirects < 3 and r.getheader("Location"):
            cur = urllib.parse.urljoin(cur, r.getheader("Location"))
            redirects += 1
            continue
        break
    if r.status == 200 and r.getheader("Content-Encoding") == "gzip":
        body = gzip.decompress(body)
    return r.status, body.decode("utf-8", "ignore")


def _get_headers():
    h = {
        "User-Agent": UA,
        "Accept": "text/html,application/xhtml+xml,application/xml;q=0.9,*/*;q=0.8",
        "Accept-Language": "en-US,en;q=0.9,az;q=0.8,tr;q=0.7",
        "sec-fetch-dest": "document",
        "sec-fetch-mode": "navigate",
        "sec-fetch-site": "same-origin",
        **SEC_CH,
    }
    if COOKIE:
        h["Cookie"] = COOKIE
    if not HAS_CFFI:
        h["Accept-Encoding"] = "gzip"
    return h


def http_get(url):
    err = "?"
    for attempt in range(1, MAX_RETRY + 1):
        if is_stopped():
            return None, "Stopped"
        gen = _cookie_gen["n"]
        headers = _get_headers()
        try:
            if HAS_CFFI:
                sess = getattr(_local, "sess", None)
                if sess is None or getattr(_local, "sess_gen", -1) != gen:
                    sess = _local.sess = cffi.Session(impersonate="chrome")
                    _local.sess_gen = gen
                r = sess.get(url, headers=headers, timeout=20)
                status, text = r.status_code, r.text
            else:
                status, text = _get_urllib(url, headers)
            if status == 200:
                return text, None
            err = f"HTTP {status}"
            if status == 404:
                return None, err
            if is_challenge(status, text):
                if refresh_session(gen):
                    continue
                err += " (Cloudflare/cookie: refresh cf_clearance or install curl_cffi)"
            elif status == 429:
                err += " (rate limited, lower DETAIL_WORKERS)"
        except Exception as e:
            err = str(e) or type(e).__name__
        time.sleep(attempt)
    return None, err


def fetch_details(db, items, run_id):
    if not items:
        return
    log(f"Fetching detail pages for {len(items)} ads...")
    colmap = {r[1].lower(): r[1] for r in db.execute("PRAGMA table_info(ads)")}
    t0 = time.time()
    ok = bad = found = removed = chg = 0

    def work(item):
        if is_stopped():
            return item[0], item[1], None, None, None, "Stopped"
        ad_id, url = item[0], item[1]
        try:
            page, err = http_get(url)
            if page is None:
                if err == "HTTP 404":
                    return ad_id, url, "GONE", None, None, None
                return ad_id, url, None, None, None, err
            props, views = parse_detail(page)
            if is_gone(page, props, views):
                return ad_id, url, "GONE", None, None, None
            if views is None:
                debug_dump(url, page)
            return ad_id, url, props, views, earliest_photo_date(page), None
        except Exception as e:
            return ad_id, url, None, None, None, repr(e)

    pool = ThreadPoolExecutor(DETAIL_WORKERS)
    try:
        futures = [pool.submit(work, it) for it in items]
        for n, fut in enumerate(as_completed(futures), 1):
            ad_id, url, props, views, pdate, err = fut.result()
            if props is None:
                bad += 1
                if err != "Stopped" and bad <= 5:
                    log(f"   ERROR {url}: {err}")
                continue
            if props == "GONE":
                now = now_iso()
                row = db.execute("SELECT last_seen_at FROM ads WHERE ad_id=? AND is_active=1", (ad_id,)).fetchone()
                if row:
                    db.execute(
                        "INSERT INTO events (ad_id, run_id, event_at, event_type, old_value) VALUES (?,?,?,'removed',?)",
                        (ad_id, run_id, now, row[0]),
                    )
                    db.execute(
                        "UPDATE ads SET is_active=0, removed_at=?, details_at=? WHERE ad_id=?",
                        (now, now, ad_id),
                    )
                    removed += 1
                continue
            if props or views is not None:
                found += 1

            cur = db.execute("SELECT * FROM ads WHERE ad_id=?", (ad_id,))
            row = cur.fetchone()
            old = {d[0]: v for d, v in zip(cur.description, row)} if row else {}
            now = now_iso()
            sets = {"details_at": now}
            if views is not None:
                sets["baxis_sayi"] = views
            new_props = {}
            for label, val in props.items():
                key = label.replace('"', "").strip()
                if not key:
                    continue
                if key.lower() in RESERVED:
                    key += "_prop"
                col = colmap.get(key.lower())
                if col is None:
                    col = key
                    db.execute(f'ALTER TABLE ads ADD COLUMN "{col}" TEXT')
                    colmap[col.lower()] = col
                new_props[col] = val
            sets.update(new_props)

            changes = []
            for col, val in new_props.items():
                o = old.get(col)
                if o not in (None, "") and o != val:
                    changes.append((col, o, val))
            if new_props:
                for col in [c for c in colmap.values() if c.lower() not in RESERVED]:
                    if col not in new_props and old.get(col) not in (None, ""):
                        changes.append((col, old[col], ""))
                        sets[col] = None
            if changes:
                db.executemany(
                    "INSERT INTO events (ad_id, run_id, event_at, event_type, old_value, new_value) "
                    "VALUES (?,?,?,'detail_change',?,?)",
                    [(ad_id, run_id, now, f"{c}: {o}", f"{c}: {nv}") for c, o, nv in changes],
                )
                chg += 1

            db.execute(
                "UPDATE ads SET " + ", ".join(f'"{c}"=?' for c in sets) + " WHERE ad_id=?",
                [*sets.values(), ad_id],
            )
            if pdate:
                db.execute(
                    "UPDATE ads SET photo_at=? WHERE ad_id=? AND (photo_at IS NULL OR ? < photo_at)",
                    (pdate, ad_id, pdate),
                )
            if views is not None:
                db.execute(
                    """INSERT INTO snapshots (run_id, ad_id, seen_at, price, updated_at, baxis_sayi)
                       SELECT ?, ad_id, ?, price, updated_at, ? FROM ads WHERE ad_id=?
                       ON CONFLICT(run_id, ad_id) DO UPDATE SET baxis_sayi=excluded.baxis_sayi""",
                    (run_id, now_iso(), views, ad_id),
                )
            ok += 1
            if n % 200 == 0:
                db.commit()
                log(f"   details {n}/{len(items)} | {n / max(time.time() - t0, 0.01):.1f} ads/s")
            if is_stopped():
                break
    finally:
        pool.shutdown(wait=False, cancel_futures=True)
        db.commit()
    log(
        f"   details done: {ok} ok, {bad} errors, {chg} changed, {removed} removed | "
        f"{time.time() - t0:.0f}s"
    )
    if ok and not found:
        log("Warning: no properties or view counts found on detail pages.")


# ======================= MODES =======================
def print_events(db, run_id, slug, extra=""):
    ev = dict(
        db.execute("SELECT event_type, COUNT(*) FROM events WHERE run_id=? GROUP BY event_type", (run_id,)).fetchall()
    )
    log(
        f"Summary {slug}{extra}: new {ev.get('new', 0)} | price_change {ev.get('price_change', 0)} | "
        f"renewed {ev.get('renewed', 0)} | detail_change {ev.get('detail_change', 0)} | "
        f"removed {ev.get('removed', 0)} | reappeared {ev.get('reappeared', 0)}"
    )


def run_full(db, slug, limit, with_details):
    link = f"{BASE}/elanlar/{slug}"
    log(f"\n=== {slug} (FULL) ===")
    cid = get_cid(slug)
    if not cid:
        return False
    started = now_iso()
    run_id = start_run(db, slug, "full")
    t0 = time.time()

    first = fetch_page(cid, link, None, PAGE_SIZE)
    if first is None or not first["nodes"]:
        log("Failed to fetch first page.")
        finish_run(db, run_id, False, 0)
        return False
    step = len(first["nodes"])
    if step < PAGE_SIZE:
        log(f"Server cap is {step} ads per page")

    stats = Counter()

    def handle(nodes):
        for _, st in save(db, nodes, slug, run_id):
            stats[st] += 1

    nodes0 = first["nodes"][:limit]
    handle(nodes0)
    saved = len(nodes0)
    offset = step
    done = not first["pageInfo"].get("hasNextPage")
    complete = done and step <= limit

    with ThreadPoolExecutor(WORKERS) as pool:
        while saved < limit and not done and not is_stopped():
            offsets = [offset + i * step for i in range(WORKERS)]
            for off, ads in pool.map(lambda o: fetch_at(cid, link, o, step), offsets):
                if is_stopped():
                    done = True
                    break
                if ads is None:
                    log(f"Failed at offset {off}, stopping (run marked incomplete).")
                    done = True
                    break
                nodes = ads["nodes"][: limit - saved]
                if not nodes:
                    log("Empty page received, end of list.")
                    complete = True
                    done = True
                    break
                handle(nodes)
                saved += len(nodes)
                if not ads["pageInfo"].get("hasNextPage"):
                    log("Reached last page.")
                    complete = len(nodes) == len(ads["nodes"])
                    done = True
                    break
                if saved >= limit:
                    log(f"LIMIT ({limit}) reached, run marked incomplete (removals skipped).")
                    done = True
                    break
            offset += WORKERS * step
            log(
                f"total {saved} | new {stats['new']} | changed {stats['changed']} | "
                f"{saved / max(time.time() - t0, 0.01):.0f} ads/s"
            )

    if complete and not is_stopped():
        removed = mark_missing(db, slug, run_id, started, saved)
        log(f"Marked as removed: {removed}")
    else:
        log("Skipping removal check (run incomplete or stopped).")
    finish_run(db, run_id, complete, saved)

    if with_details and not is_stopped():
        items = db.execute("SELECT ad_id, url FROM ads WHERE category=? AND is_active=1", (slug,)).fetchall()
        fetch_details(db, items, run_id)
    print_events(db, run_id, slug)
    return True


def run_details(db, slugs, limit):
    q = "SELECT ad_id, url FROM ads WHERE is_active=1"
    params = []
    if slugs:
        q += " AND category IN (%s)" % ",".join("?" * len(slugs))
        params += slugs
    q += " ORDER BY (details_at IS NULL) DESC, details_at ASC LIMIT ?"
    params.append(limit)
    items = db.execute(q, params).fetchall()
    log(f"\n=== DETAILS === {len(items)} ads")
    if not items:
        return
    run_id = start_run(db, "details", "details")
    fetch_details(db, items, run_id)
    finish_run(db, run_id, False, len(items))
    print_events(db, run_id, "details")


# ======================= EXCEL / CLI =======================
XLSX_BASE = [
    "ad_id", "title", "price", "region", "updated_at", "baxis_sayi", "url", "category", "shop_id",
    "photo_at", "first_seen_at", "last_seen_at", "is_active", "removed_at", "fetched_at",
]


def export_excel(db, slug, out_path=None):
    from openpyxl import Workbook

    prop_cols = [r[1] for r in db.execute("PRAGMA table_info(ads)") if r[1] not in RESERVED]
    used = [
        c for c in prop_cols
        if db.execute(f'SELECT 1 FROM ads WHERE category=? AND "{c}" IS NOT NULL AND "{c}"<>\'\' LIMIT 1', (slug,)).fetchone()
    ]
    cols = XLSX_BASE + used
    wb = Workbook(write_only=True)
    ws = wb.create_sheet(slug[:31])
    ws.append(cols)
    n = 0
    for row in db.execute(
        "SELECT " + ", ".join(f'"{c}"' for c in cols) + " FROM ads WHERE category=? ORDER BY rowid",
        (slug,),
    ):
        ws.append(row)
        n += 1
    name = out_path or os.path.join(APP_DIR, datetime.now().strftime(f"tapaz_{slug}_%Y-%m-%d_%H%M.xlsx"))
    wb.save(name)
    log(f"Excel exported: {name} ({n} ads)")
    return name


def parse_cats(raw):
    slugs = list(CATEGORIES)
    chosen = []
    for tok in re.split(r"[,\s]+", (raw or "").strip()):
        t = tok.lower()
        if not t:
            continue
        if t in ("hamisi", "hamısı", "all") or t == str(len(slugs) + 1):
            return slugs
        if t.isdigit() and 1 <= int(t) <= len(slugs):
            chosen.append(slugs[int(t) - 1])
        elif "/elanlar/" in t:
            sl = t.split("/elanlar/")[1].split("/")[0].split("?")[0]
            if sl:
                chosen.append(sl)
        elif t in CATEGORIES:
            chosen.append(t)
        else:
            log(f"Unrecognized category: {tok}")
    return list(dict.fromkeys(chosen))


def execute_job(mode, cats, db_path=DB_FILE, limit=None, no_details=False):
    global DB_FILE, WORKERS, DETAIL_WORKERS, DELAY, AUTO_COOKIE
    DB_FILE = db_path
    reset_stop()
    _cookie_gen["fails"] = 0
    _dbg["n"] = 0
    load_saved_session()

    if mode == "excel":
        try:
            import openpyxl  # noqa: F401
        except ImportError:
            log("Missing dependency: pip install openpyxl")
            return []

    db = sqlite3.connect(DB_FILE, timeout=60)
    db.execute("PRAGMA journal_mode=WAL")
    db.execute("PRAGMA synchronous=NORMAL")
    init_db(db)
    t0 = time.time()
    failed = []
    try:
        if mode == "details":
            run_details(db, cats, limit or 10 ** 9)
        else:
            for slug in cats:
                if is_stopped():
                    break
                try:
                    if mode == "full":
                        ok = run_full(db, slug, limit or 10 ** 9, DETAILS and not no_details)
                    else:
                        export_excel(db, slug)
                        ok = True
                    db.commit()
                    if not ok:
                        failed.append(slug)
                except Exception as e:
                    db.commit()
                    failed.append(slug)
                    log(f"ERROR in {slug}: {e!r} (previous data preserved).")

        total = db.execute("SELECT COUNT(*) FROM ads").fetchone()[0]
        snaps = db.execute("SELECT COUNT(*) FROM snapshots").fetchone()[0]
        log(f"\nDB total: {total} unique ads, {snaps} snapshots ({DB_FILE}) | {time.time() - t0:.0f}s")
        for cat, n, act in db.execute("SELECT category, COUNT(*), SUM(is_active) FROM ads GROUP BY category"):
            log(f"   {cat}: {n} ads ({act} active)")
        if failed:
            log(f"Incomplete categories: {', '.join(failed)}")
    finally:
        db.commit()
        db.close()
    return failed


# ======================= TKINTER GUI =======================
class TapAzGUI:
    def __init__(self, root):
        self.root = root
        self.root.title("tap.az Tracker")
        self.root.geometry("920x660")
        self.msg_queue = queue.Queue()
        self.worker_thread = None

        self.mode_var = tk.StringVar(value="full")
        self.db_var = tk.StringVar(value=DB_FILE)
        self.limit_var = tk.StringVar(value="")
        self.no_details_var = tk.BooleanVar(value=False)
        self.auto_cookie_var = tk.BooleanVar(value=AUTO_COOKIE)
        self.workers_var = tk.StringVar(value=str(WORKERS))
        self.detail_workers_var = tk.StringVar(value=str(DETAIL_WORKERS))
        self.delay_var = tk.StringVar(value=str(DELAY))
        self.cat_vars = {slug: tk.BooleanVar(value=(i == 0)) for i, slug in enumerate(CATEGORIES)}

        self._build_ui()
        set_log_sink(self._enqueue_log)
        log(f"Python: {sys.executable}")
        log(f"Data folder: {APP_DIR}")
        if not HAS_CFFI:
            log("WARNING: curl_cffi is not installed for this Python -> HTTP 403 is likely.")
            log(f'Install: "{sys.executable}" -m pip install curl_cffi')
        self.refresh_stats()
        self.root.after(100, self._poll_queue)

    def _enqueue_log(self, msg):
        self.msg_queue.put(("log", msg))

    def _poll_queue(self):
        try:
            while True:
                kind, payload = self.msg_queue.get_nowait()
                if kind == "log":
                    self.log_box.configure(state="normal")
                    self.log_box.insert("end", payload + "\n")
                    self.log_box.see("end")
                    self.log_box.configure(state="disabled")
                elif kind == "done":
                    self.start_btn.configure(state="normal")
                    self.stop_btn.configure(state="disabled")
                    self.status_var.set("Idle")
                    self.refresh_stats()
        except queue.Empty:
            pass
        self.root.after(100, self._poll_queue)

    def _build_ui(self):
        top = ttk.Frame(self.root, padding=10)
        top.pack(fill="x")

        # Mode & DB row
        ttk.Label(top, text="Mode:").grid(row=0, column=0, sticky="w")
        for idx, (label, val) in enumerate([("Full", "full"), ("Details Only", "details"), ("Excel Export", "excel")]):
            ttk.Radiobutton(top, text=label, variable=self.mode_var, value=val).grid(row=0, column=1 + idx, sticky="w", padx=4)

        ttk.Label(top, text="DB File:").grid(row=0, column=4, sticky="e", padx=(16, 4))
        ttk.Entry(top, textvariable=self.db_var, width=22).grid(row=0, column=5, sticky="w")
        ttk.Button(top, text="Browse", command=self._browse_db).grid(row=0, column=6, padx=4)

        # Categories
        cat_frame = ttk.LabelFrame(self.root, text="Categories", padding=8)
        cat_frame.pack(fill="x", padx=10)
        for i, slug in enumerate(CATEGORIES):
            ttk.Checkbutton(cat_frame, text=slug, variable=self.cat_vars[slug]).grid(row=0, column=i, sticky="w", padx=6)
        ttk.Button(cat_frame, text="All", command=lambda: self._set_all_cats(True)).grid(row=0, column=len(CATEGORIES), padx=8)
        ttk.Button(cat_frame, text="None", command=lambda: self._set_all_cats(False)).grid(row=0, column=len(CATEGORIES) + 1)

        # Options
        opts = ttk.LabelFrame(self.root, text="Options", padding=8)
        opts.pack(fill="x", padx=10, pady=6)
        ttk.Label(opts, text="Limit:").grid(row=0, column=0, sticky="w")
        ttk.Entry(opts, textvariable=self.limit_var, width=10).grid(row=0, column=1, padx=4)
        ttk.Label(opts, text="List Workers:").grid(row=0, column=2, sticky="e", padx=(12, 2))
        ttk.Entry(opts, textvariable=self.workers_var, width=6).grid(row=0, column=3, padx=2)
        ttk.Label(opts, text="Detail Workers:").grid(row=0, column=4, sticky="e", padx=(12, 2))
        ttk.Entry(opts, textvariable=self.detail_workers_var, width=6).grid(row=0, column=5, padx=2)
        ttk.Label(opts, text="Delay (s):").grid(row=0, column=6, sticky="e", padx=(12, 2))
        ttk.Entry(opts, textvariable=self.delay_var, width=6).grid(row=0, column=7, padx=2)
        ttk.Checkbutton(opts, text="No Details", variable=self.no_details_var).grid(row=0, column=8, padx=(12, 4))
        ttk.Checkbutton(opts, text="Auto Cookie", variable=self.auto_cookie_var).grid(row=0, column=9, padx=4)

        # Actions
        btns = ttk.Frame(self.root, padding=(10, 0, 10, 6))
        btns.pack(fill="x")
        self.start_btn = ttk.Button(btns, text="Start", command=self.start_job)
        self.start_btn.pack(side="left", padx=(0, 6))
        self.stop_btn = ttk.Button(btns, text="Stop", command=request_stop, state="disabled")
        self.stop_btn.pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Refresh Stats", command=self.refresh_stats).pack(side="left", padx=(0, 6))
        ttk.Button(btns, text="Clear Logs", command=self._clear_logs).pack(side="left")
        self.status_var = tk.StringVar(value="Idle")
        ttk.Label(btns, textvariable=self.status_var).pack(side="right")

        # Notebook: Logs & Stats
        nb = ttk.Notebook(self.root)
        nb.pack(fill="both", expand=True, padx=10, pady=(0, 10))

        log_tab = ttk.Frame(nb)
        nb.add(log_tab, text="Logs")
        self.log_box = ScrolledText(log_tab, state="disabled", font=("Consolas", 9))
        self.log_box.pack(fill="both", expand=True)

        stats_tab = ttk.Frame(nb, padding=8)
        nb.add(stats_tab, text="Database Stats")
        self.stats_summary = ttk.Label(stats_tab, text="")
        self.stats_summary.pack(anchor="w", pady=(0, 6))
        self.stats_tree = ttk.Treeview(stats_tab, columns=("cat", "total", "active"), show="headings", height=12)
        for col, title in [("cat", "Category"), ("total", "Total Ads"), ("active", "Active Ads")]:
            self.stats_tree.heading(col, text=title)
        self.stats_tree.pack(fill="both", expand=True)

    def _browse_db(self):
        p = filedialog.asksaveasfilename(defaultextension=".db", filetypes=[("SQLite DB", "*.db"), ("All files", "*.*")])
        if p:
            self.db_var.set(p)

    def _set_all_cats(self, val):
        for v in self.cat_vars.values():
            v.set(val)

    def _clear_logs(self):
        self.log_box.configure(state="normal")
        self.log_box.delete("1.0", "end")
        self.log_box.configure(state="disabled")

    def refresh_stats(self):
        path = self.db_var.get().strip() or DB_FILE
        for item in self.stats_tree.get_children():
            self.stats_tree.delete(item)
        if not os.path.exists(path):
            self.stats_summary.configure(text="Database not created yet. Press Start.")
            return
        db = None
        try:
            db = sqlite3.connect(path, timeout=1)
            total = db.execute("SELECT COUNT(*) FROM ads").fetchone()[0]
            snaps = db.execute("SELECT COUNT(*) FROM snapshots").fetchone()[0]
            events = db.execute("SELECT COUNT(*) FROM events").fetchone()[0]
            self.stats_summary.configure(text=f"Ads: {total} | Snapshots: {snaps} | Events: {events}")
            for cat, n, act in db.execute("SELECT category, COUNT(*), COALESCE(SUM(is_active),0) FROM ads GROUP BY category"):
                self.stats_tree.insert("", "end", values=(cat, n, act))
        except Exception as e:
            self.stats_summary.configure(text=f"Stats error: {e}")
        finally:
            if db is not None:
                db.close()

    def start_job(self):
        global WORKERS, DETAIL_WORKERS, DELAY, AUTO_COOKIE
        mode = self.mode_var.get()
        cats = [s for s, v in self.cat_vars.items() if v.get()]
        if mode in ("full", "excel") and not cats:
            messagebox.showwarning("Missing Category", "Select at least one category.")
            return
        try:
            WORKERS = max(1, int(self.workers_var.get()))
            DETAIL_WORKERS = max(1, int(self.detail_workers_var.get()))
            DELAY = max(0.0, float(self.delay_var.get()))
        except ValueError:
            messagebox.showerror("Invalid Input", "Workers and delay must be valid numbers.")
            return
        limit = None
        if self.limit_var.get().strip():
            try:
                limit = int(self.limit_var.get().strip())
            except ValueError:
                messagebox.showerror("Invalid Limit", "Limit must be an integer.")
                return
        AUTO_COOKIE = self.auto_cookie_var.get()
        db_path = self.db_var.get().strip() or DB_FILE
        no_details = self.no_details_var.get()

        self.start_btn.configure(state="disabled")
        self.stop_btn.configure(state="normal")
        self.status_var.set(f"Running ({mode})...")

        def run():
            try:
                execute_job(mode, cats, db_path=db_path, limit=limit, no_details=no_details)
            except Exception:
                log("ERROR:\n" + traceback.format_exc())
            finally:
                self.msg_queue.put(("done", None))

        self.worker_thread = threading.Thread(target=run, daemon=True)
        self.worker_thread.start()


def main():
    ap = argparse.ArgumentParser(description="tap.az tracker")
    ap.add_argument("mode", nargs="?", choices=["full", "details", "excel"])
    ap.add_argument("-c", "--cats", help="categories: 'all', indices, or slugs (comma-separated)")
    ap.add_argument("--limit", type=int, help="full: max ads; details: max detail pages")
    ap.add_argument("--no-details", action="store_true", help="skip detail pages during full run")
    ap.add_argument("--db", default=DB_FILE, help="SQLite database path")
    args = ap.parse_args()

    if args.mode is None:
        if not HAS_TK:
            print("tkinter is not available in this Python environment.")
            return
        root = tk.Tk()
        TapAzGUI(root)
        root.mainloop()
        return

    if not HAS_CFFI:
        log("curl_cffi not installed (using urllib). On 403 try: pip install curl_cffi")
    cats = parse_cats(args.cats) if args.cats else []
    if args.mode in ("full", "excel") and not cats:
        log("No category selected. Example: -c all or -c elektronika,neqliyyat")
        return
    execute_job(args.mode, cats, db_path=args.db, limit=args.limit, no_details=args.no_details)


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
Authenticate with Discogs (OAuth 1.0a) and export your seller inventory.

Setup:
    pip install requests requests-oauthlib
    1. Create an app at https://www.discogs.com/settings/developers
    2. export DISCOGS_CONSUMER_KEY=...   DISCOGS_CONSUMER_SECRET=...
    3. python discogs_export.py

First run opens the Discogs authorization page; paste the verifier code back.
Tokens are cached in ~/.discogs_tokens.json so later runs are non-interactive.

Modes:
    --mode export    (default) Uses Discogs' inventory export (POST /inventory/export),
                     polls until ready, downloads the official CSV.
    --mode listings  Pages through GET /users/{username}/inventory and writes
                     a CSV/JSON yourself (useful if the export endpoint is rate limited).
    --mode collection  Pages through your collection (all folders by default, or
                     --folder ID) and writes an Excel file (needs `pip install openpyxl`):
                       - "Collection" tab: your items
                       - "Details" tab: GET /database/search result per release
                       - "Release Details" tab: GET /releases/{id} per release
                         (tracklist, credits, identifiers, notes, community stats)
                       - "Tracks & BPM" tab (with --bpm): one row per track, BPM looked up
                         on Deezer (no key needed). If GETSONGBPM_API_KEY is set, GetSongBPM
                         fills in tracks Deezer has no BPM for (a link back to
                         getsongbpm.com is required by their terms)
                     Use --no-details / --no-releases to skip a tab, --out x.csv for
                     CSV (Collection only), or --json for raw JSON.
"""
import argparse
import csv
import difflib
import io
import json
import os
import re
import sys
import threading
import time
import webbrowser
from collections import Counter
from concurrent.futures import FIRST_COMPLETED, ThreadPoolExecutor, wait
from pathlib import Path

import requests
from requests_oauthlib import OAuth1, OAuth1Session

API = "https://api.discogs.com"
REQUEST_TOKEN_URL = f"{API}/oauth/request_token"
ACCESS_TOKEN_URL = f"{API}/oauth/access_token"
AUTHORIZE_URL = "https://www.discogs.com/oauth/authorize"
USER_AGENT = "DiscogsConnect/1.0"  # Discogs requires a UA
TOKEN_FILE = Path.home() / ".discogs_tokens.json"


# ---------------------------------------------------------------- auth
def get_consumer():
    key = os.environ.get("DISCOGS_CONSUMER_KEY")
    secret = os.environ.get("DISCOGS_CONSUMER_SECRET")
    if not key or not secret:
        sys.exit("Set DISCOGS_CONSUMER_KEY and DISCOGS_CONSUMER_SECRET first.")
    return key, secret


def authorize(consumer_key, consumer_secret):
    """Run the 3-legged OAuth flow and return (token, secret)."""
    oauth = OAuth1Session(consumer_key, client_secret=consumer_secret, callback_uri="oob")
    oauth.headers.update({"User-Agent": USER_AGENT})
    oauth.fetch_request_token(REQUEST_TOKEN_URL)
    url = oauth.authorization_url(AUTHORIZE_URL)
    print(f"Open this URL and authorize the app:\n  {url}")
    try:
        webbrowser.open(url)
    except Exception:
        pass
    verifier = input("Paste the verification code: ").strip()
    tokens = oauth.fetch_access_token(ACCESS_TOKEN_URL, verifier=verifier)
    return tokens["oauth_token"], tokens["oauth_token_secret"]


def get_auth(force=False):
    ck, cs = get_consumer()
    if TOKEN_FILE.exists() and not force:
        saved = json.loads(TOKEN_FILE.read_text())
        token, secret = saved["token"], saved["secret"]
    else:
        token, secret = authorize(ck, cs)
        TOKEN_FILE.write_text(json.dumps({"token": token, "secret": secret}))
        TOKEN_FILE.chmod(0o600)
        print(f"Tokens saved to {TOKEN_FILE}")
    return OAuth1(ck, client_secret=cs, resource_owner_key=token, resource_owner_secret=secret)


# ---------------------------------------------------------------- http
def request(session, auth, method, url, **kw):
    """HTTP call with Discogs rate-limit handling (60 req/min authenticated).
    Retries 429s, 5xx server errors and dropped connections with a growing wait."""
    kw.setdefault("timeout", 60)
    attempts = 6
    for attempt in range(attempts):
        wait = 15 * (attempt + 1)
        try:
            r = session.request(method, url, auth=auth, **kw)
        except (requests.ConnectionError, requests.Timeout) as e:
            if attempt == attempts - 1:
                raise
            print(f"{type(e).__name__} talking to Discogs, retrying in {wait}s...")
            time.sleep(wait)
            continue
        if r.status_code == 429 or r.status_code >= 500:
            if attempt == attempts - 1:
                break
            reason = "Rate limited" if r.status_code == 429 else f"Discogs HTTP {r.status_code}"
            print(f"{reason}, waiting {wait}s...")
            time.sleep(wait)
            continue
        remaining = r.headers.get("X-Discogs-Ratelimit-Remaining")
        if remaining is not None and int(remaining) <= 1:
            time.sleep(10)
        r.raise_for_status()
        return r
    r.raise_for_status()
    raise RuntimeError("Too many rate-limit retries")


def get_username(session, auth):
    return request(session, auth, "GET", f"{API}/oauth/identity").json()["username"]


# ---------------------------------------------------------------- export mode
def export_inventory(session, auth, out_path, poll_every=10, timeout=1800):
    r = request(session, auth, "POST", f"{API}/inventory/export")
    export_id = r.headers.get("Location", "").rstrip("/").split("/")[-1]
    if not export_id:
        sys.exit(f"Could not determine export id. Response: {r.status_code} {r.text}")
    print(f"Export requested (id {export_id}). Waiting for it to finish...")

    start = time.time()
    while True:
        info = request(session, auth, "GET", f"{API}/inventory/export/{export_id}").json()
        status = info.get("status")
        print(f"  status: {status}")
        if status in ("success", "completed", "finished"):
            break
        if status in ("failed", "error"):
            sys.exit(f"Export failed: {info}")
        if time.time() - start > timeout:
            sys.exit("Timed out waiting for export.")
        time.sleep(poll_every)

    dl = request(session, auth, "GET", f"{API}/inventory/export/{export_id}/download", stream=True)
    with open(out_path, "wb") as f:
        for chunk in dl.iter_content(8192):
            f.write(chunk)
    print(f"Saved {out_path}")


# ---------------------------------------------------------------- listings mode
def flatten_listing(l):
    rel = l.get("release", {})
    return {
        "listing_id": l.get("id"),
        "status": l.get("status"),
        "price": (l.get("price") or {}).get("value"),
        "currency": (l.get("price") or {}).get("currency"),
        "condition": l.get("condition"),
        "sleeve_condition": l.get("sleeve_condition"),
        "format": rel.get("format"),
        "release_id": rel.get("id"),
        "artist": rel.get("artist"),
        "title": rel.get("title"),
        "year": rel.get("year"),
        "catalog_number": rel.get("catalog_number"),
        "comments": l.get("comments"),
        "external_id": l.get("external_id"),
        "location": l.get("location"),
        "posted": l.get("posted"),
        "allow_offers": l.get("allow_offers"),
        "uri": l.get("uri"),
    }


def export_listings(session, auth, out_path, as_json=False):
    username = get_username(session, auth)
    print(f"Fetching inventory for {username}...")
    listings, page = [], 1
    while True:
        data = request(
            session, auth, "GET", f"{API}/users/{username}/inventory",
            params={"page": page, "per_page": 100},
        ).json()
        listings.extend(data.get("listings", []))
        pages = data.get("pagination", {}).get("pages", 1)
        print(f"  page {page}/{pages} ({len(listings)} listings)")
        if page >= pages:
            break
        page += 1

    if as_json:
        Path(out_path).write_text(json.dumps(listings, indent=2))
    else:
        rows = [flatten_listing(l) for l in listings]
        with open(out_path, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=list(rows[0].keys()) if rows else ["listing_id"])
            w.writeheader()
            w.writerows(rows)
    print(f"Saved {len(listings)} listings to {out_path}")


# ---------------------------------------------------------------- collection mode
def flatten_collection_item(item, folder_names, field_names):
    info = item.get("basic_information", {})
    artist_list = info.get("artists", [])
    artists = ", ".join(a.get("name", "") for a in artist_list)
    # The first credited artist on its own: names can contain commas
    # ("Crosby, Stills, Nash & Young"), so splitting "artist" on ", " is not safe.
    primary_artist = _clean_artist(artist_list[0].get("name")) if artist_list else ""
    labels = ", ".join(
        f"{l.get('name', '')} ({l.get('catno', '')})" for l in info.get("labels", [])
    )
    formats = ", ".join(
        f"{f.get('name', '')}"
        + (f" [{', '.join(f.get('descriptions', []))}]" if f.get("descriptions") else "")
        for f in info.get("formats", [])
    )
    row = {
        "instance_id": item.get("instance_id"),
        "release_id": info.get("id"),
        "folder": folder_names.get(item.get("folder_id"), item.get("folder_id")),
        "date_added": item.get("date_added"),
        "rating": item.get("rating"),
        "artist": artists,
        "primary_artist": primary_artist,
        "title": info.get("title"),
        "year": info.get("year"),
        "labels": labels,
        "formats": formats,
        "genres": ", ".join(info.get("genres", [])),
        "styles": ", ".join(info.get("styles", [])),
        "master_id": info.get("master_id"),
        "resource_url": info.get("resource_url"),
    }
    # Custom collection fields (Media Condition, Sleeve Condition, Notes, ...)
    for n in item.get("notes", []) or []:
        row[field_names.get(n.get("field_id"), f"field_{n.get('field_id')}")] = n.get("value")
    return row


DETAILS_CACHE = Path("discogs_details_cache.json")


def _clean_artist(name):
    """Drop Discogs disambiguation suffixes like 'Nirvana (2)'."""
    return re.sub(r"\s\(\d+\)$", "", name or "").strip()


def _join(v):
    if isinstance(v, list):
        return "; ".join(str(x) for x in v)
    return v


def flatten_search_result(res):
    community = res.get("community") or {}
    return {
        "id": res.get("id"),
        "type": res.get("type"),
        "title": res.get("title"),
        "year": res.get("year"),
        "country": res.get("country"),
        "format": _join(res.get("format")),
        "format_quantity": res.get("format_quantity"),
        "label": _join(res.get("label")),
        "catno": res.get("catno"),
        "genre": _join(res.get("genre")),
        "style": _join(res.get("style")),
        "barcode": _join(res.get("barcode")),
        "master_id": res.get("master_id"),
        "master_url": res.get("master_url"),
        "community_have": community.get("have"),
        "community_want": community.get("want"),
        "uri": res.get("uri"),
        "resource_url": res.get("resource_url"),
        "cover_image": res.get("cover_image"),
        "thumb": res.get("thumb"),
    }


def search_release_details(session, auth, info):
    """Use GET /database/search to find the release. Returns (match_quality, flat_dict|None)."""
    rid = info.get("id")
    title = info.get("title", "")
    artists = info.get("artists") or []
    artist = _clean_artist(artists[0].get("name")) if artists else ""
    if artist.lower() == "various":
        artist = ""
    labels = info.get("labels") or []
    catno = labels[0].get("catno", "") if labels else ""
    if catno.lower() == "none":
        catno = ""

    base = {"type": "release", "per_page": 50}
    attempts = [
        {**base, "artist": artist, "release_title": title, "catno": catno},
        {**base, "artist": artist, "release_title": title},
        {**base, "release_title": title},
    ]
    seen, fallback = set(), None
    for params in attempts:
        params = {k: v for k, v in params.items() if v not in ("", None)}
        key = json.dumps(params, sort_keys=True)
        if key in seen:
            continue
        seen.add(key)
        results = request(session, auth, "GET", f"{API}/database/search", params=params).json().get("results", [])
        for res in results:
            if res.get("id") == rid:
                return "exact id match", flatten_search_result(res)
        if results and fallback is None:
            fallback = results[0]
    if fallback:
        return "closest guess (id not in results)", flatten_search_result(fallback)
    return "not found", None


def fetch_details(session, auth, items):
    """One search per unique release id; cached on disk so reruns can resume."""
    cache = json.loads(DETAILS_CACHE.read_text()) if DETAILS_CACHE.exists() else {}
    unique = {}
    for it in items:
        info = it.get("basic_information", {})
        unique.setdefault(info.get("id"), info)
    print(f"Fetching search details for {len(unique)} unique releases...")
    rows = []
    for n, (rid, info) in enumerate(unique.items(), 1):
        key = str(rid)
        # Errors are cached so the row still shows why it is empty, but retried on the next run
        if key not in cache or str(cache[key].get("match", "")).startswith("error"):
            try:
                match, flat = search_release_details(session, auth, info)
            except requests.HTTPError as e:
                match, flat = f"error: {e}", None
            cache[key] = {"match": match, "data": flat}
            if n % 25 == 0:
                DETAILS_CACHE.write_text(json.dumps(cache))
        entry = cache[key]
        row = {"release_id": rid, "collection_title": info.get("title"), "match": entry["match"]}
        row.update(entry["data"] or {})
        rows.append(row)
        if n % 10 == 0 or n == len(unique):
            print(f"  {n}/{len(unique)}")
    DETAILS_CACHE.write_text(json.dumps(cache))
    return rows


RELEASE_CACHE = Path("discogs_release_cache.json")


def flatten_release(rel):
    """Flatten a GET /releases/{id} payload into one spreadsheet row."""
    tracklist = "\n".join(
        " ".join(
            x for x in (
                (t.get("position") or "").strip(),
                t.get("title", ""),
                f"({t['duration']})" if t.get("duration") else "",
            ) if x
        )
        for t in rel.get("tracklist", [])
    )
    credits = "\n".join(
        f"{a.get('role', '')}: {_clean_artist(a.get('name'))}" for a in rel.get("extraartists", [])
    )
    identifiers = "\n".join(
        f"{i.get('type', '')}: {i.get('value', '')}"
        + (f" ({i['description']})" if i.get("description") else "")
        for i in rel.get("identifiers", [])
    )
    formats = "; ".join(
        f"{f.get('qty', '')}x {f.get('name', '')}"
        + (f" [{', '.join(f.get('descriptions', []))}]" if f.get("descriptions") else "")
        + (f" ({f['text']})" if f.get("text") else "")
        for f in rel.get("formats", [])
    )
    labels = "; ".join(
        f"{l.get('name', '')} ({l.get('catno', '')})" for l in rel.get("labels", [])
    )
    companies = "\n".join(
        f"{c.get('entity_type_name', '')}: {c.get('name', '')}" for c in rel.get("companies", [])
    )
    community = rel.get("community") or {}
    rating = community.get("rating") or {}
    return {
        "release_id": rel.get("id"),
        "title": rel.get("title"),
        "artists": ", ".join(_clean_artist(a.get("name")) for a in rel.get("artists", [])),
        "year": rel.get("year"),
        "released": rel.get("released"),
        "country": rel.get("country"),
        "labels": labels,
        "formats": formats,
        "genres": "; ".join(rel.get("genres", [])),
        "styles": "; ".join(rel.get("styles", [])),
        "tracklist": tracklist,
        "credits": credits,
        "identifiers": identifiers,
        "companies": companies,
        "notes": rel.get("notes"),
        "data_quality": rel.get("data_quality"),
        "master_id": rel.get("master_id"),
        "estimated_weight_g": rel.get("estimated_weight"),
        "community_have": community.get("have"),
        "community_want": community.get("want"),
        "rating_average": rating.get("average"),
        "rating_count": rating.get("count"),
        "num_for_sale": rel.get("num_for_sale"),
        "lowest_price": rel.get("lowest_price"),
        "date_added_to_discogs": rel.get("date_added"),
        "date_changed": rel.get("date_changed"),
        "uri": rel.get("uri"),
        "thumb": rel.get("thumb"),
        "_primary_artist": next(
            (_clean_artist(a.get("name")) for a in rel.get("artists", [])), ""),
        "_tracks": rel.get("tracklist", []),  # raw tracklist; underscore keys are not written to Excel
    }


def fetch_release_details(session, auth, items):
    """GET /releases/{id} once per unique release; cached on disk so reruns resume."""
    cache = json.loads(RELEASE_CACHE.read_text()) if RELEASE_CACHE.exists() else {}
    ids = list(dict.fromkeys(
        it.get("basic_information", {}).get("id") for it in items
    ))
    print(f"Fetching full release data for {len(ids)} unique releases...")
    rows = []
    for n, rid in enumerate(ids, 1):
        key = str(rid)
        if key not in cache or "_tracks" not in cache[key]:
            try:
                rel = request(session, auth, "GET", f"{API}/releases/{rid}").json()
                cache[key] = flatten_release(rel)
            except requests.HTTPError as e:
                cache[key] = {"release_id": rid, "notes": f"error: {e}"}
            if n % 25 == 0:
                RELEASE_CACHE.write_text(json.dumps(cache))
        rows.append(cache[key])
        if n % 10 == 0 or n == len(ids):
            print(f"  {n}/{len(ids)}")
    RELEASE_CACHE.write_text(json.dumps(cache))
    return rows


GETSONGBPM_URL = "https://api.getsong.co/search/"
BPM_CACHE = Path("getsongbpm_cache.json")
BPM_DELAY = 1.25  # seconds between calls; GetSongBPM allows 3,000 requests/hour
_BPM_KEY_IN_PARAM = False  # set by the preflight check if the header form is rejected


class GetSongBPMAuthError(RuntimeError):
    pass


def _bpm_get(api_key, params):
    headers = {"X-API-KEY": api_key, "User-Agent": USER_AGENT}
    if _BPM_KEY_IN_PARAM:
        params = {**params, "api_key": api_key}
    return requests.get(GETSONGBPM_URL, params=params, headers=headers, timeout=30)


def check_getsongbpm_key(api_key):
    """One test call before the long run. Tries the X-API-KEY header, then the
    api_key URL parameter. Returns True if either is accepted; otherwise explains why
    and returns False, so the run carries on with Deezer alone."""
    global _BPM_KEY_IN_PARAM
    params = {"type": "song", "lookup": "let it be"}
    for in_param in (False, True):
        _BPM_KEY_IN_PARAM = in_param
        try:
            r = _bpm_get(api_key, params)
        except requests.RequestException as e:
            print(f"Could not reach GetSongBPM ({type(e).__name__}): using Deezer only.")
            return False
        if r.status_code == 200:
            print(f"GetSongBPM key OK (sent as {'URL parameter' if in_param else 'header'}): "
                  f"it fills in tracks Deezer has no BPM for.")
            return True
        if r.status_code not in (401, 403):
            print(f"GetSongBPM returned HTTP {r.status_code} on the test call: using Deezer only.")
            return False
        time.sleep(BPM_DELAY)
    print(
        "GetSongBPM rejected the API key (HTTP 401/403), so it is skipped and Deezer is used alone.\n"
        "To use it as a fallback, check that: (1) you clicked the activation link in their email, "
        "(2) the key was copied exactly, and (3) the backlink page was accepted."
    )
    return False


def _norm(s):
    s = re.sub(r"[\(\[].*?[\)\]]", " ", s or "")
    s = re.sub(r"[^a-z0-9 ]", " ", s.lower())
    return " ".join(s.split())


def _ratio(a, b):
    return difflib.SequenceMatcher(None, _norm(a), _norm(b)).ratio()


def iter_tracks(rel_row):
    """Yield (position, title, duration, artist, lookup_artist) for each real track of a
    flattened release row. `artist` is every credited name for display; `lookup_artist`
    is the first one alone, used for the BPM search."""
    # Release rows cached by older versions have no _primary_artist; fall back to the old split
    default_primary = rel_row.get("_primary_artist")
    if default_primary is None:
        default_primary = _clean_artist((rel_row.get("artists") or "").split(", ")[0])
    default_artist = rel_row.get("artists") or default_primary

    def walk(entries):
        for t in entries:
            kind = t.get("type_", "track")
            if kind == "index" and t.get("sub_tracks"):
                yield from walk(t["sub_tracks"])
            elif kind == "track" and t.get("title"):
                names = [_clean_artist(a.get("name")) for a in t.get("artists", [])]
                artist = ", ".join(names) or default_artist
                lookup_artist = names[0] if names else default_primary
                yield (t.get("position", ""), t["title"], t.get("duration", ""),
                       artist, lookup_artist)

    yield from walk(rel_row.get("_tracks", []))


def getsongbpm_lookup(api_key, lookup_artist, title):
    """Search GetSongBPM for one track by its first credited artist. Returns
    (note, result_dict|None); note is 'match', 'low-confidence' or 'not found'."""
    lookup_artist = lookup_artist or ""
    use_artist = bool(lookup_artist) and lookup_artist.lower() != "various"
    stripped = re.sub(r"\s*[\(\[].*?[\)\]]", "", title).strip()  # drop "(Remastered)" etc.
    attempts = []
    for t in dict.fromkeys([title, stripped]):
        if not t:
            continue
        if use_artist:
            attempts.append({"type": "both", "lookup": f"song:{t} artist:{lookup_artist}"})
        else:
            attempts.append({"type": "song", "lookup": t})

    best, best_score = None, 0.0
    for params in attempts:
        for _ in range(3):
            r = _bpm_get(api_key, params)
            time.sleep(BPM_DELAY)
            if r.status_code in (401, 403):
                raise GetSongBPMAuthError(f"GetSongBPM returned HTTP {r.status_code}")
            if r.status_code == 429:
                print("GetSongBPM rate limit hit, waiting 5 minutes...")
                time.sleep(300)
                continue
            break
        r.raise_for_status()
        results = r.json().get("search")
        if not isinstance(results, list):
            continue  # {"search": {"error": "no result"}}
        for res in results:
            art = res.get("artist")
            if isinstance(art, list):
                art = art[0] if art else {}
            res_artist = (art or {}).get("name", "")
            t_score = _ratio(res.get("title"), title)
            a_score = _ratio(res_artist, lookup_artist) if use_artist else 1.0
            score = 0.7 * t_score + 0.3 * a_score
            if t_score >= 0.85 and a_score >= 0.7:
                return "match", _flatten_bpm_result(res, res_artist)
            if score > best_score:
                best, best_score = _flatten_bpm_result(res, res_artist), score
    if best:
        return "low-confidence", best
    return "not found", None


def _flatten_bpm_result(res, res_artist):
    try:
        tempo = int(float(res.get("tempo")))
    except (TypeError, ValueError):
        tempo = None
    return {
        "tempo": tempo,
        "key_of": res.get("key_of"),
        "time_sig": res.get("time_sig"),
        "danceability": res.get("danceability"),
        "matched_title": res.get("title"),
        "matched_artist": res_artist,
        "uri": res.get("uri"),
    }


# ---------------------------------------------------------------- Deezer
# The main BPM source: free, no key. Deezer finds most tracks, but its BPM is 0 (unknown)
# for many of them; GetSongBPM, when a working key is set, fills those in.
DEEZER_API = "https://api.deezer.com"
DEEZER_CACHE = Path("deezer_cache.json")
DEEZER_WORKERS = 4  # lookups in parallel; most of each call is waiting on the network
DEEZER_INTERVAL = 0.125  # at most 8 calls a second in total; Deezer allows 50 per 5 seconds
_deezer_lock = threading.Lock()
_deezer_next = 0.0


def _deezer_throttle():
    """Space calls from all worker threads at least DEEZER_INTERVAL apart."""
    global _deezer_next
    with _deezer_lock:
        now = time.monotonic()
        wait = _deezer_next - now
        _deezer_next = max(now, _deezer_next) + DEEZER_INTERVAL
    if wait > 0:
        time.sleep(wait)


def _deezer_get(path, params=None):
    """GET a Deezer API path. Waits and retries when Deezer reports its quota (error code 4,
    which arrives as HTTP 200) or the server is busy."""
    for attempt in range(6):
        _deezer_throttle()
        r = requests.get(f"{DEEZER_API}{path}", params=params,
                         headers={"User-Agent": USER_AGENT}, timeout=30)
        if r.status_code == 429 or r.status_code >= 500:
            time.sleep(5 * (attempt + 1))
            continue
        r.raise_for_status()
        data = r.json()
        if isinstance(data, dict) and (data.get("error") or {}).get("code") == 4:
            time.sleep(5 * (attempt + 1))
            continue
        return data
    raise requests.ConnectionError("Deezer kept refusing requests (quota or server busy)")


def deezer_lookup(lookup_artist, title):
    """Search Deezer for one track and read its BPM. Returns (note, result|None); note is
    'match' (confident match with a BPM), 'no bpm' (confident match, but Deezer's BPM is 0,
    meaning unknown), 'low-confidence' or 'not found'."""
    lookup_artist = lookup_artist or ""
    use_artist = bool(lookup_artist) and lookup_artist.lower() != "various"
    stripped = re.sub(r"\s*[\(\[].*?[\)\]]", "", title).strip()  # drop "(Remastered)" etc.
    titles = [t for t in dict.fromkeys([title, stripped]) if t]
    q_artist = lookup_artist.replace('"', "")
    # A plain "artist title" search finds most tracks, coping with accents and punctuation;
    # the strict artist:/track: form is the fallback. Hits are scored either way
    queries = [f"{q_artist} {t}" for t in titles] if use_artist else []
    queries += [f'artist:"{q_artist}" track:"{t}"' if use_artist else f'track:"{t}"'
                for t in (t.replace('"', "") for t in titles)]

    best, best_score = None, 0.0
    for q in queries:
        confident = []
        for hit in _deezer_get("/search", {"q": q, "limit": 10}).get("data") or []:
            t_score = max(_ratio(hit.get(k), t) for k in ("title", "title_short") for t in titles)
            a_score = (_ratio((hit.get("artist") or {}).get("name"), lookup_artist)
                       if use_artist else 1.0)
            if t_score >= 0.85 and a_score >= 0.7:
                confident.append(hit)
            elif 0.7 * t_score + 0.3 * a_score > best_score:
                best, best_score = hit, 0.7 * t_score + 0.3 * a_score
        if confident:
            # A song often has several versions (album, remaster, live) and Deezer knows the
            # BPM of only some of them, so take the first version that has one
            for hit in confident[:3]:
                bpm = _deezer_get(f"/track/{hit['id']}").get("bpm") or 0
                if bpm:
                    return "match", _flatten_deezer(hit, bpm)
            return "no bpm", _flatten_deezer(confident[0], None)
    if best:
        bpm = _deezer_get(f"/track/{best['id']}").get("bpm") or 0
        return "low-confidence", _flatten_deezer(best, bpm)
    return "not found", None


def _flatten_deezer(hit, bpm):
    return {
        "id": hit.get("id"),
        "tempo": round(bpm) if bpm else None,
        "matched_title": hit.get("title"),
        "matched_artist": (hit.get("artist") or {}).get("name"),
        "uri": hit.get("link"),
    }


# ---------------------------------------------------------------- preview analysis
# For tracks Deezer found but has no BPM for: estimate the tempo from Deezer's 30-second
# preview, decoded in memory (nothing is saved to disk). Needs `pip install librosa`.
# Tested against tracks with a known BPM: about 2 in 3 within 3%, 1 in 10 at half or double.
ANALYSIS_CACHE = Path("bpm_analysis_cache.json")
ANALYSIS_WORKERS = 4


def _deezer_id(data):
    """The Deezer track id of a cached result; older entries only have the track link."""
    if data.get("id"):
        return data["id"]
    m = re.search(r"/track/(\d+)", data.get("uri") or "")
    return int(m.group(1)) if m else None


def _strip_id3(audio):
    """Drop the ID3 tag in front of the MP3 data: libsndfile cannot recognise the format
    in memory with the tag there."""
    if audio[:3] == b"ID3" and len(audio) > 10:
        size = (audio[6] << 21) | (audio[7] << 14) | (audio[8] << 7) | audio[9]
        return audio[10 + size + (10 if audio[5] & 0x10 else 0):]
    return audio


def analyze_preview(deezer_id):
    """Download a track's Deezer preview into memory and estimate its tempo. Returns
    (note, tempo|None); note is 'estimated', 'no preview' or 'could not decode'.
    Network errors are raised, so the track is retried on the next run."""
    import librosa
    import numpy as np

    url = _deezer_get(f"/track/{deezer_id}").get("preview")
    if not url:
        return "no preview", None
    for wait_s in (2, 5, 10, 20, None):  # the preview server answers 429 when pushed
        r = requests.get(url, headers={"User-Agent": USER_AGENT}, timeout=30)
        if r.status_code != 429 or wait_s is None:
            break
        time.sleep(wait_s)
    r.raise_for_status()
    try:
        y, sr = librosa.load(io.BytesIO(_strip_id3(r.content)), sr=22050, mono=True)
    except Exception:  # a broken or unusual file; not worth retrying
        return "could not decode", None
    if len(y) < 5 * sr:
        return "could not decode", None
    tempo, _ = librosa.beat.beat_track(y=y, sr=sr)
    bpm = float(np.atleast_1d(tempo)[0])
    return ("estimated", round(bpm)) if bpm > 0 else ("could not decode", None)


def _pick_bpm(dz, gs, an=None):
    """Combine one track's cached results: Deezer's BPM first, then GetSongBPM's, then the
    tempo estimated from the preview. Returns the source, a status, the BPM and the result
    to show."""
    dz_note, dz_data = (dz or {}).get("note"), (dz or {}).get("data") or {}
    gs_note, gs_data = (gs or {}).get("note"), (gs or {}).get("data") or {}
    if dz_note == "match":
        return {"source": "deezer", "status": "match", "bpm": dz_data.get("tempo"),
                "data": dz_data, "candidate": None}
    if gs_note == "match":
        return {"source": "getsongbpm", "status": "match", "bpm": gs_data.get("tempo"),
                "data": gs_data, "candidate": None}
    if (an or {}).get("tempo"):
        return {"source": "analysis", "status": "estimated from preview", "bpm": an["tempo"],
                "data": dz_data, "candidate": None}
    if dz is None and gs is None:
        status = "not looked up yet"
    elif dz_note == "no bpm":
        status = "found, no BPM"
    elif "low-confidence" in (dz_note, gs_note):
        status = "low-confidence"
    else:
        status = "not found"
    candidate = dz_data.get("tempo") if dz_note == "low-confidence" else None
    if candidate is None and gs_note == "low-confidence":
        candidate = gs_data.get("tempo")
    return {"source": None, "status": status, "bpm": None, "data": dz_data or gs_data,
            "candidate": candidate}


def _describe(pick):
    data = pick["data"]
    closest = f"{data.get('matched_artist')} - {data.get('matched_title')}"
    if pick["status"] == "match":
        return f"{pick['bpm']} BPM ({pick['source']})"
    if pick["status"] == "estimated from preview":
        return f"{pick['bpm']} BPM (estimated from preview)"
    if pick["status"] == "found, no BPM":
        return f"found on Deezer, but no BPM ({closest})"
    if pick["status"] == "low-confidence":
        bpm = f", {pick['candidate']} BPM" if pick["candidate"] else ""
        return f"no confident match (closest: {closest}{bpm})"
    return "not found"


def _log_lookup(phase, done, todo, start, artist, title, outcome):
    elapsed = time.time() - start
    eta_min = (todo - done) * elapsed / done / 60 if done else 0
    print(f"[{phase} {done}/{todo}] {artist} - {title} -> {outcome}  (~{eta_min:.0f} min left)")


def build_track_rows(release_rows, getsongbpm_key=None, verbose=True, analyze=False):
    """One row per track. BPM from Deezer; when Deezer has none and a working GetSongBPM key
    is given, from GetSongBPM; with analyze=True, what is still missing is estimated from
    Deezer's preview. All three are cached on disk; Ctrl-C keeps progress."""
    dz_cache = json.loads(DEEZER_CACHE.read_text()) if DEEZER_CACHE.exists() else {}
    gs_cache = json.loads(BPM_CACHE.read_text()) if BPM_CACHE.exists() else {}
    an_cache = json.loads(ANALYSIS_CACHE.read_text()) if ANALYSIS_CACHE.exists() else {}
    tracks = []
    for rel in release_rows:
        for pos, title, dur, artist, lookup_artist in iter_tracks(rel):
            tracks.append((rel, pos, title, dur, artist, lookup_artist))
    # One lookup per unique artist + title, in collection order
    unique = {}
    for _, _, title, _, artist, lookup_artist in tracks:
        unique.setdefault(f"{_norm(artist)}|{_norm(title)}", (artist, title, lookup_artist))

    def deezer_gap(key):
        return key in dz_cache and dz_cache[key]["note"] != "match" and key not in gs_cache

    gs_on = bool(getsongbpm_key)
    dz_todo = [k for k in unique if k not in dz_cache]
    # GetSongBPM only gets the tracks Deezer has no BPM for: about half of the new ones
    gs_est = sum(map(deezer_gap, unique)) + 0.55 * len(dz_todo) if gs_on else 0
    est_min = (len(dz_todo) * 0.45 + gs_est * 2 * BPM_DELAY) / 60
    print(f"{len(tracks)} tracks ({len(unique)} unique): {len(dz_todo)} to look up on Deezer"
          f"{f', about {gs_est:.0f} on GetSongBPM' if gs_on else ''}, "
          f"{len(unique) - len(dz_todo)} already cached (~{est_min:.0f} min). "
          f"Ctrl-C saves progress and writes what's done.")

    def save():
        DEEZER_CACHE.write_text(json.dumps(dz_cache))
        BPM_CACHE.write_text(json.dumps(gs_cache))
        if an_cache:
            ANALYSIS_CACHE.write_text(json.dumps(an_cache))

    def pick_for(key):
        return _pick_bpm(dz_cache.get(key), gs_cache.get(key), an_cache.get(key))

    def report(phase, tally, done, todo, start, key):
        pick = pick_for(key)
        tally[pick["source"] or pick["status"]] += 1
        if verbose:
            artist, title, _ = unique[key]
            _log_lookup(phase, done, todo, start, artist, title, _describe(pick))
        if done % 100 == 0:
            print(f"--- {phase}: {done}/{todo} looked up: "
                  + ", ".join(f"{n} {kind}" for kind, n in tally.most_common()) + " ---")
        if done % 25 == 0:
            save()

    # 1. Deezer, several tracks at a time (the throttle keeps them under Deezer's limit)
    interrupted = False
    if dz_todo:
        tally, done, start = Counter(), 0, time.time()
        pool = ThreadPoolExecutor(max_workers=DEEZER_WORKERS)
        pending = {pool.submit(deezer_lookup, unique[k][2], unique[k][1]): k for k in dz_todo}
        try:
            while pending:
                # Wake every second so Ctrl-C is noticed on Windows too
                finished, _ = wait(pending, timeout=1, return_when=FIRST_COMPLETED)
                for fut in finished:
                    key = pending.pop(fut)
                    try:
                        note, data = fut.result()
                    except (requests.RequestException, ValueError) as e:
                        print(f"  Deezer lookup failed for {' - '.join(unique[key][:2])}: "
                              f"{type(e).__name__}")
                        continue
                    dz_cache[key] = {"note": note, "data": data}
                    done += 1
                    report("Deezer", tally, done, len(dz_todo), start, key)
        except KeyboardInterrupt:
            interrupted = True
            print("\nInterrupted: saving progress; remaining tracks left blank.")
        finally:
            pool.shutdown(wait=not interrupted, cancel_futures=True)
            save()

    # 2. GetSongBPM for what Deezer has no BPM for, one at a time (its limit is lower)
    gs_todo = [k for k in unique if deezer_gap(k)] if gs_on and not interrupted else []
    if gs_todo:
        print(f"GetSongBPM: looking up {len(gs_todo)} tracks Deezer has no BPM for.")
        tally, done, start = Counter(), 0, time.time()
        for key in gs_todo:
            artist, title, lookup_artist = unique[key]
            try:
                gs_cache[key] = dict(zip(("note", "data"),
                                         getsongbpm_lookup(getsongbpm_key, lookup_artist, title)))
            except KeyboardInterrupt:
                print("\nInterrupted: saving progress; remaining tracks left blank.")
                break
            except GetSongBPMAuthError as e:
                print(f"\n{e}. Stopping GetSongBPM lookups; check your key.")
                break
            except requests.RequestException as e:
                print(f"  GetSongBPM lookup failed for {artist} - {title}: {type(e).__name__}")
                continue
            done += 1
            report("GetSongBPM", tally, done, len(gs_todo), start, key)
        save()

    # 3. Estimate the tempo from Deezer's preview for tracks Deezer found (a confident match)
    # but nobody has a BPM for. Several at a time: most of the time is the download
    an_todo = [k for k in unique
               if not interrupted and k not in an_cache and pick_for(k)["bpm"] is None
               and (dz_cache.get(k) or {}).get("note") == "no bpm"
               and _deezer_id(dz_cache[k].get("data") or {})] if analyze else []
    if an_todo:
        import librosa
        import numpy as np
        # Compile librosa's beat tracker once here, not in four threads at once
        librosa.beat.beat_track(y=np.zeros(22050 * 2, dtype=np.float32), sr=22050)
        print(f"Analysis: estimating the tempo of {len(an_todo)} tracks from their Deezer "
              f"preview (~{len(an_todo) * 0.7 / 60:.0f} min).")
        tally, done, start = Counter(), 0, time.time()
        pool = ThreadPoolExecutor(max_workers=ANALYSIS_WORKERS)
        pending = {pool.submit(analyze_preview, _deezer_id(dz_cache[k]["data"])): k
                   for k in an_todo}
        try:
            while pending:
                finished, _ = wait(pending, timeout=1, return_when=FIRST_COMPLETED)
                for fut in finished:
                    key = pending.pop(fut)
                    try:
                        note, tempo = fut.result()
                    except (requests.RequestException, ValueError) as e:
                        print(f"  preview failed for {' - '.join(unique[key][:2])}: "
                              f"{type(e).__name__}")
                        continue
                    an_cache[key] = {"note": note, "tempo": tempo}
                    done += 1
                    report("Analysis", tally, done, len(an_todo), start, key)
        except KeyboardInterrupt:
            interrupted = True
            print("\nInterrupted: saving progress; remaining tracks left blank.")
        finally:
            pool.shutdown(wait=not interrupted, cancel_futures=True)
            save()

    rows = []
    for rel, pos, title, dur, artist, lookup_artist in tracks:
        key = f"{_norm(artist)}|{_norm(title)}"
        pick = pick_for(key)
        data, bpm = pick["data"], pick["bpm"]
        from_gs = pick["source"] == "getsongbpm"
        rows.append({
            "release_id": rel.get("release_id"),
            "release_artist": rel.get("artists"),
            "release_title": rel.get("title"),
            "year": rel.get("year"),
            "labels": rel.get("labels"),
            "position": pos,
            "track_title": title,
            "track_artist": artist,
            "duration": dur,
            "bpm": bpm,
            "bpm_half": round(bpm / 2) if bpm else None,
            "bpm_double": bpm * 2 if bpm else None,
            "bpm_source": pick["source"],
            # Only GetSongBPM gives key, time signature and danceability
            "key": data.get("key_of") if from_gs else None,
            "time_signature": data.get("time_sig") if from_gs else None,
            "danceability": data.get("danceability") if from_gs else None,
            "bpm_match": pick["status"],
            "candidate_bpm (review)": pick["candidate"],
            "matched_as": (f"{data.get('matched_artist')} - {data.get('matched_title')}"
                           if data else None),
            "deezer_url": ((dz_cache.get(key) or {}).get("data") or {}).get("uri"),
            "getsongbpm_url": ((gs_cache.get(key) or {}).get("data") or {}).get("uri"),
        })
    save()
    sources = Counter(r["bpm_source"] for r in rows if r["bpm"])
    print(f"BPM found for {sum(sources.values())}/{len(rows)} tracks: {sources['deezer']} from "
          f"Deezer, {sources['getsongbpm']} from GetSongBPM, {sources['analysis']} estimated "
          f"from previews.")
    return rows


def write_xlsx(out_path, collection_rows, details_rows=None, release_rows=None, track_rows=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter

    wb = Workbook()
    sheets = [("Collection", collection_rows)]
    if details_rows is not None:
        sheets.append(("Details", details_rows))
    if release_rows is not None:
        sheets.append(("Release Details", release_rows))
    if track_rows is not None:
        sheets.append(("Tracks & BPM", track_rows))
    for i, (name, rows) in enumerate(sheets):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = name
        headers = []
        for r in rows:
            for k in r:
                if k not in headers and not k.startswith("_"):
                    headers.append(k)
        ws.append(headers)
        for r in rows:
            ws.append([r.get(h) for h in headers])
        for row_cells in ws.iter_rows(min_row=2):
            for cell in row_cells:
                if isinstance(cell.value, str) and "\n" in cell.value:
                    cell.alignment = Alignment(wrap_text=True, vertical="top")
        for c in ws[1]:
            c.font = Font(bold=True)
        ws.freeze_panes = "A2"
        if headers:
            ws.auto_filter.ref = ws.dimensions
        for idx, h in enumerate(headers, 1):
            longest = max([len(str(h))] + [len(str(r.get(h) or "")) for r in rows[:200]])
            ws.column_dimensions[get_column_letter(idx)].width = min(longest + 2, 60)
    wb.save(out_path)


def export_collection(session, auth, out_path, folder_id=0, as_json=False, details=True,
                      releases=True, bpm=False, bpm_api_key=None, bpm_verbose=True,
                      analyze=False):
    username = get_username(session, auth)

    folders = request(session, auth, "GET", f"{API}/users/{username}/collection/folders").json()
    folder_names = {f["id"]: f["name"] for f in folders.get("folders", [])}
    fields = request(session, auth, "GET", f"{API}/users/{username}/collection/fields").json()
    field_names = {f["id"]: f["name"] for f in fields.get("fields", [])}

    print(f"Fetching collection for {username} (folder {folder_id}; 0 = all)...")
    items, page = [], 1
    while True:
        data = request(
            session, auth, "GET",
            f"{API}/users/{username}/collection/folders/{folder_id}/releases",
            params={"page": page, "per_page": 100, "sort": "added", "sort_order": "desc"},
        ).json()
        items.extend(data.get("releases", []))
        pages = data.get("pagination", {}).get("pages", 1)
        print(f"  page {page}/{pages} ({len(items)} items)")
        if page >= pages:
            break
        page += 1

    if as_json:
        Path(out_path).write_text(json.dumps(items, indent=2))
        print(f"Saved {len(items)} items to {out_path}")
        return

    rows = [flatten_collection_item(i, folder_names, field_names) for i in items]
    if out_path.lower().endswith(".csv"):
        # Union of keys so custom fields present on only some rows still get a column
        fieldnames = []
        for r in rows:
            for k in r:
                if k not in fieldnames:
                    fieldnames.append(k)
        with open(out_path, "w", newline="", encoding="utf-8") as f:
            w = csv.DictWriter(f, fieldnames=fieldnames or ["instance_id"])
            w.writeheader()
            w.writerows(rows)
    else:
        details_rows = fetch_details(session, auth, items) if details else None
        release_rows = fetch_release_details(session, auth, items) if releases else None
        track_rows = (
            build_track_rows(release_rows, bpm_api_key, verbose=bpm_verbose, analyze=analyze)
            if bpm else None
        )
        write_xlsx(out_path, rows, details_rows, release_rows, track_rows)
    print(f"Saved {len(items)} items to {out_path}")


# ---------------------------------------------------------------- main
def main():
    p = argparse.ArgumentParser(description="Export your Discogs inventory")
    p.add_argument("--mode", choices=["export", "listings", "collection"], default="export")
    p.add_argument("--out", default=None, help="Output file (default: discogs_<mode>.csv/json)")
    p.add_argument("--json", action="store_true", help="listings/collection mode: write raw JSON")
    p.add_argument("--no-details", action="store_true",
                   help="collection mode: skip the per-release search lookups (Details tab)")
    p.add_argument("--no-releases", action="store_true",
                   help="collection mode: skip the GET /releases/{id} lookups (Release Details tab)")
    p.add_argument("--bpm", action="store_true",
                   help="collection mode: add a 'Tracks & BPM' tab, one row per track, BPM from "
                        "Deezer (no key needed), then GetSongBPM for the gaps if "
                        "GETSONGBPM_API_KEY is set; needs the releases lookup")
    p.add_argument("--analyze", action="store_true",
                   help="with --bpm: for tracks Deezer found but nobody has a BPM for, estimate "
                        "the tempo from Deezer's 30-second preview (needs `pip install librosa`)")
    p.add_argument("--quiet", action="store_true",
                   help="BPM lookups: print only periodic summaries instead of one line per track")
    p.add_argument("--folder", type=int, default=0,
                   help="collection mode: folder ID (0 = all, 1 = Uncategorized)")
    p.add_argument("--reauth", action="store_true", help="Ignore cached tokens and re-authorize")
    args = p.parse_args()

    bpm_key = None
    if args.analyze:
        if not args.bpm:
            sys.exit("--analyze only works together with --bpm.")
        try:
            import librosa  # noqa: F401  (checked now, before the slow Discogs calls)
        except ImportError:
            sys.exit("--analyze needs librosa: run  pip install librosa")
    if args.bpm:
        if args.no_releases or args.mode != "collection" or args.json or (args.out or "").lower().endswith(".csv"):
            sys.exit("--bpm only works with --mode collection, an .xlsx output, and the releases lookup enabled.")
        bpm_key = (os.environ.get("GETSONGBPM_API_KEY") or "").strip().strip("\"'") or None
        # Test the optional GetSongBPM key now, before the slow Discogs calls
        if bpm_key and not check_getsongbpm_key(bpm_key):
            bpm_key = None
        if not bpm_key:
            print("BPM from Deezer only (set a working GETSONGBPM_API_KEY to fill its gaps).")

    auth = get_auth(force=args.reauth)
    session = requests.Session()
    session.headers.update({"User-Agent": USER_AGENT})

    name = "discogs_collection" if args.mode == "collection" else "discogs_inventory"
    ext = "json" if args.json and args.mode != "export" else "csv"
    if args.mode == "collection" and not args.json:
        ext = "xlsx"
    out = args.out or f"{name}.{ext}"
    if args.mode == "export":
        export_inventory(session, auth, out)
    elif args.mode == "listings":
        export_listings(session, auth, out, as_json=args.json)
    else:
        export_collection(session, auth, out, folder_id=args.folder, as_json=args.json,
                          details=not args.no_details, releases=not args.no_releases,
                          bpm=args.bpm, bpm_api_key=bpm_key, bpm_verbose=not args.quiet,
                          analyze=args.analyze)


if __name__ == "__main__":
    main()

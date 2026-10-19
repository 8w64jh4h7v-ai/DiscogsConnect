#!/usr/bin/env python3
"""
Authenticate with Discogs (OAuth 1.0a) and export your seller inventory.
 
Setup:
    pip install requests requests-oauthlib
    1. Create an app at https://www.discogs.com/settings/developers
    2. export DISCOGS_CONSUMER_KEY=...   DISCOGS_CONSUMER_SECRET=...
    3. python discogs_export_inventory.py
 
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
                     Use --no-details / --no-releases to skip a tab, --out x.csv for
                     CSV (Collection only), or --json for raw JSON.
"""
import argparse
import csv
import json
import os
import re
import sys
import time
import webbrowser
from pathlib import Path
 
import requests
from requests_oauthlib import OAuth1, OAuth1Session

API = "https://api.discogs.com"
REQUEST_TOKEN_URL = f"{API}/oauth/request_token"
ACCESS_TOKEN_URL = f"{API}/oauth/access_token"
AUTHORIZE_URL = "https://www.discogs.com/oauth/authorize"
USER_AGENT = "InventoryExporter/1.0 +https://example.com"  # Discogs requires a UA
TOKEN_FILE = Path.home() / ".discogs_tokens.json"

# ---------------------------------------------------------------- auth
def get_consumer():
    key = "REDACTED"
    secret = "REDACTED"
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
    """HTTP call with Discogs rate-limit handling (60 req/min authenticated)."""
    for attempt in range(6):
        r = session.request(method, url, auth=auth, **kw)
        remaining = r.headers.get("X-Discogs-Ratelimit-Remaining")
        if r.status_code == 429:
            wait = 15 * (attempt + 1)
            print(f"Rate limited, waiting {wait}s...")
            time.sleep(wait)
            continue
        if remaining is not None and int(remaining) <= 1:
            time.sleep(10)
        r.raise_for_status()
        return r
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
    artists = ", ".join(a.get("name", "") for a in info.get("artists", []))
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
        if key not in cache:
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
        if key not in cache:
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
 
 
def write_xlsx(out_path, collection_rows, details_rows=None, release_rows=None):
    from openpyxl import Workbook
    from openpyxl.styles import Alignment, Font
    from openpyxl.utils import get_column_letter
 
    wb = Workbook()
    sheets = [("Collection", collection_rows)]
    if details_rows is not None:
        sheets.append(("Details", details_rows))
    if release_rows is not None:
        sheets.append(("Release Details", release_rows))
    for i, (name, rows) in enumerate(sheets):
        ws = wb.active if i == 0 else wb.create_sheet()
        ws.title = name
        headers = []
        for r in rows:
            for k in r:
                if k not in headers:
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
                      releases=True):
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
        write_xlsx(out_path, rows, details_rows, release_rows)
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
    p.add_argument("--folder", type=int, default=0,
                   help="collection mode: folder ID (0 = all, 1 = Uncategorized)")
    p.add_argument("--reauth", action="store_true", help="Ignore cached tokens and re-authorize")
    args = p.parse_args()
 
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
                          details=not args.no_details, releases=not args.no_releases)
 
 
if __name__ == "__main__":
    main()
 
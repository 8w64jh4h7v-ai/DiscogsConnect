#!/usr/bin/env python3
"""
Build a shelf plan from your Discogs export: genre sections, A to Z inside each.

Reads the "Collection" tab of discogs_collection.xlsx (made by discogs_export.py),
so it makes no API calls and runs in seconds.

Usage:
    python shelf_plan.py                                  # reads discogs_collection.xlsx
    python shelf_plan.py --in my.xlsx --out my_plan.xlsx
    python shelf_plan.py --per-cube 80                    # LPs per shelf cube, for the size estimate

Output (discogs_shelf_plan.xlsx):
    - "Shelf Plan": every record in shelf order, with section and position
    - "Sections":   records per section and shelf space needed
    - "Review":     artists whose records point to more than one section

To change the sections, edit SECTIONS below: the first section whose styles match a
record wins, then genres are checked in the same order.

To move an artist, create shelf_overrides.csv next to this script:
    artist,section
    Deftones,Metal
    A Perfect Circle,Rock & Indie
An artist always stays in one section, so all their records sit together.
"""
import argparse
import csv
import re
import sys
import unicodedata
from collections import Counter, defaultdict
from pathlib import Path

from openpyxl import Workbook, load_workbook
from openpyxl.styles import Font, PatternFill
from openpyxl.utils import get_column_letter

# (section name, Discogs styles that send a record here, Discogs genres used as fallback)
# Order matters: earlier sections win when a record matches more than one.
SECTIONS = [
    ("Hardcore & Punk",
     {"hardcore", "punk", "post-hardcore", "melodic hardcore", "metalcore", "mathcore",
      "emo", "screamo", "pop punk", "crust", "oi", "street punk", "powerviolence",
      "youth crew", "d-beat", "skate punk"},
     set()),
    ("Metal",
     {"heavy metal", "thrash", "death metal", "black metal", "doom metal", "sludge metal",
      "speed metal", "power metal", "progressive metal", "groove metal", "grindcore",
      "deathcore", "post-metal", "stoner rock", "drone", "industrial metal", "nwobhm"},
     set()),
    ("Alternative & Nu-Metal",
     {"nu metal", "alternative metal", "alternative rock", "grunge", "industrial",
      "funk metal", "rap metal"},
     set()),
    ("Rock & Indie",
     {"indie rock", "post-rock", "shoegaze", "prog rock", "psychedelic rock", "hard rock",
      "classic rock", "garage rock", "art rock", "math rock", "noise", "post-punk",
      "new wave", "blues rock", "folk rock", "pop rock", "rock & roll", "space rock"},
     {"rock"}),
    ("Electronic", set(), {"electronic"}),
    ("Hip Hop", set(), {"hip hop"}),
    ("Jazz, Soul & Funk", set(), {"jazz", "funk / soul", "blues"}),
    ("Pop", set(), {"pop"}),
    ("Latin & World", set(), {"latin", "reggae", "folk", "world", "& country"}),
    ("Soundtracks, Classical & Other", set(),
     {"stage & screen", "classical", "non-music", "children's", "brass & military"}),
]
UNSORTED = "Unsorted"
SECTION_ORDER = {name: i for i, (name, _, _) in enumerate(SECTIONS)}
SECTION_ORDER[UNSORTED] = len(SECTIONS)

FILLS = ["FFF2CC", "DDEBF7", "E2EFDA", "FCE4D6", "EDE2F6", "D9E1F2", "FFF9E5", "E7F4F4",
         "F8E1E7", "EDEDED", "FFFFFF"]


def split_tags(value):
    return [t.strip().lower() for t in re.split(r"[;,]", value or "") if t.strip()]


def clean_artist(record):
    """The first credited artist, without Discogs suffixes: 'Nirvana (2)' -> 'Nirvana'.
    Uses the primary_artist column when the export has it, because names can contain
    commas ('Crosby, Stills, Nash & Young'); older exports fall back to splitting 'artist'."""
    first = record.get("primary_artist")
    if not first:
        first = str(record.get("artist") or "").split(", ")[0]
    return re.sub(r"\s\(\d+\)$", "", str(first)).strip()


def sort_name(artist, articles):
    s = unicodedata.normalize("NFKD", artist).encode("ascii", "ignore").decode().casefold()
    for art in articles:
        if s.startswith(art + " "):
            s = s[len(art) + 1:]
            break
    return s.strip()


def record_sections(styles, genres):
    """All sections a record matches, best first."""
    hits = [name for name, st, _ in SECTIONS if st & set(styles)]
    hits += [name for name, _, gs in SECTIONS if gs & set(genres) and name not in hits]
    return hits or [UNSORTED]


def load_overrides(path):
    if not path.exists():
        return {}
    out = {}
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            artist, section = (row.get("artist") or "").strip(), (row.get("section") or "").strip()
            if not artist or not section:
                continue
            if section not in SECTION_ORDER:
                sys.exit(f"shelf_overrides.csv: unknown section '{section}' for {artist}. "
                         f"Use one of: {', '.join(SECTION_ORDER)}")
            out[artist.casefold()] = section
    return out


def read_collection(path):
    wb = load_workbook(path, read_only=True)
    if "Collection" not in wb.sheetnames:
        sys.exit(f"{path} has no 'Collection' tab. Run discogs_export.py --mode collection first.")
    rows = list(wb["Collection"].iter_rows(values_only=True))
    headers = [str(h) for h in rows[0]]
    return [dict(zip(headers, r)) for r in rows[1:] if any(v is not None for v in r)]


def build_plan(records, overrides, articles):
    artist_votes = defaultdict(Counter)
    for r in records:
        r["_artist"] = clean_artist(r)
        r["_various"] = r["_artist"].casefold() == "various"
        r["_hits"] = record_sections(split_tags(r.get("styles")), split_tags(r.get("genres")))
        if not r["_various"]:
            artist_votes[r["_artist"].casefold()][r["_hits"][0]] += 1

    artist_section, review = {}, []
    for key, votes in artist_votes.items():
        best = sorted(votes.items(), key=lambda kv: (-kv[1], SECTION_ORDER[kv[0]]))[0][0]
        chosen = overrides.get(key, best)
        artist_section[key] = chosen
        if len(votes) > 1 or key in overrides:
            name = next(r["_artist"] for r in records if r["_artist"].casefold() == key)
            review.append({
                "artist": name,
                "section": chosen,
                "from": "override" if key in overrides else "most records",
                "records by section": "; ".join(f"{s}: {n}" for s, n in votes.most_common()),
            })

    for r in records:
        if r["_various"]:
            r["_section"] = overrides.get("various", r["_hits"][0])
        else:
            r["_section"] = artist_section[r["_artist"].casefold()]
        # Compilations go at the end of each section
        r["_sort"] = ("~" if r["_various"] else "") + sort_name(r["_artist"], articles)
        r["_borderline"] = (
            "yes" if len(r["_hits"]) > 1 or r["_section"] != r["_hits"][0] else ""
        )

    records.sort(key=lambda r: (SECTION_ORDER[r["_section"]], r["_sort"],
                                r.get("year") or 9999, str(r.get("title") or "").casefold()))
    plan, pos_in_section, prev = [], 0, None
    for i, r in enumerate(records, 1):
        pos_in_section = pos_in_section + 1 if r["_section"] == prev else 1
        prev = r["_section"]
        letter = "Various" if r["_various"] else (r["_sort"][:1].upper() or "?")
        if letter.isdigit():
            letter = "0-9"
        plan.append({
            "shelf_order": i,
            "section": r["_section"],
            "position_in_section": pos_in_section,
            "divider": letter,
            "artist": r["_artist"],
            "title": r.get("title"),
            "year": r.get("year"),
            "formats": r.get("formats"),
            "labels": r.get("labels"),
            "genres": r.get("genres"),
            "styles": r.get("styles"),
            "folder": r.get("folder"),
            "borderline": r["_borderline"],
            "release_id": r.get("release_id"),
        })
    review.sort(key=lambda x: (SECTION_ORDER[x["section"]], x["artist"].casefold()))
    return plan, review


def write_sheet(ws, rows, fill_by=None):
    if not rows:
        ws.append(["(none)"])
        return
    headers = list(rows[0].keys())
    ws.append(headers)
    for r in rows:
        ws.append([r.get(h) for h in headers])
    for c in ws[1]:
        c.font = Font(bold=True)
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    if fill_by:
        col = headers.index(fill_by)
        for row in ws.iter_rows(min_row=2):
            colour = FILLS[SECTION_ORDER.get(row[col].value, len(FILLS) - 1) % len(FILLS)]
            for cell in row:
                cell.fill = PatternFill("solid", fgColor=colour)
    for idx, h in enumerate(headers, 1):
        longest = max([len(str(h))] + [len(str(r.get(h) or "")) for r in rows[:300]])
        ws.column_dimensions[get_column_letter(idx)].width = min(longest + 2, 50)


def main():
    here = Path(__file__).resolve().parent
    p = argparse.ArgumentParser(description="Plan your shelves: genre sections, A-Z inside each.")
    p.add_argument("--in", dest="inp", default="discogs_collection.xlsx")
    p.add_argument("--out", default="discogs_shelf_plan.xlsx")
    p.add_argument("--overrides", default=str(here / "shelf_overrides.csv"))
    p.add_argument("--per-cube", type=int, default=80,
                   help="LPs per shelf cube, for the space estimate (a Kallax cube holds ~70-90)")
    p.add_argument("--articles", default="the",
                   help="Comma list of leading words ignored when sorting (default: the). "
                        "Use 'the,a,an' to file A Perfect Circle under P.")
    args = p.parse_args()

    records = read_collection(args.inp)
    overrides = load_overrides(Path(args.overrides))
    articles = [a.strip().casefold() for a in args.articles.split(",") if a.strip()]
    plan, review = build_plan(records, overrides, articles)

    counts = Counter(r["section"] for r in plan)
    summary = []
    for name in sorted(counts, key=lambda s: SECTION_ORDER[s]):
        n = counts[name]
        summary.append({
            "section": name,
            "records": n,
            "share": f"{n / len(plan):.0%}",
            "first_shelf_position": next(r["shelf_order"] for r in plan if r["section"] == name),
            f"cubes_at_{args.per_cube}_per_cube": round(n / args.per_cube, 1),
        })

    wb = Workbook()
    ws = wb.active
    ws.title = "Shelf Plan"
    write_sheet(ws, plan, fill_by="section")
    write_sheet(wb.create_sheet("Sections"), summary, fill_by="section")
    write_sheet(wb.create_sheet("Review"), review, fill_by="section")
    wb.save(args.out)

    print(f"{len(plan)} records in {len(counts)} sections -> {args.out}")
    for s in summary:
        print(f"  {s['section']:<32} {s['records']:>5}  ({s['share']})")
    if counts.get(UNSORTED):
        print(f"{counts[UNSORTED]} records had no matching genre or style: see '{UNSORTED}'.")
    if review:
        print(f"{len(review)} artists span more than one section: check the Review tab, "
              f"and move any with shelf_overrides.csv.")


if __name__ == "__main__":
    main()

#!/usr/bin/env python3
"""
Build a shelf plan from your Discogs export: genre sections, A to Z inside each.

Reads the "Collection" tab of discogs_collection.xlsx (made by discogs_export.py),
so it makes no API calls and runs in seconds.

Usage:
    python shelf_plan.py                                  # reads discogs_collection.xlsx
    python shelf_plan.py --in my.xlsx --out my_plan.xlsx
    python shelf_plan.py --per-cube 80                    # LPs per shelf cube, for the size estimate
    python shelf_plan.py --no-split-7 --no-split-cd       # keep 7"s and CDs with the LPs

The shelves run in three areas: LPs first, then 7" singles, then CDs. The 7" and CD
areas use the same genre sections ('7" Hardcore & Punk', 'CD Rock & Indie', ...), A to Z inside
each, and an artist's 7"s and CDs follow the genre of their LPs.
    - 7": every vinyl disc is 7" (an LP with a bonus 7" stays with the LPs)
    - CD: a CD or CD-R with no vinyl (an LP with a bonus CD stays with the LPs)
Anything else with no vinyl (a download-only release, a cassette) stays in the LP
sections and is marked in the media column.

Box sets (a 'Box Set' format on Discogs) go in one 'Box Sets' section at the very end,
A to Z by artist, because they are taller and deeper than the rest. A box of 7"s only
stays in the 7" area, since it is 7"-sized. Use --no-split-box to shelve every box by
its discs instead.

Output (discogs_shelf_plan.xlsx):
    - "Shelf Plan": every record in shelf order, with section and position
    - "Sections":   records per section and shelf space needed
    - "Review":     artists whose records' tags point to more than one section (each
                    artist is still shelved in one), and artists moved by an override

To change the sections, edit SECTIONS below: the first section whose styles match a
record wins, then genres are checked in the same order. A broad style in WEAK_STYLES
('Punk') counts only when no other style matches.

To move an artist, create shelf_overrides.csv next to this script:
    artist,section
    Kanye West,Hip Hop & R&B
    A Perfect Circle,"Metal, Alternative & Nu-Metal"
(Quote a section name that contains a comma.)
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
# A section can be listed twice to match some genres later; it is shelved at its first place.
SECTIONS = [
    ("Hardcore & Punk",
     {"hardcore", "punk", "post-hardcore", "melodic hardcore", "metalcore", "mathcore",
      "screamo", "crust", "oi", "street punk", "powerviolence", "youth crew", "d-beat",
      "skate punk"},
     set()),
    # A record tagged Emo and Hardcore (or Post-Hardcore) stays in Hardcore & Punk
    ("Emo & Pop Punk", {"emo", "midwest emo", "pop punk", "emo pop"}, set()),
    # Not "alternative rock": Discogs gives it to most indie bands, so it lives in Rock & Indie
    ("Metal, Alternative & Nu-Metal",
     {"heavy metal", "thrash", "death metal", "black metal", "doom metal", "sludge metal",
      "speed metal", "power metal", "progressive metal", "groove metal", "grindcore",
      "deathcore", "post-metal", "stoner rock", "drone", "industrial metal", "nwobhm",
      "nu metal", "alternative metal", "grunge", "industrial", "funk metal", "rap metal"},
     set()),
    ("Rock & Indie",
     {"indie rock", "alternative rock", "post rock", "shoegaze", "dream pop", "slowcore",
      "prog rock", "psychedelic rock", "hard rock", "classic rock", "garage rock",
      "art rock", "math rock", "noise", "noise rock", "post-punk", "new wave",
      "blues rock", "folk rock", "pop rock", "rock & roll", "space rock"},
     {"rock"}),
    ("Electronic & Pop", set(), {"electronic"}),
    ("Hip Hop & R&B", set(), {"hip hop"}),
    ("Jazz, Soul & Funk", set(), {"jazz", "funk / soul", "blues"}),
    # Checked after soul and hip hop, which Discogs often tags Pop as well
    ("Electronic & Pop", set(), {"pop"}),
    ("Latin & World", set(), {"latin", "reggae", "folk", "world", "& country"}),
    ("Classical", set(), {"classical"}),
    # Scores often carry an Electronic, Rock or Classical genre, so the style decides (see FIRST_SECTIONS)
    ("Soundtracks & Other",
     {"soundtrack", "score", "video game music", "anison"},
     {"stage & screen", "non-music", "children's", "brass & military"}),
]
# Broad styles that decide only when no more specific style matches: Discogs tags many
# emo and pop punk records "Punk" too, and they should not fall back into Hardcore & Punk
WEAK_STYLES = {"punk"}
# Sections whose styles beat every other style: a soundtrack album tagged Soundtrack and
# Alternative Rock (Lost Highway) belongs with the soundtracks
FIRST_SECTIONS = ["Soundtracks & Other"]
UNSORTED = "Unsorted"
SECTION_ORDER = {name: i for i, name in enumerate(dict.fromkeys(name for name, _, _ in SECTIONS))}
SECTION_ORDER[UNSORTED] = len(SECTION_ORDER)

# Shelf areas, in shelf order. Each repeats the genre sections under its prefix,
# so 7"s and CDs sit after every LP section: 'Rock & Indie' ... '7" Rock & Indie' ... 'CD Rock & Indie'.
SEVEN, CD = '7"', "CD"
AREA_PREFIX = {SEVEN: '7" ', CD: "CD "}
_BASE_ORDER = dict(SECTION_ORDER)
for _k, _prefix in enumerate(AREA_PREFIX.values(), 1):
    for _name, _i in _BASE_ORDER.items():
        SECTION_ORDER[_prefix + _name] = _i + _k * len(_BASE_ORDER)

# Box sets: one section of their own, after everything else, not split by genre
BOX = "Box Set"
BOX_SECTION = "Box Sets"
SECTION_ORDER[BOX_SECTION] = max(SECTION_ORDER.values()) + 1

FILLS = ["FFF2CC", "F2F0DC", "DDEBF7", "E2EFDA", "FCE4D6", "EDE2F6", "D9E1F2", "FFF9E5", "E7F4F4",
         "F8E1E7", "FFFFFF"]
BOX_FILL = "E4DCCF"

CD_MEDIA = {"cd", "cdr", "sacd", "hybrid", "minimax cd", "cdv", "shm-cd", "blu-spec cd"}


def base_section(name):
    """'7" Rock & Indie' or 'CD Rock & Indie' -> 'Rock & Indie'; LP section names are returned unchanged."""
    for prefix in AREA_PREFIX.values():
        if name.startswith(prefix) and name[len(prefix):] in _BASE_ORDER:
            return name[len(prefix):]
    return name


def parse_formats(formats):
    """'Vinyl [LP, Album], CD [Album]' -> [('Vinyl', ['LP', 'Album']), ('CD', ['Album'])].
    Splits on commas outside the brackets, as discogs_export.py writes the formats column."""
    out, depth, start, s = [], 0, 0, str(formats or "")
    for i, ch in enumerate(s + ","):
        if ch == "[":
            depth += 1
        elif ch == "]":
            depth = max(depth - 1, 0)
        elif ch == "," and depth == 0:
            part = s[start:i].strip()
            start = i + 1
            if part:
                name, _, rest = part.partition("[")
                descs = [d.strip() for d in rest.rstrip("]").split(",") if d.strip()]
                out.append((name.strip(), descs))
    return out


def is_box_set(formats):
    return any(name.casefold() == "box set" for name, _ in parse_formats(formats))


def media_of(formats):
    """What the record physically is: 'Box Set', '7"', 'CD', 'LP' (any other vinyl) or
    'other'. A box set counts as 'Box Set' whatever is inside."""
    return BOX if is_box_set(formats) else disc_media(formats)


def disc_media(formats):
    """The discs alone: '7"', 'CD', 'LP' (any other vinyl) or 'other', ignoring any box.
    Vinyl wins over CD, so an LP with a bonus CD or 7" counts as 'LP'."""
    parts = parse_formats(formats)
    vinyl_sizes = [d for name, descs in parts if name.casefold() == "vinyl" for d in descs]
    if any(name.casefold() == "vinyl" for name, _ in parts):
        if '7"' in vinyl_sizes and not any(s in vinyl_sizes for s in ("LP", '12"', '10"')):
            return SEVEN
        return "LP"
    if any(name.casefold() in CD_MEDIA for name, _ in parts):
        return CD
    return "other"


def is_seven_inch(formats):
    return disc_media(formats) == SEVEN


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
    """All sections a record matches, best first: specific styles (FIRST_SECTIONS ahead),
    then weak styles, then genres, each in SECTIONS order."""
    strong, weak = set(styles) - WEAK_STYLES, set(styles) & WEAK_STYLES
    hits = [name for name, st, _ in SECTIONS if st & strong]
    hits.sort(key=lambda name: name not in FIRST_SECTIONS)
    hits += [name for name, st, _ in SECTIONS if st & weak and name not in hits]
    hits += [name for name, _, gs in SECTIONS if gs & set(genres) and name not in hits]
    return list(dict.fromkeys(hits)) or [UNSORTED]


def load_overrides(path):
    if not path.exists():
        return {}
    out = {}
    with open(path, newline="", encoding="utf-8-sig") as f:
        for row in csv.DictReader(f):
            artist, section = (row.get("artist") or "").strip(), (row.get("section") or "").strip()
            if not artist or not section:
                continue
            # Overrides name the genre section; the artist's 7"s and CDs follow it
            if section not in _BASE_ORDER:
                sys.exit(f"shelf_overrides.csv: unknown section '{section}' for {artist}. "
                         f"Use one of: {', '.join(_BASE_ORDER)}")
            out[artist.casefold()] = section
    return out


def read_collection(path):
    wb = load_workbook(path, read_only=True)
    if "Collection" not in wb.sheetnames:
        sys.exit(f"{path} has no 'Collection' tab. Run discogs_export.py --mode collection first.")
    rows = list(wb["Collection"].iter_rows(values_only=True))
    headers = [str(h) for h in rows[0]]
    return [dict(zip(headers, r)) for r in rows[1:] if any(v is not None for v in r)]


def build_plan(records, overrides, articles, split_7=True, split_cd=True, split_box=True):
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
                # Where each record's own tags point; all of them are shelved in "section"
                "tags point to": "; ".join(f"{s}: {n}" for s, n in votes.most_common()),
            })

    for r in records:
        if r["_various"]:
            r["_section"] = overrides.get("various", r["_hits"][0])
        else:
            r["_section"] = artist_section[r["_artist"].casefold()]
        # Borderline is about the genre call, so decide it before the record changes area
        r["_borderline"] = (
            "yes" if len(r["_hits"]) > 1 or r["_section"] != r["_hits"][0] else ""
        )
        r["_media"] = media_of(r.get("formats"))
        discs = disc_media(r.get("formats"))
        # A box of 7"s is 7"-sized, so it stays in the 7" area; other boxes get their own
        if r["_media"] == BOX and split_box and discs != SEVEN:
            r["_section"] = BOX_SECTION
        elif (discs == SEVEN and split_7) or (discs == CD and split_cd):
            r["_section"] = AREA_PREFIX[discs] + r["_section"]
        # Compilations go at the end of each section
        r["_sort"] = ("~" if r["_various"] else "") + sort_name(r["_artist"], articles)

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
            "media": r["_media"],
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
            # 7" and CD sections share their genre's colour; box sets get their own
            value = str(row[col].value)
            order = SECTION_ORDER.get(base_section(value), len(FILLS) - 1)
            colour = BOX_FILL if value == BOX_SECTION else FILLS[order % len(FILLS)]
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
    p.add_argument("--per-cube-7", type=int, default=150,
                   help='7" singles per shelf cube, for the space estimate (default 150)')
    p.add_argument("--per-cube-cd", type=int, default=120,
                   help="CDs in jewel cases per shelf cube, for the space estimate (default 120)")
    p.add_argument("--per-cube-box", type=int, default=10,
                   help="box sets per shelf cube, for the space estimate (default 10; boxes vary)")
    p.add_argument("--no-split-box", action="store_true",
                   help="shelve box sets by their discs instead of in a Box Sets section")
    p.add_argument("--no-split-7", action="store_true",
                   help='keep 7" singles inside the LP sections instead of their own area')
    p.add_argument("--no-split-cd", action="store_true",
                   help="keep CDs inside the LP sections instead of their own area")
    p.add_argument("--articles", default="the",
                   help="Comma list of leading words ignored when sorting (default: the). "
                        "Use 'the,a,an' to file A Perfect Circle under P.")
    args = p.parse_args()

    records = read_collection(args.inp)
    overrides = load_overrides(Path(args.overrides))
    articles = [a.strip().casefold() for a in args.articles.split(",") if a.strip()]
    plan, review = build_plan(records, overrides, articles,
                              split_7=not args.no_split_7, split_cd=not args.no_split_cd,
                              split_box=not args.no_split_box)

    per_cube_by_prefix = {AREA_PREFIX[SEVEN]: args.per_cube_7, AREA_PREFIX[CD]: args.per_cube_cd}
    counts = Counter(r["section"] for r in plan)
    summary = []
    for name in sorted(counts, key=lambda s: SECTION_ORDER[s]):
        n = counts[name]
        prefix = name[: len(name) - len(base_section(name))]
        if name == BOX_SECTION:
            per_cube = args.per_cube_box
        else:
            per_cube = per_cube_by_prefix.get(prefix, args.per_cube)
        summary.append({
            "section": name,
            "records": n,
            "share": f"{n / len(plan):.0%}",
            "first_shelf_position": next(r["shelf_order"] for r in plan if r["section"] == name),
            "records_per_cube": per_cube,
            "cubes_needed": round(n / per_cube, 1),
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
        print(f"  {s['section']:<35} {s['records']:>5}  ({s['share']})")
    unsorted = sum(n for s, n in counts.items() if base_section(s) == UNSORTED)
    if unsorted:
        print(f"{unsorted} records had no matching genre or style: see '{UNSORTED}'.")
    other = [r for r in plan if r["media"] == "other"]
    for r in other:
        print(f"Not vinyl or CD, left in {r['section']} (media 'other'): "
              f"{r['artist']} - {r['title']} [{r['formats']}]")
    if review:
        print(f"{len(review)} artists have records tagged for different sections; each artist "
              f"is still shelved in one. Check the Review tab, and move any with "
              f"shelf_overrides.csv.")


if __name__ == "__main__":
    main()

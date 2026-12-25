# DiscogsConnect

Personal Python script that authenticates with the [Discogs API](https://www.discogs.com/developers) (OAuth 1.0a) and exports my vinyl collection and seller inventory to Excel/CSV, including per-track BPM so I can pick records by tempo range.

BPM data provided by [Deezer](https://www.deezer.com) and [GetSongBPM](https://getsongbpm.com).

## What it does

- **Inventory export** (`--mode export`): requests Discogs' official inventory export and downloads the CSV.
- **Inventory listings** (`--mode listings`): pages through `/users/{username}/inventory` into CSV/JSON.
- **Collection export** (`--mode collection`): writes an Excel workbook with these tabs:
  - `Collection`: every copy, with folder, rating and custom fields
  - `Details`: `GET /database/search` result per release
  - `Release Details`: `GET /releases/{id}` per release (tracklist, credits, identifiers, notes, community stats)
  - `Tracks & BPM` (with `--bpm`): one row per track with its BPM, from Deezer first and then GetSongBPM, which also gives key and time signature

## Setup

```
pip install -r requirements.txt
```

1. Create a Discogs app at https://www.discogs.com/settings/developers and set:
   ```
   DISCOGS_CONSUMER_KEY=...
   DISCOGS_CONSUMER_SECRET=...
   ```
2. (Optional, for BPM) BPM comes from Deezer, which needs no key. For tracks Deezer has no BPM for, get a free key at https://getsongbpm.com/api and set `GETSONGBPM_API_KEY`. If the key is missing or rejected, the run uses Deezer alone.

On Windows PowerShell: `$env:DISCOGS_CONSUMER_KEY="..."`

## Usage

```
python discogs_export.py --mode collection                 # Excel with Collection, Details, Release Details
python discogs_export.py --mode collection --bpm           # adds the Tracks & BPM tab
python discogs_export.py --mode collection --folder 1      # one folder only
python discogs_export.py --mode collection --no-details    # skip the search lookups
python discogs_export.py --mode export                     # official inventory CSV
```

The first run opens the Discogs authorization page; paste the verifier code back. Tokens are cached in `~/.discogs_tokens.json`.

Lookups are cached in local JSON files, so interrupted runs resume where they stopped (Ctrl-C during BPM lookups saves progress and still writes the workbook). Discogs allows about 60 requests a minute and GetSongBPM 3,000 an hour, so large collections take a while. Deezer is faster: lookups run 4 at a time, under its limit of 50 requests per 5 seconds.

BPM lookups print one line per track (add `--quiet` for a summary every 100 tracks).

Deezer finds most tracks but often has no BPM for them. Add `--analyze` to estimate those from the audio: the script downloads Deezer's 30-second preview into memory (nothing is saved) and measures the tempo with [librosa](https://librosa.org). Install it first with `pip install librosa`. Tested against tracks with a known BPM, about 2 in 3 estimates were within 3%, and 1 in 10 came out at half or double. Use `bpm_half` / `bpm_double` to catch those.

```
python discogs_export.py --mode collection --bpm --analyze --no-details
```

In the `Tracks & BPM` tab:
- `bpm_source`: `deezer`, `getsongbpm` or `analysis` (estimated from the preview). Looked-up values win over estimates.
- `bpm_match`: `match`, `estimated from preview`, `found, no BPM` (Deezer has the track but no BPM for it), `low-confidence`, `not found` or `not looked up yet`.
- `deezer_url` and `getsongbpm_url`: the matched track on each site.

## Shelf plan

`shelf_plan.py` reads the `Collection` tab of `discogs_collection.xlsx` (no API calls) and plans the shelves by genre section, A to Z inside each:

```
python shelf_plan.py                       # writes discogs_shelf_plan.xlsx
python shelf_plan.py --articles the,a,an   # also file "A Perfect Circle" under P
python shelf_plan.py --no-split-7          # keep 7" singles inside the LP sections
python shelf_plan.py --no-split-cd         # keep CDs inside the LP sections
python shelf_plan.py --no-split-box        # shelve box sets by their discs
```

The shelves run in four areas: LPs, then 7" singles, then CDs, then box sets. The 7" and CD areas use the same genre sections (`7" Hardcore & Punk`, `CD Rock & Indie`, ...), A to Z inside each, and an artist's 7"s and CDs follow the genre of their LPs.

- **7"**: every vinyl disc is 7". An LP with a bonus 7" stays with the LPs.
- **CD**: a CD or CD-R with no vinyl. An LP with a bonus CD stays with the LPs.
- Anything else with no vinyl, such as a download-only release, stays in the LP sections with `other` in the `media` column.

- **Box Sets**: anything with a `Box Set` format goes in one `Box Sets` section at the very end, A to Z by artist, because boxes are taller and deeper than the rest. A box of 7"s only stays in the 7" area, since it is 7"-sized.

`--per-cube-7` (default 150), `--per-cube-cd` (default 120) and `--per-cube-box` (default 10) set how many fit in a cube for the space estimate.

- `Shelf Plan` tab: every record in shelf order, with section, position, the divider letter and media (`LP`, `7"`, `CD`, `Box Set` or `other`).
- `Sections` tab: records per section and how many shelf cubes each needs (`--per-cube`, default 80 LPs).
- `Review` tab: artists whose records' tags point to more than one section, and artists moved by an override. Each artist is still shelved in one section: `tags point to` only shows how the tags split.

A record goes to the first section whose Discogs styles it matches, then by genre. Some tags need care:
- **Emo**: records tagged Emo or Pop Punk go to `Emo & Pop Punk`, unless they are also tagged Hardcore or Post-Hardcore.
- **Punk**: a plain `Punk` tag counts only when no more specific style matches.
- **Pop**: a `Pop` genre sends a record to `Electronic & Pop` only when no Rock, Hip Hop, Jazz, Soul or Funk genre matches first.
- **Alternative Rock**: Discogs gives this tag to most indie bands, so it counts as `Rock & Indie`.
- **Soundtracks**: a Soundtrack or Score style sends a record to `Soundtracks & Other`, whatever its other styles and genres. `Classical` takes the Classical records without one.

Each artist stays in one section (the one most of their records point to). To move one, add it to `shelf_overrides.csv` (`artist,section`). Edit `SECTIONS` at the top of the script to change the sections or their order.

## Notes

- `bpm` is only filled for confident title/artist matches; weaker hits go to `candidate_bpm (review)`. Use `bpm_half` / `bpm_double` to catch half-time and double-time errors when filtering.
- Output files, caches and tokens are git-ignored. Never commit API keys.

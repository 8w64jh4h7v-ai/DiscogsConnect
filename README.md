# DiscogsConnect

Personal Python script that authenticates with the [Discogs API](https://www.discogs.com/developers) (OAuth 1.0a) and exports my vinyl collection and seller inventory to Excel/CSV, including per-track BPM so I can pick records by tempo range.

BPM data provided by [GetSongBPM](https://getsongbpm.com).

## What it does

- **Inventory export** (`--mode export`): requests Discogs' official inventory export and downloads the CSV.
- **Inventory listings** (`--mode listings`): pages through `/users/{username}/inventory` into CSV/JSON.
- **Collection export** (`--mode collection`): writes an Excel workbook with these tabs:
  - `Collection`: every copy, with folder, rating and custom fields
  - `Details`: `GET /database/search` result per release
  - `Release Details`: `GET /releases/{id}` per release (tracklist, credits, identifiers, notes, community stats)
  - `Tracks & BPM` (with `--bpm`): one row per track with BPM, key and time signature from GetSongBPM

## Setup

```
pip install -r requirements.txt
```

1. Create a Discogs app at https://www.discogs.com/settings/developers and set:
   ```
   DISCOGS_CONSUMER_KEY=...
   DISCOGS_CONSUMER_SECRET=...
   ```
2. (For BPM) get a free key at https://getsongbpm.com/api and set `GETSONGBPM_API_KEY`.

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

Lookups are cached in local JSON files, so interrupted runs resume where they stopped (Ctrl-C during BPM lookups saves progress and still writes the workbook). Discogs allows about 60 requests a minute and GetSongBPM 3,000 an hour, so large collections take a while.

## Notes

- `bpm` is only filled for confident title/artist matches; weaker hits go to `candidate_bpm (review)`. Use `bpm_half` / `bpm_double` to catch half-time and double-time errors when filtering.
- Output files, caches and tokens are git-ignored. Never commit API keys.

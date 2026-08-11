# Kodi library tools

Export a Kodi video library to a spreadsheet, edit titles in the spreadsheet, and
push those edits back into Kodi over its JSON-RPC HTTP API.

Only two fields are ever written back: **Title** and **Sort Title**. Everything
else in the export is read-only reference data.

---

## Setup

Requires Python 3.9+ (developed on 3.13) and `openpyxl` for `.xlsx` support:

```bash
python3 -m venv .venv
.venv/bin/pip install openpyxl
```

Connection settings come from a `.env` file beside the scripts. **The process
environment is never read** — `.env` is the single source of truth, so nothing is
inherited from an exported shell variable and no host is baked into the source.

```bash
cp .env.example .env      # then edit .env
```

```ini
KODI_HOST=kodi.local
KODI_PORT=8080
KODI_USER=kodi
KODI_PASSWORD=changeme
```

Any setting can be overridden for a single run with the matching flag
(`--host`, `--port`, `--user`, `--password`). If a setting is supplied by neither,
the script names exactly what is missing and exits `2` before connecting.

On the Kodi side, enable **Settings → Services → Control → Allow remote control
via HTTP** and set a username and password. The account needs `ReadData` for the
export and `UpdateData` for the write step.

---

## The pipeline

```
   media_list.py            update_parser.py           title_update.py
   ─────────────            ────────────────           ───────────────
   Kodi ──► movies.xlsx     movies.xlsx       ─┐
                            movies-edited.xlsx ├─► updates.csv ──► Kodi
                                               ┘
   (reads Kodi)             (never contacts Kodi)      (writes Kodi)
```

A full round trip:

```bash
.venv/bin/python media_list.py                                     # 1. export
cp movies.xlsx movies-edited.xlsx                                  # 2. edit the COPY
#    ...edit Title / Sort Title in movies-edited.xlsx...
.venv/bin/python update_parser.py --modified movies-edited.xlsx    # 3. diff
.venv/bin/python title_update.py                                   # 4. dry run — review!
.venv/bin/python title_update.py --apply                           # 5. write
```

**Keep `movies.xlsx` pristine.** It is the "before" side of the diff. Edit a copy.

---

## 1. `media_list.py` — export

One run exports **one** media type to its own file.

```bash
.venv/bin/python media_list.py                # movies (default) -> movies.xlsx
.venv/bin/python media_list.py --type tv      # TV shows         -> tv.xlsx
.venv/bin/python media_list.py --out library.csv --format csv
.venv/bin/python media_list.py --limit 20 --out sample.xlsx    # quick test
```

| Flag | Default | Purpose |
| --- | --- | --- |
| `--type {movies,tv}` | `movies` | Which media type to export |
| `--out PATH` | `movies.xlsx` / `tv.xlsx` | Output file |
| `--format {auto,xlsx,csv}` | `auto` | `auto` picks from the `--out` extension |
| `--limit N` | — | Cap items fetched, for quick tests |
| `--skip-unidentified` | off | Skip the unidentified-file scan |
| `--scan-depth N` | `8` | How deep to walk each video source |
| `--max-dirs N` | `2000` | Safety cap on directories scanned |
| `--host/--port/--user/--password` | from `.env` | Connection |
| `--logfile PATH` | `media_list.log` | Log destination |
| `--timeout SECS` | `15.0` | Per-request timeout |
| `-v, --verbose` | off | Debug output on the console |

> When testing with `--limit`, pass `--out` as well. Otherwise the truncated
> result overwrites your real export.

### Columns

Movies: `Kodi ID, Title, Sort Title, Year, Genre, Type, Rating, Runtime (min),
Director, Studio, Watched, Date Added, Path, Plot` + 20 `Art:` columns
(34 total).

TV: `Kodi ID, Title, Sort Title, Year, Genre, Type, Seasons, Episodes, Rating,
Studio, Watched, Date Added, Path, Plot` + 9 `Art:` columns (23 total).

`Kodi ID` is the library primary key (`movieid` / `tvshowid`). Movie IDs and show
IDs are **separate sequences** — id 1 exists in both — so `Kodi ID` is unique only
when paired with `Type`. That is why `Type` is kept in both files.

### Artwork columns

Each art type Kodi has assigned gets its own column, holding the decoded path
(Kodi's `image://` wrapper and percent-encoding are unwrapped). These are
**read-only reference data** — editing them does nothing but produce an "ignored,
not an updatable field" warning from `update_parser.py`.

Movies: `Poster, Fanart, Clearlogo, Clearart, Discart, Banner, Landscape, Keyart,
Thumb, Icon`, then the movie set's own art as `Set Poster, Set Fanart, Set
Clearlogo, Set Clearart, Set Discart, Set Banner, Set Landscape, Set Keyart`, plus
the legacy flat keys `Set (legacy)` and `Setfanart (legacy)`.

TV: `Poster, Fanart, Clearlogo, Clearart, Banner, Landscape, Keyart, Characterart,
Icon`.

Three columns look useful but usually aren't:

- **`Art: Icon`** is Kodi's built-in placeholder (`DefaultVideo.png`) for movies —
  it is populated for every movie and means nothing. On TV shows it is real.
- **`Art: Thumb`** is a frame Kodi extracted from the video file
  (`video@…/FILE.iso`), not an artwork file.
- **`Art: Set (legacy)` / `Setfanart (legacy)`** are the old flat keys, rarely
  populated. The set artwork you actually want is in the `Set Poster` /
  `Set Fanart` columns, which Kodi derives from the movie's set.

Art is *writable* through Kodi's API (`SetMovieDetails`'s `art` parameter), and the
candidates offered by the UI's **Manage → Choose Art** dialog can be listed with
`VideoLibrary.GetAvailableArtTypes` / `GetAvailableArt`. Neither is used by these
tools, which read art and write only titles.

### Unidentified files

The movies export also walks Kodi's configured video sources and appends, **at the
bottom**, any video file the library has no entry for:

```
Kodi ID | Title                    | Type         | Path
(blank) | UNTITLED_DISC_01.iso     | Unidentified | M:\movies\UNTITLED_DISC_01.iso
```

These are **informational only**. A file Kodi has not identified has no library
ID, and Kodi's JSON-RPC API has no way to create one — the video methods are
`Get*`, `Set*Details`, `Refresh*`, `Remove*`, `Scan` and `Clean`, with no
`AddMovie`. Both update scripts therefore refuse these rows, and no artwork can be
attached to them either.

To bring one into the library: make it identifiable in Kodi (rename it to
`Title (Year).ext`, or add an `.nfo` beside it), then rescan the source. Kodi
creates the entry, the scraper fetches artwork, and it gets an ID — after which
the normal pipeline can adjust its titles.

Two limits worth knowing:

- The scan only covers Kodi's **configured video sources**. Media stored outside
  them is invisible to it.
- If the scan hits `--scan-depth` or `--max-dirs` it logs a loud
  `may be INCOMPLETE` warning rather than silently truncating.

---

## 2. `update_parser.py` — diff two exports

Compares the pristine export against your edited copy and writes an update file
containing **only the rows and columns that changed**. This script never contacts
Kodi — it is pure file-to-file, so it is safe to run and re-run freely.

```bash
.venv/bin/python update_parser.py --modified movies-edited.xlsx
.venv/bin/python update_parser.py --original tv.xlsx --modified tv-edited.xlsx --out tv-updates.csv
```

| Flag | Default | Purpose |
| --- | --- | --- |
| `--original PATH` | `movies.xlsx` | The untouched export |
| `--modified PATH` | *(required)* | Your edited copy |
| `--out PATH` | `updates.csv` | Update file to write |
| `--logfile PATH` | `update_parser.log` | Log destination |

### The update file

```csv
Kodi ID,Type,Path,Current Title,New Title,New Sort Title
12,Movie,M:\movies\EXAMPLE_MOVIE.iso,Example Movie The,The Example Movie,Example Movie
34,Movie,M:\movies\ANOTHER_FILM.iso,Another Film,,Another Film
```

- `Kodi ID`, `Type`, `Path`, `Current Title` identify the item — they are not edits.
- `New Title` / `New Sort Title` appear **only if at least one row changes that
  field**. If you only touched sort titles, there is no `New Title` column at all.
- A blank cell means "leave this field alone".
- Blanking a cell in the edited export means *clear it*, emitted as the token
  `<CLEAR>`. Titles cannot be cleared, so a blanked Title is refused here.

### How rows are matched

`Path` first, then `Kodi ID`. Path is the stable identity — Kodi reassigns IDs when
a library is rebuilt. **The original export always wins**, since it was read
straight from Kodi:

| Situation | Behaviour |
| --- | --- |
| Path matches, ID differs | warns, uses the export's ID |
| ID matches, Path differs | warns, uses the export's ID and Path — *but only if the read-only columns still agree* |
| Both differ | **refused as ambiguous** — re-export and redo the edit |
| Row missing from your copy | reported; nothing is ever deleted from Kodi |
| Row added that isn't in the export | reported and ignored |
| Any non-updatable column edited | reported and ignored |

That second row matters. When an ID matches but the Path does not, the parser
corroborates using the columns you cannot edit (Year, Runtime, Director…). If
those also disagree, that ID now belongs to a *different* item and the row is
refused — otherwise a mistyped ID could rename the wrong movie.

---

## 3. `title_update.py` — write to Kodi

**Dry run is the default.** Nothing is written without `--apply`.

```bash
.venv/bin/python title_update.py                     # dry run of updates.csv
.venv/bin/python title_update.py --apply             # write
.venv/bin/python title_update.py --in tv-updates.csv --apply
```

| Flag | Default | Purpose |
| --- | --- | --- |
| `--in PATH` | `updates.csv` | Update file from `update_parser.py` |
| `--apply` | **off** | Actually write. Without it, nothing changes. |
| `--allow-clear` | off | Honour `<CLEAR>` tokens (clears a sort title) |
| `--force` | off | Write even when the stale-row guards trip |
| `--host/--port/--user/--password` | from `.env` | Connection |
| `--logfile PATH` | `title_update.log` | Log destination |
| `--timeout SECS` | `15.0` | Per-request timeout |

### Guards

Before writing any row, all of these must pass (`--force` overrides the stale checks):

1. **Path check** — Kodi's current file for that ID must match the row's `Path`.
   This is the strongest check: it survives title edits.
2. **Title check** — `Current Title` must match the title Kodi holds right now. A
   mismatch means the export is stale.
3. **Unidentified rows** are refused outright — no ID exists to write to.
4. **`<CLEAR>`** is refused unless `--allow-clear` is given; a title is never cleared.

Refusals are **per field, not per row**: a row can have its sort-title clear
refused while its title change still goes through, so the same row may appear in
both the skip list and the change list.

After applying, the script **re-reads every value from Kodi** to confirm it landed.
A write that reports OK but doesn't stick is logged as `VERIFY FAILED`, and the run
exits non-zero rather than claiming success.

---

## What can and cannot be written

Kodi's `SetMovieDetails` / `SetTVShowDetails` accept many fields, but these tools
deliberately write only two:

| Field | Written? |
| --- | --- |
| `Title` | yes |
| `Sort Title` | yes |
| Genre, Plot, Studio, Rating, Date Added, Watched, Director, Year | no — supported by the API, not by these tools |
| Seasons, Episodes | no — derived by Kodi, not settable |
| **Path** | no — **no API field exists**; a file's location changes only by moving it and rescanning |

Two cautions about titles:

- Changing a `Title` edits the **library database, not the disk**. The file keeps
  its original name.
- A **re-scrape can overwrite it**. If a source has NFO files or gets refreshed,
  manually-set titles can revert. Sort titles are generally stickier. Test on one
  item before committing to hundreds.

---

## Exit codes

| Code | Meaning |
| --- | --- |
| `0` | Success (a dry run that found changes also exits `0`) |
| `2` | Connection settings missing from `.env` and flags |
| `3` | Could not reach Kodi (ping failed) |
| `4` | Input file missing, empty, or missing required columns |
| `5` | `title_update.py` only — one or more writes failed or failed verification |

---

## Kodi compatibility

**Developed and verified against Kodi 21.1.3 (Omega)**, including the write path.

Other versions are **untested**. What the tools actually depend on:

| Method | Used by |
| --- | --- |
| `JSONRPC.Ping` | all (connection check) |
| `VideoLibrary.GetMovies`, `GetTVShows`, `GetSeasons` | `media_list.py` |
| `VideoLibrary.GetEpisodes`, `GetMusicVideos` | `media_list.py` (unidentified scan) |
| `Files.GetSources`, `Files.GetDirectory` | `media_list.py` (unidentified scan) |
| `VideoLibrary.SetMovieDetails`, `SetTVShowDetails` | `title_update.py` |

These are long-established core methods, and the fields used (`title`, `sorttitle`,
`file`, `dateadded`, `playcount`, …) are equally long-standing. Kodi 19 (Matrix)
and 20 (Nexus) should work unchanged, and 17/18 very likely will — but that is an
expectation from the API surface used, not something that has been run.

**The failure mode is a safe one.** The scripts do not negotiate capabilities or
probe for supported fields. If a version doesn't support something requested, Kodi
returns a JSON-RPC error, the call raises, and the run aborts with that error
logged. It will not silently skip fields, write partial data, or corrupt the
library. And since writing requires `--apply`, the first thing you would do on a
new version — a dry run — cannot change anything regardless.

On an untested Kodi version:

1. Run `media_list.py --limit 5 --out sample.xlsx`. If the export succeeds, the
   read fields are supported.
2. Run `title_update.py` **without** `--apply` and read the plan.
3. Apply to one item, confirm it in the Kodi UI, then do the rest.

Future major versions may rename or retire fields; repeat step 1 after an upgrade.
A startup check logging `JSONRPC.Version` would surface mismatches immediately —
a reasonable addition, but not present today.

---

## Files

| File | Role |
| --- | --- |
| `media_list.py` | Export a media type from Kodi to a spreadsheet |
| `update_parser.py` | Diff pristine vs. edited export → update file (no Kodi contact) |
| `title_update.py` | Apply an update file to Kodi (dry run by default) |
| `sheet_io.py` | Shared `.xlsx`/`.csv` reading and writing |
| `.env.example` | Template for your `.env` (which is gitignored) |
| `movies.xlsx`, `tv.xlsx`, `updates.csv` | Generated output (gitignored) |
| `*.log` | Per-script run logs, overwritten each run (gitignored) |
| `test_tmp/` | Throwaway scripts and fixtures (gitignored) |

---

## Troubleshooting

**`Missing connection setting(s)`** — `.env` is absent or incomplete. Copy
`.env.example` to `.env` and fill it in. Exporting shell variables will not work:
the scripts read `.env` only.

**`Authentication failed`** — check `KODI_USER` / `KODI_PASSWORD`, and that Kodi's
web server has a username and password configured.

**`Cannot reach http://…/jsonrpc`** — Kodi's web server is off, the host or port is
wrong, or a firewall is in the way.

**Every row is skipped as "stale"** — your export predates changes made in Kodi.
Re-export, redo the edits, re-run the parser.

**`Sort Title` is empty everywhere** — that is the real library value; Kodi leaves
`sorttitle` unset until you give an item one. When unset, Kodi sorts by `Title`.

**The parser reports "no changes"** — you edited the pristine export itself instead
of a copy, so both sides of the diff are identical.

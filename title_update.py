#!/usr/bin/env python3
"""
title_update.py — Apply an update file produced by update_parser.py to Kodi.

DRY RUN IS THE DEFAULT. Nothing is ever written unless you pass --apply.

Only two fields can be written: Title and Sort Title. This script does not read
the export — it reads the small update file, which holds only changed rows and
changed columns:

    Kodi ID, Type      — identify the library item
    Current Title      — the title as it was when the export was taken
    New Title          — optional; present only if titles changed
    New Sort Title     — optional; present only if sort titles changed

Before writing, "Current Title" is checked against the title Kodi holds right now
for that ID. A mismatch means the export is stale (e.g. the library was rebuilt
and IDs were reassigned), so the row is skipped rather than risk writing onto the
wrong item. Override with --force.

The token <CLEAR> in New Sort Title means "clear this value", and is only acted
on with --allow-clear. Titles cannot be cleared.

Examples:
    .venv/bin/python title_update.py                     # dry run of updates.csv
    .venv/bin/python title_update.py --apply             # actually write
    .venv/bin/python title_update.py --in other.csv --apply
"""

from __future__ import annotations

import argparse
import sys
import time
from pathlib import Path

from media_list import (KodiRPC, load_dotenv, missing_settings, setup_logging,
                        LOG, UNIDENTIFIED)
from sheet_io import read_sheet

CLEAR = "<CLEAR>"
REQUIRED_COLUMNS = ("Kodi ID", "Type", "Current Title")
FIELD_COLUMNS = {"New Title": "title", "New Sort Title": "sorttitle"}

KIND_METHOD = {
    "Movie": ("VideoLibrary.SetMovieDetails", "movieid"),
    "TV": ("VideoLibrary.SetTVShowDetails", "tvshowid"),
}


def norm_path(p: str) -> str:
    """Compare paths case-insensitively, ignoring a trailing separator."""
    return (p or "").strip().rstrip("\\/").lower()


def fetch_current(rpc: KodiRPC) -> tuple[dict, dict]:
    """Current title/sorttitle for every movie and TV show, keyed by ID."""
    LOG.info("Fetching current titles from Kodi ...")
    movies = rpc.call("VideoLibrary.GetMovies",
                      {"properties": ["title", "sorttitle", "file"]}).get("movies", [])
    shows = rpc.call("VideoLibrary.GetTVShows",
                     {"properties": ["title", "sorttitle", "file"]}).get("tvshows", [])
    LOG.info("Library holds %d movies and %d TV shows.", len(movies), len(shows))
    return ({m["movieid"]: m for m in movies},
            {s["tvshowid"]: s for s in shows})


def build_plan(rows, by_movie, by_show, allow_clear: bool, force: bool):
    """Return (changes, skips); each change is one item with 1-2 fields to write."""
    changes, skips = [], []

    for n, row in enumerate(rows, start=2):  # +2: header is row 1
        kind = row.get("Type", "")
        raw_id = row.get("Kodi ID", "")
        current_title = row.get("Current Title", "")

        if kind == UNIDENTIFIED:
            skips.append((n, current_title,
                          "unidentified file — no Kodi ID exists, so nothing can be written. "
                          "Identify it in Kodi first."))
            continue
        if kind not in KIND_METHOD:
            skips.append((n, current_title, f"unknown Type {kind!r}"))
            continue
        try:
            kid = int(float(raw_id))
        except (TypeError, ValueError):
            skips.append((n, current_title, f"unusable Kodi ID {raw_id!r}"))
            continue

        live = (by_movie if kind == "Movie" else by_show).get(kid)
        if live is None:
            skips.append((n, current_title, f"{kind} id {kid} is not in the library"))
            continue

        # Path is the strongest identity check: it survives title edits, so a
        # mismatch means this ID now points at a different file entirely.
        want_path = norm_path(row.get("Path", ""))
        live_path = norm_path(live.get("file", ""))
        if want_path and live_path and want_path != live_path and not force:
            skips.append((n, current_title,
                          f"stale row — Kodi id {kid} now points at {live.get('file', '')!r}, "
                          f"not {row.get('Path', '')!r} (use --force to write anyway)"))
            continue

        live_title = live.get("title", "")
        if current_title and live_title != current_title and not force:
            skips.append((n, current_title,
                          f"stale row — Kodi id {kid} is now {live_title!r} (use --force to write anyway)"))
            continue

        fields = {}
        for column, api_field in FIELD_COLUMNS.items():
            want = row.get(column, "")
            if not want:
                continue
            have = (live.get(api_field) or "")
            if want == CLEAR:
                if api_field == "title":
                    skips.append((n, current_title, "refusing to clear a title"))
                    continue
                if not allow_clear:
                    skips.append((n, current_title,
                                  f"{column} is <CLEAR> but --allow-clear was not given"))
                    continue
                want = ""
            if want == have:
                continue
            fields[api_field] = {"old": have, "new": want}

        if fields:
            changes.append({"row": n, "kind": kind, "id": kid,
                            "title": live_title, "fields": fields})

    return changes, skips


def describe(change) -> str:
    return "; ".join(f"{f}: {v['old']!r} -> {v['new']!r}" for f, v in change["fields"].items())


def log_plan(changes, skips, total_rows: int) -> None:
    LOG.info("Read %d update row(s).", total_rows)
    if skips:
        LOG.warning("%d row(s) skipped:", len(skips))
        for n, title, why in skips:
            LOG.warning("  row %d  %-40.40s  %s", n, title, why)
    if not changes:
        LOG.info("Nothing to change — Kodi already matches this update file.")
        return
    LOG.info("%d item(s) to update:", len(changes))
    for c in changes:
        LOG.info("  %-5s id %-5d %-40.40s  %s", c["kind"], c["id"], c["title"], describe(c))


def apply_changes(rpc: KodiRPC, changes) -> tuple[int, int]:
    """Write each change, then read the values back to confirm they landed."""
    ok = failed = 0
    for i, c in enumerate(changes, 1):
        method, id_key = KIND_METHOD[c["kind"]]
        params = {id_key: c["id"]}
        params.update({f: v["new"] for f, v in c["fields"].items()})
        try:
            rpc.call(method, params)
            LOG.info("  [%d/%d] %s id %d: %s", i, len(changes), c["kind"], c["id"], describe(c))
            ok += 1
        except Exception as exc:
            LOG.error("  [%d/%d] %s id %d FAILED: %s", i, len(changes), c["kind"], c["id"], exc)
            failed += 1

    if ok:
        LOG.info("Verifying %d written item(s) ...", ok)
        by_movie, by_show = fetch_current(rpc)
        for c in changes:
            live = (by_movie if c["kind"] == "Movie" else by_show).get(c["id"], {})
            for field, v in c["fields"].items():
                got = live.get(field) or ""
                if got != v["new"]:
                    LOG.error("  VERIFY FAILED %s id %d %s: expected %r, Kodi holds %r",
                              c["kind"], c["id"], field, v["new"], got)
                    failed += 1
                    ok -= 1
                    break
    return ok, failed


def main() -> int:
    here = Path(__file__).resolve().parent
    env_path = here / ".env"
    cfg = load_dotenv(env_path)
    ap = argparse.ArgumentParser(
        description="Apply an update file (Title / Sort Title only) to Kodi.")
    ap.add_argument("--in", dest="infile", default=str(here / "updates.csv"),
                    help="Update file from update_parser.py (default: updates.csv)")
    ap.add_argument("--apply", action="store_true",
                    help="Actually write to Kodi. Without this flag the run is a dry run.")
    ap.add_argument("--allow-clear", action="store_true",
                    help="Honour <CLEAR> tokens (clears a sort title)")
    ap.add_argument("--force", action="store_true",
                    help="Write even when Current Title disagrees with Kodi's title")
    ap.add_argument("--host", default=cfg.get("KODI_HOST"))
    ap.add_argument("--port", type=int, default=cfg.get("KODI_PORT"))
    ap.add_argument("--user", default=cfg.get("KODI_USER"))
    ap.add_argument("--password", default=cfg.get("KODI_PASSWORD"))
    ap.add_argument("--logfile", default=str(here / "title_update.log"))
    ap.add_argument("--timeout", type=float, default=15.0)
    ap.add_argument("-v", "--verbose", action="store_true")
    args = ap.parse_args()

    setup_logging(Path(args.logfile), args.verbose)
    mode = "APPLY (will write)" if args.apply else "DRY RUN (no changes will be written)"
    LOG.info("=== Kodi title update — %s ===", mode)
    LOG.info("Update file: %s", args.infile)

    missing = missing_settings(args, env_path)
    if missing:
        LOG.error("Missing connection setting(s): %s", ", ".join(missing))
        LOG.error("Add them to %s (see .env.example), or pass the matching --flag.", env_path)
        return 2

    try:
        rows = read_sheet(Path(args.infile))
    except FileNotFoundError:
        LOG.error("Update file not found: %s", args.infile)
        LOG.error("Produce one with update_parser.py --modified <your edited export>.")
        return 4
    if not rows:
        LOG.error("Update file has no data rows.")
        return 4

    missing = [c for c in REQUIRED_COLUMNS if c not in rows[0]]
    if missing:
        LOG.error("Update file is missing column(s): %s", ", ".join(missing))
        return 4
    if not any(c in rows[0] for c in FIELD_COLUMNS):
        LOG.error("Update file has neither a 'New Title' nor a 'New Sort Title' column.")
        return 4

    rpc = KodiRPC(args.host, args.port, args.user, args.password, args.timeout)
    try:
        rpc.ping()
    except Exception:
        LOG.error("Ping failed — aborting.")
        return 3

    t0 = time.monotonic()
    by_movie, by_show = fetch_current(rpc)
    changes, skips = build_plan(rows, by_movie, by_show, args.allow_clear, args.force)
    log_plan(changes, skips, len(rows))

    if not changes:
        LOG.info("=== Done (nothing to do) in %.1fs ===", time.monotonic() - t0)
        return 0

    if not args.apply:
        LOG.info("DRY RUN — nothing was written. Re-run with --apply to make these %d change(s).",
                 len(changes))
        LOG.info("=== Done in %.1fs ===", time.monotonic() - t0)
        return 0

    LOG.info("Applying %d change(s) ...", len(changes))
    ok, failed = apply_changes(rpc, changes)
    LOG.info("Wrote and verified %d item(s); %d failed. (%.1fs)",
             ok, failed, time.monotonic() - t0)
    LOG.info("=== Done ===")
    return 5 if failed else 0


if __name__ == "__main__":
    sys.exit(main())

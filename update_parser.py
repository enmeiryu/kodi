#!/usr/bin/env python3
"""
update_parser.py — Diff an untouched export against your edited copy of it and
write a small update file containing ONLY the rows and columns that changed.

    .venv/bin/python media_list.py                       # movies.xlsx (pristine)
    cp movies.xlsx movies-edited.xlsx                    # edit titles in there
    .venv/bin/python update_parser.py --modified movies-edited.xlsx
    .venv/bin/python title_update.py                     # dry run of updates.csv
    .venv/bin/python title_update.py --apply             # write to Kodi

Only two fields are updatable: Title and Sort Title. Edits to any other column
are reported and ignored — nothing else is ever written back to Kodi.

The update file carries:
    Kodi ID, Type      — identify the library item
    Current Title      — the ORIGINAL title, used by title_update.py as a
                         stale-spreadsheet guard (it must still match Kodi)
    New Title          — only present if some row changes its title
    New Sort Title     — only present if some row changes its sort title

A cell you blank out means "clear this value"; that is emitted as the literal
token <CLEAR>, and title_update.py refuses to act on it without --allow-clear.
Titles cannot be cleared (Kodi needs a title), so a blanked Title is refused here.
"""

from __future__ import annotations

import argparse
import sys
from pathlib import Path

from media_list import setup_logging, LOG, UNIDENTIFIED
from sheet_io import read_sheet, write_csv

CLEAR = "<CLEAR>"
KEY_COLUMNS = ["Kodi ID", "Type", "Path", "Current Title"]
UPDATABLE = [("Title", "New Title"), ("Sort Title", "New Sort Title")]
REQUIRED_COLUMNS = ("Kodi ID", "Type", "Path", "Title", "Sort Title")


def norm_path(p: str) -> str:
    """Compare paths case-insensitively, ignoring a trailing separator."""
    return (p or "").strip().rstrip("\\/").lower()


def id_key(row: dict) -> tuple[str, str]:
    return (row.get("Type", ""), row.get("Kodi ID", ""))


def drop_unidentified(rows: list[dict], label: str) -> list[dict]:
    """Unidentified files have no library ID, so they can never be updated."""
    keep = [r for r in rows if r.get("Type") != UNIDENTIFIED]
    dropped = len(rows) - len(keep)
    if dropped:
        LOG.info("Ignoring %d unidentified row(s) in the %s file — they have no Kodi ID and "
                 "cannot be updated. Identify them in Kodi first.", dropped, label)
    return keep


def index_rows(rows: list[dict], label: str) -> tuple[dict, dict]:
    """Index rows both ways: by normalised Path, and by (Type, Kodi ID).

    Rows must already carry "_row" (their real spreadsheet line).
    """
    by_path, by_id = {}, {}
    for row in rows:
        n = row["_row"]
        k = id_key(row)
        p = norm_path(row.get("Path", ""))
        if not k[1] or not k[0]:
            LOG.warning("%s row %d: missing Kodi ID or Type — ignored", label, n)
            continue
        if p:
            if p in by_path:
                LOG.warning("%s row %d: duplicate Path %s — keeping the first",
                            label, n, row.get("Path", ""))
            else:
                by_path[p] = row
        if k in by_id:
            LOG.warning("%s row %d: duplicate %s id %s — keeping the first", label, n, k[0], k[1])
        else:
            by_id[k] = row
    return by_path, by_id


def match_row(mod, orig_by_path, orig_by_id, notes):
    """Find the original row for a modified row using Path first, then Kodi ID.

    Path is the stable identity — Kodi IDs are reassigned when a library is
    rebuilt. When the two disagree, the ORIGINAL export wins: it was read
    straight from Kodi, so its ID is the one that will be written.
    """
    mp = norm_path(mod.get("Path", ""))
    mk = id_key(mod)
    row = mod["_row"]

    by_path = orig_by_path.get(mp) if mp else None
    by_id = orig_by_id.get(mk)

    if by_path is not None:
        if id_key(by_path) != mk:
            notes.append(
                f"row {row}: Path matches but Kodi ID differs — export has "
                f"{id_key(by_path)[0]} id {id_key(by_path)[1]}, edited file says {mk[0]} id {mk[1]}; "
                f"using the export's id {id_key(by_path)[1]}")
        return by_path

    if by_id is not None:
        # The ID agrees but the Path does not, so one of them is wrong. Corroborate
        # with the columns nobody is allowed to edit: if those also disagree, this
        # ID now belongs to a DIFFERENT item (IDs get reused when a library is
        # rebuilt) and writing to it would rename the wrong thing.
        conflicts = [c for c in by_id
                     if c not in ("_row", "Title", "Sort Title", "Path", "Kodi ID")
                     and c in mod and mod[c] != by_id[c]]
        if conflicts:
            notes.append(
                f"row {row}: AMBIGUOUS — {mk[0]} id {mk[1]} in the export is "
                f"{by_id.get('Title', '')!r} at {by_id.get('Path', '')!r}, but this row says "
                f"{mod.get('Path', '')!r} and disagrees on {', '.join(sorted(conflicts))}. "
                "Refusing to guess; re-export and redo the edit.")
            return None
        notes.append(
            f"row {row}: {mk[0]} id {mk[1]} matches but Path differs — export has "
            f"{by_id.get('Path', '')!r}, edited file says {mod.get('Path', '')!r}; "
            f"matching on id and using the export's id and path")
        return by_id

    if not mp:
        notes.append(f"row {row}: no Path and no matching Kodi ID — ignored")
    else:
        notes.append(f"row {row}: neither Path {mod.get('Path', '')!r} nor {mk[0]} id {mk[1]} "
                     "is in the original export — ignored")
    return None


def build_updates(orig_by_path, orig_by_id, modified: list[dict]):
    """Return (updates, used_columns, notes) for rows whose Title/Sort Title changed."""
    updates, notes = [], []
    used = set()
    matched = set()

    for mod in modified:
        orig = match_row(mod, orig_by_path, orig_by_id, notes)
        if orig is None:
            continue
        matched.add(id(orig))

        # The original export came from Kodi, so its ID and Path are authoritative.
        entry = {
            "Kodi ID": orig.get("Kodi ID", ""),
            "Type": orig.get("Type", ""),
            "Path": orig.get("Path", ""),
            "Current Title": orig.get("Title", ""),
        }
        k = id_key(orig)
        changed = False

        for field, out_col in UPDATABLE:
            before = orig.get(field, "")
            after = mod.get(field, "")
            if after == before:
                continue
            if not after:
                if field == "Title":
                    notes.append(f"row {mod['_row']}: {k[0]} id {k[1]} blanked its Title — "
                                 "refused (a title cannot be cleared)")
                    continue
                after = CLEAR
            entry[out_col] = after
            used.add(out_col)
            changed = True

        # Anything else the user edited is not writable — say so rather than drop it silently.
        for col, before in orig.items():
            if col in ("_row", "Title", "Sort Title", "Kodi ID", "Path"):
                continue
            if col in mod and mod[col] != before:
                notes.append(f"row {mod['_row']}: {k[0]} id {k[1]} edited {col!r} "
                             f"({before!r} -> {mod[col]!r}) — ignored, not an updatable field")

        if changed:
            updates.append(entry)

    for k, orig in orig_by_id.items():
        if id(orig) not in matched:
            notes.append(f"{k[0]} id {k[1]} ({orig.get('Title', '')!r}) is missing from the "
                         "modified file — ignored, nothing is ever deleted")

    columns = KEY_COLUMNS + [c for _, c in UPDATABLE if c in used]
    updates.sort(key=lambda r: (r["Type"], r["Current Title"].lower()))
    return updates, columns, notes


def main() -> int:
    here = Path(__file__).resolve().parent
    ap = argparse.ArgumentParser(
        description="Diff an export against your edited copy and emit an update file.")
    ap.add_argument("--original", default=str(here / "movies.xlsx"),
                    help="The untouched export (default: movies.xlsx)")
    ap.add_argument("--modified", required=True,
                    help="Your edited copy of that export")
    ap.add_argument("--out", default=str(here / "updates.csv"),
                    help="Update file to write (default: updates.csv)")
    ap.add_argument("--logfile", default=str(here / "update_parser.log"))
    ap.add_argument("-v", "--verbose", action="store_true")
    args = ap.parse_args()

    setup_logging(Path(args.logfile), args.verbose)
    LOG.info("=== Update parser ===")
    LOG.info("Original: %s", args.original)
    LOG.info("Modified: %s", args.modified)

    try:
        orig_rows = read_sheet(Path(args.original))
        mod_rows = read_sheet(Path(args.modified))
    except FileNotFoundError as exc:
        LOG.error("File not found: %s", exc)
        return 4

    if not orig_rows or not mod_rows:
        LOG.error("Both files must have data rows (original: %d, modified: %d).",
                  len(orig_rows), len(mod_rows))
        return 4

    for label, rows in (("original", orig_rows), ("modified", mod_rows)):
        missing = [c for c in REQUIRED_COLUMNS if c not in rows[0]]
        if missing:
            LOG.error("The %s file is missing column(s): %s", label, ", ".join(missing))
            LOG.error("Re-run media_list.py to produce a current export.")
            return 4

    # Stamp real spreadsheet line numbers before anything is filtered out.
    for label, rows in (("original", orig_rows), ("modified", mod_rows)):
        for n, row in enumerate(rows, start=2):
            row["_row"] = n

    orig_rows = drop_unidentified(orig_rows, "original")
    mod_rows = drop_unidentified(mod_rows, "modified")
    orig_by_path, orig_by_id = index_rows(orig_rows, "original")

    usable = []
    for row in mod_rows:
        if not row.get("Type") or not row.get("Kodi ID"):
            LOG.warning("modified row %d: missing Kodi ID or Type — ignored", row["_row"])
            continue
        usable.append(row)

    LOG.info("Read %d original rows and %d modified rows (matching on Path, then Kodi ID).",
             len(orig_by_id), len(usable))

    updates, columns, notes = build_updates(orig_by_path, orig_by_id, usable)

    for note in notes:
        LOG.warning("  %s", note)

    if not updates:
        LOG.info("No Title or Sort Title changes found — no update file written.")
        LOG.info("=== Done ===")
        return 0

    LOG.info("%d row(s) changed; columns: %s", len(updates), ", ".join(columns))
    for u in updates:
        bits = [f"{c} -> {u[c]!r}" for _, c in UPDATABLE if c in u]
        LOG.info("  %-5s id %-5s %-40.40s  %s",
                 u["Type"], u["Kodi ID"], u["Current Title"], "; ".join(bits))

    write_csv(Path(args.out), columns, updates)
    LOG.info("Wrote %s", args.out)
    LOG.info("Review it, then run: title_update.py --in %s   (add --apply to write)", args.out)
    LOG.info("=== Done ===")
    return 0


if __name__ == "__main__":
    sys.exit(main())

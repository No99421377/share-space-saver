"""Share Space Saver - command-line mode (for scheduled tasks).

Examples
  ShareSpaceSaverCLI scan    \\\\fs01\\Scans
  ShareSpaceSaverCLI dupes   \\\\fs01\\Photos --types pictures              (duplicate report, changes nothing)
  ShareSpaceSaverCLI run     \\\\fs01\\Scans --mode lossless                 (dry run: measures only)
  ShareSpaceSaverCLI run     \\\\fs01\\Scans --types all --dedupe content --quarantine E:\\Quarantine --mode lossless --apply
  ShareSpaceSaverCLI restore "E:\\Quarantine\\Share Space Saver 20261216_220000\\manifest.csv"
  ShareSpaceSaverCLI update  [--check]                                     (newer version on GitHub? install it)
  ShareSpaceSaverCLI sharepoint \\\\fs01\\Finance --target "https://contoso.sharepoint.com/sites/Finance/Shared Documents"
                                                                           (OneDrive/SharePoint check, changes nothing)

--types: pdf (default), pictures (JPEG, TIFF, PNG, HEIC, BMP, GIF, WebP, camera RAW), office (Word and
Excel: .docx .docm .doc .rtf .xlsx .xlsm .xls .xlsb .csv and templates), a list such as pdf,office, or all.
Pictures are shrunk only as JPEG, TIFF and PNG; the others, and Word/Excel files, are only checked for duplicates.
--max-px N: also scale down JPEG/TIFF/PNG pictures whose long side is over N pixels (e.g. 3840),
keeping the aspect ratio, format and metadata. Off unless given. Changes the pixels.

Order of a run: duplicates are removed first (only Exact, or Exact + Same content -
look-alikes always need a person in the GUI), then the remaining files are shrunk.

Exit codes: 0 = finished, no errors; 1 = finished, some files had errors;
            2 = bad arguments; 3 = folder not found; 4 = stopped (Ctrl+C).
            sharepoint: 0 = nothing will fail; 6 = some items will fail to upload or sync
                        (after --fix --apply: checked again; 1 = some fixes could not be done).
"""
from __future__ import annotations

import argparse
import hashlib
import json
import multiprocessing
import os
import sys
import threading
import time

import dupes
import engine
import parallel
import pictures
import spcheck
import spfix
import updater
import worker
from engine import human
from version import VERSION

PROG = "ShareSpaceSaverCLI"
DONE_STATUSES = {"Saved", "No change", "Skipped"}  # remembered in the state file; errors are retried


class Log:
    def __init__(self, path: str):
        self.f = open(path, "a", encoding="utf-8")

    def __call__(self, msg: str):
        line = f"[{time.strftime('%Y-%m-%d %H:%M:%S')}] {msg}"
        try:
            print(line, flush=True)
        except UnicodeEncodeError:
            print(line.encode("ascii", "replace").decode(), flush=True)
        self.f.write(line + "\n")
        self.f.flush()


def build_parser() -> argparse.ArgumentParser:
    p = argparse.ArgumentParser(prog=PROG, description="Find duplicate PDFs, pictures and Word/Excel files, and shrink PDFs and pictures without "
                                "changing their content, metadata or Date modified. Nothing is changed unless you "
                                "pass --apply.",
                                formatter_class=argparse.RawDescriptionHelpFormatter, epilog=__doc__.split("\n", 2)[2])
    sub = p.add_subparsers(dest="cmd", required=True, metavar="{scan,dupes,run,restore,project,sharepoint}")

    def common(sp):
        sp.add_argument("folder", help="folder or \\\\server\\share path to process")
        sp.add_argument("--no-recurse", action="store_true", help="don't include subfolders")
        sp.add_argument("--types", type=parse_types, default=("pdf",), metavar="pdf|pictures|office|all",
                        help="which files: pdf (default), pictures, office (Word/Excel), a list like pdf,office, or all")
        sp.add_argument("--min-mb", type=float, default=1.0, help="ignore files smaller than this (default 1)")
        sp.add_argument("--max-px", type=int, default=0, metavar="N",
                        help="pictures: scale down any whose long side is over N pixels, keeping the aspect ratio "
                             "(e.g. 3840 = 4K). Off by default")
        sp.add_argument("--workers", type=int, default=0, metavar="N",
                        help=f"files to work on at a time (default: automatic = {parallel.default_workers()} on this "
                             f"computer; 1 = one at a time)")
        sp.add_argument("--report", help="CSV report path (default: reports folder next to the exe)")
        sp.add_argument("--log", help="log file path (default: alongside the report)")

    s = sub.add_parser("scan", help="analyse files and write a CSV report; changes nothing")
    common(s)

    d = sub.add_parser("dupes", help="find duplicate files and write a CSV report; changes nothing")
    common(d)
    d.add_argument("--no-visual", action="store_true", help="skip the (slower) compare-how-pages-look check")
    d.add_argument("--keep", choices=list(dupes.KEEP_RULES)[:4], default="oldest",
                   help="which copy to suggest keeping (default oldest)")
    d.add_argument("--exclude", action="append", default=[], help="folder to skip (repeatable)")

    u = sub.add_parser("update", help="check GitHub for a newer version and install it next to this exe")
    u.add_argument("--check", action="store_true", help="only report whether a newer version exists (exit 10 if so)")
    p.add_argument("--version", action="version", version=f"%(prog)s {VERSION}")

    pr = sub.add_parser("project", help="copy a share to a new place, smaller, and keep it in step (see README)")
    psub = pr.add_subparsers(dest="pcmd", required=True, metavar="{create,sync,status}")
    pc = psub.add_parser("create", help="set up a project: source and destination folders and options")
    pc.add_argument("source", help="folder to copy from (only ever read)")
    pc.add_argument("dest", help="folder to copy to (the project is saved in it)")
    pc.add_argument("--mode", choices=["lossless", "auto", "visual", "off"], default="lossless",
                    help="how to shrink PDFs and pictures (default lossless; off = copy unchanged)")
    pc.add_argument("--max-px", type=int, default=0, metavar="N", help="also scale pictures down to N px (off)")
    pc.add_argument("--min-mb", type=float, default=1.0, help="smaller files are copied as they are (default 1)")
    pc.add_argument("--keep-duplicates", action="store_true", help="copy duplicates too (default: leave them out)")
    pc.add_argument("--keep", choices=list(dupes.KEEP_RULES)[:4], default="oldest", help="which copy to keep")
    pc.add_argument("--no-acl", action="store_true", help="don't copy permissions and owner")
    pc.add_argument("--no-mirror", action="store_true",
                    help="never remove files from the destination when they are deleted from the source")
    pc.add_argument("--workers", type=int, default=0, metavar="N", help="files at a time (default automatic)")
    pc.add_argument("--min-saving", type=float, default=5.0, help="only keep a shrunk copy if it saves this %%")
    ps = psub.add_parser("sync", help="copy what is new or changed (the first sync copies everything)")
    ps.add_argument("project", help="the project's destination folder (or its project.json)")
    ps.add_argument("--preview", action="store_true", help="only report what a sync would do")
    ps.add_argument("--allow-mass-remove", action="store_true",
                    help="remove files deleted from the source even when it is more than 10%% of the destination")
    ps.add_argument("--max-minutes", type=float, default=0, help="stop handing out files after N minutes")
    ps.add_argument("--workers", type=int, default=0, metavar="N", help="files at a time (default: the project's)")
    ps.add_argument("--log", help="log file path (default: the project's reports folder)")
    pst = psub.add_parser("status", help="show the project's settings and past syncs")
    pst.add_argument("project", help="the project's destination folder (or its project.json)")

    sp = sub.add_parser("sharepoint", help="check names, file types and path lengths for OneDrive/SharePoint; "
                                           "changes nothing")
    sp.add_argument("folder", help="folder or \\\\server\\share path to check")
    sp.add_argument("--target", default="", help="SharePoint/OneDrive library or folder address the files will go "
                                                 f"to, used for path lengths (default: {spcheck.DEFAULT_PREFIX})")
    sp.add_argument("--include-folder-name", action="store_true",
                    help="the checked folder itself becomes a folder in the target (not just its contents)")
    sp.add_argument("--sync-root", default=spcheck.DEFAULT_SYNC_ROOT,
                    help="where a PC syncs the library, for the synced path length check")
    sp.add_argument("--no-sync-check", action="store_true",
                    help=f"don't warn about paths over {spcheck.SYNC_LIMIT} characters once synced")
    sp.add_argument("--allow-hash-percent", action="store_true", help="don't warn about # and %% (tenant allows them)")
    sp.add_argument("--blocked", default="", metavar=".exe,.bat", help="extra file types your organisation blocks")
    sp.add_argument("--fix", choices=["names", "all"],
                    help="names = rename items to the suggested names; all = also move .tmp / ~$ / desktop.ini "
                         "files to quarantine and zip blocked file types. Long paths are never fixed "
                         "automatically. A dry run unless --apply")
    sp.add_argument("--apply", action="store_true", help="with --fix: actually make the changes (undo with restore)")
    sp.add_argument("--quarantine", help="with --fix all: folder for files that are moved out")
    sp.add_argument("--exclude", action="append", default=[], help="folder to leave out (repeatable). This app's "
                                                                  "quarantine and project folders are always left out")
    sp.add_argument("--report", help="CSV report path (default: reports folder next to the exe)")
    sp.add_argument("--log", help="log file path (default: alongside the report)")

    rs = sub.add_parser("restore", help="put quarantined duplicates back (manifest.csv), or undo SharePoint fixes "
                                        "(..._fixes.csv)")
    rs.add_argument("manifest", help="a quarantine run's manifest.csv, or a SharePoint fixes record")
    rs.add_argument("--log", help="log file path")

    r = sub.add_parser("run", help="remove duplicates and/or shrink files (dry run unless --apply)")
    common(r)
    r.add_argument("--mode", choices=["lossless", "visual", "auto"], default="lossless",
                   help="lossless (default), visual (visually lossless), or auto (each file's suggested mode)")
    r.add_argument("--apply", action="store_true", help="actually replace files (default is a dry run)")
    r.add_argument("--backup", help="copy originals here before replacing them (keeps folder structure)")
    r.add_argument("--files", choices=["suggested", "all"], default="suggested",
                   help="suggested = only High/Medium potential (default); all = every readable file")
    r.add_argument("--min-saving", type=float, default=5.0, help="only replace if saving is at least this %% (default 5)")
    r.add_argument("--target-dpi", type=int, default=300, help="visual mode: downsample to this DPI (default 300)")
    r.add_argument("--above-dpi", type=int, default=450, help="visual mode: only images above this DPI (default 450)")
    r.add_argument("--quality", type=int, default=85,
                   help="visual mode: JPEG quality for PDF images and photos (default 85; photos are only re-saved "
                        "if they were saved at least 5 higher)")
    r.add_argument("--no-gray", action="store_true", help="visual mode: don't convert near-grey colour scans to grey")
    r.add_argument("--skip-pdfa", action="store_true", help="leave PDF/A files alone")
    r.add_argument("--max-minutes", type=float, help="don't start new files after this many minutes")
    r.add_argument("--max-files", type=int, help="stop after processing this many files")
    r.add_argument("--state", help="state file used to skip files already handled (default: reports folder)")
    r.add_argument("--no-state", action="store_true", help="don't read or write the state file")
    r.add_argument("--no-shrink", action="store_true", help="only handle duplicates, don't shrink anything")
    r.add_argument("--dedupe", choices=["off", "exact", "content"], default="off",
                   help="remove duplicates first: exact = byte-identical only; content = also identical pages "
                        "with different metadata (default off)")
    r.add_argument("--dedupe-action", choices=["quarantine", "quarantine-shortcut", "delete"], default="quarantine",
                   help="what to do with duplicates (default quarantine)")
    r.add_argument("--quarantine", help="quarantine folder (required unless --dedupe-action delete)")
    r.add_argument("--keep", choices=list(dupes.KEEP_RULES)[:4], default="oldest",
                   help="which copy of each duplicate group to keep (default oldest; signed copies always win)")
    r.add_argument("--exclude", action="append", default=[], help="folder to skip (repeatable)")
    return p


# ------------------------------------------------------------------ state file (JSON lines, last entry wins)

def default_state_path(folder: str) -> str:
    h = hashlib.sha1(os.path.normcase(os.path.abspath(folder)).encode()).hexdigest()[:10]
    return os.path.join(engine.reports_dir(), f"state_{h}.jsonl")


def load_state(path: str) -> dict:
    state = {}
    if os.path.exists(path):
        with open(path, encoding="utf-8") as f:
            for line in f:
                try:
                    e = json.loads(line)
                    state[os.path.normcase(e["path"])] = e
                except Exception:
                    continue
    return state


def already_done(state: dict, path: str, mode: str) -> bool:
    e = state.get(os.path.normcase(path))
    if not e:
        return False
    try:
        st = os.stat(path)
    except OSError:
        return False
    if e.get("size") != st.st_size or e.get("mtime_ns") != st.st_mtime_ns:
        return False  # file changed since we handled it
    # a visual pass also covers lossless; a lossless pass does not cover visual
    return e.get("mode") == mode or e.get("mode") == "visual" or e.get("status") == "Skipped"


def record_state(path_state: str, path: str, mode: str, status: str):
    try:
        st = os.stat(path)
    except OSError:
        return
    with open(path_state, "a", encoding="utf-8") as f:
        f.write(json.dumps({"path": path, "size": st.st_size, "mtime_ns": st.st_mtime_ns, "mode": mode,
                            "status": status, "when": time.strftime("%Y-%m-%d %H:%M:%S")}) + "\n")


# ------------------------------------------------------------------ commands

def workers_of(args) -> int:
    n = getattr(args, "workers", 0) or 0
    return max(1, min(n, parallel.max_workers())) if n > 0 else parallel.default_workers()


TYPE_WORD = {"pdf": "PDFs", "pictures": "pictures", "office": "Word/Excel files"}


def parse_types(s: str) -> tuple:
    parts = [p.strip().lower() for p in s.split(",") if p.strip()]
    if "all" in parts:
        return engine.TYPES
    bad = [p for p in parts if p not in engine.TYPES]
    if bad or not parts:
        raise argparse.ArgumentTypeError(f"unknown type {', '.join(bad) or s!r}: use pdf, pictures, office or all")
    return tuple(t for t in engine.TYPES if t in parts)


def analyse_any(path: str, max_px: int = 0) -> engine.Analysis:
    return engine.analyse(path) if path.lower().endswith(".pdf") else pictures.analyse_image(path, max_px=max_px)


def collect(args, log) -> list[str]:
    log(f"Finding {' and '.join(TYPE_WORD[t] for t in args.types)} in {args.folder} (min {args.min_mb:g} MB"
        f"{', no subfolders' if args.no_recurse else ''})")
    exclude = list(getattr(args, "exclude", []) or []) + [getattr(args, "backup", None), getattr(args, "quarantine", None)]
    links: list = []
    files = list(engine.find_files(args.folder, not args.no_recurse, int(args.min_mb * 1048576), exclude=exclude,
                                   types=args.types, links=links))
    if links:
        log(f"Skipped {len(links)} folder link(s) (junctions / symbolic links), so no folder is scanned twice:")
        for x in links[:20]:
            log(f"  {x}")
        if len(links) > 20:
            log(f"  ... and {len(links) - 20} more")

    def size(p):
        try:
            return os.path.getsize(p)
        except OSError:
            return 0
    files.sort(key=size, reverse=True)  # biggest first, so a time limit still gets the big wins
    log(f"Found {len(files)} file(s), {human(sum(map(size, files)))}")
    return files


def cmd_scan(args, log, report) -> int:
    rows = []
    files = [p for p in collect(args, log) if p.lower().endswith(".pdf") or pictures.can_shrink(p)]
    cancel = multiprocessing.get_context("spawn").Event()
    jobs = [(p, getattr(args, "max_px", 0) or 0) for p in files]
    for i, ((p, _), a) in enumerate(parallel.run(worker._analyse_task, jobs, workers_of(args), cancel), 1):
        if cancel.is_set():
            log("Stopped by Ctrl+C.")
            break
        if isinstance(a, Exception):
            log(f"({i}/{len(files)}) {p}  could not be read: {type(a).__name__}: {a}")
            rows.append({"path": p, "status": "Error", "detail": f"{type(a).__name__}: {a}"[:300]})
            continue
        log(f"({i}/{len(files)}) {p}  {human(a.size)}  {a.type_label} {a.describe}  {a.potential:6} {a.suggestion}"
            f"{'  [' + a.flags + ']' if a.flags else ''}")
        rows.append({"path": a.path, "type": a.type_label, "pages": a.pages, "flags": a.flags,
                     "suggestion": a.suggestion, "status": "Scanned", "original_bytes": a.size,
                     "detail": a.error or a.describe})
    engine.write_report(report, rows)
    log(f"Scan complete: {len(rows)} file(s). Report: {report}")
    return 0


def _groups(files, visual, keep, log, workers=1):
    def prog(label, i, n, path):
        if n and (i == n or i % 50 == 0):
            log(f"  {label}: {i}/{n}")
    cancel = multiprocessing.get_context("spawn").Event()
    try:
        fps = dupes.fingerprint_all(files, visual, cancel, progress=prog, workers=workers)
    except engine.Cancelled:
        raise KeyboardInterrupt from None   # fingerprints so far are kept in the cache
    groups = dupes.find_groups(fps, visual, progress=prog)
    dupes.annotate_permissions(groups)
    for g in groups:
        g.keeper = dupes.choose_keeper(g, keep)
    return groups


def cmd_dupes(args, log, report) -> int:
    files = collect(args, log)
    groups = _groups(files, not args.no_visual, args.keep, log, workers_of(args))
    rows, reclaim = [], 0
    with open(report, "w", newline="", encoding="utf-8-sig") as f:
        import csv
        w = csv.writer(f)
        w.writerow(["group", "group_match", "suggestion", "match", "confidence", "path", "size", "date_modified",
                    "permissions_differ", "signed", "reason"])
        for g in groups:
            rel = g.relations()
            log(f"Group {g.gid}: {len(g.members)} copies, {dupes.TIER_LABEL[g.tier]} {g.confidence}%"
                f"{'  [permissions differ]' if g.acl_differs else ''}")
            for m in sorted(g.members, key=lambda m: m.path != g.keeper):
                tier, conf, reason = rel.get(m.path, ("", 0, ""))
                keep = m.path == g.keeper
                sugg = "keep" if keep else ("remove" if tier in dupes.AUTO_TIERS else "review")
                if not keep and tier in dupes.AUTO_TIERS:
                    reclaim += m.size
                log(f"   {sugg:6} {m.path}  {'' if keep else f'{dupes.TIER_LABEL.get(tier, tier)} {conf}%'}")
                w.writerow([g.gid, dupes.TIER_LABEL[g.tier], sugg, "" if keep else dupes.TIER_LABEL.get(tier, tier),
                            "" if keep else conf, m.path, m.size,
                            time.strftime("%Y-%m-%d %H:%M", time.localtime(m.mtime_ns / 1e9)),
                            "yes" if g.acl_differs else "", "yes" if m.signed else "", "" if keep else reason])
    log(f"Found {len(groups)} duplicate group(s). Exact + same-content copies could free {human(reclaim)}. "
        f"Report: {report}")
    return 0


def cmd_restore(args, log) -> int:
    if not os.path.isfile(args.manifest):
        log(f"ERROR: manifest not found: {args.manifest}")
        return 3
    if spfix.is_manifest(args.manifest):
        restored, skipped, msgs = spfix.undo(args.manifest)
        for m in msgs:
            log(f"  {m}")
        log(f"Undid {restored} change(s); {skipped} not undone.")
        return 1 if skipped else 0
    restored, skipped, msgs = dupes.restore(args.manifest)
    for m in msgs:
        log(f"  {m}")
    log(f"Restored {restored} file(s); {skipped} not restored.")
    return 1 if skipped else 0


def dedupe_phase(args, files, log) -> tuple:
    """Remove duplicates first. Returns (set of removed paths, error count, bytes freed)."""
    tiers = ("exact",) if args.dedupe == "exact" else ("exact", "content")
    log(f"Duplicates: looking for {' + '.join(dupes.TIER_LABEL[t] for t in tiers)} copies "
        f"(keep {args.keep}; action {args.dedupe_action})")
    groups = _groups(files, False, args.keep, log, workers_of(args))
    jobs = []
    for g in groups:
        k = g.member(g.keeper)
        for path, (tier, conf, reason) in g.relations().items():
            if path != g.keeper and tier in tiers:
                m = g.member(path)
                jobs.append(dupes.RemovalJob(path, g.keeper, tier, conf, m.size, m.mtime_ns, k.mtime_ns))
    if not jobs:
        log("Duplicates: none found")
        return set(), 0, 0
    action = {"quarantine-shortcut": "quarantine_link"}.get(args.dedupe_action, args.dedupe_action)
    results, manifest = dupes.remove_duplicates(jobs, action, args.quarantine or "", args.folder, not args.apply)
    errors = freed = 0
    removed = set()
    for r in results:
        log(f"  {r.status:12} {r.path}  {r.detail}")
        if r.status in ("Quarantined", "Deleted", "Would remove"):
            removed.add(os.path.normcase(r.path))
            freed += r.size
        if r.status == "Error":
            errors += 1
    log(f"Duplicates: {len(removed)} {'would be ' if not args.apply else ''}removed, {human(freed)}"
        f"{'; manifest: ' + manifest if manifest else ''}")
    return removed, errors, freed


def _run_task(job):
    """In a worker process: analyse one file, choose the mode, shrink it. Returns (analysis, mode, result, why)."""
    p, mode, cap, base, which, state, key_visual, key_lossless = job
    cancel = parallel.cancel_event()
    a = engine.analyse(p, cancel) if p.lower().endswith(".pdf") else pictures.analyse_image(p, cancel, cap)
    if mode == "auto":
        mode = "visual" if a.suggestion == "Visually lossless" else "lossless"
        if state is not None and already_done(state, p, key_visual if mode == "visual" else key_lossless):
            return a, mode, None, "done"
    if a.skip_reason:
        return a, mode, None, "skip"
    if which == "suggested" and a.potential not in ("High", "Medium"):
        return a, mode, None, "unsuggested"
    opts = engine.Options(**{**base.__dict__, "mode": mode})
    return a, mode, engine.process_file(p, opts, cancel), ""


def cmd_run(args, log, report) -> int:
    if args.backup and not os.path.isdir(args.backup):
        log(f"ERROR: backup folder not found: {args.backup}")
        return 2
    if args.dedupe != "off" and args.dedupe_action != "delete":
        if not args.quarantine:
            log("ERROR: --quarantine <folder> is required with --dedupe (or use --dedupe-action delete)")
            return 2
        os.makedirs(args.quarantine, exist_ok=True)
    base = engine.Options(
        target_dpi=args.target_dpi, downsample_above=max(args.above_dpi / args.target_dpi, 1.0),
        jpeg_quality=args.quality, gray_detect=not args.no_gray, min_saving_pct=args.min_saving,
        dry_run=not args.apply, backup_dir=args.backup or "", scan_root=args.folder, skip_pdfa=args.skip_pdfa,
        pic_max_px=max(getattr(args, "max_px", 0) or 0, 0))
    state_path = None if args.no_state else (args.state or default_state_path(args.folder))
    state = load_state(state_path) if state_path else {}

    log(f"Mode: {args.mode}  {'APPLY (files will be replaced)' if args.apply else 'DRY RUN (no files changed)'}"
        f"  files: {args.files}  min saving: {args.min_saving:g}%"
        f"{'  backup: ' + args.backup if args.backup else ''}")
    if state_path:
        log(f"State file: {state_path} ({len(state)} file(s) remembered)")

    files = collect(args, log)
    started = time.monotonic()
    rows, processed, errors, saved, skipped_state = [], 0, 0, 0, 0
    stopped = ""

    if args.dedupe != "off":
        removed, dup_errors, freed = dedupe_phase(args, files, log)
        errors += dup_errors
        files = [p for p in files if os.path.normcase(p) not in removed]
    if args.no_shrink:
        files = []
    files = [p for p in files if p.lower().endswith(".pdf") or pictures.can_shrink(p)]  # HEIC, RAW...: dupes only

    cap = getattr(args, "max_px", 0) or 0
    skey = (lambda m: f"{m}@{cap}px") if cap else (lambda m: m)   # a new cap means files are looked at again
    workers = workers_of(args)
    if workers > 1 and len(files) > 1:
        log(f"Working on {workers} files at a time")
    cancel = multiprocessing.get_context("spawn").Event()
    track = bool(state_path and args.apply)
    counter = {"handed_out": 0}

    def todo():
        """Hand files to the workers lazily, so the time and file limits stop handing out new ones."""
        nonlocal stopped, skipped_state
        for p in files:
            if args.max_minutes and (time.monotonic() - started) / 60 >= args.max_minutes:
                stopped = f"time limit of {args.max_minutes:g} minutes reached"
                return
            if args.max_files and counter["handed_out"] >= args.max_files:
                stopped = f"file limit of {args.max_files} reached"
                return
            if track and already_done(state, p, skey(args.mode if args.mode != "auto" else "?")):
                skipped_state += 1
                continue
            counter["handed_out"] += 1
            mine = None
            if track:                          # only this file's entry travels to the worker
                k = os.path.normcase(p)
                mine = {k: state[k]} if k in state else {}
            yield (p, args.mode, cap, base, args.files, mine, skey("visual"), skey("lossless"))

    n_files = len(files)
    for i, (job, out) in enumerate(parallel.run(_run_task, todo(), workers, cancel, inline=False), 1):
        p = job[0]
        if isinstance(out, Exception):
            errors += 1
            log(f"({i}/{n_files}) {p}  ERROR: {type(out).__name__}: {out}")
            rows.append({"path": p, "status": "Error", "detail": f"{type(out).__name__}: {out}"[:300]})
            continue
        a, mode, r, why = out
        if why == "done":
            skipped_state += 1
            continue
        row = {"path": p, "type": a.type_label, "pages": a.pages, "flags": a.flags, "suggestion": a.suggestion,
               "original_bytes": a.size}
        if why == "skip":
            row.update(status="Skipped", detail=a.skip_reason)
            log(f"({i}/{n_files}) {p}  skipped: {a.skip_reason}")
            if track and not a.error:
                record_state(state_path, p, skey(mode), "Skipped")
            rows.append(row)
            continue
        if why == "unsuggested":
            continue
        processed += 1
        if r.status == "Error":
            errors += 1
        if r.status in ("Saved", "Dry run"):
            saved += r.saved
        log(f"({i}/{n_files}) {p}  [{mode}]  {human(r.original)} -> {human(r.new or r.original)}  "
            f"{r.status}{f' {r.saved_pct:.0f}%' if r.saved > 0 else ''}  {r.detail}")
        row.update(status=r.status, new_bytes=r.new or "", saved_bytes=r.saved, saved_pct=f"{r.saved_pct:.1f}",
                   detail=r.detail, finished=r.finished)
        rows.append(row)
        if track and r.status in DONE_STATUSES:
            record_state(state_path, p, skey(mode), r.status)
    if cancel.is_set():
        log("Ctrl+C - the files in progress were finished or left untouched; stopping.")
        stopped = "stopped by Ctrl+C"

    engine.write_report(report, rows)
    mins = (time.monotonic() - started) / 60
    verb = "Space saved" if args.apply else "Could be saved (dry run)"
    log(f"Done in {mins:.1f} min: {processed} file(s) processed, {errors} error(s), "
        f"{skipped_state} skipped as already done. {verb}: {human(saved)}")
    if stopped:
        log(f"Stopped early: {stopped}. Run again to continue.")
    log(f"Report: {report}")
    if cancel.is_set():
        return 4
    return 1 if errors else 0


def cmd_project(args, stamp) -> int:
    import project
    if args.pcmd == "create":
        dest = os.path.abspath(args.dest.strip('"'))
        if project.exists(dest):
            print(f"A project already exists in {dest}. Use: {PROG} project sync \"{dest}\"")
            return 2
        pj = project.Project(source=os.path.abspath(args.source.strip('"')), dest=dest, mode=args.mode,
                             max_px=max(args.max_px, 0), min_mb=args.min_mb, dedupe=not args.keep_duplicates,
                             keep=args.keep, acl=not args.no_acl, mirror=not args.no_mirror, workers=args.workers,
                             min_saving=args.min_saving, created=time.strftime("%Y-%m-%d %H:%M"))
        err = pj.check()
        if err:
            print("ERROR:", err)
            return 2
        os.makedirs(dest, exist_ok=True)
        pj.save()
        print(f"Project created: {pj.file}\nRun it with: {PROG} project sync \"{dest}\"  (add --preview to see "
              f"what it would do first)")
        return 0
    try:
        pj = project.Project.load(args.project.strip('"'))
    except (OSError, ValueError) as e:
        print(f"ERROR: no project found at {args.project}: {e}")
        return 2
    if args.pcmd == "status":
        print(json.dumps({k: v for k, v in pj.__dict__.items() if k != "runs"}, indent=2))
        for r in pj.runs[-10:]:
            print(f"{r['when']}: {r['copied'] + r['shrunk']:,} copied ({r['shrunk']:,} shrunk, saved "
                  f"{human(r['saved'])}), {r['left_out']:,} duplicates left out, {r['removed']:,} removed, "
                  f"{r['errors']:,} errors{'  [' + r['stopped'] + ']' if r['stopped'] else ''}")
        return 0
    if args.workers:
        pj.workers = args.workers
    os.makedirs(os.path.join(pj.folder, "reports"), exist_ok=True)
    log = Log(args.log or os.path.join(pj.folder, "reports", f"{'preview' if args.preview else 'sync'}_{stamp}.log"))
    log(f"{PROG} {VERSION} project sync {pj.source} -> {pj.dest}{'  (PREVIEW - nothing is written)' if args.preview else ''}")
    log(f"Shrink: {pj.mode}{f', pictures over {pj.max_px} px scaled' if pj.max_px else ''}; duplicates: "
        f"{'left out' if pj.dedupe else 'copied'}; permissions: {'copied' if pj.acl else 'not copied'}; "
        f"deleted files: {'removed (recoverable)' if pj.mirror else 'kept'}; workers: "
        f"{pj.workers or parallel.default_workers()}")
    last = [0.0]

    def prog(label, i, n, path):
        now = time.monotonic()
        if now - last[0] > 30 or (n and i == n):
            last[0] = now
            log(f"  {label}: {i:,}/{n:,}" if n else f"  {label}")
    cancel = multiprocessing.get_context("spawn").Event()
    try:
        s = project.sync(pj, args.preview, cancel, prog, args.allow_mass_remove, args.max_minutes)
    except KeyboardInterrupt:
        log("Stopped by Ctrl+C. Sync again to carry on.")
        return 4
    except RuntimeError as e:
        log(f"ERROR: {e}")
        return 2
    for line in project.summary_text(s):
        log(line)
    log(f"Report: {s['report']}")
    if s.get("stopped"):
        return 4
    if s.get("held_back") and s.get("to_remove"):
        return 5
    return 1 if s["errors"] else 0


def cmd_sharepoint(args, stamp) -> int:
    folder = os.path.abspath(args.folder.strip('"'))
    report = args.report or os.path.join(engine.reports_dir(), f"share_space_saver_{stamp}_sharepoint_check.csv")
    os.makedirs(os.path.dirname(os.path.abspath(report)), exist_ok=True)
    log = Log(args.log or os.path.splitext(report)[0] + ".log")
    log(f"{PROG} {' '.join(sys.argv[1:])}")
    if not os.path.isdir(folder):
        log(f"ERROR: folder not found or not accessible: {folder}")
        return 3
    opts = spcheck.Options(target=args.target, include_root_name=args.include_folder_name, sync_root=args.sync_root,
                           check_sync=not args.no_sync_check, hash_percent=not args.allow_hash_percent,
                           blocked_ext=[x for x in args.blocked.replace(";", ",").split(",") if x.strip()],
                           exclude=[args.quarantine or ""] + list(args.exclude or []))
    log(f"Checking {folder} for OneDrive / SharePoint (read only)")
    last = [0.0]

    def prog(label, i, n, path):
        if time.monotonic() - last[0] > 10:
            last[0] = time.monotonic()
            log(label)
    try:
        res = spcheck.check(folder, opts, progress=prog)
    except KeyboardInterrupt:
        log("Stopped by Ctrl+C.")
        return 4
    spcheck.write_report(report, res)
    for line in spcheck.summary_lines(res):
        log(line)
    log(f"Report: {report}")
    if not args.fix:
        return 6 if res.count(spcheck.FAIL) else 0
    plan: dict = {}
    for i in res.issues:
        f = spfix.default_fix(i)
        if f and (args.fix == "all" or f.action == spfix.RENAME):
            if i.path not in plan or f.action != spfix.RENAME:
                plan[i.path] = f
    if args.fix == "all" and any(f.action != spfix.RENAME for f in plan.values()) and not args.quarantine:
        log("ERROR: --fix all moves files out: give --quarantine DIR")
        return 2
    fixes = list(plan.values())
    log(f"{'Applying' if args.apply else 'Dry run - would apply'} {len(fixes):,} fix(es)")
    try:
        results, manifest = spfix.apply(fixes, folder, args.quarantine or "", preview=not args.apply,
                                        manifest=os.path.splitext(report)[0] + "_fixes.csv" if args.apply else "")
    except KeyboardInterrupt:
        log("Stopped by Ctrl+C.")
        return 4
    for r in results:
        target = os.path.basename(r.new_path) if r.action == spfix.RENAME else (r.new_path or "")
        log(f"  {r.status:8} {spfix.ACTION_LABEL[r.action]:18} {r.path}" + (f" -> {target}" if target else "")
            + (f"  ({r.detail})" if r.detail else ""))
    errs = sum(1 for r in results if r.status == "Error")
    if not args.apply:
        log("Nothing was changed. Add --apply to make these changes.")
        return 6 if res.count(spcheck.FAIL) else 0
    log(f"Done: {sum(1 for r in results if r.status == 'Done'):,}, errors: {errs:,}")
    if manifest:
        log(f"Record of changes (undo with: {PROG} restore \"{manifest}\")")
    res2 = spcheck.check(folder, opts)
    log(f"Checked again: {res2.count(spcheck.FAIL):,} will fail, {res2.count(spcheck.WARN):,} may cause problems")
    if errs:
        return 1
    return 6 if res2.count(spcheck.FAIL) else 0


def cmd_update(args) -> int:
    """0 = up to date (or updated), 10 = --check found a newer version, 1 = couldn't update."""
    updater.cleanup_old()
    info = updater.check()
    if info is None:
        print(f"{PROG} {VERSION} is the latest version (or GitHub couldn't be reached).")
        return 0
    print(f"Version {info['version']} is available (you have {VERSION}): {info['url']}")
    if info["notes"]:
        print("\n" + info["notes"] + "\n")
    if args.check:
        return 10
    if not updater.frozen():
        print("Running from source: update with git pull.")
        return 1
    if not updater.can_write_here():
        print(f"Can't write to {updater.exe_dir()}; download the new version from the page above.")
        return 1

    def prog(name, i, n, got, size):
        print(f"\rDownloading {name} ({i}/{n}) {got * 100 // size if size else 0}%   ", end="", flush=True)
    try:
        done = updater.apply(info, prog)
    except Exception as e:  # noqa: BLE001
        print(f"\nThe update didn't install: {e}. Nothing was changed.")
        return 1
    print(f"\nUpdated to {info['version']}: {', '.join(done)}")
    return 0


def main(argv=None) -> int:
    parser = build_parser()
    try:
        args = parser.parse_args(argv)
    except SystemExit as e:
        return 0 if e.code == 0 else 2
    stamp = time.strftime("%Y%m%d_%H%M%S")
    if args.cmd == "project":
        return cmd_project(args, stamp)
    if args.cmd == "update":
        return cmd_update(args)
    if args.cmd == "sharepoint":
        return cmd_sharepoint(args, stamp)
    if args.cmd == "restore":
        log = Log(args.log or os.path.join(engine.reports_dir(), f"share_space_saver_{stamp}_restore.log"))
        log(f"{PROG} {' '.join(sys.argv[1:]) if argv is None else ' '.join(argv)}")
        return cmd_restore(args, log)
    args.folder = os.path.abspath(args.folder.strip('"'))
    kind = {"scan": "scan", "dupes": "duplicates"}.get(args.cmd) or ("applied" if args.apply else "dryrun")
    report = args.report or os.path.join(engine.reports_dir(), f"share_space_saver_{stamp}_{kind}.csv")
    os.makedirs(os.path.dirname(os.path.abspath(report)), exist_ok=True)
    log = Log(args.log or os.path.splitext(report)[0] + ".log")
    log(f"{PROG} {' '.join(sys.argv[1:]) if argv is None else ' '.join(argv)}")
    if not os.path.isdir(args.folder):
        log(f"ERROR: folder not found or not accessible: {args.folder}")
        return 3
    try:
        if args.cmd == "scan":
            return cmd_scan(args, log, report)
        if args.cmd == "dupes":
            return cmd_dupes(args, log, report)
        return cmd_run(args, log, report)
    except KeyboardInterrupt:
        log("Stopped by Ctrl+C.")
        return 4


if __name__ == "__main__":
    multiprocessing.freeze_support()   # required for worker processes in the packaged exe
    sys.exit(main())

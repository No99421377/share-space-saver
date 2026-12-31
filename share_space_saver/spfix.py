"""Fixes for the OneDrive / SharePoint check: rename, move to quarantine, zip - and undo.

Every change is written to a manifest CSV the moment it is made, so it can be undone even if the
run is stopped or crashes. Fixes are applied deepest first, so renaming a folder never pulls the
rug from under a fix inside it. Renaming or moving an item changes its folder's Date modified;
that date is put back afterwards. Files keep their own dates (a zip gets the original's date).
"""
from __future__ import annotations

import csv
import os
import shutil
import time
import zipfile
from dataclasses import dataclass

import spcheck
from spcheck import FAIL, _lp

RENAME, QUARANTINE, ZIP = "rename", "quarantine", "zip"
ACTION_LABEL = {RENAME: "Rename", QUARANTINE: "Move to quarantine", ZIP: "Zip"}

NAME_PROBLEMS = {"Character not allowed", "Mac substitute character", "Leading or trailing space",
                 "Ends with a period", "Reserved name", "# or % in name", "Semicolon in folder name"}
LONG_PROBLEMS = {"Path too long": ("length", spcheck.PATH_LIMIT),
                 "Long path once synced": ("sync", spcheck.SYNC_LIMIT),
                 "Long path for Office": ("sync", spcheck.OFFICE_LIMIT)}
QUARANTINE_PROBLEMS = {"Office temporary file", "Doesn't sync"}

MANIFEST_FIELDS = ["when", "action", "old_path", "new_path", "original_moved_to", "detail"]


@dataclass(slots=True)
class Fix:
    path: str             # the item to change, as it is now
    action: str           # rename | quarantine | zip
    new_name: str = ""    # rename: the new name (just the name, not a path)
    is_dir: bool = False


@dataclass(slots=True)
class FixResult:
    path: str
    action: str
    status: str           # Done | Would do | Skipped | Error
    new_path: str = ""
    detail: str = ""


# ------------------------------------------------------------------ choosing a fix

def default_fix(issue) -> Fix | None:
    """The suggested fix for one issue, or None when it needs a person (long paths) or has no fix."""
    if issue.rel == "." :
        return None
    if issue.problem in NAME_PROBLEMS and issue.fix.startswith("Rename to: "):
        return Fix(issue.path, RENAME, issue.fix[len("Rename to: "):], issue.is_dir)
    if issue.problem in QUARANTINE_PROBLEMS and not issue.is_dir:
        return Fix(issue.path, QUARANTINE, is_dir=False)
    if issue.problem == "Blocked file type" and not issue.is_dir:
        return Fix(issue.path, ZIP, is_dir=False)
    return None


def name_variants(name: str, is_dir: bool, top: bool = False) -> list[str]:
    """Different acceptable names for a name that has a problem, the suggested one first."""
    out = [spcheck.safe_name(name, is_dir, top)]
    for repl in ("-", "", " "):
        out.append(spcheck.safe_name(name, is_dir, top, repl))
    base = spcheck.safe_name(name, is_dir, top)
    stem, dot, ext = base.partition(".")
    if stem.lstrip("_").lower() in spcheck.RESERVED:
        out.append(stem.lstrip("_") + "_" + dot + ext)
        out.append(stem.lstrip("_") + " file" + dot + ext)
    seen, res = set(), []
    for n in out:
        if n and n != name and n.lower() not in seen and not check_name(n, is_dir, top)[0]:
            seen.add(n.lower())
            res.append(n)
    return res


def check_name(name: str, is_dir: bool, top: bool = False) -> tuple[list[str], list[str]]:
    """(reasons it would fail, warnings) for a proposed name."""
    if not name.strip():
        return ["The name is empty"], []
    if name in (".", ".."):
        return ["'.' and '..' aren't names"], []
    found = spcheck.name_issues(name, is_dir, top, spcheck.Options())
    fails = [d for sev, _, d in found if sev == FAIL]
    warns = [d for sev, _, d in found if sev != FAIL]
    if len(name) > 255:
        fails.append("Longer than 255 characters")
    return fails, warns


def long_value(issue) -> tuple[int, int]:
    """(current length, limit) for a long-path issue."""
    field, limit = LONG_PROBLEMS[issue.problem]
    return getattr(issue, field), limit


# ------------------------------------------------------------------ applying

def _unique(parent: str, name: str, is_dir: bool, own: str = "") -> str:
    """name, or 'name (2).ext' etc. if something else already has it. own: the item being renamed
    (a change of upper/lower case only is allowed)."""
    cand, n = name, 2
    stem, ext = (name, "") if is_dir else os.path.splitext(name)
    while os.path.lexists(_lp(os.path.join(parent, cand))):
        if own and os.path.normcase(os.path.join(parent, cand)) == os.path.normcase(own):
            break
        cand = f"{stem} ({n}){ext}"
        n += 1
    return cand


def _times(path):
    try:
        st = os.stat(_lp(path))
        return st.st_atime_ns, st.st_mtime_ns
    except OSError:
        return None


def _put_times(path, t):
    if t:
        try:
            os.utime(_lp(path), ns=t)
        except OSError:
            pass


def _quarantine_path(path: str, root: str, qrun: str) -> str:
    try:
        rel = os.path.relpath(path, root)
        if rel.startswith(".."):
            raise ValueError
    except ValueError:
        rel = os.path.basename(path)
    dst = os.path.join(qrun, rel)
    os.makedirs(_lp(os.path.dirname(dst)), exist_ok=True)
    return os.path.join(os.path.dirname(dst), _unique(os.path.dirname(dst), os.path.basename(dst), False))


def apply(fixes: list[Fix], root: str, quarantine: str = "", preview: bool = False, cancel=None,
          progress=None, manifest: str = "") -> tuple[list[FixResult], str]:
    """Apply (or, with preview, only check) fixes. Returns (results, manifest path or '')."""
    order = sorted(fixes, key=lambda f: (f.path.rstrip("\\/").count(os.sep), f.path), reverse=True)
    stamp = time.strftime("%Y%m%d_%H%M%S")
    qrun = os.path.join(quarantine, f"SharePoint fixes {stamp}") if quarantine else ""
    results: list[FixResult] = []
    mf = writer = None
    if not preview and order:
        manifest = manifest or os.path.join(spcheck.engine.reports_dir(),
                                            f"share_space_saver_{stamp}_sharepoint_fixes.csv")
        mf = open(manifest, "w", newline="", encoding="utf-8-sig")
        writer = csv.DictWriter(mf, fieldnames=MANIFEST_FIELDS)
        writer.writeheader()
        mf.flush()
    label = "Checking the fixes" if preview else "Applying fixes"
    try:
        for n, f in enumerate(order, 1):
            if cancel is not None and cancel.is_set():
                break
            if progress:
                progress(label, n - 1, len(order), f.path)
            r = FixResult(f.path, f.action, "Would do" if preview else "Done")
            results.append(r)
            if not os.path.lexists(_lp(f.path)):
                r.status, r.detail = "Skipped", "It isn't there any more"
                continue
            parent = os.path.dirname(f.path.rstrip("\\/"))
            ptimes = _times(parent)
            try:
                if f.action == RENAME:
                    fails, _ = check_name(f.new_name, f.is_dir)
                    if fails or "\\" in f.new_name or "/" in f.new_name:
                        r.status, r.detail = "Error", "New name not allowed: " + "; ".join(fails or ["has a slash"])
                        continue
                    name = _unique(parent, f.new_name, f.is_dir, own=f.path)
                    r.new_path = os.path.join(parent, name)
                    if name != f.new_name:
                        r.detail = f"'{f.new_name}' was taken, so used '{name}'"
                    if not preview:
                        os.rename(_lp(f.path), _lp(r.new_path))
                elif f.action in (QUARANTINE, ZIP):
                    if not qrun:
                        r.status, r.detail = "Error", "No quarantine folder"
                        continue
                    if f.action == ZIP:
                        zname = _unique(parent, os.path.basename(f.path) + ".zip", False)
                        r.new_path = os.path.join(parent, zname)
                    if preview:
                        r.detail = r.detail or ("Original goes to " + qrun if f.action == ZIP else "To " + qrun)
                        continue
                    moved = ""
                    if f.action == ZIP:
                        st = os.stat(_lp(f.path))
                        with zipfile.ZipFile(_lp(r.new_path), "w", zipfile.ZIP_DEFLATED, allowZip64=True) as z:
                            z.write(_lp(f.path), arcname=os.path.basename(f.path))
                        os.utime(_lp(r.new_path), ns=(st.st_atime_ns, st.st_mtime_ns))
                    dst = _quarantine_path(f.path, root, qrun)
                    shutil.move(_lp(f.path), _lp(dst))
                    if f.action == ZIP:
                        moved = dst
                    else:
                        r.new_path = dst
                    r.detail = r.detail or ("Original moved to " + dst if f.action == ZIP else "")
                    if writer:
                        writer.writerow({"when": time.strftime("%Y-%m-%d %H:%M:%S"), "action": f.action,
                                         "old_path": f.path, "new_path": r.new_path, "original_moved_to": moved,
                                         "detail": r.detail})
                        mf.flush()
                    _put_times(parent, ptimes)
                    continue
                else:
                    r.status, r.detail = "Error", f"Unknown fix {f.action!r}"
                    continue
                if writer:
                    writer.writerow({"when": time.strftime("%Y-%m-%d %H:%M:%S"), "action": f.action,
                                     "old_path": f.path, "new_path": r.new_path, "original_moved_to": "",
                                     "detail": r.detail})
                    mf.flush()
                if not preview:
                    _put_times(parent, ptimes)
            except OSError as e:
                r.status, r.detail = "Error", f"{type(e).__name__}: {e.strerror or e}"
                if f.action == ZIP and r.new_path and not preview and os.path.exists(_lp(f.path)):
                    try:          # the original is still in place: don't leave a half-made zip behind
                        os.remove(_lp(r.new_path))
                    except OSError:
                        pass
    finally:
        if mf:
            mf.close()
            if not any(r.status == "Done" for r in results):
                try:
                    os.remove(manifest)
                except OSError:
                    pass
                manifest = ""
    if progress:
        progress(label, len(order), len(order), "")
    return results, (manifest if not preview else "")


# ------------------------------------------------------------------ undo

def is_manifest(path: str) -> bool:
    try:
        with open(path, encoding="utf-8-sig") as f:
            head = f.readline()
        return "original_moved_to" in head and "old_path" in head
    except OSError:
        return False


def undo(manifest: str, progress=None) -> tuple[int, int, list[str]]:
    """Undo a fixes run, newest change first. Returns (undone, skipped, messages)."""
    with open(manifest, encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    done, skipped, msgs = 0, 0, []
    for n, row in enumerate(reversed(rows), 1):
        act, old, new, moved = row.get("action"), row.get("old_path", ""), row.get("new_path", ""), \
            row.get("original_moved_to", "")
        if progress:
            progress("Undoing fixes", n, len(rows), old)
        parent = os.path.dirname(old.rstrip("\\/"))
        pt = _times(parent)
        try:
            src = moved if act == ZIP else new
            if os.path.lexists(_lp(old)) and os.path.normcase(old) != os.path.normcase(src):
                skipped += 1
                msgs.append(f"{old}: something with that name is there again - left as it is")
                continue
            if not os.path.lexists(_lp(src)):
                skipped += 1
                msgs.append(f"{old}: {src} isn't there any more")
                continue
            if act == RENAME:
                os.rename(_lp(src), _lp(old))
            else:
                os.makedirs(_lp(parent), exist_ok=True)
                shutil.move(_lp(src), _lp(old))
                if act == ZIP and new and os.path.exists(_lp(new)):
                    os.remove(_lp(new))
            _put_times(parent, pt)
            done += 1
        except OSError as e:
            skipped += 1
            msgs.append(f"{old}: {type(e).__name__}: {e.strerror or e}")
    return done, skipped, msgs

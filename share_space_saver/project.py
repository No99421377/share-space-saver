"""Share Space Saver - projects: copy a share to a new place, smaller, and keep it in step.

A project copies every file from a source folder to a destination folder:
  * duplicates (exact copies and same-content copies) are left out of the destination and listed,
  * PDFs and pictures are shrunk on the way (in the destination copy; the source is only read),
  * everything else is copied unchanged,
  * dates, attributes and (optionally) permissions and owner are copied, like robocopy /COPYALL.

Running it again (a sync) only handles what changed in the source since the last run: new and
changed files are copied (and shrunk) again, and files deleted from the source are moved out of
the destination into a recoverable "Removed by re-sync <date>" folder (mirror), unless turned off.

Everything the project needs lives in the destination, in a hidden "Share Space Saver project"
folder: settings (project.json), what has been done to each file (files.jsonl), the fingerprint
cache, reports and the removed-by-re-sync folders. So a project can be continued from any PC,
and a run that is stopped, crashes or loses power carries on where it left off.
"""
from __future__ import annotations

import csv
import ctypes
import json
import os
import shutil
import stat
import time
from ctypes import wintypes
from dataclasses import asdict, dataclass, field
from typing import Optional

import dupes
import engine
import parallel
import pictures

PROJECT_DIR = "Share Space Saver project"
REMOVED_PREFIX = "Removed by re-sync "
IN_DEST = ("copied", "shrunk")
MASS_REMOVE_MIN, MASS_REMOVE_FRACTION = 100, 0.10
MODES = {"lossless": "Lossless (recommended)", "auto": "Automatic (per file)", "visual": "Visually lossless"}


# =========================================================================== Windows file helpers

def lp(path: str) -> str:
    """Extended-length form of a path, so paths over 260 characters work (copied profiles have them)."""
    if os.name != "nt":
        return path
    p = os.path.abspath(path)
    if p.startswith("\\\\?\\"):
        return p
    if p.startswith("\\\\"):
        return "\\\\?\\UNC\\" + p[2:]
    return "\\\\?\\" + p


if os.name == "nt":
    _k32 = ctypes.WinDLL("kernel32", use_last_error=True)
    _adv = ctypes.WinDLL("advapi32", use_last_error=True)
    _k32.CopyFileExW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, ctypes.c_void_p, ctypes.c_void_p,
                                 ctypes.c_void_p, wintypes.DWORD]
    _k32.CopyFileExW.restype = wintypes.BOOL
    _k32.MoveFileExW.argtypes = [wintypes.LPCWSTR, wintypes.LPCWSTR, wintypes.DWORD]
    _k32.MoveFileExW.restype = wintypes.BOOL
    _k32.CreateFileW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, wintypes.DWORD, ctypes.c_void_p,
                                 wintypes.DWORD, wintypes.DWORD, wintypes.HANDLE]
    _k32.CreateFileW.restype = wintypes.HANDLE
    _k32.SetFileTime.argtypes = [wintypes.HANDLE, ctypes.c_void_p, ctypes.c_void_p, ctypes.c_void_p]
    _k32.CloseHandle.argtypes = [wintypes.HANDLE]
    _adv.GetFileSecurityW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, ctypes.c_void_p, wintypes.DWORD,
                                      ctypes.POINTER(wintypes.DWORD)]
    _adv.GetFileSecurityW.restype = wintypes.BOOL
    _adv.SetFileSecurityW.argtypes = [wintypes.LPCWSTR, wintypes.DWORD, ctypes.c_void_p]
    _adv.SetFileSecurityW.restype = wintypes.BOOL

OWNER, GROUP, DACL, SACL = 1, 2, 4, 8
_privs_done = False
_have_sacl = False


class _LUID(ctypes.Structure):
    _fields_ = [("LowPart", wintypes.DWORD), ("HighPart", wintypes.LONG)]


class _TP(ctypes.Structure):
    _fields_ = [("PrivilegeCount", wintypes.DWORD), ("Luid", _LUID), ("Attributes", wintypes.DWORD)]


def enable_privileges():
    """Turn on the backup/restore/security privileges the account has (an administrator or Backup
    Operator has them), so owners and auditing can be copied. Without them only permissions are."""
    global _privs_done, _have_sacl
    if _privs_done or os.name != "nt":
        return
    _privs_done = True
    tok = wintypes.HANDLE()
    if not _adv.OpenProcessToken(_k32.GetCurrentProcess(), 0x20 | 0x8, ctypes.byref(tok)):
        return
    try:
        for name in ("SeBackupPrivilege", "SeRestorePrivilege", "SeTakeOwnershipPrivilege", "SeSecurityPrivilege"):
            luid = _LUID()
            if not _adv.LookupPrivilegeValueW(None, name, ctypes.byref(luid)):
                continue
            tp = _TP(1, luid, 2)
            ok = _adv.AdjustTokenPrivileges(tok, False, ctypes.byref(tp), 0, None, None)
            if ok and ctypes.get_last_error() == 0 and name == "SeSecurityPrivilege":
                _have_sacl = True
    finally:
        _k32.CloseHandle(tok)


def copy_security(src: str, dst: str) -> str:
    """Copy owner, group, permissions (and auditing when allowed). Returns a note if not everything was."""
    if os.name != "nt":
        return ""
    want = OWNER | GROUP | DACL | (SACL if _have_sacl else 0)
    for info, note in ((want, ""), (OWNER | GROUP | DACL, ""), (DACL, "owner not copied (needs admin / Backup Operator)")):
        need = wintypes.DWORD(0)
        _adv.GetFileSecurityW(lp(src), info, None, 0, ctypes.byref(need))
        if not need.value:
            continue
        buf = ctypes.create_string_buffer(need.value)
        if not _adv.GetFileSecurityW(lp(src), info, buf, need, ctypes.byref(need)):
            continue
        if _adv.SetFileSecurityW(lp(dst), info, buf):
            return note
    return f"permissions not copied (error {ctypes.get_last_error()})"


def _filetime(ns: int):
    v = ctypes.c_ulonglong(ns // 100 + 116444736000000000)
    return v


def set_times(path: str, st) -> bool:
    """Creation, last access and last write time from a source stat (works for folders too)."""
    if os.name != "nt":
        os.utime(path, ns=(st.st_atime_ns, st.st_mtime_ns))
        return True
    h = _k32.CreateFileW(lp(path), 0x100, 7, None, 3, 0x02000000, None)   # FILE_WRITE_ATTRIBUTES, backup semantics
    if not h or h == wintypes.HANDLE(-1).value:
        return False
    try:
        c = _filetime(getattr(st, "st_birthtime_ns", st.st_ctime_ns))
        a, m = _filetime(st.st_atime_ns), _filetime(st.st_mtime_ns)
        return bool(_k32.SetFileTime(h, ctypes.byref(c), ctypes.byref(a), ctypes.byref(m)))
    finally:
        _k32.CloseHandle(h)


def _clear_readonly(path: str) -> bool:
    try:
        a = os.stat(lp(path)).st_file_attributes
    except (OSError, AttributeError):
        return False
    if a & stat.FILE_ATTRIBUTE_READONLY:
        os.chmod(lp(path), stat.S_IWRITE)
        return True
    return False


def copy_file(src: str, dst: str, acl: bool) -> tuple:
    """Copy one file with its attributes, dates and (optionally) security. Returns (size, note).
    Written to a temporary name first, so a half-copied file never has the real name."""
    tmp = dst + ".sss-partial"
    if os.path.exists(lp(tmp)):
        _clear_readonly(tmp)
        os.remove(lp(tmp))
    st = os.stat(lp(src))
    if os.name == "nt":
        if not _k32.CopyFileExW(lp(src), lp(tmp), None, None, None, 0):
            raise OSError(ctypes.get_last_error(), ctypes.FormatError(ctypes.get_last_error()).strip(), src)
    else:
        shutil.copy2(src, tmp)
    note = copy_security(src, tmp) if acl else ""
    set_times(tmp, st)
    if os.path.exists(lp(dst)):
        _clear_readonly(dst)
    if os.name == "nt":
        if not _k32.MoveFileExW(lp(tmp), lp(dst), 1):        # MOVEFILE_REPLACE_EXISTING
            raise OSError(ctypes.get_last_error(), ctypes.FormatError(ctypes.get_last_error()).strip(), dst)
    else:
        os.replace(tmp, dst)
    st2 = os.stat(lp(src))
    if st2.st_size != st.st_size or st2.st_mtime_ns != st.st_mtime_ns:
        raise OSError("the source file changed while it was being copied; it will be copied on the next sync")
    size = os.stat(lp(dst)).st_size
    if size != st.st_size:
        raise OSError(f"copy is {size} bytes, source is {st.st_size}")
    return size, note


# =========================================================================== the project

@dataclass
class Project:
    source: str
    dest: str
    mode: str = "lossless"          # lossless | auto | visual | off
    max_px: int = 0
    min_mb: float = 1.0             # smaller files are copied as they are (not shrunk or compared)
    dedupe: bool = True             # leave out exact and same-content copies
    keep: str = "oldest"
    acl: bool = True
    mirror: bool = True
    workers: int = 0
    min_saving: float = 5.0
    created: str = ""
    runs: list = field(default_factory=list)     # summaries of past syncs

    # ---- where things live
    @property
    def folder(self) -> str:
        return os.path.join(self.dest, PROJECT_DIR)

    @property
    def file(self) -> str:
        return os.path.join(self.folder, "project.json")

    def save(self):
        os.makedirs(self.folder, exist_ok=True)
        try:
            if os.name == "nt":
                ctypes.windll.kernel32.SetFileAttributesW(self.folder, 0x2)   # hidden
        except Exception:
            pass
        tmp = self.file + ".tmp"
        with open(tmp, "w", encoding="utf-8") as f:
            json.dump(asdict(self), f, indent=2)
        os.replace(tmp, self.file)

    @staticmethod
    def load(path: str) -> "Project":
        """path: a project.json, its folder, or the destination folder."""
        p = path
        if os.path.isdir(p):
            p = os.path.join(p, "project.json") if os.path.basename(p.rstrip("\\/")) == PROJECT_DIR \
                else os.path.join(p, PROJECT_DIR, "project.json")
        with open(p, encoding="utf-8") as f:
            d = json.load(f)
        known = Project.__dataclass_fields__
        return Project(**{k: v for k, v in d.items() if k in known})

    def check(self) -> str:
        """A reason the project can't run, or ''."""
        s, d = os.path.normcase(os.path.abspath(self.source)), os.path.normcase(os.path.abspath(self.dest))
        if s == d:
            return "The source and destination are the same folder."
        if d.startswith(s + os.sep):
            return "The destination is inside the source folder. Choose a destination outside it."
        if s.startswith(d + os.sep):
            return "The source is inside the destination folder."
        if not os.path.isdir(self.source):
            return f"The source folder can't be reached: {self.source}"
        return ""


def exists(dest: str) -> bool:
    return os.path.isfile(os.path.join(dest, PROJECT_DIR, "project.json"))


class State:
    """What has been done to each source file: an append-only JSON-lines file, the last line wins."""

    def __init__(self, path: str):
        self.path = path
        self.d: dict = {}
        self._f = None
        self._lines = 0
        if os.path.exists(path):
            with open(path, encoding="utf-8") as f:
                for line in f:
                    self._lines += 1
                    try:
                        e = json.loads(line)
                    except ValueError:
                        continue
                    k = os.path.normcase(e["rel"])
                    if e.get("status") == "forget":
                        self.d.pop(k, None)
                    else:
                        self.d[k] = e

    def get(self, rel):
        return self.d.get(os.path.normcase(rel))

    def put(self, e: dict):
        self.d[os.path.normcase(e["rel"])] = e
        self._write(e)

    def forget(self, rel):
        self.d.pop(os.path.normcase(rel), None)
        self._write({"rel": rel, "status": "forget"})

    def _write(self, e):
        if self._f is None:
            os.makedirs(os.path.dirname(self.path), exist_ok=True)
            self._f = open(self.path, "a", encoding="utf-8")
        self._f.write(json.dumps(e) + "\n")
        self._lines += 1
        if self._lines % 200 == 0:
            self._f.flush()

    def close(self):
        if self._f is not None:
            self._f.close()
            self._f = None
        if self._lines > len(self.d) * 1.5 + 1000:          # compact
            tmp = self.path + ".tmp"
            with open(tmp, "w", encoding="utf-8") as f:
                for e in self.d.values():
                    f.write(json.dumps(e) + "\n")
            os.replace(tmp, self.path)
            self._lines = len(self.d)


# =========================================================================== listing the source

def walk(root: str, skip_dirs=(), cancel=None, prog=None):
    """Every file and folder under root (folder links are not followed).
    Returns files {rel: (size, mtime_ns)}, dirs [rel], unreadable [rel dirs], links [rel]."""
    prog = prog or (lambda *a: None)
    skip = {os.path.normcase(os.path.abspath(x)) for x in skip_dirs if x}
    files, dirs, bad, links = {}, [], [], []
    stack = [""]
    while stack:
        if cancel is not None and cancel.is_set():
            raise engine.Cancelled()
        rel = stack.pop()
        full = os.path.join(root, rel) if rel else root
        try:
            with os.scandir(lp(full)) as it:
                for e in it:
                    r = os.path.join(rel, e.name) if rel else e.name
                    try:
                        if e.is_dir(follow_symlinks=False):
                            if engine.is_folder_link(e):
                                links.append(r)
                                continue
                            if os.path.normcase(os.path.join(os.path.abspath(root), r)) in skip \
                                    or e.name == PROJECT_DIR:
                                continue
                            dirs.append(r)
                            stack.append(r)
                        elif e.is_file(follow_symlinks=False):
                            if e.name.endswith(".sss-partial"):
                                continue
                            st = e.stat(follow_symlinks=False)
                            files[r] = (st.st_size, st.st_mtime_ns)
                            if len(files) % 1000 == 0:
                                prog(f"Listing source files ({len(files):,} so far)", 0, 0, r)
                    except OSError:
                        continue
        except OSError:
            bad.append(rel)
    return files, dirs, bad, links


def _under(rel: str, prefixes) -> bool:
    r = os.path.normcase(rel)
    return any(p == "" or r == p or r.startswith(p + os.sep) for p in prefixes)


def shrinkable(rel: str) -> bool:
    return rel.lower().endswith(".pdf") or pictures.can_shrink(rel)


def comparable(rel: str) -> bool:
    return engine.wanted(os.path.basename(rel), engine.TYPES)


# =========================================================================== work done in worker processes

def _copy_task(job):
    """Copy one file to the destination, then shrink the destination copy. Never writes to the source."""
    src, dst, shrink, opts, acl = job
    enable_privileges()
    os.makedirs(lp(os.path.dirname(dst)), exist_ok=True)
    size, note = copy_file(src, dst, acl)
    out = {"status": "copied", "dsize": size, "detail": note}
    if not shrink:
        return out
    cancel = parallel.cancel_event()
    target = lp(dst) if len(dst) >= 240 else dst
    ro = _clear_readonly(dst)
    try:
        o = engine.Options(**opts)
        if o.mode == "auto":
            a = engine.analyse(target, cancel) if dst.lower().endswith(".pdf") else \
                pictures.analyse_image(target, cancel, o.pic_max_px)
            o.mode = "visual" if a.suggestion == "Visually lossless" else "lossless"
        r = engine.process_file(target, o, cancel)
    finally:
        if ro:
            try:
                os.chmod(lp(dst), stat.S_IREAD)
            except OSError:
                pass
    if r.status == "Cancelled":
        raise engine.Cancelled()
    if r.status == "Saved":
        out.update(status="shrunk", dsize=r.new, detail="; ".join(x for x in (f"{o.mode}: {r.detail}", note) if x))
    else:
        out["detail"] = "; ".join(x for x in (f"copied unchanged - {r.status.lower()}: {r.detail}"
                                              if r.detail else f"copied unchanged - {r.status.lower()}", note) if x)
    return out


def _dir_task(job):
    src, dst, acl = job
    enable_privileges()
    os.makedirs(lp(dst), exist_ok=True)
    note = copy_security(src, dst) if acl else ""
    set_times(dst, os.stat(lp(src)))
    return note


# =========================================================================== a sync

@dataclass
class Plan:
    copy: list = field(default_factory=list)          # rel (new or changed, or needed again)
    leave: dict = field(default_factory=dict)         # rel -> keeper rel
    remove: list = field(default_factory=list)        # rel: gone from the source, has a destination copy
    forget: list = field(default_factory=list)        # rel: gone from the source, nothing in the destination
    unchanged: int = 0
    held_back: str = ""                               # why removals were not done
    files: dict = field(default_factory=dict)
    dirs: list = field(default_factory=list)
    unreadable: list = field(default_factory=list)
    links: list = field(default_factory=list)


def make_plan(pj: Project, state: State, cancel=None, prog=None, allow_mass_remove=False) -> Plan:
    prog = prog or (lambda *a: None)
    prog("Listing source files", 0, 0, "")
    files, dirs, bad, links = walk(pj.source, (pj.dest,), cancel, prog)
    plan = Plan(files=files, dirs=dirs, unreadable=bad, links=links)
    min_b = int(pj.min_mb * 1048576)

    def in_dest(rel):
        e = state.get(rel)
        size, mt = files[rel]
        return bool(e and e.get("status") in IN_DEST and e["size"] == size and e["mtime"] == mt)

    # duplicates: exact and same-content copies are left out (only content checks: no rendering)
    if pj.dedupe:
        cand = [os.path.join(pj.source, r) for r, (sz, _) in files.items() if sz >= min_b and comparable(r)]
        cache = dupes.FingerprintCache(os.path.join(pj.folder, "fingerprints.jsonl"))
        fps = dupes.fingerprint_all(cand, False, cancel, prog, cache=cache, workers=pj.workers or parallel.default_workers())
        groups = dupes.find_groups(fps, False, cancel, prog)
        root = os.path.abspath(pj.source)
        for g in groups:
            rels = {m.path: os.path.relpath(m.path, root) for m in g.members}
            kept = [m for m in g.members if in_dest(rels[m.path])]
            keeper = dupes.choose_keeper(g, pj.keep)
            if kept and keeper not in {m.path for m in kept}:
                keeper = min(kept, key=lambda m: (m.mtime_ns, len(m.path))).path   # never swap a copied keeper
            for path, (tier, _conf, _why) in g.relations(keeper).items():
                if path != keeper and tier in dupes.AUTO_TIERS and not in_dest(rels[path]):
                    plan.leave[rels[path]] = rels[keeper]

    for rel, (size, mt) in files.items():
        e = state.get(rel)
        unchanged = bool(e and e["size"] == size and e["mtime"] == mt)
        if rel in plan.leave:
            if unchanged and e.get("status") == "left_out" and e.get("keeper") == plan.leave[rel]:
                plan.unchanged += 1
            continue
        if unchanged and e.get("status") in IN_DEST:
            plan.unchanged += 1
        else:
            plan.copy.append(rel)

    # gone from the source
    bad_n = [os.path.normcase(b) for b in bad]
    present = {os.path.normcase(r) for r in files}
    for k, e in list(state.d.items()):
        if k in present or _under(e["rel"], bad_n):
            continue
        (plan.remove if e.get("status") in IN_DEST else plan.forget).append(e["rel"])
    if plan.remove:
        if not pj.mirror:
            plan.held_back = "removing is turned off for this project"
        elif not files:
            plan.held_back = "the source folder looks empty - is the old server or share offline?"
        elif "" in bad_n:
            plan.held_back = "the source folder could not be read"
        elif not allow_mass_remove and len(plan.remove) >= MASS_REMOVE_MIN and \
                len(plan.remove) > MASS_REMOVE_FRACTION * max(len(state.d), 1):
            plan.held_back = (f"{len(plan.remove):,} files would be removed (more than "
                              f"{MASS_REMOVE_FRACTION:.0%} of the destination) - confirm to remove them")
    # sort copies biggest first (the big wins early, and a stop leaves the most done)
    plan.copy.sort(key=lambda r: -files[r][0])
    return plan


def sync(pj: Project, preview=False, cancel=None, progress=None, allow_mass_remove=False, max_minutes=0):
    """One pass. Returns a summary dict. progress(label, i, n, path)."""
    prog = progress or (lambda *a: None)
    err = pj.check()
    if err:
        raise RuntimeError(err)
    started = time.monotonic()
    stamp = time.strftime("%Y-%m-%d_%H%M%S")
    os.makedirs(pj.folder, exist_ok=True)
    state = State(os.path.join(pj.folder, "files.jsonl"))
    rows = []
    s = dict(when=time.strftime("%Y-%m-%d %H:%M"), preview=preview, copied=0, shrunk=0, left_out=0, removed=0,
             errors=0, unchanged=0, saved=0, left_bytes=0, removed_bytes=0, held_back="", links=0,
             unreadable=0, stopped="", report="")
    try:
        plan = make_plan(pj, state, cancel, prog, allow_mass_remove)
        files = plan.files
        s.update(unchanged=plan.unchanged, links=len(plan.links), unreadable=len(plan.unreadable),
                 held_back=plan.held_back, to_copy=len(plan.copy), to_leave=len(plan.leave),
                 to_remove=len(plan.remove))
        workers = pj.workers or parallel.default_workers()
        min_b = int(pj.min_mb * 1048576)
        opts = dict(asdict(engine.Options(mode=pj.mode if pj.mode != "off" else "lossless", dry_run=False,
                                          min_saving_pct=pj.min_saving, pic_max_px=pj.max_px,
                                          scan_root=pj.dest)))
        touched_dirs = set()

        def src(rel):
            return os.path.join(pj.source, rel)

        def dst(rel):
            return os.path.join(pj.dest, rel)

        def row(rel, action, detail="", dsize=""):
            size = files.get(rel, (0, 0))[0]
            rows.append({"file": rel, "action": action, "source_bytes": size, "dest_bytes": dsize,
                         "saved_bytes": (size - dsize) if isinstance(dsize, int) and dsize < size else "",
                         "detail": detail})

        if preview:
            for rel in plan.copy:
                row(rel, "would copy" + (" and shrink" if pj.mode != "off" and shrinkable(rel)
                                         and files[rel][0] >= min_b else ""))
            for rel, k in plan.leave.items():
                row(rel, "would leave out (duplicate)", f"same as {k}")
                s["left_bytes"] += files[rel][0]
            for rel in plan.remove:
                row(rel, "would remove from destination" if not plan.held_back else "gone from source (kept)",
                    plan.held_back)
            s["left_out"] = len(plan.leave)
            return s

        # ---- 1. copy (and shrink) new and changed files
        def time_up():
            return max_minutes and (time.monotonic() - started) / 60 >= max_minutes

        def jobs_for(rels):
            for rel in rels:
                if time_up():
                    s["stopped"] = f"time limit of {max_minutes:g} minutes reached"
                    return
                yield (src(rel), dst(rel), pj.mode != "off" and shrinkable(rel) and files[rel][0] >= min_b,
                       opts, pj.acl)

        ok_now: set = set()

        def run_copies(rels, label):
            n = len(rels)
            done = [0]
            prog(label, 0, n, rels[0] if rels else "")
            for job, out in parallel.run(_copy_task, jobs_for(rels), workers, cancel, inline=False,
                                         started=lambda j: prog(label, done[0], n, os.path.relpath(j[0], pj.source))):
                rel = os.path.relpath(job[0], pj.source)
                done[0] += 1
                prog(label, done[0], n, rel)
                size, mt = files[rel]
                touched_dirs.add(os.path.dirname(rel))
                if isinstance(out, engine.Cancelled) or (cancel is not None and cancel.is_set()):
                    continue
                if isinstance(out, Exception):
                    s["errors"] += 1
                    msg = f"{type(out).__name__}: {out}"[:300]
                    state.put({"rel": rel, "size": size, "mtime": mt, "status": "error", "detail": msg,
                               "t": time.time()})
                    row(rel, "error", msg)
                    continue
                state.put({"rel": rel, "size": size, "mtime": mt, "status": out["status"], "dsize": out["dsize"],
                           "detail": out["detail"], "t": time.time()})
                ok_now.add(os.path.normcase(rel))
                s[out["status"]] += 1
                if out["status"] == "shrunk":
                    s["saved"] += size - out["dsize"]
                row(rel, out["status"], out["detail"], out["dsize"])

        run_copies(plan.copy, "Copying and shrinking")
        if cancel is not None and cancel.is_set():
            raise engine.Cancelled()

        # ---- 2. duplicates: leave out only when the kept copy is safely in the destination
        removed_dir = os.path.join(pj.folder, REMOVED_PREFIX + stamp)
        need = []
        for rel, k in plan.leave.items():
            ke = state.get(k)
            if not (ke and ke.get("status") in IN_DEST and ke["size"] == files[k][0] and ke["mtime"] == files[k][1]):
                need.append(rel)          # the kept copy failed: copy this one instead, never lose the content
                continue
            e = state.get(rel)
            size, mt = files[rel]
            if e and e.get("keeper") == k and e.get("status") == "left_out" and e["size"] == size and e["mtime"] == mt:
                continue
            if e and e.get("status") in IN_DEST and os.path.exists(lp(dst(rel))):
                _move_out(dst(rel), rel, removed_dir)            # an older copy of a file that is now a duplicate
                touched_dirs.add(os.path.dirname(rel))
            state.put({"rel": rel, "size": size, "mtime": mt, "status": "left_out", "keeper": k, "t": time.time()})
            s["left_out"] += 1
            s["left_bytes"] += size
            row(rel, "left out (duplicate)", f"same as {k}")
        if need and not s["stopped"]:
            run_copies(need, "Copying files whose kept copy failed")

        # ---- 3. files deleted from the source
        if plan.remove and not plan.held_back and not s["stopped"]:
            n = len(plan.remove)
            for i, rel in enumerate(plan.remove, 1):
                if cancel is not None and cancel.is_set():
                    raise engine.Cancelled()
                prog("Removing files deleted from the source", i, n, rel)
                e = state.get(rel)
                try:
                    if os.path.exists(lp(dst(rel))):
                        _move_out(dst(rel), rel, removed_dir)
                    state.forget(rel)
                    s["removed"] += 1
                    s["removed_bytes"] += (e or {}).get("dsize", 0) or 0
                    row(rel, "removed (deleted from source)", f"moved to {os.path.relpath(removed_dir, pj.dest)}")
                    touched_dirs.add(os.path.dirname(rel))
                except OSError as ex:
                    s["errors"] += 1
                    row(rel, "error", f"could not remove: {ex}")
        elif plan.remove:
            for rel in plan.remove:
                row(rel, "gone from source (kept)", plan.held_back or s["stopped"])
        for rel in plan.forget:
            state.forget(rel)
        if plan.remove and not plan.held_back and pj.mirror and not s["stopped"]:
            _remove_empty_dirs(pj, plan, removed_dir)

        # ---- 4. folders: create, permissions and dates (after the files, which change folder dates)
        new_dirs = [r for r in plan.dirs if not os.path.isdir(lp(dst(r)))]
        todo = set(os.path.normcase(r) for r in new_dirs)
        for t in touched_dirs:
            while t:
                todo.add(os.path.normcase(t))
                t = os.path.dirname(t)
        dir_jobs = [(src(r), dst(r), pj.acl) for r in sorted(plan.dirs, key=lambda r: -r.count(os.sep))
                    if os.path.normcase(r) in todo]
        for k, ((sd, dd, _), note) in enumerate(parallel.run(_dir_task, dir_jobs, workers, cancel), 1):
            prog("Setting folder dates and permissions", k, len(dir_jobs), os.path.relpath(sd, pj.source))
            if isinstance(note, Exception):
                row(os.path.relpath(sd, pj.source) + os.sep, "folder error", str(note)[:200])
        # the destination folder itself keeps the permissions it was given (an admin may have set
        # them on purpose); everything inside it gets the source's
        return s
    except engine.Cancelled:
        s["stopped"] = "stopped by you"
        return s
    finally:
        state.close()
        s["seconds"] = round(time.monotonic() - started)
        s["dest_files"] = sum(1 for e in state.d.values() if e.get("status") in IN_DEST)
        s["dest_bytes"] = sum(e.get("dsize", 0) or 0 for e in state.d.values() if e.get("status") in IN_DEST)
        s["left_total"] = sum(1 for e in state.d.values() if e.get("status") == "left_out")
        s["errors_total"] = sum(1 for e in state.d.values() if e.get("status") == "error")
        rep_dir = os.path.join(pj.folder, "reports")
        os.makedirs(rep_dir, exist_ok=True)
        s["report"] = os.path.join(rep_dir, f"{'preview' if preview else 'sync'}_{stamp}.csv")
        with open(s["report"], "w", newline="", encoding="utf-8-sig") as f:
            w = csv.DictWriter(f, fieldnames=["file", "action", "source_bytes", "dest_bytes", "saved_bytes", "detail"])
            w.writeheader()
            w.writerows(rows)
        if not preview:
            pj.runs = (pj.runs + [{k: s[k] for k in ("when", "copied", "shrunk", "left_out", "removed", "errors",
                                                     "saved", "stopped", "seconds")}])[-50:]
            pj.save()


def _move_out(path: str, rel: str, removed_dir: str):
    target = os.path.join(removed_dir, rel)
    os.makedirs(lp(os.path.dirname(target)), exist_ok=True)
    shutil.move(lp(path), lp(target))


def _remove_empty_dirs(pj: Project, plan: Plan, removed_dir: str):
    """Folders deleted from the source: remove them from the destination once they are empty."""
    src_dirs = {os.path.normcase(r) for r in plan.dirs}
    bad = [os.path.normcase(b) for b in plan.unreadable]
    for top, subdirs, _files in os.walk(lp(pj.dest), topdown=False):
        rel = os.path.relpath(top, lp(pj.dest))
        if rel == "." or rel.split(os.sep)[0] == PROJECT_DIR:
            continue
        if os.path.normcase(rel) in src_dirs or _under(rel, bad):
            continue
        try:
            os.rmdir(top)          # only succeeds when empty
        except OSError:
            pass


def summary_text(s: dict) -> list:
    """Lines describing a sync summary, for the window and the log."""
    h = engine.human
    if s.get("preview"):
        lines = [f"{s.get('to_copy', 0):,} file(s) to copy (new or changed)",
                 f"{s.get('to_leave', 0):,} duplicate(s) to leave out ({h(s.get('left_bytes', 0))})",
                 f"{s.get('to_remove', 0):,} file(s) deleted from the source"
                 + (f" - would NOT be removed: {s['held_back']}" if s.get("held_back") else " - would be removed"),
                 f"{s.get('unchanged', 0):,} file(s) already up to date"]
    else:
        lines = [f"{s['copied'] + s['shrunk']:,} file(s) copied, {s['shrunk']:,} of them shrunk (saved {h(s['saved'])})",
                 f"{s['left_out']:,} duplicate(s) left out ({h(s['left_bytes'])})",
                 f"{s['removed']:,} file(s) removed because they were deleted from the source"
                 + (f" ({h(s['removed_bytes'])})" if s['removed'] else ""),
                 f"{s['unchanged']:,} file(s) already up to date",
                 f"{s['errors']:,} error(s)"]
        if s.get("held_back"):
            lines.append(f"Not removed: {s['held_back']}")
    if s.get("links"):
        lines.append(f"{s['links']:,} folder link(s) skipped (junctions / symbolic links)")
    if s.get("unreadable"):
        lines.append(f"{s['unreadable']:,} folder(s) could not be read - nothing under them was removed")
    if s.get("stopped"):
        lines.append(f"Stopped early: {s['stopped']}. Sync again to carry on.")
    return lines

"""OneDrive / SharePoint readiness check: names, file types, sizes and path lengths.

Read only - nothing is renamed or moved. Walks a folder (never following junctions or symbolic
links) and lists everything that would fail, or cause trouble, once the files are moved to
SharePoint, Teams or OneDrive for work or school.

Rules follow Microsoft's "Restrictions and limitations in OneDrive and SharePoint":
  - not allowed in names:  " * : < > ? / \\ |  and leading or trailing spaces
  - names not allowed: .lock, CON, PRN, AUX, NUL, COM0-9, LPT0-9, desktop.ini, ~$..., _vti_ anywhere,
    'forms' at the top of a library, folders starting with ゛ or ဧ
  - # and % are allowed unless the organisation has not turned them on
  - the whole decoded path, file name included, can be at most 400 characters
  - files can be at most 250 GB
  - .tmp, desktop.ini and .DS_Store don't sync; .pst syncs less often; OneNote notebooks must be
    moved with OneNote; junctions and symbolic links aren't supported
Plus two practical checks on a synced PC: paths over 260 characters (many Windows programs can't
open them) and Office files over 218 characters (Excel refuses them).
"""
from __future__ import annotations

import csv
import os
import re
import time
from dataclasses import dataclass, field
from urllib.parse import parse_qs, unquote, urlparse

import engine

FAIL, WARN, NOTE = "Will fail", "May cause problems", "Note"
SEVERITIES = (FAIL, WARN, NOTE)

PATH_LIMIT = 400
SYNC_LIMIT = 260
OFFICE_LIMIT = 218
SIZE_LIMIT = 250 * 1024 ** 3
SYNC_ITEMS = 300_000
# folders this app makes (quarantine runs, the suggested quarantine folder, SharePoint fixes runs, the
# project folder): never checked - they aren't meant to be moved, and copies of the folder tree inside
# them would show up as long paths
APP_FOLDERS = engine.QUARANTINE_PREFIXES + ("SharePoint fixes 20", "Share Space Saver project")

BAD_CHARS = set('"*:<>?/\\|')
RESERVED = {"con", "prn", "aux", "nul"} | {f"com{i}" for i in range(10)} | {f"lpt{i}" for i in range(10)}
OFFICE_EXT = {".doc", ".docx", ".docm", ".dot", ".dotx", ".dotm", ".xls", ".xlsx", ".xlsm", ".xlsb", ".xlt",
              ".xltx", ".xltm", ".csv", ".ppt", ".pptx", ".pptm", ".pot", ".potx", ".pps", ".ppsx", ".vsd", ".vsdx",
              ".mpp", ".pub", ".accdb", ".mdb"}
ONENOTE_EXT = {".one", ".onetoc2", ".onepkg"}
DEFAULT_PREFIX = "sites/SiteName/Shared Documents"
DEFAULT_SYNC_ROOT = r"C:\Users\firstname.lastname\Company Name\SiteName - Documents"
# Mac computers saving to a Windows share write : * ? " < > | \ as private-use characters
_MAC_MAP = {0xF021: '"', 0xF022: "*", 0xF023: ":", 0xF024: "<", 0xF025: ">", 0xF026: "?", 0xF027: "\\",
            0xF028: "|", 0xF029: " ", 0xF02A: "."}


@dataclass(slots=True)
class Issue:
    severity: str
    problem: str
    path: str            # full path on the share
    rel: str             # path relative to the checked folder
    is_dir: bool
    detail: str = ""
    fix: str = ""
    length: int = 0      # SharePoint path length
    size: int = 0
    sync: int = 0        # path length on a synced PC
    top: bool = False    # at the top level of the library (where 'forms' isn't allowed)


@dataclass
class Options:
    target: str = ""                 # library or folder URL (or path like sites/X/Shared Documents)
    include_root_name: bool = False  # the checked folder itself becomes a folder in the target
    sync_root: str = DEFAULT_SYNC_ROOT
    check_sync: bool = True
    hash_percent: bool = True        # warn about # and %
    blocked_ext: list = field(default_factory=list)   # extra extensions the organisation blocks
    exclude: list = field(default_factory=list)       # folders to leave out (quarantine, backup)


@dataclass
class Result:
    root: str
    prefix: str
    issues: list
    files: int = 0
    folders: int = 0
    bytes: int = 0
    longest: int = 0
    longest_path: str = ""
    unreadable: int = 0
    stopped: bool = False
    seconds: float = 0.0
    report: str = ""
    skipped: list = field(default_factory=list)    # this app's own folders that were left out
    sync_checked: bool = True                      # the synced-PC path length check was on

    def count(self, sev):
        return sum(1 for i in self.issues if i.severity == sev)

    def problems(self):
        """{problem: count}, most common first."""
        out: dict = {}
        for i in self.issues:
            out[i.problem] = out.get(i.problem, 0) + 1
        return dict(sorted(out.items(), key=lambda kv: -kv[1]))


def library_prefix(target: str) -> tuple[str, bool]:
    """The site-relative path that files will sit under, from whatever the user pasted:
    https://contoso.sharepoint.com/sites/Fin/Shared%20Documents/Forms/AllItems.aspx?id=/sites/Fin/Shared Documents/Sub
    -> 'sites/Fin/Shared Documents/Sub'. Returns (prefix, guessed) - guessed when nothing was given."""
    t = (target or "").strip().strip('"')
    if not t:
        return DEFAULT_PREFIX, True
    path = t
    if "://" in t:
        u = urlparse(t)
        q = parse_qs(u.query)
        path = q["id"][0] if q.get("id") else (q["RootFolder"][0] if q.get("RootFolder") else u.path)
        if path.startswith("/:") and len(path) > 3:     # sharing link /:f:/r/sites/...
            parts = path.split("/")
            path = "/".join(parts[3:] if len(parts) > 3 and parts[2] in ("r", "s") else parts[2:])
    path = unquote(path).replace("\\", "/")
    path = re.split(r"/Forms/", path, maxsplit=1, flags=re.I)[0]
    if path.lower().endswith(".aspx"):
        path = path.rsplit("/", 1)[0]
    return path.strip("/"), False


def _library_depth(prefix: str) -> int:
    """How many folders below the library root the prefix points (0 = the library itself)."""
    segs = [s for s in prefix.split("/") if s]
    base = 3 if segs and segs[0].lower() in ("sites", "teams", "personal") else 1
    return max(len(segs) - base, 0)


def safe_name(name: str, is_dir: bool, top: bool = False, repl: str | None = None) -> str:
    """A name SharePoint accepts (and that avoids the warnings), as close to the original as possible.
    repl: put this in place of every unwanted character (including # % and ;) instead of the default
    choices ('_' for characters that aren't allowed, 'No.' for #, ' pct' for %, ',' for ;)."""
    n = "".join(_MAC_MAP.get(ord(c), c) for c in name)
    if repl is None:
        n = n.replace("#", "No.").replace("%", " pct")
        if is_dir:
            n = n.replace(";", ",")
        n = "".join("_" if c in BAD_CHARS or ord(c) < 32 else c for c in n)
    else:
        n = "".join(repl if c in BAD_CHARS or ord(c) < 32 or c in "#%" or (is_dir and c == ";") else c for c in n)
        if repl.strip():
            n = re.sub(re.escape(repl) + "{2,}", repl, n)
        n = re.sub(" {2,}", " ", n)
    n = re.sub(r"_vti_", "_vti-", n, flags=re.I)
    n = n.strip(" ")
    n = n.rstrip(". ") if n.rstrip(". ") else n
    stem = n.split(".", 1)[0].lower()
    if stem in RESERVED:
        n = "_" + n
    if n.startswith("~$"):
        n = n[2:] or "_"
    if n.lower() == ".lock":
        n = "_lock"
    if top and n.lower() == "forms":
        n += " folder"
    return n or "_"


def name_issues(name: str, is_dir: bool, top: bool, opts: Options) -> list[tuple[str, str, str]]:
    """(severity, problem, detail) for one file or folder name."""
    out = []
    low = name.lower()
    bad = sorted({c for c in name if c in BAD_CHARS or ord(c) < 32})
    if bad:
        shown = " ".join("(control)" if ord(c) < 32 else c for c in bad)
        out.append((FAIL, "Character not allowed", f"Contains {shown}"))
    mac = sorted({_MAC_MAP[ord(c)] for c in name if ord(c) in _MAC_MAP})
    if mac:
        out.append((FAIL, "Mac substitute character",
                    f"A Mac saved {' '.join(repr(c) for c in mac)} here as a hidden substitute character"))
    if name != name.lstrip(" ") or name != name.rstrip(" "):
        out.append((FAIL, "Leading or trailing space", "Names can't start or end with a space"))
    if name.endswith(".") and name not in (".", ".."):
        out.append((WARN, "Ends with a period", "Windows and the sync app handle names ending in '.' badly"))
    if "_vti_" in low:
        out.append((FAIL, "Reserved name", "'_vti_' can't appear anywhere in a name"))
    stem = low.split(".", 1)[0]
    if stem in RESERVED:
        out.append((FAIL, "Reserved name", f"'{name.split('.', 1)[0]}' is a reserved Windows device name"))
    if low == ".lock":
        out.append((FAIL, "Reserved name", "'.lock' isn't allowed as a name"))
    if top and low == "forms":
        out.append((FAIL, "Reserved name", "'forms' can't be used at the top level of a library"))
    if is_dir and name[:1] in ("\u309B", "\u1027"):
        out.append((FAIL, "Reserved name", "Folder names can't start with ゛ or ဧ"))
    if opts.hash_percent and ("#" in name or "%" in name):
        out.append((WARN, "# or % in name", "Allowed only if your organisation has turned on # and % support"))
    if is_dir and ";" in name:
        out.append((WARN, "Semicolon in folder name", "Office apps can't save into a folder whose name has ;"))
    if not is_dir:
        if low == "desktop.ini" or low == ".ds_store":
            out.append((NOTE, "Doesn't sync", "System file - not copied or synced; usually safe to leave behind"))
        elif low.startswith("~$"):
            out.append((NOTE, "Office temporary file", "Names starting with ~$ aren't allowed - these are leftover "
                                                       "Office lock files and are usually safe to delete"))
        elif low.endswith(".tmp"):
            out.append((NOTE, "Doesn't sync", "Temporary .tmp files don't sync"))
    return out


def check(root: str, opts: Options | None = None, cancel=None, progress=None) -> Result:
    """Walk root and return every issue found. progress(label, done, total, path) every few hundred items."""
    opts = opts or Options()
    root = os.path.abspath(root)
    prefix, _ = library_prefix(opts.target)
    depth = _library_depth(prefix)
    base = (prefix + "/") if prefix else ""
    if opts.include_root_name:
        base += os.path.basename(root.rstrip("\\/")) + "/"
    sync_root = (opts.sync_root or DEFAULT_SYNC_ROOT).rstrip("\\/")
    if opts.include_root_name:
        sync_root += "\\" + os.path.basename(root.rstrip("\\/"))
    blocked = {("." + e.strip().lstrip(".*").lower()) for e in opts.blocked_ext if e.strip().lstrip(".*")}
    res = Result(root=root, prefix=prefix, issues=[], sync_checked=opts.check_sync)
    skip = {os.path.normcase(os.path.abspath(x.strip().strip('"'))) for x in opts.exclude if x and x.strip()}
    t0 = time.monotonic()
    seen = 0
    issues = res.issues

    if opts.include_root_name:
        rn = os.path.basename(root.rstrip("\\/"))
        for sev, prob, det in name_issues(rn, True, depth == 0, opts):
            issues.append(Issue(sev, prob, root, rn, True, det, f"Rename to: {safe_name(rn, True, depth == 0)}"))

    # (full path, path relative to root with / separators, folder already too long on SharePoint / synced)
    stack = [(root, "", False, False)]
    while stack:
        d, rel_d, over_d, over_sync_d = stack.pop()
        if cancel is not None and cancel.is_set():
            res.stopped = True
            break
        try:
            it = os.scandir(_lp(d))
        except OSError as e:
            res.unreadable += 1
            issues.append(Issue(WARN, "Can't read folder", d, rel_d or ".", True,
                                f"{type(e).__name__}: {e.strerror or e}", "Check permissions, then check again"))
            continue
        with it:
            for e in it:
                seen += 1
                if progress and seen % 500 == 0:
                    progress(f"Checking names and paths ({seen:,} items so far)", 0, 0, "")
                full = os.path.join(d, e.name)
                rel = f"{rel_d}/{e.name}" if rel_d else e.name
                try:
                    is_dir = e.is_dir(follow_symlinks=False)
                    link = is_dir and engine.is_folder_link(e) or (not is_dir and e.is_symlink())
                except OSError:
                    is_dir, link = False, False
                if is_dir and (e.name.startswith(APP_FOLDERS) or os.path.normcase(full) in skip):
                    res.skipped.append(full)       # quarantine, project and backup folders made by this app
                    continue
                top = not rel_d and depth == 0 and not opts.include_root_name
                found = name_issues(e.name, is_dir, top, opts)
                spl = len(base + rel)
                if spl > res.longest:
                    res.longest, res.longest_path = spl, full
                size = 0
                if link:
                    found.append((WARN, "Folder link", "Junctions and symbolic links aren't supported - the "
                                                       "linked files aren't uploaded through it"))
                elif not is_dir:
                    try:
                        size = e.stat(follow_symlinks=False).st_size
                    except OSError:
                        size = 0
                    res.files += 1
                    res.bytes += size
                    ext = os.path.splitext(e.name)[1].lower()
                    if size > SIZE_LIMIT:
                        found.append((FAIL, "File too large", f"{engine.human(size)} - the limit is 250 GB"))
                    if ext in blocked:
                        found.append((FAIL, "Blocked file type", f"{ext} files are on your organisation's blocked list"))
                    elif ext == ".pst":
                        found.append((WARN, "Outlook data file", ".pst files sync less often and break if Outlook "
                                                                 "has them open - import them into a mailbox instead"))
                    elif ext in ONENOTE_EXT:
                        found.append((WARN, "OneNote notebook", "Move notebooks with OneNote itself (Share / Move), "
                                                                "not by copying the files"))
                else:
                    res.folders += 1
                above = " - the folder it is in is already too long, so fixing that fixes this"
                sync_len = len(sync_root) + 1 + len(rel)
                over, over_sync = spl > PATH_LIMIT, opts.check_sync and sync_len > SYNC_LIMIT
                if over:
                    found.append((FAIL, "Path too long", f"{spl} characters on SharePoint (limit {PATH_LIMIT})"
                                  + (above if over_d else f" - shorten by {spl - PATH_LIMIT}")))
                elif opts.check_sync:
                    if over_sync:
                        found.append((WARN, "Long path once synced",
                                      f"{sync_len} characters on a synced PC - over {SYNC_LIMIT}, so many Windows "
                                      f"programs can't open it"
                                      + (above if over_sync_d else f" (shorten by {sync_len - SYNC_LIMIT})")))
                    elif not is_dir and os.path.splitext(e.name)[1].lower() in OFFICE_EXT and sync_len > OFFICE_LIMIT:
                        found.append((WARN, "Long path for Office",
                                      f"{sync_len} characters on a synced PC - Excel can't open files over "
                                      f"{OFFICE_LIMIT} (shorten by {sync_len - OFFICE_LIMIT})"))
                for sev, prob, det in found:
                    if prob in ("Path too long", "Long path once synced", "Long path for Office"):
                        fix = ("Shorten the folder above" if (over_d if prob == "Path too long" else over_sync_d)
                               else "Shorten folder or file names, or move it higher up")
                    elif prob in ("Folder link", "Can't read folder", "File too large", "Blocked file type",
                                  "Outlook data file", "OneNote notebook", "Doesn't sync", "Office temporary file"):
                        fix = {"Folder link": "Copy the real folder instead, or leave it out",
                               "File too large": "Split or compress it, or keep it elsewhere",
                               "Blocked file type": "Zip it, or ask the SharePoint admin",
                               "Doesn't sync": "Leave it out",
                               "Office temporary file": "Delete it if nobody has the document open"}.get(prob, "")
                    else:
                        fix = f"Rename to: {safe_name(e.name, is_dir, top)}"
                    issues.append(Issue(sev, prob, full, rel, is_dir, det, fix, spl, size, sync_len, top))
                if is_dir and not link:
                    stack.append((full, rel, over, over_sync))
    if not res.stopped and res.files + res.folders > SYNC_ITEMS:
        issues.append(Issue(NOTE, "Lots of items to sync", root, ".", True,
                            f"{res.files + res.folders:,} items - Microsoft recommends syncing no more than "
                            f"{SYNC_ITEMS:,} in total", "Sync only the folders people need, or use 'Add shortcut'"))
    order = {FAIL: 0, WARN: 1, NOTE: 2}
    issues.sort(key=lambda i: (order[i.severity], i.problem, i.rel.lower()))
    res.seconds = time.monotonic() - t0
    return res


def _lp(path):
    if os.name != "nt":
        return path
    p = os.path.abspath(path)
    if len(p) < 240 or p.startswith("\\\\?\\"):
        return p
    return "\\\\?\\UNC\\" + p[2:] if p.startswith("\\\\") else "\\\\?\\" + p


FIELDS = ["severity", "problem", "type", "path", "relative_path", "detail", "suggested_fix", "sharepoint_path_length",
          "size_bytes"]


def write_report(path: str, res: Result):
    with open(path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.writer(f)
        w.writerow(FIELDS)
        for i in res.issues:
            w.writerow([i.severity, i.problem, "Folder" if i.is_dir else "File", i.path, i.rel, i.detail, i.fix,
                        i.length or "", i.size or ""])


def summary_lines(res: Result) -> list[str]:
    fail, warn, note = (res.count(s) for s in SEVERITIES)
    out = [f"Checked {res.files:,} files and {res.folders:,} folders ({engine.human(res.bytes)}) in "
           f"{res.seconds:.0f} s" + (" - stopped early" if res.stopped else ""),
           f"SharePoint path used: {res.prefix or '(none)'}/...",
           f"Longest path on SharePoint: {res.longest} characters (limit {PATH_LIMIT})",
           f"{fail:,} will fail, {warn:,} may cause problems, {note:,} notes"]
    if res.skipped:
        out.insert(1, f"Left out {len(res.skipped):,} quarantine / backup folder(s): "
                      + "; ".join(res.skipped[:3]) + (" ..." if len(res.skipped) > 3 else ""))
    for prob, n in res.problems().items():
        out.append(f"  {n:>8,}  {prob}")
    return out

"""Share Space Saver - check GitHub Releases for a newer version and update in place.

How it works
  * check() asks the GitHub API for the repository's latest release (no login: the repository
    is public). Its tag (v3.2) is compared with VERSION. Any failure - offline, proxy, rate
    limit - just means "no update found"; the app never waits on it.
  * apply() downloads the release's exes into the folder the running exe is in, as *.new,
    checks each one's size and SHA-256 (GitHub publishes a digest for every release asset),
    then swaps them in. A running exe can't be overwritten on Windows but it can be renamed,
    so the old one becomes *.old and is deleted the next time the app starts.
  * The GUI then starts the new exe and closes. Nothing happens without the user saying yes.
Only the exes (and README.md, if it is in the same folder) are replaced; reports and
settings.json next to them are left alone.
"""
from __future__ import annotations

import hashlib
import json
import os
import re
import subprocess
import sys
import urllib.request

from version import REPO, VERSION

API = f"https://api.github.com/repos/{REPO}/releases/latest"
PAGE = f"https://github.com/{REPO}/releases/latest"
AGENT = "ShareSpaceSaver-update-check"
ASSETS = ("ShareSpaceSaver.exe", "ShareSpaceSaverCLI.exe", "README.md")


def parse(v: str) -> tuple:
    return tuple(int(x) for x in re.findall(r"\d+", v or "")[:3]) or (0,)


def is_newer(remote: str, local: str = VERSION) -> bool:
    return parse(remote) > parse(local)


def frozen() -> bool:
    return bool(getattr(sys, "frozen", False))


def exe_dir() -> str:
    return os.path.dirname(sys.executable) if frozen() else os.path.dirname(os.path.abspath(__file__))


def _get(url: str, timeout: float, accept="application/vnd.github+json"):
    req = urllib.request.Request(url, headers={"User-Agent": AGENT, "Accept": accept})
    return urllib.request.urlopen(req, timeout=timeout)


def check(timeout: float = 6.0):
    """The latest release as {'version', 'notes', 'url', 'assets': {name: {url, size, sha256}}},
    or None if it isn't newer than this one (or GitHub can't be reached)."""
    try:
        with _get(API, timeout) as r:
            rel = json.load(r)
    except Exception:
        return None
    if rel.get("draft") or rel.get("prerelease"):
        return None
    tag = rel.get("tag_name", "")
    if not is_newer(tag):
        return None
    assets = {}
    for a in rel.get("assets", []):
        dig = a.get("digest") or ""
        assets[a["name"]] = {"url": a["browser_download_url"], "size": a.get("size", 0),
                             "sha256": dig.split(":", 1)[1].lower() if dig.startswith("sha256:") else ""}
    return {"version": tag.lstrip("vV"), "notes": (rel.get("body") or "").strip(),
            "url": rel.get("html_url") or PAGE, "assets": assets}


def cleanup_old():
    """Delete the *.old exes a previous update left behind (they were still running then), and any
    *.new left by a download that was cut off (app closed, PC shut down)."""
    d = exe_dir()
    for name in ASSETS:
        for ext in (".old", ".new"):
            try:
                os.remove(os.path.join(d, name + ext))
            except OSError:
                pass


def can_write_here() -> bool:
    probe = os.path.join(exe_dir(), ".update_probe")
    try:
        with open(probe, "w") as f:
            f.write("x")
        os.remove(probe)
        return True
    except OSError:
        return False


def apply(info: dict, progress=None) -> list:
    """Download and swap in the new files. Returns the names replaced. Raises with a readable message."""
    prog = progress or (lambda *a: None)
    d = exe_dir()
    me = os.path.basename(sys.executable) if frozen() else ""
    # the running exe always; the other exe and README only if they are already here
    wanted = [n for n in ASSETS if n in info["assets"] and (n == me or os.path.exists(os.path.join(d, n)))]
    if not wanted:
        raise RuntimeError("The release has no files for this copy of the app.")
    staged = []
    try:
        for i, name in enumerate(wanted, 1):
            a = info["assets"][name]
            tmp = os.path.join(d, name + ".new")
            h, got = hashlib.sha256(), 0
            with _get(a["url"], 60, "application/octet-stream") as r, open(tmp, "wb") as f:
                while True:
                    b = r.read(1 << 20)
                    if not b:
                        break
                    f.write(b)
                    h.update(b)
                    got += len(b)
                    prog(name, i, len(wanted), got, a["size"])
            staged.append((name, tmp))
            if a["size"] and got != a["size"]:
                raise RuntimeError(f"{name} did not download completely ({got:,} of {a['size']:,} bytes).")
            if a["sha256"] and h.hexdigest() != a["sha256"]:
                raise RuntimeError(f"{name} failed its checksum - the download was damaged.")
        done = []
        for name, tmp in staged:
            dst = os.path.join(d, name)
            if os.path.exists(dst):
                old = dst + ".old"
                if os.path.exists(old):
                    os.remove(old)
                os.replace(dst, old)       # works even while dst is running
            os.replace(tmp, dst)
            done.append(name)
        return done
    finally:
        for _, tmp in staged:
            if os.path.exists(tmp):
                try:
                    os.remove(tmp)
                except OSError:
                    pass


def restart():
    """Start the (new) exe as a fresh program; the caller then closes itself."""
    env = dict(os.environ)
    env["PYINSTALLER_RESET_ENVIRONMENT"] = "1"     # the child must unpack itself, not reuse our files
    subprocess.Popen([sys.executable], env=env, cwd=exe_dir(), close_fds=True,
                     creationflags=getattr(subprocess, "DETACHED_PROCESS", 0))

"""Share Space Saver - duplicate detection and safe removal (PDFs, pictures, Word and Excel files).

Confidence tiers (strongest first)
  exact     100%   byte-for-byte identical (SHA-256)
  content    99%   PDFs: identical page content & image data; differs only in metadata or file structure
                   pictures: identical pixels (as shown, after EXIF rotation); differs only in metadata
                   or file format
  visual   85-98%  sample pages / the picture look (near) identical at a common size - finds re-scans,
                   resized and re-saved copies, and a scan saved both as PDF and as a picture;
                   text identical where the PDF has text
  possible 60-84%  looks similar, or same name / similar size - review by eye
Camera RAW files can't be decoded, so they are only matched when byte-for-byte identical.
Word and Excel files: see office.py (same content = identical once document properties and saved
view are set aside; "looks the same" = identical text/cells and pictures, formatting may differ).

A duplicate group is every file linked by any of these. Each member's confidence is
its weakest link to the copy being kept, so changing the keeper re-rates the group.

Removal is quarantine by default: files are MOVED to a quarantine folder (same
sub-folder structure) and every move is written to manifest.csv straight away, so a
run can be undone with restore(). Optionally a shortcut to the kept copy is left
where each removed file was. Permanent deletion is possible but never the default.
"""
from __future__ import annotations

import csv
import ctypes
import difflib
import hashlib
import json
import os
import re
import shutil
import subprocess
import tempfile
import time
from ctypes import wintypes
from dataclasses import asdict, dataclass, field
from typing import Optional

import pikepdf
from pikepdf import Name
from PIL import Image, ImageFilter

try:
    import pypdfium2 as pdfium
except Exception:  # pragma: no cover
    pdfium = None

import engine
import office
import parallel
import pictures

TIER_LABEL = {"exact": "Exact", "content": "Same content", "visual": "Looks the same", "possible": "Possible"}
TIER_RANK = {"exact": 3, "content": 2, "visual": 1, "possible": 0}
AUTO_TIERS = ("exact", "content")          # pre-ticked for removal; others need a human
VISUAL_MIN, POSSIBLE_MIN = 85, 60
THUMB_W = 160                              # width (px) for page fingerprints
FINE_W = 300                               # width (px) for confirming a candidate pair
CACHE_VERSION = 5


def kind_of(path: str) -> str:
    return office.kind_of(path) or pictures.kind_of(path) or "pdf"


def family(kind: str) -> str:
    """pdf, picture or office - name-only matches are only made within one family."""
    return "pdf" if kind == "pdf" else ("office" if office.is_office(kind) else "picture")


def kind_label(kind: str) -> str:
    return office.LABEL.get(kind) or pictures.LABEL.get(kind, kind.upper())


# =========================================================================== fingerprints

@dataclass(slots=True)
class Fingerprint:
    path: str
    size: int
    mtime_ns: int
    kind: str = "pdf"            # 'pdf', a picture format, or 'raw'
    width: int = 0               # pictures: as shown (after EXIF rotation)
    height: int = 0
    pages: int = 0
    signed: bool = False
    quick: str = ""              # cheap structural signature (page count, first page)
    sha256: str = ""             # only for files that share a size with another file
    content: str = ""            # only for files that share a quick signature
    samples: list = field(default_factory=list)   # sample page indices
    vhash: list = field(default_factory=list)     # 256-bit dHash (hex) per sample page
    text: str = ""               # normalised text of the sample pages (first 1500 chars of each)
    text_hashes: list = field(default_factory=list)  # SHA-1 of each sample page's full text
    text_len: int = 0
    visual_done: bool = False
    error: str = ""
    v: int = CACHE_VERSION


def _cancelled(cancel):
    if cancel is not None and cancel.is_set():
        raise engine.Cancelled()


def sha256_file(path: str, cancel=None) -> str:
    h = hashlib.sha256()
    with open(path, "rb") as f:
        while True:
            _cancelled(cancel)
            b = f.read(8 * 1024 * 1024)
            if not b:
                break
            h.update(b)
    return h.hexdigest()


def _page_content_bytes(page_obj) -> bytes:
    c = page_obj.get("/Contents")
    if c is None:
        return b""
    try:
        if isinstance(c, pikepdf.Array):
            return b"\n".join(s.read_bytes() for s in c if isinstance(s, pikepdf.Stream))
        return c.read_bytes()
    except Exception:
        return b""


def _box(page_obj):
    node = page_obj
    for _ in range(64):
        if node is None:
            break
        mb = node.get("/MediaBox")
        if mb is not None:
            try:
                return tuple(round(float(v), 1) for v in mb)
            except Exception:
                return ()
        node = node.get("/Parent")
    return ()


def _first_page_images(page_obj) -> list:
    res = engine._page_resources(page_obj)
    out = []
    try:
        xo = res.get("/XObject") if res is not None else None
        if xo is not None:
            for k in sorted(xo.keys()):
                x = xo[k]
                if isinstance(x, pikepdf.Stream) and x.get("/Subtype") == Name.Image:
                    out.append((engine._int(x.get("/Width")), engine._int(x.get("/Height"))))
    except Exception:
        pass
    return out


def quick_signature(pdf) -> str:
    h = hashlib.sha1()
    h.update(str(len(pdf.pages)).encode())
    if len(pdf.pages):
        p = pdf.pages[0].obj
        h.update(repr(_box(p)).encode())
        h.update(hashlib.sha1(_page_content_bytes(p)).digest())
        h.update(repr(_first_page_images(p)).encode())
    return h.hexdigest()


def content_hash(pdf, cancel=None) -> str:
    """Hash of what the pages are made of, ignoring metadata and file structure."""
    h = hashlib.sha256()
    seen = {}

    def xobjects(res, depth):
        if res is None or depth > 8:
            return
        xo = res.get("/XObject")
        if xo is None:
            return
        for k in sorted(xo.keys()):
            x = xo[k]
            if not isinstance(x, pikepdf.Stream):
                continue
            key = x.objgen
            if key in seen and key != (0, 0):
                h.update(seen[key])
                continue
            sub = x.get("/Subtype")
            if sub == Name.Image:
                d = hashlib.sha1()
                d.update(repr((engine._int(x.get("/Width")), engine._int(x.get("/Height")),
                               engine._int(x.get("/BitsPerComponent")), str(x.get("/ColorSpace", "")))).encode())
                try:
                    d.update(x.read_bytes())   # Flate/LZW decoded; JPEG etc. as stored
                except Exception:
                    d.update(x.read_raw_bytes())
                dig = d.digest()
            elif sub == Name.Form:
                d = hashlib.sha1()
                try:
                    d.update(x.read_bytes())
                except Exception:
                    pass
                dig = d.digest()
                h.update(dig)
                xobjects(x.get("/Resources"), depth + 1)
            else:
                dig = b""
            seen[key] = dig
            h.update(dig)

    for page in pdf.pages:
        _cancelled(cancel)
        p = page.obj
        h.update(repr(_box(p)).encode())
        h.update(hashlib.sha1(_page_content_bytes(p)).digest())
        xobjects(engine._page_resources(p), 0)
    return h.hexdigest()


def _sample_indices(n: int) -> list:
    return sorted({i for i in (0, n // 3, (2 * n) // 3, n - 1) if 0 <= i < n})


def _render_gray(doc, idx: int, width: int) -> Image.Image:
    """Render at twice the size, then shrink the same way pictures are shrunk, so a scan saved as a PDF
    and the same scan saved as a picture produce matching fingerprints."""
    page = doc[idx]
    try:
        w_pt = page.get_width() or 612
        img = page.render(scale=max(2 * width / w_pt, 0.02)).to_pil().convert("L")
    finally:
        page.close()
    h = max(1, round(img.height * width / max(img.width, 1)))
    return img.resize((width, h), Image.LANCZOS)


def _dhash256(img: Image.Image) -> str:
    small = img.resize((17, 16), Image.LANCZOS)
    px = list(small.getdata())
    bits = 0
    for r in range(16):
        row = px[r * 17:(r + 1) * 17]
        for c in range(16):
            bits = (bits << 1) | (1 if row[c] > row[c + 1] else 0)
    return f"{bits:064x}"


def _norm_text(t: str) -> str:
    return re.sub(r"\s+", " ", t or "").strip().lower()


def visual_fingerprint(fp: Fingerprint, cancel=None):
    if fp.kind == "raw":
        return
    if office.is_office(fp.kind):
        h, snippet, n = office.text_fingerprint(fp.path, fp.kind)
        fp.text_hashes, fp.text, fp.text_len = ([h] if h else []), snippet, n
        fp.visual_done = True
        return
    if fp.kind != "pdf":
        fp.samples = _sample_indices(fp.pages or 1)
        hashes = []
        for i in fp.samples:
            _cancelled(cancel)
            hashes.append(_dhash256(pictures.render_gray(fp.path, i, THUMB_W)))
        fp.vhash = hashes
        fp.visual_done = True
        return
    if pdfium is None:
        return
    doc = pdfium.PdfDocument(fp.path)
    try:
        n = len(doc)
        fp.pages = fp.pages or n
        fp.samples = _sample_indices(n)
        hashes, texts = [], []
        for i in fp.samples:
            _cancelled(cancel)
            hashes.append(_dhash256(_render_gray(doc, i, THUMB_W)))
            page = doc[i]
            try:
                tp = page.get_textpage()
                texts.append(_norm_text(tp.get_text_range()))
                tp.close()
            except Exception:
                texts.append("")
            finally:
                page.close()
        fp.vhash = hashes
        fp.text = " | ".join(t[:1500] for t in texts)
        fp.text_hashes = [hashlib.sha1(t.encode()).hexdigest() for t in texts]
        fp.text_len = sum(len(t) for t in texts)
        fp.visual_done = True
    finally:
        doc.close()


def basic_fingerprint(path: str) -> Fingerprint:
    st = os.stat(path)
    fp = Fingerprint(path=path, size=st.st_size, mtime_ns=st.st_mtime_ns, kind=kind_of(path))
    if office.is_office(fp.kind):
        try:
            fp.quick = office.quick_signature(path, fp.kind)
        except Exception as e:  # noqa: BLE001
            fp.error = f"{type(e).__name__}: {e}"[:200]
        return fp
    if fp.kind == "raw":
        fp.pages = 1
        return fp
    if fp.kind != "pdf":
        try:
            info = pictures.basic_info(path)
            fp.width, fp.height, fp.pages, fp.quick = info["width"], info["height"], info["pages"], info["quick"]
        except Exception as e:  # noqa: BLE001
            fp.error = f"{type(e).__name__}: {e}"[:200]
        return fp
    try:
        with pikepdf.open(path) as pdf:
            fp.pages = len(pdf.pages)
            fp.signed = engine.is_signed(pdf)
            fp.quick = quick_signature(pdf)
    except Exception as e:  # noqa: BLE001
        fp.error = f"{type(e).__name__}: {e}"[:200]
    return fp


# --------------------------------------------------------------------------- cache

class FingerprintCache:
    """JSON-lines cache next to the reports; an entry is valid while size + mtime match.

    Built for shares with hundreds of thousands of files:
      * only an index (path -> position in the file) is kept in memory; an entry is read from
        disk when it is needed, so the cache's size doesn't fill the RAM.
      * new fingerprints are appended to the file as they are made and flushed every few
        seconds, so a cancelled, crashed or restarted scan keeps everything done so far.
      * the latest line for a path wins; superseded lines are dropped when the file is compacted
        at the end of a complete scan.
    """

    FLUSH_SECONDS = 5

    def __init__(self, path: Optional[str] = None):
        self.path = path or os.path.join(engine.reports_dir(), "fingerprints.jsonl")
        self.index: dict[str, int] = {}
        self._lines = 0
        self._w = None                 # append handle
        self._r = None                 # read handle
        self._last_flush = time.monotonic()
        if os.path.exists(self.path):
            try:
                with open(self.path, "rb") as f:
                    off = 0
                    for line in f:
                        self._lines += 1
                        try:
                            e = json.loads(line)
                            if e.get("v") == CACHE_VERSION:
                                self.index[os.path.normcase(e["path"])] = off
                        except Exception:
                            pass
                        off += len(line)
            except OSError:
                pass

    def _read(self, off: int) -> Optional[dict]:
        try:
            if self._w is not None:
                self._w.flush()
            if self._r is None:
                self._r = open(self.path, "rb")
            self._r.seek(off)
            return json.loads(self._r.readline())
        except (OSError, ValueError):
            return None

    def get(self, path: str, size: int, mtime_ns: int) -> Optional[Fingerprint]:
        off = self.index.get(os.path.normcase(path))
        if off is None:
            return None
        e = self._read(off)
        if e and e.get("size") == size and e.get("mtime_ns") == mtime_ns:
            try:
                return Fingerprint(**e)
            except TypeError:
                return None
        return None

    def put(self, fp: Fingerprint):
        try:
            if self._w is None:
                self._w = open(self.path, "ab")
            line = (json.dumps(asdict(fp)) + "\n").encode("utf-8")
            off = self._w.seek(0, 2)
            self._w.write(line)
            self.index[os.path.normcase(fp.path)] = off
            self._lines += 1
            if time.monotonic() - self._last_flush > self.FLUSH_SECONDS:
                self._w.flush()
                self._last_flush = time.monotonic()
        except OSError:
            pass

    def save(self, compact: bool = True):
        """Flush; with compact, rewrite the file without superseded lines when it has grown a lot."""
        try:
            if self._w is not None:
                self._w.flush()
        except OSError:
            pass
        if compact and self._lines > len(self.index) * 1.3 + 1000:
            try:
                tmp = self.path + ".tmp"
                new_index = {}
                with open(tmp, "wb") as out:
                    for key, off in self.index.items():
                        e = self._read(off)
                        if e is None:
                            continue
                        new_index[key] = out.tell()
                        out.write((json.dumps(e) + "\n").encode("utf-8"))
                self.close()
                os.replace(tmp, self.path)
                self.index, self._lines = new_index, len(new_index)
            except OSError:
                pass
        self.close()

    def close(self):
        for h in (self._w, self._r):
            try:
                if h is not None:
                    h.close()
            except OSError:
                pass
        self._w = self._r = None


# --------------------------------------------------------------------------- parallel tasks
# These run in worker processes (see parallel.py), one file per call.

def _fp_task(job):
    path, visual, cached = job
    cancel = parallel.cancel_event()
    fp = Fingerprint(**cached) if cached else basic_fingerprint(path)
    if visual and not fp.visual_done and not fp.error:
        try:
            visual_fingerprint(fp, cancel)
        except engine.Cancelled:
            raise
        except Exception as e:  # noqa: BLE001
            fp.error = fp.error or f"render: {type(e).__name__}"
    return fp


def _sha_task(path):
    return sha256_file(path, parallel.cancel_event())


def _content_task(job):
    path, kind = job
    cancel = parallel.cancel_event()
    if office.is_office(kind):
        return office.content_hash(path, kind, cancel)
    if kind == "pdf":
        with pikepdf.open(path) as pdf:
            return content_hash(pdf, cancel)
    return pictures.pixel_hash(path, cancel)


def fingerprint_all(paths: list, visual: bool, cancel=None, progress=None, cache: Optional[FingerprintCache] = None,
                    workers: int = 1):
    """Fingerprint every file, doing expensive work only where it can matter, on `workers` processes."""
    prog = progress or (lambda *a: None)
    if cache is None:
        prog("Loading remembered fingerprints", 0, 0, "")
        cache = FingerprintCache()
    fps: dict[str, Fingerprint] = {}
    finished = False

    def stop_if_cancelled(res=None):
        if isinstance(res, engine.Cancelled) or (cancel is not None and cancel.is_set()):
            raise engine.Cancelled()

    try:
        n = len(paths)
        done = 0
        jobs = []
        for k, p in enumerate(paths, 1):      # what the cache already knows needs no worker
            _cancelled(cancel)
            if k % 200 == 0 or k == 1:
                prog("Getting ready to compare (checking remembered fingerprints)", k, len(paths), p)
            try:
                st = os.stat(p)
            except OSError:
                n -= 1
                continue
            fp = cache.get(p, st.st_size, st.st_mtime_ns)
            if fp is not None and (fp.visual_done or not visual or fp.error):
                fps[p] = fp
                done += 1
            else:
                jobs.append((p, visual, asdict(fp) if fp is not None else None))
        prog("Fingerprinting", done, n, jobs[0][0] if jobs else "")
        for (p, _, _), res in parallel.run(_fp_task, jobs, workers, cancel,
                                           started=lambda j: prog("Fingerprinting", done, n, j[0])):
            stop_if_cancelled(res)
            if isinstance(res, Exception):
                try:
                    st = os.stat(p)
                    res = Fingerprint(path=p, size=st.st_size, mtime_ns=st.st_mtime_ns,
                                      error=f"{type(res).__name__}: {res}"[:200])
                except OSError:
                    continue
            fps[p] = res
            cache.put(res)
            done += 1
            prog("Fingerprinting", done, n, p)
        stop_if_cancelled()

        # full hashes only where sizes collide
        by_size: dict[int, list] = {}
        for fp in fps.values():
            by_size.setdefault(fp.size, []).append(fp)
        todo = {fp.path: fp for g in by_size.values() if len(g) > 1 for fp in g if not fp.sha256}
        k = 0
        for k, (p, res) in enumerate(parallel.run(_sha_task, list(todo), workers, cancel,
                                                  started=lambda q: prog("Comparing identical sizes", k, len(todo), q)), 1):
            stop_if_cancelled(res)
            prog("Comparing identical sizes", k, len(todo), p)
            if isinstance(res, str):
                todo[p].sha256 = res
                cache.put(todo[p])
        stop_if_cancelled()

        # content hashes only where the cheap structural signature collides
        by_quick: dict[str, list] = {}
        for fp in fps.values():
            if fp.quick:
                by_quick.setdefault(fp.quick, []).append(fp)
        todo = {fp.path: fp for g in by_quick.values() if len(g) > 1 for fp in g if not fp.content}
        jobs = [(p, fp.kind) for p, fp in todo.items()]
        k = 0
        for k, ((p, kind), res) in enumerate(parallel.run(_content_task, jobs, workers, cancel,
                                                          started=lambda j: prog("Comparing content", k, len(todo), j[0])), 1):
            stop_if_cancelled(res)
            prog("Comparing page content" if kind == "pdf" else "Comparing document content"
                 if office.is_office(kind) else "Comparing pixels", k, len(todo), p)
            if isinstance(res, str):
                todo[p].content = res
                cache.put(todo[p])
        stop_if_cancelled()
        finished = True
        return fps
    finally:
        cache.save(compact=finished)


# =========================================================================== grouping

@dataclass
class Edge:
    a: str
    b: str
    tier: str
    conf: int
    reason: str


@dataclass
class Member:
    path: str
    size: int
    mtime_ns: int
    pages: int
    signed: bool
    acl: str = ""
    kind: str = "pdf"
    pixels: int = 0          # pictures: width x height


@dataclass
class DupGroup:
    gid: int
    members: list            # [Member]
    edges: list              # [Edge]
    keeper: str = ""
    acl_differs: bool = False
    _rel_cache: dict = field(default_factory=dict, repr=False, compare=False)   # keeper -> relations

    def member(self, path) -> Member:
        return next(m for m in self.members if m.path == path)

    def relations(self, keeper: Optional[str] = None) -> dict:
        """Strongest path (max of min confidence) from the keeper to every member (remembered per keeper)."""
        keeper = keeper or self.keeper
        hit = self._rel_cache.get(keeper)
        if hit is None:
            hit = self._rel_cache[keeper] = self._relations(keeper)
        return hit

    def _relations(self, keeper: str) -> dict:
        adj: dict[str, list] = {}
        for e in self.edges:
            adj.setdefault(e.a, []).append((e.b, e))
            adj.setdefault(e.b, []).append((e.a, e))
        best = {keeper: (101, "keeper", "This is the copy that is kept")}
        frontier = [keeper]
        while frontier:  # small graphs: simple relaxation
            nxt = []
            for u in frontier:
                cu = best[u][0]
                for v, e in adj.get(u, []):
                    c = min(cu, e.conf)
                    if v not in best or c > best[v][0]:
                        tier = e.tier if c == e.conf else best[u][1]
                        reason = e.reason if c == e.conf else best[u][2]
                        best[v] = (c, tier, reason)
                        nxt.append(v)
            frontier = nxt
        return {p: (t, c, r) for p, (c, t, r) in best.items()}

    @property
    def tier(self) -> str:
        rel = self.relations()
        tiers = [t for p, (t, c, r) in rel.items() if p != self.keeper]
        return min(tiers, key=lambda t: TIER_RANK.get(t, -1)) if tiers else "exact"

    @property
    def confidence(self) -> int:
        rel = self.relations()
        cs = [c for p, (t, c, r) in rel.items() if p != self.keeper]
        return min(cs) if cs else 100


class _UF:
    def __init__(self):
        self.p = {}

    def find(self, x):
        self.p.setdefault(x, x)
        while self.p[x] != x:
            self.p[x] = self.p[self.p[x]]
            x = self.p[x]
        return x

    def union(self, a, b):
        ra, rb = self.find(a), self.find(b)
        if ra != rb:
            self.p[rb] = ra


def _hamming(a: str, b: str) -> int:
    return (int(a, 16) ^ int(b, 16)).bit_count()


class _FineThumbs:
    """Renders each file's sample pages once (small, blurred) for pair confirmation."""

    def __init__(self, limit: int = 3000):
        self.cache: dict[str, list] = {}
        self.limit = limit

    def get(self, fp: Fingerprint) -> list:
        t = self.cache.get(fp.path)
        if t is None:
            if fp.kind != "pdf":
                t = [pictures.render_gray(fp.path, i, FINE_W).filter(ImageFilter.GaussianBlur(1)) for i in fp.samples]
            elif pdfium is None:
                return []
            else:
                doc = pdfium.PdfDocument(fp.path)
                try:
                    t = [_render_gray(doc, i, FINE_W).filter(ImageFilter.GaussianBlur(1)) for i in fp.samples]
                finally:
                    doc.close()
            if len(self.cache) >= self.limit:
                self.cache.pop(next(iter(self.cache)))
            self.cache[fp.path] = t
        return t


def _fine_score(ta: list, tb: list) -> int:
    """Largest mean difference (0-255) in any of 16x16 regions, across the sample pages of two files."""
    from PIL import ImageChops
    if not ta or len(ta) != len(tb):
        return 255
    worst = 0
    for x, y in zip(ta, tb):
        if abs(x.height - y.height) > 3 or abs(x.width - y.width) > 3:
            return 255  # different page shape
        w, h = min(x.width, y.width), min(x.height, y.height)
        d = ImageChops.difference(x.resize((w, h)), y.resize((w, h))).resize((16, 16), Image.BOX)
        worst = max(worst, max(d.getdata()))
    return int(worst)


_COPY_RE = [re.compile(p, re.I) for p in (r"\s*-\s*copy(\s*\(\d+\))?$", r"\s*\(\d+\)$", r"[\s_-]+copy\d*$",
                                           r"^copy of\s+", r"[\s_-]+(final|v\d+)$")]


def _res_note(a, b) -> str:
    if a.width and b.width and a.width * a.height != b.width * b.height:
        return f" ({a.width}×{a.height} and {b.width}×{b.height} - a resized copy)"
    if a.kind != b.kind:
        return f" ({kind_label(a.kind)} and {kind_label(b.kind)})"
    return " (re-saved copy)"


def _norm_name(path: str) -> str:
    s = os.path.splitext(os.path.basename(path))[0].strip().lower()
    for _ in range(3):
        for r in _COPY_RE:
            s = r.sub("", s)
    return s.strip()


def find_groups(fps: dict, visual: bool, cancel=None, progress=None) -> list:
    prog = progress or (lambda *a: None)
    good = [fp for fp in fps.values() if not fp.error]
    uf, edges, linked = _UF(), [], set()

    def add(a, b, tier, conf, reason):
        edges.append(Edge(a.path, b.path, tier, conf, reason))
        uf.union(a.path, b.path)
        linked.add(frozenset((a.path, b.path)))

    # exact & same content: chain each hash group
    for attr, tier, conf, reason in (
            ("sha256", "exact", 100, "Byte-for-byte identical"),
            ("content", "content", 99, "Identical pages and images; only metadata or file structure differ")):
        buckets: dict[str, list] = {}
        for fp in good:
            v = getattr(fp, attr)
            if v:
                buckets.setdefault(v, []).append(fp)
        for g in buckets.values():
            why = reason
            if tier == "content" and office.is_office(g[0].kind):
                why = ("Same data; only line endings, spacing or text encoding differ" if g[0].kind == "csv" else
                       "Same content; only document properties (author, dates, last saved by) or saved view differ")
            elif tier == "content" and g[0].kind != "pdf":
                kinds = {fp.kind for fp in g}
                why = ("Identical pixels; only metadata or file format differ" if len(kinds) > 1
                       else "Identical pixels; only metadata differs")
            for other in g[1:]:
                if uf.find(other.path) != uf.find(g[0].path) or tier == "exact":
                    add(g[0], other, tier, conf, why)

    # looks the same: band the first-page hash, then confirm candidates
    rejected = set()
    if visual:
        cands = set()
        bands: dict[tuple, list] = {}
        for fp in good:
            if fp.vhash:
                h = fp.vhash[0]
                for b in range(16):
                    bands.setdefault((fp.pages, b, h[b * 4:(b + 1) * 4]), []).append(fp)
        for g in bands.values():
            if len(g) > 1 and len(g) < 400:
                for i in range(len(g)):
                    for j in range(i + 1, len(g)):
                        cands.add((g[i].path, g[j].path) if g[i].path < g[j].path else (g[j].path, g[i].path))
        cands = sorted(cands)[:200_000]
        thumbs = _FineThumbs()
        for k, (pa, pb) in enumerate(cands, 1):
            _cancelled(cancel)
            if uf.find(pa) == uf.find(pb):
                continue
            a, b = fps[pa], fps[pb]
            if len(a.vhash) != len(b.vhash) or any(_hamming(x, y) > 24 for x, y in zip(a.vhash, b.vhash)):
                continue
            prog("Checking look-alikes", k, len(cands), pa)
            text_note = ""
            if a.text_len >= 50 and b.text_len >= 50:
                if a.text_hashes == b.text_hashes:
                    text_same = True
                else:
                    ratio = difflib.SequenceMatcher(None, a.text, b.text, autojunk=False).ratio()
                    if ratio >= 1.0:
                        ratio = 0.999  # the difference is beyond the stored snippet
                    if ratio < 0.98:
                        rejected.add(frozenset((pa, pb)))
                        continue  # different wording: a different document or version
                    text_same = False
                    text_note = f"; but the text differs ({ratio * 100:.1f}% the same) - possibly a different version"
            else:
                text_same = None
            try:
                score = _fine_score(thumbs.get(a), thumbs.get(b))
            except Exception:
                continue
            conf = max(0, min(98, round(98 - score * 2.5)))
            if text_same and conf >= 60:
                conf = max(conf, 96)
            if text_same is False:
                conf = min(conf, 80)
            how = "identical" if score <= 4 else "nearly identical"
            if a.kind != "pdf" and b.kind != "pdf" and a.pages == 1:
                reason = f"The pictures look {how}" + _res_note(a, b)
            elif a.kind != "pdf" or b.kind != "pdf":
                reason = f"The PDF and the picture look {how}" + (" (same scan saved two ways?)" if a.pages == 1 else "")
            else:
                pages = (f"all {a.pages} page(s)" if a.pages <= 4
                         else f"pages {', '.join(str(i + 1) for i in a.samples)} of {a.pages}")
                reason = (f"Rendered {pages} look {how}"
                          + ("; identical text" if text_same else "") + text_note)
            if conf >= VISUAL_MIN:
                add(a, b, "visual", conf, reason)
            elif conf >= POSSIBLE_MIN:
                add(a, b, "possible", conf, reason)
            else:
                rejected.add(frozenset((pa, pb)))

    # Word/Excel: identical text & cells (& pictures) anywhere; near-identical text for same-named files
    if visual:
        by_text: dict[tuple, list] = {}
        for fp in good:
            if office.is_office(fp.kind) and fp.text_hashes and fp.text_len >= 40:
                by_text.setdefault((office.family(fp.kind), fp.text_hashes[0]), []).append(fp)
        for g in by_text.values():
            for other in g[1:]:
                if uf.find(other.path) != uf.find(g[0].path):
                    word = office.family(g[0].kind) == "word"
                    add(g[0], other, "visual", 96,
                        ("Same text and pictures; formatting or layout may differ" if word else
                         "Same sheets, cell values and formulas; formatting may differ")
                        + (f" ({kind_label(g[0].kind)} and {kind_label(other.kind)})" if g[0].kind != other.kind else ""))
        by_nm: dict[tuple, list] = {}
        for fp in good:
            if office.is_office(fp.kind) and fp.text_len >= 40:
                by_nm.setdefault((office.family(fp.kind), _norm_name(fp.path)), []).append(fp)
        for (fam, nm), g in by_nm.items():
            if len(nm) < 3 or len(g) < 2 or len(g) > 50:
                continue
            for i in range(len(g)):
                for j in range(i + 1, len(g)):
                    a, b = g[i], g[j]
                    if uf.find(a.path) == uf.find(b.path):
                        continue
                    ratio = difflib.SequenceMatcher(None, a.text, b.text, autojunk=False).ratio()
                    if ratio >= 0.9:
                        ratio = min(ratio, 0.999)
                        add(a, b, "possible", round(60 + (ratio - 0.9) * 240),
                            f"Same file name; the {'text is' if fam == 'word' else 'cells are'} {ratio * 100:.1f}% the same"
                            " - probably an edited version, check which one to keep")
                    else:
                        rejected.add(frozenset((a.path, b.path)))

    # possible: same name, same page count, similar size (when nothing better links them)
    by_name: dict[tuple, list] = {}
    for fp in good:
        nm = _norm_name(fp.path)
        if len(nm) >= 3:
            by_name.setdefault((nm, fp.pages), []).append(fp)
    for g in by_name.values():
        if len(g) < 2 or len(g) > 50:
            continue
        for i in range(len(g)):
            for j in range(i + 1, len(g)):
                a, b = g[i], g[j]
                key = frozenset((a.path, b.path))
                if key in rejected or uf.find(a.path) == uf.find(b.path):
                    continue
                if visual and ((a.vhash and b.vhash) or (a.text_hashes and b.text_hashes and office.is_office(a.kind))):
                    continue  # the visual/text check already looked and found them different
                if family(a.kind) != family(b.kind):
                    continue  # invoice.pdf and invoice.jpg (or invoice.xlsx) by name alone: too weak
                big, small = max(a.size, b.size), min(a.size, b.size)
                if small >= big * 0.9:
                    add(a, b, "possible", 60, "Same file name and page count, similar size (not compared visually)"
                        if a.kind == "pdf" else "Same file name, similar size (not compared visually)")

    # assemble groups
    comps: dict[str, list] = {}
    for fp in good:
        if fp.path in uf.p:
            comps.setdefault(uf.find(fp.path), []).append(fp)
    groups = []
    for gid, members in enumerate(sorted((m for m in comps.values() if len(m) > 1),
                                         key=lambda m: -sum(x.size for x in m)), 1):
        paths = {m.path for m in members}
        g = DupGroup(gid=gid,
                     members=[Member(m.path, m.size, m.mtime_ns, m.pages, m.signed, kind=m.kind,
                                     pixels=m.width * m.height) for m in members],
                     edges=[e for e in edges if e.a in paths])
        groups.append(g)
    return groups


# =========================================================================== keeper & permissions

KEEP_RULES = {
    "oldest": "Oldest (date modified)",
    "newest": "Newest (date modified)",
    "shortest": "Shortest path",
    "largest": "Largest file (best quality)",
    "folder": "In preferred folder…",
}


def choose_keeper(g: DupGroup, rule: str = "oldest", preferred: str = "") -> str:
    ms = list(g.members)
    signed = [m for m in ms if m.signed]
    if signed:
        ms = signed  # always keep a signed copy if there is one
    if rule == "folder" and preferred:
        pref = [m for m in ms if preferred.lower() in m.path.lower()]
        if pref:
            ms = pref
    if all(m.kind != "pdf" for m in ms) and len({m.pixels for m in ms}) > 1:
        best = max(m.pixels for m in ms)
        ms = [m for m in ms if m.pixels == best]   # pictures: never keep a smaller copy over the full-size one
    key = {
        "oldest": lambda m: (m.mtime_ns, len(m.path)),
        "newest": lambda m: (-m.mtime_ns, len(m.path)),
        "shortest": lambda m: (len(m.path), m.mtime_ns),
        "largest": lambda m: (-m.size, m.mtime_ns),
    }.get(rule, lambda m: (m.mtime_ns, len(m.path)))
    return min(ms, key=key).path


_advapi = ctypes.WinDLL("advapi32", use_last_error=True) if os.name == "nt" else None
_kernel = ctypes.WinDLL("kernel32", use_last_error=True) if os.name == "nt" else None


def dacl_sddl(path: str) -> str:
    """The file's DACL as SDDL with 'inherited' flags removed (same rights compare equal)."""
    if _advapi is None:
        return ""
    psd = ctypes.c_void_p()
    pdacl = ctypes.c_void_p()
    rc = _advapi.GetNamedSecurityInfoW(ctypes.c_wchar_p(path), 1, 4, None, None,
                                       ctypes.byref(pdacl), None, ctypes.byref(psd))
    if rc != 0:
        return ""
    try:
        s = ctypes.c_wchar_p()
        ok = _advapi.ConvertSecurityDescriptorToStringSecurityDescriptorW(psd, 1, 4, ctypes.byref(s), None)
        if not ok:
            return ""
        text = s.value or ""
        _kernel.LocalFree(s)
    finally:
        _kernel.LocalFree(psd)
    text = re.sub(r"^D:[A-Z]*", "D:", text)
    aces = re.findall(r"\(([^)]*)\)", text)
    norm = []
    for a in aces:
        parts = a.split(";")
        if len(parts) >= 2:
            parts[1] = parts[1].replace("ID", "")
        norm.append(";".join(parts))
    return "|".join(sorted(norm))


def annotate_permissions(groups: list):
    for g in groups:
        for m in g.members:
            try:
                m.acl = dacl_sddl(m.path)
            except Exception:
                m.acl = ""
        acls = {m.acl for m in g.members if m.acl}
        g.acl_differs = len(acls) > 1


# =========================================================================== removal & restore

ACTIONS = {
    "quarantine": "Move to quarantine folder",
    "quarantine_link": "Move to quarantine and leave a shortcut",
    "delete": "Delete permanently",
}
MANIFEST_FIELDS = ["original_path", "quarantine_path", "shortcut", "kept_copy", "tier", "confidence",
                   "size", "date_modified", "action", "status", "when"]


@dataclass
class RemovalJob:
    path: str
    keeper: str
    tier: str
    conf: int
    size: int
    mtime_ns: int
    keeper_mtime_ns: int


@dataclass
class RemovalResult:
    path: str
    status: str
    detail: str = ""
    size: int = 0
    dest: str = ""


def _rel_for_quarantine(path: str, scan_root: str) -> str:
    try:
        rel = os.path.relpath(path, scan_root)
        if not rel.startswith(".."):
            return rel
    except ValueError:
        pass
    drive, rest = os.path.splitdrive(path)
    return os.path.join(re.sub(r"[\\/:]+", "_", drive).strip("_") or "root", rest.lstrip("\\/"))


def _unique(path: str) -> str:
    if not os.path.exists(path):
        return path
    base, ext = os.path.splitext(path)
    k = 2
    while os.path.exists(f"{base} ({k}){ext}"):
        k += 1
    return f"{base} ({k}){ext}"


def make_shortcuts(pairs: list) -> set:
    """pairs = [(lnk_path, target_path)]; returns the set of lnk paths created."""
    if not pairs:
        return set()
    fd, tmp = tempfile.mkstemp(suffix=".json")
    with os.fdopen(fd, "w", encoding="utf-8") as f:
        json.dump([{"lnk": a, "target": b} for a, b in pairs], f)
    ps = ("$ErrorActionPreference='Continue'; $w = New-Object -ComObject WScript.Shell; "
          f"$items = Get-Content -LiteralPath '{tmp}' -Raw -Encoding UTF8 | ConvertFrom-Json; "
          "foreach ($i in @($items)) { "
          "try { $s = $w.CreateShortcut([string]$i.lnk); $s.TargetPath = [string]$i.target; "
          "$s.Description = 'Duplicate removed by Share Space Saver - this opens the copy that was kept'; "
          "$s.Save() } catch { Write-Output ('ERR ' + $i.lnk + ': ' + $_) } }")
    try:
        subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-Command", ps],
                       capture_output=True, timeout=600,
                       creationflags=getattr(subprocess, "CREATE_NO_WINDOW", 0))
    except Exception:
        pass
    finally:
        try:
            os.remove(tmp)
        except OSError:
            pass
    return {a for a, _ in pairs if os.path.exists(a)}


def remove_duplicates(jobs: list, action: str, quarantine_root: str, scan_root: str, dry_run: bool,
                      cancel=None, progress=None) -> tuple:
    """Returns (results, manifest_path)."""
    prog = progress or (lambda *a: None)
    stamp = time.strftime("%Y%m%d_%H%M%S")
    results: list[RemovalResult] = []
    manifest = ""
    mf = writer = None
    if not dry_run:
        if action == "delete":
            manifest = os.path.join(engine.reports_dir(), f"deleted_duplicates_{stamp}.csv")
            run_dir = ""
        else:
            run_dir = os.path.join(quarantine_root, f"Share Space Saver {stamp}")
            os.makedirs(run_dir, exist_ok=True)
            manifest = os.path.join(run_dir, "manifest.csv")
        mf = open(manifest, "w", newline="", encoding="utf-8-sig")
        writer = csv.DictWriter(mf, fieldnames=MANIFEST_FIELDS)
        writer.writeheader()
        mf.flush()

    rows, links = [], []
    try:
        for i, j in enumerate(jobs, 1):
            if cancel is not None and cancel.is_set():
                break
            prog(i, len(jobs), j.path)
            r = RemovalResult(path=j.path, status="", size=j.size)
            try:
                st = os.stat(j.path)
            except OSError:
                r.status, r.detail = "Skipped", "file no longer exists"
                results.append(r)
                continue
            if st.st_size != j.size or st.st_mtime_ns != j.mtime_ns:
                r.status, r.detail = "Skipped", "file changed since the scan"
                results.append(r)
                continue
            try:
                kst = os.stat(j.keeper)
            except OSError:
                r.status, r.detail = "Skipped", "the copy to keep is missing"
                results.append(r)
                continue
            if kst.st_mtime_ns != j.keeper_mtime_ns:
                r.status, r.detail = "Skipped", "the copy to keep changed since the scan"
                results.append(r)
                continue
            if os.path.normcase(j.keeper) == os.path.normcase(j.path):
                r.status, r.detail = "Skipped", "keeper and duplicate are the same file"
                results.append(r)
                continue
            if dry_run:
                r.status = "Would remove"
                r.detail = f"{ACTIONS[action].lower()}; keeping {j.keeper}"
                results.append(r)
                continue
            row = {"original_path": j.path, "kept_copy": j.keeper, "tier": TIER_LABEL.get(j.tier, j.tier),
                   "confidence": j.conf, "size": j.size,
                   "date_modified": time.strftime("%Y-%m-%d %H:%M:%S", time.localtime(j.mtime_ns / 1e9)),
                   "action": action, "when": time.strftime("%Y-%m-%d %H:%M:%S")}
            try:
                if action == "delete":
                    os.remove(j.path)
                    r.status, r.detail = "Deleted", f"kept {j.keeper}"
                else:
                    dest = _unique(os.path.join(run_dir, _rel_for_quarantine(j.path, scan_root)))
                    os.makedirs(os.path.dirname(dest), exist_ok=True)
                    shutil.move(j.path, dest)
                    r.status, r.dest, r.detail = "Quarantined", dest, f"kept {j.keeper}"
                    row["quarantine_path"] = dest
                    if action == "quarantine_link":
                        links.append((j.path + ".lnk", j.keeper))
                row["status"] = r.status
                writer.writerow(row)
                mf.flush()
                rows.append(row)
            except Exception as e:  # noqa: BLE001
                r.status, r.detail = "Error", f"{type(e).__name__}: {e}"[:200]
            results.append(r)
    finally:
        if links and not dry_run:
            made = make_shortcuts(links)
            for r in results:
                if r.path + ".lnk" in made:
                    r.detail += "; shortcut left in its place"
            # rewrite the manifest with shortcut info
            for row in rows:
                if row["original_path"] + ".lnk" in made:
                    row["shortcut"] = row["original_path"] + ".lnk"
            if mf:
                mf.seek(0)
                mf.truncate()
                writer.writeheader()
                writer.writerows(rows)
        if mf:
            mf.close()
    return results, manifest


def restore(manifest_path: str, progress=None) -> tuple:
    """Undo a quarantine run. Returns (restored, skipped, messages)."""
    prog = progress or (lambda *a: None)
    with open(manifest_path, encoding="utf-8-sig") as f:
        rows = list(csv.DictReader(f))
    restored, skipped, msgs = 0, 0, []
    for i, row in enumerate(rows, 1):
        orig, q = row.get("original_path", ""), row.get("quarantine_path", "")
        prog(i, len(rows), orig)
        if not q:
            skipped += 1
            msgs.append(f"{orig}: was deleted permanently - cannot restore")
            continue
        if not os.path.exists(q):
            skipped += 1
            msgs.append(f"{orig}: not in quarantine any more")
            continue
        lnk = row.get("shortcut") or (orig + ".lnk")
        if lnk and os.path.exists(lnk) and lnk.lower().endswith(".lnk"):
            try:
                os.remove(lnk)
            except OSError:
                pass
        if os.path.exists(orig):
            skipped += 1
            msgs.append(f"{orig}: a file already exists there - left in quarantine")
            continue
        try:
            os.makedirs(os.path.dirname(orig), exist_ok=True)
            shutil.move(q, orig)
            restored += 1
        except Exception as e:  # noqa: BLE001
            skipped += 1
            msgs.append(f"{orig}: {type(e).__name__}: {e}")
    return restored, skipped, msgs

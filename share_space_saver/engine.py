"""Share Space Saver - PDF analysis and optimisation engine (pictures: see pictures.py).

Two optimisation modes:
  lossless - structural clean-up (object streams, max Flate, unused resources)
             plus bilevel (black & white) images re-encoded as CCITT G4.
             Every G4 conversion is decoded again and compared pixel-for-pixel
             with the original; anything that does not match exactly is left alone.
  visual   - everything above, plus colour/grey images whose effective resolution
             is well above the target DPI are downsampled, and Flate/raw colour or
             grey photos are re-encoded as JPEG. Optionally, colour images that are
             really grey are stored as grey.

What is always preserved:
  * the PDF's own metadata (Info dictionary and XMP) - never touched
  * the file itself: the original is overwritten in place, so NTFS owner, ACLs,
    creation time, alternate data streams and file ID are unchanged
  * Date modified / Date accessed - restored after writing
Files that are digitally signed or encrypted are never modified.
"""
from __future__ import annotations

import csv
import io
import math
import os
import shutil
import stat
import tempfile
import threading
import time
from collections import Counter
from dataclasses import dataclass, field
from typing import Callable, Optional

import pikepdf
from pikepdf import Name, PdfImage
from PIL import Image, ImageChops

Image.MAX_IMAGE_PIXELS = None  # scanned pages can be very large

IDENT = (1.0, 0.0, 0.0, 1.0, 0.0, 0.0)
GENERIC_FILTERS = {"/FlateDecode", "/LZWDecode", "/RunLengthDecode", "/ASCII85Decode", "/ASCIIHexDecode"}
EFFICIENT_FILTERS = {"/DCTDecode", "/JPXDecode", "/JBIG2Decode", "/CCITTFaxDecode"}


class Cancelled(Exception):
    pass


# --------------------------------------------------------------------------- helpers

def human(n: float) -> str:
    n = float(n)
    for unit in ("B", "KB", "MB", "GB", "TB"):
        if abs(n) < 1024 or unit == "TB":
            return f"{n:,.0f} {unit}" if unit == "B" else f"{n:,.1f} {unit}"
        n /= 1024
    return f"{n:.1f} TB"


def _mul(m, n):
    a = m[0] * n[0] + m[1] * n[2]
    b = m[0] * n[1] + m[1] * n[3]
    c = m[2] * n[0] + m[3] * n[2]
    d = m[2] * n[1] + m[3] * n[3]
    e = m[4] * n[0] + m[5] * n[2] + n[4]
    f = m[4] * n[1] + m[5] * n[3] + n[5]
    return (a, b, c, d, e, f)


def _filters(obj) -> list[str]:
    f = obj.get("/Filter")
    if f is None:
        return []
    if isinstance(f, pikepdf.Array):
        return [str(x) for x in f]
    return [str(f)]


def _int(v, default=0) -> int:
    try:
        return int(v)
    except Exception:
        return default


def _page_resources(page_obj):
    node, depth = page_obj, 0
    while node is not None and depth < 64:
        r = node.get("/Resources")
        if r is not None:
            return r
        node = node.get("/Parent")
        depth += 1
    return None


def _walk(content, resources, ctm, dpi_map, depth, path):
    """Walk a content stream tracking the CTM; record the lowest effective DPI per image."""
    try:
        instrs = pikepdf.parse_content_stream(content)
    except Exception:
        return
    xobjs = resources.get("/XObject") if resources is not None else None
    stack = []
    for ins in instrs:
        op = str(getattr(ins, "operator", ""))
        if op == "q":
            stack.append(ctm)
        elif op == "Q":
            if stack:
                ctm = stack.pop()
        elif op == "cm":
            try:
                vals = tuple(float(v) for v in ins.operands)
                if len(vals) == 6:
                    ctm = _mul(vals, ctm)
            except Exception:
                pass
        elif op == "Do" and xobjs is not None:
            try:
                x = xobjs.get(ins.operands[0])
            except Exception:
                x = None
            if not isinstance(x, pikepdf.Stream):
                continue
            sub = x.get("/Subtype")
            if sub == Name.Image:
                w_pt, h_pt = math.hypot(ctm[0], ctm[1]), math.hypot(ctm[2], ctm[3])
                if w_pt > 0.5 and h_pt > 0.5:
                    W, H = _int(x.get("/Width")), _int(x.get("/Height"))
                    if W and H:
                        dpi = min(W / (w_pt / 72.0), H / (h_pt / 72.0))
                        key = x.objgen
                        if key != (0, 0):
                            dpi_map[key] = min(dpi_map.get(key, math.inf), dpi)
            elif sub == Name.Form and depth < 12:
                key = x.objgen
                if key in path:
                    continue
                m = x.get("/Matrix")
                try:
                    fm = tuple(float(v) for v in m) if m is not None and len(m) == 6 else IDENT
                except Exception:
                    fm = IDENT
                res = x.get("/Resources") or resources
                _walk(x, res, _mul(fm, ctm), dpi_map, depth + 1, path | {key})


def effective_dpi_map(pdf, cancel: Optional[threading.Event] = None) -> dict:
    dpi_map: dict = {}
    for page in pdf.pages:
        if cancel is not None and cancel.is_set():
            raise Cancelled()
        _walk(page, _page_resources(page.obj), IDENT, dpi_map, 0, frozenset())
    return dpi_map


def is_signed(pdf) -> bool:
    root = pdf.Root
    if root.get("/Perms") is not None:
        return True
    acro = root.get("/AcroForm")
    if acro is None:
        return False
    if _int(acro.get("/SigFlags")) & 1:
        return True
    stack = list(acro.get("/Fields") or [])
    seen = 0
    while stack and seen < 20000:
        f = stack.pop()
        seen += 1
        try:
            if f.get("/FT") == Name.Sig and f.get("/V") is not None:
                return True
            kids = f.get("/Kids")
            if kids is not None:
                stack.extend(kids)
        except Exception:
            continue
    return False


def pdfa_part(pdf) -> Optional[str]:
    try:
        meta = pdf.open_metadata(set_pikepdf_as_editor=False, update_docinfo=False)
        part = meta.get("pdfaid:part")
        return str(part) if part else None
    except Exception:
        return None


def _colorspace(obj):
    """Return ('gray'|'rgb'|None, colorspace object to keep)."""
    cs = obj.get("/ColorSpace")
    if cs is None:
        return None, None
    if isinstance(cs, pikepdf.Array) and len(cs) >= 2 and cs[0] == Name.ICCBased:
        n = _int(cs[1].get("/N"))
        return {1: "gray", 3: "rgb"}.get(n), cs
    if cs == Name.DeviceGray:
        return "gray", cs
    if cs == Name.DeviceRGB:
        return "rgb", cs
    return None, cs


# --------------------------------------------------------------------------- analysis

@dataclass
class Analysis:
    path: str
    kind: str = "pdf"                # 'pdf' or a picture format ('jpeg', 'tiff', 'png', ...)
    width: int = 0                   # pictures: pixels
    height: int = 0
    note: str = ""                   # pictures: e.g. 'quality ≈95' or 'LZW'
    size: int = 0
    mtime: float = 0.0
    pages: int = 0
    images: int = 0
    image_bytes: int = 0
    encodings: Counter = field(default_factory=Counter)
    bw_candidate_bytes: int = 0      # 1-bit images stored with Flate/LZW/none
    raw_bytes: int = 0               # images with no compression at all
    hidpi_bytes: int = 0             # 8-bit images above 450 dpi
    flate_photo_bytes: int = 0       # 8-bit grey/colour images stored with Flate
    max_dpi: float = 0.0
    signed: bool = False
    encrypted: bool = False
    pdfa: Optional[str] = None
    readonly: bool = False
    error: str = ""
    potential: str = ""
    suggestion: str = ""

    @property
    def mb_per_page(self) -> float:
        return (self.size / 1048576 / self.pages) if self.pages and self.kind == "pdf" else 0.0

    @property
    def type_label(self) -> str:
        if self.kind == "pdf":
            return "PDF"
        import pictures
        return pictures.LABEL.get(self.kind, self.kind.upper())

    @property
    def describe(self) -> str:
        """Short description for lists: '12 pages' or '4032 × 3024, quality ≈95'."""
        if self.kind == "pdf":
            return f"{self.pages} page{'s' if self.pages != 1 else ''}" if self.pages else ""
        bits = [f"{self.width} × {self.height}"] if self.width else []
        if self.pages > 1:
            bits.append(f"{self.pages} pages")
        if self.note:
            bits.append(self.note)
        return ", ".join(bits)

    @property
    def flags(self) -> str:
        f = []
        if self.signed:
            f.append("signed")
        if self.encrypted:
            f.append("encrypted")
        if self.pdfa:
            f.append(f"PDF/A-{self.pdfa}")
        if self.readonly:
            f.append("read-only")
        if self.error:
            f.append("error")
        return ", ".join(f)

    @property
    def skip_reason(self) -> str:
        if self.error:
            return "could not be read"
        if self.signed:
            return "digitally signed"
        if self.encrypted:
            return "encrypted"
        return ""


def analyse(path: str, cancel: Optional[threading.Event] = None) -> Analysis:
    a = Analysis(path=path)
    try:
        st = os.stat(path)
        a.size, a.mtime = st.st_size, st.st_mtime
        a.readonly = bool(getattr(st, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_READONLY)
        with pikepdf.open(path) as pdf:
            a.pages = len(pdf.pages)
            a.encrypted = pdf.is_encrypted
            a.signed = is_signed(pdf)
            a.pdfa = pdfa_part(pdf)
            dpi_map = effective_dpi_map(pdf, cancel)
            for obj in pdf.objects:
                if not isinstance(obj, pikepdf.Stream) or obj.get("/Subtype") != Name.Image:
                    continue
                a.images += 1
                n = _int(obj.get("/Length"))
                a.image_bytes += n
                flt = _filters(obj)
                main = flt[-1] if flt else "none"
                a.encodings[main.lstrip("/").replace("Decode", "")] += 1
                bpc = _int(obj.get("/BitsPerComponent"), 8)
                imask = bool(obj.get("/ImageMask", False))
                if not flt:
                    a.raw_bytes += n
                generic = all(f in GENERIC_FILTERS for f in flt)
                if bpc == 1 and not imask and generic:
                    a.bw_candidate_bytes += n
                dpi = dpi_map.get(obj.objgen)
                if dpi and dpi != math.inf:
                    a.max_dpi = max(a.max_dpi, dpi)
                    if bpc == 8 and dpi > 450 and not any(f in ("/JPXDecode", "/JBIG2Decode") for f in flt):
                        a.hidpi_bytes += n
                if bpc == 8 and generic and n > 50_000:
                    a.flate_photo_bytes += n
    except Cancelled:
        raise
    except pikepdf.PasswordError:
        a.encrypted = True
        a.error = "password protected"
    except Exception as e:  # noqa: BLE001
        a.error = f"{type(e).__name__}: {e}"[:200]
    _suggest(a)
    return a


def _suggest(a: Analysis):
    if a.skip_reason:
        a.potential, a.suggestion = "-", f"Skip ({a.skip_reason})"
        return
    size = max(a.size, 1)
    bw, raw, hi, fp = (a.bw_candidate_bytes / size, a.raw_bytes / size,
                       a.hidpi_bytes / size, a.flate_photo_bytes / size)
    if bw > 0.2 or raw > 0.2:
        a.potential, a.suggestion = "High", "Lossless"
    elif hi > 0.2 or fp > 0.3:
        a.potential, a.suggestion = ("High" if (hi + fp) > 0.5 else "Medium"), "Visually lossless"
    elif bw > 0.05 or raw > 0.05 or hi > 0.05 or fp > 0.1:
        a.potential, a.suggestion = "Medium", "Visually lossless" if (hi + fp) > (bw + raw) else "Lossless"
    else:
        a.potential, a.suggestion = "Low", "Lossless"


# --------------------------------------------------------------------------- image re-encoding

@dataclass
class Options:
    mode: str = "lossless"            # 'lossless' | 'visual'
    target_dpi: int = 300
    downsample_above: float = 1.5     # downsample only if dpi > target * this
    jpeg_quality: int = 85
    gray_detect: bool = True
    min_saving_pct: float = 5.0
    dry_run: bool = True
    backup_dir: str = ""
    scan_root: str = ""
    skip_pdfa: bool = False
    work_dir: str = ""
    pic_max_px: int = 0               # pictures: scale down if the long side is above this (0 = never)


def _bits(im: Image.Image) -> bytes:
    return im.convert("L").tobytes()


def _encode_g4(im: Image.Image) -> Optional[bytes]:
    im = im.convert("1")
    buf = io.BytesIO()
    im.save(buf, format="TIFF", compression="group4", tiffinfo={278: im.height})
    data = buf.getvalue()
    with Image.open(io.BytesIO(data)) as t:
        offs, cnts = t.tag_v2.get(273), t.tag_v2.get(279)
    if not offs or len(offs) != 1:
        return None
    return data[offs[0]:offs[0] + cnts[0]]


def _decode_scratch(data: bytes, d: dict) -> Image.Image:
    scratch = pikepdf.new()
    s = pikepdf.Stream(scratch, data)
    for k, v in d.items():
        s[k] = v
    return PdfImage(s).as_pil_image()


def _try_g4(obj, orig_img: Image.Image) -> Optional[tuple]:
    data = _encode_g4(orig_img)
    if data is None:
        return None
    w, h = orig_img.size
    want = _bits(orig_img)
    for black_is_1 in (True, False):
        parms = pikepdf.Dictionary(K=-1, Columns=w, Rows=h, BlackIs1=black_is_1)
        try:
            img = _decode_scratch(data, {
                "/Type": Name.XObject, "/Subtype": Name.Image, "/Width": w, "/Height": h,
                "/BitsPerComponent": 1, "/ColorSpace": Name.DeviceGray,
                "/Filter": Name.CCITTFaxDecode, "/DecodeParms": parms})
            if img.size == (w, h) and _bits(img) == want:
                return data, black_is_1
        except Exception:
            continue
    return None


def _is_near_gray(im: Image.Image, tol: int = 40, max_frac: float = 0.0005) -> bool:
    r, g, b = im.split()
    m = ImageChops.lighter(ImageChops.lighter(ImageChops.difference(r, g),
                                              ImageChops.difference(g, b)),
                           ImageChops.difference(r, b))
    hist = m.histogram()
    over = sum(hist[tol + 1:])
    return over <= max_frac * im.width * im.height


def optimise_images(pdf, opts: Options, dpi_map: dict, cancel=None, progress=None) -> Counter:
    stats = Counter()
    # images referenced as soft masks / masks of other images are left alone
    mask_keys = set()
    images = []
    for obj in pdf.objects:
        if isinstance(obj, pikepdf.Stream) and obj.get("/Subtype") == Name.Image:
            images.append(obj)
            for k in ("/SMask", "/Mask"):
                m = obj.get(k)
                if isinstance(m, pikepdf.Stream):
                    mask_keys.add(m.objgen)

    total = len(images)
    for i, obj in enumerate(images, 1):
        if cancel is not None and cancel.is_set():
            raise Cancelled()
        if progress and (i == 1 or i % 5 == 0 or i == total):
            progress(f"image {i}/{total}")
        try:
            _optimise_one(obj, opts, dpi_map, mask_keys, stats)
        except Cancelled:
            raise
        except Exception:
            stats["image_errors"] += 1
    return stats


def _optimise_one(obj, opts: Options, dpi_map, mask_keys, stats):
    if obj.objgen in mask_keys or obj.get("/SMask") is not None or obj.get("/Mask") is not None:
        return
    if bool(obj.get("/ImageMask", False)) or obj.get("/Decode") is not None:
        return
    flt = _filters(obj)
    bpc = _int(obj.get("/BitsPerComponent"), 8)
    kind, cs = _colorspace(obj)
    if kind is None:
        return
    old_len = len(obj.read_raw_bytes())

    # ---- bilevel: lossless CCITT G4 (both modes) -------------------------------
    if bpc == 1:
        if kind != "gray" or not all(f in GENERIC_FILTERS for f in flt):
            return
        img = PdfImage(obj).as_pil_image()
        res = _try_g4(obj, img)
        if res is None:
            stats["g4_rejected"] += 1
            return
        data, black_is_1 = res
        if len(data) < old_len * 0.95:
            w, h = img.size
            obj.write(data, filter=Name.CCITTFaxDecode,
                      decode_parms=pikepdf.Dictionary(K=-1, Columns=w, Rows=h, BlackIs1=black_is_1))
            obj.ColorSpace = Name.DeviceGray
            stats["g4"] += 1
            stats["image_bytes_saved"] += old_len - len(data)
        return

    if opts.mode != "visual" or bpc != 8:
        return
    if any(f in ("/JPXDecode", "/JBIG2Decode", "/CCITTFaxDecode") for f in flt):
        return
    is_dct = "/DCTDecode" in flt
    if is_dct and len(flt) > 1:
        return

    dpi = dpi_map.get(obj.objgen)
    scale = 1.0
    if dpi and dpi != math.inf and dpi > opts.target_dpi * opts.downsample_above:
        scale = opts.target_dpi / dpi
    if is_dct and scale == 1.0:
        return  # never re-encode a JPEG unless it is also being downsampled
    if old_len < 20_000 and scale == 1.0:
        return  # small images: not worth it

    img = PdfImage(obj).as_pil_image()
    if img.mode not in ("L", "RGB"):
        return
    if (kind == "gray") != (img.mode == "L"):
        return
    new_cs = cs
    to_gray = False
    if img.mode == "RGB" and opts.gray_detect and _is_near_gray(img):
        img = img.convert("L")
        new_cs = Name.DeviceGray
        to_gray = True
    if scale < 1.0:
        nw, nh = max(1, round(img.width * scale)), max(1, round(img.height * scale))
        img = img.resize((nw, nh), Image.LANCZOS)
    buf = io.BytesIO()
    img.save(buf, format="JPEG", quality=opts.jpeg_quality, optimize=True,
             subsampling=0 if opts.jpeg_quality >= 90 else 2)
    data = buf.getvalue()
    if len(data) >= old_len * 0.9:
        return
    obj.write(data, filter=Name.DCTDecode)
    obj.Width, obj.Height = img.width, img.height
    obj.BitsPerComponent = 8
    obj.ColorSpace = new_cs
    stats["jpeg"] += 1
    if scale < 1.0:
        stats["downsampled"] += 1
    if to_gray:
        stats["to_gray"] += 1
    stats["image_bytes_saved"] += old_len - len(data)


# --------------------------------------------------------------------------- per-file processing

@dataclass
class Result:
    path: str
    status: str = ""
    original: int = 0
    new: int = 0
    detail: str = ""
    finished: str = ""

    @property
    def saved(self) -> int:
        return self.original - self.new if self.new else 0

    @property
    def saved_pct(self) -> float:
        return 100.0 * self.saved / self.original if self.original else 0.0


def _overwrite_in_place(dst: str, src: str):
    with open(src, "rb") as fi, open(dst, "r+b") as fo:
        shutil.copyfileobj(fi, fo, 8 * 1024 * 1024)
        fo.truncate()
        fo.flush()
        os.fsync(fo.fileno())


def commit(path: str, st, orig_copy: str, new_copy: str, r: Result, opts: Options, prog) -> Result:
    """Common last step for every file type: threshold, preview, safety checks, backup, replace in place."""
    r.new = os.path.getsize(new_copy)
    if r.saved_pct < opts.min_saving_pct:
        r.status = "No change"
        r.detail = f"saving {r.saved_pct:.1f}% below {opts.min_saving_pct:g}% threshold; " + r.detail
        r.new = r.original
        return r
    if opts.dry_run:
        r.status = "Dry run"
        return r

    # make sure nobody changed the file while we worked on it
    st2 = os.stat(path)
    if st2.st_size != st.st_size or st2.st_mtime_ns != st.st_mtime_ns:
        r.status, r.detail, r.new = "Skipped", "file changed while being processed", 0
        return r

    if opts.backup_dir:
        prog("backing up original")
        rel = os.path.relpath(path, opts.scan_root) if opts.scan_root else os.path.basename(path)
        if rel.startswith(".."):
            rel = os.path.basename(path)
        bpath = os.path.join(opts.backup_dir, rel)
        os.makedirs(os.path.dirname(bpath), exist_ok=True)
        shutil.copy2(orig_copy, bpath)
        os.utime(bpath, ns=(st.st_atime_ns, st.st_mtime_ns))

    prog("replacing original")
    try:
        _overwrite_in_place(path, new_copy)
    except Exception:
        try:
            _overwrite_in_place(path, orig_copy)
        finally:
            os.utime(path, ns=(st.st_atime_ns, st.st_mtime_ns))
        raise
    os.utime(path, ns=(st.st_atime_ns, st.st_mtime_ns))
    st3 = os.stat(path)
    r.new = st3.st_size
    if abs(st3.st_mtime_ns - st.st_mtime_ns) > 2_000_000_000:
        r.detail += "; WARNING: could not restore Date modified"
    r.status = "Saved"
    return r


def process_file(path: str, opts: Options, cancel=None, progress=None) -> Result:
    if not path.lower().endswith(".pdf"):
        import pictures
        return pictures.process_image(path, opts, cancel, progress)
    r = Result(path=path)
    prog = progress or (lambda s: None)
    try:
        st = os.stat(path)
    except OSError as e:
        r.status, r.detail = "Error", str(e)
        return r
    r.original = st.st_size
    if getattr(st, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_READONLY:
        r.status, r.detail = "Skipped", "read-only file"
        return r

    work = tempfile.mkdtemp(prefix="pdfsaver_", dir=opts.work_dir or None)
    orig_copy = os.path.join(work, "original.pdf")
    new_copy = os.path.join(work, "optimised.pdf")
    try:
        prog("copying to local temp")
        shutil.copyfile(path, orig_copy)

        with pikepdf.open(orig_copy) as pdf:
            if pdf.is_encrypted:
                r.status, r.detail = "Skipped", "encrypted"
                return r
            if is_signed(pdf):
                r.status, r.detail = "Skipped", "digitally signed - rewriting would invalidate the signature"
                return r
            part = pdfa_part(pdf)
            if part and opts.skip_pdfa:
                r.status, r.detail = "Skipped", f"PDF/A-{part}"
                return r
            n_pages = len(pdf.pages)
            boxes = [tuple(float(v) for v in p.mediabox) for p in pdf.pages]

            prog("measuring image resolution")
            dpi_map = effective_dpi_map(pdf, cancel) if opts.mode == "visual" else {}
            prog("re-encoding images")
            stats = optimise_images(pdf, opts, dpi_map, cancel, prog)
            try:
                pdf.remove_unreferenced_resources()
            except Exception:
                pass

            prog("writing optimised copy")
            pikepdf.settings.set_flate_compression_level(9)
            osm = (pikepdf.ObjectStreamMode.preserve if part == "1"
                   else pikepdf.ObjectStreamMode.generate)
            pdf.save(new_copy, compress_streams=True, recompress_flate=True,
                     object_stream_mode=osm, fix_metadata_version=False)

        prog("verifying")
        with pikepdf.open(new_copy) as chk:
            if len(chk.pages) != n_pages:
                raise RuntimeError("verification failed: page count changed")
            if [tuple(float(v) for v in p.mediabox) for p in chk.pages] != boxes:
                raise RuntimeError("verification failed: page sizes changed")
            problems = chk.check_pdf_syntax()
        if problems:
            with pikepdf.open(orig_copy) as o:
                if len(problems) > len(o.check_pdf_syntax()):
                    raise RuntimeError("verification failed: " + "; ".join(map(str, problems[:3])))

        parts = []
        if stats.get("g4"):
            parts.append(f"{stats['g4']} B/W->G4")
        if stats.get("jpeg"):
            parts.append(f"{stats['jpeg']} ->JPEG")
        if stats.get("downsampled"):
            parts.append(f"{stats['downsampled']} downsampled")
        if stats.get("to_gray"):
            parts.append(f"{stats['to_gray']} colour->grey")
        if stats.get("image_errors"):
            parts.append(f"{stats['image_errors']} images left as-is")
        r.detail = ", ".join(parts) or "structure only"
        return commit(path, st, orig_copy, new_copy, r, opts, prog)
    except Cancelled:
        r.status, r.new = "Cancelled", 0
        return r
    except Exception as e:  # noqa: BLE001
        r.status, r.detail, r.new = "Error", f"{type(e).__name__}: {e}"[:300], 0
        return r
    finally:
        r.finished = time.strftime("%Y-%m-%d %H:%M:%S")
        shutil.rmtree(work, ignore_errors=True)


# --------------------------------------------------------------------------- discovery & reporting

QUARANTINE_PREFIXES = ("Share Space Saver 20", "PDF Space Saver 20", "Share Space Saver quarantine")   # run folders made by this app (old name too)
TYPES = ("pdf", "pictures", "office")


def wanted(name: str, types=("pdf",)) -> bool:
    """Is this file name one of the selected types?"""
    import office
    import pictures
    if "office" in types and office.kind_of(name):
        return True
    k = pictures.kind_of(name)
    return (k == "pdf" and "pdf" in types) or (bool(k) and k != "pdf" and "pictures" in types)


def suggested_quarantine(scan_root: str) -> str:
    """A quarantine folder on the same share (a move, not a copy over the network): next to the scanned
    folder, or inside it when that is the share root - named so scans skip it."""
    root = os.path.abspath(scan_root).rstrip("\\/")
    parent = os.path.dirname(root)
    drive_or_share = os.path.splitdrive(root)[0]
    if parent and parent.rstrip("\\/") != drive_or_share.rstrip("\\/") and os.path.isdir(parent) \
            and os.access(parent, os.W_OK):
        return os.path.join(parent, f"Share Space Saver quarantine - {os.path.basename(root)}")
    return os.path.join(os.path.abspath(scan_root), "Share Space Saver quarantine")


_LINK_TAGS = (0xA0000003, 0xA000000C)   # junction (mount point), symbolic link


def is_folder_link(e) -> bool:
    """A junction or symbolic link to a folder. Copied user profiles have junctions such as
    'Application Data' that point back at their own parent folder: following them lists the same
    files again and again, and makes the same file look like its own duplicate. OneDrive and other
    cloud placeholders are reparse points too, but not links, so they are still scanned."""
    try:
        if e.is_symlink() or e.is_junction():
            return True
        st = e.stat(follow_symlinks=False)
        return bool(getattr(st, "st_file_attributes", 0) & 0x400) and getattr(st, "st_reparse_tag", 0) in _LINK_TAGS
    except OSError:
        return False


def find_files(root: str, recurse: bool, min_bytes: int, cancel=None, exclude=(), types=("pdf",), links=None):
    """Yield paths of the selected types under root. `exclude`: folders to skip (e.g. backup/quarantine).
    Folder links (junctions, symbolic links) are never followed; their paths are appended to `links`."""
    skip = {os.path.normcase(os.path.abspath(x)) for x in exclude if x}
    seen = set()                 # (device, folder id): a loop the link check can't see is still caught
    stack = [root]
    while stack:
        d = stack.pop()
        if cancel is not None and cancel.is_set():
            return
        try:
            st = os.stat(d)
            if st.st_ino:
                key = (st.st_dev, st.st_ino)
                if key in seen:
                    continue
                seen.add(key)
        except OSError:
            pass
        try:
            with os.scandir(d) as it:
                for e in it:
                    try:
                        if e.is_dir(follow_symlinks=False):
                            if is_folder_link(e):
                                if links is not None:
                                    links.append(e.path)
                                continue
                            if recurse and os.path.normcase(os.path.abspath(e.path)) not in skip \
                                    and not e.name.startswith(QUARANTINE_PREFIXES):
                                stack.append(e.path)
                        elif wanted(e.name, types) and e.is_file(follow_symlinks=False):
                            if e.stat().st_size >= min_bytes:
                                yield e.path
                    except OSError:
                        continue
        except OSError:
            continue


def find_pdfs(root: str, recurse: bool, min_bytes: int, cancel=None, exclude=()):
    return find_files(root, recurse, min_bytes, cancel, exclude, ("pdf",))


def app_dir() -> str:
    import sys
    if getattr(sys, "frozen", False):
        return os.path.dirname(sys.executable)
    return os.path.dirname(os.path.abspath(__file__))


def reports_dir() -> str:
    """'reports' next to the exe, or Documents\\Share Space Saver reports if that is not writable."""
    for base in (os.path.join(app_dir(), "reports"),
                 os.path.join(os.path.expanduser("~"), "Documents", "Share Space Saver reports")):
        try:
            os.makedirs(base, exist_ok=True)
            probe = os.path.join(base, ".write_test")
            with open(probe, "w") as f:
                f.write("x")
            os.remove(probe)
            return base
        except OSError:
            continue
    return tempfile.gettempdir()


REPORT_FIELDS = ["path", "type", "pages", "flags", "suggestion", "status", "original_bytes",
                 "new_bytes", "saved_bytes", "saved_pct", "detail", "finished"]


def write_report(csv_path: str, rows: list[dict]):
    with open(csv_path, "w", newline="", encoding="utf-8-sig") as f:
        w = csv.DictWriter(f, fieldnames=REPORT_FIELDS, extrasaction="ignore")
        w.writeheader()
        w.writerows(rows)

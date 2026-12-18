"""Share Space Saver - pictures: analysis, safe shrinking and pixel fingerprints.

Files are never converted to another format, so names, extensions and links stay valid.

  JPEG  lossless - the compressed data is re-packed more efficiently (mozjpeg: optimal
                   Huffman tables, progressive). The image data itself is untouched, so the
                   decoded pixels are bit-for-bit identical; that is checked for every file.
        visual   - (opt-in) re-saved at the chosen JPEG quality, but only when the photo was
                   saved at a clearly higher quality; refused if the result differs visibly.
  TIFF  lossless - uncompressed, LZW or PackBits pages re-saved with Deflate (black & white
                   pages with CCITT G4). Every page is decoded again and compared pixel for
                   pixel, and every tag except the ones describing how pixels are stored must
                   come back unchanged.
  PNG   lossless - the image data is recompressed harder; all other chunks are copied
                   byte for byte. Pixels are compared.
  HEIC, BMP, GIF, WebP and camera RAW files are only checked for duplicates.

Optional resolution cap (opts.pic_max_px, off unless chosen): JPEG, TIFF and PNG pictures
whose long side is above the cap are scaled down to it, keeping the aspect ratio. This
changes the pixels (that is the point), so it is only done when asked for, in either mode.
JPEGs are re-saved at their own quality (no higher than the target quality in visually
lossless mode); TIFF and PNG stay losslessly compressed. Metadata is still copied byte
for byte - including the stored DPI, so a picture's printed size at that DPI gets smaller.
Black-and-white (1-bit) scans and palette PNGs are never scaled: it would ruin text.

Metadata is copied byte for byte: EXIF (date taken, camera, GPS, orientation), XMP, IPTC,
colour profiles and comments. Date modified is restored and the file is overwritten in
place, so owner, permissions and creation time are unchanged - exactly as for PDFs.
"""
from __future__ import annotations

import hashlib
import io
import os
import shutil
import stat
import struct
import tempfile
import time
import zlib

from PIL import Image, ImageChops, ImageFilter, ImageOps, JpegImagePlugin, TiffImagePlugin

import engine

try:
    import pillow_heif
    pillow_heif.register_heif_opener()
except Exception:  # pragma: no cover
    pillow_heif = None
try:
    import mozjpeg_lossless_optimization as mozjpeg
except Exception:  # pragma: no cover
    mozjpeg = None

Image.MAX_IMAGE_PIXELS = None

FORMATS = {
    ".jpg": "jpeg", ".jpeg": "jpeg", ".jpe": "jpeg", ".jfif": "jpeg",
    ".tif": "tiff", ".tiff": "tiff",
    ".png": "png",
    ".heic": "heic", ".heif": "heic", ".hif": "heic",
    ".bmp": "bmp", ".gif": "gif", ".webp": "webp",
}
RAW_EXT = {".cr2", ".cr3", ".crw", ".nef", ".nrw", ".arw", ".srf", ".sr2", ".dng", ".orf", ".rw2", ".raf",
           ".srw", ".pef", ".x3f", ".3fr", ".iiq", ".rwl", ".mos", ".erf", ".kdc"}
SHRINKABLE = {"jpeg", "tiff", "png"}
LABEL = {"pdf": "PDF", "jpeg": "JPEG", "tiff": "TIFF", "png": "PNG", "heic": "HEIC", "bmp": "BMP",
         "gif": "GIF", "webp": "WebP", "raw": "RAW"}


def kind_of(path: str) -> str:
    """'pdf', a picture format ('jpeg', 'tiff', ...), 'raw', or '' for anything else."""
    ext = os.path.splitext(path)[1].lower()
    if ext == ".pdf":
        return "pdf"
    if ext in RAW_EXT:
        return "raw"
    return FORMATS.get(ext, "")


def is_picture(path: str) -> bool:
    k = kind_of(path)
    return bool(k) and k != "pdf"


def can_shrink(path: str) -> bool:
    return kind_of(path) in SHRINKABLE


# =========================================================================== JPEG helpers

_STD_LUMA = [16, 11, 10, 16, 24, 40, 51, 61, 12, 12, 14, 19, 26, 58, 60, 55, 14, 13, 16, 24, 40, 57, 69, 56,
             14, 17, 22, 29, 51, 87, 80, 62, 18, 22, 37, 56, 68, 109, 103, 77, 24, 35, 55, 64, 81, 104, 113, 92,
             49, 64, 78, 87, 103, 121, 120, 101, 72, 92, 95, 98, 112, 100, 103, 99]


def jpeg_quality(im: Image.Image) -> int:
    """Estimate the IJG quality (1-100) a JPEG was saved at, from its luminance table."""
    try:
        q = im.quantization or {}
        t = list(q.get(0) or next(iter(q.values())))
    except Exception:
        return 0
    have = sum(t)
    best, best_d = 0, None
    for quality in range(1, 101):
        scale = 5000 / quality if quality < 50 else 200 - 2 * quality
        want = sum(min(max((v * scale + 50) // 100, 1), 255) for v in _STD_LUMA)
        d = abs(want - have)
        if best_d is None or d < best_d:
            best, best_d = quality, d
    return best


_META = set(range(0xE0, 0xF0)) - {0xEE} | {0xFE}     # APP0-APP15 except Adobe APP14, plus comments


def _jpeg_segments(data: bytes):
    """Header segments before the image data: [(marker, raw bytes)], and the offset where the rest starts."""
    if data[:2] != b"\xff\xd8":
        raise ValueError("not a JPEG")
    pos, segs = 2, []
    while pos + 4 <= len(data):
        if data[pos] != 0xFF:
            raise ValueError("bad JPEG marker")
        marker = data[pos + 1]
        if marker == 0xFF:                 # fill byte
            pos += 1
            continue
        if marker == 0xDA:                 # start of scan: everything after this is image data
            return segs, pos
        length = struct.unpack(">H", data[pos + 2:pos + 4])[0]
        segs.append((marker, data[pos:pos + 2 + length]))
        pos += 2 + length
    raise ValueError("truncated JPEG")


def _jpeg_meta(data: bytes) -> list:
    return [raw for m, raw in _jpeg_segments(data)[0] if m in _META]


def splice_jpeg_metadata(orig: bytes, new: bytes) -> bytes:
    """`new`'s image data with exactly `orig`'s metadata segments, in their original order."""
    meta = _jpeg_meta(orig)
    segs, rest = _jpeg_segments(new)
    codec = [raw for m, raw in segs if m not in _META]
    return b"\xff\xd8" + b"".join(meta) + b"".join(codec) + new[rest:]


def _pixels(data: bytes) -> list:
    """(mode, size, pixel bytes) for every page/frame."""
    out = []
    with Image.open(io.BytesIO(data)) as im:
        for i in range(getattr(im, "n_frames", 1)):
            im.seek(i)
            im.load()
            out.append((im.mode, im.size, im.tobytes()))
    return out


def _psnr(a: Image.Image, b: Image.Image) -> float:
    d = ImageChops.difference(a, b).convert("L") if a.mode != "L" else ImageChops.difference(a, b)
    h = d.histogram()
    n = sum(h) or 1
    mse = sum(i * i * c for i, c in enumerate(h)) / n
    if mse == 0:
        return 99.0
    import math
    return 10 * math.log10(255 * 255 / mse)


def _jpeg_lossless(data: bytes):
    if mozjpeg is None:
        return None, "JPEG optimiser not available"
    out = mozjpeg.optimize(data, copy=mozjpeg.COPY_MARKERS.ALL)
    out = splice_jpeg_metadata(data, out)
    if _jpeg_meta(out) != _jpeg_meta(data):
        raise RuntimeError("verification failed: metadata changed")
    if _pixels(out) != _pixels(data):
        raise RuntimeError("verification failed: pixels changed")
    return out, "re-packed losslessly (pixels identical)"


def _jpeg_visual(data: bytes, opts):
    with Image.open(io.BytesIO(data)) as im:
        q = jpeg_quality(im)
        if im.mode not in ("L", "RGB"):
            return None, f"{im.mode} JPEG"
        if q < opts.jpeg_quality + 5:
            return None, f"already saved at about quality {q}"
        sub = JpegImagePlugin.get_sampling(im)
        im.load()
        buf = io.BytesIO()
        im.save(buf, "JPEG", quality=opts.jpeg_quality, optimize=True, progressive=True,
                subsampling=sub if sub in (0, 1, 2) else 2)
        out = splice_jpeg_metadata(data, buf.getvalue())
        with Image.open(io.BytesIO(out)) as chk:
            chk.load()
            if chk.size != im.size or chk.mode != im.mode:
                raise RuntimeError("verification failed: picture size changed")
            p = _psnr(im, chk)
        if p < 34:
            return None, f"re-saving would change it visibly ({p:.0f} dB)"
    if _jpeg_meta(out) != _jpeg_meta(data):
        raise RuntimeError("verification failed: metadata changed")
    return out, f"re-saved at quality {opts.jpeg_quality} (was about {q})"


# =========================================================================== PNG helpers

def _png_chunks(data: bytes) -> list:
    if data[:8] != b"\x89PNG\r\n\x1a\n":
        raise ValueError("not a PNG")
    pos, out = 8, []
    while pos + 12 <= len(data):
        n = struct.unpack(">I", data[pos:pos + 4])[0]
        typ = data[pos + 4:pos + 8]
        out.append((typ, data[pos + 8:pos + 8 + n], data[pos:pos + 12 + n]))
        pos += 12 + n
        if typ == b"IEND":
            break
    return out


def _png_chunk(typ: bytes, body: bytes) -> bytes:
    return struct.pack(">I", len(body)) + typ + body + struct.pack(">I", zlib.crc32(typ + body) & 0xFFFFFFFF)


def png_level(data: bytes) -> int:
    """zlib compression level hint (0 fastest - 3 maximum) of the image data."""
    for typ, body, _ in _png_chunks(data):
        if typ == b"IDAT" and len(body) >= 2:
            return body[1] >> 6
    return 3


def _png_lossless(data: bytes):
    chunks = _png_chunks(data)
    types = {c[0] for c in chunks}
    if types & {b"acTL", b"fdAT", b"CgBI"}:
        return None, "animated PNG"
    ihdr = next(b for t, b, _ in chunks if t == b"IHDR")
    idat = b"".join(b for t, b, _ in chunks if t == b"IDAT")
    raw = zlib.decompress(idat)
    cands = []
    c = zlib.compressobj(9, zlib.DEFLATED, 15, 9)
    cands.append(c.compress(raw) + c.flush())
    try:  # let Pillow choose new row filters too; only usable if it keeps the same pixel format
        with Image.open(io.BytesIO(data)) as im:
            im.load()
            for kw in (dict(optimize=True), dict(compress_level=9)):
                buf = io.BytesIO()
                im.save(buf, "PNG", **kw)
                ch = _png_chunks(buf.getvalue())
                if next(b for t, b, _ in ch if t == b"IHDR") == ihdr:
                    cands.append(b"".join(b for t, b, _ in ch if t == b"IDAT"))
    except Exception:
        pass
    best = min(cands, key=len)
    if len(best) >= len(idat):
        return None, "already compressed as tightly as possible"
    out, done = [data[:8]], False
    for t, b, rawc in chunks:
        if t == b"IDAT":
            if not done:
                out.append(_png_chunk(b"IDAT", best))
                done = True
            continue
        out.append(rawc)
    new = b"".join(out)
    if [r for t, _, r in _png_chunks(new) if t != b"IDAT"] != [r for t, _, r in chunks if t != b"IDAT"]:
        raise RuntimeError("verification failed: chunks changed")
    if _pixels(new) != _pixels(data):
        raise RuntimeError("verification failed: pixels changed")
    return new, "image data recompressed (pixels identical)"


# =========================================================================== TIFF helpers

TIFF_COMP = {1: "uncompressed", 2: "CCITT RLE", 3: "CCITT G3", 4: "CCITT G4", 5: "LZW", 6: "old JPEG",
             7: "JPEG", 8: "Deflate", 32773: "PackBits", 32946: "Deflate", 34712: "JPEG 2000", 50000: "Zstd"}
_TIFF_REDO = {1, 5, 32773}
# tags that describe how the pixels are stored - allowed to change
_TIFF_STORAGE = {256, 257, 258, 259, 262, 266, 273, 277, 278, 279, 284, 317, 322, 323, 324, 325, 338, 339}
_TIFF_SUBIFD = {330, 34665, 34853, 40965}
_TIFF_MODES = {"1", "L", "LA", "P", "RGB", "RGBA", "CMYK", "I;16", "I;16B"}


def _tiff_tags(data: bytes) -> list:
    out = []
    with Image.open(io.BytesIO(data)) as im:
        for i in range(getattr(im, "n_frames", 1)):
            im.seek(i)
            out.append({k: v for k, v in im.tag_v2.items() if k not in _TIFF_STORAGE})
    return out


def _tiff_lossless(data: bytes):
    with Image.open(io.BytesIO(data)) as im:
        n = getattr(im, "n_frames", 1)
        frames, comps = [], set()
        for i in range(n):
            im.seek(i)
            comps.add(im.tag_v2.get(259, 1))
            if set(im.tag_v2) & _TIFF_SUBIFD:
                return None, "has EXIF/GPS sub-directories"
            if im.mode not in _TIFF_MODES:
                return None, f"{im.mode} colour format"
            im.load()
            frames.append((im.copy(), {k: v for k, v in im.tag_v2.items() if k not in _TIFF_STORAGE}))
    if not comps & _TIFF_REDO:
        return None, "already compressed (" + ", ".join(sorted({TIFF_COMP.get(c, str(c)) for c in comps})) + ")"
    if any(t != frames[0][1] for _, t in frames[1:]):
        return None, "pages have different tags"
    modes = {f.mode for f, _ in frames}
    comp = "group4" if modes == {"1"} else "tiff_adobe_deflate"
    info = TiffImagePlugin.ImageFileDirectory_v2()
    for k, v in frames[0][1].items():
        info[k] = v
    buf = io.BytesIO()
    first = frames[0][0]
    first.save(buf, "TIFF", compression=comp, tiffinfo=info, save_all=n > 1,
               append_images=[f for f, _ in frames[1:]])
    new = buf.getvalue()
    if _pixels(new) != _pixels(data):
        raise RuntimeError("verification failed: pixels changed")
    if _tiff_tags(new) != _tiff_tags(data):
        return None, "tags could not be kept exactly"
    was = ", ".join(sorted({TIFF_COMP.get(c, str(c)) for c in comps}))
    return new, f"{was} -> {'CCITT G4' if comp == 'group4' else 'Deflate'} (pixels identical)"


# =========================================================================== resolution cap

_SCALE_MODES = {"L", "LA", "RGB", "RGBA", "CMYK", "I;16"}


def scaled_size(w: int, h: int, max_px: int):
    """New (w, h) with the long side at max_px and the same aspect ratio, or None if it already fits."""
    if not max_px or max(w, h) <= max_px:
        return None
    s = max_px / max(w, h)
    return max(1, round(w * s)), max(1, round(h * s))


def is_oversized(data_or_im, max_px: int) -> bool:
    """Is any page/frame's long side above max_px?"""
    im = Image.open(io.BytesIO(data_or_im)) if isinstance(data_or_im, (bytes, bytearray)) else data_or_im
    try:
        for i in range(getattr(im, "n_frames", 1)):
            im.seek(i)
            if scaled_size(*im.size, max_px):
                return True
        return False
    finally:
        if im is not data_or_im:
            im.close()
        else:
            im.seek(0)


def scale_block(path_or_im, k: str, max_px: int) -> str:
    """Why this picture can't be scaled down ('' if it can)."""
    im = path_or_im
    if k not in SHRINKABLE:
        return f"{LABEL.get(k, k)} files are only checked for duplicates"
    if im.mode not in _SCALE_MODES:
        return "black & white scan - scaling would spoil the text" if im.mode == "1" else f"{im.mode} colour format"
    if k == "jpeg" and im.mode not in ("L", "RGB", "CMYK"):
        return f"{im.mode} JPEG"
    return ""


def _resize(im: Image.Image, size) -> Image.Image:
    if im.mode == "I;16":
        return im.convert("I").resize(size, Image.LANCZOS).convert("I;16")
    return im.resize(size, Image.LANCZOS, reducing_gap=3.0)


def _scale_jpeg(data: bytes, opts):
    with Image.open(io.BytesIO(data)) as im:
        size = scaled_size(*im.size, opts.pic_max_px)
        q = jpeg_quality(im) or 90
        if opts.mode == "visual":
            q = min(q, opts.jpeg_quality)
        q = max(min(q, 95), 50)
        sub = JpegImagePlugin.get_sampling(im)
        im.load()
        small = _resize(im, size)
        buf = io.BytesIO()
        kw = dict(quality=q, optimize=True, progressive=True)
        if im.mode != "CMYK":
            kw["subsampling"] = sub if sub in (0, 1, 2) else 2
        small.save(buf, "JPEG", **kw)
        w0, h0 = im.size
    out = splice_jpeg_metadata(data, buf.getvalue())
    with Image.open(io.BytesIO(out)) as chk:
        chk.load()
        if chk.size != size:
            raise RuntimeError("verification failed: picture size")
    if _jpeg_meta(out) != _jpeg_meta(data):
        raise RuntimeError("verification failed: metadata changed")
    return out, f"scaled {w0}x{h0} -> {size[0]}x{size[1]} (quality {q})"


def _scale_tiff(data: bytes, opts):
    with Image.open(io.BytesIO(data)) as im:
        n = getattr(im, "n_frames", 1)
        frames, before = [], None
        for i in range(n):
            im.seek(i)
            if set(im.tag_v2) & _TIFF_SUBIFD:
                return None, "has EXIF/GPS sub-directories"
            why = scale_block(im, "tiff", opts.pic_max_px)
            if why:
                return None, why
            im.load()
            tags = {k: v for k, v in im.tag_v2.items() if k not in _TIFF_STORAGE}
            size = scaled_size(*im.size, opts.pic_max_px)
            before = before or im.size
            frames.append((_resize(im.copy(), size) if size else im.copy(), tags))
    if any(t != frames[0][1] for _, t in frames[1:]):
        return None, "pages have different tags"
    info = TiffImagePlugin.ImageFileDirectory_v2()
    for k, v in frames[0][1].items():
        info[k] = v
    buf = io.BytesIO()
    frames[0][0].save(buf, "TIFF", compression="tiff_adobe_deflate", tiffinfo=info, save_all=n > 1,
                      append_images=[f for f, _ in frames[1:]])
    new = buf.getvalue()
    if _tiff_tags(new) != _tiff_tags(data):
        return None, "tags could not be kept exactly"
    with Image.open(io.BytesIO(new)) as chk:
        got = chk.size
    return new, f"scaled {before[0]}x{before[1]} -> {got[0]}x{got[1]} (Deflate)"


def _scale_png(data: bytes, opts):
    chunks = _png_chunks(data)
    if {c[0] for c in chunks} & {b"acTL", b"fdAT", b"CgBI"}:
        return None, "animated PNG"
    ihdr = next(b for t, b, _ in chunks if t == b"IHDR")
    with Image.open(io.BytesIO(data)) as im:
        why = scale_block(im, "png", opts.pic_max_px)
        if why:
            return None, why
        im.load()
        size = scaled_size(*im.size, opts.pic_max_px)
        small = _resize(im, size)
        w0, h0 = im.size
    buf = io.BytesIO()
    small.save(buf, "PNG", optimize=True)
    nch = _png_chunks(buf.getvalue())
    nihdr = next(b for t, b, _ in nch if t == b"IHDR")
    if nihdr[8:10] != ihdr[8:10]:              # bit depth and colour type must stay the same
        return None, "can't keep the pixel format"
    nidat = b"".join(b for t, b, _ in nch if t == b"IDAT")
    out, done = [data[:8]], False
    for t, b, rawc in chunks:
        if t == b"IHDR":
            out.append(_png_chunk(b"IHDR", nihdr))   # new size; same bit depth and colour type (checked above)
        elif t == b"IDAT":
            if not done:
                out.append(_png_chunk(b"IDAT", nidat))
                done = True
        else:
            out.append(rawc)
    new = b"".join(out)
    keep = lambda cs: [r for t, _, r in cs if t not in (b"IHDR", b"IDAT")]  # noqa: E731
    if keep(_png_chunks(new)) != keep(chunks):
        raise RuntimeError("verification failed: chunks changed")
    with Image.open(io.BytesIO(new)) as chk:
        chk.load()
        if chk.size != size:
            raise RuntimeError("verification failed: picture size")
    return new, f"scaled {w0}x{h0} -> {size[0]}x{size[1]}"


# =========================================================================== analysis

def analyse_image(path: str, cancel=None, max_px: int = 0) -> "engine.Analysis":
    """max_px: the resolution cap, if one is set - bigger pictures are suggested for scaling down."""
    k = kind_of(path)
    a = engine.Analysis(path=path, kind=k)
    try:
        st = os.stat(path)
        a.size, a.mtime = st.st_size, st.st_mtime
        a.readonly = bool(getattr(st, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_READONLY)
        with Image.open(path) as im:
            a.width, a.height = im.size
            a.pages = getattr(im, "n_frames", 1)
            if k == "jpeg":
                q = jpeg_quality(im)
                prog = bool(im.info.get("progressive") or im.info.get("progression"))
                a.note = f"quality ≈{q}" + (", progressive" if prog else "")
                if q >= 90 and a.size >= 300_000 and im.mode in ("L", "RGB"):
                    a.potential, a.suggestion = ("High" if q >= 95 else "Medium"), "Visually lossless"
                elif not prog and a.size >= 200_000:
                    a.potential, a.suggestion = "Medium", "Lossless"
                else:
                    a.potential, a.suggestion = "Low", "Lossless"
            elif k == "tiff":
                comps = set()
                for i in range(a.pages):
                    im.seek(i)
                    comps.add(im.tag_v2.get(259, 1))
                a.note = ", ".join(sorted({TIFF_COMP.get(c, str(c)) for c in comps}))
                if 1 in comps or (comps & _TIFF_REDO and im.mode == "1"):
                    a.potential, a.suggestion = "High", "Lossless"
                elif comps & _TIFF_REDO:
                    a.potential, a.suggestion = "Medium", "Lossless"
                else:
                    a.potential, a.suggestion = "Low", "Lossless"
            elif k == "png":
                with open(path, "rb") as f:
                    head = f.read(1 << 16)
                lvl = png_level(head) if head[:8] == b"\x89PNG\r\n\x1a\n" else 3
                a.note = {0: "fast compression", 1: "light compression", 2: "normal compression"}.get(lvl, "")
                if lvl < 2 and a.size >= 200_000:
                    a.potential, a.suggestion = "Medium", "Lossless"
                else:
                    a.potential, a.suggestion = "Low", "Lossless"
            else:
                a.potential, a.suggestion = "-", "Duplicates only"
            if max_px and k in SHRINKABLE and is_oversized(im, max_px):
                im.seek(0)
                why = scale_block(im, k, max_px)
                if not why:
                    a.potential, a.suggestion = "High", f"Scale to {max_px} px"
                    a.note = (a.note + ", " if a.note else "") + "over the size cap"
                else:
                    a.note = (a.note + ", " if a.note else "") + f"too big but can't scale ({why})"
    except Exception as e:  # noqa: BLE001
        a.error = f"{type(e).__name__}: {e}"[:200]
        a.potential, a.suggestion = "-", "Skip (could not be read)"
    return a


# =========================================================================== shrinking

def process_image(path: str, opts, cancel=None, progress=None) -> "engine.Result":
    r = engine.Result(path=path)
    prog = progress or (lambda s: None)
    k = kind_of(path)
    try:
        st = os.stat(path)
    except OSError as e:
        r.status, r.detail = "Error", str(e)
        return r
    r.original = st.st_size
    if k not in SHRINKABLE:
        r.status, r.detail = "Skipped", f"{LABEL.get(k, k)} files are only checked for duplicates"
        return r
    if getattr(st, "st_file_attributes", 0) & stat.FILE_ATTRIBUTE_READONLY:
        r.status, r.detail = "Skipped", "read-only file"
        return r
    ext = os.path.splitext(path)[1]
    work = tempfile.mkdtemp(prefix="sharesaver_", dir=opts.work_dir or None)
    orig_copy = os.path.join(work, "original" + ext)
    new_copy = os.path.join(work, "optimised" + ext)
    try:
        prog("copying to local temp")
        shutil.copyfile(path, orig_copy)
        with open(orig_copy, "rb") as f:
            data = f.read()
        if cancel is not None and cancel.is_set():
            raise engine.Cancelled()
        prog("recompressing")
        new, why, scale_note = None, "", ""
        if opts.pic_max_px and is_oversized(data, opts.pic_max_px):
            prog("scaling down")
            new, why = {"jpeg": _scale_jpeg, "tiff": _scale_tiff, "png": _scale_png}[k](data, opts)
            if new is None:
                scale_note, why = f"not scaled down: {why}", ""
        if new is not None:
            pass
        elif k == "jpeg":
            if opts.mode == "visual":
                new, why = _jpeg_visual(data, opts)
            if new is None:
                note = why
                new, why = _jpeg_lossless(data)
                if note and new is not None:
                    why += f"; not re-saved: {note}"
        elif k == "tiff":
            new, why = _tiff_lossless(data)
        elif k == "png":
            new, why = _png_lossless(data)
        if scale_note:
            why = f"{why}; {scale_note}" if why else scale_note
        if new is None or len(new) >= len(data):
            r.status, r.new = "No change", r.original
            r.detail = why or "already compact"
            return r
        with open(new_copy, "wb") as f:
            f.write(new)
        r.detail = why
        return engine.commit(path, st, orig_copy, new_copy, r, opts, prog)
    except engine.Cancelled:
        r.status, r.new = "Cancelled", 0
        return r
    except Exception as e:  # noqa: BLE001
        r.status, r.detail, r.new = "Error", f"{type(e).__name__}: {e}"[:300], 0
        return r
    finally:
        r.finished = time.strftime("%Y-%m-%d %H:%M:%S")
        shutil.rmtree(work, ignore_errors=True)


# =========================================================================== fingerprints (for duplicates)

def _norm_mode(im: Image.Image) -> Image.Image:
    if im.mode in ("1", "L", "I;16", "I;16B", "I", "F"):
        return im.convert("L") if im.mode != "L" else im
    if im.mode in ("RGBA", "LA", "PA", "P", "RGBa", "La") or "transparency" in im.info:
        im = im.convert("RGBA")
        if im.getchannel("A").getextrema() == (255, 255):
            return im.convert("RGB")
        return im
    return im.convert("RGB") if im.mode != "RGB" else im


def open_oriented(path: str, frame: int = 0, draft_w: int = 0) -> Image.Image:
    """A frame of the picture as it is shown (EXIF orientation applied)."""
    im = Image.open(path)
    if frame:
        im.seek(frame)
    if draft_w and im.format == "JPEG":
        im.draft("RGB" if im.mode == "RGB" else im.mode, (draft_w, draft_w))
    try:
        out = ImageOps.exif_transpose(im) if frame == 0 else im.copy()
    except Exception:
        out = im.copy()
    if out is im:
        out = im.copy()
    im.close()
    return out


def basic_info(path: str) -> dict:
    """Cheap facts for grouping: shown size, frames, and a quick signature."""
    with Image.open(path) as im:
        w, h = im.size
        n = getattr(im, "n_frames", 1)
        try:
            if im.getexif().get(0x0112, 1) in (5, 6, 7, 8):
                w, h = h, w
        except Exception:
            pass
    quick = hashlib.sha1(f"picture|{w}x{h}|{n}".encode()).hexdigest()
    return {"width": w, "height": h, "pages": n, "quick": quick}


def pixel_hash(path: str, cancel=None) -> str:
    """Hash of what the picture shows, ignoring metadata and file format."""
    h = hashlib.sha256(b"picture")
    with Image.open(path) as im:
        n = getattr(im, "n_frames", 1)
    for i in range(n):
        if cancel is not None and cancel.is_set():
            raise engine.Cancelled()
        f = _norm_mode(open_oriented(path, i))
        h.update(f"{f.mode}{f.size}".encode())
        h.update(f.tobytes())
    return h.hexdigest()


def render_gray(path: str, frame: int, width: int) -> Image.Image:
    im = open_oriented(path, frame, draft_w=width * 2)
    if im.mode in ("RGBA", "LA", "PA", "P"):
        bg = Image.new("RGBA", im.size, (255, 255, 255, 255))
        bg.alpha_composite(im.convert("RGBA"))
        im = bg
    im = im.convert("L")
    hgt = max(1, round(im.height * width / max(im.width, 1)))
    return im.resize((width, hgt), Image.LANCZOS)


def thumbnail(path: str, box: int) -> Image.Image:
    im = open_oriented(path, 0, draft_w=box * 2)
    if im.mode not in ("RGB", "RGBA", "L"):
        im = im.convert("RGBA")
    im.thumbnail((box, box), Image.LANCZOS)
    return im

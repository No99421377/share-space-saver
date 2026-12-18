"""Share Space Saver - Word and Excel files: fingerprints for finding duplicates.

These files are never changed by the shrinking step; they are only checked for duplicates.

What can be compared
  Word .docx/.docm/.dotx/.dotm and Excel .xlsx/.xlsm/.xltx/.xltm (Office Open XML - a zip of XML parts):
    Same content   every part identical once the things that change on a plain open-and-save
                   are set aside: document properties (author, last saved by, dates, edit time,
                   company...), Word's editing-session ids, Excel's calculation chain, saved
                   window/selection state and the folder the file was last saved in.
    Same text      (when "compare how they look/read" is on) Word: identical text in the body,
                   headers, footers and notes, and identical pictures. Excel: identical sheet
                   names, cell values and formulas, and identical pictures. Formatting may differ.
  CSV: the same data once line endings, trailing spaces and the encoding are set aside.
  Word 97-2003 .doc, Excel 97-2003 .xls, .xlsb, RTF, and password-protected files (which are
  encrypted) can only be matched when byte-for-byte identical, or as a "possible" match by name.
Owner/lock files that Office leaves while a file is open (~$name.docx) are ignored.
"""
from __future__ import annotations

import hashlib
import html
import io
import os
import re
import zipfile

WORD = {".docx": "docx", ".docm": "docx", ".dotx": "docx", ".dotm": "docx", ".doc": "doc", ".dot": "doc", ".rtf": "rtf"}
EXCEL = {".xlsx": "xlsx", ".xlsm": "xlsx", ".xltx": "xlsx", ".xltm": "xlsx", ".xls": "xls", ".xlt": "xls",
         ".xlsb": "xlsb", ".csv": "csv"}
LABEL = {"docx": "Word", "doc": "Word 97-2003", "rtf": "RTF", "xlsx": "Excel", "xls": "Excel 97-2003",
         "xlsb": "Excel binary", "csv": "CSV"}
OOXML = {"docx", "xlsx"}
EXTS = tuple(sorted(set(WORD) | set(EXCEL)))
MAX_XML = 400 * 1024 * 1024        # don't read text from files that unpack to more than this
MAX_CSV = 200 * 1024 * 1024


def kind_of(path: str):
    name = os.path.basename(path)
    if name.startswith("~$"):                      # Office owner/lock file
        return None
    ext = os.path.splitext(name)[1].lower()
    return WORD.get(ext) or EXCEL.get(ext)


def family(kind: str) -> str:
    return "word" if kind in ("docx", "doc", "rtf") else "excel"


def is_office(kind) -> bool:
    return kind in LABEL


# =========================================================================== OOXML parts

_IGNORED = re.compile(r"^(docProps/|xl/calcChain\.xml$|word/people\.xml$|customXml/itemProps)", re.I)
_BINARY = re.compile(r"/(media|embeddings)/|vbaProject\.bin$|\.(png|jpe?g|gif|bmp|emf|wmf|tiff?|bin)$", re.I)

_NORM = [  # (applies to part names matching, pattern, replacement)
    (r"^\[Content_Types\]\.xml$", rb'<Override[^>]*PartName="/(docProps/|xl/calcChain\.xml|word/people\.xml)[^>]*/>', b""),
    (r"_rels/[^/]*\.rels$", rb'<Relationship[^>]*Target="[^"]*(docProps/|calcChain\.xml|people\.xml)[^"]*"[^>]*/>', b""),
    (r"^word/", rb'\s(w:rsid\w*|w14:paraId|w14:textId)="[0-9A-Fa-f]*"', b""),
    (r"^word/settings\.xml$", rb"<w:rsids>.*?</w:rsids>|<w:proofState[^>]*/>|<w:zoom[^>]*/>|<w:docVars>.*?</w:docVars>", b""),
    (r"^xl/workbook\.xml$", rb"<xr:revisionPtr[^>]*/>|<bookViews>.*?</bookViews>|<fileVersion[^>]*/>|<calcPr[^>]*/>"
                            rb"|<mc:AlternateContent[^>]*>\s*<mc:Choice Requires=\"x15ac\">\s*<x15ac:absPath[^>]*/>\s*"
                            rb"</mc:Choice>\s*</mc:AlternateContent>|<x15ac:absPath[^>]*/>", b""),
    (r"^xl/", rb'\sxr\d*:uid="\{[0-9A-Fa-f-]*\}"', b""),
    (r"^xl/worksheets/", rb"<sheetViews>.*?</sheetViews>", b""),
]
_NORM = [(re.compile(p, re.I), re.compile(rx, re.S), rep) for p, rx, rep in _NORM]


def _norm_part(name: str, data: bytes) -> bytes:
    for pat, rx, rep in _NORM:
        if pat.search(name):
            data = rx.sub(rep, data)
    return data


def _zip(path: str):
    try:
        return zipfile.ZipFile(path)
    except (zipfile.BadZipFile, OSError):
        return None          # legacy, encrypted (an OLE container) or damaged


def quick_signature(path: str, kind: str) -> str:
    """Cheap: from the zip directory only - part names, and the CRC of pictures/embedded files."""
    if kind == "csv":
        return "csv"
    if kind not in OOXML:
        return ""
    z = _zip(path)
    if z is None:
        return ""
    with z:
        parts = []
        for i in sorted(z.infolist(), key=lambda i: i.filename):
            if i.is_dir() or _IGNORED.search(i.filename):
                continue
            parts.append(i.filename + (f":{i.CRC:08x}" if _BINARY.search(i.filename) else ""))
    return kind + ":" + hashlib.sha1("|".join(parts).encode()).hexdigest()


def content_hash(path: str, kind: str, cancel=None) -> str:
    """Same content = equal hash. See the module docstring for what is set aside."""
    if kind == "csv":
        text = _csv_text(path)
        return "csv:" + hashlib.sha256(text.encode()).hexdigest() if text is not None else ""
    z = _zip(path)
    if z is None:
        return ""
    h = hashlib.sha256()
    with z:
        if sum(i.file_size for i in z.infolist()) > MAX_XML * 2:
            return ""
        for i in sorted(z.infolist(), key=lambda i: i.filename):
            if cancel is not None and cancel.is_set():
                import engine
                raise engine.Cancelled()
            if i.is_dir() or _IGNORED.search(i.filename):
                continue
            data = z.read(i)
            if not _BINARY.search(i.filename):
                data = _norm_part(i.filename, data)
            h.update(i.filename.encode() + b"\0" + str(len(data)).encode() + b"\0" + data)
    return kind + ":" + h.hexdigest()


# =========================================================================== text

_WTOK = re.compile(rb"<w:t(?:\s[^>]*)?>([^<]*)</w:t>|</w:p>|<w:tab/>|<w:br/>|<w:cr/>")


def _word_text(z) -> str:
    names = z.namelist()
    order = (["word/document.xml"] + sorted(n for n in names if re.match(r"word/(header|footer)\d*\.xml$", n))
             + [n for n in ("word/footnotes.xml", "word/endnotes.xml") if n in names])
    out = []
    for n in order:
        if n not in names:
            continue
        data = z.read(n)
        for m in _WTOK.finditer(data):
            if m.group(1) is not None:
                out.append(html.unescape(m.group(1).decode("utf-8", "replace")))
            else:
                tok = m.group(0)
                out.append("\n" if tok in (b"</w:p>", b"<w:br/>", b"<w:cr/>") else " ")
        out.append("\n\f\n")
    return "".join(out)


_CELL = re.compile(rb'<c r="([A-Z]+\d+)"([^>]*?)(?:/>|>(.*?)</c>)', re.S)
_F = re.compile(rb"<f(?:\s([^>]*))?(?:/>|>(.*?)</f>)", re.S)
_V = re.compile(rb"<v>(.*?)</v>", re.S)
_T = re.compile(rb"<t(?:\s[^>]*)?>(.*?)</t>", re.S)


def _x(b: bytes) -> str:
    return html.unescape(b.decode("utf-8", "replace"))


def _excel_text(z, display: bool = False) -> str:
    """Sheets as "## name" lines then "ref<TAB>value" lines. display=True: show formulas' last results."""
    names = set(z.namelist())
    shared = []
    if "xl/sharedStrings.xml" in names:
        data = z.read("xl/sharedStrings.xml")
        data = re.sub(rb"<rPh\b.*?</rPh>", b"", data, flags=re.S)        # phonetic hints
        for si in re.finditer(rb"<si>(.*?)</si>", data, re.S):
            shared.append("".join(_x(t) for t in _T.findall(si.group(1))))
    rels = {}
    if "xl/_rels/workbook.xml.rels" in names:
        for m in re.finditer(rb"<Relationship\b([^>]*)/>", z.read("xl/_rels/workbook.xml.rels")):
            a = dict(re.findall(rb'(\w+)="([^"]*)"', m.group(1)))
            if b"Id" in a and b"Target" in a:
                t = a[b"Target"].decode()
                rels[a[b"Id"].decode()] = t.lstrip("/") if t.startswith("/") else "xl/" + t
    out = []
    wb = z.read("xl/workbook.xml")
    for m in re.finditer(rb"<sheet\b([^>]*)/>", wb):
        a = dict(re.findall(rb'([\w:]+)="([^"]*)"', m.group(1)))
        name = _x(a.get(b"name", b""))
        target = rels.get(a.get(b"r:id", b"").decode(), "")
        out.append(f"## {name}\n")
        if target not in names:
            continue
        data = z.read(target)
        for c in _CELL.finditer(data):
            ref, attrs, body = c.group(1).decode(), c.group(2), c.group(3) or b""
            t = re.search(rb't="(\w+)"', attrs)
            t = t.group(1) if t else b"n"
            f = _F.search(body)
            if display and f is not None:
                v = _V.search(body)
                f = None if v else f            # show the result, like Excel does
                if v:
                    body = re.sub(rb"<f\b.*?(?:/>|</f>)", b"", body, flags=re.S)
            if f is not None and f.group(2):
                val = "=" + _x(f.group(2))
            elif f is not None:
                si = re.search(rb'si="(\d+)"', f.group(1) or b"")
                val = f"=~{si.group(1).decode()}" if si else "=?"
            elif t == b"s":
                v = _V.search(body)
                try:
                    val = shared[int(v.group(1))] if v else ""
                except (ValueError, IndexError):
                    val = ""
            elif t == b"inlineStr":
                val = "".join(_x(x) for x in _T.findall(body))
            else:
                v = _V.search(body)
                val = _x(v.group(1)) if v else ""
            if val != "":
                out.append(f"{ref}\t{val}\n")
    return "".join(out)


def _csv_text(path: str):
    if os.path.getsize(path) > MAX_CSV:
        return None
    raw = open(path, "rb").read()
    for enc in ("utf-16",) if raw[:2] in (b"\xff\xfe", b"\xfe\xff") else ("utf-8-sig",):
        try:
            text = raw.decode(enc)
            break
        except UnicodeDecodeError:
            continue
    else:
        text = raw.decode("cp1252", "replace")
    lines = [ln.rstrip() for ln in text.replace("\r\n", "\n").replace("\r", "\n").split("\n")]
    while lines and not lines[-1]:
        lines.pop()
    return "\n".join(lines)


def text_fingerprint(path: str, kind: str):
    """(text_hash, snippet, text_len) - text_hash also covers the pictures. ('', '', 0) if not readable."""
    if kind == "csv":
        text = _csv_text(path)
        if text is None:
            return "", "", 0
        return hashlib.sha1(text.encode()).hexdigest(), _norm(text)[:3000], len(text.strip())
    if kind not in OOXML:
        return "", "", 0
    z = _zip(path)
    if z is None:
        return "", "", 0
    with z:
        if sum(i.file_size for i in z.infolist()) > MAX_XML:
            return "", "", 0
        text = _word_text(z) if kind == "docx" else _excel_text(z)
        media = sorted(f"{i.CRC:08x}:{i.file_size}" for i in z.infolist() if re.search(r"/media/", i.filename))
    norm = _norm(text)
    h = hashlib.sha1((norm + "\0" + "|".join(media)).encode()).hexdigest()
    body = norm.replace("## ", "") if kind == "xlsx" else norm
    return h, norm[:3000], len(re.sub(r"[\W_]+", "", body))


def _norm(t: str) -> str:
    return re.sub(r"[ \t\u00a0]+", " ", re.sub(r"\n\s*\n+", "\n", t or "")).strip()


def preview_text(path: str, kind: str, limit: int = 1200) -> str:
    try:
        if kind == "csv":
            return (_csv_text(path) or "")[:limit]
        z = _zip(path)
        if z is None:
            return ""
        with z:
            t = _word_text(z) if kind == "docx" else _excel_text(z, display=True)
        return _norm(t)[:limit] if kind == "docx" else t[:limit * 3]
    except Exception:
        return ""


def thumbnail(path: str, width: int = 170):
    """A little page with the first lines of text (Word/CSV) or cells (Excel), for the review preview."""
    from PIL import Image, ImageDraw, ImageFont
    kind = kind_of(path) or "docx"
    h = int(width * 1.3)
    im = Image.new("RGB", (width, h), "white")
    d = ImageDraw.Draw(im)
    col = (43, 87, 154) if family(kind) == "word" else (33, 115, 70)
    d.rectangle((0, 0, width, 18), fill=col)
    try:
        font = ImageFont.truetype("segoeui.ttf", 9)
        bold = ImageFont.truetype("segoeuib.ttf", 10)
    except OSError:
        font = bold = ImageFont.load_default()
    d.text((6, 3), f"{LABEL.get(kind, 'Office')} ({os.path.splitext(path)[1].lower()})", fill="white", font=bold)
    text = preview_text(path, kind)
    if not text:
        msg = ("Password-protected or older format:\ncompared byte for byte only" if kind in OOXML or kind in ("doc", "xls", "xlsb")
               else "No preview")
        d.multiline_text((8, 30), msg, fill=(110, 110, 110), font=font)
        return im
    if kind in ("xlsx", "csv"):
        _draw_grid(d, text, kind, width, h, font, bold)
        return im
    y = 24
    for line in text.split("\n"):
        line = line.replace("\t", "  ").replace("## ", "▸ ")
        while line and y < h - 10:
            cut = len(line)
            while cut > 1 and d.textlength(line[:cut], font=font) > width - 12:
                cut -= 1
            if cut < len(line) and " " in line[1:cut]:
                cut = line.rindex(" ", 1, cut) + 1          # wrap at a space, not mid-word
            d.text((6, y), line[:cut].rstrip(), fill=(40, 40, 40), font=font)
            line = line[cut:]
            y += 11
        if y >= h - 10:
            break
    return im


def _col_num(letters: str) -> int:
    n = 0
    for ch in letters:
        n = n * 26 + ord(ch) - 64
    return n


def _draw_grid(d, text, kind, width, h, font, bold):
    """First sheet as a little spreadsheet: sheet tab, column letters, rows."""
    cells, sheet = {}, ""
    if kind == "csv":
        import csv
        for r, row in enumerate(csv.reader(io.StringIO(text)), 1):
            for c, val in enumerate(row, 1):
                if val:
                    cells[(r, c)] = val
            if r >= 20:
                break
    else:
        for line in text.split("\n"):
            if line.startswith("## "):
                if sheet:
                    break
                sheet = line[3:]
                continue
            ref, _, val = line.partition("\t")
            m = re.match(r"([A-Z]+)(\d+)$", ref)
            if m:
                cells[(int(m.group(2)), _col_num(m.group(1)))] = val
    grid, top, left, rh = (200, 200, 200), 34, 14, 11
    cols = max([c for _, c in cells] or [1])
    cols = min(cols, 4)
    cw = (width - left - 2) // cols
    d.rectangle((0, 20, width, top - 1), fill=(240, 240, 240))
    for c in range(cols):
        x = left + c * cw
        d.text((x + cw // 2 - 3, 21), chr(65 + c), fill=(90, 90, 90), font=font)
    rows = (h - top - 14) // rh
    for r in range(1, rows + 1):
        y = top + (r - 1) * rh
        d.text((2, y), str(r), fill=(120, 120, 120), font=font)
        d.line((left, y + rh, width, y + rh), fill=grid)
        for c in range(1, cols + 1):
            val = cells.get((r, c), "")
            x = left + (c - 1) * cw
            while val and d.textlength(val, font=font) > cw - 3:
                val = val[:-1]
            d.text((x + 2, y), val, fill=(30, 30, 30), font=font)
    for c in range(cols + 1):
        d.line((left + c * cw, top, left + c * cw, top + rows * rh), fill=grid)
    if sheet:
        tw = d.textlength(sheet, font=font) + 12
        d.rectangle((4, h - 13, 4 + tw, h - 1), fill="white", outline=grid)
        d.line((4, h - 13, 4 + tw, h - 13), fill=(33, 115, 70), width=2)
        d.text((10, h - 13), sheet, fill=(33, 115, 70), font=bold)
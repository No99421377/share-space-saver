"""Layout helpers for a window that resizes smoothly and never cuts content off.

Why this exists: the Sun Valley theme draws widgets from semi-transparent images. Windows
redraws those slowly, so every widget that STRETCHES with the window (text boxes, card panels,
the notebook, table borders, scrollbars) made each resize step take ~0.5 s. Fixed-size themed
widgets (buttons, checkboxes, spinboxes, comboboxes) are cheap and keep their look.
Here the stretching ones are replaced by flat elements (solid colour + 1 px border) that draw
instantly, and a few helpers make layouts reflow instead of clipping:
  FlowFrame   - a row of widgets that wraps onto more lines when narrow
  WrapLabel   - text that re-wraps to whatever width it is given
  ScrollFrame - a page that gets a scrollbar when the window is too short
  Pivot       - lightweight tabs (replaces ttk.Notebook)
  Card        - flat bordered panel (replaces the image-based Card.TFrame)
"""
from __future__ import annotations

import tkinter as tk
from tkinter import ttk

PALETTE = {
    "light": dict(bg="#FAFAFA", card="#FFFFFF", border="#E3E3E3", field="#FFFFFF", fborder="#D0D0D0",
                  thumb="#C2C2C2", thumb_active="#9E9E9E", fg="#1C1C1C", muted="#6B6B6B", accent="#005FB8",
                  head="#F3F3F3", disabled="#A0A0A0", disabled_bg="#C8C8C8",
                  btn=("#FDFDFD", "#D3D3D3", "#F3F3F3", "#EAEAEA"),          # normal, border, hover, pressed
                  acc=("#005FB8", "#1A6EC2", "#2C79C6", "#FFFFFF")),         # normal, hover, pressed, text
    "dark": dict(bg="#1C1C1C", card="#262626", border="#3A3A3A", field="#2B2B2B", fborder="#454545",
                 thumb="#5A5A5A", thumb_active="#7A7A7A", fg="#FFFFFF", muted="#A8A8A8", accent="#60CDFF",
                 head="#2B2B2B", disabled="#6E6E6E", disabled_bg="#3C3C3C",
                 btn=("#2D2D2D", "#3F3F3F", "#363636", "#272727"),
                 acc=("#60CDFF", "#5ABBE8", "#52A9D1", "#000000")),
}
_theme = "light"
_cards: list["Card"] = []
_canvases: list[tk.Canvas] = []


def colors() -> dict:
    return PALETTE[_theme]


def scale_of(widget) -> float:
    """1.0 at 100 % Windows scaling, 1.5 at 150 % ..."""
    try:
        return max(widget.winfo_fpixels("1i") / 96.0, 1.0)
    except tk.TclError:
        return 1.0


# ------------------------------------------------------------------ fast flat elements
def _elem(style, name, src):
    try:
        style.element_create(name, "from", "clam", src)
    except tk.TclError:
        pass  # already exists in this theme


def install(root, theme: str):
    """Call after sv_ttk.set_theme(theme). Creates the flat styles for this theme and recolours."""
    global _theme
    _theme = theme if theme in PALETTE else "light"
    c = colors()
    st = ttk.Style(root)
    _elem(st, "Fast.field", "field")
    _elem(st, "FastV.trough", "Vertical.Scrollbar.trough")
    _elem(st, "FastV.thumb", "Vertical.Scrollbar.thumb")
    _elem(st, "FastH.trough", "Horizontal.Scrollbar.trough")
    _elem(st, "FastH.thumb", "Horizontal.Scrollbar.thumb")

    # text box that stretches: flat field, accent border when focused
    st.layout("Fast.TEntry", [("Fast.field", {"sticky": "nswe", "border": "1", "children": [
        ("Entry.padding", {"sticky": "nswe", "children": [("Entry.textarea", {"sticky": "nswe"})]})]})])
    st.configure("Fast.TEntry", fieldbackground=c["field"], foreground=c["fg"], insertcolor=c["fg"],
                 bordercolor=c["fborder"], lightcolor=c["field"], darkcolor=c["field"], padding=(8, 6),
                 selectbackground=c["accent"], selectforeground="#FFFFFF" if _theme == "light" else "#000000")
    st.map("Fast.TEntry", bordercolor=[("focus", c["accent"])], lightcolor=[("focus", c["accent"])],
           darkcolor=[("focus", c["accent"])])

    # tables: flat border around the rows (headings keep the theme's look)
    st.layout("Treeview", [("Fast.field", {"sticky": "nswe", "border": "1", "children": [
        ("Treeview.padding", {"sticky": "nswe", "children": [("Treeview.treearea", {"sticky": "nswe"})]})]})])
    st.configure("Treeview", fieldbackground=c["field"], bordercolor=c["border"], lightcolor=c["field"],
                 darkcolor=c["field"], rowheight=int(28 * scale_of(root)))
    _elem(st, "Fast.hcell", "Treeheading.cell")
    st.layout("Treeview.Heading", [("Fast.hcell", {"sticky": "nswe", "children": [
        ("Treeheading.padding", {"sticky": "nswe", "children": [
            ("Treeheading.image", {"side": "right", "sticky": ""}),
            ("Treeheading.text", {"sticky": "we"})]})]})])
    st.configure("Treeview.Heading", background=c["head"], foreground=c["fg"], bordercolor=c["border"],
                 lightcolor=c["head"], darkcolor=c["border"], relief="flat", padding=(6, 5))
    st.map("Treeview.Heading", background=[("active", c["border"])], lightcolor=[("active", c["border"])])

    # slim scrollbars without arrows
    for o, t, th in (("Vertical", "FastV.trough", "FastV.thumb"), ("Horizontal", "FastH.trough", "FastH.thumb")):
        name = f"Fast.{o}.TScrollbar"
        st.layout(name, [(t, {"sticky": "ns" if o == "Vertical" else "we", "children": [
            (th, {"expand": "1", "sticky": "nswe"})]})])
        st.configure(name, troughcolor=c["bg"], background=c["thumb"], bordercolor=c["bg"],
                     lightcolor=c["thumb"], darkcolor=c["thumb"], arrowsize=int(10 * scale_of(root)),
                     gripcount=0, relief="flat")
        st.map(name, background=[("active", c["thumb_active"]), ("pressed", c["thumb_active"])],
               lightcolor=[("active", c["thumb_active"])], darkcolor=[("active", c["thumb_active"])])

    # buttons: flat fill + 1 px border (themed image buttons cost ~10 ms each to repaint whenever a
    # re-flow shifts them). Checkboxes, radios, switches, spinboxes and dropdowns keep the theme.
    _elem(st, "Fast.border", "Button.border")
    btn_layout = [("Fast.border", {"sticky": "nswe", "border": "1", "children": [
        ("Button.padding", {"sticky": "nswe", "children": [("Button.label", {"sticky": "nswe"})]})]})]
    for name in ("TButton", "Accent.TButton", "Big.Accent.TButton", "Toolbutton"):
        st.layout(name, btn_layout)
    b = c["btn"]
    st.configure("TButton", background=b[0], bordercolor=b[1], lightcolor=b[0], darkcolor=b[0],
                 foreground=c["fg"], relief="flat", padding=(12, 5), anchor="center")
    st.map("TButton", background=[("disabled", b[0]), ("pressed", b[3]), ("active", b[2])],
           lightcolor=[("disabled", b[0]), ("pressed", b[3]), ("active", b[2])],
           darkcolor=[("disabled", b[0]), ("pressed", b[3]), ("active", b[2])],
           bordercolor=[("focus", c["accent"])], foreground=[("disabled", c["disabled"])])
    a = c["acc"]
    for name in ("Accent.TButton", "Big.Accent.TButton"):
        st.configure(name, background=a[0], bordercolor=a[0], lightcolor=a[0], darkcolor=a[0],
                     foreground=a[3], relief="flat")
        st.map(name, background=[("disabled", c["disabled_bg"]), ("pressed", a[2]), ("active", a[1])],
               lightcolor=[("disabled", c["disabled_bg"]), ("pressed", a[2]), ("active", a[1])],
               darkcolor=[("disabled", c["disabled_bg"]), ("pressed", a[2]), ("active", a[1])],
               bordercolor=[("disabled", c["disabled_bg"]), ("pressed", a[2]), ("active", a[1])],
               foreground=[("disabled", c["disabled"])])
    st.configure("Toolbutton", background=c["bg"], bordercolor=c["bg"], lightcolor=c["bg"], darkcolor=c["bg"],
                 foreground=c["fg"], padding=(4, 3))
    st.map("Toolbutton", background=[("active", b[2])], bordercolor=[("active", b[2])],
           lightcolor=[("active", b[2])], darkcolor=[("active", b[2])])

    st.configure("Pivot.TLabel", font=("Segoe UI", 11), foreground=c["muted"])
    st.configure("PivotOn.TLabel", font=("Segoe UI Semibold", 11), foreground=c["fg"])
    for card in list(_cards):
        card.recolor()
    for cv in list(_canvases):
        try:
            cv.configure(bg=c["bg"])
        except tk.TclError:
            _canvases.remove(cv)


# ------------------------------------------------------------------ widgets
class Card(tk.Frame):
    """Flat panel with a 1 px border. ttk children inherit the page background, so they blend in."""

    def __init__(self, master, title="", subtitle="", padding=(18, 14), **kw):
        c = colors()
        s = scale_of(master)
        super().__init__(master, bg=c["bg"], highlightthickness=1, highlightbackground=c["border"],
                         highlightcolor=c["border"], padx=int(padding[0] * s), pady=int(padding[1] * s), **kw)
        _cards.append(self)
        self.bind("<Destroy>", lambda e: e.widget is self and self in _cards and _cards.remove(self), add="+")
        if title:
            ttk.Label(self, text=title, font=("Segoe UI Semibold", 13)).pack(anchor="w")
        if subtitle:
            WrapLabel(self, text=subtitle, foreground=colors()["muted"]).pack(fill="x", pady=(2, 8))

    def recolor(self):
        c = colors()
        try:
            self.configure(bg=c["bg"], highlightbackground=c["border"], highlightcolor=c["border"])
        except tk.TclError:
            pass


class WrapLabel(ttk.Label):
    """A label whose text re-wraps to its current width. Pack it with fill='x' (or grid sticky='ew')."""

    def __init__(self, master, **kw):
        kw.setdefault("justify", "left")
        kw.setdefault("anchor", "w")
        kw.setdefault("wraplength", 300)
        super().__init__(master, **kw)
        self.bind("<Configure>", self._rewrap, add="+")

    def _rewrap(self, e):
        w = max(e.width - 4, 60)
        if abs(int(str(self.cget("wraplength") or 0)) - w) > 3:
            self.configure(wraplength=w)


class FlowFrame(ttk.Frame):
    """Lays children out left to right and wraps to new lines when there isn't room.
    add(widget, right=False): 'right' items sit at the right end of the (last) line."""

    def __init__(self, master, gap=8, vgap=6, padding=0, **kw):
        super().__init__(master, **kw)       # padding is applied by _layout (placed children ignore ttk padding)
        s = scale_of(master)
        self.gap, self.vgap = int(gap * s), int(vgap * s)
        if not isinstance(padding, (tuple, list)):
            p = (padding,) * 4
        elif len(padding) == 2:
            p = (padding[0], padding[1], padding[0], padding[1])
        else:
            p = tuple(padding)
        self.pad = tuple(int(v * s) for v in p)   # left, top, right, bottom
        self.items: list[tuple[tk.Widget, bool, int]] = []
        self._pending = False
        self._pos: dict = {}      # widget -> (x, y) last placed, so unchanged widgets are left alone
        self.bind("<Configure>", lambda e: self._schedule(), add="+")

    def add(self, widget, right=False, space=0, after=None):
        """space: extra gap in px before this widget (unscaled). after: insert right after that item."""
        item = (widget, right, int(space * scale_of(self)))
        idx = next((k + 1 for k, i in enumerate(self.items) if i[0] is after), None)
        if idx is None:
            self.items.append(item)
        else:
            self.items.insert(idx, item)
        self._schedule()
        return widget

    def remove(self, widget):
        self.items = [i for i in self.items if i[0] is not widget]
        widget.place_forget()
        self._pos.pop(widget, None)
        self._schedule()

    def has(self, widget):
        return any(i[0] is widget for i in self.items)

    def _schedule(self):
        if not self._pending:
            self._pending = True
            self.after_idle(self._layout)

    def _put(self, w, x, y):
        if self._pos.get(w) != (x, y):
            self._pos[w] = (x, y)
            w.place(x=x, y=y)

    def _layout(self):
        self._pending = False
        pl, pt, pr, pb = self.pad
        full = self.winfo_width()
        if full <= 1:
            full = max(sum(w.winfo_reqwidth() + self.gap + sp for w, _, sp in self.items), 200) + pl + pr
        width = max(full - pl - pr, 50)
        lefts = [i for i in self.items if not i[1]]
        rights = [i for i in self.items if i[1]]

        def rows_of(items, avail):
            rows, cur, cw = [], [], 0
            for w, r, sp in items:
                need = w.winfo_reqwidth() + (self.gap + sp if cur else 0)
                if cur and cw + need > avail:
                    rows.append(cur)
                    cur, cw = [], 0
                    need = w.winfo_reqwidth()
                cur.append((w, sp))
                cw += need
            if cur:
                rows.append(cur)
            return rows

        def row_w(row):
            return sum(w.winfo_reqwidth() for w, _ in row) + sum(self.gap + sp for _, sp in row[1:])

        lrows = rows_of(lefts, width)
        rrows = rows_of(rights, width)
        placed = []   # (row_index, widget, x)
        if len(lrows) <= 1 and len(rrows) <= 1 and (row_w(lrows[0]) if lrows else 0) + \
                (row_w(rrows[0]) if rrows else 0) + (self.gap * 2 if lrows and rrows else 0) <= width:
            layout = [(lrows[0] if lrows else [], rrows[0] if rrows else [])]
        else:
            layout = [(r, []) for r in lrows]
            if rrows:
                last_l = layout[-1][0] if layout else []
                if layout and len(rrows) == 1 and row_w(last_l) + self.gap * 2 + row_w(rrows[0]) <= width:
                    layout[-1] = (last_l, rrows[0])
                else:
                    layout += [([], r) for r in rrows]
        y = pt
        for lrow, rrow in layout:
            h = max([w.winfo_reqheight() for w, _ in lrow + rrow] or [0])
            x = pl
            for k, (w, sp) in enumerate(lrow):
                if k:
                    x += self.gap + sp
                self._put(w, x, y + (h - w.winfo_reqheight()) // 2)
                x += w.winfo_reqwidth()
            x = pl + width
            for k, (w, sp) in enumerate(reversed(rrow)):
                x -= w.winfo_reqwidth()
                self._put(w, x, y + (h - w.winfo_reqheight()) // 2)
                x -= self.gap + (rrow[len(rrow) - 1 - k][1])
            y += h + self.vgap
        total = max(y - self.vgap + pb, 1)
        if int(str(self.cget("height") or 0)) != total:
            self.configure(height=total)


class ScrollFrame(ttk.Frame):
    """A frame whose content (.inner) scrolls vertically when the window is too short for it.
    The content always gets the full width, and at least the full height."""

    # Built from plain frames, not a Canvas: themed buttons inside a Canvas window repaint very slowly
    # (measured ~100 ms each per resize), so the content frame is simply slid up inside a clipping frame.

    def __init__(self, master, **kw):
        super().__init__(master, **kw)
        self.viewport = ttk.Frame(self)
        self.viewport.grid(row=0, column=0, sticky="nsew")
        self.vs = ttk.Scrollbar(self, orient="vertical", command=self._yview, style="Fast.Vertical.TScrollbar")
        self.rowconfigure(0, weight=1)
        self.columnconfigure(0, weight=1)
        self.inner = ttk.Frame(self.viewport)
        self.inner.place(x=0, y=0, relwidth=1.0)      # height = the content's own requested height
        self._off = 0
        self._sb = False
        self._step = int(40 * scale_of(master))
        self.viewport.bind("<Configure>", lambda e: self._update(), add="+")
        self.inner.bind("<Configure>", lambda e: self._update(), add="+")
        _install_wheel(self)

    def _update(self):
        vh = self.viewport.winfo_height()
        need = self.inner.winfo_reqheight()
        if vh <= 1:
            return
        # hysteresis: showing the bar narrows the content, which can re-wrap text and change its
        # height - without slack the bar would flicker on and off
        want = need > vh + 1 if not self._sb else need > vh - 24
        if want != self._sb:
            self._sb = want
            if want:
                self.vs.grid(row=0, column=1, sticky="ns")
            else:
                self.vs.grid_remove()
        self._scroll_to(self._off)

    def _scroll_to(self, off):
        vh = max(self.viewport.winfo_height(), 1)
        need = max(self.inner.winfo_reqheight(), 1)
        off = int(max(0, min(off, need - vh))) if self._sb else 0
        if off != self._off or int(float(self.inner.place_info().get("y", 0))) != -off:
            self._off = off
            self.inner.place_configure(y=-off)
        self.vs.set(off / need, min((off + vh) / need, 1.0))

    def _yview(self, *args):
        if args[0] == "moveto":
            self._scroll_to(float(args[1]) * max(self.inner.winfo_reqheight(), 1))
        elif args[0] == "scroll":
            n = int(args[1])
            step = self.viewport.winfo_height() * 0.9 if args[2] == "pages" else self._step
            self._scroll_to(self._off + n * step)

    def _wheel(self, e):
        if self._sb:
            self._scroll_to(self._off - int(e.delta / 120) * self._step)


_wheel_roots: set = set()


def _install_wheel(widget):
    """One mouse-wheel handler for the whole window: it scrolls the ScrollFrame under the pointer.
    (Binding the wheel when the pointer *enters* a page missed the page the window opened on, any page
    shown under a pointer that was already there, and stopped working over cards.)"""
    root = widget.winfo_toplevel()
    if str(root) in _wheel_roots:
        return
    _wheel_roots.add(str(root))

    def on_wheel(e):
        try:
            w = root.winfo_containing(e.x_root, e.y_root)
        except (KeyError, tk.TclError):      # pointer over a popup list or a destroyed widget
            return
        while w is not None:
            if isinstance(w, (ttk.Treeview, tk.Text, tk.Listbox, ttk.Combobox, ttk.Spinbox, tk.Canvas)):
                return                      # it scrolls (or changes value) by itself
            if isinstance(w, ScrollFrame):
                w._wheel(e)
                return
            w = w.master
    root.bind_all("<MouseWheel>", on_wheel, add="+")


class Pivot(ttk.Frame):
    """Simple tabs: a row of labels with an accent underline. Same calls as ttk.Notebook
    for what the app uses: add(), select(), tab(text=)."""

    def __init__(self, master, **kw):
        super().__init__(master, **kw)
        self.bar = ttk.Frame(self)
        self.bar.pack(fill="x")
        ttk.Separator(self).pack(fill="x")
        self.body = ttk.Frame(self)          # tab pages are place()d in here; hidden ones are unmapped
        self.body.pack(fill="both", expand=True)
        self.tabs = {}      # frame -> (label, underline)
        self.current = None

    def add(self, frame, text=""):
        s = scale_of(self)
        cell = ttk.Frame(self.bar)
        cell.pack(side="left", padx=(0, int(22 * s)))
        lb = ttk.Label(cell, text=text.strip(), style="Pivot.TLabel", cursor="hand2", padding=(2, 6, 2, 4))
        lb.pack()
        line = tk.Frame(cell, height=max(int(3 * s), 2), bg=colors()["accent"])
        lb.bind("<Button-1>", lambda e: self.select(frame))
        self.tabs[frame] = (lb, line)
        if self.current is None:
            self.select(frame)

    def select(self, frame):
        for f, (lb, line) in self.tabs.items():
            on = f is frame
            lb.configure(style="PivotOn.TLabel" if on else "Pivot.TLabel")
            if on:
                line.configure(bg=colors()["accent"])
                line.pack(fill="x")
                f.place(in_=self.body, x=0, y=0, relwidth=1.0, relheight=1.0)
            else:
                line.pack_forget()
                f.place_forget()
        self.current = frame

    def tab(self, frame, text=None):
        if text is not None:
            self.tabs[frame][0].configure(text=text.strip())

    def restyle(self):
        for f, (lb, line) in self.tabs.items():
            line.configure(bg=colors()["accent"])


def autoscroll(sb: ttk.Scrollbar):
    """Return a scroll-command setter that hides the (grid-managed) scrollbar when not needed."""
    def setter(lo, hi):
        lo, hi = float(lo), float(hi)
        if lo <= 0.0 and hi >= 1.0:
            sb.grid_remove()
        else:
            sb.grid()
        sb.set(lo, hi)
    return setter


def table(parent, tree_kw: dict) -> tuple[ttk.Frame, ttk.Treeview]:
    """A Treeview with slim auto-hiding vertical and horizontal scrollbars."""
    f = ttk.Frame(parent)
    tv = ttk.Treeview(f, **tree_kw)
    ys = ttk.Scrollbar(f, orient="vertical", command=tv.yview, style="Fast.Vertical.TScrollbar")
    xs = ttk.Scrollbar(f, orient="horizontal", command=tv.xview, style="Fast.Horizontal.TScrollbar")
    tv.configure(yscrollcommand=autoscroll(ys), xscrollcommand=autoscroll(xs))
    tv.grid(row=0, column=0, sticky="nsew")
    ys.grid(row=0, column=1, sticky="ns")
    xs.grid(row=1, column=0, sticky="ew")
    f.rowconfigure(0, weight=1)
    f.columnconfigure(0, weight=1)
    # Shift + mouse wheel scrolls sideways (as in Explorer and Excel)
    tv.bind("<Shift-MouseWheel>", lambda e: (tv.xview_scroll(-60 if e.delta > 0 else 60, "units"), "break")[1])
    return f, tv


def fit_columns(tv: ttk.Treeview, texts: dict, cap: int = 3000, grow_only: bool = False, indent: int = 0):
    """Widen columns to fit their longest text, so long paths scroll sideways instead of being cut off.
    texts: {column id: iterable of the strings shown in it}. A column never gets narrower than the width it
    was created with, nor wider than `cap` px (unscaled). Its minimum width is set to the same value: a
    stretching column then can't be squeezed below its content, and the horizontal scrollbar appears.
    indent: extra px for the tree column (#0) of a tree with child rows."""
    import tkinter.font as tkfont
    st = ttk.Style(tv)
    try:
        font = tkfont.Font(root=tv, font=st.lookup("Treeview", "font") or "TkDefaultFont")
    except tk.TclError:
        font = tkfont.nametofont("TkDefaultFont")
    s = scale_of(tv)
    base = tv.__dict__.setdefault("_base_widths", {})
    for col, items in texts.items():
        if col not in base:
            base[col] = int(tv.column(col, "width"))
        longest = sorted((t for t in items if t), key=len, reverse=True)[:30]
        need = max([font.measure(t) for t in longest] + [0]) + int((20 + (indent if col == "#0" else 0)) * s)
        w = min(max(need, base[col]), int(cap * s))
        if grow_only and w <= int(tv.column(col, "width")):
            continue
        tv.column(col, width=w, minwidth=w)

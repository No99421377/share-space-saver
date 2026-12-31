"""Share Space Saver - GUI (PDFs, pictures, and Word/Excel duplicates).

The home page offers three jobs:
  Clean up in place            1 Scan  ->  2 Review  ->  3 Run (then Results)
  Copy to a new location       a project that copies, slims and keeps a copy in step (project.py)
  OneDrive / SharePoint check  names, file types and path lengths (spcheck.py, read only)
Scans and runs happen in a background process (see worker.py) so the window and
the animation never freeze. Duplicates are always handled before shrinking.
"""
from __future__ import annotations

import json
import multiprocessing
import os
import queue
import subprocess
import sys
import threading
import time
import tkinter as tk
from concurrent.futures import ThreadPoolExecutor
from tkinter import filedialog, messagebox, ttk

import anim
import dupes
import engine
import ui
import worker
from engine import human

import office
import parallel
import pictures
import spcheck
import spfix
import updater

APP = "Share Space Saver"
from version import VERSION
ACCENT = "#005FB8"
MUTED = "#6B6B6B"

DEFAULTS = dict(folder="", recurse=True, min_mb="0", do_pdf=True, do_pics=True, do_office=True, pic_cap=False, pic_max_px="3840",
                do_dupes=True, do_shrink=True, visual=True,
                keep_rule="oldest", keep_folder="", dup_action="quarantine", quarantine="",
                mode="lossless", target_dpi="300", over_dpi="450", quality="85", gray=True,
                min_pct="5", skip_pdfa=False, backup="", dry_run=True, theme="light", show_adv=False, skip_version="", workers="Automatic", last_project="",
                sp_folder="", sp_target="", sp_root_name=False, sp_check_sync=True,
                sp_sync_root=spcheck.DEFAULT_SYNC_ROOT, sp_hash=True, sp_blocked="", sp_quarantine="")

FILTERS = {"All matches": None, "Sure matches (Exact, Same content)": ("exact", "content"),
           "Looks the same": ("visual",), "Possible": ("possible",)}


def settings_file() -> str:
    for base in (engine.app_dir(), engine.reports_dir()):
        p = os.path.join(base, "settings.json")
        try:
            with open(p, "a", encoding="utf-8"):
                pass
            return p
        except OSError:
            continue
    return os.path.join(engine.reports_dir(), "settings.json")


def open_path(p):
    try:
        os.startfile(p)
    except OSError as e:
        messagebox.showerror(APP, str(e))


def reveal(p):
    subprocess.Popen(["explorer", "/select,", p])


def fmt_time(ns: int) -> str:
    return time.strftime("%Y-%m-%d %H:%M", time.localtime(ns / 1e9)) if ns else ""


# =========================================================================== small widgets

class Card(ui.Card):
    pass


class Stat(ui.Card):
    """A summary tile: small caption, big number, detail line."""

    def __init__(self, master, caption):
        super().__init__(master, padding=(16, 10))
        ttk.Label(self, text=caption, foreground=MUTED).pack(anchor="w")
        self.big = ttk.Label(self, text="-", font=("Segoe UI Semibold", 20))
        self.big.pack(anchor="w")
        self.small = ui.WrapLabel(self, text="", foreground=MUTED)
        self.small.pack(fill="x")

    def set(self, big, small=""):
        self.big.config(text=big)
        self.small.config(text=small)


class UpdateDialog(tk.Toplevel):
    """'Version X is available': what's new, then Update and restart / Later / Skip this version."""

    def __init__(self, app, info):
        super().__init__(app)
        self.app, self.info = app, info
        self.title(f"{APP} - update available")
        self.transient(app)
        self.resizable(False, False)
        box = ttk.Frame(self, padding=app.px(18))
        box.pack(fill="both", expand=True)
        ttk.Label(box, text=f"Version {info['version']} is available", font=("Segoe UI Semibold", 14)).pack(anchor="w")
        ttk.Label(box, text=f"You have version {VERSION}.", foreground=MUTED).pack(anchor="w", pady=(2, 10))
        notes = info["notes"] or "No release notes."
        lines = sum(max(1, -(-len(ln) // 60)) for ln in notes.split("\n"))     # allow for word-wrapping
        txt = tk.Text(box, width=64, height=min(16, max(4, lines + 1)), wrap="word", relief="flat",
                      font=("Segoe UI", 10), padx=8, pady=6)
        txt.insert("1.0", notes)
        txt.config(state="disabled")
        txt.pack(fill="x")
        self.msg = ttk.Label(box, text="", foreground=MUTED, wraplength=app.px(520), justify="left")
        self.msg.pack(anchor="w", pady=(10, 0))
        bar = ttk.Frame(box)
        bar.pack(fill="x", pady=(14, 0))
        self.can_apply = updater.frozen() and updater.can_write_here() and app.__class__ is App
        if self.can_apply:
            self.go = ttk.Button(bar, text="Update and restart", style="Accent.TButton", command=self._apply)
            self.msg.config(text="The new version is downloaded next to this one, checked, and swapped in. "
                                 "Reports and settings are kept.")
        else:
            self.go = ttk.Button(bar, text="Open download page", style="Accent.TButton", command=self._page)
            self.msg.config(text=("This copy is running from source, so update it with git pull." if not updater.frozen()
                                  else "This folder can't be written to, so the update can't be installed here. "
                                       "Download it from the release page instead."))
        self.go.pack(side="right")
        self.later = ttk.Button(bar, text="Later", command=self.destroy)
        self.later.pack(side="right", padx=8)
        self.skip = ttk.Button(bar, text="Skip this version", command=self._skip)
        self.skip.pack(side="left")
        self.update_idletasks()
        x = app.winfo_rootx() + (app.winfo_width() - self.winfo_width()) // 2
        y = app.winfo_rooty() + (app.winfo_height() - self.winfo_height()) // 3
        self.geometry(f"+{max(x, 0)}+{max(y, 0)}")
        self.bind("<Return>", lambda e: self.go.instate(["!disabled"]) and self.go.invoke())
        self.bind("<Escape>", lambda e: self.later.instate(["!disabled"]) and self.destroy())
        self.grab_set()
        self.focus_force()

    def _page(self):
        os.startfile(self.info["url"])
        self.destroy()

    def _skip(self):
        self.app.v["skip_version"].set(self.info["version"])
        self.app._save_settings()
        self.destroy()

    def _apply(self):
        for b in (self.go, self.later, self.skip):
            b.config(state="disabled")
        self.protocol("WM_DELETE_WINDOW", lambda: None)
        state = {"p": ("", 0, 0, 0, 0), "done": None, "err": None}

        def work():
            try:
                state["done"] = updater.apply(self.info, lambda *p: state.__setitem__("p", p))
            except Exception as e:  # noqa: BLE001
                state["err"] = str(e) or type(e).__name__

        t = threading.Thread(target=work, daemon=True)
        t.start()

        def tick():
            name, i, n, got, size = state["p"]
            if name:
                pct = f" {got * 100 // size}%" if size else ""
                self.msg.config(text=f"Downloading {name} ({i} of {n}){pct}…")
            if t.is_alive():
                self.after(150, tick)
            elif state["err"]:
                self.msg.config(text=f"The update didn't install: {state['err']}\nNothing was changed.",
                                foreground="#C62828")
                for b in (self.go, self.later, self.skip):
                    b.config(state="normal")
                self.protocol("WM_DELETE_WINDOW", self.destroy)
            else:
                self.msg.config(text="Updated - restarting…")
                self.app._save_settings()
                self.after(400, self._restart)
        tick()

    def _restart(self):
        try:
            updater.restart()
        except Exception as e:  # noqa: BLE001
            messagebox.showinfo(APP, f"Updated. Please start {APP} again.\n\n({e})")
        self.app._closing = True
        self.app.destroy()


# =========================================================================== application

class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.title(f"{APP} {VERSION}")
        self._set_icon()
        self.k = ui.scale_of(self)                      # 1.0 at 100 % Windows scaling
        sw, sh = self.winfo_screenwidth(), self.winfo_screenheight()
        w, h = min(self.px(1320), int(sw * 0.92)), min(self.px(840), int(sh * 0.86))
        self.geometry(f"{w}x{h}+{max((sw - w) // 2, 0)}+{max((sh - h) // 3, 0)}")
        self.minsize(min(self.px(900), int(sw * 0.9)), min(self.px(600), int(sh * 0.8)))
        self._settings_path = settings_file()
        self.s = self._load_settings()
        self.v = {k: (tk.BooleanVar(value=val) if isinstance(val, bool) else tk.StringVar(value=str(val)))
                  for k, val in self.s.items()}
        self._apply_theme(self.s.get("theme", "light"))

        self._mp = multiprocessing.get_context("spawn")
        self.q = self._mp.Queue()
        self.cancel = self._mp.Event()
        self.worker = None
        self._dead_polls = 0
        self._closing = False
        self.activity = ""                 # '', 'scan', 'run', 'restore'
        self.busy_line = ("", "")
        self.errors: list[str] = []

        # data
        self.scan_root = ""
        self.scanned = False
        self.found = (0, 0)
        self.rows: dict[str, dict] = {}    # shrink rows: iid -> {a, sel, r}
        self.groups: list = []             # DupGroup
        self.dup_sel: dict[str, bool] = {}
        self.dup_results: list = []
        self.manifest = ""
        self.last_report = ""
        self._dup_iids: dict[str, tuple] = {}   # tree iid -> ('g', group) or ('m', group, path)
        self._thumbs: dict[str, object] = {}
        self._thumb_q: queue.Queue = queue.Queue()
        self._thumb_pool = ThreadPoolExecutor(max_workers=1)
        self._sort = ("size", True)

        self._build()
        self.protocol("WM_DELETE_WINDOW", self._on_close)
        self.show("home")
        self.after(120, self._poll)
        updater.cleanup_old()
        self.after(1500, self._check_updates)

    def px(self, n) -> int:
        return int(round(n * self.k))

    def _set_icon(self):
        """Window + taskbar icon. Bundled inside the exe; next to app.py when run from source."""
        base = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
        ico = os.path.join(base, "icon.ico")
        try:
            if os.path.exists(ico):
                self.iconbitmap(default=ico)   # default= also applies to dialogs
            elif getattr(sys, "frozen", False):
                self.iconbitmap(default=sys.executable)
        except tk.TclError:
            pass

    # ------------------------------------------------------------------ settings / theme
    def _load_settings(self) -> dict:
        s = dict(DEFAULTS)
        try:
            with open(self._settings_path, encoding="utf-8") as f:
                for k, v in json.load(f).items():
                    if k in s and type(v) is type(s[k]):
                        s[k] = v
        except Exception:
            pass
        return s

    def _save_settings(self):
        out = {}
        for k, var in self.v.items():
            try:
                out[k] = var.get()
            except tk.TclError:
                out[k] = DEFAULTS[k]
        try:
            with open(self._settings_path, "w", encoding="utf-8") as f:
                json.dump(out, f, indent=1)
        except OSError:
            pass

    def _apply_theme(self, theme):
        try:
            import sv_ttk
            sv_ttk.set_theme(theme)
        except Exception:
            pass
        ui.install(self, theme)
        self.configure(bg=ui.colors()["bg"])   # shows briefly in newly uncovered space while dragging
        st = ttk.Style(self)
        st.configure("Step.TLabel", font=("Segoe UI", 11))
        st.configure("StepOn.TLabel", font=("Segoe UI Semibold", 11), foreground=ACCENT if theme == "light" else "#60CDFF")
        st.configure("Big.Accent.TButton", font=("Segoe UI Semibold", 11), padding=(22, 8))
        if hasattr(self, "nb"):
            self.nb.restyle()
        if hasattr(self, "anim"):
            self.anim.set_dark(theme == "dark")      # lights out, spotlight on (played out if it's running)

    def _toggle_theme(self):
        t = "dark" if self.v["theme"].get() == "light" else "light"
        self.v["theme"].set(t)
        self._apply_theme(t)
        self._update_stepper()

    # ------------------------------------------------------------------ layout
    def _build(self):
        # Everything lives in one "shell" frame that is sized explicitly. While the window edge is being
        # dragged, the shell keeps its size and the frame follows the mouse instantly; the content
        # re-flows once the drag pauses (see _on_root_configure). Re-flowing on every pixel of a drag
        # is what made the window feel stuck.
        self.shell = ttk.Frame(self)
        self.shell.place(x=0, y=0, width=self.winfo_reqwidth(), height=self.winfo_reqheight())
        self._shell_size = None
        self._want_size = None
        self._resize_job = None
        self._last_apply = 0.0
        self.bind("<Configure>", self._on_root_configure, add="+")
        head = ui.FlowFrame(self.shell, padding=(20, 12, 20, 6), gap=0)
        head.pack(fill="x")
        title = ttk.Frame(head)
        self.home_btn = ttk.Button(title, text="⌂  Home", command=self._go_home)
        self.home_btn.pack(side="left", padx=(0, 14))
        tl = ttk.Label(title, text=APP, font=("Segoe UI Semibold", 17), cursor="hand2")
        tl.pack(side="left")
        tl.bind("<Button-1>", lambda e: self._go_home())
        self.page_label = ttk.Label(title, text="", foreground=MUTED, font=("Segoe UI", 13))
        self.page_label.pack(side="left", padx=(12, 0))
        head.add(title)
        self.head, self.head_title = head, title
        self.steps = {}
        sf = self.stepper = ttk.Frame(head)
        for i, (key, label) in enumerate((("scan", "1  Scan"), ("review", "2  Review"), ("run", "3  Run"))):
            if i:
                ttk.Label(sf, text="›", foreground=MUTED, font=("Segoe UI", 12)).pack(side="left", padx=10)
            lb = ttk.Label(sf, text=label, style="Step.TLabel", cursor="hand2")
            lb.pack(side="left")
            lb.bind("<Button-1>", lambda e, k=key: self._step_click(k))
            self.steps[key] = lb
        head.add(sf, space=40)
        tools = ttk.Frame(head)
        self.ver_btn = ttk.Label(tools, text=f"v{VERSION}", foreground=MUTED, cursor="hand2")
        self.ver_btn.pack(side="left", padx=(0, 12))
        self.ver_btn.bind("<Button-1>", lambda e: self._check_updates(manual=True))
        ttk.Button(tools, text="◐", width=3, command=self._toggle_theme).pack(side="left")
        head.add(tools, right=True)
        ttk.Separator(self.shell).pack(fill="x")

        self.body = ttk.Frame(self.shell)
        self.body.pack(fill="both", expand=True)
        self.body.rowconfigure(0, weight=1)
        self.body.columnconfigure(0, weight=1)
        self.pages = {
            "home": self._build_home(self.body),
            "scan": self._build_scan(self.body),
            "review": self._build_review(self.body),
            "run": self._build_run(self.body),
            "results": self._build_results(self.body),
            "busy": self._build_busy(self.body),
            "project": self._build_project(self.body),
            "spcheck": self._build_sp(self.body),
            "spresults": self._build_sp_results(self.body),
        }
        # pages are shown with place() and hidden with place_forget(): a hidden page is unmapped, so it
        # costs nothing on resize (grid_remove/grid occasionally left the new page unmapped)

    RESIZE_SETTLE_MS = 110      # re-flow this long after the window stops changing size
    RESIZE_MAX_STALE_S = 0.5    # ...but at least this often during a long, slow drag

    def _on_root_configure(self, e):
        if e.widget is not self or e.width < 50 or e.height < 50:
            return
        size = (e.width, e.height)
        if size == self._shell_size:
            return
        self._want_size = size
        if self._resize_job:
            self.after_cancel(self._resize_job)
            self._resize_job = None
        if self._shell_size is None or time.monotonic() - self._last_apply > self.RESIZE_MAX_STALE_S:
            self._resize_job = self.after_idle(self._apply_size)
        else:
            self._resize_job = self.after(self.RESIZE_SETTLE_MS, self._apply_size)

    def _apply_size(self):
        self._resize_job = None
        if self._want_size and self._want_size != self._shell_size:
            self._shell_size = self._want_size
            self.shell.place_configure(width=self._want_size[0], height=self._want_size[1])
        self._last_apply = time.monotonic()

    def show(self, name):
        """Only the visible page is laid out - hidden pages cost nothing when the window resizes."""
        prev = getattr(self, "current", None)
        self.current = name
        for k, p in self.pages.items():
            if k != name and p.winfo_manager():
                p.place_forget()
        self.pages[name].place(in_=self.body, x=0, y=0, relwidth=1.0, relheight=1.0)
        self._update_stepper()

    FLOW_TITLE = {"clean": "›  Clean up in place", "project": "›  Copy to a new location",
                  "sp": "›  OneDrive / SharePoint check", "home": ""}

    def _flow(self) -> str:
        """Which of the three jobs the visible page belongs to (or 'home')."""
        cur = getattr(self, "current", "home")
        if cur == "busy":
            if self.activity == "restore" and getattr(self, "_restore_kind", "") == "sp":
                return "sp"
            return {"project": "project", "spcheck": "sp", "spfix": "sp"}.get(self.activity, "clean")
        return {"home": "home", "project": "project", "spcheck": "sp", "spresults": "sp"}.get(cur, "clean")

    def _go_home(self):
        if self.activity:
            return
        self._refresh_home()
        self.show("home")

    def _update_stepper(self):
        flow = self._flow()
        self.page_label.config(text=self.FLOW_TITLE[flow])
        self.home_btn.config(state="disabled" if (self.activity or flow == "home") else "normal")
        if flow == "clean" and not self.head.has(self.stepper):
            self.head.add(self.stepper, space=40, after=self.head_title)
        elif flow != "clean" and self.head.has(self.stepper):
            self.head.remove(self.stepper)
        cur = getattr(self, "current", "scan")
        cur = {"results": "run", "busy": {"scan": "scan", "run": "run"}.get(self.activity, "run")}.get(cur, cur)
        for k, lb in self.steps.items():
            enabled = k == "scan" or self.scanned
            lb.configure(style="StepOn.TLabel" if k == cur else "Step.TLabel",
                         foreground="" if (enabled or k == cur) else "#A0A0A0")
            if k == cur:
                lb.configure(foreground=ACCENT if self.v["theme"].get() == "light" else "#60CDFF")

    def _step_click(self, key):
        if self.activity:
            return
        if key == "scan" or self.scanned:
            if key == "run":
                self._prepare_run_page()
            self.show(key)

    def _centered(self, scroller: ui.ScrollFrame, max_w: int, top: int = 0) -> ttk.Frame:
        """A content column inside a ScrollFrame: full width when narrow, max_w wide and centred when wide."""
        inner = ttk.Frame(scroller.inner)
        inner.pack(fill="x", pady=(self.px(top), self.px(20)))
        max_w, side = self.px(max_w), self.px(30)

        def fit(e):
            pad = max(side, (e.width - max_w) // 2)
            if inner.pack_info().get("padx") != pad:
                inner.pack_configure(padx=pad)
        scroller.inner.bind("<Configure>", fit, add="+")
        return inner

    # ------------------------------------------------------------------ home: choose a job
    def _build_home(self, parent):
        page = ui.ScrollFrame(parent)
        inner = self._centered(page, 1120, top=34)
        ttk.Label(inner, text="What would you like to do?", font=("Segoe UI Semibold", 20)).pack(anchor="w")
        ui.WrapLabel(inner, text="Pick a job. Each one shows you what it will do before anything is changed.",
                     foreground=MUTED).pack(fill="x", pady=(2, 18))
        cards = ttk.Frame(inner)
        cards.pack(fill="x")
        self.home_grid, self.home_cards, self._home_stacked = cards, [], None
        specs = (
            ("♻", "Clean up in place", "Find duplicates and shrink PDFs and pictures where they are.",
             ("You review every match before anything changes",
              "Duplicates go to a quarantine folder - undo any time",
              "Preview first: see the savings without touching a file"),
             "Changes files on the share, after you confirm", "#9A6700", "Start a scan", lambda: self.show("scan")),
            ("⇄", "Copy to a new location", "Make a slimmed-down copy on a new server or drive, and keep it in step.",
             ("Leaves duplicates out and shrinks files on the way",
              "Keeps permissions, owners and dates",
              "Sync again as often as you like until you switch over"),
             "Only reads the source - the old copy is kept as it is", "#1A7F37", "Set up a copy",
             self._open_project_page),
            ("☁", "OneDrive / SharePoint check", "Find what will fail or cause trouble when moving files to "
                                                 "SharePoint, Teams or OneDrive.",
             ("Characters and names that aren't allowed",
              "Paths over 400 characters, or too long once synced",
              "Suggested fixes you can apply, and undo"),
             "The check is read only - fixes only when you apply them", "#1A7F37", "Check a folder",
             self._open_sp_page),
        )
        for glyph, title, desc, bullets, safety, colour, btn, cmd in specs:
            c = Card(cards, padding=(20, 16))
            top = ttk.Frame(c)
            top.pack(fill="x")
            ttk.Label(top, text=glyph, font=("Segoe UI Symbol", 22), foreground=ACCENT).pack(side="left", padx=(0, 10))
            ttk.Label(top, text=title, font=("Segoe UI Semibold", 14)).pack(side="left")
            ttk.Button(c, text=btn, style="Accent.TButton", command=cmd).pack(side="bottom", anchor="w", pady=(14, 0))
            ui.WrapLabel(c, text=desc).pack(fill="x", pady=(8, 8))
            for b in bullets:
                ui.WrapLabel(c, text=f"•  {b}", foreground=MUTED).pack(fill="x", pady=1)
            ui.WrapLabel(c, text=f"●  {safety}", foreground=colour).pack(fill="x", pady=(8, 0))
            for w in [c, top] + list(top.winfo_children()):
                w.bind("<Double-Button-1>", lambda e, f=cmd: f())
            self.home_cards.append(c)
        cards.bind("<Configure>", self._home_reflow, add="+")
        self._home_reflow()

        ttk.Label(inner, text="Other tools", font=("Segoe UI Semibold", 13)).pack(anchor="w", pady=(26, 6))
        tools = ui.FlowFrame(inner, gap=8)
        tools.pack(fill="x")
        self.home_continue = ttk.Button(tools, text="", command=self._open_project_page)
        self.home_tools = tools
        tools.add(ttk.Button(tools, text="Undo a clean-up or fix…", command=self._restore))
        tools.add(ttk.Button(tools, text="Open the reports folder", command=lambda: open_path(engine.reports_dir())))
        tools.add(ttk.Button(tools, text="Check for updates", command=lambda: self._check_updates(manual=True)))
        ui.WrapLabel(inner, text="Every job keeps a CSV report in the reports folder. The ⌂ Home button at the top "
                                 "comes back here at any time (except while a job is running).",
                     foreground=MUTED).pack(fill="x", pady=(14, 0))
        self._refresh_home()
        return page

    def _home_reflow(self, e=None):
        """Three cards side by side when there is room, stacked when the window is narrow."""
        w = e.width if e else self.px(1100)
        stacked = w < self.px(860)
        if stacked == self._home_stacked:
            return
        self._home_stacked = stacked
        gap = self.px(12)
        for i, c in enumerate(self.home_cards):
            if stacked:
                self.home_grid.columnconfigure(i, weight=0, uniform="")
                c.grid(row=i, column=0, sticky="nsew", padx=0, pady=(0, gap))
            else:
                c.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else gap, 0), pady=0)
        self.home_grid.columnconfigure(0, weight=1, uniform="" if stacked else "h")
        if not stacked:
            for i in range(len(self.home_cards)):
                self.home_grid.columnconfigure(i, weight=1, uniform="h")

    def _refresh_home(self):
        """'Continue the copy to …' when a project was used before."""
        import project
        last = self.v["last_project"].get()
        show = bool(last) and project.exists(last)
        if show:
            self.home_continue.config(text="Continue the copy to " + (last if len(last) <= 70 else "…" + last[-69:]))
            if not self.home_tools.has(self.home_continue):
                self.home_tools.add(self.home_continue, after=None)
                self.home_tools.items.insert(0, self.home_tools.items.pop())
                self.home_tools._schedule()
        elif self.home_tools.has(self.home_continue):
            self.home_tools.remove(self.home_continue)

    # ------------------------------------------------------------------ OneDrive / SharePoint check
    def _build_sp(self, parent):
        page = ui.ScrollFrame(parent)
        inner = self._centered(page, 880, top=30)
        V = self.v
        ttk.Label(inner, text="OneDrive / SharePoint check", font=("Segoe UI Semibold", 20)).pack(anchor="w")
        ui.WrapLabel(inner, text="Lists every file and folder that will fail to upload or sync, or may cause trouble "
                                 "afterwards: characters and names that aren't allowed, paths that are too long, "
                                 "blocked file types and files that are too big. The check changes nothing; "
                                 "afterwards you can choose fixes for each item, apply them, and undo them.", foreground=MUTED).pack(fill="x", pady=(2, 14))
        ttk.Label(inner, text="Folder to check", font=("Segoe UI Semibold", 11)).pack(anchor="w", pady=(0, 2))
        r = ttk.Frame(inner)
        r.pack(fill="x")
        ttk.Entry(r, textvariable=V["sp_folder"], font=("Segoe UI", 11), style="Fast.TEntry").pack(
            side="left", fill="x", expand=True)
        ttk.Button(r, text="Browse…", command=lambda: self._pick_dir("sp_folder", "Folder to check")).pack(
            side="left", padx=(8, 0))

        c = Card(inner, "Where the files will go")
        c.pack(fill="x", pady=(16, 10))
        ttk.Label(c, text="SharePoint, Teams or OneDrive folder (optional - paste the address from the browser)").pack(
            anchor="w", pady=(4, 2))
        ttk.Entry(c, textvariable=V["sp_target"], style="Fast.TEntry").pack(fill="x")
        ui.WrapLabel(c, text="Used only to count path lengths - nothing is opened or uploaded. Paste a library or "
                             "folder link, e.g. https://contoso.sharepoint.com/sites/Finance/Shared Documents. Left "
                             f"empty, '{spcheck.DEFAULT_PREFIX}' is assumed.", foreground=MUTED).pack(fill="x", pady=(2, 6))
        ttk.Checkbutton(c, text="The checked folder itself becomes a folder there (not just its contents)",
                        variable=V["sp_root_name"]).pack(anchor="w")
        self.sp_where = ui.WrapLabel(c, text="", foreground=ACCENT)
        self.sp_where.pack(fill="x", pady=(6, 0))

        c2 = Card(inner, "Synced PCs")
        c2.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(c2, text=f"Warn about paths too long once synced to a PC (over {spcheck.SYNC_LIMIT} "
                                 f"characters, or {spcheck.OFFICE_LIMIT} for Office files)",
                        variable=V["sp_check_sync"]).pack(anchor="w", pady=(4, 0))
        ttk.Label(c2, text="Synced folder on a PC").pack(anchor="w", pady=(8, 2))
        ttk.Entry(c2, textvariable=V["sp_sync_root"], style="Fast.TEntry").pack(fill="x")
        ui.WrapLabel(c2, text="Where OneDrive puts the library on a PC: usually C:\\Users\\<user name>\\<company "
                              "name>\\<site name> - Documents. Use the longest likely user name.",
                     foreground=MUTED).pack(fill="x", pady=(2, 0))

        cq = Card(inner, "Fixes")
        cq.pack(fill="x", pady=(0, 10))
        ttk.Label(cq, text="Quarantine folder (where fixes move temporary files and the originals of zipped "
                           "files)").pack(anchor="w", pady=(4, 2))
        rq = ttk.Frame(cq)
        rq.pack(fill="x")
        ttk.Entry(rq, textvariable=V["sp_quarantine"], style="Fast.TEntry").pack(side="left", fill="x", expand=True)
        ttk.Button(rq, text="Browse…", command=lambda: self._pick_dir("sp_quarantine", "Quarantine folder")).pack(
            side="left", padx=(8, 0))
        self.sp_q_hint = ui.WrapLabel(cq, text="", foreground=MUTED)
        self.sp_q_hint.pack(fill="x", pady=(2, 0))
        for k in ("sp_quarantine", "sp_folder"):
            V[k].trace_add("write", lambda *a: self._sp_q_hint())
        self._sp_q_hint()

        c3 = Card(inner, "Other checks")
        c3.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(c3, text="Warn about # and % in names (turn off if your tenant allows them)",
                        variable=V["sp_hash"]).pack(anchor="w", pady=(4, 0))
        b = ui.FlowFrame(c3, gap=6)
        b.pack(fill="x", pady=(8, 0))
        b.add(ttk.Label(b, text="File types your organisation blocks (optional):"))
        b.add(ttk.Entry(b, textvariable=V["sp_blocked"], width=34))
        b.add(ttk.Label(b, text="e.g. .exe, .bat", foreground=MUTED))
        ui.WrapLabel(c3, text="Always checked: characters and names that aren't allowed, leading and trailing spaces, "
                              "paths over 400 characters, files over 250 GB, folder links, Outlook .pst files, OneNote "
                              "notebooks, and files that don't sync (.tmp, desktop.ini, ~$ Office lock files).",
                     foreground=MUTED).pack(fill="x", pady=(8, 0))

        foot = ttk.Frame(inner)
        foot.pack(fill="x", pady=(10, 0))
        ttk.Button(foot, text="← Home", command=self._go_home).pack(side="left")
        ttk.Button(foot, text="Check", style="Big.Accent.TButton", command=self._sp_run).pack(side="right")
        self.sp_back_results = ttk.Button(foot, text="Show the last results", command=lambda: self.show("spresults"))
        for k in ("sp_target", "sp_root_name", "sp_folder"):
            V[k].trace_add("write", lambda *a: self._sp_where())
        self._sp_where()
        self.sp_res = None
        return page

    def _sp_quarantine_path(self, root: str) -> str:
        """The quarantine folder set on the check page, as a full path. A name on its own goes where the
        suggested quarantine would go: next to the checked folder (inside it for a drive or share root)."""
        q = self.v["sp_quarantine"].get().strip().strip('"')
        if q and not os.path.isabs(q) and root:
            q = os.path.join(os.path.dirname(engine.suggested_quarantine(root)), q)
        return os.path.normpath(q) if q else ""

    def _sp_q_hint(self):
        q = self.v["sp_quarantine"].get().strip()
        folder = self.v["sp_folder"].get().strip().strip('"')
        if q:
            full = self._sp_quarantine_path(folder) if folder else q
            self.sp_q_hint.config(text=(f"Will be: {full}" if full != q else "")
                                  + ("   ·   " if full != q else "")
                                  + "A name on its own goes next to the checked folder (inside it for a drive or share root). A folder inside the checked "
                                    "folder is fine: it's left out of the check. Created when first needed.")
        else:
            self.sp_q_hint.config(text="Empty: you'll be asked when a fix needs it, with this suggestion: "
                                       + (engine.suggested_quarantine(folder) if folder else "(choose a folder first)"))

    def _sp_where(self):
        prefix, guessed = spcheck.library_prefix(self.v["sp_target"].get())
        folder = self.v["sp_folder"].get().strip().strip('"').rstrip("\\/")
        path = prefix + "/" + (os.path.basename(folder) + "/" if self.v["sp_root_name"].get() and folder else "")
        self.sp_where.config(text=f"Files will be at: {path}…   ({len(path)} of the {spcheck.PATH_LIMIT} characters are "
                                  f"used before the first file or folder{' - a guess' if guessed else ''})")

    def _open_sp_page(self):
        if self.activity:
            return
        if not self.v["sp_folder"].get() and self.v["folder"].get():
            self.v["sp_folder"].set(self.v["folder"].get())
        self.show("spcheck")

    def _sp_options(self) -> dict:
        return dict(target=self.v["sp_target"].get().strip(), include_root_name=self.v["sp_root_name"].get(),
                    sync_root=self.v["sp_sync_root"].get().strip() or spcheck.DEFAULT_SYNC_ROOT,
                    check_sync=self.v["sp_check_sync"].get(), hash_percent=self.v["sp_hash"].get(),
                    blocked_ext=[x for x in self.v["sp_blocked"].get().replace(";", ",").replace(" ", ",").split(",")
                                 if x.strip()],
                    exclude=[self._sp_quarantine_path(self.v["sp_folder"].get().strip().strip('"')), self.v["quarantine"].get(), self.v["backup"].get()])

    def _sp_run(self, rerun: bool = False):
        if rerun and getattr(self, "sp_root", "") and os.path.isdir(self.sp_root):
            root, opts = self.sp_root, self._sp_last_opts
        else:
            root = self.v["sp_folder"].get().strip().strip('"')
            if not root or not os.path.isdir(root):
                messagebox.showerror(APP, "Choose a folder that exists.")
                return
            opts = self._sp_options()
            self._save_settings()
        self.sp_root, self._sp_last_opts = os.path.normpath(root), opts
        self._busy("spcheck", "Checking for OneDrive / SharePoint")
        self._start_worker(worker.sharepoint_check, (self.sp_root, opts, self.q, self.cancel))

    def _build_sp_results(self, parent):
        page = ttk.Frame(parent, padding=(20, 12, 20, 12))
        self.sp_title = ttk.Label(page, text="", font=("Segoe UI Semibold", 16))
        self.sp_title.pack(anchor="w")
        self.sp_sub = ui.WrapLabel(page, text="", foreground=MUTED)
        self.sp_sub.pack(fill="x", pady=(2, 8))
        tiles = ttk.Frame(page)
        tiles.pack(fill="x")
        self.sp_t_all = Stat(tiles, "Checked")
        self.sp_t_fail = Stat(tiles, "Will fail")
        self.sp_t_warn = Stat(tiles, "May cause problems")
        for i, t in enumerate((self.sp_t_all, self.sp_t_fail, self.sp_t_warn)):
            t.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 10, 0))
            tiles.columnconfigure(i, weight=1, uniform="tiles")

        foot = self.sp_foot = ui.FlowFrame(page, gap=8)
        foot.pack(side="bottom", fill="x", pady=(8, 0))
        self.sp_panel = Card(page, padding=(14, 10))
        self.sp_panel.pack(side="bottom", fill="x", pady=(8, 0))
        tb = self.sp_tb = ui.FlowFrame(page, gap=8)
        tb.pack(fill="x", pady=(10, 6))
        sh = ttk.Frame(tb)
        ttk.Label(sh, text="Show:").pack(side="left")
        self.sp_filter = ttk.Combobox(sh, state="readonly", width=40)
        self.sp_filter.pack(side="left", padx=(6, 0))
        self.sp_filter.bind("<<ComboboxSelected>>", lambda e: self._sp_fill())
        tb.add(sh)
        fl = ttk.Frame(tb)
        ttk.Label(fl, text="Path contains:").pack(side="left")
        self.sp_search = tk.StringVar()
        en = ttk.Entry(fl, textvariable=self.sp_search, width=20)
        en.pack(side="left", padx=(6, 0))
        en.bind("<Return>", lambda e: self._sp_fill())
        ttk.Button(fl, text="Filter", command=self._sp_fill).pack(side="left", padx=(6, 0))
        tb.add(fl, space=10)
        self.sp_untick_btn = tb.add(ttk.Button(tb, text="Untick all", command=lambda: self._sp_tick_all(False)),
                                    right=True)
        self.sp_tick_btn = tb.add(ttk.Button(tb, text="Tick all suggested fixes",
                                             command=lambda: self._sp_tick_all(True)), right=True)
        self.sp_count = tb.add(ttk.Label(tb, text="", foreground=MUTED), right=True)

        cols = (("tick", "", 34, "center"), ("sev", "Severity", 120, "w"), ("prob", "Problem", 160, "w"),
                ("item", "Name", 220, "w"), ("detail", "Detail", 300, "w"), ("fix", "Fix", 260, "w"),
                ("folder", "In folder", 300, "w"))
        f, self.sp_tree = ui.table(page, dict(columns=[c[0] for c in cols], show="headings", selectmode="extended"))
        f.pack(fill="both", expand=True)
        for cid, head, w, anc in cols:
            self.sp_tree.heading(cid, text=head)
            self.sp_tree.column(cid, width=self.px(w), minwidth=self.px(min(w, 34 if cid == "tick" else 90)), anchor=anc,
                                stretch=cid in ("detail", "fix", "folder"))
        self.sp_tree.tag_configure("fail", foreground="#C42B1C")
        self.sp_tree.tag_configure("warn", foreground="#9A6700")
        self.sp_tree.tag_configure("note", foreground="#6B6B6B")
        self.sp_tree.bind("<Button-1>", self._sp_click)
        self.sp_tree.bind("<space>", lambda e: self._sp_toggle(self.sp_tree.selection()))
        self.sp_tree.bind("<Control-a>", lambda e: (self.sp_tree.selection_set(self.sp_tree.get_children()), "break")[1])
        self.sp_tree.bind("<<TreeviewSelect>>", lambda e: self._sp_detail())
        self.sp_tree.bind("<Double-1>", lambda e: self._sp_sel() and reveal(self._sp_sel().path))

        P = self.sp_panel
        P.columnconfigure(0, weight=2, uniform="p")
        P.columnconfigure(1, weight=3, uniform="p")
        left = ttk.Frame(P)
        left.grid(row=0, column=0, sticky="nsew", padx=(0, 16))
        self.sp_info = ui.WrapLabel(left, text="", foreground=MUTED)
        self.sp_info.pack(fill="x")
        self.sp_item_btns = ttk.Frame(left)
        ttk.Button(self.sp_item_btns, text="Show in folder",
                   command=lambda: self._sp_sel() and reveal(self._sp_sel().path)).pack(side="left")
        ttk.Button(self.sp_item_btns, text="Copy path", command=self._sp_copy).pack(side="left", padx=(6, 0))
        self.sp_opts = ttk.Frame(P)
        self.sp_opts.grid(row=0, column=1, sticky="nsew")

        foot.add(ttk.Button(foot, text="← Change settings", command=lambda: self.show("spcheck")))
        foot.add(ttk.Button(foot, text="Check again", command=lambda: self._sp_run(rerun=True)))
        foot.add(ttk.Button(foot, text="Open report", command=lambda: self.sp_res and self.sp_res.report
                            and open_path(self.sp_res.report)))
        foot.add(ttk.Button(foot, text="Save report as…", command=self._sp_export))
        self.sp_undo_btn = foot.add(ttk.Button(foot, text="Undo the last fixes", state="disabled",
                                               command=lambda: self.sp_manifest and self._restore(self.sp_manifest)))
        self.sp_apply_btn = foot.add(ttk.Button(foot, text="Apply ticked fixes…", style="Big.Accent.TButton",
                                                command=self._sp_apply), right=True)
        self._sp_rows: dict = {}
        self._sp_iids: dict = {}          # path -> [tree iids]
        self.sp_fix: dict = {}            # path -> spfix.Fix, or None for 'leave as it is'
        self.sp_tick: set = set()         # paths whose fix is ticked
        self.sp_via: dict = {}            # long-path issue path -> the folder whose rename fixes it
        self.sp_manifest = ""
        self._sp_last_opts = {}
        return page

    SP_SHOW_MAX = 20000
    _FIX_RANK = {"quarantine": 0, "zip": 1, "rename": 2}

    def _sp_finished(self, res):
        self._idle()
        if res is None:
            self.show("spcheck")
            messagebox.showerror(APP, "The check could not run:\n\n" + "\n".join(self.errors[:5]))
            return
        self.sp_res = res
        self.sp_fix, self.sp_tick, self.sp_via = {}, set(), {}
        for i in res.issues:                  # one fix per item: moving it out beats renaming it
            f = spfix.default_fix(i)
            if f and (i.path not in self.sp_fix or
                      self._FIX_RANK[f.action] < self._FIX_RANK[self.sp_fix[i.path].action]):
                self.sp_fix[i.path] = f
        planned = {p: f.new_name for p, f in self.sp_fix.items() if f and f.action == spfix.RENAME}
        long_fixes, via = spfix.suggest_long(res.issues, res.root, planned, sync=res.sync_checked)
        self.sp_fix.update(long_fixes)
        self.sp_via = {ip: p for ip, p in via.items() if p != ip}
        fail, warn, note = (res.count(s) for s in spcheck.SEVERITIES)
        self.sp_title.config(text=("Ready to move - nothing will fail" if not fail else
                                   f"{fail:,} item(s) will fail to upload or sync")
                             + ("  (stopped early)" if res.stopped else ""))
        self.sp_sub.config(text=f"{res.root}  →  {res.prefix}/…   ·   longest path {res.longest} characters (limit "
                                f"{spcheck.PATH_LIMIT})   ·   {res.seconds:.0f} s"
                                + (f"   ·   left out {len(res.skipped):,} quarantine / backup folder(s): "
                                   + "; ".join(res.skipped[:2]) + (" …" if len(res.skipped) > 2 else "")
                                   if res.skipped else "")
                                + (f"   ·   report: {res.report}" if res.report else ""))
        self.sp_t_all.set(f"{res.files + res.folders:,}", f"{res.files:,} files, {res.folders:,} folders, "
                                                           f"{human(res.bytes)}")
        probs = res.problems()
        fails = {i.problem for i in res.issues if i.severity == spcheck.FAIL}
        warns = {i.problem for i in res.issues if i.severity == spcheck.WARN}
        self.sp_t_fail.set(f"{fail:,}", ", ".join(f"{p} ({probs[p]:,})" for p in probs if p in fails)[:160] or "None")
        self.sp_t_warn.set(f"{warn:,}", (", ".join(f"{p} ({probs[p]:,})" for p in probs if p in warns)[:140] or "None")
                           + (f"  ·  {note:,} notes" if note else ""))
        opts = ["Everything", f"{spcheck.FAIL} ({fail:,})", f"{spcheck.WARN} ({warn:,})", f"{spcheck.NOTE} ({note:,})",
                f"Has a suggested fix ({sum(1 for i in res.issues if i.path in self.sp_fix or i.path in self.sp_via):,})"]
        opts += [f"{p} ({n:,})" for p, n in probs.items()]
        self.sp_filter.config(values=opts)
        self.sp_filter.set(opts[1] if fail else opts[0])
        self.sp_search.set("")
        self._sp_fill()
        self._sp_update_counts()
        self.sp_undo_btn.config(state="normal" if self.sp_manifest and os.path.exists(self.sp_manifest) else "disabled")
        self.show("spresults")
        if self.errors:
            messagebox.showwarning(APP, "\n".join(self.errors[:5]))

    # --- one fix per item: the key is the path whose fix applies to a row
    def _sp_key(self, i):
        if i.path in self.sp_via:
            return self.sp_via[i.path]
        return i.path if self.sp_fix.get(i.path) is not None or i.path in self.sp_fix else None

    def _sp_fix_text(self, i):
        key = self._sp_key(i)
        f = self.sp_fix.get(key) if key else None
        if key and f is None:
            return "Leave as it is"
        if f is None:
            return i.fix
        if i.problem in spfix.LONG_PROBLEMS and f.action == spfix.RENAME:
            n, limit, others = self._sp_len_after(i)
            what = (f"Shorten folder '{os.path.basename(key)}' to '{f.new_name}'" if key != i.path
                    else f"Rename to: {f.new_name}")
            return (what + (f" (+{others} more)" if others else "") + f" → {n} characters"
                    + (" ✓" if n <= limit else f" (still {n - limit} too many)"))
        if f.action == spfix.RENAME:
            return f"Rename to: {f.new_name}"
        return "Move to quarantine" if f.action == spfix.QUARANTINE else "Zip it (original to quarantine)"

    def _sp_len_after(self, i):
        """(length once every planned rename on its path is made, the limit, how many other renames help)."""
        cur, limit = spfix.long_value(i)
        segs = i.rel.split("/")
        key = self._sp_key(i)
        n, others = cur, 0
        for k in range(len(segs)):
            p = os.path.join(self.sp_root, *segs[:k + 1])
            f = self.sp_fix.get(p)
            if f and f.action == spfix.RENAME:
                n -= len(segs[k]) - len(f.new_name)
                others += p != key
        return n, limit, others

    def _sp_new_len(self, i, folder, new_name):
        cur, limit = spfix.long_value(i)
        return cur - len(os.path.basename(folder.rstrip("\\/"))) + len(new_name), limit

    def _sp_keys(self, i) -> set:
        """Every fix a row's tick stands for: its own (or its folder's) fix, plus - for a long path - every
        other rename planned along the path, since together they make it fit."""
        key = self._sp_key(i)
        keys = {key} if key and self.sp_fix.get(key) else set()
        if keys and i.problem in spfix.LONG_PROBLEMS:
            segs = i.rel.split("/")
            for k in range(len(segs)):
                p = os.path.join(self.sp_root, *segs[:k + 1])
                f = self.sp_fix.get(p)
                if f and f.action == spfix.RENAME:
                    keys.add(p)
        return keys

    def _sp_values(self, i):
        keys = self._sp_keys(i)
        tick = ("☑" if keys <= self.sp_tick else "☐") if keys else ""
        folder, _, name = i.rel.rpartition("/")
        return (tick, i.severity, i.problem, (name or i.rel) + ("\\" if i.is_dir else ""), i.detail,
                self._sp_fix_text(i), folder.replace("/", "\\") or "(top)")

    def _sp_fill(self):
        res = self.sp_res
        if res is None:
            return
        t = self.sp_tree
        t.delete(*t.get_children())
        self._sp_rows, self._sp_iids = {}, {}
        choice = self.sp_filter.get().rsplit(" (", 1)[0]
        needle = self.sp_search.get().strip().lower()
        self._sp_applied = (choice, needle)       # the filter the list shows (typing alone doesn't apply it)
        filtered = choice != "Everything" or bool(needle)
        self.sp_tick_btn.config(text="Tick suggested fixes in this list" if filtered else "Tick all suggested fixes")
        self.sp_untick_btn.config(text="Untick this list" if filtered else "Untick all")
        shown = total = 0
        tag = {spcheck.FAIL: "fail", spcheck.WARN: "warn", spcheck.NOTE: "note"}
        for i in res.issues:
            if not self._sp_match(i, choice, needle):
                continue
            total += 1
            if shown >= self.SP_SHOW_MAX:
                continue
            iid = t.insert("", "end", values=self._sp_values(i), tags=(tag[i.severity],))
            self._sp_rows[iid] = i
            self._sp_iids.setdefault(i.path, []).append(iid)
            shown += 1
        self.sp_count.config(text=(f"{total:,} shown" if shown == total else
                                   f"first {shown:,} of {total:,} shown - the report has them all"))
        self.sp_tb._schedule()
        rows = list(self._sp_rows.values())
        ui.fit_columns(self.sp_tree, {"prob": (i.problem for i in rows),
                                      "item": (i.rel.rpartition("/")[2] + "\\" for i in rows),
                                      "detail": (i.detail for i in rows),
                                      "folder": (i.rel.rpartition("/")[0] for i in rows),
                                      "fix": (self.sp_tree.set(iid, "fix") for iid in list(self._sp_rows)[:3000])})
        self._sp_detail()

    def _sp_refresh(self, keys):
        """Redraw the rows whose fix is one of these keys."""
        keys = set(keys)
        paths = set(keys) | {p for p, k in self.sp_via.items() if k in keys}
        if any(self.sp_fix.get(k) and self.sp_fix[k].is_dir for k in keys):
            # a folder rename changes the length (and tick) of every long path below it
            paths |= {i.path for i in self._sp_rows.values() if i.problem in spfix.LONG_PROBLEMS}
        texts = []
        for p in paths:
            for iid in self._sp_iids.get(p, ()):
                v = self._sp_values(self._sp_rows[iid])
                self.sp_tree.item(iid, values=v)
                texts.append(v[5])
        if texts:
            ui.fit_columns(self.sp_tree, {"fix": texts}, grow_only=True)
        self._sp_update_counts()

    def _sp_update_counts(self):
        fixes = [self.sp_fix[k] for k in self.sp_tick if self.sp_fix.get(k)]
        self.sp_apply_btn.config(text=f"Apply {len(fixes):,} ticked fix{'es' if len(fixes) != 1 else ''}…",
                                 state="normal" if fixes else "disabled")
        self.sp_foot._schedule()

    def _sp_click(self, e):
        if self.sp_tree.identify_region(e.x, e.y) == "cell" and self.sp_tree.identify_column(e.x) == "#1":
            iid = self.sp_tree.identify_row(e.y)
            if iid:
                self._sp_toggle([iid])
                return "break"

    def _sp_toggle(self, iids):
        keys = set()
        for iid in iids:
            if iid in self._sp_rows:
                keys |= self._sp_keys(self._sp_rows[iid])
        if not keys:
            return
        on = not keys <= self.sp_tick
        for k in keys:
            (self.sp_tick.add if on else self.sp_tick.discard)(k)
        self._sp_refresh(keys)

    def _sp_match(self, i, choice, needle) -> bool:
        if choice == "Has a suggested fix":
            if i.path not in self.sp_fix and i.path not in self.sp_via:
                return False
        elif choice != "Everything" and i.severity != choice and i.problem != choice:
            return False
        return not needle or needle in i.rel.lower()

    def _sp_tick_all(self, on):
        """Tick (or untick) the fixes of every row the Show / Path contains filter lets through - all of
        them, not only the first rows on screen. With no filter, that's every fix."""
        choice, needle = getattr(self, "_sp_applied", ("Everything", ""))
        if not self.sp_res:
            return
        keys = set()
        for i in self.sp_res.issues:
            if self._sp_match(i, choice, needle):
                keys |= self._sp_keys(i)
        before = set(self.sp_tick)
        if on:
            self.sp_tick |= keys
        else:
            self.sp_tick -= keys
        changed = before ^ self.sp_tick
        if len(changed) > 2000:
            self._sp_fill()
            self._sp_update_counts()
        else:
            self._sp_refresh(changed)

    def _sp_sel(self):
        s = self.sp_tree.selection()
        return self._sp_rows.get(s[0]) if s else None

    # --- the fix panel for the selected row
    def _sp_detail(self):
        for w in self.sp_opts.winfo_children():
            w.destroy()
        i = self._sp_sel()
        if not i:
            self.sp_info.config(text="Select a row to see the full path and choose how to fix it. Tick the box at the "
                                     "start of a row (or press Space) to include its fix, then Apply. Shift-click or "
                                     "Ctrl+A selects several rows; Space ticks them all.")
            self.sp_item_btns.pack_forget()
            return
        shown = i.path if len(i.path) <= 150 else "…" + i.path[-149:]
        self.sp_info.config(text=f"{shown}\n\n{i.severity}: {i.detail}"
                                 + (f"\n{i.length} characters on SharePoint" if i.length else ""))
        self.sp_item_btns.pack(anchor="w", pady=(8, 0))
        O = self.sp_opts
        ttk.Label(O, text="How to fix it", font=("Segoe UI Semibold", 11)).pack(anchor="w", pady=(0, 2))
        self._sp_ch = tk.StringVar(value="leave")
        self._sp_widgets = {}
        key = self._sp_key(i)
        cur = self.sp_fix.get(key) if key else None
        name = os.path.basename(i.path.rstrip("\\/"))

        def radio(value, text, parent=O):
            rb = ttk.Radiobutton(parent, text=text, value=value, variable=self._sp_ch, command=self._sp_choose)
            rb.pack(anchor="w", side="top" if parent is O else "left")
            return rb

        def entry_row(value, text, initial):
            r = ttk.Frame(O)
            r.pack(fill="x", anchor="w")
            radio(value, text, r)
            var = tk.StringVar(value=initial)
            e = ttk.Entry(r, textvariable=var, width=40)
            e.pack(side="left", padx=(6, 0), fill="x", expand=True)
            e.bind("<FocusIn>", lambda ev: (self._sp_ch.set(value), self._sp_choose()))
            var.trace_add("write", lambda *a: self._sp_ch.get() == value and self._sp_choose())
            return r, var

        if i.rel == ".":
            ttk.Label(O, text=i.fix or "No automatic fix.", foreground=MUTED).pack(anchor="w")
        elif i.problem in spfix.NAME_PROBLEMS:
            variants = spfix.name_variants(name, i.is_dir, i.top)
            self._sp_widgets["variants"] = variants
            for k, v in enumerate(variants):
                radio(f"v{k}", f"Rename to:  {v}" + ("   (suggested)" if k == 0 else ""))
            _, self._sp_custom = entry_row("custom", "Rename to:", cur.new_name if cur and cur.action == spfix.RENAME
                                           else (variants[0] if variants else name))
            if i.path in self.sp_fix and cur and cur.action != spfix.RENAME:
                radio("move", self._sp_fix_text(i))
            radio("leave", "Leave as it is")
            if cur and cur.action == spfix.RENAME:
                self._sp_ch.set(f"v{variants.index(cur.new_name)}" if cur.new_name in variants else "custom")
            elif cur:
                self._sp_ch.set("move")
        elif i.problem in spfix.QUARANTINE_PROBLEMS and not i.is_dir:
            radio("quarantine", "Move to the quarantine folder (can be undone)")
            radio("leave", "Leave as it is")
            self._sp_ch.set("quarantine" if cur else "leave")
        elif i.problem == "Blocked file type" and not i.is_dir:
            radio("zip", "Zip it - a .zip goes in its place and the original goes to quarantine")
            radio("quarantine", "Move it to the quarantine folder")
            radio("leave", "Leave as it is")
            self._sp_ch.set(cur.action if cur and cur.action in ("zip", "quarantine") else "leave")
        elif i.problem in spfix.LONG_PROBLEMS:
            n, limit = spfix.long_value(i)
            segs = i.rel.split("/")
            folders = segs if i.is_dir else segs[:-1]
            ttk.Label(O, text=f"{n} characters - {n - limit} too many. Shorten one of its folders (fixes everything "
                              f"inside it too) or the name itself.", foreground=MUTED).pack(anchor="w", pady=(0, 4))
            via = self.sp_via.get(i.path)
            if folders:
                r = ttk.Frame(O)
                r.pack(fill="x", anchor="w")
                radio("folder", "Shorten folder", r)
                labels = [f"{k + 1}. {s}" for k, s in enumerate(folders)]
                cb = ttk.Combobox(r, values=labels, state="readonly", width=28)
                cb.pack(side="left", padx=(6, 6))
                ttk.Label(r, text="to").pack(side="left")
                fvar = tk.StringVar()
                fe = ttk.Entry(r, textvariable=fvar, width=24)
                fe.pack(side="left", padx=(6, 0), fill="x", expand=True)
                idx = len(folders) - 1
                if via:
                    vr = os.path.relpath(via, self.sp_root).replace("\\", "/").split("/")
                    idx = min(len(vr), len(folders)) - 1
                else:     # suggest the longest folder name
                    idx = max(range(len(folders)), key=lambda k: len(folders[k]))
                cb.current(idx)
                vf = self.sp_fix.get(via) if via else None
                fvar.set(vf.new_name if vf else folders[idx])

                def pick(ev=None):
                    fvar.set(folders[cb.current()])
                    self._sp_ch.set("folder")
                    self._sp_choose()
                cb.bind("<<ComboboxSelected>>", pick)
                fe.bind("<FocusIn>", lambda ev: (self._sp_ch.set("folder"), self._sp_choose()))
                fvar.trace_add("write", lambda *a: self._sp_ch.get() == "folder" and self._sp_choose())
                self._sp_widgets.update(folders=folders, cb=cb, fvar=fvar)
            if not i.is_dir or not folders:
                _, self._sp_custom = entry_row("file", "Rename it to:",
                                               cur.new_name if cur and key == i.path and cur.action == spfix.RENAME
                                               else name)
            radio("leave", "Leave as it is")
            self._sp_ch.set("folder" if via else ("file" if cur and key == i.path else "leave"))
        else:
            ttk.Label(O, text=f"No automatic fix. {i.fix}", foreground=MUTED, wraplength=self.px(460),
                      justify="left").pack(anchor="w")
            return
        self._sp_status = ttk.Label(O, text="", foreground=MUTED)
        self._sp_status.pack(anchor="w", pady=(4, 0))
        self._sp_choose(apply=False)

    def _sp_choose(self, apply: bool = True):
        """The choice in the fix panel changed: check it, show what it does, and put it in the plan (ticked)."""
        i = self._sp_sel()
        if not i or not hasattr(self, "_sp_status"):
            return
        try:
            self._sp_status.winfo_exists()
        except tk.TclError:
            return
        ch = self._sp_ch.get()
        name = os.path.basename(i.path.rstrip("\\/"))
        ok_c, bad_c = "#1A7F37", "#C42B1C"
        msg, colour, changed = "", MUTED, set()
        old_key = self._sp_key(i)

        def set_fix(key, fix):
            if not apply:
                return
            self.sp_fix[key] = fix
            (self.sp_tick.add if fix else self.sp_tick.discard)(key)
            changed.add(key)

        def check(new, is_dir, top=False):
            fails, warns = spfix.check_name(new, is_dir, top)
            if new == name and ch != "folder":
                return False, "That's the name it has now"
            if fails:
                return False, "✗ Still not allowed: " + "; ".join(fails)
            return True, ("Allowed, but: " + "; ".join(warns)) if warns else ""

        if ch == "leave":
            if i.path in self.sp_via:
                if apply:
                    changed.add(self.sp_via.pop(i.path))
            else:
                set_fix(i.path, None)
            msg = "Nothing will be changed for this item."
        elif ch.startswith("v") or ch == "custom":
            new = self._sp_widgets["variants"][int(ch[1:])] if ch.startswith("v") else self._sp_custom.get().strip()
            ok, why = check(new, i.is_dir, i.top)
            if ok:
                set_fix(i.path, spfix.Fix(i.path, spfix.RENAME, new, i.is_dir))
                msg, colour = (why or "✓ Allowed") + "  ·  ticked", (ok_c if not why else "#9A6700")
            else:
                msg, colour = why, bad_c
                set_fix(i.path, None) if apply and ch == "custom" else None
        elif ch == "move":
            set_fix(i.path, spfix.default_fix(i) or self.sp_fix.get(i.path))
            msg = "✓ ticked"
        elif ch in ("quarantine", "zip"):
            set_fix(i.path, spfix.Fix(i.path, ch, is_dir=False))
            msg, colour = ("✓ ticked - quarantined files can be put back with Undo", ok_c)
        elif ch == "file":
            new = self._sp_custom.get().strip()
            ok, why = check(new, False)
            n, limit = spfix.long_value(i)
            n2 = n - len(name) + len(new)
            if ok and n2 <= limit:
                if apply and i.path in self.sp_via:
                    changed.add(self.sp_via.pop(i.path))
                set_fix(i.path, spfix.Fix(i.path, spfix.RENAME, new, False))
                msg, colour = f"✓ {n2} characters - fits  ·  ticked", ok_c
            else:
                msg, colour = (why if not ok else f"✗ {n2} characters - still {n2 - limit} too many"), bad_c
        elif ch == "folder":
            W = self._sp_widgets
            k = W["cb"].current()
            folder_rel = "/".join(W["folders"][:k + 1])
            folder = os.path.join(self.sp_root, *W["folders"][:k + 1])
            new = W["fvar"].get().strip()
            ok, why = check(new, True)
            if new == W["folders"][k]:
                ok, why = False, "Type a shorter name for this folder"
            n2, limit = self._sp_new_len(i, folder, new) if ok else (0, 0)
            if ok:
                if apply:
                    if i.path in self.sp_via:
                        changed.add(self.sp_via[i.path])
                    set_fix(folder, spfix.Fix(folder, spfix.RENAME, new, True))
                    under = 0
                    for x in self.sp_res.issues:   # everything inside that folder with a long path
                        if x.problem in spfix.LONG_PROBLEMS and (x.rel == folder_rel or x.rel.startswith(folder_rel + "/")):
                            self.sp_via[x.path] = folder
                            changed.add(x.path)
                            under += 1
                n2, limit, others = self._sp_len_after(i) if folder in self.sp_fix else (n2, limit, 0)
                fits = n2 <= limit
                msg = (f"{'✓' if fits else '✗'} {n2} characters{' - fits' if fits else f' - still {n2 - limit} too many'}"
                       + (f" (with {others} other rename{'s' if others != 1 else ''} on its path)" if others else "")
                       + f"  ·  renames folder {folder_rel!r}" + ("  ·  ticked" if apply else ""))
                colour = ok_c if fits else "#9A6700"
            else:
                msg, colour = why, bad_c
        if apply:
            if old_key:
                changed.add(old_key)
            changed.add(i.path)
            key = self._sp_key(i)
            if i.problem in spfix.LONG_PROBLEMS and key in self.sp_tick:
                keys = self._sp_keys(i)          # the other renames on this path go with it
                self.sp_tick |= keys
                changed |= keys
            self._sp_refresh(changed)
        self._sp_status.config(text=msg, foreground=colour)

    def _sp_apply(self):
        fixes = [self.sp_fix[k] for k in self.sp_tick if self.sp_fix.get(k)]
        if not fixes:
            return
        need_q = any(f.action != spfix.RENAME for f in fixes)
        quarantine = ""
        if need_q:
            quarantine = self._sp_quarantine_path(self.sp_root)
            if not quarantine:
                quarantine = self._ask_quarantine(self.sp_root, store=False)
                if not quarantine:
                    return
            self.v["sp_quarantine"].set(quarantine)
            self._save_settings()
        ren_f = sum(1 for f in fixes if f.action == spfix.RENAME and not f.is_dir)
        ren_d = sum(1 for f in fixes if f.action == spfix.RENAME and f.is_dir)
        q = sum(1 for f in fixes if f.action == spfix.QUARANTINE)
        z = sum(1 for f in fixes if f.action == spfix.ZIP)
        parts = [f"rename {ren_f:,} file(s)" if ren_f else "", f"rename {ren_d:,} folder(s)" if ren_d else "",
                 f"move {q:,} file(s) to quarantine" if q else "", f"zip {z:,} file(s)" if z else ""]
        if not messagebox.askyesno(
                APP, "Apply the ticked fixes? This will " + ", ".join(p for p in parts if p) + ".\n\n"
                     + (f"Quarantine folder: {quarantine}\n\n" if need_q else "")
                     + "Renaming changes paths: shortcuts, mapped favourites and links inside other documents "
                       "(for example Excel formulas that point at another workbook) that use the old names will "
                       "stop working.\n\nEvery change is recorded and can be undone. Files keep their dates, and "
                       "folders keep their Date modified.", icon="warning"):
            return
        self._busy("spfix", "Applying fixes")
        self._start_worker(worker.sharepoint_fix, (fixes, self.sp_root, quarantine, self.q, self.cancel))

    def _sp_fix_finished(self, results, manifest):
        self._idle()
        self.sp_manifest = manifest or self.sp_manifest
        done = [r for r in results if r.status == "Done"]
        errs = [r for r in results if r.status == "Error"]
        skipped = [r for r in results if r.status == "Skipped"]
        by = {}
        for r in done:
            by[spfix.ACTION_LABEL[r.action]] = by.get(spfix.ACTION_LABEL[r.action], 0) + 1
        text = (f"{len(done):,} fix(es) applied" + (": " + ", ".join(f"{k} {v:,}" for k, v in by.items()) if by else "")
                + (f"\n{len(skipped):,} skipped (no longer there)" if skipped else "")
                + (f"\n\n{len(errs):,} could not be done:\n" + "\n".join(
                    f"{os.path.basename(r.path)}: {r.detail}" for r in errs[:8]) if errs else "")
                + ("\n\n" + "\n".join(self.errors[:5]) if self.errors else "")
                + (f"\n\nThe record of changes (for Undo) is:\n{manifest}" if manifest else "")
                + "\n\nThe folder is checked again now.")
        (messagebox.showwarning if errs else messagebox.showinfo)(APP, text)
        self._sp_run(rerun=True)

    def _sp_copy(self):
        i = self._sp_sel()
        if i:
            self.clipboard_clear()
            self.clipboard_append(i.path)

    def _sp_export(self):
        if not self.sp_res:
            return
        p = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")],
                                         initialfile=f"sharepoint_check_{time.strftime('%Y%m%d_%H%M%S')}.csv")
        if p:
            try:
                spcheck.write_report(p, self.sp_res)
            except OSError as e:
                messagebox.showerror(APP, f"Couldn't save:\n{e}")

    # ------------------------------------------------------------------ projects: copy to a new location
    def _build_project(self, parent):
        import project
        self._project_mod = project
        P = self.pjv = {
            "source": tk.StringVar(), "dest": tk.StringVar(), "mode": tk.StringVar(value=project.MODES["lossless"]),
            "cap": tk.BooleanVar(value=False), "max_px": tk.StringVar(value="3840"), "min_mb": tk.StringVar(value="1"),
            "dedupe": tk.BooleanVar(value=True), "keep": tk.StringVar(value=dupes.KEEP_RULES["oldest"]),
            "acl": tk.BooleanVar(value=True), "mirror": tk.BooleanVar(value=True),
            "workers": tk.StringVar(value="Automatic"),
        }
        page = ui.ScrollFrame(parent)
        inner = self._centered(page, 880, top=30)
        ttk.Label(inner, text="Copy to a new location", font=("Segoe UI Semibold", 20)).pack(anchor="w")
        ui.WrapLabel(inner, text="Copies everything from the source to the destination - leaving out duplicates and "
                                 "shrinking PDFs and pictures on the way - and keeps the copy up to date: sync again "
                                 "as often as you like, and only new, changed and deleted files are handled. The "
                                 "source is never changed, so the old server keeps the original of every file.",
                     foreground=MUTED).pack(fill="x", pady=(2, 10))
        top = ttk.Frame(inner)
        top.pack(fill="x", pady=(0, 10))
        ttk.Button(top, text="Open a project…", command=self._project_open).pack(side="left")
        ttk.Button(top, text="New project", command=self._project_new).pack(side="left", padx=(8, 0))
        self.proj_label = ttk.Label(top, text="", foreground=MUTED)
        self.proj_label.pack(side="left", padx=(14, 0))

        def folder_row(label, key, title):
            ttk.Label(inner, text=label, font=("Segoe UI Semibold", 11)).pack(anchor="w", pady=(6, 2))
            r = ttk.Frame(inner)
            r.pack(fill="x")
            e = ttk.Entry(r, textvariable=P[key], font=("Segoe UI", 11), style="Fast.TEntry")
            e.pack(side="left", fill="x", expand=True)

            def pick():
                d = filedialog.askdirectory(title=title, initialdir=P[key].get() or None)
                if d:
                    P[key].set(os.path.normpath(d))
            b = ttk.Button(r, text="Browse…", command=pick)
            b.pack(side="left", padx=(8, 0))
            return e, b
        self.proj_src_w = folder_row("Source (copied from - only ever read)", "source", "Source folder")
        self.proj_dst_w = folder_row("Destination (copied to - the project is saved here)", "dest", "Destination folder")

        c = Card(inner)
        c.pack(fill="x", pady=(16, 10))
        r1 = ui.FlowFrame(c, gap=6)
        r1.pack(fill="x")
        r1.add(ttk.Checkbutton(r1, text="Leave out duplicates (exact and same-content copies)", variable=P["dedupe"]))
        k = ttk.Frame(r1)
        ttk.Label(k, text="Keep:").pack(side="left")
        ttk.Combobox(k, textvariable=P["keep"], state="readonly", width=20,
                     values=list(dupes.KEEP_RULES.values())[:4]).pack(side="left", padx=6)
        r1.add(k, space=16)
        ui.WrapLabel(c, text="Left-out copies are listed in the report with the copy that was kept. Look-alike "
                             "copies (re-scans, resized pictures) are always copied.",
                     foreground=MUTED).pack(fill="x", pady=(2, 8))
        r2 = ui.FlowFrame(c, gap=6)
        r2.pack(fill="x")
        r2.add(ttk.Label(r2, text="Shrink PDFs and pictures:"))
        r2.add(ttk.Combobox(r2, textvariable=P["mode"], state="readonly", width=22,
                            values=list(project.MODES.values()) + ["Off - copy them unchanged"]), space=4)
        cap = ttk.Frame(r2)
        ttk.Checkbutton(cap, text="Also scale pictures down to", variable=P["cap"]).pack(side="left")
        ttk.Spinbox(cap, from_=640, to=20000, increment=160, textvariable=P["max_px"], width=6).pack(side="left", padx=4)
        ttk.Label(cap, text="px").pack(side="left")
        r2.add(cap, space=16)
        r3 = ui.FlowFrame(c, gap=6)
        r3.pack(fill="x", pady=(8, 0))
        m = ttk.Frame(r3)
        ttk.Label(m, text="Only shrink or compare files larger than").pack(side="left")
        ttk.Spinbox(m, from_=0, to=10000, textvariable=P["min_mb"], width=5).pack(side="left", padx=4)
        ttk.Label(m, text="MB (smaller files are copied as they are)").pack(side="left")
        r3.add(m)
        w = ttk.Frame(r3)
        ttk.Label(w, text="Work on").pack(side="left")
        ttk.Combobox(w, textvariable=P["workers"], state="readonly", width=10,
                     values=["Automatic"] + [str(i) for i in range(1, parallel.max_workers() + 1)]).pack(side="left", padx=4)
        ttk.Label(w, text="files at a time").pack(side="left")
        r3.add(w, space=16)
        ttk.Checkbutton(c, text="Copy permissions and owner (needs an administrator or Backup Operator account to copy "
                                "owners)", variable=P["acl"]).pack(anchor="w", pady=(10, 0))
        ttk.Checkbutton(c, text="When a file is deleted from the source, remove it from the destination too (it is moved "
                                "to a recoverable 'Removed by re-sync' folder)", variable=P["mirror"]).pack(anchor="w", pady=(4, 0))

        self.proj_status = Card(inner)
        self.proj_status.pack(fill="x", pady=(0, 10))
        self.proj_status_title = ttk.Label(self.proj_status, text="Not run yet", font=("Segoe UI Semibold", 12))
        self.proj_status_title.pack(anchor="w")
        self.proj_status_text = ui.WrapLabel(self.proj_status, text="Choose the folders and click Preview to see what "
                                                                    "will happen, or Start copying.", foreground=MUTED)
        self.proj_status_text.pack(fill="x", pady=(4, 6))
        sb = ttk.Frame(self.proj_status)
        sb.pack(anchor="w")
        self.proj_rep_btn = ttk.Button(sb, text="Open report", state="disabled",
                                       command=lambda: open_path(self._proj_last_report))
        self.proj_rep_btn.pack(side="left")
        self.proj_dst_btn = ttk.Button(sb, text="Open destination", state="disabled",
                                       command=lambda: open_path(self.pjv["dest"].get()))
        self.proj_dst_btn.pack(side="left", padx=(8, 0))

        foot = ttk.Frame(inner)
        foot.pack(fill="x", pady=(6, 0))
        ttk.Button(foot, text="← Home", command=self._go_home).pack(side="left")
        self.proj_go = ttk.Button(foot, text="Start copying", style="Big.Accent.TButton",
                                  command=lambda: self._project_run(False))
        self.proj_go.pack(side="right")
        ttk.Button(foot, text="Preview", command=lambda: self._project_run(True)).pack(side="right", padx=(0, 10))
        self._proj_loaded = None
        self._proj_last_report = ""
        return page

    def _open_project_page(self):
        if self.activity:
            return
        if self._proj_loaded is None and self.v["last_project"].get():
            try:
                self._project_fill(self._project_mod.Project.load(self.v["last_project"].get()))
            except (OSError, ValueError):
                pass
        self.show("project")

    def _project_new(self):
        self._proj_loaded = None
        for key, val in (("source", ""), ("dest", ""), ("mode", self._project_mod.MODES["lossless"]), ("cap", False),
                         ("max_px", "3840"), ("min_mb", "1"), ("dedupe", True), ("keep", dupes.KEEP_RULES["oldest"]),
                         ("acl", True), ("mirror", True), ("workers", "Automatic")):
            self.pjv[key].set(val)
        self._project_status(None)

    def _project_open(self):
        p = filedialog.askopenfilename(title="Open a project (project.json in the destination's "
                                             f"'{self._project_mod.PROJECT_DIR}' folder)",
                                       filetypes=[("Project", "project.json"), ("JSON", "*.json")])
        if not p:
            return
        try:
            self._project_fill(self._project_mod.Project.load(p))
        except (OSError, ValueError, TypeError) as e:
            messagebox.showerror(APP, f"That is not a project file:\n{e}")

    def _project_fill(self, pj):
        mods = self._project_mod.MODES
        self._proj_loaded = pj
        P = self.pjv
        P["source"].set(pj.source); P["dest"].set(pj.dest)
        P["mode"].set(mods.get(pj.mode, "Off - copy them unchanged"))
        P["cap"].set(bool(pj.max_px)); P["max_px"].set(str(pj.max_px or 3840)); P["min_mb"].set(f"{pj.min_mb:g}")
        P["dedupe"].set(pj.dedupe); P["keep"].set(dupes.KEEP_RULES.get(pj.keep, dupes.KEEP_RULES["oldest"]))
        P["acl"].set(pj.acl); P["mirror"].set(pj.mirror)
        P["workers"].set(str(pj.workers) if pj.workers else "Automatic")
        self.v["last_project"].set(pj.dest)
        self._project_status(pj.runs[-1] if pj.runs else None)

    def _project_status(self, last, summary=None):
        """The status card: the last sync (or the summary of the one that just finished)."""
        has = self._proj_loaded is not None
        self.proj_label.config(text=f"Project: {self.pjv['dest'].get()}" if has else "New project (saved when you start)")
        for w in (self.proj_src_w + self.proj_dst_w):
            w.configure(state="disabled" if has else "normal")
        self.proj_go.config(text="Sync changes" if has and self._proj_loaded.runs else "Start copying")
        self.proj_dst_btn.config(state="normal" if has else "disabled")
        self.proj_rep_btn.config(state="normal" if self._proj_last_report else "disabled")
        if summary is not None:
            self.proj_status_title.config(text="Preview" if summary.get("preview") else f"Sync finished ({summary['when']})")
            text = "\n".join(self._project_mod.summary_text(summary))
            if not summary.get("preview"):
                text += (f"\n\nDestination now: {summary.get('dest_files', 0):,} files, "
                         f"{human(summary.get('dest_bytes', 0))}; {summary.get('left_total', 0):,} duplicates left out"
                         + (f"; {summary['errors_total']:,} files with errors (retried on the next sync)"
                            if summary.get("errors_total") else ""))
            self.proj_status_text.config(text=text)
        elif last:
            self.proj_status_title.config(text=f"Last sync: {last['when']}")
            self.proj_status_text.config(text=(
                f"{last['copied'] + last['shrunk']:,} copied ({last['shrunk']:,} shrunk, saved {human(last['saved'])}), "
                f"{last['left_out']:,} duplicates left out, {last['removed']:,} removed, {last['errors']:,} errors"
                + (f"\nStopped early: {last['stopped']}" if last.get("stopped") else "")
                + "\n\nClick Sync changes to copy what is new or changed since then."))
        else:
            self.proj_status_title.config(text="Not run yet")
            self.proj_status_text.config(text="Choose the folders and click Preview to see what will happen, "
                                              "or Start copying.")

    def _project_from_form(self):
        project = self._project_mod
        P = self.pjv
        src, dst = P["source"].get().strip().strip('"'), P["dest"].get().strip().strip('"')
        if not src or not dst:
            messagebox.showerror(APP, "Choose a source and a destination folder.")
            return None
        mode = next((k for k, v in project.MODES.items() if v == P["mode"].get()), "off")
        try:
            max_px = int(P["max_px"].get()) if P["cap"].get() else 0
            min_mb = float(P["min_mb"].get() or 0)
        except ValueError:
            messagebox.showerror(APP, "Check the picture size and file size numbers.")
            return None
        keep = next((k for k, v in dupes.KEEP_RULES.items() if v == P["keep"].get()), "oldest")
        try:
            workers = int(P["workers"].get())
        except ValueError:
            workers = 0
        pj = self._proj_loaded or project.Project(source=os.path.abspath(src), dest=os.path.abspath(dst),
                                                  created=time.strftime("%Y-%m-%d %H:%M"))
        pj.mode, pj.max_px, pj.min_mb, pj.dedupe, pj.keep = mode, max_px, min_mb, P["dedupe"].get(), keep
        pj.acl, pj.mirror, pj.workers = P["acl"].get(), P["mirror"].get(), workers
        return pj

    def _project_run(self, preview: bool, allow_mass_remove: bool = False):
        project = self._project_mod
        pj = self._project_from_form()
        if pj is None:
            return
        err = pj.check()
        if err:
            messagebox.showerror(APP, err)
            return
        if self._proj_loaded is None:
            if project.exists(pj.dest):
                if not messagebox.askyesno(APP, "The destination already has a project. Open it instead?"):
                    return
                self._project_fill(project.Project.load(pj.dest))
                return
            if os.path.isdir(pj.dest) and any(os.scandir(pj.dest)) and not messagebox.askyesno(
                    APP, f"The destination already has files in it:\n{pj.dest}\n\nFiles with the same name as a "
                         f"source file will be replaced by the copy. Other files are left alone. Continue?",
                    icon="warning"):
                return
            try:
                os.makedirs(pj.dest, exist_ok=True)
                pj.save()
            except OSError as e:
                messagebox.showerror(APP, f"Can't write to the destination:\n{e}")
                return
            self._proj_loaded = pj
        else:
            pj.save()
        self.v["last_project"].set(pj.dest)
        self._save_settings()
        self._proj_preview = preview
        self._busy("project", "Previewing the copy" if preview else "Copying to the new location", preview=preview)
        self._start_worker(worker.project_sync, (pj.dest, preview, allow_mass_remove, self.q, self.cancel))

    def _project_finished(self, s):
        self._idle()
        project = self._project_mod
        try:
            self._proj_loaded = project.Project.load(self.pjv["dest"].get())
        except (OSError, ValueError):
            pass
        self.show("project")
        if s is None:
            self._project_status(None)
            messagebox.showerror(APP, "The sync could not run:\n\n" + "\n".join(self.errors[:5]))
            return
        self._proj_last_report = s.get("report", "")
        self._project_status(None, s)
        if not s.get("preview") and s.get("to_remove") and s.get("held_back", "").endswith("confirm to remove them"):
            if messagebox.askyesno(APP, f"{s['to_remove']:,} files were deleted from the source since the last sync - "
                                        f"more than {project.MASS_REMOVE_FRACTION:.0%} of the destination.\n\n"
                                        f"Remove them from the destination too? They are moved to a 'Removed by "
                                        f"re-sync' folder in the project folder, so they can be recovered.",
                                   icon="warning"):
                self._project_run(False, allow_mass_remove=True)

    # ------------------------------------------------------------------ page 1: scan
    def _build_scan(self, parent):
        page = ui.ScrollFrame(parent)
        inner = self._centered(page, 880, top=40)

        ttk.Label(inner, text="Where are the files?", font=("Segoe UI Semibold", 20)).pack(anchor="w")
        ui.WrapLabel(inner, text="Choose a folder or a \\\\server\\share path. Nothing is changed during a scan.",
                     foreground=MUTED).pack(fill="x", pady=(2, 14))
        row = ttk.Frame(inner)
        row.pack(fill="x")
        ttk.Entry(row, textvariable=self.v["folder"], font=("Segoe UI", 11), style="Fast.TEntry").pack(
            side="left", fill="x", expand=True)
        ttk.Button(row, text="Browse…", command=lambda: self._pick_dir("folder", "Folder to scan")).pack(
            side="left", padx=(8, 0))
        row2 = ui.FlowFrame(inner, gap=6)
        row2.pack(fill="x", pady=(10, 0))
        row2.add(ttk.Checkbutton(row2, text="Include subfolders", variable=self.v["recurse"]))
        mb = ttk.Frame(row2)
        ttk.Label(mb, text="Skip files smaller than").pack(side="left")
        ttk.Spinbox(mb, from_=0, to=10000, textvariable=self.v["min_mb"], width=6).pack(side="left", padx=6)
        ttk.Label(mb, text="MB").pack(side="left")
        row2.add(mb, space=24)
        wk = ttk.Frame(row2)
        ttk.Label(wk, text="Work on").pack(side="left")
        ttk.Combobox(wk, textvariable=self.v["workers"], state="readonly", width=16,
                     values=[f"Automatic"] + [str(i) for i in range(1, parallel.max_workers() + 1)]).pack(
            side="left", padx=6)
        ttk.Label(wk, text=f"files at a time (this computer has {parallel.max_workers()} processors)").pack(side="left")
        row2.add(wk, space=24)
        row3 = ui.FlowFrame(inner, gap=6)
        row3.pack(fill="x", pady=(8, 24))
        row3.add(ttk.Label(row3, text="File types:"))
        row3.add(ttk.Checkbutton(row3, text="PDFs", variable=self.v["do_pdf"]), space=4)
        row3.add(ttk.Checkbutton(row3, text="Pictures (JPEG, TIFF, PNG, HEIC, BMP, GIF, WebP, camera RAW)",
                                 variable=self.v["do_pics"]), space=14)
        row3.add(ttk.Checkbutton(row3, text="Word & Excel (duplicates only)", variable=self.v["do_office"]), space=14)

        ttk.Label(inner, text="What should I look for?", font=("Segoe UI Semibold", 14)).pack(anchor="w", pady=(0, 8))
        c1 = Card(inner)
        c1.pack(fill="x", pady=(0, 10))
        ttk.Checkbutton(c1, text="Duplicates", variable=self.v["do_dupes"], style="Switch.TCheckbutton").pack(anchor="w")
        ui.WrapLabel(c1, text="Finds copies of the same document, spreadsheet or picture - even ones saved differently, "
                              "resized or in another format - and rates how sure it is for each one.",
                     foreground=MUTED).pack(fill="x", pady=(4, 6))
        vis = ttk.Frame(c1)
        vis.pack(fill="x", padx=(4, 0))
        ttk.Checkbutton(vis, variable=self.v["visual"]).pack(side="left", anchor="n")
        vl = ui.WrapLabel(vis, text="Also compare how pages and pictures look and what documents say (finds re-scans, "
                                    "resized and re-saved copies, and Word/Excel copies with different formatting; "
                                    "slower the first time, then remembered)")
        vl.pack(side="left", fill="x", expand=True)
        vl.bind("<Button-1>", lambda e: self.v["visual"].set(not self.v["visual"].get()))
        c2 = Card(inner)
        c2.pack(fill="x")
        ttk.Checkbutton(c2, text="Files that can be shrunk", variable=self.v["do_shrink"],
                        style="Switch.TCheckbutton").pack(anchor="w")
        ui.WrapLabel(c2, text="Measures how much each PDF, JPEG, TIFF or PNG could be compressed without changing what "
                              "it contains. Files keep their format and name.",
                     foreground=MUTED).pack(fill="x", pady=(4, 6))
        cap = ui.FlowFrame(c2, gap=4)
        cap.pack(fill="x", padx=(4, 0))
        cap.add(ttk.Checkbutton(cap, text="Also scale down pictures larger than", variable=self.v["pic_cap"]))
        cap.add(ttk.Spinbox(cap, from_=640, to=20000, increment=160, textvariable=self.v["pic_max_px"], width=6))
        cap.add(ttk.Label(cap, text="pixels on the long side"))
        ui.WrapLabel(c2, text="Keeps each picture's shape (aspect ratio), metadata and format. 3840 is 4K - plenty for "
                              "screens and prints up to A3. This does change the pixels, so it is off unless you tick it. "
                              "Black & white scans are never scaled.",
                     foreground=MUTED).pack(fill="x", padx=(32, 0), pady=(2, 0))

        bar = ttk.Frame(inner)
        bar.pack(fill="x", pady=(26, 0))
        ttk.Button(bar, text="← Home", command=self._go_home).pack(side="left")
        ttk.Button(bar, text="Scan", style="Big.Accent.TButton", command=self._scan).pack(side="right")
        return page

    def _ask_quarantine(self, root: str = "", store: bool = True) -> str:
        """No quarantine folder set: offer one on the same share, or let the user pick."""
        sug = engine.suggested_quarantine(root or self.scan_root)
        ans = messagebox.askyesnocancel(
            APP, f"No quarantine folder is set for {'the duplicates' if not root else 'files that are moved out'}."
                 "\n\nUse this folder?\n\n"
                 f"{sug}\n\nYes - use it (created if needed)\nNo - choose another folder\nCancel - go back",
            icon="question")
        if ans is None:
            return ""
        if ans is False:
            d = filedialog.askdirectory(title="Quarantine folder", initialdir=os.path.dirname(sug) or None)
            if not d:
                return ""
            sug = os.path.normpath(d)
        if store:
            self.v["quarantine"].set(sug)
        return sug

    def _pick_dir(self, key, title):
        d = filedialog.askdirectory(title=title, initialdir=self.v[key].get() or None)
        if d:
            self.v[key].set(os.path.normpath(d))

    # ------------------------------------------------------------------ page 2: review
    def _build_review(self, parent):
        page = ttk.Frame(parent, padding=(20, 14, 20, 14))
        tiles = ttk.Frame(page)
        tiles.pack(fill="x")
        self.t_found = Stat(tiles, "Files found")
        self.t_dupes = Stat(tiles, "Duplicates")
        self.t_shrink = Stat(tiles, "Can be shrunk")
        for i, t in enumerate((self.t_found, self.t_dupes, self.t_shrink)):
            t.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 10, 0))
            tiles.columnconfigure(i, weight=1, uniform="tiles")

        foot = ui.FlowFrame(page)
        foot.pack(side="bottom", fill="x")     # packed before the tabs so it is never squeezed off-screen
        self.nb = ui.Pivot(page)
        self.nb.pack(fill="both", expand=True, pady=(12, 10))
        self.tab_dupes = self._build_dupes_tab(self.nb)
        self.tab_shrink = self._build_shrink_tab(self.nb)
        self.nb.add(self.tab_dupes, text="Duplicates")
        self.nb.add(self.tab_shrink, text="Shrink")

        foot.add(ttk.Button(foot, text="← Scan again", command=lambda: self.show("scan")))
        foot.add(ttk.Button(foot, text="Export list…", command=self._export))
        foot.add(ttk.Button(foot, text="Next: choose what to do  →", style="Big.Accent.TButton",
                            command=lambda: (self._prepare_run_page(), self.show("run"))), right=True)
        self.review_note = ttk.Label(page, text="", foreground=MUTED)
        return page

    def _build_dupes_tab(self, nb):
        tab = ttk.Frame(nb, padding=(0, 10, 0, 0))
        tb = ui.FlowFrame(tab)
        tb.pack(fill="x", pady=(0, 8))
        keep = ttk.Frame(tb)
        ttk.Label(keep, text="Keep:").pack(side="left")
        self.keep_cb = ttk.Combobox(keep, values=list(dupes.KEEP_RULES.values()), state="readonly", width=24)
        self.keep_cb.set(dupes.KEEP_RULES.get(self.v["keep_rule"].get(), dupes.KEEP_RULES["oldest"]))
        self.keep_cb.pack(side="left", padx=(6, 0))
        self.keep_cb.bind("<<ComboboxSelected>>", lambda e: self._keep_rule_changed())
        tb.add(keep)
        self.keep_tb = tb
        self.keep_folder = ttk.Entry(tb, textvariable=self.v["keep_folder"], width=22)
        self.keep_apply = tb.add(ttk.Button(tb, text="Apply to all groups", command=self._apply_keep_rule))
        show = ttk.Frame(tb)
        ttk.Label(show, text="Show:").pack(side="left")
        self.filter_cb = ttk.Combobox(show, values=list(FILTERS), state="readonly", width=32)
        self.filter_cb.set("All matches")
        self.filter_cb.bind("<<ComboboxSelected>>", lambda e: self._fill_dupes())
        self.filter_cb.pack(side="left", padx=(6, 0))
        tb.add(show, space=10)
        tb.add(ttk.Button(tb, text="Tick sure matches", command=lambda: self._dup_tick("sure")), right=True)
        tb.add(ttk.Button(tb, text="Untick all", command=lambda: self._dup_tick("none")), right=True)

        pw = ttk.PanedWindow(tab, orient="horizontal")
        pw.pack(fill="both", expand=True)
        cols = ("act", "match", "size", "modified", "where", "notes")
        left, self.dt = ui.table(pw, dict(columns=cols, show="tree headings", selectmode="browse"))
        self.dt.heading("#0", text="File")
        self.dt.column("#0", width=self.px(220), minwidth=self.px(140), stretch=True)
        for c, h, w, a in (("act", "Action", 95, "w"), ("match", "Match", 150, "w"), ("size", "Size", 105, "e"),
                           ("modified", "Modified", 125, "w"), ("where", "Folder", 140, "w"), ("notes", "Notes", 130, "w")):
            self.dt.heading(c, text=h)
            self.dt.column(c, width=self.px(w), minwidth=self.px(min(w, 80)), anchor=a, stretch=c in ("where",))
        self.dt.tag_configure("group", font=("Segoe UI Semibold", 10))
        self.dt.tag_configure("keep", foreground="#1A7F37")
        self.dt.tag_configure("remove", foreground="#C42B1C")
        self.dt.bind("<Button-1>", self._dup_click)
        self.dt.bind("<Button-3>", self._dup_menu)
        self.dt.bind("<<TreeviewSelect>>", lambda e: self._dup_selected())
        self.dt.bind("<space>", lambda e: self._dup_toggle_selected())
        pw.add(left, weight=3)

        right = ttk.Frame(pw, padding=(14, 0, 0, 0), width=self.px(390))
        pw.add(right, weight=1)
        # packed first so it always keeps its space; the preview images give way on short windows
        ui.WrapLabel(right, text="★ kept   ☑ removed   ☐ left alone\n"
                                 "Only Exact and Same content are ticked for you; tick others after checking.",
                     foreground=MUTED).pack(fill="x", side="bottom", pady=(10, 0))
        ttk.Label(right, text="Compare", font=("Segoe UI Semibold", 13)).pack(anchor="w")
        thumbs = ttk.Frame(right)
        thumbs.pack(fill="x", pady=8)
        self.pv = []
        for i, cap in enumerate(("Copy that is kept", "Selected copy")):
            f = ttk.Frame(thumbs)
            f.grid(row=0, column=i, padx=(0, 12), sticky="new")
            thumbs.columnconfigure(i, weight=1, uniform="pv")
            ttk.Label(f, text=cap, foreground=MUTED).pack(anchor="w")
            img = ttk.Label(f, text="", anchor="center")
            img.pack(anchor="w", pady=4)
            name = ui.WrapLabel(f, text="")
            name.pack(fill="x")
            self.pv.append((img, name))
        self.pv_reason = ui.WrapLabel(right, text="Select a duplicate to compare it with the copy that is kept.",
                                      foreground=MUTED)
        self.pv_reason.pack(fill="x", pady=(6, 10))
        b = ui.FlowFrame(right, gap=6)
        b.pack(fill="x")
        self.pv_keep = b.add(ttk.Button(b, text="Keep this copy instead", command=self._make_keeper))
        b.add(ttk.Button(b, text="Open", command=lambda: self._sel_path() and open_path(self._sel_path())))
        b.add(ttk.Button(b, text="Show in folder", command=lambda: self._sel_path() and reveal(self._sel_path())))
        self.dup_empty = ttk.Label(tab, text="", foreground=MUTED, font=("Segoe UI", 12))
        return tab

    def _build_shrink_tab(self, nb):
        tab = ttk.Frame(nb, padding=(0, 10, 0, 0))
        tb = ui.FlowFrame(tab, gap=6)
        tb.pack(fill="x", pady=(0, 8))
        tb.add(ttk.Button(tb, text="Tick suggested", command=lambda: self._tick("suggested")))
        tb.add(ttk.Button(tb, text="Tick all", command=lambda: self._tick("all")))
        tb.add(ttk.Button(tb, text="Untick all", command=lambda: self._tick("none")))
        tb.add(ttk.Label(tb, text="Click a row's box (or press Space) to tick it. Double-click to show it in its folder.",
                         foreground=MUTED), space=8)
        cols = (("sel", "", 36, "center"), ("file", "File", 300, "w"), ("type", "Type", 55, "w"),
                ("size", "Size", 90, "e"), ("desc", "Details", 250, "w"), ("pot", "Potential", 90, "center"),
                ("sugg", "Suggested", 130, "w"), ("status", "Result", 150, "w"), ("new", "New size", 90, "e"),
                ("saved", "Saved", 120, "e"))
        self.shrink_cols = cols
        f, self.st = ui.table(tab, dict(columns=[c[0] for c in cols], show="headings", selectmode="extended"))
        f.pack(fill="both", expand=True)
        for cid, head, w, anc in cols:
            self.st.heading(cid, text=head, command=lambda c=cid: self._sort_by(c))
            self.st.column(cid, width=self.px(w), minwidth=self.px(min(w, 60 if cid != "file" else 200)),
                           anchor=anc, stretch=cid == "file")
        self.st.tag_configure("skip", foreground="#8A8A8A")
        self.st.tag_configure("ok", foreground="#1A7F37")
        self.st.tag_configure("err", foreground="#C42B1C")
        self.st.bind("<Button-1>", self._shrink_click)
        self.st.bind("<space>", lambda e: self._toggle(self.st.selection()))
        self.st.bind("<Double-1>", lambda e: (self.st.identify_row(e.y) and
                                              reveal(self.rows[self.st.identify_row(e.y)]["a"].path)))
        self.st.bind("<<TreeviewSelect>>", lambda e: self._shrink_detail())
        self.shrink_detail = ui.WrapLabel(tab, text="", foreground=MUTED)
        self.shrink_detail.pack(fill="x", pady=(6, 0))
        return tab

    # ------------------------------------------------------------------ page 3: run options
    def _build_run(self, parent):
        page = ttk.Frame(parent)
        foot = ui.FlowFrame(page, padding=(30, 10, 30, 18), gap=18)
        foot.pack(side="bottom", fill="x")
        ttk.Separator(page).pack(side="bottom", fill="x")
        scroller = ui.ScrollFrame(page)
        scroller.pack(fill="both", expand=True)
        inner = ttk.Frame(scroller.inner, padding=(30, 18, 30, 10))
        inner.pack(fill="both", expand=True)
        ttk.Label(inner, text="What should happen?", font=("Segoe UI Semibold", 20)).pack(anchor="w")
        ui.WrapLabel(inner, text="Duplicates are dealt with first, then the remaining files are shrunk.",
                     foreground=MUTED).pack(fill="x", pady=(2, 14))
        cols = ttk.Frame(inner)
        cols.pack(fill="x")
        self.run_cols = cols
        self._run_stacked = None

        # duplicates card
        self.c_dup = Card(cols, "Duplicates")
        self.c_dup_info = ui.WrapLabel(self.c_dup, text="", foreground=MUTED)
        self.c_dup_info.pack(fill="x", pady=(2, 10))
        for val, label, desc in (
                ("quarantine", "Move to a quarantine folder (recommended)",
                 "Files are moved, not deleted. Every move is recorded so it can be undone."),
                ("quarantine_link", "Move to quarantine and leave a shortcut",
                 "Anyone opening the old location is taken to the copy that was kept."),
                ("delete", "Delete permanently",
                 "Cannot be undone. Files on network shares skip the Recycle Bin.")):
            ttk.Radiobutton(self.c_dup, text=label, value=val, variable=self.v["dup_action"],
                            command=self._dup_action_changed).pack(anchor="w", pady=(4, 0))
            ui.WrapLabel(self.c_dup, text=desc, foreground=MUTED).pack(fill="x", padx=(28, 0))
        self.qrow = ttk.Frame(self.c_dup)
        self.qrow.pack(fill="x", pady=(14, 0))
        ttk.Label(self.qrow, text="Quarantine folder").pack(anchor="w")
        r = ttk.Frame(self.qrow)
        r.pack(fill="x", pady=4)
        ttk.Entry(r, textvariable=self.v["quarantine"], style="Fast.TEntry").pack(side="left", fill="x", expand=True)
        ttk.Button(r, text="Browse…", command=lambda: self._pick_dir("quarantine", "Quarantine folder")).pack(
            side="left", padx=(6, 0))
        ui.WrapLabel(self.qrow, text="Tip: use a folder outside the scanned folder, on the same drive or share "
                                     "(moves are then instant).", foreground=MUTED).pack(fill="x")

        # shrink card
        self.c_shr = Card(cols, "Shrink")
        self.c_shr_info = ui.WrapLabel(self.c_shr, text="", foreground=MUTED)
        self.c_shr_info.pack(fill="x", pady=(2, 10))
        for val, label, desc in (
                ("lossless", "Lossless", "Pixels stay bit-for-bit identical. Biggest wins on black & white scans and uncompressed TIFFs."),
                ("visual", "Visually lossless", "Much smaller colour/grey scans and high-quality photos. Looks the same; pixels change slightly.")):
            ttk.Radiobutton(self.c_shr, text=label, value=val, variable=self.v["mode"]).pack(anchor="w", pady=(4, 0))
            ui.WrapLabel(self.c_shr, text=desc, foreground=MUTED).pack(fill="x", padx=(28, 0))
        ttk.Label(self.c_shr, text="Back up originals to (recommended)").pack(anchor="w", pady=(14, 0))
        r = ttk.Frame(self.c_shr)
        r.pack(fill="x", pady=4)
        ttk.Entry(r, textvariable=self.v["backup"], style="Fast.TEntry").pack(side="left", fill="x", expand=True)
        ttk.Button(r, text="Browse…", command=lambda: self._pick_dir("backup", "Backup folder for originals")).pack(
            side="left", padx=(6, 0))
        self.adv_btn = ttk.Button(self.c_shr, text="", style="Toolbutton", command=self._toggle_adv)
        self.adv_btn.pack(anchor="w", pady=(10, 0))
        self.adv = ttk.Frame(self.c_shr)
        a1 = ui.FlowFrame(self.adv, gap=4)
        a1.pack(fill="x", pady=2)
        a1.add(ttk.Label(a1, text="Visually lossless: downsample PDF images above"))
        a1.add(ttk.Spinbox(a1, from_=150, to=2400, increment=50, textvariable=self.v["over_dpi"], width=5))
        a1.add(ttk.Label(a1, text="dpi to"))
        a1.add(ttk.Spinbox(a1, from_=100, to=1200, increment=50, textvariable=self.v["target_dpi"], width=5))
        a1.add(ttk.Label(a1, text="dpi"))
        a2 = ui.FlowFrame(self.adv, gap=4)
        a2.pack(fill="x", pady=2)
        a2.add(ttk.Label(a2, text="JPEG quality (PDF images and photos)"))
        a2.add(ttk.Spinbox(a2, from_=50, to=100, textvariable=self.v["quality"], width=4))
        a2.add(ttk.Checkbutton(a2, text="Store colour scans that are really grey as grey", variable=self.v["gray"]),
               space=10)
        a3 = ui.FlowFrame(self.adv, gap=4)
        a3.pack(fill="x", pady=2)
        a3.add(ttk.Label(a3, text="Only replace a file if it shrinks by at least"))
        a3.add(ttk.Spinbox(a3, from_=0, to=90, textvariable=self.v["min_pct"], width=4))
        a3.add(ttk.Label(a3, text="%"))
        a3.add(ttk.Checkbutton(a3, text="Leave PDF/A files alone", variable=self.v["skip_pdfa"]), space=10)
        self._show_adv(self.v["show_adv"].get())

        foot.add(ttk.Button(foot, text="← Back to review", command=lambda: self.show("review")))
        foot.add(ttk.Checkbutton(foot, text="Preview only - measure and list what would happen, change nothing",
                                 variable=self.v["dry_run"], style="Switch.TCheckbutton",
                                 command=self._update_run_btn), right=True)
        self.run_btn = foot.add(ttk.Button(foot, text="Run", style="Big.Accent.TButton", command=self._run), right=True)
        self._update_run_btn()
        cols.bind("<Configure>", self._run_reflow, add="+")
        self._run_reflow()
        return page

    def _run_reflow(self, e=None):
        """Cards side by side when there is room, stacked when the window is narrow."""
        w = e.width if e else self.px(1300)
        stacked = w < self.px(860)
        if stacked == self._run_stacked:
            return
        self._run_stacked = stacked
        cols, gap = self.run_cols, self.px(10)
        if stacked:
            cols.columnconfigure(1, weight=0, uniform="")
            cols.columnconfigure(0, weight=1, uniform="")
            self.c_dup.grid(row=0, column=0, sticky="nsew", padx=0, pady=(0, gap))
            self.c_shr.grid(row=1, column=0, sticky="nsew", padx=0, pady=0)
        else:
            cols.columnconfigure(0, weight=1, uniform="c")
            cols.columnconfigure(1, weight=1, uniform="c")
            self.c_dup.grid(row=0, column=0, sticky="nsew", padx=(0, gap), pady=0)
            self.c_shr.grid(row=0, column=1, sticky="nsew", padx=(gap, 0), pady=0)

    def _toggle_adv(self):
        self.v["show_adv"].set(not self.v["show_adv"].get())
        self._show_adv(self.v["show_adv"].get())

    def _show_adv(self, on):
        self.adv_btn.config(text=("▾ Advanced settings" if on else "▸ Advanced settings"))
        if on:
            self.adv.pack(anchor="w", fill="x", pady=(4, 0))
        else:
            self.adv.pack_forget()

    def _dup_action_changed(self):
        on = self.v["dup_action"].get() != "delete"
        for w in self.qrow.winfo_children():
            for c in [w] + list(w.winfo_children()):
                try:
                    c.configure(state="normal" if on else "disabled")
                except tk.TclError:
                    pass

    def _update_run_btn(self):
        self.run_btn.config(text="Run preview" if self.v["dry_run"].get() else "Run now")

    def _prepare_run_page(self):
        n_d, b_d = self._dup_plan_size()
        looks = sum(1 for j in self._dup_jobs() if j.tier not in dupes.AUTO_TIERS)
        if not self.groups and not self.v["do_dupes"].get():
            self.c_dup_info.config(text="Duplicates were not part of this scan.")
        else:
            self.c_dup_info.config(text=(f"{n_d} file(s) ticked for removal, freeing {human(b_d)}."
                                         + (f" {looks} of them are look-alike or possible matches you ticked by hand."
                                            if looks else "")) if n_d else "No duplicates are ticked.")
        todo = [d for d in self.rows.values() if d["sel"] and not d["a"].skip_reason
                and not self.dup_sel.get(d["a"].path)]
        cap = self._max_px()
        cap_txt = (f" Pictures larger than {cap} px on the long side are scaled down (set on the Scan page)."
                   if cap else "")
        self.c_shr_info.config(text=(f"{len(todo)} file(s) ticked, {human(sum(d['a'].size for d in todo))} in total.{cap_txt}"
                                     if todo else ("No files are ticked." if self.rows else
                                                   "Shrinking was not part of this scan.")))
        self._dup_action_changed()

    # ------------------------------------------------------------------ results page
    def _build_results(self, parent):
        page = ttk.Frame(parent, padding=(30, 18, 30, 18))
        self.res_title = ttk.Label(page, text="Done", font=("Segoe UI Semibold", 20))
        self.res_title.pack(anchor="w")
        self.res_sub = ui.WrapLabel(page, text="", foreground=MUTED)
        self.res_sub.pack(fill="x", pady=(2, 14))
        tiles = ttk.Frame(page)
        tiles.pack(fill="x")
        self.r_total = Stat(tiles, "Space freed")
        self.r_dupes = Stat(tiles, "Duplicates")
        self.r_shrink = Stat(tiles, "Shrunk")
        for i, t in enumerate((self.r_total, self.r_dupes, self.r_shrink)):
            t.grid(row=0, column=i, sticky="nsew", padx=(0 if i == 0 else 10, 0))
            tiles.columnconfigure(i, weight=1, uniform="tiles")
        foot = ui.FlowFrame(page, gap=6)
        foot.pack(side="bottom", fill="x", pady=(14, 0))
        ttk.Label(page, text="Details", font=("Segoe UI Semibold", 13)).pack(anchor="w", pady=(18, 6))
        f, self.rt = ui.table(page, dict(columns=("what", "status", "saved", "detail"), show="tree headings"))
        f.pack(fill="both", expand=True)
        self.rt.heading("#0", text="File")
        self.rt.column("#0", width=self.px(360), minwidth=self.px(200), stretch=True)
        for c, h, w in (("what", "Step", 110), ("status", "Result", 120), ("saved", "Saved", 110), ("detail", "Detail", 420)):
            self.rt.heading(c, text=h)
            self.rt.column(c, width=self.px(w), minwidth=self.px(min(w, 90)), stretch=c == "detail")
        self.rt.tag_configure("err", foreground="#C42B1C")
        foot.add(ttk.Button(foot, text="New scan", command=lambda: self.show("scan")))
        foot.add(ttk.Button(foot, text="Back to review", command=lambda: self.show("review")))
        self.b_report = foot.add(ttk.Button(foot, text="Open report",
                                            command=lambda: self.last_report and open_path(self.last_report)))
        self.b_quar = foot.add(ttk.Button(foot, text="Open quarantine folder",
                                          command=lambda: self.manifest and reveal(self.manifest)))
        self.b_undo = foot.add(ttk.Button(foot, text="Undo duplicate removal", command=lambda: self._restore(self.manifest)))
        self.res_foot = foot
        self.b_real = foot.add(ttk.Button(foot, text="Run for real now", style="Big.Accent.TButton",
                                          command=self._run_for_real), right=True)
        return page

    # ------------------------------------------------------------------ busy view
    def _build_busy(self, parent):
        page = ttk.Frame(parent)
        box = ttk.Frame(page)
        box.place(relx=0.5, rely=0.47, anchor="center")
        self.busy_title = ttk.Label(box, text="Working…", font=("Segoe UI Semibold", 18))
        self.busy_title.pack(pady=(0, 2))
        self.busy_sub = ttk.Label(box, text="", font=("Segoe UI Semibold", 11))
        self.busy_sub.pack(pady=(0, 10))
        self.anim = anim.CrushAnimation(box, caption=lambda: self.busy_line, zoom=1.6 * self.k)
        self.anim.set_dark(self.v["theme"].get() == "dark", animate=False)
        self.anim.pack()
        self.busy_prog = ttk.Progressbar(box, length=int(anim.W * 1.6 * self.k), mode="indeterminate")
        self.busy_prog.pack(pady=(14, 6))
        self.busy_status = ttk.Label(box, text="", foreground=MUTED, anchor="center")
        self.busy_status.pack(fill="x")
        self.busy_stop = ttk.Button(box, text="Stop", command=self._stop)
        self.busy_stop.pack(pady=(12, 0))
        self._busy_box = box
        page.bind("<Configure>", self._busy_fit, add="+")
        return page

    def _busy_fit(self, e):
        """Shrink or grow the cartoon so the whole busy view always fits the window."""
        other = self._busy_box.winfo_reqheight() - self.anim.winfo_reqheight()
        z = min((e.height - other - self.px(30)) / anim.H, (e.width - self.px(40)) / anim.W, 1.6 * self.k)
        z = max(round(z, 2), 0.6)
        if abs(z - self.anim.zoom) > 0.04:
            self.anim.set_zoom(z)
            self.busy_prog.configure(length=int(anim.W * z))
        self.busy_status.configure(wraplength=max(int(anim.W * z), 200))

    def _busy(self, what: str, title: str, preview: bool = False):
        self.activity = what
        self.errors = []
        self.busy_title.config(text=title)
        if preview:
            self.busy_sub.config(text="✓  Preview only - nothing is being changed", foreground="#1A7F37")
        elif what == "run":
            self.busy_sub.config(text="Changing files - Stop finishes the current file safely first",
                                 foreground="#C42B1C" if self.v["theme"].get() == "light" else "#FF99A4")
        else:
            self.busy_sub.config(text={"scan": "Nothing is changed while scanning",
                                       "spcheck": "Read only - nothing is changed"}.get(what, ""), foreground=MUTED)
        self.busy_preview = preview
        self.busy_status.config(text="")
        self._last_prog = time.monotonic()
        self.busy_line = ("", "")
        self.busy_prog.config(mode="indeterminate", value=0)
        self.busy_prog.start(12)
        self.busy_stop.config(state="normal", text="Stop")
        if what == "spfix":
            self.busy_sub.config(text="Renaming and moving files - every change is recorded so it can be undone",
                                 foreground="#C42B1C" if self.v["theme"].get() == "light" else "#FF99A4")
        if what == "project" and not preview:
            self.busy_sub.config(text="Copying to the destination - the source is only read. Stop finishes the "
                                      "current files safely; sync again to carry on.", foreground=MUTED)
        self.anim.start("rummage" if what in ("scan", "restore", "spcheck") else ("rehearse" if preview else "crush"))
        self.show("busy")

    def _idle(self):
        self.activity = ""
        self.anim.stop()
        self.busy_prog.stop()

    def _stop(self):
        self.cancel.set()
        self.busy_stop.config(state="disabled", text="Stopping after the current file…")

    def _start_worker(self, target, args):
        self.cancel.clear()
        self._dead_polls = 0
        # not a daemon: it starts its own worker processes (see parallel.py)
        self.worker = self._mp.Process(target=target, args=args, daemon=False)
        self.worker.start()

    # ------------------------------------------------------------------ scan
    def _rel(self, path):
        try:
            r = os.path.relpath(path, self.scan_root)
            return path if r.startswith("..") else r
        except ValueError:
            return path

    def _scan(self):
        root = self.v["folder"].get().strip().strip('"')
        if not root or not os.path.isdir(root):
            messagebox.showerror(APP, "Choose a folder that exists.")
            return
        types = tuple(t for t, k in (("pdf", "do_pdf"), ("pictures", "do_pics"), ("office", "do_office")) if self.v[k].get())
        tasks = {"dupes": self.v["do_dupes"].get(), "shrink": self.v["do_shrink"].get(), "visual": self.v["visual"].get(),
                 "types": types, "max_px": self._max_px(), "workers": self._workers()}
        if tasks["max_px"] is None:
            messagebox.showerror(APP, "Enter the picture size cap as a whole number of pixels (at least 100).")
            return
        if not types:
            messagebox.showinfo(APP, "Choose at least one file type: PDFs, pictures or Word & Excel.")
            return
        if not tasks["dupes"] and not tasks["shrink"]:
            messagebox.showinfo(APP, "Turn on at least one thing to look for.")
            return
        try:
            min_bytes = int(float(self.v["min_mb"].get()) * 1048576)
        except ValueError:
            min_bytes = 0
        self._save_settings()
        self.scan_root = os.path.normpath(root)
        self.rows.clear()
        self.st.delete(*self.st.get_children())
        self.groups, self.dup_sel, self.dup_results, self.manifest = [], {}, [], ""
        self.scan_tasks = tasks
        exclude = [self.v["quarantine"].get(), self.v["backup"].get()]
        self._busy("scan", "Scanning")
        self._start_worker(worker.scan, (root, self.v["recurse"].get(), min_bytes, tasks, exclude, self.q, self.cancel))

    def _fit_shrink(self):
        vals = [self._values(d) for d in self.rows.values()]
        idx = {c[0]: k for k, c in enumerate(self.shrink_cols)}
        ui.fit_columns(self.st, {c: (v[idx[c]] for v in vals) for c in ("file", "desc", "status", "saved")})

    def _scan_finished(self):
        self.scanned = True
        self._apply_keep_rule(quiet=True)
        self._fill_dupes()
        self._update_review()
        self._fit_shrink()
        self._idle()
        self.nb.select(self.tab_dupes if self.scan_tasks.get("dupes") else self.tab_shrink)
        self.show("review")
        if self.errors:
            messagebox.showwarning(APP, "\n".join(self.errors[:5]))

    # ------------------------------------------------------------------ duplicates review
    def _keep_rule_key(self):
        label = self.keep_cb.get()
        return next((k for k, v in dupes.KEEP_RULES.items() if v == label), "oldest")

    def _keep_rule_changed(self):
        k = self._keep_rule_key()
        self.v["keep_rule"].set(k)
        if k == "folder":
            if not self.keep_tb.has(self.keep_folder):
                self.keep_tb.add(self.keep_folder, after=self.keep_cb.master)
        elif self.keep_tb.has(self.keep_folder):
            self.keep_tb.remove(self.keep_folder)

    def _auto_ticks(self, g):
        rel = g.relations()
        for m in g.members:
            t = rel.get(m.path, ("", 0, ""))[0]
            self.dup_sel[m.path] = m.path != g.keeper and t in dupes.AUTO_TIERS

    def _apply_keep_rule(self, quiet=False):
        rule, pref = self._keep_rule_key(), self.v["keep_folder"].get()
        for g in self.groups:
            g.keeper = dupes.choose_keeper(g, rule, pref)
            self._auto_ticks(g)
        if not quiet:
            self._fill_dupes()
            self._update_review()

    def _dup_tick(self, how):
        for g in self.groups:
            if how == "sure":
                self._auto_ticks(g)
            else:
                for m in g.members:
                    self.dup_sel[m.path] = False
        self._fill_dupes()
        self._update_review()

    def _fill_dupes(self):
        t = self.dt
        open_state = {iid: t.item(iid, "open") for iid in t.get_children()}
        t.delete(*t.get_children())
        self._dup_iids.clear()
        want = FILTERS.get(self.filter_cb.get())
        if not self.groups:
            msg = ("No duplicates found." if getattr(self, "scan_tasks", {}).get("dupes")
                   else "Duplicates were not part of this scan.")
            t.insert("", "end", text=msg)
            return
        many = len(self.groups) > 40
        for g in self.groups:
            rel = g.relations()
            if want and not any(r[0] in want for p, r in rel.items() if p != g.keeper):
                continue
            gi = f"g{g.gid}"
            self._insert_group(g, rel, "end", open_state.get(gi, not many))
        members = [m.path for g in self.groups for m in g.members]
        ui.fit_columns(t, {"#0": (os.path.basename(p) for p in members),
                           "where": ((os.path.dirname(self._rel(p)) or ".") for p in members)}, indent=24)

    def _insert_group(self, g, rel, index, is_open):
        """One group's header row and member rows (used for the whole list and for one-group refreshes)."""
        t = self.dt
        others = [(p, rel[p]) for p in rel if p != g.keeper]
        free = sum(g.member(p).size for p, _ in others if self.dup_sel.get(p))
        gi = f"g{g.gid}"
        t.insert("", index, iid=gi, text=os.path.basename(g.keeper), open=is_open, tags=("group",),
                 values=("", f"{dupes.TIER_LABEL[g.tier]} · {g.confidence}%", f"{human(free)} to free" if free else "",
                         "", f"{len(g.members)} copies", "⚠ permissions differ" if g.acl_differs else ""))
        self._dup_iids[gi] = ("g", g)
        order = [g.keeper] + sorted((p for p, _ in others), key=lambda p: -rel[p][1])
        for k, p in enumerate(order):
            m = g.member(p)
            keep = p == g.keeper
            sel = self.dup_sel.get(p, False)
            tier, conf, reason = rel.get(p, ("", 0, ""))
            notes = []
            if m.signed:
                notes.append("signed")
            if g.acl_differs and m.acl and len({x.acl for x in g.members if x.acl}) > 1:
                notes.append("own permissions")
            mi = f"m{g.gid}_{k}"
            t.insert(gi, "end", iid=mi, text=os.path.basename(p),
                     tags=("keep",) if keep else (("remove",) if sel else ()),
                     values=("★ Keep" if keep else ("☑ Remove" if sel else "☐ Leave"),
                             "" if keep else f"{dupes.TIER_LABEL.get(tier, tier)} · {conf}%",
                             human(m.size), fmt_time(m.mtime_ns), os.path.dirname(self._rel(p)) or ".",
                             ", ".join(notes)))
            self._dup_iids[mi] = ("m", g, p)

    def _dup_click(self, e):
        iid = self.dt.identify_row(e.y)
        if not iid or self.dt.identify_column(e.x) != "#1":
            return
        info = self._dup_iids.get(iid)
        if info and info[0] == "m":
            _, g, p = info
            if p != g.keeper:
                self.dup_sel[p] = not self.dup_sel.get(p, False)
                self._refresh_group(g, select=iid)
                return "break"

    def _dup_toggle_selected(self):
        info = self._dup_iids.get(self.dt.focus())
        if info and info[0] == "m" and info[2] != info[1].keeper:
            self.dup_sel[info[2]] = not self.dup_sel.get(info[2], False)
            self._refresh_group(info[1], select=self.dt.focus())

    def _refresh_group(self, g, select=None):
        """Redraw just this group (fast even with thousands of groups); the whole list if it isn't shown."""
        y = self.dt.yview()[0]
        gi = f"g{g.gid}"
        if self.dt.exists(gi):
            index, is_open = self.dt.index(gi), self.dt.item(gi, "open")
            self.dt.delete(gi)
            for iid in [i for i, x in self._dup_iids.items() if x[1] is g]:
                del self._dup_iids[iid]
            self._insert_group(g, g.relations(), index, is_open)
        else:
            self._fill_dupes()
        self.dt.yview_moveto(y)
        if select and self.dt.exists(select):
            self.dt.selection_set(select)
            self.dt.focus(select)
        self._update_review(paths=[m.path for m in g.members])

    def _dup_menu(self, e):
        iid = self.dt.identify_row(e.y)
        info = self._dup_iids.get(iid)
        if not info or info[0] != "m":
            return
        self.dt.selection_set(iid)
        m = tk.Menu(self, tearoff=0)
        m.add_command(label="Keep this copy", command=self._make_keeper)
        m.add_command(label="Open", command=lambda: open_path(info[2]))
        m.add_command(label="Show in folder", command=lambda: reveal(info[2]))
        m.tk_popup(e.x_root, e.y_root)

    def _sel_info(self):
        return self._dup_iids.get(self.dt.focus() or (self.dt.selection() or [""])[0])

    def _sel_path(self):
        info = self._sel_info()
        if not info:
            return ""
        return info[2] if info[0] == "m" else info[1].keeper

    def _make_keeper(self):
        info = self._sel_info()
        if not info or info[0] != "m":
            return
        g, p = info[1], info[2]
        if p == g.keeper:
            return
        old, g.keeper = g.keeper, p
        self._auto_ticks(g)
        self._just_kept = (g.gid, p, old)
        # stay on the copy that was kept before, so the panel compares new keeper vs. old one
        self._refresh_group(g)
        old_iid = next((i for i, x in self._dup_iids.items() if x[0] == "m" and x[2] == old), None)
        if old_iid:
            self.dt.selection_set(old_iid)
            self.dt.focus(old_iid)
            self.dt.see(old_iid)
        self._dup_selected()

    def _dup_selected(self):
        info = self._sel_info()
        if not info:
            return
        g = info[1]
        if info[0] == "m":
            p = info[2]
        else:
            rel = g.relations()
            p = max((x for x in rel if x != g.keeper), key=lambda x: rel[x][1], default=g.keeper)
        rel = g.relations()
        tier, conf, reason = rel.get(p, ("keeper", 101, ""))
        for (img, name), path in zip(self.pv, (g.keeper, p)):
            name.config(text=f"{self._rel(path)}\n{human(g.member(path).size)} · {fmt_time(g.member(path).mtime_ns)}")
            img.config(image="", text="Loading preview…")
            img._path = path
            self._thumb(path)
        if p == g.keeper:
            self.pv_reason.config(text="This is the copy that is kept. Select another copy to compare.")
        else:
            warn = ""
            if g.acl_differs:
                warn = ("\n⚠ The copies in this group have different folder permissions - some people may be able "
                        "to open one copy but not the other.")
            self.pv_reason.config(text=f"{dupes.TIER_LABEL.get(tier, tier)} · {conf}% sure\n{reason}{warn}")
        jk = getattr(self, "_just_kept", None)
        if jk and jk[0] == g.gid and jk[1] == g.keeper and jk[2] == p:
            self.pv_reason.config(text=f"✓ Now keeping {self._rel(g.keeper)} - this copy will be removed if ticked\n"
                                       + self.pv_reason.cget("text"))
        self.pv_keep.config(state="normal" if info[0] == "m" and p != g.keeper else "disabled")

    def _thumb(self, path):
        if path in self._thumbs:
            self._show_thumb(path)
            return

        def job():
            if office.kind_of(path):
                try:
                    im = office.thumbnail(path, 170)
                except Exception:
                    im = None
                self._thumb_q.put((path, im))
                return
            if pictures.is_picture(path):
                try:
                    im = pictures.thumbnail(path, 170)
                except Exception:
                    im = None
                self._thumb_q.put((path, im))
                return
            try:
                import pypdfium2 as pdfium
                doc = pdfium.PdfDocument(path)
                try:
                    page = doc[0]
                    scale = 170 / max(page.get_width(), 1)
                    im = page.render(scale=scale).to_pil().convert("RGB")
                    page.close()
                finally:
                    doc.close()
            except Exception:
                im = None
            self._thumb_q.put((path, im))
        self._thumb_pool.submit(job)

    def _show_thumb(self, path):
        for img, _ in self.pv:
            if getattr(img, "_path", None) == path:
                ph = self._thumbs.get(path)
                if ph is None:
                    img.config(image="", text="(no preview)")
                else:
                    img.config(image=ph, text="")

    # ------------------------------------------------------------------ shrink review
    def _values(self, d):
        a, r = d["a"], d.get("r")
        dup = self.dup_sel.get(a.path)
        vals = {
            "sel": "–" if dup else ("☑" if d["sel"] else "☐"),
            "file": self._rel(a.path), "type": a.type_label, "size": human(a.size),
            "desc": (f"{a.describe} · {a.mb_per_page:.2f} MB/page" if a.kind == "pdf" and a.pages else a.describe),
            "pot": a.potential, "sugg": a.suggestion,
            "status": "Duplicate - removed first" if dup and not r else (r.status if r else ""),
            "new": human(r.new) if r and r.new else "",
            "saved": f"{human(r.saved)} ({r.saved_pct:.0f}%)" if r and r.saved > 0 else "",
        }
        return [vals[c[0]] for c in self.shrink_cols]

    def _tags(self, d):
        r = d.get("r")
        if d["a"].skip_reason or self.dup_sel.get(d["a"].path):
            return ("skip",)
        if r and r.status == "Error":
            return ("err",)
        if r and r.status in ("Saved", "Dry run"):
            return ("ok",)
        return ()

    def _refresh_row(self, iid):
        d = self.rows[iid]
        self.st.item(iid, values=self._values(d), tags=self._tags(d))

    def _refresh_rows(self):
        for iid in self.rows:
            self._refresh_row(iid)

    def _shrink_click(self, e):
        if self.st.identify_region(e.x, e.y) == "cell" and self.st.identify_column(e.x) == "#1":
            iid = self.st.identify_row(e.y)
            if iid:
                self._toggle([iid])
                return "break"

    def _toggle(self, iids):
        for iid in iids:
            d = self.rows[iid]
            if d["a"].skip_reason and not d["sel"]:
                continue
            d["sel"] = not d["sel"]
            self._refresh_row(iid)
        self._update_review()

    def _tick(self, how):
        for iid, d in self.rows.items():
            d["sel"] = (how == "all" and not d["a"].skip_reason) or \
                       (how == "suggested" and d["a"].potential in ("High", "Medium"))
            self._refresh_row(iid)
        self._update_review()

    def _shrink_detail(self):
        sel = self.st.selection()
        if not sel:
            return
        d = self.rows[sel[0]]
        a, r = d["a"], d.get("r")
        if a.kind == "pdf":
            enc = ", ".join(f"{k}×{v}" for k, v in a.encodings.most_common()) or "-"
            bits = [f"Images: {a.images} ({enc})", f"highest resolution {a.max_dpi:.0f} dpi" if a.max_dpi else "",
                    f"flags: {a.flags}" if a.flags else "", (r.detail if r else a.error)]
        else:
            bits = [f"{a.type_label} {a.describe}", f"flags: {a.flags}" if a.flags else "", (r.detail if r else a.error)]
        self.shrink_detail.config(text="   ·   ".join(b for b in bits if b))

    def _sort_by(self, col):
        key_fn = {"size": lambda d: d["a"].size,
                  "pot": lambda d: {"High": 3, "Medium": 2, "Low": 1}.get(d["a"].potential, 0),
                  "new": lambda d: (d["r"].new if d.get("r") else 0),
                  "saved": lambda d: (d["r"].saved if d.get("r") else 0), "sel": lambda d: d["sel"]}.get(col)
        numeric = key_fn is not None
        if not numeric:
            idx = [c[0] for c in self.shrink_cols].index(col)
            key_fn = lambda d, i=idx: str(self._values(d)[i]).lower()  # noqa: E731
        desc = (not self._sort[1]) if self._sort[0] == col else numeric
        self._sort = (col, desc)
        for n, iid in enumerate(sorted(self.rows, key=lambda i: key_fn(self.rows[i]), reverse=desc)):
            self.st.move(iid, "", n)

    def _dup_jobs(self):
        jobs = []
        for g in self.groups:
            rel = g.relations()
            k = g.member(g.keeper)
            for m in g.members:
                if m.path != g.keeper and self.dup_sel.get(m.path):
                    tier, conf, _ = rel.get(m.path, ("possible", 0, ""))
                    jobs.append(dupes.RemovalJob(m.path, g.keeper, tier, conf, m.size, m.mtime_ns, k.mtime_ns))
        return jobs

    def _dup_plan_size(self):
        n = b = 0
        for g in self.groups:
            for m in g.members:
                if m.path != g.keeper and self.dup_sel.get(m.path):
                    n += 1
                    b += m.size
        return n, b

    def _update_review(self, paths=None):
        """Refresh the summary tiles; Shrink rows for `paths` only (all rows when None)."""
        n, size = self.found[:2]
        kinds = self.found[2] if len(self.found) > 2 else {}
        split = " · ".join(f"{kinds[k]:,} {w}" for k, w in (("pdf", "PDFs"), ("pictures", "pictures"), ("office", "Word/Excel")) if kinds.get(k))
        nl = kinds.get("n_links", 0)
        self.t_found.set(f"{n:,}", f"{split + ' · ' if split else ''}{human(size)} in total"
                                   f"{f' · {nl:,} folder link(s) skipped' if nl else ''}")
        if self.groups:
            sure = sum(1 for g in self.groups if g.tier in dupes.AUTO_TIERS)
            n_d, b_d = self._dup_plan_size()
            self.t_dupes.set(f"{len(self.groups):,} groups", f"{sure} sure · {len(self.groups) - sure} to review · "
                                                             f"{human(b_d)} ticked to free")
        else:
            self.t_dupes.set("None" if getattr(self, "scan_tasks", {}).get("dupes") else "-",
                             "no duplicates found" if getattr(self, "scan_tasks", {}).get("dupes") else "not scanned")
        if self.rows:
            hm = [d for d in self.rows.values() if d["a"].potential in ("High", "Medium")]
            ticked = [d for d in self.rows.values() if d["sel"] and not self.dup_sel.get(d["a"].path)]
            self.t_shrink.set(f"{len(hm):,} file{'s' if len(hm) != 1 else ''}", f"high or medium potential · {len(ticked)} ticked "
                                                    f"({human(sum(d['a'].size for d in ticked))})")
        else:
            self.t_shrink.set("-", "not scanned" if not getattr(self, "scan_tasks", {}).get("shrink") else "nothing found")
        self.nb.tab(self.tab_dupes, text=f"  Duplicates ({len(self.groups)})  ")
        self.nb.tab(self.tab_shrink, text=f"  Shrink ({len(self.rows)})  ")
        if paths is None:
            self._refresh_rows()
        else:
            by_path = {d["a"].path: iid for iid, d in self.rows.items()} if self.rows else {}
            for p in paths:
                if p in by_path:
                    self._refresh_row(by_path[p])

    # ------------------------------------------------------------------ run
    def _opts(self):
        try:
            target = int(self.v["target_dpi"].get())
            return engine.Options(
                mode=self.v["mode"].get(), target_dpi=target,
                downsample_above=max(int(self.v["over_dpi"].get()) / target, 1.0),
                jpeg_quality=int(self.v["quality"].get()), gray_detect=self.v["gray"].get(),
                min_saving_pct=float(self.v["min_pct"].get()), dry_run=self.v["dry_run"].get(),
                backup_dir=self.v["backup"].get().strip(), scan_root=self.scan_root, skip_pdfa=self.v["skip_pdfa"].get(),
                pic_max_px=self._max_px() or 0)
        except ValueError:
            messagebox.showerror(APP, "Check the numbers under Advanced settings.")
            return None

    def _workers(self) -> int:
        """Worker processes to use: the setting, or automatic (processors - 1, at most 8)."""
        try:
            return max(1, min(int(self.v["workers"].get()), parallel.max_workers()))
        except ValueError:
            return parallel.default_workers()

    def _eta(self, label, i, n) -> str:
        """'about 2 h 10 min left', from the rate since this step started (blank until it is reliable)."""
        now = time.monotonic()
        st = getattr(self, "_eta_state", None)
        if st is None or st[0] != label or i < st[3]:
            self._eta_state = (label, now, i, i)
            return ""
        lbl, t0, i0, _ = st
        self._eta_state = (lbl, t0, i0, i)
        done, secs = i - i0, now - t0
        if done < 5 or secs < 10 or i >= n:
            return ""
        left = (n - i) * secs / done
        if left < 90:
            return "less than 2 min left"
        m = int(left // 60)
        return f"about {m // 60} h {m % 60:02d} min left" if m >= 60 else f"about {m} min left"

    def _max_px(self):
        """The picture size cap in pixels, 0 when off, None when the number is not valid."""
        if not self.v["pic_cap"].get():
            return 0
        try:
            n = int(float(self.v["pic_max_px"].get()))
        except ValueError:
            return None
        return n if n >= 100 else None

    def _run(self):
        opts = self._opts()
        if opts is None:
            return
        jobs = self._dup_jobs()
        shrink = [(iid, d["a"].path) for iid, d in self.rows.items()
                  if d["sel"] and not d["a"].skip_reason and not self.dup_sel.get(d["a"].path)]
        if not jobs and not shrink:
            messagebox.showinfo(APP, "Nothing is ticked. Go back to Review and tick duplicates or files to shrink.")
            return
        action = self.v["dup_action"].get()
        quarantine = self.v["quarantine"].get().strip()
        dry = self.v["dry_run"].get()
        if jobs and action != "delete":
            if not quarantine:
                quarantine = self._ask_quarantine()
                if not quarantine:
                    return
            qn = os.path.normcase(os.path.abspath(quarantine))
            if qn.startswith(os.path.normcase(os.path.abspath(self.scan_root)) + os.sep):
                if not messagebox.askyesno(APP, "The quarantine folder is inside the scanned folder. It will be "
                                                "skipped by future scans, but a folder outside is clearer. Continue?"):
                    return
            if not dry:
                os.makedirs(quarantine, exist_ok=True)
        if opts.backup_dir and not os.path.isdir(opts.backup_dir):
            messagebox.showerror(APP, "The backup folder does not exist.")
            return
        if not dry:
            lines = []
            if jobs:
                b = sum(j.size for j in jobs)
                looks = sum(1 for j in jobs if j.tier not in dupes.AUTO_TIERS)
                acl = sum(1 for g in self.groups if g.acl_differs and any(self.dup_sel.get(m.path) for m in g.members))
                lines.append(f"• {dupes.ACTIONS[action]}: {len(jobs)} duplicate(s), {human(b)}")
                if looks:
                    lines.append(f"   including {looks} look-alike/possible match(es) you ticked by hand")
                if acl:
                    lines.append(f"   ⚠ {acl} group(s) have copies with different permissions")
            if shrink:
                lines.append(f"• Shrink {len(shrink)} file(s) - "
                             f"{'lossless' if opts.mode == 'lossless' else 'visually lossless'}"
                             f"{f', pictures over {opts.pic_max_px} px scaled down' if opts.pic_max_px else ''}"
                             f"{'' if opts.backup_dir else ' - NO backup of originals'}")
            msg = "This will change files:\n\n" + "\n".join(lines) + "\n\nContinue?"
            icon = "warning"
            if jobs and action == "delete":
                msg = ("PERMANENT DELETE - files on network shares do not go to the Recycle Bin and cannot be "
                       "restored by this tool.\n\n") + msg
            if not messagebox.askyesno(APP, msg, icon=icon):
                return
        self._save_settings()
        for d in self.rows.values():
            d["r"] = None
        self.dup_results, self.manifest = [], ""
        self.run_started = time.strftime("%Y%m%d_%H%M%S")
        self.run_dry = dry
        plan = dict(dup_jobs=jobs, dup_action=action, quarantine=quarantine, scan_root=self.scan_root,
                    dry_run=dry, shrink_jobs=shrink, opts=opts, workers=self._workers())
        self._busy("run", "Previewing" if dry else "Working", preview=dry)
        self._start_worker(worker.run, (plan, self.q, self.cancel))

    def _run_for_real(self):
        self.v["dry_run"].set(False)
        self._update_run_btn()
        self._run()

    def _run_finished(self):
        self._idle()
        dry = self.run_dry
        removed = [r for r in self.dup_results if r.status in ("Quarantined", "Deleted", "Would remove")]
        freed_d = sum(r.size for r in removed)
        res = [d["r"] for d in self.rows.values() if d.get("r")]
        ok = [r for r in res if r.status in ("Saved", "Dry run")]
        freed_s = sum(r.saved for r in ok)
        errs = [r for r in res if r.status == "Error"] + [r for r in self.dup_results if r.status == "Error"]
        self.res_title.config(text=("Preview complete" if dry else ("Stopped" if self.cancel.is_set() else "Done"))
                              + (" - with some errors" if errs else ""))
        self.res_sub.config(text=("Nothing was changed. This is what a real run would do."
                                  if dry else "Duplicates were handled first, then the remaining files were shrunk."))
        self.r_total.set(human(freed_d + freed_s), "could be freed" if dry else "freed")
        verb = {"quarantine": "moved to quarantine", "quarantine_link": "moved to quarantine (shortcuts left)",
                "delete": "deleted"}.get(self.v["dup_action"].get(), "removed")
        self.r_dupes.set(f"{len(removed)} files", f"{human(freed_d)} {'would be ' + verb if dry else verb}"
                         if self.dup_results else "none ticked")
        self.r_shrink.set(f"{len(ok)} files", f"{human(freed_s)} {'could be saved' if dry else 'saved'}")
        rt = self.rt
        rt.delete(*rt.get_children())
        for r in self.dup_results:
            rt.insert("", "end", text=self._rel(r.path), tags=("err",) if r.status == "Error" else (),
                      values=("Duplicate", r.status, human(r.size) if r in removed else "", r.detail))
        for iid, d in self.rows.items():
            r = d.get("r")
            if r:
                rt.insert("", "end", text=self._rel(r.path), tags=("err",) if r.status == "Error" else (),
                          values=("Shrink", r.status, human(r.saved) if r.saved > 0 else "", r.detail))
        shown = [r for r in self.dup_results] + [d["r"] for d in self.rows.values() if d.get("r")]
        ui.fit_columns(rt, {"#0": (self._rel(r.path) for r in shown), "detail": (r.detail for r in shown),
                            "status": (r.status for r in shown)})
        self.last_report = self._autosave_report()
        has_q = bool(self.manifest) and self.v["dup_action"].get() != "delete" and not dry
        for b, on in ((self.b_quar, has_q), (self.b_undo, has_q), (self.b_report, bool(self.last_report))):
            b.config(state="normal" if on else "disabled")
        if dry and not self.res_foot.has(self.b_real):
            self.res_foot.add(self.b_real, right=True)
        elif not dry and self.res_foot.has(self.b_real):
            self.res_foot.remove(self.b_real)
        self._update_review()
        self._fit_shrink()
        self.show("results")
        if self.errors:
            messagebox.showwarning(APP, "\n".join(self.errors[:5]))

    # ------------------------------------------------------------------ restore
    def _restore(self, manifest=None):
        if self.activity:
            return
        if not manifest:
            manifest = filedialog.askopenfilename(
                title="Choose a quarantine run's manifest.csv, or a ..._sharepoint_fixes.csv record",
                initialdir=self.v["quarantine"].get() or engine.reports_dir(),
                filetypes=[("Records of changes", "manifest.csv *_sharepoint_fixes.csv"), ("CSV", "*.csv")])
            if not manifest:
                return
        if spfix.is_manifest(manifest):
            if not messagebox.askyesno(APP, f"Undo the OneDrive / SharePoint fixes recorded in\n{manifest}?\n\n"
                                            "Renamed items get their old names back, and moved or zipped files go "
                                            "back where they were."):
                return
            self._restore_kind = "sp"
            if manifest == self.sp_manifest:
                self.sp_manifest = ""
            self._busy("restore", "Undoing fixes")
            self._start_worker(worker.sharepoint_undo, (manifest, self.q, self.cancel))
            return
        self._restore_kind = ""
        if not messagebox.askyesno(APP, f"Put the files listed in\n{manifest}\nback where they came from "
                                        f"(and remove any shortcuts left in their place)?"):
            return
        self._busy("restore", "Restoring")
        self._start_worker(worker.restore, (manifest, self.q, self.cancel))

    # ------------------------------------------------------------------ queue
    def _quiet_note(self):
        """After a long quiet spell, say the work is still going (big files can take minutes each)."""
        if self.worker is None or not self.worker.is_alive():
            return
        quiet = time.monotonic() - getattr(self, "_last_prog", time.monotonic())
        try:
            text = self.busy_status.cget("text")
        except tk.TclError:
            return
        base = text.split("\n⏳")[0]
        if quiet < 30:
            if base != text:
                self.busy_status.config(text=base)
            return
        m = int(quiet // 60)
        note = (f"\n⏳ Still working - {f'{m} min' if m else 'over 30 s'} on the current file(s). "
                f"Large files can take several minutes each.")
        if text != base + note:
            self.busy_status.config(text=base + note)

    def _poll(self):
        try:
            while True:
                msg = self.q.get_nowait()
                kind = msg[0]
                if kind == "progress":
                    label, i, n, path = msg[1:]
                    self._last_prog = time.monotonic()
                    self.busy_title.config(text=label)
                    if n:
                        if str(self.busy_prog.cget("mode")) != "determinate":
                            self.busy_prog.stop()
                            self.busy_prog.config(mode="determinate")
                        self.busy_prog.config(maximum=n, value=i)
                        eta = self._eta(label, i, n)
                        self.busy_status.config(text=f"{i:,} of {n:,}{'  ·  ' + eta if eta else ''}  ·  "
                                                     f"{self._rel(path)}"[:160])
                        self.busy_line = (f"{label}… {i}/{n}", self.busy_line[1])
                    else:
                        if str(self.busy_prog.cget("mode")) != "indeterminate":
                            self.busy_prog.config(mode="indeterminate")
                            self.busy_prog.start(12)
                        self.busy_status.config(text="")
                        self.busy_line = (f"{label}…", self.busy_line[1])
                elif kind == "step":
                    path, n, total, s = msg[1:]
                    self.busy_status.config(text=f"{n:,} of {total:,}  ·  {self._rel(path)}  ·  {s}"[:140])
                elif kind == "found":
                    self.found = (msg[1], msg[2], msg[3] if len(msg) > 3 else {})
                elif kind == "analysed":
                    a = msg[1]
                    d = {"a": a, "sel": a.potential in ("High", "Medium"), "r": None}
                    iid = self.st.insert("", "end", values=())
                    self.rows[iid] = d
                    self._refresh_row(iid)
                elif kind == "dupgroups":
                    self.groups = msg[1]
                elif kind == "dupresults":
                    self.dup_results, self.manifest = msg[1], msg[2]
                    freed = sum(r.size for r in self.dup_results if r.status in ("Quarantined", "Deleted", "Would remove"))
                    self.busy_line = (self.busy_line[0], f"Duplicates: {human(freed)}")
                elif kind == "result":
                    iid, r = msg[1], msg[2]
                    self.rows[iid]["r"] = r
                    saved = sum(d["r"].saved for d in self.rows.values() if d.get("r") and
                                d["r"].status in ("Saved", "Dry run"))
                    self.busy_line = (self.busy_line[0], f"Shrunk: {human(saved)}")
                elif kind == "restored":
                    restored, skipped, msgs = msg[1:]
                    self._restore_result = (restored, skipped, msgs)
                elif kind == "error":
                    self.errors.append(msg[1])
                elif kind == "spfixdone":
                    self.worker = None
                    if self._closing:
                        self.destroy()
                        return
                    self._sp_fix_finished(msg[1], msg[2])
                elif kind == "spdone":
                    self.worker = None
                    if self._closing:
                        self.destroy()
                        return
                    self._sp_finished(msg[1])
                elif kind == "projectdone":
                    self.worker = None
                    if self._closing:
                        self.destroy()
                        return
                    self._project_finished(msg[1])
                elif kind in ("scandone", "rundone", "restoredone"):
                    self.worker = None
                    if self._closing:
                        self.destroy()
                        return
                    if kind == "scandone":
                        self._scan_finished()
                    elif kind == "rundone":
                        self._run_finished()
                    else:
                        self._idle()
                        r = getattr(self, "_restore_result", (0, 0, []))
                        if getattr(self, "_restore_kind", "") == "sp":
                            self._restore_kind = ""
                            messagebox.showinfo(APP, f"Undid {r[0]} change(s)." + (
                                f"\n{r[1]} not undone:\n" + "\n".join(r[2][:8]) if r[1] else "")
                                + ("\n\n" + "\n".join(self.errors) if self.errors else ""))
                            if getattr(self, "sp_root", "") and os.path.isdir(self.sp_root):
                                self._sp_run(rerun=True)
                            else:
                                self._go_home()
                            continue
                        self._go_home() if not self.scanned else self.show("review")
                        messagebox.showinfo(APP, f"Restored {r[0]} file(s)." + (
                            f"\n{r[1]} not restored:\n" + "\n".join(r[2][:8]) if r[1] else "") +
                            ("\n\n" + "\n".join(self.errors) if self.errors else ""))
        except queue.Empty:
            pass
        try:
            while True:
                path, im = self._thumb_q.get_nowait()
                if im is not None:
                    from PIL import ImageTk
                    self._thumbs[path] = ImageTk.PhotoImage(im)
                else:
                    self._thumbs[path] = None
                self._show_thumb(path)
        except queue.Empty:
            pass
        self._quiet_note()
        if self.worker is not None and not self.worker.is_alive():
            self._dead_polls += 1
            if self._dead_polls > 6:
                code = self.worker.exitcode
                self.worker = None
                act = self.activity
                self._idle()
                if self._closing:
                    self.destroy()
                    return
                messagebox.showerror(APP, f"The background worker stopped unexpectedly (exit code {code}).")
                self.show({"project": "project", "spcheck": "spcheck", "spfix": "spresults"}.get(act, "review" if self.scanned else "scan"))
        self.after(120, self._poll)

    # ------------------------------------------------------------------ reports
    def _report_rows(self):
        out = []
        for r in self.dup_results:
            out.append({"path": r.path, "suggestion": "Duplicate", "status": r.status, "original_bytes": r.size,
                        "saved_bytes": r.size if r.status in ("Quarantined", "Deleted", "Would remove") else "",
                        "detail": r.detail + (f" -> {r.dest}" if r.dest else "")})
        for d in self.rows.values():
            a, r = d["a"], d.get("r")
            out.append({"path": a.path, "type": a.type_label, "pages": a.pages, "flags": a.flags, "suggestion": a.suggestion,
                        "status": r.status if r else ("Duplicate - removed first" if self.dup_sel.get(a.path) else ""),
                        "original_bytes": a.size, "new_bytes": r.new if r and r.new else "",
                        "saved_bytes": r.saved if r else "", "saved_pct": f"{r.saved_pct:.1f}" if r else "",
                        "detail": r.detail if r else a.error, "finished": r.finished if r else ""})
        return out

    def _autosave_report(self):
        try:
            kind = "preview" if self.run_dry else "applied"
            p = os.path.join(engine.reports_dir(), f"share_space_saver_{self.run_started}_{kind}.csv")
            engine.write_report(p, self._report_rows())
            return p
        except OSError:
            return ""

    def _export(self):
        p = filedialog.asksaveasfilename(defaultextension=".csv", filetypes=[("CSV", "*.csv")],
                                         initialfile=f"share_space_saver_{time.strftime('%Y%m%d_%H%M%S')}.csv")
        if not p:
            return
        engine.write_report(p, self._report_rows())
        if self.groups:
            dp = os.path.splitext(p)[0] + "_duplicates.csv"
            import csv
            with open(dp, "w", newline="", encoding="utf-8-sig") as f:
                w = csv.writer(f)
                w.writerow(["group", "action", "match", "confidence", "path", "size", "date_modified", "reason"])
                for g in self.groups:
                    rel = g.relations()
                    for m in g.members:
                        t, c, why = rel.get(m.path, ("", 0, ""))
                        act = "keep" if m.path == g.keeper else ("remove" if self.dup_sel.get(m.path) else "leave")
                        w.writerow([g.gid, act, "" if act == "keep" else dupes.TIER_LABEL.get(t, t),
                                    "" if act == "keep" else c, m.path, m.size, fmt_time(m.mtime_ns),
                                    "" if act == "keep" else why])
        messagebox.showinfo(APP, f"Saved {p}" + ("\nand the duplicate list next to it." if self.groups else ""))

    # ------------------------------------------------------------------ closing
    # ------------------------------------------------------------------ updates
    def _check_updates(self, manual: bool = False):
        """Ask GitHub on a background thread; the answer is picked up by _update_ready."""
        if manual:
            self.ver_btn.config(text="Checking…")
        result: list = []
        t = threading.Thread(target=lambda: result.append(updater.check()), daemon=True)
        t.start()

        def wait():
            if t.is_alive():
                self.after(200, wait)
                return
            self.ver_btn.config(text=f"v{VERSION}")
            self._update_ready(result[0] if result else None, manual)
        self.after(200, wait)

    def _update_ready(self, info, manual):
        if info is None:
            if manual:
                messagebox.showinfo(APP, f"You have the latest version ({VERSION}).\n\n"
                                         "(Or GitHub couldn't be reached - check the internet connection.)")
            return
        if not manual and info["version"] == self.v["skip_version"].get():
            return
        if self.activity:                      # never interrupt a scan or a run; ask again later
            self.after(30_000, lambda: self._update_ready(info, manual))
            return
        self.ver_btn.config(text=f"v{VERSION} · update available", foreground=ACCENT)
        UpdateDialog(self, info)

    def _on_close(self):
        if self.worker is not None and self.worker.is_alive():
            if not messagebox.askyesno(APP, "Work is still in progress.\n\nStop after the current file has been "
                                            "finished safely, then close?"):
                return
            self._closing = True
            self.cancel.set()
            self.busy_stop.config(state="disabled", text="Finishing the current file, then closing…")
            return
        self._save_settings()
        self._thumb_pool.shutdown(wait=False, cancel_futures=True)
        self.destroy()


if __name__ == "__main__":
    multiprocessing.freeze_support()  # required for worker processes in the packaged exe
    try:
        import ctypes
        ctypes.windll.shcore.SetProcessDpiAwareness(1)
        # own taskbar identity, so Windows shows our icon rather than Python's
        ctypes.windll.shell32.SetCurrentProcessExplicitAppUserModelID("ShareSpaceSaver.App")
    except Exception:
        pass
    App().mainloop()

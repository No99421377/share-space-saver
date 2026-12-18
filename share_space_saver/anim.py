"""A little looping cartoon shown while Share Space Saver is working.

Two scenes, both starring an original coral pixel critter:
  rummage (Step 1, scanning) - it opens each drawer of a filing cabinet in turn,
          climbs in and flings papers over its shoulder.
  crush   (Step 3, optimising) - from a girder it drops an anvil on the cabinet,
          papers fly, it hops down, shoves the flattened cabinet off-screen,
          bounces back up, a fresh anvil appears and a new cabinet drops in.
  rehearse (Step 3 as a preview / dry run) - the critter, clipboard in hand, gently
          lowers the anvil on its rope until it hovers over the cabinet, a dashed
          outline marks how flat it WOULD get, a tick pops up and the anvil is
          reeled back up. Nothing gets crushed; a hazard-tape PREVIEW strip runs
          along the floor so nobody mistakes it for the real thing.
Pure tkinter Canvas, no image files. Plays continuously while work runs.

Dark mode: the room lights flicker out and a follow-spot clunks on, tracking the
critter across the stage. Things outside the beam sink into the dark (the critter's
eyes glow when it wanders out of the light). Switching back to light mode turns the
spot off and the room lights flicker back on. Canvas items have no transparency, so
the lighting is done by recolouring each item after a frame is drawn, according to
how much light falls where it is.
"""
from __future__ import annotations

import math
import random
import sys
import time
import tkinter as tk

W, H = 330, 210
FLOOR = 196
CX = 232                  # cabinet centre
CAB_W, CAB_H = 62, 88
ANV_W, ANV_H = 52, 26
BEAM_Y = 30               # top surface of the girder (critter's feet)
ANV_HANG_Y = 44           # anvil top while hanging
T = 6.0                   # loop length, seconds
RT = 5.0                  # rehearse (preview) loop length

CORAL = "#D97757"
CORAL_DARK = "#B85C3E"
BG = "#FBF8F3"

# lighting
AMBIENT_DARK = 0.20                # how much of the room you can still see with the lights off
NIGHT = (10, 12, 22)               # the colour the dark sinks towards
WARM = (1.0, 0.96, 0.84)           # tint of the spotlight
LAMP_X = 205                       # spotlight fixture, at the top edge
SPOT_TOP_HW, SPOT_FLOOR_HW = 10, 70  # beam half-width at the lamp and on the floor
SPOT_SRC_Y = -60                   # the beam starts above the frame, so it is already wide at the girder
SPOT_SOFT = 16                     # soft edge of the beam, px
# (seconds, room light) steps for the lights going out / coming back on
FLICKER_OFF = ((0.00, 1.0), (0.10, 0.35), (0.16, 1.0), (0.24, 0.5), (0.28, 0.9), (0.40, 0.0))
FLICKER_ON = ((0.00, 0.0), (0.30, 0.6), (0.36, 0.05), (0.48, 0.8), (0.54, 0.3), (0.62, 1.0))
SPOT_ON_AT = 0.75                  # seconds after the room goes dark: *clunk*


def _steps(table, t):
    v = table[0][1]
    for at, val in table:
        if t >= at:
            v = val
    return v


def _lerp(a, b, u):
    return a + (b - a) * u


def _clamp(u):
    return 0.0 if u < 0 else 1.0 if u > 1 else u


def _seg(t, a, b):
    return _clamp((t - a) / (b - a))


def _ease_out(u):
    return 1 - (1 - u) ** 3


def _ease_in(u):
    return u * u


def _bounce(u):
    n, d = 7.5625, 2.75
    if u < 1 / d:
        return n * u * u
    if u < 2 / d:
        u -= 1.5 / d
        return n * u * u + 0.75
    if u < 2.5 / d:
        u -= 2.25 / d
        return n * u * u + 0.9375
    u -= 2.625 / d
    return n * u * u + 0.984375


def _hop(p0, p1, height, u):
    x = _lerp(p0[0], p1[0], u)
    y = _lerp(p0[1], p1[1], u) - 4 * height * u * (1 - u)
    return x, y


class CrushAnimation(tk.Canvas):
    def __init__(self, master, caption=None, zoom: float = 1.0, **kw):
        super().__init__(master, width=int(W * zoom), height=int(H * zoom), bg=BG, highlightthickness=1,
                         highlightbackground="#d9d4cc", **kw)
        self.zoom = zoom
        self.caption = caption or (lambda: ("", ""))
        self.running = False
        self.scene = "crush"
        self._t0 = time.monotonic()
        self._job = None
        # lighting state
        self.dark = False
        self._sw_t0 = -1e9               # when the lights were last switched
        self._room, self._spot = 1.0, 0.0
        self._spot_x = self._focus = float(CX)
        self._crit_xy = (float(CX), float(BEAM_Y))
        self._rgb_cache: dict = {}
        self._bg_now = BG
        self.draw(1.0, idle=True)

    # ------------------------------------------------------------- lighting
    def set_dark(self, dark: bool, animate: bool = True):
        """Dark mode: lights out, spotlight on. With animate, the switch is played out (when visible)."""
        dark = bool(dark)
        if dark == self.dark:
            return
        self.dark = dark
        self._sw_t0 = time.monotonic() if (animate and self.running) else -1e9
        self.configure(highlightbackground="#3A3D44" if dark else "#d9d4cc")
        if not self.running:
            self.draw(1.0, idle=True)

    def _update_light(self):
        """Room light (1 = on) and spot (1 = on) for this frame, and the follow-spot position."""
        el = time.monotonic() - self._sw_t0
        if self.dark:
            room = _steps(FLICKER_OFF, el)
            if el < SPOT_ON_AT:
                spot = 0.0
            else:
                u = el - SPOT_ON_AT
                spot = 1.25 if u < 0.06 else (0.55 if 0.10 < u < 0.14 else 1.0)   # clunk, buzz, steady
        else:
            spot = 0.0 if el > 0.12 else 1.0 - el / 0.12
            room = 1.0 if el > 0.62 else _steps(FLICKER_ON, el)
        self._room, self._spot = room, min(spot, 1.25)
        target = min(max(self._focus, 60.0), W - 45.0)
        if spot <= 0:
            self._spot_x = target
        else:
            self._spot_x += (target - self._spot_x) * 0.12
        if self._room < 1.0 or self._spot > 0:
            amb = AMBIENT_DARK + (1 - AMBIENT_DARK) * self._room
            bg = self._hex(self._dim(self._rgb(BG), amb))
        else:
            bg = BG
        if bg != self._bg_now:
            self._bg_now = bg
            self.configure(bg=bg)

    def _lit(self) -> bool:
        return self._room < 1.0 or self._spot > 0

    def _beam(self, x, y) -> float:
        """0..1: how much of the spotlight falls on (x, y)."""
        centre, hw = self._beam_at(y)
        return _clamp((hw + SPOT_SOFT / 2 - abs(x - centre)) / SPOT_SOFT)

    def _beam_at(self, y, k=1.0):
        """Centre and half-width of the beam at height y (k narrows it for the brighter core)."""
        u = _clamp((y - SPOT_SRC_Y) / (FLOOR - SPOT_SRC_Y))
        return _lerp(LAMP_X, self._spot_x, u), _lerp(SPOT_TOP_HW, SPOT_FLOOR_HW, u) * k

    def _rgb(self, c):
        v = self._rgb_cache.get(c)
        if v is None:
            r, g, b = self.winfo_rgb(c)
            v = self._rgb_cache[c] = (r >> 8, g >> 8, b >> 8)
        return v

    @staticmethod
    def _hex(c):
        return "#%02x%02x%02x" % tuple(max(0, min(255, int(round(v)))) for v in c)

    @staticmethod
    def _dim(c, amb):
        return tuple(v * amb + n * (1 - amb) for v, n in zip(c, NIGHT))

    def _shade(self, colour, amb, beam):
        c = self._rgb(colour)
        dark = self._dim(c, amb)
        if beam <= 0:
            return self._hex(dark)
        warm = tuple(min(255, v * w * (1 + 0.15 * max(self._spot - 1, 0) * 4)) for v, w in zip(c, WARM))
        k = min(beam, 1.0)
        return self._hex(tuple(d + (wv - d) * k for d, wv in zip(dark, warm)))

    def _stage(self):
        """Spotlight fixture, beam and the pool of light on the floor (drawn right after the floor)."""
        if not self._lit():
            return
        amb = AMBIENT_DARK + (1 - AMBIENT_DARK) * self._room
        bg = self._dim(self._rgb(BG), amb)
        s = min(self._spot, 1.0) * (1.25 if self._spot > 1 else 1.0)
        if s > 0:
            haze = (92, 86, 70)
            for k, f in ((1.0, 0.16), (0.78, 0.13), (0.55, 0.13)):
                col = self._hex(tuple(b + (h - b) * f * s * (1 + k) / 2 for b, h in zip(bg, haze)))
                (tc, tw), (fc, fw) = self._beam_at(0, k), self._beam_at(FLOOR, k)
                self.create_polygon(tc - tw, 0, tc + tw, 0, fc + fw, FLOOR, fc - fw, FLOOR,
                                    fill=col, width=0, tags=("nolight", "beam"))
            floor = self._dim(self._rgb("#E4DED3"), amb)
            for k, f in ((1.15, 0.45), (0.85, 0.75), (0.55, 1.0)):
                lit = tuple(min(255, v * w) for v, w in zip(self._rgb("#E4DED3"), WARM))
                col = self._hex(tuple(d + (l - d) * f * min(s, 1.0) for d, l in zip(floor, lit)))
                rx, ry = SPOT_FLOOR_HW * k, 7 * k
                self.create_oval(self._spot_x - rx, FLOOR + 5 - ry, self._spot_x + rx, FLOOR + 5 + ry,
                                 fill=col, width=0, tags=("nolight", "beam"))
        # the fixture itself, aimed at the pool
        ang = math.atan2(FLOOR, self._spot_x - LAMP_X)
        dx, dy = math.cos(ang), math.sin(ang)
        px, py = -dy, dx
        body = [LAMP_X + px * 7, 0 + py * 7 - 8, LAMP_X - px * 7, 0 - py * 7 - 8,
                LAMP_X - px * 9 + dx * 4, 0 - py * 9 + dy * 4, LAMP_X + px * 9 + dx * 4, 0 + py * 9 + dy * 4]
        self.create_polygon(body, fill="#2A2D33", outline="#17191C", tags=("nolight",))
        lens = self._hex(tuple(30 + (255 - 30) * min(s, 1.0) * w for w in WARM)) if s > 0 else "#30333A"
        self.create_oval(LAMP_X + dx * 4 - 5, dy * 4 - 3, LAMP_X + dx * 4 + 5, dy * 4 + 3, fill=lens,
                         width=0, tags=("nolight",))

    def _relight(self):
        """Recolour everything drawn this frame for the room light and the spotlight."""
        if not self._lit():
            return
        amb = AMBIENT_DARK + (1 - AMBIENT_DARK) * self._room
        spot = min(self._spot, 1.25)
        for item in self.find_all():
            tags = self.gettags(item)
            if "nolight" in tags:
                continue
            xy = self.coords(item)
            if not xy:
                continue
            if "eye" in tags:
                x, y = self._crit_xy          # both eyes take their light from the body, so they always match
            else:
                x, y = sum(xy[0::2]) / (len(xy) // 2), sum(xy[1::2]) / (len(xy) // 2)
            beam = 0.0 if "scenery" in tags else self._beam(x, y) * min(spot, 1.0)
            if "eye" in tags and amb + beam < 0.55:
                self.itemconfigure(item, fill="#F5E6A8")       # eyes glow in the dark
                continue
            kind = self.type(item)
            for opt in (("fill",) if kind in ("line", "text") else ("fill", "outline")):
                c = self.itemcget(item, opt)
                if c:
                    self.itemconfigure(item, **{opt: self._shade(c, amb, beam)})

    # ------------------------------------------------------------- control
    def set_zoom(self, zoom: float):
        """Resize the cartoon (used to fit small windows). The next frame is drawn at the new size."""
        self.zoom = zoom
        self.configure(width=int(W * zoom), height=int(H * zoom))
        if not self.running:
            self.draw(1.0, idle=True)

    def start(self, scene: str = "crush"):
        """scene: 'rummage' (scanning) or 'crush' (optimising). Plays until stop()."""
        if self.running and scene == self.scene:
            return
        self.scene = scene
        self._t0 = time.monotonic()
        if self.dark and not self.running:
            self._sw_t0 = self._t0          # lights out, then the spot comes on
        if not self.running:
            self.running = True
            self._tick()

    def stop(self):
        self.running = False
        if self._job:
            self.after_cancel(self._job)
            self._job = None
        self.draw(1.0, idle=True)

    def _tick(self):
        self._job = None
        if not self.running:
            return
        el = time.monotonic() - self._t0
        try:
            if self.scene == "rummage":
                self.draw_rummage(el)
            elif self.scene == "rehearse":
                self.draw_rehearse(el % RT, cycle=int(el // RT))
            else:
                self.draw(el % T, cycle=int(el // T))
        except Exception:
            pass  # never let the cartoon interrupt real work
        self._job = self.after(33, self._tick)

    # ------------------------------------------------------------- drawing primitives
    def _critter(self, x, feet, facing=1, walk=None, arms="side", blink=False, squish=0.0):
        """Original blocky coral critter. x = centre, feet = y of the soles."""
        self._focus = x                     # the follow-spot tracks the critter
        h = 16 * (1 - squish)
        top = feet - 6 - h
        self._crit_xy = (x, (top + feet - 6) / 2)   # body centre, for lighting the eyes
        w = 15 * (1 + squish * 0.4)
        # legs
        offs = (-12, -5, 3, 10)
        for i, lx in enumerate(offs):
            lift = 0
            if walk is not None:
                lift = 2 if (i % 2 == 0) == (int(walk * 8) % 2 == 0) else 0
            self.create_rectangle(x + lx, feet - 6 - lift, x + lx + 3, feet - lift, fill=CORAL_DARK, width=0)
        # body
        self.create_rectangle(x - w, top, x + w, feet - 6, fill=CORAL, outline=CORAL_DARK, width=1)
        # arms
        ay = top + h * 0.35
        if arms == "push":
            self.create_rectangle(x + w, ay, x + w + 9, ay + 5, fill=CORAL, outline=CORAL_DARK)
            self.create_rectangle(x + w, ay + 7, x + w + 9, ay + 12, fill=CORAL, outline=CORAL_DARK)
        elif arms == "up":
            self.create_rectangle(x - w - 4, ay - 10, x - w, ay + 4, fill=CORAL, outline=CORAL_DARK)
            self.create_rectangle(x + w, ay - 10, x + w + 4, ay + 4, fill=CORAL, outline=CORAL_DARK)
        else:
            self.create_rectangle(x - w - 4, ay, x - w, ay + 6, fill=CORAL, outline=CORAL_DARK)
            self.create_rectangle(x + w, ay, x + w + 4, ay + 6, fill=CORAL, outline=CORAL_DARK)
        # eyes
        ex = 2 * facing
        eh = 1 if blink else 5
        ey = top + h * 0.3
        for dx in (-7, 4):
            self.create_rectangle(x + dx + ex, ey + (5 - eh) / 2, x + dx + ex + 3, ey + (5 - eh) / 2 + eh,
                                  fill="#1d1d1f", width=0, tags=("eye",))

    def _anvil(self, ax, ay, scale=1.0):
        pts = [(-8, 2), (6, 0), (52, 0), (52, 8), (42, 10), (36, 17), (44, 19), (44, 26),
               (8, 26), (8, 19), (16, 17), (12, 10), (2, 7)]
        cx, cy = ax + ANV_W / 2, ay + ANV_H / 2
        flat = []
        for px, py in pts:
            flat += [cx + (ax + px - cx) * scale, cy + (ay + py - cy) * scale]
        self.create_polygon(flat, fill="#3B3F45", outline="#1F2226", width=1)
        if scale > 0.6:
            self.create_line(ax + 8, ay + 2, ax + 48, ay + 2, fill="#6B717A")

    def _cabinet(self, cx, h):
        hf = h / CAB_H
        w = CAB_W * (1 + (1 - hf) * 0.35)
        x0, x1, y0 = cx - w / 2, cx + w / 2, FLOOR - h
        self.create_rectangle(x0, y0, x1, FLOOR, fill="#9AA3AD", outline="#5F6770", width=2)
        dh = (h - 8) / 3
        for i in range(3):
            dy0 = y0 + 4 + i * dh + 2
            dy1 = dy0 + dh - 4
            if dy1 - dy0 < 2:
                continue
            self.create_rectangle(x0 + 5, dy0, x1 - 5, dy1, fill="#B5BDC6", outline="#7C858F")
            my = (dy0 + dy1) / 2
            if dy1 - dy0 > 10:
                self.create_rectangle(cx - 8, my - 9 * hf, cx + 8, my - 3 * hf, fill="white", outline="#7C858F")
            self.create_rectangle(cx - 7, my + hf, cx + 7, my + 3 * hf + 1, fill="#5F6770", width=0)
        if hf < 0.7:  # crumpled top edge
            pts, n = [], 9
            for i in range(n + 1):
                pts += [x0 + (x1 - x0) * i / n, y0 + (3 if i % 2 else -2)]
            self.create_line(pts, fill="#5F6770", width=2)

    def _paper(self, x, y, ang):
        c, s = math.cos(ang), math.sin(ang)
        pts = []
        for px, py in ((-5, -7), (5, -7), (5, 7), (-5, 7)):
            pts += [x + px * c - py * s, y + px * s + py * c]
        self.create_polygon(pts, fill="white", outline="#8A8F96")
        for k in (-3, 0, 3):
            self.create_line(x + (-3) * c - k * s, y + (-3) * s + k * c, x + 3 * c - k * s, y + 3 * s + k * c,
                             fill="#B9BEC5")

    def _scenery(self):
        self._update_light()
        self.create_rectangle(0, FLOOR, W, H, fill="#E4DED3", width=0, tags=("scenery",))
        self.create_line(0, FLOOR, W, FLOOR, fill="#BDB5A8", width=2, tags=("scenery",))
        self._stage()
        # girder
        self.create_rectangle(170, BEAM_Y, W + 2, BEAM_Y + 9, fill="#C26A2E", outline="#8E4A1F")
        for rx in range(178, W, 16):
            self.create_oval(rx, BEAM_Y + 3, rx + 3, BEAM_Y + 6, fill="#8E4A1F", width=0)

    # ------------------------------------------------------------- the scene
    def draw(self, t: float, cycle: int = 0, idle: bool = False):
        self.delete("all")
        self._scenery()
        blink = (t % 2.7) < 0.12 and not idle

        # ---- cabinet ---------------------------------------------------------------
        if t < 0.7:
            cab_y_off = -(1 - _bounce(_seg(t, 0, 0.7))) * (CAB_H + 120)
            cab_h, cab_x = CAB_H, CX
        else:
            cab_y_off = 0
            crush = _ease_out(_seg(t, 1.70, 1.85))
            cab_h = _lerp(CAB_H, CAB_H * 0.32, crush)
            push = _ease_in(_seg(t, 2.70, 4.30))
            cab_x = _lerp(CX, W + 75, push)

        # ---- anvil -------------------------------------------------------------------
        anvil = None  # (x, y, scale)
        rope = False
        if t < 1.40:
            anvil, rope = (CX - ANV_W / 2, ANV_HANG_Y, 1.0), True
        elif t < 1.70:
            dt = t - 1.40
            g = 2 * ((FLOOR - CAB_H - ANV_H) - ANV_HANG_Y) / 0.30 ** 2
            anvil = (CX - ANV_W / 2, ANV_HANG_Y + 0.5 * g * dt * dt, 1.0)
        elif t < 4.40:
            anvil = (cab_x - ANV_W / 2, FLOOR - cab_h - ANV_H, 1.0)
        elif t >= 5.0:
            anvil, rope = (CX - ANV_W / 2, ANV_HANG_Y, _ease_out(_seg(t, 5.0, 5.3))), t >= 5.2

        # ---- critter -----------------------------------------------------------------
        on_beam = (CX + 6, BEAM_Y)
        floor_spot = (CX - 76, FLOOR)
        arms, walk, facing, squish = "side", None, 1, 0.0
        if t < 1.95 or t >= 5.0:
            cx, feet = on_beam
            if 0.8 < t < 1.4:
                arms = "up"
                feet -= abs(math.sin(t * 18)) * 2
            if idle:
                arms = "side"
        elif t < 2.50:
            u = _seg(t, 1.95, 2.45)
            cx, feet = _hop(on_beam, floor_spot, 26, u)
            facing = -1
            squish = 0.3 if t > 2.42 else 0.0
        elif t < 4.30:
            contact = CX - CAB_W * 1.24 / 2 - 22
            if t < 2.70:
                cx = _lerp(floor_spot[0], contact, _seg(t, 2.5, 2.7))
                walk = t
            else:
                cx = cab_x - CAB_W * 1.24 / 2 - 22
                walk, arms = t, "push"
            feet = FLOOR
        else:
            start = (W + 75 - CAB_W * 1.24 / 2 - 22, FLOOR)
            u = _seg(t, 4.30, 5.0)
            cx, feet = _hop(start, on_beam, 95, u)
            facing = -1
            arms = "up"

        # ---- papers --------------------------------------------------------------------
        papers = []
        if 1.70 <= t < 5.0:
            rnd = random.Random(cycle * 7919 + 17)
            dt = t - 1.70
            for _ in range(9):
                vx, vy = rnd.uniform(-120, 120), rnd.uniform(-230, -120)
                spin = rnd.uniform(-9, 9)
                x0 = CX + rnd.uniform(-15, 15)
                y0 = FLOOR - CAB_H * 0.32 - 4
                g = 520
                land = (-vy + math.sqrt(vy * vy + 2 * g * (FLOOR - 4 - y0))) / g
                tt = min(dt, land)
                px, py = x0 + vx * tt, y0 + vy * tt + 0.5 * g * tt * tt
                ang = spin * tt if dt < land else (round(spin * land / (math.pi / 2)) * math.pi / 2 + 1.5)
                if 0 < px < W:
                    papers.append((px, py, ang))

        # ---- paint in depth order ----------------------------------------------------
        if rope and anvil:
            self.create_line(cx + 17, BEAM_Y - 12, anvil[0] + ANV_W / 2, anvil[1] + 1, fill="#6B5B4B", width=2)
        self._cabinet_at(cab_x, cab_h, cab_y_off)
        for p in papers:
            self._paper(*p)
        if anvil:
            if 5.0 <= t < 5.35:
                r = 10 + 40 * _seg(t, 5.0, 5.35)
                ac = (anvil[0] + ANV_W / 2, anvil[1] + ANV_H / 2)
                self.create_oval(ac[0] - r, ac[1] - r * 0.6, ac[0] + r, ac[1] + r * 0.6, outline="#C9C2B6", width=2)
            if anvil[2] > 0.02:
                self._anvil(*anvil)
        if 2.70 <= t < 4.30:  # dust puffs behind the push
            for k in range(3):
                ph = (t * 6 + k * 0.33) % 1.0
                r = 3 + 6 * ph
                px = cx - 14 - k * 10 - ph * 8
                self.create_oval(px - r, FLOOR - 2 - r, px + r, FLOOR - 2 + r * 0.4, outline="#CFC8BC")
        self._critter(cx, feet, facing, walk, arms, blink, squish)

        if 1.05 < t < 1.40 and not idle:  # "!" bubble
            bx, by = CX - 30, 6
            self.create_oval(bx - 10, by, bx + 10, by + 20, fill="white", outline="#999", tags=("nolight",))
            self.create_text(bx, by + 10, text="!", font=("Segoe UI", 11, "bold"), fill="#C62828", tags=("nolight",))
        if 1.70 <= t < 2.15:
            u = _seg(t, 1.70, 2.15)
            size = int(13 + 9 * math.sin(min(u * 4, 1) * math.pi / 2))
            ty = FLOOR - CAB_H * 0.32 - 80
            for k in range(8):
                a = k * math.pi / 4
                r0, r1 = 20 + 18 * u, 30 + 26 * u
                self.create_line(CX + r0 * math.cos(a), ty + 12 + r0 * math.sin(a) * 0.6,
                                 CX + r1 * math.cos(a), ty + 12 + r1 * math.sin(a) * 0.6, fill="#F2B233", width=2, tags=("nolight",))
            self.create_text(CX + 2, ty + 2, text="CRUNCH!", font=("Segoe UI Black", size), fill="#7A1C1C", tags=("nolight",))
            self.create_text(CX, ty, text="CRUNCH!", font=("Segoe UI Black", size), fill="#E0483B", tags=("nolight",))

        # screen shake on impact
        if 1.70 <= t < 1.92:
            k = (1.92 - t) / 0.22
            self.move("all", math.sin(t * 160) * 4 * k, math.cos(t * 130) * 3 * k)

        self._caption(idle)

    def _caption(self, idle: bool):
        self._relight()
        ink = "#D8D4CC" if self._lit() and self._room < 0.5 else "#4A4540"
        if idle:
            l1, l2 = "Waiting for work", ""
        else:
            try:
                l1, l2 = self.caption()
            except Exception:
                l1, l2 = "Working…", ""
        if self.zoom != 1.0:  # scale the drawing; text is added afterwards so it stays crisp
            self.scale("all", 0, 0, self.zoom, self.zoom)
        self.create_text(8, 8, anchor="nw", text=l1, font=("Segoe UI", 9, "bold"), fill=ink)
        if l2:
            self.create_text(8, 24, anchor="nw", text=l2, font=("Segoe UI", 9), fill=ink)

    # ------------------------------------------------------------- scanning scene
    RUM_PHASE = 2.0                 # seconds per drawer
    RUM_ORDER = (2, 1, 0)           # bottom, middle, top
    RUM_FLOOR_X = 118
    RUM_EXT = 46                    # how far a drawer slides out

    def _drawer_rows(self):
        y0, dh = FLOOR - CAB_H, (CAB_H - 8) / 3
        return [(y0 + 4 + i * dh + 2, y0 + 4 + i * dh + dh - 2) for i in range(3)]

    def _open_drawer(self, row, ext):
        """Draw drawer `row` pulled out `ext` px to the left of the cabinet (cabinet already drawn)."""
        x0 = CX - CAB_W / 2
        x1 = CX + CAB_W / 2
        dy0, dy1 = self._drawer_rows()[row]
        self.create_rectangle(x0 + 5, dy0, x1 - 5, dy1, fill="#4B5058", outline="#3A3F46")  # empty slot
        if ext < 1:
            return
        bx0 = x0 - ext
        for k in range(4):  # paper tops peeking out
            px = bx0 + 5 + k * (ext - 8) / 4
            self.create_rectangle(px, dy0 - 4, px + 7, dy0 + 2, fill="white", outline="#9AA0A8")
        self.create_rectangle(bx0, dy0, x0 + 5, dy1, fill="#B5BDC6", outline="#7C858F")
        self.create_line(bx0 + 3, dy0 + 4, x0 + 2, dy0 + 4, fill="#C9D0D8")
        self.create_rectangle(bx0 - 5, dy0 - 2, bx0 + 1, dy1 + 2, fill="#9AA3AD", outline="#5F6770")  # drawer front
        my = (dy0 + dy1) / 2
        self.create_rectangle(bx0 - 9, my - 2, bx0 - 5, my + 3, fill="#5F6770", width=0)                # handle

    def draw_rummage(self, el: float):
        self.delete("all")
        self._scenery()
        # the anvil waits ominously for the next step...
        self.create_line(CX, BEAM_Y + 9, CX, ANV_HANG_Y + 1, fill="#6B5B4B", width=2)
        self._anvil(CX - ANV_W / 2, ANV_HANG_Y)

        g = int(el // self.RUM_PHASE)                 # global drawer-phase counter
        u = el - g * self.RUM_PHASE                    # time within this drawer phase
        row = self.RUM_ORDER[g % 3]
        dy0, _ = self._drawer_rows()[row]

        if u < 0.25:
            ext = self.RUM_EXT * _ease_out(u / 0.25)
        elif u < 1.75:
            ext = self.RUM_EXT
        else:
            ext = self.RUM_EXT * (1 - _ease_in(_seg(u, 1.75, 2.0)))

        self._cabinet(CX, CAB_H)
        self._open_drawer(row, ext)

        # papers thrown so far (they keep flying across drawer and loop boundaries)
        for gg in range(max(0, g - 2), g + 1):
            for s, off in enumerate((0.62, 0.80, 0.97, 1.15, 1.32)):
                ts = gg * self.RUM_PHASE + off
                dt = el - ts
                if dt < 0 or dt > 2.7:
                    continue
                rnd = random.Random(gg * 131 + s * 7 + 3)
                r_dy0 = self._drawer_rows()[self.RUM_ORDER[gg % 3]][0]
                x0, y0 = CX - CAB_W / 2 - self.RUM_EXT / 2, r_dy0 - 16
                vx, vy, spin = rnd.uniform(-175, -45), rnd.uniform(-250, -150), rnd.uniform(-10, 10)
                grav, rest = 520, FLOOR - 4 - rnd.uniform(0, 7)
                land = (-vy + math.sqrt(vy * vy + 2 * grav * max(rest - y0, 0))) / grav
                tt = min(dt, land)
                px, py = x0 + vx * tt, y0 + vy * tt + 0.5 * grav * tt * tt
                ang = spin * tt if dt < land else round(spin * land / (math.pi / 2)) * math.pi / 2 + 0.2 * s
                if px > -8:
                    self._paper(px, py, ang)

        # critter
        drawer_spot = (CX - CAB_W / 2 - self.RUM_EXT / 2 + 2, dy0 - 2)
        floor_spot = (self.RUM_FLOOR_X, FLOOR)
        arms, facing, walk, squish = "side", 1, None, 0.0
        if u < 0.25 or u >= 1.75:
            cx, feet = floor_spot
            feet -= abs(math.sin(el * 6)) * 1.5
        elif u < 0.55:
            cx, feet = _hop(floor_spot, drawer_spot, 18, _seg(u, 0.25, 0.55))
            arms = "up"
        elif u < 1.45:
            cx, feet = drawer_spot
            k = int(el / 0.11)
            arms = "up" if k % 2 else "side"
            facing = -1 if (k // 4) % 2 else 1
            feet += abs(math.sin(el * 22)) * 2
            cx += math.sin(el * 30) * 1.5
        else:
            cx, feet = _hop(drawer_spot, floor_spot, 14, _seg(u, 1.45, 1.75))
            facing = -1
            squish = 0.25 if u > 1.70 else 0.0
        blink = (el % 2.9) < 0.12
        self._critter(cx, feet, facing, walk, arms, blink, squish)

        if row == 0 and 0.95 < u < 1.4:  # top drawer: "?" - where IS that file?
            bx, by = cx - 30, feet - 50
            self.create_oval(bx - 10, by, bx + 10, by + 20, fill="white", outline="#999", tags=("nolight",))
            self.create_text(bx, by + 10, text="?", font=("Segoe UI", 11, "bold"), fill="#2D6CDF", tags=("nolight",))

        self._caption(False)

    # ------------------------------------------------------------- preview (dry-run) scene
    def _preview_strip(self, t):
        """Hazard tape along the floor with PREVIEW lettering - visible in every frame."""
        y0, y1 = FLOOR + 1, H
        self.create_rectangle(0, y0, W, y1, fill="#F2C230", width=0, tags=("nolight",))
        off = (t * 18) % 16
        for x in range(-24, W + 16, 16):
            xs = x + off
            self.create_polygon(xs, y1, xs + 7, y0, xs + 13, y0, xs + 6, y1, fill="#2B2B2B", width=0, tags=("nolight",))
        self.create_rectangle(W / 2 - 92, y0, W / 2 + 92, y1 + 1, fill="#F2C230", width=0, tags=("nolight",))
        self.create_text(W / 2, (y0 + y1) / 2, text="PREVIEW · nothing is being changed",
                         font=("Segoe UI", 7, "bold"), fill="#2B2B2B", tags=("strip_text", "nolight"))

    def _clipboard(self, x, y):
        self.create_rectangle(x, y, x + 11, y + 14, fill="#A9743F", outline="#6E4A26")
        self.create_rectangle(x + 2, y + 2, x + 9, y + 13, fill="white", width=0)
        self.create_rectangle(x + 3, y - 1, x + 8, y + 2, fill="#8A8F96", width=0)
        for k in range(3):
            self.create_line(x + 3, y + 5 + k * 3, x + 8, y + 5 + k * 3, fill="#9AA0A8")

    def draw_rehearse(self, t: float, cycle: int = 0):
        self.delete("all")
        self._scenery()
        self._preview_strip(t + cycle * RT)
        blink = (t % 2.3) < 0.12

        hover = FLOOR - CAB_H - ANV_H - 7          # anvil top while hovering over the cabinet
        if t < 0.5:
            ay = ANV_HANG_Y
        elif t < 1.7:                              # lowered gently, hand over hand
            u = _seg(t, 0.5, 1.7)
            ay = _lerp(ANV_HANG_Y, hover, _ease_out(u)) + math.sin(u * math.pi * 6) * 1.2 * (1 - u)
        elif t < 3.6:                              # hovering, slight sway
            ay = hover + math.sin((t - 1.7) * 5) * 1.0
        elif t < 4.5:                              # reeled back up
            ay = _lerp(hover, ANV_HANG_Y, _ease_in(_seg(t, 3.6, 4.5)) * 0.4 + _ease_out(_seg(t, 3.6, 4.5)) * 0.6)
        else:
            ay = ANV_HANG_Y
        sway = math.sin(t * 3.1) * 1.5 if 1.7 <= t < 3.6 else 0.0
        ax = CX - ANV_W / 2 + sway

        # cabinet stays perfectly intact
        self._cabinet(CX, CAB_H)

        # dashed outline: how flat it WOULD get
        if 1.9 <= t < 4.2:
            fade = _seg(t, 1.9, 2.2) * (1 - _seg(t, 3.9, 4.2))
            if fade > 0.05:
                gh = CAB_H * 0.32
                gw = CAB_W * (1 + 0.68 * 0.35)
                col = "#2D6CDF"
                self.create_rectangle(CX - gw / 2, FLOOR - gh, CX + gw / 2, FLOOR - 1, outline=col,
                                      dash=(4, 3), width=2, tags=("nolight",))
                # measuring arrow from the real top to the "would be" top
                mx = CX + CAB_W / 2 + 14
                top, low = FLOOR - CAB_H, FLOOR - gh
                drop = _ease_out(_seg(t, 2.0, 2.6))
                y_end = _lerp(top, low, drop)
                self.create_line(mx, top, mx, y_end, fill=col, width=2, arrow="last" if drop > 0.2 else None,
                                 tags=("nolight",))
                self.create_line(mx - 5, top, mx + 5, top, fill=col, width=2, tags=("nolight",))
                if drop > 0.95:
                    self.create_text(mx + 8, (top + low) / 2, anchor="w", text="would\nsave", fill=col,
                                     font=("Segoe UI", 8, "bold"), justify="left", tags=("nolight",))

        # rope from the critter's paws to the anvil, then the anvil
        crit_x = CX + 6
        self.create_line(crit_x + 17, BEAM_Y - 12, ax + ANV_W / 2, ay + 1, fill="#6B5B4B", width=2)
        self._anvil(ax, ay)

        # critter on the girder: leans back while lowering, checks the clipboard while hovering
        feet = BEAM_Y
        arms = "up" if (0.5 <= t < 1.7 or 3.6 <= t < 4.5) else "side"
        if arms == "up":
            feet -= abs(math.sin(t * 14)) * 1.5
        facing = -1 if 2.2 <= t < 3.4 else 1
        self._critter(crit_x, feet, facing, None, arms, blink, 0.0)
        if 1.8 <= t < 3.6:
            self._clipboard(crit_x - 30, feet - 22)

        if 2.7 <= t < 3.6:  # tick bubble: measured, all good
            bx, by = crit_x - 34, 2
            pop = _ease_out(_seg(t, 2.7, 2.85))
            r = 10 * pop
            self.create_oval(bx - r, by + 10 - r, bx + r, by + 10 + r, fill="white", outline="#999", tags=("nolight",))
            if pop > 0.8:
                self.create_text(bx, by + 10, text="✓", font=("Segoe UI", 11, "bold"), fill="#1A7F37",
                                 tags=("nolight",))

        self._caption(False)
        # the caption scaling also scaled the strip text; re-add it crisp on top
        if self.zoom != 1.0:
            self.delete("strip_text")
            self.create_text(W / 2 * self.zoom, (FLOOR + 1 + H) / 2 * self.zoom,
                             text="PREVIEW · nothing is being changed",
                             font=("Segoe UI", 9, "bold"), fill="#2B2B2B")

    def _cabinet_at(self, cx, h, y_off):
        before = set(self.find_all())
        self._cabinet(cx, h)
        if y_off:  # cabinet falling in from above
            for item in set(self.find_all()) - before:
                self.move(item, 0, y_off)


if __name__ == "__main__":
    root = tk.Tk()
    root.title("animation preview")
    a = CrushAnimation(root, caption=lambda: ("Crunching files… 3/12", "Saved so far: 1.2 GB"))
    a.pack(padx=10, pady=10)
    a.start(sys.argv[1] if len(sys.argv) > 1 else "crush")
    root.bind("d", lambda e: a.set_dark(not a.dark))   # press D to switch the lights
    root.mainloop()

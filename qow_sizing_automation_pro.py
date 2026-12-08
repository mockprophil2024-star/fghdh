"""
QOW Sizing Automation Pro v1.2 - batch jersey/garment personalisation for Photoshop (Windows).
Requires: Python 3.9+, Adobe Photoshop, and:  pip install pywin32 pillow tkinterdnd2
          (tkinterdnd2 is optional - it only enables drag & drop)
Run:      python qow_sizing_automation_pro.py
Works with Adobe Photoshop CS6 and every later version (CC ... 2026+). The header shows the connected version.
Tip:      press Ctrl+K anywhere for the command palette.
"""
import os, re, csv, json, sys, math, time, html, getpass, platform, threading, subprocess, importlib.util, tkinter as tk
from collections import Counter
from tkinter import ttk, filedialog, messagebox, simpledialog, font as tkfont

try:
    import pythoncom, win32com.client as wc
except ImportError:
    pythoncom = wc = None
try:
    import winreg
except ImportError:
    winreg = None
try:
    from PIL import Image, ImageTk
except ImportError:
    Image = None
try:
    from tkinterdnd2 import TkinterDnD, DND_FILES
except Exception:
    TkinterDnD = DND_FILES = None

# ------------------------------------------------------------------ data
ACCENTS = {"Neon Blue": "#2f7bff", "Royal Blue": "#0059fa", "Emerald Green": "#00e676", "Ocean Blue": "#29b6f6", "Royal Purple": "#b388ff",
           "Sunset Orange": "#ff9800", "Crimson Red": "#ff5252", "Cyber Pink": "#ff4081", "Teal Slate": "#1de9b6"}
ACCENT2 = {"Neon Blue": "#8b5cf6", "Royal Blue": "#6d3df5", "Emerald Green": "#06b6d4", "Ocean Blue": "#6366f1", "Royal Purple": "#ec4899",
           "Sunset Orange": "#f43f5e", "Crimson Red": "#f97316", "Cyber Pink": "#a855f7", "Teal Slate": "#3b82f6"}   # gradient end colours
DEFAULT_ACCENT = "Neon Blue"
VERSION = "v2026.2"
HOME = os.path.expanduser("~")
CONFIG = os.path.join(HOME, ".qow_sizing_theme.json")        # same file as v1.0 / v1.1
PROFILE_FILE = os.path.join(HOME, ".qow_sizing_profiles.json")
SIZES = ["XS", "Small", "Medium", "Large", "XL", "2XL", "3XL", "Custom"]  # default chart labels
BASE = [(38, 27), (40, 28), (42, 29), (44, 30), (46, 31), (48, 32), (50, 33), (52, 23)]
GARMENT_SCALE = {"T-Shirt": 1.0, "Jersey": 1.03, "Hoodie": 1.12, "Shorts": 0.55,
                 "Sleeves": 0.45, "Longsleeves": 1.25}  # sample presets only
NAMING = ["[Garment]_[Name]_[No]", "[Name]_[No]", "[Size]_[Name]_[No]", "[No]_[Name]_[Size]", "[Garment]_[Name]_[No]_[Size]"]
NAME_KEYS = {"player name", "name", "pname"}
NUM_KEYS = {"player number", "number", "no", "#"}
MIN_PS_MAJOR = 13      # Photoshop CS6 = v13 is the oldest supported release
AUTO_PS = "Auto (running, else newest installed)"
PS_NAMES = {10: "CS3", 11: "CS4", 12: "CS5", 13: "CS6", 14: "CC", 15: "CC 2014", 16: "CC 2015", 17: "CC 2015.5",
            18: "CC 2017", 19: "CC 2018", 20: "CC 2019"}   # v21+ = year (1999 + major): 27 -> 2026
PROFILE_KEYS = ("garment", "fmt", "mode", "dpi", "naming", "case")
FONT = "Segoe UI"
REPORT_CSS = ("body{font-family:Segoe UI,Arial,sans-serif;background:#070b18 radial-gradient(1200px 500px at 50% -10%,#14286b55,transparent);"
              "color:#f4f6fc;margin:0;padding:40px}h1{margin:0 0 6px;font-size:30px}h1 span{background:linear-gradient(90deg,#2f7bff,#8b5cf6);"
              "-webkit-background-clip:text;background-clip:text;color:transparent}.muted{color:#8d97b5}.cards{display:flex;gap:14px;margin:24px 0}"
              ".c{background:#0d1428;border:1px solid #1d2846;border-radius:16px;padding:14px 20px}.c b{display:block;font-size:22px}"
              ".c:first-child{background:linear-gradient(90deg,#2f7bff,#8b5cf6);border:0}.c:first-child .muted{color:#e6ebff}"
              "table{border-collapse:separate;border-spacing:0;width:100%;background:#0d1428;border:1px solid #1d2846;border-radius:16px;overflow:hidden}"
              "th,td{padding:10px 14px;border-bottom:1px solid #1d2846;text-align:left}th{color:#8d97b5;background:#121b33;"
              "font-size:12px;text-transform:uppercase}tr.ok td:nth-child(5){color:#34d399}tr.bad td:nth-child(5){color:#f87171}")


def num(v):
    s = f"{v:.2f}".rstrip("0")
    return s + "0" if s.endswith(".") else s


def default_chart(k=1.0):
    return [dict(label=s, w=num(w * k), h=num(h * k)) for s, (w, h) in zip(SIZES, BASE)]


def valid_chart(data):
    try:
        out, seen = [], set()
        for row in data:
            lab, w, h = str(row[0]).strip(), float(row[1]), float(row[2])
            if not lab or lab.lower() in seen or w <= 0 or h <= 0: return None
            seen.add(lab.lower()); out.append(dict(label=lab, w=num(w), h=num(h)))
        return out or None
    except Exception:
        return None


def load_json(path):
    try:
        with open(path, encoding="utf-8") as f: d = json.load(f)
        return d if isinstance(d, dict) else {}
    except Exception:
        return {}


def store_json(path, data):
    try:
        with open(path, "w", encoding="utf-8") as f: json.dump(data, f, indent=2)
    except OSError:
        pass


# ------------------------------------------------------------------ palette
P = {}


def _rgb(h):
    h = h.lstrip("#")
    return tuple(int(h[i:i + 2], 16) for i in (0, 2, 4))


def blend(a, b, t):
    t = max(0.0, min(1.0, t))
    return "#%02x%02x%02x" % tuple(round(x + (y - x) * t) for x, y in zip(_rgb(a), _rgb(b)))


def lum(h):
    r, g, b = _rgb(h)
    return (0.299 * r + 0.587 * g + 0.114 * b) / 255


def on(color):
    return "#000000" if lum(color) > 0.55 else "#ffffff"


def set_palette(mode, accent_name):
    acc, acc2 = ACCENTS[accent_name], ACCENT2.get(accent_name, ACCENTS[accent_name])
    if mode == "light":
        p = dict(bg="#f1f6fc", side_a="#e7f8ff", side_b="#c9ecff", side_c="#eef6ff", card="#ffffff", field="#eef2f8", border="#e3e9f2",
                 fg="#1e2638", muted="#76839b", ok="#10b981", warn="#f59e0b", err="#f04f5f", info="#2563eb", hov="#000000", hovt=0.06,
                 acc_text=blend(acc, "#000000", 0.45 if lum(acc) > 0.5 else 0.06), btn2="#ffffff", track="#e4ecf8",
                 shadow="#5f7fb0", sh_a=0.012, t_blue="#dce8fb", t_green="#d8f2ee", t_red="#fbe4e7")
    else:
        # deep-navy "AI studio" look: near-black navy, hairline borders, blue -> violet glow accents
        p = dict(bg="#070b18", side_a="#0d1633", side_b="#080e21", side_c="#060a17", card="#0d1428", field="#121b33", border="#1d2846",
                 fg="#f4f6fc", muted="#8d97b5", ok="#34d399", warn="#fbbf24", err="#f87171", info="#60a5fa", hov="#ffffff", hovt=0.1,
                 acc_text=blend(acc, "#ffffff", 0.22 if lum(acc) < 0.6 else 0.0), btn2="#121b33", track="#1a2440",
                 shadow=acc, sh_a=0.014)
        p["t_blue"], p["t_green"], p["t_red"] = (blend(p[k], p["card"], 0.84) for k in ("info", "ok", "err"))
    p["side"] = p["side_b"]
    p["acc"], p["acc2"], p["acc_fg"], p["mode"] = acc, acc2, on(acc), mode
    p["grad_fg"] = on(blend(acc, acc2, 0.5))
    p["acc_dim"] = blend(acc, p["card"], 0.82)
    p["tile"], p["tile_dark"] = acc, blend(acc, "#000000", 0.28)
    P.clear(); P.update(p)


def kind_colors(kind):  # -> fill, text, outline
    if kind == "primary": return P["acc"], P["acc_fg"], P["acc"]
    if kind == "danger": return P["err"], on(P["err"]), P["err"]
    if kind == "info": return P["info"], on(P["info"]), P["info"]
    if kind == "success": return P["ok"], on(P["ok"]), P["ok"]
    return P["btn2"], P["fg"], P["border"]


def rr(c, x1, y1, x2, y2, r, **kw):
    pts = [x1 + r, y1, x2 - r, y1, x2, y1, x2, y1 + r, x2, y2 - r, x2, y2, x2 - r, y2, x1 + r, y2, x1, y2, x1, y2 - r, x1, y1 + r, x1, y1]
    return c.create_polygon(pts, smooth=True, **kw)


def grad_rr(c, x1, y1, x2, y2, r, c1, c2, tags=None):
    """Left-to-right gradient rounded rectangle, drawn as 1px columns clipped to the rounded corners."""
    x1, y1, x2, y2 = int(x1), int(y1), int(x2), int(y2)
    w = max(1, x2 - x1)
    r = max(0, min(r, w / 2, (y2 - y1) / 2))
    for i in range(w):
        x = x1 + i + 0.5
        dx = (x1 + r - x) if x < x1 + r else ((x - (x2 - r)) if x > x2 - r else 0)
        off = r - math.sqrt(max(0.0, r * r - dx * dx)) if dx > 0 else 0
        c.create_rectangle(x1 + i, y1 + off, x1 + i + 1, y2 - off, fill=blend(c1, c2, i / max(1, w - 1)), outline="", tags=tags)


def grad_bar(c, x, y1, y2, wd, c1, c2, tags=None):
    """Thin vertical accent bar fading top -> bottom (the '|' eyebrow marker)."""
    h = max(1, int(y2 - y1))
    for i in range(h):
        c.create_rectangle(x, y1 + i, x + wd, y1 + i + 1, fill=blend(c1, c2, i / max(1, h - 1)), outline="", tags=tags)


class RBtn(tk.Canvas):
    """Flat rounded button with hover, pressed, focus-ring and disabled states."""

    def __init__(self, parent, text, command=None, kind="secondary", w=None, h=32, size=9, rad=10):
        self.fnt = tkfont.Font(family=FONT, size=size, weight="bold")
        self.text, self.command, self.kind = text, command, kind
        self.enabled, self.hover, self.down = True, False, False
        self.rad = rad
        super().__init__(parent, width=w or self.fnt.measure(text) + 30, height=h, bg=parent.cget("bg"),
                         highlightthickness=0, bd=0, cursor="hand2", takefocus=1)
        for ev, fn in (("<Enter>", self._enter), ("<Leave>", self._leave), ("<ButtonPress-1>", self._press),
                       ("<ButtonRelease-1>", self._release), ("<Configure>", lambda e: self._draw()),
                       ("<FocusIn>", lambda e: self._draw()), ("<FocusOut>", lambda e: self._draw()),
                       ("<Return>", self._key), ("<space>", self._key)):
            self.bind(ev, fn)
        self._draw()

    def _draw(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w < 4: w, h = int(self["width"]), int(self["height"])
        bg, fg, bd = kind_colors(self.kind)
        if not self.enabled: bg, fg, bd = P["field"], P["muted"], P["border"]
        elif self.down: bg = blend(bg, "#000000", 0.18)
        elif self.hover: bg = blend(bg, P["hov"], P["hovt"])
        try: focused = self.enabled and self.focus_get() is self
        except Exception: focused = False
        rad = min(self.rad, (h - 2) // 2)
        if self.kind == "primary" and self.enabled:
            c1, c2 = P["acc"], P["acc2"]
            if self.down: c1, c2 = blend(c1, "#000000", 0.18), blend(c2, "#000000", 0.18)
            elif self.hover: c1, c2 = blend(c1, "#ffffff", 0.12), blend(c2, "#ffffff", 0.12)
            grad_rr(self, 1, 1, w - 1, h - 1, rad, c1, c2)
            self.create_line(rad + 1, 2, w - rad - 1, 2, fill=blend(blend(c1, c2, 0.5), "#ffffff", 0.35))   # glossy top edge
            if focused: rr(self, 1, 1, w - 1, h - 1, rad, fill="", outline="#ffffff", width=2)
            fg = P["grad_fg"]
        else:
            rr(self, 1, 1, w - 1, h - 1, rad, fill=bg, outline=P["acc_text"] if focused else bd, width=2 if focused else 1)
        self.create_text(w / 2, h / 2, text=self.text, fill=fg, font=self.fnt)

    def _enter(self, e): self.hover = True; self._draw()
    def _leave(self, e): self.hover = self.down = False; self._draw()
    def _press(self, e):
        if self.enabled: self.down = True; self.focus_set(); self._draw()

    def _release(self, e):
        was, self.down = self.down, False
        self._draw()
        if was and self.enabled and 0 <= e.x <= self.winfo_width() and 0 <= e.y <= self.winfo_height() and self.command:
            self.command()

    def _key(self, e):
        if self.enabled and self.command: self.command()

    def set_enabled(self, flag):
        self.enabled = flag; self.configure(cursor="hand2" if flag else "arrow"); self._draw()

    def set_kind(self, kind):
        self.kind = kind; self._draw()

    def set_text(self, text):
        self.text = text; self._draw()


def alive(w):
    try: return w is not None and bool(w.winfo_exists())
    except tk.TclError: return False


def ps_name(ver):
    try: m = int(str(ver).split(".")[0])
    except (ValueError, TypeError): return "Photoshop"
    return "Photoshop " + PS_NAMES.get(m, str(1999 + m) if m >= 21 else f"v{ver}")


def ps_installed():
    """Installed Photoshop versions from the registry -> [(versioned ProgID, label)], newest first."""
    out = []
    if not winreg: return out
    try:
        names, i = [], 0
        while True:
            try: n = winreg.EnumKey(winreg.HKEY_CLASSES_ROOT, i)
            except OSError: break
            i += 1
            if re.fullmatch(r"Photoshop\.Application\.\d+", n): names.append(n)
        for n in sorted(names, key=lambda x: int(x.rsplit(".", 1)[1]), reverse=True):
            label = n
            try:
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, n + r"\CLSID") as k: clsid = winreg.QueryValue(k, "")
                with winreg.OpenKey(winreg.HKEY_CLASSES_ROOT, r"CLSID\%s\LocalServer32" % clsid) as k: exe = winreg.QueryValue(k, "")
                m = re.search(r'[^"]*?\.exe', exe, re.I)          # path may be quoted and followed by /Automation
                parts = re.split(r"[\\/]", m.group(0).strip().strip('"')) if m else []
                if len(parts) >= 2 and parts[-2]: label = parts[-2]
            except OSError: pass
            out.append((n, label))
    except Exception:
        pass
    seen = Counter(l for _p, l in out)
    return [(p, l if seen[l] == 1 else f"{l} ({p})") for p, l in out]


def ps_active(progid=None):
    """The already-running Photoshop (a specific version if progid is given)."""
    ids = [progid] if progid else ["Photoshop.Application"] + [p for p, _l in ps_installed()]
    err = None
    for pid in ids:
        try: return wc.GetActiveObject(pid)
        except Exception as e: err = e
    raise err or RuntimeError("Photoshop is not running")


def ps_connect(progid=None):
    """Connect to (and launch if needed) Photoshop. A chosen version is used exactly; Auto tries the default, then newest installed."""
    ids = [progid] if progid else ["Photoshop.Application"]
    err = None
    for pid in ids:
        try: return wc.Dispatch(pid)
        except Exception as e: err = e
    if not progid:
        for pid, _l in ps_installed():
            try: return wc.Dispatch(pid)
            except Exception as e: err = e
    raise RuntimeError(f"Could not connect to Photoshop ({err}). Install/launch Photoshop once, or pick another version on the Setup page.")


def walk(container):
    for l in container.ArtLayers:
        yield l
    for s in container.LayerSets:
        yield from walk(s)


# ------------------------------------------------------------------ dashboard widgets
BAR_COLORS = ["#2f7bff", "#4a6cff", "#655dff", "#8b5cf6", "#a855f7", "#38bdf8", "#22d3ee"]
CARD_ICONS = {"Size wise": "▤", "Readiness": "✓", "Players per size": "◔", "Size chart (inches)": "▦", "Files": "⇩",
              "Export settings": "⚙", "File naming": "✎", "Profiles (client / team)": "☆", "PSD layer check": "◎",
              "Photoshop version": "Ps", "Quick presets": "✦", "Chart files": "⇅", "Add player": "+", "Batch control": "▶",
              "Live activity log": "≡", "Live export preview": "◫"}


class IconTile(tk.Canvas):
    """Small rounded square with an outline glyph, like the feature-card icons."""

    def __init__(self, parent, glyph, sz=36):
        super().__init__(parent, width=sz, height=sz, bg=parent.cget("bg"), highlightthickness=0, bd=0)
        bg = parent.cget("bg")
        rr(self, 1, 1, sz - 1, sz - 1, 10, fill=blend(P["acc"], bg, 0.86), outline=blend(P["acc"], bg, 0.5))
        fnt = (FONT, 10, "bold") if glyph.isalpha() else ("Segoe UI Symbol", 13)
        self.create_text(sz / 2, sz / 2, text=glyph, fill=P["acc_text"], font=fnt)


def fmt_k(v):
    return f"{v / 1000:g}K" if abs(v) >= 1000 else f"{v:g}"


def nice_max(v):
    """-> (axis max, step) giving about 4-5 gridlines"""
    if v <= 0: return 4, 1
    mag = 10 ** math.floor(math.log10(v))
    for m in (1, 2, 2.5, 5, 10):
        step = m * mag
        if v / step <= 5: return math.ceil(v / step - 1e-9) * step, step
    return v, v


class RCard(tk.Canvas):
    """Rounded white card with a soft shadow. Put child widgets in .body"""
    PAD = 10

    def __init__(self, parent, fit=True, inner=16, r=18):
        super().__init__(parent, width=10, height=60 if fit else 120, bg=parent.cget("bg"), highlightthickness=0, bd=0)
        self.fit, self.inner, self.r = fit, inner, r
        self.body = tk.Frame(self, bg=P["card"])
        off = self.PAD + inner
        self._win = self.create_window(off, off, anchor="nw", window=self.body)
        self.bind("<Configure>", self._conf)
        self.body.bind("<Configure>", self._body_conf)

    def _conf(self, e):
        w, h, p = e.width, e.height, self.PAD
        if w < 2 * p + 8 or h < 2 * p + 8: return
        self.delete("bg")
        bgc = self.cget("bg")
        dy = 3 if P["mode"] == "light" else 0   # light: drop shadow · dark: faint accent glow around the card
        for k in range(6, 0, -1):  # soft shadow, outermost first
            rr(self, p - k, p - k + dy, w - p + k, h - p + k + dy, self.r + k, fill=blend(bgc, P["shadow"], P["sh_a"] * (7 - k)), outline="", tags="bg")
        rr(self, p, p, w - p, h - p, self.r, fill=P["card"], outline=P["border"], tags="bg")
        if P["mode"] == "dark":   # hairline highlight along the top edge
            self.create_line(p + self.r, p + 1, w - p - self.r, p + 1, fill=blend(P["border"], P["acc"], 0.35), tags="bg")
        self.tag_lower("bg")
        off = p + self.inner
        self.itemconfigure(self._win, width=max(10, w - 2 * off), height=0 if self.fit else max(10, h - 2 * off))

    def _body_conf(self, e):
        if not self.fit: return
        want = self.body.winfo_reqheight() + 2 * (self.PAD + self.inner)
        try:
            if int(float(self.cget("height"))) != want: self.configure(height=want)
        except tk.TclError:
            pass


class Donut(tk.Canvas):
    def __init__(self, parent, sz=170, thick=24, fs=None):
        super().__init__(parent, width=sz, height=sz, bg=parent.cget("bg"), highlightthickness=0, bd=0)
        self.sz, self.thick, self.fsz = sz, thick, fs or max(10, sz // 6)
        self.parts, self.label = [], "0%"
        self._draw()

    def set(self, parts, label):
        self.parts, self.label = parts, label
        self._draw()

    def _draw(self):
        self.delete("all")
        s, t = self.sz, self.thick
        pad = t / 2 + 2
        box = (pad, pad, s - pad, s - pad)
        self.create_oval(*box, outline=P["track"], width=t)
        total = sum(v for v, _c in self.parts)
        if total > 0:
            ang = 90.0
            for v, col in self.parts:
                if v <= 0: continue
                ext = -360.0 * v / total
                if ext <= -359.9: self.create_oval(*box, outline=col, width=t)
                else: self.create_arc(*box, start=ang, extent=ext, style="arc", outline=col, width=t)
                ang += ext
        self.create_text(s / 2, s / 2, text=self.label, fill=P["fg"], font=(FONT, self.fsz, "bold"))


class BarChart(tk.Canvas):
    """Rounded vertical bars in the dashboard colours: data = [(label, value, sub-label)]"""

    def __init__(self, parent, height=230):
        super().__init__(parent, width=200, height=height, bg=parent.cget("bg"), highlightthickness=0, bd=0)
        self.data = []
        self.bind("<Configure>", lambda e: self._draw())

    def set(self, data):
        self.data = data
        self._draw()

    def _draw(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w < 60 or h < 80: return
        x0, x1, y0, y1 = 46, w - 12, 12, h - 40
        if not self.data:
            self.create_text(w / 2, h / 2, text="No data yet", fill=P["muted"], font=(FONT, 10)); return
        top, step = nice_max(max(v for _l, v, _s in self.data))
        for i in range(int(round(top / step)) + 1):
            val = step * i
            y = y1 - (y1 - y0) * val / top
            kw = {"dash": (2, 3)} if i else {}
            self.create_line(x0, y, x1, y, fill=P["border"], **kw)
            self.create_text(x0 - 8, y, text=fmt_k(val), anchor="e", fill=P["muted"], font=(FONT, 8))
        n = len(self.data)
        slot = (x1 - x0) / n
        bw = max(8, min(22, slot * 0.45))
        maxc = max(4, int(slot / 6))
        for i, (lab, val, sub) in enumerate(self.data):
            cx = x0 + slot * (i + 0.5)
            bh = (y1 - y0) * val / top
            if bh > 1:
                rr(self, cx - bw / 2, y1 - bh, cx + bw / 2, y1, min(bw / 2, bh / 2), fill=BAR_COLORS[i % len(BAR_COLORS)], outline="")
                if bh > 46: self.create_text(cx, y1 - bh / 2, text=f"{val:g}", angle=90, fill="#ffffff", font=(FONT, 7, "bold"))
            self.create_text(cx, y1 + 13, text=lab if len(lab) <= maxc else lab[:maxc - 1] + "…", fill=P["fg"], font=(FONT, 8))
            self.create_text(cx, y1 + 27, text=sub, fill=P["fg"], font=(FONT, 8, "bold"))


class PillTable(tk.Canvas):
    """Table whose rows are tinted rounded pills. cols = [(title, weight, 'w'|'c')], rows = [(cells, 'blue'|'green'|'red')]"""

    def __init__(self, parent, cols, rowh=36):
        super().__init__(parent, width=200, height=60, bg=parent.cget("bg"), highlightthickness=0, bd=0)
        self.cols, self.rowh, self.rows = cols, rowh, []
        self.bind("<Configure>", lambda e: self._draw())

    def set(self, rows):
        self.rows = rows
        need = 32 + len(rows) * (self.rowh + 6)
        try:
            if int(float(self.cget("height"))) != need: self.configure(height=need)
        except tk.TclError:
            pass
        self._draw()

    def _cell(self, x, cw, anc, y, txt, fill, font):
        if anc == "w": self.create_text(x + 16, y, text=str(txt), anchor="w", fill=fill, font=font)
        else: self.create_text(x + cw / 2, y, text=str(txt), anchor="center", fill=fill, font=font)

    def _draw(self):
        self.delete("all")
        w = self.winfo_width()
        if w < 40: return
        tot = sum(c[1] for c in self.cols)
        spans, x = [], 0.0
        for _t, wt, _a in self.cols:
            spans.append((x, w * wt / tot)); x += w * wt / tot
        for (x, cw), (title, _wt, anc) in zip(spans, self.cols): self._cell(x, cw, anc, 14, title, P["muted"], (FONT, 8))
        y = 32
        for cells, tint in self.rows:
            rr(self, 0, y, w, y + self.rowh, 16, fill=P["t_" + tint], outline="")
            for (x, cw), (_t, _wt, anc), txt in zip(spans, self.cols, cells): self._cell(x, cw, anc, y + self.rowh / 2, txt, P["fg"], (FONT, 10))
            y += self.rowh + 6


class StatTile(tk.Canvas):
    """Solid accent tile with a big value and a label"""

    def __init__(self, parent, label, value="0", dark=False):
        super().__init__(parent, width=120, height=92, bg=parent.cget("bg"), highlightthickness=0, bd=0)
        self._lab, self._val, self._dark = label, value, dark
        self.bind("<Configure>", lambda e: self._draw())

    def config(self, **kw):
        if "text" in kw:
            self._val = str(kw.pop("text")); self._draw()
        if kw: tk.Canvas.configure(self, **kw)

    def _draw(self):
        self.delete("all")
        w, h = self.winfo_width(), self.winfo_height()
        if w < 20: return
        bg = self.cget("bg")
        if self._dark:   # hero tile: full blue -> violet gradient
            rr(self, 3, 7, w - 3, h - 1, 16, fill=blend(bg, P["acc2"], 0.28), outline="")
            grad_rr(self, 1, 1, w - 1, h - 7, 16, P["acc"], P["acc2"])
            fg = P["grad_fg"]; sub = blend(fg, P["acc"], 0.18)
        else:            # glass card with a gradient marker
            rr(self, 1, 1, w - 1, h - 7, 16, fill=P["card"], outline=P["border"])
            grad_bar(self, 10, 20, h - 27, 3, P["acc"], P["acc2"])
            fg, sub = P["fg"], P["muted"]
        self.create_text(22, (h - 6) * 0.40, text=self._val, anchor="w", fill=fg, font=(FONT, 19, "bold"))
        self.create_text(22, (h - 6) * 0.76, text=self._lab, anchor="w", fill=sub, font=(FONT, 9))


class PillTabs(tk.Canvas):
    """Rounded tab bar with an active white pill and red count badges. items = [(key, label)]"""

    def __init__(self, parent, items, command):
        super().__init__(parent, width=300, height=42, bg=parent.cget("bg"), highlightthickness=0, bd=0, cursor="hand2")
        self.items, self.command, self.sel, self.badges, self.hits = items, command, items[0][0], {}, []
        self.fnt = tkfont.Font(family=FONT, size=10, weight="bold")
        self.fb = tkfont.Font(family=FONT, size=8, weight="bold")
        self.bind("<Button-1>", self._click)
        self.bind("<Configure>", lambda e: self._draw())
        self._fit()

    def _bw(self, k):
        n = self.badges.get(k, (0, None))[0]
        return max(22, self.fb.measure(str(n)) + 14) if n else 0

    def _pw(self, k, label):
        bw = self._bw(k)
        return self.fnt.measure(label) + 36 + (bw + 6 if bw else 0)

    def _fit(self):
        self.configure(width=12 + sum(self._pw(k, l) for k, l in self.items))
        self._draw()

    def set_badges(self, badges):
        if badges != self.badges:
            self.badges = badges; self._fit()

    def select(self, key):
        self.sel = key; self._draw()

    def _draw(self):
        self.delete("all")
        w, h = int(float(self.cget("width"))), 42
        rr(self, 0, 0, w, h, 21, fill=P["field"], outline="")
        x, self.hits = 6, []
        for k, l in self.items:
            pw, bw = self._pw(k, l), self._bw(k)
            if k == self.sel: grad_rr(self, x, 4, x + pw, h - 4, 17, P["acc"], P["acc2"])
            tw = self.fnt.measure(l)
            self.create_text(x + 18, h / 2, text=l, anchor="w", fill=P["grad_fg"] if k == self.sel else P["muted"], font=self.fnt)
            if bw:
                n, col = self.badges[k]
                bx = x + 18 + tw + 8
                rr(self, bx, h / 2 - 9, bx + bw, h / 2 + 9, 9, fill=col, outline="")
                self.create_text(bx + bw / 2, h / 2, text=str(n), fill="#ffffff", font=self.fb)
            self.hits.append((x, x + pw, k)); x += pw

    def _click(self, e):
        for x1, x2, k in self.hits:
            if x1 <= e.x <= x2:
                self.sel = k; self._draw(); self.command(k); return


class Scroll(tk.Frame):
    """Vertically scrolling page; put content in .body"""

    def __init__(self, parent):
        super().__init__(parent, bg=parent.cget("bg"))
        self.cv = tk.Canvas(self, bg=self.cget("bg"), highlightthickness=0, bd=0, yscrollincrement=24)
        self.sb = ttk.Scrollbar(self, orient="vertical", command=self.cv.yview)
        self.cv.configure(yscrollcommand=self.sb.set)
        self.sb.pack(side="right", fill="y"); self.cv.pack(side="left", fill="both", expand=True)
        self.body = tk.Frame(self.cv, bg=self.cget("bg"))
        self._win = self.cv.create_window(0, 0, anchor="nw", window=self.body)
        self.cv.bind("<Configure>", lambda e: self.cv.itemconfigure(self._win, width=e.width))
        self.body.bind("<Configure>", lambda e: self.cv.configure(scrollregion=self.cv.bbox("all")))
        self.bind_all("<MouseWheel>", self._wheel, add="+")

    def _wheel(self, e):
        if not alive(self): return
        try: w = self.winfo_containing(e.x_root, e.y_root)
        except Exception: return
        while w is not None and w is not self: w = getattr(w, "master", None)
        if w is None: return
        if self.body.winfo_reqheight() > self.cv.winfo_height(): self.cv.yview_scroll(int(-e.delta / 120), "units")


class Sidebar(tk.Canvas):
    """Gradient sidebar drawn on one canvas: logo, nav pills with badge, bottom tools"""
    W_OPEN, W_SHUT = 246, 80

    def __init__(self, parent, app):
        super().__init__(parent, width=self.W_OPEN, bg=P["side_b"], highlightthickness=0, bd=0)
        self.app, self.collapsed, self.hover, self.hits = app, False, None, []
        self.bind("<Configure>", lambda e: self.draw())
        self.bind("<Motion>", lambda e: self._set_hover(self._hit(e)))
        self.bind("<Leave>", lambda e: self._set_hover(None))
        self.bind("<Button-1>", self._click)

    def toggle(self):
        self.collapsed = not self.collapsed
        self.configure(width=self.W_SHUT if self.collapsed else self.W_OPEN)
        self.paint()

    def draw(self):
        self.delete("grad")
        w, h = self.winfo_width(), self.winfo_height()
        a, b, c = P["side_a"], P["side_b"], P["side_c"]
        for y in range(0, h, 4):
            t = y / max(h, 1)
            col = blend(a, b, t / 0.55) if t < 0.55 else blend(b, c, (t - 0.55) / 0.45)
            self.create_rectangle(0, y, w, y + 4, fill=col, outline="", tags="grad")
        if P["mode"] == "dark":   # hairline divider against the main area
            self.create_line(w - 1, 0, w - 1, h, fill=P["border"], tags="grad")
        self.tag_lower("grad")
        self.paint()

    def _hit(self, e):
        for x1, y1, x2, y2, kind, arg in self.hits:
            if x1 <= e.x <= x2 and y1 <= e.y <= y2: return (kind, arg)
        return None

    def _set_hover(self, hv):
        if hv != self.hover:
            self.hover = hv
            self.configure(cursor="hand2" if hv else "")
            self.paint()

    def _click(self, e):
        hv = self._hit(e)
        if not hv: return
        kind, arg = hv
        if kind == "page": self.app.show_page(arg)
        elif kind == "burger": self.toggle()
        elif kind == "appearance": self.app.appearance_menu(e.x_root, e.y_root)
        elif kind == "env": self.app.show_env()
        else: self.app.show_shortcuts()

    def paint(self):
        self.delete("ui")
        self.hits = []
        app = self.app
        w = self.winfo_width() if self.winfo_width() > 20 else self.W_OPEN
        h = self.winfo_height() if self.winfo_height() > 100 else 800
        wide = not self.collapsed

        def T(x, y, **kw): return self.create_text(x, y, tags="ui", **kw)
        def logo(x, y, s):   # gradient rounded-square mark with a white Q
            grad_rr(self, x, y, x + s, y + s, 12, P["acc"], P["acc2"], tags="ui")
            T(x + s / 2, y + s / 2, text="Q", fill=P["grad_fg"], font=(FONT, int(s * 0.42), "bold"))
        if wide:
            logo(22, 30, 44)
            T(78, 44, text="QOW", anchor="w", fill=P["fg"], font=(FONT, 20, "bold"))
            T(79, 66, text="Sizing Automation Pro", anchor="w", fill=P["muted"], font=(FONT, 8))
            # outlined version pill, like a product tag
            rr(self, 22, 92, w - 22, 120, 14, fill=blend(P["side_b"], P["acc"], 0.08), outline=blend(P["side_b"], P["acc"], 0.55), tags="ui")
            grad_rr(self, 32, 99, 46, 113, 4, P["acc"], P["acc2"], tags="ui")
            T(54, 106, text=f"Photoshop Studio · {VERSION}", anchor="w", fill=P["fg"], font=(FONT, 8, "bold"))
            bx, by = w - 30, 52
        else:
            logo((w - 44) / 2, 24, 44); bx, by = w / 2, 96
        for dy in (-6, 0, 6): self.create_line(bx - 9, by + dy, bx + 9, by + dy, fill=P["muted"], width=2, capstyle="round", tags="ui")
        self.hits.append((bx - 18, by - 16, bx + 18, by + 16, "burger", None))
        if wide: T(24, 152, text="MENU", anchor="w", fill=blend(P["muted"], P["side_b"], 0.3), font=(FONT, 7, "bold"))
        y, issues = (166 if wide else 140), app.issue_count()
        for key, icon, title, _s in app.PAGES:
            x1, x2, y2 = (16, w - 16, y + 48) if wide else (12, w - 12, y + 48)
            active, hov = key == app.page, self.hover == ("page", key)
            if active:
                rr(self, x1 - 2, y - 2, x2 + 2, y2 + 4, 16, fill=blend(P["side_b"], P["acc"], 0.18), outline="", tags="ui")   # glow
                grad_rr(self, x1, y, x2, y2, 14, P["acc"], P["acc2"], tags="ui")
            elif hov:
                rr(self, x1, y, x2, y2, 14, fill=blend(P["side_b"], P["field"], 0.9), outline=P["border"], tags="ui")
            cx, cy = (x1 + 26 if wide else w / 2), y + 24
            ic = P["grad_fg"] if active else P["muted"]
            T(cx, cy, text=icon, fill=ic, font=("Segoe UI Symbol", 13))
            if wide: T(cx + 26, cy, text=title, anchor="w", fill=P["grad_fg"] if active else P["fg"], font=(FONT, 11, "bold" if active else "normal"))
            if key == "roster" and issues:
                bxx, byy = (x2 - 28, cy) if wide else (x2 - 10, y + 10)
                self.create_oval(bxx - 11, byy - 11, bxx + 11, byy + 11, fill=P["err"], outline="", tags="ui")
                T(bxx, byy, text=str(min(issues, 99)), fill="#ffffff", font=(FONT, 8, "bold"))
            self.hits.append((x1, y, x2, y2, "page", key)); y += 56
        y = h - (110 if wide else 90)
        for icon, title, kind in (("◐", "Appearance", "appearance"),):
            x1, x2 = (16, w - 16) if wide else (12, w - 12)
            hov = self.hover == (kind, None)
            rr(self, x1, y, x2, y + 46, 14, fill=blend(P["side_b"], P["field"], 0.9 if hov else 0.5), outline=P["border"], tags="ui")
            cx = x1 + 26 if wide else w / 2
            T(cx, y + 23, text=icon, fill=P["acc_text"], font=("Segoe UI Symbol", 13))
            if wide: T(cx + 26, y + 23, text=title, anchor="w", fill=P["fg"], font=(FONT, 11))
            self.hits.append((x1, y, x2, y + 46, kind, None)); y += 52
        if wide: T(28, h - 22, text="© QOW Sizing Automation Pro", anchor="w", fill=P["muted"], font=(FONT, 8))


# ------------------------------------------------------------------ app
class App(tk.Tk):
    PAGES = (("dashboard", "⌂", "Dashboard", "Overview of your batch, setup and sizes"),
             ("setup", "⚙", "Setup", "Template, profiles and export"),
             ("sizes", "▦", "Sizes", "Size chart and presets"),
             ("roster", "☰", "Roster", "Players, numbers and sizes"),
             ("run", "▶", "Run", "Batch, progress and report"))
    TITLES = {"dashboard": ("Sizing", "Dashboard"), "setup": ("Project", "Setup"), "sizes": ("Size", "Chart"),
              "roster": ("Team", "Roster"), "run": ("Batch", "Run")}   # white word + accent word

    def __init__(self):
        super().__init__()
        self.dnd_ok = False
        if TkinterDnD:
            try: TkinterDnD._require(self); self.dnd_ok = True
            except Exception: pass
        self.cfg = load_json(CONFIG)
        cfg = self.cfg
        if cfg.get("ui") != 3: cfg.update(ui=3, theme=DEFAULT_ACCENT, mode="dark", page="dashboard")   # new look: start from the new default
        self._dash_job, self.roster_filter = None, "all"
        try: self.user_name = cfg.get("user") or getpass.getuser().replace(".", " ").replace("_", " ").title()
        except Exception: self.user_name = "User"
        self.theme = cfg.get("theme") if cfg.get("theme") in ACCENTS else DEFAULT_ACCENT
        self.mode = cfg.get("mode") if cfg.get("mode") in ("dark", "light") else "dark"
        self.page = cfg.get("page") if cfg.get("page") in [p[0] for p in self.PAGES] else "dashboard"
        set_palette(self.mode, self.theme)
        self.title("QOW Sizing Automation Pro")
        self.geometry("1440x900"); self.minsize(1180, 760); self.configure(bg=P["bg"])
        self.pause_ev, self.cancel_ev = threading.Event(), threading.Event()
        self.pause_ev.set()
        self.last_export = self.last_report = self.run_info = None
        self.v = {k: tk.StringVar(value=d) for k, d in dict(
            tpl="", out="", garment="T-Shirt", fmt="JPG", mode="CMYK", dpi="150",
            naming=NAMING[0], case="UPPERCASE", name="", no="", size="Small", search="", profile="").items()}
        self.v_notify = tk.BooleanVar(value=bool(cfg.get("notify", True)))
        self.v_sound = tk.BooleanVar(value=bool(cfg.get("sound", True)))
        self.v_report = tk.BooleanVar(value=bool(cfg.get("report", True)))
        self.v_sort = tk.BooleanVar(value=bool(cfg.get("sort", False)))
        self.v_pad = tk.BooleanVar(value=bool(cfg.get("pad", False)))
        self.shutdown = tk.BooleanVar()
        self.v["psver"] = tk.StringVar(value=cfg.get("ps_choice") or AUTO_PS); self.ps_map = {}
        self.chart = valid_chart([[c[0], c[1], c[2]] for c in cfg.get("chart", []) if isinstance(c, list) and len(c) == 3]) or default_chart(1.0)
        self.profiles = load_json(PROFILE_FILE)
        self.v["search"].trace_add("write", lambda *_: self.refresh_tree())
        for k in ("tpl", "out", "garment", "fmt", "mode", "dpi"): self.v[k].trace_add("write", lambda *_: self.queue_dash())
        # state that survives theme rebuilds
        self.rows, self._next_id, self.undo_stack, self.redo_stack = [], 1, [], []
        self.add_rows([("SANTOS", "10", "Small"), ("REYES", "7", "Medium")], undo=False)
        self.log_lines, self.running, self.paused = [], False, False
        self.status_text, self.prog_val, self.prog_max = "Ready.", 0, 1
        self.met_vals = {k: "0" for k in ("Total", "Success", "Failed", "Time", "ETA", "Speed")}
        self.ps_ok, self.sort_col, self.sort_rev, self._ed, self._hint_job = None, None, False, None, None
        self.ps_ver = None
        self.psd = {"state": "idle"}
        self.chips, self.size_combos = {}, []
        self._style(); self._build(); self._apply_state()
        for i, (k, *_r) in enumerate(self.PAGES, 1):
            self.bind_all(f"<Control-Key-{i}>", lambda e, k=k: self.show_page(k))
        for seq in ("<Control-k>", "<Control-K>"):
            for cls in ("all", "Entry", "Text", "TCombobox"):
                self.bind_class(cls, seq, lambda e: (self.palette(), "break")[1])
        for seq, fn in (("<Control-z>", self.undo), ("<Control-Z>", self.redo), ("<Control-y>", self.redo)):
            self.bind_all(seq, lambda e, fn=fn: self._edit_key(fn))
        self.bind_all("<Control-n>", lambda e: self.focus_new_player()); self.bind_all("<Control-s>", lambda e: self.save_profile())
        self.bind_all("<F1>", lambda e: self.show_shortcuts())
        self.refresh_ps_list(); self.after(300, self.check_ps)

    # ---------- styling ----------
    def _style(self):
        s = ttk.Style(self); s.theme_use("clam")
        s.configure("TCombobox", fieldbackground=P["field"], background=P["field"], foreground=P["fg"], arrowcolor=P["muted"],
                    bordercolor=P["border"], lightcolor=P["field"], darkcolor=P["field"], selectbackground=P["field"],
                    selectforeground=P["fg"], padding=4, arrowsize=14)
        s.map("TCombobox", fieldbackground=[("readonly", P["field"])], foreground=[("readonly", P["fg"])],
              bordercolor=[("focus", P["acc"]), ("hover", P["acc"])], background=[("active", P["field"])],
              arrowcolor=[("hover", P["acc_text"])])
        for opt, val in (("background", P["card"]), ("foreground", P["fg"]), ("selectBackground", P["acc"]),
                         ("selectForeground", P["acc_fg"]), ("font", (FONT, 10))):
            self.option_add(f"*TCombobox*Listbox.{opt}", val)
        s.configure("Q.Horizontal.TProgressbar", background=P["acc"], troughcolor=P["field"], bordercolor=P["field"],
                    lightcolor=P["acc"], darkcolor=P["acc"], thickness=12)
        s.configure("Q.Treeview", background=P["card"], fieldbackground=P["card"], foreground=P["fg"], bordercolor=P["card"],
                    lightcolor=P["card"], darkcolor=P["card"], rowheight=32, font=(FONT, 10), borderwidth=0)
        s.map("Q.Treeview", background=[("selected", P["acc"])], foreground=[("selected", P["acc_fg"])])
        s.configure("Q.Treeview.Heading", background=P["field"], foreground=P["muted"], relief="flat",
                    font=(FONT, 9, "bold"), padding=(8, 6), borderwidth=0)
        s.map("Q.Treeview.Heading", background=[("active", P["border"])], foreground=[("active", P["fg"])])
        s.configure("Vertical.TScrollbar", background=P["field"], troughcolor=P["card"], bordercolor=P["card"],
                    arrowcolor=P["muted"], lightcolor=P["field"], darkcolor=P["field"])
        s.map("Vertical.TScrollbar", background=[("active", P["border"])])

    # ---------- widget helpers ----------
    def lbl(self, parent, text, muted=False, size=9, bold=True, fg=None, **kw):
        return tk.Label(parent, text=text, bg=kw.pop("bg", parent.cget("bg")), fg=fg or (P["muted"] if muted else P["fg"]),
                        font=(FONT, size, "bold" if bold else "normal"), **kw)

    def card(self, parent, title=None, fit=True):
        o = RCard(parent, fit=fit)
        if title:
            hd = tk.Frame(o.body, bg=P["card"]); hd.pack(anchor="w", fill="x", pady=(0, 12))
            if title in CARD_ICONS: IconTile(hd, CARD_ICONS[title]).pack(side="left", padx=(0, 12))
            tk.Label(hd, text=title, bg=P["card"], fg=P["fg"], font=(FONT, 12, "bold")).pack(side="left")
        b = tk.Frame(o.body, bg=P["card"]); b.pack(fill="both", expand=True)
        return o, b

    def btn(self, parent, text, cmd, kind="secondary", **kw):
        return RBtn(parent, text, cmd, kind, **kw)

    def entry(self, parent, var, w=18, **kw):
        return tk.Entry(parent, textvariable=var, width=w, bg=P["field"], fg=P["fg"], insertbackground=P["acc_text"], relief="flat",
                        highlightthickness=1, highlightbackground=P["border"], highlightcolor=P["acc"], font=(FONT, 10),
                        selectbackground=P["acc"], selectforeground=P["acc_fg"], **kw)

    def eyebrow(self, parent, text, bg=None):
        """Small accent label with a gradient '|' marker, e.g.  | QOW Sizing Automation"""
        bg = bg or parent.cget("bg")
        f = tk.Frame(parent, bg=bg)
        c = tk.Canvas(f, width=4, height=14, bg=bg, highlightthickness=0, bd=0); c.pack(side="left", padx=(0, 8))
        grad_bar(c, 0, 0, 14, 3, P["acc"], P["acc2"])
        tk.Label(f, text=text, bg=bg, fg=P["acc_text"], font=(FONT, 9, "bold")).pack(side="left")
        return f

    def combo(self, parent, var, vals, w=18):
        return ttk.Combobox(parent, textvariable=var, values=vals, width=w, state="readonly", font=(FONT, 10))

    def size_combo(self, parent, var, w=9):
        c = self.combo(parent, var, self.labels(), w); self.size_combos.append(c); return c

    def badge(self, parent, text, color):
        return tk.Label(parent, text=text, fg=color, bg=blend(color, parent.cget("bg"), 0.82), font=(FONT, 9, "bold"), padx=10, pady=3)

    def check(self, parent, text, var):
        return tk.Checkbutton(parent, text=text, variable=var, command=self._save, bg=parent.cget("bg"), fg=P["fg"], selectcolor=P["field"],
                              activebackground=parent.cget("bg"), activeforeground=P["fg"], highlightthickness=0, font=(FONT, 9))

    def menu(self):
        return tk.Menu(self, tearoff=0, bg=P["card"], fg=P["fg"], activebackground=P["acc"], activeforeground=P["acc_fg"], bd=0)

    def dialog(self, title, w, h):
        d = tk.Toplevel(self); d.title(title); d.configure(bg=P["card"]); d.transient(self); d.resizable(False, False)
        x, y = self.winfo_rootx() + (self.winfo_width() - w) // 2, self.winfo_rooty() + 110
        d.geometry(f"{w}x{h}+{x}+{y}"); d.bind("<Escape>", lambda e: d.destroy())
        return d

    def sdict(self, key=None):  # size-chart helpers
        return {c["label"].lower(): c["label"] for c in self.chart}

    def labels(self):
        return [c["label"] for c in self.chart]

    def canon(self, size):
        return self.sdict().get(size.strip().lower())

    def size_keys(self):
        return {"size label", "size"} | set(self.sdict())

    # ---------- layout ----------
    def _build(self):
        self.chips, self.size_combos = {}, []
        self.columnconfigure(1, weight=1); self.rowconfigure(0, weight=1)
        self.sidebar = Sidebar(self, self); self.sidebar.grid(row=0, column=0, sticky="ns")
        main = tk.Frame(self, bg=P["bg"]); main.grid(row=0, column=1, sticky="nsew")
        main.columnconfigure(0, weight=1); main.rowconfigure(2, weight=1)
        hd = tk.Frame(main, bg=P["bg"]); hd.grid(row=0, column=0, sticky="ew", padx=28, pady=(20, 2))
        tl = tk.Frame(hd, bg=P["bg"]); tl.pack(side="left")
        self.eyebrow(tl, "QOW Sizing Automation").pack(anchor="w", pady=(0, 4))
        tr = tk.Frame(tl, bg=P["bg"]); tr.pack(anchor="w")
        self.h_title = tk.Label(tr, bg=P["bg"], fg=P["fg"], font=(FONT, 24, "bold")); self.h_title.pack(side="left")
        self.h_title2 = tk.Label(tr, bg=P["bg"], fg=P["acc_text"], font=(FONT, 24, "bold")); self.h_title2.pack(side="left", padx=(8, 0))
        self.h_sub = tk.Label(tl, bg=P["bg"], fg=P["muted"], font=(FONT, 10)); self.h_sub.pack(anchor="w")
        chev = tk.Label(hd, text="⌄", bg=P["bg"], fg=P["muted"], font=(FONT, 14), cursor="hand2"); chev.pack(side="right", padx=(4, 0))
        nb = tk.Frame(hd, bg=P["bg"], cursor="hand2"); nb.pack(side="right", padx=(8, 0))
        tk.Label(nb, text="Welcome back,", bg=P["bg"], fg=P["muted"], font=(FONT, 9)).pack(anchor="w")
        self.h_name = tk.Label(nb, text=self.user_name, bg=P["bg"], fg=P["fg"], font=(FONT, 14, "bold")); self.h_name.pack(anchor="w")
        self.avatar = tk.Canvas(hd, width=52, height=52, bg=P["bg"], highlightthickness=0, cursor="hand2"); self.avatar.pack(side="right", padx=(10, 0))
        for w in (chev, nb, self.h_name, self.avatar): w.bind("<Button-1>", lambda e: self.appearance_menu(e.x_root, e.y_root))
        self.btn(hd, "⌕", self.palette, w=46, h=46, size=14, rad=23).pack(side="right", padx=(14, 0))
        psf = tk.Frame(hd, bg=P["bg"]); psf.pack(side="right")
        self.ps_badge = tk.Label(psf, font=(FONT, 9, "bold"), padx=12, pady=5, cursor="hand2"); self.ps_badge.pack(anchor="e")
        tk.Label(psf, text=VERSION, bg=P["bg"], fg=P["muted"], font=(FONT, 8)).pack(anchor="e", pady=(3, 0))
        self.ps_badge.bind("<Button-1>", lambda e: self.show_env())
        sb = tk.Frame(main, bg=P["bg"]); sb.grid(row=1, column=0, sticky="ew", padx=28, pady=(8, 10))
        self.h_info = tk.Label(sb, bg=P["bg"], fg=P["muted"], font=(FONT, 9)); self.h_info.pack(side="left")
        self.btn(sb, "≡", lambda: self.appearance_menu(), w=44, h=38, size=12, rad=12).pack(side="right")
        self.btn(sb, "Quick actions   Ctrl+K", self.palette, "primary", h=38, rad=12).pack(side="right", padx=8)
        self.btn(sb, "▦   " + time.strftime("%d %B %Y"), None, w=176, h=38, rad=12).pack(side="right")
        self.stage = tk.Frame(main, bg=P["bg"]); self.stage.grid(row=2, column=0, sticky="nsew", padx=28, pady=(0, 20))
        self.stage.columnconfigure(0, weight=1); self.stage.rowconfigure(0, weight=1)
        self.pages = {"dashboard": self._pg_dash(self.stage), "setup": self._pg_setup(self.stage), "sizes": self._pg_sizes(self.stage),
                      "roster": self._pg_roster(self.stage), "run": self._pg_run(self.stage)}
        for f in self.pages.values(): f.grid(row=0, column=0, sticky="nsew")
        self.show_page(self.page, save=False)
        if self.dnd_ok:
            for w in (self, *self.pages.values()): self._dnd(w)

    def show_page(self, key, save=True):
        self.end_edit(True)
        self.page = key; self.pages[key].tkraise()
        if alive(getattr(self, "sidebar", None)): self.sidebar.paint()
        info = next(p for p in self.PAGES if p[0] == key)
        t1, t2 = self.TITLES.get(key, ("", info[2]))
        self.h_title.config(text=t1); self.h_title2.config(text=t2)
        self.h_title2.pack_configure(padx=(8, 0) if t1 else (0, 0)); self.h_sub.config(text=info[3])
        if save: self._save()

    def issue_count(self):
        try: return len(self.issues())
        except Exception: return 0

    def appearance_menu(self, x=None, y=None):
        m = self.menu()
        m.add_command(label="Switch to " + ("light" if self.mode == "dark" else "dark") + " mode", command=self.toggle_mode)
        m.add_separator()
        for n in ACCENTS: m.add_command(label=("●   " if n == self.theme else "○   ") + n, command=lambda n=n: self.apply_theme(n))
        m.add_separator(); m.add_command(label="Change display name…", command=self.rename_user)
        m.tk_popup(self.winfo_pointerx() if x is None else x, self.winfo_pointery() if y is None else y)

    def rename_user(self):
        n = simpledialog.askstring("Display name", "Name shown in the header:", initialvalue=self.user_name, parent=self)
        if n and n.strip():
            self.user_name = n.strip(); self.h_name.config(text=self.user_name); self.paint_avatar(); self._save()

    def paint_avatar(self):
        c = getattr(self, "avatar", None)
        if not alive(c): return
        c.delete("all")
        c.create_oval(2, 2, 48, 48, fill=P["acc_dim"], outline=P["card"], width=2)
        c.create_text(25, 25, text=(self.user_name[:1] or "Q").upper(), fill=P["acc_text"], font=(FONT, 16, "bold"))
        col = P["ok"] if self.ps_ok else (P["warn"] if self.ps_ok is False else P["muted"])
        c.create_oval(34, 34, 48, 48, fill=col, outline=P["bg"], width=2)

    def set_roster_filter(self, key):
        self.roster_filter = key; self.refresh_tree()

    # ---------- Dashboard page ----------
    MET_LABELS = {"Total": "Total players", "Success": "Exported", "Failed": "Failed", "Time": "Elapsed", "ETA": "ETA", "Speed": "Speed"}

    SEC_EYEBROW = {"Batch overview": "Live progress", "Setup at a glance": "Configuration", "Batch details": "Metrics", "Sizes": "Size analytics"}

    def sec(self, parent, text, row):
        f = tk.Frame(parent, bg=P["bg"]); f.grid(row=row, column=0, sticky="w", pady=(18, 10))
        self.eyebrow(f, self.SEC_EYEBROW.get(text, "Overview")).pack(anchor="w", pady=(0, 4))
        tk.Label(f, text=text, bg=P["bg"], fg=P["fg"], font=(FONT, 16, "bold")).pack(anchor="w")

    def _legend(self, parent, color, text):
        f = tk.Frame(parent, bg=P["card"])
        tk.Label(f, text="●", fg=color, bg=P["card"], font=(FONT, 9)).pack(side="left")
        l = tk.Label(f, text=text, fg=P["fg"], bg=P["card"], font=(FONT, 10)); l.pack(side="left", padx=(6, 0))
        return f, l

    def _pg_dash(self, parent):
        sc = Scroll(parent); B = sc.body; B.columnconfigure(0, weight=1)
        self.sec(B, "Batch overview", 0)
        top = tk.Frame(B, bg=P["bg"]); top.grid(row=1, column=0, sticky="ew"); top.columnconfigure(1, weight=1)
        o, b = self.card(top, fit=False); o.configure(width=270); o.grid(row=0, column=0, sticky="nsew", padx=(0, 14))
        mid = tk.Frame(b, bg=P["card"]); mid.place(relx=0.5, rely=0.5, anchor="center")
        self.d_donut = Donut(mid, 190, 26, 30); self.d_donut.pack(pady=(0, 12)); self.d_leg = {}
        for k, col, t in (("done", P["ok"], "Exported (0)"), ("pend", P["info"], "Pending (0)"), ("fail", P["err"], "Failed (0)")):
            f, l = self._legend(mid, col, t); f.pack(anchor="w", padx=10, pady=2); self.d_leg[k] = l
        rt = tk.Frame(top, bg=P["bg"]); rt.grid(row=0, column=1, sticky="nsew"); rt.columnconfigure(0, weight=1)
        o, b = self.card(rt, "Size wise"); o.grid(row=0, column=0, sticky="ew", pady=(0, 14))
        self.d_size = PillTable(b, [("Size", 3, "w"), ("Players", 2, "c"), ("Exported", 2, "c"), ("Failed", 2, "c"), ("Pending", 2, "c"), ("%", 1, "c")]); self.d_size.pack(fill="x")
        o, b = self.card(rt, "Readiness"); o.grid(row=1, column=0, sticky="ew")
        self.d_ready = PillTable(b, [("Check", 2, "w"), ("Status", 7, "w")]); self.d_ready.pack(fill="x")

        self.sec(B, "Setup at a glance", 2)
        mid = tk.Frame(B, bg=P["bg"]); mid.grid(row=3, column=0, sticky="ew")
        mid.columnconfigure((0, 1), weight=2, uniform="g"); mid.columnconfigure(2, weight=3, uniform="g")
        self.d_ab = []
        for col, (head, hcol, l1, l2, c1, c2) in enumerate((("Roster", P["acc_text"], "Ready", "Issues", P["acc"], P["warn"]),
                                                               ("Exported", P["ok"], "Exported", "Remaining", P["ok"], P["info"]))):
            o, b = self.card(mid); o.grid(row=0, column=col, sticky="ew", padx=(0, 14))
            d = Donut(b, 100, 13, 13); d.pack(side="left")
            tx = tk.Frame(b, bg=P["card"]); tx.pack(side="left", padx=(16, 0))
            hl = tk.Label(tx, text=head, fg=hcol, bg=P["card"], font=(FONT, 12, "bold")); hl.pack(anchor="w", pady=(0, 4))
            f1, a1 = self._legend(tx, c1, l1 + " (0)"); f1.pack(anchor="w"); f2, a2 = self._legend(tx, c2, l2 + " (0)"); f2.pack(anchor="w")
            self.d_ab.append((d, hl, a1, a2, l1, l2))
        o, b = self.card(mid); o.grid(row=0, column=2, sticky="ew"); self.d_stat = {}
        for i, (k, lab) in enumerate((("sizes", "Sizes in chart"), ("garment", "Garment"), ("fmt", "Format"), ("mode", "Colour mode"))):
            b.columnconfigure(i, weight=1, uniform="s")
            v = tk.Label(b, text="–", fg=P["acc_text"], bg=P["card"], font=(FONT, 17, "bold")); v.grid(row=0, column=i, sticky="w", pady=(18, 0))
            tk.Label(b, text=lab, fg=P["muted"], bg=P["card"], font=(FONT, 10)).grid(row=1, column=i, sticky="w")
            self.d_stat[k] = v

        self.sec(B, "Batch details", 4)
        tl = tk.Frame(B, bg=P["bg"]); tl.grid(row=5, column=0, sticky="ew"); self.dmet = {}
        for i, k in enumerate(self.met_vals):
            tl.columnconfigure(i, weight=1, uniform="dt")
            t = StatTile(tl, self.MET_LABELS[k], dark=(i == 0)); t.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 8, 0)); self.dmet[k] = t

        self.sec(B, "Sizes", 6)
        ch = tk.Frame(B, bg=P["bg"]); ch.grid(row=7, column=0, sticky="ew", pady=(0, 24)); ch.columnconfigure((0, 1), weight=1, uniform="c")
        self.d_bars = []
        for col, title in ((0, "Players per size"), (1, "Size chart (inches)")):
            o, b = self.card(ch, title); o.grid(row=0, column=col, sticky="ew", padx=(0, 7) if col == 0 else (7, 0)); b.columnconfigure(1, weight=1)
            left = tk.Frame(b, bg=P["card"]); left.grid(row=0, column=0, sticky="w", padx=(0, 10))
            big = tk.Label(left, text="0", fg=P["fg"], bg=P["card"], font=(FONT, 28, "bold")); big.pack(anchor="w", pady=(40, 0))
            unit = tk.Label(left, text="", fg=P["fg"], bg=P["card"], font=(FONT, 12)); unit.pack(anchor="w")
            cap = tk.Label(left, text="", fg=P["ok"], bg=P["card"], font=(FONT, 9)); cap.pack(anchor="w", pady=(8, 0))
            bc = BarChart(b, 240); bc.grid(row=0, column=1, sticky="nsew"); self.d_bars.append((bc, big, unit, cap))
        return sc

    def queue_dash(self):
        if self._dash_job is None: self._dash_job = self.after(60, self._dash_run)

    def _dash_run(self):
        self._dash_job = None
        try: self.refresh_dash()
        except tk.TclError: pass

    def refresh_dash(self):
        if not alive(getattr(self, "d_donut", None)): return
        rows, n = self.rows, len(self.rows)
        isdone = lambda r: r["run"].startswith("✔"); isfail = lambda r: r["run"].startswith("✘")
        done, fail = sum(map(isdone, rows)), sum(map(isfail, rows)); pend = n - done - fail
        pct = round(100 * done / n) if n else 0
        self.d_donut.set([(done, P["ok"]), (pend, P["info"]), (fail, P["err"])], f"{pct}%")
        for k, t in (("done", f"Exported ({done})"), ("pend", f"Pending ({pend})"), ("fail", f"Failed ({fail})")): self.d_leg[k].config(text=t)
        iss = self.issues(); bad = len(iss); ready = n - bad
        da, db = self.d_ab
        da[0].set([(ready, P["acc"]), (bad, P["warn"])], f"{round(100 * ready / n) if n else 0}%")
        da[1].config(text=f"Roster: {n}"); da[2].config(text=f"{da[4]} ({ready})"); da[3].config(text=f"{da[5]} ({bad})")
        db[0].set([(done, P["ok"]), (n - done, blend(P["ok"], P["card"], 0.75))], f"{pct}%")
        db[1].config(text=f"Exported: {done}"); db[2].config(text=f"{db[4]} ({done})"); db[3].config(text=f"{db[5]} ({n - done})")
        order = self.labels(); known = {l.lower() for l in order}; trs = []
        for lab in order:
            rs = [r for r in rows if r["size"].strip().lower() == lab.lower()]
            if not rs: continue
            d, f = sum(map(isdone, rs)), sum(map(isfail, rs))
            trs.append(([lab, len(rs), d, f, len(rs) - d - f, f"{round(100 * d / len(rs))}%"], "red" if f else ("green" if d == len(rs) else "blue")))
        unk = [r for r in rows if r["size"].strip().lower() not in known]
        if unk: trs.append((["Unknown size", len(unk), 0, 0, len(unk), "–"], "red"))
        self.d_size.set(trs or [(["No players yet", "–", "–", "–", "–", "–"], "blue")])
        tpl, out = self.v["tpl"].get(), self.v["out"].get(); st = self.psd.get("state", "idle"); miss = self.psd_missing()
        errc = sum(1 for v in iss.values() if v[1] == "err"); warnc = sum(1 for v in iss.values() if v[1] == "warn")
        short = lambda t: t if len(t) < 60 else "…" + t[-58:]
        R = [(["PSD template", os.path.basename(tpl) if os.path.isfile(tpl) else "Not selected or not found"], "green" if os.path.isfile(tpl) else "red"),
             (["Output folder", short(out) if os.path.isdir(out) else "Not selected or not found"], "green" if os.path.isdir(out) else "red"),
             (["Photoshop", f"{self.ps_label()} connected" if self.ps_ok else "Not detected (launches when the batch starts)"], "green" if self.ps_ok else "blue")]
        if st == "done": R.append((["PSD layers", "All required layers found" if not miss else "Missing: " + ", ".join(miss)], "green" if not miss else "red"))
        else: R.append((["PSD layers", "Scanning…" if st == "scanning" else "Not scanned yet"], "blue"))
        R.append((["Size chart", f"{len(self.chart)} sizes · {self.v['garment'].get()}"], "green"))
        R.append((["Roster", f"{n} players · {warnc} warning(s) · {errc} invalid"], "red" if errc else ("blue" if warnc else "green")))
        self.d_ready.set(R)
        self.d_stat["sizes"].config(text=str(len(self.chart))); self.d_stat["garment"].config(text=self.v["garment"].get())
        self.d_stat["fmt"].config(text=f"{self.v['fmt'].get()} · {self.v['dpi'].get()}"); self.d_stat["mode"].config(text=self.v["mode"].get())
        self._paint_met()
        cnt = Counter(r["size"].strip().lower() for r in rows)
        bc, big, unit, cap = self.d_bars[0]
        bc.set([(l, cnt.get(l.lower(), 0), f"{round(100 * cnt.get(l.lower(), 0) / n) if n else 0}%") for l in order])
        big.config(text=f"{n:,}"); unit.config(text="players"); cap.config(text=f"{sum(1 for l in order if cnt.get(l.lower()))} of {len(order)} sizes used")
        bc, big, unit, cap = self.d_bars[1]
        bc.set([(c["label"], float(c["w"]), f'{c["h"]}"') for c in self.chart])
        big.config(text=f'{max(float(c["w"]) for c in self.chart):g}"'); unit.config(text="widest"); cap.config(text="width bars · height below")
        self.h_info.config(text=f"{n} players · {len(self.chart)} sizes · {self.v['garment'].get()} · {self.v['fmt'].get()} {self.v['dpi'].get()} dpi")
        if alive(getattr(self, "sidebar", None)): self.sidebar.paint()

    def _paint_met(self):
        for d in (getattr(self, "met", {}), getattr(self, "dmet", {})):
            for k, t in d.items():
                try: t.config(text=self.met_vals[k])
                except tk.TclError: pass

    # ---------- Setup page ----------
    def _pg_setup(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.rowconfigure(0, weight=1)
        pg.columnconfigure(0, weight=3, uniform="s"); pg.columnconfigure(1, weight=2, uniform="s")
        L = tk.Frame(pg, bg=P["bg"]); L.grid(row=0, column=0, sticky="nsew", padx=(0, 8)); L.columnconfigure(0, weight=1)
        R = tk.Frame(pg, bg=P["bg"]); R.grid(row=0, column=1, sticky="nsew", padx=(8, 0)); R.columnconfigure(0, weight=1)

        o, b = self.card(L, "Files"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12)); b.columnconfigure(1, weight=1)
        drop = tk.Label(b, text="⇩   Drop a PSD / PSB here, or a folder to set the output" if self.dnd_ok
                        else "Click Browse to choose your PSD template and output folder",
                        bg=P["field"], fg=P["muted"], font=(FONT, 10), pady=12, highlightthickness=1, highlightbackground=P["border"])
        drop.grid(row=0, column=0, columnspan=4, sticky="ew", pady=(0, 10))
        for r, (t, k, cmd) in enumerate([("PSD Template", "tpl", self.pick_psd), ("Output Folder", "out", self.pick_out)], 1):
            self.lbl(b, t).grid(row=r, column=0, sticky="w", padx=(0, 12))
            self.entry(b, self.v[k], 24).grid(row=r, column=1, sticky="ew", ipady=4, pady=4)
            self.btn(b, "Browse", cmd).grid(row=r, column=2, padx=(8, 0))
            rb = self.btn(b, "Recent ▾", None, w=84); rb.grid(row=r, column=3, padx=(6, 0))
            rb.command = lambda k=k, rb=rb: self.recent_menu(k, rb)
        self.lbl(b, "Layer names:  Name / Player Name / PName   ·   Number / No / #   ·   Size / Size Label / a size name\n"
                    "Include “Logo” in a layer name to protect it from distortion.", muted=True, size=8, bold=False, justify="left"
                 ).grid(row=3, column=0, columnspan=4, sticky="w", pady=(8, 0))
        if self.dnd_ok:
            for w in (drop, o): self._dnd(w)

        o, b = self.card(L, "Export settings"); o.grid(row=1, column=0, sticky="ew", pady=(0, 12))
        b.columnconfigure((0, 1), weight=1, uniform="e")
        for i, (t, k, vals) in enumerate([("Garment type", "garment", list(GARMENT_SCALE)), ("File format", "fmt", ["JPG", "PNG", "PDF"]),
                                          ("Colour mode", "mode", ["RGB", "CMYK"]), ("Export DPI", "dpi", ["72", "150", "300"])]):
            r, c = (i // 2) * 2, i % 2
            self.lbl(b, t).grid(row=r, column=c, sticky="w", padx=(0 if c == 0 else 8, 0))
            self.combo(b, self.v[k], vals, 16).grid(row=r + 1, column=c, sticky="ew", padx=(0 if c == 0 else 8, 0 if c else 8), pady=(2, 8))

        o, b = self.card(L, "File naming"); o.grid(row=2, column=0, sticky="ew"); b.columnconfigure(1, weight=1)
        self.lbl(b, "Naming format").grid(row=0, column=0, sticky="w", padx=(0, 12))
        self.combo(b, self.v["naming"], NAMING, 30).grid(row=0, column=1, sticky="ew", pady=3)
        self.lbl(b, "Auto text case").grid(row=1, column=0, sticky="w", padx=(0, 12))
        self.combo(b, self.v["case"], ["UPPERCASE", "lowercase", "Title Case", "As Typed"], 30).grid(row=1, column=1, sticky="ew", pady=3)

        o, b = self.card(R, "Profiles (client / team)"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12)); b.columnconfigure(0, weight=1)
        self.prof_combo = self.combo(b, self.v["profile"], sorted(self.profiles), 24); self.prof_combo.grid(row=0, column=0, columnspan=3, sticky="ew")
        self.btn(b, "Load", self.load_profile, "primary").grid(row=1, column=0, sticky="ew", pady=(8, 0), padx=(0, 6))
        self.btn(b, "Save…", self.save_profile).grid(row=1, column=1, sticky="ew", pady=(8, 0), padx=(0, 6))
        self.btn(b, "Delete", self.delete_profile).grid(row=1, column=2, sticky="ew", pady=(8, 0))
        b.columnconfigure((1, 2), weight=1)
        self.lbl(b, "A profile stores export settings, naming, size chart, PSD template and output folder.", muted=True, size=8, bold=False,
                 wraplength=300, justify="left").grid(row=2, column=0, columnspan=3, sticky="w", pady=(8, 0))

        o, b = self.card(R, "PSD layer check"); o.grid(row=1, column=0, sticky="ew"); b.columnconfigure(1, weight=1)
        self.psd_w = {}
        for r, t in enumerate(("Name layer", "Number layer", "Size layer", "Logo layer(s)")):
            self.lbl(b, t).grid(row=r, column=0, sticky="w", pady=4, padx=(0, 10))
            bd = self.badge(b, "–", P["muted"]); bd.grid(row=r, column=1, sticky="w")
            dt = self.lbl(b, "", muted=True, size=8, bold=False, wraplength=200, justify="left"); dt.grid(row=r, column=2, sticky="w", padx=8)
            self.psd_w[t] = (bd, dt)
        self.psd_status = self.lbl(b, "", muted=True, size=9, bold=False, wraplength=330, justify="left")
        self.psd_status.grid(row=4, column=0, columnspan=3, sticky="w", pady=(10, 6))
        self.btn(b, "↻  Re-scan PSD", lambda: self.scan_psd(True), "info").grid(row=5, column=0, columnspan=3, sticky="w")

        o, b = self.card(R, "Photoshop version"); o.grid(row=2, column=0, sticky="ew", pady=(12, 0)); b.columnconfigure(0, weight=1)
        self.ps_combo = self.combo(b, self.v["psver"], [AUTO_PS] + list(self.ps_map), 30); self.ps_combo.grid(row=0, column=0, sticky="ew")
        self.ps_combo.bind("<<ComboboxSelected>>", lambda e: self.ps_choice_changed())
        self.btn(b, "↻", self.refresh_ps_list, w=36).grid(row=0, column=1, padx=(6, 0))
        self.lbl(b, "Works with Photoshop CS6 through 2026 and newer. Use Auto, or pick one version when several are installed.",
                 muted=True, size=8, bold=False, wraplength=300, justify="left").grid(row=1, column=0, columnspan=2, sticky="w", pady=(8, 0))
        return pg

    # ---------- Sizes page ----------
    def _pg_sizes(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.rowconfigure(0, weight=1)
        pg.columnconfigure(0, weight=3, uniform="z"); pg.columnconfigure(1, weight=2, uniform="z")
        o, b = self.card(pg, "Size chart (inches)", fit=False); o.grid(row=0, column=0, sticky="nsew", padx=(0, 8))
        b.rowconfigure(1, weight=1); b.columnconfigure(0, weight=1)
        bar = tk.Frame(b, bg=P["card"]); bar.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        self.btn(bar, "+  Add size", self.chart_add, "primary").pack(side="left")
        self.btn(bar, "Delete", self.chart_delete).pack(side="left", padx=6)
        self.btn(bar, "▲", lambda: self.chart_move(-1), w=36).pack(side="left")
        self.btn(bar, "▼", lambda: self.chart_move(1), w=36).pack(side="left", padx=6)
        self.btn(bar, "Export…", self.export_chart).pack(side="right")
        self.btn(bar, "Import…", self.import_chart).pack(side="right", padx=6)
        self.ctree = t = ttk.Treeview(b, columns=("label", "w", "h"), show="headings", style="Q.Treeview", selectmode="extended")
        for c, (title, w, anc) in zip(("label", "w", "h"), (("Size", 220, "w"), ("Width", 120, "center"), ("Height", 120, "center"))):
            t.heading(c, text=title, anchor=anc); t.column(c, width=w, anchor=anc, stretch=c == "label")
        sc = ttk.Scrollbar(b, orient="vertical", command=t.yview); t.configure(yscrollcommand=sc.set)
        t.grid(row=1, column=0, sticky="nsew"); sc.grid(row=1, column=1, sticky="ns")
        t.tag_configure("even", background=P["card"]); t.tag_configure("odd", background=blend(P["card"], P["field"], 0.55))
        t.bind("<Double-1>", self.chart_edit_cell); t.bind("<Button-1>", lambda e: self.end_edit(True)); t.bind("<Delete>", lambda e: self.chart_delete())
        self.chart_msg = self.lbl(b, "Double-click a cell to edit. Renaming a size also renames it in your roster.", muted=True, size=8, bold=False)
        self.chart_msg.grid(row=2, column=0, columnspan=2, sticky="w", pady=(8, 0))
        if self.dnd_ok: self._dnd(t)

        R = tk.Frame(pg, bg=P["bg"]); R.grid(row=0, column=1, sticky="nsew", padx=(8, 0)); R.columnconfigure(0, weight=1)
        o, b = self.card(R, "Quick presets"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        fl = tk.Frame(b, bg=P["card"]); fl.pack(fill="x")
        for i, g in enumerate(GARMENT_SCALE):
            self.chips[g] = self.btn(fl, g, lambda g=g: self.apply_preset(g, True), h=30)
            self.chips[g].grid(row=i // 3, column=i % 3, padx=3, pady=3, sticky="ew"); fl.columnconfigure(i % 3, weight=1)
        self.lbl(b, "A preset replaces the chart with the default sizes scaled for that garment.", muted=True, size=8, bold=False,
                 wraplength=320, justify="left").pack(anchor="w", pady=(8, 0))
        o, b = self.card(R, "Chart files"); o.grid(row=1, column=0, sticky="ew")
        self.lbl(b, "Import or export CSV (Size, Width, Height) or JSON.\nYou can also drop a .json chart onto the window.", muted=True, size=9,
                 bold=False, justify="left").pack(anchor="w")
        self.btn(b, "Reset to preset", lambda: self.apply_preset(self.v["garment"].get(), True)).pack(anchor="w", pady=(10, 0))
        self.lbl(b, "Sample sizing presets only. Follow your official size chart.", size=8, fg=P["warn"]).pack(anchor="w", pady=(10, 0))
        return pg

    # ---------- Roster page ----------
    def _pg_roster(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.columnconfigure(0, weight=1); pg.rowconfigure(1, weight=1)
        o, b = self.card(pg, "Add player"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        row = tk.Frame(b, bg=P["card"]); row.pack(fill="x")
        self.lbl(row, "Name").pack(side="left")
        self.e_name = e1 = self.entry(row, self.v["name"], 16); e1.pack(side="left", padx=(6, 12), ipady=4)
        self.lbl(row, "No").pack(side="left")
        e2 = self.entry(row, self.v["no"], 5); e2.pack(side="left", padx=(6, 12), ipady=4)
        self.size_combo(row, self.v["size"], 9).pack(side="left", padx=(0, 12))
        self.btn(row, "+  Add", self.add_player, "primary").pack(side="left")
        for e in (e1, e2): e.bind("<Return>", lambda ev: self.add_player())
        self.btn(row, "Export CSV", self.export_csv).pack(side="right", padx=(6, 0))
        self.btn(row, "Import CSV", self.import_csv).pack(side="right", padx=(6, 0))
        self.btn(row, "Paste", self.paste).pack(side="right", padx=(6, 0))

        o, b = self.card(pg, fit=False); o.grid(row=1, column=0, sticky="nsew"); b.rowconfigure(2, weight=1); b.columnconfigure(0, weight=1)
        bar = tk.Frame(b, bg=P["card"]); bar.grid(row=0, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        self.lbl(bar, "Search").pack(side="left")
        self.entry(bar, self.v["search"], 20).pack(side="left", padx=8, ipady=3)
        self.r_tabs = PillTabs(bar, [("all", "All"), ("ready", "Ready"), ("issue", "Issues"), ("done", "Done"), ("failed", "Failed")], self.set_roster_filter)
        self.r_tabs.pack(side="left", padx=(14, 0)); self.r_tabs.select(self.roster_filter)
        self.b_redo = self.btn(bar, "↷ Redo", self.redo, h=30, w=74); self.b_redo.pack(side="right")
        self.b_undo = self.btn(bar, "↶ Undo", self.undo, h=30, w=74); self.b_undo.pack(side="right", padx=6)
        act = tk.Frame(b, bg=P["card"]); act.grid(row=1, column=0, columnspan=2, sticky="ew", pady=(0, 8))
        self.btn(act, "⚙  Roster tools…", self.bulk_dialog, "info", h=30).pack(side="left")
        self.btn(act, "Delete Selected", self.del_selected, h=30).pack(side="left", padx=6)
        self.btn(act, "Clear All", self.clear_all, "danger", h=30).pack(side="left")

        cols = ("idx", "name", "no", "size", "status")
        self.tree = t = ttk.Treeview(b, columns=cols, show="headings", style="Q.Treeview", selectmode="extended")
        for c, (w, anc) in zip(cols, ((50, "center"), (280, "w"), (90, "center"), (120, "center"), (200, "w"))):
            t.column(c, width=w, anchor=anc, stretch=c in ("name", "status"))
        self._headings()
        sc = ttk.Scrollbar(b, orient="vertical", command=t.yview); t.configure(yscrollcommand=sc.set)
        t.grid(row=2, column=0, sticky="nsew"); sc.grid(row=2, column=1, sticky="ns")
        t.tag_configure("even", background=P["card"]); t.tag_configure("odd", background=blend(P["card"], P["field"], 0.55))
        t.tag_configure("hit", background=P["acc_dim"])
        for tag, col in (("warn", P["warn"]), ("err", P["err"]), ("ok", P["ok"]), ("busy", P["info"])): t.tag_configure(tag, foreground=col)
        self.lbl(b, "Double-click a cell to edit  ·  header = sort  ·  Ctrl+Z / Ctrl+Y undo / redo  ·  right-click for more"
                 + ("  ·  drop a CSV here" if self.dnd_ok else ""), muted=True, size=8, bold=False).grid(row=3, column=0, columnspan=2, sticky="w", pady=(8, 0))
        t.bind("<Double-1>", self.edit_cell); t.bind("<Button-1>", lambda e: self.end_edit(True))
        t.bind("<MouseWheel>", lambda e: self.end_edit(False)); t.bind("<Delete>", lambda e: self.del_selected())
        t.bind("<Control-a>", lambda e: (t.selection_set(t.get_children()), "break")[1]); t.bind("<Button-3>", self.ctx_menu)
        if self.dnd_ok: self._dnd(t)
        return pg

    # ---------- Run page ----------
    def _pg_run(self, parent):
        pg = tk.Frame(parent, bg=P["bg"]); pg.columnconfigure(0, weight=1); pg.rowconfigure(2, weight=1)
        o, b = self.card(pg, "Batch control"); o.grid(row=0, column=0, sticky="ew", pady=(0, 12))
        top = tk.Frame(b, bg=P["card"]); top.pack(fill="x")
        self.status = self.lbl(top, "Ready.", fg=P["acc_text"], size=10); self.status.pack(side="left")
        opts = tk.Frame(top, bg=P["card"]); opts.pack(side="right")
        for r, row in enumerate(((("SORT INTO SIZE FOLDER", self.v_sort), ("ZERO PAD NUMBER  [7 → 07]", self.v_pad)),
                                 (("Shut down PC after batch", self.shutdown), ("Notify", self.v_notify), ("Sound", self.v_sound), ("Save report", self.v_report)))):
            line = tk.Frame(opts, bg=P["card"]); line.pack(anchor="e")
            for text, var in row: self.check(line, text, var).pack(side="left", padx=(10, 0))
        self.prog = ttk.Progressbar(b, style="Q.Horizontal.TProgressbar"); self.prog.pack(fill="x", pady=10)
        ctl = tk.Frame(b, bg=P["card"]); ctl.pack(fill="x")
        self.b_start = self.btn(ctl, "▶   START BATCH", self.start, "primary", h=42, size=11); self.b_start.pack(side="left", fill="x", expand=True)
        self.b_retry = self.btn(ctl, "↻ Retry Failed", lambda: self.start(True), "info", h=42); self.b_retry.pack(side="left", padx=(8, 0))
        self.b_pause = self.btn(ctl, "Pause", self.pause, h=42); self.b_pause.pack(side="left", padx=(8, 0))
        self.b_resume = self.btn(ctl, "Resume", self.resume, h=42); self.b_resume.pack(side="left", padx=(8, 0))
        self.b_cancel = self.btn(ctl, "Cancel Job", self.cancel, "danger", h=42); self.b_cancel.pack(side="left", padx=(8, 0))

        mt = tk.Frame(pg, bg=P["bg"]); mt.grid(row=1, column=0, sticky="ew", pady=(0, 12)); self.met = {}
        for i, k in enumerate(self.met_vals):
            mt.columnconfigure(i, weight=1, uniform="m")
            t = StatTile(mt, self.MET_LABELS[k], dark=(i == 0)); t.grid(row=0, column=i, sticky="ew", padx=(0 if i == 0 else 8, 0)); self.met[k] = t

        bot = tk.Frame(pg, bg=P["bg"]); bot.grid(row=2, column=0, sticky="nsew"); bot.rowconfigure(0, weight=1)
        bot.columnconfigure(0, weight=1)
        o, b = self.card(bot, "Live activity log", fit=False); o.grid(row=0, column=0, sticky="nsew", padx=(0, 6))
        b.rowconfigure(0, weight=1); b.columnconfigure(0, weight=1)
        self.log = tk.Text(b, bg=P["field"], fg=P["fg"], relief="flat", state="disabled", font=("Consolas", 9), height=6,
                           highlightthickness=0, padx=8, pady=6)
        self.log.grid(row=0, column=0, sticky="nsew"); self.log.tag_config("ok", foreground=P["ok"]); self.log.tag_config("err", foreground=P["err"])
        sc = ttk.Scrollbar(b, orient="vertical", command=self.log.yview); self.log.configure(yscrollcommand=sc.set); sc.grid(row=0, column=1, sticky="ns")
        o, b = self.card(bot, "Live export preview", fit=False); o.grid(row=0, column=1, sticky="nsew", padx=(6, 0))
        self.prev = tk.Label(b, text="No export yet", bg=P["field"], fg=P["muted"], width=30, height=10, font=(FONT, 9)); self.prev.pack(fill="x")
        self.b_rep = self.btn(b, "Open Last Report", self.open_report, "success")
        for t, c, k in (("Open Output Folder", self.open_out, "secondary"), ("View Last Export", self.view_last, "info"), ("Clear Log", self.clear_log, "secondary")):
            self.btn(b, t, c, k).pack(fill="x", pady=(8, 0))
        self.b_rep.pack(fill="x", pady=(8, 0))
        return pg

    def _apply_state(self):
        self.paint_ps(); self.paint_psd(); self.status.config(text=self.status_text)
        self.prog.config(maximum=self.prog_max, value=self.prog_val)
        self._paint_met()
        for ln in self.log_lines: self._log_write(ln)
        self.refresh_chart_tree(); self.refresh_size_widgets(); self.set_run_buttons(); self.show_preview()
        self.refresh_tree(); self.sync_chips(); self._upd_undo(); self.refresh_dash()

    def _save(self):
        try:
            self.cfg.update(theme=self.theme, mode=self.mode, page=self.page, notify=bool(self.v_notify.get()), sound=bool(self.v_sound.get()),
                            report=bool(self.v_report.get()), sort=bool(self.v_sort.get()), pad=bool(self.v_pad.get()), ps_choice=self.v["psver"].get(), user=self.user_name, chart=[[c["label"], c["w"], c["h"]] for c in self.chart])
            store_json(CONFIG, self.cfg)
        except tk.TclError:
            pass

    def apply_theme(self, name):
        self.theme = name; self.after(10, self._restyle)

    def toggle_mode(self):
        self.mode = "light" if self.mode == "dark" else "dark"; self.after(10, self._restyle)

    def _restyle(self):
        self.end_edit(False); set_palette(self.mode, self.theme); self.configure(bg=P["bg"])
        for w in self.winfo_children(): w.destroy()
        self._style(); self._build(); self._apply_state(); self._save()
        self.say(f"Look changed: {self.mode} mode, {self.theme}")

    # ---------- generic helpers ----------
    def say(self, msg):
        self.after(0, self._say, f"[{time.strftime('%H:%M:%S')}] {msg}")

    def _say(self, line):
        self.log_lines = (self.log_lines + [line])[-500:]; self._log_write(line)

    def _log_write(self, line):
        tag = "ok" if "] ✔" in line else ("err" if "] ✘" in line or "Fatal" in line else "")
        try:
            self.log.config(state="normal"); self.log.insert("end", line + "\n", tag); self.log.see("end"); self.log.config(state="disabled")
        except tk.TclError: pass

    def clear_log(self):
        self.log_lines = []
        self.log.config(state="normal"); self.log.delete("1.0", "end"); self.log.config(state="disabled")

    def ps_major(self):
        try: return int(str(self.ps_ver).split(".")[0])
        except (ValueError, TypeError): return None

    def ps_label(self):
        return f"{ps_name(self.ps_ver)} · v{self.ps_ver}" if self.ps_major() else "Photoshop"

    def ps_choice(self):
        return self.ps_map.get(self.v["psver"].get())

    def refresh_ps_list(self):
        inst = ps_installed(); self.ps_map = {l: p for p, l in inst}
        vals = [AUTO_PS] + list(self.ps_map)
        if alive(getattr(self, "ps_combo", None)): self.ps_combo.config(values=vals)
        if self.v["psver"].get() not in vals: self.v["psver"].set(AUTO_PS)

    def ps_choice_changed(self):
        self.ps_ok, self.ps_ver = None, None; self.paint_ps(); self._save(); self.say(f"Photoshop version: {self.v['psver'].get()}")

    def paint_ps(self):
        col, txt = {None: (P["muted"], "● Photoshop: checking…"), True: (P["ok"], f"● {self.ps_label()} connected"),
                    False: (P["warn"], "● Photoshop not detected (launches on start)")}[self.ps_ok]
        self.ps_badge.config(text=txt, fg=col, bg=blend(col, P["bg"], 0.82)); self.paint_avatar(); self.queue_dash()

    def check_ps(self):
        if not self.running:
            ok, ver = False, None
            if wc:
                try:
                    pythoncom.CoInitialize(); app = ps_active(self.ps_choice()); ok = True
                    ver = self.ps_ver if (self.ps_ok and self.ps_ver) else None
                    if not ver:
                        try: ver = str(app.Version)
                        except Exception: ver = None
                except Exception: pass
            if (ok, ver) != (self.ps_ok, self.ps_ver):
                self.ps_ok, self.ps_ver = ok, ver; self.paint_ps()
        self.after(5000, self.check_ps)

    # ---------- environment / requirements ----------
    def env_rows(self):
        """(name, status text, colour, note) for everything the app needs."""
        R = []
        m = self.ps_major()
        if self.ps_ok and m:
            nm = f"{ps_name(self.ps_ver)} · v{self.ps_ver}"
            if m < MIN_PS_MAJOR: R.append(("Adobe Photoshop", "⚠ " + nm, P["warn"], "Older than CS6 (v13): not supported, may fail."))
            elif m > 27: R.append(("Adobe Photoshop", "✔ " + nm, P["ok"], "Newer than 2026: uses the same stable automation calls. Test a small batch first."))
            else: R.append(("Adobe Photoshop", "✔ " + nm, P["ok"], "Supported and connected."))
        elif self.ps_ok: R.append(("Adobe Photoshop", "✔ Connected", P["ok"], "Version could not be read."))
        else: R.append(("Adobe Photoshop", "– Not running", P["warn"], "Launches automatically when a batch or PSD scan starts. Supports CS6 through 2026 and newer."))
        inst = [l for _p, l in ps_installed()]
        R.append(("Installed versions", f"{len(inst)} found" if inst else "– None found", P["ok"] if inst else P["muted"],
                  ", ".join(inst[:4]) + (f" +{len(inst) - 4}" if len(inst) > 4 else "") if inst else "None registered for automation. Launch Photoshop once as administrator."))
        frozen = getattr(sys, "frozen", False)
        if frozen: R.append(("Python", "✔ Bundled", P["ok"], "Built into this .exe. Nothing to install."))
        else:
            okp = sys.version_info >= (3, 9)
            R.append(("Python", ("✔ " if okp else "✘ ") + platform.python_version(), P["ok"] if okp else P["err"], "3.9 or newer, 64-bit."))
        R.append(("pywin32", "✔ Installed" if wc else "✘ Missing", P["ok"] if wc else P["err"], "Required: controls Photoshop.  pip install pywin32"))
        R.append(("Pillow", "✔ Installed" if Image else "– Optional", P["ok"] if Image else P["muted"], "Live export preview.  pip install pillow"))
        R.append(("tkinterdnd2", "✔ Active" if self.dnd_ok else "– Optional", P["ok"] if self.dnd_ok else P["muted"], "Drag & drop of PSD, folders, CSV.  pip install tkinterdnd2"))
        nt = os.name == "nt"
        R.append(("Windows (64-bit)", ("✔ " if nt else "✘ ") + (platform.release() if nt else "Not Windows"), P["ok"] if nt else P["err"],
                  "Photoshop COM automation is Windows-only."))
        if not frozen:
            has_pi = importlib.util.find_spec("PyInstaller") is not None
            R.append(("PyInstaller", "✔ Installed" if has_pi else "– Not installed", P["ok"] if has_pi else P["muted"], "Build only: makes the .exe (build_installer.bat)."))
            iscc = [x for x in (os.path.join(os.environ.get(k, ""), "Inno Setup 6", "ISCC.exe") for k in ("ProgramFiles(x86)", "ProgramFiles")) if os.path.exists(x)]
            R.append(("Inno Setup 6", "✔ Installed" if iscc else "– Not installed", P["ok"] if iscc else P["muted"], "Build only: makes the Setup installer."))
        return R

    def show_env(self):
        rows = self.env_rows()
        d = self.dialog("Environment & requirements", 640, 120 + 46 * len(rows))
        tk.Label(d, text="Works with Adobe Photoshop CS6 → 2026 and newer · 64-bit Windows", bg=P["card"], fg=P["acc_text"],
                 font=(FONT, 11, "bold")).pack(anchor="w", padx=20, pady=(16, 8))
        g = tk.Frame(d, bg=P["card"]); g.pack(fill="x", padx=20); g.columnconfigure(2, weight=1)
        for i, (name, text, col, note) in enumerate(rows):
            self.lbl(g, name).grid(row=i, column=0, sticky="w", pady=5, padx=(0, 12))
            self.badge(g, text, col).grid(row=i, column=1, sticky="w", pady=5)
            self.lbl(g, note, muted=True, size=8, bold=False, wraplength=300, justify="left").grid(row=i, column=2, sticky="w", padx=12)
        self.btn(d, "Close", d.destroy, h=30).pack(side="bottom", anchor="e", padx=20, pady=14)

    def _edit_key(self, fn):
        try: w = self.focus_get()
        except Exception: w = None
        if isinstance(w, (tk.Entry, tk.Text, ttk.Combobox)): return
        fn(); return "break"

    def focus_new_player(self):
        self.show_page("roster"); self.e_name.focus_set()

    def sync_chips(self):
        for g, b in self.chips.items():
            if alive(b): b.set_kind("primary" if g == self.v["garment"].get() else "secondary")

    # ---------- recent files / pickers ----------
    def add_recent(self, kind, path):
        key = "recent_psd" if kind == "tpl" else "recent_out"
        self.cfg[key] = ([path] + [p for p in self.cfg.get(key, []) if p != path])[:8]; self._save()

    def use_path(self, kind, p):
        self.v[kind].set(p); self.add_recent(kind, p)
        if kind == "tpl": self.scan_psd()

    def recent_menu(self, kind, widget):
        key = "recent_psd" if kind == "tpl" else "recent_out"
        items = [p for p in self.cfg.get(key, []) if os.path.exists(p)]
        m = self.menu()
        if not items: m.add_command(label="(nothing yet)", state="disabled")
        for p in items:
            label = f"{os.path.basename(p)}    {os.path.dirname(p)[-45:]}" if kind == "tpl" else (p if len(p) < 70 else "…" + p[-68:])
            m.add_command(label=label, command=lambda p=p: self.use_path(kind, p))
        if items:
            m.add_separator(); m.add_command(label="Clear recent", command=lambda: (self.cfg.__setitem__(key, []), self._save()))
        m.tk_popup(widget.winfo_rootx(), widget.winfo_rooty() + widget.winfo_height())

    def pick_psd(self):
        p = filedialog.askopenfilename(filetypes=[("Photoshop", "*.psd *.psb")])
        if p: self.use_path("tpl", p)

    def pick_out(self):
        p = filedialog.askdirectory()
        if p: self.use_path("out", p)

    # ---------- profiles ----------
    def refresh_profiles(self):
        if alive(getattr(self, "prof_combo", None)): self.prof_combo.config(values=sorted(self.profiles))

    def save_profile(self):
        name = simpledialog.askstring("Save profile", "Profile name (client / team):", initialvalue=self.v["profile"].get(), parent=self)
        if not name or not name.strip(): return
        name = name.strip()
        if name in self.profiles and not messagebox.askyesno("Save profile", f"Overwrite “{name}”?"): return
        self.profiles[name] = dict(settings={k: self.v[k].get() for k in PROFILE_KEYS}, tpl=self.v["tpl"].get(), out=self.v["out"].get(),
                                   chart=[[c["label"], c["w"], c["h"]] for c in self.chart])
        store_json(PROFILE_FILE, self.profiles); self.v["profile"].set(name); self.refresh_profiles(); self.say(f"Profile saved: {name}")

    def load_profile(self, name=None):
        name = name or self.v["profile"].get(); p = self.profiles.get(name)
        if not p: return messagebox.showinfo("Profiles", "Choose a saved profile first.")
        for k, val in p.get("settings", {}).items():
            if k in PROFILE_KEYS: self.v[k].set(val)
        ch = valid_chart(p.get("chart") or [])
        if ch: self.chart = ch
        old = self.v["tpl"].get()
        for k in ("tpl", "out"):
            if p.get(k) is not None: self.v[k].set(p[k])
        self.v["profile"].set(name); self.chart_changed(); self.sync_chips()
        if self.v["tpl"].get() != old or self.psd.get("path") != self.v["tpl"].get(): self.scan_psd()
        self.say(f"Profile loaded: {name}")

    def delete_profile(self):
        name = self.v["profile"].get()
        if name in self.profiles and messagebox.askyesno("Delete profile", f"Delete “{name}”?"):
            del self.profiles[name]; store_json(PROFILE_FILE, self.profiles); self.v["profile"].set(""); self.refresh_profiles()
            self.say(f"Profile deleted: {name}")

    # ---------- size chart ----------
    def apply_preset(self, g, ask=False):
        if ask and self.labels() != SIZES and not messagebox.askyesno("Preset", f"Replace your custom size chart with the {g} preset?"): return
        self.v["garment"].set(g); self.chart = default_chart(GARMENT_SCALE[g]); self.chart_changed(); self.sync_chips()

    def chart_changed(self):
        self.refresh_chart_tree(); self.refresh_size_widgets(); self.refresh_tree(); self._save()

    def refresh_chart_tree(self):
        t = getattr(self, "ctree", None)
        if not alive(t): return
        sel = set(t.selection()); t.delete(*t.get_children())
        for i, c in enumerate(self.chart): t.insert("", "end", iid=str(i), values=(c["label"], c["w"], c["h"]), tags=("odd" if i % 2 else "even",))
        t.selection_set([s for s in sel if t.exists(s)])

    def refresh_size_widgets(self):
        labs = self.labels()
        for cb in self.size_combos:
            if alive(cb): cb.config(values=labs)
        if labs and self.v["size"].get().lower() not in [l.lower() for l in labs]: self.v["size"].set(labs[0])

    def chart_say(self, msg, err=True):
        if alive(getattr(self, "chart_msg", None)): self.chart_msg.config(text=msg, fg=P["warn"] if err else P["muted"])
        self.bell() if err else None

    def chart_add(self):
        n = len(self.chart) + 1
        while f"Size {n}" in self.labels(): n += 1
        self.chart.append(dict(label=f"Size {n}", w="40.0", h="28.0")); self.chart_changed()
        self.ctree.selection_set(str(len(self.chart) - 1)); self.ctree.see(str(len(self.chart) - 1))

    def chart_delete(self):
        idx = sorted(int(i) for i in self.ctree.selection())
        if not idx: return
        if len(idx) >= len(self.chart): return self.chart_say("The chart needs at least one size.")
        self.chart = [c for i, c in enumerate(self.chart) if i not in idx]; self.chart_changed()

    def chart_move(self, d):
        sel = [int(i) for i in self.ctree.selection()]
        if len(sel) != 1: return
        i, j = sel[0], sel[0] + d
        if 0 <= j < len(self.chart):
            self.chart[i], self.chart[j] = self.chart[j], self.chart[i]; self.chart_changed(); self.ctree.selection_set(str(j))

    def chart_edit_cell(self, e):
        t = self.ctree
        if t.identify_region(e.x, e.y) != "cell": return
        col, iid = t.identify_column(e.x), t.identify_row(e.y)
        key = {"#1": "label", "#2": "w", "#3": "h"}.get(col)
        if key and iid:
            i = int(iid); self.inline_edit(t, iid, col, self.chart[i][key], lambda v, i=i, key=key: self.set_chart_cell(i, key, v))

    def set_chart_cell(self, i, key, val):
        c = self.chart[i]
        if key == "label":
            if not val: return self.chart_say("Size name can't be empty.")
            if any(j != i and x["label"].lower() == val.lower() for j, x in enumerate(self.chart)): return self.chart_say(f"“{val}” already exists.")
            old = c["label"]
            if old != val:
                hit = [r for r in self.rows if r["size"].strip().lower() == old.lower()]
                if hit:
                    self.push_undo()
                    for r in hit: r["size"], r["run"] = val, ""
                c["label"] = val
        else:
            try: v = float(val); assert v > 0
            except Exception: return self.chart_say("Width and height must be positive numbers.")
            c[key] = num(v)
        self.chart_say("Double-click a cell to edit. Renaming a size also renames it in your roster.", False); self.chart_changed()

    def _parse_chart(self, path):
        try:
            if path.lower().endswith(".json"):
                with open(path, encoding="utf-8-sig") as f: data = json.load(f)
                if isinstance(data, dict): data = [[k, *v] for k, v in data.items()]
                rows = []
                for it in data:
                    if isinstance(it, dict):
                        g = lambda *ks: next((it[k] for k in ks if k in it), None)
                        rows.append([g("size", "label", "name", "Size"), g("width", "w", "Width"), g("height", "length", "h", "Height")])
                    else: rows.append(list(it)[:3])
            else:
                with open(path, newline="", encoding="utf-8-sig") as f: rows = [r[:3] for r in csv.reader(f) if len(r) >= 3]
                if rows and rows[0][0].strip().lower() in ("size", "label", "name"): rows = rows[1:]
            ch = valid_chart(rows)
            return (ch, None) if ch else (None, "Each row needs a unique size name plus a positive width and height.")
        except Exception as e:
            return None, f"Could not read the file: {e}"

    def import_chart(self, path=None):
        p = path or filedialog.askopenfilename(filetypes=[("Size chart", "*.csv *.json")])
        if not p: return
        ch, err = self._parse_chart(p)
        if err: return messagebox.showerror("Import size chart", err)
        self.chart = ch; self.chart_changed(); self.say(f"Size chart imported: {len(ch)} sizes from {os.path.basename(p)}")

    def export_chart(self):
        p = filedialog.asksaveasfilename(defaultextension=".csv", initialfile="size_chart.csv", filetypes=[("CSV", "*.csv"), ("JSON", "*.json")])
        if not p: return
        if p.lower().endswith(".json"):
            store_json(p, {}) if False else None
            with open(p, "w", encoding="utf-8") as f:
                json.dump([dict(size=c["label"], width=float(c["w"]), height=float(c["h"])) for c in self.chart], f, indent=2)
        else:
            with open(p, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f); w.writerow(["Size", "Width", "Height"]); w.writerows((c["label"], c["w"], c["h"]) for c in self.chart)
        self.say(f"Size chart exported: {os.path.basename(p)}")

    # ---------- drag & drop ----------
    def _dnd(self, widget):
        try:
            widget.drop_target_register(DND_FILES)
            widget.dnd_bind("<<Drop>>", lambda e: self.drop_files(self.tk.splitlist(e.data)))
        except Exception: pass

    def drop_files(self, paths):
        for p in paths:
            low = p.lower()
            if os.path.isdir(p): self.use_path("out", p); self.say(f"Output folder set: {p}")
            elif low.endswith((".psd", ".psb")): self.use_path("tpl", p); self.say(f"PSD template set: {os.path.basename(p)}")
            elif low.endswith(".json"): self.import_chart(p); self.show_page("sizes")
            elif low.endswith((".csv", ".txt")): self.import_file(p); self.show_page("roster")

    # ---------- inline editing (roster + chart) ----------
    def inline_edit(self, tree, iid, col, cur, commit, values=None):
        self.end_edit(True)
        bb = tree.bbox(iid, col)
        if not bb: return
        x, y, w, h = bb
        if values:
            ed = ttk.Combobox(tree, values=values, state="readonly", font=(FONT, 10)); ed.set(cur)
            ed.bind("<<ComboboxSelected>>", lambda ev: self.end_edit(True))
        else:
            ed = tk.Entry(tree, bg=P["field"], fg=P["fg"], insertbackground=P["fg"], relief="flat", font=(FONT, 10), highlightthickness=2,
                          highlightbackground=P["acc"], highlightcolor=P["acc"])
            ed.insert(0, cur); ed.select_range(0, "end")
            ed.bind("<FocusOut>", lambda ev: self.after_idle(self.end_edit, True))
        ed.bind("<Return>", lambda ev: self.end_edit(True)); ed.bind("<Escape>", lambda ev: self.end_edit(False))
        ed.place(x=x, y=y, width=w, height=h); ed.focus_set(); self._ed = (ed, commit)

    def end_edit(self, commit):
        if not self._ed: return
        ed, cb = self._ed; self._ed = None
        try: val = ed.get().strip()
        except tk.TclError: val = None
        try: ed.destroy()
        except tk.TclError: pass
        if commit and val is not None: cb(val)

    # ---------- roster: undo / redo ----------
    def snap(self):
        return [dict(r) for r in self.rows]

    def push_undo(self):
        self.undo_stack.append(self.snap()); del self.undo_stack[:-100]; self.redo_stack.clear(); self._upd_undo()

    def undo(self):
        if self.running or not self.undo_stack: return
        self.redo_stack.append(self.snap()); self.rows = self.undo_stack.pop(); self.refresh_tree(); self._upd_undo(); self.say("Undo")

    def redo(self):
        if self.running or not self.redo_stack: return
        self.undo_stack.append(self.snap()); self.rows = self.redo_stack.pop(); self.refresh_tree(); self._upd_undo(); self.say("Redo")

    def _upd_undo(self):
        for b, st in ((getattr(self, "b_undo", None), self.undo_stack), (getattr(self, "b_redo", None), self.redo_stack)):
            if alive(b): b.set_enabled(bool(st) and not self.running)

    # ---------- roster ----------
    def parse_line(self, ln):
        ln = ln.strip()
        if not ln: return None
        p = [x.strip() for x in (ln.split("\t") if "\t" in ln else next(csv.reader([ln])))]
        if not p or p[0].lower() in ("name", "player name"): return None
        if len(p) >= 3: return p[0], p[1], p[2]
        if len(p) == 2: return p[0], p[1], self.v["size"].get()
        return None

    def add_rows(self, items, undo=True):
        if not items: return
        if undo: self.push_undo()
        for n, no, sz in items:
            self.rows.append(dict(id=self._next_id, name=n, no=no, size=sz, run="", file="", err="")); self._next_id += 1
        self.refresh_tree()
        try: self.tree.yview_moveto(1)
        except (AttributeError, tk.TclError): pass

    def add_player(self):
        n, no = self.v["name"].get().strip(), self.v["no"].get().strip()
        if not n: return
        self.add_rows([(n, no, self.v["size"].get())]); self.v["name"].set(""); self.v["no"].set("")

    def paste(self):
        try: text = self.clipboard_get()
        except tk.TclError: return
        items = [i for i in map(self.parse_line, text.splitlines()) if i]
        self.add_rows(items); self.say(f"Pasted {len(items)} player(s)")

    def import_file(self, p):
        with open(p, encoding="utf-8-sig", errors="replace") as f:
            items = [i for i in map(self.parse_line, f.read().splitlines()) if i]
        self.add_rows(items); self.say(f"Imported {len(items)} player(s) from {os.path.basename(p)}")

    def import_csv(self):
        p = filedialog.askopenfilename(filetypes=[("CSV/Text", "*.csv *.txt")])
        if p: self.import_file(p)

    def export_csv(self):
        p = filedialog.asksaveasfilename(defaultextension=".csv")
        if p:
            with open(p, "w", newline="", encoding="utf-8") as f:
                w = csv.writer(f); w.writerow(["Name", "No", "Size"]); w.writerows((r["name"], r["no"], r["size"]) for r in self.rows)

    def sel_ids(self):
        return {int(i) for i in self.tree.selection()}

    def del_selected(self):
        ids = self.sel_ids()
        if ids: self.push_undo(); self.rows = [r for r in self.rows if r["id"] not in ids]; self.refresh_tree()

    def dup_selected(self):
        ids = self.sel_ids()
        self.add_rows([(r["name"], r["no"], r["size"]) for r in self.rows if r["id"] in ids])

    def set_size_selected(self, size):
        ids = self.sel_ids()
        if ids:
            self.push_undo()
            for r in self.rows:
                if r["id"] in ids: r["size"], r["run"] = size, ""
            self.refresh_tree()

    def clear_all(self):
        if self.rows and messagebox.askyesno("Clear roster", f"Remove all {len(self.rows)} players?"):
            self.push_undo(); self.rows = []; self.refresh_tree()

    def ctx_menu(self, e):
        iid = self.tree.identify_row(e.y)
        if not iid: return
        if iid not in self.tree.selection(): self.tree.selection_set(iid)
        m = self.menu(); m.add_command(label="Duplicate", command=self.dup_selected); m.add_command(label="Delete", command=self.del_selected)
        m.add_separator(); sub = self.menu()
        for lab in self.labels(): sub.add_command(label=lab, command=lambda lab=lab: self.set_size_selected(lab))
        m.add_cascade(label="Set size ▸", menu=sub); m.add_command(label="Roster tools…", command=self.bulk_dialog)
        m.tk_popup(e.x_root, e.y_root)

    def bulk_dialog(self):
        if not self.rows: return
        sel = self.sel_ids(); scope = sel or {r["id"] for r in self.rows}
        d = self.dialog("Roster tools", 520, 400)
        tk.Label(d, text=f"Applies to {len(sel)} selected row(s)" if sel else f"Applies to all {len(self.rows)} rows (nothing selected)",
                 bg=P["card"], fg=P["acc_text"], font=(FONT, 10, "bold")).pack(anchor="w", padx=20, pady=(16, 6))
        msg = tk.Label(d, text="", bg=P["card"], fg=P["muted"], font=(FONT, 9)); 

        def section(title):
            f = tk.Frame(d, bg=P["card"], highlightthickness=1, highlightbackground=P["border"]); f.pack(fill="x", padx=20, pady=6)
            tk.Label(f, text=title.upper(), bg=P["card"], fg=P["muted"], font=(FONT, 8, "bold")).pack(anchor="w", padx=12, pady=(8, 0))
            row = tk.Frame(f, bg=P["card"]); row.pack(fill="x", padx=12, pady=(4, 10)); return row

        def apply(fn, text):
            self.push_undo(); n = 0
            for r in self.rows:
                if r["id"] in scope and fn(r) is not False: n += 1; r["run"] = ""
            self.refresh_tree(); msg.config(text=f"{text}: {n} row(s) changed", fg=P["ok"])

        r1 = section("Set size"); sv = tk.StringVar(value=self.labels()[0]); self.combo(r1, sv, self.labels(), 14).pack(side="left")
        self.btn(r1, "Apply", lambda: apply(lambda r: r.__setitem__("size", sv.get()), "Size set"), "primary", h=28).pack(side="left", padx=10)

        r2 = section("Auto-number"); st, sp, bl = tk.StringVar(value="1"), tk.StringVar(value="1"), tk.BooleanVar()
        self.lbl(r2, "from").pack(side="left"); self.entry(r2, st, 5).pack(side="left", padx=6, ipady=3)
        self.lbl(r2, "step").pack(side="left"); self.entry(r2, sp, 4).pack(side="left", padx=6, ipady=3)
        tk.Checkbutton(r2, text="only blanks", variable=bl, bg=P["card"], fg=P["fg"], selectcolor=P["field"], activebackground=P["card"],
                       activeforeground=P["fg"], highlightthickness=0, font=(FONT, 9)).pack(side="left", padx=6)

        def autonum():
            try: n, step = int(st.get()), int(sp.get())
            except ValueError: return msg.config(text="Start and step must be whole numbers.", fg=P["err"])
            box = [n]

            def f(r):
                if bl.get() and r["no"].strip(): return False
                r["no"] = str(box[0]); box[0] += step
            apply(f, "Numbered")
        self.btn(r2, "Apply", autonum, "primary", h=28).pack(side="left", padx=6)

        r3 = section("Find & replace in names"); fv, rv = tk.StringVar(), tk.StringVar()
        self.entry(r3, fv, 10).pack(side="left", ipady=3); self.lbl(r3, "→").pack(side="left", padx=6); self.entry(r3, rv, 10).pack(side="left", ipady=3)

        def repl():
            if not fv.get(): return msg.config(text="Enter the text to find.", fg=P["err"])
            pat = re.compile(re.escape(fv.get()), re.I)

            def f(r):
                new = pat.sub(lambda m: rv.get(), r["name"])
                if new == r["name"]: return False
                r["name"] = new
            apply(f, "Replaced")
        self.btn(r3, "Apply", repl, "primary", h=28).pack(side="left", padx=10)
        msg.pack(anchor="w", padx=20, pady=(8, 0)); self.btn(d, "Close", d.destroy, h=30).pack(anchor="e", padx=20, pady=(8, 0))
        try: d.wait_visibility(); d.grab_set()
        except tk.TclError: pass

    def issues(self):
        known = {s.lower() for s in self.labels()}
        nos = Counter(r["no"].strip().lower() for r in self.rows if r["no"].strip())
        full = Counter((r["name"].strip().lower(), r["no"].strip().lower(), r["size"].strip().lower()) for r in self.rows)
        out = {}
        for r in self.rows:
            n, no, sz = r["name"].strip().lower(), r["no"].strip().lower(), r["size"].strip().lower()
            if sz not in known: out[r["id"]] = ("✘ Unknown size", "err")
            elif full[(n, no, sz)] > 1: out[r["id"]] = ("⚠ Exact duplicate", "warn")
            elif no and nos[no] > 1: out[r["id"]] = ("⚠ Duplicate number", "warn")
            elif not n: out[r["id"]] = ("⚠ Missing name", "warn")
        return out

    def row_status(self, r, iss):
        run = r["run"]
        if run: return run, "ok" if run.startswith("✔") else "err" if run.startswith("✘") else "busy" if run.startswith("Proc") else ""
        return iss.get(r["id"], ("Ready", ""))

    def _headings(self):
        for c, t in zip(("idx", "name", "no", "size", "status"), ("#", "Name", "No", "Size", "Status")):
            arrow = (" ▼" if self.sort_rev else " ▲") if c == self.sort_col else ""
            self.tree.heading(c, text=t + arrow, anchor="w" if c in ("name", "status") else "center", command=lambda c=c: self.sort_by(c))

    def sort_by(self, col):
        self.end_edit(True); self.push_undo()
        self.sort_rev = not self.sort_rev if col == self.sort_col else False; self.sort_col = col
        iss, order = self.issues(), [s.lower() for s in self.labels()]

        def key(r):
            if col == "idx": return r["id"]
            if col == "no":
                s = r["no"].strip(); return (0, int(s), "") if s.isdigit() else (1, 0, s.lower())
            if col == "size": return order.index(r["size"].lower()) if r["size"].lower() in order else 99
            if col == "status": return self.row_status(r, iss)[0]
            return r["name"].lower()
        self.rows.sort(key=key, reverse=self.sort_rev); self._headings(); self.refresh_tree()

    def refresh_tree(self):
        t = getattr(self, "tree", None)
        if not alive(t): return
        sel = set(t.selection()); t.delete(*t.get_children())
        iss, q, flt, cnt = self.issues(), self.v["search"].get().strip().lower(), self.roster_filter, Counter()
        for i, r in enumerate(self.rows):
            text, lvl = self.row_status(r, iss); run = r["run"]
            cat = "done" if run.startswith("✔") else "failed" if run.startswith("✘") else "issue" if (not run and lvl in ("warn", "err")) else "ready"
            cnt["all"] += 1; cnt[cat] += 1
            if flt != "all" and cat != flt: continue
            tags = ["odd" if i % 2 else "even", lvl]
            if q and q in f"{r['name']} {r['no']} {r['size']}".lower(): tags.append("hit")
            t.insert("", "end", iid=str(r["id"]), values=(i + 1, r["name"], r["no"], r["size"], text), tags=tuple(x for x in tags if x))
        t.selection_set([s for s in sel if t.exists(s)])
        if alive(getattr(self, "r_tabs", None)):
            self.r_tabs.set_badges({k: (cnt[k], c) for k, c in (("all", P["acc"]), ("ready", P["acc"]), ("issue", P["err"]), ("done", P["ok"]), ("failed", P["err"])) if cnt[k]})
        self.queue_dash()

    def edit_cell(self, e):
        t = self.tree
        if t.identify_region(e.x, e.y) != "cell": return
        col, iid = t.identify_column(e.x), t.identify_row(e.y)
        key = {"#2": "name", "#3": "no", "#4": "size"}.get(col)
        if not key or not iid: return
        row = next(r for r in self.rows if str(r["id"]) == iid)
        self.inline_edit(t, iid, col, row[key], lambda v, row=row, key=key: self.set_cell(row, key, v), self.labels() if key == "size" else None)

    def set_cell(self, row, key, val):
        if val != row[key]:
            self.push_undo(); row[key], row["run"] = val, ""; self.refresh_tree()

    # ---------- Photoshop: layer check ----------
    def need_ps(self):
        if not wc: messagebox.showerror("Missing", "Install pywin32:  pip install pywin32"); return None
        pythoncom.CoInitialize(); ps = ps_connect(self.ps_choice()); ps.Preferences.RulerUnits = 2; return ps

    def scan_psd(self, user=False):
        path = self.v["tpl"].get()
        if not os.path.isfile(path):
            self.psd = {"state": "idle"}; self.paint_psd()
            return messagebox.showwarning("PSD", "Choose a PSD template first.") if user else None
        if not wc:
            self.psd = dict(state="error", path=path, err="pywin32 / Photoshop not available on this PC."); self.paint_psd()
            return messagebox.showerror("Missing", "Install pywin32:  pip install pywin32") if user else None
        if self.running:
            self.psd = dict(state="error", path=path, err="A batch is running. Re-scan when it finishes."); return self.paint_psd()
        self.psd = dict(state="scanning", path=path); self.paint_psd()
        threading.Thread(target=self._scan_worker, args=(path, self.ps_choice()), daemon=True).start()

    def _scan_worker(self, path, progid=None):
        ps = old_dlg = None
        try:
            pythoncom.CoInitialize(); ps = ps_connect(progid); ps.Preferences.RulerUnits = 2
            try: old_dlg = ps.DisplayDialogs; ps.DisplayDialogs = 3   # 3 = never show dialogs
            except Exception: old_dlg = None
            doc = ps.Open(path)
            try: names = [l.Name for l in walk(doc)]
            finally: doc.Close(2)
            res = dict(state="done", path=path, names=names)
        except Exception as e:
            res = dict(state="error", path=path, err=f"Scan failed: {str(e)[:120]}")
        finally:
            if ps is not None and old_dlg is not None:
                try: ps.DisplayDialogs = old_dlg
                except Exception: pass
        self.after(0, self._scan_done, res)

    def _scan_done(self, res):
        if res["path"] == self.v["tpl"].get(): self.psd = res; self.paint_psd()

    def psd_checks(self):
        return {"Name layer": lambda n: n in NAME_KEYS, "Number layer": lambda n: n in NUM_KEYS,
                "Size layer": lambda n: n in self.size_keys(), "Logo layer(s)": lambda n: "logo" in n}

    def psd_missing(self):
        if self.psd.get("state") != "done": return []
        low = [n.lower().strip() for n in self.psd.get("names", [])]
        return [t for t, test in self.psd_checks().items() if not t.startswith("Logo") and not any(test(n) for n in low)]

    def paint_psd(self):
        self.queue_dash()
        w = getattr(self, "psd_w", None)
        if not w or not alive(self.psd_status): return
        st = self.psd.get("state", "idle"); names = self.psd.get("names", []); low = [(n, n.lower().strip()) for n in names]

        def setb(lb, text, col): lb.config(text=text, fg=col, bg=blend(col, P["card"], 0.82))
        for title, test in self.psd_checks().items():
            bd, dt = w[title]; hit = [o for o, n in low if test(n)]
            if st == "scanning": setb(bd, "…", P["info"]); dt.config(text="")
            elif st != "done": setb(bd, "–", P["muted"]); dt.config(text="")
            elif hit: setb(bd, "✔ Found", P["ok"]); dt.config(text=", ".join(hit[:3]) + (f" +{len(hit) - 3}" if len(hit) > 3 else ""))
            elif title.startswith("Logo"): setb(bd, "— None", P["muted"]); dt.config(text="optional")
            else: setb(bd, "✘ Missing", P["err"]); dt.config(text="")
        miss = self.psd_missing()
        self.psd_status.config(text={"idle": "Pick a PSD template and its layers are checked automatically.",
                                     "scanning": "Scanning layers in Photoshop…", "error": self.psd.get("err", "")}.get(st)
                               or (f"{len(names)} layers scanned · " + ("all required layers found." if not miss else "missing: " + ", ".join(miss) + ".")))

    def process(self, ps, row, c):
        name, no, size = row
        fix = {"UPPERCASE": str.upper, "lowercase": str.lower, "Title Case": str.title}.get(c["case"], lambda s: s)
        name = fix(name)
        if c.get("pad") and no.strip().isdigit() and len(no.strip()) < 2: no = no.strip().zfill(2)   # 7 -> 07
        W, H = c["dims"][c["canon"][size.strip().lower()]]
        doc = ps.Open(c["tpl"])
        try:
            ow, oh = doc.Width, doc.Height
            logos = []
            for l in walk(doc):
                n = l.Name.lower().strip()
                try:
                    if "logo" in n: logos.append(l); continue
                    if n in NAME_KEYS: l.TextItem.Contents = name
                    elif n in NUM_KEYS: l.TextItem.Contents = no
                    elif n in c["size_keys"]: l.TextItem.Contents = size
                except Exception:
                    pass
            doc.ResizeImage(W, H, c["dpi"], 4)  # bicubic
            for l in logos:  # undo distortion on logos
                try: l.Resize(100 * ow / W, 100 * oh / H, 5)
                except Exception: pass
            fmt = c["fmt"]
            target = 3 if (c["mode"] == "CMYK" and fmt != "PNG") else 2   # 3=CMYK, 2=RGB (1 is Grayscale)
            try: need = int(doc.Mode) != target
            except Exception: need = True
            if need: doc.ChangeMode(target)
            fname = c["naming"].replace("[Garment]", c["garment"]).replace("[Name]", name).replace("[No]", no).replace("[Size]", size)
            fname = re.sub(r'[\\/:*?"<>|]+', "", fname).strip() or "export"
            ext = {"JPG": ".jpg", "PNG": ".png", "PDF": ".pdf"}[fmt]
            outdir = c["out"]
            if c.get("sort"):   # one sub-folder per size, e.g. <output>\Small\
                outdir = os.path.join(outdir, re.sub(r'[\\/:*?"<>|]+', "", c["canon"][size.strip().lower()]).strip() or "Size")
                os.makedirs(outdir, exist_ok=True)
            path, i = os.path.join(outdir, fname + ext), 1
            while os.path.exists(path):
                path = os.path.join(outdir, f"{fname}_{i}{ext}"); i += 1
            opt = wc.Dispatch({"JPG": "Photoshop.JPEGSaveOptions", "PNG": "Photoshop.PNGSaveOptions", "PDF": "Photoshop.PDFSaveOptions"}[fmt])
            if fmt == "JPG": opt.Quality = 12
            doc.SaveAs(path, opt, True)
            return path
        finally:
            doc.Close(2)  # never save changes to the template

    # ---------- batch control ----------
    def start(self, only_failed=False):
        if self.running: return
        self.end_edit(True)
        if not wc: return messagebox.showerror("Missing", "Install pywin32:  pip install pywin32")
        if not self.rows: return messagebox.showwarning("Roster", "Roster is empty. Add players on the Roster page.")
        if not os.path.isfile(self.v["tpl"].get()) or not os.path.isdir(self.v["out"].get()):
            self.show_page("setup"); return messagebox.showwarning("Setup", "Select a valid PSD template and output folder.")
        if self.psd.get("state") == "scanning": return messagebox.showinfo("PSD check", "The PSD layer check is still running. Try again in a moment.")
        iss = self.issues()
        bad = [r for r in self.rows if iss.get(r["id"], ("", ""))[1] == "err"]
        if bad:
            self.show_page("roster"); self.tree.selection_set([str(r["id"]) for r in bad]); self.tree.see(str(bad[0]["id"]))
            return messagebox.showwarning("Size", f"Unknown size: {bad[0]['size']}")
        todo = [r for r in self.rows if r["run"].startswith("✘")] if only_failed else list(self.rows)
        if not todo: return messagebox.showinfo("Retry", "There are no failed rows to retry.")
        warns = [r for r in todo if iss.get(r["id"], ("", ""))[1] == "warn"]
        if warns and not messagebox.askyesno("Check roster", f"{len(warns)} row(s) have warnings (duplicates or missing names).\n\nStart the batch anyway?"):
            self.show_page("roster"); self.tree.selection_set([str(r["id"]) for r in warns]); return
        miss = self.psd_missing()
        if miss and not messagebox.askyesno("PSD check", "The PSD check found no layer for: " + ", ".join(miss) + ".\nThose parts of the design won't be filled in.\n\nStart anyway?"):
            self.show_page("setup"); return
        dims = {}
        try:
            for s in {self.canon(r["size"]) for r in todo}:
                c = next(x for x in self.chart if x["label"] == s); w, h = float(c["w"]), float(c["h"])
                if w <= 0 or h <= 0: raise ValueError
                dims[s] = (w, h)
            dpi = int(self.v["dpi"].get())
        except (ValueError, StopIteration):
            self.show_page("sizes"); return messagebox.showwarning("Size chart", "Check the width / height values for the sizes used in your roster.")
        cfg = dict(tpl=self.v["tpl"].get(), out=self.v["out"].get(), garment=self.v["garment"].get(), fmt=self.v["fmt"].get(),
                   sort=bool(self.v_sort.get()), pad=bool(self.v_pad.get()), mode=self.v["mode"].get(), dpi=dpi, naming=self.v["naming"].get(), case=self.v["case"].get(), dims=dims,
                   canon=self.sdict(), size_keys=self.size_keys(), progid=self.ps_choice())
        self.add_recent("tpl", cfg["tpl"]); self.add_recent("out", cfg["out"])
        jobs = [(r["id"], r["name"], r["no"], r["size"]) for r in todo]
        for r in todo: r["run"], r["file"], r["err"] = "Queued", "", ""
        self.cancel_ev.clear(); self.pause_ev.set(); self.running, self.paused = True, False
        self.prog_val, self.prog_max = 0, len(jobs); self.status_text = "Starting…"; self.run_info = dict(cfg=cfg)
        self.met_vals = {k: "0" for k in self.met_vals}; self.met_vals["Total"] = str(len(jobs))
        self._apply_state()
        threading.Thread(target=self.worker, args=(jobs, cfg), daemon=True).start()

    def worker(self, jobs, cfg):
        ok = bad = 0; t0 = time.time(); ps = old_ru = old_dlg = None
        try:
            pythoncom.CoInitialize(); ps = ps_connect(cfg.get("progid"))
            try: old_ru = ps.Preferences.RulerUnits
            except Exception: pass
            ps.Preferences.RulerUnits = 2
            try: old_dlg = ps.DisplayDialogs; ps.DisplayDialogs = 3   # no modal prompts (missing fonts, profile mismatch...)
            except Exception: pass
            try: self.say(f"Using {ps_name(ps.Version)} (v{ps.Version})")
            except Exception: pass
            self.say(f"Batch started: {len(jobs)} item(s)")
            for i, (rid, name, no, size) in enumerate(jobs, 1):
                self.pause_ev.wait()
                if self.cancel_ev.is_set(): self.say("Cancelled."); break
                self.after(0, self.set_run, rid, "Processing…")
                try:
                    self.last_export = self.process(ps, (name, no, size), cfg); ok += 1
                    self.say(f"✔ {os.path.basename(self.last_export)}")
                    self.after(0, self.set_run, rid, "✔ Done", self.last_export); self.after(0, self.show_preview)
                except Exception as e:
                    bad += 1; self.say(f"✘ {name} #{no}: {e}"); self.after(0, self.set_run, rid, "✘ Failed", "", str(e)[:300])
                self.after(0, self.update_metrics, i, len(jobs), ok, bad, time.time() - t0)
        except Exception as e:
            self.say(f"Fatal: {e}")
        finally:  # leave the user's Photoshop preferences as we found them
            if ps is not None:
                for attr, val in (("DisplayDialogs", old_dlg),):
                    if val is not None:
                        try: setattr(ps, attr, val)
                        except Exception: pass
                if old_ru is not None:
                    try: ps.Preferences.RulerUnits = old_ru
                    except Exception: pass
        self.after(0, self.finish, ok, bad, time.time() - t0)

    def set_run(self, rid, text, file="", err=""):
        for r in self.rows:
            if r["id"] == rid: r["run"], r["file"], r["err"] = text, file, err
        self.refresh_tree()
        try: self.tree.see(str(rid))
        except tk.TclError: pass

    def update_metrics(self, i, n, ok, bad, el):
        self.prog_val, self.prog_max, self.status_text = i, n, f"Processing {i}/{n}"
        self.met_vals = dict(zip(self.met_vals, map(str, [n, ok, bad, f"{el:.1f}s", f"{el / i * (n - i):.0f}s", f"{i / el * 60 if el else 0:.1f} p/m"])))
        try:
            self.prog.config(value=i); self.status.config(text=self.status_text)
            self._paint_met()
        except tk.TclError: pass

    def set_run_buttons(self):
        failed = sum(r["run"].startswith("✘") for r in self.rows)
        for b, flag in ((self.b_start, not self.running), (self.b_retry, not self.running and failed > 0),
                        (self.b_pause, self.running and not self.paused), (self.b_resume, self.running and self.paused),
                        (self.b_cancel, self.running), (self.b_rep, bool(self.last_report and os.path.exists(self.last_report)))):
            if alive(b): b.set_enabled(flag)
        self.b_retry.set_text(f"↻ Retry Failed ({failed})" if failed else "↻ Retry Failed")
        self._upd_undo()

    def finish(self, ok=0, bad=0, el=0.0):
        cancelled = self.cancel_ev.is_set()
        self.running = self.paused = False
        for r in self.rows:
            if r["run"] == "Queued": r["run"] = ""
        self.status_text = "Cancelled." if cancelled else ("Done." if not bad else f"Done with {bad} failed.")
        self.status.config(text=self.status_text)
        if self.v_report.get() and (ok + bad) and self.run_info:
            try: self.last_report = self.write_report(self.run_info["cfg"], ok, bad, el); self.say(f"Report saved: {os.path.basename(self.last_report)}")
            except Exception as e: self.say(f"✘ Could not save report: {e}")
        self.set_run_buttons(); self.refresh_tree()
        if not cancelled and (ok + bad): self.notify_done(ok, bad)
        if self.shutdown.get() and not cancelled:
            subprocess.run(["shutdown", "/s", "/t", "60"]); self.say("PC will shut down in 60s (run 'shutdown /a' to abort).")

    # ---------- report + notifications ----------
    def write_report(self, c, ok, bad, el):
        esc, stamp = html.escape, time.strftime("%Y%m%d_%H%M%S")
        base = os.path.join(c["out"], f"QOW_report_{stamp}")
        rows = [r for r in self.rows if r["run"]]
        done = sum(r["run"].startswith("✔") for r in rows); failed = sum(r["run"].startswith("✘") for r in rows)
        with open(base + ".csv", "w", newline="", encoding="utf-8-sig") as f:
            w = csv.writer(f); w.writerow(["#", "Name", "No", "Size", "Status", "File", "Error"])
            for i, r in enumerate(rows, 1): w.writerow([i, r["name"], r["no"], r["size"], r["run"], os.path.basename(r["file"]), r["err"]])
        body = "".join(f"<tr class='{'ok' if r['run'].startswith('✔') else 'bad'}'><td>{i}</td><td>{esc(r['name'])}</td><td>{esc(r['no'])}</td>"
                       f"<td>{esc(r['size'])}</td><td>{esc(r['run'])}</td><td>{esc(os.path.basename(r['file']))}</td><td>{esc(r['err'])}</td></tr>"
                       for i, r in enumerate(rows, 1))
        card = lambda k, v: f"<div class='c'><span class='muted'>{k}</span><b>{esc(str(v))}</b></div>"
        page = ("<!doctype html><html><head><meta charset='utf-8'><title>QOW batch report</title><style>" + REPORT_CSS + "</style></head><body>"
                "<h1>QOW Sizing Automation Pro · <span>batch report</span></h1>"
                f"<div class='muted'>{esc(time.strftime('%Y-%m-%d %H:%M:%S'))} · {esc(os.path.basename(c['tpl']))} · "
                f"{esc(c['garment'])} · {esc(c['fmt'])} · {esc(c['mode'])} · {esc(str(c['dpi']))} dpi · {esc(c['naming'])}</div>"
                "<div class='cards'>" + card("This run", f"{ok} ok / {bad} failed") + card("Overall", f"{done} done / {failed} failed")
                + card("Duration", f"{el:.1f}s") + "</div><table><tr><th>#</th><th>Name</th><th>No</th><th>Size</th><th>Status</th><th>File</th><th>Error</th></tr>"
                + body + "</table></body></html>")
        with open(base + ".html", "w", encoding="utf-8") as f: f.write(page)
        return base + ".html"

    def open_report(self):
        if self.last_report and os.path.exists(self.last_report): os.startfile(self.last_report)

    def notify_done(self, ok, bad):
        title = "QOW batch complete" if not bad else "QOW batch finished with errors"
        msg = f"{ok} exported" + (f", {bad} failed" if bad else "")
        if self.v_sound.get():
            try:
                import winsound; winsound.MessageBeep(winsound.MB_ICONHAND if bad else winsound.MB_ICONASTERISK)
            except Exception: self.bell()
        if self.v_notify.get() and os.name == "nt":
            try:
                import ctypes

                class FLASHW(ctypes.Structure):
                    _fields_ = [("cbSize", ctypes.c_uint), ("hwnd", ctypes.c_void_p), ("dwFlags", ctypes.c_uint), ("uCount", ctypes.c_uint), ("dwTimeout", ctypes.c_uint)]
                hwnd = ctypes.windll.user32.GetParent(self.winfo_id()) or self.winfo_id()
                ctypes.windll.user32.FlashWindowEx(ctypes.byref(FLASHW(ctypes.sizeof(FLASHW), hwnd, 15, 5, 0)))
            except Exception: pass
            try:
                e = lambda s: html.escape(s).replace("'", "''")
                ps = ("$ErrorActionPreference='SilentlyContinue';"
                      "[Windows.UI.Notifications.ToastNotificationManager, Windows.UI.Notifications, ContentType=WindowsRuntime] | Out-Null;"
                      "[Windows.Data.Xml.Dom.XmlDocument, Windows.Data.Xml.Dom.XmlDocument, ContentType=WindowsRuntime] | Out-Null;"
                      "$x=New-Object Windows.Data.Xml.Dom.XmlDocument;"
                      f"$x.LoadXml('<toast><visual><binding template=\"ToastGeneric\"><text>{e(title)}</text><text>{e(msg)}</text></binding></visual></toast>');"
                      "$n=[Windows.UI.Notifications.ToastNotification]::new($x);"
                      "[Windows.UI.Notifications.ToastNotificationManager]::CreateToastNotifier('{1AC14E77-02E7-4E5D-B744-2EB1AE5198B7}\\WindowsPowerShell\\v1.0\\powershell.exe').Show($n)")
                subprocess.Popen(["powershell", "-NoProfile", "-WindowStyle", "Hidden", "-Command", ps], creationflags=0x08000000)
            except Exception: pass
        self.say(f"{title}: {msg}")

    def pause(self):
        if not self.running: return
        self.pause_ev.clear(); self.paused = True; self.status_text = "Paused"; self.status.config(text="Paused"); self.set_run_buttons()

    def resume(self):
        if not self.running: return
        self.pause_ev.set(); self.paused = False; self.status_text = f"Processing {self.prog_val}/{self.prog_max}"
        self.status.config(text=self.status_text); self.set_run_buttons()

    def cancel(self):
        if not self.running: return
        self.cancel_ev.set(); self.pause_ev.set(); self.paused = False; self.set_run_buttons()

    def show_preview(self):
        p, w = self.last_export, getattr(self, "prev", None)
        if not p or not alive(w): return
        if Image and p.lower().endswith((".jpg", ".png")):
            try:
                im = Image.open(p).convert("RGB"); im.thumbnail((200, 140))
                self._img = ImageTk.PhotoImage(im); w.config(image=self._img, text="", width=0, height=0)
            except Exception: pass
        else:
            w.config(image="", text=os.path.basename(p), width=30, height=10)

    def open_out(self):
        if os.path.isdir(self.v["out"].get()): os.startfile(self.v["out"].get())

    def view_last(self):
        if self.last_export and os.path.exists(self.last_export): os.startfile(self.last_export)

    # ---------- command palette ----------
    SHORTCUTS = ("Ctrl+K   Command palette (every action)\nCtrl+1..5   Dashboard / Setup / Sizes / Roster / Run\nCtrl+N   New player\nCtrl+S   Save profile\n"
                 "Ctrl+Z / Ctrl+Y   Undo / redo roster changes\nDelete   Remove selected roster rows\nDouble-click   Edit a cell\nF1   This list")

    def show_shortcuts(self):
        messagebox.showinfo("Keyboard shortcuts", self.SHORTCUTS)

    def commands(self):
        C = []
        add = lambda title, fn, hint="": C.append((title, fn, hint))
        for i, (key, _ic, title, _s) in enumerate(self.PAGES, 1): add(f"Go to {title}", lambda k=key: self.show_page(k), f"Ctrl+{i}")
        add("Start batch", self.start); add("Retry failed rows only", lambda: self.start(True))
        add("Pause batch", self.pause); add("Resume batch", self.resume); add("Cancel batch", self.cancel)
        add("Open output folder", self.open_out); add("View last export", self.view_last); add("Open last report", self.open_report); add("Clear log", self.clear_log)
        add("New player", self.focus_new_player, "Ctrl+N"); add("Paste players from clipboard", self.paste); add("Import roster CSV", self.import_csv)
        add("Export roster CSV", self.export_csv); add("Roster tools (set size, auto-number, find & replace)", self.bulk_dialog)
        add("Undo", self.undo, "Ctrl+Z"); add("Redo", self.redo, "Ctrl+Y"); add("Delete selected rows", self.del_selected); add("Clear roster", self.clear_all)
        add("Re-scan PSD layers", lambda: self.scan_psd(True)); add("Browse for PSD template", self.pick_psd); add("Browse for output folder", self.pick_out)
        add("Save profile…", self.save_profile, "Ctrl+S"); add("Delete profile", self.delete_profile)
        for n in sorted(self.profiles): add(f"Load profile: {n}", lambda n=n: self.load_profile(n))
        add("Import size chart…", self.import_chart); add("Export size chart…", self.export_chart); add("Add a size", self.chart_add)
        for g in GARMENT_SCALE: add(f"Size preset: {g}", lambda g=g: self.apply_preset(g, True))
        add("Toggle dark / light mode", self.toggle_mode)
        for n in ACCENTS: add(f"Accent: {n}", lambda n=n: self.apply_theme(n))
        add("Environment & requirements (Photoshop version)", self.show_env); add("Keyboard shortcuts", self.show_shortcuts, "F1")
        return C

    def palette(self, _e=None):
        if alive(getattr(self, "_pal", None)): self._pal.destroy(); return
        W = 580; win = self._pal = tk.Toplevel(self); win.overrideredirect(True); win.configure(bg=P["acc"])
        win.geometry(f"{W}x380+{self.winfo_rootx() + (self.winfo_width() - W) // 2}+{self.winfo_rooty() + 90}")
        box = tk.Frame(win, bg=P["card"]); box.pack(fill="both", expand=True, padx=1, pady=1)
        var = tk.StringVar()
        e = tk.Entry(box, textvariable=var, bg=P["field"], fg=P["fg"], insertbackground=P["fg"], relief="flat", font=(FONT, 12), highlightthickness=0)
        e.pack(fill="x", padx=14, pady=(14, 8), ipady=7)
        lb = tk.Listbox(box, bg=P["card"], fg=P["fg"], selectbackground=P["acc"], selectforeground=P["acc_fg"], activestyle="none", bd=0,
                        highlightthickness=0, font=(FONT, 10), exportselection=False)
        lb.pack(fill="both", expand=True, padx=8, pady=(0, 8))
        tk.Label(box, text="↑↓ choose  ·  Enter run  ·  Esc close", bg=P["card"], fg=P["muted"], font=(FONT, 8)).pack(anchor="e", padx=14, pady=(0, 8))
        items = []

        def refill(*_):
            q = var.get().lower().split()
            items[:] = [c for c in self.commands() if all(w in c[0].lower() for w in q)]
            lb.delete(0, "end")
            for t, _fn, h in items: lb.insert("end", f"   {t}" + (f"     {h}" if h else ""))
            if items: lb.selection_set(0)

        def run(_=None):
            sel = lb.curselection()
            if sel:
                fn = items[sel[0]][1]; win.destroy(); self.after(30, fn)

        def move(d):
            sel = lb.curselection(); i = max(0, min(len(items) - 1, (sel[0] if sel else 0) + d))
            lb.selection_clear(0, "end"); lb.selection_set(i); lb.see(i); return "break"
        var.trace_add("write", refill); refill()
        e.bind("<Return>", run); e.bind("<Escape>", lambda ev: win.destroy()); e.bind("<Down>", lambda ev: move(1)); e.bind("<Up>", lambda ev: move(-1))
        lb.bind("<Double-1>", run); lb.bind("<Return>", run); lb.bind("<Escape>", lambda ev: win.destroy())
        win.update_idletasks(); win.focus_force(); e.focus_set()


if __name__ == "__main__":
    App().mainloop()
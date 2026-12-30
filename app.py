"""PDF Toolbox window. Conversion code lives in pdftoolbox.py.

The whole window is one drawing (a tkinter Canvas). Every shape is tagged with
the name of its color, so changing theme only means re-tinting about ten names.
"""
import os, sys
from multiprocessing import Pipe, Process, freeze_support

if sys.stdout is None:  # a windowed .exe has no console
    sys.stdout = sys.stderr = open(os.devnull, "w")
if __name__ == "__main__":
    freeze_support()  # conversion jobs start here and never load the window

import ctypes, json, math, struct, time, zlib
import tkinter as tk
from pathlib import Path
from tkinter import filedialog, font as tkfont

VERSION = "1.3"
HOMEPAGE = "https://github.com/sediii12/pdf-toolbox"
HERE = Path(getattr(sys, "_MEIPASS", Path(__file__).parent))
SETTINGS = Path(os.environ.get("APPDATA", Path.home())) / "PDF Toolbox" / "settings.json"

# ---- Look: change these to restyle the app. (light, dark) ----
COLORS = {
    "desk": ("#dfe4ea", "#252b35"),    # window background
    "sheet": ("#ffffff", "#323a47"),   # the page that holds your files
    "fold": ("#c3ccd6", "#465163"),    # its folded corner, and quiet lines
    "rule": ("#e3e8ee", "#3e4756"),    # lines between files
    "ink": ("#1a2333", "#eceff4"),
    "muted": ("#566274", "#a6b0bf"),
    "hover": ("#cdd5de", "#363f4d"),   # under the pointer
    "marker": ("#ffdc4a", "#f0c93a"),  # highlighter: selected things, main button
    "press": ("#f7cd22", "#ffdb59"),   # main button under the pointer
    "onmark": ("#1a2333", "#1a2333"),  # text on the highlighter
    "bad": ("#b3261e", "#ff9c92"),
    "word": ("#2b579a", "#5b8bd6"), "excel": ("#1e7145", "#4aa877"),
    "slides": ("#b7472a", "#dd7657"), "pdf": ("#a4161a", "#d9575a"),
    "image": ("#6b4e8e", "#a386c9"), "text": ("#566274", "#8793a5"),
    "ontab": ("#ffffff", "#15191f"),
}
HEAD, BODY = "Bahnschrift", "Segoe UI"  # Bahnschrift is DIN, like DIN A4 paper
FADE = 0.24  # seconds

KINDS = {".pdf": "pdf", ".doc": "word", ".docx": "word", ".rtf": "word",
         ".xls": "excel", ".xlsx": "excel", ".ppt": "slides", ".pptx": "slides",
         ".html": "text", ".htm": "text", ".txt": "text"}
KINDS.update(dict.fromkeys((".png", ".jpg", ".jpeg", ".bmp", ".gif", ".tif", ".tiff"), "image"))

TOOLS = {  # name: (engine action, options shown, hint, button verb)
    "Convert to PDF": ("Convert to PDF", "", "From Word, Excel, PowerPoint, images, web pages or text.", "Convert"),
    "PDF to Word": ("PDF to Word", "pw", "Makes a .docx you can edit.", "Convert"),
    "PDF to Excel": ("PDF to Excel", "pw", "Each page becomes its own sheet.", "Convert"),
    "PDF to PowerPoint": ("PDF to PowerPoint", "pw", "Each page becomes a picture on a slide.", "Convert"),
    "PDF to image": ("PDF to Image", "image range pw", "Each page becomes its own picture.", "Convert"),
    "PDF to text": ("PDF to Text", "range pw", "Keeps the words and drops the layout.", "Convert"),
    "PDF to HTML": ("PDF to HTML", "range pw", "Makes a page you can open in a browser.", "Convert"),
    "Merge": ("Merge", "pw", "Joins files from top to bottom. Drag a file to move it.", "Merge"),
    "Split": (None, "split range pw", "Cuts one PDF into smaller ones.", "Split"),
    "Compress": ("Compress", "level pw", "Shrinks the pictures inside. Text stays sharp.", "Compress"),
    "Protect": ("Merge and protect", "pw", "Locks with a password. Several files become one PDF.", "Protect"),
    "Unlock": ("Unlock (password needed)", "pw", "Removes a password you know.", "Unlock"),
    "Make non-editable": ("Make non-editable", "pw", "Turns form fields and notes into plain page content.", "Flatten"),
    "Fill forms": ("Fill forms from Excel", "pw", "Row 1 holds field names. Every row after it makes one filled PDF.", "Fill"),
    "Form data to Excel": ("Form data to Excel", "pw", "Collects the answers from filled forms into one table.", "Collect"),
}
MENU = {  # the "PDF to" dropdown: tool -> (label, ending, color)
    "PDF to Word": ("Word", ".docx", "word"), "PDF to Excel": ("Excel", ".xlsx", "excel"),
    "PDF to PowerPoint": ("PowerPoint", ".pptx", "slides"), "PDF to image": ("Image", ".png, .jpg", "image"),
    "PDF to text": ("Text", ".txt", "text"), "PDF to HTML": ("HTML", ".html", "text"),
}
GROUPS = {"Convert": ["Convert to PDF", MENU], "Organize": list(TOOLS)[7:13], "Forms": list(TOOLS)[13:]}
CHOICES = {
    "split": [("Every N pages", "Split: every N pages"), ("Page range", "Split: page range"),
              ("Odd pages", "Split: odd pages"), ("Even pages", "Split: even pages")],
    "image": [(x.upper(), x) for x in ("png", "jpg", "bmp", "gif", "tiff")],
    "level": [(x, x) for x in ("Low", "Medium", "High")],
}
ABOUT = (
    ("", "PDF Toolbox does everyday document jobs on your own computer. It turns Word, Excel, "
         "PowerPoint, images, web pages and text into PDF, and takes PDFs back to formats you can "
         "edit. It also merges, splits, compresses, locks and unlocks PDFs, and fills forms from a spreadsheet."),
    ("Your files stay here", "Everything runs on this PC. Nothing is uploaded, and your originals "
                             "are never changed. Results are always saved as new files."),
    ("What it can't do", "Word, Excel and PowerPoint files need Microsoft Office installed. Scanned pages "
                         "are pictures, so their words can't be edited. Unlock needs the password."),
    ("Shortcuts", "Ctrl+O adds files. Ctrl+Enter starts. Delete removes the selected file. "
                  "Alt+Up and Alt+Down move it. Ctrl+D switches between light and dark."),
    ("Made with", "PyMuPDF (AGPL-3.0), pdf2docx, python-docx, openpyxl, python-pptx, Pillow and tkinterdnd2."),
)


def line_gap(x, y, x0, y0, x1, y1):
    """Distance from a point to a line segment."""
    dx, dy = x1 - x0, y1 - y0
    t = max(0, min(1, ((x - x0) * dx + (y - y0) * dy) / (dx * dx + dy * dy)))
    return math.hypot(x - x0 - t * dx, y - y0 - t * dy)


def in_sun(x, y):
    x, y = x - .5, y - .5
    if math.hypot(x, y) < .2:
        return True
    turn = round(math.atan2(y, x) / (math.pi / 4)) * math.pi / 4  # nearest of 8 rays
    c, s = math.cos(turn), math.sin(turn)
    return line_gap(x, y, .33 * c, .33 * s, .43 * c, .43 * s) < .045


def in_moon(x, y):
    return math.hypot(x - .48, y - .52) < .38 and math.hypot(x - .66, y - .36) > .33


def in_chevron(x, y):
    return min(line_gap(x, y, .22, .36, .5, .64), line_gap(x, y, .5, .64, .78, .36)) < .065


ICONS = {"sun": in_sun, "moon": in_moon, "down": in_chevron, "up": lambda x, y: in_chevron(x, 1 - y)}


def coverage(inside, size):
    """How much of each pixel the shape covers, 0-255, for smooth edges."""
    spots = [(i + .5) / 5 for i in range(5)]
    return [[sum(inside((x + a) / size, (y + b) / size) for a in spots for b in spots) * 255 // 25
             for x in range(size)] for y in range(size)]


def png(mask, color):
    rgb = bytes.fromhex(color[1:])
    raw = b"".join(b"\0" + b"".join(rgb + bytes((a,)) for a in row) for row in mask)

    def part(kind, data):
        return struct.pack(">I", len(data)) + kind + data + struct.pack(">I", zlib.crc32(kind + data))
    head = struct.pack(">IIBBBBB", len(mask[0]), len(mask), 8, 6, 0, 0, 0)
    return b"\x89PNG\r\n\x1a\n" + part(b"IHDR", head) + part(b"IDAT", zlib.compress(raw, 1)) + part(b"IEND", b"")


def make_root():
    try:
        from tkinterdnd2 import TkinterDnD
        return TkinterDnD.Tk()
    except Exception:
        return tk.Tk()  # still works, only without drag and drop


def mix(a, b, t):
    pairs = ((int(a[i:i + 2], 16), int(b[i:i + 2], 16)) for i in (1, 3, 5))
    return "#%02x%02x%02x" % tuple(round(x + (y - x) * t) for x, y in pairs)


def ease(t):
    return t * t * (3 - 2 * t)


def size_text(path):
    try:
        n = path.stat().st_size
    except OSError:
        return "missing"
    return f"{n / 1048576:.1f} MB" if n >= 1048576 else f"{max(1, round(n / 1024))} KB"


class App:
    def __init__(self):
        try:
            ctypes.windll.shcore.SetProcessDpiAwareness(1)  # sharp text on scaled screens
        except (AttributeError, OSError):
            pass
        self.root = root = make_root()
        root.withdraw()
        root.title("PDF Toolbox")
        try:
            root.iconbitmap(default=str(HERE / "icon.ico"))
        except tk.TclError:
            pass
        self.zoom = max(1.0, root.winfo_fpixels("1i") / 96)
        self.fonts, self.masks, self.images = {}, {}, {}
        self.commands, self.hovers = {}, {}  # click area -> action, -> (shape, color, hover color)
        saved = self.load_settings()
        self.dark = bool(saved.get("dark"))
        self.shade = float(self.dark)  # 0 = light, 1 = dark, between = fading
        self.tool, self.page = "Convert to PDF", "tool"
        self.files, self.notes = [], {}  # notes: file -> "" when done, else the error
        self.last = "PDF to Word"  # shown on the dropdown button
        self.menu = None  # highlighted row while the dropdown is open
        self.dropping = False  # files are being dragged over the window
        self.picked = self.dragging = None
        self.top = self.fits = 0  # first visible row, rows that fit
        self.work = None
        self.jobs = {}  # running animations
        self.wipe = 1.0
        self.status, self.trouble = "", False
        self.pick = {key: options[0][1] for key, options in CHOICES.items()}
        self.size = saved.get("size")
        self.vars = {"range": tk.StringVar(), "pw": tk.StringVar()}
        self.folder = saved.get("folder") or str(Path.home() / "Documents" / "PDF Toolbox")

        self.c = tk.Canvas(root, highlightthickness=0, bd=0, takefocus=1)
        self.c.pack(fill="both", expand=True)
        self.entries = {key: tk.Entry(self.c, textvariable=var, relief="flat", bd=0,
                                      highlightthickness=0, font=(BODY, 11),
                                      show="•" if key == "pw" else "")
                        for key, var in self.vars.items()}
        s = self.zoom
        w, h = (int(n * s) for n in self.saved_size(saved))
        x, y = (root.winfo_screenwidth() - w) // 2, (root.winfo_screenheight() - h) // 3
        root.geometry(f"{w}x{h}+{max(0, x)}+{max(0, y)}")
        root.minsize(int(860 * s), int(630 * s))
        self.bind()
        root.update_idletasks()
        self.draw()
        self.title_bar()
        root.deiconify()
        self.c.focus_set()

    # ---- settings ----
    def load_settings(self):
        try:
            data = json.loads(SETTINGS.read_text("utf-8"))
            return data if isinstance(data, dict) else {}
        except (OSError, ValueError):
            return {}

    def saved_size(self, saved):
        try:
            w, h = (int(n) for n in saved["size"])
        except (KeyError, TypeError, ValueError):
            w, h = 980, 690
        return (min(max(w, 860), max(980, int(self.root.winfo_screenwidth() / self.zoom))),
                min(max(h, 630), max(690, int(self.root.winfo_screenheight() / self.zoom) - 60)))

    def save_settings(self):
        try:
            SETTINGS.parent.mkdir(parents=True, exist_ok=True)
            data = {"dark": self.dark, "folder": self.folder, "size": self.size}
            SETTINGS.write_text(json.dumps(data), "utf-8")
        except OSError:
            pass

    # ---- drawing helpers. Sizes are in 96-dpi pixels and scaled by self.zoom ----
    def color(self, name):
        if "+" in name:  # halfway between two colors, softens slanted edges
            return mix(*map(self.color, name.split("+")), .5)
        return mix(*COLORS[name], self.shade)

    def rect(self, x0, y0, x1, y1, color, tag=""):
        s = self.zoom
        return self.c.create_rectangle(x0 * s, y0 * s, x1 * s, y1 * s, width=0,
                                       fill=self.color(color), tags=("c:" + color, tag))

    def poly(self, points, color, tag=""):
        return self.c.create_polygon([p * self.zoom for p in points], outline="", width=0,
                                     fill=self.color(color), tags=("c:" + color, tag))

    def text(self, x, y, text, color="ink", size=11, face=BODY, anchor="w", tag="", **more):
        return self.c.create_text(x * self.zoom, y * self.zoom, text=text, anchor=anchor,
                                  font=(face, size), fill=self.color(color),
                                  tags=("c:" + color, tag), **more)

    def measure(self, text, size=11, face=BODY):
        key = (face, size)
        if key not in self.fonts:
            self.fonts[key] = tkfont.Font(self.root, font=key)
        return self.fonts[key].measure(text) / self.zoom

    def shorten(self, text, width, size=11):
        if self.measure(text, size) <= width:
            return text
        keep = len(text)
        while keep > 4 and self.measure(text[:keep // 2] + "…" + text[-(keep // 2):], size) > width:
            keep -= 2
        return text[:keep // 2] + "…" + text[-(keep // 2):]

    def line(self, x0, y0, x1, y1, color, tag=""):
        s = self.zoom
        return self.c.create_line(x0 * s, y0 * s, x1 * s, y1 * s, fill=self.color(color),
                                  capstyle="butt", tags=("c:" + color, tag))

    def icon(self, name, x, y, size, color, tag=""):
        """`color` is a color name, or a function returning one for icons that blend."""
        key = (name, size)
        if key not in self.images:
            self.masks[key] = coverage(ICONS[name], round(size * self.zoom))
            self.images[key] = tk.PhotoImage(master=self.root)
        self.icons[key] = color
        self.paint_icon(key)
        self.c.create_image(x * self.zoom, y * self.zoom, image=self.images[key], tags=("icon", tag))

    def paint_icon(self, key):
        color = self.icons[key]
        self.images[key].configure(data=png(self.masks[key], color() if callable(color) else self.color(color)))

    def zone(self, x0, y0, x1, y1, command, tag, hover=None):
        """An invisible clickable area. `hover` is (shape, color, color under the pointer)."""
        s = self.zoom
        self.c.create_rectangle(x0 * s, y0 * s, x1 * s, y1 * s, width=0, fill="", tags=("hit", tag))
        self.commands[tag] = command
        if hover:
            self.hovers[tag] = hover

    def link(self, x, y, label, command, anchor="w", color="ink", size=11):
        """Underlined text that does something. Returns its left and right edge."""
        w = self.measure(label, size, HEAD)
        x0 = x - w if anchor == "e" else x
        tag = "link:" + label
        self.text(x0, y, label, color, size, HEAD)
        self.rect(x0, y + 10, x0 + w, y + 11, "fold", tag=tag + ":line")
        self.zone(x0 - 6, y - 14, x0 + w + 6, y + 14, command, tag, (tag + ":line", "fold", "ink"))
        return x0, x0 + w

    def mark(self, x, y, w, h, tag="", on="desk"):
        """A stroke of highlighter, slightly slanted at both ends. `on` is what's behind it."""
        self.poly((x - 5, y, x + w + 8, y, x + w + 4, y + h, x - 9, y + h), "marker", tag)
        self.line(x - 5, y, x - 9, y + h - .6, "marker+" + on, tag and tag + ":left")
        self.line(x + w + 8, y, x + w + 4, y + h - .6, "marker+" + on, tag and tag + ":right")

    def item(self, x, y, label, on, command, tag, wipe=True):
        """A line in the index on the left: highlighted when it's the open one."""
        w = self.measure(label, 11, HEAD)
        if on:
            self.mark(x, y - 11, w * ease(self.wipe) if wipe else w, 22, "wipe" if wipe else "")
        else:
            self.poly((x - 5, y - 11, x + w + 8, y - 11, x + w + 4, y + 11, x - 9, y + 11), "desk", tag + ":bg")
        self.text(x, y, label, "onmark" if on else "ink", 11, HEAD)
        self.zone(x - 12, y - 14, max(x + w + 12, 0), y + 14, command, tag,
                  None if on else (tag + ":bg", "desk", "hover"))

    # ---- the window ----
    def draw(self):
        c = self.c
        c.delete("all")
        c.configure(cursor="")
        self.commands, self.hovers, self.icons = {}, {}, {}
        c.configure(bg=self.color("desk"))
        for entry in self.entries.values():
            entry.configure(bg=self.color("sheet"), fg=self.color("ink"),
                            insertbackground=self.color("ink"),
                            selectbackground=self.color("marker"),
                            selectforeground=self.color("onmark"))
        self.shown = set()
        self.W = max(c.winfo_width(), 2) / self.zoom
        self.H = max(c.winfo_height(), 2) / self.zoom
        self.draw_index()
        self.draw_about() if self.page == "about" else self.draw_tool()
        for key, entry in self.entries.items():
            if key not in self.shown:
                entry.place_forget()
        if self.menu is not None:
            self.draw_menu()

    def draw_index(self):
        x, y = 30, 40
        self.text(x, y, "PDF Toolbox", size=17, face=HEAD)
        y += 46
        for group, names in GROUPS.items():
            self.text(x, y, group, "muted", 10)
            y += 27
            for name in names:
                if name is MENU:
                    y += 4
                    self.draw_dropdown(x, y)
                    y += 5
                else:
                    on = self.page == "tool" and name == self.tool
                    self.item(x, y, name, on, lambda n=name: self.select(n), "nav:" + name)
                y += 28
            y += 14
        self.draw_theme(x, self.H - 50)
        self.item(x + 88, self.H - 50, "About", self.page == "about", self.about, "nav:about")

    def draw_dropdown(self, x, y):
        on = self.page == "tool" and self.tool in MENU
        self.menu_at = (x - 10, y + 17)
        self.rect(x - 10, y - 15, 208, y + 15, "sheet", "drop")
        self.rect(x - 10, y + 14, 208, y + 15, "muted")
        w = self.measure(self.last, 11, HEAD)
        if on:
            self.mark(x, y - 11, w * ease(self.wipe), 21, "wipe", "sheet")
        self.text(x, y - 1, self.last, "onmark" if on else "ink", 11, HEAD)
        self.icon("down" if self.menu is None else "up", 194, y, 12, "ink")
        self.zone(x - 10, y - 15, 208, y + 15, self.open_menu, "dropdown", ("drop", "sheet", "rule"))

    def draw_menu(self):
        """The open dropdown. It covers what's below it, and any click outside closes it."""
        self.c.delete("menu")
        self.zone(0, 0, self.W, self.H, self.close_menu, "menu:outside")
        x, y = self.menu_at
        row, w = 34, 208 - x
        full = row * len(MENU) + 8
        h = full * ease(self.unfold)
        self.rect(x - 1, y - 1, x + w + 1, y + h + 1, "fold")
        self.rect(x, y, x + w, y + h, "sheet")
        for i, (name, (label, ending, color)) in enumerate(MENU.items()):
            top = y + 4 + i * row
            if top + row > y + h + 1:
                break
            if i == self.menu:
                self.rect(x, top, x + w, top + row, "rule")
            self.rect(x, top + 7, x + 6, top + row - 7, color)
            if name == self.tool and self.page == "tool":
                self.mark(x + 18, top + 6, self.measure(label, 11, HEAD), 22, on="sheet")
                self.text(x + 18, top + 17, label, "onmark", 11, HEAD)
            else:
                self.text(x + 18, top + 17, label, "ink", 11, HEAD)
            self.text(x + w - 12, top + 17, ending, "muted", 9, anchor="e")
            self.zone(x, top, x + w, top + row, lambda n=name: self.select(n), f"menu:{i}")

    def draw_theme(self, x, y):
        """Sun and moon. The highlighter slides between them as the window fades."""
        def sun():
            return mix(self.color("onmark"), self.color("ink"), self.shade)

        def moon():
            return mix(self.color("ink"), self.color("onmark"), self.shade)
        self.mark(x - 1 + 34 * self.shade, y - 13, 20, 26, "knob")
        self.icon("sun", x + 8, y, 20, sun)
        self.icon("moon", x + 42, y, 20, moon)
        self.zone(x - 10, y - 16, x + 25, y + 16, lambda: self.set_dark(False), "theme:light")
        self.zone(x + 25, y - 16, x + 60, y + 16, lambda: self.set_dark(True), "theme:dark")

    def sheet(self, x0, y0, x1, y1, fold=30):
        self.poly((x0, y0, x1 - fold, y0, x1, y0 + fold, x1, y1, x0, y1), "sheet")
        self.poly((x1 - fold, y0, x1, y0 + fold, x1 - fold, y0 + fold), "fold")
        self.line(x1 - fold, y0, x1, y0 + fold, "fold+desk")

    def draw_about(self):
        x0, x1 = 236, self.W - 32
        self.sheet(x0, 34, x1, self.H - 34)
        x, y = x0 + 40, 84
        width = min(x1 - x - 44, 560)
        self.text(x, y, "PDF Toolbox " + VERSION, size=22, face=HEAD)
        y += 34
        for title, body in ABOUT:
            if title:
                self.text(x, y, title, size=13, face=HEAD, anchor="nw")
                y += 25
            item = self.text(x, y, body, "ink" if not title else "muted", 11, anchor="nw",
                             width=width * self.zoom)
            y = self.c.bbox(item)[3] / self.zoom + 16
        self.link(x, y + 10, "View on GitHub", lambda: self.open(HOMEPAGE))

    def draw_tool(self):
        x0, x1 = 236, self.W - 32
        action, shown, hint, verb = TOOLS[self.tool]
        self.text(x0, 40, self.tool, size=22, face=HEAD)
        self.text(x0, 70, hint, "muted")

        rows = shown.split()
        if "range" in rows and "split" in rows and self.pick["split"] in ("Split: odd pages", "Split: even pages"):
            rows.remove("range")
        foot = self.H - 28 - 44            # top of the main button
        saved = foot - 46                  # "Save to" line
        options = saved - 38 * len(rows)   # first option line
        self.draw_files(x0, 94, x1, options - 26)

        y = options
        for key in rows:
            self.draw_option(key, x0, y, x1)
            y += 38
        self.text(x0, saved, "Save to", "muted")
        left, _ = self.link(x1, saved, "Open folder", self.open_folder, "e")
        left, _ = self.link(left - 20, saved, "Change", self.browse, "e")
        self.text(x0 + 116, saved, self.shorten(self.folder, left - x0 - 136))

        n = len(self.files)
        label = "Stop" if self.work else f"{verb} {n} files" if n > 1 else f"{verb} file" if n else verb
        w = max(170, self.measure(label, 14, HEAD) + 56)
        live = n and not self.work
        self.rect(x1 - w, foot, x1, foot + 44, "marker" if live else "fold", "go")
        self.text(x1 - w / 2, foot + 22, label, "onmark" if live else "ink", 14, HEAD, "center")
        self.zone(x1 - w, foot, x1, foot + 44, self.stop if self.work else self.run, "main",
                  ("go", "marker", "press") if live else ("go", "fold", "hover") if self.work else None)
        self.text(x0, foot + 22, self.shorten(self.status, x1 - w - x0 - 30),
                  "bad" if self.trouble else "ink")

    def draw_option(self, key, x, y, x1):
        labels = {"split": "Cut", "image": "Save as", "level": "Compression",
                  "range": "Pages", "pw": "Password"}
        label, note = labels[key], ""
        if key == "pw":
            note = "" if self.tool in ("Protect", "Unlock") else "Only if the file is locked"
        if key == "range":
            note = "Like 1-3,5. Leave empty for all pages"
            if self.tool == "Split" and self.pick["split"] == "Split: every N pages":
                label, note = "Pages per file", "Empty means 1"
        self.text(x, y, label, "muted")
        x += 116
        if key in CHOICES:
            for name, value in CHOICES[key]:
                on, w = self.pick[key] == value, self.measure(name, 11, HEAD)
                self.item(x, y, name, on, lambda k=key, v=value: self.choose(k, v),
                          f"pick:{key}:{name}", wipe=False)
                x += w + 26
            return
        s, w = self.zoom, 200
        self.rect(x, y - 14, x + w, y + 14, "sheet")
        self.rect(x, y + 13, x + w, y + 14, "muted")
        self.entries[key].place(x=(x + 8) * s, y=(y - 11) * s, width=(w - 16) * s, height=22 * s)
        self.shown.add(key)
        self.text(x + w + 16, y, note, "muted", 10)

    def draw_files(self, x0, y0, x1, y1):
        self.sheet(x0, y0, x1, y1)
        self.area = (x0, y0, x1, y1)
        n = len(self.files)
        if self.dropping:
            for a, b, c, d in ((x0, y0, x0 + 4, y1), (x1 - 4, y0 + 30, x1, y1), (x0, y1 - 4, x1, y1),
                               (x0, y0, x1 - 30, y0 + 4)):
                self.rect(a, b, c, d, "marker")
        if self.work:  # progress along the bottom edge of the sheet
            self.rect(x0, y1 - 4, x0 + (x1 - x0) * max(.02, len(self.notes) / len(self.work[2])), y1, "marker")
        if not n:
            x, y = (x0 + x1) / 2, (y0 + y1) / 2
            self.text(x, y - 18, "Let go to add them" if self.dropping else "Drop files here", size=17, face=HEAD, anchor="center")
            a, b = self.measure("Add files", 11, HEAD), self.measure("Add folder", 11, HEAD)
            left = x - (a + b + 24) / 2
            self.link(left, y + 18, "Add files", self.add)
            self.link(left + a + 24, y + 18, "Add folder", self.add_folder)
            self.fits = 0
            return
        y = y0 + 22
        self.text(x0 + 20, y, "1 file" if n == 1 else f"{n} files", "muted")
        left, _ = self.link(x1 - 48, y, "Clear", self.clear, "e")
        left, _ = self.link(left - 20, y, "Add folder", self.add_folder, "e")
        self.link(left - 20, y, "Add files", self.add, "e")
        self.row_y, self.row_h = y0 + 42, 36
        self.fits = max(1, int((y1 - self.row_y - 6) // self.row_h))
        self.top = min(max(0, self.top), max(0, n - self.fits))
        for i in range(self.top, min(n, self.top + self.fits)):
            self.draw_row(i, x0, self.row_y + (i - self.top) * self.row_h, x1)
        if n > self.fits:  # scroll position
            track = self.fits * self.row_h
            size = max(24, track * self.fits / n)
            at = self.row_y + (track - size) * self.top / (n - self.fits)
            self.rect(x1 - 5, at, x1 - 1, at + size, "fold")

    def draw_row(self, i, x0, y, x1):
        f, h = self.files[i], self.row_h
        mid = y + h / 2
        self.rect(x0 + 20, y, x1 - 20, y + 1, "rule")
        if i == self.picked:
            self.rect(x0, y + 1, x1, y + h, "rule")
        ext = f.suffix[1:].upper()
        self.rect(x0, y + 7, x0 + 58, y + h - 6, KINDS[f.suffix.lower()])
        self.text(x0 + 50, mid, ext, "ontab", 9, HEAD, "e")
        note = self.notes.get(f)
        if note is None and self.work:
            now = self.work[3] or i == len(self.notes)  # these run together, or one by one
            side, color = "Working…" if now else "Waiting", "ink" if now else "muted"
        elif note is None:
            side, color = size_text(f), "muted"
        elif note == "":
            side, color = "Done", "ink"
        else:
            side, color = self.shorten(note[0].upper() + note[1:], (x1 - x0) * .55, 10), "bad"
        edge = x1 - 48
        w = self.measure(side, 10)
        if note == "":
            self.mark(edge - w, mid - 10, w, 20, on="rule" if i == self.picked else "sheet")
            color = "onmark"
        self.text(edge, mid, side, color, 10, anchor="e")
        self.text(x0 + 74, mid, self.shorten(f.name, edge - w - x0 - 96))
        tag = f"row:{i}"
        self.zone(x0, y, x1 - 40, y + h, lambda: self.grab(i), tag)
        cross = f"drop:{i}"
        if not self.work:
            self.text(x1 - 24, mid, "×", "muted", 13, anchor="center", tag=cross + ":x")
            self.zone(x1 - 38, y, x1 - 10, y + h, lambda: self.remove(i), cross, (cross + ":x", "muted", "bad"))

    # ---- motion ----
    def animate(self, name, seconds, step, done=None):
        """Call step(0..1) for `seconds`, timed by the clock so slow PCs skip frames."""
        if name in self.jobs:
            self.root.after_cancel(self.jobs.pop(name))
        start = time.perf_counter()

        def tick():
            t = min(1.0, (time.perf_counter() - start) / seconds)
            step(t)
            if t < 1:
                self.jobs[name] = self.root.after(12, tick)
            else:
                self.jobs.pop(name, None)
                if done:
                    done()
        tick()

    def set_dark(self, dark):
        if dark == self.dark:
            return
        self.dark, begin, self.knob = dark, self.shade, self.shade
        self.draw()
        goal, flipped = float(dark), False

        def step(t):
            nonlocal flipped
            self.shade = begin + (goal - begin) * ease(t)
            for name in (*COLORS, "marker+desk", "marker+sheet", "marker+rule", "fold+desk"):
                self.c.itemconfigure("c:" + name, fill=self.color(name))
            for key in self.icons:
                self.paint_icon(key)
            slide = 34 * (self.shade - self.knob) * self.zoom
            for part in ("knob", "knob:left", "knob:right"):
                self.c.move(part, slide, 0)
            self.knob = self.shade
            self.c.configure(bg=self.color("desk"))
            for key in self.shown:
                self.entries[key].configure(bg=self.color("sheet"), fg=self.color("ink"),
                                            insertbackground=self.color("ink"))
            if t >= .5 and not flipped:
                flipped = True
                self.title_bar()
        self.animate("theme", FADE, step, self.draw)
        self.save_settings()

    def title_bar(self):
        """Match the Windows title bar without hiding and reshowing the window."""
        try:
            hwnd = ctypes.windll.user32.GetParent(self.root.winfo_id())
            value = ctypes.c_int(self.dark)
            for attribute in (20, 19):  # 19 is for older Windows 10
                if not ctypes.windll.dwmapi.DwmSetWindowAttribute(hwnd, attribute, ctypes.byref(value), 4):
                    break
            active = ctypes.windll.user32.GetForegroundWindow() == hwnd
            for state in (not active, active):  # Windows 10 repaints only on this message
                ctypes.windll.user32.SendMessageW(hwnd, 0x86, int(state), 0)
        except (AttributeError, OSError):
            pass

    def swipe(self):
        def step(t):
            self.wipe = t
            self.draw() if t in (0, 1) else self.redraw_index()
        self.wipe = 0
        self.animate("wipe", .16, step)

    def redraw_index(self):
        """Move only the highlighter stroke of the selected line."""
        points = self.c.coords("wipe")
        if points:
            name = self.tool if self.page == "tool" else "About"
            end = points[0] + self.measure(name, 11, HEAD) * ease(self.wipe) * self.zoom
            points[2], points[4] = end + 13 * self.zoom, end + 9 * self.zoom
            self.c.coords("wipe", *points)
            self.c.coords("wipe:right", *points[2:5], points[5] - .6 * self.zoom)

    # ---- actions ----
    def bind(self):
        r, c = self.root, self.c
        c.bind("<Configure>", lambda e: self.draw())
        c.bind("<Button-1>", lambda e: c.focus_set(), add="+")
        c.tag_bind("hit", "<Enter>", lambda e: self.point(True))
        c.tag_bind("hit", "<Leave>", lambda e: self.point(False))
        c.tag_bind("hit", "<Button-1>", lambda e: self.press())
        c.bind("<B1-Motion>", self.drag)
        c.bind("<ButtonRelease-1>", lambda e: setattr(self, "dragging", None))
        c.bind("<MouseWheel>", lambda e: self.scroll(-1 if e.delta > 0 else 1))
        r.bind("<Control-o>", lambda e: self.add())
        r.bind("<Control-Return>", lambda e: self.run())
        c.bind("<Delete>", lambda e: self.picked is not None and self.remove(self.picked))
        c.bind("<Alt-Up>", lambda e: self.move(-1))
        c.bind("<Alt-Down>", lambda e: self.move(1))
        r.bind("<Control-d>", lambda e: self.set_dark(not self.dark))
        r.bind("<Escape>", lambda e: self.close_menu())
        c.bind("<Up>", lambda e: self.step_menu(-1))
        c.bind("<Down>", lambda e: self.step_menu(1))
        c.bind("<Return>", lambda e: self.menu is not None and self.select(list(MENU)[self.menu]))
        for entry in self.entries.values():
            entry.bind("<FocusIn>", lambda e: self.close_menu())
        r.protocol("WM_DELETE_WINDOW", self.close)
        try:
            c.drop_target_register("DND_Files")
            c.dnd_bind("<<DropEnter>>", lambda e: self.hover_files(True))
            c.dnd_bind("<<DropLeave>>", lambda e: self.hover_files(False))
            c.dnd_bind("<<Drop>>", lambda e: self.push(r.tk.splitlist(e.data)))
        except (AttributeError, tk.TclError):
            pass

    def current(self):
        return next((t for t in self.c.gettags("current") if t in self.commands), None)

    def press(self):
        tag = self.current()
        if tag:
            self.commands[tag]()

    def point(self, inside):
        tag = self.current()
        self.c.configure(cursor="hand2" if inside and tag != "menu:outside" else "")
        if inside and tag and tag[5:].isdigit() and tag.startswith("menu:") and self.menu != int(tag[5:]):
            self.menu = int(tag[5:])
            self.draw_menu()
        elif tag in self.hovers:
            shape, still, hover = self.hovers[tag]
            self.c.itemconfigure(shape, fill=self.color(hover if inside else still))

    def hover_files(self, over):
        self.dropping = over and not self.work
        self.page = "tool"
        self.draw()
        return "copy"

    def open_menu(self):
        if self.menu is not None:
            return self.close_menu()
        self.menu = list(MENU).index(self.last)

        def step(t):
            self.unfold = t
            if self.menu is not None:
                self.draw_menu() if t else self.draw()
        self.animate("menu", .13, step)

    def close_menu(self):
        if self.menu is not None:
            self.menu = None
            self.draw()

    def step_menu(self, by):
        if self.menu is not None:
            self.menu = (self.menu + by) % len(MENU)
            self.draw_menu()

    def say(self, text, trouble=False):
        self.status, self.trouble = text, trouble

    def select(self, name):
        self.close_menu()
        if name in MENU:
            self.last = name
        if name == self.tool and self.page == "tool":
            return
        self.tool, self.page = name, "tool"
        if not self.work:
            self.notes = {}
            self.say("")
        self.swipe()

    def about(self):
        self.close_menu()
        if self.page != "about":
            self.page = "about"
            self.swipe()

    def choose(self, key, value):
        self.pick[key] = value
        self.draw()

    def push(self, paths):
        self.dropping = False
        if self.work:
            return
        skipped = 0
        for path in map(Path, paths):
            for f in sorted(path.iterdir()) if path.is_dir() else [path]:
                if f.suffix.lower() not in KINDS:
                    skipped += not path.is_dir()
                elif f not in self.files:
                    self.files.append(f)
        self.page, self.notes = "tool", {}
        self.say("That file type isn't supported." if skipped == 1 else
                 f"{skipped} files skipped. Their type isn't supported." if skipped else "", bool(skipped))
        self.draw()

    def add(self):
        self.push(filedialog.askopenfilenames(parent=self.root, title="Add files", filetypes=[
            ("Documents and pictures", " ".join("*" + x for x in KINDS)), ("All files", "*.*")]))

    def add_folder(self):
        folder = filedialog.askdirectory(parent=self.root, title="Add every file in a folder")
        if folder:
            self.push([folder])

    def clear(self):
        if not self.work:
            self.files, self.notes, self.picked = [], {}, None
            self.say("")
            self.draw()

    def remove(self, i):
        if not self.work:
            self.notes.pop(self.files.pop(i), None)
            self.picked = None
            self.draw()

    def grab(self, i):
        self.picked = i
        self.dragging = None if self.work else i
        self.draw()

    def drag(self, event):
        if self.dragging is None:
            return
        row = int((event.y / self.zoom - self.row_y) // self.row_h) + self.top
        row = min(max(row, 0), len(self.files) - 1)
        if row != self.dragging:
            self.files.insert(row, self.files.pop(self.dragging))
            self.picked = self.dragging = row
            self.show_row(row)
            self.draw()

    def show_row(self, row):
        self.top = min(self.top, row) if row < self.top else max(self.top, row - self.fits + 1)

    def move(self, by):
        i = self.picked
        if i is not None and not self.work and 0 <= i + by < len(self.files):
            self.files.insert(i + by, self.files.pop(i))
            self.picked = i + by
            self.show_row(self.picked)
            self.draw()

    def scroll(self, by):
        if self.page == "tool" and len(self.files) > self.fits:
            self.top += by
            self.draw()

    def browse(self):
        folder = filedialog.askdirectory(parent=self.root, title="Save results to")
        if folder:
            self.folder = str(Path(folder))
            self.save_settings()
            self.draw()

    def open_folder(self):
        try:
            Path(self.folder).mkdir(parents=True, exist_ok=True)
        except OSError as e:
            self.say(f"Can't open that folder: {e.strerror}", True)
            return self.draw()
        self.open(self.folder)

    def open(self, target):
        try:
            os.startfile(target)
        except (AttributeError, OSError):
            self.say(f"Windows couldn't open {target}", True)
            self.draw()

    def close(self):
        if self.work:
            self.work[0].terminate()
        if self.root.state() == "normal":
            self.size = [round(self.root.winfo_width() / self.zoom), round(self.root.winfo_height() / self.zoom)]
        self.save_settings()
        self.root.destroy()

    def stop(self):
        process, pipe, files, _ = self.work
        process.terminate()
        pipe.close()
        self.work = None
        done = sum(1 for note in self.notes.values() if note == "")
        self.say(f"Stopped. {done} of {len(files)} finished.")
        self.draw()

    def run(self):
        if self.work or self.page != "tool":
            return
        o = dict(self.pick, folder=self.folder, pw=self.vars["pw"].get(), range=self.vars["range"].get())
        o["mode"] = TOOLS[self.tool][0] or o["split"]
        if o["mode"] == "Split: every N pages":
            o["range"] = o["range"].strip() or "1"
        elif "range" not in TOOLS[self.tool][1]:
            o["range"] = ""
        problem = ("Add a file first." if not self.files else
                   "Type a password first." if self.tool in ("Protect", "Unlock") and not o["pw"] else
                   "These tools need PDF files. Remove the others first."
                   if self.tool not in ("Convert to PDF", "Merge", "Protect")
                   and any(f.suffix.lower() != ".pdf" for f in self.files) else "")
        if problem:
            self.say(problem, True)
            return self.draw()
        if self.tool == "Fill forms":
            o["data"] = filedialog.askopenfilename(parent=self.root, title="Excel file with the answers",
                                                   filetypes=[("Excel", "*.xlsx")])
            if not o["data"]:
                return
        import pdftoolbox_job
        mine, theirs = Pipe(False)
        process = Process(target=pdftoolbox_job.start, args=(theirs, list(self.files), o), daemon=True)
        process.start()
        theirs.close()
        together = o["mode"] in ("Merge", "Merge and protect", "Fill forms from Excel", "Form data to Excel")
        self.work, self.notes = (process, mine, list(self.files), together), {}
        self.say("Working on it")
        self.draw()
        self.root.after(80, self.poll)

    def poll(self):
        if not self.work:
            return  # stopped
        process, pipe, files, _ = self.work
        alive, news = process.is_alive(), False
        try:
            while pipe.poll():
                i, error = pipe.recv()
                news = True
                for f in files if i is None else files[i:i + 1]:
                    self.notes[f] = error
        except (EOFError, OSError):
            alive = False
        if alive and len(self.notes) < len(files):
            if news:
                self.say(f"{len(self.notes)} of {len(files)} finished")
                self.draw()
            return self.root.after(80, self.poll)
        for f in files:
            self.notes.setdefault(f, "stopped unexpectedly")
        pipe.close()
        self.work = None
        failed = sum(1 for note in self.notes.values() if note)
        self.say("That didn't work. The reason is next to the file." if failed == len(files) == 1 else
                 f"{failed} of {len(files)} didn't work. The reason is next to each file."
                 if failed else "Finished. Your files are in the folder above.", bool(failed))
        self.draw()


if __name__ == "__main__":
    window = App()
    if sys.argv[1:]:  # files passed by "Open with"
        window.push(sys.argv[1:])
    window.root.mainloop()

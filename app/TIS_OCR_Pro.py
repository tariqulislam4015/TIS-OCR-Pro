# -*- coding: utf-8 -*-
"""
TIS OCR Pro  -  Offline Bangla / English OCR
Developed by: তারিকুল ইসলাম (সুমন)  |  TIS Academy
"""
import os
import sys
import json
import math
import time
import queue
import threading
import webbrowser
import subprocess
import multiprocessing
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import ocr_engine as eng
import pdf_tools as pt

HAVE_DND = False  # set at runtime if the tkdnd extension loads
DND_FILES = "DND_Files"
LOG_DIR = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "TIS_OCR_Pro")


def log_error(where):
    import traceback
    try:
        os.makedirs(LOG_DIR, exist_ok=True)
        with open(os.path.join(LOG_DIR, "error.log"), "a", encoding="utf-8") as f:
            f.write(f"\n[{time.ctime()}] {where}\n{traceback.format_exc()}")
    except Exception:
        pass


def enable_dnd(root):
    """Load tkdnd into an ordinary Tk root; never fatal."""
    global HAVE_DND
    try:
        from tkinterdnd2 import TkinterDnD
        TkinterDnD._require(root)
        HAVE_DND = hasattr(tk.Listbox, "drop_target_register")
    except Exception:
        log_error("drag&drop unavailable")
        HAVE_DND = False

APP_NAME = "TIS OCR Pro"
VERSION = "3.0"
RES = getattr(sys, "_MEIPASS", os.path.dirname(os.path.abspath(__file__)))
ASSETS = os.path.join(RES, "assets")
SUPPORTED = (".pdf",) + tuple(eng.IMAGE_EXT) + tuple(pt.OFFICE_EXT)
SETTINGS = os.path.join(os.environ.get("APPDATA", os.path.expanduser("~")), "TIS_OCR_Pro", "settings.json")

BN = "Nirmala UI" if os.name == "nt" else "Noto Sans Bengali"
EN = "Segoe UI" if os.name == "nt" else "DejaVu Sans"

# colours
G_DARK, G_DEEP, G_MAIN, G_LIGHT = "#06261a", "#0b3d2a", "#12a05c", "#e8f5ee"
GOLD, WHITE, BG, CARD, TXT, MUTED = "#ffd54f", "#ffffff", "#f2f6f4", "#ffffff", "#1d2b24", "#6b7c74"

PROFILE = {
    "name": "তারিকুল ইসলাম (সুমন)",
    "degree": "______Msc Mathematics______",
    "channel": "TIS Academy",
    "links": [
        ("yt", "https://www.youtube.com/@tis.academy24", "#ff4d6d"),
        ("fb", "https://www.facebook.com/tariqul.islam.422531/", "#5aa2ff"),
        ("wa", "https://wa.me/8801755489719", "#4ee08a"),
        ("gh", "https://github.com/tariqulislam4015", "#c9d1d9"),
    ],
}


def asset(name):
    return os.path.join(ASSETS, name)


def mix(c1, c2, t):
    """Blend two hex colours (t=0 -> c1, t=1 -> c2)."""
    t = max(0.0, min(1.0, t))
    a = [int(c1[i:i + 2], 16) for i in (1, 3, 5)]
    b = [int(c2[i:i + 2], 16) for i in (1, 3, 5)]
    return "#%02x%02x%02x" % tuple(int(x + (y - x) * t) for x, y in zip(a, b))


def ease(t):
    t = max(0.0, min(1.0, t))
    return 1 - (1 - t) ** 3


# =========================================================================== #
#  Animated profile side-bar
# =========================================================================== #
class ProfilePanel(tk.Canvas):
    W, H = 350, 760

    def __init__(self, master):
        super().__init__(master, width=self.W, highlightthickness=0, bg=G_DEEP)
        self.imgs = {}
        for k in ("logo_64", "logo_48", "profile", "tis_academy", "yt", "fb", "wa", "gh",
                  "yt_big", "fb_big", "wa_big", "gh_big"):
            try:
                self.imgs[k] = tk.PhotoImage(file=asset(k + ".png"))
            except Exception:
                self.imgs[k] = None
        self.t0 = time.time()
        self.items = {}
        self.link_rows = []
        self.bind("<Configure>", lambda e: self._layout())
        self._built = False

    # ------------------------------------------------------------------ draw
    def _gradient(self, h):
        self.delete("grad")
        steps = 60
        for i in range(steps):
            y0 = h * i / steps
            y1 = h * (i + 1) / steps + 1
            self.create_rectangle(0, y0, self.W, y1, outline="", fill=mix(G_DEEP, G_DARK, i / steps), tags="grad")
        self.tag_lower("grad")

    def _layout(self):
        h = max(self.winfo_height(), 600)
        self._gradient(h)
        if self._built:
            self.coords(self.items["footer"], self.W / 2, h - 18)
            return
        self._built = True
        cx = self.W / 2
        I = self.items

        # app brand
        if self.imgs["logo_48"]:
            I["logo"] = self.create_image(28, 34, image=self.imgs["logo_48"], anchor="w")
        I["app"] = self.create_text(86, 24, text=APP_NAME, fill=WHITE, anchor="w", font=(EN, 17, "bold"))
        I["tag"] = self.create_text(87, 48, text="Bangla • English • Offline OCR", fill="#9fd8b8",
                                    anchor="w", font=(EN, 9))
        I["sep"] = self.create_line(24, 76, self.W - 24, 76, fill="#1f5c42")

        # photo + animated rings
        self.pcx, self.pcy, self.pr = cx, 205, 85
        I["glow"] = self.create_oval(0, 0, 0, 0, outline=G_MAIN, width=2)
        I["glow2"] = self.create_oval(0, 0, 0, 0, outline="#0f6b45", width=1)
        I["arc1"] = self.create_arc(0, 0, 0, 0, style="arc", outline=GOLD, width=4, extent=70)
        I["arc2"] = self.create_arc(0, 0, 0, 0, style="arc", outline=G_MAIN, width=4, extent=110)
        I["arc3"] = self.create_arc(0, 0, 0, 0, style="arc", outline="#7ee2a8", width=2, extent=40)
        if self.imgs["profile"]:
            I["photo"] = self.create_image(cx, self.pcy, image=self.imgs["profile"])
            self.tag_bind(I["photo"], "<Button-1>", lambda e: webbrowser.open(PROFILE["links"][0][1]))
            self.tag_bind(I["photo"], "<Enter>", lambda e: self.config(cursor="hand2"))
            self.tag_bind(I["photo"], "<Leave>", lambda e: self.config(cursor=""))

        # headline + bottom line
        I["name"] = self.create_text(cx, 330, text=PROFILE["name"], fill=G_DEEP, font=(BN, 18, "bold"))
        I["degree"] = self.create_text(cx, 364, text=PROFILE["degree"], fill=G_DEEP, font=(EN, 11, "bold"))

        # channel
        y = 410
        I["ch_bg"] = self.create_rectangle(40, y - 22, self.W - 40, y + 22, outline="#1f5c42", fill="#0a3424", width=1)
        if self.imgs["tis_academy"]:
            I["ch_logo"] = self.create_image(52, y, image=self.imgs["tis_academy"], anchor="w")
            # scale 64px logo down visually: subsample by 2 -> 32px
            self.imgs["tis_small"] = self.imgs["tis_academy"].subsample(2, 2)
            self.itemconfig(I["ch_logo"], image=self.imgs["tis_small"])
        I["ch_txt"] = self.create_text(94, y - 7, text=PROFILE["channel"], fill=WHITE, anchor="w", font=(EN, 12, "bold"))
        I["ch_sub"] = self.create_text(94, y + 10, text="YouTube Channel", fill="#9fd8b8", anchor="w", font=(EN, 8))
        for k in ("ch_bg", "ch_logo", "ch_txt", "ch_sub"):
            if k in I:
                self.tag_bind(I[k], "<Button-1>", lambda e: webbrowser.open(PROFILE["links"][0][1]))
                self.tag_bind(I[k], "<Enter>", lambda e: self.config(cursor="hand2"))
                self.tag_bind(I[k], "<Leave>", lambda e: self.config(cursor=""))

        # links
        y0 = 472
        for i, (key, url, colour) in enumerate(PROFILE["links"]):
            yy = y0 + i * 46
            bg = self.create_rectangle(-400, yy - 19, -400 + self.W - 36, yy + 19, outline="", fill="#0a3424")
            ic = self.create_image(-400, yy, image=self.imgs[key]) if self.imgs[key] else None
            tx = self.create_text(-400, yy, text=url.replace("https://", ""), anchor="w",
                                  fill="#dfeee6", font=(EN, 9))
            row = dict(bg=bg, ic=ic, tx=tx, y=yy, url=url, colour=colour, key=key, hover=False)
            self.link_rows.append(row)
            for it in (bg, ic, tx):
                if it is None:
                    continue
                self.tag_bind(it, "<Enter>", lambda e, r=row: self._hover(r, True))
                self.tag_bind(it, "<Leave>", lambda e, r=row: self._hover(r, False))
                self.tag_bind(it, "<Button-1>", lambda e, u=url: webbrowser.open(u))

        I["footer"] = self.create_text(cx, h - 18, text=f"v{VERSION}  •  © 2026 TIS Academy",
                                       fill="#5f9c7f", font=(EN, 8))
        self._tick()

    def _hover(self, row, on):
        row["hover"] = on
        self.config(cursor="hand2" if on else "")
        self.itemconfig(row["tx"], fill=row["colour"] if on else "#dfeee6",
                        font=(EN, 9, "underline") if on else (EN, 9))
        self.itemconfig(row["bg"], fill="#0f4a33" if on else "#0a3424")
        if row["ic"]:
            big = self.imgs.get(row["key"] + "_big")
            self.itemconfig(row["ic"], image=big if on and big else self.imgs[row["key"]])

    # ------------------------------------------------------------- animation
    def _tick(self):
        t = time.time() - self.t0
        I = self.items
        cx, cy, r = self.pcx, self.pcy + 3 * math.sin(t * 1.6), self.pr

        # photo float + rotating rings + breathing glow
        if "photo" in I:
            self.coords(I["photo"], cx, cy)
        g = r + 14 + 4 * math.sin(t * 2.2)
        self.coords(I["glow"], cx - g, cy - g, cx + g, cy + g)
        self.itemconfig(I["glow"], outline=mix("#0b3d2a", G_MAIN, 0.5 + 0.5 * math.sin(t * 2.2)))
        g2 = r + 22 + 3 * math.sin(t * 1.3 + 1)
        self.coords(I["glow2"], cx - g2, cy - g2, cx + g2, cy + g2)
        for k, rr, sp, off in (("arc1", r + 7, 90, 0), ("arc2", r + 7, 90, 180), ("arc3", r + 14, -60, 90)):
            self.coords(I[k], cx - rr, cy - rr, cx + rr, cy + rr)
            self.itemconfig(I[k], start=(t * sp + off) % 360)

        # name & degree: fade + slide up
        a = ease((t - 0.3) / 0.9)
        self.coords(I["name"], cx, 330 + 18 * (1 - a))
        shimmer = 0.5 + 0.5 * math.sin(t * 1.2)
        self.itemconfig(I["name"], fill=mix(G_DEEP, mix(WHITE, "#fff3c4", shimmer * 0.6), a))
        b = ease((t - 0.8) / 0.9)
        self.coords(I["degree"], cx, 364 + 14 * (1 - b))
        self.itemconfig(I["degree"], fill=mix(G_DEEP, GOLD, b))

        # links: staggered slide-in, then gentle icon bob
        for i, row in enumerate(self.link_rows):
            p = ease((t - 1.3 - i * 0.18) / 0.7)
            x = 18 + (1 - p) * -380
            yy = row["y"]
            self.coords(row["bg"], x, yy - 19, x + self.W - 36, yy + 19)
            bob = 0 if row["hover"] else 2 * math.sin(t * 2.5 + i)
            if row["ic"]:
                self.coords(row["ic"], x + 24, yy + bob)
            self.coords(row["tx"], x + 48, yy)

        self.after(40, self._tick)


# =========================================================================== #
#  Main application
# =========================================================================== #
class App(tk.Tk):
    def __init__(self):
        super().__init__()
        self.report_callback_exception = self._tk_error
        enable_dnd(self)
        self.title(f"{APP_NAME}  —  বাংলা ও English অফলাইন OCR")
        self.geometry("1200x800")
        self.minsize(1100, 740)
        self.configure(bg=BG)
        try:
            if os.name == "nt":
                self.iconbitmap(asset("app.ico"))
            self._icon = tk.PhotoImage(file=asset("logo_64.png"))
            self.iconphoto(True, self._icon)
        except Exception:
            pass

        self.files, self.q = [], queue.Queue()
        self.cancel_flag, self.last_out = False, None
        s = self._load()
        self.mode = tk.StringVar(value=s.get("mode", "BV+EV"))
        self.quality = tk.StringVar(value=s.get("quality", "fast"))
        self.enhance = tk.BooleanVar(value=s.get("enhance", False))
        self.rotate = tk.BooleanVar(value=s.get("rotate", True))
        self.native = tk.BooleanVar(value=s.get("native", False))
        self.o_pdf = tk.BooleanVar(value=s.get("o_pdf", True))
        self.o_docx = tk.BooleanVar(value=s.get("o_docx", True))
        self.o_txt = tk.BooleanVar(value=s.get("o_txt", True))
        self.open_after = tk.BooleanVar(value=s.get("open_after", True))
        self.outdir = tk.StringVar(value=s.get("outdir", ""))
        self.pages = tk.StringVar(value="")

        self._styles()
        ProfilePanel(self).pack(side="left", fill="y")
        self.log_error = log_error
        self.dnd_ok = HAVE_DND
        main = tk.Frame(self, bg=BG)
        main.pack(side="left", fill="both", expand=True)
        self._header(main)
        self.content = tk.Frame(main, bg=BG)
        self.content.pack(fill="both", expand=True)
        self.ocr_view = tk.Frame(self.content, bg=BG)
        self._build(self.ocr_view)
        self.tools_view = None
        self.show_tab(s.get("tab", "ocr"))
        self.protocol("WM_DELETE_WINDOW", self._close)
        self.after(100, self._poll)
        self.after(400, self._check_engine)

    def _tk_error(self, exc, val, tb):
        import traceback
        log_error("UI callback error: " + "".join(traceback.format_exception(exc, val, tb)))

    # ----------------------------------------------------------- settings
    def _load(self):
        try:
            with open(SETTINGS, encoding="utf-8") as f:
                return json.load(f)
        except Exception:
            return {}

    def _close(self):
        try:
            os.makedirs(os.path.dirname(SETTINGS), exist_ok=True)
            d = {k: getattr(self, k).get() for k in ("mode", "quality", "enhance", "rotate", "native",
                                                      "o_pdf", "o_docx", "o_txt", "open_after", "outdir")}
            d["tab"] = getattr(self, "cur_tab", "ocr")
            with open(SETTINGS, "w", encoding="utf-8") as f:
                json.dump(d, f, ensure_ascii=False, indent=1)
        except Exception:
            pass
        self.cancel_flag = True
        self.destroy()

    # ---------------------------------------------------------------- UI
    def _styles(self):
        st = ttk.Style(self)
        st.theme_use("clam")
        st.configure(".", font=(BN, 10), background=CARD, foreground=TXT)
        st.configure("TCheckbutton", background=CARD)
        st.configure("TRadiobutton", background=CARD)
        st.map("TCheckbutton", background=[("active", CARD)])
        st.map("TRadiobutton", background=[("active", CARD)])
        st.configure("TEntry", fieldbackground="#fbfdfc", bordercolor="#cfe3d8", padding=5)
        st.configure("G.Horizontal.TProgressbar", troughcolor="#e3eee8", background=G_MAIN,
                     bordercolor="#e3eee8", lightcolor=G_MAIN, darkcolor=G_MAIN, thickness=14)

    def card(self, parent, title, step):
        outer = tk.Frame(parent, bg=BG)
        outer.pack(fill="x", padx=18, pady=7)
        box = tk.Frame(outer, bg=CARD, highlightthickness=1, highlightbackground="#dbe8e1")
        box.pack(fill="x")
        hd = tk.Frame(box, bg=CARD)
        hd.pack(fill="x", padx=14, pady=(10, 4))
        tk.Label(hd, text=step, bg=G_MAIN, fg=WHITE, font=(EN, 9, "bold"), width=3).pack(side="left")
        tk.Label(hd, text="  " + title, bg=CARD, fg=TXT, font=(BN, 11, "bold")).pack(side="left")
        body = tk.Frame(box, bg=CARD)
        body.pack(fill="x", padx=14, pady=(2, 12))
        return body

    def btn(self, parent, text, cmd, kind="light", **kw):
        colors = {"light": ("#e8f5ee", G_DEEP, "#d3eddf"), "go": (G_MAIN, WHITE, "#0e8a4e"),
                  "stop": ("#fdecec", "#b3261e", "#f9d5d3")}[kind]
        b = tk.Label(parent, text=text, bg=colors[0], fg=colors[1], cursor="hand2",
                     font=(BN, kw.pop("size", 10), "bold"), padx=kw.pop("padx", 14), pady=kw.pop("pady", 6))
        b.enabled = True
        b.bind("<Enter>", lambda e: b.enabled and b.config(bg=colors[2]))
        b.bind("<Leave>", lambda e: b.config(bg=colors[0]))
        b.bind("<Button-1>", lambda e: b.enabled and cmd())
        b.colors = colors
        return b

    def set_enabled(self, b, on):
        b.enabled = on
        b.config(fg=b.colors[1] if on else "#a9b8b0")

    def _header(self, root):
        head = tk.Frame(root, bg=BG)
        head.pack(fill="x", padx=18, pady=(14, 4))
        self.tabs = {}
        for key, text in (("ocr", "  OCR  —  বাংলা ও English  "), ("tools", "  PDF টুলস  (৩০টি)  ")):
            lb = tk.Label(head, text=text, font=(BN, 13, "bold"), cursor="hand2", padx=6, pady=6)
            lb.pack(side="left", padx=(0, 8))
            lb.bind("<Button-1>", lambda e, k=key: self.show_tab(k))
            self.tabs[key] = lb
        tk.Label(head, text="ইন্টারনেট ছাড়াই  •  দ্রুত  •  নিরাপদ", bg=BG, fg=MUTED,
                 font=(BN, 9)).pack(side="right")

    def show_tab(self, key):
        if key == "tools" and self.tools_view is None:
            try:
                from gui_tools import ToolsView
                self.tools_view = ToolsView(self.content, self)
            except Exception:
                log_error("tools tab")
                messagebox.showerror(APP_NAME, "PDF টুলস খুলতে সমস্যা হয়েছে। Log: " + os.path.join(LOG_DIR, "error.log"))
                key = "ocr"
        self.cur_tab = key
        for k, lb in self.tabs.items():
            on = k == key
            lb.config(bg=G_MAIN if on else "#e3eee8", fg=WHITE if on else G_DEEP)
        self.ocr_view.pack_forget()
        if self.tools_view is not None:
            self.tools_view.pack_forget()
        (self.tools_view if key == "tools" else self.ocr_view).pack(fill="both", expand=True)

    def _build(self, root):

        # 1. files
        b = self.card(root, "ফাইল যোগ করুন  (PDF / ছবি / Word)" +
                      ("  —  এখানে drag & drop-ও করতে পারেন" if HAVE_DND else ""), "1")
        bar = tk.Frame(b, bg=CARD)
        bar.pack(fill="x")
        self.btn(bar, "＋ ফাইল", self.add_files).pack(side="left")
        self.btn(bar, "📁 ফোল্ডার", self.add_folder).pack(side="left", padx=6)
        self.btn(bar, "✕ মুছুন", self.clear_files).pack(side="left")
        self.count_lbl = tk.Label(bar, text="কোনো ফাইল নেই", bg=CARD, fg=MUTED, font=(BN, 9))
        self.count_lbl.pack(side="right")
        self.lst = tk.Listbox(b, height=4, font=(EN, 9), bd=0, highlightthickness=1,
                              highlightbackground="#dbe8e1", selectbackground=G_MAIN, activestyle="none")
        self.lst.pack(fill="x", pady=(8, 0))
        if HAVE_DND:
            try:
                for w in (self.lst, b):
                    w.drop_target_register(DND_FILES)
                    w.dnd_bind("<<Drop>>", self._drop)
            except Exception:
                log_error("dnd bind")

        # 2. mode
        b = self.card(root, "ভাষা মোড বাছাই করুন", "2")
        row = tk.Frame(b, bg=CARD)
        row.pack(fill="x")
        self.mode_tiles = {}
        for val, top, sub in (("BV", "BV", "শুধু বাংলা"), ("EV", "EV", "Only English"),
                              ("BV+EV", "BV+EV", "বাংলা + English একসাথে")):
            t = tk.Frame(row, bg=CARD, highlightthickness=2, cursor="hand2")
            t.pack(side="left", fill="x", expand=True, padx=(0, 10))
            l1 = tk.Label(t, text=top, font=(EN, 16, "bold"), cursor="hand2")
            l1.pack(pady=(8, 0))
            l2 = tk.Label(t, text=sub, font=(BN, 10), cursor="hand2")
            l2.pack(pady=(0, 8))
            for w in (t, l1, l2):
                w.bind("<Button-1>", lambda e, v=val: self._set_mode(v))
            self.mode_tiles[val] = (t, l1, l2)
        self._set_mode(self.mode.get())

        # 3. settings
        b = self.card(root, "সেটিংস ও আউটপুট", "3")
        g = tk.Frame(b, bg=CARD)
        g.pack(fill="x")
        tk.Label(g, text="মান:", bg=CARD, font=(BN, 10, "bold")).grid(row=0, column=0, sticky="w")
        ttk.Radiobutton(g, text="দ্রুত (300 DPI)", value="fast", variable=self.quality).grid(row=0, column=1, sticky="w", padx=6)
        ttk.Radiobutton(g, text="সর্বোচ্চ নির্ভুল (400 DPI)", value="best", variable=self.quality).grid(row=0, column=2, sticky="w", padx=6)
        tk.Label(g, text="পেজ:", bg=CARD, font=(BN, 10, "bold")).grid(row=0, column=3, sticky="e", padx=(20, 4))
        ttk.Entry(g, textvariable=self.pages, width=12).grid(row=0, column=4, sticky="w")
        tk.Label(g, text="(যেমন 1-5,8 — খালি = সব)", bg=CARD, fg=MUTED, font=(BN, 8)).grid(row=0, column=5, sticky="w", padx=4)

        ttk.Checkbutton(g, text="ঝাপসা স্ক্যান উন্নত করুন", variable=self.enhance).grid(row=1, column=1, sticky="w", padx=6, pady=4)
        ttk.Checkbutton(g, text="উল্টো/কাত পেজ নিজে ঠিক করুন", variable=self.rotate).grid(row=1, column=2, sticky="w", padx=6)
        ttk.Checkbutton(g, text="আগে থেকে text থাকা পেজ বাদ", variable=self.native).grid(row=1, column=3, columnspan=3, sticky="w", padx=(20, 0))

        tk.Label(g, text="আউটপুট:", bg=CARD, font=(BN, 10, "bold")).grid(row=2, column=0, sticky="w")
        ttk.Checkbutton(g, text="Searchable PDF", variable=self.o_pdf).grid(row=2, column=1, sticky="w", padx=6)
        ttk.Checkbutton(g, text="Word (.docx)", variable=self.o_docx).grid(row=2, column=2, sticky="w", padx=6)
        ttk.Checkbutton(g, text="Text (.txt)", variable=self.o_txt).grid(row=2, column=3, columnspan=3, sticky="w", padx=(20, 0))

        of = tk.Frame(b, bg=CARD)
        of.pack(fill="x", pady=(8, 0))
        tk.Label(of, text="সেভ ফোল্ডার:", bg=CARD, font=(BN, 10, "bold")).pack(side="left")
        ttk.Entry(of, textvariable=self.outdir).pack(side="left", fill="x", expand=True, padx=8)
        self.btn(of, "বাছাই", self.pick_out, pady=3).pack(side="left")
        ttk.Checkbutton(of, text="শেষে ফোল্ডার খুলুন", variable=self.open_after).pack(side="left", padx=(10, 0))
        tk.Label(b, text="সেভ ফোল্ডার খালি রাখলে মূল ফাইলের পাশেই সেভ হবে", bg=CARD, fg=MUTED,
                 font=(BN, 8)).pack(anchor="w", pady=(3, 0))

        # 4. run
        run = tk.Frame(root, bg=BG)
        run.pack(fill="x", padx=18, pady=(8, 4))
        self.go = self.btn(run, "▶  OCR শুরু করুন", self.start, "go", size=13, padx=22, pady=9)
        self.go.pack(side="left")
        self.stop = self.btn(run, "■ বাতিল", self.do_cancel, "stop", pady=9)
        self.stop.pack(side="left", padx=8)
        self.set_enabled(self.stop, False)
        self.openb = self.btn(run, "📂 আউটপুট", self.open_out, pady=9)
        self.openb.pack(side="left")
        right = tk.Frame(run, bg=BG)
        right.pack(side="left", fill="x", expand=True, padx=(14, 0))
        self.status = tk.Label(right, text="প্রস্তুত", bg=BG, fg=MUTED, font=(BN, 9), anchor="w")
        self.status.pack(fill="x")
        self.pb = ttk.Progressbar(right, style="G.Horizontal.TProgressbar", mode="determinate")
        self.pb.pack(fill="x", pady=(2, 0))

        lf = tk.Frame(root, bg=CARD, highlightthickness=1, highlightbackground="#dbe8e1")
        lf.pack(fill="both", expand=True, padx=18, pady=(6, 16))
        self.log = tk.Text(lf, height=6, font=(BN, 9), state="disabled", bd=0, bg=CARD, fg=TXT,
                           padx=10, pady=8, wrap="word")
        self.log.pack(fill="both", expand=True)
        self.log.tag_configure("ok", foreground="#0e8a4e")
        self.log.tag_configure("err", foreground="#b3261e")
        self.log.tag_configure("dim", foreground=MUTED)

    def _set_mode(self, v):
        self.mode.set(v)
        for k, (t, l1, l2) in self.mode_tiles.items():
            on = k == v
            bg = G_LIGHT if on else CARD
            t.config(bg=bg, highlightbackground=G_MAIN if on else "#dbe8e1", highlightcolor=G_MAIN if on else "#dbe8e1")
            l1.config(bg=bg, fg=G_MAIN if on else TXT)
            l2.config(bg=bg, fg=G_DEEP if on else MUTED)

    # ----------------------------------------------------------- actions
    def _check_engine(self):
        t = eng.find_tesseract()
        if not t:
            self.say("⚠ OCR ইঞ্জিন (Tesseract) পাওয়া যায়নি। প্যাকেজটি সম্পূর্ণ কপি হয়েছে কিনা দেখুন।", "err")
            return
        langs = eng.available_langs(t, eng.find_tessdata(t))
        yes = lambda k: "✔" if k in langs else "✖"
        self.say(f"OCR ইঞ্জিন প্রস্তুত   বাংলা {yes('ben')}   English {yes('eng')}   অটো-রোটেশন {yes('osd')}"
                 f"   CPU core: {os.cpu_count()}", "ok")

    def _drop(self, e):
        paths = self.tk.splitlist(e.data)
        out = []
        for p in paths:
            if os.path.isdir(p):
                out += [os.path.join(p, f) for f in sorted(os.listdir(p)) if f.lower().endswith(SUPPORTED)]
            elif p.lower().endswith(SUPPORTED):
                out.append(p)
        self._add(out)

    def add_files(self):
        fs = filedialog.askopenfilenames(title="PDF বা ছবি বাছাই করুন",
                                         filetypes=[("PDF / Image", " ".join("*" + e for e in SUPPORTED)), ("All", "*.*")])
        self._add(fs)

    def add_folder(self):
        d = filedialog.askdirectory()
        if d:
            self._add([os.path.join(d, f) for f in sorted(os.listdir(d)) if f.lower().endswith(SUPPORTED)])

    def _add(self, fs):
        for f in fs:
            f = os.path.normpath(f)
            if f not in self.files:
                self.files.append(f)
                self.lst.insert("end", "  " + f)
        self.count_lbl.config(text=f"{len(self.files)} টি ফাইল" if self.files else "কোনো ফাইল নেই")

    def clear_files(self):
        self.files.clear()
        self.lst.delete(0, "end")
        self.count_lbl.config(text="কোনো ফাইল নেই")

    def pick_out(self):
        d = filedialog.askdirectory()
        if d:
            self.outdir.set(d)

    def open_out(self):
        d = self.last_out or self.outdir.get().strip()
        if d and os.path.isdir(d):
            if os.name == "nt":
                os.startfile(d)
            else:
                subprocess.Popen(["xdg-open", d])

    def say(self, msg, tag=None):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n", tag)
        self.log.see("end")
        self.log.configure(state="disabled")

    def do_cancel(self):
        self.cancel_flag = True
        self.status.config(text="বাতিল করা হচ্ছে...")

    def start(self):
        if not self.files:
            messagebox.showwarning(APP_NAME, "আগে অন্তত একটি PDF বা ছবি যোগ করুন।")
            return
        outs = tuple(k for k, v in (("pdf", self.o_pdf), ("txt", self.o_txt), ("docx", self.o_docx)) if v.get())
        if not outs:
            messagebox.showwarning(APP_NAME, "অন্তত একটি আউটপুট টাইপ বাছাই করুন।")
            return
        self.cancel_flag = False
        self.set_enabled(self.go, False)
        self.set_enabled(self.stop, True)
        cfg = dict(mode=self.mode.get(), dpi=400 if self.quality.get() == "best" else 300,
                   enhance=self.enhance.get(), use_native=self.native.get(), outputs=outs,
                   auto_rotate=self.rotate.get(), pages=self.pages.get())
        threading.Thread(target=self._run, args=(list(self.files), cfg, self.outdir.get().strip()),
                         daemon=True).start()

    def _run(self, files, cfg, outdir):
        t_all, ok = time.time(), 0
        for k, f in enumerate(files, 1):
            if self.cancel_flag:
                break
            self.q.put(("log", f"[{k}/{len(files)}] {os.path.basename(f)}   মোড: {cfg['mode']}", "dim"))
            out = outdir or os.path.dirname(f)
            t0 = time.time()
            if f.lower().endswith(pt.OFFICE_EXT):  # Word/Excel/PPT: already text -> just make PDF
                try:
                    pdf, how = pt.office_to_pdf_one(f, pt.unique_path(out, pt.stem(f) + ".pdf"))
                    ok += 1
                    self.last_out = out
                    self.q.put(("log", f"   ✔ PDF তৈরি ({how})  •  {time.time() - t0:.1f} সেকেন্ড", "ok"))
                    self.q.put(("log", "      → " + pdf, "dim"))
                except Exception as e:
                    self.q.put(("log", f"   ✖ সমস্যা: {e}", "err"))
                continue
            try:
                r = eng.run_ocr(f, out, cancel=lambda: self.cancel_flag,
                                progress=lambda d, n, m, k=k: self.q.put(("prog", d, n, f"ফাইল {k}/{len(files)}  —  {m}")),
                                **cfg)
                ok += 1
                self.last_out = out
                self.q.put(("log", f"   ✔ {r['pages']} পেজ  •  {r['words']} শব্দ  •  নির্ভুলতা {r['confidence']:.1f}%"
                                   f"  •  {time.time() - t0:.1f} সেকেন্ড", "ok"))
                for p in r["files"]:
                    self.q.put(("log", "      → " + p, "dim"))
            except Exception as e:
                self.q.put(("log", f"   ✖ সমস্যা: {e}", "err"))
        self.q.put(("done", ok, len(files), time.time() - t_all))

    def _poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "log":
                    self.say(m[1], m[2])
                elif m[0] == "prog":
                    _, d, n, msg = m
                    self.pb.configure(maximum=max(n, 1), value=d)
                    self.status.config(text=msg)
                elif m[0] == "done":
                    _, ok, n, t = m
                    self.say(f"■ শেষ: {ok}/{n} ফাইল সফল  •  মোট সময় {t:.1f} সেকেন্ড\n", "ok" if ok == n else "err")
                    self.status.config(text=f"সম্পন্ন — {ok}/{n} ফাইল")
                    self.set_enabled(self.go, True)
                    self.set_enabled(self.stop, False)
                    if ok and self.open_after.get():
                        self.open_out()
        except queue.Empty:
            pass
        self.after(100, self._poll)


def main():
    if "--selftest" in sys.argv:  # used by BUILD_PACKAGE.bat to check the finished package
        i = sys.argv.index("--selftest")
        d = sys.argv[i + 1] if len(sys.argv) > i + 1 else os.path.join(LOG_DIR, "selftest")
        try:
            pt.selftest(d)
        except Exception:
            import traceback
            os.makedirs(d, exist_ok=True)
            with open(os.path.join(d, "selftest_report.txt"), "w", encoding="utf-8") as f:
                f.write("SELFTEST CRASHED\n" + traceback.format_exc())
        return
    files = [a for a in sys.argv[1:] if a.lower().endswith(SUPPORTED)]
    try:
        app = App()
        if files:
            app._add(files)
        app.mainloop()
    except Exception:
        log_error("startup")
        try:
            import traceback
            r = tk.Tk()
            r.withdraw()
            messagebox.showerror(APP_NAME, "চালু করতে সমস্যা হয়েছে:\n\n" + traceback.format_exc()[-1500:] +
                                 "\n\nLog: " + os.path.join(LOG_DIR, "error.log"))
        except Exception:
            pass


if __name__ == "__main__":
    multiprocessing.freeze_support()
    main()

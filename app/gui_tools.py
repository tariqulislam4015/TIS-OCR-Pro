# -*- coding: utf-8 -*-
"""'PDF টুলস' tab of TIS OCR Pro: tool list on the left, generated form on the right."""
import os
import time
import queue
import threading
import subprocess
import tkinter as tk
from tkinter import ttk, filedialog, messagebox

import pdf_tools as pt

BN = "Nirmala UI" if os.name == "nt" else "Noto Sans Bengali"
EN = "Segoe UI" if os.name == "nt" else "DejaVu Sans"
SYM = "Segoe UI Symbol" if os.name == "nt" else "DejaVu Sans"
G_DEEP, G_MAIN, G_LIGHT = "#0b3d2a", "#12a05c", "#e8f5ee"
WHITE, BG, CARD, TXT, MUTED, LINE = "#ffffff", "#f2f6f4", "#ffffff", "#1d2b24", "#6b7c74", "#dbe8e1"


class ToolsView(tk.Frame):
    def __init__(self, master, app):
        super().__init__(master, bg=BG)
        self.app = app
        self.q = queue.Queue()
        self.files = []
        self.tool = None
        self.vars = {}
        self.rows = {}
        self.running = False
        self.last_out = None

        body = tk.Frame(self, bg=BG)
        body.pack(fill="both", expand=True, padx=18, pady=(4, 14))
        self._build_list(body)
        self.right = tk.Frame(body, bg=CARD, highlightthickness=1, highlightbackground=LINE)
        self.right.pack(side="left", fill="both", expand=True, padx=(10, 0))
        self.select(pt.TOOLS[0]["id"])
        self.after(120, self._poll)

    # ------------------------------------------------------------ tool list
    def _build_list(self, parent):
        box = tk.Frame(parent, bg=CARD, highlightthickness=1, highlightbackground=LINE, width=250)
        box.pack(side="left", fill="y")
        box.pack_propagate(False)
        cv = tk.Canvas(box, bg=CARD, highlightthickness=0, width=232)
        sb = ttk.Scrollbar(box, orient="vertical", command=cv.yview)
        inner = tk.Frame(cv, bg=CARD)
        inner.bind("<Configure>", lambda e: cv.configure(scrollregion=cv.bbox("all")))
        cv.create_window(0, 0, window=inner, anchor="nw", width=232)
        cv.configure(yscrollcommand=sb.set)
        cv.pack(side="left", fill="both", expand=True)
        sb.pack(side="right", fill="y")

        def wheel(e):
            cv.yview_scroll(int(-e.delta / 120) if e.delta else 0, "units")
        cv.bind("<Enter>", lambda e: cv.bind_all("<MouseWheel>", wheel))
        cv.bind("<Leave>", lambda e: cv.unbind_all("<MouseWheel>"))

        self.items = {}
        cat = None
        for t in pt.TOOLS:
            if t["cat"] != cat:
                cat = t["cat"]
                tk.Label(inner, text=cat, bg=CARD, fg=MUTED, font=(BN, 9, "bold"),
                         anchor="w").pack(fill="x", padx=12, pady=(10, 2))
            row = tk.Frame(inner, bg=CARD, cursor="hand2")
            row.pack(fill="x", padx=6, pady=1)
            ic = tk.Label(row, text=t["icon"], bg=t["color"], fg=WHITE, width=2, font=(SYM, 11, "bold"))
            ic.pack(side="left", padx=(6, 8), pady=4)
            nm = tk.Label(row, text=t["name"], bg=CARD, fg=TXT, font=(BN, 10), anchor="w")
            nm.pack(side="left", fill="x", expand=True)
            for w in (row, ic, nm):
                w.bind("<Button-1>", lambda e, i=t["id"]: self.select(i))
                w.bind("<Enter>", lambda e, i=t["id"]: self._hl(i, True))
                w.bind("<Leave>", lambda e, i=t["id"]: self._hl(i, False))
            self.items[t["id"]] = (row, nm)

    def _hl(self, tid, on):
        row, nm = self.items[tid]
        sel = self.tool and self.tool["id"] == tid
        bg = G_LIGHT if (on or sel) else CARD
        row.config(bg=bg)
        nm.config(bg=bg, fg=G_DEEP if sel else TXT, font=(BN, 10, "bold") if sel else (BN, 10))

    # ------------------------------------------------------------ right form
    def select(self, tid):
        if self.running:
            return
        prev = self.tool
        self.tool = pt.TOOL_BY_ID[tid]
        if prev:
            self._hl(prev["id"], False)
        self._hl(tid, False)
        keep = [f for f in self.files if f.lower().endswith(tuple(self.tool["inputs"]))]
        self.files = keep
        for w in self.right.winfo_children():
            w.destroy()
        self._build_form()

    def _build_form(self):
        t, R = self.tool, self.right
        head = tk.Frame(R, bg=CARD)
        head.pack(fill="x", padx=16, pady=(14, 2))
        tk.Label(head, text=t["icon"], bg=t["color"], fg=WHITE, width=2, font=(SYM, 16, "bold")).pack(side="left")
        tt = tk.Frame(head, bg=CARD)
        tt.pack(side="left", padx=10)
        tk.Label(tt, text=t["name"], bg=CARD, fg=G_DEEP, font=(BN, 14, "bold"), anchor="w").pack(anchor="w")
        tk.Label(tt, text=t["desc"], bg=CARD, fg=MUTED, font=(BN, 9), anchor="w").pack(anchor="w")

        # files
        ff = tk.Frame(R, bg=CARD)
        ff.pack(fill="x", padx=16, pady=(10, 0))
        bar = tk.Frame(ff, bg=CARD)
        bar.pack(fill="x")
        b = self.app.btn
        b(bar, "＋ ফাইল", self.add_files, pady=3).pack(side="left")
        b(bar, "▲", lambda: self.move(-1), pady=3, padx=8).pack(side="left", padx=(6, 0))
        b(bar, "▼", lambda: self.move(1), pady=3, padx=8).pack(side="left", padx=(4, 0))
        b(bar, "✕ সরান", self.remove, pady=3).pack(side="left", padx=4)
        b(bar, "সব মুছুন", self.clear, pady=3).pack(side="left")
        exts = " ".join(e.lstrip(".").upper() for e in t["inputs"][:9])
        self.cnt = tk.Label(bar, text=exts, bg=CARD, fg=MUTED, font=(EN, 8))
        self.cnt.pack(side="right")
        self.lst = tk.Listbox(ff, height=4, font=(EN, 9), bd=0, highlightthickness=1, highlightbackground=LINE,
                              selectbackground=G_MAIN, activestyle="none", selectmode="extended")
        self.lst.pack(fill="x", pady=(6, 0))
        for f in self.files:
            self.lst.insert("end", "  " + f)
        if getattr(self.app, "dnd_ok", False):
            try:
                self.lst.drop_target_register("DND_Files")
                self.lst.dnd_bind("<<Drop>>", self._drop)
            except Exception:
                pass
        self._count()

        # options (2 per row)
        self.vars = {}
        if t["fields"]:
            of = tk.Frame(R, bg=CARD)
            of.pack(fill="x", padx=16, pady=(10, 0))
            col = 0
            r = 0
            hints = []
            for key, label, typ, default, extra in t["fields"]:
                if typ == "check":
                    v = tk.BooleanVar(value=bool(default))
                    ttk.Checkbutton(of, text=label, variable=v).grid(row=r, column=col * 2, columnspan=2,
                                                                     sticky="w", padx=(0, 14), pady=3)
                else:
                    tk.Label(of, text=label + ":", bg=CARD, fg=TXT, font=(BN, 9, "bold")).grid(
                        row=r, column=col * 2, sticky="w", padx=(0, 6), pady=3)
                    cell = tk.Frame(of, bg=CARD)
                    cell.grid(row=r, column=col * 2 + 1, sticky="we", padx=(0, 14), pady=3)
                    v = tk.StringVar(value=str(default))
                    if typ == "choice":
                        ttk.Combobox(cell, textvariable=v, values=extra, state="readonly", width=14,
                                     font=(BN, 9)).pack(side="left", fill="x", expand=True)
                    elif typ == "image":
                        ttk.Entry(cell, textvariable=v, width=10).pack(side="left", fill="x", expand=True)
                        self.app.btn(cell, "…", lambda vv=v: self._pick_image(vv), pady=1, padx=6).pack(side="left", padx=2)
                    else:
                        ttk.Entry(cell, textvariable=v, width=14, show="•" if typ == "password" else "",
                                  font=(BN, 9)).pack(side="left", fill="x", expand=True)
                    if extra and typ == "text":
                        hints.append(f"{label}: {extra}")
                self.vars[key] = (v, typ)
                col += 1
                if col == 2:
                    col, r = 0, r + 1
            of.grid_columnconfigure(1, weight=1, uniform="cell", minsize=150)
            of.grid_columnconfigure(3, weight=1, uniform="cell", minsize=150)
            if hints:
                tk.Label(R, text="টিপস — " + "   •   ".join(hints), bg=CARD, fg=MUTED, font=(BN, 8),
                         anchor="w", justify="left", wraplength=520).pack(fill="x", padx=16, pady=(2, 0))

        # output folder
        od = tk.Frame(R, bg=CARD)
        od.pack(fill="x", padx=16, pady=(10, 0))
        tk.Label(od, text="সেভ ফোল্ডার:", bg=CARD, font=(BN, 9, "bold")).pack(side="left")
        ttk.Entry(od, textvariable=self.app.outdir).pack(side="left", fill="x", expand=True, padx=6)
        self.app.btn(od, "বাছাই", self.app.pick_out, pady=2).pack(side="left")
        tk.Label(R, text="খালি রাখলে মূল ফাইলের পাশেই সেভ হবে", bg=CARD, fg=MUTED,
                 font=(BN, 8)).pack(anchor="w", padx=16)

        # run
        rr = tk.Frame(R, bg=CARD)
        rr.pack(fill="x", padx=16, pady=(10, 4))
        self.go = self.app.btn(rr, "▶  চালু করুন", self.start, "go", size=12, padx=20, pady=7)
        self.go.pack(side="left")
        self.openb = self.app.btn(rr, "📂", self.open_out, pady=7, padx=10)
        self.openb.pack(side="left", padx=6)
        st = tk.Frame(rr, bg=CARD)
        st.pack(side="left", fill="x", expand=True, padx=(8, 0))
        self.status = tk.Label(st, text="প্রস্তুত", bg=CARD, fg=MUTED, font=(BN, 9), anchor="w")
        self.status.pack(fill="x")
        self.pb = ttk.Progressbar(st, style="G.Horizontal.TProgressbar", mode="determinate")
        self.pb.pack(fill="x")
        self.log = tk.Text(R, height=5, font=(BN, 9), bd=0, bg="#f7faf8", fg=TXT, padx=8, pady=6,
                           wrap="word", state="disabled")
        self.log.pack(fill="both", expand=True, padx=16, pady=(6, 14))
        self.log.tag_configure("ok", foreground="#0e8a4e")
        self.log.tag_configure("err", foreground="#b3261e")
        self.log.tag_configure("dim", foreground=MUTED)

    # ------------------------------------------------------------ file list
    def _count(self):
        n = len(self.files)
        if n:
            self.cnt.config(text=f"{n} টি ফাইল", font=(BN, 9))

    def _drop(self, e):
        out = []
        for p in self.tk.splitlist(e.data):
            if os.path.isdir(p):
                out += [os.path.join(p, f) for f in sorted(os.listdir(p))]
            else:
                out.append(p)
        self._add(out)

    def _add(self, fs):
        ok = tuple(self.tool["inputs"])
        bad = 0
        for f in fs:
            f = os.path.normpath(f)
            if not f.lower().endswith(ok):
                bad += 1
                continue
            if f not in self.files:
                self.files.append(f)
                self.lst.insert("end", "  " + f)
        if bad:
            self.say(f"{bad} টি ফাইল এই টুলে চলে না, বাদ দেওয়া হলো", "err")
        self._count()

    def add_files(self):
        pats = " ".join("*" + e for e in self.tool["inputs"])
        self._add(filedialog.askopenfilenames(title=self.tool["name"],
                                              filetypes=[("Supported", pats), ("All", "*.*")]))

    def _sel(self):
        return list(self.lst.curselection())

    def move(self, d):
        sel = self._sel()
        if len(sel) != 1:
            return
        i, j = sel[0], sel[0] + d
        if 0 <= j < len(self.files):
            self.files[i], self.files[j] = self.files[j], self.files[i]
            self.lst.delete(0, "end")
            for f in self.files:
                self.lst.insert("end", "  " + f)
            self.lst.selection_set(j)

    def remove(self):
        for i in reversed(self._sel()):
            del self.files[i]
            self.lst.delete(i)
        self._count()

    def clear(self):
        self.files.clear()
        self.lst.delete(0, "end")
        self.cnt.config(text="")

    def _pick_image(self, var):
        f = filedialog.askopenfilename(filetypes=[("Image", "*.png *.jpg *.jpeg *.bmp *.gif *.webp")])
        if f:
            var.set(f)

    # ------------------------------------------------------------ run
    def say(self, msg, tag=None):
        self.log.configure(state="normal")
        self.log.insert("end", msg + "\n", tag)
        self.log.see("end")
        self.log.configure(state="disabled")

    def open_out(self):
        d = self.last_out or self.app.outdir.get().strip()
        if d and os.path.isdir(d):
            os.startfile(d) if os.name == "nt" else subprocess.Popen(["xdg-open", d])

    def _opts(self):
        o = {}
        for k, (v, typ) in self.vars.items():
            val = v.get()
            if typ == "int":
                try:
                    val = int(float(str(val).strip() or 0))
                except ValueError:
                    raise ValueError(f"'{k}' ঘরে সংখ্যা লিখুন")
            o[k] = val
        return o

    def start(self):
        if self.running:
            return
        if not self.files:
            messagebox.showwarning("TIS OCR Pro", "আগে ফাইল যোগ করুন।")
            return
        try:
            opts = self._opts()
        except ValueError as e:
            messagebox.showwarning("TIS OCR Pro", str(e))
            return
        self.running = True
        self.app.set_enabled(self.go, False)
        out = self.app.outdir.get().strip() or os.path.dirname(self.files[0])
        self.say(f"▶ {self.tool['name']}  —  {len(self.files)} টি ফাইল", "dim")
        threading.Thread(target=self._run, args=(self.tool["id"], list(self.files), out, opts), daemon=True).start()

    def _run(self, tid, files, out, opts):
        t0 = time.time()
        try:
            res = pt.run_tool(tid, files, out, opts, progress=lambda d, n, m: self.q.put(("prog", d, n, m)))
            self.q.put(("done", tid, res, out, time.time() - t0, None))
        except Exception as e:
            try:
                self.app.log_error("tool " + tid)
            except Exception:
                pass
            self.q.put(("done", tid, [], out, time.time() - t0, str(e)))

    def _poll(self):
        try:
            while True:
                m = self.q.get_nowait()
                if m[0] == "prog":
                    _, d, n, msg = m
                    self.pb.configure(maximum=max(n, 1), value=d)
                    self.status.config(text=msg)
                else:
                    _, tid, res, out, secs, err = m
                    self.running = False
                    self.app.set_enabled(self.go, True)
                    if err:
                        self.say("✖ " + err, "err")
                        self.status.config(text="সমস্যা হয়েছে")
                        self.pb.configure(value=0)
                        continue
                    self.pb.configure(maximum=1, value=1)
                    self.last_out = out
                    if pt.TOOL_BY_ID[tid].get("text_result"):
                        for r in res:
                            self.say(r, "ok")
                    else:
                        self.say(f"✔ সম্পন্ন — {len(res)} টি ফাইল, {secs:.1f} সেকেন্ড", "ok")
                        for r in res[:8]:
                            self.say("   → " + r, "dim")
                        if len(res) > 8:
                            self.say(f"   … আরও {len(res) - 8} টি", "dim")
                        if self.app.open_after.get():
                            self.open_out()
                    self.status.config(text="সম্পন্ন")
        except queue.Empty:
            pass
        self.after(120, self._poll)

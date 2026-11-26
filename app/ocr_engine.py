# -*- coding: utf-8 -*-
"""
TIS OCR Pro engine - offline Bangla/English OCR for PDF and images.

Modes:
    BV     -> Bangla only        (tesseract lang "ben")
    EV     -> English only       (tesseract lang "eng")
    BV+EV  -> Bangla + English   (tesseract lang "ben+eng")

Outputs (per input file):
    <name>_OCR.pdf   searchable PDF: the ORIGINAL page is kept exactly as it is
                     (images, tables, drawings, colours) and an invisible,
                     selectable/searchable text layer is placed on top.
    <name>_OCR.txt   text with the page layout kept (table columns stay aligned)
    <name>_OCR.docx  editable Word file: paragraphs, detected tables as real
                     Word tables, and picture regions cropped in as images.
"""
import os
import sys
import shutil
import subprocess
import tempfile
import statistics
from concurrent.futures import ProcessPoolExecutor, as_completed

try:
    import fitz  # PyMuPDF
    HAVE_FITZ = True
except Exception:
    HAVE_FITZ = False

from PIL import Image, ImageOps, ImageFilter

MODES = {"BV": "ben", "EV": "eng", "BV+EV": "ben+eng"}
IMAGE_EXT = {".png", ".jpg", ".jpeg", ".tif", ".tiff", ".bmp", ".webp"}
APP_DIR = os.path.dirname(os.path.abspath(sys.executable if getattr(sys, "frozen", False) else __file__))


# --------------------------------------------------------------------------- #
#  Tesseract discovery
# --------------------------------------------------------------------------- #
def find_tesseract():
    cands = [
        os.path.join(APP_DIR, "Tesseract-OCR", "tesseract.exe"),
        r"C:\Program Files\Tesseract-OCR\tesseract.exe",
        r"C:\Program Files (x86)\Tesseract-OCR\tesseract.exe",
        os.path.expandvars(r"%LOCALAPPDATA%\Programs\Tesseract-OCR\tesseract.exe"),
        "/usr/bin/tesseract", "/usr/local/bin/tesseract", "/opt/homebrew/bin/tesseract",
    ]
    for c in cands:
        if c and os.path.isfile(c):
            return c
    return shutil.which("tesseract")


def _good_tessdata(d):
    return (d and os.path.isdir(d) and os.path.isdir(os.path.join(d, "configs"))
            and any(f.endswith(".traineddata") for f in os.listdir(d)))


def find_tessdata(tess_cmd):
    """Bundled Tesseract-OCR/tessdata first (holds the high-accuracy 'best' models)."""
    cands = [os.path.join(APP_DIR, "Tesseract-OCR", "tessdata"), os.path.join(APP_DIR, "tessdata")]
    if tess_cmd:
        cands.append(os.path.join(os.path.dirname(tess_cmd), "tessdata"))
    for d in cands:
        if _good_tessdata(d):
            return d
    return None


def available_langs(tess_cmd, tessdata):
    try:
        cmd = [tess_cmd, "--list-langs"]
        if tessdata:
            cmd[1:1] = ["--tessdata-dir", tessdata]
        out = subprocess.run(cmd, capture_output=True, text=True, timeout=30,
                             **_no_window()).stdout
        return {l.strip() for l in out.splitlines()[1:] if l.strip()}
    except Exception:
        return set()


def _no_window():
    if os.name == "nt":
        return {"creationflags": 0x08000000}  # CREATE_NO_WINDOW
    return {}


# --------------------------------------------------------------------------- #
#  Page rendering
# --------------------------------------------------------------------------- #
def page_count(pdf):
    if HAVE_FITZ:
        with fitz.open(pdf) as d:
            return d.page_count
    from pypdf import PdfReader
    return len(PdfReader(pdf).pages)


def render_page(pdf, idx, dpi, out_png):
    if HAVE_FITZ:
        with fitz.open(pdf) as d:
            pg = d[idx]
            pix = pg.get_pixmap(dpi=dpi, colorspace=fitz.csRGB, alpha=False)
            pix.set_dpi(dpi, dpi)
            pix.save(out_png)
        return
    base = out_png[:-4]
    subprocess.run(["pdftoppm", "-r", str(dpi), "-f", str(idx + 1), "-l", str(idx + 1),
                    "-png", "-singlefile", pdf, base], check=True)


def native_words(pdf, idx, dpi):
    """Words of a page that already has real text (digital PDF), in pixel units."""
    if not HAVE_FITZ:
        return []
    s = dpi / 72.0
    with fitz.open(pdf) as d:
        pg = d[idx]
        words = []
        for x0, y0, x1, y1, t, b, l, w in pg.get_text("words"):
            words.append(dict(left=x0 * s, top=y0 * s, width=(x1 - x0) * s,
                              height=(y1 - y0) * s, text=t, conf=99.0, block=b, line=(b, l)))
        return words


def page_has_text(pdf, idx):
    if not HAVE_FITZ:
        return False
    with fitz.open(pdf) as d:
        return len(d[idx].get_text("text").strip()) > 20


def enhance_image(png):
    """Light clean-up for weak scans: grayscale, auto-contrast, sharpen."""
    im = Image.open(png)
    dpi = im.info.get("dpi", (300, 300))
    im = ImageOps.grayscale(im)
    im = ImageOps.autocontrast(im, cutoff=1)
    im = im.filter(ImageFilter.UnsharpMask(radius=1.5, percent=120, threshold=3))
    im.save(png, dpi=dpi)


# --------------------------------------------------------------------------- #
#  Worker: one page
# --------------------------------------------------------------------------- #
def process_page(job):
    """Runs in a separate process. Returns dict with paths + words."""
    (pdf, idx, dpi, lang, tmp, enhance, tess, tessdata, use_native, psm) = job
    res = {"idx": idx, "textpdf": None, "words": [], "png": None, "native": False,
           "size": None, "error": None}
    try:
        png = os.path.join(tmp, f"p{idx:05d}.png")
        render_page(pdf, idx, dpi, png)
        res["png"] = png
        with Image.open(png) as im:
            res["size"] = im.size

        if use_native and page_has_text(pdf, idx):
            res["words"] = native_words(pdf, idx, dpi)
            res["native"] = True
            res["images"] = find_picture_regions(png, res["words"])
            return res

        ocr_png = png
        if enhance:
            ocr_png = os.path.join(tmp, f"p{idx:05d}_e.png")
            shutil.copy(png, ocr_png)
            enhance_image(ocr_png)

        rot = 0
        if psm == 1:
            rot = detect_rotation(tess, tessdata, ocr_png)
            if rot == 0:
                psm = 3  # page is upright: plain layout analysis is best

        base = os.path.join(tmp, f"p{idx:05d}")
        cmd = [tess, ocr_png, base, "-l", lang, "--oem", "1", "--psm", str(psm),
               "--dpi", str(dpi),
               "-c", "textonly_pdf=1",
               "-c", "preserve_interword_spaces=1",
               "pdf", "tsv"]
        if tessdata:
            cmd[1:1] = ["--tessdata-dir", tessdata]
        env = dict(os.environ, OMP_THREAD_LIMIT="1")
        p = subprocess.run(cmd, capture_output=True, text=True, env=env, **_no_window())
        if p.returncode != 0:
            raise RuntimeError(p.stderr.strip()[-500:])
        res["textpdf"] = base + ".pdf"
        res["words"], res["blocks"] = parse_tsv(base + ".tsv")
        if rot:
            W, H = res["size"]
            for b in res["words"] + res["blocks"]:
                rotate_box(b, rot, W, H)
            with Image.open(png) as im:
                im.rotate(-rot, expand=True).save(png)
            if rot in (90, 270):
                res["size"] = (H, W)
        res["images"] = find_picture_regions(png, res["words"])
    except Exception as e:
        res["error"] = f"{type(e).__name__}: {e}"
    return res


def find_picture_regions(png, words, scale=6):
    """Find photos / logos / charts on the page: big non-white areas that are not text."""
    from collections import deque
    with Image.open(png) as im:
        W, H = im.size
        g = im.convert("L").resize((max(W // scale, 1), max(H // scale, 1)))
    w, h = g.size
    px = g.load()
    ink = [[px[x, y] < 215 for x in range(w)] for y in range(h)]
    pad = 2
    for wd in words:  # erase text
        x0 = max(int(wd["left"] / scale) - pad, 0); x1 = min(int((wd["left"] + wd["width"]) / scale) + pad, w - 1)
        y0 = max(int(wd["top"] / scale) - pad, 0); y1 = min(int((wd["top"] + wd["height"]) / scale) + pad, h - 1)
        for y in range(y0, y1 + 1):
            row = ink[y]
            for x in range(x0, x1 + 1):
                row[x] = False
    seen = [[False] * w for _ in range(h)]
    regions = []
    for y in range(h):
        for x in range(w):
            if not ink[y][x] or seen[y][x]:
                continue
            q = deque([(x, y)]); seen[y][x] = True
            minx = maxx = x; miny = maxy = y; cnt = 0
            while q:
                cx, cy = q.popleft(); cnt += 1
                minx = min(minx, cx); maxx = max(maxx, cx); miny = min(miny, cy); maxy = max(maxy, cy)
                for nx in range(cx - 2, cx + 3):
                    for ny in range(cy - 2, cy + 3):
                        if 0 <= nx < w and 0 <= ny < h and ink[ny][nx] and not seen[ny][nx]:
                            seen[ny][nx] = True; q.append((nx, ny))
            bw, bh = maxx - minx + 1, maxy - miny + 1
            if bw * bh < 0.008 * w * h or bw < 8 or bh < 8 or bw * bh > 0.92 * w * h:
                continue
            density = cnt / float(bw * bh)
            box = (minx * scale, miny * scale, min((maxx + 1) * scale, W), min((maxy + 1) * scale, H))
            inside = sum(1 for wd in words if box[0] <= wd["left"] <= box[2] and box[1] <= wd["top"] <= box[3])
            if density > 0.25 or (density > 0.06 and inside <= 3):
                regions.append(box)
    return regions


def detect_rotation(tess, tessdata, png):
    """Degrees (clockwise) the page must be turned to be upright: 0/90/180/270."""
    cmd = [tess, png, "-", "--psm", "0"]
    if tessdata:
        cmd[1:1] = ["--tessdata-dir", tessdata]
    try:
        out = subprocess.run(cmd, capture_output=True, text=True, timeout=60,
                             env=dict(os.environ, OMP_THREAD_LIMIT="1"), **_no_window()).stdout
        rot, conf = 0, 0.0
        for line in out.splitlines():
            if line.startswith("Rotate:"):
                rot = int(line.split(":")[1])
            elif line.startswith("Orientation confidence:"):
                conf = float(line.split(":")[1])
        return rot if conf >= 1.5 else 0
    except Exception:
        return 0


def rotate_box(b, rot, W, H):
    l, t, w, h = b["left"], b["top"], b["width"], b["height"]
    if rot == 180:
        b["left"], b["top"] = W - (l + w), H - (t + h)
    elif rot == 90:
        b["left"], b["top"], b["width"], b["height"] = H - (t + h), l, h, w
    elif rot == 270:
        b["left"], b["top"], b["width"], b["height"] = t, W - (l + w), h, w


def parse_tsv(path):
    words, blocks = [], []
    with open(path, encoding="utf-8", errors="replace") as f:
        next(f, None)
        for row in f:
            c = row.rstrip("\n").split("\t")
            if len(c) < 12:
                continue
            level = int(c[0])
            L, T, W, H = map(int, c[6:10])
            if level == 2:
                blocks.append(dict(block=int(c[2]), left=L, top=T, width=W, height=H, has_text=False))
            if level == 5 and c[11].strip():
                conf = float(c[10])
                words.append(dict(left=L, top=T, width=W, height=H, text=c[11], conf=conf,
                                  block=int(c[2]), line=(int(c[2]), int(c[3]), int(c[4]))))
    has = {w["block"] for w in words}
    for b in blocks:
        b["has_text"] = b["block"] in has
    return words, blocks


# --------------------------------------------------------------------------- #
#  Layout reconstruction (keeps tables aligned)
# --------------------------------------------------------------------------- #
def build_rows(words):
    """Group words into visual rows across blocks (table columns come back together)."""
    if not words:
        return []
    lines = {}
    for w in words:
        lines.setdefault(w["line"], []).append(w)
    segs = []
    for ws in lines.values():
        ws.sort(key=lambda w: w["left"])
        top = min(w["top"] for w in ws)
        bot = max(w["top"] + w["height"] for w in ws)
        segs.append(dict(words=ws, top=top, bot=bot))
    segs.sort(key=lambda s: (s["top"] + s["bot"]) / 2)
    rows = []
    for s in segs:
        mid = (s["top"] + s["bot"]) / 2
        if rows:
            r = rows[-1]
            h = min(r["bot"] - r["top"], s["bot"] - s["top"])
            if r["top"] <= mid <= r["bot"] and abs(((r["top"] + r["bot"]) / 2) - mid) < 0.6 * max(h, 1):
                r["words"].extend(s["words"])
                r["top"] = min(r["top"], s["top"])
                r["bot"] = max(r["bot"], s["bot"])
                continue
        rows.append(dict(words=list(s["words"]), top=s["top"], bot=s["bot"]))
    for r in rows:
        r["words"].sort(key=lambda w: w["left"])
    return rows


def char_width(words):
    vals = [w["width"] / max(len(w["text"]), 1) for w in words if len(w["text"]) >= 2]
    return statistics.median(vals) if vals else 10.0


def row_cells(row, cw):
    """Split a row into cells where the horizontal gap is large."""
    cells, cur = [], [row["words"][0]]
    for a, b in zip(row["words"], row["words"][1:]):
        gap = b["left"] - (a["left"] + a["width"])
        if gap > 2.8 * cw:
            cells.append(cur)
            cur = [b]
        else:
            cur.append(b)
    cells.append(cur)
    return [dict(text=" ".join(w["text"] for w in c), left=c[0]["left"],
                 right=c[-1]["left"] + c[-1]["width"]) for c in cells]


def layout_text(words):
    rows = build_rows(words)
    if not rows:
        return ""
    cw = char_width(words)
    lh = statistics.median([r["bot"] - r["top"] for r in rows]) or 20
    minx = min(w["left"] for w in words)
    out, prev_bot = [], None
    for r in rows:
        if prev_bot is not None and r["top"] - prev_bot > 1.2 * lh:
            out.append("")
        line, prev = "", None
        for w in r["words"]:
            col = int(round((w["left"] - minx) / cw))
            if prev is not None:
                local = max(prev["width"] / max(len(prev["text"]), 1), cw)
                gap = w["left"] - (prev["left"] + prev["width"])
                if gap < 2.5 * local:  # normal word gap -> single space
                    col = len(line) + 1
            if len(line) < col:
                line += " " * (col - len(line))
            elif line and not line.endswith(" "):
                line += " "
            line += w["text"]
            prev = w
        out.append(line.rstrip())
        prev_bot = r["bot"]
    return "\n".join(out)


def structure_page(words, images, size):
    """Turn a page into ordered items: ('para', text) / ('table', rows) / ('image', bbox)."""
    rows = build_rows(words)
    cw = char_width(words) if words else 10
    items = []
    for r in rows:
        cells = row_cells(r, cw)
        items.append(dict(kind="row", top=r["top"], bot=r["bot"], cells=cells))

    for box in images or []:
        items.append(dict(kind="image", top=box[1], bbox=box))
    items.sort(key=lambda i: i["top"])

    # group consecutive multi-cell rows into tables
    out, buf = [], []

    def flush():
        if len(buf) >= 2:
            out.append(("table", make_table(buf), None))
        else:
            for it in buf:
                out.append(("para", "    ".join(c["text"] for c in it["cells"]), (it["top"], it["bot"])))
        buf.clear()

    for it in items:
        if it["kind"] == "row" and len(it["cells"]) >= 2:
            buf.append(it)
            continue
        flush()
        if it["kind"] == "image":
            out.append(("image", it["bbox"], None))
        else:
            out.append(("para", it["cells"][0]["text"], (it["top"], it["bot"])))
    flush()
    return merge_paragraphs(out)


def make_table(rows):
    anchor = max(rows, key=lambda r: len(r["cells"]))["cells"]
    cols = [c["left"] for c in anchor]
    table = []
    for r in rows:
        line = [""] * len(cols)
        for c in r["cells"]:
            j = min(range(len(cols)), key=lambda k: abs(cols[k] - c["left"]))
            line[j] = (line[j] + " " + c["text"]).strip()
        table.append(line)
    return table


def merge_paragraphs(items):
    """Join consecutive text rows of the same size into normal paragraphs."""
    out = []
    for kind, val, meta in items:
        if kind == "para" and out and out[-1][0] == "para":
            pk, pv, pm = out[-1]
            h1, h2 = pm[1] - pm[0], meta[1] - meta[0]
            same_size = max(h1, h2) <= 1.35 * max(min(h1, h2), 1)
            close = meta[0] - pm[1] < 0.9 * max(h1, h2)
            ends = pv.rstrip().endswith((".", "।", ":", "?", "!", "|"))
            if same_size and close and not ends:
                out[-1] = ("para", pv + " " + val, (pm[0], meta[1]))
                continue
        out.append((kind, val, meta))
    return [(k, v) for k, v, _ in out]


# --------------------------------------------------------------------------- #
#  Output writers
# --------------------------------------------------------------------------- #
def write_searchable_pdf(src_pdf, results, out_pdf):
    if HAVE_FITZ:
        doc = fitz.open(src_pdf)
        for r in results:
            if not r["textpdf"] or not os.path.exists(r["textpdf"]):
                continue
            pg = doc[r["idx"]]
            if pg.rotation:
                try:
                    pg.remove_rotation()
                except Exception:
                    pass
            with fitz.open(r["textpdf"]) as tdoc:
                pg.show_pdf_page(pg.rect, tdoc, 0, overlay=True)
        doc.save(out_pdf, garbage=3, deflate=True)
        doc.close()
        return
    from pypdf import PdfReader, PdfWriter, Transformation
    rd = PdfReader(src_pdf)
    wr = PdfWriter()
    by = {r["idx"]: r for r in results}
    for i, pg in enumerate(rd.pages):
        r = by.get(i)
        if r and r["textpdf"] and os.path.exists(r["textpdf"]):
            tp = PdfReader(r["textpdf"]).pages[0]
            sx = float(pg.mediabox.width) / float(tp.mediabox.width)
            sy = float(pg.mediabox.height) / float(tp.mediabox.height)
            tp.add_transformation(Transformation().scale(sx, sy).translate(
                float(pg.mediabox.left), float(pg.mediabox.bottom)))
            pg.merge_page(tp)
        wr.add_page(pg)
    with open(out_pdf, "wb") as f:
        wr.write(f)


def write_txt(results, out_txt):
    with open(out_txt, "w", encoding="utf-8") as f:
        for r in results:
            f.write(f"\n=============== Page {r['idx'] + 1} ===============\n\n")
            f.write(layout_text(r["words"]))
            f.write("\n")


def write_docx(results, out_docx, mode):
    from docx import Document
    from docx.shared import Pt, Inches
    from docx.oxml.ns import qn
    from docx.enum.text import WD_BREAK

    font = "Nirmala UI" if mode != "EV" else "Calibri"
    doc = Document()
    st = doc.styles["Normal"]
    st.font.name = font
    st.font.size = Pt(11)
    rpr = st.element.get_or_add_rPr()
    rfonts = rpr.find(qn("w:rFonts"))
    if rfonts is None:
        rfonts = rpr.makeelement(qn("w:rFonts"), {})
        rpr.append(rfonts)
    for a in ("w:ascii", "w:hAnsi", "w:cs", "w:eastAsia"):
        rfonts.set(qn(a), font)

    sec = doc.sections[0]
    usable_w = (sec.page_width - sec.left_margin - sec.right_margin) / 914400  # inches

    for n, r in enumerate(results):
        if n:
            doc.add_paragraph().add_run().add_break(WD_BREAK.PAGE)
        items = structure_page(r["words"], r.get("images"), r["size"])
        page_w = r["size"][0] if r["size"] else 2480
        for kind, val in items:
            if kind == "para":
                doc.add_paragraph(val)
            elif kind == "table":
                ncol = max(len(x) for x in val)
                t = doc.add_table(rows=len(val), cols=ncol)
                t.style = "Table Grid"
                for i, row in enumerate(val):
                    for j, cell in enumerate(row):
                        t.cell(i, j).text = cell
                doc.add_paragraph()
            elif kind == "image" and r["png"] and os.path.exists(r["png"]):
                crop = r["png"][:-4] + f"_img{abs(hash(val)) % 10**8}.png"
                with Image.open(r["png"]) as im:
                    im.crop(val).save(crop)
                w_in = min(usable_w, (val[2] - val[0]) / page_w * usable_w * 1.0)
                doc.add_picture(crop, width=Inches(max(w_in, 0.5)))
    doc.save(out_docx)


# --------------------------------------------------------------------------- #
#  Main entry
# --------------------------------------------------------------------------- #
def image_to_pdf(path, out_pdf):
    if HAVE_FITZ:
        img = fitz.open(path)
        pdfb = img.convert_to_pdf()
        img.close()
        with open(out_pdf, "wb") as f:
            f.write(pdfb)
        return
    im = Image.open(path)
    frames = []
    try:
        while True:
            frames.append(im.convert("RGB").copy())
            im.seek(im.tell() + 1)
    except EOFError:
        pass
    dpi = im.info.get("dpi", (300, 300))[0] or 300
    frames[0].save(out_pdf, save_all=True, append_images=frames[1:], resolution=dpi)


def parse_range(text, n):
    """'1-3,7,10-' -> sorted page indexes (0-based). Empty -> all pages."""
    text = (text or "").strip()
    if not text:
        return list(range(n))
    pages = set()
    for part in text.replace(" ", "").split(","):
        if not part:
            continue
        if "-" in part:
            a, b = part.split("-", 1)
            a = int(a) if a else 1
            b = int(b) if b else n
            pages.update(range(max(a, 1), min(b, n) + 1))
        else:
            if 1 <= int(part) <= n:
                pages.add(int(part))
    if not pages:
        raise RuntimeError("পেজ রেঞ্জ সঠিক নয়")
    return sorted(p - 1 for p in pages)


def _subset_pdf(src, idxs, tmp):
    out = os.path.join(tmp, "subset.pdf")
    if HAVE_FITZ:
        d = fitz.open(src)
        d.select(idxs)
        d.save(out)
        d.close()
    else:
        from pypdf import PdfReader, PdfWriter
        rd, wr = PdfReader(src), PdfWriter()
        for i in idxs:
            wr.add_page(rd.pages[i])
        with open(out, "wb") as f:
            wr.write(f)
    return out


def run_ocr(input_path, out_dir, mode="BV+EV", dpi=300, enhance=False, use_native=False,
            outputs=("pdf", "txt", "docx"), workers=None, auto_rotate=True, pages="",
            progress=None, cancel=None):
    """progress(done, total, message); cancel() -> True to stop."""
    tess = find_tesseract()
    if not tess:
        raise RuntimeError("Tesseract পাওয়া যায়নি। প্রথমে BUILD_PACKAGE.bat চালান।")
    tessdata = find_tessdata(tess)
    lang = MODES[mode]
    have = available_langs(tess, tessdata)
    missing = [l for l in lang.split("+") if have and l not in have]
    if missing:
        raise RuntimeError("ভাষার মডেল নেই: " + ", ".join(missing) +
                           "  —  BUILD_PACKAGE.bat আবার চালান।")

    os.makedirs(out_dir, exist_ok=True)
    name = os.path.splitext(os.path.basename(input_path))[0]
    tmp = tempfile.mkdtemp(prefix="tisocr_")
    try:
        src = input_path
        if os.path.splitext(input_path)[1].lower() in IMAGE_EXT:
            src = os.path.join(tmp, "input.pdf")
            image_to_pdf(input_path, src)
        idxs = parse_range(pages, page_count(src))
        n = len(idxs)
        have_osd = (not have) or ("osd" in have)
        psm = 1 if (auto_rotate and have_osd) else 3
        workers = workers or max(1, min(n, os.cpu_count() or 2))
        jobs = [(src, i, dpi, lang, tmp, enhance, tess, tessdata, use_native, psm) for i in idxs]
        results, done = [], 0
        if progress:
            progress(0, n, f"{n} পেজ, {workers} টি CPU core দিয়ে OCR শুরু...")
        with ProcessPoolExecutor(max_workers=workers) as ex:
            futs = [ex.submit(process_page, j) for j in jobs]
            for fu in as_completed(futs):
                if cancel and cancel():
                    for f in futs:
                        f.cancel()
                    raise RuntimeError("ব্যবহারকারী বাতিল করেছেন")
                r = fu.result()
                if r["error"]:
                    raise RuntimeError(f"Page {r['idx'] + 1}: {r['error']}")
                results.append(r)
                done += 1
                if progress:
                    progress(done, n, f"পেজ {done}/{n} সম্পন্ন")
        results.sort(key=lambda r: r["idx"])

        if pages.strip():
            src = _subset_pdf(src, idxs, tmp)
            for k, r in enumerate(results):
                r["idx"] = k
        made = []
        if progress:
            progress(n, n, "ফাইল তৈরি হচ্ছে...")
        if "pdf" in outputs:
            p = os.path.join(out_dir, f"{name}_OCR.pdf")
            write_searchable_pdf(src, results, p)
            made.append(p)
        if "txt" in outputs:
            p = os.path.join(out_dir, f"{name}_OCR.txt")
            write_txt(results, p)
            made.append(p)
        if "docx" in outputs:
            p = os.path.join(out_dir, f"{name}_OCR.docx")
            write_docx(results, p, mode)
            made.append(p)

        confs = [w["conf"] for r in results for w in r["words"] if w["conf"] >= 0]
        avg = sum(confs) / len(confs) if confs else 0.0
        return dict(files=made, pages=n, words=len(confs), confidence=avg)
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


if __name__ == "__main__":
    import argparse, time
    ap = argparse.ArgumentParser(description="TIS OCR Pro command line")
    ap.add_argument("input")
    ap.add_argument("-m", "--mode", choices=list(MODES), default="BV+EV")
    ap.add_argument("-o", "--out", default=None)
    ap.add_argument("--dpi", type=int, default=300)
    ap.add_argument("--enhance", action="store_true")
    ap.add_argument("--native", action="store_true", help="keep existing text pages as they are")
    ap.add_argument("--pages", default="", help="e.g. 1-3,7")
    a = ap.parse_args()
    t = time.time()
    r = run_ocr(a.input, a.out or os.path.dirname(os.path.abspath(a.input)), a.mode, a.dpi,
                a.enhance, a.native, pages=a.pages, progress=lambda d, n, m: print(m))
    print(r, f"{time.time() - t:.1f}s")

# -*- coding: utf-8 -*-
"""
TIS OCR Pro - PDF Toolbox (original implementation).

Every tool has the same signature:
    tool(files, out_dir, opts, progress) -> list of created file paths
progress(done, total, message) may be None.
"""
import os
import io
import sys
import shutil
import difflib
import math
import tempfile
import subprocess

from PIL import Image
from pypdf import PdfReader, PdfWriter, Transformation, PageObject

try:
    import fitz  # PyMuPDF
    HAVE_FITZ = True
except Exception:
    HAVE_FITZ = False

IMAGE_EXT = (".png", ".jpg", ".jpeg", ".bmp", ".tif", ".tiff", ".webp", ".gif")
OFFICE_EXT = (".doc", ".docx", ".rtf", ".odt", ".txt", ".xls", ".xlsx", ".ods", ".csv",
              ".ppt", ".pptx", ".odp")
PAGE_SIZES = {"A4": (595.28, 841.89), "Letter": (612, 792), "Legal": (612, 1008), "A5": (419.53, 595.28)}
BN_DIGITS = str.maketrans("0123456789", "০১২৩৪৫৬৭৮৯")


# --------------------------------------------------------------------------- helpers
def _p(progress, d, n, m):
    if progress:
        progress(d, n, m)


def unique_path(out_dir, name):
    os.makedirs(out_dir, exist_ok=True)
    base, ext = os.path.splitext(name)
    path = os.path.join(out_dir, name)
    k = 2
    while os.path.exists(path):
        path = os.path.join(out_dir, f"{base} ({k}){ext}")
        k += 1
    return path


def stem(path):
    return os.path.splitext(os.path.basename(path))[0]


def parse_pages(text, n, default_all=True):
    """'1-3,7,10-' -> 0-based page list (order kept, duplicates allowed). Empty -> all."""
    text = (text or "").replace(" ", "").replace("–", "-")
    text = text.translate(str.maketrans("০১২৩৪৫৬৭৮৯", "0123456789"))
    if not text:
        return list(range(n)) if default_all else []
    out = []
    for part in text.split(","):
        if not part:
            continue
        if part.lower() in ("odd", "বিজোড়"):
            out += list(range(0, n, 2)); continue
        if part.lower() in ("even", "জোড়"):
            out += list(range(1, n, 2)); continue
        if "-" in part:
            a, b = part.split("-", 1)
            a = int(a) if a else 1
            b = int(b) if b else n
            step = 1 if b >= a else -1
            out += [i - 1 for i in range(a, b + step, step) if 1 <= i <= n]
        else:
            i = int(part)
            if 1 <= i <= n:
                out.append(i - 1)
    if not out:
        raise ValueError("পেজ নম্বর সঠিক নয়: " + text)
    return out


def open_reader(path, password=""):
    r = PdfReader(path, strict=False)
    if r.is_encrypted:
        if not r.decrypt(password or ""):
            raise ValueError(f"'{os.path.basename(path)}' পাসওয়ার্ড দিয়ে সুরক্ষিত — সঠিক পাসওয়ার্ড দিন")
    return r


def save_writer(w, path):
    for kw in ({"remove_duplicates": True, "remove_unreferenced": True},
               {"remove_identicals": True, "remove_orphans": True}):
        try:
            w.compress_identical_objects(**kw)
            break
        except TypeError:
            continue
        except Exception:
            break
    with open(path, "wb") as f:
        w.write(f)
    return path


def _need_fitz(name):
    if not HAVE_FITZ:
        raise RuntimeError(f"'{name}' টুলের জন্য PyMuPDF দরকার (প্যাকেজের ভেতরে থাকে)")


def _no_window():
    return {"creationflags": 0x08000000} if os.name == "nt" else {}


def _html_escape(s):
    return (s or "").replace("&", "&amp;").replace("<", "&lt;").replace(">", "&gt;")


# =========================================================================== CONVERT
def office_to_pdf_one(src, out_pdf):
    """Word/Excel/PowerPoint -> PDF. Tries MS Office, then LibreOffice, then a built-in renderer."""
    ext = os.path.splitext(src)[1].lower()
    errors = []
    src = os.path.abspath(src)
    out_pdf = os.path.abspath(out_pdf)

    # 1) Microsoft Office (exact layout, fonts, Bangla) via PowerShell COM
    if os.name == "nt":
        if ext in (".doc", ".docx", ".rtf", ".odt", ".txt"):
            ps = ("$a=New-Object -ComObject Word.Application;$a.Visible=$false;$a.DisplayAlerts=0;"
                  "try{$d=$a.Documents.Open($env:TIS_IN,$false,$true);$d.ExportAsFixedFormat($env:TIS_OUT,17);"
                  "$d.Close(0)}finally{if($a.Documents.Count -eq 0){$a.Quit()}}")
        elif ext in (".xls", ".xlsx", ".ods", ".csv"):
            ps = ("$a=New-Object -ComObject Excel.Application;$a.Visible=$false;$a.DisplayAlerts=$false;"
                  "try{$d=$a.Workbooks.Open($env:TIS_IN);$d.ExportAsFixedFormat(0,$env:TIS_OUT);"
                  "$d.Close($false)}finally{if($a.Workbooks.Count -eq 0){$a.Quit()}}")
        else:
            ps = ("$a=New-Object -ComObject PowerPoint.Application;"
                  "try{$d=$a.Presentations.Open($env:TIS_IN,$true,$false,$false);$d.SaveAs($env:TIS_OUT,32);"
                  "$d.Close()}finally{if($a.Presentations.Count -eq 0){$a.Quit()}}")
        try:
            env = dict(os.environ, TIS_IN=src, TIS_OUT=out_pdf)
            r = subprocess.run(["powershell", "-NoProfile", "-NonInteractive", "-ExecutionPolicy", "Bypass",
                                "-Command", ps], capture_output=True, text=True, timeout=600, env=env,
                               **_no_window())
            if os.path.exists(out_pdf) and os.path.getsize(out_pdf) > 0:
                return out_pdf, "Microsoft Office"
            errors.append("MS Office: " + (r.stderr.strip()[-200:] or "not available"))
        except Exception as e:
            errors.append(f"MS Office: {e}")

    # 2) LibreOffice
    soffice = shutil.which("soffice") or shutil.which("libreoffice")
    for c in (r"C:\Program Files\LibreOffice\program\soffice.exe",
              r"C:\Program Files (x86)\LibreOffice\program\soffice.exe"):
        if not soffice and os.path.exists(c):
            soffice = c
    if soffice:
        tmp = tempfile.mkdtemp(prefix="tis_lo_")
        try:
            subprocess.run([soffice, "--headless", "--convert-to", "pdf", "--outdir", tmp, src],
                           capture_output=True, timeout=600, **_no_window())
            made = os.path.join(tmp, stem(src) + ".pdf")
            if os.path.exists(made):
                shutil.move(made, out_pdf)
                return out_pdf, "LibreOffice"
            errors.append("LibreOffice: conversion failed")
        except Exception as e:
            errors.append(f"LibreOffice: {e}")
        finally:
            shutil.rmtree(tmp, ignore_errors=True)

    # 3) Built-in (no Office installed): .docx / .txt
    if ext in (".docx", ".txt") and HAVE_FITZ:
        try:
            _builtin_doc_to_pdf(src, out_pdf)
            return out_pdf, "built-in"
        except Exception as e:
            errors.append(f"built-in: {e}")
    raise RuntimeError("কনভার্ট করা যায়নি। Microsoft Office বা LibreOffice ইনস্টল থাকলে সবচেয়ে ভালো হয়।\n"
                       + "\n".join(errors))


def _builtin_doc_to_pdf(src, out_pdf):
    """Simple renderer using PyMuPDF Story (HarfBuzz shaping => correct Bangla)."""
    parts = []
    tmp = tempfile.mkdtemp(prefix="tis_doc_")
    try:
        if src.lower().endswith(".txt"):
            with open(src, encoding="utf-8", errors="replace") as f:
                for line in f:
                    parts.append(f"<p>{_html_escape(line.rstrip())}&nbsp;</p>")
        else:
            from docx import Document
            from docx.table import Table
            from docx.text.paragraph import Paragraph
            d = Document(src)
            n_img = 0
            for el in d.element.body.iterchildren():
                tag = el.tag.split("}")[-1]
                if tag == "p":
                    p = Paragraph(el, d)
                    html = ""
                    for run in p.runs:
                        t = _html_escape(run.text)
                        if run.bold:
                            t = f"<b>{t}</b>"
                        if run.italic:
                            t = f"<i>{t}</i>"
                        if run.underline:
                            t = f"<u>{t}</u>"
                        html += t
                    for blip in el.iter("{http://schemas.openxmlformats.org/drawingml/2006/main}blip"):
                        rid = blip.get("{http://schemas.openxmlformats.org/officeDocument/2006/relationships}embed")
                        try:
                            blob = d.part.related_parts[rid].blob
                            n_img += 1
                            name = f"img{n_img}.png"
                            Image.open(io.BytesIO(blob)).convert("RGB").save(os.path.join(tmp, name))
                            html += f'<img src="{name}" style="max-width:100%"/>'
                        except Exception:
                            pass
                    st = (p.style.name or "").lower() if p.style is not None else ""
                    if st.startswith("heading") or st == "title":
                        parts.append(f"<h2>{html}</h2>")
                    else:
                        parts.append(f"<p>{html or '&nbsp;'}</p>")
                elif tag == "tbl":
                    t = Table(el, d)
                    rows = "".join("<tr>" + "".join(f"<td>{_html_escape(c.text)}</td>" for c in r.cells) + "</tr>"
                                   for r in t.rows)
                    parts.append(f"<table>{rows}</table>")
        css = ("* {font-family: 'Nirmala UI', 'Vrinda', sans-serif;} p {margin:0 0 6px 0; font-size:11pt}"
               "table {border-collapse: collapse; margin: 6px 0} td {border: 1px solid #555; padding: 3px; font-size:10pt}")
        arch = fitz.Archive(tmp)
        fontdir = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
        if os.path.isdir(fontdir):
            arch.add(fontdir)
        story = fitz.Story(html="".join(parts), user_css=css, archive=arch)
        writer = fitz.DocumentWriter(out_pdf)
        mb = fitz.paper_rect("a4")
        where = mb + (50, 50, -50, -50)
        more = True
        while more:
            dev = writer.begin_page(mb)
            more, _ = story.place(where)
            story.draw(dev)
            writer.end_page()
        writer.close()
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def tool_office_to_pdf(files, out_dir, o, progress=None):
    made, tmp_pdfs = [], []
    for k, f in enumerate(files):
        _p(progress, k, len(files), f"কনভার্ট হচ্ছে: {os.path.basename(f)}")
        out = unique_path(out_dir, stem(f) + ".pdf")
        out, how = office_to_pdf_one(f, out)
        made.append(out)
    if o.get("merge") and len(made) > 1:
        merged = unique_path(out_dir, "সব_একসাথে.pdf")
        _merge_pdfs(made, merged)
        tmp_pdfs = made
        made = [merged]
        for t in tmp_pdfs:
            try:
                os.remove(t)
            except OSError:
                pass
    return made


def images_to_pdf(images, out_pdf, size="A4", margin_mm=10, orient="auto", fit="fit"):
    from reportlab.pdfgen import canvas
    from reportlab.lib.utils import ImageReader
    c = canvas.Canvas(out_pdf)
    c.setTitle(stem(out_pdf))
    m = margin_mm * 72 / 25.4
    for path in images:
        im = Image.open(path)
        frames = []
        try:
            while True:
                frames.append(im.copy())
                im.seek(im.tell() + 1)
        except EOFError:
            pass
        for fr in frames:
            fr = fr.convert("RGBA") if fr.mode in ("P", "LA", "RGBA") else fr.convert("RGB")
            if fr.mode == "RGBA":
                bg = Image.new("RGB", fr.size, "white")
                bg.paste(fr, mask=fr.split()[3])
                fr = bg
            iw, ih = fr.size
            dpi = (im.info.get("dpi") or (150, 150))[0] or 150
            if size == "ছবির মাপ":
                pw, ph = iw * 72.0 / dpi + 2 * m, ih * 72.0 / dpi + 2 * m
            else:
                pw, ph = PAGE_SIZES.get(size, PAGE_SIZES["A4"])
                landscape = (orient == "আড়াআড়ি") or (orient == "auto" and iw > ih)
                if landscape:
                    pw, ph = ph, pw
            c.setPageSize((pw, ph))
            bw, bh = pw - 2 * m, ph - 2 * m
            s = min(bw / iw, bh / ih)
            if fit == "ছোট ছবি বড় করবে না":
                s = min(s, 72.0 / dpi)
            dw, dh = iw * s, ih * s
            buf = io.BytesIO()
            fr.save(buf, "JPEG", quality=92) if fr.mode == "RGB" else fr.save(buf, "PNG")
            buf.seek(0)
            c.drawImage(ImageReader(buf), (pw - dw) / 2, (ph - dh) / 2, dw, dh)
            c.showPage()
    c.save()
    return out_pdf


def tool_images_to_pdf(files, out_dir, o, progress=None):
    imgs = [f for f in files if f.lower().endswith(IMAGE_EXT)]
    if not imgs:
        raise ValueError("কোনো ছবি পাওয়া যায়নি")
    kw = dict(size=o.get("size", "A4"), margin_mm=float(o.get("margin", 10) or 0),
              orient=o.get("orient", "auto"), fit=o.get("fit", "fit"))
    if o.get("separate"):
        out = []
        for k, f in enumerate(imgs):
            _p(progress, k, len(imgs), os.path.basename(f))
            out.append(images_to_pdf([f], unique_path(out_dir, stem(f) + ".pdf"), **kw))
        return out
    _p(progress, 0, 1, f"{len(imgs)} টি ছবি একসাথে PDF হচ্ছে")
    name = stem(imgs[0]) + ("_সহ_আরও.pdf" if len(imgs) > 1 else ".pdf")
    return [images_to_pdf(imgs, unique_path(out_dir, name), **kw)]


def any_to_pdf(path, tmp_dir):
    """Return a PDF path for any supported file (converted into tmp_dir if needed)."""
    low = path.lower()
    if low.endswith(".pdf"):
        return path
    out = os.path.join(tmp_dir, f"{len(os.listdir(tmp_dir))}_{stem(path)}.pdf")
    if low.endswith(IMAGE_EXT):
        return images_to_pdf([path], out)
    if low.endswith(OFFICE_EXT):
        return office_to_pdf_one(path, out)[0]
    raise ValueError("এই ধরনের ফাইল সাপোর্ট করে না: " + os.path.basename(path))


def _merge_pdfs(pdfs, out, password=""):
    w = PdfWriter()
    for p in pdfs:
        r = open_reader(p, password)
        w.append(r, outline_item=stem(p))
    return save_writer(w, out)


def tool_merge(files, out_dir, o, progress=None):
    """Merge PDFs, Word/Excel/PPT and images in the given order into one PDF."""
    tmp = tempfile.mkdtemp(prefix="tis_merge_")
    try:
        pdfs = []
        for k, f in enumerate(files):
            _p(progress, k, len(files) + 1, f"প্রস্তুত: {os.path.basename(f)}")
            pdfs.append(any_to_pdf(f, tmp))
        _p(progress, len(files), len(files) + 1, "জোড়া লাগানো হচ্ছে")
        out = unique_path(out_dir, (o.get("name") or "জোড়া_লাগানো") + ".pdf")
        _merge_pdfs(pdfs, out, o.get("password", ""))
        return [out]
    finally:
        shutil.rmtree(tmp, ignore_errors=True)


def tool_pdf_to_images(files, out_dir, o, progress=None):
    _need_fitz("PDF → ছবি")
    fmt = "jpg" if o.get("format", "JPG") == "JPG" else "png"
    dpi = int(o.get("dpi", 150))
    made = []
    for f in files:
        doc = fitz.open(f)
        if doc.needs_pass and not doc.authenticate(o.get("password", "")):
            raise ValueError("পাসওয়ার্ড লাগবে: " + os.path.basename(f))
        pages = parse_pages(o.get("pages"), doc.page_count)
        folder = unique_path(out_dir, stem(f) + "_ছবি")
        os.makedirs(folder)
        for k, i in enumerate(pages):
            _p(progress, k, len(pages), f"পেজ {i + 1}")
            pix = doc[i].get_pixmap(dpi=dpi, alpha=False)
            out = os.path.join(folder, f"{stem(f)}_page{i + 1:03d}.{fmt}")
            if fmt == "jpg":
                Image.frombytes("RGB", (pix.width, pix.height), pix.samples).save(out, quality=92, dpi=(dpi, dpi))
            else:
                pix.save(out)
            made.append(out)
        doc.close()
    return made


def tool_pdf_to_word(files, out_dir, o, progress=None):
    import ocr_engine as eng
    made = []
    for f in files:
        r = eng.run_ocr(f, out_dir, mode=o.get("mode", "BV+EV"), dpi=300, use_native=True,
                        outputs=("docx",), pages=o.get("pages", ""), progress=progress)
        made += r["files"]
    return made


def tool_pdf_to_text(files, out_dir, o, progress=None):
    import ocr_engine as eng
    made = []
    for f in files:
        r = eng.run_ocr(f, out_dir, mode=o.get("mode", "BV+EV"), dpi=300, use_native=True,
                        outputs=("txt",), pages=o.get("pages", ""), progress=progress)
        made += r["files"]
    return made


# =========================================================================== ORGANIZE
def tool_split(files, out_dir, o, progress=None):
    made = []
    how = o.get("how", "প্রতিটি পেজ আলাদা")
    for f in files:
        r = open_reader(f, o.get("password", ""))
        n = len(r.pages)
        groups = []
        if how == "প্রতিটি পেজ আলাদা":
            groups = [[i] for i in range(n)]
        elif how == "প্রতি N পেজে একটি ফাইল":
            step = max(1, int(o.get("n", 2) or 2))
            groups = [list(range(i, min(i + step, n))) for i in range(0, n, step)]
        else:  # custom ranges: "1-3;4-8;9-"
            spec = (o.get("ranges") or "").replace("|", ";")
            for part in [x for x in spec.split(";") if x.strip()]:
                groups.append(parse_pages(part, n))
            if not groups:
                raise ValueError("ভাগের রেঞ্জ দিন, যেমন 1-3;4-8;9-")
        folder = unique_path(out_dir, stem(f) + "_ভাগ")
        os.makedirs(folder)
        for k, g in enumerate(groups):
            _p(progress, k, len(groups), f"অংশ {k + 1}/{len(groups)}")
            w = PdfWriter()
            for i in g:
                w.add_page(r.pages[i])
            label = f"{g[0] + 1}" if len(g) == 1 else f"{g[0] + 1}-{g[-1] + 1}"
            made.append(save_writer(w, os.path.join(folder, f"{stem(f)}_p{label}.pdf")))
    return made


def _rewrite(f, out_dir, suffix, o, build):
    r = open_reader(f, o.get("password", ""))
    w = PdfWriter()
    build(r, w)
    if r.metadata:
        try:
            w.add_metadata({k: v for k, v in r.metadata.items() if isinstance(v, str)})
        except Exception:
            pass
    return save_writer(w, unique_path(out_dir, f"{stem(f)}_{suffix}.pdf"))


def tool_extract(files, out_dir, o, progress=None):
    def build(r, w):
        for i in parse_pages(o.get("pages"), len(r.pages), default_all=False):
            w.add_page(r.pages[i])
    if not (o.get("pages") or "").strip():
        raise ValueError("কোন পেজগুলো বের করবেন লিখুন, যেমন 2-5,9")
    return [_rewrite(f, out_dir, "বাছাই_পেজ", o, build) for f in files]


def tool_delete(files, out_dir, o, progress=None):
    if not (o.get("pages") or "").strip():
        raise ValueError("কোন পেজগুলো মুছবেন লিখুন, যেমন 1,4-6")

    def build(r, w):
        rm = set(parse_pages(o.get("pages"), len(r.pages), default_all=False))
        if len(rm) >= len(r.pages):
            raise ValueError("সব পেজ মুছে ফেলা যাবে না")
        for i, pg in enumerate(r.pages):
            if i not in rm:
                w.add_page(pg)
    return [_rewrite(f, out_dir, "পেজ_মুছা", o, build) for f in files]


def tool_rotate(files, out_dir, o, progress=None):
    deg = {"ডানে 90°": 90, "বামে 90°": 270, "উল্টো 180°": 180}.get(o.get("angle", "ডানে 90°"), 90)

    def build(r, w):
        sel = set(parse_pages(o.get("pages"), len(r.pages)))
        for i, pg in enumerate(r.pages):
            w.add_page(pg)
            if i in sel:
                w.pages[-1].rotate(deg)
    return [_rewrite(f, out_dir, "ঘোরানো", o, build) for f in files]


def tool_reorder(files, out_dir, o, progress=None):
    def build(r, w):
        n = len(r.pages)
        if o.get("reverse"):
            order = list(range(n - 1, -1, -1))
        else:
            if not (o.get("order") or "").strip():
                raise ValueError("নতুন ক্রম লিখুন, যেমন 3,1,2,4-")
            order = parse_pages(o.get("order"), n, default_all=False)
            if o.get("keep_rest", True):
                order += [i for i in range(n) if i not in order]
        for i in order:
            w.add_page(r.pages[i])
    return [_rewrite(f, out_dir, "নতুন_ক্রম", o, build) for f in files]


def tool_resize(files, out_dir, o, progress=None):
    tw, th = PAGE_SIZES.get(o.get("size", "A4"), PAGE_SIZES["A4"])

    def build(r, w):
        for pg in r.pages:
            pw, ph = float(pg.mediabox.width), float(pg.mediabox.height)
            if pg.get("/Rotate", 0) % 180:
                pw, ph = ph, pw
            W, H = (th, tw) if (pw > ph) else (tw, th)
            s = min(W / pw, H / ph)
            new = PageObject.create_blank_page(width=W, height=H)
            if pg.get("/Rotate", 0):
                pg.transfer_rotation_to_content()
            x0, y0 = float(pg.mediabox.left), float(pg.mediabox.bottom)
            new.merge_transformed_page(pg, Transformation().translate(-x0, -y0).scale(s, s)
                                       .translate((W - pw * s) / 2, (H - ph * s) / 2))
            w.add_page(new)
    return [_rewrite(f, out_dir, o.get("size", "A4"), o, build) for f in files]


# =========================================================================== OPTIMIZE
COMPRESS = {"কম (সেরা মান)": (200, 85), "মাঝারি (প্রস্তাবিত)": (150, 70), "বেশি (সবচেয়ে ছোট)": (100, 50)}


def tool_compress(files, out_dir, o, progress=None):
    target_dpi, quality = COMPRESS.get(o.get("level", "মাঝারি (প্রস্তাবিত)"), (150, 70))
    made = []
    for f in files:
        before = os.path.getsize(f)
        r = open_reader(f, o.get("password", ""))
        w = PdfWriter(clone_from=r)
        n = len(w.pages)
        for k, pg in enumerate(w.pages):
            _p(progress, k, n, f"পেজ {k + 1}/{n} ছোট করা হচ্ছে")
            page_w_in = float(pg.mediabox.width) / 72.0 or 8.27
            try:
                imgs = list(pg.images)
            except Exception:
                imgs = []
            for img in imgs:
                try:
                    pil = img.image
                    if pil is None or pil.mode in ("RGBA", "LA", "P", "1"):
                        continue
                    if pil.width * pil.height < 40000:
                        continue
                    dpi_now = pil.width / page_w_in
                    if dpi_now > target_dpi * 1.15:
                        sc = target_dpi / dpi_now
                        pil = pil.resize((max(1, int(pil.width * sc)), max(1, int(pil.height * sc))), Image.LANCZOS)
                    if o.get("gray"):
                        pil = pil.convert("L")
                    elif pil.mode not in ("RGB", "L"):
                        pil = pil.convert("RGB")
                    img.replace(pil, quality=quality)
                except Exception:
                    continue
            try:
                pg.compress_content_streams()
            except Exception:
                pass
        out = unique_path(out_dir, stem(f) + "_ছোট.pdf")
        save_writer(w, out)
        if os.path.getsize(out) >= before:  # never return a bigger file
            shutil.copyfile(f, out)
        made.append(out)
    return made


def tool_grayscale(files, out_dir, o, progress=None):
    made = []
    for f in files:
        out = unique_path(out_dir, stem(f) + "_সাদাকালো.pdf")
        if HAVE_FITZ:
            doc = fitz.open(f)
            if doc.needs_pass and not doc.authenticate(o.get("password", "")):
                raise ValueError("পাসওয়ার্ড লাগবে")
            if hasattr(fitz.Page, "recolor"):
                for k, pg in enumerate(doc):
                    _p(progress, k, doc.page_count, f"পেজ {k + 1}")
                    pg.recolor(1)
                doc.save(out, garbage=3, deflate=True)
                doc.close()
                made.append(out)
                continue
            doc.close()
        o2 = dict(o, gray=True, level="কম (সেরা মান)")
        made += tool_compress([f], out_dir, o2, progress)
        os.replace(made[-1], out)
        made[-1] = out
    return made


def tool_repair(files, out_dir, o, progress=None):
    made = []
    for f in files:
        out = unique_path(out_dir, stem(f) + "_মেরামত.pdf")
        if HAVE_FITZ:
            doc = fitz.open(f)
            if doc.needs_pass and not doc.authenticate(o.get("password", "")):
                raise ValueError("পাসওয়ার্ড লাগবে")
            doc.save(out, garbage=4, deflate=True, clean=True)
            doc.close()
        else:
            r = open_reader(f, o.get("password", ""))
            w = PdfWriter(clone_from=r)
            save_writer(w, out)
        made.append(out)
    return made


def tool_flatten(files, out_dir, o, progress=None):
    _need_fitz("ফর্ম ফ্ল্যাট")
    made = []
    for f in files:
        doc = fitz.open(f)
        if hasattr(doc, "bake"):
            doc.bake(annots=True, widgets=True)
        else:
            raise RuntimeError("এই PyMuPDF ভার্সনে flatten সুবিধা নেই")
        out = unique_path(out_dir, stem(f) + "_ফ্ল্যাট.pdf")
        doc.save(out, garbage=3, deflate=True)
        doc.close()
        made.append(out)
    return made


# =========================================================================== SECURITY
def tool_protect(files, out_dir, o, progress=None):
    upw = o.get("user_pw", "")
    if not upw:
        raise ValueError("খোলার পাসওয়ার্ড দিন")
    opw = o.get("owner_pw") or upw + "#tis"
    from pypdf.constants import UserAccessPermissions as P
    perms = P(0)
    if o.get("allow_print", True):
        perms |= P.PRINT | P.PRINT_TO_REPRESENTATION
    if o.get("allow_copy", False):
        perms |= P.EXTRACT | P.EXTRACT_TEXT_AND_GRAPHICS
    if o.get("allow_edit", False):
        perms |= P.MODIFY | P.ADD_OR_MODIFY | P.FILL_FORM_FIELDS | P.ASSEMBLE_DOC
    made = []
    if HAVE_FITZ:
        perm = fitz.PDF_PERM_ACCESSIBILITY
        if o.get("allow_print", True):
            perm |= fitz.PDF_PERM_PRINT | fitz.PDF_PERM_PRINT_HQ
        if o.get("allow_copy", False):
            perm |= fitz.PDF_PERM_COPY
        if o.get("allow_edit", False):
            perm |= fitz.PDF_PERM_MODIFY | fitz.PDF_PERM_ANNOTATE | fitz.PDF_PERM_FORM | fitz.PDF_PERM_ASSEMBLE
        for f in files:
            doc = _open_fitz(f, o)
            out = unique_path(out_dir, stem(f) + "_সুরক্ষিত.pdf")
            doc.save(out, garbage=3, deflate=True, encryption=fitz.PDF_ENCRYPT_AES_256,
                     owner_pw=opw, user_pw=upw, permissions=perm)
            doc.close()
            made.append(out)
        return made
    for f in files:
        r = open_reader(f, o.get("password", ""))
        w = PdfWriter(clone_from=r)
        w.encrypt(user_password=upw, owner_password=opw, algorithm="AES-256", permissions_flag=perms)
        with open(unique_path(out_dir, stem(f) + "_সুরক্ষিত.pdf"), "wb") as fh:
            w.write(fh)
            made.append(fh.name)
    return made


def tool_unlock(files, out_dir, o, progress=None):
    made = []
    for f in files:
        if HAVE_FITZ:
            doc = fitz.open(f)
            if doc.needs_pass and not doc.authenticate(o.get("password", "")):
                raise ValueError(f"'{os.path.basename(f)}': পাসওয়ার্ড ভুল। এই টুল শুধু জানা পাসওয়ার্ড দিয়ে লক খোলে।")
            out = unique_path(out_dir, stem(f) + "_আনলক.pdf")
            doc.save(out, garbage=3, deflate=True, encryption=fitz.PDF_ENCRYPT_NONE)
            doc.close()
            made.append(out)
            continue
        r = PdfReader(f, strict=False)
        if r.is_encrypted and not r.decrypt(o.get("password", "")):
            raise ValueError(f"'{os.path.basename(f)}': পাসওয়ার্ড ভুল। এই টুল শুধু জানা পাসওয়ার্ড দিয়ে লক খোলে।")
        w = PdfWriter(clone_from=r)
        made.append(save_writer(w, unique_path(out_dir, stem(f) + "_আনলক.pdf")))
    return made


def tool_metadata(files, out_dir, o, progress=None):
    made = []
    for f in files:
        r = open_reader(f, o.get("password", ""))
        w = PdfWriter(clone_from=r)
        if o.get("clear"):
            w.metadata = None
            md = {"/Producer": "TIS OCR Pro"}
        else:
            md = {}
            for key, pdfkey in (("title", "/Title"), ("author", "/Author"), ("subject", "/Subject"),
                                ("keywords", "/Keywords")):
                if (o.get(key) or "").strip():
                    md[pdfkey] = o[key].strip()
        w.add_metadata(md)
        made.append(save_writer(w, unique_path(out_dir, stem(f) + "_তথ্য.pdf")))
    return made


# =========================================================================== EDIT (PyMuPDF: Bangla shaping)
def _textbox_pdf(text, font_pt, color, bold=False, opacity=1.0):
    """One-page PDF containing shaped text (Bangla OK), tightly cropped."""
    d = fitz.open()
    pg = d.new_page(width=2000, height=font_pt * 3)
    css = (f"* {{font-family: 'Nirmala UI', sans-serif; font-size:{font_pt}px; color:{color};"
           f" font-weight:{'bold' if bold else 'normal'}; white-space: nowrap; margin:0}}")
    html = f"<span>{_html_escape(text)}</span>"
    try:
        pg.insert_htmlbox(pg.rect, html, css=css, archive=_font_archive(), opacity=opacity)
    except TypeError:
        pg.insert_htmlbox(pg.rect, html, css=css, archive=_font_archive())
    box = None
    try:  # measure what was really painted (shaped Bangla can be wider than the word boxes)
        z = 0.5
        pix = pg.get_pixmap(matrix=fitz.Matrix(z, z), alpha=True)
        alpha = Image.frombytes("RGBA", (pix.width, pix.height), pix.samples).split()[3]
        bb = alpha.getbbox()
        if bb:
            box = fitz.Rect(max(bb[0] / z - 6, 0), max(bb[1] / z - 6, 0), bb[2] / z + 6, bb[3] / z + 6)
    except Exception:
        box = None
    if box is None:
        words = pg.get_text("words")
        if words:
            box = fitz.Rect(0, 0, max(w[2] for w in words) + font_pt, max(w[3] for w in words) + 6)
    if box is not None:
        pg.set_cropbox(box & pg.rect)
    return d


_ARCH = None


def _font_archive():
    global _ARCH
    if _ARCH is None:
        _ARCH = fitz.Archive()
        fd = os.path.join(os.environ.get("WINDIR", r"C:\Windows"), "Fonts")
        if os.path.isdir(fd):
            _ARCH.add(fd)
    return _ARCH


def _save_fitz(doc, out):
    try:
        doc.subset_fonts()  # keep only used glyphs -> small files
    except Exception:
        pass
    doc.save(out, garbage=4, deflate=True)
    doc.close()
    return out


def _open_fitz(f, o):
    doc = fitz.open(f)
    if doc.needs_pass and not doc.authenticate(o.get("password", "")):
        raise ValueError("পাসওয়ার্ড লাগবে: " + os.path.basename(f))
    return doc


def tool_watermark(files, out_dir, o, progress=None):
    _need_fitz("ওয়াটারমার্ক")
    text = (o.get("text") or "").strip()
    img_path = (o.get("image") or "").strip()
    if not text and not img_path:
        raise ValueError("ওয়াটারমার্কের লেখা বা ছবি দিন")
    op = max(5, min(100, int(o.get("opacity", 25)))) / 100.0
    angle = int(o.get("angle", 45))
    size = int(o.get("size", 60))
    made = []
    for f in files:
        doc = _open_fitz(f, o)
        sel = set(parse_pages(o.get("pages"), doc.page_count))
        if text:
            src = _textbox_pdf(text, size, o.get("color", "#9e9e9e"), bold=True, opacity=op)
            cb = src[0].cropbox
        for k, pg in enumerate(doc):
            if k not in sel:
                continue
            _p(progress, k, doc.page_count, f"পেজ {k + 1}")
            R = pg.rect
            if text:
                th = math.radians(angle % 180)
                c, s_ = abs(math.cos(th)), abs(math.sin(th))
                ratio = cb.height / cb.width
                fit = min(0.85 * R.width / (c + ratio * s_), 0.85 * R.height / (s_ + ratio * c))
                L = min(cb.width * 1.0, fit)
                bw, bh = L * c + L * ratio * s_, L * s_ + L * ratio * c
                rect = fitz.Rect((R.width - bw) / 2, (R.height - bh) / 2, (R.width + bw) / 2, (R.height + bh) / 2)
                pg.show_pdf_page(rect, src, 0, rotate=angle, overlay=not o.get("behind", False))
            if img_path:
                iw = R.width * 0.5
                rect = fitz.Rect(R.width / 2 - iw / 2, R.height / 2 - iw / 2, R.width / 2 + iw / 2, R.height / 2 + iw / 2)
                im = Image.open(img_path).convert("RGBA")
                alpha = im.split()[3].point(lambda a: int(a * op))
                im.putalpha(alpha)
                buf = io.BytesIO(); im.save(buf, "PNG")
                pg.insert_image(rect, stream=buf.getvalue(), keep_proportion=True,
                                overlay=not o.get("behind", False))
        made.append(_save_fitz(doc, unique_path(out_dir, stem(f) + "_ওয়াটারমার্ক.pdf")))
    return made


POSITIONS = ["নিচে মাঝখানে", "নিচে ডানে", "নিচে বামে", "উপরে মাঝখানে", "উপরে ডানে", "উপরে বামে"]


def _place(R, pos, w, h, margin=24):
    x = {"বামে": margin, "ডানে": R.width - margin - w}.get(pos.split()[-1], (R.width - w) / 2)
    y = margin if pos.startswith("উপরে") else R.height - margin - h
    return fitz.Rect(x, y, x + w, y + h)


def _stamp_text(pg, text, pos, size, color, margin=24):
    src = _textbox_pdf(text, size, color)
    cb = src[0].cropbox
    pg.show_pdf_page(_place(pg.rect, pos, cb.width, cb.height, margin), src, 0, overlay=True)
    src.close()


def tool_page_numbers(files, out_dir, o, progress=None):
    _need_fitz("পৃষ্ঠা নম্বর")
    fmt = o.get("format", "{n}")
    start = int(o.get("start", 1) or 1)
    made = []
    for f in files:
        doc = _open_fitz(f, o)
        total = doc.page_count
        sel = parse_pages(o.get("pages"), total)
        for k, i in enumerate(sel):
            _p(progress, k, len(sel), f"পেজ {i + 1}")
            n = start + k
            label = fmt.replace("{n}", str(n)).replace("{total}", str(len(sel) + start - 1))
            if o.get("bangla_digits"):
                label = label.translate(BN_DIGITS)
            _stamp_text(doc[i], label, o.get("position", POSITIONS[0]), int(o.get("size", 11)), "#222222")
        made.append(_save_fitz(doc, unique_path(out_dir, stem(f) + "_পৃষ্ঠা_নম্বর.pdf")))
    return made


def tool_header_footer(files, out_dir, o, progress=None):
    _need_fitz("হেডার/ফুটার")
    head, foot = (o.get("header") or "").strip(), (o.get("footer") or "").strip()
    if not head and not foot:
        raise ValueError("হেডার বা ফুটারের লেখা দিন")
    size = int(o.get("size", 10))
    made = []
    for f in files:
        doc = _open_fitz(f, o)
        for k in parse_pages(o.get("pages"), doc.page_count):
            pg = doc[k]
            _p(progress, k, doc.page_count, f"পেজ {k + 1}")
            if head:
                _stamp_text(pg, head, "উপরে " + o.get("align", "মাঝখানে"), size, "#333333", 18)
            if foot:
                _stamp_text(pg, foot, "নিচে " + o.get("align", "মাঝখানে"), size, "#333333", 18)
        made.append(_save_fitz(doc, unique_path(out_dir, stem(f) + "_হেডার_ফুটার.pdf")))
    return made


def tool_sign(files, out_dir, o, progress=None):
    _need_fitz("স্বাক্ষর/সিল")
    img = (o.get("image") or "").strip()
    if not img or not os.path.exists(img):
        raise ValueError("স্বাক্ষর বা সিলের ছবি বাছাই করুন (PNG হলে ভালো)")
    width = float(o.get("width_mm", 40)) * 72 / 25.4
    with Image.open(img) as im:
        ratio = im.height / im.width
        rgba = im.convert("RGBA")
        if o.get("remove_white", True):  # make white background transparent
            px = [(r, g, b, 0 if r > 235 and g > 235 and b > 235 else a) for r, g, b, a in rgba.getdata()]
            rgba.putdata(px)
        buf = io.BytesIO(); rgba.save(buf, "PNG"); data = buf.getvalue()
    made = []
    for f in files:
        doc = _open_fitz(f, o)
        default = str(doc.page_count)  # last page
        for k in parse_pages(o.get("pages") or default, doc.page_count):
            pg = doc[k]
            rect = _place(pg.rect, o.get("position", "নিচে ডানে"), width, width * ratio, 36)
            pg.insert_image(rect, stream=data, keep_proportion=True, overlay=True)
        made.append(_save_fitz(doc, unique_path(out_dir, stem(f) + "_স্বাক্ষরিত.pdf")))
    return made


# =========================================================================== INFO
def _page_texts(path, password=""):
    if HAVE_FITZ:
        d = fitz.open(path)
        if d.needs_pass:
            d.authenticate(password)
        t = [p.get_text() for p in d]
        d.close()
        return t
    r = open_reader(path, password)
    return [(p.extract_text() or "") for p in r.pages]


def tool_compare(files, out_dir, o, progress=None):
    if len(files) != 2:
        raise ValueError("ঠিক দুটি PDF দিন")
    a, b = (_page_texts(f, o.get("password", "")) for f in files)
    la = [l for t in a for l in t.splitlines() if l.strip()]
    lb = [l for t in b for l in t.splitlines() if l.strip()]
    sm = difflib.SequenceMatcher(None, la, lb)
    ratio = sm.ratio() * 100
    html = difflib.HtmlDiff(wrapcolumn=70).make_file(la, lb, os.path.basename(files[0]), os.path.basename(files[1]),
                                                     context=bool(o.get("only_changes", True)), numlines=2)
    html = html.replace("<head>", "<head><meta charset='utf-8'><style>body{font-family:'Nirmala UI',sans-serif}"
                                  "</style>", 1)
    html = html.replace("<body>", f"<body><h2>TIS OCR Pro — PDF তুলনা</h2><p>মিল: <b>{ratio:.1f}%</b> | "
                                  f"পেজ: {len(a)} বনাম {len(b)} | লাইন: {len(la)} বনাম {len(lb)}</p>", 1)
    out = unique_path(out_dir, f"তুলনা_{stem(files[0])}_বনাম_{stem(files[1])}.html")
    with open(out, "w", encoding="utf-8") as fh:
        fh.write(html)
    return [out]


def tool_extract_images(files, out_dir, o, progress=None):
    made = []
    min_px = int(o.get("min_size", 50))
    for f in files:
        r = open_reader(f, o.get("password", ""))
        folder = unique_path(out_dir, stem(f) + "_ছবিগুলো")
        os.makedirs(folder)
        seen = set()
        for k, pg in enumerate(r.pages):
            _p(progress, k, len(r.pages), f"পেজ {k + 1}")
            try:
                imgs = list(pg.images)
            except Exception:
                continue
            for j, img in enumerate(imgs):
                try:
                    data = img.data
                    h = hash(data)
                    if h in seen:
                        continue
                    seen.add(h)
                    pil = img.image
                    if pil.width < min_px or pil.height < min_px:
                        continue
                    ext = os.path.splitext(img.name)[1].lower() or ".png"
                    out = os.path.join(folder, f"page{k + 1:03d}_img{j + 1}{ext}")
                    if ext in (".jpg", ".jpeg", ".png", ".jp2"):
                        with open(out, "wb") as fh:
                            fh.write(data)
                    else:
                        out = out.rsplit(".", 1)[0] + ".png"
                        pil.save(out)
                    made.append(out)
                except Exception:
                    continue
        if not os.listdir(folder):
            os.rmdir(folder)
    if not made:
        raise ValueError("কোনো ছবি পাওয়া যায়নি (স্ক্যান করা PDF হলে 'PDF → ছবি' টুল ব্যবহার করুন)")
    return made


def tool_info(files, out_dir, o, progress=None):
    lines = []
    for f in files:
        r = PdfReader(f, strict=False)
        enc = r.is_encrypted
        if enc:
            r.decrypt(o.get("password", ""))
        md = r.metadata or {}
        p0 = r.pages[0]
        w_mm = float(p0.mediabox.width) * 25.4 / 72
        h_mm = float(p0.mediabox.height) * 25.4 / 72
        txt = (p0.extract_text() or "").strip()
        n_img = 0
        for pg in r.pages[:20]:
            try:
                n_img += len(pg.images)
            except Exception:
                pass
        lines += [f"■ {os.path.basename(f)}",
                  f"   আকার: {os.path.getsize(f) / 1024 / 1024:.2f} MB   |   পেজ: {len(r.pages)}   |   PDF {r.pdf_header[-3:]}",
                  f"   পেজের মাপ: {w_mm:.0f} × {h_mm:.0f} mm   |   পাসওয়ার্ড: {'আছে' if enc else 'নেই'}",
                  f"   লেখা আছে (১ম পেজ): {'হ্যাঁ' if len(txt) > 20 else 'না — স্ক্যান করা, OCR দরকার'}"
                  f"   |   ছবি (প্রথম ২০ পেজে): {n_img}",
                  f"   শিরোনাম: {md.get('/Title', '-')}   |   লেখক: {md.get('/Author', '-')}"
                  f"   |   তৈরি: {md.get('/Producer', '-')}"]
    return ["\n".join(lines)]  # shown in the log, no file


# =========================================================================== registry
# field: (key, label, type, default, extra)   type: text|password|int|choice|check|image|note
MODES = ["BV+EV", "BV", "EV"]
PW = ("password", "PDF-এর পাসওয়ার্ড (থাকলে)", "password", "", None)
PAGES = ("pages", "পেজ (খালি = সব)", "text", "", "যেমন 1-3,7,odd,even")

TOOLS = [
    # ---------- কনভার্ট
    dict(id="office2pdf", cat="কনভার্ট", icon="W", color="#2b579a", name="Word / Excel / PPT → PDF",
         desc="Word, Excel, PowerPoint, Text ফাইল PDF বানায় (Office থাকলে হুবহু লেআউট)",
         inputs=OFFICE_EXT, multi=True, fn=tool_office_to_pdf,
         fields=[("merge", "সবগুলো মিলে একটি PDF", "check", False, None)]),
    dict(id="img2pdf", cat="কনভার্ট", icon="▣", color="#c2185b", name="ছবি → PDF",
         desc="JPG, PNG, TIFF ইত্যাদি ছবি থেকে PDF (একসাথে বা আলাদা)",
         inputs=IMAGE_EXT, multi=True, fn=tool_images_to_pdf,
         fields=[("size", "পেজের মাপ", "choice", "A4", ["A4", "Letter", "Legal", "A5", "ছবির মাপ"]),
                 ("orient", "দিক", "choice", "auto", ["auto", "লম্বালম্বি", "আড়াআড়ি"]),
                 ("margin", "মার্জিন (mm)", "int", 10, None),
                 ("fit", "ছবি বসানো", "choice", "fit", ["fit", "ছোট ছবি বড় করবে না"]),
                 ("separate", "প্রতিটি ছবি আলাদা PDF", "check", False, None)]),
    dict(id="any2pdf", cat="কনভার্ট", icon="⊕", color="#00897b", name="সব ফাইল মিলিয়ে এক PDF",
         desc="PDF, Word, Excel, PPT, ছবি — তালিকার ক্রমে একটিতে জোড়া লাগায়",
         inputs=(".pdf",) + OFFICE_EXT + IMAGE_EXT, multi=True, fn=tool_merge,
         fields=[("name", "নতুন ফাইলের নাম", "text", "জোড়া_লাগানো", None)]),
    dict(id="pdf2img", cat="কনভার্ট", icon="◩", color="#ef6c00", name="PDF → ছবি",
         desc="প্রতিটি পেজ JPG বা PNG ছবি হিসেবে সেভ করে",
         inputs=(".pdf",), multi=True, fn=tool_pdf_to_images,
         fields=[("format", "ফরম্যাট", "choice", "JPG", ["JPG", "PNG"]),
                 ("dpi", "রেজোলিউশন (DPI)", "choice", "150", ["96", "150", "200", "300", "600"]), PAGES, PW]),
    dict(id="pdf2word", cat="কনভার্ট", icon="✎", color="#1565c0", name="PDF → Word",
         desc="Edit করার মতো Word ফাইল; স্ক্যান করা পেজ নিজে থেকেই OCR করে",
         inputs=(".pdf",) + IMAGE_EXT, multi=True, fn=tool_pdf_to_word,
         fields=[("mode", "ভাষা", "choice", "BV+EV", MODES), PAGES]),
    dict(id="pdf2txt", cat="কনভার্ট", icon="T", color="#546e7a", name="PDF → Text",
         desc="লেআউট ঠিক রেখে সাধারণ text ফাইল",
         inputs=(".pdf",) + IMAGE_EXT, multi=True, fn=tool_pdf_to_text,
         fields=[("mode", "ভাষা", "choice", "BV+EV", MODES), PAGES]),
    # ---------- সাজানো
    dict(id="merge", cat="সাজানো", icon="⧉", color="#2e7d32", name="PDF জোড়া লাগানো",
         desc="একাধিক PDF তালিকার ক্রমে একটি ফাইলে (▲▼ দিয়ে ক্রম বদলান)",
         inputs=(".pdf",), multi=True, fn=tool_merge,
         fields=[("name", "নতুন ফাইলের নাম", "text", "জোড়া_লাগানো", None), PW]),
    dict(id="split", cat="সাজানো", icon="✂", color="#6a1b9a", name="PDF ভাগ করা",
         desc="প্রতি পেজ আলাদা, প্রতি N পেজে, বা নিজের রেঞ্জে ভাগ",
         inputs=(".pdf",), multi=True, fn=tool_split,
         fields=[("how", "কীভাবে ভাগ", "choice", "প্রতিটি পেজ আলাদা",
                  ["প্রতিটি পেজ আলাদা", "প্রতি N পেজে একটি ফাইল", "নিজের রেঞ্জ"]),
                 ("n", "N (পেজ সংখ্যা)", "int", 2, None),
                 ("ranges", "নিজের রেঞ্জ", "text", "", "যেমন 1-3;4-8;9-"), PW]),
    dict(id="extract", cat="সাজানো", icon="⇲", color="#00838f", name="পেজ বের করা",
         desc="নির্দিষ্ট পেজগুলো নিয়ে নতুন PDF", inputs=(".pdf",), multi=True, fn=tool_extract,
         fields=[("pages", "কোন পেজ", "text", "", "যেমন 2-5,9"), PW]),
    dict(id="delete", cat="সাজানো", icon="⌫", color="#c62828", name="পেজ মুছে ফেলা",
         desc="অপ্রয়োজনীয় পেজ বাদ দিয়ে নতুন PDF", inputs=(".pdf",), multi=True, fn=tool_delete,
         fields=[("pages", "কোন পেজ মুছবেন", "text", "", "যেমন 1,4-6"), PW]),
    dict(id="rotate", cat="সাজানো", icon="⟳", color="#f9a825", name="পেজ ঘোরানো",
         desc="সব বা নির্দিষ্ট পেজ 90°/180° ঘোরায়", inputs=(".pdf",), multi=True, fn=tool_rotate,
         fields=[("angle", "কোন দিকে", "choice", "ডানে 90°", ["ডানে 90°", "বামে 90°", "উল্টো 180°"]), PAGES, PW]),
    dict(id="reorder", cat="সাজানো", icon="⇅", color="#5d4037", name="পেজ সাজানো",
         desc="পেজের ক্রম বদলান বা উল্টো করুন", inputs=(".pdf",), multi=True, fn=tool_reorder,
         fields=[("order", "নতুন ক্রম", "text", "", "যেমন 3,1,2,4-"),
                 ("keep_rest", "বাকি পেজগুলো শেষে রাখুন", "check", True, None),
                 ("reverse", "পুরোটা উল্টো ক্রমে", "check", False, None), PW]),
    dict(id="resize", cat="সাজানো", icon="⬚", color="#455a64", name="পেজের মাপ বদলানো",
         desc="সব পেজ A4/Letter/Legal মাপে আনে", inputs=(".pdf",), multi=True, fn=tool_resize,
         fields=[("size", "নতুন মাপ", "choice", "A4", ["A4", "Letter", "Legal", "A5"]), PW]),
    # ---------- অপটিমাইজ
    dict(id="compress", cat="অপটিমাইজ", icon="⇩", color="#d84315", name="PDF ছোট করা",
         desc="ছবির মান ঠিক রেখে ফাইলের আকার কমায়", inputs=(".pdf",), multi=True, fn=tool_compress,
         fields=[("level", "কতটা ছোট", "choice", "মাঝারি (প্রস্তাবিত)", list(COMPRESS)),
                 ("gray", "ছবি সাদাকালো করুন", "check", False, None), PW]),
    dict(id="gray", cat="অপটিমাইজ", icon="◐", color="#424242", name="সাদাকালো করা",
         desc="রঙিন PDF-কে গ্রেস্কেল বানায় (প্রিন্টে কালি বাঁচে)", inputs=(".pdf",), multi=True,
         fn=tool_grayscale, fields=[PW]),
    dict(id="repair", cat="অপটিমাইজ", icon="⚒", color="#6d4c41", name="মেরামত ও অপটিমাইজ",
         desc="ভাঙা বা খুলতে সমস্যা হওয়া PDF ঠিক করার চেষ্টা", inputs=(".pdf",), multi=True,
         fn=tool_repair, fields=[PW]),
    dict(id="flatten", cat="অপটিমাইজ", icon="▤", color="#7b1fa2", name="ফর্ম ফ্ল্যাট করা",
         desc="পূরণ করা ফর্ম ও মন্তব্য স্থায়ী লেখায় পরিণত করে", inputs=(".pdf",), multi=True,
         fn=tool_flatten, fields=[]),
    # ---------- নিরাপত্তা
    dict(id="protect", cat="নিরাপত্তা", icon="⚿", color="#b71c1c", name="পাসওয়ার্ড দেওয়া",
         desc="AES-256 এনক্রিপশন; প্রিন্ট/কপি/এডিট অনুমতি ঠিক করুন", inputs=(".pdf",), multi=True,
         fn=tool_protect,
         fields=[("user_pw", "খোলার পাসওয়ার্ড", "password", "", None),
                 ("owner_pw", "মালিকের পাসওয়ার্ড (ঐচ্ছিক)", "password", "", None),
                 ("allow_print", "প্রিন্ট করতে দিন", "check", True, None),
                 ("allow_copy", "লেখা কপি করতে দিন", "check", False, None),
                 ("allow_edit", "এডিট করতে দিন", "check", False, None)]),
    dict(id="unlock", cat="নিরাপত্তা", icon="⚷", color="#388e3c", name="পাসওয়ার্ড সরানো",
         desc="জানা পাসওয়ার্ড দিয়ে খুলে পাসওয়ার্ড ছাড়া কপি বানায়", inputs=(".pdf",), multi=True,
         fn=tool_unlock, fields=[("password", "বর্তমান পাসওয়ার্ড", "password", "", None)]),
    dict(id="meta", cat="নিরাপত্তা", icon="ⓘ", color="#0277bd", name="মেটাডাটা সম্পাদনা",
         desc="শিরোনাম, লেখক, বিষয় বদলান বা সব গোপন তথ্য মুছুন", inputs=(".pdf",), multi=True,
         fn=tool_metadata,
         fields=[("title", "শিরোনাম", "text", "", None), ("author", "লেখক", "text", "", None),
                 ("subject", "বিষয়", "text", "", None), ("keywords", "কীওয়ার্ড", "text", "", None),
                 ("clear", "সব মেটাডাটা মুছে ফেলুন", "check", False, None), PW]),
    # ---------- এডিট
    dict(id="watermark", cat="এডিট", icon="≋", color="#00695c", name="ওয়াটারমার্ক",
         desc="বাংলা/English লেখা বা লোগো আড়াআড়ি বসায়", inputs=(".pdf",), multi=True, fn=tool_watermark,
         fields=[("text", "লেখা", "text", "TIS Academy", None), ("image", "অথবা লোগো ছবি", "image", "", None),
                 ("size", "লেখার আকার", "int", 60, None), ("opacity", "গাঢ়ত্ব % (5-100)", "int", 25, None),
                 ("angle", "কোণ (ডিগ্রি)", "choice", "45", ["0", "30", "45", "60", "90"]),
                 ("color", "রং", "choice", "#9e9e9e", ["#9e9e9e", "#c62828", "#1565c0", "#2e7d32", "#000000"]),
                 ("behind", "লেখার পেছনে বসান", "check", False, None), PAGES, PW]),
    dict(id="pagenum", cat="এডিট", icon="#", color="#283593", name="পৃষ্ঠা নম্বর",
         desc="বাংলা বা ইংরেজি অঙ্কে পৃষ্ঠা নম্বর বসায়", inputs=(".pdf",), multi=True, fn=tool_page_numbers,
         fields=[("position", "অবস্থান", "choice", POSITIONS[0], POSITIONS),
                 ("format", "ধরন", "choice", "{n}", ["{n}", "পৃষ্ঠা {n}", "পৃষ্ঠা {n} / {total}",
                                                       "Page {n}", "Page {n} of {total}", "- {n} -"]),
                 ("bangla_digits", "বাংলা অঙ্ক (১, ২, ৩)", "check", True, None),
                 ("start", "শুরুর নম্বর", "int", 1, None), ("size", "আকার", "int", 11, None), PAGES, PW]),
    dict(id="headfoot", cat="এডিট", icon="☰", color="#4e342e", name="হেডার ও ফুটার",
         desc="প্রতিটি পেজের উপরে/নিচে লেখা যোগ", inputs=(".pdf",), multi=True, fn=tool_header_footer,
         fields=[("header", "হেডার লেখা", "text", "", None), ("footer", "ফুটার লেখা", "text", "", None),
                 ("align", "অবস্থান", "choice", "মাঝখানে", ["মাঝখানে", "বামে", "ডানে"]),
                 ("size", "আকার", "int", 10, None), PAGES, PW]),
    dict(id="sign", cat="এডিট", icon="✍", color="#1a237e", name="স্বাক্ষর / সিল বসানো",
         desc="স্বাক্ষর বা সিলের ছবি নির্দিষ্ট পেজে বসায় (সাদা ব্যাকগ্রাউন্ড স্বচ্ছ হয়)",
         inputs=(".pdf",), multi=True, fn=tool_sign,
         fields=[("image", "স্বাক্ষর/সিলের ছবি", "image", "", None),
                 ("position", "অবস্থান", "choice", "নিচে ডানে", POSITIONS),
                 ("width_mm", "প্রস্থ (mm)", "int", 40, None),
                 ("pages", "কোন পেজে (খালি = শেষ পেজ)", "text", "", None),
                 ("remove_white", "সাদা ব্যাকগ্রাউন্ড সরান", "check", True, None), PW]),
    # ---------- তথ্য
    dict(id="compare", cat="তুলনা ও তথ্য", icon="⇄", color="#ad1457", name="দুই PDF তুলনা",
         desc="দুটি PDF-এর লেখার পার্থক্য রঙ দিয়ে দেখায় (HTML রিপোর্ট)", inputs=(".pdf",), multi=True,
         fn=tool_compare, fields=[("only_changes", "শুধু পার্থক্যগুলো দেখান", "check", True, None), PW]),
    dict(id="extractimg", cat="তুলনা ও তথ্য", icon="⛶", color="#e65100", name="ছবি বের করা",
         desc="PDF-এর ভেতরের সব ছবি আসল মানে সেভ করে", inputs=(".pdf",), multi=True,
         fn=tool_extract_images, fields=[("min_size", "সর্বনিম্ন আকার (px)", "int", 50, None), PW]),
    dict(id="info", cat="তুলনা ও তথ্য", icon="?", color="#37474f", name="PDF তথ্য দেখা",
         desc="পেজ, মাপ, আকার, পাসওয়ার্ড, স্ক্যান কিনা — সব তথ্য", inputs=(".pdf",), multi=True,
         fn=tool_info, fields=[PW], text_result=True),
]
TOOL_BY_ID = {t["id"]: t for t in TOOLS}


def run_tool(tool_id, files, out_dir, opts, progress=None):
    t = TOOL_BY_ID[tool_id]
    files = [f for f in files if f.lower().endswith(tuple(t["inputs"]))]
    if not files:
        raise ValueError("এই টুলের জন্য উপযুক্ত ফাইল নেই: " + ", ".join(t["inputs"][:8]))
    if tool_id == "compare" and len(files) != 2:
        raise ValueError("তুলনার জন্য ঠিক দুটি PDF দিন")
    opts = {**{fld[0]: fld[3] for fld in t["fields"]}, **(opts or {})}
    return t["fn"](files, out_dir, opts, progress)


# =========================================================================== self test
def selftest(out_dir):
    """Runs every tool on generated samples. Writes selftest_report.txt and returns it."""
    import time
    import traceback
    from reportlab.pdfgen import canvas
    os.makedirs(out_dir, exist_ok=True)
    smp = os.path.join(out_dir, "samples")
    os.makedirs(smp, exist_ok=True)
    pdf1, pdf2 = os.path.join(smp, "a.pdf"), os.path.join(smp, "b.pdf")
    img1, img2 = os.path.join(smp, "photo.jpg"), os.path.join(smp, "sign.png")
    docx1 = os.path.join(smp, "letter.docx")
    im = Image.new("RGB", (1600, 1000), (30, 120, 200))
    for x in range(0, 1600, 8):
        for y in range(0, 1000, 50):
            im.putpixel((x, y), (255, 220, 0))
    im.save(img1, quality=95, dpi=(300, 300))
    s = Image.new("RGB", (400, 150), "white")
    from PIL import ImageDraw
    ImageDraw.Draw(s).line([(20, 120), (120, 30), (200, 110), (380, 40)], fill="navy", width=8)
    s.save(img2)
    for path, word in ((pdf1, "Alpha"), (pdf2, "Beta")):
        c = canvas.Canvas(path)
        for i in range(1, 6):
            c.setFont("Helvetica", 18)
            c.drawString(72, 760, f"{word} document - page {i}")
            c.drawString(72, 730, "Same line in both files")
            c.drawImage(img1, 72, 300, 400, 250)
            c.showPage()
        c.save()
    try:
        from docx import Document
        d = Document(); d.add_heading("Test letter", 1); d.add_paragraph("আমার সোনার বাংলা — Hello")
        t = d.add_table(rows=2, cols=2); t.cell(0, 0).text = "নাম"; t.cell(0, 1).text = "Value"
        d.save(docx1)
    except Exception:
        docx1 = None

    out = os.path.join(out_dir, "results")
    shutil.rmtree(out, ignore_errors=True)
    os.makedirs(out)
    cases = [
        ("img2pdf", [img1, img2], {}), ("img2pdf", [img1], {"size": "ছবির মাপ", "separate": True}),
        ("office2pdf", [docx1] if docx1 else [], {}),
        ("any2pdf", [pdf1, img1] + ([docx1] if docx1 else []), {}),
        ("pdf2img", [pdf1], {"pages": "1-2"}), ("pdf2word", [pdf1], {"pages": "1"}),
        ("pdf2txt", [pdf1], {"pages": "1-2"}),
        ("merge", [pdf1, pdf2], {}), ("split", [pdf1], {}), ("split", [pdf1], {"how": "প্রতি N পেজে একটি ফাইল", "n": 2}),
        ("split", [pdf1], {"how": "নিজের রেঞ্জ", "ranges": "1-2;3-"}),
        ("extract", [pdf1], {"pages": "2,4"}), ("delete", [pdf1], {"pages": "1"}),
        ("rotate", [pdf1], {"pages": "1-2"}), ("reorder", [pdf1], {"order": "5,1"}),
        ("reorder", [pdf1], {"reverse": True}), ("resize", [pdf1], {"size": "A5"}),
        ("compress", [pdf1], {}), ("gray", [pdf1], {}), ("repair", [pdf1], {}), ("flatten", [pdf1], {}),
        ("protect", [pdf1], {"user_pw": "1234"}), ("meta", [pdf1], {"title": "শিরোনাম", "author": "TIS"}),
        ("meta", [pdf1], {"clear": True}),
        ("watermark", [pdf1], {"text": "TIS Academy নমুনা"}), ("watermark", [pdf1], {"text": "", "image": img2}),
        ("pagenum", [pdf1], {"format": "পৃষ্ঠা {n} / {total}"}),
        ("headfoot", [pdf1], {"header": "তারিকুল ইসলাম (সুমন)", "footer": "TIS Academy"}),
        ("sign", [pdf1], {"image": img2}), ("compare", [pdf1, pdf2], {}),
        ("extractimg", [pdf1], {}), ("info", [pdf1, pdf2], {}),
    ]
    report = [f"TIS OCR Pro self-test  {time.ctime()}  PyMuPDF={'yes' if HAVE_FITZ else 'NO'}"
              f" {getattr(fitz, 'VersionBind', '') if HAVE_FITZ else ''}"]
    ok = 0
    locked = None
    for tid, fl, op in cases:
        t0 = time.time()
        try:
            if not fl:
                raise RuntimeError("sample missing")
            res = run_tool(tid, fl, out, op)
            if tid == "protect":
                locked = res[0]
            okfiles = [r for r in res if TOOL_BY_ID[tid].get("text_result") or os.path.exists(r)]
            assert okfiles, "no output"
            for r in res:
                if r.lower().endswith(".pdf") and os.path.exists(r) and tid != "protect":
                    assert len(PdfReader(r).pages) > 0
            ok += 1
            report.append(f"OK    {tid:11s} {time.time() - t0:5.1f}s  -> {len(res)} file(s)")
        except Exception as e:
            report.append(f"FAIL  {tid:11s} {type(e).__name__}: {e}\n" + traceback.format_exc()[-900:])
    try:
        if HAVE_FITZ:
            d = fitz.open(locked); assert d.needs_pass and d.authenticate("1234"); d.close()
        res = run_tool("unlock", [locked], out, {"password": "1234"})
        assert not PdfReader(res[0]).is_encrypted
        ok += 1
        report.append("OK    unlock")
    except Exception as e:
        report.append(f"FAIL  unlock {e}")
    report.insert(1, f"PASSED {ok}/{len(cases) + 1}")
    txt = "\n".join(report)
    with open(os.path.join(out_dir, "selftest_report.txt"), "w", encoding="utf-8") as fh:
        fh.write(txt)
    return txt


if __name__ == "__main__":
    print(selftest(sys.argv[1] if len(sys.argv) > 1 else os.path.join(tempfile.gettempdir(), "tis_selftest")))

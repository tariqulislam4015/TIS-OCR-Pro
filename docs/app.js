/* TIS OCR Pro — Online version (runs 100% in the browser).
   (c) 2026 Tariqul Islam (Sumon), TIS Academy. MIT License (see repository). */
'use strict';
const REPO = 'tariqulislam4015/TIS-OCR-Pro';
const $ = (id) => document.getElementById(id);
const {PDFDocument, degrees, rgb, StandardFonts} = PDFLib;
pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
const BN_FONT = "'Noto Sans Bengali','Hind Siliguri','Nirmala UI',sans-serif";
const BN_DIG = '০১২৩৪৫৬৭৮৯';
const toBn = (s) => String(s).replace(/[0-9]/g, (d) => BN_DIG[d]);
const fromBn = (s) => String(s).replace(/[০-৯]/g, (d) => BN_DIG.indexOf(d));
const SIZES = {A4: [595.28, 841.89], Letter: [612, 792], Legal: [612, 1008], A5: [419.53, 595.28]};
const isPdf = (f) => /\.pdf$/i.test(f.name) || f.type === 'application/pdf';
const isImg = (f) => /^image\//.test(f.type) || /\.(png|jpe?g|webp|bmp|gif)$/i.test(f.name);
const stem = (n) => n.replace(/\.[^.]+$/, '');

/* ------------------------------------------------------------------ helpers */
function download(data, name, type = 'application/pdf') {
  const blob = data instanceof Blob ? data : new Blob([data], {type});
  const a = document.createElement('a');
  a.href = URL.createObjectURL(blob);
  a.download = name;
  document.body.appendChild(a); a.click(); a.remove();
  setTimeout(() => URL.revokeObjectURL(a.href), 60000);
}
const readBuf = (f) => f.arrayBuffer();

function parsePages(text, n, defAll = true) {
  text = fromBn((text || '').replace(/\s|–/g, (c) => (c === '–' ? '-' : '')));
  if (!text) { if (defAll) return [...Array(n).keys()]; throw new Error('পেজ নম্বর লিখুন'); }
  const out = [];
  for (const part of text.split(',')) {
    if (!part) continue;
    const p = part.toLowerCase();
    if (p === 'odd' || p === 'বিজোড়') { for (let i = 0; i < n; i += 2) out.push(i); continue; }
    if (p === 'even' || p === 'জোড়') { for (let i = 1; i < n; i += 2) out.push(i); continue; }
    if (p.includes('-')) {
      let [a, b] = p.split('-');
      a = a ? +a : 1; b = b ? +b : n;
      const st = b >= a ? 1 : -1;
      for (let i = a; st > 0 ? i <= b : i >= b; i += st) if (i >= 1 && i <= n) out.push(i - 1);
    } else { const i = +p; if (i >= 1 && i <= n) out.push(i - 1); }
  }
  if (!out.length) throw new Error('পেজ নম্বর সঠিক নয়: ' + text);
  return out;
}

async function loadLib(bytes) {
  try { return await PDFDocument.load(bytes, {ignoreEncryption: true}); }
  catch (e) { throw new Error('PDF খোলা যায়নি (পাসওয়ার্ড-সুরক্ষিত বা ভাঙা হতে পারে)'); }
}
const loadJs = (bytes) => pdfjsLib.getDocument({data: new Uint8Array(bytes.slice(0))}).promise;

async function renderPage(jsdoc, i, scale) {
  const page = await jsdoc.getPage(i + 1);
  const vp = page.getViewport({scale});
  const c = document.createElement('canvas');
  c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
  const ctx = c.getContext('2d');
  ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
  await page.render({canvasContext: ctx, viewport: vp}).promise;
  return c;
}
function fileToCanvas(file) {
  return new Promise((res, rej) => {
    const img = new Image();
    img.onload = () => {
      const c = document.createElement('canvas');
      c.width = img.naturalWidth; c.height = img.naturalHeight;
      const ctx = c.getContext('2d');
      ctx.fillStyle = '#fff'; ctx.fillRect(0, 0, c.width, c.height);
      ctx.drawImage(img, 0, 0); URL.revokeObjectURL(img.src); res(c);
    };
    img.onerror = () => rej(new Error('ছবি খোলা যায়নি: ' + file.name));
    img.src = URL.createObjectURL(file);
  });
}
const canvasBytes = (c, type = 'image/jpeg', q = 0.92) =>
  new Promise((r) => c.toBlob((b) => b.arrayBuffer().then((x) => r(new Uint8Array(x))), type, q));

async function embedImageFile(doc, file) {
  if (/jpe?g$/i.test(file.type) || /\.jpe?g$/i.test(file.name)) {
    try { return await doc.embedJpg(await readBuf(file)); } catch (e) { /* fall through (CMYK etc.) */ }
  }
  if (/png$/i.test(file.type)) { try { return await doc.embedPng(await readBuf(file)); } catch (e) { } }
  return doc.embedJpg(await canvasBytes(await fileToCanvas(file)));
}

/** Render text with the browser (correct Bangla shaping) into a transparent PNG. */
async function textImage(text, {px = 40, color = '#222', bold = false, opacity = 1} = {}) {
  const font = `${bold ? 700 : 400} ${px}px ${BN_FONT}`;
  try { await document.fonts.load(font, text); } catch (e) { }
  const m = document.createElement('canvas').getContext('2d');
  m.font = font;
  const w = Math.ceil(m.measureText(text).width) + px, h = Math.ceil(px * 1.6);
  const c = document.createElement('canvas'); c.width = w; c.height = h;
  const ctx = c.getContext('2d');
  ctx.font = font; ctx.fillStyle = color; ctx.globalAlpha = opacity; ctx.textBaseline = 'middle';
  ctx.fillText(text, px / 2, h / 2);
  return {bytes: await canvasBytes(c, 'image/png'), w, h};
}

function place(W, H, pos, w, h, m = 24) {
  const last = pos.split(' ').pop();
  const x = last === 'বামে' ? m : last === 'ডানে' ? W - m - w : (W - w) / 2;
  const y = pos.startsWith('উপরে') ? H - m - h : m;
  return {x, y};
}
const POS = ['নিচে মাঝখানে', 'নিচে ডানে', 'নিচে বামে', 'উপরে মাঝখানে', 'উপরে ডানে', 'উপরে বামে'];
const saveDoc = (doc) => doc.save({useObjectStreams: true});
async function zipFiles(list, name) {
  const z = new JSZip();
  for (const f of list) z.file(f.name, f.data);
  return {data: await z.generateAsync({type: 'blob'}), name, type: 'application/zip'};
}
function loadScript(src) {
  return new Promise((res, rej) => {
    if ([...document.scripts].some((s) => s.src === src)) return res();
    const s = document.createElement('script'); s.src = src; s.onload = res;
    s.onerror = () => rej(new Error('লাইব্রেরি লোড হয়নি — ইন্টারনেট দেখুন')); document.head.appendChild(s);
  });
}

/* ------------------------------------------------------------------ tabs */
document.querySelectorAll('.tab').forEach((b) => b.onclick = () => {
  document.querySelectorAll('.tab').forEach((x) => x.classList.toggle('on', x === b));
  document.querySelectorAll('.panel').forEach((p) => p.classList.toggle('on', p.id === 'tab-' + b.dataset.tab));
});

/* ------------------------------------------------------------------ file lists */
function fileBox(drop, input, listEl, filter, onChange, multi = true) {
  const files = [];
  const draw = () => {
    listEl.innerHTML = '';
    files.forEach((f, i) => {
      const li = document.createElement('li');
      li.innerHTML = `<span>📄 ${f.name} <small style="color:#6b7c74">(${(f.size / 1048576).toFixed(2)} MB)</small></span>`;
      const mk = (t, fn) => { const b = document.createElement('button'); b.textContent = t; b.onclick = fn; li.appendChild(b); };
      if (multi) {
        mk('▲', () => { if (i) { [files[i - 1], files[i]] = [files[i], files[i - 1]]; draw(); } });
        mk('▼', () => { if (i < files.length - 1) { [files[i + 1], files[i]] = [files[i], files[i + 1]]; draw(); } });
      }
      mk('✕', () => { files.splice(i, 1); draw(); });
      listEl.appendChild(li);
    });
    onChange && onChange(files);
  };
  const add = (list) => {
    let bad = 0;
    for (const f of list) { if (filter(f)) { if (!multi) files.length = 0; files.push(f); } else bad++; }
    draw();
    if (bad) alert(bad + ' টি ফাইল এই কাজে চলে না, বাদ দেওয়া হলো');
  };
  drop.onclick = (e) => { if (e.target !== input) input.click(); };
  input.onchange = () => { add(input.files); input.value = ''; };
  drop.ondragover = (e) => { e.preventDefault(); drop.classList.add('over'); };
  drop.ondragleave = () => drop.classList.remove('over');
  drop.ondrop = (e) => { e.preventDefault(); drop.classList.remove('over'); add(e.dataTransfer.files); };
  return files;
}

/* ================================================================== OCR */
let ocrMode = 'ben+eng', ocrWorker = null, ocrWorkerLang = '', ocrCancel = false, ocrOut = null;
document.querySelectorAll('.mode').forEach((m) => m.onclick = () => {
  ocrMode = m.dataset.mode;
  document.querySelectorAll('.mode').forEach((x) => x.classList.toggle('on', x === m));
});
const ocrFiles = fileBox($('ocrDrop'), $('ocrInput'), $('ocrFiles'), (f) => isPdf(f) || isImg(f));
const setOcr = (p, msg, err) => { $('ocrBar').style.width = (p * 100).toFixed(1) + '%'; $('ocrStatus').textContent = msg; $('ocrStatus').classList.toggle('err', !!err); };

async function getWorker(lang, onlog) {
  if (ocrWorker && ocrWorkerLang === lang) return ocrWorker;
  if (ocrWorker) await ocrWorker.terminate();
  ocrWorker = await Tesseract.createWorker(lang.split('+'), 1, {logger: onlog});
  ocrWorkerLang = lang;
  return ocrWorker;
}

$('ocrCancel').onclick = () => { ocrCancel = true; setOcr(0, 'বাতিল করা হচ্ছে...'); };
$('ocrStart').onclick = async () => {
  if (!ocrFiles.length) return alert('আগে PDF বা ছবি যোগ করুন');
  ocrCancel = false; $('ocrStart').disabled = true; $('ocrCancel').disabled = false;
  $('ocrResult').hidden = true;
  const scale = +$('ocrQuality').value;
  let stage = '';
  const t0 = performance.now();
  try {
    setOcr(0.02, 'ভাষার মডেল লোড হচ্ছে... (প্রথমবার একটু সময় লাগে)');
    const worker = await getWorker(ocrMode, (m) => {
      if (m.status === 'recognizing text') setOcr(m.progress * 0.0 + (window._ocrBase || 0) + m.progress * (window._ocrStep || 0), stage);
    });
    // collect jobs
    const jobs = [];
    for (const f of ocrFiles) {
      if (isPdf(f)) {
        const buf = await readBuf(f);
        const js = await loadJs(buf);
        const pages = parsePages($('ocrPages').value, js.numPages);
        let lib = null;
        try { lib = await PDFDocument.load(buf, {ignoreEncryption: true}); } catch (e) { }
        for (const i of pages) jobs.push({f, js, lib, i});
      } else jobs.push({f, img: true});
    }
    const out = await PDFDocument.create();
    let text = '', words = 0, pdfOk = true;
    for (let k = 0; k < jobs.length; k++) {
      if (ocrCancel) throw new Error('বাতিল করা হয়েছে');
      const j = jobs[k];
      stage = `পেজ ${toBn(k + 1)} / ${toBn(jobs.length)} পড়া হচ্ছে — ${j.f.name}`;
      window._ocrBase = k / jobs.length; window._ocrStep = 1 / jobs.length;
      setOcr(k / jobs.length, stage);
      const canvas = j.img ? await fileToCanvas(j.f) : await renderPage(j.js, j.i, scale);
      const rotated = j.lib && j.lib.getPage(j.i).getRotation().angle % 360 !== 0;
      const textOnly = !!(j.lib && !rotated);
      const {data} = await worker.recognize(canvas, {pdfTitle: 'TIS OCR Pro', pdfTextOnly: textOnly}, {text: true, pdf: true});
      text += `\n=============== ${j.img ? j.f.name : 'Page ' + (j.i + 1)} ===============\n\n${(data.text || '').trim()}\n`;
      words += (data.text || '').split(/\s+/).filter(Boolean).length;
      try {
        if (!data.pdf) throw new Error('no pdf');
        const tdoc = await PDFDocument.load(new Uint8Array(data.pdf));
        if (textOnly) {
          const [pg] = await out.copyPages(j.lib, [j.i]);
          out.addPage(pg);
          const [emb] = await out.embedPdf(tdoc, [0]);
          const {width, height} = pg.getSize();
          pg.drawPage(emb, {x: 0, y: 0, width, height});
        } else {
          const [pg] = await out.copyPages(tdoc, [0]);
          out.addPage(pg);
        }
      } catch (e) { pdfOk = false; console.warn('searchable pdf part failed', e); }
    }
    ocrOut = {text: text.trim(), pdf: pdfOk && out.getPageCount() ? await saveDoc(out) : null, name: stem(ocrFiles[0].name) + '_OCR'};
    $('ocrText').value = ocrOut.text;
    $('ocrResult').hidden = false;
    $('dlPdf').disabled = !ocrOut.pdf;
    setOcr(1, `✔ সম্পন্ন — ${toBn(jobs.length)} পেজ, ${toBn(words)} শব্দ, ${toBn(((performance.now() - t0) / 1000).toFixed(1))} সেকেন্ড`);
  } catch (e) {
    console.error(e); setOcr(0, '✖ ' + (e.message || e), true);
  } finally { $('ocrStart').disabled = false; $('ocrCancel').disabled = true; }
};
$('dlPdf').onclick = () => ocrOut && ocrOut.pdf && download(ocrOut.pdf, ocrOut.name + '.pdf');
$('dlTxt').onclick = () => ocrOut && download($('ocrText').value, ocrOut.name + '.txt', 'text/plain;charset=utf-8');
$('dlDoc').onclick = () => {
  if (!ocrOut) return;
  const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
  const body = $('ocrText').value.split('\n').map((l) => `<p>${esc(l) || '&nbsp;'}</p>`).join('');
  const html = `<html xmlns:o="urn:schemas-microsoft-com:office:office" xmlns:w="urn:schemas-microsoft-com:office:word"><head><meta charset="utf-8"><style>p{margin:0 0 4pt;font-family:'Nirmala UI','SolaimanLipi',sans-serif;font-size:12pt}</style></head><body>${body}</body></html>`;
  download('﻿' + html, ocrOut.name + '.doc', 'application/msword');
};
$('copyTxt').onclick = async () => { await navigator.clipboard.writeText($('ocrText').value); $('copyTxt').textContent = '✔ কপি হয়েছে'; setTimeout(() => $('copyTxt').textContent = '📋 কপি', 1500); };

/* ================================================================== PDF TOOLS */
const PW = {k: 'pages', label: 'পেজ', type: 'text', def: '', hint: 'খালি = সব, যেমন 1-3,7,odd'};
const T = [];
const tool = (o) => T.push(o);

/* ---------- কনভার্ট */
tool({id: 'word2pdf', cat: 'কনভার্ট', icon: 'W', color: '#2b579a', name: 'Word → PDF', accept: 'docx', multi: true,
  desc: 'Word (.docx) ফাইল PDF বানায়। টেবিল ও ছবিসহ আসে। হুবহু লেআউটের জন্য Windows ভার্সন ব্যবহার করুন।',
  fields: [], async run(files, o, ui) {
    await loadScript('https://cdn.jsdelivr.net/npm/mammoth@1.8.0/mammoth.browser.min.js');
    await loadScript('https://cdnjs.cloudflare.com/ajax/libs/html2pdf.js/0.10.2/html2pdf.bundle.min.js');
    const outs = [];
    for (let k = 0; k < files.length; k++) {
      ui(k / files.length, 'কনভার্ট হচ্ছে: ' + files[k].name);
      const {value} = await mammoth.convertToHtml({arrayBuffer: await readBuf(files[k])});
      const box = document.createElement('div');
      box.style.cssText = `width:180mm;padding:0;font-family:${BN_FONT};font-size:12pt;line-height:1.5;color:#000;background:#fff`;
      box.innerHTML = value + '<style>table{border-collapse:collapse}td,th{border:1px solid #555;padding:3px 6px}img{max-width:100%}p{margin:0 0 6pt}</style>';
      const blob = await html2pdf().set({margin: 15, image: {type: 'jpeg', quality: 0.95}, html2canvas: {scale: 2, useCORS: true},
        jsPDF: {unit: 'mm', format: 'a4'}, pagebreak: {mode: ['css', 'legacy']}}).from(box).outputPdf('blob');
      outs.push({name: stem(files[k].name) + '.pdf', data: blob});
    }
    return outs.length === 1 ? outs[0] : zipFiles(outs, 'Word_থেকে_PDF.zip');
  }});
tool({id: 'img2pdf', cat: 'কনভার্ট', icon: '▣', color: '#c2185b', name: 'ছবি → PDF', accept: 'img', multi: true,
  desc: 'JPG, PNG, WEBP ইত্যাদি ছবি থেকে PDF (একসাথে এক ফাইলে বা আলাদা)।',
  fields: [{k: 'size', label: 'পেজের মাপ', type: 'select', opts: ['A4', 'Letter', 'Legal', 'A5', 'ছবির মাপ'], def: 'A4'},
    {k: 'margin', label: 'মার্জিন (mm)', type: 'number', def: 10},
    {k: 'separate', label: 'প্রতিটি ছবি আলাদা PDF', type: 'check', def: false}],
  async run(files, o, ui) {
    const m = (+o.margin || 0) * 72 / 25.4;
    const build = async (doc, f) => {
      const img = await embedImageFile(doc, f);
      let W, H;
      if (o.size === 'ছবির মাপ') { W = img.width * 0.75 + 2 * m; H = img.height * 0.75 + 2 * m; }
      else { [W, H] = SIZES[o.size]; if (img.width > img.height) [W, H] = [H, W]; }
      const s = Math.min((W - 2 * m) / img.width, (H - 2 * m) / img.height);
      const pg = doc.addPage([W, H]);
      pg.drawImage(img, {x: (W - img.width * s) / 2, y: (H - img.height * s) / 2, width: img.width * s, height: img.height * s});
    };
    if (o.separate) {
      const outs = [];
      for (let k = 0; k < files.length; k++) {
        ui(k / files.length, files[k].name);
        const d = await PDFDocument.create(); await build(d, files[k]);
        outs.push({name: stem(files[k].name) + '.pdf', data: await saveDoc(d)});
      }
      return outs.length === 1 ? outs[0] : zipFiles(outs, 'ছবি_থেকে_PDF.zip');
    }
    const d = await PDFDocument.create();
    for (let k = 0; k < files.length; k++) { ui(k / files.length, files[k].name); await build(d, files[k]); }
    return {name: stem(files[0].name) + (files.length > 1 ? '_সহ_আরও.pdf' : '.pdf'), data: await saveDoc(d)};
  }});
tool({id: 'merge', cat: 'কনভার্ট', icon: '⊕', color: '#00897b', name: 'PDF ও ছবি জোড়া লাগানো', accept: 'pdfimg', multi: true,
  desc: 'একাধিক PDF আর ছবি তালিকার ক্রমে একটি PDF-এ (▲▼ দিয়ে ক্রম বদলান)।',
  fields: [{k: 'name', label: 'নতুন ফাইলের নাম', type: 'text', def: 'জোড়া_লাগানো'}],
  async run(files, o, ui) {
    const d = await PDFDocument.create();
    for (let k = 0; k < files.length; k++) {
      ui(k / files.length, files[k].name);
      const f = files[k];
      if (isPdf(f)) {
        const src = await loadLib(await readBuf(f));
        (await d.copyPages(src, src.getPageIndices())).forEach((p) => d.addPage(p));
      } else {
        const img = await embedImageFile(d, f);
        let [W, H] = SIZES.A4; if (img.width > img.height) [W, H] = [H, W];
        const s = Math.min((W - 40) / img.width, (H - 40) / img.height);
        d.addPage([W, H]).drawImage(img, {x: (W - img.width * s) / 2, y: (H - img.height * s) / 2, width: img.width * s, height: img.height * s});
      }
    }
    return {name: (o.name || 'জোড়া_লাগানো') + '.pdf', data: await saveDoc(d)};
  }});
tool({id: 'pdf2img', cat: 'কনভার্ট', icon: '◩', color: '#ef6c00', name: 'PDF → ছবি', accept: 'pdf', multi: false,
  desc: 'প্রতিটি পেজ JPG বা PNG ছবি হিসেবে (একাধিক পেজ হলে ZIP)।',
  fields: [{k: 'format', label: 'ফরম্যাট', type: 'select', opts: ['JPG', 'PNG'], def: 'JPG'},
    {k: 'dpi', label: 'রেজোলিউশন (DPI)', type: 'select', opts: ['96', '150', '200', '300'], def: '150'}, PW],
  async run([f], o, ui) {
    const js = await loadJs(await readBuf(f));
    const pages = parsePages(o.pages, js.numPages), png = o.format === 'PNG', outs = [];
    for (let k = 0; k < pages.length; k++) {
      ui(k / pages.length, `পেজ ${toBn(pages[k] + 1)}`);
      const c = await renderPage(js, pages[k], +o.dpi / 72);
      outs.push({name: `${stem(f.name)}_page${String(pages[k] + 1).padStart(3, '0')}.${png ? 'png' : 'jpg'}`,
        data: await canvasBytes(c, png ? 'image/png' : 'image/jpeg', 0.92)});
    }
    if (outs.length === 1) return {...outs[0], type: png ? 'image/png' : 'image/jpeg'};
    return zipFiles(outs, stem(f.name) + '_ছবি.zip');
  }});
tool({id: 'pdf2txt', cat: 'কনভার্ট', icon: 'T', color: '#546e7a', name: 'PDF → Text', accept: 'pdf', multi: false,
  desc: 'PDF-এর ভেতরের লেখা text ফাইলে (স্ক্যান করা PDF হলে OCR ট্যাব ব্যবহার করুন)।', fields: [PW],
  async run([f], o, ui) {
    const js = await loadJs(await readBuf(f)), pages = parsePages(o.pages, js.numPages);
    let out = '', chars = 0;
    for (let k = 0; k < pages.length; k++) {
      ui(k / pages.length, `পেজ ${toBn(pages[k] + 1)}`);
      out += `\n===== Page ${pages[k] + 1} =====\n` + await pageText(js, pages[k]);
    }
    chars = out.replace(/=+ Page \d+ =+|\s/g, '').length;
    if (chars < 10) throw new Error('এই PDF-এ লেখা নেই (স্ক্যান করা)। OCR ট্যাব ব্যবহার করুন।');
    return {name: stem(f.name) + '.txt', data: out.trim(), type: 'text/plain;charset=utf-8'};
  }});
async function pageText(js, i) {
  const tc = await (await js.getPage(i + 1)).getTextContent();
  let lastY = null, s = '';
  for (const it of tc.items) {
    const y = Math.round(it.transform[5]);
    if (lastY !== null && Math.abs(y - lastY) > 3) s += '\n';
    else if (s && !s.endsWith(' ')) s += ' ';
    s += it.str; lastY = y;
  }
  return s.replace(/ +\n/g, '\n');
}

/* ---------- সাজানো */
async function rebuild(f, pick) {
  const src = await loadLib(await readBuf(f));
  const d = await PDFDocument.create();
  const idx = pick(src.getPageCount());
  (await d.copyPages(src, idx)).forEach((p) => d.addPage(p));
  try { d.setTitle(src.getTitle() || ''); d.setAuthor(src.getAuthor() || ''); } catch (e) { }
  return {d, src};
}
tool({id: 'split', cat: 'সাজানো', icon: '✂', color: '#6a1b9a', name: 'PDF ভাগ করা', accept: 'pdf', multi: false,
  desc: 'প্রতি পেজ আলাদা, প্রতি N পেজে, বা নিজের রেঞ্জে ভাগ (ZIP)।',
  fields: [{k: 'how', label: 'কীভাবে', type: 'select', opts: ['প্রতিটি পেজ আলাদা', 'প্রতি N পেজে', 'নিজের রেঞ্জ'], def: 'প্রতিটি পেজ আলাদা'},
    {k: 'n', label: 'N', type: 'number', def: 2}, {k: 'ranges', label: 'নিজের রেঞ্জ', type: 'text', def: '', hint: 'যেমন 1-3;4-8;9-'}],
  async run([f], o, ui) {
    const src = await loadLib(await readBuf(f)), n = src.getPageCount();
    let groups = [];
    if (o.how === 'প্রতিটি পেজ আলাদা') groups = [...Array(n).keys()].map((i) => [i]);
    else if (o.how === 'প্রতি N পেজে') { const s = Math.max(1, +o.n || 2); for (let i = 0; i < n; i += s) groups.push([...Array(Math.min(s, n - i)).keys()].map((x) => x + i)); }
    else { groups = (o.ranges || '').split(/[;|]/).filter((x) => x.trim()).map((r) => parsePages(r, n)); if (!groups.length) throw new Error('রেঞ্জ লিখুন, যেমন 1-3;4-8;9-'); }
    const outs = [];
    for (let k = 0; k < groups.length; k++) {
      ui(k / groups.length, `অংশ ${toBn(k + 1)}`);
      const d = await PDFDocument.create();
      (await d.copyPages(src, groups[k])).forEach((p) => d.addPage(p));
      const g = groups[k], lab = g.length === 1 ? g[0] + 1 : `${g[0] + 1}-${g[g.length - 1] + 1}`;
      outs.push({name: `${stem(f.name)}_p${lab}.pdf`, data: await saveDoc(d)});
    }
    return zipFiles(outs, stem(f.name) + '_ভাগ.zip');
  }});
tool({id: 'extract', cat: 'সাজানো', icon: '⇲', color: '#00838f', name: 'পেজ বের করা', accept: 'pdf', multi: false,
  desc: 'নির্দিষ্ট পেজগুলো নিয়ে নতুন PDF।', fields: [{k: 'pages', label: 'কোন পেজ', type: 'text', def: '', hint: 'যেমন 2-5,9'}],
  async run([f], o) { const {d} = await rebuild(f, (n) => parsePages(o.pages, n, false)); return {name: stem(f.name) + '_বাছাই_পেজ.pdf', data: await saveDoc(d)}; }});
tool({id: 'delete', cat: 'সাজানো', icon: '⌫', color: '#c62828', name: 'পেজ মুছে ফেলা', accept: 'pdf', multi: false,
  desc: 'অপ্রয়োজনীয় পেজ বাদ দিয়ে নতুন PDF।', fields: [{k: 'pages', label: 'কোন পেজ মুছবেন', type: 'text', def: '', hint: 'যেমন 1,4-6'}],
  async run([f], o) {
    const {d} = await rebuild(f, (n) => { const rm = new Set(parsePages(o.pages, n, false)); if (rm.size >= n) throw new Error('সব পেজ মুছে ফেলা যাবে না'); return [...Array(n).keys()].filter((i) => !rm.has(i)); });
    return {name: stem(f.name) + '_পেজ_মুছা.pdf', data: await saveDoc(d)};
  }});
tool({id: 'rotate', cat: 'সাজানো', icon: '⟳', color: '#f9a825', name: 'পেজ ঘোরানো', accept: 'pdf', multi: false,
  desc: 'সব বা নির্দিষ্ট পেজ 90°/180° ঘোরায়।',
  fields: [{k: 'angle', label: 'কোন দিকে', type: 'select', opts: ['ডানে 90°', 'বামে 90°', 'উল্টো 180°'], def: 'ডানে 90°'}, PW],
  async run([f], o) {
    const d = await loadLib(await readBuf(f)), deg = {'ডানে 90°': 90, 'বামে 90°': 270, 'উল্টো 180°': 180}[o.angle];
    for (const i of parsePages(o.pages, d.getPageCount())) { const p = d.getPage(i); p.setRotation(degrees((p.getRotation().angle + deg) % 360)); }
    return {name: stem(f.name) + '_ঘোরানো.pdf', data: await saveDoc(d)};
  }});
tool({id: 'reorder', cat: 'সাজানো', icon: '⇅', color: '#5d4037', name: 'পেজ সাজানো', accept: 'pdf', multi: false,
  desc: 'পেজের ক্রম বদলান বা পুরোটা উল্টো করুন।',
  fields: [{k: 'order', label: 'নতুন ক্রম', type: 'text', def: '', hint: 'যেমন 3,1,2,4-'}, {k: 'reverse', label: 'পুরোটা উল্টো ক্রমে', type: 'check', def: false}],
  async run([f], o) {
    const {d} = await rebuild(f, (n) => {
      if (o.reverse) return [...Array(n).keys()].reverse();
      const ord = parsePages(o.order, n, false);
      return ord.concat([...Array(n).keys()].filter((i) => !ord.includes(i)));
    });
    return {name: stem(f.name) + '_নতুন_ক্রম.pdf', data: await saveDoc(d)};
  }});
tool({id: 'resize', cat: 'সাজানো', icon: '⬚', color: '#455a64', name: 'পেজের মাপ বদলানো', accept: 'pdf', multi: false,
  desc: 'সব পেজ A4/Letter/Legal/A5 মাপে আনে।',
  fields: [{k: 'size', label: 'নতুন মাপ', type: 'select', opts: ['A4', 'Letter', 'Legal', 'A5'], def: 'A4'}],
  async run([f], o) {
    const src = await loadLib(await readBuf(f)), d = await PDFDocument.create();
    const emb = await d.embedPages(src.getPages());
    src.getPages().forEach((p, i) => {
      const {width: w, height: h} = p.getSize();
      let [W, H] = SIZES[o.size]; if (w > h) [W, H] = [H, W];
      const s = Math.min(W / w, H / h);
      d.addPage([W, H]).drawPage(emb[i], {x: (W - w * s) / 2, y: (H - h * s) / 2, width: w * s, height: h * s});
    });
    return {name: `${stem(f.name)}_${o.size}.pdf`, data: await saveDoc(d)};
  }});

/* ---------- অপটিমাইজ */
async function rasterize(f, dpi, q, gray, ui) {
  const js = await loadJs(await readBuf(f)), d = await PDFDocument.create();
  for (let i = 0; i < js.numPages; i++) {
    ui(i / js.numPages, `পেজ ${toBn(i + 1)} / ${toBn(js.numPages)}`);
    const pg = await js.getPage(i + 1), vp = pg.getViewport({scale: 1});
    const c = await renderPage(js, i, dpi / 72);
    if (gray) { const ctx = c.getContext('2d'), im = ctx.getImageData(0, 0, c.width, c.height), a = im.data;
      for (let k = 0; k < a.length; k += 4) { const y = a[k] * 0.299 + a[k + 1] * 0.587 + a[k + 2] * 0.114; a[k] = a[k + 1] = a[k + 2] = y; }
      ctx.putImageData(im, 0, 0); }
    const img = await d.embedJpg(await canvasBytes(c, 'image/jpeg', q));
    d.addPage([vp.width, vp.height]).drawImage(img, {x: 0, y: 0, width: vp.width, height: vp.height});
  }
  return d;
}
tool({id: 'compress', cat: 'অপটিমাইজ', icon: '⇩', color: '#d84315', name: 'PDF ছোট করা', accept: 'pdf', multi: false,
  desc: 'ছবির মান কমিয়ে ফাইল ছোট করে।', note: 'অনলাইন ভার্সনে পেজগুলো ছবি হয়ে যায়, ফলে লেখা আর সিলেক্ট করা যায় না। লেখা ঠিক রেখে ছোট করতে Windows ভার্সন ব্যবহার করুন।',
  fields: [{k: 'level', label: 'কতটা ছোট', type: 'select', opts: ['কম (সেরা মান)', 'মাঝারি', 'বেশি (সবচেয়ে ছোট)'], def: 'মাঝারি'}],
  async run([f], o, ui) {
    const [dpi, q] = {'কম (সেরা মান)': [150, 0.8], 'মাঝারি': [110, 0.65], 'বেশি (সবচেয়ে ছোট)': [80, 0.5]}[o.level];
    const d = await rasterize(f, dpi, q, false, ui), bytes = await saveDoc(d);
    if (bytes.length >= f.size) throw new Error('এই ফাইল আর ছোট করা যায়নি (আগে থেকেই ছোট)।');
    return {name: stem(f.name) + '_ছোট.pdf', data: bytes, msg: `${(f.size / 1048576).toFixed(2)} MB → ${(bytes.length / 1048576).toFixed(2)} MB`};
  }});
tool({id: 'gray', cat: 'অপটিমাইজ', icon: '◐', color: '#424242', name: 'সাদাকালো করা', accept: 'pdf', multi: false,
  desc: 'রঙিন PDF-কে সাদাকালো বানায় (প্রিন্টে কালি বাঁচে)।', note: 'অনলাইন ভার্সনে পেজগুলো ছবি হয়ে যায়।',
  fields: [], async run([f], o, ui) { return {name: stem(f.name) + '_সাদাকালো.pdf', data: await saveDoc(await rasterize(f, 150, 0.85, true, ui))}; }});
tool({id: 'flatten', cat: 'অপটিমাইজ', icon: '▤', color: '#7b1fa2', name: 'ফর্ম ফ্ল্যাট করা', accept: 'pdf', multi: false,
  desc: 'পূরণ করা ফর্মকে স্থায়ী লেখায় পরিণত করে।', fields: [],
  async run([f]) { const d = await loadLib(await readBuf(f)); d.getForm().flatten(); return {name: stem(f.name) + '_ফ্ল্যাট.pdf', data: await saveDoc(d)}; }});

/* ---------- এডিট */
tool({id: 'watermark', cat: 'এডিট', icon: '≋', color: '#00695c', name: 'ওয়াটারমার্ক', accept: 'pdf', multi: false,
  desc: 'বাংলা/English লেখা বা লোগো আড়াআড়ি বসায়।',
  fields: [{k: 'text', label: 'লেখা', type: 'text', def: 'TIS Academy'}, {k: 'image', label: 'অথবা লোগো ছবি', type: 'file'},
    {k: 'opacity', label: 'গাঢ়ত্ব % (5-100)', type: 'number', def: 25}, {k: 'angle', label: 'কোণ', type: 'select', opts: ['0', '30', '45', '60', '90'], def: '45'},
    {k: 'color', label: 'রং', type: 'color', def: '#9e9e9e'}, PW],
  async run([f], o, ui) {
    const d = await loadLib(await readBuf(f)), op = Math.max(5, Math.min(100, +o.opacity || 25)) / 100, ang = +o.angle;
    let img = null, iw = 1, ih = 1;
    if (o.image) { img = await embedImageFile(d, o.image); iw = img.width; ih = img.height; }
    else if (o.text) { const t = await textImage(o.text, {px: 120, color: o.color, bold: true}); img = await d.embedPng(t.bytes); iw = t.w; ih = t.h; }
    else throw new Error('লেখা বা ছবি দিন');
    const th = ang * Math.PI / 180, c = Math.abs(Math.cos(th)), s = Math.abs(Math.sin(th)), r = ih / iw;
    for (const i of parsePages(o.pages, d.getPageCount())) {
      const p = d.getPage(i), {width: W, height: H} = p.getSize();
      const L = Math.min(0.85 * W / (c + r * s), 0.85 * H / (s + r * c), o.image ? W * 0.6 : 1e9);
      const w = L, h = L * r, cx = W / 2, cy = H / 2;
      const x = cx - (w / 2 * Math.cos(th) - h / 2 * Math.sin(th)), y = cy - (w / 2 * Math.sin(th) + h / 2 * Math.cos(th));
      p.drawImage(img, {x, y, width: w, height: h, rotate: degrees(ang), opacity: op});
    }
    return {name: stem(f.name) + '_ওয়াটারমার্ক.pdf', data: await saveDoc(d)};
  }});
async function stampText(d, idxs, makeLabel, pos, pt, color = '#222222', m = 24) {
  for (let k = 0; k < idxs.length; k++) {
    const p = d.getPage(idxs[k]), {width: W, height: H} = p.getSize();
    const t = await textImage(makeLabel(k), {px: pt * 4, color});
    const img = await d.embedPng(t.bytes), w = t.w / 4, h = t.h / 4, at = place(W, H, pos, w, h, m);
    p.drawImage(img, {x: at.x, y: at.y, width: w, height: h});
  }
}
tool({id: 'pagenum', cat: 'এডিট', icon: '#', color: '#283593', name: 'পৃষ্ঠা নম্বর', accept: 'pdf', multi: false,
  desc: 'বাংলা বা ইংরেজি অঙ্কে পৃষ্ঠা নম্বর বসায়।',
  fields: [{k: 'pos', label: 'অবস্থান', type: 'select', opts: POS, def: POS[0]},
    {k: 'fmt', label: 'ধরন', type: 'select', opts: ['{n}', 'পৃষ্ঠা {n}', 'পৃষ্ঠা {n} / {total}', 'Page {n}', 'Page {n} of {total}', '- {n} -'], def: '{n}'},
    {k: 'bn', label: 'বাংলা অঙ্ক (১, ২, ৩)', type: 'check', def: true}, {k: 'start', label: 'শুরুর নম্বর', type: 'number', def: 1},
    {k: 'size', label: 'আকার', type: 'number', def: 11}, PW],
  async run([f], o, ui) {
    const d = await loadLib(await readBuf(f)), idx = parsePages(o.pages, d.getPageCount()), st = +o.start || 1;
    await stampText(d, idx, (k) => { let s = o.fmt.replace('{n}', st + k).replace('{total}', idx.length + st - 1); return o.bn ? toBn(s) : s; }, o.pos, +o.size || 11);
    return {name: stem(f.name) + '_পৃষ্ঠা_নম্বর.pdf', data: await saveDoc(d)};
  }});
tool({id: 'headfoot', cat: 'এডিট', icon: '☰', color: '#4e342e', name: 'হেডার ও ফুটার', accept: 'pdf', multi: false,
  desc: 'প্রতিটি পেজের উপরে/নিচে লেখা যোগ।',
  fields: [{k: 'header', label: 'হেডার লেখা', type: 'text', def: ''}, {k: 'footer', label: 'ফুটার লেখা', type: 'text', def: ''},
    {k: 'align', label: 'অবস্থান', type: 'select', opts: ['মাঝখানে', 'বামে', 'ডানে'], def: 'মাঝখানে'}, {k: 'size', label: 'আকার', type: 'number', def: 10}, PW],
  async run([f], o) {
    if (!o.header && !o.footer) throw new Error('হেডার বা ফুটারের লেখা দিন');
    const d = await loadLib(await readBuf(f)), idx = parsePages(o.pages, d.getPageCount());
    if (o.header) await stampText(d, idx, () => o.header, 'উপরে ' + o.align, +o.size || 10, '#333333', 18);
    if (o.footer) await stampText(d, idx, () => o.footer, 'নিচে ' + o.align, +o.size || 10, '#333333', 18);
    return {name: stem(f.name) + '_হেডার_ফুটার.pdf', data: await saveDoc(d)};
  }});
tool({id: 'sign', cat: 'এডিট', icon: '✍', color: '#1a237e', name: 'স্বাক্ষর / সিল বসানো', accept: 'pdf', multi: false,
  desc: 'স্বাক্ষর বা সিলের ছবি বসায়; সাদা ব্যাকগ্রাউন্ড নিজে থেকেই স্বচ্ছ হয়।',
  fields: [{k: 'image', label: 'স্বাক্ষর/সিলের ছবি', type: 'file'}, {k: 'pos', label: 'অবস্থান', type: 'select', opts: POS, def: 'নিচে ডানে'},
    {k: 'width', label: 'প্রস্থ (mm)', type: 'number', def: 40}, {k: 'pages', label: 'কোন পেজে', type: 'text', def: '', hint: 'খালি = শেষ পেজ'},
    {k: 'white', label: 'সাদা ব্যাকগ্রাউন্ড সরান', type: 'check', def: true}],
  async run([f], o) {
    if (!o.image) throw new Error('স্বাক্ষর বা সিলের ছবি বাছাই করুন');
    const c = await fileToCanvas(o.image);
    if (o.white) { const ctx = c.getContext('2d'), im = ctx.getImageData(0, 0, c.width, c.height), a = im.data;
      for (let k = 0; k < a.length; k += 4) if (a[k] > 235 && a[k + 1] > 235 && a[k + 2] > 235) a[k + 3] = 0;
      ctx.putImageData(im, 0, 0); }
    const d = await loadLib(await readBuf(f)), img = await d.embedPng(await canvasBytes(c, 'image/png'));
    const w = (+o.width || 40) * 72 / 25.4, h = w * c.height / c.width, n = d.getPageCount();
    for (const i of parsePages(o.pages || String(n), n)) {
      const p = d.getPage(i), {width: W, height: H} = p.getSize(), at = place(W, H, o.pos, w, h, 36);
      p.drawImage(img, {x: at.x, y: at.y, width: w, height: h});
    }
    return {name: stem(f.name) + '_স্বাক্ষরিত.pdf', data: await saveDoc(d)};
  }});
tool({id: 'meta', cat: 'এডিট', icon: 'ⓘ', color: '#0277bd', name: 'মেটাডাটা সম্পাদনা', accept: 'pdf', multi: false,
  desc: 'শিরোনাম, লেখক, বিষয় বদলান বা মুছে ফেলুন।',
  fields: [{k: 'title', label: 'শিরোনাম', type: 'text', def: ''}, {k: 'author', label: 'লেখক', type: 'text', def: ''},
    {k: 'subject', label: 'বিষয়', type: 'text', def: ''}, {k: 'keywords', label: 'কীওয়ার্ড', type: 'text', def: ''},
    {k: 'clear', label: 'সব মেটাডাটা মুছে ফেলুন', type: 'check', def: false}],
  async run([f], o) {
    const d = await loadLib(await readBuf(f));
    if (o.clear) { d.setTitle(''); d.setAuthor(''); d.setSubject(''); d.setKeywords([]); d.setCreator(''); }
    else { o.title && d.setTitle(o.title); o.author && d.setAuthor(o.author); o.subject && d.setSubject(o.subject); o.keywords && d.setKeywords(o.keywords.split(',').map((s) => s.trim())); }
    d.setProducer('TIS OCR Pro (online)');
    return {name: stem(f.name) + '_তথ্য.pdf', data: await saveDoc(d)};
  }});

/* ---------- তথ্য */
tool({id: 'info', cat: 'তুলনা ও তথ্য', icon: '?', color: '#37474f', name: 'PDF তথ্য দেখা', accept: 'pdf', multi: true,
  desc: 'পেজ, মাপ, আকার, লেখা আছে কিনা — সব তথ্য।', fields: [],
  async run(files) {
    let html = '';
    for (const f of files) {
      const buf = await readBuf(f), js = await loadJs(buf), p1 = await js.getPage(1), vp = p1.getViewport({scale: 1});
      const t = (await pageText(js, 0)).replace(/\s/g, '');
      let meta = {}; try { meta = (await js.getMetadata()).info || {}; } catch (e) { }
      html += `<p><b>■ ${f.name}</b><br>আকার: ${(f.size / 1048576).toFixed(2)} MB &nbsp;|&nbsp; পেজ: ${toBn(js.numPages)} &nbsp;|&nbsp; মাপ: ${Math.round(vp.width * 25.4 / 72)} × ${Math.round(vp.height * 25.4 / 72)} mm<br>
        লেখা আছে: ${t.length > 20 ? 'হ্যাঁ' : 'না — স্ক্যান করা, OCR দরকার'} &nbsp;|&nbsp; শিরোনাম: ${meta.Title || '-'} &nbsp;|&nbsp; লেখক: ${meta.Author || '-'} &nbsp;|&nbsp; তৈরি: ${meta.Producer || '-'}</p>`;
    }
    return {html};
  }});
tool({id: 'compare', cat: 'তুলনা ও তথ্য', icon: '⇄', color: '#ad1457', name: 'দুই PDF তুলনা', accept: 'pdf', multi: true,
  desc: 'দুটি PDF-এর লেখার পার্থক্য রঙ দিয়ে দেখায়।', fields: [],
  async run(files, o, ui) {
    if (files.length !== 2) throw new Error('ঠিক দুটি PDF দিন');
    const lines = async (f) => { const js = await loadJs(await readBuf(f)); let s = ''; for (let i = 0; i < js.numPages; i++) s += (await pageText(js, i)) + '\n'; return s.split('\n').map((x) => x.trim()).filter(Boolean).slice(0, 3000); };
    ui(0.2, 'লেখা পড়া হচ্ছে'); const A = await lines(files[0]); const B = await lines(files[1]);
    ui(0.6, 'তুলনা হচ্ছে');
    const n = A.length, m = B.length, dp = Array.from({length: n + 1}, () => new Uint16Array(m + 1));
    for (let i = n - 1; i >= 0; i--) for (let j = m - 1; j >= 0; j--) dp[i][j] = A[i] === B[j] ? dp[i + 1][j + 1] + 1 : Math.max(dp[i + 1][j], dp[i][j + 1]);
    const esc = (s) => s.replace(/&/g, '&amp;').replace(/</g, '&lt;');
    let i = 0, j = 0, rows = '', same = 0;
    while (i < n || j < m) {
      if (i < n && j < m && A[i] === B[j]) { same++; i++; j++; }
      else if (j < m && (i === n || dp[i][j + 1] >= dp[i + 1][j])) { rows += `<div class="b">+ ${esc(B[j++])}</div>`; }
      else rows += `<div class="a">− ${esc(A[i++])}</div>`;
    }
    const pct = (2 * same / Math.max(1, n + m) * 100).toFixed(1);
    const html = `<p>মিল: <b>${toBn(pct)}%</b> &nbsp;|&nbsp; লাইন: ${toBn(n)} বনাম ${toBn(m)} &nbsp; <span class="a">− শুধু প্রথমটিতে</span> <span class="b">+ শুধু দ্বিতীয়টিতে</span></p><div class="diff">${rows || 'কোনো পার্থক্য নেই ✔'}</div>`;
    return {html, name: 'তুলনা.html', data: `<meta charset="utf-8"><style>body{font-family:${BN_FONT}}.a{background:#fde8e8}.b{background:#e6f6ec}</style>` + html, type: 'text/html'};
  }});

/* ---------- desktop-only */
const DESKTOP_ONLY = [['⚿', '#b71c1c', 'পাসওয়ার্ড দেওয়া'], ['⚷', '#388e3c', 'পাসওয়ার্ড সরানো'], ['⚒', '#6d4c41', 'মেরামত ও অপটিমাইজ'],
  ['⛶', '#e65100', 'PDF থেকে ছবি বের করা'], ['W', '#1565c0', 'PDF → Word (টেবিল ও ছবিসহ)'], ['X', '#217346', 'Excel / PowerPoint → PDF']];

/* ---------- UI */
let curTool = null, toolFiles = [];
function drawToolList() {
  const el = $('toolList'); let cat = '';
  el.innerHTML = '';
  for (const t of T) {
    if (t.cat !== cat) { cat = t.cat; el.insertAdjacentHTML('beforeend', `<h4>${cat}</h4>`); }
    const d = document.createElement('div'); d.className = 'titem'; d.dataset.id = t.id;
    d.innerHTML = `<span class="ticon" style="background:${t.color}">${t.icon}</span>${t.name}`;
    d.onclick = () => selectTool(t.id); el.appendChild(d);
  }
  el.insertAdjacentHTML('beforeend', '<h4>শুধু Windows ভার্সনে</h4>');
  for (const [ic, col, nm] of DESKTOP_ONLY) {
    const d = document.createElement('div'); d.className = 'titem'; d.style.opacity = '.6';
    d.innerHTML = `<span class="ticon" style="background:${col}">${ic}</span>${nm}`;
    d.onclick = () => document.getElementById('download').scrollIntoView(); el.appendChild(d);
  }
}
const ACCEPT = {pdf: ['.pdf', (f) => isPdf(f)], img: ['image/*', (f) => isImg(f)], pdfimg: ['.pdf,image/*', (f) => isPdf(f) || isImg(f)],
  docx: ['.docx', (f) => /\.docx$/i.test(f.name)]};
function selectTool(id) {
  curTool = T.find((t) => t.id === id);
  document.querySelectorAll('.titem').forEach((x) => x.classList.toggle('on', x.dataset.id === id));
  const t = curTool, [acc, filt] = ACCEPT[t.accept];
  const fields = t.fields.map((fl) => {
    const v = fl.def ?? '';
    if (fl.type === 'check') return `<label class="chk"><input type="checkbox" data-k="${fl.k}" ${v ? 'checked' : ''}>${fl.label}</label>`;
    let inp;
    if (fl.type === 'select') inp = `<select data-k="${fl.k}">${fl.opts.map((x) => `<option ${x === v ? 'selected' : ''}>${x}</option>`).join('')}</select>`;
    else if (fl.type === 'file') inp = `<input type="file" accept="image/*" data-k="${fl.k}">`;
    else if (fl.type === 'color') inp = `<input type="color" data-k="${fl.k}" value="${v}">`;
    else inp = `<input type="${fl.type === 'number' ? 'number' : 'text'}" data-k="${fl.k}" value="${v}" placeholder="${fl.hint || ''}">`;
    return `<label>${fl.label}${inp}${fl.hint ? `<small>${fl.hint}</small>` : ''}</label>`;
  }).join('');
  $('toolForm').innerHTML = `<h3><span class="ticon" style="background:${t.color};width:40px;height:40px;font-size:20px">${t.icon}</span>${t.name}</h3>
    <p class="desc">${t.desc}</p>${t.note ? `<div class="note">⚠ ${t.note}</div>` : ''}
    <div class="drop" id="tDrop"><b>${t.multi ? 'ফাইলগুলো' : 'ফাইল'} এখানে টেনে আনুন বা ক্লিক করুন</b><small>${acc.replace('image/*', 'ছবি (JPG/PNG/WEBP)')}</small>
    <input type="file" id="tInput" class="sr" ${t.multi ? 'multiple' : ''} accept="${acc}"></div>
    <ul class="filelist" id="tFiles"></ul><div class="fields">${fields}</div>
    <div class="row"><button class="btn green" id="tRun">▶ চালু করুন</button></div>
    <div class="progress"><div id="tBar"></div></div><div class="status" id="tStatus">প্রস্তুত</div><div id="tOut"></div>`;
  toolFiles = fileBox($('tDrop'), $('tInput'), $('tFiles'), filt, null, t.multi);
  $('tRun').onclick = runTool;
}
async function runTool() {
  const t = curTool, ui = (p, m) => { $('tBar').style.width = (p * 100) + '%'; $('tStatus').textContent = m; $('tStatus').classList.remove('err'); };
  if (!toolFiles.length) return alert('আগে ফাইল যোগ করুন');
  const o = {};
  document.querySelectorAll('#toolForm [data-k]').forEach((el) => {
    o[el.dataset.k] = el.type === 'checkbox' ? el.checked : el.type === 'file' ? el.files[0] || null : el.value;
  });
  $('tRun').disabled = true; $('tOut').innerHTML = '';
  const t0 = performance.now();
  try {
    ui(0.01, 'কাজ চলছে...');
    const r = await t.run([...toolFiles], o, ui);
    if (r.html) $('tOut').innerHTML = r.html;
    if (r.data) {
      download(r.data, r.name, r.type || 'application/pdf');
      const again = document.createElement('button'); again.className = 'btn light small'; again.textContent = '⬇ আবার ডাউনলোড: ' + r.name;
      again.onclick = () => download(r.data, r.name, r.type || 'application/pdf'); $('tOut').prepend(again);
    }
    ui(1, `✔ সম্পন্ন — ${toBn(((performance.now() - t0) / 1000).toFixed(1))} সেকেন্ড${r.msg ? '  •  ' + r.msg : ''}`);
  } catch (e) {
    console.error(e); $('tBar').style.width = '0'; $('tStatus').textContent = '✖ ' + (e.message || e); $('tStatus').classList.add('err');
  } finally { $('tRun').disabled = false; }
}
drawToolList(); selectTool('img2pdf');

/* ---------- features grid */
const FEAT = [['🔍', 'বাংলা ও English OCR', 'BV, EV, BV+EV — স্ক্যান করা PDF ও ছবি থেকে লেখা; সার্চ করা যায় এমন PDF।'],
  ['📝', 'Word / ছবি → PDF', 'Word, Excel, PowerPoint আর ছবিকে এক ক্লিকে PDF।'], ['🧩', 'জোড়া ও ভাগ', 'PDF ও ছবি জোড়া লাগান, যেকোনো ভাবে ভাগ করুন।'],
  ['🔄', 'পেজ সাজানো', 'ঘোরানো, মুছা, বের করা, ক্রম বদলানো, মাপ বদলানো।'], ['🗜️', 'PDF ছোট করা', 'ইমেইল বা আপলোডের জন্য ফাইলের আকার কমান।'],
  ['💧', 'ওয়াটারমার্ক', 'বাংলা বা English লেখা আর লোগো, স্বচ্ছতাসহ।'], ['#️⃣', 'বাংলা পৃষ্ঠা নম্বর', '"পৃষ্ঠা ১ / ৫" — বাংলা বা ইংরেজি অঙ্কে।'],
  ['✍️', 'স্বাক্ষর ও সিল', 'স্ক্যান করা স্বাক্ষর বসান, সাদা ব্যাকগ্রাউন্ড নিজে থেকেই স্বচ্ছ হয়।'], ['🔐', 'পাসওয়ার্ড', 'AES-256 পাসওয়ার্ড দিন বা জানা পাসওয়ার্ড সরান (Windows)।'],
  ['⇄', 'দুই PDF তুলনা', 'দুই ভার্সনের পার্থক্য রঙ দিয়ে দেখুন।'], ['🖼️', 'PDF → ছবি', 'প্রতিটি পেজ JPG/PNG হিসেবে।'], ['🛡️', 'নিরাপদ ও প্রাইভেট', 'ফাইল কোথাও আপলোড হয় না; Windows ভার্সন পুরো অফলাইন।']];
$('featureGrid').innerHTML = FEAT.map(([i, h, p]) => `<div class="card feature fade"><i>${i}</i><h3>${h}</h3><p>${p}</p></div>`).join('');

/* ---------- reveal animations */
const io = new IntersectionObserver((es) => es.forEach((e) => { if (e.isIntersecting) { e.target.classList.add('in', 'reveal'); io.unobserve(e.target); } }), {threshold: 0.15});
document.querySelectorAll('.fade').forEach((el) => io.observe(el));

/* ---------- latest release info */
fetch(`https://api.github.com/repos/${REPO}/releases/latest`).then((r) => r.ok ? r.json() : null).then((rel) => {
  if (!rel || !rel.tag_name) return;
  const n = rel.assets.reduce((s, a) => s + a.download_count, 0);
  const sz = (name) => { const a = rel.assets.find((x) => x.name === name); return a ? ` (${(a.size / 1048576).toFixed(0)} MB)` : ''; };
  document.querySelectorAll('a[href$="TIS_OCR_Pro_Setup.exe"]').forEach((a) => a.textContent += sz('TIS_OCR_Pro_Setup.exe'));
  document.querySelectorAll('a[href$="TIS_OCR_Pro_Portable.zip"]').forEach((a) => a.textContent += sz('TIS_OCR_Pro_Portable.zip'));
  $('verInfo').innerHTML = `সর্বশেষ ভার্সন: <b>${rel.tag_name}</b> (${new Date(rel.published_at).toLocaleDateString('bn-BD')}) • মোট ডাউনলোড: ${toBn(n)} • <a href="https://github.com/${REPO}/releases" target="_blank" rel="noopener">সব ভার্সন</a>`;
}).catch(() => {});

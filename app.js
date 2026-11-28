'use strict';
/* PDF Master – all processing runs locally in the browser. */
const CONTACT_EMAIL = 'support@example.com';
const MAX_MB = 100;
const { PDFDocument, rgb, degrees, StandardFonts } = PDFLib;
pdfjsLib.GlobalWorkerOptions.workerSrc = 'https://cdnjs.cloudflare.com/ajax/libs/pdf.js/3.11.174/pdf.worker.min.js';
const $ = s => document.querySelector(s);
const esc = s => String(s).replace(/[&<>"]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;', '"': '&quot;' }[c]));

/* ---------- helpers ---------- */
const buf = f => f.arrayBuffer();
const pdfBlob = b => new Blob([b], { type: 'application/pdf' });
const toBlob = (c, t, q) => new Promise(r => c.toBlob(r, t, q));
const base = f => f.name.replace(/\.[^.]+$/, '');
const fmt = n => n > 1048576 ? (n / 1048576).toFixed(1) + ' MB' : Math.max(1, Math.round(n / 1024)) + ' KB';

async function loadLib(f) {
  try { return await PDFDocument.load(await buf(f)); }
  catch (e) {
    if (/encrypt/i.test(e.message)) throw Error('This PDF is password-protected. Use "Unlock PDF" first.');
    throw Error('Could not read "' + f.name + '". It may be corrupted or not a valid PDF.');
  }
}
async function openJs(f, password) {
  try { return await pdfjsLib.getDocument({ data: await buf(f), password }).promise; }
  catch (e) {
    if (e.name === 'PasswordException') throw Error(password ? 'Incorrect password.' : 'This PDF needs a password.');
    throw Error('Could not read "' + f.name + '" as a PDF.');
  }
}
async function renderPage(pdf, i, scale) {
  const page = await pdf.getPage(i), vp = page.getViewport({ scale });
  const c = document.createElement('canvas'); c.width = Math.ceil(vp.width); c.height = Math.ceil(vp.height);
  await page.render({ canvasContext: c.getContext('2d'), viewport: vp }).promise;
  return c;
}
function pageList(str, n) {
  const out = [];
  for (const p of String(str).split(',').map(s => s.trim()).filter(Boolean)) {
    const m = p.match(/^(\d+)(?:-(\d+))?$/);
    if (!m) throw Error('Invalid page range "' + p + '". Use a format like 1-3,5,8.');
    const a = +m[1], b = m[2] ? +m[2] : a;
    if (a < 1 || b > n || a > b) throw Error('"' + p + '" is outside this document (1–' + n + ').');
    for (let i = a; i <= b; i++) out.push(i - 1);
  }
  if (!out.length) throw Error('Enter at least one page number.');
  return out;
}
/* Rebuild a PDF from rasterized pages (used by compress and unlock) */
async function rebuild(pdf, scale, q, prog) {
  const out = await PDFDocument.create();
  for (let i = 1; i <= pdf.numPages; i++) {
    const p1 = (await pdf.getPage(i)).getViewport({ scale: 1 });
    const jpg = await toBlob(await renderPage(pdf, i, scale), 'image/jpeg', q);
    const img = await out.embedJpg(await jpg.arrayBuffer());
    out.addPage([p1.width, p1.height]).drawImage(img, { x: 0, y: 0, width: p1.width, height: p1.height });
    prog(i / pdf.numPages);
  }
  return out.save();
}
const posXY = (pos, w, h, tw, th, m = 28) => ({
  x: pos.includes('left') ? m : pos.includes('right') ? w - tw - m : (w - tw) / 2,
  y: pos.includes('top') ? h - th - m : pos.includes('mid') ? (h - th) / 2 : m
});

/* ---------- tools ---------- */
const POS = ['bottom-center', 'bottom-left', 'bottom-right', 'top-center', 'top-left', 'top-right'];
const PDF = ['.pdf'];
const TOOLS = [
  { id: 'pdf2word', name: 'PDF to Word', icon: '📝', grp: 'convert', desc: 'Extract text into an editable .docx', accept: PDF, run: async (fs, o, prog) => {
    const pdf = await openJs(fs[0]), esc2 = s => s.replace(/[&<>]/g, c => ({ '&': '&amp;', '<': '&lt;', '>': '&gt;' }[c]));
    let xml = '', chars = 0;
    for (let i = 1; i <= pdf.numPages; i++) {
      const tc = await (await pdf.getPage(i)).getTextContent(), rows = {};
      tc.items.forEach(t => { if (!t.str.trim()) return; const y = Math.round(t.transform[5] / 3); (rows[y] = rows[y] || []).push(t); });
      Object.keys(rows).sort((a, b) => b - a).forEach(y => {
        const line = rows[y].sort((a, b) => a.transform[4] - b.transform[4]).map(t => t.str).join(' ').replace(/\s+/g, ' ').trim();
        chars += line.length; xml += '<w:p><w:r><w:t xml:space="preserve">' + esc2(line) + '</w:t></w:r></w:p>';
      });
      if (i < pdf.numPages) xml += '<w:p><w:r><w:br w:type="page"/></w:r></w:p>';
      prog(i / pdf.numPages);
    }
    if (!chars) throw Error('No selectable text found. This looks like a scanned PDF, and OCR is not included.');
    const z = new JSZip(), H = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>';
    z.file('[Content_Types].xml', H + '<Types xmlns="http://schemas.openxmlformats.org/package/2006/content-types"><Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/><Default Extension="xml" ContentType="application/xml"/><Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/></Types>');
    z.file('_rels/.rels', H + '<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rId1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/officeDocument" Target="word/document.xml"/></Relationships>');
    z.file('word/document.xml', H + '<w:document xmlns:w="http://schemas.openxmlformats.org/wordprocessingml/2006/main"><w:body>' + xml + '</w:body></w:document>');
    return [{ name: base(fs[0]) + '.docx', blob: await z.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }) }];
  } },
  { id: 'word2pdf', name: 'Word to PDF', icon: '📄', grp: 'convert', desc: 'Convert .docx text to PDF', accept: ['.docx'], note: 'Text only: images, tables and styling in the Word file are not carried over.', run: async (fs, o, prog) => {
    let text;
    try { text = (await mammoth.extractRawText({ arrayBuffer: await buf(fs[0]) })).value; } catch (e) { throw Error('Could not read this .docx file.'); }
    if (!text.trim()) throw Error('The document contains no text.');
    const doc = new jspdf.jsPDF({ unit: 'pt', format: 'a4' }); doc.setFontSize(11);
    const lines = doc.splitTextToSize(text, 495), H = doc.internal.pageSize.getHeight();
    let y = 56;
    lines.forEach((l, i) => { if (y > H - 56) { doc.addPage(); y = 56; } doc.text(l, 50, y); y += 15; if (i % 50 === 0) prog(i / lines.length); });
    return [{ name: base(fs[0]) + '.pdf', blob: doc.output('blob') }];
  } },
  ...[['jpg2pdf', 'JPG to PDF', '🖼️', ['.jpg', '.jpeg']], ['png2pdf', 'PNG to PDF', '🏞️', ['.png']]].map(([id, name, icon, accept]) => ({
    id, name, icon, accept, multi: true, grp: 'convert', desc: 'Combine images into one PDF', run: async (fs, o, prog) => {
      const out = await PDFDocument.create();
      for (let i = 0; i < fs.length; i++) {
        let img; const b = await buf(fs[i]);
        try { img = /\.png$/i.test(fs[i].name) ? await out.embedPng(b) : await out.embedJpg(b); } catch (e) { throw Error('"' + fs[i].name + '" is not a valid image.'); }
        out.addPage([img.width, img.height]).drawImage(img, { x: 0, y: 0, width: img.width, height: img.height }); prog((i + 1) / fs.length);
      }
      return [{ name: 'images.pdf', blob: pdfBlob(await out.save()) }];
    } })),
  { id: 'pdf2jpg', name: 'PDF to JPG', icon: '📸', grp: 'convert', desc: 'Turn each page into a JPG image', accept: PDF, opts: [{ k: 'dpi', l: 'Quality', t: 'select', o: [['1.5', 'Standard (108 DPI)'], ['2.5', 'High (180 DPI)'], ['4', 'Ultra (288 DPI)']] }], run: async (fs, o, prog) => {
    const pdf = await openJs(fs[0]), res = [];
    for (let i = 1; i <= pdf.numPages; i++) { res.push({ name: base(fs[0]) + '-page' + i + '.jpg', blob: await toBlob(await renderPage(pdf, i, +o.dpi), 'image/jpeg', .92) }); prog(i / pdf.numPages); }
    return res;
  } },
  { id: 'merge', name: 'Merge PDF', icon: '🧩', grp: 'organize', desc: 'Combine several PDFs into one', accept: PDF, multi: true, min: 2, run: async (fs, o, prog) => {
    const out = await PDFDocument.create();
    for (let i = 0; i < fs.length; i++) { const s = await loadLib(fs[i]); (await out.copyPages(s, s.getPageIndices())).forEach(p => out.addPage(p)); prog((i + 1) / fs.length); }
    return [{ name: 'merged.pdf', blob: pdfBlob(await out.save()) }];
  } },
  { id: 'split', name: 'Split PDF', icon: '✂️', grp: 'organize', desc: 'Split by ranges or every page', accept: PDF, opts: [{ k: 'r', l: 'Ranges (each group becomes a file). Leave empty for one file per page', t: 'text', p: 'e.g. 1-3, 4-6, 7' }], run: async (fs, o, prog) => {
    const src = await loadLib(fs[0]), n = src.getPageCount();
    const groups = o.r.trim() ? o.r.split(',').map(g => pageList(g, n)) : src.getPageIndices().map(i => [i]), res = [];
    for (let g = 0; g < groups.length; g++) { const d = await PDFDocument.create(); (await d.copyPages(src, groups[g])).forEach(p => d.addPage(p)); res.push({ name: base(fs[0]) + '-part' + (g + 1) + '.pdf', blob: pdfBlob(await d.save()) }); prog((g + 1) / groups.length); }
    return res;
  } },
  { id: 'compress', name: 'Compress PDF', icon: '🗜️', grp: 'organize', desc: 'Reduce file size', accept: PDF, note: 'Pages are re-rendered as images, so text becomes non-selectable. Works best on scans and image-heavy PDFs.', opts: [{ k: 'lvl', l: 'Compression', t: 'select', o: [['1.6|0.7', 'Recommended'], ['1.2|0.5', 'Strong'], ['2.2|0.85', 'Light']] }], run: async (fs, o, prog) => {
    const [s, q] = o.lvl.split('|').map(Number), bytes = await rebuild(await openJs(fs[0]), s, q, prog);
    const note = bytes.length >= fs[0].size ? 'Result (' + fmt(bytes.length) + ') is not smaller than the original (' + fmt(fs[0].size) + '); keep the original.' : 'Reduced from ' + fmt(fs[0].size) + ' to ' + fmt(bytes.length) + '.';
    return { files: [{ name: base(fs[0]) + '-compressed.pdf', blob: pdfBlob(bytes) }], note };
  } },
  { id: 'rotate', name: 'Rotate PDF', icon: '🔄', grp: 'organize', desc: 'Rotate all or selected pages', accept: PDF, opts: [{ k: 'a', l: 'Rotate', t: 'select', o: [['90', '90° clockwise'], ['180', '180°'], ['270', '90° counter-clockwise']] }, { k: 'r', l: 'Pages (empty = all)', t: 'text', p: 'e.g. 1-3,5' }], run: async (fs, o) => {
    const d = await loadLib(fs[0]), idx = o.r.trim() ? pageList(o.r, d.getPageCount()) : d.getPageIndices();
    idx.forEach(i => { const p = d.getPage(i); p.setRotation(degrees((p.getRotation().angle + +o.a) % 360)); });
    return [{ name: base(fs[0]) + '-rotated.pdf', blob: pdfBlob(await d.save()) }];
  } },
  { id: 'delete', name: 'Delete Pages', icon: '🗑️', grp: 'organize', desc: 'Remove unwanted pages', accept: PDF, opts: [{ k: 'r', l: 'Pages to delete', t: 'text', p: 'e.g. 2,4-6' }], run: async (fs, o) => {
    const d = await loadLib(fs[0]), del = new Set(pageList(o.r, d.getPageCount()));
    if (del.size >= d.getPageCount()) throw Error('You cannot delete every page.');
    [...del].sort((a, b) => b - a).forEach(i => d.removePage(i));
    return [{ name: base(fs[0]) + '-edited.pdf', blob: pdfBlob(await d.save()) }];
  } },
  { id: 'extract', name: 'Extract Pages', icon: '📤', grp: 'organize', desc: 'Pull selected pages into a new PDF', accept: PDF, opts: [{ k: 'r', l: 'Pages to extract', t: 'text', p: 'e.g. 1-3,7' }], run: async (fs, o) => {
    const s = await loadLib(fs[0]), d = await PDFDocument.create();
    (await d.copyPages(s, pageList(o.r, s.getPageCount()))).forEach(p => d.addPage(p));
    return [{ name: base(fs[0]) + '-extract.pdf', blob: pdfBlob(await d.save()) }];
  } },
  { id: 'reorder', name: 'Reorder Pages', icon: '↕️', grp: 'organize', desc: 'Set a new page order', accept: PDF, opts: [{ k: 'r', l: 'New order (all pages, each once)', t: 'text', p: 'e.g. 3,1,2,4-6' }], run: async (fs, o) => {
    const s = await loadLib(fs[0]), n = s.getPageCount(), ord = pageList(o.r, n);
    if (ord.length !== n || new Set(ord).size !== n) throw Error('List every page from 1 to ' + n + ' exactly once.');
    const d = await PDFDocument.create(); (await d.copyPages(s, ord)).forEach(p => d.addPage(p));
    return [{ name: base(fs[0]) + '-reordered.pdf', blob: pdfBlob(await d.save()) }];
  } },
  { id: 'protect', name: 'Protect PDF', icon: '🔒', grp: 'security', desc: 'Encrypt with a password', accept: PDF, note: 'Pages are re-rendered as images before encryption, so text becomes non-selectable.', opts: [{ k: 'pw', l: 'Password', t: 'password' }, { k: 'pw2', l: 'Confirm password', t: 'password' }], run: async (fs, o, prog) => {
    if (o.pw.length < 4) throw Error('Use a password of at least 4 characters.');
    if (o.pw !== o.pw2) throw Error('Passwords do not match.');
    const pdf = await openJs(fs[0]); let doc;
    for (let i = 1; i <= pdf.numPages; i++) {
      const v = (await pdf.getPage(i)).getViewport({ scale: 1 }), c = await renderPage(pdf, i, 2), ori = v.width > v.height ? 'l' : 'p';
      if (i === 1) doc = new jspdf.jsPDF({ unit: 'pt', format: [v.width, v.height], orientation: ori, encryption: { userPassword: o.pw, ownerPassword: o.pw + '-owner', userPermissions: ['print'] } });
      else doc.addPage([v.width, v.height], ori);
      doc.addImage(c.toDataURL('image/jpeg', .9), 'JPEG', 0, 0, v.width, v.height); prog(i / pdf.numPages);
    }
    return [{ name: base(fs[0]) + '-protected.pdf', blob: doc.output('blob') }];
  } },
  { id: 'unlock', name: 'Unlock PDF', icon: '🔓', grp: 'security', desc: 'Remove a password you already know', accept: PDF, note: 'You must know the password. The result is image-based (text not selectable).', opts: [{ k: 'pw', l: 'Current password', t: 'password' }, { k: 'ok', l: 'I own this document or have permission to unlock it', t: 'chk' }], run: async (fs, o, prog) => {
    if (!o.ok) throw Error('Please confirm you have permission to unlock this file.');
    const bytes = await rebuild(await openJs(fs[0], o.pw), 2, .9, prog);
    return [{ name: base(fs[0]) + '-unlocked.pdf', blob: pdfBlob(bytes) }];
  } },
  { id: 'watermark', name: 'Add Watermark', icon: '💧', grp: 'edit', desc: 'Stamp text across every page', accept: PDF, opts: [{ k: 't', l: 'Watermark text (Latin characters)', t: 'text', p: 'CONFIDENTIAL' }, { k: 'sz', l: 'Font size', t: 'number', d: 60 }, { k: 'op', l: 'Opacity (0.1–1)', t: 'number', d: 0.3 }], run: async (fs, o, prog) => {
    if (!o.t.trim()) throw Error('Enter the watermark text.');
    const d = await loadLib(fs[0]), f = await d.embedFont(StandardFonts.HelveticaBold), sz = +o.sz || 60, th = Math.PI / 4, w = f.widthOfTextAtSize(o.t, sz);
    d.getPages().forEach((p, i) => { const { width: W, height: H } = p.getSize();
      p.drawText(o.t, { x: W / 2 - (w / 2) * Math.cos(th) + (sz / 3) * Math.sin(th), y: H / 2 - (w / 2) * Math.sin(th) - (sz / 3) * Math.cos(th), size: sz, font: f, color: rgb(.5, .5, .5), opacity: Math.min(1, Math.max(.1, +o.op || .3)), rotate: degrees(45) }); prog((i + 1) / d.getPageCount()); });
    return [{ name: base(fs[0]) + '-watermarked.pdf', blob: pdfBlob(await d.save()) }];
  } },
  { id: 'pagenumbers', name: 'Page Numbers', icon: '🔢', grp: 'edit', desc: 'Add numbering to every page', accept: PDF, opts: [{ k: 'pos', l: 'Position', t: 'select', o: POS.map(p => [p, p.replace('-', ' ')]) }, { k: 'st', l: 'Start at', t: 'number', d: 1 }, { k: 'of', l: 'Show "of total"', t: 'chk' }], run: async (fs, o) => {
    const d = await loadLib(fs[0]), f = await d.embedFont(StandardFonts.Helvetica), n = d.getPageCount();
    d.getPages().forEach((p, i) => { const t = (+o.st || 1) + i + (o.of ? ' / ' + ((+o.st || 1) + n - 1) : ''), { width: W, height: H } = p.getSize(), tw = f.widthOfTextAtSize(t, 11), { x, y } = posXY(o.pos, W, H, tw, 11);
      p.drawText(t, { x, y, size: 11, font: f, color: rgb(.2, .2, .2) }); });
    return [{ name: base(fs[0]) + '-numbered.pdf', blob: pdfBlob(await d.save()) }];
  } },
  { id: 'sign', name: 'Sign PDF', icon: '✍️', grp: 'edit', desc: 'Draw your signature onto a page', accept: PDF, opts: [{ k: 'sig', l: 'Draw your signature below', t: 'sign' }, { k: 'pg', l: 'Page number', t: 'number', d: 1 }, { k: 'pos', l: 'Position', t: 'select', o: [['bottom-right', 'bottom right'], ['bottom-left', 'bottom left'], ['bottom-center', 'bottom center'], ['mid-center', 'center']] }, { k: 'w', l: 'Signature width (pt)', t: 'number', d: 160 }], run: async (fs, o) => {
    if (!window.sigInk) throw Error('Draw your signature first.');
    const d = await loadLib(fs[0]), n = d.getPageCount(), pg = +o.pg;
    if (!(pg >= 1 && pg <= n)) throw Error('Page must be between 1 and ' + n + '.');
    const png = await d.embedPng(await (await toBlob($('#sig'), 'image/png')).arrayBuffer()), w = +o.w || 160, h = w * png.height / png.width, p = d.getPage(pg - 1), { width: W, height: H } = p.getSize(), { x, y } = posXY(o.pos, W, H, w, h, 36);
    p.drawImage(png, { x, y, width: w, height: h });
    return [{ name: base(fs[0]) + '-signed.pdf', blob: pdfBlob(await d.save()) }];
  } },
  { id: 'metadata', name: 'Edit Metadata', icon: '🏷️', grp: 'edit', desc: 'Change title, author, keywords', accept: PDF, opts: [{ k: 'ti', l: 'Title', t: 'text' }, { k: 'au', l: 'Author', t: 'text' }, { k: 'su', l: 'Subject', t: 'text' }, { k: 'kw', l: 'Keywords (comma separated)', t: 'text' }], run: async (fs, o) => {
    const d = await loadLib(fs[0]);
    if (o.ti) d.setTitle(o.ti); if (o.au) d.setAuthor(o.au); if (o.su) d.setSubject(o.su);
    if (o.kw) d.setKeywords(o.kw.split(',').map(s => s.trim()).filter(Boolean));
    if (!(o.ti || o.au || o.su || o.kw)) throw Error('Fill in at least one metadata field.');
    d.setModificationDate(new Date());
    return [{ name: base(fs[0]) + '-meta.pdf', blob: pdfBlob(await d.save()) }];
  } }
];
const byId = id => TOOLS.find(t => t.id === id);

/* ---------- UI: grids, routing, theme ---------- */
const card = t => `<a class="tool" href="#/tool/${t.id}"><i>${t.icon}</i><h3>${t.name}</h3><p>${t.desc}</p></a>`;
function fillGrid(el, list, q = '') {
  q = q.toLowerCase().trim();
  const r = list.filter(t => !q || (t.name + ' ' + t.desc + ' ' + t.grp).toLowerCase().includes(q));
  el.innerHTML = r.map(card).join('') || '<p>No tools match your search.</p>';
}
fillGrid($('#homeGrid'), TOOLS); fillGrid($('#allGrid'), TOOLS); fillGrid($('#convGrid'), TOOLS.filter(t => t.grp === 'convert'));
$('#heroSearch').oninput = e => fillGrid($('#homeGrid'), TOOLS, e.target.value);
$('#toolSearch').oninput = e => fillGrid($('#allGrid'), TOOLS, e.target.value);
$('#burger').onclick = () => $('#menu').classList.toggle('open');
$('#theme').onclick = () => { const d = document.documentElement, n = d.dataset.theme === 'dark' ? 'light' : 'dark'; d.dataset.theme = n; try { localStorage.setItem('pm-theme', n); } catch (e) {} };
(() => { let t; try { t = localStorage.getItem('pm-theme'); } catch (e) {} document.documentElement.dataset.theme = t || (matchMedia('(prefers-color-scheme:dark)').matches ? 'dark' : 'light'); })();
$('#contactForm').onsubmit = e => { e.preventDefault(); const f = new FormData(e.target); location.href = 'mailto:' + CONTACT_EMAIL + '?subject=' + encodeURIComponent('PDF Master message from ' + f.get('n')) + '&body=' + encodeURIComponent(f.get('m') + '\n\nReply to: ' + f.get('e')); };

function route() {
  const h = location.hash.replace(/^#\/?/, ''), [page, arg] = h.split('/');
  let p = ['tools', 'convert', 'about', 'contact', 'privacy'].includes(page) ? page : page === 'tool' && byId(arg) ? 'tool' : 'home';
  document.querySelectorAll('[data-page]').forEach(s => s.hidden = s.dataset.page !== p);
  document.querySelectorAll('#menu a').forEach(a => a.classList.toggle('on', a.getAttribute('href') === '#/' + h || (!h && a.getAttribute('href') === '#/')));
  $('#menu').classList.remove('open'); scrollTo(0, 0);
  if (p === 'tool') toolView(byId(arg));
}
addEventListener('hashchange', route);

/* ---------- tool workspace ---------- */
function toolView(t) {
  let files = [];
  document.title = t.name + ' – PDF Master';
  const opts = (t.opts || []).map(f => {
    if (f.t === 'select') return `<label>${f.l}<select name="${f.k}">${f.o.map(([v, l]) => `<option value="${v}">${l}</option>`).join('')}</select></label>`;
    if (f.t === 'chk') return `<label class="chk"><input type="checkbox" name="${f.k}"> ${f.l}</label>`;
    if (f.t === 'sign') return `<label>${f.l}<canvas id="sig" width="420" height="140"></canvas><button type="button" class="icon-btn" id="sigClr">Clear</button></label>`;
    return `<label>${f.l}<input name="${f.k}" type="${f.t}" placeholder="${f.p || ''}" value="${f.d ?? ''}" autocomplete="off"></label>`;
  }).join('');
  const v = $('#toolView');
  v.innerHTML = `<a href="#/tools">← All tools</a><h1>${t.icon} ${t.name}</h1><p>${t.desc}.${t.note ? ' <b>Note:</b> ' + t.note : ''}</p>
  <label class="drop" id="drop" tabindex="0">Drag &amp; drop ${t.multi ? 'files' : 'a file'} here or <u>browse</u><br><small>${t.accept.join(', ')} · max ${MAX_MB} MB${t.multi ? ' · multiple allowed' : ''}</small>
  <input type="file" id="pick" hidden accept="${t.accept.join(',')}" ${t.multi ? 'multiple' : ''}></label>
  <ul class="files" id="list"></ul><img id="prev" alt="Preview of first page">
  <form id="opts" class="opts">${opts}</form>
  <button class="btn" id="go" disabled>${t.name}</button>
  <div class="bar" id="bar"><div></div></div><div class="msg" id="msg"></div><div class="out" id="out"></div>`;
  const msg = (m, c) => { const e = $('#msg'); e.className = 'msg ' + (c || ''); e.textContent = m || ''; if (!m) e.style.display = 'none'; else e.style.display = ''; };
  const prog = f => { $('#bar').style.display = 'block'; $('#bar div').style.width = Math.round(f * 100) + '%'; };
  const drop = $('#drop');

  function add(list) {
    msg('');
    const ok = [];
    for (const f of list) {
      if (!t.accept.some(x => f.name.toLowerCase().endsWith(x))) { msg('"' + f.name + '" is not supported. Allowed: ' + t.accept.join(', '), 'err'); continue; }
      if (f.size > MAX_MB * 1048576) { msg('"' + f.name + '" is larger than ' + MAX_MB + ' MB.', 'err'); continue; }
      if (!f.size) { msg('"' + f.name + '" is empty.', 'err'); continue; }
      ok.push(f);
    }
    files = t.multi ? files.concat(ok) : ok.slice(0, 1).length ? ok.slice(0, 1) : files;
    paint();
  }
  function paint() {
    $('#list').innerHTML = files.map((f, i) => `<li><span>${esc(f.name)}</span><small>${fmt(f.size)}</small>${t.multi ? `<button data-u="${i}" title="Move up">↑</button><button data-d="${i}" title="Move down">↓</button>` : ''}<button data-x="${i}" title="Remove">✕</button></li>`).join('');
    $('#go').disabled = files.length < (t.min || 1);
    $('#out').innerHTML = ''; $('#bar').style.display = 'none';
    const first = files[0], img = $('#prev'); img.style.display = 'none';
    if (!first) return;
    if (/\.pdf$/i.test(first.name)) openJs(first).then(p => renderPage(p, 1, .6)).then(c => { img.src = c.toDataURL(); img.style.display = 'block'; }).catch(() => {});
    else if (/\.(jpe?g|png)$/i.test(first.name)) { img.src = URL.createObjectURL(first); img.style.display = 'block'; }
  }
  $('#list').onclick = e => {
    const b = e.target.closest('button'); if (!b) return; const D = b.dataset;
    if (D.x != null) files.splice(+D.x, 1);
    else { const i = +(D.u ?? D.d), j = D.u != null ? i - 1 : i + 1; if (files[j]) [files[i], files[j]] = [files[j], files[i]]; }
    paint();
  };
  $('#pick').onchange = e => { add([...e.target.files]); e.target.value = ''; };
  ['dragenter', 'dragover'].forEach(n => drop.addEventListener(n, e => { e.preventDefault(); drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach(n => drop.addEventListener(n, e => { e.preventDefault(); drop.classList.remove('over'); }));
  drop.addEventListener('drop', e => add([...e.dataTransfer.files]));
  drop.onkeydown = e => { if (e.key === 'Enter') $('#pick').click(); };

  if ($('#sig')) { /* signature pad */
    const c = $('#sig'), x = c.getContext('2d'); window.sigInk = false; let on = false;
    x.lineWidth = 3; x.lineCap = 'round'; x.strokeStyle = '#111';
    const pt = e => { const r = c.getBoundingClientRect(); return [(e.clientX - r.left) * c.width / r.width, (e.clientY - r.top) * c.height / r.height]; };
    c.onpointerdown = e => { on = true; c.setPointerCapture(e.pointerId); x.beginPath(); x.moveTo(...pt(e)); };
    c.onpointermove = e => { if (!on) return; x.lineTo(...pt(e)); x.stroke(); window.sigInk = true; };
    c.onpointerup = () => on = false;
    $('#sigClr').onclick = () => { x.clearRect(0, 0, c.width, c.height); window.sigInk = false; };
  }

  $('#opts').onsubmit = e => e.preventDefault();
  $('#go').onclick = async () => {
    const o = {}; new FormData($('#opts')).forEach((val, k) => o[k] = val);
    (t.opts || []).filter(f => f.t === 'chk').forEach(f => o[f.k] = $('#opts [name=' + f.k + ']').checked);
    msg(''); $('#out').innerHTML = ''; $('#go').disabled = true; prog(0.02); $('#go').textContent = 'Processing…';
    try {
      let r = await t.run(files, o, prog); if (Array.isArray(r)) r = { files: r };
      prog(1); const links = r.files.map(f => `<a href="${URL.createObjectURL(f.blob)}" download="${esc(f.name)}">⬇ Download ${esc(f.name)} (${fmt(f.blob.size)})</a>`);
      $('#out').innerHTML = links.join('');
      if (r.files.length > 1) { const z = new JSZip(); r.files.forEach(f => z.file(f.name, f.blob)); const zb = await z.generateAsync({ type: 'blob' }); $('#out').insertAdjacentHTML('afterbegin', `<a href="${URL.createObjectURL(zb)}" download="pdf-master-files.zip">⬇ Download all as ZIP</a>`); }
      msg(r.note || 'Done! Your file was processed on your device.', 'ok');
    } catch (e) { $('#bar').style.display = 'none'; msg(e.message || 'Something went wrong.', 'err'); console.error(e); }
    $('#go').disabled = files.length < (t.min || 1); $('#go').textContent = t.name;
  };
}
route();

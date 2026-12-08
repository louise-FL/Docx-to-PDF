/* DOCX -> PDF, entirely in the browser.
   1) docx-preview draws the Word file as HTML
   2) we split it into real pages (page size + margins + header/footer from the file)
   3) html2canvas snapshots each page, jsPDF writes one PDF per Word file */
(function () {
  'use strict';
  const $ = (id) => document.getElementById(id);
  const els = { drop: $('drop'), picker: $('picker'), list: $('list'), actions: $('actions'),
                btnZip: $('btnZip'), btnClear: $('btnClear'), stage: $('stage') };

  const IMG_SCALE = 1.6;      // page image sharpness (higher = sharper but bigger files)
  const JPEG_QUALITY = 0.85;
  const items = [];           // { id, file, row, status, blob, url, pdfName }
  let nextId = 1, running = false;

  /* ---------- file intake ---------- */
  const isDocx = (f) => /\.docx$/i.test(f.name);

  function addFiles(fileList) {
    const files = Array.from(fileList || []);
    const good = files.filter(isDocx);
    const skipped = files.length - good.length;
    good.forEach((file) => {
      const it = { id: nextId++, file, status: 'waiting', blob: null, url: null, pdfName: file.name.replace(/\.docx$/i, '') + '.pdf' };
      it.row = makeRow(it);
      items.push(it);
      els.list.appendChild(it.row);
    });
    if (skipped) flash(skipped + ' file' + (skipped > 1 ? 's' : '') + ' skipped (only .docx is supported).');
    refreshActions();
    runQueue();
  }

  function flash(msg) {
    let n = document.querySelector('.flash');
    if (!n) { n = document.createElement('p'); n.className = 'note flash'; els.drop.after(n); }
    n.textContent = msg;
    clearTimeout(flash.t); flash.t = setTimeout(() => n.remove(), 5000);
  }

  els.picker.addEventListener('change', () => { addFiles(els.picker.files); els.picker.value = ''; });
  els.drop.addEventListener('keydown', (e) => { if (e.key === 'Enter' || e.key === ' ') { e.preventDefault(); els.picker.click(); } });
  ['dragenter', 'dragover'].forEach((t) => els.drop.addEventListener(t, (e) => { e.preventDefault(); els.drop.classList.add('over'); }));
  ['dragleave', 'drop'].forEach((t) => els.drop.addEventListener(t, (e) => { e.preventDefault(); els.drop.classList.remove('over'); }));
  els.drop.addEventListener('drop', (e) => addFiles(e.dataTransfer.files));
  // dropping anywhere on the page should not make the browser open the file
  window.addEventListener('dragover', (e) => e.preventDefault());
  window.addEventListener('drop', (e) => { e.preventDefault(); if (!els.drop.contains(e.target)) addFiles(e.dataTransfer.files); });
  document.addEventListener('paste', (e) => {
    const files = e.clipboardData && e.clipboardData.files;
    if (files && files.length) { e.preventDefault(); addFiles(files); }
  });

  /* ---------- list UI ---------- */
  function makeRow(it) {
    const li = document.createElement('li');
    li.innerHTML = '<span class="name"></span><span class="status">Waiting…</span><span class="dl"></span><button class="x" type="button" title="Remove" aria-label="Remove">×</button>';
    li.querySelector('.name').textContent = it.file.name;
    li.querySelector('.x').addEventListener('click', () => removeItem(it));
    return li;
  }

  function setStatus(it, text, isErr) {
    const s = it.row.querySelector('.status');
    s.textContent = text; s.classList.toggle('err', !!isErr);
  }

  function markDone(it, pages) {
    it.status = 'done';
    setStatus(it, pages + (pages === 1 ? ' page' : ' pages') + ' · ' + fmtSize(it.blob.size));
    it.url = URL.createObjectURL(it.blob);
    const a = document.createElement('a');
    a.href = it.url; a.download = it.pdfName; a.textContent = 'Download';
    it.row.querySelector('.dl').appendChild(a);
  }

  function removeItem(it) {
    const i = items.indexOf(it);
    if (i < 0) return;
    items.splice(i, 1);
    if (it.url) URL.revokeObjectURL(it.url);
    it.row.remove(); it.removed = true;
    refreshActions();
  }

  function refreshActions() {
    els.actions.hidden = items.length === 0;
    els.btnZip.hidden = items.filter((i) => i.status === 'done').length < 2;
  }

  els.btnClear.addEventListener('click', () => { items.slice().forEach(removeItem); });

  els.btnZip.addEventListener('click', async () => {
    const done = items.filter((i) => i.status === 'done');
    const zip = new JSZip(), used = {};
    done.forEach((it) => {
      let name = it.pdfName, n = 1;
      while (used[name.toLowerCase()]) name = it.pdfName.replace(/\.pdf$/i, '') + ' (' + (++n) + ').pdf';
      used[name.toLowerCase()] = 1;
      zip.file(name, it.blob);
    });
    const blob = await zip.generateAsync({ type: 'blob' });
    save(blob, 'converted-pdfs.zip');
  });

  function save(blob, name) {
    const url = URL.createObjectURL(blob);
    const a = document.createElement('a');
    a.href = url; a.download = name; document.body.appendChild(a); a.click(); a.remove();
    setTimeout(() => URL.revokeObjectURL(url), 3000);
  }

  const fmtSize = (b) => b < 1048576 ? Math.max(1, Math.round(b / 1024)) + ' KB' : (b / 1048576).toFixed(1) + ' MB';

  /* ---------- queue (one file at a time) ---------- */
  async function runQueue() {
    if (running) return;
    running = true;
    try {
      let it;
      while ((it = items.find((i) => i.status === 'waiting'))) {
        it.status = 'working'; setStatus(it, 'Converting…');
        try {
          const res = await convert(it.file);
          if (it.removed) continue;
          it.blob = res.blob; markDone(it, res.pages);
        } catch (err) {
          console.error(err);
          it.status = 'error';
          setStatus(it, 'Could not convert this file' + (err && err.message ? ' (' + err.message + ')' : ''), true);
        }
        refreshActions();
      }
    } finally { running = false; }
  }

  /* ---------- conversion ---------- */
  async function convert(file) {
    const buf = await file.arrayBuffer();
    els.stage.innerHTML = '';
    await docx.renderAsync(buf, els.stage, null, {
      inWrapper: true, breakPages: true, ignoreLastRenderedPageBreak: true,
      useBase64URL: true, renderHeaders: true, renderFooters: true,
      renderFootnotes: true, renderEndnotes: true, renderComments: false, renderChanges: false
    });
    if (document.fonts && document.fonts.ready) await document.fonts.ready;
    await waitForImages(els.stage);

    const wrap = els.stage.querySelector('.docx-wrapper');
    if (!wrap) throw new Error('empty document');
    wrap.style.cssText += ';padding:0;background:#fff;display:block';
    const sections = Array.from(wrap.querySelectorAll(':scope > section.docx'));
    if (!sections.length) throw new Error('empty document');
    sections.forEach((s) => paginate(s));

    const pages = Array.from(wrap.querySelectorAll(':scope > section.docx'));
    let pdf = null;
    for (let i = 0; i < pages.length; i++) {
      const el = pages[i];
      const wPx = el.getBoundingClientRect().width, hPx = parseFloat(el.style.height);
      const canvas = await html2canvas(el, { scale: IMG_SCALE, backgroundColor: '#fff', useCORS: true, logging: false,
                                             width: Math.ceil(wPx), height: Math.ceil(hPx) });
      const wPt = wPx * 0.75, hPt = hPx * 0.75, orient = wPt > hPt ? 'l' : 'p';
      if (!pdf) pdf = new jspdf.jsPDF({ unit: 'pt', format: [wPt, hPt], orientation: orient, compress: true });
      else pdf.addPage([wPt, hPt], orient);
      pdf.addImage(canvas.toDataURL('image/jpeg', JPEG_QUALITY), 'JPEG', 0, 0, wPt, hPt, undefined, 'FAST');
      canvas.width = canvas.height = 0;
    }
    const blob = pdf.output('blob');
    els.stage.innerHTML = '';
    return { blob, pages: pages.length };
  }

  function waitForImages(root) {
    const imgs = Array.from(root.querySelectorAll('img')).filter((i) => !i.complete);
    return Promise.all(imgs.map((i) => new Promise((r) => { i.onload = i.onerror = r; })));
  }

  /* ---------- pagination ----------
     docx-preview gives one tall "page" per section. Here we cut it into real pages that
     keep the section's page size and margins, repeat header/footer, never split a line of
     text, and split tables between rows. */
  function paginate(section) {
    const cs = getComputedStyle(section);
    const pageH = parseFloat(cs.minHeight);
    const padT = parseFloat(cs.paddingTop), padB = parseFloat(cs.paddingBottom);
    const header = section.querySelector(':scope > header');
    const footer = section.querySelector(':scope > footer');
    const article = section.querySelector(':scope > article');
    const outerH = (e) => {
      if (!e) return 0;
      const c = getComputedStyle(e);
      return e.getBoundingClientRect().height + parseFloat(c.marginTop) + parseFloat(c.marginBottom);
    };
    const avail = pageH - padT - padB - outerH(header) - outerH(footer);

    // 1) measure every block (tables are measured row by row so they can split)
    const aTop = article ? article.getBoundingClientRect().top : 0;
    const units = [];
    Array.from(article ? article.children : []).forEach((el) => {
      const c = getComputedStyle(el);
      if (el.tagName === 'TABLE' && el.rows.length > 1) {
        const mb = parseFloat(c.marginBottom);
        Array.from(el.rows).forEach((tr, k, all) => {
          const r = tr.getBoundingClientRect();
          units.push({ node: tr, table: el, top: r.top - aTop, bottom: r.bottom - aTop + (k === all.length - 1 ? mb : 0) });
        });
      } else {
        const r = el.getBoundingClientRect();
        units.push({ node: el, top: r.top - aTop, bottom: r.bottom - aTop + parseFloat(c.marginBottom),
                     heading: /heading|title/i.test(el.className) });
      }
    });

    // 2) greedy fill
    const groups = [[]];
    let start = null;
    units.forEach((u) => {
      const cur = groups[groups.length - 1];
      if (start === null) start = u.top;
      if (cur.length && u.bottom - start > avail) {
        const moved = [];                                   // keep a heading with the text that follows it
        while (cur.length > 1 && cur[cur.length - 1].heading) moved.unshift(cur.pop());
        groups.push(moved.concat([u]));
        start = groups[groups.length - 1][0].top;
      } else cur.push(u);
    });

    // 3) build the page elements
    const mkPage = () => {
      const p = section.cloneNode(false);
      p.style.height = pageH + 'px'; p.style.minHeight = pageH + 'px';
      p.style.margin = '0'; p.style.boxShadow = 'none'; p.style.overflow = 'hidden';
      if (header) p.appendChild(header.cloneNode(true));
      const art = article ? article.cloneNode(false) : document.createElement('article');
      p.appendChild(art);
      if (footer) p.appendChild(footer.cloneNode(true));
      return { p, art };
    };
    const pages = groups.map((g) => {
      const { p, art } = mkPage();
      let shell = null, shellTable = null;
      g.forEach((u) => {
        if (u.table) {
          if (shellTable !== u.table) {
            shellTable = u.table; shell = u.table.cloneNode(false);
            const cg = u.table.querySelector(':scope > colgroup'); if (cg) shell.appendChild(cg.cloneNode(true));
            shell.appendChild(document.createElement('tbody'));
            art.appendChild(shell);
          }
          shell.lastChild.appendChild(u.node);
        } else { shellTable = null; art.appendChild(u.node); }
      });
      return p;
    });
    pages.forEach((p) => section.parentNode.insertBefore(p, section));
    section.remove();
  }
})();

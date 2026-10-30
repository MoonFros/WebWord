/* ============================================================
   WebWord DOCX engine v2
   Export uses the maintained `docx` OOXML library (valid OPC packages).
   Import is a conservative, namespace-aware WordprocessingML reader.
   No network is required for local documents or embedded images.
   ============================================================ */
(function (global) {
  'use strict';

  const W = 'http://schemas.openxmlformats.org/wordprocessingml/2006/main';
  const R = 'http://schemas.openxmlformats.org/officeDocument/2006/relationships';
  const A = 'http://schemas.openxmlformats.org/drawingml/2006/main';
  const REL = 'http://schemas.openxmlformats.org/package/2006/relationships';
  const XML = 'http://www.w3.org/XML/1998/namespace';
  const MAX_XML = 24 * 1024 * 1024;
  const MAX_MEDIA = 32 * 1024 * 1024;
  const MAX_TOTAL = 160 * 1024 * 1024;

  const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  const pxToTwip = v => Math.round((parseFloat(v) || 0) * 15);
  const ptToTwip = v => Math.round((parseFloat(v) || 0) * 20);
  const twipToPx = v => (parseFloat(v) || 0) / 15;
  const emuToPx = v => Math.round((parseFloat(v) || 0) / 9525);
  const local = n => (n.localName || n.nodeName || '').replace(/^.*:/, '');
  const isW = n => n && n.nodeType === 1 && /wordprocessingml\/(?:2006\/)?main$/.test(n.namespaceURI || '');
  const kids = (n, name) => Array.from(n ? n.childNodes : []).filter(x => x.nodeType === 1 && isW(x) && (!name || local(x) === name));
  const kid = (n, name) => kids(n, name)[0] || null;
  const desc = (n, name) => Array.from(n ? n.getElementsByTagName('*') : []).filter(x => isW(x) && local(x) === name);
  const attr = (n, name, fallback) => {
    if (!n) return fallback;
    const v = n.getAttributeNS(W, name) ?? n.getAttribute('w:' + name) ?? n.getAttribute(name);
    return v == null ? fallback : v;
  };
  const rAttr = (n, name) => n ? (n.getAttributeNS(R, name) || n.getAttribute('r:' + name) || '') : '';
  const onOff = (n, d) => {
    if (!n) return d;
    const v = attr(n, 'val', 'true');
    return !/^(0|false|off|none)$/i.test(v);
  };
  const escHtml = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const safeId = s => String(s || 'section').replace(/[^\w.-]+/g, '_').replace(/^[^A-Za-z_]+/, '').slice(0, 60) || 'section';

  function colorHex(value) {
    if (!value || value === 'transparent' || value === 'auto') return '';
    value = String(value).trim();
    if (/^#[0-9a-f]{6}$/i.test(value)) return value.slice(1).toUpperCase();
    if (/^#[0-9a-f]{3}$/i.test(value)) return value.slice(1).split('').map(c => c + c).join('').toUpperCase();
    const m = value.match(/rgba?\(\s*([\d.]+)[,\s]+([\d.]+)[,\s]+([\d.]+)(?:[,/\s]+([\d.%]+))?\s*\)/i);
    if (!m) return '';
    if (m[4] != null) {
      const alpha = m[4].endsWith('%') ? parseFloat(m[4]) / 100 : parseFloat(m[4]);
      if (alpha === 0) return '';
    }
    const h = x => clamp(Math.round(parseFloat(x) || 0), 0, 255).toString(16).padStart(2, '0');
    return (h(m[1]) + h(m[2]) + h(m[3])).toUpperCase();
  }

  function safeUrl(url, allowInternal) {
    const v = String(url || '').trim();
    if (!v) return '';
    if (allowInternal && v.startsWith('#')) return v;
    if (/^(https?:|mailto:|tel:)/i.test(v)) return v;
    return '';
  }

  function dataUrlBytes(url) {
    const comma = url.indexOf(',');
    if (comma < 0) throw new Error('Invalid embedded image');
    const header = url.slice(0, comma);
    const payload = url.slice(comma + 1);
    const mime = (header.match(/^data:([^;,]+)/) || [])[1] || 'application/octet-stream';
    if (/;base64/i.test(header)) {
      const bin = atob(payload);
      const out = new Uint8Array(bin.length);
      for (let i = 0; i < bin.length; i++) out[i] = bin.charCodeAt(i);
      return { mime, bytes: out };
    }
    return { mime, bytes: new TextEncoder().encode(decodeURIComponent(payload)) };
  }

  function bytesToDataUrl(bytes, mime) {
    let bin = '';
    const chunk = 0x8000;
    for (let i = 0; i < bytes.length; i += chunk) bin += String.fromCharCode.apply(null, bytes.subarray(i, i + chunk));
    return 'data:' + mime + ';base64,' + btoa(bin);
  }

  async function fetchBytes(url) {
    const controller = typeof AbortController !== 'undefined' ? new AbortController() : null;
    const timer = controller ? setTimeout(() => controller.abort(), 10000) : null;
    try {
      const res = await fetch(url, { signal: controller ? controller.signal : undefined, credentials: 'omit' });
      if (!res.ok) throw new Error('HTTP ' + res.status);
      const bytes = new Uint8Array(await res.arrayBuffer());
      if (bytes.length > MAX_MEDIA) throw new Error('Image is too large');
      return bytes;
    } finally { if (timer) clearTimeout(timer); }
  }

  function sniffMime(bytes) {
    if (bytes.length > 8 && bytes[0] === 0x89 && bytes[1] === 0x50 && bytes[2] === 0x4e && bytes[3] === 0x47) return 'image/png';
    if (bytes.length > 3 && bytes[0] === 0xff && bytes[1] === 0xd8) return 'image/jpeg';
    if (bytes.length > 6 && bytes[0] === 0x47 && bytes[1] === 0x49 && bytes[2] === 0x46) return 'image/gif';
    if (bytes.length > 2 && bytes[0] === 0x42 && bytes[1] === 0x4d) return 'image/bmp';
    if (bytes.length > 12 && bytes[0] === 0x52 && bytes[1] === 0x49 && bytes[2] === 0x46 && bytes[3] === 0x46) return 'image/webp';
    const head = new TextDecoder().decode(bytes.subarray(0, 200)).trim();
    if (/^<\?xml|^<svg/i.test(head)) return 'image/svg+xml';
    return 'application/octet-stream';
  }

  function imageSize(img, contentWidth) {
    const nw = img.naturalWidth || parseFloat(img.getAttribute('width')) || parseFloat(img.dataset.wwNaturalWidth) || 320;
    const nh = img.naturalHeight || parseFloat(img.getAttribute('height')) || parseFloat(img.dataset.wwNaturalHeight) || 240;
    let w = nw, h = nh;
    const sw = img.style.width || img.getAttribute('width') || '';
    const sh = img.style.height || img.getAttribute('height') || '';
    if (sw && String(sw).includes('%')) w = contentWidth * parseFloat(sw) / 100;
    else if (sw) w = parseFloat(sw) || nw;
    if (sh && String(sh).includes('%')) h = contentWidth * parseFloat(sh) / 100;
    else if (sh) h = parseFloat(sh) || nh;
    if (!sh && sw) h = nh * w / nw;
    if (!sw && sh) w = nw * h / nh;
    if (w > contentWidth) { h *= contentWidth / w; w = contentWidth; }
    return { width: Math.max(1, Math.round(w)), height: Math.max(1, Math.round(h)), nw, nh };
  }

  async function prepareImage(img, contentWidth) {
    const src = img.getAttribute('src') || '';
    if (!src) throw new Error('A picture has no source. Remove or replace it before exporting.');
    if (!/^(data:image\/|blob:|https?:)/i.test(src)) throw new Error('Only embedded or http(s) pictures can be exported. Replace the picture: ' + src.slice(0, 60));
    let bytes, mime;
    if (src.startsWith('data:')) ({ mime, bytes } = dataUrlBytes(src));
    else {
      bytes = await fetchBytes(src);
      mime = img.dataset.wwMime || sniffMime(bytes);
    }
    if (mime === 'application/octet-stream') mime = sniffMime(bytes);
    if (bytes.length > MAX_MEDIA) throw new Error('A picture exceeds the 32 MB export limit.');
    const size = imageSize(img, contentWidth);
    const originalType = /jpeg|jpg/.test(mime) ? 'jpg' : mime === 'image/png' ? 'png' : mime === 'image/gif' ? 'gif' : mime === 'image/bmp' ? 'bmp' : '';
    // Keep common raster formats byte-for-byte when possible. SVG/WEBP/AVIF and
    // oversized images are rasterized so Word/phone viewers do not need codecs.
    if (originalType && Math.max(size.nw, size.nh) <= 4096 && !(originalType === 'gif' && /svg/i.test(mime))) {
      return { type: originalType, data: bytes, ...size, alt: img.alt || img.title || 'Picture' };
    }
    const blobUrl = URL.createObjectURL(new Blob([bytes], { type: mime }));
    try {
      const loaded = await new Promise((resolve, reject) => {
        const im = new Image();
        im.onload = () => resolve(im);
        im.onerror = () => reject(new Error('A picture could not be decoded. Replace it with PNG or JPEG.'));
        im.src = blobUrl;
      });
      const scale = Math.min(1, 4096 / Math.max(loaded.naturalWidth || 1, loaded.naturalHeight || 1));
      const canvas = document.createElement('canvas');
      canvas.width = Math.max(1, Math.round((loaded.naturalWidth || size.nw) * scale));
      canvas.height = Math.max(1, Math.round((loaded.naturalHeight || size.nh) * scale));
      const ctx = canvas.getContext('2d');
      ctx.drawImage(loaded, 0, 0, canvas.width, canvas.height);
      const out = dataUrlBytes(canvas.toDataURL('image/png'));
      return { type: 'png', data: out.bytes, ...size, alt: img.alt || img.title || 'Picture' };
    } finally { URL.revokeObjectURL(blobUrl); }
  }

  async function prepareImages(root, contentWidth) {
    const map = new Map();
    const imgs = Array.from(root.querySelectorAll('img'));
    // Sequential decoding keeps peak memory predictable on phones.
    for (const img of imgs) map.set(img, await prepareImage(img, contentWidth));
    return map;
  }

  function runStyle(el, inherited) {
    const cs = getComputedStyle(el);
    const p = Object.assign({}, inherited || {});
    const family = (cs.fontFamily || 'Calibri').split(',')[0].trim().replace(/^["']|["']$/g, '');
    if (family) p.font = family;
    const px = parseFloat(cs.fontSize);
    if (px) p.size = Math.max(2, Math.round(px * 1.5));
    const color = colorHex(cs.color);
    if (color) p.color = color;
    p.bold = (parseInt(cs.fontWeight, 10) || (cs.fontWeight === 'bold' ? 700 : 400)) >= 600;
    p.italics = cs.fontStyle === 'italic' || cs.fontStyle === 'oblique';
    const decoration = (cs.textDecorationLine || cs.textDecoration || '');
    p.underline = decoration.includes('underline') ? { type: 'single' } : undefined;
    p.strike = decoration.includes('line-through');
    p.subScript = cs.verticalAlign === 'sub';
    p.superScript = cs.verticalAlign === 'super';
    p.smallCaps = /small-caps/.test(cs.fontVariant || '');
    const bg = colorHex(cs.backgroundColor);
    p.shading = bg ? { type: 'clear', color: 'auto', fill: bg } : undefined;
    const tag = local(el).toLowerCase();
    if (tag === 'b' || tag === 'strong') p.bold = true;
    if (tag === 'i' || tag === 'em') p.italics = true;
    if (tag === 'u' || tag === 'ins') p.underline = { type: 'single' };
    if (tag === 's' || tag === 'strike' || tag === 'del') p.strike = true;
    if (tag === 'sub') { p.subScript = true; p.superScript = false; }
    if (tag === 'sup') { p.superScript = true; p.subScript = false; }
    if (tag === 'code' || tag === 'kbd' || tag === 'samp') p.font = 'Consolas';
    const lang = el.getAttribute('lang') || (inherited && inherited.language && inherited.language.value);
    if (lang) p.language = { value: lang };
    return p;
  }

  function paragraphStyle(el) {
    const cs = getComputedStyle(el);
    const opts = {};
    const align = { left: 'left', start: 'left', right: 'right', end: 'right', center: 'center', justify: 'both', '-webkit-center': 'center' }[cs.textAlign];
    if (align) opts.alignment = align;
    if (cs.direction === 'rtl') opts.bidirectional = true;
    const before = pxToTwip(cs.marginTop), after = pxToTwip(cs.marginBottom);
    const spacing = {};
    if (before) spacing.before = before;
    if (after) spacing.after = after;
    const lh = cs.lineHeight;
    if (lh && lh !== 'normal') {
      if (/px$/.test(lh)) { spacing.line = pxToTwip(lh); spacing.lineRule = 'exact'; }
      else if (/pt$/.test(lh)) { spacing.line = ptToTwip(lh); spacing.lineRule = 'exact'; }
      else if (!isNaN(parseFloat(lh))) { spacing.line = Math.round(parseFloat(lh) * 240); spacing.lineRule = 'auto'; }
    }
    if (Object.keys(spacing).length) opts.spacing = spacing;
    const left = pxToTwip(cs.marginLeft), right = pxToTwip(cs.marginRight);
    const first = pxToTwip(cs.textIndent);
    const indent = {};
    if (left) indent.left = left;
    if (right) indent.right = right;
    if (first > 0) indent.firstLine = first;
    else if (first < 0) indent.hanging = -first;
    if (Object.keys(indent).length) opts.indent = indent;
    const bg = colorHex(cs.backgroundColor);
    if (bg && !/^(li|td|th|table|ul|ol)$/i.test(local(el))) opts.shading = { type: 'clear', color: 'auto', fill: bg };
    if (/^h[1-6]$/i.test(local(el))) { opts.keepNext = true; opts.outlineLevel = parseInt(local(el).slice(1), 10) - 1; }
    if (cs.borderLeftStyle !== 'none' && parseFloat(cs.borderLeftWidth)) {
      opts.border = { left: { style: 'single', size: Math.max(2, Math.round(parseFloat(cs.borderLeftWidth) * 6)), color: colorHex(cs.borderLeftColor) || '9DC3E6', space: 8 } };
    }
    return opts;
  }

  const BLOCK_TAGS = new Set(['p', 'div', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'ul', 'ol', 'li', 'table', 'blockquote', 'pre', 'hr', 'figure', 'figcaption', 'section', 'article', 'nav', 'aside', 'header', 'footer', 'main', 'dl', 'dt', 'dd']);
  const isBlockNode = n => n.nodeType === 1 && BLOCK_TAGS.has(local(n).toLowerCase());

  function makeContext(D, contentWidth, meta) {
    return {
      D, contentWidth, meta: meta || {}, images: new Map(), numbering: [], comments: [], commentIds: new Map(), bookmarks: new Map(),
      pendingPageBreak: false, headingIndex: 0, warnings: []
    };
  }

  function bookmarkName(el, ctx) {
    const explicit = el.getAttribute('data-bookmark') || el.id;
    if (explicit) return safeId(explicit);
    if (/^h[1-6]$/i.test(local(el))) return 'ww_heading_' + (++ctx.headingIndex);
    return '';
  }

  function inlineNodes(nodes, style, ctx) {
    const out = [];
    const D = ctx.D;
    for (const n of nodes) {
      if (n.nodeType === 3) {
        const text = n.nodeValue.replace(/\u200B/g, '');
        if (text) out.push(new D.TextRun(Object.assign({}, style, { text })));
        continue;
      }
      if (n.nodeType !== 1) continue;
      const tag = local(n).toLowerCase();
      if (tag === 'br') { out.push(new D.TextRun(Object.assign({}, style, { break: 1 }))); continue; }
      if (tag === 'hr') { if ((n.className || '').includes('page-break')) out.push(new D.PageBreak()); continue; }
      if (tag === 'wbr') continue;
      if (tag === 'img') {
        const im = ctx.images.get(n);
        if (!im) continue;
        out.push(new D.ImageRun({ type: im.type, data: im.data, transformation: { width: im.width, height: im.height }, altText: { title: im.alt, description: im.alt, name: im.alt.slice(0, 60) } }));
        continue;
      }
      if (n.dataset && n.dataset.footnote) {
        const noteHtml = n.dataset.footnote;
        const holder = document.createElement('div'); holder.innerHTML = noteHtml;
        const paras = blocksFromContainer(holder, ctx, {}).filter(x => x instanceof D.Paragraph);
        out.push(new D.FootnoteReferenceRun({ children: paras.length ? paras : [new D.Paragraph('')] }));
        continue;
      }
      const nextStyle = runStyle(n, style);
      if (n.dataset && n.dataset.commentId) {
        const sourceId = n.dataset.commentId;
        const c = (ctx.meta.comments || {})[sourceId] || {author: 'Reviewer', text: n.title || 'Comment'};
        let numeric = ctx.commentIds.get(sourceId);
        if (numeric == null) {
          numeric = ctx.comments.length;
          ctx.commentIds.set(sourceId, numeric);
          ctx.comments.push({id: numeric, author: c.author || 'Reviewer', date: c.date ? new Date(c.date) : new Date(), children: [new D.Paragraph(String(c.text || ''))]});
        }
        const isAnchor = (n.className || '').includes('ww-comment-anchor');
        const children = isAnchor ? [] : inlineNodes(Array.from(n.childNodes), nextStyle, ctx);
        out.push(new D.CommentRangeStart(numeric), ...children, new D.CommentRangeEnd(numeric), new D.CommentReference(numeric));
        continue;
      }
      if (tag === 'a') {
        const href = n.getAttribute('href') || '';
        const children = inlineNodes(Array.from(n.childNodes), Object.assign({}, nextStyle, { color: nextStyle.color || '0563C1', underline: { type: 'single' } }), ctx);
        if (href.startsWith('#')) out.push(new D.InternalHyperlink({ anchor: safeId(href.slice(1)), children }));
        else {
          const url = safeUrl(href);
          if (url) out.push(new D.ExternalHyperlink({ link: url, children }));
          else out.push(...children);
        }
        continue;
      }
      if (n.id && !n.dataset.commentId) {
        const name = safeId(n.id);
        out.push(new D.Bookmark({ id: name, children: inlineNodes(Array.from(n.childNodes), nextStyle, ctx) }));
        continue;
      }
      out.push(...inlineNodes(Array.from(n.childNodes), nextStyle, ctx));
    }
    return out;
  }

  function paragraphFromNodes(nodes, el, ctx, extra) {
    const D = ctx.D;
    const style = runStyle(el);
    const opts = Object.assign(paragraphStyle(el), extra || {});
    let children = inlineNodes(nodes, style, ctx);
    const name = bookmarkName(el, ctx);
    if (name && !opts._noBookmark) {
      children = [new D.Bookmark({ id: name, children })];
    }
    delete opts._noBookmark;
    if (ctx.pendingPageBreak) { opts.pageBreakBefore = true; ctx.pendingPageBreak = false; }
    const tag = local(el).toLowerCase();
    if (/^h[1-6]$/.test(tag) && !opts.style) opts.heading = D.HeadingLevel['HEADING_' + tag.slice(1)];
    if (tag === 'blockquote' && !opts.indent) opts.indent = { left: 480 };
    return new D.Paragraph(Object.assign(opts, { children }));
  }

  function listDefinition(list, ctx, level) {
    const D = ctx.D;
    const tag = local(list).toLowerCase();
    const type = (list.getAttribute('type') || '').toLowerCase();
    const format = tag === 'ul' ? D.LevelFormat.BULLET :
      type === 'a' ? D.LevelFormat.LOWER_LETTER : type === 'A' ? D.LevelFormat.UPPER_LETTER :
      type === 'i' ? D.LevelFormat.LOWER_ROMAN : type === 'I' ? D.LevelFormat.UPPER_ROMAN : D.LevelFormat.DECIMAL;
    const start = clamp(parseInt(list.getAttribute('start') || '1', 10) || 1, 1, 100000);
    const reference = 'ww_list_' + (ctx.numbering.length + 1);
    const levels = [];
    for (let l = 0; l < 9; l++) {
      levels.push({
        level: l, format, start,
        text: format === D.LevelFormat.BULLET ? ['•', '◦', '▪'][l % 3] : '%' + (l + 1) + (format === D.LevelFormat.DECIMAL ? '.' : ')'),
        alignment: D.AlignmentType.LEFT,
        style: { paragraph: { indent: { left: 720 * (l + 1), hanging: 360 } }, run: { font: 'Calibri', size: 22 } }
      });
    }
    ctx.numbering.push({ reference, levels });
    return reference;
  }

  function listBlocks(list, ctx, level, parentRef) {
    const D = ctx.D;
    const ref = parentRef || listDefinition(list, ctx, level);
    const out = [];
    for (const li of kidsHtml(list, 'li')) {
      const nested = [];
      const inline = [];
      const blocks = [];
      for (const n of Array.from(li.childNodes)) {
        if (n.nodeType === 1 && /^(ul|ol)$/i.test(local(n))) nested.push(n);
        else if (isBlockNode(n) && !/^(li)$/i.test(local(n))) blocks.push(n);
        else inline.push(n);
      }
      // A single wrapping <p> is unwrapped; its text belongs to the list item.
      let contentNodes = inline;
      if (!inline.some(n => n.nodeType === 3 && n.nodeValue.trim()) && blocks.length === 1 && /^p$/i.test(local(blocks[0]))) {
        contentNodes = Array.from(blocks[0].childNodes); blocks.length = 0;
      }
      out.push(paragraphFromNodes(contentNodes, li, ctx, { numbering: { reference: ref, level: clamp(level, 0, 8) }, _noBookmark: true }));
      for (const b of blocks) out.push(...blockBlocks(b, ctx));
      for (const nl of nested) out.push(...listBlocks(nl, ctx, level + 1, /^(ul|ol)$/i.test(local(nl)) && local(nl).toLowerCase() === local(list).toLowerCase() ? ref : null));
    }
    return out;
  }

  function kidsHtml(el, tag) {
    return Array.from(el.childNodes).filter(n => n.nodeType === 1 && local(n).toLowerCase() === tag);
  }

  function tableRows(table) {
    const rows = [];
    for (const n of Array.from(table.childNodes)) {
      if (n.nodeType !== 1) continue;
      const t = local(n).toLowerCase();
      if (t === 'tr') rows.push(n);
      else if (t === 'thead' || t === 'tbody' || t === 'tfoot') rows.push(...kidsHtml(n, 'tr'));
    }
    return rows;
  }

  function tableBlocks(table, ctx) {
    const D = ctx.D;
    const rows = tableRows(table);
    if (!rows.length) return [];
    let cols = 1;
    const occupied = [];
    rows.forEach((tr, ri) => {
      occupied[ri] = occupied[ri] || [];
      let c = 0;
      for (const cell of Array.from(tr.children).filter(x => /^(td|th)$/i.test(local(x)))) {
        while (occupied[ri][c]) c++;
        const cs = clamp(parseInt(cell.getAttribute('colspan') || '1', 10) || 1, 1, 63);
        const rs = clamp(parseInt(cell.getAttribute('rowspan') || '1', 10) || 1, 1, rows.length - ri);
        for (let r = 0; r < rs; r++) {
          occupied[ri + r] = occupied[ri + r] || [];
          for (let k = 0; k < cs; k++) occupied[ri + r][c + k] = true;
        }
        c += cs;
      }
      cols = Math.max(cols, c);
    });
    cols = Math.min(cols, 63);
    const colW = Math.floor(ctx.contentWidth / cols);
    const trs = rows.map((tr, ri) => {
      const isHeader = ri === 0 && (tr.parentElement && local(tr.parentElement).toLowerCase() === 'thead' || tr.querySelector(':scope > th'));
      const cells = [];
      for (const cell of Array.from(tr.children).filter(x => /^(td|th)$/i.test(local(x)))) {
        const cs = clamp(parseInt(cell.getAttribute('colspan') || '1', 10) || 1, 1, cols);
        const rs = clamp(parseInt(cell.getAttribute('rowspan') || '1', 10) || 1, 1, rows.length - ri);
        const cp = runStyle(cell);
        const pstyle = paragraphStyle(cell);
        const bg = colorHex(getComputedStyle(cell).backgroundColor) || (local(cell).toLowerCase() === 'th' ? 'D9E2F3' : '');
        let children = blocksFromContainer(cell, ctx, pstyle);
        if (!children.length) children = [new D.Paragraph({ children: [new D.TextRun(cp)] })];
        cells.push(new D.TableCell({
          children, columnSpan: cs > 1 ? cs : undefined, rowSpan: rs > 1 ? rs : undefined,
          width: { size: colW * cs, type: D.WidthType.DXA },
          shading: bg ? { type: 'clear', color: 'auto', fill: bg } : undefined,
          margins: { top: 60, bottom: 60, left: 100, right: 100 },
          verticalAlign: D.VerticalAlign.TOP
        }));
      }
      return new D.TableRow({ children: cells, tableHeader: !!isHeader, cantSplit: true });
    });
    return [new D.Table({
      rows: trs,
      width: { size: ctx.contentWidth, type: D.WidthType.DXA },
      columnWidths: Array.from({ length: cols }, (_, i) => i === cols - 1 ? ctx.contentWidth - colW * (cols - 1) : colW),
      borders: {
        top: { style: D.BorderStyle.SINGLE, size: 4, color: 'A6A6A6' }, bottom: { style: D.BorderStyle.SINGLE, size: 4, color: 'A6A6A6' },
        left: { style: D.BorderStyle.SINGLE, size: 4, color: 'A6A6A6' }, right: { style: D.BorderStyle.SINGLE, size: 4, color: 'A6A6A6' },
        insideHorizontal: { style: D.BorderStyle.SINGLE, size: 4, color: 'A6A6A6' }, insideVertical: { style: D.BorderStyle.SINGLE, size: 4, color: 'A6A6A6' }
      }
    })];
  }

  function blockBlocks(el, ctx) {
    const D = ctx.D;
    const tag = local(el).toLowerCase();
    if (tag === 'ul' || tag === 'ol') return listBlocks(el, ctx, 0, null);
    if (tag === 'table') return tableBlocks(el, ctx);
    if (tag === 'hr') {
      if ((el.className || '').includes('page-break')) { ctx.pendingPageBreak = true; return []; }
      return [new D.Paragraph({ border: { bottom: { style: D.BorderStyle.SINGLE, size: 6, color: '999999', space: 1 } }, spacing: { before: 120, after: 120 } })];
    }
    if (tag === 'pre') {
      const text = el.textContent.replace(/\u200B/g, '');
      const style = Object.assign(runStyle(el), { font: 'Consolas' });
      const lines = text.split('\n');
      const children = [];
      lines.forEach((line, i) => { if (i) children.push(new D.TextRun(Object.assign({}, style, { break: 1 }))); children.push(new D.TextRun(Object.assign({}, style, { text: line }))); });
      const opts = paragraphStyle(el);
      opts.shading = { type: 'clear', color: 'auto', fill: 'F5F5F5' };
      if (ctx.pendingPageBreak) { opts.pageBreakBefore = true; ctx.pendingPageBreak = false; }
      return [new D.Paragraph(Object.assign(opts, { children }))];
    }
    if (['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'li', 'dt', 'dd', 'figcaption'].includes(tag)) {
      const nested = Array.from(el.children).filter(n => /^(ul|ol|table)$/i.test(local(n)));
      if (!nested.length) return [paragraphFromNodes(Array.from(el.childNodes), el, ctx, {})];
      const out = []; let buffer = [];
      const flush = () => { if (buffer.length) { out.push(paragraphFromNodes(buffer, el, ctx, {})); buffer = []; } };
      for (const n of Array.from(el.childNodes)) {
        if (n.nodeType === 1 && /^(ul|ol|table)$/i.test(local(n))) { flush(); out.push(...blockBlocks(n, ctx)); }
        else buffer.push(n);
      }
      flush(); return out;
    }
    return blocksFromContainer(el, ctx, paragraphStyle(el));
  }

  function blocksFromContainer(el, ctx, inheritedParagraph) {
    const D = ctx.D;
    const out = []; let buffer = [];
    const flush = () => {
      if (!buffer.some(n => n.nodeType === 3 ? n.nodeValue.trim() : n.nodeType === 1)) { buffer = []; return; }
      const opts = Object.assign({}, inheritedParagraph || paragraphStyle(el));
      if (ctx.pendingPageBreak) { opts.pageBreakBefore = true; ctx.pendingPageBreak = false; }
      out.push(new D.Paragraph(Object.assign(opts, { children: inlineNodes(buffer, runStyle(el), ctx) })));
      buffer = [];
    };
    for (const n of Array.from(el.childNodes)) {
      if (isBlockNode(n)) { flush(); out.push(...blockBlocks(n, ctx)); }
      else buffer.push(n);
    }
    flush();
    return out;
  }

  function headerFooterParagraph(text, D, isFooter) {
    const children = [];
    const parts = String(text || '').split(/(\{page\}|\{pages\}|\{title\}|\{date\})/gi);
    for (const part of parts) {
      const key = part.toLowerCase();
      if (key === '{page}') children.push(new D.TextRun({ children: [D.PageNumber.CURRENT], size: 18 }));
      else if (key === '{pages}') children.push(new D.TextRun({ children: [D.PageNumber.TOTAL_PAGES], size: 18 }));
      else if (key === '{date}') children.push(new D.TextRun({ text: new Date().toLocaleDateString(), size: 18, color: '666666' }));
      else if (part) children.push(new D.TextRun({ text: key === '{title}' ? (headerFooterParagraph.title || '') : part, size: 18, color: '666666' }));
    }
    return new D.Paragraph({ alignment: isFooter ? D.AlignmentType.CENTER : D.AlignmentType.LEFT, children });
  }

  function defaultStyles(D) {
    const heading = (size, color, italic) => ({
      run: { font: 'Calibri Light', size, color, bold: false, italics: !!italic },
      paragraph: { spacing: { before: 240, after: 80 }, keepNext: true }
    });
    return {
      default: {
        document: { run: { font: 'Calibri', size: 22, color: '000000' }, paragraph: { spacing: { after: 160, line: 276, lineRule: 'auto' } } },
        heading1: heading(32, '2F5496'), heading2: heading(26, '2F5496'), heading3: heading(24, '1F3864'),
        heading4: heading(22, '1F3864', true), heading5: heading(22, '2F5496'), heading6: heading(21, '2F5496')
      },
      paragraphStyles: [
        { id: 'Normal', name: 'Normal', quickFormat: true, run: { font: 'Calibri', size: 22 }, paragraph: { spacing: { after: 160, line: 276 } } },
        { id: 'Title', name: 'Title', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 52, font: 'Calibri Light' }, paragraph: { spacing: { after: 200 } } },
        { id: 'Subtitle', name: 'Subtitle', basedOn: 'Normal', next: 'Normal', quickFormat: true, run: { size: 26, color: '595959' } }
      ],
      characterStyles: [{ id: 'Hyperlink', name: 'Hyperlink', run: { color: '0563C1', underline: { type: 'single' } } }]
    };
  }

  async function buildDocxBlob(rootEl, meta) {
    const D = global.docx;
    if (!D || !D.Packer) throw new Error('Word export engine is not loaded. Reload WebWord while online once.');
    meta = meta || {};
    const pw = meta.pageWidthIn || 8.5, ph = meta.pageHeightIn || 11;
    const ml = meta.marginL ?? 1, mr = meta.marginR ?? 1, mt = meta.marginT ?? 1, mb = meta.marginB ?? 1;
    const contentWidth = Math.max(1440, Math.round((pw - ml - mr) * 1440));
    const contentPx = contentWidth / 15;
    const holder = document.createElement('div');
    holder.setAttribute('aria-hidden', 'true');
    holder.style.cssText = 'position:fixed;left:-100000px;top:0;visibility:hidden;pointer-events:none;';
    const clone = rootEl.cloneNode(true);
    clone.removeAttribute('contenteditable'); clone.removeAttribute('id');
    clone.className = 'page ww-export-render';
    clone.style.cssText += ';width:' + (pw * 96) + 'px;padding:' + (mt * 96) + 'px ' + (mr * 96) + 'px ' + (mb * 96) + 'px ' + (ml * 96) + 'px;box-shadow:none;margin:0;';
    holder.appendChild(clone); document.body.appendChild(holder);
    try {
      const images = await prepareImages(clone, contentPx);
      const ctx = makeContext(D, contentWidth, meta); ctx.images = images;
      let body = blocksFromContainer(clone, ctx, {});
      if (ctx.pendingPageBreak) body.push(new D.Paragraph({ pageBreakBefore: true }));
      if (!body.length) body = [new D.Paragraph('')];
      // A table must be followed by a paragraph in Word's body model.
      if (body[body.length - 1] instanceof D.Table) body.push(new D.Paragraph(''));
      headerFooterParagraph.title = meta.title || 'Untitled Document';
      const headers = {}, footers = {};
      if (meta.header) headers.default = new D.Header({ children: [headerFooterParagraph(meta.header, D, false)] });
      if (meta.footer) footers.default = new D.Footer({ children: [headerFooterParagraph(meta.footer, D, true)] });
      const doc = new D.Document({
        title: meta.title || 'Untitled Document', creator: meta.author || 'WebWord', lastModifiedBy: 'WebWord',
        description: 'Created with WebWord', revision: 1,
        features: { updateFields: true },
        styles: defaultStyles(D),
        numbering: ctx.numbering.length ? { config: ctx.numbering } : undefined,
        comments: ctx.comments.length ? {children: ctx.comments} : undefined,
        background: meta.pageColor && colorHex(meta.pageColor) && colorHex(meta.pageColor) !== 'FFFFFF' ? { color: colorHex(meta.pageColor) } : undefined,
        sections: [{
          properties: {
            page: {
              size: { width: Math.round(pw * 1440), height: Math.round(ph * 1440), orientation: pw > ph ? D.PageOrientation.LANDSCAPE : D.PageOrientation.PORTRAIT },
              margin: { top: Math.round(mt * 1440), right: Math.round(mr * 1440), bottom: Math.round(mb * 1440), left: Math.round(ml * 1440), header: 720, footer: 720, gutter: 0 }
            }
          },
          headers: Object.keys(headers).length ? headers : undefined,
          footers: Object.keys(footers).length ? footers : undefined,
          children: body
        }]
      });
      const blob = await D.Packer.toBlob(doc);
      if (!blob || blob.size < 200) throw new Error('Word export produced an empty package.');
      return blob;
    } finally { if (holder.parentNode) holder.parentNode.removeChild(holder); }
  }

  /* ---------------------------- IMPORT ---------------------------- */

  function parseXml(text) {
    const doc = new DOMParser().parseFromString(text, 'application/xml');
    if (doc.getElementsByTagName('parsererror').length) throw new Error('The document contains invalid XML.');
    return doc;
  }

  function normalizePart(base, target) {
    if (!target) return '';
    if (target.startsWith('/')) return target.slice(1);
    const parts = (base ? base.split('/').slice(0, -1) : []);
    for (const seg of target.split('/')) {
      if (seg === '.' || !seg) continue;
      if (seg === '..') parts.pop(); else parts.push(seg);
    }
    return parts.join('/');
  }

  async function readXmlPart(zip, path, warnings) {
    const entry = zip.file(path);
    if (!entry) return null;
    const size = entry._data && entry._data.uncompressedSize;
    if (size > MAX_XML) throw new Error('Document part is too large: ' + path);
    return parseXml(await entry.async('string'));
  }

  async function readRels(zip, partPath) {
    const dir = partPath.includes('/') ? partPath.slice(0, partPath.lastIndexOf('/') + 1) : '';
    const file = partPath.slice(dir.length);
    const relPath = dir + '_rels/' + file + '.rels';
    const doc = await readXmlPart(zip, relPath);
    const map = {};
    if (!doc) return map;
    for (const rel of Array.from(doc.documentElement.childNodes).filter(n => n.nodeType === 1)) {
      map[rel.getAttribute('Id')] = {
        type: rel.getAttribute('Type') || '',
        target: rel.getAttribute('Target') || '',
        mode: rel.getAttribute('TargetMode') || 'Internal',
        path: normalizePart(partPath, rel.getAttribute('Target') || '')
      };
    }
    return map;
  }

  function readRunProps(rPr, styles, charStyleId) {
    let p = {};
    if (charStyleId && styles[charStyleId]) p = Object.assign(p, styles[charStyleId].run || {});
    if (!rPr) return p;
    const fonts = kid(rPr, 'rFonts');
    if (fonts) p.font = attr(fonts, 'ascii') || attr(fonts, 'hAnsi') || p.font;
    const sz = kid(rPr, 'sz'); if (sz) p.size = parseFloat(attr(sz, 'val', '22')) / 2;
    const color = kid(rPr, 'color'); if (color && attr(color, 'val') !== 'auto') p.color = attr(color, 'val');
    const b = kid(rPr, 'b'); if (b) p.bold = onOff(b, true);
    const i = kid(rPr, 'i'); if (i) p.italic = onOff(i, true);
    const u = kid(rPr, 'u'); if (u) p.underline = attr(u, 'val', 'single') !== 'none';
    const strike = kid(rPr, 'strike'); if (strike) p.strike = onOff(strike, true);
    const va = kid(rPr, 'vertAlign'); if (va) p.vert = attr(va, 'val');
    const shd = kid(rPr, 'shd'); if (shd && attr(shd, 'fill') && attr(shd, 'fill') !== 'auto') p.background = attr(shd, 'fill');
    const hl = kid(rPr, 'highlight'); if (hl) p.background = highlightHex(attr(hl, 'val'));
    const caps = kid(rPr, 'smallCaps'); if (caps) p.smallCaps = onOff(caps, true);
    const lang = kid(rPr, 'lang'); if (lang) p.lang = attr(lang, 'val');
    const rtl = kid(rPr, 'rtl'); if (rtl) p.rtl = onOff(rtl, true);
    return p;
  }

  function highlightHex(name) {
    return ({ yellow: 'FFFF00', green: '00FF00', cyan: '00FFFF', magenta: 'FF00FF', blue: '0000FF', red: 'FF0000', darkBlue: '00008B', darkCyan: '008080', darkGreen: '006400', darkMagenta: '800080', darkRed: '800000', darkYellow: '808000', darkGray: 'A9A9A9', lightGray: 'D3D3D3', black: '000000', white: 'FFFFFF' })[name] || '';
  }

  function runCss(p) {
    let css = '';
    if (p.font) css += 'font-family:' + cssEscape(p.font) + ';';
    if (p.size) css += 'font-size:' + p.size + 'pt;';
    if (p.color && /^[0-9a-f]{6}$/i.test(p.color)) css += 'color:#' + p.color + ';';
    if (p.background && /^[0-9a-f]{6}$/i.test(p.background)) css += 'background-color:#' + p.background + ';';
    if (p.smallCaps) css += 'font-variant:small-caps;';
    return css;
  }
  function cssEscape(s) { return String(s).replace(/[;{}<>\\]/g, ''); }

  function wrapRun(content, p) {
    const span = document.createElement('span');
    const css = runCss(p);
    if (css) span.setAttribute('style', css);
    if (p.lang) span.setAttribute('lang', p.lang);
    if (p.rtl) span.setAttribute('dir', 'rtl');
    if (typeof content === 'string') span.textContent = content;
    else if (content) span.appendChild(content);
    let node = span;
    if (p.bold) { const e = document.createElement('b'); e.appendChild(node); node = e; }
    if (p.italic) { const e = document.createElement('i'); e.appendChild(node); node = e; }
    if (p.underline) { const e = document.createElement('u'); e.appendChild(node); node = e; }
    if (p.strike) { const e = document.createElement('s'); e.appendChild(node); node = e; }
    if (p.vert === 'subscript') { const e = document.createElement('sub'); e.appendChild(node); node = e; }
    if (p.vert === 'superscript') { const e = document.createElement('sup'); e.appendChild(node); node = e; }
    return node;
  }

  function parseStyles(doc) {
    const styles = {};
    if (!doc) return styles;
    const defaults = kid(doc.documentElement, 'docDefaults');
    const baseRun = defaults ? readRunProps(kid(kid(defaults, 'rPrDefault'), 'rPr'), {}) : {};
    for (const s of kids(doc.documentElement, 'style')) {
      const id = attr(s, 'styleId');
      if (!id) continue;
      const name = kid(s, 'name');
      const based = kid(s, 'basedOn');
      const rPr = kid(s, 'rPr'), pPr = kid(s, 'pPr');
      styles[id] = { id, name: name ? attr(name, 'val', id) : id, basedOn: based ? attr(based, 'val') : '', run: readRunProps(rPr, {}), pPr, raw: s };
    }
    const resolve = (id, seen) => {
      seen = seen || new Set();
      if (!id || seen.has(id) || !styles[id]) return { run: Object.assign({}, baseRun), pPr: null };
      seen.add(id);
      const s = styles[id];
      const parent = resolve(s.basedOn, seen);
      return { run: Object.assign(parent.run, s.run), pPr: s.pPr || parent.pPr };
    };
    for (const id of Object.keys(styles)) {
      const r = resolve(id);
      styles[id].resolvedRun = r.run; styles[id].resolvedPPr = r.pPr;
    }
    styles.__default = { run: baseRun, resolvedRun: baseRun, resolvedPPr: null };
    return styles;
  }

  function parseNumbering(doc) {
    const nums = {};
    if (!doc) return nums;
    const abstracts = {};
    for (const a of kids(doc.documentElement, 'abstractNum')) {
      const id = attr(a, 'abstractNumId');
      const levels = {};
      for (const l of kids(a, 'lvl')) {
        const ilvl = parseInt(attr(l, 'ilvl', '0'), 10);
        const fmt = kid(l, 'numFmt');
        const start = kid(l, 'start');
        levels[ilvl] = { fmt: fmt ? attr(fmt, 'val', 'decimal') : 'decimal', start: start ? parseInt(attr(start, 'val', '1'), 10) : 1 };
      }
      abstracts[id] = levels;
    }
    for (const n of kids(doc.documentElement, 'num')) {
      const id = attr(n, 'numId');
      const ab = kid(n, 'abstractNumId');
      const levels = Object.assign({}, abstracts[ab ? attr(ab, 'val') : ''] || {});
      for (const ov of kids(n, 'lvlOverride')) {
        const ilvl = parseInt(attr(ov, 'ilvl', '0'), 10);
        const so = kid(ov, 'startOverride');
        const lvl = kid(ov, 'lvl');
        levels[ilvl] = Object.assign({}, levels[ilvl] || { fmt: 'decimal', start: 1 });
        if (so) levels[ilvl].start = parseInt(attr(so, 'val', '1'), 10);
        if (lvl) { const f = kid(lvl, 'numFmt'); if (f) levels[ilvl].fmt = attr(f, 'val', 'decimal'); }
      }
      nums[id] = levels;
    }
    return nums;
  }

  function paragraphOptions(pNode, styles) {
    const pPr = kid(pNode, 'pPr');
    let inherited = {};
    let styleId = '';
    let tag = 'p';
    if (pPr) {
      const ps = kid(pPr, 'pStyle');
      styleId = ps ? attr(ps, 'val', '') : '';
      if (styleId && styles[styleId]) {
        inherited = Object.assign({}, styles[styleId].resolvedRun || {});
        const name = (styles[styleId].name || '').toLowerCase();
        const m = name.match(/^heading\s*([1-6])$/i) || styleId.match(/^Heading([1-6])$/i);
        if (m) tag = 'h' + m[1];
        else if (name === 'title') tag = 'h1';
        else if (name === 'subtitle') tag = 'h2';
      }
    }
    const effectivePr = pPr || (styles[styleId] && styles[styleId].resolvedPPr);
    let css = '', num = null, pageBreak = false;
    const readPr = pr => {
      if (!pr) return;
      const jc = kid(pr, 'jc');
      if (jc) css += 'text-align:' + ({ left: 'left', start: 'left', right: 'right', end: 'right', center: 'center', both: 'justify', distribute: 'justify' }[attr(jc, 'val')] || 'left') + ';';
      const ind = kid(pr, 'ind');
      if (ind) {
        const left = twipToPx(attr(ind, 'left', attr(ind, 'start', '0')));
        const right = twipToPx(attr(ind, 'right', attr(ind, 'end', '0')));
        const first = twipToPx(attr(ind, 'firstLine', '0'));
        const hanging = twipToPx(attr(ind, 'hanging', '0'));
        if (left) css += 'margin-left:' + left + 'px;';
        if (right) css += 'margin-right:' + right + 'px;';
        if (first) css += 'text-indent:' + first + 'px;';
        else if (hanging) css += 'text-indent:-' + hanging + 'px;';
      }
      const sp = kid(pr, 'spacing');
      if (sp) {
        if (attr(sp, 'before') != null) css += 'margin-top:' + twipToPx(attr(sp, 'before')) + 'px;';
        if (attr(sp, 'after') != null) css += 'margin-bottom:' + twipToPx(attr(sp, 'after')) + 'px;';
        const line = attr(sp, 'line');
        if (line) css += 'line-height:' + (attr(sp, 'lineRule', 'auto') === 'auto' ? parseFloat(line) / 240 : twipToPx(line) + 'px') + ';';
      }
      const shd = kid(pr, 'shd');
      if (shd && attr(shd, 'fill') && attr(shd, 'fill') !== 'auto') css += 'background-color:#' + attr(shd, 'fill') + ';';
      const bidi = kid(pr, 'bidi'); if (bidi && onOff(bidi, true)) css += 'direction:rtl;';
      const pb = kid(pr, 'pageBreakBefore'); if (pb && onOff(pb, true)) pageBreak = true;
      const outline = kid(pr, 'outlineLvl');
      if (outline && tag === 'p') { const lvl = parseInt(attr(outline, 'val', '9'), 10); if (lvl >= 0 && lvl < 6) tag = 'h' + (lvl + 1); }
    };
    if (styles[styleId] && styles[styleId].resolvedPPr) readPr(styles[styleId].resolvedPPr);
    readPr(pPr);
    if (pPr) {
      const np = kid(pPr, 'numPr');
      if (np) {
        const ni = kid(np, 'numId'), il = kid(np, 'ilvl');
        const numId = ni ? attr(ni, 'val') : '';
        if (numId && numId !== '0') num = { numId, ilvl: il ? clamp(parseInt(attr(il, 'val', '0'), 10) || 0, 0, 8) : 0 };
      }
    }
    return { tag, css, num, inherited, pageBreak, styleId };
  }

  function makeParagraph(info, contentNodes) {
    const el = document.createElement(info.tag || 'p');
    if (info.css) el.setAttribute('style', info.css);
    for (const n of contentNodes || []) el.appendChild(n);
    if (!el.childNodes.length) el.appendChild(document.createElement('br'));
    return el;
  }

  function runToNodes(r, ctx) {
    const out = [];
    const rPr = kid(r, 'rPr');
    const rs = kid(rPr, 'rStyle');
    const p = readRunProps(rPr, ctx.styles, rs ? attr(rs, 'val') : '');
    const props = Object.assign({}, ctx.para && ctx.para.inherited || {}, p);
    let textBuffer = '';
    const flushText = () => { if (textBuffer) { out.push(wrapRun(textBuffer, props)); textBuffer = ''; } };
    for (const n of Array.from(r.childNodes)) {
      if (!isW(n)) continue;
      const t = local(n);
      if (t === 't' || t === 'delText') { textBuffer += n.textContent || ''; continue; }
      if (t === 'tab') { textBuffer += '\t'; continue; }
      if (t === 'br' || t === 'cr') {
        flushText();
        if (attr(n, 'type') === 'page') { const hr = document.createElement('hr'); hr.className = 'page-break'; out.push(hr); }
        else out.push(document.createElement('br'));
        continue;
      }
      if (t === 'noBreakHyphen') { textBuffer += '\u2011'; continue; }
      if (t === 'softHyphen') { textBuffer += '\u00AD'; continue; }
      if (t === 'sym') {
        const char = attr(n, 'char'); if (char) textBuffer += String.fromCodePoint(parseInt(char, 16));
        continue;
      }
      if (t === 'drawing' || t === 'pict' || t === 'object') {
        flushText();
        const img = imageFromRun(n, ctx);
        if (img) out.push(wrapRun(img, props));
        continue;
      }
      if (t === 'footnoteReference') {
        flushText();
        const id = attr(n, 'id');
        const note = ctx.footnotes[id];
        if (note != null) {
          const marker = document.createElement('sup');
          marker.className = 'ww-footnote-ref'; marker.contentEditable = 'false';
          marker.dataset.footnote = note; marker.textContent = String(Object.keys(ctx.footnoteOrder).length + 1);
          ctx.footnoteOrder[id] = marker.textContent;
          marker.title = 'Footnote: ' + note.replace(/<[^>]*>/g, ' ').slice(0, 160);
          out.push(marker);
        }
        continue;
      }
      if (t === 'commentReference') {
        flushText();
        const id = attr(n, 'id');
        const c = ctx.comments[id];
        if (c) {
          const marker = document.createElement('span');
          marker.className = 'ww-comment-anchor'; marker.dataset.commentId = id; marker.contentEditable = 'false';
          marker.textContent = '💬'; marker.title = (c.author || 'Comment') + ': ' + c.text;
          out.push(marker);
        }
        continue;
      }
      if (t === 'fldChar' || t === 'instrText') {
        const instr = (n.textContent || '').trim();
        if (/^PAGE\b/i.test(instr)) { flushText(); const s = document.createElement('span'); s.dataset.field = 'page'; s.textContent = '1'; out.push(s); }
        continue;
      }
    }
    flushText();
    return out;
  }

  function imageFromRun(node, ctx) {
    const blips = Array.from(node.getElementsByTagName('*')).filter(x => local(x) === 'blip');
    const imagedata = Array.from(node.getElementsByTagName('*')).filter(x => local(x) === 'imagedata');
    const rid = blips.length ? (rAttr(blips[0], 'embed') || rAttr(blips[0], 'link')) : imagedata.length ? rAttr(imagedata[0], 'id') : '';
    const rel = ctx.rels[rid];
    const src = rel && ctx.media[rel.path];
    if (!src) {
      if (rel && /\.(emf|wmf)$/i.test(rel.path)) { ctx.warnings.add('A Windows metafile image (EMF/WMF) is not supported by browser viewers and was omitted.'); }
      else if (rid) ctx.warnings.add('A picture relationship could not be resolved and was omitted.');
      return null;
    }
    const img = document.createElement('img'); img.src = src;
    const extents = Array.from(node.getElementsByTagName('*')).filter(x => local(x) === 'extent');
    if (extents.length) {
      const cx = parseFloat(extents[0].getAttribute('cx') || '0'), cy = parseFloat(extents[0].getAttribute('cy') || '0');
      if (cx && cy) { img.style.width = emuToPx(cx) + 'px'; img.style.height = emuToPx(cy) + 'px'; }
    }
    const docPr = Array.from(node.getElementsByTagName('*')).find(x => local(x) === 'docPr');
    if (docPr) img.alt = docPr.getAttribute('descr') || docPr.getAttribute('title') || 'Picture';
    img.style.maxWidth = '100%';
    return img;
  }

  function inlineToNodes(parent, ctx) {
    const out = [];
    const commentStarts = new Map();
    const hasComment = id => out.some(x => x.nodeType === 1 && x.dataset && x.dataset.commentId === id);
    for (const n of Array.from(parent.childNodes)) {
      if (!isW(n)) continue;
      const t = local(n);
      if (t === 'r') out.push(...runToNodes(n, ctx));
      else if (t === 'hyperlink') {
        const rid = rAttr(n, 'id');
        const anchor = attr(n, 'anchor');
        const rel = ctx.rels[rid];
        const a = document.createElement('a');
        const href = anchor ? '#' + safeId(anchor) : rel && rel.mode === 'External' ? safeUrl(rel.target) : '';
        if (href) a.href = href;
        for (const child of inlineToNodes(n, ctx)) a.appendChild(child);
        out.push(a);
      } else if (t === 'bookmarkStart') {
        const name = attr(n, 'name');
        if (name && name !== '_GoBack') { const s = document.createElement('span'); s.id = safeId(name); out.push(s); }
      } else if (t === 'ins' || t === 'smartTag' || t === 'sdt' || t === 'sdtContent' || t === 'fldSimple') {
        const content = t === 'sdt' ? kid(n, 'sdtContent') : n;
        out.push(...inlineToNodes(content || n, ctx));
      } else if (t === 'del') {
        ctx.warnings.add('Tracked deletions were omitted; tracked insertions were accepted. Review the original before replacing it.');
      } else if (t === 'commentRangeStart') {
        commentStarts.set(attr(n, 'id'), out.length);
      } else if (t === 'commentRangeEnd') {
        const id = attr(n, 'id');
        const start = commentStarts.get(id);
        if (start != null) {
          const nodes = out.splice(start);
          const span = document.createElement('span');
          span.className = 'ww-comment'; span.dataset.commentId = id;
          const c = ctx.comments[id];
          span.title = c ? (c.author || 'Reviewer') + ': ' + c.text : 'Comment';
          nodes.forEach(x => span.appendChild(x));
          out.push(span); commentStarts.delete(id);
        }
      } else if (t === 'commentReference') {
        const id = attr(n, 'id');
        if (!hasComment(id)) {
          const c = ctx.comments[id];
          const marker = document.createElement('span');
          marker.className = 'ww-comment-anchor'; marker.dataset.commentId = id; marker.contentEditable = 'false';
          marker.textContent = '💬'; marker.title = c ? (c.author || 'Reviewer') + ': ' + c.text : 'Comment';
          out.push(marker);
        }
      }
    }
    return out;
  }

  function htmlBlocks(parent, ctx, inCell) {
    const out = [];
    const listStack = [];
    const flushLists = () => { listStack.length = 0; };
    for (const n of kids(parent)) {
      const t = local(n);
      if (t === 'p') {
        const info = paragraphOptions(n, ctx.styles);
        const previous = ctx.para; ctx.para = info;
        let content = inlineToNodes(n, ctx);
        ctx.para = previous;
        if (info.pageBreak) { const hr = document.createElement('hr'); hr.className = 'page-break'; out.push(hr); }
        if (info.num) {
          const numbering = ctx.numbering[info.num.numId] || {};
          const levelDef = numbering[info.num.ilvl] || { fmt: 'decimal', start: 1 };
          const fmt = levelDef.fmt === 'bullet' ? 'bullet' : 'decimal';
          while (listStack.length && listStack[listStack.length - 1].level > info.num.ilvl) listStack.pop();
          let top = listStack[listStack.length - 1];
          if (!top || top.level < info.num.ilvl || top.numId !== info.num.numId) {
            const list = document.createElement(fmt === 'bullet' ? 'ul' : 'ol');
            if (levelDef.start && levelDef.start !== 1) list.setAttribute('start', levelDef.start);
            if (top && top.level < info.num.ilvl) {
              const lastLi = top.list.lastElementChild || top.list.appendChild(document.createElement('li'));
              lastLi.appendChild(list);
            } else out.push(list);
            listStack.push({ list, level: info.num.ilvl, numId: info.num.numId });
            top = listStack[listStack.length - 1];
          }
          const li = document.createElement('li');
          if (info.css) li.setAttribute('style', info.css);
          for (const c of content) li.appendChild(c);
          if (!li.childNodes.length) li.appendChild(document.createElement('br'));
          top.list.appendChild(li);
        } else {
          flushLists();
          out.push(makeParagraph(info, content));
        }
      } else if (t === 'tbl') { flushLists(); out.push(tableToHtml(n, ctx)); }
      else if (t === 'sdt') { flushLists(); const c = kid(n, 'sdtContent'); if (c) out.push(...htmlBlocks(c, ctx, inCell)); }
      else if (t === 'sectPr') { /* handled separately */ }
      else if (t === 'ins' || t === 'customXml') { flushLists(); out.push(...htmlBlocks(n, ctx, inCell)); }
    }
    return out;
  }

  function directRows(tbl) {
    const rows = [];
    for (const n of kids(tbl)) {
      if (local(n) === 'tr') rows.push(n);
      else if (['thead', 'tbody', 'tfoot'].includes(local(n))) rows.push(...kids(n, 'tr'));
    }
    return rows;
  }

  function tableToHtml(tbl, ctx) {
    const table = document.createElement('table'); table.className = 'ms-table'; table.style.width = '100%';
    const rows = directRows(tbl);
    const active = []; // ongoing vertical merges by grid column
    const htmlRows = [];
    rows.forEach((tr, ri) => {
      const htmlRow = document.createElement('tr'); htmlRows.push(htmlRow);
      const trPr = kid(tr, 'trPr');
      const header = trPr && kid(trPr, 'tblHeader');
      let col = 0;
      for (const tc of kids(tr, 'tc')) {
        const tcPr = kid(tc, 'tcPr');
        const gs = tcPr ? kid(tcPr, 'gridSpan') : null;
        const span = gs ? clamp(parseInt(attr(gs, 'val', '1'), 10) || 1, 1, 63) : 1;
        const vm = tcPr ? kid(tcPr, 'vMerge') : null;
        const isContinue = vm && attr(vm, 'val', 'continue') !== 'restart';
        if (isContinue) {
          const origin = active[col];
          if (origin) origin.cell.rowSpan = (origin.cell.rowSpan || 1) + 1;
          for (let k = 0; k < span; k++) active[col + k] = origin || null;
          col += span; continue;
        }
        const cell = document.createElement(header && ri === 0 ? 'th' : 'td');
        if (span > 1) cell.colSpan = span;
        let css = '';
        const shd = tcPr ? kid(tcPr, 'shd') : null;
        if (shd && attr(shd, 'fill') && attr(shd, 'fill') !== 'auto') css += 'background-color:#' + attr(shd, 'fill') + ';';
        const va = tcPr ? kid(tcPr, 'vAlign') : null;
        if (va) css += 'vertical-align:' + attr(va, 'val', 'top') + ';';
        if (css) cell.setAttribute('style', css);
        const blocks = htmlBlocks(tc, ctx, true);
        if (!blocks.length) cell.appendChild(makeParagraph({ tag: 'p' }, []));
        else for (const b of blocks) cell.appendChild(b);
        htmlRow.appendChild(cell);
        const record = { cell, row: ri };
        for (let k = 0; k < span; k++) active[col + k] = vm ? record : null;
        col += span;
      }
    });
    const tbody = document.createElement('tbody');
    for (const r of htmlRows) tbody.appendChild(r);
    table.appendChild(tbody);
    return table;
  }

  function readSection(body) {
    const meta = {};
    const sp = kids(body, 'sectPr')[0] || desc(body, 'sectPr').pop();
    if (!sp) return { meta, sect: null };
    const sz = kid(sp, 'pgSz');
    if (sz) {
      meta.pageWidthIn = parseFloat(attr(sz, 'w', '12240')) / 1440;
      meta.pageHeightIn = parseFloat(attr(sz, 'h', '15840')) / 1440;
    }
    const mar = kid(sp, 'pgMar');
    if (mar) {
      meta.marginL = parseFloat(attr(mar, 'left', '1440')) / 1440;
      meta.marginR = parseFloat(attr(mar, 'right', '1440')) / 1440;
      meta.marginT = parseFloat(attr(mar, 'top', '1440')) / 1440;
      meta.marginB = parseFloat(attr(mar, 'bottom', '1440')) / 1440;
    }
    return { meta, sect: sp };
  }

  function fieldTextFromPart(partDoc) {
    if (!partDoc) return '';
    const lines = [];
    for (const p of desc(partDoc.documentElement, 'p')) {
      let line = '';
      for (const n of Array.from(p.getElementsByTagName('*'))) {
        const t = local(n);
        if (t === 't') line += n.textContent || '';
        else if (t === 'instrText') {
          const ins = (n.textContent || '').trim();
          if (/^PAGE\b/i.test(ins)) line += '{page}';
          else if (/^NUMPAGES\b/i.test(ins)) line += '{pages}';
        } else if (t === 'tab') line += '\t';
        else if (t === 'br') line += '\n';
      }
      lines.push(line);
    }
    return lines.join('\n').trim();
  }

  async function docxToHtml(blob) {
    if (!global.JSZip) throw new Error('ZIP engine is not loaded.');
    if (blob.size > MAX_TOTAL) throw new Error('This file is too large to open safely in the browser.');
    const zip = await global.JSZip.loadAsync(blob, { checkCRC32: true });
    const entries = Object.values(zip.files);
    if (entries.length > 3000) throw new Error('This package has too many parts.');
    let total = 0;
    for (const e of entries) {
      const size = e._data && e._data.uncompressedSize || 0;
      total += size;
      if (size > MAX_TOTAL || total > MAX_TOTAL * 2) throw new Error('This document expands beyond the safe import limit.');
      if (e.name.includes('\\') || e.name.split('/').includes('..')) throw new Error('Unsafe package path.');
    }
    const rootRels = await readRels(zip, '');
    const mainRel = Object.values(rootRels).find(r => /\/officeDocument$/.test(r.type));
    const mainPath = mainRel ? mainRel.path : 'word/document.xml';
    const doc = await readXmlPart(zip, mainPath);
    if (!doc || !isW(doc.documentElement) || local(doc.documentElement) !== 'document') {
      const root = doc && doc.documentElement;
      throw new Error('Not a valid Word .docx document (main part missing: ' + mainPath + '; ns=' + (root && root.namespaceURI) + '; tag=' + (root && local(root)) + ').');
    }
    const body = kid(doc.documentElement, 'body');
    if (!body) throw new Error('The Word document has no body.');
    const warnings = new Set();
    const [stylesDoc, numberingDoc, rels, propsDoc] = await Promise.all([
      readXmlPart(zip, normalizePart(mainPath, 'styles.xml')),
      readXmlPart(zip, normalizePart(mainPath, 'numbering.xml')),
      readRels(zip, mainPath),
      readXmlPart(zip, 'docProps/core.xml')
    ]);
    const styles = parseStyles(stylesDoc);
    const numbering = parseNumbering(numberingDoc);
    const media = {};
    for (const rel of Object.values(rels)) {
      if (!/\/image$/.test(rel.type) || rel.mode === 'External') continue;
      const entry = zip.file(rel.path);
      if (!entry) { warnings.add('An embedded picture is missing from the package.'); continue; }
      const ext = (rel.path.split('.').pop() || '').toLowerCase();
      const mime = { png: 'image/png', jpg: 'image/jpeg', jpeg: 'image/jpeg', gif: 'image/gif', bmp: 'image/bmp', webp: 'image/webp', tif: 'image/tiff', tiff: 'image/tiff', svg: 'image/svg+xml' }[ext];
      if (!mime || ['tif', 'tiff', 'svg'].includes(ext)) { warnings.add('A ' + ext.toUpperCase() + ' picture was omitted; browsers cannot reliably display it. Use PNG or JPEG in the source.'); continue; }
      const bytes = await entry.async('uint8array');
      if (bytes.length > MAX_MEDIA) { warnings.add('A picture exceeded the import size limit.'); continue; }
      media[rel.path] = bytesToDataUrl(bytes, mime);
    }
    const footnotes = {}, footnoteOrder = {};
    const fnDoc = await readXmlPart(zip, normalizePart(mainPath, 'footnotes.xml'));
    if (fnDoc) {
      for (const fn of kids(fnDoc.documentElement, 'footnote')) {
        const id = attr(fn, 'id');
        if (['-1', '0'].includes(id)) continue;
        const holder = document.createElement('div');
        const noteCtx = { styles, numbering, rels, media, footnotes: {}, footnoteOrder: {}, comments: {}, warnings };
        for (const b of htmlBlocks(fn, noteCtx, false)) holder.appendChild(b);
        footnotes[id] = holder.innerHTML;
      }
    }
    const comments = {};
    const cmDoc = await readXmlPart(zip, normalizePart(mainPath, 'comments.xml'));
    if (cmDoc) {
      for (const c of kids(cmDoc.documentElement, 'comment')) {
        const id = attr(c, 'id');
        comments[id] = { author: attr(c, 'author', 'Reviewer'), date: attr(c, 'date', ''), text: desc(c, 't').map(t => t.textContent || '').join(' ') };
      }
    }
    const ctx = { styles, numbering, rels, media, footnotes, footnoteOrder, comments, warnings };
    const holder = document.createElement('div');
    for (const b of htmlBlocks(body, ctx, false)) holder.appendChild(b);
    if (!holder.childNodes.length) holder.appendChild(makeParagraph({ tag: 'p' }, []));
    const section = readSection(body);
    const meta = section.meta;
    const bg = kid(doc.documentElement, 'background');
    if (bg && attr(bg, 'color') && attr(bg, 'color') !== 'auto') meta.pageColor = '#' + attr(bg, 'color');
    if (section.sect) {
      for (const ref of kids(section.sect, 'headerReference').concat(kids(section.sect, 'footerReference'))) {
        const rel = rels[rAttr(ref, 'id')];
        if (!rel) continue;
        const part = await readXmlPart(zip, rel.path);
        const text = fieldTextFromPart(part);
        if (/\/header$/.test(rel.type) && text) meta.header = text;
        if (/\/footer$/.test(rel.type) && text) meta.footer = text;
      }
    }
    if (propsDoc) {
      const title = Array.from(propsDoc.documentElement.getElementsByTagName('*')).find(n => local(n) === 'title');
      const creator = Array.from(propsDoc.documentElement.getElementsByTagName('*')).find(n => local(n) === 'creator');
      if (title && title.textContent.trim()) meta.title = title.textContent.trim();
      if (creator) meta.author = creator.textContent || '';
    }
    if (Object.keys(comments).length) meta.comments = comments;
    if (desc(body, 'altChunk').length) warnings.add('Embedded altChunk content is not supported and was omitted.');
    if (desc(body, 'oMath').length || Array.from(body.getElementsByTagName('*')).some(n => local(n) === 'oMath')) warnings.add('Equations were converted to plain text where possible; complex math layout may change.');
    return { html: holder.innerHTML, meta, warnings: Array.from(warnings), stats: { pictures: Object.keys(media).length, footnotes: Object.keys(footnotes).length, comments: Object.keys(comments).length } };
  }

  global.WebWordDocx = { buildDocxBlob, docxToHtml, _internal: { colorHex, safeUrl, normalizePart, dataUrlBytes, readRels, readXmlPart } };
})(typeof window !== 'undefined' ? window : globalThis);

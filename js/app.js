/* WebWord 2 — application shell, document editor, local library and offline UI. */
(function () {
  'use strict';
  const $ = (s, r) => (r || document).querySelector(s);
  const $$ = (s, r) => Array.from((r || document).querySelectorAll(s));
  const clamp = (v, a, b) => Math.max(a, Math.min(b, v));
  const debounce = (fn, ms) => { let t; return (...a) => { clearTimeout(t); t = setTimeout(() => fn(...a), ms); }; };
  const escapeHtml = s => String(s ?? '').replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/"/g, '&quot;');
  const stripExt = n => String(n || '').replace(/\.[^.]+$/, '');
  const Store = window.WebWordStore;
  const Sanitize = window.WebWordSanitize;

  const FONT_LIST = ['Arial', 'Calibri', 'Cambria', 'Candara', 'Comic Sans MS', 'Consolas', 'Courier New', 'Garamond', 'Georgia', 'Helvetica', 'Impact', 'Lucida Console', 'Palatino Linotype', 'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'];
  const FONT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
  const STYLES = [{id: 'normal', name: 'Normal', tag: 'p'}, {id: 'title', name: 'Title', tag: 'h1', size: '26pt', align: 'center'}, {id: 'subtitle', name: 'Subtitle', tag: 'h2', size: '13pt', color: '#595959', align: 'center'}, {id: 'h1', name: 'Heading 1', tag: 'h1'}, {id: 'h2', name: 'Heading 2', tag: 'h2'}, {id: 'h3', name: 'Heading 3', tag: 'h3'}, {id: 'h4', name: 'Heading 4', tag: 'h4'}, {id: 'h5', name: 'Heading 5', tag: 'h5'}, {id: 'h6', name: 'Heading 6', tag: 'h6'}];
  const PALETTE = ['#000000', '#444444', '#7f7f7f', '#bfbfbf', '#d9d9d9', '#f2f2f2', '#ffffff', '#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0', '#e36c09', '#8b0000', '#a52a2a', '#ff8c00', '#9acd32', '#006400', '#008080', '#4682b4', '#00008b', '#4b0082', '#800080', '#ff00ff', '#d2691e', '#ffe4e1', '#fff5ee', '#fffacd', '#f0fff0', '#f0f8ff', '#f8f8ff', '#ffe4b5', '#f5f5dc', '#ffe4c4', '#ffdead'];
  const HL_COLORS = ['#ffff00', '#00ff00', '#00ffff', '#ff00ff', '#0000ff', '#ff0000', '#008000', '#008080', '#800080', '#800000', '#808000', '#808080', '#c0c0c0', '#000000'];
  const SYMBOLS = ['–', '—', '‘', '’', '“', '”', '•', '·', '…', '†', '‡', '‰', '€', '£', '¥', '¢', '§', '¶', '©', '®', '™', '°', '±', '×', '÷', '≈', '≠', '≤', '≥', '∞', '√', '∑', '∏', '∫', 'π', 'µ', 'Ω', 'α', 'β', 'γ', 'δ', 'λ', 'θ', 'Δ', 'Σ', 'Φ', '→', '←', '↑', '↓', '↔', '⇒', '⇐', '½', '¼', '¾', '¹', '²', '³', '★', '☆', '₦', '✓', '✗'];
  const MARGIN_PRESETS = [{id: 'normal', name: 'Normal', l: 1, r: 1, t: 1, b: 1}, {id: 'narrow', name: 'Narrow', l: .5, r: .5, t: .5, b: .5}, {id: 'moderate', name: 'Moderate', l: .75, r: .75, t: 1, b: 1}, {id: 'wide', name: 'Wide', l: 2, r: 2, t: 1, b: 1}];
  const PAGE_SIZES = [{id: 'letter', name: 'Letter (8.5 × 11 in)', w: 8.5, h: 11}, {id: 'legal', name: 'Legal (8.5 × 14 in)', w: 8.5, h: 14}, {id: 'a4', name: 'A4 (210 × 297 mm)', w: 8.27, h: 11.69}, {id: 'a5', name: 'A5 (148 × 210 mm)', w: 5.83, h: 8.27}, {id: 'a3', name: 'A3 (297 × 420 mm)', w: 11.69, h: 16.54}, {id: 'tabloid', name: 'Tabloid (11 × 17 in)', w: 11, h: 17}, {id: 'executive', name: 'Executive (7.25 × 10.5 in)', w: 7.25, h: 10.5}];
  const LANGUAGES = [['en-US', 'English (U.S.)'], ['en-GB', 'English (U.K.)'], ['fr', 'French'], ['es', 'Spanish'], ['de', 'German'], ['pt', 'Portuguese'], ['ar', 'Arabic'], ['hi', 'Hindi'], ['zh-CN', 'Chinese'], ['ja', 'Japanese'], ['sw', 'Swahili'], ['yo', 'Yoruba'], ['ig', 'Igbo'], ['ha', 'Hausa']];
  const DEFAULT_META = {pageWidthIn: 8.5, pageHeightIn: 11, marginL: 1, marginR: 1, marginT: 1, marginB: 1, pageColor: '#ffffff', header: '', footer: '', language: 'en-US', author: '', wordGoal: 0, comments: {}};
  const DOC_TEMPLATES = [
    {id: 'blank', icon: '📄', name: 'Blank document', desc: 'Start from scratch', html: '<p><br></p>'},
    {id: 'report', icon: '📊', name: 'Report', desc: 'Title, summary, sections', html: '<h1>Report title</h1><p><b>Author:</b> Your name · <b>Date:</b> ' + new Date().toLocaleDateString() + '</p><h2>Summary</h2><p>Write a short summary here.</p><h2>Findings</h2><ul><li>First finding</li><li>Second finding</li></ul><h2>Next steps</h2><p>What happens next?</p>'},
    {id: 'letter', icon: '✉️', name: 'Letter', desc: 'Formal letter layout', html: '<p>Your name<br>Your address</p><p>' + new Date().toLocaleDateString() + '</p><p>Recipient name<br>Recipient address</p><p>Dear [Name],</p><p>Write your letter here.</p><p>Sincerely,<br>Your name</p>'},
    {id: 'meeting', icon: '🗒️', name: 'Meeting notes', desc: 'Agenda, decisions, actions', html: '<h1>Meeting notes</h1><p><b>Date:</b> ' + new Date().toLocaleDateString() + ' · <b>Attendees:</b> </p><h2>Agenda</h2><ol><li>Topic one</li><li>Topic two</li></ol><h2>Decisions</h2><ul><li>Decision</li></ul><h2>Action items</h2><table class="ms-table"><tbody><tr><th>Action</th><th>Owner</th><th>Due</th></tr><tr><td><p><br></p></td><td><p><br></p></td><td><p><br></p></td></tr></tbody></table>'},
    {id: 'resume', icon: '🧑‍💼', name: 'Résumé', desc: 'Experience and skills', html: '<h1>Your Name</h1><p>Email · Phone · City · Portfolio</p><h2>Profile</h2><p>A concise professional summary.</p><h2>Experience</h2><h3>Role — Company</h3><p>Dates</p><ul><li>Achievement with impact</li><li>Another achievement</li></ul><h2>Skills</h2><p>Skill · Skill · Skill</p><h2>Education</h2><p>Qualification — Institution</p>'},
    {id: 'code', icon: '💻', name: 'Code project', desc: 'HTML / CSS / JS studio', code: true}
  ];

  const page = $('#page'), sheet = $('#sheet'), zoomWrap = $('#zoomWrap'), editorArea = $('#editorArea');
  const ruler = $('#ruler'), rulerTicks = $('#rulerTicks'), markLeft = $('#markLeft'), markRight = $('#markRight'), markFirst = $('#markFirst');
  const backstage = $('#backstage'), miniBar = $('#miniBar'), tableBar = $('#tableBar'), toastEl = $('#toast');
  const docTitleInput = $('#docTitleInput'), saveStatusDot = $('#saveStatusDot'), saveStatusText = $('#saveStatusText');
  const fontFamilySel = $('#fontFamilySel'), fontSizeSel = $('#fontSizeSel'), styleSel = $('#styleSel'), marginsSel = $('#marginsSel'), orientationSel = $('#orientationSel'), sizeSel = $('#sizeSel'), languageSel = $('#languageSel');
  const indentLeftInput = $('#indentLeftInput'), indentRightInput = $('#indentRightInput'), spaceBeforeInput = $('#spaceBeforeInput'), spaceAfterInput = $('#spaceAfterInput');
  const zoomPercentInput = $('#zoomPercentInput'), zoomSlider = $('#zoomSlider'), sbZoomLabel = $('#sbZoomLabel');

  const state = {
    mode: 'document', docId: null, title: 'Untitled Document', createdAt: null,
    doc: Object.assign({}, DEFAULT_META), ui: {zoom: 100, autosave: true, dark: false, mobileFlow: window.innerWidth < 760, ruler: true},
    readMode: false, focusMode: false, speaking: false, booting: true, dirty: false, saveError: false,
    swReady: false, swVersion: '', outlineTab: 'headings'
  };
  let undoStack = [], redoStack = [], lastHtml = '', lastSavedSig = '', pendingSel = null, lastRange = null;
  let suppressInput = false, loading = false, saveTimer = null, saveQueue = Promise.resolve(), lastSnapshot = 0, typingGroup = false, lastInputTime = 0;
  let search = {query: '', caseSens: false, ranges: [], index: -1, revision: -1};
  let editRevision = 0, deferredPrompt = null, swRegistration = null, confirmResolve = null;
  let editingFootnote = null, editingComment = null, commandIndex = 0;

  /* ---------------- selection & undo ---------------- */
  function selectionInPage() { const s = getSelection(); return s && s.rangeCount && page.contains(s.anchorNode); }
  function nodePath(node, root) { const path = []; let cur = node; while (cur && cur !== root) { const p = cur.parentNode; if (!p) break; path.unshift(Array.prototype.indexOf.call(p.childNodes, cur)); cur = p; } return path; }
  function nodeFromPath(path, root) { let cur = root; for (const i of path || []) { cur = cur.childNodes[i]; if (!cur) return null; } return cur; }
  function saveSelection() { const sel = getSelection(); if (!sel.rangeCount || !page.contains(sel.anchorNode)) return null; const r = sel.getRangeAt(0); return {sc: nodePath(r.startContainer, page), so: r.startOffset, ec: nodePath(r.endContainer, page), eo: r.endOffset}; }
  function restoreSelection(s) { if (!s) return false; try { const sc = nodeFromPath(s.sc, page), ec = nodeFromPath(s.ec, page); if (!sc || !ec) return false; const r = document.createRange(); r.setStart(sc, Math.min(s.so, sc.nodeType === 3 ? sc.length : sc.childNodes.length)); r.setEnd(ec, Math.min(s.eo, ec.nodeType === 3 ? ec.length : ec.childNodes.length)); const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r); return true; } catch (e) { return false; } }
  function focusEditor() { if (state.mode !== 'document') return; page.focus({preventScroll: true}); if (!selectionInPage() && lastRange) restoreSelection(lastRange); if (!selectionInPage()) setCaretEnd(page); }
  function setCaretStart(el) { const r = document.createRange(); r.selectNodeContents(el); r.collapse(true); const s = getSelection(); s.removeAllRanges(); s.addRange(r); lastRange = saveSelection(); }
  function setCaretEnd(el) { const r = document.createRange(); r.selectNodeContents(el); r.collapse(false); const s = getSelection(); s.removeAllRanges(); s.addRange(r); lastRange = saveSelection(); }
  function pushUndoSnapshot(sel) { undoStack.push({html: lastHtml, sel: sel || saveSelection()}); let bytes = undoStack.reduce((n, s) => n + s.html.length, 0); while (undoStack.length > 150 || bytes > 12e6) { const removed = undoStack.shift(); bytes -= removed.html.length; } redoStack.length = 0; }
  function applySnapshot(s) { suppressInput = true; page.innerHTML = s.html; suppressInput = false; lastHtml = s.html; restoreSelection(s.sel); afterEdit(); }
  function undo() { if (!undoStack.length) return; redoStack.push({html: page.innerHTML, sel: saveSelection()}); applySnapshot(undoStack.pop()); typingGroup = false; }
  function redo() { if (!redoStack.length) return; undoStack.push({html: page.innerHTML, sel: saveSelection()}); applySnapshot(redoStack.pop()); typingGroup = false; }
  function mutate(fn) { focusEditor(); const sel = saveSelection(); pushUndoSnapshot(sel); suppressInput = true; try { fn(); } finally { suppressInput = false; } lastHtml = page.innerHTML; typingGroup = false; afterEdit(); }
  function exec(cmd, val) { focusEditor(); mutate(() => { document.execCommand('styleWithCSS', false, true); document.execCommand(cmd, false, val); }); }
  function getBlockElement() { const sel = getSelection(); if (!sel.rangeCount) return page; let el = sel.anchorNode; el = el && (el.nodeType === 1 ? el : el.parentElement); while (el && el !== page) { if (/^(P|H1|H2|H3|H4|H5|H6|LI|TD|TH|BLOCKQUOTE|PRE|DIV)$/.test(el.tagName)) return el; el = el.parentElement; } return page; }
  function afterEdit() { editRevision++; updateAll(); markDirty(); renderOutlineSoon(); }

  /* ---------------- formatting ---------------- */
  function applyFontSize(pt) {
    if (!pt || pt < 1 || pt > 400) return;
    focusEditor();
    mutate(() => {
      document.execCommand('styleWithCSS', false, false);
      document.execCommand('fontSize', false, '7');
      $$('font[size="7"]', page).forEach(f => { const span = document.createElement('span'); span.style.fontSize = pt + 'pt'; while (f.firstChild) span.appendChild(f.firstChild); f.replaceWith(span); });
      const sel = getSelection();
      if (sel.isCollapsed && !page.querySelector('span[style*="' + pt + 'pt"]')) {
        const span = document.createElement('span'); span.style.fontSize = pt + 'pt'; span.textContent = '\u200B';
        const r = sel.getRangeAt(0); r.insertNode(span); r.setStart(span.firstChild, 1); r.collapse(true); sel.removeAllRanges(); sel.addRange(r);
      }
      document.execCommand('styleWithCSS', false, true);
    });
  }
  function currentFontSizePt() { const sel = getSelection(); const el = sel && sel.anchorNode ? (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement) : page; if (!el || !el.closest) return 11; return (parseFloat(getComputedStyle(el).fontSize) || 14.667) * .75; }
  function growShrinkFont(dir) { const cur = currentFontSizePt(); let target = dir > 0 ? FONT_SIZES.find(s => s > cur + .01) : [...FONT_SIZES].reverse().find(s => s < cur - .01); applyFontSize(target || (dir > 0 ? 72 : 8)); }
  function applyStyle(id) { const st = STYLES.find(s => s.id === id); if (!st) return; mutate(() => { document.execCommand('formatBlock', false, st.tag); const b = getBlockElement(); if (b && b !== page) { b.style.fontSize = st.size || ''; b.style.textAlign = st.align || ''; b.style.color = st.color || ''; } }); }
  function alignBlock(v) { exec('justify' + ({left: 'Left', center: 'Center', right: 'Right', justify: 'Full'}[v])); }
  function changeCase(mode) { const sel = getSelection(); if (!sel.rangeCount || sel.isCollapsed) return; const text = sel.toString(); let out = text; if (mode === 'sentence') out = text.toLowerCase().replace(/(^\s*[a-z]|(?:[.!?]\s+)[a-z])/g, m => m.toUpperCase()); else if (mode === 'lower') out = text.toLowerCase(); else if (mode === 'upper') out = text.toUpperCase(); else if (mode === 'capitalize') out = text.toLowerCase().replace(/(^|[\s(-])([a-z])/g, (m, p, c) => p + c.toUpperCase()); else if (mode === 'toggle') out = [...text].map(c => c === c.toUpperCase() ? c.toLowerCase() : c.toUpperCase()).join(''); if (out !== text) exec('insertText', out); }
  function closestLi(node) { let el = node && (node.nodeType === 1 ? node : node.parentElement); while (el && el !== page) { if (el.tagName === 'LI') return el; el = el.parentElement; } return null; }
  function indentValue(el) { return parseFloat(getComputedStyle(el).marginLeft) / 96 || 0; }
  function indent() { const li = closestLi(getSelection().anchorNode); if (li) { mutate(() => { const prev = li.previousElementSibling; if (!prev || prev.tagName !== 'LI') return; let list = prev.querySelector(':scope > ul, :scope > ol'); if (!list) { list = document.createElement(prev.parentNode.tagName === 'OL' ? 'ol' : 'ul'); prev.appendChild(list); } list.appendChild(li); }); return; } mutate(() => { const b = getBlockElement(); if (b !== page) b.style.marginLeft = (indentValue(b) + .5) + 'in'; }); }
  function outdent() { const li = closestLi(getSelection().anchorNode); if (li) { mutate(() => { const parentList = li.parentNode, gp = parentList.parentNode; if (gp && gp.tagName === 'LI') { gp.parentNode.insertBefore(li, gp.nextSibling); if (!parentList.children.length) parentList.remove(); } else { const b = getBlockElement(); if (b !== page) b.style.marginLeft = Math.max(0, indentValue(b) - .5) + 'in'; } }); return; } mutate(() => { const b = getBlockElement(); if (b !== page) { const v = Math.max(0, indentValue(b) - .5); b.style.marginLeft = v ? v + 'in' : ''; } }); }
  function handleEnterInList() { const sel = getSelection(); const li = closestLi(sel.anchorNode); if (!li) return false; mutate(() => { if (!li.textContent.replace(/\u200B/g, '').trim()) { const parentList = li.parentNode, gp = parentList.parentNode; if (gp && gp.tagName === 'LI') { gp.parentNode.insertBefore(li, gp.nextSibling); if (!parentList.children.length) parentList.remove(); setCaretStart(li); } else { const p = document.createElement('p'); p.innerHTML = '<br>'; parentList.parentNode.insertBefore(p, li.nextSibling); li.remove(); if (!parentList.children.length) parentList.remove(); setCaretStart(p); } return; } const range = sel.getRangeAt(0); const after = range.cloneRange(); after.selectNodeContents(li); after.setStart(range.endContainer, range.endOffset); const frag = after.extractContents(); const newLi = document.createElement('li'); newLi.appendChild(frag.childNodes.length ? frag : document.createElement('br')); li.parentNode.insertBefore(newLi, li.nextSibling); setCaretStart(newLi); }); return true; }
  function toggleRtl() { mutate(() => { const b = getBlockElement(); if (b !== page) b.dir = b.dir === 'rtl' ? 'ltr' : 'rtl'; }); }

  /* ---------------- tables ---------------- */
  function activeCell() { const sel = getSelection(); let el = sel.anchorNode; el = el && (el.nodeType === 1 ? el : el.parentElement); while (el && el !== page) { if (el.tagName === 'TD' || el.tagName === 'TH') return el; el = el.parentElement; } return null; }
  function tableRows(table) { const rows = []; for (const n of table.children) { if (n.tagName === 'TR') rows.push(n); else if (['THEAD', 'TBODY', 'TFOOT'].includes(n.tagName)) rows.push(...Array.from(n.children).filter(x => x.tagName === 'TR')); } return rows; }
  function cellGrid(table) { const rows = tableRows(table); const grid = []; const cells = []; rows.forEach((tr, ri) => { grid[ri] = grid[ri] || []; let ci = 0; Array.from(tr.children).filter(c => c.tagName === 'TD' || c.tagName === 'TH').forEach(cell => { while (grid[ri][ci]) ci++; const cs = parseInt(cell.getAttribute('colspan') || '1', 10) || 1, rs = parseInt(cell.getAttribute('rowspan') || '1', 10) || 1; const rec = {cell, row: ri, col: ci, cs, rs}; cells.push(rec); for (let r = 0; r < rs; r++) { grid[ri + r] = grid[ri + r] || []; for (let c = 0; c < cs; c++) grid[ri + r][ci + c] = rec; } ci += cs; }); }); return {rows, grid, cells, cols: Math.max(1, ...grid.map(r => r.length))}; }
  function newCell(tag) { const td = document.createElement(tag || 'td'); td.innerHTML = '<p><br></p>'; return td; }
  function insertTable(rows, cols) { const t = document.createElement('table'); t.className = 'ms-table'; t.style.width = '100%'; const tbody = document.createElement('tbody'); for (let r = 0; r < rows; r++) { const tr = document.createElement('tr'); for (let c = 0; c < cols; c++) tr.appendChild(newCell()); tbody.appendChild(tr); } t.appendChild(tbody); mutate(() => { const b = getBlockElement(); if (b !== page && b.parentNode) b.parentNode.insertBefore(t, b.nextSibling); else page.appendChild(t); const p = document.createElement('p'); p.innerHTML = '<br>'; t.parentNode.insertBefore(p, t.nextSibling); setCaretStart(t.querySelector('td')); }); }
  function tableOp(op) {
    const cell = activeCell(); if (!cell) return; const table = cell.closest('table'); const tr = cell.closest('tr');
    mutate(() => {
      const g = cellGrid(table); const rec = g.cells.find(x => x.cell === cell); if (!rec && op !== 'delTable') return;
      if (op === 'rowAbove' || op === 'rowBelow') {
        const at = rec.row + (op === 'rowBelow' ? 1 : 0); const newTr = document.createElement('tr');
        for (let c = 0; c < g.cols; c++) { const occupant = g.grid[at] && g.grid[at][c]; if (occupant && occupant.row < at && occupant.row + occupant.rs > at) continue; newTr.appendChild(newCell()); }
        const parent = tr.parentNode; const ref = op === 'rowAbove' ? tr : tr.nextSibling; parent.insertBefore(newTr, ref); setCaretStart(newTr.querySelector('td') || newTr);
      } else if (op === 'colLeft' || op === 'colRight') {
        const at = rec.col + (op === 'colRight' ? rec.cs : 0);
        g.rows.forEach((row, ri) => { const occupant = g.grid[ri] && g.grid[ri][at]; if (occupant && occupant.col < at && occupant.col + occupant.cs > at) { occupant.cell.colSpan = occupant.cs + 1; return; } const td = newCell(); const cells = Array.from(row.children).filter(c => c.tagName === 'TD' || c.tagName === 'TH'); const before = cells.find(c => { const r2 = g.cells.find(x => x.cell === c); return r2 && r2.row === ri && r2.col >= at; }); row.insertBefore(td, before || null); });
      } else if (op === 'delRow') {
        if (g.rows.length <= 1) { table.remove(); return; }
        g.cells.forEach(r2 => { if (r2.row === rec.row && r2.rs > 1) { r2.cell.rowSpan = r2.rs - 1; const nextRow = g.rows[rec.row + 1]; if (nextRow) nextRow.insertBefore(r2.cell, nextRow.children[r2.col] || null); } else if (r2.row < rec.row && r2.row + r2.rs > rec.row) r2.cell.rowSpan = r2.rs - 1; });
        tr.remove();
      } else if (op === 'delCol') {
        const at = rec.col; const removed = new Set();
        g.rows.forEach((row, ri) => { const occupant = g.grid[ri] && g.grid[ri][at]; if (!occupant || removed.has(occupant.cell)) return; removed.add(occupant.cell); if (occupant.cs > 1) occupant.cell.colSpan = occupant.cs - 1; else occupant.cell.remove(); });
        if (!table.querySelector('td,th')) table.remove();
      } else if (op === 'merge') {
        const right = g.grid[rec.row] && g.grid[rec.row][rec.col + rec.cs];
        const below = g.grid[rec.row + rec.rs] && g.grid[rec.row + rec.rs][rec.col];
        if (right && right.cell !== cell && right.row === rec.row && right.rs === rec.rs) { cell.colSpan = rec.cs + right.cs; if (right.cell.textContent.trim()) cell.innerHTML += right.cell.innerHTML; right.cell.remove(); }
        else if (below && below.cell !== cell && below.col === rec.col && below.cs === rec.cs) { cell.rowSpan = rec.rs + below.rs; if (below.cell.textContent.trim()) cell.innerHTML += below.cell.innerHTML; below.cell.remove(); }
        else toast('Select a simple adjacent cell to merge.');
      } else if (op === 'split') {
        if (rec.cs > 1) { cell.colSpan = rec.cs - 1; cell.parentNode.insertBefore(newCell(), cell.nextSibling); }
        else if (rec.rs > 1) { cell.rowSpan = rec.rs - 1; const nextRow = g.rows[rec.row + 1]; if (nextRow) nextRow.insertBefore(newCell(), nextRow.children[rec.col] || null); }
      } else if (op === 'header') {
        const first = g.rows[0]; Array.from(first.children).forEach(c => { if (c.tagName !== 'TD' && c.tagName !== 'TH') return; const repl = document.createElement(c.tagName === 'TH' ? 'td' : 'th'); repl.innerHTML = c.innerHTML; Array.from(c.attributes).forEach(a => repl.setAttribute(a.name, a.value)); c.replaceWith(repl); });
      } else if (op === 'delTable') table.remove();
    });
    updateTableBar();
  }
  function moveCell(dir) { const cell = activeCell(); if (!cell) return; const table = cell.closest('table'); const g = cellGrid(table); const idx = g.cells.findIndex(x => x.cell === cell); const target = g.cells[idx + dir]; if (target) setCaretStart(target.cell); else if (dir > 0) { mutate(() => { const tr = document.createElement('tr'); for (let i = 0; i < g.cols; i++) tr.appendChild(newCell()); tableRows(table)[0].parentNode.appendChild(tr); setCaretStart(tr.firstChild); }); } }
  function updateTableBar() { const cell = activeCell(); if (cell && state.mode === 'document') { const r = cell.closest('table').getBoundingClientRect(); tableBar.hidden = false; tableBar.style.left = clamp(r.left, 4, window.innerWidth - tableBar.offsetWidth - 4) + 'px'; tableBar.style.top = clamp(r.top - 44, 4, window.innerHeight - 48) + 'px'; } else tableBar.hidden = true; }

  /* ---------------- find & replace (non-destructive highlights) ---------------- */
  function textSegments() { const walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT); const segs = []; let n, pos = 0; while ((n = walker.nextNode())) { if (!n.nodeValue) continue; segs.push({node: n, start: pos, end: pos + n.nodeValue.length}); pos += n.nodeValue.length; } return {segs, text: segs.map(s => s.node.nodeValue).join('')}; }
  function locate(segs, pos) { for (const s of segs) if (pos >= s.start && pos <= s.end) return {node: s.node, offset: pos - s.start}; return null; }
  function clearHighlights() { if (window.CSS && CSS.highlights) { CSS.highlights.delete('ww-find'); CSS.highlights.delete('ww-find-current'); } search.ranges = []; search.index = -1; }
  function rebuildSearch() { clearHighlights(); const q = $('#findInput').value; search.query = q; search.caseSens = $('#findCaseChk').checked; if (!q) return 0; const {segs, text} = textSegments(); const hay = search.caseSens ? text : text.toLowerCase(), needle = search.caseSens ? q : q.toLowerCase(); let i = hay.indexOf(needle); while (i !== -1 && search.ranges.length < 10000) { const a = locate(segs, i), b = locate(segs, i + q.length); if (a && b) { const r = document.createRange(); r.setStart(a.node, a.offset); r.setEnd(b.node, b.offset); search.ranges.push(r); } i = hay.indexOf(needle, i + Math.max(1, q.length)); } search.revision = editRevision; paintSearch(); return search.ranges.length; }
  function paintSearch() { if (!window.CSS || !CSS.highlights || !window.Highlight) return; CSS.highlights.set('ww-find', new Highlight(...search.ranges)); if (search.index >= 0 && search.ranges[search.index]) CSS.highlights.set('ww-find-current', new Highlight(search.ranges[search.index])); }
  function navigateHit(index) { if (!search.ranges.length) return; search.index = (index + search.ranges.length) % search.ranges.length; paintSearch(); const r = search.ranges[search.index]; const sel = getSelection(); sel.removeAllRanges(); sel.addRange(r); lastRange = saveSelection(); const el = r.startContainer.nodeType === 1 ? r.startContainer : r.startContainer.parentElement; if (el) el.scrollIntoView({block: 'center', behavior: 'smooth'}); $('#findStatus').textContent = (search.index + 1) + ' of ' + search.ranges.length; }
  function openFindReplace(showReplace) { $('#modalFind').hidden = false; $('#replaceRow').style.display = showReplace ? '' : 'none'; setTimeout(() => { $('#findInput').focus(); $('#findInput').select(); }, 30); }
  function doFindNext() { if (search.revision !== editRevision || search.query !== $('#findInput').value || search.caseSens !== $('#findCaseChk').checked) { const n = rebuildSearch(); $('#findStatus').textContent = n ? n + ' results' : 'No results found'; if (!n) return; } navigateHit(search.index + 1); }
  function doReplaceOne() { if (search.revision !== editRevision || !search.ranges.length) doFindNext(); if (search.index < 0 || !search.ranges[search.index]) return; const rep = $('#replaceInput').value; const r = search.ranges[search.index]; mutate(() => { r.deleteContents(); r.insertNode(document.createTextNode(rep)); }); const n = rebuildSearch(); $('#findStatus').textContent = 'Replaced. ' + n + ' remaining.'; if (n) navigateHit(Math.min(search.index, n - 1)); }
  function doReplaceAll() { if (search.revision !== editRevision || search.query !== $('#findInput').value) rebuildSearch(); const count = search.ranges.length; if (!count) { $('#findStatus').textContent = 'No results found'; return; } const rep = $('#replaceInput').value; mutate(() => { for (let i = search.ranges.length - 1; i >= 0; i--) { const r = search.ranges[i]; r.deleteContents(); r.insertNode(document.createTextNode(rep)); } }); clearHighlights(); search.revision = editRevision; $('#findStatus').textContent = 'Replaced ' + count + ' occurrence(s)'; }

  /* ---------------- insert helpers ---------------- */
  function hr(cls) { const h = document.createElement('hr'); if (cls) h.className = cls; return h; }
  function insertBlockNode(el) { mutate(() => { const b = getBlockElement(); const parent = b !== page && b.parentNode ? b.parentNode : page; parent.insertBefore(el, b !== page ? b.nextSibling : null); const p = document.createElement('p'); p.innerHTML = '<br>'; el.parentNode.insertBefore(p, el.nextSibling); setCaretStart(p); }); }
  function insertInlineNode(el) { mutate(() => { const sel = getSelection(); if (!sel.rangeCount) { page.appendChild(el); return; } const r = sel.getRangeAt(0); r.deleteContents(); r.insertNode(el); r.setStartAfter(el); r.collapse(true); sel.removeAllRanges(); sel.addRange(r); lastRange = saveSelection(); }); }
  function openLinkModal() { const sel = getSelection(); const text = sel && !sel.isCollapsed ? sel.toString() : ''; $('#linkTextInput').value = text; $('#linkUrlInput').value = /^https?:\/\//.test(text) ? text : ''; $('#modalLink').hidden = false; setTimeout(() => $('#linkUrlInput').focus(), 30); }
  function insertLink() { let url = $('#linkUrlInput').value.trim(); if (!url) { $('#modalLink').hidden = true; return; } if (!/^[a-z][a-z0-9+.-]*:/i.test(url) && !url.startsWith('#')) url = 'https://' + url; url = Sanitize.safeUrl(url, false); if (!url) { toast('Only http, https, mailto, tel or internal # links are allowed.'); return; } const label = $('#linkTextInput').value.trim() || url; $('#modalLink').hidden = true; focusEditor(); mutate(() => { const sel = getSelection(); const a = document.createElement('a'); a.href = url; a.textContent = label; if (sel.rangeCount) { const r = sel.getRangeAt(0); r.deleteContents(); r.insertNode(a); r.setStartAfter(a); r.collapse(true); sel.removeAllRanges(); sel.addRange(r); } else page.appendChild(a); }); }
  async function handleImageFile(file) {
    if (!file || !/^image\//.test(file.type)) { toast('That file is not an image.'); return; }
    if (file.size > 25 * 1024 * 1024) { toast('Image is larger than 25 MB.'); return; }
    try {
      const url = URL.createObjectURL(file);
      const img = await new Promise((res, rej) => { const im = new Image(); im.onload = () => res(im); im.onerror = () => rej(new Error('Could not decode image')); im.src = url; });
      const scale = Math.min(1, 1800 / Math.max(img.naturalWidth, img.naturalHeight));
      const c = document.createElement('canvas'); c.width = Math.max(1, Math.round(img.naturalWidth * scale)); c.height = Math.max(1, Math.round(img.naturalHeight * scale)); c.getContext('2d').drawImage(img, 0, 0, c.width, c.height);
      const keepPng = /png|webp|gif|svg/.test(file.type); const dataUrl = c.toDataURL(keepPng ? 'image/png' : 'image/jpeg', .9);
      URL.revokeObjectURL(url);
      const el = document.createElement('img'); el.src = dataUrl; el.alt = file.name || 'Picture'; el.style.maxWidth = '100%';
      const contentPx = (state.doc.pageWidthIn - state.doc.marginL - state.doc.marginR) * 96;
      el.style.width = Math.min(img.naturalWidth, contentPx) + 'px';
      el.dataset.wwNaturalWidth = img.naturalWidth; el.dataset.wwNaturalHeight = img.naturalHeight;
      insertInlineNode(el); toast('Picture inserted and embedded for offline use.');
    } catch (e) { toast('Image failed: ' + e.message); }
  }
  function insertToc() { const headings = $$('h1,h2,h3,h4,h5,h6', page); if (!headings.length) { toast('Add headings first, then insert contents.'); return; } const nav = document.createElement('nav'); nav.className = 'ww-toc'; nav.innerHTML = '<p><b>Contents</b></p>'; headings.forEach((h, i) => { if (!h.id) h.id = 'ww-heading-' + (i + 1); const p = document.createElement('p'); p.style.marginLeft = ((parseInt(h.tagName.slice(1), 10) - 1) * 12) + 'pt'; const a = document.createElement('a'); a.href = '#' + h.id; a.textContent = h.textContent || 'Heading'; p.appendChild(a); nav.appendChild(p); }); const old = $('.ww-toc', page); if (old) mutate(() => old.replaceWith(nav)); else insertBlockNode(nav); toast('Contents inserted. Re-run to refresh.'); }
  function openFootnote(marker) { editingFootnote = marker || null; $('#footnoteInput').value = marker ? (marker.dataset.footnote || '').replace(/<br\s*\/?>/gi, '\n').replace(/<[^>]*>/g, '') : ''; $('#btnFootnoteDelete').hidden = !marker; $('#btnFootnoteOk').textContent = marker ? 'Update' : 'Insert'; $('#modalFootnote').hidden = false; setTimeout(() => $('#footnoteInput').focus(), 30); }
  function saveFootnote() { const text = $('#footnoteInput').value.trim(); if (!text) { $('#modalFootnote').hidden = true; return; } const html = Sanitize.textToHtml(text); $('#modalFootnote').hidden = true; if (editingFootnote) mutate(() => { editingFootnote.dataset.footnote = html; editingFootnote.title = 'Footnote: ' + text.slice(0, 160); }); else { const marker = document.createElement('sup'); marker.className = 'ww-footnote-ref'; marker.contentEditable = 'false'; marker.dataset.footnote = html; marker.title = 'Footnote: ' + text.slice(0, 160); marker.textContent = String($$('.ww-footnote-ref', page).length + 1); insertInlineNode(marker); } renumberFootnotes(); }
  function deleteFootnote() { if (editingFootnote) mutate(() => editingFootnote.remove()); editingFootnote = null; $('#modalFootnote').hidden = true; renumberFootnotes(); }
  function renumberFootnotes() { $$('.ww-footnote-ref', page).forEach((m, i) => m.textContent = String(i + 1)); }
  function openComment(existing) { editingComment = existing || null; const id = existing && existing.dataset.commentId; const c = id && state.doc.comments && state.doc.comments[id]; $('#commentAuthor').value = c ? c.author || '' : (state.doc.author || ''); $('#commentInput').value = c ? c.text || '' : ''; $('#btnCommentDelete').hidden = !existing; $('#modalComment').hidden = false; setTimeout(() => $('#commentInput').focus(), 30); }
  function saveComment() { const text = $('#commentInput').value.trim(); if (!text) { $('#modalComment').hidden = true; return; } const author = $('#commentAuthor').value.trim() || 'You'; $('#modalComment').hidden = true; state.doc.comments = state.doc.comments || {}; if (editingComment) { const id = editingComment.dataset.commentId; state.doc.comments[id] = {author, text, date: new Date().toISOString()}; mutate(() => { editingComment.title = author + ': ' + text; }); return; } const id = 'c' + Date.now().toString(36); state.doc.comments[id] = {author, text, date: new Date().toISOString()}; focusEditor(); mutate(() => { const sel = getSelection(); const span = document.createElement('span'); span.dataset.commentId = id; span.title = author + ': ' + text; if (sel.rangeCount && !sel.isCollapsed) { span.className = 'ww-comment'; const r = sel.getRangeAt(0); span.appendChild(r.extractContents()); r.insertNode(span); } else { span.className = 'ww-comment-anchor'; span.contentEditable = 'false'; span.textContent = '💬'; if (sel.rangeCount) sel.getRangeAt(0).insertNode(span); else page.appendChild(span); } }); }
  function deleteComment() { if (!editingComment) return; const id = editingComment.dataset.commentId; mutate(() => { if (editingComment.classList.contains('ww-comment-anchor')) editingComment.remove(); else { const parent = editingComment.parentNode; while (editingComment.firstChild) parent.insertBefore(editingComment.firstChild, editingComment); editingComment.remove(); } }); if (state.doc.comments) delete state.doc.comments[id]; editingComment = null; $('#modalComment').hidden = true; }
  function openHeaderFooter() { $('#headerInput').value = state.doc.header || ''; $('#footerInput').value = state.doc.footer || ''; $('#modalHeaderFooter').hidden = false; }
  function applyHeaderFooter() { state.doc.header = $('#headerInput').value; state.doc.footer = $('#footerInput').value; $('#modalHeaderFooter').hidden = true; applyLayout(); metaChanged(); }
  function insertCodeBlock() { const pre = document.createElement('pre'); pre.className = 'ww-code-block'; pre.textContent = '// Your code here\n'; insertBlockNode(pre); }
  function insertCallout() { const div = document.createElement('div'); div.className = 'ww-callout'; div.innerHTML = '<p><b>Note:</b> Write a callout here.</p>'; insertBlockNode(div); }

  /* ---------------- layout / view ---------------- */
  function applyLayout() {
    const m = state.doc; sheet.style.width = (m.pageWidthIn * 96) + 'px'; page.style.minHeight = (m.pageHeightIn * 96) + 'px';
    page.style.padding = (m.marginT * 96) + 'px ' + (m.marginR * 96) + 'px ' + (m.marginB * 96) + 'px ' + (m.marginL * 96) + 'px'; page.style.background = m.pageColor || '#ffffff'; page.lang = m.language || 'en-US';
    const preview = t => String(t || '').replace(/\{page\}/gi, '1').replace(/\{pages\}/gi, String(pageCount())).replace(/\{title\}/gi, state.title).replace(/\{date\}/gi, new Date().toLocaleDateString());
    const h = $('#sheetHeader'), f = $('#sheetFooter'); h.hidden = !m.header; f.hidden = !m.footer; h.textContent = preview(m.header); f.textContent = preview(m.footer);
    buildRuler(); syncMarginsSelects(); updatePageInfo();
  }
  function metaChanged() { editRevision++; markDirty(); updatePageInfo(); }
  function applyMarginPreset(id) { const p = MARGIN_PRESETS.find(x => x.id === id); if (!p) return; Object.assign(state.doc, {marginL: p.l, marginR: p.r, marginT: p.t, marginB: p.b}); applyLayout(); metaChanged(); }
  function setOrientation(v) { const land = v === 'landscape', isLand = state.doc.pageWidthIn > state.doc.pageHeightIn; if (land !== isLand) { const t = state.doc.pageWidthIn; state.doc.pageWidthIn = state.doc.pageHeightIn; state.doc.pageHeightIn = t; } applyLayout(); metaChanged(); }
  function setPageSize(id) { const s = PAGE_SIZES.find(x => x.id === id); if (!s) return; const land = state.doc.pageWidthIn > state.doc.pageHeightIn; state.doc.pageWidthIn = land ? s.h : s.w; state.doc.pageHeightIn = land ? s.w : s.h; applyLayout(); metaChanged(); }
  function syncMarginsSelects() { const m = state.doc; let preset = 'custom'; MARGIN_PRESETS.forEach(p => { if (Math.abs(p.l - m.marginL) < .01 && Math.abs(p.r - m.marginR) < .01 && Math.abs(p.t - m.marginT) < .01 && Math.abs(p.b - m.marginB) < .01) preset = p.id; }); marginsSel.value = preset; orientationSel.value = m.pageWidthIn > m.pageHeightIn ? 'landscape' : 'portrait'; let sz = 'custom'; PAGE_SIZES.forEach(s => { if (Math.abs(s.w - Math.min(m.pageWidthIn, m.pageHeightIn)) < .02 && Math.abs(s.h - Math.max(m.pageWidthIn, m.pageHeightIn)) < .02) sz = s.id; }); sizeSel.value = sz; }
  function setLineSpacing(v) { mutate(() => { const b = getBlockElement(); if (b !== page) b.style.lineHeight = v; }); }
  function buildRuler() { const z = state.ui.zoom / 100, pw = state.doc.pageWidthIn * 96; ruler.style.width = (pw * z) + 'px'; rulerTicks.innerHTML = ''; const minor = 96 * z / 8; for (let i = 0; i <= Math.ceil(state.doc.pageWidthIn) * 8; i++) { const x = i * minor; if (x > pw * z + 1) break; const t = document.createElement('div'); t.className = 'tick ' + (i % 8 === 0 ? 'major' : 'minor'); t.style.left = x + 'px'; rulerTicks.appendChild(t); if (i % 8 === 0 && i > 0) { const l = document.createElement('div'); l.className = 'tick-label'; l.style.left = x + 'px'; l.textContent = i / 8; rulerTicks.appendChild(l); } } positionMarkers(); }
  function positionMarkers() { const z = state.ui.zoom / 100, m = state.doc; markLeft.style.left = (m.marginL * 96 * z) + 'px'; markRight.style.left = ((m.pageWidthIn - m.marginR) * 96 * z) + 'px'; const b = getBlockElement(); const first = b !== page ? parseFloat(getComputedStyle(b).textIndent) || 0 : 0; markFirst.style.left = (m.marginL * 96 * z + first * z) + 'px'; }
  function setupMarker(marker, type) { marker.addEventListener('pointerdown', e => { e.preventDefault(); try { marker.setPointerCapture(e.pointerId); } catch (err) {} const startX = e.clientX, z = state.ui.zoom / 100; const startL = state.doc.marginL, startR = state.doc.marginR; const b = getBlockElement(); const startFirst = b !== page ? (parseFloat(getComputedStyle(b).textIndent) || 0) / 96 : 0; if (type === 'first') pushUndoSnapshot(saveSelection()); function move(ev) { const dx = (ev.clientX - startX) / (96 * z); if (type === 'left') { state.doc.marginL = clamp(startL + dx, 0, state.doc.pageWidthIn - state.doc.marginR - .5); applyLayout(); } else if (type === 'right') { state.doc.marginR = clamp(startR - dx, 0, state.doc.pageWidthIn - state.doc.marginL - .5); applyLayout(); } else if (type === 'first' && b !== page) { b.style.textIndent = (startFirst + dx) + 'in'; positionMarkers(); } } function up() { marker.removeEventListener('pointermove', move); if (type === 'first') { lastHtml = page.innerHTML; afterEdit(); } else metaChanged(); } marker.addEventListener('pointermove', move); marker.addEventListener('pointerup', up, {once: true}); marker.addEventListener('pointercancel', up, {once: true}); }); }
  function setZoom(z) { state.ui.zoom = clamp(Math.round(z), 30, 400); zoomWrap.style.zoom = state.ui.zoom / 100; zoomPercentInput.value = state.ui.zoom + '%'; sbZoomLabel.textContent = state.ui.zoom + '%'; zoomSlider.value = clamp(state.ui.zoom, 30, 200); buildRuler(); }
  function applyZoomPercent(v) { const n = parseFloat(String(v).replace('%', '')); if (isNaN(n)) zoomPercentInput.value = state.ui.zoom + '%'; else setZoom(n); }
  function fitPageWidth() { setZoom(clamp((editorArea.clientWidth - 32) / (state.doc.pageWidthIn * 96) * 100, 30, 200)); }
  function setView(v) { state.readMode = v === 'read'; document.body.classList.toggle('read-mode', state.readMode); page.contentEditable = state.readMode ? 'false' : 'true'; $('#btnReadMode').classList.toggle('active-view', state.readMode); $('#btnPrintLayout').classList.toggle('active-view', !state.readMode); $('#sbReadMode').classList.toggle('active', state.readMode); $('#sbPrintLayout').classList.toggle('active', !state.readMode); if (state.readMode) setZoom(100); }
  function toggleRuler() { state.ui.ruler = !document.body.classList.toggle('no-ruler'); $('#btnToggleRuler').classList.toggle('active-view', state.ui.ruler); Store.setSetting('ruler', state.ui.ruler); }
  function toggleFocus() { state.focusMode = !state.focusMode; document.body.classList.toggle('focus-mode', state.focusMode); $('#btnFocusMode').classList.toggle('active-view', state.focusMode); }
  function toggleMobileFlow() { state.ui.mobileFlow = !state.ui.mobileFlow; document.body.classList.toggle('mobile-flow', state.ui.mobileFlow); $('#btnMobileFlow').classList.toggle('active-view', state.ui.mobileFlow); Store.setSetting('mobileFlow', state.ui.mobileFlow); if (!state.ui.mobileFlow) fitPageWidth(); }
  function toggleDark() { state.ui.dark = !state.ui.dark; document.body.classList.toggle('dark', state.ui.dark); $('#btnDarkMode').classList.toggle('active-view', state.ui.dark); Store.setSetting('dark', state.ui.dark); if (window.WebWordStudio) WebWordStudio.setTheme(state.ui.dark); }

  /* ---------------- counts / outline ---------------- */
  function getCounts() { const text = page.innerText || ''; const words = (text.trim().match(/\S+/g) || []).length; return {words, chars: text.replace(/\s/g, '').length, charsSp: text.length, paras: page.querySelectorAll('p,li,h1,h2,h3,h4,h5,h6').length, reading: Math.max(1, Math.ceil(words / 220))}; }
  function pageCount() { const ph = state.doc.pageHeightIn * 96; return Math.max(1, Math.ceil((page.scrollHeight || ph) / ph)); }
  function updateCounts() { const c = getCounts(); $('#sbWordCount').textContent = c.words + ' word' + (c.words === 1 ? '' : 's'); $('#sbReadingTime').textContent = c.reading + ' min read'; $('#infoWords').textContent = c.words; $('#infoChars').textContent = c.chars; $('#infoPages').textContent = '≈ ' + pageCount(); $('#wcWords').textContent = c.words; $('#wcChars').textContent = c.chars; $('#wcCharsSp').textContent = c.charsSp; $('#wcParas').textContent = c.paras; $('#wcReading').textContent = c.reading + ' min'; $('#wcPages').textContent = '≈ ' + pageCount(); const goal = parseInt(state.doc.wordGoal, 10) || 0; $('#wordGoalInput').value = goal || ''; const pct = goal ? clamp(c.words / goal * 100, 0, 100) : 0; $('#goalBar').style.width = pct + '%'; $('#goalStatus').textContent = goal ? c.words + ' / ' + goal + ' words (' + Math.round(pct) + '%)' : 'Set a goal to track progress.'; }
  function updatePageInfo() { $('#sbPageInfo').textContent = '≈ ' + pageCount() + ' page' + (pageCount() === 1 ? '' : 's'); const opt = sizeSel.options[sizeSel.selectedIndex]; $('#infoSize') && ($('#infoSize').textContent = opt ? opt.text.split('(')[0].trim() : 'Custom'); updateCounts(); }
  function updateToolbarState() {
    if (!selectionInPage() && document.activeElement !== page) return;
    const fam = detectFont(); if (fam) { if (![...fontFamilySel.options].some(o => o.value === fam)) { const o = document.createElement('option'); o.value = fam; o.textContent = fam; fontFamilySel.appendChild(o); } fontFamilySel.value = fam; }
    const pt = Math.round(currentFontSizePt() * 10) / 10; if (![...fontSizeSel.options].some(o => parseFloat(o.value) === pt)) { const o = document.createElement('option'); o.value = pt; o.textContent = pt; fontSizeSel.appendChild(o); } fontSizeSel.value = String(pt);
    const tag = getBlockElement().tagName; styleSel.value = /^H[1-6]$/.test(tag) ? tag.toLowerCase() : 'normal';
    const cmds = {bold: 'bold', italic: 'italic', underline: 'underline', strike: 'strikeThrough', subscript: 'subscript', superscript: 'superscript', listBullet: 'insertUnorderedList', listNumbered: 'insertOrderedList', alignLeft: 'justifyLeft', alignCenter: 'justifyCenter', alignRight: 'justifyRight', alignJustify: 'justifyFull'};
    Object.entries(cmds).forEach(([cmd, q]) => { try { setActive(cmd, document.queryCommandState(q)); } catch (e) {} });
    const b = getBlockElement(), cs = b !== page ? getComputedStyle(b) : getComputedStyle(page);
    indentLeftInput.value = (parseFloat(cs.marginLeft) / 96).toFixed(2).replace(/\.?0+$/, ''); indentRightInput.value = (parseFloat(cs.marginRight) / 96).toFixed(2).replace(/\.?0+$/, ''); spaceBeforeInput.value = Math.round(parseFloat(cs.marginTop) * .75); spaceAfterInput.value = Math.round(parseFloat(cs.marginBottom) * .75);
    $('#btnUndoTop').disabled = !undoStack.length; $('#btnRedoTop').disabled = !redoStack.length; positionMarkers(); updateTableBar();
  }
  function setActive(cmd, on) { $$('[data-cmd="' + cmd + '"]').forEach(b => b.classList.toggle('pressed', !!on)); }
  function detectFont() { const sel = getSelection(); const el = sel.anchorNode && (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement); if (!el) return ''; return (getComputedStyle(el).fontFamily || '').split(',')[0].trim().replace(/^["']|["']$/g, ''); }
  function updateAll() { updateToolbarState(); updateCounts(); }
  function renderOutline() { const box = $('#outlineList'); box.innerHTML = ''; const tab = state.outlineTab; if (tab === 'headings') { const hs = $$('h1,h2,h3,h4,h5,h6', page); if (!hs.length) box.innerHTML = '<div class="outline-empty">No headings yet. Use Heading styles to build an outline.</div>'; hs.forEach(h => { const b = document.createElement('button'); b.className = 'outline-item level-' + h.tagName.slice(1); b.textContent = h.textContent || '(empty heading)'; b.addEventListener('click', () => { $('#modalOutline').hidden = true; h.scrollIntoView({block: 'center', behavior: 'smooth'}); setCaretStart(h); }); box.appendChild(b); }); } else if (tab === 'notes') { const notes = $$('.ww-footnote-ref', page); if (!notes.length) box.innerHTML = '<div class="outline-empty">No footnotes.</div>'; notes.forEach((n, i) => { const b = document.createElement('button'); b.className = 'outline-item'; b.textContent = (i + 1) + '. ' + (n.dataset.footnote || '').replace(/<[^>]*>/g, ' ').slice(0, 120); b.addEventListener('click', () => { $('#modalOutline').hidden = true; openFootnote(n); }); box.appendChild(b); }); } else { const cs = $$('[data-comment-id]', page); if (!cs.length) box.innerHTML = '<div class="outline-empty">No comments.</div>'; cs.forEach(n => { const c = state.doc.comments && state.doc.comments[n.dataset.commentId]; const b = document.createElement('button'); b.className = 'outline-item'; b.textContent = (c ? c.author + ': ' + c.text : n.title || 'Comment').slice(0, 160); b.addEventListener('click', () => { $('#modalOutline').hidden = true; openComment(n); }); box.appendChild(b); }); } }
  const renderOutlineSoon = debounce(renderOutline, 300);

  /* ---------------- storage / library ---------------- */
  function cleanHtmlForSave() { const clone = page.cloneNode(true); $$('.search-hit', clone).forEach(s => s.replaceWith(document.createTextNode(s.textContent))); return clone.innerHTML; }
  function currentData() { return {id: state.docId, type: 'document', title: state.title || 'Untitled Document', html: cleanHtmlForSave(), meta: JSON.parse(JSON.stringify(state.doc)), createdAt: state.createdAt}; }
  function signature(d) { return d.title + '|' + JSON.stringify(d.meta) + '|' + d.html; }
  function setSaveStatus(mode) { const map = {saved: ['Saved on this device', 'saved'], saving: ['Saving…', ''], unsaved: ['Unsaved changes', ''], error: ['Save failed — export a copy', 'error'], off: ['Autosave off', 'off'], loading: ['Loading library…', '']}; const [text, cls] = map[mode] || map.saved; saveStatusText.textContent = text; saveStatusDot.className = 'dot ' + cls; $('#savePanelStatus').textContent = mode === 'error' ? 'Local save failed. Export a copy before closing.' : state.ui.autosave ? 'Autosave is on. Changes are written to this device.' : 'Autosave is off. Use Save to keep changes.'; }
  function markDirty() { if (state.booting || loading) return; state.dirty = true; state.saveError = false; setSaveStatus(state.ui.autosave ? 'unsaved' : 'off'); if (state.ui.autosave) scheduleAutosave(); }
  function scheduleAutosave() { if (!state.ui.autosave) return; clearTimeout(saveTimer); saveTimer = setTimeout(() => saveLocal(), 900); }
  function saveLocal(options) { const data = currentData(); const task = saveQueue.then(() => doSave(data, options || {})); saveQueue = task.catch(() => {}); return task; }
  async function doSave(data, options) {
    setSaveStatus('saving');
    const snapshot = options.snapshot || Date.now() - lastSnapshot > 120000;
    try {
      const saved = await Store.put(data, {snapshot, label: options.label || 'Document checkpoint'});
      state.docId = saved.id; state.createdAt = saved.createdAt; lastSavedSig = signature(data); if (snapshot) lastSnapshot = Date.now();
      const stillDirty = signature(currentData()) !== lastSavedSig; state.dirty = stillDirty; state.saveError = false;
      setSaveStatus(stillDirty ? (state.ui.autosave ? 'unsaved' : 'off') : 'saved');
      if (stillDirty && state.ui.autosave) scheduleAutosave();
      Store.setSetting('activeDocument', saved.id); renderLibrarySoon(); return true;
    } catch (e) { state.saveError = true; state.dirty = true; setSaveStatus('error'); toast(e.message || 'Could not save on this device.', {label: 'Export', run: () => openSaveAs()}); return false; }
  }
  async function flushSave() { clearTimeout(saveTimer); if (state.dirty || !state.docId) return saveLocal(); return true; }
  function loadDocData(data, options) {
    loading = true; clearHighlights();
    const clean = Sanitize.html(data.html || '<p><br></p>');
    state.docId = data.id || null; state.createdAt = data.createdAt || null; state.title = data.title || 'Untitled Document';
    state.doc = Object.assign({}, DEFAULT_META, data.meta || {}); state.doc.comments = state.doc.comments || {};
    page.innerHTML = clean.html; lastHtml = page.innerHTML; undoStack = []; redoStack = []; typingGroup = false;
    docTitleInput.value = state.title; document.title = state.title + ' — WebWord'; languageSel.value = state.doc.language || 'en-US';
    applyLayout(); updateAll(); renderOutline(); loading = false;
    if (options && options.saved) { state.dirty = false; lastSavedSig = signature(currentData()); setSaveStatus('saved'); }
    else { state.dirty = true; lastSavedSig = ''; setSaveStatus('unsaved'); }
    page.contentEditable = (!state.booting && !state.readMode) ? 'true' : 'false';
  }
  async function initStore() {
    try {
      await Store.open(); const migrated = await Store.migrateLegacy();
      const prefs = await Promise.all([Store.getSetting('autosave', true), Store.getSetting('dark', false), Store.getSetting('ruler', true), Store.getSetting('mobileFlow', window.innerWidth < 760), Store.getSetting('zoom', 100)]);
      state.ui.autosave = prefs[0]; state.ui.dark = prefs[1]; state.ui.ruler = prefs[2]; state.ui.mobileFlow = prefs[3]; state.ui.zoom = prefs[4];
      $('#autosaveChk').checked = state.ui.autosave; document.body.classList.toggle('dark', state.ui.dark); document.body.classList.toggle('no-ruler', !state.ui.ruler); document.body.classList.toggle('mobile-flow', state.ui.mobileFlow); $('#btnDarkMode').classList.toggle('active-view', state.ui.dark); $('#btnMobileFlow').classList.toggle('active-view', state.ui.mobileFlow); $('#btnToggleRuler').classList.toggle('active-view', state.ui.ruler); WebWordStudio.setTheme(state.ui.dark);
      let item = migrated; if (!item) { const active = await Store.getSetting('activeDocument', null); if (active) item = await Store.get(active); if (!item) { const docs = await Store.list('document'); item = docs[0]; } }
      if (item && item.type === 'document') loadDocData(item, {saved: true}); else { loadDocData({title: 'Untitled Document', html: '<p><br></p>', meta: {}}, {saved: false}); await saveLocal({snapshot: true, label: 'First document'}); }
      if (migrated) toast('Recovered your WebWord 1 autosave into the new library.');
    } catch (e) { loadDocData({title: 'Untitled Document', html: '<p><br></p>', meta: {}}, {saved: false}); setSaveStatus('error'); toast('Local library unavailable: ' + e.message); }
    state.booting = false; page.contentEditable = state.readMode ? 'false' : 'true'; document.body.dataset.ready = '1'; setZoom(state.ui.zoom); $('#sbStorage').textContent = Store.mode === 'indexeddb' ? 'IndexedDB library' : 'Browser storage fallback'; updateStorageInfo(); renderLibrary();
  }
  async function newDocument(templateId) {
    const ok = await flushSave(); if (!ok && !(await confirmDialog('Local save failed. Start a new document anyway? Export your current work first if needed.'))) return;
    const t = DOC_TEMPLATES.find(x => x.id === templateId) || DOC_TEMPLATES[0];
    if (t.code) { closeBackstage(); switchMode('code'); WebWordStudio.openNewProjectModal(); return; }
    loadDocData({title: t.id === 'blank' ? 'Untitled Document' : t.name, html: t.html, meta: {}}, {saved: false}); closeBackstage(); await saveLocal({snapshot: true, label: 'Created from ' + t.name}); toast('New ' + t.name.toLowerCase());
  }
  async function openFile(file) {
    if (!file) return; const name = file.name || '', ext = (name.split('.').pop() || '').toLowerCase();
    if (file.size > 120 * 1024 * 1024) { toast('File is too large for safe browser import.'); return; }
    const ok = await flushSave(); if (!ok && !(await confirmDialog('Local save failed. Open another file anyway?'))) return;
    try {
      let data, warnings = [];
      if (ext === 'docx') { const res = await WebWordDocx.docxToHtml(file); const clean = Sanitize.html(res.html); data = {title: res.meta.title || stripExt(name), html: clean.html, meta: res.meta}; warnings = res.warnings || []; }
      else if (ext === 'html' || ext === 'htm') { const text = await file.text(); const doc = new DOMParser().parseFromString(text, 'text/html'); const clean = Sanitize.html(doc.body ? doc.body.innerHTML : text); data = {title: stripExt(name), html: clean.html, meta: {}}; if (clean.stats.remoteImages) warnings.push(clean.stats.remoteImages + ' remote image(s) need internet; insert pictures locally for offline documents.'); if (clean.stats.removed) warnings.push('Unsafe or unsupported HTML was removed.'); }
      else if (ext === 'md' || ext === 'markdown') { const text = await file.text(); const html = window.marked ? marked.parse(text, {gfm: true}) : Sanitize.textToHtml(text); const clean = Sanitize.html(html); data = {title: stripExt(name), html: clean.html, meta: {}}; }
      else if (ext === 'json' || name.endsWith('.webword.json')) { const backup = JSON.parse(await file.text()); if (backup.format !== 'webword-document' || typeof backup.html !== 'string') throw new Error('Not a WebWord backup file.'); const clean = Sanitize.html(backup.html); data = {title: backup.title || stripExt(name), html: clean.html, meta: backup.meta || {}}; }
      else if (ext === 'txt') { data = {title: stripExt(name), html: Sanitize.textToHtml(await file.text()), meta: {}}; }
      else if (ext === 'doc') throw new Error('Legacy .doc is not supported. Convert it to .docx first.');
      else throw new Error('Unsupported file type: .' + ext);
      loadDocData(data, {saved: false}); closeBackstage(); await saveLocal({snapshot: true, label: 'Imported ' + name}); toast('Opened ' + name); if (warnings.length) showWarnings(warnings);
    } catch (e) { console.error(e); toast('Could not open file: ' + (e.message || e)); }
  }
  function showWarnings(warnings) { const list = $('#warningsList'); list.innerHTML = ''; warnings.forEach(w => { const li = document.createElement('li'); li.textContent = w; list.appendChild(li); }); $('#modalWarnings').hidden = false; }
  const renderLibrarySoon = debounce(renderLibrary, 600);
  async function renderLibrary() {
    const box = $('#recentList'); if (!box) return; const filter = ($('#librarySearch').value || '').toLowerCase();
    let items = []; try { items = await Store.list(); } catch (e) {}
    items = items.filter(i => !filter || (i.title || '').toLowerCase().includes(filter)); box.innerHTML = '';
    if (!items.length) { box.innerHTML = '<p class="bs-hint">No saved items yet. Create a document or code project.</p>'; return; }
    items.forEach(item => {
      const row = document.createElement('div'); row.className = 'recent-item';
      const icon = document.createElement('div'); icon.className = 'r-icon'; icon.innerHTML = '<svg class="ic"><use href="#i-' + (item.type === 'code' ? 'code' : 'doc') + '"/></svg>';
      const main = document.createElement('button'); main.className = 'r-main'; main.style.cssText = 'background:none;border:none;text-align:left;color:inherit;cursor:pointer'; main.innerHTML = '<span class="r-name"></span><span class="r-date"></span>'; $('.r-name', main).textContent = item.title || 'Untitled'; $('.r-date', main).textContent = (item.type === 'code' ? 'Code project' : 'Document') + ' · ' + new Date(item.updatedAt).toLocaleString() + ' · rev ' + (item.revision || 1);
      main.addEventListener('click', () => openLibraryItem(item.id));
      const del = document.createElement('button'); del.className = 'r-del'; del.title = 'Delete'; del.textContent = '✕'; del.addEventListener('click', async () => { if (!(await confirmDialog('Delete “' + (item.title || 'Untitled') + '” from this device? This cannot be undone.'))) return; await Store.remove(item.id); if (item.id === state.docId) { loadDocData({title: 'Untitled Document', html: '<p><br></p>', meta: {}}, {saved: false}); await saveLocal(); } renderLibrary(); toast('Deleted from library.'); });
      row.append(icon, main, del); box.appendChild(row);
    });
  }
  async function openLibraryItem(id) { const item = await Store.get(id); if (!item) { toast('Item not found.'); return; } if (item.type === 'code') { closeBackstage(); switchMode('code'); await WebWordStudio.openProject(item); return; } const ok = await flushSave(); if (!ok && !(await confirmDialog('Local save failed. Switch documents anyway?'))) return; loadDocData(item, {saved: true}); Store.setSetting('activeDocument', item.id); closeBackstage(); toast('Opened ' + item.title); }
  async function renderHistory() { const box = $('#historyList'); box.innerHTML = '<p class="bs-hint">Loading…</p>'; let versions = []; try { versions = await Store.versions(state.docId); } catch (e) {} box.innerHTML = ''; if (!versions.length) { box.innerHTML = '<p class="bs-hint">No checkpoints yet. Keep editing or create one now.</p>'; return; } versions.forEach(v => { const row = document.createElement('div'); row.className = 'recent-item'; const main = document.createElement('div'); main.className = 'r-main'; main.innerHTML = '<span class="r-name"></span><span class="r-date"></span>'; $('.r-name', main).textContent = v.label || 'Checkpoint'; $('.r-date', main).textContent = new Date(v.createdAt).toLocaleString() + ' · rev ' + v.revision; const b = document.createElement('button'); b.className = 'btn small'; b.textContent = 'Restore'; b.addEventListener('click', () => restoreVersion(v)); row.append(main, b); box.appendChild(row); }); }
  async function restoreVersion(v) { if (!(await confirmDialog('Restore this checkpoint? The current version will be kept in history.'))) return; await saveLocal({snapshot: true, label: 'Before restore'}); loadDocData({id: state.docId, title: v.title, html: v.html, meta: v.meta, createdAt: state.createdAt}, {saved: false}); await saveLocal({snapshot: true, label: 'Restored checkpoint'}); toast('Checkpoint restored.'); renderHistory(); }

  /* ---------------- save / export ---------------- */
  function docFileName() { return stripExt(state.title || 'Untitled Document').replace(/[\\/:*?"<>|]/g, '_').trim() || 'document'; }
  function downloadBlob(blob, name) { const url = URL.createObjectURL(blob); const a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 5000); }
  function documentToText() { const clone = page.cloneNode(true); clone.querySelectorAll('br').forEach(b => b.replaceWith('\n')); clone.querySelectorAll('p,div,h1,h2,h3,h4,h5,h6,li,tr,pre,blockquote').forEach(el => el.appendChild(document.createTextNode('\n'))); return clone.textContent.replace(/\n{3,}/g, '\n\n').trim(); }
  function htmlToMarkdown(root) {
    function inline(n) { if (n.nodeType === 3) return n.nodeValue.replace(/\s+/g, ' '); if (n.nodeType !== 1) return ''; const t = n.tagName.toLowerCase(); const kids = Array.from(n.childNodes).map(inline).join(''); if (t === 'br') return '  \n'; if (t === 'strong' || t === 'b') return '**' + kids + '**'; if (t === 'em' || t === 'i') return '*' + kids + '*'; if (t === 's' || t === 'strike' || t === 'del') return '~~' + kids + '~~'; if (t === 'code') return '`' + n.textContent + '`'; if (t === 'a') return '[' + kids + '](' + (n.getAttribute('href') || '') + ')'; if (t === 'img') return '![' + (n.alt || '') + '](' + (n.getAttribute('src') || '') + ')'; if (t === 'sup' && n.dataset.footnote) return '[^' + (Array.from(root.querySelectorAll('.ww-footnote-ref')).indexOf(n) + 1) + ']'; return kids; }
    function block(n, depth) { if (n.nodeType === 3) return n.nodeValue.trim() ? n.nodeValue.trim() + '\n\n' : ''; if (n.nodeType !== 1) return ''; const t = n.tagName.toLowerCase(); if (/^h[1-6]$/.test(t)) return '#'.repeat(+t[1]) + ' ' + inline(n).trim() + '\n\n'; if (t === 'p' || t === 'div' || t === 'blockquote' || t === 'figcaption') { const inner = t === 'blockquote' ? Array.from(n.childNodes).map(x => block(x, depth)).join('').trim().split('\n').map(l => '> ' + l).join('\n') : Array.from(n.childNodes).map(x => x.nodeType === 1 && /^(ul|ol|table|pre|h[1-6])$/.test(x.tagName) ? block(x, depth) : inline(x)).join('').trim(); return inner ? inner + '\n\n' : ''; } if (t === 'ul' || t === 'ol') { let i = parseInt(n.getAttribute('start') || '1', 10); return Array.from(n.children).filter(li => li.tagName === 'LI').map(li => { const marker = t === 'ol' ? (i++) + '. ' : '- '; const nested = Array.from(li.children).filter(c => c.tagName === 'UL' || c.tagName === 'OL').map(c => block(c, depth + 1)).join(''); const text = Array.from(li.childNodes).filter(c => !(c.nodeType === 1 && /^(UL|OL)$/.test(c.tagName))).map(inline).join('').trim(); return '  '.repeat(depth) + marker + text + '\n' + nested; }).join('') + '\n'; } if (t === 'pre') return '```\n' + n.textContent.replace(/\n$/, '') + '\n```\n\n'; if (t === 'hr') return n.classList.contains('page-break') ? '\n---\n\n' : '---\n\n'; if (t === 'table') { const rows = Array.from(n.querySelectorAll('tr')).map(tr => Array.from(tr.children).map(c => inline(c).trim().replace(/\|/g, '\\|'))); if (!rows.length) return ''; const head = '| ' + rows[0].join(' | ') + ' |'; const sep = '| ' + rows[0].map(() => '---').join(' | ') + ' |'; return head + '\n' + sep + '\n' + rows.slice(1).map(r => '| ' + r.join(' | ') + ' |').join('\n') + '\n\n'; } return Array.from(n.childNodes).map(x => block(x, depth)).join(''); }
    let md = Array.from(root.childNodes).map(n => block(n, 0)).join('').replace(/\n{3,}/g, '\n\n').trim() + '\n';
    const notes = Array.from(root.querySelectorAll('.ww-footnote-ref')); notes.forEach((n, i) => { md += '\n[^' + (i + 1) + ']: ' + (n.dataset.footnote || '').replace(/<[^>]*>/g, ' ').trim() + '\n'; }); return md;
  }
  async function buildExportBlob(format) {
    clearHighlights();
    if (format === 'docx') return WebWordDocx.buildDocxBlob(page, Object.assign({}, state.doc, {title: state.title}));
    if (format === 'html') { const m = state.doc; const css = 'body{margin:0;background:#eef1f6;padding:24px}.page{max-width:' + m.pageWidthIn + 'in;min-height:' + m.pageHeightIn + 'in;margin:0 auto;background:' + (m.pageColor || '#fff') + ';padding:' + m.marginT + 'in ' + m.marginR + 'in ' + m.marginB + 'in ' + m.marginL + 'in;font-family:Calibri,Arial,sans-serif;font-size:11pt;line-height:1.15;color:#000;box-sizing:border-box}.page img{max-width:100%}.ms-table{border-collapse:collapse;width:100%}.ms-table td,.ms-table th{border:1px solid #a6a6a6;padding:3pt 6pt}pre{background:#f5f5f5;padding:8pt;white-space:pre-wrap}.page-break{break-after:page}'; return new Blob(['<!DOCTYPE html>\n<html lang="' + escapeHtml(m.language || 'en') + '"><head><meta charset="UTF-8"><meta name="viewport" content="width=device-width,initial-scale=1"><title>' + escapeHtml(state.title) + '</title><style>' + css + '</style></head><body><div class="page">' + cleanHtmlForSave() + '</div></body></html>'], {type: 'text/html;charset=utf-8'}); }
    if (format === 'txt') return new Blob([documentToText()], {type: 'text/plain;charset=utf-8'});
    if (format === 'md') return new Blob([htmlToMarkdown(page)], {type: 'text/markdown;charset=utf-8'});
    if (format === 'webword') return new Blob([JSON.stringify({format: 'webword-document', version: 2, title: state.title, meta: state.doc, html: cleanHtmlForSave(), exportedAt: new Date().toISOString()}, null, 2)], {type: 'application/json'});
    throw new Error('Unknown export format');
  }
  function openSaveAs() { $('#saveAsName').value = docFileName(); $('#saveAsFormat').value = 'docx'; $('#saveAsNative').checked = !!window.showSaveFilePicker; $('#nativePickerRow').hidden = !window.showSaveFilePicker; $('#modalSaveAs').hidden = false; setTimeout(() => { $('#saveAsName').focus(); $('#saveAsName').select(); }, 30); }
  async function performSaveAs() {
    const format = $('#saveAsFormat').value; const base = ($('#saveAsName').value.trim() || docFileName()).replace(/[\\/:*?"<>|]/g, '_').replace(/\.(docx|html|md|txt|json|webword\.json)$/i, '');
    const btn = $('#btnSaveAsOk'); btn.disabled = true;
    try {
      if (format === 'library') { const data = currentData(); data.id = null; data.title = base; const saved = await Store.put(data, {snapshot: true, label: 'Duplicated via Save As'}); loadDocData(saved, {saved: true}); $('#modalSaveAs').hidden = true; toast('Duplicate saved in library.'); return; }
      if (format === 'pdf') { $('#modalSaveAs').hidden = true; printDoc(); return; }
      const ext = format === 'webword' ? '.webword.json' : '.' + format; const name = base + ext;
      const mime = {docx: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document', html: 'text/html', md: 'text/markdown', txt: 'text/plain', webword: 'application/json'}[format];
      let handle = null;
      if ($('#saveAsNative').checked && window.showSaveFilePicker) { try { handle = await window.showSaveFilePicker({suggestedName: name, types: [{description: format.toUpperCase() + ' file', accept: {[mime]: [ext]}}]}); } catch (e) { if (e.name === 'AbortError') return; handle = null; } }
      const blob = await buildExportBlob(format);
      if (handle) { const writable = await handle.createWritable(); await writable.write(blob); await writable.close(); }
      else downloadBlob(blob, name);
      $('#modalSaveAs').hidden = true; toast('Saved copy: ' + name); if (format === 'docx') saveLocal({snapshot: true, label: 'DOCX export checkpoint'});
    } catch (e) { console.error(e); toast('Save As failed: ' + (e.message || e)); }
    finally { btn.disabled = false; }
  }
  async function exportFormat(format, ext) { try { const blob = await buildExportBlob(format); downloadBlob(blob, docFileName() + ext); toast('Exported ' + docFileName() + ext); if (format === 'docx') saveLocal({snapshot: true, label: 'DOCX export checkpoint'}); } catch (e) { console.error(e); toast('Export failed: ' + (e.message || e)); } }
  function printDoc() { clearHighlights(); closeAllPopovers(); closeBackstage(); $$('.modal-overlay').forEach(m => m.hidden = true); const old = $('#printSetup'); if (old) old.remove(); const m = state.doc; const st = document.createElement('style'); st.id = 'printSetup'; st.textContent = '@page{size:' + m.pageWidthIn + 'in ' + m.pageHeightIn + 'in;margin:' + m.marginT + 'in ' + m.marginR + 'in ' + m.marginB + 'in ' + m.marginL + 'in;}'; document.head.appendChild(st); setTimeout(() => window.print(), 50); window.addEventListener('afterprint', () => st.remove(), {once: true}); }
  async function saveCopy() { const data = currentData(); data.id = null; data.title = state.title + ' (copy)'; const saved = await Store.put(data, {snapshot: true, label: 'Duplicate'}); loadDocData(saved, {saved: true}); toast('Duplicate saved in library.'); }

  /* ---------------- read aloud / misc ---------------- */
  function readAloud() { if (!('speechSynthesis' in window)) { toast('Read aloud is not supported in this browser.'); return; } if (state.speaking) { speechSynthesis.cancel(); state.speaking = false; toast('Stopped reading.'); return; } const sel = getSelection(); const text = (sel && !sel.isCollapsed && page.contains(sel.anchorNode) ? sel.toString() : page.innerText).trim(); if (!text) { toast('Nothing to read.'); return; } const chunks = text.match(/[\s\S]{1,1200}(?:[.!?]\s+|\n|$)/g) || [text]; state.speaking = true; chunks.forEach((chunk, i) => { const u = new SpeechSynthesisUtterance(chunk.trim()); u.lang = state.doc.language || 'en-US'; u.rate = 1; u.onend = () => { if (i === chunks.length - 1) state.speaking = false; }; u.onerror = () => { state.speaking = false; }; speechSynthesis.speak(u); }); toast('Reading aloud… click again to stop.'); }
  function confirmDialog(msg) { return new Promise(resolve => { confirmResolve = resolve; $('#confirmMsg').textContent = msg; $('#modalConfirm').hidden = false; }); }
  function resolveConfirm(value) { $('#modalConfirm').hidden = true; const r = confirmResolve; confirmResolve = null; if (r) r(value); }
  let toastTimer = null;
  function toast(msg, action) { $('#toastText').textContent = msg; const btn = $('#toastAction'); if (action) { btn.hidden = false; btn.textContent = action.label; btn.onclick = () => { toastEl.hidden = true; action.run(); }; } else { btn.hidden = true; btn.onclick = null; } toastEl.hidden = false; clearTimeout(toastTimer); toastTimer = setTimeout(() => { toastEl.hidden = true; }, action ? 8000 : 3200); }
  function closeAllPopovers() { $$('.popover').forEach(p => p.hidden = true); }
  function togglePopover(id, anchor) { const pop = document.getElementById(id); const wasOpen = !pop.hidden; closeAllPopovers(); if (!wasOpen) { pop.hidden = false; const r = anchor.getBoundingClientRect(); pop.style.left = clamp(r.left, 4, window.innerWidth - pop.offsetWidth - 8) + 'px'; pop.style.top = clamp(r.bottom + 6, 4, window.innerHeight - pop.offsetHeight - 8) + 'px'; } }
  function buildSwatches(grid, colors, handler, includeNone) { grid.innerHTML = ''; if (includeNone) { const b = document.createElement('button'); b.className = 'swatch none'; b.title = 'No color'; b.addEventListener('click', () => { handler('transparent'); closeAllPopovers(); }); grid.appendChild(b); } colors.forEach(c => { const b = document.createElement('button'); b.className = 'swatch'; b.style.background = c; b.title = c; b.addEventListener('click', () => { handler(c); closeAllPopovers(); }); grid.appendChild(b); }); }
  function showModal(id) { $('#' + id).hidden = false; }
  function hideModal(id) { $('#' + id).hidden = true; if (id === 'modalConfirm') resolveConfirm(false); if (id === 'modalFind') clearHighlights(); }
  function openBackstage(panel) { backstage.hidden = false; $$('.bs-nav').forEach(b => b.classList.toggle('active', b.dataset.bs === panel)); $$('.bs-panel').forEach(p => p.classList.toggle('active', p.dataset.bsPanel === panel)); renderLibrary(); updateStorageInfo(); if (panel === 'history') renderHistory(); const c = getCounts(); $('#infoWords').textContent = c.words; $('#infoChars').textContent = c.chars; $('#infoPages').textContent = '≈ ' + pageCount(); }
  function closeBackstage() { backstage.hidden = true; $$('.tab').forEach(t => t.classList.remove('file-active')); }

  /* ---------------- command palette / mode ---------------- */
  const COMMANDS = [
    ['Save to device', 'Ctrl+S', () => state.mode === 'code' ? WebWordStudio.save({snapshot: true}) : saveLocal({snapshot: true})], ['Save As / export copy', '', () => state.mode === 'code' ? WebWordStudio.exportZip() : openSaveAs()], ['New document', '', () => newDocument('blank')], ['Open file', '', () => $('#openInput').click()], ['Library', '', () => openBackstage('open')], ['Version history', '', () => openBackstage('history')], ['Find', 'Ctrl+F', () => openFindReplace(false)], ['Replace', 'Ctrl+H', () => openFindReplace(true)], ['Insert table', '', () => togglePopover('popTable', $('#ribbon'))], ['Insert contents', '', insertToc], ['Insert footnote', '', () => openFootnote(null)], ['Add comment', '', () => openComment(null)], ['Header / footer', '', openHeaderFooter], ['Word stats & goal', '', () => { updateCounts(); showModal('modalWordCount'); }], ['Outline', '', () => { renderOutline(); showModal('modalOutline'); }], ['Read aloud', '', readAloud], ['Print / PDF', 'Ctrl+P', printDoc], ['Dark interface', '', toggleDark], ['Focus mode', '', toggleFocus], ['Mobile flow', '', toggleMobileFlow], ['Fit page width', '', fitPageWidth], ['Code studio', '', () => switchMode('code')], ['Install / offline help', '', () => showModal('modalInstall')], ['Protect offline storage', '', protectStorage]
  ];
  function openCommands() { $('#commandSearch').value = ''; commandIndex = 0; renderCommands(); $('#modalCommands').hidden = false; setTimeout(() => $('#commandSearch').focus(), 30); }
  function renderCommands() { const q = $('#commandSearch').value.toLowerCase(); const list = $('#commandList'); list.innerHTML = ''; const items = COMMANDS.filter(c => c[0].toLowerCase().includes(q)); items.forEach((c, i) => { const b = document.createElement('button'); b.className = 'command-item' + (i === commandIndex ? ' selected' : ''); b.innerHTML = '<span></span><kbd></kbd>'; $('span', b).textContent = c[0]; $('kbd', b).textContent = c[1]; b.addEventListener('click', () => { $('#modalCommands').hidden = true; c[2](); }); list.appendChild(b); }); }
  function switchMode(mode) { state.mode = mode; $('#documentWorkspace').hidden = mode !== 'document'; $('#codeWorkspace').hidden = mode !== 'code'; $('#modeDocument').classList.toggle('active', mode === 'document'); $('#modeCode').classList.toggle('active', mode === 'code'); $('#modeDocument').setAttribute('aria-selected', mode === 'document'); $('#modeCode').setAttribute('aria-selected', mode === 'code'); $$('.doc-only').forEach(el => el.hidden = mode !== 'document'); if (mode === 'code') { flushSave(); WebWordStudio.show(); } else { WebWordStudio.flush(); page.focus({preventScroll: true}); } updateTableBar(); }
  function runCommand(cmd, value) {
    switch (cmd) {
      case 'undo': undo(); break; case 'redo': redo(); break;
      case 'bold': exec('bold'); break; case 'italic': exec('italic'); break; case 'underline': exec('underline'); break; case 'strike': exec('strikeThrough'); break; case 'subscript': exec('subscript'); break; case 'superscript': exec('superscript'); break;
      case 'alignLeft': alignBlock('left'); break; case 'alignCenter': alignBlock('center'); break; case 'alignRight': alignBlock('right'); break; case 'alignJustify': alignBlock('justify'); break;
      case 'listBullet': exec('insertUnorderedList'); break; case 'listNumbered': exec('insertOrderedList'); break; case 'outdent': outdent(); break; case 'indent': indent(); break; case 'clearFormat': exec('removeFormat'); break;
      case 'cut': document.execCommand('cut'); break; case 'copy': document.execCommand('copy'); break; case 'paste': navigator.clipboard && navigator.clipboard.readText ? navigator.clipboard.readText().then(t => exec('insertText', t)).catch(() => toast('Use Ctrl+V / long-press Paste; clipboard permission was denied.')) : toast('Use Ctrl+V / long-press Paste.'); break;
      case 'selectAll': focusEditor(); exec('selectAll'); break;
      case 'fontFamily': exec('fontName', value); break; case 'fontSize': applyFontSize(parseFloat(value)); break; case 'growFont': growShrinkFont(1); break; case 'shrinkFont': growShrinkFont(-1); break; case 'style': applyStyle(value); break;
      case 'margins': applyMarginPreset(value); break; case 'orientation': setOrientation(value); break; case 'pageSize': setPageSize(value); break; case 'lineSpacing': setLineSpacing(value); break; case 'rtl': toggleRtl(); break;
      case 'insertLink': openLinkModal(); break; case 'insertPageBreak': insertBlockNode(hr('page-break')); break; case 'insertHr': insertBlockNode(hr('')); break; case 'insertPicture': $('#imageInput').click(); break; case 'insertDate': exec('insertText', new Date().toLocaleDateString(undefined, {year: 'numeric', month: 'long', day: 'numeric'})); break;
      case 'insertToc': insertToc(); break; case 'insertFootnote': openFootnote(null); break; case 'insertCodeBlock': insertCodeBlock(); break; case 'insertCallout': insertCallout(); break; case 'comment': openComment(null); break; case 'headerFooter': openHeaderFooter(); break;
      case 'find': openFindReplace(false); break; case 'replace': openFindReplace(true); break; case 'wordCount': updateCounts(); showModal('modalWordCount'); break; case 'outline': renderOutline(); showModal('modalOutline'); break; case 'readAloud': readAloud(); break;
      case 'zoomIn': setZoom(state.ui.zoom + 10); break; case 'zoomOut': setZoom(state.ui.zoom - 10); break; case 'zoom100': setZoom(100); break; case 'zoomPercent': applyZoomPercent(value); break; case 'pageWidth': fitPageWidth(); break;
      case 'printView': setView('print'); break; case 'readMode': setView('read'); break; case 'toggleRuler': toggleRuler(); break; case 'focusMode': toggleFocus(); break; case 'mobileFlow': toggleMobileFlow(); break; case 'darkMode': toggleDark(); break;
      case 'save': if (state.mode === 'code') WebWordStudio.save({snapshot: true, label: 'Manual save'}); else saveLocal({snapshot: true, label: 'Manual save'}); break; case 'saveAs': if (state.mode === 'code') WebWordStudio.exportZip(); else openSaveAs(); break; case 'saveCopy': saveCopy(); break; case 'new': newDocument('blank'); break; case 'open': $('#openInput').click(); break; case 'print': printDoc(); break;
      case 'exportDocx': exportFormat('docx', '.docx'); break; case 'exportPdf': printDoc(); break; case 'exportHtml': exportFormat('html', '.html'); break; case 'exportMd': exportFormat('md', '.md'); break; case 'exportTxt': exportFormat('txt', '.txt'); break; case 'exportBackup': exportFormat('webword', '.webword.json'); break;
    }
  }

  /* ---------------- offline / storage info ---------------- */
  function setOnline(on) { $('#offlineBanner').hidden = on; $('#offlineBannerText').textContent = on ? '' : (state.swReady ? 'You’re offline. WebWord and your local library keep working.' : 'You’re offline, but the app cache is not verified. Reconnect once to finish installing.'); updateOfflineChips(); }
  function updateOfflineChips() { const text = state.swReady ? 'Offline ready' : (location.protocol === 'file:' ? 'Local file' : 'Cache pending'); ['#sbOffline', '#codeOffline'].forEach(s => { const el = $(s); if (el) { el.textContent = text; el.className = 'offline-chip ' + (state.swReady ? 'ready' : 'warn'); } }); $('#infoOffline').textContent = state.swReady ? 'Ready · ' + state.swVersion : 'Not verified yet'; }
  async function updateStorageInfo() { $('#infoStorageMode').textContent = Store.mode === 'indexeddb' ? 'IndexedDB (on-device)' : 'localStorage fallback'; const est = await Store.estimate(); $('#infoStorageUsage').textContent = est ? formatBytes(est.usage || 0) + ' / ' + formatBytes(est.quota || 0) : 'Unknown'; const persisted = await Store.isPersistent(); $('#infoPersistent').textContent = persisted ? 'Granted by browser' : 'Not granted'; updateOfflineChips(); }
  function formatBytes(n) { if (!n) return '0 B'; const u = ['B', 'KB', 'MB', 'GB']; let i = 0; while (n >= 1024 && i < u.length - 1) { n /= 1024; i++; } return n.toFixed(i ? 1 : 0) + ' ' + u[i]; }
  async function protectStorage() { const ok = await Store.persist(); toast(ok ? 'Persistent storage granted. Still keep exported backups.' : 'Browser did not grant persistent storage. Keep exported backups.'); updateStorageInfo(); }
  function verifyOffline() { if (navigator.serviceWorker && navigator.serviceWorker.controller) navigator.serviceWorker.controller.postMessage({type: 'VERIFY_OFFLINE'}); else if (swRegistration && swRegistration.active) swRegistration.active.postMessage({type: 'VERIFY_OFFLINE'}); else toast('Offline cache is available after serving over http(s), not file://.'); }
  function registerSW() {
    if (!('serviceWorker' in navigator) || !/^https?:$/.test(location.protocol)) { updateOfflineChips(); return; }
    navigator.serviceWorker.register('sw.js').then(reg => {
      swRegistration = reg;
      if (reg.active) verifyOffline();
      reg.addEventListener('updatefound', () => { const nw = reg.installing; nw && nw.addEventListener('statechange', () => { if (nw.state === 'installed' && navigator.serviceWorker.controller) $('#updateBanner').hidden = false; }); });
    }).catch(() => updateOfflineChips());
    navigator.serviceWorker.addEventListener('message', e => { if (e.data && e.data.type === 'OFFLINE_STATUS') { state.swReady = e.data.ready; state.swVersion = e.data.version || ''; $('#aboutBuild').textContent = state.swVersion; updateOfflineChips(); if (!e.data.ready) console.warn('Missing offline assets', e.data.missing); } });
    navigator.serviceWorker.addEventListener('controllerchange', () => { verifyOffline(); });
  }
  async function installApp() { if (deferredPrompt) { deferredPrompt.prompt(); const choice = await deferredPrompt.userChoice; deferredPrompt = null; if (choice.outcome === 'accepted') toast('Installing WebWord…'); } else showModal('modalInstall'); }

  /* ---------------- events ---------------- */
  function bindEvents() {
    $$('.tab').forEach(tab => tab.addEventListener('click', () => { const name = tab.dataset.tab; if (name === 'file') { if (!backstage.hidden) closeBackstage(); else { openBackstage('new'); tab.classList.add('file-active'); } return; } closeBackstage(); $$('.tab').forEach(t => t.classList.toggle('active', t === tab)); $$('.ribbon-panel').forEach(p => p.classList.toggle('active', p.id === 'panel-' + name)); }));
    $$('.bs-nav').forEach(b => b.addEventListener('click', () => openBackstage(b.dataset.bs)));
    $('#bsClose').addEventListener('click', closeBackstage);
    $('#templateGrid').innerHTML = DOC_TEMPLATES.map(t => '<button class="template-card" data-template="' + t.id + '"><div class="template-preview">' + t.icon + '</div><div class="template-name">' + t.name + '</div><div class="template-desc">' + t.desc + '</div></button>').join('');
    $$('#templateGrid .template-card').forEach(b => b.addEventListener('click', () => newDocument(b.dataset.template)));
    $('#btnBrowse').addEventListener('click', () => $('#openInput').click());
    $('#librarySearch').addEventListener('input', renderLibrarySoon);
    $('#btnSnapshotNow').addEventListener('click', async () => { await saveLocal({snapshot: true, label: 'Manual checkpoint'}); renderHistory(); toast('Checkpoint created.'); });
    document.addEventListener('pointerdown', e => { const b = e.target.closest && e.target.closest('button[data-cmd],button[data-pop],.tb-mini'); if (b && e.pointerType === 'mouse' && !b.closest('.modal-overlay') && !b.closest('.backstage')) e.preventDefault(); });
    document.addEventListener('click', e => {
      const cmdEl = e.target.closest && e.target.closest('[data-cmd]');
      if (cmdEl && cmdEl.tagName !== 'SELECT' && cmdEl.tagName !== 'INPUT') { runCommand(cmdEl.dataset.cmd, cmdEl.dataset.value); return; }
      const popEl = e.target.closest && e.target.closest('[data-pop]'); if (popEl) { togglePopover(popEl.dataset.pop, popEl); return; }
      if (!e.target.closest('.popover') && !e.target.closest('[data-pop]')) closeAllPopovers();
    });
    [['fontFamilySel', 'fontFamily'], ['fontSizeSel', 'fontSize'], ['styleSel', 'style'], ['marginsSel', 'margins'], ['orientationSel', 'orientation'], ['sizeSel', 'pageSize']].forEach(([id, cmd]) => $('#' + id).addEventListener('change', e => { focusEditor(); runCommand(cmd, e.target.value); }));
    languageSel.addEventListener('change', () => { state.doc.language = languageSel.value; page.lang = languageSel.value; metaChanged(); });
    [[indentLeftInput, 'marginLeft', 'in', 0, 6], [indentRightInput, 'marginRight', 'in', 0, 6], [spaceBeforeInput, 'marginTop', 'pt', 0, 200], [spaceAfterInput, 'marginBottom', 'pt', 0, 200]].forEach(([input, prop, unit, min, max]) => input.addEventListener('change', () => mutate(() => { const b = getBlockElement(); if (b !== page) b.style[prop] = clamp(parseFloat(input.value) || 0, min, max) + unit; })));
    buildSwatches($('#fgSwatches'), PALETTE, c => exec('foreColor', c)); buildSwatches($('#bgSwatches'), HL_COLORS, c => exec('hiliteColor', c), true);
    $('#fgCustom').addEventListener('input', e => exec('foreColor', e.target.value)); $('#bgCustom').addEventListener('input', e => exec('hiliteColor', e.target.value)); $('#bgNoColor').addEventListener('click', () => { exec('hiliteColor', 'transparent'); closeAllPopovers(); });
    buildSwatches($('#pageColorSwatches'), ['#ffffff', '#f2f2f2', '#e7e6e6', '#d9d9d9', '#fbe4d5', '#fff2cc', '#e2f0d9', '#deebf7', '#ddebf7', '#e6e6fa', '#fde9d9', '#daeef3', '#ead1dc'], c => { state.doc.pageColor = c; applyLayout(); metaChanged(); });
    $('#pageNoColor').addEventListener('click', () => { state.doc.pageColor = '#ffffff'; applyLayout(); metaChanged(); closeAllPopovers(); }); $('#pageCustom').addEventListener('input', e => { state.doc.pageColor = e.target.value; applyLayout(); metaChanged(); });
    $$('#popCase .pop-item').forEach(b => b.addEventListener('click', () => { changeCase(b.dataset.case); closeAllPopovers(); }));
    $$('#popLineSpacing .pop-item').forEach(b => b.addEventListener('click', () => { setLineSpacing(b.dataset.line); closeAllPopovers(); }));
    SYMBOLS.forEach(s => { const b = document.createElement('button'); b.textContent = s; b.addEventListener('click', () => { exec('insertText', s); closeAllPopovers(); }); $('#symbolGrid').appendChild(b); });
    (function () { const grid = $('#popTableGrid'), label = $('#popTableLabel'), ROWS = 8, COLS = 10; for (let r = 0; r < ROWS; r++) for (let c = 0; c < COLS; c++) { const cell = document.createElement('div'); cell.className = 'tc'; cell.addEventListener('mouseenter', () => { for (let i = 0; i < ROWS; i++) for (let j = 0; j < COLS; j++) grid.children[i * COLS + j].classList.toggle('on', i <= r && j <= c); label.textContent = (r + 1) + '×' + (c + 1) + ' table'; }); cell.addEventListener('click', () => { insertTable(r + 1, c + 1); closeAllPopovers(); }); grid.appendChild(cell); } })();
    [['tbRowAbove', 'rowAbove'], ['tbRowBelow', 'rowBelow'], ['tbColLeft', 'colLeft'], ['tbColRight', 'colRight'], ['tbDelRow', 'delRow'], ['tbDelCol', 'delCol'], ['tbMerge', 'merge'], ['tbSplit', 'split'], ['tbHeader', 'header'], ['tbDelTable', 'delTable']].forEach(([id, op]) => $('#' + id).addEventListener('click', () => tableOp(op)));
    $('#btnFindNext').addEventListener('click', doFindNext); $('#btnReplaceOne').addEventListener('click', doReplaceOne); $('#btnReplaceAll').addEventListener('click', doReplaceAll);
    $('#findInput').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); doFindNext(); } }); $('#replaceInput').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); doReplaceOne(); } });
    $('#btnLinkOk').addEventListener('click', insertLink); $('#linkUrlInput').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); insertLink(); } });
    $('#btnHeaderFooterOk').addEventListener('click', applyHeaderFooter); $('#btnFootnoteOk').addEventListener('click', saveFootnote); $('#btnFootnoteDelete').addEventListener('click', deleteFootnote); $('#btnCommentOk').addEventListener('click', saveComment); $('#btnCommentDelete').addEventListener('click', deleteComment);
    $('#btnSaveAsOk').addEventListener('click', performSaveAs);
    $$('[data-close]').forEach(b => b.addEventListener('click', () => hideModal(b.dataset.close)));
    $('#confirmOk').addEventListener('click', () => resolveConfirm(true));
    $$('.modal-overlay').forEach(m => m.addEventListener('mousedown', e => { if (e.target === m) hideModal(m.id); }));
    $('#openInput').addEventListener('change', function () { openFile(this.files[0]); this.value = ''; }); $('#imageInput').addEventListener('change', function () { if (this.files[0]) handleImageFile(this.files[0]); this.value = ''; });
    docTitleInput.addEventListener('input', function () { state.title = this.value || 'Untitled Document'; document.title = state.title + ' — WebWord'; markDirty(); });
    $('#wordGoalInput').addEventListener('change', function () { state.doc.wordGoal = Math.max(0, parseInt(this.value, 10) || 0); metaChanged(); updateCounts(); });
    $('#autosaveChk').addEventListener('change', function () { state.ui.autosave = this.checked; Store.setSetting('autosave', this.checked); if (this.checked) { scheduleAutosave(); toast('Autosave on'); } else { clearTimeout(saveTimer); setSaveStatus('off'); toast('Autosave off — use Save to keep changes.'); } });
    page.addEventListener('beforeinput', () => { pendingSel = saveSelection(); });
    page.addEventListener('input', () => { if (suppressInput || loading) { pendingSel = null; return; } const html = page.innerHTML; if (html === lastHtml) { pendingSel = null; return; } const now = Date.now(); if (!typingGroup || now - lastInputTime > 800) pushUndoSnapshot(pendingSel || saveSelection()); typingGroup = true; lastInputTime = now; lastHtml = html; pendingSel = null; clearHighlights(); afterEdit(); });
    page.addEventListener('paste', e => { e.preventDefault(); const items = e.clipboardData && e.clipboardData.items; if (items) for (const it of items) if (/^image\//.test(it.type)) { const f = it.getAsFile(); if (f) { handleImageFile(f); return; } } const html = e.clipboardData.getData('text/html'), text = e.clipboardData.getData('text/plain'); if (html) { const clean = Sanitize.html(html); mutate(() => document.execCommand('insertHTML', false, clean.html)); if (clean.stats.removed) toast('Unsafe paste content was removed.'); } else if (text) exec('insertText', text); });
    page.addEventListener('dragover', e => e.preventDefault());
    page.addEventListener('drop', e => { e.preventDefault(); const files = e.dataTransfer && e.dataTransfer.files; if (!files || !files.length) return; if (document.caretRangeFromPoint) { const r = document.caretRangeFromPoint(e.clientX, e.clientY); if (r) { const s = getSelection(); s.removeAllRanges(); s.addRange(r); } } Array.from(files).forEach(f => { if (/^image\//.test(f.type)) handleImageFile(f); else openFile(f); }); });
    page.addEventListener('click', e => { const fn = e.target.closest && e.target.closest('.ww-footnote-ref'); if (fn) { openFootnote(fn); return; } const cm = e.target.closest && e.target.closest('[data-comment-id]'); if (cm) { openComment(cm); return; } const a = e.target.closest && e.target.closest('a[href^="#"]'); if (a) { const target = document.getElementById(a.getAttribute('href').slice(1)); if (target && page.contains(target)) { e.preventDefault(); target.scrollIntoView({block: 'center', behavior: 'smooth'}); setCaretStart(target); } } });
    document.addEventListener('keydown', e => {
      if (e.key === 'Escape') { closeAllPopovers(); if (!backstage.hidden) closeBackstage(); $$('.modal-overlay').forEach(m => { if (!m.hidden) hideModal(m.id); }); miniBar.hidden = true; return; }
      const mod = e.ctrlKey || e.metaKey;
      if (mod && e.shiftKey && e.key.toLowerCase() === 'p') { e.preventDefault(); openCommands(); return; }
      if (mod && e.key.toLowerCase() === 's') { e.preventDefault(); if (state.mode === 'code') WebWordStudio.save({snapshot: true}); else saveLocal({snapshot: true, label: 'Manual save'}); return; }
      if (state.mode === 'code') { if (mod && e.key === 'Enter') { e.preventDefault(); WebWordStudio.runPreview(); } return; }
      if (mod && !$('#modalCommands').hidden) return;
      if (mod) {
        const k = e.key.toLowerCase();
        if (k === 'b') { e.preventDefault(); exec('bold'); } else if (k === 'i') { e.preventDefault(); exec('italic'); } else if (k === 'u') { e.preventDefault(); exec('underline'); }
        else if (k === 'l') { e.preventDefault(); alignBlock('left'); } else if (k === 'e') { e.preventDefault(); alignBlock('center'); } else if (k === 'r') { e.preventDefault(); alignBlock('right'); } else if (k === 'j') { e.preventDefault(); alignBlock('justify'); }
        else if (k === 'p') { e.preventDefault(); printDoc(); } else if (k === 'a' && selectionInPage()) { e.preventDefault(); exec('selectAll'); }
        else if (k === 'f') { e.preventDefault(); openFindReplace(false); } else if (k === 'h') { e.preventDefault(); openFindReplace(true); } else if (k === 'k') { e.preventDefault(); openLinkModal(); }
        else if (k === 'z') { e.preventDefault(); e.shiftKey ? redo() : undo(); } else if (k === 'y') { e.preventDefault(); redo(); }
        else if (k === '=' || k === '+') { e.preventDefault(); setZoom(state.ui.zoom + 10); } else if (k === '-') { e.preventDefault(); setZoom(state.ui.zoom - 10); } else if (k === '0') { e.preventDefault(); setZoom(100); }
        else if (e.key === 'Enter') { e.preventDefault(); insertBlockNode(hr('page-break')); }
        return;
      }
      if (e.key === 'Enter' && !e.shiftKey) { const li = closestLi(getSelection().anchorNode); if (li && !activeCell()) { e.preventDefault(); handleEnterInList(); } return; }
      if (e.key === 'Tab') { const cell = activeCell(), li = closestLi(getSelection().anchorNode); if (cell) { e.preventDefault(); moveCell(e.shiftKey ? -1 : 1); } else if (li) { e.preventDefault(); e.shiftKey ? outdent() : indent(); } }
    });
    $('#commandSearch').addEventListener('input', () => { commandIndex = 0; renderCommands(); });
    $('#commandSearch').addEventListener('keydown', e => { const items = $$('.command-item'); if (e.key === 'ArrowDown') { e.preventDefault(); commandIndex = Math.min(commandIndex + 1, items.length - 1); renderCommands(); } else if (e.key === 'ArrowUp') { e.preventDefault(); commandIndex = Math.max(0, commandIndex - 1); renderCommands(); } else if (e.key === 'Enter') { e.preventDefault(); items[commandIndex] && items[commandIndex].click(); } });
    $('#btnCommands').addEventListener('click', openCommands);
    $$('[data-outline-tab]').forEach(b => b.addEventListener('click', () => { state.outlineTab = b.dataset.outlineTab; $$('[data-outline-tab]').forEach(x => x.classList.toggle('active', x === b)); renderOutline(); }));
    let rafSel = null;
    document.addEventListener('selectionchange', () => { if (rafSel) return; rafSel = requestAnimationFrame(() => { rafSel = null; if (loading) return; if (selectionInPage()) { lastRange = saveSelection(); updateToolbarState(); } }); });
    const showMini = () => setTimeout(() => { const sel = getSelection(); if (sel && !sel.isCollapsed && sel.rangeCount && page.contains(sel.anchorNode) && sel.toString().trim()) { const r = sel.getRangeAt(0).getBoundingClientRect(); miniBar.hidden = false; miniBar.style.left = clamp(r.left + r.width / 2 - miniBar.offsetWidth / 2, 4, window.innerWidth - miniBar.offsetWidth - 4) + 'px'; miniBar.style.top = clamp(r.top - miniBar.offsetHeight - 8, 4, window.innerHeight - miniBar.offsetHeight - 4) + 'px'; } else miniBar.hidden = true; }, 20);
    page.addEventListener('mouseup', showMini); page.addEventListener('touchend', showMini); page.addEventListener('mousedown', () => miniBar.hidden = true);
    editorArea.addEventListener('scroll', () => { ruler.style.transform = 'translateX(' + (-editorArea.scrollLeft) + 'px)'; });
    editorArea.addEventListener('mousedown', e => { if (!page.contains(e.target)) setTimeout(() => { page.focus(); setCaretEnd(page); }, 0); });
    zoomSlider.addEventListener('input', function () { setZoom(parseInt(this.value, 10)); }); zoomPercentInput.addEventListener('change', function () { applyZoomPercent(this.value); });
    setupMarker(markLeft, 'left'); setupMarker(markRight, 'right'); setupMarker(markFirst, 'first');
    $('#modeDocument').addEventListener('click', () => switchMode('document')); $('#modeCode').addEventListener('click', () => switchMode('code'));
    window.addEventListener('online', () => { setOnline(true); toast('Back online.'); verifyOffline(); }); window.addEventListener('offline', () => setOnline(false));
    window.addEventListener('beforeinstallprompt', e => { e.preventDefault(); deferredPrompt = e; $('#btnInstall').hidden = false; });
    window.addEventListener('appinstalled', () => { deferredPrompt = null; $('#btnInstall').hidden = true; toast('WebWord installed.'); });
    $('#btnInstall').addEventListener('click', installApp); $('#btnInstall2').addEventListener('click', installApp);
    $('#btnProtectStorage').addEventListener('click', protectStorage); $('#btnVerifyOffline').addEventListener('click', () => { verifyOffline(); updateStorageInfo(); });
    $('#btnReloadUpdate').addEventListener('click', async () => { await flushSave(); if (state.mode === 'code') await WebWordStudio.flush(); if (swRegistration && swRegistration.waiting) swRegistration.waiting.postMessage({type: 'SKIP_WAITING'}); setTimeout(() => location.reload(), 300); });
    $('#btnDismissUpdate').addEventListener('click', () => $('#updateBanner').hidden = true);
    window.addEventListener('beforeunload', e => { if (state.dirty || state.saveError || WebWordStudio.dirty) { e.preventDefault(); e.returnValue = ''; } });
    document.addEventListener('visibilitychange', () => { if (document.visibilityState === 'hidden') { if (state.mode === 'document') flushSave(); else WebWordStudio.flush(); } });
    window.addEventListener('resize', debounce(() => { if (state.ui.mobileFlow) applyLayout(); else buildRuler(); updateTableBar(); }, 150));
  }

  function buildSelects() {
    FONT_LIST.forEach(f => { const o = document.createElement('option'); o.value = f; o.textContent = f; o.style.fontFamily = "'" + f + "', sans-serif"; fontFamilySel.appendChild(o); });
    FONT_SIZES.forEach(s => { const o = document.createElement('option'); o.value = s; o.textContent = s; fontSizeSel.appendChild(o); });
    STYLES.forEach(s => { const o = document.createElement('option'); o.value = s.id; o.textContent = s.name; styleSel.appendChild(o); });
    MARGIN_PRESETS.forEach(p => { const o = document.createElement('option'); o.value = p.id; o.textContent = p.name; marginsSel.appendChild(o); }); marginsSel.appendChild(new Option('Custom margins', 'custom'));
    orientationSel.appendChild(new Option('Portrait', 'portrait')); orientationSel.appendChild(new Option('Landscape', 'landscape'));
    PAGE_SIZES.forEach(s => sizeSel.appendChild(new Option(s.name, s.id))); sizeSel.appendChild(new Option('Custom size', 'custom'));
    LANGUAGES.forEach(([v, n]) => languageSel.appendChild(new Option(n, v)));
  }
  function init() {
    buildSelects(); bindEvents();
    WebWordStudio.init({toast, confirm: confirmDialog, dark: state.ui.dark});
    document.body.classList.toggle('mobile-flow', state.ui.mobileFlow);
    applyLayout(); setZoom(100); page.contentEditable = 'false'; setSaveStatus('loading');
    initStore().then(() => { page.contentEditable = state.readMode ? 'false' : 'true'; if (new URLSearchParams(location.search).get('workspace') === 'code') switchMode('code'); });
    setOnline(navigator.onLine); registerSW();
  }
  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init); else init();
})();

/* ============================================================
   WebWord — main application
   ============================================================ */
(function () {
  'use strict';

  /* ---------- helpers ---------- */
  var $ = function (s, r) { return (r || document).querySelector(s); };
  var $$ = function (s, r) { return Array.prototype.slice.call((r || document).querySelectorAll(s)); };
  function clamp(v, a, b) { return Math.max(a, Math.min(b, v)); }
  function debounce(fn, ms) { var t; return function () { var a = arguments, c = this; clearTimeout(t); t = setTimeout(function () { fn.apply(c, a); }, ms); }; }
  function stripExt(name) { return (name || '').replace(/\.[^.]+$/, ''); }
  function escapeHtml(s) { return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;'); }

  /* ---------- constants ---------- */
  var FONT_LIST = [
    'Arial', 'Calibri', 'Cambria', 'Candara', 'Comic Sans MS', 'Consolas', 'Courier New',
    'Garamond', 'Georgia', 'Helvetica', 'Impact', 'Lucida Console', 'Palatino Linotype',
    'Segoe UI', 'Tahoma', 'Times New Roman', 'Trebuchet MS', 'Verdana'
  ];
  var FONT_SIZES = [8, 9, 10, 10.5, 11, 12, 14, 16, 18, 20, 22, 24, 26, 28, 36, 48, 72];
  var STYLES = [
    { id: 'normal', name: 'Normal', tag: 'p' },
    { id: 'title', name: 'Title', tag: 'h1', size: '26pt', align: 'center' },
    { id: 'subtitle', name: 'Subtitle', tag: 'h2', size: '13pt', color: '#595959', align: 'center' },
    { id: 'h1', name: 'Heading 1', tag: 'h1' },
    { id: 'h2', name: 'Heading 2', tag: 'h2' },
    { id: 'h3', name: 'Heading 3', tag: 'h3' },
    { id: 'h4', name: 'Heading 4', tag: 'h4' }
  ];
  var PALETTE = [
    '#000000', '#444444', '#7f7f7f', '#bfbfbf', '#d9d9d9', '#f2f2f2', '#ffffff',
    '#c00000', '#ff0000', '#ffc000', '#ffff00', '#92d050', '#00b050', '#00b0f0', '#0070c0', '#002060', '#7030a0', '#e36c09',
    '#8b0000', '#a52a2a', '#ff8c00', '#9acd32', '#006400', '#008080', '#4682b4', '#00008b', '#4b0082', '#800080', '#ff00ff', '#d2691e',
    '#ffe4e1', '#fff5ee', '#fffacd', '#f0fff0', '#f0f8ff', '#f8f8ff', '#ffe4b5', '#f5f5dc', '#ffe4c4', '#ffdead'
  ];
  var HL_COLORS = ['#ffff00', '#00ff00', '#00ffff', '#ff00ff', '#0000ff', '#ff0000', '#008000', '#008080', '#800080', '#800000', '#808000', '#808080', '#c0c0c0', '#000000'];
  var SYMBOLS = ['–', '—', '‘', '’', '“', '”', '•', '·', '…', '†', '‡', '‰', '€', '£', '¥', '¢', '§', '¶', '©', '®', '™', '°', '±', '×', '÷', '≈', '≠', '≤', '≥', '∞', '√', '∑', '∏', '∫', 'π', 'µ', 'Ω', 'α', 'β', 'γ', 'δ', 'λ', 'θ', 'Δ', 'Σ', 'Φ', '→', '←', '↑', '↓', '↔', '⇒', '⇐', '½', '¼', '¾', '¹', '²', '³', '★', '☆'];
  var MARGIN_PRESETS = [
    { id: 'normal', name: 'Normal', l: 1, r: 1, t: 1, b: 1 },
    { id: 'narrow', name: 'Narrow', l: 0.5, r: 0.5, t: 0.5, b: 0.5 },
    { id: 'moderate', name: 'Moderate', l: 0.75, r: 0.75, t: 1, b: 1 },
    { id: 'wide', name: 'Wide', l: 2, r: 2, t: 1, b: 1 }
  ];
  var PAGE_SIZES = [
    { id: 'letter', name: 'Letter (8.5 × 11 in)', w: 8.5, h: 11 },
    { id: 'legal', name: 'Legal (8.5 × 14 in)', w: 8.5, h: 14 },
    { id: 'a4', name: 'A4 (210 × 297 mm)', w: 8.27, h: 11.69 },
    { id: 'a5', name: 'A5 (148 × 210 mm)', w: 5.83, h: 8.27 },
    { id: 'a3', name: 'A3 (297 × 420 mm)', w: 11.69, h: 16.54 },
    { id: 'tabloid', name: 'Tabloid (11 × 17 in)', w: 11, h: 17 },
    { id: 'executive', name: 'Executive (7.25 × 10.5 in)', w: 7.25, h: 10.5 }
  ];
  var LS_DOC = 'webword:doc';
  var LS_RECENT = 'webword:recent';

  /* ---------- elements ---------- */
  var page = $('#page');
  var sheet = $('#sheet');
  var zoomWrap = $('#zoomWrap');
  var editorArea = $('#editorArea');
  var ruler = $('#ruler');
  var rulerTicks = $('#rulerTicks');
  var rulerWrap = $('#rulerWrap');
  var markLeft = $('#markLeft'), markRight = $('#markRight'), markFirst = $('#markFirst');
  var backstage = $('#backstage');
  var miniBar = $('#miniBar');
  var tableBar = $('#tableBar');
  var toastEl = $('#toast');

  var docTitleInput = $('#docTitleInput');
  var saveStatusDot = $('#saveStatusDot');
  var saveStatusText = $('#saveStatusText');
  var fontFamilySel = $('#fontFamilySel');
  var fontSizeSel = $('#fontSizeSel');
  var styleSel = $('#styleSel');
  var marginsSel = $('#marginsSel');
  var orientationSel = $('#orientationSel');
  var sizeSel = $('#sizeSel');
  var indentLeftInput = $('#indentLeftInput');
  var indentRightInput = $('#indentRightInput');
  var spaceBeforeInput = $('#spaceBeforeInput');
  var spaceAfterInput = $('#spaceAfterInput');
  var zoomPercentInput = $('#zoomPercentInput');
  var zoomSlider = $('#zoomSlider');
  var sbZoomLabel = $('#sbZoomLabel');
  var offlineBanner = $('#offlineBanner');

  /* ---------- state ---------- */
  var state = {
    doc: { title: 'Untitled Document', pageWidthIn: 8.5, pageHeightIn: 11, marginL: 1, marginR: 1, marginT: 1, marginB: 1, pageColor: '#ffffff' },
    ui: { zoom: 100, autosave: true },
    readMode: false,
    speaking: false
  };
  var undoStack = [], redoStack = [], lastHtml = '', lastSavedHTML = '', pendingSel = null;
  var suppressInput = false, loading = false;
  var search = { query: '', caseSens: false, hits: [], index: -1 };
  var deferredPrompt = null;

  /* ============================================================
     selection / undo
     ============================================================ */
  function exec(cmd, val) {
    document.execCommand('styleWithCSS', false, true);
    if (val === undefined) return document.execCommand(cmd, false);
    return document.execCommand(cmd, false, val);
  }

  function getBlockElement() {
    var sel = getSelection();
    if (!sel.rangeCount) return page;
    var node = sel.anchorNode;
    if (!node) return page;
    var el = node.nodeType === 1 ? node : node.parentElement;
    while (el && el !== page) {
      if (/^(P|H1|H2|H3|H4|H5|H6|LI|TD|TH|BLOCKQUOTE|PRE|DIV)$/.test(el.tagName)) return el;
      el = el.parentElement;
    }
    return page;
  }

  function nodePath(node, root) {
    var path = [];
    var cur = node;
    while (cur && cur !== root) {
      var p = cur.parentNode;
      if (!p) break;
      path.unshift(Array.prototype.indexOf.call(p.childNodes, cur));
      cur = p;
    }
    return path;
  }
  function nodeFromPath(path, root) {
    var cur = root;
    for (var i = 0; i < path.length; i++) { cur = cur.childNodes[path[i]]; if (!cur) return null; }
    return cur;
  }
  function saveSelection() {
    var sel = getSelection();
    if (!sel.rangeCount) return null;
    var r = sel.getRangeAt(0);
    return {
      sc: nodePath(r.startContainer, page), so: r.startOffset,
      ec: nodePath(r.endContainer, page), eo: r.endOffset
    };
  }
  function restoreSelection(s) {
    if (!s) return;
    try {
      var sc = nodeFromPath(s.sc, page), ec = nodeFromPath(s.ec, page);
      if (!sc || !ec) return;
      var r = document.createRange();
      r.setStart(sc, s.so); r.setEnd(ec, s.eo);
      var sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
    } catch (e) { }
  }

  function pushUndoSnapshot(sel) {
    undoStack.push({ html: lastHtml, sel: sel || saveSelection() || {} });
    if (undoStack.length > 300) undoStack.shift();
    redoStack.length = 0;
  }
  function applySnapshot(s) {
    suppressInput = true;
    page.innerHTML = s.html;
    suppressInput = false;
    lastHtml = s.html;
    restoreSelection(s.sel);
    afterEdit();
  }
  function undo() {
    if (!undoStack.length) return;
    redoStack.push({ html: page.innerHTML, sel: saveSelection() });
    applySnapshot(undoStack.pop());
  }
  function redo() {
    if (!redoStack.length) return;
    undoStack.push({ html: page.innerHTML, sel: saveSelection() });
    applySnapshot(redoStack.pop());
  }

  /* mutate() wraps programmatic DOM edits: snapshots for undo, suppresses
     the automatic input handler, then refreshes UI + autosave. */
  function mutate(fn) {
    var sel = saveSelection();
    pushUndoSnapshot(sel);
    suppressInput = true;
    try { fn(); } finally { suppressInput = false; }
    lastHtml = page.innerHTML;
    afterEdit();
  }

  function afterEdit() {
    updateAll();
    scheduleAutosave();
  }

  /* ============================================================
     command dispatch
     ============================================================ */
  function applyFontSize(pt) {
    var sel = getSelection();
    if (!sel.rangeCount) return;
    if (sel.isCollapsed) {
      // set typing size approximately via execCommand
      var sizes7 = [8, 9, 10, 11, 12, 14, 18, 24, 36];
      var best = sizes7[2];
      sizes7.forEach(function (s) { if (Math.abs(s - pt) < Math.abs(best - pt)) best = s; });
      var idx = clamp(sizes7.indexOf(best) + 1, 1, 7);
      exec('fontSize', String(idx));
      return;
    }
    var range = sel.getRangeAt(0);
    mutate(function () {
      var span = document.createElement('span');
      span.style.fontSize = pt + 'pt';
      try { range.surroundContents(span); }
      catch (e) {
        var frag = range.extractContents();
        var sp = document.createElement('span'); sp.style.fontSize = pt + 'pt'; sp.appendChild(frag);
        range.insertNode(sp);
      }
    });
  }

  function applyFontFamily(fam) {
    exec('fontName', fam);
  }

  function currentFontSizePt() {
    var sel = getSelection();
    var el = sel && sel.anchorNode ? (sel.anchorNode.nodeType === 1 ? sel.anchorNode : sel.anchorNode.parentElement) : page;
    if (!el || !el.closest) return 11;
    var cs = getComputedStyle(el);
    var px = parseFloat(cs.fontSize) || 14.667;
    return px * 0.75;
  }

  function growShrinkFont(dir) {
    var cur = currentFontSizePt();
    var target = null;
    if (dir > 0) { for (var i = 0; i < FONT_SIZES.length; i++) { if (FONT_SIZES[i] > cur + 0.01) { target = FONT_SIZES[i]; break; } } if (!target) target = FONT_SIZES[FONT_SIZES.length - 1]; }
    else { for (var j = FONT_SIZES.length - 1; j >= 0; j--) { if (FONT_SIZES[j] < cur - 0.01) { target = FONT_SIZES[j]; break; } } if (!target) target = FONT_SIZES[0]; }
    applyFontSize(target);
  }

  function applyStyle(id) {
    var st = null;
    STYLES.forEach(function (s) { if (s.id === id) st = s; });
    if (!st) return;
    mutate(function () {
      exec('formatBlock', st.tag.toUpperCase());
      var block = getBlockElement();
      if (block && block !== page) {
        if (st.size) block.style.fontSize = st.size;
        if (st.align) block.style.textAlign = st.align;
        if (st.color) block.style.color = st.color;
      }
    });
  }

  function alignBlock(v) {
    exec('justify' + (v === 'left' ? 'Left' : v === 'center' ? 'Center' : v === 'right' ? 'Right' : 'Full'));
  }

  function changeCase(mode) {
    var sel = getSelection();
    if (!sel.rangeCount || sel.isCollapsed) return;
    var range = sel.getRangeAt(0);
    var text = range.toString();
    if (!text) return;
    var transformed = null;
    switch (mode) {
      case 'sentence':
        transformed = text.toLowerCase().replace(/(^\s*[a-z]|(?:[.!?]\s+)[a-z])/g, function (m) { return m.toUpperCase(); });
        break;
      case 'lower': transformed = text.toLowerCase(); break;
      case 'upper': transformed = text.toUpperCase(); break;
      case 'capitalize':
        transformed = text.toLowerCase().replace(/(^|\s|-|\()([a-z])/g, function (m, p1, p2) { return p1 + p2.toUpperCase(); });
        break;
      case 'toggle':
        transformed = text.split('').map(function (c) { var u = c.toUpperCase(); return c === u ? c.toLowerCase() : u; }).join('');
        break;
    }
    if (transformed != null && transformed !== text) {
      mutate(function () {
        range.deleteContents();
        range.insertNode(document.createTextNode(transformed));
      });
    }
  }

  function runCommand(cmd, value) {
    switch (cmd) {
      case 'undo': undo(); break;
      case 'redo': redo(); break;
      case 'bold': exec('bold'); break;
      case 'italic': exec('italic'); break;
      case 'underline': exec('underline'); break;
      case 'strike': exec('strikeThrough'); break;
      case 'subscript': exec('subscript'); break;
      case 'superscript': exec('superscript'); break;
      case 'alignLeft': alignBlock('left'); break;
      case 'alignCenter': alignBlock('center'); break;
      case 'alignRight': alignBlock('right'); break;
      case 'alignJustify': alignBlock('justify'); break;
      case 'listBullet': exec('insertUnorderedList'); break;
      case 'listNumbered': exec('insertOrderedList'); break;
      case 'outdent': outdent(); break;
      case 'indent': indent(); break;
      case 'clearFormat': exec('removeFormat'); break;
      case 'cut': exec('cut'); break;
      case 'copy': exec('copy'); break;
      case 'paste': document.execCommand('paste'); break;
      case 'selectAll': exec('selectAll'); break;
      case 'fontFamily': applyFontFamily(value); break;
      case 'fontSize': applyFontSize(parseFloat(value)); break;
      case 'growFont': growShrinkFont(1); break;
      case 'shrinkFont': growShrinkFont(-1); break;
      case 'style': applyStyle(value); break;
      case 'margins': applyMarginPreset(value); break;
      case 'orientation': setOrientation(value); break;
      case 'pageSize': setPageSize(value); break;
      case 'lineSpacing': setLineSpacing(value); break;
      case 'insertLink': openLinkModal(); break;
      case 'insertPageBreak': insertBlockNode(hr('page-break')); break;
      case 'insertHr': insertBlockNode(hr('')); break;
      case 'insertPicture': $('#imageInput').click(); break;
      case 'insertDate': mutate(function () { exec('insertText', new Date().toLocaleDateString(undefined, { year: 'numeric', month: 'long', day: 'numeric' })); }); break;
      case 'find': openFindReplace(false); break;
      case 'replace': openFindReplace(true); break;
      case 'wordCount': openWordCount(); break;
      case 'readAloud': readAloud(); break;
      case 'zoomIn': setZoom(state.ui.zoom + 10); break;
      case 'zoomOut': setZoom(state.ui.zoom - 10); break;
      case 'zoom100': setZoom(100); break;
      case 'zoomPercent': applyZoomPercent(value); break;
      case 'pageWidth': fitPageWidth(); break;
      case 'printView': setView('print'); break;
      case 'readMode': setView('read'); break;
      case 'toggleRuler': toggleRuler(); break;
      case 'save': saveDocument(); break;
      case 'saveAs': saveDocument(); break;
      case 'new': newDocument(); break;
      case 'open': $('#openInput').click(); break;
      case 'print': printDoc(); break;
      case 'exportDocx': exportDocxFile(); break;
      case 'exportPdf': printDoc(); break;
      case 'exportHtml': exportHtmlFile(); break;
      case 'exportTxt': exportTxtFile(); break;
      case 'selectAllEditable': exec('selectAll'); break;
    }
  }

  function hr(cls) {
    var h = document.createElement('hr');
    if (cls) h.className = cls;
    return h;
  }

  /* ============================================================
     lists & indentation
     ============================================================ */
  function closestLi(node) {
    var el = node && node.nodeType === 1 ? node : (node && node.parentElement);
    while (el && el !== page) { if (el.tagName === 'LI') return el; el = el.parentElement; }
    return null;
  }
  function inList() { return !!closestLi(getSelection().anchorNode); }

  function indent() {
    var sel = getSelection();
    var li = closestLi(sel.anchorNode);
    if (li) {
      mutate(function () { indentListItem(li); });
      return;
    }
    mutate(function () {
      var b = getBlockElement();
      if (b && b !== page) {
        var cur = parseFloat(b.style.marginLeft) || 0;
        b.style.marginLeft = (cur + 0.5) + 'in';
      }
    });
  }
  function outdent() {
    var sel = getSelection();
    var li = closestLi(sel.anchorNode);
    if (li) {
      mutate(function () { outdentListItem(li); });
      return;
    }
    mutate(function () {
      var b = getBlockElement();
      if (b && b !== page) {
        var cur = parseFloat(b.style.marginLeft) || 0;
        b.style.marginLeft = Math.max(0, cur - 0.5) ? Math.max(0, cur - 0.5) + 'in' : '';
      }
    });
  }
  function indentListItem(li) {
    var prev = li.previousElementSibling;
    if (!prev || prev.tagName !== 'LI') return;
    var list = prev.querySelector(':scope > ul, :scope > ol');
    if (!list) { list = document.createElement(prev.parentNode.tagName === 'OL' ? 'ol' : 'ul'); prev.appendChild(list); }
    list.appendChild(li);
  }
  function outdentListItem(li) {
    var parentList = li.parentNode;
    if (parentList && (parentList.tagName === 'UL' || parentList.tagName === 'OL')) {
      var gp = parentList.parentNode;
      if (gp && gp.tagName === 'LI') {
        gp.parentNode.insertBefore(li, gp.nextSibling);
        if (!parentList.children.length) parentList.remove();
      }
    }
  }
  function handleEnterInList() {
    var sel = getSelection();
    var li = closestLi(sel.anchorNode);
    if (!li) return false;
    mutate(function () {
      if (!li.textContent.replace(/\u200B/g, '').trim()) {
        // empty item -> outdent
        if (li.parentNode && li.parentNode.tagName === 'LI') { /* shouldn't happen */ }
        var parentList = li.parentNode;
        if (parentList && (parentList.tagName === 'UL' || parentList.tagName === 'OL')) {
          var gp = parentList.parentNode;
          if (gp && gp.tagName === 'LI') {
            gp.parentNode.insertBefore(li, gp.nextSibling);
            if (!parentList.children.length) parentList.remove();
          } else {
            // top-level empty item: replace list with paragraph
            var para = document.createElement('p'); para.innerHTML = '<br>';
            parentList.parentNode.insertBefore(para, parentList);
            parentList.remove();
            setCaretStart(para);
            return;
          }
        }
      } else {
        var range = getSelection().getRangeAt(0);
        var afterRange = range.cloneRange();
        afterRange.setStart(range.endContainer, range.endOffset);
        afterRange.selectNodeContents(li);
        afterRange.setStart(range.endContainer, range.endOffset);
        var frag = afterRange.extractContents();
        var newLi = document.createElement('li');
        if (frag.firstChild) newLi.appendChild(frag); else newLi.appendChild(document.createElement('br'));
        li.parentNode.insertBefore(newLi, li.nextSibling);
        setCaretStart(newLi);
      }
    });
    return true;
  }

  function setCaretStart(el) {
    var r = document.createRange();
    r.selectNodeContents(el); r.collapse(true);
    var sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
  }

  /* ============================================================
     tables
     ============================================================ */
  function activeCell() {
    var sel = getSelection();
    if (!sel.rangeCount) return null;
    var node = sel.anchorNode;
    var el = node ? (node.nodeType === 1 ? node : node.parentElement) : null;
    while (el && el !== page) { if (el.tagName === 'TD' || el.tagName === 'TH') return el; el = el.parentElement; }
    return null;
  }
  function activeTable() { var c = activeCell(); return c ? c.closest('table') : null; }

  function insertBlockNode(el) {
    mutate(function () {
      var block = getBlockElement();
      if (block && block !== page && block.parentNode) {
        block.parentNode.insertBefore(el, block.nextSibling);
      } else {
        page.appendChild(el);
      }
      var r = document.createRange();
      r.setStartAfter(el); r.collapse(true);
      var sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
    });
  }

  function insertTable(rows, cols) {
    var t = document.createElement('table');
    t.className = 'ms-table';
    t.style.width = '100%';
    for (var r = 0; r < rows; r++) {
      var tr = document.createElement('tr');
      for (var c = 0; c < cols; c++) {
        var td = document.createElement('td');
        td.innerHTML = '<p><br></p>';
        tr.appendChild(td);
      }
      t.appendChild(tr);
    }
    mutate(function () {
      var block = getBlockElement();
      if (block && block !== page && block.parentNode) block.parentNode.insertBefore(t, block.nextSibling);
      else page.appendChild(t);
      setCaretStart(t.querySelector('td'));
    });
    updateTableBar();
  }

  function tableOp(op) {
    var cell = activeCell();
    if (!cell) return;
    var tr = cell.parentElement, table = cell.closest('table');
    if (!table) return;
    mutate(function () {
      if (op === 'rowAbove' || op === 'rowBelow') {
        var newTr = document.createElement('tr');
        for (var i = 0; i < tr.children.length; i++) {
          var td = document.createElement('td'); td.innerHTML = '<p><br></p>';
          var cs = tr.children[i].getAttribute('colspan'); if (cs) td.setAttribute('colspan', cs);
          newTr.appendChild(td);
        }
        table.insertBefore(newTr, op === 'rowAbove' ? tr : tr.nextSibling);
        setCaretStart(newTr.querySelector('td'));
      } else if (op === 'colLeft' || op === 'colRight') {
        var idx = Math.max(0, Array.prototype.indexOf.call(tr.children, cell));
        var rows = Array.prototype.slice.call(table.children);
        rows.forEach(function (r) {
          if (r.tagName !== 'TR') return;
          var td = document.createElement('td'); td.innerHTML = '<p><br></p>';
          var cells = r.children;
          var at = Math.min(cells.length, op === 'colLeft' ? idx : idx + 1);
          if (at >= cells.length) r.appendChild(td); else r.insertBefore(td, cells[at]);
        });
      } else if (op === 'delRow') {
        if (table.children.length <= 1) table.remove();
        else tr.remove();
      } else if (op === 'delCol') {
        var i2 = Math.max(0, Array.prototype.indexOf.call(tr.children, cell));
        Array.prototype.slice.call(table.children).forEach(function (r) {
          if (r.tagName !== 'TR') return;
          if (r.children.length > 1 && r.children[i2]) r.children[i2].remove();
        });
      } else if (op === 'merge') {
        mergeCell(cell);
      } else if (op === 'split') {
        splitCell(cell);
      } else if (op === 'header') {
        var firstRow = table.children[0];
        if (!firstRow) return;
        Array.prototype.forEach.call(firstRow.children, function (c) {
          if (c.tagName === 'TH') { var t2 = document.createElement('td'); t2.innerHTML = c.innerHTML; c.replaceWith(t2); }
          else { var th = document.createElement('th'); th.innerHTML = c.innerHTML; c.replaceWith(th); }
        });
      } else if (op === 'delTable') {
        table.remove();
      }
    });
    updateTableBar();
  }

  function mergeCell(cell) {
    var tr = cell.parentElement;
    var next = cell.nextElementSibling;
    if (next && (next.tagName === 'TD' || next.tagName === 'TH')) {
      var span = (parseInt(cell.getAttribute('colspan') || '1', 10)) + (parseInt(next.getAttribute('colspan') || '1', 10));
      cell.setAttribute('colspan', span);
      cell.innerHTML = cell.innerHTML + (next.innerHTML && next.innerHTML !== '<p><br></p>' ? next.innerHTML : '');
      next.remove();
      return;
    }
    // merge down
    var rows = Array.prototype.slice.call(cell.closest('table').children);
    var ri = rows.indexOf(tr);
    if (ri >= 0 && rows[ri + 1]) {
      var idx = Array.prototype.indexOf.call(tr.children, cell);
      var below = rows[ri + 1].children[idx];
      if (below) {
        var rspan = (parseInt(cell.getAttribute('rowspan') || '1', 10)) + (parseInt(below.getAttribute('rowspan') || '1', 10));
        cell.setAttribute('rowspan', rspan);
        cell.innerHTML = cell.innerHTML + (below.innerHTML && below.innerHTML !== '<p><br></p>' ? below.innerHTML : '');
        below.remove();
      }
    }
  }
  function splitCell(cell) {
    var span = parseInt(cell.getAttribute('colspan') || '1', 10);
    if (span > 1) {
      cell.setAttribute('colspan', span - 1);
      var td = document.createElement('td'); td.innerHTML = '<p><br></p>';
      cell.parentNode.insertBefore(td, cell.nextSibling);
      return;
    }
    var rspan = parseInt(cell.getAttribute('rowspan') || '1', 10);
    if (rspan > 1) {
      cell.setAttribute('rowspan', rspan - 1);
      var tr = cell.parentElement;
      var rows = Array.prototype.slice.call(cell.closest('table').children);
      var ri = rows.indexOf(tr);
      if (rows[ri + 1]) {
        var idx = Array.prototype.indexOf.call(tr.children, cell);
        var td2 = document.createElement('td'); td2.innerHTML = '<p><br></p>';
        var target = rows[ri + 1];
        if (target.children[idx]) target.insertBefore(td2, target.children[idx]); else target.appendChild(td2);
      }
    }
  }

  function moveCell(dir) {
    var cell = activeCell();
    if (!cell) return;
    var table = cell.closest('table');
    var cells = Array.prototype.slice.call(table.querySelectorAll('td,th'));
    var idx = cells.indexOf(cell);
    var target = cells[idx + dir];
    if (dir === 1 && !target) {
      mutate(function () {
        var tr = document.createElement('tr');
        for (var i = 0; i < cell.parentElement.children.length; i++) {
          var td = document.createElement('td'); td.innerHTML = '<p><br></p>';
          tr.appendChild(td);
        }
        table.appendChild(tr);
        setCaretStart(tr.querySelector('td'));
      });
      return;
    }
    if (target) setCaretStart(target);
  }

  function updateTableBar() {
    var cell = activeCell();
    if (cell) {
      var r = cell.closest('table').getBoundingClientRect();
      tableBar.hidden = false;
      tableBar.style.left = Math.max(4, r.left) + 'px';
      tableBar.style.top = Math.max(4, r.top - 40) + 'px';
    } else {
      tableBar.hidden = true;
    }
  }

  /* ============================================================
     find & replace
     ============================================================ */
  function clearHighlights() {
    $$('.search-hit', page).forEach(function (s) {
      var t = document.createTextNode(s.textContent);
      s.replaceWith(t);
    });
    search.hits = [];
  }
  function findFirstRange(query, caseSens) {
    var walker = document.createTreeWalker(page, NodeFilter.SHOW_TEXT);
    var n, q = caseSens ? query : query.toLowerCase();
    while ((n = walker.nextNode())) {
      if (n.parentElement && n.parentElement.closest && n.parentElement.closest('.search-hit')) continue;
      var hay = caseSens ? n.nodeValue : n.nodeValue.toLowerCase();
      var i = hay.indexOf(q);
      if (i !== -1) {
        var r = document.createRange();
        r.setStart(n, i); r.setEnd(n, i + query.length);
        return r;
      }
    }
    return null;
  }
  function highlightAll(query, caseSens) {
    clearHighlights();
    if (!query) return 0;
    var guard = 0;
    while (guard++ < 5000) {
      var r = findFirstRange(query, caseSens);
      if (!r) break;
      var span = document.createElement('span');
      span.className = 'search-hit';
      try { r.surroundContents(span); } catch (e) { break; }
      search.hits.push(span);
    }
    return search.hits.length;
  }
  function navigateHit(index) {
    $$('.search-hit.current', page).forEach(function (s) { s.classList.remove('current'); });
    if (index < 0 || index >= search.hits.length) return;
    var h = search.hits[index];
    h.classList.add('current');
    try { h.scrollIntoView({ block: 'center' }); } catch (e) { }
  }

  function openFindReplace(showReplace) {
    $('#modalFind').hidden = false;
    $('#replaceRow').style.display = showReplace ? '' : 'none';
    $('#replaceInput').style.display = showReplace ? '' : 'none';
    $('#findInput').focus();
    $('#findInput').select();
  }
  function doFindNext() {
    var q = $('#findInput').value;
    var cs = $('#findCaseChk').checked;
    if (q !== search.query || cs !== search.caseSens) {
      search.query = q; search.caseSens = cs; search.index = -1;
      var n = highlightAll(q, cs);
      $('#findStatus').textContent = n ? n + ' result' + (n > 1 ? 's' : '') + ' found' : 'No results found';
      if (!n) { search.hits = []; return; }
    }
    if (!search.hits.length) { $('#findStatus').textContent = 'No results found'; return; }
    search.index = (search.index + 1) % search.hits.length;
    navigateHit(search.index);
    $('#findStatus').textContent = (search.index + 1) + ' of ' + search.hits.length;
  }
  function doReplaceOne() {
    var q = $('#findInput').value, cs = $('#findCaseChk').checked, rep = $('#replaceInput').value;
    if (q !== search.query || cs !== search.caseSens || !search.hits.length) { doFindNext(); if (!search.hits.length) return; }
    mutate(function () {
      var idx = search.index >= 0 ? search.index : 0;
      var span = search.hits[idx];
      if (!span) return;
      var t = document.createTextNode(rep);
      span.replaceWith(t);
      search.hits.splice(idx, 1);
      search.index = Math.min(idx, search.hits.length - 1);
    });
    navigateHit(search.index);
    $('#findStatus').textContent = search.hits.length ? (search.index + 1) + ' of ' + search.hits.length : 'No results found';
  }
  function doReplaceAll() {
    var q = $('#findInput').value, cs = $('#findCaseChk').checked, rep = $('#replaceInput').value;
    if (q === search.query && cs === search.caseSens && search.hits.length) { /* already highlighted */ }
    else { highlightAll(q, cs); search.query = q; search.caseSens = cs; }
    var count = search.hits.length;
    mutate(function () {
      while (search.hits.length) {
        var span = search.hits[0];
        span.replaceWith(document.createTextNode(rep));
        search.hits.shift();
      }
      search.index = -1;
    });
    $('#findStatus').textContent = 'Replaced ' + count + ' occurrence' + (count === 1 ? '' : 's');
  }

  /* ============================================================
     insert helpers
     ============================================================ */
  function insertInlineNode(el) {
    mutate(function () {
      var sel = getSelection();
      if (!sel.rangeCount) { page.appendChild(el); return; }
      var range = sel.getRangeAt(0);
      range.deleteContents();
      range.insertNode(el);
      range.setStartAfter(el); range.collapse(true);
      sel.removeAllRanges(); sel.addRange(range);
    });
  }

  function openLinkModal() {
    var sel = getSelection();
    var text = sel && !sel.isCollapsed ? sel.toString() : '';
    $('#linkUrlInput').value = /^https?:\/\//.test(text) ? text : '';
    $('#modalLink').hidden = false;
    $('#linkUrlInput').focus();
  }
  function insertLink() {
    var url = $('#linkUrlInput').value.trim();
    if (!url) { $('#modalLink').hidden = true; return; }
    if (!/^[a-z]+:\/\//i.test(url)) url = 'https://' + url;
    var sel = getSelection();
    if (!sel.rangeCount) return;
    var label = sel.isCollapsed ? url : sel.toString();
    mutate(function () {
      var a = document.createElement('a');
      a.href = url;
      a.textContent = label;
      var range = getSelection().getRangeAt(0);
      if (range.collapsed) { range.insertNode(a); range.setStartAfter(a); range.collapse(true); getSelection().removeAllRanges(); getSelection().addRange(range); }
      else {
        range.deleteContents();
        range.insertNode(a);
        range.setStartAfter(a); range.collapse(true);
        getSelection().removeAllRanges(); getSelection().addRange(range);
      }
    });
    $('#modalLink').hidden = true;
  }

  function handleImageFile(file) {
    if (!file || !file.type.indexOf || file.type.indexOf('image/') !== 0) { toast('That file is not an image'); return; }
    var reader = new FileReader();
    reader.onload = function () {
      var img = new Image();
      img.onload = function () {
        var scale = Math.min(1, 1200 / Math.max(img.width, img.height));
        var w = Math.max(1, Math.round(img.width * scale)), h = Math.max(1, Math.round(img.height * scale));
        var c = document.createElement('canvas'); c.width = w; c.height = h;
        c.getContext('2d').drawImage(img, 0, 0, w, h);
        var dataUrl = c.toDataURL('image/jpeg', 0.85);
        var el = document.createElement('img');
        el.src = dataUrl;
        el.style.maxWidth = '100%';
        insertInlineNode(el);
        toast('Picture inserted');
      };
      img.src = reader.result;
    };
    reader.readAsDataURL(file);
  }

  /* ============================================================
     page setup
     ============================================================ */
  function applyLayout() {
    var m = state.doc;
    var pw = m.pageWidthIn * 96, ph = m.pageHeightIn * 96;
    sheet.style.width = pw + 'px';
    page.style.minHeight = ph + 'px';
    page.style.padding = (m.marginT * 96) + 'px ' + (m.marginR * 96) + 'px ' + (m.marginB * 96) + 'px ' + (m.marginL * 96) + 'px';
    page.style.background = m.pageColor || '#ffffff';
    buildRuler();
    syncMarginsSelects();
    updatePageInfo();
  }
  function applyMarginPreset(id) {
    MARGIN_PRESETS.forEach(function (p) {
      if (p.id === id) { state.doc.marginL = p.l; state.doc.marginR = p.r; state.doc.marginT = p.t; state.doc.marginB = p.b; }
    });
    applyLayout(); saveMetaNow();
  }
  function setOrientation(v) {
    var landscape = v === 'landscape';
    var isLand = state.doc.pageWidthIn > state.doc.pageHeightIn;
    if (landscape !== isLand) {
      var t = state.doc.pageWidthIn; state.doc.pageWidthIn = state.doc.pageHeightIn; state.doc.pageHeightIn = t;
    }
    applyLayout(); saveMetaNow();
  }
  function setPageSize(id) {
    PAGE_SIZES.forEach(function (s) {
      if (s.id === id) {
        var landscape = state.doc.pageWidthIn > state.doc.pageHeightIn;
        state.doc.pageWidthIn = landscape ? s.h : s.w;
        state.doc.pageHeightIn = landscape ? s.w : s.h;
      }
    });
    applyLayout(); saveMetaNow();
  }
  function syncMarginsSelects() {
    var m = state.doc;
    var preset = 'custom';
    MARGIN_PRESETS.forEach(function (p) {
      if (Math.abs(p.l - m.marginL) < 0.01 && Math.abs(p.r - m.marginR) < 0.01 && Math.abs(p.t - m.marginT) < 0.01 && Math.abs(p.b - m.marginB) < 0.01) preset = p.id;
    });
    marginsSel.value = preset;
    orientationSel.value = m.pageWidthIn > m.pageHeightIn ? 'landscape' : 'portrait';
    var sz = 'custom';
    PAGE_SIZES.forEach(function (s) {
      if (Math.abs(s.w - Math.min(m.pageWidthIn, m.pageHeightIn)) < 0.02 && Math.abs(s.h - Math.max(m.pageWidthIn, m.pageHeightIn)) < 0.02) sz = s.id;
    });
    sizeSel.value = sz;
  }
  function setLineSpacing(v) {
    mutate(function () {
      var b = getBlockElement();
      if (b && b !== page) b.style.lineHeight = v;
    });
  }

  /* ============================================================
     ruler
     ============================================================ */
  function buildRuler() {
    var z = state.ui.zoom / 100;
    var pw = state.doc.pageWidthIn * 96;
    ruler.style.width = (pw * z) + 'px';
    rulerTicks.innerHTML = '';
    var inchPx = 96 * z;
    var minor = inchPx / 8;
    var inches = Math.ceil(state.doc.pageWidthIn);
    for (var i = 0; i <= inches * 8; i++) {
      var x = i * minor;
      if (x > pw * z + 1) break;
      var t = document.createElement('div');
      if (i % 8 === 0) {
        t.className = 'tick major';
        if (i > 0) {
          var lbl = document.createElement('div');
          lbl.className = 'tick-label';
          lbl.style.left = x + 'px';
          lbl.textContent = i / 8;
          rulerTicks.appendChild(lbl);
        }
      } else {
        t.className = 'tick minor';
      }
      t.style.left = x + 'px';
      rulerTicks.appendChild(t);
    }
    positionMarkers();
  }
  function firstLinePx() {
    var b = getBlockElement();
    if (b && b !== page) {
      var cs = getComputedStyle(b);
      var ti = parseFloat(cs.textIndent);
      if (ti) return ti;
    }
    return 0;
  }
  function positionMarkers() {
    var z = state.ui.zoom / 100;
    var m = state.doc;
    markLeft.style.left = (m.marginL * 96 * z) + 'px';
    markRight.style.left = ((m.pageWidthIn - m.marginR) * 96 * z) + 'px';
    markFirst.style.left = (m.marginL * 96 * z + firstLinePx() * z) + 'px';
  }
  function setupMarker(marker, type) {
    marker.addEventListener('pointerdown', function (e) {
      e.preventDefault();
      try { marker.setPointerCapture(e.pointerId); } catch (err) { }
      var startX = e.clientX;
      var z = state.ui.zoom / 100;
      if (type === 'first') pushUndoSnapshot(saveSelection());
      function move(ev) {
        var dx = (ev.clientX - startX) / (96 * z);
        if (type === 'left') {
          state.doc.marginL = clamp(state.doc.marginL + dx, 0, state.doc.pageWidthIn - state.doc.marginR - 0.5);
          applyLayout();
        } else if (type === 'right') {
          state.doc.marginR = clamp(state.doc.marginR - dx, 0, state.doc.pageWidthIn - state.doc.marginL - 0.5);
          applyLayout();
        } else if (type === 'first') {
          var b = getBlockElement();
          if (b && b !== page) {
            var cur = parseFloat(b.style.textIndent) || 0;
            b.style.textIndent = (cur + dx) + 'in';
          }
          positionMarkers();
        }
      }
      function up() {
        marker.removeEventListener('pointermove', move);
        if (type === 'first') { lastHtml = page.innerHTML; afterEdit(); }
        else saveMetaNow();
      }
      marker.addEventListener('pointermove', move);
      marker.addEventListener('pointerup', up, { once: true });
      marker.addEventListener('pointercancel', up, { once: true });
    });
  }

  /* ============================================================
     zoom & view
     ============================================================ */
  function setZoom(z) {
    state.ui.zoom = clamp(Math.round(z), 25, 400);
    zoomWrap.style.zoom = (state.ui.zoom / 100);
    zoomPercentInput.value = state.ui.zoom + '%';
    sbZoomLabel.textContent = state.ui.zoom + '%';
    zoomSlider.value = state.ui.zoom;
    buildRuler();
  }
  function applyZoomPercent(v) {
    var n = parseFloat(String(v).replace('%', ''));
    if (isNaN(n)) { zoomPercentInput.value = state.ui.zoom + '%'; return; }
    setZoom(n);
  }
  function fitPageWidth() {
    var avail = editorArea.clientWidth - 56;
    var sheetW = state.doc.pageWidthIn * 96;
    setZoom(clamp(avail / sheetW * 100, 25, 400));
  }
  function setView(v) {
    state.readMode = v === 'read';
    document.body.classList.toggle('read-mode', state.readMode);
    $('#btnReadMode').classList.toggle('active-view', state.readMode);
    $('#btnPrintLayout').classList.toggle('active-view', !state.readMode);
    $('#sbReadMode').classList.toggle('active', state.readMode);
    $('#sbPrintLayout').classList.toggle('active', !state.readMode);
    if (state.readMode) { setZoom(100); }
  }
  function toggleRuler() {
    var on = document.body.classList.toggle('no-ruler');
    $('#btnToggleRuler').classList.toggle('active-view', !on);
    try { localStorage.setItem('webword:ruler', on ? '0' : '1'); } catch (e) { }
  }

  /* ============================================================
     UI updates
     ============================================================ */
  function setSaveStatus(mode) {
    if (mode === 'saving') { saveStatusDot.className = 'dot'; saveStatusText.textContent = 'Saving…'; }
    else { saveStatusDot.className = 'dot saved'; saveStatusText.textContent = 'Saved'; }
  }

  function updateToolbarState() {
    var fam = detectFont();
    if (fam) {
      if (FONT_LIST.indexOf(fam) === -1) {
        var o = document.createElement('option'); o.value = fam; o.textContent = fam; fontFamilySel.appendChild(o);
      }
      fontFamilySel.value = fam;
    }
    var pt = Math.round(currentFontSizePt() * 10) / 10;
    if (FONT_SIZES.indexOf(pt) === -1) {
      var o2 = document.createElement('option'); o2.value = pt; o2.textContent = pt; fontSizeSel.appendChild(o2);
    }
    fontSizeSel.value = String(pt);

    var block = getBlockElement();
    var tag = block.tagName;
    var styleId = 'normal';
    if (tag === 'H1') styleId = 'h1';
    else if (tag === 'H2') styleId = 'h2';
    else if (tag === 'H3') styleId = 'h3';
    else if (tag === 'H4') styleId = 'h4';
    styleSel.value = styleId;

    try {
      setActive('bold', document.queryCommandState('bold'));
      setActive('italic', document.queryCommandState('italic'));
      setActive('underline', document.queryCommandState('underline'));
      setActive('strike', document.queryCommandState('strikeThrough'));
      setActive('subscript', document.queryCommandState('subscript'));
      setActive('superscript', document.queryCommandState('superscript'));
      setActive('listBullet', document.queryCommandState('insertUnorderedList'));
      setActive('listNumbered', document.queryCommandState('insertOrderedList'));
      setActive('alignLeft', document.queryCommandState('justifyLeft'));
      setActive('alignCenter', document.queryCommandState('justifyCenter'));
      setActive('alignRight', document.queryCommandState('justifyRight'));
      setActive('alignJustify', document.queryCommandState('justifyFull'));
    } catch (e) { }

    // paragraph numeric fields
    var cs = block !== page ? getComputedStyle(block) : getComputedStyle(page);
    indentLeftInput.value = (parseFloat(cs.marginLeft) / 96).toFixed(2).replace(/\.?0+$/, '');
    indentRightInput.value = (parseFloat(cs.marginRight) / 96).toFixed(2).replace(/\.?0+$/, '');
    spaceBeforeInput.value = Math.round(parseFloat(cs.marginTop) * 0.75);
    spaceAfterInput.value = Math.round(parseFloat(cs.marginBottom) * 0.75);

    updateUndoButtons();
    positionMarkers();
    updateTableBar();
  }
  function setActive(cmd, on) {
    $$('[data-cmd="' + cmd + '"]').forEach(function (b) { b.classList.toggle('pressed', !!on); });
  }
  function detectFont() {
    var sel = getSelection();
    if (!sel.rangeCount) return '';
    var node = sel.anchorNode;
    if (!node) return '';
    var el = node.nodeType === 1 ? node : node.parentElement;
    if (!el || !el.closest) return '';
    if (el === page || !page.contains(el)) return getComputedStyle(page).fontFamily.split(',')[0].trim().replace(/^["']|["']$/g, '');
    var cs = getComputedStyle(el);
    return (cs.fontFamily || '').split(',')[0].trim().replace(/^["']|["']$/g, '');
  }
  function updateUndoButtons() {
    $('#btnUndoTop').disabled = !undoStack.length;
    $('#btnRedoTop').disabled = !redoStack.length;
    $('#btnUndoTop').style.opacity = undoStack.length ? 1 : 0.45;
    $('#btnRedoTop').style.opacity = redoStack.length ? 1 : 0.45;
  }

  function getCounts() {
    var text = page.innerText || '';
    var words = (text.trim().match(/\S+/g) || []).length;
    var chars = text.replace(/\s/g, '').length;
    var charsSp = text.length;
    var paras = page.querySelectorAll('p,li,h1,h2,h3,h4,h5,h6').length;
    var lines = text.split(/\n/).length;
    return { words: words, chars: chars, charsSp: charsSp, paras: paras, lines: lines };
  }
  function pageCount() {
    var ph = state.doc.pageHeightIn * 96;
    return Math.max(1, Math.round(page.offsetHeight / ph));
  }
  function updateCounts() {
    var c = getCounts();
    $('#sbWordCount').textContent = c.words + ' word' + (c.words === 1 ? '' : 's');
    $('#infoWords').textContent = c.words;
    $('#infoChars').textContent = c.chars;
    $('#infoPages').textContent = pageCount();
    $('#wcWords').textContent = c.words;
    $('#wcChars').textContent = c.chars;
    $('#wcCharsSp').textContent = c.charsSp;
    $('#wcParas').textContent = c.paras;
    $('#wcLines').textContent = c.lines;
    $('#wcPages').textContent = pageCount();
  }
  function updatePageInfo() {
    $('#sbPageInfo').textContent = 'Page 1 of ' + pageCount();
    $('#infoSize').textContent = sizeSel.options[sizeSel.selectedIndex] ? sizeSel.options[sizeSel.selectedIndex].text.split('(')[0].trim() : 'Letter';
    updateCounts();
  }
  function updateAll() {
    updateToolbarState();
    updateCounts();
  }

  /* ============================================================
     autosave / storage / recents
     ============================================================ */
  function cleanHtmlForSave() {
    var clone = page.cloneNode(true);
    $$('.search-hit', clone).forEach(function (s) { s.replaceWith(document.createTextNode(s.textContent)); });
    return clone.innerHTML;
  }
  var saveTimer = null;
  function scheduleAutosave() {
    if (!state.ui.autosave) return;
    setSaveStatus('saving');
    clearTimeout(saveTimer);
    saveTimer = setTimeout(doAutosave, 1000);
  }
  function doAutosave() {
    if (!state.ui.autosave) { setSaveStatus('saved'); return; }
    var html = cleanHtmlForSave();
    var data = { title: state.doc.title, html: html, meta: state.doc, updatedAt: Date.now() };
    try { localStorage.setItem(LS_DOC, JSON.stringify(data)); } catch (e) { }
    lastSavedHTML = html;
    updateRecentEntry(data);
    setSaveStatus('saved');
  }
  function saveMetaNow() {
    var html = cleanHtmlForSave();
    var data = { title: state.doc.title, html: html, meta: state.doc, updatedAt: Date.now() };
    try { localStorage.setItem(LS_DOC, JSON.stringify(data)); } catch (e) { }
    lastSavedHTML = html;
    updateRecentEntry(data);
    setSaveStatus('saved');
  }
  function isDirty() {
    return cleanHtmlForSave() !== lastSavedHTML;
  }
  function getRecent() {
    try { return JSON.parse(localStorage.getItem(LS_RECENT) || '[]'); } catch (e) { return []; }
  }
  function updateRecentEntry(data) {
    var list = getRecent().filter(function (r) { return r.title !== data.title; });
    list.unshift({ title: data.title, updatedAt: data.updatedAt });
    list = list.slice(0, 20);
    try { localStorage.setItem(LS_RECENT, JSON.stringify(list)); } catch (e) { }
    renderRecent();
  }
  function renderRecent() {
    var list = getRecent();
    var box = $('#recentList');
    if (!list.length) { box.innerHTML = '<p class="bs-hint">No recent documents yet.</p>'; return; }
    box.innerHTML = '';
    list.forEach(function (r) {
      var div = document.createElement('button');
      div.className = 'recent-item';
      var nm = document.createElement('span'); nm.className = 'r-name'; nm.textContent = r.title;
      var dt = document.createElement('span'); dt.className = 'r-date'; dt.textContent = new Date(r.updatedAt).toLocaleString();
      var del = document.createElement('span'); del.className = 'r-del'; del.textContent = '✕';
      del.title = 'Remove';
      del.addEventListener('click', function (e) {
        e.stopPropagation();
        var l = getRecent().filter(function (x) { return x.title !== r.title; });
        try { localStorage.setItem(LS_RECENT, JSON.stringify(l)); } catch (err) { }
        renderRecent();
      });
      div.appendChild(nm); div.appendChild(dt); div.appendChild(del);
      div.addEventListener('click', function () { openRecent(r.title); });
      box.appendChild(div);
    });
  }
  function openRecent(title) {
    var data = null;
    try { data = JSON.parse(localStorage.getItem(LS_DOC) || 'null'); } catch (e) { }
    if (!data) { toast('Could not load that document'); return; }
    loadDocData(data);
    closeBackstage();
    toast('Opened ' + title);
  }

  function loadDocData(data) {
    loading = true;
    page.innerHTML = data.html || '<p><br></p>';
    lastHtml = page.innerHTML;
    lastSavedHTML = page.innerHTML;
    undoStack.length = 0; redoStack.length = 0;
    if (data.meta) Object.assign(state.doc, data.meta);
    state.doc.title = data.title || 'Untitled Document';
    docTitleInput.value = state.doc.title;
    document.title = state.doc.title + ' — WebWord';
    loading = false;
    applyLayout();
    updateAll();
    setSaveStatus('saved');
  }

  /* ============================================================
     save / open / export
     ============================================================ */
  function downloadBlob(blob, name) {
    var url = URL.createObjectURL(blob);
    var a = document.createElement('a');
    a.href = url; a.download = name;
    document.body.appendChild(a);
    a.click();
    setTimeout(function () { URL.revokeObjectURL(url); a.remove(); }, 4000);
  }
  function docFileName() {
    return stripExt(state.doc.title || 'Untitled Document').replace(/[\\/:*?"<>|]/g, '_');
  }
  function exportDocxFile() {
    clearHighlights();
    return WebWordDocx.buildDocxBlob(page, state.doc).then(function (blob) {
      downloadBlob(blob, docFileName() + '.docx');
      lastSavedHTML = cleanHtmlForSave();
      setSaveStatus('saved');
      toast('Saved as ' + docFileName() + '.docx');
    }).catch(function (err) {
      console.error(err);
      toast('Save failed: ' + (err && err.message ? err.message : err));
    });
  }
  function saveDocument() {
    exportDocxFile();
  }
  function exportHtmlFile() {
    clearHighlights();
    var m = state.doc;
    var css = 'body{margin:0;background:#e9e7e4;padding:24px} .page{max-width:' + m.pageWidthIn + 'in;min-height:' + m.pageHeightIn + 'in;margin:0 auto;background:#fff;padding:' + m.marginT + 'in ' + m.marginR + 'in ' + m.marginB + 'in ' + m.marginL + 'in;box-shadow:0 2px 10px rgba(0,0,0,.22);font-family:Calibri,Segoe UI,Arial;font-size:11pt;line-height:1.15;color:#000;box-sizing:border-box} .page h1{color:#2f5496} .page img{max-width:100%} .ms-table{border-collapse:collapse;width:100%} .ms-table td,.ms-table th{border:1px solid #a6a6a6;padding:3pt 6pt}';
    var html = '<!DOCTYPE html>\n<html><head><meta charset="UTF-8"><title>' + escapeHtml(state.doc.title) + '</title><style>' + css + '</style></head><body><div class="page">' + page.innerHTML + '</div></body></html>';
    var blob = new Blob([html], { type: 'text/html' });
    downloadBlob(blob, docFileName() + '.html');
    toast('Exported as HTML');
  }
  function exportTxtFile() {
    var blob = new Blob([page.innerText], { type: 'text/plain' });
    downloadBlob(blob, docFileName() + '.txt');
    toast('Exported as text');
  }
  function printDoc() {
    var m = state.doc;
    var st = document.createElement('style');
    st.id = 'printSetup';
    st.textContent = '@page{size:' + m.pageWidthIn + 'in ' + m.pageHeightIn + 'in;margin:' + m.marginT + 'in ' + m.marginR + 'in ' + m.marginB + 'in ' + m.marginL + 'in;}';
    document.head.appendChild(st);
    window.print();
    setTimeout(function () { if (st.parentNode) st.parentNode.removeChild(st); }, 1500);
  }

  var confirmCallback = null;
  function confirmDialog(msg, onOk) {
    confirmCallback = onOk;
    $('#confirmMsg').textContent = msg;
    $('#modalConfirm').hidden = false;
  }
  function newDocument() {
    if (isDirty() && page.textContent.trim()) {
      confirmDialog('Start a new document? Your current document will be cleared (it may not be saved).', doNewDocument);
      return;
    }
    doNewDocument();
  }
  function doNewDocument() {
    loading = true;
    page.innerHTML = '<p><br></p>';
    lastHtml = page.innerHTML;
    lastSavedHTML = page.innerHTML;
    undoStack.length = 0; redoStack.length = 0;
    state.doc = { title: 'Untitled Document', pageWidthIn: 8.5, pageHeightIn: 11, marginL: 1, marginR: 1, marginT: 1, marginB: 1, pageColor: '#ffffff' };
    docTitleInput.value = state.doc.title;
    document.title = 'WebWord — Word Processor';
    loading = false;
    applyLayout();
    updateAll();
    setSaveStatus('saved');
    closeBackstage();
    toast('New document');
  }

  function openFile(file) {
    if (!file) return;
    var name = file.name || '';
    var ext = (name.split('.').pop() || '').toLowerCase();
    if (ext === 'doc') { toast('Legacy .doc is not supported — please open a .docx file.'); return; }
    if (ext === 'docx') {
      WebWordDocx.docxToHtml(file).then(function (res) {
        loadDocData({ html: res.html, meta: res.meta, title: stripExt(name) });
        closeBackstage();
        toast('Opened ' + name);
      }).catch(function (err) {
        console.error(err);
        toast('Could not open file: ' + (err && err.message ? err.message : err));
      });
    } else if (ext === 'html' || ext === 'htm') {
      file.text().then(function (text) {
        var doc = new DOMParser().parseFromString(text, 'text/html');
        var body = doc.body ? doc.body.innerHTML : escapeHtml(text);
        loadDocData({ html: body, meta: null, title: stripExt(name) });
        closeBackstage();
        toast('Opened ' + name);
      });
    } else {
      file.text().then(function (text) {
        var html = text.split(/\r?\n/).map(function (l) { return '<p>' + (l ? escapeHtml(l) : '<br>') + '</p>'; }).join('');
        loadDocData({ html: html, meta: null, title: stripExt(name) });
        closeBackstage();
        toast('Opened ' + name);
      });
    }
  }

  /* ============================================================
     paste sanitizer
     ============================================================ */
  function sanitizePasteHtml(html) {
    var doc = new DOMParser().parseFromString(html, 'text/html');
    $$('script,style,iframe,object,embed,link,meta,title,head', doc).forEach(function (el) { el.remove(); });
    $$('*', doc).forEach(function (el) {
      var tag = el.tagName.toLowerCase();
      Array.prototype.forEach.call(el.attributes, function (attr) {
        var nm = attr.name.toLowerCase();
        if (nm.indexOf('on') === 0) { el.removeAttribute(attr.name); return; }
        if (nm === 'style') {
          var safe = (attr.value.match(/(?:color|font-size|font-family|font-weight|font-style|text-decoration|text-align|background-color|line-height|margin-left|margin-right|text-indent|margin-top|margin-bottom)\s*:[^;"']+/g) || []).join(';');
          if (safe) el.setAttribute('style', safe); else el.removeAttribute('style');
          return;
        }
        if (nm === 'class' || nm === 'id') { el.removeAttribute(attr.name); return; }
        var keep = (tag === 'a' && nm === 'href') || (tag === 'img' && ['src', 'width', 'height', 'alt'].indexOf(nm) !== -1) || ((tag === 'td' || tag === 'th') && ['colspan', 'rowspan'].indexOf(nm) !== -1) || (tag === 'table' && nm === 'width');
        if (!keep) el.removeAttribute(attr.name);
      });
    });
    return doc.body.innerHTML;
  }

  /* ============================================================
     read aloud
     ============================================================ */
  function readAloud() {
    if (!('speechSynthesis' in window)) { toast('Read aloud is not supported in this browser'); return; }
    if (state.speaking) { speechSynthesis.cancel(); state.speaking = false; toast('Stopped reading'); return; }
    var text = page.innerText.trim();
    if (!text) { toast('Nothing to read'); return; }
    var u = new SpeechSynthesisUtterance(text);
    u.lang = 'en-US'; u.rate = 1;
    u.onend = function () { state.speaking = false; };
    u.onerror = function () { state.speaking = false; };
    speechSynthesis.speak(u);
    state.speaking = true;
    toast('Reading aloud… (click again to stop)');
  }

  /* ============================================================
     popovers / modals
     ============================================================ */
  function closeAllPopovers() {
    $$('.popover').forEach(function (p) { p.hidden = true; });
  }
  function togglePopover(id, anchor) {
    var pop = document.getElementById(id);
    var wasOpen = !pop.hidden;
    closeAllPopovers();
    if (!wasOpen) {
      pop.hidden = false;
      var r = anchor.getBoundingClientRect();
      pop.style.left = clamp(r.left, 4, window.innerWidth - pop.offsetWidth - 8) + 'px';
      pop.style.top = (r.bottom + 6) + 'px';
    }
  }

  function buildSwatches(gridEl, colors, handler, includeNone) {
    gridEl.innerHTML = '';
    if (includeNone) {
      var noneBtn = document.createElement('button');
      noneBtn.className = 'swatch none';
      noneBtn.title = 'No color';
      noneBtn.addEventListener('click', function () { handler('transparent'); closeAllPopovers(); });
      gridEl.appendChild(noneBtn);
    }
    colors.forEach(function (c) {
      var b = document.createElement('button');
      b.className = 'swatch';
      b.style.background = c;
      b.title = c;
      b.addEventListener('click', function () { handler(c); closeAllPopovers(); });
      gridEl.appendChild(b);
    });
  }

  function showModal(id) { $('#' + id).hidden = false; }
  function hideModal(id) { $('#' + id).hidden = true; }
  function openWordCount() { updateCounts(); showModal('modalWordCount'); }

  var toastTimer = null;
  function toast(msg) {
    toastEl.textContent = msg;
    toastEl.hidden = false;
    clearTimeout(toastTimer);
    toastTimer = setTimeout(function () { toastEl.hidden = true; }, 2600);
  }

  /* ============================================================
     backstage (File menu)
     ============================================================ */
  function openBackstage(panel) {
    backstage.hidden = false;
    $$('.bs-nav').forEach(function (b) { b.classList.toggle('active', b.getAttribute('data-bs') === panel); });
    $$('.bs-panel').forEach(function (p) { p.classList.toggle('active', p.getAttribute('data-bs-panel') === panel); });
    renderRecent();
    var c = getCounts();
    $('#infoName').textContent = state.doc.title;
    $('#infoWords').textContent = c.words;
    $('#infoChars').textContent = c.chars;
    $('#infoPages').textContent = pageCount();
    $('#infoOffline').textContent = navigator.onLine ? 'Ready — works fully offline' : 'Offline — saving locally on this device';
  }
  function closeBackstage() {
    backstage.hidden = true;
    $$('.tab').forEach(function (t) { t.classList.remove('file-active'); });
  }

  /* ============================================================
     events
     ============================================================ */
  function bindEvents() {
    /* tab bar */
    $$('.tab').forEach(function (tab) {
      tab.addEventListener('click', function () {
        var name = tab.getAttribute('data-tab');
        if (name === 'file') {
          if (!backstage.hidden) { closeBackstage(); return; }
          openBackstage('new');
          tab.classList.add('file-active');
          return;
        }
        closeBackstage();
        $$('.tab').forEach(function (t) { t.classList.toggle('active', t === tab); });
        $$('.ribbon-panel').forEach(function (p) { p.classList.toggle('active', p.id === 'panel-' + name); });
      });
    });

    /* backstage */
    $$('.bs-nav').forEach(function (b) {
      b.addEventListener('click', function () { openBackstage(b.getAttribute('data-bs')); });
    });
    $('#bsClose').addEventListener('click', closeBackstage);
    $('#btnNewBlank').addEventListener('click', newDocument);
    $('#btnBrowse').addEventListener('click', function () { $('#openInput').click(); });

    /* command buttons */
    document.addEventListener('click', function (e) {
      var cmdEl = e.target.closest ? e.target.closest('[data-cmd]') : null;
      if (cmdEl && cmdEl.tagName !== 'SELECT' && cmdEl.tagName !== 'INPUT') {
        runCommand(cmdEl.getAttribute('data-cmd'), cmdEl.getAttribute('data-value'));
        return;
      }
      var popEl = e.target.closest ? e.target.closest('[data-pop]') : null;
      if (popEl) { togglePopover(popEl.getAttribute('data-pop'), popEl); return; }
      if (!e.target.closest('.popover') && !e.target.closest('[data-pop]')) closeAllPopovers();
    });

    /* select-driven commands */
    [['fontFamilySel', 'fontFamily'], ['fontSizeSel', 'fontSize'], ['styleSel', 'style'], ['marginsSel', 'margins'], ['orientationSel', 'orientation'], ['sizeSel', 'pageSize']].forEach(function (pair) {
      $('#' + pair[0]).addEventListener('change', function (e) { runCommand(pair[1], e.target.value); });
    });

    /* paragraph numeric fields */
    indentLeftInput.addEventListener('change', function () {
      mutate(function () {
        var b = getBlockElement();
        if (b && b !== page) b.style.marginLeft = clamp(parseFloat(indentLeftInput.value) || 0, 0, 6) + 'in';
      });
    });
    indentRightInput.addEventListener('change', function () {
      mutate(function () {
        var b = getBlockElement();
        if (b && b !== page) b.style.marginRight = clamp(parseFloat(indentRightInput.value) || 0, 0, 6) + 'in';
      });
    });
    spaceBeforeInput.addEventListener('change', function () {
      mutate(function () {
        var b = getBlockElement();
        if (b && b !== page) b.style.marginTop = clamp(parseFloat(spaceBeforeInput.value) || 0, 0, 1584) + 'pt';
      });
    });
    spaceAfterInput.addEventListener('change', function () {
      mutate(function () {
        var b = getBlockElement();
        if (b && b !== page) b.style.marginBottom = clamp(parseFloat(spaceAfterInput.value) || 0, 0, 1584) + 'pt';
      });
    });

    /* color popovers */
    buildSwatches($('#fgSwatches'), PALETTE, function (c) { exec('foreColor', c); });
    buildSwatches($('#bgSwatches'), HL_COLORS, function (c) { if (c === 'transparent') exec('hiliteColor', 'transparent'); else exec('hiliteColor', c); }, true);
    $('#fgCustom').addEventListener('input', function (e) { exec('foreColor', e.target.value); });
    $('#bgCustom').addEventListener('input', function (e) { exec('hiliteColor', e.target.value); });
    $('#bgNoColor').addEventListener('click', function () { exec('hiliteColor', 'transparent'); closeAllPopovers(); });
    buildSwatches($('#pageColorSwatches'), ['#ffffff', '#f2f2f2', '#e7e6e6', '#d9d9d9', '#fbe4d5', '#fff2cc', '#e2f0d9', '#deebf7', '#ddebf7', '#e6e6fa', '#fde9d9', '#daeef3', '#ead1dc'], function (c) { state.doc.pageColor = c; applyLayout(); saveMetaNow(); }, false);
    $('#pageNoColor').addEventListener('click', function () { state.doc.pageColor = '#ffffff'; applyLayout(); saveMetaNow(); closeAllPopovers(); });
    $('#pageCustom').addEventListener('input', function (e) { state.doc.pageColor = e.target.value; applyLayout(); saveMetaNow(); });

    /* case popover */
    $$('#popCase .pop-item').forEach(function (b) {
      b.addEventListener('click', function () { changeCase(b.getAttribute('data-case')); closeAllPopovers(); });
    });

    /* line spacing popover */
    $$('#popLineSpacing .pop-item').forEach(function (b) {
      b.addEventListener('click', function () { setLineSpacing(b.getAttribute('data-line')); closeAllPopovers(); });
    });

    /* symbol popover */
    (function () {
      var grid = $('#symbolGrid');
      SYMBOLS.forEach(function (s) {
        var b = document.createElement('button');
        b.textContent = s;
        b.addEventListener('click', function () {
          mutate(function () { exec('insertText', s); });
          closeAllPopovers();
        });
        grid.appendChild(b);
      });
    })();

    /* table popover */
    (function () {
      var grid = $('#popTableGrid');
      var label = $('#popTableLabel');
      var ROWS = 8, COLS = 10;
      for (var r = 0; r < ROWS; r++) {
        for (var c = 0; c < COLS; c++) {
          var cell = document.createElement('div');
          cell.className = 'tc';
          (function (rr, cc) {
            cell.addEventListener('mouseenter', function () {
              for (var i = 0; i < ROWS; i++) for (var j = 0; j < COLS; j++) {
                grid.children[i * COLS + j].classList.toggle('on', i <= rr && j <= cc);
              }
              label.textContent = (rr + 1) + '×' + (cc + 1) + ' Table';
            });
            cell.addEventListener('click', function () { insertTable(rr + 1, cc + 1); closeAllPopovers(); });
          })(r, c);
          grid.appendChild(cell);
        }
      }
    })();

    /* table toolbar */
    [['tbRowAbove', 'rowAbove'], ['tbRowBelow', 'rowBelow'], ['tbColLeft', 'colLeft'], ['tbColRight', 'colRight'], ['tbDelRow', 'delRow'], ['tbDelCol', 'delCol'], ['tbMerge', 'merge'], ['tbSplit', 'split'], ['tbHeader', 'header'], ['tbDelTable', 'delTable']].forEach(function (p) {
      $('#' + p[0]).addEventListener('click', function () { tableOp(p[1]); });
    });

    /* find & replace */
    $('#btnFindNext').addEventListener('click', doFindNext);
    $('#btnReplaceOne').addEventListener('click', doReplaceOne);
    $('#btnReplaceAll').addEventListener('click', doReplaceAll);
    $('#findInput').addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); doFindNext(); } });
    $('#replaceInput').addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); doReplaceOne(); } });

    /* link modal */
    $('#btnLinkOk').addEventListener('click', insertLink);
    $('#linkUrlInput').addEventListener('keydown', function (e) { if (e.key === 'Enter') { e.preventDefault(); insertLink(); } });

    /* modal close buttons */
    $$('[data-close]').forEach(function (b) {
      b.addEventListener('click', function () { hideModal(b.getAttribute('data-close')); });
    });
    $('#confirmOk').addEventListener('click', function () {
      hideModal('modalConfirm');
      var cb = confirmCallback; confirmCallback = null;
      if (cb) cb();
    });
    $$('.modal-overlay').forEach(function (m) {
      m.addEventListener('mousedown', function (e) { if (e.target === m) m.hidden = true; });
    });

    /* file inputs */
    $('#openInput').addEventListener('change', function () { openFile(this.files[0]); this.value = ''; });
    $('#imageInput').addEventListener('change', function () { if (this.files[0]) handleImageFile(this.files[0]); this.value = ''; });

    /* title */
    docTitleInput.addEventListener('input', function () {
      state.doc.title = this.value || 'Untitled Document';
      document.title = state.doc.title + ' — WebWord';
      scheduleAutosave();
    });

    /* editor events */
    page.addEventListener('beforeinput', function () { pendingSel = saveSelection(); });
    page.addEventListener('input', function () {
      if (suppressInput || loading) { pendingSel = null; return; }
      var html = page.innerHTML;
      if (html === lastHtml) { pendingSel = null; return; }
      undoStack.push({ html: lastHtml, sel: pendingSel || saveSelection() || {} });
      if (undoStack.length > 300) undoStack.shift();
      redoStack.length = 0;
      lastHtml = html;
      pendingSel = null;
      afterEdit();
    });

    page.addEventListener('paste', function (e) {
      e.preventDefault();
      // image paste?
      var items = e.clipboardData && e.clipboardData.items;
      if (items) {
        for (var i = 0; i < items.length; i++) {
          if (items[i].type.indexOf('image/') === 0) {
            var f = items[i].getAsFile();
            if (f) { handleImageFile(f); return; }
          }
        }
      }
      var html = e.clipboardData.getData('text/html');
      var text = e.clipboardData.getData('text/plain');
      if (html) {
        mutate(function () { exec('insertHTML', sanitizePasteHtml(html)); });
      } else if (text) {
        mutate(function () { exec('insertText', text); });
      }
    });

    page.addEventListener('dragover', function (e) { e.preventDefault(); });
    page.addEventListener('drop', function (e) {
      e.preventDefault();
      var files = e.dataTransfer && e.dataTransfer.files;
      if (!files || !files.length) return;
      var r = null;
      if (document.caretRangeFromPoint) r = document.caretRangeFromPoint(e.clientX, e.clientY);
      if (r) { var sel = getSelection(); sel.removeAllRanges(); sel.addRange(r); }
      Array.prototype.forEach.call(files, function (f) { handleImageFile(f); });
    });

    /* keyboard */
    document.addEventListener('keydown', function (e) {
      if (e.key === 'Escape') {
        closeAllPopovers();
        if (!backstage.hidden) closeBackstage();
        $$('.modal-overlay').forEach(function (m) { m.hidden = true; });
        return;
      }
      if (backstage.hidden && !$('#modalFind').hidden && e.key === 'F3') { e.preventDefault(); doFindNext(); return; }

      var mod = e.ctrlKey || e.metaKey;
      if (mod) {
        var k = e.key.toLowerCase();
        if (k === 'b') { e.preventDefault(); exec('bold'); }
        else if (k === 'i') { e.preventDefault(); exec('italic'); }
        else if (k === 'u') { e.preventDefault(); exec('underline'); }
        else if (k === 'l') { e.preventDefault(); alignBlock('left'); }
        else if (k === 'e') { e.preventDefault(); alignBlock('center'); }
        else if (k === 'r') { e.preventDefault(); alignBlock('right'); }
        else if (k === 'j') { e.preventDefault(); alignBlock('justify'); }
        else if (k === 's') { e.preventDefault(); saveDocument(); }
        else if (k === 'p') { e.preventDefault(); printDoc(); }
        else if (k === 'a') { e.preventDefault(); exec('selectAll'); }
        else if (k === 'f') { e.preventDefault(); openFindReplace(false); }
        else if (k === 'h') { e.preventDefault(); openFindReplace(true); }
        else if (k === 'k') { e.preventDefault(); openLinkModal(); }
        else if (k === 'z') { e.preventDefault(); if (e.shiftKey) redo(); else undo(); }
        else if (k === 'y') { e.preventDefault(); redo(); }
        else if (k === '=' || k === '+') { e.preventDefault(); setZoom(state.ui.zoom + 10); }
        else if (k === '-') { e.preventDefault(); setZoom(state.ui.zoom - 10); }
        else if (k === '0') { e.preventDefault(); setZoom(100); }
        else if (e.key === 'Enter') { e.preventDefault(); insertBlockNode(hr('page-break')); }
        return;
      }
      // plain keys
      if (e.key === 'Enter') {
        var li = closestLi(getSelection().anchorNode);
        if (li && !activeCell()) { e.preventDefault(); handleEnterInList(); }
        return;
      }
      if (e.key === 'Tab') {
        var cell = activeCell();
        var li2 = closestLi(getSelection().anchorNode);
        if (cell) { e.preventDefault(); moveCell(e.shiftKey ? -1 : 1); }
        else if (li2) { e.preventDefault(); if (e.shiftKey) outdent(); else indent(); }
        return;
      }
    });

    /* selection */
    var rafSel = null;
    document.addEventListener('selectionchange', function () {
      if (rafSel) return;
      rafSel = requestAnimationFrame(function () {
        rafSel = null;
        if (loading) return;
        updateToolbarState();
        updateTableBar();
        // mini toolbar
        var sel = getSelection();
        if (sel && !sel.isCollapsed && sel.rangeCount) {
          var r = sel.getRangeAt(0);
          if (r.startContainer && page.contains(r.startContainer) && r.toString().trim()) {
            // shown on mouseup instead
          }
        }
      });
    });
    page.addEventListener('mouseup', function (e) {
      setTimeout(function () {
        var sel = getSelection();
        if (sel && !sel.isCollapsed && sel.toString().trim() && sel.rangeCount) {
          var rect = sel.getRangeAt(0).getBoundingClientRect();
          miniBar.hidden = false;
          miniBar.style.left = clamp(rect.left + rect.width / 2 - miniBar.offsetWidth / 2, 4, window.innerWidth - miniBar.offsetWidth - 4) + 'px';
          miniBar.style.top = clamp(rect.top - miniBar.offsetHeight - 8, 4, window.innerHeight - miniBar.offsetHeight - 4) + 'px';
        } else {
          miniBar.hidden = true;
        }
      }, 10);
    });
    page.addEventListener('mousedown', function () { miniBar.hidden = true; });

    /* scroll sync for ruler */
    editorArea.addEventListener('scroll', function () {
      ruler.style.transform = 'translateX(' + (-editorArea.scrollLeft) + 'px)';
    });

    /* clicking the canvas (outside the page) focuses the editor */
    editorArea.addEventListener('mousedown', function (e) {
      if (!page.contains(e.target)) {
        setTimeout(function () {
          page.focus();
          var r = document.createRange();
          r.selectNodeContents(page); r.collapse(false);
          var sel = getSelection(); sel.removeAllRanges(); sel.addRange(r);
        }, 0);
      }
    });

    /* zoom */
    zoomSlider.addEventListener('input', function () { setZoom(parseInt(this.value, 10)); });
    zoomPercentInput.addEventListener('change', function () { applyZoomPercent(this.value); });

    /* ruler markers */
    setupMarker(markLeft, 'left');
    setupMarker(markRight, 'right');
    setupMarker(markFirst, 'first');

    /* online/offline */
    function setOnline(on) { offlineBanner.hidden = on; }
    setOnline(navigator.onLine);
    window.addEventListener('online', function () { setOnline(true); toast('Back online'); });
    window.addEventListener('offline', function () { setOnline(false); });

    /* autosave toggle */
    $('#autosaveChk').addEventListener('change', function () {
      state.ui.autosave = this.checked;
      if (this.checked) { scheduleAutosave(); toast('Autosave on'); }
      else toast('Autosave off — use Save to keep your work');
    });

    /* install */
    window.addEventListener('beforeinstallprompt', function (e) {
      e.preventDefault();
      deferredPrompt = e;
      $('#btnInstall').style.display = '';
      $('#btnInstall2').style.display = '';
    });
    $('#btnInstall').addEventListener('click', function () {
      if (deferredPrompt) { deferredPrompt.prompt(); deferredPrompt = null; }
    });
    $('#btnInstall2').addEventListener('click', function () {
      if (deferredPrompt) { deferredPrompt.prompt(); deferredPrompt = null; }
    });

    /* warn on unload if dirty */
    window.addEventListener('beforeunload', function (e) {
      if (isDirty() && page.textContent.trim()) { e.preventDefault(); e.returnValue = ''; }
    });

    /* select-driven commands already bound above; keep font list populated */
  }

  /* ============================================================
     init
     ============================================================ */
  function buildSelects() {
    FONT_LIST.forEach(function (f) {
      var o = document.createElement('option'); o.value = f; o.textContent = f;
      o.style.fontFamily = "'" + f + "', sans-serif";
      fontFamilySel.appendChild(o);
    });
    FONT_SIZES.forEach(function (s) {
      var o = document.createElement('option'); o.value = s; o.textContent = s;
      fontSizeSel.appendChild(o);
    });
    STYLES.forEach(function (s) {
      var o = document.createElement('option'); o.value = s.id; o.textContent = s.name;
      styleSel.appendChild(o);
    });
    MARGIN_PRESETS.forEach(function (p) {
      var o = document.createElement('option'); o.value = p.id; o.textContent = p.name;
      marginsSel.appendChild(o);
    });
    var o3 = document.createElement('option'); o3.value = 'custom'; o3.textContent = 'Custom Margins…';
    marginsSel.appendChild(o3);
    [['portrait', 'Portrait'], ['landscape', 'Landscape']].forEach(function (p) {
      var o = document.createElement('option'); o.value = p[0]; o.textContent = p[1];
      orientationSel.appendChild(o);
    });
    PAGE_SIZES.forEach(function (s) {
      var o = document.createElement('option'); o.value = s.id; o.textContent = s.name;
      sizeSel.appendChild(o);
    });
  }

  function restoreDoc() {
    var data = null;
    try { data = JSON.parse(localStorage.getItem(LS_DOC) || 'null'); } catch (e) { }
    if (data && typeof data.html === 'string') {
      loadDocData(data);
    } else {
      page.innerHTML = '<p><br></p>';
      lastHtml = page.innerHTML;
      lastSavedHTML = page.innerHTML;
      applyLayout();
      updateAll();
    }
    // ruler pref
    try { if (localStorage.getItem('webword:ruler') === '0') document.body.classList.add('no-ruler'); } catch (e) { }
    $('#btnToggleRuler').classList.toggle('active-view', !document.body.classList.contains('no-ruler'));
  }

  function init() {
    buildSelects();
    bindEvents();
    applyLayout();
    setZoom(100);
    restoreDoc();
    updateUndoButtons();
    renderRecent();
    if ('serviceWorker' in navigator) {
      navigator.serviceWorker.register('sw.js').catch(function () { });
    }
  }

  if (document.readyState === 'loading') document.addEventListener('DOMContentLoaded', init);
  else init();
})();

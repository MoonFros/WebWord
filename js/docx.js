/* ============================================================
   WebWord DOCX engine
   - buildDocxBlob(rootEl, meta)  -> Promise<Blob>  (.docx export)
   - docxToHtml(blob)             -> Promise<{html, meta}>  (.docx import)
   Pure browser implementation. No network required.
   ============================================================ */
(function (global) {
  'use strict';

  var NS = {
    w: 'http://schemas.openxmlformats.org/wordprocessingml/2006/main',
    r: 'http://schemas.openxmlformats.org/officeDocument/2006/relationships',
    wp: 'http://schemas.openxmlformats.org/drawingml/2006/wordprocessingDrawing',
    a: 'http://schemas.openxmlformats.org/drawingml/2006/main',
    pic: 'http://schemas.openxmlformats.org/drawingml/2006/picture',
    rel: 'http://schemas.openxmlformats.org/package/2006/relationships',
    ct: 'http://schemas.openxmlformats.org/package/2006/content-types',
    m: 'http://schemas.openxmlformats.org/officeDocument/2006/math'
  };

  function esc(s) {
    return String(s == null ? '' : s)
      .replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;')
      .replace(/"/g, '&quot;').replace(/'/g, '&apos;');
  }
  function hexOf(cssColor) {
    if (!cssColor) return '000000';
    var m = cssColor.match(/rgba?\(\s*([\d.]+)\s*,\s*([\d.]+)\s*,\s*([\d.]+)/);
    if (!m) return '000000';
    function h(x) { x = Math.round(Math.min(255, Math.max(0, parseFloat(x)))); return ('0' + x.toString(16)).slice(-2); }
    return (h(m[1]) + h(m[2]) + h(m[3])).toUpperCase();
  }
  function ptTwips(pt) { return Math.round((parseFloat(pt) || 0) * 20); }
  function inTwips(inch) { return Math.round((parseFloat(inch) || 0) * 1440); }

  /* ------------------------------------------------------------
     EXPORT : DOM  ->  .docx Blob
     ------------------------------------------------------------ */
  function styleOf(el) {
    var cs = getComputedStyle(el);
    var p = {};
    var ff = cs.fontFamily || 'Calibri';
    p.font = ff.split(',')[0].trim().replace(/^["']|["']$/g, '') || 'Calibri';
    var fs = cs.fontSize || '';
    var fnum = parseFloat(fs);
    if (!isNaN(fnum)) p.size = /pt$/i.test(fs) ? Math.round(fnum * 2) : Math.round(fnum * 1.5); // pt/px -> half-points
    p.color = hexOf(cs.color);
    p.b = parseInt(cs.fontWeight, 10) >= 600;
    p.i = cs.fontStyle === 'italic';
    var dec = cs.textDecorationLine || cs.textDecoration || '';
    p.u = dec.indexOf('underline') !== -1;
    p.strike = dec.indexOf('line-through') !== -1;
    if (cs.verticalAlign === 'sub') p.vert = 'subscript';
    else if (cs.verticalAlign === 'super') p.vert = 'superscript';
    // semantic tag overrides (correct even if computed styles are unavailable)
    var tag = el.tagName;
    if (tag === 'B' || tag === 'STRONG') p.b = true;
    if (tag === 'I' || tag === 'EM') p.i = true;
    if (tag === 'U' || tag === 'INS') p.u = true;
    if (tag === 'S' || tag === 'STRIKE' || tag === 'DEL') p.strike = true;
    if (tag === 'SUB') p.vert = 'subscript';
    if (tag === 'SUP') p.vert = 'superscript';
    if (tag === 'A') p.u = true;
    var bg = cs.backgroundColor;
    if (bg && bg !== 'transparent' && bg !== 'rgba(0, 0, 0, 0)') {
      var hb = hexOf(bg);
      if (hb !== 'FFFFFF') p.shd = hb;
    }
    // block
    p.align = cs.textAlign;
    p.marginLeft = ptTwips(cs.marginLeft);
    p.textIndent = ptTwips(cs.textIndent);
    p.marginTop = ptTwips(cs.marginTop);
    p.marginBottom = ptTwips(cs.marginBottom);
    var lh = parseFloat(cs.lineHeight);
    if (!isNaN(lh)) {
      if (cs.lineHeight.indexOf('px') === -1) p.line = Math.round(lh * 240); // unitless -> auto
      else p.line = Math.round(lh * 20); // px -> twips (exact)
    }
    return p;
  }

  function rPrXML(p) {
    var s = '<w:rPr>';
    s += '<w:rFonts w:ascii="' + esc(p.font) + '" w:hAnsi="' + esc(p.font) + '" w:cs="' + esc(p.font) + '"/>';
    if (p.size) s += '<w:sz w:val="' + p.size + '"/><w:szCs w:val="' + p.size + '"/>';
    if (p.color && p.color !== '000000') s += '<w:color w:val="' + p.color + '"/>';
    if (p.b) s += '<w:b/>';
    if (p.i) s += '<w:i/>';
    if (p.u) s += '<w:u w:val="single"/>';
    if (p.strike) s += '<w:strike/>';
    if (p.vert) s += '<w:vertAlign w:val="' + p.vert + '"/>';
    if (p.shd) s += '<w:shd w:val="clear" w:color="auto" w:fill="' + p.shd + '"/>';
    s += '</w:rPr>';
    return s;
  }

  function pPrXML(p, extra) {
    extra = extra || {};
    var s = '<w:pPr>';
    if (extra.pStyle) s += '<w:pStyle w:val="' + esc(extra.pStyle) + '"/>';
    var align = (p.align === 'center') ? 'center'
      : (p.align === 'right' || p.align === 'end') ? 'right'
      : (p.align === 'justify') ? 'both' : null;
    if (align) s += '<w:jc w:val="' + align + '"/>';
    var before = extra.spaceBefore != null ? extra.spaceBefore : p.marginTop;
    var after = extra.spaceAfter != null ? extra.spaceAfter : p.marginBottom;
    var spacing = '';
    if (before) spacing += ' w:before="' + before + '"';
    if (after) spacing += ' w:after="' + after + '"';
    if (p.line) spacing += ' w:line="' + p.line + '" w:lineRule="' + (p.line > 240 ? 'auto' : 'auto') + '"';
    if (spacing) s += '<w:spacing' + spacing + '/>';
    var ind = '';
    var left = extra.indLeft != null ? extra.indLeft : p.marginLeft;
    var first = extra.firstLine != null ? extra.firstLine : p.textIndent;
    if (left) ind += ' w:left="' + left + '"';
    if (first > 0) ind += ' w:firstLine="' + first + '"';
    else if (first < 0) ind += ' w:hanging="' + (-first) + '"';
    if (ind) s += '<w:ind' + ind + '/>';
    if (extra.numId) s += '<w:numPr><w:ilvl w:val="' + (extra.ilvl || 0) + '"/><w:numId w:val="' + extra.numId + '"/></w:numPr>';
    s += '</w:pPr>';
    return s;
  }

  function runXML(text, p) {
    return '<w:r>' + rPrXML(p) + '<w:t xml:space="preserve">' + esc(text) + '</w:t></w:r>';
  }

  function inlineRuns(node, parentProps, ctx) {
    return inlineRunsSkip(node, parentProps, ctx, null);
  }
  function inlineRunsSkip(node, parentProps, ctx, skipTags) {
    // Returns array of XML strings for inline content of `node`, skipping elements in skipTags.
    var out = [];
    var kids = node.childNodes;
    for (var i = 0; i < kids.length; i++) {
      var n = kids[i];
      if (n.nodeType === 3) {
        if (n.nodeValue) out.push(runXML(n.nodeValue, parentProps));
        continue;
      }
      if (n.nodeType !== 1) continue;
      var tag = n.tagName.toLowerCase();
      if (skipTags && skipTags.indexOf(tag) !== -1) continue;
      if (tag === 'br') { out.push('<w:r>' + rPrXML(parentProps) + '<w:br/></w:r>'); continue; }
      if (tag === 'img') {
        var im = imageRunXML(n, ctx);
        if (im) out.push(im);
        continue;
      }
      if (tag === 'a') {
        var href = n.getAttribute('href') || '';
        var inner = inlineRuns(n, styleOf(n), ctx);
        if (href && ctx.rels) {
          var rid = ctx.rels.addHyperlink(href);
          out.push('<w:hyperlink r:id="' + rid + '" w:history="1">' + inner.join('') + '</w:hyperlink>');
        } else out.push(inner.join(''));
        continue;
      }
      out.push(inlineRunsSkip(n, styleOf(n), ctx, null).join(''));
    }
    return out;
  }

  function imageRunXML(img, ctx) {
    if (!img || !img._data) return null;
    var w = img._w || 96, h = img._h || 96;
    var cx = Math.round(w * 9525), cy = Math.round(h * 9525);
    var rid = ctx.rels.addImage(img._data);
    var id = ctx.rels.imageCount;
    return '<w:r><w:drawing><wp:inline distT="0" distB="0" distL="0" distR="0">'
      + '<wp:extent cx="' + cx + '" cy="' + cy + '"/>'
      + '<wp:docPr id="' + id + '" name="Picture ' + id + '"/>'
      + '<a:graphic xmlns:a="' + NS.a + '"><a:graphicData uri="' + NS.pic + '">'
      + '<pic:pic xmlns:pic="' + NS.pic + '">'
      + '<pic:nvPicPr><pic:cNvPr id="' + id + '" name="Picture ' + id + '"/><pic:cNvPicPr/></pic:nvPicPr>'
      + '<pic:blipFill><a:blip r:embed="' + rid + '"/><a:stretch><a:fillRect/></a:stretch></pic:blipFill>'
      + '<pic:spPr><a:xfrm><a:off x="0" y="0"/><a:ext cx="' + cx + '" cy="' + cy + '"/></a:xfrm>'
      + '<a:prstGeom prst="rect"><a:avLst/></a:prstGeom></pic:spPr>'
      + '</pic:pic></a:graphicData></a:graphic></wp:inline></w:drawing></w:r>';
  }

  function flowChildren(el) {
    // unwrap a single wrapping <p> inside li/td so we don't double-nest
    var kids = [];
    for (var i = 0; i < el.childNodes.length; i++) {
      var n = el.childNodes[i];
      if (n.nodeType === 3 && n.nodeValue.trim() === '') continue;
      kids.push(n);
    }
    if (kids.length === 1 && kids[0].nodeType === 1 && kids[0].tagName.toLowerCase() === 'p') {
      return Array.prototype.slice.call(kids[0].childNodes);
    }
    return kids;
  }

  function blockXML(el, ctx, listInfo) {
    // Returns array of XML strings for a block element (may yield several paragraphs)
    var out = [];
    var tag = el.tagName.toLowerCase();
    var p = styleOf(el);

    if (tag === 'ul' || tag === 'ol') {
      var isOl = tag === 'ol';
      var liLevel = listInfo ? listInfo.ilvl : 0;
      var items = el.children;
      for (var i = 0; i < items.length; i++) {
        var li = items[i];
        if (li.tagName.toLowerCase() !== 'li') continue;
        out.push(listItemXML(li, ctx, { numId: isOl ? ctx.NUM_DECIMAL : ctx.NUM_BULLET, ilvl: liLevel }));
      }
      return out;
    }
    if (tag === 'table') return [tableXML(el, ctx)];
    if (tag === 'hr') {
      if (el.className && el.className.indexOf('page-break') !== -1) {
        out.push('<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr><w:r><w:br w:type="page"/></w:r></w:p>');
      } else {
        out.push('<w:p><w:pPr><w:pBdr><w:bottom w:val="single" w:sz="6" w:space="1" w:color="auto"/></w:pBdr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>');
      }
      return out;
    }

    // ordinary paragraph / heading / div / blockquote / pre / li
    var extra = {};
    if (tag === 'li' || listInfo) {
      extra.numId = (listInfo && listInfo.numId) || (el.parentNode && el.parentNode.tagName.toLowerCase() === 'ol' ? ctx.NUM_DECIMAL : ctx.NUM_BULLET);
      extra.ilvl = listInfo ? listInfo.ilvl : 0;
    }
    if (/^h[1-6]$/.test(tag)) extra.pStyle = 'Heading' + tag.substring(1);
    var runs = inlineRuns(el, p, ctx);
    var para = '<w:p>' + pPrXML(p, extra) + runs.join('') + '</w:p>';
    out.push(para);
    return out;
  }

  function listItemXML(li, ctx, listInfo) {
    var out = [];
    var p = styleOf(li);
    var nestedLists = [];
    for (var i = 0; i < li.childNodes.length; i++) {
      var n = li.childNodes[i];
      if (n.nodeType === 1) {
        var t = n.tagName.toLowerCase();
        if (t === 'ul' || t === 'ol') nestedLists.push(n);
      }
    }
    var runs = inlineRunsSkip(li, p, ctx, ['ul', 'ol']);
    var extra = { numId: listInfo.numId, ilvl: listInfo.ilvl };
    out.push('<w:p>' + pPrXML(p, extra) + runs.join('') + '</w:p>');
    for (var j = 0; j < nestedLists.length; j++) {
      var nl = nestedLists[j];
      var isOl = nl.tagName.toLowerCase() === 'ol';
      var sub = { numId: isOl ? ctx.NUM_DECIMAL : ctx.NUM_BULLET, ilvl: Math.min(8, listInfo.ilvl + 1) };
      for (var k = 0; k < nl.children.length; k++) {
        var subLi = nl.children[k];
        if (subLi.tagName.toLowerCase() === 'li') out.push(listItemXML(subLi, ctx, sub));
      }
    }
    return out;
  }

  function tableXML(table, ctx) {
    var p = styleOf(table);
    var rows = Array.prototype.filter.call(table.children, function (r) { return r.tagName.toLowerCase() === 'tr'; });
    // compute column count (colspan aware)
    var cols = 1;
    rows.forEach(function (tr) {
      var c = 0;
      Array.prototype.forEach.call(tr.children, function (td) {
        c += parseInt(td.getAttribute('colspan') || '1', 10) || 1;
      });
      cols = Math.max(cols, c);
    });
    var contentTw = ctx.contentWidthTwips || inTwips(6.5);
    var colW = Math.floor(contentTw / cols);

    var s = '<w:tbl><w:tblPr><w:tblW w:w="' + contentTw + '" w:type="dxa"/>'
      + '<w:tblBorders><w:top w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
      + '<w:left w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
      + '<w:bottom w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
      + '<w:right w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
      + '<w:insideH w:val="single" w:sz="4" w:space="0" w:color="auto"/>'
      + '<w:insideV w:val="single" w:sz="4" w:space="0" w:color="auto"/></w:tblBorders>'
      + '<w:tblCellMar><w:top w:w="40" w:type="dxa"/><w:left w:w="80" w:type="dxa"/><w:bottom w:w="40" w:type="dxa"/><w:right w:w="80" w:type="dxa"/></w:tblCellMar>'
      + '</w:tblPr><w:tblGrid>';
    for (var g = 0; g < cols; g++) s += '<w:gridCol w:w="' + colW + '"/>';
    s += '</w:tblGrid>';

    rows.forEach(function (tr) {
      s += '<w:tr>';
      Array.prototype.forEach.call(tr.children, function (cell) {
        var ct = cell.tagName.toLowerCase();
        if (ct !== 'td' && ct !== 'th') return;
        var span = parseInt(cell.getAttribute('colspan') || '1', 10) || 1;
        var rspan = parseInt(cell.getAttribute('rowspan') || '1', 10) || 1;
        var cp = styleOf(cell);
        s += '<w:tc><w:tcPr><w:tcW w:w="' + (colW * span) + '" w:type="dxa"/>';
        if (span > 1) s += '<w:gridSpan w:val="' + span + '"/>';
        if (rspan > 1) s += '<w:vMerge w:val="restart"/>';
        else if (cell._vmerge) s += '<w:vMerge/>';
        if (ct === 'th') s += '<w:shd w:val="clear" w:color="auto" w:fill="D9E2F3"/>';
        s += '</w:tcPr>';
        var kidsArr = Array.prototype.slice.call(cell.childNodes).filter(function (x) {
          return x.nodeType === 1 || (x.nodeType === 3 && x.nodeValue.trim() !== '');
        });
        var hasBlock = kidsArr.some(function (x) {
          if (x.nodeType !== 1) return false;
          var bt = x.tagName.toLowerCase();
          return ['p', 'h1', 'h2', 'h3', 'h4', 'h5', 'h6', 'ul', 'ol', 'table', 'blockquote', 'pre'].indexOf(bt) !== -1;
        });
        if (!kidsArr.length) {
          s += '<w:p><w:pPr><w:spacing w:before="0" w:after="0"/></w:pPr></w:p>';
        } else if (hasBlock) {
          for (var k2 = 0; k2 < kidsArr.length; k2++) {
            var kid = kidsArr[k2];
            if (kid.nodeType === 1) s += blockXML(kid, ctx).join('');
            else if (kid.nodeValue && kid.nodeValue.trim()) s += '<w:p>' + pPrXML(cp, {}) + runXML(kid.nodeValue, cp) + '</w:p>';
          }
        } else {
          s += '<w:p>' + pPrXML(cp, {}) + inlineRunsSkip(cell, cp, ctx, ['table']).join('') + '</w:p>';
        }
        s += '</w:tc>';
      });
      s += '</w:tr>';
    });
    s += '</w:tbl>';
    return s;
  }

  function loadImages(root, contentWidthPx) {
    var imgs = Array.prototype.slice.call(root.querySelectorAll('img'));
    return Promise.all(imgs.map(function (img) {
      return loadOneImage(img, contentWidthPx);
    }));
  }

  function loadOneImage(img, contentWidthPx) {
    return new Promise(function (resolve) {
      var src = img.getAttribute('src') || '';
      if (!src) { resolve(); return; }
      var im = new Image();
      im.onload = function () {
        try {
          var nw = im.naturalWidth || im.width || 200;
          var nh = im.naturalHeight || im.height || 200;
          // compute display size
          var dw = nw, dh = nh;
          var sw = img.style.width || '';
          var sh = img.style.height || '';
          var maxW = contentWidthPx || 640;
          if (sw) {
            if (sw.indexOf('%') !== -1) { dw = maxW * parseFloat(sw) / 100; if (!sh) dh = nh * dw / nw; }
            else { dw = parseFloat(sw); if (!sh) dh = nh * dw / nw; }
          } else if (nw > maxW) { dw = maxW; dh = nh * maxW / nw; }
          if (sh && sh.indexOf('%') === -1) { dh = parseFloat(sh); }
          // normalize to PNG data (cap long edge 1600)
          var scale = Math.min(1, 1600 / Math.max(nw, nh));
          var cw = Math.max(1, Math.round(nw * scale)), ch = Math.max(1, Math.round(nh * scale));
          var cv = document.createElement('canvas');
          cv.width = cw; cv.height = ch;
          var g = cv.getContext('2d');
          g.drawImage(im, 0, 0, cw, ch);
          var dataUrl = cv.toDataURL('image/png');
          img._data = dataUrl.split(',')[1];
          img._w = Math.round(dw);
          img._h = Math.round(dh);
        } catch (e) { /* ignore */ }
        resolve();
      };
      im.onerror = function () { resolve(); };
      if (src.indexOf('data:') === 0) { im.src = src; }
      else if (src.indexOf('blob:') === 0) {
        fetch(src).then(function (r) { return r.blob(); }).then(function (b) {
          var fr = new FileReader();
          fr.onload = function () { im.src = fr.result; };
          fr.readAsDataURL(b);
        }).catch(function () { resolve(); });
      } else { im.src = src; }
    });
  }

  function buildDocxBlob(rootEl, meta) {
    meta = meta || {};
    return new Promise(function (resolve, reject) {
      try {
        var holder = document.createElement('div');
        holder.style.cssText = 'position:absolute;left:-99999px;top:0;width:816px;';
        var clone = rootEl.cloneNode(true);
        clone.removeAttribute('contenteditable');
        holder.appendChild(clone);
        document.body.appendChild(holder);

        var contentWidthPx = Math.max(100, (meta.pageWidthIn - meta.marginL - meta.marginR) * 96);
        loadImages(holder, contentWidthPx).then(function () {
          try {
            var rels = {
              items: [], imageCount: 0,
              addImage: function (b64) {
                this.imageCount++;
                var id = 'rId' + (this.items.length + 3);
                var name = 'media/image' + this.imageCount + '.png';
                this.items.push({ id: id, type: NS.rel + '/image', target: name, _data: b64 });
                return id;
              },
              addHyperlink: function (url) {
                var id = 'rId' + (this.items.length + 3);
                this.items.push({ id: id, type: NS.rel + '/hyperlink', target: url, mode: 'External' });
                return id;
              }
            };
            var ctx = {
              rels: rels,
              NUM_BULLET: 1,
              NUM_DECIMAL: 2,
              contentWidthTwips: Math.round(contentWidthPx * 20)
            };

            var body = '';
            var kids = clone.childNodes;
            for (var i = 0; i < kids.length; i++) {
              var n = kids[i];
              if (n.nodeType === 1) body += blockXML(n, ctx).join('');
              else if (n.nodeType === 3 && n.nodeValue.trim()) body += '<w:p>' + runXML(n.nodeValue, styleOf(clone)) + '</w:p>';
            }

            // page setup
            var pw = inTwips(meta.pageWidthIn || 8.5);
            var ph = inTwips(meta.pageHeightIn || 11);
            var sect = '<w:sectPr>'
              + '<w:pgSz w:w="' + pw + '" w:h="' + ph + '"/>'
              + '<w:pgMar w:top="' + inTwips(meta.marginT != null ? meta.marginT : 1)
              + '" w:right="' + inTwips(meta.marginR != null ? meta.marginR : 1)
              + '" w:bottom="' + inTwips(meta.marginB != null ? meta.marginB : 1)
              + '" w:left="' + inTwips(meta.marginL != null ? meta.marginL : 1)
              + '" w:header="720" w:footer="720" w:gutter="0"/>'
              + '<w:cols w:space="720"/><w:docGrid w:linePitch="360"/></w:sectPr>';

            var bg = meta.pageColor && meta.pageColor !== 'ffffff' ? '<w:background w:color="' + meta.pageColor + '"/>' : '';

            var documentXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              + '<w:document xmlns:w="' + NS.w + '" xmlns:r="' + NS.r + '" xmlns:wp="' + NS.wp + '" xmlns:a="' + NS.a + '" xmlns:pic="' + NS.pic + '">'
              + '<w:body>' + body + sect + '</w:body></w:document>';

            var stylesXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              + '<w:styles xmlns:w="' + NS.w + '">'
              + '<w:docDefaults><w:rPrDefault><w:rPr><w:rFonts w:ascii="Calibri" w:hAnsi="Calibri" w:cs="Calibri"/><w:sz w:val="22"/><w:szCs w:val="22"/></w:rPr></w:rPrDefault>'
              + '<w:pPrDefault><w:pPr><w:spacing w:after="160" w:line="276" w:lineRule="auto"/></w:pPr></w:pPrDefault></w:docDefaults>'
              + '<w:style w:type="paragraph" w:default="1" w:styleId="Normal"><w:name w:val="Normal"/><w:qFormat/></w:style>'
              + headingStyle('Heading1', 'heading 1', 32, '2F5496', false)
              + headingStyle('Heading2', 'heading 2', 26, '2F5496', false)
              + headingStyle('Heading3', 'heading 3', 24, '1F3864', false)
              + headingStyle('Heading4', 'heading 4', 22, '1F3864', true)
              + headingStyle('Heading5', 'heading 5', 22, '2F5496', false)
              + headingStyle('Heading6', 'heading 6', 21, '2F5496', false)
              + '<w:style w:type="character" w:styleId="Hyperlink"><w:name w:val="Hyperlink"/><w:rPr><w:color w:val="0563C1"/><w:u w:val="single"/></w:rPr></w:style>'
              + '</w:styles>';

            function headingStyle(id, name, sz, color, italic) {
              return '<w:style w:type="paragraph" w:styleId="' + id + '"><w:name w:val="' + name + '"/>'
                + '<w:basedOn w:val="Normal"/><w:next w:val="Normal"/><w:qFormat/>'
                + '<w:pPr><w:keepNext/><w:spacing w:before="240" w:after="0"/></w:pPr>'
                + '<w:rPr><w:rFonts w:ascii="Calibri Light" w:hAnsi="Calibri Light" w:cs="Calibri Light"/>'
                + '<w:color w:val="' + color + '"/>' + (italic ? '<w:i/>' : '')
                + '<w:sz w:val="' + sz + '"/><w:szCs w:val="' + sz + '"/></w:rPr></w:style>';
            }

            var numberingXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              + '<w:numbering xmlns:w="' + NS.w + '">'
              + '<w:abstractNum w:abstractNumId="0"><w:multiLevelType w:val="hybridMultilevel"/>'
              + lvl('bullet', '•') + '</w:abstractNum>'
              + '<w:abstractNum w:abstractNumId="1"><w:multiLevelType w:val="hybridMultilevel"/>'
              + lvl('decimal', '%1.') + '</w:abstractNum>'
              + '<w:num w:numId="1"><w:abstractNumId w:val="0"/></w:num>'
              + '<w:num w:numId="2"><w:abstractNumId w:val="1"/></w:num>'
              + '</w:numbering>';

            function lvl(fmt, txt) {
              var s = '';
              for (var l = 0; l < 9; l++) {
                s += '<w:lvl w:ilvl="' + l + '"><w:start w:val="1"/><w:numFmt w:val="' + fmt + '"/>'
                  + '<w:lvlText w:val="' + esc(txt) + '"/><w:lvlJc w:val="left"/>'
                  + '<w:pPr><w:ind w:left="' + (720 + l * 720) + '" w:hanging="360"/></w:pPr></w:lvl>';
              }
              return s;
            }

            var settingsXml = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              + '<w:settings xmlns:w="' + NS.w + '"><w:zoom w:percent="100"/><w:defaultTabStop w:val="720"/><w:compat/></w:settings>';

            // rels
            var docRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              + '<Relationships xmlns="' + NS.rel + '">'
              + '<Relationship Id="rId1" Type="' + NS.rel + '/styles" Target="styles.xml"/>'
              + '<Relationship Id="rId2" Type="' + NS.rel + '/numbering" Target="numbering.xml"/>';
            rels.items.forEach(function (it) {
              docRels += '<Relationship Id="' + it.id + '" Type="' + it.type + '" Target="' + esc(it.target) + '"'
                + (it.mode ? ' TargetMode="' + it.mode + '"' : '') + '/>';
            });
            docRels += '</Relationships>';

            var rootRels = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              + '<Relationships xmlns="' + NS.rel + '">'
              + '<Relationship Id="rId1" Type="' + NS.rel + '/officeDocument" Target="word/document.xml"/>'
              + '<Relationship Id="rId2" Type="' + NS.rel + '/styles" Target="word/styles.xml"/>'
              + '<Relationship Id="rId3" Type="' + NS.rel + '/settings" Target="word/settings.xml"/>'
              + '<Relationship Id="rId4" Type="' + NS.rel + '/numbering" Target="word/numbering.xml"/>'
              + '</Relationships>';

            var contentTypes = '<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n'
              + '<Types xmlns="' + NS.ct + '">'
              + '<Default Extension="rels" ContentType="application/vnd.openxmlformats-package.relationships+xml"/>'
              + '<Default Extension="xml" ContentType="application/xml"/>'
              + '<Default Extension="png" ContentType="image/png"/>'
              + '<Override PartName="/word/document.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.document.main+xml"/>'
              + '<Override PartName="/word/styles.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.styles+xml"/>'
              + '<Override PartName="/word/settings.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.settings+xml"/>'
              + '<Override PartName="/word/numbering.xml" ContentType="application/vnd.openxmlformats-officedocument.wordprocessingml.numbering+xml"/>'
              + '</Types>';

            document.body.removeChild(holder);

            var zip = new JSZip();
            zip.file('[Content_Types].xml', contentTypes);
            zip.file('_rels/.rels', rootRels);
            zip.file('word/document.xml', documentXml);
            zip.file('word/styles.xml', stylesXml);
            zip.file('word/settings.xml', settingsXml);
            zip.file('word/numbering.xml', numberingXml);
            zip.file('word/_rels/document.xml.rels', docRels);
            rels.items.forEach(function (it) {
              if (it.type.indexOf('/image') !== -1) {
                zip.file('word/' + it.target, b64ToU8(it._data || ''));
              }
            });
            resolve(zip.generateAsync({ type: 'blob', mimeType: 'application/vnd.openxmlformats-officedocument.wordprocessingml.document' }));
          } catch (e) { if (holder.parentNode) holder.parentNode.removeChild(holder); reject(e); }
        });
      } catch (e) { reject(e); }
    });
  }

  function b64ToU8(b64) {
    var bin = atob(b64);
    var u8 = new Uint8Array(bin.length);
    for (var i = 0; i < bin.length; i++) u8[i] = bin.charCodeAt(i);
    return u8;
  }

  /* ------------------------------------------------------------
     IMPORT : .docx Blob  ->  { html, meta }
     ------------------------------------------------------------ */
  var RX = {
    b: '<b>', be: '</b>', i: '<i>', ie: '</i>', u: '<u>', ue: '</u>',
    s: '<s>', se: '</s>', sub: '<sub>', sube: '</sub>', sup: '<sup>', supe: '</sup>'
  };

  function parseXml(str) {
    return new DOMParser().parseFromString(str, 'text/xml');
  }

  function first(node, tag) {
    if (!node) return null;
    return node.getElementsByTagNameNS(NS.w, tag)[0] || node.getElementsByTagName(tag)[0] || null;
  }

  function docxToHtml(blob) {
    return new Promise(function (resolve, reject) {
      JSZip.loadAsync(blob).then(function (zip) {
        var docFile = zip.file('word/document.xml');
        if (!docFile) { reject(new Error('Not a valid .docx file')); return; }
        return docFile.async('string').then(function (xml) {
          var doc = parseXml(xml);
          var numbering = {};
          var numberingFile = zip.file('word/numbering.xml');
          var numberingTask = numberingFile ? numberingFile.async('string').then(function (nx) {
            var nd = parseXml(nx);
            var nums = nd.getElementsByTagNameNS(NS.w, 'num');
            for (var i = 0; i < nums.length; i++) {
              var numId = nums[i].getAttributeNS(NS.w, 'numId') || nums[i].getAttribute('w:numId');
              var ab = first(nums[i], 'abstractNumId');
              var absId = ab ? (ab.getAttributeNS(NS.w, 'val') || ab.getAttribute('w:val')) : null;
              var fmt = 'decimal';
              if (absId) {
                var abs = nd.getElementsByTagNameNS(NS.w, 'abstractNum');
                for (var a = 0; a < abs.length; a++) {
                  var aid = abs[a].getAttributeNS(NS.w, 'abstractNumId') || abs[a].getAttribute('w:abstractNumId');
                  if (aid === absId) {
                    var lvl0 = abs[a].getElementsByTagNameNS(NS.w, 'lvl')[0];
                    if (lvl0) {
                      var nf = first(lvl0, 'numFmt');
                      if (nf) fmt = (nf.getAttributeNS(NS.w, 'val') || nf.getAttribute('w:val')) || 'decimal';
                    }
                    break;
                  }
                }
              }
              numbering[numId] = fmt;
            }
          }) : Promise.resolve(null);
          return numberingTask.then(function () {
            var body = doc.getElementsByTagNameNS(NS.w, 'body')[0];
            if (!body) { reject(new Error('Empty document')); return; }
            var images = [];
            var rels = {};
            var relFile = zip.file('word/_rels/document.xml.rels');
            var relTask = relFile ? relFile.async('string').then(function (rxml) {
              var rd = parseXml(rxml);
              var rs = rd.getElementsByTagName('Relationship');
              for (var i = 0; i < rs.length; i++) {
                rels[rs[i].getAttribute('Id')] = rs[i].getAttribute('Target');
              }
            }) : Promise.resolve(null);

            return relTask.then(function () {
              var mediaLoad = [];
              var mediaEntries = Object.keys(zip.files).filter(function (f) { return /^word\/media\//.test(f); });
              var mediaMap = {};
              var mediaTasks = mediaEntries.map(function (f) {
                return zip.file(f).async('base64').then(function (b64) {
                  var ext = f.split('.').pop().toLowerCase();
                  if (ext === 'emf' || ext === 'wmf') return;
                  var mime = ext === 'jpg' ? 'jpeg' : (ext === 'gif' ? 'gif' : 'png');
                  mediaMap[f] = 'data:image/' + mime + ';base64,' + b64;
                });
              });
              return Promise.all(mediaTasks).then(function () {
                var html = buildHtml(body, numbering, rels, mediaMap);
                var meta = readSectPr(body);
                resolve({ html: html, meta: meta });
              });
            });
          });
        });
      }).catch(reject);
    });
  }

  function readSectPr(body) {
    var sp = first(body, 'sectPr');
    var meta = {};
    if (sp) {
      var pgSz = first(sp, 'pgSz');
      if (pgSz) {
        var w = parseInt(pgSz.getAttributeNS(NS.w, 'w') || pgSz.getAttribute('w:w') || '12240', 10) / 1440;
        var h = parseInt(pgSz.getAttributeNS(NS.w, 'h') || pgSz.getAttribute('w:h') || '15840', 10) / 1440;
        meta.pageWidthIn = w; meta.pageHeightIn = h;
      }
      var mar = first(sp, 'pgMar');
      if (mar) {
        meta.marginL = parseInt(mar.getAttributeNS(NS.w, 'left') || mar.getAttribute('w:left') || '1440', 10) / 1440;
        meta.marginR = parseInt(mar.getAttributeNS(NS.w, 'right') || mar.getAttribute('w:right') || '1440', 10) / 1440;
        meta.marginT = parseInt(mar.getAttributeNS(NS.w, 'top') || mar.getAttribute('w:top') || '1440', 10) / 1440;
        meta.marginB = parseInt(mar.getAttributeNS(NS.w, 'bottom') || mar.getAttribute('w:bottom') || '1440', 10) / 1440;
      }
    }
    return meta;
  }

  function wAttr(node, name) {
    return node.getAttributeNS(NS.w, name) || node.getAttribute('w:' + name) || node.getAttribute(name);
  }

  function buildHtml(body, numbering, rels, mediaMap) {
    var out = '';
    var pending = null; // {fmt, ilvl, numId, items:[...]}
    function flushPending() {
      if (!pending) return;
      var tag = pending.fmt === 'bullet' ? 'ul' : 'ol';
      var items = pending.items.map(function (it) {
        return '<li' + it.style + '>' + it.inner + '</li>';
      }).join('');
      var indent = pending.ilvl > 0 ? ' style="margin-left:' + (24 * pending.ilvl) + 'pt"' : '';
      out += '<' + tag + indent + '>' + items + '</' + tag + '>';
      pending = null;
    }
    var children = body.childNodes;
    for (var i = 0; i < children.length; i++) {
      var n = children[i];
      if (n.nodeType !== 1) continue;
      var wtag = n.tagName.toLowerCase().replace(/^w:/, '');
      if (wtag === 'p') {
        var info = paraInfo(n, numbering, rels, mediaMap);
        if (info.num) {
          if (!pending || pending.numId !== info.num.numId || pending.ilvl !== info.num.ilvl || pending.fmt !== info.num.fmt) {
            flushPending();
            pending = { fmt: info.num.fmt, ilvl: info.num.ilvl, numId: info.num.numId, items: [] };
          }
          pending.items.push({ style: info.style, inner: info.inner });
        } else {
          flushPending();
          out += '<' + info.tag + info.style + '>' + info.inner + '</' + info.tag + '>';
        }
      } else if (wtag === 'tbl') {
        flushPending();
        out += blockToHtml(n, numbering, rels, mediaMap);
      } else if (wtag.indexOf('sectPr') !== -1) {
        flushPending();
      }
    }
    flushPending();
    return out;
  }

  function blockToHtml(node, numbering, rels, mediaMap) {
    var wtag = node.tagName.toLowerCase().replace(/^w:/, '');
    if (wtag === 'tbl') {
      var rows = node.getElementsByTagNameNS(NS.w, 'tr');
      var t = '<table class="ms-table" style="width:100%;border-collapse:collapse">';
      for (var r = 0; r < rows.length; r++) {
        t += '<tr>';
        var cells = rows[r].getElementsByTagNameNS(NS.w, 'tc');
        for (var c = 0; c < cells.length; c++) {
          var tc = cells[c];
          var tcPr = first(tc, 'tcPr');
          var gridSpan = tcPr ? first(tcPr, 'gridSpan') : null;
          var span = gridSpan ? (wAttr(gridSpan, 'val') || 1) : 1;
          var shd = tcPr ? first(tcPr, 'shd') : null;
          var fill = shd ? (wAttr(shd, 'fill') || '') : '';
          var cellTag = (fill && fill.toLowerCase() === 'd9e2f3') ? 'th' : 'td';
          t += '<' + cellTag + (span > 1 ? ' colspan="' + span + '"' : '') + '>';
          var ps = tc.getElementsByTagNameNS(NS.w, 'p');
          var cellHtml = '';
          for (var p2 = 0; p2 < ps.length; p2++) {
            var pi = paraInfo(ps[p2], numbering, rels, mediaMap);
            cellHtml += '<' + pi.tag + pi.style + '>' + pi.inner + '</' + pi.tag + '>';
          }
          if (!cellHtml.trim()) cellHtml = '<p><br></p>';
          t += cellHtml + '</' + cellTag + '>';
        }
        t += '</tr>';
      }
      t += '</table>';
      return t;
    }
    return '';
  }

  function paraInfo(pNode, numbering, rels, mediaMap) {
    var pPr = first(pNode, 'pPr');
    var styleAttrs = '';
    var tag = 'p';
    var num = null;

    if (pPr) {
      var pStyle = first(pPr, 'pStyle');
      if (pStyle) {
        var ps = wAttr(pStyle, 'val') || '';
        if (/Heading1/i.test(ps) || /^Title$/i.test(ps)) tag = 'h1';
        else if (/Heading2/i.test(ps) || /Subtitle/i.test(ps)) tag = 'h2';
        else if (/Heading3/i.test(ps)) tag = 'h3';
        else if (/Heading4/i.test(ps)) tag = 'h4';
        else if (/Heading5/i.test(ps)) tag = 'h5';
        else if (/Heading6/i.test(ps)) tag = 'h6';
      }
      var jc = first(pPr, 'jc');
      if (jc) {
        var jv = wAttr(jc, 'val') || 'left';
        var map = { left: 'left', start: 'left', center: 'center', right: 'right', end: 'right', both: 'justify', distribute: 'justify' };
        styleAttrs += 'text-align:' + (map[jv] || 'left') + ';';
      }
      var ind = first(pPr, 'ind');
      if (ind) {
        var left = parseInt(wAttr(ind, 'left') || '0', 10) / 20;
        var firstLine = parseInt(wAttr(ind, 'firstLine') || '0', 10) / 20;
        var hanging = parseInt(wAttr(ind, 'hanging') || '0', 10) / 20;
        if (left) styleAttrs += 'margin-left:' + left + 'pt;';
        if (firstLine) styleAttrs += 'text-indent:' + firstLine + 'pt;';
        if (hanging) styleAttrs += 'text-indent:-' + hanging + 'pt;margin-left:' + (left || 0) + 'pt;';
      }
      var spacing = first(pPr, 'spacing');
      if (spacing) {
        var before = parseInt(wAttr(spacing, 'before') || '0', 10) / 20;
        var after = parseInt(wAttr(spacing, 'after') || '0', 10) / 20;
        var line = parseInt(wAttr(spacing, 'line') || '0', 10);
        var rule = wAttr(spacing, 'lineRule') || 'auto';
        if (before) styleAttrs += 'margin-top:' + before + 'pt;';
        if (after) styleAttrs += 'margin-bottom:' + after + 'pt;';
        if (line) {
          if (rule === 'auto') styleAttrs += 'line-height:' + (line / 240) + ';';
          else styleAttrs += 'line-height:' + (line / 20) + 'pt;';
        }
      }
      var numPr = first(pPr, 'numPr');
      if (numPr) {
        var ilvl = first(numPr, 'ilvl');
        var numId = first(numPr, 'numId');
        if (numId) {
          var nid = wAttr(numId, 'val');
          var fmt = numbering[nid] || 'decimal';
          var ilv = ilvl ? parseInt(wAttr(ilvl, 'val') || '0', 10) : 0;
          num = { fmt: fmt, ilvl: ilv, numId: nid };
        }
      }
    }

    var inner = runsToHtml(pNode, rels, mediaMap);
    if (!inner.trim()) inner = '<br>';
    return { tag: tag, style: styleAttrs ? ' style="' + styleAttrs + '"' : '', inner: inner, num: num };
  }

  function runsToHtml(pNode, rels, mediaMap) {
    var out = '';
    var kids = pNode.childNodes;
    for (var i = 0; i < kids.length; i++) {
      var n = kids[i];
      if (n.nodeType !== 1) continue;
      var wtag = n.tagName.toLowerCase().replace(/^w:/, '');
      if (wtag === 'r') out += rToHtml(n, rels, mediaMap);
      else if (wtag === 'hyperlink') {
        var rid = n.getAttributeNS(NS.r, 'id') || n.getAttribute('r:id');
        var href = rels[rid] || '#';
        out += '<a href="' + escapeAttr(href) + '">' + hyperlinkInner(n, rels, mediaMap) + '</a>';
      }
    }
    return out;
  }

  function hyperlinkInner(hl, rels, mediaMap) {
    var out = '';
    var kids = hl.childNodes;
    for (var i = 0; i < kids.length; i++) {
      var n = kids[i];
      if (n.nodeType !== 1) continue;
      var wtag = n.tagName.toLowerCase().replace(/^w:/, '');
      if (wtag === 'r') out += rToHtml(n, rels, mediaMap);
    }
    return out;
  }

  function rToHtml(r, rels, mediaMap) {
    var rPr = first(r, 'rPr');
    var b = false, i = false, u = false, s = false, sub = false, sup = false, color = '', sz = '', font = '', hl = '';
    if (rPr) {
      b = !!first(rPr, 'b'); i = !!first(rPr, 'i'); u = !!first(rPr, 'u');
      s = !!first(rPr, 'strike'); sub = !!first(rPr, 'vertAlign') && (wAttr(first(rPr, 'vertAlign'), 'val') === 'subscript');
      sup = !!first(rPr, 'vertAlign') && (wAttr(first(rPr, 'vertAlign'), 'val') === 'superscript');
      var c = first(rPr, 'color'); if (c) color = wAttr(c, 'val') || '';
      var szc = first(rPr, 'sz'); if (szc) sz = parseInt(wAttr(szc, 'val') || '0', 10) / 2;
      var f = first(rPr, 'rFonts'); if (f) font = wAttr(f, 'ascii') || wAttr(f, 'hAnsi') || '';
      var sh = first(rPr, 'shd'); if (sh) hl = wAttr(sh, 'fill') || '';
    }
    var text = '';
    var tEl = first(r, 't');
    if (tEl) text = tEl.textContent || '';
    var hasBr = !!first(r, 'br');
    var hasTab = !!first(r, 'tab');
    var drawing = first(r, 'drawing');
    if (drawing) {
      var blips = drawing.getElementsByTagNameNS(NS.a, 'blip');
      if (blips.length) {
        var rid = blips[0].getAttributeNS(NS.r, 'embed') || blips[0].getAttribute('r:embed');
        var target = rels[rid];
        var key = target && target.indexOf('/') === 0 ? 'word' + target.replace(/^\/word/, '') : ('word/' + (target || ''));
        var src = mediaMap[key] || '';
        if (src) return wrapInline('<img src="' + src + '">', b, i, u, s, sub, sup, color, sz, font, hl);
      }
      return '';
    }
    if (hasBr) return wrapInline('<br>', b, i, u, s, sub, sup, color, sz, font, hl);
    if (hasTab) text = '&nbsp;&nbsp;&nbsp;&nbsp;' + text;
    if (text === '') return '';
    return wrapInline(escapeHtml(text), b, i, u, s, sub, sup, color, sz, font, hl);
  }

  function wrapInline(text, b, i, u, s, sub, sup, color, sz, font, hl) {
    var style = '';
    if (color && color.toLowerCase() !== 'auto') style += 'color:#' + color + ';';
    if (sz && sz !== 22) style += 'font-size:' + sz + 'pt;';
    if (font && font.toLowerCase() !== 'calibri') style += 'font-family:' + font + ';';
    if (hl && hl.toLowerCase() !== 'auto') style += 'background-color:#' + hl + ';';
    if (style) text = '<span style="' + style + '">' + text + '</span>';
    if (b) text = '<b>' + text + '</b>';
    if (i) text = '<i>' + text + '</i>';
    if (u) text = '<u>' + text + '</u>';
    if (s) text = '<s>' + text + '</s>';
    if (sub) text = '<sub>' + text + '</sub>';
    if (sup) text = '<sup>' + text + '</sup>';
    return text;
  }

  function escapeHtml(s) {
    return String(s).replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;');
  }
  function escapeAttr(s) {
    return String(s).replace(/&/g, '&amp;').replace(/"/g, '&quot;');
  }

  global.WebWordDocx = { buildDocxBlob: buildDocxBlob, docxToHtml: docxToHtml };
})(window);

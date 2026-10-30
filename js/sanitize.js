/* Conservative HTML sanitizer for imports, paste and restored local documents. */
(function (global) {
  'use strict';
  const ALLOWED = new Set(('a abbr article aside b blockquote br caption cite code col colgroup dd del details div dl dt em figcaption figure footer h1 h2 h3 h4 h5 h6 header hr i img ins kbd li main mark nav ol p pre q s samp section small span strike strong sub summary sup table tbody td tfoot th thead time tr u ul var wbr').split(' '));
  const DROP = new Set(('script style iframe object embed link meta base form input button textarea select option svg math video audio source track template noscript frame frameset applet').split(' '));
  const STYLE_PROPS = new Set(('color background-color font font-family font-size font-style font-weight font-variant font-stretch text-align text-decoration text-decoration-line text-decoration-color text-decoration-style text-indent text-transform letter-spacing word-spacing line-height direction unicode-bidi margin margin-top margin-right margin-bottom margin-left padding padding-top padding-right padding-bottom padding-left border border-top border-right border-bottom border-left border-collapse border-spacing vertical-align width height max-width min-width max-height min-height white-space word-break overflow-wrap list-style-type list-style-position table-layout page-break-before page-break-after page-break-inside break-before break-after break-inside').split(' '));
  const DATA_ATTRS = new Set(['data-bookmark', 'data-footnote', 'data-comment-id', 'data-field', 'data-ww-width', 'data-ww-height', 'data-ww-natural-width', 'data-ww-natural-height', 'data-ww-mime']);
  const CLASS_ALLOW = new Set(['ms-table', 'page-break', 'ww-toc', 'ww-footnote-ref', 'ww-comment-anchor', 'ww-comment', 'ww-callout', 'ww-code-block']);

  function safeUrl(value, image) {
    const v = String(value || '').trim();
    if (!v) return '';
    if (v.startsWith('#')) return v;
    if (image && /^data:image\/(png|jpe?g|gif|webp|bmp);base64,[a-z0-9+/=\s]+$/i.test(v)) return v;
    if (/^(https?:|mailto:|tel:)/i.test(v)) return v;
    return '';
  }
  function cleanStyle(value) {
    if (!value || value.length > 6000) return '';
    const probe = document.createElement('span');
    probe.setAttribute('style', value);
    const out = [];
    for (let i = 0; i < probe.style.length; i++) {
      const prop = probe.style[i];
      if (!STYLE_PROPS.has(prop)) continue;
      const val = probe.style.getPropertyValue(prop);
      if (/url\s*\(|expression\s*\(|javascript\s*:|behavior\s*:|@import|var\s*\(/i.test(val)) continue;
      out.push(prop + ':' + val);
    }
    return out.join(';');
  }
  function sanitizeNode(node, doc, stats) {
    if (node.nodeType === 8) { node.remove(); return; }
    if (node.nodeType !== 1) return;
    const tag = node.localName.toLowerCase();
    if (DROP.has(tag)) { stats.removed++; node.remove(); return; }
    if (!ALLOWED.has(tag)) {
      if (tag === 'font') {
        const span = doc.createElement('span');
        const color = node.getAttribute('color');
        const face = node.getAttribute('face');
        const size = node.getAttribute('size');
        let style = '';
        if (color && /^#[0-9a-f]{3,8}$/i.test(color)) style += 'color:' + color + ';';
        if (face) style += 'font-family:' + face.replace(/[;{}<>]/g, '') + ';';
        if (size) style += 'font-size:' + ({1: '8pt', 2: '10pt', 3: '12pt', 4: '14pt', 5: '18pt', 6: '24pt', 7: '36pt'}[size] || '12pt') + ';';
        if (style) span.setAttribute('style', style);
        while (node.firstChild) span.appendChild(node.firstChild);
        node.replaceWith(span);
        Array.from(span.childNodes).forEach(n => sanitizeNode(n, doc, stats));
        return;
      }
      // Sanitize children before unwrapping; the caller's snapshot will not see
      // nodes moved out of this unknown element afterwards.
      Array.from(node.childNodes).forEach(n => sanitizeNode(n, doc, stats));
      const parent = node.parentNode;
      while (node.firstChild) parent.insertBefore(node.firstChild, node);
      node.remove();
      return;
    }
    for (const attr of Array.from(node.attributes)) {
      const name = attr.name.toLowerCase();
      const value = attr.value;
      let keep = false;
      if (name === 'style') { const css = cleanStyle(value); if (css) node.setAttribute('style', css); else node.removeAttribute('style'); continue; }
      if (name === 'class') {
        const classes = value.split(/\s+/).filter(c => CLASS_ALLOW.has(c));
        if (classes.length) node.setAttribute('class', classes.join(' ')); else node.removeAttribute('class');
        continue;
      }
      if (name === 'id' || name === 'data-bookmark') keep = /^[A-Za-z_][\w.-]{0,80}$/.test(value);
      else if (DATA_ATTRS.has(name)) keep = value.length < 200000;
      else if (name === 'href' && tag === 'a') { const url = safeUrl(value, false); if (url) node.setAttribute('href', url); else node.removeAttribute('href'); continue; }
      else if (name === 'src' && tag === 'img') {
        const url = safeUrl(value, true);
        if (url) { node.setAttribute('src', url); if (/^https?:/i.test(url)) stats.remoteImages++; }
        else node.removeAttribute('src');
        continue;
      }
      else if (name === 'alt' || name === 'title') keep = value.length < 2000;
      else if (name === 'lang' || name === 'dir') keep = /^[a-z]{2,3}(?:-[a-z0-9]+)*$/i.test(value) || ['ltr', 'rtl', 'auto'].includes(value);
      else if ((tag === 'td' || tag === 'th') && (name === 'colspan' || name === 'rowspan')) keep = /^\d{1,2}$/.test(value);
      else if (tag === 'ol' && (name === 'start' || name === 'type')) keep = true;
      else if (tag === 'li' && name === 'value') keep = /^\d+$/.test(value);
      else if ((tag === 'img' || tag === 'table' || tag === 'td' || tag === 'th' || tag === 'col') && (name === 'width' || name === 'height')) keep = /^[\d.]+(%|px|pt|in)?$/.test(value);
      else if (name === 'contenteditable') { keep = value === 'false'; }
      if (!keep) node.removeAttribute(attr.name);
    }
    if (tag === 'img' && !node.getAttribute('src')) { node.remove(); stats.removed++; return; }
    if (tag === 'a') { node.removeAttribute('target'); node.removeAttribute('rel'); }
    if (node.dataset && node.dataset.footnote) {
      const nested = sanitize(node.dataset.footnote, true);
      node.dataset.footnote = nested.html;
    }
    Array.from(node.childNodes).forEach(n => sanitizeNode(n, doc, stats));
  }
  function sanitize(html, internal) {
    const doc = new DOMParser().parseFromString(String(html || ''), 'text/html');
    const stats = {removed: 0, remoteImages: 0};
    Array.from(doc.body.childNodes).forEach(n => sanitizeNode(n, doc, stats));
    return internal ? {html: doc.body.innerHTML, stats} : {html: doc.body.innerHTML, stats};
  }
  function textToHtml(text) {
    return String(text || '').replace(/\r\n?/g, '\n').split(/\n{2,}/).map(block => {
      const escaped = block.replace(/&/g, '&amp;').replace(/</g, '&lt;').replace(/>/g, '&gt;').replace(/\n/g, '<br>');
      return '<p>' + (escaped || '<br>') + '</p>';
    }).join('') || '<p><br></p>';
  }
  global.WebWordSanitize = {html: sanitize, textToHtml, safeUrl};
})(typeof window !== 'undefined' ? window : globalThis);

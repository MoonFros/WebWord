import test from 'node:test';
import assert from 'node:assert/strict';
import {JSDOM} from 'jsdom';
import {createRequire} from 'node:module';
const require = createRequire(import.meta.url);

const dom = new JSDOM('<!doctype html><html><body></body></html>', {url: 'http://localhost/'});
global.window = dom.window; global.document = dom.window.document; global.DOMParser = dom.window.DOMParser; global.NodeFilter = dom.window.NodeFilter;
require('../js/sanitize.js'); require('../js/docx.js');
const S = dom.window.WebWordSanitize; const I = dom.window.WebWordDocx._internal;

test('sanitize strips scripts, event handlers and dangerous URLs', () => {
  const out = S.html('<p onclick="alert(1)">Hi<script>alert(1)</script><a href="javascript:alert(1)">x</a><img src="x" onerror="alert(1)"></p>');
  assert.ok(!/script|onclick|onerror|javascript:/i.test(out.html));
  assert.match(out.html, /Hi/);
});
test('sanitize preserves safe document structure and embedded images', () => {
  const png = 'data:image/png;base64,iVBORw0KGgoAAAANSUhEUgAAAAEAAAABCAQAAAC1HAwCAAAAC0lEQVR42mP8/x8AAwMCAO+/l9sAAAAASUVORK5CYII=';
  const out = S.html('<table><tr><td colspan="2" style="color:red;position:fixed">A</td></tr></table><img src="' + png + '" alt="dot"><sup class="ww-footnote-ref" data-footnote="<p onclick=x>Note</p>">1</sup>');
  assert.match(out.html, /colspan="2"/); assert.match(out.html, /color:red/); assert.ok(!/position:fixed/.test(out.html)); assert.match(out.html, /data:image\/png/); assert.ok(!/onclick/.test(out.html));
});
test('sanitize unwraps unknown tags without leaving unsafe children', () => {
  const out = S.html('<unknown><script>alert(1)</script><b>safe</b></unknown>');
  assert.ok(!/script|alert/.test(out.html)); assert.match(out.html, /<b>safe<\/b>/);
});
test('docx helpers normalize colors, URLs and package paths', () => {
  assert.equal(I.colorHex('rgb(255, 0, 0)'), 'FF0000');
  assert.equal(I.colorHex('#abc'), 'AABBCC');
  assert.equal(I.colorHex('rgba(0,0,0,0)'), '');
  assert.equal(I.safeUrl('javascript:alert(1)'), '');
  assert.equal(I.safeUrl('https://example.com'), 'https://example.com');
  assert.equal(I.normalizePart('word/document.xml', 'media/image1.png'), 'word/media/image1.png');
  assert.equal(I.normalizePart('word/document.xml', '/word/media/image1.png'), 'word/media/image1.png');
});
test('textToHtml creates paragraphs and escapes markup', () => {
  const html = S.textToHtml('Hello <b>\n\nWorld');
  assert.match(html, /&lt;b&gt;/); assert.equal((html.match(/<p>/g) || []).length, 2);
});

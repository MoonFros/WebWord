import {chromium as pw} from 'playwright-core';
import chromium from '@sparticuz/chromium';
import {spawn, execFileSync} from 'node:child_process';
import {mkdir, readFile, writeFile} from 'node:fs/promises';
import {existsSync, readFileSync} from 'node:fs';
import {brotliDecompressSync} from 'node:zlib';
import {createRequire} from 'node:module';
import path from 'node:path';
import assert from 'node:assert/strict';
const require = createRequire(import.meta.url);
const JSZip = require('../js/jszip.min.js');

const root = path.resolve(import.meta.dirname, '..');
const results = path.join(root, 'test-results'); await mkdir(results, {recursive: true});
const libDir = '/tmp/webword-al2023';
if (!existsSync(path.join(libDir, 'lib/libnss3.so'))) { await mkdir(libDir, {recursive: true}); await writeFile('/tmp/webword-al2023.tar', brotliDecompressSync(readFileSync(path.join(root, 'node_modules/@sparticuz/chromium/bin/al2023.tar.br')))); execFileSync('tar', ['-xf', '/tmp/webword-al2023.tar', '-C', libDir]); }
process.env.LD_LIBRARY_PATH = libDir + '/lib';
const port = 8124;
const server = spawn(process.execPath, ['scripts/serve.mjs'], {cwd: root, env: {...process.env, PORT: String(port)}, stdio: ['ignore', 'pipe', 'pipe']});
await new Promise((res, rej) => { const t = setTimeout(() => rej(new Error('server timeout')), 10000); server.stdout.on('data', d => { if (String(d).includes('WebWord running')) { clearTimeout(t); res(); } }); });
let browser;
try {
  browser = await pw.launch({executablePath: await chromium.executablePath(), args: [...chromium.args.filter(a => a !== '--single-process'), '--no-sandbox'], headless: true});
  const page = await browser.newPage();
  const errors = []; page.on('pageerror', e => errors.push(e.message));
  await page.goto(`http://127.0.0.1:${port}`, {waitUntil: 'networkidle'});
  const result = await page.evaluate(async () => {
    const c = document.createElement('canvas'); c.width = 4; c.height = 4; const g = c.getContext('2d'); g.fillStyle = '#e11d48'; g.fillRect(0, 0, 4, 4); const png = c.toDataURL('image/png');
    const page = document.getElementById('page');
    page.innerHTML = `<h1>Rich compatibility report</h1>
      <p>Plain <b>bold</b> <i>italic</i> <span style="color:#ff0000">red</span> <span style="font-size:18pt">large</span> Unicode: ₦ — “quotes”.</p>
      <ul><li>Alpha<ul><li>Nested bullet</li></ul></li><li>Beta</li></ul>
      <ol start="3"><li>Three</li><li>Four</li></ol>
      <table class="ms-table"><tbody><tr><th>Head A</th><th>Head B</th></tr><tr><td rowspan="3">Tall cell</td><td>Right top</td></tr><tr><td>Right middle</td></tr><tr><td>Right bottom</td></tr><tr><td colspan="2">Wide cell</td></tr></tbody></table>
      <p><img src="${png}" alt="Red square" style="width:80px;height:80px"></p>
      <p>Body with footnote<sup class="ww-footnote-ref" contenteditable="false" data-footnote="Source note for compatibility.">1</sup>.</p>
      <p><span class="ww-comment" data-comment-id="c1">Commented text</span> after comment.</p>
      <blockquote>A quoted paragraph.</blockquote><pre>const x = 1;
console.log(x);</pre><hr class="page-break"><p>Second page content.</p>`;
    const meta = {title: 'Rich compatibility report', pageWidthIn: 8.27, pageHeightIn: 11.69, marginL: .8, marginR: .8, marginT: .9, marginB: .9, pageColor: '#ffffff', header: 'WebWord · {title}', footer: 'Page {page} of {pages}', comments: {c1: {author: 'Tester', text: 'Review note', date: new Date().toISOString()}}};
    const blob = await WebWordDocx.buildDocxBlob(page, meta);
    const imported = await WebWordDocx.docxToHtml(blob);
    const buf = new Uint8Array(await blob.arrayBuffer()); let bin = ''; for (let i = 0; i < buf.length; i += 0x8000) bin += String.fromCharCode.apply(null, buf.subarray(i, i + 0x8000));
    const holder = document.createElement('div'); holder.innerHTML = imported.html;
    return {base64: btoa(bin), size: blob.size, text: holder.textContent, warnings: imported.warnings, meta: imported.meta, stats: imported.stats, html: imported.html};
  });
  const file = path.join(results, 'rich.docx'); await writeFile(file, Buffer.from(result.base64, 'base64'));
  const zip = await JSZip.loadAsync(await readFile(file));
  const names = Object.keys(zip.files);
  for (const part of ['[Content_Types].xml', '_rels/.rels', 'word/document.xml', 'word/styles.xml', 'word/numbering.xml', 'word/comments.xml', 'word/footnotes.xml', 'word/settings.xml']) assert.ok(names.includes(part), 'missing ' + part);
  assert.ok(names.some(n => /^word\/media\//.test(n)), 'missing embedded image');
  assert.ok(names.some(n => /^word\/header\d*\.xml$/.test(n)), 'missing header');
  assert.ok(names.some(n => /^word\/footer\d*\.xml$/.test(n)), 'missing footer');
  const docXml = await zip.file('word/document.xml').async('string');
  const commentsXml = await zip.file('word/comments.xml').async('string');
  const footnotesXml = await zip.file('word/footnotes.xml').async('string');
  assert.match(docXml, /Rich compatibility report/); assert.match(docXml, /Nested bullet/); assert.match(docXml, /Second page content/); assert.match(docXml, /gridSpan/); assert.match(docXml, /vMerge/);
  assert.match(commentsXml, /Review note/); assert.match(footnotesXml, /Source note/);
  assert.match(result.text, /Rich compatibility report/); assert.match(result.text, /Tall cell/); assert.match(result.text, /Second page content/);
  assert.ok(result.html.includes('data:image/'), 'imported image embedded');
  assert.ok(result.html.includes('ww-footnote-ref'), 'imported footnote marker');
  assert.ok(result.html.includes('data-comment-id'), 'imported comment anchor');
  assert.ok(/rowspan="3"/i.test(result.html), 'imported vertical merge spans three rows');
  assert.match(result.meta.header || '', /WebWord/);
  assert.match(result.meta.footer || '', /\{page\}/);
  assert.deepEqual(errors, []);
  console.log('Rich DOCX round-trip passed:', result.size, 'bytes; warnings:', result.warnings);
} finally { if (browser) await browser.close(); server.kill(); }

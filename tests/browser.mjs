import {chromium as pw} from 'playwright-core';
import chromium from '@sparticuz/chromium';
import {spawn, execFileSync} from 'node:child_process';
import {mkdir, readFile, writeFile} from 'node:fs/promises';
import {existsSync, readFileSync} from 'node:fs';
import {brotliDecompressSync} from 'node:zlib';
import path from 'node:path';
import assert from 'node:assert/strict';

const root = path.resolve(import.meta.dirname, '..');
const results = path.join(root, 'test-results');
await mkdir(results, {recursive: true});
const libDir = '/tmp/webword-al2023';
if (!existsSync(path.join(libDir, 'lib/libnss3.so'))) {
  await mkdir(libDir, {recursive: true});
  const tar = brotliDecompressSync(readFileSync(path.join(root, 'node_modules/@sparticuz/chromium/bin/al2023.tar.br')));
  await writeFile('/tmp/webword-al2023.tar', tar);
  execFileSync('tar', ['-xf', '/tmp/webword-al2023.tar', '-C', libDir]);
}
process.env.LD_LIBRARY_PATH = libDir + '/lib' + (process.env.LD_LIBRARY_PATH ? ':' + process.env.LD_LIBRARY_PATH : '');

const port = 8123;
const server = spawn(process.execPath, ['scripts/serve.mjs'], {cwd: root, env: {...process.env, PORT: String(port)}, stdio: ['ignore', 'pipe', 'pipe']});
await new Promise((resolve, reject) => {
  const timer = setTimeout(() => reject(new Error('server start timeout')), 10000);
  server.stdout.on('data', d => { if (String(d).includes('WebWord running')) { clearTimeout(timer); resolve(); } });
  server.on('error', reject);
});
const base = `http://127.0.0.1:${port}`;
const errors = [];
let browser;
function watch(page, name) {
  page.on('pageerror', e => errors.push(name + ' pageerror: ' + e.message));
  page.on('console', m => { if (m.type() === 'error') errors.push(name + ' console: ' + m.text()); });
}
async function waitSaved(page) {
  await page.waitForFunction(() => document.body.dataset.ready === '1' && /Saved on this device/.test(document.querySelector('#saveStatusText').textContent), {timeout: 10000});
}
try {
  browser = await pw.launch({executablePath: await chromium.executablePath(), args: [...chromium.args.filter(a => a !== '--single-process'), '--no-sandbox'], headless: true});
  const context = await browser.newContext({viewport: {width: 1280, height: 900}, acceptDownloads: true});
  const page = await context.newPage(); watch(page, 'desktop');
  await page.goto(base, {waitUntil: 'networkidle'});
  await waitSaved(page);
  assert.match(await page.title(), /WebWord/);

  // Type, autosave, reload persistence.
  await page.click('#page');
  await page.keyboard.type('Hello WebWord upgrade');
  await waitSaved(page);
  await page.reload({waitUntil: 'networkidle'});
  await waitSaved(page);
  assert.match(await page.textContent('#page'), /Hello WebWord upgrade/);

  // Save As must offer formats and download the chosen one, not force DOCX.
  await page.click('#btnSaveAsTop');
  await page.waitForSelector('#modalSaveAs:not([hidden])');
  const formats = await page.$$eval('#saveAsFormat option', os => os.map(o => o.value));
  assert.ok(formats.includes('docx') && formats.includes('txt') && formats.includes('html') && formats.includes('md'));
  await page.selectOption('#saveAsFormat', 'txt');
  if (await page.isVisible('#saveAsNative')) await page.uncheck('#saveAsNative');
  const [txtDownload] = await Promise.all([page.waitForEvent('download'), page.click('#btnSaveAsOk')]);
  assert.match(txtDownload.suggestedFilename(), /\.txt$/);
  const txtPath = path.join(results, 'save-as.txt'); await txtDownload.saveAs(txtPath);
  assert.match(await readFile(txtPath, 'utf8'), /Hello WebWord upgrade/);

  // DOCX export is a real ZIP/OPC package.
  await page.click('[data-tab="file"]');
  await page.click('[data-bs="export"]');
  const [docxDownload] = await Promise.all([page.waitForEvent('download'), page.click('[data-cmd="exportDocx"]')]);
  assert.match(docxDownload.suggestedFilename(), /\.docx$/);
  const docxPath = path.join(results, 'export.docx'); await docxDownload.saveAs(docxPath);
  const bytes = await readFile(docxPath);
  assert.equal(bytes.subarray(0, 2).toString(), 'PK');
  assert.ok(bytes.length > 2000);
  await page.click('#bsClose');

  // Re-import the exported DOCX through the UI.
  await page.setInputFiles('#openInput', docxPath);
  await page.waitForFunction(() => /Hello WebWord upgrade/.test(document.querySelector('#page').textContent));
  await waitSaved(page);

  // Table insertion and non-destructive replace.
  await page.click('[data-tab="insert"]');
  await page.click('[data-pop="popTable"]');
  await page.click('#popTableGrid .tc:nth-child(12)'); // 2x2
  assert.equal(await page.locator('#page table').count(), 1);
  await page.keyboard.press('Control+h');
  await page.fill('#findInput', 'Hello'); await page.fill('#replaceInput', 'Hi');
  await page.click('#btnReplaceAll');
  assert.match(await page.textContent('#page'), /Hi WebWord upgrade/);
  await page.click('[data-close="modalFind"]');

  // History checkpoint.
  await page.click('[data-tab="file"]'); await page.click('[data-bs="history"]');
  await page.click('#btnSnapshotNow');
  await page.waitForFunction(() => document.querySelectorAll('#historyList .recent-item').length > 0);
  await page.click('#bsClose');

  // Code studio: preview and stoppable JS worker.
  await page.click('#modeCode');
  await page.waitForSelector('.cm-content');
  await page.click('#btnCodeRun');
  await page.waitForFunction(() => document.querySelector('#codeConsole').textContent.includes('Preview ready'), {timeout: 10000});
  const frame = page.frameLocator('#codePreviewFrame');
  await frame.locator('#btn').click();
  assert.match(await frame.locator('#btn').textContent(), /Clicked 1 time/);
  await page.click('#btnCodeNewFile'); await page.fill('#codeFileName', 'test.js'); await page.click('#btnCodeFileOk');
  await page.click('.cm-content'); await page.keyboard.type('console.log("worker-ok", 2 + 3);');
  await page.click('#btnCodeRunJs');
  await page.waitForFunction(() => document.querySelector('#codeConsole').textContent.includes('worker-ok'), {timeout: 10000});
  await page.click('#modeDocument');

  // Offline reload after the service worker reports ready.
  await page.waitForFunction(() => document.querySelector('#sbOffline').textContent.includes('Offline ready'), {timeout: 20000});
  await context.setOffline(true);
  await page.reload({waitUntil: 'load'});
  await page.waitForSelector('#page');
  await waitSaved(page);
  await page.click('#page'); await page.keyboard.press('Control+End'); await page.keyboard.type(' Offline edit');
  await waitSaved(page);
  assert.match(await page.textContent('#page'), /Offline edit/);
  await context.setOffline(false);

  // Mobile layout.
  const mobile = await context.newPage(); watch(mobile, 'mobile');
  await mobile.setViewportSize({width: 390, height: 844});
  await mobile.goto(base, {waitUntil: 'networkidle'});
  await waitSaved(mobile);
  assert.ok(await mobile.evaluate(() => document.body.classList.contains('mobile-flow')));
  const overflow = await mobile.evaluate(() => document.documentElement.scrollWidth - window.innerWidth);
  assert.ok(overflow <= 1, 'mobile horizontal overflow: ' + overflow);
  await mobile.screenshot({path: path.join(results, 'mobile.png')});
  await page.screenshot({path: path.join(results, 'desktop.png')});

  assert.deepEqual(errors, [], 'browser errors:\n' + errors.join('\n'));
  console.log('Browser tests passed. DOCX bytes:', bytes.length);
} finally {
  if (browser) await browser.close();
  server.kill();
}

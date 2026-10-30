import {build, transform} from 'esbuild';
import {readFile, writeFile, mkdir, copyFile, readdir} from 'node:fs/promises';
import {createHash} from 'node:crypto';
import path from 'node:path';

const root = path.resolve(import.meta.dirname, '..');
const vendor = path.join(root, 'js', 'vendor');
await mkdir(vendor, {recursive: true});

async function minifyFile(src, dest) {
  const code = await readFile(src, 'utf8');
  const out = await transform(code, {minify: true, legalComments: 'eof', target: ['es2020']});
  await writeFile(dest, out.code);
  return out.code;
}

const docxSource = await readFile(path.join(root, 'node_modules/docx/dist/index.iife.js'), 'utf8');
const docxOut = await transform(docxSource + '\n;window.docx = docx;\n', {minify: true, legalComments: 'eof', target: ['es2020']});
await writeFile(path.join(vendor, 'docx.min.js'), docxOut.code);
await minifyFile(path.join(root, 'node_modules/marked/lib/marked.umd.js'), path.join(vendor, 'marked.min.js'));
await build({
  entryPoints: [path.join(root, 'src/code-editor.js')],
  outfile: path.join(vendor, 'code-editor.min.js'),
  bundle: true, minify: true, format: 'iife', globalName: 'WebWordCode',
  target: ['es2020'], legalComments: 'eof', logLevel: 'info'
});

// License notices for bundled runtime libraries.
const notices = ['# Third-party runtime notices\n'];
const packages = ['docx', 'marked', '@codemirror/autocomplete', '@codemirror/commands', '@codemirror/lang-css', '@codemirror/lang-html', '@codemirror/lang-javascript', '@codemirror/lang-json', '@codemirror/lang-markdown', '@codemirror/lang-python', '@codemirror/language', '@codemirror/search', '@codemirror/state', '@codemirror/view', '@lezer/highlight'];
await mkdir(path.join(root, 'licenses'), {recursive: true});
for (const name of packages) {
  const dir = path.join(root, 'node_modules', name);
  try {
    const pkg = JSON.parse(await readFile(path.join(dir, 'package.json'), 'utf8'));
    notices.push(`## ${name} ${pkg.version}\nLicense: ${pkg.license || 'see package'}\n`);
    const files = await readdir(dir);
    const lic = files.find(f => /^license/i.test(f));
    if (lic) {
      const text = await readFile(path.join(dir, lic), 'utf8');
      await writeFile(path.join(root, 'licenses', name.replace(/[^a-z0-9]+/gi, '-') + '.txt'), text);
      notices.push('```\n' + text.slice(0, 4000) + '\n```\n');
    }
  } catch (e) {}
}
notices.push('## JSZip 3.10.1\nDual MIT/GPLv3; license header is preserved in js/jszip.min.js.\n');
await writeFile(path.join(root, 'THIRD_PARTY.md'), notices.join('\n'));

const assets = [
  './index.html', './styles.css', './manifest.json',
  './js/app.js', './js/docx.js', './js/storage.js', './js/sanitize.js', './js/studio.js',
  './js/jszip.min.js', './js/vendor/docx.min.js', './js/vendor/marked.min.js', './js/vendor/code-editor.min.js',
  './icons/icon.svg', './icons/favicon.svg', './icons/icon-192.png', './icons/icon-512.png', './icons/favicon.png'
];
const hash = createHash('sha256');
for (const asset of assets) {
  const file = asset === './' ? 'index.html' : asset.replace(/^\.\//, '');
  hash.update(await readFile(path.join(root, file)));
}
const buildId = hash.digest('hex').slice(0, 12);
const template = await readFile(path.join(root, 'src/sw-template.js'), 'utf8');
const sw = template.replace('__BUILD_ID__', buildId).replace('__ASSETS__', JSON.stringify(assets, null, 2));
await writeFile(path.join(root, 'sw.js'), sw);
console.log('Built WebWord shell', buildId, 'with', assets.length, 'offline assets.');

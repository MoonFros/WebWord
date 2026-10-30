# WebWord 2 — Documents & Code

WebWord is a local-first document editor and code studio that runs in the browser. It is designed for phones, tablets and desktops, and it keeps working offline after the app shell has been cached.

**No account. No backend. No document uploads.** Documents and code projects are stored on your device. Export important work regularly: browser storage is not a backup.

---

## What’s new in 2.0

### Fixed
- **DOCX export no longer hand-builds a fragile Word file.** Export now uses the maintained `docx` OOXML library and produces a real OPC/WordprocessingML package.
- **Save As is no longer a hidden DOCX-only action.** It opens a format chooser: Word, HTML, Markdown, text, WebWord backup, PDF/print, or a duplicate in the local library.
- **Save writes to the on-device library.** It does not force a download every time.
- **Autosave failures are visible.** The status no longer says “Saved” when the device write failed.
- **Recent documents open the correct item.** The library is backed by IndexedDB records, not a single overwritten autosave slot.
- **Offline cache updates are versioned.** A new build precaches atomically and does not leave a half-updated app shell.

### Documents
- Rich text: fonts, exact font sizes, bold/italic/underline/strike, sub/superscript, colors, highlights, case changes
- Paragraph styles, headings, alignment, RTL, lists, indents, line spacing
- Tables with row/column insert/delete, merge/split, header rows
- Embedded pictures, links, page breaks, rules, symbols, date
- Contents from headings, footnotes, comments, callouts, code blocks
- Word header/footer text with `{page}`, `{pages}`, `{title}`, `{date}` tokens
- Find/replace with non-destructive highlights, outline, word stats, reading time, writing goal
- Read aloud, print/PDF, dark interface, focus mode, mobile flow, command palette
- Templates: blank, report, letter, meeting notes, résumé

### Local library & offline
- IndexedDB library for documents and code projects
- Autosave with serial writes and honest status
- Version checkpoints and restore
- Legacy WebWord 1 autosave recovery
- Persistent-storage request and storage usage display
- Installable PWA with offline verification
- Export/import WebWord JSON backups for lossless local transfer

### Code studio
- CodeMirror editor with syntax highlighting, autocomplete, bracket matching, folding, search, multi-cursor and mobile toolbar
- Multi-file projects: HTML, CSS, JavaScript, TypeScript, JSON, Markdown, Python and text
- Sandboxed HTML/CSS/JS preview with network blocked
- Stoppable JavaScript worker runner with console output
- Import code files or ZIP, export project ZIP
- JavaScript runs locally; Python files are edit-only in this build

---

## Run it

### Static / offline use
The repository includes the built runtime bundles. You can serve the folder with any static host:

```bash
python3 -m http.server 8000
# open http://localhost:8000
```

For offline/PWA behavior, use `http://localhost` or HTTPS. Opening `index.html` directly via `file://` can edit locally, but service workers and install prompts are not available.

### Development
Requires Node.js 20.11+.

```bash
npm install
npm run build     # rebuild vendor bundles + versioned service worker
npm start         # static dev server on 0.0.0.0:8000
```

After changing `src/code-editor.js`, runtime JS, CSS, HTML or offline assets, run `npm run build` so the service worker hash and precache list update.

### Deploy
Upload the static files to GitHub Pages, Netlify, Vercel, Cloudflare Pages, nginx, etc. There is no backend. If deploying under a subpath, keep `sw.js`, `manifest.json` and the assets together; relative URLs are used throughout.

---

## Tests

```bash
npm test           # sanitizer / helper unit tests
npm run test:docx  # rich DOCX export + import round-trip in Chromium
npm run test:browser # full UI workflow: autosave, Save As, DOCX, tables, code, offline, mobile
npm run test:all
```

Browser tests use `playwright-core` and `@sparticuz/chromium` (Linux). They check, among other things:
- typing survives reload
- Save As downloads the chosen format instead of forcing DOCX
- exported DOCX is a ZIP/OPC package and can be re-imported
- rich DOCX preserves nested lists, merged cells, image, footnote, comment, header/footer
- code preview and JavaScript worker run locally
- the app reloads and saves while offline
- phone-width layout does not horizontally overflow

The generated test DOCX is also opened with `python-docx` during development as an independent package check. Actual Microsoft Word/phone rendering can still vary by viewer and installed fonts.

---

## Offline & storage notes

- **Autosave** writes to this browser’s IndexedDB library. If IndexedDB is unavailable, WebWord falls back to localStorage where possible and warns when storage is full or blocked.
- **Offline ready** means the service worker verified the app shell assets. It does not mean your documents are backed up.
- **Persistent storage** reduces automatic eviction when the browser grants it; it is not a guarantee against manual clearing, device loss or browser profile deletion.
- Keep exported `.docx`, `.webword.json`, HTML or ZIP copies of important work.

---

## Word compatibility

Export is standards-based OOXML. Import supports common WordprocessingML content: paragraphs, runs, styles, lists, tables, images, hyperlinks, footnotes, comments, headers/footers and page setup.

Complex Word features may change or be omitted on import, including tracked changes, advanced equations, text boxes, multi-column layouts, embedded objects, EMF/WMF pictures and exact pagination. WebWord shows import warnings when it detects unsupported content. Always keep the original file.

PDF export uses the browser’s print dialog (“Save as PDF”). Page size, margins and page breaks are included; Word header/footer fields are exported to DOCX but are not a full PDF pagination engine.

---

## Keyboard shortcuts

| Action | Shortcut |
|---|---|
| Save to device | Ctrl/Cmd+S |
| Command palette | Ctrl/Cmd+Shift+P |
| Bold / Italic / Underline | Ctrl/Cmd+B / I / U |
| Align left / center / right / justify | Ctrl/Cmd+L / E / R / J |
| Find / Replace | Ctrl/Cmd+F / H |
| Insert link | Ctrl/Cmd+K |
| Page break | Ctrl/Cmd+Enter |
| Print / PDF | Ctrl/Cmd+P |
| Undo / Redo | Ctrl/Cmd+Z / Y or Shift+Z |
| Zoom in / out / 100% | Ctrl/Cmd+ + / − / 0 |
| Code preview | Ctrl/Cmd+Enter in Code workspace |
| Tab in table / list | next cell / indent (Shift+Tab reverse) |

---

## Project layout

```text
index.html              app shell, ribbon, modals, code workspace
styles.css              responsive UI, dark mode, print styles
js/app.js               document editor, library, save/export, offline UI
js/docx.js              DOCX export (docx library) + WordprocessingML import
js/storage.js           IndexedDB library, history, settings, migration
js/sanitize.js          conservative HTML sanitizer
js/studio.js            code projects, preview sandbox, JS worker
js/vendor/              built runtime bundles (docx, marked, CodeMirror)
src/code-editor.js      CodeMirror bundle source
src/sw-template.js      service worker source
sw.js                   generated versioned offline worker
scripts/build.mjs       vendor + service worker build
scripts/serve.mjs       static dev server
tests/                  unit, DOCX round-trip and browser workflow tests
licenses/               third-party license texts
```

## Tech
Vanilla HTML/CSS/JS at runtime. Bundled libraries: `docx` for Word export, JSZip for packages, Marked for Markdown import, CodeMirror 6 for code editing. No runtime CDN calls are required for the cached app.

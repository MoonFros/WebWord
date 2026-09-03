# WebWord — a Microsoft Word–style word processor for the browser

A complete, free word processor that runs **entirely in your browser** — no sign-in, no server, no internet required. It looks and works like Microsoft Word, and it can open and save **real `.docx` files**.

> Works fully offline. Your documents are saved automatically **on your device** (not uploaded anywhere).

---

## Features

### Editing (like Word's "Home" tab)
- Fonts, font sizes (incl. custom sizes), **Bold / Italic / Underline / Strikethrough / Subscript / Superscript**
- Font color, text **highlight**, **clear formatting**, **change case** (UPPER, lower, Sentence, Title Case, tOGGLE)
- Paragraph **alignment** (left / center / right / justify), **bullets & numbering**, increase/decrease indent
- Line spacing (1.0 … 3.0), indentation & spacing controls
- **Styles** — Normal, Title, Subtitle, Heading 1–4
- Cut / Copy / Paste (with Word-HTML cleaning), **Undo / Redo** (300 steps)

### Insert
- **Tables** (hover-to-size picker, up to 10×8) with row/column insert/delete, **merge & split cells**, header row, delete table
- **Pictures** (resized & embedded), **links**, **page breaks**, horizontal rules, **symbols**, today's date

### Layout
- **Margins** presets + draggable **ruler** (left/right margins & first-line indent)
- Page **orientation** (portrait/landscape), **page size** (Letter, Legal, A4, A5, A3, Tabloid…)
- **Page color**

### Review
- **Read Aloud** (text-to-speech), **Word Count**, Find & **Replace** (match case, replace all)

### View
- **Print Layout**, **Read Mode**, show/hide ruler, **zoom** (25–400%, fit-page-width)

### File (backstage)
- **New**, **Open** (`.docx`, `.html`, `.txt`, `.md`), **Save / Save As** (real `.docx`), **Export** (`.docx`, PDF via print, `.html`, `.txt`), **Print**, **Info**, recent documents

### Extra (beyond Word)
- **Autosave** to your device as you type (toggleable)
- **Offline install** — install as an app (PWA); the whole app then runs with zero network
- **Recent documents** list on the Open screen

---

## Run it

### Option A — open directly (offline, no install)
1. Download/clone this folder.
2. Open **`index.html`** in any modern browser (Chrome, Edge, Firefox, Safari).
3. That's it — no build step, no server.

### Option B — local server (for a nicer URL)
```bash
# from this folder
python3 -m http.server 8000
# then visit http://localhost:8000
```

### Option C — deploy to any static host (GitHub Pages, Netlify, Vercel, Cloudflare Pages, nginx, …)
Just upload the files. There is no backend — it's 100% static, so any host works.

---

## Using it offline (important)

- **Same device, same browser:** documents are **autosaved in the browser's local storage**, so closing the tab does not lose your work — even fully offline.
- **Install as an app for guaranteed offline:** open the site once while online, then click the **install icon (⇩) in the top bar** (or your browser's "Install app" menu). The service worker caches every file, so the app opens and works with **no internet**.
- For **long-term storage or sharing**, use **Save** to download a real `.docx` (or export PDF/HTML/TXT) — local storage is tied to that browser and can be cleared by the browser.

> Tip: keep autosave ON, and periodically press **Save** to keep a `.docx` copy in your Downloads folder.

---

## File compatibility
- **Save / Open `.docx`** — generates valid Office Open XML (styles, fonts, colors, alignment, indents, spacing, numbered/bulleted lists, tables with merged cells, images, hyperlinks, page breaks, page setup, page color). Opens files made by this app and by Microsoft Word (common features; complex Word features like tracked changes, comments, equations and headers/footers are not yet supported).
- **Open** `.html` / `.txt` / `.md`.
- **Export** to `.html` / `.txt` / PDF (via the browser's print dialog).

---

## Keyboard shortcuts
| Action | Shortcut |
|---|---|
| Bold / Italic / Underline | Ctrl+B / I / U |
| Align left / center / right / justify | Ctrl+L / E / R / J |
| Save (.docx) | Ctrl+S |
| Print / PDF | Ctrl+P |
| Undo / Redo | Ctrl+Z / Ctrl+Y |
| Find / Replace | Ctrl+F / Ctrl+H |
| Insert link | Ctrl+K |
| Page break | Ctrl+Enter |
| Zoom in / out / 100% | Ctrl+ + / − / 0 |
| Tab (in list) | indent / outdent (Shift+Tab) |
| Tab (in table) | next / previous cell (adds a row at the end) |

---

## Tech
- Vanilla HTML + CSS + JavaScript (no frameworks, no dependencies at runtime except a bundled [JSZip](https://stuk.github.io/jszip/) for `.docx`).
- The `.docx` writer/reader (`js/docx.js`) is a self-contained OOXML implementation.
- PWA via `manifest.json` + `sw.js`.

## Folder layout
```
index.html        main UI (ribbon, ruler, editor, backstage)
styles.css        Word-like styling
manifest.json     PWA manifest
sw.js             offline service worker
icons/            app icons
js/jszip.min.js   ZIP library (bundled)
js/docx.js        .docx import/export engine
js/app.js         application logic
```

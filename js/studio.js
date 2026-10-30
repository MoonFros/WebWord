/* WebWord Code Studio: local projects, CodeMirror, sandboxed preview, JS worker. */
(function (global) {
  'use strict';
  const $ = s => document.querySelector(s);
  const $$ = s => Array.from(document.querySelectorAll(s));
  const Store = global.WebWordStore;
  const TEXT_EXT = new Set(['html', 'htm', 'css', 'js', 'mjs', 'cjs', 'jsx', 'ts', 'tsx', 'json', 'md', 'markdown', 'py', 'txt', 'csv', 'yml', 'yaml', 'xml', 'svg']);
  let editor = null, project = null, activeFile = null, dirty = false, saveTimer = null, lastSnapshot = 0;
  let worker = null, workerTimer = null, runId = '', previewRunning = false;
  let toast = () => {}, confirmDialog = async () => true, dark = false, saving = false;

  const ext = name => (name.split('.').pop() || '').toLowerCase();
  const langName = name => ({html: 'HTML', htm: 'HTML', css: 'CSS', js: 'JavaScript', mjs: 'JavaScript', jsx: 'JSX', ts: 'TypeScript', tsx: 'TSX', json: 'JSON', md: 'Markdown', markdown: 'Markdown', py: 'Python', txt: 'Text'}[ext(name)] || 'Text');
  const safeName = name => String(name || '').trim().replace(/^\/+/, '').replace(/\\/g, '/');
  const validName = name => /^[A-Za-z0-9_./ -]{1,120}$/.test(name) && !name.split('/').includes('..') && !name.startsWith('/') && !!ext(name);
  const uid = () => Math.random().toString(36).slice(2, 10);

  const TEMPLATES = {
    web: {title: 'Web starter', files: [
      {name: 'index.html', content: '<!doctype html>\n<html lang="en">\n<head>\n  <meta charset="utf-8">\n  <meta name="viewport" content="width=device-width, initial-scale=1">\n  <title>My page</title>\n  <link rel="stylesheet" href="style.css">\n</head>\n<body>\n  <main>\n    <h1>Hello from WebWord 👋</h1>\n    <p>Edit the files, then press Preview.</p>\n    <button id="btn">Click me</button>\n  </main>\n  <script src="script.js"></script>\n</body>\n</html>\n'},
      {name: 'style.css', content: ':root { color-scheme: light; font-family: system-ui, sans-serif; }\nbody { margin: 0; min-height: 100vh; display: grid; place-items: center; background: #f4f7fb; color: #182230; }\nmain { background: white; padding: 2rem; border-radius: 16px; box-shadow: 0 10px 30px rgba(0,0,0,.08); text-align: center; }\nbutton { background: #1456d9; color: white; border: 0; border-radius: 8px; padding: .7rem 1.2rem; font-size: 1rem; cursor: pointer; }\n'},
      {name: 'script.js', content: 'const btn = document.getElementById("btn");\nlet count = 0;\nbtn.addEventListener("click", () => {\n  count += 1;\n  btn.textContent = `Clicked ${count} time${count === 1 ? "" : "s"}`;\n  console.log("Button clicked", count);\n});\nconsole.log("Preview ready. Try the button!");\n'}
    ]},
    js: {title: 'JavaScript scratchpad', files: [{name: 'main.js', content: '// Runs in a stoppable Web Worker. No DOM access here.\nfunction fib(n) {\n  return n < 2 ? n : fib(n - 1) + fib(n - 2);\n}\n\nconsole.log("Fibonacci:", Array.from({length: 10}, (_, i) => fib(i)));\nconsole.log("Works offline:", typeof window === "undefined");\n'}]},
    python: {title: 'Python notes', files: [{name: 'main.py', content: '# Python editing only — no Python runtime is bundled.\n# Export this file and run it with a Python interpreter.\n\ndef greet(name):\n    return f"Hello, {name}!"\n\nprint(greet("WebWord"))\n'}]},
    markdown: {title: 'Markdown notes', files: [{name: 'README.md', content: '# Project notes\n\nWrite Markdown here. Export the project as a ZIP when you are done.\n\n- [ ] First idea\n- [ ] Next step\n'}]}
  };

  function setStatus(text, kind) {
    const el = $('#codeSaveStatus');
    if (el) { el.textContent = text; el.style.color = kind === 'error' ? 'var(--danger)' : kind === 'saving' ? 'var(--warn)' : 'var(--muted)'; }
  }
  function capture() {
    if (editor && activeFile) activeFile.content = editor.getValue();
  }
  function currentData() {
    capture();
    return {id: project.id, type: 'code', title: project.title || 'Untitled project', files: project.files.map(f => ({name: f.name, content: f.content})), activeFile: activeFile ? activeFile.name : project.files[0].name, createdAt: project.createdAt};
  }
  async function save(options) {
    if (!project) return false;
    options = options || {};
    capture();
    const data = currentData();
    const snapshot = options.snapshot || Date.now() - lastSnapshot > 120000;
    setStatus('Saving…', 'saving');
    saving = true;
    try {
      const saved = await Store.put(data, {snapshot, label: options.label || 'Code checkpoint'});
      project.id = saved.id; project.createdAt = saved.createdAt; project.revision = saved.revision;
      dirty = false; if (snapshot) lastSnapshot = Date.now();
      setStatus('Saved on this device', 'saved');
      return true;
    } catch (e) {
      setStatus('Not saved — export ZIP', 'error');
      toast(e.message || 'Code project could not be saved locally.', {label: 'Export ZIP', run: exportZip});
      return false;
    } finally { saving = false; }
  }
  function scheduleSave() {
    dirty = true; setStatus('Unsaved changes', 'saving');
    clearTimeout(saveTimer); saveTimer = setTimeout(() => save(), 900);
  }
  async function flush() { clearTimeout(saveTimer); if (dirty || !project.id) return save(); return true; }

  function ensureEditor() {
    if (editor || !global.WebWordCode) return;
    editor = global.WebWordCode.createEditor($('#codeEditorHost'), {
      doc: activeFile ? activeFile.content : '', language: activeFile ? ext(activeFile.name) : 'html', dark,
      onChange: () => { scheduleSave(); },
      onCursor: info => { $('#codeCursor').textContent = `Ln ${info.line}, Col ${info.column} · ${info.lines} lines`; }
    });
  }
  function renderTabs() {
    const box = $('#codeFileTabs'); box.innerHTML = '';
    project.files.forEach(file => {
      const b = document.createElement('button'); b.className = 'code-file-tab' + (file === activeFile ? ' active' : ''); b.setAttribute('role', 'tab');
      const name = document.createElement('span'); name.textContent = file.name; b.appendChild(name);
      if (project.files.length > 1) {
        const x = document.createElement('span'); x.className = 'file-close'; x.textContent = '×'; x.title = 'Close file';
        x.addEventListener('click', async e => { e.stopPropagation(); if (await confirmDialog('Remove ' + file.name + ' from this project?')) { capture(); project.files = project.files.filter(f => f !== file); if (activeFile === file) activeFile = project.files[0]; renderTabs(); loadActive(); scheduleSave(); } });
        b.appendChild(x);
      }
      b.addEventListener('click', () => { capture(); activeFile = file; renderTabs(); loadActive(); });
      box.appendChild(b);
    });
  }
  function loadActive() {
    ensureEditor();
    if (!activeFile) activeFile = project.files[0];
    editor.setValue(activeFile.content); editor.setLanguage(ext(activeFile.name));
    $('#codeLanguage').textContent = langName(activeFile.name);
    project.activeFile = activeFile.name;
    requestAnimationFrame(() => editor.view.requestMeasure());
  }
  function loadProject(data) {
    project = {id: data.id || null, type: 'code', title: data.title || 'Untitled project', files: (data.files && data.files.length ? data.files : TEMPLATES.web.files).map(f => ({name: f.name, content: f.content || ''})), activeFile: data.activeFile, createdAt: data.createdAt};
    activeFile = project.files.find(f => f.name === project.activeFile) || project.files[0];
    $('#codeProjectTitle').value = project.title;
    dirty = false; renderTabs(); loadActive(); setStatus(project.id ? 'Saved on this device' : 'New project', 'saved');
    clearConsole(); stop();
  }
  async function newProject(template) {
    const ok = await flush();
    if (!ok && !(await confirmDialog('Local save failed. Create a new project anyway? Export the current project as ZIP first if needed.'))) return;
    const t = TEMPLATES[template] || TEMPLATES.web;
    loadProject({title: t.title, files: JSON.parse(JSON.stringify(t.files))});
    await save({snapshot: true, label: 'Project created'});
  }
  async function openProject(data) {
    const ok = await flush();
    if (!ok && !(await confirmDialog('Local save failed. Open another project anyway?'))) return;
    loadProject(data);
  }
  function show() {
    if (!project) {
      loadProject({title: 'Web starter', files: JSON.parse(JSON.stringify(TEMPLATES.web.files))});
      save({snapshot: true, label: 'Project created'});
    }
    ensureEditor(); requestAnimationFrame(() => editor && editor.view.requestMeasure());
  }
  function setTheme(value) { dark = !!value; if (editor) editor.setTheme(dark); }

  function uniqueName(name) {
    let base = name, n = 1;
    while (project.files.some(f => f.name === name)) {
      const dot = base.lastIndexOf('.');
      name = dot > 0 ? base.slice(0, dot) + '-' + (++n) + base.slice(dot) : base + '-' + (++n);
    }
    return name;
  }
  function openNewFile() { $('#codeFileName').value = ''; $('#modalCodeFile').hidden = false; setTimeout(() => $('#codeFileName').focus(), 30); }
  function createFile() {
    let name = safeName($('#codeFileName').value);
    if (!validName(name)) { toast('Use a file name with an extension, e.g. app.js'); return; }
    capture(); name = uniqueName(name);
    const file = {name, content: ''}; project.files.push(file); activeFile = file;
    $('#modalCodeFile').hidden = true; renderTabs(); loadActive(); scheduleSave(); editor.focus();
  }
  async function importFiles(fileList) {
    const files = Array.from(fileList || []); if (!files.length) return;
    if (!project) loadProject({title: 'Imported project', files: [{name: 'README.md', content: '# Imported project\n'}]});
    capture();
    let added = 0;
    for (const file of files) {
      if (ext(file.name) === 'zip') {
        try {
          const zip = await JSZip.loadAsync(file);
          const entries = Object.values(zip.files).filter(e => !e.dir && TEXT_EXT.has(ext(e.name)) && !e.name.includes('..'));
          if (entries.length > 100) { toast('ZIP has too many code files (max 100).'); continue; }
          for (const entry of entries) {
            const size = entry._data && entry._data.uncompressedSize || 0;
            if (size > 2 * 1024 * 1024) continue;
            const content = await entry.async('string');
            const name = uniqueName(safeName(entry.name).split('/').slice(-2).join('/'));
            project.files.push({name, content}); added++;
          }
        } catch (e) { toast('Could not read ZIP: ' + e.message); }
      } else if (TEXT_EXT.has(ext(file.name)) && file.size <= 4 * 1024 * 1024) {
        project.files.push({name: uniqueName(safeName(file.name)), content: await file.text()}); added++;
      }
    }
    if (added) { activeFile = project.files[project.files.length - 1]; renderTabs(); loadActive(); scheduleSave(); toast('Imported ' + added + ' code file(s)'); }
    else toast('No supported text/code files found.');
  }
  async function exportZip() {
    if (!project) return; capture();
    const zip = new JSZip();
    const folder = (project.title || 'project').replace(/[\\/:*?"<>|]/g, '_');
    project.files.forEach(f => zip.file(folder + '/' + f.name, f.content));
    const blob = await zip.generateAsync({type: 'blob', mimeType: 'application/zip'});
    download(blob, folder + '.zip'); toast('Project ZIP downloaded');
  }
  function download(blob, name) {
    const url = URL.createObjectURL(blob); const a = document.createElement('a'); a.href = url; a.download = name; document.body.appendChild(a); a.click(); setTimeout(() => { URL.revokeObjectURL(url); a.remove(); }, 4000);
  }
  function tidy() {
    if (!activeFile) return;
    if (ext(activeFile.name) !== 'json') { toast('Tidy currently formats JSON files. Other languages keep their original formatting.'); return; }
    try { editor.setValue(JSON.stringify(JSON.parse(editor.getValue()), null, 2) + '\n'); scheduleSave(); }
    catch (e) { toast('Invalid JSON: ' + e.message); }
  }

  function clearConsole() { $('#codeConsole').innerHTML = ''; }
  function log(level, args) {
    const box = $('#codeConsole');
    const line = document.createElement('div'); line.className = 'console-line ' + level;
    line.textContent = args.map(a => typeof a === 'string' ? a : JSON.stringify(a)).join(' ');
    box.appendChild(line); while (box.children.length > 250) box.firstChild.remove(); box.scrollTop = box.scrollHeight;
  }
  function findFile(ref) {
    const clean = safeName(ref).split('?')[0].split('#')[0];
    return project.files.find(f => f.name === clean || f.name.endsWith('/' + clean) || f.name.split('/').pop() === clean.split('/').pop());
  }
  function buildPreview() {
    capture();
    const htmlFile = project.files.find(f => f.name.toLowerCase() === 'index.html') || project.files.find(f => ['html', 'htm'].includes(ext(f.name)));
    let source = htmlFile ? htmlFile.content : '<!doctype html><html><head><meta charset="utf-8"><meta name="viewport" content="width=device-width,initial-scale=1"></head><body></body></html>';
    const doc = new DOMParser().parseFromString(source, 'text/html');
    if (!htmlFile) {
      const css = project.files.filter(f => ext(f.name) === 'css').map(f => f.content).join('\n');
      const js = project.files.filter(f => ['js', 'mjs'].includes(ext(f.name))).map(f => f.content).join('\n');
      if (css) { const s = doc.createElement('style'); s.textContent = css; doc.head.appendChild(s); }
      if (js) { const s = doc.createElement('script'); s.textContent = js.replace(/<\/script/gi, '<\\/script'); doc.body.appendChild(s); }
    } else {
      Array.from(doc.querySelectorAll('link[rel~="stylesheet"]')).forEach(link => {
        const f = findFile(link.getAttribute('href') || '');
        if (f) { const s = doc.createElement('style'); s.textContent = f.content; link.replaceWith(s); }
        else link.remove();
      });
      Array.from(doc.querySelectorAll('script[src]')).forEach(script => {
        const f = findFile(script.getAttribute('src') || '');
        if (f && ['js', 'mjs'].includes(ext(f.name))) { const s = doc.createElement('script'); s.textContent = f.content.replace(/<\/script/gi, '<\\/script'); script.replaceWith(s); }
        else script.remove();
      });
    }
    const csp = doc.createElement('meta'); csp.httpEquiv = 'Content-Security-Policy';
    csp.content = "default-src 'none'; script-src 'unsafe-inline'; style-src 'unsafe-inline'; img-src data: blob:; font-src data:; connect-src 'none'; frame-src 'none'; worker-src 'none'; form-action 'none'; base-uri 'none'";
    doc.head.prepend(csp);
    runId = uid();
    const bridge = doc.createElement('script');
    bridge.textContent = `(function(){var id=${JSON.stringify(runId)};function fmt(x){try{return typeof x==='string'?x:JSON.stringify(x)}catch(e){return String(x)}}function send(level,args){try{parent.postMessage({__webword:1,runId:id,level:level,args:Array.prototype.map.call(args,fmt).map(function(s){return String(s).slice(0,3000)})},'*')}catch(e){}}['log','info','warn','error'].forEach(function(k){var orig=console[k];console[k]=function(){send(k,arguments);try{orig.apply(console,arguments)}catch(e){}}});window.addEventListener('error',function(e){send('error',[e.message+' (line '+e.lineno+')'])});window.addEventListener('unhandledrejection',function(e){send('error',['Unhandled promise: '+fmt(e.reason)])});})();`;
    doc.head.prepend(bridge);
    return '<!doctype html>\n' + doc.documentElement.outerHTML;
  }
  function runPreview() {
    if (!project) return;
    stopWorker(); clearConsole();
    const frame = $('#codePreviewFrame');
    try { frame.srcdoc = buildPreview(); previewRunning = true; log('info', ['Preview started in an isolated sandbox. Network access is blocked.']); }
    catch (e) { log('error', [e.message]); }
  }
  function runJs() {
    if (!activeFile) return;
    if (!['js', 'mjs', 'cjs'].includes(ext(activeFile.name))) { toast('Open a JavaScript file to run it in the worker.'); return; }
    stopWorker(); capture();
    const code = activeFile.content;
    const wrapper = `const send=(level,args)=>{try{self.postMessage({__webword:1,level,args:args.map(x=>{try{return typeof x==='string'?x:JSON.stringify(x)}catch(e){return String(x)}}).map(s=>String(s).slice(0,3000))})}catch(e){}};['log','info','warn','error'].forEach(k=>{console[k]=(...a)=>send(k,a)});self.addEventListener('error',e=>send('error',[e.message]));(async()=>{\n${code}\n})().then(()=>self.postMessage({__webwordDone:1})).catch(e=>{send('error',[String(e&&e.stack||e)]);self.postMessage({__webwordDone:1})});`;
    const url = URL.createObjectURL(new Blob([wrapper], {type: 'text/javascript'}));
    worker = new Worker(url);
    const myUrl = url;
    worker.onmessage = e => {
      const d = e.data || {};
      if (d.__webword) log(d.level || 'log', d.args || []);
      if (d.__webwordDone) { log('info', ['Worker finished.']); stopWorker(); }
    };
    worker.onerror = e => { log('error', [e.message || 'Worker error']); stopWorker(); };
    workerTimer = setTimeout(() => { log('warn', ['Stopped after 5 seconds (possible infinite loop).']); stopWorker(); }, 5000);
    log('info', ['Running ' + activeFile.name + ' in a stoppable worker…']);
    $('#btnCodeRunJs').disabled = true;
    worker._url = myUrl;
  }
  function stopWorker() {
    if (workerTimer) clearTimeout(workerTimer); workerTimer = null;
    if (worker) { worker.terminate(); if (worker._url) URL.revokeObjectURL(worker._url); worker = null; }
    const b = $('#btnCodeRunJs'); if (b) b.disabled = false;
  }
  function stop() { stopWorker(); const frame = $('#codePreviewFrame'); if (frame) frame.srcdoc = '<!doctype html><title>Stopped</title><body style="font-family:system-ui;padding:2rem;color:#667085">Preview stopped.</body>'; previewRunning = false; }

  function init(options) {
    toast = options.toast || toast; confirmDialog = options.confirm || confirmDialog; dark = !!options.dark;
    $('#btnCodeNewFile').addEventListener('click', openNewFile);
    $('#btnCodeFileOk').addEventListener('click', createFile);
    $('#codeFileName').addEventListener('keydown', e => { if (e.key === 'Enter') { e.preventDefault(); createFile(); } });
    $('#btnCodeImport').addEventListener('click', () => $('#codeImportInput').click());
    $('#codeImportInput').addEventListener('change', function () { importFiles(this.files); this.value = ''; });
    $('#btnCodeExport').addEventListener('click', exportZip);
    $('#btnCodeTidy').addEventListener('click', tidy);
    $('#btnCodeRun').addEventListener('click', runPreview);
    $('#btnCodeRunJs').addEventListener('click', runJs);
    $('#btnCodeStop').addEventListener('click', stop);
    $('#btnCodeClearConsole').addEventListener('click', clearConsole);
    $('#codeProjectTitle').addEventListener('input', function () { if (project) { project.title = this.value || 'Untitled project'; scheduleSave(); } });
    $$('[data-code-cmd]').forEach(b => b.addEventListener('click', () => editor && editor.command(b.dataset.codeCmd)));
    $$('[data-code-view]').forEach(b => b.addEventListener('click', () => {
      $$('[data-code-view]').forEach(x => x.classList.toggle('active', x === b));
      $('#codeMain').dataset.view = b.dataset.codeView;
      requestAnimationFrame(() => editor && editor.view.requestMeasure());
    }));
    $('#btnCodeProjectOk').addEventListener('click', async () => {
      const name = $('#codeNewProjectName').value.trim() || 'Untitled project';
      const template = $('#codeTemplateSel').value;
      $('#modalCodeProject').hidden = true;
      await newProject(template); project.title = name; $('#codeProjectTitle').value = name; scheduleSave();
    });
    window.addEventListener('message', e => {
      const frame = $('#codePreviewFrame');
      if (!frame || e.source !== frame.contentWindow) return;
      const d = e.data || {};
      if (d.__webword && d.runId === runId) log(d.level || 'log', d.args || []);
    });
    window.addEventListener('beforeunload', () => { if (dirty) flush(); });
  }

  global.WebWordStudio = {
    init, show, newProject, openProject, save, flush, importFiles, exportZip, runPreview, runJs, stop, setTheme,
    openNewProjectModal: () => { $('#modalCodeProject').hidden = false; setTimeout(() => $('#codeNewProjectName').focus(), 30); },
    get project() { return project; }, get dirty() { return dirty; },
    get currentData() { return project ? currentData() : null; }
  };
})(window);

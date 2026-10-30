/* WebWord local library: IndexedDB documents, code projects and bounded history. */
(function (global) {
  'use strict';
  const DB_NAME = 'webword-local-v2';
  const DB_VERSION = 1;
  const MAX_HISTORY = 24;
  let dbPromise = null;
  let mode = 'indexeddb';
  const memory = new Map();

  function req(request) {
    return new Promise((resolve, reject) => {
      request.onsuccess = () => resolve(request.result);
      request.onerror = () => reject(request.error || new Error('Storage request failed'));
    });
  }
  function txDone(tx) {
    return new Promise((resolve, reject) => {
      tx.oncomplete = () => resolve();
      tx.onerror = () => reject(tx.error || new Error('Storage transaction failed'));
      tx.onabort = () => reject(tx.error || new Error('Storage transaction aborted'));
    });
  }
  function open() {
    if (dbPromise) return dbPromise;
    dbPromise = new Promise((resolve, reject) => {
      if (!global.indexedDB) { mode = 'localstorage'; resolve(null); return; }
      let request;
      try { request = indexedDB.open(DB_NAME, DB_VERSION); }
      catch (e) { mode = 'localstorage'; resolve(null); return; }
      request.onupgradeneeded = () => {
        const db = request.result;
        if (!db.objectStoreNames.contains('items')) {
          const items = db.createObjectStore('items', {keyPath: 'id'});
          items.createIndex('updatedAt', 'updatedAt');
          items.createIndex('type', 'type');
        }
        if (!db.objectStoreNames.contains('history')) {
          const history = db.createObjectStore('history', {keyPath: 'id'});
          history.createIndex('itemId', 'itemId');
          history.createIndex('createdAt', 'createdAt');
        }
        if (!db.objectStoreNames.contains('settings')) db.createObjectStore('settings', {keyPath: 'key'});
      };
      request.onsuccess = () => {
        const db = request.result;
        db.onversionchange = () => db.close();
        resolve(db);
      };
      request.onerror = () => { mode = 'localstorage'; resolve(null); };
      request.onblocked = () => { mode = 'localstorage'; resolve(null); };
    });
    return dbPromise;
  }
  function id() {
    return 'ww_' + Date.now().toString(36) + '_' + Math.random().toString(36).slice(2, 10);
  }
  function clone(value) { return JSON.parse(JSON.stringify(value)); }

  function lsGet(key, fallback) {
    try { const raw = localStorage.getItem(key); return raw ? JSON.parse(raw) : fallback; }
    catch (e) { return fallback; }
  }
  function lsSet(key, value) {
    localStorage.setItem(key, JSON.stringify(value));
  }

  async function put(item, options) {
    options = options || {};
    await open();
    const now = Date.now();
    const db = dbPromise ? await dbPromise : null;
    if (!db) {
      const previous = memory.get(item.id) || lsGet('ww:item:' + item.id, null);
      const saved = Object.assign({}, item, {
        id: item.id || id(),
        createdAt: (previous && previous.createdAt) || item.createdAt || now,
        updatedAt: now,
        revision: ((previous && previous.revision) || 0) + 1
      });
      memory.set(saved.id, clone(saved));
      try { lsSet('ww:item:' + saved.id, saved); }
      catch (e) {
        const err = new Error('Device storage is full or blocked. Export a copy now; this session is only kept in memory.');
        err.code = 'STORAGE_FULL'; err.saved = saved; throw err;
      }
      return clone(saved);
    }
    const tx = db.transaction(['items', 'history'], 'readwrite');
    const items = tx.objectStore('items');
    const history = tx.objectStore('history');
    const previous = item.id ? await req(items.get(item.id)) : null;
    const saved = Object.assign({}, item, {
      id: item.id || id(),
      createdAt: (previous && previous.createdAt) || item.createdAt || now,
      updatedAt: now,
      revision: ((previous && previous.revision) || 0) + 1
    });
    items.put(saved);
    if (options.snapshot) {
      const snapshot = {
        id: saved.id + ':' + saved.revision + ':' + now,
        itemId: saved.id,
        createdAt: now,
        revision: saved.revision,
        label: options.label || 'Autosave checkpoint',
        type: saved.type,
        title: saved.title,
        html: saved.html,
        meta: saved.meta,
        files: saved.files,
        activeFile: saved.activeFile
      };
      history.put(snapshot);
      const all = await req(history.index('itemId').getAll(IDBKeyRange.only(saved.id)));
      all.sort((a, b) => b.createdAt - a.createdAt);
      for (const old of all.slice(MAX_HISTORY)) history.delete(old.id);
    }
    await txDone(tx);
    return clone(saved);
  }

  async function get(itemId) {
    if (!itemId) return null;
    const db = await open();
    if (!db) return clone(memory.get(itemId) || lsGet('ww:item:' + itemId, null));
    return clone(await req(db.transaction('items', 'readonly').objectStore('items').get(itemId)) || null);
  }
  async function list(type) {
    const db = await open();
    let items;
    if (!db) {
      items = Array.from(memory.values());
      try {
        for (let i = 0; i < localStorage.length; i++) {
          const key = localStorage.key(i);
          if (key && key.startsWith('ww:item:')) {
            const value = lsGet(key, null);
            if (value && !items.some(x => x.id === value.id)) items.push(value);
          }
        }
      } catch (e) {}
    } else {
      items = await req(db.transaction('items', 'readonly').objectStore('items').getAll());
    }
    return items.filter(x => !type || x.type === type).sort((a, b) => (b.updatedAt || 0) - (a.updatedAt || 0)).map(clone);
  }
  async function remove(itemId) {
    if (!itemId) return;
    const db = await open();
    memory.delete(itemId);
    try { localStorage.removeItem('ww:item:' + itemId); } catch (e) {}
    if (!db) return;
    const tx = db.transaction(['items', 'history'], 'readwrite');
    tx.objectStore('items').delete(itemId);
    const keys = await req(tx.objectStore('history').index('itemId').getAllKeys(IDBKeyRange.only(itemId)));
    keys.forEach(k => tx.objectStore('history').delete(k));
    await txDone(tx);
  }
  async function versions(itemId) {
    if (!itemId) return [];
    const db = await open();
    if (!db) return [];
    const all = await req(db.transaction('history', 'readonly').objectStore('history').index('itemId').getAll(IDBKeyRange.only(itemId)));
    return all.sort((a, b) => b.createdAt - a.createdAt);
  }
  async function setSetting(key, value) {
    const db = await open();
    if (!db) { try { lsSet('ww:setting:' + key, value); } catch (e) {} return; }
    const tx = db.transaction('settings', 'readwrite');
    tx.objectStore('settings').put({key, value});
    await txDone(tx);
  }
  async function getSetting(key, fallback) {
    const db = await open();
    if (!db) return lsGet('ww:setting:' + key, fallback);
    const row = await req(db.transaction('settings', 'readonly').objectStore('settings').get(key));
    return row ? row.value : fallback;
  }
  async function migrateLegacy() {
    const done = await getSetting('legacyMigrated', false);
    if (done) return null;
    let legacy = null;
    try { legacy = JSON.parse(localStorage.getItem('webword:doc') || 'null'); } catch (e) {}
    let imported = null;
    if (legacy && typeof legacy.html === 'string' && legacy.html.trim()) {
      imported = await put({
        id: id(), type: 'document', title: legacy.title || 'Recovered document',
        html: legacy.html, meta: legacy.meta || {}, createdAt: legacy.updatedAt || Date.now()
      }, {snapshot: true, label: 'Recovered from WebWord 1 autosave'});
    }
    await setSetting('legacyMigrated', true);
    return imported;
  }
  async function estimate() {
    if (global.navigator && navigator.storage && navigator.storage.estimate) {
      try { return await navigator.storage.estimate(); } catch (e) {}
    }
    return null;
  }
  async function persist() {
    if (global.navigator && navigator.storage && navigator.storage.persist) {
      try { return await navigator.storage.persist(); } catch (e) { return false; }
    }
    return false;
  }
  async function isPersistent() {
    if (global.navigator && navigator.storage && navigator.storage.persisted) {
      try { return await navigator.storage.persisted(); } catch (e) { return false; }
    }
    return false;
  }

  global.WebWordStore = {
    open, put, get, list, remove, versions, setSetting, getSetting, migrateLegacy,
    estimate, persist, isPersistent, newId: id,
    get mode() { return mode; }
  };
})(typeof window !== 'undefined' ? window : globalThis);

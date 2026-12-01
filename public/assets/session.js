/*
 * Certify session store: keeps the current work (template, spreadsheet, font, test values,
 * options) in this browser's IndexedDB so a reload doesn't lose it. Nothing leaves the browser.
 * The saved copy expires 15 minutes after the last change.
 */
(function (root) {
  "use strict";

  const DB_NAME = "certify";
  const STORE = "session";
  const KEY = "current";
  const TTL_MS = 15 * 60 * 1000;

  let dbPromise = null;
  function db() {
    if (!dbPromise) {
      dbPromise = new Promise((resolve, reject) => {
        if (!root.indexedDB) return reject(new Error("IndexedDB unavailable"));
        const req = indexedDB.open(DB_NAME, 1);
        req.onupgradeneeded = () => req.result.createObjectStore(STORE);
        req.onsuccess = () => resolve(req.result);
        req.onerror = () => reject(req.error);
      });
      dbPromise.catch(() => (dbPromise = null));
    }
    return dbPromise;
  }

  function tx(mode, fn) {
    return db().then(
      (d) =>
        new Promise((resolve, reject) => {
          const t = d.transaction(STORE, mode);
          const req = fn(t.objectStore(STORE));
          t.oncomplete = () => resolve(req && req.result);
          t.onerror = () => reject(t.error);
          t.onabort = () => reject(t.error);
        })
    );
  }

  async function save(record) {
    try {
      await tx("readwrite", (s) => s.put(Object.assign({}, record, { savedAt: Date.now() }), KEY));
      return true;
    } catch (e) {
      return false; // private mode / quota: the app keeps working, just without restore
    }
  }

  async function clear() {
    try {
      await tx("readwrite", (s) => s.delete(KEY));
    } catch (e) {
      /* nothing to clear */
    }
  }

  /** The saved record if it's younger than 15 minutes; an expired one is deleted. */
  async function load() {
    let rec = null;
    try {
      rec = await tx("readonly", (s) => s.get(KEY));
    } catch (e) {
      return null;
    }
    if (!rec) return null;
    if (!rec.savedAt || Date.now() - rec.savedAt > TTL_MS) {
      await clear();
      return null;
    }
    return rec;
  }

  /** Drop the saved copy once it passes 15 minutes, even while the page stays open. */
  async function expireIfStale() {
    await load();
  }

  root.CertifySession = { save, load, clear, expireIfStale, TTL_MS };
})(window);

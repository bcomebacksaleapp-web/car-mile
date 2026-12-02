/* Tiny IndexedDB wrapper: periods, trips, imgs (map screenshots), exports (history + file), meta */
window.DB = (function () {
  let dbp;
  const STORES = ['periods', 'trips', 'imgs', 'exports', 'meta'];
  function open() {
    if (dbp) return dbp;
    dbp = new Promise((res, rej) => {
      const r = indexedDB.open('carmile', 1);
      r.onupgradeneeded = () => { STORES.forEach(s => r.result.createObjectStore(s, { keyPath: s === 'meta' ? 'key' : 'id' })); };
      r.onsuccess = () => res(r.result); r.onerror = () => rej(r.error);
    });
    return dbp;
  }
  async function tx(store, mode, fn) {
    const db = await open();
    return new Promise((res, rej) => {
      const t = db.transaction(store, mode); const out = fn(t.objectStore(store));
      t.oncomplete = () => res(out && 'result' in out ? out.result : out); t.onerror = () => rej(t.error); t.onabort = () => rej(t.error);
    });
  }
  return {
    all: s => tx(s, 'readonly', st => st.getAll()),
    get: (s, k) => tx(s, 'readonly', st => st.get(k)),
    put: (s, v) => tx(s, 'readwrite', st => { st.put(v); }),
    del: (s, k) => tx(s, 'readwrite', st => { st.delete(k); }),
    clear: s => tx(s, 'readwrite', st => { st.clear(); }),
  };
})();

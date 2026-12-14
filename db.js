// Tiny key/value store on IndexedDB. Unlike localStorage (about 5 MB per site),
// it holds hundreds of MB, and saves objects directly without turning them into text.
const DB_NAME = "cloud-music";
const STORE = "kv";
let dbp = null;

function open() {
  return (dbp ??= new Promise((resolve, reject) => {
    const req = indexedDB.open(DB_NAME, 1);
    req.onupgradeneeded = () => req.result.createObjectStore(STORE);
    req.onsuccess = () => resolve(req.result);
    req.onerror = () => reject(req.error);
  }));
}

function run(mode, fn) {
  return open().then((db) => new Promise((resolve, reject) => {
    const tx = db.transaction(STORE, mode);
    const req = fn(tx.objectStore(STORE));
    tx.oncomplete = () => resolve(req?.result);
    tx.onerror = tx.onabort = () => reject(tx.error);
  }));
}

export const get = (key) => run("readonly", (s) => s.get(key)).catch(() => undefined);
export const set = (key, value) => run("readwrite", (s) => s.put(value, key)).catch((e) => console.warn("Could not save", key, e));
export const del = (key) => run("readwrite", (s) => s.delete(key)).catch(() => {});

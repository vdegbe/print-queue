// Profils bailleur : stockés dans le navigateur (IndexedDB). Rien n'est envoyé en ligne.
const DB = 'avis-passage';
const STORE = 'profiles';

function open() {
  return new Promise((res, rej) => {
    const r = indexedDB.open(DB, 1);
    r.onupgradeneeded = () => r.result.createObjectStore(STORE, { keyPath: 'id' });
    r.onsuccess = () => res(r.result);
    r.onerror = () => rej(r.error);
  });
}
async function tx(mode, fn) {
  const db = await open();
  return new Promise((res, rej) => {
    const t = db.transaction(STORE, mode);
    const req = fn(t.objectStore(STORE));
    t.oncomplete = () => res(req.result);
    t.onerror = () => rej(t.error);
  });
}
export const listProfiles = () => tx('readonly', (s) => s.getAll());
export const saveProfile = (p) => tx('readwrite', (s) => s.put(p));
export const deleteProfile = (id) => tx('readwrite', (s) => s.delete(id));
